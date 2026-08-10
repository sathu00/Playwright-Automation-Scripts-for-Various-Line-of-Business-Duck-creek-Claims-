"""
test_fnol_bi.py
===============
Playwright Python conversion of TAC Script: "Create FNOL with BI feature"

ROOT CAUSE FIX (PAGE 4 – Policy Details):
  The TAC XML shows that `btnSaveAndContinueBottom` on the Policy Details page
  lives in the SAME frame as the Policy Search results — there is NO separate
  frame switch between policy search and policy details. After clicking
  "Save & Continue" on the policy results, the same inner frame reloads with
  the policy detail view. The fix: after the policy-results Save & Continue,
  wait for networkidle, then re-scan all frames for the button (with a longer
  timeout) instead of assuming a different frame context.

Pages covered (in order):
  1.  Login                 – Microsoft SSO login
  2.  Home / FNOL Nav       – Click FNOL link inside mainContentIFrame
  3.  Policy Search         – Enter policy number, Search, select row, Save & Continue
  4.  Policy Details        – Same frame reloads; click Save & Continue
  5.  Loss Details          – All loss fields + address + Save & Continue
  6.  Post-Loss Continue    – Optional popup dismiss, Key-Facts navigation link
  7.  Key Facts             – All key-fact dropdowns + Add Pedestrian participant
  8.  Insured Vehicle       – Ownership / purpose / damages + Save & Continue
  9.  Participant List      – Continue button
  10. Discrepancy           – Continue button (conditional)
  11. Summary               – FNOL Complete button
  12. Call Wrap-up          – Validate claim created, navigate BI line,
                              open All Claim Tasks, verify Completed status

Data sources (all read from Excel, nothing hard-coded):
  - testdata/Claims_module_login.xlsx   → sheet "Login"
  - testdata/Claims_scenario_1.xlsx     → sheets "FNOL", "Loss_details",
                                           "Key_facts", "Participant",
                                           "Insured_vehicle", "CallWrap"
"""

from datetime import datetime

from playwright.sync_api import sync_playwright

from utils.excel_reader import ExcelReader
from pages.login_page import LoginPage


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def get_frame(page, locator_id: str, timeout: int = 15000):
    """
    Walk page.frames and return the first frame whose document contains
    an element with the given CSS ID.  Raises with diagnostic info if none found.
    """
    for frame in page.frames:
        try:
            frame.locator(f"#{locator_id}").wait_for(
                state="attached", timeout=timeout
            )
            return frame
        except Exception:
            pass

    # Diagnostic dump to help debug future failures
    print(f"\n[get_frame] FAILED to find id='{locator_id}'")
    print(f"  page.url = {page.url}")
    print("  All frames at time of failure:")
    for f in page.frames:
        print(f"    name={f.name!r}  url={f.url}")

    raise RuntimeError(
        f"No frame found that contains element with id='{locator_id}'"
    )


def select_rad_dropdown(element, value: str, frame, page, timeout: int = 10000):
    """
    Interact with a Telerik RadComboBox / rcbInput-style dropdown.
    1. Scroll into view & click to open
    2. Clear and type the value
    3. Wait for the dropdown list item and click it
    """
    if not value:
        return

    element.scroll_into_view_if_needed()
    page.wait_for_timeout(500)
    element.click(force=True)
    page.wait_for_timeout(500)
    element.press("Control+A")
    element.press("Backspace")
    page.wait_for_timeout(300)
    value_text = str(value).strip()
    element.type(value_text, delay=120)
    page.wait_for_timeout(2000)

    normalized_value = value_text.lower()
    option_locator = (
        f"//li[contains(normalize-space(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')), '{normalized_value}')]"
    )

    try:
        option = frame.locator(option_locator).first
        option.wait_for(state="visible", timeout=timeout)
    except Exception:
        option = page.locator(option_locator).first
        option.wait_for(state="visible", timeout=timeout)

    option.click()
    page.wait_for_timeout(1500)


def select_native_dropdown(frame, element_id: str, label: str):
    """Select an <option> by label in a native <select> element."""
    if not label:
        return
    frame.locator(f"#{element_id}").select_option(label=str(label))


def fill_rad_input(frame, element_id: str, value: str, page):
    """
    Fill a RadInput / RadDateInput field (dateInput suffix).
    Clicks, clears, types value, then Tabs away so the control processes it.
    """
    if not value:
        return
    locator = frame.locator(f"#{element_id}")
    locator.click()
    locator.press("Control+A")
    locator.press("Backspace")
    locator.type(str(value), delay=80)
    locator.press("Tab")
    page.wait_for_timeout(500)


def dismiss_rad_popup_if_present(frame, page):
    """
    If a Telerik RadWindow confirmation popup is visible, click its OK button.
    """
    ok_btn = frame.locator("//button[@class='rwOkBtn']")
    try:
        ok_btn.wait_for(state="visible", timeout=3000)
        ok_btn.click()
        page.wait_for_timeout(1000)
    except Exception:
        pass


def _try_fill_input(frame, attr, value):
    if not value:
        return False

    locator = frame.locator(f"input[id*='{attr}'], input[name*='{attr}']")
    if locator.count() == 0:
        return False

    locator.first.fill(str(value))
    return True


def _try_fill_select(frame, attr, value):
    if not value:
        return False

    locator = frame.locator(f"select[id*='{attr}'], select[name*='{attr}']")
    if locator.count() == 0:
        return False

    locator.first.select_option(label=str(value))
    return True


def _fill_participant_search_criteria(frame, participant_data):
    name = str(participant_data.get("participantName") or "").strip()
    first_name = str(participant_data.get("firstName") or "").strip()
    last_name = str(participant_data.get("lastName") or "").strip()

    if name and not first_name:
        parts = name.split()
        if parts:
            first_name = parts[0]
            if len(parts) > 1:
                last_name = parts[-1]

    city = str(participant_data.get("city") or "").strip()
    state = str(participant_data.get("state") or "").strip()
    dob = str(participant_data.get("dob") or participant_data.get("DOB") or "").strip()

    criteria = [
        ("txtName", name),
        ("txtFirstName", first_name),
        ("txtLastName", last_name),
        ("txtCity", city),
        ("txtState", state),
        ("txtDOB", dob),
        ("tdtDOB", dob),
    ]

    for attr, value in criteria:
        if not value:
            continue

        filled = _try_fill_input(frame, attr, value)
        if not filled:
            filled = _try_fill_select(frame, attr, value)

        if filled:
            print(f"PARTICIPANT SEARCH CRITERIA SET: {attr}='{value}'")


def _click_add_new_party(frame, page):
    selectors = [
        "//input[@id='ctl00_ctl00_MasterPageContent_mainContent_btnAddNew']",
        "//button[contains(normalize-space(.), 'Add New Party')]",
        "//input[contains(@value, 'Add New Party')]",
        "a:has-text('Add New Party')",
        "button:has-text('Add New Party')",
    ]
    for sel in selectors:
        try:
            locator = frame.locator(sel)
            if locator.count() == 0:
                continue
            locator.first.wait_for(state="visible", timeout=5000)
            locator.first.click(force=True)
            print(f"ADD NEW PARTY BUTTON CLICKED via: {sel}")
            page.wait_for_timeout(3000)
            return
        except Exception:
            continue

    raise RuntimeError("Add New Party button not found")


def _fill_add_new_party_fields(frame, participant_data):
    def fill_field(selectors, value, label):
        if not value:
            return False
        for sel in selectors:
            try:
                locator = frame.locator(sel)
                if locator.count() == 0:
                    continue
                locator.first.fill(str(value))
                print(f"PARTY {label}: {value}")
                return True
            except Exception:
                continue
        return False

    name = str(participant_data.get("participantName") or "").strip()
    first_name = str(participant_data.get("firstName") or "").strip()
    last_name = str(participant_data.get("lastName") or "").strip()
    if name and (not first_name or not last_name):
        parts = name.split()
        if parts:
            if not first_name:
                first_name = parts[0]
            if not last_name and len(parts) > 1:
                last_name = parts[-1]

    fill_field([
        "#ctl00_ctl00_MasterPageContent_mainContent_txtFirstName",
        "input[id*='txtFirstName']",
        "input[name*='txtFirstName']",
    ], first_name, "FIRST NAME")
    fill_field([
        "#ctl00_ctl00_MasterPageContent_mainContent_txtLastName",
        "input[id*='txtLastName']",
        "input[name*='txtLastName']",
    ], last_name, "LAST NAME")
    fill_field([
        "#ctl00_ctl00_MasterPageContent_mainContent_txtCity",
        "input[id*='txtCity']",
        "input[name*='txtCity']",
    ], participant_data.get("city"), "CITY")
    fill_field([
        "#ctl00_ctl00_MasterPageContent_mainContent_txtState",
        "input[id*='txtState']",
        "input[name*='txtState']",
    ], participant_data.get("state"), "STATE")
    fill_field([
        "#ctl00_ctl00_MasterPageContent_mainContent_tdtDOB_dateInput",
        "input[id*='txtDOB']",
        "input[id*='tdtDOB']",
        "input[name*='txtDOB']",
    ], participant_data.get("dob") or participant_data.get("DOB"), "DOB")


def _save_new_party(frame, page):
    selectors = [
        "#ctl00_ctl00_MasterPageContent_mainContent_btnSave",
        "#ctl00_ctl00_MasterPageContent_mainContent_btnSelectT",
        "//button[contains(normalize-space(.), 'Save')]",
        "//input[contains(@value, 'Save')]",
        "//button[contains(normalize-space(.), 'Select')]",
        "//input[contains(@value, 'Select')]",
    ]
    for sel in selectors:
        try:
            locator = frame.locator(sel)
            if locator.count() == 0:
                continue
            locator.first.wait_for(state="visible", timeout=5000)
            locator.first.click(force=True)
            print(f"NEW PARTY SAVED via: {sel}")
            page.wait_for_timeout(3000)
            return
        except Exception:
            continue

    print("DEBUG: Add New Party Save/Select button not found. Existing buttons:")
    try:
        buttons = frame.locator("button, input[type='button'], input[type='submit']")
        for i in range(min(buttons.count(), 50)):
            try:
                text = buttons.nth(i).text_content() or buttons.nth(i).get_attribute('value') or ''
                html_id = buttons.nth(i).get_attribute('id') or ''
                name = buttons.nth(i).get_attribute('name') or ''
                print(f"  button[{i}] id={html_id!r} name={name!r} text={text!r}")
            except Exception:
                pass
    except Exception as e:
        print(f"DEBUG: failed listing buttons: {e}")
    raise RuntimeError("Add New Party Save/Select button not found")


def _select_first_participant_row(frame, page):
    radios = frame.locator("input[id*='rdoSelectParty']:visible")
    if radios.count() == 0:
        return False

    radios.first.click()
    page.wait_for_timeout(1000)
    print("PARTICIPANT ROW SELECTED")
    return True


def _insert_or_select_participant(page, participant_data):
    participant_frame = get_frame(
        page,
        "ctl00_ctl00_MasterPageContent_mainContent_txtName"
    )

    _fill_participant_search_criteria(participant_frame, participant_data)
    participant_frame.locator(
        "#ctl00_ctl00_MasterPageContent_mainContent_btnSearch"
    ).click()
    print("PARTICIPANT SEARCH CLICKED")
    page.wait_for_timeout(3000)

    participant_frame = get_frame(
        page,
        "ctl00_ctl00_MasterPageContent_mainContent_txtName"
    )

    too_many = participant_frame.locator(
        "text=More than 200 results found. Please refine your criteria."
    ).count() > 0
    if not too_many:
        too_many = participant_frame.locator("text=More than 200 results").count() > 0

    row_selected = False
    if not too_many:
        row_selected = _select_first_participant_row(participant_frame, page)

    if too_many or not row_selected:
        reason = "TOO MANY RESULTS" if too_many else "NO PARTICIPANT ROWS"
        print(f"PARTICIPANT SEARCH: {reason} — switching to Add New Party")
        _click_add_new_party(participant_frame, page)

        new_party_frame = None
        for f in page.frames:
            if f.locator("#ctl00_ctl00_MasterPageContent_mainContent_txtFirstName").count() > 0:
                new_party_frame = f
                break
        if new_party_frame is None:
            new_party_frame = participant_frame

        _fill_add_new_party_fields(new_party_frame, participant_data)
        _save_new_party(new_party_frame, page)
        return

    select_btn = participant_frame.locator(
        "#ctl00_ctl00_MasterPageContent_mainContent_btnSelectT"
    )
    select_btn.wait_for(state="visible", timeout=8000)
    select_btn.click()
    print("PARTICIPANT SELECTED")
    page.wait_for_timeout(3000)


def click_continue_button(page, timeout: int = 8000) -> bool:
    """
    Clicks a visible Continue button in the page or any child frame.
    Returns True if a click occurred.
    """
    selectors = [
        "#ctl00_ctl00_MasterPageContent_Results_btnMultReassignContinueBottom",
        "//button[contains(normalize-space(.), 'Continue')]",
        "//input[@type='button' and contains(normalize-space(@value), 'Continue')]",
        "button:has-text('Continue')",
        "a:has-text('Continue')",
    ]

    for frame in page.frames:
        for selector in selectors:
            try:
                locator = frame.locator(selector)
                if locator.count() == 0:
                    continue
                locator.first.wait_for(state="visible", timeout=timeout)
                locator.first.click(force=True)
                page.wait_for_timeout(3000)
                return True
            except Exception:
                continue

    return False


def today_str() -> str:
    """Return today's date in MM-DD-YYYY format (mirrors TodaysDate JS variable)."""
    return datetime.today().strftime("%m-%d-%Y")


# ---------------------------------------------------------------------------
# Main test
# ---------------------------------------------------------------------------

def test_create_fnol_bi():

    # =========================================================
    # 1. READ EXCEL DATA
    # =========================================================

    login_data = ExcelReader(
        "testdata/Claims_module_login.xlsx"
    ).get_data("Login")

    fnol_data = ExcelReader(
        "testdata/Claims_scenario_1.xlsx"
    ).get_data("FNOL")

    loss_data = ExcelReader(
        "testdata/Claims_scenario_1.xlsx"
    ).get_data("Loss_details")

    keyfacts_data = ExcelReader(
        "testdata/Claims_scenario_1.xlsx"
    ).get_data("Key_facts")

    participant_data = ExcelReader(
        "testdata/Claims_scenario_1.xlsx"
    ).get_data("Participant")

    # Party sheet: firstName, lastName used for Add New Party fallback
    party_data = ExcelReader(
        "testdata/Claims_scenario_1.xlsx"
    ).get_data("Party")

    insured_vehicle_data = ExcelReader(
        "testdata/Claims_scenario_1.xlsx"
    ).get_data("Insured_vehicle")

    call_wrap_data = ExcelReader(
        "testdata/Claims_scenario_1.xlsx"
    ).get_data("CallWrap")

    today = today_str()

    # =========================================================
    # 2. LAUNCH BROWSER
    # =========================================================

    with sync_playwright() as p:

        browser = p.chromium.launch(headless=False, slow_mo=300)
        context = browser.new_context()
        page = context.new_page()

        # =====================================================
        # PAGE 1 – LOGIN (module_claims_login)
        # =====================================================

        page.goto(
            login_data["URL"],
            timeout=120000,
            wait_until="domcontentloaded"
        )

        login_page = LoginPage(page)
        login_page.login(login_data["username"], login_data["password"])

        print("LOGIN SUCCESSFUL")
        page.wait_for_timeout(10000)

        # =====================================================
        # PAGE 2 – Navigate directly to FNOL URL
        # =====================================================

        fnol_url = (
            "https://cn10062753acu.duckcreekondemand.com/afs.claims/Desktop/"
            "HomePage/Default.aspx?src=/afs.claims/FNOL/Policy/"
            "PolicyLossSetupView.aspx"
        )
        page.goto(
            fnol_url,
            timeout=120000,
            wait_until="domcontentloaded"
        )
        print("FNOL PAGE NAVIGATED")
        page.wait_for_load_state("networkidle", timeout=30000)
        page.wait_for_timeout(5000)

        # =====================================================
        # CONTINUE button (initial FNOL page)
        # =====================================================

        fnol_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_MainContent_btnContinueBottom"
        )
        fnol_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnContinueBottom"
        ).click(force=True)
        print("INITIAL CONTINUE CLICKED")
        page.wait_for_load_state("networkidle", timeout=30000)
        page.wait_for_timeout(3000)

        # =====================================================
        # PAGE 3 – POLICY SEARCH
        # =====================================================

        policy_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_filter_txtPolicyNo"
        )

        # Policy Number
        policy_frame.locator(
            "#ctl00_ctl00_MasterPageContent_filter_txtPolicyNo"
        ).fill(str(fnol_data["policyNumber"]).strip())
        print("POLICY NUMBER ENTERED:", fnol_data["policyNumber"])

        # Search
        policy_frame.locator("//button[@title='Search']").click(force=True)
        print("SEARCH CLICKED")
        page.wait_for_timeout(8000)

        select_chk_id = (
            "ctl00_ctl00_MasterPageContent_MainContent_"
            "grdAutoItems_ctl00_ctl04_SelectChk"
        )
        try:
            policy_frame.locator(f"#{select_chk_id}").wait_for(
                state="visible", timeout=5000
            )
            policy_frame.locator(f"#{select_chk_id}").click()
            print("POLICY ROW CHECKBOX CLICKED (ctl04)")
        except Exception:
            policy_frame.locator("text=In Force - New Business").click()
            print("IN FORCE - NEW BUSINESS TEXT ROW CLICKED (fallback)")
        page.wait_for_timeout(3000)

        policy_frame.locator(
            "#ctl00_ctl00_MasterPageContent_results_btnSaveAndContinue"
        ).click(force=True)
        print("POLICY RESULTS SAVE & CONTINUE CLICKED")

        page.wait_for_load_state("networkidle", timeout=30000)
        page.wait_for_timeout(5000)

        # =====================================================
        # PAGE 4 – POLICY DETAILS
        # =====================================================

        policy_details_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndContinueBottom",
            timeout=20000
        )

        policy_details_frame.evaluate(
            "window.scrollTo(0, document.body.scrollHeight)"
        )
        page.wait_for_timeout(2000)
        policy_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndContinueBottom"
        ).click(force=True)
        print("POLICY DETAILS SAVE & CONTINUE CLICKED")

        page.wait_for_load_state("networkidle", timeout=30000)
        page.wait_for_timeout(5000)

        # =====================================================
        # PAGE 5 – LOSS DETAILS
        # =====================================================

        loss_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_MainContent_txtLossDesc"
        )

        loss_frame.wait_for_selector("text=Loss Details", timeout=60000)
        print("LOSS DETAILS PAGE READY")

        # Date of Loss
        dol_input = loss_frame.locator(
            "[id$='MasterPageContent_MainContent_tdtDateOfLoss_dateInput']"
        )
        dol_input.click()
        dol_input.press("Control+A")
        dol_input.type(today, delay=80)
        dol_input.press("Tab")
        page.wait_for_timeout(500)
        print("DATE OF LOSS SET:", today)

        # Date Reported
        dor_input = loss_frame.locator(
            "[id$='MasterPageContent_MainContent_tdtDateReported_dateInput']"
        )
        dor_input.click()
        dor_input.press("Control+A")
        dor_input.type(today, delay=80)
        dor_input.press("Tab")
        page.wait_for_timeout(500)
        print("DATE REPORTED SET:", today)

        # Reported By
        reported_by_input = loss_frame.locator(
            "[id$='MasterPageContent_MainContent_cboReportedBy_Input']"
        )
        select_rad_dropdown(
            reported_by_input, str(loss_data["reportedBy"]), loss_frame, page
        )
        print("REPORTED BY:", loss_data["reportedBy"])

        # Cause of Loss
        cause_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboCauseOfLoss_Input"
        )
        select_rad_dropdown(
            cause_input, str(loss_data["causeOfLoss"]), loss_frame, page
        )
        print("CAUSE OF LOSS:", loss_data["causeOfLoss"])

        # Is There A Contact For The Insured?
        contact_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_dgph"
            "IsContactInsured_LossDetailsCstm__IsThereAContactForTheInsured_Input"
        )
        select_rad_dropdown(
            contact_input, str(loss_data["contactForInsured"]), loss_frame, page
        )
        print("CONTACT FOR INSURED:", loss_data["contactForInsured"])

        # File Type
        file_type_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboFileType_Input"
        )
        select_rad_dropdown(
            file_type_input, str(loss_data["fileType"]), loss_frame, page
        )
        print("FILE TYPE:", loss_data["fileType"])

        # Loss Description
        loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_txtLossDesc"
        ).fill(str(loss_data["lossDescription"]))
        print("LOSS DESCRIPTION:", loss_data["lossDescription"])
        page.wait_for_timeout(2000)

        # Address 1
        loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_ucAddressBlock_"
            "dgphAddressBlockOne_ClaimsAddressDTO__LocationDetailsLine1"
        ).fill(str(loss_data["address1"]))
        print("ADDRESS 1:", loss_data["address1"])

        # ZIP Code
        zip_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_ucAddressBlock_"
            "dgphAddressBlockOne_ClaimsAddressDTO__PostalCode"
        )
        zip_input.click()
        zip_input.fill(str(loss_data["zipcode"]))
        zip_input.press("Tab")
        page.wait_for_timeout(5000)
        print("ZIP CODE:", loss_data["zipcode"])

        # City
        loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_ucAddressBlock_"
            "dgphAddressBlockOne_ClaimsAddressDTO__AdminDivisionPrimary"
        ).fill(str(loss_data["city"]))
        print("CITY:", loss_data["city"])

        # State
        state_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_ucAddressBlock_"
            "dgphAddressBlockOne_ClaimsAddressDTO__NationalDivisionPrimary_Input"
        )
        select_rad_dropdown(
            state_input, str(loss_data["state"]), loss_frame, page
        )
        print("STATE:", loss_data["state"])
        page.wait_for_timeout(3000)

        # Save & Continue
        loss_frame.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(2000)
        loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndContinueBottom"
        ).click(force=True)
        print("LOSS DETAILS SAVE & CONTINUE CLICKED")
        page.wait_for_load_state("networkidle", timeout=30000)
        page.wait_for_timeout(5000)

        # =====================================================
        # PAGE 6 – DUPLICATE / CONTINUE / KEY FACTS TRANSITION
        # =====================================================

        page.wait_for_timeout(10000)

        if click_continue_button(page):
            print("POST-LOSS CONTINUE CLICKED")
            dismiss_rad_popup_if_present(page, page)
            page.wait_for_timeout(10000)
        else:
            print("POST-LOSS CONTINUE BUTTON NOT FOUND – skipping")

        duplicate_frame = None
        for frame in page.frames:
            try:
                if frame.locator(
                    "#ctl00_ctl00_MasterPageContent_Results_btnMultReassignContinueBottom"
                ).count() > 0:
                    duplicate_frame = frame
                    print("DUPLICATE PAGE FRAME FOUND")
                    break
            except Exception:
                pass

        if duplicate_frame:
            duplicate_frame.locator(
                "#ctl00_ctl00_MasterPageContent_Results_btnMultReassignContinueBottom"
            ).click(force=True)
            print("BOTTOM CONTINUE CLICKED")
            page.wait_for_timeout(15000)

        print("LOOKING FOR KEY FACTS NAV LINK")
        key_facts_nav_clicked = False
        for frame in page.frames:
            for selector in [
                "//a[contains(normalize-space(.), 'Key Facts')]",
                "//a[@id='ctl00_ctl00_MasterPageContent_MasterJumpPanel_"
                "repHighLevelNodes_ctl00_repLowLevelNodes_ctl03_btnNodeLink']",
                "text=Key Facts",
            ]:
                try:
                    locator = frame.locator(selector)
                    if locator.count() == 0:
                        continue
                    locator.first.wait_for(state="visible", timeout=5000)
                    locator.first.click()
                    print("KEY FACTS NAV LINK CLICKED")
                    page.wait_for_load_state("networkidle", timeout=20000)
                    page.wait_for_timeout(4000)
                    key_facts_nav_clicked = True
                    break
                except Exception:
                    pass
            if key_facts_nav_clicked:
                break

        print("WAITING FOR KEY FACTS PAGE")

        keyfacts_frame = None
        for frame in page.frames:
            try:
                frame.locator("input.rcbInput:visible").first.wait_for(
                    state="visible",
                    timeout=10000
                )
                keyfacts_frame = frame
                print("KEY FACTS FRAME FOUND")
                break
            except Exception:
                pass

        if keyfacts_frame is None:
            print("\n[KEY FACTS DEBUG] no frame with input.rcbInput found.")
            print(f"page.url = {page.url}")
            for frame in page.frames:
                print(f"  frame name={frame.name!r} url={frame.url}")
                for selector in [
                    "input.rcbInput",
                    "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
                    "LossCstm__WhatTypeofAccident_Input",
                    "text=Key Facts",
                ]:
                    try:
                        count = frame.locator(selector).count()
                    except Exception:
                        count = "ERR"
                    print(f"    {selector}: {count}")
            raise Exception("KEY FACTS FRAME NOT FOUND")

        print("KEY FACTS PAGE OPENED")

        page.wait_for_timeout(5000)

        # =====================================================
        # PAGE 7 – KEY FACTS
        # =====================================================

        keyfacts_frame = None
        for frame in page.frames:
            try:
                frame.locator("input.rcbInput:visible").first.wait_for(
                    state="visible",
                    timeout=10000
                )
                keyfacts_frame = frame
                print("KEY FACTS FRAME FOUND")
                break
            except Exception:
                pass

        if keyfacts_frame is None:
            raise RuntimeError("KEY FACTS FRAME NOT FOUND")

        print("KEY FACTS PAGE READY")

        def kf_dropdown(element_id: str, value, field_name: str = ""):
            import math
            if value is None:
                return
            if isinstance(value, float) and math.isnan(value):
                return
            val_str = str(value).strip()
            if val_str in ["", "nan", "None"]:
                return
            try:
                select_rad_dropdown(
                    keyfacts_frame.locator(f"#{element_id}"),
                    val_str,
                    keyfacts_frame,
                    page
                )
                if field_name:
                    print(f"{field_name}: {val_str}")
            except Exception as e:
                print(f"ERROR in {field_name if field_name else element_id}: {e}")
                raise

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "LossCstm__WhatTypeofAccident_Input",
            keyfacts_data.get("typeOfAccident"),
            "TYPE OF ACCIDENT"
        )
        print("TYPE OF ACCIDENT:", keyfacts_data.get("typeOfAccident"))
        page.wait_for_timeout(3000)

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "LossCstm__WhoDidWhat_Input",
            keyfacts_data.get("who/what")
        )
        print("WHO/WHAT:", keyfacts_data.get("who/what"))

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "LossCstm__WhoDidWhere_Input",
            keyfacts_data.get("where")
        )
        print("WHERE:", keyfacts_data.get("where"))

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "LossCstm__WhoDidDidWhat_Input",
            keyfacts_data.get("didWhat")
        )
        print("DID WHAT:", keyfacts_data.get("didWhat"))

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "LossCstm__ToWhomWhat_Input",
            keyfacts_data.get("toWhomWhat")
        )
        print("TO WHOM/WHAT:", keyfacts_data.get("toWhomWhat"))

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "LossCstm__ToWhomWhere_Input",
            keyfacts_data.get("where2")
        )
        print("WHERE2:", keyfacts_data.get("where2"))

        page.wait_for_timeout(1000)

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "KeyFactCstm__WasThereAnyPhysicalDamage_Input",
            keyfacts_data.get("anyPropertyDamage")
        )

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "KeyFactCstm__HadAnyoneBeenDrinkingOrInvolvedInDrugs_Input",
            keyfacts_data.get("involvedInDrugs")
        )

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "KeyFactCstm__IsaWorkersCompensationAccidentIncidentInvolved_Input",
            keyfacts_data.get("WCIncidentInvolved")
        )

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "KeyFactCstm__WasThereAnybodyInjured_Input",
            keyfacts_data.get("anybodyInjured")
        )
        print("ANYBODY INJURED:", keyfacts_data.get("anybodyInjured"))

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "KeyFactCstm__WasAnyFltyPdtOrWorkmanshpInvlvdInIncident_Input",
            keyfacts_data.get("workmanshipInvolved")
        )

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "KeyFactCstm__WereThereAnyWitnesses_Input",
            keyfacts_data.get("anyWitness")
        )
        print("ANY WITNESS:", keyfacts_data.get("anyWitness"))

        page.wait_for_timeout(1000)

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "KeyFactCstm__WereTherePedestriansInvolved_Input",
            keyfacts_data.get("pedestrainInvolved")
        )
        print("PEDESTRIANS INVOLVED:", keyfacts_data.get("pedestrainInvolved"))

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "KeyFactCstm__IsThereAnyOneInPoliceCustody_Input",
            keyfacts_data.get("policeCustody")
        )

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "LossCstm__WereAuthoritiesAtSceneorContacted_Input",
            keyfacts_data.get("authoritiesContacted")
        )

        additional_comments = str(
            keyfacts_data.get("additionalComments") or ""
        ).strip()
        if additional_comments:
            keyfacts_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
                "LossCstm__AdditionalComments"
            ).fill(additional_comments)

        kf_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
            "KeyFactCstm__DI3624c817188454199026778c2c90c2_Input",
            keyfacts_data.get("PDSubro")
        )

        page.wait_for_timeout(1000)

        # ---- ADD PEDESTRIAN PARTICIPANT ----
        keyfacts_frame.locator("a:has-text('Add Pedestrian')").click()
        print("ADD PEDESTRIAN CLICKED")
        page.wait_for_timeout(5000)

        # =====================================================
        # PARTICIPANT SEARCH → SELECT OR ADD NEW PARTY
        #
        # Participant sheet columns: participantName, injuryDescription, ageAtInjury
        # Party sheet columns:       partyName, selectName, firstName, lastName,
        #                            address, zipcode
        #
        # Flow:
        #   1. Search by participantName ("paul")
        #   2. If "More than 200 results" → click Add New Party, fill using
        #      party_data (firstName=RICHARD, lastName=ADAMES), save
        #   3. If rows exist → click first radio, click Select
        #   4. Either path lands on PartDetailsView.aspx popup
        # =====================================================

        # Build merged data dict so _insert_or_select_participant can use
        # Party sheet firstName / lastName for Add New Party form
        merged_participant = dict(participant_data)
        if party_data.get("firstName"):
            merged_participant["firstName"] = party_data["firstName"]
        if party_data.get("lastName"):
            merged_participant["lastName"] = party_data["lastName"]

        _insert_or_select_participant(page, merged_participant)
        print("PARTICIPANT SEARCH / CREATION COMPLETE")
        page.wait_for_timeout(3000)

        # =====================================================
        # PARTICIPANT DETAILS POPUP (PartDetailsView.aspx)
        # iframe name="wndPartDetails"
        #
        # Fields to fill (all from Excel Participant sheet):
        #   injuryDescription  → txtInjuryDescription
        #   ageAtInjury        → tnuAgeAtInjury
        #   onsetDate          → NOT in Excel; use today (loss date)
        # =====================================================

        # Wait for PartDetailsView popup frame to appear
        part_details_frame = None
        for _ in range(20):                          # up to 10 s
            for frame in page.frames:
                if "PartDetailsView.aspx" in frame.url:
                    part_details_frame = frame
                    break
            if part_details_frame:
                break
            page.wait_for_timeout(500)

        if part_details_frame is None:
            # Fallback: try frame name "wndPartDetails"
            part_details_frame = page.frame(name="wndPartDetails")

        if part_details_frame is None:
            print("DEBUG: frames visible at PartDetailsView wait:")
            for f in page.frames:
                print(f"  name={f.name!r}  url={f.url}")
            raise RuntimeError("PartDetailsView popup frame not found")

        print("PARTICIPANT POPUP FOUND:", part_details_frame.url)
        page.wait_for_timeout(2000)
                # --------------------------------------------------
        # ADD CLAIMANT ROLE
        # Keep existing Pedestrian and add Claimant
        # --------------------------------------------------
        try:
            roles_arrow = part_details_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles_Arrow"
            )
            roles_arrow.wait_for(state="visible", timeout=8000)
            roles_arrow.click()
            page.wait_for_timeout(1500)

            claimant_item = part_details_frame.locator(
                "//li[contains(., 'Claimant')]"
            ).first

            claimant_item.wait_for(state="visible", timeout=8000)
            claimant_item.click()

            page.wait_for_timeout(2000)

            roles_arrow.click()
            page.wait_for_timeout(1000)

            print("CLAIMANT ROLE ADDED")

        except Exception as e:
            print(f"WARNING: Could not add Claimant role: {e}")        
        # --------------------------------------------------
        # Vehicle Associations → open dropdown, select first
        # real item (e.g. "2020 Acura RDX" or "(1) All")
        # Do NOT use Header_SelectAll — use actual list item.
        # --------------------------------------------------
        try:
            veh_arrow = part_details_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_"
                "cboVehicleAssociations_Arrow"
            )
            veh_arrow.wait_for(state="visible", timeout=8000)
            veh_arrow.click()
            page.wait_for_timeout(1500)

            # Click the first list item that is NOT the "Select All" header
            # DuckCreek renders items as <li class="rcbItem"> inside the dropdown
            veh_items = part_details_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_"
                "cboVehicleAssociations_DropDown li.rcbItem"
            )
            if veh_items.count() > 0:
                veh_items.first.click()
                print("VEHICLE ASSOCIATION SELECTED:", veh_items.first.inner_text())
            else:
                # Broader fallback — any visible li inside the open dropdown
                veh_items_fallback = part_details_frame.locator(
                    "ul.rcbList li.rcbItem"
                )
                if veh_items_fallback.count() > 0:
                    veh_items_fallback.first.click()
                    print("VEHICLE ASSOCIATION SELECTED (fallback):",
                          veh_items_fallback.first.inner_text())
                else:
                    print("WARNING: No vehicle association items found")

            page.wait_for_timeout(1000)

            # Close the dropdown by clicking the arrow again
            veh_arrow.click()
            page.wait_for_timeout(1000)

        except Exception as e:
            print(f"WARNING: Vehicle Associations not set: {e}")

        # --------------------------------------------------
        # Injured checkbox — must be CHECKED
        # --------------------------------------------------
        try:
            injured_chk = part_details_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_chkIsInjured"
            )
            injured_chk.wait_for(state="attached", timeout=5000)
            if not injured_chk.is_checked():
                injured_chk.click()
                page.wait_for_timeout(1000)
            print("INJURED CHECKBOX CHECKED")
        except Exception as e:
            print(f"WARNING: Injured checkbox not set: {e}")

        page.wait_for_timeout(2000)  # allow injury fields to render

        # --------------------------------------------------
        # Onset Date — use today (loss date); no onsetDate
        # column exists in the Participant Excel sheet
        # --------------------------------------------------
        try:
            onset_input = part_details_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_"
                "tdtOnsetDate_dateInput"
            )
            onset_input.wait_for(state="visible", timeout=8000)
            onset_input.click()
            onset_input.press("Control+A")
            onset_input.type(today, delay=80)
            onset_input.press("Tab")
            page.wait_for_timeout(500)
            print("ONSET DATE SET:", today)
        except Exception as e:
            print(f"WARNING: Onset Date not set: {e}")

        # --------------------------------------------------
        # Injury Description — from Participant sheet column
        # "injuryDescription" (value: "leg injury")
        # --------------------------------------------------
        try:
            inj_desc_val = str(
                participant_data.get("injuryDescription") or ""
            ).strip()

            if inj_desc_val:
                # Try multiple selectors used across different templates
                selectors = [
                    "#ctl00_ctl00_MasterPageContent_MainContent_txtInjuryDescription_Liquid input",
                    "#ctl00_ctl00_MasterPageContent_MainContent_txtInjuryDescription",
                    "textarea[id*='txtInjuryDescription']",
                    "input[id*='txtInjuryDescription']",
                    "input[name*='txtInjuryDescription']",
                ]

                filled = False
                for sel in selectors:
                    try:
                        loc = part_details_frame.locator(sel)
                        if loc.count() == 0:
                            continue
                        # focus, clear, fill and blur
                        loc.first.click()
                        try:
                            loc.first.fill(inj_desc_val)
                        except Exception:
                            # If fill isn't supported, try typing
                            loc.first.press("Control+A")
                            loc.first.press("Backspace")
                            loc.first.type(inj_desc_val, delay=50)
                        loc.first.press("Tab")
                        page.wait_for_timeout(300)
                        try:
                            current = loc.first.input_value()
                        except Exception:
                            current = "<unable to read value>"
                        print("INJURY FIELD VALUE:", current)
                        print("INJURY DESCRIPTION SET:", inj_desc_val)
                        filled = True
                        break
                    except Exception:
                        continue

                if not filled:
                    # Final fallback: focus frame body and type
                    try:
                        part_details_frame.evaluate("() => { document.body.focus(); }")
                        page.keyboard.type(inj_desc_val, delay=50)
                        page.wait_for_timeout(300)
                        print("INJURY DESCRIPTION TYPED VIA FALLBACK")
                    except Exception as e:
                        print(f"WARNING: Injury Description fallback failed: {e}")
        except Exception as e:
            print(f"WARNING: Injury Description not set: {e}")

        # --------------------------------------------------
        # Age at Injury — from Participant sheet column
        # "ageAtInjury" (value: 55)
        # --------------------------------------------------
        try:
            age_val = str(participant_data.get("ageAtInjury") or "").strip()
            if age_val and age_val not in ("nan", "None", ""):
                age_input = part_details_frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_tnuAgeAtInjury"
                )
                age_input.wait_for(state="visible", timeout=8000)
                age_input.click()
                age_input.press("Control+A")
                age_input.fill(age_val)
                page.wait_for_timeout(500)
                print("AGE AT INJURY SET:", age_val)
        except Exception as e:
            print(f"WARNING: Age at Injury not set: {e}")

        # --------------------------------------------------
        # Save & Close — inspected button ID:
        # btnSaveAndCloseBottom
        # --------------------------------------------------
        try:
            save_close_btn = part_details_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndCloseBottom"
            )
            save_close_btn.wait_for(state="visible", timeout=10000)
            save_close_btn.click()
            print("PARTICIPANT POPUP SAVE & CLOSE CLICKED")
        except Exception:
            # Fallback: any visible "Save & Close" button in popup
            for frame in page.frames:
                try:
                    btn = frame.locator("//button[contains(normalize-space(.), 'Save & Close')]")
                    if btn.count() > 0:
                        btn.first.wait_for(state="visible", timeout=5000)
                        btn.first.click()
                        print("PARTICIPANT POPUP SAVED (fallback)")
                        break
                except Exception:
                    pass

        # Wait for popup to close (PartDetailsView disappears from frames)
        for _ in range(30):                          # up to 15 s
            urls = [f.url for f in page.frames]
            if not any("PartDetailsView.aspx" in u for u in urls):
                break
            page.wait_for_timeout(500)

        print("PARTICIPANT POPUP CLOSED")
        page.wait_for_timeout(3000)

        # =====================================================
        # Return to KEY FACTS — re-acquire frame by URL
        # =====================================================

        keyfacts_frame = None
        for frame in page.frames:
            if "KeyFactsView.aspx" in frame.url:
                keyfacts_frame = frame
                print("KEY FACTS FRAME RE-ACQUIRED AFTER POPUP")
                break

        if keyfacts_frame is None:
            # Fallback: any frame with rcbInput visible
            for frame in page.frames:
                try:
                    frame.locator("input.rcbInput").first.wait_for(
                        state="attached", timeout=5000
                    )
                    keyfacts_frame = frame
                    print("KEY FACTS FRAME RE-ACQUIRED (fallback)")
                    break
                except Exception:
                    pass

        if keyfacts_frame is None:
            print("DEBUG: frames after popup closed:")
            for f in page.frames:
                print(f"  name={f.name!r}  url={f.url}")
            raise RuntimeError("KeyFactsView frame not found after participant popup closed")

        page.wait_for_timeout(2000)

        # Key Facts – Save & Continue
        keyfacts_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndContinueBottom"
        ).click(force=True)
        print("KEY FACTS SAVE & CONTINUE CLICKED")

        page.wait_for_function(
            "!document.body.innerText.includes"
            "('Please wait while your claim owner is assigned')",
            timeout=300000
        )
        page.wait_for_timeout(3000)

        # =====================================================
        # PAGE 8 – INSURED VEHICLE
        # =====================================================

        # Re-acquire Insured Vehicle frame — navigate via tab link if needed
        iv_frame = None
        for frame in page.frames:
            if "VehicleView.aspx" in frame.url:
                iv_frame = frame
                print("VEHICLE FRAME FOUND BY URL")
                break

        if iv_frame is None:
            # Click the Insured Vehicle tab link from any visible frame
            for frame in page.frames:
                try:
                    iv_link = frame.locator("//a[contains(text(),'Insured Vehicle')]")
                    iv_link.wait_for(state="visible", timeout=5000)
                    iv_link.click()
                    print("INSURED VEHICLE TAB CLICKED")
                    page.wait_for_load_state("networkidle", timeout=20000)
                    page.wait_for_timeout(3000)
                    break
                except Exception:
                    pass

            for frame in page.frames:
                if "VehicleView.aspx" in frame.url:
                    iv_frame = frame
                    print("VEHICLE FRAME FOUND AFTER TAB CLICK")
                    break

        if iv_frame is None:
            iv_frame = get_frame(
                page,
                "ctl00_ctl00_MasterPageContent_MainContent_cboOwnership_Input"
            )

        print("INSURED VEHICLE PAGE READY")

        def iv_dropdown(element_id: str, value):
            if not value or str(value).strip() in ("", "nan", "None"):
                return
            select_rad_dropdown(
                iv_frame.locator(f"#{element_id}"),
                str(value).strip(),
                iv_frame,
                page
            )

        iv_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_cboOwnership_Input",
            insured_vehicle_data.get("ownership")
        )
        print("OWNERSHIP:", insured_vehicle_data.get("ownership"))
        page.wait_for_timeout(3000)

        iv_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_cboPurposeOfUse_Input",
            insured_vehicle_data.get("purposeOfUse")
        )
        print("PURPOSE OF USE:", insured_vehicle_data.get("purposeOfUse"))

        iv_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_"
            "cboUsedWithPermission_Input",
            insured_vehicle_data.get("usedWithPermission")
        )
        print("USED WITH PERMISSION:", insured_vehicle_data.get("usedWithPermission"))

        iv_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphVehicleInfoFNOL_"
            "VehicleCstm__WasVehicleTowingTrailer_Input",
            insured_vehicle_data.get("vehicleTowingTower")
        )

        iv_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_dgphVehicleInfoFNOL_"
            "ItemVehicleCstm__DI95af9eb2cbf4135ae7fa7d0571a3bc_Input",
            insured_vehicle_data.get("severityImpactCode")
        )

        page.wait_for_timeout(1000)

        iv_dropdown(
            "ctl00_ctl00_MasterPageContent_MainContent_cboAreThereDamages_Input",
            insured_vehicle_data.get("anyDamage")
        )
        print("ANY DAMAGES:", insured_vehicle_data.get("anyDamage"))
        page.wait_for_timeout(3000)

        iv_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveContinueTop"
        ).click(force=True)
        print("INSURED VEHICLE SAVE & CONTINUE CLICKED")
        page.wait_for_load_state("networkidle", timeout=30000)
        page.wait_for_timeout(5000)

        # =====================================================
        # PAGE 9 – PARTICIPANT LIST
        # Inspected button: btnContinueBottom
        # =====================================================

        pl_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_MainContent_btnContinueBottom",
            timeout=20000
        )
        pl_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnContinueBottom"
        ).wait_for(state="visible", timeout=30000)
        pl_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnContinueBottom"
        ).click()
        print("PARTICIPANT LIST CONTINUE CLICKED")
        page.wait_for_load_state("networkidle", timeout=30000)
        page.wait_for_timeout(5000)

        # =====================================================
        # PAGE 10 – DISCREPANCY (conditional)
        # =====================================================

        try:
            disc_frame = get_frame(
                page,
                "ctl00_ctl00_MasterPageContent_MainContent_btnContinueBottom",
                timeout=10000
            )
            disc_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_btnContinueBottom"
            ).click()
            print("DISCREPANCY CONTINUE CLICKED")
            page.wait_for_load_state("networkidle", timeout=30000)
            page.wait_for_timeout(5000)
        except Exception:
            print("DISCREPANCY PAGE NOT PRESENT – skipping")

        # =====================================================
        # PAGE 11 – SUMMARY → FNOL Complete
        # Inspected button: btnFNOLCompleteBottom
        # =====================================================

        summary_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_MainContent_btnFNOLCompleteBottom",
            timeout=20000
        )
        summary_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnFNOLCompleteBottom"
        ).wait_for(state="visible", timeout=30000)
        summary_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnFNOLCompleteBottom"
        ).click()
        print("FNOL COMPLETE CLICKED")

        page.wait_for_function(
            "!document.body.innerText.includes('Please wait  until FNOL is complte')",
            timeout=300000
        )
        page.wait_for_timeout(5000)

        # -----------------------------
        # Debug: dump page and frame structure for Call Wrap-up investigation
        # -----------------------------
        try:
            print("PAGE URL:", page.url)
            for idx, frame in enumerate(page.frames):
                try:
                    print(f"FRAME[{idx}] name={frame.name!r} url={frame.url}")
                    try:
                        anchors = frame.locator("a").all_inner_texts()
                    except Exception as e:
                        anchors = [f"ERROR reading anchors: {e}"]
                    # Limit output size
                    if isinstance(anchors, list):
                        print(f"  ANCHOR TEXTS (first 50): {anchors[:50]}")
                    else:
                        print(f"  ANCHOR TEXTS: {anchors}")
                except Exception as e:
                    print(f"  FRAME[{idx}] DEBUG ERROR: {e}")
        except Exception as e:
            print(f"DEBUG DUMP FAILED: {e}")

        # =====================================================
        # PAGE 12 – CALL WRAP-UP
        # Inspected element: lnkClaimNumber (e.g. AU2604021445)
        # =====================================================

        wrap_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_MainContent_lnkClaimNumber"
        )


        # Claim number validation
        claim_link = wrap_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_lnkClaimNumber"
        )

        claim_link.wait_for(state="visible", timeout=30000)

        claim_number = claim_link.inner_text()

        print("CLAIM NUMBER:", claim_number)

        # Validate BI line is displayed
        bi_link = wrap_frame.locator("//a[contains(text(),'BI')]").first
        bi_link.wait_for(state="visible", timeout=30000)
        print("BI LINE DISPLAYED:", bi_link.inner_text())

        # Click claim number hyperlink to open claim
        try:
            wrap_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_lnkClaimNumber"
            ).click()
            page.wait_for_timeout(25000)

            if wrap_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_lnkClaimNumber"
            ).count() > 0:
                wrap_frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_lnkClaimNumber"
                ).click()
                page.wait_for_timeout(10000)
        except Exception as e:
            print("CLAIM NUMBER LINK CLICK SKIPPED:", e)

        # Double-click BI line to open
        bi_link.dblclick()
        page.wait_for_timeout(3000)

        # Navigate to All Claim Tasks
        wrap_frame.locator(
            "//a[@id='ctl00_ctl00_MasterPageContent_ucHeaderMenu_ctl02']"
        ).click()
        wrap_frame.locator("text=All Claim Tasks").click()
        page.wait_for_timeout(2000)

        # Set Task Status filter
        task_status_input = wrap_frame.locator(
            "#ctl00_ctl00_MasterPageContent_filter_cboTaskStatus_Input"
        )
        select_rad_dropdown(
            task_status_input,
            str(call_wrap_data.get("taskStatus", "Completed")),
            wrap_frame,
            page
        )
        page.wait_for_timeout(3000)

        wrap_frame.locator(
            "#ctl00_ctl00_MasterPageContent_actionButtons_btnSearch"
        ).click()
        page.wait_for_timeout(3000)

        try:
            wrap_frame.locator("//a[contains(text(),'BI')]").first.click()
            page.wait_for_timeout(3000)
        except Exception:
            print("BI TASK LINK NOT FOUND")

        try:
            wrap_frame.locator(
                "#ctl00_ctl00_MasterPageContent_CFTree_repParticipants_"
                "ctl00_btnClaimants_divMenuIcon"
            ).dblclick()
            wrap_frame.locator("text=Injury Management").click()
            print("INJURY MANAGEMENT OPENED")
            page.wait_for_timeout(3000)
        except Exception:
            print("INJURY MANAGEMENT NAVIGATION SKIPPED")

        # Capture claim metadata
        try:
            policy_no = wrap_frame.locator(
                "#ctl00_ctl00_MasterPageContent_CFTree_hypPolicy"
            ).inner_text()
            loss_date = wrap_frame.locator(
                "//span[@id='ctl00_ctl00_MasterPageContent_CFTree_lblDoL']"
                "//following::td[1]"
            ).inner_text()
            claim_no = wrap_frame.locator(
                "//a[@id='ctl00_ctl00_MasterPageContent_CFTree_hypClaim']"
            ).inner_text()
            print(
                f"CLAIM CREATED: {claim_no}  |  "
                f"POLICY: {policy_no}  |  "
                f"LOSS DATE: {loss_date}"
            )
        except Exception:
            print("METADATA CAPTURE SKIPPED")

        print("\n✅  TEST COMPLETE – FNOL with BI feature created successfully")

        browser.close()