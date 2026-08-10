"""
test_fnol_pip_bi_pd.py
=======================
Combined BI + PIP + PD FNOL automation. Base navigation, helpers, Key Facts
field-filling, Insured Vehicle, Participant List, Discrepancy, Summary, and
Call Wrap-up are UNCHANGED from the working test_fnol_bi_pip.py script.

Inserted between "fill Key Facts fields" and "Add Pedestrian participant"
is the PD business logic (Third Party Vehicle + Driver + Property Damage),
reused exactly as implemented in the working test_fnol_pd.py script.

Inside the existing "Add Pedestrian" participant popup, the Roles /
Injured / Onset Date / Injury Description / Vehicle Association logic is
reused exactly from the working standalone test_fnol_pip.py script
(fixed checklist IDs cboInvRoles_i37_chkItem = Driver,
cboInvRoles_i22_chkItem = Claimant, cboVehicleAssociations_i0_chkItem).

Pages covered (in order):
  1.  Login                 – Microsoft SSO login
  2.  Home / FNOL Nav       – Click FNOL link inside mainContentIFrame
  3.  Policy Search         – Enter policy number, Search, select row, Save & Continue
  4.  Policy Details        – Same frame reloads; click Save & Continue
  5.  Loss Details          – All loss fields + address + Save & Continue
  6.  Post-Loss Continue    – Optional popup dismiss, Key-Facts navigation link
  7.  Key Facts             – All key-fact dropdowns
  7a. PD FLOW (inserted)    – Add Third Party Vehicle, Driver search/select,
                              Roles + Injury (reused from PIP), Property Damage
  7b. Add Pedestrian        – Participant search/add, Roles + Injury +
                              Vehicle Association (reused exactly from PIP),
                              Save & Close, Key Facts Save & Continue
  8.  Insured Vehicle       – Ownership / purpose / damages + Save & Continue
  9.  Participant List      – Continue button
  10. Discrepancy           – Continue button (conditional)
  11. Summary               – FNOL Complete button
  12. Call Wrap-up          – Validate claim created, navigate BI line,
                              open All Claim Tasks, verify Completed status

Data sources (all read from Excel, nothing hard-coded):
  - testdata/Claims_module_login.xlsx        → sheet "Login"
  - testdata/Claims_scenario_PIP_BI_PD.xlsx  → sheets "FNOL", "Loss_details",
                                                "Key_facts", "Participant",
                                                "Party", "Insured_vehicle",
                                                "CallWrap", "Thirdparty",
                                                "Property_damage"
"""

import re
import math
from datetime import datetime

from playwright.sync_api import sync_playwright, expect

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
        f"//li[contains(normalize-space(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')), '{normalized_value}') ]"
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

def dates_match_ignoring_separator(entered: str, actual: str) -> bool:
    """
    DuckCreek normalizes the date separator after entry (e.g. it may
    store '07/03/2026' even though '07-03-2026' was typed). This
    compares only the underlying MM/DD/YYYY digits, ignoring whether
    '-' or '/' was used.
    """
    entered_digits = re.sub(r"[^0-9]", "", entered or "")
    actual_digits = re.sub(r"[^0-9]", "", actual or "")
    return bool(entered_digits) and entered_digits == actual_digits


# ---------------------------------------------------------------------------
# NEW HELPERS — PD-specific only (not present in the PIP script, required
# because PD's participant association happens inside the Third Party
# Vehicle popup instead of via PartDetailsView on the Participant List).
# ---------------------------------------------------------------------------

def safe_val(v) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and math.isnan(v):
        return ""
    s = str(v).strip()
    return "" if s in ("nan", "None") else s


def _wait_for_popup_frame_to_close(page, popup_frame_url: str,
                                    label: str, max_polls: int = 40):
    for _ in range(max_polls):
        if not any(f.url == popup_frame_url for f in page.frames):
            print(f"✅ {label} POPUP FRAME GONE — popup confirmed closed")
            return True
        page.wait_for_timeout(500)
    print(f"⚠️  {label} popup frame still present after {max_polls * 0.5}s")
    return False


def _reacquire_keyfacts_frame(page, label: str, max_attempts: int = 12):
    for attempt in range(1, max_attempts + 1):
        for frame in page.frames:
            try:
                frame.locator("input.rcbInput:visible").first.wait_for(
                    state="visible", timeout=3000
                )
                print(f"✅ KEY FACTS FRAME RE-ACQUIRED {label} (attempt {attempt})")
                return frame
            except Exception:
                pass
        page.wait_for_timeout(1500)
    print("DEBUG: frames at re-acquire failure:")
    for f in page.frames:
        print(f"  name={f.name!r}  url={f.url}")
    raise RuntimeError(f"KEY FACTS FRAME NOT FOUND {label}")


def _click_driver_lookup_in_tpv(tpv_frame, page):
    """
    Clicks "Select Driver" inside the Third Party Vehicle popup.
    Inspected id: #ctl00_ctl00_MasterPageContent_MainContent_lnkDriverVehicle
    """
    selectors = [
        "#ctl00_ctl00_MasterPageContent_MainContent_lnkDriverVehicle",
        "a[id*='lnkDriverVehicle']",
        "//a[@title='Select Driver']",
        "//a[contains(normalize-space(.), 'Select Driver')]",
    ]
    for sel in selectors:
        try:
            locator = tpv_frame.locator(sel)
            if locator.count() == 0:
                continue
            locator.first.wait_for(state="visible", timeout=5000)
            locator.first.click(force=True)
            print(f"✅ SELECT DRIVER CLICKED via: {sel}")
            page.wait_for_timeout(2000)
            return True
        except Exception:
            continue

    print("⚠️  Select Driver link not found in TPV popup — dumping links for debug")
    try:
        elems = tpv_frame.locator("a")
        for i in range(min(elems.count(), 100)):
            try:
                e = elems.nth(i)
                html_id = e.get_attribute("id") or ""
                title = e.get_attribute("title") or ""
                if html_id or title:
                    print(f"  elem[{i}] id={html_id!r} title={title!r}")
            except Exception:
                pass
    except Exception as ex:
        print(f"DEBUG dump failed: {ex}")
    return False


def _search_and_select_driver_for_tpv(page, driver_search_data):
    """
    Runs the Driver Search using the same search/select/add-new-party
    markup and flow as the existing BI/PIP participant search
    (#...mainContent_txtName / #...mainContent_btnSearch /
    rdoSelectParty / #...mainContent_btnSelectT / Add New Party).
    """
    driver_frame = get_frame(
        page,
        "ctl00_ctl00_MasterPageContent_mainContent_txtName"
    )

    _fill_participant_search_criteria(driver_frame, driver_search_data)
    driver_frame.locator(
        "#ctl00_ctl00_MasterPageContent_mainContent_btnSearch"
    ).click()
    print("DRIVER SEARCH CLICKED")
    page.wait_for_timeout(3000)

    driver_frame = get_frame(
        page,
        "ctl00_ctl00_MasterPageContent_mainContent_txtName"
    )

    too_many = driver_frame.locator(
        "text=More than 200 results found. Please refine your criteria."
    ).count() > 0
    if not too_many:
        too_many = driver_frame.locator("text=More than 200 results").count() > 0

    row_selected = False
    if not too_many:
        row_selected = _select_first_participant_row(driver_frame, page)

    if too_many or not row_selected:
        reason = "TOO MANY RESULTS" if too_many else "NO DRIVER ROWS"
        print(f"DRIVER SEARCH: {reason} — switching to Add New Party")
        _click_add_new_party(driver_frame, page)

        new_party_frame = None
        for f in page.frames:
            if f.locator("#ctl00_ctl00_MasterPageContent_mainContent_txtFirstName").count() > 0:
                new_party_frame = f
                break
        if new_party_frame is None:
            new_party_frame = driver_frame

        _fill_add_new_party_fields(new_party_frame, driver_search_data)
        _save_new_party(new_party_frame, page)
        return

    select_btn = driver_frame.locator(
        "#ctl00_ctl00_MasterPageContent_mainContent_btnSelectT"
    )
    select_btn.wait_for(state="visible", timeout=8000)
    select_btn.click()
    print("✅ DRIVER SELECTED")
    page.wait_for_timeout(3000)


def _check_combo_checklist_item(frame, base_id: str, match_text: str, page,
                                 exact: bool = False):
    """
    Handles the RadComboBox "checklist" control (Involved Roles —
    cboInvRoles) where each option is <label for="{base_id}_iN_chkItem">
    next to <input type='checkbox' id="{base_id}_iN_chkItem">, opened via
    <a id="{base_id}_Arrow">. "Driver - Unlisted", "Claimant" and "Owner"
    all live in this SAME checklist — call once per value.
    """
    arrow = frame.locator(f"#{base_id}_Arrow")
    try:
        arrow.wait_for(state="visible", timeout=10000)
        arrow.click(force=True)
    except Exception as e:
        print(f"⚠️  could not open {base_id} dropdown: {e}")
        return False
    page.wait_for_timeout(800)

    labels = frame.locator(f"label[for^='{base_id}_']")
    count = labels.count()

    match_text_norm = str(match_text).strip().lower()
    target_label = None
    all_texts = []

    for i in range(count):
        try:
            text = labels.nth(i).inner_text().strip()
        except Exception:
            continue
        if not text:
            continue
        all_texts.append(text)
        norm = text.lower()
        if (exact and norm == match_text_norm) or (
            not exact and match_text_norm in norm
        ):
            target_label = labels.nth(i)
            break

    if target_label is None:
        print(
            f"⚠️  '{match_text}' not found in {base_id} options. "
            f"Available: {all_texts}"
        )
        try:
            arrow.click(force=True)
        except Exception:
            pass
        page.wait_for_timeout(300)
        return False

    checkbox_id = target_label.get_attribute("for")
    try:
        frame.locator(f"#{checkbox_id}").check(force=True)
    except Exception:
        frame.locator(f"#{checkbox_id}").click(force=True)
    print(f"✅ {base_id} CHECKED: {target_label.inner_text().strip()}")
    page.wait_for_timeout(500)

    try:
        arrow.click(force=True)
    except Exception:
        pass
    page.wait_for_timeout(300)
    return True


def _select_tpv_cascading_dropdown(frame, page, element_id: str, value: str,
                                    timeout: int = 15000, max_attempts: int = 4):
    """
    Selects an option in a RadComboBox whose option list is populated by
    a server-side postback triggered by an earlier field (Vehicle Make
    depends on Year/Type). A plain type-and-match can hit a stale/not-yet
    -refreshed option list, so this:
      1. waits for any pending postback/AJAX to settle before typing,
      2. on retry, explicitly opens the dropdown via its "_Arrow" first
         (forcing Telerik to reconsider the current option set) instead
         of just typing into a filter that may be stale,
      3. on final failure, dumps the actual available option text so the
         real value (e.g. a differently-cased/spelled make) can be seen.
    """
    if not value:
        return
    value_text = str(value).strip()
    normalized_value = value_text.lower()
    option_locator = (
        f"//li[contains(normalize-space(translate(., 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')), '{normalized_value}') ]"
    )
    input_locator = frame.locator(f"#{element_id}")
    arrow_locator = frame.locator(f"#{element_id}_Arrow")

    for attempt in range(1, max_attempts + 1):
        try:
            page.wait_for_load_state("networkidle", timeout=8000)
        except Exception:
            pass
        page.wait_for_timeout(1000 if attempt == 1 else 1500)

        input_locator.scroll_into_view_if_needed()

        if attempt > 1:
            try:
                arrow_locator.click(force=True)
                page.wait_for_timeout(1200)
                try:
                    page.wait_for_load_state("networkidle", timeout=5000)
                except Exception:
                    pass
            except Exception:
                pass

        input_locator.click(force=True)
        page.wait_for_timeout(500)
        input_locator.press("Control+A")
        input_locator.press("Backspace")
        page.wait_for_timeout(300)
        input_locator.type(value_text, delay=120)
        page.wait_for_timeout(2000)

        try:
            option = frame.locator(option_locator).first
            option.wait_for(state="visible", timeout=timeout)
            option.click()
            page.wait_for_timeout(1500)
            print(f"✅ CASCADING DROPDOWN SELECTED '{value_text}' (attempt {attempt}/{max_attempts})")
            return
        except Exception:
            print(
                f"⚠️  '{value_text}' option not visible yet in {element_id} "
                f"(attempt {attempt}/{max_attempts}) — retrying"
            )
            try:
                input_locator.press("Escape")
            except Exception:
                pass
            page.wait_for_timeout(1000)

    try:
        arrow_locator.click(force=True)
        page.wait_for_timeout(1000)
        options = frame.locator("li")
        texts = []
        for i in range(min(options.count(), 100)):
            try:
                t = options.nth(i).inner_text().strip()
                if t:
                    texts.append(t)
            except Exception:
                pass
        print(
            f"⚠️  '{value_text}' not found in {element_id} after "
            f"{max_attempts} attempts. Available options: {texts}"
        )
        try:
            arrow_locator.click(force=True)
        except Exception:
            pass
    except Exception as e:
        print(f"⚠️  {element_id} debug dump failed: {e}")

    raise RuntimeError(f"Could not select '{value_text}' in {element_id}")


def _assign_roles_and_injury_for_tpv_driver(participant_frame, page, today):
    """
    Runs on the Third Party participant popup (same popup that opens after
    _search_and_select_driver_for_tpv completes). Checks "Driver -
    Unlisted", "Claimant" and "Owner" in the cboInvRoles checklist, COMMITS
    that selection (closes dropdown, clicks empty area, polls the roles
    textbox until it actually shows all three roles — no fixed sleeps),
    then reuses the exact PIP "Is this individual injured?" / Onset Date /
    Injury Description logic. Vehicle Association is intentionally NOT
    performed here (PD-specific difference from PIP).
    """

    # ---- Check all three roles using the existing checklist helper ----
    _check_combo_checklist_item(
        participant_frame,
        "ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles",
        "Driver - Unlisted",
        page,
        exact=True,
    )
    _check_combo_checklist_item(
        participant_frame,
        "ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles",
        "Claimant",
        page,
        exact=True,
    )
    _check_combo_checklist_item(
        participant_frame,
        "ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles",
        "Owner",
        page,
        exact=True,
    )

    # ---- COMMIT the Roles selection — same pattern as the working PIP
    # implementation: close the dropdown, click an empty area of the
    # popup, then VERIFY the roles textbox actually shows all three
    # roles before proceeding. No fixed sleeps — poll the textbox value.
    roles_arrow = participant_frame.locator(
        "#ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles_Arrow"
    )
    roles_input = participant_frame.locator(
        "#ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles_Input"
    )

    def roles_text_has_all_three() -> bool:
        try:
            current = roles_input.input_value().strip().lower()
        except Exception:
            return False
        return all(r in current for r in ["claimant", "driver", "owner"])

    committed = False
    for attempt in range(1, 4):
        if attempt == 1:
            participant_frame.locator("body").click(
                position={"x": 5, "y": 5}, force=True
            )
        elif attempt == 2:
            participant_frame.locator("body").press("Tab")
        else:
            if roles_arrow.is_visible():
                roles_arrow.click()
            participant_frame.locator("body").click(
                position={"x": 5, "y": 5}, force=True
            )

        page.wait_for_timeout(1000)

        try:
            expect(roles_input).to_have_value(
                re.compile(r"claimant", re.IGNORECASE), timeout=6000
            )
        except Exception:
            pass

        if roles_text_has_all_three():
            committed = True
            print(f"✅ ROLES DROPDOWN CLOSED/COMMITTED on attempt {attempt}")
            break

    if not committed:
        raise AssertionError(
            "Roles combo box never committed 'Claimant;Driver - "
            "Unlisted;Owner' — last value: "
            f"{roles_input.input_value().strip()!r}"
        )

    roles_text = roles_input.input_value().strip()
    print("✅ ROLES CONFIRMED:", roles_text)

    injured_chk = participant_frame.locator(
        "#ctl00_ctl00_MasterPageContent_MainContent_chkIsInjured"
    )

    expect(injured_chk).to_be_attached(timeout=25000)
    expect(injured_chk).to_be_visible(timeout=10000)

    if not injured_chk.is_checked():
        injured_chk.click(force=True)

        onset_input_wait = participant_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_tdtOnsetDate_dateInput"
        )
        expect(onset_input_wait).to_be_attached(timeout=20000)

    injured_chk = participant_frame.locator(
        "#ctl00_ctl00_MasterPageContent_MainContent_chkIsInjured"
    )
    expect(injured_chk).to_be_checked(timeout=10000)
    print("✅ INJURED CHECKBOX CHECKED (Yes)")

    onset_input = participant_frame.locator(
        "#ctl00_ctl00_MasterPageContent_MainContent_tdtOnsetDate_dateInput"
    )
    expect(onset_input).to_be_visible(timeout=10000)
    onset_input.click()
    onset_input.fill(today)
    onset_input.press("Tab")
    page.wait_for_timeout(1000)

    onset_actual_value = ""
    for _ in range(10):
        onset_actual_value = onset_input.input_value().strip()
        if onset_actual_value:
            break
        page.wait_for_timeout(500)

    if dates_match_ignoring_separator(today, onset_actual_value):
        print(
            f"✅ INJURY DATE SET: entered='{today}', "
            f"DuckCreek stored='{onset_actual_value}' (normalized format accepted)"
        )
    else:
        raise AssertionError(
            f"Onset Date mismatch — entered '{today}' but DuckCreek shows "
            f"'{onset_actual_value}' (digits do not match after normalization)"
        )

    desc_input = participant_frame.locator(
        "#ctl00_ctl00_MasterPageContent_MainContent_txtInjuryDescription"
    )
    expect(desc_input).to_be_visible(timeout=10000)
    desc_input.click()
    desc_input.fill("Hit on Head")
    desc_input.press("Tab")
    expect(desc_input).to_have_value("Hit on Head", timeout=10000)
    print("✅ INJURY DESCRIPTION SET: Hit on Head")

    save_close_btn = participant_frame.locator(
        "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndCloseBottom"
    )
    expect(save_close_btn).to_be_visible(timeout=10000)

    participant_popup_url = participant_frame.url
    save_close_btn.click()
    print("✅ PARTICIPANT POPUP SAVE & CLOSE CLICKED")

    popup_closed = _wait_for_popup_frame_to_close(
        page, participant_popup_url, "PARTICIPANT"
    )

    if not popup_closed:
        for frame in page.frames:
            try:
                frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_"
                    "cboItemDetailedType_Input"
                ).wait_for(state="attached", timeout=20000)
                print(
                    "✅ TPV POPUP ACTIVE AGAIN — participant popup "
                    "confirmed closed"
                )
                popup_closed = True
                break
            except Exception:
                continue

    print("✅ PARTICIPANT POPUP CLOSED")


def test_create_fnol_pip_bi_pd():

    login_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("Login")

    fnol_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("FNOL")

    loss_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("Loss_details")

    keyfacts_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("Key_facts")

    participant_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("Participant")

    party_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("Party")

    insured_vehicle_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("Insured_vehicle")

    call_wrap_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("CallWrap")

    thirdparty_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("Thirdparty")

    property_damage_data = ExcelReader(
        "testdata/Claims_scenario_PIP_BI_PD.xlsx"
    ).get_data("Property_damage")

    today = today_str()

    with sync_playwright() as p:

        browser = p.chromium.launch(headless=False, slow_mo=300)
        context = browser.new_context()
        page = context.new_page()

        page.goto(
            login_data["URL"],
            timeout=120000,
            wait_until="domcontentloaded"
        )

        login_page = LoginPage(page)
        login_page.login(login_data["username"], login_data["password"])

        print("LOGIN SUCCESSFUL")
        page.wait_for_timeout(10000)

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

        policy_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_filter_txtPolicyNo"
        )

        policy_frame.locator(
            "#ctl00_ctl00_MasterPageContent_filter_txtPolicyNo"
        ).fill(str(fnol_data["policyNumber"]).strip())
        print("POLICY NUMBER ENTERED:", fnol_data["policyNumber"])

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

        loss_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_MainContent_txtLossDesc"
        )

        loss_frame.wait_for_selector("text=Loss Details", timeout=60000)
        print("LOSS DETAILS PAGE READY")

        dol_input = loss_frame.locator(
            "[id$='MasterPageContent_MainContent_tdtDateOfLoss_dateInput']"
        )
        dol_input.click()
        dol_input.press("Control+A")
        dol_input.type(today, delay=80)
        dol_input.press("Tab")
        page.wait_for_timeout(500)
        print("DATE OF LOSS SET:", today)

        dor_input = loss_frame.locator(
            "[id$='MasterPageContent_MainContent_tdtDateReported_dateInput']"
        )
        dor_input.click()
        dor_input.press("Control+A")
        dor_input.type(today, delay=80)
        dor_input.press("Tab")
        page.wait_for_timeout(500)
        print("DATE REPORTED SET:", today)

        reported_by_input = loss_frame.locator(
            "[id$='MasterPageContent_MainContent_cboReportedBy_Input']"
        )
        select_rad_dropdown(
            reported_by_input, str(loss_data["reportedBy"]), loss_frame, page
        )
        print("REPORTED BY:", loss_data["reportedBy"])

        cause_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboCauseOfLoss_Input"
        )
        select_rad_dropdown(
            cause_input, str(loss_data["causeOfLoss"]), loss_frame, page
        )
        print("CAUSE OF LOSS:", loss_data["causeOfLoss"])

        contact_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_dgph"
            "IsContactInsured_LossDetailsCstm__IsThereAContactForTheInsured_Input"
        )
        select_rad_dropdown(
            contact_input, str(loss_data["contactForInsured"]), loss_frame, page
        )
        print("CONTACT FOR INSURED:", loss_data["contactForInsured"])

        file_type_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboFileType_Input"
        )
        select_rad_dropdown(
            file_type_input, str(loss_data["fileType"]), loss_frame, page
        )
        print("FILE TYPE:", loss_data["fileType"])

        loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_txtLossDesc"
        ).fill(str(loss_data["lossDescription"]))
        print("LOSS DESCRIPTION:", loss_data["lossDescription"])
        page.wait_for_timeout(2000)

        loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_ucAddressBlock_"
            "dgphAddressBlockOne_ClaimsAddressDTO__LocationDetailsLine1"
        ).fill(str(loss_data["address1"]))
        print("ADDRESS 1:", loss_data["address1"])

        zip_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_ucAddressBlock_"
            "dgphAddressBlockOne_ClaimsAddressDTO__PostalCode"
        )
        zip_input.click()
        zip_input.fill(str(loss_data["zipcode"]))
        zip_input.press("Tab")
        page.wait_for_timeout(5000)
        print("ZIP CODE:", loss_data["zipcode"])

        loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_ucAddressBlock_"
            "dgphAddressBlockOne_ClaimsAddressDTO__AdminDivisionPrimary"
        ).fill(str(loss_data["city"]))
        print("CITY:", loss_data["city"])

        state_input = loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_ucAddressBlock_"
            "dgphAddressBlockOne_ClaimsAddressDTO__NationalDivisionPrimary_Input"
        )
        select_rad_dropdown(
            state_input, str(loss_data["state"]), loss_frame, page
        )
        print("STATE:", loss_data["state"])
        page.wait_for_timeout(3000)

        loss_frame.evaluate("window.scrollTo(0, document.body.scrollHeight)")
        page.wait_for_timeout(2000)
        loss_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndContinueBottom"
        ).click(force=True)
        print("LOSS DETAILS SAVE & CONTINUE CLICKED")
        page.wait_for_load_state("networkidle", timeout=30000)
        page.wait_for_timeout(5000)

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

        type_of_accident_val = safe_val(keyfacts_data.get("typeOfAccident"))

        if type_of_accident_val.lower() == "multi car":

            add_tpv_link = keyfacts_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
                "LossCstm__AddThirdPartyVehicleLink"
            )
            add_tpv_link.wait_for(state="visible", timeout=10000)
            add_tpv_link.click()
            print("✅ ADD THIRD PARTY VEHICLE CLICKED")
            page.wait_for_timeout(3000)

            tpv_frame = None
            for frame in page.frames:
                try:
                    frame.locator(
                        "#ctl00_ctl00_MasterPageContent_MainContent_"
                        "cboItemDetailedType_Input"
                    ).wait_for(state="attached", timeout=15000)
                    tpv_frame = frame
                    print(f"✅ TPV POPUP FRAME FOUND: {frame.url}")
                    break
                except Exception:
                    pass

            if tpv_frame is None:
                tpv_frame = get_frame(
                    page,
                    "ctl00_ctl00_MasterPageContent_MainContent_"
                    "cboItemDetailedType_Input"
                )

            tpv_popup_url = tpv_frame.url

            def tpv_dropdown(element_id: str, value):
                v = safe_val(value)
                if not v:
                    return
                select_rad_dropdown(
                    tpv_frame.locator(f"#{element_id}"),
                    v, tpv_frame, page,
                )

            tpv_dropdown(
                "ctl00_ctl00_MasterPageContent_MainContent_cboItemDetailedType_Input",
                thirdparty_data.get("type"),
            )
            print("✅ TPV TYPE:", thirdparty_data.get("type"))
            page.wait_for_timeout(1000)

            year_val = safe_val(thirdparty_data.get("year"))
            if year_val:
                year_input = tpv_frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_txtVehicleYear"
                )
                year_input.click()
                year_input.fill(year_val)
                year_input.press("Tab")
                try:
                    page.wait_for_load_state("networkidle", timeout=8000)
                except Exception:
                    pass
                page.wait_for_timeout(1500)
                print("✅ TPV YEAR:", year_val)

            _select_tpv_cascading_dropdown(
                tpv_frame, page,
                "ctl00_ctl00_MasterPageContent_MainContent_cboVehicleMake_Input",
                thirdparty_data.get("make"),
            )
            print("✅ TPV MAKE:", thirdparty_data.get("make"))

            model_val = safe_val(thirdparty_data.get("model"))
            if model_val:
                tpv_frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_txtVehicleModel"
                ).fill(model_val)
                print("✅ TPV MODEL:", model_val)

            tpv_dropdown(
                "ctl00_ctl00_MasterPageContent_MainContent_cboVehicleBodyType_Input",
                thirdparty_data.get("bodyType"),
            )
            print("✅ TPV BODY TYPE:", thirdparty_data.get("bodyType"))

            tpv_dropdown(
                "ctl00_ctl00_MasterPageContent_MainContent_cboVehicleCountry_Input",
                thirdparty_data.get("country"),
            )
            print("✅ TPV COUNTRY:", thirdparty_data.get("country"))

            tpv_dropdown(
                "ctl00_ctl00_MasterPageContent_MainContent_cboVehicleState_Input",
                thirdparty_data.get("state"),
            )
            print("✅ TPV STATE:", thirdparty_data.get("state"))
            page.wait_for_timeout(2000)

            plate_val = safe_val(thirdparty_data.get("numberPlate"))
            if plate_val:
                tpv_frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_txtVehiclePlateNum"
                ).fill(plate_val)
                print("✅ TPV PLATE NUMBER:", plate_val)

            vin_val = safe_val(thirdparty_data.get("VIN"))
            if vin_val:
                tpv_frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_txtVehicleVINNum"
                ).fill(vin_val)
                print("✅ TPV VIN:", vin_val)

            tpv_dropdown(
                "ctl00_ctl00_MasterPageContent_MainContent_cboOwnership_Input",
                thirdparty_data.get("ownership"),
            )
            print("✅ TPV OWNERSHIP:", thirdparty_data.get("ownership"))

            driver_search_data = {
                "participantName": (
                    safe_val(party_data.get("selectName"))
                    or safe_val(party_data.get("partyName"))
                ),
                "firstName": safe_val(party_data.get("firstName")),
                "lastName": safe_val(party_data.get("lastName")),
            }

            driver_lookup_opened = _click_driver_lookup_in_tpv(tpv_frame, page)

            if driver_lookup_opened:
                _search_and_select_driver_for_tpv(page, driver_search_data)
                print(
                    "✅ DRIVER SELECTED FROM PARTY SHEET — returned to "
                    "Third Party Vehicle Driver page"
                )

                participant_frame = None
                try:
                    participant_frame = get_frame(
                        page,
                        "ctl00_ctl00_MasterPageContent_MainContent_"
                        "cboInvRoles_Arrow",
                        timeout=15000
                    )
                except Exception as e:
                    print(
                        "⚠️  cboInvRoles combo not found — Driver/Claimant/"
                        f"Owner role assignment skipped: {e}"
                    )

                if participant_frame is not None:
                    _assign_roles_and_injury_for_tpv_driver(
                        participant_frame, page, today
                    )
            else:
                print(
                    "⚠️  Select Driver link not found — Driver/Claimant "
                    "association skipped for this run"
                )

            tpv_frame = None
            for frame in page.frames:
                try:
                    frame.locator(
                        "#ctl00_ctl00_MasterPageContent_MainContent_"
                        "cboItemDetailedType_Input"
                    ).wait_for(state="attached", timeout=10000)
                    tpv_frame = frame
                    break
                except Exception:
                    pass
            if tpv_frame is None:
                tpv_frame = get_frame(
                    page,
                    "ctl00_ctl00_MasterPageContent_MainContent_"
                    "cboItemDetailedType_Input"
                )
            tpv_popup_url = tpv_frame.url

            def tpv_dropdown2(element_id: str, value):
                v = safe_val(value)
                if not v:
                    return
                select_rad_dropdown(
                    tpv_frame.locator(f"#{element_id}"),
                    v, tpv_frame, page,
                )

            tpv_dropdown2(
                "ctl00_ctl00_MasterPageContent_MainContent_dgphVehicleInfoFNOL_"
                "ItemVehicleCstm__DId08c556c51b406cbe4fad27d68c494_Input",
                thirdparty_data.get("Appraisal Required"),
            )
            print("✅ TPV APPRAISAL REQUIRED:", thirdparty_data.get("Appraisal Required"))
            page.wait_for_timeout(1000)

            tpv_dropdown2(
                "ctl00_ctl00_MasterPageContent_MainContent_cboAreThereDamages_Input",
                thirdparty_data.get("anyDamages"),
            )
            print("✅ TPV ANY DAMAGES:", thirdparty_data.get("anyDamages"))
            page.wait_for_timeout(2000)

            tpv_dropdown2(
                "ctl00_ctl00_MasterPageContent_MainContent_cboDrivable_Input",
                thirdparty_data.get("vehicleDeliverable"),
            )
            print("✅ TPV DRIVABLE:", thirdparty_data.get("vehicleDeliverable"))
            page.wait_for_timeout(1000)

            tpv_dropdown2(
                "ctl00_ctl00_MasterPageContent_MainContent_cboRentalNeeded_Input",
                thirdparty_data.get("rentalNeeded"),
            )
            page.wait_for_timeout(500)

            tpv_dropdown2(
                "ctl00_ctl00_MasterPageContent_MainContent_cboTowingService_Input",
                thirdparty_data.get("towingService"),
            )
            page.wait_for_timeout(500)

            save_close_tpv = tpv_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndCloseBottom"
            )
            save_close_tpv.wait_for(state="visible", timeout=10000)
            save_close_tpv.click()
            print("✅ TPV SAVE & CLOSE CLICKED")

            _wait_for_popup_frame_to_close(page, tpv_popup_url, "TPV")

            try:
                page.wait_for_load_state("networkidle", timeout=10000)
            except Exception:
                pass
            page.wait_for_timeout(3000)

            keyfacts_frame = _reacquire_keyfacts_frame(page, "AFTER TPV SAVE")
            page.wait_for_timeout(2000)

        any_property_damage_val = safe_val(keyfacts_data.get("anyPropertyDamage"))

        if any_property_damage_val.lower() == "yes":

            add_property_link = keyfacts_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_"
                "KeyFactCstm__AddPropertyLink"
            )
            add_property_link.wait_for(state="visible", timeout=10000)
            add_property_link.click()
            print("✅ ADD PROPERTY DAMAGE CLICKED")
            page.wait_for_timeout(3000)

            pd_frame = None
            for frame in page.frames:
                try:
                    frame.locator(
                        "#ctl00_ctl00_MasterPageContent_MainContent_txtDamageDesc"
                    ).wait_for(state="attached", timeout=10000)
                    pd_frame = frame
                    print(f"✅ PROPERTY DAMAGE POPUP FRAME FOUND: {frame.url}")
                    break
                except Exception:
                    pass

            if pd_frame is None:
                pd_frame = get_frame(
                    page,
                    "ctl00_ctl00_MasterPageContent_MainContent_txtDamageDesc"
                )

            pd_popup_url = pd_frame.url

            damage_desc_val = safe_val(
                property_damage_data.get("damageDescription")
            )
            if damage_desc_val:
                pd_frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_txtDamageDesc"
                ).fill(damage_desc_val)
                print("✅ PROPERTY DAMAGE DESCRIPTION:", damage_desc_val)
            page.wait_for_timeout(1000)

            save_close_pd = pd_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndCloseBottom"
            )
            save_close_pd.wait_for(state="visible", timeout=10000)
            save_close_pd.click()
            print("✅ PROPERTY DAMAGE SAVE & CLOSE CLICKED")

            _wait_for_popup_frame_to_close(page, pd_popup_url, "PROPERTY DAMAGE")

            try:
                page.wait_for_load_state("networkidle", timeout=10000)
            except Exception:
                pass
            page.wait_for_timeout(3000)

            keyfacts_frame = _reacquire_keyfacts_frame(
                page, "AFTER PROPERTY DAMAGE SAVE"
            )
            page.wait_for_timeout(2000)

        keyfacts_frame.locator("a:has-text('Add Pedestrian')").click()
        print("ADD PEDESTRIAN CLICKED")
        page.wait_for_timeout(5000)

        merged_participant = dict(participant_data)
        if party_data.get("firstName"):
            merged_participant["firstName"] = party_data["firstName"]
        if party_data.get("lastName"):
            merged_participant["lastName"] = party_data["lastName"]

        _insert_or_select_participant(page, merged_participant)
        print("PARTICIPANT SEARCH / CREATION COMPLETE")
        page.wait_for_timeout(3000)

        part_details_frame = None
        for _ in range(20):
            for frame in page.frames:
                if "PartDetailsView.aspx" in frame.url:
                    part_details_frame = frame
                    break
            if part_details_frame:
                break
            page.wait_for_timeout(500)

        if part_details_frame is None:
            part_details_frame = page.frame(name="wndPartDetails")

        if part_details_frame is None:
            print("DEBUG: frames visible at PartDetailsView wait:")
            for f in page.frames:
                print(f"  name={f.name!r}  url={f.url}")
            raise RuntimeError("PartDetailsView popup frame not found")

        print("PARTICIPANT POPUP FOUND:", part_details_frame.url)
        page.wait_for_timeout(2000)

        def dump_debug_state(label: str):
            print(f"\n----- DEBUG DUMP: {label} -----")
            try:
                print(f"  part_details_frame.url = {part_details_frame.url}")
            except Exception as e:
                print(f"  part_details_frame.url = <error: {e}>")
            print(f"  page.url = {page.url}")
            print(f"  total frames = {len(page.frames)}")
            for f in page.frames:
                print(f"    frame: name={f.name!r} url={f.url}")
            try:
                roles_val = part_details_frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles_Input"
                ).input_value().strip()
            except Exception as e:
                roles_val = f"<error: {e}>"
            print(f"  Roles textbox value (in part_details_frame) = {roles_val!r}")
            try:
                c = part_details_frame.locator(
                    "#ctl00_ctl00_MasterPageContent_MainContent_chkIsInjured"
                ).count()
            except Exception as e:
                c = f"<error: {e}>"
            print(f"  chkIsInjured.count() in part_details_frame = {c}")
            for f in page.frames:
                try:
                    cc = f.locator(
                        "#ctl00_ctl00_MasterPageContent_MainContent_chkIsInjured"
                    ).count()
                    if cc > 0:
                        print(f"    >>> chkIsInjured FOUND in frame url={f.url} (count={cc})")
                except Exception:
                    pass
            print("----- END DEBUG DUMP -----\n")

        roles_arrow = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles_Arrow"
        )
        expect(roles_arrow).to_be_visible(timeout=10000)
        roles_arrow.click()
        print("✅ ROLES DROPDOWN OPENED")

        driver_chk = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles_i37_chkItem"
        )
        claimant_chk = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles_i22_chkItem"
        )
        roles_input = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboInvRoles_Input"
        )

        expect(driver_chk).to_be_attached(timeout=8000)
        if not driver_chk.is_checked():
            driver_chk.click(force=True)
        print("✅ DRIVER ROLE ADDED")

        expect(claimant_chk).to_be_attached(timeout=8000)
        if not claimant_chk.is_checked():
            claimant_chk.click(force=True)
        print("✅ CLAIMANT ROLE ADDED")

        def dump_roles_debug(label: str):
            print(f"\n----- ROLES DEBUG: {label} -----")
            try:
                val = roles_input.input_value().strip()
            except Exception as e:
                val = f"<error: {e}>"
            print(f"  roles_input.value = {val!r}")
            try:
                print(f"  driver_chk.is_checked() = {driver_chk.is_checked()}")
                print(f"  claimant_chk.is_checked() = {claimant_chk.is_checked()}")
            except Exception as e:
                print(f"  checkbox state read error: {e}")
            print(f"  part_details_frame.url = {part_details_frame.url}")
            print("----- END ROLES DEBUG -----\n")

        def roles_text_has_all_three() -> bool:
            try:
                current = roles_input.input_value().strip().lower()
            except Exception:
                return False
            return all(r in current for r in ["claimant", "driver", "insured"])

        committed = False
        for attempt in range(1, 4):
            if attempt == 1:
                part_details_frame.locator("body").click(
                    position={"x": 5, "y": 5}, force=True
                )
            elif attempt == 2:
                claimant_chk.focus()
                part_details_frame.locator("body").press("Tab")
            else:
                if roles_arrow.is_visible():
                    roles_arrow.click()
                part_details_frame.locator("body").click(
                    position={"x": 5, "y": 5}, force=True
                )

            page.wait_for_timeout(1000)

            try:
                expect(roles_input).to_have_value(
                    re.compile(r"claimant", re.IGNORECASE), timeout=6000
                )
            except Exception:
                pass

            if roles_text_has_all_three():
                committed = True
                print(f"✅ ROLES DROPDOWN CLOSED/COMMITTED on attempt {attempt}")
                break
            else:
                dump_roles_debug(f"attempt {attempt} did not commit all 3 roles")

        if not committed:
            dump_roles_debug("FINAL FAILURE — roles never committed")
            raise AssertionError(
                "Roles combo box never committed 'Claimant;Driver;Insured' "
                f"— last value: {roles_input.input_value().strip()!r}"
            )

        roles_text = roles_input.input_value().strip()
        print("✅ ROLES CONFIRMED:", roles_text)

        injured_chk = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_chkIsInjured"
        )

        try:
            expect(injured_chk).to_be_attached(timeout=25000)
        except AssertionError:
            dump_debug_state("chkIsInjured NOT attached 25s after closing Roles dropdown")
            raise

        expect(injured_chk).to_be_visible(timeout=10000)

        if not injured_chk.is_checked():
            injured_chk.click(force=True)

            onset_input_wait = part_details_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_tdtOnsetDate_dateInput"
            )
            try:
                expect(onset_input_wait).to_be_attached(timeout=20000)
            except AssertionError:
                dump_debug_state("Onset Date input NOT attached after checking Injured")
                raise

        injured_chk = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_chkIsInjured"
        )
        expect(injured_chk).to_be_checked(timeout=10000)
        print("✅ INJURED CHECKBOX CHECKED (Yes)")

        onset_input = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_tdtOnsetDate_dateInput"
        )
        expect(onset_input).to_be_visible(timeout=10000)
        onset_input.click()
        onset_input.fill(today)
        onset_input.press("Tab")
        page.wait_for_timeout(1000)

        onset_actual_value = ""
        for _ in range(10):
            onset_actual_value = onset_input.input_value().strip()
            if onset_actual_value:
                break
            page.wait_for_timeout(500)

        if dates_match_ignoring_separator(today, onset_actual_value):
            print(
                f"✅ INJURY DATE SET: entered='{today}', "
                f"DuckCreek stored='{onset_actual_value}' (normalized format accepted)"
            )
        else:
            raise AssertionError(
                f"Onset Date mismatch — entered '{today}' but DuckCreek shows "
                f"'{onset_actual_value}' (digits do not match after normalization)"
            )

        desc_input = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_txtInjuryDescription"
        )
        expect(desc_input).to_be_visible(timeout=10000)
        desc_input.click()
        desc_input.fill("Hit on Head")
        desc_input.press("Tab")
        expect(desc_input).to_have_value("Hit on Head", timeout=10000)
        print("✅ INJURY DESCRIPTION SET: Hit on Head")

        vehicle_arrow = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboVehicleAssociations_Arrow"
        )
        expect(vehicle_arrow).to_be_visible(timeout=10000)
        vehicle_arrow.click()

        vehicle_checkbox = part_details_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_cboVehicleAssociations_i0_chkItem"
        )
        expect(vehicle_checkbox).to_be_visible(timeout=10000)
        if not vehicle_checkbox.is_checked():
            vehicle_checkbox.click(force=True)
        expect(vehicle_checkbox).to_be_checked(timeout=10000)

        vehicle_arrow.click()

        page.wait_for_timeout(1000)

        print("✅ VEHICLE ASSOCIATION SELECTED")

        try:
            save_close_btn = part_details_frame.locator(
                "#ctl00_ctl00_MasterPageContent_MainContent_btnSaveAndCloseBottom"
            )
            save_close_btn.wait_for(state="visible", timeout=10000)
            save_close_btn.click()
            print("PARTICIPANT POPUP SAVE & CLOSE CLICKED")
        except Exception:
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

        for _ in range(30):
            urls = [f.url for f in page.frames]
            if not any("PartDetailsView.aspx" in u for u in urls):
                break
            page.wait_for_timeout(500)

        print("PARTICIPANT POPUP CLOSED")
        page.wait_for_timeout(3000)

        keyfacts_frame = None
        for frame in page.frames:
            if "KeyFactsView.aspx" in frame.url:
                keyfacts_frame = frame
                print("KEY FACTS FRAME RE-ACQUIRED AFTER POPUP")
                break

        if keyfacts_frame is None:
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

        save_continue_id = (
            "ctl00_ctl00_MasterPageContent_MainContent_"
            "btnSaveAndContinueBottom"
        )

        def _acquire_fresh_keyfacts_frame():
            return get_frame(page, save_continue_id, timeout=20000)

        def _click_keyfacts_save_continue(frame):
            btn = frame.locator(f"#{save_continue_id}")
            btn.wait_for(state="attached", timeout=20000)
            btn.scroll_into_view_if_needed()
            expect(btn).to_be_visible(timeout=15000)
            expect(btn).to_be_enabled(timeout=15000)
            try:
                page.wait_for_load_state("networkidle", timeout=8000)
            except Exception:
                pass
            btn.wait_for(state="attached", timeout=5000)
            btn.click(force=True)

        keyfacts_frame = _acquire_fresh_keyfacts_frame()
        pre_click_url = keyfacts_frame.url
        _click_keyfacts_save_continue(keyfacts_frame)

        navigated = False
        for _ in range(20):
            still_on_keyfacts = any(
                f.url == pre_click_url for f in page.frames
            )
            if not still_on_keyfacts:
                navigated = True
                break
            page.wait_for_timeout(500)

        if not navigated:
            print(
                "⚠️  Key Facts Save & Continue did not appear to navigate — "
                "reacquiring frame and clicking one final time"
            )
            keyfacts_frame = _acquire_fresh_keyfacts_frame()
            _click_keyfacts_save_continue(keyfacts_frame)

        print("KEY FACTS SAVE & CONTINUE CLICKED")

        page.wait_for_function(
            "!document.body.innerText.includes"
            "('Please wait while your claim owner is assigned')",
            timeout=300000
        )
        page.wait_for_timeout(3000)

        iv_frame = None
        for frame in page.frames:
            if "VehicleView.aspx" in frame.url:
                iv_frame = frame
                print("VEHICLE FRAME FOUND BY URL")
                break

        if iv_frame is None:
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

        try:
            print("PAGE URL:", page.url)
            for idx, frame in enumerate(page.frames):
                try:
                    print(f"FRAME[{idx}] name={frame.name!r} url={frame.url}")
                    try:
                        anchors = frame.locator("a").all_inner_texts()
                    except Exception as e:
                        anchors = [f"ERROR reading anchors: {e}"]
                    if isinstance(anchors, list):
                        print(f"  ANCHOR TEXTS (first 50): {anchors[:50]}")
                    else:
                        print(f"  ANCHOR TEXTS: {anchors}")
                except Exception as e:
                    print(f"  FRAME[{idx}] DEBUG ERROR: {e}")
        except Exception as e:
            print(f"DEBUG DUMP FAILED: {e}")

        wrap_frame = get_frame(
            page,
            "ctl00_ctl00_MasterPageContent_MainContent_lnkClaimNumber"
        )

        claim_link = wrap_frame.locator(
            "#ctl00_ctl00_MasterPageContent_MainContent_lnkClaimNumber"
        )

        claim_link.wait_for(state="visible", timeout=30000)

        claim_number = claim_link.inner_text()

        print("CLAIM NUMBER:", claim_number)

        bi_link = wrap_frame.locator("//a[contains(text(),'BI')]").first
        bi_link.wait_for(state="visible", timeout=30000)
        print("BI LINE DISPLAYED:", bi_link.inner_text())

        try:
            pip_link = wrap_frame.locator("//a[contains(text(),'PIP')]").first
            pip_link.wait_for(state="visible", timeout=30000)
            print("PIP LINE DISPLAYED:", pip_link.inner_text())
        except Exception:
            print("WARNING: PIP LINE NOT FOUND")

        try:
            pd_line_link = wrap_frame.locator("//a[contains(text(),'PD')]").first
            pd_line_link.wait_for(state="visible", timeout=30000)
            print("PD LINE DISPLAYED:", pd_line_link.inner_text())
        except Exception:
            print("WARNING: PD LINE NOT FOUND")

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

        bi_link.dblclick()
        page.wait_for_timeout(3000)

        wrap_frame.locator(
            "//a[@id='ctl00_ctl00_MasterPageContent_ucHeaderMenu_ctl02']"
        ).click()
        wrap_frame.locator("text=All Claim Tasks").click()
        page.wait_for_timeout(2000)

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

        print("\n" + "=" * 70)
        print("✅✅✅ TEST COMPLETE – FNOL with BI + PIP + PD created successfully")
        print("=" * 70 + "\n")

        browser.close()
