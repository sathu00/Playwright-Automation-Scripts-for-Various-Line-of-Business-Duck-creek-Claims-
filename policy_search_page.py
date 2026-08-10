from pages.base_page import BasePage


class PolicySearchPage(BasePage):

    POLICY_NUMBER = "#ctl00_ctl00_MasterPageContent_filter_txtPolicyNo"
    SEARCH = "//button[@title='Search']"
    CHECKBOX = "#ctl00_ctl00_MasterPageContent_MainContent_grdAutoItems_ctl00_ctl04_SelectChk"
    SAVE_CONTINUE = "//button[@title='Save & Continue']"

    def search_policy(self, policy_number):

        self.fill(self.POLICY_NUMBER, policy_number)

        self.click(self.SEARCH)

        self.static_wait(5000)

        self.wait(self.CHECKBOX)

        if self.page.locator(self.CHECKBOX).is_visible():
            self.click(self.CHECKBOX)

        self.click(self.SAVE_CONTINUE)

        self.static_wait(5000)
