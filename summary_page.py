from pages.base_page import BasePage


class SummaryPage(BasePage):

    FNOL_COMPLETE = "//button[@id='ctl00_ctl00_MasterPageContent_MainContent_btnFNOLCompleteTop']"

    def complete_fnol(self):

        self.wait(self.FNOL_COMPLETE, timeout=100000)

        self.click(self.FNOL_COMPLETE)

        self.static_wait(10000)
