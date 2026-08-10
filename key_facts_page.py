from pages.base_page import BasePage


class KeyFactsPage(BasePage):

    TYPE_OF_ACCIDENT = "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_LossCstm__WhatTypeofAccident_Input"
    WHO_WHAT = "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_LossCstm__WhoDidWhat_Input"
    WHERE = "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_LossCstm__WhoDidWhere_Input"
    DID_WHAT = "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_LossCstm__WhoDidDidWhat_Input"
    TO_WHOM = "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_LossCstm__ToWhomWhat_Input"
    COMMENTS = "#ctl00_ctl00_MasterPageContent_MainContent_dgphDetails_LossCstm__AdditionalComments"

    def enter_key_facts(self, data):

        self.fill(self.TYPE_OF_ACCIDENT, data['typeOfAccident'])
        self.fill(self.WHO_WHAT, data['who/what'])
        self.fill(self.WHERE, data['where'])
        self.fill(self.DID_WHAT, data['didWhat'])
        self.fill(self.TO_WHOM, data['toWhomWhat'])
        self.fill(self.COMMENTS, data['additionalComments'])

        self.static_wait(2000)
