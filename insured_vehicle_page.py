from pages.base_page import BasePage


class InsuredVehiclePage(BasePage):

    OWNERSHIP = "#ctl00_ctl00_MasterPageContent_MainContent_cboOwnership_Input"
    PURPOSE_USE = "#ctl00_ctl00_MasterPageContent_MainContent_cboPurposeOfUse_Input"
    USED_PERMISSION = "#ctl00_ctl00_MasterPageContent_MainContent_cboUsedWithPermission_Input"
    TOWING = "#ctl00_ctl00_MasterPageContent_MainContent_dgphVehicleInfoFNOL_VehicleCstm__WasVehicleTowingTrailer_Input"

    def fill_vehicle_details(self, data):

        self.fill(self.OWNERSHIP, data['ownership'])
        self.fill(self.PURPOSE_USE, data['purposeOfUse'])
        self.fill(self.USED_PERMISSION, data['usedWithPermission'])
        self.fill(self.TOWING, data['vehicleTowingTower'])

        self.static_wait(2000)
