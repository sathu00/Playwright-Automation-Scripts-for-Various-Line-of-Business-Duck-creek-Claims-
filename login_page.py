from pages.base_page import BasePage


class LoginPage(BasePage):

    USERNAME = "//input[@name='loginfmt']"
    NEXT = "//input[@data-report-event='Signin_Submit']"
    PASSWORD = "input[name='passwd']"
    SIGNIN = "//input[@value='Sign in']"

    def login(self, username, password):

        self.wait(self.USERNAME)

        self.fill(self.USERNAME, username)

        self.static_wait(1000)

        self.click(self.NEXT)

        self.wait(self.PASSWORD)

        self.fill(self.PASSWORD, password)

        self.page.keyboard.press("Enter")

        self.static_wait(5000)

        try:
            if self.page.locator(self.SIGNIN).is_visible(timeout=3000):
                self.click(self.SIGNIN)
        except Exception:
            pass

        # Handle optional Microsoft stay signed in prompt
        try:
            stay_signed_in = self.page.locator("//input[@id='idSIButton9']")
            if stay_signed_in.count() > 0 and stay_signed_in.is_visible(timeout=3000):
                stay_signed_in.click()
                self.static_wait(3000)
        except Exception:
            pass

        # Wait for the login flow to complete and leave the Microsoft auth domain.
        for _ in range(30):
            current_url = self.page.url
            if "login.microsoftonline.com" not in current_url and "b2clogin.com" not in current_url:
                break
            self.static_wait(2000)
