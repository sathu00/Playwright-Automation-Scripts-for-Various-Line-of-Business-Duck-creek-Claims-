class BasePage:

    def __init__(self, page):
        self.page = page

    def click(self, locator):
        self.page.locator(locator).click()

    def fill(self, locator, value):
        self.page.locator(locator).fill(str(value))

    def wait(self, locator, timeout=30000):
        self.page.locator(locator).wait_for(timeout=timeout)

    def static_wait(self, milliseconds):
        self.page.wait_for_timeout(milliseconds)
