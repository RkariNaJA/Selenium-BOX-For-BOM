#Can be run only on Monday
from selenium.webdriver.chrome import remote_connection
import time
from selenium import webdriver
from selenium.webdriver.common.by import By
from selenium.webdriver.common.keys import Keys
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.common.action_chains import ActionChains
from webdriver_manager.chrome import ChromeDriverManager
import os
from datetime import datetime
from datetime import datetime, timedelta
from urllib.parse import quote
from dotenv import load_dotenv


load_dotenv()


def require_env(name):
    """Read a required setting from .env, failing loudly if it is missing."""
    value = os.getenv(name)
    if not value:
        raise RuntimeError(
            f"Missing required setting '{name}'. "
            f"Copy .env.example to .env and fill it in."
        )
    return value


class NikeBOXAutomator:
    def __init__(self):
        self.email = require_env("BOX_EMAIL")
        self.password = require_env("BOX_PASSWORD")
        self.shared_url = require_env("BOX_SHARED_URL")

        # no trailing space!
        self.base_path = require_env("DOWNLOAD_DIR")

        options = webdriver.ChromeOptions()
        options.add_argument("--start-maximized")
        options.add_experimental_option("prefs", {
            "download.default_directory": self.base_path,   # <-- THIS is what was missing
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
        })

        self.driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
        self.wait = WebDriverWait(self.driver, 20)

    def login(self):
        print("Navigating to Nike BOX...")
        self.driver.get(
            "https://app.box.com/login?redirect_url=" + quote(self.shared_url, safe="")
        )

        print("Entering email...")
        email_input = self.wait.until(EC.element_to_be_clickable((By.XPATH, "//input[@type='text' or contains(@name, 'login')]")))
        email_input.send_keys(self.email)
        next_btn = self.wait.until(EC.element_to_be_clickable((By.XPATH, "//button[@type='submit' or contains(text(), 'Next')]")))
        next_btn.click()

        print("Entering password...")
        password_input = self.wait.until(EC.element_to_be_clickable((By.XPATH, "//input[@type='password' or contains(@name, 'password')]")))
        password_input.send_keys(self.password)

        verify_btn = self.wait.until(EC.element_to_be_clickable((By.XPATH, "//button[@type='submit' or @textContent = 'Log in']")))
        verify_btn.click()

        print("Login completed.")
        time.sleep(5)

    def download_file(self):
        print("Finding files updated 'Today'...")

        # Step 1: collect the NAMES of rows whose UPDATED text says "Today"
        rows = self.driver.find_elements(By.XPATH, "//div[@role='row']")
        today_files = []
        for row in rows:
            text = row.text
            if "Today" in text:
                # first token of the row text is the filename (…xlsx)
                for token in text.split():
                    if token.endswith(".xlsx"):
                        today_files.append(token)
                        break

        print(f"Found {len(today_files)} file(s) updated today: {today_files}")

        if not today_files:
            print("No files updated today — nothing to download.")
            return

        # Step 2: download each, re-finding the row fresh each time
        for filename in today_files:
            print(f"Downloading '{filename}'...")
            try:
                target_row = self.wait.until(EC.presence_of_element_located(
                    (By.XPATH, f"//div[@role='row'][contains(., '{filename}')]")
                ))
                # right-click ONLY — do not left-click, that opens the file
                ActionChains(self.driver).context_click(target_row).perform()

                download_btn = self.wait.until(EC.element_to_be_clickable(
                    (By.XPATH, "//*[normalize-space()='Download']")
                ))
                download_btn.click()
                print(f"  → Clicked Download on {filename}")
                time.sleep(5)
            except Exception as e:
                print(f"  ✗ Failed on {filename}: {e}")
                self.driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
                continue

    def run(self):
        try:
            self.login()
            time.sleep(5)
            self.download_file()

        except Exception as e:
            print(f"Error occurred: {e}")
            input("Error occurred. Press Enter to close the browser...")

        finally:
            input("Press Enter to close the browser...")
            print("Closing browser...")
            self.driver.quit()


if __name__ == "__main__":
    automator = NikeBOXAutomator()
    automator.run()