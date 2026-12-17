# Download BOM from BOX and Email to P'ta
from time import strftime
from PIL import ImageWin
from sqlalchemy import true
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
import pyautogui
import pygetwindow  as gw
import win32com.client as win32
import os
import glob
from selenium.common.exceptions import TimeoutException
import shutil
from PIL import ImageGrab
from datetime import datetime
from datetime import datetime, timedelta
from urllib.parse import quote
from dotenv import load_dotenv
import openpyxl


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


def remove_duplicate_rows(path, sheet_name="Sheet1"):
    """Delete rows whose every cell matches an earlier row, keep the first copy,
    and print what was removed. Returns the number of rows removed.

    Only a full-row match counts: rows sharing BOM_ITM_ID + STYLE_CW_CD are
    normal (one row per item color), so a key-based check would delete real data."""
    name = os.path.basename(path)
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    header = [c.value for c in ws[1]]
    id_col = header.index("BOM_ITM_ID") if "BOM_ITM_ID" in header else None
    cw_col = header.index("STYLE_CW_CD") if "STYLE_CW_CD" in header else None

    first_seen = {}   # row values -> Excel row number of the first copy
    dupes = []        # (duplicate row number, first copy row number, values)
    for r, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if all(v is None for v in values):
            continue                      # blank rows are not data
        if values in first_seen:
            dupes.append((r, first_seen[values], values))
        else:
            first_seen[values] = r

    if not dupes:
        print(f"  ✓ No duplicate rows in {name}")
        return 0

    print(f"  ! {name}: removing {len(dupes)} duplicate row(s)")
    for r, first, values in dupes:
        detail = ""
        if id_col is not None:
            detail = f" BOM_ITM_ID {values[id_col]}"
            if cw_col is not None:
                detail += f" / STYLE_CW_CD {values[cw_col]}"
        print(f"      row {r} = row {first}{detail}")

    # delete bottom-up, a run of neighbouring rows at a time, so the row
    # numbers still to delete do not shift
    rows = sorted((r for r, _, _ in dupes), reverse=True)
    i = 0
    while i < len(rows):
        end = start = rows[i]
        while i + 1 < len(rows) and rows[i + 1] == start - 1:
            i += 1
            start = rows[i]
        ws.delete_rows(start, end - start + 1)
        i += 1

    wb.save(path)
    print(f"  ✓ Saved {name} without duplicates")
    return len(dupes)


class NikeBOXAutomator:
    def __init__(self):
        # Credentials and the shared-folder link are secrets — they live in .env
        self.email = require_env("BOX_EMAIL")
        self.password = require_env("BOX_PASSWORD")
        self.shared_url = require_env("BOX_SHARED_URL")

        # no trailing space!
        self.base_path = require_env("DOWNLOAD_DIR")
        # final destination for clean (undated) copies
        self.dest_path = require_env("IMPORT_DIR")
        # final destination for screenshots
        self.screenshot_path = require_env("SCREENSHOT_DIR")
        # os.makedirs(self.screenshot_path, exist_ok=True)

        # DEV: open draft to review. PROD: set AUTO_SEND=true in .env to send.
        self.auto_send = os.getenv("AUTO_SEND", "false").strip().lower() == "true"

        # Chrome profile kept between runs, so Box remembers the login and the
        # verified device. (Chrome 136+ refuses automation on your everyday
        # profile, so the script needs its own.) Close any Chrome window still
        # using this folder before a run, or Chrome will refuse to start.
        self.chrome_profile = os.getenv("CHROME_PROFILE_DIR") or os.path.join(
            os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "NikeBoxChromeProfile"
        )
        os.makedirs(self.chrome_profile, exist_ok=True)

        options = webdriver.ChromeOptions()
        options.add_argument(f"--user-data-dir={self.chrome_profile}")
        options.add_argument("--profile-directory=Default")
        options.add_argument("--start-maximized")
        options.add_experimental_option("prefs", {
            "download.default_directory": self.base_path,
            "download.prompt_for_download": False,
            "download.directory_upgrade": True,
            "safebrowsing.enabled": True,
        })

        # self.driver = webdriver.Chrome(service=Service(ChromeDriverManager().install()), options=options)
        self.driver = webdriver.Chrome(options=options)
        self.wait = WebDriverWait(self.driver, 20)

    def _is_logged_in(self):
        """Open the shared folder and check whether Box shows files or a login page."""
        self.driver.get(self.shared_url)
        try:
            WebDriverWait(self.driver, 20).until(
                lambda d: "login" in d.current_url.lower()
                or d.find_elements(By.XPATH, "//input[@type='password']")
                or d.find_elements(By.XPATH, "//div[@role='row']")
            )
        except TimeoutException:
            return False
        if "login" in self.driver.current_url.lower():
            return False
        return bool(self.driver.find_elements(By.XPATH, "//div[@role='row']"))

    def _wait_for_manual_verification(self):
        """Box wants a verification code. Pause until it is entered in the Chrome window.
        Only needed once: the saved profile remembers the device afterwards."""
        timeout = int(os.getenv("VERIFY_TIMEOUT", "300"))
        print("\n" + "=" * 60)
        print(" Box is asking for VERIFICATION.")
        print(" Enter the code in the Chrome window.")
        print(" If there is a 'trust this device / remember me' box, TICK IT")
        print(" so future runs skip this step.")
        print(f" Waiting up to {timeout // 60} min...")
        print("=" * 60 + "\n")
        WebDriverWait(self.driver, timeout, poll_frequency=2).until(
            lambda d: d.find_elements(By.XPATH, "//div[@role='row']")
        )
        # make sure we end up on the shared folder, not Box's home page
        if self.shared_url.split("?")[0] not in self.driver.current_url:
            self.driver.get(self.shared_url)
            self.wait.until(EC.presence_of_element_located((By.XPATH, "//div[@role='row']")))
        print("Verification done.")

    def login(self):
        print("Checking Box session...")
        if self._is_logged_in():
            print("Already logged in (saved Chrome profile). Skipping login.")
            return

        print("Not logged in. Navigating to Nike BOX login...")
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

        # Box may now ask for a verification code (new device / 2-step).
        # If the file list doesn't show up soon, wait for a human to enter it.
        try:
            WebDriverWait(self.driver, 15).until(
                EC.presence_of_element_located((By.XPATH, "//div[@role='row']")))
        except TimeoutException:
            self._wait_for_manual_verification()
        print("Login completed.")
        time.sleep(5)
        

    def _wait_for_download(self, files_before, timeout=180):
        """Wait until a new .xlsx finishes downloading and return its path."""
        end = time.time() + timeout
        while time.time() < end:
            # is any download still in progress? (Chrome uses .crdownload OR .tmp)
            in_progress = (
                glob.glob(os.path.join(self.base_path, "*.crdownload"))
                or glob.glob(os.path.join(self.base_path, "*.tmp"))
            )
            if in_progress:
                time.sleep(1)
                continue

            files_now = set(glob.glob(os.path.join(self.base_path, "*")))
            new_files = files_now - files_before

            # only accept a real, completed .xlsx with actual content
            completed = [
                f for f in new_files
                if f.lower().endswith(".xlsx") and os.path.getsize(f) > 0
            ]
            if completed:
                candidate = max(completed, key=os.path.getctime)
                # double-check it's stable (size not still growing)
                size1 = os.path.getsize(candidate)
                time.sleep(2)
                if os.path.getsize(candidate) == size1:
                    return candidate
            time.sleep(1)
        return None


    def clean_folders(self):
        """Delete all files in the download and import folders before a new run.
        (Screenshot folder is intentionally left alone.)"""
        for folder in (self.base_path, self.dest_path):
            if not os.path.isdir(folder):
                print(f"  (skip) folder does not exist: {folder}")
                continue
            print(f"Cleaning {folder} ...")
            for f in glob.glob(os.path.join(folder, "*")):
                try:
                    if os.path.isfile(f):
                        os.remove(f)
                        print(f"  ✓ deleted {os.path.basename(f)}")
                except Exception as e:
                    print(f"  ✗ could not delete {os.path.basename(f)}: {e}")

    def download_file(self):
        self.clean_folders()

        print("Finding files updated 'Today' or 'Yesterday'...")

        today = datetime.now().strftime("%Y%m%d")                            # e.g. 20260715
        yesterday = (datetime.now() - timedelta(days=1)).strftime("%Y%m%d")  # parens = no crash

        # Step 1: collect (filename, day_label) for rows updated Today or Yesterday
        rows = self.driver.find_elements(By.XPATH, "//div[@role='row']")
        matched_files = []
        for row in rows:
            text = row.text
            if "Today" in text:
                label = "Today"
            elif "Yesterday" in text:
                label = "Yesterday"
            else:
                continue                      # skip older rows
            for token in text.split():
                if token.endswith(".xlsx"):
                    matched_files.append((token, label))
                    break

        print(f"Found {len(matched_files)} file(s): {matched_files}")

        if not matched_files:
            print("No files updated today or yesterday — nothing to download.")
            return

        # keep track of (dated_path, clean_name) for the copy step
        renamed_files = []

        # Step 2: download each, re-finding the row fresh each time
        for filename, label in matched_files:
            print(f"Downloading '{filename}' (updated {label})...")
            try:
                # snapshot the folder BEFORE clicking download
                files_before = set(glob.glob(os.path.join(self.base_path, "*")))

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

                # Step 3: wait for the download to finish, then rename
                downloaded = self._wait_for_download(files_before)
                if downloaded:
                    ext = os.path.splitext(downloaded)[1]              # .xlsx
                    clean_name = os.path.basename(downloaded)          # HIT_SU_2027.xlsx
                    stem = os.path.splitext(clean_name)[0]             # HIT_SU_2027

                    if label == "Today":
                        dated_name = f"{stem}_{today}_{today}{ext}"        # HIT_SU_2027_20260715_20260715.xlsx
                    else:  # Yesterday
                        dated_name = f"{stem}_{yesterday}_{today}{ext}"    # HIT_SU_2027_20260714_20260715.xlsx

                    dated_path = os.path.join(self.base_path, dated_name)

                    # if a file with that name already exists, remove it first
                    if os.path.exists(dated_path):
                        os.remove(dated_path)
                    os.rename(downloaded, dated_path)
                    print(f"  ✓ Renamed to {dated_name}")

                    renamed_files.append((dated_path, clean_name))
                else:
                    print(f"  ✗ Download did not complete in time for {filename}")

            except Exception as e:
                print(f"  ✗ Failed on {filename}: {e}")
                self.driver.find_element(By.TAG_NAME, "body").send_keys(Keys.ESCAPE)
                continue

        # Step 4: after ALL downloads, copy clean (undated) copies to the destination
        self.copy_clean_copies(renamed_files)

        # # Step 5: screenshot the Import folder for the email
        # shot_path = self.screenshot_import_folder()

        # #Step 6: Email it to EK523
        # self.send_email(shot_path)

    def copy_clean_copies(self, renamed_files):
        if not renamed_files:
            print("Nothing to copy.")
            return

        os.makedirs(self.dest_path, exist_ok=True)
        print(f"\nCopying {len(renamed_files)} file(s) to {self.dest_path} (date removed)...")

        for dated_path, clean_name in renamed_files:
            # Step 4a: drop duplicate rows from the dated download itself — other
            # jobs load the download folder, so it must be clean too. The import
            # copy is then made from the cleaned file.
            source_clean = True
            try:
                remove_duplicate_rows(dated_path)
            except Exception as e:
                source_clean = False
                print(f"  ✗ Duplicate check failed on {os.path.basename(dated_path)}: {e}")

            try:
                dest_file = os.path.join(self.dest_path, clean_name)
                shutil.copy2(dated_path, dest_file)   # copy2 preserves timestamps
                print(f"  ✓ Copied → {clean_name}")
            except Exception as e:
                print(f"  ✗ Failed to copy {clean_name}: {e}")
                continue

            # Step 4b: if the download could not be cleaned, clean the import copy
            if not source_clean:
                try:
                    remove_duplicate_rows(dest_file)
                except Exception as e:
                    print(f"  ✗ Duplicate check failed on {clean_name}: {e}")

    def screenshot_import_folder(self):
        """Open the download folder in Explorer and save a screenshot for emailing."""
        try:
            print("Opening Import folder for screenshot...")
            # open the folder in a File Explorer window
            os.startfile(self.base_path)
            time.sleep(3)  # give Explorer time to open and render

            # Read the last path of the full path so we get the folder name "Import"
            folder_name = os.path.basename(self.base_path)
            
            #Loop grabs the first Explorer window with the title which matches the folder_name "Import"
            win = None                                    # start with "nothing found yet"
            for w in gw.getWindowsWithTitle(folder_name): # get a LIST of matching windows, loop over them
                win = w                                   # take this one
                break                                     # stop immediately — we only want the first
            
            if win is None:
                print("  ✗ Could not find the Explorer window — capturing full screen instead.")
                # screenshot = pyautogui.screenshot()
                # all_screens=True so it still works across both monitors
                screenshot = ImageGrab.grab(all_screens=True) #Tested ; Working well
            else:
                try:
                    win.activate() # bring Explorer with the path "Import" window to front
                except Exception:
                    try:
                        win.minimize() # Minimize the windows
                        time.sleep(0.5)
                        win.restore() # Restore the window
                    except Exception:
                        pass

                time.sleep(3)
                # bbox = (win.left, win.top, win.left + win.width, win.top + win.height) #Build a rectangle that tell the libary(pyautogui) which area need to be screenshot of the screen
                # Use this version if the attributes are properties:
                left = int(win.left)
                top = int(win.top)
                right = left + int(win.width)
                bottom = top + int(win.height)

                bbox = (left, top, right, bottom)
                print(f"Capturing window with bbox: {bbox}")
                screenshot = ImageGrab.grab(bbox=bbox) #Working but folder need to be in the main screen
                # screenshot = ImageGrab.grab(bbox=bbox, all_screens=true) #Not Working
                # screenshot = pyautogui.screenshot()  # full screen screenshot

            today = datetime.now().strftime("%Y%m%d")
            # Where the screenshit will be saved
            shot_path = os.path.join(self.screenshot_path, f"Import_screenshot_{today}.png")
            screenshot.save(shot_path)
            print(f"  ✓ Screenshot saved to {shot_path}")
            return shot_path
        except Exception as e:
            print(f"  ✗ Screenshot failed: {e}")
            return None

    def send_email(self, shot_path):
        """Compose an Outlook email with the screenshot embedded inline."""
        if not shot_path or not os.path.exists(shot_path):
            print("  ✗ No screenshot to send.")
            return

        try:
            print("Composing Outlook email...")
            outlook = win32.Dispatch("Outlook.Application") #Open outlook application
            print("  ok: Dispatch")
            mail = outlook.CreateItem(0)  # 0 = MailItem
            print("  ok: CreateItem")

            mail.To = require_env("MAIL_TO")
            mail.CC = os.getenv("MAIL_CC", "")
            mail.Subject = os.getenv("MAIL_SUBJECT", "RE: EXCEL BOM")
            print("  ok: fields set")

            # attach the image and give it a Content-ID so we can reference it inline
            attachment = mail.Attachments.Add(shot_path) # Attach screenshot file to email
            print("  ok: attachment added")
            cid = "import_screenshot" # Define the screenshot an ID so HTML body can use it to display the image in the email
            attachment.PropertyAccessor.SetProperty(
                "http://schemas.microsoft.com/mapi/proptag/0x3712001F", cid  # Attach the image to a Content-ID so <img src="cid:..."> in the HTML can point to it
            )
            print("  ok: cid set")

            # HTML body with the inline image
            greeting = os.getenv("MAIL_GREETING", "Hello")
            body_text = os.getenv("MAIL_BODY_TEXT", "BOM Excel update.")
            mail.HTMLBody = f"""
                <p>{greeting}</p>
                <p><b>{body_text}</b></p>
                <img src="cid:{cid}">
            """

            if self.auto_send: #Sent mail automatically but right now it off
                mail.Send() 
                print("  ✓ Email sent automatically.")
            else:
                mail.Display()  # opens the draft for review
                print("  ✓ Draft opened for review.")

        except Exception as e:
            print(f"  ✗ Email failed: {e}")

    def run(self):
        try:
            self.login()
            time.sleep(5)
            self.download_file()

        except Exception as e:
            print(f"Error occurred: {e}")
            # input("Error occurred. Press Enter to close the browser...")

        finally:
            # input("Press Enter to close the browser...")
            print("Closing browser...")
            self.driver.quit()

        # Step 5: screenshot the Import folder for the email
        shot_path = self.screenshot_import_folder()
        #Step 6: Email it to EK523
        self.send_email(shot_path)


if __name__ == "__main__":
    automator = NikeBOXAutomator()
    automator.run()