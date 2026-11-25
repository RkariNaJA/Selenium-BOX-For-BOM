# Diagram Flow

How the BOM job moves Nike BOM workbooks from Box into the database. Settings in CAPITALS come from `.env` (see `.env.example`).

## 1. Overview

What runs where: FlowBOM.py runs main.py then adjustFile.py, each as its own Python process.

```text
┌────────────────────────────────┐        ┌────────────────────────────────┐
│ FlowBOM.py (runner)            │───────▶│ FlowBOM_Log.txt                │
│ python FlowBOM.py              │ append │ DESKTOP_PATH (default Desktop) │
│                                │        │                                │
│ Runs FLOWBOM_SCRIPTS in order: │        │ Start, end, duration, status   │
│  1. main.py                    │        │ One line per script:           │
│  2. adjustFile.py              │        │  SUCCESS / FAILED / SKIPPED    │
│ Fail + FLOWBOM_STOP_ON_FAIL    │        │  / NOT FOUND                   │
│  -> skip the rest              │        └────────────────────────────────┘
│ Exit 1 if any step failed      │
└───────────────┬────────────────┘
                │ subprocess 1
                ▼
┌────────────────────────────────┐        ┌────────────────────────────────┐
│ main.py  (NikeBOXAutomator)    │───────▶│ Box (app.box.com)              │
│                                │Selenium│ BOX_SHARED_URL shared folder   │
│ 1. Attach / launch Chrome      │◀───────│                                │
│ 2. Log in to Box               │ .xlsx  │ Driven through Chrome          │
│ 3. Download Today/Yesterday    │        │ debug port 127.0.0.1:9222      │
│ 4. Copy clean files to IMPORT  │        │ profile NikeBoxChromeProfile   │
│ 5. Screenshot DOWNLOAD_DIR     │        └────────────────────────────────┘
│ 6. Outlook mail (draft/send)   │
└───────────────┬────────────────┘
                │ subprocess 2 (if main.py exits 0)
                ▼
┌────────────────────────────────┐        ┌────────────────────────────────┐
│ adjustFile.py                  │───────▶│ SSIS IMPORT_BOMNIKE            │
│ (NikeBoxAdjustFile)            │ dtexec │ DTEXEC_PATH                    │
│                                │        │ SSIS_PACKAGE_PATH              │
│ 1. IMPORT_DIR/HIT_*.xlsx       │        │                                │
│    -> BOM1..BOM5.xlsx          │        │ Loads BOM1..BOM5.xlsx          │
│ 2. dtexec /f Package.dtsx      │        │ into the database              │
└────────────────────────────────┘        └────────────────────────────────┘
```

## 2. main.py: Chrome and Box login

How main.py gets a logged-in Box session, reusing the automation Chrome when it is already open.

```text
┌──────────────────────────────────────────────┐
│ NikeBOXAutomator.__init__  (main.py)         │
│                                              │
│ Read .env: BOX_EMAIL, BOX_PASSWORD,          │
│  BOX_SHARED_URL, DOWNLOAD_DIR, IMPORT_DIR,   │
│  SCREENSHOT_DIR, AUTO_SEND                   │
└──────────────────────┬───────────────────────┘
                       │ _attach_or_launch_chrome()
                       ▼
┌──────────────────────────────────────────────┐
│ Chrome on 127.0.0.1:CHROME_DEBUG_PORT (9222) │
│                                              │
│ 1. Port open? -> reuse that Chrome           │
│ 2. Not open?  -> start chrome.exe with       │
│    --remote-debugging-port, --user-data-dir  │
│    (CHROME_PROFILE_DIR), wait up to 20 s     │
│ 3. Attach Selenium via debuggerAddress       │
│ 4. CDP setDownloadBehavior -> DOWNLOAD_DIR   │
└──────────────────────┬───────────────────────┘
                       │ login()
                       ▼
┌──────────────────────────────────────────────┐        ┌────────────────────────────┐
│ login()  - new tab, then _is_logged_in()     │───────▶│ app.box.com                │
│                                              │ HTTPS  │                            │
│ 1. Open BOX_SHARED_URL, wait up to 20 s      │◀───────│ Login + verification       │
│ 2. File rows (div[role=row]) shown?          │        │ Profile remembers the      │
│    -> already logged in, skip to download    │        │ device for next runs       │
│ 3. Login page? -> app.box.com/login,         │        └────────────────────────────┘
│    type email, Next, password, Log in        │
│ 4. No file rows after 15 s? -> wait for a    │
│    person to enter the Box code in Chrome    │
│    (VERIFY_TIMEOUT, default 300 s)           │
│ 5. Back on BOX_SHARED_URL -> logged in       │
└──────────────────────┬───────────────────────┘
                       │ download_file()
                       ▼
┌──────────────────────────────────────────────┐
│ Section 3: download and copy                 │
└──────────────────────────────────────────────┘
```

## 3. main.py: download and copy

Which files are downloaded, how they are renamed, and what lands in IMPORT_DIR.

```text
┌────────────────────────────────────────────────┐
│ clean_folders()                                │
│                                                │
│ Delete every file in DOWNLOAD_DIR              │
│ and IMPORT_DIR (SCREENSHOT_DIR is kept)        │
└───────────────────────┬────────────────────────┘
                        │
                        ▼
┌────────────────────────────────────────────────┐
│ download_file() - find rows                    │
│                                                │
│ Each div[role=row] on the shared folder:       │
│  'Today' or 'Yesterday' in text -> keep        │
│  the first *.xlsx token as the file name       │
│ None found? -> stop, nothing to download       │
└───────────────────────┬────────────────────────┘
                        │ for each file
                        ▼
┌────────────────────────────────────────────────┐        ┌──────────────────────────┐
│ Download one file                              │───────▶│ Box shared folder        │
│                                                │ click  │                          │
│ 1. Snapshot DOWNLOAD_DIR                       │◀───────│ Right-click menu         │
│ 2. Right-click the row -> 'Download'           │ .xlsx  │ -> Download              │
│ 3. _wait_for_download(): no .crdownload/.tmp,  │        └──────────────────────────┘
│    new .xlsx, size stable 2 s (max 180 s)      │
│ 4. Rename to <stem>_<day>_<today>.xlsx         │
│    <day> = today or yesterday (YYYYMMDD)       │
│ 5. Error? -> Esc, go to the next file          │
└───────────────────────┬────────────────────────┘
                        │ copy_clean_copies()
                        ▼
┌────────────────────────────────────────────────┐
│ IMPORT_DIR                                     │
│                                                │
│ Undated copy of each file (shutil.copy2):      │
│  HIT_FA_2027.xlsx, HIT_HO_2027.xlsx, ...       │
└────────────────────────────────────────────────┘
```

## 4. main.py: screenshot and email

After Box is done (even if it failed), main.py screenshots the download folder and mails it.

```text
┌──────────────────────────────────────────────┐
│ _release_browser()  (always, in finally)     │
│                                              │
│ Close our tab, stop chromedriver.            │
│ Chrome stays open and logged in.             │
└──────────────────────┬───────────────────────┘
                       │
                       ▼
┌──────────────────────────────────────────────┐
│ screenshot_import_folder()                   │
│                                              │
│ 1. Open DOWNLOAD_DIR in Explorer, wait 3 s   │
│ 2. Window with that folder name found?       │
│    -> activate it, grab its bbox             │
│    no -> grab all screens                    │
│ 3. Save SCREENSHOT_DIR/                      │
│    Import_screenshot_<YYYYMMDD>.png          │
└──────────────────────┬───────────────────────┘
                       │ shot_path
                       ▼
┌──────────────────────────────────────────────┐        ┌────────────────────────┐
│ send_email()                                 │───────▶│ Outlook                │
│                                              │  COM   │ win32com Dispatch      │
│ To MAIL_TO, CC MAIL_CC, MAIL_SUBJECT         │        │ Outlook.Application    │
│ HTML body: MAIL_GREETING, MAIL_BODY_TEXT     │        └────────────────────────┘
│ Screenshot inline (cid:import_screenshot)    │
│                                              │
│ AUTO_SEND=true  -> mail.Send()               │
│ AUTO_SEND=false -> mail.Display() draft      │
└──────────────────────────────────────────────┘
```

## 5. adjustFile.py: format and import

Turns the five downloaded workbooks into BOM1..BOM5.xlsx and runs the SSIS import.

```text
┌──────────────────────────────────────────────┐
│ IMPORT_DIR  (from main.py)                   │
│                                              │
│ HIT_FA_2027.xlsx  -> BOM1.xlsx               │
│ HIT_HO_2027.xlsx  -> BOM2.xlsx               │
│ HIT_SP_2027.xlsx  -> BOM3.xlsx               │
│ HIT_SU_2027.xlsx  -> BOM4.xlsx               │
│ HIT_HO_2026.xlsx  -> BOM5.xlsx               │
└──────────────────────┬───────────────────────┘
                       │ adjustFile(), each job
                       ▼
┌──────────────────────────────────────────────┐
│ Format one workbook (openpyxl)               │
│                                              │
│ 1. Open Sheet1 (or the active sheet)         │
│ 2. Delete columns in order:                  │
│    E x3, L x4, M x3, N x7, Z x1, AA x12      │
│ 3. AA1 = 'SEASON_U'                          │
│ 4. AA2..last F row = F & RIGHT(G, 2)         │
│ 5. Save BOM_BASE_DIR/BOMn.xlsx               │
└──────────────────────┬───────────────────────┘
                       │ runImport()
                       ▼
┌──────────────────────────────────────────────┐        ┌──────────────────────────┐
│ dtexec /f SSIS_PACKAGE_PATH                  │───────▶│ SQL Server database      │
│                                              │  SSIS  │                          │
│ Package IMPORT_BOMNIKE loads                 │        │ BOM tables loaded        │
│ BOM1..BOM5.xlsx into the database.           │        │ by the package           │
│ Non-zero exit -> adjustFile.py fails         │        └──────────────────────────┘
└──────────────────────────────────────────────┘
```
