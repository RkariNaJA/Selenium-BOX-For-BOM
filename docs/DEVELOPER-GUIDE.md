# Nike BOX BOM Downloader — Developer Guide

> The technical guide: the step-by-step run, the call chain, every `.env` setting, the file
> tree and the caveats. For a short overview of what this does, see the
> **[README](../README.md)**.

A small Selenium automation that logs into **Box** (box.com), finds the BOM
spreadsheets that were **updated today or yesterday**, downloads them,
date-stamps the
originals, drops a clean (undated) copy into the local import folder that the
BOM system picks up, then **screenshots the import folder and emails it** via
Outlook.

It replaces the manual weekly routine of opening the shared Box folder,
spotting recently updated files, downloading each one, copying it into the
import directory, and sending the confirmation email.

> ⚠️ **Run it on Monday.** The script is meant to be run once at the start of
> the week — it only grabs files whose Box "Updated" column says **Today** or
> **Yesterday**. Anything older is skipped, so a file updated on Friday is
> still missed by a Monday run.

---

## What it does (step by step)

1. **Log in** to the shared Box folder using the credentials from `.env`.
2. **Scan the file list** and collect every `.xlsx` whose row shows **"Today"**
   or **"Yesterday"** in the Updated column, remembering which label it had.
3. **Download each file** one at a time (right-click → Download), waiting for
   each download to fully finish before moving on (it watches for
   `.crdownload` / `.tmp` temp files and a stable file size).
4. **Date-stamp the original** in the download folder, e.g.
   `HIT_SU_2027.xlsx` → `HIT_SU_2027_YYYYMMDD_YYYYMMDD.xlsx`.
5. **Remove duplicate rows** from the date-stamped file
   (`remove_duplicate_rows()`): a row whose every cell matches an earlier row
   is deleted, the first copy is kept, and each removed row is printed
   (`row 58082 = row 58081 BOM_ITM_ID … / STYLE_CW_CD …`). The download folder
   is cleaned too because other jobs (e.g. the one that fills
   `MASTER_EXCELBOM`) load it. Then **copy a clean (undated) copy** of each
   file to the final import folder, keeping the original name
   (`HIT_SU_2027.xlsx`) — this is what the BOM import expects. If the
   duplicate check fails on the dated file, the import copy is checked instead.
6. **Screenshot the import folder** by opening it in File Explorer, bringing
   that window to the front, and capturing **just that window** (cropped to its
   exact position and size), saving a dated PNG
   (`Import_screenshot_YYYYMMDD.png`) to the screenshot folder. If the window
   can't be found, it falls back to a full-screen capture.
7. **Email the screenshot** through Outlook with the image **embedded inline**
   in the body. In development it opens a **draft to review**; in production it
   **sends automatically** (controlled by the `auto_send` flag).

If no files were updated today or yesterday, it prints a message and exits
without downloading anything.

---

## Execution flow

Python reads the file top to bottom, but the `def` blocks are only
**definitions** — they don't run until called. The only code that runs on its
own is the `if __name__ == "__main__":` block at the **bottom**, which is the
real entry point. From there the calls cascade: `run()` calls the download
routine, which in turn calls the copy, screenshot, and email steps in order.

So the _file layout_ (which method is written where) doesn't affect the order —
the **call chain** below does.

```text
__main__ (bottom of file — entry point)
│
▼
NikeBOXAutomator() → __init__ (paths, flags, start Chrome on the saved profile)
│
▼
run()
│
├──► login() reuse the saved session, or sign in (email, password,
│                wait for a verification code if Box asks), then wait 5 s
│
├──► download_file()
│ │
│ ├─ clean_folders() → empty the download and import folders
│ ├─ scan rows → collect "Today" / "Yesterday" files
│ ├─ for each file:
│ │ right-click → Download
│ │ \_wait_for_download() (wait until complete)
│ │ rename → NAME_<updated>_<today>.xlsx
│ │ └─ loop back for next file
│ │
│ └─ copy_clean_copies() → import folder
│     └─ remove_duplicate_rows() on each dated file, then copy
│
├──► finally: driver.quit() closes Chrome
│
├──► screenshot_import_folder() → returns shot_path
└──► send_email(shot_path) → Outlook draft/send
```

**Runtime order (what happens when):**

1. `NikeBOXAutomator()` → `__init__` (paths, `auto_send` flag, start Chrome on the saved profile)
2. `run()`
3. → `login()`
4. → `download_file()`
5. &nbsp;&nbsp;&nbsp;→ `copy_clean_copies()` → `remove_duplicate_rows()` per file
6. → `finally:` close the browser
7. → `screenshot_import_folder()` (returns `shot_path`)
8. → `send_email(shot_path)`

> Note: the screenshot and the email run after the `finally:` block, so they
> still happen when the Box part fails. The mail then shows whatever is in the
> folder, which may be nothing.

---

## Requirements

- **Windows** with **Google Chrome** installed
- **Outlook (classic) desktop app** installed and signed in (used to send mail)
- **Python 3.9+**
- Python packages:
  - `selenium`
  - `webdriver-manager` (still imported by `main.py`; Selenium's own driver
    manager now finds the matching ChromeDriver)
  - `python-dotenv`
  - `pyautogui` (captures the screenshot)
  - `pygetwindow` (finds the Explorer window so the shot is cropped to it)
  - `pywin32` (drives Outlook via COM)
- Network access to `box.com` and permission to the shared BOM folder
- An **active, unlocked desktop session** — the screenshot step captures the
  visible screen, so it won't work headless or on a locked screen.

Install the packages:

```bash
pip install selenium webdriver-manager python-dotenv pyautogui pygetwindow pywin32 Pillow SQLAlchemy

```

---

## Setup

All machine-specific settings — credentials, the Box link, folder paths, mail
recipients — live in a **`.env`** file. Nothing sensitive is hardcoded in the
scripts.

1. Copy the template and fill it in:

   ```bash
   copy .env.example .env
   ```

   > 🔒 `.env` holds real credentials and the Box shared link. It is listed in
   > `.gitignore` — **never commit it or share it.**

2. Fill in the values:

   | Variable                                            | Meaning                                                                                                    |
   | --------------------------------------------------- | ---------------------------------------------------------------------------------------------------------- |
   | `BOX_EMAIL`                                         | Box account used to sign in                                                                                |
   | `BOX_PASSWORD`                                      | That account's password                                                                                    |
   | `BOX_SHARED_URL`                                    | The `https://app.box.com/s/...` shared-folder link (**a secret** — anyone holding it can reach the folder) |
   | `DOWNLOAD_DIR`                                      | Where Chrome downloads files (and the date-stamped copies are kept)                                        |
   | `IMPORT_DIR`                                        | Final import folder — clean, undated copies land here                                                      |
   | `SCREENSHOT_DIR`                                    | Where the dated folder screenshots are saved                                                               |
   | `BOM_BASE_DIR`                                      | Where `adjustFile.py` writes `BOM1.xlsx`…`BOM5.xlsx`                                                       |
   | `MAIL_TO` / `MAIL_CC`                               | Recipients, separated by `;`                                                                               |
   | `MAIL_SUBJECT` / `MAIL_GREETING` / `MAIL_BODY_TEXT` | Contents of the notification mail                                                                          |
   | `AUTO_SEND`                                         | `false` → **dev**: opens a draft to review. `true` → **production**: sends automatically                   |
   | `DTEXEC_PATH`                                       | Path to SQL Server's `dtexec.exe`                                                                          |
   | `SSIS_PACKAGE_PATH`                                 | Path to the `IMPORT_BOMNIKE` `Package.dtsx`                                                                |

   `DOWNLOAD_DIR` must already exist and be writable. `IMPORT_DIR` and
   `SCREENSHOT_DIR` are created automatically if missing (via
   `os.makedirs(..., exist_ok=True)`).

   Any missing variable raises a clear `Missing required setting '<NAME>'`
   error at startup rather than failing silently mid-run.

---

## How to run

```bash
python main.py
```

A new Chrome window opens and drives itself through login and the downloads.
The terminal prints progress for each file (found → downloading → renamed →
copied → duplicate check). When the downloads are done, Chrome closes on its own. Then it opens
the download folder in Explorer, captures a screenshot, and either opens an
Outlook draft (dev) or sends the mail (production).

Each run starts a fresh Chrome on a profile the script keeps between runs
(`%LOCALAPPDATA%\NikeBoxChromeProfile`, or `CHROME_PROFILE_DIR` in `.env`).
Chrome 136+ blocks automation on your everyday Chrome profile, so the script
can't share it and uses its own. On the first run Box asks for the email,
password and a verification code: the script fills in the email and password,
then waits up to `VERIFY_TIMEOUT` seconds (default 300) for you to type the
code in the Chrome window. Tick "trust this device" if Box offers it. Later
runs find the saved session and skip the login entirely. Close any Chrome
window left open on that profile before a run, or Chrome refuses to start.

---

## Files

```text
BOX Selenium For BOM/
│
├─ FlowBOM.py            ★ Orchestrator — run this for the full flow
│                          Runs each script in FLOWBOM_SCRIPTS as a subprocess
│                          (default: main.py → adjustFile.py), timing each step
│                          and writing a run log. Stops at the first failure when
│                          FLOWBOM_STOP_ON_FAIL is set, and prints a
│                          SUCCESS/FAILED tally at the end. Forces stdout to
│                          UTF-8 so the Thai and emoji output survives a legacy
│                          Windows code page.
│
├─ main.py               Step 1 — download from Box, then email
│                          remove_duplicate_rows()      deletes full-row duplicates from a
│                                                       dated download (called by copy_clean_copies)
│                          class NikeBOXAutomator:
│                            login()                    Chrome + Selenium into the shared Box link
│                            clean_folders()            clears the download/import folders first
│                            download_file()            finds rows marked Today or Yesterday,
│                                                       downloads each, date-stamps it
│                                                       NAME_<updated>_<today>.xlsx
│                            _wait_for_download()       polls until the .crdownload settles (180 s cap)
│                            copy_clean_copies()        cleans each dated file, then drops
│                                                       undated copies into IMPORT_DIR
│                            screenshot_import_folder() opens the folder, crops to that window
│                            send_email()               Outlook via COM; AUTO_SEND=false only drafts
│
├─ adjustFile.py         Step 2 — reshape the workbook, then load it
│                          _remove_duplicate_rows()  deletes rows that became exact copies
│                                                    once the columns were removed (BOMn.xlsx)
│                          class NikeBoxAdjustFile:
│                            adjustFile()          deletes the unused columns and builds SEASON_U
│                            _build_season_column()  the SEASON_U derivation
│                            _last_contiguous_row()  finds the real end of data (stops at the
│                                                    first gap, so trailing junk is ignored)
│                            runImport()           invokes the SSIS package via dtexec.exe
│
├─ Version/              Archived snapshots — none of these are run
│  ├─ Version1.py          Monday-only; download + date-stamp, no copy-to-import
│  ├─ Version2.py          adds the copy-to-import step
│  └─ Version3.py          Yesterday-only stopgap (the "Today" check commented out).
│                          It traded one blind spot for the other; main.py now
│                          handles both labels, which supersedes it.
│  ├─ Version4.py          Today + Yesterday, fresh Chrome per run: the same
│                          code main.py runs now.
│  └─ __pycache__/         compiled bytecode (git-ignored)
│
├─ .env                  ⚠️ Real credentials and paths. Git-ignored — never commit.
│                          Box login, the shared URL, DOWNLOAD_DIR / IMPORT_DIR /
│                          SCREENSHOT_DIR, the mail fields, AUTO_SEND, dtexec +
│                          package paths, and the FLOWBOM_* settings.
├─ .env.example          Template of every key above, with the values stripped.
│                          Copy to .env and fill in. This one IS committed.
├─ .gitignore            Keeps secrets and business data out of git: .env, all
│                          *.xlsx/*.xls/*.csv, IMPORT/, Screenshot/, *.png,
│                          logs, __pycache__, venvs.
├─ README.md             GitHub landing page: what this does, for anyone.
├─ docs/DEVELOPER-GUIDE.md  This file.
├─ .claude/              Editor-local Claude Code settings (git-ignored).
└─ __pycache__/          Compiled bytecode (git-ignored).
```

**Not in the repo — created at runtime, and all git-ignored.** The paths come from
`.env`, so yours may differ:

| Path               | Set by | What lands there                                     |
| ------------------ | ------ | ---------------------------------------------------- |
| `DOWNLOAD_DIR`     | `.env` | Raw downloads from Box, then the date-stamped copies, duplicate rows removed |
| `IMPORT_DIR`       | `.env` | The undated copies the BOM system picks up, duplicate rows removed |
| `SCREENSHOT_DIR`   | `.env` | The cropped folder screenshot that gets emailed      |
| `FLOWBOM_LOG_FILE` | `.env` | Per-run log from the orchestrator                    |

> **Entry points:** `python FlowBOM.py` for the whole flow, or run `main.py` and
> `adjustFile.py` individually — both have an `if __name__ == "__main__"` block.

---

## Notes & caveats

- **Selenium is brittle by nature.** If Box changes its page layout, the
  element lookups (email/password fields, the row list, the Download button)
  may need updating. The script uses flexible XPaths to reduce this, but a
  major Box UI change can still break it.
- **One file at a time.** Downloads are processed sequentially and each one is
  verified complete before the next starts, so a slow file won't get truncated.
- **Re-running the same day** is safe: a date-stamped file that already exists
  is removed and re-created, and the clean copy is overwritten.
- **Duplicates mean the whole row matches.** `remove_duplicate_rows()` only
  deletes a row when all its cells equal an earlier row. It does not use a
  key such as `BOM_ITM_ID` + `STYLE_CW_CD`: one BOM item has one row per
  color, so thousands of rows share that key and are real data. In the
  Nov 2026 files each workbook had 10 duplicates, all style HM9058 (sewing
  thread, every colorway listed twice) — that comes from Nike's file on Box.
- **The duplicate check is slow on big files.** It loads and re-saves each
  workbook with openpyxl: about 80 s for the 11 MB HIT_HO file, more for the
  25 MB SP/SU files. A file with no duplicates is not re-saved. If the check
  fails on a dated file it prints `✗ Duplicate check failed…` and checks the
  import copy instead; if that fails too, the file goes to the import with
  its duplicates.
- **Duplicates are removed twice, on purpose.** `main.py` cleans the downloaded
  files (all 56 columns). `adjustFile.py` cleans BOM1…BOM5 again after it
  deletes columns, because rows that differed only in a deleted column are
  now identical.
- **Two database tables, two sources.** The `IMPORT_BOMNIKE` package empties
  `HIT_BOMNIKE` and reloads it from BOM1…BOM5.xlsx (27 columns). A separate
  job, not in this repo, loads `MASTER_EXCELBOM` (all 56 Box columns, plus
  `INSERTDATE`) from the downloaded files — so a duplicate in the download
  folder shows up there, and in `VIEW_MASTER_BOM_DETECT`, even when the
  import copies are clean. That is why the dated files are cleaned too
  (Dec 2026: style JX5413 SP28 came from Box with every row twice).
- **Keep the output on a console.** The `✓` / `✗` progress marks can't be
  written to a Windows cp1252 pipe or file, so `python main.py > log.txt`
  stops with `UnicodeEncodeError`. Run it in a console window, or set
  `PYTHONIOENCODING=utf-8` before redirecting.
- **"Today" / "Yesterday" are Box's own labels**, based on Box's timezone/clock
  — that's why the Monday-morning run works.
- **The two dates in a filename can differ.** A file updated yesterday is saved
  as `NAME_<yesterday>_<today>.xlsx`; a file updated today gets the same date
  twice. The first date is when Box says it changed, the second is the run date.
- **The screenshot is cropped to the Explorer window.** The script opens the
  import folder, finds the window by its title (the folder name, e.g.
  `Import`), brings it to the front with `activate()`, and captures only that
  window's rectangle. Notes:
  - The window must actually come to the **front** — if another window covers
    it, the capture grabs those pixels instead. If `activate()` proves
    unreliable on this machine, use the `minimize()` / `restore()` workaround.
  - Matching is by title **substring**, so avoid having another window with the
    folder name in its title open at the same time.
  - If no matching window is found, it falls back to a **full-screen** capture
    so you still get an image to email.
- **Outlook must be installed and signed in.** The email is sent as the
  signed-in Outlook user via COM, so no SMTP server or password is needed.
  With `auto_send = True`, Outlook may show a one-time security prompt
  depending on your organization's settings.
- **Inline image** is embedded using a `Content-ID` (CID) on the attachment
  referenced by `<img src="cid:...">` in the HTML body. The CID in the body
  must match the one set on the attachment.
- **The Box shared-folder link is a credential.** It lives in `.env` as
  `BOX_SHARED_URL`; update it there if the shared folder changes. Anyone who
  obtains that link may be able to reach the folder without signing in, so
  treat it like a password — don't paste it into issues, commits or chats.
