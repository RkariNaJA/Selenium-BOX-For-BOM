# Nike BOX BOM Downloader

**Collects the week's updated BOM spreadsheets from Box, files them where the BOM import expects them, loads them into SQL Server, and emails a screenshot as proof.**

<p>
  <img alt="Python 3.9+" src="https://img.shields.io/badge/Python-3.9%2B-3776AB?logo=python&logoColor=white">
  <img alt="Selenium" src="https://img.shields.io/badge/Selenium-Chrome%20automation-43B02A?logo=selenium&logoColor=white">
  <img alt="Google Chrome" src="https://img.shields.io/badge/Chrome-webdriver--manager-4285F4?logo=googlechrome&logoColor=white">
  <img alt="pywin32 drives Outlook by COM" src="https://img.shields.io/badge/pywin32-Outlook%20COM-0078D4">
  <img alt="SQL Server SSIS via dtexec" src="https://img.shields.io/badge/SQL%20Server-SSIS%20via%20dtexec-CC2927">
  <img alt="Windows only" src="https://img.shields.io/badge/platform-Windows%20only-0078D4">
  <img alt="Status: internal deployment" src="https://img.shields.io/badge/status-internal%20deployment-success">
</p>

Used at **Hi-Tech Apparel**. One command replaces the whole Monday-morning routine: open the shared
Box folder, spot which BOM files changed, download them, copy them into the import directory, run
the SSIS load, and send the confirmation mail.

```
Box (updated today/yesterday)  →  date-stamped + clean copies  →  SSIS import  →  Outlook proof mail
```

---

## The problem it solves

Every week someone had to open a shared Box folder, read the *Updated* column to work out which BOM
spreadsheets had actually changed, download them one at a time, rename them, copy a clean copy into
the folder the BOM system watches, kick off the import, then screenshot the folder and email it so
the team knew it was done. Miss one file and the BOM data is quietly wrong all week.

The script does the same steps, in the same order, and refuses to guess:

- **Only files Box itself marks "Today" or "Yesterday"** are picked up — nothing older is touched.
- **Each download is verified complete** (it watches for `.crdownload`/`.tmp` and a stable file
  size) before the next one starts, so a slow file can't arrive truncated.
- **Two copies, two jobs** — the original is date-stamped in the download folder
  (`HIT_SU_2027_YYYYMMDD_YYYYMMDD.xlsx`), and a clean, undated copy goes to the import folder,
  because that's the exact name the BOM import expects.
- **Duplicate rows are dropped before the import.** Nike's files sometimes list the same row twice
  (every cell identical). The dated download keeps the first one and the run prints which rows it
  removed; the import copy is made from that cleaned file, so both folders are free of duplicates
  (other jobs load the download folder too).
- **The proof mail is real** — the screenshot is cropped to the actual Explorer window showing the
  import folder, embedded inline in the mail body.
- **Nothing sensitive is in the code.** Credentials, the Box shared link and every path live in
  `.env`; a missing one fails loudly at startup instead of halfway through.

> ⚠️ **Run it on Monday.** Only files Box labels *Today* or *Yesterday* are collected, so a file
> updated on Friday is already out of reach by Tuesday.

---

## What one run does

| # | Step | Detail |
|---|------|--------|
| 1 | Log in to Box | Selenium + Chrome, credentials from `.env` |
| 2 | Scan the file list | keeps every `.xlsx` row marked *Today* or *Yesterday* |
| 3 | Download each one | right-click → Download, one at a time, waiting for each to finish |
| 4 | Date-stamp the original | `NAME_<box-updated-date>_<run-date>.xlsx` |
| 5 | Clean + copy | delete rows that are exact copies of an earlier row from the dated file, then copy it undated, original name, into the import folder |
| 6 | Reshape + load | `adjustFile.py` drops the unused columns, builds `SEASON_U`, deletes rows that became exact copies once those columns were gone, then runs the `IMPORT_BOMNIKE` SSIS package through `dtexec.exe` |
| 7 | Screenshot + email | captures the import-folder window and mails it inline through Outlook |

If nothing was updated today or yesterday it says so and exits without downloading anything.

---

## Running it

```bash
pip install selenium webdriver-manager python-dotenv pyautogui pygetwindow pywin32 Pillow SQLAlchemy
copy .env.example .env      # then fill it in
python FlowBOM.py           # the whole flow
```

Or run a stage on its own: `python main.py` (download + mail), `python adjustFile.py` (reshape +
SSIS load).

**Needs:** Windows, Chrome, Outlook (classic) signed in, SQL Server's `dtexec.exe`, access to the
shared Box folder — and an **unlocked desktop session**, because step 6 captures the real screen.

`AUTO_SEND=false` opens the mail as a **draft to review** (dev); `true` sends it automatically
(production).

---

## Under the hood

| | |
|---|---|
| **Orchestrator** | [`FlowBOM.py`](FlowBOM.py) — runs each script in `FLOWBOM_SCRIPTS` as a subprocess, times every step, writes a run log, and prints a SUCCESS/FAILED tally |
| **Step 1** | [`main.py`](main.py) — `NikeBOXAutomator`: `login` → `download_file` → `copy_clean_copies` (`remove_duplicate_rows`, then copy) → `screenshot_import_folder` → `send_email` |
| **Step 2** | [`adjustFile.py`](adjustFile.py) — `NikeBoxAdjustFile`: `adjustFile`, `_build_season_column`, `_last_contiguous_row`, `runImport` (dtexec) |
| **Archived** | `Version/` — earlier snapshots kept for reference; none of them run |

---

## Documentation

**[docs/DEVELOPER-GUIDE.md](docs/DEVELOPER-GUIDE.md)** — the full guide: the call chain and why the
runtime order differs from the file layout, every `.env` variable, the annotated file tree, and the
caveats worth knowing (Selenium brittleness, how the window screenshot can grab the wrong pixels,
Outlook's COM prompt, and why the Box shared link is itself a credential).

---

<sub>Internal tool for HI-TECH APPAREL · `.env`, every spreadsheet, the download/import/screenshot
folders and the logs are excluded by `.gitignore` — no credentials or business data are in this
repo. `.env.example` is the committed template.</sub>
