# Adjust File for SSIS
import os
import datetime
import subprocess

import openpyxl
from openpyxl.utils import column_index_from_string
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


def _remove_duplicate_rows(path, sheet_name="Sheet1"):
    """Remove full-row duplicates from the workbook at *path* (in-place)."""
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet_name] if sheet_name in wb.sheetnames else wb.active

    first_seen = {}
    dupes = []
    for r, values in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        if all(v is None for v in values):
            continue
        key = tuple(str(v) if isinstance(v, list) else v for v in values)
        if key in first_seen:
            dupes.append(r)
        else:
            first_seen[key] = r

    if not dupes:
        print(f"  ✓ No duplicate rows in {os.path.basename(path)}")
        return

    print(f"  ! {os.path.basename(path)}: removing {len(dupes)} duplicate row(s): {dupes}")
    for r in sorted(dupes, reverse=True):
        ws.delete_rows(r, 1)
    wb.save(path)
    print(f"  ✓ Saved without duplicates")


class NikeBoxAdjustFile:
    # ---- config that mirrors the Power Automate flow ----------------------
    SHEET_NAME = "Sheet1"

    # (source file in IMPORT dir, output file in BASE_DIR)
    JOBS = [
        ("HIT_FA_2027.xlsx", "BOM1.xlsx"),
        ("HIT_HO_2027.xlsx", "BOM2.xlsx"),
        ("HIT_SP_2027.xlsx", "BOM3.xlsx"),
        ("HIT_SU_2027.xlsx", "BOM4.xlsx"),
        ("HIT_SP_2028.xlsx", "BOM5.xlsx"),
    ]

    # Exact DeleteColumn sequence: (column letter, times). Each delete removes
    # the column currently at that letter and shifts the rest left, so a
    # repeated letter deletes consecutive columns — same as Excel/Power Automate.
    DELETE_SEQUENCE = [("E", 3), ("L", 4), ("M", 3), ("N", 7), ("Z", 1), ("AA", 12)]

    SEASON_COL_IDX = column_index_from_string("AA")  # 27
    F_COL_IDX = column_index_from_string("F")        # 6
    G_COL_IDX = column_index_from_string("G")        # 7
    SEASON_HEADER = "SEASON_U"

    def __init__(self):
        # Machine-specific paths live in .env (git-ignored)
        self.base_dir = require_env("BOM_BASE_DIR")
        self.dest_path = require_env("IMPORT_DIR")

    # ---- helpers ----------------------------------------------------------
    @staticmethod
    def _excel_text(value):
        """Mimic how Excel's & operator turns a cell value into text."""
        if value is None:
            return ""
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        return str(value)

    def _apply_deletes(self, ws):
        for letter, times in self.DELETE_SEQUENCE:
            idx = column_index_from_string(letter)
            for _ in range(times):
                ws.delete_cols(idx, 1)

    def _last_contiguous_row(self, ws, col_idx, start_row=2):
        """Equivalent of selecting <col>2 then Ctrl+Shift+Down."""
        if ws.cell(row=start_row, column=col_idx).value in (None, ""):
            return start_row
        row = start_row
        while ws.cell(row=row + 1, column=col_idx).value not in (None, ""):
            row += 1
        return row

    def _build_season_column(self, ws):
        """Header in AA1, then AA2..last = F & RIGHT(G, 2)."""
        ws.cell(row=1, column=self.SEASON_COL_IDX, value=self.SEASON_HEADER)
        last = self._last_contiguous_row(ws, self.F_COL_IDX, start_row=2)
        for r in range(2, last + 1):
            f_text = self._excel_text(ws.cell(row=r, column=self.F_COL_IDX).value)
            g_text = self._excel_text(ws.cell(row=r, column=self.G_COL_IDX).value)
            ws.cell(row=r, column=self.SEASON_COL_IDX, value=f_text + g_text[-2:])

    # ---- main steps -------------------------------------------------------
    def adjustFile(self):
        """Format all four BOM files: delete columns + add SEASON_U."""
        for src_name, dst_name in self.JOBS:
            src = os.path.join(self.dest_path, src_name)
            dst = os.path.join(self.base_dir, dst_name)
            print(f"Adjusting {src_name} -> {dst_name}")

            wb = openpyxl.load_workbook(src)
            ws = wb[self.SHEET_NAME] if self.SHEET_NAME in wb.sheetnames else wb.active
            self._apply_deletes(ws)
            self._build_season_column(ws)

            os.makedirs(os.path.dirname(dst), exist_ok=True)
            wb.save(dst)
            print(f"  saved: {dst}")

            # Duplicate rows that differ only in deleted columns become identical
            # after column removal — catch them here on the final output file.
            try:
                _remove_duplicate_rows(dst, sheet_name=self.SHEET_NAME)
            except Exception as e:
                print(f"  ✗ Duplicate check failed on {dst_name}: {e}")

    def runImport(self):
        """Run the SSIS package IMPORT_BOMNIKE that loads the BOM files into the DB."""
        dtexec = require_env("DTEXEC_PATH")
        dtsx   = require_env("SSIS_PACKAGE_PATH")
        subprocess.run([dtexec, "/f", dtsx], check=True)
        print("Running SSIS....")

    def run(self):
        # if datetime.date.today().weekday() != 0:  # 0 = Monday
        #     print("This job is intended to run on Monday only.")
        #     return
        self.adjustFile()
        self.runImport()
        print("Done.")


if __name__ == "__main__":
    NikeBoxAdjustFile().run()