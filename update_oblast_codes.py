from __future__ import annotations

import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl


LABELS = {
    "MN": "MN - Минск",
    "MO": "MO - Минская",
    "VT": "VT - Витебская",
    "GM": "GM - Гомельская",
    "BR": "BR - Брестская",
    "GR": "GR - Гродненская",
    "MG": "MG - Могилевская",
}


def norm(s: object) -> str:
    if s is None:
        return ""
    return str(s).strip()


def detect_oblast_col(ws, max_scan_rows: int = 20) -> tuple[int, int] | None:
    for r in range(1, min(ws.max_row, max_scan_rows) + 1):
        for c in range(1, ws.max_column + 1):
            v = ws.cell(row=r, column=c).value
            if v is None:
                continue
            if "область" in str(v).strip().lower():
                return r, c
    return None


def to_label(value: object) -> str | None:
    s = norm(value)
    if not s:
        return None

    s_low = s.lower()
    # Normalize common code inputs
    if s_low in {"mn", "мn"}:
        return LABELS["MN"]
    if s_low in {"mo", "mо", "мо"}:
        return LABELS["MO"]
    if s_low == "vt":
        return LABELS["VT"]
    if s_low == "gm":
        return LABELS["GM"]
    if s_low == "br":
        return LABELS["BR"]
    if s_low == "gr":
        return LABELS["GR"]
    if s_low == "mg":
        return LABELS["MG"]

    # Normalize common Russian names (partial match)
    if "минск" in s_low and "минск" == s_low:
        return LABELS["MN"]
    if "минск" in s_low and "минская" not in s_low:
        # e.g. "г. Минск"
        return LABELS["MN"]
    if "минск" in s_low and "минская" in s_low:
        return LABELS["MO"]
    if "минская" in s_low:
        return LABELS["MO"]
    if "витеб" in s_low:
        return LABELS["VT"]
    if "гомел" in s_low:
        return LABELS["GM"]
    if "брест" in s_low:
        return LABELS["BR"]
    if "гродн" in s_low:
        return LABELS["GR"]
    if "могил" in s_low:
        return LABELS["MG"]

    return None


def main() -> int:
    if len(sys.argv) < 2:
        print("Usage: python update_oblast_codes.py <path-to-xlsx>")
        return 2

    xlsx_path = Path(sys.argv[1]).expanduser().resolve()
    if not xlsx_path.exists():
        print(f"File not found: {xlsx_path}")
        return 2

    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    backup_path = xlsx_path.with_name(f"{xlsx_path.stem}_backup_{ts}{xlsx_path.suffix}")
    shutil.copy2(xlsx_path, backup_path)

    wb = openpyxl.load_workbook(xlsx_path)
    ws = wb[wb.sheetnames[0]]

    found = detect_oblast_col(ws)
    if not found:
        print("Column with header containing 'Область' not found (scanned first 20 rows).")
        print(f"Backup created: {backup_path}")
        return 1

    header_row, oblast_col = found
    changed = 0
    scanned = 0

    for r in range(header_row + 1, ws.max_row + 1):
        cell = ws.cell(row=r, column=oblast_col)
        scanned += 1
        new_val = to_label(cell.value)
        if new_val is None:
            continue
        if norm(cell.value) != new_val:
            cell.value = new_val
            changed += 1

    wb.save(xlsx_path)
    print(f"Backup created: {backup_path}")
    print(f"Updated: {xlsx_path}")
    print(f"Rows scanned: {scanned}, cells changed: {changed}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

