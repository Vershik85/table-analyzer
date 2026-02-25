from __future__ import annotations

import re
import shutil
import sys
from datetime import datetime
from pathlib import Path

import openpyxl


CODE_PREFIX_RE = re.compile(r"^\s*([A-Za-zА-Яа-я]{2})\s*[-–—]\s*(.+?)\s*$")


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


def strip_prefix(value: object) -> str | None:
    s = norm(value)
    if not s:
        return None

    m = CODE_PREFIX_RE.match(s)
    if m:
        return m.group(2).strip()

    return None


def main() -> int:
    if len(sys.argv) < 2:
        print("Usage: python strip_oblast_codes.py <path-to-xlsx> [output-xlsx]")
        return 2

    xlsx_path = Path(sys.argv[1]).expanduser().resolve()
    if not xlsx_path.exists():
        print(f"File not found: {xlsx_path}")
        return 2

    out_path = (
        Path(sys.argv[2]).expanduser().resolve()
        if len(sys.argv) >= 3
        else xlsx_path
    )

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
        new_val = strip_prefix(cell.value)
        if new_val is None:
            continue
        if norm(cell.value) != new_val:
            cell.value = new_val
            changed += 1

    try:
        wb.save(out_path)
    except PermissionError:
        if out_path != xlsx_path:
            raise
        fallback = xlsx_path.with_name(f"{xlsx_path.stem}_область_рус{xlsx_path.suffix}")
        wb.save(fallback)
        out_path = fallback
    print(f"Backup created: {backup_path}")
    print(f"Updated: {out_path}")
    print(f"Rows scanned: {scanned}, cells changed: {changed}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

