#!/usr/bin/env python3
"""
schedule_parser.py

Reads the newest schedule Excel (.xlsx) file in a directory (or a specific file if passed),
extracts people with fields (name, position, start_time, end_time, date from top of sheet),
and merges in ANY extra columns you maintain in a companion mapping workbook
(default: who_can_do_what.xlsx). If new names appear in the schedule, they are inserted
at the TOP of the mapping sheet with blank values, and you’ll be prompted to review them.

Usage:
  python schedule_parser.py
  python schedule_parser.py /path/to/schedules_dir
  python schedule_parser.py /path/to/schedule.xlsx
  python schedule_parser.py --map /path/to/who_can_do_what.xlsx [schedule-or-dir]

Output:
  - Prints a JSON array of person objects to stdout
  - Writes <ScheduleName>_shifts.json next to the schedule

Dependencies:
  python3 -m pip install pandas openpyxl
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from dataclasses import dataclass, asdict, field
from datetime import date, datetime, time
from pathlib import Path
from typing import Any, Dict, Iterable, List, Optional, Tuple
from pathlib import Path
from typing import Optional
import openpyxl
import pandas as pd


# -------------------------- Config --------------------------

MAP_FILE_DEFAULT = "who_can_do_what.xlsx"
MAP_SHEET_FALLBACK_NAME = "Sheet1"  # used only when creating a new mapping file

# schedule column header candidates (case-insensitive)
SCHED_HEADER_CANDIDATES = {
    "name": {"name", "employee", "staff"},
    "position": {"position", "role", "job", "assignment", "title"},
    "begin": {"begin", "start", "start time", "start_time"},
    "end": {"end", "end time", "end_time", "finish", "stop"},
}

DATE_PATTERNS = [
    r"(Monday|Tuesday|Wednesday|Thursday|Friday|Saturday|Sunday),\s+[A-Za-z]+\s+\d{1,2},\s+\d{4}",
    r"[A-Za-z]+\s+\d{1,2},\s+\d{4}",
    r"\d{4}-\d{2}-\d{2}",
    r"\b\d{1,2}/\d{1,2}/\d{4}\b",
]

TIME_FORMATS = ["%H:%M", "%I:%M %p", "%H%M", "%I%M%p"]


# -------------------------- Utilities --------------------------

def snake_case(s: Any) -> str:
    if s is None:
        return ""
    s = str(s).strip()
    s = re.sub(r"[^\w\s-]", "", s)
    s = s.replace("-", " ")
    s = re.sub(r"\s+", "_", s)
    return s.lower()


def norm_header(v: Any) -> str:
    return snake_case(v)


def truthy(val: Any) -> bool:
    if val is None:
        return False
    s = str(val).strip().lower()
    return s in {"1", "y", "yes", "true", "t", "x", "✓", "checked"}


def find_newest_excel_that_starts_with_AED(path_like: Optional[str]) -> Path:
    """
    Resolve a schedule file path to the newest Excel workbook that starts with 'AED'.
    - If path_like is a file and it's an Excel file => return it as-is.
    - If path_like is a file and it's NOT Excel => search its parent directory for newest Excel starting with 'AED'.
    - If path_like is a directory or None => search that directory (or CWD) for newest Excel starting with 'AED'.
    - Excludes temp/lock files like '~$foo.xlsx'.
    """
    def pick_newest_excel_with_prefix(dir_path: Path, prefix: str = "AED") -> Path:
        # Only consider .xlsx/.xlsm, exclude temp lock files, and enforce name startswith 'AED' (case-insensitive)
        candidates = sorted(
            [
                p for p in dir_path.glob("*")
                if p.is_file()
                and p.suffix.lower() in {".xlsx", ".xlsm"}
                and not p.name.startswith("~$")
                and p.name.upper().startswith(prefix.upper())
            ],
            key=lambda p: p.stat().st_mtime,
            reverse=True,
        )
        if not candidates:
            raise FileNotFoundError(
                f"No .xlsx or .xlsm files starting with 'AED' found in {dir_path}"
            )
        return candidates[0]

    base = Path(path_like) if path_like else Path.cwd()

    if base.is_file():
        # If the user gave us an explicit Excel file, use it even if it doesn't start with AED.
        if base.suffix.lower() in {".xlsx", ".xlsm"}:
            return base
        # Not an Excel file: search the parent directory for AED* Excel files
        return pick_newest_excel_with_prefix(base.parent, prefix="AED")

    # base is a directory (or invalid)
    if base.exists() and base.is_dir():
        return pick_newest_excel_with_prefix(base, prefix="AED")

    raise FileNotFoundError(f"{base} does not exist or is not accessible")


def extract_date_from_sheet_top(xlsx_path: Path) -> Optional[date]:
    print ("xlsx_path",xlsx_path)
    wb = openpyxl.load_workbook(xlsx_path, data_only=True)
    sheet = wb[wb.sheetnames[0]]
    for r in range(1, 8):
        for c in range(1, 8):
            val = sheet.cell(r, c).value
            if isinstance(val, datetime):
                return val.date()
            if isinstance(val, date):
                return val
            if isinstance(val, str):
                for pat in DATE_PATTERNS:
                    m = re.search(pat, val)
                    if m:
                        text = m.group(0)
                        for fmt in ("%A, %B %d, %Y", "%B %d, %Y", "%Y-%m-%d", "%m/%d/%Y"):
                            try:
                                return datetime.strptime(text, fmt).date()
                            except Exception:
                                continue
                        try:
                            return pd.to_datetime(text).date()
                        except Exception:
                            pass
    # fallback: look in filename
    for pat in DATE_PATTERNS:
        m = re.search(pat, xlsx_path.name)
        if m:
            try:
                return pd.to_datetime(m.group(0)).date()
            except Exception:
                pass
    return None


def guess_header_row(df: pd.DataFrame) -> Tuple[int, Dict[str, int]]:
    """
    Return (header_row_index, mapping) where mapping is logical_name -> column_index.
    Requires at least name + begin + end.
    """
    search_rows = min(25, len(df))
    for i in range(search_rows):
        row = [norm_header(v) for v in df.iloc[i].tolist()]
        if not any(row):
            continue
        mapping: Dict[str, int] = {}
        for logical, options in SCHED_HEADER_CANDIDATES.items():
            for idx, cell in enumerate(row):
                if cell in {snake_case(x) for x in options}:
                    mapping[logical] = idx
                    break
        if {"name", "begin", "end"}.issubset(mapping.keys()):
            return i, mapping
    raise ValueError("Could not find a header row with expected columns (e.g., Name, Begin, End).")


def parse_excel_time(val: Any) -> Optional[time]:
    if val is None or (isinstance(val, float) and pd.isna(val)):
        return None
    if isinstance(val, (int, float)) and 0 <= float(val) < 1:
        total_seconds = int(round(float(val) * 24 * 3600))
        hh = total_seconds // 3600
        mm = (total_seconds % 3600) // 60
        return time(hour=hh, minute=mm)
    s = str(val).strip().replace(".", ":").replace("：", ":")
    for fmt in TIME_FORMATS:
        try:
            return datetime.strptime(s, fmt).time()
        except Exception:
            continue
    try:
        return pd.to_datetime(s).time()
    except Exception:
        return None


def fmt_time(t: Optional[time]) -> Optional[str]:
    return t.strftime("%H:%M") if t else None


# -------------------------- Data Model --------------------------

@dataclass
class PersonObj:
    name: str
    position: str
    start_time: str
    end_time: str
    date: str
    # Any extra mapping columns (dynamic) go here:
    extras: Dict[str, Any] = field(default_factory=dict)

    def to_dict(self) -> Dict[str, Any]:
        base = {
            "name": self.name,
            "position": self.position,
            "start_time": self.start_time,
            "end_time": self.end_time,
            "date": self.date,
        }
        # Merge extras flatly
        base.update(self.extras)
        return base


# -------------------------- Mapping File (ANY columns) --------------------------

def read_or_create_mapping(map_path: Path) -> pd.DataFrame:
    """
    Load mapping workbook. If missing, create with a single 'name' header.
    We accept ANY additional columns and preserve them.
    """
    if not map_path.exists():
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = MAP_SHEET_FALLBACK_NAME
        ws.append(["name"])  # start with only a Name column
        wb.save(map_path)

    df = pd.read_excel(map_path, sheet_name=0)
    # Normalize headers
    df.columns = [norm_header(c) for c in df.columns]
    if "name" not in df.columns:
        # Ensure a name column exists
        df.insert(0, "name", "")
    # Keep all columns (ANY), but ensure 'name' is first
    cols = ["name"] + [c for c in df.columns if c != "name"]
    df = df[cols]
    return df


def mapping_rows_to_dict(df: pd.DataFrame) -> Dict[str, Dict[str, Any]]:
    """
    Returns: { name -> {col -> value} } for all columns EXCEPT 'name'.
    Values are preserved as-is; booleans auto-normalized for common truthy forms.
    """
    out: Dict[str, Dict[str, Any]] = {}
    for _, row in df.iterrows():
        name = str(row.get("name", "") or "").strip()
        if not name:
            continue
        extras: Dict[str, Any] = {}
        for col in df.columns:
            if col == "name":
                continue
            val = row[col]
            # Try to auto-booleanize common yes/no values
            if isinstance(val, str) or val in (0, 1, True, False) or pd.isna(val):
                if pd.isna(val):
                    extras[col] = False  # treat empty as False by default
                else:
                    # keep raw, but prefer bool for typical truthy inputs
                    if truthy(val):
                        extras[col] = True
                    elif str(val).strip().lower() in {"0", "n", "no", "false", "f"}:
                        extras[col] = False
                    else:
                        extras[col] = val
            else:
                extras[col] = val
        out[name] = extras
    return out


def insert_new_names_at_top(map_path: Path, new_names: Iterable[str]) -> None:
    """
    Insert each missing name right after the header row (top) with blank cells for all columns.
    """
    new_names = list(new_names)
    if not new_names:
        return

    wb = openpyxl.load_workbook(map_path)
    ws = wb[wb.sheetnames[0]]
    # Determine how many columns we have to fill
    max_cols = ws.max_column
    # Insert in reverse to keep original order at the top
    for nm in reversed(new_names):
        ws.insert_rows(2)
        ws.cell(row=2, column=1, value=nm)
        # empty cells for remaining columns
        for col in range(2, max_cols + 1):
            ws.cell(row=2, column=col, value=None)
    wb.save(map_path)


def notify_new_names(new_names: List[str], map_path: Path) -> None:
    if not new_names:
        return
    msg = (
        "Please update the who_can_do_what mapping file and run again!\n\n"
        "New people were found in the schedule but not listed in the mapping.\n\n"
        f"They were added to the TOP of:\n  {map_path}\n\n"
        "Please open it and set any role columns.\n\n"
        "New names:\n  - " + "\n  - ".join(new_names)
    )
    try:
        import tkinter as tk
        from tkinter import messagebox
        root = tk.Tk()
        root.withdraw()
        messagebox.showinfo("Mapping needs updates", msg)
        root.destroy()
    except Exception:
        print("\n" + "=" * 72)
        print("ATTENTION: Mapping needs updates")
        print(msg)
        print("=" * 72 + "\n")


# -------------------------- Schedule Extraction --------------------------

def extract_people_from_schedule(xlsx_path: Path) -> List[PersonObj]:
    sched_date = extract_date_from_sheet_top(xlsx_path) or date.today()
    df = pd.read_excel(xlsx_path, sheet_name=0, header=None)
    header_row, mapping = guess_header_row(df)

    header_vals = [norm_header(v) for v in df.iloc[header_row].tolist()]
    data = df.iloc[header_row + 1:].reset_index(drop=True)
    data.columns = [norm_header(v) if v is not None else "" for v in header_vals]

    name_col = data.columns[mapping["name"]]
    begin_col = data.columns[mapping["begin"]]
    end_col = data.columns[mapping["end"]]
    position_col = data.columns[mapping["position"]] if "position" in mapping else None

    people: List[PersonObj] = []

    for _, row in data.iterrows():
        raw_name = str(row.get(name_col, "") or "").strip()
        if not raw_name:
            continue
        # stop on common footer/summary markers
        if raw_name.strip().lower() in {"hours", "totals", "summary"}:
            break

        start_t = parse_excel_time(row.get(begin_col))
        end_t = parse_excel_time(row.get(end_col))
        if not start_t or not end_t:
            continue

        position = ""
        if position_col and position_col in data.columns:
            position = str(row.get(position_col, "") or "").strip()

        person = PersonObj(
            name=raw_name,
            position=position,
            start_time=fmt_time(start_t),
            end_time=fmt_time(end_t),
            date=sched_date.isoformat(),
            extras={},  # filled later from mapping
        )
        people.append(person)

    return people


# -------------------------- Merge --------------------------

def merge_mapping(people: List[PersonObj], map_path: Path) -> None:
    """
    Merge ANY extra columns from the mapping workbook into each person.
    If new names exist in schedule, insert at top of mapping and notify.
    """
    map_df = read_or_create_mapping(map_path)
    map_dict = mapping_rows_to_dict(map_df)

    schedule_names = {p.name for p in people}
    mapped_names = set(map_dict.keys())
    missing = sorted(schedule_names - mapped_names)

    if missing:
        # Ensure new rows are inserted with ALL current columns preserved
        insert_new_names_at_top(map_path, missing)
        notify_new_names(missing, map_path)
        # Re-read after insertion (so the structure is current)
        map_df = read_or_create_mapping(map_path)
        map_dict = mapping_rows_to_dict(map_df)

    for p in people:
        extras = map_dict.get(p.name, {})
        p.extras.update(extras)


# -------------------------- CLI --------------------------

def parse_args(argv: List[str]) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="Parse newest schedule and merge role mapping (ANY columns).")
    p.add_argument("target", nargs="?", help="Schedule file or directory (newest .xlsx if directory or omitted)")
    p.add_argument("--map", dest="map_file", help="Path to who_can_do_what.xlsx (defaults to sibling of schedule)")
    return p.parse_args(argv)


def main(argv: List[str]) -> int:
    args = parse_args(argv)
    sched_path = find_newest_excel_that_starts_with_AED(args.target)

    # determine mapping path
    map_path = Path(args.map_file) if args.map_file else sched_path.parent / MAP_FILE_DEFAULT

    people = extract_people_from_schedule(sched_path)
    merge_mapping(people, map_path)

    out_path = sched_path.with_suffix("").with_name(sched_path.stem + "_shifts.json")
    obj_list = [p.to_dict() for p in people]
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(obj_list, f, indent=2)
    print(json.dumps(obj_list, indent=2))
    print(f"\nWrote: {out_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv))
