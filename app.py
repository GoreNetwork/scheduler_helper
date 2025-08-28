#!/usr/bin/env python3
from __future__ import annotations

import json
from datetime import datetime, time
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

from fastapi import FastAPI, Request, Query
from fastapi.responses import HTMLResponse
from fastapi.staticfiles import StaticFiles
from fastapi.templating import Jinja2Templates

# ---------- Config ----------
APP_TITLE = "AED Staffing Viewer"
FILENAME_PREFIX = "AED"          # only consider files starting with this
DEFAULT_DIR = Path.cwd()         # where to search for AED*.json

# Core fields we treat as non-role
BASE_FIELDS = {"name", "start_time", "end_time", "date", "position"}
# Position synonyms we’ll try if "position" isn’t present
POSITION_KEYS = ("position", "role", "job", "title", "assignment")

# ---------- Helpers ----------
def parse_hhmm(value: str) -> Optional[time]:
    if not value:
        return None
    try:
        return datetime.strptime(value.strip(), "%H:%M").time()
    except Exception:
        return None

def _mins(t: time) -> int:
    return t.hour * 60 + t.minute

def _normalize_span(s: int, e: int) -> tuple[int, int]:
    """
    Return a single contiguous span on a 0..(2880) timeline.
    If end < start, treat as crossing midnight by adding 1440 to end.
    """
    if e < s:
        e += 1440
    return s, e

def time_to_minutes(t: time) -> int:
    return t.hour * 60 + t.minute

def time_covers(person_start: time, person_end: time,
                sel_start: Optional[time], sel_end: Optional[time]) -> bool:
    """
    Require the person's shift to fully cover the selected interval.
    Works for same-day and cross-midnight selections/shifts.

    Logic: normalize both [person] and [selection] to spans where end >= start,
    then also consider a copy of the person's span shifted +1440 minutes so
    selection anywhere in [0..2880) can be checked for containment.
    """
    # If no selection => pass
    if sel_start is None and sel_end is None:
        return True

    # If only one bound is given, treat it as a point requirement inside the shift
    if sel_start is None and sel_end is not None:
        ss = _mins(sel_end)
        ps, pe = _normalize_span(_mins(person_start), _mins(person_end))
        # also consider the person span shifted by +1440
        return (ps <= ss <= pe) or (ps + 1440 <= ss <= pe + 1440)

    if sel_end is None and sel_start is not None:
        ss = _mins(sel_start)
        ps, pe = _normalize_span(_mins(person_start), _mins(person_end))
        return (ps <= ss <= pe) or (ps + 1440 <= ss <= pe + 1440)

    # Both bounds provided: require full containment
    ss0 = _mins(sel_start)        # selection start base
    se0 = _mins(sel_end)          # selection end base
    ss, se = _normalize_span(ss0, se0)

    ps, pe = _normalize_span(_mins(person_start), _mins(person_end))

    # Also check the person's window shifted by +1440 to handle when selection sits
    # in the "next-day" band relative to the person's window.
    ps2, pe2 = ps + 1440, pe + 1440

    return (ps <= ss and pe >= se) or (ps2 <= ss and pe2 >= se)

def coerce_bool(val: Any) -> bool:
    if isinstance(val, bool):
        return val
    if val is None:
        return False
    s = str(val).strip().lower()
    return s in {"1", "y", "yes", "true", "t", "x", "✓", "checked"}

def get_first(rec: Dict[str, Any], keys: Tuple[str, ...]) -> str:
    for k in keys:
        v = rec.get(k)
        if v:
            s = str(v).strip()
            if s:
                return s
    return ""

def find_newest_json_that_starts_with(prefix: str, root: Optional[Path] = None) -> Path:
    base = root or DEFAULT_DIR
    if base.is_file() and base.suffix.lower() == ".json" and base.name.upper().startswith(prefix.upper()):
        return base
    if base.is_file():
        base = base.parent

    candidates = sorted(
        [p for p in base.glob("*.json")
         if p.is_file()
         and p.name.upper().startswith(prefix.upper())
         and not p.name.startswith("~$")],
        key=lambda p: p.stat().st_mtime,
        reverse=True,
    )
    if not candidates:
        raise FileNotFoundError(f"No JSON files starting with '{prefix}' found in {base}")
    return candidates[0]

def load_schedule(path: Optional[Path] = None) -> Tuple[List[Dict[str, Any]], Path]:
    json_path = path or find_newest_json_that_starts_with(FILENAME_PREFIX, DEFAULT_DIR)
    with json_path.open("r", encoding="utf-8") as f:
        data = json.load(f)
    if not isinstance(data, list) or not data:
        raise ValueError(f"{json_path} does not contain a non-empty JSON array")
    return data, json_path

def detect_roles(records: List[Dict[str, Any]]) -> List[str]:
    """Any key that is not a base field and not a position synonym is a role."""
    exclude = set(BASE_FIELDS) | set(POSITION_KEYS)
    keys: set[str] = set()
    for r in records:
        keys |= set(r.keys())
    roles = sorted([k for k in keys if k not in exclude])
    return roles

def detect_positions(records: List[Dict[str, Any]]) -> List[str]:
    vals = set()
    for r in records:
        pos = get_first(r, POSITION_KEYS)
        if pos:
            vals.add(pos)
    return sorted(vals)

def parse_person_times(rec: Dict[str, Any]) -> Optional[Tuple[time, time]]:
    st = parse_hhmm(str(rec.get("start_time", "") or ""))
    en = parse_hhmm(str(rec.get("end_time", "") or ""))
    if st and en:
        return st, en
    return None

def person_matches(rec: Dict[str, Any],
                   selected_roles: List[str],
                   selected_positions: List[str],
                   sel_start: Optional[time],
                   sel_end: Optional[time]) -> bool:
    # Role filter
    if selected_roles and not any(coerce_bool(rec.get(role)) for role in selected_roles):
        return False

    # Position filter
    pos = get_first(rec, POSITION_KEYS)
    if selected_positions and pos not in selected_positions:
        return False

    # Time filter (full coverage, supports overnights)
    times = parse_person_times(rec)
    if times is None:
        return False
    st, en = times
    return time_covers(st, en, sel_start, sel_end)

# ---------- FastAPI ----------
app = FastAPI(title=APP_TITLE)

BASE_DIR = Path(__file__).parent
TEMPLATES_DIR = BASE_DIR / "templates"
STATIC_DIR = BASE_DIR / "static"
TEMPLATES_DIR.mkdir(exist_ok=True)
STATIC_DIR.mkdir(exist_ok=True)

templates = Jinja2Templates(directory=str(TEMPLATES_DIR))
app.mount("/static", StaticFiles(directory=str(STATIC_DIR)), name="static")

@app.get("/", response_class=HTMLResponse)
def index(
    request: Request,
    start: Optional[str] = None,
    end: Optional[str] = None,
    role: List[str] = Query(default=[]),
    position: List[str] = Query(default=[]),
    sort: str = Query(default="time"),    # "time", "name", "position", "roles"
    order: str = Query(default="asc"),    # "asc" or "desc"
):
    records, path = load_schedule()

    roles = detect_roles(records)
    positions = detect_positions(records)

    sel_start = parse_hhmm(start or "")
    sel_end = parse_hhmm(end or "")
    selected_roles = role
    selected_positions = position

    people: List[Dict[str, Any]] = []
    for rec in records:
        name = rec.get("name", "")
        start_time = rec.get("start_time", "")
        end_time = rec.get("end_time", "")
        position_val = get_first(rec, POSITION_KEYS)

        if not name or not start_time or not end_time:
            continue

        if person_matches(rec, selected_roles, selected_positions, sel_start, sel_end):
            true_roles = [r for r in roles if coerce_bool(rec.get(r))]
            people.append({
                "name": name,
                "start_time": start_time,
                "end_time": end_time,
                "position": position_val,
                "true_roles": true_roles,
            })

    # ---------- Sorting ----------
    reverse = (order == "desc")

    def _sort_key(p: Dict[str, Any]):
        if sort == "name":
            return p["name"].lower()
        elif sort == "position":
            return p["position"].lower()
        elif sort == "roles":
            return ",".join(p["true_roles"]).lower()
        elif sort == "time":
            t = parse_hhmm(p["start_time"])
            return (t.hour * 60 + t.minute) if t else 10**9
        return p["name"].lower()

    people.sort(key=_sort_key, reverse=reverse)

    return templates.TemplateResponse(
        "index.html",
        {
            "request": request,
            "title": APP_TITLE,
            "source_name": path.name,
            "source_path": str(path),
            "record_count": len(records),
            "roles": roles,
            "positions": positions,
            "selected_roles": selected_roles,
            "selected_positions": selected_positions,
            "start": start,
            "end": end,
            "people": people,
            "sort": sort,
            "order": order,
        },
    )

if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="0.0.0.0", port=5050, reload=True)
