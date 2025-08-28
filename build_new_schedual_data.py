from pathlib import Path
from typing import Optional
from pprint import pprint
import json

def find_newest_json_that_starts_with_AED(path_like: Optional[str]) -> Path:
    """
    Resolve a schedule file path to the newest JSON file that starts with 'AED'.
    """
    def pick_newest_excel_with_prefix(dir_path: Path, prefix: str = "AED") -> Path:
        # Only consider .xlsx/.xlsm, exclude temp lock files, and enforce name startswith 'AED' (case-insensitive)
        candidates = sorted(
            [
                p for p in dir_path.glob("*")
                if p.is_file()
                and p.suffix.lower() in {".json"}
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
    # Read the contents of the newest JSON file that starts with 'AED'



newest_json_path = find_newest_json_that_starts_with_AED(None)
with newest_json_path.open("r", encoding="utf-8") as f:
    data = json.load(f)


skip_these_keys = ['date', 'end_time', 'start_time', 'name']

keys = data[0].keys()


max_name_length = 10
for person in data:
    if len(person['name']) > max_name_length:
        max_name_length = len(person['name'])

for key in keys:
    if key in skip_these_keys:
        continue
    print (key)
    for person in data:
        if key in skip_these_keys:
            continue
        
        if person[key]==True:
            print(f"  {person['name']:<{max_name_length}} {person['start_time']}-{person['end_time']}")