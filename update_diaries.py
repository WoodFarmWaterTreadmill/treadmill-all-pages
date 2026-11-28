#!/usr/bin/env python3
"""
Build the public staff diaries and client availability from the local master workbook.

Usage:
  python update_diaries.py "/path/to/master.xlsx"
  python update_diaries.py "/path/to/master.xlsx" --no-push

The workbook is read locally and is NEVER copied into this repository.
"""
from __future__ import annotations
import argparse, json, re, subprocess, sys
from collections import defaultdict
from datetime import date, datetime, time
from pathlib import Path

try:
    from openpyxl import load_workbook
except ImportError:
    print("Missing dependency. Run: python -m pip install -r requirements.txt")
    raise

ROOT = Path(__file__).resolve().parent
OUTPUT = ROOT / "data"
TODAY = date.today()

def clean(value):
    if value is None:
        return ""
    return str(value).strip()

def as_date(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    raw = clean(value)
    for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(raw, fmt).date()
        except ValueError:
            pass
    raise ValueError(f"Unrecognised date: {raw!r}")

def as_time(value):
    if isinstance(value, datetime):
        return value.strftime("%H:%M")
    if isinstance(value, time):
        return value.strftime("%H:%M")
    if isinstance(value, (int, float)):
        mins = round(float(value) * 24 * 60)
        return f"{mins // 60:02d}:{mins % 60:02d}"
    raw = clean(value)
    for fmt in ("%H:%M", "%H:%M:%S", "%I:%M %p"):
        try:
            return datetime.strptime(raw, fmt).strftime("%H:%M")
        except ValueError:
            pass
    raise ValueError(f"Unrecognised time: {raw!r}")

def slug(name):
    return re.sub(r"[^a-z0-9]+", "-", name.lower()).strip("-") or "staff"

def write_json(path, obj):
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")

def git_push(paths, message):
    def run(args):
        subprocess.run(args, cwd=ROOT, check=True)
    run(["git", "add", *[str(p.relative_to(ROOT)) for p in paths]])
    changed = subprocess.run(["git", "diff", "--cached", "--quiet"], cwd=ROOT).returncode
    if changed == 0:
        print("No changes to publish.")
        return
    run(["git", "commit", "-m", message])
    run(["git", "push"])

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("workbook", help="Path to your local Excel master workbook")
    parser.add_argument("--no-push", action="store_true", help="Generate files but do not push to GitHub")
    args = parser.parse_args()
    workbook = Path(args.workbook).expanduser()
    if not workbook.is_file():
        sys.exit(f"Workbook not found: {workbook}")
    if workbook.suffix.lower() not in (".xlsx", ".xlsm"):
        sys.exit("Please provide an .xlsx or .xlsm workbook.")

    wb = load_workbook(workbook, data_only=True, read_only=True)
    ws = wb["Master"] if "Master" in wb.sheetnames else wb[wb.sheetnames[0]]
    header_row = None
    headers = None
    for row_num, row in enumerate(ws.iter_rows(values_only=True), start=1):
        vals = [clean(v) for v in row]
        if "Date" in vals and "Operator" in vals and "Time" in vals:
            header_row, headers = row_num, vals
            break
    if headers is None:
        sys.exit("Could not find the header row containing Date, Operator and Time.")

    col = {name: headers.index(name) for name in
           ["Date", "Operator", "Time", "Horse", "Owner", "Session type", "Product"]
           if name in headers}
    if not all(k in col for k in ["Date", "Operator", "Time"]):
        sys.exit("The workbook is missing one or more required columns.")

    staff = defaultdict(list)
    available_slots = []
    warnings = []
    seen = 0
    for row_num, row in enumerate(ws.iter_rows(min_row=header_row + 1, values_only=True), start=header_row + 1):
        if not row or not any(v is not None for v in row):
            continue
        try:
            raw_date, operator, raw_time = row[col["Date"]], clean(row[col["Operator"]]), row[col["Time"]]
            if not raw_date or not operator or raw_time is None or clean(raw_time) == "":
                continue
            day = as_date(raw_date)
            if day < TODAY:
                continue
            clock = as_time(raw_time)
            horse = clean(row[col["Horse"]]) if "Horse" in col else ""
            owner = clean(row[col["Owner"]]) if "Owner" in col else ""
            session = clean(row[col["Session type"]]) if "Session type" in col else ""
            product = clean(row[col["Product"]]) if "Product" in col else ""
            if not any((horse, owner, session, product)):
                available_slots.append({"date": day.isoformat(), "time": clock, "with": operator})
                continue
            staff[operator].append({
                "date": day.isoformat(), "time": clock, "horse": horse,
                "owner": owner, "product": product, "sessionType": session
            })
            seen += 1
        except Exception as exc:
            warnings.append(f"Row {row_num}: {exc}")

    if not staff:
        sys.exit("No future bookings with a date, employee and time were found. Nothing was changed.")

    generated = []
    for operator, appointments in sorted(staff.items()):
        appointments.sort(key=lambda a: (a["date"], a["time"]))
        path = OUTPUT / f"{slug(operator)}.json"
        write_json(path, {"therapist": operator, "updated": TODAY.isoformat(), "appointments": appointments})
        generated.append(path)

    available_slots.sort(key=lambda a: (a["date"], a["time"], a["with"]))
    write_json(OUTPUT / "availability.json", available_slots)
    generated.append(OUTPUT / "availability.json")
    directory = [{"name": name, "slug": slug(name)} for name in sorted(staff)]
    write_json(OUTPUT / "staff.json", directory)
    generated.append(OUTPUT / "staff.json")

    template = (ROOT / "staff" / "_template.html").read_text(encoding="utf-8")
    for person in directory:
        page = ROOT / "staff" / person["slug"] / "index.html"
        page.parent.mkdir(parents=True, exist_ok=True)
        page.write_text(template, encoding="utf-8")
        generated.append(page)

    print(f"Processed {seen} future appointments across {len(staff)} employees.")
    print(f"Published {len(available_slots)} client enquiry slots.")
    if warnings:
        print(f"Skipped {len(warnings)} rows with data issues:")
        for warning in warnings[:30]:
            print("  " + warning)
    print("The original Excel workbook has not been copied or uploaded.")
    if not args.no_push:
        git_push(generated, f"Update treadmill diaries {TODAY.isoformat()}")
        print("GitHub updated. GitHub Pages will publish the changes shortly.")

if __name__ == "__main__":
    main()
