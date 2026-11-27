"""
Report which MongoDB collections had documents inserted and/or updated on a given date.
The script is read-only: it never writes to the database.

Reads from .env:
    MONGODB_URI    - connection string (Atlas mongodb+srv:// works)
    DB_NAME        - database to inspect
    REPORT_DATE    - YYYY-MM-DD (local timezone of this machine)
    DATE_FIELDS    - optional, comma-separated creation-time fields, used only when _id is not an ObjectId
    UPDATE_FIELDS  - optional, comma-separated last-updated fields (default: updated_at)

Usage:
    python report.py                        # terminal summary only
    python report.py --showdetails          # also writes an .xlsx with every inserted/updated document
    python report.py --showdetails --csv    # writes CSV files (one per collection) instead

How "inserted on that date" is determined:
    1. Documents with the default ObjectId _id carry their creation time inside the _id,
       so we query an _id range for that day (exact, uses the _id index -> fast).
    2. Otherwise we look for a creation timestamp field (DATE_FIELDS) and query on it.
    3. If neither exists, the collection is reported as "cannot determine".

How "updated on that date" is determined:
    Documents whose UPDATE_FIELDS timestamp falls on that day, EXCLUDING documents that were
    inserted that same day (those are already counted as inserts).
    Note: only the LAST update time is stored, so a document updated that day and again
    later will not show up for that day.
"""

import argparse
import csv
import json
import os
import re
import sys
from datetime import datetime, timedelta

from bson import ObjectId
from bson.json_util import default as bson_default
from dotenv import load_dotenv
from pymongo import MongoClient

DEFAULT_DATE_FIELDS = "createdAt,created_at,insertedAt,inserted_at,createdOn,timestamp"
DEFAULT_UPDATE_FIELDS = "updated_at"


# --------------------------------------------------------------------------- helpers
def die(msg):
    print(f"ERROR: {msg}", file=sys.stderr)
    sys.exit(1)


def split_env(name, default):
    return [f.strip() for f in os.getenv(name, default).split(",") if f.strip()]


def day_range(date_str):
    try:
        start_naive = datetime.strptime(date_str.strip(), "%Y-%m-%d")
    except ValueError:
        die(f"REPORT_DATE '{date_str}' is not in YYYY-MM-DD format")
    start = start_naive.astimezone()          # attach local timezone
    end = (start_naive + timedelta(days=1)).astimezone()
    return start, end


def get_nested(doc, dotted):
    cur = doc
    for part in dotted.split("."):
        if not isinstance(cur, dict) or part not in cur:
            return None
        cur = cur[part]
    return cur


def insert_filter(coll, start, end, date_fields):
    """Return (filter, method) or (None, reason)."""
    sample = coll.find_one({}, sort=[("$natural", -1)])
    if sample is None:
        return None, "empty collection"

    if isinstance(sample.get("_id"), ObjectId):
        return (
            {"_id": {"$gte": ObjectId.from_datetime(start), "$lt": ObjectId.from_datetime(end)}},
            "_id",
        )

    for field in date_fields:
        if isinstance(get_nested(sample, field), datetime):
            return {field: {"$gte": start, "$lt": end}}, field

    return None, "no ObjectId _id or creation-date field"


def update_filter(coll, start, end, update_fields, ins_filter):
    """Return (filter, field) or (None, None) if the collection has no date-typed update field."""
    for field in update_fields:
        if coll.find_one({field: {"$type": "date"}}, projection={"_id": 1}) is not None:
            flt = {field: {"$gte": start, "$lt": end}}
            if ins_filter:
                flt = {"$and": [flt, {"$nor": [ins_filter]}]}
            return flt, field
    return None, None


def flatten(doc, prefix=""):
    out = {}
    for k, v in doc.items():
        key = f"{prefix}{k}"
        if isinstance(v, dict):
            out.update(flatten(v, key + "."))
        else:
            out[key] = v
    return out


ILLEGAL_XLSX_CHARS = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def cell_value(v, for_excel):
    if v is None or isinstance(v, (bool, int, float)):
        return v
    if isinstance(v, datetime):
        if for_excel:
            return v.replace(tzinfo=None)   # openpyxl can't store tz-aware datetimes
        return v.isoformat()
    if isinstance(v, str):
        s = v
    elif isinstance(v, (list, tuple)):
        s = json.dumps(v, default=bson_default, ensure_ascii=False)
    else:
        s = str(v)                           # ObjectId, Decimal128, UUID, bytes, ...
    if for_excel:
        s = ILLEGAL_XLSX_CHARS.sub("", s)[:32767]
    return s


def rows_for(tagged_docs, for_excel):
    """tagged_docs: list of (change_type, doc). Returns headers, rows."""
    flat = [(t, flatten(d)) for t, d in tagged_docs]
    headers, seen = [], set()
    for _, f in flat:
        for k in f:
            if k not in seen:
                seen.add(k)
                headers.append(k)
    rows = [[t] + [cell_value(f.get(h), for_excel) for h in headers] for t, f in flat]
    return ["change"] + headers, rows


def safe_sheet_name(name, used):
    base = re.sub(r"[\[\]:*?/\\]", "_", name)[:31] or "sheet"
    candidate, n = base, 1
    while candidate.lower() in used:
        suffix = f"~{n}"
        candidate = base[: 31 - len(suffix)] + suffix
        n += 1
    used.add(candidate.lower())
    return candidate


# --------------------------------------------------------------------------- output
def write_excel(path, db_name, date_str, results, details):
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    ws.append(["Database", db_name])
    ws.append(["Date", date_str])
    ws.append([])
    ws.append(["Collection", "Inserted", "Updated", "Insert detected by", "Update detected by"])
    for c in ws[4]:
        c.font = Font(bold=True)
    for r in results:
        ws.append([r["name"], r["inserted"], r["updated"], r["insert_by"] or "-", r["update_by"] or "-"])

    used = {"summary"}
    for name, tagged in details.items():
        sheet = wb.create_sheet(safe_sheet_name(name, used))
        headers, rows = rows_for(tagged, for_excel=True)
        sheet.append(headers)
        for c in sheet[1]:
            c.font = Font(bold=True)
        for row in rows:
            sheet.append(row)
        sheet.freeze_panes = "B2"
    wb.save(path)


def write_csvs(folder, details):
    os.makedirs(folder, exist_ok=True)
    for name, tagged in details.items():
        headers, rows = rows_for(tagged, for_excel=False)
        fname = re.sub(r'[<>:"/\\|?*]', "_", name) + ".csv"
        with open(os.path.join(folder, fname), "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow(headers)
            w.writerows(rows)


DATE_LIKE_NAME = re.compile(r"(date|time|_at$|At$|created|updated|modified)", re.I)


def diagnose(db, collections):
    """Print _id type and date-like fields (with their stored type) for each collection."""
    print()
    for name in collections:
        doc = db[name].find_one({}, sort=[("$natural", -1)])
        if doc is None:
            print(f"{name}: (empty)")
            continue
        flat = flatten(doc)
        fields = [f"{k} [{type(v).__name__}]" for k, v in flat.items()
                  if k != "_id" and (isinstance(v, datetime) or DATE_LIKE_NAME.search(k))]
        print(f"{name}: _id [{type(doc['_id']).__name__}]  |  "
              f"{', '.join(fields) if fields else 'no date-like fields'}")
    print("\n[datetime] = real date (usable).  [str]/[int] = stored as text/number (not usable yet).\n")


# --------------------------------------------------------------------------- main
def main():
    parser = argparse.ArgumentParser(description="Report MongoDB inserts and updates for a given date.")
    parser.add_argument("--showdetails", action="store_true",
                        help="export every inserted/updated document to Excel (or CSV with --csv)")
    parser.add_argument("--csv", action="store_true",
                        help="with --showdetails, write CSV files instead of an .xlsx")
    parser.add_argument("--env", default=".env", help="path to the .env file (default: .env)")
    parser.add_argument("--all", action="store_true",
                        help="list every collection in the report, including ones with 0 changes")
    parser.add_argument("--diagnose", action="store_true",
                        help="show each collection's _id type and date-like fields, then exit")
    args = parser.parse_args()

    load_dotenv(args.env)
    uri = os.getenv("MONGODB_URI")
    db_name = os.getenv("DB_NAME")
    date_str = os.getenv("REPORT_DATE")
    date_fields = split_env("DATE_FIELDS", DEFAULT_DATE_FIELDS)
    update_fields = split_env("UPDATE_FIELDS", DEFAULT_UPDATE_FIELDS)

    missing = [k for k, v in {"MONGODB_URI": uri, "DB_NAME": db_name, "REPORT_DATE": date_str}.items() if not v]
    if missing:
        die(f"missing in {args.env}: {', '.join(missing)}")

    start, end = day_range(date_str)

    client = MongoClient(uri, serverSelectionTimeoutMS=10000)
    try:
        client.admin.command("ping")
    except Exception as e:
        die(f"could not connect to MongoDB: {e}")

    db = client[db_name]
    collections = sorted(
        c["name"] for c in db.list_collections(filter={"type": "collection"})
        if not c["name"].startswith("system.")
    )
    if not collections:
        die(f"database '{db_name}' has no collections (check DB_NAME)")

    if args.diagnose:
        diagnose(db, collections)
        return

    results, details = [], {}
    no_insert_info, no_update_field = [], []
    for name in collections:
        coll = db[name]
        ins_flt, ins_by = insert_filter(coll, start, end, date_fields)
        if ins_by == "empty collection":
            continue
        if ins_flt is None:
            no_insert_info.append(name)
            ins_by = None
        upd_flt, upd_by = update_filter(coll, start, end, update_fields, ins_flt)
        if upd_flt is None:
            no_update_field.append(name)

        inserted = coll.count_documents(ins_flt) if ins_flt else 0
        updated = coll.count_documents(upd_flt) if upd_flt else 0
        if inserted or updated or args.all:
            results.append({"name": name, "inserted": inserted, "updated": updated,
                            "insert_by": ins_by, "update_by": upd_by})
            if args.showdetails:
                tagged = []
                if inserted:
                    tagged += [("inserted", d) for d in coll.find(ins_flt).sort("_id", 1)]
                if updated:
                    tagged += [("updated", d) for d in coll.find(upd_flt).sort("_id", 1)]
                details[name] = tagged

    # ---- terminal report
    tz = start.strftime("%Z") or start.strftime("%z")
    line = "-" * 56
    print()
    print(f"Database : {db_name}")
    print(f"Date     : {date_str} ({tz})")
    print(f"Collections in database: {len(collections)}")
    print(f"Collections with changes on that date: {sum(1 for r in results if r['inserted'] or r['updated'])}")
    print(line)
    if results:
        width = max(len("Collection"), *(len(r["name"]) for r in results))
        print(f"  {'Collection':<{width}}  {'Inserted':>9}  {'Updated':>9}")
        print(line)
        for r in results:
            ins = r["inserted"] if r["insert_by"] else "n/a"
            upd = r["updated"] if r["update_by"] else "n/a"
            print(f"  {r['name']:<{width}}  {ins:>9}  {upd:>9}")
        print(line)
        print(f"  {'TOTAL':<{width}}  {sum(r['inserted'] for r in results):>9}"
              f"  {sum(r['updated'] for r in results):>9}")
    else:
        print("  No inserts or updates found on that date.")
    if no_insert_info:
        print(f"\nInserts NOT checked (no ObjectId _id or creation-date field): {', '.join(no_insert_info)}")
    if no_update_field:
        print(f"Updates NOT checked (no '{', '.join(update_fields)}' field): {', '.join(no_update_field)}")

    # ---- detail export
    if args.showdetails and details:
        stamp = f"{db_name}_{date_str}"
        if args.csv:
            folder = f"changes_{stamp}"
            write_csvs(folder, details)
            print(f"\nDetails written to folder: {os.path.abspath(folder)}")
        else:
            path = f"changes_{stamp}.xlsx"
            write_excel(path, db_name, date_str, results, details)
            print(f"\nDetails written to: {os.path.abspath(path)}")
    print()


if __name__ == "__main__":
    main()
