#!/usr/bin/env python3
"""
Tour Bed Allocation Tool
Version: 1.2.9
Requirements document: Tour_Bed_Allocation_Requirements_v1.2.9.docx
Traceability: Requirement IDs RQ-01 through RQ-46 are mapped to code sections.

Reads the Registered, Adhoc and Bed Capacity tabs from a read-only input
spreadsheet and writes results to a separate output spreadsheet. Existing Bed
Allocation rows are always preserved and only missing participant/date
combinations are allocated, unless --full-reallocate is given.

Python: 3.10+
Dependencies:
    pip install gspread google-auth

Authentication:
    Create a Google Cloud service account, enable Google Sheets API, download
    its JSON key, and share the spreadsheets with the service-account email.
"""

from __future__ import annotations

import argparse
import json
import re
from collections import defaultdict
from datetime import date, datetime
from functools import lru_cache
from pathlib import Path
from typing import Any

import gspread
from google.oauth2.service_account import Credentials

SCRIPT_VERSION = "1.2.9"

CATEGORIES = ("Registered", "Adhoc")      # allocation priority order (RQ-36)
GENDERS = ("Male", "Female")
BED_TYPES = ("Cot", "Floor")
FLOOR_FALLBACK_NOTE = "Bed unavailable – floor allocated"
UNALLOCATED_NOTE = "Unallocated – see Allocation Validation"

ALLOCATION_HEADERS = [
    "Date", "Source", "SNO", "Name", "Gender", "Participant Category",
    "Place", "Venue", "Venue Name", "Room No", "Bed No", "Bed Type", "Notes",
]
# Positions in a Bed Allocation row.
(A_DATE, A_SOURCE, A_SNO, A_NAME, A_GENDER, A_CATEGORY, A_PLACE, A_VENUE,
 A_VENUE_NAME, A_ROOM, A_BED_NO, A_BED_TYPE, A_NOTES) = range(13)

OCCUPANCY_HEADERS = [
    "Date", "Place", "Venue", "Venue Name", "Room No", "Room Gender",
    "Room Category", "Participant Category", "Bed Capacity",
    "Floor Capacity", "Cot Used", "Floor Used", "Total Used",
    "Cot Available", "Floor Available", "Total Available", "Validation",
]

VALIDATION_HEADERS = [
    "Severity", "Code", "Date", "Participant ID", "Participant Name",
    "Room", "Message",
]

UNALLOCATED_SUMMARY_HEADERS = [
    "Place", "Dates", "Required Room Gender", "Required Room Category",
    "Unallocated Participants", "Unallocated Nights",
    "Suggested Room Changes", "Notes",
]

VENUE_OCCUPANCY_HEADERS = [
    "Date", "Place", "Venue", "Venue Name", "Room Gender", "Room Category",
    "Rooms Available", "Bed Capacity", "Floor Capacity", "Total Capacity",
    "Cot Used", "Floor Used", "Total Used", "Cot Available",
    "Floor Available", "Total Available", "Validation",
]

DAILY_SUMMARY_HEADERS = [
    "Date", "Room Gender", "Participant Category", "Participants Requested",
    "Allocated", "Unallocated", "Dedicated Capacity", "Shared Both Capacity",
    "Total Potential Capacity", "Deficit Against Dedicated Capacity",
    "Surplus Against Dedicated Capacity", "Deficit After Shared Capacity",
    "Surplus After Shared Capacity", "Notes",
]


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def norm(value: Any) -> str:
    """Normalize text for case-insensitive comparisons."""
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value).strip()).casefold()


def truthy(value: Any) -> bool:
    return norm(value) in {"true", "yes", "y", "1"}


def is_flag(value: Any) -> bool:
    """True when the value is a recognised yes/no flag (blank means no)."""
    return truthy(value) or norm(value) in {"", "false", "no", "n", "0"}


def parse_int(value: Any, default: int = 0) -> int:
    """Return a whole number, or default when the value is not one."""
    try:
        number = float(str(value).strip())
        return int(number) if number == int(number) else default
    except (TypeError, ValueError, OverflowError):
        return default


def pick(value: Any, options) -> str:
    """Return the canonical option matching value, or an empty string."""
    return next((o for o in options if norm(o) == norm(value)), "")


@lru_cache(maxsize=None)
def natural_key(value: str):
    """Sort text with embedded numbers naturally: 2 before 10."""
    return [(0, int(x), "") if x.isdecimal() else (1, 0, x)
            for x in re.split(r"(\d+)", norm(value)) if x]


def participant_order(p):
    return (CATEGORIES.index(p["category"]), sno_sort_key(p["sno"]))


def date_text(d: date) -> str:
    return d.strftime("%Y-%m-%d")


def parse_date_header(header: Any, start: date, end: date, day_first: bool = True) -> date | None:
    """
    Match date headers returned by Google Sheets: ISO (2027-01-01), display
    (01-Jan-2027), numeric (31/01/2027 or 01/31/2027) and legacy day-month
    headers without a year, which are mapped into the configured range.
    """
    text = str(header or "").strip()
    try:
        candidate = date.fromisoformat(text[:10])
        return candidate if start <= candidate <= end else None
    except ValueError:
        pass
    numeric = "%d/%m/%Y" if day_first else "%m/%d/%Y"
    for fmt in ("%d-%b-%Y", "%d-%B-%Y", numeric):
        try:
            candidate = datetime.strptime(text, fmt).date()
            return candidate if start <= candidate <= end else None
        except ValueError:
            continue

    # Legacy format without a year, e.g. 1-Jan (Fri) or 9-jan (Sat).
    match = re.match(r"^(\d{1,2})[-\s]([A-Za-z]{3})", text)
    if not match:
        return None
    for year in range(start.year, end.year + 1):
        try:
            candidate = datetime.strptime(
                f"{match.group(1)}-{match.group(2).title()}-{year}", "%d-%b-%Y").date()
        except ValueError:
            continue
        if start <= candidate <= end:
            return candidate
    return None


def map_date_columns(headers, dates, tab_name, validations) -> dict[date, str]:
    """
    Map each tour date to its header. Numeric headers such as 1/2/2027 are
    ambiguous, so the day/month order matching more tour dates is used.
    """
    best: dict[date, str] = {}
    duplicates: list[str] = []
    for day_first in (True, False):
        found: dict[date, str] = {}
        repeated = []
        for header in headers:
            d = parse_date_header(header, dates[0], dates[-1], day_first)
            if d in found:
                repeated.append(header)
            elif d:
                found[d] = header
        if len(found) > len(best):
            best, duplicates = found, repeated
    for header in duplicates:
        validations.append(["ERROR", "DUPLICATE_DATE_COLUMN", "", "", "", "",
                            f"{tab_name}: date column '{header}' appears more than once."])
    return best


def cell_value(row: dict[str, Any], *names: str, default: Any = "") -> Any:
    """Return a value using one of several accepted header spellings."""
    by_norm = {norm(k): v for k, v in row.items()}
    for name in names:
        if norm(name) in by_norm:
            return by_norm[norm(name)]
    return default


def cell_text(row: dict[str, Any], *names: str) -> str:
    return str(cell_value(row, *names)).strip()


def sheet_records(ws, header_row: int = 1):
    """Return headers and (sheet row number, record) pairs, skipping blank rows."""
    if header_row < 1:
        raise ValueError("header_row must be 1 or greater")
    values = ws.get_all_values()
    if len(values) < header_row:
        return [], []
    headers = [str(x).strip() for x in values[header_row - 1]]
    records = []
    for row_number, values_row in enumerate(values[header_row:], start=header_row + 1):
        if any(str(v).strip() for v in values_row):
            padded = values_row + [""] * max(0, len(headers) - len(values_row))
            records.append((row_number, dict(zip(headers, padded))))
    return headers, records


def validate_headers(headers, required, tab_name, validations):
    """
    RQ-28: report missing or duplicate required headers. Each required entry is
    a tuple of accepted spellings. Unrelated columns may repeat freely.
    """
    normalized = [norm(h) for h in headers if str(h).strip()]
    print(f"      {tab_name}: {len(headers)} headers found.", flush=True)
    for spellings in required:
        count = sum(normalized.count(norm(s)) for s in spellings)
        if count == 0:
            validations.append(["ERROR", "MISSING_REQUIRED_HEADER", "", "", "", tab_name,
                                f"Required header '{spellings[0]}' is missing from {tab_name}."])
        elif count > 1:
            validations.append(["ERROR", "DUPLICATE_HEADER", "", "", "", tab_name,
                                f"Required header '{spellings[0]}' appears {count} times in {tab_name}."])


def venue_abbreviation(venue_name):
    words = re.findall(r"[A-Za-z0-9]+", str(venue_name or ""))
    if not words:
        return "VEN"
    if len(words) == 1:
        return words[0][:2].upper()
    return "".join(word[0] for word in words[:4]).upper()


def unique_abbreviations(rooms) -> dict[str, str]:
    """RQ-41: a different abbreviation per venue; later clashes get a number."""
    result: dict[str, str] = {}
    for room in rooms:
        venue = norm(room["venue_name"])
        if venue in result:
            continue
        base = candidate = venue_abbreviation(room["venue_name"])
        suffix = 1
        while candidate in result.values():
            suffix += 1
            candidate = f"{base}{suffix}"
        result[venue] = candidate
    return result


def sno_sort_key(value):
    text = str(value or "").strip()
    try:
        return (0, int(text), text.lower())
    except ValueError:
        return (1, 0, text.lower())


def parse_existing_date(value: Any, tour_dates: list[date]) -> date | None:
    """Parse ISO dates and common Google Sheets display formats safely."""
    raw = str(value or "").strip()
    if not raw:
        return None
    candidates = []
    try:
        candidates.append(date.fromisoformat(raw[:10]))
    except ValueError:
        pass
    for fmt in (
        "%m/%d/%Y", "%d/%m/%Y", "%d-%b-%Y", "%d %b %Y",
        "%b %d, %Y", "%d-%B-%Y", "%d %B %Y",
    ):
        try:
            candidates.append(datetime.strptime(raw, fmt).date())
        except ValueError:
            continue
    allowed = set(tour_dates)
    for candidate in candidates:
        if candidate in allowed:
            return candidate
    return candidates[0] if candidates else None


def get_dates(config: dict[str, Any]) -> list[date]:
    start = date.fromisoformat(config["start_date"])
    end = date.fromisoformat(config["end_date"])
    if end < start:
        raise SystemExit("Configuration error: end_date is before start_date.")
    return [date.fromordinal(n) for n in range(start.toordinal(), end.toordinal() + 1)]


# ---------------------------------------------------------------------------
# Output writing
# ---------------------------------------------------------------------------

def ensure_worksheet(spreadsheet, title: str, rows: int = 2000, cols: int = 30):
    try:
        return spreadsheet.worksheet(title)
    except gspread.WorksheetNotFound:
        return spreadsheet.add_worksheet(title=title, rows=rows, cols=cols)


def sheet_cell(value: Any, is_date: bool) -> Any:
    """
    Convert a value for a RAW write. Dates become real Sheets dates; everything
    else is stored exactly as given, so room '007' is never changed to 7.
    """
    if is_date:
        try:
            return (date.fromisoformat(str(value)) - date(1899, 12, 30)).days
        except ValueError:
            return value
    return value


def write_table(ws, headers: list[str], rows: list[list[Any]], text_columns: str = ""):
    """
    RQ-43: replace a tab's contents in one update, blanking any leftover cells
    of the previous table, so a failed write cannot leave the tab empty.
    """
    old = ws.get_all_values()
    height = max(len(old), len(rows) + 1)
    width = max([len(headers)] + [len(r) for r in old])
    if height > ws.row_count or width > ws.col_count:
        ws.resize(rows=max(height, ws.row_count), cols=max(width, ws.col_count))
    date_col = headers.index("Date") if "Date" in headers else None
    if date_col is not None:
        letter = chr(65 + date_col)
        ws.format(f"{letter}2:{letter}{ws.row_count}",
                  {"numberFormat": {"type": "DATE", "pattern": "yyyy-mm-dd"}})
    for letter in text_columns:
        ws.format(f"{letter}2:{letter}{ws.row_count}", {"numberFormat": {"type": "TEXT"}})
    payload = [headers] + [[sheet_cell(v, i == date_col) for i, v in enumerate(r)] for r in rows]
    payload = [r + [""] * (width - len(r)) for r in payload]
    payload += [[""] * width for _ in range(height - len(payload))]
    ws.update(range_name="A1", values=payload, value_input_option="RAW")
    ws.freeze(rows=1)
    ws.format("1:1", {"textFormat": {"bold": True}, "wrapStrategy": "WRAP"})


# ---------------------------------------------------------------------------
# RQ-03 to RQ-10: Read and normalize input tables (read-only).
# ---------------------------------------------------------------------------

def load_participants(ws, source: str, dates: list[date], validations: list, header_row: int = 1):
    headers, records = sheet_records(ws, header_row=header_row)
    if not headers:
        raise ValueError(f"Input tab '{ws.title}' is empty.")
    validate_headers(headers, [("SNO",), ("Name",), ("Gender",),
                               ("Accommodation", "Accomadation"), ("Bed Preference",)],
                     ws.title, validations)
    date_columns = map_date_columns(headers, dates, ws.title, validations)
    missing_dates = [d for d in dates if d not in date_columns]
    if missing_dates:
        validations.append([
            "ERROR", "MISSING_PARTICIPANT_DATE_COLUMN", "", "", "", "",
            f"{source} tab is missing date columns: "
            + ", ".join(date_text(d) for d in missing_dates),
        ])

    participants = []
    for row_number, row in records:
        sno = cell_text(row, "SNO")
        name = cell_text(row, "Name")
        if not sno and not name:
            continue
        pid = f"{source}-{sno}"
        accommodation = cell_value(row, "Accommodation", "Accomadation")
        if not is_flag(accommodation):
            validations.append([
                "WARNING", "INVALID_ACCOMMODATION", "", pid, name, "",
                f"{source} row {row_number}: Accommodation must be Yes or No; found "
                f"'{accommodation}'. The participant is not allocated.",
            ])
        eligible = truthy(accommodation)
        if not sno:
            if eligible:
                validations.append([
                    "ERROR", "MISSING_SNO", "", "", name, "",
                    f"{source} row {row_number}: SNO is blank.",
                ])
            continue

        gender = pick(cell_value(row, "Gender"), GENDERS)
        preference = pick(cell_value(row, "Bed Preference"), ("Yes", "No"))
        needs_by_date = {d: truthy(row.get(date_columns.get(d), "")) for d in dates}

        # RQ-07/RQ-38: only participants eligible for a bed are validated, so
        # an incomplete Accommodation=No row cannot stop the run.
        if eligible:
            if not gender:
                validations.append([
                    "ERROR", "INVALID_GENDER", "", pid, name, "",
                    f"Gender must be Male or Female; found '{cell_text(row, 'Gender')}'.",
                ])
            if not preference:
                validations.append([
                    "ERROR", "INVALID_BED_PREFERENCE", "", pid, name, "",
                    f"Bed Preference must be Yes or No; found '{cell_text(row, 'Bed Preference')}'.",
                ])
            accompanying = cell_value(row, "Number of people accompanying you")
            if parse_int(accompanying, -999) != 1:
                validations.append([
                    "WARNING", "ACCOMPANYING_COUNT_NOT_ONE", "", pid, name, "",
                    f"Accompanying people value is '{accompanying}', expected 1. "
                    "This count is not added to the allocation.",
                ])
            for d, header in date_columns.items():
                if not is_flag(row.get(header, "")):
                    validations.append([
                        "WARNING", "INVALID_DATE_FLAG", date_text(d), pid, name, "",
                        f"Date value must be TRUE or FALSE; found '{row.get(header)}'. Treated as FALSE.",
                    ])

        participants.append({
            "participant_id": pid,
            "source": source,
            "sno": sno,
            "name": name,
            "gender": gender,
            "category": source,
            "accommodation": eligible,
            "bed_preference": preference,
            "needs_by_date": needs_by_date,
        })
    return participants


def load_rooms(ws, dates: list[date], validations: list, header_row: int = 1):
    headers, records = sheet_records(ws, header_row=header_row)
    if not headers:
        raise ValueError(f"Input tab '{ws.title}' is empty.")
    validate_headers(headers, [("Place",), ("Venue",), ("Venue Name",), ("Room No",),
                               ("Gender", "Room Gender"), ("Category", "Room Category"),
                               ("Bed Capacity",), ("Floor Capacity",)],
                     ws.title, validations)
    date_columns = map_date_columns(headers, dates, ws.title, validations)
    missing_dates = [d for d in dates if d not in date_columns]
    if missing_dates:
        validations.append([
            "ERROR", "MISSING_CAPACITY_DATE_COLUMN", "", "", "", "",
            "Bed Capacity tab is missing date columns: "
            + ", ".join(date_text(d) for d in missing_dates),
        ])

    rooms = []
    seen = set()
    for row_number, row in records:
        room_no = cell_text(row, "Room No")
        venue_name = cell_text(row, "Venue Name")
        if not room_no and not venue_name:
            continue
        key = (norm(venue_name), norm(room_no))
        if key in seen:
            validations.append([
                "ERROR", "DUPLICATE_ROOM", "", "", "", room_no,
                f"Duplicate room key Venue Name='{venue_name}', Room No='{room_no}'.",
            ])
            continue
        seen.add(key)

        gender_raw = cell_text(row, "Gender", "Room Gender")
        gender = pick(gender_raw, GENDERS)
        category_raw = cell_text(row, "Category", "Room Category")
        category = pick(category_raw, CATEGORIES + ("Both",))
        bed_capacity = parse_int(cell_value(row, "Bed Capacity"), -1)
        floor_capacity = parse_int(cell_value(row, "Floor Capacity"), -1)
        if not venue_name or not room_no:
            validations.append([
                "ERROR", "MISSING_ROOM_ID", "", "", "", room_no,
                f"Capacity row {row_number}: Venue Name and Room No are required.",
            ])
        if not gender:
            validations.append([
                "ERROR", "INVALID_ROOM_GENDER", "", "", "", room_no,
                f"Capacity row {row_number}: Room gender must be Male or Female; found '{gender_raw}'.",
            ])
        if not category:
            validations.append([
                "ERROR", "INVALID_ROOM_CATEGORY", "", "", "", room_no,
                f"Capacity row {row_number}: Room category must be Registered, Adhoc or Both; "
                f"found '{category_raw}'.",
            ])
        if bed_capacity < 0 or floor_capacity < 0:
            validations.append([
                "ERROR", "INVALID_CAPACITY", "", "", "", room_no,
                f"Capacity row {row_number}: Bed Capacity and Floor Capacity must be zero "
                "or positive whole numbers.",
            ])
        for d, header in date_columns.items():
            if not is_flag(row.get(header, "")):
                validations.append([
                    "WARNING", "INVALID_ROOM_DATE_FLAG", date_text(d), "", "", room_no,
                    f"Availability must be TRUE or FALSE; found '{row.get(header)}'. Treated as FALSE.",
                ])

        rooms.append({
            "key": key,
            "place": cell_text(row, "Place"),
            "venue": cell_text(row, "Venue"),
            "venue_name": venue_name,
            "room_no": room_no,
            "gender": gender,
            "category": category,
            "bed_capacity": max(0, bed_capacity),
            "floor_capacity": max(0, floor_capacity),
            "availability": {d: truthy(row.get(date_columns.get(d), "")) for d in dates},
        })
    return rooms


def validate_snos(participants, validations):
    """RQ-08: SNO must be unique across Registered and Adhoc."""
    by_sno = defaultdict(list)
    for p in participants:
        by_sno[norm(p["sno"])].append(p)
    for group in by_sno.values():
        if len(group) > 1:
            validations.append([
                "ERROR", "DUPLICATE_SNO", "", group[0]["sno"], "", "",
                "SNO must be unique across Registered and Adhoc; used by: "
                + ", ".join(f"{p['source']} '{p['name']}'" for p in group) + ".",
            ])


# ---------------------------------------------------------------------------
# RQ-19, RQ-20, RQ-40 to RQ-42: Preserve and check existing allocation rows.
# ---------------------------------------------------------------------------

def new_occupancy():
    """Occupancy per (date, room key)."""
    return defaultdict(lambda: {"Cot": 0, "Floor": 0, "categories": set(), "beds": set()})


def find_room(venue_name, room_no, rooms_by_key):
    """
    Find the room for a Bed Allocation row. When there is no exact match, accept
    a unique match ignoring leading zeros (v1.2.8 wrote room 007 as 7), and a
    unique Room No when the coordinator left Venue Name blank.
    """
    venue, number = norm(venue_name), norm(room_no)
    if (venue, number) in rooms_by_key:
        return rooms_by_key[(venue, number)]
    matches = [r for (v, n), r in rooms_by_key.items()
               if number and n.lstrip("0") == number.lstrip("0") and (v == venue or not venue)]
    return matches[0] if len(matches) == 1 else None


def bed_number(room, sequence, abbreviations):
    return f"{abbreviations[room['key'][0]]}-{room['room_no']}{sequence:02d}"


def bed_sequence(bed_no, room, abbreviations):
    """Return the bed sequence encoded in a Bed No of this room, else None."""
    match = re.fullmatch(re.escape(f"{abbreviations[room['key'][0]]}-{room['room_no']}")
                         + r"(\d{2,})", str(bed_no).strip(), re.IGNORECASE)
    return int(match.group(1)) if match else None


def next_bed(room, bed_type, taken, preferred=None):
    """
    RQ-41: choose a free bed sequence. Cots are 1..Bed Capacity and floor
    mattresses follow; a number outside that range is used only when over capacity.
    """
    first = 1 if bed_type == "Cot" else room["bed_capacity"] + 1
    count = room["bed_capacity"] if bed_type == "Cot" else room["floor_capacity"]
    own = range(first, first + count)
    if preferred in own and preferred not in taken:
        return preferred
    for sequence in own:
        if sequence not in taken:
            return sequence
    sequence = room["bed_capacity"] + room["floor_capacity"] + 1
    while sequence in taken:
        sequence += 1
    return sequence


def load_existing_allocations(ws, participants_by_id, rooms_by_key, abbreviations,
                              dates, validations):
    """
    Return (rows, keys, occupancy, stays) for the existing ledger.

    Every row with a Venue Name or Room No is a fixed allocation. Rows with
    neither are unallocated placeholders: dropped here and retried by this run.
    stays maps participant ID -> {date: (room key, bed type, bed sequence)}.
    """
    _, records = sheet_records(ws)
    rows, keys, occupancy, stays = [], set(), new_occupancy(), defaultdict(dict)
    placed = []

    for row_number, record in records:
        source = pick(cell_value(record, "Source"), CATEGORIES) or cell_text(record, "Source")
        sno = cell_text(record, "SNO")
        old_pid = cell_text(record, "Participant ID")      # v1.2.6 and earlier
        if (not source or not sno) and "-" in old_pid:
            source, sno = old_pid.split("-", 1)
        venue_name, room_no = cell_text(record, "Venue Name"), cell_text(record, "Room No")
        if not venue_name and not room_no:
            continue
        pid = f"{source}-{sno}" if source and sno else ""
        p = participants_by_id.get(pid)
        name = cell_text(record, "Name") or (p["name"] if p else "")
        gender = cell_text(record, "Gender") or (p["gender"] if p else "")
        category = cell_text(record, "Participant Category") or (p["category"] if p else source)
        bed_type_raw = cell_text(record, "Bed Type")
        bed_type = pick(bed_type_raw, BED_TYPES)
        notes = cell_text(record, "Notes")
        if notes == UNALLOCATED_NOTE:
            notes = ""
        raw_date = cell_text(record, "Date")
        d = parse_existing_date(raw_date, dates)
        room = find_room(venue_name, room_no, rooms_by_key)
        shown_date = date_text(d) if d else raw_date

        def report(severity, code, message):
            validations.append([severity, code, shown_date, pid, name, room_no,
                                f"Bed Allocation row {row_number}: {message}"])

        row = [shown_date, source, sno, name, gender, category,
               cell_text(record, "Place"), cell_text(record, "Venue"), venue_name, room_no,
               cell_text(record, "Bed No"), bed_type or bed_type_raw, notes]
        rows.append(row)
        if not pid:
            report("ERROR", "EXISTING_MISSING_ID", "Source and SNO are required.")
        elif not p:
            report("WARNING", "PARTICIPANT_NOT_IN_SOURCE",
                   "the row is preserved, but the participant was not found in the "
                   "Registered or Adhoc input tabs.")
        if d is None:
            report("ERROR", "EXISTING_BAD_DATE",
                   "the date is invalid, so the row is not counted in any total.")
            continue
        if pid:
            if (pid, d) in keys:
                report("ERROR", "DUPLICATE_PARTICIPANT_DATE",
                       "the participant has more than one allocation for this date.")
            keys.add((pid, d))
        if d not in dates:
            report("WARNING", "EXISTING_DATE_OUT_OF_RANGE",
                   "the date is outside the configured tour dates.")
            continue
        if not room:
            report("ERROR", "EXISTING_UNKNOWN_ROOM",
                   f"room '{venue_name} / {room_no}' is not in Bed Capacity, so the row is "
                   "not counted in occupancy.")
            continue
        # Use the exact Bed Capacity spelling so the occupancy formulas match.
        row[A_PLACE], row[A_VENUE] = room["place"], room["venue"]
        row[A_VENUE_NAME], row[A_ROOM] = room["venue_name"], room["room_no"]
        if gender != room["gender"]:
            report("ERROR", "EXISTING_GENDER_MISMATCH",
                   f"participant is '{gender}' but the room is {room['gender']}.")
        if room["category"] not in (category, "Both"):
            report("ERROR", "EXISTING_CATEGORY_MISMATCH",
                   f"participant is '{category}' but the room is {room['category']} only.")
        if not room["availability"][d]:
            report("ERROR", "EXISTING_ROOM_UNAVAILABLE",
                   "the room is marked unavailable on this date.")
        if category:
            occupancy[(d, room["key"])]["categories"].add(category)
        if bed_type:
            occupancy[(d, room["key"])][bed_type] += 1
        placed.append((row, room, d, pid, p, report))

    # Complete rows where the coordinator gave a room but no valid Bed Type.
    for row, room, d, pid, p, report in placed:
        used = occupancy[(d, room["key"])]
        if row[A_BED_TYPE] not in BED_TYPES:
            wanted = BED_TYPES if p and p["bed_preference"] == "Yes" else BED_TYPES[::-1]
            capacity = {"Cot": room["bed_capacity"], "Floor": room["floor_capacity"]}
            chosen = next((b for b in wanted if used[b] < capacity[b]), wanted[0])
            report("WARNING", "EXISTING_BED_TYPE_SET",
                   f"Bed Type '{row[A_BED_TYPE]}' is not Cot or Floor; set to {chosen}.")
            row[A_BED_TYPE] = chosen
            used[chosen] += 1

    # RQ-41: keep Bed No when it is unique and belongs to the room; otherwise
    # (blank, duplicate, or room edited by hand) generate it again.
    pending = []
    for item in placed:
        row, room, d = item[:3]
        sequence = bed_sequence(row[A_BED_NO], room, abbreviations)
        beds = occupancy[(d, room["key"])]["beds"]
        if sequence and sequence not in beds:
            beds.add(sequence)
        else:
            pending.append(item)
    for row, room, d, *_ in pending:
        beds = occupancy[(d, room["key"])]["beds"]
        sequence = next_bed(room, row[A_BED_TYPE], beds)
        beds.add(sequence)
        row[A_BED_NO] = bed_number(room, sequence, abbreviations)

    for row, room, d, pid, _, _ in placed:
        if pid:
            stays[pid][d] = (room["key"], row[A_BED_TYPE],
                             bed_sequence(row[A_BED_NO], room, abbreviations))

    for (d, key), used in sorted(occupancy.items()):
        room = rooms_by_key[key]
        problems = []
        if used["Cot"] > room["bed_capacity"]:
            problems.append(("EXISTING_COT_OVER_CAPACITY",
                             f"{used['Cot']} cots used, capacity {room['bed_capacity']}."))
        if used["Floor"] > room["floor_capacity"]:
            problems.append(("EXISTING_FLOOR_OVER_CAPACITY",
                             f"{used['Floor']} floor places used, capacity {room['floor_capacity']}."))
        if len(used["categories"]) > 1:
            problems.append(("EXISTING_MIXED_CATEGORIES",
                             "Registered and Adhoc participants share this room."))
        for code, message in problems:
            validations.append(["ERROR", code, date_text(d), "", "", room["room_no"],
                                f"{room['venue_name']}: {message}"])
    return rows, keys, occupancy, stays


# ---------------------------------------------------------------------------
# RQ-09 to RQ-18, RQ-36, RQ-37, RQ-39: Allocation for one date and gender.
# ---------------------------------------------------------------------------

def room_category_compatible(room, participant_category, current_categories):
    """Dedicated rooms take their own category; Both rooms take one per date."""
    return (room["category"] in (participant_category, "Both")
            and current_categories <= {participant_category})


def usual_stay(stays, pid, d):
    """The participant's most recent earlier stay, else the nearest later one."""
    history = stays.get(pid)
    if not history:
        return None
    earlier = [x for x in history if x < d]
    return history[max(earlier) if earlier else min(history)]


def plan_allocation(people, rooms, used_by_room, usual, stay_mode, reserved):
    """
    Build one complete plan for a date and gender without changing any input.

    stay_mode: "always"     keep people in their usual room when it has space;
               "not_shared" same, but do not open an empty Both room for it;
               "off"        the usual room is only a tie-break.
    reserved:  empty Both rooms that Registered must leave for Adhoc.
    Returns ({participant ID: (room, bed type)}, rooms opened by Registered).
    """
    used = {r["key"]: {"Cot": used_by_room[r["key"]]["Cot"],
                       "Floor": used_by_room[r["key"]]["Floor"],
                       "categories": set(used_by_room[r["key"]]["categories"])} for r in rooms}
    plan, opened = {}, set()

    def free(room, bed_type):
        capacity = room["bed_capacity"] if bed_type == "Cot" else room["floor_capacity"]
        return max(0, capacity - used[room["key"]][bed_type])

    def unopened_both(room):
        return room["category"] == "Both" and not used[room["key"]]["categories"]

    def usable(room, category):
        return (room_category_compatible(room, category, used[room["key"]]["categories"])
                and not (category == "Registered" and room["key"] in reserved
                         and unopened_both(room)))

    def assign(p, room, bed_type):
        if unopened_both(room) and p["category"] == "Registered":
            opened.add(room["key"])
        used[room["key"]][bed_type] += 1
        used[room["key"]]["categories"].add(p["category"])
        plan[p["participant_id"]] = (room, bed_type)

    rooms_by_key = {r["key"]: r for r in rooms}
    for category in CATEGORIES:
        for preference in ("Yes", "No"):
            group = sorted((p for p in people if p["category"] == category
                            and p["bed_preference"] == preference), key=participant_order)
            waiting = []
            for p in group:
                stay = usual.get(p["participant_id"])
                room = rooms_by_key.get(stay[0]) if stay else None
                bed_type = None
                if (room and stay_mode != "off" and usable(room, category)
                        and not (stay_mode == "not_shared" and unopened_both(room))):
                    # Cot-preference people stay only for a cot (RQ-10).
                    options = ("Cot",) if preference == "Yes" else (stay[1], "Floor", "Cot")
                    bed_type = next((b for b in options if free(room, b)), None)
                if bed_type:
                    assign(p, room, bed_type)
                else:
                    waiting.append(p)

            for index, p in enumerate(waiting):
                same_need = len(waiting) - index
                stay = usual.get(p["participant_id"])
                best = None
                for room in rooms:
                    if not usable(room, category):
                        continue
                    empty_both = unopened_both(room)
                    for bed_type in BED_TYPES:
                        available = free(room, bed_type)
                        if not available:
                            continue
                        if preference == "Yes":
                            bed_rank = (0 if bed_type == "Cot" else 1, empty_both)
                        else:
                            # Everyone in this category who needs a cot already
                            # has a place, so use space already committed to the
                            # category before opening another shared room.
                            bed_rank = (empty_both, 0 if bed_type == "Floor" else 1)
                        if empty_both:
                            # Tightest room that fits everyone still waiting.
                            size = room["bed_capacity"] + room["floor_capacity"]
                            fit = (0, size) if available >= same_need else (1, -available)
                        else:
                            fit = (0, -available)
                        score = (*bed_rank, room["category"] == "Both",
                                 not (stay and stay[0] == room["key"]),
                                 not used[room["key"]]["categories"], *fit,
                                 natural_key(room["venue_name"]), natural_key(room["room_no"]))
                        if best is None or score < best[0]:
                            best = (score, room, bed_type)
                if best:
                    assign(p, best[1], best[2])
    return plan, opened


def plan_quality(people, plan, usual):
    """
    Lower is better: Registered without a place, Registered cot requests put on
    the floor, the same two for Adhoc, then the number of room changes.
    """
    result = []
    for category in CATEGORIES:
        group = [p for p in people if p["category"] == category]
        result.append(sum(p["participant_id"] not in plan for p in group))
        result.append(sum(p["bed_preference"] == "Yes"
                          and plan.get(p["participant_id"], (0, ""))[1] == "Floor" for p in group))
    result.append(sum(p["participant_id"] in usual and p["participant_id"] in plan
                      and usual[p["participant_id"]][0] != plan[p["participant_id"]][0]["key"]
                      for p in people))
    return tuple(result)


def best_plan(people, rooms, used_by_room, usual):
    """
    RQ-39: keep people in their usual rooms unless that would leave somebody
    without a place (or without a requested cot) that another plan would serve.
    While Adhoc is short, also try leaving Both rooms opened by Registered free.
    """
    best = None
    for stay_mode in ("always", "not_shared", "off"):
        reserved = frozenset()
        plan, opened = plan_allocation(people, rooms, used_by_room, usual, stay_mode, reserved)
        quality = plan_quality(people, plan, usual)
        while quality[2] or quality[3]:
            trials = []
            for key in sorted(opened):
                trial = reserved | {key}
                t_plan, t_opened = plan_allocation(
                    people, rooms, used_by_room, usual, stay_mode, trial)
                trials.append((plan_quality(people, t_plan, usual), key, trial, t_plan, t_opened))
            if not trials:
                break
            candidate = min(trials, key=lambda t: t[:2])
            if candidate[0][:4] >= quality[:4]:
                break
            quality, _, reserved, plan, opened = candidate
        if best is None or quality < best[0]:
            best = (quality, plan)
        if not any(best[0][:4]):
            break
    return best[1]


def allocate_date(d, people, rooms, occupancy, stays, abbreviations, validations):
    """Allocate everyone who still needs a place on one date; return ledger rows."""
    rows = []
    for gender in GENDERS:
        group = [p for p in people if p["gender"] == gender and p["bed_preference"]]
        open_rooms = [r for r in rooms if r["gender"] == gender and r["availability"][d]]
        usual = {}
        for p in group:
            stay = usual_stay(stays, p["participant_id"], d)
            if stay:
                usual[p["participant_id"]] = stay
        plan = best_plan(group, open_rooms,
                         {r["key"]: occupancy[(d, r["key"])] for r in open_rooms}, usual)

        assigned = []
        for p in sorted(group, key=participant_order):
            if p["participant_id"] in plan:
                room, bed_type = plan[p["participant_id"]]
                stay = usual.get(p["participant_id"])
                same = bool(stay and stay[0] == room["key"] and stay[1] == bed_type)
                assigned.append((p, room, bed_type, stay[2] if same else None))
            else:
                wants_cot = p["bed_preference"] == "Yes"
                validations.append([
                    "WARNING", "BED_AND_FLOOR_UNAVAILABLE" if wants_cot else "NO_CAPACITY",
                    date_text(d), p["participant_id"], p["name"], "",
                    f"No cot or floor capacity available in a {gender} room open to {p['category']}.",
                ])
        # People keeping their bed choose first, so it is not given away.
        for p, room, bed_type, preferred in sorted(assigned, key=lambda a: a[3] is None):
            used = occupancy[(d, room["key"])]
            sequence = next_bed(room, bed_type, used["beds"], preferred)
            used[bed_type] += 1
            used["categories"].add(p["category"])
            used["beds"].add(sequence)
            stays[p["participant_id"]][d] = (room["key"], bed_type, sequence)
            note = FLOOR_FALLBACK_NOTE if p["bed_preference"] == "Yes" and bed_type == "Floor" else ""
            rows.append([date_text(d), p["source"], p["sno"], p["name"], p["gender"],
                         p["category"], room["place"], room["venue"], room["venue_name"],
                         room["room_no"], bed_number(room, sequence, abbreviations),
                         bed_type, note])
    return rows


# ---------------------------------------------------------------------------
# RQ-25, RQ-34, RQ-45: Actionable unallocated participant summary.
# ---------------------------------------------------------------------------

def build_unallocated_summary(unallocated, rooms, occupancy, occupied_genders):
    """
    Match each unallocated participant-night to at most one free place that a
    room Gender/Category change would open, so every night is counted once.

    unallocated:      (date, participant) pairs.
    occupied_genders: {room key: genders allocated on any date}. A room's Gender
                      applies to every date, so it is only proposed for change
                      when nobody of the other gender is using it at all.
    """
    remaining, categories, new_gender = {}, {}, {}
    groups = {}
    for d, p in sorted(unallocated, key=lambda x: (x[0], participant_order(x[1]))):
        gender, category = p["gender"], p["category"]
        best = None
        for room in rooms:
            if not room["availability"][d]:
                continue
            key = room["key"]
            slot = (d, key)
            used = occupancy.get(slot, {"Cot": 0, "Floor": 0, "categories": set()})
            left = remaining.get(slot, max(0, room["bed_capacity"] - used["Cot"])
                                 + max(0, room["floor_capacity"] - used["Floor"]))
            in_room = categories.get(slot, set(used["categories"]))
            if left <= 0 or not in_room <= {category} or not gender or not p["bed_preference"]:
                continue
            changes = []
            if room["gender"] != gender:
                if occupied_genders.get(key, set()) - {gender}:
                    continue
                changes.append(f"Gender: {room['gender']} → {gender}")
            if new_gender.get(key, gender) != gender:
                continue        # already proposed for the other gender
            if room["category"] not in (category, "Both"):
                changes.append(f"Category: {room['category']} → Both")
            if not changes:
                continue
            score = (key not in new_gender, len(changes), room["gender"] != gender, -left,
                     natural_key(room["venue_name"]), natural_key(room["room_no"]))
            if best is None or score < best[0]:
                best = (score, room, slot, left, changes)
        if best:
            _, room, slot, left, changes = best
            remaining[slot] = left - 1
            categories[slot] = {category}
            new_gender[room["key"]] = gender
            place = room["place"]
            label = f"{room['venue_name']} / Room {room['room_no']} ({'; '.join(changes)})"
        else:
            place, label = "", ""
        group = groups.setdefault((not best, place, gender, category),
                                  {"participants": set(), "nights": 0, "dates": set(), "rooms": set()})
        group["participants"].add(p["participant_id"])
        group["nights"] += 1
        group["dates"].add(d)
        if label:
            group["rooms"].add(label)

    rows = []
    for (infeasible, place, gender, category), group in sorted(groups.items()):
        rows.append([
            "No feasible room found" if infeasible else place,
            ", ".join(date_text(d) for d in sorted(group["dates"])),
            gender, category, len(group["participants"]), group["nights"],
            "\n".join(sorted(group["rooms"])),
            "No free capacity could be opened by changing room Gender and/or Category. "
            "Additional capacity or another operational change is required."
            if infeasible else
            "Potential changes only; verify operational suitability before editing Bed Capacity.",
        ])
    return rows


# ---------------------------------------------------------------------------
# RQ-35, RQ-44: Daily Summary.
# ---------------------------------------------------------------------------

def build_daily_summary(participants, dates, rooms, occupancy, assigned_keys):
    """
    Compare total demand with total capacity (not capacity left after
    allocation). A Both room already used by the other category on a date is not
    available to this category, so it is left out of its shared capacity.
    """
    rows = []
    note = ("Total capacity before allocation. Shared Both capacity excludes rooms used by the "
            "other category that date; do not add it across Registered and Adhoc rows.")
    for d in dates:
        for gender in GENDERS:
            for category in CATEGORIES:
                needed = [p for p in participants
                          if p["accommodation"] and p["gender"] == gender
                          and p["category"] == category and p["needs_by_date"][d]]
                requested = len(needed)
                allocated = sum((p["participant_id"], d) in assigned_keys for p in needed)
                dedicated = shared = 0
                for room in rooms:
                    if room["gender"] != gender or not room["availability"][d]:
                        continue
                    size = room["bed_capacity"] + room["floor_capacity"]
                    if room["category"] == category:
                        dedicated += size
                    elif room["category"] == "Both":
                        used = occupancy.get((d, room["key"]))
                        if not used or used["categories"] <= {category}:
                            shared += size
                total = dedicated + shared
                rows.append([
                    date_text(d), gender, category, requested, allocated, requested - allocated,
                    dedicated, shared, total,
                    max(0, requested - dedicated), max(0, dedicated - requested),
                    max(0, requested - total), max(0, total - requested), note,
                ])
    return rows


# ---------------------------------------------------------------------------
# RQ-22, RQ-23, RQ-30, RQ-31, RQ-46: Formula-driven occupancy tabs.
# ---------------------------------------------------------------------------

def match_sum(tab, last_row, matches, value=None):
    """
    SUMPRODUCT over rows 2..last_row of tab. Columns are compared as text so
    room '007' and '7' stay different and a blank matches only a blank.
    """
    ref = "'" + tab.replace("'", "''") + "'!"
    column = lambda c: f"{ref}${c}$2:${c}{last_row}"
    parts = [f"({column(c)}={target})" if c == "A" else f'({column(c)}&""={target}&"")'
             for c, target in matches]
    if value:
        return f"SUMPRODUCT({'*'.join(parts)},{column(value)})"
    return f"SUMPRODUCT({'*'.join(parts)})"


def build_occupancy(rooms, dates, allocation_tab):
    """Return (rows, H formulas, K:Q formulas); unavailable dates are omitted."""
    rows, category_formulas, usage_formulas = [], [], []
    for d in dates:
        for room in rooms:
            if not room["availability"][d]:
                continue
            n = len(rows) + 2
            rows.append([date_text(d), room["place"], room["venue"], room["venue_name"],
                         room["room_no"], room["gender"], room["category"], "",
                         room["bed_capacity"], room["floor_capacity"]] + [""] * 7)
            base = [("A", f"$A{n}"), ("I", f"$D{n}"), ("J", f"$E{n}")]
            count = lambda c, v: match_sum(allocation_tab, "", base + [(c, f'"{v}"')])
            category_formulas.append([
                f'=IF({count("F", "Registered")}>0,'
                f'IF({count("F", "Adhoc")}>0,"Registered + Adhoc","Registered"),'
                f'IF({count("F", "Adhoc")}>0,"Adhoc",""))'])
            usage_formulas.append([
                "=" + count("L", "Cot"), "=" + count("L", "Floor"),
                f"=K{n}+L{n}", f"=I{n}-K{n}", f"=J{n}-L{n}", f"=I{n}+J{n}-M{n}",
                f'=IF(M{n}>I{n}+J{n},"CAPACITY EXCEEDED",'
                f'IF(K{n}>I{n},"COT CAPACITY EXCEEDED",'
                f'IF(L{n}>J{n},"FLOOR CAPACITY EXCEEDED",'
                f'IF(H{n}="Registered + Adhoc","MIXED CATEGORIES",'
                f'IF(AND(H{n}<>"",G{n}<>"Both",H{n}<>G{n}),"CATEGORY MISMATCH","OK")))))',
            ])
    return rows, category_formulas, usage_formulas


def build_venue_occupancy(rooms, dates, occupancy_tab, occupancy_row_count):
    """Return (rows, H:Q formulas) rolling up Room Occupancy."""
    groups = defaultdict(int)
    for d in dates:
        for room in rooms:
            if room["availability"][d]:
                groups[(d, room["place"], room["venue"], room["venue_name"],
                        room["gender"], room["category"])] += 1
    rows, formulas = [], []
    last = occupancy_row_count + 1
    for key, room_count in sorted(groups.items()):
        n = len(rows) + 2
        rows.append([date_text(key[0]), *key[1:], room_count] + [""] * 10)
        base = [("A", f"$A{n}"), ("B", f"$B{n}"), ("C", f"$C{n}"), ("D", f"$D{n}"),
                ("F", f"$E{n}"), ("G", f"$F{n}")]
        total = lambda column: "=" + match_sum(occupancy_tab, f"${last}", base, column)
        problems = match_sum(occupancy_tab, f"${last}", base) + "-" + match_sum(
            occupancy_tab, f"${last}", base + [("Q", '"OK"')])
        formulas.append([
            total("I"), total("J"), f"=H{n}+I{n}",
            total("K"), total("L"), total("M"), total("N"), total("O"), total("P"),
            f'=IF(M{n}>J{n},"CAPACITY EXCEEDED",'
            f'IF(K{n}>H{n},"COT CAPACITY EXCEEDED",'
            f'IF(L{n}>I{n},"FLOOR CAPACITY EXCEEDED",'
            f'IF({problems}>0,"CHECK ROOM OCCUPANCY","OK"))))',
        ])
    return rows, formulas


def write_formulas(ws, blocks):
    """Write (first column, last column, formula rows) blocks starting at row 2."""
    updates = [{"range": f"{first}2:{last}{len(values) + 1}", "values": values}
               for first, last, values in blocks if values]
    if updates:
        ws.batch_update(updates, value_input_option="USER_ENTERED")


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def allocate(participants, rooms, dates, ledger_ws, validations):
    """
    Run the whole calculation without writing anything. ledger_ws is the current
    Bed Allocation tab, or None to discard existing rows (--full-reallocate).
    """
    rooms_by_key = {r["key"]: r for r in rooms}
    participants_by_id = {p["participant_id"]: p for p in participants}
    abbreviations = unique_abbreviations(rooms)
    preserved, existing_keys, occupancy, stays = [], set(), new_occupancy(), defaultdict(dict)
    if ledger_ws is not None:
        preserved, existing_keys, occupancy, stays = load_existing_allocations(
            ledger_ws, participants_by_id, rooms_by_key, abbreviations, dates, validations)

    print("[5/8] Allocating participant-nights by date...", flush=True)
    new_rows = []
    for d in dates:
        daily = [p for p in participants if p["accommodation"] and p["needs_by_date"][d]
                 and (p["participant_id"], d) not in existing_keys]
        created = allocate_date(d, daily, rooms, occupancy, stays, abbreviations, validations)
        new_rows += created
        print(f"      {date_text(d)}: {len(daily)} to allocate, {len(created)} allocated, "
              f"{len(daily) - len(created)} unallocated.", flush=True)

    assigned_keys = existing_keys | {
        (f"{r[A_SOURCE]}-{r[A_SNO]}", date.fromisoformat(r[A_DATE])) for r in new_rows}
    unallocated = [(d, p) for d in dates for p in participants
                   if p["accommodation"] and p["needs_by_date"][d]
                   and (p["participant_id"], d) not in assigned_keys]
    # RQ-33: a visible row with blank room details for each unallocated night.
    placeholders = [[date_text(d), p["source"], p["sno"], p["name"], p["gender"], p["category"],
                     "", "", "", "", "", "", UNALLOCATED_NOTE] for d, p in unallocated]

    # RQ-32: date, then Registered before Adhoc, then SNO.
    allocations = preserved + new_rows + placeholders
    source_rank = {c: i for i, c in enumerate(CATEGORIES)}
    allocations.sort(key=lambda r: (parse_existing_date(r[A_DATE], dates) or date.max,
                                    source_rank.get(r[A_SOURCE], len(CATEGORIES)),
                                    sno_sort_key(r[A_SNO])))

    occupied_genders = defaultdict(set)
    for r in preserved + new_rows:
        if r[A_GENDER]:
            occupied_genders[(norm(r[A_VENUE_NAME]), norm(r[A_ROOM]))].add(r[A_GENDER])
    return {
        "allocations": allocations,
        "preserved": preserved,
        "new_rows": new_rows,
        "unallocated": unallocated,
        "unallocated_summary": build_unallocated_summary(
            unallocated, rooms, occupancy, occupied_genders),
        "daily_summary": build_daily_summary(
            participants, dates, rooms, occupancy, assigned_keys),
    }


def main():
    parser = argparse.ArgumentParser(description="Allocate tour participants to beds.")
    parser.add_argument(
        "--full-reallocate",
        action="store_true",
        help="Discard existing allocation rows, including manual edits, and calculate "
             "all assignments again.",
    )
    parser.add_argument(
        "--config",
        default="tour_bed_allocator_config.json",
        help="Path to the external JSON configuration file.",
    )
    args = parser.parse_args()

    config_path = Path(args.config)
    if not config_path.is_file():
        raise SystemExit(f"Configuration file not found: {config_path}")
    try:
        cfg = json.loads(config_path.read_text(encoding="utf-8"))
    except (OSError, json.JSONDecodeError) as exc:
        raise SystemExit(f"Unable to read configuration file '{config_path}': {exc}")
    for key in ("input_spreadsheet_id", "output_spreadsheet_id"):
        if not cfg.get(key) or cfg[key].startswith("PASTE_"):
            raise SystemExit(f"Set '{key}' in {config_path} before running.")
    if cfg["input_spreadsheet_id"] == cfg["output_spreadsheet_id"]:
        raise SystemExit(
            "Input and output spreadsheet IDs must be different. "
            "This is a safety requirement so the input spreadsheet can be Viewer-only."
        )
    if not Path(cfg["service_account_file"]).exists():
        raise SystemExit(
            f"Service-account file not found: {cfg['service_account_file']}"
        )

    print(f"Tour Bed Allocation Tool version {SCRIPT_VERSION}", flush=True)
    print("[1/8] Loading configuration and date range...", flush=True)
    if not cfg.get("preserve_existing_allocations", True):
        print("      'preserve_existing_allocations' is no longer used: existing rows are "
              "kept unless --full-reallocate is given.", flush=True)
    dates = get_dates(cfg)
    validations: list[list[Any]] = []

    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    credentials = Credentials.from_service_account_file(
        cfg["service_account_file"], scopes=scopes
    )
    client = gspread.authorize(credentials)
    # RQ-01: Open the source spreadsheet for reading only.
    input_spreadsheet = client.open_by_key(cfg["input_spreadsheet_id"])
    # RQ-02: Open the separate destination spreadsheet for output writes.
    output_spreadsheet = client.open_by_key(cfg["output_spreadsheet_id"])

    header_row = cfg.get("input_header_row", 3)
    print("[2/8] Reading Registered and Adhoc participants...", flush=True)
    registered = load_participants(input_spreadsheet.worksheet(cfg["registered_tab"]),
                                   "Registered", dates, validations, header_row)
    adhoc = load_participants(input_spreadsheet.worksheet(cfg["adhoc_tab"]),
                              "Adhoc", dates, validations, header_row)
    participants = registered + adhoc
    print(f"      Loaded {len(registered)} Registered and {len(adhoc)} Adhoc participants.", flush=True)
    print("[3/8] Reading room capacity and availability...", flush=True)
    rooms = load_rooms(input_spreadsheet.worksheet(cfg["capacity_tab"]),
                       dates, validations, header_row)
    print(f"      Loaded {len(rooms)} rooms.", flush=True)
    validate_snos(participants, validations)

    validation_ws = ensure_worksheet(output_spreadsheet, cfg["validation_tab"])
    input_errors = [v for v in validations if v[0] == "ERROR"]
    if input_errors and cfg.get("stop_on_input_errors", True):
        write_table(validation_ws, VALIDATION_HEADERS, validations)
        raise SystemExit(
            f"Stopped: {len(input_errors)} input error(s). No allocation was changed. "
            f"Review the '{cfg['validation_tab']}' tab."
        )

    allocation_ws = ensure_worksheet(output_spreadsheet, cfg["allocation_tab"])
    print("[4/8] " + ("Full reallocation: ignoring existing allocations..." if args.full_reallocate
                      else "Loading existing allocations..."), flush=True)
    result = allocate(participants, rooms, dates,
                      None if args.full_reallocate else allocation_ws, validations)

    print("[6/8] Writing Bed Allocation, validation and summary outputs...", flush=True)
    # SNO (C) and Room No (J) are text, so typed values such as 007 are kept.
    write_table(allocation_ws, ALLOCATION_HEADERS, result["allocations"], text_columns="CJ")
    write_table(validation_ws, VALIDATION_HEADERS, validations)
    summary_tab = cfg.get("unallocated_summary_tab", "Unallocated Summary")
    daily_tab = cfg.get("daily_summary_tab", "Daily Summary")
    venue_tab = cfg.get("venue_occupancy_tab", "Venue Occupancy")
    write_table(ensure_worksheet(output_spreadsheet, summary_tab),
                UNALLOCATED_SUMMARY_HEADERS, result["unallocated_summary"])
    write_table(ensure_worksheet(output_spreadsheet, daily_tab),
                DAILY_SUMMARY_HEADERS, result["daily_summary"])

    print("[7/8] Building Room and Venue Occupancy outputs...", flush=True)
    occupancy_ws = ensure_worksheet(output_spreadsheet, cfg["occupancy_tab"])
    rows, category_formulas, usage_formulas = build_occupancy(rooms, dates, cfg["allocation_tab"])
    write_table(occupancy_ws, OCCUPANCY_HEADERS, rows)
    write_formulas(occupancy_ws, [("H", "H", category_formulas), ("K", "Q", usage_formulas)])
    venue_ws = ensure_worksheet(output_spreadsheet, venue_tab)
    venue_rows, venue_formulas = build_venue_occupancy(
        rooms, dates, cfg["occupancy_tab"], len(rows))
    write_table(venue_ws, VENUE_OCCUPANCY_HEADERS, venue_rows)
    write_formulas(venue_ws, [("H", "Q", venue_formulas)])

    print("[8/8] Allocation completed.", flush=True)
    print(f"Participants read: {len(participants)}")
    print(f"Rooms read: {len(rooms)}")
    print(f"Existing allocations preserved: {len(result['preserved'])}")
    print(f"New allocations created: {len(result['new_rows'])}")
    print(f"Unallocated participant-nights: {len(result['unallocated'])}")
    print(f"Validation messages: {len(validations)}")


if __name__ == "__main__":
    main()
