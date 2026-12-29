#!/usr/bin/env python3
"""
Tour Bed Allocation Tool
Version: 1.2.8
Requirements document: Tour_Bed_Allocation_Requirements_v1.2.8.docx
Traceability: Requirement IDs RQ-01 through RQ-35 are mapped to code sections.

Tour Bed Allocation Tool
-----------------------
Reads Registered, Adhoc, and Bed Capacity tabs from a read-only input spreadsheet; writes results to a separate output spreadsheet.
Preserves existing Bed Allocation rows, allocates only missing participant/date
combinations, and rebuilds Room Occupancy formulas from Bed Allocation.

Python: 3.10+
Dependencies:
    pip install gspread google-auth

Authentication:
    Create a Google Cloud service account, enable Google Sheets API, download
    its JSON key, and share the spreadsheet with the service-account email.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any

import gspread
from google.oauth2.service_account import Credentials

SCRIPT_VERSION = "1.2.8"


# Configuration is loaded from the external JSON file specified by --config.


ALLOCATION_HEADERS = [
    "Date", "Source", "SNO", "Name", "Gender", "Participant Category",
    "Place", "Venue", "Venue Name", "Room No", "Bed No", "Bed Type", "Notes",
]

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
    "Dedicated Capacity Available", "Shared Both Capacity Available",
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


def parse_int(value: Any, default: int = 0) -> int:
    try:
        if value is None or str(value).strip() == "":
            return default
        return int(float(str(value).strip()))
    except (TypeError, ValueError):
        return default


def parse_date_header(header: Any, start: date, end: date) -> date | None:
    """
    Match date headers returned by Google Sheets, including ISO dates
    (2027-01-01) and display dates (01-Jan-2027). Legacy day-month headers
    are also accepted and mapped into the configured tour date range.
    """
    text = str(header or "").strip()
    if not text:
        return None

    # Google Sheets may return a formatted date header as YYYY-MM-DD.
    try:
        candidate = date.fromisoformat(text[:10])
        return candidate if start <= candidate <= end else None
    except ValueError:
        pass

    # Explicit-year display format, e.g. 01-Jan-2027.
    for fmt in ("%d-%b-%Y", "%d-%B-%Y", "%d/%m/%Y", "%m/%d/%Y"):
        try:
            candidate = datetime.strptime(text, fmt).date()
            return candidate if start <= candidate <= end else None
        except ValueError:
            continue

    # Legacy format without a year, e.g. 1-Jan (Fri) or 9-jan (Sat).
    match = re.match(r"^(\d{1,2})[-\s]([A-Za-z]{3})", text)
    if not match:
        return None

    day = int(match.group(1))
    month_text = match.group(2).title()
    try:
        month_num = datetime.strptime(month_text, "%b").month
    except ValueError:
        return None

    for year in range(start.year, end.year + 1):
        try:
            candidate = date(year, month_num, day)
        except ValueError:
            continue
        if start <= candidate <= end:
            return candidate
    return None


def cell_value(row: dict[str, Any], *names: str, default: Any = "") -> Any:
    """Return a value using one of several accepted header spellings."""
    by_norm = {norm(k): v for k, v in row.items()}
    for name in names:
        if norm(name) in by_norm:
            return by_norm[norm(name)]
    return default


def sheet_records(ws, header_row: int = 1) -> tuple[list[str], list[dict[str, Any]]]:
    """Read a table whose header is on the configured 1-based row."""
    if header_row < 1:
        raise ValueError("header_row must be 1 or greater")
    values = ws.get_all_values()
    if len(values) < header_row:
        return [], []
    headers = [str(x).strip() for x in values[header_row - 1]]
    records = []
    for values_row in values[header_row:]:
        padded = values_row + [""] * max(0, len(headers) - len(values_row))
        record = dict(zip(headers, padded))
        if any(str(v).strip() for v in values_row):
            records.append(record)
    return headers, records


def validate_headers(headers, required, tab_name, validations):
    """Append clear missing/duplicate header errors without assuming column order."""
    normalized = [norm(h) for h in headers if str(h).strip()]
    duplicates = sorted({h for h in normalized if normalized.count(h) > 1})
    print(f"      {tab_name}: {len(headers)} headers found.", flush=True)
    for duplicate in duplicates:
        validations.append(["ERROR", "DUPLICATE_HEADER", "", "", "", tab_name,
                            f"Duplicate header '{duplicate}' found in {tab_name}."])
    present = set(normalized)
    missing = [h for h in required if norm(h) not in present]
    # Accommodation has a legacy accepted spelling.
    if "accommodation" in [norm(x) for x in required]:
        if "accommodation" not in present and "accomadation" in present:
            missing = [x for x in missing if norm(x) != "accommodation"]
    for header in missing:
        validations.append(["ERROR", "MISSING_REQUIRED_HEADER", "", "", "", tab_name,
                            f"Required header '{header}' is missing from {tab_name}."])


def venue_abbreviation(venue_name):
    words = re.findall(r"[A-Za-z0-9]+", str(venue_name or ""))
    if not words:
        return "VEN"
    if len(words) == 1:
        return words[0][:2].upper()
    return "".join(word[0] for word in words[:4]).upper()


def sno_sort_key(value):
    text = str(value or "").strip()
    try:
        return (0, int(text), text.lower())
    except ValueError:
        return (1, text.lower(), text.lower())


def ensure_worksheet(spreadsheet, title: str, rows: int = 2000, cols: int = 30):
    try:
        return spreadsheet.worksheet(title)
    except gspread.WorksheetNotFound:
        return spreadsheet.add_worksheet(title=title, rows=rows, cols=cols)


def write_table(ws, headers: list[str], rows: list[list[Any]], clear: bool = True):
    if clear:
        ws.clear()
    payload = [headers] + rows
    if payload:
        ws.update(range_name="A1", values=payload, value_input_option="USER_ENTERED")
    ws.freeze(rows=1)
    ws.format("1:1", {"textFormat": {"bold": True}, "wrapStrategy": "WRAP"})


def date_text(d: date) -> str:
    return d.strftime("%Y-%m-%d")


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
    dates = []
    current = start
    while current <= end:
        dates.append(current)
        current = date.fromordinal(current.toordinal() + 1)
    return dates


# ---------------------------------------------------------------------------
# RQ-03 to RQ-10: Read and normalize input tables (read-only).
# ---------------------------------------------------------------------------

def load_participants(ws, source: str, dates: list[date], validations: list, header_row: int = 1):
    headers, records = sheet_records(ws, header_row=header_row)
    if not headers:
        raise ValueError(f"Input tab '{ws.title}' is empty.")
    validate_headers(headers, ["SNO", "Name", "Gender", "Accommodation", "Bed Preference"],
                     ws.title, validations)

    date_columns = {}
    start, end = dates[0], dates[-1]
    for header in headers:
        d = parse_date_header(header, start, end)
        if d:
            date_columns[d] = header

    missing_dates = [d for d in dates if d not in date_columns]
    if missing_dates:
        validations.append([
            "ERROR", "MISSING_PARTICIPANT_DATE_COLUMN", "", "", "", "",
            f"{source} tab is missing date columns: "
            + ", ".join(date_text(d) for d in missing_dates),
        ])

    participants = []
    for row_number, row in enumerate(records, start=header_row + 1):
        sno = str(cell_value(row, "SNO")).strip()
        name = str(cell_value(row, "Name")).strip()
        if not sno and not name:
            continue

        if not sno:
            validations.append([
                "ERROR", "MISSING_SNO", "", "", name, "",
                f"{source} row {row_number}: SNO is blank.",
            ])
            continue

        pid = f"{source}-{sno}"
        gender_raw = str(cell_value(row, "Gender")).strip()
        gender = "Male" if norm(gender_raw) == "male" else (
            "Female" if norm(gender_raw) == "female" else ""
        )
        if not gender:
            validations.append([
                "ERROR", "INVALID_GENDER", "", pid, name, "",
                f"Gender must be Male or Female; found '{gender_raw}'.",
            ])

        accommodation = cell_value(row, "Accommodation", "Accomadation")
        bed_pref_raw = str(cell_value(row, "Bed Preference")).strip()
        bed_pref_yes = norm(bed_pref_raw) == "yes"
        if norm(bed_pref_raw) not in {"yes", "no"}:
            validations.append([
                "ERROR", "INVALID_BED_PREFERENCE", "", pid, name, "",
                f"Bed Preference must be Yes or No; found '{bed_pref_raw}'.",
            ])

        accompanying = cell_value(
            row,
            "Number of people accompanying you",
            "Number of people accompanying you ",
        )
        # RQ-13 applies only to participants eligible under RQ-07
        # (Accommodation=Yes). Non-eligible participants are not checked.
        if truthy(accommodation) and parse_int(accompanying, -999) != 1:
            validations.append([
                "WARNING", "ACCOMPANYING_COUNT_NOT_ONE", "", pid, name, "",
                f"Accompanying people value is '{accompanying}', expected 1. "
                "This count is not added to the allocation.",
            ])

        needs_by_date = {}
        for d in dates:
            header = date_columns.get(d)
            needs_by_date[d] = truthy(row.get(header, "")) if header else False

        participants.append({
            "participant_id": pid,
            "source": source,
            "sno": sno,
            "name": name,
            "gender": gender,
            "category": source,
            "accommodation": truthy(accommodation),
            "bed_preference_yes": bed_pref_yes,
            "bed_preference_raw": bed_pref_raw,
            "needs_by_date": needs_by_date,
        })

    return participants


def load_rooms(ws, dates: list[date], validations: list, header_row: int = 1):
    headers, records = sheet_records(ws, header_row=header_row)
    if not headers:
        raise ValueError(f"Input tab '{ws.title}' is empty.")
    validate_headers(headers, ["Place", "Venue", "Venue Name", "Room No", "Gender",
                               "Category", "Bed Capacity", "Floor Capacity"],
                     ws.title, validations)

    date_columns = {}
    for header in headers:
        d = parse_date_header(header, dates[0], dates[-1])
        if d:
            date_columns[d] = header

    missing_dates = [d for d in dates if d not in date_columns]
    if missing_dates:
        validations.append([
            "ERROR", "MISSING_CAPACITY_DATE_COLUMN", "", "", "", "",
            "Bed Capacity tab is missing date columns: "
            + ", ".join(date_text(d) for d in missing_dates),
        ])

    rooms = []
    seen = set()
    for row_number, row in enumerate(records, start=header_row + 1):
        room_no = str(cell_value(row, "Room No")).strip()
        venue = str(cell_value(row, "Venue")).strip()
        venue_name = str(cell_value(row, "Venue Name")).strip()
        if not room_no and not venue_name:
            continue

        place = str(cell_value(row, "Place")).strip()
        key = (norm(venue_name), norm(room_no))
        if key in seen:
            validations.append([
                "ERROR", "DUPLICATE_ROOM", "", "", "", room_no,
                f"Duplicate room key Venue Name='{venue_name}', Room No='{room_no}'.",
            ])
            continue
        seen.add(key)

        gender_raw = str(cell_value(row, "Gender", "Room Gender")).strip()
        gender = "Male" if norm(gender_raw) == "male" else (
            "Female" if norm(gender_raw) == "female" else ""
        )

        category_raw = str(cell_value(row, "Category", "Room Category")).strip()
        category_map = {
            "registered": "Registered",
            "adhoc": "Adhoc",
            "adhoc ": "Adhoc",
            "both": "Both",
        }
        category = category_map.get(norm(category_raw), "")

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
                f"Room gender must be Male or Female; found '{gender_raw}'.",
            ])
        if not category:
            validations.append([
                "ERROR", "INVALID_ROOM_CATEGORY", "", "", "", room_no,
                f"Room category must be Registered, Adhoc or Both; found '{category_raw}'.",
            ])
        if bed_capacity < 0 or floor_capacity < 0:
            validations.append([
                "ERROR", "INVALID_CAPACITY", "", "", "", room_no,
                "Bed Capacity and Floor Capacity must be zero or positive numbers.",
            ])

        availability = {}
        for d in dates:
            header = date_columns.get(d)
            availability[d] = truthy(row.get(header, "")) if header else False

        rooms.append({
            "place": place,
            "venue": venue,
            "venue_name": venue_name,
            "room_no": room_no,
            "gender": gender,
            "category": category,
            "bed_capacity": max(0, bed_capacity),
            "floor_capacity": max(0, floor_capacity),
            "availability": availability,
        })

    return rooms


# ---------------------------------------------------------------------------
# RQ-11 to RQ-18: Preserve existing allocations and allocate missing participant-nights.
# ---------------------------------------------------------------------------

def load_existing_allocations(ws, participants_by_id, rooms_by_key, dates, validations):
    headers, records = sheet_records(ws)
    existing_rows = []
    existing_keys = set()
    occupancy = defaultdict(lambda: {"Cot": 0, "Floor": 0, "categories": set()})
    if not headers:
        return existing_rows, existing_keys, occupancy

    for row_number, row in enumerate(records, start=2):
        source = str(cell_value(row, "Source")).strip()
        sno = str(cell_value(row, "SNO")).strip()
        pid = f"{source}-{sno}" if source and sno else ""
        # Backward compatibility with v1.2.6 output during migration.
        if not pid:
            pid = str(cell_value(row, "Participant ID")).strip()
            if not source and "-" in pid:
                source, sno = pid.split("-", 1)
        date_raw = str(cell_value(row, "Date")).strip()
        d = parse_existing_date(date_raw, dates)
        venue_name = str(cell_value(row, "Venue Name")).strip()
        room_no = str(cell_value(row, "Room No")).strip()
        bed_type = str(cell_value(row, "Bed Type")).strip().title()
        # Blank room/bed fields identify an unallocated placeholder row. Do not
        # mark it as an existing allocation; the next run must retry it.
        if not venue_name or not room_no or bed_type not in {"Cot", "Floor"}:
            existing_rows.append(row)
            continue
        if d is None:
            validations.append(["ERROR", "EXISTING_BAD_DATE", date_raw, pid,
                                str(cell_value(row, "Name")), room_no,
                                f"Existing Bed Allocation row {row_number} has an invalid date."])
            existing_rows.append(row)
            continue
        key = (pid, d)
        if key in existing_keys:
            validations.append(["ERROR", "DUPLICATE_PARTICIPANT_DATE", date_text(d), pid,
                                str(cell_value(row, "Name")), room_no,
                                "Participant has more than one allocation for this date."])
        existing_keys.add(key)
        room_key = (norm(venue_name), norm(room_no))
        room = rooms_by_key.get(room_key)
        if room:
            occ_key = (d, room_key)
            occupancy[occ_key][bed_type] += 1
            p = participants_by_id.get(pid)
            cat = p["category"] if p else str(cell_value(row, "Participant Category")).strip()
            if cat:
                occupancy[occ_key]["categories"].add(cat)
        existing_rows.append(row)
    return existing_rows, existing_keys, occupancy

def room_category_compatible(room, participant_category, current_categories):
    if room["category"] == participant_category:
        return not current_categories or current_categories == {participant_category}
    if room["category"] == "Both":
        # A Both room can host either category, but never mix categories.
        return not current_categories or current_categories == {participant_category}
    return False


def allocate_one(participant, d, rooms, occupancy, validations):
    """Allocate one participant-night; cot preference falls back to floor."""
    eligible = []
    for room in rooms:
        if room["gender"] != participant["gender"] or not room["availability"].get(d, False):
            continue
        room_key = (norm(room["venue_name"]), norm(room["room_no"]))
        used = occupancy[(d, room_key)]
        if not room_category_compatible(room, participant["category"], set(used["categories"])):
            continue
        cot_free = room["bed_capacity"] - used["Cot"]
        floor_free = room["floor_capacity"] - used["Floor"]
        if participant["bed_preference_yes"]:
            if cot_free > 0:
                eligible.append((room, "Cot", cot_free, floor_free))
            elif floor_free > 0:
                eligible.append((room, "Floor", cot_free, floor_free))
        else:
            if floor_free > 0:
                eligible.append((room, "Floor", cot_free, floor_free))
            elif cot_free > 0:
                eligible.append((room, "Cot", cot_free, floor_free))

    if not eligible:
        code = "BED_AND_FLOOR_UNAVAILABLE" if participant["bed_preference_yes"] else "NO_CAPACITY"
        msg = ("No cot or floor mattress capacity available for bed-preference participant."
               if participant["bed_preference_yes"] else
               "No eligible bed or floor-mattress capacity available.")
        validations.append(["WARNING", code, date_text(d), participant["participant_id"],
                            participant["name"], "", msg])
        return None

    def score(item):
        room, bed_type, cot_free, floor_free = item
        used = occupancy[(d, (norm(room["venue_name"]), norm(room["room_no"]))) ]
        occupied = used["Cot"] + used["Floor"]
        free_of_type = cot_free if bed_type == "Cot" else floor_free
        # For cot preference, cot always ranks ahead of floor.
        preference_rank = 0 if (not participant["bed_preference_yes"] or bed_type == "Cot") else 1
        if not participant["bed_preference_yes"]:
            preference_rank = 0 if bed_type == "Floor" else 1
        return (-preference_rank, 1 if occupied else 0, free_of_type, room["venue_name"], room["room_no"])

    room, bed_type, _, _ = sorted(eligible, key=score, reverse=True)[0]
    room_key = (norm(room["venue_name"]), norm(room["room_no"]))
    used = occupancy[(d, room_key)]
    used[bed_type] += 1
    used["categories"].add(participant["category"])
    bed_number = used["Cot"] + used["Floor"]
    bed_no = f"{venue_abbreviation(room['venue_name'])}-{room['room_no']}{bed_number:02d}"
    notes = "Bed unavailable – floor allocated" if participant["bed_preference_yes"] and bed_type == "Floor" else ""
    return [date_text(d), participant["source"], participant["sno"], participant["name"],
            participant["gender"], participant["category"], room["place"], room["venue"],
            room["venue_name"], room["room_no"], bed_no, bed_type, notes]


# ---------------------------------------------------------------------------
# RQ-25: Actionable unallocated participant summary.
# ---------------------------------------------------------------------------

def build_unallocated_summary(participants, dates, final_allocations, rooms,
                              occupancy, rooms_by_key):
    """Summarize unallocated participant-nights and feasible room setting changes."""
    allocated_keys = set()
    room_genders_used = defaultdict(set)
    for row in final_allocations:
        if len(row) < 13:
            continue
        d = parse_existing_date(row[0], dates)
        source, sno = str(row[1]).strip(), str(row[2]).strip()
        pid = f"{source}-{sno}" if source and sno else ""
        gender = str(row[4]).strip()
        venue_name = str(row[8]).strip()
        room_no = str(row[9]).strip()
        bed_type = str(row[11]).strip().title()
        # Only an actual assigned bed is considered allocated. Placeholder rows
        # intentionally have blank room/bed fields and must remain in this report.
        if pid and d and venue_name and room_no and bed_type in {"Cot", "Floor"}:
            allocated_keys.add((pid, d))
            room_key = (norm(venue_name), norm(room_no))
            if room_key in rooms_by_key and gender in {"Male", "Female"}:
                room_genders_used[room_key].add(gender)

    groups = {}
    no_candidate = defaultdict(lambda: {"participants": set(), "nights": set(), "dates": set()})
    for participant in participants:
        if not participant["accommodation"] or participant["gender"] not in {"Male", "Female"}:
            continue
        for d in dates:
            if not participant["needs_by_date"].get(d, False):
                continue
            if (participant["participant_id"], d) in allocated_keys:
                continue

            candidates_by_place = defaultdict(set)
            for room in rooms:
                if not room["availability"].get(d, False):
                    continue
                room_key = (norm(room["venue_name"]), norm(room["room_no"]))
                used = occupancy.get((d, room_key), {"Cot": 0, "Floor": 0, "categories": set()})
                cot_free = room["bed_capacity"] - used["Cot"]
                floor_free = room["floor_capacity"] - used["Floor"]
                # A bed-preference participant can use floor as fallback.
                if cot_free <= 0 and floor_free <= 0:
                    continue

                changes = []
                if room["gender"] != participant["gender"]:
                    used_genders = room_genders_used.get(room_key, set())
                    if used_genders and used_genders != {participant["gender"]}:
                        continue
                    changes.append(f"Gender: {room['gender']} → {participant['gender']}")

                current_categories = set(used.get("categories", set()))
                if room["category"] not in {participant["category"], "Both"}:
                    if current_categories and current_categories != {participant["category"]}:
                        continue
                    changes.append(f"Category: {room['category']} → Both")
                elif room["category"] == "Both" and current_categories and current_categories != {participant["category"]}:
                    continue

                if changes:
                    candidates_by_place[room["place"]].add(
                        f"{room['venue_name']} / Room {room['room_no']} ({'; '.join(changes)})"
                    )

            if not candidates_by_place:
                key = (participant["gender"], participant["category"])
                no_candidate[key]["participants"].add(participant["participant_id"])
                no_candidate[key]["nights"].add((participant["participant_id"], d))
                no_candidate[key]["dates"].add(d)
                continue

            for place, room_labels in candidates_by_place.items():
                key = (place, participant["gender"], participant["category"])
                group = groups.setdefault(key, {"participants": set(), "nights": set(), "rooms": set(), "dates": set()})
                group["participants"].add(participant["participant_id"])
                group["nights"].add((participant["participant_id"], d))
                group["dates"].add(d)
                group["rooms"].update(room_labels)

    rows = []
    for (place, gender, category), group in sorted(groups.items()):
        rows.append([
            place, ", ".join(date_text(d) for d in sorted(group["dates"])),
            gender, category, len(group["participants"]), len(group["nights"]),
            "\n".join(sorted(group["rooms"])),
            "Potential changes only; verify room availability and operational suitability before editing Bed Capacity.",
        ])
    for (gender, category), group in sorted(no_candidate.items()):
        rows.append([
            "No feasible room found", ", ".join(date_text(d) for d in sorted(group["dates"])),
            gender, category, len(group["participants"]), len(group["nights"]), "",
            "No currently available physical capacity was found that could be made eligible by changing Gender and/or Category. Additional capacity or another operational change may be required.",
        ])
    return rows


def build_daily_summary(participants, dates, rooms, occupancy):
    """Compare daily participant demand with remaining eligible room capacity.

    Dedicated capacity belongs exclusively to its Registered/Adhoc category.
    Category=Both capacity is shown as a separate shared pool and is not
    represented as dedicated capacity for either group.
    """
    rows = []
    for d in dates:
        for gender in ("Male", "Female"):
            for category in ("Registered", "Adhoc"):
                requested = sum(
                    1 for p in participants
                    if p["accommodation"] and p["gender"] == gender
                    and p["category"] == category and p["needs_by_date"].get(d, False)
                )
                dedicated = 0
                shared = 0
                for room in rooms:
                    if room["gender"] != gender or not room["availability"].get(d, False):
                        continue
                    room_key = (norm(room["venue_name"]), norm(room["room_no"]))
                    used = occupancy.get((d, room_key), {"Cot": 0, "Floor": 0, "categories": set()})
                    free = max(0, room["bed_capacity"] + room["floor_capacity"] - used["Cot"] - used["Floor"])
                    if room["category"] == category:
                        current_categories = set(used.get("categories", set()))
                        if not current_categories or current_categories == {category}:
                            dedicated += free
                    elif room["category"] == "Both":
                        current_categories = set(used.get("categories", set()))
                        if not current_categories or current_categories == {category}:
                            shared += free
                total_potential = dedicated + shared
                deficit_dedicated = max(0, requested - dedicated)
                surplus_dedicated = max(0, dedicated - requested)
                deficit_after_shared = max(0, requested - total_potential)
                surplus_after_shared = max(0, total_potential - requested)
                note = "Both-category capacity is a shared pool; do not add its value across Registered and Adhoc rows."
                rows.append([
                    date_text(d), gender, category, requested, dedicated, shared,
                    total_potential, deficit_dedicated, surplus_dedicated,
                    deficit_after_shared, surplus_after_shared, note,
                ])
    return rows


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Allocate tour participants to beds.")
    parser.add_argument(
        "--full-reallocate",
        action="store_true",
        help="Discard existing allocation rows and calculate all assignments again.",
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
    if cfg["input_spreadsheet_id"] == "PASTE_INPUT_SPREADSHEET_ID_HERE":
        raise SystemExit("Edit CONFIG['input_spreadsheet_id'] before running.")
    if cfg["output_spreadsheet_id"] == "PASTE_OUTPUT_SPREADSHEET_ID_HERE":
        raise SystemExit("Edit CONFIG['output_spreadsheet_id'] before running.")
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

    registered_ws = input_spreadsheet.worksheet(cfg["registered_tab"])
    adhoc_ws = input_spreadsheet.worksheet(cfg["adhoc_tab"])
    capacity_ws = input_spreadsheet.worksheet(cfg["capacity_tab"])

    print("[2/8] Reading Registered and Adhoc participants...", flush=True)
    registered = load_participants(registered_ws, "Registered", dates, validations, cfg["input_header_row"])
    adhoc = load_participants(adhoc_ws, "Adhoc", dates, validations, cfg["input_header_row"])
    print(f"      Loaded {len(registered)} Registered and {len(adhoc)} Adhoc participants.", flush=True)
    participants = registered + adhoc
    print("[3/8] Reading room capacity and availability...", flush=True)
    rooms = load_rooms(capacity_ws, dates, validations, cfg["input_header_row"])
    print(f"      Loaded {len(rooms)} rooms.", flush=True)

    participants_by_id = {p["participant_id"]: p for p in participants}
    rooms_by_key = {
        (norm(r["venue_name"]), norm(r["room_no"])): r for r in rooms
    }

    # SNO must be unique across Registered and Adhoc, as requested.
    sno_values = [str(p["sno"]).strip() for p in participants]
    if len(set(sno_values)) != len(sno_values):
        validations.append(["ERROR", "DUPLICATE_SNO", "", "", "", "",
                            "SNO must be unique across both Registered and Adhoc tabs."])
    if len(participants_by_id) != len(participants):
        validations.append(["ERROR", "DUPLICATE_PARTICIPANT", "", "", "", "",
                            "Duplicate participant key found. Check SNO values."])

    input_errors = [v for v in validations if v[0] == "ERROR"]
    if input_errors and cfg["stop_on_input_errors"]:
        vws = ensure_worksheet(output_spreadsheet, cfg["validation_tab"])
        write_table(vws, VALIDATION_HEADERS, validations)
        raise SystemExit(
            f"Stopped: {len(input_errors)} input error(s). "
            f"Review the '{cfg['validation_tab']}' tab."
        )

    allocation_ws = ensure_worksheet(output_spreadsheet, cfg["allocation_tab"])
    occupancy_ws = ensure_worksheet(output_spreadsheet, cfg["occupancy_tab"])
    validation_ws = ensure_worksheet(output_spreadsheet, cfg["validation_tab"])
    summary_ws = ensure_worksheet(output_spreadsheet, cfg.get("unallocated_summary_tab", "Unallocated Summary"))
    venue_occupancy_ws = ensure_worksheet(output_spreadsheet, cfg.get("venue_occupancy_tab", "Venue Occupancy"))
    daily_summary_ws = ensure_worksheet(output_spreadsheet, cfg.get("daily_summary_tab", "Daily Summary"))

    old_headers, old_records = sheet_records(allocation_ws)
    preserve = cfg["preserve_existing_allocations"] and not args.full_reallocate

    print("[4/8] Loading existing allocations...", flush=True)
    existing_rows, existing_keys, occupancy = load_existing_allocations(
        allocation_ws if preserve else EmptyWorksheet(),
        participants_by_id,
        rooms_by_key,
        dates,
        validations,
    )

    # Normalize preserved rows to the v1.2.8 date-first output schema. Preserve manual edits.
    preserved_values = []
    if preserve and old_records:
        for row in old_records:
            source = str(cell_value(row, "Source")).strip()
            sno = str(cell_value(row, "SNO")).strip()
            if not source or not sno:
                old_pid = str(cell_value(row, "Participant ID")).strip()
                if "-" in old_pid:
                    source, sno = old_pid.split("-", 1)
            # Do not preserve blank/unusable placeholders; they are retried.
            if (not str(cell_value(row, "Venue Name")).strip()
                    or not str(cell_value(row, "Room No")).strip()
                    or str(cell_value(row, "Bed Type")).strip().title() not in {"Cot", "Floor"}):
                continue
            preserved_values.append([
                cell_value(row, "Date"), source, sno, cell_value(row, "Name"),
                cell_value(row, "Gender"), cell_value(row, "Participant Category"),
                cell_value(row, "Place"), cell_value(row, "Venue"),
                cell_value(row, "Venue Name"), cell_value(row, "Room No"),
                cell_value(row, "Bed No"), cell_value(row, "Bed Type"),
                cell_value(row, "Notes"),
            ])
        # Migrate older rows that predate Bed No by assigning a room/date-local sequence.
        legacy_bed_sequences = defaultdict(int)
        for preserved in preserved_values:
            if not str(preserved[10]).strip():
                legacy_key = (str(preserved[0]), norm(preserved[8]), norm(preserved[9]))
                legacy_bed_sequences[legacy_key] += 1
                preserved[10] = (f"{venue_abbreviation(preserved[8])}-"
                                 f"{preserved[9]}{legacy_bed_sequences[legacy_key]:02d}")

    # If full reallocation was requested, start with empty occupancy and keys.
    if not preserve:
        existing_keys = set()
        occupancy = defaultdict(lambda: {"Cot": 0, "Floor": 0, "categories": set()})
        preserved_values = []

    new_rows = []
    # Allocate explicit cot requests first for each date, then no-preference
    # participants. This protects cot capacity for mandatory cot users.
    print("[5/8] Allocating participant-nights by date...", flush=True)
    for d in dates:
        daily = [
            p for p in participants
            if p["accommodation"] and p["needs_by_date"].get(d, False)
            and (p["participant_id"], d) not in existing_keys
            and p["gender"] in {"Male", "Female"}
            and norm(p["bed_preference_raw"]) in {"yes", "no"}
        ]
        # Preserve allocation priority: cot-preference participants first,
        # then no-preference participants. Output ordering is handled later.
        daily.sort(key=lambda p: (
            0 if p["bed_preference_yes"] else 1,
            p["category"],
            p["participant_id"],
        ))
        for p in daily:
            row = allocate_one(p, d, rooms, occupancy, validations)
            if row:
                new_rows.append(row)
        print(f"      {date_text(d)}: processed {len(daily)} required participant-nights "
              f"(Registered first, then Adhoc).", flush=True)

    # Warn when an existing allocation references a participant no longer in
    # the source tables. Keep the row, because manual/existing assignments are
    # preserved by design.
    for row in preserved_values:
        pid = f"{str(row[1]).strip()}-{str(row[2]).strip()}"
        if row[1] and row[2] and pid not in participants_by_id:
            validations.append([
                "WARNING", "PARTICIPANT_NOT_IN_SOURCE", str(row[0]), pid,
                str(row[3]), str(row[9]),
                "Existing allocation is preserved, but participant was not found "
                "in Registered or Adhoc input tabs.",
            ])

    # Add a visible Bed Allocation row for every required participant-night
    # that remains unallocated. Room/venue/bed fields are intentionally blank.
    assigned_keys = set()
    for row in preserved_values + new_rows:
        d = parse_existing_date(row[0], dates)
        pid = f"{str(row[1]).strip()}-{str(row[2]).strip()}"
        if d and pid and str(row[11]).strip().title() in {"Cot", "Floor"}:
            assigned_keys.add((pid, d))
    unallocated_rows = []
    for d in dates:
        for p in participants:
            key = (p["participant_id"], d)
            if p["accommodation"] and p["needs_by_date"].get(d, False) and key not in assigned_keys:
                unallocated_rows.append([
                    date_text(d), p["source"], p["sno"], p["name"], p["gender"],
                    p["category"], "", "", "", "", "", "", "Unallocated – see Allocation Validation",
                ])

    print(f"      Unallocated participant-nights recorded: {len(unallocated_rows)}.", flush=True)

    # Write Bed Allocation in date order, Registered first then Adhoc for each
    # date, and SNO order within each source group.
    print("[6/8] Sorting and writing allocation outputs...", flush=True)
    final_allocations = preserved_values + new_rows + unallocated_rows
    source_rank = {"Registered": 0, "Adhoc": 1}
    final_allocations.sort(key=lambda r: (
        parse_existing_date(r[0], dates) or date.max,
        source_rank.get(str(r[1]), 2),
        sno_sort_key(r[2]),
    ))
    write_table(allocation_ws, ALLOCATION_HEADERS, final_allocations)

    # RQ-25: Summarize unallocated participant-nights and suggest safe room
    # Gender/Category changes. Suggestions never modify the source capacity tab.
    unallocated_summary = build_unallocated_summary(
        participants, dates, final_allocations, rooms, occupancy, rooms_by_key
    )
    write_table(summary_ws, UNALLOCATED_SUMMARY_HEADERS, unallocated_summary)

    daily_summary = build_daily_summary(participants, dates, rooms, occupancy)
    write_table(daily_summary_ws, DAILY_SUMMARY_HEADERS, daily_summary)
    print(f"      Daily Summary rows generated: {len(daily_summary)}.", flush=True)

    print("[7/8] Building Room and Venue Occupancy outputs...", flush=True)
    # Room Occupancy includes only rooms whose availability is TRUE for that date.
    # A FALSE date is omitted entirely rather than represented as zero capacity.
    occupancy_rows = []
    for d in dates:
        for room in rooms:
            if not room["availability"].get(d, False):
                continue
            occupancy_rows.append([
                date_text(d), room["place"], room["venue"], room["venue_name"],
                room["room_no"], room["gender"], room["category"], "",
                room["bed_capacity"], room["floor_capacity"], "", "", "", "", "", "", "",
            ])
    write_table(occupancy_ws, OCCUPANCY_HEADERS, occupancy_rows)

    # Bed Allocation columns: A=Date, F=Participant Category, I=Venue Name,
    # J=Room No, L=Bed Type. Room Occupancy: A=Date, D=Venue Name, E=Room No.
    formula_updates = []
    for row_num in range(2, len(occupancy_rows) + 2):
        formula_updates.append({"range": f"H{row_num}", "values": [[
            f'=IF(COUNTIFS(\'{cfg["allocation_tab"]}\'!$A:$A,$A{row_num},'
            f'\'{cfg["allocation_tab"]}\'!$I:$I,$D{row_num},'
            f'\'{cfg["allocation_tab"]}\'!$J:$J,$E{row_num})=0,"",'
            f'IF(COUNTIFS(\'{cfg["allocation_tab"]}\'!$A:$A,$A{row_num},'
            f'\'{cfg["allocation_tab"]}\'!$I:$I,$D{row_num},'
            f'\'{cfg["allocation_tab"]}\'!$J:$J,$E{row_num},'
            f'\'{cfg["allocation_tab"]}\'!$F:$F,"Registered")>0,"Registered","Adhoc"))'
        ]]})
        formula_updates.extend([
            {"range": f"K{row_num}", "values": [[
                f'=COUNTIFS(\'{cfg["allocation_tab"]}\'!$A:$A,$A{row_num},'
                f'\'{cfg["allocation_tab"]}\'!$I:$I,$D{row_num},'
                f'\'{cfg["allocation_tab"]}\'!$J:$J,$E{row_num},'
                f'\'{cfg["allocation_tab"]}\'!$L:$L,"Cot")'
            ]]},
            {"range": f"L{row_num}", "values": [[
                f'=COUNTIFS(\'{cfg["allocation_tab"]}\'!$A:$A,$A{row_num},'
                f'\'{cfg["allocation_tab"]}\'!$I:$I,$D{row_num},'
                f'\'{cfg["allocation_tab"]}\'!$J:$J,$E{row_num},'
                f'\'{cfg["allocation_tab"]}\'!$L:$L,"Floor")'
            ]]},
            {"range": f"M{row_num}", "values": [[f"=K{row_num}+L{row_num}"]]},
            {"range": f"N{row_num}", "values": [[f"=I{row_num}-K{row_num}"]]},
            {"range": f"O{row_num}", "values": [[f"=J{row_num}-L{row_num}"]]},
            {"range": f"P{row_num}", "values": [[f"=I{row_num}+J{row_num}-M{row_num}"]]},
            {"range": f"Q{row_num}", "values": [[
                f'=IF(M{row_num}>I{row_num}+J{row_num},"CAPACITY EXCEEDED",'
                f'IF(K{row_num}>I{row_num},"COT CAPACITY EXCEEDED",'
                f'IF(L{row_num}>J{row_num},"FLOOR CAPACITY EXCEEDED","OK")))'
            ]]},
        ])
    if formula_updates:
        occupancy_ws.batch_update(formula_updates, value_input_option="USER_ENTERED")

    # Venue Occupancy is a roll-up by Date + Place + Venue Name + Gender + Category.
    venue_groups = {}
    for d in dates:
        for room in rooms:
            if not room["availability"].get(d, False):
                continue
            key = (d, room["place"], room["venue"], room["venue_name"], room["gender"], room["category"])
            venue_groups[key] = venue_groups.get(key, 0) + 1
    venue_rows = []
    for key, room_count in sorted(venue_groups.items(), key=lambda item: (item[0][0], item[0][1:])):
        d, place, venue, venue_name, gender, category = key
        venue_rows.append([date_text(d), place, venue, venue_name, gender, category, room_count] + [""] * 10)
    write_table(venue_occupancy_ws, VENUE_OCCUPANCY_HEADERS, venue_rows)
    venue_formula_updates = []
    for row_num in range(2, len(venue_rows) + 2):
        for col, source_col in [("H", "I"), ("I", "J"), ("K", "K"), ("L", "L"), ("M", "M"), ("N", "N"), ("O", "O"), ("P", "P")]:
            formula = (f'=SUMIFS(\'{cfg["occupancy_tab"]}\'!${source_col}:${source_col},'
                       f'\'{cfg["occupancy_tab"]}\'!$A:$A,$A{row_num},'
                       f'\'{cfg["occupancy_tab"]}\'!$B:$B,$B{row_num},'
                       f'\'{cfg["occupancy_tab"]}\'!$D:$D,$D{row_num},'
                       f'\'{cfg["occupancy_tab"]}\'!$F:$F,$E{row_num},'
                       f'\'{cfg["occupancy_tab"]}\'!$G:$G,$F{row_num})')
            venue_formula_updates.append({"range": f"{col}{row_num}", "values": [[formula]]})
        venue_formula_updates.append({"range": f"J{row_num}", "values": [[f"=H{row_num}+I{row_num}"]]})
        venue_formula_updates.append({"range": f"Q{row_num}", "values": [[
            f'=IF(M{row_num}>J{row_num},"CAPACITY EXCEEDED",'
            f'IF(K{row_num}>H{row_num},"COT CAPACITY EXCEEDED",'
            f'IF(L{row_num}>I{row_num},"FLOOR CAPACITY EXCEEDED","OK")))'
        ]]})
    if venue_formula_updates:
        venue_occupancy_ws.batch_update(venue_formula_updates, value_input_option="USER_ENTERED")

    # RQ-23 to RQ-24: Publish validation messages to the output spreadsheet., allocation shortages and
    # existing allocation warnings discovered during the run.
    write_table(validation_ws, VALIDATION_HEADERS, validations)

    print("[8/8] Allocation completed.", flush=True)
    print(f"Participants read: {len(participants)}")
    print(f"Rooms read: {len(rooms)}")
    print(f"Existing allocations preserved: {len(preserved_values)}")
    print(f"New allocations created: {len(new_rows)}")
    print(f"Validation messages: {len(validations)}")
    print(f"Unallocated summary rows: {len(unallocated_summary)}")
    print(f"Output tabs: {cfg['allocation_tab']}, {cfg['occupancy_tab']}, "
          f"{cfg.get('venue_occupancy_tab', 'Venue Occupancy')}, {cfg['validation_tab']}, "
          f"{cfg.get('unallocated_summary_tab', 'Unallocated Summary')}, "
          f"{cfg.get('daily_summary_tab', 'Daily Summary')}")


class EmptyWorksheet:
    """Minimal no-data worksheet shim used for full reallocation."""
    title = "(empty)"
    def get_all_values(self):
        return []


if __name__ == "__main__":
    main()
