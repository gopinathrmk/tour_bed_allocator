"""
Offline tests for tour_bed_allocator_v1.2.11.py (no Google access needed).
Run:  python -m pytest test_tour_bed_allocator_v1.2.11.py --import-mode=importlib
Tests marked RQ-nn check that requirement. Formula tests need LibreOffice and openpyxl.
"""
import importlib.util
import itertools
import json
import random
import re
import shutil
import subprocess
import sys
from collections import Counter, defaultdict
from datetime import date, timedelta
from pathlib import Path

import gspread
import pytest

spec = importlib.util.spec_from_file_location(
    "allocator", Path(__file__).with_name("tour_bed_allocator_v1.2.11.py"))
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)

PEOPLE = ["SNO", "Name", "Gender", "Accommodation", "Bed Preference", "Number of people accompanying you"]
ROOMS = ["Place", "Venue", "Venue Name", "Room No", "Gender", "Category", "Bed Capacity", "Floor Capacity"]
ALLOC, VALID, DAILY = "Bed Allocation", "Allocation Validation", "Daily Summary"
UNALLOC, ROOM_OCC, VENUE_OCC = "Unallocated Summary", "Room Occupancy", "Venue Occupancy"


class Sheet:
    """In-memory worksheet with a fixed grid, like Google Sheets."""
    def __init__(self, title, values=None, rows=2000, cols=30):
        self.title, self.values, self.formulas = title, values or [], {}
        self.row_count, self.col_count, self.fail = rows, cols, False
        self.fills, self.book = {}, None

    def get_all_values(self):
        rows = [[str(v) for v in r] for r in self.values]
        for r in rows[1:]:
            if rows[0][0] == "Date" and r[0].isdigit():
                r[0] = str(date(1899, 12, 30) + timedelta(days=int(r[0])))
        while rows and not any(rows[-1]):
            rows.pop()
        return rows

    def resize(self, rows, cols):
        self.row_count, self.col_count = rows, cols

    def update(self, range_name, values, value_input_option):
        if self.fail:
            raise ConnectionError("write failed")
        assert range_name == "A1" and value_input_option == "RAW"
        assert len(values) <= self.row_count and len(values[0]) <= self.col_count
        assert len(values) >= len(self.values), "stale rows would remain"
        self.values = [list(r) for r in values]

    def batch_update(self, updates, value_input_option):
        assert value_input_option == "USER_ENTERED"
        for u in updates:
            first, n1, _, n2 = re.fullmatch(r"([A-Z])(\d+):([A-Z])(\d+)", u["range"]).groups()
            assert int(n2) - int(n1) + 1 == len(u["values"])
            for i, row in enumerate(u["values"]):
                for j, formula in enumerate(row):
                    self.formulas[(int(n1) + i, ord(first) - 64 + j)] = formula

    @property
    def index(self):
        return list(self.book.tabs.values()).index(self)

    def update_index(self, index):
        others = [(t, s) for t, s in self.book.tabs.items() if s is not self]
        others.insert(index, (self.title, self))
        self.book.tabs = dict(others)

    def batch_format(self, formats):
        for f in formats:
            c = f["format"]["backgroundColor"]
            colour = (c["red"], c["green"], c["blue"])
            col, first, _, last = re.fullmatch(r"([A-Z])(\d+)(:[A-Z](\d+))?", f["range"]).groups()
            for n in range(int(first), int(last or first) + 1):
                self.fills[(n, ord(col) - 65)] = colour

    def freeze(self, rows): pass
    def format(self, ranges, style): pass


class Book:
    def __init__(self, **tabs):
        self.tabs = {t: Sheet(t, v) for t, v in tabs.items()}

    def worksheet(self, title):
        if title not in self.tabs:
            raise gspread.WorksheetNotFound(title)
        return self.tabs[title]

    def add_worksheet(self, title, rows, cols):
        self.tabs[title] = Sheet(title, rows=rows, cols=cols)
        self.tabs[title].book = self
        return self.tabs[title]

    def rows(self, tab):
        return self.tabs[tab].get_all_values()[1:]

    def codes(self):
        return [r[1] for r in self.rows(VALID)]


def person(sno, pref="Yes", gender="Male", acc="Yes", days="T", name=None):
    return [str(sno), name or f"N{sno}", gender, acc, pref, "1"], days


def room(no, category="Both", bed=0, floor=0, gender="Male", venue_name="Grand Palace",
         venue="V1", place="Goa", days=None):
    return [place, venue, venue_name, no, gender, category, str(bed), str(floor)], days


@pytest.fixture
def run(tmp_path, monkeypatch, capsys):
    def go(reg=(), adh=(), rooms=(), book=None, nights=1, args=(), headers=None,
           extra=(), config=None):
        headers = headers or [f"{i + 1:02d}-Jan-2027" for i in range(nights)]

        def tab(head, items, default):
            flags = lambda days: ["TRUE" if c == "T" else "FALSE"
                                  for c in (days or default * nights).ljust(nights, "F")]
            return [["title"], []] + [head + list(extra) + headers] + [
                r + [""] * len(extra) + flags(days) for r, days in items]

        source = Book(**{"Registered": tab(PEOPLE, reg, "F"), "Adhoc": tab(PEOPLE, adh, "F"),
                         "Bed Capacity": tab(ROOMS, rooms, "T")})
        book = book or Book()
        cfg = json.loads(Path(__file__).with_name("tour_bed_allocator_config.json").read_text())
        cfg.update(input_spreadsheet_id="in", output_spreadsheet_id="out",
                   end_date=f"2027-01-{nights:02d}", service_account_file=__file__)
        cfg.update(config or {})
        path = tmp_path / "cfg.json"
        path.write_text(json.dumps(cfg))
        monkeypatch.setattr(m.Credentials, "from_service_account_file", lambda *a, **k: None)
        monkeypatch.setattr(m.gspread, "authorize", lambda c: type("C", (), {
            "open_by_key": lambda self, k: source if k == "in" else book})())
        monkeypatch.setattr(sys, "argv", ["x", "--config", str(path), *args])
        before = json.dumps([s.values for s in source.tabs.values()])
        m.main()
        assert before == json.dumps([s.values for s in source.tabs.values()])   # RQ-06
        return book
    return go


def places(book):
    """{(date, SNO): (room, bed type)}; unallocated is ('', '')."""
    return {(r[0], r[2]): (r[9], r[11]) for r in book.rows(ALLOC)}


D1, D2, D3 = "2027-01-01", "2027-01-02", "2027-01-03"


# --- Allocation rules -------------------------------------------------------

def test_rq10_rq11_cot_then_floor_with_note(run):
    b = run([person(1), person(2)], rooms=[room("101", bed=1, floor=1)])
    assert places(b) == {(D1, "1"): ("101", "Cot"), (D1, "2"): ("101", "Floor")}
    assert [r[12] for r in b.rows(ALLOC)] == ["", m.FLOOR_FALLBACK_NOTE]


def test_rq12_no_preference_prefers_floor_and_leaves_cots(run):
    b = run([person(1, "No"), person(2)], rooms=[room("101", bed=1, floor=1)])
    assert places(b) == {(D1, "1"): ("101", "Floor"), (D1, "2"): ("101", "Cot")}


def test_rq36_registered_first_and_numeric_sno(run):
    b = run([person(10), person(2)], [person(1)], [room("101", bed=1)])
    assert places(b) == {(D1, "2"): ("101", "Cot"), (D1, "10"): ("", ""), (D1, "1"): ("", "")}


def test_rq36_registered_no_preference_before_adhoc_cot_preference(run):
    b = run([person(1, "No")], [person(2)], [room("101", bed=1)])
    assert places(b)[(D1, "1")] == ("101", "Cot")


@pytest.mark.parametrize("dedicated,other", [("Registered", "Adhoc"), ("Adhoc", "Registered")])
def test_rq37_dedicated_rooms_before_both(run, dedicated, other):
    b = run([person(1), person(2)], [person(3), person(4)],
            [room("101", dedicated, bed=2), room("102", "Both", bed=3)])
    assert all(p[0] for p in places(b).values())


def test_rq37_no_preference_uses_own_cots_before_opening_both(run):
    b = run([person(1, "No")], [person(2, "No")],
            [room("101", "Registered", bed=1), room("102", "Both", floor=1)])
    assert places(b) == {(D1, "1"): ("101", "Cot"), (D1, "2"): ("102", "Floor")}


def test_rq37_registered_opens_smallest_sufficient_both(run):
    b = run([person(1)], [person(i) for i in (2, 3, 4)],
            [room("101", bed=3), room("102", bed=1)])
    assert all(p[0] for p in places(b).values())


def test_rq39_same_room_and_bed_each_night(run):
    b = run([person(1, days="TFF"), person(2, days="TTT"), person(3, days="FTT"),
             person(4, days="TTT")], rooms=[room(x, bed=1) for x in ("101", "102", "103")], nights=3)
    for sno in ("2", "3", "4"):
        assert len({(r[8], r[10]) for r in b.rows(ALLOC) if r[2] == sno}) == 1


def test_rq39_moving_beats_leaving_someone_out(run):
    # Night 1: Registered 1 overflows into the Both room. Night 2: the dedicated
    # room is free again, so 1 must move out to make space for Adhoc 9.
    b = run([person(1, days="TT"), person(2, days="TF")], [person(9, days="FT")],
            [room("101", "Registered", bed=1), room("102", "Both", bed=1)], nights=2)
    got = places(b)
    assert got[(D2, "9")][0] == "102" and got[(D2, "1")][0] == "101"


def test_rq39_newcomer_does_not_take_a_stayers_bed(run):
    b = run([person(1, days="FT"), person(5, days="TT")],
            rooms=[room("101", bed=1), room("102", bed=1)], nights=2)
    assert places(b)[(D1, "5")] == places(b)[(D2, "5")] == ("101", "Cot")


# --- Reruns and manual edits --------------------------------------------------

TWO = [room("101", bed=2), room("102", bed=2)]


def edit(book, row, **values):
    columns = {h.replace(" ", "_"): i for i, h in enumerate(m.ALLOCATION_HEADERS)}
    for name, value in values.items():
        book.tabs[ALLOC].values[row][columns[name]] = value


def test_rq19_manual_edit_kept_even_with_old_config_flag(run):
    off = {"preserve_existing_allocations": False}
    b = run([person(1)], rooms=TWO)
    assert places(b)[(D1, "1")][0] == "101"
    edit(b, 1, Room_No="102", Notes="moved")
    run([person(1), person(2)], rooms=TWO, book=b, config=off)
    row = b.rows(ALLOC)[0]
    assert row[9] == "102" and row[12] == "moved" and row[10] == "GP-10201"
    assert places(b)[(D1, "2")][0]
    run([person(1), person(2)], rooms=TWO, book=b, args=["--full-reallocate"])
    assert places(b)[(D1, "1")][0] == "101"


def test_rerun_changes_nothing(run):
    people = [person(i, "Yes" if i % 2 else "No", days="TTF" if i % 3 else "TTT") for i in range(1, 8)]
    rooms = [room("007", bed=2, floor=1), room("8", bed=1, floor=1)]
    b = run(people, rooms=rooms, nights=3)
    before = {t: s.get_all_values() for t, s in b.tabs.items()}
    run(people, rooms=rooms, nights=3, book=b)
    assert before == {t: s.get_all_values() for t, s in b.tabs.items()}


def test_leading_zero_rooms_not_overbooked(run):
    rooms = [room("007", bed=1)]
    b = run([person(1)], rooms=rooms)
    assert b.rows(ALLOC)[0][9] == "007"
    edit(b, 1, Room_No="7")            # as stored by v1.2.8
    run([person(1), person(2)], rooms=rooms, book=b)
    assert places(b) == {(D1, "1"): ("007", "Cot"), (D1, "2"): ("", "")}


def test_rq41_bed_numbers_unique(run):
    rooms = [room("101", bed=4), room("101", bed=1, venue_name="Green Park")]
    b = run([person(i) for i in (1, 2, 3)], rooms=rooms)
    del b.tabs[ALLOC].values[1]
    run([person(i) for i in range(1, 6)], rooms=rooms, book=b)
    beds = [r[10] for r in b.rows(ALLOC)]
    assert len(beds) == len(set(beds)) == 5 and "GP2-10101" in beds


def test_rq41_duplicate_bed_number_in_ledger_repaired(run):
    b = run([person(1), person(2)], rooms=TWO)
    edit(b, 2, Bed_No="GP-10101")
    run([person(1), person(2)], rooms=TWO, book=b)
    assert [r[10] for r in b.rows(ALLOC)] == ["GP-10101", "GP-10102"]


def test_rq33_placeholder_retried(run):
    b = run([person(1)], rooms=[room("101", bed=0)])
    assert b.rows(ALLOC)[0][6:] == [""] * 6 + [m.UNALLOCATED_NOTE]
    run([person(1)], rooms=[room("101", bed=1)], book=b)
    assert places(b) == {(D1, "1"): ("101", "Cot")}


def test_rq42_room_without_bed_type_is_kept(run):
    b = run([person(1)], rooms=TWO)
    edit(b, 1, Venue_Name="", Room_No="102", Bed_Type="")
    run([person(1)], rooms=TWO, book=b)
    assert places(b) == {(D1, "1"): ("102", "Cot")} and "EXISTING_BED_TYPE_SET" in b.codes()


@pytest.mark.parametrize("values,code", [
    ({"Room_No": "999"}, "EXISTING_UNKNOWN_ROOM"),
    ({"Room_No": "201"}, "EXISTING_GENDER_MISMATCH"),
    ({"Room_No": "301"}, "EXISTING_ROOM_UNAVAILABLE"),
    ({"Room_No": "401"}, "EXISTING_CATEGORY_MISMATCH"),
    ({"Room_No": "501"}, "EXISTING_COT_OVER_CAPACITY"),
    ({"Date": "banana"}, "EXISTING_BAD_DATE"),
    ({"SNO": "77"}, "PARTICIPANT_NOT_IN_SOURCE"),
])
def test_rq40_bad_manual_edits_reported(run, values, code):
    rooms = [room("101", bed=2), room("201", bed=2, gender="Female"),
             room("301", bed=2, days="F"), room("401", "Adhoc", bed=2), room("501", floor=2)]
    b = run([person(1)], rooms=rooms)
    edit(b, 1, **values)
    run([person(1)], rooms=rooms, book=b)
    assert code in b.codes()


def test_rq40_mixed_and_duplicate_reported(run):
    b = run([person(1)], [person(2)], TWO)
    edit(b, 2, Room_No=b.rows(ALLOC)[0][9])
    b.tabs[ALLOC].values.append(list(b.tabs[ALLOC].values[1]))
    run([person(1)], [person(2)], TWO, book=b)
    assert {"EXISTING_MIXED_CATEGORIES", "DUPLICATE_PARTICIPANT_DATE"} <= set(b.codes())


def test_rq43_failed_write_keeps_ledger(run):
    b = run([person(1)], rooms=TWO)
    before = b.rows(ALLOC)
    b.tabs[ALLOC].fail = True
    with pytest.raises(ConnectionError):
        run([person(1), person(2)], rooms=TWO, book=b)
    assert b.rows(ALLOC) == before


def test_large_output_grows_grid_and_shrinks_cleanly(run):
    rooms = [room("101", bed=250)]
    b = run([person(i, days="T" * 15) for i in range(1, 201)], rooms=rooms, nights=15)
    assert len(b.rows(ALLOC)) == 3000
    run([person(1, days="T")], rooms=rooms, nights=15, book=b, args=["--full-reallocate"])
    assert len(b.rows(ALLOC)) == 1


# --- Input checks --------------------------------------------------------------

def test_rq38_ineligible_rows_do_not_stop_run(run):
    b = run([person(1), person(2, "", "", acc="No"), person(3, "", acc="")], rooms=TWO)
    assert list(places(b)) == [(D1, "1")] and b.codes() == []


def test_eligible_errors_stop_run_and_leave_ledger(run):
    b = run([person(1)], rooms=TWO)
    before = b.rows(ALLOC)
    with pytest.raises(SystemExit):
        run([person(1, "maybe"), person(1)], rooms=TWO, book=b)
    assert b.rows(ALLOC) == before
    assert set(b.codes()) == {"INVALID_BED_PREFERENCE", "DUPLICATE_SNO"}


def test_unclear_flags_warned(run):
    b = run([person(1, acc="Yess")], rooms=TWO)
    assert b.codes() == ["INVALID_ACCOMMODATION"]


def test_rq47_dd_mmm_yyyy_header_accepted(run):
    b = run([person(1, days="FT")], rooms=TWO, nights=2, headers=["01-Jan-2027", "02-JAN-2027"])
    assert list(places(b)) == [(D2, "1")]


@pytest.mark.parametrize("header", ["2027-01-02", "1/2/2027", "02/01/2027", "2-Jan-2027", "02-Jan",
                                    "02-Jan-27", "2-Jan (Sat)", "02-January-2027", "02 Jan 2027",
                                    "02-Jan-2027 (Sat)", "02-Jan-2026", "32-Jan-2027"])
def test_rq47_other_header_formats_rejected(run, header):
    book = Book()
    with pytest.raises(SystemExit):
        run([person(1)], rooms=TWO, nights=2, headers=["01-Jan-2027", header], book=book)
    assert book.codes() == ["MISSING_PARTICIPANT_DATE_COLUMN"] * 2 + ["MISSING_CAPACITY_DATE_COLUMN"]
    assert all("02-Jan-2027" in r[6] and "dd-mmm-yyyy" in r[6] for r in book.rows(VALID))


def test_unrelated_duplicate_headers_allowed(run):
    assert run([person(1)], rooms=TWO, extra=["Remark", "Remark"]).codes() == []


def test_duplicate_date_column_stops(run):
    with pytest.raises(SystemExit):
        run([person(1)], rooms=TWO, nights=2, headers=["01-Jan-2027", "02-Jan-2027", "01-Jan-2027"])


# --- Summaries -------------------------------------------------------------------

def test_rq44_daily_summary(run):
    b = run([person(1), person(2)], [person(3), person(4)],
            [room("101", "Registered", bed=2), room("102", "Both", bed=1)])
    rows = {tuple(r[1:3]): r[3:13] for r in b.rows(DAILY)}
    assert [r[1:3] for r in b.rows(DAILY)] == [["Registered", "Male"], ["Registered", "Female"],
                                               ["Adhoc", "Male"], ["Adhoc", "Female"]]
    #        requested, allocated, unallocated, dedicated, shared, total, -ded, +ded, -all, +all
    assert rows[("Registered", "Male")] == ["2", "2", "0", "2", "0", "2", "0", "0", "0", "0"]
    assert rows[("Adhoc", "Male")] == ["2", "1", "1", "0", "1", "1", "2", "0", "1", "0"]


def red_cells(book):
    return {k for k, colour in book.tabs[DAILY].fills.items() if colour != (1, 1, 1)}


def test_rq49_positive_deficits_red_and_cleared_on_rerun(run):
    people = [person(1), person(2)], [person(3), person(4)]
    rooms = [room("101", "Registered", bed=2), room("102", "Both", bed=1)]
    b = run(*people, rooms)
    expected = {(n, c) for n, r in enumerate(b.rows(DAILY), 2)
                for c, h in enumerate(m.DAILY_SUMMARY_HEADERS) if "Deficit" in h and int(r[c]) > 0}
    # Row 4 is Adhoc Male: deficit 2 against dedicated and 1 after shared capacity.
    assert red_cells(b) == expected == {(4, 9), (4, 11)}
    run(*people, rooms + [room("103", "Adhoc", bed=2)], book=b)
    assert red_cells(b) == set()


def test_rq48_bed_allocation_is_first_tab(run):
    b = run([person(1)], rooms=[room("101", bed=1)])
    assert list(b.tabs)[0] == ALLOC and len(b.tabs) == 6
    b.tabs[VALID].update_index(0)
    run([person(1)], rooms=[room("101", bed=1)], book=b)
    assert list(b.tabs)[0] == ALLOC


def test_rq45_unallocated_nights_counted_once(run):
    b = run([person(1), person(2), person(3)],
            rooms=[room("101", "Adhoc", bed=1), room("102", "Adhoc", bed=1, place="Pune")])
    rows = b.rows(UNALLOC)
    assert {r[0]: r[5] for r in rows} == {"Goa": "1", "Pune": "1", "No feasible room found": "1"}


def test_rq45_gender_change_not_suggested_for_room_in_use(run):
    b = run([person(1, days="FT"), person(2, gender="Female", days="TF")],
            rooms=[room("101", bed=1, gender="Female")], nights=2)
    assert [r[0] for r in b.rows(UNALLOC)] == ["No feasible room found"]


# --- Randomised checks ------------------------------------------------------------

def random_case(rng, nights):
    def folk(first):
        return [person(first + i, rng.choice(["Yes", "No"]), rng.choice(["Male", "Male", "Female"]),
                       rng.choice(["Yes"] * 5 + ["No"]),
                       "".join(rng.choice("TTTF") for _ in range(nights)))
                for i in range(rng.randint(0, 9))]
    rooms = [room(f"{i:03d}", rng.choice(["Registered", "Adhoc", "Both", "Both"]),
                  rng.randint(0, 3), rng.randint(0, 3), rng.choice(["Male", "Male", "Female"]),
                  rng.choice(["Grand Palace", "Green Park"]), rng.choice(["V1", "V2"]),
                  rng.choice(["Goa", "Pune"]),
                  "".join(rng.choice("TTTTF") for _ in range(nights)))
             for i in range(rng.randint(1, 7))]
    return folk(1), folk(100), rooms


def check(book, reg, adh, rooms, nights):
    """Every rule that must hold for any output with no manual edits."""
    info = {r[3]: (r, days) for r, days in rooms}
    want = {(f"2027-01-{n + 1:02d}", p[0]) for p, days in reg + adh if p[3] == "Yes"
            for n in range(nights) if days[n] == "T"}
    rows = book.rows(ALLOC)
    assert Counter((r[0], r[2]) for r in rows) == Counter(want)
    used, cats, beds = Counter(), defaultdict(set), []
    for r in rows:
        if not r[9]:
            continue
        spec_, days = info[r[9]]
        assert spec_[4] == r[4] and spec_[5] in (r[5], "Both") and days[int(r[0][-2:]) - 1] == "T"
        used[(r[0], r[9], r[11])] += 1
        cats[(r[0], r[9])].add(r[5])
        beds.append((r[0], r[10]))
    assert len(beds) == len(set(beds))
    assert all(len(c) == 1 for c in cats.values())
    for (_, no, bed_type), count in used.items():
        assert count <= int(info[no][0][6 if bed_type == "Cot" else 7])
    order = [(r[0], r[1] == "Adhoc", int(r[2])) for r in rows]
    assert order == sorted(order)
    # Summary numbers agree with the ledger and with each other.
    missing = [r for r in rows if not r[9]]
    daily = book.rows(DAILY)
    for r in daily:
        mine = [x for x in rows if (x[0], x[5], x[4]) == tuple(r[:3])]
        assert int(r[3]) == len(mine) and int(r[4]) == sum(bool(x[9]) for x in mine)
        assert int(r[5]) == int(r[3]) - int(r[4]) == int(r[11])     # deficit = unallocated
    assert sum(int(r[5]) for r in daily) == len(missing)
    assert sum(int(r[5]) for r in book.rows(UNALLOC)) == len(missing)
    assert sum(c in ("NO_CAPACITY", "BED_AND_FLOOR_UNAVAILABLE") for c in book.codes()) == len(missing)


@pytest.mark.parametrize("seed", range(300))
def test_random_runs(run, seed):
    rng, nights = random.Random(seed), 4
    reg, adh, rooms = random_case(rng, nights)
    b = run(reg, adh, rooms, nights=nights)
    check(b, reg, adh, rooms, nights)
    # Delete some rows and rerun: the rest stay fixed and all rules still hold.
    ledger = b.tabs[ALLOC].values
    keep = [ledger[0]] + [r for r in ledger[1:] if rng.random() < 0.6]
    b.tabs[ALLOC].values = keep
    fixed = [r for r in b.rows(ALLOC) if r[9]]
    run(reg, adh, rooms, nights=nights, book=b)
    check(b, reg, adh, rooms, nights)
    assert all(r in b.rows(ALLOC) for r in fixed)


@pytest.mark.parametrize("block", range(10))
def test_plan_matches_exhaustive_search(block):
    """Compare with trying every subset of Both rooms Registered may open."""
    worse = 0
    for seed in range(block * 50, block * 50 + 50):
        rng = random.Random(seed)
        people = [{"participant_id": str(i), "sno": str(i), "category": rng.choice(m.CATEGORIES),
                   "bed_preference": rng.choice(["Yes", "No"])} for i in range(rng.randint(4, 16))]
        rooms = [{"key": ("v", str(i)), "venue_name": "v", "room_no": str(i),
                  "category": rng.choice(["Registered", "Adhoc", "Both", "Both", "Both"]),
                  "bed_capacity": rng.randint(0, 4), "floor_capacity": rng.randint(0, 4)}
                 for i in range(rng.randint(3, 8))]
        empty = {r["key"]: {"Cot": 0, "Floor": 0, "categories": set()} for r in rooms}
        both = [r["key"] for r in rooms if r["category"] == "Both"]
        got = m.plan_quality(people, m.best_plan(people, rooms, empty, {}), {})
        ideal = min(m.plan_quality(people, m.plan_allocation(
            people, rooms, empty, {}, "off", set(s))[0], {})
            for n in range(len(both) + 1) for s in itertools.combinations(both, n))
        assert got[:2] == ideal[:2]         # Registered is always optimal
        worse += got > ideal
    assert worse == 0


def test_plan_with_usual_rooms_is_near_exhaustive():
    """Keeping people in their rooms must not cost anyone a place."""
    misses = 0
    for seed in range(400):
        rng = random.Random(seed)
        people = [{"participant_id": str(i), "sno": str(i), "category": rng.choice(m.CATEGORIES),
                   "bed_preference": rng.choice(["Yes", "No"])} for i in range(rng.randint(4, 14))]
        rooms = [{"key": ("v", str(i)), "venue_name": "v", "room_no": str(i),
                  "category": rng.choice(["Registered", "Adhoc", "Both", "Both"]),
                  "bed_capacity": rng.randint(0, 4), "floor_capacity": rng.randint(0, 4)}
                 for i in range(rng.randint(3, 7))]
        empty = {r["key"]: {"Cot": 0, "Floor": 0, "categories": set()} for r in rooms}
        usual = {p["participant_id"]: (rng.choice(rooms)["key"], rng.choice(m.BED_TYPES), 1)
                 for p in people if rng.random() < 0.6}
        both = [r["key"] for r in rooms if r["category"] == "Both"]
        got = m.plan_quality(people, m.best_plan(people, rooms, empty, usual), usual)
        ideal = min(m.plan_quality(people, m.plan_allocation(
            people, rooms, empty, usual, "off", set(s))[0], usual)[:4]
            for n in range(len(both) + 1) for s in itertools.combinations(both, n))
        assert got[:2] == ideal[:2]
        misses += got[:4] > ideal
    assert misses == 0


# --- Formulas, recalculated by LibreOffice -------------------------------------------

@pytest.mark.skipif(not shutil.which("soffice"), reason="LibreOffice not installed")
def test_occupancy_formulas(run, tmp_path):
    openpyxl = pytest.importorskip("openpyxl")
    reg, adh = [person(i, "Yes" if i % 2 else "No", days="TT") for i in range(1, 6)], [person(9, days="TF")]
    rooms = [room("007", "Registered", 2, 1), room("7", "Both", 1, 2, venue="V2"),
             room("1-2", "Both", 1, 1, venue_name="Green Park", place=""),
             room("201", "Both", 1, 1, venue="V3", days="TF")]
    b = run(reg, adh, rooms, nights=2)
    # A manual edit made after the run must flow through the formulas.
    moved = next(i for i, r in enumerate(b.tabs[ALLOC].values) if r[2] == "9" or r[2] == 9)
    b.tabs[ALLOC].values[moved][8:12] = ["Grand Palace", "007", "", "Cot"]

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, sheet in b.tabs.items():
        ws = wb.create_sheet(title)
        for r in sheet.values:
            ws.append([None if v == "" else v for v in r])
        for (r, c), formula in sheet.formulas.items():
            ws.cell(r, c).value = re.sub(r"\$([A-Z])\$2:\$\1(?!\$)", r"$\1$2:$\1$500", formula)
    wb.save(tmp_path / "in.xlsx")
    subprocess.run(["soffice", f"-env:UserInstallation=file://{tmp_path}/lo", "--headless",
                    "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(tmp_path / "out"),
                    str(tmp_path / "in.xlsx")], check=True, capture_output=True, timeout=120)
    done = openpyxl.load_workbook(tmp_path / "out" / "in.xlsx", data_only=True)
    ledger = b.tabs[ALLOC].values[1:]
    occ = [r[:17] for r in done[ROOM_OCC].iter_rows(min_row=2, values_only=True) if r[0]]
    assert len(occ) == 7                                         # RQ-30: 201 is closed on day 2
    raw = b.tabs[ROOM_OCC].values[1:]
    for r, src in zip(occ, raw):
        here = [x for x in ledger if (x[0], x[8], x[9]) == (src[0], src[3], src[4])]
        cot, floor = (sum(x[11] == t for x in here) for t in ("Cot", "Floor"))
        assert r[10:16] == (cot, floor, cot + floor, r[8] - cot, r[9] - floor, r[8] + r[9] - cot - floor)
        assert (r[7] or "") == " + ".join(c for c in m.CATEGORIES if any(x[5] == c for x in here))
    # 1 and 3 already hold the two cots of 007, so the moved person exceeds it.
    bad = [r for r in occ if r[16] != "OK"]
    assert len(bad) == 1 and "EXCEEDED" in bad[0][16]
    venue = [r[:11] for r in done[VENUE_OCC].iter_rows(min_row=2, values_only=True) if r[0]]
    assert b.tabs[VENUE_OCC].values[0][6:] == [
        "Rooms Available", "Total Capacity", "Total Used", "Total Available", "Validation"]
    # Date, Place, Venue, Venue Name, Gender, Category -> rooms of that group.
    group = lambda r: tuple(x or "" for x in (r[0], r[1], r[2], r[3], r[5], r[6]))
    for v in venue:
        mine = [r for r in occ if group(r) == tuple(x or "" for x in v[:6])]
        assert v[6:10] == (len(mine), sum(r[8] + r[9] for r in mine),
                           sum(r[12] for r in mine), sum(r[15] for r in mine))
        assert (v[10] == "OK") == all(r[16] == "OK" for r in mine)
    assert sum(v[6] for v in venue) == len(occ)
    assert sum(v[10] != "OK" for v in venue) == 1
