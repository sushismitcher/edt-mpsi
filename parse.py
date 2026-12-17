"""Turn the university's weekly timetable spreadsheet ("semainier") into a list of classes.

The file is one tab per group. Each tab is a grid: row 3 names the days (Lundi..Vendredi,
each merged over 4 columns), row 4 gives each column's slot ("8:15-10:15"...), row 5
("Bâtiment-Salle") the room that slot usually uses, then one row per week with the
Monday's date in column A. A cell's own text overrides the defaults when it names a
room ("DS1 Phys. Gen\\n337-2") or a time ("TD Intro Prog 8h45-10h15"), and a cell merged
over several slots (exams) is one class.

Read with the standard library (zipfile + ElementTree) rather than openpyxl: an .xlsx is
a zip of XML, this needs three of those files, and the server process is resident 24/7
on 4 GB of RAM, so a new library would sit in memory for one small parse an hour.
"""

from __future__ import annotations

import io
import re
import zipfile
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from xml.etree import ElementTree as ET

NS = {
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}
DAYS = ["lundi", "mardi", "mercredi", "jeudi", "vendredi"]

# Cells that mark a day off rather than a class.
NOT_A_CLASS = re.compile(r"^\s*(vacances|férié|début s\d)\s*$", re.IGNORECASE)
CANCELLED = re.compile(r"^\s*annul[ée]", re.IGNORECASE)
# "8h45-10h15", "08H45-10h15", "9h30-11h30", "13h45-16h45", "14h-15h30"
TIME_RANGE = re.compile(r"(\d{1,2})\s*[hH:]\s*(\d{2})?\s*-\s*(\d{1,2})\s*[hH:]\s*(\d{2})?")
# "à 12h50": a start time only
TIME_AT = re.compile(r"\bà\s*(\d{1,2})\s*[hH]\s*(\d{2})?")
# "336-125", "333-H5", "336 - 303", "425C-Amphi Cartan", "336-Sous-sol", "Bât.407", "Salle 309"
ROOM = re.compile(r"(\b\d{3}[A-Z]?\s?-\s?\S.*|Bât\.?\s*\d{3}.*|\bSalle\s+\d+.*|^\s*\d{3}\s*$)")


@dataclass(frozen=True)
class Class:
    start: datetime   # naive, Paris local time
    end: datetime
    title: str
    room: str | None  # None when neither the cell nor the slot's header names one
    cancelled: bool

    @property
    def key(self) -> str:
        """Stable id for "this class at this time", used to send its reminder once."""
        return f"{self.start.isoformat(timespec='minutes')}|{self.title}"


class LayoutChanged(Exception):
    """The sheet no longer looks the way this parser expects; the message says where."""


def _col_index(ref: str) -> tuple[int, int]:
    """'K13' -> (column 11, row 13), both 1-based."""
    m = re.match(r"([A-Z]+)(\d+)", ref)
    col = 0
    for ch in m.group(1):
        col = col * 26 + ord(ch) - 64
    return col, int(m.group(2))


def _read_sheet(xlsx: bytes, sheet_name: str) -> tuple[dict, list]:
    """Returns ({(col, row): value}, [(first_col, first_row, last_col, last_row), ...])."""
    with zipfile.ZipFile(io.BytesIO(xlsx)) as z:
        shared = []
        if "xl/sharedStrings.xml" in z.namelist():
            for si in ET.fromstring(z.read("xl/sharedStrings.xml")).findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iter(f"{{{NS['m']}}}t")))
        wb = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        names = {s.get("name"): s.get(f"{{{NS['r']}}}id") for s in wb.find("m:sheets", NS)}
        if sheet_name not in names:
            raise LayoutChanged(f"no tab named {sheet_name!r}; tabs are {sorted(names)}")
        target = next(r.get("Target") for r in rels.findall("rel:Relationship", NS)
                      if r.get("Id") == names[sheet_name])
        sheet = ET.fromstring(z.read("xl/" + target.lstrip("/").removeprefix("xl/")))

    cells = {}
    for c in sheet.iter(f"{{{NS['m']}}}c"):
        kind, v = c.get("t"), c.find("m:v", NS)
        if kind == "s":
            value = shared[int(v.text)]
        elif kind == "inlineStr":
            value = "".join(t.text or "" for t in c.iter(f"{{{NS['m']}}}t"))
        elif v is None or v.text is None:
            continue
        elif kind in ("str", "e"):
            value = v.text
        else:
            value = float(v.text)  # formulas like =A6+7 keep their last computed value here
        cells[_col_index(c.get("r"))] = value

    merges = []
    for mc in sheet.iter(f"{{{NS['m']}}}mergeCell"):
        a, b = mc.get("ref").split(":")
        merges.append((*_col_index(a), *_col_index(b)))
    return cells, merges


def _hm(h: str, m: str | None) -> time:
    return time(int(h), int(m or 0))


def _slot_times(text: str) -> tuple[time, time]:
    m = TIME_RANGE.search(text)
    if not m:
        raise LayoutChanged(f"slot header {text!r} isn't a time range")
    return _hm(m.group(1), m.group(2)), _hm(m.group(3), m.group(4))


def _clean(s: str) -> str:
    return re.sub(r"\s+", " ", s.replace("\xa0", " ")).strip()


def parse_cell(text: str) -> tuple[str, str | None, time | None, time | None]:
    """Split one cell into (title, room, start, end). room/start/end are None when the
    cell doesn't say, meaning the slot's defaults apply."""
    start = end = None
    if m := TIME_RANGE.search(text):
        start, end = _hm(m.group(1), m.group(2)), _hm(m.group(3), m.group(4))
        text = text[:m.start()] + text[m.end():]
    elif m := TIME_AT.search(text):
        start = _hm(m.group(1), m.group(2))
        text = text[:m.start()] + text[m.end():]

    title_lines, room_lines = [], []
    for line in text.split("\n"):
        if room_lines and line.strip().lower().startswith("et "):
            room_lines.append(line)  # "337-2\net 336-H6": a second room for the same exam
        elif room_lines and re.fullmatch(r"\s*\d{3}[A-Z]?\s?-\s?\S+\s*", line):
            room_lines.append("et " + line)  # "337-2\n337-3": rooms one per line
        elif not room_lines and (m := ROOM.search(line)):
            title_lines.append(line[:m.start()])
            room_lines.append(m.group(0))
        else:
            title_lines.append(line)
    room = _clean(" ".join(room_lines)) or None
    if room:
        room = re.sub(r"^(\d{3}[A-Z]?) ?- ?", r"\1-", room)  # "336 - 303" -> "336-303"
    return _clean(" ".join(title_lines)), room, start, end


def parse(xlsx: bytes, sheet_name: str) -> list[Class]:
    cells, merges = _read_sheet(xlsx, sheet_name)

    room_row = next((r for (c, r), v in cells.items()
                     if c == 1 and isinstance(v, str) and v.startswith("Bâtiment")), None)
    if room_row is None:
        raise LayoutChanged("no 'Bâtiment-Salle' row in column A")
    slot_row, day_row = room_row - 1, room_row - 2

    # Each slot column -> (weekday 0-4, slot start, slot end, default room)
    slots = {}
    day = None
    for col in range(3, 3 + 5 * 4):
        if isinstance(label := cells.get((col, day_row)), str):
            day = DAYS.index(label.strip().lower()) if label.strip().lower() in DAYS else None
        header = cells.get((col, slot_row))
        if day is None or not isinstance(header, str):
            raise LayoutChanged(f"column {col}: expected a day and a slot time in rows {day_row}-{slot_row}")
        default_room = cells.get((col, room_row))
        slots[col] = (day, *_slot_times(header), _clean(default_room) if isinstance(default_room, str) else None)

    # Top-left cell of each merge -> last column it covers. The other cells of a merge are
    # hidden in Excel but can still hold old text (Férié on 11 Nov hides a stale "Amphi
    # Calculus DD"), so they're skipped, not read.
    def _spans_days(c1, c2):
        return c1 in slots and c2 in slots and slots[c1][0] != slots[c2][0]

    merge_end = {(c1, r1): c2 for c1, r1, c2, r2 in merges}
    # A merge spanning several days is a banner ("Début S2", "VACANCES"): it doesn't hide
    # the cells under it, which can be real classes (an exam on the Friday of "Début S2").
    hidden = {(c, r) for c1, r1, c2, r2 in merges if not _spans_days(c1, c2)
              for c in range(c1, c2 + 1) for r in range(r1, r2 + 1)} - set(merge_end)

    classes = []
    week_rows = sorted(r for (c, r), v in cells.items() if c == 1 and r > room_row and isinstance(v, float))
    for row in week_rows:
        monday = date(1899, 12, 30) + timedelta(days=int(cells[(1, row)]))  # Excel's day 0
        for col, (weekday, slot_start, _, default_room) in slots.items():
            text = cells.get((col, row))
            if (col, row) in hidden or not isinstance(text, str) or not text.strip() or NOT_A_CLASS.match(text):
                continue
            last_col = min(merge_end.get((col, row), col), max(slots))
            if slots[last_col][0] != weekday:
                last_col = col  # a merge spanning several days is a banner, not one long class
            title, room, start, end = parse_cell(text)
            day_date = monday + timedelta(days=weekday)
            classes.append(Class(
                start=datetime.combine(day_date, start or slot_start),
                end=datetime.combine(day_date, end or slots[last_col][2]),
                title=title,
                room=room or default_room,
                cancelled=bool(CANCELLED.match(text)),
            ))
    return sorted(classes, key=lambda k: k.start)
