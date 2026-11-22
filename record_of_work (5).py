"""
Record of Work Generator
========================
Creates Record of Work sheets (Word) for every class and subject you teach,
every term, every year.

THE ORDER OF WORK
  Step 1  TERM DATES      You give the AI the school's term dates; it returns
                          a small CSV. The program learns the holidays from it.
  Step 2  TIMETABLE       You give the AI your timetable (any layout, even a
                          photo); it returns a plain CSV of your lessons. The
                          program shows what it found so you can check it.
                          (You can also type your classes in by hand.)
  Step 3  SCHEME OF WORK  The program now knows EXACTLY how many lessons each
                          class has in each term, so it writes one ready-made
                          AI prompt per class per term. The prompt contains the
                          exact list of lesson slots, so the AI knows where to
                          stop. You upload your scheme of work with the prompt.
  Step 4  SHEETS          Save the AI's CSV replies in the 'lessons' folder and
                          run the program again. It checks that nothing is
                          missing and builds the Word documents.

Requires:  python -m pip install python-docx
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import random
import re
import shutil
import sys
from dataclasses import dataclass, field
from datetime import date, datetime, timedelta
from pathlib import Path

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.shared import Cm, Pt

# --------------------------------------------------------------------------
# 1. CONFIGURATION
# --------------------------------------------------------------------------

BASE_DIR = Path(__file__).resolve().parent
INPUT_DIR = BASE_DIR / "input"
LESSONS_DIR = INPUT_DIR / "lessons"          # AI replies (one CSV per class/term)
PROMPTS_DIR = BASE_DIR / "ai_prompts"        # prompts the program writes for you
TERMS_FILE = INPUT_DIR / "term_dates.csv"
TIMETABLE_FILE = INPUT_DIR / "timetable.csv"
BLOCKS_FILE = INPUT_DIR / "blocked_days.csv"      # optional: absence, events, trips
SETTINGS_FILE = INPUT_DIR / "settings.json"
DEFAULT_OUTPUT_DIR = Path.home() / "Documents" / "Records of Work"

DEFAULT_INTRO = (
    "This important document should be completed by each faculty member, and "
    "acts as practical evidence that the Scheme of Work is being covered and "
    "the syllabus is being delivered."
)

DAY_NAMES = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
DAY_LOOKUP: dict[str, int] = {}
for _i, _name in enumerate(DAY_NAMES):
    DAY_LOOKUP[_name.lower()] = _i
    DAY_LOOKUP[_name[:3].lower()] = _i
    DAY_LOOKUP[_name[:2].lower()] = _i   # Mo, Tu, We, Th, Fr
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"]
DATE_FORMATS = ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d %B %Y")

# Teacher Comments: the teacher picks well / average / struggling per class and
# these are spread over the lessons. Edit them in input/settings.json.
DEFAULT_COMMENTS = {
    "well": [
        "Class was active and engaged.",
        "Good understanding shown.",
        "Learners grasped the concept quickly.",
        "Excellent participation throughout.",
        "Learning was consolidated well.",
        "Learners answered questions confidently.",
        "Objectives were fully achieved.",
        "Strong class discussion and good questions.",
        "Work was completed accurately and on time.",
        "Learners applied the concept well to new examples.",
    ],
    "average": [
        "Most learners followed the lesson well.",
        "Fair understanding shown; some practice still needed.",
        "Objectives were mostly achieved.",
        "Class participation was satisfactory.",
        "Some learners need further practice.",
        "Concept understood by the majority.",
        "Steady progress observed.",
        "Revision of key points will help consolidate learning.",
        "Work completed with a few errors.",
        "Class progressing at the expected pace.",
    ],
    "struggling": [
        "Learners found the concept challenging.",
        "Concept will be revisited in the next lesson.",
        "Many learners need extra support.",
        "Further practice and reinforcement required.",
        "Participation was low; more guidance needed.",
        "Objectives were only partly achieved.",
        "Learners need more time on this topic.",
        "Re-teaching planned using simpler examples.",
        "Common misconceptions identified and addressed.",
        "Remedial activities to be given.",
    ],
}
PERFORMANCE_MENU = {"1": "well", "2": "average", "3": "struggling", "4": None}


class InputError(Exception):
    """A problem in one of the input files, explained for a non-programmer."""


# --------------------------------------------------------------------------
# 2. TEXT SHOWN TO THE USER, AND THE AI PROMPTS
# --------------------------------------------------------------------------

WELCOME = """
==============================================================
  RECORD OF WORK GENERATOR
==============================================================
This program creates your Record of Work sheets for every class and
subject you teach. Use it again every year.

HOW IT WORKS
  Step 1  Term dates.   Upload the school's term dates to an AI together
          with the prompt  '1 - Term dates.txt'.
          Save the reply as:   input\\term_dates.csv
  Step 2  Timetable.    Upload your timetable (a photo, PDF, Word or Excel
          file, in any layout) to an AI together with the prompt
          '2 - Timetable.txt'.
          Save the reply as:   input\\timetable.csv
  Step 3  Run this program again. It shows the classes and lessons it found
          so you can check them, and works out how many lessons each class
          has in each term (holidays left out).
  Step 4  The program then writes one prompt for each class and term. Upload
          your scheme of work to the AI together with each prompt.
          Save each reply in:   input\\lessons
  Step 5  Run the program again. Your Word documents are created.

OPTIONAL  Days with no lessons for you (absence, school events, trips):
          run   python record_of_work.py --block   to add them.

Both first prompts are in the folder:  {prompts_dir}
"""

TERM_DATES_PROMPT = """\
I am attaching the school's term dates. Convert them into a CSV with exactly
these columns, in this order:

Term,Start_Date,End_Date,Breaks

Rules:
- One row for each term in the document (normally Term 1, Term 2 and Term 3).
  Stop after the last term. Add nothing else.
- Start_Date and End_Date are the first and last day of lessons, written
  YYYY-MM-DD.
- Breaks: every day or period INSIDE that term when there are no lessons
  (half-term, public holidays, exam weeks, closing days). Separate entries with
  a semicolon. A period is written "YYYY-MM-DD to YYYY-MM-DD"; a single day is
  just "YYYY-MM-DD". Write "none" if there are no breaks.
- Use only information found in my document. If anything is unclear, tell me
  after the CSV.
- Output ONLY the CSV in a single code block, with the header row first.

Example:
Term,Start_Date,End_Date,Breaks
Term 1,2026-09-07,2026-12-11,2026-10-26 to 2026-10-30; 2026-10-20
Term 2,2027-01-11,2027-04-02,none

Always read the AI's CSV before saving it. This program checks the file but
you know your school's calendar best.
"""


def build_timetable_prompt(teacher: str) -> str:
    """The prompt that turns ANY timetable (photo, PDF, Word, Excel) into a CSV."""
    return f"""\
I am attaching a school timetable. It may be a photo (possibly sideways or
upside down), a PDF, a Word file or an Excel file, and it can be laid out in
any way. Extract the lessons taught by ONE teacher and give me a CSV.

TEACHER: {teacher}
The timetable may write the name differently: surname first, capital letters,
initials or a staff code. If it is a whole-school timetable with many
teachers, take ONLY this teacher's lessons. If it is this teacher's own
timetable, take every lesson on it.

Give me a CSV with exactly these columns, in this order:

Day,Period,Start,End,Year,Subject

RULES
1. One row per lesson period. Each period in which a class is taught is its
   own row. A double lesson is two rows (two consecutive periods).
2. Day: the full English name (Monday, Tuesday, ...). Timetables may print the
   days as Mo/Tu/We/Th/Fr, and may put days across the top or down the side.
   Look at the layout carefully before reading any cell. If the picture is
   sideways, turn it in your mind first.
3. Period: exactly as printed (1, 2, P3, Period 4, ...). If the timetable shows
   only times and no period numbers, put the start time here.
4. Start and End: the times printed for that period, written HH:MM (24-hour).
   Leave them blank if the timetable gives no times.
5. Year: the class or year group, written like "Year 9", "Grade 7", "Form 2" or
   "Class 6A", using the school's own word. Repair text that was broken across
   lines, for example "GRA DE 7" becomes "Grade 7".
6. Subject: EXACTLY as printed in the timetable, letter for letter, including
   abbreviations, slashes and any second line of the cell (for example
   "ENG LIT/LANG"). Do not shorten, expand, translate or rename it.
7. Leave out breaks, lunch, assembly, registration, free periods and empty
   cells. Only include a period if a class is named in it.
8. Do not guess. If a cell is hard to read, leave that lesson out and list it
   in the "Not sure about" line described below.
9. If the timetable has more than one week (for example Week A and Week B), give
   me only the first week and say so in the "Not sure about" line.
10. Put quotation marks around any value that contains a comma.
11. Output ONLY the CSV, in one code block, with the header row first. After
    the code block you MUST add these two short lines:
      Check: the number of lessons you found on each day, for example
             "Monday 5, Tuesday 4, Wednesday 3, Thursday 4, Friday 4".
      Not sure about: anything unclear, or "nothing".

Example of one row:
Monday,1,08:00,08:50,Grade 7,Mathematics
"""


def build_scheme_prompt(plan: "Plan", slot_numbers: list[int], continuation: bool) -> str:
    """The prompt for one class and one term, listing the exact lesson slots."""
    total = len(plan.dates)
    count = len(slot_numbers)
    first, last = slot_numbers[0], slot_numbers[-1]
    slot_lines = "\n".join(f"{i}. {fmt_date(plan.dates[i - 1])}" for i in slot_numbers)
    example = (
        f'{plan.year},{plan.subject},{plan.term.name},{first},'
        f'{fmt_date(plan.dates[first - 1])},<topic>,<what is taught in this lesson>'
    )
    if continuation:
        intro = (
            f"Your previous CSV for {plan.year} {plan.subject} ({plan.term.name}) stopped "
            f"early. Continue in the same way with ONLY the missing lesson slots "
            f"listed below. Do not repeat slots you already gave."
        )
        slot_title = f"MISSING SLOTS ({count} of the {total} lesson slots in {plan.term.name}):"
    else:
        intro = (
            f"I am attaching my scheme of work for {plan.year} {plan.subject}. Spread its "
            f"content over the lesson slots listed below for {plan.term.name}."
        )
        slot_title = (
            f"THE LESSON SLOTS: {plan.term.name} has exactly {total} lessons for this class "
            f"(holidays and blocked days are already left out):"
        )
    if plan.term_index == 0:
        where = ("Begin at the start of the scheme of work (or its Term 1 section if it "
                 "is divided by term).")
    else:
        where = (f"Use the {plan.term.name} section if the scheme of work is divided by "
                 f"term. Otherwise carry on from the topic after the last one used in the "
                 f"earlier term. (Keep all terms of this class in the same chat.)")
    return f"""\
{intro}

{slot_title}
{slot_lines}

Give me a CSV with exactly these columns, in this order:

Year,Subject,Term,Slot,Date,Topic,Details

RULES
1. Output exactly {count} data row(s): one for each slot listed above, from
   Slot {first} to Slot {last}, in order. STOP after Slot {last}. Do not add
   rows after it. Do not skip any slot.
2. Copy Year, Subject, Term, Slot and Date exactly as given. Year = "{plan.year}",
   Subject = "{plan.subject}", Term = "{plan.term.name}".
3. Follow the order of the scheme of work. {where}
4. Topic = the topic name. Details = what is taught in that lesson, in one
   sentence.
5. A topic that needs several lessons takes several consecutive slots. Give
   each of those lessons its own specific Details.
6. If the scheme has less content than there are slots, use the spare slots for
   "Revision and Consolidation: <topic>", practice or assessment.
7. If the scheme has more content than slots, fit what you can in order. Do
   not squash topics together and do not invent lessons.
8. Use only content from my scheme of work. Do not invent topics.
9. Put quotation marks around any value that contains a comma.
10. Output ONLY the CSV, in one code block, with the header row first. If part
    of the scheme did not fit, add ONE line after the code block starting with
    "Not covered:" and name it.

Example of one row:
{example}
"""


# --------------------------------------------------------------------------
# 3. SMALL HELPERS
# --------------------------------------------------------------------------

def norm(text: str) -> str:
    return re.sub(r"\s+", " ", text or "").strip().casefold()


def parse_date(text: str, context: str) -> date:
    text = (text or "").strip()
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise InputError(f"{context}: '{text}' is not a valid date (use YYYY-MM-DD).")


def fmt_date(d: date) -> str:
    """Mon 14 Sep 2026 (always English, whatever the PC's language)."""
    return f"{DAY_NAMES[d.weekday()][:3]} {d.day} {MONTHS[d.month - 1]} {d.year}"


def safe_name(text: str) -> str:
    return re.sub(r'[<>:"/\\|?*]', "", text).strip(" .")


def ranges(numbers: list[int]) -> str:
    """[1,2,3,7,9,10] -> '1-3, 7, 9-10'"""
    out, start, prev = [], None, None
    for n in sorted(numbers):
        if start is None:
            start = prev = n
        elif n == prev + 1:
            prev = n
        else:
            out.append(f"{start}-{prev}" if prev > start else str(start))
            start = prev = n
    if start is not None:
        out.append(f"{start}-{prev}" if prev > start else str(start))
    return ", ".join(out)


def ask(prompt: str, default: str | None = None) -> str:
    while True:
        suffix = f" [{default}]" if default else ""
        answer = input(f"{prompt}{suffix}: ").strip()
        if answer:
            return answer
        if default:
            return default


def yes_no(prompt: str, default: bool = True) -> bool:
    hint = "Y/n" if default else "y/N"
    answer = input(f"{prompt} [{hint}]: ").strip().lower()
    return default if not answer else answer.startswith("y")


def read_csv(path: Path, required: list[str]) -> list[dict[str, str]]:
    try:
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            if not reader.fieldnames:
                raise InputError(f"{path.name} is empty.")
            reader.fieldnames = [norm(h).replace(" ", "_") for h in reader.fieldnames]
            missing = [c for c in required if c not in reader.fieldnames]
            if missing:
                raise InputError(
                    f"{path.name} is missing column(s): {', '.join(missing)}. "
                    f"Columns found: {', '.join(reader.fieldnames)}."
                )
            rows = []
            for row in reader:
                clean = {k: (v or "").strip() for k, v in row.items() if k}
                if any(clean.values()):
                    rows.append(clean)
            return rows
    except UnicodeDecodeError:
        raise InputError(f"{path.name} is not saved as UTF-8 text. Save it as 'CSV UTF-8'.")


# --------------------------------------------------------------------------
# 4. STEP 1 - TERM DATES AND HOLIDAYS
# --------------------------------------------------------------------------

@dataclass
class Term:
    name: str
    start: date
    end: date
    skip: set[date] = field(default_factory=set)   # holidays inside the term


def parse_breaks(text: str, term_name: str) -> set[date]:
    skip: set[date] = set()
    for part in re.split(r"[;\n]", text or ""):
        part = part.strip()
        if not part or norm(part) in {"none", "n/a", "-"}:
            continue
        ctx = f"{term_name} breaks"
        pieces = re.split(r"\s+to\s+", part, flags=re.IGNORECASE)
        if len(pieces) == 1:
            skip.add(parse_date(pieces[0], ctx))
        elif len(pieces) == 2:
            b_start, b_end = parse_date(pieces[0], ctx), parse_date(pieces[1], ctx)
            if b_end < b_start:
                raise InputError(f"{ctx}: '{part}' ends before it starts.")
            d = b_start
            while d <= b_end:
                skip.add(d)
                d += timedelta(days=1)
        else:
            raise InputError(f"{ctx}: cannot read '{part}'. Use 'YYYY-MM-DD to YYYY-MM-DD'.")
    return skip


def load_terms() -> list[Term]:
    terms: list[Term] = []
    seen: set[str] = set()
    for row in read_csv(TERMS_FILE, ["term", "start_date", "end_date"]):
        name = row["term"]
        if norm(name) in seen:
            raise InputError(f"term_dates.csv lists '{name}' twice.")
        seen.add(norm(name))
        start = parse_date(row["start_date"], f"{name} start date")
        end = parse_date(row["end_date"], f"{name} end date")
        if end < start:
            raise InputError(f"{name}: the end date is before the start date.")
        terms.append(Term(name, start, end, parse_breaks(row.get("breaks", ""), name)))
    if not terms:
        raise InputError("term_dates.csv has no terms in it.")
    return terms


# --------------------------------------------------------------------------
# 4b. OPTIONAL - BLOCKED DAYS (absence, school events, trips)
# --------------------------------------------------------------------------

@dataclass
class Block:
    """Days with no lessons, for every class or only for the classes named."""
    dates: set[date]
    reason: str
    classes: list[str]                    # empty = every class

    def applies_to(self, year: str, subject: str) -> bool:
        if not self.classes:
            return True
        names = {norm(year), norm(subject), norm(f"{year} {subject}"), norm(f"{year} - {subject}")}
        return any(norm(c) in names for c in self.classes)


def split_classes(text: str) -> list[str]:
    return [c.strip() for c in (text or "").split(";") if c.strip()]


def load_blocks() -> tuple[list[Block], list[str]]:
    """Reads the optional input/blocked_days.csv. No file means nothing is blocked."""
    if not BLOCKS_FILE.exists():
        return [], []
    blocks: list[Block] = []
    notes: list[str] = []
    for n, row in enumerate(read_csv(BLOCKS_FILE, ["date"]), start=2):
        try:
            dates = parse_breaks(row["date"], "blocked_days.csv")
        except InputError:
            notes.append(f"blocked_days.csv line {n}: '{row['date']}' is not a valid date or period "
                         f"(use YYYY-MM-DD, or YYYY-MM-DD to YYYY-MM-DD). That entry was ignored.")
            continue
        if not dates:
            notes.append(f"blocked_days.csv line {n}: no date given. That entry was ignored.")
            continue
        blocks.append(Block(dates, row.get("reason") or "Blocked",
                            split_classes(row.get("class") or row.get("classes", ""))))
    return blocks, notes


def save_blocks(rows: list[dict[str, str]]) -> None:
    with open(BLOCKS_FILE, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=["Date", "Reason", "Class"])
        writer.writeheader()
        for r in rows:
            writer.writerow({"Date": r.get("date", ""), "Reason": r.get("reason", ""),
                             "Class": r.get("class") or r.get("classes", "")})


def block_menu() -> None:
    """python record_of_work.py --block : add or remove blocked days."""
    INPUT_DIR.mkdir(parents=True, exist_ok=True)
    rows = read_csv(BLOCKS_FILE, ["date"]) if BLOCKS_FILE.exists() else []
    known = load_settings().get("classes", [])
    print("\nBLOCKED DAYS - days with no lessons for you (absence, school events, trips).")
    print("Lessons move to the next available date, just as they would in real life.")
    while True:
        if rows:
            print("\nBlocked at the moment:")
            for i, r in enumerate(rows, start=1):
                who = r.get("class") or r.get("classes") or "all classes"
                print(f"  {i}. {r['date']}  -  {r.get('reason') or 'Blocked'}  ({who})")
        else:
            print("\nNothing is blocked yet.")
        print("\n  1. Add a blocked day or period of days")
        print("  2. Remove one")
        print("  3. Finished")
        choice = input("Choose 1-3: ").strip()
        if choice == "1":
            while True:
                text = ask("Date or period (e.g. 2026-10-14   or   2026-10-14 to 2026-10-16)")
                try:
                    parse_breaks(text, "Blocked day")
                    break
                except InputError as e:
                    print(f"  {e}")
            reason = ask("Reason (e.g. Sports Day, Absent, Trip)", default="Blocked")
            if known:
                print("  Your classes: " + "; ".join(f"{c['year']} - {c['subject']}" for c in known))
            while True:
                who = input("Which classes? Press Enter for ALL, or type e.g. Year 10 "
                            "(separate several with ;): ").strip()
                bad = [c for c in split_classes(who) if known and not any(
                    Block(set(), "", [c]).applies_to(k["year"], k["subject"]) for k in known)]
                if not bad:
                    break
                print(f"  '{bad[0]}' does not match any of your classes. Use the same words as above.")
            rows.append({"date": text, "reason": reason, "class": who})
            save_blocks(rows)
        elif choice == "2":
            if not rows:
                print("  Nothing to remove.")
                continue
            number = input("Number to remove: ").strip()
            if number.isdigit() and 1 <= int(number) <= len(rows):
                rows.pop(int(number) - 1)
                save_blocks(rows)
            else:
                print("  Please type a number from the list.")
        elif choice == "3":
            break
        else:
            print("  Please type 1, 2 or 3.")
    print(f"\nSaved in: {BLOCKS_FILE}")
    print("Run the program again to apply it.")


# --------------------------------------------------------------------------
# 5. SETTINGS AND STEP 2 - CLASSES AND TIMETABLE
# --------------------------------------------------------------------------

def parse_days(text: str) -> dict[int, int]:
    """'Mon, Wed*2' -> {0: 1, 2: 2}  (a double lesson is written *2)."""
    days: dict[int, int] = {}
    for token in text.split(","):
        token = token.strip()
        if not token:
            continue
        m = re.fullmatch(r"([A-Za-z]+)\s*(?:[*xX]\s*(\d))?", token)
        if not m or m.group(1).lower() not in DAY_LOOKUP:
            raise ValueError(f"'{token}' is not a day of the week")
        days[DAY_LOOKUP[m.group(1).lower()]] = int(m.group(2) or 1)
    if not days:
        raise ValueError("no days entered")
    return days


def ask_days(label: str) -> str:
    while True:
        text = ask(f"  Which days do you teach {label}? (e.g. Mon, Wed  or  Tue*2 for a double)")
        try:
            parse_days(text)
            return text
        except ValueError as e:
            print(f"    Sorry, {e}. Please try again.")


def load_settings() -> dict:
    if SETTINGS_FILE.exists():
        try:
            return json.loads(SETTINGS_FILE.read_text(encoding="utf-8"))
        except json.JSONDecodeError:
            print("  [WARNING] settings.json was damaged; starting fresh.")
    return {}


def save_settings(settings: dict) -> None:
    SETTINGS_FILE.write_text(json.dumps(settings, indent=2, ensure_ascii=False), encoding="utf-8")


def setup_profile(settings: dict) -> None:
    if not settings.get("teacher"):
        settings["teacher"] = ask("Your name as it should appear (e.g. Apeli Nifa)")
    if not settings.get("school"):
        settings["school"] = ask("School name (e.g. The Coast Academy)")
    settings.setdefault("heading", f"{settings['school']} Record of Work Sheet".upper())
    settings.setdefault("intro", DEFAULT_INTRO)
    settings.setdefault("output_dir", str(DEFAULT_OUTPUT_DIR))
    settings.setdefault("comments", DEFAULT_COMMENTS)
    settings.setdefault("classes", [])


@dataclass
class TimetableClass:
    """One class and subject exactly as the AI read it from the timetable."""
    year: str
    raw_subject: str                                   # as printed, e.g. COMP SCIE/SOC
    slots: list[tuple[int, str]] = field(default_factory=list)   # (weekday, period)
    times: dict[tuple[int, str], str] = field(default_factory=dict)   # (weekday, period) -> "08:00-08:50"

    @property
    def key(self) -> str:
        return f"{self.year} | {self.raw_subject}"


def natural_key(text: str) -> list:
    """Sorts 'Year 9' before 'Year 10'."""
    return [int(t) if t.isdigit() else t.lower() for t in re.split(r"(\d+)", text)]


def day_number(text: str) -> int | None:
    """Monday=0 ... accepts Monday, Mon, Mo, Thur, Tues, ..."""
    t = re.sub(r"[^a-z]", "", (text or "").lower())
    if t in DAY_LOOKUP:
        return DAY_LOOKUP[t]
    if len(t) >= 2:
        for i, name in enumerate(DAY_NAMES):
            if name.lower().startswith(t):
                return i
    return None


def load_timetable() -> tuple[list[TimetableClass], list[str]]:
    """Reads input/timetable.csv (made by the AI) into classes with their lessons."""
    rows = read_csv(TIMETABLE_FILE, ["day", "period", "year", "subject"])
    notes: list[str] = []
    groups: dict[tuple[str, str], TimetableClass] = {}
    seen: set[tuple] = set()
    for n, row in enumerate(rows, start=2):
        wd = day_number(row["day"])
        if wd is None:
            notes.append(f"timetable.csv line {n}: '{row['day']}' is not a day of the week. "
                         f"That lesson was skipped.")
            continue
        year = re.sub(r"\s+", " ", row["year"]).strip()
        subject = re.sub(r"\s+", " ", row["subject"]).strip()
        if not year or not subject:
            notes.append(f"timetable.csv line {n}: the class or subject is empty. "
                         f"That lesson was skipped.")
            continue
        key = (norm(year), norm(subject))
        if norm(row["period"]):                      # ignore exact repeats of a period
            ident = (wd, norm(row["period"]), key)
            if ident in seen:
                continue
            seen.add(ident)
        cls = groups.setdefault(key, TimetableClass(year, subject))
        cls.slots.append((wd, row["period"]))
        start, end = row.get("start", ""), row.get("end", "")
        if start or end:
            cls.times[(wd, row["period"])] = f"{start}-{end}".strip("-")
    items = sorted(groups.values(), key=lambda c: (natural_key(c.year), natural_key(c.raw_subject)))
    return items, notes


def days_text(counts: dict[int, int]) -> str:
    return ", ".join(DAY_NAMES[d][:3] + (f"*{c}" if c > 1 else "") for d, c in sorted(counts.items()))


def build_classes(items: list[TimetableClass], names: dict[str, str], excluded: list[str]) -> list[dict]:
    """Turns timetable lessons into classes with teaching days (Mon, Wed*2 ...)."""
    merged: dict[tuple[str, str], dict[int, int]] = {}
    for c in items:
        if c.key in excluded:
            continue
        subject = names.get(c.raw_subject, c.raw_subject)
        counts = merged.setdefault((c.year, subject), {})
        for wd, _period in c.slots:
            counts[wd] = counts.get(wd, 0) + 1
    return [{"year": y, "subject": s, "days": days_text(counts)} for (y, s), counts in merged.items()]


def show_week(items: list[TimetableClass], excluded: list[str]) -> None:
    """The week day by day, worded like the paper timetable, so mistakes are easy to spot."""
    week: dict[int, list[tuple[str, str, str]]] = {}
    for c in items:
        if c.key in excluded:
            continue
        for wd, period in c.slots:
            week.setdefault(wd, []).append((period, c.times.get((wd, period), ""),
                                            f"{c.year}  {c.raw_subject}"))
    print("\nYour week, period by period. Check each line against your paper timetable:")
    for wd in sorted(week):
        lessons = sorted(week[wd], key=lambda x: natural_key(x[0]))
        print(f"\n  {DAY_NAMES[wd].upper()}  ({len(lessons)} lesson{'s' if len(lessons) != 1 else ''})")
        for period, time, what in lessons:
            print(f"    Period {period:<4} {time:<12} {what}")
    total = sum(len(v) for v in week.values())
    print(f"\n  {total} lessons in the week. (The AI was asked to add a 'Check:' line with the "
          f"lessons per day; the counts above should match it.)")


def show_timetable(items: list[TimetableClass], names: dict[str, str], excluded: list[str]) -> None:
    print("\nYour timetable, as the AI read it:")
    for i, c in enumerate(items, start=1):
        slots = sorted(c.slots, key=lambda s: (s[0], natural_key(s[1])))
        where = ", ".join(f"{DAY_NAMES[wd][:3]} {p}".strip() for wd, p in slots)
        tag = "   [LEFT OUT]" if c.key in excluded else ""
        print(f"  {i}. {c.year} - {names.get(c.raw_subject, c.raw_subject)}: {where}"
              f"  ({len(c.slots)} lesson{'s' if len(c.slots) != 1 else ''} a week){tag}")


def ask_exclusions(items: list[TimetableClass]) -> list[str]:
    text = input("Type the numbers of the classes to LEAVE OUT, separated by commas "
                 "(or press Enter to keep all): ")
    out = []
    for part in re.split(r"[,\s]+", text.strip()):
        if not part:
            continue
        if part.isdigit() and 1 <= int(part) <= len(items):
            out.append(items[int(part) - 1].key)
        else:
            print(f"  Ignored '{part}' (not a number from the list).")
    return out


def manual_setup(settings: dict, reuse: bool) -> bool:
    """Type the classes in by hand (for timetables the AI could not read)."""
    classes: list[dict] = settings["classes"]
    if classes and reuse:
        print("\nClasses and teaching days saved from last time:")
        for c in classes:
            print(f"  {c['year']} - {c['subject']}: {c['days']}")
        if yes_no("Are these still correct for this year?", True):
            return True
    classes.clear()
    print("\nEnter every class you teach, one at a time. Press Enter on an empty")
    print("class name when you have finished.\n")
    while True:
        year = input("Class (e.g. Year 10 or Grade 7) [Enter to finish]: ").strip()
        if not year:
            if classes:
                break
            print("  Please add at least one class.")
            continue
        subject = ask("  Subject (e.g. Computer Science (0478))")
        days = ask_days(f"{year} {subject}")
        classes.append({"year": year, "subject": subject, "days": days})
        print()
    return True


def setup_classes(settings: dict, reset: bool) -> bool:
    """Decides the classes and teaching days. Returns False to stop for now."""
    if reset:
        for k in ("subject_names", "timetable_ok"):
            settings.pop(k, None)
        settings["classes"] = []

    # No timetable file yet
    if not TIMETABLE_FILE.exists():
        if settings["classes"] and not reset:
            return manual_setup(settings, reuse=True)
        print("\nNo timetable found yet (input\\timetable.csv).")
        print(f"Upload your timetable to an AI with the prompt in: {PROMPTS_DIR / '2 - Timetable.txt'}")
        print("then save the reply as input\\timetable.csv and run this program again.")
        if yes_no("Or would you like to type your classes in by hand now?", False):
            return manual_setup(settings, reuse=False)
        return False

    # Timetable file from the AI
    items, notes = load_timetable()
    for note in notes:
        print(f"  [CHECK] {note}")
    if not items:
        raise InputError("timetable.csv has no usable lessons in it.")

    # The timetable prints short subject names; the record sheet needs the full name.
    names: dict[str, str] = settings.setdefault("subject_names", {})
    for raw in sorted({c.raw_subject for c in items}, key=natural_key):
        if raw not in names:
            names[raw] = ask(f"The timetable calls a subject '{raw}'. What full name should "
                             f"appear on the record sheet (e.g. Computer Science (0478))", default=raw)

    digest = hashlib.sha1(TIMETABLE_FILE.read_bytes()
                          + json.dumps(names, sort_keys=True).encode("utf-8")).hexdigest()
    ok = settings.get("timetable_ok", {})
    if ok.get("hash") == digest:                       # already checked by the teacher
        if ok.get("choice") == "manual":
            return True
        settings["classes"] = build_classes(items, names, ok.get("excluded", []))
        print(f"\nTimetable loaded: {len(settings['classes'])} class(es) (you checked it earlier).")
        return True

    excluded: list[str] = []
    while True:
        show_week(items, excluded)
        show_timetable(items, names, excluded)
        print("\n  1. This is right")
        print("  2. Leave some classes out")
        print("  3. Something is wrong - I will type my classes myself")
        choice = input("Choose 1-3: ").strip()
        if choice == "1":
            if len(excluded) >= len(items):
                print("  Every class has been left out. Choose 2 and keep at least one.")
                continue
            break
        if choice == "2":
            excluded = ask_exclusions(items)
        elif choice == "3":
            done = manual_setup(settings, reuse=False)
            settings["timetable_ok"] = {"hash": digest, "choice": "manual"}
            return done
        else:
            print("  Please type 1, 2 or 3.")
    settings["classes"] = build_classes(items, names, excluded)
    settings["timetable_ok"] = {"hash": digest, "choice": "ok", "excluded": excluded}
    return True


# --------------------------------------------------------------------------
# 6. STEP 3 - LESSON SLOTS AND AI PROMPTS
# --------------------------------------------------------------------------

@dataclass
class Plan:
    """One class in one term, with its exact list of lesson dates."""
    year: str
    subject: str
    term: Term
    term_index: int
    dates: list[date]
    skipped: list[date]          # teaching days lost to holidays
    blocked: list[tuple[date, str]] = field(default_factory=list)   # lost to blocked days

    @property
    def label(self) -> str:
        return f"{self.year} {self.subject} {self.term.name}"

    @property
    def key(self) -> tuple[str, str, str]:
        return norm(self.year), norm(self.subject), norm(self.term.name)

    @property
    def prompt_path(self) -> Path:
        return PROMPTS_DIR / safe_name(f"3 - {self.year} - {self.subject} - {self.term.name}.txt")

    @property
    def continue_path(self) -> Path:
        return PROMPTS_DIR / safe_name(f"3b - {self.year} - {self.subject} - {self.term.name} (continue).txt")


def teaching_dates(term: Term, days: dict[int, int], blocked: dict[date, str] | None = None
                   ) -> tuple[list[date], list[date], list[tuple[date, str]]]:
    """Returns (lesson dates, teaching days lost to holidays, teaching days lost to blocked days).

    Nothing is scheduled before the term starts, after it ends, on a holiday
    listed in the term dates, or on a day the teacher has blocked.
    """
    blocked = blocked or {}
    out: list[date] = []
    holidays: list[date] = []
    lost: list[tuple[date, str]] = []
    d = term.start
    while d <= term.end:
        if days.get(d.weekday(), 0):
            if d in term.skip:
                holidays.append(d)
            elif d in blocked:
                lost.append((d, blocked[d]))
            else:
                out.extend([d] * days[d.weekday()])
        d += timedelta(days=1)
    return out, holidays, lost


def make_plans(settings: dict, terms: list[Term], blocks: list[Block]) -> list[Plan]:
    plans = []
    for c in settings["classes"]:
        days = parse_days(c["days"])
        mine = [b for b in blocks if b.applies_to(c["year"], c["subject"])]
        for idx, term in enumerate(terms):
            blocked: dict[date, str] = {}
            for b in mine:
                for d in sorted(b.dates):
                    if term.start <= d <= term.end:
                        blocked.setdefault(d, b.reason)
            dates, holidays, lost = teaching_dates(term, days, blocked)
            plans.append(Plan(c["year"], c["subject"], term, idx, dates, holidays, lost))
    return plans


def print_plan_summary(plans: list[Plan], has_blocks: bool) -> None:
    print("\nLessons available (holidays and blocked days already left out):")
    current = None
    for p in plans:
        if (p.year, p.subject) != current:
            current = (p.year, p.subject)
            print(f"\n  {p.year} - {p.subject}")
        text = f"    {p.term.name}: {len(p.dates)} lessons"
        if p.skipped:
            shown = ", ".join(fmt_date(d) for d in p.skipped[:4])
            more = f" +{len(p.skipped) - 4} more" if len(p.skipped) > 4 else ""
            text += f"   (holiday days skipped: {shown}{more})"
        if p.blocked:
            shown = ", ".join(f"{fmt_date(d)} ({why})" for d, why in p.blocked[:4])
            more = f" +{len(p.blocked) - 4} more" if len(p.blocked) > 4 else ""
            text += f"\n        blocked: {shown}{more}"
        print(text)
    if not has_blocks:
        print("\n  To block days when you are absent or the school has an event, run:")
        print("      python record_of_work.py --block")


def write_prompts(plans: list[Plan]) -> None:
    PROMPTS_DIR.mkdir(exist_ok=True)
    (PROMPTS_DIR / "1 - Term dates.txt").write_text(TERM_DATES_PROMPT, encoding="utf-8")
    for p in plans:
        if p.dates:
            p.prompt_path.write_text(
                build_scheme_prompt(p, list(range(1, len(p.dates) + 1)), False), encoding="utf-8")


# --------------------------------------------------------------------------
# 7. STEP 4 - READING AND CHECKING THE AI'S REPLIES
# --------------------------------------------------------------------------

@dataclass
class Lesson:
    topic: str
    details: str


@dataclass
class Result:
    lessons: dict[int, Lesson] = field(default_factory=dict)
    extra: dict[int, Lesson] = field(default_factory=dict)   # lessons that fall after the last date
    wrong_dates: int = 0
    duplicates: list[int] = field(default_factory=list)


def load_lessons(plans: list[Plan]) -> tuple[dict[tuple, Result], list[str]]:
    by_key = {p.key: p for p in plans}
    results = {k: Result() for k in by_key}
    notes: list[str] = []
    if not LESSONS_DIR.exists():
        return results, notes
    for path in sorted(LESSONS_DIR.glob("*.csv")):
        try:
            rows = read_csv(path, ["year", "subject", "term", "slot", "topic"])
        except InputError as e:
            notes.append(str(e))
            continue
        unknown = 0
        for row in rows:
            key = (norm(row["year"]), norm(row["subject"]), norm(row["term"]))
            plan = by_key.get(key)
            if plan is None:
                unknown += 1
                continue
            res = results[key]
            try:
                slot = int(row["slot"])
            except ValueError:
                notes.append(f"{path.name}: '{row['slot']}' is not a slot number. Row skipped.")
                continue
            if not 1 <= slot <= len(plan.dates):
                res.extra[slot] = Lesson(row["topic"], row.get("details", ""))
                continue
            if slot in res.lessons:
                res.duplicates.append(slot)
            res.lessons[slot] = Lesson(row["topic"], row.get("details", ""))
            given = row.get("date", "")
            if given and norm(given) != norm(fmt_date(plan.dates[slot - 1])):
                res.wrong_dates += 1
        if unknown:
            notes.append(
                f"{path.name}: {unknown} row(s) do not match any class and term you entered "
                f"(check the Year, Subject and Term spelling). They were ignored.")
    return results, notes


def build_rows(plan: Plan, res: Result) -> list[dict]:
    rows = []
    for i, d in enumerate(plan.dates, start=1):
        lesson = res.lessons.get(i)
        rows.append({
            "date": fmt_date(d),
            "topic": lesson.topic if lesson else "",
            "details": lesson.details if lesson else "",
            "comment": "",
        })
    return rows


# --------------------------------------------------------------------------
# 8. TEACHER COMMENTS
# --------------------------------------------------------------------------

def ask_performance(label: str) -> str | None:
    print(f"\n{label} - how is the class doing?")
    print("  1. Doing well")
    print("  2. Average")
    print("  3. Struggling")
    print("  4. Leave the comments blank")
    while True:
        choice = input("Choose 1-4: ").strip()
        if choice in PERFORMANCE_MENU:
            return PERFORMANCE_MENU[choice]
        print("  Please type 1, 2, 3 or 4.")


def assign_comments(rows: list[dict], bank: list[str]) -> None:
    """Spread the comments over the lessons: shuffled, no immediate repeats."""
    if not bank:
        return
    pool: list[str] = []
    last = None
    for r in rows:
        if not r["topic"]:
            continue  # rows with no lesson get no comment
        if not pool:
            pool = bank[:]
            random.shuffle(pool)
            if len(pool) > 1 and pool[-1] == last:
                pool[0], pool[-1] = pool[-1], pool[0]
        last = pool.pop()
        r["comment"] = last


# --------------------------------------------------------------------------
# 9. THE WORD DOCUMENT
# --------------------------------------------------------------------------

def _label_line(doc: Document, pairs: list[tuple[str, str]]) -> None:
    p = doc.add_paragraph()
    p.paragraph_format.space_after = Pt(2)
    for n, (label, value) in enumerate(pairs):
        if n:
            p.add_run("      ")
        p.add_run(f"{label}: ").bold = True
        p.add_run(value)


def _repeat_header(row) -> None:
    trPr = row._tr.get_or_add_trPr()
    el = OxmlElement("w:tblHeader")
    el.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}val", "true")
    trPr.append(el)


def build_document(settings: dict, plan: Plan, rows: list[dict]) -> Document:
    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = Cm(1.8)
    sec.top_margin = sec.bottom_margin = Cm(1.8)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(10)

    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER
    run = title.add_run(settings["heading"])
    run.bold = True
    run.font.size = Pt(16)

    intro = doc.add_paragraph(settings["intro"])
    intro.alignment = WD_ALIGN_PARAGRAPH.CENTER
    for r in intro.runs:
        r.font.size = Pt(8.5)

    _label_line(doc, [("Faculty and Subject", plan.subject), ("Class", plan.year)])
    _label_line(doc, [("Teacher", settings["teacher"]),
                      ("Year and Term", f"{plan.term.start.year}, {plan.term.name}")])
    doc.add_paragraph()

    widths = [Cm(2.4), Cm(3.9), Cm(5.5), Cm(3.4), Cm(2.2)]
    headers = ["Date", "Topic", "Details of Topic Taught", "Teacher Comments", "HOD Comments"]
    table = doc.add_table(rows=1, cols=5)
    table.style = "Table Grid"
    table.autofit = False
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.width = widths[i]
        cell.paragraphs[0].add_run(h).bold = True
    _repeat_header(table.rows[0])

    for r in rows:
        cells = table.add_row().cells
        values = [r["date"], r["topic"], r["details"], r["comment"], ""]
        for i, v in enumerate(values):
            cells[i].width = widths[i]
            cells[i].text = v
    return doc


def save_with_backup(doc: Document, path: Path) -> str:
    path.parent.mkdir(parents=True, exist_ok=True)
    status = "CREATED"
    if path.exists():
        backup_dir = path.parent / "_backup"
        backup_dir.mkdir(exist_ok=True)
        stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        shutil.copy2(path, backup_dir / f"{stamp}_{path.name}")
        status = "REPLACED (old copy saved in _backup)"
    doc.save(path)
    return status


# --------------------------------------------------------------------------
# 10. MAIN FLOW
# --------------------------------------------------------------------------

def run(reset_classes: bool) -> int:
    for folder in (INPUT_DIR, LESSONS_DIR, PROMPTS_DIR):
        folder.mkdir(parents=True, exist_ok=True)

    settings = load_settings()
    first_time = not TERMS_FILE.exists()
    if first_time:
        print(WELCOME.format(prompts_dir=PROMPTS_DIR))
    setup_profile(settings)
    save_settings(settings)

    # The two prompts that start everything
    (PROMPTS_DIR / "1 - Term dates.txt").write_text(TERM_DATES_PROMPT, encoding="utf-8")
    (PROMPTS_DIR / "2 - Timetable.txt").write_text(
        build_timetable_prompt(settings["teacher"]), encoding="utf-8")
    if first_time:
        print(f"\nYour first two prompts are ready in: {PROMPTS_DIR}")
        print("    1 - Term dates.txt")
        print("    2 - Timetable.txt")
        return 0

    # STEP 1 - term dates
    terms = load_terms()
    print(f"\nTerm dates loaded: {', '.join(t.name for t in terms)}")

    # STEP 2 - timetable (classes and teaching days)
    classes_ok = setup_classes(settings, reset_classes)
    save_settings(settings)
    if not classes_ok:
        return 0

    # STEP 3 - lesson slots and prompts
    blocks, block_notes = load_blocks()
    plans = make_plans(settings, terms, blocks)
    write_prompts(plans)
    print_plan_summary(plans, bool(blocks))

    # STEP 4 - the AI's replies
    results, notes = load_lessons(plans)
    notes.extend(block_notes)
    ready = [p for p in plans if p.dates and results[p.key].lessons]
    waiting = [p for p in plans if p.dates and not results[p.key].lessons]
    for p in plans:
        if not p.dates:
            notes.append(f"{p.label}: no lessons fall in this term (check the teaching days).")

    out_root = Path(settings["output_dir"])
    created = 0
    if ready:
        print("\nGenerating Records of Work...")
    for plan in ready:
        res = results[plan.key]
        n = len(plan.dates)
        missing = [i for i in range(1, n + 1) if i not in res.lessons]
        rows = build_rows(plan, res)

        if missing:
            notes.append(
                f"{plan.label}: the AI gave {n - len(missing)} of {n} lessons. Missing slots: "
                f"{ranges(missing)}. They are blank in the document. Use the prompt "
                f"'{plan.continue_path.name}', save the new reply in 'lessons' and run again.")
            plan.continue_path.write_text(build_scheme_prompt(plan, missing, True), encoding="utf-8")
        elif plan.continue_path.exists():
            plan.continue_path.unlink()
        if res.extra:
            first = [f"'{res.extra[k].topic}'" for k in sorted(res.extra)[:3]]
            more = " ..." if len(res.extra) > 3 else ""
            notes.append(
                f"{plan.label}: {len(res.extra)} lesson(s) now fall after the last teaching day of the "
                f"term, so they are not on the sheet (slots {ranges(list(res.extra))}: "
                f"{', '.join(first)}{more}). This happens when days are blocked.")
        if res.duplicates:
            notes.append(f"{plan.label}: slots {ranges(res.duplicates)} appeared more than once; "
                         f"the last one was used.")
        if res.wrong_dates and plan.blocked:
            notes.append(f"{plan.label}: {res.wrong_dates} lesson(s) moved to a later date because of "
                         f"blocked days. Their content is unchanged.")
        elif res.wrong_dates:
            notes.append(f"{plan.label}: {res.wrong_dates} date(s) in the AI's reply were wrong; "
                         f"the program's own dates were used.")

        performance = ask_performance(plan.label)
        if performance:
            assign_comments(rows, settings["comments"].get(performance, []))
        doc = build_document(settings, plan, rows)
        filename = safe_name(
            f"Record of Work - {plan.year} {plan.subject} - {plan.term.start.year} {plan.term.name}") + ".docx"
        target = out_root / str(plan.term.start.year) / filename
        try:
            status = save_with_backup(doc, target)
        except PermissionError:
            notes.append(f"{plan.label}: could not save. Close '{filename}' in Word and run again.")
            continue
        created += 1
        print(f"  [{status}] {filename}")

    if created:
        print(f"\n{created} document(s) saved in: {out_root}")

    if waiting:
        print("\nWAITING FOR YOUR SCHEME OF WORK")
        print("  Upload your scheme of work to an AI. For each class and term below, paste")
        print("  the matching prompt, then save the AI's CSV reply in the folder:")
        print(f"      {LESSONS_DIR}")
        print(f"  The prompts are in: {PROMPTS_DIR}")
        for p in waiting:
            print(f"    - {p.prompt_path.name}   ({len(p.dates)} lessons)")

    if notes:
        print("\nPLEASE CHECK:")
        for n in notes:
            print(f"  - {n}")
    return 0


def main() -> int:
    parser = argparse.ArgumentParser(description="Generate Record of Work sheets.")
    parser.add_argument("--reset-classes", action="store_true",
                        help="re-enter your classes and teaching days")
    parser.add_argument("--block", action="store_true",
                        help="add or remove days with no lessons (absence, events, trips)")
    args = parser.parse_args()
    try:
        if args.block:
            block_menu()
            return 0
        return run(args.reset_classes)
    except InputError as e:
        print(f"\nPROBLEM WITH YOUR FILES: {e}")
        return 1


if __name__ == "__main__":
    code = main()
    if sys.stdin.isatty():
        input("\nPress Enter to close...")
    sys.exit(code)
