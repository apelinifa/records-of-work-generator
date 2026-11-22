# Record of Work Generator

Generate your **Record of Work sheets** (Word documents) for every class and subject you teach, every term, in a few minutes.

Give the program your school's **term dates**, your **timetable** and your **scheme of work**. It works out the exact lesson dates, leaving out holidays and any days you block, and fills in the sheets.

An AI assistant (Claude, ChatGPT, etc.) reads your documents. The program writes the prompts for you, so you only copy, paste and save.

![Python](https://img.shields.io/badge/python-3.9%2B-blue)

<!-- To add a screenshot of a finished sheet, save it as images/sample-sheet.png,
     then delete this comment and use this line:
![A finished Record of Work sheet](images/sample-sheet.png)
-->

## Output

One `.docx` per class per term, laid out as a Record of Work sheet:

| Date | Topic | Details of Topic Taught | Teacher Comments | HOD Comments |
|---|---|---|---|---|
| Mon 14 Sep 2026 | Data Transmission: Structure of Data Packets | Structure of a data packet: header, payload and trailer. | Good understanding shown. | |
| Tue 15 Sep 2026 | Data Transmission: Process of Packet Switching | How data is sent as packets and routed across a network. | Class was active and engaged. | |

- The heading, school name, teacher name and the line under the title are configurable.
- The table header repeats on every page.

## How it works

```
 Term dates ---+
               +--> exact lesson dates per class and term --> one AI prompt per class and term
 Timetable  ---+     (holidays and blocked days left out)                |
                                                                         v
                          Word sheets  <--  your scheme of work + the prompt, given to an AI
```

The program tells the AI exactly how many lessons a class has in a term and lists every date, so the AI knows where to stop. The program then checks the reply and reports anything that is missing.

## Requirements

- Python 3.9 or newer
- The `python-docx` package
- An AI assistant that can read files or photos

```bash
python -m pip install python-docx
```

Install `python-docx`, not `docx`. They are different packages.

The program works entirely offline. It only reads and writes files on your computer.

## Quick start

| Step | Action | Result |
|:---:|---|---|
| 1 | Put `record_of_work.py` in its own folder and run `python record_of_work.py`. Enter your name and school. | Two prompts are written to `ai_prompts/` |
| 2 | Give the school's **term dates** to an AI with `ai_prompts/1 - Term dates.txt`. | Save the reply as `input/term_dates.csv` |
| 3 | Give your **timetable** (photo, PDF, Word or Excel, any layout) to an AI with `ai_prompts/2 - Timetable.txt`. | Save the reply as `input/timetable.csv` |
| 4 | Run the program again. Check the week it shows, period by period, against your paper timetable. Enter the full subject names when asked. | One prompt per class and term (`ai_prompts/3 - ...`) |
| 5 | Give your **scheme of work** to an AI with each matching `3 - ...` prompt. | Save each reply in `input/lessons/` |
| 6 | Run the program again. Choose how each class is doing. | Your Word documents are created |

Next year, repeat steps 2 to 6 with the new term dates, timetable and scheme of work.

### Saving an AI reply as a CSV file

1. Copy only the code block from the AI's reply.
2. Paste it into Notepad.
3. Choose **File > Save As**. Set *Save as type* to **All files** and *Encoding* to **UTF-8**.
4. Give it a name ending in `.csv`.

File names do not matter. The program reads every `.csv` in `input/lessons/`.

## Commands

| Command | Description |
|---|---|
| `python record_of_work.py` | Run the next step of the workflow |
| `python record_of_work.py --block` | Add or remove blocked days |
| `python record_of_work.py --reset-classes` | Forget the saved subject names and timetable choices |

## Input file formats

The AI creates these files for you. This is what the program expects.

### `input/term_dates.csv`

One row per term. `Breaks` lists days or periods inside the term with no lessons (half-term, public holidays, exam weeks). Separate entries with `;`, or write `none`.

```csv
Term,Start_Date,End_Date,Breaks
Term 1,2026-09-01,2026-12-04,2026-10-12 to 2026-10-16; 2026-10-20
Term 2,2027-01-11,2027-04-02,none
```

Accepted date formats: `2026-10-12`, `12/10/2026`, `12-10-2026`, `12 Oct 2026`.

### `input/timetable.csv`

One row per lesson period. A double lesson is two rows. Day names can be `Monday`, `Mon` or `Mo`.

```csv
Day,Period,Start,End,Year,Subject
Monday,1,08:00,08:50,Year 9,ICT
Monday,2,08:50,09:40,Year 10,COMP SCIE
```

Subjects are written as printed on the timetable. The program asks once for the full name to show on the sheet, for example `Computer Science (0478)`, and remembers it.

### `input/lessons/*.csv`

The scheme of work spread over the lesson slots.

```csv
Year,Subject,Term,Slot,Date,Topic,Details
Year 10,Computer Science (0478),Term 1,1,Tue 1 Sep 2026,Data Transmission,"Structure of a data packet: header, payload and trailer."
```

- `Year`, `Subject` and `Term` must match what the program has. Capital letters do not matter.
- The program always uses its own dates, so a wrong date in the AI's reply does no harm.

## Blocking days (optional)

Use this for teacher absence, school events or trips. Run:

```bash
python record_of_work.py --block
```

The menu asks for a date or period, a reason, and which classes. Entries are saved in `input/blocked_days.csv`, which you can also edit by hand:

```csv
Date,Reason,Class
2026-10-07,Absent,
2026-10-26 to 2026-10-27,Sports Day,Year 10
```

| Class column | Blocks |
|---|---|
| Empty | All your classes |
| `Year 10` | That year only |
| `Computer Science (0478)` | That subject only |
| `Year 10 Computer Science (0478)` | That year and subject |
| `Year 10; Year 11` | Several (separate with `;`) |

- Blocked days are treated like holidays. Lessons move on to the next available date.
- If you block a day after the AI has filled the slots, the content keeps its order and shifts forward. Lessons that no longer fit before the end of the term are listed by name and left off the sheet.
- Blocking works by whole days. If you miss only part of a day, block the classes you missed.

## Teacher Comments

For each class and term the program asks:

```
1. Doing well
2. Average
3. Struggling
4. Leave the comments blank
```

- Your choice fills the Teacher Comments column from a bank of ready-made comments.
- Comments are shuffled so the same one never appears twice in a row. Rows with no lesson stay blank.
- Edit or add comments under `"comments"` in `input/settings.json`.
- Comments are written for every lesson, including lessons that have not happened yet. Review the sheet before treating it as a record of what was taught. Choose option 4 to write your own.

## Settings

Saved in `input/settings.json`. It can be edited in any text editor.

| Key | Meaning |
|---|---|
| `teacher` | Name printed on the sheet |
| `school` | School name |
| `heading` | Title at the top (default: school name followed by "RECORD OF WORK SHEET") |
| `intro` | The line under the title |
| `output_dir` | Where documents are saved (default: `Documents/Records of Work`). On Windows use double backslashes, for example `"C:\\Records"` |
| `comments` | The `well`, `average` and `struggling` comment banks |
| `subject_names` | Timetable subject name and the full name shown on the sheet |
| `classes` | Classes and teaching days (set from the timetable) |

## Folder layout

```
record_of_work.py
ai_prompts/              prompts written by the program
input/
  term_dates.csv
  timetable.csv
  blocked_days.csv       optional
  settings.json          created by the program
  lessons/               AI replies, one CSV per class and term

Documents/Records of Work/<year>/
  Record of Work - Year 10 Computer Science (0478) - 2026 Term 1.docx
  _backup/               earlier versions of any file that was replaced
```

Running the program again never overwrites a sheet silently. The old copy is saved in `_backup` first.

## Troubleshooting

| Problem | Fix |
|---|---|
| `ModuleNotFoundError: No module named 'docx'`, or yellow warnings in VS Code | Run `python -m pip install python-docx`. In VS Code, select the correct interpreter with **Python: Select Interpreter**. |
| "Rows do not match any class and term you entered" | The `Year`, `Subject` or `Term` in the AI's CSV does not match. Spell it exactly as the program shows it, including any bracketed code. |
| The AI gave fewer lessons than there are slots | The sheet is still created, with blank rows. Use the `3b - ... (continue).txt` prompt, save the new reply in `input/lessons/`, and run again. |
| "Could not save. Close the file in Word" | Close the `.docx` file and run again. |
| The saved file is named `something.csv.txt` | In Notepad, set *Save as type* to **All files**. |
| The week shown looks wrong | The AI misread the timetable. Choose option 3 ("Something is wrong") to type your classes by hand, or correct `timetable.csv` and run again. A straight photo or a PDF export reads more accurately than a sideways photo. |
| A subject shows the wrong name | Run with `--reset-classes` and enter the full name again. |

## Limitations

- One weekly pattern. Timetables that alternate between Week A and Week B are not supported.
- Blocking works by whole days (and optionally by class), not by period.
- The AI can misread a timetable or scheme of work, especially from a photo. The program shows your week and reports gaps so you can check, but the final check is yours.
- The AI spreads the scheme of work over the lesson slots. Skim the result to make sure the pacing matches your plans.

## Privacy

The program runs on your computer and sends nothing anywhere. What you upload to an AI assistant (your timetable, scheme of work and term dates) is governed by that service's own privacy terms. No student names or records are needed.
