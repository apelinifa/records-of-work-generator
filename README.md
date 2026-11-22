**Record of Work Generator**

Generate your Record of Work sheets (Word documents) for every class and subject you teach, every term, in a few minutes. Give the program your school's term dates, your timetable and your scheme of work; it works out the exact lesson dates (leaving out holidays and any days you block) and fills in the sheets.

An AI assistant (Claude, ChatGPT, etc.) does the reading of your documents. The program writes the prompts for you, so you only copy, paste and save.

**What you get**

One .docx per class per term, laid out as a Record of Work sheet:

<img width="386" height="203" alt="image" src="https://github.com/user-attachments/assets/c8b68d6d-c115-47ab-b2fd-a792b8a09f9d" />
The heading, school name, teacher name and the line under the title are all configurable. The table header repeats on every page.

**How it works**
 Term dates ─┐
             ├─►  exact lesson dates per class and term  ─►  one AI prompt per class/term
 Timetable  ─┘     (holidays and blocked days left out)              │
                                                                     ▼
                              Word sheets  ◄─  your scheme of work + the prompt, given to an AI

Because the program tells the AI exactly how many lessons a class has in a term (and lists every date), the AI knows where to stop. The program then checks the reply and tells you if anything is missing.

**Requirements**
Python 3.9 or newer
The python-docx package
An AI assistant that can read files or photos (for your documents)

_python -m pip install python-docx_

Install python-docx, not docx. They are different packages.

The program itself works entirely offline. It only reads and writes files on your computer.

**Quick start**
First run. Put record_of_work.py in its own folder and run it:

_python record_of_work.py_

It asks for your name and school, then writes two prompts into a new ai_prompts folder.

Term dates. Give the school's term dates to an AI together with ai_prompts/1 - Term dates.txt. Save the reply as input/term_dates.csv.
Timetable. Give your timetable (photo, PDF, Word or Excel, in any layout) to an AI together with ai_prompts/2 - Timetable.txt. Save the reply as input/timetable.csv.
Run again. The program shows your week period by period so you can check it against your paper timetable. It then asks for the full subject names, works out the lessons per term, and writes one prompt per class and term (ai_prompts/3 - ...).
Scheme of work. For each class and term, give your scheme of work to an AI together with the matching 3 - ... prompt. Save each reply as a .csv file in input/lessons/.
Run again. Choose how each class is doing (see below) and your Word documents are created.

Next year, repeat steps 2–6 with the new term dates, timetable and scheme of work.

Saving the AI's reply as a CSV

Copy only the code block from the AI's reply, paste it into Notepad, then File > Save As, set Save as type to All files, Encoding to UTF-8, and give it a name ending in .csv. File names don't matter; the program reads every .csv in input/lessons/.

Input file formats

The AI creates these for you, but this is what the program expects.

input/term_dates.csv: one row per term. Breaks lists days or periods inside the term with no lessons (half-term, public holidays, exam weeks). Separate entries with ;, or write none.

__csv_
Term,Start_Date,End_Date,Breaks
Term 1,2026-09-01,2026-12-04,2026-10-12 to 2026-10-16; 2026-10-20
Term 2,2027-01-11,2027-04-02,none_

Dates can be written _2026-10-12, 12/10/2026, 12-10-2026 or 12 Oct 2026._

input/timetable.csv: one row per lesson period. A double lesson is two rows. Day names can be Monday, Mon or Mo.

__csv_
Day,Period,Start,End,Year,Subject
Monday,1,08:00,08:50,Year 9,ICT
Monday,2,08:50,09:40,Year 10,COMP SCIE_

Subjects are written as printed on the timetable. The program asks you once for the full name to show on the sheet (e.g. Computer Science (0478)) and remembers it.

input/lessons/*.csv: the scheme of work spread over the lesson slots.

__csv_
Year,Subject,Term,Slot,Date,Topic,Details
Year 10,Computer Science (0478),Term 1,1,Tue 1 Sep 2026,Data Transmission,"Structure of a data packet: header, payload and trailer."_

Year, Subject and Term must match what the program has (capital letters don't matter). The program always uses its own dates, so a wrong date in the AI's reply does no harm.

Days with no lessons (optional)

For teacher absence, school events or trips:

_python record_of_work.py --block_

A short menu asks for a date or period, a reason, and which classes (press Enter for all, or type e.g. Year 10). Entries are saved in input/blocked_days.csv, which you can also edit by hand:

csv
Date,Reason,Class
2026-10-07,Absent,
2026-10-26 to 2026-10-27,Sports Day,Year 10

Class can be a year (Year 10), a subject, or both (Year 10 Computer Science (0478)). Separate several with ;. Leave it empty for all your classes.

Blocked days are treated like holidays: the lessons move on to the next available date, just as they would in real life. If you block a day after the AI has filled the slots, the content keeps its order and shifts forward. Any lessons that no longer fit before the end of the term are listed by name and left off the sheet.

Blocking works by whole days. If you miss only part of a day, block the classes you missed.

Teacher Comments

For each class and term the program asks:

1. Doing well
2. Average
3. Struggling
4. Leave the comments blank

Your choice fills the Teacher Comments column from a bank of ready-made comments, shuffled so that the same comment never appears twice in a row. Rows with no lesson stay blank. Edit or add comments under "comments" in input/settings.json.

The comments are written for every lesson, including ones that haven't happened yet, so review the sheet before treating it as a record of what was taught. Choose option 4 to write your own.

**Settings**

Saved in input/settings.json. You can edit it in any text editor.

**Commands and What it does**
python record_of_work.py  	Run the next step of the workflow
python record_of_work.py   --block	Add or remove blocked days
python record_of_work.py   --reset-classes	Forget the saved subject names and timetable choices

**Folder layout**
record_of_work.py
ai_prompts/            prompts the program writes for you
input/
├── term_dates.csv
├── timetable.csv
├── blocked_days.csv   optional
├── settings.json      created by the program
└── lessons/           the AI's scheme-of-work replies (one CSV per class and term)

Documents/Records of Work/<year>/
├── Record of Work - Year 10 Computer Science (0478) - 2026 Term 1.docx
└── _backup/           earlier versions of any file that was replaced

Re-running the program never overwrites a sheet silently: the old copy is saved in _backup first.

**Troubleshooting and Problem	Fix**
ModuleNotFoundError: No module named 'docx', or yellow warnings in VS Code	Run python -m pip install python-docx. In VS Code, choose the right interpreter with Python: Select Interpreter.
"Rows do not match any class and term you entered"	The Year, Subject or Term in the AI's CSV doesn't match. Spell it exactly as the program shows it, with the same bracketed code.
The AI gave fewer lessons than there are slots	The sheet is still created, with blank rows. Use the 3b - ... (continue).txt prompt the program writes, save the new reply in input/lessons/, and run again.
"Could not save. Close the file in Word"	Close the .docx and run again.
The saved file is called something.csv.txt	In Notepad, set Save as type to All files.
The week shown looks wrong	The AI misread the timetable. Choose option 3 ("Something is wrong") to type your classes by hand, or correct timetable.csv and run again. A straight photo, or a PDF export, reads more accurately than a sideways photo.
A subject shows the wrong name	Run with --reset-classes and enter the full name again.

**Limitations**
One weekly pattern: timetables that alternate between Week A and Week B are not supported yet.
Blocked days work by whole days (and optionally by class), not by period.
The AI can misread a timetable or scheme of work, especially from a photo. The program shows your week and reports gaps so you can check, but the final check is yours.
The scheme of work is spread over the lesson slots by the AI, so skim the result to make sure the pacing matches your plans.

**Privacy**

The program runs on your computer and sends nothing anywhere. What you upload to an AI assistant (your timetable, scheme of work and term dates) is governed by that service's own privacy terms. No student names or records are needed.
