# Local Assignment Grader — Robust Version

A **lenient, fully local, rule-based** grader for Assignment 1 — Data Preprocessing.

## What changed

You no longer need to organize every student's files into one exact structure.

The grader can be pointed at:

```text
student_submission/
```

even if the real submission looks like:

```text
student_submission/
├── Final_Submission/
│   ├── code/
│   │   ├── task1_3.ipynb
│   │   ├── task4_6.ipynb
│   │   └── helper.py
│   ├── documentation/
│   │   └── Final Data Preprocessing Report.pdf
│   └── output/
│       └── customer_cleaned.csv
└── random_notes/
```

It recursively scans nested folders and ranks files using **filename + actual content**.

It also supports a ZIP directly:

```bash
python grader.py student123.zip
```

and nested ZIPs inside the submission.

## Supported evidence

### Code
- `.ipynb`
- relevant `.py` helper files

If work is split across multiple notebooks, relevant notebooks are combined for grading.

### Report
Preferred:
- `.pdf`

Lenient fallbacks:
- `.docx`
- `.txt`
- `.md`

### Cleaned dataset
- `.csv`
- `.xlsx`

## Setup

```bash
python -m venv .venv
```

Activate:

**Windows PowerShell**
```powershell
.venv\Scripts\Activate.ps1
```

**macOS/Linux**
```bash
source .venv/bin/activate
```

Then:

```bash
pip install -r requirements.txt
```

## Grade one student

Folder:

```bash
python grader.py "path/to/student_submission"
```

ZIP:

```bash
python grader.py "path/to/student_submission.zip"
```

You can even pass a file somewhere inside the submission:

```bash
python grader.py "path/to/student_submission/some_folder/report.pdf"
```

The grader uses that file's parent as the scan root.

## Outputs

For a normal folder, outputs go into that folder:

```text
grading_report.txt
grading_result.json
```

For a ZIP:

```text
student_submission_grading_output/
├── unpacked_submission/
├── grading_report.txt
└── grading_result.json
```

The text report now includes a **FILE DISCOVERY RANKING** section so you can verify what the bot selected.

## Useful options

Do not execute notebooks:

```bash
python grader.py student_submission --no-execute
```

Longer notebook timeout:

```bash
python grader.py student_submission --timeout 180
```

No final rounding:

```bash
python grader.py student_submission --round 0
```

Different output folder:

```bash
python grader.py student_submission --output my_grade_output
```

## Grade a whole class at once

Use `batch_grade.py` when you have many students to grade in one go — either:

- a folder containing one subfolder (or `.zip`) per student, or
- a single bulk `.zip` (e.g. a "Download all submissions" export) containing
  one subfolder per student directly inside it.

```bash
python batch_grade.py "path/to/class_folder_or_bulk.zip"
```

Faster, without executing notebooks:

```bash
python batch_grade.py "path/to/class_folder_or_bulk.zip" --no-execute
```

This grades every student the same way `grader.py` would individually — writing
each student's own `grading_report.txt` / `grading_result.json` next to their
files — and also writes a single class-wide `class_grades.xlsx` workbook with
two sheets:

- **Summary** — one row per student: roll number, name, submission time,
  every task score, raw/final mark, and whether a notebook/report/dataset was
  actually found for them.
- **Deductions** — one row per criterion that lost marks for any student,
  with the task, criterion, marks lost, and the evidence text explaining why.

`class_grades.xlsx` is a stable, accumulating gradebook: it's written next to
wherever the folder/zip you point at lives, and running the script again on a
newly downloaded batch merges into the same file — a student folder seen
before gets its row updated in place, a new one gets appended. Pass `--fresh`
to wipe it and start over instead, or `--summary-out` to pick a different
location.

## Discovery behavior

The grader:

1. Recursively scans the entire submission.
2. Ignores `.venv`, `venv`, `.git`, `__pycache__`, notebook checkpoints, etc.
3. Safely extracts ZIP files with path-traversal and size checks.
4. Scores notebook relevance from preprocessing code and assignment/task signals.
5. Keeps multiple relevant notebooks if the work is split.
6. Includes relevant `.py` helper files as additional evidence.
7. Scores reports using report/reflection content rather than relying only on filenames.
8. Tries not to mistake a copy of the assignment question for the student's report.
9. Scores candidate datasets and prefers cleaned/processed outputs.
10. Records candidate rankings in `grading_report.txt` and `grading_result.json`.

## Important security note

Student notebooks are arbitrary Python code. They can read/delete files, inspect environment
variables, call the shell, or access the network.

Execute student submissions only in a disposable environment/container/VM with no sensitive
credentials or files.

## Grading philosophy

The grader remains intentionally lenient:

- equivalent valid approaches get credit;
- unusual file names/structures do not cost marks;
- no unnecessary formatting/style deductions;
- valid checks get credit even when no issue is found;
- imperfect but conceptually correct work gets substantial partial credit;
- notebook execution failure alone does not automatically remove marks;
- the same mistake is not deliberately double-penalized.

Because this is rule-based, skim `grading_report.txt` before recording the mark. If a valid
unusual implementation was missed, manually restore the relevant marks.
