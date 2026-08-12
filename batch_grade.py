#!/usr/bin/env python3
"""
Batch runner for grader.py.

Grades every student submission found in a class submission — either:
  - a folder containing one subfolder (or .zip) per student, or
  - a single bulk .zip (e.g. a Moodle "Download all submissions" export)
    containing one subfolder per student directly inside it.

Writes:
  - each student's own grading_report.txt / grading_result.json, next to
    their files, identical to running grader.py on them individually.
  - one class-wide Excel workbook with two sheets:
      "Summary"    - one row per student: identity, per-task scores,
                     raw/final mark, which files were found.
      "Deductions" - one row per criterion that was NOT full credit for
                     any student, with the task, criterion, marks lost,
                     and the evidence text explaining why.

Usage:
    python batch_grade.py PATH_TO_CLASS_FOLDER_OR_ZIP
    python batch_grade.py PATH_TO_CLASS_FOLDER_OR_ZIP --no-execute
    python batch_grade.py PATH_TO_CLASS_FOLDER_OR_ZIP --summary-out class_grades.xlsx
"""

from __future__ import annotations

import argparse
import re
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

import pandas as pd

import grader as g

SUMMARY_COLS = [
    "student_folder", "roll_no", "student_name", "submitted_at",
] + list(g.RUBRIC.keys()) + [
    "raw_total", "final_mark", "notebook_found", "report_found",
    "dataset_found", "execution_errors", "error", "graded_at", "source_batch",
]

DEDUCTION_COLS = [
    "student_folder", "roll_no", "student_name", "task", "criterion",
    "marks_awarded", "max_marks", "marks_lost", "status", "explanation",
    "graded_at", "source_batch",
]

IGNORE_TOP_LEVEL = {
    "index.html", "grading_report.txt", "grading_result.json",
}

# Matches the Moodle-style folder name pattern seen in this course's exports:
# "2435-318 - AASTHA PREMANI . - 07 August 2026 812 PM"
FOLDER_NAME_RE = re.compile(
    r"^\s*(?P<roll>\S+)\s*-\s*(?P<name>.+?)\s*\.\s*-\s*(?P<submitted>.+?)\s*$"
)


def parse_student_identity(label: str) -> Dict[str, str]:
    m = FOLDER_NAME_RE.match(label)
    if not m:
        return {"roll_no": "", "student_name": label, "submitted_at": ""}
    return {
        "roll_no": m.group("roll"),
        "student_name": m.group("name"),
        "submitted_at": m.group("submitted"),
    }


def find_submissions(class_dir: Path) -> List[Path]:
    items = []
    for p in sorted(class_dir.iterdir()):
        if p.name in IGNORE_TOP_LEVEL or p.name.startswith("."):
            continue
        if p.is_dir():
            items.append(p)
        elif p.is_file() and p.suffix.lower() == ".zip":
            items.append(p)
    return items


def default_summary_path(class_input: Path) -> Path:
    """The stable master-gradebook location: the folder the zip/class-folder
    itself lives in, NOT any timestamped extraction folder derived from it.
    This is what lets repeated batch runs on newly downloaded zips keep
    landing on (and appending to) the same workbook."""
    resolved = class_input.expanduser().resolve()
    base = resolved.parent if resolved.is_file() else resolved
    return base / "class_grades.xlsx"


def load_existing_sheets(path: Path) -> tuple[pd.DataFrame, pd.DataFrame]:
    if not path.exists():
        return (
            pd.DataFrame(columns=SUMMARY_COLS),
            pd.DataFrame(columns=DEDUCTION_COLS),
        )
    summary_df = pd.read_excel(path, sheet_name="Summary")
    try:
        deductions_df = pd.read_excel(path, sheet_name="Deductions")
    except Exception:
        deductions_df = pd.DataFrame(columns=DEDUCTION_COLS)
    for col in SUMMARY_COLS:
        if col not in summary_df.columns:
            summary_df[col] = None
    for col in DEDUCTION_COLS:
        if col not in deductions_df.columns:
            deductions_df[col] = None
    return summary_df[SUMMARY_COLS], deductions_df[DEDUCTION_COLS]


def resolve_class_dir(input_path: Path) -> Path:
    """If given a single bulk ZIP of many students, extract it and return
    the extracted folder. If given a folder, return it unchanged."""
    input_path = input_path.expanduser().resolve()
    if input_path.is_file() and input_path.suffix.lower() == ".zip":
        dest = input_path.parent / f"{input_path.stem}_unpacked"
        if not dest.exists():
            print(f"[batch] Extracting bulk ZIP: {input_path.name}")
            g._safe_extract_zip(input_path, dest)
        else:
            print(f"[batch] Reusing already-extracted folder: {dest}")
        return dest
    if not input_path.is_dir():
        raise FileNotFoundError(f"Not a folder or .zip: {input_path}")
    return input_path


def main():
    ap = argparse.ArgumentParser(
        description="Grade every student submission in a class folder or bulk ZIP."
    )
    ap.add_argument(
        "class_input", type=Path,
        help="Folder containing one subfolder/.zip per student, OR a single "
             "bulk .zip containing one subfolder per student."
    )
    ap.add_argument("--no-execute", action="store_true",
                     help="Do not execute notebooks; inspect saved code/outputs only. "
                          "Much faster for large classes.")
    ap.add_argument("--timeout", type=int, default=120,
                     help="Notebook execution timeout per cell in seconds. Default: 120.")
    ap.add_argument("--round", type=float, default=0.25,
                     help="Round final grade to this step. Default: 0.25. Use 0 for no rounding.")
    ap.add_argument("--summary-out", type=Path, default=None,
                     help="Path for the class Excel workbook. Default: a stable "
                          "class_grades.xlsx next to wherever the zip/folder you "
                          "pointed at lives, so repeated runs on new zip downloads "
                          "keep accumulating into the same file.")
    ap.add_argument("--fresh", action="store_true",
                     help="Ignore any existing class_grades.xlsx and start it over, "
                          "instead of merging into it.")
    args = ap.parse_args()

    class_dir = resolve_class_dir(args.class_input)
    submissions = find_submissions(class_dir)
    if not submissions:
        print(f"[batch] No student submissions found directly inside: {class_dir}")
        return

    summary_out = (args.summary_out or default_summary_path(args.class_input)).resolve()
    task_names = list(g.RUBRIC.keys())
    graded_at = datetime.now().isoformat(timespec="seconds")
    source_batch = args.class_input.name

    summary_rows: List[Dict[str, Any]] = []
    deduction_rows: List[Dict[str, Any]] = []
    print(f"[batch] Found {len(submissions)} submission(s) in {class_dir}\n")

    for i, sub in enumerate(submissions, 1):
        label = sub.stem if sub.is_file() else sub.name
        identity = parse_student_identity(label)
        print(f"[batch] ({i}/{len(submissions)}) Grading: {label}")

        row: Dict[str, Any] = {
            "student_folder": label, **identity,
            "graded_at": graded_at, "source_batch": source_batch,
        }
        try:
            payload = g.grade_submission(
                sub,
                execute=not args.no_execute,
                timeout=args.timeout,
                round_step=args.round,
                quiet=True,
            )
            for task in task_names:
                row[task] = payload["task_scores"].get(task, 0.0)
            row["raw_total"] = payload["raw_total"]
            row["final_mark"] = payload["final_mark"]
            row["notebook_found"] = bool(payload["files"]["notebooks"])
            row["report_found"] = bool(payload["files"]["report"])
            row["dataset_found"] = bool(payload["files"]["cleaned_dataset"])
            row["execution_errors"] = "; ".join(payload["execution_errors"]) or ""
            row["error"] = ""
            print(f"          -> FINAL MARK: {payload['final_mark']:.2f} / 20.00")

            for task, items in payload["details"].items():
                for it in items:
                    lost = round(it["max_marks"] - it["marks"], 3)
                    if lost >= 0.005:
                        deduction_rows.append({
                            "student_folder": label,
                            "roll_no": identity["roll_no"],
                            "student_name": identity["student_name"],
                            "task": task,
                            "criterion": it["criterion"],
                            "marks_awarded": it["marks"],
                            "max_marks": it["max_marks"],
                            "marks_lost": lost,
                            "status": it["status"],
                            "explanation": it["evidence"] or "No matching evidence found in "
                                           "the notebook/report for this criterion.",
                            "graded_at": graded_at,
                            "source_batch": source_batch,
                        })
        except Exception as e:
            row["error"] = f"{type(e).__name__}: {e}"
            for task in task_names:
                row[task] = None
            row["raw_total"] = None
            row["final_mark"] = None
            row["notebook_found"] = None
            row["report_found"] = None
            row["dataset_found"] = None
            row["execution_errors"] = ""
            print(f"          -> FAILED: {row['error']}")
            traceback.print_exc()
        summary_rows.append(row)

    new_summary_df = pd.DataFrame(summary_rows, columns=SUMMARY_COLS)
    new_deductions_df = pd.DataFrame(deduction_rows, columns=DEDUCTION_COLS)
    new_folders = set(new_summary_df["student_folder"])

    if args.fresh or not summary_out.exists():
        combined_summary = new_summary_df
        combined_deductions = new_deductions_df
        merge_note = "started fresh"
    else:
        old_summary_df, old_deductions_df = load_existing_sheets(summary_out)
        # Re-grading a student_folder that's already in the sheet replaces
        # their old row/deduction-rows rather than duplicating them; a
        # student_folder never seen before is appended as a new row.
        kept_summary = old_summary_df[~old_summary_df["student_folder"].isin(new_folders)]
        kept_deductions = old_deductions_df[~old_deductions_df["student_folder"].isin(new_folders)]
        combined_summary = pd.concat([kept_summary, new_summary_df], ignore_index=True)
        combined_deductions = pd.concat([kept_deductions, new_deductions_df], ignore_index=True)
        merge_note = (f"merged into existing workbook ({len(old_summary_df)} prior row(s), "
                       f"{len(kept_summary)} kept + {len(new_summary_df)} new/updated)")

    combined_summary = combined_summary.sort_values(
        by=["roll_no", "student_folder"], kind="stable"
    ).reset_index(drop=True)
    combined_deductions = combined_deductions.sort_values(
        by=["roll_no", "student_folder", "task"], kind="stable"
    ).reset_index(drop=True)

    with pd.ExcelWriter(summary_out, engine="openpyxl") as writer:
        combined_summary.to_excel(writer, sheet_name="Summary", index=False)
        combined_deductions.to_excel(writer, sheet_name="Deductions", index=False)

        for sheet_name, df in (("Summary", combined_summary), ("Deductions", combined_deductions)):
            ws = writer.sheets[sheet_name]
            ws.freeze_panes = "A2"
            for col_idx, col in enumerate(df.columns, 1):
                width = min(60, max(12, int(df[col].astype(str).str.len().clip(upper=60).max()
                                             if len(df) else 12), len(str(col)) + 2))
                ws.column_dimensions[ws.cell(row=1, column=col_idx).column_letter].width = width

    print(f"\n[batch] Done. {len(summary_rows)} submission(s) graded this run ({merge_note}).")
    print(f"[batch] Class grades workbook: {summary_out}")
    print(f"[batch]   - 'Summary' sheet: {len(combined_summary)} student row(s) total, "
          f"all task scores + final mark.")
    print(f"[batch]   - 'Deductions' sheet: {len(combined_deductions)} row(s) total, one per "
          f"criterion that lost marks, with the evidence-based explanation for each.")
    print("[batch] Each student's individual grading_report.txt / grading_result.json "
          "were written next to their own files, same as running grader.py directly.")
    print("[batch] Point this same command at your next downloaded batch and it will "
          "keep adding to this same workbook. Use --fresh to start it over instead.")


if __name__ == "__main__":
    main()
