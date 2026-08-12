#!/usr/bin/env python3
"""
Lenient local rule-based grader for:
Assignment 1 - Data Preprocessing

Usage:
    python grader.py PATH_TO_STUDENT_FOLDER
    python grader.py PATH_TO_STUDENT_FOLDER --no-execute
    python grader.py PATH_TO_STUDENT_FOLDER --round 0.25

Outputs (inside the student folder by default):
    grading_report.txt
    grading_result.json

IMPORTANT:
Student notebooks are arbitrary Python code. Execute them only in an isolated
virtual environment/container that does not contain sensitive files or secrets.
"""

from __future__ import annotations

import argparse
import json
import math
import re
import sys
import traceback
import shutil
import zipfile
import hashlib
from dataclasses import dataclass, asdict
from pathlib import Path
from typing import List, Tuple, Dict, Optional, Any

import nbformat
import pandas as pd
from pypdf import PdfReader

try:
    from nbconvert.preprocessors import ExecutePreprocessor
except Exception:
    ExecutePreprocessor = None

try:
    from docx import Document
except Exception:
    Document = None


# -----------------------------
# Rubric: total = 20.00
# -----------------------------
RUBRIC = {
    "Task 1 — Dataset Understanding": [
        ("Dataset loaded successfully", 0.20),
        ("Dimensions shown", 0.20),
        ("Attribute/column names shown", 0.20),
        ("Data types identified", 0.25),
        ("First five records displayed", 0.20),
        ("Descriptive statistics shown", 0.30),
        ("Numerical & categorical columns identified", 0.30),
        ("Brief dataset explanation", 0.35),
    ],
    "Task 2 — Data Quality Assessment": [
        ("Missing values checked", 0.60),
        ("Duplicate records checked", 0.50),
        ("Inconsistent categorical values checked", 0.60),
        ("Outliers investigated", 0.70),
        ("Invalid entries investigated", 0.50),
        ("Data-type issues investigated", 0.50),
        ("Findings summarized clearly/table", 0.60),
    ],
    "Task 3 — Data Cleaning": [
        ("Appropriate cleaning operations performed", 2.20),
        ("Python implementation/code", 0.60),
        ("Before/after evidence", 0.50),
        ("Reason for cleaning decisions", 0.50),
        ("Final cleaned data reasonably consistent", 0.20),
    ],
    "Task 4 — Data Transformation": [
        ("Transformation #1", 0.60),
        ("Transformation #2", 0.60),
        ("Transformation #3", 0.60),
        ("Before/after comparison", 0.60),
        ("Correct/sensible implementation", 0.40),
        ("Brief reasoning", 0.20),
    ],
    "Task 5 — Data Reduction": [
        ("Reduction technique #1", 0.90),
        ("Reduction technique #2", 0.90),
        ("Reason for selecting techniques", 0.50),
        ("Dataset size before/after", 0.40),
        ("Implementation reasonably correct", 0.30),
    ],
    "Task 6 — Proximity Measures": [
        ("About 20 records selected", 0.20),
        ("First distance/similarity measure", 0.40),
        ("Second distance/similarity measure", 0.40),
        ("Calculations reasonably correct", 0.40),
        ("Results interpreted", 0.30),
        ("Most similar customers identified", 0.30),
    ],
    "Task 7 — Reflection Report": [
        ("Preprocessing challenges discussed", 0.35),
        ("Greatest-impact step discussed", 0.35),
        ("Remaining problems discussed", 0.30),
        ("ML algorithm recommended with reasoning", 0.35),
        ("Deployment preprocessing discussed", 0.35),
        ("Overall coherence/completeness", 0.30),
    ],
}

TASK_MAX = {k: round(sum(x[1] for x in v), 2) for k, v in RUBRIC.items()}


# -----------------------------
# Helpers
# -----------------------------
@dataclass
class CriterionResult:
    criterion: str
    max_marks: float
    marks: float
    status: str
    evidence: str


def norm(s: str) -> str:
    return re.sub(r"\s+", " ", (s or "")).strip().lower()


def has(text: str, *patterns: str) -> bool:
    t = text.lower()
    return any(re.search(p, t, flags=re.I | re.S) for p in patterns)


def all_has(text: str, *patterns: str) -> bool:
    t = text.lower()
    return all(re.search(p, t, flags=re.I | re.S) for p in patterns)


def any_keyword(text: str, words: List[str]) -> bool:
    t = text.lower()
    return any(w.lower() in t for w in words)


def evidence_for(text: str, patterns: List[str], fallback: str = "") -> str:
    flat = re.sub(r"\s+", " ", text)
    for p in patterns:
        m = re.search(p, flat, flags=re.I)
        if m:
            a = max(0, m.start() - 70)
            b = min(len(flat), m.end() + 120)
            snip = flat[a:b].strip()
            return snip[:260]
    return fallback


def add_result(results, criterion, max_marks, ratio, status, evidence):
    ratio = max(0.0, min(1.0, ratio))
    marks = round(max_marks * ratio, 3)
    results.append(CriterionResult(criterion, max_marks, marks, status, evidence))


def round_to_step(x: float, step: float) -> float:
    if step <= 0:
        return round(x, 2)
    return round(round(x / step) * step, 2)


def read_pdf_text(pdf_path: Optional[Path]) -> Tuple[str, int, Optional[str]]:
    if not pdf_path:
        return "", 0, None
    try:
        reader = PdfReader(str(pdf_path))
        txt = "\n".join((p.extract_text() or "") for p in reader.pages)
        return txt, len(reader.pages), None
    except Exception as e:
        return "", 0, f"Could not read PDF: {e}"


def read_notebook(nb_path: Optional[Path], execute: bool, timeout: int) -> Tuple[str, str, Optional[str], Optional[Path]]:
    """
    Returns: source_text, output_text, execution_error, executed_notebook_path
    Grading continues even if execution fails.
    """
    if not nb_path:
        return "", "", "No notebook found.", None

    try:
        nb = nbformat.read(str(nb_path), as_version=4)
    except Exception as e:
        return "", "", f"Could not read notebook: {e}", None

    exec_error = None
    executed_path = None

    if execute:
        if ExecutePreprocessor is None:
            exec_error = "nbconvert execution support is not installed."
        else:
            try:
                ep = ExecutePreprocessor(timeout=timeout, kernel_name="python3", allow_errors=True)
                ep.preprocess(nb, {"metadata": {"path": str(nb_path.parent)}})
                executed_path = nb_path.parent / f"{nb_path.stem}_executed.ipynb"
                nbformat.write(nb, str(executed_path))
            except Exception as e:
                exec_error = f"Notebook execution failed: {type(e).__name__}: {e}"

    src_parts = []
    out_parts = []

    for cell in nb.cells:
        src_parts.append(cell.get("source", ""))
        if cell.get("cell_type") == "code":
            for out in cell.get("outputs", []):
                ot = out.get("output_type")
                if ot == "stream":
                    out_parts.append(str(out.get("text", "")))
                elif ot in ("execute_result", "display_data"):
                    data = out.get("data", {})
                    for k in ("text/plain", "text/markdown", "text/html"):
                        if k in data:
                            out_parts.append(str(data[k]))
                elif ot == "error":
                    out_parts.append(
                        f"{out.get('ename','Error')}: {out.get('evalue','')}"
                    )

    return "\n".join(src_parts), "\n".join(out_parts), exec_error, executed_path



# -----------------------------
# Robust submission discovery
# -----------------------------
IGNORE_DIRS = {
    ".git", ".svn", ".hg", "__pycache__", ".ipynb_checkpoints",
    ".venv", "venv", "env", "node_modules", ".idea", ".vscode",
}
IGNORE_FILES = {
    "grading_report.txt", "grading_result.json",
}
REPORT_EXTS = {".pdf", ".docx", ".txt", ".md"}
DATA_EXTS = {".csv", ".xlsx"}
CODE_EXTS = {".ipynb", ".py"}


def _is_ignored_path(p: Path) -> bool:
    parts = {x.lower() for x in p.parts}
    if parts & IGNORE_DIRS:
        return True
    if p.name.lower() in IGNORE_FILES:
        return True
    if p.name.lower().endswith("_executed.ipynb"):
        return True
    return False


def _safe_extract_zip(zip_path: Path, dest: Path,
                      max_files: int = 3000,
                      max_total_bytes: int = 750 * 1024 * 1024) -> None:
    """Extract a ZIP while blocking path traversal / absurdly large archives."""
    dest.mkdir(parents=True, exist_ok=True)
    dest_real = dest.resolve()

    with zipfile.ZipFile(zip_path) as z:
        infos = [i for i in z.infolist() if not i.is_dir()]
        if len(infos) > max_files:
            raise ValueError(f"Archive contains too many files ({len(infos)} > {max_files}).")

        total = sum(max(0, i.file_size) for i in infos)
        if total > max_total_bytes:
            raise ValueError(
                f"Archive is too large when extracted "
                f"({total / (1024**2):.1f} MB > {max_total_bytes / (1024**2):.0f} MB)."
            )

        for info in z.infolist():
            target = (dest / info.filename).resolve()
            if dest_real != target and dest_real not in target.parents:
                raise ValueError(f"Unsafe archive path blocked: {info.filename}")
        z.extractall(dest)


def prepare_submission(input_path: Path, requested_output: Optional[Path] = None
                       ) -> Tuple[Path, Path, List[str]]:
    """
    Accept either:
      - a folder with arbitrarily nested student files,
      - any file inside that folder,
      - or a .zip submission.

    Also unpacks nested ZIPs found inside the submission (up to two passes).
    Returns: scan_root, output_dir, notes
    """
    input_path = input_path.expanduser().resolve()
    if not input_path.exists():
        raise FileNotFoundError(f"Submission path does not exist: {input_path}")

    notes: List[str] = []

    if input_path.is_file() and input_path.suffix.lower() == ".zip":
        output_dir = (requested_output or
                      (input_path.parent / f"{input_path.stem}_grading_output")).resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
        root = output_dir / "unpacked_submission"

        if root.exists():
            shutil.rmtree(root)
        _safe_extract_zip(input_path, root)
        notes.append(f"Extracted input ZIP: {input_path.name}")
    else:
        root = input_path.parent if input_path.is_file() else input_path
        output_dir = (requested_output or root).resolve()
        output_dir.mkdir(parents=True, exist_ok=True)

    # If the submission folder itself contains ZIPs (common LMS nesting),
    # unpack them and include their contents in discovery.
    unpack_root = root / ".grader_unpacked_archives"
    seen: set[str] = set()

    for _ in range(2):  # enough for zip-inside-zip without runaway recursion
        archives = [
            p for p in root.rglob("*.zip")
            if p.is_file() and not _is_ignored_path(p)
            and ".grader_unpacked_archives" not in p.parts
        ]
        fresh = []
        for zp in archives:
            key = str(zp.resolve())
            if key not in seen:
                seen.add(key)
                fresh.append(zp)

        if not fresh:
            break

        for zp in fresh:
            digest = hashlib.sha1(str(zp).encode()).hexdigest()[:8]
            dest = unpack_root / f"{zp.stem}_{digest}"
            try:
                if dest.exists():
                    shutil.rmtree(dest)
                _safe_extract_zip(zp, dest)
                notes.append(f"Extracted nested ZIP: {zp.relative_to(root)}")
            except Exception as e:
                notes.append(f"Skipped ZIP {zp.name}: {e}")

    return root.resolve(), output_dir, notes


def _all_candidate_files(root: Path, suffixes: set[str]) -> List[Path]:
    out = []
    for p in root.rglob("*"):
        if not p.is_file() or _is_ignored_path(p):
            continue
        if p.suffix.lower() in suffixes:
            out.append(p)
    return out


def _read_notebook_source_quick(p: Path) -> str:
    try:
        nb = nbformat.read(str(p), as_version=4)
        return "\n".join(c.get("source", "") for c in nb.cells)
    except Exception:
        return ""


def _read_report_quick(p: Path) -> str:
    try:
        if p.suffix.lower() == ".pdf":
            reader = PdfReader(str(p))
            # Ranking only needs a sample.
            return "\n".join((pg.extract_text() or "") for pg in reader.pages[:4])
        if p.suffix.lower() == ".docx" and Document is not None:
            doc = Document(str(p))
            return "\n".join(x.text for x in doc.paragraphs[:120])
        if p.suffix.lower() in {".txt", ".md"}:
            return p.read_text(encoding="utf-8", errors="ignore")[:30000]
    except Exception:
        pass
    return ""


def _score_notebook(p: Path) -> Tuple[float, str]:
    name = p.name.lower()
    score = 0.0
    reasons = []

    name_weights = {
        "preprocess": 7, "assignment": 5, "task": 3,
        "data": 2, "clean": 2, "notebook": 1,
    }
    for word, w in name_weights.items():
        if word in name:
            score += w
            reasons.append(f"name:{word}+{w}")

    if any(x in name for x in ["demo", "example", "tutorial", "practice"]):
        score -= 3

    src = _read_notebook_source_quick(p)
    low = src.lower()
    content_signals = [
        ("read_csv", 4), ("pandas", 2), ("isnull", 1), ("isna", 1),
        ("duplicated", 1), ("outlier", 1), ("standardscaler", 2),
        ("minmaxscaler", 2), ("pca", 2), ("euclidean", 2),
        ("manhattan", 2), ("cosine", 2), ("jaccard", 2),
        ("task 1", 1), ("task 2", 1), ("task 3", 1),
        ("task 4", 1), ("task 5", 1), ("task 6", 1),
    ]
    for sig, w in content_signals:
        if sig in low:
            score += w

    if len(src) > 1500:
        score += 1

    return score, ", ".join(reasons) or "content-based relevance"


def _score_report(p: Path) -> Tuple[float, str]:
    name = p.name.lower()
    score = 0.0
    reasons = []

    for word, w in {
        "report": 8, "reflection": 7, "preprocess": 4,
        "assignment": 2, "final": 2, "task7": 3, "task 7": 3,
    }.items():
        if word in name:
            score += w
            reasons.append(f"name:{word}+{w}")

    txt = _read_report_quick(p).lower()
    for sig, w in [
        ("preprocessing challenges", 6),
        ("greatest impact", 5),
        ("additional preprocessing", 5),
        ("before deployment", 4),
        ("machine learning algorithm", 3),
        ("data quality", 2),
        ("data cleaning", 2),
        ("data transformation", 2),
        ("data reduction", 2),
        ("proximity", 2),
    ]:
        if sig in txt:
            score += w

    # Try not to accidentally select a copy of the assignment prompt.
    if "practical coding assignment" in txt and "students must submit" in txt:
        score -= 10
        reasons.append("looks-like-question-paper:-10")

    if p.suffix.lower() == ".pdf":
        score += 1  # preferred deliverable, but DOCX/TXT still accepted leniently

    return score, ", ".join(reasons) or "content-based relevance"


def _read_table(p: Path) -> pd.DataFrame:
    if p.suffix.lower() == ".csv":
        # sep=None is more tolerant of commas/semicolons/tabs.
        try:
            return pd.read_csv(p)
        except Exception:
            return pd.read_csv(p, sep=None, engine="python")
    if p.suffix.lower() == ".xlsx":
        return pd.read_excel(p)
    raise ValueError(f"Unsupported dataset format: {p.suffix}")


def inspect_dataset(data_path: Optional[Path]) -> Dict[str, Any]:
    info: Dict[str, Any] = {
        "exists": bool(data_path),
        "readable": False,
        "rows": None,
        "cols": None,
        "missing": None,
        "duplicates": None,
        "error": None,
        "format": data_path.suffix.lower() if data_path else None,
    }
    if not data_path:
        return info
    try:
        df = _read_table(data_path)
        info.update({
            "readable": True,
            "rows": int(df.shape[0]),
            "cols": int(df.shape[1]),
            "missing": int(df.isna().sum().sum()),
            "duplicates": int(df.duplicated().sum()),
        })
    except Exception as e:
        info["error"] = str(e)
    return info


def _score_dataset(p: Path, notebook_source: str = "") -> Tuple[float, str, Dict[str, Any]]:
    name = p.name.lower()
    score = 0.0
    reasons = []

    for word, w in {
        "clean": 9, "processed": 7, "preprocessed": 8,
        "final": 4, "modified": 3, "output": 2,
    }.items():
        if word in name:
            score += w
            reasons.append(f"name:{word}+{w}")

    for word, w in {"raw": -5, "original": -5, "source": -2}.items():
        if word in name:
            score += w
            reasons.append(f"name:{word}{w}")

    # If notebook explicitly writes this file, that's strong evidence.
    if p.name.lower() in notebook_source.lower():
        score += 6
        reasons.append("referenced-in-notebook+6")

    info = inspect_dataset(p)
    if info["readable"]:
        score += 2
        if info["missing"] == 0:
            score += 1
        if info["duplicates"] == 0:
            score += 1
        if (info["rows"] or 0) > 5 and (info["cols"] or 0) > 1:
            score += 1
    else:
        score -= 5

    return score, ", ".join(reasons) or "content-based relevance", info


def discover_submission_files(root: Path) -> Dict[str, Any]:
    """
    Recursively discovers relevant files and ranks by both filename and content.
    Multiple relevant notebooks are retained so split submissions are graded fairly.
    """
    notebooks = _all_candidate_files(root, {".ipynb"})
    scripts = _all_candidate_files(root, {".py"})
    reports = _all_candidate_files(root, REPORT_EXTS)
    datasets = _all_candidate_files(root, DATA_EXTS)

    nb_scored = []
    for p in notebooks:
        score, why = _score_notebook(p)
        nb_scored.append((score, p, why))
    nb_scored.sort(key=lambda x: (-x[0], len(str(x[1])), str(x[1]).lower()))

    selected_nbs: List[Path] = []
    if nb_scored:
        best = nb_scored[0][0]
        # Keep all plausibly relevant split notebooks, but cap to prevent
        # accidentally ingesting a giant unrelated notebook collection.
        cutoff = max(3.0, best - 8.0)
        selected_nbs = [p for sc, p, _ in nb_scored if sc >= cutoff][:8]
        if not selected_nbs:
            selected_nbs = [nb_scored[0][1]]

    combined_nb_source = "\n".join(_read_notebook_source_quick(p) for p in selected_nbs)

    # Supplemental .py files can contain helper preprocessing code imported by notebook.
    py_scored = []
    for p in scripts:
        try:
            txt = p.read_text(encoding="utf-8", errors="ignore")
        except Exception:
            txt = ""
        low = txt.lower()
        sc = sum(
            w for sig, w in [
                ("pandas", 1), ("read_csv", 2), ("fillna", 2),
                ("drop_duplicates", 2), ("standardscaler", 2),
                ("minmaxscaler", 2), ("pca", 2), ("euclidean", 2),
            ] if sig in low
        )
        if sc >= 2:
            py_scored.append((sc, p))
    py_scored.sort(key=lambda x: -x[0])
    selected_scripts = [p for _, p in py_scored[:6]]

    report_scored = []
    for p in reports:
        sc, why = _score_report(p)
        report_scored.append((sc, p, why))
    report_scored.sort(key=lambda x: (-x[0], len(str(x[1])), str(x[1]).lower()))
    selected_report = report_scored[0][1] if report_scored else None

    data_scored = []
    code_ref = combined_nb_source
    for p in datasets:
        sc, why, info = _score_dataset(p, code_ref)
        data_scored.append((sc, p, why, info))
    data_scored.sort(key=lambda x: (-x[0], len(str(x[1])), str(x[1]).lower()))
    selected_dataset = data_scored[0][1] if data_scored else None

    def rel(p: Path) -> str:
        try:
            return str(p.relative_to(root))
        except Exception:
            return str(p)

    return {
        "notebooks": selected_nbs,
        "scripts": selected_scripts,
        "report": selected_report,
        "dataset": selected_dataset,
        "candidates": {
            "notebooks": [
                {"path": rel(p), "score": sc, "reason": why}
                for sc, p, why in nb_scored
            ],
            "scripts": [
                {"path": rel(p), "score": sc}
                for sc, p in py_scored
            ],
            "reports": [
                {"path": rel(p), "score": sc, "reason": why}
                for sc, p, why in report_scored
            ],
            "datasets": [
                {"path": rel(p), "score": sc, "reason": why, "inspection": info}
                for sc, p, why, info in data_scored
            ],
        },
    }


def read_report_text(report_path: Optional[Path]) -> Tuple[str, int, Optional[str]]:
    """Read PDF primarily, but accept DOCX/TXT/MD leniently as report evidence."""
    if not report_path:
        return "", 0, None
    try:
        ext = report_path.suffix.lower()
        if ext == ".pdf":
            reader = PdfReader(str(report_path))
            txt = "\n".join((p.extract_text() or "") for p in reader.pages)
            return txt, len(reader.pages), None
        if ext == ".docx":
            if Document is None:
                return "", 0, "python-docx is not installed."
            doc = Document(str(report_path))
            txt = "\n".join(p.text for p in doc.paragraphs)
            return txt, 0, None
        if ext in {".txt", ".md"}:
            return report_path.read_text(encoding="utf-8", errors="ignore"), 0, None
        return "", 0, f"Unsupported report type: {ext}"
    except Exception as e:
        return "", 0, f"Could not read report: {e}"


def read_multiple_notebooks(nb_paths: List[Path], execute: bool, timeout: int
                            ) -> Tuple[str, str, List[str], List[Path]]:
    sources, outputs, errors, executed = [], [], [], []
    for p in nb_paths:
        src, out, err, exe = read_notebook(p, execute=execute, timeout=timeout)
        sources.append(f"\n# ===== NOTEBOOK: {p.name} =====\n{src}")
        outputs.append(f"\n# ===== OUTPUTS: {p.name} =====\n{out}")
        if err:
            errors.append(f"{p}: {err}")
        if exe:
            executed.append(exe)
    return "\n".join(sources), "\n".join(outputs), errors, executed


def read_supplemental_scripts(paths: List[Path]) -> str:
    parts = []
    for p in paths:
        try:
            txt = p.read_text(encoding="utf-8", errors="ignore")
            parts.append(f"\n# ===== SCRIPT: {p.name} =====\n{txt}")
        except Exception:
            continue
    return "\n".join(parts)


# -----------------------------
# Evidence detection
# -----------------------------
def transformation_types(text: str) -> List[str]:
    checks = {
        "Min-Max Normalization": [
            r"minmaxscaler", r"min[\s_-]*max", r"\(.*-.*min.*\).*\/.*max.*-.*min"
        ],
        "Standardization": [
            r"standardscaler", r"standardiz", r"z[\s_-]*score", r"zscore"
        ],
        "Robust Scaling": [r"robustscaler", r"robust[\s_-]*scal"],
        "Log Transformation": [r"log1p", r"np\.log\b", r"log[\s_-]*transform"],
        "Label Encoding": [r"labelencoder", r"label[\s_-]*encod"],
        "One-Hot Encoding": [r"onehotencoder", r"get_dummies", r"one[\s_-]*hot"],
    }
    found = []
    for name, pats in checks.items():
        if any(re.search(p, text, flags=re.I | re.S) for p in pats):
            found.append(name)
    return found


def reduction_types(text: str) -> List[str]:
    checks = {
        "Feature Selection": [
            r"selectkbest", r"feature[\s_-]*selection", r"mutual_info",
            r"chi2\b", r"rfe\b", r"variance(threshold)?"
        ],
        "PCA": [r"\bpca\b", r"principal component"],
        "Random Sampling": [r"\.sample\s*\(", r"random[\s_-]*sampl"],
        "Correlation Removal": [
            r"correlation[\s_-]*(based|feature|remov|drop)",
            r"corr\s*\(", r"\.corr\s*\("
        ],
    }
    found = []
    for name, pats in checks.items():
        if any(re.search(p, text, flags=re.I | re.S) for p in pats):
            found.append(name)
    return found


def proximity_types(text: str) -> List[str]:
    checks = {
        "Euclidean": [r"euclidean", r"metric\s*=\s*['\"]euclidean"],
        "Manhattan": [r"manhattan", r"cityblock", r"metric\s*=\s*['\"]manhattan"],
        "Cosine": [r"cosine_similarity", r"cosine distance", r"metric\s*=\s*['\"]cosine"],
        "Jaccard": [r"jaccard", r"metric\s*=\s*['\"]jaccard"],
    }
    found = []
    for name, pats in checks.items():
        if any(re.search(p, text, flags=re.I | re.S) for p in pats):
            found.append(name)
    return found


def cleaning_types(text: str) -> List[str]:
    checks = {
        "Missing-value handling": [
            r"fillna\s*\(", r"dropna\s*\(", r"simpleimputer", r"imput"
        ],
        "Duplicate removal": [r"drop_duplicates\s*\("],
        "Category standardization": [
            r"\.str\.strip", r"\.str\.lower", r"\.str\.title", r"\.replace\s*\(",
            r"category.*standard", r"standardiz.*categor"
        ],
        "Data-type conversion": [
            r"astype\s*\(", r"to_numeric\s*\(", r"to_datetime\s*\("
        ],
        "Noise handling": [r"noise", r"smooth", r"clip\s*\("],
        "Outlier treatment": [
            r"outlier.*(remove|treat|cap|clip|replace)",
            r"\.clip\s*\(", r"winsor", r"quantile\s*\("
        ],
    }
    found = []
    for name, pats in checks.items():
        if any(re.search(p, text, flags=re.I | re.S) for p in pats):
            found.append(name)
    return found


def grade(corpus: str, code: str, outputs: str, pdf_text: str, csv_info: Dict) -> Dict[str, List[CriterionResult]]:
    """
    Credit-first, lenient grading:
    - equivalent methods accepted
    - partial credit is generous
    - same absence is not repeatedly penalized unless a separate deliverable is independently required
    """
    c = corpus
    results: Dict[str, List[CriterionResult]] = {}

    # ---------- Task 1 ----------
    r = []
    ok = has(code, r"pd\.read_csv\s*\(", r"read_csv\s*\(") or has(outputs, r"customer")
    add_result(r, "Dataset loaded successfully", 0.20, 1 if ok else 0,
               "Full" if ok else "Missing",
               evidence_for(code, [r"read_csv\s*\("], "Dataset loading evidence not found."))

    ok = has(code + outputs, r"\.shape\b", r"dimensions?", r"rows?.*columns?")
    add_result(r, "Dimensions shown", 0.20, 1 if ok else 0,
               "Full" if ok else "Missing",
               evidence_for(code + outputs, [r"\.shape\b", r"dimensions?"]))

    ok = has(code + outputs, r"\.columns\b", r"column names", r"attributes?")
    add_result(r, "Attribute/column names shown", 0.20, 1 if ok else 0,
               "Full" if ok else "Missing",
               evidence_for(code + outputs, [r"\.columns\b", r"column names"]))

    ok = has(code + outputs, r"\.dtypes\b", r"\.info\s*\(", r"data types?")
    add_result(r, "Data types identified", 0.25, 1 if ok else 0,
               "Full" if ok else "Missing",
               evidence_for(code + outputs, [r"\.dtypes\b", r"\.info\s*\(", r"data types?"]))

    ok = has(code, r"\.head\s*\(\s*5?\s*\)", r"\.head\s*\(") or has(outputs, r"customer")
    add_result(r, "First five records displayed", 0.20, 1 if ok else 0,
               "Full" if ok else "Missing",
               evidence_for(code, [r"\.head\s*\("]))

    ok = has(code + outputs, r"\.describe\s*\(", r"descriptive statistics")
    add_result(r, "Descriptive statistics shown", 0.30, 1 if ok else 0,
               "Full" if ok else "Missing",
               evidence_for(code + outputs, [r"\.describe\s*\(", r"descriptive statistics"]))

    numcat = has(c, r"select_dtypes", r"numerical.*categorical", r"categorical.*numerical")
    one_side = has(c, r"numerical", r"categorical", r"object dtype")
    ratio = 1 if numcat else (0.75 if one_side else 0)
    add_result(r, "Numerical & categorical columns identified", 0.30, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(c, [r"select_dtypes", r"numerical", r"categorical"]))

    exp_words = ["customer", "dataset", "age", "income", "spending", "gender", "purchase", "marketing"]
    hit = sum(w in pdf_text.lower() or w in code.lower() for w in exp_words)
    ratio = 1 if hit >= 4 else (0.8 if hit >= 2 else 0)
    add_result(r, "Brief dataset explanation", 0.35, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(pdf_text + "\n" + code, [r"dataset", r"customer"]))
    results["Task 1 — Dataset Understanding"] = r

    # ---------- Task 2 ----------
    r = []
    checks = [
        ("Missing values checked", 0.60,
         [r"isnull\s*\(", r"isna\s*\(", r"missing values?", r"null values?"]),
        ("Duplicate records checked", 0.50,
         [r"duplicated\s*\(", r"duplicate records?", r"duplicates?"]),
        ("Inconsistent categorical values checked", 0.60,
         [r"value_counts\s*\(", r"unique\s*\(", r"inconsistent categor", r"\.str\.strip", r"\.str\.lower"]),
        ("Outliers investigated", 0.70,
         [r"\biqr\b", r"outliers?", r"boxplot", r"z[\s_-]*score", r"quantile\s*\("]),
        ("Invalid entries investigated", 0.50,
         [r"invalid entr", r"invalid values?", r"\.between\s*\(", r"negative values?", r"range check", r"regex"]),
        ("Data-type issues investigated", 0.50,
         [r"data[\s_-]*type issues?", r"\.dtypes\b", r"\.info\s*\(", r"astype\s*\(", r"to_numeric\s*\("]),
    ]
    for crit, mx, pats in checks:
        ok = any(re.search(p, c, flags=re.I | re.S) for p in pats)
        add_result(r, crit, mx, 1 if ok else 0, "Full" if ok else "Missing",
                   evidence_for(c, pats))

    strong_table = has(c, r"summary table", r"impact") and has(c, r"problem|issue|column|count")
    weak_table = has(code, r"pd\.dataframe\s*\(") or has(c, r"findings", r"summary")
    ratio = 1 if strong_table else (0.75 if weak_table else 0)
    add_result(r, "Findings summarized clearly/table", 0.60, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(c, [r"summary table", r"findings", r"impact", r"pd\.dataframe\s*\("]))
    results["Task 2 — Data Quality Assessment"] = r

    # ---------- Task 3 ----------
    r = []
    cleans = cleaning_types(c)
    # Lenient: 2 sensible cleaning operations can still receive almost full credit.
    if len(cleans) >= 3:
        ratio = 1.0
    elif len(cleans) == 2:
        ratio = 0.90
    elif len(cleans) == 1:
        ratio = 0.75
    else:
        ratio = 0.0
    add_result(r, "Appropriate cleaning operations performed", 2.20, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               ", ".join(cleans) if cleans else "No clear cleaning operation detected.")

    impl = len(cleans) >= 1 and has(code, r"drop|fill|replace|astype|clip|imput|quantile|str\.")
    add_result(r, "Python implementation/code", 0.60, 1 if impl else (0.7 if cleans else 0),
               "Full" if impl else ("Partial" if cleans else "Missing"),
               evidence_for(code, [r"fillna\s*\(", r"drop_duplicates\s*\(", r"astype\s*\(", r"\.replace\s*\(", r"\.clip\s*\("]))

    before_after = has(c, r"before.*after", r"after.*before") or (
        len(re.findall(r"\.shape\b", code, flags=re.I)) >= 2
    ) or (
        len(re.findall(r"isnull|isna|duplicated", code, flags=re.I)) >= 2
    )
    add_result(r, "Before/after evidence", 0.50, 1 if before_after else (0.75 if len(cleans) >= 2 else 0),
               "Full" if before_after else ("Partial" if len(cleans) >= 2 else "Missing"),
               evidence_for(c, [r"before", r"after", r"\.shape\b"]))

    reason = has(pdf_text + "\n" + code, r"\breason\b", r"\bbecause\b", r"to handle", r"to remove", r"to standardize", r"to avoid")
    add_result(r, "Reason for cleaning decisions", 0.50, 1 if reason else (0.75 if len(cleans) >= 2 else 0),
               "Full" if reason else ("Partial" if len(cleans) >= 2 else "Missing"),
               evidence_for(pdf_text + "\n" + code, [r"\breason\b", r"\bbecause\b", r"to handle", r"to remove"]))

    if csv_info["readable"]:
        good = (csv_info["missing"] == 0 and csv_info["duplicates"] == 0)
        ratio = 1 if good else 0.85  # do not over-penalize if a small issue remains
        ev = f"Cleaned CSV: {csv_info['rows']} rows × {csv_info['cols']} cols; missing={csv_info['missing']}, duplicates={csv_info['duplicates']}."
    elif has(code, r"to_csv\s*\("):
        ratio = 0.9
        ev = "Notebook contains code exporting a CSV."
    else:
        ratio = 0.65 if len(cleans) >= 2 else 0
        ev = "No separate readable cleaned CSV detected."
    add_result(r, "Final cleaned data reasonably consistent", 0.20, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"), ev)
    results["Task 3 — Data Cleaning"] = r

    # ---------- Task 4 ----------
    r = []
    trans = transformation_types(c)
    for i in range(3):
        if i < len(trans):
            add_result(r, f"Transformation #{i+1}", 0.60, 1, "Full", trans[i])
        else:
            # If at least one transformation exists, grant modest partial credit for a
            # transformation discussed but not clearly identifiable.
            partial = 0.0
            add_result(r, f"Transformation #{i+1}", 0.60, partial, "Missing",
                       "No additional distinct transformation detected.")

    ba = has(c, r"before.*after", r"original.*transformed", r"before transformation", r"after transformation")
    ratio = 1 if ba else (0.8 if len(trans) >= 3 else (0.65 if len(trans) >= 2 else 0))
    add_result(r, "Before/after comparison", 0.60, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(c, [r"before", r"after", r"original", r"transformed"]))

    impl = len(trans) >= 1 and has(code, r"fit_transform|transform\s*\(|get_dummies|log1p|labelencoder|minmaxscaler|standardscaler|robustscaler")
    ratio = 1 if impl else (0.75 if len(trans) else 0)
    add_result(r, "Correct/sensible implementation", 0.40, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               ", ".join(trans) if trans else "No transformation implementation detected.")

    reason = has(pdf_text + "\n" + code, r"transform.*because", r"scal.*because", r"encoding.*because", r"\breason\b", r"to (scale|normalize|standardize|encode)")
    ratio = 1 if reason else (0.8 if len(trans) >= 3 else 0)
    add_result(r, "Brief reasoning", 0.20, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(pdf_text + "\n" + code, [r"because", r"\breason\b", r"to scale", r"to encode"]))
    results["Task 4 — Data Transformation"] = r

    # ---------- Task 5 ----------
    r = []
    reds = reduction_types(c)
    for i in range(2):
        if i < len(reds):
            add_result(r, f"Reduction technique #{i+1}", 0.90, 1, "Full", reds[i])
        else:
            add_result(r, f"Reduction technique #{i+1}", 0.90, 0, "Missing",
                       "No additional distinct reduction technique detected.")

    reason = has(pdf_text + "\n" + code, r"\breason\b", r"\bbecause\b", r"selected.*(pca|feature|sampling|correlation)", r"why.*(pca|feature|sampling|correlation)")
    ratio = 1 if reason else (0.8 if len(reds) >= 2 else 0)
    add_result(r, "Reason for selecting techniques", 0.50, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(pdf_text + "\n" + code, [r"\breason\b", r"\bbecause\b", r"selected"]))

    shapes = len(re.findall(r"\.shape\b", code, flags=re.I))
    sizecmp = has(c, r"before.*after", r"original size", r"reduced size", r"dataset size") or shapes >= 2
    ratio = 1 if sizecmp else (0.75 if len(reds) >= 2 else 0)
    add_result(r, "Dataset size before/after", 0.40, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(c, [r"before", r"after", r"dataset size", r"\.shape\b"]))

    impl = len(reds) >= 1 and has(code, r"pca\s*\(|selectkbest|\.sample\s*\(|\.corr\s*\(|drop\s*\(")
    ratio = 1 if impl else (0.75 if len(reds) else 0)
    add_result(r, "Implementation reasonably correct", 0.30, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               ", ".join(reds) if reds else "No reduction implementation detected.")
    results["Task 5 — Data Reduction"] = r

    # ---------- Task 6 ----------
    r = []
    about20 = has(code, r"head\s*\(\s*20\s*[,)]", r"sample\s*\(\s*(n\s*=\s*)?20\s*[,)]", r"iloc\s*\[\s*\d*\s*:\s*20\s*\]", r"\b20 records\b")
    if about20:
        ratio = 1
    elif has(c, r"records selected", r"selected records", r"sample"):
        ratio = 0.8
    else:
        ratio = 0
    add_result(r, "About 20 records selected", 0.20, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(code + "\n" + pdf_text, [r"20", r"sample", r"selected records"]))

    prox = proximity_types(c)
    for i in range(2):
        if i < len(prox):
            add_result(r, ("First" if i == 0 else "Second") + " distance/similarity measure",
                       0.40, 1, "Full", prox[i])
        else:
            add_result(r, ("First" if i == 0 else "Second") + " distance/similarity measure",
                       0.40, 0, "Missing", "No additional distinct proximity measure detected.")

    calc = len(prox) >= 2 and has(code, r"pairwise|distance|similarity|euclidean|manhattan|cosine|jaccard|cdist|pdist")
    ratio = 1 if calc else (0.8 if len(prox) >= 2 else (0.6 if len(prox) == 1 else 0))
    add_result(r, "Calculations reasonably correct", 0.40, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(code, [r"pairwise", r"distance", r"similarity", r"euclidean", r"cosine"]))

    interp = has(pdf_text + "\n" + code, r"interpret", r"similar customers?", r"distance.*means", r"similarity.*means", r"closer", r"higher similarity")
    ratio = 1 if interp else (0.75 if len(prox) >= 2 else 0)
    add_result(r, "Results interpreted", 0.30, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(pdf_text + "\n" + code, [r"interpret", r"closer", r"higher similarity", r"distance"]))

    most = has(c, r"most similar", r"minimum distance", r"smallest distance", r"argmin", r"maximum similarity", r"highest similarity")
    ratio = 1 if most else (0.75 if len(prox) >= 2 and interp else 0)
    add_result(r, "Most similar customers identified", 0.30, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               evidence_for(c, [r"most similar", r"minimum distance", r"smallest distance", r"argmin", r"highest similarity"]))
    results["Task 6 — Proximity Measures"] = r

    # ---------- Task 7 ----------
    r = []
    refl = pdf_text + "\n" + code
    topics = [
        ("Preprocessing challenges discussed", 0.35,
         [r"challenge", r"difficult", r"issue.*preprocess"]),
        ("Greatest-impact step discussed", 0.35,
         [r"greatest impact", r"most impact", r"largest impact", r"significant impact"]),
        ("Remaining problems discussed", 0.30,
         [r"remaining problem", r"problems? remained", r"limitation", r"still remain"]),
        ("ML algorithm recommended with reasoning", 0.35,
         [r"recommend.*(logistic|random forest|xgboost|svm|knn|decision tree|gradient boost|classifier|algorithm)",
          r"(logistic|random forest|xgboost|svm|knn|decision tree|gradient boost).*(because|reason|suitable|recommend)"]),
        ("Deployment preprocessing discussed", 0.35,
         [r"before deployment", r"deployment", r"production.*preprocess", r"additional preprocessing"]),
    ]
    for crit, mx, pats in topics:
        ok = any(re.search(p, refl, flags=re.I | re.S) for p in pats)
        # Very lenient fallback: if reflection-like report is substantial, give partial.
        wc = len(re.findall(r"\b\w+\b", pdf_text))
        ratio = 1 if ok else (0.7 if wc >= 250 else 0)
        add_result(r, crit, mx, ratio,
                   "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
                   evidence_for(refl, pats, f"Reflection/report word count: ~{wc}."))

    wc = len(re.findall(r"\b\w+\b", pdf_text))
    # Approx 500 words requested; no strict penalty. 250+ is enough for full coherence credit.
    if wc >= 250:
        ratio = 1
    elif wc >= 150:
        ratio = 0.85
    elif wc >= 80:
        ratio = 0.70
    elif wc > 0:
        ratio = 0.5
    else:
        ratio = 0
    add_result(r, "Overall coherence/completeness", 0.30, ratio,
               "Full" if ratio == 1 else ("Partial" if ratio else "Missing"),
               f"PDF extracted word count: ~{wc}. (Approx. 500 requested, but grading is intentionally lenient.)")
    results["Task 7 — Reflection Report"] = r

    return results


def grade_submission(
    submission: Path,
    output: Optional[Path] = None,
    execute: bool = True,
    timeout: int = 120,
    round_step: float = 0.25,
    quiet: bool = False,
) -> Dict[str, Any]:
    """
    Grade a single submission (folder, file inside a folder, or ZIP).

    Writes grading_report.txt / grading_result.json into the resolved output
    directory and returns the same payload that is written to the JSON file,
    so callers (the CLI, or a batch runner) can reuse it without re-parsing.
    """
    def log(msg: str) -> None:
        if not quiet:
            print(msg)

    root, out_dir, prep_notes = prepare_submission(submission, output)
    discovery = discover_submission_files(root)

    nb_paths: List[Path] = discovery["notebooks"]
    script_paths: List[Path] = discovery["scripts"]
    report_path: Optional[Path] = discovery["report"]
    data_path: Optional[Path] = discovery["dataset"]

    def rel(p: Optional[Path]) -> str:
        if not p:
            return "NOT FOUND"
        try:
            return str(p.relative_to(root))
        except Exception:
            return str(p)

    log(f"[grader] Scan root: {root}")
    for note in prep_notes:
        log(f"[grader] {note}")

    if nb_paths:
        log("[grader] Selected notebook(s):")
        for p in nb_paths:
            log(f"         - {rel(p)}")
    else:
        log("[grader] Notebook: NOT FOUND")

    if script_paths:
        log("[grader] Supplemental Python file(s):")
        for p in script_paths:
            log(f"         - {rel(p)}")

    log(f"[grader] Selected report: {rel(report_path)}")
    log(f"[grader] Selected cleaned dataset: {rel(data_path)}")

    nb_source, nb_outputs, exec_errors, executed_paths = read_multiple_notebooks(
        nb_paths, execute=execute, timeout=timeout
    )
    supplemental_code = read_supplemental_scripts(script_paths)
    combined_code = nb_source + "\n" + supplemental_code

    report_text, report_pages, report_error = read_report_text(report_path)
    csv_info = inspect_dataset(data_path)

    corpus = "\n".join([combined_code, nb_outputs, report_text])
    task_results = grade(corpus, combined_code, nb_outputs, report_text, csv_info)

    task_scores = {}
    raw_total = 0.0
    for task, items in task_results.items():
        score = round(sum(x.marks for x in items), 3)
        task_scores[task] = score
        raw_total += score

    raw_total = round(raw_total, 3)
    final_total = min(20.0, max(0.0, round_to_step(raw_total, round_step)))

    deductions = []
    for task, items in task_results.items():
        for x in items:
            if (x.max_marks - x.marks) >= 0.12:
                deductions.append(
                    f"- {task}: {x.criterion} ({x.marks:.2f}/{x.max_marks:.2f})"
                )

    report = []
    report.append("=" * 76)
    report.append("LENIENT ASSIGNMENT EVALUATION")
    report.append("=" * 76)
    report.append(f"Scanned submission root: {root}")
    report.append(f"Output directory: {out_dir}")
    report.append("")

    report.append("AUTO-DISCOVERED FILES")
    report.append("-" * 76)
    report.append("Selected notebook(s):")
    if nb_paths:
        report.extend([f"  - {rel(p)}" for p in nb_paths])
    else:
        report.append("  - NOT FOUND")

    report.append("Supplemental Python source:")
    if script_paths:
        report.extend([f"  - {rel(p)}" for p in script_paths])
    else:
        report.append("  - none")

    report.append(f"Selected report: {rel(report_path)}")
    report.append(f"Selected cleaned dataset: {rel(data_path)}")
    if report_path and report_path.suffix.lower() == ".pdf":
        report.append(f"PDF pages detected: {report_pages}")

    if prep_notes:
        report.append("")
        report.append("Archive/discovery notes:")
        report.extend([f"  - {x}" for x in prep_notes])

    if exec_errors:
        report.append("")
        report.append("Notebook execution note(s):")
        report.extend([f"  - {x}" for x in exec_errors])
        report.append(
            "  Execution failure does NOT automatically cause a deduction; "
            "saved code/outputs are still graded."
        )

    if report_error:
        report.append(f"Report reading note: {report_error}")

    if executed_paths:
        report.append("Executed notebook copy/copies:")
        report.extend([f"  - {rel(p)}" for p in executed_paths])

    # Candidate ranking is shown so the grader can verify auto-selection.
    report.append("")
    report.append("FILE DISCOVERY RANKING")
    report.append("-" * 76)
    for kind in ("notebooks", "reports", "datasets", "scripts"):
        report.append(f"{kind.capitalize()}:")
        rows = discovery["candidates"].get(kind, [])
        if not rows:
            report.append("  - none found")
            continue
        for row in rows[:12]:
            why = row.get("reason", "")
            report.append(
                f"  - score={row.get('score', 0):>5.1f} | {row.get('path')} "
                + (f"| {why}" if why else "")
            )

    report.append("")
    report.append("TASK SCORES")
    report.append("-" * 76)
    for task, score in task_scores.items():
        report.append(f"{task}: {score:.2f} / {TASK_MAX[task]:.2f}")

    report.append("")
    report.append(f"RAW TOTAL:   {raw_total:.2f} / 20.00")
    if round_step > 0:
        report.append(
            f"FINAL MARK:  {final_total:.2f} / 20.00 "
            f"(rounded to nearest {round_step:g})"
        )
    else:
        report.append(f"FINAL MARK:  {final_total:.2f} / 20.00")

    report.append("")
    report.append("DETAILED MATRIX")
    report.append("-" * 76)
    for task, items in task_results.items():
        report.append(f"\n{task}")
        for x in items:
            report.append(
                f"  [{x.status:<7}] {x.criterion:<48} "
                f"{x.marks:.2f}/{x.max_marks:.2f}"
            )
            if x.evidence:
                report.append(f"            Evidence: {x.evidence[:300]}")

    report.append("")
    report.append("MEANINGFUL DEDUCTIONS")
    report.append("-" * 76)
    if deductions:
        report.extend(deductions)
    else:
        report.append(
            "None. The submission reasonably satisfies the assignment requirements."
        )

    report.append("")
    report.append("GRADING POLICY USED")
    report.append("-" * 76)
    report.extend([
        "- Credit-first and intentionally lenient.",
        "- Recursively scans nested folders; filenames do not need to follow a template.",
        "- Split work across multiple relevant notebooks is aggregated.",
        "- Relevant helper .py files can contribute evidence.",
        "- ZIP submissions and nested ZIPs are supported with guarded extraction.",
        "- Equivalent valid methods receive credit.",
        "- DOCX/TXT/MD reports are accepted as evidence if PDF is absent.",
        "- CSV/XLSX cleaned datasets are accepted as evidence.",
        "- Minor style/formatting issues are not penalized.",
        "- A check is enough when the dataset contains no issue of that type.",
        "- Correct intent with imperfect implementation receives substantial partial credit.",
        "- The same mistake is not intentionally double-penalized.",
        "- Reflection length is not strictly enforced at exactly 500 words.",
        "- Notebook execution failure alone is not an automatic deduction.",
        "- No marks are deducted for coding style, variable names, comments, or plots unless required.",
    ])

    report_path_out = out_dir / "grading_report.txt"
    report_path_out.write_text("\n".join(report), encoding="utf-8")

    json_payload = {
        "submission_input": str(submission),
        "scan_root": str(root),
        "files": {
            "notebooks": [str(p) for p in nb_paths],
            "notebook": str(nb_paths[0]) if nb_paths else None,  # backward-compatible
            "supplemental_scripts": [str(p) for p in script_paths],
            "report": str(report_path) if report_path else None,
            "pdf": str(report_path) if report_path and report_path.suffix.lower() == ".pdf" else None,
            "cleaned_dataset": str(data_path) if data_path else None,
            "cleaned_csv": str(data_path) if data_path and data_path.suffix.lower() == ".csv" else None,
            "executed_notebooks": [str(p) for p in executed_paths],
        },
        "discovery": discovery["candidates"],
        "preparation_notes": prep_notes,
        "execution_errors": exec_errors,
        "report_error": report_error,
        "report_pages": report_pages,
        "dataset_info": csv_info,
        "task_scores": task_scores,
        "raw_total": raw_total,
        "final_mark": final_total,
        "rounding_step": round_step,
        "details": {
            task: [asdict(x) for x in items]
            for task, items in task_results.items()
        },
    }

    json_path = out_dir / "grading_result.json"
    json_path.write_text(json.dumps(json_payload, indent=2), encoding="utf-8")

    json_payload["report_txt_path"] = str(report_path_out)
    json_payload["report_json_path"] = str(json_path)
    json_payload["out_dir"] = str(out_dir)

    log("")
    log("=" * 62)
    for task, score in task_scores.items():
        short = task.split("—")[0].strip()
        log(f"{short:<10} {score:>5.2f} / {TASK_MAX[task]:.2f}")
    log("-" * 62)
    log(f"RAW TOTAL   {raw_total:>5.2f} / 20.00")
    log(f"FINAL MARK  {final_total:>5.2f} / 20.00")
    log("=" * 62)
    log(f"Report: {report_path_out}")
    log(f"JSON:   {json_path}")

    return json_payload


def main():
    ap = argparse.ArgumentParser(
        description="Lenient local grader for Assignment 1 - Data Preprocessing."
    )
    ap.add_argument(
        "submission", type=Path,
        help="Student folder, any file inside it, or a ZIP submission. Nested folders are supported."
    )
    ap.add_argument(
        "--no-execute", action="store_true",
        help="Do not execute notebooks; inspect saved code/outputs only."
    )
    ap.add_argument(
        "--timeout", type=int, default=120,
        help="Notebook execution timeout per cell in seconds. Default: 120."
    )
    ap.add_argument(
        "--round", type=float, default=0.25,
        help="Round final grade to this step. Default: 0.25. Use 0 for no rounding."
    )
    ap.add_argument(
        "--output", type=Path, default=None,
        help="Optional output directory. ZIP inputs default to <zip>_grading_output."
    )
    args = ap.parse_args()

    grade_submission(
        args.submission,
        output=args.output,
        execute=not args.no_execute,
        timeout=args.timeout,
        round_step=args.round,
    )


if __name__ == "__main__":
    main()
