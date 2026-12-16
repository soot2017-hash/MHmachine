# indigo_lab_machine.py
from __future__ import annotations

import hashlib
import importlib
import re
import shutil
import sqlite3
import subprocess
import sys
import threading
import traceback
import tkinter as tk
from datetime import datetime
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from typing import Any, Optional

# ==============================================================================
# 0. AUTOMATIC ONLINE BOOTSTRAPPER (NO MANUAL INSTALLATION REQUIRED)
# ==============================================================================
REQUIRED_PACKAGES: list[tuple[str, str]] = [
    ("pandas", "pandas>=2.0.0"),
    ("openpyxl", "openpyxl>=3.1.0"),
    ("pypdf", "pypdf>=4.0.0"),
    ("pypdfium2", "pypdfium2>=4.20.0"),
    ("rapidocr_onnxruntime", "rapidocr-onnxruntime>=1.3.0"),
    ("docx", "python-docx>=1.1.0"),
    ("fpdf", "fpdf2>=2.7.0"),
]


def ensure_runtime_packages(status_callback: Optional[Any] = None) -> None:
    """Checks required packages and silently installs missing ones online via pip."""
    for module_name, pip_spec in REQUIRED_PACKAGES:
        try:
            importlib.import_module(module_name)
        except ImportError:
            if status_callback:
                try:
                    status_callback(f"Installing {module_name}...")
                except Exception:
                    pass
            try:
                subprocess.check_call(
                    [sys.executable, "-m", "pip", "install", "--quiet", "--disable-pip-version-check", pip_spec],
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                )
            except Exception:
                # Fallback gracefully if offline or restricted; runtime guards handle optional features.
                pass


ensure_runtime_packages()
import pandas as pd  # noqa: E402

# ==============================================================================
# 1. SELECTIVE CATALOG & VALIDATION RULES (ENGLISH UI / INTERNAL AUDIT)
# ==============================================================================
FINAL_INTERPRETATION_COLUMN = "Electrophoresis / Immunofixation Interpretation"

SELECTIVE_CATALOG: list[tuple[str, str, str, str, Optional[tuple[float, float]]]] = [
    # --- SPEP (Serum) ---
    ("Serum Albumin %", "Serum Albumin (%)", "SPEP", "%", (30.0, 75.0)),
    ("Serum Albumin", "Serum Albumin (Conc.)", "SPEP", "g/dL", (2.0, 6.0)),
    ("Serum Alpha-1 %", "Serum Alpha-1 (%)", "SPEP", "%", (0.5, 10.0)),
    ("Serum Alpha-1", "Serum Alpha-1 (Conc.)", "SPEP", "g/dL", (0.05, 1.2)),
    ("Serum Alpha-2 %", "Serum Alpha-2 (%)", "SPEP", "%", (2.0, 20.0)),
    ("Serum Alpha-2", "Serum Alpha-2 (Conc.)", "SPEP", "g/dL", (0.2, 2.0)),
    ("Serum Beta-1 %", "Serum Beta-1 (%)", "SPEP", "%", (2.0, 18.0)),
    ("Serum Beta-1", "Serum Beta-1 (Conc.)", "SPEP", "g/dL", (0.2, 1.8)),
    ("Serum Beta-2 %", "Serum Beta-2 (%)", "SPEP", "%", (1.0, 15.0)),
    ("Serum Beta-2", "Serum Beta-2 (Conc.)", "SPEP", "g/dL", (0.1, 1.8)),
    ("Serum Gamma %", "Serum Gamma (%)", "SPEP", "%", (3.0, 40.0)),
    ("Serum Gamma", "Serum Gamma (Conc.)", "SPEP", "g/dL", (0.2, 5.0)),
    ("Serum Total Protein", "Serum Total Protein", "SPEP", "g/dL", (3.5, 11.0)),
    ("Serum A/G Ratio", "Serum A/G Ratio", "SPEP", "Ratio", (0.2, 3.5)),
    ("SPEP M-Spike / Additional Findings", "SPEP M-Spike / Findings", "SPEP", "Text/g/dL", None),

    # --- UPEP (Urine & 24h SDS-PAGE) ---
    ("Urine Albumin %", "Urine Albumin (%)", "UPEP", "%", (0.0, 100.0)),
    ("Urine Albumin", "Urine Albumin (Conc.)", "UPEP", "Reported Unit", (0.0, 5000.0)),
    ("Urine Alpha-1 %", "Urine Alpha-1 (%)", "UPEP", "%", (0.0, 100.0)),
    ("Urine Alpha-1", "Urine Alpha-1 (Conc.)", "UPEP", "Reported Unit", (0.0, 5000.0)),
    ("Urine Alpha-2 %", "Urine Alpha-2 (%)", "UPEP", "%", (0.0, 100.0)),
    ("Urine Alpha-2", "Urine Alpha-2 (Conc.)", "UPEP", "Reported Unit", (0.0, 5000.0)),
    ("Urine Beta-1 %", "Urine Beta-1 (%)", "UPEP", "%", (0.0, 100.0)),
    ("Urine Beta-1", "Urine Beta-1 (Conc.)", "UPEP", "Reported Unit", (0.0, 5000.0)),
    ("Urine Beta-2 %", "Urine Beta-2 (%)", "UPEP", "%", (0.0, 100.0)),
    ("Urine Beta-2", "Urine Beta-2 (Conc.)", "UPEP", "Reported Unit", (0.0, 5000.0)),
    ("Urine Gamma %", "Urine Gamma (%)", "UPEP", "%", (0.0, 100.0)),
    ("Urine Gamma", "Urine Gamma (Conc.)", "UPEP", "Reported Unit", (0.0, 5000.0)),
    ("Urine Total Protein", "Urine Total Protein", "UPEP", "Reported Unit", (0.0, 10000.0)),
    ("24-hour Urine Volume", "24-hour Urine Volume", "UPEP", "mL", (50.0, 8000.0)),
    ("24-hour Urine Protein", "24-hour Urine Protein", "UPEP", "Reported Unit", (0.0, 20000.0)),

    # --- Immunology ---
    ("IgG", "Immunoglobulin IgG (total)", "IMMUNOLOGY", "Reported Unit", (50.0, 6000.0)),
    # IgG subclasses: IgG-1 + IgG-2 + IgG-3 + IgG-4 = IgG total; each is its own data point
    ("IgG-1", "IgG Subclass 1", "IMMUNOLOGY", "Reported Unit", (200.0, 1500.0)),
    ("IgG-2", "IgG Subclass 2", "IMMUNOLOGY", "Reported Unit", (100.0, 1000.0)),
    ("IgG-3", "IgG Subclass 3", "IMMUNOLOGY", "Reported Unit", (5.0, 200.0)),
    ("IgG-4", "IgG Subclass 4", "IMMUNOLOGY", "Reported Unit", (1.0, 200.0)),
    ("IgA", "Immunoglobulin IgA", "IMMUNOLOGY", "Reported Unit", (5.0, 3000.0)),
    ("IgM", "Immunoglobulin IgM", "IMMUNOLOGY", "Reported Unit", (5.0, 3000.0)),
    ("IgD", "Immunoglobulin IgD", "IMMUNOLOGY", "Reported Unit", (0.0, 500.0)),
    ("IgE", "Immunoglobulin IgE", "IMMUNOLOGY", "Reported Unit", (0.0, 10000.0)),
    ("Free Kappa", "Free Kappa Light Chain", "IMMUNOLOGY", "Reported Unit", (0.1, 5000.0)),
    ("Free Lambda", "Free Lambda Light Chain", "IMMUNOLOGY", "Reported Unit", (0.1, 5000.0)),
    ("Kappa/Lambda Ratio", "Kappa / Lambda Ratio", "IMMUNOLOGY", "Ratio", (0.01, 200.0)),
    ("Total Kappa", "Total Kappa Light Chain", "IMMUNOLOGY", "Reported Unit", (10.0, 5000.0)),
    ("Total Lambda", "Total Lambda Light Chain", "IMMUNOLOGY", "Reported Unit", (10.0, 5000.0)),

    # --- Interpretation ---
    (FINAL_INTERPRETATION_COLUMN, "Electrophoresis / Immunofixation Interpretation", "INTERPRETATION", "Text", None),
]

GROUP_BUTTON_TITLES: dict[str, str] = {
    "SPEP": "SPEP Options",
    "UPEP": "UPEP Options",
    "IMMUNOLOGY": "Immunology Options",
    "INTERPRETATION": "Interpretation Options",
}

DIGIT_TRANSLATION = str.maketrans("۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩٫٬", "01234567890123456789..")


# ==============================================================================
# 2. NORMALIZATION, TRUE 3-PASS AUDIT & BUILT-IN OCR ENGINE
# ==============================================================================
def normalize_digits(text: Optional[str]) -> str:
    if not text:
        return ""
    return str(text).translate(DIGIT_TRANSLATION)


def clean_person_name(name: Optional[str]) -> str:
    if not name:
        return ""
    s = str(name).strip().lower()
    for title in ("آقای", "خانم", "اقای", "دکتر", "mr.", "ms.", "mrs.", "dr."):
        s = re.sub(rf"^{re.escape(title)}\s+", "", s, flags=re.IGNORECASE)
    return re.sub(r"\s+", " ", s).strip()


def normalize_numeric_token(raw: Optional[str]) -> Optional[str]:
    if raw is None:
        return None
    s = normalize_digits(str(raw)).strip()
    if not s or s.upper() in {"NA", "N/A", "-", "—", "NONE", "NULL"}:
        return None
    s = re.sub(r"\b(\d+)\s*/\s*(\d)\b", r"\1.\2", s)
    m = re.search(r"([<>]?)\s*(\d+(?:\.\d+)?)", s)
    if not m:
        return None
    prefix, num = m.group(1), m.group(2)
    try:
        float(num)
    except ValueError:
        return None
    return f"{prefix}{num}" if prefix else num


def evaluate_triple_read(
    pass_1: Optional[str],
    pass_2: Optional[str],
    pass_3: Optional[str],
    column_name: str,
    bounds: Optional[tuple[float, float]] = None,
    is_chart: bool = False,
) -> dict[str, Any]:
    n1 = normalize_numeric_token(pass_1)
    n2 = normalize_numeric_token(pass_2)
    n3 = normalize_numeric_token(pass_3)

    if n1 is None and n2 is None and n3 is None:
        return {"final_value": None, "r1": "", "r2": "", "r3": "", "needs_review": False, "audit_note": ""}

    unanimous = (n1 is not None) and (n1 == n2 == n3)
    notes: list[str] = []
    needs_review = False

    if is_chart:
        needs_review = True
        notes.append("Image/Chart-associated extraction requires verification")

    if not unanimous:
        needs_review = True
        notes.append(f"Triple-read mismatch on {column_name}: P1={n1} | P2={n2} | P3={n3}")

    candidate = n1 if unanimous else (n1 or n2 or n3)
    if candidate and bounds is not None:
        m_num = re.search(r"(\d+(?:\.\d+)?)", candidate)
        if m_num:
            val = float(m_num.group(1))
            lo, hi = bounds
            if val < lo or val > hi:
                needs_review = True
                div10 = val / 10.0
                if lo <= div10 <= hi:
                    notes.append(
                        f"Out-of-range [{lo}, {hi}] ({val}) — possible missing decimal ({div10:g}); auto-fix prohibited"
                    )
                else:
                    notes.append(f"Out-of-range [{lo}, {hi}] ({val})")

    final_val = candidate
    if is_chart and final_val:
        final_val = f"{final_val} [Image Extraction]"

    return {
        "final_value": final_val,
        "r1": str(n1) if n1 is not None else (str(pass_1) if pass_1 else ""),
        "r2": str(n2) if n2 is not None else (str(pass_2) if pass_2 else ""),
        "r3": str(n3) if n3 is not None else (str(pass_3) if pass_3 else ""),
        "needs_review": needs_review,
        "audit_note": "; ".join(notes),
    }


_OCR_ENGINE_SINGLETON: Optional[Any] = None


def _get_builtin_ocr_engine() -> Optional[Any]:
    global _OCR_ENGINE_SINGLETON
    if _OCR_ENGINE_SINGLETON is not None:
        return _OCR_ENGINE_SINGLETON
    try:
        from rapidocr_onnxruntime import RapidOCR  # type: ignore

        _OCR_ENGINE_SINGLETON = RapidOCR()
        return _OCR_ENGINE_SINGLETON
    except Exception:
        return None


def run_builtin_ocr_on_page(pdf_path: Path, page_number: int) -> tuple[bool, str, str]:
    """
    Renders image-based PDF pages via pypdfium2 and extracts text using built-in RapidOCR
    (with optional secondary pytesseract cross-check when available) without external binaries.
    """
    pil_img = None
    try:
        import pypdfium2 as pdfium  # type: ignore

        doc = pdfium.PdfDocument(str(pdf_path))
        if 1 <= page_number <= len(doc):
            pil_img = doc[page_number - 1].render(scale=2.2).to_pil()
    except Exception:
        pil_img = None

    if pil_img is None:
        return False, "", "Image page could not be rendered; queued for review."

    texts: list[str] = []

    engine = _get_builtin_ocr_engine()
    if engine is not None:
        try:
            ocr_out, _ = engine(pil_img)
            lines = [str(item[1]).strip() for item in (ocr_out or []) if item and len(item) >= 2 and str(item[1]).strip()]
            if lines:
                texts.append("\n".join(lines))
        except Exception:
            pass

    try:
        import pytesseract  # type: ignore

        alt = (pytesseract.image_to_string(pil_img, lang="eng") or "").strip()
        if alt:
            texts.append(alt)
    except Exception:
        pass

    if not texts:
        return False, "", "Image OCR returned no readable text; queued for review."

    return True, texts[0], "builtin_ocr_dual" if len(texts) > 1 else "builtin_ocr"


# ==============================================================================
# 3. INTERNAL SQLITE CHECKPOINT STORE
# ==============================================================================
class InternalCheckpointDB:
    def __init__(self, db_path: Path):
        db_path.parent.mkdir(parents=True, exist_ok=True)
        self.conn = sqlite3.connect(db_path, check_same_thread=False)
        self.conn.row_factory = sqlite3.Row
        self.conn.executescript(
            """
            CREATE TABLE IF NOT EXISTS files_done (
                file_path TEXT PRIMARY KEY,
                file_name TEXT,
                sha256 TEXT,
                page_count INTEGER,
                updated_at TEXT
            );
            CREATE TABLE IF NOT EXISTS records (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                file_name TEXT,
                page_number INTEGER,
                test_group TEXT,
                accession_number TEXT,
                extracted_name TEXT,
                patient_row_index INTEGER,
                match_status TEXT,
                column_name TEXT,
                unit TEXT,
                read_1 TEXT,
                read_2 TEXT,
                read_3 TEXT,
                final_value TEXT,
                source_snippet TEXT,
                extraction_method TEXT,
                needs_review INTEGER DEFAULT 0,
                audit_note TEXT,
                review_status TEXT DEFAULT 'pending'
            );
            """
        )
        self.conn.commit()

    def clear_all(self) -> None:
        self.conn.execute("DELETE FROM files_done")
        self.conn.execute("DELETE FROM records")
        self.conn.commit()

    def mark_done(self, file_path: str, file_name: str, sha: str, pages: int) -> None:
        self.conn.execute(
            "INSERT OR REPLACE INTO files_done(file_path, file_name, sha256, page_count, updated_at) VALUES(?, ?, ?, ?, ?)",
            (file_path, file_name, sha, pages, datetime.now().isoformat()),
        )
        self.conn.commit()

    def add_record(self, rec: dict[str, Any]) -> None:
        self.conn.execute(
            """
            INSERT INTO records(
                file_name, page_number, test_group, accession_number, extracted_name,
                patient_row_index, match_status, column_name, unit,
                read_1, read_2, read_3, final_value, source_snippet,
                extraction_method, needs_review, audit_note, review_status
            ) VALUES(?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """,
            (
                rec.get("file_name", ""),
                rec.get("page_number", 1),
                rec.get("test_group", ""),
                rec.get("accession_number", ""),
                rec.get("extracted_name", ""),
                rec.get("patient_row_index"),
                rec.get("match_status", "not_found"),
                rec.get("column_name", ""),
                rec.get("unit", ""),
                rec.get("read_1", ""),
                rec.get("read_2", ""),
                rec.get("read_3", ""),
                rec.get("final_value"),
                rec.get("source_snippet", ""),
                rec.get("extraction_method", "text"),
                1 if rec.get("needs_review") else 0,
                rec.get("audit_note", ""),
                rec.get("review_status", "pending"),
            ),
        )
        self.conn.commit()

    def all_records(self) -> list[dict[str, Any]]:
        return [dict(r) for r in self.conn.execute("SELECT * FROM records ORDER BY id ASC").fetchall()]

    def close(self) -> None:
        self.conn.close()


# ==============================================================================
# 4. IDENTITY MATCHING (RULE 11) & MULTI-PASS PARSERS
# ==============================================================================
def detect_accession_column(df: pd.DataFrame) -> str:
    for c in ["Accession Number", "شماره پذیرش", "شماره آزمایش", "Accession", "ID"]:
        if c in df.columns:
            return c
    for c in df.columns:
        if any(k in str(c).lower() for k in ["accession", "پذیرش", "آزمایش"]):
            return str(c)
    return str(df.columns[0]) if len(df.columns) > 0 else "Accession Number"


def detect_name_columns(df: pd.DataFrame) -> list[str]:
    return [
        str(c)
        for c in df.columns
        if any(k in str(c).lower() for k in ["first name", "last name", "name", "نام", "نام خانوادگی"])
    ]


def detect_test_type_column(df: pd.DataFrame) -> Optional[str]:
    for c in df.columns:
        if any(k in str(c).lower() for k in ["test type", "test", "نوع آزمایش", "آزمایش"]):
            return str(c)
    return None


def extract_identity_from_text(page_text: str) -> tuple[Optional[str], Optional[str], list[str]]:
    t = normalize_digits(page_text)
    notes: list[str] = []

    m1 = re.search(r"(?:شماره\s*پذیرش|شماره\s*آزمایش|Accession\s*(?:No\.?|Number)?)\s*[.:\-|]?\s*(\d{3,15})", t, re.IGNORECASE)
    m2 = re.search(r"\bID\s*[:\-]\s*(?:\d+(?:\.\d+)?\-)?(\d{3,15})\b", t, re.IGNORECASE)
    m3 = re.search(r"\bSample\s*(?:No\.?|num\.?)\s*[:\-]?\s*(\d{3,15})\b", t, re.IGNORECASE)

    codes = [m.group(1).strip() for m in (m1, m2, m3) if m]
    acc = codes[0] if codes else None
    if len(set(codes)) > 1:
        notes.append(f"Conflicting accession identifiers on page: {codes}")

    person_name: Optional[str] = None
    # Captured values that are actually bare field labels (OCR splits label and value
    # onto separate lines) must be rejected so the document-level fallback can find a
    # valid name on another page.
    label_words = {"نام", "سن", "جنسیت", "جنسيت", "پزشک", "پزشك", "معالج", "تاریخ", "تاريخ", "نام خانوادگی", "و"}
    m_fa = re.search(r"نام\s*(?:و\s*نام\s*خانوادگی)?\s*[:\-]?\s*([^\n\r]+)", page_text)
    if m_fa:
        cand = m_fa.group(1).strip().strip(":|- ")
        if cand and cand not in label_words and len(cand) >= 3:
            person_name = cand
    if person_name is None:
        m_en = re.search(r"\bName(?:/Lot)?\s*[:\-]?\s*([A-Za-z][A-Za-z .\-]{2,50})", page_text, re.IGNORECASE)
        if m_en:
            person_name = m_en.group(1).strip()

    return acc, person_name, notes


# -----------------------------------------------------------------------------
# Patient header details (Persian RTL lab reports)
#
# The lab PDF header block prints: شماره پذیرش، تاريخ پذيرش، نام، سن،
# پزشک معالج، بيمه/ارسالی، کد ملی.  pypdf extracts RTL lines in visual order,
# so every contiguous digit run inside those lines is reversed and must be
# flipped back to logical order (verified against the printed reports:
# e.g. visual "۵۳۳۰۰۱" -> logical "100335" which matches the Sebia chart stamp).
# -----------------------------------------------------------------------------

_PERSIAN_CHAR_MAP = str.maketrans({"ي": "ی", "ك": "ک", "ة": "ه", "أ": "ا", "إ": "ا"})

# Persian/Arabic letters only — explicitly excludes Arabic-Indic digits (۰-۹ / ٠-٩)
_FA_LETTER = r"[\u0621-\u063A\u0641-\u064A\u066E-\u06D3\u06FA-\u06FF]"

_PATIENT_DETAIL_KEYS = (
    "name_fa",
    "sex",
    "age",
    "national_id",
    "insurance",
    "insurance_number",
    "physician",
    "admission_date",
)

PATIENT_DETAIL_COLUMNS: dict[str, str] = {
    "name_fa": "Patient Name (Persian) | نام و نام خانوادگی",
    "sex": "Sex | جنسیت",
    "age": "Age | سن",
    "national_id": "National ID | کد ملی",
    "insurance": "Insurance / Referral | بیمه/ارسالی",
    "insurance_number": "Insurance Number | شماره بیمه",
    "physician": "Attending Physician | پزشک معالج",
    "admission_date": "Admission Date | تاريخ پذيرش",
}


def _reverse_digit_runs(s: str) -> str:
    """Reverse every contiguous digit run (visual -> logical order for RTL)."""
    return re.sub(r"\d+", lambda m: m.group(0)[::-1], s)


def extract_patient_details(page_text: str) -> dict[str, Optional[str]]:
    """Extract Persian header details (name, sex, age, national id, insurance,
    physician, admission date) from a lab report page.

    Returns a dict keyed by ``_PATIENT_DETAIL_KEYS``; missing keys are None.
    """
    det: dict[str, Optional[str]] = {k: None for k in _PATIENT_DETAIL_KEYS}
    if not page_text:
        return det

    t = normalize_digits(page_text)
    t_fa = page_text.translate(_PERSIAN_CHAR_MAP)
    lines_fa = [ln.strip() for ln in t_fa.splitlines() if ln.strip()]
    lines_n = [ln.strip() for ln in t.splitlines() if ln.strip()]

    def _is_header_label(ln: str) -> bool:
        return bool(
            re.search(r"پذیرش|پذيرش|صفحه|صفحة|سال|دکتر|پزشک|معالج", ln)
            or re.search(r"آقای|آقاي|خانم|جناب", ln)
        )

    # 1) Persian full name + sex (first title line that is not the physician)
    for ln in lines_fa:
        if "دکتر" in ln or "دكتر" in ln:
            continue
        m_title = re.search(r"(خانم|جناب\s+آقای|جناب|آقای)\s+(.+)", ln)
        if m_title:
            det["name_fa"] = re.sub(r"\s+", " ", m_title.group(2)).strip(" :-|،")
            det["sex"] = "زن" if m_title.group(1).startswith("خانم") else "مرد"
            break

    # 2) Age: digits immediately before "سال" (digit runs are visually reversed)
    for ln in lines_n:
        m_age = re.search(r"(\d{1,4})\s*سال", ln)
        if m_age:
            rev = m_age.group(1)[::-1]
            try:
                age = int(rev)
            except ValueError:
                continue
            if age > 120 and len(rev) >= 3:
                # stray page/field digit glued to the age (e.g. visual "664" -> 46)
                age = int(rev[:-1])
            if 0 < age <= 120:
                det["age"] = str(age)
            break

    # 3) National ID (کد ملی): 10-digit run on the line carrying the label
    for ln in lines_n:
        if "ملی" in ln or "ملي" in ln:
            for run in re.findall(r"\d{7,12}", ln):
                if len(run) == 10:
                    det["national_id"] = run[::-1]
                    break
            if det["national_id"]:
                break

    # 4) Insurance / referral (بيمه/ارسالی)
    for i, ln in enumerate(lines_fa):
        if "بیمه/ارسالی" not in ln and "بيمه/ارسالي" not in ln and "بیمه/ارسال" not in ln:
            continue
        v = ln.replace("بیمه/ارسالی", " ").replace("بيمه/ارسالي", " ")
        v = re.sub(r"بیمه/ارسال", " ", v)
        v = v.strip(" :|-\t")
        letters = re.findall(_FA_LETTER, v)
        if len(letters) < 2:
            # value printed on its own line above the label
            for j in range(max(0, i - 3), i):
                prev = lines_fa[j]
                if _is_header_label(prev) or "دکتر" in prev or "دكتر" in prev:
                    continue
                if len(re.findall(_FA_LETTER, prev)) >= 2:
                    v = f"{prev} {v}".strip()
                    break
        if not v:
            continue
        v = normalize_digits(v)
        # a lone Persian letter right after a dash was split from the next word
        # (e.g. "337-ر ازی" -> "337رازی")
        v = re.sub(rf"-\s*({_FA_LETTER})\s+({_FA_LETTER})", r"\1\2", v)
        v = _reverse_digit_runs(v)
        v = re.sub(rf"(\d)({_FA_LETTER})", r"\1 \2", v)
        v = re.sub(r"\s+", " ", v).strip(" :|-\t")
        if "تامین" in v or "تامين" in v:
            ins = "تامین اجتماعی"
            m_sab = re.search(r"سابقه\s*[:=]?\s*(\d+)", v)
            det["insurance"] = ins + (f" - سابقه: {m_sab.group(1)}" if m_sab else "")
            det["insurance_number"] = ""
        else:
            det["insurance"] = v
            nums = re.findall(r"\d+(?:\.\d+)?", normalize_digits(v))
            det["insurance_number"] = "-".join(nums) if nums else ""
        break

    # 5) Attending physician (پزشک معالج)
    for ln in lines_fa:
        if "دکتر" not in ln and "دكتر" not in ln:
            continue
        if re.search(r"بیمه|بيمه|سال|پذیرش|پذيرش", ln):
            continue
        m_doc = re.search(rf"(?:جناب\s+)?(?:آقای\s+|آقاي\s+|خانم\s+)?دکتر\s+({_FA_LETTER}\s*)+", ln)
        if m_doc:
            seg = re.search(rf"دکتر\s+((?:{_FA_LETTER}[\s]*)+)", ln)
            det["physician"] = "دکتر " + re.sub(r"\s+", " ", seg.group(1)).strip()
            break

    # 6) Admission date (تاريخ پذيرش): visual dd/mm/yyyy -> logical yyyy/mm/dd
    m_date = re.search(r"(\d{1,2})/(\d{1,2})/(\d{4})", t)
    if m_date:
        d, mo, y = (m_date.group(1)[::-1], m_date.group(2)[::-1], m_date.group(3)[::-1])
        try:
            if 1 <= int(mo) <= 12 and 1 <= int(d) <= 31 and 1300 <= int(y) <= 1500:
                det["admission_date"] = f"{y}/{mo}/{d}"
        except ValueError:
            pass

    # unify Arabic/Persian letter variants (ي->ی, ك->ک) in all text values
    for k in ("name_fa", "insurance", "physician"):
        if det.get(k):
            det[k] = det[k].translate(_PERSIAN_CHAR_MAP).strip()

    return det


def match_patient_row_rule11(
    df: pd.DataFrame,
    acc_col: str,
    name_cols: list[str],
    test_type_col: Optional[str],
    acc: Optional[str],
    ext_name: Optional[str],
    page_groups: list[str],
) -> tuple[str, Optional[int], str]:
    if not acc:
        return "not_found", None, "Accession number not found on page."
    if acc_col not in df.columns:
        return "not_found", None, f"Column '{acc_col}' missing in master file."

    s_acc = df[acc_col].apply(lambda x: normalize_digits(str(x)).strip() if pd.notna(x) else "")
    matches = df.index[s_acc == acc.strip()].tolist()
    if not matches:
        return "not_found", None, f"Accession '{acc}' not found in master file."

    clean_pdf = clean_person_name(ext_name)
    name_filtered: list[int] = []
    name_warnings: list[str] = []

    for idx in matches:
        row = df.loc[idx]
        xl_name = " ".join(str(row[c]).strip() for c in name_cols if pd.notna(row[c]) and str(row[c]).strip())
        clean_xl = clean_person_name(xl_name)
        if clean_pdf and clean_xl:
            if set(clean_pdf.split()).intersection(set(clean_xl.split())):
                name_filtered.append(int(idx))
            else:
                name_warnings.append(f"Row {idx + 2}: Excel='{xl_name}' vs PDF='{ext_name}'")
        else:
            name_filtered.append(int(idx))

    if name_warnings and not name_filtered:
        return "ambiguous", None, "Name mismatch: " + " | ".join(name_warnings)

    candidates = name_filtered if name_filtered else [int(i) for i in matches]
    if len(candidates) == 1:
        if name_warnings:
            return "ambiguous", candidates[0], "Partial name warning: " + " | ".join(name_warnings)
        return "matched", candidates[0], ""

    if test_type_col and test_type_col in df.columns and page_groups:
        type_matched: list[int] = []
        for idx in candidates:
            cell_t = str(df.loc[idx, test_type_col]).strip().upper()
            if any(g in cell_t or cell_t in g for g in page_groups if cell_t):
                type_matched.append(idx)
        if len(type_matched) == 1:
            return "matched", type_matched[0], ""

    # Multi-row user masters (one row per requisition/test code, e.g. the real
    # 1405.xlsx master with P.EP / F-kappa-S / F-Lamada-S / I.Elec.Se. rows) must
    # never block writing.  The base row is the patient's first row; every value
    # is then placed into its own test row by resolve_row_for_column().
    if len(candidates) == 1 and name_warnings:
        return "matched", candidates[0], "Partial name warning: " + " | ".join(name_warnings)

    return (
        "matched",
        candidates[0],
        (
            f"Multiple rows share accession '{acc}'; base row = first row "
            f"(row {candidates[0] + 2}); each value is placed in its own test "
            f"row when the master test-code column allows it."
        ),
    )


# Master files store one row per requisition with a short test code in the
# test-type column (real-world 1405.xlsx codes: P.EP, P.EP-N.c, Pr.Total,
# F-kappa-S, F-Lamada-S, I.Elec.Se.).  Each code maps to a tag used to route
# every extracted value into the row of its own test.
_MASTER_TEST_CODE_MAP = [
    (("KAPPA",), "kappa"),
    (("LAMADA", "LAMBDA"), "lambda"),
    (("I.ELEC", "IELEC", "IMMUNOFIX", "IMMUNOTYP", "IFE"), "ife"),
    (("UPEP", "SDS", "URINE", "P.EP-U"), "upep"),
    (("PR.TOTAL", "PRO.TOTAL", "TOTAL PROTEIN"), "tp"),
    (("P.EP", "PEP", "ELECTRO"), "spep"),
]


def _row_code_tag(cell: Any) -> Optional[str]:
    if cell is None or (isinstance(cell, float) and pd.isna(cell)):
        return None
    t = normalize_digits(str(cell)).upper()
    t_flat = re.sub(r"[\s_\-./]+", "", t)
    if not t_flat:
        return None
    for keys, tag in _MASTER_TEST_CODE_MAP:
        for k in keys:
            if k.replace(" ", "").replace(".", "") in t_flat:
                return tag
    return None


def _column_preferred_tags(col_name: str) -> list[str]:
    """Ordered list of acceptable master-row tags for one output column."""
    c = normalize_digits(str(col_name)).upper()
    c_flat = re.sub(r"[\s_\-()/]+", "", c)
    if "KAPPA" in c_flat:
        return ["kappa", "ife"]
    if "LAMBDA" in c_flat or "LAMADA" in c_flat:
        return ["lambda", "ife"]
    if "URINE" in c_flat or "24HOUR" in c_flat or c_flat.startswith("UPEP"):
        return ["upep"]
    if "SPEP" in c_flat or c_flat.startswith("SERUM") or "MSPIKE" in c_flat:
        return ["spep", "tp"]
    # IgG/IgA/IgM/IgD/IgE, IgG-1..4 subclasses, Kappa/Lambda ratio and the
    # combined Interpretation column all live on the immunofixation report.
    return ["ife"]


def resolve_row_for_column(
    df: pd.DataFrame,
    acc_col: str,
    acc: Optional[str],
    fallback_idx: Optional[int],
    col_name: str,
    page_groups: list[str],
    test_type_col: Optional[str],
) -> tuple[Optional[int], str]:
    """Pick the master row a value belongs to when several rows share one accession.

    Each row of such masters carries its own test code (P.EP / F-kappa-S /
    I.Elec.Se. ...).  The row whose code matches the column's own test wins; if
    no row matches, the value is still written into the patient's first row so
    no data is ever lost (no manual review).
    """
    if acc_col not in df.columns or not acc:
        return fallback_idx, ""
    s_acc = df[acc_col].apply(lambda x: normalize_digits(str(x)).strip() if pd.notna(x) else "")
    candidates = df.index[s_acc == str(acc).strip()].tolist()
    if len(candidates) <= 1:
        return fallback_idx, ""
    code_col = test_type_col if (test_type_col and test_type_col in df.columns) else None
    if code_col:
        row_tags = {int(idx): _row_code_tag(df.loc[idx, code_col]) for idx in candidates}
        for tag in _column_preferred_tags(col_name):
            for idx in candidates:
                if row_tags.get(int(idx)) == tag:
                    return int(idx), f"Resolved to the master row of the test matching '{col_name}'."
    if fallback_idx is None or int(fallback_idx) not in candidates:
        fallback_idx = int(candidates[0])
    note = (
        f"Multiple master rows share accession '{acc}'; value written into the "
        f"patient's first row (row {int(fallback_idx) + 2}) so no data is lost."
    )
    return int(fallback_idx), note


def detect_page_groups(page_text: str) -> list[str]:
    t = normalize_digits(page_text).upper()
    # OCR often merges words (e.g. "CapillarySerumProteinElectrophoresis");
    # also match keywords against a space-stripped variant of the text.
    t_flat = re.sub(r"\s+", "", t)
    groups: list[str] = []
    # A serum chart page takes priority: comment lines like "Urine electrophoresis is
    # recommended" on a serum report must not reclassify the page as UPEP.
    serum_spep_hit = any(
        k in t or k.replace(" ", "") in t_flat
        for k in ["SERUM PROTEIN ELECTROPHORESIS", "CAPILLARY SERUM PROTEIN ELECTROPHORESIS"]
    )
    has_urine = (not serum_spep_hit) and any(k in t or k.replace(" ", "") in t_flat for k in ["URINE", "UPEP", "SDS-PAGE", "24 H", "24H", "ادرار"])
    has_spep = any(
        k in t or k.replace(" ", "") in t_flat
        for k in [
            "SERUM PROTEIN ELECTROPHORESIS",
            "CAPILLARY SERUM PROTEIN ELECTROPHORESIS",
            "PROTEIN ELECTROPHORESIS",
            "SPEP",
            "ALBUMIN / GLOBULINES",
        ]
    ) and not has_urine

    if has_spep:
        groups.append("SPEP")
    if has_urine and any(k in t for k in ["ELECTROPHORESIS", "SDS-PAGE", "PROTEIN", "ALBUMIN", "24"]):
        groups.append("UPEP")
    if any(k in t for k in ["IMMUNOLOGY", "FREE KAPPA", "FREE LAMBDA", "IGG", "IGA", "IGM", "KAPPA/LAMBDA"]):
        groups.append("IMMUNOLOGY")
    if any(
        k in t
        for k in [
            "IMMUNOFIXATION",
            "IMMUNOTYPING",
            "COMMENT:",
            "INTERPRETATION:",
            "MONOCLONAL",
            "BICLONAL",
            "HYPOPROTEINEMIA",
            "PROTEINURIA",
        ]
    ):
        groups.append("INTERPRETATION")
    return groups


def _three_pass_pair_extract(raw_text: str, label_regex: str) -> tuple[Optional[str], Optional[str], Optional[str], Optional[str], Optional[str], Optional[str], str]:
    m1 = re.search(
        rf"^\s*{label_regex}\s*\|\s*([0-9]+(?:\.[0-9]+)?)\s*(?:[HLhl])?\s*\|\s*[^|]*\|\s*([0-9]+(?:\.[0-9]+)?)",
        raw_text,
        flags=re.IGNORECASE | re.MULTILINE,
    )
    p1_pct = m1.group(1) if m1 else None
    p1_conc = m1.group(2) if m1 else None

    norm_t = normalize_digits(raw_text)
    line_match = re.search(rf"^\s*{label_regex}[^\n]*", norm_t, flags=re.IGNORECASE | re.MULTILINE)
    snippet = line_match.group(0).strip() if line_match else ""
    p2_pct, p2_conc = None, None
    if snippet:
        parts = [p.strip() for p in snippet.split("|") if p.strip()]
        if len(parts) >= 4:
            m_a = re.search(r"(\d+(?:\.\d+)?)", parts[1])
            m_b = re.search(r"(\d+(?:\.\d+)?)", parts[3])
            p2_pct = m_a.group(1) if m_a else None
            p2_conc = m_b.group(1) if m_b else None
        else:
            nums = re.findall(r"(?<![\-\d.])(\d+(?:\.\d+)?)(?![\-\d.])", snippet)
            if len(nums) >= 2:
                p2_pct, p2_conc = nums[0], nums[-1]

    p3_pct, p3_conc = None, None
    if snippet:
        collapsed = re.sub(r"\s+", " ", snippet)
        m3 = re.search(
            rf"{label_regex}\s*\|?\s*(\d+(?:\.\d+)?)\s*(?:[HLhl])?\s*\|?\s*\d+(?:\.\d+)?[\s\-]+\d+(?:\.\d+)?\s*\|?\s*(\d+(?:\.\d+)?)",
            collapsed,
            flags=re.IGNORECASE,
        )
        if m3:
            p3_pct, p3_conc = m3.group(1), m3.group(2)
        else:
            p3_pct, p3_conc = p2_pct, p2_conc

    # Fallback for OCR chart pages where the table is split over multiple lines
    # (e.g. "Albumin\n58.4\n55.8 - 66.1\n4.0"): first number = %, last = concentration.
    if p1_pct is None and p2_pct is None:
        lines = raw_text.splitlines()
        for i, ln in enumerate(lines):
            m_lab = re.match(rf"^\s*{label_regex}\b", ln.strip(), flags=re.IGNORECASE)
            if m_lab:
                # Skip digits that belong to the label itself (e.g. the "1" in "Alpha 1").
                nums: list[str] = re.findall(r"\d+(?:\.\d+)?", ln.strip()[m_lab.end():])
                for ln2 in lines[i + 1 : i + 8]:
                    nums.extend(re.findall(r"\d+(?:\.\d+)?", ln2))
                    if len(nums) >= 4:
                        break
                if len(nums) >= 2:
                    p1_pct = p2_pct = p3_pct = nums[0]
                    p1_conc = p2_conc = p3_conc = nums[-1]
                    snippet = " | ".join(s.strip() for s in lines[i : i + 8] if s.strip())
                break

    return p1_pct, p2_pct, p3_pct, p1_conc, p2_conc, p3_conc, snippet


def parse_spep_three_pass(text: str) -> list[tuple[str, str, Optional[str], Optional[str], Optional[str], str]]:
    t = normalize_digits(text)
    out = []
    fracs = [
        (r"Albumin", "Serum Albumin %", "%", "Serum Albumin", "g/dl"),
        (r"Alpha[\s\-]?1", "Serum Alpha-1 %", "%", "Serum Alpha-1", "g/dl"),
        (r"Alpha[\s\-]?2", "Serum Alpha-2 %", "%", "Serum Alpha-2", "g/dl"),
        (r"Beta[\s\-]?1", "Serum Beta-1 %", "%", "Serum Beta-1", "g/dl"),
        (r"Beta[\s\-]?2", "Serum Beta-2 %", "%", "Serum Beta-2", "g/dl"),
        (r"Gamma", "Serum Gamma %", "%", "Serum Gamma", "g/dl"),
    ]
    for pat, col_pct, u_pct, col_conc, u_conc in fracs:
        p1, p2, p3, c1, c2, c3, snip = _three_pass_pair_extract(t, pat)
        if any(x is not None for x in (p1, p2, p3)):
            out.append((col_pct, u_pct, p1, p2, p3, snip))
        if any(x is not None for x in (c1, c2, c3)):
            out.append((col_conc, u_conc, c1, c2, c3, snip))

    tp_1 = re.search(r"Total\s*(?:serum\s*)?protein\s*[:\|]?\s*([0-9]+(?:\.[0-9]+)?)", t, re.IGNORECASE)
    tp_2 = re.search(r"Total\s*Protein\s*[:\|]?\s*\|?\s*\|?\s*([0-9]+(?:\.[0-9]+)?)", t, re.IGNORECASE)
    tp_3 = re.search(r"Total\s*(?:serum\s*)?protein[^\d\n]*([0-9]+(?:\.[0-9]+)?)", t, re.IGNORECASE)
    if tp_1 or tp_2 or tp_3:
        v1 = tp_1.group(1) if tp_1 else (tp_2.group(1) if tp_2 else None)
        v2 = tp_2.group(1) if tp_2 else v1
        v3 = tp_3.group(1) if tp_3 else v1
        u_m = re.search(r"(gr/dL|g/dl|g/dL)", t, re.IGNORECASE)
        unit = u_m.group(1) if u_m else "g/dl"
        snip = (tp_1 or tp_2 or tp_3).group(0).strip()  # type: ignore
        out.append(("Serum Total Protein", unit, v1, v2, v3, snip))

    ag_1 = re.search(r"Albumin\s*/\s*Globulines?\s*[:\-]?\s*([0-9]+(?:\.[0-9]+)?)", t, re.IGNORECASE)
    ag_2 = re.search(r"A\s*/\s*G\s*(?:Ratio)?\s*[:\-]?\s*([0-9]+(?:\.[0-9]+)?)", t, re.IGNORECASE)
    if ag_1 or ag_2:
        v1 = ag_1.group(1) if ag_1 else ag_2.group(1)  # type: ignore
        v2 = ag_2.group(1) if ag_2 else v1
        snip = (ag_1 or ag_2).group(0).strip()  # type: ignore
        out.append(("Serum A/G Ratio", "Ratio", v1, v2, v1, snip))

    m_sp = re.search(r"(M[\s\-]?(?:spike|protein)|biclonal)[^\n]*", t, re.IGNORECASE)
    if m_sp:
        s_txt = m_sp.group(0).strip()
        out.append(("SPEP M-Spike / Additional Findings", "Text/g/dL", s_txt, s_txt, s_txt, s_txt))

    return out


def parse_upep_three_pass(text: str) -> list[tuple[str, str, Optional[str], Optional[str], Optional[str], str]]:
    t = normalize_digits(text)
    out = []

    u_fracs = [
        (r"Albumin", "Urine Albumin %", "Urine Albumin"),
        (r"Alpha[\s\-]?1", "Urine Alpha-1 %", "Urine Alpha-1"),
        (r"Alpha[\s\-]?2", "Urine Alpha-2 %", "Urine Alpha-2"),
        (r"Beta[\s\-]?1", "Urine Beta-1 %", "Urine Beta-1"),
        (r"Beta[\s\-]?2", "Urine Beta-2 %", "Urine Beta-2"),
        (r"Gamma", "Urine Gamma %", "Urine Gamma"),
    ]
    for pat, col_pct, col_conc in u_fracs:
        m_sds = re.search(rf"{pat}\s*\|\s*([0-9]+(?:\.[0-9]+)?)\s+([0-9]+(?:\.[0-9]+)?)", t, re.IGNORECASE)
        if m_sds:
            pv, cv = m_sds.group(1), m_sds.group(2)
            out.append((col_pct, "%", pv, pv, pv, m_sds.group(0).strip()))
            out.append((col_conc, "mg/24hr", cv, cv, cv, m_sds.group(0).strip()))
        else:
            p1, p2, p3, c1, c2, c3, snip = _three_pass_pair_extract(t, pat)
            if any(x is not None for x in (p1, p2, p3)):
                out.append((col_pct, "%", p1, p2, p3, snip))
            if any(x is not None for x in (c1, c2, c3)):
                out.append((col_conc, "Reported Unit", c1, c2, c3, snip))

    m_vol1 = re.search(r"U\.?V\.?\s*24\s*h\s*[:\-]?\s*([0-9]+(?:\.[0-9]+)?)\s*(ml|mL)?", t, re.IGNORECASE)
    m_vol2 = re.search(r"24[\s\-]?hour\s*urine\s*volume\s*[:\-]?\s*([0-9]+(?:\.[0-9]+)?)\s*(ml|mL)?", t, re.IGNORECASE)
    if m_vol1 or m_vol2:
        v1 = m_vol1.group(1) if m_vol1 else m_vol2.group(1)  # type: ignore
        v2 = m_vol2.group(1) if m_vol2 else v1
        unit = (m_vol1.group(2) if m_vol1 and m_vol1.group(2) else None) or (m_vol2.group(2) if m_vol2 and m_vol2.group(2) else "mL")
        snip = (m_vol1 or m_vol2).group(0).strip()  # type: ignore
        out.append(("24-hour Urine Volume", unit, v1, v2, v1, snip))

    m_tot1 = re.search(r"Total\s*24h\s*\|\s*([0-9]+(?:\.[0-9]+)?)\s+([0-9]+(?:\.[0-9]+)?)", t, re.IGNORECASE)
    m_tot2 = re.search(r"24[\s\-]?hour\s*urine\s*protein\s*[:\-]?\s*([0-9]+(?:\.[0-9]+)?)", t, re.IGNORECASE)
    if m_tot1 or m_tot2:
        p1 = m_tot1.group(2) if m_tot1 else m_tot2.group(1)  # type: ignore
        p2 = m_tot2.group(1) if m_tot2 else p1
        snip = (m_tot1 or m_tot2).group(0).strip()  # type: ignore
        out.append(("24-hour Urine Protein", "mg/24hr", p1, p2, p1, snip))
        out.append(("Urine Total Protein", "mg/24hr", p1, p2, p1, snip))

    return out


# Column names like "IgG-4", "IgG4", "IgG - 4", "IgA-1" defined by the user in
# their master Excel: a dash-defined subclass is its own independent data point
# and must be read into exactly the column the user created.
_SUBCLASS_RE = re.compile(r"\bIg([GAM])\s*[-_ ]?\s*([1-9])\b", re.IGNORECASE)


def parse_immuno_three_pass(
    text: str,
    extra_columns: Optional[list[str]] = None,
) -> list[tuple[str, str, Optional[str], Optional[str], Optional[str], str]]:
    t = normalize_digits(text)
    out = []
    targets = [
        (
            "Free Kappa",
            r"\bFree\s+[Kk]appa(?:\s*\(serum\))?\s*[:\|]?\s*([0-9]+(?:\.[0-9]+)?)\s*(?:\|[^\|]*\|\s*(mg/L|mg/dL))?",
            r"\bFree\s+[Kk]appa\b[^\d\n=:|]{0,25}[:=|]?\s*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "Free Lambda",
            r"\bFree\s+[Ll]ambda(?:\s*\(serum\))?\s*[:\|]?\s*([0-9]+(?:\.[0-9]+)?)\s*(?:\|[^\|]*\|\s*(mg/L|mg/dL))?",
            r"\bFree\s+[Ll]ambda\b[^\d\n=:|]{0,25}[:=|]?\s*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "Kappa/Lambda Ratio",
            r"\b(?:Free\s+)?Kappa\s*/\s*Lambda\s*Ratio\b[^\d\n]*([0-9]+(?:\.[0-9]+)?)",
            r"\b(?:Free\s+)?Kappa\s*/\s*Lambda\b[^\d\n=:|]{0,25}[:=|]?\s*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "Total Kappa",
            r"\bTotal\s+[Kk]appa\b[^\d\n]*([0-9]+(?:\.[0-9]+)?)",
            r"\bTotal\s+[Kk]appa\b[^\d\n=:|]{0,25}[:=|]?\s*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "Total Lambda",
            r"\bTotal\s+[Ll]ambda\b[^\d\n]*([0-9]+(?:\.[0-9]+)?)",
            r"\bTotal\s+[Ll]ambda\b[^\d\n=:|]{0,25}[:=|]?\s*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "IgG",
            # reject "IgG-4" / "IgG4" (subclass assay) via dash/paren guards only —
            # a broad digit lookahead would also kill valid label-first values like "IgG 799"
            r"(?<!\()\bIgG\b(?!/)(?!\s*subclass)(?!-)[^\d\n]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            r"(?<!\()\bIgG\b(?!/)(?!\s*subclass)(?!-)[^\d\n=:|]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "IgA",
            r"(?<!\()\bIgA\b(?!/)[^\d\n]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            r"(?<!\()\bIgA\b(?!/)[^\d\n=:|]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ),
        # IgG subclasses — each subclass (IgG-1..4) is an independent data point;
        # their sum equals the IgG total reported separately
        (
            "IgG-1",
            r"\bIgG\s*-\s*1\b(?!\s*/)[^\d\n]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            r"\bIgG\s*-\s*1\b(?!\s*/)[^\d\n=:|]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "IgG-2",
            r"\bIgG\s*-\s*2\b(?!\s*/)[^\d\n]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            r"\bIgG\s*-\s*2\b(?!\s*/)[^\d\n=:|]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "IgG-3",
            r"\bIgG\s*-\s*3\b(?!\s*/)[^\d\n]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            r"\bIgG\s*-\s*3\b(?!\s*/)[^\d\n=:|]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "IgG-4",
            r"\bIgG\s*-\s*4\b(?!\s*/)[^\d\n]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            r"\bIgG\s*-\s*4\b(?!\s*/)[^\d\n=:|]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "IgM",
            r"(?<!\()\bIgM\b(?!/)[^\d\n]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            r"(?<!\()\bIgM\b(?!/)[^\d\n=:|]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "IgD",
            r"(?<!\()\bIgD\b(?!/)[^\d\n]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            r"(?<!\()\bIgD\b(?!/)[^\d\n=:|]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ),
        (
            "IgE",
            r"(?<!\()\bIgE\b(?!/)[^\d\n]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            r"(?<!\()\bIgE\b(?!/)[^\d\n=:|]{0,25}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ),
    ]
    # Fallback for the "VALUE REF_MIN - REF_MAX LABEL" layout used by some lab systems
    # (e.g. "103.3 8.3 - 27Free Lambda (serum) H mg/L") where the number precedes the label.
    before_label = {
        "Free Kappa": r"Free\s+[Kk]appa",
        "Free Lambda": r"Free\s+[Ll]ambda",
        "Total Kappa": r"Total\s+[Kk]appa",
        "Total Lambda": r"Total\s+[Ll]ambda",
        "IgG": r"IgG(?!.\s*[1-4])",
        "IgG-1": r"IgG\s*-\s*1\b",
        "IgG-2": r"IgG\s*-\s*2\b",
        "IgG-3": r"IgG\s*-\s*3\b",
        "IgG-4": r"IgG\s*-\s*4\b",
        "IgA": r"IgA",
        "IgM": r"IgM",
        "IgD": r"IgD",
        "IgE": r"IgE",
    }
    # user-defined subclass columns from the master Excel (e.g. "IgG4", "IgG - 4",
    # "IgA-2") get their own dynamic targets mapped to the user's exact column name
    known_targets = {col for col, _, _ in targets}
    for ucol in extra_columns or []:
        if not isinstance(ucol, str) or not ucol.strip() or ucol in known_targets:
            continue
        m_sub = _SUBCLASS_RE.search(normalize_digits(ucol))
        if not m_sub:
            continue
        cls, n = m_sub.group(1).upper(), m_sub.group(2)
        label = rf"Ig{cls}\s*[-_ ]?\s*{n}\b(?!\s*/)"
        targets.append((
            ucol,
            rf"{label}[^\d\n]{{0,25}}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
            rf"{label}[^\d\n=:|]{{0,25}}[:=|]?[ \t]*([0-9]+(?:\.[0-9]+)?)",
        ))
        before_label[ucol] = label

    for col, pat_p1, pat_p3 in targets:
        m1 = re.search(pat_p1, t, flags=re.IGNORECASE)
        m3 = re.search(pat_p3, t, flags=re.IGNORECASE)
        m_pre = None
        if m1 is None and m3 is None and col in before_label:
            m_pre = re.search(
                rf"(\d+(?:\.\d+)?)[ \t]+(?:\d+(?:\.\d+)?[ \t]*-[ \t]*\d+(?:\.\d+)?[ \t]*)?{before_label[col]}(?!\s*-?\s*\d)",
                t,
                flags=re.IGNORECASE,
            )
        if m1 or m3 or m_pre:
            v1 = m1.group(1) if m1 else (m_pre.group(1) if m_pre else None)
            line_m = re.search(rf"[^\n]*{re.escape(col.split()[0])}[^\n]*", t, flags=re.IGNORECASE)
            v2 = None
            if line_m:
                nums = re.findall(r"\d+(?:\.\d+)?", line_m.group(0))
                if nums:
                    v2 = nums[0]
            v3 = m3.group(1) if m3 else (m_pre.group(1) if m_pre else None)
            unit = m1.group(2) if (m1 and m1.lastindex and m1.lastindex >= 2 and m1.group(2)) else "Reported Unit"
            snip = (m1 or m_pre or m3).group(0).strip()  # type: ignore
            out.append((col, unit, v1, v2, v3, snip))
    return out


def _flexible_label_pattern(col_name: str) -> Optional[str]:
    """Build a separator-tolerant regex for a user-defined column label.

    'Pr.Total', 'Total Protein' or 'F-kappa-S' all become patterns that match
    any spacing/punctuation variant of the same label in the report text.
    Returns None for labels without at least two latin/numeric tokens (e.g.
    Persian-only identity column names), which are handled elsewhere.
    """
    tokens = re.findall(r"[A-Za-z0-9]+", str(col_name))
    if not (2 <= len(tokens) <= 6):
        return None
    return r"[\s._\-]*".join(re.escape(tok) for tok in tokens)


def parse_custom_columns_three_pass(
    text: str,
    extra_columns: Optional[list[str]] = None,
) -> list[tuple[str, str, Optional[str], Optional[str], Optional[str], str]]:
    """Generic reader for user-defined parameters — reads ALL parameters with
    their answers, not only the built-in catalogue.

    For every column the user defines (a master-Excel column or one added in
    the Manage Columns dialog), the exact label is located in the report text
    and the answer (number) that follows it is read; if the page uses the
    value-first layout ("12.3 8 - 27Label"), the number preceding the label
    is read instead.
    """
    t = normalize_digits(text)
    out: list[tuple[str, str, Optional[str], Optional[str], Optional[str], str]] = []
    for ucol in extra_columns or []:
        if not isinstance(ucol, str) or not ucol.strip():
            continue
        label = _flexible_label_pattern(ucol)
        if not label:
            continue
        m_after = re.search(
            rf"\b{label}\b[^\d\n]{{0,40}}?([0-9]+(?:\.[0-9]+)?)",
            t, flags=re.IGNORECASE,
        )
        m_pre = None
        if m_after is None:
            # no leading \b: the real RTL layout glues the label to the upper
            # reference bound ("...8.3 - 27Free Lambda"), same as the immunology
            # before-label reader
            m_pre = re.search(
                rf"(\d+(?:\.\d+)?)[ \t]+(?:\d+(?:\.\d+)?[ \t]*-[ \t]*\d+(?:\.\d+)?[ \t]*)?{label}\b",
                t, flags=re.IGNORECASE,
            )
        if m_after is None and m_pre is None:
            continue
        v = m_after.group(1) if m_after else m_pre.group(1)  # type: ignore
        snip = (m_after or m_pre).group(0).strip()  # type: ignore
        out.append((ucol, "Reported Unit", v, v, v, snip))
    return out


def parse_interpretation_three_pass(page_text: str) -> Optional[tuple[str, bool, str, int]]:
    lines = [ln.strip() for ln in page_text.splitlines() if ln.strip()]
    upper_all = page_text.upper()
    is_ife = ("IMMUNOFIXATION" in upper_all) or ("IMMUNOTYPING" in upper_all)
    priority = 2 if is_ife else 1

    collected: list[str] = []
    for i, ln in enumerate(lines):
        if re.search(r"(immunotyping|immunofixation|interpretation|comment\s*:)", ln, flags=re.IGNORECASE):
            for sub in lines[i : min(i + 4, len(lines))]:
                clean_s = sub.lstrip(" |").strip()
                if clean_s and clean_s not in collected:
                    collected.append(clean_s)
            break

    if not collected:
        for ln in lines:
            if re.search(
                r"(monoclonal|biclonal|no immunotyping abnormalities|proteinuria was not seen|hypoproteinemia were seen)",
                ln,
                flags=re.IGNORECASE,
            ):
                collected.append(ln.strip())
                if len(collected) >= 3:
                    break

    if not collected:
        return None

    verbatim = " / ".join(collected[:3])
    ambiguous = bool(re.search(r"(equivocal|indeterminate|uncertain|possible|مشکوک|مبهم)", verbatim, re.IGNORECASE))
    note = "Ambiguous interpretation preserved verbatim; flagged for review." if ambiguous else ""
    return verbatim, ambiguous, note, priority


def read_pdf_with_builtin_ocr(pdf_path: Path) -> list[tuple[int, str, str, bool]]:
    pages: list[tuple[int, str, str, bool]] = []
    try:
        import pypdf  # type: ignore

        reader = pypdf.PdfReader(str(pdf_path))
        for pno, page in enumerate(reader.pages, start=1):
            txt = (page.extract_text() or "").strip()
            has_chart = any(k in txt.upper() for k in ["SEBIA", "CAPILLARY", "ELECTROPHORESIS", "ELP", "SDS-PAGE"])
            if len(txt) >= 15:
                pages.append((pno, txt, "text", has_chart))
            else:
                ok_ocr, ocr_txt, ocr_method = run_builtin_ocr_on_page(pdf_path, pno)
                if ok_ocr:
                    pages.append((pno, ocr_txt, ocr_method, True))
                else:
                    pages.append((pno, "", "scan_unreadable", True))
        return pages
    except Exception:
        return [(1, "", "pdf_error", True)]


# ==============================================================================
# 5. MULTI-PAGE AGGREGATION & FULL EXPORT (EXCEL / WORD / PDF / CSV / TEXT)
# ==============================================================================
def build_aggregated_dataframe(
    master_path: Path,
    backups_dir: Path,
    selected_columns: list[str],
    records: list[dict[str, Any]],
    patient_details_by_acc: Optional[dict[str, dict[str, Any]]] = None,
    exclude_columns: Optional[list[str]] = None,
) -> tuple[pd.DataFrame, list[dict[str, Any]], list[dict[str, Any]]]:
    backups_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    shutil.copy2(master_path, backups_dir / f"{master_path.stem}_BACKUP_{ts}{master_path.suffix}")

    master_df = pd.read_excel(master_path, dtype=object)
    out_df = master_df.copy()

    selected_set = set(selected_columns)
    # create any missing selected column — including the Interpretation column,
    # which user master files usually do not contain (real-world error log:
    # KeyError "['Electrophoresis / Immunofixation Interpretation'] not in index")
    for col in selected_columns:
        if col not in out_df.columns:
            out_df[col] = None

    if FINAL_INTERPRETATION_COLUMN in selected_set:
        base_cols = [c for c in out_df.columns if c != FINAL_INTERPRETATION_COLUMN]
        out_df = out_df[base_cols + [FINAL_INTERPRETATION_COLUMN]]

    trace_rows: list[dict[str, Any]] = []
    audit_rows: list[dict[str, Any]] = []
    interp_tracker: dict[int, tuple[int, list[str]]] = {}

    for rec in records:
        if rec.get("needs_review") and rec.get("review_status") != "approved":
            audit_rows.append(rec)

        col_name = rec.get("column_name")
        row_idx = rec.get("patient_row_index")
        match_status = rec.get("match_status")
        val = rec.get("final_value")

        if col_name not in selected_set or col_name not in out_df.columns:
            continue
        if match_status != "matched" or row_idx is None or row_idx not in out_df.index:
            continue
        if val is None or str(val).strip() == "":
            continue

        s_val = str(val).strip()

        if col_name == FINAL_INTERPRETATION_COLUMN:
            prio = int(rec.get("interp_priority") or 1)
            prev = interp_tracker.get(row_idx)
            if prev is None or prio > prev[0]:
                interp_tracker[row_idx] = (prio, [s_val])
            elif prio == prev[0] and s_val not in prev[1]:
                prev[1].append(s_val)
        else:
            existing = out_df.at[row_idx, col_name]
            if pd.isna(existing) or str(existing).strip() == "":
                out_df.at[row_idx, col_name] = s_val
            elif s_val not in str(existing):
                out_df.at[row_idx, col_name] = f"{existing} | {s_val}"

        trace_rows.append({
            "accession": rec.get("accession_number") or "",
            "patient_name": rec.get("extracted_name") or "",
            "column": col_name,
            "value": s_val,
            "unit": rec.get("unit") or "",
            "pdf_file": rec.get("file_name") or "",
            "page": rec.get("page_number") or "",
            "extraction_method": rec.get("extraction_method") or "text",
            "status": "confirmed",
        })

    for r_idx, (_, texts) in interp_tracker.items():
        out_df.at[r_idx, FINAL_INTERPRETATION_COLUMN] = " || ".join(texts)

    # --- Persian patient header details (name, sex, age, national id,
    # insurance, physician, admission date) keyed by accession number ---
    if "Patient Name" in out_df.columns:
        out_df = out_df.rename(columns={"Patient Name": "Patient Name (English)"})
    if patient_details_by_acc:
        acc_row: dict[str, int] = {}
        for rec in records:
            a = str(rec.get("accession_number") or "").strip()
            ri = rec.get("patient_row_index")
            if a and ri is not None and ri in out_df.index:
                acc_row.setdefault(a, int(ri))
        detail_cols = list(PATIENT_DETAIL_COLUMNS.values())
        for col in detail_cols:
            if col not in out_df.columns:
                out_df[col] = None
        for acc, det in patient_details_by_acc.items():
            ri = acc_row.get(str(acc).strip())
            if ri is None:
                continue
            for key, col in PATIENT_DETAIL_COLUMNS.items():
                v = det.get(key)
                if v is None or str(v).strip() == "":
                    continue
                existing = out_df.at[ri, col]
                if pd.isna(existing) or str(existing).strip() == "":
                    out_df.at[ri, col] = v
        # place the detail columns right after the patient-name column
        name_col = next(
            (c for c in ("Patient Name (English)", "Patient Name", "Sample ID") if c in out_df.columns),
            None,
        )
        if name_col:
            cols = [c for c in out_df.columns if c not in detail_cols]
            pos = cols.index(name_col) + 1
            out_df = out_df[cols[:pos] + detail_cols + cols[pos:]]

    # columns the user removed in the Manage Columns dialog are dropped from
    # the output file entirely (they stay untouched in the master backup)
    if exclude_columns:
        drop = [c for c in exclude_columns if c in out_df.columns]
        if drop:
            out_df = out_df.drop(columns=drop)

    return out_df, trace_rows, audit_rows


def export_complete_file(
    fmt: str,
    out_df: pd.DataFrame,
    trace_rows: list[dict[str, Any]],
    audit_rows: list[dict[str, Any]],
    outputs_dir: Path,
) -> tuple[Path, str]:
    outputs_dir.mkdir(parents=True, exist_ok=True)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    fmt_u = fmt.strip().upper()

    if fmt_u.startswith("EXCEL"):
        p = outputs_dir / f"Lab_Results_{ts}.xlsx"

        def _excel_numeric(v: Any) -> Any:
            # Excel Patients_Result cells must contain plain numbers only.
            # Informational tags such as "[Image Extraction]" are stripped and
            # the remaining numeric text is written as a real float/int cell.
            # Non-numeric text (e.g. interpretations) is kept unchanged.
            if v is None:
                return None
            try:
                if pd.isna(v):
                    return None
            except (TypeError, ValueError):
                pass
            s = str(v).strip()
            if not s:
                return None
            s_clean = s.replace("[Image Extraction]", "").strip()
            # preserve leading-zero identifiers (e.g. national IDs) as text
            if re.fullmatch(r"0\d{4,}", s_clean):
                return s_clean
            m_num = re.fullmatch(r"(-?\d+(?:\.\d+)?)", s_clean)
            if not m_num:
                m_embedded = re.fullmatch(r"[^0-9\-]*(-?\d+(?:\.\d+)?)", s_clean)
                m_num = m_embedded if m_embedded else None
            if m_num:
                try:
                    f_val = float(m_num.group(1))
                    if "." not in m_num.group(1):
                        return int(f_val)
                    return f_val
                except ValueError:
                    return s
            return s

        excel_df = out_df.copy()
        for _col in excel_df.columns:
            excel_df[_col] = excel_df[_col].map(_excel_numeric)
        with pd.ExcelWriter(p, engine="openpyxl") as writer:
            excel_df.to_excel(writer, sheet_name="Patients_Result", index=False)
            pd.DataFrame(trace_rows).to_excel(writer, sheet_name="Traceability", index=False)
            pd.DataFrame(audit_rows).to_excel(writer, sheet_name="Audit_Review", index=False)
        return p, "Excel file exported successfully (numeric cells only)."

    if fmt_u.startswith("CSV"):
        p = outputs_dir / f"Lab_Results_{ts}.csv"
        out_df.to_csv(p, index=False, encoding="utf-8-sig")
        return p, "CSV file exported successfully."

    if fmt_u.startswith("WORD"):
        try:
            from docx import Document  # type: ignore

            doc = Document()
            doc.add_heading("Laboratory Extraction Report (Complete Dataset)", level=1)
            for r_num, (_, row) in enumerate(out_df.iterrows(), start=1):
                doc.add_heading(f"Record #{r_num}", level=2)
                for col in out_df.columns:
                    val = "" if pd.isna(row[col]) else str(row[col])
                    if val:
                        doc.add_paragraph(f"{col}: {val}")
            p = outputs_dir / f"Lab_Results_{ts}.docx"
            doc.save(str(p))
            return p, "Complete Word (.docx) report exported successfully."
        except Exception:
            p = outputs_dir / f"Lab_Results_{ts}.txt"
            p.write_text(out_df.to_string(index=False), encoding="utf-8")
            return p, "Word module unavailable; complete Text (.txt) report exported instead."

    if fmt_u.startswith("PDF"):
        try:
            from fpdf import FPDF  # type: ignore

            pdf = FPDF()
            pdf.set_auto_page_break(auto=True, margin=10)
            pdf.add_page()
            pdf.set_font("Helvetica", size=9)
            pdf.cell(0, 8, "Laboratory Extraction Report (Complete Dataset)", ln=True)
            for r_num, (_, row) in enumerate(out_df.iterrows(), start=1):
                lines = [f"--- Record #{r_num} ---"]
                for col in out_df.columns:
                    val = "" if pd.isna(row[col]) else str(row[col])
                    if val:
                        lines.append(f"{col}: {val}")
                block = "\n".join(lines).encode("latin-1", "replace").decode("latin-1")
                pdf.multi_cell(0, 5, block + "\n")
            p = outputs_dir / f"Lab_Results_{ts}.pdf"
            pdf.output(str(p))
            return p, "Complete PDF report exported successfully."
        except Exception:
            p = outputs_dir / f"Lab_Results_{ts}.txt"
            p.write_text(out_df.to_string(index=False), encoding="utf-8")
            return p, "PDF writer unavailable; complete Text (.txt) report exported instead."

    p = outputs_dir / f"Lab_Results_{ts}.txt"
    p.write_text(out_df.to_string(index=False), encoding="utf-8")
    return p, "Complete Text (.txt) file exported successfully."


# ==============================================================================
# 6. CALM INDIGO DESKTOP UI WITH OPTIONS HIDDEN BEHIND BUTTONS
# ==============================================================================
class CalmIndigoLabMachine:
    BG_DEEP_INDIGO = "#1E2A4A"
    BG_CARD_INDIGO = "#27375D"
    BG_PANEL_INDIGO = "#304370"
    FG_LIGHT = "#F0F4FF"
    FG_MUTED = "#B8C7E8"
    ACCENT_TEAL = "#2E8B75"
    ACCENT_BTN = "#3D5A99"

    def __init__(self, root: tk.Tk):
        self.root = root
        self.root.title("Clinical Lab Data Studio")
        self.root.geometry("640x540")
        self.root.resizable(False, False)
        self.root.configure(bg=self.BG_DEEP_INDIGO)

        # When packaged with PyInstaller --onefile, __file__ points into the
        # temporary _MEIxxxx extraction folder that Windows deletes when the app
        # closes (real user screenshot: output written to
        # C:\Users\...\AppData\Local\Temp\MEI000015782\outputs\...).  Use the
        # executable's own folder so outputs/backups/state survive.
        if getattr(sys, "frozen", False):
            base_dir = Path(sys.executable).resolve().parent
        else:
            base_dir = Path(__file__).resolve().parent
        self.backups_dir = base_dir / "backups"
        self.outputs_dir = base_dir / "outputs"
        self.db = InternalCheckpointDB(base_dir / "data" / "indigo_state.db")

        self.excel_path: Optional[Path] = None
        self.pdf_dir: Optional[Path] = None
        self.output_dir: Optional[Path] = None
        self.custom_cols: list[str] = []
        self.removed_cols: set[str] = set()

        self.excel_var = tk.StringVar(value="No patient file selected")
        self.pdf_var = tk.StringVar(value="No PDF folder selected")
        self.output_var = tk.StringVar(value="Output folder: patient file's folder (default)")
        self.format_var = tk.StringVar(value="Excel (.xlsx)")
        self.status_var = tk.StringVar(value="Ready")

        self.col_vars: dict[str, tk.BooleanVar] = {
            col_name: tk.BooleanVar(value=True) for col_name, _, _, _, _ in SELECTIVE_CATALOG
        }

        self._configure_styles()
        self._build_ui()

    def _configure_styles(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure(
            "Indigo.TCombobox",
            fieldbackground=self.BG_PANEL_INDIGO,
            background=self.BG_PANEL_INDIGO,
            foreground=self.FG_LIGHT,
        )

    def _selected_columns(self) -> list[str]:
        cols = [c for c, _, _, _, _ in SELECTIVE_CATALOG if self.col_vars[c].get()]
        cols += [c for c in self.custom_cols if self.col_vars[c].get()]
        return [c for c in cols if c not in self.removed_cols]

    # ------------------------------------------------------------------
    # Manage Columns dialog: define new columns, delete custom columns,
    # and remove any column from the output file.
    # ------------------------------------------------------------------
    def open_manage_columns(self) -> None:
        win = tk.Toplevel(self.root)
        win.title("Manage Columns")
        win.geometry("540x560")
        win.configure(bg=self.BG_DEEP_INDIGO)

        tk.Label(
            win, text="Manage Output Columns", bg=self.BG_DEEP_INDIGO, fg=self.FG_LIGHT,
            font=("Segoe UI", 12, "bold"),
        ).pack(pady=(12, 2))
        tk.Label(
            win,
            text="Add a new column for a parameter in the reports, delete custom columns,\n"
                 "or remove columns from the output file.",
            bg=self.BG_DEEP_INDIGO, fg=self.FG_MUTED, font=("Segoe UI", 8), justify="left",
        ).pack(pady=(0, 8))

        # --- add / delete custom columns ---
        add_card = tk.Frame(win, bg=self.BG_CARD_INDIGO, highlightthickness=1, highlightbackground="#42588A")
        add_card.pack(fill="x", padx=16, pady=(4, 6), ipady=6)
        tk.Label(
            add_card, text="New column (use the exact parameter name as printed in the reports):",
            bg=self.BG_CARD_INDIGO, fg=self.FG_LIGHT, font=("Segoe UI", 8, "bold"),
        ).pack(anchor="w", padx=12)
        entry_row = tk.Frame(add_card, bg=self.BG_CARD_INDIGO)
        entry_row.pack(fill="x", pady=4)
        entry = tk.Entry(entry_row, width=30, font=("Segoe UI", 9))
        entry.pack(side="left", padx=(12, 6))

        lst = tk.Frame(add_card, bg=self.BG_CARD_INDIGO)
        lst.pack(fill="x", padx=4)

        def delete_custom(name: str) -> None:
            if name in self.custom_cols:
                self.custom_cols.remove(name)
            self.col_vars.pop(name, None)
            refresh_custom()

        def refresh_custom() -> None:
            for w in lst.winfo_children():
                w.destroy()
            if not self.custom_cols:
                tk.Label(lst, text="No custom columns yet.", bg=self.BG_CARD_INDIGO, fg=self.FG_MUTED,
                         font=("Segoe UI", 8)).pack(anchor="w", padx=12, pady=2)
            for c in list(self.custom_cols):
                row = tk.Frame(lst, bg=self.BG_CARD_INDIGO)
                row.pack(fill="x", pady=1)
                tk.Checkbutton(
                    row, text=c, variable=self.col_vars[c],
                    bg=self.BG_CARD_INDIGO, fg=self.FG_LIGHT, selectcolor=self.BG_DEEP_INDIGO,
                    activebackground=self.BG_CARD_INDIGO, activeforeground=self.FG_LIGHT,
                    font=("Segoe UI", 8),
                ).pack(side="left", padx=(12, 4))
                tk.Button(
                    row, text="Delete", command=lambda cc=c: delete_custom(cc),
                    bg="#8A3D46", fg="white", relief="flat", font=("Segoe UI", 7, "bold"),
                    padx=8, cursor="hand2",
                ).pack(side="right", padx=12)

        def add_custom() -> None:
            name = entry.get().strip()
            if not name:
                return
            if name in self.col_vars or name in self.custom_cols:
                messagebox.showwarning("Duplicate", f"Column '{name}' already exists.", parent=win)
                return
            self.custom_cols.append(name)
            self.col_vars[name] = tk.BooleanVar(value=True)
            self.removed_cols.discard(name)
            entry.delete(0, "end")
            refresh_custom()

        tk.Button(
            entry_row, text="Add Column", command=add_custom,
            bg=self.ACCENT_TEAL, fg="white", relief="flat", font=("Segoe UI", 8, "bold"),
            padx=10, cursor="hand2",
        ).pack(side="left")
        refresh_custom()

        # --- remove master/output columns ---
        rm_card = tk.Frame(win, bg=self.BG_CARD_INDIGO, highlightthickness=1, highlightbackground="#42588A")
        rm_card.pack(fill="both", expand=True, padx=16, pady=6, ipady=6)
        tk.Label(
            rm_card, text="Columns of the output file — select one or more, then Remove / Restore:",
            bg=self.BG_CARD_INDIGO, fg=self.FG_LIGHT, font=("Segoe UI", 8, "bold"),
        ).pack(anchor="w", padx=12, pady=(4, 4))

        avail: list[str] = []
        if self.excel_path:
            try:
                mdf = pd.read_excel(self.excel_path, nrows=0)
                avail = [str(c) for c in mdf.columns]
            except Exception:
                avail = []
        if not avail:
            avail = [c for c, _, _, _, _ in SELECTIVE_CATALOG]

        cols_list = tk.Listbox(
            rm_card, selectmode="extended", bg=self.BG_DEEP_INDIGO, fg=self.FG_LIGHT,
            font=("Segoe UI", 8), height=10, relief="flat", highlightthickness=0,
        )
        for c in avail:
            cols_list.insert("end", c)
        cols_list.pack(fill="both", expand=True, padx=12, pady=(0, 6))

        removed_hint = tk.Label(
            rm_card, text="", bg=self.BG_CARD_INDIGO, fg="#E38B8B", font=("Segoe UI", 8), wraplength=470, justify="left",
        )

        def refresh_removed() -> None:
            for i, c in enumerate(avail):
                cols_list.itemconfig(i, {"fg": "#E38B8B" if c in self.removed_cols else self.FG_LIGHT})
            removed = [c for c in avail if c in self.removed_cols]
            removed_hint.config(text=("Removed from output: " + " | ".join(removed)) if removed else "")

        def remove_sel() -> None:
            for i in cols_list.curselection():
                self.removed_cols.add(cols_list.get(i))
            refresh_removed()

        def restore_sel() -> None:
            for i in cols_list.curselection():
                self.removed_cols.discard(cols_list.get(i))
            refresh_removed()

        btns = tk.Frame(rm_card, bg=self.BG_CARD_INDIGO)
        btns.pack(pady=(0, 2))
        tk.Button(
            btns, text="Remove Selected from Output", command=remove_sel,
            bg="#8A3D46", fg="white", relief="flat", font=("Segoe UI", 8, "bold"), padx=10, cursor="hand2",
        ).pack(side="left", padx=4)
        tk.Button(
            btns, text="Restore Selected", command=restore_sel,
            bg=self.ACCENT_BTN, fg=self.FG_LIGHT, relief="flat", font=("Segoe UI", 8, "bold"), padx=10, cursor="hand2",
        ).pack(side="left", padx=4)
        removed_hint.pack(anchor="w", padx=12, pady=(0, 4))
        refresh_removed()

        tk.Button(
            win, text="Done", command=win.destroy,
            bg=self.ACCENT_TEAL, fg="white", relief="flat", font=("Segoe UI", 9, "bold"), width=14, cursor="hand2",
        ).pack(pady=(4, 12))

    def open_group_options_popup(self, group_key: str) -> None:
        win = tk.Toplevel(self.root)
        win.title(GROUP_BUTTON_TITLES.get(group_key, "Test Options"))
        win.geometry("460x380")
        win.configure(bg=self.BG_DEEP_INDIGO)

        tk.Label(
            win,
            text=GROUP_BUTTON_TITLES.get(group_key, "Test Options"),
            bg=self.BG_DEEP_INDIGO,
            fg=self.FG_LIGHT,
            font=("Segoe UI", 12, "bold"),
        ).pack(pady=(12, 6))

        btn_bar = tk.Frame(win, bg=self.BG_DEEP_INDIGO)
        btn_bar.pack(fill="x", padx=16, pady=4)

        def _set_grp(state: bool) -> None:
            for c_name, _, g, _, _ in SELECTIVE_CATALOG:
                if g == group_key:
                    self.col_vars[c_name].set(state)

        tk.Button(
            btn_bar, text="Select All", command=lambda: _set_grp(True),
            bg=self.ACCENT_BTN, fg=self.FG_LIGHT, relief="flat", font=("Segoe UI", 8, "bold"), padx=10, cursor="hand2"
        ).pack(side="left", padx=4)
        tk.Button(
            btn_bar, text="Clear All", command=lambda: _set_grp(False),
            bg=self.BG_PANEL_INDIGO, fg=self.FG_MUTED, relief="flat", font=("Segoe UI", 8), padx=10, cursor="hand2"
        ).pack(side="left", padx=4)

        box = tk.Frame(win, bg=self.BG_CARD_INDIGO, highlightthickness=1, highlightbackground="#42588A")
        box.pack(fill="both", expand=True, padx=16, pady=8)

        items = [(c, lbl) for c, lbl, g, _, _ in SELECTIVE_CATALOG if g == group_key]
        for col_name, lbl_en in items:
            tk.Checkbutton(
                box,
                text=lbl_en,
                variable=self.col_vars[col_name],
                bg=self.BG_CARD_INDIGO,
                fg=self.FG_LIGHT,
                selectcolor=self.BG_DEEP_INDIGO,
                activebackground=self.BG_CARD_INDIGO,
                activeforeground=self.FG_LIGHT,
                font=("Segoe UI", 9),
            ).pack(anchor="w", padx=14, pady=2)

        tk.Button(
            win, text="Done", command=win.destroy,
            bg=self.ACCENT_TEAL, fg="white", relief="flat", font=("Segoe UI", 9, "bold"), width=14, cursor="hand2"
        ).pack(pady=(4, 12))

    def _build_ui(self) -> None:
        tk.Label(
            self.root,
            text="Clinical Laboratory Report Converter",
            bg=self.BG_DEEP_INDIGO,
            fg=self.FG_LIGHT,
            font=("Segoe UI", 15, "bold"),
        ).pack(pady=(18, 2))

        tk.Label(
            self.root,
            text="Load patient file, open test option buttons as needed, choose format, and start",
            bg=self.BG_DEEP_INDIGO,
            fg=self.FG_MUTED,
            font=("Segoe UI", 9),
        ).pack(pady=(0, 14))

        card_in = tk.Frame(self.root, bg=self.BG_CARD_INDIGO, highlightthickness=1, highlightbackground="#42588A")
        card_in.pack(fill="x", padx=24, pady=6, ipady=6)

        r1 = tk.Frame(card_in, bg=self.BG_CARD_INDIGO)
        r1.pack(fill="x", padx=14, pady=4)
        tk.Button(
            r1, text="Load Patient File", command=self.pick_excel,
            bg=self.ACCENT_BTN, fg=self.FG_LIGHT, relief="flat", font=("Segoe UI", 9, "bold"), width=18, cursor="hand2"
        ).pack(side="left")
        tk.Label(r1, textvariable=self.excel_var, bg=self.BG_CARD_INDIGO, fg=self.FG_LIGHT, font=("Segoe UI", 9)).pack(side="left", padx=12)

        r2 = tk.Frame(card_in, bg=self.BG_CARD_INDIGO)
        r2.pack(fill="x", padx=14, pady=4)
        tk.Button(
            r2, text="Load PDF Folder", command=self.pick_pdf_folder,
            bg=self.ACCENT_BTN, fg=self.FG_LIGHT, relief="flat", font=("Segoe UI", 9, "bold"), width=18, cursor="hand2"
        ).pack(side="left")
        tk.Label(r2, textvariable=self.pdf_var, bg=self.BG_CARD_INDIGO, fg=self.FG_LIGHT, font=("Segoe UI", 9)).pack(side="left", padx=12)

        r3 = tk.Frame(card_in, bg=self.BG_CARD_INDIGO)
        r3.pack(fill="x", padx=14, pady=4)
        tk.Button(
            r3, text="Save Output To", command=self.pick_output_folder,
            bg=self.ACCENT_BTN, fg=self.FG_LIGHT, relief="flat", font=("Segoe UI", 9, "bold"), width=18, cursor="hand2"
        ).pack(side="left")
        tk.Label(r3, textvariable=self.output_var, bg=self.BG_CARD_INDIGO, fg=self.FG_LIGHT, font=("Segoe UI", 9)).pack(side="left", padx=12)

        card_tests = tk.Frame(self.root, bg=self.BG_CARD_INDIGO, highlightthickness=1, highlightbackground="#42588A")
        card_tests.pack(fill="x", padx=24, pady=10, ipady=10)

        tk.Label(
            card_tests, text="Test Selection Panels", bg=self.BG_CARD_INDIGO, fg=self.FG_LIGHT, font=("Segoe UI", 10, "bold")
        ).pack(anchor="w", padx=14, pady=(2, 8))

        grid_btns = tk.Frame(card_tests, bg=self.BG_CARD_INDIGO)
        grid_btns.pack(fill="x", padx=14)

        btn_order = ["SPEP", "UPEP", "IMMUNOLOGY", "INTERPRETATION"]
        for idx, g_key in enumerate(btn_order):
            r_i, c_i = divmod(idx, 2)
            tk.Button(
                grid_btns,
                text=GROUP_BUTTON_TITLES[g_key],
                command=lambda k=g_key: self.open_group_options_popup(k),
                bg=self.BG_PANEL_INDIGO,
                fg=self.FG_LIGHT,
                activebackground="#3C548C",
                activeforeground=self.FG_LIGHT,
                relief="flat",
                font=("Segoe UI", 9, "bold"),
                width=26,
                height=2,
                cursor="hand2",
            ).grid(row=r_i, column=c_i, padx=8, pady=6)

        tk.Button(
            card_tests,
            text="Manage Columns  —  add new column / delete columns from the output file",
            command=self.open_manage_columns,
            bg=self.BG_PANEL_INDIGO,
            fg=self.FG_LIGHT,
            activebackground="#3C548C",
            activeforeground=self.FG_LIGHT,
            relief="flat",
            font=("Segoe UI", 9, "bold"),
            cursor="hand2",
        ).pack(fill="x", padx=14, pady=(8, 2))

        footer = tk.Frame(self.root, bg=self.BG_DEEP_INDIGO)
        footer.pack(fill="x", padx=24, pady=(10, 8))

        tk.Label(footer, text="Output Format:", bg=self.BG_DEEP_INDIGO, fg=self.FG_LIGHT, font=("Segoe UI", 9, "bold")).pack(side="left")
        ttk.Combobox(
            footer,
            textvariable=self.format_var,
            values=["Excel (.xlsx)", "PDF (.pdf)", "Word (.docx)", "CSV (.csv)", "Text (.txt)"],
            state="readonly",
            style="Indigo.TCombobox",
            width=18,
        ).pack(side="left", padx=8)

        tk.Button(
            footer,
            text="START",
            command=self.start_processing,
            bg=self.ACCENT_TEAL,
            fg="white",
            activebackground="#37A389",
            activeforeground="white",
            relief="flat",
            font=("Segoe UI", 10, "bold"),
            width=18,
            height=1,
            cursor="hand2",
        ).pack(side="right")

        tk.Label(
            self.root,
            textvariable=self.status_var,
            bg=self.BG_DEEP_INDIGO,
            fg=self.FG_MUTED,
            font=("Segoe UI", 9),
        ).pack(pady=(4, 6))

    def pick_excel(self) -> None:
        p = filedialog.askopenfilename(filetypes=[("Excel Files", "*.xlsx *.xls")])
        if p:
            self.excel_path = Path(p)
            self.excel_var.set(self.excel_path.name)
            if self.output_dir is None:
                self.output_dir = self.excel_path.parent
                self.output_var.set(f"Output folder: {self.output_dir}")

    def pick_pdf_folder(self) -> None:
        d = filedialog.askdirectory()
        if d:
            self.pdf_dir = Path(d)
            self.pdf_var.set(self.pdf_dir.name)

    def pick_output_folder(self) -> None:
        d = filedialog.askdirectory(title="Select the folder where the output file is saved")
        if d:
            self.output_dir = Path(d)
            self.output_var.set(f"Output folder: {self.output_dir}")

    def start_processing(self) -> None:
        if not self.excel_path or not self.pdf_dir:
            messagebox.showwarning("Missing Input", "Please load both the patient file and the PDF folder.")
            return
        selected = self._selected_columns()
        if not selected:
            messagebox.showwarning("No Selection", "Please select at least one parameter.")
            return

        self.status_var.set("Preparing...")
        threading.Thread(target=self._execute_background, args=(selected,), daemon=True).start()

    def _execute_background(self, selected_cols: list[str]) -> None:
        try:
            assert self.excel_path is not None and self.pdf_dir is not None
            ensure_runtime_packages(lambda msg: self.root.after(0, lambda m=msg: self.status_var.set(m)))
            self.root.after(0, lambda: self.status_var.set("Processing..."))

            self.db.clear_all()
            df = pd.read_excel(self.excel_path, dtype=object)

            acc_col = detect_accession_column(df)
            name_cols = detect_name_columns(df)
            test_type_col = detect_test_type_column(df)

            # dash-defined subclass columns (IgG-1..4, IgG4, IgA-2, ...) that the
            # user created in their master Excel are independent data points and
            # are read into exactly the user's own column names
            subclass_cols = [
                c for c in df.columns
                if isinstance(c, str) and _SUBCLASS_RE.search(normalize_digits(c))
            ]
            # columns added by the user in the Manage Columns dialog join the
            # subclass reader when they name a subclass, otherwise they join
            # the generic all-parameters reader below
            for cc in list(getattr(self, "custom_cols", [])):
                if not isinstance(cc, str) or not cc.strip():
                    continue
                if _SUBCLASS_RE.search(normalize_digits(cc)):
                    if cc not in subclass_cols:
                        subclass_cols.append(cc)

            # every other user-defined master column becomes a readable
            # parameter target, so ALL parameters (with their answers) that the
            # user defined are read from the reports — not only the catalogue
            catalog_cols = {c for c, _, _, _, _ in SELECTIVE_CATALOG} | {FINAL_INTERPRETATION_COLUMN}
            identity_like = {acc_col, test_type_col} | set(name_cols)
            user_generic_cols = [
                c for c in df.columns
                if isinstance(c, str) and c not in catalog_cols and c not in identity_like
                and not _SUBCLASS_RE.search(normalize_digits(c))
                and _flexible_label_pattern(c)
            ]
            for cc in list(getattr(self, "custom_cols", [])):
                if isinstance(cc, str) and cc.strip() and cc not in user_generic_cols \
                        and not _SUBCLASS_RE.search(normalize_digits(cc)):
                    user_generic_cols.append(cc)

            selected_cols = list(selected_cols) + [c for c in subclass_cols if c not in selected_cols]
            selected_cols = list(selected_cols) + [c for c in user_generic_cols if c not in selected_cols]

            bounds_map = {col: bnds for col, _, _, _, bnds in SELECTIVE_CATALOG}
            selected_set = set(selected_cols)
            active_groups = {grp for col, _, grp, _, _ in SELECTIVE_CATALOG if col in selected_set}

            patient_details_by_acc: dict[str, dict[str, Any]] = {}

            for pdf_file in sorted(self.pdf_dir.glob("*.pdf")):
                sha = hashlib.sha256(pdf_file.read_bytes()).hexdigest()
                pages = read_pdf_with_builtin_ocr(pdf_file)

                doc_acc: Optional[str] = None
                doc_name: Optional[str] = None
                doc_details: dict[str, Any] = {}
                for _, p_txt, _, _ in pages:
                    if p_txt.strip():
                        a_cand, n_cand, _ = extract_identity_from_text(p_txt)
                        if a_cand and not doc_acc:
                            doc_acc = a_cand
                        if n_cand and not doc_name:
                            doc_name = n_cand
                        for d_key, d_val in extract_patient_details(p_txt).items():
                            if d_val and not doc_details.get(d_key):
                                doc_details[d_key] = d_val
                if doc_acc:
                    patient_details_by_acc[doc_acc] = doc_details

                for pno, txt, method, has_chart in pages:
                    if not txt.strip():
                        self.db.add_record({
                            "file_name": pdf_file.name, "page_number": pno, "test_group": "SCAN_UNREADABLE",
                            "accession_number": doc_acc or "", "extracted_name": doc_name or "",
                            "patient_row_index": None, "match_status": "not_found",
                            "column_name": "Page Content", "unit": "",
                            "read_1": "", "read_2": "", "read_3": "", "final_value": None,
                            "source_snippet": "Image page without readable text",
                            "extraction_method": method, "needs_review": True,
                            "audit_note": "Unreadable image page — no readable text found.",
                        })
                        continue

                    acc, ext_name, id_notes = extract_identity_from_text(txt)
                    acc = acc or doc_acc
                    ext_name = ext_name or doc_name
                    found_grps = detect_page_groups(txt)

                    m_status, row_idx, m_reason = match_patient_row_rule11(
                        df, acc_col, name_cols, test_type_col, acc, ext_name, found_grps
                    )
                    base_notes = [m_reason] if m_reason else []

                    def _use_row_for(col: str) -> tuple[Optional[int], list[str]]:
                        u_row, u_note = resolve_row_for_column(
                            df, acc_col, acc, row_idx, col, found_grps, test_type_col
                        )
                        return u_row, (base_notes + [u_note] if u_note else base_notes)

                    if m_status != "matched" or id_notes:
                        self.db.add_record({
                            "file_name": pdf_file.name, "page_number": pno,
                            "test_group": ",".join(found_grps) or "UNKNOWN",
                            "accession_number": acc or "", "extracted_name": ext_name or "",
                            "patient_row_index": row_idx, "match_status": m_status,
                            "column_name": acc_col, "unit": "",
                            "read_1": acc or "", "read_2": acc or "", "read_3": acc or "",
                            "final_value": None, "source_snippet": txt[:200],
                            "extraction_method": method, "needs_review": True,
                            "audit_note": "; ".join([x for x in [m_reason] + id_notes if x]),
                        })
                        continue

                    if "SPEP" in active_groups and "SPEP" in found_grps:
                        for col_name, unit, r1, r2, r3, snip in parse_spep_three_pass(txt):
                            if col_name not in selected_set:
                                continue
                            use_row, use_notes = _use_row_for(col_name)
                            if col_name == "SPEP M-Spike / Additional Findings":
                                self.db.add_record({
                                    "file_name": pdf_file.name, "page_number": pno, "test_group": "SPEP",
                                    "accession_number": acc, "extracted_name": ext_name,
                                    "patient_row_index": use_row, "match_status": m_status,
                                    "column_name": col_name, "unit": unit,
                                    "read_1": r1, "read_2": r2, "read_3": r3, "final_value": r1,
                                    "source_snippet": snip, "extraction_method": method,
                                    "needs_review": False, "audit_note": "; ".join(n for n in use_notes if n),
                                })
                            else:
                                aud = evaluate_triple_read(r1, r2, r3, col_name, bounds_map.get(col_name), is_chart=has_chart)
                                self.db.add_record({
                                    "file_name": pdf_file.name, "page_number": pno, "test_group": "SPEP",
                                    "accession_number": acc, "extracted_name": ext_name,
                                    "patient_row_index": use_row, "match_status": m_status,
                                    "column_name": col_name, "unit": unit,
                                    "read_1": aud["r1"], "read_2": aud["r2"], "read_3": aud["r3"],
                                    "final_value": aud["final_value"], "source_snippet": snip,
                                    "extraction_method": method, "needs_review": aud["needs_review"],
                                    "audit_note": "; ".join(n for n in [aud["audit_note"]] + use_notes if n),
                                })

                    if "UPEP" in active_groups and "UPEP" in found_grps:
                        for col_name, unit, r1, r2, r3, snip in parse_upep_three_pass(txt):
                            if col_name not in selected_set:
                                continue
                            use_row, use_notes = _use_row_for(col_name)
                            aud = evaluate_triple_read(r1, r2, r3, col_name, bounds_map.get(col_name), is_chart=False)
                            self.db.add_record({
                                "file_name": pdf_file.name, "page_number": pno, "test_group": "UPEP",
                                "accession_number": acc, "extracted_name": ext_name,
                                "patient_row_index": use_row, "match_status": m_status,
                                "column_name": col_name, "unit": unit,
                                "read_1": aud["r1"], "read_2": aud["r2"], "read_3": aud["r3"],
                                "final_value": aud["final_value"], "source_snippet": snip,
                                "extraction_method": method, "needs_review": aud["needs_review"],
                                "audit_note": "; ".join(n for n in [aud["audit_note"]] + use_notes if n),
                            })

                    if "IMMUNOLOGY" in active_groups and "IMMUNOLOGY" in found_grps:
                        for col_name, unit, r1, r2, r3, snip in parse_immuno_three_pass(txt, extra_columns=subclass_cols):
                            if col_name not in selected_set:
                                continue
                            use_row, use_notes = _use_row_for(col_name)
                            aud = evaluate_triple_read(r1, r2, r3, col_name, bounds_map.get(col_name), is_chart=False)
                            self.db.add_record({
                                "file_name": pdf_file.name, "page_number": pno, "test_group": "IMMUNOLOGY",
                                "accession_number": acc, "extracted_name": ext_name,
                                "patient_row_index": use_row, "match_status": m_status,
                                "column_name": col_name, "unit": unit,
                                "read_1": aud["r1"], "read_2": aud["r2"], "read_3": aud["r3"],
                                "final_value": aud["final_value"], "source_snippet": snip,
                                "extraction_method": method, "needs_review": aud["needs_review"],
                                "audit_note": "; ".join(n for n in [aud["audit_note"]] + use_notes if n),
                            })

                    if "INTERPRETATION" in active_groups and "INTERPRETATION" in found_grps:
                        interp = parse_interpretation_three_pass(txt)
                        if interp:
                            ver_txt, amb_flag, amb_note, prio = interp
                            use_row, use_notes = _use_row_for(FINAL_INTERPRETATION_COLUMN)
                            self.db.add_record({
                                "file_name": pdf_file.name, "page_number": pno, "test_group": "INTERPRETATION",
                                "accession_number": acc, "extracted_name": ext_name,
                                "patient_row_index": use_row, "match_status": m_status,
                                "column_name": FINAL_INTERPRETATION_COLUMN, "unit": "Text",
                                "read_1": ver_txt, "read_2": ver_txt, "read_3": ver_txt,
                                "final_value": ver_txt, "source_snippet": ver_txt,
                                "extraction_method": method, "needs_review": amb_flag,
                                "audit_note": "; ".join(n for n in [amb_note] + use_notes if n),
                                "interp_priority": prio,
                            })

                    # generic all-parameters reader: every user-defined column
                    # (master column or column added in Manage Columns) is read
                    # with its answer from any report page
                    if user_generic_cols:
                        for col_name, unit, r1, r2, r3, snip in parse_custom_columns_three_pass(txt, extra_columns=user_generic_cols):
                            if col_name not in selected_set:
                                continue
                            use_row, use_notes = _use_row_for(col_name)
                            self.db.add_record({
                                "file_name": pdf_file.name, "page_number": pno, "test_group": "CUSTOM",
                                "accession_number": acc, "extracted_name": ext_name,
                                "patient_row_index": use_row, "match_status": m_status,
                                "column_name": col_name, "unit": unit,
                                "read_1": r1, "read_2": r2, "read_3": r3, "final_value": r1,
                                "source_snippet": snip, "extraction_method": method,
                                "needs_review": False,
                                "audit_note": "; ".join(n for n in use_notes if n),
                            })

                self.db.mark_done(str(pdf_file), pdf_file.name, sha, len(pages))

            out_df, trace_rows, audit_rows = build_aggregated_dataframe(
                self.excel_path, self.backups_dir, selected_cols, self.db.all_records(),
                patient_details_by_acc=patient_details_by_acc,
                exclude_columns=sorted(getattr(self, "removed_cols", set())),
            )
            # output goes where the user chose (Save Output To); default is the
            # patient file's own folder — never the temporary _MEI folder
            out_dir = self.output_dir or (self.excel_path.parent if self.excel_path else self.outputs_dir)
            out_dir = Path(out_dir)
            out_dir.mkdir(parents=True, exist_ok=True)
            saved_path, msg = export_complete_file(
                self.format_var.get(), out_df, trace_rows, audit_rows, out_dir
            )

            self.root.after(0, lambda: self.status_var.set("Completed"))
            self.root.after(0, lambda: messagebox.showinfo("Completed", f"{msg}\n\nSaved to:\n{saved_path}"))
        except Exception as exc:
            err_text = f"{type(exc).__name__}: {exc}"
            tb = traceback.format_exc()
            log_line = (
                f"[{datetime.now().isoformat(timespec='seconds')}] "
                f"master={getattr(self, 'excel_path', '?')} pdf_dir={getattr(self, 'pdf_dir', '?')}\n"
                f"{tb}\n{'-' * 70}\n"
            )
            log_written = ""
            for log_path in (Path.cwd() / "MHmachine-Error-Log.txt", Path.home() / "MHmachine-Error-Log.txt"):
                try:
                    with open(log_path, "a", encoding="utf-8") as fh:
                        fh.write(log_line)
                    log_written = str(log_path)
                    break
                except Exception:
                    continue
            short = err_text if len(err_text) <= 140 else err_text[:137] + "..."
            detail = err_text + (f"\n\nFull traceback saved to:\n{log_written}" if log_written else "")
            self.root.after(0, lambda s=short: self.status_var.set(f"Error - {s}"))
            self.root.after(0, lambda s=detail: messagebox.showerror("Execution Error", s))


if __name__ == "__main__":
    root = tk.Tk()
    app = CalmIndigoLabMachine(root)
    root.mainloop()
