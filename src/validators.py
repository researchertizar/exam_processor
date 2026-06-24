"""
=============================================================
  validators.py — Data Validation, Cleaning & Normalization
=============================================================
"""

import re
import logging
from typing import Optional, Tuple, List, Dict, Any

import pandas as pd

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────
# CONSTANTS
# ─────────────────────────────────────────────────────────

PHONE_MIN_DIGITS = 7
PHONE_MAX_DIGITS = 15
PHONE_DEFAULT_COUNTRY_CODE = "91"  # India

# Common column name variations for auto-detection
ROLL_ALIASES = [
    "roll", "roll no", "roll number", "roll_no", "roll_no.",
    "rollnum", "roll no.", "id", "student id", "reg no",
    "reg number", "register no", "registration number", "regno",
]
NAME_ALIASES = [
    "name", "student name", "full name", "student", "candidate",
    "candidate name", "student_name", "fullname",
]
PHONE_ALIASES = [
    "phone", "phone number", "phone no", "mobile", "mobile number",
    "mobile no", "contact", "contact number", "contact no",
    "phone_number", "phonenumber", "mob", "mob no", "cell",
    "cell number", "tel", "telephone", "whatsapp",
]
MARKS_ALIASES = [
    "marks", "mark", "score", "scores", "total", "total marks",
    "total mark", "points", "grade", "obtained marks", "marks obtained",
    "result", "marks scored",
]
EXAM_ALIASES = [
    "exam", "exam name", "test", "test name", "paper",
    "subject", "exam_name", "test_name",
]
SUBGROUP_ALIASES = [
    "sub group", "subgroup", "sub-group", "group", "section",
    "batch", "sub_group", "division", "stream",
]
CONTACT_ALIASES = [
    "contact", "contact number", "phone", "phone number",
    "mobile", "mobile number", "contact_number", "phone_number",
]


# ─────────────────────────────────────────────────────────
# STRING CLEANING
# ─────────────────────────────────────────────────────────

def clean_string(value: Any) -> str:
    """
    Normalize a string for matching purposes.
    Handles NaN, whitespace, special chars, and unicode issues.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    s = str(value).strip()
    s = s.lower()
    # Normalize unicode (e.g., accented chars)
    try:
        import unicodedata
        s = unicodedata.normalize("NFKD", s)
        s = "".join(c for c in s if not unicodedata.combining(c))
    except Exception:
        pass
    # Collapse multiple spaces, remove special chars
    s = re.sub(r"\s+", " ", s)
    s = re.sub(r"[^a-z0-9\s]", "", s)
    return s.strip()


def clean_phone(value: Any) -> str:
    """
    Extract and normalize phone number to digits only.
    Returns last 10 digits (assuming Indian format) or all digits if short.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    digits = re.sub(r"\D", "", str(value))

    # Remove leading country code (91, 0, etc.)
    if len(digits) > 10:
        if digits.startswith("91"):
            digits = digits[2:]
        elif digits.startswith("0"):
            digits = digits[1:]

    # Validate
    if len(digits) < PHONE_MIN_DIGITS or len(digits) > PHONE_MAX_DIGITS:
        return ""

    # Take last 10 for Indian mobile
    return digits[-10:] if len(digits) >= 10 else digits


def clean_roll_number(value: Any) -> str:
    """
    Normalize roll number: strip whitespace, uppercase, remove extra spaces.
    """
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    s = str(value).strip()
    s = re.sub(r"\s+", "", s)
    return s.upper()


# ─────────────────────────────────────────────────────────
# COLUMN AUTO-DETECTION
# ─────────────────────────────────────────────────────────

def detect_column(df: pd.DataFrame, aliases: List[str], label: str) -> Optional[str]:
    """
    Try to auto-detect a column by matching known aliases.
    Returns the actual column name or None.
    """
    cols_lower = {c.strip().lower(): c for c in df.columns}

    for alias in aliases:
        if alias.lower() in cols_lower:
            detected = cols_lower[alias.lower()]
            logger.debug(f"Auto-detected '{label}' column: '{detected}'")
            return detected

    # Partial match (e.g., "roll_no_2024" contains "roll")
    for alias in aliases:
        for col_lower, col_actual in cols_lower.items():
            if alias.lower() in col_lower:
                logger.debug(
                    f"Partial-detected '{label}' column: '{col_actual}' "
                    f"(matched '{alias}')"
                )
                return col_actual

    return None


def auto_detect_columns(
    df: pd.DataFrame,
) -> Dict[str, Optional[str]]:
    """
    Auto-detect all needed columns from a DataFrame.
    """
    return {
        "roll":    detect_column(df, ROLL_ALIASES, "Roll Number"),
        "name":    detect_column(df, NAME_ALIASES, "Name"),
        "phone":   detect_column(df, PHONE_ALIASES, "Phone"),
        "marks":   detect_column(df, MARKS_ALIASES, "Marks"),
        "exam":    detect_column(df, EXAM_ALIASES, "Exam"),
        "subgroup": detect_column(df, SUBGROUP_ALIASES, "Sub Group"),
        "contact": detect_column(df, CONTACT_ALIASES, "Contact"),
    }


# ─────────────────────────────────────────────────────────
# DATA VALIDATION
# ─────────────────────────────────────────────────────────

class ValidationError(Exception):
    """Raised when input data fails validation."""
    def __init__(self, message: str, details: Optional[Dict] = None):
        super().__init__(message)
        self.details = details or {}


def validate_file_exists(filepath: str) -> None:
    """Check if file exists and is readable."""
    from pathlib import Path
    path = Path(filepath)

    if not path.exists():
        raise FileNotFoundError(
            f"File not found: '{filepath}'\n"
            f"  → Check the file path and try again."
        )

    if not path.is_file():
        raise ValueError(
            f"Path is not a file: '{filepath}'"
        )

    if path.stat().st_size == 0:
        raise ValueError(
            f"File is empty (0 bytes): '{filepath}'"
        )

    # Check extension
    valid_ext = {".xlsx", ".xls", ".csv", ".tsv"}
    if path.suffix.lower() not in valid_ext:
        raise ValueError(
            f"Unsupported file format: '{path.suffix}'\n"
            f"  → Supported: {', '.join(valid_ext)}"
        )


def validate_dataframe(
    df: pd.DataFrame,
    required_columns: List[str],
    source_name: str = "file",
) -> None:
    """Validate that a DataFrame has the required columns and data."""
    if df is None or df.empty:
        raise ValidationError(
            f"No data found in {source_name}.",
            details={"rows": 0, "columns": list(df.columns) if df is not None else []},
        )

    missing = [c for c in required_columns if c not in df.columns]
    if missing:
        raise ValidationError(
            f"Missing required columns in {source_name}: {missing}\n"
            f"  → Available columns: {list(df.columns)}",
            details={"missing_columns": missing, "available": list(df.columns)},
        )

    # Check for all-NaN columns
    all_nan = [c for c in required_columns if df[c].isna().all()]
    if all_nan:
        raise ValidationError(
            f"Columns with no data in {source_name}: {all_nan}",
            details={"all_nan_columns": all_nan},
        )


def validate_marks_numeric(df: pd.DataFrame, marks_col: str) -> pd.DataFrame:
    """
    Ensure marks column is numeric. Coerce non-numeric values.
    Returns count of coerced values.
    """
    original = df[marks_col].copy()
    df[marks_col] = pd.to_numeric(df[marks_col], errors="coerce")

    failed = df[marks_col].isna() & original.notna()
    failed_count = failed.sum()

    if failed_count > 0:
        logger.warning(
            f"  ⚠ {failed_count} non-numeric mark values found and set to 0"
        )
        # Log specific bad values
        bad_vals = original[failed].unique()[:10]
        for v in bad_vals:
            logger.debug(f"    Bad mark value: '{v}'")

    df[marks_col] = df[marks_col].fillna(0)
    return df


def get_duplicate_report(
    df: pd.DataFrame,
    roll_col: str,
    name_col: str,
    exam_col: str,
) -> pd.DataFrame:
    """
    Find duplicate entries (same student + same exam).
    """
    dupes = df[df.duplicated(subset=[roll_col, exam_col], keep=False)]
    if not dupes.empty:
        logger.warning(
            f"  ⚠ {len(dupes)} duplicate entries found "
            f"(same student, same exam)"
        )
    return dupes


# ─────────────────────────────────────────────────────────
# FUZZY MATCHING (for name-based lookup when phone fails)
# ─────────────────────────────────────────────────────────

def fuzzy_match_name(
    target: str,
    candidates: Dict[str, Any],
    threshold: int = 85,
) -> Optional[Tuple[str, int]]:
    """
    Fuzzy match a name against a dictionary of {clean_name: data}.
    Returns (best_match_key, score) or None if below threshold.
    """
    try:
        from thefuzz import fuzz
    except ImportError:
        logger.debug("thefuzz not installed; skipping fuzzy matching")
        return None

    if not target or not candidates:
        return None

    best_key = None
    best_score = 0

    for key in candidates:
        # Use token_sort_ratio for handling word order differences
        score = fuzz.token_sort_ratio(target, key)
        if score > best_score:
            best_score = score
            best_key = key

    if best_score >= threshold:
        return (best_key, best_score)

    return None