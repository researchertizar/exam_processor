"""
=============================================================
  core.py — Business Logic Engine
  COMPLETE REWRITE — focused on correctness and reliability
=============================================================
"""

import os
import time
import shutil
import logging
from pathlib import Path
from typing import Optional, Dict, List, Tuple, Any, Callable
from dataclasses import dataclass, field

import pandas as pd

from validators import (
    clean_string, clean_phone, clean_roll_number,
    auto_detect_columns, validate_file_exists,
    fuzzy_match_name,
)

logger = logging.getLogger(__name__)


# ─────────────────────────────────────────────────────────
# RESULT DATA CLASS
# ─────────────────────────────────────────────────────────

@dataclass
class ProcessingResult:
    """Holds all output DataFrames and status."""
    summary_df: Optional[pd.DataFrame] = None
    partial_df: Optional[pd.DataFrame] = None
    corrected_df: Optional[pd.DataFrame] = None
    corrections_log: Optional[pd.DataFrame] = None
    unmatched_df: Optional[pd.DataFrame] = None
    success: bool = False
    error: Optional[str] = None
    stats: Dict[str, Any] = field(default_factory=dict)


def safe_str(val: Any) -> str:
    """Safely convert a pandas value to string, handling None, NaN, and pd.NA."""
    if pd.isna(val):
        return ""
    return str(val).strip()



# ─────────────────────────────────────────────────────────
# SAFE FILE EXPORT
# ─────────────────────────────────────────────────────────

def safe_export(sheets: Dict[str, pd.DataFrame], output_path: str) -> Tuple[bool, str]:
    """
    Export multiple DataFrames to a multi-sheet Excel file.
    Handles file locks by writing to a .xlsx temp file first,
    then replacing the original. If original is locked,
    auto-saves with a timestamp suffix.
    """

    # Use .xlsx temp extension (ExcelWriter requires valid Excel ext)
    base, ext = os.path.splitext(output_path)
    if ext.lower() not in (".xlsx", ".xls", ".xlsm"):
        ext = ".xlsx"
    temp_path = f"{base}_temp_{int(time.time())}{ext}"

    try:
        # Step 1: Write to temp .xlsx file
        writer = pd.ExcelWriter(temp_path, engine="openpyxl")
        try:
            for sheet_name, df in sheets.items():
                if df is not None and not df.empty:
                    df.to_excel(writer, sheet_name=sheet_name, index=False)
        finally:
            writer.close()

        # Step 2: Try to replace original
        if os.path.exists(output_path):
            try:
                os.remove(output_path)
            except PermissionError:
                # Original is locked (open in Excel etc.)
                alt_path = f"{base}_{int(time.time())}{ext}"
                shutil.move(temp_path, alt_path)
                return True, alt_path

        # Step 3: Move temp → final
        shutil.move(temp_path, output_path)
        return True, output_path

    except Exception as e:
        # Cleanup temp on failure
        if os.path.exists(temp_path):
            try:
                os.remove(temp_path)
            except OSError:
                pass
        return False, str(e)


# ─────────────────────────────────────────────────────────
# FILE LOADING
# ─────────────────────────────────────────────────────────

def _read_csv_safe(filepath: str, sep: str = ",") -> pd.DataFrame:
    """Read CSV with automatic encoding detection."""
    for enc in ["utf-8", "latin-1", "cp1252", "iso-8859-1"]:
        try:
            return pd.read_csv(
                filepath, sep=sep, encoding=enc,
                dtype=str, on_bad_lines="warn", engine="python",
            )
        except UnicodeDecodeError:
            continue
    raise ValueError(f"Cannot decode '{filepath}' with any standard encoding")


def load_test_file(
    filepath: str,
    sheet_names: Optional[List[str]] = None,
    progress: Optional[Callable] = None,
) -> Tuple[pd.DataFrame, Dict[str, Optional[str]]]:
    """
    Load test results from Excel or CSV.

    If multiple sheets exist, each sheet becomes an exam and
    a '_exam_' column is added with the sheet name.

    Returns:
        (DataFrame, auto-detected column mapping dict)
    """
    validate_file_exists(filepath)
    path = Path(filepath)
    ext = path.suffix.lower()

    if progress:
        progress(f"Reading {path.name}...", 0.05)

    # ── CSV / TSV ──
    if ext in (".csv", ".tsv"):
        sep = "\t" if ext == ".tsv" else ","
        df = _read_csv_safe(filepath, sep)
        df["_exam_"] = "Exam1"
        logger.info(f"  CSV loaded: {len(df)} rows")

    # ── Excel ──
    elif ext in (".xlsx", ".xls"):
        engine = "openpyxl" if ext == ".xlsx" else "xlrd"

        # Discover sheets
        if not sheet_names:
            xl = pd.ExcelFile(filepath, engine=engine)
            sheet_names = xl.sheet_names
            logger.info(f"  Auto-detected sheets: {sheet_names}")

        dfs = []
        for i, sheet in enumerate(sheet_names):
            if progress:
                pct = 0.05 + (i / len(sheet_names)) * 0.30
                progress(f"Reading sheet: {sheet}", pct)

            try:
                s_df = pd.read_excel(
                    filepath, sheet_name=sheet, dtype=str, engine=engine,
                )
                if s_df.empty:
                    logger.warning(f"  Sheet '{sheet}' is empty, skipping")
                    continue

                # Tag each row with the sheet/exam name
                if len(sheet_names) > 1:
                    s_df["_exam_"] = sheet

                dfs.append(s_df)
                logger.info(f"  Sheet '{sheet}': {len(s_df)} rows")
            except Exception as e:
                logger.warning(f"  Failed to read sheet '{sheet}': {e}")

        if not dfs:
            raise ValueError(f"No valid data found in '{filepath}'")

        df = pd.concat(dfs, ignore_index=True)
        logger.info(f"  Total: {len(df)} rows from {len(dfs)} sheets")
    else:
        raise ValueError(f"Unsupported file format: '{ext}'")

    # Clean column names
    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")

    # Auto-detect columns
    detected = auto_detect_columns(df)

    # If we added _exam_ but auto-detect found an exam column too,
    # prefer the auto-detected one
    if detected.get("exam") and detected.get("exam") != "_exam_" and "_exam_" in df.columns:
        df.drop(columns=["_exam_"], inplace=True)
    elif "_exam_" in df.columns and not detected.get("exam"):
        detected["exam"] = "_exam_"

    return df, detected


def load_register_file(filepath: str) -> Tuple[pd.DataFrame, Dict[str, Optional[str]]]:
    """Load the roll number register."""
    validate_file_exists(filepath)
    path = Path(filepath)
    ext = path.suffix.lower()

    if ext in (".csv", ".tsv"):
        sep = "\t" if ext == ".tsv" else ","
        df = _read_csv_safe(filepath, sep)
    else:
        df = pd.read_excel(filepath, dtype=str, engine="openpyxl")

    df.columns = [str(c).strip() for c in df.columns]
    df = df.dropna(how="all")

    detected = auto_detect_columns(df)
    return df, detected


# ─────────────────────────────────────────────────────────
# MAIN PROCESSOR
# ─────────────────────────────────────────────────────────

class ExamProcessor:
    """
    Processes exam data step by step:
      1. Load and validate
      2. Correct roll numbers via register lookup
      3. Deduplicate (keep highest mark per student per exam)
      4. Count exams per student
      5. Filter all-exam attendees
      6. Calculate totals and pass counts
      7. Build ranked summary
    """

    def __init__(
        self,
        test_file: str,
        register_file: str,
        test_sheets: Optional[List[str]] = None,
        test_columns: Optional[Dict[str, str]] = None,
        register_columns: Optional[Dict[str, str]] = None,
        fuzzy_threshold: int = 85,
        pass_marks: Optional[float] = None,
        progress_callback: Optional[Callable] = None,
    ):
        self.test_file = test_file
        self.register_file = register_file
        self.test_sheets = test_sheets
        self.tc = test_columns or {}
        self.rc = register_columns or {}
        self.fuzzy_threshold = fuzzy_threshold
        self.pass_marks = pass_marks  # None = auto (40% of max per exam)
        self.cb = progress_callback or (lambda m, p: None)

    def _report(self, msg: str, pct: float):
        logger.info(f"[{pct*100:5.1f}%] {msg}")
        self.cb(msg, pct)

    def _resolve_col(self, manual: Optional[str], detected: Optional[str]) -> Optional[str]:
        """Manual override takes priority over auto-detected."""
        return manual or detected

    def process(self) -> ProcessingResult:
        result = ProcessingResult()
        stats = {}

        try:
            # ═══════════════════════════════════════
            # STEP 1: LOAD FILES
            # ═══════════════════════════════════════
            self._report("Loading test results...", 0.05)

            test_df, t_det = load_test_file(
                self.test_file, self.test_sheets, self.cb
            )

            self._report("Loading register...", 0.30)

            reg_df, r_det = load_register_file(self.register_file)

            stats["test_rows"] = len(test_df)
            stats["register_rows"] = len(reg_df)
            self._report(
                f"Loaded {len(test_df)} test + {len(reg_df)} register records", 0.35)

            # ═══════════════════════════════════════
            # STEP 2: RESOLVE COLUMN NAMES
            # ═══════════════════════════════════════
            t_name = self._resolve_col(self.tc.get("name"),  t_det.get("name"))
            t_roll = self._resolve_col(self.tc.get("roll"),  t_det.get("roll"))
            t_phone = self._resolve_col(
                self.tc.get("phone"), t_det.get("phone"))
            t_marks = self._resolve_col(
                self.tc.get("marks"), t_det.get("marks"))
            t_exam = self._resolve_col(self.tc.get("exam"),  t_det.get("exam"))

            r_name = self._resolve_col(
                self.rc.get("name"),    r_det.get("name"))
            r_roll = self._resolve_col(
                self.rc.get("roll"),    r_det.get("roll"))
            r_phone = self._resolve_col(
                self.rc.get("phone"),   r_det.get("phone"))
            r_contact = self._resolve_col(
                self.rc.get("contact"), r_det.get("contact"))
            r_subgroup = self._resolve_col(
                self.rc.get("subgroup"), r_det.get("subgroup"))

            logger.info(f"  Test columns: name={t_name}, roll={t_roll}, "
                        f"phone={t_phone}, marks={t_marks}, exam={t_exam}")
            logger.info(f"  Reg columns:  name={r_name}, roll={r_roll}, "
                        f"phone={r_phone}, contact={r_contact}, subgroup={r_subgroup}")

            # Validate required
            missing = []
            if not t_name:
                missing.append(
                    f"Name (test). Available: {list(test_df.columns)}")
            if not t_exam:
                missing.append(
                    f"Exam (test). Available: {list(test_df.columns)}")
            if not t_marks:
                missing.append(
                    f"Marks (test). Available: {list(test_df.columns)}")
            if not r_name:
                missing.append(
                    f"Name (register). Available: {list(reg_df.columns)}")

            if missing:
                result.error = "Missing required columns:\n  " + \
                    "\n  ".join(missing)
                return result

            # ═══════════════════════════════════════
            # STEP 3: CLEAN AND CONVERT DATA TYPES
            # ═══════════════════════════════════════
            self._report("Cleaning data...", 0.38)

            # CRITICAL: Convert marks to numeric RIGHT NOW
            test_df["_marks_"] = pd.to_numeric(
                test_df[t_marks], errors="coerce")
            bad_marks = test_df["_marks_"].isna().sum()
            if bad_marks > 0:
                logger.warning(
                    f"  {bad_marks} non-numeric marks converted to 0")
            test_df["_marks_"] = test_df["_marks_"].fillna(0)

            # Verify marks are actually numeric
            assert test_df["_marks_"].dtype in ["float64", "int64", "float32", "int32"], \
                f"Marks column failed numeric conversion: {test_df['_marks_'].dtype}"

            # Clean key columns for matching
            test_df["_name_clean_"] = test_df[t_name].apply(clean_string)
            test_df["_phone_clean_"] = test_df[t_phone].apply(
                clean_phone) if t_phone else ""
            test_df["_roll_clean_"] = test_df[t_roll].apply(
                clean_roll_number) if t_roll else ""

            # Exam column (normalize)
            test_df["_exam_"] = test_df[t_exam].astype(str).str.strip()
            unique_exams = sorted(test_df["_exam_"].dropna().unique())
            stats["exams_found"] = len(unique_exams)
            stats["exam_names"] = list(unique_exams)
            self._report(f"Exams: {unique_exams}", 0.40)

            # Register key columns
            reg_df["_name_clean_"] = reg_df[r_name].apply(clean_string)
            reg_df["_phone_clean_"] = reg_df[r_phone].apply(
                clean_phone) if r_phone else ""
            reg_df["_roll_clean_"] = reg_df[r_roll].apply(
                clean_roll_number) if r_roll else ""

            # ═══════════════════════════════════════
            # STEP 4: BUILD LOOKUPS FROM REGISTER
            # ═══════════════════════════════════════
            self._report("Building register lookups...", 0.43)

            # Phone → register row (most reliable)
            phone_lu = {}
            for _, row in reg_df.iterrows():
                ph = row["_phone_clean_"]
                if ph and ph not in phone_lu:
                    phone_lu[ph] = row

            # Name → register row
            name_lu = {}
            for _, row in reg_df.iterrows():
                nm = row["_name_clean_"]
                if nm and nm not in name_lu:
                    name_lu[nm] = row

            # Roll → register row
            roll_lu = {}
            for _, row in reg_df.iterrows():
                rl = row["_roll_clean_"]
                if rl and rl not in roll_lu:
                    roll_lu[rl] = row

            logger.info(f"  Lookups: {len(phone_lu)} phones, "
                        f"{len(name_lu)} names, {len(roll_lu)} rolls")

            # ═══════════════════════════════════════
            # STEP 5: MATCH TEST RECORDS → REGISTER
            # ═══════════════════════════════════════
            self._report("Matching records...", 0.48)

            corrected_rolls = []
            match_methods = []
            reg_names_out = []
            reg_contacts_out = []
            reg_subgroups_out = []

            matched_count = 0
            fuzzy_count = 0
            unmatched_count = 0
            corrected_count = 0
            total = len(test_df)

            for idx, row in test_df.iterrows():
                ph = row["_phone_clean_"]
                nm = row["_name_clean_"]
                rl = row["_roll_clean_"]

                reg_row = None
                method = "unmatched"

                # Match priority: phone → roll → name_exact → name_fuzzy
                if ph and ph in phone_lu:
                    reg_row = phone_lu[ph]
                    method = "phone"
                elif rl and rl in roll_lu:
                    reg_row = roll_lu[rl]
                    method = "roll"
                elif nm and nm in name_lu:
                    reg_row = name_lu[nm]
                    method = "name_exact"
                elif nm:
                    result_match = fuzzy_match_name(
                        nm, name_lu, self.fuzzy_threshold)
                    if result_match:
                        reg_row = name_lu[result_match[0]]
                        method = "name_fuzzy"
                        fuzzy_count += 1

                if reg_row is not None:
                    matched_count += 1
                    new_roll = safe_str(reg_row.get(r_roll)) if r_roll else ""
                    old_roll = safe_str(row.get(t_roll)) if t_roll else ""

                    corrected_rolls.append(new_roll)
                    reg_names_out.append(
                        safe_str(reg_row.get(r_name)) if r_name else "")
                    reg_contacts_out.append(
                        safe_str(reg_row.get(r_contact)) if r_contact else "")
                    reg_subgroups_out.append(
                        safe_str(reg_row.get(r_subgroup)) if r_subgroup else "")

                    if clean_roll_number(old_roll) != clean_roll_number(new_roll):
                        corrected_count += 1
                else:
                    unmatched_count += 1
                    
                    # Generate a unique key for unmatched records to avoid grouping different students
                    original_roll = safe_str(row.get(t_roll)) if t_roll else ""
                    if original_roll:
                        corrected_rolls.append(original_roll)
                    elif nm or ph:
                        corrected_rolls.append(f"UNMATCHED_{nm}_{ph}")
                    else:
                        corrected_rolls.append(f"UNMATCHED_row_{idx}")
                        
                    reg_names_out.append(
                        safe_str(row.get(t_name)) if t_name else "")
                    reg_contacts_out.append("")
                    reg_subgroups_out.append("")

                match_methods.append(method)

                # Progress every 500 rows
                if (idx + 1) % 500 == 0 or idx == total - 1:
                    pct = 0.48 + ((idx + 1) / total) * 0.17
                    self._report(f"Matched {idx + 1}/{total}", pct)

            # Add resolved columns to test_df
            test_df["_corr_roll_"] = corrected_rolls
            test_df["_match_"] = match_methods
            test_df["_reg_name_"] = reg_names_out
            test_df["_reg_contact_"] = reg_contacts_out
            test_df["_reg_subgrp_"] = reg_subgroups_out

            stats["matched"] = matched_count
            stats["fuzzy"] = fuzzy_count
            stats["unmatched"] = unmatched_count
            stats["corrected"] = corrected_count

            self._report(
                f"Matched: {matched_count}, Corrected: {corrected_count}, "
                f"Unmatched: {unmatched_count}",
                0.65,
            )

            # ═══════════════════════════════════════
            # STEP 6: DEDUPLICATE
            # (same student + same exam → keep highest mark)
            # ═══════════════════════════════════════
            self._report("Deduplicating...", 0.67)

            before_dedup = len(test_df)
            test_df = test_df.sort_values("_marks_", ascending=False).drop_duplicates(
                subset=["_corr_roll_", "_exam_"], keep="first",
            )
            after_dedup = len(test_df)
            dupes_removed = before_dedup - after_dedup
            stats["duplicates_removed"] = dupes_removed
            if dupes_removed > 0:
                logger.info(f"  Removed {dupes_removed} duplicate entries "
                            f"(same student, same exam)")

            # ═══════════════════════════════════════
            # STEP 7: COUNT EXAMS PER STUDENT
            # ═══════════════════════════════════════
            self._report("Counting exams per student...", 0.70)

            exam_counts = (
                test_df
                .groupby("_corr_roll_")["_exam_"]
                .nunique()
                .reset_index()
            )
            exam_counts.columns = ["_corr_roll_", "tests_attended"]

            total_exams = len(unique_exams)
            stats["total_exams"] = total_exams

            # Filter: only students who attended ALL exams (exclude empty/unmatched roll numbers)
            full_rolls = set(
                exam_counts[
                    (exam_counts["tests_attended"] == total_exams) &
                    (exam_counts["_corr_roll_"].str.strip() != "") &
                    (~exam_counts["_corr_roll_"].str.startswith("UNMATCHED_"))
                ]["_corr_roll_"]
            )
            stats["all_exam_attendees"] = len(full_rolls)
            stats["unique_students"] = test_df[
                (test_df["_corr_roll_"].str.strip() != "") &
                (~test_df["_corr_roll_"].str.startswith("UNMATCHED_"))
            ]["_corr_roll_"].nunique()

            self._report(
                f"{len(full_rolls)} / {stats['unique_students']} students "
                f"attended ALL {total_exams} exams",
                0.73,
            )

            if not full_rolls:
                result.success = True
                result.stats = stats
                self._report("No all-exam attendees found. Done.", 1.0)
                return result

            # ═══════════════════════════════════════
            # STEP 8: DETERMINE PASS THRESHOLDS
            # ═══════════════════════════════════════
            self._report("Calculating pass thresholds...", 0.75)

            max_per_exam = test_df.groupby("_exam_")["_marks_"].max().to_dict()

            if self.pass_marks is not None:
                thresholds = {exam: self.pass_marks for exam in unique_exams}
                logger.info(f"  Using fixed pass marks: {self.pass_marks}")
            else:
                thresholds = {
                    exam: max_per_exam[exam] * 0.4 for exam in unique_exams}
                logger.info(
                    f"  Auto pass thresholds (40% of max): {thresholds}")

            stats["pass_thresholds"] = thresholds

            # ═══════════════════════════════════════
            # STEP 9: BUILD SUMMARY (ALL-EXAM ATTENDEES)
            # ═══════════════════════════════════════
            self._report("Building summary for all-exam attendees...", 0.78)

            full_data = test_df[test_df["_corr_roll_"].isin(full_rolls)].copy()

            # Total score (SUM of marks — guaranteed numeric)
            total_scores = (
                full_data
                .groupby("_corr_roll_")["_marks_"]
                .sum()
                .reset_index()
            )
            total_scores.columns = ["_corr_roll_", "Total Score"]

            # Verify totals are reasonable
            max_possible = total_exams * max(max_per_exam.values())
            bad_totals = total_scores[total_scores["Total Score"]
                                      > max_possible]
            if not bad_totals.empty:
                logger.error(f"  ABNORMAL SCORES DETECTED (>{max_possible}):")
                for _, r in bad_totals.iterrows():
                    logger.error(
                        f"    Roll {r['_corr_roll_']}: {r['Total Score']}")

            # Tests attended (should = total_exams for all filtered students)
            tests_attended = (
                full_data
                .groupby("_corr_roll_")["_exam_"]
                .nunique()
                .reset_index()
            )
            tests_attended.columns = ["_corr_roll_", "Tests Attended"]

            # Tests passed (count exams where mark >= threshold)
            full_data["_threshold_"] = full_data["_exam_"].map(
                thresholds).fillna(0)
            full_data["_passed_"] = (
                full_data["_marks_"] >= full_data["_threshold_"]).astype(int)

            tests_passed = (
                full_data
                .groupby("_corr_roll_")["_passed_"]
                .sum()
                .reset_index()
            )
            tests_passed.columns = ["_corr_roll_", "Tests Passed"]

            # Student details (one row per student)
            details = (
                test_df
                .drop_duplicates(subset=["_corr_roll_"])[[
                    "_corr_roll_", "_reg_name_", "_reg_subgrp_", "_reg_contact_"
                ]]
                .copy()
            )

            # Merge all pieces
            summary = total_scores.merge(
                tests_attended, on="_corr_roll_", how="left")
            summary = summary.merge(tests_passed, on="_corr_roll_", how="left")
            summary = summary.merge(details, on="_corr_roll_", how="left")

            # Verify no row multiplication
            assert len(summary) == len(full_rolls), \
                f"Summary has {len(summary)} rows but expected {len(full_rolls)}"

            # Rename
            summary.rename(columns={
                "_reg_name_":    "Name",
                "_corr_roll_":   "Roll Number",
                "_reg_subgrp_":  "Sub Group",
                "_reg_contact_": "Contact",
            }, inplace=True)

            # Sort and rank
            summary.sort_values("Total Score", ascending=False, inplace=True)
            summary.reset_index(drop=True, inplace=True)
            summary["Rank"] = summary.index + 1

            # Fill NaN
            summary["Tests Attended"] = summary["Tests Attended"].fillna(
                0).astype(int)
            summary["Tests Passed"] = summary["Tests Passed"].fillna(
                0).astype(int)

            # Final column order
            summary = summary[[
                "Name", "Roll Number", "Sub Group", "Contact",
                "Tests Attended", "Tests Passed", "Total Score", "Rank",
            ]]

            result.summary_df = summary
            self._report(f"Summary: {len(summary)} students", 0.85)

            # ═══════════════════════════════════════
            # STEP 10: BUILD PARTIAL ATTENDANCE TABLE
            # ═══════════════════════════════════════
            partial_rolls = set(exam_counts["_corr_roll_"]) - full_rolls
            # Exclude empty and unmatched placeholder rolls from partial attendance
            partial_rolls = {r for r in partial_rolls if r.strip() != "" and not r.startswith("UNMATCHED_")}
            
            if partial_rolls:
                self._report(
                    f"Building partial attendance ({len(partial_rolls)} students)...", 0.87)

                pdata = test_df[test_df["_corr_roll_"].isin(
                    partial_rolls)].copy()

                p_totals = pdata.groupby("_corr_roll_")[
                    "_marks_"].sum().reset_index()
                p_totals.columns = ["_corr_roll_", "Total Score"]

                p_attended = pdata.groupby("_corr_roll_")[
                    "_exam_"].nunique().reset_index()
                p_attended.columns = ["_corr_roll_", "Tests Attended"]

                pdata["_threshold_"] = pdata["_exam_"].map(
                    thresholds).fillna(0)
                pdata["_passed_"] = (pdata["_marks_"] >=
                                     pdata["_threshold_"]).astype(int)
                p_passed = pdata.groupby("_corr_roll_")[
                    "_passed_"].sum().reset_index()
                p_passed.columns = ["_corr_roll_", "Tests Passed"]

                p_details = test_df.drop_duplicates(subset=["_corr_roll_"])[[
                    "_corr_roll_", "_reg_name_", "_reg_subgrp_", "_reg_contact_"
                ]]

                partial = p_totals.merge(
                    p_attended, on="_corr_roll_", how="left")
                partial = partial.merge(p_passed, on="_corr_roll_", how="left")
                partial = partial.merge(
                    p_details, on="_corr_roll_", how="left")

                partial.rename(columns={
                    "_reg_name_": "Name",
                    "_corr_roll_": "Roll Number",
                    "_reg_subgrp_": "Sub Group",
                    "_reg_contact_": "Contact",
                }, inplace=True)

                partial["Tests Attended"] = partial["Tests Attended"].fillna(
                    0).astype(int)
                partial["Tests Passed"] = partial["Tests Passed"].fillna(
                    0).astype(int)
                partial.sort_values(
                    "Tests Attended", ascending=False, inplace=True)
                partial.reset_index(drop=True, inplace=True)

                partial = partial[[
                    "Name", "Roll Number", "Sub Group", "Contact",
                    "Tests Attended", "Tests Passed", "Total Score",
                ]]

                result.partial_df = partial

            # ═══════════════════════════════════════
            # STEP 11: BUILD CORRECTED RESULTS TABLE
            # ═══════════════════════════════════════
            self._report("Building corrected results table...", 0.90)

            corrected_display = test_df[[
                t_name, "_corr_roll_", "_exam_", "_marks_",
                "_reg_subgrp_", "_reg_contact_", "_match_",
            ]].copy()

            if t_roll and t_roll in test_df.columns:
                corrected_display.insert(1, "Original Roll", test_df[t_roll])
            if t_phone and t_phone in test_df.columns:
                corrected_display.insert(
                    corrected_display.columns.get_loc("_exam_"),
                    "Phone", test_df[t_phone],
                )

            # Replace unmatched placeholder rolls with empty string for display/export
            corrected_display["_corr_roll_"] = corrected_display["_corr_roll_"].apply(
                lambda x: "" if str(x).startswith("UNMATCHED_") else x
            )

            corrected_display.rename(columns={
                t_name:          "Name",
                "_corr_roll_":   "Corrected Roll",
                "_exam_":        "Exam",
                "_marks_":       "Marks",
                "_reg_subgrp_":  "Sub Group",
                "_reg_contact_": "Contact",
                "_match_":       "Match Method",
            }, inplace=True)

            result.corrected_df = corrected_display

            # ═══════════════════════════════════════
            # STEP 12: CORRECTIONS LOG (changed rolls only)
            # ═══════════════════════════════════════
            if t_roll and t_roll in test_df.columns:
                changed_mask = (
                    (test_df[t_roll].apply(clean_roll_number) != test_df["_corr_roll_"].apply(clean_roll_number))
                    & (test_df["_match_"] != "unmatched")
                )
                changed = test_df[changed_mask]
                if not changed.empty:
                    log_df = changed[[t_name, t_roll,
                                      "_corr_roll_", "_match_"]].copy()
                    log_df.rename(columns={
                        t_name: "Name",
                        t_roll: "Original Roll",
                        "_corr_roll_": "Corrected Roll",
                        "_match_": "Method",
                    }, inplace=True)
                    result.corrections_log = log_df

            # ═══════════════════════════════════════
            # STEP 13: UNMATCHED RECORDS
            # ═══════════════════════════════════════
            unmatched = test_df[test_df["_match_"] == "unmatched"]
            if not unmatched.empty:
                u_cols = [c for c in [t_name, t_roll, t_phone, "_exam_", "_marks_"]
                          if c and c in unmatched.columns]
                u_df = unmatched[u_cols].copy()
                rename_map = {t_name: "Name",
                              "_exam_": "Exam", "_marks_": "Marks"}
                if t_roll:
                    rename_map[t_roll] = "Roll"
                if t_phone:
                    rename_map[t_phone] = "Phone"
                u_df.rename(columns=rename_map, inplace=True)
                result.unmatched_df = u_df

            # ═══════════════════════════════════════
            # DONE
            # ═══════════════════════════════════════
            result.success = True
            result.stats = stats
            self._report("Processing complete!", 1.0)

        except Exception as e:
            result.error = f"{type(e).__name__}: {e}"
            result.stats = stats
            logger.exception("Processing failed")

        return result
