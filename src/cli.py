"""
=============================================================
  cli.py — Command-Line Interface
=============================================================
"""

import sys
import argparse
import logging

from core import ExamProcessor, safe_export


def setup_logging(verbose=False):
    logging.basicConfig(
        level=logging.DEBUG if verbose else logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%H:%M:%S",
        handlers=[logging.StreamHandler(sys.stdout)],
    )


def progress(msg, pct):
    bar = "#" * int(35 * pct) + "-" * (35 - int(35 * pct))
    sys.stdout.write(f"\r  [{bar}] {pct*100:5.1f}%  {msg:<55}")
    sys.stdout.flush()
    if pct >= 1.0:
        sys.stdout.write("\n\n")


def main():
    p = argparse.ArgumentParser(
        description="Exam Results Corrector & Analyzer")
    p.add_argument("test_file")
    p.add_argument("register_file")
    p.add_argument("-o", "--output", default="corrected_results_analysis.xlsx")
    p.add_argument("--sheets", nargs="+")
    p.add_argument("--pass-marks", type=float, default=None)
    p.add_argument("--fuzzy-threshold", type=int, default=85)
    p.add_argument("--no-fuzzy", action="store_true")
    p.add_argument("--test-roll-col")
    p.add_argument("--test-name-col")
    p.add_argument("--test-phone-col")
    p.add_argument("--test-marks-col")
    p.add_argument("--test-exam-col")
    p.add_argument("--reg-roll-col")
    p.add_argument("--reg-name-col")
    p.add_argument("--reg-phone-col")
    p.add_argument("--reg-contact-col")
    p.add_argument("--reg-subgroup-col")
    p.add_argument("-v", "--verbose", action="store_true")
    args = p.parse_args()

    setup_logging(args.verbose)

    print("\n  EXAM RESULTS CORRECTOR & ANALYZER")
    print("  " + "=" * 50)

    tc = {}
    for k in ["roll", "name", "phone", "marks", "exam"]:
        v = getattr(args, f"test_{k}_col", None)
        if v:
            tc[k] = v

    rc = {}
    for k, attr in [
        ("roll", "reg_roll_col"), ("name", "reg_name_col"),
        ("phone", "reg_phone_col"), ("subgroup", "reg_subgroup_col"),
        ("contact", "reg_contact_col"),
    ]:
        v = getattr(args, attr, None)
        if v:
            rc[k] = v

    proc = ExamProcessor(
        test_file=args.test_file,
        register_file=args.register_file,
        test_sheets=args.sheets,
        test_columns=tc,
        register_columns=rc,
        fuzzy_threshold=101 if args.no_fuzzy else args.fuzzy_threshold,
        pass_marks=args.pass_marks,
        progress_callback=progress,
    )

    print(f"  Test     : {args.test_file}")
    print(f"  Register : {args.register_file}")
    print(f"  Output   : {args.output}")
    if args.pass_marks:
        print(f"  Pass     : {args.pass_marks} per exam")
    else:
        print(f"  Pass     : auto (40% of max per exam)")
    print()

    result = proc.process()

    # Stats
    s = result.stats
    print("=" * 55)
    print("  STATS")
    print("=" * 55)
    for k, v in s.items():
        print(f"  {k:20s} : {v}")
    print("=" * 55)

    if not result.success:
        print(f"\n  FAILED: {result.error}\n")
        return 1

    # Summary
    if result.summary_df is not None and not result.summary_df.empty:
        print("\n  STUDENTS WHO ATTENDED ALL EXAMS:")
        print("  " + "-" * 70)
        print(result.summary_df.to_string(index=False))
        print(f"\n  Total: {len(result.summary_df)} students")
    else:
        print("\n  No students attended ALL exams.")

    # Export
    sheets = {}
    if result.summary_df is not None and not result.summary_df.empty:
        sheets["All 4 Exams Summary"] = result.summary_df
    if result.partial_df is not None and not result.partial_df.empty:
        sheets["Partial Attendance"] = result.partial_df
    if result.corrected_df is not None:
        sheets["Corrected Results"] = result.corrected_df
    if result.corrections_log is not None:
        sheets["Corrections Log"] = result.corrections_log
    if result.unmatched_df is not None:
        sheets["Unmatched"] = result.unmatched_df

    ok, msg = safe_export(sheets, args.output)

    if ok:
        print(f"\n  Saved: {msg}\n")
    else:
        print(f"\n  Export failed: {msg}\n")
        return 1

    return 0


if __name__ == "__main__":
    sys.exit(main())
