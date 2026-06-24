# Exam Results Corrector & Analyzer

A premium, high-performance desktop and command-line application to correct, align, deduplicate, and analyze student exam marks against a master enrollment register. 

The application automatically resolves roll numbers (using phone numbers, exact names, and token-based fuzzy name matching), calculates passing thresholds, ranks top performers, and flags attendance issues.

---

## Key Features

- **Automated Roll Number Correction**: Cross-references test result files against a registration database.
  - Matches records using a fallback priority: **Phone number** ➔ **Roll number** ➔ **Exact Name** ➔ **Fuzzy Name**.
  - Employs token-sorting fuzzy string matching (`thefuzz`) to reconcile minor spelling discrepancies.
- **Robust Deduplication**: Keeps only the highest scored mark per student, per exam if multiple entries exist.
- **Attendance & Progress Analytics**:
  - Automatically identifies students who completed all exams.
  - Generates a **Partial Attendance** sheet to highlight students with incomplete attempts.
- **Dynamic Pass/Fail Calculations**: Computes thresholds automatically (defaults to 40% of the maximum score per exam) or accepts user-defined criteria.
- **Detailed Audit Trail**:
  - Generates a **Corrections Log** of all modified roll numbers.
  - Separates **Unmatched Records** (records not present in the master register) so they are preserved and never lost.
- **Dual Interface**: Launch either a beautifully styled dark-theme GUI (Tkinter) or run via a feature-rich CLI script.
- **Multi-Sheet Support**: Process multi-sheet Excel workbooks seamlessly (each sheet is treated as a distinct exam).
- **Lock-Resistant Exporting**: Safe file writing with temporary buffering to prevent errors when files are locked (e.g. open in Microsoft Excel).

---

## Installation & Setup

1. **Clone or copy** the workspace directory to your local environment.
2. Install the required libraries using `pip`:
   ```bash
   pip install -r requirements.txt
   ```

*Required Dependencies (`requirements.txt`):*
- `pandas` (>= 2.0.0) — High-performance data manipulation.
- `openpyxl` (>= 3.1.0) — Modern Excel file handling.
- `thefuzz` (>= 0.20.0) — Fuzzy name matching logic.
- `python-Levenshtein` (>= 0.21.0) — Fast C-implementation for fuzzy distance checks.

---

## Quick Start

### 1. Graphical User Interface (GUI)
To launch the dark-themed desktop utility:
```bash
python main.py
```
- Select your **Test Results file** and **Roll Number Register**.
- Configure optional fields like **Fuzzy Threshold**, **Pass Marks**, or **Sheet names**.
- Set **Column Overrides** to map custom header names (e.g., mapping `Student Name` in the test sheet to `Name`).
- Click **Process** and inspect results inside the treeview tables before exporting to Excel.

### 2. Command-Line Interface (CLI)
For scripting and automated batch runs:
```bash
python main.py cli <test_file> <register_file> [options]
```

#### CLI Options
```text
positional arguments:
  test_file             Path to the exam test results file (Excel/CSV)
  register_file         Path to the master registration file (Excel/CSV)

optional arguments:
  -h, --help            show this help message and exit
  -o OUTPUT, --output OUTPUT
                        Path to save the generated analysis workbook (default: corrected_results_analysis.xlsx)
  --sheets SHEETS [SHEETS ...]
                        List of sheets to load (if workbook has multiple exams)
  --pass-marks PASS_MARKS
                        Fixed passing mark threshold (default: auto 40% of max per exam)
  --fuzzy-threshold FUZZY_THRESHOLD
                        Fuzzy string matching confidence score 0-100 (default: 85)
  --no-fuzzy            Disable fuzzy name matching fallback
  --test-roll-col TEST_ROLL_COL
                        Override name of Roll column in test sheet
  --test-name-col TEST_NAME_COL
                        Override name of Name column in test sheet
  --test-phone-col TEST_PHONE_COL
                        Override name of Phone column in test sheet
  --test-marks-col TEST_MARKS_COL
                        Override name of Marks column in test sheet
  --test-exam-col TEST_EXAM_COL
                        Override name of Exam column in test sheet
  --reg-roll-col REG_ROLL_COL
                        Override name of Roll column in register
  --reg-name-col REG_NAME_COL
                        Override name of Name column in register
  --reg-phone-col REG_PHONE_COL
                        Override name of Phone column in register
  --reg-subgroup-col REG_SUBGROUP_COL
                        Override name of Sub Group (section/branch) column in register
  --reg-contact-col REG_CONTACT_COL
                        Override name of Contact column in register
  -v, --verbose         Enable verbose log output
```

*Example CLI Command:*
```bash
python main.py cli test_data.xlsx student_register.xlsx -o results_output.xlsx --pass-marks 40
```

---

## Output Excel Structure

The final output workbook is exported with 5 designated sheets:

| Sheet Name | Description | Columns Included |
| :--- | :--- | :--- |
| **All Exams Summary** | Summary of students who attended all exams, ranked by total score. | Name, Roll Number, Sub Group, Contact, Tests Attended, Tests Passed, Total Score, Rank |
| **Partial Attendance** | Registered students who missed one or more exams. | Name, Roll Number, Sub Group, Contact, Tests Attended, Tests Passed, Total Score |
| **Corrected Results** | Detailed flat table mapping every test record to its resolved details. | Name, Original Roll, Corrected Roll, Phone, Exam, Marks, Sub Group, Contact, Match Method |
| **Corrections Log** | Audit trail listing roll numbers corrected during matching. | Name, Original Roll, Corrected Roll, Method |
| **Unmatched** | Original test records that did not match any student in the register. | Name, Roll, Phone, Exam, Marks |
