# Technical Documentation: Exam Results Corrector & Analyzer

This document provides a comprehensive technical breakdown of the Exam Results Corrector & Analyzer application. It details the architecture, internal data processing pipeline, resolving algorithms, and UI flow.

---

## 1. High-Level Architecture

The application is structured into four main layers:
1. **Entry Layer (`main.py`)**: Routes calls to the GUI or CLI depending on arguments.
2. **Interface Layer (`gui.py` & `cli.py`)**: Provides user inputs and configurations.
3. **Validation Layer (`validators.py`)**: Cleans inputs and detects column mappings.
4. **Core Processing Layer (`core.py`)**: Executes the correction, deduplication, thresholding, and ranking algorithms.

```mermaid
graph TD
    A[main.py Entry] -->|No Args| B(gui.py Tkinter UI)
    A -->|Args Passed| C(cli.py CLI Script)
    B -->|Configuration| D(core.py ExamProcessor)
    C -->|Configuration| D
    D -->|Validates Paths| E[validators.py]
    D -->|Executes Pipeline| F[Excel / CSV Output]
```

---

## 2. Detailed Data Pipeline

The core execution in `ExamProcessor.process()` progresses through 13 sequential phases:

```mermaid
sequenceDiagram
    autonumber
    participant UI as Interface (GUI/CLI)
    participant Core as core.py (ExamProcessor)
    participant Val as validators.py
    participant Disk as Local Storage

    UI->>Core: Trigger processing with settings
    Core->>Val: Check file exists & supported extensions
    Val-->>Core: Paths OK
    Core->>Disk: Load Test File sheets & Registration File
    Disk-->>Core: Return DataFrames
    Core->>Val: Auto-detect/override column headers
    Val-->>Core: Header map
    Core->>Core: Convert marks to numeric & clean string identifiers
    Core->>Core: Build lookup indexes (Phone, Roll, Exact Name)
    Core->>Core: Resolve candidate roll numbers (phone -> roll -> name -> fuzzy)
    Core->>Core: Deduplicate (keep highest mark per candidate per exam)
    Core->>Core: Filter attendees (attend total_exams & exclude unmatched)
    Core->>Core: Calculate passing thresholds (fixed or 40% of max mark)
    Core->>Core: Calculate totals & rank students who completed all exams
    Core->>Core: Construct tables (Summary, Partial, Corrected, Log, Unmatched)
    Core-->>UI: Return ProcessingResult details
```

---

## 3. Core Algorithms & Logic

### A. Column Auto-Detection

The app automatically detects key columns based on predefined aliases (e.g. `roll no.`, `student id`, `reg number` for roll number).
```python
# From validators.py
ROLL_ALIASES = ["roll", "roll no", "roll number", "roll_no", "roll_no.", "rollnum", "roll no.", "id", "student id", ...]
```
The algorithm iterates through aliases in priority order and performs exact lower-case match first. If no exact matches are found, it performs substring checks (e.g. matching `roll_no_2026` containing `roll`).

---

### B. Roll Number Resolving Pipeline

For each row in the test results DataFrame, the algorithm tries to map it to a registered student. It uses the following priority tree:

```mermaid
graph TD
    A[Test Record] --> B{Cleaned Phone exists & in Register Phone index?}
    B -->|Yes| C[Match Method: phone]
    B -->|No| D{Cleaned Roll exists & in Register Roll index?}
    D -->|Yes| E[Match Method: roll]
    D -->|No| F{Cleaned Name exists & in Register Name index?}
    F -->|Yes| G[Match Method: name_exact]
    F -->|No| H{Cleaned Name fuzzy score >= Threshold?}
    H -->|Yes| I[Match Method: name_fuzzy]
    H -->|No| J[Match Method: unmatched]
```

- **Fuzzy Name Matching**: Token sort ratio is utilized from the `thefuzz` library:
  $$\text{Score} = \text{fuzz.token\_sort\_ratio}(\text{test\_name\_clean}, \text{register\_name\_clean})$$
  This normalizes word order differences (e.g. matching "Smith John" to "John Smith").

---

### C. Unmatched Record Isolation & Deduplication Strategy

To prevent data loss:
1. Matched records are grouped by their corrected register roll number.
2. Unmatched records are assigned a unique surrogate roll number:
   - If they have a name/phone: `UNMATCHED_{clean_name}_{clean_phone}`
   - If empty: `UNMATCHED_row_{row_index}`
3. When `drop_duplicates(subset=["_corr_roll_", "_exam_"], keep="first")` runs, it:
   - Keeps the highest mark for a matched student.
   - Preserves all distinct unmatched candidates, rather than deleting them.
4. The surrogate keys are replaced with empty strings `""` during the final export.

---

### D. Grade Boundary (Pass Threshold) Determination

If no fixed threshold is specified, the application calculates thresholds dynamically:
$$T_{\text{exam}} = M_{\text{exam}} \times 0.40$$
Where $M_{\text{exam}}$ is the maximum score recorded for that specific exam. If the candidate's score is $\ge T_{\text{exam}}$, it counts as a **Passed Test**.

---

## 4. UI Design & Themes

The Tkinter Graphical Interface implements a tailored dark-mode palette designed for visually premium desktop operation:

- **Primary Background (`bg`)**: `#1a1a2e` (Deep Blue-Gray)
- **Secondary Background (`bg2`)**: `#16213e` (Navy-Indigo Accent)
- **Interactive Component Accent (`accent`)**: `#e94560` (Vibrant Crimson)
- **Text Elements (`fg`)**: `#ecf0f1` (Soft White)

The interface uses standard grid spacing and dynamic Treeview loaders to support scrolling of thousands of records without interface freezing, offloading the calculation work to a background worker thread.
