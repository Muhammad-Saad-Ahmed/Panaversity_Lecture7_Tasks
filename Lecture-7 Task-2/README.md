# Grade Calculator

A Python-based grade calculation system that reads student scores from Excel, applies a flexible grading policy, and generates formatted reports.

## Features

- **📊 Before Final mode** — shows each student the exact score needed on the final exam to reach their target grade
- **✅ After Final mode** — shows whether the target was achieved and by how many points above/below
- **🔄 Grade Replacement Rule** — if final exam score > midterm, the final automatically replaces the midterm in the weighted calculation
- **📋 Special Rules** — supports drop-lowest and conditional rules (e.g., "Drop if any assignment < 80")
- **📑 Dual Reports** — generates both formatted `.xlsx` (Excel) and styled `.html` output
- **📈 Color-coded Status** — "Achieved" in green, "Missed" in red, "Need" / "Impossible" in amber

## Prerequisites

- **Python 3.10+**
- Required libraries:

| Package | Version |
|---------|---------|
| `pandas` | ≥ 2.0 |
| `numpy` | ≥ 1.24 |
| `openpyxl` | ≥ 3.1 |

## Setup

```bash
# Install dependencies
pip install pandas numpy openpyxl

# Verify installation
python -c "import pandas, numpy, openpyxl; print('All good!')"
```

## Usage

```bash
python app.py
```

The script reads two Excel files from the project directory and generates two report files.

### Input Files

| File | Sheet | Description |
|------|-------|-------------|
| `grading_policy_and_calculations - New.xlsx` | Grading Policy | Category weights, items count, special rules |
| `students_grades.xlsx` | Student Grades | Per-student scores and target grades |

### Output Files

| File | Description |
|------|-------------|
| `grade_report.xlsx` | Excel report with headers, policy summary, color-coded status |
| `grade_report.html` | Styled HTML report with CSS formatting |

## Grading Policy

| Category | Weight | Items | Rule |
|----------|--------|-------|------|
| Assignments | 30% | 3 | Drop student if any assignment < 80 |
| Quizzes | 20% | 2 | — |
| Midterm Exam | 20% | 1 | Replaceable by Final (if final > midterm) |
| Final Exam | 30% | 1 | Grade replacement applies |

### Grading Scale

| Grade | Range |
|-------|-------|
| A | 90–100 |
| B | 70–89 |
| C | 55–69 |
| D | 50–54 |
| F | Below 50 |

### Grade Replacement Rule

If the final exam score is higher than the midterm score, the final exam **replaces** the midterm in the weighted calculation. This means a strong final exam performance makes the midterm result irrelevant.

**Effect on weight when replacement occurs:**
- Without replacement: Midterm = 20%, Final = 30% (separate)
- With replacement: Final = **50%** (covers both midterm and final weight)

This is correctly factored into the "before final" projection to prevent impossible suggestions.

## Student Data Example

| Student ID | Name | A1 | A2 | A3 | Q1 | Q2 | Midterm | Final | Target |
|-----------|------|:--:|:--:|:--:|:--:|:--:|:-------:|:-----:|:------:|
| S001 | Ahmed Ali | 85 | 92 | 81 | 75 | 82 | 82 | — | A |
| S002 | Fatima Khan | 92 | 88 | 95 | 88 | 92 | 88 | — | A |
| S003 | Hassan Raza | 85 | 82 | 82 | 70 | 75 | 75 | — | B |
| S004 | Ayesha Malik | 95 | 98 | 92 | 92 | 95 | 94 | — | A |
| S005 | Usman Shah | 88 | 85 | 90 | 82 | 88 | 86 | — | A |

## Sample Output

### Before Final (projection mode)

| Student | Current Score | Grade | Target | Final Needed | Status |
|---------|:------------:|:-----:|:------:|:------------:|:------:|
| Ahmed Ali | 82.71% | B | A | 97.00% | Need 97.00% |
| Fatima Khan | 90.14% | A | A | 89.00% | Need 89.00% |
| Hassan Raza | 77.71% | B | B | 68.67% | Need 68.67% |
| Ayesha Malik | 94.29% | A | A | 80.00% | Need 80.00% |
| Usman Shah | 86.43% | B | A | 93.40% | Need 93.40% |

### After Final (result mode)

| Student | Current Score | Grade | Target | Difference | Status |
|---------|:------------:|:-----:|:------:|:----------:|:------:|
| Ahmed Ali | 91.00% | A | A | +1.00% | ✅ Achieved |
| Fatima Khan | 91.00% | A | A | +1.00% | ✅ Achieved |
| Hassan Raza | 75.70% | B | B | +0.70% | ✅ Achieved |
| Ayesha Malik | 90.60% | A | A | +0.60% | ✅ Achieved |
| Usman Shah | 90.30% | A | A | +0.30% | ✅ Achieved |

## Calculation Logic

```
Weighted Score = (Assignment Avg × 30%)
               + (Quiz Avg × 20%)
               + (Effective Midterm × 20%)    ← replaced by Final if Final > Midterm
               + (Final Exam × 30%)

Letter Grade is determined from the Grading Scale table.
```

When projecting the required final score, the script tests **two cases** and picks the self-consistent one:
1. **Without replacement** — assumes final ≤ midterm, final weight = 30%
2. **With replacement** — assumes final > midterm, final weight = 50%

## File Structure

```
.
├── app.py                                              # Main calculation script
├── grading_policy_and_calculations - New.xlsx          # Grading policy definition
├── students_grades.xlsx                                # Student scores input
├── grade_report.xlsx                                   # Generated Excel report
├── grade_report.html                                   # Generated HTML report
└── README.md                                           # This file
```

## Notes

- If `Final Exam` column has **no value** (empty/NaN) → "before final" mode: shows required score on final
- If `Final Exam` has a **value** → "after final" mode: shows achieved or missed with difference
- Grade replacement is factored into the "before final" projection so the required score is always consistent (no impossible "need 107%" then "achieved with 100")
- If a student has any assignment score below 80, they are automatically dropped (receives grade F)
## Troubleshooting

| Problem | Solution |
|---------|----------|
| `ModuleNotFoundError: No module named 'pandas'` | Run `pip install pandas numpy openpyxl` |
| `FileNotFoundError: Could not find file` | Ensure both `.xlsx` files are in the same directory as `app.py` |
| Inconsistent results across runs | Close the Excel files before running the script |
