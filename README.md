# PANAVERSITY PO-101 — Lecture 7 Tasks Overview

**Author:** Muhammad Saad Ahmed  
**Compiled on:** 2026-07-07  
**Course:** PO-101  
**Task Set:** Lecture 7 (4 projects)

**AI Tools Used:** Claude Code (Anthropic) — used for code generation, debugging, file organization, report generation, and documentation across all four tasks.

---

## Executive Summary

Four Python automation projects that ingest messy or structured data (Excel, Word, files) and produce polished, auditable reports (HTML + Excel):

1. **Wallet Analytics** — scans bank-style transaction logs for duplicate charges and visualizes financial leakage
2. **Grade Calculator** — projects and evaluates student grades against a multi-rule policy with grade-replacement logic
3. **Payment Reconciliation** — cross-references a manual ledger against digital payment records using name-abbreviation mapping
4. **Downloads Organizer** — safely reorganizes a cluttered download folder into categories, detecting duplicates via MD5 hashing

---

## Task 1 — Wallet Expense Analytics

**Folder:** `Lecture-7 Task-1/`

Automated expense auditing tool that detects duplicate charges in Excel transaction data and generates an interactive financial dashboard.

**How it works:**
- Reads `Wallet.xlsx` (columns: Date, Description, Amount)
- Identifies duplicate transactions (same date, description, and amount)
- Calculates **financial leakage** from duplicate charges
- Generates a standalone HTML dashboard with Chart.js + Tailwind CSS showing:
  - KPI cards (Raw Expenses, Clean Spend, Leakage)
  - Month-over-month spending trends (bar chart)
  - Category breakdown (doughnut chart)
  - Duplicate flag table & cleaned transaction ledger

**Sample result:** Found **$175 in duplicate charges** across 3 transactions (mobile bill, gas station, coffee meeting). Each flagged with an actionable dispute recommendation.

**Tech:** Python (pandas, numpy, openpyxl) → HTML + Chart.js + Tailwind.

---

## Task 2 — Grade Calculator

**Folder:** `Lecture-7 Task-2/`

A grade calculation and projection system that reads student scores from Excel, applies a configurable grading policy with special rules, and generates formatted reports.

**How it works:**
- Reads `grading_policy_and_calculations - New.xlsx` (policy definitions) and `students_grades.xlsx` (scores)
- Two modes:
  - **Before Final** — projects the exact score needed on the final exam to reach the target grade
  - **After Final** — confirms whether the target was achieved with the difference
- Special rules supported:
  - **Grade Replacement** — if final > midterm, final replaces midterm (combined 50% weight)
  - **Drop if Assignment < 80** — student automatically fails if any assignment below 80
  - Drop-lowest per category
- Generates dual output: styled `.xlsx` and color-coded `.html` report

**Policy breakdown:** Assignments 30% (3 items), Quizzes 20% (2 items), Midterm 20%, Final 30%.

**Tech:** Python (pandas, numpy, openpyxl) → Excel + HTML report.

---

## Task 3 — Payment Reconciliation Engine

**Folder:** `Lecture-7 Task-3/`

Cross-references a hand-counted ledger against messy digital payment records, using a name-abbreviation mapping from a RulesBook, then produces a full reconciliation report.

**How it works:**
- Reads two Excel files: `01_Hand_Counted_Ledger.xlsx` (manual records) and `02_Messy_Digital_Payments.xlsx` (bank/transaction exports)
- Loads name mappings from `RulesBook.docx` (e.g., initials "F. K" → "Fatima Khan")
- Reconciliation logic:
  - Matches ledger persons to digital transactions by mapped name
  - Flags **1-to-many** relationships (extra digital = double payments)
  - Reports ledger-only entries (missing from digital), unnamed digital transactions, and still-missing persons
- Generates a 6-sheet Excel report + a comprehensive HTML report:

| Sheet | Content |
|-------|---------|
| Summary | High-level KPIs (counts, amounts, shortfalls) |
| Matched Entries | Person-to-person matches with status |
| Missing from Digital | Ledger entries with no digital counterpart |
| Unnamed Digital Txns | Transactions with unmapped senders |
| Extra Digital Txns | Double/duplicate payments |
| Full Cross-Reference | Every transaction vs ledger — master view |

**Tech:** Python (openpyxl, python-docx) → Excel + HTML report.

---

## Task 4 — Downloads Folder Organizer

**Folder:** `Lecture-7 Task-4/`

Zero-risk download-folder organizer that preserves the original, creates an organized copy, detects duplicates, and produces a comprehensive report.

**How it works:**
- Copies `Downloads_Copy/` → `Downloads_Copy_Organized/` (original is never touched)
- Scans all 39 files, computes MD5 hashes and metadata
- Two-tier duplicate detection:
  - **Same-filename duplicates** (5 groups, 15 files)
  - **Same-content duplicates** (6 groups, 18 files, ~207 KB wasted)
- Categorizes files into: `Images/`, `Old/`, `Archives/`, `SFA Sales/`, `Spreadsheets/`, `Documents/`, `Executables/`
- Keeps `AI_Workforce_FaaS_Documentation_Pack/` in place
- Prints detailed summary: duplication stats, category breakdown, space analysis, organization results

**Key findings:** 46% duplication rate (18/39 files are duplicates). SFA Sales data across 3 date folders is entirely identical. ZIP archives are content-duplicates despite different filenames.

**Tech:** Pure Python 3 (stdlib only — os, shutil, hashlib, pathlib, collections). No external dependencies.

---

## Summary Table

| # | Task | Input | Output | Key Feature |
|---|------|-------|--------|-------------|
| 1 | Wallet Analytics | 1 Excel | HTML dashboard | Duplicate charge detection + Chart.js visuals |
| 2 | Grade Calculator | 2 Excel files | Excel + HTML report | Before/after final projection with grade replacement |
| 3 | Payment Reconciliation | 2 Excel + 1 Word | Excel + HTML report | Cross-reference ledger vs digital with name mapping |
| 4 | Folder Organizer | 39 files (messy) | Organized copy + report | Zero-data-loss duplicate detection + categorization |

All four tasks follow a consistent pattern: **read data → process with Python → generate rich reports** (HTML and/or Excel), with an emphasis on automation, auditability, and professional output.
