# Plan: Organize Downloads_Copy (Preserve Original, Work on Copy, With Duplicate Reporting)

**Original folder (KEEP UNTOUCHED):** `D:\hackthaon\PANAVERSITY\PO-101\Task-7\Lecture-7 Task-4\Downloads_Copy`
**Working copy (organize here):** `D:\hackthaon\PANAVERSITY\PO-101\Task-7\Lecture-7 Task-4\Downloads_Copy_Organized`

---

## Context

Current `Downloads_Copy/` has **39 files** in this structure:

```
Downloads_Copy/
├── (root level — 17 files)
│   ├── 6 PNG images (ChatGPT Image ...)
│   ├── 2 PDFs (AMIR ALI and Amir Ali Experience Letter)
│   ├── 3 ZIPs (Sfa Sale 04/05/06-July-26.zip)
│   ├── 4 XLSX (WHT, WHT (1), PMI Pay orders, HR_Salary_Jun-26)
│   ├── 2 DOCX (Master Template, Blueprint)
│   └── Antigravity-x64.exe
├── AI_Workforce_FaaS_Documentation_Pack/   (6 docx files)
├── Sfa Sale 04-July-26/                    (5 xlsx files)
├── Sfa Sale 05-July-26/                    (5 xlsx files)
├── Sfa Sale 06-July-26/                    (5 xlsx files)
└── New/                                    (EMPTY — skip it)
```

**We make a full copy to `Downloads_Copy_Organized/` and organize only there.**
**Original `Downloads_Copy/` is NEVER touched.**

---

## Step 1 — Copy Original → Working Folder

- `shutil.copytree("Downloads_Copy", "Downloads_Copy_Organized")` — recursive copy with all 39 files and subdirectories
- All subsequent operations happen **only inside** `Downloads_Copy_Organized/`
- Empty folders (like `New/`) are copied as-is and left alone

---

## Step 2 — Duplicate Detection (Reported, Nothing Deleted)

### Same Filename Duplicates (5 groups, 15 files involved)

| Filename | Copies | Paths | Size | Same Content? |
|----------|--------|-------|------|---------------|
| `JHR SALE.xlsx` | 3 | 04/05/06 subfolders | 11,525 b each | ✅ YES — true duplicates |
| `MOD SALE.xlsx` | 3 | 04/05/06 subfolders | 11,007 b each | ✅ YES — true duplicates |
| `NAZ SALE.xlsx` | 3 | 04/05/06 subfolders | 11,869 b each | ✅ YES — true duplicates |
| `NKR SALE.xlsx` | 3 | 04/05/06 subfolders | 11,990 b each | ✅ YES — true duplicates |
| `ORG SALE.xlsx` | 3 | 04/05/06 subfolders | 11,465 b each | ✅ YES — true duplicates |

### Same Content Duplicates (any filename — 6 groups, 18 files involved)

| Group | Files | Size | Notes |
|-------|-------|------|-------|
| 1 | 04/05/06 `MOD SALE.xlsx` | 11,007 b | Same name + same content |
| 2 | 04/05/06 `ORG SALE.xlsx` | 11,465 b | Same name + same content |
| 3 | 04/05/06 `JHR SALE.xlsx` | 11,525 b | Same name + same content |
| 4 | 04/05/06 `NKR SALE.xlsx` | 11,990 b | Same name + same content |
| 5 | 04/05/06 `NAZ SALE.xlsx` | 11,869 b | Same name + same content |
| 6 | 04/05/06 `Sfa Sale ...July-26.zip` | 45,699 b | Content dupes (different filenames) |

---

## Step 3 — Organize Files by Category (on the COPY, MOVE operations)

New folders created inside `Downloads_Copy_Organized`:

| New Folder | Move These Into It |
|------------|-------------------|
| **Images/** | 6 ChatGPT PNG files |
| **Old/** | 2 PDF files (42 days old) |
| **Archives/** | 3 ZIP files (Sfa Sale 04/05/06-July-26.zip) |
| **SFA Sales/** | 3 subdirectories: `Sfa Sale 04-July-26/`, `Sfa Sale 05-July-26/`, `Sfa Sale 06-July-26/` (each with 5 xlsx) |
| **Spreadsheets/** | 4 root-level XLSX: WHT.xlsx, WHT (1).xlsx, PMI Pay orders.xlsx, HR_Salary_Jun-26.xlsx |
| **Documents/** | 2 root-level DOCX: Master Template, Product Blueprint |
| **Executables/** | 1 EXE: Antigravity-x64.exe |

Left in place (unchanged):
- `AI_Workforce_FaaS_Documentation_Pack/` (6 docx files)
- `New/` (empty — ignored)

---

## Step 4 — Final Target Structure

```
Downloads_Copy_Organized/
├── Images/                        ← 6 PNG files (10.19 MB)
├── Old/                           ← 2 old PDFs (0.84 MB)
├── Archives/                      ← 3 ZIPs (0.13 MB)
├── SFA Sales/                     ← 3 subdirs, 15 XLSX (177 KB)
│   ├── Sfa Sale 04-July-26/       (5 xlsx)
│   ├── Sfa Sale 05-July-26/       (5 xlsx)
│   └── Sfa Sale 06-July-26/       (5 xlsx)
├── Spreadsheets/                  ← 4 XLSX (7.27 MB)
├── Documents/                     ← 2 DOCX (73 KB)
├── Executables/                   ← 1 EXE (7.94 MB)
├── AI_Workforce_FaaS_Documentation_Pack/   ← 6 DOCX (0.22 MB)
└── New/                           ← empty (kept as-is)
```

---

## Step 5 — Complete Counting Summary (Printed)

Script prints this at the end:

```
============================================================
ORGANIZATION & DUPLICATE REPORT
============================================================

DUPLICATE FILES SUMMARY
  Same-filename duplicate groups:           5
  Files sharing a filename with another:    15
  Same-content duplicate groups:            6
  Files sharing content with another:       18
  Space used by duplicates:                 284,304 bytes
  Unique files if deduplicated:             26
  (Note: No files were deleted — reported for your info)

CATEGORY SUMMARY
  Images:              6 files | 10.19 MB
  PDFs (Old):          2 files |  0.84 MB
  Archives:            3 files |  0.13 MB
  SFA Sales:          15 files |  0.17 MB
  Spreadsheets:        4 files |  7.27 MB
  Documents:           2 files |  0.07 MB
  Executables:         1 file  |  7.94 MB
  Documentation:       6 files |  0.22 MB
 ─────────────────────────────────────────────
  TOTAL:              39 files | 26.83 MB

ORGANIZATION RESULT
  Moved to Images/:        6 items
  Moved to Old/:           2 items
  Moved to Archives/:      3 items
  Moved to SFA Sales/:     3 folders (15 files)
  Moved to Spreadsheets/:  4 items
  Moved to Documents/:     2 items
  Moved to Executables/:   1 item
  Kept in place:           1 folder (6 files)
                           + 1 empty folder (New/)

ORIGINAL FOLDER STATUS:  UNTOUCHED ✅
```

---

## Verification

After the script:
1. **Run `diff -r` or confirm original `Downloads_Copy/` has all 39 files intact**
2. List `Downloads_Copy_Organized/` — all 7 new category folders exist
3. Count files in each category folder — matches the summary above
4. Confirm `New/` folder exists but is empty (copied as-is)
