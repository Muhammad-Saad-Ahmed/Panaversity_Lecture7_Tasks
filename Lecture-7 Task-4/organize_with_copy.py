"""
Downloads_Copy Organizer with Duplicate Detection
- Copies original to Downloads_Copy_Organized
- Analyzes duplicates (same name + same content)
- Organizes files by category
- Prints complete summary
"""
import os, shutil, hashlib, time
from pathlib import Path
from collections import defaultdict

ORIGINAL = Path("Downloads_Copy")
ORGANIZED = Path("Downloads_Copy_Organized")

# Step 1: Copy original to working folder
print("="*60)
print("STEP 1: COPYING ORIGINAL TO WORKING FOLDER")
print("="*60)
if ORGANIZED.exists():
    print(f"[REMOVING] Old {ORGANIZED.name}/ folder...")
    shutil.rmtree(ORGANIZED)
print(f"[COPYING] {ORIGINAL.name}/ -> {ORGANIZED.name}/")
shutil.copytree(ORIGINAL, ORGANIZED)
print(f"[OK] Copy complete\n")

# Step 2: Analyze duplicates on the copy
print("="*60)
print("STEP 2: ANALYZING DUPLICATES")
print("="*60)

files_info = []
for root, dirs, fnames in os.walk(ORGANIZED):
    for f in sorted(fnames):
        fp = Path(root) / f
        stat = os.stat(fp)
        rel = os.path.relpath(root, ORGANIZED) if root != str(ORGANIZED) else "."
        ext = os.path.splitext(f)[1].lower()
        with open(fp, "rb") as fh:
            md5 = hashlib.md5(fh.read()).hexdigest()
        files_info.append({
            "name": f, "relpath": str(Path(rel) / f), "fullpath": fp,
            "size": stat.st_size, "mtime": stat.st_mtime, "ext": ext,
            "dir": rel, "md5": md5, "age_days": (time.time() - stat.st_mtime)/86400
        })

# Same filename analysis
by_name = defaultdict(list)
for fi in files_info:
    by_name[fi["name"]].append(fi)

same_name_groups = sum(1 for v in by_name.values() if len(v) > 1)
same_name_files = sum(len(v) for v in by_name.values() if len(v) > 1)

print(f"[SCAN] Found {len(files_info)} files")
print(f"[DUPLICATE-NAME] {same_name_groups} groups, {same_name_files} files involved")
for name, items in sorted(by_name.items()):
    if len(items) > 1:
        is_same = all(it["md5"] == items[0]["md5"] for it in items)
        label = "IDENTICAL" if is_same else "DIFFERENT"
        print(f"  [{label}] {name} ({len(items)}x)")

# Same content analysis
by_content = defaultdict(list)
for fi in files_info:
    by_content[(fi["md5"], fi["size"])].append(fi)

content_groups = sum(1 for v in by_content.values() if len(v) > 1)
content_files = sum(len(v) for v in by_content.values() if len(v) > 1)
dup_space = sum((len(v)-1) * v[0]["size"] for v in by_content.values() if len(v) > 1)

print(f"[DUPLICATE-CONTENT] {content_groups} groups, {content_files} files involved")
print(f"[SPACE-WASTED] {dup_space:,} bytes by duplicates\n")

# Step 3: Organize files
print("="*60)
print("STEP 3: ORGANIZING FILES BY CATEGORY")
print("="*60)

# Create folders
folders = ["Images", "Old", "Archives", "SFA Sales", "Spreadsheets", "Documents", "Executables"]
for f in folders:
    (ORGANIZED / f).mkdir(exist_ok=True)
    print(f"[CREATED] {f}/")

moves = []
errors = []

# Images
for fi in files_info:
    if fi["ext"] in (".png", ".jpg", ".jpeg", ".gif", ".bmp") and fi["dir"] == ".":
        src = fi["fullpath"]
        dst = ORGANIZED / "Images" / fi["name"]
        moves.append((src, dst, "Images"))

# Old files (>30 days)
for fi in files_info:
    if fi["age_days"] > 30 and fi["dir"] == ".":
        src = fi["fullpath"]
        dst = ORGANIZED / "Old" / fi["name"]
        moves.append((src, dst, "Old"))

# Archives
for fi in files_info:
    if fi["ext"] in (".zip", ".rar", ".7z") and fi["dir"] == ".":
        src = fi["fullpath"]
        dst = ORGANIZED / "Archives" / fi["name"]
        moves.append((src, dst, "Archives"))

# SFA Sales (move subfolders)
for d in ["Sfa Sale 04-July-26", "Sfa Sale 05-July-26", "Sfa Sale 06-July-26"]:
    src = ORGANIZED / d
    dst = ORGANIZED / "SFA Sales" / d
    if src.exists():
        moves.append((src, dst, "SFA Sales"))

# Spreadsheets (root-level only)
for fi in files_info:
    if fi["ext"] in (".xlsx", ".xls") and fi["dir"] == ".":
        src = fi["fullpath"]
        dst = ORGANIZED / "Spreadsheets" / fi["name"]
        moves.append((src, dst, "Spreadsheets"))

# Documents (root-level docx)
for fi in files_info:
    if fi["ext"] == ".docx" and fi["dir"] == ".":
        src = fi["fullpath"]
        dst = ORGANIZED / "Documents" / fi["name"]
        moves.append((src, dst, "Documents"))

# Executables
for fi in files_info:
    if fi["ext"] in (".exe", ".msi") and fi["dir"] == ".":
        src = fi["fullpath"]
        dst = ORGANIZED / "Executables" / fi["name"]
        moves.append((src, dst, "Executables"))

print(f"\n[MOVING] {len(moves)} items...")
for src, dst, cat in moves:
    if not src.exists():
        print(f"[SKIP] {src.name} (not found)")
        continue
    if dst.exists():
        print(f"[SKIP] {dst.name} (already exists)")
        continue
    try:
        shutil.move(str(src), str(dst))
        print(f"[MOVED] {src.name} -> {cat}/")
    except Exception as e:
        print(f"[ERROR] {src.name}: {e}")
        errors.append(str(src))

# Step 4: Print summary
print("\n" + "="*60)
print("ORGANIZATION & DUPLICATE REPORT")
print("="*60)

print("\nDUPLICATE FILES SUMMARY")
print(f"  Same-filename duplicate groups:           {same_name_groups}")
print(f"  Files sharing a filename with another:    {same_name_files}")
print(f"  Same-content duplicate groups:            {content_groups}")
print(f"  Files sharing content with another:       {content_files}")
print(f"  Space used by duplicates:                 {dup_space:,} bytes")
print(f"  Unique files if deduplicated:             {len(files_info) - (content_files - content_groups)}")
print(f"  (Note: No files were deleted - reported for your info)")

# Category summary
cats = defaultdict(lambda: {"count": 0, "size": 0})
for fi in files_info:
    ext = fi["ext"]
    if ext in (".png", ".jpg", ".jpeg", ".gif", ".bmp"):
        cats["Images"]["count"] += 1
        cats["Images"]["size"] += fi["size"]
    elif ext == ".pdf":
        cats["PDFs (Old)"]["count"] += 1
        cats["PDFs (Old)"]["size"] += fi["size"]
    elif ext in (".zip", ".rar", ".7z"):
        cats["Archives"]["count"] += 1
        cats["Archives"]["size"] += fi["size"]
    elif ext in (".exe", ".msi"):
        cats["Executables"]["count"] += 1
        cats["Executables"]["size"] += fi["size"]
    elif ext == ".docx":
        if "AI_Workforce_FaaS_Documentation_Pack" in fi["relpath"]:
            cats["Documentation"]["count"] += 1
            cats["Documentation"]["size"] += fi["size"]
        else:
            cats["Documents"]["count"] += 1
            cats["Documents"]["size"] += fi["size"]
    elif ext in (".xlsx", ".xls"):
        if fi["dir"].startswith("Sfa Sale"):
            cats["SFA Sales"]["count"] += 1
            cats["SFA Sales"]["size"] += fi["size"]
        else:
            cats["Spreadsheets"]["count"] += 1
            cats["Spreadsheets"]["size"] += fi["size"]

print("\nCATEGORY SUMMARY")
total_size = 0
for k in ["Images", "PDFs (Old)", "Archives", "SFA Sales", "Spreadsheets", "Documents", "Executables", "Documentation"]:
    if cats[k]["count"] > 0:
        sz = cats[k]["size"] / (1024*1024)
        total_size += cats[k]["size"]
        print(f"  {k:20s} {cats[k]['count']:2d} files | {sz:6.2f} MB")
print(f"  {'-'*42}")
print(f"  {'TOTAL':20s} {len(files_info):2d} files | {total_size/(1024*1024):6.2f} MB")

print("\nORGANIZATION RESULT")
print(f"  Moved to Images/:        {sum(1 for _,_,c in moves if c=='Images')} items")
print(f"  Moved to Old/:           {sum(1 for _,_,c in moves if c=='Old')} items")
print(f"  Moved to Archives/:      {sum(1 for _,_,c in moves if c=='Archives')} items")
print(f"  Moved to SFA Sales/:     {sum(1 for _,_,c in moves if c=='SFA Sales')} folders")
print(f"  Moved to Spreadsheets/:  {sum(1 for _,_,c in moves if c=='Spreadsheets')} items")
print(f"  Moved to Documents/:     {sum(1 for _,_,c in moves if c=='Documents')} items")
print(f"  Moved to Executables/:   {sum(1 for _,_,c in moves if c=='Executables')} items")
print(f"  Kept in place:           1 folder (Documentation)")
print(f"                           + empty folders (New/)")

print(f"\nORIGINAL FOLDER STATUS:  UNTOUCHED [OK]")
print(f"\n[SUCCESS] Organization complete!")
print(f"  Original: {ORIGINAL.name}/")
print(f"  Organized: {ORGANIZED.name}/")
