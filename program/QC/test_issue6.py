# Test for issue #6
# Check that the output xlsx has no references to non-existent parts and can be loaded by openpyxl
import posixpath
import re
import sys
import zipfile
from pathlib import Path

import openpyxl

repo_root = Path(__file__).resolve().parents[2]
target_file = repo_root / "output" / "QC" / "CS-17-Molecular定期報告_20261202.xlsx"
if len(sys.argv) > 1:
    target_file = Path(sys.argv[1])

errors = []
with zipfile.ZipFile(target_file) as z:
    parts = set(z.namelist())
    rels_files = sorted(p for p in parts if re.fullmatch(r"xl/worksheets/_rels/sheet\d+\.xml\.rels", p))
    for rels in rels_files:
        xml = z.read(rels).decode("utf-8")
        for rel_type, target in re.findall(r'Type="[^"]*/([^/"]+)"\s+Target="([^"]+)"', xml):
            # Targets are relative to xl/worksheets/
            part = posixpath.normpath(posixpath.join("xl/worksheets", target))
            if part not in parts:
                errors.append(f"{rels} -> {part} (not found)")
            if rel_type in ("drawing", "vmlDrawing"):
                errors.append(f"{rels} -> {part} ({rel_type} reference remains)")

try:
    openpyxl.load_workbook(target_file)
except Exception as e:
    errors.append(f"openpyxl load error: {type(e).__name__}: {e}")

print(f"Target: {target_file}")
if errors:
    for error in errors:
        print(error)
    sys.exit("NG")
print("OK")
