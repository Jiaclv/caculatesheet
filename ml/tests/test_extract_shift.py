"""Robustness check: shift the JSD/COST layout (insert rows/cols) and confirm the extractor still reads the same values."""
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))  # ml/ 目录
from openpyxl import load_workbook

import extract as E

src = sys.argv[1]
base, issues0, how0 = E.extract_record(src)
with tempfile.TemporaryDirectory() as tmp:
    wb = load_workbook(src, data_only=True)
    for ws in wb.worksheets:                       # openpyxl 移动行列时不会同步移动合并区域，先拆掉
        for rng in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(rng))
    wb["JSD"].insert_cols(1, 2)      # whole first page moves 2 columns right …
    wb["JSD"].insert_rows(1, 1)      # … and 1 row down
    wb["COST"].insert_rows(1, 3)     # cost table starts 3 rows lower
    p = os.path.join(tmp, "shifted.xlsx")
    wb.save(p)
    shifted, issues1, how1 = E.extract_record(p)
    print("issues (shifted):", issues1)

bad = []
for k, v in base.items():
    if k in ("source_file", "file_path"):
        continue
    v1 = shifted.get(k)
    same = (v == v1) or (isinstance(v, float) and isinstance(v1, float) and abs(v - v1) < 1e-9)
    if not same:
        bad.append((k, v, v1, how0.get(k), how1.get(k)))
print("fields compared:", len(base), "| mismatches:", len(bad))
for b in bad:
    print("  MISMATCH", b)
from collections import Counter
print("lookup path (original):", Counter(how0.values()))
print("lookup path (shifted) :", Counter(how1.values()))
