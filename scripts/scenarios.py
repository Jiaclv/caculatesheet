"""Scenario stress test: change inputs, recalc via LibreOffice, scan for errors, print key outputs."""
import json
import os
import shutil
import subprocess
import sys

import openpyxl

XLSX_PY = os.path.join(os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "vendor", "zcode-xlsx", "0.2.10", "skills", "xlsx")), "xlsx.py")   # 固化依赖，来源见 README.md
PY = sys.executable
SRC = sys.argv[1]
WORK = sys.argv[2]
os.makedirs(WORK, exist_ok=True)

# cell map (估算表)
CELL = dict(proj="C6", S="C7", UH="C8", connH="C9", UL="C10", connL="C11", uk="C12", tap_mode="C13", tap_rng="C14",
            cooling="C15", freq="C16", vover="C18", grade="C22", Bm="C23", kstack="C24", Dover="C26", JH="C28",
            JL="C29", lvtype="C30", radlen="C31", radn="C32", shield="C33", oilmisc="C34")
OUT = dict(vclass="C19", D="C27", Ac="C39", Hw="C41", M0="C42", et="C43", Wcore="C54", WcuH="C55", WcuL="C56",
           Wcu="C57", tL="C58", tW="C59", tH="C60", V="C61", ps="C65", P0="C66", Pk="C67", nrad="C74",
           oiltank="C75", consspec="C78", Wtank="C83", W_active="C115", W_assy="C116", W_oil="C117", W_total="C118",
           fe="E90", cuH="E91", cuL="E92", ins="E95", oil="E96", steel="E97", cost="J112", rad_spec="C98")

SCENARIOS = [
    ("参考机 SZ20-10000/35", {}),
    ("35kV 2000kVA 无励磁 (D<340 走估算分支)", dict(S=2000, tap_mode="无励磁")),
    ("35kV 31500kVA 有载 ONAF", dict(S=31500, cooling="ONAF", uk=12)),
    ("110kV 20000kVA YNd11 有载", dict(S=20000, UH=110, connH="YN", connL="d", uk=10.5)),
    ("10kV 1000kVA Dyn11 无励磁 低压0.4kV", dict(S=1000, UH=10, connH="D", connL="y", UL=0.4, tap_mode="无励磁", uk=4.5, tap_rng=5)),
    ("220kV 240000kVA 有载 ONAF", dict(S=240000, UH=220, connH="YN", UL=110, uk=14)),
    ("35kV 6300kVA 手动铁心直径 400", dict(S=6300, Dover=400)),
    ("磁密超限 1.95T 限幅 + 30QG120", dict(Bm=1.95, grade="30QG120")),
    ("38.5kV (应判 35kV 级) 69kV 应判 66kV 级", dict(UH=69, S=8000)),
    ("10kV 3150kVA 高压 11kV", dict(S=3150, UH=11, connH="D", connL="y", UL=0.4, tap_mode="无励磁")),
    ("35kV 8000kVA 铝? 不支持 — 改为 LV 6.3kV D 接法", dict(S=8000, connL="D", UL=6.3)),
]

results = []
for name, changes in SCENARIOS:
    wb = openpyxl.load_workbook(SRC)
    ws = wb["估算表"]
    for k, v in changes.items():
        ws[CELL[k]] = v
    ws["C6"] = name[:30]
    path = os.path.join(WORK, "scenario.xlsx")
    wb.save(path)
    proc = subprocess.run([PY, XLSX_PY, "recalc", path], capture_output=True, text=True, encoding="utf-8", errors="replace")
    try:
        js = json.loads(proc.stdout)
    except Exception:
        js = {"status": "parse_fail", "raw": proc.stdout[-500:], "err": proc.stderr[-500:]}
    wbv = openpyxl.load_workbook(path, data_only=True)
    wsv = wbv["估算表"]
    vals = {k: wsv[c].value for k, c in OUT.items()}
    # scan all sheets for error strings
    errs = []
    for sh in wbv.worksheets:
        for row in sh.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("#"):
                    errs.append(f"{sh.title}!{c.coordinate}={c.value}")
    results.append((name, js.get("status"), js.get("total_errors"), errs[:10], vals))

for name, status, nerr, errs, vals in results:
    print("=" * 100)
    print(f"{name}: recalc={status} errors={nerr} {errs}")
    for k, v in vals.items():
        if isinstance(v, float):
            v = round(v, 3)
        print(f"   {k:10s} {v}")
