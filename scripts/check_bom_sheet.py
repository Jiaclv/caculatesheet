# -*- coding: utf-8 -*-
"""《货物清单分析表》回归检查：三种场景改输入 → LibreOffice 重算 → 与 Python 独立计算逐项比对。

用法：zcode-python -X utf8 -I check_bom_sheet.py <货物清单分析表.xlsx> [--dump]
"""
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile

import openpyxl

sys.dont_write_bytecode = True            # 导入同目录模块时不要在 scripts\ 下留 __pycache__
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import build_bom_sheet as b  # noqa: E402

XLSX_PY = r"C:\Users\admin\.zcode\cli\plugins\cache\zcode-plugins-official\spreadsheets\0.2.10\skills\xlsx\xlsx.py"
SRC = sys.argv[1]
DUMP = "--dump" in sys.argv
RATES = [0.03, 0.01, 0.02, 0.01, 0.02, 0.03, 0.10]      # 测试用点数（合计 22%），不是真实口径


def expected(rate=(), units=1, qty_patch=None):
    """用纯 Python 把整张表重算一遍，作为对照值。"""
    def amt(q, p):
        return None if q is None or p is None else round(q * p, 4)

    def q_of(it):
        return qty_patch.get(it[1], it[5]) if qty_patch else it[5]

    s1 = sum(amt(q_of(it), it[6]) or 0 for it in b.ITEMS1 + [b.SPARE] + b.ITEMS1_TAIL)
    s2 = sum(amt(q_of(it), it[6]) or 0 for it in b.ITEMS2)
    cost = round(s1 + s2 + (amt(q_of(b.OTHER_COMP), b.OTHER_COMP[6]) or 0), 4)
    fee = sum(round(cost * r, 4) for r in rate)
    quote = round(cost + fee, 4)
    return dict(sub1=s1, sub2=s2, cost=cost, fee=fee, quote=quote, total=round(quote * units, 4))


def locate(ws):
    """按标签找单元格，避免写死行号。"""
    at = {}
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=b.LAST_COL):
        no, label = row[1].value, row[2].value
        for key, text in (("sub1", b.SUB1), ("sub2", b.SUB2), ("cost", b.COST), ("fee", b.OTHER_FEE),
                          ("quote", b.QUOTE), ("total", b.TOTAL), ("radiator", "散热器")):
            if label == text:
                at[key] = f"I{row[0].row}" if key != "radiator" else f"G{row[0].row}"
        if isinstance(no, str) and re.fullmatch(r"3\.\d", no):
            at[f"rate{no}"] = f"G{row[0].row}"
        for c in row:
            if c.value == "台数":
                at["units"] = row[c.column].coordinate          # 标签右侧一格：row[0] 是 A 列，F=5，G=6
    assert "units" in at and at["units"].startswith("G"), at.get("units")
    return at


SCENARIOS = [
    ("点数空白（交付状态）", {}, expected()),
    ("点数填满 22%", dict(zip([f"rate3.{i}" for i in range(1, 8)], RATES)), expected(RATES)),
    ("点数填满 + 3 台 + 散热器 8 组", dict(zip([f"rate3.{i}" for i in range(1, 8)], RATES), units=3, radiator=8),
     expected(RATES, 3, {"散热器": 8})),
    ("只填 3/7 点数", {"rate3.1": 0.03, "rate3.3": 0.02, "rate3.7": 0.1}, expected([0.03, 0.02, 0.1])),
]

work = tempfile.mkdtemp(prefix="bomcheck_")
wb0 = openpyxl.load_workbook(SRC)
at = locate(wb0[b.SHEET])
print(f"台数单元格 {at['units']} = {wb0[b.SHEET][at['units']].value!r}；总价公式 {wb0[b.SHEET]['I' + at['total'][1:]].value}")
ok_all = True
for name, edits, exp in SCENARIOS:
    wb = openpyxl.load_workbook(SRC)
    ws = wb[b.SHEET]
    for key, val in edits.items():
        ws[at[key]] = val
    path = os.path.join(work, "case.xlsx")
    wb.save(path)
    proc = subprocess.run([sys.executable, XLSX_PY, "recalc", path], capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    try:
        js = json.loads(proc.stdout)
    except Exception:
        js = {"status": "parse_fail", "raw": proc.stdout[-300:], "err": proc.stderr[-300:]}
    wsv = openpyxl.load_workbook(path, data_only=True)[b.SHEET]
    got = {k: wsv[at[k]].value for k in exp}
    diffs = {k: (got[k], exp[k]) for k in exp if got[k] is None or abs(got[k] - exp[k]) > 1e-6}
    errs = [f"{c.coordinate}={c.value}" for row in wsv.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("#")]
    ok = js.get("status") == "success" and not js.get("total_errors") and not diffs and not errs
    ok_all &= ok
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: recalc={js.get('status')} errors={js.get('total_errors')} {errs}")
    for k in exp:
        print(f"        {k:6s} excel={got[k]!r:>14}  python={exp[k]!r:>14}")
    if diffs or errs or js.get("status") != "success":
        print("        diffs:", diffs, js)
    note = wsv[f"J{openpyxl.utils.cell.coordinate_from_string(at['quote'])[1]}"].value
    print(f"        报价行备注: {note}")
    if DUMP and name == SCENARIOS[0][0]:
        print("-" * 110)
        for row in wsv.iter_rows(min_row=1, max_row=wsv.max_row, max_col=b.LAST_COL):
            vals = [c.value for c in row]
            if any(v not in (None, "") for v in vals):
                print(f"r{row[0].row:>3}: " + " | ".join("" if v is None else str(v) for v in vals[1:]))
shutil.rmtree(work, ignore_errors=True)

with zipfile.ZipFile(SRC) as z:
    flags = len(re.findall(r"<ignoredError ", z.read("xl/worksheets/sheet1.xml").decode("utf-8")))
print(f"ignoredErrors 标记: {flags} 条；数据验证: {len(wb0[b.SHEET].data_validations.dataValidation)} 条；"
      f"条件格式: {len(list(wb0[b.SHEET].conditional_formatting))} 区")
print("ALL PASS" if ok_all else "SOME FAILED")
sys.exit(0 if ok_all else 1)
