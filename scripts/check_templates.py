# -*- coding: utf-8 -*-
"""《变压器计算表模板集》回归检查。

每个用例：改输入 → LibreOffice 重算 → 模板页所有登记过的格子与 model.evaluate() 逐格比对 → 全簿不得有 # 错误。
另含：三台锚点真值回放（±2%，整数项精确）、35kV COST 表 2010 年价格回放（±1%）。

用法：py -3 -X utf8 -I check_templates.py <变压器计算表模板集.xlsx> <reference.xlsm>
"""
import json
import os
import shutil
import subprocess
import sys
import tempfile

import openpyxl

sys.dont_write_bytecode = True            # 导入同目录模块时不要在 scripts\ 下留 __pycache__
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
XLSX_SKILL_DIR = os.path.normpath(os.path.join(HERE, "..", "vendor", "zcode-xlsx", "0.2.10", "skills", "xlsx"))   # 固化依赖，来源见 README.md
sys.path.insert(0, os.path.join(XLSX_SKILL_DIR, "templates"))
XLSX_PY = os.path.join(XLSX_SKILL_DIR, "xlsx.py")

from openpyxl import Workbook  # noqa: E402

from tpl import blocks, catalog, model, data  # noqa: E402

SRC, REF = sys.argv[1], sys.argv[2]
T = catalog.read_tables(REF)
T35 = data.by_id("T35")
S_PRICE, S_CAT, S_CHECK = "价格表", "组件库", "校核记录"
EXACT = {"D", "Hw", "M0", "M0b", "R1", "R2", "R3", "R4", "R_out", "N_H", "N_L", "N_T", "nrad"}


def build_maps():
    """用生成器在内存里重搭一遍，拿到 key → 单元格 的对照表（和 build_templates.py 同一套代码，行号一致）。"""
    wb = Workbook()
    wb.remove(wb.active)
    R = catalog.write_data_sheets(wb, T)
    out = {}
    for t in data.TEMPLATES:
        ws = wb.create_sheet(t.sheet)
        blocks.setup(ws, t)
        out[t.tid] = blocks.build(ws, t, R)
    return R, out


R, MAPS = build_maps()


def cells_of(s):
    m = {k: f"$E${r}" for k, r in s.row_of.items()}
    for k, a in s.cells.items():
        if isinstance(a, str) and a.startswith("$"):
            m.setdefault(k, a)
    return m


CELLS = {tid: cells_of(s) for tid, s in MAPS.items()}
CAT_ROWS = {}
_wb0 = openpyxl.load_workbook(SRC, read_only=True)
for i, (c,) in enumerate(_wb0[S_CAT].iter_rows(min_col=3, max_col=3), start=1):
    if c.value is not None:
        CAT_ROWS.setdefault(c.value, i)
_wb0.close()


def patches_for(t, s, u):
    """把 model.evaluate 的 u（用户改了什么）翻译成要改的单元格：改哪一格、改成什么。"""
    out = []
    for key, val in u.items():
        if key.startswith("price:"):
            row = next(R["price_first"] + i for i, n in enumerate(R["price_names"]) if n == key[6:])
            out.append((S_PRICE, f"D{row}", val))
        elif key.startswith("cat:"):
            for col, v in zip("FGH", val):
                if v is not None:
                    out.append((S_CAT, f"{col}{CAT_ROWS[key[4:]]}", v))
        elif key.startswith("model__") or key.startswith("qty__"):
            row = int(s.cells["qty__" + key[7:] if key.startswith("model__") else "qty__" + key[5:]][3:])
            out.append((t.sheet, f"{'C' if key.startswith('model__') else 'D'}{row}", val))
        elif key in s.row_of:
            out.append((t.sheet, f"D{s.row_of[key]}", None if val == "" else val))
        else:
            raise KeyError(f"{t.tid}: 不知道怎么改 {key}")
    return out


def recalc(path):
    proc = subprocess.run([sys.executable, "-X", "utf8", XLSX_PY, "recalc", path], capture_output=True, text=True,
                          encoding="utf-8", errors="replace")
    try:
        return json.loads(proc.stdout)
    except ValueError:
        return {"status": "parse_fail", "raw": proc.stdout[-300:], "err": proc.stderr[-300:]}


def compare(t, ws, v, tol=1e-6):
    """模板页逐格比对：Excel 重算值 vs 纯 Python。返回 (比对格数, 不一致列表)。"""
    n, bad = 0, []
    for key, ref in CELLS[t.tid].items():
        exp = v.get(key)
        if isinstance(exp, bool) or not isinstance(exp, (int, float)):
            continue                                   # 文本 / 空：不在数值比对范围
        n += 1
        got = ws[ref].value
        if got is None or isinstance(got, str) or abs(got - exp) > tol * max(1.0, abs(exp)):
            bad.append((key, ref, exp, got))
    return n, bad


def errors_in(wb):
    return [f"{ws.title}!{c.coordinate}={c.value}" for ws in wb.worksheets for row in ws.iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("#")]


def run_case(name, us):
    """us: {tid: u}，u 是 model.evaluate 的覆盖值。共用数据页的补丁三张模板都会给，按单元格去重。"""
    wb = openpyxl.load_workbook(SRC)
    edits = {}
    for t in data.TEMPLATES:
        for sheet, coord, val in patches_for(t, MAPS[t.tid], us.get(t.tid, {})):
            edits[(sheet, coord)] = val
    for (sheet, coord), val in edits.items():
        wb[sheet][coord] = val
    work = tempfile.mkdtemp(prefix="tplcheck_")
    path = os.path.join(work, "case.xlsx")
    wb.save(path)
    js = recalc(path)
    wbv = openpyxl.load_workbook(path, data_only=True)
    shutil.rmtree(work, ignore_errors=True)
    errs = errors_in(wbv)
    total, alldiff, summary = 0, [], []
    ok = js.get("status") == "success" and not js.get("total_errors") and not errs
    for t in data.TEMPLATES:
        v = model.evaluate(t, T, us.get(t.tid))
        n, bad = compare(t, wbv[t.sheet], v)
        total += n
        alldiff += [f"{t.sheet} {b}" for b in bad]
        ok &= not bad
        summary.append(f"{t.tid}: 成本 {v['cost_total']:.2f} 万 / 总重 {v['W_total_t']:.1f} t / 散热器 {v['nrad']:.0f} 组 / 待补 {v['miss_total']}")
    print(f"[{'PASS' if ok else 'FAIL'}] {name}: 比对 {total} 格; recalc={js.get('status')} 公式错误 {len(errs)} {errs[:4]}")
    for line_ in summary:
        print("        " + line_)
    for d in alldiff[:12]:
        print("        不一致:", d)
    if len(alldiff) > 12:
        print(f"        … 共 {len(alldiff)} 处")
    return ok


def anchor_replay():
    """锚点真值回放：直接读交付文件里已重算的值。"""
    wbv = openpyxl.load_workbook(SRC, data_only=True)
    ok = True
    for t in data.TEMPLATES:
        fails = []
        for name, truth, src, key, fmt in t.anchor:
            got = wbv[t.sheet][CELLS[t.tid][key]].value
            tol = 0 if key in EXACT else 0.02 * abs(truth)
            if got is None or abs(got - truth) > tol + 1e-9:
                fails.append((name, truth, got))
        ok &= not fails
        print(f"[{'PASS' if not fails else 'FAIL'}] 锚点回放 {t.sheet}: {len(t.anchor) - len(fails)}/{len(t.anchor)}"
              + ("" if not fails else f"  超差 {fails}"))
    status = next(c.value for row in wbv[S_CHECK].iter_rows(min_col=3, max_col=3) for c in row
                  if isinstance(c.value, str) and c.value.startswith("锚点回放"))
    ok &= status == "锚点回放：全部通过"
    print(f"[{'PASS' if ok else 'FAIL'}] 「校核记录」整体状态: {status}")
    return ok


def cost_2010():
    """35kV COST 表 2010 年价格回放：价格表换成 COST 当时的价，材料成本应回到 COST!J31。"""
    u = {"price:" + k: val for k, val in data.COST_2010_PRICE.items()}
    wb = openpyxl.load_workbook(SRC)
    for sheet, coord, val in patches_for(T35, MAPS["T35"], u):
        wb[sheet][coord] = val
    work = tempfile.mkdtemp(prefix="tplcost_")
    path = os.path.join(work, "cost.xlsx")
    wb.save(path)
    recalc(path)
    wbv = openpyxl.load_workbook(path, data_only=True)
    shutil.rmtree(work, ignore_errors=True)
    ws = wbv[T35.sheet]
    got = ws[CELLS["T35"]["cost_total"]].value
    exp = model.evaluate(T35, T, u)
    n, bad = compare(T35, ws, exp)
    dev = got / data.COST_2010_TOTAL - 1
    ok = abs(dev) <= 0.01 and not bad
    print(f"[{'PASS' if ok else 'FAIL'}] COST 2010 回放（模板-35kV）: 材料成本 {got:.4f} 万 vs COST!J31 {data.COST_2010_TOTAL} "
          f"({dev:+.2%}); 纯 Python {exp['cost_total']:.4f}; 不一致 {bad[:4]}")
    return ok


CASES = [
    ("默认值（锚点机）", {"T35": {}, "T110": {}, "T220": {}}),
    ("容量 / 电压换一档", {
        "T35": {"S": 12500, "UL": 10, "Ac": "", "corner": ""},
        "T110": {"S": 40000, "UL": 10, "UX": ""},
        "T220": {"S": 150000, "ps": ""}}),
    ("部件换型号（储油柜 / 散热器）", {
        "T35": {"model__cons": "φ900X3150", "rad_pick": "PC-2000-24片"},
        "T110": {"model__cons": "φ1100X3000"},
        "T220": {"rad_pick": "PC-2200-26片"}}),
    ("散热器组数手填", {"T35": {"nrad": 12}, "T110": {"nrad": 9}, "T220": {"nrad": 20}}),
    ("换冷却方式", {"T35": {"cooling": "ONAN/ONAF"}, "T110": {"cooling": "ONAN"}, "T220": {"cooling": "ONAN"}}),
    ("手动覆盖 D / M0 / 油箱", {
        "T35": {"D": 450, "M0": 820, "tL": 3300, "tH": 1800, "Wtank": 3000},
        "T110": {"D": 620, "M0": 1060, "tL": 4000, "tH": 2850, "Wtank": 4500},
        "T220": {"D": 860, "M0": 1760, "tL": 7500, "Wtank": 24000}}),
    ("换调压方式 / 接法", {
        "T35": {"tap_mode": "无励磁", "connH": "Y", "connL": "y"},
        "T110": {"tap_mode": "有载", "L_oltc": 720},
        "T220": {"tap_mode": "无励磁", "connL": "y"}}),
    ("改价格表 / 组件库 / 部件数量", {
        "T35": {"price:硅钢片": 1.5, "cat:QJ2-80G": (5, None, 0.043), "cat:BRDLW-126/630": (150, None, 0.85), "qty__ct1": 6},
        "T110": {"price:硅钢片": 1.5, "qty__thermo": 3},
        "T220": {"price:硅钢片": 1.5, "cat:待确认（气体继电器）": (8, 2, 0.3), "qty__bHV": 3}}),
]

ok_all = anchor_replay()
ok_all &= cost_2010()
for name, us in CASES:
    ok_all &= run_case(name, us)
print("ALL PASS" if ok_all else "SOME FAILED")
sys.exit(0 if ok_all else 1)
