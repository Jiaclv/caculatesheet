"""
第①步 数据抽取：把工厂的「电磁计算单」(JSD) +「材料成本核算」(COST) 每个文件抽成一行。

用法：
  python extract.py --input <放 xlsm / xlsx 的目录> --out data/raw/designs.csv
  python extract.py --input <目录> --convert-xls     # 旧 .xls 先用 LibreOffice 转成 xlsx 再抽
  python extract.py --input <目录> --recalc           # 公式没有缓存值时，用 LibreOffice 重算后再抽
输出：
  designs.csv         每个文件一行（utf-8-sig，Excel 直接打开不乱码）
  extract_report.csv  每个文件的抽取质量（缺哪些字段、用了多少锚定定位）
"""
import argparse
import collections
import datetime as dt
import math
import os
import re
import subprocess
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))  # 兼容 python -I（隔离模式不加脚本目录）
import pandas as pd  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from openpyxl.utils import coordinate_to_tuple  # noqa: E402

import schema as S  # noqa: E402

ROOT = os.path.dirname(os.path.abspath(__file__))
WINDOW = {"right": 20, "left": 4, "below": 6}   # 锚点方向上最多看多远，避免跨到相邻打印页
SOFFICE_CANDIDATES = [r"C:\Program Files\LibreOffice\program\soffice.com",
                      r"C:\Program Files (x86)\LibreOffice\program\soffice.com"]

_WS = re.compile(r"\s|\u3000")
_DATE = re.compile(r"(\d{4})[.\-/年](\d{1,2})(?:[.\-/月](\d{1,2})?)日?")
_NUM_STR = re.compile(r"\(?-?\d+(?:\.\d+)?\)?%?")


def norm_text(v):
    """标签规范化：去掉所有空白（含全角空格）。"""
    return "" if v is None else _WS.sub("", str(v))


def to_number(v):
    """单元格值 → float。数字、数字字符串都接受；日期、布尔、其它文本返回 None。"""
    if v is None or isinstance(v, bool) or isinstance(v, (dt.date, dt.datetime)):
        return None
    if isinstance(v, (int, float)):
        return float(v) if math.isfinite(v) else None
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if not s or not _NUM_STR.fullmatch(s):
            return None
        neg = s.startswith("(")
        s = s.strip("()%")
        try:
            x = float(s)
        except ValueError:
            return None
        return -x if neg else x
    return None


def fmt_join(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v).strip()


class Sheet:
    """工作表快照：单元格网格 + 规范化标签索引（标签 → 出现位置列表）。"""

    def __init__(self, ws, max_row=600, max_col=320):
        self.title = ws.title
        self.n_rows = min(ws.max_row or 0, max_row)
        self.n_cols = min(ws.max_column or 0, max_col)
        self.grid, self.labels = [], {}
        for r, row in enumerate(ws.iter_rows(min_row=1, max_row=self.n_rows, min_col=1,
                                             max_col=self.n_cols, values_only=True), start=1):
            self.grid.append(row)
            for c, v in enumerate(row, start=1):
                if isinstance(v, str):
                    t = norm_text(v)
                    if t:
                        self.labels.setdefault(t, []).append((r, c))

    def at(self, r, c):
        if 1 <= r <= self.n_rows and 1 <= c <= self.n_cols:
            return self.grid[r - 1][c - 1]
        return None

    def cell(self, ref):
        return self.at(*coordinate_to_tuple(ref))

    def has(self, label):
        return norm_text(label) in self.labels


def _walk(sh, r, c, direction, limit):
    if direction == "right":
        return ((r, cc) for cc in range(c + 1, min(c + limit, sh.n_cols) + 1))
    if direction == "left":
        return ((r, cc) for cc in range(c - 1, max(c - limit, 1) - 1, -1))
    return ((rr, c) for rr in range(r + 1, min(r + limit, sh.n_rows) + 1))


def _pick(sh, r, c, f):
    """从标签位置出发，按字段类型取值；返回 (值, 值所在位置)，取不到返回 (None, None)。num 取方向上第 n 个数值。"""
    count = 0
    for rr, cc in _walk(sh, r, c, f.direction, WINDOW[f.direction]):
        v = sh.at(rr, cc)
        if f.kind == "num":
            x = to_number(v)
            if x is None:
                continue
            count += 1
            if count == f.n:
                return x, (rr, cc)
        elif f.kind == "any":
            if v is not None and str(v).strip() != "":
                return v, (rr, cc)
        elif f.kind == "text":
            if isinstance(v, str) and v.strip() and to_number(v) is None:
                return v.strip(), (rr, cc)
    return None, None


def read_anchor(sh, f):
    """标签锚定。同一标签在 JSD 的多个打印页里重复出现，取"候选值位置离期望单元格最近"的那个。"""
    if not f.label:
        return None, None
    r0, c0 = coordinate_to_tuple(f.cell)
    best = None
    for r, c in sh.labels.get(norm_text(f.label), []):
        v, pos = _pick(sh, r, c, f)
        if v is None:
            continue
        d = abs(pos[0] - r0) + abs(pos[1] - c0)
        if best is None or d < best[0]:
            best = (d, v, pos)
    return (None, None) if best is None else (best[1], best[2])


def _convert(v, f):
    if f.kind == "num":
        v = to_number(v)
        return v * f.scale if v is not None else None
    if f.kind == "text":
        return v.strip() if isinstance(v, str) and v.strip() else None
    if f.kind == "any":
        return v if v is not None and str(v).strip() else None
    return v


def read_jsd(sh):
    """读整张 JSD：先锚定，再由锚定结果推断模板整体位移量，按位移读只能固定定位的字段。
    返回 ({字段: 值}, {字段: 定位方式}, 问题列表)。"""
    values, how, issues, pos_of = {}, {}, [], {}
    for f in S.JSD_FIELDS:
        v, pos = read_anchor(sh, f)
        if v is not None:
            values[f.name], how[f.name], pos_of[f.name] = (v * f.scale if f.kind == "num" else v), "anchor", pos
    # 位移量：一半以上锚定字段的值都偏离期望单元格，且偏移方向一致，就认定模板整体挪动了
    exp = {f.name: coordinate_to_tuple(f.cell) for f in S.JSD_FIELDS}
    deltas = {k: (p[0] - exp[k][0], p[1] - exp[k][1]) for k, p in pos_of.items()}
    moved = [d for d in deltas.values() if d != (0, 0)]
    shift = (0, 0)
    if len(deltas) >= 4 and len(moved) >= 0.5 * len(deltas):
        shift = collections.Counter(moved).most_common(1)[0][0]
        issues.append(f"模板位移：内容相对标准模板整体下移 {shift[0]} 行、右移 {shift[1]} 列（已自动跟随）")
    for f in S.JSD_FIELDS:
        r0, c0 = coordinate_to_tuple(f.cell)
        if f.name in values:
            # 锚定值的位置与整体位移不一致 → 可能落到了别的打印页，提醒人工核对
            if shift != (0, 0) and (pos_of[f.name][0] - r0 - shift[0], pos_of[f.name][1] - c0 - shift[1]) != (0, 0):
                issues.append(f"{f.name} 锚定位置与整体位移不一致，请核对（值 {values[f.name]}）")
            continue
        rr, cc = r0 + shift[0], c0 + shift[1]
        how[f.name] = "shifted" if shift != (0, 0) else "cell"
        if f.kind == "join":
            c1 = coordinate_to_tuple(f.join_to)[1] + shift[1]
            joined = "".join(fmt_join(sh.at(rr, c)) for c in range(min(cc, c1), max(cc, c1) + 1))
            values[f.name] = joined or None
        else:
            values[f.name] = _convert(sh.at(rr, cc), f)
    return values, how, issues


def find_sheets(wb):
    """定位 JSD / COST / 牌号表：先按名字，找不到再按特征标签。"""
    by_title = {ws.title: ws for ws in wb.worksheets}
    jsd = by_title.get("JSD") or next((ws for ws in wb.worksheets if Sheet(ws).has("电压组合:")), None)
    cost = by_title.get("COST") or next((ws for ws in wb.worksheets if Sheet(ws).has("销售参考价")
                                         or Sheet(ws).has("材料成本")), None)
    return jsd, cost, by_title.get(S.GRADE_SHEET)


def grade_names(sh):
    if sh is None:
        return []
    return [str(v).strip() for v in (sh.at(S.GRADE_ROW, S.GRADE_COL0 + i * S.GRADE_COL_STEP) for i in range(S.GRADE_N))
            if v is not None and str(v).strip()]


def resolve_grade(raw, names):
    """JSD 里牌号列有的填序号、有的直接填牌号，统一成 (序号, 牌号)。"""
    idx = to_number(raw)
    if idx is not None:
        i = int(idx)
        return i, (names[i - 1] if 1 <= i <= len(names) else None)
    name = str(raw).strip() if raw is not None else None
    return (names.index(name) + 1 if name in names else None), name


def parse_cost(sh):
    """COST 表按材料名称解析成 cost_<key>_qty/price/amt/loss/spec 列 + 小计 / 运费 / 合计 / 参考价 / 日期。"""
    out, items = {}, {}
    for r in range(1, sh.n_rows + 1):
        name = norm_text(sh.at(r, 2))
        if not name:
            continue
        if name in S.COST_SUBTOTALS:
            key, col = S.COST_SUBTOTALS[name]
            v = to_number(sh.cell(f"{col}{r}"))
            if v is not None:
                out[key] = v
            continue
        key = S.COST_NAME_KEYS.get(name) or next((k for s, k in S.COST_SUBSTRING_KEYS if s in name), None)
        if key is None:
            continue
        spec = str(sh.at(r, 3) or "").strip()
        if key == "cu_wire":
            key = "cu_ctc" if "换位" in spec else ("cu_comb" if "组合" in spec else "cu_wire")
        it = items.setdefault(key, {"qty": 0.0, "amt": 0.0, "price": None, "loss": None, "spec": [], "rows": 0})
        it["qty"] += to_number(sh.at(r, 5)) or 0.0
        it["amt"] += to_number(sh.at(r, 10)) or 0.0
        price = to_number(sh.at(r, 9))
        if price is not None and it["price"] is None:
            it["price"] = price
        if to_number(sh.at(r, 6)) is not None:
            it["loss"] = to_number(sh.at(r, 6))
        if spec:
            it["spec"].append(spec)
        it["rows"] += 1
    for key, it in items.items():
        if it["rows"] > 1 and it["qty"]:
            it["price"] = it["amt"] / it["qty"]           # 多行合并的物料（如套管）→ 平均单价
        out[f"cost_{key}_qty"] = it["qty"]                # 行存在但数量为 0（如无载开关）→ 保留 0，与"没有这一行"区分
        out[f"cost_{key}_price"] = it["price"]
        out[f"cost_{key}_amt"] = it["amt"]
        out[f"cost_{key}_loss"] = it["loss"]
        out[f"cost_{key}_spec"] = "; ".join(it["spec"]) or None
    for key, ref in S.COST_FIXED_SUBTOTALS.items():
        if key not in out:
            out[key] = to_number(sh.cell(ref))
    # 成本表日期（"时间：2010.3.4"）—— 价格归一到同一时点时要用
    for row in sh.grid:
        for v in row:
            if isinstance(v, str):
                m = _DATE.search(v)
                if m:
                    y, mo = int(m.group(1)), int(m.group(2))
                    d = int(m.group(3) or 1)
                    try:
                        out["cost_date"] = dt.date(y, mo, d).isoformat()
                    except ValueError:
                        pass
                    break
        if "cost_date" in out:
            break
    return out


def extract_record(path):
    """一个工作簿 → (记录 dict, 问题列表, 定位方式统计)。"""
    wb = load_workbook(path, data_only=True)
    ws_jsd, ws_cost, ws_grade = find_sheets(wb)
    rec = {"source_file": os.path.basename(path), "file_path": os.path.abspath(path)}
    issues, how = [], {}
    if ws_jsd is None:
        return rec, ["找不到 JSD（电磁计算单）工作表"], how
    rec, how, issues = read_jsd(Sheet(ws_jsd))
    rec.update({"source_file": os.path.basename(path), "file_path": os.path.abspath(path)})
    numeric_total = 0
    for f in S.JSD_FIELDS:
        v = rec[f.name]
        if f.kind == "num":
            numeric_total += 1
            if v is None:
                issues.append(f"缺 {f.name}")
        elif v is None and f.group in ("spec", "meta"):
            issues.append(f"缺 {f.name}")
    rec["core_grade_idx"], rec["core_grade"] = resolve_grade(rec.pop("core_grade", None), grade_names(Sheet(ws_grade) if ws_grade else None))
    if numeric_total and sum(1 for f in S.JSD_FIELDS if f.kind == "num" and rec.get(f.name) is None) >= 0.6 * numeric_total:
        issues.append("大部分数值为空：公式可能没有缓存值，请在 Excel 中打开保存，或加 --recalc")
    rec.update(parse_cost(Sheet(ws_cost)) if ws_cost is not None else {})
    if ws_cost is None:
        issues.append("找不到 COST（成本）工作表")
    for k in S.REQUIRED_SPEC:
        if rec.get(k) is None:
            issues.append(f"基本参数缺失 {k}")
    if rec.get("ref_price") is None and rec.get("material_cost") is None:
        issues.append("没有价格 / 成本")
    return rec, issues, how


def find_soffice():
    for c in [os.environ.get("SOFFICE"), "soffice.com", "soffice.exe"] + SOFFICE_CANDIDATES:
        if not c:
            continue
        try:
            p = subprocess.run([c, "--version"], capture_output=True, text=True, timeout=30)
            if p.returncode == 0:
                return c
        except (OSError, subprocess.SubprocessError):
            continue
    return None


def convert_with_soffice(path, soffice, outdir):
    """LibreOffice 无头转换（.xls → .xlsx；顺带把公式算出来写入缓存值）。"""
    subprocess.run([soffice, "--headless", "--convert-to", "xlsx", "--outdir", outdir, path],
                   capture_output=True, text=True, timeout=180)
    out = os.path.join(outdir, os.path.splitext(os.path.basename(path))[0] + ".xlsx")
    return out if os.path.exists(out) else None


def iter_files(folder):
    for dp, _, files in os.walk(folder):
        for fn in sorted(files):
            if fn.startswith("~$"):
                continue
            if fn.lower().endswith((".xlsm", ".xlsx")):
                yield os.path.join(dp, fn)


def main():
    ap = argparse.ArgumentParser(description="抽取工厂计算单 → designs.csv")
    ap.add_argument("--input", required=True, help="放 xlsm / xlsx 的目录")
    ap.add_argument("--out", default=os.path.join(ROOT, "data", "raw", "designs.csv"))
    ap.add_argument("--report", default=None)
    ap.add_argument("--convert-xls", action="store_true", help="目录里的 .xls 也用 LibreOffice 转换后抽取")
    ap.add_argument("--recalc", action="store_true", help="公式无缓存值时用 LibreOffice 重算后再抽")
    args = ap.parse_args()

    paths = list(iter_files(args.input))
    soffice = None
    if args.convert_xls or args.recalc:
        soffice = find_soffice()
        if soffice is None and args.convert_xls:
            sys.exit("找不到 LibreOffice（soffice），无法转换 .xls；请安装后重试或设置环境变量 SOFFICE")
        if args.convert_xls:
            for dp, _, files in os.walk(args.input):
                paths += [os.path.join(dp, fn) for fn in sorted(files) if fn.lower().endswith(".xls") and not fn.startswith("~$")]

    records, report = [], []
    with tempfile.TemporaryDirectory() as tmp:
        if soffice:
            os.makedirs(os.path.join(tmp, "conv"), exist_ok=True)
        for p in paths:
            try:
                rec, issues, how = extract_record(p)
            except Exception as e:  # 单个文件坏了不影响整批
                report.append({"source_file": os.path.basename(p), "status": "读取失败", "n_issues": 1,
                               "n_anchor": 0, "n_shifted": 0, "issues": f"{type(e).__name__}: {e}"})
                continue
            if soffice and any("缓存值" in i for i in issues):
                conv = convert_with_soffice(p, soffice, os.path.join(tmp, "conv"))
                if conv:
                    rec2, issues2, how2 = extract_record(conv)
                    if len(issues2) < len(issues):
                        rec, issues, how = rec2, issues2, how2
                        issues.append("已用 LibreOffice 重算")
            rec["source_file"] = os.path.basename(p)        # 重算的临时文件名换回原名
            fatal = any(k in i for i in issues for k in ("找不到 JSD", "基本参数缺失", "没有价格", "大部分数值为空"))
            rec["extract_status"] = "需处理" if fatal else ("有缺项" if issues else "OK")
            records.append(rec)
            report.append({"source_file": rec["source_file"], "status": rec["extract_status"],
                           "n_anchor": sum(1 for v in how.values() if v == "anchor"),
                           "n_shifted": sum(1 for v in how.values() if v == "shifted"),
                           "issues": "; ".join(issues)})
            print(f"[{rec['extract_status']}] {rec['source_file']}: {rec.get('model')} {rec.get('capacity_kva')}kVA "
                  f"{rec.get('hv_kv')}/{rec.get('lv_kv')}kV 参考价 {rec.get('ref_price')} 万元"
                  + (f"  ← {len(issues)} 个问题" if issues else ""))

    if not records:
        sys.exit(f"{args.input} 下没有可抽取的工作簿")
    cost_keys = sorted({c[len("cost_"):-len(sfx)] for r in records for c in r for sfx in ("_qty",) if c.startswith("cost_")})
    cols = S.canonical_order(cost_keys)
    df = pd.DataFrame(records)
    df = df[[c for c in ["source_file", "extract_status"] if c in df] + [c for c in cols if c in df]
             + [c for c in df.columns if c not in cols and c not in ("source_file", "extract_status")]]
    os.makedirs(os.path.dirname(os.path.abspath(args.out)), exist_ok=True)
    df.to_csv(args.out, index=False, encoding="utf-8-sig")
    rep = pd.DataFrame(report)
    rep_path = args.report or os.path.splitext(args.out)[0] + "_report.csv"
    rep.to_csv(rep_path, index=False, encoding="utf-8-sig")
    print(f"\n共 {len(paths)} 个文件，抽出 {len(df)} 行 → {args.out}")
    print(f"状态：{df['extract_status'].value_counts().to_dict()}；问题清单 → {rep_path}")
    if rep["issues"].notna().any():
        print("常见问题：", rep["issues"].dropna().str.split("; ").explode().str.strip().value_counts().head(8).to_dict())


if __name__ == "__main__":
    main()
