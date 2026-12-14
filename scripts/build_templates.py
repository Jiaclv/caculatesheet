# -*- coding: utf-8 -*-
"""生成《变压器计算表模板集.xlsx》：三张模板页 + 共用数据页 + 校核记录 + 使用说明。

Usage: zcode-python -X utf8 -I build_templates.py <reference.xlsm> <output.xlsx>
  reference.xlsm 是工厂参考件（30074H-10M-改型.xlsm），只读它的四张查表。

生成 → LibreOffice 重算 → 审计 → 回放三台锚点真值；任何一步不过就非零退出。
"""
import json
import math
import os
import subprocess
import sys

sys.dont_write_bytecode = True                # 导入同目录模块时不要在 scripts\ 下留 __pycache__
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

XLSX_SKILL_DIR = r"C:\Users\admin\.zcode\cli\plugins\cache\zcode-plugins-official\spreadsheets\0.2.10\skills\xlsx"
for sub in (XLSX_SKILL_DIR, os.path.join(XLSX_SKILL_DIR, "templates")):
    if sub not in sys.path:
        sys.path.insert(0, sub)

from base import *  # noqa: E402,F401  (design tokens + style helpers)
from openpyxl import Workbook, load_workbook  # noqa: E402
from openpyxl.formatting.rule import FormulaRule  # noqa: E402
from openpyxl.styles import Alignment, Font  # noqa: E402
from openpyxl.utils import get_column_letter  # noqa: E402
from openpyxl.worksheet.properties import PageSetupProperties  # noqa: E402

from tpl import blocks, catalog, spec  # noqa: E402
from tpl.sheet_builder import disp_w  # noqa: E402

REF_PATH, OUT_PATH = sys.argv[1], sys.argv[2]
XLSX_PY = os.path.join(XLSX_SKILL_DIR, "xlsx.py")
S_GUIDE, S_CHECK = "使用说明", "校核记录"
EXACT = {"D", "Hw", "M0", "M0b", "R1", "R2", "R3", "R4", "R_out", "N_H", "N_L", "N_T", "nrad"}   # 这些项要求完全相等
PASS_FONT = Font(bold=True, color="1B7D46")
FMT_OF = {"0": "#,##0", "1": "#,##0.0", "2": "#,##0.00", "3": "#,##0.000"}
NOTE = font_caption()


def _page(ws, last_col, last_row, landscape=True):
    ws.page_setup.orientation = "landscape" if landscape else "portrait"
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.print_area = f"A1:{get_column_letter(last_col)}{last_row}"


def write_guide(wb):
    ws = wb.create_sheet(S_GUIDE)
    setup_sheet(ws, title="使用说明｜变压器计算表模板集", last_col=9)
    GW = dict(zip("BCDEFGHI", (16, 30, 30, 22, 44, 6, 6, 6)))      # B:F 是「三张模板怎么选」的五行表；文字段落合并 B:I
    for col, w in GW.items():
        ws.column_dimensions[col].width = w
    full = sum(GW.values()) - 2                                     # 合并 B:I 一行能放的字符宽
    ws["B3"] = "来新询价：打开对应模板 → 另存为项目文件 → 只改变化的蓝格（或下拉换部件）→ 看六、七区。全公式，不需要宏。"
    ws["B3"].font = NOTE
    r = 5

    def head(text):
        nonlocal r
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
        c = ws.cell(row=r, column=2, value=text)
        c.font, c.fill = font_subheader(), fill_total()
        for cc in range(2, 10):
            ws.cell(row=r, column=cc).fill = fill_total()
        ws.row_dimensions[r].height = 24
        r += 1

    def line(text, h=None):
        nonlocal r
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
        c = ws.cell(row=r, column=2, value=text)
        c.font = font_body()
        c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        ws.row_dimensions[r].height = h or 17 * math.ceil(disp_w(text) / full) + 6
        r += 1

    def table(headers, rows, widths=None):
        nonlocal r
        first = r
        for i, h in enumerate(headers):
            ws.cell(row=r, column=2 + i, value=h)
        style_header_row(ws, r, 2, 1 + len(headers))
        for ri, row in enumerate(rows):
            rn = r + 1 + ri
            for ci, v in enumerate(row):
                c = ws.cell(row=rn, column=2 + ci, value=v)
                c.font = font_body()
                c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
            ws.row_dimensions[rn].height = max(24, 15 * max(math.ceil(disp_w(str(v)) / (GW[get_column_letter(2 + i)] - 2))
                                                           for i, v in enumerate(row)) + 6)
        r += 1 + len(rows) + 1

    head("一、这是什么")
    line("一套按电压等级 / 结构分版的物料计算模板。每张模板以一台真实计算单为锚点标定，默认值 = 锚点机；来新需求时只改变化的蓝格，"
         "下游整条计算链（匝数 → 铜重 → 铁心 → 油箱 → 油 → 损耗 / 阻抗 / 散热器 → 物料清单 → 材料成本）自动重算。")
    line("产出：材料成本（万元）= Σ 耗材实际耗料 × 单价 + Σ 组件合价，与工厂 COST 表「材料成本」同口径，对应 calc sheet 明细第 1 项"
         "「变压器直接成本」的底数。不含运费和加成点数——那是《货物清单分析表》的事。")

    head("二、三张模板怎么选")
    table(["模板", "写死的结构", "锚点机", "标定状态", "能信到什么程度"], [
        ("模板-35kV", "3柱铁心 · 线段内调压 · 有载 / 无励磁 · ONAN", "SZ20-10000/35（JSD 电磁计算单 + COST 表）",
         "已按计算单逐项标定（36 项）", "全链可用；换容量时橙色指数项是经验值"),
        ("模板-110kV", "3柱铁心 · 线段内调压 · 有载 / 无励磁 · ONAN/ONAF", "SF11-32000/115（只有 BOM 截图）",
         "仅按 BOM 总量标定（6 项）", "只有总量对得上；铁心、线圈、油箱参数多为反推，拿到计算单后必须重标"),
        ("模板-220kV", "5柱铁心 · 独立调压线圈 · 分节油箱 · ONAN/ONAF", "SFZ10-120000/230（计算单 DWG）",
         "已按计算单标定（46 项）", "重量链可用；组件价格、绝缘件 / 引线 / 铜排口径待补（单台依据）"),
    ], [16, 34, 34, 22, 40])

    head("三、三种操作")
    line("A. 局部数值更新 —— 例：35kV、12500kVA、低压 10kV 的询价", 21)
    line("1) 打开 模板-35kV → 另存为项目文件（不要直接在模板集上存）。2) 改「一、基本参数」蓝格：容量 12500、低压电压 10。"
         "3) 二区顶部「当前生效的手动覆盖」会显示还有几项覆盖在生效：逐项确认是否还适用（如锚点机的油箱尺寸、心柱净截面），不需要的清空。"
         "4) 三、四区核对匝数 / 损耗 / 阻抗 / 散热器组数是否合理，六、七区取物料和成本。")
    line("B. 局部替换 —— 例：高压套管换型号、散热器换大一号", 21)
    line("1) 五区「型号」列下拉选择，单重 / 油重 / 单价自动带出，合重 / 合油 / 合价和七区汇总联动。"
         "散热器例外：型号在二区「散热器型号」里选，五区该行和组数计算都跟着变。2) 数量默认按规则给"
         "（有载调压 1 套开关、非 ONAN 每组散热器 2 只风机…），可直接改。3) 组件库没有的型号：到「组件库」页加一行，回来下拉就能选到。"
         "4) 「数据状态」显示 缺重 / 缺价 / 缺重价 = 没有真值；七区「待补数据合计」> 0 时结果不完整，不能直接用于报价。")
    line("C. 结构大改 —— 例：3柱改 5柱、加独立调压线圈", 21)
    line("冷却方式（ONAN ↔ ONAN/ONAF）、调压方式（有载 ↔ 无励磁）、接法在「一、基本参数」里切换即可，数量和油箱长会跟着变。"
         "铁心柱数、有无独立调压线圈、油箱是否分节写死在模板里：在 scripts/tpl/spec.py 照现有声明加一条 Template，"
         "重跑 scripts/build_templates.py，工作簿里多一张模板页。不要在页面里硬插行去凑另一种结构。")

    head("四、颜色约定")
    line("蓝 = 输入 / 可改　　橙 = 可改，但只有单台依据或没有真值　　绿 = 引用其它页（组件库、价格表、散热器表）　　"
         "黑 = 本页公式　　红 = 待补。三、四区的「自动值 | 手动覆盖（蓝）| 采用值」：覆盖格留空用自动值，填了用你填的。")

    head("五、口径")
    line("实际耗料 = 净用量 + 工艺损耗量：硅钢片 5%、铜线 2%、油 10%、钢材 5%、绝缘件 25%（35kV 的 COST 表是手填 0.58t）。"
         "总重 = 器身 + 油箱及附件 + 总油；组部件没给单重的行不计入（看七区「缺重量的组部件」）。"
         "物料清单行名对齐《货物清单分析表》2.x（硅钢片、铜线、绝缘件、变压器油、钢材），算完抄过去。")

    head("六、用之前先补的")
    line("「价格表」：现在是 BOM 2026-12 价格 + 估算表参考价，按当期价格更新（蓝格），三张模板共用。"
         "「组件库」：多数组部件只有价格、没有单重；220kV 组件（开关、套管、储油柜、风机…）价格和重量都缺。"
         "220kV 的绝缘件 / 引线 / 铜排 / 钢板系数只有 DWG 一台依据（橙色）。110kV 模板拿到计算单后必须重标。")

    head("七、维护与回归")
    line("重新生成：zcode-python -X utf8 -I scripts\\build_templates.py reference\\30074H-10M-改型.xlsm 变压器计算表模板集.xlsx")
    line("回归检查：zcode-python -X utf8 -I scripts\\check_templates.py 变压器计算表模板集.xlsx reference\\30074H-10M-改型.xlsm"
         "　（三张模板锚点回放 + COST 表 2010 年价格回放 + 默认值 / 换容量 / 换部件 / 改组数 / 换冷却方式 / 手动覆盖 / 换调压方式 / 改价格表与组件库，"
         "每个用例 LibreOffice 重算后与纯 Python 逐格比对）")
    line("「校核记录」页是三台锚点机真值 ↔ 模板值的实时链接：模板页保持默认时全部通过；改过蓝格后出现「超差」是正常的。")
    _page(ws, 9, r, landscape=False)
    return ws


def write_checks(wb, maps):
    ws = wb.create_sheet(S_CHECK)
    setup_sheet(ws, title="校核记录｜三台锚点机的计算单真值 ↔ 模板默认值（实时链接）", last_col=9)
    for col, w in zip("BCDEFGHI", (14, 36, 14, 9, 34, 15, 10, 10)):
        ws.column_dimensions[col].width = w
    ws["B3"] = "「模板值」直接链接模板页的采用值。模板页保持默认（蓝格没改）时才能和真值对上；改过蓝格后出现「超差」是正常的。"
    ws["B3"].font = NOTE
    hdr = ["模板", "项目", "锚点真值", "容差", "真值来源", "模板值", "偏差", "判定"]
    hr = 5
    for i, h in enumerate(hdr):
        ws.cell(row=hr, column=2 + i, value=h)
    style_header_row(ws, hr, 2, 9)
    r = hr + 1
    judge_all = []
    for t in spec.TEMPLATES:
        row_of, cells = maps[t.tid]
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=9)
        c = ws.cell(row=r, column=2, value=f"{t.sheet}　{t.title}　——　{t.status}")
        c.font, c.fill = font_subheader(), fill_total()
        for cc in range(2, 10):
            ws.cell(row=r, column=cc).fill = fill_total()
        r += 1
        first = r
        for name, truth, src, key, fmt in t.anchor:
            ref = cells.get(key) or f"$E${row_of[key]}"
            ws.cell(row=r, column=2, value=t.sheet).font = font_body()
            ws.cell(row=r, column=3, value=name).font = font_body()
            d = ws.cell(row=r, column=4, value=truth)
            d.number_format, d.font, d.alignment = FMT_OF.get(fmt, "#,##0.00##"), font_body(), align_number()
            e = ws.cell(row=r, column=5, value=0 if key in EXACT else 0.02)
            e.number_format, e.font, e.alignment = "0%", font_caption(), align_number()
            ws.cell(row=r, column=6, value=src).font = font_caption()
            g = ws.cell(row=r, column=7, value=f"='{t.sheet}'!{ref}")
            g.number_format, g.font, g.alignment = FMT_OF.get(fmt, "#,##0.00##"), font_body(), align_number()
            h = ws.cell(row=r, column=8, value=f'=IF(OR($G{r}="",$D{r}=0),"",$G{r}/$D{r}-1)')
            h.number_format, h.font, h.alignment = "+0.00%;-0.00%", font_body(), align_number()
            i = ws.cell(row=r, column=9, value=f'=IF($G{r}="","无值",IF(ABS($G{r}-$D{r})<=$E{r}*ABS($D{r}),"通过","超差"))')
            i.font, i.alignment = font_body(), Alignment(horizontal="center", vertical="center")
            for cc in (2, 3, 6):
                ws.cell(row=r, column=cc).alignment = Alignment(horizontal="left", vertical="center")
            r += 1
        last = r - 1
        rng = f"I{first}:I{last}"
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'$I{first}="通过"'], fill=CF_POSITIVE_FILL, font=CF_POSITIVE_FONT))
        ws.conditional_formatting.add(rng, FormulaRule(formula=[f'$I{first}<>"通过"'], fill=CF_NEGATIVE_FILL, font=CF_NEGATIVE_FONT))
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=8)
        c = ws.cell(row=r, column=2, value=f'=COUNTIF({rng},"通过")&" 项通过 / "&COUNTIF({rng},"超差")&" 项超差 / 共 {len(t.anchor)} 项"')
        c.font, c.alignment = font_body(), Alignment(horizontal="right", vertical="center")
        r += 2
        judge_all.append(rng)
    rng_all = f"I{hr + 1}:I{r - 1}"
    c = ws.cell(row=r, column=2, value="整体")
    c.font = font_subheader()
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
    c = ws.cell(row=r, column=3, value=f'=IF(COUNTIF({rng_all},"超差")=0,"锚点回放：全部通过","锚点回放：有 "&COUNTIF({rng_all},"超差")&" 项超差")')
    c.font = PASS_FONT
    c.alignment = Alignment(horizontal="left", vertical="center")
    status = f"C{r}"
    r += 1
    _page(ws, 9, r)
    return status


def main():
    T = catalog.read_tables(REF_PATH)
    print(f"tables: core {len(T['core'])} rows, loss {len(T['loss'])} rows x {len(T['grades'])} grades, radiator {len(T['rad'])} rows")
    wb = Workbook()
    wb.remove(wb.active)
    write_guide(wb)
    R = catalog.write_data_sheets(wb, T)
    maps = {}
    for i, t in enumerate(spec.TEMPLATES):             # 页序：使用说明 | 三张模板 | 校核记录 | 数据页
        ws = wb.create_sheet(t.sheet, 1 + i)
        blocks.setup(ws, t)
        s = blocks.build(ws, t, R)
        maps[t.tid] = (s.row_of, s.cells)
        _page(ws, 14, s.row)
    status = write_checks(wb, maps)
    wb._sheets.insert(1 + len(spec.TEMPLATES), wb._sheets.pop(wb.sheetnames.index(S_CHECK)))
    wb.active = 1
    wb.save(OUT_PATH)
    print("saved", OUT_PATH)

    for cmd in ("recalc", "audit"):
        proc = subprocess.run([sys.executable, "-X", "utf8", XLSX_PY, cmd, OUT_PATH], capture_output=True, text=True,
                              encoding="utf-8", errors="replace")
        try:
            js = json.loads(proc.stdout)
        except ValueError:
            js = {}
        bad = js.get("total_errors") or js.get("error_count")
        print(f"{cmd}: status={js.get('status', 'ok')} errors={bad}")
        if proc.returncode or bad:
            raise SystemExit(f"{cmd} failed: {proc.stdout[-600:]} {proc.stderr[-400:]}")

    # 回放锚点：读重算后的值
    wbv = load_workbook(OUT_PATH, data_only=True)
    ok = True
    for t in spec.TEMPLATES:
        row_of, cells = maps[t.tid]
        ws = wbv[t.sheet]
        fails = []
        for name, truth, src, key, fmt in t.anchor:
            got = ws[cells.get(key) or f"$E${row_of[key]}"].value
            tol = 0 if key in EXACT else 0.02 * abs(truth)
            if got is None or abs(got - truth) > tol + 1e-9:
                fails.append((name, truth, got))
        errs = [f"{c.coordinate}={c.value}" for row in wbv[t.sheet].iter_rows() for c in row
                if isinstance(c.value, str) and c.value.startswith("#")]
        ok &= not fails and not errs
        print(f"[{'PASS' if not fails and not errs else 'FAIL'}] {t.sheet}: {len(t.anchor) - len(fails)}/{len(t.anchor)} 项在容差内; "
              f"公式错误 {len(errs)} {errs[:5]}")
        for f_ in fails:
            print("        超差:", f_)
    print("校核记录整体状态:", wbv[S_CHECK][status].value)
    errs = [f"{c.coordinate}={c.value}" for wsn in wbv.sheetnames for row in wbv[wsn].iter_rows() for c in row
            if isinstance(c.value, str) and c.value.startswith("#")]
    print("全簿公式错误:", errs[:10])
    raise SystemExit(0 if ok and not errs else 1)


if __name__ == "__main__":
    main()
