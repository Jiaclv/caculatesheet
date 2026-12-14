# -*- coding: utf-8 -*-
"""
生成《货物清单分析表.xlsx》—— 单台 BOM 成本表 + 报价加成（calc sheet 口径）

数据来源：经理提供的模板截图（SF11-32000/115-10.5）
报价口径：Kenny 11-27 会议 —— 工厂价是公司成本（cost），不是客户价；
          报价 = 工厂成本 + 员工 + 房租 + 集团 PMO 办公费用 + 保险 + 利息 + 风险系数 + 利润（按点数）

用法：
    py -3 -X utf8 -I build_bom_sheet.py [输出.xlsx]     生成 + 重算 + 审计 + 补标记
    py -3 -X utf8 -I build_bom_sheet.py --reflag <文件> 只补回 ignoredErrors 标记
"""
import json
import math
import os
import re
import subprocess
import sys
import unicodedata
import zipfile

import openpyxl
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

XLSX_SKILL_DIR = os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "vendor", "zcode-xlsx", "0.2.10", "skills", "xlsx"))   # 固化依赖，来源见 README.md
XLSX_PY = os.path.join(XLSX_SKILL_DIR, "xlsx.py")
for _sub in (XLSX_SKILL_DIR, os.path.join(XLSX_SKILL_DIR, "templates")):
    if _sub not in sys.path:
        sys.path.insert(0, _sub)

from base import (  # noqa: E402
    CF_WARNING_FILL, CF_WARNING_FONT, FONT_NAME, HEADER_BOLD, PRIMARY, FORMATS,
    align_number, align_text, auto_fit_columns, auto_fit_row_heights,
    fill_total, font_body, font_caption, setup_sheet, style_data_row, style_header_row, style_total_row,
)

OUT_DEFAULT = r"D:\电力\caculatesheet\货物清单分析表.xlsx"
SHEET = "货物清单分析表"

FIRST_COL, LAST_COL = 2, 10          # B..J
COL = dict(no=2, name=3, origin=4, maker=5, unit=6, qty=7, price=8, amount=9, note=10)
HEADERS = ["序号", "组部件材料项目名称", "原产地", "制造商", "单位", "数量", "单价", "合价", "备注"]
FMT_QTY, FMT_MONEY = "#,##0.####", "0.0000"

# 表头信息：(标签, 值, 数字格式) × 4 组，占 B..I
INFO = [
    [("型号", "SF11-32000/115-10.5", None), ("短路阻抗 UK", 0.105, "0.0%"),
     ("P0 (kW)", 24.9, "0.0"), ("PK (kW)", 124.5, "0.0")],
    [("外尺寸", "≈6400×3600×5400", None), ("总重", "≈49.9 t", None),
     ("台数", 1, "0"), ("金额单位", "万元", None)],
]

# 明细行：(序号, 名称, 原产地, 制造商, 单位, 数量, 单价, 备注, 原模板黄底标记位置)
SECTION1 = "1、单台本体及组部件"
ITEMS1 = [
    ("1.1", "高压套管BRDLW-126/630-4", "江苏", "", "支/台", 3, 0.83, "", None),
    ("1.2", "低压套管BFWC-24/2000-4", "江苏", "", "支/台", 3, 0.2, "", None),
    ("1.3", "高压中性点套管BRDLW-126/630-4", "江苏", "", "支/台", 1, 0.83, "", None),
    ("1.4", "储油柜(胶囊式)", "江苏", "", "套/台", 1, 2.0, "", None),
    ("1.5", "本体油位计 YZF3-250", "辽宁", "", "台/台", 1, 0.056, "", None),
    ("1.6", "本体气体继电器(QJ4-50)", "辽宁", "", "套/台", 1, 0.1, "", None),
    ("1.7", "吸湿器(XS2-1.0)", "辽宁", "沈阳同盟", "台/台", 1, 0.096, "", None),
    ("1.8", "压力释放装置(YSF9-55/50DKJ)", "", "", "套/台", 1, 0.15, "", None),
    ("1.9", "油面温控器(BW-303A)", "", "", "台/台", 2, 0.15, "", None),
    ("1.10", "绕组温控器", "", "", "套/台", 1, 0.38, "", None),
    ("1.11", "变压器端子接线箱", "江苏", "江苏华辰", "套/台", 1, 0.5, "", None),
    ("1.12", "铁心接地引下线及套管", "河北", "河间亚辰", "套/台", 1, 0.1, "", None),
    ("1.13", "风冷控制箱及风机", "江苏", "华辰配套", "套/台", 1, 4.0, "", "name"),
    ("1.14", "密封件", "江苏", "南通神马", "套/台", 1, 0.3, "", None),
    ("1.15", "各种阀门", "河北", "河间亚辰", "套/台", 1, 0.3, "", None),
    ("1.16", "铭牌、标示牌和警示牌", "江苏", "江苏华辰", "套/台", 1, 0.02, "", None),
    ("1.17", "用于组部件与控制柜和端子接线箱的全部应有的连接电缆", "江苏", "江苏华辰", "套/台", 1, 0.2, "", None),
]
SPARE = ("", "", "", "", "套/台", None, 0.5, "备用行（原模板空白项）", None)
ITEMS1_TAIL = [
    ("1.32", "无载调压开关 MSG", "浙江", "浙江腾龙", "台/台", 1, 2.0, "", None),
    ("1.33", "散热器", "江苏", "常州岳欣", "组/台", 6, 0.5, "", "qty"),
]
SUB1 = "单台本体及组部件 小计"
SECTION2 = "2、单台主要材料"
ITEMS2 = [
    ("2.1", "硅钢片", "上海", "宝武钢", "吨/台", 17.95, 1.2, "", "qty"),
    ("2.2", "扁铜线", "江苏", "江苏华辰", "吨/台", 5.04, 8.2, "", "qty"),
    ("2.3", "绝缘纸板", "湖南", "邵阳电工", "吨/台", 0.6, 2.0, "", "qty"),      # 2.3 与下一行共用序号
    ("", "绝缘成型件", "江苏", "江苏华辰", "套/台", 0.12, 2.5, "", "qty"),
    ("2.4", "变压器油", "中石化", "中国石化润滑油公司", "吨/台", 10.5, 0.9, "", None),
    ("2.5", "钢材", "上海", "宝钢", "吨/台", 8.69, 1.2, "", "qty"),
]
SUB2 = "单台主要材料 小计"
OTHER_COMP = ("", "单台其它组件材料", "", "", "套/台", None, 0.5, "", None)
COST, COST_NOTE = "单台工厂成本合计", "工厂价是我们的 cost，不是客户价"
SECTION3 = "3、单台报价加成（按点数）"
MARKUPS = [
    ("3.1", "员工费用", "", "", "%", None, None, "金额 = 单台工厂成本 × 点数", None),
    ("3.2", "房租", "", "", "%", None, None, "", None),
    ("3.3", "集团 PMO 办公费用", "", "", "%", None, None, "", None),
    ("3.4", "保险", "", "", "%", None, None, "", None),
    ("3.5", "利息", "", "", "%", None, None, "", None),
    ("3.6", "风险系数", "", "", "%", None, None, "", None),
    ("3.7", "利润", "", "", "%", None, None, "", None),
]
OTHER_FEE = "单台其他费用（加成合计）"
QUOTE = "单台含税报价"
TOTAL, TOTAL_NOTE = "总价", "单台含税报价 × 台数"

SIGNATURE = "制表：                    审核：                    批准：                    日期："
NOTES = [
    "注 1：金额单位为万元（原模板未注明，按数值量级推定，请核对）。数量、单价、加成点数为手工输入；合价、小计、报价行均为公式。",
    "注 2：浅黄底为原模板标记的耗材量项（硅钢片、扁铜线、绝缘件、变压器油、钢材、散热器、风冷控制箱及风机），"
    "随设计方案变化，可由《变压器耗材量快速估算表》估算后填入。",
    "注 3：原模板「单台含税报价」为 106.9547，与其明细逐项相加 101.6680 不一致，且序号缺 1.18–1.31；"
    "本表以公式重算为准，差异原因待核实。",
    "注 4：报价口径（11-27 会议）：工厂价是公司的成本，不是客户价；报价 = 单台工厂成本 + 员工 + 房租 + 集团 PMO 办公费用 "
    "+ 保险 + 利息 + 风险系数 + 利润，各点数按单台工厂成本计取，待按 calc sheet 填写；报价经签批后方可发客户。",
    "注 5：原模板无增值税行，默认工厂价为含税价；如工厂报价未含税，需另加增值税。",
]

HIGHLIGHT = PatternFill("solid", fgColor=CF_WARNING_FILL.bgColor.rgb)   # 原模板黄底标记


def _disp_w(text):
    return sum(1.7 if unicodedata.east_asian_width(ch) in ("W", "F") else 1 for ch in text)


def inject_ignored_errors(path, sqref):
    """写入 <ignoredErrors>：序号是形如 1.10 的文本，避免 Excel 满屏绿三角。openpyxl 不支持，手工补。"""
    tmp = path + ".tmp"
    tail = r"<(smartTags|drawing|legacyDrawingHF|legacyDrawing|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b"
    try:
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for info in zin.infolist():
                data = zin.read(info.filename)
                if re.fullmatch(r"xl/worksheets/sheet1\.xml", info.filename):
                    xml = re.sub(r"<ignoredErrors>.*?</ignoredErrors>", "", data.decode("utf-8"), flags=re.S)
                    block = f'<ignoredErrors><ignoredError sqref="{sqref}" numberStoredAsText="1"/></ignoredErrors>'
                    m = re.search(tail, xml)
                    xml = xml[:m.start()] + block + xml[m.start():] if m else xml.replace("</worksheet>", block + "</worksheet>")
                    data = xml.encode("utf-8")
                zout.writestr(info, data)
        os.replace(tmp, path)
    except BaseException:
        if os.path.exists(tmp):
            os.remove(tmp)
        raise


def build(out_path):
    wb = Workbook()
    ws = wb.active
    ws.title = SHEET
    setup_sheet(ws, title=SHEET, last_col=LAST_COL)
    font_section = Font(name=FONT_NAME, size=12, bold=HEADER_BOLD, color=PRIMARY)
    center = Alignment(horizontal="center", vertical="center")

    # ---- 表头信息（行 3–4）----
    units_ref, r = None, 3
    for info_row in INFO:
        ws.row_dimensions[r].height = 22
        c = FIRST_COL
        for label, value, fmt in info_row:
            lc = ws.cell(row=r, column=c, value=label)
            lc.font, lc.alignment = font_caption(), Alignment(horizontal="right", vertical="center")
            vc = ws.cell(row=r, column=c + 1, value=value)
            vc.font, vc.alignment = font_body(), Alignment(horizontal="left", vertical="center", indent=1)
            if fmt:
                vc.number_format = fmt
            if label == "台数":
                units_ref = vc.coordinate
            c += 2
        r += 1

    # ---- 列头（行 5）----
    r_hdr = r
    for i, h in enumerate(HEADERS):
        ws.cell(row=r_hdr, column=FIRST_COL + i, value=h)
    style_header_row(ws, r_hdr, FIRST_COL, LAST_COL)

    item_rows, markup_rows = [], []

    def write_item(r, item, idx, pct=False):
        no, name, origin, maker, unit, qty, price, note, flag = item
        for key, val in (("no", no), ("name", name), ("origin", origin), ("maker", maker), ("unit", unit), ("note", note)):
            if val:
                ws.cell(row=r, column=COL[key], value=val)
        ws.cell(row=r, column=COL["qty"], value=qty)
        ws.cell(row=r, column=COL["price"], value=price)
        for key in ("no", "origin", "maker", "unit"):
            ws.cell(row=r, column=COL[key]).alignment = center
        for key in ("name", "note"):
            ws.cell(row=r, column=COL[key]).alignment = align_text()
        for key in ("qty", "price", "amount"):
            ws.cell(row=r, column=COL[key]).alignment = align_number()
        style_data_row(ws, r, FIRST_COL, LAST_COL, idx)
        ws.cell(row=r, column=COL["note"]).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.cell(row=r, column=COL["qty"]).number_format = FORMATS["percentage"] if pct else FMT_QTY
        for key in ("price", "amount"):
            ws.cell(row=r, column=COL[key]).number_format = FMT_MONEY
        if flag == "qty":
            ws.cell(row=r, column=COL["qty"]).fill = HIGHLIGHT
        elif flag == "name":
            ws.cell(row=r, column=COL["name"]).fill = HIGHLIGHT

    def write_section(r, text):
        ws.cell(row=r, column=COL["name"], value=text)
        for c in range(FIRST_COL, LAST_COL + 1):
            cell = ws.cell(row=r, column=c)
            cell.fill, cell.font = fill_total(), font_section
            cell.alignment = Alignment(horizontal="left", vertical="center")
        ws.row_dimensions[r].height = 22

    def write_total(r, label, note=""):
        ws.cell(row=r, column=COL["name"], value=label)
        if note:
            ws.cell(row=r, column=COL["note"], value=note)
        style_total_row(ws, r, FIRST_COL, LAST_COL)
        ws.cell(row=r, column=COL["name"]).alignment = align_text()
        ws.cell(row=r, column=COL["note"]).alignment = Alignment(horizontal="left", vertical="center", indent=1)
        amt = ws.cell(row=r, column=COL["amount"])
        amt.alignment, amt.number_format = align_number(), FMT_MONEY

    # ---- 明细与合计（先写静态内容，公式在自动列宽/行高之后再写）----
    r, idx = r_hdr + 1, 0
    write_section(r, SECTION1); r += 1
    s1_first = r
    for it in ITEMS1 + [SPARE] + ITEMS1_TAIL:
        write_item(r, it, idx); item_rows.append(r); idx += 1; r += 1
    s1_last = r - 1
    r_sub1 = r; write_total(r, SUB1); r += 1

    write_section(r, SECTION2); r += 1
    s2_first = r
    for it in ITEMS2:
        write_item(r, it, idx); item_rows.append(r)
        idx += 1 if it[0] else 0            # 2.3 的第二行与首行同底色，配合竖向合并
        r += 1
    s2_last = r - 1
    ws.merge_cells(start_row=s2_first + 2, start_column=COL["no"], end_row=s2_first + 3, end_column=COL["no"])
    r_sub2 = r; write_total(r, SUB2); r += 1

    write_item(r, OTHER_COMP, idx); item_rows.append(r); idx += 1; r += 1
    r_other = r - 1
    r_cost = r; write_total(r, COST, COST_NOTE); r += 1

    write_section(r, SECTION3); r += 1
    m_first = r
    for it in MARKUPS:
        write_item(r, it, idx, pct=True); item_rows.append(r); markup_rows.append(r); idx += 1; r += 1
    m_last = r - 1
    r_fee = r; write_total(r, OTHER_FEE); r += 1
    r_quote = r; write_total(r, QUOTE); r += 1
    r_total = r; write_total(r, TOTAL, TOTAL_NOTE); r += 1

    # ---- 列宽 / 行高 ----
    auto_fit_columns(ws, min_width=8, max_width=28, header_row=r_hdr, data_start_row=r_hdr + 1)
    # 自动列宽后手动定宽：C 名称（长型号不折行）、D 表头标签“短路阻抗 UK”、E 最长制造商、J 最长备注、H/I 金额留白
    for letter, want in (("C", 32), ("D", 13), ("E", 21), ("H", 11), ("I", 11), ("J", 32)):
        dim = ws.column_dimensions[letter]
        dim.width = max(dim.width or 0, want)
    auto_fit_row_heights(ws, header_row=r_hdr, data_start_row=r_hdr + 1, data_end_row=r_total)

    # ---- 公式 ----
    for rr in item_rows:
        ws.cell(row=rr, column=COL["amount"]).value = f'=IF(OR(G{rr}="",H{rr}=""),"",ROUND(G{rr}*H{rr},4))'
    for rr in markup_rows:
        ws.cell(row=rr, column=COL["amount"]).value = f'=IF(G{rr}="","",ROUND($I${r_cost}*G{rr},4))'
    ws.cell(row=r_sub1, column=COL["amount"]).value = f"=SUM(I{s1_first}:I{s1_last})"
    ws.cell(row=r_sub2, column=COL["amount"]).value = f"=SUM(I{s2_first}:I{s2_last})"
    ws.cell(row=r_cost, column=COL["amount"]).value = f"=ROUND(SUM(I{r_sub1},I{r_sub2},I{r_other}),4)"
    ws.cell(row=r_fee, column=COL["amount"]).value = f"=SUM(I{m_first}:I{m_last})"
    ws.cell(row=r_quote, column=COL["amount"]).value = f"=ROUND(SUM(I{r_cost},I{r_fee}),4)"
    ws.cell(row=r_total, column=COL["amount"]).value = f"=ROUND(I{r_quote}*{units_ref},4)"
    n, cnt = len(markup_rows), f"COUNT(G{m_first}:G{m_last})"
    ws.cell(row=r_quote, column=COL["note"]).value = (
        f'=IF({cnt}=0,"未填点数：仅为工厂成本",IF({cnt}<{n},"点数已填 "&{cnt}&"/{n}，未填齐","点数已填齐，待签批"))')

    # 点数未填齐 → 报价单元格 amber 提醒；点数只接受 0–100%
    ws.conditional_formatting.add(
        f"I{r_quote}:I{r_total}",
        FormulaRule(formula=[f"COUNT($G${m_first}:$G${m_last})<{n}"], fill=CF_WARNING_FILL, font=CF_WARNING_FONT))
    dv = DataValidation(type="decimal", operator="between", formula1="0", formula2="1", allow_blank=True)
    dv.showInputMessage, dv.showErrorMessage = True, True
    dv.promptTitle, dv.prompt = "加成点数", "按单台工厂成本的百分比填写，例如 3%。"
    dv.errorTitle, dv.error = "加成点数", "请输入 0%–100% 之间的百分比，例如 3% 或 0.03。"
    ws.add_data_validation(dv)
    dv.add(f"G{m_first}:G{m_last}")

    # ---- 签批行与说明 ----
    r = r_total + 2
    ws.merge_cells(start_row=r, start_column=FIRST_COL, end_row=r, end_column=LAST_COL)
    c = ws.cell(row=r, column=FIRST_COL, value=SIGNATURE)
    c.font, c.alignment = font_body(), Alignment(horizontal="left", vertical="center")
    ws.row_dimensions[r].height = 28
    r += 2
    total_w = sum(ws.column_dimensions[get_column_letter(ci)].width for ci in range(FIRST_COL, LAST_COL + 1))
    for text in NOTES:
        ws.merge_cells(start_row=r, start_column=FIRST_COL, end_row=r, end_column=LAST_COL)
        c = ws.cell(row=r, column=FIRST_COL, value=text)
        c.font = font_caption()
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        ws.row_dimensions[r].height = math.ceil(_disp_w(text) / (total_w * 0.95)) * 14 + 8
        r += 1
    last_row = r - 1

    # ---- 视图 / 打印 ----
    ws.freeze_panes = f"A{r_hdr + 1}"
    ws.print_area = f"B2:{get_column_letter(LAST_COL)}{last_row}"
    ws.print_title_rows = f"{r_hdr}:{r_hdr}"
    ws.page_setup.orientation = "portrait"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.print_options.horizontalCentered = True
    wb.properties.creator = "Z.ai"
    wb.save(out_path)
    return out_path


def flag_range(path):
    """ignoredErrors 的作用范围：列头下一行到最后一行。只读模式也必须 close()，否则句柄占着文件，后面无法替换。"""
    wb = openpyxl.load_workbook(path, read_only=True)
    try:
        ws = wb[SHEET]
        hdr = next(c.row for (c,) in ws.iter_rows(min_col=2, max_col=2) if c.value == "序号")
        return f"B{hdr + 1}:B{ws.max_row}"
    finally:
        wb.close()


def finalize(path):
    """重算 + 审计后补回 ignoredErrors。注意：recalc 和 audit 都会让 LibreOffice 重新保存文件并冲掉该标记，
    所以标记必须放在最后；之后的 scan / validate / inspect 是只读的，可以随便跑。"""
    for cmd in ("recalc", "audit"):
        proc = subprocess.run([sys.executable, "-X", "utf8", XLSX_PY, cmd, path], capture_output=True,
                              text=True, encoding="utf-8", errors="replace")
        try:
            js = json.loads(proc.stdout)
        except ValueError:
            js = {}
        bad = js.get("total_errors") or js.get("error_count")
        print(f"{cmd}: status={js.get('status', 'ok')} errors={bad}")
        if proc.returncode or bad:
            raise SystemExit(f"{cmd} failed: {proc.stdout[-400:]} {proc.stderr[-400:]}")
    inject_ignored_errors(path, flag_range(path))


if __name__ == "__main__":
    if len(sys.argv) >= 3 and sys.argv[1] == "--reflag":
        inject_ignored_errors(sys.argv[2], flag_range(sys.argv[2]))
    else:
        finalize(build(sys.argv[1] if len(sys.argv) > 1 else OUT_DEFAULT))
