# -*- coding: utf-8 -*-
"""数据页：从工厂参考件读四张查表，连同组件库、价格表写进模板集，并给出各表的区域名。

R 是「区域名字 → 带页名的绝对区域」的字典，模板页的公式和 model.py 的查表都靠它对齐。
"""
import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.properties import PageSetupProperties

from base import NEUTRAL_600, align_number, setup_sheet, style_data_row, style_header_row

from .sheet_builder import INPUT_FONT, NOTE_FONT
from .spec import CATALOG, CONSERVATORS, PRICES

S_CORE, S_LOSS, S_RAD, S_CONS, S_CAT, S_PRICE = "铁心数据表", "硅钢片损耗表", "散热器表", "储油柜规格", "组件库", "价格表"

# 散热器表里追加的型号（220kV DWG 第 5 页）：(型号, 中心距, 片数, 自冷面积, 风冷面积, 自重, 油重)
RAD_EXTRA = [("PC2200-26/520", 2000, 26, None, 35.8, 515.0, 81.25)]


def q(sheet):
    return f"'{sheet}'"


def rng(sheet, col, first, last):
    return f"{q(sheet)}!${col}${first}:${col}${last}"


def read_tables(ref_path):
    """读工厂参考件的三张查表（与 build_estimator.py 同口径），返回给 model.py 用的纯数据。"""
    ref = openpyxl.load_workbook(ref_path, data_only=True)
    ws = ref["铁心数据表"]
    core, r = [], 2
    while isinstance(ws.cell(row=r, column=1).value, (int, float)):
        d, b, c, n, o = (ws.cell(row=r, column=i).value for i in range(1, 6))
        ac, ay, ay5, cw = (ws.cell(row=r, column=i).value for i in (9, 10, 11, 12))
        if all(isinstance(v, (int, float)) for v in (d, ac, cw)):
            core.append((d, b, c, n, o, ac, ay, ay5 or 0, cw))
        r += 1

    ws = ref["硅钢片性能数据表"]
    grades = [ws.cell(row=1, column=c).value for c in range(2, 26, 2)]
    loss, r = [], 7
    while isinstance(ws.cell(row=r, column=1).value, (int, float)):
        vals = [ws.cell(row=r, column=c).value for c in range(2, 26, 2)]
        if all(isinstance(v, (int, float)) for v in vals):
            loss.append((ws.cell(row=r, column=1).value, vals))
        r += 1

    ws = ref["535散热器"]
    rad, center, r = [], None, 2
    while r <= ws.max_row:
        idx, c, fins = (ws.cell(row=r, column=i).value for i in (1, 2, 3))
        if isinstance(idx, (int, float)) and isinstance(ws.cell(row=r, column=6).value, (int, float)):
            center = c if c is not None else center          # 中心距只在每组第一行写
            ss, sf, w, oil, geo = (ws.cell(row=r, column=i).value for i in (4, 5, 6, 7, 8))
            rad.append([f"PC-{int(center)}-{int(fins)}片", int(center), int(fins),
                        None if ss is None else round(ss, 2), None if sf is None else round(sf, 2),
                        round(w, 2), round(oil, 2), geo])      # 与页面显示的 2 位小数一致
        r += 1
    for row in RAD_EXTRA:
        rad.append(list(row) + [None])
    return dict(core=core, grades=grades, loss=loss, rad=rad, cons=list(CONSERVATORS))


def _table(ws, start_row, headers, rows, col_start=2):
    last_col = col_start + len(headers) - 1
    for i, h in enumerate(headers):
        ws.cell(row=start_row, column=col_start + i, value=h)
    style_header_row(ws, start_row, col_start, last_col)
    for ri, row in enumerate(rows):
        rn = start_row + 1 + ri
        for ci, v in enumerate(row):
            ws.cell(row=rn, column=col_start + ci, value=v)
        style_data_row(ws, rn, col_start, last_col, ri)
    return start_row + 1, start_row + len(rows)


def _widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w
    ws.page_setup.orientation = "landscape"              # 数据页打印：横向、缩到一页宽
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)


def write_data_sheets(wb, T):
    """写六个数据页，返回区域名字典 R。"""
    R = {}

    # ---- 铁心数据表 ----
    ws = wb.create_sheet(S_CORE)
    setup_sheet(ws, title="铁心数据表（源自 30074H-10M，φ340～φ1600）", last_col=11)
    ws.row_dimensions[3].height = 18
    ws["B3"] = "截面积 / 角重均为叠片系数 f=1 的几何值；模板按直径线性插值。「半截面轭」是 5 柱铁心用的上轭截面。"
    ws["B3"].font = NOTE_FONT
    rows = [(d, b, c, n, o, round(ac, 2), round(ay, 2) if isinstance(ay, (int, float)) else None,
             round(ay5, 2) if ay5 else None, round(cw, 2)) for (d, b, c, n, o, ac, ay, ay5, cw) in T["core"]]
    a, b = _table(ws, 4, ["铁心直径 D (mm)", "纸筒内径 (mm)", "撑条数", "级数", "油道数", "心柱截面积 f=1 (cm²)",
                          "D型轭截面积 f=1 (cm²)", "半截面轭 f=1 (cm²，5柱用)", "角重 f=1 (kg)"], rows)
    R["CORE_D"], R["CORE_AC"], R["CORE_AY5"], R["CORE_CW"] = (rng(S_CORE, c, a, b) for c in "BGIJ")
    R["core_n"] = len(rows)
    _widths(ws, dict(zip("BCDEFGHIJ", (16, 14, 10, 10, 10, 20, 20, 20, 14))))
    ws.freeze_panes, ws.sheet_properties.tabColor = "C5", NEUTRAL_600

    # ---- 硅钢片损耗表 ----
    ws = wb.create_sheet(S_LOSS)
    n = len(T["grades"])
    last_col = get_column_letter(2 + n)
    setup_sheet(ws, title="硅钢片单位铁损表（W/kg，50Hz，源自 30074H-10M）", last_col=2 + n)
    ws.row_dimensions[3].height = 18
    ws["B3"] = "按磁通密度线性插值；牌号须与下面列名一致，查不到时取第 1 列。B30P105 等 2010 年后的牌号不在表里，请在模板页覆盖「单位铁损」。"
    ws["B3"].font = NOTE_FONT
    ws.cell(row=4, column=2, value="磁通密度 B (T)")
    for i, g in enumerate(T["grades"]):
        ws.cell(row=4, column=3 + i, value=g)
    style_header_row(ws, 4, 2, 2 + n)
    for ri, (bv, vals) in enumerate(T["loss"]):
        rn = 5 + ri
        c = ws.cell(row=rn, column=2, value=bv)
        c.number_format = "0.00"
        for ci, v in enumerate(vals):
            ws.cell(row=rn, column=3 + ci, value=v).number_format = "0.000"
        style_data_row(ws, rn, 2, 2 + n, ri)
        for cc in range(2, 3 + n):
            ws.cell(row=rn, column=cc).alignment = align_number()
    loss_last = 4 + len(T["loss"])
    R["LOSS_B"] = rng(S_LOSS, "B", 5, loss_last)
    R["LOSS_TBL"] = f"{q(S_LOSS)}!$B$5:${last_col}${loss_last}"
    R["LOSS_GRADES"] = f"{q(S_LOSS)}!$C$4:${last_col}$4"
    ws.column_dimensions["B"].width = 16
    for i in range(n):
        ws.column_dimensions[get_column_letter(3 + i)].width = 11
    ws.freeze_panes, ws.sheet_properties.tabColor = "C5", NEUTRAL_600

    # ---- 散热器表 ----
    ws = wb.create_sheet(S_RAD)
    setup_sheet(ws, title="散热器规格表（PC 型 535 片距，源自 30074H-10M；末行为 220kV DWG 型号）", last_col=9)
    ws.row_dimensions[3].height = 18
    ws["B3"] = "型号 = PC-中心距-片数。模板页按型号精确匹配取面积、自重、油重。"
    ws["B3"].font = NOTE_FONT
    rows = [(m, c, f, ss, sf, round(w, 2), round(oil, 2), geo) for (m, c, f, ss, sf, w, oil, geo) in T["rad"]]
    a, b = _table(ws, 4, ["型号", "中心距 (mm)", "片数", "自冷散热面积 (m²)", "风冷散热面积 (m²)", "自重 (kg)",
                          "油重 (kg)", "几何面积 (m²)"], rows)
    for rn in range(a, b + 1):
        for cc in range(2, 10):
            ws.cell(row=rn, column=cc).alignment = align_number()
    R["RAD_KEY"], R["RAD_S"], R["RAD_F"], R["RAD_W"], R["RAD_OIL"] = (rng(S_RAD, c, a, b) for c in "BEFGH")
    _widths(ws, dict(zip("BCDEFGHI", (20, 12, 8, 16, 16, 10, 10, 14))))
    ws.freeze_panes, ws.sheet_properties.tabColor = "C5", NEUTRAL_600

    # ---- 储油柜规格 ----
    ws = wb.create_sheet(S_CONS)
    setup_sheet(ws, title="储油柜规格表（前 10 行源自 30074H-10M；第 11 行为 220kV DWG）", last_col=6)
    rows = [(i + 1, f"φ{spec}", w, oil, "30074H-10M" if i < 10 else "SFZ10-120000/230 DWG（成套重 2600，油重×1.4=2586）")
            for i, (spec, w, oil) in enumerate(T["cons"])]
    a, b = _table(ws, 4, ["序号", "规格 (φ×L)", "自重 (kg)", "油重 (kg)", "来源"], rows)
    R["cons_first"] = a
    _widths(ws, dict(zip("BCDEF", (8, 16, 12, 12, 52))))
    ws.sheet_properties.tabColor = NEUTRAL_600

    # ---- 组件库 ----
    ws = wb.create_sheet(S_CAT)
    setup_sheet(ws, title="组件库（型号、单重、油重、单价；蓝格可改，新增型号直接加行）", last_col=10)
    ws.row_dimensions[3].height = 30
    ws["B3"] = ("型号名全表唯一。单重 / 油重 / 单价留空 = 没有真值，模板页会标「待补」。"
                "价格来源不一（COST 2010 / BOM 2026-12），请按当期价格更新后再用于报价。")
    ws["B3"].font = NOTE_FONT
    cats, order = {}, []
    for row in CATALOG:
        if row[0] not in cats:
            cats[row[0]] = []
            order.append(row[0])
        cats[row[0]].append(row)
    rows, cat_rng, rn = [], {}, 5
    for cat in order:
        first = rn
        for (_, model, vcls, unit, w, oil, price, src, note) in cats[cat]:
            if w == "link":
                i = next(k for k, (spec, _, _) in enumerate(T["cons"]) if f"φ{spec}" == model)
                w, oil = f"={q(S_CONS)}!$D${R['cons_first'] + i}", f"={q(S_CONS)}!$E${R['cons_first'] + i}"
            rows.append((cat, model, "通用" if vcls == "通用" else f"{vcls}kV", unit, w, oil, price, src, note))
            rn += 1
        cat_rng[cat] = (first, rn - 1)
    a, b = _table(ws, 4, ["类别", "型号", "适用电压级 (kV)", "单位", "单重 (kg)", "油重 (kg)", "单价 (万元)",
                          "价格来源 / 日期", "备注"], rows)
    for r_ in range(a, b + 1):
        for cc in (6, 7, 8):
            ws.cell(row=r_, column=cc).alignment = align_number()
    R["CAT_KEY"], R["CAT_W"], R["CAT_OIL"], R["CAT_PRICE"] = (rng(S_CAT, c, a, b) for c in "CFGH")
    R["CAT_DV"] = {c: rng(S_CAT, "C", f, l) for c, (f, l) in cat_rng.items()}
    _widths(ws, dict(zip("BCDEFGHIJ", (22, 34, 14, 8, 11, 11, 11, 30, 56))))
    ws.freeze_panes, ws.sheet_properties.tabColor = "C5", NEUTRAL_600

    # ---- 价格表 ----
    ws = wb.create_sheet(S_PRICE)
    setup_sheet(ws, title="材料价格表（万元；模板页按物料名取用）", last_col=6)
    ws.row_dimensions[3].height = 18
    ws["B3"] = "单价是蓝格，按当期价格更新。同一张表三张模板共用；留空 = 待补，模板页会标出来。"
    ws["B3"].font = NOTE_FONT
    a, b = _table(ws, 4, ["物料", "单位", "单价 (万元)", "来源 / 日期", "备注"], PRICES)
    for r_ in range(a, b + 1):
        for cc in (4,):
            ws.cell(row=r_, column=cc).alignment = align_number()
        ws.cell(row=r_, column=4).font = INPUT_FONT
    R["PRICE_KEY"], R["PRICE_VAL"] = rng(S_PRICE, "B", a, b), rng(S_PRICE, "D", a, b)
    R["price_first"], R["price_names"] = a, [p[0] for p in PRICES]
    _widths(ws, dict(zip("BCDEF", (16, 8, 12, 34, 52))))
    ws.sheet_properties.tabColor = NEUTRAL_600
    return R
