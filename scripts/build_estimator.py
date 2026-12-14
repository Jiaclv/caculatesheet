"""
Build 变压器耗材量快速估算表.xlsx  (pure-formula estimator calibrated to 30074H-10M / SZ20-10000/35).
Usage: py -3 -X utf8 build_estimator.py <reference.xlsm> <output.xlsx>
"""
import math
import os
import sys

XLSX_SKILL_DIR = os.path.normpath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "vendor", "zcode-xlsx", "0.2.10", "skills", "xlsx"))   # 固化依赖，来源见 README.md
for sub in (XLSX_SKILL_DIR, os.path.join(XLSX_SKILL_DIR, "templates")):
    if sub not in sys.path:
        sys.path.insert(0, sub)

from base import *  # noqa: E402,F401  (design tokens + style helpers)
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

REF_PATH, OUT_PATH = sys.argv[1], sys.argv[2]

# ----------------------------------------------------------------------------------------------
# Reference lookup tables (cached values) from the factory workbook
# ----------------------------------------------------------------------------------------------
ref = load_workbook(REF_PATH, data_only=True)

ws_core = ref["铁心数据表"]
core_rows = []
r = 2
while isinstance(ws_core.cell(row=r, column=1).value, (int, float)):
    d = ws_core.cell(row=r, column=1).value
    ac = ws_core.cell(row=r, column=9).value  # 心柱截面积 f=1 (cm2)
    cw = ws_core.cell(row=r, column=12).value  # 角重 f=1 (kg)
    if isinstance(ac, (int, float)) and isinstance(cw, (int, float)):
        core_rows.append((d, ws_core.cell(row=r, column=2).value, ws_core.cell(row=r, column=3).value,
                          ws_core.cell(row=r, column=4).value, ws_core.cell(row=r, column=5).value, ac, cw))
    r += 1

ws_loss = ref["硅钢片性能数据表"]
grades = [ws_loss.cell(row=1, column=c).value for c in range(2, 26, 2)]      # 12 grades
loss_rows = []
r = 7
while isinstance(ws_loss.cell(row=r, column=1).value, (int, float)):
    b = ws_loss.cell(row=r, column=1).value
    vals = [ws_loss.cell(row=r, column=c).value for c in range(2, 26, 2)]
    if all(isinstance(v, (int, float)) for v in vals):
        loss_rows.append((b, vals))
    r += 1

ws_rad = ref["535散热器"]
rad_rows = []
for rr in range(2, ws_rad.max_row + 1):
    idx = ws_rad.cell(row=rr, column=1).value
    if isinstance(idx, (int, float)) and isinstance(ws_rad.cell(row=rr, column=6).value, (int, float)):
        rad_rows.append([ws_rad.cell(row=rr, column=c).value for c in range(1, 9)])

ws_cons = ref["储油柜规格"]
cons_rows = [[ws_cons.cell(row=rr, column=c).value for c in range(1, 5)] for rr in range(3, 13)]

print(f"tables: core {len(core_rows)} rows, loss {len(loss_rows)} rows x {len(grades)} grades, radiator {len(rad_rows)} rows, conservator {len(cons_rows)}")

# ----------------------------------------------------------------------------------------------
# Coefficients
# ----------------------------------------------------------------------------------------------
CLASSES = [10, 35, 66, 110, 220]
UM = [12, 40.5, 72.5, 126, 252]
# Kd, h_w, b_M0, a_LV, a_HV, c_W, c_end, L_OLTC, c_top, c_bot, q_tank, k_ins, k_vol, S_ref, leads_t, bar_t   (lengths mm)
#   Hw = D + h_w ;  M0 = D + 2·b_M0·k ;  L = π·(D + a·k) ;  W = M0 + c_W ;  k = (SN/S_ref)^n·(uk/7.5)^m
CLASS_COEF = {
    10:  [40.0, 330, 95,    50,   135,   240, 200, 0,   60,  45,  55,  0.15, 0.95, 1000,   0.03, 0.03],
    35:  [43.0, 350, 177.5, 1.619 * 1000 / math.pi - 430, 2.121 * 1000 / math.pi - 430, 215, 405, 720, 60, 45, 143, 3000 / 9204, 4756.9 / 5347.5, 10000, 0.2, 0.2],
    66:  [44.5, 400, 230,   95,   320,   400, 450, 720, 100, 60,  170, 0.35, 0.85, 10000,  0.30, 0.25],
    110: [47.0, 480, 330,   155,  620,   900, 600, 750, 250, 150, 235, 0.40, 0.80, 31500,  0.60, 0.50],
    220: [51.0, 650, 640,   250,  900,   1200, 800, 800, 400, 250, 330, 0.45, 0.78, 240000, 2.00, 1.20],
}
CLASS_NOTE = {
    10:  "经验值（10kV 配电变压器典型尺寸），待校准",
    35:  "已按 SZ20-10000/35（30074H-10M）校准：D=430, Hw=780, M0=785, 油箱 3100×1000×1725",
    66:  "经验值，待校准",
    110: "经验值（110kV 级典型尺寸），待校准",
    220: "经验值（220kV 级典型尺寸），待校准",
}
# name, group, value, unit, note, source
GENERIC = [
    ("k_active",      "重量经验系数", 1.15,   "",            "器身重 = (硅钢片 + 铜导线) × 器配系数（夹件、拉板、压板、引线支架等）", "JSD!K21"),
    ("k_paper",       "重量经验系数", 1.03,   "",            "导线纸绝缘重量占裸铜重比例", "JSD!BM26/BA26≈1.026、CX26/CT26≈1.037"),
    ("k_LV_extra",    "重量经验系数", 1.10,   "",            "低压绕组附加铜重系数（并联螺旋、端部及附加线段）", "参考机低压含附加线段 92kg，拟合"),
    ("k_plate",       "重量经验系数", 2.0,    "",            "钢板采购量 = (油箱重 − 1.15×磁屏蔽) × 钢板系数", "COST!E11"),
    ("k_exp_leads",   "重量经验系数", 0.75,   "",            "引线/铜排随容量缩放指数（相对各电压等级参考容量）", "经验值"),
    ("k_exp_build",   "重量经验系数", 0.20,   "",            "绕组径向尺寸随容量增长指数：匝长附加量与中心距附加量 × (SN/参考容量)^n", "经验值"),
    ("k_exp_clear",   "重量经验系数", 0.50,   "",            "油箱余量随容量增长指数，仅当 SN > 参考容量时生效：余量 × (SN/参考容量)^n", "经验值"),
    ("k_uk",          "重量经验系数", 0.25,   "",            "阻抗对中心距影响指数：M0 = (M0/D)·(uk/基准)^m·D", "经验值"),
    ("uk_ref",        "重量经验系数", 7.5,    "%",           "基准阻抗", "参考机 7.5%"),
    ("q_tank_exp",    "重量经验系数", 0.25,   "",            "油箱面密度随容量变化指数", "经验值"),
    ("conserv_kit",   "重量经验系数", 2.31,   "",            "储油柜成套重 = 自重 × 系数（含支架、管路、吸湿器等）", "JSD!K43=600 / 规格表 260"),
    ("bushing_w",     "重量经验系数", 180,    "kg",          "套管总重（用于油箱及附件重、总重）", "JSD!K44"),
    ("misc_w",        "重量经验系数", 150,    "kg",          "其它附件重（端子箱、继电器等）", "JSD!K47"),
    ("extra_w",       "重量经验系数", 180,    "kg",          "总重附加量", "JSD!K59"),
    ("rho_fe",        "材料常数",     7.65,   "g/cm3",       "硅钢片（含叠片）密度", "JSD!AH27 公式"),
    ("rho_cu",        "材料常数",     8.9,    "g/cm3",       "铜密度", "JSD!BA26 公式"),
    ("rho_cu75",      "材料常数",     0.02097, "Ω·mm2/m",    "铜 75℃ 电阻率", "JSD!BC24 公式"),
    ("disp_fe",       "材料常数",     7.4,    "",            "器身排油换算系数（铁）: 排油重 = 硅钢片重 / 7.4", "JSD!P44"),
    ("disp_cu",       "材料常数",     3.4,    "",            "器身排油换算系数（铜）: 排油重 = 铜重 / 3.4", "JSD!S44"),
    ("fill_oil",      "材料常数",     0.9,    "",            "空箱装油 = 容积 × 充填系数", "JSD!U45"),
    ("k_step",        "材料常数",     0.93,   "",            "铁心直径 <φ340 时按圆形截面估算的填充系数", "经验值"),
    ("k_corner_small","材料常数",     0.48,   "",            "铁心直径 <φ340 时角重 / 截面积比", "经验值"),
    ("k_joint",       "损耗与散热",   1.09,   "",            "空载损耗接缝系数：P0 = 硅钢片重 × 单位铁损 × 系数", "JSD!AL31"),
    ("k_lead_loss",   "损耗与散热",   0.018,  "",            "引线损耗占绕组电阻损耗比例", "JSD!EH13"),
    ("k_eddy",        "损耗与散热",   0.04,   "",            "涡流附加损耗比例", "参考机拟合"),
    ("k_stray",       "损耗与散热",   0.022,  "W/(kVA·%)",   "杂散损耗 = 系数 × 容量 × 阻抗", "JSD!EX21"),
    ("k_temp",        "损耗与散热",   1.032,  "",            "负载损耗温度修正（散热器选型用）", "JSD!ER50"),
    ("q_s",           "损耗与散热",   382,    "W/m2",        "散热面目标热负荷（ONAN，油面温升约 30K）", "参考机 8 组散热器拟合"),
    ("k_wall",        "损耗与散热",   0.85,   "",            "油箱壁有效散热面折减系数", "JSD!FD48"),
    ("k_top",         "损耗与散热",   0.75,   "",            "油箱盖有效散热面折减系数", "JSD!ER47"),
    ("k_conserv",     "损耗与散热",   0.08,   "",            "储油柜油量 = 系数 × (箱内油 + 救热器油)", "参考机 270/3236 拟合"),
    ("conserv_factor","损耗与散热",   1.4,    "",            "储油柜油重 = 规格表油重 × 系数（取整到 5kg）", "JSD!U53"),
    ("I_2bush",       "组件",         2000,   "A",           "低压线电流超过此值时每相 2 只套管", "经验值"),
]
COMP_PRICE = {  # HV bushing, LV bushing, neutral bushing, OLTC, DETC per class
    10:  [0.05, 0.05, 0.05, 3.0, 0.5],
    35:  [0.30, 0.30, 0.70, 11.0, 2.0],
    66:  [0.50, 0.30, 0.70, 13.0, 3.0],
    110: [0.85, 0.30, 0.70, 15.0, 4.0],
    220: [3.00, 0.30, 1.50, 30.0, 6.0],
}
FIXED_PRICE = [("储油柜", 5.0), ("本体端子箱", 0.5), ("风扇", 0.3), ("风冷控制箱", 5.0),
               ("气体继电器", 0.043), ("压力释放阀", 0.076), ("温度计", 0.15), ("胶垫", 0.4)]
PRICE_SRC = "参考原文件 COST 表（2010）及 Sheet1 近期比价，请按当期价格更新"

# ----------------------------------------------------------------------------------------------
# Workbook + sheet names
# ----------------------------------------------------------------------------------------------
wb = Workbook()
S_EST, S_COEF, S_CAL, S_CORE, S_LOSS, S_RAD, S_CONS, S_HELP = (
    "估算表", "系数表", "校核记录", "铁心数据表", "硅钢片损耗表", "散热器表", "储油柜规格", "使用说明")
ws_est = wb.active
ws_est.title = S_EST
ws_coef = wb.create_sheet(S_COEF)
ws_cal = wb.create_sheet(S_CAL)
ws_core = wb.create_sheet(S_CORE)
ws_loss = wb.create_sheet(S_LOSS)
ws_rad = wb.create_sheet(S_RAD)
ws_cons = wb.create_sheet(S_CONS)
ws_help = wb.create_sheet(S_HELP)

INPUT_FONT = Font(name=FONT_NAME, size=11, color="0000FF")       # blue = user input (finance convention)
LINK_FONT = Font(name=FONT_NAME, size=11, color="008000")        # green = cross-sheet reference
CALC_FONT = Font(name=FONT_NAME, size=11, color="000000")        # black = formula
LABEL_FONT = font_body()
NOTE_FONT = font_caption()
SECTION_FILL = fill_total()


def section_bar(ws, row, col_start, col_end, text):
    ws.merge_cells(start_row=row, start_column=col_start, end_row=row, end_column=col_end)
    c = ws.cell(row=row, column=col_start, value=text)
    c.fill = SECTION_FILL
    c.font = font_subheader()
    c.alignment = Alignment(horizontal="left", vertical="center")
    for cc in range(col_start, col_end + 1):
        ws.cell(row=row, column=cc).fill = SECTION_FILL
    ws.row_dimensions[row].height = 24


def write_table(ws, start_row, headers, rows, col_start=2, wrap_cols=(), num_formats=None, total_row=False):
    """Standard styled table: header at start_row, data from start_row+1. Returns (header_row, last_row)."""
    last_col = col_start + len(headers) - 1
    for i, h in enumerate(headers):
        ws.cell(row=start_row, column=col_start + i, value=h)
    style_header_row(ws, start_row, col_start, last_col)
    for ri, row in enumerate(rows):
        rn = start_row + 1 + ri
        for ci, v in enumerate(row):
            ws.cell(row=rn, column=col_start + ci, value=v)
        style_data_row(ws, rn, col_start, last_col, ri)
    if total_row:
        style_total_row(ws, start_row + 1 + len(rows), col_start, last_col)
    return start_row, start_row + len(rows)


# ----------------------------------------------------------------------------------------------
# Data sheets
# ----------------------------------------------------------------------------------------------
# --- 铁心数据表 ---
setup_sheet(ws_core, title="铁心数据表（源自 30074H-10M，φ340～φ1600）", last_col=8)
ws_core.row_dimensions[3].height = 18
ws_core["B3"] = "心柱截面积 / 角重均为叠片系数 f=1 的几何值；估算表按直径线性插值"
ws_core["B3"].font = NOTE_FONT
hdr, core_last = write_table(
    ws_core, 4,
    ["铁心直径 D (mm)", "纸筒内径 (mm)", "撑条数", "级数", "油道数", "心柱截面积 f=1 (cm²)", "角重 f=1 (kg)", "最大片宽 (mm)"],
    [[d, b, c, n, o, round(ac, 2), round(cw, 2), (int(d) - 10)] for (d, b, c, n, o, ac, cw) in core_rows])
CORE_D = f"'{S_CORE}'!$B$5:$B${core_last}"
CORE_AC = f"'{S_CORE}'!$G$5:$G${core_last}"
CORE_CW = f"'{S_CORE}'!$H$5:$H${core_last}"
for col, w in zip("BCDEFGH", (16, 14, 10, 10, 10, 20, 14, 14)):
    ws_core.column_dimensions[col].width = w
ws_core.freeze_panes = "C5"
ws_core.sheet_properties.tabColor = NEUTRAL_600

# --- 硅钢片损耗表 ---
setup_sheet(ws_loss, title="硅钢片单位铁损表（W/kg，50Hz，源自 30074H-10M）", last_col=2 + len(grades))
ws_loss.row_dimensions[3].height = 18
ws_loss["B3"] = "按磁通密度线性插值；牌号与损耗表列名一致（B23R080=23ZDKH080 等）"
ws_loss["B3"].font = NOTE_FONT
hdr_row = 4
ws_loss.cell(row=hdr_row, column=2, value="磁通密度 B (T)")
for i, g in enumerate(grades):
    ws_loss.cell(row=hdr_row, column=3 + i, value=g)
style_header_row(ws_loss, hdr_row, 2, 2 + len(grades))
for ri, (b, vals) in enumerate(loss_rows):
    rn = hdr_row + 1 + ri
    ws_loss.cell(row=rn, column=2, value=b).number_format = "0.00"
    for ci, v in enumerate(vals):
        c = ws_loss.cell(row=rn, column=3 + ci, value=v)
        c.number_format = "0.000"
    style_data_row(ws_loss, rn, 2, 2 + len(grades), ri)
    for c in range(2, 3 + len(grades)):
        ws_loss.cell(row=rn, column=c).alignment = align_number()
loss_first, loss_last = hdr_row + 1, hdr_row + len(loss_rows)
LOSS_B = f"'{S_LOSS}'!$B${loss_first}:$B${loss_last}"
LOSS_TBL = f"'{S_LOSS}'!$B${loss_first}:${get_column_letter(2 + len(grades))}${loss_last}"
LOSS_GRADES = f"'{S_LOSS}'!$C${hdr_row}:${get_column_letter(2 + len(grades))}${hdr_row}"
ws_loss.column_dimensions["B"].width = 16
for i in range(len(grades)):
    ws_loss.column_dimensions[get_column_letter(3 + i)].width = 11
ws_loss.freeze_panes = "C5"
ws_loss.sheet_properties.tabColor = NEUTRAL_600

# --- 散热器表 ---
setup_sheet(ws_rad, title="散热器规格表（PC 型 535 片距，源自 30074H-10M）", last_col=9)
ws_rad.row_dimensions[3].height = 18
ws_rad["B3"] = "索引值 = 片长 + 片数；估算表用「散热器片长 + 每组片数」作精确匹配"
ws_rad["B3"].font = NOTE_FONT
hdr, rad_last = write_table(
    ws_rad, 4,
    ["索引值", "中心距 (mm)", "片数", "自冷散热面积 (m²)", "风冷散热面积 (m²)", "自重 (kg)", "油重 (kg)", "几何面积 (m²)"],
    [[int(row[0]), row[1], row[2], row[3], row[4], round(row[5], 2), round(row[6], 2), row[7]] for row in rad_rows])
RAD_TBL = f"'{S_RAD}'!$B$5:$I${rad_last}"
for col, w in zip("BCDEFGHI", (10, 12, 8, 16, 16, 10, 10, 14)):
    ws_rad.column_dimensions[col].width = w
ws_rad.freeze_panes = "C5"
ws_rad.sheet_properties.tabColor = NEUTRAL_600

# --- 储油柜规格 ---
setup_sheet(ws_cons, title="储油柜规格表（源自 30074H-10M）", last_col=5)
hdr, cons_last = write_table(ws_cons, 4, ["序号", "规格 (φ×L)", "自重 (kg)", "油重 (kg)"],
                             [[int(a), str(b), float(c), float(d)] for (a, b, c, d) in cons_rows])
CONS_TBL = f"'{S_CONS}'!$B$5:$E${cons_last}"
CONS_OIL = f"'{S_CONS}'!$E$5:$E${cons_last}"
CONS_N = len(cons_rows)
for col, w in zip("BCDE", (8, 16, 12, 12)):
    ws_cons.column_dimensions[col].width = w
ws_cons.sheet_properties.tabColor = NEUTRAL_600

# ----------------------------------------------------------------------------------------------
# 系数表
# ----------------------------------------------------------------------------------------------
setup_sheet(ws_coef, title="估算系数表（按电压等级）", last_col=21)
ws_coef.row_dimensions[3].height = 18
ws_coef["B3"] = "所有系数均可修改；修改后估算表自动更新。35kV 级已按 SZ20-10000/35 校准，其余电压等级为经验值。"
ws_coef["B3"].font = NOTE_FONT
cls_headers = ["电压等级 (kV)", "铁心直径系数 Kd", "窗高附加 h_w (mm)", "中心距附加 b_M0 (mm)", "低压匝长附加 a_LV (mm)",
               "高压匝长附加 a_HV (mm)", "油箱宽附加 c_W (mm)", "端部余量 c_end (mm/端)", "有载开关段宽 (mm)",
               "顶部余量 (mm)", "底部余量 (mm)", "油箱面密度 (kg/m²)", "绝缘件比例", "容积系数",
               "参考容量 (kVA)", "引线基准 (t)", "铜排基准 (t)", "系统最高电压 Um (kV)", "标定状态", "说明"]
cls_rows = []
for i, cl in enumerate(CLASSES):
    k = CLASS_COEF[cl]
    cls_rows.append([cl, k[0], k[1], k[2], round(k[3], 1), round(k[4], 1), k[5], k[6], k[7], k[8], k[9], k[10],
                     k[11], k[12], k[13], k[14], k[15], UM[i], "已校准" if cl == 35 else "经验值", CLASS_NOTE[cl]])
hdr, cls_last = write_table(ws_coef, 4, cls_headers, cls_rows)
CLS_TBL = f"'{S_COEF}'!$B$5:$S${cls_last}"       # B..S (18 cols, Um last) — lookups by col index
CLS_UM = f"'{S_COEF}'!$S$5:$S${cls_last}"
for ri in range(5, cls_last + 1):
    for ci in (3, 4, 5, 6, 7):
        ws_coef.cell(row=ri, column=ci).number_format = "0.0"
    ws_coef.cell(row=ri, column=13).number_format = "0.0"
    ws_coef.cell(row=ri, column=14).number_format = "0.0%"
    ws_coef.cell(row=ri, column=15).number_format = "0.000"
    ws_coef.cell(row=ri, column=16).number_format = "#,##0"
    ws_coef.cell(row=ri, column=17).number_format = "0.00"
    ws_coef.cell(row=ri, column=18).number_format = "0.00"
    for ci in range(2, 20):
        ws_coef.cell(row=ri, column=ci).font = INPUT_FONT
    ws_coef.cell(row=ri, column=20).font = LABEL_FONT
    ws_coef.cell(row=ri, column=21).font = LABEL_FONT
for col, w in zip([get_column_letter(c) for c in range(2, 22)],
                  (12, 12, 11, 11, 11, 11, 12, 12, 12, 12, 10, 10, 12, 11, 10, 12, 10, 10, 12, 50)):
    ws_coef.column_dimensions[col].width = w

r0 = cls_last + 2
section_bar(ws_coef, r0, 2, 10, "通用系数")
gh = r0 + 1
# layout: B 组别 | C 系数名称 | D 数值 | E 单位 | F:I 说明 (merged) | J 来源
ws_coef.cell(row=gh, column=2, value="组别")
ws_coef.cell(row=gh, column=3, value="系数名称")
ws_coef.cell(row=gh, column=4, value="数值")
ws_coef.cell(row=gh, column=5, value="单位")
ws_coef.merge_cells(start_row=gh, start_column=6, end_row=gh, end_column=9)
ws_coef.cell(row=gh, column=6, value="说明")
ws_coef.cell(row=gh, column=10, value="来源")
style_header_row(ws_coef, gh, 2, 10)
ws_coef.cell(row=gh, column=6).alignment = align_header()
C = {}
rn = gh + 1
for (name, group, val, unit, note, src) in GENERIC:
    ws_coef.cell(row=rn, column=2, value=group)
    ws_coef.cell(row=rn, column=3, value=name)
    ws_coef.cell(row=rn, column=4, value=val)
    ws_coef.cell(row=rn, column=5, value=unit)
    ws_coef.cell(row=rn, column=6, value=note)
    ws_coef.merge_cells(start_row=rn, start_column=6, end_row=rn, end_column=9)
    ws_coef.cell(row=rn, column=10, value=src)
    style_data_row(ws_coef, rn, 2, 10, rn - gh - 1)
    ws_coef.cell(row=rn, column=4).font = INPUT_FONT
    ws_coef.cell(row=rn, column=4).alignment = align_number()
    ws_coef.cell(row=rn, column=4).number_format = "0.0000" if abs(val) < 1 else "0.00#"
    ws_coef.cell(row=rn, column=6).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    C[name] = f"'{S_COEF}'!$D${rn}"
    rn += 1
gen_last = rn - 1
# widen the columns shared with the class table so the merged 说明 (F:I) reads well
for col in "BCDEFGHIJ":
    cur = ws_coef.column_dimensions[col].width or 10
    ws_coef.column_dimensions[col].width = max(cur, 13)
ws_coef.column_dimensions["C"].width = 14
ws_coef.column_dimensions["J"].width = 22

r1 = gen_last + 2
section_bar(ws_coef, r1, 2, 15, "组件参考单价（万元）—" + PRICE_SRC)
ph = r1 + 1
pheaders = ["电压等级 (kV)", "高压套管 (只)", "低压套管 (只)", "中性点套管 (只)", "有载开关 (套)", "无励磁开关 (只)"] + [n for n, _ in FIXED_PRICE]
for i, h in enumerate(pheaders):
    ws_coef.cell(row=ph, column=2 + i, value=h)
style_header_row(ws_coef, ph, 2, 1 + len(pheaders))
rn = ph + 1
P = {}
for i, cl in enumerate(CLASSES):
    vals = COMP_PRICE[cl] + [v for _, v in FIXED_PRICE]
    ws_coef.cell(row=rn, column=2, value=cl)
    for j, v in enumerate(vals):
        ws_coef.cell(row=rn, column=3 + j, value=v)
    style_data_row(ws_coef, rn, 2, 1 + len(pheaders), i)
    for j in range(len(vals)):
        ws_coef.cell(row=rn, column=3 + j).font = INPUT_FONT
        ws_coef.cell(row=rn, column=3 + j).number_format = "0.000"
        ws_coef.cell(row=rn, column=3 + j).alignment = align_number()
    P[cl] = rn
    rn += 1
price_last = rn - 1
for j in range(len(pheaders)):
    ws_coef.column_dimensions[get_column_letter(2 + j)].width = max(ws_coef.column_dimensions[get_column_letter(2 + j)].width or 0, 12)
notes_r = price_last + 2
ws_coef.cell(row=notes_r, column=2, value="说明：① 蓝色字体为可修改的系数；② 校准方法见「使用说明」；③ 新增电压等级时在表中插入一行并填入 Um 阈值即可。")
ws_coef.cell(row=notes_r, column=2).font = NOTE_FONT
ws_coef.freeze_panes = "C5"
ws_coef.sheet_properties.tabColor = ACCENT_WARNING

P_TBL = f"'{S_COEF}'!$B${ph + 1}:${get_column_letter(1 + len(pheaders))}${price_last}"
P_COL = {name: i + 1 for i, name in enumerate(pheaders)}   # VLOOKUP column index within P_TBL (B = 1)


def cls(col_idx):
    return f"VLOOKUP($C${R['vclass']},{CLS_TBL},{col_idx},FALSE)"


def coef(name):
    return C[name]


def clear_scale():
    """Tank-clearance scaling: 1 below the class reference capacity, (S/S_ref)^n above it."""
    return f"MAX(1,({ref('S')}/{cls(15)})^{coef('k_exp_clear')})"


# ----------------------------------------------------------------------------------------------
# 估算表 (main)  — columns: A margin | B label | C value | D unit | E..K table | L notes
# ----------------------------------------------------------------------------------------------
LAYOUT = [
    ("SECTION", "一、基本参数（蓝色字体为输入项）"),
    ("proj", "项目 / 型号", "SZ20-10000/35", "", "仅作标识，不参与计算", "text"),
    ("S", "额定容量 SN", 10000, "kVA", "三相双绕组额定容量", "num0"),
    ("UH", "高压额定电压", 35, "kV", "", "num"),
    ("connH", "高压绕组接法", "YN", "", "Y / YN / D（星形接法相电压 = 线电压/√3）", "text"),
    ("UL", "低压额定电压", 10.5, "kV", "", "num"),
    ("connL", "低压绕组接法", "d", "", "d / y / D / Y", "text"),
    ("uk", "短路阻抗 uk", 7.5, "%", "用于杂散损耗计算及铁轭中心距修正", "num"),
    ("tap_mode", "调压方式", "有载", "", "有载 / 无励磁（有载时油箱加长开关段）", "text"),
    ("tap_rng", "调压范围 ±", 7.5, "%", "如 ±3×2.5% 填 7.5（仅作记录；铜重按额定匝数计）", "num"),
    ("cooling", "冷却方式", "ONAN", "", "ONAN 自冷 / ONAF 风冷（风冷时配风扇及控制箱）", "text"),
    ("freq", "频率", 50, "Hz", "", "num0"),
    ("vauto", "电压等级（自动判断）", None, "kV", "按高压电压匹配 10 / 35 / 66 / 110 / 220 kV 级", "calc0"),
    ("vover", "电压等级（手动覆盖，可选）", None, "kV", "自动判断不符合要求时填写", "input0"),
    ("vclass", "电压等级（采用）", None, "kV", "", "calc0"),
    ("SPACER",),
    ("SECTION", "二、设计假设（有经验数据时可修改，默认为参考机取值）"),
    ("grade", "硅钢片牌号", "B23R080", "", "从「硅钢片损耗表」列名中选择；决定单位铁损", "text"),
    ("Bm", "工作磁密 Bm", 1.736, "T", "参考机实际 1.736 T（设定 1.75）；高导磁片可取 1.70～1.78", "num3"),
    ("kstack", "叠片系数", 0.97, "", "0.23～0.30mm 片取 0.96～0.97", "num2"),
    ("Dauto", "铁心直径 D（自动 = Kd·SN^0.25）", None, "mm", "Kd 见系数表，按 10mm 取整", "calc0"),
    ("Dover", "铁心直径 D（手动覆盖，可选）", None, "mm", "已知工厂选用的直径时填写", "input0"),
    ("D", "铁心直径 D（采用）", None, "mm", "", "calc0"),
    ("JH", "高压绕组电密 J", 2.31, "A/mm²", "参考机实际值；损耗要求越严取值越低，铜重随之增加", "num2"),
    ("JL", "低压绕组电密 J", 2.75, "A/mm²", "参考机实际值", "num2"),
    ("lvtype", "低压绕组导线类型", "换位导线", "", "纸包扁线 / 换位导线 / 组合导线（用于分类及计价）", "text"),
    ("radlen", "散热器片长", 1400, "mm", "「散热器表」查询键 = 片长 + 片数（中心距 1000～3000，片长 1400）", "num0"),
    ("radn", "散热器每组片数", 19, "片", "片数 8～35", "num0"),
    ("shield", "磁屏蔽硅钢重", 200, "kg", "参考机 200kg；无磁屏蔽填 0", "num0"),
    ("oilmisc", "其它油量", 150, "kg", "套管、升高座等（参考机 150）", "num0"),
    ("SPACER",),
    ("SECTION", "三、中间计算过程（自动，供核对）"),
    ("Kd", "铁心直径系数 Kd", None, "", "系数表（按电压等级）", "calc3"),
    ("pcore", "铁心数据表定位", None, "", "按直径在铁心数据表中的插值位置", "calc0"),
    ("Ac", "心柱净截面 Ac", None, "cm²", "铁心数据表插值 × 叠片系数；<φ340 或 >φ1600 按圆形截面估算", "calc1"),
    ("corner", "角重", None, "kg", "铁心数据表插值 × 叠片系数", "calc1"),
    ("Hw", "窗高 Hw", None, "mm", "Hw = D + 窗高附加 h_w", "calc0"),
    ("M0", "铁轭中心距 M0", None, "mm", "M0 = D + 2·b·(uk/基准阻抗)^m·(SN/参考容量)^n", "calc0"),
    ("et", "匝电压 et", None, "V", "et = 4.44·f·Bm·Ac·10⁻⁴", "calc2"),
    ("UphH", "高压相电压", None, "V", "", "calc0"),
    ("IphH", "高压相电流", None, "A", "", "calc1"),
    ("NH", "高压匝数", None, "匝", "相电压 / 匝电压", "calc1"),
    ("AH", "高压导线截面", None, "mm²", "相电流 / 电密", "calc2"),
    ("LH", "高压平均匝长", None, "m", "π·(D + a_HV·(SN/参考容量)^n)", "calc3"),
    ("UphL", "低压相电压", None, "V", "", "calc0"),
    ("IphL", "低压相电流", None, "A", "", "calc1"),
    ("NL", "低压匝数", None, "匝", "相电压 / 匝电压", "calc1"),
    ("AL", "低压导线截面", None, "mm²", "相电流 / 电密", "calc2"),
    ("LL", "低压平均匝长", None, "m", "π·(D + a_LV·(SN/参考容量)^n)", "calc3"),
    ("Wcore", "硅钢片重", None, "kg", "7.65·Ac·(3·Hw + 4·M0)/10⁴ + 角重", "calc0"),
    ("WcuH", "高压绕组铜重（含纸绝缘）", None, "kg", "3·匝数·匝长·截面·8.9/1000 × 纸绝缘系数", "calc0"),
    ("WcuL", "低压绕组铜重（含纸绝缘）", None, "kg", "3·匝数·匝长·截面·8.9/1000 × 纸绝缘系数 × 低压附加系数", "calc0"),
    ("Wcu", "铜导线重合计", None, "kg", "", "calc0"),
    ("tL", "油箱长 L", None, "mm", "2×端部余量×k + 有载开关段宽 + 2·M0（k：余量系数，容量大于参考容量时放大）", "calc0"),
    ("tW", "油箱宽 W", None, "mm", "M0 + 油箱宽附加 c_W × k", "calc0"),
    ("tH", "油箱高 H", None, "mm", "(底部余量 + 顶部余量)×k + Hw + 2·(D − 10)", "calc0"),
    ("V", "油箱有效容积", None, "L", "L·W·H × 容积系数", "calc0"),
    ("Beff", "计算磁密（限幅 1.05～1.90T）", None, "T", "用于查单位铁损表", "calc3"),
    ("ploss", "损耗表定位（行）", None, "", "", "calc0"),
    ("gloss", "损耗表定位（列）", None, "", "牌号在损耗表中的列位置", "calc0"),
    ("ps", "单位铁损", None, "W/kg", "按牌号与磁密插值", "calc3"),
    ("P0", "空载损耗 P0", None, "W", "硅钢片重 × 单位铁损 × 接缝系数", "calc0"),
    ("Pk", "负载损耗 Pk（75℃）", None, "W", "2.356·(J_H²·G_H + J_L²·G_L)·(1 + 引线 + 涡流) + 杂散损耗", "calc0"),
    ("radidx", "散热器表索引", None, "", "片长 + 片数", "calc0"),
    ("radSs", "散热器自冷面积 / 组", None, "m²", "散热器表", "calc2"),
    ("radSf", "散热器风冷面积 / 组", None, "m²", "散热器表", "calc2"),
    ("radw", "散热器自重 / 组", None, "kg", "散热器表", "calc1"),
    ("radoil", "散热器油重 / 组", None, "kg", "散热器表", "calc1"),
    ("Stank", "油箱有效散热面积", None, "m²", "箱壁 0.85 + 箱盖 0.75 折减", "calc2"),
    ("nrad", "散热器组数", None, "组", "ROUNDUP[(P0 + 1.032·Pk)/382 − 油箱散热面积] / 每组面积", "calc0"),
    ("oiltank", "箱内油重", None, "kg", "充填系数 × 容积 − 硅钢片重/7.4 − 铜重/3.4", "calc0"),
    ("oilrad", "散热器油重", None, "kg", "组数 × 每组油重", "calc0"),
    ("considx", "储油柜序号", None, "", "取油重 ≥ 8%×(箱内油 + 散热器油) 的最小规格", "calc0"),
    ("consspec", "储油柜规格", None, "", "储油柜规格表", "calc_text"),
    ("consoil", "储油柜油重", None, "kg", "规格表油重 × 1.4，取整到 5kg", "calc0"),
    ("consw", "储油柜成套重", None, "kg", "规格表自重 × 成套系数", "calc0"),
    ("Ashell", "油箱表面积", None, "m²", "2(L+W)·H + 2·L·W", "calc2"),
    ("qeff", "油箱面密度", None, "kg/m²", "系数表值 × (SN/参考容量)^0.25", "calc1"),
    ("Wtank", "油箱重", None, "kg", "面密度 × 表面积", "calc0"),
    ("Wleads", "引线重", None, "kg", "引线基准 × (SN/参考容量)^0.75", "calc1"),
    ("Wbar", "铜排重", None, "kg", "铜排基准 × (SN/参考容量)^0.75", "calc1"),
    ("WtankAss", "油箱及附件重", None, "kg", "油箱 + 磁屏蔽 + 散热器 + 储油柜 + 套管 + 其它附件", "calc0"),
    ("SPACER",),
    ("SECTION", "四、耗材量估算结果（实际耗料 = 净用量 × (1 + 工艺损耗)；蓝色为可修改项）"),
    ("TABLE_HEADER",),
    ("m_fe", "硅钢片", None, "吨", "含磁屏蔽；净用量来自铁心计算", "mat"),
    ("m_cuH", "纸包扁线（高压绕组）", "ZB 纸包扁铜线", "吨", "", "mat"),
    ("m_cuL", "低压绕组导线", None, "吨", "类型按输入，默认换位导线", "mat"),
    ("m_leads", "引线", "纸包圆线 / 电缆", "吨", "", "mat"),
    ("m_bar", "铜排", "TMY 铜排", "吨", "", "mat"),
    ("m_ins", "绝缘件", "纸板/绝缘纸/层压件/木件", "吨", "绝缘件比例 × (硅钢片 + 铜重)，比例见系数表", "mat"),
    ("m_oil", "变压器油", "25# 变压器油", "吨", "", "mat"),
    ("m_steel", "钢板（油箱用）", "Q235B / Q345B", "吨", "钢板系数 × (油箱重 − 1.15×磁屏蔽)", "mat"),
    ("m_rad", "散热器", None, "吨", "按组数 × 每组自重", "mat"),
    ("m_oltc", "有载分接开关", "M / V 型", "套", "有载调压时 1 套", "mat0"),
    ("m_detc", "无励磁分接开关", "WSL 型", "只", "无励磁调压时 1 只", "mat0"),
    ("m_cons", "储油柜", None, "件", "", "mat0"),
    ("m_bHV", "高压套管", None, "只", "", "mat0"),
    ("m_bLV", "低压套管", None, "只", "线电流 > 2000A 时每相 2 只", "mat0"),
    ("m_bN", "中性点套管", "YN 接法引出", "只", "高压为 YN 时 1 只", "mat0"),
    ("m_gas", "气体继电器", "QJ4-80", "只", "", "mat0"),
    ("m_prv", "压力释放阀", "YSF-55/130KJ", "只", "容量 ≥ 31500kVA 取 2 只", "mat0"),
    ("m_thermo", "温度计", "绕组 + 油面", "套", "", "mat0"),
    ("m_tbox", "本体端子箱", "", "套", "", "mat0"),
    ("m_fan", "风扇", "DBF-8Q10", "只", "ONAF 时每组散热器 2 只", "mat0"),
    ("m_fbox", "风冷控制箱", "", "套", "ONAF 时 1 套", "mat0"),
    ("m_gasket", "胶垫", "", "套", "", "mat0"),
    ("TOTAL", "小计", "吨计材料合计", "吨"),
    ("SPACER",),
    ("SECTION", "五、重量汇总"),
    ("W_active", "器身重", None, "kg", "(硅钢片 + 铜导线) × 器配系数 1.15", "calc0"),
    ("W_assy", "油箱及附件重", None, "kg", "含磁屏蔽、散热器、储油柜、套管、其它附件", "calc0"),
    ("W_oil", "总油重", None, "kg", "箱内油 + 散热器油 + 储油柜油 + 其它油，取整到 10kg", "calc0"),
    ("W_total", "总重", None, "kg", "器身重 + 油箱及附件重 + 总油重 + 附加量", "calc0"),
    ("u_fe", "单位容量硅钢片", None, "kg/kVA", "", "calc3"),
    ("u_cu", "单位容量铜线", None, "kg/kVA", "高压 + 低压绕组", "calc3"),
    ("u_oil", "单位容量变压器油", None, "kg/kVA", "", "calc3"),
    ("u_steel", "单位容量钢板", None, "kg/kVA", "", "calc3"),
    ("u_total", "单位容量总重", None, "kg/kVA", "", "calc3"),
    ("SPACER",),
    ("NOTES",),
]

R = {}
row = 2
row = 3
row = 4
row = 5
for item in LAYOUT:
    key = item[0]
    R[key] = row
    row += 1
R_NOTES_START = R["NOTES"]

setup_sheet(ws_est, title="变压器耗材量快速估算表", last_col=12)
ws_est["B3"] = ("输入容量、电压、接法、阻抗、调压与冷却方式，即可估算硅钢片、铜线、绝缘件、变压器油、钢板及主要组件用量"
                "｜口径参照 30074H-10M 电磁计算单与 COST 表")
ws_est["B3"].font = NOTE_FONT
ws_est.row_dimensions[3].height = 16
ws_est.row_dimensions[4].height = 8
COLS_WIDTH = {"A": 3, "B": 30, "C": 22, "D": 8, "E": 12, "F": 10, "G": 10, "H": 12, "I": 12, "J": 14, "K": 9, "L": 62}
for col, w in COLS_WIDTH.items():
    ws_est.column_dimensions[col].width = w

NUMFMT = {"num0": "#,##0", "num": "0.##", "num1": "0.0", "num2": "0.00", "num3": "0.000", "input0": "#,##0",
          "calc0": "#,##0", "calc1": "#,##0.0", "calc2": "0.00", "calc3": "0.000"}


def ref(key):
    """Same-sheet absolute reference to the value column of a row key."""
    return f"$C${R[key]}"


def in_core_range_cond():
    return f"OR({ref('D')}<MIN({CORE_D}),{ref('D')}>MAX({CORE_D}))"


def interp(x, xs, ys, p):
    return (f"INDEX({ys},{p})+({x}-INDEX({xs},{p}))*(INDEX({ys},{p}+1)-INDEX({ys},{p}))/(INDEX({xs},{p}+1)-INDEX({xs},{p}))")


# ---- formulas for calc rows ----
FORMULAS = {
    "vauto": (f"=IFERROR(INDEX('系数表'!$B$5:$B${cls_last},MIN(MATCH({ref('UH')}-0.000001,{CLS_UM},1)+1,{len(CLASSES)})),'系数表'!$B$5)"),
    "vclass": f"=IF({ref('vover')}=\"\",{ref('vauto')},{ref('vover')})",
    "Dauto": f"=ROUND({cls(2)}*{ref('S')}^0.25/10,0)*10",
    "D": f"=IF({ref('Dover')}=\"\",{ref('Dauto')},{ref('Dover')})",
    "Kd": f"={cls(2)}",
    "pcore": f"=IFERROR(MIN(MATCH({ref('D')},{CORE_D},1),COUNT({CORE_D})-1),1)",
    "Ac": (f"=(IF({in_core_range_cond()},{coef('k_step')}*PI()/4*({ref('D')}/10)^2,"
           f"{interp(ref('D'), CORE_D, CORE_AC, ref('pcore'))}))*{ref('kstack')}"),
    "corner": (f"=(IF({in_core_range_cond()},{coef('k_step')}*PI()/4*({ref('D')}/10)^2*{coef('k_corner_small')},"
               f"{interp(ref('D'), CORE_D, CORE_CW, ref('pcore'))}))*{ref('kstack')}"),
    "Hw": f"={ref('D')}+{cls(3)}",
    "M0": (f"={ref('D')}+2*{cls(4)}*({ref('uk')}/{coef('uk_ref')})^{coef('k_uk')}"
           f"*({ref('S')}/{cls(15)})^{coef('k_exp_build')}"),
    "et": f"=4.44*{ref('freq')}*{ref('Bm')}*{ref('Ac')}/10^4",
    "UphH": f"={ref('UH')}*1000/IF(OR(LEFT({ref('connH')},1)=\"Y\",LEFT({ref('connH')},1)=\"y\"),SQRT(3),1)",
    "IphH": f"={ref('S')}*1000/(3*{ref('UphH')})",
    "NH": f"={ref('UphH')}/{ref('et')}",
    "AH": f"={ref('IphH')}/{ref('JH')}",
    "LH": f"=PI()*({ref('D')}+{cls(6)}*({ref('S')}/{cls(15)})^{coef('k_exp_build')})/1000",
    "UphL": f"={ref('UL')}*1000/IF(OR(LEFT({ref('connL')},1)=\"Y\",LEFT({ref('connL')},1)=\"y\"),SQRT(3),1)",
    "IphL": f"={ref('S')}*1000/(3*{ref('UphL')})",
    "NL": f"={ref('UphL')}/{ref('et')}",
    "AL": f"={ref('IphL')}/{ref('JL')}",
    "LL": f"=PI()*({ref('D')}+{cls(5)}*({ref('S')}/{cls(15)})^{coef('k_exp_build')})/1000",
    "Wcore": f"={coef('rho_fe')}*{ref('Ac')}*(3*{ref('Hw')}+4*{ref('M0')})/10^4+{ref('corner')}",
    "WcuH": f"=3*{ref('NH')}*{ref('LH')}*{ref('AH')}*{coef('rho_cu')}/1000*{coef('k_paper')}",
    "WcuL": (f"=3*{ref('NL')}*{ref('LL')}*{ref('AL')}*{coef('rho_cu')}/1000*{coef('k_paper')}*{coef('k_LV_extra')}"),
    "Wcu": f"={ref('WcuH')}+{ref('WcuL')}",
    "tL": (f"=2*{cls(8)}*{clear_scale()}+IF({ref('tap_mode')}=\"有载\",{cls(9)},0)+2*{ref('M0')}"),
    "tW": f"={ref('M0')}+{cls(7)}*{clear_scale()}",
    "tH": (f"=({cls(11)}+{cls(10)})*{clear_scale()}+{ref('Hw')}+2*({ref('D')}-10)"),
    "V": f"={ref('tL')}*{ref('tW')}*{ref('tH')}/10^6*{cls(14)}",
    "Beff": f"=MIN(MAX({ref('Bm')},MIN({LOSS_B})),MAX({LOSS_B}))",
    "ploss": f"=MIN(MATCH({ref('Beff')},{LOSS_B},1),COUNT({LOSS_B})-1)",
    "gloss": f"=IFERROR(MATCH({ref('grade')},{LOSS_GRADES},0),1)",
    "ps": (f"=INDEX({LOSS_TBL},{ref('ploss')},{ref('gloss')}+1)+({ref('Beff')}-INDEX({LOSS_B},{ref('ploss')}))"
           f"*(INDEX({LOSS_TBL},{ref('ploss')}+1,{ref('gloss')}+1)-INDEX({LOSS_TBL},{ref('ploss')},{ref('gloss')}+1))"
           f"/(INDEX({LOSS_B},{ref('ploss')}+1)-INDEX({LOSS_B},{ref('ploss')}))"),
    "P0": f"={ref('Wcore')}*{ref('ps')}*{coef('k_joint')}",
    "Pk": (f"={coef('rho_cu75')}*1000/{coef('rho_cu')}*({ref('JH')}^2*{ref('WcuH')}/{coef('k_paper')}"
           f"+{ref('JL')}^2*{ref('WcuL')}/({coef('k_paper')}*{coef('k_LV_extra')}))*(1+{coef('k_lead_loss')}+{coef('k_eddy')})"
           f"+{coef('k_stray')}*{ref('S')}*{ref('uk')}"),
    "radidx": f"={ref('radlen')}+{ref('radn')}",
    "radSs": f"=IFERROR(VLOOKUP({ref('radidx')},{RAD_TBL},4,FALSE),0)",
    "radSf": f"=IFERROR(VLOOKUP({ref('radidx')},{RAD_TBL},5,FALSE),0)",
    "radw": f"=IFERROR(VLOOKUP({ref('radidx')},{RAD_TBL},6,FALSE),0)",
    "radoil": f"=IFERROR(VLOOKUP({ref('radidx')},{RAD_TBL},7,FALSE),0)",
    "Stank": f"={coef('k_wall')}*2*({ref('tL')}+{ref('tW')})*({ref('tH')}-100)/10^6+{coef('k_top')}*{ref('tL')}*{ref('tW')}/10^6",
    "nrad": f"=MAX(1,ROUNDUP((({ref('P0')}+{coef('k_temp')}*{ref('Pk')})/{coef('q_s')}-{ref('Stank')})/IF({ref('cooling')}=\"ONAN\",{ref('radSs')},{ref('radSf')}),0))",
    "oiltank": f"=MAX(0,{coef('fill_oil')}*{ref('V')}-{ref('Wcore')}/{coef('disp_fe')}-{ref('Wcu')}/{coef('disp_cu')})",
    "oilrad": f"={ref('nrad')}*{ref('radoil')}",
    "considx": (f"=MIN(IFERROR(MATCH({coef('k_conserv')}*({ref('oiltank')}+{ref('oilrad')})-0.001,{CONS_OIL},1)+1,1),{CONS_N})"),
    "consspec": f"=INDEX('{S_CONS}'!$C$5:$C${cons_last},{ref('considx')})",
    "consoil": f"=ROUND(INDEX({CONS_OIL},{ref('considx')})*{coef('conserv_factor')}/5,0)*5",
    "consw": f"=INDEX('{S_CONS}'!$D$5:$D${cons_last},{ref('considx')})*{coef('conserv_kit')}",
    "Ashell": f"=2*({ref('tL')}+{ref('tW')})*{ref('tH')}/10^6+2*{ref('tL')}*{ref('tW')}/10^6",
    "qeff": f"={cls(12)}*({ref('S')}/{cls(15)})^{coef('q_tank_exp')}",
    "Wtank": f"={ref('qeff')}*{ref('Ashell')}",
    "Wleads": f"={cls(16)}*1000*({ref('S')}/{cls(15)})^{coef('k_exp_leads')}",
    "Wbar": f"={cls(17)}*1000*({ref('S')}/{cls(15)})^{coef('k_exp_leads')}",
    "WtankAss": (f"={ref('Wtank')}+{ref('shield')}+{ref('nrad')}*{ref('radw')}+{ref('consw')}+{coef('bushing_w')}+{coef('misc_w')}"),
    # weight summary
    "W_active": f"=({ref('Wcore')}+{ref('Wcu')})*{coef('k_active')}",
    "W_assy": f"={ref('WtankAss')}",
    "W_oil": f"=CEILING(({ref('oiltank')}+{ref('oilrad')}+{ref('consoil')}+{ref('oilmisc')})/10,5)*10",
    "W_total": f"={ref('W_active')}+{ref('W_assy')}+{ref('W_oil')}+{coef('extra_w')}",
}

MAT_ROWS = [k for k in R if k.startswith("m_")]
MAT_FIRST, MAT_LAST = R[MAT_ROWS[0]], R[MAT_ROWS[-1]]
TON_ROWS = MAT_ROWS[:9]          # first nine are weight-based materials (吨)
TOTAL_ROW = R["TOTAL"]
MAT_NET = {
    "m_fe": f"=({ref('Wcore')}+{ref('shield')})/1000",
    "m_cuH": f"={ref('WcuH')}/1000",
    "m_cuL": f"={ref('WcuL')}/1000",
    "m_leads": f"={ref('Wleads')}/1000",
    "m_bar": f"={ref('Wbar')}/1000",
    "m_ins": f"={cls(13)}*({ref('Wcore')}+{ref('Wcu')})/1000",
    "m_oil": f"={ref('W_oil')}/1000",
    "m_steel": f"=MAX(0,({ref('Wtank')}-{coef('k_active')}*{ref('shield')})*{coef('k_plate')})/1000",
    "m_rad": f"={ref('nrad')}*{ref('radw')}/1000",
    "m_oltc": f"=IF({ref('tap_mode')}=\"有载\",1,0)",
    "m_detc": f"=IF({ref('tap_mode')}=\"无励磁\",1,0)",
    "m_cons": 1,
    "m_bHV": 3,
    "m_bLV": f"=IF({ref('S')}/(SQRT(3)*{ref('UL')})>{coef('I_2bush')},6,3)",
    "m_bN": f"=IF(LEFT({ref('connH')},2)=\"YN\",1,0)",
    "m_gas": 1,
    "m_prv": f"=IF({ref('S')}>=31500,2,1)",
    "m_thermo": 2,
    "m_tbox": 1,
    "m_fan": f"=IF({ref('cooling')}=\"ONAF\",2*{ref('nrad')},0)",
    "m_fbox": f"=IF({ref('cooling')}=\"ONAF\",1,0)",
    "m_gasket": 1,
}
MAT_SPEC = {
    "m_fe": f"={ref('grade')}",
    "m_cuL": f"={ref('lvtype')}",
    "m_rad": f"=\"PC-\"&{ref('radlen')}&\"×\"&{ref('radn')}&\"片 ×\"&{ref('nrad')}&\"组\"",
    "m_cons": f"={ref('consspec')}",
    "m_bHV": f"={cls(18)}&\"kV 级\"",
    "m_bLV": f"=IF({ref('UL')}<=11.5,\"24kV 级\",\"40.5kV 级\")",
}
MAT_LOSS = {"m_fe": 0.05, "m_cuH": 0.02, "m_cuL": 0.02, "m_leads": 0.02, "m_bar": 0.02, "m_ins": 0.25,
            "m_oil": 0.10, "m_steel": 0.05, "m_rad": None}
MAT_PRICE = {"m_fe": 1.325, "m_cuH": 5.2, "m_cuL": 6.05, "m_leads": 5.2, "m_bar": 5.2, "m_ins": 2.7,
             "m_oil": 0.75, "m_steel": 1.3, "m_rad": 1.0}
MAT_PRICE_LOOKUP = {"m_oltc": "有载开关 (套)", "m_detc": "无励磁开关 (只)", "m_cons": "储油柜",
                    "m_bHV": "高压套管 (只)", "m_bLV": "低压套管 (只)", "m_bN": "中性点套管 (只)",
                    "m_gas": "气体继电器", "m_prv": "压力释放阀", "m_thermo": "温度计", "m_tbox": "本体端子箱",
                    "m_fan": "风扇", "m_fbox": "风冷控制箱", "m_gasket": "胶垫"}

# ---- write the main sheet ----
for item in LAYOUT:
    key = item[0]
    rn = R[key]
    if key in ("SECTION", "SPACER", "NOTES"):
        continue
    if key == "TABLE_HEADER":
        continue
    if key == "TOTAL":
        continue
    if key.startswith("m_"):
        continue
    label, default, unit, note, kind = item[1], item[2], item[3], item[4], item[5]
    ws_est.cell(row=rn, column=2, value=label).font = LABEL_FONT
    ws_est.cell(row=rn, column=2).alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
    vc = ws_est.cell(row=rn, column=3)
    if key in FORMULAS:
        vc.value = FORMULAS[key]
        vc.font = LINK_FONT if "系数表" in FORMULAS[key] or "coef" in FORMULAS[key] else CALC_FONT
    elif default is not None:
        vc.value = default
        vc.font = INPUT_FONT
    else:
        vc.font = INPUT_FONT
    if kind != "text":
        vc.alignment = align_number()
        vc.number_format = NUMFMT.get(kind, "General")
    else:
        vc.alignment = align_text()
    ws_est.cell(row=rn, column=4, value=unit).font = NOTE_FONT
    ws_est.cell(row=rn, column=4).alignment = Alignment(horizontal="center", vertical="center")
    ws_est.merge_cells(start_row=rn, start_column=5, end_row=rn, end_column=12)
    nc = ws_est.cell(row=rn, column=5, value=note)
    nc.font = NOTE_FONT
    nc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=False)
    ws_est.row_dimensions[rn].height = 20

for key, text in [(k[0], k[1]) for k in LAYOUT if k[0] == "SECTION"]:
    section_bar(ws_est, R[key], 2, 12, text)
for item in LAYOUT:
    if item[0] in ("SPACER", "NOTES"):
        ws_est.row_dimensions[R[item[0]]].height = 8

# link-font detection above used a crude test; set precisely: rows whose formula touches another sheet -> green
for key, fml in FORMULAS.items():
    ws_est.cell(row=R[key], column=3).font = LINK_FONT if "!" in fml else CALC_FONT

# ---- section 四 table ----
hdr_row = R["TABLE_HEADER"]
headers = ["材料名称", "规格型号", "单位", "净用量", "工艺损耗 %", "损耗量", "实际耗料", "参考单价 (万元)", "参考成本 (万元)", "占比", "备注"]
for i, h in enumerate(headers):
    ws_est.cell(row=hdr_row, column=2 + i, value=h)
style_header_row(ws_est, hdr_row, 2, 12)
ws_est.row_dimensions[hdr_row].height = 32
for i, key in enumerate(MAT_ROWS):
    rn = R[key]
    item = next(x for x in LAYOUT if x[0] == key)
    ws_est.cell(row=rn, column=2, value=item[1])
    spec = MAT_SPEC.get(key, item[2])
    ws_est.cell(row=rn, column=3, value=spec)
    ws_est.cell(row=rn, column=4, value=item[3])
    ws_est.cell(row=rn, column=5, value=MAT_NET[key])
    if MAT_LOSS.get(key) is not None:
        ws_est.cell(row=rn, column=6, value=MAT_LOSS[key])
        ws_est.cell(row=rn, column=7, value=f"=E{rn}*F{rn}")
        ws_est.cell(row=rn, column=8, value=f"=E{rn}+G{rn}")
    else:
        ws_est.cell(row=rn, column=8, value=f"=E{rn}")        # components: no process loss (same as COST sheet)
    if key in MAT_PRICE:
        ws_est.cell(row=rn, column=9, value=MAT_PRICE[key])
    else:
        ws_est.cell(row=rn, column=9, value=f"=VLOOKUP({ref('vclass')},{P_TBL},{P_COL[MAT_PRICE_LOOKUP[key]]},FALSE)")
    ws_est.cell(row=rn, column=10, value=f"=H{rn}*I{rn}")
    ws_est.cell(row=rn, column=11, value=f"=IF($J${TOTAL_ROW}=0,0,J{rn}/$J${TOTAL_ROW})")
    ws_est.cell(row=rn, column=12, value=item[4])
    style_data_row(ws_est, rn, 2, 12, i)
    ws_est.cell(row=rn, column=3).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    for c in (5, 6, 7, 8, 9, 10):
        ws_est.cell(row=rn, column=c).alignment = align_number()
    ws_est.cell(row=rn, column=5).number_format = "0.000"
    ws_est.cell(row=rn, column=6).number_format = "0%"
    ws_est.cell(row=rn, column=7).number_format = "0.000"
    ws_est.cell(row=rn, column=8).number_format = "0.000"
    ws_est.cell(row=rn, column=9).number_format = "0.000"
    ws_est.cell(row=rn, column=10).number_format = "0.00"
    ws_est.cell(row=rn, column=11).number_format = "0.0%"
    ws_est.cell(row=rn, column=11).alignment = align_number()
    ws_est.cell(row=rn, column=12).font = NOTE_FONT
    ws_est.cell(row=rn, column=12).alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    ws_est.row_dimensions[rn].height = 30
    if MAT_LOSS.get(key) is not None:
        ws_est.cell(row=rn, column=6).font = INPUT_FONT
    if key in MAT_PRICE:
        ws_est.cell(row=rn, column=9).font = INPUT_FONT
    else:
        ws_est.cell(row=rn, column=9).font = LINK_FONT
    if not isinstance(MAT_NET[key], str):
        ws_est.cell(row=rn, column=5).font = INPUT_FONT      # fixed component quantity: user-editable

# totals
rn = TOTAL_ROW
ws_est.cell(row=rn, column=2, value="小计")
ws_est.cell(row=rn, column=3, value="吨计材料合计（第 1～9 项）")
ws_est.cell(row=rn, column=4, value="吨")
first_ton, last_ton = R[TON_ROWS[0]], R[TON_ROWS[-1]]
ws_est.cell(row=rn, column=5, value=f"=SUM(E{first_ton}:E{last_ton})")
ws_est.cell(row=rn, column=7, value=f"=SUM(G{first_ton}:G{last_ton})")
ws_est.cell(row=rn, column=8, value=f"=SUM(H{first_ton}:H{last_ton})")
ws_est.cell(row=rn, column=10, value=f"=SUM(J{MAT_FIRST}:J{MAT_LAST})")
ws_est.cell(row=rn, column=11, value=1)
style_total_row(ws_est, rn, 2, 12)
for c, fmt in ((5, "0.000"), (7, "0.000"), (8, "0.000"), (10, "0.00"), (11, "0.0%")):
    ws_est.cell(row=rn, column=c).number_format = fmt
    ws_est.cell(row=rn, column=c).alignment = align_number()
ws_est.cell(row=rn, column=3).alignment = Alignment(horizontal="left", vertical="center")
ws_est.row_dimensions[rn].height = 26

# unit-consumption rows (section 五)
ws_est.cell(row=R["u_fe"], column=3, value=f"=({ref('Wcore')}+{ref('shield')})/{ref('S')}").number_format = "0.000"
ws_est.cell(row=R["u_cu"], column=3, value=f"={ref('Wcu')}/{ref('S')}").number_format = "0.000"
ws_est.cell(row=R["u_oil"], column=3, value=f"={ref('W_oil')}/{ref('S')}").number_format = "0.000"
ws_est.cell(row=R["u_steel"], column=3, value=f"=E{R['m_steel']}*1000/{ref('S')}").number_format = "0.000"
ws_est.cell(row=R["u_total"], column=3, value=f"={ref('W_total')}/{ref('S')}").number_format = "0.000"
for k in ("u_fe", "u_cu", "u_oil", "u_steel", "u_total"):
    ws_est.cell(row=R[k], column=3).font = CALC_FONT
    ws_est.cell(row=R[k], column=3).alignment = align_number()

# notes
notes = [
    "使用说明：",
    "1. 在「一、基本参数」中输入容量、电压、接法、阻抗、调压方式与冷却方式；「二、设计假设」默认为参考机 SZ20-10000/35 的取值，有工厂经验数据时可修改。",
    "2. 「四、耗材量估算结果」中净用量按估算模型计算，工艺损耗与参考单价（蓝色）可按工厂实际修改；实际耗料 = 净用量 × (1 + 工艺损耗)。",
    "3. 所有经验系数集中在「系数表」按电压等级管理；35kV 级已按参考机校准（见「校核记录」），其它电压等级为经验值，建议用工厂实际数据校准后再用于报价。",
    "4. 适用范围：三相双绕组、50Hz、10～220kV 级油浸式电力变压器；三绕组、自耦、单相变压器不在本表范围内。",
    "5. 绝缘件按「(硅钢片 + 铜重) × 绝缘件比例」估算，35kV 默认 32.6% 对应参考机 COST 表的 3 t 固定值；该值与 JSD 器身重 1.15 系数口径存在差异，请与工厂核实后调整。",
]
for i, t in enumerate(notes):
    c = ws_est.cell(row=R_NOTES_START + i, column=2, value=t)
    c.font = NOTE_FONT if i else font_subheader()
    c.alignment = Alignment(horizontal="left", vertical="center")
ws_est.freeze_panes = "C5"
ws_est.sheet_view.showGridLines = False
ws_est.sheet_properties.tabColor = PRIMARY
ws_est.page_setup.orientation = "portrait"
ws_est.page_setup.fitToWidth = 1
ws_est.page_setup.fitToHeight = 0
from openpyxl.worksheet.properties import PageSetupProperties
ws_est.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
ws_est.print_area = f"A1:L{R_NOTES_START + len(notes)}"

# ---- data validations ----
def add_dv(ws, formula, cells, allow_blank=True, prompt=None):
    dv = DataValidation(type="list", formula1=formula, allow_blank=allow_blank, showDropDown=False)
    if prompt:
        dv.promptTitle, dv.prompt, dv.showInputMessage = "取值", prompt, True
    ws.add_data_validation(dv)
    for cell in cells:
        dv.add(ws[cell])

add_dv(ws_est, '"Y,YN,D"', [f"C{R['connH']}"], False, "高压绕组接法：Y / YN / D")
add_dv(ws_est, '"d,y,D,Y"', [f"C{R['connL']}"], False, "低压绕组接法：d / y / D / Y")
add_dv(ws_est, '"有载,无励磁"', [f"C{R['tap_mode']}"], False)
add_dv(ws_est, '"ONAN,ONAF"', [f"C{R['cooling']}"], False)
add_dv(ws_est, "'系数表'!$B$5:$B$9", [f"C{R['vover']}"], True, "留空则按高压电压自动判断")
add_dv(ws_est, LOSS_GRADES.replace("$", ""), [f"C{R['grade']}"], False, "从硅钢片损耗表列名中选择")
add_dv(ws_est, '"纸包扁线,换位导线,组合导线"', [f"C{R['lvtype']}"], False)
dv_pos = DataValidation(type="decimal", operator="greaterThan", formula1="0", allow_blank=True)
ws_est.add_data_validation(dv_pos)
for k in ("S", "UH", "UL", "uk", "tap_rng", "freq", "Bm", "kstack", "JH", "JL", "radlen", "radn", "shield", "oilmisc", "Dover"):
    dv_pos.add(ws_est[f"C{R[k]}"])

# ----------------------------------------------------------------------------------------------
# 校核记录
# ----------------------------------------------------------------------------------------------
setup_sheet(ws_cal, title="校核记录（估算值 vs 参考机实际值）", last_col=7)
ws_cal.row_dimensions[3].height = 32
ws_cal["B3"] = ("参考机：SZ20-10000/35（30074H-10M 电磁计算单 + COST 表）。「本表估算值」列实时链接「估算表」，"
                "在估算表中填入参考机参数并采用默认系数时，各项偏差应 ≤ 2%。")
ws_cal["B3"].font = NOTE_FONT
CHECKS = [
    ("铁心直径 D (mm)", 430, "JSD!V24", "D", "0"),
    ("心柱净截面 Ac (cm²)", 1327.49, "JSD!Q27", "Ac", "0.0"),
    ("窗高 Hw (mm)", 780, "JSD!AH25", "Hw", "0"),
    ("铁轭中心距 M0 (mm)", 785, "JSD!AM25", "M0", "0"),
    ("匝电压 et (V)", 51.2195, "JSD!DD7", "et", "0.000"),
    ("高压匝数", 395, "JSD!BI11", "NH", "0.0"),
    ("低压匝数", 205, "JSD!DL11", "NL", "0.0"),
    ("硅钢片重 (kg)", 6399, "JSD!K19", "Wcore", "0"),
    ("高压绕组铜重 (kg)", 1645, "JSD!BM26+CC26", "WcuH", "0"),
    ("低压绕组铜重 (kg)", 1160, "JSD!CX26+DM26", "WcuL", "0"),
    ("铜导线重合计 (kg)", 2805, "JSD!K20", "Wcu", "0"),
    ("器身重 (kg)", 10600, "JSD!K22", "W_active", "0"),
    ("油箱长 L (mm)", 3100, "JSD!P34", "tL", "0"),
    ("油箱宽 W (mm)", 1000, "JSD!S34", "tW", "0"),
    ("油箱高 H (mm)", 1725, "JSD!V34", "tH", "0"),
    ("油箱有效容积 (L)", 4756.9, "JSD!AK44", "V", "0"),
    ("空载损耗 P0 (W)", 5780, "JSD!AL32", "P0", "0"),
    ("负载损耗 Pk (W)", 42390, "JSD!EH15", "Pk", "0"),
    ("散热器组数", 8, "JSD!EC45", "nrad", "0"),
    ("散热器自重合计 (kg)", 2040, "JSD!K41", None, "0"),
    ("箱内油重 (kg)", 2591, "JSD!U47", "oiltank", "0"),
    ("储油柜油重 (kg)", 380, "JSD!U53", "consoil", "0"),
    ("总油重 (kg)", 3800, "JSD!U55", "W_oil", "0"),
    ("油箱重 (kg)", 2910, "JSD!K32+K38", "Wtank", "0"),
    ("钢板采购量 (t)", 5.36, "COST!E11", "m_steel", "0.00"),
    ("绝缘件 (t)", 3.0, "COST!E12", "m_ins", "0.00"),
    ("总重 (kg)", 20690, "JSD!K59", "W_total", "0"),
]
cal_rows = []
for name, actual, src, key, fmt in CHECKS:
    if key is None:
        est = f"='{S_EST}'!$E${R['m_rad']}*1000"
    elif key.startswith("m_"):
        est = f"='{S_EST}'!$E${R[key]}"
    else:
        est = f"='{S_EST}'!$C${R[key]}"
    cal_rows.append((name, actual, src, est, fmt))
hdr, cal_last = write_table(ws_cal, 5, ["项目", "参考实际值", "参考来源", "本表估算值", "偏差", "判定"], 
                            [[n, a, s, e, None, None] for (n, a, s, e, f) in cal_rows])
for i, (name, actual, src, est, fmt) in enumerate(cal_rows):
    rn = 6 + i
    ws_cal.cell(row=rn, column=5, value=est).font = LINK_FONT
    ws_cal.cell(row=rn, column=6, value=f"=IF(C{rn}=0,0,(E{rn}-C{rn})/C{rn})")
    ws_cal.cell(row=rn, column=7, value=f'=IF(ABS(F{rn})<=0.02,"OK","偏差大")')
    ws_cal.cell(row=rn, column=3).number_format = fmt
    ws_cal.cell(row=rn, column=5).number_format = fmt
    ws_cal.cell(row=rn, column=6).number_format = "0.0%"
    for c in (3, 5, 6):
        ws_cal.cell(row=rn, column=c).alignment = align_number()
    ws_cal.cell(row=rn, column=7).alignment = Alignment(horizontal="center", vertical="center")
from openpyxl.formatting.rule import FormulaRule
ws_cal.conditional_formatting.add(f"G6:G{cal_last}", FormulaRule(formula=[f'G6="OK"'], fill=CF_POSITIVE_FILL, font=CF_POSITIVE_FONT))
ws_cal.conditional_formatting.add(f"G6:G{cal_last}", FormulaRule(formula=[f'G6="偏差大"'], fill=CF_NEGATIVE_FILL, font=CF_NEGATIVE_FONT))
for col, w in zip("BCDEFG", (28, 14, 16, 14, 10, 10)):
    ws_cal.column_dimensions[col].width = w

# 历史记录 (blank log for future calibration)
r0 = cal_last + 2
section_bar(ws_cal, r0, 2, 14, "历史记录（拿到工厂实际 BOM / 电磁计算单后填写，用于校准系数表）")
hist_headers = ["型号", "容量 kVA", "高压 kV", "低压 kV", "阻抗 %", "调压方式", "冷却方式",
                "实际硅钢片 t", "实际铜线 t", "实际油 t", "实际钢板 t", "实际绝缘 t", "实际总重 kg", "备注"]
hist_hdr = r0 + 1
for i, h in enumerate(hist_headers):
    ws_cal.cell(row=hist_hdr, column=2 + i, value=h)
style_header_row(ws_cal, hist_hdr, 2, 1 + len(hist_headers))
ws_cal.row_dimensions[hist_hdr].height = 32
for i in range(20):
    rn = hist_hdr + 1 + i
    style_data_row(ws_cal, rn, 2, 1 + len(hist_headers), i)
    ws_cal.row_dimensions[rn].height = 20
    for c in range(2, 2 + len(hist_headers)):
        ws_cal.cell(row=rn, column=c).font = INPUT_FONT if c > 2 else INPUT_FONT
hist_last = hist_hdr + 20
r1 = hist_last + 2
cal_notes = [
    "校准方法：① 用估算表输入该型号参数得到估算值；② 把工厂实际值填入上表；③ 比较各项偏差，优先调整「系数表」中对应电压等级行的 Kd / 窗高附加 / 中心距附加 / 匝长附加 / 油箱面密度 / 绝缘件比例；",
    "④ 硅钢片偏差 → 调 Kd 或直接填铁心直径、窗高附加；铜线偏差 → 调电密 J、匝长附加、低压附加系数；油 / 钢板偏差 → 调油箱余量、油箱宽附加与面密度；散热器组数偏差 → 调热负荷 q_s。",
    "注：参考文件 JSD!CX15 显示「匝数不对」为原表高压段匝数排布校验提示，与本估算表无关。",
]
for i, t in enumerate(cal_notes):
    c = ws_cal.cell(row=r1 + i, column=2, value=t)
    c.font = NOTE_FONT
for col in "HIJKLMNO":
    ws_cal.column_dimensions[col].width = max(ws_cal.column_dimensions[col].width or 0, 12)
ws_cal.freeze_panes = "C6"
ws_cal.sheet_properties.tabColor = ACCENT_POSITIVE

# ----------------------------------------------------------------------------------------------
# 使用说明
# ----------------------------------------------------------------------------------------------
setup_sheet(ws_help, title="使用说明", last_col=6)
HELP = [
    ("一、用途", "根据容量、电压、接法、阻抗、调压方式、冷却方式等基本参数，快速估算油浸式电力变压器的主要耗材量，供询价阶段估价、采购周期评估与报价审核使用，不能替代工厂的电磁计算单。"),
    ("二、使用步骤", "1. 在「估算表」第一节填写基本参数（蓝色字体）。2. 如有工厂经验值，修改第二节设计假设（硅钢片牌号、磁密、电密、铁心直径等）。3. 在第四节读取各材料净用量、实际耗料；工艺损耗与参考单价可按实际修改。"),
    ("三、口径说明", "净用量 = 按几何/电磁关系计算的材料净重；工艺损耗 = 加工过程中的损耗比例（硅钢片 5%、铜线 2%、油 10%、钢板 5%、绝缘件 25%，参照原 COST 表）；实际耗料 = 净用量 × (1 + 工艺损耗)，即采购量。"),
    ("四、计算模型", "铁心：D = Kd·SN^0.25（或手动给定）→ 铁心数据表查截面与角重 → 硅钢片重 = 7.65·Ac·(3Hw+4M0)/10⁴ + 角重，其中 Hw = D + h_w，M0 = D + 2b。"
                   "绕组：匝电压 et = 4.44·f·Bm·Ac → 匝数 = 相电压/et，截面 = 相电流/J → 铜重 = 3·匝数·平均匝长·截面·8.9，平均匝长 = π·(D + a)。"
                   "油箱：由 M0、窗高及各项余量推算长宽高 → 容积 → 箱内油 = 0.9·容积 − 硅钢片重/7.4 − 铜重/3.4；油箱重 = 面密度 × 表面积。"
                   "散热器：由空载/负载损耗与目标热负荷 382 W/m² 确定组数，查散热器表得自重与油重。"),
    ("五、已校准范围", "35kV 级按 SZ20-10000/35（30074H-10M）校准，各项偏差 ≤ 2%（见「校核记录」）。10 / 66 / 110 / 220kV 级系数为经验值，必须用工厂实际数据校准后再用于报价。"),
    ("六、已知局限", "仅适用于三相双绕组、50Hz；同容量不同损耗标准（能效等级）需通过电密 J 与磁密 Bm 反映；调压范围仅作记录，铜重按额定匝数计算（参考机口径）；绝缘件 3 t 为参考机 COST 表固定值，口径待工厂核实。"),
    ("七、维护", "系数集中在「系数表」；铁心数据表、硅钢片损耗表、散热器表、储油柜规格来自参考文件，可在各表末尾追加新规格（追加后请同步扩展公式引用范围）。新增实际设计请记入「校核记录」历史记录。"),
]
rn = 4
for head, body in HELP:
    section_bar(ws_help, rn, 2, 6, head)
    ws_help.merge_cells(start_row=rn + 1, start_column=2, end_row=rn + 1, end_column=6)
    c = ws_help.cell(row=rn + 1, column=2, value=body)
    c.font = LABEL_FONT
    c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
    ws_help.row_dimensions[rn + 1].height = 14 * (len(body) // 60 + 1) + 8
    rn += 3
ws_help.column_dimensions["B"].width = 22
for col in "CDEF":
    ws_help.column_dimensions[col].width = 30
ws_help.sheet_properties.tabColor = NEUTRAL_600

# order sheets
wb._sheets = [ws_est, ws_coef, ws_cal, ws_core, ws_loss, ws_rad, ws_cons, ws_help]
# print setup for reference sheets
from openpyxl.worksheet.properties import PageSetupProperties
for ws in (ws_coef, ws_cal, ws_core, ws_loss, ws_rad, ws_cons, ws_help):
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
for ws in (ws_core, ws_loss, ws_rad, ws_cons):
    ws.print_title_rows = "4:4"
wb.properties.creator = "Z.ai"
wb.save(OUT_PATH)
print("saved", OUT_PATH)
print("rows:", {k: R[k] for k in ("vclass", "D", "Wcore", "Wcu", "V", "nrad", "W_oil", "W_total")}, "materials", MAT_FIRST, MAT_LAST, "total", TOTAL_ROW)
print("coef cells:", C["k_active"], C["q_s"], "| P_TBL", P_TBL, "| LOSS", LOSS_TBL, LOSS_GRADES)
