# -*- coding: utf-8 -*-
"""模板页的计算块：基本参数 / 结构方案 / 计算过程 / 校核区 / 部件清单 / 物料清单 / 重量与成本。

每个块只往 Sheet 里追加行、登记 key；公式里的 {key} 由 Sheet.F() 换成单元格地址。
model.py 是同一条链的纯 Python 版，两边 key 同名。部件数量的默认规则两边共用规则名（QTY_XL / model.rules）。
"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment
from openpyxl.worksheet.datavalidation import DataValidation

from base import (CF_NEGATIVE_FILL, CF_NEGATIVE_FONT, CF_POSITIVE_FILL, CF_POSITIVE_FONT, CF_WARNING_FILL,
                  CF_WARNING_FONT, setup_sheet, style_header_row, style_total_row)

from .model import MAT_LOSS
from .sheet_builder import CALC_FONT, INPUT_FONT, LABEL_FONT, LINK_FONT, MISS_FONT, NOTE_FONT, Sheet, USE_FONT, align_number

QTY_XL = {
    "oltc": '=IF({tap_mode}="有载",1,0)',
    "detc": '=IF({tap_mode}="无励磁",1,0)',
    "yn": '=IF(LEFT({connH},2)="YN",1,0)',
    "lv_bush": "=IF({S}/(SQRT(3)*{UL})>{I_2bush},6,3)",
    "nrad": "={nrad}",
    "valves2": "=2*{nrad}",
    "fan": '=IF({cooling}="ONAN",0,{fan_per_rad}*{nrad})',
    "fbox": '=IF({cooling}="ONAN",0,1)',
    "prv": "=IF({S}>=31500,2,1)",
}

WINDING_TYPES = ["连续式", "内屏连续式", "层式", "单螺旋", "双螺旋", "四螺旋"]
CONDUCTORS = ["纸包扁线", "换位导线", "组合导线"]
TAG = "【仅单台依据，待核】"
BLANK_OK = {"p0_g", "pk_g", "ins_loss_fixed", "proj"}       # 允许留空的输入（留空时采用值也是空）
TAB_COLORS = {"T35": "1B7D46", "T220": "D4820A", "T110": "C0392B"}

COMMON_ROWS = [
    ("rho_fe", "硅钢片密度", "g/cm³", "", "2"),
    ("rho_cu", "铜密度", "g/cm³", "", "2"),
    ("c_pk", "电阻损耗系数", "", "3I²R = 系数 × Σ(J²·裸铜重)", "3"),
    ("k_active", "器身系数", "", "器身重 = (硅钢片 + 铜导线) × 系数；35kV、220kV 两台计算单实测都是 1.15", "3"),
    ("disp_fe", "铁心排油系数", "", "排油重 = 硅钢片重 / 系数", "1"),
    ("disp_cu", "铜排油系数", "", "排油重 = 铜导线重 / 系数", "1"),
    ("ux_c", "阻抗公式系数", "", "UX% = 系数 × I·N·ΣD·ρ / (H_w·et·10⁴)；I 为绕组支路电流，ΣD 用幅向 × 平均半径 (cm²)", "1"),
    ("k_step", "铁心直径超出数据表时的截面填充系数", "", "", "2"),
    ("k_corner_small", "铁心直径超出数据表时的角重系数", "", "", "2"),
    ("k_wall", "箱壁散热面折减", "", "", "2"),
    ("k_top", "箱盖散热面折减", "", "", "2"),
]


def _interp(x, xs, ys, p):
    return (f"INDEX({ys},{p})+({x}-INDEX({xs},{p}))*(INDEX({ys},{p}+1)-INDEX({ys},{p}))"
            f"/(INDEX({xs},{p}+1)-INDEX({xs},{p}))")


def dv_list(ws, ref, items):
    """下拉：items 是字面列表，或带页名的区域引用。"""
    formula = items.lstrip("=") if isinstance(items, str) else '"' + ",".join(items) + '"'
    dv = DataValidation(type="list", formula1=formula, allow_blank=True, showDropDown=False)
    ws.add_data_validation(dv)
    dv.add(ref)
    return dv


def setup(ws, t):
    setup_sheet(ws, title=f"{t.sheet}｜{t.title}", last_col=14)
    ws.row_dimensions[3].height = 36
    ws.merge_cells("B3:N3")
    c = ws["B3"]
    c.value = f"标定状态：{t.status}。{t.status_note}"
    c.font = NOTE_FONT
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
    cols, widths = "BCDEFGHIJKLMN", (34, 22, 17, 14, 10, 11, 11, 11, 11, 11, 11, 46, 8)   # G:L 说明合并；M 备注；N 进本体
    assert len(cols) == len(widths)
    for col, w in zip(cols, widths):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "B6"
    ws.sheet_properties.tabColor = TAB_COLORS.get(t.tid, "1B2A4A")


def build(ws, t, R):
    s = Sheet(ws)
    core5, tv = t.core == "5柱", t.tap == "tv"
    p, W = t.p, t.warn
    tri_rows = []

    def inp(key, label, unit="", note="", fmt="2"):
        w = key in W
        s.inp(key, label, p.get(key), unit, note + (TAG if w else ""), fmt, warn=w, blank=key in BLANK_OK)

    def tri(key, label, auto, unit="", note="", fmt="2"):
        w = key in W
        tri_rows.append(s.row)
        s.tri(key, label, auto, unit, note + (TAG if w else ""), fmt, over=t.over.get(key), warn=w)

    def calc(key, label, formula, unit="", note="", fmt="2", defer=False):
        s.calc(key, label, formula, unit, note, fmt, defer)

    def price(name):
        """按物料名查「价格表」；没填价 → ""（模板页会标待补）。name 是带引号的字面量或一段表达式。"""
        m = f"MATCH({name},{R['PRICE_KEY']},0)"
        return f'IF(ISNUMBER(INDEX({R["PRICE_VAL"]},{m})),INDEX({R["PRICE_VAL"]},{m}),"")'

    def warn_if_pos(key):
        s.ws.conditional_formatting.add(s.ref(key), FormulaRule(formula=[f"{s.ref(key)}>0"], font=CF_NEGATIVE_FONT))

    # ============================================================ 一、基本参数
    s.columns()
    s.section("一、基本参数（询价已知；蓝色为输入）")
    inp("proj", "项目 / 型号", "", "", None)
    s.ws[f"E{s.row_of['proj']}"] = None                   # 型号较长：采用值列留空，让文字向右溢出显示
    inp("S", "额定容量 SN", "kVA", "三相双绕组", "0")
    inp("UH", "高压额定电压", "kV", "", "2")
    inp("connH", "高压绕组接法", "", "Y / YN / D（星形接法相电压 = 线电压 ÷ √3）", None)
    inp("UL", "低压额定电压", "kV", "", "2")
    inp("connL", "低压绕组接法", "", "d / y / D / Y（d 接时绕组支路电流 = 线电流 ÷ √3）", None)
    inp("tap_mode", "调压方式", "", "有载 / 无励磁（有载时油箱加长开关段）", None)
    inp("tap_rng", "调压范围 ±", "%", "如 ±3×2.5% 填 7.5", "2")
    inp("uk", "短路阻抗 uk（保证值）", "%", "校核区算出 UX 后与它对比", "2")
    inp("cooling", "冷却方式", "", "ONAN / ONAN/ONAF / ONAF（非 ONAN 配风机及控制箱）", None)
    inp("freq", "频率", "Hz", "", "0")
    inp("p0_g", "空载损耗保证值", "kW", "只用于校核区对比，可留空", "1")
    inp("pk_g", "负载损耗保证值", "kW", "只用于校核区对比，可留空", "1")
    s.dv("connH", ["Y", "YN", "D"])
    s.dv("connL", ["d", "y", "D", "Y"])
    s.dv("tap_mode", ["有载", "无励磁"])
    s.dv("cooling", ["ONAN", "ONAN/ONAF", "ONAF"])

    # ============================================================ 二、结构方案
    s.section("二、结构方案（默认 = 锚点机取值；只改需要变的蓝格）")
    s.note(f"本模板固定的结构：{t.title}。要换结构（如 3柱↔5柱、加/去独立调压线圈）请用脚本生成另一张模板，不要在本页硬改。"
           "三、四区的「自动值 | 手动覆盖（蓝）| 采用值」：覆盖格留空就用自动值，填了就用你填的。橙色 = 只有单台依据或没有真值。", 32)
    n_def = len([v for v in t.over.values() if v not in (None, "")])
    calc("n_over", "当前生效的手动覆盖", "=COUNTA(D{__tri_first}:D{__tri_last})", "项",
         f"三、四区覆盖格里填了值的数量，其中 {n_def} 项是锚点机自带的（见各行说明）。换单前逐项确认，不需要的清空", "0", defer=True)
    s.ws.conditional_formatting.add(s.ref("n_over"), FormulaRule(formula=[f"{s.ref('n_over')}>0"], fill=CF_WARNING_FILL, font=CF_WARNING_FONT))

    s.sub("铁心")
    inp("Kd", "铁心直径系数 Kd", "", "D = Kd·SN^0.25，按 10mm 取整", "3")
    inp("grade", "硅钢片牌号", "", "从「硅钢片损耗表」的列名里选；决定单位铁损", None)
    inp("Bm", "工作磁密 Bm", "T", "", "3")
    inp("kstack", "叠片系数", "", "0.23～0.30mm 片取 0.96～0.97", "2")
    inp("h_w", "窗高附加 h_w", "mm", "窗高 Hw = D + h_w", "0")
    inp("fe_extra", "硅钢片附加量", "kg", "铁心计算之外的硅钢（铁心附件等）；硅钢片 = 铁心重 + 附加量", "0")
    if core5:
        inp("r_side", "旁柱截面 / 上轭截面", "", "图纸未给旁轭截面，按与上轭相同处理", "3")
        inp("k5", "5柱铁心重系数 k5", "", "由锚点机铁心重反推（图纸没有心柱/轭/旁轭分项）", "5")
    inp("h_y", "轭高附加 h_y", "mm", "轭高 = D/2 + h_y；油箱高也用它", "0")
    if core5:
        inp("c_side", "旁柱间距附加", "mm", "旁M0 = 线圈外半径 + 附加量（图纸 830+217.5+57.5）", "0")
    s.dv("grade", "=" + R["LOSS_GRADES"])

    s.sub("绝缘半径链（决定中心距 M0 和各绕组平均匝长）")
    inp("c_in", "铁心外缘到低压内径", "mm", "", "0")
    inp("a_LV", "低压幅向尺寸", "mm", "", "1")
    inp("duct", "主空道（低压—高压）", "mm", "", "0")
    inp("a_HV", "高压幅向尺寸", "mm", "", "1")
    if tv:
        inp("gap_ht", "高压—调压空道", "mm", "", "0")
        inp("a_TV", "调压线圈幅向尺寸", "mm", "", "1")
    inp("gap_ph", "相间距离", "mm", "M0 = 2×线圈外半径 + 相间距离", "0")
    inp("c_hw", "线圈电高度 / 窗高", "", "阻抗校核用：35kV 675/780，220kV 1510/1770", "4")
    inp("S_ref", "参考容量", "kVA", "容量不等于它时，幅向尺寸、油箱余量、引线等按 (SN/参考容量)^指数 缩放", "0")
    inp("k_exp_build", "幅向尺寸随容量指数", "", "幅向 × (SN/参考容量)^指数", "2")

    s.sub("线圈")
    winds = [("H", "高压"), ("L", "低压")] + ([("T", "调压")] if tv else [])
    for x, nm in winds:
        inp(f"w_{x}", f"{nm}绕组型式", "", "仅作标识", None)
        inp(f"c_{x}", f"{nm}导线类型", "", "决定物料清单取哪一行单价", None)
        inp(f"J_{x}", f"{nm}电密 J", "A/mm²", "导线截面 = 绕组电流 / 电密", "2")
        inp(f"kp_{x}", f"{nm}纸绝缘及附加系数", "", f"{nm}导线重 = 裸铜重 × 本系数", "4")
        if x != "T":
            s.dv(f"w_{x}", WINDING_TYPES)
        s.dv(f"c_{x}", CONDUCTORS)
    if tv:
        inp("cu_extra", "其它导线（屏蔽线等）", "kg", "并入铜导线重合计", "0")
        inp("tv_in", "额定分接下调压线圈是否计入 I²R", "", "0 = 不计（图纸口径），1 = 计入", "0")
    else:
        inp("k_tap_in", "调压附加铜重系数", "", "线段内调压的附加匝按 调压范围% × 本系数 计；锚点机按 0（只按额定匝数）", "2")

    s.sub("油箱")
    inp("L_e1", "油箱长：端部余量①", "mm",
        "L = 余量① + 有载开关段 + 2×M0 + 余量②" + (" + 2×旁M0" if core5 else ""), "0")
    inp("L_oltc", "有载开关段宽", "mm", "有载调压时计入，无励磁时为 0", "0")
    inp("L_e2", "油箱长：端部余量②", "mm", "", "0")
    inp("c_W", "油箱宽附加", "mm", "W = 2×线圈外半径 + 附加", "0")
    inp("c_bot", "油箱高：底部余量", "mm", "H = 余量 + 窗高 + 2×(D/2 + 轭高附加)", "0")
    inp("c_top", "油箱高：顶部余量", "mm", "", "0")
    inp("k_vol", "容积系数", "", "箱内体积 = L×W×H×容积系数", "4")
    inp("fill_oil", "空箱装油系数", "", "空箱装油 = 箱内体积 × 本系数", "4")
    inp("q_tank", "油箱面密度", "kg/m²", "油箱重 = 面密度 × 表面积，随容量^指数 放大", "2")
    inp("r_up", "上节油箱占比", "", "上节 / 下节拆分", "3")
    inp("k_plate", "钢材（钢板）系数", "", "钢材采购量 = (油箱重 − 1.15×磁屏蔽) × 本系数（COST 表口径）", "2")
    inp("shield", "磁屏蔽硅钢重", "kg", "无磁屏蔽填 0", "0")
    inp("leads_t", "引线基准", "t", "引线重 = 基准 × (SN/参考容量)^指数", "2")
    inp("bar_t", "铜排基准", "t", "铜排重 = 基准 × (SN/参考容量)^指数", "2")
    inp("bushing_w", "套管总重", "kg", "计算单 / COST 只给套管总重，没给单只重量", "0")
    inp("bush_in_tank", "套管是否计入「油箱及附件重」", "1/0", "35kV 计入；220kV 图纸把套管算在可拆卸附件里", "0")
    inp("misc_w", "其它附件重", "kg", "计算单只给合计、清单里没有对应部件的部分，记在这里", "0")

    s.sub("油")
    inp("k_conserv", "储油柜油量比", "", "建议储油柜油重 ≥ 本系数 × (箱内油 + 散热器油)", "2")
    inp("conserv_factor", "储油柜油重系数", "", "储油柜油重 = 规格油重 × 本系数", "2")
    inp("conserv_kit", "储油柜成套系数", "", "储油柜重 = 规格自重 × 本系数（含支架、管路、吸湿器）", "2")
    inp("oil_riser", "升高座油重", "kg", "无升高座填 0", "0")
    inp("oil_body", "器身吸油", "kg", "", "0")
    inp("oil_misc", "其它油量", "kg", "套管、净油器等", "0")

    s.sub("损耗与散热（校核区用）")
    inp("k_joint", "空载损耗接缝系数", "", "P0 = 铁心重 × 单位铁损 × 本系数", "2")
    inp("k_lead", "引线损耗比例", "", "占绕组电阻损耗", "4")
    inp("k_eddy", "涡流损耗比例", "", "占绕组电阻损耗", "4")
    inp("k_stray", "结构损耗系数", "W/(kVA·%)", "结构损耗 = 系数 × 容量 × UX", "3")
    inp("k_temp", "负载损耗温度修正", "", "散热器选型用", "3")
    inp("q_s", "散热面目标热负荷", "W/m²", "散热器组数 = 向上取整[(P0 + 修正Pk)/q − 油箱散热面] ÷ 每组面积", "0")
    inp("rad_pick", "散热器型号", "", "从「散热器表」里选；五区散热器行和组数都跟着它变", None)
    if t.temp:
        inp("loss_max_ratio", "最大分接总损耗系数", "", "最大分接总损耗 / 额定分接总损耗（图纸 435/376.9）", "3")
    s.dv("rad_pick", "=" + R["RAD_KEY"])

    s.sub("物料")
    inp("k_ins", "绝缘件比例", "", "绝缘件净用量 = 本系数 × (铁心重 + 铜导线重)", "4")
    inp("ins_loss_fixed", "绝缘件损耗量（手填）", "t", "35kV 的 COST 表是手填的 0.58t；留空则按 25% 计", "2")
    inp("extra_w", "总重附加量", "kg", "", "0")

    s.sub("通用常数（一般不用改）")
    inp("k_et", "匝电压系数", "", "et = 系数 × f × Bm × Ac；35kV 计算单用 4.44，220kV 计算单用 4.4444", "4")
    inp("k_ux", "阻抗附加系数", "", "35kV 计算单公式末尾 ×1.01；220kV 为 1", "3")
    inp("k_exp_clear", "油箱余量随容量指数", "", "容量大于参考容量时，余量按 (SN/参考容量)^指数 放大", "2")
    inp("q_tank_exp", "油箱面密度随容量指数", "", "", "2")
    inp("k_exp_leads", "引线 / 铜排随容量指数", "", "", "2")
    inp("I_2bush", "低压每相 2 只套管的电流阈值", "A", "", "0")
    inp("fan_per_rad", "每组散热器配风机数", "只", "", "0")
    for key, label, unit, note, fmt in COMMON_ROWS:
        inp(key, label, unit, note, fmt)

    # ============================================================ 三、计算过程
    s.blank()
    s.section("三、计算过程（自动，供核对；有工厂给定值就填覆盖格）")
    CD, CA, CY, CC = R["CORE_D"], R["CORE_AC"], R["CORE_AY5"], R["CORE_CW"]
    outc = f"OR({{D}}<MIN({CD}),{{D}}>MAX({CD}))"
    tri("D", "铁心直径 D", "=ROUND({Kd}*{S}^0.25/10,0)*10", "mm", "", "0")
    calc("pcore", "铁心数据表定位", f"=IFERROR(MIN(MATCH({{D}},{CD},1),COUNT({CD})-1),1)", "", "按直径在「铁心数据表」里插值的位置", "0")
    tri("Ac", "心柱净截面", f"=(IF({outc},{{k_step}}*PI()/4*({{D}}/10)^2,{_interp('{D}', CD, CA, '{pcore}')}))*{{kstack}}",
        "cm²", "铁心数据表按直径插值 × 叠片系数", "1")
    if core5:
        tri("Ay", "上轭净截面", f"=IF({_interp('{D}', CD, CY, '{pcore}')}<=0,0.537*{{Ac}},({_interp('{D}', CD, CY, '{pcore}')})*{{kstack}})",
            "cm²", "铁心数据表「半截面轭」× 叠片系数", "2")
        calc("As", "旁柱净截面", "={r_side}*{Ay}", "cm²", "", "1")
        calc("Hy", "轭高", "={D}/2+{h_y}", "mm", "", "0")
    else:
        tri("corner", "角重", f"=(IF({outc},{{k_step}}*PI()/4*({{D}}/10)^2*{{k_corner_small}},{_interp('{D}', CD, CC, '{pcore}')}))"
            f"*{{kstack}}", "kg", "铁心数据表按直径插值 × 叠片系数", "0")
    tri("Hw", "窗高 Hw", "={D}+{h_w}", "mm", "", "0")

    s.sub("绝缘半径链")
    calc("k_build", "幅向缩放系数", "=({S}/{S_ref})^{k_exp_build}", "", "", "4")
    calc("R0", "铁心半径", "={D}/2", "mm", "", "1")
    calc("R1", "低压内半径", "={R0}+{c_in}", "mm", "", "1")
    calc("R2", "低压外半径", "={R1}+{a_LV}*{k_build}", "mm", "", "1")
    calc("R3", "高压内半径", "={R2}+{duct}", "mm", "", "1")
    calc("R4", "高压外半径", "={R3}+{a_HV}*{k_build}", "mm", "", "1")
    if tv:
        calc("R5", "调压内半径", "={R4}+{gap_ht}*{k_build}", "mm", "", "1")
        calc("R6", "调压外半径", "={R5}+{a_TV}*{k_build}", "mm", "", "1")
        calc("R_out", "线圈外半径", "={R6}", "mm", "", "1")
    else:
        calc("R_out", "线圈外半径", "={R4}", "mm", "", "1")
    tri("M0", "铁轭中心距 M0", "=2*{R_out}+{gap_ph}", "mm", "", "0")
    if core5:
        tri("M0b", "旁M0", "={R_out}+{c_side}*{k_build}", "mm", "", "0")
    calc("r_LV", "低压平均半径", "=({R1}+{R2})/2", "mm", "", "1")
    calc("r_duct", "主空道平均半径", "=({R2}+{R3})/2", "mm", "", "1")
    calc("r_HV", "高压平均半径", "=({R3}+{R4})/2", "mm", "", "1")

    s.sub("线圈")
    calc("et", "匝电压 et", "={k_et}*{freq}*{Bm}*{Ac}/10^4", "V", "", "3")
    calc("Uph_H", "高压相电压", '={UH}*1000/IF(OR(LEFT({connH},1)="Y",LEFT({connH},1)="y"),SQRT(3),1)', "V", "", "0")
    calc("Iph_H", "高压绕组电流", "={S}*1000/(3*{Uph_H})", "A", "", "1")
    calc("N_H", "高压匝数", "=ROUND({Uph_H}/{et},0)", "匝", "", "0")
    calc("A_H", "高压导线截面", "={Iph_H}/{J_H}", "mm²", "", "2")
    calc("L_H", "高压平均匝长", "=PI()*({R3}+{R4})/1000", "m", "", "4")
    calc("Wr_H", "高压裸铜重（额定匝）", "=3*{N_H}*{L_H}*{A_H}*{rho_cu}/1000", "kg", "", "0")
    if tv:
        calc("W_H", "高压导线重（含纸）", "={Wr_H}*{kp_H}", "kg", "", "0")
    else:
        calc("W_H", "高压导线重（含纸）", "={Wr_H}*(1+{k_tap_in}*{tap_rng}/100)*{kp_H}", "kg", "", "0")
    calc("Uph_L", "低压相电压", '={UL}*1000/IF(OR(LEFT({connL},1)="Y",LEFT({connL},1)="y"),SQRT(3),1)', "V", "", "0")
    calc("Iph_L", "低压绕组电流", "={S}*1000/(3*{Uph_L})", "A", "", "1")
    calc("N_L", "低压匝数", "=ROUND({Uph_L}/{et},0)", "匝", "", "0")
    calc("A_L", "低压导线截面", "={Iph_L}/{J_L}", "mm²", "", "2")
    calc("L_L", "低压平均匝长", "=PI()*({R1}+{R2})/1000", "m", "", "4")
    calc("Wb_L", "低压裸铜重", "=3*{N_L}*{L_L}*{A_L}*{rho_cu}/1000", "kg", "", "0")
    calc("W_L", "低压导线重（含纸）", "={Wb_L}*{kp_L}", "kg", "", "0")
    if tv:
        calc("N_T", "调压匝数", "=ROUNDDOWN({N_H}*{tap_rng}/100,0)", "匝", "", "0")
        calc("Iph_T", "调压线圈电流（最大分接）", "={Iph_H}/(1-{tap_rng}/100)", "A", "", "1")
        calc("A_T", "调压导线截面", "={Iph_T}/{J_T}", "mm²", "", "2")
        calc("L_T", "调压平均匝长", "=PI()*({R5}+{R6})/1000", "m", "", "4")
        calc("Wb_T", "调压裸铜重", "=3*{N_T}*{L_T}*{A_T}*{rho_cu}/1000", "kg", "", "0")
        calc("W_T", "调压导线重（含纸）", "={Wb_T}*{kp_T}", "kg", "", "0")
        calc("W_cu", "铜导线重合计", "={W_H}+{W_L}+{W_T}+{cu_extra}", "kg", "与图纸「铜导线」对得上", "0")
    else:
        calc("W_cu", "铜导线重合计", "={W_H}+{W_L}", "kg", "", "0")
    if core5:
        calc("W_core", "铁心重", "={k5}*{rho_fe}*(3*{Ac}*({Hw}+2*{Hy})+{Ay}*(2*{M0}+4*{M0b})+2*{As}*{Hw})/10^4",
             "kg", "5柱：心柱（含上下轭高）+ 4 段轭 + 2 旁柱", "0")
    else:
        calc("W_core", "铁心重", "={rho_fe}*{Ac}*(3*{Hw}+4*{M0})/10^4+{corner}", "kg", "3柱：3 心柱 + 4 段轭 + 角重", "0")
    calc("W_fe", "硅钢片重", "={W_core}+{fe_extra}", "kg", "", "0")
    calc("W_active", "器身重", "=({W_fe}+{W_cu})*{k_active}", "kg", "", "0")

    s.sub("油箱")
    calc("k_clear", "油箱余量放大系数", "=MAX(1,({S}/{S_ref})^{k_exp_clear})", "", "", "4")
    tri("tL", "油箱长 L", "=({L_e1}+{L_e2})*{k_clear}+IF({tap_mode}=\"有载\",{L_oltc},0)+2*{M0}"
        + ("+2*{M0b}" if core5 else ""), "mm", "", "0")
    tri("tW", "油箱宽 W", "=2*{R_out}+{c_W}*{k_clear}", "mm", "", "0")
    tri("tH", "油箱高 H", "=({c_bot}+{c_top})*{k_clear}+{Hw}+2*({D}/2+{h_y})", "mm", "", "0")
    calc("V", "箱内体积", "={tL}*{tW}*{tH}/10^6*{k_vol}", "L", "", "0")
    calc("V_oil", "空箱装油", "={V}*{fill_oil}", "kg", "", "0")
    calc("Ashell", "油箱表面积", "=2*({tL}+{tW})*{tH}/10^6+2*{tL}*{tW}/10^6", "m²", "", "1")
    calc("qeff", "油箱面密度（随容量）", "={q_tank}*({S}/{S_ref})^{q_tank_exp}", "kg/m²", "", "1")
    tri("Wtank", "油箱重", "={qeff}*{Ashell}", "kg", "", "0")
    calc("Wtank_up", "上节油箱重", "={Wtank}*{r_up}", "kg", "", "0")
    calc("Wtank_lo", "下节油箱重", "={Wtank}-{Wtank_up}", "kg", "", "0")
    calc("W_disp", "器身排油重", "={W_fe}/{disp_fe}+{W_cu}/{disp_cu}", "kg", "", "0")
    calc("oil_tank", "箱内油重", "=MAX(0,{V_oil}-{W_disp})", "kg", "", "0")
    tri("W_leads", "引线重", "={leads_t}*1000*({S}/{S_ref})^{k_exp_leads}", "kg", "", "0")
    tri("W_bar", "铜排重", "={bar_t}*1000*({S}/{S_ref})^{k_exp_leads}", "kg", "", "0")

    # ============================================================ 四、校核区
    s.blank()
    s.section("四、校核区（只做核对，不驱动物料；损耗、阻抗、散热器组数）")
    s.note("这些值不进物料清单，只用来判断方案是否说得通、散热器该配几组。有计算单给定值的可以填覆盖格。")
    LB, LT, LG = R["LOSS_B"], R["LOSS_TBL"], R["LOSS_GRADES"]
    calc("Beff", "查表磁密", "=MIN(MAX({Bm},MIN(%s)),MAX(%s))" % (LB, LB), "T", "限制在损耗表的磁密范围内", "3")
    calc("ploss", "损耗表定位（行）", "=MIN(MATCH({Beff},%s,1),COUNT(%s)-1)" % (LB, LB), "", "", "0")
    calc("gloss", "损耗表定位（列）", "=IFERROR(MATCH({grade},%s,0),1)" % LG, "", "牌号不在表里时取第 1 列", "0")
    tri("ps", "单位铁损", "=INDEX(%s,{ploss},{gloss}+1)+({Beff}-INDEX(%s,{ploss}))*(INDEX(%s,{ploss}+1,{gloss}+1)"
        "-INDEX(%s,{ploss},{gloss}+1))/(INDEX(%s,{ploss}+1)-INDEX(%s,{ploss}))" % (LT, LB, LT, LT, LB, LB),
        "W/kg", "按牌号与磁密在「硅钢片损耗表」里插值；牌号不在表里就在覆盖格填单位铁损", "3")
    calc("P0", "空载损耗 P0", "={W_core}*{ps}*{k_joint}", "W", "", "0")
    calc("P_I2R", "绕组电阻损耗 3I²R", "={c_pk}*({J_H}^2*{Wr_H}+{J_L}^2*{Wb_L}" + ("+{J_T}^2*{Wb_T}*{tv_in}" if tv else "")
         + ")", "W", "", "0")
    calc("lam", "漏磁总宽度 λ", "=({a_LV}+{duct}+{a_HV})*{k_build}/10", "cm", "额定分接：调压线圈段不计入", "2")
    calc("H_w", "线圈电高度 H_w", "={Hw}*{c_hw}/10", "cm", "", "2")
    calc("rho_r", "罗氏系数 ρ", "=1-{lam}/(PI()*{H_w})", "", "", "4")
    calc("sumD", "ΣD（幅向 × 平均半径）", "=(({a_LV}*{k_build}*{r_LV}+{a_HV}*{k_build}*{r_HV})/3+{duct}*{r_duct})/100", "cm²", "", "1")
    tri("UX", "电抗分量 UX", "={ux_c}*({freq}/50)*{Iph_L}*{N_L}*{sumD}*{rho_r}/({H_w}*{et}*10^4)*{k_ux}", "%",
        "35kV 算得 7.68（原表 7.65），220kV 算得 13.78（原表 13.8）；110kV 未经计算单验证", "2")
    calc("UR", "电阻分量 UR", "=({P_I2R}*(1+{k_lead}+{k_eddy}))/({S}*1000)*100", "%", "", "2")
    calc("uk_calc", "短路阻抗计算值", "=SQRT({UX}^2+{UR}^2)", "%", "", "2")
    calc("Pk", "负载损耗 Pk", "={P_I2R}*(1+{k_lead}+{k_eddy})+{k_stray}*{S}*{UX}", "W", "", "0")
    calc("d_p0", "P0 − 保证值", '=IF({p0_g}="","",{P0}/1000-{p0_g})', "kW", "大于 0 表示超出保证值", "1")
    calc("d_pk", "Pk − 保证值", '=IF({pk_g}="","",{Pk}/1000-{pk_g})', "kW", "大于 0 表示超出保证值", "1")
    calc("d_uk", "UX − 保证值", '=IF({uk}="","",{UX}-{uk})', "%", "", "2")
    for k in ("d_p0", "d_pk", "d_uk"):
        warn_if_pos(k)
    calc("Stank", "油箱有效散热面积", "={k_wall}*2*({tL}+{tW})*({tH}-100)/10^6+{k_top}*{tL}*{tW}/10^6", "m²", "", "1")

    def radlk(col):
        m = f"MATCH({{rad_pick}},{R['RAD_KEY']},0)"
        return f"IFERROR(IF(ISNUMBER(INDEX({col},{m})),INDEX({col},{m}),0),0)"

    calc("radSs", "每组自冷散热面积", "=" + radlk(R["RAD_S"]), "m²", "", "2")
    calc("radSf", "每组风冷散热面积", "=" + radlk(R["RAD_F"]), "m²", "", "2")
    if t.area_mode == "sf":
        calc("area", "选型用每组面积", "={radSf}", "m²", "本模板一律用风冷面积（与图纸一致）", "2")
    else:
        calc("area", "选型用每组面积", '=IF({cooling}="ONAN",IF({radSs}>0,{radSs},{radSf}),{radSf})', "m²",
             "ONAN 用自冷面积，否则用风冷面积", "2")
    tri("nrad", "散热器组数", "=IF({area}<=0,1,MAX(1,ROUNDUP((({P0}+{k_temp}*{Pk})/{q_s}-{Stank})/{area},0)))", "组",
        "热平衡给出；有工厂给定值就填覆盖格", "0")
    if t.temp:
        calc("qT", "散热器单位热负荷 qT", "=({P0}+{Pk})*{loss_max_ratio}/({nrad}*{radSf})", "W/m²", "按最大分接总损耗", "1")
        calc("tau_oil", "油对空气平均温升 τ", "=0.161*{qT}^0.8", "K", "τ = 0.161·qT^0.8（图纸公式）", "1")
        calc("tau_top", "油面对空气最高温升 τym", "=1.2*{tau_oil}+6", "K", "限值 55K（线圈 65K 时）", "1")
    calc("cons_suggest", "建议储油柜油重 ≥", "={k_conserv}*({oil_tank}+{oil__rad})", "kg", "到「组件库」里选油重不小于此值的储油柜",
         "0", defer=True)

    # ============================================================ 五、部件清单
    s.blank()
    s.section("五、部件清单（型号下拉；数量蓝格可改；换型号后自重 / 油重 / 单价自动带出）")
    s.note("单重、油重、单价来自「组件库」（散热器来自「散热器表」）。留空 = 没有真值，「数据状态」标红。"
           "「进本体」= 1 的部件计入「油箱及附件重」，= 0 的是可拆卸附件。要拆细（比如高压套管换型号）可以在表中间插入行，合计会自动扩展。", 32)
    hdr = ["部件", "型号（下拉）", "数量", "单位", "单重 (kg)", "油重 (kg)", "单价 (万元)", "合重 (kg)", "合油 (kg)",
           "合价 (万元)", "数据状态", "备注", "进本体"]
    hr = s.new_row(30)
    for i, h in enumerate(hdr):
        s.ws.cell(row=hr, column=2 + i, value=h)
    style_header_row(s.ws, hr, 2, 14)
    cfirst = s.row

    def lk(col, key, rn):
        m = f"MATCH($C{rn},{key},0)"
        return f'IFERROR(IF(ISNUMBER(INDEX({col},{m})),INDEX({col},{m}),""),"")'

    for c in t.comps:
        rn = s.new_row(24)
        ws = s.ws
        ws[f"B{rn}"].value, ws[f"B{rn}"].font = c["cat"], LABEL_FONT
        mc = ws[f"C{rn}"]
        if c.get("src", "cat") == "rad":            # 散热器型号以二区「散热器型号」为唯一入口，这里只是链接
            mc.value, mc.font = s.F("={rad_pick}"), LINK_FONT
        else:
            mc.value, mc.font = c["model"], INPUT_FONT
        mc.alignment = Alignment(horizontal="left", vertical="center")
        qty = c["qty"] if isinstance(c["qty"], (int, float)) else s.F(QTY_XL[c["qty"]])
        qc = ws[f"D{rn}"]
        qc.value, qc.font, qc.number_format = qty, INPUT_FONT, "0"
        qc.alignment = align_number()
        uc = ws[f"E{rn}"]
        uc.value, uc.font, uc.alignment = c["unit"], NOTE_FONT, Alignment(horizontal="center", vertical="center")
        src = c.get("src", "cat")
        if src == "rad":
            f, g = "=" + lk(R["RAD_W"], R["RAD_KEY"], rn), "=" + lk(R["RAD_OIL"], R["RAD_KEY"], rn)
            pr = price('"散热器"')
            h = f'=IF(OR($F{rn}="",({pr})=""),"",$F{rn}/1000*({pr}))'
        elif src == "cons":
            f = f'=IF({lk(R["CAT_W"], R["CAT_KEY"], rn)}="","",{lk(R["CAT_W"], R["CAT_KEY"], rn)}*{{conserv_kit}})'
            g = f'=IF({lk(R["CAT_OIL"], R["CAT_KEY"], rn)}="","",{lk(R["CAT_OIL"], R["CAT_KEY"], rn)}*{{conserv_factor}})'
            h = "=" + lk(R["CAT_PRICE"], R["CAT_KEY"], rn)
            dv_list(ws, f"C{rn}", R["CAT_DV"]["储油柜"])
        else:
            f, g, h = ("=" + lk(R[k], R["CAT_KEY"], rn) for k in ("CAT_W", "CAT_OIL", "CAT_PRICE"))
            if c["cat"] in R["CAT_DV"]:
                dv_list(ws, f"C{rn}", R["CAT_DV"][c["cat"]])
        for col, fm in zip("FGH", (f, g, h)):
            fm = s.F(fm)
            cc = ws[f"{col}{rn}"]
            cc.value, cc.font, cc.alignment, cc.number_format = fm, LINK_FONT, align_number(), "0.00##"
        for col, ref_c in zip("IJK", "FGH"):
            cc = ws[f"{col}{rn}"]
            cc.value = f'=IF(OR($D{rn}="",${ref_c}{rn}=""),"",$D{rn}*${ref_c}{rn})'
            cc.font, cc.alignment, cc.number_format = CALC_FONT, align_number(), "#,##0.00"
        lc = ws[f"L{rn}"]
        lc.value = f'=IF(N($D{rn})=0,"不适用",IF($F{rn}="",IF($H{rn}="","缺重价","缺重"),IF($H{rn}="","缺价","齐")))'
        lc.font, lc.alignment = CALC_FONT, Alignment(horizontal="center", vertical="center")
        nc = ws[f"M{rn}"]
        nc.value, nc.font = c.get("note", ""), NOTE_FONT
        nc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        fc = ws[f"N{rn}"]
        fc.value, fc.font = 1 if c.get("in_tank", True) else 0, CALC_FONT
        fc.alignment = Alignment(horizontal="center", vertical="center")
        s.cells[f"qty__{c['k']}"], s.cells[f"w__{c['k']}"] = f"$D${rn}", f"$I${rn}"
        s.cells[f"oil__{c['k']}"], s.cells[f"cost__{c['k']}"] = f"$J${rn}", f"$K${rn}"
    clast = s.row - 1
    s.cells["in_sum"] = f"SUMIF($N${cfirst}:$N${clast},1,$I${cfirst}:$I${clast})"
    s.cells["det_sum"] = f"SUMIF($N${cfirst}:$N${clast},0,$I${cfirst}:$I${clast})"
    rngL = f"L{cfirst}:L{clast}"
    s.ws.conditional_formatting.add(rngL, FormulaRule(formula=[f'OR($L{cfirst}="缺重",$L{cfirst}="缺价",$L{cfirst}="缺重价")'],
                                                       fill=CF_NEGATIVE_FILL, font=CF_NEGATIVE_FONT))
    s.ws.conditional_formatting.add(rngL, FormulaRule(formula=[f'$L{cfirst}="齐"'], fill=CF_POSITIVE_FILL, font=CF_POSITIVE_FONT))
    for k in ("rad", "cons"):
        if f"w__{k}" in s.cells:
            s.cells["W_" + k], s.cells["oil_" + k] = s.cells[f"w__{k}"], s.cells[f"oil__{k}"]

    # ============================================================ 六、物料清单
    s.blank()
    s.section("六、物料清单（实际耗料 = 净用量 + 工艺损耗量；单价取自「价格表」）")
    s.note("口径同工厂 COST 表与现有《耗材量快速估算表》：硅钢片 5%、铜线 2%、油 10%、钢材 5%、绝缘件 25%（35kV 的 COST 表是手填 0.58t）。"
           "行名向《货物清单分析表》的 2.x 靠齐，算完可直接抄过去。")
    hdr = ["材料名称", "规格型号", "单位", "净用量", "工艺损耗 %", "损耗量", "实际耗料", "单价 (万元)", "成本 (万元)", "占比",
           "数据状态", "备注"]
    hr = s.new_row(30)
    for i, h in enumerate(hdr):
        s.ws.cell(row=hr, column=2 + i, value=h)
    style_header_row(s.ws, hr, 2, 13)
    mfirst = s.row

    def cond(k):
        return f'IF({{{k}}}="换位导线","换位导线",IF({{{k}}}="组合导线","组合导线","纸包扁线"))'

    rows = [
        ("fe", '="硅钢片"', "={grade}", '"硅钢片"', "t", "含磁屏蔽；净用量 = 铁心重 + 附加量 + 磁屏蔽（COST 表口径）",
         "={W_fe}/1000+{shield}/1000"),
        ("cuH", '={c_H}&"（高压绕组）"', "={w_H}", cond("c_H"), "t", "", "={W_H}/1000"),
        ("cuL", '={c_L}&"（低压绕组）"', "={w_L}", cond("c_L"), "t", "", "={W_L}/1000"),
    ]
    if tv:
        rows.append(("cuT", '="纸包扁线（调压线圈及屏蔽线）"', "={w_T}", '"纸包扁线"', "t", "", "=({W_T}+{cu_extra})/1000"))
    rows += [
        ("leads", '="引线铜"', '="纸包圆线 / 电缆"', '"引线铜"', "t", "", "={W_leads}/1000"),
        ("bar", '="铜排"', '="TMY 铜排"', '"铜排"', "t", "", "={W_bar}/1000"),
        ("ins", '="绝缘件"', '="纸板 / 层压件等"', '"绝缘纸板"', "t", "损耗量：填了手填值就用手填值，否则按 25%",
         "={k_ins}*({W_core}+{W_cu})/1000"),
        ("oil", '="变压器油"', '="25# 变压器油"', '"变压器油"', "t", "", "={W_oil}/1000"),
        ("steel", '="钢材（油箱用钢板）"', '="Q235B / Q345B"', '"钢材"', "t",
         "采购量 = (油箱重 − 1.15×磁屏蔽) × 钢材系数（COST 表口径）",
         "=MAX(0,({Wtank}-{k_active}*{shield})*{k_plate})/1000"),
    ]
    if p.get("insf_qty") is not None:
        rows.append(("insf", '="绝缘成型件"', '="按套"', '"绝缘成型件"', "套", "BOM 按套计（原表数量照抄）", None))
    mat_rows, ton_rows = [], []
    for mk, name_f, spec_f, price_n, unit, note, net_f in rows:
        rn = s.new_row(24)
        ws = s.ws
        ws[f"B{rn}"].value, ws[f"B{rn}"].font = s.F(name_f), LABEL_FONT
        sc = ws[f"C{rn}"]
        sc.value, sc.font = s.F(spec_f), LINK_FONT if "!" in spec_f else CALC_FONT
        sc.alignment = Alignment(horizontal="left", vertical="center")
        uc = ws[f"D{rn}"]
        uc.value, uc.font, uc.alignment = unit, NOTE_FONT, Alignment(horizontal="center", vertical="center")
        ec = ws[f"E{rn}"]
        if net_f is None:
            ec.value, ec.font = p["insf_qty"], INPUT_FONT
        else:
            try:
                ec.value = s.F(net_f)
            except KeyError:                       # 引用了七区才出现的量（总油重），flush() 回填
                s.pending.append((ec, net_f))
            ec.font = CALC_FONT
        ec.alignment, ec.number_format = align_number(), "0.000"
        if mk != "insf":
            lc0 = ws[f"F{rn}"]
            lc0.value, lc0.number_format = MAT_LOSS[mk], "0%"
            lc0.font, lc0.alignment = INPUT_FONT, align_number()
            gc = ws[f"G{rn}"]
            gc.value = s.F(f"=E{rn}*F{rn}" if mk != "ins" else f'=IF({{ins_loss_fixed}}="",E{rn}*F{rn},{{ins_loss_fixed}})')
            gc.font, gc.alignment, gc.number_format = CALC_FONT, align_number(), "0.000"
            ton_rows.append(rn)
        hc = ws[f"H{rn}"]
        hc.value, hc.number_format = f"=E{rn}+N(G{rn})", "0.000"
        hc.font, hc.alignment = CALC_FONT, align_number()
        ic = ws[f"I{rn}"]
        ic.value, ic.number_format = "=" + s.F(price(price_n)), "0.00##"
        ic.font, ic.alignment = LINK_FONT, align_number()
        jc = ws[f"J{rn}"]
        jc.value, jc.number_format = f'=IF($I{rn}="","",$H{rn}*$I{rn})', "0.000"
        jc.font, jc.alignment = CALC_FONT, align_number()
        st = ws[f"L{rn}"]
        st.value, st.font = f'=IF($I{rn}="","待补价","齐")', CALC_FONT
        st.alignment = Alignment(horizontal="center", vertical="center")
        nc = ws[f"M{rn}"]
        nc.value, nc.font = note, NOTE_FONT
        nc.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)
        mat_rows.append(rn)
        s.cells[f"m__{mk}"], s.cells[f"a__{mk}"], s.cells[f"c__{mk}"] = f"$E${rn}", f"$H${rn}", f"$J${rn}"
    mlast = mat_rows[-1]
    rn = s.new_row(24)                                      # 铜线小计（给校核记录用）
    ws = s.ws
    ws[f"B{rn}"].value, ws[f"B{rn}"].font = "其中：铜线小计", LABEL_FONT
    ec = ws[f"E{rn}"]
    ec.value = "=" + "+".join(s.cells[f"m__{k}"] for k in ("cuH", "cuL", "cuT") if f"m__{k}" in s.cells)
    ec.number_format, ec.font, ec.alignment = "0.000", CALC_FONT, align_number()
    s.cells["m_cu"] = f"$E${rn}"
    rn = s.new_row(26)                                      # 合计行
    style_total_row(s.ws, rn, 2, 13)
    ws = s.ws
    ws[f"B{rn}"].value = "耗材小计 / 耗材成本"
    for col in "EGH":
        cc = ws[f"{col}{rn}"]
        cc.value = "=" + "+".join(f"${col}${r_}" for r_ in ton_rows)
        cc.font, cc.alignment, cc.number_format = USE_FONT, align_number(), "0.000"
    kc = ws[f"J{rn}"]
    kc.value, kc.number_format = f"=SUM($J${mfirst}:$J${mlast})", "0.000"
    kc.font, kc.alignment = USE_FONT, align_number()
    s.cells["cost_mat"] = f"$J${rn}"
    lc = ws[f"L{rn}"]
    lc.value, lc.font = f'=COUNTIF($L${mfirst}:$L${mlast},"待补价")', MISS_FONT
    lc.alignment = Alignment(horizontal="center", vertical="center")
    s.cells["miss_mat"] = f"$L${rn}"
    mtot = rn
    for rn_ in mat_rows:
        kc = ws[f"K{rn_}"]
        kc.value, kc.number_format = f'=IF(OR($J{rn_}="",$J${mtot}=0),0,$J{rn_}/$J${mtot})', "0.0%"
        kc.font, kc.alignment = CALC_FONT, align_number()
    rngL = f"L{mfirst}:L{mlast}"
    s.ws.conditional_formatting.add(rngL, FormulaRule(formula=[f'$L{mfirst}="待补价"'], fill=CF_NEGATIVE_FILL, font=CF_NEGATIVE_FONT))
    s.ws.conditional_formatting.add(rngL, FormulaRule(formula=[f'$L{mfirst}="齐"'], fill=CF_POSITIVE_FILL, font=CF_POSITIVE_FONT))
    for mk in ("fe", "ins", "oil", "steel"):
        s.cells["m_" + mk] = s.cells[f"m__{mk}"]

    # ============================================================ 七、汇总
    s.blank()
    s.section("七、重量与成本汇总")
    s.sub("重量 (kg)")
    calc("W_comp_in", "随油箱的组部件重", f"={s.cells['in_sum']}", "kg", "部件清单里「进本体」= 1 的行", "0")
    calc("W_comp_det", "可拆卸附件重", f"={s.cells['det_sum']}+IF({{bush_in_tank}}=1,0,{{bushing_w}})", "kg",
         "部件清单里「进本体」= 0 的行，加上不随油箱的套管", "0")
    calc("W_comp_all", "附件重（全部组部件）", "={W_comp_in}+{W_comp_det}+IF({bush_in_tank}=1,{bushing_w},0)", "kg",
         "含套管总重；组部件没给重量的不计", "0")
    calc("W_tankass", "油箱及附件重", "={Wtank}+{shield}+{misc_w}+IF({bush_in_tank}=1,{bushing_w},0)+{W_comp_in}", "kg",
         "油箱 + 磁屏蔽 + 其它附件 + 套管 + 随油箱的组部件", "0")
    oil = f"{{oil_tank}}+SUM($J${cfirst}:$J${clast})+{{oil_riser}}+{{oil_body}}+{{oil_misc}}"
    if t.oil_round:
        oil = f"{'CEILING' if t.oil_ceil else 'ROUND'}(({oil})/{t.oil_round},1)*{t.oil_round}"
    calc("W_oil", "总油重", "=" + oil, "kg", "", "0")
    calc("W_total", "总重", "={W_active}+{W_tankass}+{W_oil}+{extra_w}", "kg", "器身 + 油箱及附件 + 总油 + 附加量", "0")
    calc("W_total_t", "总重 (t)", "={W_total}/1000", "t", "", "2")
    if tv:
        calc("W_total_all", "总重（含可拆卸附件）", "={W_total}+{W_comp_det}", "kg",
             "图纸的「总重」不含可拆卸的散热器、储油柜、净油器、套管", "0")
        calc("W_transport", "运输重", "={W_active}+{Wtank_up}+{w__riser}+{misc_w}", "kg", "器身 + 上节油箱 + 升高座 + 其它附件", "0")
    s.sub("成本（万元）")
    calc("cost_mat_view", "耗材成本", f"={s.cells['cost_mat']}", "万元", "物料清单合计", "2")
    calc("cost_comp", "组件成本", f"=SUM($K${cfirst}:$K${clast})", "万元", "部件清单合计", "2")
    calc("cost_total", "材料成本合计", "={cost_mat_view}+{cost_comp}", "万元",
         "= 工厂 COST 表「材料成本」口径；对应 calc sheet 明细第 1 项「变压器直接成本」的底数", "2")
    calc("miss_w", "其中：缺重量的组部件", f'=COUNTIF($L${cfirst}:$L${clast},"缺重")+COUNTIF($L${cfirst}:$L${clast},"缺重价")', "项",
         "这些行没给单重；它们的重量目前含在二区的「其它附件重 / 套管总重」里。补了单重要相应调小那两项，避免重复计算", "0")
    calc("miss_p", "缺价格的项目", f"={s.cells['miss_mat']}+COUNTIF($L${cfirst}:$L${clast},\"缺价\")"
         f"+COUNTIF($L${cfirst}:$L${clast},\"缺重价\")", "项", "大于 0 表示成本合计里缺这些项，先到「组件库」「价格表」补齐", "0")
    calc("miss_total", "待补数据合计", "={miss_w}+{miss_p}", "项",
         "缺价格 > 0：成本合计不完整；缺重量 > 0：总重靠「其它附件重」兜底，换型号 / 改数量后会有偏差", "0")
    for k in ("miss_w", "miss_p", "miss_total"):
        s.ws.conditional_formatting.add(s.ref(k), FormulaRule(formula=[f"{s.ref(k)}>0"], fill=CF_WARNING_FILL, font=CF_WARNING_FONT))

    s.cells["__tri_first"], s.cells["__tri_last"] = str(tri_rows[0]), str(tri_rows[-1])
    s.flush()
    return s
