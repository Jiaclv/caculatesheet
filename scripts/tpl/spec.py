# -*- coding: utf-8 -*-
"""模板声明 + 锚点真值 + 组件库 / 价格表种子数据。

一个 Template = 一个结构版本：铁心 3柱/5柱、有无独立调压线圈写死在模板里。
p 是默认参数（= 锚点机取值）；warn 里的 key 只有单台依据或没有真值，页面上用橙色标出。
锚点真值每项都带来源（工厂计算单的格号 / 图纸页码 / BOM 行），check_templates.py 逐项回放。
"""
from dataclasses import dataclass, field


@dataclass
class Template:
    tid: str
    cls: int
    core: str                     # "3柱" | "5柱"
    tap: str                      # "inwind" 线段内调压 | "tv" 独立调压线圈
    title: str
    status: str
    status_note: str
    p: dict
    comps: list
    anchor: list
    warn: set = field(default_factory=set)
    over: dict = field(default_factory=dict)   # 三联格的默认覆盖值（蓝格里预填）
    area_mode: str = "auto"       # 散热器组数用哪列面积：auto = ONAN 用自冷，否则风冷；sf = 一律风冷
    temp: bool = False            # 有温升校核依据才显示温升行
    oil_round: int = 0            # 总油重取整步长 kg（0 = 不取整）
    oil_ceil: bool = False        # True = 向上取整（工厂 JSD 口径），False = 四舍五入

    @property
    def sheet(self):
        return f"模板-{self.cls}kV"


# 各模板通用的材料常数与经验指数（页面上是蓝格，可改）
COMMON = dict(
    rho_fe=7.65, rho_cu=8.9, c_pk=2.356, k_active=1.15, disp_fe=7.4, disp_cu=3.4, ux_c=24.8,
    k_exp_build=0.20, k_exp_clear=0.50, q_tank_exp=0.25, k_exp_leads=0.75, I_2bush=2000, fan_per_rad=2,
    k_step=0.93, k_corner_small=0.48, k_wall=0.85, k_top=0.75,
    k_plate=2.0, oil_riser=0, oil_body=0, oil_misc=0, bush_in_tank=1, k_et=4.44, k_ux=1.0,
)

BASIC_KEYS = ["proj", "S", "UH", "connH", "UL", "connL", "tap_mode", "tap_rng", "uk", "cooling", "freq",
              "p0_g", "pk_g"]

# ---------------------------------------------------------------------------------------------
# 35kV：SZ20-10000/35 —— JSD 电磁计算单 + COST 表（30074H-10M-改型.xlsm），逐格真值
# ---------------------------------------------------------------------------------------------
T35 = Template(
    tid="T35", cls=35, core="3柱", tap="inwind",
    title="35kV 级 · 三相双绕组 · 3柱铁心 · 线段内调压",
    status="已按 SZ20-10000/35（JSD 电磁计算单 + COST 表）标定",
    status_note="锚点机 30074H-10M：D=430，窗高 780，M0=785，油箱 3100×1000×1725，ONAN，有载调压 ±3×2.5%。",
    p=dict(COMMON, **dict(
        proj="SZ20-10000/35", S=10000, UH=35, connH="YN", UL=10.5, connL="d", tap_mode="有载", tap_rng=7.5,
        uk=7.5, cooling="ONAN", freq=50, p0_g=6.0, pk_g=43.2,
        # 铁心
        Kd=43.0, grade="B23R080", Bm=1.736, kstack=0.97, h_w=350, fe_extra=0,
        # 绝缘半径链（JSD!EC21:EC30：215 / +12 / +61.5 / +16 / +66）
        c_in=12, a_LV=61.5, duct=16, a_HV=66, gap_ph=44, c_hw=0.8655, S_ref=10000,
        # 线圈
        w_H="连续式", c_H="纸包扁线", J_H=2.31, kp_H=1.03, k_tap_in=0,
        w_L="单螺旋", c_L="换位导线", J_L=2.75, kp_L=1.133,
        # 油箱（JSD!EQ27:FD29：L=340+720+2×785+470，B=768+232，H=45+780+840+60）
        L_e1=340, L_oltc=720, L_e2=470, c_W=259, c_bot=45, c_top=60, h_y=205,
        k_vol=0.8895, fill_oil=0.9, q_tank=143, r_up=0.639,
        shield=200, leads_t=0.2, bar_t=0.2, bushing_w=180, misc_w=150,
        # 油
        k_conserv=0.08, conserv_factor=1.4, conserv_kit=2.31, oil_misc=150,
        # 损耗与散热（k_ux=1.01 是 JSD 阻抗公式末尾的修正项，见 EH19 → ES19 公式）
        k_joint=1.09, k_lead=0.018, k_eddy=0.04, k_stray=0.022, k_temp=1.032, q_s=382, k_ux=1.01,
        rad_pick="PC-1400-19片",
        # 物料
        k_ins=3000 / 9204, ins_loss_fixed=0.58, extra_w=180,
    )),
    warn={"k_tap_in", "k_conserv", "k_exp_build", "k_exp_clear", "q_tank_exp", "k_exp_leads"},
    over={"Ac": 1327.49, "corner": 828.86},   # JSD 手填的净截面 / 角重；查表 ×0.97 为 1332.59 / 824.09
    oil_round=50, oil_ceil=True,
    comps=[
        dict(k="oltc", cat="有载分接开关", model="350Y-40.5/B-10071", qty="oltc", unit="套",
             note="有载调压时 1 套"),
        dict(k="detc", cat="无励磁分接开关", model="WSL-1250/35(三相)", qty="detc", unit="只",
             note="无励磁调压时 1 只"),
        dict(k="bHV", cat="高压套管", model="BRDLW-126/630", qty=3, unit="只", note="COST：110kV 套管行"),
        dict(k="bN", cat="中性点套管", model="BRDLW-72.5/630", qty="yn", unit="只",
             note="高压为 YN 时引出 1 只"),
        dict(k="bLV", cat="低压套管", model="BD-24/4000", qty="lv_bush", unit="只",
             note="低压线电流超过 2000 A 时每相 2 只"),
        dict(k="cons", cat="储油柜", model="φ800X1700", qty=1, unit="套", src="cons",
             note="按 JSD 储油柜油重 380 / 自重成套 600 选定；COST 行写的是 φ900×3150"),
        dict(k="rad", cat="散热器", model="PC-1400-19片", qty="nrad", unit="组", src="rad",
             note="组数由「四、校核区」热平衡给出；单价按吨计（价格表「散热器」）"),
        dict(k="valves", cat="阀门", model="蝶阀（每组散热器 2 只）", qty="valves2", unit="只",
             note="COST：蝶阀、阀门 = 散热器组数 × 2"),
        dict(k="fan", cat="风扇", model="DBF-8Q10", qty="fan", unit="只",
             note="非 ONAN 时每组散热器 2 只"),
        dict(k="fbox", cat="风冷控制箱", model="风冷控制箱（通用）", qty="fbox", unit="套",
             note="非 ONAN 时 1 套"),
        dict(k="tbox", cat="本体端子箱", model="本体端子箱（通用）", qty=1, unit="套", note=""),
        dict(k="ct1", cat="互感器", model="LRB-110", qty=9, unit="只", note="COST：互感器行"),
        dict(k="ct2", cat="互感器", model="LRB-60", qty=1, unit="只", note="COST：互感器行"),
        dict(k="gas", cat="气体继电器", model="QJ2-80G", qty=1, unit="只", note=""),
        dict(k="prv", cat="压力释放阀", model="YSF1-55/130KJ", qty="prv", unit="只",
             note="容量 ≥ 31500kVA 取 2 只"),
        dict(k="thermo", cat="油面温控器", model="温度计（COST 通用）", qty=2, unit="套", note="COST：温度计 2 套"),
        dict(k="gasket", cat="密封件", model="胶垫（COST 通用）", qty=1, unit="套", note="COST：胶垫"),
    ],
    anchor=[
        ("铁心直径 D (mm)", 430, "JSD!V24", "D", "0"),
        ("心柱净截面 Ac (cm²)", 1327.49, "JSD!Q27", "Ac", "1"),
        ("窗高 Hw (mm)", 780, "JSD!AH25", "Hw", "0"),
        ("铁轭中心距 M0 (mm)", 785, "JSD!AM25", "M0", "0"),
        ("主空道平均半径 (mm)", 296.5, "JSD!EF26", "r_duct", "1"),
        ("匝电压 et (V)", 51.2195, "JSD!DD7", "et", "3"),
        ("高压匝数", 395, "JSD!BI11", "N_H", "0"),
        ("低压匝数", 205, "JSD!DL11", "N_L", "0"),
        ("高压平均匝长 (m)", 2.121, "JSD!BK22", "L_H", "3"),
        ("低压平均匝长 (m)", 1.619, "JSD!DK22", "L_L", "3"),
        ("铁心重 (kg)", 6399, "JSD!K19", "W_core", "0"),
        ("高压绕组铜重 (kg)", 1645, "JSD!BM26", "W_H", "0"),
        ("低压绕组铜重 (kg)", 1160, "JSD!DM26+CX26", "W_L", "0"),
        ("铜导线重 (kg)", 2805, "JSD!K20", "W_cu", "0"),
        ("器身重 (kg)", 10600, "JSD!K22", "W_active", "0"),
        ("油箱长 L (mm)", 3100, "JSD!FG27", "tL", "0"),
        ("油箱宽 (mm)", 1000, "JSD!EY28", "tW", "0"),
        ("油箱高 (mm)", 1725, "JSD!FD29", "tH", "0"),
        ("箱内体积 (L)", 4756.9, "JSD!AK44", "V", "1"),
        ("空箱装油 (kg)", 4281, "JSD!U45", "V_oil", "0"),
        ("空载损耗 P0 (W)", 5780, "JSD!AL32", "P0", "0"),
        ("负载损耗 Pk (W)", 42390, "JSD!EH15", "Pk", "0"),
        ("散热器组数", 8, "JSD!EC45", "nrad", "0"),
        ("散热器重 (kg)", 2040, "JSD!K41", "W_rad", "0"),
        ("箱内油重 (kg)", 2591, "JSD!U47", "oil_tank", "0"),
        ("储油柜油重 (kg)", 380, "JSD!U53", "oil_cons", "0"),
        ("储油柜重 (kg)", 600, "JSD!K43", "W_cons", "0"),
        ("总油重 (kg)", 3800, "JSD!U55", "W_oil", "0"),
        ("上节油箱重 (kg)", 1860, "JSD!K32", "Wtank_up", "0"),
        ("下节油箱重 (kg)", 1050, "JSD!K38", "Wtank_lo", "0"),
        ("油箱重 (kg)", 2910, "JSD!K32+K38", "Wtank", "0"),
        ("油箱及附件重 (kg)", 6110, "JSD!K58", "W_tankass", "0"),
        ("钢板采购量 (t)", 5.36, "COST!E11", "m_steel", "2"),
        ("绝缘件 (t)", 3.0, "COST!E12", "m_ins", "2"),
        ("总重 (kg)", 20690, "JSD!K59", "W_total", "0"),
        ("短路阻抗 UX (%)", 7.65, "JSD!EH19", "UX", "2"),
    ],
)

# ---------------------------------------------------------------------------------------------
# 220kV：SFZ10-120000/230 —— 电磁计算单 DWG（1YB.710.5067JD，7 页）；没有 COST 表
# ---------------------------------------------------------------------------------------------
T220 = Template(
    tid="T220", cls=220, core="5柱", tap="tv",
    title="220kV 级 · 三相双绕组 · 5柱铁心 · 独立调压线圈 · 分节油箱",
    status="已按 SFZ10-120000/230 电磁计算单（DWG）标定；无 COST 表，价格与绝缘件/引线/铜排口径待补",
    status_note="锚点机 SFZ10-120000/230：D=840，窗高 1770，M0=1710，旁M0=1105，油箱 7270×2270×2910，ONAN/ONAF，"
                "有载调压 ±8×1.25%。橙色项只有单台依据或由 35kV 锚点外推。",
    p=dict(COMMON, **dict(
        proj="SFZ10-120000/230", S=120000, UH=230, connH="YN", UL=66, connL="d", tap_mode="有载", tap_rng=10,
        uk=14, cooling="ONAN/ONAF", freq=50, p0_g=None, pk_g=None,      # 计算单只有计算值，保证值未给
        # 铁心（5柱）：心柱 5006.75、上轭 2689.23 查表即得；k5 由铁心重 52354 反推
        Kd=45.135, grade="B30P105", Bm=1.7345, kstack=0.97, h_w=930, fe_extra=312,
        r_side=1.0, k5=0.97412, h_y=15, c_side=275,
        # 绝缘半径链（第 3 页：420 / +40 / +96.5 / +65 / +125 / +55 / +28.5）
        c_in=40, a_LV=96.5, duct=65, a_HV=125, a_TV=28.5, gap_ht=55, gap_ph=50, c_hw=0.85311, S_ref=120000,
        # 线圈
        w_H="内屏连续式", c_H="纸包扁线", J_H=2.51, kp_H=1.08109,
        w_L="双螺旋", c_L="换位导线", J_L=2.75, kp_L=1.03467,
        w_T="调压线圈（中性点侧）", c_T="纸包扁线", J_T=3.6, kp_T=1.2530, cu_extra=105, tv_in=0,
        # 油箱（第 5 页：L=335+2×(1710+1105)+790+515，W=1658+612，H=105+435×2+1770+165）
        L_e1=335, L_oltc=790, L_e2=515, c_W=610, c_bot=105, c_top=165,
        k_vol=1.0, fill_oil=0.8314, q_tank=259.65, r_up=0.41304,
        shield=0, leads_t=3.72, bar_t=3.72, bushing_w=1460, misc_w=4000, bush_in_tank=0,
        # 油
        k_conserv=0.08, conserv_factor=1.4, conserv_kit=1.0,
        oil_riser=2450, oil_body=682, oil_misc=2200,
        # 损耗与散热
        # k_et=4.4444：DWG 匝电压 192.9825 = 4.4444×50×1.7345×5006.75÷10⁴（用 4.44 则差 0.1%）
        k_joint=1.1, k_lead=0.0101, k_eddy=0.0718, k_stray=0.022, k_temp=1.032, q_s=630, k_et=4.4444,
        rad_pick="PC2200-26/520", loss_max_ratio=1.154,
        # 物料
        k_ins=3000 / 9204, ins_loss_fixed=None, extra_w=0,
    )),
    warn={"r_side", "k5", "h_y", "c_side", "c_hw", "kp_H", "kp_L", "kp_T", "cu_extra", "k_vol", "fill_oil",
          "q_tank", "r_up", "leads_t", "bar_t", "misc_w", "bushing_w", "bush_in_tank", "oil_riser", "oil_body",
          "oil_misc", "k_lead", "k_eddy", "k_stray", "k_temp", "q_s", "k_ins", "k_joint", "ps", "loss_max_ratio",
          "k_conserv", "k_exp_build", "k_exp_clear", "q_tank_exp", "k_exp_leads"},
    over={"ps": 1.1202},            # = 64500 W ÷ 铁心重 52354 kg ÷ 1.1；牌号 B30P105 不在损耗表里
    area_mode="sf", temp=True,
    comps=[
        dict(k="oltc", cat="有载分接开关", model="MIII-500Y-123C-10193W", qty="oltc", unit="套",
             note="DWG 第 1 页主要附件；价格、重量待补"),
        dict(k="bHV", cat="高压套管", model="BRLW-252/630-3", qty=3, unit="只", in_tank=False, note="DWG：OT669，3 件"),
        dict(k="bN", cat="中性点套管", model="BRLW-126/630-3", qty="yn", unit="只", in_tank=False,
             note="DWG：高压中性点套管 OT502，1 件"),
        dict(k="bLV", cat="低压套管", model="BRLW3-72.5/1600-4", qty="lv_bush", unit="只", in_tank=False,
             note="DWG：OT472，3 件"),
        dict(k="cons", cat="储油柜", model="φ1200X4000", qty=1, unit="套", in_tank=False, src="cons",
             note="DWG：Φ1200*4000 马思汉胶囊；成套重 2600"),
        dict(k="rad", cat="散热器", model="PC2200-26/520", qty="nrad", unit="组", in_tank=False, src="rad",
             note="DWG：保定多田，风冷面积 35.8 m²/组，共 16 组"),
        dict(k="riser", cat="升高座", model="升高座（成套）", qty=1, unit="套", note="DWG：2000 kg，计入油箱及附件"),
        dict(k="oilpur", cat="净油器", model="净油器（成套）", qty=1, unit="套", in_tank=False, note="DWG：1200 kg"),
        dict(k="fan", cat="风扇", model="风扇（待确认型号）", qty="fan", unit="只", in_tank=False,
             note="非 ONAN 时每组散热器 2 只；型号、价格待补"),
        dict(k="fbox", cat="风冷控制箱", model="风冷控制箱（通用）", qty="fbox", unit="套", in_tank=False,
             note="非 ONAN 时 1 套；价格待补"),
        dict(k="gas", cat="气体继电器", model="待确认（气体继电器）", qty=1, unit="只", in_tank=False, note="DWG 未列；型号待补"),
        dict(k="prv", cat="压力释放阀", model="待确认（压力释放阀）", qty="prv", unit="只", in_tank=False, note="DWG 未列；型号待补"),
        dict(k="thermo", cat="油面温控器", model="待确认（油面温控器）", qty=2, unit="套", in_tank=False, note="DWG 未列；型号待补"),
        dict(k="tbox", cat="本体端子箱", model="本体端子箱（通用）", qty=1, unit="套", in_tank=False, note="价格待补"),
        dict(k="gasket", cat="密封件", model="待确认（密封件）", qty=1, unit="套", in_tank=False, note="DWG 未列；型号待补"),
    ],
    anchor=[
        ("铁心直径 D (mm)", 840, "DWG 第 1 页", "D", "0"),
        ("心柱净截面 (cm²)", 5006.75, "DWG 第 1 页 铁心计算", "Ac", "2"),
        ("上轭净截面 (cm²)", 2689.23, "DWG 第 1 页 铁心计算", "Ay", "2"),
        ("窗高 Hw (mm)", 1770, "DWG 第 1 页", "Hw", "0"),
        ("铁轭中心距 M0 (mm)", 1710, "DWG 第 1 页", "M0", "0"),
        ("旁M0 (mm)", 1105, "DWG 第 3 页 830+217.5+57.5", "M0b", "0"),
        ("低压内半径 (mm)", 460, "DWG 第 3 页 绝缘半径", "R1", "1"),
        ("低压外半径 (mm)", 556.5, "DWG 第 3 页 绝缘半径", "R2", "1"),
        ("高压内半径 (mm)", 621.5, "DWG 第 3 页 绝缘半径", "R3", "1"),
        ("高压外半径 (mm)", 746.5, "DWG 第 3 页 绝缘半径", "R4", "1"),
        ("调压外半径 (mm)", 830, "DWG 第 3 页 绝缘半径", "R_out", "1"),
        ("匝电压 et (V/匝)", 192.9825, "DWG 第 1 页", "et", "3"),
        ("高压匝数", 688, "DWG 第 2 页", "N_H", "0"),
        ("低压匝数", 342, "DWG 第 2 页", "N_L", "0"),
        ("调压匝数", 68, "DWG 第 4 页 756−688", "N_T", "0"),
        ("高压平均匝长 (m)", 4.298, "DWG 第 2 页", "L_H", "3"),
        ("低压平均匝长 (m)", 3.193, "DWG 第 2 页", "L_L", "3"),
        ("调压平均匝长 (m)", 5.119, "DWG 第 3 页", "L_T", "2"),
        ("铁心重 (kg)", 52354, "DWG 第 1 页 铁心计算合计", "W_core", "0"),
        ("硅钢片 (kg)", 52666, "DWG 第 1 页 器身重量", "W_fe", "0"),
        ("高压导线重（含纸）(kg)", 10240, "DWG 3331+6909", "W_H", "0"),
        ("低压导线重（含纸）(kg)", 6649, "DWG 第 5 页", "W_L", "0"),
        ("调压导线重（含纸）(kg)", 1084, "DWG 第 5 页 893/1084", "W_T", "0"),
        ("铜导线 (kg)", 18078, "DWG 第 1 页 器身重量", "W_cu", "0"),
        ("器身重 (kg)", 81400, "DWG 第 1 页", "W_active", "0"),
        ("油箱长 (mm)", 7270, "DWG 第 5 页", "tL", "0"),
        ("油箱宽 (mm)", 2270, "DWG 第 5 页", "tW", "0"),
        ("油箱高 (mm)", 2910, "DWG 第 5 页", "tH", "0"),
        ("空箱装油 (kg)", 39916, "DWG 第 5 页 油重量计算", "V_oil", "0"),
        ("器身排油重 (kg)", 12434, "DWG 第 5 页", "W_disp", "0"),
        ("箱内油重 (kg)", 27482, "DWG 第 5 页", "oil_tank", "0"),
        ("散热器组数", 16, "DWG 第 5 页", "nrad", "0"),
        ("冷却装置重 (kg)", 8240, "DWG 第 5 页", "W_rad", "0"),
        ("储油柜油重 (kg)", 2586, "DWG 第 5 页", "oil_cons", "0"),
        ("储油柜重 (kg)", 2600, "DWG 第 5 页", "W_cons", "0"),
        ("总油重 (kg)", 36700, "DWG 第 5 页", "W_oil", "0"),
        ("上节油箱 (kg)", 9500, "DWG 第 5 页", "Wtank_up", "0"),
        ("下节油箱 (kg)", 13500, "DWG 第 5 页", "Wtank_lo", "0"),
        ("油箱及附件重 (kg)", 29000, "DWG 第 5 页", "W_tankass", "0"),
        ("附件重 (kg)", 15500, "DWG 第 5 页", "W_comp_all", "0"),
        ("总重 (kg)", 147100, "DWG 第 5 页", "W_total", "0"),
        ("运输重 (kg)", 97000, "DWG 第 5 页", "W_transport", "0"),
        ("空载损耗 (W)", 64500, "DWG 第 5 页", "P0", "0"),
        ("负载损耗 额定分接 (W)", 312400, "DWG 第 5 页", "Pk", "0"),
        ("阻抗 UX 额定分接 (%)", 13.8, "DWG 第 4 页", "UX", "2"),
        ("油平均温升 (K)", 32.5, "DWG 第 5 页", "tau_oil", "1"),
    ],
)

# ---------------------------------------------------------------------------------------------
# 110kV：SF11-32000/115-10.5 —— 只有经理 BOM 截图（货物清单分析表），按总量反推
# ---------------------------------------------------------------------------------------------
T110 = Template(
    tid="T110", cls=110, core="3柱", tap="inwind",
    title="110kV 级 · 三相双绕组 · 3柱铁心 · 线段内调压",
    status="仅按 SF11-32000/115 的 BOM 总量标定，未经计算单逐项校核",
    status_note="锚点只有 BOM 截图：硅钢片 17.95t、扁铜线 5.04t、油 10.5t、钢材 8.69t、总重 49.9t、散热器 6 组"
                "（BOM 数量按净用量对标）。橙色项是按这些总量和表头 P0/Pk 反推或从 35kV 外推的，没有逐项真值；"
                "拿到 110kV 计算单后必须重标。组部件重量 BOM 未给，总重靠「其它附件重」凑齐。",
    p=dict(COMMON, **dict(
        proj="SF11-32000/115-10.5", S=32000, UH=115, connH="YN", UL=10.5, connL="d", tap_mode="无励磁", tap_rng=5,
        uk=10.5, cooling="ONAN/ONAF", freq=50, p0_g=24.9, pk_g=124.5,
        # 铁心：D=600 为假设；牌号 / 磁密按 BOM 表头 P0=24.9kW 反推（接缝系数沿用 1.1）
        Kd=44.86, grade="30Q140", Bm=1.671, kstack=0.97, h_w=664, fe_extra=0,
        # 绝缘半径链：全部是假设的典型值（没有计算单）
        c_in=20, a_LV=62, duct=42, a_HV=70, gap_ph=44, c_hw=0.87, S_ref=32000,
        # 线圈：电密按 BOM 扁铜线 5.04t 反推
        w_H="连续式", c_H="纸包扁线", J_H=3.072, kp_H=1.03, k_tap_in=0,
        w_L="双螺旋", c_L="纸包扁线", J_L=3.072, kp_L=1.03,
        # 油箱：长按总油 10.5t、面密度按钢材 8.69t、其它附件按总重 49.9t 反推
        L_e1=950, L_oltc=0, L_e2=888, c_W=438, c_bot=260, c_top=200, h_y=220,
        k_vol=0.8895, fill_oil=0.9, q_tank=107.1, r_up=0.5,
        shield=0, leads_t=0.5, bar_t=0.5, bushing_w=700, misc_w=3756,
        # 油：BOM 只写「储油柜(胶囊式)」，规格未给，暂按 φ900×3150
        k_conserv=0.08, conserv_factor=1.4, conserv_kit=1.3,
        # 损耗与散热：q_s 按 BOM「散热器 6 组」反推
        k_joint=1.1, k_lead=0.018, k_eddy=0.04, k_stray=0.022, k_temp=1.032, q_s=550,
        rad_pick="PC-2400-28片",
        # 物料：绝缘件 = BOM 绝缘纸板 0.6t；成型件按 BOM 0.12（单位套/台）@2.5 万
        k_ins=0.026, ins_loss_fixed=None, extra_w=0, insf_qty=0.12,
    )),
    warn={"Kd", "grade", "Bm", "h_w", "c_in", "a_LV", "duct", "a_HV", "gap_ph", "c_hw", "J_H", "J_L", "kp_H", "kp_L", "k_tap_in",
          "L_e1", "L_e2", "c_W", "c_bot", "c_top", "h_y", "k_vol", "fill_oil", "q_tank", "r_up", "leads_t", "bar_t", "bushing_w",
          "misc_w", "k_conserv", "conserv_kit", "k_joint", "k_lead", "k_eddy", "k_stray", "k_temp", "q_s", "k_ins", "k_plate",
          "k_exp_build", "k_exp_clear", "q_tank_exp", "k_exp_leads", "UX"},
    over={"UX": 10.5},              # 保证值；本模板的阻抗公式未经 110kV 计算单验证，先按保证值代入杂散损耗
    comps=[
        dict(k="detc", cat="无励磁分接开关", model="MSG", qty="detc", unit="台", note="BOM 1.32 浙江腾龙"),
        dict(k="bHV", cat="高压套管", model="BRDLW-126/630-4", qty=3, unit="支", note="BOM 1.1"),
        dict(k="bN", cat="中性点套管", model="BRDLW-126/630-4", qty="yn", unit="支", note="BOM 1.3"),
        dict(k="bLV", cat="低压套管", model="BFWC-24/2000-4", qty="lv_bush", unit="支", note="BOM 1.2"),
        dict(k="cons", cat="储油柜", model="φ900X3150", qty=1, unit="套", src="cons",
             note="BOM 1.4 储油柜(胶囊式)；规格未给，暂按 φ900×3150 配重量"),
        dict(k="oilgauge", cat="油位计", model="YZF3-250", qty=1, unit="台", note="BOM 1.5"),
        dict(k="gas", cat="气体继电器", model="QJ4-50", qty=1, unit="套", note="BOM 1.6"),
        dict(k="breather", cat="吸湿器", model="XS2-1.0", qty=1, unit="台", note="BOM 1.7"),
        dict(k="prv", cat="压力释放阀", model="YSF9-55/50DKJ", qty=1, unit="套", note="BOM 1.8"),
        dict(k="thermo", cat="油面温控器", model="BW-303A", qty=2, unit="台", note="BOM 1.9"),
        dict(k="wthermo", cat="绕组温控器", model="绕组温控器（通用）", qty=1, unit="套", note="BOM 1.10"),
        dict(k="tbox", cat="本体端子箱", model="变压器端子接线箱（BOM）", qty=1, unit="套", note="BOM 1.11"),
        dict(k="earth", cat="铁心接地引下线及套管", model="铁心接地引下线及套管（通用）", qty=1, unit="套", note="BOM 1.12"),
        dict(k="fanbox", cat="风冷控制箱及风机", model="风冷控制箱及风机（BOM 成套）", qty=1, unit="套", note="BOM 1.13"),
        dict(k="gasket", cat="密封件", model="密封件（BOM）", qty=1, unit="套", note="BOM 1.14"),
        dict(k="valves", cat="阀门", model="各种阀门（BOM 成套）", qty=1, unit="套", note="BOM 1.15"),
        dict(k="nameplate", cat="铭牌及标示牌", model="铭牌、标示牌和警示牌（BOM）", qty=1, unit="套", note="BOM 1.16"),
        dict(k="cable", cat="连接电缆", model="组部件与控制柜连接电缆（BOM）", qty=1, unit="套", note="BOM 1.17"),
        dict(k="rad", cat="散热器", model="PC-2400-28片", qty="nrad", unit="组", src="rad",
             note="BOM 1.33：6 组 @0.5 万；型号未给，暂按此型配面积与重量"),
    ],
    anchor=[
        ("硅钢片 (t)", 17.95, "BOM 2.1", "m_fe", "2"),
        ("扁铜线 (t)", 5.04, "BOM 2.2", "m_cu", "2"),
        ("变压器油 (t)", 10.5, "BOM 2.4", "m_oil", "2"),
        ("钢材 (t)", 8.69, "BOM 2.5", "m_steel", "2"),
        ("总重 (t)", 49.9, "BOM 表头（≈）", "W_total_t", "2"),
        ("散热器 (组)", 6, "BOM 1.33", "nrad", "0"),
    ],
)

TEMPLATES = [T35, T110, T220]

# 工厂 COST 表 2010 年价格（只用于回归里回放 COST 小计，不进默认价格表）
COST_2010_PRICE = {"硅钢片": 1.6, "纸包扁线": 4.2, "换位导线": 4.7, "组合导线": 4.2, "引线铜": 4.2, "铜排": 4.2,
                   "绝缘纸板": 2.7, "变压器油": 1.0, "钢材": 0.5, "散热器": 1.0}
COST_2010_TOTAL = 67.6272          # COST!J31

# 价格表：(物料, 单位, 单价 万元, 来源/日期, 备注)
PRICES = [
    ("硅钢片", "t", 1.2, "BOM 2026-12（宝武钢）", "工厂 COST 表 2010 年为 1.6"),
    ("纸包扁线", "t", 8.2, "BOM 2026-12（扁铜线）", "COST 2010 为 4.2"),
    ("换位导线", "t", 6.05, "估算表参考价（Sheet1 近期比价）", "无 BOM 价；COST 2010 为 4.7"),
    ("组合导线", "t", 5.2, "估算表参考价（Sheet1 近期比价）", "COST 2010 为 4.2"),
    ("引线铜", "t", 5.2, "估算表参考价（Sheet1 近期比价）", "COST 2010 为 4.2"),
    ("铜排", "t", 5.2, "估算表参考价（Sheet1 近期比价）", "COST 2010 为 4.2"),
    ("绝缘纸板", "t", 2.0, "BOM 2026-12（邵阳电工）", "COST「绝缘件」为 2.7"),
    ("绝缘成型件", "套", 2.5, "BOM 2026-12", "按套计，不按吨"),
    ("变压器油", "t", 0.9, "BOM 2026-12（中石化）", "COST 2010 为 1.0"),
    ("钢材", "t", 1.2, "BOM 2026-12（宝钢）", "COST「钢板」2010 为 0.5"),
    ("散热器", "t", 1.0, "COST 2010（散热器按吨计价）", "BOM 2026 散热器按组 0.5 万/组，型号未给"),
]

# 组件库：(类别, 型号, 适用电压级, 单位, 单重 kg, 油重 kg, 单价 万元, 价格来源, 备注)
# 模板页按「型号」查表：型号名全表唯一（同一型号用于两个类别时，两行数据要保持一致）。
# 单重/油重为 "link" 表示到时用公式链到「储油柜规格」页；None = 没有真值，留空待补。
CATALOG = [
    ("有载分接开关", "350Y-40.5/B-10071", "35", "套", None, None, 11.0, "COST 2010", "SZ20-10000/35 用；开关本体重未给"),
    ("有载分接开关", "MIII-500Y-123C-10193W", "220", "套", None, None, None, "", "SFZ10-120000/230 用；价格、重量待补"),
    ("无励磁分接开关", "WSL-1250/35(三相)", "35", "只", None, None, 2.0, "COST 2010", ""),
    ("无励磁分接开关", "MSG", "110", "台", None, None, 2.0, "BOM 2026-12", "SF11-32000/115 用（浙江腾龙）"),
    ("高压套管", "BRDLW-126/630", "35", "只", None, None, 0.85, "COST 2010", "35kV 产品配 126kV 级套管"),
    ("高压套管", "BRDLW-126/630-4", "110", "支", None, None, 0.83, "BOM 2026-12", "江苏"),
    ("高压套管", "BRLW-252/630-3", "220", "只", None, None, None, "", "DWG OT669；价格待补"),
    ("中性点套管", "BRDLW-72.5/630", "35", "只", None, None, 0.70, "COST 2010", ""),
    ("中性点套管", "BRDLW-126/630-4", "110", "支", None, None, 0.83, "BOM 2026-12", ""),
    ("中性点套管", "BRLW-126/630-3", "220", "只", None, None, None, "", "DWG OT502；价格待补"),
    ("低压套管", "BD-24/4000", "35", "只", None, None, 0.30, "COST 2010", ""),
    ("低压套管", "BD-46/1250", "35", "只", None, None, 0.30, "COST 2010", "参考机数量为 0"),
    ("低压套管", "BFWC-24/2000-4", "110", "支", None, None, 0.20, "BOM 2026-12", "江苏"),
    ("低压套管", "BRLW3-72.5/1600-4", "220", "只", None, None, None, "", "DWG OT472；价格待补"),
    ("储油柜", "φ800X1700", "通用", "套", "link", "link", 5.0, "COST 2010", "自重/油重链到「储油柜规格」；COST 该行标的写的是 φ900×3150"),
    ("储油柜", "φ900X3150", "通用", "套", "link", "link", 5.0, "COST 2010", ""),
    ("储油柜", "φ1200X4000", "220", "套", "link", "link", None, "", "DWG：马思汉胶囊；价格待补"),
    ("储油柜", "胶囊式（规格待确认）", "110", "套", None, None, 2.0, "BOM 2026-12", "规格、重量待补"),
    ("风扇", "DBF-8Q10", "通用", "只", None, None, 0.3, "COST 2010", ""),
    ("风扇", "风扇（待确认型号）", "220", "只", None, None, None, "", "DWG 未列型号；价格待补"),
    ("风冷控制箱", "风冷控制箱（通用）", "通用", "套", None, None, 5.0, "COST 2010", ""),
    ("风冷控制箱及风机", "风冷控制箱及风机（BOM 成套）", "110", "套", None, None, 4.0, "BOM 2026-12", "华辰配套"),
    ("本体端子箱", "本体端子箱（通用）", "通用", "套", None, None, 0.5, "COST 2010", ""),
    ("本体端子箱", "变压器端子接线箱（BOM）", "110", "套", None, None, 0.5, "BOM 2026-12", "江苏华辰"),
    ("互感器", "LRB-110", "35", "只", None, None, 0.16, "COST 2010", ""),
    ("互感器", "LRB-60", "35", "只", None, None, 0.16, "COST 2010", ""),
    ("气体继电器", "QJ2-80G", "35", "只", None, None, 0.043, "COST 2010", ""),
    ("气体继电器", "QJ4-50", "110", "套", None, None, 0.10, "BOM 2026-12", "辽宁"),
    ("气体继电器", "待确认（气体继电器）", "220", "只", None, None, None, "", "DWG 未列"),
    ("压力释放阀", "YSF1-55/130KJ", "35", "只", None, None, 0.076, "COST 2010", ""),
    ("压力释放阀", "YSF9-55/50DKJ", "110", "套", None, None, 0.15, "BOM 2026-12", ""),
    ("压力释放阀", "待确认（压力释放阀）", "220", "只", None, None, None, "", "DWG 未列"),
    ("油面温控器", "温度计（COST 通用）", "35", "套", None, None, 0.15, "COST 2010", "COST：温度计 2 套"),
    ("油面温控器", "BW-303A", "110", "台", None, None, 0.15, "BOM 2026-12", ""),
    ("油面温控器", "待确认（油面温控器）", "220", "套", None, None, None, "", "DWG 未列"),
    ("绕组温控器", "绕组温控器（通用）", "110", "套", None, None, 0.38, "BOM 2026-12", ""),
    ("油位计", "YZF3-250", "110", "台", None, None, 0.056, "BOM 2026-12", "辽宁"),
    ("吸湿器", "XS2-1.0", "110", "台", None, None, 0.096, "BOM 2026-12", "沈阳同盟"),
    ("铁心接地引下线及套管", "铁心接地引下线及套管（通用）", "110", "套", None, None, 0.10, "BOM 2026-12", "河间亚辰"),
    ("密封件", "胶垫（COST 通用）", "35", "套", None, None, 0.4, "COST 2010", ""),
    ("密封件", "密封件（BOM）", "110", "套", None, None, 0.3, "BOM 2026-12", "南通神马"),
    ("密封件", "待确认（密封件）", "220", "套", None, None, None, "", "DWG 未列"),
    ("阀门", "蝶阀（每组散热器 2 只）", "35", "只", None, None, 0.02, "COST 2010", "蝶阀、阀门"),
    ("阀门", "各种阀门（BOM 成套）", "110", "套", None, None, 0.3, "BOM 2026-12", "河间亚辰"),
    ("铭牌及标示牌", "铭牌、标示牌和警示牌（BOM）", "110", "套", None, None, 0.02, "BOM 2026-12", "江苏华辰"),
    ("连接电缆", "组部件与控制柜连接电缆（BOM）", "110", "套", None, None, 0.2, "BOM 2026-12", "江苏华辰"),
    ("升高座", "升高座（成套）", "220", "套", 2000, None, None, "DWG 第 5 页", "价格待补"),
    ("净油器", "净油器（成套）", "220", "套", 1200, None, None, "DWG 第 5 页", "价格待补"),
]
CONSERVATORS = [  # (规格, 自重 kg, 油重 kg) —— 前 10 行源自 30074H-10M「储油柜规格」，第 11 行来自 220kV DWG
    ("630X1400", 170, 140), ("630X1600", 200, 160), ("630X1900", 230, 190), ("800X1700", 260, 270),
    ("800X2800", 430, 450), ("800X3500", 540, 560), ("900X3150", 550, 650), ("900X3500", 600, 700),
    ("1100X3000", 650, 900), ("1100X3500", 750, 1050), ("1200X4000", 2600, 1847),
]
