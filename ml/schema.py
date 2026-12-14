"""
字段映射：工厂「电磁计算单」(JSD) +「单台套材料成本核算」(COST) → 一行扁平记录。

字段分组（group）决定一个字段能否作为报价阶段的预测输入：
  spec    询价时已知的基本参数（容量、电压、阻抗、损耗标准…）  → 可作特征
  design  设计完成后才有的结果（铁心直径、磁密、电密…）        → 预测价格属于"泄漏"，只用于诊断或耗材量模型
  qty     耗材量 / 重量                                          → 耗材量模型的预测目标
  cost    成本 / 价格 / 材料单价                                  → 价格模型的预测目标；单价用于跨时点归一
  meta    标识信息（文件、产品代号、日期）

定位方式：优先"标签锚定"——在期望单元格附近找标签文字，再取标签右侧 / 下方 / 左侧第 n 个数值；
找不到锚点时退回到固定单元格 cell。JSD 表是 7 个并排的打印页，同一标签会出现多次，
所以总是在离期望单元格最近的那个标签上取值。
"""
from dataclasses import dataclass


@dataclass(frozen=True)
class Field:
    name: str
    cell: str                 # 期望单元格（锚点找不到时的回退位置）
    kind: str = "num"         # num | text | join | any
    group: str = "design"     # spec | design | qty | meta
    unit: str = ""
    desc: str = ""
    label: str = ""           # 锚点标签：去掉全部空白后的写法，如 '阻       抗:' → '阻抗:'
    n: int = 1                # 取标签指定方向上第 n 个数值
    direction: str = "right"  # right | below | left
    join_to: str = ""         # kind=join：把 cell … join_to 的单元格顺序拼接
    sheet: str = "JSD"
    scale: float = 1.0        # 单位换算系数（表里是 W、字段要 kW 时填 0.001）


JSD_FIELDS = [
    # ---------------- meta ----------------
    Field("project_code", "S5", "text", "meta", "", "产品代号（图号）", label="产品代号:"),
    Field("model", "O2", "text", "meta", "", "型号，如 SZ20"),
    Field("tag", "F2", "text", "meta", "", "项目 / 方案标签"),
    Field("site_name", "HH2", "text", "meta", "", "站名 / 用户"),
    # ---------------- spec：询价阶段已知 ----------------
    Field("capacity_kva", "I4", "num", "spec", "kVA", "额定容量", label="容量"),
    Field("phases", "Z24", "num", "spec", "相", "相数", label="相", direction="left"),
    Field("freq_hz", "K6", "num", "spec", "Hz", "频率", label="Hz", direction="left"),
    Field("cooling", "K7", "text", "spec", "", "冷却方式 ONAN / ONAF …"),
    Field("hv_kv", "S6", "num", "spec", "kV", "高压额定电压", label="电压组合:", n=1),
    Field("tap_steps", "V6", "num", "spec", "级", "调压级数（每向）", label="电压组合:", n=2),
    Field("tap_step_pct", "X6", "num", "spec", "%", "每级调压幅度", label="电压组合:", n=3),
    Field("lv_kv", "AB6", "num", "spec", "kV", "低压额定电压", label="电压组合:", n=4),
    Field("vector_group", "I5", "join", "spec", "", "联结组标号", join_to="L5"),
    Field("impedance_pct", "X8", "num", "spec", "%", "短路阻抗（标准值）", label="阻抗:"),
    Field("load_loss_kw_guar", "T9", "num", "spec", "kW", "负载损耗（保证值）", label="负载损耗:"),
    Field("no_load_loss_kw_guar", "T10", "num", "spec", "kW", "空载损耗（保证值）", label="空载损耗:"),
    Field("no_load_current_pct_guar", "T11", "num", "spec", "%", "空载电流（保证值）", label="空载电流:"),
    Field("noise_db", "AI10", "num", "spec", "dB", "噪声（保证值）", label="噪声"),
    Field("neutral_kv", "AI8", "num", "spec", "kV", "中性点电压", label="中性点"),
    Field("hv_ac_kv", "I12", "num", "spec", "kV", "高压线端工频耐受电压", label="工频", direction="below"),
    Field("hv_li_kv", "K12", "num", "spec", "kV", "高压线端雷电全波冲击电压", label="全波", direction="below"),
    Field("hv_chopped_kv", "M12", "num", "spec", "kV", "高压线端截波冲击电压", label="截波", direction="below"),
    Field("lv_li_kv", "K16", "num", "spec", "kV", "低压线端雷电全波冲击电压", label="全波", direction="below", n=3),
    # ---------------- design：设计完成后才有 ----------------
    Field("core_grade", "AM23", "any", "design", "", "硅钢片牌号（表中可能是序号，抽取时换成牌号）", label="硅钢片牌号"),
    Field("core_lam_mm", "U25", "num", "design", "mm", "硅钢片片厚", label="片厚"),
    Field("core_stack_factor", "AB25", "num", "design", "", "叠片系数", label="叠片系数"),
    Field("flux_density_set_t", "AL22", "num", "design", "T", "设定磁密", label="设定磁密"),
    Field("flux_density_t", "X27", "num", "design", "T", "实际磁密", label="磁密(T)", direction="below"),
    Field("specific_loss_w_kg", "AB27", "num", "design", "W/kg", "工作磁密下的单位铁损", label="W/kg", direction="below"),
    Field("core_diam_mm", "V24", "num", "design", "mm", "铁心直径 D", label="直径"),
    Field("core_area_cm2", "Q27", "num", "design", "cm²", "心柱净截面", label="心柱"),
    Field("yoke_area_cm2", "Q28", "num", "design", "cm²", "铁轭截面", label="轭"),
    Field("window_h_mm", "AH25", "num", "design", "mm", "窗高 Hw", label="窗高"),
    Field("center_dist_mm", "AM25", "num", "design", "mm", "铁轭中心距 M0", label="M0"),
    Field("hv_turns", "BI11", "num", "design", "匝", "高压绕组匝数"),
    Field("lv_turns", "DL11", "num", "design", "匝", "低压绕组匝数"),
    Field("hv_conductor", "AZ18", "text", "design", "", "高压导线型号 ZB / ZZB …"),
    Field("lv_conductor", "DE18", "text", "design", "", "低压导线型号 HMNC / ZB …"),
    Field("hv_winding_type", "CA4", "text", "design", "", "高压绕组型式"),
    Field("lv_winding_type", "CZ16", "text", "design", "", "低压绕组型式"),
    Field("hv_current_density", "BA21", "num", "design", "A/mm²", "高压电密"),
    Field("lv_current_density", "DK21", "num", "design", "A/mm²", "低压电密"),
    Field("tap_changer_spec", "U21", "join", "design", "", "分接开关型号", join_to="AD21"),
    # 第 4 页「产品性能」表：标准值在标签右 4 列、设计值再右 3 列；损耗表里单位是 W，这里换成 kW
    Field("load_loss_kw_design", "EH15", "num", "design", "kW", "负载损耗（设计值）", label="负载损耗", n=2, scale=0.001),
    Field("no_load_loss_kw_design", "EH16", "num", "design", "kW", "空载损耗（设计值）", label="空载损耗", n=2, scale=0.001),
    Field("no_load_current_pct_design", "EH18", "num", "design", "%", "空载电流（设计值）", label="空载电流", n=2),
    Field("impedance_pct_design", "EH19", "num", "design", "%", "短路阻抗（设计值）", label="短路阻抗", n=2),
    Field("radiator_type", "T22", "text", "design", "", "散热器型式"),
    Field("radiator_sets", "R22", "num", "design", "组", "散热器组数", label="冷却装置", n=1),
    Field("radiator_center_mm", "W22", "num", "design", "mm", "散热器中心距", label="冷却装置", n=2),
    Field("radiator_len_mm", "Z22", "num", "design", "mm", "散热器片长", label="冷却装置", n=3),
    Field("radiator_fins", "AD22", "num", "design", "片", "每组片数", label="冷却装置", n=4),
    Field("radiator_pitch_mm", "AF22", "num", "design", "mm", "片距", label="冷却装置", n=5),
    Field("conservator_spec", "T23", "text", "design", "", "储油柜规格"),
    Field("tank_l_mm", "P34", "num", "design", "mm", "油箱长", label="长:", direction="below"),
    Field("tank_w_mm", "S34", "num", "design", "mm", "油箱宽", label="宽:", direction="below"),
    Field("tank_h_mm", "V34", "num", "design", "mm", "油箱高", label="高:", direction="below"),
    Field("tank_vol_l", "AK44", "num", "design", "L", "箱内体积", label="箱内体积"),
    # ---------------- qty：耗材量 / 重量 ----------------
    Field("core_kg", "K19", "num", "qty", "kg", "硅钢片重（不含磁屏蔽）", label="硅钢片重"),
    Field("cu_kg", "K20", "num", "qty", "kg", "铜导线重（含纸绝缘）", label="铜导线重"),
    Field("cu_ctc_kg", "DM26", "num", "qty", "kg", "换位导线重（COST 表换位导线取此值）"),
    Field("active_part_kg", "K22", "num", "qty", "kg", "器身重", label="器身重"),
    Field("magnetic_shield_kg", "K27", "num", "qty", "kg", "磁屏蔽硅钢重", label="磁屏蔽"),
    Field("upper_tank_kg", "K32", "num", "qty", "kg", "上节油箱重"),
    Field("lower_tank_kg", "K38", "num", "qty", "kg", "下节油箱重"),
    Field("tank_total_kg", "K52", "num", "qty", "kg", "油箱重（总装）", label="油箱重（总装）"),
    Field("radiator_kg", "K41", "num", "qty", "kg", "散热器重", label="冷却装置"),
    Field("conservator_kg", "K43", "num", "qty", "kg", "储油柜重", label="储油柜"),
    Field("bushing_kg", "K44", "num", "qty", "kg", "套管重", label="套管"),
    Field("other_acc_kg", "K47", "num", "qty", "kg", "其它附件重", label="其它"),
    Field("tank_acc_kg", "K48", "num", "qty", "kg", "油箱及附件重", label="油箱及附件重"),
    Field("tank_oil_kg", "U47", "num", "qty", "kg", "油箱内油重", label="油箱内油重"),
    Field("radiator_oil_kg", "U51", "num", "qty", "kg", "散热器油重", label="冷却装置油重"),
    Field("conservator_oil_kg", "U53", "num", "qty", "kg", "储油柜油重", label="储油柜油重"),
    Field("oil_kg", "U55", "num", "qty", "kg", "总油重", label="总油重"),
    Field("total_kg", "K59", "num", "qty", "kg", "总重", label="总重"),
]

# 询价阶段必须有的参数；缺了这一行的记录不能进入报价预测训练集
REQUIRED_SPEC = ["capacity_kva", "hv_kv", "lv_kv"]

# ---------------------------------------------------------------------------
# COST 表：按"材料名称"匹配，不按行号（不同电压等级套管 / 开关行数不同）
# ---------------------------------------------------------------------------
COST_NAME_KEYS = {
    "铜线": "cu_wire",            # 再按规格列细分：组合导线 / 换位导线
    "引线": "leads",
    "铜排": "bar",
    "硅钢片": "core",
    "变压器油": "oil",
    "钢板": "plate",
    "绝缘件": "insul",
    "无载开关": "detc", "无励磁开关": "detc",
    "有载开关": "oltc",
    "散热器": "radiator",
    "蝶阀、阀门": "valves", "阀门": "valves", "蝶阀": "valves",
    "风扇": "fan",
    "风冷控制箱": "fan_panel",
    "本体端子箱": "terminal_box",
    "储油柜": "conservator",
    "互感器": "ct",
    "气体继电器": "gas_relay",
    "压力释放阀": "prv",
    "温度计": "thermometer",
    "胶垫": "gasket",
}
COST_SUBSTRING_KEYS = [("套管", "bushing")]
COST_SUBTOTALS = {"小计": ("material_cost", "J"), "运费、保险费": ("freight_cost", "J"),
                  "合计": ("total_cost", "J"), "销售参考价": ("ref_price", "C")}
COST_FIXED_SUBTOTALS = {"material_cost": "J31", "freight_cost": "J32", "total_cost": "J33", "ref_price": "C34"}

# 按吨计价、有工艺损耗的主料：跨时点归一价格时按 数量 × (1+损耗) × 参考时点单价 重算
BULK_MATERIALS = ["cu_comb", "cu_ctc", "cu_wire", "leads", "bar", "core", "oil", "plate", "insul"]

# 硅钢片牌号在「硅钢片性能数据表」第 1 行的第 2、4、…、24 列；JSD 表里填的是序号
GRADE_SHEET, GRADE_ROW, GRADE_COL0, GRADE_COL_STEP, GRADE_N = "硅钢片性能数据表", 1, 2, 2, 12

# 手工补充列（销售实际成交价、报价日期等），通过 overrides.csv 并入
MANUAL_FIELDS = ["quote_price", "quote_date", "customer", "won", "notes"]


def cost_columns(keys):
    """COST 表每个物料输出的列。"""
    return [f"cost_{k}_{s}" for k in keys for s in ("qty", "price", "amt", "loss", "spec")]


def canonical_order(cost_keys):
    order = [f.name for f in JSD_FIELDS if f.group == "meta"]
    order += ["cost_date"]
    order += [f.name for f in JSD_FIELDS if f.group == "spec"]
    order += [f.name for f in JSD_FIELDS if f.group == "design"]
    order += [f.name for f in JSD_FIELDS if f.group == "qty"]
    order += cost_columns(cost_keys)
    order += ["material_cost", "freight_cost", "total_cost", "ref_price"]
    order += MANUAL_FIELDS
    return order
