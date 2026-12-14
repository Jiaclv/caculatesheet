"""
生成"仿真"数据，用于在真实历史数据到位之前把整条流水线跑通、联调。

做法：按电压等级随机采样容量、电压组合、阻抗、调压、冷却方式、损耗水平等参数，
用《变压器耗材量快速估算表》里同一套几何 / 电磁关系算出硅钢片、铜、油、钢板用量
（已按 SZ20-10000/35 校准），再乘以随时间波动的材料单价得到材料成本，
最后按参考机 COST 表口径（材料成本 × 1.3 加成、有载开关不加成、再加运费）形成参考价。

⚠ 合成数据只能用来测试代码和流程，不能得出任何真实结论。
   输出放在 data/synthetic/，build_dataset.py 默认拒绝把它和真实数据混在一起。

用法：python make_synthetic.py --n 400 --out data/synthetic/designs.csv
"""
import argparse
import datetime as dt
import math
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402

import schema as S  # noqa: E402

ROOT = os.path.dirname(os.path.abspath(__file__))

# 与 build_estimator.py 的 CLASS_COEF 同源（Kd, h_w, b_M0, a_LV, a_HV, c_W, c_end, L_OLTC, c_top, c_bot, q_tank,
# k_ins, k_vol, S_ref, 引线 kg, 铜排 kg），另加采样范围
CLASSES = {
    10:  dict(coef=(40.0, 330, 95, 50, 135, 240, 200, 0, 60, 45, 55, 0.15, 0.95, 1000, 30, 30),   p_oltc=0.05, oltc=0.5,
              s_range=(400, 2500), uhs=[10, 11], uls=[0.4], uk=(4.0, 6.0), bush=(0.05, 0.05, 0.05), p_class=0.30),
    35:  dict(coef=(43.0, 350, 177.5, 1.619 * 1000 / math.pi - 430, 2.121 * 1000 / math.pi - 430, 215, 405, 720, 60, 45,
                    143, 3000 / 9204, 4756.9 / 5347.5, 10000, 200, 200), p_oltc=0.50, oltc=11.0,
              s_range=(2000, 31500), uhs=[35, 38.5], uls=[6.3, 10.5], uk=(6.0, 9.0), bush=(0.30, 0.30, 0.70), p_class=0.33),
    66:  dict(coef=(44.5, 400, 230, 95, 320, 400, 450, 720, 100, 60, 170, 0.35, 0.85, 10000, 300, 250), p_oltc=0.85, oltc=13.0,
              s_range=(6300, 63000), uhs=[66, 69], uls=[10.5, 35], uk=(8.0, 11.0), bush=(0.50, 0.30, 0.70), p_class=0.10),
    110: dict(coef=(47.0, 480, 330, 155, 620, 900, 600, 750, 250, 150, 235, 0.40, 0.80, 31500, 600, 500), p_oltc=0.95, oltc=15.0,
              s_range=(20000, 180000), uhs=[110, 121], uls=[10.5, 35, 38.5], uk=(10.0, 14.5), bush=(0.85, 0.30, 0.70), p_class=0.15),
    220: dict(coef=(51.0, 650, 640, 250, 900, 1200, 800, 800, 400, 250, 330, 0.45, 0.78, 240000, 2000, 1200), p_oltc=0.98, oltc=30.0,
              s_range=(120000, 360000), uhs=[220, 242], uls=[10.5, 35, 110], uk=(12.0, 18.0), bush=(3.00, 0.30, 1.50), p_class=0.12),
}
GRADES = ["27QG100", "30QG120", "B23R080", "B30R100", "30Q130"]      # 牌号 → 单位铁损 / 单价
GRADE_LOSS = {"27QG100": 0.76, "30QG120": 0.86, "B23R080": 0.80, "B30R100": 0.98, "30Q130": 1.22}
GRADE_PRICE = {"27QG100": 1.65, "30QG120": 1.42, "B23R080": 1.55, "B30R100": 1.25, "30Q130": 1.15}
LOSS = {"cu_comb": 0.02, "cu_ctc": 0.02, "leads": 0.02, "bar": 0.02, "core": 0.05, "oil": 0.10, "plate": 0.05, "insul": 0.25}


def price_series(rng, n, lo, hi, start=None):
    """有界随机游走：材料价随时间波动但不会跑飞，起点在 lo..hi 之间。"""
    mid, amp = (lo + hi) / 2, (hi - lo) / 2
    x = np.empty(n)
    x[0] = rng.uniform(lo, hi) if start is None else start
    for i in range(1, n):
        x[i] = mid + (x[i - 1] - mid) * 0.92 + rng.normal(0, amp * 0.12)
    return np.clip(x, lo, hi)


def design_one(rng, cls, price):
    c = CLASSES[cls]
    kd, h_w, b_m0, a_lv, a_hv, c_w, c_end, l_oltc, c_top, c_bot, q_tank, k_ins, k_vol, s_ref, leads0, bar0 = c["coef"]
    cap = math.exp(rng.uniform(*np.log(c["s_range"])))
    hv = rng.choice(c["uhs"])
    lv = rng.choice(c["uls"])
    uk = rng.uniform(*c["uk"]) + 0.02 * math.log10(cap / s_ref) * 10
    has_oltc = rng.random() < c["p_oltc"]
    onaf = rng.random() < (0.0 if cap < 2 * s_ref else 0.6)
    conn_h = ("YN" if cls >= 35 else "D") if rng.random() < 0.85 else ("Y" if cls >= 35 else "D")
    conn_l = "d" if rng.random() < 0.7 else "y"
    grade = rng.choice(GRADES, p=[0.15, 0.25, 0.3, 0.15, 0.15])
    bm = rng.uniform(1.68, 1.75)
    jh = rng.uniform(2.0, 2.6) * (0.95 if onaf else 1.0)
    jl = rng.uniform(2.4, 3.3)
    k = (cap / s_ref) ** 0.2 * (uk / 7.5) ** 0.25
    ks = max(1.0, k)

    # 铁心 / 绕组（同估算表公式）
    d = round(kd * cap ** 0.25 / 10) * 10
    ac_f1 = (0.90 + 0.04 * min(1.0, d / 430)) * math.pi / 4 * (d / 10) ** 2
    ac = ac_f1 * 0.97
    corner = 1.84 * 7.65 * ac_f1 * d / 1e4
    hw, m0 = d + h_w, d + 2 * b_m0 * k
    w_core = 7.65 * ac_f1 * (3 * hw + 4 * m0) / 1e4 + corner
    et = 4.44 * 50 * bm * ac / 1e4
    up_h = hv * 1000 / (math.sqrt(3) if conn_h.startswith("Y") else 1)
    i_h = cap * 1000 / (3 * up_h)
    n_h, a_h = up_h / et, i_h / jh
    l_h = math.pi * (d + a_hv * k) / 1000
    up_l = lv * 1000 / (math.sqrt(3) if conn_l == "y" else 1)
    i_l = cap * 1000 / (3 * up_l)
    n_l, a_l = up_l / et, i_l / jl
    l_l = math.pi * (d + a_lv * k) / 1000
    w_cu_h = 3 * n_h * l_h * a_h * 8.9 / 1000 * 1.03
    w_cu_l = 3 * n_l * l_l * a_l * 8.9 / 1000 * 1.03 * 1.10
    w_cu = w_cu_h + w_cu_l

    # 损耗 / 油箱 / 散热 / 油
    ps = GRADE_LOSS[grade] * (bm / 1.73) ** 2 * rng.uniform(0.97, 1.03)
    p0 = w_core * ps * 1.09
    pk = 2.356 * (jh ** 2 * w_cu_h / 1.03 + jl ** 2 * w_cu_l / 1.13) * 1.058 + 0.022 * cap * uk
    tl = 2 * c_end * ks + (l_oltc if has_oltc else 0) + 2 * m0
    tw, th = m0 + c_w * ks, (c_top + c_bot) * ks + hw + 2 * (d - 10)
    vol = tl * tw * th / 1e6 * k_vol
    a_shell = 2 * (tl + tw) * th / 1e6 + 2 * tl * tw / 1e6
    s_tank = 0.85 * 2 * (tl + tw) * (th - 100) / 1e6 + 0.75 * tl * tw / 1e6
    s_rad = 15 * (cap / 10000) ** 0.15
    n_rad = max(1, math.ceil(((p0 + 1.032 * pk) / 382 - s_tank) / (s_rad * (1.25 if onaf else 1))))
    rad_w, rad_oil = 255 * s_rad / 15, 80 * s_rad / 15
    tank_oil = max(0.0, 0.9 * vol - w_core / 7.4 - w_cu / 3.4)
    cons_oil = float(np.clip(round(0.10 * (tank_oil + n_rad * rad_oil) / 50) * 50, 140, 1050))
    oil_total = math.ceil((tank_oil + n_rad * rad_oil + cons_oil + 150) / 10) * 10
    w_tank = q_tank * (cap / s_ref) ** 0.25 * a_shell
    shield = 200 * (cap / s_ref) ** 0.75 if (cls >= 35 and rng.random() < 0.5) else 0.0

    # 用量（吨）与组件
    qty = {
        "cu_comb": w_cu_h / 1000, "cu_ctc": w_cu_l * 0.918 / 1000,
        "leads": leads0 * (cap / s_ref) ** 0.75 / 1000, "bar": bar0 * (cap / s_ref) ** 0.75 / 1000,
        "core": (w_core + shield) / 1000, "oil": oil_total / 1000,
        "plate": max(0.0, w_tank - 1.15 * shield) * 2 / 1000, "insul": k_ins * (w_core + w_cu) / 1000,
    }
    unit = {"cu_comb": price["cu"], "cu_ctc": price["cu"] + rng.uniform(0.5, 1.3), "leads": price["cu"], "bar": price["cu"],
            "core": GRADE_PRICE[grade] * price["core"], "oil": price["oil"], "plate": price["plate"], "insul": price["insul"]}
    comp = {
        "oltc": (1 if has_oltc else 0, c["oltc"]), "detc": (0 if has_oltc else 1, 2.0 if cls <= 35 else 3.0),
        "radiator": (round(n_rad * rad_w / 1000, 3), 1.0), "valves": (2 * n_rad, 0.02),
        "fan": (2 * n_rad if onaf else 0, 0.3), "fan_panel": (1 if onaf else 0, 5.0), "terminal_box": (1, 0.5),
        "conservator": (1, 5.0 * (1 + 0.5 * max(0.0, math.log10(cap / 10000)))),
        "bushing": (7 if conn_h.startswith("YN") else 6, None), "gas_relay": (1, 0.043), "prv": (2 if cap >= 31500 else 1, 0.076),
        "thermometer": (2, 0.15), "gasket": (1, 0.4),
    }
    bush_amt = 3 * c["bush"][0] + 3 * c["bush"][1] + (c["bush"][2] if conn_h.startswith("YN") else 0)
    material = sum(qty[m] * (1 + LOSS[m]) * unit[m] for m in qty)
    material += sum(q * p for k2, (q, p) in comp.items() if p is not None) + bush_amt
    freight = (2 + 0.03 * material) * rng.uniform(0.8, 1.2)
    markup = rng.normal(1.3, 0.04)
    oltc_amt = comp["oltc"][0] * c["oltc"]
    ref_price = (markup * (material - oltc_amt) + oltc_amt + freight) * math.exp(rng.normal(0, 0.05))

    rec = {
        "project_code": None, "model": ("SZ" if has_oltc else "S") + {10: "13", 35: "20", 66: "18", 110: "11", 220: "10"}[cls],
        "capacity_kva": round(cap / (10 if cap < 1e4 else 100)) * (10 if cap < 1e4 else 100), "phases": 3, "freq_hz": 50,
        "cooling": "ONAF" if onaf else "ONAN", "hv_kv": hv, "lv_kv": lv,
        "tap_steps": 8 if has_oltc else (3 if rng.random() < 0.5 else 2), "tap_step_pct": 1.25 if has_oltc else 2.5,
        "vector_group": f"{conn_h}{conn_l}11" if conn_l == "d" else f"{conn_h}{conn_l}1",
        "impedance_pct": round(uk, 2), "load_loss_kw_guar": math.ceil(pk * rng.uniform(1.01, 1.05) / 100) / 10,        # W → kW，向上取到 0.1
        "no_load_loss_kw_guar": math.ceil(p0 * rng.uniform(1.02, 1.06) / 100) / 10,
        "no_load_current_pct_guar": round(max(0.08, 0.6 * (10000 / cap) ** 0.35 * rng.uniform(0.9, 1.1)), 2),
        "noise_db": round(rng.uniform(54, 66), 0), "neutral_kv": hv if conn_h.startswith("YN") else None,
        "hv_ac_kv": {10: 35, 35: 85, 66: 140, 110: 230, 220: 395}[cls], "hv_li_kv": {10: 75, 35: 200, 66: 325, 110: 480, 220: 950}[cls],
        "lv_li_kv": {0.4: None, 6.3: 60, 10.5: 75, 35: 200, 38.5: 200, 110: 480}.get(lv),
        "core_grade": grade, "core_grade_idx": GRADES.index(grade) + 1, "core_lam_mm": 0.27 if grade.startswith("27") else 0.30,
        "core_stack_factor": 0.96 if grade.startswith("27") else 0.97, "flux_density_set_t": 1.75, "flux_density_t": round(bm, 3),
        "specific_loss_w_kg": round(ps, 3), "core_diam_mm": d, "core_area_cm2": round(ac, 2), "yoke_area_cm2": round(ac * 1.0015, 2),
        "window_h_mm": hw, "center_dist_mm": round(m0), "hv_turns": round(n_h), "lv_turns": round(n_l),
        "hv_conductor": "ZB", "lv_conductor": "HMNC" if cap > 5000 else "ZB",
        "hv_winding_type": "连续式" if cls >= 35 else "层式", "lv_winding_type": "螺旋式" if cap > 2000 else "层式",
        "hv_current_density": round(jh, 2), "lv_current_density": round(jl, 2), "tap_changer_spec": None,
        "load_loss_kw_design": round(pk / 1000, 1), "no_load_loss_kw_design": round(p0 / 1000, 2),
        "no_load_current_pct_design": round(0.5 * (10000 / cap) ** 0.35, 2), "impedance_pct_design": round(uk * rng.uniform(0.98, 1.03), 2),
        "radiator_type": "JPC", "radiator_sets": n_rad, "radiator_center_mm": 1200, "radiator_len_mm": round(1400 * s_rad / 15, -2),
        "radiator_fins": 21, "radiator_pitch_mm": 520, "conservator_spec": "900X3150",
        "tank_l_mm": round(tl), "tank_w_mm": round(tw), "tank_h_mm": round(th), "tank_vol_l": round(vol, 1),
        "core_kg": round(w_core), "cu_kg": round(w_cu), "cu_ctc_kg": round(w_cu_l * 0.918), "active_part_kg": math.ceil((w_core + w_cu) * 1.15 / 10) * 10,
        "magnetic_shield_kg": round(shield), "upper_tank_kg": round(w_tank * 0.9), "lower_tank_kg": round(w_tank * 0.5),
        "tank_total_kg": round(w_tank), "radiator_kg": round(n_rad * rad_w), "conservator_kg": round(550 * (cons_oil / 650) ** 0.7),
        "bushing_kg": round(180 * (cls / 35) ** 0.7), "other_acc_kg": 150,
        "tank_acc_kg": round(w_tank + shield + n_rad * rad_w + 550 + 180 + 150),
        "tank_oil_kg": round(tank_oil), "radiator_oil_kg": round(n_rad * rad_oil), "conservator_oil_kg": cons_oil, "oil_kg": oil_total,
        "total_kg": round((w_core + w_cu) * 1.15 + w_tank + shield + n_rad * rad_w + 550 + 330 + oil_total + 180),
        "material_cost": round(material, 4), "freight_cost": round(freight, 1), "total_cost": round(material + freight, 4),
        "ref_price": round(ref_price, 1), "cost_date": None,
    }
    for m, q in qty.items():
        rec.update({f"cost_{m}_qty": round(q, 3), f"cost_{m}_price": round(unit[m], 3), f"cost_{m}_amt": round(q * (1 + LOSS[m]) * unit[m], 4),
                    f"cost_{m}_loss": LOSS[m], f"cost_{m}_spec": None})
    for k2, (q, p) in comp.items():
        amt = bush_amt if k2 == "bushing" else q * p
        rec.update({f"cost_{k2}_qty": q, f"cost_{k2}_price": (round(amt / q, 4) if q else p), f"cost_{k2}_amt": round(amt, 4),
                    f"cost_{k2}_loss": None, f"cost_{k2}_spec": None})
    return rec


def main():
    ap = argparse.ArgumentParser(description="生成联调用合成数据")
    ap.add_argument("--n", type=int, default=400)
    ap.add_argument("--seed", type=int, default=20261201)
    ap.add_argument("--out", default=os.path.join(ROOT, "data", "synthetic", "designs.csv"))
    ap.add_argument("--dirty-frac", type=float, default=0.03, help="掺入多少比例的脏数据（缺目标、重复、异常值）用来测试清洗逻辑")
    args = ap.parse_args()
    rng = np.random.default_rng(args.seed)
    classes = list(CLASSES)
    probs = [CLASSES[c]["p_class"] for c in classes]

    # 时间轴上的材料价（万元/吨），2012-01 … 2025-10 按月
    months = pd.date_range("2012-01-01", "2025-10-01", freq="MS")
    series = {m: price_series(rng, len(months), lo, hi) for m, lo, hi in
              (("cu", 3.6, 7.6), ("core", 1.05, 1.75), ("oil", 0.6, 1.25), ("plate", 0.42, 0.62), ("insul", 2.4, 3.4))}
    rows = []
    for i in range(args.n):
        cls = int(rng.choice(classes, p=probs))
        t = int(rng.integers(0, len(months)))
        price = {m: float(v[t] * rng.uniform(0.97, 1.03)) for m, v in series.items()}
        rec = design_one(rng, cls, price)
        rec["cost_date"] = months[t].date().isoformat()
        rec["project_code"] = f"SIM-{i + 1:05d}"
        rec["source_file"] = f"synthetic_{i + 1:04d}.xlsx"
        rows.append(rec)

    # 脏数据：缺价格、重复产品代号、异常值
    n_dirty = int(args.n * args.dirty_frac)
    for j in range(n_dirty):
        i = int(rng.integers(0, len(rows)))
        kind = j % 3
        if kind == 0:
            rows[i]["ref_price"] = None
        elif kind == 1:
            dup = dict(rows[i])
            dup["source_file"] = dup["source_file"].replace(".xlsx", "_copy.xlsx")
            rows.append(dup)
        else:
            rows[i]["lv_kv"] = rows[i]["hv_kv"] * 10          # 低压比高压还高 → 应被判为无效
    df = pd.DataFrame(rows)
    cost_keys = sorted({c[5:-4] for c in df.columns if c.startswith("cost_") and c.endswith("_qty")})
    df = df.reindex(columns=["source_file", "extract_status"] + S.canonical_order(cost_keys))
    os.makedirs(os.path.dirname(args.out), exist_ok=True)
    df.to_csv(args.out, index=False, encoding="utf-8-sig")
    ok = df["ref_price"].notna().sum()
    print(f"合成数据 {len(df)} 行（含 {n_dirty} 条脏数据）→ {args.out}")
    print(f"有效参考价 {ok} 条；容量 {df['capacity_kva'].min():.0f}～{df['capacity_kva'].max():.0f} kVA；"
          f"参考价 {df['ref_price'].min():.1f}～{df['ref_price'].max():.1f} 万元")
    print(df.groupby("hv_kv")["ref_price"].agg(["count", "median"]).round(1).to_string())


if __name__ == "__main__":
    main()
