# -*- coding: utf-8 -*-
"""模板计算链的纯 Python 版，与 blocks.py 的 Excel 公式逐项对应。

evaluate(t, T, u) ：t 是模板声明，T 是 catalog.read_tables 的查表数据，u 是用户改过的值
（输入项 / 三联格的覆盖值；另支持 "price:物料名"、"cat:型号"、"model:部件k"、"qty:部件k" 四种前缀，
改价格表、组件库参数、部件型号和数量）。
返回字典的 key 与模板页登记的 key 同名，check_templates.py 拿它和 LibreOffice 重算结果逐格比对。
"""
import math

from .spec import CATALOG, PRICES

MAT_LOSS = {"fe": 0.05, "cuH": 0.02, "cuL": 0.02, "cuT": 0.02, "leads": 0.02, "bar": 0.02, "ins": 0.25,
            "oil": 0.10, "steel": 0.05}
CONDUCTOR_PRICE = {"纸包扁线": "纸包扁线", "换位导线": "换位导线", "组合导线": "组合导线"}


def xround(x, n=0):
    """Excel ROUND：四舍五入（远离零）。"""
    k = 10 ** n
    return math.floor(abs(x) * k + 0.5) / k * (1 if x >= 0 else -1)


def match_le(x, xs):
    """Excel MATCH(x, xs, 1)：升序列里最后一个 ≤ x 的位置（1 起）；比首项还小按 Excel 的 IFERROR 取 1。"""
    pos = 1
    for i, v in enumerate(xs):
        if v <= x:
            pos = i + 1
        else:
            break
    return pos


def interp(x, xs, ys):
    p = min(match_le(x, xs), len(xs) - 1)
    return ys[p - 1] + (x - xs[p - 1]) * (ys[p] - ys[p - 1]) / (xs[p] - xs[p - 1])


def _num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None


def evaluate(t, T, u=None):
    u = u or {}
    p = t.p
    v = {}

    def g(k):
        return u.get(k, p.get(k))

    def tri(k, auto):
        """三联格：有覆盖值用覆盖值，否则用自动值。"""
        o = u.get(k, t.over.get(k))
        val = auto if o is None or o == "" else o
        v[k] = val
        return val

    core5, tv = t.core == "5柱", t.tap == "tv"
    S, UH, UL, freq = g("S"), g("UH"), g("UL"), g("freq")
    S_ref, tap_mode, tap_rng = g("S_ref"), g("tap_mode"), g("tap_rng")

    # ---------------------------------------------------------------- 铁心
    D = tri("D", xround(g("Kd") * S ** 0.25 / 10, 0) * 10)
    xs = [r[0] for r in T["core"]]
    kstack, k_step = g("kstack"), g("k_step")
    out = D < xs[0] or D > xs[-1]
    Ac = tri("Ac", (k_step * math.pi / 4 * (D / 10) ** 2 if out else interp(D, xs, [r[5] for r in T["core"]])) * kstack)
    if core5:
        ay5 = interp(D, xs, [r[7] for r in T["core"]])
        Ay = tri("Ay", 0.537 * Ac if ay5 <= 0 else ay5 * kstack)
        As = g("r_side") * Ay
        Hy = D / 2 + g("h_y")
        corner = 0.0
    else:
        cw = k_step * math.pi / 4 * (D / 10) ** 2 * g("k_corner_small") if out else interp(D, xs, [r[8] for r in T["core"]])
        corner = tri("corner", cw * kstack)
    Hw = tri("Hw", D + g("h_w"))

    # ---------------------------------------------------------------- 绝缘半径链
    k_build = (S / S_ref) ** g("k_exp_build")
    R0 = D / 2
    R1 = R0 + g("c_in")
    R2 = R1 + g("a_LV") * k_build
    R3 = R2 + g("duct")
    R4 = R3 + g("a_HV") * k_build
    if tv:
        R5 = R4 + g("gap_ht") * k_build
        R6 = R5 + g("a_TV") * k_build
        R_out = R6
    else:
        R_out = R4
    M0 = tri("M0", 2 * R_out + g("gap_ph"))
    if core5:
        M0b = tri("M0b", R_out + g("c_side") * k_build)
    r_LV, r_duct, r_HV = (R1 + R2) / 2, (R2 + R3) / 2, (R3 + R4) / 2

    # ---------------------------------------------------------------- 线圈
    et = g("k_et") * freq * g("Bm") * Ac / 1e4
    Uph_H = UH * 1000 / (math.sqrt(3) if g("connH")[:1] in ("Y", "y") else 1)
    Iph_H = S * 1000 / (3 * Uph_H)
    N_H = xround(Uph_H / et, 0)
    A_H = Iph_H / g("J_H")
    L_H = math.pi * (R3 + R4) / 1000
    Wr_H = 3 * N_H * L_H * A_H * g("rho_cu") / 1000
    Wb_H = Wr_H * (1 + g("k_tap_in") * tap_rng / 100) if not tv else Wr_H
    W_H = Wb_H * g("kp_H")
    Uph_L = UL * 1000 / (math.sqrt(3) if g("connL")[:1] in ("Y", "y") else 1)
    Iph_L = S * 1000 / (3 * Uph_L)
    N_L = xround(Uph_L / et, 0)
    A_L = Iph_L / g("J_L")
    L_L = math.pi * (R1 + R2) / 1000
    Wb_L = 3 * N_L * L_L * A_L * g("rho_cu") / 1000
    W_L = Wb_L * g("kp_L")
    if tv:
        N_T = math.floor(N_H * tap_rng / 100)
        Iph_T = Iph_H / (1 - tap_rng / 100)
        A_T = Iph_T / g("J_T")
        L_T = math.pi * (R5 + R6) / 1000
        Wb_T = 3 * N_T * L_T * A_T * g("rho_cu") / 1000
        W_T = Wb_T * g("kp_T")
    else:
        N_T = Iph_T = A_T = L_T = Wb_T = W_T = 0.0
    W_Tx = W_T + g("cu_extra") if tv else 0.0       # 调压线圈 + 屏蔽线等其它导线（物料行用）
    W_cu = W_H + W_L + W_Tx

    if core5:
        W_core = g("k5") * g("rho_fe") * (3 * Ac * (Hw + 2 * Hy) + Ay * (2 * M0 + 4 * M0b) + 2 * As * Hw) / 1e4
    else:
        W_core = g("rho_fe") * Ac * (3 * Hw + 4 * M0) / 1e4 + corner
    W_fe = W_core + g("fe_extra")
    W_active = (W_fe + W_cu) * g("k_active")

    # ---------------------------------------------------------------- 油箱 / 油
    k_clear = max(1, (S / S_ref) ** g("k_exp_clear"))
    tL = tri("tL", (g("L_e1") + g("L_e2")) * k_clear + (g("L_oltc") if tap_mode == "有载" else 0) + 2 * M0
             + (2 * M0b if core5 else 0))
    tW = tri("tW", 2 * R_out + g("c_W") * k_clear)
    tH = tri("tH", (g("c_bot") + g("c_top")) * k_clear + Hw + 2 * (D / 2 + g("h_y")))
    V = tL * tW * tH / 1e6 * g("k_vol")
    V_oil = V * g("fill_oil")
    Ashell = 2 * (tL + tW) * tH / 1e6 + 2 * tL * tW / 1e6
    qeff = g("q_tank") * (S / S_ref) ** g("q_tank_exp")
    Wtank = tri("Wtank", qeff * Ashell)
    Wtank_up = Wtank * g("r_up")
    Wtank_lo = Wtank - Wtank_up
    W_disp = W_fe / g("disp_fe") + W_cu / g("disp_cu")
    oil_tank = max(0, V_oil - W_disp)
    W_leads = tri("W_leads", g("leads_t") * 1000 * (S / S_ref) ** g("k_exp_leads"))
    W_bar = tri("W_bar", g("bar_t") * 1000 * (S / S_ref) ** g("k_exp_leads"))

    # ---------------------------------------------------------------- 损耗 / 阻抗 / 散热
    bs = [r[0] for r in T["loss"]]
    Beff = min(max(g("Bm"), bs[0]), bs[-1])
    gi = T["grades"].index(g("grade")) if g("grade") in T["grades"] else 0
    p_ = min(match_le(Beff, bs), len(bs) - 1)
    lo, hi = T["loss"][p_ - 1][1][gi], T["loss"][p_][1][gi]
    ps = tri("ps", lo + (Beff - bs[p_ - 1]) * (hi - lo) / (bs[p_] - bs[p_ - 1]))
    P0 = W_core * ps * g("k_joint")
    J_H, J_L = g("J_H"), g("J_L")
    P_I2R = g("c_pk") * (J_H ** 2 * Wr_H + J_L ** 2 * Wb_L + (g("J_T") ** 2 * Wb_T * g("tv_in") if tv else 0))
    lam = (g("a_LV") + g("duct") + g("a_HV")) * k_build / 10
    H_w = Hw * g("c_hw") / 10
    rho_r = 1 - lam / (math.pi * H_w)
    sumD = ((g("a_LV") * k_build * r_LV + g("a_HV") * k_build * r_HV) / 3 + g("duct") * r_duct) / 100
    UX = tri("UX", g("ux_c") * (freq / 50) * Iph_L * N_L * sumD * rho_r / (H_w * et * 1e4) * g("k_ux"))
    Pk = P_I2R * (1 + g("k_lead") + g("k_eddy")) + g("k_stray") * S * UX
    UR = P_I2R * (1 + g("k_lead") + g("k_eddy")) / (S * 1000) * 100
    uk_calc = math.sqrt(UX ** 2 + UR ** 2)

    rad = next((r for r in T["rad"] if r[0] == g("rad_pick")), None)
    radSs, radSf = (_num(rad[3]) or 0, _num(rad[4]) or 0) if rad else (0, 0)      # 选型面积：查不到给 0
    radw, radoil = (_num(rad[5]), _num(rad[6])) if rad else (None, None)           # 部件行：查不到 = 待补
    cooling = g("cooling")
    area = radSf if (t.area_mode == "sf" or cooling != "ONAN") else (radSs if radSs > 0 else radSf)
    Stank = g("k_wall") * 2 * (tL + tW) * (tH - 100) / 1e6 + g("k_top") * tL * tW / 1e6
    nrad = tri("nrad", 1 if area <= 0 else max(1, math.ceil(((P0 + g("k_temp") * Pk) / g("q_s") - Stank) / area)))
    if t.temp:
        qT = (P0 + Pk) * g("loss_max_ratio") / (nrad * radSf)
        tau_oil = 0.161 * qT ** 0.8
    else:
        qT = tau_oil = 0.0

    # ---------------------------------------------------------------- 部件清单
    prices = {name: price for (name, _, price, _, _) in PRICES}
    prices.update({k[6:]: val for k, val in u.items() if k.startswith("price:")})
    cat = {}
    for (_, model, _, _, w, oil, price, _, _) in CATALOG:
        if w == "link":
            spec = next(c for c in T["cons"] if f"φ{c[0]}" == model)
            w, oil = spec[1], spec[2]
        cat[model] = (w, oil, price)
    cat.update({k[4:]: val for k, val in u.items() if k.startswith("cat:")})
    connH, I2 = g("connH"), g("I_2bush")
    rules = {
        "oltc": 1 if tap_mode == "有载" else 0,
        "detc": 1 if tap_mode == "无励磁" else 0,
        "yn": 1 if connH[:2] == "YN" else 0,
        "lv_bush": 6 if S / (math.sqrt(3) * UL) > I2 else 3,
        "nrad": nrad,
        "valves2": 2 * nrad,
        "fan": 0 if cooling == "ONAN" else g("fan_per_rad") * nrad,
        "fbox": 0 if cooling == "ONAN" else 1,
        "prv": 2 if S >= 31500 else 1,
    }
    w_in = w_det = oil_comp = cost_comp = 0.0
    miss_w = miss_p = 0
    for c in t.comps:
        k = c["k"]
        qty = c["qty"] if isinstance(c["qty"], (int, float)) else rules[c["qty"]]
        if "qty__" + k in u:                      # 部件数量被手改
            qty = u["qty__" + k]
        v["qty__" + k] = qty
        mdl = u.get("model__" + k, c["model"])    # 部件换了型号
        if c.get("src") == "rad":
            w, oil = radw, radoil
            price = w / 1000 * prices["散热器"] if w and _num(prices.get("散热器")) is not None else None
        else:
            w, oil, price = cat.get(mdl, (None, None, None))
        if c.get("src") == "cons":
            w = None if w is None else w * g("conserv_kit")
            oil = None if oil is None else oil * g("conserv_factor")
        w, oil, price = _num(w), _num(oil), _num(price)
        vw = None if (w is None or not qty) else qty * w
        vo = None if (oil is None or not qty) else qty * oil
        vc = None if (price is None or not qty) else qty * price
        if qty:
            miss_w += w is None
            miss_p += price is None
        if vw is not None:
            if c.get("in_tank", True):
                w_in += vw
            else:
                w_det += vw
        oil_comp += vo or 0
        cost_comp += vc or 0
        v["w__" + k], v["oil__" + k], v["cost__" + k] = vw, vo, vc
    W_rad, oil_rad = v.get("w__rad") or 0, v.get("oil__rad") or 0
    oil_cons = v.get("oil__cons")
    cons_suggest = g("k_conserv") * (oil_tank + oil_rad)
    W_cons = v.get("w__cons")
    bush_in = g("bushing_w") if g("bush_in_tank") else 0.0
    W_comp_det = w_det + (g("bushing_w") if not g("bush_in_tank") else 0.0)
    W_comp_all = w_in + w_det + g("bushing_w")
    miss_comp = miss_w + miss_p

    # ---------------------------------------------------------------- 重量汇总
    W_tankass = Wtank + g("shield") + g("misc_w") + bush_in + w_in
    oil_sum = oil_tank + oil_comp + g("oil_riser") + g("oil_body") + g("oil_misc")
    if t.oil_round:
        W_oil = math.ceil(oil_sum / t.oil_round) * t.oil_round if t.oil_ceil else xround(oil_sum / t.oil_round) * t.oil_round
    else:
        W_oil = oil_sum
    W_total = W_active + W_tankass + W_oil + g("extra_w")
    W_total_all = W_total + W_comp_det
    W_transport = W_active + Wtank_up + (v.get("w__riser") or 0) + g("misc_w") if tv else 0.0

    # ---------------------------------------------------------------- 物料清单
    def cond_name(ck):
        return CONDUCTOR_PRICE.get(g(ck), "纸包扁线")

    ins_fix = _num(g("ins_fixed"))
    ins_lf = _num(g("ins_loss_fixed"))
    net = {"fe": (W_fe + g("shield")) / 1000, "cuH": W_H / 1000, "cuL": W_L / 1000, "leads": W_leads / 1000,
           "bar": W_bar / 1000, "ins": ins_fix if ins_fix is not None else g("k_ins") * (W_core + W_cu) / 1000,
           "oil": W_oil / 1000, "steel": max(0, (Wtank - g("k_active") * g("shield")) * g("k_plate")) / 1000}
    if tv:
        net["cuT"] = W_Tx / 1000
    price_of = {"fe": "硅钢片", "cuH": cond_name("c_H"), "cuL": cond_name("c_L"), "cuT": "纸包扁线", "leads": "引线铜",
                "bar": "铜排", "ins": "绝缘纸板", "oil": "变压器油", "steel": "钢材"}
    price_of["insf"] = "绝缘成型件"
    if p.get("insf_qty") is not None:
        net["insf"] = p["insf_qty"]
    MAT_LOSS["insf"] = 0.0
    cost_mat, miss_mat = 0.0, 0
    for mk, nv in net.items():
        loss_q = ins_lf if (mk == "ins" and ins_lf is not None) else nv * MAT_LOSS[mk]
        act = nv + loss_q
        pr = _num(prices.get(price_of[mk]))
        v["m__" + mk], v["a__" + mk] = nv, act
        v["c__" + mk] = None if pr is None else act * pr
        if pr is None:
            miss_mat += 1
        else:
            cost_mat += act * pr
    m_fe, m_steel, m_ins, m_oil = net["fe"], net["steel"], net["ins"], net["oil"]
    m_cu = net["cuH"] + net["cuL"] + net.get("cuT", 0)
    cost_total = cost_mat + cost_comp

    v.update(dict(
        S=S, k_build=k_build, R0=R0, R1=R1, R2=R2, R3=R3, R4=R4, R_out=R_out, M0=M0, r_LV=r_LV, r_duct=r_duct,
        r_HV=r_HV, et=et, Uph_H=Uph_H, Iph_H=Iph_H, N_H=N_H, A_H=A_H, L_H=L_H, Wr_H=Wr_H, Wb_H=Wb_H, W_H=W_H,
        Uph_L=Uph_L, Iph_L=Iph_L, N_L=N_L, A_L=A_L, L_L=L_L, Wb_L=Wb_L, W_L=W_L,
        N_T=N_T, Iph_T=Iph_T, A_T=A_T, L_T=L_T, Wb_T=Wb_T, W_T=W_T, W_cu=W_cu, W_core=W_core, W_fe=W_fe,
        W_active=W_active, k_clear=k_clear, tL=tL, tW=tW, tH=tH, V=V, V_oil=V_oil, Ashell=Ashell, qeff=qeff,
        Wtank=Wtank, Wtank_up=Wtank_up, Wtank_lo=Wtank_lo, W_disp=W_disp, oil_tank=oil_tank, oil_rad=oil_rad,
        oil_cons=oil_cons, oil_comp=oil_comp, cons_suggest=cons_suggest, W_leads=W_leads, W_bar=W_bar, Beff=Beff, ps=ps, P0=P0, P_I2R=P_I2R,
        Pk=Pk, lam=lam, H_w=H_w, rho_r=rho_r, sumD=sumD, UX=UX, UR=UR, uk_calc=uk_calc, Stank=Stank,
        radSs=radSs, radSf=radSf, radw=radw, radoil=radoil, area=area, nrad=nrad, qT=qT, tau_oil=tau_oil,
        W_rad=W_rad, W_cons=W_cons, W_comp_in=w_in, W_comp_det=W_comp_det, W_comp_all=W_comp_all,
        W_tankass=W_tankass, W_oil=W_oil, W_total=W_total, W_total_t=W_total / 1000, W_total_all=W_total_all,
        W_transport=W_transport, m_fe=m_fe, m_cu=m_cu, m_steel=m_steel, m_ins=m_ins, m_oil=m_oil,
        cost_mat=cost_mat, cost_comp=cost_comp, cost_total=cost_total, miss_comp=miss_comp, miss_mat=miss_mat,
        miss_comp_w=miss_w, miss_comp_p=miss_p, miss_total=miss_w + miss_p + miss_mat,
    ))
    if core5:
        v.update(dict(Ay=Ay, As=As, Hy=Hy, M0b=M0b))
    else:
        v["corner"] = corner
    if tv:
        v.update(dict(R5=R5, R6=R6))
    if t.temp:
        v["tau_top"] = 1.2 * tau_oil + 6
    v["d_p0"] = None if _num(g("p0_g")) is None else P0 / 1000 - g("p0_g")
    v["d_pk"] = None if _num(g("pk_g")) is None else Pk / 1000 - g("pk_g")
    v["d_uk"] = None if _num(g("uk")) is None else UX - g("uk")
    return v
