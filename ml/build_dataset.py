"""
第②步 建模数据集：designs.csv → 清洗、派生特征、价格归一到同一时点、输出特征清单。

用法：
  python build_dataset.py --input data/raw/designs.csv --out data/processed/dataset.csv
  python build_dataset.py --input data/synthetic/designs.csv --out data/processed/synthetic_dataset.csv
  python build_dataset.py ... --overrides data/raw/overrides.csv        # 并入销售实际成交价等手工列
  python build_dataset.py ... --prices data/material_prices.csv         # 用外部材料价目表做归一（可选）
  python build_dataset.py ... --ref-date 2025-10-01                     # 价格归一到哪个时点（默认取数据里最新日期）
输出：
  dataset.csv               一行一个设计：原始列 + 派生特征 + 归一后的目标 + 质量标记
  feature_manifest.json     特征分级清单：询价时可用的 / 设计后才有的（泄漏）/ 仅诊断用
  unit_prices_by_year.csv   数据集自带的材料单价按年统计（看价格漂移）

为什么要把价格归一：同一个设计，2010 年铜 4.2 万/吨、近年 7 万/吨，价格差一倍以上。
不归一的话，模型学到的是"哪一年"而不是"什么参数"。做法是：每行按自己 COST 表里的
材料单价算成本 → 用参考时点单价重算材料成本 → 价格按材料成本的同比例缩放。
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402

import schema as S  # noqa: E402

ROOT = os.path.dirname(os.path.abspath(__file__))

TEXT_COLS = ["project_code", "model", "tag", "site_name", "cooling", "vector_group", "core_grade", "hv_conductor",
             "lv_conductor", "hv_winding_type", "lv_winding_type", "tap_changer_spec", "radiator_type",
             "conservator_spec", "customer", "won", "notes"]
DATE_COLS = ["cost_date", "quote_date"]
VG = ("hv_connection", "hv_neutral_out", "lv_connection")   # 从联结组拆出来的三列


def voltage_class(hv_kv):
    """与估算表一致的分档：按系统最高电压 Um 12 / 40.5 / 72.5 / 126 / 252 kV 归到 10 / 35 / 66 / 110 / 220 级。"""
    hv = pd.to_numeric(hv_kv, errors="coerce")
    return pd.Series(np.select([hv <= 12, hv <= 40.5, hv <= 72.5, hv <= 126, hv <= 252], [10, 35, 66, 110, 220],
                               default=np.nan), index=hv.index)


def split_vector_group(vg):
    """'YNd11' → 高压 Y、中性点引出、低压 d。"""
    vg = vg.astype("object").map(lambda s: str(s).strip().upper() if pd.notna(s) else "")
    m = vg.str.extract(r"^([A-Z])N?([A-Z])?")
    return m[0], vg.str[:2].str.contains("N"), m[1]


def derive_features(df):
    """由原始列派生特征。predict.py 复用同一函数，保证训练 / 预测的特征口径一致。"""
    out = pd.DataFrame(index=df.index)
    num = lambda c: pd.to_numeric(df[c], errors="coerce") if c in df else pd.Series(np.nan, index=df.index)  # noqa: E731
    cap, hv, lv = num("capacity_kva"), num("hv_kv"), num("lv_kv")
    out["voltage_class"] = voltage_class(hv)
    out["log_capacity"] = np.log(cap.where(cap > 0))
    out["log_hv_kv"] = np.log(hv.where(hv > 0))
    out["log_lv_kv"] = np.log(lv.where(lv > 0))
    out["hv_lv_ratio"] = hv / lv
    imp = num("impedance_pct")
    out["log_impedance"] = np.log(imp.where(imp > 0))
    out["tap_range_pct"] = num("tap_steps").fillna(0) * num("tap_step_pct").fillna(0)
    out["has_tap_changer"] = (out["tap_range_pct"] > 0).astype(float)
    hc, neutral, lc = split_vector_group(df["vector_group"]) if "vector_group" in df else (None, None, None)
    out["hv_connection"], out["lv_connection"] = hc, lc
    out["hv_neutral_out"] = neutral.astype(float)
    cooling = df["cooling"].astype("object").map(lambda s: str(s).strip().upper() if pd.notna(s) else "") if "cooling" in df else ""
    out["has_fans"] = cooling.str.contains("AF").astype(float)          # ONAF / OFAF / ODAF → 有风扇
    load, nll, mva = num("load_loss_kw_guar"), num("no_load_loss_kw_guar"), cap / 1000
    out["total_loss_kw"] = load + nll
    out["loss_per_kva"] = out["total_loss_kw"] * 1000 / cap               # W/kVA
    out["load_loss_index"] = load / mva ** 0.8                            # 损耗严格程度：越大 → 要求越严 → 用料越多
    out["no_load_loss_index"] = nll / mva ** 0.75
    for c in ("phases", "freq_hz", "noise_db", "hv_li_kv", "hv_ac_kv", "lv_li_kv", "neutral_kv", "no_load_current_pct_guar"):
        out[c] = num(c)
    out["cooling"] = cooling
    return out


def derive_diagnostics(df):
    """设计结果类派生量：用来分析、校核，不作为报价预测输入。"""
    out = pd.DataFrame(index=df.index)
    cap = pd.to_numeric(df["capacity_kva"], errors="coerce")
    for k in ("core_kg", "cu_kg", "oil_kg", "total_kg"):
        if k in df:
            out[f"unit_{k}"] = pd.to_numeric(df[k], errors="coerce") / cap      # kg/kVA
    if "material_cost" in df:
        mc = pd.to_numeric(df["material_cost"], errors="coerce")

        def share(*keys):
            cols = [f"cost_{k}_amt" for k in keys if f"cost_{k}_amt" in df]
            total = df[cols].apply(pd.to_numeric, errors="coerce").sum(axis=1, min_count=1) if cols else np.nan
            return total / mc

        out["share_core_cost"], out["share_cu_cost"] = share("core"), share("cu_comb", "cu_ctc", "cu_wire")
        out["share_oltc_cost"], out["share_bushing_cost"] = share("oltc"), share("bushing")
    if "ref_price" in df:
        out["price_per_kva"] = pd.to_numeric(df["ref_price"], errors="coerce") * 1e4 / cap        # 元/kVA
        out["markup_ratio"] = pd.to_numeric(df["ref_price"], errors="coerce") / pd.to_numeric(df["material_cost"], errors="coerce")
    return out


def load_raw(path, overrides_path=None):
    df = pd.read_csv(path, encoding="utf-8-sig", dtype={"project_code": "object", "model": "object", "vector_group": "object",
                                                         "cooling": "object", "core_grade": "object"})
    if overrides_path:
        ovr = pd.read_csv(overrides_path, encoding="utf-8-sig", dtype={"project_code": "object"})
        if "project_code" not in ovr:
            sys.exit("overrides.csv 必须有 project_code 列")
        for c in [c for c in ovr.columns if c != "project_code"]:
            mapped = df["project_code"].map(ovr.set_index("project_code")[c])
            if c in df:
                df[c] = df[c].where(mapped.isna(), mapped)       # 手工列优先
            else:
                df[c] = mapped
        print(f"并入手工列 {len(ovr)} 行：{[c for c in ovr.columns if c != 'project_code']}")
    for c in df.columns:
        if c in DATE_COLS:
            df[c] = pd.to_datetime(df[c], errors="coerce")
        elif c in TEXT_COLS or c.endswith("_spec") or c in ("source_file", "extract_status", "file_path"):
            df[c] = df[c].astype("object").map(lambda s: s.strip() if isinstance(s, str) else (None if pd.isna(s) else s))
        else:
            df[c] = pd.to_numeric(df[c], errors="coerce")
    return df


def flag_quality(df):
    """质量标记。有问题的行保留在数据集里，但训练时默认只用 is_valid 且非重复的行。"""
    cap, hv, lv = df["capacity_kva"], df["hv_kv"], df["lv_kv"]
    core_cols = [c for c in S.REQUIRED_SPEC + ["impedance_pct", "ref_price", "material_cost"] if c in df]
    # 同一产品代号多个文件（改型 / 改版）：保留成本日期最新、缺项最少的那个
    order = df.assign(_missing=df[core_cols].isna().sum(axis=1)).sort_values(
        ["project_code", "cost_date", "_missing"], ascending=[True, False, True], na_position="last")
    dup = order.duplicated("project_code", keep="first").reindex(df.index).fillna(False).astype(bool)
    ok_params = (cap > 0) & (hv > 0) & (lv > 0) & (lv < hv) & (cap.between(30, 1_000_000)) & (hv <= 1000)
    ok_target = df["ref_price"] > 0 if "ref_price" in df else pd.Series(False, index=df.index)
    return pd.concat([df, pd.DataFrame({"ok_params": ok_params, "ok_target": ok_target, "is_valid": ok_params & ok_target,
                                        "is_duplicate": dup & df["project_code"].notna()}, index=df.index)], axis=1)


def normalize_prices(df, ref_date, prices=None):
    """各行按自己 COST 单价的成本 → 参考时点单价的成本；价格按材料成本同比例缩放。
    主料（铜 / 硅钢片 / 油 / 钢板 / 绝缘件）用单价指数换算；组件（开关、套管…）默认不随时间变，
    除非价目表里有 material = 'components' 这一行。"""
    new = {"cost_year": df["cost_date"].dt.year}
    window = df["cost_date"].notna() & (df["cost_date"] >= ref_date - pd.Timedelta(days=365)) & (df["cost_date"] <= ref_date)
    ref_series = pd.Series(ref_date, index=df.index)
    bulk_norm, raw_bulk = pd.Series(0.0, index=df.index), pd.Series(0.0, index=df.index)
    comp_cols = []
    for c in [c for c in df.columns if c.startswith("cost_") and c.endswith("_amt")]:
        k = c[len("cost_"):-len("_amt")]
        if k not in S.BULK_MATERIALS or f"cost_{k}_price" not in df:
            comp_cols.append(c)
            continue
        own = df[f"cost_{k}_price"]
        if prices is not None and (prices["material"] == k).any():
            p_row, p_ref = price_at(prices, k, df["cost_date"]), price_at(prices, k, ref_series)
        else:                                                           # 没有价目表：用数据集自带的单价
            p_row = own
            near = own[window]
            p_ref = near.median() if near.notna().any() else own.median()
        ratio = (p_ref / p_row.fillna(own.median())).replace([np.inf, -np.inf], np.nan).fillna(1.0)
        new[f"idx_{k}"] = ratio                                          # 价格指数：该行时点 → 参考时点
        bulk_norm += df[c].fillna(0) * ratio
        raw_bulk += df[c].fillna(0)
    comp_ratio = pd.Series(1.0, index=df.index)
    if prices is not None and (prices["material"] == "components").any():
        comp_ratio = (price_at(prices, "components", ref_series) / price_at(prices, "components", df["cost_date"]))
        comp_ratio = comp_ratio.replace([np.inf, -np.inf], np.nan).fillna(1.0)
    comp_total = df[comp_cols].apply(pd.to_numeric, errors="coerce").fillna(0).sum(axis=1) if comp_cols else 0.0
    raw_items = raw_bulk + comp_total
    mc = df["material_cost"].where(df["material_cost"] > 0, raw_items)       # 没有小计的行用明细之和
    new["material_cost"] = mc
    new["unmapped_cost_share"] = 1 - raw_items / mc.where(mc > 0)           # COST 表里没被识别到的材料占比
    new["material_cost_norm"] = bulk_norm + comp_total * comp_ratio
    scale = (new["material_cost_norm"] / mc.where(mc > 0)).replace([np.inf, -np.inf], np.nan)
    for src, dst in (("ref_price", "ref_price_norm"), ("quote_price", "quote_price_norm"), ("total_cost", "total_cost_norm")):
        if src in df:
            new[dst] = df[src] * scale
    new["price_inflation"] = scale.clip(0.05, 20)
    return pd.concat([df, pd.DataFrame(new, index=df.index)], axis=1)


def price_at(prices, material, dates):
    """按日期线性插值取材料价（万元/吨）；表外日期取最近端点，没有日期的行取表内均价。"""
    s = prices[prices["material"] == material].sort_values("date")
    x = s["date"].map(pd.Timestamp.toordinal).to_numpy(dtype=float)
    y = s["price"].to_numpy(dtype=float)
    t = pd.to_datetime(dates).map(lambda d: d.toordinal() if pd.notna(d) else np.nan).to_numpy(dtype=float)
    no_date = np.isnan(t)
    out = np.interp(np.where(no_date, x.mean(), t), x, y)
    return pd.Series(np.where(no_date, y.mean(), out), index=dates.index)


# 特征分级：quote = 询价时就能填出来；design = 设计完成后的结果（预测价格时是泄漏）；diagnostic = 仅分析用
FEATURE_TIERS = {
    "quote": {
        "numeric": ["capacity_kva", "log_capacity", "hv_kv", "lv_kv", "log_hv_kv", "log_lv_kv", "hv_lv_ratio", "voltage_class",
                    "impedance_pct", "log_impedance", "tap_range_pct", "has_tap_changer", "load_loss_kw_guar",
                    "no_load_loss_kw_guar", "no_load_current_pct_guar", "noise_db", "total_loss_kw", "loss_per_kva",
                    "load_loss_index", "no_load_loss_index", "hv_li_kv", "hv_ac_kv", "lv_li_kv", "neutral_kv", "freq_hz",
                    "phases", "has_fans", "hv_neutral_out"],
        "categorical": ["hv_connection", "lv_connection", "cooling"],
    },
    "design": {"numeric": [f.name for f in S.JSD_FIELDS if f.group == "design" and f.kind == "num"],
               "categorical": ["core_grade", "hv_conductor", "lv_conductor", "hv_winding_type", "lv_winding_type"]},
    "qty_targets": [f.name for f in S.JSD_FIELDS if f.group == "qty"],
    "diagnostic": ["price_per_kva", "markup_ratio", "unmapped_cost_share", "price_inflation", "cost_year"],
}


def main():
    ap = argparse.ArgumentParser(description="构建建模数据集")
    ap.add_argument("--input", default=os.path.join(ROOT, "data", "raw", "designs.csv"))
    ap.add_argument("--out", default=os.path.join(ROOT, "data", "processed", "dataset.csv"))
    ap.add_argument("--overrides", default=None, help="手工补充列 CSV（需含 project_code）")
    ap.add_argument("--prices", default=None, help="材料价目表 CSV：date,material,price（万元/吨）")
    ap.add_argument("--ref-date", default="auto", help="价格归一的参考时点，默认取数据里最新的成本日期")
    ap.add_argument("--allow-mixed", action="store_true", help="允许真实数据和合成数据混在一起（默认拒绝）")
    args = ap.parse_args()

    df = load_raw(args.input, args.overrides)
    if "source_file" in df:
        synthetic = df["source_file"].astype(str).str.startswith("synthetic")
        if synthetic.any() and not synthetic.all() and not args.allow_mixed:
            sys.exit("输入里同时有真实数据和合成数据；请在 --input 里只放一种，或确认后加 --allow-mixed")

    prices = None
    if args.prices:
        prices = pd.read_csv(args.prices, encoding="utf-8-sig")
        prices["date"] = pd.to_datetime(prices["date"])
        missing = [k for k in S.BULK_MATERIALS if f"cost_{k}_amt" in df and not (prices["material"] == k).any()]
        if missing:
            print(f"提示：价目表里没有 {missing}，这些材料改用数据集自带的单价做归一")
    if args.ref_date == "auto":
        if not df["cost_date"].notna().any() and not df.get("quote_date", pd.Series(dtype=object)).notna().any():
            sys.exit("数据里没有 cost_date / quote_date，无法做价格归一；请补日期或用 --ref-date 指定")
        ref_date = df["cost_date"].fillna(df.get("quote_date")).max()
    else:
        ref_date = pd.Timestamp(args.ref_date)
    if "quote_date" in df:
        df["cost_date"] = df["cost_date"].fillna(df["quote_date"])

    feats = derive_features(df)
    df = pd.concat([df, feats, derive_diagnostics(df)], axis=1)
    df = flag_quality(df.copy())          # copy 顺带消除前面 concat 造成的列碎片
    df = normalize_prices(df, ref_date, prices)

    # 材料单价按年统计——看自己数据里的价格漂移
    price_cols = [c for c in df.columns if c.startswith("cost_") and c.endswith("_price")]
    by_year = df.dropna(subset=["cost_date"]).groupby("cost_year")[price_cols].median().round(3)

    out = os.path.abspath(args.out)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    df.to_csv(out, index=False, encoding="utf-8-sig")
    by_year.to_csv(os.path.splitext(out)[0] + "_unit_prices_by_year.csv", encoding="utf-8-sig")

    diag = [c for t in FEATURE_TIERS["diagnostic"] for c in [t] if c in df]
    manifest = {
        "target_default": "ref_price_norm" if "ref_price_norm" in df else "ref_price",
        "targets": [c for c in ("ref_price", "ref_price_norm", "quote_price", "quote_price_norm", "material_cost",
                                "material_cost_norm", "total_cost", "total_cost_norm") if c in df],
        "group_col": "voltage_class",
        "ref_date": ref_date.date().isoformat(),
        "n_rows": int(len(df)),
        "n_valid": int((df["is_valid"] & ~df["is_duplicate"]).sum()),
        "tiers": {
            "quote": {k: [c for c in v if c in df] for k, v in FEATURE_TIERS["quote"].items()},
            "design": {k: [c for c in v if c in df] for k, v in FEATURE_TIERS["design"].items()},
            "qty_targets": [c for c in FEATURE_TIERS["qty_targets"] if c in df],
            "diagnostic": diag,
        },
        "price_index_cols": [c for c in df if c.startswith("idx_")],
    }
    with open(os.path.splitext(out)[0] + "_feature_manifest.json", "w", encoding="utf-8") as fh:
        json.dump(manifest, fh, ensure_ascii=False, indent=2)

    valid = df["is_valid"] & ~df["is_duplicate"]
    print(f"\n数据集 {len(df)} 行 × {len(df.columns)} 列 → {out}")
    print(f"有效行 {int(valid.sum())}（参数无效 {int((~df['ok_params']).sum())}，无价格 {int((~df['ok_target']).sum())}，"
          f"重复 {int(df['is_duplicate'].sum())}）｜价格归一到 {ref_date.date()}")
    if "price_inflation" in df:
        r = df.loc[valid, "price_inflation"]
        print(f"归一系数（该行时点 → 参考时点）：中位 {r.median():.2f}，范围 {r.min():.2f}～{r.max():.2f}")
    if "unmapped_cost_share" in df:
        u = df.loc[valid, "unmapped_cost_share"].abs()
        print(f"COST 表未识别材料占比：中位 {u.median():.1%}，最大 {u.max():.1%}" + ("  ← 偏大时请补充 schema.COST_NAME_KEYS" if u.max() > 0.05 else ""))
    miss = df[[c for k in ("quote", "design") for c in FEATURE_TIERS[k]["numeric"] + FEATURE_TIERS[k]["categorical"] if c in df]].isna().mean()
    print("缺失率 > 20% 的特征：", miss[miss > 0.2].round(2).to_dict() or "无")


if __name__ == "__main__":
    main()
