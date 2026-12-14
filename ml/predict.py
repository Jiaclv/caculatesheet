"""
第⑤步 预测：给定询价参数 → 预测价格 + 区间。读取 train_price.py 保存的模型包。

用法一（单个产品，命令行给参数）：
  python predict.py --capacity 20000 --hv 110 --lv 10.5 --uk 10.5 --load-loss 90 --no-load-loss 22 --vector-group YNd11
  python predict.py --capacity 10000 --hv 35 --lv 10.5 --uk 7.5 --load-loss 43.2 --no-load-loss 6 --vector-group YNd11 --cooling ONAN
用法二（批量，CSV 每行一个产品，列名 = schema 里的字段名）：
  python predict.py --csv inquiries.csv --out quotes.csv
其它选项：
  --model data/models/price_model.pkl   指定模型包（默认读交叉验证里 MAPE 最低的那个）
  --ref-date 2025-10-01                 模型目标对应的时点（只是写在结果里提醒：预测值是该时点的价格）

没填的参数（如噪声、冲击电压）按训练集中位数补，结果里会列出哪些是补的。
区间来自交叉验证里 预测/实际 比值的 5%～95% 分位：真实值 ≈ 预测值 / 比值，所以
下限 = 预测 / 比值95%，上限 = 预测 / 比值5%。
"""
import argparse
import os
import pickle
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402

import build_dataset as B  # noqa: E402
import train_price as T  # noqa: E402
from schema import JSD_FIELDS  # noqa: E402

ROOT = os.path.dirname(os.path.abspath(__file__))
SPEC_NUM = [f.name for f in JSD_FIELDS if f.group == "spec" and f.kind == "num"]
SPEC_TXT = [f.name for f in JSD_FIELDS if f.group == "spec" and f.kind in ("text", "join")]


def load_bundle(path):
    with open(path, "rb") as fh:
        return pickle.load(fh)


def predict_df(bundle, df):
    """df：每行一个产品，列 = 询价参数。返回 df + 预测列。"""
    pre = T.Preprocessor.from_dict(bundle["pre"])
    feats = B.derive_features(df)                                   # 重新派生，保证与训练时同一口径（输入自带的派生列被覆盖）
    full = pd.concat([df.drop(columns=[c for c in feats.columns if c in df.columns]), feats], axis=1)
    full = full.loc[:, ~full.columns.duplicated()]
    missing_cols = [c for c in pre.numeric + pre.categorical if c not in full]
    if missing_cols:
        sys.exit(f"模型需要这些列但输入里没有，也无法派生：{missing_cols}")
    X = pre.transform(full)
    est = bundle["estimator"]
    cls = pd.to_numeric(full.get(bundle["group_col"], pd.Series(np.nan, index=df.index)), errors="coerce").astype(object)
    cap = pd.to_numeric(full["capacity_kva"], errors="coerce").to_numpy(float)
    if bundle["model"] == "unit_median":
        logp = est.predict(cap, cls.to_numpy())
    else:
        logp = est.predict(X)
    pred = np.exp(logp) if bundle["log_target"] else logp
    q05, q50, q95 = bundle["residual_ratio_q05_50_95"]
    out = df.copy()
    out["predict_price"] = pred
    out["predict_low"] = pred / q95          # 真实值 ≈ 预测 / 比值
    out["predict_high"] = pred / q05
    out["imputed"] = [",".join(c for c in pre.numeric if c in df and pd.isna(row.get(c))) for _, row in df.iterrows()]
    out["out_of_range"] = [",".join(f"{c}={_fmt(full[c].iloc[i])}（训练集 {_rng(pre, c)}）" for c in cols)
                           for i, cols in enumerate(pre.out_of_range(full))]
    out["cv_mape"] = bundle["cv_metrics"]["MAPE"]
    return out


def _fmt(v):
    return f"{v:.4g}" if isinstance(v, (int, float, np.floating)) and not pd.isna(v) else str(v)


def _rng(pre, c):
    j = pre.numeric.index(c)
    return f"{pre.lo[j]:.4g}～{pre.hi[j]:.4g}"


def main():
    ap = argparse.ArgumentParser(description="询价参数 → 价格预测", formatter_class=argparse.ArgumentDefaultsHelpFormatter)
    ap.add_argument("--model", default=os.path.join(ROOT, "data", "models", "price_model.pkl"))
    ap.add_argument("--csv", default=None, help="批量：每行一个产品的 CSV（列名 = 字段名）")
    ap.add_argument("--out", default=None, help="批量结果输出 CSV")
    ap.add_argument("--ref-date", default=None, help="模型目标对应的时点（仅用于标注）")
    ap.add_argument("--capacity", type=float, help="额定容量 kVA")
    ap.add_argument("--hv", type=float, help="高压电压 kV")
    ap.add_argument("--lv", type=float, help="低压电压 kV")
    ap.add_argument("--uk", type=float, help="短路阻抗 %%")
    ap.add_argument("--load-loss", type=float, help="负载损耗保证值 kW")
    ap.add_argument("--no-load-loss", type=float, help="空载损耗保证值 kW")
    ap.add_argument("--no-load-current", type=float, help="空载电流 %%")
    ap.add_argument("--tap-steps", type=float, default=3, help="调压级数（每向）；无励磁常用 3，有载常用 8")
    ap.add_argument("--tap-step-pct", type=float, default=2.5, help="每级调压 %%；无励磁常用 2.5，有载常用 1.25")
    ap.add_argument("--vector-group", default="YNd11", help="联结组，如 YNd11 / Dyn11")
    ap.add_argument("--cooling", default="ONAN", help="冷却方式")
    ap.add_argument("--noise", type=float, help="噪声 dB")
    ap.add_argument("--neutral", type=float, help="中性点电压 kV（中性点引出时，通常等于高压电压）")
    for a in ("phases", "freq", "hv-li", "lv-li", "hv-ac"):
        ap.add_argument(f"--{a}", type=float, help={"phases": "相数", "freq": "频率 Hz", "hv-li": "高压雷电冲击 kV",
                                                   "lv-li": "低压雷电冲击 kV", "hv-ac": "高压工频耐受 kV"}[a])
    args = ap.parse_args()

    if not os.path.exists(args.model):
        sys.exit(f"找不到模型包 {args.model}，请先运行 train_price.py")
    bundle = load_bundle(args.model)
    if args.csv:
        df = pd.read_csv(args.csv, encoding="utf-8-sig")
        if "capacity_kva" not in df:
            sys.exit("CSV 必须有 capacity_kva 列")
    else:
        required = ("capacity", "hv", "lv")
        if any(getattr(args, r) is None for r in required):
            sys.exit(f"请至少给出 --capacity --hv --lv，或用 --csv 批量预测")
        df = pd.DataFrame([{
            "capacity_kva": args.capacity, "hv_kv": args.hv, "lv_kv": args.lv, "impedance_pct": args.uk,
            "load_loss_kw_guar": args.load_loss, "no_load_loss_kw_guar": args.no_load_loss,
            "no_load_current_pct_guar": args.no_load_current, "tap_steps": args.tap_steps, "tap_step_pct": args.tap_step_pct,
            "vector_group": args.vector_group, "cooling": args.cooling, "noise_db": args.noise, "phases": args.phases,
            "freq_hz": args.freq, "hv_li_kv": args.hv_li, "lv_li_kv": args.lv_li, "hv_ac_kv": args.hv_ac, "neutral_kv": args.neutral,
        }])
    res = predict_df(bundle, df)
    cols = ["predict_price", "predict_low", "predict_high", "imputed", "out_of_range"]
    if args.out or args.csv:
        out = args.out or os.path.splitext(args.csv)[0] + "_priced.csv"
        res.to_csv(out, index=False, encoding="utf-8-sig")
        n_oor = int((res["out_of_range"] != "").sum())
        if bundle.get("trained_on_synthetic"):
            print("⚠ 这个模型是用【合成数据】训练的，只用于联调流程，数字不能用于真实报价！")
        print(f"{len(res)} 个产品的预测 → {out}" + (f"（其中 {n_oor} 个有参数超出训练范围，见 out_of_range 列）" if n_oor else ""))
        print(res[cols].head(10).to_string(index=False))
    else:
        r = res.iloc[0]
        if bundle.get("trained_on_synthetic"):
            print("⚠ 这个模型是用【合成数据】训练的，只用于联调流程，数字不能用于真实报价！")
        print(f"模型 {bundle['model']}（交叉验证 MAPE {bundle['cv_metrics']['MAPE']:.1f}%，±10% 以内 {bundle['cv_metrics']['within_10pct']:.0f}%，"
              f"训练 {bundle['n_rows']} 行，目标 {bundle['target']}"
              + (f"@ {args.ref_date}" if args.ref_date else "") + "）")
        print(f"预测价格：{r['predict_price']:.1f} 万元　90% 区间：{r['predict_low']:.1f} ～ {r['predict_high']:.1f} 万元　"
              f"单位造价：{r['predict_price'] * 1e4 / r['capacity_kva']:.1f} 元/kVA")
        if r["out_of_range"]:
            print("⚠ 有参数超出训练数据范围，预测是外推结果，仅供参考：\n   " + "\n   ".join(r["out_of_range"].split(",")))
        if r["imputed"]:
            print(f"未提供、按训练集中位数补的参数：{r['imputed']}")


if __name__ == "__main__":
    main()
