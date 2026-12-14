"""
第③步 信息增益分析：每个特征对目标（价格）携带多少信息？哪些特征互相冗余？该按什么顺序选？

用法：python info_gain.py --data data/processed/synthetic_dataset.csv --target ref_price_norm
输出（data/reports/）：
  info_gain_ranking.csv   每个特征一行：Pearson / Spearman 相关、互信息（kNN，nats）、信息增益（分箱，bits）、
                          信息增益比 IG/H(Y)、增益率 IG/H(X)、mRMR 排名、最冗余的伙伴
  feature_mi_matrix.csv   特征之间的互信息矩阵（看冗余）
  info_gain.png           排名条形图 + 相关性热图

怎么读：
  · 互信息 / 信息增益大        → 这个特征单独就能解释很多价格差异（相关性强）
  · 增益率大、mRMR 排名靠前    → 在已选特征之外还能提供新信息（不冗余）
  · 两个特征互信息接近各自的熵 → 留一个即可（例如 容量 与 log容量）
只依赖 numpy / pandas / matplotlib，不需要 sklearn、scipy。
"""
import argparse
import json
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402

ROOT = os.path.dirname(os.path.abspath(__file__))


# ----------------------------------------------------------------------------------------------
# 互信息（连续变量，Kraskov 等 2006 的 kNN 估计，KSG 算法 1）
# ----------------------------------------------------------------------------------------------
def digamma(x):
    """ψ(x)，x > 0。递推到 x ≥ 6 后用渐近级数；支持数组。"""
    x = np.array(x, dtype=float, copy=True)
    res = np.zeros_like(x)
    while True:
        small = x < 6
        if not small.any():
            break
        res[small] -= 1.0 / x[small]
        x[small] += 1.0
    inv, inv2 = 1.0 / x, 1.0 / x ** 2
    return res + np.log(x) - 0.5 * inv - inv2 * (1 / 12 - inv2 * (1 / 120 - inv2 / 252))


def mi_knn(x, y, k=5):
    """连续 x、y 的互信息（nats）。对单调变换不敏感，能捕捉非线性关系。"""
    x, y = np.asarray(x, float), np.asarray(y, float)
    n = len(x)
    rng = np.random.default_rng(0)
    x = (x - x.mean()) / x.std() + rng.normal(0, 1e-9, n)      # 标准化 + 微扰打破并列值
    y = (y - y.mean()) / y.std() + rng.normal(0, 1e-9, n)
    dx, dy = np.abs(x[:, None] - x[None, :]), np.abs(y[:, None] - y[None, :])
    dz = np.maximum(dx, dy)                                     # 切比雪夫距离
    np.fill_diagonal(dz, np.inf)
    eps = np.partition(dz, k - 1, axis=1)[:, k - 1]             # 到第 k 个邻居的距离
    np.fill_diagonal(dx, np.inf)
    np.fill_diagonal(dy, np.inf)
    nx = (dx < eps[:, None]).sum(axis=1)                        # 各维度上严格落在 ε 以内的点数（不含自身）
    ny = (dy < eps[:, None]).sum(axis=1)
    return float(digamma(np.array([k]))[0] + digamma(np.array([n]))[0] - np.mean(digamma(nx + 1) + digamma(ny + 1)))


# ----------------------------------------------------------------------------------------------
# 信息增益（离散化后的经典 ID3 / C4.5 口径）
# ----------------------------------------------------------------------------------------------
def entropy(labels):
    _, cnt = np.unique(labels, return_counts=True)
    p = cnt / cnt.sum()
    return float(-(p * np.log2(p)).sum())


def mi_discrete(a, b):
    """H(A) + H(B) − H(A,B)，单位 bits。"""
    return entropy(a) + entropy(b) - entropy(a * (b.max() + 1) + b)


def bin_feature(v, q):
    """取值种类 ≤ q 时直接按取值分箱（0/1、类别变量不会被拆开），否则等频分箱。"""
    v = np.asarray(v, float)
    u = np.unique(v)
    if len(u) <= q:
        return np.searchsorted(u, v)
    ranks = np.empty(len(v))
    ranks[np.argsort(v, kind="stable")] = np.arange(len(v))
    return np.minimum((ranks * q // len(v)).astype(int), q - 1)


# ----------------------------------------------------------------------------------------------
def spearman(a, b):
    return float(np.corrcoef(pd.Series(a).rank().to_numpy(), pd.Series(b).rank().to_numpy())[0, 1])


def analyze(df, target, numeric, categorical, bins=8, k=5, max_rows=3000):
    """返回 (逐特征统计表, 特征间互信息矩阵)。"""
    y = df[target].to_numpy(float)
    yb = bin_feature(y, bins)
    h_y = entropy(yb)
    rows = {}
    for f in numeric:
        v = df[f].to_numpy(float)
        xb = bin_feature(v, bins)
        rows[f] = dict(pearson_r=float(np.corrcoef(v, y)[0, 1]), spearman_rho=spearman(v, y), mi_knn_nats=mi_knn(v, y, k),
                       info_gain_bits=mi_discrete(yb, xb), gain_ratio=mi_discrete(yb, xb) / max(entropy(xb), 1e-12))
    for f in categorical:
        xb = pd.factorize(df[f])[0]
        rows[f] = dict(pearson_r=np.nan, spearman_rho=np.nan, mi_knn_nats=np.nan,
                       info_gain_bits=mi_discrete(yb, xb), gain_ratio=mi_discrete(yb, xb) / max(entropy(xb), 1e-12))
    res = pd.DataFrame(rows).T
    res["info_gain_ratio"] = res["info_gain_bits"] / h_y                  # IG / H(Y)：解释了目标多少比例的不确定性
    codes = {f: bin_feature(df[f].to_numpy(float), bins) for f in numeric}
    codes.update({f: pd.factorize(df[f])[0] for f in categorical})
    names = list(codes)
    mi = pd.DataFrame(np.eye(len(names)), index=names, columns=names)
    for i, a in enumerate(names):
        for b in names[i + 1:]:
            mi.loc[a, b] = mi.loc[b, a] = mi_discrete(codes[a], codes[b])

    # mRMR（最小冗余最大相关）：贪心向前选择。每一步选 "与目标互信息 − 与已选特征平均互信息" 最大的特征
    relevance = res["info_gain_bits"]
    selected, remaining = [], list(names)
    rank = {}
    while remaining:
        if not selected:
            pick = max(remaining, key=lambda f: relevance[f])
        else:
            pick = max(remaining, key=lambda f: relevance[f] - np.mean([mi.loc[f, s] for s in selected]))
        selected.append(pick)
        rank[pick] = len(selected)
        remaining.remove(pick)
    res["mrmr_rank"] = pd.Series(rank)
    ent = {f: entropy(codes[f]) for f in names}
    partner = {}
    for f in names:
        others = [g for g in names if g != f]
        g = max(others, key=lambda g: mi.loc[f, g])
        partner[f] = (g, mi.loc[f, g] / max(min(ent[f], ent[g]), 1e-12))
    res["most_redundant_with"] = [partner[f][0] for f in res.index]
    res["redundancy_ratio"] = [partner[f][1] for f in res.index]
    return res, mi


def pick_features(df, manifest, tier, target):
    """按特征分级取特征列；没有清单时取除目标以外的所有数值列。"""
    tiers = (manifest or {}).get("tiers", {})
    if tier == "quote":
        num, cat = tiers["quote"]["numeric"], tiers["quote"]["categorical"]
    elif tier == "design":
        num = tiers["quote"]["numeric"] + tiers["design"]["numeric"]
        cat = tiers["quote"]["categorical"] + tiers["design"]["categorical"]
    else:                                                       # all：所有列，文本列按类别处理
        num = [c for c in df.select_dtypes(include="number").columns if c != target]
        cat = [c for c in df.select_dtypes(exclude="number").columns if c != target]
    exclude = set((manifest or {}).get("targets", [])) | set(tiers.get("qty_targets", [])) | set(tiers.get("diagnostic", []))
    num = [c for c in dict.fromkeys(num) if c in df.columns and c != target and c not in exclude]
    cat = [c for c in dict.fromkeys(cat) if c in df.columns and c != target and c not in exclude]
    return num, cat


def plot(res, mi, target, tier_of, out_png, top=25):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "Noto Sans SC", "SimHei", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    ranked = res.dropna(subset=["mi_knn_nats"]).sort_values("mi_knn_nats").tail(top)
    colors = ranked.index.map(lambda f: {"quote": "#2E6FDB", "design": "#E08A1E"}.get(tier_of.get(f, ""), "#888888"))
    fig, axes = plt.subplots(1, 2, figsize=(15, max(6.5, 0.34 * len(ranked))), gridspec_kw={"width_ratios": [1, 1.15]})
    axes[0].barh(ranked.index, ranked["mi_knn_nats"], color=colors)
    axes[0].set_title(f"各特征与「{target}」的互信息（nats，越大越相关）\n蓝 = 询价时已知　橙 = 设计后才知（泄漏）", fontsize=11)
    axes[0].set_xlabel("互信息")
    top_m = res.sort_values("mrmr_rank").head(min(15, len(res))).index.tolist()
    sub = mi.loc[top_m, top_m]
    im = axes[1].imshow(sub.to_numpy(), cmap="Blues", vmin=0, vmax=np.nanmax(sub.to_numpy()))
    axes[1].set_xticks(range(len(top_m)), top_m, rotation=60, ha="right", fontsize=9)
    axes[1].set_yticks(range(len(top_m)), top_m, fontsize=9)
    axes[1].set_title("mRMR 前 15 个特征之间的互信息（越深越冗余）", fontsize=11)
    fig.colorbar(im, ax=axes[1], fraction=0.046)
    fig.tight_layout()
    fig.savefig(out_png, dpi=150)
    plt.close(fig)


def main():
    ap = argparse.ArgumentParser(description="信息增益 / 互信息 / 冗余分析")
    ap.add_argument("--data", default=os.path.join(ROOT, "data", "processed", "dataset.csv"))
    ap.add_argument("--target", default=None, help="默认取特征清单里的 target_default")
    ap.add_argument("--tier", default="quote", choices=["quote", "design", "all"], help="quote=仅询价时已知的特征；design=再加设计结果；all=全部列")
    ap.add_argument("--bins", type=int, default=8, help="等频分箱数（信息增益用）")
    ap.add_argument("--knn", type=int, default=5, help="互信息 kNN 估计的 k")
    ap.add_argument("--max-rows", type=int, default=3000, help="kNN 互信息是 O(n²)，超过则随机抽样")
    ap.add_argument("--max-missing", type=float, default=0.5, help="缺失率超过此值的特征直接剔除")
    ap.add_argument("--no-log-target", action="store_true", help="相关系数按原始价格算（默认按 log 价格）")
    ap.add_argument("--out-dir", default=os.path.join(ROOT, "data", "reports"))
    ap.add_argument("--top", type=int, default=25)
    args = ap.parse_args()

    df = pd.read_csv(args.data, encoding="utf-8-sig", dtype={"project_code": "object", "model": "object", "cooling": "object"})
    manifest_path = os.path.splitext(args.data)[0] + "_feature_manifest.json"
    manifest = json.load(open(manifest_path, encoding="utf-8")) if os.path.exists(manifest_path) else None
    target = args.target or (manifest or {}).get("target_default") or "ref_price"
    if "is_valid" in df:
        df = df[df["is_valid"].astype(bool) & ~df.get("is_duplicate", False).astype(bool)]
    df = df[df[target].notna() & (df[target] > 0)]
    numeric, categorical = pick_features(df, manifest, args.tier, target)

    y = np.log(df[target].to_numpy(float)) if not args.no_log_target else df[target].to_numpy(float)
    work = pd.DataFrame({"_y_": y}, index=df.index)
    dropped = []
    for f in numeric:
        miss = df[f].isna().mean()
        if miss > args.max_missing or df[f].nunique(dropna=True) < 2:
            dropped.append(f"{f}(缺失{miss:.0%})" if miss > args.max_missing else f"{f}(无变化)")
            continue
        work[f] = pd.to_numeric(df[f], errors="coerce").fillna(df[f].median())
    for f in categorical:
        if df[f].nunique(dropna=True) < 2:
            dropped.append(f"{f}(无变化)")
            continue
        work[f] = df[f].astype(object).where(df[f].notna(), df[f].mode().iloc[0] if df[f].notna().any() else "")
    if len(work) <= 2:
        sys.exit("没有可分析的特征")
    if len(work) > args.max_rows:
        work = work.sample(args.max_rows, random_state=0)
        print(f"样本 {len(df)} 行 > {args.max_rows}，互信息按随机抽样 {args.max_rows} 行计算")
    print(f"分析 {len(work)} 行 × {len(work.columns) - 1} 个特征，目标 {target}（{'log' if not args.no_log_target else '原始'}）")

    res, mi = analyze(work, "_y_", [c for c in numeric if c in work], [c for c in categorical if c in work], args.bins, args.knn)
    tier_of = {f: "quote" for f in manifest["tiers"]["quote"]["numeric"] + manifest["tiers"]["quote"]["categorical"]} if manifest else {}
    if manifest:
        tier_of.update({f: "design" for f in manifest["tiers"]["design"]["numeric"] + manifest["tiers"]["design"]["categorical"]})
    res.insert(0, "tier", pd.Series(tier_of))
    res.insert(1, "missing_pct", [df[f].isna().mean() for f in res.index])
    res = res.sort_values("info_gain_bits", ascending=False)
    os.makedirs(args.out_dir, exist_ok=True)
    stem = os.path.splitext(os.path.basename(args.data))[0].replace("_dataset", "")
    res.round(4).to_csv(os.path.join(args.out_dir, f"{stem}_info_gain_ranking.csv"), encoding="utf-8-sig")
    mi.round(4).to_csv(os.path.join(args.out_dir, f"{stem}_feature_mi_matrix.csv"), encoding="utf-8-sig")
    plot(res, mi, target, tier_of, os.path.join(args.out_dir, f"{stem}_info_gain.png"), args.top)

    pd.set_option("display.width", 220)
    show = res.head(args.top)[["tier", "pearson_r", "spearman_rho", "mi_knn_nats", "info_gain_bits", "info_gain_ratio", "gain_ratio", "mrmr_rank", "most_redundant_with", "redundancy_ratio"]]
    print("\n按信息增益排序（前 %d）：" % args.top)
    print(show.round(3).to_string())
    print("\nmRMR 推荐的前 12 个特征：", res.sort_values("mrmr_rank").head(12).index.tolist())
    if dropped:
        print("已剔除：", "、".join(dropped))
    print(f"\n输出 → {args.out_dir}\\{stem}_info_gain_ranking.csv / _feature_mi_matrix.csv / _info_gain.png")


if __name__ == "__main__":
    main()
