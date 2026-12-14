"""
第④步 训练价格预测模型：基线 → 线性 → 神经网络 / 梯度提升树，分组交叉验证，保存模型供 predict.py 使用。

用法：
  python train_price.py --data data/processed/synthetic_dataset.csv            # 默认目标 ref_price_norm，仅用询价时已知特征
  python train_price.py ... --models unit_median,linear,mlp_np,gbdt,mlp        # 指定模型（gbdt / mlp 需要 scikit-learn）
  python train_price.py ... --tier design                                      # 把设计结果也放进特征（会泄漏，仅用于诊断 / 耗材量模型）
  python train_price.py ... --target material_cost_norm                        # 换目标：预测材料成本
  python train_price.py ... --group none --folds 5                             # 不分组，普通 K 折
输出（data/models/，报告在 data/reports/）：
  price_model.pkl             交叉验证里 MAPE 最低的模型（predict.py 默认读它）
  price_<模型名>.pkl          每个模型的完整包：预处理参数 + 模型 + 特征清单 + 残差分位（给预测区间）
  <数据名>_cv_metrics.csv     各模型指标：MAPE / MAE / RMSE / R² / P90 误差 / ±10% 命中率
  <数据名>_cv_predictions.csv 每行的折外预测值（看哪些项目预测得差）
  <数据名>_cv_predictions.png 预测 vs 实际散点图

关于"强化学习"：价格预测是标准的监督回归问题，不需要 RL。这里训练出的模型可作为后续 RL 的
"环境 / 奖励模型"——例如把 (客户, 参数, 成本, 竞品价) 当状态、报价折扣当动作、中标毛利当奖励。
"""
import argparse
import datetime as dt
import json
import os
import pickle
import sys
import time

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import numpy as np  # noqa: E402
import pandas as pd  # noqa: E402

ROOT = os.path.dirname(os.path.abspath(__file__))


# ----------------------------------------------------------------------------------------------
# 预处理：数值填中位数 + 标准化；类别按训练集里的取值做 one-hot。参数存成普通 dict，方便 pickle。
# ----------------------------------------------------------------------------------------------
class Preprocessor:
    def __init__(self, numeric, categorical):
        self.numeric, self.categorical = list(numeric), list(categorical)

    def fit(self, df):
        self.med = {c: float(pd.to_numeric(df[c], errors="coerce").median()) for c in self.numeric}
        z = self._num(df)
        self.mu, self.sd = z.mean(axis=0), z.std(axis=0)
        self.sd[self.sd == 0] = 1.0
        self.lo, self.hi = z.min(axis=0), z.max(axis=0)         # 训练数据范围：预测时据此提示"超出范围"
        self.levels = {c: sorted(str(v) for v in df[c].astype(object).where(df[c].notna(), "").unique()) for c in self.categorical}
        return self

    def _num(self, df):
        return np.column_stack([pd.to_numeric(df[c], errors="coerce").fillna(self.med[c]).to_numpy(float) for c in self.numeric]) \
            if self.numeric else np.empty((len(df), 0))

    def transform(self, df):
        parts = [(self._num(df) - self.mu) / self.sd] if self.numeric else []
        for c in self.categorical:
            v = df[c].astype(object).where(df[c].notna(), "").map(str)
            parts.append(np.column_stack([(v == lv).to_numpy(float) for lv in self.levels[c]]))
        return np.column_stack(parts)

    def to_dict(self):
        return {"numeric": self.numeric, "categorical": self.categorical, "med": self.med, "mu": self.mu, "sd": self.sd,
                "lo": self.lo, "hi": self.hi, "levels": self.levels}

    @classmethod
    def from_dict(cls, d):
        p = cls(d["numeric"], d["categorical"])
        p.med, p.mu, p.sd, p.levels = d["med"], np.asarray(d["mu"]), np.asarray(d["sd"]), d["levels"]
        p.lo, p.hi = np.asarray(d["lo"]), np.asarray(d["hi"])
        return p

    def out_of_range(self, df):
        """每个样本里，取值超出训练数据范围 [lo, hi] 的特征名列表（空列表 = 在范围内）。"""
        z = self._num(df)
        bad = (z < self.lo - 1e-12) | (z > self.hi + 1e-12)
        return [[self.numeric[j] for j in np.flatnonzero(row)] for row in bad]


# ----------------------------------------------------------------------------------------------
# 模型。统一接口：est.fit(...) 然后 est.predict(...)，y 是 log 价格时在 log 空间训练和预测。
# 基线模型需要容量和电压等级（aux），其它模型只用特征矩阵 X。
# ----------------------------------------------------------------------------------------------
class UnitMedian:
    """基线：同一电压等级内 单位容量造价 的中位数 × 容量（log 空间）。"""

    def fit(self, cap, cls, y):
        per_unit = y - np.log(cap)
        self.table = pd.Series(per_unit).groupby(pd.Series(cls).astype(object)).median()
        self.fallback = float(np.median(per_unit))
        return self

    def predict(self, cap, cls):
        pu = pd.Series(pd.Series(cls).astype(object)).map(self.table).fillna(self.fallback).to_numpy()
        return pu + np.log(cap)


class Linear:
    """岭回归（闭式解），截距不正则化。"""

    def __init__(self, l2=1.0):
        self.l2 = l2

    def fit(self, X, y):
        xb = np.c_[np.ones(len(X)), X]
        reg = self.l2 * np.eye(xb.shape[1])
        reg[0, 0] = 0.0
        self.w = np.linalg.solve(xb.T @ xb + reg, xb.T @ y)
        return self

    def predict(self, X):
        return np.c_[np.ones(len(X)), X] @ self.w


class NumpyMLP:
    """两层隐层前馈网络：ReLU + Adam + L2 + 早停。纯 numpy，不依赖 sklearn / torch。"""

    def __init__(self, hidden=(64, 32), lr=2e-3, epochs=300, batch=32, l2=1e-4, patience=40, seed=0):
        self.hidden, self.lr, self.epochs, self.batch, self.l2, self.patience, self.seed = hidden, lr, epochs, batch, l2, patience, seed

    def _forward(self, x):
        h, self._cache = x, [x]
        for i, (w, b) in enumerate(zip(self.W, self.b)):
            z = h @ w + b
            h = np.maximum(z, 0.0) if i < len(self.W) - 1 else z
            self._cache.append(h)
        return h[:, 0]

    def _grads(self, x, y):
        out = self._forward(x)
        delta = (2.0 * (out - y) / len(y))[:, None]
        gw, gb = [], []
        for i in reversed(range(len(self.W))):
            gw.insert(0, self._cache[i].T @ delta + self.l2 * self.W[i])
            gb.insert(0, delta.sum(axis=0))
            if i > 0:
                delta = (delta @ self.W[i].T) * (self._cache[i] > 0)
        return gw + gb

    def fit(self, X, y):
        rng = np.random.default_rng(self.seed)
        self.xm, self.xs, self.ym, self.ys = X.mean(0), X.std(0) + 1e-8, y.mean(), y.std() + 1e-8
        xs, ys = (X - self.xm) / self.xs, (y - self.ym) / self.ys
        idx = rng.permutation(len(xs))
        n_val = max(8, int(0.15 * len(xs))) if len(xs) >= 30 else 0          # 小样本不留验证集，按训练损失早停
        val, tr = idx[:n_val], idx[n_val:]
        sizes = [X.shape[1], *self.hidden, 1]
        self.W = [rng.normal(0, np.sqrt(2.0 / sizes[i]), (sizes[i], sizes[i + 1])) for i in range(len(sizes) - 1)]
        self.b = [np.zeros(sizes[i + 1]) for i in range(len(sizes) - 1)]
        params = self.W + self.b
        m = [np.zeros_like(p) for p in params]
        v = [np.zeros_like(p) for p in params]
        best, best_params, bad, t = np.inf, None, 0, 0
        for _ in range(self.epochs):
            rng.shuffle(tr)
            for s in range(0, len(tr), self.batch):
                ib = tr[s:s + self.batch]
                t += 1
                for p, g, mp, vp in zip(params, self._grads(xs[ib], ys[ib]), m, v):
                    mp *= 0.9
                    mp += 0.1 * g
                    vp *= 0.999
                    vp += 0.001 * g * g
                    p -= self.lr * (mp / (1 - 0.9 ** t)) / (np.sqrt(vp / (1 - 0.999 ** t)) + 1e-8)
            watch = val if n_val else tr
            loss = float(np.mean((self._forward(xs[watch]) - ys[watch]) ** 2))
            if loss < best - 1e-6:
                best, best_params, bad = loss, [p.copy() for p in params], 0
            else:
                bad += 1
                if bad >= self.patience:
                    break
        for p, q in zip(params, best_params):
            p[...] = q
        return self

    def predict(self, X):
        return self._forward((X - self.xm) / self.xs) * self.ys + self.ym


for _c in (Preprocessor, UnitMedian, Linear, NumpyMLP):
    _c.__module__ = "train_price"     # 以脚本方式运行时类属于 __main__，固定成模块名以便 predict.py 反序列化


def sklearn_models():
    """有 scikit-learn 时的模型工厂；没有就返回空。"""
    try:
        import sklearn.ensemble as ens
        import sklearn.neural_network as nn
    except ImportError:
        return {}
    return {
        "gbdt": lambda seed: ens.HistGradientBoostingRegressor(max_iter=400, learning_rate=0.05, max_leaf_nodes=15,
                                                              min_samples_leaf=10, l2_regularization=1.0, random_state=seed),
        "rf": lambda seed: ens.RandomForestRegressor(n_estimators=400, min_samples_leaf=2, max_features=0.5,
                                                     n_jobs=-1, random_state=seed),
        "mlp": lambda seed: nn.MLPRegressor(hidden_layer_sizes=(64, 32), activation="relu", solver="adam", alpha=1e-3,
                                            learning_rate_init=1e-3, max_iter=2000, early_stopping=True,
                                            validation_fraction=0.15, n_iter_no_change=40, random_state=seed),
    }


def make_estimator(name, seed):
    if name == "unit_median":
        return UnitMedian()
    if name == "linear":
        return Linear()
    if name == "mlp_np":
        return NumpyMLP(seed=seed)
    return sklearn_models()[name](seed)


def fit_trained(name, X, y, aux, seed):
    """拟合并返回训练好的估计器。aux 给基线用（cap / cls）。"""
    est = make_estimator(name, seed)
    if name == "unit_median":
        return est.fit(aux["cap"], aux["cls"], y)
    return est.fit(X, y)


# ----------------------------------------------------------------------------------------------
def grouped_kfold(groups, n_splits, seed):
    """按组（如电压等级）分折：同一组只出现在一折里，避免近似重复的样本同时进训练集和测试集。"""
    rng = np.random.default_rng(seed)
    uniq = pd.unique(pd.Series(groups).astype(object))
    if len(uniq) < 2:
        return None
    if len(uniq) < n_splits:                                # 组太少：退回普通随机 K 折
        return rng.permutation(len(groups)) % n_splits
    rng.shuffle(uniq)
    fold_of = {g: i % n_splits for i, g in enumerate(uniq)}
    return pd.Series(groups).astype(object).map(fold_of).fillna(0).to_numpy().astype(int)


def metrics(y, p):
    y, p = np.asarray(y, float), np.asarray(p, float)
    ape = np.abs(p - y) / y
    ss_res, ss_tot = ((y - p) ** 2).sum(), ((y - y.mean()) ** 2).sum()
    return {"n": len(y), "MAPE": ape.mean() * 100, "MAE": np.abs(p - y).mean(), "RMSE": np.sqrt(((y - p) ** 2).mean()),
            "R2": 1 - ss_res / ss_tot if ss_tot > 0 else np.nan, "P50_APE": np.median(ape) * 100,
            "P90_APE": np.percentile(ape, 90) * 100, "within_10pct": (ape <= 0.10).mean() * 100,
            "within_20pct": (ape <= 0.20).mean() * 100}


def load_features(args, manifest):
    tiers = manifest["tiers"]
    if args.features:
        feats = [f for f in args.features.split(",") if f]
        numeric = [f for f in feats if f in tiers["quote"]["numeric"] or f in tiers["design"]["numeric"]]
        categorical = [f for f in feats if f not in numeric]
    elif args.tier == "design":
        numeric = tiers["quote"]["numeric"] + tiers["design"]["numeric"]
        categorical = tiers["quote"]["categorical"] + tiers["design"]["categorical"]
    else:
        numeric, categorical = tiers["quote"]["numeric"], tiers["quote"]["categorical"]
    return numeric, categorical


def plot_cv(pred_df, model_cols, target, out_png):
    import matplotlib
    matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    plt.rcParams["font.sans-serif"] = ["Microsoft YaHei", "Noto Sans SC", "SimHei", "DejaVu Sans"]
    plt.rcParams["axes.unicode_minus"] = False
    cols = [c for c in model_cols if pred_df[c].notna().any()]
    ncols = min(3, len(cols))
    nrows = -(-len(cols) // ncols)
    fig, axes = plt.subplots(nrows, ncols, figsize=(5.2 * ncols, 4.8 * nrows), squeeze=False)
    lo, hi = pred_df["actual"].min() * 0.8, pred_df["actual"].max() * 1.25
    for ax, c in zip(axes.flat, cols + [None] * (nrows * ncols - len(cols))):
        if c is None:
            ax.axis("off")
            continue
        mm = metrics(pred_df["actual"], pred_df[c])
        ax.scatter(pred_df["actual"], pred_df[c], s=14, alpha=0.6)
        ax.plot([lo, hi], [lo, hi], "k-", lw=1)
        ax.plot([lo, hi], [lo * 1.1, hi * 1.1], "r--", lw=0.8)
        ax.plot([lo, hi], [lo * 0.9, hi * 0.9], "r--", lw=0.8)
        ax.set_xscale("log")
        ax.set_yscale("log")
        ax.set_xlim(lo, hi)
        ax.set_ylim(lo, hi)
        ax.set_xlabel("实际（万元）")
        ax.set_ylabel("折外预测（万元）")
        ax.set_title(f"{c}\nMAPE {mm['MAPE']:.1f}%  ±10% 以内 {mm['within_10pct']:.0f}%", fontsize=10)
        ax.grid(alpha=0.3)
    fig.suptitle(f"交叉验证：预测 vs 实际（{target}，红虚线 = ±10%）", fontsize=12)
    fig.tight_layout()
    fig.savefig(out_png, dpi=150)
    plt.close(fig)


def main():
    ap = argparse.ArgumentParser(description="训练价格预测模型")
    ap.add_argument("--data", default=os.path.join(ROOT, "data", "processed", "dataset.csv"))
    ap.add_argument("--target", default=None)
    ap.add_argument("--tier", default="quote", choices=["quote", "design"], help="quote=仅询价时已知特征；design=再加设计结果（泄漏）")
    ap.add_argument("--features", default=None, help="逗号分隔的特征列名，覆盖 --tier")
    ap.add_argument("--models", default="unit_median,linear,mlp_np,gbdt,mlp")
    ap.add_argument("--folds", type=int, default=5)
    ap.add_argument("--group", default="none", help="分折分组列：none=随机 K 折（默认）；cost_year=用旧项目测新项目（最贴近实际）；"
                                                  "voltage_class=外推到没见过的电压等级（压力测试）")
    ap.add_argument("--no-log-target", action="store_true", help="直接拟合价格（默认拟合 log 价格）")
    ap.add_argument("--seed", type=int, default=0)
    ap.add_argument("--out-dir", default=os.path.join(ROOT, "data", "models"))
    args = ap.parse_args()

    manifest_path = os.path.splitext(args.data)[0] + "_feature_manifest.json"
    if not os.path.exists(manifest_path):
        sys.exit(f"找不到 {manifest_path}，请先运行 build_dataset.py")
    manifest = json.load(open(manifest_path, encoding="utf-8"))
    target = args.target or manifest["target_default"]
    numeric, categorical = load_features(args, manifest)
    df = pd.read_csv(args.data, encoding="utf-8-sig", dtype={"cooling": "object", "project_code": "object"})
    if "is_valid" in df:
        df = df[df["is_valid"].astype(bool) & ~df["is_duplicate"].astype(bool)]
    df = df[df[target].notna() & (df[target] > 0)].reset_index(drop=True)
    n = len(df)
    if n < 8:
        sys.exit(f"有效样本只有 {n} 行，不够做交叉验证。请先用 extract.py 收集更多历史计算单（每台一个文件）。")
    folds = min(args.folds, max(2, n // 3))
    log_target = not args.no_log_target
    y_raw = df[target].to_numpy(float)
    y = np.log(y_raw) if log_target else y_raw
    group_col = args.group if args.group != "none" and args.group in df else "voltage_class"
    groups = df[args.group] if args.group != "none" and args.group in df else pd.Series(np.arange(n))
    group_desc = "随机分折" if args.group == "none" or args.group not in df else f"按 {args.group} 分组"
    fold = grouped_kfold(groups, folds, args.seed)
    if fold is None:
        sys.exit("分组列只有一个取值且样本太少，无法分折")
    cap = pd.to_numeric(df["capacity_kva"], errors="coerce").to_numpy(float)
    cls = df[group_col].astype(object).to_numpy() if group_col in df else np.zeros(n)
    sk = sklearn_models()
    synthetic = bool("source_file" in df and df["source_file"].astype(str).str.startswith("synthetic").all())
    wanted = [m for m in args.models.split(",") if m]
    missing = [m for m in wanted if m not in ("unit_median", "linear", "mlp_np") and m not in sk]
    if missing:
        print(f"提示：当前 Python 没有 scikit-learn，跳过 {missing}（pip install scikit-learn 后可用）")
    models = [m for m in wanted if m not in missing]
    if "capacity_kva" not in numeric:
        numeric = numeric + ["capacity_kva"]

    print(f"数据 {args.data}\n目标 {target}（{'log' if log_target else '原始'}）｜样本 {n} 行｜特征 {len(numeric)} 数值 + {len(categorical)} 类别"
          f"｜{folds} 折，{group_desc}｜模型 {models}")
    all_metrics, oof = {}, {}
    for name in models:
        t0 = time.time()
        pred = np.full(n, np.nan)
        for f in range(folds):
            te, tr = fold == f, fold != f
            if tr.sum() < 3:
                continue
            pre = Preprocessor(numeric, categorical).fit(df[tr])
            Xtr, Xte = pre.transform(df[tr]), pre.transform(df[te])
            aux = {"cap": cap[tr], "cls": cls[tr]}
            est = fit_trained(name, Xtr, y[tr], aux, args.seed + f)
            pred[te] = est.predict(cap[te], cls[te]) if name == "unit_median" else est.predict(Xte)
        ok = ~np.isnan(pred)
        p = np.exp(pred[ok]) if log_target else pred[ok]
        all_metrics[name] = metrics(y_raw[ok], p)
        oof[name] = pred
        mm = all_metrics[name]
        print(f"  {name:12s} MAPE {mm['MAPE']:6.2f}%  P90 {mm['P90_APE']:6.2f}%  ±10% 内 {mm['within_10pct']:5.1f}%  R² {mm['R2']:.3f}  ({time.time() - t0:.1f}s)")

    # ---- 报告 ----
    stem = os.path.splitext(os.path.basename(args.data))[0].replace("_dataset", "")
    rep_dir = os.path.join(ROOT, "data", "reports")
    os.makedirs(rep_dir, exist_ok=True)
    os.makedirs(args.out_dir, exist_ok=True)
    met = pd.DataFrame(all_metrics).T.round(3)
    met.to_csv(os.path.join(rep_dir, f"{stem}_cv_metrics.csv"), encoding="utf-8-sig")
    pred_df = pd.DataFrame({"project_code": df.get("project_code", pd.Series(df.index, index=df.index)),
                            group_col: df.get(group_col), "actual": y_raw})
    for name in models:
        ok = ~np.isnan(oof[name])
        pred_df[name] = np.exp(oof[name]) if log_target else oof[name]
    pred_df.to_csv(os.path.join(rep_dir, f"{stem}_cv_predictions.csv"), index=False, encoding="utf-8-sig")
    plot_cv(pred_df, models, target, os.path.join(rep_dir, f"{stem}_cv_predictions.png"))

    # ---- 用全部数据重训每个模型并保存；MAPE 最低的另存为 price_model.pkl ----
    best = min(models, key=lambda m: all_metrics[m]["MAPE"])
    for name in models:
        ok = ~np.isnan(oof[name])
        p = np.exp(oof[name]) if log_target else oof[name]
        ratio_q = tuple(float(q) for q in np.percentile(p[ok] / y_raw[ok], [5, 50, 95]))   # 预测/实际 → 预测区间
        pre = Preprocessor(numeric, categorical).fit(df)
        est = fit_trained(name, pre.transform(df), y, {"cap": cap, "cls": cls}, args.seed)
        bundle = {"model": name, "target": target, "log_target": log_target, "pre": pre.to_dict(), "estimator": est,
                  "group_col": group_col, "residual_ratio_q05_50_95": ratio_q, "cv_metrics": all_metrics[name],
                  "n_rows": n, "trained_at": dt.datetime.now().isoformat(timespec="seconds"), "source_data": os.path.abspath(args.data),
                  "trained_on_synthetic": synthetic}
        with open(os.path.join(args.out_dir, f"price_{name}.pkl"), "wb") as fh:
            pickle.dump(bundle, fh)
        if name == best:
            with open(os.path.join(args.out_dir, "price_model.pkl"), "wb") as fh:
                pickle.dump(bundle, fh)
    print(f"\n最佳模型（按 MAPE）：{best} → {args.out_dir}\\price_model.pkl")
    print(f"报告 → {rep_dir}\\{stem}_cv_metrics.csv / _cv_predictions.csv / _cv_predictions.png")


if __name__ == "__main__":
    sys.modules["train_price"] = sys.modules["__main__"]   # 让 pickle 以 train_price.X 的名字记录模型类
    main()
