"""
一键联调：真实参考文件抽取 → 合成数据 → 数据集 → 信息增益 → 训练 → 预测。

用法：双击 run_demo.cmd，或  python run_demo.py
目的只是在真实历史数据到位之前，确认整条流水线每一步都能跑通、产物都在。
"""
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
PY = sys.executable
STEPS = [
    ("抽取真实参考文件（..\\reference\\30074H-10M-改型.xlsm）",
     ["extract.py", "--input", os.path.join(HERE, "..", "reference"), "--out", os.path.join(HERE, "data", "raw", "designs.csv")]),
    ("生成合成数据（仅用于联调流程，不能得出真实结论）",
     ["make_synthetic.py", "--n", "400"]),
    ("构建数据集：清洗、派生特征、价格归一到同一时点",
     ["build_dataset.py", "--input", "data/synthetic/designs.csv", "--out", "data/processed/synthetic_dataset.csv"]),
    ("信息增益 / 互信息 / 冗余分析",
     ["info_gain.py", "--data", "data/processed/synthetic_dataset.csv", "--top", "12"]),
    ("训练 + 交叉验证（基线 / 线性 / 神经网络 / GBDT）",
     ["train_price.py", "--data", "data/processed/synthetic_dataset.csv"]),
    ("预测一个 20000 kVA / 110 kV 产品",
     ["predict.py", "--capacity", "20000", "--hv", "110", "--lv", "10.5", "--uk", "10.5", "--load-loss", "90",
      "--no-load-loss", "22", "--tap-steps", "8", "--tap-step-pct", "1.25", "--neutral", "110"]),
]


def main():
    print(f"Python: {PY}\n", flush=True)
    for i, (title, args) in enumerate(STEPS, 1):
        print(f"\n{'=' * 100}\n[{i}/{len(STEPS)}] {title}\n{'=' * 100}", flush=True)
        rc = subprocess.run([PY, "-X", "utf8", "-I", os.path.join(HERE, args[0]), *args[1:]], cwd=HERE).returncode
        if rc != 0:
            print(f"\n第 {i} 步失败（返回码 {rc}），请看上面的报错。", flush=True)
            sys.exit(rc)
    print(f"\n{'=' * 100}\n全部完成。报告在 data\\reports\\，模型在 data\\models\\。", flush=True)


if __name__ == "__main__":
    main()
