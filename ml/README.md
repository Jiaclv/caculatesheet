# 变压器价格预测 —— 数据流水线（`ml/`）

> 目标：询价阶段只给基本参数（容量、电压、阻抗、损耗标准、调压、冷却…），快速预测出一个可信的价格区间。
> 现状：流程已全部跑通，但**真实数据只有参考机 1 台**，目前所有模型都是用合成数据联调出来的，不能用于报价。

## 一、总体思路

参考文件 `COST` 表里藏着一条很重要的关系：

```
销售参考价 (COST!C34) = 1.3 × (材料成本 − 有载开关) + 有载开关 + 运费
材料成本   (COST!J31) = Σ 耗材量 × 当期单价 × (1 + 工艺损耗) + 组件
```

也就是说 **价格 ≈ 耗材量 × 当期材料价 × 加成**。而同一个设计的材料价随时间变化很大
（COST 表 2010 年铜 4.2 万/吨，`Sheet1` 的近期比价是 9 万/吨），所以流程必须把三件事拆开：

| 环节 | 由什么决定 | 学习方式 |
|---|---|---|
| 参数 → 耗材量（硅钢片、铜、油、钢板…） | 设计规律，几何 / 电磁关系，基本不随时间变 | 物理公式（现有估算表）+ 数据修正 |
| 耗材量 → 材料成本 | 当期材料单价 | 外部输入（价目表），不用学 |
| 材料成本 → 报价 | 加成策略、运费、商务 | 简单规则起步；策略优化留给后面的强化学习 |

代码同时支持两条路线，用 `--target` 切换：
- **直接法**：参数 → `ref_price_norm`（归一后的价格），纯数据驱动，快但需要较多样本；
- **分解法**：参数 → `qty` 列（core_kg、cu_kg、oil_kg…）逐项预测，再乘当期单价。小样本下更稳、可解释，推荐作为主线。

## 二、流程图

```
 ①采集            ②抽取              ③建模数据集              ④信息增益            ⑤训练 + 评估           ⑥预测
┌──────────────┐ ┌──────────────┐ ┌──────────────────────┐ ┌────────────────┐ ┌──────────────────┐ ┌──────────────────┐
│ 历史项目       │ │ extract.py   │ │ build_dataset.py     │ │ info_gain.py   │ │ train_price.py   │ │ predict.py       │
│ 电磁计算单 JSD │→│ 每个文件一行  │→│ 清洗 / 去重 / 有效性  │→│ 互信息 / 信息增益│→│ 基线→线性→GBDT→NN│→│ 价格 + 90% 区间  │
│ 成本表 COST    │ │ 标签锚定定位  │ │ 派生特征             │ │ 冗余 / mRMR     │ │ 分组交叉验证     │ │ 超范围提示       │
│ (可选)成交价   │ │ 位移自动跟随  │ │ 价格归一到同一时点    │ │ 选特征          │ │ 保存模型包       │ │                  │
└──────────────┘ └──────────────┘ └──────────────────────┘ └────────────────┘ └──────────────────┘ └────────┬─────────┘
         ↑                                                                                                   │
         └───────────────── ⑦ 新成交项目回流，重训，监控误差漂移 ←──────────────────────────────────────────────┘

 ⑧ (后续) 强化学习：把 ⑤ 的模型当作"环境 / 奖励模型"，学报价策略（见第八节）
```

## 三、每一步在做什么

| 步 | 脚本 | 输入 | 输出 | 要点 |
|---|---|---|---|---|
| ② | `extract.py` | 一个目录下的 `.xlsm / .xlsx`（可 `--convert-xls` 转旧 `.xls`，`--recalc` 用 LibreOffice 重算无缓存值的公式） | `data/raw/designs.csv`、`data/raw/designs_report.csv` | JSD 的参数散在 7 个并排打印页里。先按"标签文字"锚定（如 `阻       抗:` 右边第 1 个数），再由锚定结果推断模板整体位移量，去读只能固定定位的字段。模板挪位不会悄悄取错值（`tests/test_extract_shift.py`）。COST 表按材料名称匹配，不按行号。 |
| ③ | `build_dataset.py` | `designs.csv`（+ 可选 `--overrides` 成交价、`--prices` 价目表） | `data/processed/dataset.csv`、`_feature_manifest.json`、`_unit_prices_by_year.csv` | 有效性 / 重复标记；派生 `log_capacity`、`voltage_class`、`load_loss_index`、`tap_range_pct` 等；**价格归一**：每行按自己 COST 单价的成本，用参考时点（默认数据里最新日期）单价重算，价格按材料成本同比例缩放 → `ref_price_norm`。特征分级清单写进 manifest。 |
| ④ | `info_gain.py` | 数据集 | `data/reports/*_info_gain_ranking.csv`、`*_feature_mi_matrix.csv`、`*_info_gain.png` | 每个特征：Pearson / Spearman、互信息（kNN，nats）、信息增益（bits）、IG/H(Y)、增益率、mRMR 排名、最冗余伙伴。纯 numpy，不依赖 sklearn。 |
| ⑤ | `train_price.py` | 数据集 + manifest | `data/models/price_*.pkl`、`data/reports/*_cv_metrics.csv`、`*_cv_predictions.csv/.png` | 基线（同电压等级 元/kVA 中位数）→ 岭回归（log 特征）→ 纯 numpy 神经网络 `mlp_np` → 有 sklearn 时再加 `gbdt`、`rf`、`mlp`。交叉验证给出 MAPE / P90 误差 / ±10% 命中率。 |
| ⑥ | `predict.py` | 命令行参数或 CSV | 价格 + 90% 区间 + 单位造价 | 缺的参数按训练集中位数补（会列出来）；**参数超出训练范围会明确提示"外推结果，仅供参考"**。 |

## 四、需要收集的数据

1. **历史项目的电磁计算单 + 成本表**（最重要）。一个项目一个文件，全部丢进一个目录，`extract.py` 会逐个抽成一行。
   每个电压等级建议至少 30 台以上，10 / 35 kV 级最好 100 台以上。
2. **材料价目表**（可选）`data/material_prices.csv`，三列：`date,material,price`（万元/吨）。
   `material` 取：`cu_comb, cu_ctc, leads, bar, core, oil, plate, insul, components`。没有也行，脚本会用数据集自带的 COST 单价。
3. **销售实际成交价**（可选，但决定后面能不能做报价策略）`data/raw/overrides.csv`，必须有 `project_code` 列，
   其它列：`quote_price`（成交价，万元）、`quote_date`、`customer`、`won`（是否中标）、`notes`。

## 五、特征分级 —— 别让"事后答案"混进预测输入

| 级别 | 含义 | 例子 | 能否作报价预测输入 |
|---|---|---|---|
| `quote` | 询价时客户 / 技术协议里就有 | 容量、电压、阻抗、损耗保证值、调压范围、冷却方式、噪声、绝缘水平 | ✅ 默认特征集 |
| `design` | 设计完成后的结果 | 铁心直径、磁密、电密、窗高、油箱尺寸、设计损耗 | ❌ 泄漏。合成数据上它们单独就能解释 78% 的价格不确定性，但报价时根本拿不到 |
| `qty` | 耗材量 / 重量 | 硅钢片、铜、油、钢板 | 分解法里是**预测目标**，不是输入 |
| `diagnostic` | 分析校核用 | 单位造价、成本占比、加成倍数、未识别材料占比 | ❌ |

训练默认只用 `quote`；`train_price.py --tier design` 是故意打开泄漏做对照（看"如果设计完成后能预测多准"）；
`--target core_kg`（或 `material_cost_norm`）切到分解法。

## 六、信息增益怎么读

- **互信息 / 信息增益大**：这个特征单独就能解释很多价格差异。合成数据里 `total_loss_kw`、`capacity_kva` 排最前。
- **IG / H(Y)**：解释了目标多少比例的不确定性（8 箱时最大 3 bits）。
- **`most_redundant_with` + `redundancy_ratio`**：两个特征互信息接近各自熵 → 留一个就行。
  合成数据里准确找出了 `容量 ↔ log容量`、`铁心直径 ↔ 心柱截面`、`电压等级 ↔ 雷电冲击电压` 这些冗余组。
- **mRMR 排名**：贪心地每次选"与目标最相关、与已选特征最不冗余"的特征，排名靠前的就是精简特征集的候选。
- 互信息对单调变换不敏感、能抓非线性（相关系数 0.26 的正弦关系能测出 0.87 nats），但不区分正负、也不代表因果。

## 七、模型与评估

- **默认拟合 log 价格**：价格跨度 17 万～2000 万，log 空间里误差才是对称的。
- **分折方式**（`--group`）：
  - `none` 随机 K 折（默认）—— 评估"同类型产品之间"的预测能力；
  - `cost_year` 按年份分组 —— "用旧项目测新项目"，最贴近实际使用；归一做对了的话两者应接近；
  - `voltage_class` 按电压等级分组 —— 每折都是没见过的电压等级，是外推压力测试，不是常规指标
    （合成数据上线性 6.9% → 25%，GBDT 7.2% → 38%，神经网络 11% → 59%，sklearn 的 MLP 甚至到 420%——网络在外推时不可信，
    这就是 predict.py 要做"超出训练范围"提示的原因）。
- **指标**：MAPE、P90 绝对百分比误差、±10% / ±20% 命中率、R²。报价场景看 P90 和命中率比看平均更有用。
- **合成数据上的联调结果**（仅供参考流程行为，不代表真实精度）：线性 6.9%，GBDT 7.2%，神经网络 11%。
  几百行样本 + 近似幂律的关系，设定正确的线性模型就是最强基线——真实数据很可能也是这样，先把线性 / GBDT 调好再上神经网络。

## 八、关于"强化学习预测价格"的路线建议

价格预测本身是**监督回归**，不需要强化学习：没有"动作"，也没有"环境反馈"。强化学习解决的是**序贯决策**：
在不确定的环境里，每一步选动作，根据奖励调整策略。变压器报价里真正适合 RL 的是**报价策略**，分三步走：

1. **阶段一（现在这套代码）**：监督模型 f(参数, 当期材料价) → 成本 / 价格区间。它是后面 RL 的"环境"。
2. **阶段二**：定义问题。
   - 状态：客户 / 市场、产品参数、模型给出的成本与区间、交期、竞品情况、历史成交价；
   - 动作：报价相对成本的加成率（离散成几档，或折扣）；
   - 奖励：中标概率 × 毛利 − 未中标的期望损失。中标概率需要一个"赢率模型"（逻辑回归即可），**前提是有成交 / 未成交记录**——这是现在最缺的数据。
3. **阶段三**：用 Gym 自定义环境 + 稳定算法（PPO / DQN；`stable-baselines3`），奖励模型直接调用阶段一的 `predict.py`。
   样本少的时候，先用 bandit / 网格搜索加成率也能拿到大部分收益，RL 是锦上添花。

另一条可行的 RL 用法是**设计优化**（在满足损耗、阻抗约束下选 D、B、J 使成本最低），但这更适合约束优化 / 贝叶斯优化，
同样以阶段一的"参数 → 耗材量"模型为核心。

## 九、目录与环境

```
ml/
├─ schema.py          字段映射：JSD / COST 单元格 → 字段名、类型、单位、分级（换模板时改这里）
├─ extract.py         ② 抽取
├─ build_dataset.py   ③ 数据集 + 特征 + 价格归一
├─ info_gain.py       ④ 信息增益 / 互信息 / 冗余
├─ train_price.py     ⑤ 训练 + 交叉验证 + 保存模型
├─ predict.py         ⑥ 预测
├─ make_synthetic.py  合成数据（按估算表同一套公式生成，仅联调用）
├─ run_demo.py / .cmd 一键联调（双击 run_demo.cmd）
├─ tests/             估计器与抽取的单元检查
├─ requirements.txt
└─ data/              raw / processed / reports / models / synthetic
```

环境：`ml\.venv`（已用本机 Python 3.12 建好，含 scikit-learn 1.9）。没有 sklearn 也能跑，只是跳过 gbdt / rf / mlp。
重建：`python -m venv .venv` 然后 `.venv\Scripts\pip install -r requirements.txt`。

```bat
cd ml
.venv\Scripts\python -X utf8 -I extract.py --input <历史计算单目录> --out data\raw\designs.csv
.venv\Scripts\python -X utf8 -I build_dataset.py                                   # 默认读 data\raw\designs.csv
.venv\Scripts\python -X utf8 -I info_gain.py
.venv\Scripts\python -X utf8 -I train_price.py                                     # 加 --target core_kg 做分解法
.venv\Scripts\python -X utf8 -I predict.py --capacity 20000 --hv 110 --lv 10.5 --uk 10.5 --load-loss 90 --no-load-loss 22 --tap-steps 8 --tap-step-pct 1.25 --neutral 110
.venv\Scripts\python -X utf8 -I tests\test_info_gain.py                            # 互信息估计器对解析解
```

## 十、已知局限

- 只适配参考文件这种模板（JSD「1YB.710」系列 + COST 表）。别的模板在 `schema.py` 的 `JSD_FIELDS` / `COST_NAME_KEYS` 里加字段即可；
  COST 表里出现没见过的材料名时，`unmapped_cost_share` 会变大提醒你。
- 只覆盖三相双绕组；三绕组、自耦、单相不在范围内。
- 组件（开关、套管…）价格默认不随时间变，除非价目表里给 `components` 指数。
- 销售参考价是工厂的"参考价"，不等于实际成交价；要预测成交价需要第四节的第 3 项数据。
