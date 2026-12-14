# 变压器计算表工具链

一套变压器物料计算模板的生成器、回归门禁与数据层。方案见 `Excel导出与备份日志方案_V1.0.md`；阶段 1（留痕闭环）与阶段 2（数据层迁移）已完成。

## 目录

| 路径 | 内容 |
|---|---|
| `data/` | 数据层：模板参数、共用系数、部件库、材料价格、储油柜规格、锚点真值、回归用例 |
| `scripts/` | 生成器 `build_templates.py`、`build_bom_sheet.py`、`build_estimator.py`；回归 `check_templates.py`、`check_bom_sheet.py`、`scenarios.py`；数据层加载器 `tpl/data.py`；比对 `compare_workbooks.py`；测试 `test_data_layer.py`；一次性迁移 `migrations/` |
| `变压器计算表模板集.xlsx` | 主产物，脚本生成、含公式 |
| `变压器耗材量快速估算表.xlsx`、`货物清单分析表.xlsx` | 旧估算表与商务 BOM 表 |
| `reference/` | 只读参考件：工厂 xlsm、计算单 DWG、3S 商务表 |
| `vendor/zcode-xlsx/0.2.10/` | 固化的 xlsx 依赖 |
| `ops/` | 快照、校验、操作日志与逻辑测试 |
| `logs/operations.jsonl` | 追加式操作日志（哈希链） |
| `backups/` | 快照、恢复演练与临时产物，不进版本库 |

## 数据层

`data/` 是模板参数、共用系数、部件库、材料价格、储油柜规格、锚点真值与回归用例的唯一来源，由 `scripts/tpl/data.py` 读取并校验。

| 文件 | 内容 |
|---|---|
| `coefficients.json` | 共用系数包（三张模板共享） |
| `templates.json` | 模板版本：结构、状态、参数、默认覆盖、部件配置、锚点真值；`basic_keys` 是基本参数区顺序 |
| `components.json` | 部件库（48 行） |
| `prices.json` | 材料价格表（11 行） |
| `conservators.json` | 储油柜规格（11 行） |
| `regression.json` | 回归用例数据（COST 2010 价格与合计） |
| `manifest.json` | 清单、迁移来源与尚未迁入的内容 |

规则：

- 模板参数 = 共用系数包 + 模板自有参数，同名键以模板为准（`{**common, **params}`）。
- 加载不做兜底：缺文件、缺字段、多字段、类型不对、锚点 key 重复、部件型号不在组件库，都直接抛 `DataError`。
- 散热器（`src=rad`）与储油柜（`src=cons`）的型号和重量来自散热器表与储油柜规格，不在组件库里，校验时跳过。
- 改数据的流程：改 `data/*.json` → 重新生成到临时文件 → `compare_workbooks.py` 与正式文件比对 → `check_templates.py` 回归 → 确认后再覆盖正式文件。

尚未进数据层：铁心数据表、硅钢片损耗表、散热器表（仍从 `reference/30074H-10M-改型.xlsm` 读取）；参数的中文名、单位、类型、来源与验证状态（仍在 `blocks.py` 的行定义里）。

## 工具链（2026-12-14 实测）

| 组件 | 版本 | 说明 |
|---|---|---|
| Python | 3.12.10 | 用 `py -3`；`python` 不可用 |
| openpyxl | 3.1.5 | |
| LibreOffice（系统） | 26.8.3.1 | `C:\Program Files\LibreOffice\program\soffice.com`，当前默认引擎 |
| LibreOffice（zcode 受管） | 26.8.1.1 | 仅当 PATH 上有 `zcode-soffice` 时优先 |
| Microsoft Excel | 16（COM） | 未接入 |
| git | 2.56.1 | 远端 `origin` = github.com/Jiaclv/caculatesheet（公开） |

重算引擎由 `vendor/zcode-xlsx/0.2.10/scripts/zcode_libreoffice.py` 按 PATH 自动选择，尚未固定（方案 §7 第 3 项）。两套引擎对模板集重算的结果经比对零差异。

## 固化依赖

`vendor/zcode-xlsx/0.2.10/` 按 zcode 插件原始目录结构复制 11 个文件，哈希与来源一致。

来源：`C:\Users\admin\.zcode\cli\plugins\cache\zcode-plugins-official\spreadsheets\0.2.10\`（`skills\xlsx` 与 `scripts` 两处）。

| 文件 | SHA256 前 16 位 |
|---|---|
| `skills/xlsx/xlsx.py` | 9466198577229EC8 |
| `skills/xlsx/templates/base.py` | 02ADACE10850A811 |
| `skills/xlsx/templates/palettes.py` | 834C95D46FEED0CA |
| `skills/xlsx/LICENSE.txt` | A14E8D7DC01E3612 |
| `scripts/zcode_libreoffice.py` | CC1675613547515C |
| `scripts/libreoffice-profile/user/registrymodifications.xcu` | 9AD5C5336903558E |
| `scripts/libreoffice-profile/user/basic/dialog.xlc` | AE9B3A910C59B90F |
| `scripts/libreoffice-profile/user/basic/script.xlc` | AE9B3A910C59B90F |
| `scripts/libreoffice-profile/user/basic/Standard/dialog.xlb` | 5DF2C1FE883807C9 |
| `scripts/libreoffice-profile/user/basic/Standard/script.xlb` | 5950EC51C5FE3B8D |
| `scripts/libreoffice-profile/user/basic/Standard/ZCode.xba` | 80C0A781F6C9EDA4 |

插件升级后需重新固化并重跑回归。

## 常用命令

```powershell
# 重新生成模板集（先输出到临时文件，确认后再覆盖正式文件）
py -3 -X utf8 -I scripts\build_templates.py reference\30074H-10M-改型.xlsm backups\regen.xlsx

# 与正式文件逐格比对
py -3 scripts\compare_workbooks.py 变压器计算表模板集.xlsx backups\regen.xlsx

# 回归检查
py -3 -X utf8 -I scripts\check_templates.py 变压器计算表模板集.xlsx reference\30074H-10M-改型.xlsm

# 逻辑测试
py -3 ops\test_ops.py
py -3 -X utf8 scripts\test_data_layer.py

# 快照、校验与恢复演练
py -3 ops\snapshot.py <标签> --actor <姓名>
py -3 ops\verify_snapshot.py backups\snapshots\<时间戳> --drill --live

# 操作日志
py -3 ops\opslog.py verify
py -3 ops\opslog.py tail 20
py -3 ops\opslog.py append --action manual_note --actor <姓名> --field note=内容
```

## 排除项

`ml/.venv/`、`*.pkl`、`__pycache__/`、`*.pyc`、`~$*`、`*.tmp`、`_probe_*.py`、`backups/`，见 `.gitignore`。

## 已知事项

- 重算引擎未固定，见上。
- 提交身份为 `Jiaclv <180915220+Jiaclv@users.noreply.github.com>`；远端仓库是公开的。
