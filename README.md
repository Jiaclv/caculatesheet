# 变压器计算表工具链

一套变压器物料计算模板的生成器、回归门禁与数据文件。2026-12-14 起进入「阶段 1：留痕最小闭环」，方案见 `Excel导出与备份日志方案_V1.0.md`。

## 目录

| 路径 | 内容 |
|---|---|
| `scripts/` | 生成器 `build_templates.py`、`build_bom_sheet.py`、`build_estimator.py`；回归 `check_templates.py`、`check_bom_sheet.py`、`scenarios.py`；模板声明 `scripts/tpl/` |
| `变压器计算表模板集.xlsx` | 主产物，脚本生成、含公式 |
| `变压器耗材量快速估算表.xlsx`、`货物清单分析表.xlsx` | 旧估算表与商务 BOM 表 |
| `reference/` | 只读参考件：工厂 xlsm、计算单 DWG、3S 商务表 |
| `vendor/zcode-xlsx/0.2.10/` | 固化的 xlsx 依赖 |
| `ops/` | 快照、校验、操作日志与逻辑测试 |
| `logs/operations.jsonl` | 追加式操作日志（哈希链） |
| `backups/` | 快照、恢复演练与临时产物，不进版本库 |

## 工具链（2026-12-14 实测）

| 组件 | 版本 | 说明 |
|---|---|---|
| Python | 3.12.10 | 用 `py -3`；`python` 不可用 |
| openpyxl | 3.1.5 | |
| LibreOffice（系统） | 26.8.3.1 | `C:\Program Files\LibreOffice\program\soffice.com`，当前默认引擎 |
| LibreOffice（zcode 受管） | 26.8.1.1 | 仅当 PATH 上有 `zcode-soffice` 时优先 |
| Microsoft Excel | 16（COM） | 未接入 |
| git | 2.56.1 | 本地仓库，无远端，不推送 |

重算引擎由 `vendor/zcode-xlsx/0.2.10/scripts/zcode_libreoffice.py` 按 PATH 自动选择，尚未固定（方案 §7 第 3 项）。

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

# 回归检查
py -3 -X utf8 -I scripts\check_templates.py 变压器计算表模板集.xlsx reference\30074H-10M-改型.xlsm

# 快照、校验与恢复演练
py -3 ops\snapshot.py <标签> --actor <姓名>
py -3 ops\verify_snapshot.py backups\snapshots\<时间戳> --drill --live

# 操作日志
py -3 ops\opslog.py verify
py -3 ops\opslog.py tail 20
py -3 ops\opslog.py append --action manual_note --actor <姓名> --field note=内容

# 逻辑测试
py -3 ops\test_ops.py
```

## 排除项

`ml/.venv/`、`*.pkl`、`__pycache__/`、`*.pyc`、`~$*`、`*.tmp`、`_probe_*.py`、`backups/`，见 `.gitignore`。

## 已知事项

- 正式文件 `变压器计算表模板集.xlsx` 已于 2026-12-14 用固化链路重新生成的结果覆盖：「使用说明」B28、B29 的命令从 `zcode-python` 改为 `py -3`，其余 10825 个非空单元格（含 1496 条公式与 7390 个缓存数值）与覆盖前完全一致。覆盖前的版本见 git 基线提交 `91d69a5` 与快照 `backups/snapshots/20261214-143717`。
- 重算引擎未固定，见上。
- git 身份是仓库级占位 `caculatesheet-local <caculatesheet-local@localhost>`，请改成真实姓名与邮箱。
