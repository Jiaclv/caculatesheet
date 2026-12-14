# -*- coding: utf-8 -*-
"""一次性迁移：把 scripts/tpl/spec.py 的声明导出为 data/*.json。

运行前提：旧 scripts/tpl/spec.py 还在工作区（迁移并验证通过后即删除）。
历史版本可这样取回：git show <迁移前的提交>:scripts/tpl/spec.py > scripts/tpl/spec.py

脚本先写数据文件，再用 tpl.data 重新加载并与 spec 逐项比对，任何不一致都非零退出。
"""
import json
import subprocess
import sys
from dataclasses import fields as dc_fields
from datetime import datetime, timedelta, timezone
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent.parent
sys.dont_write_bytecode = True
sys.path.insert(0, str(ROOT / "scripts"))

from tpl import data, spec  # noqa: E402

DATA = ROOT / "data"
CN_TZ = timezone(timedelta(hours=8))


def write(name, obj):
    path = DATA / name
    path.write_text(json.dumps(obj, ensure_ascii=False, indent=1), encoding="utf-8", newline="\n")
    print("写出 %-20s %6d 字节" % (name, path.stat().st_size))


def template_doc(t, common):
    own = {k: v for k, v in t.p.items() if k not in common or common[k] != v}
    return {
        "tid": t.tid, "cls": t.cls, "core": t.core, "tap": t.tap,
        "title": t.title, "status": t.status, "status_note": t.status_note,
        "area_mode": t.area_mode, "temp": t.temp, "oil_round": t.oil_round, "oil_ceil": t.oil_ceil,
        "params": own,
        "warn": sorted(t.warn),
        "over": t.over,
        "comps": [dict(c) for c in t.comps],
        "anchor": [dict(zip(data.ANCHOR_FIELDS, a)) for a in t.anchor],
    }


def main():
    DATA.mkdir(parents=True, exist_ok=True)
    write("coefficients.json", {"common": spec.COMMON})
    write("templates.json", {"basic_keys": list(spec.BASIC_KEYS),
                             "templates": [template_doc(t, spec.COMMON) for t in spec.TEMPLATES]})
    write("components.json", [dict(zip(data.CATALOG_FIELDS, row)) for row in spec.CATALOG])
    write("prices.json", [dict(zip(data.PRICE_FIELDS, row)) for row in spec.PRICES])
    write("conservators.json", [dict(zip(data.CONSERVATOR_FIELDS, row)) for row in spec.CONSERVATORS])
    write("regression.json", {"cost_2010_price": spec.COST_2010_PRICE, "cost_2010_total": spec.COST_2010_TOTAL,
                              "note": "只用于回归里回放 COST 表 2010 年小计，不进默认价格表"})
    head = subprocess.run(["git", "-C", str(ROOT), "rev-parse", "HEAD"], capture_output=True, text=True).stdout.strip()
    write("manifest.json", {
        "schema_version": 1,
        "layer": "calc-data",
        "created": datetime.now(CN_TZ).isoformat(timespec="seconds"),
        "source": {"type": "migration", "from": "scripts/tpl/spec.py", "commit": head,
                   "rule": "模板 params = 共用系数里没有的键，或与共用系数取值不同的键；加载时按 {**common, **params} 合并"},
        "files": {
            "coefficients.json": "共用系数包",
            "templates.json": "模板版本：结构、状态、参数、默认覆盖、部件配置、锚点真值；basic_keys 是基本参数区的顺序",
            "components.json": "部件库",
            "prices.json": "材料价格表",
            "conservators.json": "储油柜规格",
            "regression.json": "回归用例数据",
        },
        "not_migrated": [
            "铁心数据表、硅钢片损耗表、散热器表：仍从 reference/30074H-10M-改型.xlsm 读取",
            "参数的中文名、单位、类型、来源与验证状态：仍在 blocks.py 的行定义里",
        ],
    })

    print("--- 迁移保真检查 ---")
    layer = data.load()
    ok = True

    def cmp(name, a, b):
        nonlocal ok
        if a == b:
            print("[PASS] " + name)
        else:
            ok = False
            print("[FAIL] " + name)

    cmp("COMMON", layer.common, dict(spec.COMMON))
    cmp("BASIC_KEYS", layer.basic_keys, list(spec.BASIC_KEYS))
    cmp("PRICES", layer.prices, [tuple(r) for r in spec.PRICES])
    cmp("CATALOG", layer.catalog, [tuple(r) for r in spec.CATALOG])
    cmp("CONSERVATORS", layer.conservators, [tuple(r) for r in spec.CONSERVATORS])
    cmp("COST_2010_PRICE", layer.cost_2010_price, dict(spec.COST_2010_PRICE))
    cmp("COST_2010_TOTAL", layer.cost_2010_total, spec.COST_2010_TOTAL)
    for t in spec.TEMPLATES:
        lt = layer.by_id(t.tid)
        same = all(getattr(lt, f.name) == getattr(t, f.name) for f in dc_fields(lt)) and lt.sheet == t.sheet
        cmp("模板 %s（%d 项参数 / %d 个部件 / %d 项锚点）" % (t.tid, len(lt.p), len(lt.comps), len(lt.anchor)), same, True)
    print("迁移保真：" + ("全部一致" if ok else "有差异"))
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
