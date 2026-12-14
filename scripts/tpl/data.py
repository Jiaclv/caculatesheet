# -*- coding: utf-8 -*-
"""数据层：读取 data/*.json，构造模板对象。

data/ 是模板参数、共用系数、部件库、材料价格、储油柜规格、锚点真值与回归用例的唯一来源。
本模块只做读取与结构校验，不做默认值兜底：缺文件、缺字段、多字段、类型不对、引用不到型号都抛 DataError。

尚未进数据层：铁心数据表、硅钢片损耗表、散热器表（仍在 catalog.read_tables 里从 reference 的工厂 xlsm 读取）；
参数的中文名、单位、类型、来源与验证状态（仍在 blocks.py 的行定义里）。
"""
from __future__ import annotations

import json
from dataclasses import dataclass, field
from pathlib import Path

DATA_DIR = Path(__file__).resolve().parents[2] / "data"

PRICE_FIELDS = ("material", "unit", "price_wan", "source", "note")
CATALOG_FIELDS = ("category", "model", "voltage_class", "unit", "weight_kg", "oil_kg", "price_wan", "price_source", "note")
CONSERVATOR_FIELDS = ("spec", "weight_kg", "oil_kg")
ANCHOR_FIELDS = ("name", "truth", "source", "key", "fmt")
COMP_REQUIRED = ("k", "cat", "model", "qty", "unit", "note")
COMP_OPTIONAL = ("src", "in_tank")
TEMPLATE_FIELDS = ("tid", "cls", "core", "tap", "title", "status", "status_note",
                   "area_mode", "temp", "oil_round", "oil_ceil", "params", "warn", "over", "comps", "anchor")
EXTERNAL_SRC = ("rad", "cons")      # 这两类部件的型号不在组件库：散热器查散热器表，储油柜查储油柜规格


class DataError(RuntimeError):
    """数据层结构或引用错误。"""


@dataclass
class Template:
    tid: str
    cls: int
    core: str
    tap: str
    title: str
    status: str
    status_note: str
    p: dict
    comps: list
    anchor: list
    warn: set = field(default_factory=set)
    over: dict = field(default_factory=dict)
    area_mode: str = "auto"
    temp: bool = False
    oil_round: int = 0
    oil_ceil: bool = False

    @property
    def sheet(self):
        return f"模板-{self.cls}kV"


@dataclass
class Layer:
    common: dict
    basic_keys: list
    templates: list
    prices: list
    catalog: list
    conservators: list
    cost_2010_price: dict
    cost_2010_total: float

    def by_id(self, tid):
        for t in self.templates:
            if t.tid == tid:
                return t
        raise DataError("没有这个模板：" + str(tid))


def _fail(msg):
    raise DataError(msg)


def _read(name, data_dir):
    path = Path(data_dir) / name
    if not path.is_file():
        _fail("数据层缺文件：" + str(path))
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except ValueError as exc:
        _fail(name + " 不是合法 JSON：" + str(exc))


def _rows(name, data_dir):
    rows = _read(name, data_dir)
    if not isinstance(rows, list):
        _fail(name + " 应为数组")
    return rows


def _check_row(obj, fields_, where, optional=()):
    if not isinstance(obj, dict):
        _fail(where + " 应为对象")
    missing = [f for f in fields_ if f not in obj]
    if missing:
        _fail(where + " 缺字段：" + ", ".join(missing))
    unknown = [k for k in obj if k not in fields_ and k not in optional]
    if unknown:
        _fail(where + " 有未定义字段：" + ", ".join(unknown))


def _need_str(v, where):
    if not isinstance(v, str):
        _fail(where + " 应为字符串，实际为 " + repr(v))


def _need_num(v, where, allow_none=True, allow_link=False):
    if v is None:
        if allow_none:
            return
        _fail(where + " 不能为空")
    if allow_link and v == "link":
        return
    if isinstance(v, bool) or not isinstance(v, (int, float)):
        _fail(where + " 应为数值，实际为 " + repr(v))


def _need_int(v, where):
    if isinstance(v, bool) or not isinstance(v, int):
        _fail(where + " 应为整数，实际为 " + repr(v))


def _need_bool(v, where):
    if not isinstance(v, bool):
        _fail(where + " 应为 true/false，实际为 " + repr(v))


def _load_template(raw, common, index):
    where = "templates.json[%d]" % index
    _check_row(raw, TEMPLATE_FIELDS, where)
    for f in ("tid", "core", "tap", "title", "status", "status_note", "area_mode"):
        _need_str(raw[f], where + "." + f)
    if raw["area_mode"] not in ("auto", "sf"):
        _fail(where + ".area_mode 只能是 auto 或 sf")
    _need_int(raw["cls"], where + ".cls")
    _need_bool(raw["temp"], where + ".temp")
    _need_bool(raw["oil_ceil"], where + ".oil_ceil")
    _need_int(raw["oil_round"], where + ".oil_round")
    if not isinstance(raw["params"], dict):
        _fail(where + ".params 应为对象")
    if not isinstance(raw["warn"], list) or any(not isinstance(k, str) for k in raw["warn"]):
        _fail(where + ".warn 应为字符串数组")
    if not isinstance(raw["over"], dict):
        _fail(where + ".over 应为对象")
    if not isinstance(raw["comps"], list):
        _fail(where + ".comps 应为数组")
    if not isinstance(raw["anchor"], list):
        _fail(where + ".anchor 应为数组")
    comps = []
    for i, c in enumerate(raw["comps"]):
        cw = "%s.comps[%d]" % (where, i)
        _check_row(c, COMP_REQUIRED, cw, optional=COMP_OPTIONAL)
        for f in ("k", "cat", "model", "unit", "note"):
            _need_str(c[f], cw + "." + f)
        if isinstance(c["qty"], bool) or not isinstance(c["qty"], (int, str)):
            _fail(cw + ".qty 应为整数或规则名，实际为 " + repr(c["qty"]))
        if "src" in c:
            _need_str(c["src"], cw + ".src")
        if "in_tank" in c:
            _need_bool(c["in_tank"], cw + ".in_tank")
        comps.append(dict(c))
    anchor = []
    for i, a in enumerate(raw["anchor"]):
        aw = "%s.anchor[%d]" % (where, i)
        _check_row(a, ANCHOR_FIELDS, aw)
        for f in ("name", "source", "key", "fmt"):
            _need_str(a[f], aw + "." + f)
        _need_num(a["truth"], aw + ".truth", allow_none=False)
        anchor.append(tuple(a[f] for f in ANCHOR_FIELDS))
    return Template(tid=raw["tid"], cls=raw["cls"], core=raw["core"], tap=raw["tap"], title=raw["title"],
                    status=raw["status"], status_note=raw["status_note"],
                    p={**common, **raw["params"]}, comps=comps, anchor=anchor,
                    warn=set(raw["warn"]), over=dict(raw["over"]), area_mode=raw["area_mode"],
                    temp=raw["temp"], oil_round=raw["oil_round"], oil_ceil=raw["oil_ceil"])


def validate(layer):
    """跨表引用与唯一性检查，返回问题列表（空 = 通过）。"""
    problems = []
    seen_tid, seen_cls = set(), set()
    categories = {row[0] for row in layer.catalog}
    models = {row[1] for row in layer.catalog}
    for t in layer.templates:
        where = "模板 " + t.tid
        if t.tid in seen_tid:
            problems.append(where + "：tid 重复")
        if t.cls in seen_cls:
            problems.append(where + "：电压等级重复")
        seen_tid.add(t.tid)
        seen_cls.add(t.cls)
        keys = [a[3] for a in t.anchor]
        dup = sorted({k for k in keys if keys.count(k) > 1})
        if dup:
            problems.append(where + "：锚点 key 重复 " + str(dup))
        ks = [c["k"] for c in t.comps]
        dup = sorted({k for k in ks if ks.count(k) > 1})
        if dup:
            problems.append(where + "：部件 k 重复 " + str(dup))
        for c in t.comps:
            if c.get("src") in EXTERNAL_SRC:
                continue          # 型号与重量来自散热器表 / 储油柜规格，组件库里本来就没有
            if c["cat"] not in categories:
                problems.append(where + "：部件类别不在组件库：" + c["cat"])
            if c["model"] not in models:
                problems.append(where + "：部件型号不在组件库：" + c["model"])
    mats = [row[0] for row in layer.prices]
    dup = sorted({m for m in mats if mats.count(m) > 1})
    if dup:
        problems.append("价格表物料重复：" + str(dup))
    specs = [row[0] for row in layer.conservators]
    dup = sorted({s for s in specs if specs.count(s) > 1})
    if dup:
        problems.append("储油柜规格重复：" + str(dup))
    by_model = {}
    for row in layer.catalog:
        by_model.setdefault(row[1], []).append(row)
    for model, rows in sorted(by_model.items()):
        if len(rows) > 1:
            core = {tuple(r[3:8]) for r in rows}      # 单位、单重、油重、单价、价格来源必须一致
            if len(core) > 1:
                problems.append("组件库同型号多行但数据不一致：" + model)
    return problems


def load(data_dir=DATA_DIR):
    """读取并校验数据层，返回 Layer。任何结构或引用问题都抛 DataError。"""
    data_dir = Path(data_dir)
    coeff = _read("coefficients.json", data_dir)
    if not isinstance(coeff, dict) or not isinstance(coeff.get("common"), dict):
        _fail("coefficients.json 需要 common 对象")
    common = dict(coeff["common"])
    tdoc = _read("templates.json", data_dir)
    if not isinstance(tdoc, dict) or not isinstance(tdoc.get("basic_keys"), list) or not isinstance(tdoc.get("templates"), list):
        _fail("templates.json 需要 basic_keys 与 templates")
    for k in tdoc["basic_keys"]:
        _need_str(k, "templates.json.basic_keys")
    templates = [_load_template(raw, common, i) for i, raw in enumerate(tdoc["templates"])]

    prices = []
    for i, row in enumerate(_rows("prices.json", data_dir)):
        w = "prices.json[%d]" % i
        _check_row(row, PRICE_FIELDS, w)
        for f in ("material", "unit", "source", "note"):
            _need_str(row[f], w + "." + f)
        _need_num(row["price_wan"], w + ".price_wan")
        prices.append(tuple(row[f] for f in PRICE_FIELDS))

    catalog = []
    for i, row in enumerate(_rows("components.json", data_dir)):
        w = "components.json[%d]" % i
        _check_row(row, CATALOG_FIELDS, w)
        for f in ("category", "model", "voltage_class", "unit", "price_source", "note"):
            _need_str(row[f], w + "." + f)
        _need_num(row["weight_kg"], w + ".weight_kg", allow_link=True)
        _need_num(row["oil_kg"], w + ".oil_kg", allow_link=True)
        _need_num(row["price_wan"], w + ".price_wan")
        catalog.append(tuple(row[f] for f in CATALOG_FIELDS))

    conservators = []
    for i, row in enumerate(_rows("conservators.json", data_dir)):
        w = "conservators.json[%d]" % i
        _check_row(row, CONSERVATOR_FIELDS, w)
        _need_str(row["spec"], w + ".spec")
        _need_num(row["weight_kg"], w + ".weight_kg", allow_none=False)
        _need_num(row["oil_kg"], w + ".oil_kg", allow_none=False)
        conservators.append(tuple(row[f] for f in CONSERVATOR_FIELDS))

    reg = _read("regression.json", data_dir)
    if not isinstance(reg, dict) or not isinstance(reg.get("cost_2010_price"), dict):
        _fail("regression.json 需要 cost_2010_price 对象")
    for k, v in reg["cost_2010_price"].items():
        _need_str(k, "regression.json.cost_2010_price 的键")
        _need_num(v, "regression.json.cost_2010_price." + k, allow_none=False)
    _need_num(reg.get("cost_2010_total"), "regression.json.cost_2010_total", allow_none=False)

    layer = Layer(common=common, basic_keys=list(tdoc["basic_keys"]), templates=templates,
                  prices=prices, catalog=catalog, conservators=conservators,
                  cost_2010_price=dict(reg["cost_2010_price"]), cost_2010_total=reg["cost_2010_total"])
    problems = validate(layer)
    if problems:
        _fail("数据层校验未通过：\n  " + "\n  ".join(problems))
    return layer


# 模块级名字按需加载：导入本模块不读文件，访问 COMMON / TEMPLATES 等名字时才读 data/。
# 这样迁移脚本可以先 import 本模块、写完数据文件再校验；缺文件或结构错误仍然直接抛 DataError。
_LAZY = {"COMMON": "common", "BASIC_KEYS": "basic_keys", "TEMPLATES": "templates", "PRICES": "prices",
         "CATALOG": "catalog", "CONSERVATORS": "conservators", "COST_2010_PRICE": "cost_2010_price",
         "COST_2010_TOTAL": "cost_2010_total"}
_layer = None


def _get_layer():
    global _layer
    if _layer is None:
        _layer = load()
    return _layer


def __getattr__(name):
    if name in _LAZY:
        return getattr(_get_layer(), _LAZY[name])
    raise AttributeError("module " + __name__ + " has no attribute " + name)


def by_id(tid):
    return _get_layer().by_id(tid)
