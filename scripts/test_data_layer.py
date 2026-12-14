# -*- coding: utf-8 -*-
"""数据层逻辑测试：真实数据能加载且通过校验；各类结构错误必须抛 DataError，不做兜底。

用法：py -3 -X utf8 scripts/test_data_layer.py
"""
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
sys.dont_write_bytecode = True
sys.path.insert(0, str(HERE))

from tpl import data  # noqa: E402


class RealDataTests(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.layer = data.load()

    def test_01_counts(self):
        self.assertEqual([t.tid for t in self.layer.templates], ["T35", "T110", "T220"])
        self.assertEqual(len(self.layer.prices), 11)
        self.assertEqual(len(self.layer.catalog), 48)
        self.assertEqual(len(self.layer.conservators), 11)
        self.assertEqual(self.layer.cost_2010_total, 67.6272)

    def test_02_row_shapes_are_tuples(self):
        self.assertTrue(all(isinstance(r, tuple) and len(r) == 5 for r in self.layer.prices))
        self.assertTrue(all(isinstance(r, tuple) and len(r) == 9 for r in self.layer.catalog))
        self.assertTrue(all(isinstance(r, tuple) and len(r) == 3 for r in self.layer.conservators))
        for t in self.layer.templates:
            self.assertTrue(all(isinstance(a, tuple) and len(a) == 5 for a in t.anchor))
            self.assertIsInstance(t.warn, set)
            self.assertIsInstance(t.over, dict)

    def test_03_every_template_carries_common_coefficients(self):
        for t in self.layer.templates:
            self.assertTrue(set(self.layer.common).issubset(t.p), t.tid)

    def test_04_by_id(self):
        self.assertEqual(self.layer.by_id("T220").sheet, "模板-220kV")
        with self.assertRaises(data.DataError):
            self.layer.by_id("T500")

    def test_05_validate_clean(self):
        self.assertEqual(data.validate(self.layer), [])

    def test_06_module_level_names(self):
        self.assertEqual(len(data.TEMPLATES), 3)
        self.assertEqual(len(data.CATALOG), 48)
        self.assertEqual(len(data.PRICES), 11)
        self.assertEqual(len(data.CONSERVATORS), 11)
        self.assertEqual(data.COST_2010_TOTAL, 67.6272)
        self.assertTrue(set(data.BASIC_KEYS).issubset(data.by_id("T35").p))
        with self.assertRaises(AttributeError):
            data.NOT_A_NAME

    def test_07_manifest_matches_files_on_disk(self):
        manifest = json.loads((ROOT / "data" / "manifest.json").read_text(encoding="utf-8"))
        for name in manifest["files"]:
            self.assertTrue((ROOT / "data" / name).is_file(), name)
        on_disk = {p.name for p in (ROOT / "data").glob("*.json")} - {"manifest.json"}
        self.assertEqual(on_disk, set(manifest["files"]))


class BrokenDataTests(unittest.TestCase):
    """复制真实数据到临时目录，逐项破坏，确认加载器报错而不是兜底。"""

    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="data_test_"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.dir = self.tmp / "data"
        shutil.copytree(ROOT / "data", self.dir)

    def edit(self, name, fn):
        path = self.dir / name
        doc = json.loads(path.read_text(encoding="utf-8"))
        fn(doc)
        path.write_text(json.dumps(doc, ensure_ascii=False), encoding="utf-8")

    def expect_error(self, needle):
        with self.assertRaises(data.DataError) as ctx:
            data.load(self.dir)
        self.assertIn(needle, str(ctx.exception))

    def test_01_missing_file(self):
        (self.dir / "prices.json").unlink()
        self.expect_error("prices.json")

    def test_02_invalid_json(self):
        (self.dir / "components.json").write_text("{", encoding="utf-8")
        self.expect_error("不是合法 JSON")

    def test_03_missing_field(self):
        self.edit("prices.json", lambda d: d[0].pop("unit"))
        self.expect_error("缺字段")

    def test_04_unknown_field(self):
        self.edit("prices.json", lambda d: d[0].update(price=1.0))
        self.expect_error("未定义字段")

    def test_05_wrong_type(self):
        self.edit("prices.json", lambda d: d[0].update(price_wan="1.2"))
        self.expect_error("应为数值")

    def test_06_duplicate_tid(self):
        self.edit("templates.json", lambda d: d["templates"].append(dict(d["templates"][0])))
        self.expect_error("tid 重复")

    def test_07_model_not_in_catalog(self):
        self.edit("templates.json", lambda d: d["templates"][0]["comps"][0].update(model="不存在的型号"))
        self.expect_error("部件型号不在组件库")

    def test_08_category_not_in_catalog(self):
        self.edit("templates.json", lambda d: d["templates"][0]["comps"][0].update(cat="不存在的类别"))
        self.expect_error("部件类别不在组件库")

    def test_09_duplicate_anchor_key(self):
        self.edit("templates.json", lambda d: d["templates"][0]["anchor"].append(dict(d["templates"][0]["anchor"][0])))
        self.expect_error("锚点 key 重复")

    def test_10_inconsistent_duplicate_model(self):
        def fn(d):
            rows = [r for r in d if r["model"] == "BRDLW-126/630-4"]
            rows[0]["price_wan"] = 9.99
        self.edit("components.json", fn)
        self.expect_error("同型号多行但数据不一致")

    def test_11_duplicate_material(self):
        self.edit("prices.json", lambda d: d.append(dict(d[0])))
        self.expect_error("物料重复")

    def test_12_bad_area_mode(self):
        self.edit("templates.json", lambda d: d["templates"][0].update(area_mode="x"))
        self.expect_error("area_mode")

    def test_13_external_src_skips_catalog_check(self):
        def fn(d):
            for t in d["templates"]:
                for c in t["comps"]:
                    if c.get("src") == "rad":
                        c["model"] = "PC-9999-99片"      # 散热器型号只在散热器表里，改它不应报错
        self.edit("templates.json", fn)
        data.load(self.dir)


if __name__ == "__main__":
    unittest.main(verbosity=2)
