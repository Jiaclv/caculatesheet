# -*- coding: utf-8 -*-
"""留痕工具的逻辑测试。全部在临时目录里跑，不触碰真实工作区。

用法：py -3 ops/test_ops.py
"""
import hashlib
import json
import shutil
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE))

import opslog
import snapshot as snap
import verify_snapshot as vs

REPO = HERE.parent
EXPECTED = {"a.txt", "sub/b.txt", "中文名称.xlsx", "empty.dat", "ml/keep.csv", "logs/operations.jsonl"}


def build_tree(root):
    """造一棵带边界情况的小树：中文名、空文件、应被排除的各类文件。"""
    root = Path(root)
    files = {
        "a.txt": "alpha\n",
        "sub/b.txt": "beta\n",
        "中文名称.xlsx": "not really a workbook\n",
        "empty.dat": "",
        "ml/keep.csv": "x,y\n1,2\n",
        "ml/.venv/Scripts/python.exe": "binary-ish",
        "ml/data/models/price.pkl": "model",
        "scripts/__pycache__/x.cpython-312.pyc": "bytecode",
        "~$lock.xlsx": "lock",
        "_probe_tmp.py": "print(1)\n",
        ".git/config": "[core]\n",
        "backups/snapshots/old/files/a.txt": "old\n",
        "logs/operations.jsonl": "",
    }
    for rel, text in files.items():
        p = root / rel
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(text, encoding="utf-8", newline="\n")
    return root


class SnapshotTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="ops_test_"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.root = build_tree(self.tmp / "tree")
        self.dest = self.tmp / "snaps"
        self.log = self.tmp / "log.jsonl"

    def take(self, stamp="20261214-000000"):
        return snap.take_snapshot(root=self.root, dest_root=self.dest, label="t", actor="tester",
                                  log=self.log, stamp=stamp)

    def test_01_copies_expected_and_excludes_rest(self):
        _, manifest, _ = self.take()
        self.assertEqual({f["path"] for f in manifest["files"]}, EXPECTED)

    def test_02_manifest_hashes_sizes_totals(self):
        snapdir, manifest, _ = self.take()
        for f in manifest["files"]:
            src = self.root / f["path"]
            copy = snapdir / "files" / f["path"]
            self.assertEqual(f["sha256"], opslog.sha256_file(src))
            self.assertEqual(f["size"], src.stat().st_size)
            self.assertEqual(copy.read_bytes(), src.read_bytes())
        self.assertEqual(manifest["file_count"], len(manifest["files"]))
        self.assertEqual(manifest["total_bytes"], sum(f["size"] for f in manifest["files"]))

    def test_03_verify_ok_then_detects_tamper(self):
        snapdir, _, _ = self.take()
        problems, _ = vs.verify_snapshot(snapdir)
        self.assertEqual(problems, [])
        victim = snapdir / "files" / "a.txt"
        victim.write_text("alphb\n", encoding="utf-8", newline="\n")                  # 同长度篡改 → 只能靠哈希发现
        problems, _ = vs.verify_snapshot(snapdir)
        self.assertTrue(any("哈希不符" in p and "a.txt" in p for p in problems), problems)
        victim.write_text("tampered and longer\n", encoding="utf-8", newline="\n")   # 长度变化 → 先报大小不符
        problems, _ = vs.verify_snapshot(snapdir)
        self.assertTrue(any("大小不符" in p and "a.txt" in p for p in problems), problems)
        victim.unlink()
        problems, _ = vs.verify_snapshot(snapdir)
        self.assertTrue(any("缺失" in p and "a.txt" in p for p in problems), problems)
        extra = snapdir / "files" / "sub" / "zz.txt"
        extra.write_text("x", encoding="utf-8")
        problems, _ = vs.verify_snapshot(snapdir)
        self.assertTrue(any("多出未登记文件" in p and "zz.txt" in p for p in problems), problems)

    def test_04_manifest_self_consistency_is_checked(self):
        snapdir, _, _ = self.take()
        mpath = snapdir / "manifest.json"
        m = json.loads(mpath.read_text(encoding="utf-8"))
        m["total_bytes"] += 1
        mpath.write_text(json.dumps(m, ensure_ascii=False), encoding="utf-8")
        problems, _ = vs.verify_snapshot(snapdir)
        self.assertTrue(any("total_bytes" in p for p in problems), problems)

    def test_05_restore_drill_reproduces_files(self):
        snapdir, manifest, _ = self.take()
        target, problems = vs.restore_drill(snapdir, drill_root=self.tmp / "drill")
        self.assertEqual(problems, [])
        for f in manifest["files"]:
            self.assertEqual((target / f["path"]).read_bytes(), (self.root / f["path"]).read_bytes())
        self.assertEqual(target.name, manifest["snapshot"])

    def test_06_two_snapshots_of_same_tree_are_identical(self):
        _, m1, _ = self.take("20261214-000001")
        _, m2, _ = self.take("20261214-000002")
        self.assertEqual(m1["files"], m2["files"])
        self.assertEqual(m1["total_bytes"], m2["total_bytes"])

    def test_07_duplicate_stamp_refuses(self):
        self.take("20261214-000003")
        with self.assertRaises(FileExistsError):
            self.take("20261214-000003")

    def test_08_empty_file_and_unicode_name(self):
        snapdir, manifest, _ = self.take()
        by_path = {f["path"]: f for f in manifest["files"]}
        self.assertEqual(by_path["empty.dat"]["size"], 0)
        self.assertTrue((snapdir / "files" / "中文名称.xlsx").is_file())
        self.assertEqual(by_path["中文名称.xlsx"]["sha256"], opslog.sha256_file(self.root / "中文名称.xlsx"))

    def test_09_snapshot_writes_log_entry(self):
        _, manifest, entry = self.take()
        self.assertEqual(entry["action"], "snapshot")
        self.assertEqual(entry["file_count"], manifest["file_count"])
        ok, problems = opslog.verify(self.log)
        self.assertTrue(ok, problems)


class LogTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="ops_log_"))
        self.addCleanup(shutil.rmtree, self.tmp, ignore_errors=True)
        self.log = self.tmp / "operations.jsonl"

    def test_01_chain_and_sequence(self):
        e1 = opslog.append("a", "tester", log=self.log, n=1)
        e2 = opslog.append("b", "tester", log=self.log, n=2)
        e3 = opslog.append("c", "tester", log=self.log, n=3)
        self.assertEqual([e1["seq"], e2["seq"], e3["seq"]], [1, 2, 3])
        self.assertEqual(e1["prev_hash"], "")
        self.assertEqual(e2["prev_hash"], e1["entry_hash"])
        self.assertEqual(e3["prev_hash"], e2["entry_hash"])
        ok, problems = opslog.verify(self.log)
        self.assertTrue(ok, problems)

    def test_02_append_only_keeps_prefix(self):
        opslog.append("a", "tester", log=self.log)
        before = self.log.read_bytes()
        opslog.append("b", "tester", log=self.log)
        after = self.log.read_bytes()
        self.assertTrue(after.startswith(before))
        self.assertEqual(after.count(b"\n"), 2)

    def test_03_detects_field_tamper(self):
        opslog.append("a", "tester", log=self.log, amount=1)
        opslog.append("b", "tester", log=self.log, amount=2)
        lines = self.log.read_text(encoding="utf-8").splitlines()
        rec = json.loads(lines[0])
        rec["amount"] = 99
        lines[0] = json.dumps(rec, ensure_ascii=False)
        self.log.write_text("\n".join(lines) + "\n", encoding="utf-8")
        ok, problems = opslog.verify(self.log)
        self.assertFalse(ok)
        self.assertTrue(any("entry_hash" in p for p in problems), problems)

    def test_04_detects_deleted_line(self):
        for i in range(3):
            opslog.append("a%d" % i, "tester", log=self.log)
        lines = self.log.read_text(encoding="utf-8").splitlines()
        del lines[1]
        self.log.write_text("\n".join(lines) + "\n", encoding="utf-8")
        ok, problems = opslog.verify(self.log)
        self.assertFalse(ok)
        self.assertTrue(any("seq" in p for p in problems), problems)

    def test_05_detects_broken_tail_and_refuses_append(self):
        opslog.append("a", "tester", log=self.log)
        with open(self.log, "a", encoding="utf-8") as f:
            f.write("{")
        ok, problems = opslog.verify(self.log)
        self.assertFalse(ok)
        self.assertTrue(any("不是合法 JSON" in p for p in problems), problems)
        with self.assertRaises(ValueError):
            opslog.append("c", "tester", log=self.log)

    def test_06_hash_covers_all_fields_except_itself(self):
        e = opslog.append("a", "tester", log=self.log, k="v")
        body = {k: v for k, v in e.items() if k != "entry_hash"}
        expect = hashlib.sha256(opslog.canonical(body).encode("utf-8")).hexdigest()
        self.assertEqual(e["entry_hash"], expect)


class ToolchainTests(unittest.TestCase):
    def test_01_vendored_files_exist(self):
        base = REPO / "vendor" / "zcode-xlsx" / "0.2.10"
        for rel in ("skills/xlsx/xlsx.py", "skills/xlsx/templates/base.py",
                    "skills/xlsx/templates/palettes.py", "scripts/zcode_libreoffice.py",
                    "scripts/libreoffice-profile/user/basic/Standard/ZCode.xba"):
            self.assertTrue((base / rel).is_file(), rel)

    def test_02_no_hardcoded_zcode_paths_in_scripts(self):
        for p in sorted((REPO / "scripts").glob("*.py")):
            text = p.read_text(encoding="utf-8")
            self.assertNotIn(".zcode", text, p.name)
            self.assertNotIn("zcode-python", text, p.name)

    def test_03_scripts_point_at_vendored_copy(self):
        for name in ("build_templates.py", "check_templates.py", "build_estimator.py",
                     "build_bom_sheet.py", "scenarios.py"):
            text = (REPO / "scripts" / name).read_text(encoding="utf-8")
            self.assertIn("zcode-xlsx", text, name)
        self.assertIn("b.XLSX_PY", (REPO / "scripts" / "check_bom_sheet.py").read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main(verbosity=2)
