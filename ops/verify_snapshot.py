# -*- coding: utf-8 -*-
"""校验快照完整性，可选恢复演练与现网比对。

用法：
    py -3 ops/verify_snapshot.py <快照目录> [--drill] [--live]

--drill  把快照恢复到 backups/drill/<快照号>/ 并对恢复结果重新校验（真实恢复演练）。
--live   把快照与当前工作区比对，列出已变更、已缺失、新增的文件（仅提示，不判失败）。
退出码：0 = 快照自身一致；1 = 有问题；2 = 参数或目录错误。
"""
import argparse
import json
import shutil
import sys
from pathlib import Path

from opslog import ROOT, sha256_file
from snapshot import iter_files


def load_manifest(snap):
    mpath = Path(snap) / "manifest.json"
    if not mpath.is_file():
        raise FileNotFoundError("缺少 manifest.json：" + str(mpath))
    return json.loads(mpath.read_text(encoding="utf-8"))


def verify_against(manifest, files_root):
    """核对 files_root 下的文件与清单是否一致，返回 problems 列表。"""
    files_root = Path(files_root)
    problems = []
    listed = set()
    for f in manifest["files"]:
        listed.add(f["path"])
        p = files_root / f["path"]
        if not p.is_file():
            problems.append("缺失：" + f["path"])
            continue
        if p.stat().st_size != f["size"]:
            problems.append("大小不符：" + f["path"])
        elif sha256_file(p) != f["sha256"]:
            problems.append("哈希不符：" + f["path"])
    actual = {rel.as_posix() for rel, _ in iter_files(files_root)} if files_root.is_dir() else set()
    for extra in sorted(actual - listed):
        problems.append("多出未登记文件：" + extra)
    if manifest.get("file_count") != len(manifest["files"]):
        problems.append("清单 file_count 与条目数不符")
    if manifest.get("total_bytes") != sum(f["size"] for f in manifest["files"]):
        problems.append("清单 total_bytes 与条目合计不符")
    return problems


def verify_snapshot(snap):
    manifest = load_manifest(snap)
    return verify_against(manifest, Path(snap) / "files"), manifest


def restore_drill(snap, drill_root=None):
    snap = Path(snap)
    manifest = load_manifest(snap)
    drill_root = Path(drill_root) if drill_root else ROOT / "backups" / "drill"
    target = drill_root / manifest["snapshot"]
    if target.exists():
        shutil.rmtree(target)
    target.parent.mkdir(parents=True, exist_ok=True)
    shutil.copytree(snap / "files", target)
    return target, verify_against(manifest, target)


def diff_live(snap, live_root=ROOT):
    """返回 (changed, missing, extra)。"""
    manifest = load_manifest(snap)
    live_root = Path(live_root)
    changed, missing = [], []
    listed = set()
    for f in manifest["files"]:
        listed.add(f["path"])
        p = live_root / f["path"]
        if not p.is_file():
            missing.append(f["path"])
        elif sha256_file(p) != f["sha256"]:
            changed.append(f["path"])
    extra = sorted({rel.as_posix() for rel, _ in iter_files(live_root)} - listed)
    return changed, missing, extra


def main(argv=None):
    parser = argparse.ArgumentParser(description="校验快照")
    parser.add_argument("snapshot")
    parser.add_argument("--drill", action="store_true")
    parser.add_argument("--live", action="store_true")
    args = parser.parse_args(argv)
    try:
        problems, manifest = verify_snapshot(args.snapshot)
    except (FileNotFoundError, ValueError) as exc:
        print("错误：" + str(exc), file=sys.stderr)
        return 2
    print("快照 %s：%d 个文件，%.2f MB" % (manifest["snapshot"], manifest["file_count"],
                                           manifest["total_bytes"] / 1048576))
    if problems:
        print("FAIL：%d 处问题" % len(problems))
    else:
        print("OK：清单与文件完全一致")
    for p in problems[:50]:
        print("  " + p)
    if args.drill:
        target, drill_problems = restore_drill(args.snapshot)
        print("恢复演练 → %s：%s" % (target, "OK" if not drill_problems else "FAIL %d 处" % len(drill_problems)))
        for p in drill_problems[:50]:
            print("  " + p)
        problems = problems + drill_problems
    if args.live:
        changed, missing, extra = diff_live(args.snapshot)
        print("与当前工作区比对：变更 %d、缺失 %d、新增 %d" % (len(changed), len(missing), len(extra)))
        for label, items in (("变更", changed), ("缺失", missing), ("新增", extra)):
            for item in items[:30]:
                print("  %s：%s" % (label, item))
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())
