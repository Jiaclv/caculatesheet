# -*- coding: utf-8 -*-
"""带时间戳的文件快照 + 清单（SHA256），并写操作日志。

用法：
    py -3 ops/snapshot.py [标签] [--actor 姓名]

排除规则与 .gitignore 对齐：.git/、backups/、__pycache__/、.venv/、*.pkl、*.pyc、*.tmp、~$*、_probe_*.py。
快照落在 backups/snapshots/<时间戳>/，不进入版本库；清单哈希记入 logs/operations.jsonl。
"""
import argparse
import fnmatch
import json
import shutil
from datetime import datetime, timedelta, timezone
from pathlib import Path

from opslog import LOG, ROOT, append, sha256_file

CN_TZ = timezone(timedelta(hours=8))
EXCLUDE_DIRS = {".git", "backups", "__pycache__", ".venv"}
EXCLUDE_FILES = ("*.pkl", "*.pyc", "*.tmp", "~$*", "_probe_*.py")


def is_excluded(rel_parts, name):
    if any(part in EXCLUDE_DIRS for part in rel_parts):
        return True
    return any(fnmatch.fnmatch(name, pat) for pat in EXCLUDE_FILES)


def iter_files(root):
    root = Path(root)
    for path in sorted(root.rglob("*")):
        if not path.is_file():
            continue
        rel = path.relative_to(root)
        if is_excluded(rel.parts[:-1], rel.name):
            continue
        yield rel, path


def take_snapshot(root=ROOT, dest_root=None, label="", actor="unknown", log=LOG, stamp=None):
    root = Path(root)
    dest_root = Path(dest_root) if dest_root else root / "backups" / "snapshots"
    stamp = stamp or datetime.now(CN_TZ).strftime("%Y%m%d-%H%M%S")
    snap = dest_root / stamp
    if snap.exists():
        raise FileExistsError("快照目录已存在：" + str(snap))
    files = []
    for rel, path in iter_files(root):
        target = snap / "files" / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(path, target)
        st = path.stat()
        files.append({"path": rel.as_posix(), "sha256": sha256_file(path), "size": st.st_size,
                      "mtime": int(st.st_mtime)})
    manifest = {"snapshot": stamp, "label": label,
                "created": datetime.now(CN_TZ).isoformat(timespec="seconds"),
                "root": str(root), "file_count": len(files),
                "total_bytes": sum(f["size"] for f in files), "files": files}
    mpath = snap / "manifest.json"
    mpath.parent.mkdir(parents=True, exist_ok=True)
    mpath.write_text(json.dumps(manifest, ensure_ascii=False, indent=1), encoding="utf-8", newline="\n")
    entry = None
    if log is not None:
        entry = append("snapshot", actor, log=log, snapshot=stamp, label=label, file_count=len(files),
                       total_bytes=manifest["total_bytes"], manifest_sha256=sha256_file(mpath),
                       path=str(snap))
    return snap, manifest, entry


def main(argv=None):
    parser = argparse.ArgumentParser(description="生成文件快照")
    parser.add_argument("label", nargs="?", default="")
    parser.add_argument("--actor", default="unknown")
    args = parser.parse_args(argv)
    snap, manifest, entry = take_snapshot(label=args.label, actor=args.actor)
    print("快照 %s：%d 个文件，%.2f MB" % (manifest["snapshot"], manifest["file_count"],
                                           manifest["total_bytes"] / 1048576))
    print("路径：" + str(snap))
    if entry:
        print("日志 seq=%d" % entry["seq"])
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
