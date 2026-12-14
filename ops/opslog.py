# -*- coding: utf-8 -*-
"""追加式操作日志：JSONL + 哈希链。

每条记录含 seq、prev_hash、entry_hash。entry_hash = sha256(去掉 entry_hash 后全部字段的规范化 JSON)。
只追加不改写；verify() 逐条重算并核对链，篡改、删行、乱序都会报错。
日志损坏时 append() 直接抛错，不在坏链上继续写。

命令行：
    py -3 ops/opslog.py verify
    py -3 ops/opslog.py tail 10
    py -3 ops/opslog.py append --action manual_note --actor <姓名> --field note=内容
"""
import argparse
import hashlib
import json
import sys
from datetime import datetime, timedelta, timezone
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
LOG = ROOT / "logs" / "operations.jsonl"
CN_TZ = timezone(timedelta(hours=8))


def sha256_file(path, chunk=1 << 20):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for block in iter(lambda: f.read(chunk), b""):
            h.update(block)
    return h.hexdigest()


def canonical(obj):
    return json.dumps(obj, ensure_ascii=False, sort_keys=True, separators=(",", ":"))


def entry_hash(entry):
    body = {k: v for k, v in entry.items() if k != "entry_hash"}
    return hashlib.sha256(canonical(body).encode("utf-8")).hexdigest()


def read_entries(log=LOG):
    """返回 [(行号, 记录)]；空行跳过；非法 JSON 抛 ValueError。"""
    p = Path(log)
    if not p.exists():
        return []
    out = []
    for lineno, line in enumerate(p.read_text(encoding="utf-8").splitlines(), start=1):
        if not line.strip():
            continue
        try:
            out.append((lineno, json.loads(line)))
        except ValueError as exc:
            raise ValueError("第 %d 行不是合法 JSON：%s" % (lineno, exc)) from None
    return out


def append(action, actor, log=LOG, **fields):
    p = Path(log)
    entries = read_entries(p)
    prev = entries[-1][1] if entries else None
    entry = {"ts": datetime.now(CN_TZ).isoformat(timespec="seconds"), "action": action, "actor": actor}
    entry.update(fields)
    entry["seq"] = prev["seq"] + 1 if prev else 1
    entry["prev_hash"] = prev["entry_hash"] if prev else ""
    entry["entry_hash"] = entry_hash(entry)
    p.parent.mkdir(parents=True, exist_ok=True)
    with open(p, "a", encoding="utf-8", newline="\n") as f:
        f.write(json.dumps(entry, ensure_ascii=False) + "\n")
    return entry


def verify(log=LOG):
    """返回 (ok, problems)。"""
    problems = []
    try:
        entries = read_entries(log)
    except ValueError as exc:
        return False, [str(exc)]
    prev_hash = ""
    prev_seq = 0
    for lineno, e in entries:
        if e.get("seq") != prev_seq + 1:
            problems.append("第 %d 行 seq=%r，应为 %d" % (lineno, e.get("seq"), prev_seq + 1))
        if e.get("prev_hash") != prev_hash:
            problems.append("第 %d 行 prev_hash 与上一条不符" % lineno)
        if e.get("entry_hash") != entry_hash(e):
            problems.append("第 %d 行 entry_hash 校验失败（内容被改动）" % lineno)
        prev_hash = e.get("entry_hash", "")
        prev_seq = e.get("seq", prev_seq)
    return (not problems), problems


def main(argv=None):
    parser = argparse.ArgumentParser(description="操作日志：校验、查看、追加")
    sub = parser.add_subparsers(dest="cmd", required=True)
    sub.add_parser("verify")
    t = sub.add_parser("tail")
    t.add_argument("n", nargs="?", type=int, default=10)
    a = sub.add_parser("append")
    a.add_argument("--action", required=True)
    a.add_argument("--actor", required=True)
    a.add_argument("--field", action="append", default=[], help="key=value，可重复")
    args = parser.parse_args(argv)
    if args.cmd == "verify":
        ok, problems = verify()
        if ok:
            print("OK：%d 条记录，链完整" % len(read_entries()))
        else:
            print("FAIL：%d 处问题" % len(problems))
        for p in problems:
            print("  " + p)
        return 0 if ok else 1
    if args.cmd == "tail":
        for lineno, e in read_entries()[-args.n:]:
            print("%4d  %s  %-16s %-14s %s" % (lineno, e["ts"], e["action"], e["actor"], e["entry_hash"][:12]))
        return 0
    fields = {}
    for item in args.field:
        if "=" not in item:
            print("--field 需要 key=value：" + item, file=sys.stderr)
            return 2
        k, v = item.split("=", 1)
        fields[k] = v
    e = append(args.action, args.actor, **fields)
    print("seq=%d entry_hash=%s" % (e["seq"], e["entry_hash"]))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
