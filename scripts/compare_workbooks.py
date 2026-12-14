# -*- coding: utf-8 -*-
"""逐格比对两个工作簿：公式与文本必须完全相等，缓存数值按相对容差比较。

用法：py -3 scripts/compare_workbooks.py A.xlsx B.xlsx [--tol 1e-9]
退出码：0 = 无差异；1 = 有差异；2 = 文件打不开。
用于「重新生成后与现有文件是否一致」这类验收。
"""
import argparse
import sys

import openpyxl


def compare(a_path, b_path, tol=1e-9):
    A = openpyxl.load_workbook(a_path, data_only=False)
    Av = openpyxl.load_workbook(a_path, data_only=True)
    B = openpyxl.load_workbook(b_path, data_only=False)
    Bv = openpyxl.load_workbook(b_path, data_only=True)
    stats = {"cells": 0, "formulas": 0, "numeric_cached": 0, "text_cached": 0}
    diffs = []
    if A.sheetnames != B.sheetnames:
        diffs.append(("-", "-", "sheetnames", A.sheetnames, B.sheetnames))
    for name in A.sheetnames:
        if name not in B.sheetnames:
            continue
        wa, wav, wb, wbv = A[name], Av[name], B[name], Bv[name]
        if len(wa.merged_cells.ranges) != len(wb.merged_cells.ranges):
            diffs.append((name, "-", "merged", len(wa.merged_cells.ranges), len(wb.merged_cells.ranges)))
        if len(wa.data_validations.dataValidation) != len(wb.data_validations.dataValidation):
            diffs.append((name, "-", "dv", len(wa.data_validations.dataValidation),
                          len(wb.data_validations.dataValidation)))
        for r in range(1, max(wa.max_row, wb.max_row) + 1):
            for c in range(1, max(wa.max_column, wb.max_column) + 1):
                ca, cb = wa.cell(row=r, column=c), wb.cell(row=r, column=c)
                va, vb = ca.value, cb.value
                if va is None and vb is None:
                    continue
                stats["cells"] += 1
                if isinstance(va, str) and va.startswith("="):
                    stats["formulas"] += 1
                if va != vb:
                    diffs.append((name, ca.coordinate, "formula/text", repr(va)[:100], repr(vb)[:100]))
                    continue
                xa = wav.cell(row=r, column=c).value
                xb = wbv.cell(row=r, column=c).value
                if isinstance(xa, (int, float)) and isinstance(xb, (int, float)) and not isinstance(xa, bool):
                    stats["numeric_cached"] += 1
                    if abs(xa - xb) > tol * max(1.0, abs(xa)):
                        diffs.append((name, ca.coordinate, "value", xa, xb))
                else:
                    stats["text_cached"] += 1
                    if xa != xb:
                        diffs.append((name, ca.coordinate, "cached", repr(xa)[:60], repr(xb)[:60]))
    return stats, diffs


def main(argv=None):
    parser = argparse.ArgumentParser(description="逐格比对两个工作簿")
    parser.add_argument("a")
    parser.add_argument("b")
    parser.add_argument("--tol", type=float, default=1e-9)
    args = parser.parse_args(argv)
    try:
        stats, diffs = compare(args.a, args.b, args.tol)
    except Exception as exc:          # 文件打不开或结构异常
        print("错误：" + str(exc), file=sys.stderr)
        return 2
    print("A: " + args.a)
    print("B: " + args.b)
    print("比对统计: " + str(stats))
    print("差异数: %d" % len(diffs))
    for d in diffs[:80]:
        print("  ", d)
    if len(diffs) > 80:
        print("  … 另有 %d 处" % (len(diffs) - 80))
    return 1 if diffs else 0


if __name__ == "__main__":
    raise SystemExit(main())
