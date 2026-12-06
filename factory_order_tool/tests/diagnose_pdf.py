"""采购单 PDF 解析诊断（开发期工具，不进打包）。

拿到客户原 PDF 后用它确认漏项发生在哪一层:
    python tests/diagnose_pdf.py 久益11-16.pdf [--seq 7,8,9,10,11,12]

输出:
  1. 每页表格路径识别到的项次，以及"项次列为空但料号列以 YY 开头"的孤儿主行
  2. 每页纯文本里能匹配到的兜底锚点项次
  3. parse_purchase_order 最终结果 + 自检告警
  4. --seq 指定项次的完整字段
"""
import argparse
import os
import sys

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

import pdfplumber  # noqa: E402
import pdf_parser  # noqa: E402


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("--seq", default="")
    a = ap.parse_args()

    with pdfplumber.open(a.pdf) as pdf:
        for pno, page in enumerate(pdf.pages, 1):
            tables = page.extract_tables() or []
            seqs, orphans = [], []
            for t in tables:
                for row in t:
                    cells = [str(c).strip() if c else "" for c in (row or [])]
                    if len(cells) < 2:
                        continue
                    if pdf_parser._ORPHAN_MAIN_ROW_RE.match(cells[0]):
                        orphans.append(cells[0].split()[0] + "(子表从料号列起)")
                    elif cells[0]:
                        seqs.append(cells[0].replace("\n", "|"))
                    elif pdf_parser._ORPHAN_MAIN_ROW_RE.match(cells[1]):
                        orphans.append(cells[1].split()[0])
            text = page.extract_text() or ""
            anchors = [
                m.group(1)
                for m in (pdf_parser._FALLBACK_MAIN_RE.match(ln.strip()) for ln in text.split("\n"))
                if m
            ]
            print(f"[第{pno}页] 表格数={len(tables)}")
            print(f"  表格路径项次列: {seqs}")
            if orphans:
                print(f"  孤儿主行(项次丢失): {orphans}")
            print(f"  文本兜底锚点项次: {anchors}")

    _, items, w = pdf_parser.parse_purchase_order(a.pdf)
    print(f"\n解析结果: {len(items)} 项")
    for k in ("missing_seq", "fallback_recovered", "fallback_unresolved",
              "expected_total_qty", "actual_total_qty",
              "expected_total_amount", "actual_total_amount", "has_warning"):
        print(f"  {k}: {w[k]}")
    want = {s.strip() for s in a.seq.split(",") if s.strip()}
    for it in items:
        if it["项次"] in want:
            print(f"\n项次 {it['项次']}:")
            for k, v in it.items():
                print(f"  {k}: {v!r}")


if __name__ == "__main__":
    main()
