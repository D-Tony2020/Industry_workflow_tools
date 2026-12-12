"""命令行入口（v1.3.0 起）—— 给 Agent / CI / 开发者用的原子操作。客户仍使用图形界面。

用法（源码）:   python cli.py <命令> [参数]
用法（安装包）: 订单转换工具.exe <命令> [参数] --out result.json
    打包后为无控制台窗口程序，stdout 不可见，必须用 --out 指定输出文件。

命令（输出均为 UTF-8 JSON）:
    version                                   版本信息
    parse <pdf>                               解析 PDF → 订单项 + 自检 + 校验问题
    convert <pdf> [--mapping X] [--xlsx Y]    解析 + 映射（+ 导出工厂 Excel）
    check-drawings <pdf> --drawing-dir D [--mapping X] [--apply]
                                              图纸版本比对；默认 dry-run（不动「待打印」文件夹）
    diagnose <pdf> [--bundle DIR]             逐页诊断；--bundle 同时生成诊断包 zip
    mapping-stats [--mapping X]               映射表统计（条数、客户料号重复/冲突）
    golden <pdf>... [--update]                与 <pdf>.expected.json 比对；--update 重写期望快照
    selftest                                  安装包自检

退出码: 0 成功且无红色问题 | 1 有红色问题或比对不一致 | 2 参数/运行错误
详细说明见 docs/CLI.md
"""
import argparse
import json
import os
import sys
import tempfile

HERE = os.path.dirname(os.path.abspath(__file__))
if HERE not in sys.path:
    sys.path.insert(0, HERE)

EXIT_OK, EXIT_RED, EXIT_ERROR = 0, 1, 2

COMMANDS = ("version", "parse", "convert", "check-drawings", "diagnose",
            "mapping-stats", "golden", "selftest")


def _emit(payload, out):
    text = json.dumps(payload, ensure_ascii=False, indent=1, default=str)
    if out:
        with open(out, "w", encoding="utf-8") as f:
            f.write(text)
    elif sys.stdout is not None:
        try:
            sys.stdout.write(text + "\n")
        except UnicodeEncodeError:
            sys.stdout.buffer.write((text + "\n").encode("utf-8"))


def _public_rows(rows):
    """导出行去掉 _ 内部字段之外，保留映射状态便于 Agent 判断"""
    out = []
    for r in rows:
        d = {k: v for k, v in r.items() if not k.startswith("_")}
        d["_映射状态"] = r.get("_映射状态")
        d["_项次"] = r.get("_项次")
        out.append(d)
    return out


def cmd_version(a):
    from version import VERSION, APP_NAME, BUILD_DATE
    return {"app": APP_NAME, "version": VERSION, "build_date": BUILD_DATE}, EXIT_OK


def cmd_parse(a):
    import pipeline
    res = pipeline.parse(a.pdf)
    return dict(res), (EXIT_RED if res["warnings"]["has_warning"] else EXIT_OK)


def cmd_convert(a):
    import pipeline
    res = pipeline.convert(a.pdf, mapping_path=a.mapping)
    payload = {k: res[k] for k in ("header", "warnings", "issues", "unmapped", "stats", "blocking")}
    payload["rows"] = _public_rows(res["rows"])
    if a.xlsx:
        payload["xlsx"] = pipeline.export(res["rows"], a.xlsx)
    return payload, (EXIT_RED if res["blocking"] else EXIT_OK)


def cmd_check_drawings(a):
    import pipeline
    from drawing_checker import check_drawings, get_check_stats
    from config import DRAWING_PRINT_FOLDER
    res = pipeline.convert(a.pdf, mapping_path=a.mapping)
    if a.apply:
        print_folder = os.path.join(a.drawing_dir, DRAWING_PRINT_FOLDER)
        results, bad = check_drawings(res["rows"], a.drawing_dir, print_folder)
    else:
        with tempfile.TemporaryDirectory() as tmp:
            results, bad = check_drawings(res["rows"], a.drawing_dir, tmp)
    return {"stats": get_check_stats(results), "results": results, "bad_names": bad,
            "applied": bool(a.apply)}, EXIT_OK


def cmd_diagnose(a):
    import diagnostics
    payload = diagnostics.diagnose(a.pdf)
    if a.bundle:
        payload["bundle"] = diagnostics.build_bundle(a.pdf, a.bundle)
    return payload, EXIT_OK


def cmd_mapping_stats(a):
    from openpyxl import load_workbook
    import code_mapper
    from config import MAPPING_TABLE_PATH, MAP_COL_IDX_JY_CODE, MAP_COL_IDX_CUSTOMER
    path = a.mapping or MAPPING_TABLE_PATH
    mapping = code_mapper.load_mapping_table(path)
    seen = {}
    wb = load_workbook(path, read_only=True)
    try:
        for ws in wb.worksheets:
            header = False
            for row in ws.iter_rows(values_only=True):
                cells = [str(c).strip() if c else "" for c in row]
                if not header:
                    header = any("久益料号" in c for c in cells)
                    continue
                if len(row) <= MAP_COL_IDX_CUSTOMER:
                    continue
                jy = code_mapper._to_str(row[MAP_COL_IDX_JY_CODE])
                cu = code_mapper._to_str(row[MAP_COL_IDX_CUSTOMER])
                if jy and cu:
                    seen.setdefault(cu, []).append({"sheet": ws.title, "产品编号": jy})
    finally:
        wb.close()
    conflicts = {k: v for k, v in seen.items() if len({x["产品编号"] for x in v}) > 1}
    yy_conflicts = {k: v for k, v in conflicts.items() if k.startswith("YY")}
    return {"path": path, "entries": len(mapping), "sheets": len(wb.sheetnames),
            "yy_entries": sum(1 for k in mapping if k.startswith("YY")),
            "conflicting_keys": len(conflicts), "yy_conflicts": yy_conflicts}, \
        (EXIT_RED if yy_conflicts else EXIT_OK)


def cmd_golden(a):
    import pipeline
    report, bad = [], False
    for pdf in a.pdfs:
        exp_path = os.path.splitext(pdf)[0] + ".expected.json"
        res = pipeline.parse(pdf)
        got = pipeline.snapshot(res["items"], res["warnings"])
        got["header_po"] = res["header"].get("采购单号", "")
        if a.update:
            with open(exp_path, "w", encoding="utf-8") as f:
                json.dump(got, f, ensure_ascii=False, indent=1)
            report.append({"pdf": pdf, "updated": True, "item_count": got["item_count"],
                           "red_issues": [i for i in res["issues"] if i["level"] == "red"]})
            continue
        if not os.path.isfile(exp_path):
            report.append({"pdf": pdf, "ok": False, "error": "缺少 expected.json"})
            bad = True
            continue
        with open(exp_path, encoding="utf-8") as f:
            exp = json.load(f)
        diffs = []
        if got["item_count"] != exp["item_count"]:
            diffs.append({"field": "item_count", "expected": exp["item_count"], "got": got["item_count"]})
        for e, g in zip(exp["items"], got["items"]):
            for k in pipeline.SNAPSHOT_FIELDS:
                if e.get(k) != g.get(k):
                    diffs.append({"seq": e.get("项次"), "field": k, "expected": e.get(k), "got": g.get(k)})
        for k in ("expected_total_qty", "expected_total_amount", "actual_total_qty", "actual_total_amount"):
            if exp.get(k) != got.get(k):
                diffs.append({"field": k, "expected": exp.get(k), "got": got.get(k)})
        bad = bad or bool(diffs)
        report.append({"pdf": pdf, "ok": not diffs, "diffs": diffs})
    return {"results": report}, (EXIT_RED if bad else EXIT_OK)


def cmd_selftest(a):
    import selftest
    res = selftest.run()
    return res, (EXIT_OK if res["ok"] else EXIT_RED)


def build_parser():
    p = argparse.ArgumentParser(prog="订单转换工具", description="工厂订单转换工具 命令行")
    p.add_argument("--out", help="把 JSON 结果写入文件（打包版必须指定）")
    sub = p.add_subparsers(dest="cmd", required=True)

    sub.add_parser("version")
    s = sub.add_parser("parse"); s.add_argument("pdf")
    s = sub.add_parser("convert"); s.add_argument("pdf")
    s.add_argument("--mapping"); s.add_argument("--xlsx")
    s = sub.add_parser("check-drawings"); s.add_argument("pdf")
    s.add_argument("--drawing-dir", required=True); s.add_argument("--mapping")
    s.add_argument("--apply", action="store_true", help="真实复制到「待打印」文件夹（会先清空它）")
    s = sub.add_parser("diagnose"); s.add_argument("pdf"); s.add_argument("--bundle", metavar="DIR")
    s = sub.add_parser("mapping-stats"); s.add_argument("--mapping")
    s = sub.add_parser("golden"); s.add_argument("pdfs", nargs="+")
    s.add_argument("--update", action="store_true")
    sub.add_parser("selftest")
    # 允许 --out 出现在子命令之后
    for sp in sub.choices.values():
        sp.add_argument("--out", dest="out_sub", help=argparse.SUPPRESS)
    return p


HANDLERS = {
    "version": cmd_version, "parse": cmd_parse, "convert": cmd_convert,
    "check-drawings": cmd_check_drawings, "diagnose": cmd_diagnose,
    "mapping-stats": cmd_mapping_stats, "golden": cmd_golden, "selftest": cmd_selftest,
}


def main(argv=None):
    from app_logging import get_logger
    log = get_logger()
    args = build_parser().parse_args(argv)
    out = getattr(args, "out_sub", None) or args.out
    if out is None and sys.stdout is None:
        out = os.path.join(os.getcwd(), "cli_result.json")
    try:
        payload, code = HANDLERS[args.cmd](args)
    except Exception as e:  # noqa: BLE001
        import traceback
        log.exception("CLI %s 失败", args.cmd)
        _emit({"error": repr(e), "traceback": traceback.format_exc()}, out)
        return EXIT_ERROR
    _emit(payload, out)
    return code


if __name__ == "__main__":
    sys.exit(main())
