"""安装包自检（v1.3.0 起）。

用途: 打包后在 Windows 上无界面运行 `订单转换工具.exe selftest --out result.json`，
验证打进包里的依赖（pdfplumber / pdfminer / pypdfium2 / openpyxl）全部可用、
解析结果与内置样本的期望快照逐字段一致。CI 打包后必跑，客户现场也可用来排查“装坏了”。

内置样本: selftest/selftest_sample.pdf（仿真单，非客户数据）+ selftest_sample.expected.json
"""
import json
import os
import sys
import tempfile
import traceback

from config import APP_DIR


def _resource_dir():
    """打包后数据在 sys._MEIPASS（onedir 下即 _internal）；源码运行时在本文件目录"""
    base = getattr(sys, "_MEIPASS", None) or os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "selftest")


def run():
    """返回 {"ok": bool, "checks": [{name, ok, detail}]}"""
    checks = []

    def check(name, fn):
        try:
            detail = fn()
            checks.append({"name": name, "ok": True, "detail": detail})
        except Exception as e:  # noqa: BLE001
            checks.append({"name": name, "ok": False, "detail": f"{e!r}",
                           "traceback": traceback.format_exc()})

    sample = os.path.join(_resource_dir(), "selftest_sample.pdf")
    expected_path = os.path.join(_resource_dir(), "selftest_sample.expected.json")
    state = {}

    def _parse():
        import pipeline
        res = pipeline.parse(sample)
        state["res"] = res
        got = pipeline.snapshot(res["items"], res["warnings"])
        with open(expected_path, encoding="utf-8") as f:
            exp = json.load(f)
        if got["items"] != exp["items"] or got["item_count"] != exp["item_count"]:
            raise AssertionError("解析结果与期望快照不一致")
        if res["warnings"]["has_warning"]:
            raise AssertionError(f"出现红色问题: {res['issues']}")
        return f"{got['item_count']} 项一致"

    def _excel():
        import pipeline
        from openpyxl import load_workbook
        from config import OUTPUT_COLUMNS
        import code_mapper
        rows, _ = code_mapper.apply_mapping(state["res"]["items"], {})
        fd, out = tempfile.mkstemp(suffix=".xlsx")
        os.close(fd)
        try:
            pipeline.export(rows, out)
            wb = load_workbook(out, read_only=True)
            header = [c for c in next(wb.active.iter_rows(values_only=True))]
            n = wb.active.max_row
            wb.close()
        finally:
            os.remove(out)
        if header != OUTPUT_COLUMNS:
            raise AssertionError(f"表头不符: {header}")
        return f"{n - 1} 行，19 列表头一致"

    def _mapping():
        from config import MAPPING_TABLE_PATH
        import pipeline
        if not os.path.isfile(MAPPING_TABLE_PATH):
            return "程序目录无 mapping_table.xlsx（升级包正常，跳过）"
        return f"{len(pipeline.load_mapping())} 条"

    def _pdfium():
        import pypdfium2 as pdfium
        merged = pdfium.PdfDocument.new()
        src = pdfium.PdfDocument(sample)
        merged.import_pages(src)
        n = len(merged)
        src.close()
        merged.close()
        return f"合并打印依赖可用（{n} 页）"

    def _gui_imports():
        import tkinter  # noqa: F401
        import drawing_checker  # noqa: F401
        import diagnostics  # noqa: F401
        return "ok"

    check("解析内置样本", _parse)
    if "res" in state:
        check("导出 Excel", _excel)
    check("读取映射表", _mapping)
    check("PDF 合并依赖", _pdfium)
    check("界面与模块导入", _gui_imports)

    from version import VERSION
    return {"ok": all(c["ok"] for c in checks), "version": VERSION,
            "app_dir": APP_DIR, "checks": checks}
