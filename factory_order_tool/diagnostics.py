"""诊断（v1.3.0 起）—— 让「客户现场的问题」可以被完整带回开发侧复现。

两个原子操作:
    diagnose(pdf_path)                    -> dict   逐页拆解: 表格路径识别到的项次 / 孤儿主行 /
                                                    文本兜底锚点 / 最终解析结果 / 校验问题
    build_bundle(pdf_path, out_dir=None)  -> str    生成诊断包 zip（原 PDF + diagnose.json + 环境信息 + 日志），
                                                    客户在界面点「导出诊断包」，把 zip 发给开发即可。
"""
import json
import os
import platform
import sys
import zipfile
from datetime import datetime

import pdfplumber

import pdf_parser
import pipeline
from app_logging import get_log_dir
from config import APP_DIR, MAPPING_TABLE_PATH
from version import VERSION, BUILD_DATE


def _page_breakdown(pdf_path):
    pages = []
    with pdfplumber.open(pdf_path) as pdf:
        for pno, page in enumerate(pdf.pages, 1):
            tables = page.extract_tables() or []
            seqs, orphans, polluted = [], [], []
            for t in tables:
                for row in t:
                    cells = [str(c).strip() if c else "" for c in (row or [])]
                    if len(cells) < 2:
                        continue
                    c0, c1 = cells[0], cells[1]
                    if c0.isdigit():
                        seqs.append(c0)
                    elif c0 and pdf_parser._POLLUTED_SEQ_RE.match(c0):
                        polluted.append(pdf_parser._POLLUTED_SEQ_RE.match(c0).group(1))
                    elif pdf_parser._ORPHAN_YY_RE.match(c0) or (
                            not c0 and pdf_parser._ORPHAN_YY_RE.match(c1)):
                        orphans.append((c0 or c1).split()[0])
            text = page.extract_text() or ""
            anchors = [
                m.group(1) for m in (
                    pdf_parser._FALLBACK_MAIN_RE.match(ln.strip()) for ln in text.split("\n"))
                if m
            ]
            pages.append({
                "page": pno,
                "table_count": len(tables),
                "table_seqs": seqs,
                "polluted_seq_rows": polluted,
                "orphan_main_rows": orphans,
                "text_fallback_anchor_seqs": anchors,
            })
    return pages


def environment():
    libs = {}
    for name in ("pdfplumber", "pdfminer", "pypdfium2", "openpyxl", "PIL"):
        try:
            mod = __import__(name)
            libs[name] = getattr(mod, "__version__", getattr(mod, "VERSION", "?"))
        except Exception as e:  # noqa: BLE001
            libs[name] = f"不可用: {e}"
    return {
        "app_version": VERSION,
        "build_date": BUILD_DATE,
        "frozen": bool(getattr(sys, "frozen", False)),
        "python": sys.version,
        "platform": platform.platform(),
        "app_dir": APP_DIR,
        "mapping_table_exists": os.path.isfile(MAPPING_TABLE_PATH),
        "libs": libs,
    }


def diagnose(pdf_path):
    """完整诊断 dict（可直接 json.dumps）"""
    res = pipeline.parse(pdf_path)
    return {
        "pdf": os.path.basename(pdf_path),
        "generated_at": datetime.now().isoformat(timespec="seconds"),
        "environment": environment(),
        "pages": _page_breakdown(pdf_path),
        "header": res["header"],
        "warnings": {k: v for k, v in res["warnings"].items() if k != "issues"},
        "issues": res["issues"],
        "snapshot": pipeline.snapshot(res["items"], res["warnings"]),
        "items": res["items"],
    }


def build_bundle(pdf_path, out_dir=None):
    """生成诊断包 zip，返回其路径。解析本身失败时也会把异常写进包里。"""
    out_dir = out_dir or APP_DIR
    os.makedirs(out_dir, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d-%H%M%S")
    zip_path = os.path.join(out_dir, f"诊断包_v{VERSION}_{stamp}.zip")

    try:
        if pdf_path:
            payload = diagnose(pdf_path)
        else:
            payload = {"pdf": None, "note": "未选择 PDF，仅含环境信息与日志",
                       "environment": environment()}
    except Exception as e:  # noqa: BLE001 — 诊断包必须尽量产出
        import traceback
        payload = {"pdf": os.path.basename(pdf_path), "environment": environment(),
                   "error": repr(e), "traceback": traceback.format_exc()}

    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("diagnose.json", json.dumps(payload, ensure_ascii=False, indent=1, default=str))
        if pdf_path and os.path.isfile(pdf_path):
            z.write(pdf_path, "source/" + os.path.basename(pdf_path))
        log_dir = get_log_dir()
        if os.path.isdir(log_dir):
            for name in sorted(os.listdir(log_dir)):
                if name.startswith("app.log"):
                    z.write(os.path.join(log_dir, name), "logs/" + name)
    return zip_path
