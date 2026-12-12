"""MCP 服务（开发侧，给 Agent 用；不进客户安装包）。

把 cli.py 的原子操作原样暴露为 MCP 工具，返回值与 CLI 的 JSON 输出完全一致。
启动（stdio）:
    pip install -r requirements-mcp.txt
    python tools/mcp_server.py
在 Claude Code 中注册:
    claude mcp add order-tool -- python <仓库>/factory_order_tool/tools/mcp_server.py
工具说明见 docs/CLI.md（每个工具对应一个 CLI 子命令）。
"""
import json
import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, ROOT)

import cli  # noqa: E402
from mcp.server.fastmcp import FastMCP  # noqa: E402

mcp = FastMCP("order-tool")


def _call(*argv):
    """调用 CLI 子命令，返回 {exit_code, result}"""
    fd, out = tempfile.mkstemp(suffix=".json")
    os.close(fd)
    try:
        code = cli.main(list(argv) + ["--out", out])
        with open(out, encoding="utf-8") as f:
            return {"exit_code": code, "result": json.load(f)}
    finally:
        os.remove(out)


@mcp.tool()
def version() -> dict:
    """工具版本信息"""
    return _call("version")


@mcp.tool()
def parse_pdf(pdf_path: str) -> dict:
    """解析客户采购单 PDF：订单项 + 自检告警 + 校验问题（issues，red/yellow）。exit_code=1 表示存在红色问题。"""
    return _call("parse", pdf_path)


@mcp.tool()
def convert(pdf_path: str, mapping_path: str = "", xlsx_out: str = "") -> dict:
    """解析 + 客户料号映射为工厂编号；给 xlsx_out 时同时导出工厂 ERP 导入 Excel。"""
    argv = ["convert", pdf_path]
    if mapping_path:
        argv += ["--mapping", mapping_path]
    if xlsx_out:
        argv += ["--xlsx", xlsx_out]
    return _call(*argv)


@mcp.tool()
def check_drawings(pdf_path: str, drawing_dir: str, mapping_path: str = "") -> dict:
    """图纸版本比对（只读 dry-run，不改动「待打印」文件夹）。"""
    argv = ["check-drawings", pdf_path, "--drawing-dir", drawing_dir]
    if mapping_path:
        argv += ["--mapping", mapping_path]
    return _call(*argv)


@mcp.tool()
def diagnose(pdf_path: str, bundle_dir: str = "") -> dict:
    """逐页诊断（表格路径项次 / 孤儿主行 / 文本兜底锚点 / 最终结果）；给 bundle_dir 时生成诊断包 zip。"""
    argv = ["diagnose", pdf_path]
    if bundle_dir:
        argv += ["--bundle", bundle_dir]
    return _call(*argv)


@mcp.tool()
def mapping_stats(mapping_path: str = "") -> dict:
    """映射表统计：条数、客户料号冲突。"""
    return _call("mapping-stats", *(["--mapping", mapping_path] if mapping_path else []))


@mcp.tool()
def golden(pdf_paths: list[str], update: bool = False) -> dict:
    """与样本期望快照（<pdf>.expected.json）逐字段比对；update=True 重写快照（需人工核对后提交）。"""
    return _call("golden", *pdf_paths, *(["--update"] if update else []))


@mcp.tool()
def selftest() -> dict:
    """运行自检（内置样本解析、Excel 导出、映射表、PDF 合并依赖）。"""
    return _call("selftest")


if __name__ == "__main__":
    mcp.run()
