"""CLI 原子操作测试（v1.3.0）：Agent 依赖这些命令的 JSON 结构与退出码。"""
import json
import os
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, ".."))

import cli  # noqa: E402

REAL = os.path.join(HERE, "samples", "jiuyi_12-12.pdf")
MAPPING = os.path.join(HERE, "..", "mapping_table.xlsx")


def run(*argv):
    fd, out = tempfile.mkstemp(suffix=".json")
    os.close(fd)
    try:
        code = cli.main(list(argv) + ["--out", out])
        with open(out, encoding="utf-8") as f:
            return code, json.load(f)
    finally:
        os.remove(out)


class CliTest(unittest.TestCase):
    def test_version(self):
        code, d = run("version")
        self.assertEqual(code, 0)
        self.assertIn("version", d)

    def test_parse(self):
        code, d = run("parse", REAL)
        self.assertEqual(code, cli.EXIT_OK)
        self.assertEqual(len(d["items"]), 33)
        self.assertEqual(d["issues"], [])

    def test_convert_and_export(self):
        xlsx = os.path.join(tempfile.mkdtemp(), "out.xlsx")
        code, d = run("convert", REAL, "--mapping", MAPPING, "--xlsx", xlsx)
        self.assertEqual(code, cli.EXIT_OK)
        self.assertEqual(d["stats"]["total"], 33)
        self.assertTrue(os.path.isfile(xlsx))
        row = d["rows"][0]
        self.assertEqual((row["产品规格"], row["产品编号"], row["数量"]), ("YY60030058", "J00010038", 3270))

    def test_golden_all_samples(self):
        import glob
        code, d = run("golden", *sorted(glob.glob(os.path.join(HERE, "samples", "*.pdf"))))
        self.assertEqual(code, cli.EXIT_OK, d)

    def test_missing_file_is_error(self):
        code, d = run("parse", "/nonexistent.pdf")
        self.assertEqual(code, cli.EXIT_ERROR)
        self.assertIn("error", d)

    def test_mapping_stats(self):
        code, d = run("mapping-stats", "--mapping", MAPPING)
        self.assertEqual(code, cli.EXIT_OK)
        self.assertEqual(d["yy_conflicts"], {})

    def test_selftest(self):
        code, d = run("selftest")
        failed = [c for c in d["checks"] if not c["ok"]]
        try:
            import tkinter  # noqa: F401
        except ImportError:  # 无 tk 的 Linux 环境只允许界面导入这一项失败
            failed = [c for c in failed if c["name"] != "界面与模块导入"]
        self.assertEqual(failed, [])


if __name__ == "__main__":
    unittest.main()
