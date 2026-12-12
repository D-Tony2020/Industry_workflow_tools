"""图纸版本比对回归测试（v1.3.0 起补齐；此前该模块无任何自动化测试）。"""
import os
import sys
import tempfile
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, ".."))

import drawing_checker as D  # noqa: E402


class FilenameVersionTest(unittest.TestCase):
    CASES = {
        # v1.2.x 文档列出的全部既有用例（行为不得改变）
        "J00010183 YY60039112-A03导线.pdf": "A03",
        "J00016035 YY60030348-A02 导线.pdf": "A02",
        "J00016175 YY60039091-导线-A04.pdf": "A04",
        "J00016321 YY60020144-导线（A01）.pdf": "A01",
        "J00016312 YY60040718导线-A01.pdf": "A01",
        "J00016025 YY60030362-A.pdf": "A",
        "J00016025 YY60030362-A导线.pdf": "A",
        "J00010272 YY60030215.pdf": None,
        "YY60030192导线.pdf": None,
        "J00016025 YY60030362-A01.pdf": "A01",
        "J00016025 YY60030362-B0.pdf": "B0",
        "YY60030058导线-A02版.pdf": "A02",
        "J1 YY60030362-A01-V2.pdf": "A01",
        # v1.3.0 修正
        "J00016025 YY60030362 UL1007-A01.pdf": "A01",   # 原为 L1007
        "J00016025 YY60030362-a01.pdf": "A01",          # 原为 None
        "J00016025 YY60030362-A01.PDF": "A01",
    }

    def test_cases(self):
        for name, want in self.CASES.items():
            with self.subTest(name=name):
                self.assertEqual(D.extract_version_from_filename(name), want)


class ReplyVersionTest(unittest.TestCase):
    def test_reply(self):
        cases = {
            "A02": "A02", "B/01": "B/01", "A": "A",
            "2026-08-01\nA03": "A03", "A03\n2026-08-01": "A03",
            "REV A02": "A02", "2026-08-01": None, "": None, None: None,
            "2026-12-12\nB0": "B0", "2027-01-07\na01": "A01",
        }
        for text, want in cases.items():
            with self.subTest(text=text):
                self.assertEqual(D.extract_version_from_reply(text), want)


class CheckDrawingsTest(unittest.TestCase):
    def test_statuses(self):
        lib = tempfile.mkdtemp()
        for fn in ("J1 YY60000001-A01.pdf", "J2 YY60000002-A01.pdf", "J3 YY60000003.pdf"):
            open(os.path.join(lib, fn), "wb").close()
        rows = [
            {"产品规格": "YY60000001", "产品编号": "J1", "_交期回复": "2026-12-12\nA01"},  # match
            {"产品规格": "YY60000002", "产品编号": "J2", "_交期回复": "2026-12-12\nA02"},  # mismatch
            {"产品规格": "YY60000003", "产品编号": "J3", "_交期回复": "A01"},               # bad_name
            {"产品规格": "YY60000004", "产品编号": "", "_交期回复": "A01"},                 # no_drawing
            {"产品规格": "YY60000005", "产品编号": "J5", "_交期回复": "2026-12-12"},        # no_version
            {"产品规格": "YY60000001", "产品编号": "J1", "_交期回复": "A01"},               # 去重
        ]
        out = tempfile.mkdtemp()
        results, bad = D.check_drawings(rows, lib, out)
        status = {r["yy_code"]: r["status"] for r in results}
        self.assertEqual(status, {
            "YY60000001": "match", "YY60000002": "mismatch", "YY60000003": "bad_name",
            "YY60000004": "no_drawing", "YY60000005": "no_version",
        })
        self.assertEqual(os.listdir(out), ["J1 YY60000001-A01.pdf"])
        self.assertEqual(bad, ["J3 YY60000003.pdf"])
        nd = [r for r in results if r["status"] == "no_drawing"][0]
        self.assertEqual(nd["suggested_name"], "??? YY60000004-A01.pdf")


if __name__ == "__main__":
    unittest.main()
