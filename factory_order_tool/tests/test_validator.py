"""校验层 + 解析自检加固（v1.3.0）单元测试。

覆盖勘测报告 P0 风险:
  #1 开头漏项不报警 / 结尾漏项且无合计行不报警
  #2 单位非 PCS 时主路径数量为空
  #7 同一项次重复出现不检测
"""
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, ".."))

import pdf_parser as P  # noqa: E402
import pipeline  # noqa: E402
import validator as V  # noqa: E402

REAL = os.path.join(HERE, "samples", "jiuyi_11-16.pdf")
TOTALS = "合计数量: 54,931.000 采购总含税金额: 18,598.78"


def _codes(issues, level=None):
    return {i["code"] for i in issues if level is None or i["level"] == level}


def _good_item(seq="1", **kw):
    it = {
        "项次": seq, "料件编号": "YY90000001", "单价": "0.2000", "采购数量": "100.000",
        "采购单位": "PCS", "含税金额": "20.00", "出货日期": "2026-12-10", "税率": "13.00%",
        "品名": "", "图号": "", "规格": "", "备注": "", "交期回复": "",
    }
    it.update(kw)
    return it


class RealSampleDerivedTest(unittest.TestCase):
    """用真实原件的解析结果构造漏项/重复场景"""

    @classmethod
    def setUpClass(cls):
        cls.items = pipeline.parse(REAL)["items"]

    def test_tail_loss_without_totals_is_flagged(self):
        items = [dict(i) for i in self.items if int(i["项次"]) < 35]
        _, w = P._post_validate(items, "无合计行")
        self.assertIn("NO_TOTALS", _codes(w["issues"], V.YELLOW))

    def test_tail_loss_with_totals_is_red(self):
        items = [dict(i) for i in self.items if int(i["项次"]) < 35]
        _, w = P._post_validate(items, TOTALS)
        self.assertTrue(w["has_warning"])
        self.assertIn("QTY_TOTAL_MISMATCH", _codes(w["issues"], V.RED))

    def test_head_loss_triggers_seq_check(self):
        items = [dict(i) for i in self.items if int(i["项次"]) > 2]
        _, w = P._post_validate(items, "无合计行")
        self.assertEqual(w["missing_seq"], [1, 2])
        self.assertIn("SEQ_MISSING_UNRESOLVED", _codes(w["issues"], V.RED))
        self.assertTrue(w["has_warning"])

    def test_duplicate_seq_is_red(self):
        items = [dict(i) for i in self.items] + [dict(self.items[0])]
        _, w = P._post_validate(items, "无合计行")
        self.assertIn("SEQ_DUPLICATE", _codes(w["issues"], V.RED))

    def test_real_sample_clean(self):
        _, w = P._post_validate([dict(i) for i in self.items], TOTALS)
        self.assertEqual(w["issues"], [])
        self.assertFalse(w["has_warning"])


class ItemLevelTest(unittest.TestCase):
    def _validate(self, items, totals=True):
        w = {"fallback_unresolved": [], "fallback_recovered": [], "qty_mismatch": False,
             "amount_mismatch": False,
             "expected_total_qty": 1.0 if totals else None,
             "expected_total_amount": 1.0 if totals else None}
        return V.validate(items, w)

    def test_clean_item_no_issue(self):
        self.assertEqual(self._validate([_good_item()]), [])

    def test_empty_qty_is_red(self):
        self.assertIn("QTY_INVALID", _codes(self._validate([_good_item(采购数量="")]), V.RED))

    def test_missing_yy_is_red(self):
        self.assertIn("YY_MISSING", _codes(self._validate([_good_item(料件编号="")]), V.RED))

    def test_line_amount_mismatch_is_yellow(self):
        issues = self._validate([_good_item(含税金额="30.00")])
        self.assertEqual(_codes(issues), {"LINE_AMOUNT_MISMATCH"})
        self.assertFalse(V.has_red(issues))

    def test_rounding_within_tolerance(self):
        # 0.2020 × 2780 = 561.56 ; 0.1430 × 920 = 131.56
        self.assertEqual(self._validate([_good_item(单价="0.1430", 采购数量="920.000",
                                                    含税金额="131.56")]), [])

    def test_unknown_unit_and_bad_date_yellow(self):
        issues = self._validate([_good_item(采购单位="桶", 出货日期="12月10日")])
        self.assertEqual(_codes(issues, V.YELLOW), {"UNIT_UNKNOWN", "DATE_INVALID"})


class UnitColumnTest(unittest.TestCase):
    """勘测 P0#2: 单位非 PCS 时主路径必须仍能取到单价/数量"""

    def _row(self, unit):
        return ["5", "YY90000005 RoHS/x\n24AWG\nDX-1", "", f"0.2000\n100.000\n{unit}",
                "20.00\n2026-12-10\n13.00%", "2026-12-12\nA"]

    def test_units(self):
        for unit in ("PCS", "条", "个", "套", "米", "PC", "KG"):
            with self.subTest(unit=unit):
                it = P._parse_main_row(self._row(unit))
                self.assertEqual((it["单价"], it["采购数量"], it["采购单位"]),
                                 ("0.2000", "100.000", unit))

    def test_fallback_unit_line(self):
        text = "\n".join([
            "9 YY90000009 RoHS/UL1007/24AWG/RED/L=350mm/【汇川】; 0.2000 20.00 2026-12-12",
            "24AWG单股多芯",
            "100.000 2026-12-10",
            "A",
            "DX-900000-05 条 13.00%",
        ])
        it = P._parse_text_fallback(text)[0]
        self.assertEqual((it["采购数量"], it["采购单位"], it["税率"], it["图号"]),
                         ("100.000", "条", "13.00%", "DX-900000-05"))


if __name__ == "__main__":
    unittest.main()
