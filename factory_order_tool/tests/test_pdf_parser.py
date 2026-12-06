"""pdf_parser 回归测试（v1.2.11 起）。

运行（在 factory_order_tool 目录下）:
    python -m unittest discover -s tests -v

夹具 PDF 由 tests/fixtures/gen_sim_po.py 按 久益11-16.pdf 截图仿真生成，
详见该脚本说明。只依赖运行时的 pdfplumber，不需要 reportlab。
"""
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.dirname(HERE))

import pdf_parser  # noqa: E402
from drawing_checker import extract_version_from_reply  # noqa: E402

FIX = os.path.join(HERE, "fixtures")
WRAPPED = {"8", "9", "10", "11"}


def _fixture(name):
    return os.path.join(FIX, name)


def _norm(v):
    """表格路径保留单元格内换行，文本兜底用空格拼接；比较时统一。"""
    return " ".join(str(v or "").split())


# 截图版式（理论交期列，规格与料号同一行）的 extract_text 片段
NEW_LAYOUT_TEXT = """备注
9 YY60030114 RoHS/UL1007/24AWG/RED/L=350mm/【汇川】; 0.2000 376.00 2026-12-12
24AWG单股多芯 1,880.000 2026-12-10
A
DX-170406-05 PCS 13.00%
SA240925BSANR001/SA240925BUCNR008/SD240925RUCNR001 需求11/24 - - -WW:
2026/11/23
10 YY60030130 RoHS/1007/24AWG/RED/L=335mm/NA【汇川】; 0.1950 577.20 2026-12-12
24AWG单股多芯 2,960.000 2026-12-10
A
DX-170714-01 PCS 13.00%
SB240825BHCNR018/SB240825BHCRR001/SB240825RUCNR001 需求12/1 - - -WW:
2026/11/23
12 YY60030180 RoHS/UL1007/24AWG/YELLOW/L=365mm/NA; 0.2040 65.28 2026-12-12
24AWG单股多芯 320.000 2026-12-10
A02
- PCS 13.00%
SJ241238BSAFR035 需求3/1 - - -WW: 2026/11/23
合计数量: 6,120"""

# 同版式，但规格比料号高、在文本里单独占一行（且上一行是上一项折行备注的日期）
NEW_LAYOUT_SPEC_ABOVE_TEXT = """SA240925BSANR001/SA240925BUCNR008/SD240925RUCNR001 需求11/24 - - -WW:
2026/11/23
RoHS/1007/24AWG/RED/L=335mm/NA【汇川】;
10 YY60030130 0.1950 577.20 2026-12-12
24AWG单股多芯 2,960.000 2026-12-10
A
DX-170714-01 PCS 13.00%
SB240825BHCNR018/SB240825BHCRR001/SB240825RUCNR001 需求12/1 - - -WW:
2026/11/23
14 YY60030192 0.0000 0.00 2026-12-12
2026/11/23"""

# v1.2.4 老版式（无理论交期列，规格在锚点上一行）
OLD_LAYOUT_TEXT = """RoHS/UL1007/24AWG/BLACK/L=360/NA【汇川】;
3 YY60030058 0.2100 75.60
360.000 2026/4/10
PCS 13.00%
24AWG单股多芯 A01
SA250301BSANR001 需求4/10
RoHS/UL1007/26AWG/RED/L=200/NA;
4 YY60030059 0.1800 18.00
100.000 2026/4/10
PCS 13.00%
B/0
26AWG成品线材
SB250301RUCNR002 生产需求"""


class TextFallbackTest(unittest.TestCase):
    def test_new_layout_anchor_with_theory_date(self):
        items = {i["项次"]: i for i in pdf_parser._parse_text_fallback(NEW_LAYOUT_TEXT)}
        self.assertEqual(sorted(items, key=int), ["9", "10", "12"])
        it = items["9"]
        self.assertEqual(it["料件编号"], "YY60030114")
        self.assertEqual(it["规格"], "RoHS/UL1007/24AWG/RED/L=350mm/【汇川】")
        self.assertEqual(it["品名"], "24AWG单股多芯")
        self.assertEqual(it["图号"], "DX-170406-05")
        self.assertEqual(it["单价"], "0.2000")
        self.assertEqual(it["采购数量"], "1880.000")
        self.assertEqual(it["含税金额"], "376.00")
        self.assertEqual(it["出货日期"], "2026-12-10")
        self.assertEqual(it["采购单位"], "PCS")
        self.assertEqual(it["税率"], "13.00%")
        self.assertEqual(extract_version_from_reply(it["交期回复"]), "A")
        self.assertEqual(extract_version_from_reply(items["12"]["交期回复"]), "A02")
        self.assertEqual(items["12"]["图号"], "-")

    def test_wrapped_remark_second_line_kept(self):
        items = {i["项次"]: i for i in pdf_parser._parse_text_fallback(NEW_LAYOUT_TEXT)}
        self.assertEqual(
            items["9"]["备注"],
            "SA240925BSANR001/SA240925BUCNR008/SD240925RUCNR001 需求11/24 - - -WW: 2026/11/23",
        )
        self.assertEqual(items["12"]["备注"], "SJ241238BSAFR035 需求3/1 - - -WW: 2026/11/23")

    def test_spec_on_own_line_and_prev_remark_date_not_taken_as_spec(self):
        items = {i["项次"]: i for i in pdf_parser._parse_text_fallback(NEW_LAYOUT_SPEC_ABOVE_TEXT)}
        self.assertEqual(items["10"]["规格"], "RoHS/1007/24AWG/RED/L=335mm/NA【汇川】")
        self.assertEqual(items["10"]["采购数量"], "2960.000")
        # 14 的上一行是 10 号折行备注的尾巴 "2026/11/23"，不能误当规格
        self.assertEqual(items["14"]["规格"], "")

    def test_old_layout_still_parsed(self):
        items = {i["项次"]: i for i in pdf_parser._parse_text_fallback(OLD_LAYOUT_TEXT)}
        self.assertEqual(sorted(items, key=int), ["3", "4"])
        a, b = items["3"], items["4"]
        self.assertEqual(a["规格"], "RoHS/UL1007/24AWG/BLACK/L=360/NA【汇川】")
        self.assertEqual((a["单价"], a["含税金额"]), ("0.2100", "75.60"))
        self.assertEqual((a["采购数量"], a["出货日期"]), ("360.000", "2026/4/10"))
        self.assertEqual((a["采购单位"], a["税率"]), ("PCS", "13.00%"))
        self.assertEqual(a["品名"], "24AWG单股多芯")
        self.assertEqual(a["交期回复"], "A01")
        self.assertEqual(a["备注"], "SA250301BSANR001 需求4/10")
        self.assertEqual(b["交期回复"], "B/0")
        self.assertEqual(b["品名"], "26AWG成品线材")
        self.assertEqual(b["备注"], "SB250301RUCNR002 生产需求")


class TableRowTest(unittest.TestCase):
    def _row(self, *cells):
        return list(cells)

    def test_orphan_main_row_not_merged_into_previous_remark(self):
        table = [
            ["7", "YY60030207 RoHS/UL1007/24AWG/BLUE/L=307mm/NA;\n24AWG单股多芯\n-", None,
             "0.2100\n322.000\nPCS", "67.62\n2026-12-10\n13.00%", "2026-12-12\nA02"],
            [None, "SJ241238BSAFR035 需求3/1 - - -WW: 2026/11/23", None, None, None, None],
            # 项次 cell 丢失的第 8 项主行 + 它的备注行
            [None, "YY60030113 RoHS/UL1007/24AWG/BLACK/L=350mm/【汇川】;\n24AWG单股多芯\nDX-170406-05",
             None, None, None, None],
            [None, "SA240925BSANR001/SA240925BUCNR008/SD240925RUCNR001 需求11/24 - - -WW:\n2026/11/23",
             None, None, None, None],
        ]
        items = pdf_parser._parse_table(table)
        self.assertEqual([i["项次"] for i in items], ["7"])
        self.assertEqual(items[0]["备注"], "SJ241238BSAFR035 需求3/1 - - -WW: 2026/11/23")

    def test_subtable_starting_at_part_column_is_dropped_not_merged(self):
        # 表格线断开后 pdfplumber 切出的子表从料号列开始，首列就是 YY 编号
        table = [
            ["12", "YY60030180 RoHS/UL1007/24AWG/YELLOW/L=365mm/NA;\n24AWG单股多芯\n-", None,
             "0.2040\n320.000\nPCS", "65.28\n2026-12-10\n13.00%", "2026-12-12\nA02"],
            ["YY60030130 RoHS/1007/24AWG/RED/L=335mm/NA【汇川】;\n24AWG单股多芯\nDX-170714-01",
             "0.1950\n2,960.000\nPCS", "577.20\n2026-12-10\n13.00%", "2026-12-12\nA"],
        ]
        items = pdf_parser._parse_table(table)
        self.assertEqual([i["项次"] for i in items], ["12"])
        self.assertEqual(items[0]["备注"], "")

    def test_continuation_version_token_v129(self):
        table = [
            ["1", "YY60030001 RoHS/UL1007/24AWG/RED/L=100/NA;\n24AWG单股多芯\nDX-1", None,
             "0.1\n10.000\nPCS", "1.00\n2026-08-01\n13.00%", "2026-08-01"],
            [None, "SA1 需求4/10", None, None, None, "A03"],
        ]
        items = pdf_parser._parse_table(table)
        self.assertEqual(items[0]["交期回复"], "2026-08-01\nA03")
        self.assertEqual(items[0]["备注"], "SA1 需求4/10")


class EndToEndSimulatedPdfTest(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        _, items, w = pdf_parser.parse_purchase_order(_fixture("sim_wrapped_clean.pdf"))
        cls.truth = {i["项次"]: i for i in items}
        cls.truth_warn = w

    def test_clean_layout_baseline(self):
        self.assertEqual(sorted(self.truth, key=int), [str(n) for n in range(1, 37)])
        self.assertFalse(self.truth_warn["has_warning"])
        self.assertEqual(self.truth_warn["missing_seq"], [])

    def _assert_recovers(self, fixture, expect_missing):
        _, items, w = pdf_parser.parse_purchase_order(_fixture(fixture))
        got = {i["项次"]: i for i in items}
        # 表格路径确实丢了这些项（证明夹具复现了线上症状）
        self.assertEqual(w["missing_seq"], expect_missing)
        # v1.2.11: 全文兜底全部补回，对账通过，不再红色告警
        self.assertEqual(w["fallback_recovered"], expect_missing)
        self.assertEqual(w["fallback_unresolved"], [])
        self.assertFalse(w["qty_mismatch"])
        self.assertFalse(w["amount_mismatch"])
        self.assertFalse(w["has_warning"])
        self.assertEqual(sorted(got, key=int), sorted(self.truth, key=int))
        # 每一项每个字段与版式正常时的表格路径结果一致（含第 7 项备注未被污染）
        for seq, t in self.truth.items():
            for k, v in t.items():
                self.assertEqual(_norm(got[seq].get(k)), _norm(v), f"项次{seq} 字段{k}")

    def test_vgap_border_recovers_items_8_to_11(self):
        """复现客户告警: 缺 [8, 9, 10, 11]，兜底补不回，数量/金额对账失败。"""
        self._assert_recovers("sim_wrapped_vgap.pdf", [8, 9, 10, 11])

    def test_col0_gap_recovers(self):
        self._assert_recovers("sim_wrapped_col0gap.pdf", [8, 9, 10, 11, 12])

    def test_spec_raised_layout_fallback_matches_table(self):
        import pdfplumber

        with pdfplumber.open(_fixture("sim_wrapped_vgap_specraised.pdf")) as pdf:
            text = "\n".join(p.extract_text() or "" for p in pdf.pages)
        fb = {i["项次"]: i for i in pdf_parser._parse_text_fallback(text)}
        self.assertEqual(sorted(fb, key=int), sorted(self.truth, key=int))
        for seq, t in self.truth.items():
            for k, v in t.items():
                self.assertEqual(_norm(fb[seq].get(k)), _norm(v), f"项次{seq} 字段{k}")


if __name__ == "__main__":
    unittest.main()
