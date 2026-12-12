"""样本库 golden 全量回归（v1.3.0 起）。

tests/samples/ 下每个 <name>.pdf 都必须有 <name>.expected.json（由
`python cli.py golden --update <pdf>` 生成并经人工核对后提交）。
本测试逐项、逐字段比对解析结果与期望快照；任何差异都视为回归。

真实客户原件（如 jiuyi_11-16.pdf）的期望值以 PDF 合计行对账一致 + 单价×数量=金额 逐项成立为准。
新增样本流程见 docs/SAMPLES.md。
"""
import glob
import json
import os
import sys
import unittest

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, ".."))

import pipeline  # noqa: E402
import validator  # noqa: E402

SAMPLES = sorted(glob.glob(os.path.join(HERE, "samples", "*.pdf")))


class GoldenSamplesTest(unittest.TestCase):
    def test_samples_exist(self):
        self.assertTrue(SAMPLES, "tests/samples 下没有任何样本 PDF")

    def test_every_sample_has_expected(self):
        for pdf in SAMPLES:
            self.assertTrue(os.path.isfile(pdf[:-4] + ".expected.json"), f"缺少期望快照: {pdf}")

    def test_samples_match_golden(self):
        for pdf in SAMPLES:
            name = os.path.basename(pdf)
            with self.subTest(sample=name):
                with open(pdf[:-4] + ".expected.json", encoding="utf-8") as f:
                    expected = json.load(f)
                res = pipeline.parse(pdf)
                got = pipeline.snapshot(res["items"], res["warnings"])
                self.assertEqual(got["item_count"], expected["item_count"], f"{name} 项数")
                for e, g in zip(expected["items"], got["items"]):
                    for k in pipeline.SNAPSHOT_FIELDS:
                        self.assertEqual(g[k], e[k], f"{name} 项次{e['项次']} 字段{k}")
                for k in ("expected_total_qty", "expected_total_amount",
                          "actual_total_qty", "actual_total_amount"):
                    self.assertEqual(got[k], expected[k], f"{name} {k}")
                if "header_po" in expected:
                    self.assertEqual(res["header"].get("采购单号", ""), expected["header_po"])

    def test_samples_have_no_red_issue(self):
        """所有样本都是「正确可导出」的订单：不应出现任何红色问题"""
        for pdf in SAMPLES:
            with self.subTest(sample=os.path.basename(pdf)):
                res = pipeline.parse(pdf)
                reds = [i for i in res["issues"] if i["level"] == validator.RED]
                self.assertEqual(reds, [])
                self.assertFalse(res["warnings"]["has_warning"])


if __name__ == "__main__":
    unittest.main()
