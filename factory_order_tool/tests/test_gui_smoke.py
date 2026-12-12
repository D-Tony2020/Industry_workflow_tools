"""界面冒烟测试（v1.3.0）：真实创建主窗口，走一遍 解析 → 告警 → 导出确认 → 导出 → 诊断包。

需要 tkinter 与可用显示（Linux 下用 xvfb-run；Windows CI 直接可用）。不满足时自动跳过。
所有 messagebox / filedialog 均被替换，不会弹窗阻塞。
"""
import os
import sys
import tempfile
import unittest
from unittest import mock

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, ".."))

try:
    import tkinter as tk
    HAS_TK = True
except Exception:  # noqa: BLE001
    HAS_TK = False

REAL = os.path.join(HERE, "samples", "jiuyi_12-12.pdf")


@unittest.skipUnless(HAS_TK, "无 tkinter 或无显示环境")
class GuiSmokeTest(unittest.TestCase):
    # 整个测试类只创建一个 Tk 解释器（Windows 上反复创建/销毁 Tk 会偶发
    # "invalid command name tcl_findLibrary"），每个用例用 Toplevel 承载主界面。
    _tk = None

    @classmethod
    def setUpClass(cls):
        try:
            cls._tk = tk.Tk()
            cls._tk.withdraw()
        except Exception as e:  # noqa: BLE001 — 无显示环境
            raise unittest.SkipTest(f"无法创建 Tk: {e}")

    @classmethod
    def tearDownClass(cls):
        if cls._tk is not None:
            cls._tk.destroy()

    def setUp(self):
        import main
        self.main = main
        self.root = tk.Toplevel(self._tk)
        self.root.withdraw()
        self.mb = mock.patch.multiple(
            "main.messagebox", showinfo=mock.DEFAULT, showwarning=mock.DEFAULT,
            showerror=mock.DEFAULT, askyesno=mock.DEFAULT)
        self.mocks = self.mb.start()
        self.app = main.OrderConverterApp(self.root)

    def tearDown(self):
        self.mb.stop()
        self.root.destroy()

    def test_parse_and_export_clean_order(self):
        self.app.pdf_path.set(REAL)
        self.app._parse_pdf()
        self.assertEqual(len(self.app.output_rows), 33)
        self.assertFalse(self.app.blocking)
        self.assertEqual(len(self.app.tree.get_children()), 33)
        self.mocks["showerror"].assert_not_called()
        out = os.path.join(tempfile.mkdtemp(), "o.xlsx")
        with mock.patch("main.filedialog.asksaveasfilename", return_value=out):
            self.app._export_excel()
        self.assertTrue(os.path.isfile(out))
        self.mocks["askyesno"].assert_not_called()

    def test_red_issue_requires_confirmation(self):
        import pdf_parser
        real = pdf_parser.parse_purchase_order

        def broken(path):
            h, items, w = real(path)
            items = [i for i in items if i["项次"] not in ("5", "6")]
            return (h,) + pdf_parser._post_validate(items, "合计数量: 163,385.000 采购总含税金额: 53,223.49")

        with mock.patch("pdf_parser.parse_purchase_order", side_effect=broken), \
                mock.patch("pdf_parser._parse_text_fallback", return_value=[]):
            self.app.pdf_path.set(REAL)
            self.app._parse_pdf()
        self.assertTrue(self.app.blocking)
        self.mocks["showwarning"].assert_called()  # 红色告警弹窗
        out = os.path.join(tempfile.mkdtemp(), "o.xlsx")
        self.mocks["askyesno"].return_value = False
        with mock.patch("main.filedialog.asksaveasfilename", return_value=out):
            self.app._export_excel()
        self.mocks["askyesno"].assert_called_once()
        self.assertFalse(os.path.exists(out), "用户取消后不应导出")

    def test_diagnostics_bundle(self):
        self.app.pdf_path.set(REAL)
        with mock.patch("main.APP_DIR", tempfile.mkdtemp()), mock.patch("os.startfile", create=True):
            self.app._export_diagnostics()
        self.mocks["showinfo"].assert_called()

    def test_callback_exception_is_reported(self):
        try:
            raise RuntimeError("boom")
        except RuntimeError:
            self.app.report_callback_exception(*sys.exc_info())
        self.mocks["showerror"].assert_called_once()


if __name__ == "__main__":
    unittest.main()
