"""pdf_parser 解析层回归测试（v1.2.11 起）

所有样例均为脱敏构造数据（YY9xxxxxxx 虚构料号），结构严格复刻实测 PDF 的
pdfplumber 输出形态，不含客户真实业务数据。

运行: 在 factory_order_tool 目录下执行  python -m pytest tests -q
"""
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), ".."))

import pdf_parser as P  # noqa: E402


# --------------------------------------------------------------------------
# 构造数据（复刻久益11-16 实测形态）
# --------------------------------------------------------------------------
HEADER_ROWS = [
    ["项次", "料件编号", "规格", "单价", "含税金额", "理论交期"],
    [None, "品名", None, "采购数量", "到货日期", None],
    [None, "图号", "对应零件号", "采购单位", "税率", None],
    [None, "备注", None, None, None, None],
]

NORMAL_ROW_7 = [
    "7",
    "YY90000007 RoHS/1007/24AWG/YELLOW/L=340mm/NA【汇\n24AWG单股多芯 川】;\nDX-900000-03",
    None,
    "0.1970\n540.000\nPCS",
    "106.38\n2026-12-10\n13.00%",
    "2026-12-12\nA",
]
CONT_ROW_7 = [None, "SC900000BUZNR001 需求12/5 - - -WW：2026/11/23", None, None, None, None]

# 项次 cell 被整行文本污染：cells[0] 是整项扁平文本，cells[1:] 仍是标准分列
POLLUTED_ROW_8 = [
    "8 YY90000008 RoHS/UL1007/24AWG/BLACK/L=350mm/【汇川】; 0.2000 376.00 2026-12-12\n"
    "24AWG单股多芯\n1,880.000 2026-12-10\nA\nDX-900000-04 PCS 13.00%\n"
    "SA900000BSANR001/SA900000BUCNR008 需求11/24 - - -WW：\n2026/11/23",
    "YY90000008 RoHS/UL1007/24AWG/BLACK/L=350mm/【汇川】;\n24AWG单股多芯\nDX-900000-04",
    None,
    "0.2000\n1,880.000\nPCS",
    "376.00\n2026-12-10\n13.00%",
    "2026-12-12\nA",
]

# 生久新版排版的 extract_text 文本（规格内嵌锚点行 + 末尾理论交期日期）
NEW_LAYOUT_TEXT = "\n".join([
    "项次 料件编号 规格 单价 含税金额 理论交期",
    "9 YY90000009 RoHS/UL1007/24AWG/RED/L=350mm/【汇川】; 0.2000 376.00 2026-12-12",
    "24AWG单股多芯",
    "1,880.000 2026-12-10",
    "A",
    "DX-900000-05 PCS 13.00%",
    "SA900000BSANR001/SA900000BUCNR008 需求11/24 - - -WW：",
    "2026/11/23",
    # 变体1: 版本号与数量日期同行
    "24 YY90000024 RoHS/UL1007/26AWG/RED/L=305mm/【汇川】; 0.1430 131.56 2026-12-12",
    "26AWG单股多芯",
    "920.000 2026-12-10 A01",
    "DX-900000-06 PCS 13.00%",
    "SA900000BSCRR002 需求12/1 - - -WW：2026/11/23",
    # 变体2: 长规格折行，版本号跟在规格尾巴后；无图号显示 "-"
    "36 YY90000036 RoHS/UL1007/24AWG/YE/BL/RED/BK/115/JST XHP- 0.8180 1,177.92 2026-12-12",
    "24AWG成品线材 4P;RoHS/UL1007/24AWG/YE/BL/RED/BK/115/JST",
    "1,440.000 2026-12-10",
    "XHP-4P A06",
    "- PCS 13.00%",
    "SD900000BSAFR001 需求1/5 - - -WW：2026/11/23",
    # 页眉（跨页时会夹在两项之间），不应被误吸收
    "宁波生久科技有限公司",
    "采 购 单",
    "已审核",
])

# v1.2.4 时代老排版（锚点行仅「项次 YY 单价 金额」，规格在上一行）
OLD_LAYOUT_TEXT = "\n".join([
    "RoHS/UL1007/24AWG/BLACK/L=360/NA【汇川】;",
    "3 YY90000003 0.2000 376.00",
    "24AWG单股多芯",
    "1,880.000 2026/12/10",
    "PCS 13.00%",
    "A02",
    "SA900000BSANR001 需求11/24 - - -WW：2026/11/23",
    "RoHS/UL1007/26AWG/RED/L=300/NA;",
    "4 YY90000004 0.1500 150.00",
    "26AWG成品线材 B/01",
    "1,000.000 2026/12/11",
    "PCS 13.00%",
    "SB900000BHCNR018 生产需求12/1",
])


def _by_seq(items):
    return {it["项次"]: it for it in items}


# --------------------------------------------------------------------------
# 修复A：主路径识别被污染的项次 cell
# --------------------------------------------------------------------------
def test_polluted_seq_cell_is_parsed_as_own_item():
    items = _by_seq(P._parse_table(HEADER_ROWS + [NORMAL_ROW_7, CONT_ROW_7, POLLUTED_ROW_8]))
    assert set(items) == {"7", "8"}
    it = items["8"]
    assert it["料件编号"] == "YY90000008"
    assert it["单价"] == "0.2000"
    assert it["采购数量"] == "1880.000"
    assert it["含税金额"] == "376.00"
    assert it["出货日期"] == "2026-12-10"
    assert it["图号"] == "DX-900000-04"
    assert it["交期回复"] == "2026-12-12\nA"
    # 备注只存在于被污染的 cells[0] 末尾，需还原且折行日期拼回
    assert it["备注"] == "SA900000BSANR001/SA900000BUCNR008 需求11/24 - - -WW：2026/11/23"


def test_polluted_row_does_not_pollute_previous_item_remark():
    items = _by_seq(P._parse_table(HEADER_ROWS + [NORMAL_ROW_7, CONT_ROW_7, POLLUTED_ROW_8]))
    assert items["7"]["备注"] == "SC900000BUZNR001 需求12/5 - - -WW：2026/11/23"


def test_polluted_rows_at_table_start_are_not_dropped():
    """跨页后新表的第一批行就是被污染行（实测第 9~11 项）。"""
    row9 = [POLLUTED_ROW_8[0].replace("8 YY90000008", "9 YY90000009")] + POLLUTED_ROW_8[1:]
    items = _by_seq(P._parse_table(HEADER_ROWS + [row9]))
    assert set(items) == {"9"}


# --------------------------------------------------------------------------
# 修复B：文本兜底兼容生久新版排版
# --------------------------------------------------------------------------
def test_fallback_parses_new_layout():
    it = _by_seq(P._parse_text_fallback(NEW_LAYOUT_TEXT))["9"]
    assert it["料件编号"] == "YY90000009"
    assert it["规格"] == "RoHS/UL1007/24AWG/RED/L=350mm/【汇川】"
    assert (it["单价"], it["含税金额"]) == ("0.2000", "376.00")
    assert (it["采购数量"], it["出货日期"]) == ("1880.000", "2026-12-10")
    assert (it["图号"], it["采购单位"], it["税率"]) == ("DX-900000-05", "PCS", "13.00%")
    assert it["交期回复"] == "2026-12-12\nA"
    assert it["备注"] == "SA900000BSANR001/SA900000BUCNR008 需求11/24 - - -WW：2026/11/23"


def test_fallback_version_on_qty_date_line():
    it = _by_seq(P._parse_text_fallback(NEW_LAYOUT_TEXT))["24"]
    assert (it["采购数量"], it["出货日期"]) == ("920.000", "2026-12-10")
    assert it["交期回复"] == "2026-12-12\nA01"


def test_fallback_version_after_spec_wrap_and_page_header_ignored():
    it = _by_seq(P._parse_text_fallback(NEW_LAYOUT_TEXT))["36"]
    assert it["含税金额"] == "1177.92"
    assert it["交期回复"] == "2026-12-12\nA06"
    assert it["图号"] == "-"
    # 跨页页眉不得被吸进备注
    assert it["备注"] == "SD900000BSAFR001 需求1/5 - - -WW：2026/11/23"


def test_fallback_old_layout_unchanged():
    items = _by_seq(P._parse_text_fallback(OLD_LAYOUT_TEXT))
    a, b = items["3"], items["4"]
    assert a["规格"] == "RoHS/UL1007/24AWG/BLACK/L=360/NA【汇川】"
    assert (a["采购数量"], a["出货日期"], a["交期回复"]) == ("1880.000", "2026/12/10", "A02")
    assert (a["采购单位"], a["税率"], a["图号"]) == ("PCS", "13.00%", "")
    assert b["品名"] == "26AWG成品线材"
    assert b["交期回复"] == "B/01"
    assert b["备注"] == "SB900000BHCNR018 生产需求12/1"


# --------------------------------------------------------------------------
# 第二道防线：项次缺失时全文兜底能补回（新版排版）
# --------------------------------------------------------------------------
def test_post_validate_recovers_missing_items_on_new_layout():
    text = NEW_LAYOUT_TEXT + "\n合计 合计数量: 4,240.00\n采购总含税金额: 1,685.48"
    present = [it for it in P._parse_text_fallback(text) if it["项次"] in ("9", "36")]
    items, w = P._post_validate(present, text)
    # v1.3.0: 项次自检从 1 开始（片段从第 9 项起，1~8 也计入缺失）
    assert w["missing_seq"] == [n for n in range(1, 36) if n != 9]
    assert w["fallback_recovered"] == [24]
    assert sorted(int(i["项次"]) for i in items) == [9, 24, 36]
    assert not w["qty_mismatch"] and not w["amount_mismatch"]


# --------------------------------------------------------------------------
# 其它表格断裂变体（交叉评审 PR#1 仿真 PDF 时发现，v1.2.11 一并加固）
# --------------------------------------------------------------------------
NORMAL_ROW_12 = [
    "12", "YY90000012 RoHS/UL1007/24AWG/YELLOW/L=365mm/NA;\n24AWG单股多芯\n-", None,
    "0.2040\n320.000\nPCS", "65.28\n2026-12-10\n13.00%", "2026-12-12\nA02",
]


def test_orphan_main_row_without_seq_not_merged_into_previous():
    """项次 cell 丢失（为空）、料号列以 YY 开头的主行，及其备注行，都不得并入上一项。"""
    table = HEADER_ROWS + [
        NORMAL_ROW_7, CONT_ROW_7,
        [None, "YY90000008 RoHS/UL1007/24AWG/BLACK/L=350mm/【汇川】;\n24AWG单股多芯\nDX-900000-04",
         None, None, None, None],
        [None, "SA900000BSANR001 需求11/24 - - -WW：\n2026/11/23", None, None, None, None],
    ]
    items = P._parse_table(table)
    assert [i["项次"] for i in items] == ["7"]
    assert items[0]["备注"] == "SC900000BUZNR001 需求12/5 - - -WW：2026/11/23"


def test_subtable_starting_at_part_column_not_merged():
    """表格线断开后切出的子表首列就是 YY 编号，不得并入上一项。"""
    table = [NORMAL_ROW_12, [
        "YY90000010 RoHS/1007/24AWG/RED/L=335mm/NA【汇川】;\n24AWG单股多芯\nDX-900000-01",
        "0.1950\n2,960.000\nPCS", "577.20\n2026-12-10\n13.00%", "2026-12-12\nA",
    ]]
    items = P._parse_table(table)
    assert [i["项次"] for i in items] == ["12"]
    assert items[0]["备注"] == ""


def test_fallback_name_and_qty_on_same_line_with_spec_above():
    """规格单独在锚点上方、品名与数量日期同行，且上一项折行备注尾巴紧挨着。"""
    text = "\n".join([
        "SA900000BSANR001 需求11/24 - - -WW：",
        "2026/11/23",
        "RoHS/1007/24AWG/RED/L=335mm/NA【汇川】;",
        "10 YY90000010 0.1950 577.20 2026-12-12",
        "24AWG单股多芯 2,960.000 2026-12-10",
        "A",
        "DX-900000-01 PCS 13.00%",
        "SB900000BHCNR018 需求12/1 - - -WW：",
        "2026/11/23",
        "14 YY90000014 0.2000 10.00 2026-12-12",
    ])
    items = _by_seq(P._parse_text_fallback(text))
    it = items["10"]
    assert it["规格"] == "RoHS/1007/24AWG/RED/L=335mm/NA【汇川】"
    assert it["品名"] == "24AWG单股多芯"
    assert (it["采购数量"], it["出货日期"]) == ("2960.000", "2026-12-10")
    assert it["交期回复"] == "2026-12-12\nA"
    assert it["备注"] == "SB900000BHCNR018 需求12/1 - - -WW：2026/11/23"
    # 上一项折行备注的日期尾巴不得被当成下一项的规格
    assert items["14"]["规格"] == ""
