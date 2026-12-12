"""核心流水线（v1.3.0 起）—— GUI 与 CLI 共用的唯一业务入口。

原子操作:
    parse(pdf_path)                    -> ParseResult      PDF → 订单项 + 自检告警
    load_mapping(mapping_path)         -> dict             映射表 → {客户料号: {产品编号, 产品名称}}
    convert(pdf_path, mapping_path)    -> ConvertResult    parse + 映射 → 导出行
    export(rows, out_path)             -> str              导出行 → 工厂 ERP 导入 Excel
    snapshot(items, warnings)          -> dict             回归测试/诊断用的稳定 JSON 快照

本模块不依赖 tkinter，可在无界面环境（CLI / CI / Agent）中调用。
"""
import os

import pdf_parser
import code_mapper
import excel_writer
import validator
from config import MAPPING_TABLE_PATH

# golden 快照比对的字段（导出或业务判断会用到的字段；备注/图号不导出，不纳入）
SNAPSHOT_FIELDS = (
    "项次", "料件编号", "单价", "采购数量", "采购单位",
    "含税金额", "出货日期", "税率", "交期回复",
)


class ParseResult(dict):
    """parse() 的返回值: {header, items, warnings, issues}（dict 子类，便于 JSON 序列化）"""


def parse(pdf_path):
    """解析采购单 PDF，并跑完整校验层。

    返回 ParseResult:
        header:   dict  采购单头部（采购单号等）
        items:    list[dict]  订单项（字段见 pdf_parser）
        warnings: dict  解析层自检（项次连续性/合计对账/校验问题，见 pdf_parser._post_validate）
        issues:   list[dict]  校验层问题清单 {level: red|yellow, code, seq, message}
    """
    if not os.path.isfile(pdf_path):
        raise FileNotFoundError(f"PDF 不存在: {pdf_path}")
    header, items, warnings = pdf_parser.parse_purchase_order(pdf_path)
    return ParseResult(
        header=header, items=items, warnings=warnings,
        issues=warnings.get("issues", []),
    )


def load_mapping(mapping_path=None):
    """读取映射表；文件不存在时抛 FileNotFoundError（GUI 自行决定如何提示）"""
    path = mapping_path or MAPPING_TABLE_PATH
    if not os.path.isfile(path):
        raise FileNotFoundError(f"映射表不存在: {path}")
    return code_mapper.load_mapping_table(path)


def convert(pdf_path, mapping_path=None, mapping=None):
    """parse + 映射。mapping 已加载时可直接传入，避免重复读盘。

    返回 dict:
        header, items, warnings, issues  同 parse()
        rows:      list[dict]  导出行（OUTPUT_COLUMNS + 内部 _ 字段）
        unmapped:  list[str]   未映射的客户料号（去重、排序）
        stats:     {total, mapped, unmapped}
        blocking:  bool        存在红色告警（GUI 导出前需二次确认）
    """
    result = parse(pdf_path)
    if mapping is None:
        mapping = load_mapping(mapping_path)
    rows, unmapped = code_mapper.apply_mapping(result["items"], mapping)
    total, mapped, failed = code_mapper.get_mapping_stats(rows)
    result.update(
        rows=rows,
        unmapped=sorted(set(unmapped)),
        stats={"total": total, "mapped": mapped, "unmapped": failed},
        blocking=validator.has_red(result["issues"]),
    )
    return result


def export(rows, out_path):
    """导出工厂 ERP 导入 Excel，返回输出路径"""
    excel_writer.write_output_excel(rows, out_path)
    return out_path


def snapshot(items, warnings):
    """生成稳定的回归快照（golden），只含导出/判断相关字段。"""
    return {
        "item_count": len(items),
        "items": [{k: str(it.get(k, "")) for k in SNAPSHOT_FIELDS} for it in items],
        "expected_total_qty": warnings.get("expected_total_qty"),
        "expected_total_amount": warnings.get("expected_total_amount"),
        "actual_total_qty": round(warnings.get("actual_total_qty", 0.0), 4),
        "actual_total_amount": round(warnings.get("actual_total_amount", 0.0), 4),
    }
