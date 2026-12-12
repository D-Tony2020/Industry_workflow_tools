"""解析结果校验层（v1.3.0 起）。

原则: 只检测、只报警，绝不修改解析出的任何字段值。
被 pdf_parser._post_validate 在解析末尾调用，结果写入 warnings["issues"]。

问题等级:
    red    确定性错误，导出的数据一定有问题（GUI 导出前强制二次确认）
    yellow 可疑或无法自证，提示人工留意，不拦截

问题代码（code）一览，供 Agent/CLI 按代码分流:
    SEQ_MISSING_UNRESOLVED  red     项次缺失且全文兜底也补不回
    SEQ_RECOVERED           yellow  项次缺失但兜底已补回（结果可信，提示源 PDF 排版异常）
    SEQ_DUPLICATE           red     同一项次出现多次（会重复导出、数量翻倍）
    QTY_TOTAL_MISMATCH      red     各项数量之和 ≠ PDF 合计数量
    AMOUNT_TOTAL_MISMATCH   red     各项金额之和 ≠ PDF 采购总含税金额
    NO_TOTALS               yellow  PDF 中找不到合计行，无法对账（结尾漏项将无法被发现）
    YY_MISSING              red     订单项没有客户料号（无法映射）
    QTY_INVALID             red     采购数量为空或不是数字（导出数量会错）
    PRICE_INVALID           yellow  单价为空或不是数字
    AMOUNT_INVALID          yellow  含税金额为空或不是数字
    LINE_AMOUNT_MISMATCH    yellow  单价 × 数量 与 含税金额 不一致
    UNIT_UNKNOWN            yellow  采购单位不在已知单位表中
    DATE_INVALID            yellow  出货日期为空或无法解析（计划结束时间将退化为今天/原样）
"""
import re
from datetime import datetime

from config import KNOWN_UNITS

RED = "red"
YELLOW = "yellow"

_DATE_FORMATS = ("%Y-%m-%d", "%Y/%m/%d", "%Y.%m.%d")


def _num(value):
    """宽松转数字；失败返回 None"""
    if value is None:
        return None
    s = str(value).replace(",", "").strip()
    if not s:
        return None
    try:
        return float(s)
    except ValueError:
        return None


def _date_ok(value):
    s = str(value or "").strip()
    for fmt in _DATE_FORMATS:
        try:
            datetime.strptime(s, fmt)
            return True
        except ValueError:
            continue
    return False


def _issue(level, code, message, seq=None):
    return {"level": level, "code": code, "seq": seq, "message": message}


def validate(items, warnings):
    """对解析结果做全量校验，返回 issues 列表（按出现顺序）。

    参数:
        items:    pdf_parser 输出的订单项列表
        warnings: _post_validate 已算好的自检字典（项次/对账结果）
    """
    issues = []

    # ---- 文档级 ----
    if warnings.get("fallback_unresolved"):
        issues.append(_issue(
            RED, "SEQ_MISSING_UNRESOLVED",
            f"项次缺失（兜底补不回）: {warnings['fallback_unresolved']}，请人工核对原 PDF",
        ))
    elif warnings.get("fallback_recovered"):
        issues.append(_issue(
            YELLOW, "SEQ_RECOVERED",
            f"解析层自动兜底已补回项次: {warnings['fallback_recovered']}，结果可信",
        ))

    seq_count = {}
    for it in items:
        seq = str(it.get("项次", "")).strip()
        seq_count[seq] = seq_count.get(seq, 0) + 1
    dups = sorted((s for s, c in seq_count.items() if c > 1 and s),
                  key=lambda s: int(s) if s.isdigit() else 0)
    if dups:
        issues.append(_issue(RED, "SEQ_DUPLICATE", f"项次重复出现: {dups}（会被重复导出）"))

    if warnings.get("qty_mismatch"):
        issues.append(_issue(
            RED, "QTY_TOTAL_MISMATCH",
            f"合计数量对账失败: PDF 声明 {warnings.get('expected_total_qty')}，"
            f"实际汇总 {warnings.get('actual_total_qty', 0):.2f}",
        ))
    if warnings.get("amount_mismatch"):
        issues.append(_issue(
            RED, "AMOUNT_TOTAL_MISMATCH",
            f"合计金额对账失败: PDF 声明 {warnings.get('expected_total_amount')}，"
            f"实际汇总 {warnings.get('actual_total_amount', 0):.2f}",
        ))
    if warnings.get("expected_total_qty") is None and warnings.get("expected_total_amount") is None:
        issues.append(_issue(
            YELLOW, "NO_TOTALS",
            "PDF 中找不到「合计数量 / 采购总含税金额」，无法对账，请人工核对项数与总数",
        ))

    # ---- 逐项 ----
    for it in items:
        seq = str(it.get("项次", "")).strip() or None
        tag = f"第 {seq} 项" if seq else "某项"

        if not str(it.get("料件编号", "")).strip():
            issues.append(_issue(RED, "YY_MISSING", f"{tag}缺少客户料号", seq))

        qty = _num(it.get("采购数量"))
        price = _num(it.get("单价"))
        amount = _num(it.get("含税金额"))

        if qty is None:
            issues.append(_issue(
                RED, "QTY_INVALID",
                f"{tag}采购数量无法识别（原值: {it.get('采购数量')!r}）", seq))
        if price is None:
            issues.append(_issue(
                YELLOW, "PRICE_INVALID", f"{tag}单价无法识别（原值: {it.get('单价')!r}）", seq))
        if amount is None:
            issues.append(_issue(
                YELLOW, "AMOUNT_INVALID",
                f"{tag}含税金额无法识别（原值: {it.get('含税金额')!r}）", seq))

        if None not in (qty, price, amount):
            expect = qty * price
            tol = max(0.05, abs(amount) * 0.005)
            if abs(expect - amount) > tol:
                issues.append(_issue(
                    YELLOW, "LINE_AMOUNT_MISMATCH",
                    f"{tag}单价×数量={expect:.2f} 与含税金额 {amount:.2f} 不一致", seq))

        unit = str(it.get("采购单位", "")).strip()
        if unit and unit.upper() not in KNOWN_UNITS:
            issues.append(_issue(YELLOW, "UNIT_UNKNOWN", f"{tag}采购单位「{unit}」不在已知单位表中", seq))

        if not _date_ok(it.get("出货日期")):
            issues.append(_issue(
                YELLOW, "DATE_INVALID",
                f"{tag}出货日期无法识别（原值: {it.get('出货日期')!r}）", seq))

    return issues


def has_red(issues):
    return any(i.get("level") == RED for i in issues or [])


def summarize(issues):
    """{red: n, yellow: n}"""
    out = {RED: 0, YELLOW: 0}
    for i in issues or []:
        out[i.get("level", YELLOW)] = out.get(i.get("level", YELLOW), 0) + 1
    return out


# 供 pdf_parser 构造单位正则使用
def unit_regex_alternation():
    """按长度降序生成单位正则分支（避免 PC 抢先匹配 PCS）"""
    units = sorted(KNOWN_UNITS, key=len, reverse=True)
    return "|".join(re.escape(u) for u in units)
