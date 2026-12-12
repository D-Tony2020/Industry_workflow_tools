"""仿真生久采购单 PDF 生成器（v1.2.11 回归测试夹具，仅开发期使用，不进打包）。

按 久益11-16.pdf 第 2 页截图复刻版式: 6 列表格、每项 主行(3 行) + 备注行，
「理论交期」列 = 日期 + 版本号；第 8-11 项备注折成两行（第二行只剩日期）。
原 PDF 未取得，以下几何参数均为按截图估计。

依赖: reportlab + 一个 CJK TTF/TTC 字体（--font）。
用法:
  python gen_sim_po.py OUT.pdf                    # 版式正常（表格线完整）
  python gen_sim_po.py OUT.pdf --vgap             # 折行备注行的竖向边框不随行高增长
  python gen_sim_po.py OUT.pdf --gap              # 折行项的项次列底边缺失
  python gen_sim_po.py OUT.pdf --vgap --spec-raise 6   # 规格文字比料号高 6pt（文本里单独成行）
"""
import sys, argparse
from reportlab.pdfgen import canvas
from reportlab.lib.pagesizes import A4
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.ttfonts import TTFont

W, H = A4
L, C1, C2, C3, C4, C5, R = 20, 53, 158, 367, 439, 510, 580
MAIN_H, REM_H, REM_LINE = 50, 15, 11

def make_items(n, wrap):
    items = []
    for s in range(1, n + 1):
        if s in (8, 9, 10, 11):
            spec = {8: "RoHS/UL1007/24AWG/BLACK/L=350mm/【汇川】;", 9: "RoHS/UL1007/24AWG/RED/L=350mm/【汇川】;",
                    10: "RoHS/1007/24AWG/RED/L=335mm/NA【汇川】;", 11: "RoHS/1007/24AWG/BLACK/L=335mm/NA【汇川】;"}[s]
            yy = {8: "YY60030113", 9: "YY60030114", 10: "YY60030130", 11: "YY60030131"}[s]
            price, qty, amt = ("0.2000", "1,880.000", "376.00") if s in (8, 9) else ("0.1950", "2,960.000", "577.20")
            dwg = "DX-170406-05" if s in (8, 9) else "DX-170714-01"
            remark = ("SA240925BSANR001/SA240925BUCNR008/SD240925RUCNR001  需求11/24   -    -          -WW:"
                      if s in (8, 9) else
                      "SB240825BHCNR018/SB240825BHCRR001/SB240825RUCNR001  需求12/1   -    -          -WW:")
            ver = "A"
        else:
            spec = "RoHS/UL1007/24AWG/BLUE/L=%dmm/NA;" % (300 + s)
            yy = "YY600302%02d" % s
            price, qty, amt = "0.2100", "322.000", "67.62"
            dwg = "-"
            remark = "SJ241238BSAFR035  需求3/1   -    -          -WW:"
            ver = "A02"
        wrapped = s in wrap
        items.append(dict(seq=s, yy=yy, spec=spec, name="24AWG单股多芯", dwg=dwg, price=price, qty=qty,
                          amt=amt, date="2026-12-10", tax="13.00%", lt="2026-12-12", ver=ver,
                          remark=remark if wrapped else remark + "  2026/11/23", wrapped=wrapped))
    return items

def rtext(c, x, y, s, font="CN", size=9):
    c.setFont(font, size); c.drawRightString(x, y, s)

def ltext(c, x, y, s, font="CN", size=9):
    c.setFont(font, size); c.drawString(x, y, s)

def draw_header(c, first):
    c.setFont("CN", 14); c.drawCentredString(W / 2, H - 40, "宁波生久科技有限公司")
    c.setFont("CN", 13); c.drawCentredString(W / 2, H - 60, "采 购 单")
    ltext(c, 20, H - 90, "编号:   635748340"); ltext(c, 360, H - 90, "采购单号: PM71-GS-261116000090")
    ltext(c, 20, H - 102, "供应商:   宁波市久益电子有限公司"); ltext(c, 360, H - 102, "采购日期: 2026/11/16")
    ltext(c, 20, H - 114, "联系人:   张启宇"); ltext(c, 360, H - 114, "付款条件: 月结60天")
    top = H - 125
    # header block 4 lines
    hdr = [("项次", "料件编号", "规格", "单价", "含税金额", "理论交期"), ("", "品名", "", "采购数量", "到货日期", ""),
           ("", "图号", "对应零件号", "采购单位", "税率", ""), ("", "备注", "", "", "", "")]
    c.setLineWidth(0.6)
    hh = 4 * 11 + 2
    c.line(L, top, R, top); c.line(L, top - hh, R, top - hh)
    for x in (L, C1, R):
        c.line(x, top, x, top - hh)
    for x in (C2, C3, C4, C5):
        c.line(x, top, x, top - 3 * 11 - 1)
    for i, row in enumerate(hdr):
        y = top - 9 - i * 11
        for x, t in zip((L, C1, C2, C3, C4, C5), row):
            if t:
                ltext(c, x + 2, y, t)
    return top - hh

SPEC_RAISE = 2

def draw_item(c, y, it, prev_wrapped=False, gap=False, vgap=False):
    rem_h = REM_H + (REM_LINE if it["wrapped"] else 0)
    total = MAIN_H + rem_h
    c.setLineWidth(0.6)
    c.line(C1 if (gap and prev_wrapped) else L, y, R, y)  # item top
    vb = y - total + (REM_LINE if (vgap and it["wrapped"]) else 0)  # Crystal-style: borders don't grow
    c.line(L, y, L, vb); c.line(R, y, R, vb)
    c.line(C1, y, C1, vb)
    c.line(C1, y - MAIN_H, R, y - MAIN_H)  # main/remark split
    c.line(C2, y, C2, y - MAIN_H + 4)      # short line like screenshot
    for x in (C3, C4, C5):
        c.line(x, y, x, y - MAIN_H)
    b1, b2, b3 = y - 11, y - 27, y - 43
    ltext(c, L + 6, b1, str(it["seq"]))
    ltext(c, C1 + 2, b1, it["yy"])
    ltext(c, C2 + 2, b1 + SPEC_RAISE, it["spec"], size=7)
    rtext(c, C4 - 2, b1, it["price"]); rtext(c, C5 - 2, b1, it["amt"]); ltext(c, C5 + 2, b1, it["lt"])
    ltext(c, C1 + 2, b2 + 4, it["name"], size=7)
    rtext(c, C4 - 2, b2, it["qty"]); rtext(c, C5 - 2, b2, it["date"])
    c.setFont("Times-Roman", 9); c.drawCentredString((C5 + R) / 2, b2 - 7, it["ver"])
    ltext(c, C1 + 2, b3, it["dwg"]); ltext(c, C3 + 2, b3, "PCS"); rtext(c, C5 - 2, b3, it["tax"])
    ry = y - MAIN_H - 11
    ltext(c, C1 + 2, ry, it["remark"])
    if it["wrapped"]:
        ltext(c, C1 + 2, ry - REM_LINE, "2026/11/23")
    c.line(C1 if (gap and it["wrapped"]) else L, y - total, R, y - total)
    return y - total

def main():
    ap = argparse.ArgumentParser(); ap.add_argument("out")
    ap.add_argument("--wrap-items", default="8,9,10,11"); ap.add_argument("--items", type=int, default=36)
    ap.add_argument("--gap", action="store_true", help="wrapped rows lose the 项次-column bottom border")
    ap.add_argument("--vgap", action="store_true", help="wrapped rows: vertical borders do not grow with the remark")
    ap.add_argument("--spec-raise", type=float, default=2, help="pt the 规格 text sits above the 料号 baseline")
    ap.add_argument("--font", default="/usr/share/fonts/truetype/wqy/wqy-zenhei.ttc")
    a = ap.parse_args()
    pdfmetrics.registerFont(TTFont("CN", a.font, subfontIndex=0))
    global SPEC_RAISE; SPEC_RAISE = a.spec_raise
    wrap = {int(x) for x in a.wrap_items.split(",") if x}
    items = make_items(a.items, wrap)
    c = canvas.Canvas(a.out, pagesize=A4)
    y = draw_header(c, True)
    page_break_before = {9}
    prev = False
    for it in items:
        need = MAIN_H + REM_H + (REM_LINE if it["wrapped"] else 0)
        if it["seq"] in page_break_before or y - need < 60:
            c.showPage(); y = draw_header(c, False); prev = False
        y = draw_item(c, y, it, prev, a.gap, a.vgap); prev = it["wrapped"]
    tq = sum(float(i["qty"].replace(",", "")) for i in items)
    ta = sum(float(i["amt"]) for i in items)
    if y < 80:
        c.showPage(); y = H - 60
    ltext(c, 20, y - 20, "合计数量: %s    采购总含税金额: %.2f" % (f"{tq:,.0f}", ta))
    c.save()
    print("items", len(items), "qty", tq, "amt", round(ta, 2))

main()
