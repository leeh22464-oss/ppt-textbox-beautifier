#!/usr/bin/env python3
"""生成「复制粘贴模板」版 pptx：4 个样式做成静态形状，
供 WPS（无 VBA）/ PowerPoint 复制粘贴使用。"""
import copy
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml import parse_xml
from pptx.oxml.ns import qn, nsdecls

# ---------- 颜色 ----------
C1 = "C0818C"   # 渐变起点
C2 = "8D4D62"   # 渐变终点
CREAM = "F3EAE5"
LINE = "DEB8B3"
DARK = "814A5C"
WHITE = "FFFFFF"
SHADOW = "46232D"

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

# 基准卡片尺寸（与 VBA 版一致的比例）
W = Inches(6.5)
H = Inches(2.4)
X = Inches((13.333 - 6.5) / 2)
Y = Inches(2.3)


def add_shape(slide, shape_type, x, y, w, h, preset=None, rotation=0):
    sh = slide.shapes.add_shape(shape_type, x, y, w, h)
    if preset:
        geom = sh._element.spPr.find(qn("a:prstGeom"))
        geom.set("prst", preset)
    if rotation:
        sh.rotation = rotation
    return sh


def _clear_fills(spPr):
    for tag in ("a:noFill", "a:solidFill", "a:gradFill", "a:blipFill",
                "a:pattFill", "a:grpFill"):
        for el in spPr.findall(qn(tag)):
            spPr.remove(el)


def set_gradient(shape, c1, c2, angle_deg=0):
    spPr = shape._element.spPr
    _clear_fills(spPr)
    xml = (
        f'<a:gradFill {nsdecls("a")}>'
        '<a:gsLst>'
        f'<a:gs pos="0"><a:srgbClr val="{c1}"/></a:gs>'
        f'<a:gs pos="100000"><a:srgbClr val="{c2}"/></a:gs>'
        '</a:gsLst>'
        f'<a:lin ang="{int(angle_deg * 60000)}" scaled="1"/>'
        '</a:gradFill>'
    )
    el = parse_xml(xml)
    geom = spPr.find(qn("a:prstGeom")) or spPr.find(qn("a:custGeom"))
    geom.addnext(el)


def set_solid(shape, hexcolor):
    shape.fill.solid()
    shape.fill.fore_color.rgb = RGBColor.from_string(hexcolor)


def set_line(shape, hexcolor, width_pt=1.0):
    shape.line.color.rgb = RGBColor.from_string(hexcolor)
    shape.line.width = Pt(width_pt)


def no_line(shape):
    shape.line.fill.background()


def add_text(shape, text, size_pt, color_hex, bold=False,
             align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    tf = shape.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(0.08)
    tf.margin_right = Inches(0.08)
    tf.margin_top = Inches(0.02)
    tf.margin_bottom = Inches(0.02)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.size = Pt(size_pt)
    r.font.bold = bold
    r.font.color.rgb = RGBColor.from_string(color_hex)
    r.font.name = "微软雅黑"


def set_adjust(shape, value):
    try:
        shape.adjustments[0] = value
    except Exception:
        pass


def add_shadow(shape):
    spPr = shape._element.spPr
    xml = (
        f'<a:effectLst {nsdecls("a")}>'
        f'<a:outerShdw blurRad="102870" dist="38100" dir="5400000" rotWithShape="0">'
        f'<a:srgbClr val="{SHADOW}"><a:alpha val="45000"/></a:srgbClr>'
        '</a:outerShdw></a:effectLst>'
    )
    el = parse_xml(xml)
    ln = spPr.find(qn("a:ln"))
    if ln is not None:
        ln.addnext(el)
    else:
        fill = spPr.find(qn("a:gradFill")) or spPr.find(qn("a:solidFill"))
        geom = spPr.find(qn("a:prstGeom"))
        geom.addnext(el) if fill is None else fill.addnext(el)


# ---------- 基础卡片（米色 + 描边） ----------
def base_card(slide, x=X, y=Y, w=W, h=H):
    card = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, h)
    set_adjust(card, 0.10)
    set_solid(card, CREAM)
    set_line(card, LINE, 1.0)
    return card


def gradient_deco(slide, x, y, w, h, adj=0.12, shape_type=MSO_SHAPE.ROUNDED_RECTANGLE, preset=None):
    sh = add_shape(slide, shape_type, x, y, w, h, preset=preset)
    set_adjust(sh, adj)
    set_gradient(sh, C1, C2, 0)
    no_line(sh)
    return sh


# ---------- 样式 1：叠放卡片 ----------
def style1(slide):
    x, y, w, h = X, Y, W, H
    mn = min(w, h)
    gradient_deco(slide, x - 0.05 * w, y + 0.06 * h, w, h, 0.12)
    ring_size = 0.32 * mn
    ring = add_shape(slide, MSO_SHAPE.DONUT,
                     x + w - ring_size * 0.62, y + 0.01 * h,
                     ring_size, ring_size)
    set_gradient(ring, C1, C2, 0)
    no_line(ring)
    card = base_card(slide, x, y, w, h)
    add_text(card, "双击编辑文字", 28, C2, bold=True)
    cd = 0.17 * mn
    circ = add_shape(slide, MSO_SHAPE.OVAL,
                     x + w - cd * 0.72, y + 0.05 * h, cd, cd)
    set_gradient(circ, C1, C2, 0)
    no_line(circ)


# ---------- 样式 2：互锁标签 ----------
def style2(slide):
    x, y, w, h = X, Y, W, H
    base_card(slide, x, y, w, h)
    bar_w, bar_h = 0.66 * w, 0.30 * h
    bar_x, bar_y = x - 0.03 * w, y - 0.06 * h
    bar = gradient_deco(slide, bar_x, bar_y, bar_w, bar_h, 0.20)
    tri = add_shape(slide, MSO_SHAPE.RIGHT_TRIANGLE,
                    bar_x + bar_w - bar_h * 0.18, bar_y, bar_h, bar_h,
                    rotation=90)
    set_solid(tri, DARK)
    no_line(tri)
    add_text(bar, "双击编辑文字", 32, WHITE, bold=True,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    tab_w, tab_h = 0.36 * w, 0.24 * h
    tab = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE,
                    x + w - tab_w + 0.04 * w, y + h - tab_h + 0.05 * h,
                    tab_w, tab_h)
    set_adjust(tab, 0.16)
    set_solid(tab, DARK)
    set_line(tab, LINE, 0.75)


# ---------- 样式 3：帽檐叠放 ----------
def style3(slide):
    x, y, w, h = X, Y, W, H
    base_card(slide, x, y, w, h)
    cap_h = 0.36 * h
    cap_d = add_shape(slide, MSO_SHAPE.RECTANGLE, x, y - 0.02 * h, w, cap_h,
                      preset="round2SameRectangle")
    set_solid(cap_d, DARK)
    no_line(cap_d)
    cap_g = add_shape(slide, MSO_SHAPE.RECTANGLE, x, y - 0.06 * h, w, cap_h,
                      preset="round2SameRectangle")
    set_gradient(cap_g, C1, C2, 0)
    no_line(cap_g)
    add_text(cap_g, "双击编辑文字", 34, WHITE, bold=True,
             align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# ---------- 样式 4：底部卡槽 ----------
def style4(slide):
    x, y, w, h = X, Y, W, H
    base_card(slide, x, y, w, h)
    slot_h, slot_w = 0.38 * h, 0.98 * w
    slot_x = x + 0.01 * w
    slot_y = y + h - slot_h * 0.72
    slot = add_shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, slot_x, slot_y, slot_w, slot_h)
    set_adjust(slot, 0.18)
    set_gradient(slot, C1, DARK, 90)
    no_line(slot)
    add_shadow(slot)
    # 用卡片色椭圆覆盖椭圆区域，模拟「剪除」出的凹弧
    ell_w, ell_h = slot_w * 0.55, slot_h * 0.95
    ell_x = slot_x + slot_w * 0.225
    ell_y = slot_y - ell_h * 0.50
    fake = add_shape(slide, MSO_SHAPE.OVAL, ell_x, ell_y, ell_w, ell_h)
    set_solid(fake, CREAM)
    no_line(fake)
    # 文字单独放文本框，避免被覆盖椭圆挡住
    tb = slide.shapes.add_textbox(slot_x, slot_y, slot_w, slot_h)
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.margin_left = tf.margin_right = Inches(0.1)
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = "双击编辑文字"
    r.font.size = Pt(40)
    r.font.bold = True
    r.font.color.rgb = RGBColor.from_string(WHITE)
    r.font.name = "微软雅黑"


STYLES = [
    ("样式1 · 叠放卡片", style1),
    ("样式2 · 互锁标签", style2),
    ("样式3 · 帽檐叠放", style3),
    ("样式4 · 底部卡槽", style4),
]

INSTR = "用法：框选本页的装饰图形（不含本说明文字）→ Ctrl+C → 到目标页 Ctrl+V → 双击文字修改"


def main():
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H
    blank = prs.slide_layouts[6]
    for title, fn in STYLES:
        slide = prs.slides.add_slide(blank)
        t = slide.shapes.add_textbox(Inches(0.6), Inches(0.5), Inches(8), Inches(0.6))
        r = t.text_frame.paragraphs[0].add_run()
        r.text = title
        r.font.size = Pt(28)
        r.font.bold = True
        r.font.color.rgb = RGBColor.from_string(DARK)
        r.font.name = "微软雅黑"
        fn(slide)
        note = slide.shapes.add_textbox(Inches(0.6), Inches(6.9), Inches(12), Inches(0.5))
        r2 = note.text_frame.paragraphs[0].add_run()
        r2.text = INSTR
        r2.font.size = Pt(14)
        r2.font.color.rgb = RGBColor.from_string("8A7A7E")
        r2.font.name = "微软雅黑"
    out = "/home/ubuntu/projects/textbox-beautifier/文本框美化模板.pptx"
    prs.save(out)
    print("saved", out)


if __name__ == "__main__":
    main()
