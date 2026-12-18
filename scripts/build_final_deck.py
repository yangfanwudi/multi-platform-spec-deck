import os
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

# ---------------------------------------------------------------------------
# Paths
# ---------------------------------------------------------------------------
import sys
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
ASSETS   = os.path.abspath(os.path.join(BASE_DIR, '..', 'assets'))
OUT_PPTX = sys.argv[1] if len(sys.argv) > 1 else os.path.abspath(os.path.join(BASE_DIR, '..', 'examples', '三端设计规范对比_重绘.pptx'))

IMG_COVER       = os.path.join(ASSETS, '3d', 'cover_hero_rgba.png')
IMG_IOS         = os.path.join(ASSETS, '3d', 'ios_glass_rgba.png')
IMG_ANDROID     = os.path.join(ASSETS, '3d', 'android_layers_rgba.png')
IMG_HARMONY_DEV = os.path.join(ASSETS, '3d', 'harmony_devices_gpt_blend.png')
IMG_HARMONY_MOT = os.path.join(ASSETS, 'charts', 'harmony_motion_lg.png')
IMG_P10_DAY     = os.path.join(ASSETS, '3d', 'p10_bend_day_rgba.png')
IMG_P10_NIGHT   = os.path.join(ASSETS, '3d', 'p10_mobile_night_blend.png')
IMG_P11_PRISM   = os.path.join(ASSETS, '3d', 'p11_prism_rgba.png')

BG_IOS          = os.path.join(ASSETS, 'backgrounds', 'bg_ios.jpg')
BG_AND          = os.path.join(ASSETS, 'backgrounds', 'bg_and.jpg')
BG_HAR          = os.path.join(ASSETS, 'backgrounds', 'bg_har.jpg')
BG_WARM         = os.path.join(ASSETS, 'backgrounds', 'bg_warm.jpg')
GLOBE_CRISP     = os.path.join(ASSETS, 'motifs', 'globe_crisp.png')
GLOBE_GHOST     = os.path.join(ASSETS, 'motifs', 'globe_ghost.png')

# ---------------------------------------------------------------------------
# Palette
# ---------------------------------------------------------------------------
C_DARK_BG      = RGBColor(0x0B, 0x0F, 0x17)
C_DARK_LINE    = RGBColor(0x23, 0x2F, 0x45)
C_DARK_TICK    = RGBColor(0x33, 0x41, 0x55)
C_DARK_TEXT    = RGBColor(0xF8, 0xFA, 0xFC)
C_DARK_BODY    = RGBColor(0xCB, 0xD5, 0xE1)
C_DARK_MUTED   = RGBColor(0x94, 0xA3, 0xB8)

C_LIGHT_BG     = RGBColor(0xF6, 0xF7, 0xF9)
C_WHITE        = RGBColor(0xFF, 0xFF, 0xFF)
C_LIGHT_CARD   = RGBColor(0xEE, 0xF1, 0xF5)
C_LIGHT_LINE   = RGBColor(0xD5, 0xDC, 0xE6)
C_LIGHT_TICK   = RGBColor(0xB8, 0xC2, 0xD0)
C_LIGHT_TEXT   = RGBColor(0x11, 0x18, 0x27)
C_LIGHT_BODY   = RGBColor(0x33, 0x3D, 0x4B)
C_LIGHT_MUTED  = RGBColor(0x64, 0x6D, 0x7B)

C_IOS          = RGBColor(0x1F, 0x29, 0x37)
C_IOS_SOFT     = RGBColor(0xE8, 0xEB, 0xEF)
C_IOS_LINE     = RGBColor(0xCF, 0xD5, 0xDD)
C_IOS_BLUE     = RGBColor(0x00, 0x7A, 0xFF)
C_IOS_DARK     = RGBColor(0xE2, 0xE8, 0xF0)

C_AND          = RGBColor(0x15, 0x80, 0x3D)
C_AND_BRIGHT   = RGBColor(0x22, 0xC5, 0x5E)
C_AND_SOFT     = RGBColor(0xDC, 0xF7, 0xE6)
C_AND_LINE     = RGBColor(0xB8, 0xE4, 0xC8)
C_AND_DARK     = RGBColor(0x4A, 0xDE, 0x80)

C_HAR          = RGBColor(0x0A, 0x59, 0xF7)
C_HAR_SOFT     = RGBColor(0xDE, 0xEB, 0xFF)
C_HAR_LINE     = RGBColor(0xBF, 0xD6, 0xFC)
C_HAR_DARK     = RGBColor(0x5B, 0x9B, 0xFF)

C_RED          = RGBColor(0xC8, 0x23, 0x23)
C_RED_SOFT     = RGBColor(0xFD, 0xE8, 0xE8)
C_RED_LINE     = RGBColor(0xF5, 0xC2, 0xC2)
C_RED_DARK     = RGBColor(0xF8, 0x71, 0x71)
C_SPARK        = RGBColor(0xD9, 0x77, 0x06)
C_SPARK_DARK   = RGBColor(0xF5, 0x9E, 0x0B)

FONT_CN   = "Noto Sans SC"
FONT_MONO = "Consolas"

SW, SH = Inches(13.333), Inches(7.5)
ML, MR = 0.64, 0.64
CW = 13.333 - ML - MR

# ---------------------------------------------------------------------------
# Helpers — shadow-free flat precision + reusable editorial drafting motifs
# ---------------------------------------------------------------------------
def kill_shadow(sh):
    sh.shadow.inherit = False
    sp = sh._element
    spPr = sp.spPr
    eff = spPr.find(qn("a:effectLst"))
    if eff is not None:
        spPr.remove(eff)
    spPr.append(parse_xml('<a:effectLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"/>'))
    style = sp.find(qn("p:style"))
    if style is not None:
        eref = style.find(qn("a:effectRef"))
        if eref is not None:
            eref.set("idx", "0")

def set_run_font(run, size_pt, color, bold=False, font_name=FONT_CN):
    run.font.name = font_name
    run.font.size = Pt(size_pt)
    run.font.bold = bold
    run.font.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:latin", "a:ea", "a:cs"):
        el = rPr.find(qn(tag))
        if el is None:
            el = parse_xml(f'<{tag} xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" typeface="{font_name}"/>')
            rPr.append(el)
        else:
            el.set("typeface", font_name)

def set_bg(slide, color):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color

def set_bg_pic(slide, path):
    slide.shapes.add_picture(path, Inches(0), Inches(0), width=SW, height=SH)

def add_rect(slide, x, y, w, h, fill=None, line=None, line_pt=0.75, rounded=False, radius=0.12):
    stype = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(stype, Inches(x), Inches(y), Inches(w), Inches(h))
    kill_shadow(sh)
    if rounded:
        try:
            sh.adjustments[0] = radius
        except Exception:
            pass
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
    return sh

def add_oval(slide, x, y, w, h, fill=None, line=None, line_pt=0.75):
    sh = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
    kill_shadow(sh)
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
    return sh

def add_diamond(slide, x, y, w, h, fill=None, line=None, line_pt=1.0):
    sh = slide.shapes.add_shape(MSO_SHAPE.DIAMOND, Inches(x), Inches(y), Inches(w), Inches(h))
    kill_shadow(sh)
    if fill is None:
        sh.fill.background()
    else:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    if line is None:
        sh.line.fill.background()
    else:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
    return sh

def add_line(slide, x, y, w, color, thickness_pt=0.75):
    return add_rect(slide, x, y, w, max(thickness_pt / 72.0, 0.008), fill=color, line=None)

def add_vline(slide, x, y, h, color, thickness_pt=0.75):
    return add_rect(slide, x, y, max(thickness_pt / 72.0, 0.008), h, fill=color, line=None)

def add_text(slide, x, y, w, h, text, size=12, color=C_LIGHT_TEXT, bold=False,
             align=PP_ALIGN.LEFT, valign=MSO_ANCHOR.TOP, line_spacing=1.34,
             font_name=FONT_CN):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
    tf.vertical_anchor = valign
    for i, ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        r = p.add_run()
        r.text = ln
        set_run_font(r, size, color, bold=bold, font_name=font_name)
    return tb

def add_rich_text(slide, x, y, w, h, paragraphs, align=PP_ALIGN.LEFT,
                  valign=MSO_ANCHOR.TOP, line_spacing=1.36):
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
    tf.vertical_anchor = valign
    for pi, runs in enumerate(paragraphs):
        p = tf.paragraphs[0] if pi == 0 else tf.add_paragraph()
        p.alignment = align
        p.line_spacing = line_spacing
        for item in runs:
            if len(item) == 5:
                s, sz, col, bld, fn = item
            else:
                s, sz, col, bld = item
                fn = FONT_CN
            r = p.add_run()
            r.text = s
            set_run_font(r, sz, col, bold=bld, font_name=fn)
    return tb

def add_pill(slide, x, y, w, h, text, bg, fg, size=8.8, bold=True, line=None, line_pt=0.65,
             font_name=FONT_CN):
    sh = add_rect(slide, x, y, w, h, fill=bg, line=line, line_pt=line_pt, rounded=True, radius=0.5)
    tf = sh.text_frame
    tf.word_wrap = False
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = Inches(0)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    r = p.add_run()
    r.text = text
    set_run_font(r, size, fg, bold=bold, font_name=font_name)
    return sh

def add_dot_rating(slide, x, y, filled, total=5, d=0.095, gap=0.036, on_col=C_IOS, off_col=None):
    if off_col is None:
        off_col = RGBColor(0xD8, 0xD2, 0xC8)
    for i in range(total):
        add_oval(slide, x + i * (d + gap), y, d, d, fill=(on_col if i < filled else off_col))

# ---- NEW EDITORIAL DRAFTING MOTIFS (inspired by user's 5 references!) ----
def add_crosshair(slide, cx, cy, sz=0.14, col=C_LIGHT_TICK, pt=0.7):
    add_line(slide, cx - sz / 2, cy, sz, col, thickness_pt=pt)
    add_vline(slide, cx, cy - sz / 2, sz, col, thickness_pt=pt)

def add_corner_brackets(slide, x, y, w, h, arm=0.17, col=C_LIGHT_TICK, pt=0.8):
    # Top-left
    add_line(slide, x, y, arm, col, pt)
    add_vline(slide, x, y, arm, col, pt)
    # Top-right
    add_line(slide, x + w - arm, y, arm, col, pt)
    add_vline(slide, x + w, y, arm, col, pt)
    # Bottom-left
    add_line(slide, x, y + h, arm, col, pt)
    add_vline(slide, x, y + h - arm, arm, col, pt)
    # Bottom-right
    add_line(slide, x + w - arm, y + h, arm, col, pt)
    add_vline(slide, x + w, y + h - arm, arm, col, pt)

def add_barcode(slide, x, y, h, col, widths=None, gap=0.022):
    if widths is None:
        widths = [0.028, 0.012, 0.012, 0.036, 0.014, 0.026, 0.012, 0.040, 0.012, 0.020, 0.012, 0.030]
    cx = x
    for bw in widths:
        add_rect(slide, cx, y, bw, h, fill=col)
        cx += bw + gap
    return cx - x

def add_ruler_strip(slide, x, y, w, tick_col, label_col, labels=None, major_step=None):
    """Subtle technical UI spec ruler bar along slide margins."""
    add_line(slide, x, y, w, tick_col, thickness_pt=0.55)
    n_ticks = 48
    step = w / n_ticks
    for i in range(n_ticks + 1):
        is_maj = (i % 8 == 0)
        is_mid = (i % 4 == 0)
        th = 0.085 if is_maj else (0.055 if is_mid else 0.032)
        add_vline(slide, x + i * step, y, th, tick_col, thickness_pt=0.65 if is_maj else 0.45)
    if labels:
        ln = len(labels)
        for li, lab in enumerate(labels):
            lx = x + (w / max(ln - 1, 1)) * li
            al = PP_ALIGN.LEFT if li == 0 else (PP_ALIGN.RIGHT if li == ln - 1 else PP_ALIGN.CENTER)
            ox = lx if li == 0 else (lx - 0.85 if li == ln - 1 else lx - 0.425)
            add_text(slide, ox, y + 0.09, 0.85, 0.16, lab, size=6.9, color=label_col,
                     align=al, font_name=FONT_MONO)

def add_editorial_seal(slide, cx, cy, d, ring_col, fg, top_txt, mid_txt="✦", bot_txt="", fill=None):
    """Double-ring editorial stamp inspired by design monograph badges."""
    x, y = cx - d / 2, cy - d / 2
    add_oval(slide, x, y, d, d, fill=fill, line=ring_col, line_pt=0.95)
    pad = 0.075
    add_oval(slide, x + pad, y + pad, d - pad * 2, d - pad * 2, fill=None, line=ring_col, line_pt=0.5)
    add_text(slide, x, y + d * 0.21, d, 0.18, top_txt, size=7.2, color=fg, bold=True,
             align=PP_ALIGN.CENTER, font_name=FONT_MONO)
    add_text(slide, x, y + d * 0.39, d, 0.22, mid_txt, size=10.5, color=fg, bold=True,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
    if bot_txt:
        add_text(slide, x, y + d * 0.63, d, 0.18, bot_txt, size=6.8, color=fg, bold=True,
                 align=PP_ALIGN.CENTER, font_name=FONT_MONO)

def add_header(slide, kicker, page_num, title, subtitle, spec_tag="", dark=False, accent=C_HAR,
               title_w=None):
    # Subtle kicker + 4-point spark + accent bar
    add_rect(slide, ML, 0.48, 0.26, 0.052, fill=accent)
    add_text(slide, ML + 0.36, 0.37, 5.2, 0.26, f"✦  {kicker}", size=9.8, color=accent, bold=True)
    # Right metadata with optional barcode spec tag
    cnt_col = C_DARK_MUTED if dark else C_LIGHT_MUTED
    tick_col = C_DARK_TICK if dark else C_LIGHT_TICK
    if spec_tag:
        add_text(slide, 13.333 - MR - 5.2, 0.38, 2.55, 0.24, spec_tag, size=8.0,
                 color=RGBColor(0x64, 0x74, 0x8B) if dark else RGBColor(0x88, 0x92, 0xA0),
                 align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
        add_vline(slide, 13.333 - MR - 2.52, 0.41, 0.16, tick_col, 0.65)
    add_text(slide, 13.333 - MR - 2.40, 0.37, 2.40, 0.26, f"三套规范速通  ·  {page_num:02d} / 11",
             size=9.2, color=cnt_col, align=PP_ALIGN.RIGHT, font_name=FONT_CN)

    t_col = C_DARK_TEXT if dark else C_LIGHT_TEXT
    s_col = C_DARK_MUTED if dark else C_LIGHT_MUTED
    tw = title_w if title_w is not None else CW
    add_text(slide, ML, 0.69, tw, 0.56, title, size=27.5, color=t_col, bold=True, line_spacing=1.12)
    add_text(slide, ML, 1.30, tw, 0.30, subtitle, size=11.4, color=s_col, line_spacing=1.2)
    # Hairline divider anchored by two tiny registration crosshairs
    add_line(slide, ML, 1.67, CW, C_DARK_LINE if dark else C_LIGHT_LINE, thickness_pt=0.85)
    add_crosshair(slide, ML, 1.67, sz=0.12, col=tick_col, pt=0.65)
    add_crosshair(slide, ML + CW, 1.67, sz=0.12, col=tick_col, pt=0.65)

def add_footer_note(slide, tag, body, accent=C_IOS, dark=False):
    y = 6.72
    add_line(slide, ML, y - 0.11, CW, C_DARK_LINE if dark else C_LIGHT_LINE, thickness_pt=0.65)
    add_rect(slide, ML, y + 0.04, 0.06, 0.30, fill=accent)
    b_col = C_DARK_BODY if dark else C_LIGHT_BODY
    add_rich_text(slide, ML + 0.18, y + 0.01, CW - 0.20, 0.38,
                  [[(tag + "   ", 10.6, accent, True),
                    (body, 10.6, b_col, False)]],
                  valign=MSO_ANCHOR.MIDDLE, line_spacing=1.2)

def add_rule_item(slide, x, y, w, num, title, chip_txt, body, accent, chip_bg, chip_fg,
                  chip_line=None, dark=False, draw_bottom_line=True, bottom_y=None):
    t_col = C_DARK_TEXT if dark else C_LIGHT_TEXT
    b_col = C_DARK_BODY if dark else C_LIGHT_BODY
    add_text(slide, x, y - 0.04, 0.56, 0.40, num, size=19.5, color=accent, bold=True, font_name=FONT_MONO)
    cjk_w = sum(0.132 if ord(ch) > 127 else 0.078 for ch in chip_txt)
    chip_w = max(1.26, min(2.40, cjk_w + 0.32))
    add_text(slide, x + 0.54, y + 0.01, w - 0.54 - chip_w - 0.10, 0.34, title,
             size=14.6, color=t_col, bold=True, line_spacing=1.1)
    add_pill(slide, x + w - chip_w, y + 0.02, chip_w, 0.27, chip_txt, chip_bg, chip_fg,
             size=8.6, bold=True, line=chip_line, line_pt=0.6)
    add_text(slide, x + 0.54, y + 0.42, w - 0.54, 0.90, body,
             size=11.0, color=b_col, line_spacing=1.42)
    if draw_bottom_line and bottom_y is not None:
        add_line(slide, x, bottom_y, w, C_DARK_LINE if dark else C_LIGHT_LINE, thickness_pt=0.6)
        add_crosshair(slide, x + w, bottom_y, sz=0.09,
                      col=C_DARK_TICK if dark else C_LIGHT_TICK, pt=0.55)

def add_notes(slide, txt):
    slide.notes_slide.notes_text_frame.text = txt

# ---------------------------------------------------------------------------
# Build Presentation
# ---------------------------------------------------------------------------
prs = Presentation()
prs.slide_width = SW
prs.slide_height = SH
BLANK = prs.slide_layouts[6]

# ===========================================================================
# P01 · DARK COVER + Wireframe Globe + Corner Brackets + Spec Ruler + Barcode
# ===========================================================================
s1 = prs.slides.add_slide(BLANK)
set_bg(s1, C_DARK_BG)

# Subtle ghost wireframe globe peeking behind top-right void (pure RGBA alpha!)
s1.shapes.add_picture(GLOBE_GHOST, Inches(9.28), Inches(0.26), width=Inches(3.62))

# Subtle architectural corner brackets framing the right hero monolith trio
add_corner_brackets(s1, 6.26, 1.32, 6.42, 4.78, arm=0.22, col=RGBColor(0x28, 0x35, 0x4C), pt=0.75)

# Top-left triad bars + top-right minimalist barcode & spec tag
add_rect(s1, ML, 0.58, 0.50, 0.052, fill=C_IOS_DARK)
add_rect(s1, ML + 0.60, 0.58, 0.50, 0.052, fill=C_AND_BRIGHT)
add_rect(s1, ML + 1.20, 0.58, 0.50, 0.052, fill=C_HAR)
add_text(s1, ML + 1.90, 0.49, 2.8, 0.22, "SPEC BRIEF  ·  16:9", size=8.0,
         color=RGBColor(0x64, 0x74, 0x8B), font_name=FONT_MONO)

add_barcode(s1, 13.333 - MR - 0.52, 0.45, 0.26, RGBColor(0x33, 0x41, 0x55),
            widths=[0.024, 0.010, 0.032, 0.010, 0.018, 0.010, 0.036, 0.012, 0.020, 0.010, 0.028], gap=0.018)
add_text(s1, 13.333 - MR - 2.40, 0.47, 1.76, 0.22, "REV 2026.12", size=8.0,
         color=RGBColor(0x64, 0x74, 0x8B), align=PP_ALIGN.RIGHT, font_name=FONT_MONO)

# Feathered hero 3D monoliths (transparent RGBA edges!)
s1.shapes.add_picture(IMG_COVER, Inches(5.96), Inches(1.16), width=Inches(6.95))

add_text(s1, ML, 1.36, 5.5, 0.30, "✦  设计规范对比笔记  ·  2026 年 12 月",
         size=10.8, color=C_HAR_DARK, bold=True)

add_text(s1, ML, 1.82, 5.9, 1.98, "一天看完\n苹果、安卓、鸿蒙\n三套设计规范",
         size=39.0, color=C_DARK_TEXT, bold=True, line_spacing=1.22)

add_text(s1, ML, 4.24, 5.40, 0.94,
         "不背官网目录，也不堆专业黑话——用大白话\n搞明白三家各自在操心什么、差在哪，顺便理\n清做后台和做手机 App 先顾哪几条。",
         size=12.8, color=C_DARK_BODY, line_spacing=1.55)

leg_y = 5.48
for i, (col, label) in enumerate([
    (C_IOS_DARK, "苹果 · 钛银灰"),
    (C_AND_DARK, "安卓 · 翠绿"),
    (C_HAR_DARK, "鸿蒙 · 宇宙蓝"),
]):
    lx = ML + i * 1.80
    add_oval(s1, lx, leg_y + 0.075, 0.11, 0.11, fill=col)
    add_text(s1, lx + 0.18, leg_y, 1.54, 0.28, label, size=10.8, color=C_DARK_BODY, bold=True)

# Subtle bottom technical grid ruler on right + colophon on left
add_line(s1, ML, 6.26, 5.36, C_DARK_LINE, thickness_pt=0.7)
add_text(s1, ML, 6.42, 6.4, 0.34,
         "官网核验于 2026-12-18   ·   共 11 页   ·   附速查文档与 45+ GitHub 高星清单",
         size=9.8, color=C_DARK_MUTED)

add_text(s1, 6.32, 6.18, 6.32, 0.28,
         "透光玻璃（苹果）   ✦   实色台阶（安卓）   ✦   多层光感（鸿蒙）",
         size=9.6, color=C_DARK_MUTED, align=PP_ALIGN.CENTER)
add_ruler_strip(s1, 6.50, 6.62, 5.96, RGBColor(0x28, 0x35, 0x4C), RGBColor(0x52, 0x62, 0x7A),
                labels=["0", "8", "16", "24", "44", "48"])

add_notes(s1, "封面氛围精修版：融入来自参考图的线框球体(gpt-image-2.6-sunburst)、四角制图括号、极简条码与 8px 设计刻度尺。")

# ===========================================================================
# P02 · OVERVIEW — Airy Aura Backdrop + Editorial Seal + Coordinate Tags
# ===========================================================================
s2 = prs.slides.add_slide(BLANK)
set_bg_pic(s2, BG_IOS)
add_header(s2, "01 · 先看懂脾气", 2,
           "三套规范看着厚，其实各自只操心一件事",
           "先搞懂它们的出发点，后面字号、按钮、弹窗的选择就全串起来了。",
           spec_tag="SPEC · 3 SYSTEMS", dark=False, accent=C_HAR, title_w=9.8)

# Tasteful double-ring editorial seal in open top-right header area
add_editorial_seal(s2, 12.16, 1.06, 0.88, RGBColor(0x94, 0xA3, 0xB8), C_IOS, "3 端速通", "✦", "2026", fill=None)

rows_p2 = [
    ("01", "苹果（iOS）", C_IOS, C_IOS_SOFT, C_IOS_LINE, C_IOS,
     "单手拿稳、看着精致",
     "机型少，软硬件全是自家造，默认你就单手捏着手机近看。\n所以它宁可少做花样，也要把留白、材质和顺手感磨舒服。",
     "Apple HIG", "developer.apple.com/cn/design", "1-HAND · 30cm · 44pt"),
    ("02", "安卓（Android）", C_AND, C_AND_SOFT, C_AND_LINE, C_AND,
     "换哪台手机，都得看得清",
     "安卓牌子杂、屏幕千奇百怪，还要顾大太阳底下看不清。\n所以它靠实色深浅拉层次、按钮做显眼、热区给大、颜色跟壁纸走。",
     "Material 3", "m3.material.io", "OUTDOOR · 360dp · 48dp"),
    ("03", "鸿蒙（HarmonyOS）", C_HAR, C_HAR_SOFT, C_HAR_LINE, C_HAR,
     "从手表到车机，一套顺着走",
     "从一开始就不只跑在手机上——手表贴手腕、电脑放桌前、\n车机隔一米。它先问“你离屏幕多远”，再决定字多大、怎么排。",
     "华为设计", "developer.huawei.com/consumer/cn/design", "MULTI · 15–260cm"),
]

ry = 2.02
rh = 1.44
for idx, (num, sysname, col, soft, lcol, fg, focus, desc, badge, url, coord) in enumerate(rows_p2):
    add_text(s2, ML, ry + 0.14, 0.80, 0.65, num, size=31, color=col, bold=True, font_name=FONT_MONO)
    add_text(s2, ML + 0.88, ry + 0.14, 2.60, 0.36, sysname, size=15.8, color=C_LIGHT_TEXT, bold=True)
    add_pill(s2, ML + 0.88, ry + 0.58, 1.24, 0.28, badge, soft, fg, size=9.0, line=lcol, line_pt=0.65)
    add_text(s2, ML + 3.68, ry + 0.12, 5.45, 0.36, focus, size=16.0, color=col, bold=True)
    add_text(s2, ML + 3.68, ry + 0.54, 5.46, 0.72, desc, size=11.2, color=C_LIGHT_BODY, line_spacing=1.46)
    add_text(s2, ML + 9.25, ry + 0.16, 2.80, 0.20, coord, size=7.6, color=C_LIGHT_MUTED,
             align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
    add_text(s2, ML + 8.95, ry + 0.42, 3.10, 0.38, url, size=9.2, color=col,
             align=PP_ALIGN.RIGHT, line_spacing=1.28, font_name=FONT_MONO)
    # Tiny tonal barcode rhythm strip anchored right below URL
    add_barcode(s2, ML + 11.55, ry + 0.80, 0.12, lcol,
                widths=[0.020, 0.010, 0.032, 0.012, 0.024, 0.010, 0.018, 0.026], gap=0.014)
    if idx < 2:
        add_line(s2, ML, ry + rh - 0.10, CW, C_LIGHT_LINE, thickness_pt=0.7)
        add_crosshair(s2, ML + 3.50, ry + rh - 0.10, sz=0.09, col=C_LIGHT_TICK, pt=0.6)
    ry += rh

# Subtle drafting ruler strip just above footer
add_ruler_strip(s2, ML, 6.29, CW, RGBColor(0xC8, 0xD0, 0xDC), RGBColor(0x88, 0x92, 0xA0),
                labels=["BASE 0", "GRID 8", "SAFE 16", "PAD 24", "IOS 44", "AND 48", "NAV 80"])
add_footer_note(s2, "怎么读最省力",
                "接下来 6 页，每套只留 6 条真用得上的规矩；容易忘的数字收在右上小标签里，正文只讲人话。",
                accent=C_HAR, dark=False)

# ===========================================================================
# P03 · iOS (1–3) — Luminous Arc Backdrop + Blueprint Brackets + Feathered 3D
# ===========================================================================
s3 = prs.slides.add_slide(BLANK)
set_bg_pic(s3, BG_IOS)
add_header(s3, "02 · 苹果规范（上）", 3,
           "苹果这 3 条：玻璃只浮在表面，字大才不累眼",
           "把“像实体东西一样顺眼”做成默认标准，而不是画完了再打补丁。",
           spec_tag="402×874pt · HIG", dark=False, accent=C_IOS)

# Blueprint brackets framing the transparent-feathered 3D glass sculpture
add_corner_brackets(s3, 0.64, 2.02, 5.24, 3.80, arm=0.20, col=C_IOS_LINE, pt=0.8)
add_text(s3, 0.80, 2.12, 2.4, 0.20, "FIG.01 · LIQUID GLASS", size=7.4, color=C_LIGHT_MUTED, font_name=FONT_MONO)
add_barcode(s3, 5.30, 2.12, 0.14, C_IOS_LINE, widths=[0.018, 0.010, 0.026, 0.010, 0.016, 0.022], gap=0.014)
s3.shapes.add_picture(IMG_IOS, Inches(0.46), Inches(2.08), width=Inches(5.58))
add_text(s3, 0.64, 5.96, 5.20, 0.34,
         "漂浮的控制栏可以透出底色，底下看字的地方老老实实垫实底",
         size=10.0, color=C_LIGHT_MUTED, align=PP_ALIGN.CENTER)

rx, rw = 6.26, 6.43
add_rule_item(s3, rx, 2.02, rw, "01", "透明玻璃别铺满屏", "浮层可透 · 正文实底",
              "只留给底部栏、导航条这种浮在上面的小控件。\n列表和文章别全糊成毛玻璃，也别玻璃叠玻璃；\n用户关掉透明效果时，得自动退回实底别看不清。",
              C_IOS, C_IOS_SOFT, C_IOS, chip_line=C_IOS_LINE, bottom_y=3.42)

add_rule_item(s3, rx, 3.60, rw, "02", "上下留空，别压小黑条", "44顶 · 49底 · 34黑条",
              "背景图可以铺满整块屏，但文字和按钮得躲开\n顶部灵动岛和底部 34pt 小黑条。画稿常用\n402×874pt（老款 375pt 窄屏也要放得下）。",
              C_IOS, C_IOS_SOFT, C_IOS, chip_line=C_IOS_LINE, bottom_y=5.00)

add_rule_item(s3, rx, 5.18, rw, "03", "正文 17 起步，热区凑足 44", "正文 17 · 热区 44×44",
              "近距离看字 17pt 最舒服，再小别低于 11pt；\n图标画小没关系，能点中的透明区域要补够 44。\n深色模式不靠黑阴影，靠底板“越靠前越亮”。",
              C_IOS, C_IOS_SOFT, C_IOS, chip_line=C_IOS_LINE, draw_bottom_line=False)

add_footer_note(s3, "容易踩的坑",
                "别把网页常见的 12px 小字直接搬进 iPhone；苹果是拿“手里近看杂志”当基准定字号的。",
                accent=C_IOS, dark=False)

# ===========================================================================
# P04 · iOS (4–6) — Luminous Arc Backdrop + Blueprint Crosshair Wireframes
# ===========================================================================
s4 = prs.slides.add_slide(BLANK)
set_bg_pic(s4, BG_IOS)
add_header(s4, "02 · 苹果规范（下）", 4,
           "苹果另外 3 条：入口别乱藏，能撤销就别吓人",
           "顺着苹果用户已经养成的老习惯做，省得写一堆新手引导。",
           spec_tag="SAFE AREA · SHEET", dark=False, accent=C_IOS)

lx, lw = ML, 6.26
add_rule_item(s4, lx, 2.02, lw, "04", "主入口放底部，别塞左上角", "3–5项 · 左缘滑回",
              "底部悬浮标签栏只管一级切换，别塞动作按钮，\n也别动不动隐藏。用户习惯从屏幕最左边缘往右\n一划就返回，千万别把这个手势堵死。",
              C_IOS, C_IOS_SOFT, C_IOS, chip_line=C_IOS_LINE, bottom_y=3.42)

add_rule_item(s4, lx, 3.60, lw, "05", "半屏搞定，少弹“确定吗？”", "单层面板 · 撤销优先",
              "编辑和筛选优先用半屏面板，顶上加根横条让人\n往下拖关掉，一次只弹一层。普通删改直接办、\n给个“撤销”；真删不回来的大事再弹窗拦一下。",
              C_IOS, C_IOS_SOFT, C_IOS, chip_line=C_IOS_LINE, bottom_y=5.00)

add_rule_item(s4, lx, 5.18, lw, "06", "圆角同心，折叠屏别写死", "外圆角 = 内 + 边距",
              "间距按 8pt 倍数排，里面卡片和外框圆角同心，\n看着才利索。碰到折叠屏（如 iPhone Duo），\n外屏单列、展开变左右两栏，别写死固定宽高。",
              C_IOS, C_IOS_SOFT, C_IOS, chip_line=C_IOS_LINE, draw_bottom_line=False)

vx, vw = 7.36, 5.33
add_rect(s4, vx, 2.00, vw, 1.38, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.8, rounded=True, radius=0.07)
add_text(s4, vx + 0.24, 2.12, 3.0, 0.25, "主导航怎么摆", size=10.6, color=C_LIGHT_TEXT, bold=True)
add_text(s4, vx + vw - 1.32, 2.15, 1.10, 0.18, "FIG.A · TAB", size=7.2, color=C_LIGHT_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
add_rect(s4, vx + 0.24, 2.46, 2.30, 0.76, fill=C_RED_SOFT, line=C_RED_LINE, line_pt=0.6, rounded=True, radius=0.14)
add_text(s4, vx + 0.38, 2.57, 2.04, 0.25, "✕  ☰ 左上角抽屉", size=9.8, color=C_RED, bold=True)
add_text(s4, vx + 0.38, 2.86, 2.04, 0.24, "藏得深，还挡左滑返回", size=9.0, color=C_LIGHT_BODY)
add_rect(s4, vx + 2.72, 2.46, 2.37, 0.76, fill=C_IOS_SOFT, line=C_IOS_LINE, line_pt=0.6, rounded=True, radius=0.14)
add_rect(s4, vx + 2.88, 2.58, 2.05, 0.32, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.6, rounded=True, radius=0.5)
add_text(s4, vx + 2.88, 2.58, 2.05, 0.32, "首页   发现   消息   我的", size=8.8, color=C_IOS, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_text(s4, vx + 2.86, 2.95, 2.10, 0.22, "✓ 底部悬浮 3–5 项", size=9.0, color=C_AND, bold=True, align=PP_ALIGN.CENTER)

add_rect(s4, vx, 3.56, vw, 1.46, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.8, rounded=True, radius=0.07)
add_text(s4, vx + 0.24, 3.68, 3.4, 0.25, "半屏面板：一眼知道怎么退", size=10.6, color=C_LIGHT_TEXT, bold=True)
add_text(s4, vx + vw - 1.42, 3.71, 1.20, 0.18, "FIG.B · SHEET", size=7.2, color=C_LIGHT_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
add_rect(s4, vx + 0.24, 4.04, 2.86, 0.82, fill=C_LIGHT_BG, line=C_LIGHT_LINE, line_pt=0.75, rounded=True, radius=0.14)
add_rect(s4, vx + 1.40, 4.13, 0.54, 0.048, fill=RGBColor(0x9C, 0xA3, 0xAF), rounded=True, radius=0.5)
add_text(s4, vx + 0.38, 4.26, 0.60, 0.26, "取消", size=9.4, color=C_IOS_BLUE)
add_text(s4, vx + 1.12, 4.26, 1.10, 0.26, "编辑资料", size=9.6, color=C_LIGHT_TEXT, bold=True, align=PP_ALIGN.CENTER)
add_pill(s4, vx + 2.34, 4.24, 0.62, 0.27, "完成", C_IOS_BLUE, C_WHITE, size=8.8)
add_text(s4, vx + 0.34, 4.58, 2.66, 0.22, "↓ 往下轻拖收起，不叠两层", size=8.8, color=C_LIGHT_MUTED, align=PP_ALIGN.CENTER)
add_rect(s4, vx + 3.26, 4.04, 1.83, 0.82, fill=C_LIGHT_CARD, line=C_LIGHT_LINE, line_pt=0.6, rounded=True, radius=0.12)
add_text(s4, vx + 3.38, 4.16, 1.60, 0.24, "危险别高亮主色", size=9.0, color=C_RED, bold=True)
add_text(s4, vx + 3.38, 4.44, 1.60, 0.36, "按钮等高同宽，\n靠颜色分清主次。", size=8.8, color=C_LIGHT_BODY, line_spacing=1.28)

add_rect(s4, vx, 5.20, vw, 1.24, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.8, rounded=True, radius=0.07)
add_text(s4, vx + 0.24, 5.32, 3.0, 0.25, "同心圆角：看着才利索", size=10.6, color=C_LIGHT_TEXT, bold=True)
add_text(s4, vx + vw - 1.48, 5.35, 1.26, 0.18, "FIG.C · RADIUS", size=7.2, color=C_LIGHT_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
add_rect(s4, vx + 0.28, 5.64, 1.76, 0.66, fill=C_IOS_SOFT, line=C_IOS, line_pt=1.0, rounded=True, radius=0.41)
add_rect(s4, vx + 0.44, 5.77, 1.44, 0.40, fill=C_WHITE, line=C_IOS_BLUE, line_pt=1.0, rounded=True, radius=0.30)
add_text(s4, vx + 0.44, 5.77, 1.44, 0.40, "内圆角 12", size=9.0, color=C_IOS_BLUE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_text(s4, vx + 2.22, 5.68, 2.86, 0.58,
         "外圆角 28 = 内圆角 12 + 边距 16\n里外弧度平行，没有“尖角厚边”。",
         size=9.5, color=C_LIGHT_BODY, line_spacing=1.46)

# Drafting corner registration marks around whole right blueprint column
add_crosshair(s4, vx - 0.14, 1.94, sz=0.10, col=C_LIGHT_TICK, pt=0.6)
add_crosshair(s4, vx + vw + 0.08, 6.46, sz=0.10, col=C_LIGHT_TICK, pt=0.6)

add_footer_note(s4, "顺口溜",
                "导航 44、底栏 49、黑条 34、边距 16 —— 背熟这 4 个数，九成苹果界面的比例都不会跑偏。",
                accent=C_IOS, dark=False)

# ===========================================================================
# P05 · Android (1–3) — Soft Mint Aura + Stepped Wireframe + Brackets
# ===========================================================================
s5 = prs.slides.add_slide(BLANK)
set_bg_pic(s5, BG_AND)
add_header(s5, "03 · 安卓规范（上）", 5,
           "安卓这 3 条：靠底板分前后，别硬抄满屏毛玻璃",
           "新版安卓讲究三个字——大、活、实。大太阳底下也能一眼看清。",
           spec_tag="360×800dp · M3", dark=False, accent=C_AND)

add_rule_item(s5, ML, 2.02, 6.08, "01", "实色深浅拉层次，太阳下也清楚", "5档底板 · 不糊玻璃",
              "底色、普通卡片、导航条、悬浮按钮用同一色系\n的不同深浅分前后，不用满屏大黑阴影，也不硬\n学苹果糊玻璃。设置页别给每一行都套边框。",
              C_AND, C_AND_SOFT, C_AND, chip_line=C_AND_LINE, bottom_y=3.42)

add_rule_item(s5, ML, 3.60, 6.08, "02", "配色跟壁纸变，字色必须配对", "品牌可锁 · ≥4.5:1",
              "系统会从用户壁纸里挑颜色，自动配一套底色和\n字色，保证白天黑夜都看得清；Logo 和重点标\n签色能锁死。报错别只变红，一定加图标或文字。",
              C_AND, C_AND_SOFT, C_AND, chip_line=C_AND_LINE, bottom_y=5.00)

add_rule_item(s5, ML, 5.18, 6.08, "03", "别写死像素，热区再大一圈", "360×800 · 热区48",
              "安卓机型太多，画稿常用 1080×2400（1dp 顶\n3px），左右留边 16。正文常用 14–16sp，中文\n行高多加 6–8 才不挤，能点的地方凑足 48×48。",
              C_AND, C_AND_SOFT, C_AND, chip_line=C_AND_LINE, draw_bottom_line=False)

# Drafting brackets framing feathered green tonal slabs
add_corner_brackets(s5, 7.12, 2.02, 5.56, 3.92, arm=0.20, col=C_AND_LINE, pt=0.85)
add_text(s5, 7.28, 2.12, 2.6, 0.20, "FIG.02 · TONAL ELEVATION", size=7.4, color=C_AND, font_name=FONT_MONO)
add_barcode(s5, 12.10, 2.12, 0.14, C_AND_LINE, widths=[0.018, 0.010, 0.026, 0.010, 0.016, 0.022], gap=0.014)
s5.shapes.add_picture(IMG_ANDROID, Inches(6.92), Inches(2.06), width=Inches(5.86))
add_text(s5, 7.12, 6.08, 5.45, 0.32,
         "浅→深实色台阶：不用大黑阴影，一眼分出哪层浮在最上面",
         size=10.0, color=C_LIGHT_MUTED, align=PP_ALIGN.CENTER)

add_footer_note(s5, "最容易踩的坑",
                "拿苹果设计稿直接丢给安卓开发，经常字挤成一团、按钮太小点不准、设置页框套框。",
                accent=C_AND, dark=False)

# ===========================================================================
# P06 · Android (4–6) — Soft Mint Aura + Blueprint Labels + Breakpoint Ruler
# ===========================================================================
s6 = prs.slides.add_slide(BLANK)
set_bg_pic(s6, BG_AND)
add_header(s6, "03 · 安卓规范（下）", 6,
           "安卓另外 3 条：主按钮敢抢眼，大屏别硬拉宽",
           "让人一秒钟找到“最该点的那一下”，换到折叠屏和平板也顺滑变形。",
           spec_tag="M3 EXPRESSIVE", dark=False, accent=C_AND)

cw3 = (CW - 0.48) / 3.0
card_y, card_h = 1.98, 2.02

# Card 1
c1x = ML
add_rect(s6, c1x, card_y, cw3, card_h, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.8, rounded=True, radius=0.07)
add_pill(s6, c1x + 0.22, card_y + 0.19, 1.66, 0.27, "悬浮胶囊 + 大圆钮", C_AND_SOFT, C_AND, size=8.8, line=C_AND_LINE, line_pt=0.6)
add_text(s6, c1x + cw3 - 0.98, card_y + 0.23, 0.78, 0.18, "FAB · 56", size=7.2, color=C_LIGHT_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
add_rect(s6, c1x + 0.34, card_y + 0.84, 2.16, 0.60, fill=C_LIGHT_BG, line=C_LIGHT_LINE, line_pt=0.8, rounded=True, radius=0.5)
for di, cx_off in enumerate([0.62, 1.12, 1.62, 2.12]):
    if di == 0:
        add_rect(s6, c1x + cx_off - 0.17, card_y + 0.99, 0.34, 0.30, fill=C_AND_SOFT, line=C_AND_LINE, line_pt=0.5, rounded=True, radius=0.5)
        add_oval(s6, c1x + cx_off - 0.06, card_y + 1.08, 0.12, 0.12, fill=C_AND)
    else:
        add_oval(s6, c1x + cx_off - 0.06, card_y + 1.08, 0.12, 0.12, fill=RGBColor(0x9C, 0xA3, 0xAF))
add_rect(s6, c1x + 2.76, card_y + 0.78, 0.72, 0.72, fill=C_AND_BRIGHT, rounded=True, radius=0.30)
add_text(s6, c1x + 2.76, card_y + 0.75, 0.72, 0.72, "+", size=26, color=C_WHITE, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_text(s6, c1x + 0.18, card_y + 1.60, cw3 - 0.36, 0.28, "右下大加号(56×56)：全屏只给 1 个核心动作",
         size=9.1, color=C_LIGHT_MUTED, align=PP_ALIGN.CENTER)

# Card 2
c2x = ML + cw3 + 0.24
add_rect(s6, c2x, card_y, cw3, card_h, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.8, rounded=True, radius=0.07)
add_pill(s6, c2x + 0.22, card_y + 0.19, 1.56, 0.27, "拆分按钮 · 变形", C_AND_SOFT, C_AND, size=8.8, line=C_AND_LINE, line_pt=0.6)
add_text(s6, c2x + cw3 - 1.08, card_y + 0.23, 0.88, 0.18, "SPLIT · 5SZ", size=7.2, color=C_LIGHT_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
add_rect(s6, c2x + 0.60, card_y + 0.86, 1.88, 0.56, fill=C_AND, rounded=True, radius=0.45)
add_text(s6, c2x + 0.60, card_y + 0.86, 1.88, 0.56, "立即发布", size=11.4, color=C_WHITE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_rect(s6, c2x + 2.56, card_y + 0.86, 0.68, 0.56, fill=C_AND, rounded=True, radius=0.28)
add_text(s6, c2x + 2.56, card_y + 0.83, 0.68, 0.56, "▾", size=18.0, color=C_WHITE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_text(s6, c2x + 0.18, card_y + 1.60, cw3 - 0.36, 0.28, "左点直接做、右点选方式；按下能变圆变方",
         size=9.1, color=C_LIGHT_MUTED, align=PP_ALIGN.CENTER)

# Card 3
c3x = ML + (cw3 + 0.24) * 2
add_rect(s6, c3x, card_y, cw3, card_h, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.8, rounded=True, radius=0.07)
add_pill(s6, c3x + 0.22, card_y + 0.19, 1.80, 0.27, "变大屏 · 安全圆图标", C_AND_SOFT, C_AND, size=8.8, line=C_AND_LINE, line_pt=0.6)
add_text(s6, c3x + cw3 - 0.98, card_y + 0.23, 0.78, 0.18, "108 / 66", size=7.2, color=C_LIGHT_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
add_rect(s6, c3x + 0.30, card_y + 0.72, 0.52, 0.78, fill=C_LIGHT_BG, line=C_AND, line_pt=0.9, rounded=True, radius=0.14)
add_rect(s6, c3x + 0.38, card_y + 1.32, 0.36, 0.10, fill=C_AND_SOFT, rounded=True, radius=0.5)
add_text(s6, c3x + 0.88, card_y + 0.96, 0.28, 0.28, "→", size=13, color=C_AND, bold=True, align=PP_ALIGN.CENTER)
add_rect(s6, c3x + 1.20, card_y + 0.72, 1.16, 0.78, fill=C_LIGHT_BG, line=C_AND, line_pt=0.9, rounded=True, radius=0.10)
add_rect(s6, c3x + 1.26, card_y + 0.78, 0.16, 0.66, fill=C_AND_SOFT, rounded=True, radius=0.25)
add_rect(s6, c3x + 1.48, card_y + 0.78, 0.38, 0.66, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.6, rounded=True, radius=0.12)
add_rect(s6, c3x + 1.92, card_y + 0.78, 0.38, 0.66, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.6, rounded=True, radius=0.12)
add_rect(s6, c3x + 2.70, card_y + 0.68, 0.84, 0.84, fill=C_LIGHT_BG, line=C_LIGHT_LINE, line_pt=0.9, rounded=True, radius=0.22)
add_oval(s6, c3x + 2.84, card_y + 0.82, 0.56, 0.56, fill=C_AND_SOFT, line=C_AND, line_pt=1.0)
add_text(s6, c3x + 2.84, card_y + 0.82, 0.56, 0.56, "66", size=11.5, color=C_AND, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, font_name=FONT_MONO)
add_text(s6, c3x + 0.18, card_y + 1.60, cw3 - 0.36, 0.28, "宽过 600 底栏挪左 · 图标缩在中间圆里",
         size=9.1, color=C_LIGHT_MUTED, align=PP_ALIGN.CENTER)

by = 4.30
cols_p6 = [
    ("04", "核心按钮敢显眼，\n变色别乱弹", "5档大小 · FAB 56",
     "新版按钮从超小到超大有 5 档，能圆能方。\n按钮放大移动可以带一点 Q 弹；\n但变颜色、淡入淡出千万别弹，晃眼。"),
    ("05", "标题靠左，左右\n两边都能滑回来", "顶栏 64 · 底栏 80",
     "和苹果最容易搞混：安卓顶栏标题靠左，\n而且左右两边缘往里划都是返回——\n所以屏幕最左和最右别放需要横滑的按钮。"),
    ("06", "图标缩在安全圆，\n嵌套圆角做减法", "108dp 中间 66 圆",
     "各家手机会把桌面图标切成圆或切方，\nLogo 必须缩在中间安全圆里防裁掉；\n里卡片圆角 = 外圆角 − 边距，和苹果同源。"),
]
for i, (num, title, chip, body) in enumerate(cols_p6):
    cx = ML + i * (cw3 + 0.24)
    if i > 0:
        add_vline(s6, cx - 0.12, by + 0.04, 1.84, C_LIGHT_LINE, thickness_pt=0.7)
    add_text(s6, cx, by - 0.04, 0.58, 0.36, num, size=19.5, color=C_AND, bold=True, font_name=FONT_MONO)
    add_pill(s6, cx + cw3 - 1.66, by + 0.01, 1.66, 0.27, chip, C_AND_SOFT, C_AND, size=8.6, line=C_AND_LINE, line_pt=0.6)
    add_text(s6, cx, by + 0.38, cw3 - 0.08, 0.64, title, size=14.0, color=C_LIGHT_TEXT, bold=True, line_spacing=1.24)
    add_text(s6, cx, by + 1.08, cw3 - 0.08, 0.90, body, size=10.7, color=C_LIGHT_BODY, line_spacing=1.44)

add_ruler_strip(s6, ML, 6.29, CW, C_AND_LINE, RGBColor(0x52, 0x7A, 0x61),
                labels=["<600dp", "600dp", "840dp", "1200dp", "≥1600dp"])
add_footer_note(s6, "顺口溜",
                "画板 1080×2400、1 顶 3、边距留 16、点按够 48 —— 做到这四个数，安卓比例基本稳了。",
                accent=C_AND, dark=False)

# ===========================================================================
# P07 · HarmonyOS (1–3) — DARK + Crisp Wireframe Globe + Brackets + Ruler
# ===========================================================================
s7 = prs.slides.add_slide(BLANK)
set_bg(s7, C_DARK_BG)
add_header(s7, "04 · 鸿蒙规范（上）", 7,
           "鸿蒙这 3 条：先看离多远，再管光感和手感",
           "一套设计要同时照顾手表、手机、平板和车机，规矩自然和单做手机的不一样。",
           spec_tag="vp / fp · HARMONY", dark=True, accent=C_HAR_DARK, title_w=8.6)

# Crisp sapphire wireframe globe nestled cleanly between headline & 15→260cm!
s7.shapes.add_picture(GLOBE_CRISP, Inches(8.84), Inches(0.68), width=Inches(1.16))

add_text(s7, 10.02, 0.72, 2.67, 0.44, "15 → 260 cm", size=21.5, color=C_HAR_DARK, bold=True,
         align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
add_text(s7, 10.02, 1.18, 2.67, 0.26, "一套设计跨越的看屏距离", size=9.4, color=C_DARK_MUTED,
         align=PP_ALIGN.RIGHT)

s7.shapes.add_picture(IMG_HARMONY_DEV, Inches(0.46), Inches(1.94), width=Inches(5.96))
# Drafting brackets & label layered cleanly on top of dark edge
add_corner_brackets(s7, 0.56, 1.94, 5.76, 3.44, arm=0.20, col=RGBColor(0x33, 0x4A, 0x74), pt=0.8)
add_text(s7, 0.72, 2.04, 2.8, 0.20, "FIG.03 · MULTI-DEVICE", size=7.4, color=C_HAR_DARK, font_name=FONT_MONO)
add_barcode(s7, 5.62, 2.04, 0.14, RGBColor(0x33, 0x4A, 0x74), widths=[0.018, 0.010, 0.026, 0.010, 0.016, 0.022], gap=0.014)

for lx_d, lw_d, d_name, d_val in [
    (0.56, 1.00, "手表", "≈15cm · 24fp"),
    (1.50, 1.00, "手机", "≈30cm · 16fp"),
    (2.58, 1.44, "折叠 / 平板", "≈60cm · 16fp"),
    (4.14, 2.12, "电脑 / 车机", "60–260cm · 16–42fp"),
]:
    add_text(s7, lx_d, 5.46, lw_d, 0.24, d_name, size=9.6, color=C_DARK_TEXT, bold=True, align=PP_ALIGN.CENTER)
    add_text(s7, lx_d, 5.71, lw_d, 0.22, d_val, size=8.6, color=C_HAR_DARK, align=PP_ALIGN.CENTER, font_name=FONT_MONO)

add_ruler_strip(s7, 0.64, 6.01, 5.60, RGBColor(0x28, 0x3A, 0x5E), RGBColor(0x64, 0x74, 0x8B))
add_text(s7, 0.62, 6.18, 5.66, 0.48,
         "不是把手机屏幕等比放大，而是先算清楚\n“人眼离屏幕多远、用手指还是鼠标”，再决定字多大怎么排。",
         size=9.8, color=C_DARK_MUTED, align=PP_ALIGN.CENTER, line_spacing=1.44)

rx7, rw7 = 6.72, 5.97
add_rule_item(s7, rx7, 1.94, rw7, "01", "眼睛离屏多远，字就给多大", "表24 · 机16 · 车42",
              "手表贴着手腕看，字得给到 24；手机电脑用 16；\n电视和车机隔老远瞄一眼，得飙到 42。",
              C_HAR_DARK, RGBColor(0x13, 0x26, 0x4A), C_HAR_DARK,
              chip_line=RGBColor(0x28, 0x45, 0x7A), dark=True, bottom_y=2.98)

add_rule_item(s7, rx7, 3.12, rw7, "02", "尺寸和字分开管，颜色起用途名", "vp 定框 · fp 定字",
              "间距走 4/8 倍数（手机边距 16、宽屏 24）；\n颜色起“主色、卡片底、深墨字”，切深色一步到位。",
              C_HAR_DARK, RGBColor(0x13, 0x26, 0x4A), C_HAR_DARK,
              chip_line=RGBColor(0x28, 0x45, 0x7A), dark=True, bottom_y=4.16)

add_rule_item(s7, rx7, 4.30, rw7, "03", "透光克制，松手不急刹车、别撒谎", "动画随时可打断",
              "底栏柔柔透色、点下去有淡淡聚光就行，别满屏发光。\n松手顺着刚才速度滑稳；后台没存完别提前打勾骗人。",
              C_HAR_DARK, RGBColor(0x13, 0x26, 0x4A), C_HAR_DARK,
              chip_line=RGBColor(0x28, 0x45, 0x7A), dark=True, draw_bottom_line=False)

s7.shapes.add_picture(IMG_HARMONY_MOT, Inches(6.68), Inches(5.36), width=Inches(6.00))

# ===========================================================================
# P08 · HarmonyOS (4–6) — Orbital Cobalt Aura + Ruler + Chart Framing
# ===========================================================================
s8 = prs.slides.add_slide(BLANK)
set_bg_pic(s8, BG_HAR)
add_header(s8, "04 · 鸿蒙规范（下）", 8,
           "鸿蒙另外 3 条：换屏重排队，大屏弹窗别拉太宽",
           "手机上挺顺眼的布局，搬到平板和电脑很容易变丑——鸿蒙提前把坑都画出来了。",
           spec_tag="320→1200vp · GRID", dark=False, accent=C_HAR)

c8w = 5.80
add_rect(s8, ML, 1.98, c8w, 2.18, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.8, rounded=True, radius=0.06)
add_text(s8, ML + 0.24, 2.10, 4.4, 0.26, "看屏距离越不同，默认字号差越大", size=11.0, color=C_LIGHT_TEXT, bold=True)
add_text(s8, ML + c8w - 1.32, 2.13, 1.08, 0.18, "FIG.A · FP", size=7.2, color=C_LIGHT_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)

bars = [
    ("智能手表", "≈15cm", "24fp", 0.56, RGBColor(0x93, 0xC5, 0xFD)),
    ("手机/折叠", "≈30cm", "16fp", 0.37, C_HAR),
    ("平板/电脑", "≈60cm", "16fp", 0.37, C_HAR),
    ("电视/车机", "≈260cm", "42fp", 0.98, RGBColor(0x11, 0x18, 0x27)),
]
base_y, max_bh = 3.58, 1.00
add_line(s8, ML + 0.32, base_y, c8w - 0.64, C_LIGHT_LINE, thickness_pt=0.85)
for i, (name, dist, fp_txt, ratio, col) in enumerate(bars):
    bx = ML + 0.58 + i * 1.25
    bh = max_bh * ratio
    add_rect(s8, bx, base_y - bh, 0.66, bh, fill=col, rounded=True, radius=0.09)
    add_text(s8, bx - 0.14, base_y - bh - 0.25, 0.94, 0.23, fp_txt, size=10.2, color=C_LIGHT_TEXT, bold=True, align=PP_ALIGN.CENTER, font_name=FONT_MONO)
    add_text(s8, bx - 0.22, base_y + 0.06, 1.10, 0.22, name, size=9.2, color=C_LIGHT_TEXT, bold=True, align=PP_ALIGN.CENTER)
    add_text(s8, bx - 0.22, base_y + 0.28, 1.10, 0.20, dist, size=8.6, color=C_LIGHT_MUTED, align=PP_ALIGN.CENTER, font_name=FONT_MONO)

rx8 = ML + c8w + 0.32
rw8 = CW - c8w - 0.32
add_rect(s8, rx8, 1.98, rw8, 2.18, fill=C_WHITE, line=C_LIGHT_LINE, line_pt=0.8, rounded=True, radius=0.06)
add_text(s8, rx8 + 0.24, 2.10, 4.6, 0.26, "到了平板 / 电脑宽屏，弹窗最宽卡死 400vp", size=11.0, color=C_LIGHT_TEXT, bold=True)
add_text(s8, rx8 + rw8 - 1.32, 2.13, 1.08, 0.18, "FIG.B · CAP", size=7.2, color=C_LIGHT_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)

add_rect(s8, rx8 + 0.26, 2.52, 2.58, 1.26, fill=C_LIGHT_BG, line=C_LIGHT_LINE, line_pt=0.75, rounded=True, radius=0.08)
add_rect(s8, rx8 + 0.40, 2.93, 2.30, 0.44, fill=C_RED_SOFT, line=C_RED, line_pt=0.9, rounded=True, radius=0.16)
add_text(s8, rx8 + 0.40, 2.93, 2.30, 0.44, "拉成一条巨宽横条 ✕", size=9.4, color=C_RED, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)
add_text(s8, rx8 + 0.26, 3.84, 2.58, 0.22, "不限宽：视线来回跑，很散", size=8.9, color=C_LIGHT_MUTED, align=PP_ALIGN.CENTER)

add_rect(s8, rx8 + 3.08, 2.52, 2.58, 1.26, fill=C_LIGHT_BG, line=C_LIGHT_LINE, line_pt=0.75, rounded=True, radius=0.08)
add_rect(s8, rx8 + 3.68, 2.81, 1.38, 0.68, fill=C_HAR_SOFT, line=C_HAR, line_pt=1.0, rounded=True, radius=0.16)
add_text(s8, rx8 + 3.68, 2.81, 1.38, 0.68, "卡住 400vp\n居中聚焦 ✓", size=9.2, color=C_HAR, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.22)
add_text(s8, rx8 + 3.08, 3.84, 2.58, 0.22, "左右留白，一眼看清操作", size=8.9, color=C_LIGHT_MUTED, align=PP_ALIGN.CENTER)

by8 = 4.34
cols_p8 = [
    ("04", "换屏是重新排队，\n小卡片也能自己变", "2 / 4 / 8 / 12 列",
     "按宽度切分：表 2 列、手机 4 列、平板 8 列、\n电脑 12 列。底栏(平铺 48 / 悬浮 56)宽屏\n自动搬左边拆双栏；单张卡片也能自己重排。"),
    ("05", "弹窗宽到 400 打住，\n手指和键鼠都要顺", "主48 · 次40 · 限400",
     "日常选择用跟手拖关的半屏面板；居中确认\n弹窗在宽屏最宽锁在 400。电脑端记得补齐\n鼠标悬停和键盘切换焦点的反馈。"),
    ("06", "把“不用进 App”的\n实时提醒用起来", "胶囊 → 桌面 → 锁屏",
     "外卖、打车这类有进度的事放进实况窗：\n平时缩顶栏小胶囊，下拉变桌面进度卡，\n锁屏看完整行程，用完自动收走不打扰。"),
]
for i, (num, title, chip, body) in enumerate(cols_p8):
    cx = ML + i * (cw3 + 0.24)
    if i > 0:
        add_vline(s8, cx - 0.12, by8 + 0.04, 1.82, C_LIGHT_LINE, thickness_pt=0.7)
    add_text(s8, cx, by8 - 0.04, 0.58, 0.36, num, size=19.5, color=C_HAR, bold=True, font_name=FONT_MONO)
    add_pill(s8, cx + cw3 - 1.72, by8 + 0.01, 1.72, 0.27, chip, C_HAR_SOFT, C_HAR, size=8.6, line=C_HAR_LINE, line_pt=0.6)
    add_text(s8, cx, by8 + 0.38, cw3 - 0.08, 0.64, title, size=14.0, color=C_LIGHT_TEXT, bold=True, line_spacing=1.24)
    add_text(s8, cx, by8 + 1.08, cw3 - 0.08, 0.88, body, size=10.7, color=C_LIGHT_BODY, line_spacing=1.44)

add_ruler_strip(s8, ML, 6.29, CW, C_HAR_LINE, RGBColor(0x5A, 0x7A, 0xAE),
                labels=["xs <320vp", "sm 320–600", "md 600–840", "lg ≥840", "xl ≥1200vp"])
add_footer_note(s8, "底线检查",
                "热区最小 40（推荐做到 46 以上）；纯图标按钮一定写文字说明，方便读屏软件念出来。",
                accent=C_HAR, dark=False)

# ===========================================================================
# P09 · WARM GALLERY "三方擂台" — Rag Paper Compass Backdrop + Editorial Seal!
# ===========================================================================
C_WARM_BG     = RGBColor(0xF8, 0xF2, 0xE5)
C_WARM_LINE   = RGBColor(0xDA, 0xD1, 0xC2)
C_WARM_INK    = RGBColor(0x1C, 0x19, 0x17)
C_WARM_MUTED  = RGBColor(0x64, 0x5D, 0x54)
C_VERDICT_BG  = RGBColor(0x11, 0x16, 0x22)
C_VERDICT_LIN = RGBColor(0x28, 0x33, 0x48)

s9 = prs.slides.add_slide(BLANK)
set_bg_pic(s9, BG_WARM)

add_pill(s9, ML, 0.38, 1.62, 0.29, "✦  05 · 三方擂台", C_WARM_INK, C_WARM_BG, size=9.0, bold=True)
add_text(s9, 13.333 - MR - 2.6, 0.41, 2.6, 0.25, "正面交锋  ·  09 / 11",
         size=9.2, color=C_WARM_MUTED, align=PP_ALIGN.RIGHT)
add_text(s9, ML, 0.74, 9.8, 0.56, "同一个东西，三家各打各的算盘",
         size=29.5, color=C_WARM_INK, bold=True, line_spacing=1.10)
add_text(s9, ML, 1.33, 9.8, 0.26, "左看做法，右看黑柱子里的“为啥”——不用背参数，一眼看懂分歧在哪。",
         size=11.0, color=C_WARM_MUTED)

# Double-ring museum editorial stamp in open top-right compass intersection!
add_editorial_seal(s9, 12.14, 1.12, 0.94, RGBColor(0x9E, 0x91, 0x80), C_WARM_INK, "5 维×3 端", "✦", "COMPARE", fill=None)

# Personality dot-matrix strip with drafting registration ticks
add_line(s9, ML, 1.68, CW, C_WARM_LINE, thickness_pt=0.8)
add_crosshair(s9, ML, 1.68, sz=0.11, col=RGBColor(0xB8, 0xAD, 0x9D), pt=0.6)
add_text(s9, ML, 1.77, 1.04, 0.26, "性格打分", size=9.4, color=C_WARM_INK, bold=True, valign=MSO_ANCHOR.MIDDLE)
for tx, tname, scores in [
    (1.86, "克制留白", [(5, C_IOS), (3, C_AND), (4, C_HAR)]),
    (5.54, "醒目抢眼", [(2, C_IOS), (5, C_AND), (3, C_HAR)]),
    (9.20, "多端变形", [(3, C_IOS), (4, C_AND), (5, C_HAR)]),
]:
    add_text(s9, tx, 1.77, 0.90, 0.26, tname, size=9.2, color=C_WARM_MUTED, bold=True, valign=MSO_ANCHOR.MIDDLE)
    for si, (sc, scol) in enumerate(scores):
        add_dot_rating(s9, tx + 0.92 + si * 0.80, 1.855, sc, total=5, d=0.094, gap=0.036,
                       on_col=scol, off_col=RGBColor(0xD8, 0xD0, 0xC2))
add_line(s9, ML, 2.11, CW, C_WARM_LINE, thickness_pt=0.8)

p9_top, p9_cap, p9_rh = 2.24, 0.54, 0.78
p9_h = p9_cap + p9_rh * 5 + 0.06

rail_x, rail_w = ML, 1.12
col_gap = 0.14
c_ios_x = rail_x + rail_w + 0.12
c_w_ios = 2.54
c_and_x = c_ios_x + c_w_ios + col_gap
c_w_and = 2.54
c_har_x = c_and_x + c_w_and + col_gap
c_w_har = 2.54
c_vrd_x = c_har_x + c_w_har + col_gap
c_w_vrd = 13.333 - MR - c_vrd_x

add_rect(s9, rail_x, p9_top, rail_w, p9_cap, fill=RGBColor(0xE8, 0xE0, 0xD2), line=C_WARM_LINE, line_pt=0.75, rounded=True, radius=0.14)
add_text(s9, rail_x, p9_top, rail_w, p9_cap, "对比维度", size=9.6, color=C_WARM_INK, bold=True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

pillars = [
    (c_ios_x, c_w_ios, C_WHITE, RGBColor(0xDF, 0xD8, 0xCC), C_IOS, C_WHITE, "苹果 · iOS", "精致 · 靠左滑习惯", False),
    (c_and_x, c_w_and, RGBColor(0xF1, 0xF9, 0xF3), RGBColor(0xC2, 0xE2, 0xCD), C_AND, C_WHITE, "安卓 · Android", "显眼 · 阳光下清楚", False),
    (c_har_x, c_w_har, RGBColor(0xEF, 0xF5, 0xFF), RGBColor(0xC2, 0xD8, 0xFB), C_HAR, C_WHITE, "鸿蒙 · HarmonyOS", "全端 · 按视距编排", False),
    (c_vrd_x, c_w_vrd, C_VERDICT_BG, C_VERDICT_BG, RGBColor(0x1E, 0x29, 0x3B), C_DARK_TEXT, "到底差在哪 · 为啥", "一句话拆穿本质", True),
]
for px, pw, pfill, pborder, cap_bg, cap_fg, ptitle, psub, is_dark in pillars:
    add_rect(s9, px, p9_top, pw, p9_h, fill=pfill, line=pborder, line_pt=0.85, rounded=True, radius=0.04)
    add_rect(s9, px + 0.01, p9_top + 0.01, pw - 0.02, p9_cap - 0.01, fill=cap_bg, rounded=True, radius=0.20)
    add_rect(s9, px + 0.01, p9_top + p9_cap - 0.16, pw - 0.02, 0.16, fill=cap_bg)
    add_text(s9, px + 0.16, p9_top + 0.08, pw - 0.32, 0.24, ptitle, size=11.0, color=cap_fg, bold=True)
    add_text(s9, px + 0.16, p9_top + 0.31, pw - 0.32, 0.19, psub, size=8.6,
             color=RGBColor(0xA8, 0xB5, 0xC8) if is_dark else RGBColor(0xE8, 0xED, 0xF3))

dims_p9 = [
    ("01", "导航",
     [[("居中(44) · ", 9.8, C_IOS, True), ("左缘", 9.8, C_IOS, True), ("滑回", 9.8, C_LIGHT_BODY, False)],
      [("底栏悬浮 49，不藏抽屉", 9.4, C_LIGHT_MUTED, False)]],
     [[("靠左(64) · ", 9.8, C_AND, True), ("双边", 9.8, C_AND, True), ("滑回", 9.8, C_LIGHT_BODY, False)],
      [("底栏 80，宽屏挪左侧", 9.4, C_LIGHT_MUTED, False)]],
     [[("一套容器管全端", 9.8, C_HAR, True)],
      [("窄底栏48/56 → 宽左栏", 9.4, C_LIGHT_MUTED, False)]],
     "苹果吃自家老习惯；\n安卓机型杂，双侧最稳；\n鸿蒙生来就管多设备。"),
    ("02", "按钮",
     [[("等宽对齐 · 样式分主次", 9.8, C_IOS, True)],
      [("危险不高亮 · 强调≤2", 9.4, C_LIGHT_MUTED, False)]],
     [[("5 档变形 · ", 9.8, C_AND, True), ("56 大圆钮", 9.8, C_AND, True)],
      [("基准 40 胶囊一眼找到", 9.4, C_LIGHT_MUTED, False)]],
     [[("主48 / 次40 · 带聚光", 9.8, C_HAR, True)],
      [("热区最小 40，建议≥46", 9.4, C_LIGHT_MUTED, False)]],
     "苹果克制不抢内容；\n安卓抢眼 1 秒点到；\n鸿蒙兼顾手指和鼠标。"),
    ("03", "弹窗",
     [[("半屏优先", 9.8, C_IOS, True), ("（横条拖关）", 9.3, C_LIGHT_BODY, False)],
      [("不叠两层 · 大事才警告", 9.4, C_LIGHT_MUTED, False)]],
     [[("日常底部滑出半屏", 9.8, C_AND, True)],
      [("大事居中框（圆角 28）", 9.4, C_LIGHT_MUTED, False)]],
     [[("半屏跟手拖关", 9.8, C_HAR, True)],
      [("宽屏居中", 9.4, C_LIGHT_MUTED, False), ("最宽卡 400", 9.4, C_HAR, True)]],
     "三家都怕把人打断；\n鸿蒙面向平板电脑，\n特意锁死大屏上限。"),
    ("04", "字号",
     [[("pt · 正文 ", 9.8, C_LIGHT_BODY, False), ("17 起步", 9.8, C_IOS, True)],
      [("最小≥11 · 跟系统放大", 9.4, C_LIGHT_MUTED, False)]],
     [[("sp · 正文 ", 9.8, C_LIGHT_BODY, False), ("14–16", 9.8, C_AND, True)],
      [("最大 57 · 行高 +6–8", 9.4, C_LIGHT_MUTED, False)]],
     [[("fp · ", 9.8, C_LIGHT_BODY, False), ("按看屏距离定", 9.8, C_HAR, True)],
      [("表24 · 机16 · 车42", 9.4, C_LIGHT_MUTED, False)]],
     "苹果默认近距拿着看；\n安卓重排印多国字高；\n鸿蒙 15 管到 260cm。"),
    ("05", "格子",
     [[("402×874 · 留边 16", 9.6, C_LIGHT_BODY, False, FONT_MONO)],
      [("热区 ", 9.4, C_LIGHT_MUTED, False), ("44×44", 9.4, C_IOS, True, FONT_MONO), (" · 圆角同心", 9.4, C_LIGHT_MUTED, False)]],
     [[("360×800 · 留边 16", 9.6, C_LIGHT_BODY, False, FONT_MONO)],
      [("热区 ", 9.4, C_LIGHT_MUTED, False), ("48×48", 9.4, C_AND, True, FONT_MONO), (" · 5档断点", 9.4, C_LIGHT_MUTED, False)]],
     [[("vp · 4/8网格(16/24)", 9.5, C_LIGHT_BODY, False, FONT_MONO)],
      [("2/4/8/12列 + ", 9.4, C_LIGHT_MUTED, False), ("卡片自变", 9.4, C_HAR, True)]],
     "苹果机型少最省心；\n安卓靠断点扛杂屏；\n鸿蒙连小卡片都能排。"),
]

row_start_y = p9_top + p9_cap + 0.04
for ri, (idx_t, dname, ios_seg, and_seg, har_seg, vrd_txt) in enumerate(dims_p9):
    ry = row_start_y + ri * p9_rh
    add_oval(s9, rail_x + 0.04, ry + 0.21, 0.36, 0.36, fill=C_WARM_INK)
    add_text(s9, rail_x + 0.04, ry + 0.21, 0.36, 0.36, idx_t, size=9.0, color=C_WARM_BG, bold=True,
             align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, font_name=FONT_MONO)
    add_text(s9, rail_x + 0.46, ry + 0.19, 0.64, 0.40, dname, size=12.6, color=C_WARM_INK, bold=True,
             valign=MSO_ANCHOR.MIDDLE)
    for px, pw, segs in [(c_ios_x, c_w_ios, ios_seg), (c_and_x, c_w_and, and_seg), (c_har_x, c_w_har, har_seg)]:
        add_rich_text(s9, px + 0.16, ry + 0.06, pw - 0.28, p9_rh - 0.12,
                      segs, valign=MSO_ANCHOR.MIDDLE, line_spacing=1.38)
        if ri < 4:
            add_line(s9, px + 0.16, ry + p9_rh, pw - 0.32, RGBColor(0xDC, 0xE1, 0xE8), thickness_pt=0.55)
    add_text(s9, c_vrd_x + 0.16, ry + 0.06, c_w_vrd - 0.28, p9_rh - 0.12, vrd_txt,
             size=9.5, color=RGBColor(0xE6, 0xEC, 0xF4), valign=MSO_ANCHOR.MIDDLE, line_spacing=1.36)
    if ri < 4:
        add_line(s9, c_vrd_x + 0.16, ry + p9_rh, c_w_vrd - 0.32, C_VERDICT_LIN, thickness_pt=0.55)

add_line(s9, ML, 6.88, CW, C_WARM_LINE, thickness_pt=0.8)
add_rich_text(s9, ML, 6.96, CW, 0.30,
              [[("✦  小彩蛋   ", 10.0, C_SPARK, True),
                ("苹果写的“外圆角 = 内圆角 + 边距”和安卓写的“内圆角 = 外圆角 − 边距”，其实是同一条规矩。   ·   ", 9.4, C_WARM_MUTED, False),
                ("圆点：黑=苹果  绿=安卓  蓝=鸿蒙", 9.1, C_WARM_INK, True)]],
              valign=MSO_ANCHOR.MIDDLE)

# ===========================================================================
# P10 · 50/50 DAYLIGHT vs NIGHT — Drafting Seam Ticks + Brackets + Ghost Globe
# ===========================================================================
C_DAY_BG   = RGBColor(0xF4, 0xF6, 0xFA)
C_NIGHT_BG = RGBColor(0x0B, 0x0F, 0x17)
HALF_W = 13.333 / 2.0

s10 = prs.slides.add_slide(BLANK)
add_rect(s10, 0, 0, HALF_W, 7.5, fill=C_DAY_BG)
add_rect(s10, HALF_W, 0, HALF_W + 0.01, 7.5, fill=C_NIGHT_BG)

# Subtle ghost wireframe globe in far lower-right corner of dark half
s10.shapes.add_picture(GLOBE_GHOST, Inches(11.15), Inches(5.32), width=Inches(2.35))

# Feathered left 3D render + dark right 3D render
s10.shapes.add_picture(IMG_P10_DAY, Inches(3.72), Inches(0.56), width=Inches(2.70))
s10.shapes.add_picture(IMG_P10_NIGHT, Inches(10.30), Inches(0.54), width=Inches(2.74))

# Outer corner drafting brackets echoing split poster craft
add_corner_brackets(s10, 0.34, 0.24, 5.98, 6.10, arm=0.18, col=RGBColor(0xCD, 0xD6, 0xE3), pt=0.65)
add_corner_brackets(s10, HALF_W + 0.34, 0.24, 5.98, 6.10, arm=0.18, col=RGBColor(0x28, 0x35, 0x4C), pt=0.65)

# Precision vertical tick seam along center split (runs cleanly behind 取舍 diamond!)
for ti in range(44):
    ty = 0.22 + ti * 0.14
    if 1.50 < ty < 2.46:
        continue
    is_m = (ti % 4 == 0)
    tw = 0.11 if is_m else 0.055
    add_line(s10, HALF_W - tw, ty, tw, RGBColor(0xC8, 0xD2, 0xDF), 0.5)
    add_line(s10, HALF_W, ty, tw, RGBColor(0x2E, 0x3D, 0x56), 0.5)

add_text(s10, 0.60, 0.40, 3.4, 0.24, "◉  DAYLIGHT  ·  06 结论（后台）", size=9.2, color=C_HAR, bold=True)
add_text(s10, HALF_W + 0.60, 0.40, 3.4, 0.24, "✦  NIGHT  ·  06 结论（手机）", size=9.2, color=C_AND_DARK, bold=True)
add_text(s10, 13.333 - 0.56 - 1.3, 0.40, 1.3, 0.24, "10 / 11", size=9.2, color=C_DARK_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)

add_text(s10, 0.60, 0.80, 3.4, 0.60, "做 B 端后台", size=31.0, color=C_LIGHT_TEXT, bold=True, line_spacing=1.1)
add_text(s10, 0.60, 1.44, 3.4, 0.56, "一天盯 8 小时，\n图的是快、准、不累眼", size=12.0, color=C_LIGHT_MUTED, line_spacing=1.40)

add_text(s10, HALF_W + 0.60, 0.80, 3.4, 0.60, "做手机 App", size=31.0, color=C_DARK_TEXT, bold=True, line_spacing=1.1)
add_text(s10, HALF_W + 0.60, 1.44, 3.4, 0.56, "碎片时间单手点，\n图的是顺手、不点歪", size=12.0, color=C_DARK_MUTED, line_spacing=1.40)

b_rules_p10 = [
    ("1", "间距和颜色用“用途名”管", "4/8px 步进，换肤和切深色都不乱"),
    ("2", "对比度够高，报错不止变红", "颜色 + 图标 + 文字，盯表格不费眼"),
    ("3", "键盘和鼠标都要顺", "悬停有反应、Tab 能切、Esc 能关"),
    ("4", "宽屏分栏，弹窗别拉太宽", "列表详情同屏，普通弹窗锁舒适宽度"),
    ("5", "状态老实，小事给撤销", "加载/空态/重试画齐，大事才弹确认"),
]
c_rules_p10 = [
    ("1", "热区和安全区绝对不省", "够 44/48/46，躲开灵动岛和小黑条"),
    ("2", "顺着单手大拇指排", "主操作放中下部，3–5 项放底栏不乱藏"),
    ("3", "尊重各家系统的老习惯", "苹果左滑回、安卓双侧回、鸿蒙实况窗"),
    ("4", "正文别太抠，跟系统放大", "苹果 17 / 安卓 14–16 / 鸿蒙 16，不写死 px"),
    ("5", "早想好折叠屏，守住品牌色", "大屏拆双栏，别被背景或透明带跑"),
]
for i in range(5):
    ry = 2.48 + i * 0.64
    n, t, d = b_rules_p10[i]
    add_rect(s10, 0.60, ry + 0.05, 0.31, 0.31, fill=C_HAR, rounded=True, radius=0.28)
    add_text(s10, 0.60, ry + 0.05, 0.31, 0.31, n, size=10.2, color=C_WHITE, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, font_name=FONT_MONO)
    add_text(s10, 1.05, ry, 4.98, 0.26, t, size=12.0, color=C_LIGHT_TEXT, bold=True)
    add_text(s10, 1.05, ry + 0.28, 4.98, 0.24, d, size=9.9, color=C_LIGHT_MUTED)
    if i < 4:
        add_line(s10, 0.60, ry + 0.56, 5.46, RGBColor(0xE0, 0xE5, 0xEE), thickness_pt=0.55)

    n2, t2, d2 = c_rules_p10[i]
    add_rect(s10, HALF_W + 0.60, ry + 0.05, 0.31, 0.31, fill=C_AND_BRIGHT, rounded=True, radius=0.28)
    add_text(s10, HALF_W + 0.60, ry + 0.05, 0.31, 0.31, n2, size=10.2, color=C_NIGHT_BG, bold=True, align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE, font_name=FONT_MONO)
    add_text(s10, HALF_W + 1.05, ry, 4.98, 0.26, t2, size=12.0, color=C_DARK_TEXT, bold=True)
    add_text(s10, HALF_W + 1.05, ry + 0.28, 4.98, 0.24, d2, size=9.9, color=C_DARK_MUTED)
    if i < 4:
        add_line(s10, HALF_W + 0.60, ry + 0.56, 5.46, C_DARK_LINE, thickness_pt=0.55)

add_rect(s10, 0.60, 5.76, 5.46, 0.45, fill=C_RED_SOFT, line=C_RED_LINE, line_pt=0.75, rounded=True, radius=0.22)
add_text(s10, 0.78, 5.76, 5.10, 0.45, "别硬搬：少铺毛玻璃 · 别抄 17pt 大字 · 别加花哨弹跳",
         size=9.5, color=C_RED, bold=True, valign=MSO_ANCHOR.MIDDLE)

add_rect(s10, HALF_W + 0.60, 5.76, 5.46, 0.45, fill=RGBColor(0x2B, 0x16, 0x1C), line=RGBColor(0x5B, 0x26, 0x31), line_pt=0.75, rounded=True, radius=0.22)
add_text(s10, HALF_W + 0.78, 5.76, 5.10, 0.45, "别硬搬：别搬网页密表 · 别每行套框 · 别抹平三端习惯",
         size=9.5, color=C_RED_DARK, bold=True, valign=MSO_ANCHOR.MIDDLE)

add_diamond(s10, HALF_W - 0.44, 1.54, 0.88, 0.88, fill=RGBColor(0x14, 0x1B, 0x2A), line=C_SPARK_DARK, line_pt=1.35)
add_text(s10, HALF_W - 0.36, 1.83, 0.72, 0.30, "取 舍", size=10.6, color=C_WHITE, bold=True,
         align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

rib_w = 10.90
rib_x = (13.333 - rib_w) / 2.0
add_rect(s10, rib_x, 6.46, rib_w, 0.58, fill=RGBColor(0x13, 0x1A, 0x2A),
         line=RGBColor(0x33, 0x41, 0x55), line_pt=0.9, rounded=True, radius=0.5)
add_rich_text(s10, rib_x + 0.36, 6.46, rib_w - 0.72, 0.58,
              [[("✦  ", 9.5, C_SPARK_DARK, True),
                ("一句话带走   ", 11.0, C_SPARK_DARK, True),
                ("后台守效率、秩序和键鼠顺手；手机守手感、热区和系统老习惯。", 11.0, C_WHITE, True),
                ("   ·   跨端真正统一的不是皮囊，而是规则清楚、反馈老实。", 9.6, C_DARK_MUTED, False)]],
              align=PP_ALIGN.CENTER, valign=MSO_ANCHOR.MIDDLE)

# ===========================================================================
# P11 · MIDNIGHT BENTO ARCHIVE — Wireframe Globe + Barcode + Corner Brackets
# ===========================================================================
C_MIDNIGHT    = RGBColor(0x07, 0x0A, 0x11)
C_BENTO_CARD  = RGBColor(0x0E, 0x14, 0x20)
C_BENTO_EDGE  = RGBColor(0x21, 0x2D, 0x44)
C_BENTO_TRACK = RGBColor(0x1B, 0x25, 0x38)
C_AMBER       = RGBColor(0xFB, 0xBF, 0x24)

s11 = prs.slides.add_slide(BLANK)
set_bg(s11, C_MIDNIGHT)

# Wireframe geodesic globe tucked subtly in upper-right void beside prism!
s11.shapes.add_picture(GLOBE_GHOST, Inches(6.92), Inches(0.18), width=Inches(1.88))
s11.shapes.add_picture(IMG_P11_PRISM, Inches(8.62), Inches(0.02), width=Inches(4.08))

add_pill(s11, ML, 0.40, 2.08, 0.29, "✦  07 · 抄作业地图", RGBColor(0x1A, 0x24, 0x38), C_HAR_DARK,
         size=8.8, bold=True, line=RGBColor(0x2E, 0x42, 0x67))
add_barcode(s11, ML + 2.26, 0.45, 0.19, RGBColor(0x3B, 0x4E, 0x6E),
            widths=[0.020, 0.010, 0.028, 0.010, 0.016, 0.032, 0.010, 0.018], gap=0.015)
add_text(s11, ML + 2.74, 0.44, 2.6, 0.22, "OPEN-SOURCE ARCHIVE", size=8.4, color=RGBColor(0x52, 0x64, 0x7E),
         bold=True, font_name=FONT_MONO)
add_text(s11, 13.333 - MR - 1.6, 0.42, 1.6, 0.24, "11 / 11", size=9.2, color=C_DARK_MUTED, align=PP_ALIGN.RIGHT, font_name=FONT_MONO)

add_text(s11, ML, 0.80, 7.2, 0.56, "不想从零抠？直接翻这 4 组高星作业",
         size=28.0, color=C_DARK_TEXT, bold=True, line_spacing=1.12)
add_text(s11, ML, 1.38, 7.6, 0.28, "条越长星越多（2026-12-18 近似值）· 完整 45+ 仓库和可点链接全在配套速查文档里。",
         size=10.6, color=C_DARK_MUTED)

gcw = (CW - 0.54) / 4.0
by_top = 1.90
bento_h = 4.08

gcols_p11 = [
    ("苹果 · iOS", C_IOS_DARK, RGBColor(0x24, 0x2B, 0x38), [
        ("awesome-ios", "63k★", 0.78, "组件与工具大导航，缺啥翻这"),
        ("Kingfisher", "24.4k★", 0.59, "地道图片加载与缓存体感"),
        ("SnapKit", "20.3k★", 0.55, "自动布局和安全区怎么写"),
        ("apple-design-skill", "8.5k★", 0.39, "按 HIG 思路给界面挑毛病"),
        ("sample-food-truck", "1.9k★", 0.21, "官方多尺寸自适应样板"),
    ]),
    ("安卓 · Android", C_AND_DARK, RGBColor(0x10, 0x2C, 0x1E), [
        ("compose-samples", "23.6k★", 0.58, "官方 Reply 小屏切平板双栏"),
        ("nowinandroid", "22.3k★", 0.57, "壁纸取色和全屏透底咋落地"),
        ("material-web", "11.6k★", 0.44, "官方 M3 搬到网页的标准模样"),
        ("mdui", "4.5k★", 0.30, "中文友好 M3 组件，查字号"),
        ("color-utilities", "2.3k★", 0.23, "它咋自动配出看得清的色"),
    ]),
    ("鸿蒙 · HarmonyOS", C_HAR_DARK, RGBColor(0x10, 0x22, 0x42), [
        ("Awesome-HarmonyOS", "20.1k★", 0.55, "资料、教程与工具最全索引"),
        ("ClashBox", "5.1k★", 0.32, "真实多端 App：跨屏切分栏"),
        ("KuiklyUI", "3.6k★", 0.28, "腾讯开源，一套代码出三端"),
        ("harmony-next.skills", "380★", 0.13, "新版布局、弹窗与字号边界"),
        ("ibest-ui", "199★", 0.10, "悬浮底栏与 70+ 现成控件"),
    ]),
    ("后台 · 跨端工具", C_AMBER, RGBColor(0x2F, 0x24, 0x10), [
        ("flutter / flutter", "182k★", 1.00, "一套代码咋兼容苹果和安卓"),
        ("ui-ux-pro-max-skill", "160k★", 0.96, "配色、排版与体验自查字典"),
        ("shadcn/ui", "131k★", 0.91, "现代网页组件底座方便按需改"),
        ("ant-design", "100k★", 0.85, "国内后台表格表单事实标准"),
        ("weui / vant", "27k/24k★", 0.61, "国民级简洁手机留白与弹窗"),
    ]),
]

for gi, (gtitle, gcol, gsoft, items) in enumerate(gcols_p11):
    gx = ML + gi * (gcw + 0.18)
    add_rect(s11, gx, by_top, gcw, bento_h, fill=C_BENTO_CARD, line=C_BENTO_EDGE, line_pt=0.85,
             rounded=True, radius=0.05)
    add_rect(s11, gx + 0.20, by_top, gcw - 0.40, 0.048, fill=gcol)
    add_oval(s11, gx + 0.18, by_top + 0.24, 0.09, 0.09, fill=gcol)
    add_text(s11, gx + 0.34, by_top + 0.15, gcw - 0.50, 0.28, gtitle, size=12.4, color=C_DARK_TEXT, bold=True)
    add_line(s11, gx + 0.18, by_top + 0.52, gcw - 0.36, C_BENTO_EDGE, thickness_pt=0.65)
    for ii, (repo, stars, bar_frac, desc) in enumerate(items):
        iy = by_top + 0.64 + ii * 0.67
        sw_pill = 0.72 if len(stars) <= 6 else 0.92
        add_text(s11, gx + 0.18, iy, gcw - 0.36 - sw_pill - 0.04, 0.24, repo,
                 size=9.2, color=C_DARK_TEXT, bold=True, font_name=FONT_MONO)
        add_pill(s11, gx + gcw - 0.18 - sw_pill, iy, sw_pill, 0.23, stars, gsoft, gcol,
                 size=8.0, bold=True, font_name=FONT_MONO)
        bar_w = gcw - 0.36
        add_rect(s11, gx + 0.18, iy + 0.27, bar_w, 0.044, fill=C_BENTO_TRACK, rounded=True, radius=0.5)
        add_rect(s11, gx + 0.18, iy + 0.27, max(0.10, bar_w * bar_frac), 0.044, fill=gcol, rounded=True, radius=0.5)
        add_text(s11, gx + 0.18, iy + 0.35, gcw - 0.36, 0.24, desc,
                 size=8.9, color=C_DARK_MUTED, line_spacing=1.18)

add_rect(s11, ML, 6.14, CW, 0.52, fill=C_BENTO_CARD, line=C_BENTO_EDGE, line_pt=0.85, rounded=True, radius=0.18)
add_rich_text(s11, ML + 0.24, 6.14, CW - 0.48, 0.52,
              [[("✦  排版 & 胶水工具：  ", 9.8, C_DARK_TEXT, True),
                ("350-layout-compositions (940★)", 9.2, C_AMBER, True, FONT_MONO),
                (" 版式速查  ·  ", 9.2, C_DARK_MUTED, False),
                ("style-dictionary (4.9k★)", 9.2, C_AND_DARK, True, FONT_MONO),
                (" 多端色板  ·  ", 9.2, C_DARK_MUTED, False),
                ("slidev (49.9k★)", 9.2, C_IOS_DARK, True, FONT_MONO),
                (" 写笔记做 PPT", 9.2, C_DARK_MUTED, False)]],
              valign=MSO_ANCHOR.MIDDLE)

add_text(s11, ML, 6.80, CW, 0.28,
         "小提醒：鸿蒙底层引擎主阵地在 AtomGit/Gitee，别光盯 GitHub 镜像星数   ·   全部官网与 45+ 可点链接见《三端设计规范对比速查.md》   ·   感谢看完！",
         size=9.1, color=RGBColor(0x78, 0x87, 0x9E), align=PP_ALIGN.CENTER)

os.makedirs(os.path.dirname(OUT_PPTX), exist_ok=True)
prs.save(OUT_PPTX)
print("SAVED ENRICHED PPTX:", OUT_PPTX, "SLIDES:", len(prs.slides))
