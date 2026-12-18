"""Zero-shadow python-pptx editorial drafting toolkit.

Critical fix:
  PowerPoint applies theme outer drop shadows via <p:style><a:effectRef idx="2">.
  Clearing <a:effectLst/> alone is insufficient — kill_shadow() sets idx="0".
"""

from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

# ---------------------------------------------------------------------------
# Palette & Canvas Tokens (13.333 x 7.5 in, 16:9)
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


def kill_shadow(sh):
    """Strip both explicit effectLst and Office theme effectRef shadow."""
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


def add_crosshair(slide, cx, cy, sz=0.14, col=C_LIGHT_TICK, pt=0.7):
    add_line(slide, cx - sz / 2, cy, sz, col, thickness_pt=pt)
    add_vline(slide, cx, cy - sz / 2, sz, col, thickness_pt=pt)


def add_corner_brackets(slide, x, y, w, h, arm=0.17, col=C_LIGHT_TICK, pt=0.8):
    add_line(slide, x, y, arm, col, pt)
    add_vline(slide, x, y, arm, col, pt)
    add_line(slide, x + w - arm, y, arm, col, pt)
    add_vline(slide, x + w, y, arm, col, pt)
    add_line(slide, x, y + h, arm, col, pt)
    add_vline(slide, x, y + h - arm, arm, col, pt)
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


def add_ruler_strip(slide, x, y, w, tick_col, label_col, labels=None):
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


def add_header(slide, kicker, page_num, title, subtitle, spec_tag="", dark=False,
               accent=C_HAR, title_w=None, total_pages=11, series_label="三套规范速通"):
    add_rect(slide, ML, 0.48, 0.26, 0.052, fill=accent)
    add_text(slide, ML + 0.36, 0.37, 5.2, 0.26, f"✦  {kicker}", size=9.8, color=accent, bold=True)
    cnt_col = C_DARK_MUTED if dark else C_LIGHT_MUTED
    tick_col = C_DARK_TICK if dark else C_LIGHT_TICK
    if spec_tag:
        add_text(slide, 13.333 - MR - 5.2, 0.38, 2.55, 0.24, spec_tag, size=8.0,
                 color=RGBColor(0x64, 0x74, 0x8B) if dark else RGBColor(0x88, 0x92, 0xA0),
                 align=PP_ALIGN.RIGHT, font_name=FONT_MONO)
        add_vline(slide, 13.333 - MR - 2.52, 0.41, 0.16, tick_col, 0.65)
    add_text(slide, 13.333 - MR - 2.40, 0.37, 2.40, 0.26,
             f"{series_label}  ·  {page_num:02d} / {total_pages:02d}",
             size=9.2, color=cnt_col, align=PP_ALIGN.RIGHT, font_name=FONT_CN)
    t_col = C_DARK_TEXT if dark else C_LIGHT_TEXT
    s_col = C_DARK_MUTED if dark else C_LIGHT_MUTED
    tw = title_w if title_w is not None else CW
    add_text(slide, ML, 0.69, tw, 0.56, title, size=27.5, color=t_col, bold=True, line_spacing=1.12)
    add_text(slide, ML, 1.30, tw, 0.30, subtitle, size=11.4, color=s_col, line_spacing=1.2)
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
