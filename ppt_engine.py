"""
PPT Engine — Premium Professional PowerPoint Generator
Generates stunning dark-themed presentations with gradients, decorative shapes,
polished typography, footer bars, and visual flowcharts using python-pptx.
"""

import io
from pptx import Presentation
from pptx.util import Inches, Pt, Emu
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn


# ═══════════════════════════════════════════════
#  COLOR PALETTE — Premium Dark Theme
# ═══════════════════════════════════════════════
BG_DARK    = RGBColor(0x0B, 0x0E, 0x17)
BG_SLIDE   = RGBColor(0x0F, 0x12, 0x1F)
BG_CARD    = RGBColor(0x16, 0x1B, 0x2E)
BG_ALT     = RGBColor(0x11, 0x15, 0x22)
PRIMARY    = RGBColor(0x6C, 0x63, 0xFF)
ACCENT     = RGBColor(0x00, 0xD4, 0xAA)
ACCENT2    = RGBColor(0xFF, 0x6B, 0x6B)
BLUE       = RGBColor(0x38, 0xBD, 0xF8)
YELLOW     = RGBColor(0xFF, 0xD9, 0x3D)
PURPLE     = RGBColor(0xA7, 0x8B, 0xFA)
WHITE      = RGBColor(0xF1, 0xF5, 0xF9)
BODY_TEXT  = RGBColor(0xCB, 0xD5, 0xE1)
DIM        = RGBColor(0x94, 0xA3, 0xB8)
MUTED      = RGBColor(0x64, 0x74, 0x8B)
BORDER_CLR = RGBColor(0x1E, 0x29, 0x3B)
FOOTER_BG  = RGBColor(0x0A, 0x0C, 0x14)

SLIDE_W = Inches(13.333)
SLIDE_H = Inches(7.5)

ACCENT_COLORS = [PRIMARY, ACCENT, BLUE, ACCENT2, YELLOW, PURPLE]
ICON_SYMBOLS = ["◆", "●", "■", "▲", "★", "◈"]


def _rgb(color):
    s = str(color)
    return int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16)


def _dim_color(color, factor=5):
    r, g, b = _rgb(color)
    return RGBColor(max(r // factor, 4), max(g // factor, 4), max(b // factor, 4))


def _glow_color(color, factor=3):
    r, g, b = _rgb(color)
    return RGBColor(min(r // factor, 60), min(g // factor, 60), min(b // factor, 60))


# ═══════════════════════════════════════════════
#  CORE SHAPE & TEXT PRIMITIVES
# ═══════════════════════════════════════════════
def _set_bg(slide, color=BG_SLIDE):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def _shape(slide, left, top, w, h, fill=BG_CARD, border=BORDER_CLR,
           shape_type=MSO_SHAPE.ROUNDED_RECTANGLE):
    shape = slide.shapes.add_shape(shape_type, left, top, w, h)
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if border:
        shape.line.color.rgb = border
        shape.line.width = Pt(1)
    else:
        shape.line.fill.background()
    return shape


def _text(slide, left, top, w, h, text, size=14, color=WHITE, bold=False,
          align=PP_ALIGN.LEFT, font='Calibri', anchor=MSO_ANCHOR.TOP):
    box = slide.shapes.add_textbox(left, top, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    tf.auto_size = None
    try:
        tf.vertical_anchor = anchor
    except Exception:
        pass
    p = tf.paragraphs[0]
    p.text = text
    p.font.size = Pt(size)
    p.font.color.rgb = color
    p.font.bold = bold
    p.font.name = font
    p.alignment = align
    return box


def _rich_tf(slide, left, top, w, h):
    box = slide.shapes.add_textbox(left, top, w, h)
    tf = box.text_frame
    tf.word_wrap = True
    return tf


def _run(paragraph, text, size=14, color=WHITE, bold=False, font='Calibri'):
    run = paragraph.add_run()
    run.text = text
    run.font.size = Pt(size)
    run.font.color.rgb = color
    run.font.bold = bold
    run.font.name = font
    return run


# ═══════════════════════════════════════════════
#  REUSABLE DESIGN COMPONENTS
# ═══════════════════════════════════════════════

def _accent_bar(slide, left, top, w=Inches(3), h=Inches(0.04), color=ACCENT):
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, left, top, w, h)
    bar.fill.solid()
    bar.fill.fore_color.rgb = color
    bar.line.fill.background()
    return bar


def _decorative_orb(slide, x, y, size, color, opacity_factor=6):
    orb = slide.shapes.add_shape(MSO_SHAPE.OVAL, x, y, size, size)
    orb.fill.solid()
    orb.fill.fore_color.rgb = _dim_color(color, opacity_factor)
    orb.line.fill.background()
    return orb


def _corner_decoration(slide):
    """Add subtle geometric decorations to corners."""
    # Top-right dots
    for i in range(3):
        for j in range(3):
            x = Inches(12.0) + i * Inches(0.2)
            y = Inches(0.3) + j * Inches(0.2)
            dot = _shape(slide, x, y, Inches(0.04), Inches(0.04),
                         fill=_dim_color(PRIMARY, 3), border=None,
                         shape_type=MSO_SHAPE.OVAL)


def _slide_header(slide, title, idx, total):
    """Standard slide header with tag + title + accent bar."""
    # Slide tag
    tag_w, tag_h = Inches(1.8), Inches(0.32)
    _shape(slide, Inches(0.6), Inches(0.4), tag_w, tag_h,
           fill=_glow_color(ACCENT, 2), border=RGBColor(0x00, 0x60, 0x50))
    _text(slide, Inches(0.6), Inches(0.4), tag_w, tag_h,
          f"SLIDE  {idx:02d} / {total:02d}", size=9, color=ACCENT,
          bold=True, align=PP_ALIGN.CENTER, font='Consolas')

    # Title
    _text(slide, Inches(0.6), Inches(0.9), Inches(11.5), Inches(0.65),
          title, size=28, color=WHITE, bold=True, font='Calibri')

    # Accent bar below title
    _accent_bar(slide, Inches(0.6), Inches(1.55), w=Inches(2.5), color=PRIMARY)

    # Subtle thin line across full width
    _accent_bar(slide, Inches(0.6), Inches(1.62), w=Inches(12.1), h=Inches(0.005),
                color=BORDER_CLR)


def _footer_bar(slide, presentation_title=""):
    """Professional footer bar at the bottom of each slide."""
    bar_y = Inches(7.0)
    bar_h = Inches(0.45)

    # Footer background
    _shape(slide, Inches(0), bar_y, SLIDE_W, bar_h,
           fill=FOOTER_BG, border=None, shape_type=MSO_SHAPE.RECTANGLE)

    # Top border line
    _accent_bar(slide, Inches(0), bar_y, w=SLIDE_W, h=Inches(0.015), color=BORDER_CLR)

    # Left: branding dot + text
    _shape(slide, Inches(0.5), bar_y + Inches(0.13), Inches(0.18), Inches(0.18),
           fill=PRIMARY, border=None, shape_type=MSO_SHAPE.OVAL)
    _text(slide, Inches(0.8), bar_y + Inches(0.08), Inches(4), Inches(0.3),
          "PPT Builder", size=8, color=MUTED, bold=True, font='Calibri')

    # Center: title
    if presentation_title:
        _text(slide, Inches(4), bar_y + Inches(0.08), Inches(5.3), Inches(0.3),
              presentation_title, size=8, color=MUTED, align=PP_ALIGN.CENTER, font='Calibri')


def _bullet_card(slide, x, y, w, h, idx, text, color):
    """Single bullet item styled as a card with number badge and accent border."""
    _shape(slide, x, y, w, h, fill=BG_CARD, border=BORDER_CLR)

    # Left accent border
    _shape(slide, x, y, Inches(0.04), h, fill=color, border=None,
           shape_type=MSO_SHAPE.RECTANGLE)

    # Number badge
    badge_sz = Inches(0.42)
    _shape(slide, x + Inches(0.2), y + (h - badge_sz) / 2, badge_sz, badge_sz,
           fill=_dim_color(color, 3), border=None, shape_type=MSO_SHAPE.OVAL)
    _text(slide, x + Inches(0.2), y + (h - badge_sz) / 2 - Inches(0.02),
          badge_sz, badge_sz,
          f"{idx + 1}", size=13, color=color, bold=True, align=PP_ALIGN.CENTER,
          font='Consolas')

    # Text
    _text(slide, x + Inches(0.8), y + Inches(0.1), w - Inches(1.0), h - Inches(0.2),
          text, size=11, color=BODY_TEXT)


def _bullet_list_rich(slide, left, top, w, h, items, size=12):
    """Bulleted list with colored accent markers."""
    tf = _rich_tf(slide, left, top, w, h)
    for i, item in enumerate(items):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        color = ACCENT_COLORS[i % len(ACCENT_COLORS)]
        _run(p, f"{ICON_SYMBOLS[i % len(ICON_SYMBOLS)]}  ", size=size, color=color, bold=True)
        _run(p, item, size=size, color=BODY_TEXT)
        p.space_after = Pt(6)


# ═══════════════════════════════════════════════
#  SLIDE LAYOUT RENDERERS
# ═══════════════════════════════════════════════

def _render_title_slide(prs, slide_data, idx, total, pres_title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, BG_DARK)

    # Decorative orbs
    _decorative_orb(slide, Inches(10.2), Inches(-0.5), Inches(4), PRIMARY, 7)
    _decorative_orb(slide, Inches(-0.5), Inches(4.5), Inches(3.5), ACCENT, 8)
    _decorative_orb(slide, Inches(8), Inches(5), Inches(2), BLUE, 10)

    # Corner dots
    _corner_decoration(slide)

    # Top accent line
    _accent_bar(slide, Inches(0), Inches(0), w=SLIDE_W, h=Inches(0.04), color=PRIMARY)

    # Presentation chip
    chip_w = Inches(3.2)
    _shape(slide, (SLIDE_W - chip_w) // 2, Inches(1.8), chip_w, Inches(0.45),
           fill=_glow_color(ACCENT, 2), border=RGBColor(0x00, 0x60, 0x50))
    _text(slide, (SLIDE_W - chip_w) // 2, Inches(1.8), chip_w, Inches(0.45),
          "✦  PRESENTATION  ✦", size=10, color=ACCENT, bold=True,
          align=PP_ALIGN.CENTER, font='Calibri')

    # Main title
    title = slide_data.get("title", "Presentation")
    _text(slide, Inches(1.5), Inches(2.6), Inches(10.3), Inches(1.4),
          title, size=44, color=WHITE, bold=True, align=PP_ALIGN.CENTER, font='Calibri')

    # Accent bar below title
    _accent_bar(slide, Inches(5.5), Inches(3.95), w=Inches(2.3), h=Inches(0.05), color=PRIMARY)

    # Subtitle
    main = slide_data.get("main_content", [])
    if len(main) > 0:
        _text(slide, Inches(2), Inches(4.2), Inches(9.3), Inches(0.8),
              main[0], size=22, color=BODY_TEXT, bold=False, align=PP_ALIGN.CENTER)

    # Description
    if len(main) > 1:
        _text(slide, Inches(2.5), Inches(5.1), Inches(8.3), Inches(1.2),
              main[1], size=13, color=DIM, align=PP_ALIGN.CENTER)

    _footer_bar(slide, title)


def _render_title_content(prs, slide_data, idx, total, pres_title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide)
    _corner_decoration(slide)
    _slide_header(slide, slide_data.get("title", ""), idx, total)

    items = slide_data.get("main_content", [])
    n = len(items)

    if n <= 6:
        card_h = min(Inches(0.78), Inches(4.8) // max(n, 1))
        gap = Inches(0.08)
        for i, item in enumerate(items):
            y = Inches(1.85) + i * (card_h + gap)
            color = ACCENT_COLORS[i % len(ACCENT_COLORS)]
            _bullet_card(slide, Inches(0.5), y, Inches(12.2), card_h, i, item, color)
    else:
        _bullet_list_rich(slide, Inches(0.7), Inches(1.85), Inches(11.8), Inches(4.8), items)

    _footer_bar(slide, pres_title)


def _render_two_column(prs, slide_data, idx, total, pres_title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide)
    _corner_decoration(slide)
    _slide_header(slide, slide_data.get("title", ""), idx, total)

    left = slide_data.get("left_content", [])
    right = slide_data.get("right_content", [])

    col_w = Inches(5.85)
    col_h = Inches(4.7)

    # Left column
    _shape(slide, Inches(0.5), Inches(1.85), col_w, col_h, fill=BG_CARD, border=BORDER_CLR)
    _accent_bar(slide, Inches(0.5), Inches(1.85), w=col_w, h=Inches(0.05), color=PRIMARY)

    # Left icon
    _shape(slide, Inches(0.7), Inches(2.1), Inches(0.4), Inches(0.4),
           fill=_dim_color(PRIMARY, 3), border=None, shape_type=MSO_SHAPE.OVAL)
    _text(slide, Inches(0.7), Inches(2.08), Inches(0.4), Inches(0.4),
          "◆", size=12, color=PRIMARY, bold=True, align=PP_ALIGN.CENTER)

    if left:
        _text(slide, Inches(1.2), Inches(2.1), col_w - Inches(1.0), Inches(0.35),
              left[0], size=14, color=WHITE, bold=True)
        if len(left) > 1:
            _bullet_list_rich(slide, Inches(0.8), Inches(2.65), col_w - Inches(0.5),
                              col_h - Inches(1.0), left[1:], size=11)

    # Right column
    _shape(slide, Inches(6.65), Inches(1.85), col_w, col_h, fill=BG_CARD, border=BORDER_CLR)
    _accent_bar(slide, Inches(6.65), Inches(1.85), w=col_w, h=Inches(0.05), color=ACCENT)

    # Right icon
    _shape(slide, Inches(6.85), Inches(2.1), Inches(0.4), Inches(0.4),
           fill=_dim_color(ACCENT, 3), border=None, shape_type=MSO_SHAPE.OVAL)
    _text(slide, Inches(6.85), Inches(2.08), Inches(0.4), Inches(0.4),
          "●", size=12, color=ACCENT, bold=True, align=PP_ALIGN.CENTER)

    if right:
        _text(slide, Inches(7.35), Inches(2.1), col_w - Inches(1.0), Inches(0.35),
              right[0], size=14, color=WHITE, bold=True)
        if len(right) > 1:
            _bullet_list_rich(slide, Inches(6.95), Inches(2.65), col_w - Inches(0.5),
                              col_h - Inches(1.0), right[1:], size=11)

    _footer_bar(slide, pres_title)


def _render_section_header(prs, slide_data, idx, total, pres_title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide, BG_DARK)

    # Large decorative elements
    _decorative_orb(slide, Inches(4.5), Inches(1), Inches(5.5), PRIMARY, 7)
    _decorative_orb(slide, Inches(1), Inches(4), Inches(3), ACCENT, 9)

    # Corner dots
    _corner_decoration(slide)

    # Top + bottom accent lines
    _accent_bar(slide, Inches(0), Inches(0), w=SLIDE_W, h=Inches(0.04), color=PRIMARY)
    _accent_bar(slide, Inches(0), Inches(7.46), w=SLIDE_W, h=Inches(0.04), color=ACCENT)

    _shape(slide, Inches(0.6), Inches(0.4), Inches(1.8), Inches(0.32),
           fill=_glow_color(ACCENT, 2), border=RGBColor(0x00, 0x60, 0x50))
    _text(slide, Inches(0.6), Inches(0.4), Inches(1.8), Inches(0.32),
          f"SLIDE  {idx:02d} / {total:02d}", size=9, color=ACCENT,
          bold=True, align=PP_ALIGN.CENTER, font='Consolas')

    # Big centered title
    _text(slide, Inches(1.5), Inches(2.6), Inches(10.3), Inches(1.5),
          slide_data.get("title", ""), size=40, color=WHITE, bold=True,
          align=PP_ALIGN.CENTER, font='Calibri')

    # Centered accent bar
    _accent_bar(slide, Inches(5.5), Inches(4.1), w=Inches(2.3), h=Inches(0.05), color=ACCENT)

    # Subtitle
    main = slide_data.get("main_content", [])
    if main:
        _text(slide, Inches(2.5), Inches(4.4), Inches(8.3), Inches(1.0),
              main[0], size=15, color=DIM, align=PP_ALIGN.CENTER)


def _render_comparison(prs, slide_data, idx, total, pres_title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide)
    _corner_decoration(slide)
    _slide_header(slide, slide_data.get("title", ""), idx, total)

    left = slide_data.get("left_content", [])
    right = slide_data.get("right_content", [])

    all_rows = max(len(left), len(right))
    if all_rows == 0:
        _footer_bar(slide, pres_title)
        return

    n_rows = all_rows
    tbl_top = Inches(1.85)
    tbl_h = Inches(4.7)
    row_h = min(tbl_h // max(n_rows, 1), Inches(0.85))

    tbl_shape = slide.shapes.add_table(n_rows, 2, Inches(0.5), tbl_top,
                                        Inches(12.2), tbl_h)
    table = tbl_shape.table
    table.columns[0].width = Inches(6.1)
    table.columns[1].width = Inches(6.1)

    for r in range(n_rows):
        table.rows[r].height = row_h
        for c in range(2):
            items = left if c == 0 else right
            cell = table.cell(r, c)
            cell.text = items[r] if r < len(items) else ""
            cell.margin_left = Pt(12)
            cell.margin_top = Pt(6)
            cell.margin_bottom = Pt(6)

            for para in cell.text_frame.paragraphs:
                if r == 0:
                    para.font.size = Pt(13)
                    para.font.bold = True
                    para.font.color.rgb = PRIMARY if c == 0 else ACCENT
                else:
                    para.font.size = Pt(11)
                    para.font.color.rgb = BODY_TEXT
                para.font.name = 'Calibri'
                para.alignment = PP_ALIGN.LEFT

            cell.fill.solid()
            if r == 0:
                cell.fill.fore_color.rgb = RGBColor(0x12, 0x18, 0x2A)
            else:
                cell.fill.fore_color.rgb = BG_SLIDE if r % 2 == 1 else BG_ALT

            # Styled borders
            tc = cell._tc
            tcPr = tc.get_or_add_tcPr()
            for bname in ['a:lnL', 'a:lnR', 'a:lnT', 'a:lnB']:
                ln = tcPr.find(qn(bname))
                if ln is None:
                    ln = tcPr.makeelement(qn(bname), {})
                    tcPr.append(ln)
                ln.set('w', '6350')
                for old in ln.findall(qn('a:solidFill')):
                    ln.remove(old)
                sf = ln.makeelement(qn('a:solidFill'), {})
                sc = sf.makeelement(qn('a:srgbClr'), {'val': '1E293B'})
                sf.append(sc)
                ln.append(sf)

    _footer_bar(slide, pres_title)


def _render_flowchart(prs, slide_data, idx, total, pres_title):
    """Premium horizontal flowchart with connected boxes, icons, and arrows."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide)
    _corner_decoration(slide)
    _slide_header(slide, slide_data.get("title", "Process Flow"), idx, total)

    steps = slide_data.get("flow_steps", [])
    if not steps:
        steps = slide_data.get("main_content", [])
    if not steps:
        _footer_bar(slide, pres_title)
        return

    n = len(steps)

    if n <= 5:
        # Single row horizontal flow
        box_w = Inches(2.0)
        box_h = Inches(3.2)
        arrow_gap = Inches(0.35)
        total_w = n * box_w + (n - 1) * arrow_gap
        sx = (SLIDE_W - total_w) / 2
        sy = Inches(2.0)

        for i, step in enumerate(steps):
            x = sx + i * (box_w + arrow_gap)
            color = ACCENT_COLORS[i % len(ACCENT_COLORS)]

            # Card background
            _shape(slide, x, sy, box_w, box_h, fill=BG_CARD, border=BORDER_CLR)

            # Top accent bar
            _accent_bar(slide, x, sy, w=box_w, h=Inches(0.045), color=color)

            # Step number circle
            circ_sz = Inches(0.55)
            circ_x = x + (box_w - circ_sz) / 2
            _shape(slide, circ_x, sy + Inches(0.35), circ_sz, circ_sz,
                   fill=color, border=None, shape_type=MSO_SHAPE.OVAL)
            _text(slide, circ_x, sy + Inches(0.33), circ_sz, circ_sz,
                  str(i + 1), size=16, color=WHITE, bold=True,
                  align=PP_ALIGN.CENTER, font='Consolas')

            # Step label
            lbl = f"STEP {i + 1}"
            _text(slide, x + Inches(0.1), sy + Inches(1.05), box_w - Inches(0.2), Inches(0.3),
                  lbl, size=8, color=color, bold=True, align=PP_ALIGN.CENTER, font='Consolas')

            # Step text
            _text(slide, x + Inches(0.12), sy + Inches(1.4), box_w - Inches(0.24), box_h - Inches(1.6),
                  step, size=10, color=BODY_TEXT, align=PP_ALIGN.CENTER)

            # Arrow connector
            if i < n - 1:
                arr_x = x + box_w + Inches(0.02)
                arr_y = sy + box_h / 2 - Inches(0.08)
                arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,
                                             arr_x, arr_y,
                                             arrow_gap - Inches(0.04), Inches(0.16))
                arr.fill.solid()
                arr.fill.fore_color.rgb = color
                arr.line.fill.background()
    else:
        # Two-row layout for 6+ steps
        max_cols = (n + 1) // 2
        box_w = Inches(min(2.0, 11.5 / max(max_cols, 1)))
        box_h = Inches(1.5)
        arrow_gap = Inches(0.3)

        for i, step in enumerate(steps):
            row = i // max_cols
            col = i % max_cols
            total_w = min(max_cols, n - row * max_cols) * box_w + (min(max_cols, n - row * max_cols) - 1) * arrow_gap
            sx = (SLIDE_W - total_w) / 2
            x = sx + col * (box_w + arrow_gap)
            y = Inches(2.0) + row * Inches(2.2)

            color = ACCENT_COLORS[i % len(ACCENT_COLORS)]
            _shape(slide, x, y, box_w, box_h, fill=BG_CARD, border=BORDER_CLR)
            _accent_bar(slide, x, y, w=box_w, h=Inches(0.04), color=color)

            circ_sz = Inches(0.4)
            _shape(slide, x + Inches(0.08), y + Inches(0.12), circ_sz, circ_sz,
                   fill=color, border=None, shape_type=MSO_SHAPE.OVAL)
            _text(slide, x + Inches(0.08), y + Inches(0.1), circ_sz, circ_sz,
                  str(i + 1), size=12, color=WHITE, bold=True,
                  align=PP_ALIGN.CENTER, font='Consolas')

            _text(slide, x + Inches(0.08), y + Inches(0.6), box_w - Inches(0.16), box_h - Inches(0.7),
                  step, size=10, color=BODY_TEXT, align=PP_ALIGN.CENTER)

            if col < max_cols - 1 and i < n - 1:
                arr_x = x + box_w + Inches(0.02)
                arr_y = y + box_h / 2 - Inches(0.06)
                arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW,
                                             arr_x, arr_y,
                                             arrow_gap - Inches(0.04), Inches(0.12))
                arr.fill.solid()
                arr.fill.fore_color.rgb = color
                arr.line.fill.background()

            if col == max_cols - 1 and i < n - 1:
                vy = y + box_h + Inches(0.1)
                vx = x + box_w / 2 - Inches(0.06)
                va = slide.shapes.add_shape(MSO_SHAPE.DOWN_ARROW, vx, vy,
                                            Inches(0.12), Inches(0.6))
                va.fill.solid()
                va.fill.fore_color.rgb = ACCENT
                va.line.fill.background()

    _footer_bar(slide, pres_title)


def _render_diagram_focus(prs, slide_data, idx, total, pres_title):
    """Architecture/component diagram with visual blocks and connectors."""
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide)
    _corner_decoration(slide)
    _slide_header(slide, slide_data.get("title", ""), idx, total)

    items = slide_data.get("main_content", [])
    if not items:
        _footer_bar(slide, pres_title)
        return

    n = len(items)

    if n <= 3:
        # Large architecture blocks with icons
        block_w = Inches(3.5)
        block_h = Inches(4.0)
        gap = Inches(0.45)
        total_w = n * block_w + (n - 1) * gap
        sx = (SLIDE_W - total_w) / 2

        for i, item in enumerate(items):
            x = sx + i * (block_w + gap)
            y = Inches(1.85)
            color = ACCENT_COLORS[i % len(ACCENT_COLORS)]

            _shape(slide, x, y, block_w, block_h, fill=BG_CARD, border=BORDER_CLR)
            _accent_bar(slide, x, y, w=block_w, h=Inches(0.05), color=color)

            # Icon circle
            circ_sz = Inches(0.65)
            cx = x + (block_w - circ_sz) / 2
            _shape(slide, cx, y + Inches(0.4), circ_sz, circ_sz,
                   fill=_dim_color(color, 3), border=color, shape_type=MSO_SHAPE.OVAL)
            _text(slide, cx, y + Inches(0.38), circ_sz, circ_sz,
                  ICON_SYMBOLS[i % len(ICON_SYMBOLS)], size=18, color=color,
                  bold=True, align=PP_ALIGN.CENTER)

            # Parse heading/desc
            parts = item.split(': ', 1) if ': ' in item else item.split(' – ', 1) if ' – ' in item else [item]
            heading = parts[0]
            desc = parts[1] if len(parts) > 1 else ""

            _text(slide, x + Inches(0.15), y + Inches(1.3), block_w - Inches(0.3), Inches(0.45),
                  heading, size=13, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

            _accent_bar(slide, x + Inches(0.5), y + Inches(1.8), w=block_w - Inches(1.0),
                        h=Inches(0.025), color=_dim_color(color, 2))

            if desc:
                _text(slide, x + Inches(0.15), y + Inches(2.0), block_w - Inches(0.3), block_h - Inches(2.3),
                      desc, size=10, color=DIM, align=PP_ALIGN.CENTER)

            # Connector arrow
            if i < n - 1:
                arr_x = x + block_w + Inches(0.05)
                ay = y + block_h / 2 - Inches(0.06)
                arr = slide.shapes.add_shape(MSO_SHAPE.RIGHT_ARROW, arr_x, ay,
                                              gap - Inches(0.1), Inches(0.12))
                arr.fill.solid()
                arr.fill.fore_color.rgb = DIM
                arr.line.fill.background()
    else:
        # Grid cards with accent side borders and icons
        cols = 2
        card_w = Inches(5.85)
        card_h = Inches(1.15) if n <= 4 else Inches(0.95)
        gap_x = Inches(0.3)
        gap_y = Inches(0.12)

        for i, item in enumerate(items):
            col = i % cols
            row = i // cols
            x = Inches(0.5) + col * (card_w + gap_x)
            y = Inches(1.85) + row * (card_h + gap_y)
            color = ACCENT_COLORS[i % len(ACCENT_COLORS)]

            _shape(slide, x, y, card_w, card_h, fill=BG_CARD, border=BORDER_CLR)
            _shape(slide, x, y, Inches(0.045), card_h, fill=color, border=None,
                   shape_type=MSO_SHAPE.RECTANGLE)

            # Icon
            badge_sz = Inches(0.4)
            _shape(slide, x + Inches(0.2), y + (card_h - badge_sz) / 2,
                   badge_sz, badge_sz,
                   fill=_dim_color(color, 3), border=None, shape_type=MSO_SHAPE.OVAL)
            _text(slide, x + Inches(0.2), y + (card_h - badge_sz) / 2 - Inches(0.02),
                  badge_sz, badge_sz,
                  ICON_SYMBOLS[i % len(ICON_SYMBOLS)], size=12, color=color,
                  bold=True, align=PP_ALIGN.CENTER)

            parts = item.split(': ', 1) if ': ' in item else item.split(' – ', 1) if ' – ' in item else [item]
            heading = parts[0]
            desc = parts[1] if len(parts) > 1 else ""

            _text(slide, x + Inches(0.75), y + Inches(0.08), card_w - Inches(1.0), Inches(0.3),
                  heading, size=11, color=WHITE, bold=True)
            if desc:
                _text(slide, x + Inches(0.75), y + Inches(0.4), card_w - Inches(1.0), card_h - Inches(0.5),
                      desc, size=9, color=DIM)

    _footer_bar(slide, pres_title)


def _render_summary(prs, slide_data, idx, total, pres_title):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    _set_bg(slide)
    _corner_decoration(slide)
    _slide_header(slide, slide_data.get("title", "Conclusion"), idx, total)

    items = slide_data.get("main_content", [])
    n = len(items)

    cols = 2
    card_w = Inches(5.85)
    card_h = Inches(1.35) if n <= 4 else Inches(1.1)
    gap_x = Inches(0.3)
    gap_y = Inches(0.15)

    for i, item in enumerate(items):
        col = i % cols
        row = i // cols
        x = Inches(0.5) + col * (card_w + gap_x)
        y = Inches(1.85) + row * (card_h + gap_y)
        color = ACCENT_COLORS[i % len(ACCENT_COLORS)]

        _shape(slide, x, y, card_w, card_h, fill=BG_CARD, border=BORDER_CLR)

        # Top accent bar
        _accent_bar(slide, x, y, w=card_w, h=Inches(0.04), color=color)

        # Number
        _text(slide, x + Inches(0.2), y + Inches(0.15), Inches(0.6), Inches(0.5),
              f"{i + 1:02d}", size=22, color=_dim_color(color, 2),
              bold=True, font='Consolas')

        # Icon
        _text(slide, x + Inches(0.75), y + Inches(0.2), Inches(0.3), Inches(0.3),
              ICON_SYMBOLS[i % len(ICON_SYMBOLS)], size=10, color=color, bold=True)

        # Text
        _text(slide, x + Inches(0.2), y + Inches(0.55), card_w - Inches(0.4), card_h - Inches(0.65),
              item, size=11, color=BODY_TEXT)

    # Thank You section
    last_row = (n + 1) // cols
    ty = Inches(1.85) + last_row * (card_h + gap_y) + Inches(0.3)
    ty = max(ty, Inches(5.5))

    if ty < Inches(6.5):
        # Accent bar above thank you
        _accent_bar(slide, Inches(5), ty - Inches(0.15), w=Inches(3.3),
                    h=Inches(0.03), color=PRIMARY)
        _text(slide, Inches(0.5), ty, Inches(12.2), Inches(0.7),
              "Thank You!", size=32, color=WHITE, bold=True, align=PP_ALIGN.CENTER)

    _footer_bar(slide, pres_title)


# ═══════════════════════════════════════════════
#  LAYOUT DISPATCHER
# ═══════════════════════════════════════════════
LAYOUT_RENDERERS = {
    "title_slide": _render_title_slide,
    "title_content": _render_title_content,
    "two_column": _render_two_column,
    "section_header": _render_section_header,
    "comparison": _render_comparison,
    "flowchart": _render_flowchart,
    "diagram_focus": _render_diagram_focus,
    "summary": _render_summary,
}


def generate_pptx(slide_json: dict) -> io.BytesIO:
    """Generate a premium .pptx from structured slide JSON."""
    prs = Presentation()
    prs.slide_width = SLIDE_W
    prs.slide_height = SLIDE_H

    slides = slide_json.get("slides", [])
    total = len(slides)
    pres_title = slide_json.get("title", "")

    for idx, slide_data in enumerate(slides):
        layout = slide_data.get("layout", "title_content")
        renderer = LAYOUT_RENDERERS.get(layout, _render_title_content)
        renderer(prs, slide_data, idx + 1, total, pres_title)

        # Speaker notes
        notes_text = slide_data.get("notes", "")
        if notes_text:
            slide_obj = prs.slides[idx]
            notes_slide = slide_obj.notes_slide
            notes_slide.notes_text_frame.text = notes_text

    buf = io.BytesIO()
    prs.save(buf)
    buf.seek(0)
    return buf
