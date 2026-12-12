#!/usr/bin/env python3
"""python-pptx helpers for white-canvas group-meeting slides.

Conventions (see references/design-system.md):
  * 16:9 canvas, 13.333 x 7.5 in, margins 0.60 in.
  * Title 24 pt at the top, thin rule under it, page number bottom-right. No kicker label,
    no footer text, no right-side tags.
  * Body >= 16 pt, any label >= 14 pt; only the page number (11 pt) is smaller.
  * Exact-point line spacing and a:latin/a:ea/a:cs typefaces on every run.
Shapes drawn as part of a diagram are named "DIAG:*" so verify_pptx.py does not mistake
them for decorative accent bars or tinted cards.
"""
from PIL import Image
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.oxml.ns import qn
from pptx.oxml import parse_xml

# ---------------------------------------------------------------- palette
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
INK = RGBColor(0x0F, 0x17, 0x2A)          # titles, headings, table header fill
BODY = RGBColor(0x33, 0x41, 0x55)         # body text, labels
MUTED = RGBColor(0x64, 0x74, 0x8B)        # page number, "unused/empty" states only
BORDER = RGBColor(0xE2, 0xE8, 0xF0)       # hairlines
PANEL = RGBColor(0xF1, 0xF5, 0xF9)        # light panel used as a balancing mask
EMPTY = RGBColor(0xBF, 0xC5, 0xCE)        # empty grid cell
BLUE = RGBColor(0x1D, 0x4E, 0xD8)         # primary accent
BLUE_DARK = RGBColor(0x1E, 0x3A, 0x8A)    # conclusion line, key words
ORANGE = RGBColor(0xC2, 0x41, 0x0C)       # key numbers, where the problem is
RED = RGBColor(0xDC, 0x26, 0x26)          # dashed marks on paper figures
# entity colours: (dark, light). Keep one entity = one colour across the whole deck.
ENT_GREEN = (RGBColor(0x54, 0x82, 0x35), RGBColor(0xDD, 0xEB, 0xD3))
ENT_BLUE = (RGBColor(0x2F, 0x55, 0x97), RGBColor(0xD7, 0xE1, 0xF3))
ENT_ORANGE = (RGBColor(0xC5, 0x5A, 0x11), RGBColor(0xF9, 0xDF, 0xCD))
HW_YELLOW = (RGBColor(0xF2, 0xC9, 0x4C), RGBColor(0xA1, 0x7A, 0x00))   # (fill, edge)
HW_GREEN = (RGBColor(0x7C, 0xC6, 0x5A), RGBColor(0x3E, 0x7D, 0x2A))    # (fill, edge)

# ---------------------------------------------------------------- type scale (pt)
TITLE_PT = 24
HEAD_PT = 18        # block heading
LEAD_PT = 18        # top lead sentence
BODY_PT = 16        # body text, table text
LABEL_PT = 14       # smallest allowed label inside diagrams
NUM_PT = 32         # key number
CONCL_PT = 18       # bottom conclusion line
PAGE_PT = 11        # page number (the only text under 14 pt)

SLIDE_W, SLIDE_H = 13.333, 7.5
X0, X1 = 0.60, 12.73                 # content left / right
CONTENT_TOP = 1.30
CONTENT_BOTTOM = 6.20                # when a conclusion line is used
CONTENT_BOTTOM_FREE = 6.90           # when there is no conclusion line

DEFAULT_FONT = "Microsoft YaHei"
_A_NS = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'


# ---------------------------------------------------------------- low level text
def _set_typefaces(run, font_name):
    """Write a:latin + a:ea + a:cs so CJK glyphs also use font_name (python-pptx only writes a:latin)."""
    run.font.name = font_name
    rPr = run.font._rPr
    for tag in ("a:ea", "a:cs"):
        old = rPr.find(qn(tag))
        if old is not None:
            rPr.remove(old)
    latin = rPr.find(qn("a:latin"))
    ea = parse_xml(f'<a:ea {_A_NS} typeface="{font_name}"/>')
    cs = parse_xml(f'<a:cs {_A_NS} typeface="{font_name}"/>')
    latin.addnext(ea)
    ea.addnext(cs)


def style_run(run, text, size, bold, color, font_name=DEFAULT_FONT, extra=None):
    """extra (optional dict): italic=True, baseline="sub"|"super", font="Consolas"."""
    extra = extra or {}
    run.text = text
    run.font.size = Pt(size)
    run.font.bold = bold
    run.font.color.rgb = color
    if extra.get("italic"):
        run.font.italic = True
    if extra.get("baseline") == "sub":
        run.font._rPr.set("baseline", "-25000")
    elif extra.get("baseline") == "super":
        run.font._rPr.set("baseline", "30000")
    _set_typefaces(run, extra.get("font", font_name))


_style_run = style_run


def _exact_spacing(mult, sizes):
    """Exact-point line spacing (mult x largest run size). Multiple-based spacing renders
    differently in PowerPoint (YaHei) vs. the Linux preview font, so always use exact points."""
    biggest = max(sizes) if sizes else BODY_PT
    return Pt(round(mult * biggest, 1))


def apply_east_asian_font(prs, font_name=DEFAULT_FONT):
    """Post-process a deck built with raw python-pptx calls: add a:ea/a:cs to every run."""
    for slide in prs.slides:
        for rPr in slide._element.iter(qn("a:rPr")):
            if rPr.find(qn("a:ea")) is not None:
                continue
            ea = parse_xml(f'<a:ea {_A_NS} typeface="{font_name}"/>')
            cs = parse_xml(f'<a:cs {_A_NS} typeface="{font_name}"/>')
            latin = rPr.find(qn("a:latin"))
            if latin is not None:
                latin.addnext(ea)
                ea.addnext(cs)
            else:
                rPr.append(ea)
                rPr.append(cs)


# ---------------------------------------------------------------- deck / slide
def new_deck():
    """Return (prs, blank_layout)."""
    prs = Presentation()
    prs.slide_width = Inches(SLIDE_W)
    prs.slide_height = Inches(SLIDE_H)
    return prs, prs.slide_layouts[6]


def set_slide_bg(slide, color=WHITE):
    fill = slide.background.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_page_frame(slide, title, page_label):
    """Title (24 pt, single line) + thin rule + page number bottom-right.

    page_label: "7 / 22" for body slides, "备用 2" for backup slides, "" for none.
    No kicker label, no footer text, no right-side tag.
    """
    set_slide_bg(slide, WHITE)
    tb = add_textbox(slide, X0, 0.40, X1 - X0, 0.60, [(title, TITLE_PT, True, INK)],
                     anchor=MSO_ANCHOR.BOTTOM, margin=(0, 0, 0, 0))
    tb.name = "TITLE"
    rule = add_line(slide, X0, 1.08, X1, 1.08, color=BORDER, width_pt=0.75)
    rule.name = "TITLE_RULE"
    if page_label:
        pn = add_textbox(slide, 10.73, 7.02, 2.0, 0.30, [(page_label, PAGE_PT, False, MUTED)],
                         align=PP_ALIGN.RIGHT, margin=(0, 0, 0, 0))
        pn.name = "PAGE_NUM"
    return tb


def new_slide(prs, layout, title, page_label):
    slide = prs.slides.add_slide(layout)
    add_page_frame(slide, title, page_label)
    return slide


def add_conclusion(slide, text, *, y=6.30, color=BLUE_DARK):
    """Bottom conclusion line: hairline + one bold sentence, centred.
    Write it as 'stage + mechanism + consequence' (references/narrative-guide.md section 8)."""
    rule = add_line(slide, X0, y, X1, y, color=BORDER, width_pt=0.75)
    rule.name = "CONCLUSION_RULE"
    tb = add_textbox(slide, X0, y + 0.10, X1 - X0, 0.50, [(text, CONCL_PT, True, color)],
                     align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    tb.name = "CONCLUSION"
    return tb


def add_notes(slide, text):
    slide.notes_slide.notes_text_frame.text = text.strip()


# ---------------------------------------------------------------- shapes
def add_rect(slide, x, y, w, h, *, fill=None, line=None, line_pt=0.75, rounded=False, dashed=False,
             diagram=False, name=None):
    """Rectangle. Set diagram=True for boxes that are part of a figure (matrix, chip, bar)."""
    shape_type = MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE
    sh = slide.shapes.add_shape(shape_type, Inches(x), Inches(y), Inches(w), Inches(h))
    if rounded:
        sh.adjustments[0] = 0.06
    if fill is not None:
        sh.fill.solid()
        sh.fill.fore_color.rgb = fill
    else:
        sh.fill.background()
    if line is not None:
        sh.line.color.rgb = line
        sh.line.width = Pt(line_pt)
        if dashed:
            ln = sh._element.spPr.find(qn("a:ln"))
            if ln is not None:
                ln.append(parse_xml(f'<a:prstDash {_A_NS} val="dash"/>'))
    else:
        sh.line.fill.background()
    sh.shadow.inherit = False
    if name:
        sh.name = name
    elif diagram:
        sh.name = f"DIAG:rect{sh.shape_id}"
    return sh


def add_panel(slide, x, y, w, h):
    """Light grey panel (#F1F5F9) used as a balancing mask behind a text column.
    At most 2 per slide, no accent bar, no shadow."""
    return add_rect(slide, x, y, w, h, fill=PANEL, name=f"PANEL:{x:.2f},{y:.2f}")


def add_line(slide, x1, y1, x2, y2, color=BORDER, width_pt=0.75, *, dashed=False):
    sh = slide.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
    sh.line.color.rgb = color
    sh.line.width = Pt(width_pt)
    if dashed:
        sh._element.spPr.find(qn("a:ln")).append(parse_xml(f'<a:prstDash {_A_NS} val="dash"/>'))
    sh.shadow.inherit = False
    return sh


def add_arrow(slide, x1, y1, x2, y2, color=MUTED, width_pt=1.5, *, head="end", dashed=False):
    """Straight connector with triangle arrowhead(s); head in {"end", "start", "both", None}."""
    sh = add_line(slide, x1, y1, x2, y2, color=color, width_pt=width_pt, dashed=dashed)
    ln = sh._element.spPr.find(qn("a:ln"))
    if head in ("start", "both"):
        ln.append(parse_xml(f'<a:headEnd {_A_NS} type="triangle" w="med" len="med"/>'))
    if head in ("end", "both"):
        ln.append(parse_xml(f'<a:tailEnd {_A_NS} type="triangle" w="med" len="med"/>'))
    return sh


def add_grid(slide, x, y, rows, cols, cell_w, cell_h=None, *, fill_of=None, gap=0.0,
             line=WHITE, line_pt=1.0, dashed_of=None):
    """Grid of cells: matrices drawn as rows x columns, a row of slots, a token sequence.

    fill_of(r, c) -> RGBColor or None (None = EMPTY grey). dashed_of(r, c) -> True draws the cell
    as an empty dashed outline (e.g. "computed but discarded"). Returns (x, y, w, h) of the grid.
    """
    cell_h = cell_w if cell_h is None else cell_h
    for r in range(rows):
        for c in range(cols):
            cx = x + c * (cell_w + gap)
            cy = y + r * (cell_h + gap)
            if dashed_of and dashed_of(r, c):
                add_rect(slide, cx, cy, cell_w, cell_h, fill=None, line=MUTED, line_pt=1.0,
                         dashed=True, diagram=True)
                continue
            col = fill_of(r, c) if fill_of else None
            add_rect(slide, cx, cy, cell_w, cell_h, fill=col if col is not None else EMPTY,
                     line=line, line_pt=line_pt, diagram=True)
    return x, y, cols * cell_w + (cols - 1) * gap, rows * cell_h + (rows - 1) * gap


def add_mark(slide, pic_box, fx0, fy0, fx1, fy1, *, color=RED, width_pt=2.0, dashed=True, pad=0.0):
    """Dashed box on a placed picture. pic_box = (px, py, w, h) returned by add_picture_fit;
    fx/fy are fractions (0..1) of the picture's width/height. Check the render afterwards."""
    px, py, w, h = pic_box
    return add_rect(slide, px + fx0 * w - pad, py + fy0 * h - pad, (fx1 - fx0) * w + 2 * pad,
                    (fy1 - fy0) * h + 2 * pad, fill=None, line=color, line_pt=width_pt, dashed=dashed,
                    name=f"MARK:{fx0:.2f},{fy0:.2f}")


# ---------------------------------------------------------------- text
def add_textbox(slide, x, y, w, h, lines, *, align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP,
                margin=(0.03, 0.02, 0.03, 0.02), font_name=DEFAULT_FONT, line_spacing=1.25):
    """lines: list of (text, size, bold, color[, extra]) or dicts
    {"runs": [(text, size, bold, color[, extra]), ...], "align", "space_after", "space_before", "line_spacing"}.
    Keep sizes >= BODY_PT for body text and >= LABEL_PT for labels."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = Inches(margin[0])
    tf.margin_top = Inches(margin[1])
    tf.margin_right = Inches(margin[2])
    tf.margin_bottom = Inches(margin[3])

    for i, item in enumerate(lines):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        if isinstance(item, dict):
            p.alignment = item.get("align", align)
            if "space_after" in item:
                p.space_after = Pt(item["space_after"])
            if "space_before" in item:
                p.space_before = Pt(item["space_before"])
            runs = item["runs"]
            ls = item.get("line_spacing", line_spacing)
            p.line_spacing = _exact_spacing(ls, [r[1] for r in runs])
            for run in runs:
                rtxt, rsz, rbold, rcol = run[:4]
                _style_run(p.add_run(), rtxt, rsz, rbold, rcol, font_name, run[4] if len(run) > 4 else None)
        else:
            txt, sz, bold, col = item[:4]
            p.alignment = align
            p.line_spacing = _exact_spacing(line_spacing, [sz])
            _style_run(p.add_run(), txt, sz, bold, col, font_name, item[4] if len(item) > 4 else None)
    return tb


def add_label(slide, x, y, w, h, text, *, size=LABEL_PT, bold=False, color=BODY,
              align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE):
    """Single label for diagrams (>= 14 pt)."""
    return add_textbox(slide, x, y, w, h, [(text, size, bold, color)], align=align, anchor=anchor,
                       margin=(0, 0, 0, 0))


def add_points(slide, x, y, w, h, items, *, head_size=HEAD_PT, body_size=BODY_PT, gap_pt=14,
               head_color=INK, body_color=BODY, anchor=MSO_ANCHOR.TOP):
    """Feature/point blocks: items = [(heading, [line, ...]), ...].
    Each block is a short bold heading plus 1-2 short lines, never a full reading script.
    anchor=MSO_ANCHOR.MIDDLE centres the blocks vertically in the box (e.g. on a panel)."""
    paras = []
    for i, (head, body_lines) in enumerate(items):
        paras.append({"runs": [(head, head_size, True, head_color)], "space_before": 0 if i == 0 else gap_pt,
                      "space_after": 4})
        for ln in body_lines:
            paras.append({"runs": [(ln, body_size, False, body_color)]})
    return add_textbox(slide, x, y, w, h, paras, margin=(0, 0, 0, 0), anchor=anchor)


def add_text_section(slide, x, y, w, h, lines, *, top_rule=None, top_rule_pt=1.0, rule_width=None):
    """Borderless content block on white, with an optional short rule on top."""
    top_pad = 0.0
    if top_rule is not None:
        rw = rule_width if rule_width is not None else w
        add_line(slide, x, y, x + rw, y, color=top_rule, width_pt=top_rule_pt)
        top_pad = 0.12
    return add_textbox(slide, x, y + top_pad, w, max(0.2, h - top_pad), lines, margin=(0, 0, 0, 0))


def text_width_in(text, size_pt):
    """Rough rendered width in inches: CJK / full-width = 1 em, other characters = 0.55 em.
    Use it to size custom label boxes so they neither wrap nor run into neighbours."""
    em = sum(1.0 if ("\u2e80" <= ch <= "\u9fff" or "\uff00" <= ch <= "\uffef") else 0.55 for ch in text)
    return em * size_pt / 72.0


_text_width_in = text_width_in


def add_legend(slide, x, y, items, *, size=LABEL_PT, swatch=0.26, gap=0.40, direction="row", row_gap=0.12,
               color=BODY):
    """Native legend, e.g. to replace an English legend cropped off a paper figure.

    items: [(label, style), ...] where style is
      RGBColor             filled square in that colour
      None                 empty dashed square ("discarded / idle")
      ("line", RGBColor)   short solid line;  ("dash", RGBColor) short dashed line
      ("image", path)      a small picture, e.g. a hatched swatch cut from the paper's own legend
    direction "row" lays items left to right, "column" top to bottom. Returns (x, y, w, h)."""
    cx, cy, max_x = x, y, x
    line_h = max(swatch, size / 72.0 * 1.3)
    for label, style in items:
        sy = cy + (line_h - swatch) / 2
        if isinstance(style, tuple) and style[0] in ("line", "dash"):
            add_line(slide, cx, cy + line_h / 2, cx + swatch * 1.6, cy + line_h / 2, color=style[1], width_pt=2.0,
                     dashed=style[0] == "dash")
            sw = swatch * 1.6
        elif isinstance(style, tuple) and style[0] == "image":
            pic = slide.shapes.add_picture(style[1], Inches(cx), Inches(sy), width=Inches(swatch),
                                           height=Inches(swatch))
            pic.name = f"DIAG:swatch{pic.shape_id}"
            sw = swatch
        elif style is None:
            add_rect(slide, cx, sy, swatch, swatch, fill=None, line=MUTED, line_pt=1.0, dashed=True, diagram=True)
            sw = swatch
        else:
            add_rect(slide, cx, sy, swatch, swatch, fill=style, diagram=True)
            sw = swatch
        tw = _text_width_in(label, size) + 0.1
        add_textbox(slide, cx + sw + 0.10, cy, tw + 0.05, line_h, [(label, size, False, color)],
                    anchor=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
        item_w = sw + 0.10 + tw
        max_x = max(max_x, cx + item_w)
        if direction == "row":
            cx += item_w + gap
        else:
            cy += line_h + row_gap
    h = (line_h if direction == "row" else cy - y - row_gap)
    return x, y, max_x - x, h


# ---------------------------------------------------------------- pictures
def add_picture_fit(slide, img_path, x, y, max_w, max_h, *, center_x=True, center_y=True, border_color=None):
    """Place an image inside a box keeping aspect ratio. Returns (picture, (px, py, w, h))."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    aspect = iw / ih
    if max_w / max_h > aspect:
        h = max_h
        w = h * aspect
    else:
        w = max_w
        h = w / aspect
    px = x + (max_w - w) / 2 if center_x else x
    py = y + (max_h - h) / 2 if center_y else y
    if border_color is not None:
        add_rect(slide, px - 0.04, py - 0.04, w + 0.08, h + 0.08, fill=WHITE, line=border_color, line_pt=0.75,
                 diagram=True)
    pic = slide.shapes.add_picture(img_path, Inches(px), Inches(py), width=Inches(w), height=Inches(h))
    return pic, (px, py, w, h)


# ---------------------------------------------------------------- tables
def style_cell(cell, text, *, size=BODY_PT, bold=False, color=BODY, fill=None,
               align=PP_ALIGN.LEFT, border_bottom="E2E8F0", border_top=None,
               pad=(0.08, 0.05, 0.08, 0.05), font_name=DEFAULT_FONT):
    cell.vertical_anchor = MSO_ANCHOR.MIDDLE
    cell.margin_left = Inches(pad[0])
    cell.margin_top = Inches(pad[1])
    cell.margin_right = Inches(pad[2])
    cell.margin_bottom = Inches(pad[3])
    if fill is not None:
        cell.fill.solid()
        cell.fill.fore_color.rgb = fill
    else:
        cell.fill.background()

    tf = cell.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.alignment = align
    p.line_spacing = _exact_spacing(1.2, [size])
    if isinstance(text, list):
        # [(text, bold, color[, extra]), ...]
        for run in text:
            rtxt, rbold, rcol = run[:3]
            _style_run(p.add_run(), rtxt, size, rbold, rcol, font_name, run[3] if len(run) > 3 else None)
    else:
        _style_run(p.add_run(), text, size, bold, color, font_name)

    tcPr = cell._tc.get_or_add_tcPr()
    for tag in ("a:lnL", "a:lnR", "a:lnT", "a:lnB"):
        old = tcPr.find(qn(tag))
        if old is not None:
            tcPr.remove(old)
    for tag in ("a:lnL", "a:lnR"):
        tcPr.append(parse_xml(f'<{tag} {_A_NS}><a:noFill/></{tag}>'))
    if border_top:
        tcPr.append(parse_xml(f'<a:lnT {_A_NS} w="12700"><a:solidFill><a:srgbClr val="{border_top}"/></a:solidFill></a:lnT>'))
    else:
        tcPr.append(parse_xml(f'<a:lnT {_A_NS}><a:noFill/></a:lnT>'))
    if border_bottom:
        tcPr.append(parse_xml(f'<a:lnB {_A_NS} w="9525"><a:solidFill><a:srgbClr val="{border_bottom}"/></a:solidFill></a:lnB>'))
    else:
        tcPr.append(parse_xml(f'<a:lnB {_A_NS}><a:noFill/></a:lnB>'))


def add_table(slide, x, y, col_widths, rows, *, row_h=0.55, header_h=None, size=BODY_PT, header=True,
              aligns=None, highlight_rows=(), highlight_fill=RGBColor(0xFF, 0xF7, 0xED)):
    """Native three-line style table. rows[0] is the header when header=True (dark fill, white bold).
    row_h: body row height; header_h: header row height (defaults to row_h; a one-line header
    usually looks better at about 0.45 in when body rows are tall). aligns: PP_ALIGN per column.
    Returns the table shape."""
    n_rows, n_cols = len(rows), len(col_widths)
    hh = header_h if (header and header_h) else row_h
    shape = slide.shapes.add_table(n_rows, n_cols, Inches(x), Inches(y), Inches(sum(col_widths)),
                                   Inches(row_h * (n_rows - 1) + hh))
    tbl = shape.table
    tblPr = tbl._tbl.tblPr
    for attr in ("bandRow", "firstRow"):
        tblPr.set(attr, "0")
    style_id = tblPr.find(qn("a:tableStyleId"))
    if style_id is not None:
        style_id.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"   # "No Style, Table Grid"
    for ci, cw in enumerate(col_widths):
        tbl.columns[ci].width = Inches(cw)
    for ri, row in enumerate(rows):
        tbl.rows[ri].height = Inches(hh if (header and ri == 0) else row_h)
        for ci in range(n_cols):
            al = aligns[ci] if aligns else PP_ALIGN.LEFT
            text = row[ci] if ci < len(row) else ""
            if header and ri == 0:
                style_cell(tbl.cell(ri, ci), text, size=size, bold=True, color=WHITE, fill=INK, align=al,
                           border_bottom=None)
            else:
                style_cell(tbl.cell(ri, ci), text, size=size, align=al,
                           fill=highlight_fill if ri in highlight_rows else None)
    return shape


# ---------------------------------------------------------------- cover
def add_cover(prs, layout, *, title, subtitle="", venue="", authors="", affiliation="", byline=""):
    """Centred cover: full paper title at a normal size, Chinese translation, venue, authors,
    affiliation, a rule, presenter and date. No picture, no arXiv id."""
    slide = prs.slides.add_slide(layout)
    set_slide_bg(slide, WHITE)
    lines = [{"runs": [(title, 32, True, INK)], "align": PP_ALIGN.CENTER, "line_spacing": 1.2}]
    if subtitle:
        lines.append({"runs": [(subtitle, 18, False, BODY)], "align": PP_ALIGN.CENTER, "space_before": 18})
    if venue:
        lines.append({"runs": [(venue, 20, True, INK)], "align": PP_ALIGN.CENTER, "space_before": 30})
    if authors:
        lines.append({"runs": [(authors, 16, False, BODY)], "align": PP_ALIGN.CENTER, "space_before": 8})
    if affiliation:
        lines.append({"runs": [(affiliation, 16, False, BODY)], "align": PP_ALIGN.CENTER, "space_before": 4})
    tb = add_textbox(slide, 1.2, 1.0, SLIDE_W - 2.4, 4.6, lines, anchor=MSO_ANCHOR.MIDDLE, margin=(0, 0, 0, 0))
    tb.name = "COVER"
    if byline:
        add_line(slide, SLIDE_W / 2 - 2.5, 5.85, SLIDE_W / 2 + 2.5, 5.85, color=BORDER, width_pt=1.0)
        add_textbox(slide, 1.2, 6.0, SLIDE_W - 2.4, 0.5, [(byline, 16, False, BODY)], align=PP_ALIGN.CENTER,
                    margin=(0, 0, 0, 0))
    return slide


# ---------------------------------------------------------------- export
def count_zi(text):
    """Spoken length in 字: each CJK character counts 1, each Latin word or number counts 1."""
    import re
    cjk = len(re.findall(r"[\u4e00-\u9fff]", text))
    words = len(re.findall(r"[A-Za-z0-9][A-Za-z0-9.\-+/%×]*", text))
    return cjk + words


def _page_label(slide):
    for sh in slide.shapes:
        if sh.name == "PAGE_NUM" and sh.has_text_frame:
            return sh.text_frame.text.strip()
    return ""


_MINUTES_HEAD = r"^\s*（约\s*[0-9.]+\s*(分钟|秒)）\s*"


def _split_minutes_head(notes):
    """Return notes without the leading '（约 X 分钟）' header."""
    import re
    return re.sub(_MINUTES_HEAD, "", notes.strip(), count=1)


def spoken_minutes(notes, chars_per_minute=220, min_minutes=0.5):
    """Minutes of the spoken part (text before '（备查'), header excluded, rounded to 0.1.
    sync_minutes and export_script both use this, so the notes and the script agree."""
    body = _split_minutes_head(notes)
    return max(min_minutes, round(count_zi(body.split("（备查")[0]) / chars_per_minute, 1))


def sync_minutes(prs, chars_per_minute=220, min_minutes=0.5):
    """Make the leading '（约 X 分钟）' of every non-backup slide's notes match the spoken length.
    Adds the header when it is missing. Call it before prs.save() and export_script()."""
    for slide in prs.slides:
        if _page_label(slide).startswith("备用"):
            continue
        tf = slide.notes_slide.notes_text_frame
        body = _split_minutes_head(tf.text)
        mins = spoken_minutes(body, chars_per_minute, min_minutes)
        tf.text = f"（约 {mins:g} 分钟）\n{body}"


def export_script(prs, md_path, chars_per_minute=220, min_minutes=0.5):
    """Write all speaker notes to a Markdown script (page, title, estimated minutes, notes).
    Name it after the deck: <短名>_组会汇报_v1.pptx -> <短名>_组会汇报_v1_讲稿.md.
    Minutes come from spoken_minutes(), the same count sync_minutes() writes into the notes;
    the notes' own '（约 X 分钟）' line is not repeated in the script."""
    out, total = [], 0.0
    for i, slide in enumerate(prs.slides, 1):
        title, page = "", _page_label(slide)
        for sh in slide.shapes:
            if sh.name == "TITLE" and sh.has_text_frame:
                title = sh.text_frame.text.strip()
        if i == 1 and not title:
            title = "封面"
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        body = _split_minutes_head(notes)
        mins = spoken_minutes(body, chars_per_minute, min_minutes)
        if not page.startswith("备用"):
            total += mins
        out.append(f"## {i}. {title}  （{page or i}，约 {mins:g} 分钟）\n\n{body}\n")
    head = (f"# 讲稿\n\n正文口播合计约 {total:.1f} 分钟（按每分钟 {chars_per_minute} 字估算，"
            f"不含备用页）。\n\n")
    with open(md_path, "w", encoding="utf-8") as f:
        f.write(head + "\n".join(out))
    return total
