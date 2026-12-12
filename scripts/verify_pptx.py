#!/usr/bin/env python3
"""Render every slide of a .pptx to PNG (Playwright Chromium) and lint it for group-meeting talks.

Usage:
  python3 verify_pptx.py deck.pptx ./deck_预览 [--system SysName[,Component,...] --problem-pages 3-11] [--only 7,9] [--no-render]

BLOCKING (must be 0 before delivery)
  OOXML     duplicate ZIP entries, missing parts, broken slide rels
  OVERFLOW  text taller than its box (> 8 px)
  FONT      any run under 14 pt (the page number is the only exception)
  TITLE     > 16 chars wide, "X：Y" two-part, "问题 N" prefix, question, colloquial words, TL;DR page
  HEADER    kicker label above the title, or a tag inside the title bar
  FOOTER    footer text other than the page number
  NOTES     slide without speaker notes
  SYSNAME   the proposed system's name, or a component's name, inside the problem pages
            (needs --system A,B,C and --problem-pages)
  COLLIDE   two text blocks overlap on the rendered slide
  BOUNDS    text or a shape runs off the slide, or text crosses the 0.60 in side margins
WARN (fix, or say in the delivery note why it stays)
  CROSS     a line or arrow runs through text; text straddles the edge of a box, panel, mark or picture;
            a figure or text block crosses a vertical column divider
  ORPHAN    the last line of a wrapped paragraph holds only 1-2 characters
  PHRASE    "A = B" wording, questions, forward references, "论文 Fig N" captions, colloquial words,
            curly year quote (ASPLOS’27), AI clichés, trailing ellipsis
  UNIT      decimal numbers without a unit
  SPACE     large empty area at the bottom of the content region
  VISUAL    thick accent bars, more than 2 tinted panels on a slide
  NOTESLEN  spoken part of the notes outside 60-650 字 on a body slide (aim for 150-450; longer means split the slide)
CHECK (read each one and confirm by hand)
  BACKREF   spoken part of the notes says "前面说过 / 上一页 / 第 N 页": make sure it really was said
            (the "（备查：…）" part is not checked)

--problem-pages and --only take slide positions in the file (1 = first slide), not printed page labels.
--only renders and lints just those slides (use it while building, one slide at a time).
The layout checks (COLLIDE, BOUNDS, CROSS, ORPHAN) run on the HTML re-render, so they need rendering.
Preview files are named after the printed page label: p07_<title>.png, 备用1_<title>.png.
Shapes named "DIAG:*" / "PANEL:*" / "MARK:*" (see pptx_helpers.py) are treated as diagram parts.
"""
import argparse
import base64
import html
import os
import posixpath
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter

from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.oxml.ns import qn

EMU_PER_IN = 914400
EMU_PER_PX = EMU_PER_IN / 96.0
MIN_PT = 14.0
TITLE_MAX_W = 16.0       # display width: CJK char = 1, other char = 0.5
TITLE_WARN_W = 14.5
SPACE_MIN_BOTTOM = 5.9        # in; content should reach this low when there is no conclusion line
SPACE_MIN_BOTTOM_CONCL = 5.4  # in; with a conclusion line at y = 6.30
MARGIN_TOL_IN = 0.12          # text may not cross the 0.60 in side margins by more than this

AI_CLICHE = [r"！", r"杀手", r"死穴", r"悬崖", r"暗藏", r"怎么打", r"定锚", r"抢占先机", r"赋能", r"抓手",
             r"可复用积木", r"精准卡位", r"敬请批评指正", r"感谢(各位)?(观看|聆听)"]
COLLOQUIAL = r"一刀切|白算|干活|几乎不涨|硬刚|卡脖子|拼一下|搬权重|搬一遍"
TITLE_RULES = [
    (r"先说结论|TL;?DR|一句话总结|导读", "opening conclusion / TL;DR page: start with background"),
    (r"[：:]", "two-part 'X：Y' title: state one fact in one phrase"),
    (r"^\s*(问题|方案|挑战|障碍|部分|贡献|机制)\s*[0-9一二三四五六七八九十]+", "numbering prefix ('问题 N'): drop it"),
    (r"[？?]", "question title: use a statement"),
    (COLLOQUIAL, "colloquial wording in title"),
    (r"负责.{1,14}[，,；;].{0,14}负责", "slogan-style parallelism"),
]
PHRASE_RULES = [
    (r"[一-鿿]\s*=\s*\S|\S\s*=\s*[一-鿿]", "'A = B' formula wording: say it in words or let the figure show it"),
    (r"[？?]", "question on the slide: use a statement (questions belong in the spoken script)"),
    (r"后面会|后面再|稍后|下一页|上一页|如前所述|前面提到|这一点后面", "forward/back reference on the slide: move to the spoken script"),
    (r"论文\s*(Fig|图|Table|表)\s*\d|Fig\.?\s*\d+\s*[:：]|出处|来源[:：]|Source[:：]", "figure-number / source caption: write one plain line, put the source in notes"),
    (COLLOQUIAL, "colloquial wording"),
    (r"[A-Za-z]\s?[’‘]\s?\d{2}\b", "curly quote in a venue year: use ASPLOS'27"),
] + [(p, "AI cliché") for p in AI_CLICHE]
BACKREF = r"前面(说|讲|提|介绍)(过|到)|上一页(说|讲|提|里)|之前(说|讲|提)(过|到)|第\s*\d+\s*页"
UNIT_CJK = "秒毫微纳倍个行列层次分钟小时天年月日字页核位元步项条种块张篇台万亿千百度"
PAGE_RE = re.compile(r"^\s*(\d+\s*/\s*\d+|备用\s*\d+|\d+)\s*$")


LAYOUT_JS = r"""
() => {
  const IN = 96, out = {};
  const area = (a, b) => [Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0), Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0)];
  const bb = el => { const r = el.getBoundingClientRect(); return {x0: r.left, y0: r.top, x1: r.right, y1: r.bottom}; };
  const tboxes = Array.from(document.querySelectorAll('.tbox'));
  out.over = tboxes.map(el => ({sid: el.dataset.sid, ch: el.clientHeight, sh: el.scrollHeight, txt: el.innerText.slice(0, 30)}));

  // content bottom, for SPACE
  let bottom = 0;
  const skip = new Set(['TITLE', 'TITLE_RULE', 'PAGE_NUM', 'CONCLUSION', 'CONCLUSION_RULE']);
  for (const el of document.querySelectorAll('.el')) {
    if (skip.has(el.dataset.role)) continue;
    if (el.getBoundingClientRect().top >= 6.9 * IN) continue;   // footer band
    let b;
    if (el.classList.contains('tbox')) { b = 0; for (const c of el.children) b = Math.max(b, c.getBoundingClientRect().bottom); }
    else b = el.getBoundingClientRect().bottom;
    if (b > bottom) bottom = b;
  }
  out.bottom = bottom;

  // line structure of one paragraph div -> orphan check
  out.orphan = [];
  const checkOrphan = (para, sid) => {
    const rg = document.createRange(); rg.selectNodeContents(para);
    const rs = Array.from(rg.getClientRects()).filter(q => q.width > 0.5 && q.height > 0.5);
    const fs = Math.max(0, ...Array.from(para.querySelectorAll('span')).map(s => parseFloat(s.style.fontSize) || 0));
    const lines = [];
    rs.forEach(q => {
      const L = lines.find(l => Math.min(l.y1, q.bottom) - Math.max(l.y0, q.top) > 0.5 * Math.min(l.y1 - l.y0, q.height));
      if (L) { L.x0 = Math.min(L.x0, q.left); L.x1 = Math.max(L.x1, q.right); L.y0 = Math.min(L.y0, q.top); L.y1 = Math.max(L.y1, q.bottom); }
      else lines.push({x0: q.left, x1: q.right, y0: q.top, y1: q.bottom});
    });
    lines.sort((a, b) => a.y0 - b.y0);
    if (lines.length >= 2 && !para.querySelector('br')) {
      const last = lines[lines.length - 1];
      if (last.x1 - last.x0 <= 2.3 * fs) out.orphan.push({sid, txt: para.innerText.slice(-14)});
    }
    return rs;
  };

  // text fragments per text box
  const texts = [];
  tboxes.forEach(el => {
    const rects = [];
    for (const para of el.children) {
      const rs = el.dataset.role === 'PAGE_NUM' ? [] : checkOrphan(para, el.dataset.sid);
      const rg = document.createRange(); rg.selectNodeContents(para);
      Array.from(rg.getClientRects()).filter(q => q.width > 0.5 && q.height > 0.5)
        .forEach(q => rects.push({x0: q.left, y0: q.top, x1: q.right, y1: q.bottom}));
    }
    if (rects.length) texts.push({sid: el.dataset.sid, role: el.dataset.role, txt: el.innerText.replace(/\s+/g, ' ').slice(0, 26), rects});
  });
  document.querySelectorAll('table.el td > div').forEach(para => checkOrphan(para, 'table'));

  // boxes: visible shapes, panels, marks, pictures, tables
  const boxes = [];
  document.querySelectorAll('.el').forEach(el => {
    if (el.tagName.toLowerCase() === 'line') return;
    const role = el.dataset.role || '';
    let kind = null;
    const tag = el.tagName.toLowerCase();
    if (tag === 'img') kind = 'picture';
    else if (tag === 'table') kind = 'table';
    else {
      const cs = getComputedStyle(el);
      const bg = cs.backgroundColor;
      const hasBg = bg && bg !== 'rgba(0, 0, 0, 0)' && bg !== 'transparent' && bg !== 'rgb(255, 255, 255)';
      const hasBorder = (parseFloat(cs.borderTopWidth) || 0) > 0 && cs.borderTopStyle !== 'none';
      if (hasBg || hasBorder) kind = role === 'PANEL' ? 'panel' : role === 'MARK' ? 'mark' : 'box';
    }
    if (kind) boxes.push(Object.assign({sid: el.dataset.sid || '', kind, isText: el.classList.contains('tbox')}, bb(el)));
  });

  // lines (connectors / arrows / dividers), excluding the title and conclusion rules
  const lines = Array.from(document.querySelectorAll('line.el'))
    .filter(l => !['TITLE_RULE', 'CONCLUSION_RULE'].includes(l.dataset.role))
    .map(l => {
      const c = (l.getAttribute('stroke') || '#000000').replace('#', '');
      const light = c.length === 6 && [0, 2, 4].every(k => parseInt(c.substr(k, 2), 16) >= 0xC8);
      return {x1: +l.getAttribute('x1'), y1: +l.getAttribute('y1'), x2: +l.getAttribute('x2'), y2: +l.getAttribute('y2'), light};
    });
  const segHits = (s, r) => {          // Liang-Barsky: does segment s pass through rect r?
    let t0 = 0, t1 = 1; const dx = s.x2 - s.x1, dy = s.y2 - s.y1;
    const P = [-dx, dx, -dy, dy], Q = [s.x1 - r.x0, r.x1 - s.x1, s.y1 - r.y0, r.y1 - s.y1];
    for (let k = 0; k < 4; k++) {
      if (P[k] === 0) { if (Q[k] < 0) return false; continue; }
      const t = Q[k] / P[k];
      if (P[k] < 0) { if (t > t1) return false; if (t > t0) t0 = t; } else { if (t < t0) return false; if (t < t1) t1 = t; }
    }
    return t1 - t0 > 1e-6;
  };

  // COLLIDE: text on text, text on a table
  out.collide = [];
  for (let a = 0; a < texts.length; a++) for (let b = a + 1; b < texts.length; b++) {
    const hit = texts[a].rects.some(p => texts[b].rects.some(q => { const [ix, iy] = area(p, q); return ix >= 3 && iy >= 3; }));
    if (hit) out.collide.push([texts[a].txt, texts[b].txt]);
  }
  for (const t of texts) for (const b of boxes) if (b.kind === 'table') {
    if (t.rects.some(p => { const [ix, iy] = area(p, b); return ix >= 3 && iy >= 3; })) out.collide.push([t.txt, '(table)']);
  }

  // CROSS: a line through text; text straddling a box edge
  out.crossLine = []; out.straddle = [];
  for (const t of texts) {
    if (lines.some(s => t.rects.some(p => segHits(s, {x0: p.x0 + 2, y0: p.y0 + 2, x1: p.x1 - 2, y1: p.y1 - 2}))))
      out.crossLine.push(t.txt);
    const seen = new Set();
    for (const b of boxes) {
      if (b.kind === 'table' || (b.isText && b.sid === t.sid)) continue;
      const tol = b.kind === 'picture' ? 8 : 4;
      for (const p of t.rects) {
        const [ix, iy] = area(p, b);
        if (ix < tol || iy < tol) continue;
        const inside = p.x0 >= b.x0 - 2 && p.x1 <= b.x1 + 2 && p.y0 >= b.y0 - 2 && p.y1 <= b.y1 + 2;
        if (!inside && !seen.has(b.kind)) { seen.add(b.kind); out.straddle.push([t.txt, b.kind]); }
      }
    }
  }

  // DIVIDER: shapes / pictures crossing a vertical divider line
  out.divider = [];
  for (const s of lines) {
    // a divider is a long, light vertical hairline; coloured vertical lines are annotations
    if (!s.light || Math.abs(s.x2 - s.x1) > 2 || Math.abs(s.y2 - s.y1) < 1.5 * IN) continue;
    const lx = (s.x1 + s.x2) / 2, ly0 = Math.min(s.y1, s.y2), ly1 = Math.max(s.y1, s.y2);
    // markers centred on the line (a timeline axis) are intentional; count only off-centre crossings
    const n = boxes.filter(b => b.x0 < lx - 3 && b.x1 > lx + 3 && Math.abs((b.x0 + b.x1) / 2 - lx) > 4 &&
                                Math.min(b.y1, ly1) - Math.max(b.y0, ly0) > 8).length;
    if (n) out.divider.push({x: lx / IN, n});
  }

  // BOUNDS: off the slide; text across the side margins; shapes outside the margins
  const W = document.body.clientWidth, H = document.body.clientHeight;
  const m0 = (0.60 - TOL) * IN, m1 = (12.733 + TOL) * IN;
  out.offSlide = []; out.marginText = []; out.marginShape = 0;
  for (const b of boxes) if (b.x0 < -2 || b.y0 < -2 || b.x1 > W + 2 || b.y1 > H + 2) out.offSlide.push(b.kind);
  for (const t of texts) {
    if (t.rects.some(p => p.x0 < -2 || p.y0 < -2 || p.x1 > W + 2 || p.y1 > H + 2)) out.offSlide.push('text: ' + t.txt);
    else if (t.rects.some(p => p.x0 < m0 || p.x1 > m1)) out.marginText.push(t.txt);
  }
  out.marginShape = boxes.filter(b => b.x1 <= W + 2 && b.x0 >= -2 && (b.x0 < m0 || b.x1 > m1)).length;
  return out;
}
"""


def count_zi(text):
    """Spoken length in 字: each CJK character counts 1, each Latin word or number counts 1."""
    return len(re.findall(r"[\u4e00-\u9fff]", text)) + len(re.findall(r"[A-Za-z0-9][A-Za-z0-9.\-+/%×]*", text))


def disp_width(s):
    return sum(1.0 if "⺀" <= ch <= "鿿" or "＀" <= ch <= "￯" else 0.5
               for ch in s if not ch.isspace())


def rgb_hex(color_obj):
    try:
        if color_obj and color_obj.type == 1 and color_obj.rgb:
            return f"#{color_obj.rgb}"
    except Exception:
        pass
    return None


def fill_hex(fill):
    try:
        if fill and fill.type == 1:
            return rgb_hex(fill.fore_color)
    except Exception:
        pass
    return None


def fill_css(fill):
    """CSS background for solid and patterned fills (a pattern is drawn as diagonal stripes)."""
    try:
        if fill is None:
            return None
        if fill.type == 1:
            return rgb_hex(fill.fore_color)
        if fill.type == 2:   # MSO_FILL.PATTERNED, e.g. the hatched bars of a paper's legend
            fg = rgb_hex(fill.fore_color) or "#000000"
            bg = rgb_hex(fill.back_color) or "#FFFFFF"
            return f"repeating-linear-gradient(135deg,{fg} 0 2px,{bg} 2px 6px)"
    except Exception:
        pass
    return None


MONO_FONTS = ("consolas", "courier", "menlo", "monaco", "source code", "jetbrains mono", "fira code",
              "sf mono", "cascadia", "lucida console")


def run_font_css(r):
    """Honour a per-run monospace typeface (code snippets); other runs use the deck's CJK stack."""
    try:
        rpr = r.font._rPr
        latin = rpr.find(qn("a:latin")) if rpr is not None else None
        face = (latin.get("typeface") if latin is not None else "") or (r.font.name or "")
    except Exception:
        face = ""
    if face and any(m in face.lower() for m in MONO_FONTS):
        return "font-family:'DejaVu Sans Mono','Liberation Mono','Noto Sans Mono CJK SC',monospace;"
    return ""


def rot_css(sh):
    try:
        rot = float(sh.rotation or 0)
    except Exception:
        rot = 0.0
    return f"transform:rotate({rot:g}deg);transform-origin:center;" if abs(rot) > 0.01 else ""


def align_css(al):
    return {PP_ALIGN.CENTER: "center", PP_ALIGN.RIGHT: "right"}.get(al, "left")


def check_ooxml_integrity(pptx_path):
    errs = []
    with zipfile.ZipFile(pptx_path) as z:
        names = z.namelist()
        dups = {k: v for k, v in Counter(names).items() if v > 1}
        if dups:
            errs.append(f"Duplicate ZIP entries: {dups}")
        name_set = set(names)
        ct = ET.fromstring(z.read("[Content_Types].xml"))
        for el in ct:
            if el.tag.endswith("Override"):
                pn = el.attrib["PartName"].lstrip("/")
                if pn not in name_set:
                    errs.append(f"Missing Content_Types part: {pn}")
        for s in sorted(n for n in name_set if n.startswith("ppt/slides/slide") and n.endswith(".xml")):
            rf = s.replace("ppt/slides/", "ppt/slides/_rels/") + ".rels"
            if rf in name_set:
                for el in ET.fromstring(z.read(rf)):
                    if el.attrib.get("TargetMode") == "External":
                        continue
                    resolved = posixpath.normpath(posixpath.join("ppt/slides", el.attrib["Target"]))
                    if resolved not in name_set:
                        errs.append(f"Broken rel in {rf}: {resolved}")
    return errs


def render_text_frame(tf):
    paras = []
    for p in tf.paragraphs:
        al = align_css(p.alignment)
        ls = p.line_spacing
        if hasattr(ls, "pt"):
            lh = f"{ls.pt * 96 / 72:.1f}px"
        elif isinstance(ls, (int, float)) and ls <= 3.0:
            lh = f"{ls:.2f}"
        else:
            lh = "1.22"
        mb = (p.space_after.pt * 96 / 72) if p.space_after else 0
        mt = (p.space_before.pt * 96 / 72) if p.space_before else 0
        runs = []
        for r in p.runs:
            if not r.text:
                continue
            sz = (r.font.size.pt * 96 / 72) if r.font.size else 24
            col = rgb_hex(r.font.color) or "#0F172A"
            wt = "700" if r.font.bold else "400"
            bl = r.font._rPr.get("baseline") if r.font._rPr is not None else None
            va = ""
            if bl:
                va = ("vertical-align:sub;" if bl.startswith("-") else "vertical-align:super;") + f"font-size:{sz * 0.72:.1f}px;"
            it = "font-style:italic;" if r.font.italic else ""
            runs.append(f'<span style="font-size:{sz:.1f}px;color:{col};font-weight:{wt};{it}{va}{run_font_css(r)}">'
                        f'{html.escape(r.text).replace(chr(10), "<br>")}</span>')
        paras.append(f'<div style="text-align:{al};line-height:{lh};margin-bottom:{mb:.1f}px;'
                     f'margin-top:{mt:.1f}px;word-break:break-word;white-space:pre-wrap;">' + "".join(runs) + "</div>")
    return "".join(paras)


def run_sizes(tf):
    for p in tf.paragraphs:
        for r in p.runs:
            if r.text.strip() and r.font.size is not None:
                yield r.font.size.pt, r.text.strip()


def max_size(tf):
    sizes = [s for s, _ in run_sizes(tf)]
    return max(sizes) if sizes else 0


def parse_pages(spec, n):
    pages = set()
    for part in (spec or "").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            pages.update(range(int(a), int(b) + 1))
        else:
            pages.add(int(part))
    return {p for p in pages if 1 <= p <= n}


def unit_issues(text):
    """Decimal numbers with no unit right after them (follows 'a → b unit' chains)."""
    out = []
    for m in re.finditer(r"(?<![\w.])(\d+\.\d+)(?![\d.])", text):
        rest = text[m.end():]
        k = 0
        while True:  # skip "→ 0.33" / "/ 0.4" / "~ 2.1" chains to reach the unit of the last number
            mm = re.match(r"\s*[→/~～\-–—]\s*\d+(\.\d+)?", rest[k:])
            if not mm:
                break
            k += mm.end()
        tail = rest[k:].lstrip()
        if not tail:
            out.append(m.group(1))
            continue
        ch = tail[0]
        if ch.isalpha() and ch.isascii() or ch in "%×xµμ°" or ch in UNIT_CJK:
            continue
        out.append(m.group(1))
    return out


def classify(sh, s_idx):
    name = sh.name or ""
    for role in ("TITLE_RULE", "TITLE", "PAGE_NUM", "CONCLUSION_RULE", "CONCLUSION", "COVER"):
        if name == role:
            return role
    if name.startswith("DIAG:"):
        return "DIAG"
    if name.startswith("PANEL:"):
        return "PANEL"
    if name.startswith("MARK:"):
        return "MARK"
    top = sh.top / EMU_PER_IN if sh.top is not None else 0
    left = sh.left / EMU_PER_IN if sh.left is not None else 0
    if sh.has_text_frame and sh.text_frame.text.strip():
        txt = sh.text_frame.text.strip()
        if top >= 6.85 and left >= 9.5 and PAGE_RE.match(txt):
            return "PAGE_NUM"
    return "OTHER"


def find_title(slide, s_idx):
    named = [sh for sh in slide.shapes if sh.name == "TITLE" and sh.has_text_frame]
    if named:
        return named[0]
    if s_idx == 1:
        return None
    cands = []
    for sh in slide.shapes:
        if not sh.has_text_frame or not sh.text_frame.text.strip() or sh.top is None:
            continue
        top = sh.top / EMU_PER_IN
        ms = max_size(sh.text_frame)
        if 0.2 <= top <= 0.95 and ms >= 19:
            cands.append((ms, -top, sh))
    return max(cands, key=lambda c: (c[0], c[1]))[2] if cands else None


def verify_and_render(pptx_path, out_dir, system=None, problem_pages="", render=True, only=""):
    issues = {k: [] for k in ("OOXML", "OVERFLOW", "FONT", "TITLE", "HEADER", "FOOTER", "NOTES", "SYSNAME",
                              "COLLIDE", "BOUNDS", "PHRASE", "UNIT", "SPACE", "VISUAL", "NOTESLEN", "CROSS",
                              "ORPHAN", "BACKREF")}
    issues["OOXML"] = check_ooxml_integrity(pptx_path)
    prs = Presentation(pptx_path)
    n_slides = len(prs.slides)
    w_px = int(round(prs.slide_width / EMU_PER_PX))
    h_px = int(round(prs.slide_height / EMU_PER_PX))
    prob = parse_pages(problem_pages, n_slides)
    sys_names = [n.strip() for n in (system or "").split(",") if n.strip()]
    only_set = parse_pages(only, n_slides) if only else None
    pages_html = []

    for s_idx, slide in enumerate(prs.slides, 1):
        if only_set is not None and s_idx not in only_set:
            continue
        title_sh = find_title(slide, s_idx)
        title_txt = title_sh.text_frame.text.strip() if title_sh is not None else ""
        title_top = title_sh.top / EMU_PER_IN if title_sh is not None else 0.4
        tag = f"Slide {s_idx}"

        # ---- title
        if s_idx > 1:
            if not title_txt:
                issues["TITLE"].append(f"{tag}: no title found")
            else:
                w = disp_width(title_txt)
                if w > TITLE_MAX_W:
                    issues["TITLE"].append(f"{tag}: title width {w:.0f} (> {TITLE_MAX_W:.0f}, aim for 8-14 CJK chars) -> {title_txt!r}")
                elif w > TITLE_WARN_W:
                    issues["PHRASE"].append(f"{tag}: title slightly long ({w:.0f}) -> {title_txt!r}")
                for pat, why in TITLE_RULES:
                    if re.search(pat, title_txt):
                        issues["TITLE"].append(f"{tag}: {why} -> {title_txt!r}")

        # ---- notes
        notes = slide.notes_slide.notes_text_frame.text.strip() if slide.has_notes_slide else ""
        if len(notes) < 20:
            issues["NOTES"].append(f"{tag}: speaker notes missing or too short ({len(notes)} chars)")
        page_label = next((sh.text_frame.text.strip() for sh in slide.shapes
                           if sh.has_text_frame and classify(sh, s_idx) == "PAGE_NUM"), "")
        is_backup = page_label.startswith("备用")
        if s_idx > 1 and not is_backup and notes:
            zi = count_zi(notes.split("（备查")[0])
            if zi > 650 or zi < 60:
                issues["NOTESLEN"].append(f"{tag}: spoken part is {zi} 字 (aim for 150-450; over 650 means the slide "
                                          f"carries too much, split it)")
        spoken = notes.split("（备查")[0]
        for m in re.finditer(BACKREF, spoken):
            a, b = max(0, m.start() - 12), min(len(spoken), m.end() + 18)
            snippet = spoken[a:b].replace("\n", " ")
            issues["BACKREF"].append(f"{tag}: …{snippet}… (confirm it was really said)")

        slide_texts = [title_txt]
        tinted = 0
        elems = []
        for sh in slide.shapes:
            role = classify(sh, s_idx)
            if sh is title_sh:
                role = "TITLE"
            x, y = sh.left / EMU_PER_PX, sh.top / EMU_PER_PX
            w, h = sh.width / EMU_PER_PX, sh.height / EMU_PER_PX
            top_in, left_in = sh.top / EMU_PER_IN, sh.left / EMU_PER_IN
            bottom_in = (sh.top + sh.height) / EMU_PER_IN
            data_role = f'data-role="{role}"'

            if sh.shape_type == MSO_SHAPE_TYPE.PICTURE:
                blob = sh.image.blob
                ext = (sh.image.ext or "png").lower()
                mime = "image/jpeg" if ext in ("jpg", "jpeg") else f"image/{ext}"
                elems.append(f'<img {data_role} class="el" data-sid="{sh.shape_id}" src="data:{mime};base64,{base64.b64encode(blob).decode()}" '
                             f'style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;height:{h:.1f}px;{rot_css(sh)}"/>')
                continue

            if sh.shape_type == MSO_SHAPE_TYPE.TABLE:
                tbl = sh.table
                col_ws = [c.width / EMU_PER_PX for c in tbl.columns]
                rows_html = []
                for r in tbl.rows:
                    tds = []
                    for ci, cell in enumerate(r.cells):
                        for sz, t in run_sizes(cell.text_frame):
                            if sz < MIN_PT:
                                issues["FONT"].append(f"{tag} table: {sz:g} pt -> {t[:24]!r}")
                        slide_texts.append(cell.text_frame.text)
                        bg = fill_hex(cell.fill) or "transparent"
                        pad = (f"{cell.margin_top / EMU_PER_PX:.1f}px {cell.margin_right / EMU_PER_PX:.1f}px "
                               f"{cell.margin_bottom / EMU_PER_PX:.1f}px {cell.margin_left / EMU_PER_PX:.1f}px")
                        tds.append(f'<td style="width:{col_ws[ci]:.1f}px;background:{bg};padding:{pad};'
                                   f'border-bottom:1px solid #E2E8F0;vertical-align:middle;">'
                                   f'{render_text_frame(cell.text_frame)}</td>')
                    rows_html.append(f'<tr style="height:{r.height / EMU_PER_PX:.1f}px;">{"".join(tds)}</tr>')
                elems.append(f'<table {data_role} class="el" data-sid="{sh.shape_id}" style="position:absolute;left:{x:.1f}px;top:{y:.1f}px;'
                             f'width:{w:.1f}px;border-collapse:collapse;table-layout:fixed;">{"".join(rows_html)}</table>')
                continue

            if sh.shape_type == MSO_SHAPE_TYPE.LINE:
                lc = rgb_hex(sh.line.color) or "#E2E8F0"
                lw = max(1.0, (sh.line.width.pt * 96 / 72) if sh.line.width else 1.0)
                bx, by = sh.begin_x / EMU_PER_PX, sh.begin_y / EMU_PER_PX
                ex, ey = sh.end_x / EMU_PER_PX, sh.end_y / EMU_PER_PX
                xml = sh._element.xml
                dash = 'stroke-dasharray="6,4"' if "prstDash" in xml else ""
                mid = f"{s_idx}_{sh.shape_id}"
                mk_end = f'marker-end="url(#ah{mid})"' if "tailEnd" in xml else ""
                mk_st = f'marker-start="url(#ahs{mid})"' if "headEnd" in xml else ""
                elems.append(
                    f'<svg style="position:absolute;left:0;top:0;overflow:visible;" width="{w_px}" height="{h_px}">'
                    f'<defs><marker id="ah{mid}" markerWidth="4" markerHeight="4" refX="3.2" refY="2" orient="auto" markerUnits="strokeWidth">'
                    f'<path d="M0,0 L4,2 L0,4 z" fill="{lc}"/></marker>'
                    f'<marker id="ahs{mid}" markerWidth="4" markerHeight="4" refX="0.8" refY="2" orient="auto" markerUnits="strokeWidth">'
                    f'<path d="M4,0 L0,2 L4,4 z" fill="{lc}"/></marker></defs>'
                    f'<line {data_role} class="el" x1="{bx:.1f}" y1="{by:.1f}" x2="{ex:.1f}" y2="{ey:.1f}" stroke="{lc}" '
                    f'stroke-width="{lw:.1f}" {dash} {mk_end} {mk_st}/></svg>')
                continue

            # ---- autoshapes and text boxes
            bg = fill_hex(sh.fill) if hasattr(sh, "fill") else None
            has_txt = bool(sh.has_text_frame and sh.text_frame.text.strip())
            if role in ("OTHER", "PANEL") and bg and bg.upper() != "#FFFFFF" and not has_txt:
                if role == "OTHER" and ((w <= 14 and h >= 20) or (2.5 < h <= 10 and w >= 120)):
                    issues["VISUAL"].append(f"{tag} sid={sh.shape_id}: thick accent bar ({w:.0f}x{h:.0f}px {bg}); "
                                            f"if it is part of a diagram, create it with diagram=True")
                elif role == "PANEL" or (w >= 140 and h >= 45 and bg.upper() in
                                         ("#F1F5F9", "#F8FAFC", "#EFF6FF", "#FFF7ED", "#FEF2F2", "#F0FDF4", "#ECFDF5")):
                    tinted += 1
            lc, lw, dashed = None, 1.0, "solid"
            try:
                if sh.line.fill.type == 1:
                    lc = rgb_hex(sh.line.color)
                    lw = max(1.0, (sh.line.width.pt * 96 / 72) if sh.line.width else 1.0)
                    if 'prstDash' in sh._element.xml:
                        dashed = "dashed"
            except Exception:
                pass
            border_css = f"{lw:.1f}px {dashed} {lc}" if lc else "none"
            xml = sh._element.xml
            rad = "6px" if "roundRect" in xml else ("50%" if 'prst="ellipse"' in xml else "0")
            inner, cls, pad_css = "", "el shape", "0"
            bg_css = (fill_css(sh.fill) if hasattr(sh, "fill") else None) or "transparent"
            if has_txt:
                tf = sh.text_frame
                txt = tf.text.strip()
                cls = "el tbox"
                # font floor
                if role != "PAGE_NUM":
                    for sz, t in run_sizes(tf):
                        if sz < MIN_PT:
                            issues["FONT"].append(f"{tag} sid={sh.shape_id}: {sz:g} pt -> {t[:24]!r}")
                # header / footer
                if s_idx > 1 and role not in ("TITLE", "PAGE_NUM"):
                    if top_in < max(0.36, title_top - 0.05) and bottom_in <= 1.1:
                        issues["HEADER"].append(f"{tag}: kicker label above the title -> {txt[:20]!r}")
                    elif top_in < 1.08 and bottom_in <= 1.15 and left_in >= 7.0:
                        issues["HEADER"].append(f"{tag}: tag inside the title bar -> {txt[:20]!r}")
                    elif top_in >= 6.95:
                        issues["FOOTER"].append(f"{tag}: footer text -> {txt[:24]!r}")
                if role != "TITLE":
                    slide_texts.append(txt)
                pad_css = (f"{tf.margin_top / EMU_PER_PX:.1f}px {tf.margin_right / EMU_PER_PX:.1f}px "
                           f"{tf.margin_bottom / EMU_PER_PX:.1f}px {tf.margin_left / EMU_PER_PX:.1f}px")
                if tf.vertical_anchor == MSO_ANCHOR.MIDDLE:
                    pad_css += ";display:flex;flex-direction:column;justify-content:center"
                elif tf.vertical_anchor == MSO_ANCHOR.BOTTOM:
                    pad_css += ";display:flex;flex-direction:column;justify-content:flex-end"
                inner = render_text_frame(tf)
            elems.append(f'<div {data_role} class="{cls}" data-sid="{sh.shape_id}" style="position:absolute;'
                         f'left:{x:.1f}px;top:{y:.1f}px;width:{w:.1f}px;height:{h:.1f}px;background:{bg_css};{rot_css(sh)}'
                         f'border:{border_css};border-radius:{rad};padding:{pad_css};overflow:visible;">{inner}</div>')

        if tinted > 2:
            issues["VISUAL"].append(f"{tag}: {tinted} tinted panels (> 2): keep body text on the white canvas")

        # ---- phrase / unit / system-name checks on slide text (title excluded from PHRASE)
        items = [t for t in slide_texts[1:] if t and t.strip()]   # one entry per text box / table cell
        for pat, why in PHRASE_RULES:
            hit = next(((t, m) for t in items for m in [re.search(pat, t)] if m), None)
            if hit:
                t, m = hit
                a, b = max(0, m.start() - 10), min(len(t), m.end() + 10)
                issues["PHRASE"].append(f"{tag}: {why} -> …{t[a:b].replace(chr(10), ' ')}…")
        if any(t.rstrip().endswith(("...", "…", "等等")) for t in items):
            issues["PHRASE"].append(f"{tag}: trailing ellipsis")
        bad_units = [u for t in items for u in unit_issues(t)]
        if bad_units:
            issues["UNIT"].append(f"{tag}: numbers without a unit: {', '.join(sorted(set(bad_units)))}")
        if sys_names and s_idx in prob:
            hay = "\n".join(slide_texts) + "\n" + notes
            for name in sys_names:
                if re.search(re.escape(name), hay, re.I):
                    issues["SYSNAME"].append(f"{tag}: '{name}' appears in a problem page (slide text or notes)")

        safe = re.sub(r'[\\/:*?"<>|\s]+', "", title_txt)[:24] or ("封面" if s_idx == 1 else "page")
        m_lab = re.match(r"^\s*(\d+)\s*/\s*\d+\s*$", page_label)
        if is_backup:
            label = "".join(page_label.split())
            fname = f"{label}_{safe}.png"
        else:
            fname = f"p{int(m_lab.group(1)) if m_lab else s_idx:02d}_{safe}.png"
        phtml = (f'<!DOCTYPE html><html><head><meta charset="utf-8"><style>'
                 f'*{{box-sizing:border-box;margin:0;padding:0;}}'
                 f'body{{width:{w_px}px;height:{h_px}px;background:#FFFFFF;position:relative;overflow:hidden;'
                 f'font-family:"Microsoft YaHei","Noto Sans SC","Noto Sans CJK SC","WenQuanYi Zen Hei","DejaVu Sans",sans-serif;}}'
                 f'</style></head><body>{"".join(elems)}</body></html>')
        has_concl = any(classify(sh, s_idx) == "CONCLUSION" for sh in slide.shapes)
        pages_html.append((s_idx, fname, phtml, has_concl, is_backup))

    if render:
        from playwright.sync_api import sync_playwright
        os.makedirs(out_dir, exist_ok=True)
        with sync_playwright() as p:
            browser = p.chromium.launch()
            page = browser.new_page(viewport={"width": w_px, "height": h_px}, device_scale_factor=1.5)
            for s_idx, fname, phtml, has_concl, is_backup in pages_html:
                page.set_content(phtml)
                res = page.evaluate(LAYOUT_JS.replace("TOL", str(MARGIN_TOL_IN)))
                tag = f"Slide {s_idx}"
                for a, b in res["collide"]:
                    issues["COLLIDE"].append(f"{tag}: text overlaps text -> {a!r} / {b!r}")
                for k in res["offSlide"]:
                    issues["BOUNDS"].append(f"{tag}: runs off the slide -> {k}")
                for t in res["marginText"]:
                    issues["BOUNDS"].append(f"{tag}: text crosses the 0.60 in side margin -> {t!r}")
                if res["marginShape"]:
                    issues["CROSS"].append(f"{tag}: {res['marginShape']} shape(s)/picture(s) outside the 0.60 in side margins")
                for t in res["crossLine"]:
                    issues["CROSS"].append(f"{tag}: a line or arrow runs through text -> {t!r}")
                for t, kind in res["straddle"]:
                    issues["CROSS"].append(f"{tag}: text straddles the edge of a {kind} -> {t!r}")
                for d in res["divider"]:
                    issues["CROSS"].append(f"{tag}: {d['n']} shape(s)/picture(s) cross the vertical divider at x={d['x']:.2f} in")
                for o in res["orphan"]:
                    issues["ORPHAN"].append(f"{tag}: last line holds 1-2 characters -> …{o['txt']!r}")
                for c in res["over"]:
                    if c["sh"] > c["ch"] + 8:
                        issues["OVERFLOW"].append(f"Slide {s_idx} sid={c['sid']}: text {c['sh']}px > box {c['ch']}px | {c['txt']!r}")
                if s_idx > 1 and not is_backup:
                    bottom_in = res["bottom"] / 96.0
                    limit = SPACE_MIN_BOTTOM_CONCL if has_concl else SPACE_MIN_BOTTOM
                    if 1.2 < bottom_in < limit:
                        issues["SPACE"].append(f"Slide {s_idx}: content ends at y={bottom_in:.2f} in; the area below is empty "
                                               f"(enlarge the figure, re-centre, change layout or merge; do not pad with text)")
                page.screenshot(path=os.path.join(out_dir, fname))
            browser.close()
        print(f"Rendered {len(pages_html)} slides to {out_dir}")

    blocking = ("OOXML", "OVERFLOW", "FONT", "TITLE", "HEADER", "FOOTER", "NOTES", "SYSNAME", "COLLIDE", "BOUNDS")
    warn = ("PHRASE", "UNIT", "SPACE", "VISUAL", "NOTESLEN", "CROSS", "ORPHAN")
    layout_keys = ("OVERFLOW", "COLLIDE", "BOUNDS", "CROSS", "ORPHAN", "SPACE")
    for group, keys in (("BLOCKING", blocking), ("WARN", warn), ("CHECK", ("BACKREF",))):
        total = sum(len(issues[k]) for k in keys)
        print(f"\n{group}: {total}")
        for k in keys:
            if k in layout_keys and not render:
                print(f"  {k}: skipped (--no-render)")
                continue
            print(f"  {k}: {len(issues[k])}")
            for line in issues[k]:
                print(f"    {line}")
    return sum(len(issues[k]) for k in blocking)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("pptx")
    ap.add_argument("out_dir", help="preview folder; put it in the user's working directory")
    ap.add_argument("--system", help="name(s) of the proposed system and its components, comma-separated, "
                                     "e.g. Agent-X,PromptWeaver,ExSpec; none may appear on problem pages")
    ap.add_argument("--problem-pages", default="",
                    help="slide positions in the file, e.g. 3-13 (background + problem slides); not printed labels")
    ap.add_argument("--only", default="", help="slide positions to render and lint, e.g. 7 or 7-9 (while building)")
    ap.add_argument("--no-render", action="store_true", help="lint only, skip PNG rendering and the layout checks")
    a = ap.parse_args()
    n_block = verify_and_render(a.pptx, a.out_dir, a.system, a.problem_pages, render=not a.no_render, only=a.only)
    sys.exit(1 if n_block else 0)


if __name__ == "__main__":
    main()
