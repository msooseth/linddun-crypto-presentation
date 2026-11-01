#!/usr/bin/env python3
"""Generate linddun-talk.pptx from linddun-talk.tex on template.pptx (needs python-pptx, Pillow, rsvg-convert)."""
import copy
import datetime
import math
import os
import re
import subprocess
import tempfile
from dataclasses import dataclass, replace

from lxml import etree
from PIL import Image, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.dml import MSO_LINE
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Inches, Pt

TEX = "linddun-talk.tex"
TEMPLATE = "template.pptx"
OUT = "linddun-talk.pptx"
BODY_FONT = BOLD_FONT = "Poppins"
LINE_FACTOR = 1.5  # Poppins' natural line height, in ems
LINE_SPACING = 0.95
TITLE_PT = 20
PARA_GAP = 5
BODY_X, BODY_W = 0.72, 8.56
BODY_Y = 1.15
CLOSING_Y = 4.4
BODY_BOTTOM = 4.95


# --- LaTeX ---------------------------------------------------------------

@dataclass
class Run:
    text: str
    b: bool = False
    i: bool = False
    color: str | None = None
    mono: bool = False
    url: str | None = None


@dataclass
class Para:
    runs: list
    bullet: bool = False
    closing: bool = False
    center: bool = False
    size: int | None = None


def group(s, i):
    depth = 0
    for j in range(i, len(s)):
        if s[j] == "\\":
            continue
        if s[j] == "{" and s[j - 1] != "\\":
            depth += 1
        elif s[j] == "}" and s[j - 1] != "\\":
            depth -= 1
            if depth == 0:
                return s[i + 1:j], j + 1
    raise ValueError(f"unbalanced group: {s[i:i + 60]}")


def typeset(t):
    t = re.sub(r"\s+", " ", t).replace("---", "\0").replace("--", "\u2013").replace("\0", "--")
    return t.replace("``", "\u201c").replace("''", "\u201d").replace("'", "\u2019").replace("~", "\u00a0")


def inline(s, b=False, i=False, color=None, mono=False):
    out, buf, pos = [], "", 0

    def flush():
        nonlocal buf
        if buf:
            out.append(Run(typeset(buf), b, i, color, mono))
            buf = ""

    while pos < len(s):
        c = s[pos]
        if c == "{":
            arg, pos = group(s, pos)
            flush()
            out += inline(arg, b, i, color, mono)
        elif c != "\\":
            buf += c
            pos += 1
        else:
            m = re.match(r"\\([a-zA-Z]+)|\\(.)", s[pos:], re.S)
            cmd, sym = m.group(1), m.group(2)
            pos += m.end()
            if sym == "\\":
                flush()
                out.append(Run("\n"))
            elif sym:
                buf += sym
            elif cmd in ("textbf", "textit", "emph", "texttt"):
                arg, pos = group(s, pos)
                flush()
                out += inline(arg, b or cmd == "textbf",
                              not i if cmd == "emph" else i or cmd == "textit",
                              color, mono or cmd == "texttt")
            elif cmd == "textcolor":
                name, pos = group(s, pos)
                arg, pos = group(s, pos)
                flush()
                out += inline(arg, b, i, name, mono)
            elif cmd == "url":
                arg, pos = group(s, pos)
                flush()
                out.append(Run(arg, url=arg))
            elif cmd in ("harmicon", "hspace", "vspace", "raisebox", "includegraphics"):
                pos = re.match(r"\*?(\[[^\]]*\])?", s[pos:]).end() + pos
                _, pos = group(s, pos)
    flush()
    return out


def join_text(runs):
    return "".join(r.text for r in runs)


def strip_edges(runs):
    runs = [r for r in runs if r.text]
    while runs and not runs[0].text.strip():
        runs.pop(0)
    while runs and not runs[-1].text.strip():
        runs.pop()
    if runs:
        runs[0] = replace(runs[0], text=runs[0].text.lstrip())
        runs[-1] = replace(runs[-1], text=runs[-1].text.rstrip())
    return runs


def strip_decl(chunk):
    """Size and alignment declarations apply to a whole paragraph here."""
    center = "\\centering" in chunk
    size = None
    for cmd, pt in (("\\Large", 20), ("\\footnotesize", 10), ("\\scriptsize", 12), ("\\small", 13)):
        if cmd in chunk:
            size = pt
    chunk = re.sub(r"\\(centering|flushleft|Large|footnotesize|scriptsize|small)\b", "", chunk)
    return chunk, center, size


def paragraphs(text, closing=False):
    out = []
    for piece in re.split(r"(\\vfill)|\n\s*\n|\\smallskip|\\medskip|\\bigskip", text):
        if piece is None:
            continue
        if piece == "\\vfill":
            closing = True
            continue
        chunk, center, size = strip_decl(piece)
        runs = strip_edges(inline(chunk))
        if runs:
            out.append(Para(runs, closing=closing, center=center, size=size))
    return out, closing


def body_blocks(body):
    out, closing = [], False
    for k, piece in enumerate(re.split(r"\\begin\{itemize\}|\\end\{itemize\}", body)):
        if k % 2:
            for item in re.split(r"\\item\b", piece)[1:]:
                out.append(Para(strip_edges(inline(item)), bullet=True))
        else:
            paras, closing = paragraphs(piece, closing)
            out += paras
    return out


def load_tex():
    src = open(TEX, encoding="utf8").read()
    src = re.sub(r"\\iffalse.*?\\fi\b", "", src, flags=re.S)
    src = "\n".join(re.sub(r"(?<!\\)%.*$", "", line) for line in src.split("\n"))
    colors = {n: h for n, h in re.findall(r"\\definecolor\{(\w+)\}\{HTML\}\{(\w+)\}", src)}
    meta = {k: group(src, src.index("{", src.index(f"\\{k}{{")))[0] for k in ("title", "subtitle", "author")}
    frames = []
    for m in re.finditer(r"\\begin\{frame\}(\[[^\]]*\])?(?=(\{)?)", src):
        pos, title = m.end(), ""
        if m.group(2):
            title, pos = group(src, pos)
        frames.append((m.group(1) or "", title, src[pos:src.index("\\end{frame}", pos)]))
    return meta, colors, frames


# --- Assets --------------------------------------------------------------

class Assets:
    def __init__(self, tmp):
        self.tmp = tmp
        # the template's embedded fonts are MTX-compressed, so measure with these copies
        self.fonts = {"body": "devcon2026/fonts/Poppins-Regular.ttf", "title": "devcon2026/fonts/Poppins-ExtraBold.ttf"}
        self.cache = {}

    def png(self, name):
        path = os.path.join(self.tmp, name + ".png")
        if not os.path.exists(path):
            subprocess.run(["rsvg-convert", "-h", "256", "-o", path, f"img/{name}.svg"], check=True)
        return path

    def aspect(self, name):
        with Image.open(self.png(name)) as im:
            return im.width / im.height

    def width(self, text, size, font="body"):
        key = (font, size)
        if key not in self.cache:
            self.cache[key] = ImageFont.truetype(self.fonts[font], size * 10)
        return self.cache[key].getlength(text) / 720

    def lines(self, para, size, width):
        count = 0
        for line in join_text(para.runs).split("\n"):
            used, count = 0, count + 1
            for word in line.split(" "):
                w = self.width(word + " ", size) * 1.05
                if used and used + w > width:
                    used, count = 0, count + 1
                while w > width:
                    w, count = w - width, count + 1
                used += w
        return count

    def height(self, paras, size, width):
        total = 0
        for p in paras:
            n = self.lines(p, size, width - (0.31 if p.bullet else 0) - 0.2)
            total += n * size * LINE_FACTOR * LINE_SPACING + PARA_GAP
        return total / 72 + 0.2


# --- Drawing -------------------------------------------------------------

class Deck:
    def __init__(self, meta, colors, assets):
        self.meta, self.colors, self.a = meta, colors, assets
        self.prs = Presentation(TEMPLATE)
        self.colors.update(lightgray="BFBFBF", blue="0000FF", white="FFFFFF")
        self.ink = self.colors["devconink"]

    def mix(self, name, pct):
        """xcolor's name!pct: the colour blended with white."""
        h = self.colors[name]
        return "".join(f"{round(int(h[i:i + 2], 16) * pct / 100 + 255 * (100 - pct) / 100):02X}" for i in (0, 2, 4))

    def rgb(self, color):
        return RGBColor.from_string(self.colors.get(color, color))

    def fill_tf(self, tf, paras, size, font=None, gap=PARA_GAP):
        for k, p in enumerate(paras):
            para = tf.paragraphs[0] if k == 0 else tf.add_paragraph()
            pPr = para._p.get_or_add_pPr()
            para.line_spacing = LINE_SPACING
            para.space_after = Pt(gap)
            para.space_before = Pt(8 if k and paras[k - 1].bullet and not p.bullet else 0)
            if p.center:
                para.alignment = PP_ALIGN.CENTER
            if p.bullet:
                pPr.set("marL", "285750")
                pPr.set("indent", "-228600")
                etree.SubElement(pPr, qn("a:buSzPct")).set("val", "60000")
                etree.SubElement(pPr, qn("a:buChar")).set("char", "\u25cf")
            else:
                pPr.set("marL", "0")
                pPr.set("indent", "0")
                etree.SubElement(pPr, qn("a:buNone"))
            after_break = False
            for r in p.runs:
                if r.text == "\n":
                    para.add_line_break()
                    after_break = True
                    continue
                run = para.add_run()
                run.text = r.text.lstrip() if after_break else r.text
                after_break = False
                f = run.font
                f.size = Pt(p.size or size)
                if r.url:
                    f.size = Pt((p.size or size) - 1)
                    run.hyperlink.address = r.url
                if r.b:
                    f.bold = True
                if r.i:
                    f.italic = True
                if r.color:
                    f.color.rgb = self.rgb(r.color)
                if r.mono:
                    f.name = "Courier New"
                elif font:
                    f.name = font

    def text(self, slide, x, y, w, h, content, size=12, font=BODY_FONT, color=None, b=False, i=False,
             align=None, anchor=MSO_ANCHOR.TOP, name=None):
        box = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = box.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = anchor
        runs = content if isinstance(content, list) else [Run(content)]
        runs = [replace(r, b=r.b or b, i=r.i or i, color=r.color or color or self.ink) for r in runs]
        self.fill_tf(tf, [Para(runs, center=align == PP_ALIGN.CENTER)], size, font)
        if align:
            tf.paragraphs[0].alignment = align
        if name:
            box.name = name
        return box

    def shape(self, slide, kind, x, y, w, h, fill=None, line=None, width=1, dash=None, name=None):
        s = slide.shapes.add_shape(kind, Inches(x), Inches(y), Inches(w), Inches(h))
        # the default p:style pulls in the theme's shadow
        s._element.remove(s._element.find(qn("p:style")))
        if fill:
            s.fill.solid()
            s.fill.fore_color.rgb = self.rgb(fill)
        else:
            s.fill.background()
        if line:
            s.line.color.rgb = self.rgb(line)
            s.line.width = Pt(width)
            if dash:
                s.line.dash_style = dash
        else:
            s.line.fill.background()
        if name:
            s.name = name
        return s

    def label(self, shape, content, size, color=None, left=0.0, align=PP_ALIGN.CENTER, font=BODY_FONT, b=False):
        tf = shape.text_frame
        tf.word_wrap = True
        tf.margin_left, tf.margin_right = Inches(0.05 + left), Inches(0.05)
        tf.margin_top = tf.margin_bottom = Inches(0.02)
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        runs = content if isinstance(content, list) else [Run(content)]
        runs = [replace(r, b=r.b or b, color=r.color or color or self.ink) for r in runs]
        self.fill_tf(tf, [Para(runs)], size, font)
        tf.paragraphs[0].alignment = align

    def line(self, slide, x1, y1, x2, y2, color, width=1.25, dash=None, arrow=False, frm=None, to=None):
        c = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        c.line.color.rgb = self.rgb(color)
        c.line.width = Pt(width)
        if dash:
            c.line.dash_style = dash
        if arrow:
            etree.SubElement(c.line._get_or_add_ln(), qn("a:tailEnd")).set("type", "triangle")
        # python-pptx's begin_connect() assumes four sites, which is wrong for can and ellipse
        if frm:
            c._connect_begin_to(*frm)
        if to:
            c._connect_end_to(*to)
        return c

    def pic(self, slide, name, x, y, h):
        p = slide.shapes.add_picture(self.a.png(name), Inches(x), Inches(y), height=Inches(h))
        p._element.nvPicPr.cNvPr.set("descr", name.replace("-", " ") + " icon")
        return p

    def icon(self, slide, name, x, y, w, h):
        """Icon aspect ratios vary a lot: fit into a box, centred."""
        h2 = min(h, w / self.a.aspect(name))
        w2 = h2 * self.a.aspect(name)
        return self.pic(slide, name, x + (w - w2) / 2, y + (h - h2) / 2, h2)

    def badge(self, slide, right, cy, h):
        """Logo shaded like the diamonds in the title art."""
        pad_x, pad_y = 0.08, 0.06
        w = h * self.a.aspect("linddun-logo-indigo")
        x, y = right - w - 2 * pad_x, cy - h / 2 - pad_y
        s = self.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w + 2 * pad_x, h + 2 * pad_y,
                       line=self.mix("linddunpurple", 45), width=0.75, name="LINDDUN badge")
        s.adjustments[0] = 0.12
        s.fill.gradient()
        s.fill.gradient_angle = 0
        stops = s.fill.gradient_stops
        stops[0].color.rgb, stops[0].position = self.rgb("diamondrose"), 0
        stops[1].color.rgb, stops[1].position = self.rgb("diamondmint"), 1
        p = self.pic(slide, "linddun-logo-indigo", x + pad_x, y + pad_y, h)
        p.name = "LINDDUN logo"
        return s, p

    def page_number(self, slide):
        xml = (f'<p:sp {nsdecls("p", "a")}>'
               f'<p:nvSpPr><p:cNvPr id="{max_id(slide.shapes._spTree) + 1}" name="Slide Number"/>'
               '<p:cNvSpPr txBox="1"/><p:nvPr><p:ph idx="12" type="sldNum"/></p:nvPr></p:nvSpPr><p:spPr/>'
               '<p:txBody><a:bodyPr/><a:lstStyle/><a:p>'
               '<a:fld id="{00000000-1234-1234-1234-123412341234}" type="slidenum"><a:rPr lang="en"/>'
               '<a:t>\u2039#\u203a</a:t></a:fld></a:p></p:txBody></p:sp>')
        slide.shapes._spTree.append(etree.fromstring(xml))


def max_id(tree):
    return max(int(e.get("id")) for e in tree.iter() if e.tag.endswith("cNvPr"))


def tune_layout(deck, layout):
    for ph in layout.placeholders:
        kind = ph.placeholder_format.idx
        if kind == 0:
            ph.left, ph.top, ph.width, ph.height = Inches(1.2), Inches(0.36), Inches(7.6), Inches(0.65)
            lvl = ph._element.find(".//" + qn("a:lvl1pPr"))
            lvl.set("algn", "ctr")
            lvl.find(qn("a:defRPr")).set("sz", str(TITLE_PT * 100))
            lvl.find(qn("a:buSzPts")).set("val", str(TITLE_PT * 100))
            ph._element.find(".//" + qn("a:bodyPr")).set("anchor", "ctr")
        elif kind == 12:
            ph.left, ph.top, ph.width, ph.height = Inches(8.6), Inches(4.88), Inches(0.6), Inches(0.3)
            rpr = ph._element.find(".//" + qn("a:lvl1pPr")).find(qn("a:defRPr"))
            rpr.set("sz", "1000")
            for child in list(rpr):
                rpr.remove(child)
            etree.SubElement(etree.SubElement(rpr, qn("a:solidFill")), qn("a:srgbClr")).set("val", deck.ink)


def keep_first_master_and_slide(prs):
    ids = prs.slides._sldIdLst
    for sld in list(ids)[1:]:
        prs.part.drop_rel(sld.rId)
        ids.remove(sld)
    masters = prs.part._element.sldMasterIdLst
    for m in list(masters)[1:]:
        prs.part.drop_rel(m.rId)
        masters.remove(m)


def title_slide(deck):
    slide = deck.prs.slides[0]
    for s in slide.shapes:
        if not s.has_text_frame:
            continue
        ps = s.text_frame.paragraphs
        t = s.text_frame.text
        if "slide title" in t:
            ps[0].runs[0].text = join_text(inline(deck.meta["title"]))
        elif "subtitle" in t:
            ps[0].runs[0].text = join_text(inline(deck.meta["subtitle"]))
            ps[1]._p.getparent().remove(ps[1]._p)
        elif "Your Name" in t:
            ps[0].runs[0].text = join_text(inline(deck.meta["author"]))
            ps[1].runs[0].text = datetime.date.today().strftime("%B %-d, %Y")
    deck.badge(slide, 9.44, 4.84, 0.44)
    return slide


def new_slide(deck, layout, title):
    slide = deck.prs.slides.add_slide(layout)
    tf = slide.shapes.title.text_frame
    tf.text = join_text(inline(title)).strip()
    icon = re.search(r"\\harmicon\{([\w-]+)\.pdf\}", title)
    if icon:
        tw = deck.a.width(tf.text, TITLE_PT, "title")
        w = 0.28 * deck.a.aspect(icon.group(1))
        deck.pic(slide, icon.group(1), 5 - tw / 2 - w - 0.1, 0.54, 0.28)
    deck.page_number(slide)
    return slide


def closing_block(deck, slide, paras, y=CLOSING_Y):
    gap = 0
    for p in paras:
        size = p.size or 13
        h = deck.a.height([p], size, BODY_W)
        box = deck.text(slide, BODY_X + 0.1, y + gap, BODY_W - 0.2, h, p.runs, size,
                        align=PP_ALIGN.CENTER if p.center else None)
        box.name = "Closing line"
        gap += h - 0.1


def generic(deck, layouts, title, body):
    blocks = body_blocks(body)
    main = [p for p in blocks if not p.closing]
    closing = [p for p in blocks if p.closing]
    cl_h = sum(deck.a.height([p], p.size or 13, BODY_W) - 0.1 for p in closing)
    bottom = BODY_BOTTOM - cl_h
    avail = bottom - BODY_Y
    size = next((s for s in (14, 13, 12, 11) if deck.a.height(main, s, BODY_W) <= avail), 11)
    slide = new_slide(deck, layouts["TITLE_AND_BODY"], title)
    ph = slide.placeholders[1]
    ph.left, ph.top, ph.width, ph.height = Inches(BODY_X), Inches(BODY_Y), Inches(BODY_W), Inches(avail)
    ph.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    deck.fill_tf(ph.text_frame, main, size, gap=PARA_GAP if any(p.bullet for p in main) else 12)
    closing_block(deck, slide, closing, bottom)


def lifecycle(deck, layouts, title, body):
    slide = new_slide(deck, layouts["TITLE_ONLY"], title)
    columns = re.findall(r"\\begin\{column\}\{[^}]*\}(.*?)\\end\{column\}", body, re.S)
    w = 2.75
    for k, col in enumerate(columns):
        x = 0.72 + k * (w + 0.15) + 0.1
        icon = re.search(r"\\includegraphics\[[^\]]*\]\{img/([\w-]+)\.pdf\}", col).group(1)
        deck.pic(slide, icon, x, 1.2, 0.68)
        head = re.search(r"\\textcolor\{linddundark\}\{\\textbf\{([^}]*)\}\}", col).group(1)
        deck.text(slide, x, 1.98, w, 0.3, head, 15, font=BOLD_FONT, color="linddundark", b=True)
        items = re.search(r"\\begin\{itemize\}(.*?)\\end\{itemize\}", col, re.S).group(1)
        box = deck.text(slide, x, 2.32, w, 0.56, "", 13)
        box.text_frame.clear()
        bullets = [replace(q, runs=[replace(r, color=deck.ink) for r in q.runs])
                   for q in (Para(strip_edges(inline(t)), bullet=True) for t in re.split(r"\\item\b", items)[1:])]
        deck.fill_tf(box.text_frame, bullets, 13, BODY_FONT, gap=2)
        quote = re.search(r"\\emph\{\\small (.*?)\}\n", col, re.S).group(1)
        deck.text(slide, x, 3.0, w, 0.5, typeset(quote), 12, i=True)
    rest = body[body.index("\\end{columns}") + len("\\end{columns}"):]
    paras, _ = paragraphs(rest, True)
    closing_block(deck, slide, paras, 3.8)


def harm_table(deck, layouts, title, body):
    slide = new_slide(deck, layouts["TITLE_ONLY"], title)
    tab = body[body.index("\\begin{tabular}"):body.index("\\end{tabular}")]
    rows = []
    for row in tab.split("\\\\"):
        cells = re.split(r"(?<!\\)&", row.replace("\\hline", ""))
        icon = re.search(r"img/([\w-]+)\.pdf", row)
        if icon and len(cells) >= 3:
            rows.append((icon.group(1), strip_edges(inline(cells[-2])), strip_edges(inline(cells[-1]))))
    x, y, w, row_h = 0.8, 1.14, 8.4, 0.46
    gf = slide.shapes.add_table(len(rows), 3, Inches(x), Inches(y), Inches(w), Inches(row_h * len(rows)))
    gf.name = "The 7 harms"
    t = gf.table
    t.first_row = t.horz_banding = False
    for c, cw in enumerate((0.5, 2.7, 5.2)):
        t.columns[c].width = Inches(cw)
    for r, (icon, name, desc) in enumerate(rows):
        t.rows[r].height = Inches(row_h)
        for c, content in enumerate(([], name, desc)):
            cell = t.cell(r, c)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            cell.margin_top = cell.margin_bottom = Inches(0.01)
            cell.margin_left = cell.margin_right = Inches(0.05)
            cell.fill.background()
            runs = [replace(u, color=u.color or deck.ink) for u in content] or [Run(" ")]
            deck.fill_tf(cell.text_frame, [Para(runs)], 12, BODY_FONT, gap=0)
            tcPr = cell._tc.get_or_add_tcPr()
            for k, tag in enumerate(("a:lnL", "a:lnR", "a:lnT", "a:lnB")):
                ln = etree.Element(qn(tag), w="9525")
                if k < 2:
                    etree.SubElement(ln, qn("a:noFill"))
                else:
                    etree.SubElement(etree.SubElement(ln, qn("a:solidFill")), qn("a:srgbClr")).set(
                        "val", deck.colors["lightgray"])
                tcPr.insert(k, ln)
        deck.icon(slide, icon, x + 0.04, y + r * row_h + (row_h - 0.26) / 2, 0.42, 0.26)
    paras, _ = paragraphs(body[body.index("\\end{tabular}") + len("\\end{tabular}"):].lstrip("}\n "), True)
    closing_block(deck, slide, paras, 4.42)


def dfd(deck, layouts, title, body):
    slide = new_slide(deck, layouts["TITLE_ONLY"], title)
    ink = "devconink"
    cy = 2.0
    deck.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, 2.55, 1.52, 2.83, 0.96, fill=deck.mix("blue", 5),
               line=deck.mix("blue", 55), width=1.25, dash=MSO_LINE.DASH, name="Trust boundary").adjustments[0] = 0.1
    deck.text(slide, 2.25, 1.27, 3.43, 0.22, "Smart-contract trust boundary", 10, color="1A1A99", align=PP_ALIGN.CENTER)
    deck.text(slide, 5.85, 1.27, 2.88, 0.22, [
        Run("\u25a0 ", color="linddundark"), Run("mitigated   "),
        Run("\u25a0 ", color="devconorange"), Run("residual / new   "),
        Run("\u25a0 ", color=deck.mix(ink, 30)), Run("not examined")], 8, align=PP_ALIGN.RIGHT)

    def node(kind, x, w, h, txt):
        s = deck.shape(slide, kind, x, cy - h / 2, w, h, fill="FFFFFF", line=ink, name=txt.split("\n")[0])
        deck.label(s, [Run(t) for t in re.split("(\n)", txt)], 10 if "\n" in txt else 11)
        return s

    a = node(MSO_SHAPE.RECTANGLE, 0.95, 0.94, 0.5, "Addr A")
    pool = node(MSO_SHAPE.CAN, 2.70, 0.94, 0.6, "Pool")
    wd = node(MSO_SHAPE.OVAL, 4.40, 0.88, 0.8, "Withdraw\n(ZK)")
    wd.text_frame.word_wrap = False
    relayer = node(MSO_SHAPE.RECTANGLE, 6.04, 0.94, 0.5, "Relayer")
    b = node(MSO_SHAPE.RECTANGLE, 7.79, 0.94, 0.5, "Addr B")
    # connection-site indices differ per shape: rect 1/3, can 2/4, ellipse 2/6
    deck.line(slide, 1.89, cy, 2.70, cy, ink, 1.5, arrow=True, frm=(a, 3), to=(pool, 2))
    deck.line(slide, 3.64, cy, 4.40, cy, ink, 1.5, arrow=True, frm=(pool, 4), to=(wd, 2))
    deck.line(slide, 5.28, cy, 6.04, cy, ink, 1.5, arrow=True, frm=(wd, 6), to=(relayer, 1))
    deck.line(slide, 6.98, cy, 7.79, cy, ink, 1.5, arrow=True, frm=(relayer, 3), to=(b, 1))

    top = 2.72
    conn = deck.mix(ink, 50)
    for x, y0 in ((2.295, cy), (3.965, 2.48), (5.66, cy)):
        deck.line(slide, x, y0, x, top + 0.2, conn, 1.25, dash=MSO_LINE.ROUND_DOT)
    for x in (2.295, 5.66):
        deck.shape(slide, MSO_SHAPE.OVAL, x - 0.04, cy - 0.04, 0.08, 0.08, fill=conn)

    mit = dict(fill=deck.mix("linddundark", 14), line=deck.mix("linddundark", 70))
    res = dict(fill=deck.mix("devconorange", 16), line=deck.mix("devconorange", 80))
    none = dict(fill=deck.mix(ink, 6), line=deck.mix(ink, 25))
    tags = ((0.95, 2.15, "Crossing in", "detectability", "Detecting", " via mempool and timing", res),
            (3.2, 2.15, "Inside", "link", "Linking", " broken via ZK proof", mit),
            (5.45, 3.28, "Crossing out", "identify", "Identifying", " of B -- relayer pays gas", mit))
    for x, w, head, icon, harm, rest, style in tags:
        deck.text(slide, x, top, w, 0.2, head, 11, font=BOLD_FONT, b=True)
        s = deck.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, top + 0.23, w, 0.56, name=harm, **style)
        s.adjustments[0] = 0.1
        deck.label(s, [Run(harm, b=True), Run(rest)], 11, left=0.38, align=PP_ALIGN.LEFT)
        deck.icon(slide, icon, x + 0.07, top + 0.23 + 0.17, 0.32, 0.22)

    pills = (("link", "Linking", mit), ("identify", "Identifying", mit), ("non-repudiatio", "Non-repud.", none),
             ("detectability", "Detecting", res), ("discovery", "Disclosure", none),
             ("unawareness", "Unawareness", none), ("non-comliance", "Non-compliance", none))
    widths = [deck.a.width(name, 9) + 0.42 for _, name, _ in pills]
    x, y = 5 - (sum(widths) + 0.04 * 6) / 2, 3.64
    for (icon, name, style), w in zip(pills, widths):
        s = deck.shape(slide, MSO_SHAPE.ROUNDED_RECTANGLE, x, y, w, 0.3, name="Score: " + name, **style)
        s.adjustments[0] = 0.5
        deck.label(s, name, 9, color=deck.mix(ink, 60) if style is none else None, left=0.26, align=PP_ALIGN.LEFT)
        s.text_frame.word_wrap = False
        deck.icon(slide, icon, x + 0.07, y + 0.06, 0.24, 0.18)
        x += w + 0.04
    rest = body[body.index("\\end{tikzpicture}") + len("\\end{tikzpicture}"):]
    closing_block(deck, slide, [replace(p, size=12) for p in paragraphs(rest, True)[0]], 4.08)


def tradeoffs(deck, layouts, title, body):
    slide = new_slide(deck, layouts["TITLE_ONLY"], title)
    ox, oy, sx, sy = 0.95, 4.28, 0.635, 0.56

    def X(u):
        return ox + u * sx

    def Y(v):
        return oy - v * sy

    arc = [(X(7.5 * math.cos(math.radians(t))), Y(4.2 * math.sin(math.radians(t)))) for t in range(90, -1, -3)]
    emu = lambda p: (Inches(p[0]), Inches(p[1]))
    fb = slide.shapes.build_freeform(*emu((X(0), Y(0))), scale=1.0)
    fb.add_line_segments([emu(p) for p in arc], close=True)
    region = fb.convert_to_shape()
    region.name = "Achievable region"
    region.shadow.inherit = False
    region.fill.solid()
    region.fill.fore_color.rgb = deck.rgb(deck.mix("linddundark", 10))
    region.line.fill.background()
    fb = slide.shapes.build_freeform(*emu(arc[0]), scale=1.0)
    fb.add_line_segments([emu(p) for p in arc[1:]], close=False)
    front = fb.convert_to_shape()
    front.name = "Pareto frontier"
    front.shadow.inherit = False
    front.fill.background()
    front.line.color.rgb = deck.rgb("linddundark")
    front.line.width = Pt(2.25)

    deck.line(slide, X(0), Y(0), X(12.6), Y(0), "devconink", 1, arrow=True)
    deck.line(slide, X(0), Y(0), X(0), Y(4.9), "devconink", 1, arrow=True)
    deck.text(slide, X(12.6) - 1, Y(0) + 0.04, 1, 0.22, "Privacy", 11, align=PP_ALIGN.RIGHT)
    deck.text(slide, X(0) - 0.45, Y(4.9) - 0.2, 1.2, 0.2, "Convenience", 11)
    deck.text(slide, X(0.1), Y(4.2) - 0.2, 1.3, 0.2, "Pareto frontier", 9, color="linddundark", i=True)
    deck.text(slide, X(12.5) - 2, Y(4.3) - 0.14, 2, 0.28, "Not achievable", 13, font=BOLD_FONT, b=True, i=True,
              color="E0457F", align=PP_ALIGN.RIGHT)
    deck.text(slide, X(0.3), Y(0.75), 3.4, 0.25, "Dominated", 13, font=BOLD_FONT, b=True, i=True, color="D86916")
    deck.text(slide, X(0.3), Y(0.75) + 0.25, 3.4, 0.2, "another option gives more of both", 9.5, i=True, color="D86916")

    points = ((2.81, 3.89, 3.1, 4.62, "Use cash", "hides purchase from bank", "linddunpurple"),
              (5.02, 3.12, 5.4, 3.75, "Stealth addresses", "fresh address per payment", "linddunpurple"),
              (6.50, 2.10, 6.85, 2.5, "Shielded transactions", "hide sender, recipient, amount", "linddunpurple"),
              (7.36, 0.80, 7.6, 1.0, "Only burner devices & accounts", "no cards, regularly recreated accounts",
               "linddunpurple"),
              (0.6, 2.75, 0.8, 3.0, "Fresh wallet, KYC\u2019d funding", "effort, still tied to your identity",
               "devconorange"),
              (1.5, 1.65, 1.7, 1.9, "Centralized mixer", "fees, and the operator can link everything",
               "devconorange"))
    for px, py, lx, ly, head, sub, color in points:
        deck.shape(slide, MSO_SHAPE.OVAL, X(px) - 0.055, Y(py) - 0.055, 0.11, 0.11, fill=color, name=head)
        deck.text(slide, X(lx), Y(ly), 3.0, 0.2, head, 11, font=BOLD_FONT, b=True)
        deck.text(slide, X(lx), Y(ly) + 0.21, 3.0, 0.2, sub, 9.5)
    rest = body[body.index("\\end{tikzpicture}") + len("\\end{tikzpicture}"):]
    closing_block(deck, slide, paragraphs(rest, True)[0], 4.48)


def references(deck, layouts, title, body):
    items = body_blocks(body)
    items = [p for p in items if p.bullet]
    avail = BODY_BOTTOM - BODY_Y
    pages, cur = [], []
    for it in items:
        if cur and deck.a.height(cur + [it], 10, BODY_W) > avail:
            pages.append(cur)
            cur = []
        cur.append(it)
    pages.append(cur)
    for k, page in enumerate(pages):
        numeral = " " + "i" * (k + 1) if k < 3 else f" {k + 1}"
        slide = new_slide(deck, layouts["TITLE_AND_BODY"], title + (numeral if len(pages) > 1 else ""))
        ph = slide.placeholders[1]
        ph.left, ph.top, ph.width, ph.height = Inches(BODY_X), Inches(BODY_Y), Inches(BODY_W), Inches(avail)
        deck.fill_tf(ph.text_frame, page, 10)


def main():
    meta, colors, frames = load_tex()
    with tempfile.TemporaryDirectory() as tmp:
        deck = Deck(meta, colors, Assets(tmp))
        prs = deck.prs
        keep_first_master_and_slide(prs)
        layouts = {l.name: l for l in prs.slide_masters[0].slide_layouts}
        title = title_slide(deck)
        for name in ("TITLE_AND_BODY", "TITLE_ONLY"):
            tune_layout(deck, layouts[name])
        sp, pic = (x._element for x in deck.badge(title, 9.28, 0.68, 0.28))
        for name in ("TITLE_AND_BODY", "TITLE_ONLY"):
            layout = layouts[name]
            tree = layout.shapes._spTree
            s, p = copy.deepcopy(sp), copy.deepcopy(pic)
            _, rid = layout.part.get_or_add_image_part(deck.a.png("linddun-logo-indigo"))
            p.blipFill.find(qn("a:blip")).set(qn("r:embed"), rid)
            s.nvSpPr.cNvPr.set("id", str(max_id(tree) + 1))
            p.nvPicPr.cNvPr.set("id", str(max_id(tree) + 2))
            tree.append(s)
            tree.append(p)
        sp.getparent().remove(sp)
        pic.getparent().remove(pic)

        for opts, frame_title, body in frames[1:]:
            if "\\begin{columns}" in body:
                lifecycle(deck, layouts, frame_title, body)
            elif "\\begin{tabular}" in body:
                harm_table(deck, layouts, frame_title, body)
            elif "\\begin{tikzpicture}" in body:
                (dfd if "DFD" in frame_title else tradeoffs)(deck, layouts, frame_title, body)
            elif "allowframebreaks" in opts:
                references(deck, layouts, frame_title, body)
            else:
                generic(deck, layouts, frame_title, body)

        prs.part._element.set("firstSlideNum", "0")
        prs.core_properties.title = join_text(inline(meta["title"]))
        prs.core_properties.author = join_text(inline(meta["author"]))
        prs.save(OUT)
    print(f"{OUT}: {len(prs.slides)} slides")


if __name__ == "__main__":
    main()
