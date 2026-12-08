# -*- coding: utf-8 -*-
"""
file_manager.py  -  إدارة الملفات: فتح/حفظ .docx و .html وقائمة الملفات الأخيرة
=============================================================================
* docx_save(path, doc)  : يحوّل مستند المحرر (HTML + تخطيط) إلى ملف Word حقيقي
                          باستخدام python-docx (فقرات، عناوين، قوائم، جداول، صور،
                          اتجاه RTL، رأس/تذييل مع حقول أرقام الصفحات، هوامش، حدود...).
* docx_open(path)      : يقرأ ملف Word ويحوّله إلى HTML يفهمه المحرر.
* html_open / html_save: فتح/حفظ صفحات HTML (مع تنظيف أمني للمحتوى الخارجي).
* RecentFiles          : قائمة الملفات الأخيرة (QSettings).

صيغة "مستند المحرر" (doc) قاموس بايثون:
    {"body": "<p>..</p>", "hdr": "<p>..</p>", "ftr": "...",
     "layout": {"w":210,"h":297,"mt":25.4,"mb":..,"ml":..,"mr":..,"bg":"#ffffff",
                "border":{"on":False,"style":"solid","w":1,"color":"#000000","inset":8}}}
"""
import base64
import html as _html
import io
import json
import os
import re

from bs4 import BeautifulSoup, NavigableString, Tag
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_BREAK
from docx.opc.constants import RELATIONSHIP_TYPE as RT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Mm, Pt, RGBColor
from docx.text.run import Run

try:
    from PyQt5.QtCore import QSettings
except Exception:          # يسمح باختبار الوحدة بدون Qt
    QSettings = None

DEFAULT_LAYOUT = {
    "w": 210, "h": 297, "mt": 25.4, "mb": 25.4, "ml": 25.4, "mr": 25.4,
    "orient": "portrait", "paper": "A4", "bg": "#ffffff",
    "border": {"on": False, "style": "solid", "w": 1, "color": "#000000", "inset": 8},
}
EMPTY_P = '<p dir="auto"><br></p>'


def new_doc():
    """مستند فارغ جديد."""
    return {"body": EMPTY_P, "hdr": "", "ftr": "", "layout": json.loads(json.dumps(DEFAULT_LAYOUT))}


# ===========================================================================
#  أدوات مساعدة عامة
# ===========================================================================
_AR_RE = re.compile(r"[\u0590-\u08FF\uFB1D-\uFDFF\uFE70-\uFEFF]")
_LAT_RE = re.compile(r"[A-Za-z\u00C0-\u024F\u0370-\u03FF\u0400-\u04FF]")
NAMED_COLORS = {
    "black": "000000", "white": "FFFFFF", "red": "FF0000", "green": "008000", "blue": "0000FF",
    "yellow": "FFFF00", "gray": "808080", "grey": "808080", "orange": "FFA500", "purple": "800080",
    "transparent": None, "none": None,
}


def has_arabic(text):
    return bool(_AR_RE.search(text or ""))


def detect_dir(text):
    """اتجاه النص بحسب أول حرف قوي (مثل dir=auto)."""
    for ch in text or "":
        if _AR_RE.match(ch):
            return "rtl"
        if _LAT_RE.match(ch):
            return "ltr"
    return "ltr"


def parse_style(s):
    out = {}
    for part in (s or "").split(";"):
        if ":" in part:
            k, v = part.split(":", 1)
            out[k.strip().lower()] = v.strip()
    return out


def to_hex(css):
    """يحوّل لون CSS إلى 'RRGGBB' أو None."""
    if not css:
        return None
    c = css.strip().lower()
    if c in NAMED_COLORS:
        return NAMED_COLORS[c]
    m = re.match(r"#([0-9a-f]{6})$", c)
    if m:
        return m.group(1).upper()
    m = re.match(r"#([0-9a-f])([0-9a-f])([0-9a-f])$", c)
    if m:
        return "".join(x * 2 for x in m.groups()).upper()
    m = re.match(r"rgba?\(\s*(\d+)[ ,]+(\d+)[ ,]+(\d+)(?:[ ,/]+([\d.]+))?", c)
    if m:
        if m.group(4) is not None and float(m.group(4)) == 0:
            return None
        return "%02X%02X%02X" % tuple(min(255, int(m.group(i))) for i in (1, 2, 3))
    return None


def css_len_pt(v, default=None):
    """طول CSS (pt/px/mm/cm/in) إلى نقاط."""
    if not v:
        return default
    m = re.match(r"(-?[\d.]+)\s*(pt|px|mm|cm|in)?", v.strip())
    if not m:
        return default
    n = float(m.group(1))
    u = m.group(2) or "px"
    return n * {"pt": 1, "px": 0.75, "mm": 2.8346, "cm": 28.346, "in": 72}[u]


def _decode_data_uri(src):
    m = re.match(r"data:([\w/+.-]+);base64,(.*)$", src or "", re.S)
    if not m:
        return None, None
    try:
        return m.group(1), base64.b64decode(m.group(2))
    except Exception:
        return None, None


# ===========================================================================
#  (1)  HTML المحرر  ->  DOCX
# ===========================================================================
BLOCK_TAGS = {"p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "table",
              "blockquote", "pre", "hr", "li"}
INLINE_FMT_TAGS = {
    "b": {"b": True}, "strong": {"b": True}, "i": {"i": True}, "em": {"i": True},
    "u": {"u": True}, "s": {"s": True}, "strike": {"s": True}, "del": {"s": True},
    "sub": {"sub": True}, "sup": {"sup": True}, "mark": {"hl": "FFFF00"}, "code": {"font": "Consolas"},
}


class _Sink:
    """غلاف موحّد لحاوية docx (مستند / رأس / خلية) لإضافة فقرات وجداول."""

    def __init__(self, container, reuse_first=False):
        self.c = container
        self._reuse = reuse_first

    def par(self):
        if self._reuse:
            self._reuse = False
            return self.c.paragraphs[0]
        return self.c.add_paragraph()

    def table(self, rows, cols, width_mm):
        self._reuse = False
        try:
            return self.c.add_table(rows, cols)
        except TypeError:
            return self.c.add_table(rows, cols, Mm(width_mm))

    def last_is_table(self):
        body = self.c._element if hasattr(self.c, "_element") else self.c._body
        kids = [k for k in body.iterchildren() if k.tag in (qn("w:p"), qn("w:tbl"))]
        return bool(kids) and kids[-1].tag == qn("w:tbl")


class DocxWriter:
    """يبني ملف Word من مستند المحرر."""

    def __init__(self, doc):
        self.doc = doc
        self.layout = dict(DEFAULT_LAYOUT)
        self.layout.update(doc.get("layout") or {})
        b = dict(DEFAULT_LAYOUT["border"])
        b.update((doc.get("layout") or {}).get("border") or {})
        self.layout["border"] = b
        self.d = Document()
        self.pbb = False          # الفقرة التالية تبدأ بصفحة جديدة

    # ---------------------------------------------------------------- build
    def build(self):
        self._setup_styles()
        self._setup_section()
        soup = BeautifulSoup(self.doc.get("body") or EMPTY_P, "html.parser")
        cw = self.layout["w"] - self.layout["ml"] - self.layout["mr"]
        sink = _Sink(self.d)
        self.blocks(sink, soup, {"cw": cw, "dir": None, "hf": False})
        if self.pbb:
            self.pbb = False
            p = sink.par()
            p.paragraph_format.page_break_before = True
        # الرأس والتذييل
        sec = self.d.sections[0]
        for key, part in (("hdr", sec.header), ("ftr", sec.footer)):
            h = self.doc.get(key) or ""
            if re.sub(r"<[^>]+>|&#8203;|\u200b|\s", "", h) or "data-f=" in h:
                part.is_linked_to_previous = False
                s2 = BeautifulSoup(h, "html.parser")
                self.pbb = False
                self.blocks(_Sink(part, reuse_first=True), s2, {"cw": cw, "dir": None, "hf": True})
        return self.d

    # ---------------------------------------------------------------- styles
    def _setup_styles(self):
        st = self.d.styles
        n = st["Normal"]
        n.font.name = "Calibri"
        n.font.size = Pt(11)
        rpr = n.element.get_or_add_rPr()
        rf = rpr.find(qn("w:rFonts"))
        if rf is None:
            rf = OxmlElement("w:rFonts")
            rpr.insert(0, rf)
        for a in ("w:ascii", "w:hAnsi", "w:cs"):
            rf.set(qn(a), "Calibri" if a != "w:cs" else "Arial")
        n.paragraph_format.space_after = Pt(8)
        n.paragraph_format.line_spacing = 1.08
        for nm, size, color, before, after in (("Heading 1", 16, "2F5496", 12, 0),
                                               ("Heading 2", 13, "2F5496", 2, 0),
                                               ("Heading 3", 12, "1F3763", 2, 0)):
            h = st[nm]
            h.font.name = "Calibri Light"
            h.font.size = Pt(size)
            h.font.bold = False
            h.font.color.rgb = RGBColor.from_string(color)
            h.paragraph_format.space_before = Pt(before)
            h.paragraph_format.space_after = Pt(after)
            h.paragraph_format.keep_with_next = True
        for nm in ("Heading 4", "Heading 5", "Heading 6"):
            if nm in [s.name for s in st]:
                h = st[nm]
                h.font.size = Pt(11)
                h.font.bold = False
                h.font.italic = True
                h.font.color.rgb = RGBColor.from_string("2F5496")
        q = st["Quote"]
        q.font.italic = True
        q.font.color.rgb = RGBColor.from_string("404040")
        q.paragraph_format.alignment = 1
        q.paragraph_format.left_indent = Pt(43.2)
        q.paragraph_format.right_indent = Pt(43.2)
        for nm in ("Header", "Footer"):
            s = st[nm]
            s.font.size = Pt(10)
            s.paragraph_format.space_after = Pt(0)
            s.paragraph_format.line_spacing = 1.0
        self.d.core_properties.author = "Word Pro"

    def _setup_section(self):
        L = self.layout
        sec = self.d.sections[0]
        w, h = float(L["w"]), float(L["h"])
        sec.orientation = WD_ORIENT.LANDSCAPE if w > h else WD_ORIENT.PORTRAIT
        sec.page_width, sec.page_height = Mm(w), Mm(h)
        sec.top_margin, sec.bottom_margin = Mm(L["mt"]), Mm(L["mb"])
        sec.left_margin, sec.right_margin = Mm(L["ml"]), Mm(L["mr"])
        sec.header_distance = Mm(12.5)
        sec.footer_distance = Mm(12.5)
        # لون الصفحة
        bg = to_hex(L.get("bg"))
        if bg and bg != "FFFFFF":
            el = OxmlElement("w:background")
            el.set(qn("w:color"), bg)
            self.d.element.insert(0, el)
            settings = self.d.settings.element
            dbs = OxmlElement("w:displayBackgroundShape")
            zoom = settings.find(qn("w:zoom"))
            if zoom is not None:
                zoom.addnext(dbs)
            else:
                settings.insert(0, dbs)
        # حدود الصفحة
        b = L["border"]
        if b.get("on"):
            sect = sec._sectPr
            pg = OxmlElement("w:pgBorders")
            pg.set(qn("w:offsetFrom"), "page")
            style = {"solid": "single", "dashed": "dashed", "dotted": "dotted",
                     "double": "double"}.get(b.get("style"), "single")
            space = str(int(min(31, max(0, float(b.get("inset", 8)) * 2.8346))))
            for side in ("top", "left", "bottom", "right"):
                e = OxmlElement("w:" + side)
                e.set(qn("w:val"), style)
                e.set(qn("w:sz"), str(max(2, min(96, int(float(b.get("w", 1)) * 6)))))
                e.set(qn("w:space"), space)
                e.set(qn("w:color"), to_hex(b.get("color")) or "000000")
                pg.append(e)
            pgmar = sect.find(qn("w:pgMar"))
            if pgmar is not None:
                pgmar.addnext(pg)
            else:
                sect.append(pg)

    # ---------------------------------------------------------------- blocks
    def blocks(self, sink, parent, ctx):
        buf = []

        def flush():
            if not buf:
                return
            if any((isinstance(x, Tag)) or str(x).strip() for x in buf):
                p = self.new_par(sink)
                self.fill_par(p, buf, {}, self._dir_for(buf, None, ctx), ctx)
            buf.clear()

        for ch in list(parent.children):
            if isinstance(ch, NavigableString):
                if str(ch).strip() or buf:
                    buf.append(ch)
                continue
            if not isinstance(ch, Tag):
                continue
            cls = ch.get("class") or []
            if "pgsp" in cls:
                continue
            if ch.name in BLOCK_TAGS or "pbreak" in cls or "tbx" in cls:
                flush()
                self.block(sink, ch, ctx)
            else:
                buf.append(ch)
        flush()

    def new_par(self, sink):
        p = sink.par()
        if self.pbb:
            p.paragraph_format.page_break_before = True
            self.pbb = False
        return p

    def block(self, sink, el, ctx):
        cls = el.get("class") or []
        n = el.name
        if "pbreak" in cls:
            self.pbb = True
            return
        if "tbx" in cls:
            return self.textbox(sink, el, ctx)
        if n == "table":
            return self.table(sink, el, ctx)
        if n == "hr":
            p = self.new_par(sink)
            self._bottom_border(p)
            return
        if n in ("ul", "ol"):
            return self.list_(sink, el, ctx, 0)
        has_blk = any(isinstance(c, Tag) and (c.name in BLOCK_TAGS or "tbx" in (c.get("class") or []) or
                                              "pbreak" in (c.get("class") or []))
                      for c in el.children)
        if n == "div" and has_blk:
            return self.blocks(sink, el, ctx)
        if n == "li":
            return self.blocks(sink, el, ctx)
        p = self.new_par(sink)
        style = {"h1": "Heading 1", "h2": "Heading 2", "h3": "Heading 3", "h4": "Heading 4",
                 "h5": "Heading 5", "h6": "Heading 6", "blockquote": "Quote"}.get(n)
        if style:
            try:
                p.style = self.d.styles[style]
            except KeyError:
                pass
        if n == "pre":
            base = {"font": "Consolas"}
        else:
            base = {}
        self.fill_par(p, list(el.children), base, self._dir_for(el.children, el, ctx), ctx, el)

    def _dir_for(self, children, el, ctx):
        d = el.get("dir") if el is not None else None
        if d in ("rtl", "ltr"):
            return d
        if ctx.get("dir") in ("rtl", "ltr") and not _AR_RE.search(self._text_of(children)):
            return ctx["dir"]
        return detect_dir(self._text_of(children)) if (d == "auto" or d is None) else "ltr"

    @staticmethod
    def _text_of(children):
        out = []
        for c in children:
            out.append(c.get_text() if isinstance(c, Tag) else str(c))
        return "".join(out)

    def _bottom_border(self, p):
        ppr = p._p.get_or_add_pPr()
        bd = OxmlElement("w:pBdr")
        b = OxmlElement("w:bottom")
        for k, v in (("val", "single"), ("sz", "6"), ("space", "1"), ("color", "000000")):
            b.set(qn("w:" + k), v)
        bd.append(b)
        ppr.append(bd)

    # ------------------------------------------------------------- فقرة
    def fill_par(self, p, children, base_fmt, direction, ctx, el=None):
        pf = p.paragraph_format
        rtl = direction == "rtl"
        if rtl:
            ppr = p._p.get_or_add_pPr()
            bidi = OxmlElement("w:bidi")
            ppr.append(bidi)
            self._order_ppr(ppr)
        fmt = dict(base_fmt)
        if el is not None:
            st = parse_style(el.get("style"))
            ta = st.get("text-align")
            if ta in ("left", "right", "center", "justify"):
                if ta == "justify":
                    pf.alignment = 3
                elif ta == "center":
                    pf.alignment = 1
                else:
                    # في فقرات bidi يعني "left" في Word بداية السطر (اليمين)
                    vis = ta
                    if rtl:
                        vis = "right" if ta == "left" else "left"
                    pf.alignment = 0 if vis == "left" else 2
            ind = st.get("margin-inline-start") or st.get("margin-left")
            if ind and css_len_pt(ind):
                pf.left_indent = Pt(css_len_pt(ind))
            ind = st.get("margin-inline-end") or st.get("margin-right")
            if ind and css_len_pt(ind) and el.name != "blockquote":
                pf.right_indent = Pt(css_len_pt(ind))
            ti = st.get("text-indent")
            if ti and css_len_pt(ti):
                pf.first_line_indent = Pt(css_len_pt(ti))
            lh = st.get("line-height")
            if lh:
                try:
                    pf.line_spacing = max(0.5, min(5.0, float(lh) / 1.2))
                except ValueError:
                    v = css_len_pt(lh)
                    if v:
                        pf.line_spacing = Pt(v)
            sh = to_hex(st.get("background-color"))
            if sh:
                ppr = p._p.get_or_add_pPr()
                shd = OxmlElement("w:shd")
                shd.set(qn("w:val"), "clear")
                shd.set(qn("w:color"), "auto")
                shd.set(qn("w:fill"), sh)
                ppr.append(shd)
                self._order_ppr(ppr)
            fmt.update(self._fmt_from_style(st))
            if el.name in INLINE_FMT_TAGS:
                fmt.update(INLINE_FMT_TAGS[el.name])
            if el.name in ("h1", "h2", "h3", "h4", "h5", "h6", "blockquote"):
                pass
        if ctx.get("hf"):
            pass
        sub = dict(ctx)
        self.inline(p, children, fmt, rtl, ctx)
        return p

    @staticmethod
    def _order_ppr(ppr):
        """يعيد ترتيب عناصر w:pPr وفق المخطط حتى يقبله Word."""
        order = ["pStyle", "keepNext", "keepLines", "pageBreakBefore", "framePr", "widowControl",
                 "numPr", "suppressLineNumbers", "pBdr", "shd", "tabs", "suppressAutoHyphens",
                 "kinsoku", "wordWrap", "overflowPunct", "topLinePunct", "autoSpaceDE",
                 "autoSpaceDN", "bidi", "adjustRightInd", "snapToGrid", "spacing", "ind",
                 "contextualSpacing", "mirrorIndents", "suppressOverlap", "jc", "textDirection",
                 "textAlignment", "textboxTightWrap", "outlineLvl", "divId", "cnfStyle", "rPr",
                 "sectPr", "pPrChange"]
        kids = list(ppr)
        def key(e):
            t = e.tag.split("}")[1]
            return order.index(t) if t in order else 99
        kids.sort(key=key)
        for k in kids:
            ppr.remove(k)
        for k in kids:
            ppr.append(k)

    @staticmethod
    def _fmt_from_style(st):
        f = {}
        fw = st.get("font-weight", "")
        if fw == "bold" or (fw.isdigit() and int(fw) >= 600):
            f["b"] = True
        if st.get("font-style") == "italic":
            f["i"] = True
        td = st.get("text-decoration", "") + " " + st.get("text-decoration-line", "")
        if "underline" in td:
            f["u"] = True
        if "line-through" in td:
            f["s"] = True
        if st.get("font-family"):
            fam = st["font-family"].split(",")[0].strip().strip("'\"")
            if fam:
                f["font"] = fam
        if st.get("font-size"):
            v = css_len_pt(st["font-size"])
            if v:
                f["size"] = round(v * 2) / 2
        c = to_hex(st.get("color"))
        if c:
            f["color"] = c
        h = to_hex(st.get("background-color"))
        if h:
            f["hl"] = h
        va = st.get("vertical-align")
        if va == "sub":
            f["sub"] = True
        elif va == "super":
            f["sup"] = True
        return f

    # ------------------------------------------------------------- inline
    def inline(self, p, nodes, fmt, rtl, ctx, container=None, link=None):
        for ch in nodes:
            if isinstance(ch, NavigableString):
                t = str(ch).replace("\u200b", "").replace("\r", "")
                if t:
                    self.add_text(p, t, fmt, rtl, container)
                continue
            if not isinstance(ch, Tag):
                continue
            n = ch.name
            cls = ch.get("class") or []
            if "pgsp" in cls:
                continue
            if n == "br":
                r = self.new_run(p, container)
                r.add_break()
            elif n == "img":
                self.add_image(p, ch, container)
            elif "fld" in cls:
                self.add_field(p, ch.get("data-f", "page"), fmt, rtl, ch.get_text())
            elif "shp" in cls:
                continue
            elif n == "a":
                self.add_link(p, ch, fmt, rtl, ctx)
            elif n in ("ul", "ol", "table"):
                continue
            else:
                f2 = dict(fmt)
                if n in INLINE_FMT_TAGS:
                    f2.update(INLINE_FMT_TAGS[n])
                f2.update(self._fmt_from_style(parse_style(ch.get("style"))))
                self.inline(p, ch.children, f2, rtl, ctx, container)

    def new_run(self, p, container=None):
        if container is None:
            return p.add_run()
        r = OxmlElement("w:r")
        container.append(r)
        return Run(r, p)

    def style_run(self, run, fmt, text=""):
        f = run.font
        if fmt.get("b"):
            f.bold = True
        if fmt.get("i"):
            f.italic = True
        if fmt.get("u"):
            f.underline = True
        if fmt.get("s"):
            f.strike = True
        if fmt.get("sub"):
            f.subscript = True
        if fmt.get("sup"):
            f.superscript = True
        rpr = run._r.get_or_add_rPr()
        if fmt.get("font"):
            f.name = fmt["font"]
            rf = rpr.find(qn("w:rFonts"))
            for a in ("w:cs", "w:eastAsia"):
                rf.set(qn(a), fmt["font"])
        if fmt.get("size"):
            f.size = Pt(fmt["size"])
            if rpr.find(qn("w:szCs")) is None:
                e = OxmlElement("w:szCs")
                e.set(qn("w:val"), str(int(round(fmt["size"] * 2))))
                self._rpr_insert(rpr, e)
        if fmt.get("b") and rpr.find(qn("w:bCs")) is None:
            self._rpr_insert(rpr, OxmlElement("w:bCs"))
        if fmt.get("i") and rpr.find(qn("w:iCs")) is None:
            self._rpr_insert(rpr, OxmlElement("w:iCs"))
        if fmt.get("color"):
            f.color.rgb = RGBColor.from_string(fmt["color"])
        if fmt.get("hl"):
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), fmt["hl"])
            self._rpr_insert(rpr, shd)
        if has_arabic(text):
            self._rpr_insert(rpr, OxmlElement("w:rtl"))

    @staticmethod
    def _rpr_insert(rpr, el):
        order = ["rStyle", "rFonts", "b", "bCs", "i", "iCs", "caps", "smallCaps", "strike", "dstrike",
                 "outline", "shadow", "emboss", "imprint", "noProof", "snapToGrid", "vanish",
                 "webHidden", "color", "spacing", "w", "kern", "position", "sz", "szCs", "highlight",
                 "u", "effect", "bdr", "shd", "fitText", "vertAlign", "rtl", "cs", "em", "lang"]
        t = el.tag.split("}")[1]
        idx = order.index(t) if t in order else 99
        for k in list(rpr):
            kt = k.tag.split("}")[1]
            if (order.index(kt) if kt in order else 99) > idx:
                k.addprevious(el)
                return
        rpr.append(el)

    def add_text(self, p, text, fmt, rtl, container=None):
        r = self.new_run(p, container)
        r.text = text
        self.style_run(r, fmt, text)
        return r

    def add_link(self, p, a, fmt, rtl, ctx):
        href = a.get("href") or ""
        if not href:
            return self.inline(p, a.children, fmt, rtl, ctx)
        rid = p.part.relate_to(href, RT.HYPERLINK, is_external=True)
        h = OxmlElement("w:hyperlink")
        h.set(qn("r:id"), rid)
        h.set(qn("w:history"), "1")
        p._p.append(h)
        f2 = dict(fmt)
        f2.setdefault("color", "0563C1")
        f2["u"] = True
        self.inline(p, a.children, f2, rtl, ctx, container=h)

    def add_field(self, p, kind, fmt, rtl, cached):
        code = {"page": "PAGE", "pages": "NUMPAGES", "date": 'DATE \\@ "dd/MM/yyyy"'}.get(kind, "PAGE")
        def fc(t):
            r = p.add_run()
            e = OxmlElement("w:fldChar")
            e.set(qn("w:fldCharType"), t)
            r._r.append(e)
            return r
        fc("begin")
        r = p.add_run()
        it = OxmlElement("w:instrText")
        it.set(qn("xml:space"), "preserve")
        it.text = " %s " % code
        r._r.append(it)
        fc("separate")
        t = p.add_run(cached or "1")
        self.style_run(t, fmt)
        fc("end")

    def add_image(self, p, img, container=None):
        mime, data = _decode_data_uri(img.get("src"))
        if not data:
            return
        st = parse_style(img.get("style"))
        w = css_len_pt(st.get("width")) or (css_len_pt(img.get("width")) or None)
        h = css_len_pt(st.get("height")) or (css_len_pt(img.get("height")) or None)
        r = self.new_run(p, container)
        try:
            kw = {}
            if w:
                kw["width"] = Pt(w)
            if h:
                kw["height"] = Pt(h)
            r.add_picture(io.BytesIO(data), **kw)
        except Exception:
            pass

    # ------------------------------------------------------------- قوائم
    def list_(self, sink, el, ctx, level):
        kind = el.name
        base = "List Bullet" if kind == "ul" else "List Number"
        lvl = min(level, 2)
        sname = base if lvl == 0 else "%s %d" % (base, lvl + 1)
        try:
            style = self.d.styles[sname]
        except KeyError:
            style = self.d.styles[base]
        num_id = self._new_num(style) if kind == "ol" else None
        ldir = el.get("dir")
        for li in el.find_all("li", recursive=False):
            if "pgsp" in (li.get("class") or []):
                continue
            inl = []
            nested = []
            for c in li.children:
                if isinstance(c, Tag) and c.name in ("ul", "ol"):
                    nested.append(c)
                elif isinstance(c, Tag) and c.name in ("p", "div") and not nested:
                    inl.extend(list(c.children))
                else:
                    inl.append(c)
            p = self.new_par(sink)
            p.style = style
            if num_id is not None:
                numpr = p._p.get_or_add_pPr().get_or_add_numPr()
                numpr.get_or_add_numId().val = num_id
            d = li.get("dir") if li.get("dir") in ("rtl", "ltr") else (ldir if ldir in ("rtl", "ltr") else None)
            if d is None:
                d = detect_dir(self._text_of(inl))
            fake = li
            self.fill_par(p, inl, {}, d, ctx, li)
            if level >= 3:
                p.paragraph_format.left_indent = Pt(36 * (level + 1))
            for nl in nested:
                self.list_(sink, nl, ctx, level + 1)

    def _new_num(self, style):
        """نسخة ترقيم جديدة تبدأ من 1 لكل قائمة رقمية."""
        try:
            ppr = style.element.pPr
            old = ppr.numPr.numId.val
            numbering = self.d.part.numbering_part.element
            absid = None
            for num in numbering.findall(qn("w:num")):
                if int(num.get(qn("w:numId"))) == int(old):
                    absid = num.find(qn("w:abstractNumId")).get(qn("w:val"))
            if absid is None:
                return None
            new = numbering.add_num(int(absid))
            ov = new.add_lvlOverride(ilvl=0)
            ov.add_startOverride(1)
            return new.numId
        except Exception:
            return None

    # ------------------------------------------------------------- جداول
    def table(self, sink, el, ctx):
        if self.pbb:                      # الجدول لا يقبل page_break_before
            p = sink.par()
            p.paragraph_format.page_break_before = True
            self.pbb = False
        rows = [tr for tr in el.find_all("tr") if tr.find_parent("table") is el]
        rows = [r for r in rows if "pgsp" not in (r.get("class") or [])]
        if not rows:
            return
        cellsets = []
        ncols = 1
        for tr in rows:
            cs = [c for c in tr.find_all(["td", "th"], recursive=False)]
            cellsets.append(cs)
            ncols = max(ncols, sum(max(1, int(c.get("colspan", 1) or 1)) for c in cs))
        cw = float(ctx.get("cw", 160))
        # عرض الجدول وموضعه وأعمدته كما ضبطها المستخدم بالسحب
        tst = parse_style(el.get("style"))
        PX = 25.4 / 96.0
        twpx = css_len_pt(tst.get("width"))
        tw_mm = min(cw, twpx / 2.8346) if twpx else cw
        tw_mm = max(10.0, tw_mm)
        cols_mm = None
        cg = el.find("colgroup", recursive=False)
        if cg is not None:
            ws = [css_len_pt(c.get("style") and parse_style(c.get("style")).get("width")) for c in cg.find_all("col")]
            if len(ws) == ncols and all(ws):
                tot = float(sum(ws))
                cols_mm = [tw_mm * w / tot for w in ws]
        if not cols_mm:
            cols_mm = [tw_mm / ncols] * ncols
        colw = tw_mm / ncols
        t = sink.table(len(rows), ncols, tw_mm)
        cls = el.get("class") or []
        if "nb" not in cls:
            try:
                t.style = self.d.styles["Table Grid"]
            except KeyError:
                pass
        t.autofit = False
        tblPr = t._tbl.tblPr
        if el.get("dir") == "rtl":
            tblPr.append(OxmlElement("w:bidiVisual"))
        for row in t.rows:
            for ci_, c in enumerate(row.cells):
                c.width = Mm(cols_mm[min(ci_, ncols - 1)])
        try:
            for gi, gc in enumerate(t._tbl.tblGrid.findall(qn("w:gridCol"))):
                gc.set(qn("w:w"), str(int(cols_mm[min(gi, ncols - 1)] * 56.693)))
            tw_el = tblPr.find(qn("w:tblW"))
            if tw_el is None:
                tw_el = OxmlElement("w:tblW")
                tblPr.append(tw_el)
            tw_el.set(qn("w:type"), "dxa")
            tw_el.set(qn("w:w"), str(int(tw_mm * 56.693)))
            ml_s, mr_s = (tst.get("margin-left") or "").strip(), (tst.get("margin-right") or "").strip()
            for old in tblPr.findall(qn("w:jc")) + tblPr.findall(qn("w:tblInd")):
                tblPr.remove(old)
            if ml_s == "auto" and mr_s == "auto":
                jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "center"); tblPr.append(jc)
            elif ml_s == "auto":
                jc = OxmlElement("w:jc"); jc.set(qn("w:val"), "left" if el.get("dir") == "rtl" else "right")
                tblPr.append(jc)
            elif ml_s:
                mlp = css_len_pt(ml_s) or 0
                if mlp > 1:
                    ind = OxmlElement("w:tblInd")
                    ind.set(qn("w:w"), str(int(mlp * 20)))
                    ind.set(qn("w:type"), "dxa")
                    tblPr.append(ind)
        except Exception:
            pass
        occ = [[False] * ncols for _ in rows]
        for ri, cs in enumerate(cellsets):
            ci = 0
            for c in cs:
                while ci < ncols and occ[ri][ci]:
                    ci += 1
                if ci >= ncols:
                    break
                span = max(1, min(ncols - ci, int(c.get("colspan", 1) or 1)))
                rspan = max(1, min(len(rows) - ri, int(c.get("rowspan", 1) or 1)))
                for rr in range(ri, ri + rspan):
                    for cc in range(ci, ci + span):
                        occ[rr][cc] = True
                cell = t.cell(ri, ci)
                if span > 1 or rspan > 1:
                    cell = cell.merge(t.cell(ri + rspan - 1, ci + span - 1))
                self.fill_cell(cell, c, ctx, colw * span, el, "grayhead" in cls and ri == 0)
                ci += span
        # فقرة فاصلة بعد الجدول إذا كان الأخير في الحاوية
        # (Word يحتاج فقرة بعد الجدول؛ تتم إضافتها عند الحاجة في blocks/خلية)

    def fill_cell(self, cell, c, ctx, width_mm, table_el, head):
        st = parse_style(c.get("style"))
        bg = to_hex(st.get("background-color")) or ("D9D9D9" if head else None)
        if bg:
            tcPr = cell._tc.get_or_add_tcPr()
            shd = OxmlElement("w:shd")
            shd.set(qn("w:val"), "clear")
            shd.set(qn("w:color"), "auto")
            shd.set(qn("w:fill"), bg)
            tcPr.append(shd)
        sub = {"cw": max(10, width_mm - 4), "dir": table_el.get("dir") or ctx.get("dir"), "hf": ctx.get("hf")}
        sink = _Sink(cell, reuse_first=True)
        saved = self.pbb
        self.pbb = False
        self.blocks(sink, c, sub)
        self.pbb = saved
        if sink._reuse or sink.last_is_table():
            cell.add_paragraph()
        if head:
            for p in cell.paragraphs:
                for r in p.runs:
                    r.font.bold = True

    def textbox(self, sink, el, ctx):
        """مربع النص يُحفظ كجدول من خلية واحدة بحدود."""
        st = parse_style(el.get("style"))
        wpx = css_len_pt(st.get("width")) or 180
        wmm = max(20, min(float(ctx.get("cw", 160)), wpx * 0.3528))
        t = sink.table(1, 1, wmm)
        try:
            t.style = self.d.styles["Table Grid"]
        except KeyError:
            pass
        t.autofit = False
        t.cell(0, 0).width = Mm(wmm)
        inner = el.find(class_="tbx-in") or el
        cell = t.cell(0, 0)
        sub = {"cw": wmm - 4, "dir": ctx.get("dir"), "hf": ctx.get("hf")}
        s2 = _Sink(cell, reuse_first=True)
        self.blocks(s2, inner, sub)
        if s2._reuse or s2.last_is_table():
            cell.add_paragraph()


def docx_save(path, doc):
    """يحفظ مستند المحرر إلى ملف .docx."""
    d = DocxWriter(doc).build()
    d.save(path)


# ===========================================================================
#  (2)  DOCX  ->  HTML المحرر
# ===========================================================================
def _esc(t):
    return _html.escape(t, quote=False)


def _run_css(run):
    """يحوّل تنسيق Run في docx إلى (فتح وسوم، إغلاق وسوم، style)."""
    f = run.font
    css = []
    if f.name:
        css.append("font-family:'%s'" % f.name.replace("'", ""))
    if f.size:
        css.append("font-size:%spt" % (round(f.size.pt * 2) / 2))
    try:
        if f.color is not None and f.color.type is not None and f.color.rgb is not None:
            css.append("color:#%s" % str(f.color.rgb))
    except Exception:
        pass
    shd = run._r.rPr.find(qn("w:shd")) if run._r.rPr is not None else None
    if shd is not None and shd.get(qn("w:fill")) not in (None, "auto"):
        css.append("background-color:#%s" % shd.get(qn("w:fill")))
    else:
        hl = run._r.rPr.find(qn("w:highlight")) if run._r.rPr is not None else None
        if hl is not None:
            m = {"yellow": "#FFFF00", "green": "#00FF00", "cyan": "#00FFFF", "magenta": "#FF00FF",
                 "blue": "#0000FF", "red": "#FF0000", "lightGray": "#D3D3D3"}
            css.append("background-color:%s" % m.get(hl.get(qn("w:val")), "#FFFF00"))
    open_t, close_t = "", ""
    for flag, tag in ((f.bold, "b"), (f.italic, "i"), (f.underline, "u"), (f.strike, "s"),
                      (f.subscript, "sub"), (f.superscript, "sup")):
        if flag:
            open_t += "<%s>" % tag
            close_t = "</%s>" % tag + close_t
    return open_t, close_t, ";".join(css)


class DocxReader:
    def __init__(self, path):
        self.d = Document(path)
        self.sec = self.d.sections[0]

    # ------------------------------------------------------------------
    def read(self):
        sec = self.sec
        w = round(sec.page_width.mm, 1) if sec.page_width else 210
        h = round(sec.page_height.mm, 1) if sec.page_height else 297
        lay = json.loads(json.dumps(DEFAULT_LAYOUT))
        lay.update({"w": w, "h": h,
                    "mt": round(sec.top_margin.mm, 1) if sec.top_margin is not None else 25.4,
                    "mb": round(sec.bottom_margin.mm, 1) if sec.bottom_margin is not None else 25.4,
                    "ml": round(sec.left_margin.mm, 1) if sec.left_margin is not None else 25.4,
                    "mr": round(sec.right_margin.mm, 1) if sec.right_margin is not None else 25.4})
        lay["orient"] = "landscape" if w > h else "portrait"
        lay["paper"] = self._paper_name(w, h)
        bg = self.d.element.find(qn("w:background"))
        if bg is not None and bg.get(qn("w:color")) not in (None, "auto"):
            lay["bg"] = "#" + bg.get(qn("w:color"))
        pgb = sec._sectPr.find(qn("w:pgBorders"))
        if pgb is not None:
            top = pgb.find(qn("w:top"))
            if top is not None:
                val = top.get(qn("w:val"))
                lay["border"] = {
                    "on": True,
                    "style": {"dashed": "dashed", "dotted": "dotted", "double": "double"}.get(val, "solid"),
                    "w": max(1, round(int(top.get(qn("w:sz"), "6")) / 6)),
                    "color": "#" + (top.get(qn("w:color")) if top.get(qn("w:color")) not in (None, "auto") else "000000"),
                    "inset": round(int(top.get(qn("w:space"), "24")) / 2.8346) or 8}
        body = self.container(self.d.element.body, self.d)
        hdr = ftr = ""
        try:
            if not sec.header.is_linked_to_previous:
                hdr = self.container(sec.header._element, sec.header)
            if not sec.footer.is_linked_to_previous:
                ftr = self.container(sec.footer._element, sec.footer)
        except Exception:
            pass
        if not re.sub(r"<[^>]+>|\s|&#8203;|\u200b", "", hdr) and "data-f" not in hdr:
            hdr = ""
        if not re.sub(r"<[^>]+>|\s|&#8203;|\u200b", "", ftr) and "data-f" not in ftr:
            ftr = ""
        return {"body": body or EMPTY_P, "hdr": hdr, "ftr": ftr, "layout": lay}

    @staticmethod
    def _paper_name(w, h):
        a, b = sorted((w, h))
        for n, (pw, ph) in {"A4": (210, 297), "A3": (297, 420), "A5": (148, 210),
                            "Letter": (215.9, 279.4), "Legal": (215.9, 355.6)}.items():
            if abs(a - pw) < 2 and abs(b - ph) < 2:
                return n
        return "A4"

    # ------------------------------------------------------------------
    def container(self, element, parent):
        """يحوّل أبناء (فقرات/جداول) حاوية إلى HTML مع تجميع عناصر القوائم."""
        from docx.table import Table
        from docx.text.paragraph import Paragraph
        out = []
        cur_list = None            # (kind, [html_items])
        for ch in element.iterchildren():
            if ch.tag == qn("w:p"):
                p = Paragraph(ch, parent)
                kind = self._list_kind(p)
                if kind:
                    if cur_list is None or cur_list[0] != kind:
                        if cur_list:
                            out.append(self._close_list(cur_list))
                        cur_list = (kind, [])
                    cur_list[1].append(self._li(p))
                    continue
                if cur_list:
                    out.append(self._close_list(cur_list))
                    cur_list = None
                out.append(self.paragraph(p))
            elif ch.tag == qn("w:tbl"):
                if cur_list:
                    out.append(self._close_list(cur_list))
                    cur_list = None
                out.append(self.table(Table(ch, parent)))
        if cur_list:
            out.append(self._close_list(cur_list))
        return "".join(out)

    @staticmethod
    def _close_list(cl):
        kind, items = cl
        first = items[0]
        d = re.search(r'dir="(rtl|ltr)"', first)
        return "<%s%s>%s</%s>" % (kind, ' dir="%s"' % d.group(1) if d else "", "".join(items), kind)

    @staticmethod
    def _list_kind(p):
        sn = (p.style.name if p.style is not None else "") or ""
        if "List Bullet" in sn:
            return "ul"
        if "List Number" in sn:
            return "ol"
        ppr = p._p.pPr
        if ppr is not None and ppr.numPr is not None and ppr.numPr.numId is not None and ppr.numPr.numId.val:
            return "ol" if "Number" in sn else "ul"
        return None

    # ------------------------------------------------------------------
    def _pstyle(self, p):
        """CSS الفقرة + اتجاهها."""
        pf = p.paragraph_format
        ppr = p._p.pPr
        rtl = ppr is not None and ppr.find(qn("w:bidi")) is not None
        css = []
        al = pf.alignment
        if al is not None:
            v = int(al)
            if v == 1:
                css.append("text-align:center")
            elif v == 3:
                css.append("text-align:justify")
            elif v in (0, 2):
                vis = "left" if v == 0 else "right"
                if rtl:
                    vis = "right" if vis == "left" else "left"
                css.append("text-align:" + vis)
        if pf.left_indent is not None and pf.left_indent.pt:
            css.append("margin-inline-start:%.1fpt" % pf.left_indent.pt)
        if pf.right_indent is not None and pf.right_indent.pt:
            css.append("margin-inline-end:%.1fpt" % pf.right_indent.pt)
        if pf.first_line_indent is not None and pf.first_line_indent.pt:
            css.append("text-indent:%.1fpt" % pf.first_line_indent.pt)
        ls = pf.line_spacing
        if isinstance(ls, float):
            css.append("line-height:%.3f" % (ls * 1.2))
        if ppr is not None:
            shd = ppr.find(qn("w:shd"))
            if shd is not None and shd.get(qn("w:fill")) not in (None, "auto"):
                css.append("background-color:#" + shd.get(qn("w:fill")))
        return rtl, ";".join(css)

    def inline_html(self, p):
        parts = []
        for ch in p._p.iterchildren():
            t = ch.tag
            if t == qn("w:r"):
                parts.append(self.run_html(ch, p))
            elif t == qn("w:hyperlink"):
                rid = ch.get(qn("r:id"))
                href = ""
                try:
                    href = p.part.rels[rid].target_ref if rid else ""
                except Exception:
                    href = ""
                inner = "".join(self.run_html(r, p) for r in ch.findall(qn("w:r")))
                parts.append('<a href="%s">%s</a>' % (_html.escape(href, quote=True), inner) if href else inner)
        return self._merge_fields("".join(parts))

    def _merge_fields(self, h):
        return h

    def run_html(self, r_el, p):
        run = Run(r_el, p)
        # حقول (PAGE / NUMPAGES) تُكتشف عبر instrText
        instr = r_el.find(qn("w:instrText"))
        if instr is not None:
            txt = (instr.text or "").upper()
            self._pending_field = "pages" if "NUMPAGES" in txt else ("date" if "DATE" in txt else "page")
            return ""
        fc = r_el.find(qn("w:fldChar"))
        if fc is not None:
            typ = fc.get(qn("w:fldCharType"))
            if typ == "separate":
                self._in_field = True
                return ""
            if typ == "end":
                self._in_field = False
                self._pending_field = None
                return ""
            if typ == "begin":
                self._in_field = False
                self._pending_field = None
                return ""
        pend = getattr(self, "_pending_field", None)
        if pend and getattr(self, "_in_field", False):
            if r_el.find(qn("w:t")) is not None:
                self._pending_field = None
                return '<span class="fld" data-f="%s" contenteditable="false">%s</span>&#8203;' % (
                    pend, _esc(run.text or "1"))
            return ""
        out = []
        for c in r_el:
            if c.tag == qn("w:t"):
                out.append(_esc(c.text or ""))
            elif c.tag == qn("w:tab"):
                out.append("\t")
            elif c.tag == qn("w:br"):
                typ = c.get(qn("w:type"))
                out.append("<br>" if typ in (None, "textWrapping") else "")
                if typ == "page":
                    out.append("\x00PB\x00")
            elif c.tag == qn("w:drawing"):
                out.append(self.image_html(c, p))
        text = "".join(out)
        if not text:
            return ""
        o, cl, css = _run_css(run)
        if css:
            return '<span style="%s">%s%s%s</span>' % (css, o, text, cl)
        return o + text + cl

    def image_html(self, drawing, p):
        try:
            blip = drawing.find(".//" + qn("a:blip"))
            rid = blip.get(qn("r:embed"))
            part = p.part.related_parts[rid]
            mime = getattr(part, "content_type", "image/png")
            data = base64.b64encode(part.blob).decode("ascii")
            ext = drawing.find(".//" + qn("wp:extent"))
            w = int(ext.get("cx")) / 9525.0
            h = int(ext.get("cy")) / 9525.0
            return '<img src="data:%s;base64,%s" style="width:%dpx;height:%dpx">' % (mime, data, round(w), round(h))
        except Exception:
            return ""

    def paragraph(self, p):
        self._in_field = False
        self._pending_field = None
        rtl, css = self._pstyle(p)
        inner = self.inline_html(p)
        sn = (p.style.name if p.style is not None else "") or ""
        tag = {"Heading 1": "h1", "Heading 2": "h2", "Heading 3": "h3", "Heading 4": "h4",
               "Heading 5": "h5", "Heading 6": "h6", "Title": "h1", "Subtitle": "h2",
               "Quote": "blockquote", "Intense Quote": "blockquote"}.get(sn, "p")
        pb = p.paragraph_format.page_break_before
        pre = '<div class="pbreak" contenteditable="false" data-label="فاصل صفحات"></div>' if pb else ""
        dattr = ' dir="%s"' % ("rtl" if rtl else "auto")
        if not inner.strip() or inner == "":
            inner = "<br>"
        # فاصل صفحات داخل الفقرة
        if "\x00PB\x00" in inner:
            segs = inner.split("\x00PB\x00")
            htmls = []
            for i, sg in enumerate(segs):
                htmls.append('<%s%s%s>%s</%s>' % (tag, dattr, ' style="%s"' % css if css else "", sg or "<br>", tag))
            return pre + '<div class="pbreak" contenteditable="false" data-label="فاصل صفحات"></div>'.join(htmls)
        return '%s<%s%s%s>%s</%s>' % (pre, tag, dattr, ' style="%s"' % css if css else "", inner, tag)

    def _li(self, p):
        self._in_field = False
        self._pending_field = None
        rtl, css = self._pstyle(p)
        inner = self.inline_html(p) or "<br>"
        # القوائم تتحكم بالمسافة البادئة بنفسها
        css = re.sub(r"margin-inline-(start|end):[^;]*;?", "", css).strip(";")
        return '<li dir="%s"%s>%s</li>' % ("rtl" if rtl else "auto", ' style="%s"' % css if css else "", inner)

    # ------------------------------------------------------------------
    def table(self, t):
        from docx.table import _Cell
        rtl = t._tbl.tblPr is not None and t._tbl.tblPr.find(qn("w:bidiVisual")) is not None
        rows_html = []
        trs = t._tbl.findall(qn("w:tr"))
        # عدد الصفوف لكل دمج رأسي
        vspan = {}
        for ri, tr in enumerate(trs):
            ci = 0
            for tc in tr.findall(qn("w:tc")):
                pr = tc.tcPr
                gs = 1
                vm = None
                if pr is not None:
                    g = pr.find(qn("w:gridSpan"))
                    gs = int(g.get(qn("w:val"))) if g is not None else 1
                    v = pr.find(qn("w:vMerge"))
                    if v is not None:
                        vm = v.get(qn("w:val")) or "continue"
                if vm == "restart":
                    vspan[(ri, ci)] = 1
                    k = ri + 1
                    while k < len(trs):
                        found = False
                        cj = 0
                        for tc2 in trs[k].findall(qn("w:tc")):
                            pr2 = tc2.tcPr
                            g2 = pr2.find(qn("w:gridSpan")) if pr2 is not None else None
                            gs2 = int(g2.get(qn("w:val"))) if g2 is not None else 1
                            v2 = pr2.find(qn("w:vMerge")) if pr2 is not None else None
                            if cj == ci and v2 is not None and (v2.get(qn("w:val")) in (None, "continue")):
                                found = True
                            cj += gs2
                        if not found:
                            break
                        vspan[(ri, ci)] += 1
                        k += 1
                ci += gs
        for ri, tr in enumerate(trs):
            cells = []
            ci = 0
            for tc in tr.findall(qn("w:tc")):
                pr = tc.tcPr
                gs = 1
                vm = None
                fill = None
                if pr is not None:
                    g = pr.find(qn("w:gridSpan"))
                    gs = int(g.get(qn("w:val"))) if g is not None else 1
                    v = pr.find(qn("w:vMerge"))
                    if v is not None:
                        vm = v.get(qn("w:val")) or "continue"
                    shd = pr.find(qn("w:shd"))
                    if shd is not None and shd.get(qn("w:fill")) not in (None, "auto"):
                        fill = shd.get(qn("w:fill"))
                if vm == "continue":
                    ci += gs
                    continue
                inner = self.container(tc, _Cell(tc, t)) or "<p dir=\"auto\"><br></p>"
                attrs = ' dir="auto"'
                if gs > 1:
                    attrs += ' colspan="%d"' % gs
                if vm == "restart":
                    attrs += ' rowspan="%d"' % vspan.get((ri, ci), 1)
                if fill:
                    attrs += ' style="background-color:#%s"' % fill
                cells.append("<td%s>%s</td>" % (attrs, inner))
                ci += gs
            rows_html.append("<tr>%s</tr>" % "".join(cells))
        no_border = t.style is None or "Grid" not in (t.style.name or "")
        cls = "wt nb" if no_border and not self._has_borders(t) else "wt"
        extra = ""
        cgh = ""
        try:
            pr = t._tbl.tblPr
            sec_w = (int(self.sec.page_width) - int(self.sec.left_margin) - int(self.sec.right_margin)) / 36000.0 if self.sec.page_width else 160
            cw_px = sec_w / 0.264583
            grid = [int(g.get(qn("w:w"))) for g in t._tbl.tblGrid.findall(qn("w:gridCol")) if g.get(qn("w:w"))]
            gtot = float(sum(grid)) if grid else 0
            twe = pr.find(qn("w:tblW")) if pr is not None else None
            wpx = None
            if twe is not None and twe.get(qn("w:type")) == "dxa" and twe.get(qn("w:w")):
                wpx = int(twe.get(qn("w:w"))) / 56.693 / 0.264583
            elif gtot:
                wpx = gtot / 56.693 / 0.264583
            st = []
            if wpx and wpx < cw_px - 3:
                st.append("width:%dpx" % round(wpx))
                jc = pr.find(qn("w:jc")) if pr is not None else None
                jv = jc.get(qn("w:val")) if jc is not None else None
                ind = pr.find(qn("w:tblInd")) if pr is not None else None
                if jv == "center":
                    st.append("margin-left:auto;margin-right:auto")
                elif jv in ("right", "end") and not rtl or (jv in ("left", "start") and rtl):
                    st.append("margin-left:auto;margin-right:0px")
                elif ind is not None and ind.get(qn("w:w")):
                    st.append("margin-left:%dpx" % round(int(ind.get(qn("w:w"))) / 15.0))
                if len(grid) == ncols_of(trs) and gtot:
                    cgh = "<colgroup>%s</colgroup>" % "".join(
                        '<col style="width:%.1fpx">' % (wpx * g / gtot) for g in grid)
            if st:
                extra = ' style="%s"' % ";".join(st)
        except Exception:
            extra = ""
            cgh = ""
        return '<table class="%s"%s%s>%s<tbody>%s</tbody></table>' % (
            cls, ' dir="rtl"' if rtl else "", extra, cgh, "".join(rows_html))

    @staticmethod
    def _has_borders(t):
        pr = t._tbl.tblPr
        return pr is not None and pr.find(qn("w:tblBorders")) is not None


def ncols_of(trs):
    n = 1
    for tr in trs:
        m = 0
        for tc in tr.findall(qn("w:tc")):
            g = tc.tcPr.find(qn("w:gridSpan")) if tc.tcPr is not None else None
            m += int(g.get(qn("w:val"))) if g is not None else 1
        n = max(n, m)
    return n


def docx_open(path):
    """يقرأ ملف .docx ويعيد مستند المحرر."""
    return DocxReader(path).read()


# ===========================================================================
#  (3)  HTML
# ===========================================================================
SAFE_TAGS = {"p", "div", "span", "b", "i", "u", "s", "strike", "strong", "em", "a", "br", "ul", "ol", "li",
             "h1", "h2", "h3", "h4", "h5", "h6", "table", "tbody", "thead", "tr", "td", "th", "img",
             "sub", "sup", "blockquote", "pre", "hr"}
DROP_TAGS = {"script", "style", "meta", "link", "title", "head", "iframe", "object", "embed", "form",
             "input", "button", "svg", "noscript"}
OK_CSS = {"font-family", "font-size", "color", "background-color", "font-weight", "font-style",
          "text-decoration", "text-align", "direction"}


def _read_text(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "utf-16", "cp1256", "cp1252"):
        try:
            return raw.decode(enc)
        except (UnicodeDecodeError, UnicodeError):
            continue
    return raw.decode("utf-8", "replace")


def sanitize_html(markup):
    """تنظيف HTML خارجي: يزيل السكربتات والخصائص الخطرة ويُبقي التنسيق الآمن."""
    soup = BeautifulSoup(markup, "html.parser")
    for t in soup.find_all(list(DROP_TAGS)):
        t.decompose()
    for el in list(soup.find_all(True)):
        if el.name not in SAFE_TAGS:
            el.unwrap()
            continue
        keep = {}
        if el.name == "a" and (el.get("href") or "").strip().lower().startswith(("http:", "https:", "mailto:")):
            keep["href"] = el["href"]
        if el.name == "img" and (el.get("src") or "").startswith("data:image/"):
            keep["src"] = el["src"]
        if el.name == "img" and "src" not in keep:
            el.decompose()
            continue
        if el.name in ("td", "th"):
            for k in ("colspan", "rowspan"):
                if el.get(k):
                    keep[k] = el[k]
        if el.get("dir") in ("rtl", "ltr", "auto"):
            keep["dir"] = el["dir"]
        if el.get("class") and el.name in ("table", "span", "div"):
            allowed = [c for c in el["class"] if c in ("wt", "nb", "grayhead", "pbreak", "fld", "tbx", "tbx-in", "shp")]
            if allowed:
                keep["class"] = " ".join(allowed)
        if el.get("data-f"):
            keep["data-f"] = el["data-f"]
        if el.get("data-label"):
            keep["data-label"] = el["data-label"]
        if el.get("style"):
            ok = []
            for k, v in parse_style(el["style"]).items():
                if k in OK_CSS and not re.search(r"url\(|expression|javascript", v, re.I):
                    ok.append("%s:%s" % (k, v))
            if ok:
                keep["style"] = ";".join(ok)
        el.attrs = keep
        if el.name == "table" and "wt" not in (el.get("class") or "").split():
            el["class"] = ((el.get("class") or "") + " wt").strip()
    return soup


def html_open(path):
    """يفتح ملف HTML ويحوّله إلى مستند المحرر."""
    text = _read_text(path)
    soup = sanitize_html(text)
    root = soup.body if soup.body else soup
    # ضمّ العقد النصية السائبة داخل فقرات
    wrapped = BeautifulSoup("", "html.parser")
    buf = []

    def flush():
        if buf and any((isinstance(x, Tag) or str(x).strip()) for x in buf):
            p = wrapped.new_tag("p", dir="auto")
            for x in buf:
                p.append(x.extract() if hasattr(x, "extract") else x)
            wrapped.append(p)
        buf.clear()

    blocks = {"p", "div", "h1", "h2", "h3", "h4", "h5", "h6", "ul", "ol", "table", "blockquote", "pre", "hr"}
    for ch in list(root.children):
        if isinstance(ch, Tag) and ch.name in blocks:
            flush()
            wrapped.append(ch.extract())
        else:
            buf.append(ch)
    flush()
    body = str(wrapped) or EMPTY_P
    for tg in ("p", "h1", "h2", "h3", "h4", "h5", "h6", "li", "blockquote"):
        body = re.sub(r"<%s(?![^>]*\bdir=)" % tg, "<%s dir=\"auto\"" % tg, body)
    doc = new_doc()
    doc["body"] = body
    return doc


def html_save(path, doc):
    """يحفظ المستند كصفحة HTML مستقلة (الأشكال تُحفظ كـ SVG)."""
    lay = doc.get("layout") or {}
    body = doc.get("body") or EMPTY_P
    body = re.sub(r'<div class="pbreak"[^>]*></div>', '<hr style="page-break-after:always">', body)
    hdr, ftr = doc.get("hdr") or "", doc.get("ftr") or ""
    w = lay.get("w", 210)
    page = ("<!DOCTYPE html>\n<html><head><meta charset=\"utf-8\"><title>Word Pro</title>\n<style>\n"
            "body{background:#e6e6e6;font-family:Calibri,'Segoe UI',Tahoma,Arial,sans-serif;font-size:11pt}\n"
            ".page{background:%s;width:%smm;margin:20px auto;padding:%smm %smm %smm %smm;"
            "box-shadow:0 0 6px rgba(0,0,0,.3);box-sizing:border-box;white-space:pre-wrap}\n"
            "p{margin:0 0 8pt;line-height:1.32}h1{font:16pt 'Calibri Light',Calibri,sans-serif;color:#2F5496}"
            "h2{font:13pt 'Calibri Light',Calibri,sans-serif;color:#2F5496}h3{font:12pt 'Calibri Light',Calibri,sans-serif;color:#1F3763}\n"
            "table.wt{border-collapse:collapse;width:100%%}table.wt td{border:1px solid #000;padding:2px 5pt}"
            "table.wt.nb td{border:none}\n.hdr,.ftr{font-size:10pt;color:#404040}\n"
            "blockquote{font-style:italic;text-align:center;margin:10pt 43pt}\n@media print{body{background:#fff}.page{box-shadow:none;margin:0}}\n"
            "</style></head><body><div class=\"page\">%s%s%s</div></body></html>") % (
        lay.get("bg", "#fff"), w, lay.get("mt", 25.4), lay.get("mr", 25.4), lay.get("mb", 25.4),
        lay.get("ml", 25.4),
        '<div class="hdr">%s</div>' % hdr if hdr else "", body,
        '<div class="ftr">%s</div>' % ftr if ftr else "")
    with open(path, "w", encoding="utf-8") as f:
        f.write(page)


# ===========================================================================
#  (4)  واجهة موحّدة + الملفات الأخيرة
# ===========================================================================
def open_any(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".docx":
        return docx_open(path)
    if ext in (".html", ".htm", ".xhtml"):
        return html_open(path)
    if ext in (".txt", ".md"):
        txt = _read_text(path)
        doc = new_doc()
        doc["body"] = "".join('<p dir="auto">%s</p>' % (_esc(l) or "<br>") for l in txt.splitlines()) or EMPTY_P
        return doc
    raise ValueError("صيغة غير مدعومة: " + ext)


def save_any(path, doc):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".html", ".htm"):
        return html_save(path, doc)
    return docx_save(path, doc)


class RecentFiles:
    """قائمة آخر الملفات المفتوحة (حتى 12 ملفاً) محفوظة في إعدادات التطبيق."""
    MAX = 12

    def __init__(self):
        self.s = QSettings("WordPro", "WordPro") if QSettings else None
        self._mem = []

    def items(self):
        lst = self.s.value("recent", [], type=list) if self.s else self._mem
        return [p for p in lst if isinstance(p, str) and os.path.exists(p)]

    def add(self, path):
        path = os.path.abspath(path)
        lst = [p for p in self.items() if os.path.normcase(p) != os.path.normcase(path)]
        lst.insert(0, path)
        lst = lst[:self.MAX]
        if self.s:
            self.s.setValue("recent", lst)
        else:
            self._mem = lst

    def clear(self):
        if self.s:
            self.s.setValue("recent", [])
        self._mem = []
