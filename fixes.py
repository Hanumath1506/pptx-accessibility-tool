"""Accessibility fixes that need no AI. Works on an open python-pptx Presentation."""
import hashlib, heapq, io, re
from collections import defaultdict
from copy import deepcopy
from urllib.parse import unquote, urlparse

from lxml import etree
from PIL import Image
from pptx.enum.shapes import PP_PLACEHOLDER
from pptx.shapes.autoshape import Shape
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.ns import qn

DECOR_NS = "http://schemas.microsoft.com/office/drawing/2017/decorative"
DECOR_URI = "{C183D7F6-B498-43B3-948B-1728B52AA6E4}"
URL_RE = re.compile(r'(?:https?://|www\.)[^\s<>"\u201c\u201d\[\]{}|\\^`]+', re.I)
VAGUE_LINKS = {"click here", "here", "link", "this link", "read more", "more", "click", "this"}
PENDING = object()
SMALL_PRINT = (PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER)


# ---------- small helpers ----------
def clean(s):
    return re.sub(r"\s+", " ", (s or "").replace("\x0b", " ")).strip()


def same_address(shown, target):
    """Does the address written on the slide match where the link really goes?"""
    def norm(u):
        u = unquote(u).lower().strip()
        u = re.sub(r"^(https?://)?(www\.|m\.)?", "", u)
        video = re.match(r"(?:youtu\.be/|youtube\.com/(?:watch\?(?:.*&)?v=|shorts/))([\w-]+)", u)
        return "youtube:" + video.group(1) if video else u.split("#")[0].rstrip("/")
    a, b = norm(shown), norm(target)
    return b.startswith(a) or a.startswith(b)


def text_of(el):
    """All text inside an XML element, one space between paragraphs."""
    return clean(" ".join("".join(t.text or "" for t in p.iter(qn("a:t"))) for p in el.iter(qn("a:p"))))


def cnvpr(el):
    found = el.xpath("./*/p:cNvPr")
    return found[0] if found else None


def kind(el):
    return etree.QName(el).localname


def is_decorative(c):
    return any(d.get("val") in ("1", "true") for d in c.iter("{%s}decorative" % DECOR_NS))


def set_decorative(c):
    c.set("descr", "")
    c.attrib.pop("title", None)
    for d in c.iter("{%s}decorative" % DECOR_NS):
        d.set("val", "1")
        return
    ext_lst = c.find(qn("a:extLst"))
    if ext_lst is None:
        ext_lst = etree.SubElement(c, qn("a:extLst"))
    ext = etree.SubElement(ext_lst, qn("a:ext"), uri=DECOR_URI)
    etree.SubElement(ext, "{%s}decorative" % DECOR_NS, nsmap={"adec": DECOR_NS}).set("val", "1")


def set_alt(c, text):
    for d in c.iter("{%s}decorative" % DECOR_NS):
        d.set("val", "0")
    c.attrib.pop("title", None)
    c.set("descr", text)


def junk_alt(text):
    """True when alt text is missing, a filename/URL/default name, or auto-generated filler."""
    t = clean(text)
    if len(t) <= 3:
        return True
    if re.fullmatch(r"\S*\.(png|jpe?g|gif|bmp|tiff?|webp|svg|wmf|emf|ico)", t, re.I) or \
            re.search(r"[\\/]\S+\.(png|jpe?g|gif|bmp|svg)$", t, re.I):
        return True
    if re.match(r"(https?://|www\.|file:)\S+$", t, re.I):
        return True
    if re.fullmatch(r"(image|picture|graphic|figure|photo|screenshot|img|diagram)[\s_-]*\d*", t, re.I):
        return True
    if "automatically generated" in t.lower() or "ai-generated" in t.lower():
        return True
    return t.startswith(("Informative graphic on ", "Visual illustration supporting the topic",
                         "Grouped diagram illustrating "))


def leaves(els):
    """Shapes inside a list of elements, looking through groups."""
    for el in els:
        if kind(el) == "grpSp":
            yield from leaves(shape_children(el))
        else:
            yield el


def shape_children(tree):
    return [e for e in tree if kind(e) in ("sp", "pic", "graphicFrame", "grpSp", "cxnSp")]


def box(shape):
    try:
        l, t, w, h = shape.left, shape.top, shape.width, shape.height
    except Exception:
        return None
    if None in (l, t, w, h):
        return None
    if getattr(shape, "rotation", 0) % 180:
        side = int((w * w + h * h) ** .5)          # safe box for a rotated shape
        return l + (w - side) // 2, t + (h - side) // 2, side, side
    return l, t, w, h


def overlap(a, b):
    if a is None or b is None:
        return True                                 # unknown position: assume it could overlap
    return a[0] < b[0] + b[2] and b[0] < a[0] + a[2] and a[1] < b[1] + b[3] and b[1] < a[1] + a[3]


# ---------- how text looks once inherited settings are included ----------
FILLS = ("solidFill", "gradFill", "noFill", "blipFill", "pattFill", "grpFill")
P_ORDER = [("lnSpc",), ("spcBef",), ("spcAft",), ("buClrTx", "buClr"), ("buSzTx", "buSzPct", "buSzPts"),
           ("buFontTx", "buFont"), ("buNone", "buAutoNum", "buChar", "buBlip"), ("tabLst",), ("defRPr",), ("extLst",)]
R_ORDER = [("ln",), FILLS, ("effectLst", "effectDag"), ("highlight",), ("uLnTx", "uLn"), ("uFillTx", "uFill"),
           ("latin",), ("ea",), ("cs",), ("sym",), ("hlinkClick",), ("hlinkMouseOver",), ("rtl",), ("extLst",)]
DEFAULTS = etree.fromstring("""<a:lvl1pPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" algn="l" marL="0" indent="0">
<a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft><a:buNone/>
<a:defRPr sz="1800" b="0" i="0" u="none" strike="noStrike" cap="none" spc="0" baseline="0"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill>
<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>""")


def fill_in(el, donor, order, skip=()):
    """Copy settings from donor that el doesn't set itself, keeping child elements in the order PowerPoint needs."""
    if donor is None:
        return
    for k, v in donor.attrib.items():
        if k not in skip and el.get(k) is None:
            el.set(k, v)
    place = {name: i for i, names in enumerate(order) for name in names}
    have = {place.get(kind(c)) for c in el}
    for c in donor:
        i = place.get(kind(c))
        if i is None or i in have or kind(c) in skip:
            continue
        have.add(i)
        before = [x for x in el if place.get(kind(x), 99) > i]
        new = deepcopy(c)
        before[0].addprevious(new) if before else el.append(new)


def bases(shape):
    """The layout and master placeholders this shape takes its look from."""
    out, cur = [], shape
    while getattr(cur, "is_placeholder", False) and len(out) < 2:
        try:
            cur = cur._base_placeholder
        except Exception:
            break
        if cur is None:
            break
        out.append(cur)
    return out


def text_style(shape, slide, level=0):
    """One paragraph style with everything the shape inherits already merged in."""
    tag = f"a:lvl{level + 1}pPr"
    out = etree.Element(qn("a:lvl1pPr"))
    etree.SubElement(out, qn("a:defRPr"))

    def add(p):
        if p is not None:
            fill_in(out, p, P_ORDER, ("lvl", "defRPr", "extLst"))
            fill_in(out.find(qn("a:defRPr")), p.find(qn("a:defRPr")), R_ORDER, ("lang", "dirty", "extLst"))
    add(shape._element.find(".//" + qn("a:lstStyle") + "/" + qn(tag)))
    ref = shape._element.find(qn("p:style") + "/" + qn("a:fontRef"))
    if ref is not None and len(ref):
        f = etree.Element(qn("a:lvl1pPr"))
        etree.SubElement(etree.SubElement(f, qn("a:defRPr")), qn("a:solidFill")).append(deepcopy(ref[0]))
        add(f)
    for b in bases(shape):
        add(b._element.find(".//" + qn("a:lstStyle") + "/" + qn(tag)))
    if shape.is_placeholder:
        t = shape.placeholder_format.type
        style = "p:titleStyle" if t in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE) else "p:otherStyle" if t in (
            PP_PLACEHOLDER.DATE, PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER) else "p:bodyStyle"
        add(slide.slide_layout.slide_master._element.find(".//" + qn(style) + "/" + qn(tag)))
    add(slide.part.package.presentation_part._element.find(qn("p:defaultTextStyle") + "/" + qn(tag)))
    add(DEFAULTS)
    return out


# ---------- pictures ----------
def picture_image(part, el):
    """(key, PIL image or None) for the visible part of a picture."""
    blip = next(el.iter(qn("a:blip")), None)
    rid = blip.get(qn("r:embed")) if blip is not None else None
    if not rid:
        return None, None                           # linked file, not stored in the deck
    blob = part.related_part(rid).blob
    try:
        im = Image.open(io.BytesIO(blob))
        im.load()
        im = im.convert("RGBA")
        src = next(el.iter(qn("a:srcRect")), None)
        if src is not None:
            l, t, r, b = (max(0, int(src.get(k, 0))) / 100000 for k in "ltrb")
            crop = (int(im.width * l), int(im.height * t),
                    int(im.width * (1 - r)), int(im.height * (1 - b)))
            if crop[2] > crop[0] and crop[3] > crop[1]:
                im = im.crop(crop)
        key = hashlib.sha256(repr(im.size).encode() + im.tobytes()).hexdigest()[:24]
        flat = Image.new("RGB", im.size, "white")
        flat.paste(im, mask=im.getchannel("A"))
        return "pic:" + key, flat
    except Exception:
        return "pic:" + hashlib.sha256(blob).hexdigest()[:24], None


# ---------- one deck ----------
class Deck:
    def __init__(self, prs, name, file_id, library):
        self.prs, self.name, self.id, self.lib = prs, name, file_id, library
        self.fixed, self.todo = [], []              # (slide number, message)
        self.bulk = 0                               # approved with "Approve all", not one by one
        self.items = []                             # things a person must describe
        self.W, self.H = prs.slide_width, prs.slide_height

    def ok(self, n, msg):
        self.fixed.append((n, msg))

    def need(self, n, msg):
        self.todo.append((n, msg))

    def run(self):
        slides = list(self.prs.slides)
        for n, s in enumerate(slides, 1):
            self.remove_empty_placeholders(n, s)
            self.links(n, s)
            self.title(n, s)
        self.duplicate_titles(slides)
        for n, s in enumerate(slides, 1):
            self.tables(n, s)
            self.contrast(n, s)
            self.alt_text(n, s)
            self.reading_order(n, s)
            self.media(n, s)
        if self.bulk:
            self.need(0, f"{self.bulk} description(s) or title(s) were approved with Approve all, so nobody checked them one by one")
        if not clean(self.prs.core_properties.title) or \
                clean(self.prs.core_properties.title).lower() == "powerpoint presentation":
            t = next((clean(s.shapes.title.text_frame.text) for s in slides if s.shapes.title is not None
                      and clean(s.shapes.title.text_frame.text)), None)
            if t:
                self.prs.core_properties.title = t[:200]
                self.ok(0, "Set the document title")

    # ----- lookups in the shared library -----
    def answer(self, key):
        e = self.lib.get(key)
        if not e or e.get("status") != "approved":
            return None
        self.bulk += e.get("bulk") is True
        return e

    def ask(self, n, slide, key, what, image=None, suggestion="", ai=False):
        title = slide.shapes.title
        self.items.append(dict(key=key, what=what, image=image, suggestion=suggestion, ai=ai, deck=self.name,
                               slide=n, title=clean(title.text_frame.text) if title is not None else "",
                               text=text_of(slide.shapes._spTree)[:700],
                               sketch=self.sketch(slide) if image is None else None))

    def sketch(self, slide):
        """A simplified drawing of the slide for the review page. Needs no PowerPoint."""
        try:
            theme = self.theme(slide)
        except Exception:
            theme = {}

        def css(rgb):
            return "#%02x%02x%02x" % tuple(round(v * 255) for v in rgb) if rgb else ""
        page = self.slide_background(slide, theme) or (1, 1, 1)
        out = []

        def walk(shapes, sx=1, sy=1, dx=0, dy=0):
            for sh in shapes:
                try:
                    el, k = sh._element, kind(sh._element)
                    if sh.left is None:
                        continue
                    x, y, w, h = sh.left * sx + dx, sh.top * sy + dy, sh.width * sx, sh.height * sy
                    if k == "grpSp":
                        xf = el.find(qn("p:grpSpPr") + "/" + qn("a:xfrm"))
                        co, ce = xf.find(qn("a:chOff")), xf.find(qn("a:chExt"))
                        gx, gy = w / (int(ce.get("cx")) or 1), h / (int(ce.get("cy")) or 1)
                        walk(sh.shapes, gx, gy, x - int(co.get("x")) * gx, y - int(co.get("y")) * gy)
                        continue
                    d = dict(x=100 * x / self.W, y=100 * y / self.H, w=100 * w / self.W, h=100 * h / self.H, kind=k)
                    if k == "pic":
                        d["image"] = picture_image(slide.part, el)[1]
                    elif k == "graphicFrame":
                        d["label"] = "Table: " + text_of(el)[:200] if sh.has_table else "Chart" if sh.has_chart else "Object"
                    elif k == "sp":
                        sp = el.spPr
                        back = self.color(sp.find(qn("a:solidFill")), theme)
                        d["fill"], d["line"] = css(back), sp.find(qn("a:ln") + "/" + qn("a:solidFill")) is not None or \
                            (el.find(qn("p:style")) is not None and sp.find(qn("a:ln")) is None)
                        bp = [b.find(".//" + qn("a:bodyPr")) for b in [el] + [b._element for b in bases(sh)]]
                        d["anchor"] = next((b.get("anchor") for b in bp if b is not None and b.get("anchor")), "t")
                        d["paras"] = []
                        for p in sh.text_frame.paragraphs:
                            st = text_style(sh, slide, p.level)
                            base, runs = st.find(qn("a:defRPr")), list(p._p.iter(qn("a:rPr")))
                            first = runs[0] if runs else base
                            col = self.color(first.find(qn("a:solidFill")), theme) or self.color(base.find(qn("a:solidFill")), theme) or (0, 0, 0)
                            on = back or page
                            if ratio(col, on) < 2:
                                col = (0, 0, 0) if ratio((0, 0, 0), on) > 4.5 else (1, 1, 1)
                            pp = p._p.find(qn("a:pPr"))
                            no_bullet = st.find(qn("a:buNone")) is not None or (pp is not None and pp.find(qn("a:buNone")) is not None)
                            d["paras"].append(dict(text="".join(t.text or "" for t in p._p.iter(qn("a:t"))), color=css(col),
                                              size=int(first.get("sz") or base.get("sz")) * 127 / self.W * 100,
                                              bold=(first.get("b") or base.get("b")) in ("1", "true"), bullet=not no_bullet,
                                              align=(pp.get("algn") if pp is not None else None) or st.get("algn")))
                    out.append(d)
                except Exception:
                    continue                        # a preview is a convenience, never a reason to fail
        walk(slide.shapes)
        return dict(ratio=self.W / self.H, back=css(page), shapes=out)

    # ----- cleanup -----
    def remove_empty_placeholders(self, n, slide):
        animated = {e.get("spid") for e in slide._element.iter(qn("p:spTgt"))}
        keep = (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE, PP_PLACEHOLDER.DATE,
                PP_PLACEHOLDER.FOOTER, PP_PLACEHOLDER.SLIDE_NUMBER)
        for sh in list(slide.placeholders):
            el = sh._element
            if kind(el) != "sp" or sh.placeholder_format.type in keep or text_of(el) or \
                    str(sh.shape_id) in animated:
                continue
            sp = el.spPr
            if any(sp.find(qn(t)) is not None for t in ("a:solidFill", "a:gradFill", "a:blipFill", "a:pattFill", "a:ln")):
                continue
            el.getparent().remove(el)
            self.ok(n, "Removed an empty placeholder (it was invisible in the slide show)")

    # ----- titles -----
    def title(self, n, slide):
        cur = slide.shapes.title
        if cur is None:                             # a title that lost its connection to the slide layout
            lost = next((x for x in slide.placeholders if x.placeholder_format.type in (PP_PLACEHOLDER.TITLE, PP_PLACEHOLDER.CENTER_TITLE)), None)
            if lost is not None and clean(lost.text_frame.text):
                self.promote(lost, slide)
                self.ok(n, f"Repaired a title that was disconnected from the slide layout: {clean(lost.text_frame.text)}")
                return
            cur = lost
        txt = clean(cur.text_frame.text) if cur is not None else ""
        if txt and not re.fullmatch(r"Topic Overview \(Slide \d+\)", txt):
            return
        key = f"title:{self.id}:{slide.slide_id}"
        saved = self.answer(key)
        if not saved:
            heading = self.find_heading(slide, cur)
            if heading is not None:
                if cur is not None:
                    cur._element.getparent().remove(cur._element)
                t = self.words(heading)
                if heading._element.getparent() is not slide.shapes._spTree:
                    self.hidden_title(slide, t)     # text with an equation in it can't safely be changed
                    self.ok(n, f"Added an off-slide title: {t}")
                    return
                self.promote(heading, slide)
                self.ok(n, f"Marked the heading as the slide title: {t}")
                return
            texts = [x for x in self.texts(slide) if x.shape_id != (cur.shape_id if cur is not None else None)]
            first = ""
            if texts:                               # suggest the start of the biggest text
                for p in max(texts, key=lambda x: self.font_size(x, slide)).text_frame.paragraphs:
                    if len(first) + len(clean(p.text)) > 80:
                        break
                    first = clean(first + " " + p.text)
            self.ask(n, slide, key, "title", suggestion=first)
            return
        if cur is not None:
            cur._element.getparent().remove(cur._element)
        same = next((x for x in slide.shapes if x.has_text_frame and clean(x.text_frame.text).lower() == clean(saved["alt"]).lower()
                     and not (x.is_placeholder and x.placeholder_format.type in SMALL_PRINT)), None)
        if same is not None:                        # the title is already on the slide: use it, don't add a second copy
            self.promote(same, slide)
            self.ok(n, f"Marked text on the slide as its title: {saved['alt']}")
            return
        self.hidden_title(slide, saved["alt"])
        self.ok(n, f"Added an off-slide title: {saved['alt']}")

    def words(self, shape):
        """The shape's text, including letters inside equations."""
        return clean("".join(t.text or "" for t in shape._element.iter(qn("a:t"), "{http://schemas.openxmlformats.org/officeDocument/2006/math}t"))
                     if shape._element.getparent() is None or kind(shape._element.getparent()) == "Choice" else shape.text_frame.text)

    def texts(self, slide):
        """Every visible text on the slide, except the footer, date and slide number."""
        out = [x for x in slide.shapes if x.has_text_frame]
        out += [Shape(e, slide.shapes) for e in slide.shapes._spTree.xpath("./*[local-name()='AlternateContent']/*[local-name()='Choice']/p:sp")]
        keep = []
        for x in out:
            b = box(x)
            if self.words(x) and not (x.is_placeholder and x.placeholder_format.type in SMALL_PRINT) and not (b and b[1] + b[3] <= 0):
                keep.append(x)
        return keep

    def font_size(self, shape, slide):
        """Largest text size in the shape, including sizes that come from the slide layout."""
        sizes = [0]
        for p in shape.text_frame.paragraphs:
            normal = int(text_style(shape, slide, p.level).find(qn("a:defRPr")).get("sz"))
            for r in p._p.iter(qn("a:r")):
                if clean(r.find(qn("a:t")).text):
                    rp = r.find(qn("a:rPr"))
                    sizes.append(int(rp.get("sz") or normal) if rp is not None else normal)
        return max(sizes)

    def find_heading(self, slide, cur):
        """The text that is clearly this slide's heading, or None if it isn't obvious."""
        cur_id = cur.shape_id if cur is not None else None
        texts = [x for x in self.texts(slide) if x.shape_id != cur_id]

        def short(x):
            t = self.words(x)
            return len(t) <= 90 and not URL_RE.search(t) and sum(bool(clean(p.text)) for p in x.text_frame.paragraphs) <= 3
        if len(texts) == 1 and short(texts[0]):
            return texts[0]                         # the only text on the slide
        sized = sorted(((self.font_size(x, slide), i, x) for i, x in enumerate(texts)), key=lambda v: (-v[0], v[1]))
        if len(sized) < 2:
            return None if not sized or not short(sized[0][2]) else sized[0][2]
        biggest = [x for z, _, x in sized if z == sized[0][0]]
        top = min(biggest, key=lambda x: (box(x) or (0, self.H))[1])
        b = box(top)
        if b is None or not short(top) or sized[0][0] < 1800 or b[1] > self.H * .3:
            return None
        if len(biggest) > 1:                        # same size as other text: must sit above all of it
            if top.is_placeholder or sized[0][0] < 2400 or any(box(x) is None or box(x)[1] < b[1] + b[3] * .7 for x in texts if x is not top):
                return None
        return top

    def promote(self, shape, slide):
        """Turn visible text into the slide's real title. Its current look is written out first, so it doesn't change."""
        el, inherited = shape._element, bases(shape)
        styles = {}
        for p in shape.text_frame.paragraphs:
            if p.level not in styles:
                styles[p.level] = text_style(shape, slide, p.level)
        where = shape.left, shape.top, shape.width, shape.height
        sp, body = el.spPr, shape.text_frame._txBody
        bp = body.find(qn("a:bodyPr"))
        plain = etree.Element(qn("a:bodyPr"), anchor="t", lIns="91440", tIns="45720", rIns="91440", bIns="45720",
                              wrap="square", vert="horz", anchorCtr="0", rot="0")
        etree.SubElement(plain, qn("a:noAutofit"))
        order = [("prstTxWarp",), ("noAutofit", "normAutofit", "spAutoFit"), ("scene3d",), ("sp3d",), ("flatTx",), ("extLst",)]
        for donor in [x._element.find(".//" + qn("a:bodyPr")) for x in inherited] + [plain]:
            fill_in(bp, donor, order, ("extLst",))
        for p in shape.text_frame.paragraphs:
            st = styles[p.level]
            fill_in(p._p.get_or_add_pPr(), st, P_ORDER, ("defRPr",))
            for r in list(p._p):
                if kind(r) in ("r", "br", "fld"):
                    rp = r.find(qn("a:rPr"))
                    if rp is None:
                        rp = etree.Element(qn("a:rPr"))
                        r.insert(0, rp)
                    fill_in(rp, st.find(qn("a:defRPr")), R_ORDER)
            end = p._p.find(qn("a:endParaRPr"))
            if end is None:
                end = etree.SubElement(p._p, qn("a:endParaRPr"))
            fill_in(end, st.find(qn("a:defRPr")), R_ORDER)
        if None not in where:                       # otherwise it takes the layout's title position
            shape.left, shape.top, shape.width, shape.height = where
        sp_order = [("xfrm",), ("custGeom", "prstGeom"), FILLS, ("ln",), ("effectLst", "effectDag"), ("scene3d",), ("sp3d",), ("extLst",)]
        for x in inherited:
            fill_in(sp, x._element.spPr, sp_order, ("extLst", "xfrm"))
        if el.find(qn("p:style")) is None:
            bare = etree.fromstring('<a:x xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:noFill/><a:ln><a:noFill/></a:ln></a:x>')
            fill_in(sp, bare, sp_order)
        nv = el.find(qn("p:nvSpPr"))
        nv.find(qn("p:cNvSpPr")).attrib.pop("txBox", None)
        pr = nv.find(qn("p:nvPr"))
        for ph in pr.findall(qn("p:ph")):
            pr.remove(ph)
        pr.insert(0, etree.Element(qn("p:ph"), type="title"))

    def hidden_title(self, slide, text):
        """Same idea as PowerPoint's own 'Add Hidden Slide Title': a real title just above the slide."""
        h = 400000
        tb = slide.shapes.add_textbox(0, -h - 100000, self.W, h)
        tb.name = "Hidden title"
        nv = tb._element.find(qn("p:nvSpPr"))
        nv.find(qn("p:cNvSpPr")).attrib.pop("txBox", None)
        nv.find(qn("p:nvPr")).append(etree.Element(qn("p:ph"), type="title"))
        tb.text_frame.text = text
        for r in tb._element.iter(qn("a:r")):
            r.get_or_add_rPr().set("sz", "1800")
        tree = slide.shapes._spTree
        tree.remove(tb._element)
        tree.insert(2, tb._element)

    def duplicate_titles(self, slides):
        seen = defaultdict(list)
        for n, s in enumerate(slides, 1):
            t = s.shapes.title
            if t is not None and clean(t.text_frame.text):
                seen[clean(t.text_frame.text).lower()].append((n, t))
        for group in seen.values():
            if len(group) < 2:
                continue
            for i, (n, t) in enumerate(group, 1):
                runs = [r for r in t._element.iter(qn("a:r")) if clean(r.find(qn("a:t")).text)]
                if not runs:
                    self.need(n, "Title repeats another slide's title. Make it unique.")
                    continue
                tx = runs[-1].find(qn("a:t"))
                tx.text = tx.text.rstrip() + f" ({i} of {len(group)})"
                self.ok(n, f"Made a repeated title unique: {clean(t.text_frame.text)}")
                self.keep_on_slide(n, slides[n - 1], t)

    def keep_on_slide(self, n, slide, t):
        """The longer title may no longer fit. Move it back onto the slide if it would run off an edge."""
        st, b = text_style(t, slide), box(t)
        if b is None or b[1] + b[3] <= 0:
            return                                  # a hidden title
        rp = next(t._element.iter(qn("a:rPr")), None)
        size = int((rp.get("sz") if rp is not None else None) or st.find(qn("a:defRPr")).get("sz"))
        longest = max(len(line) for line in re.split(r"[\n\x0b]", t.text_frame.text))
        font = next((x.get("typeface") or "" for r in t._element.iter(qn("a:rPr")) for x in r.findall(qn("a:latin"))), "").lower()
        narrow = any(w in font for w in ("narrow", "condensed", "compressed"))
        width = int(longest * size * 127 * (.42 if narrow else .55))    # estimate from typical letter widths
        bps = [x._element.find(".//" + qn("a:bodyPr")) for x in [t] + bases(t)]
        wrap = next((x.get("wrap") for x in bps if x is not None and x.get("wrap")), "square")
        tight = wrap != "none" and width > b[2]
        if wrap != "none":
            width = min(width, b[2])
        pp = next(t._element.iter(qn("a:pPr")), None)
        algn = (pp.get("algn") if pp is not None else None) or st.get("algn")
        left = b[0] + {"ctr": (b[2] - width) // 2, "r": b[2] - width}.get(algn, 0)
        edge = self.W // 50
        move = edge - left if left < edge else min(0, max(self.W - edge - (left + width), edge - left))
        if tight and not move:
            self.need(n, "The title is longer now. Check that it still fits")
        if move:
            t.left, t.top, t.width, t.height = t.left + move, t.top, t.width, t.height
            self.need(n, "The title is longer now, so it was moved to stay on the slide. Check how it looks")

    # ----- links -----
    def label(self, url):
        u = urlparse(url)
        host = re.sub(r"^www\.", "", u.netloc.lower().split("@")[-1].split(":")[0])
        if host in ("youtu.be", "youtube.com", "m.youtube.com"):
            return "YouTube video" if re.match(r"/(watch|shorts|live|embed)\b", u.path) or host == "youtu.be" else "YouTube page"
        slug = unquote(u.path.strip("/").split("/")[-1])
        slug = clean(re.sub(r"[-_+]+", " ", re.sub(r"\.\w{2,5}$", "", slug)))
        words = re.findall(r"[^\W\d_]{2,}", slug)
        if slug and words and len(slug) <= 80 and sum(map(len, words)) >= len(slug) * .6:
            return f"{slug[0].upper() + slug[1:]} ({host})"
        return f"{host} web page"

    def links(self, n, slide):
        used, changed = defaultdict(int), 0
        for p in list(slide._element.iter(qn("a:p"))):
            chunk = []
            for child in list(p) + [None]:
                if child is not None and kind(child) == "r":
                    chunk.append(child)
                    continue
                if chunk:
                    changed += self.link_chunk(n, slide, chunk, used)
                chunk = []
            for r in p.iter(qn("a:r")):
                if r.find(qn("a:rPr") + "/" + qn("a:hlinkClick")) is not None and \
                        clean(r.find(qn("a:t")).text).lower().strip(".") in VAGUE_LINKS:
                    self.need(n, f"Link text \"{clean(r.find(qn('a:t')).text)}\" doesn't say where it goes")
        if changed:
            self.ok(n, f"Gave {changed} bare web address(es) readable text, still clickable")

    def link_chunk(self, n, slide, runs, used):
        texts = [r.find(qn("a:t")).text or "" for r in runs]
        full, count = "".join(texts), 0
        for m in reversed(list(URL_RE.finditer(full))):
            shown = m.group().rstrip(".,;:!?'’*\u2026")
            while shown and shown[-1] in ")]}" and shown.count(shown[-1]) > shown.count({")": "(", "]": "[", "}": "{"}[shown[-1]]):
                shown = shown[:-1].rstrip(".,;:")
            url = shown if shown.lower().startswith("http") else "https://" + shown
            if "." not in urlparse(url).netloc:
                continue
            a, b = m.start(), m.start() + len(shown)
            pos, hit = 0, []
            for i, t in enumerate(texts):
                if pos < b and pos + len(t) > a:
                    hit.append((i, max(a - pos, 0), min(b - pos, len(t))))
                pos += len(t)
            first, s0, e0 = hit[0]
            r = runs[first]
            old = r.find(qn("a:rPr") + "/" + qn("a:hlinkClick"))
            if old is not None and not old.get(qn("r:id")):
                continue                            # an action button, leave it alone
            if old is not None:
                rel = slide.part.rels.get(old.get(qn("r:id")))
                if rel is None or not rel.is_external:
                    continue
                if not same_address(shown, rel.target_ref):
                    self.need(n, f"The text shows {shown} but the link goes to {rel.target_ref}. Left as it was: fix whichever is wrong")
                    continue
                url = rel.target_ref                # keep the real destination
            text = self.label(url)
            used[text] += 1
            if used[text] > 1:
                text += f" {used[text]}"
            if b < len(full) and (full[b].isalnum() or full[b] in "[({|*"):
                text += "\u00a0"                     # don't let the next word stick to the link
            link = deepcopy(r)
            link.find(qn("a:t")).text = text
            rp = link.find(qn("a:rPr"))
            if rp is None:
                rp = etree.Element(qn("a:rPr"))
                link.insert(0, rp)
            if old is None:
                h = etree.Element(qn("a:hlinkClick"))
                h.set(qn("r:id"), slide.part.relate_to(url, RT.HYPERLINK, is_external=True))
                before = [c for c in rp if kind(c) in ("hlinkMouseOver", "rtl", "extLst")]
                before[0].addprevious(h) if before else rp.append(h)
            tail = deepcopy(r)
            tail.find(qn("a:t")).text = texts[first][e0:]
            r.find(qn("a:t")).text = texts[first][:s0]
            r.addnext(link)
            if texts[first][e0:]:
                link.addnext(tail)
            for i, s, e in hit[1:]:                 # the address was split over several runs
                runs[i].find(qn("a:t")).text = texts[i][:s] + texts[i][e:]
                texts[i] = texts[i][:s] + texts[i][e:]
            texts[first] = texts[first][:s0]
            count += 1
        if count:
            for r in runs:
                if not r.find(qn("a:t")).text and r.getparent() is not None:
                    r.getparent().remove(r)
        return count

    # ----- tables -----
    def tables(self, n, slide):
        for gf in slide._element.iter(qn("p:graphicFrame")):
            tbl = next(gf.iter(qn("a:tbl")), None)
            if tbl is None:
                continue
            rows = tbl.findall(qn("a:tr"))
            head = [text_of(c) for c in rows[0].findall(qn("a:tc"))] if rows else []
            pr = tbl.find(qn("a:tblPr"))
            if pr is None:
                pr = etree.Element(qn("a:tblPr"))
                tbl.insert(0, pr)
            if pr.get("firstRow") not in ("1", "true"):
                if len(rows) > 1 and head and all(h and len(h) < 60 and not re.fullmatch(r"[\d.,%$\s-]+", h) for h in head):
                    pr.set("firstRow", "1")
                    self.ok(n, "Turned on the table's header row: " + ", ".join(head))
                else:
                    self.need(n, "Table has no header row, and its first row doesn't look like one")
            if any(c.get("gridSpan") or c.get("rowSpan") for c in tbl.iter(qn("a:tc"))):
                self.need(n, "Table has merged cells, which screen readers can misread")
            c = cnvpr(gf)
            if junk_alt(c.get("descr")) and not is_decorative(c):
                set_alt(c, f"Table with {len(rows)} rows. " + ("Columns: " + ", ".join(h for h in head if h) + "."
                        if pr.get("firstRow") in ("1", "true") else ""))
                self.ok(n, "Added a table summary")

    # ----- alt text -----
    def alt_text(self, n, slide):
        plain = 0
        for el in shape_children(slide.shapes._spTree):
            if kind(el) == "grpSp":
                plain += self.group_alt(n, slide, el)
            else:
                plain += self.one_alt(n, slide, el)[1]
        if plain:
            self.ok(n, f"Marked {plain} line(s) or shape(s) without text as decorative. Glance at these if arrows or highlights carry meaning")
        hidden = slide._element.xpath("./p:cSld/p:spTree/*[local-name()='AlternateContent']")
        if hidden:
            self.need(n, f"{len(hidden)} special object(s) this tool can't read (ink, 3D model, equation or similar). Check in PowerPoint")

    def one_alt(self, n, slide, el, in_group=False):
        """Returns (description, '' if decorative, None if no alt needed, PENDING if waiting; decorated count)."""
        c, k = cnvpr(el), kind(el)
        if is_decorative(c):
            return "", 0
        old = c.get("descr") or ""
        if k in ("sp", "cxnSp"):
            if text_of(el):
                return None, 0
            if el.find(".//" + qn("p:spPr") + "/" + qn("a:blipFill")) is None:
                if el.find(".//" + qn("p:ph")) is not None:
                    return None, 0
                if not junk_alt(old):
                    return old, 0
                set_decorative(c)
                return "", 1
        if not junk_alt(old):
            return old, 0
        if k == "graphicFrame":
            if next(el.iter(qn("a:tbl")), None) is not None:
                return old or None, 0
            desc = self.chart_text(slide, el)
            if desc:
                set_alt(c, desc)
                self.ok(n, "Described a chart from its data")
                return desc, 0
            key, image, ai, what = f"obj:{self.id}:{slide.slide_id}:{c.get('id')}", None, False, "object"
            hint = self.smartart_text(slide, el)
        else:
            key, image = picture_image(slide.part, el)
            video = el.find(".//" + qn("a:videoFile")) is not None or el.find(".//" + qn("a:audioFile")) is not None
            if key is None or video:
                key = f"obj:{self.id}:{slide.slide_id}:{c.get('id')}"
            ai, what, hint = image is not None and not video, "video" if video else "picture", ""
            m = re.sub(r"\s*(description automatically generated.*|ai-generated content.*)$", "", clean(old), flags=re.I)
            if m != clean(old) and not junk_alt(m):
                hint = m
        saved = self.answer(key)
        if saved:
            if saved.get("decorative"):
                set_decorative(c)
                self.ok(n, f"Marked a {what} as decorative (approved)")
                return "", 0
            set_alt(c, saved["alt"])
            self.ok(n, f"Added approved alt text to a {what}")
            return saved["alt"], 0
        c.attrib.pop("descr", None)                 # filler must not hide the problem from the checker
        c.attrib.pop("title", None)
        self.ask(n, slide, key, what, image, hint, ai)
        return PENDING, 0

    def group_alt(self, n, slide, el):
        plain, parts, waiting = 0, [], False
        for leaf in leaves(shape_children(el)):
            t = text_of(leaf)
            d, p = self.one_alt(n, slide, leaf, True)
            plain += p
            waiting |= d is PENDING
            if t:
                parts.append(t)
            elif d and d is not PENDING:
                parts.append(d)
        c = cnvpr(el)
        if is_decorative(c) or not junk_alt(c.get("descr")):
            return plain
        c.attrib.pop("descr", None)
        c.attrib.pop("title", None)
        key = f"obj:{self.id}:{slide.slide_id}:{c.get('id')}"
        saved = self.answer(key)
        if saved:
            set_decorative(c) if saved.get("decorative") else set_alt(c, saved["alt"])
            self.ok(n, "Added approved alt text to a drawing")
        elif waiting:
            pass                                    # filled in once its pictures are approved
        elif parts:
            set_alt(c, "Group: " + "; ".join(x.rstrip(". ") for x in parts)[:1500] + ".")
            self.ok(n, "Described a group from the text and pictures inside it")
        else:
            self.ask(n, slide, key, "drawing")
        return plain

    def chart_text(self, slide, el):
        ref = el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/chart}chart")
        if ref is None:
            return ""
        try:
            chart = slide.part.related_part(ref.get(qn("r:id"))).chart
            name = str(chart.chart_type).split(" ")[0].replace("_", " ").lower()
            title = clean(chart.chart_title.text_frame.text) if chart.has_title and chart.chart_title.has_text_frame else ""
            cats = [str(x) for x in chart.plots[0].categories]
            out = [f"Chart ({name})" + (f" titled {title}" if title else "") + "."]
            for s in chart.series:
                v = list(s.values)
                pairs = [f"{c} {x:g}" for c, x in zip(cats, v) if x is not None] if len(cats) == len(v) else []
                if pairs and len(pairs) <= 12:
                    out.append(f"{s.name}: " + ", ".join(pairs) + ".")
                else:
                    nums = [x for x in v if x is not None]
                    if not nums:
                        return ""
                    out.append(f"{s.name}: {len(nums)} values from {min(nums):g} to {max(nums):g}.")
            return " ".join(out) if len(out) > 1 else ""
        except Exception:
            return ""

    def smartart_text(self, slide, el):
        ref = el.find(".//{http://schemas.openxmlformats.org/drawingml/2006/diagram}relIds")
        try:
            root = etree.fromstring(slide.part.related_part(ref.get(qn("r:dm"))).blob)
            return "Diagram: " + "; ".join(t for t in (clean("".join(x.text or "" for x in p.iter(qn("a:t"))))
                                                       for p in root.iter(qn("a:p"))) if t)
        except Exception:
            return ""

    # ----- reading order -----
    def reading_order(self, n, slide):
        """Sort top-to-bottom, left-to-right, but never swap two shapes that overlap, so the slide looks the same."""
        tree = slide.shapes._spTree
        if any(kind(e) == "AlternateContent" for e in tree):
            return
        shapes = list(slide.shapes)
        title = slide.shapes.title
        tid = title.shape_id if title is not None else None
        boxes = [box(s) for s in shapes]
        band = self.H / 20

        def key(i):
            if shapes[i].shape_id == tid:
                return (0, 0, 0, i)
            b = boxes[i]
            return (1, round(b[1] / band), b[0], i) if b else (1, 0, 0, i)
        before = defaultdict(int)
        after = defaultdict(list)
        for i in range(len(shapes)):
            for j in range(i + 1, len(shapes)):
                if overlap(boxes[i], boxes[j]):
                    after[i].append(j)
                    before[j] += 1
        heap = [key(i) for i in range(len(shapes)) if not before[i]]
        heapq.heapify(heap)
        order = []
        while heap:
            i = heapq.heappop(heap)[-1]
            order.append(i)
            for j in after[i]:
                before[j] -= 1
                if not before[j]:
                    heapq.heappush(heap, key(j))

        def speaks(i):
            c = cnvpr(shapes[i]._element)
            return c is not None and not is_decorative(c)
        spoken = [i for i in order if speaks(i)]
        if order != list(range(len(shapes))):
            for i in order:
                tree.remove(shapes[i]._element)
            at = 2
            for i in order:
                tree.insert(at, shapes[i]._element)
                at += 1
            if spoken != sorted(spoken):
                self.ok(n, "Reordered items to read top to bottom, left to right")
        if spoken != sorted(spoken, key=key):
            self.need(n, "Overlapping items limit the reading order. Check it in PowerPoint (Review > Check Accessibility > Reading Order Pane)")

    # ----- contrast -----
    def theme(self, slide):
        layout = slide.slide_layout
        master = layout.slide_master
        root = etree.fromstring(master.part.part_related_by(RT.THEME).blob)
        colors = {}
        for c in root.find(".//" + qn("a:clrScheme")):
            v = c[0]
            colors[kind(c)] = v.get("lastClr") or v.get("val")
        cmap = dict(master._element.find(qn("p:clrMap")).attrib)
        return {**colors, **{k: colors.get(v) for k, v in cmap.items()}}

    def color(self, fill, theme):
        """RGB of a solidFill element, or None if it can't be worked out for sure."""
        if fill is None or not len(fill):
            return None
        c = fill[0]
        val = c.get("val") if kind(c) == "srgbClr" else theme.get(c.get("val")) if kind(c) == "schemeClr" else c.get("lastClr")
        if not val or not re.fullmatch(r"[0-9A-Fa-f]{6}", val):
            return None
        rgb = [int(val[i:i + 2], 16) / 255 for i in (0, 2, 4)]
        if len(c):
            import colorsys
            h, l, s = colorsys.rgb_to_hls(*rgb)
            for m in c:
                if kind(m) == "lumMod":
                    l *= int(m.get("val")) / 100000
                elif kind(m) == "lumOff":
                    l += int(m.get("val")) / 100000
                else:
                    return None
            rgb = colorsys.hls_to_rgb(h, min(max(l, 0), 1), s)
        return tuple(rgb)

    def slide_background(self, slide, theme):
        for src in (slide, slide.slide_layout, slide.slide_layout.slide_master):
            bg = src._element.find(qn("p:cSld") + "/" + qn("p:bg"))
            if bg is None:
                continue
            pr, ref = bg.find(qn("p:bgPr")), bg.find(qn("p:bgRef"))
            if pr is not None:
                return self.color(pr.find(qn("a:solidFill")), theme)
            return self.color(ref, theme) if ref.get("idx") == "1001" else None
        return (1, 1, 1)

    def contrast(self, n, slide):
        try:
            theme = self.theme(slide)
        except Exception:
            return
        page = self.slide_background(slide, theme)
        under, fixed, unsure = [], 0, 0
        for sh in slide.shapes:
            b, el = box(sh), sh._element
            if kind(el) != "sp":
                under.append((b, None))
                continue
            sp = el.spPr
            solid = sp.find(qn("a:solidFill"))
            styled = el.find(qn("p:style")) is not None and sp.find(qn("a:noFill")) is None
            other = any(sp.find(qn(t)) is not None for t in ("a:gradFill", "a:blipFill", "a:pattFill"))
            if solid is not None:
                back = self.color(solid, theme)
            elif styled or other:
                back = None
            else:
                back = page
                for ub, uc in under:
                    if overlap(b, ub):
                        inside = b and ub and ub[0] <= b[0] and ub[1] <= b[1] and \
                            ub[0] + ub[2] >= b[0] + b[2] and ub[1] + ub[3] >= b[1] + b[3]
                        back = uc if inside else None
            if solid is not None or styled or other:
                under.append((b, back))
            for r in el.iter(qn("a:r")):
                rp = r.find(qn("a:rPr"))
                f = rp.find(qn("a:solidFill")) if rp is not None else None
                if f is None or not clean(r.find(qn("a:t")).text) or rp.find(qn("a:hlinkClick")) is not None:
                    continue
                fg = self.color(f, theme)
                hl = rp.find(qn("a:highlight"))
                bk = self.color(hl, theme) if hl is not None else back
                if fg is None or bk is None:
                    unsure += 1
                    continue
                if ratio(fg, bk) >= 4.5:
                    continue
                new = readable(fg, bk, 4.5)
                f.clear()
                etree.SubElement(f, qn("a:srgbClr"), val="%02X%02X%02X" % new)
                fixed += 1
        if fixed:
            self.ok(n, f"Adjusted the color of {fixed} piece(s) of hard-to-read text")
        if unsure:
            self.need(n, "Colored text sits on a picture, gradient or mixed background. Check that it's easy to read")

    # ----- media -----
    def media(self, n, slide):
        if slide._element.find(".//" + qn("a:videoFile")) is not None:
            self.need(n, "Has a video. Make sure it has captions")
        if slide._element.find(".//" + qn("a:audioFile")) is not None:
            self.need(n, "Has audio. Provide a transcript")


def ratio(a, b):
    def lum(c):
        v = [x / 12.92 if x <= .04045 else ((x + .055) / 1.055) ** 2.4 for x in c]
        return .2126 * v[0] + .7152 * v[1] + .0722 * v[2]
    x, y = sorted((lum(a), lum(b)), reverse=True)
    return (x + .05) / (y + .05)


def readable(fg, bg, want):
    """Nearest darker or lighter version of the color that is readable on the background."""
    target = (0, 0, 0) if ratio((0, 0, 0), bg) >= ratio((1, 1, 1), bg) else (1, 1, 1)
    for step in range(1, 51):
        rgb = tuple(round((f + (t - f) * step / 50) * 255) for f, t in zip(fg, target))
        if ratio(tuple(x / 255 for x in rgb), bg) >= want:
            return rgb
    return tuple(int(t * 255) for t in target)
