#!/usr/bin/env python3
"""Build an Unpad-branded .pptx from a JSON outline, using the official
Universitas Padjadjaran PowerPoint template bundled in ../assets.

Only the Python standard library is used, so this runs anywhere Python 3.8+
is available (no python-pptx needed).

Usage:
    python3 build_deck.py outline.json output.pptx
    python3 build_deck.py --list-types

See ../references/slide-types.md for every slide type and its fields.
"""
import argparse
import json
import os
import re
import struct
import sys
import zipfile
from xml.sax.saxutils import escape

HERE = os.path.dirname(os.path.abspath(__file__))
TEMPLATE = os.path.join(HERE, "..", "assets", "unpad-template.pptx")

SLIDE_W = 18288000  # EMU, 16:9 (Canva-style 1920x1080 scaled)

# ---------------------------------------------------------------------------
# Slide type catalogue. Each entry maps outline fields to named shapes on one
# of the 12 template slides. Shape names come from the template file itself.
#   src      template slide number
#   text     field -> shape name (removed when the field is empty/absent,
#            unless it is "title")
#   remove   shapes always removed (template placeholders such as the
#            "Gambar Hanya Sebagai ilustrasi" watermark)
#   page     shape that shows the page number (filled automatically)
#   images   field -> (shape name, fit, geometry); fit is cover|contain
#   limits   field -> soft character limit (warn when exceeded)
# ---------------------------------------------------------------------------
TYPES = {
    "cover": {
        "src": 1,
        "desc": "Opening slide on a white background with the yellow/grey flame supergraphic.",
        "text": {"title": "TextBox 6", "subtitle": "TextBox 7"},
        "limits": {"title": 22, "subtitle": 40},
    },
    "cover-photo": {
        "src": 2,
        "desc": "Opening slide with the Unpad flame monument photo on the right; title may use two lines.",
        "text": {"title": "TextBox 4", "subtitle": "TextBox 5"},
        "limits": {"title": 40, "subtitle": 40},
    },
    "section": {
        "src": 3,
        "desc": "Section divider; text top-left, large flame supergraphic bottom-right.",
        "text": {"title": "TextBox 4", "subtitle": "TextBox 5"},
        "limits": {"title": 24, "subtitle": 40},
    },
    "section-monogram": {
        "src": 4,
        "desc": "Section divider with the big 'P' monogram on the left; text centred-right.",
        "text": {"title": "TextBox 2", "subtitle": "TextBox 3"},
        "limits": {"title": 22, "subtitle": 36},
    },
    "content-photo": {
        "src": 5,
        "desc": "Text on the left (highlight + body), a photo filling the right half.",
        "text": {"title": "TextBox 4", "subtitle": "TextBox 5",
                 "highlight": "TextBox 8", "body": "TextBox 9"},
        "remove": ["TextBox 11"],
        "images": {"image": ("Group 2", "cover", None)},
        "limits": {"title": 28, "subtitle": 45, "highlight": 55, "body": 380},
    },
    "content-hero": {
        "src": 6,
        "desc": "Text on the left over a fixed student photo + supergraphic background (no custom image).",
        "text": {"title": "TextBox 4", "subtitle": "TextBox 5",
                 "highlight": "TextBox 8", "body": "TextBox 9"},
        "remove": ["TextBox 12"],
        "page": "TextBox 11",
        "limits": {"title": 28, "subtitle": 45, "highlight": 55, "body": 380},
    },
    "content-visual": {
        "src": 7,
        "desc": "Text on the left, a square chart/diagram/screenshot on the right (image required).",
        "text": {"title": "TextBox 10", "subtitle": "TextBox 2",
                 "highlight": "TextBox 11", "body": "TextBox 12"},
        "remove": ["TextBox 14"],
        "page": "TextBox 13",
        "images": {"image": ("Group 8", "contain", None)},
        "required_images": ["image"],
        "limits": {"title": 28, "subtitle": 45, "highlight": 55, "body": 380},
    },
    "timeline": {
        "src": 8,
        "desc": "2-5 steps/phases/years as coloured cards on an arrow line.",
        "text": {"title": "TextBox 3", "subtitle": "TextBox 4"},
        "page": "TextBox 53",
        "limits": {"title": 28, "subtitle": 45},
    },
    "pillars": {
        "src": 9,
        "desc": "Three short statements over a fixed three-photo campus collage.",
        "text": {"title": "TextBox 4", "subtitle": "TextBox 5"},
        "remove": ["TextBox 11", "TextBox 12", "TextBox 13"],
        "limits": {"title": 28, "subtitle": 45},
    },
    "cards": {
        "src": 10,
        "desc": "Three cards, each with a photo, heading and short text.",
        "text": {"title": "TextBox 4", "subtitle": "TextBox 5"},
        "remove": ["TextBox 22", "TextBox 23", "TextBox 24"],
        "page": "TextBox 19",
        "limits": {"title": 28, "subtitle": 45},
    },
    "closing": {
        "src": 11,
        "desc": "Thank-you slide with contact/address block.",
        "text": {"title": "TextBox 2", "subtitle": "TextBox 3", "contact": "TextBox 4"},
        "limits": {"title": 22, "subtitle": 40},
    },
    "logo": {
        "src": 12,
        "desc": "Final slide with only the Unpad logo + tagline on the flame supergraphic.",
        "text": {},
    },
}

TIMELINE_COLS = [  # card, label pill, heading, text, arrow
    ["Group 7", "Group 9", "TextBox 14", "TextBox 15", "Group 44"],
    ["Group 16", "Group 18", "TextBox 21", "TextBox 22", "Group 12"],
    ["Group 23", "Group 25", "TextBox 28", "TextBox 29", "Group 46"],
    ["Group 30", "Group 32", "TextBox 35", "TextBox 36", "Group 48"],
    ["Group 37", "Group 39", "TextBox 42", "TextBox 43", "Group 50"],
]
TIMELINE_LIMITS = {"label": 12, "heading": 20, "text": 55}
# the timeline columns are narrow: longer single words break mid-word
TIMELINE_WORD_LIMITS = {"label": 12, "heading": 10, "text": 14}

PILLAR_CAPTIONS = ["TextBox 6", "TextBox 7", "TextBox 8"]
PILLAR_LIMIT = 40

CARD_COLS = [  # image group, heading, text
    ["Group 6", "TextBox 8", "TextBox 9"],
    ["Group 15", "TextBox 10", "TextBox 11"],
    ["Group 17", "TextBox 12", "TextBox 13"],
]
CARD_LIMITS = {"heading": 20, "text": 80}

NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
REL_IMAGE = NS_REL + "/image"
REL_SLIDE = NS_REL + "/slide"
REL_NOTES = NS_REL + "/notesSlide"
REL_NOTES_MASTER = NS_REL + "/notesMaster"
CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
CT_NOTES = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"

warnings = []


def warn(msg):
    warnings.append(msg)


# ---------------------------------------------------------------------------
# Small XML-string helpers. The template is a flat Canva export: groups only
# contain plain shapes, so locating blocks by shape name is reliable.
# ---------------------------------------------------------------------------
def find_block(xml, name):
    """Return (start, end) of the <p:sp> or <p:grpSp> whose cNvPr name matches."""
    m = re.search(r'<p:cNvPr id="\d+" name="%s"' % re.escape(name), xml)
    if not m:
        raise KeyError(name)
    i = m.start()
    sp = xml.rfind("<p:sp>", 0, i)
    grp = xml.rfind("<p:grpSp>", 0, i)
    if grp > sp:
        return grp, xml.index("</p:grpSp>", i) + len("</p:grpSp>")
    return sp, xml.index("</p:sp>", i) + len("</p:sp>")


def remove_shape(xml, name):
    try:
        s, e = find_block(xml, name)
    except KeyError:
        return xml
    return xml[:s] + xml[e:]


def _first(pattern, text, default=""):
    m = re.search(pattern, text, re.S)
    return m.group(0) if m else default


def _lines(value):
    if value is None:
        return []
    if isinstance(value, (list, tuple)):
        out = []
        for v in value:
            out.extend(str(v).split("\n"))
        return out
    return str(value).split("\n")


def set_text(block, value, url_style_last=False):
    """Replace all paragraphs of the (first) text body in `block`, reusing the
    paragraph and run formatting of the template's first run.

    A line starting with "- " or "• " becomes a bulleted paragraph; an empty
    line becomes a spacer paragraph.
    """
    lines = _lines(value)
    tb_start = block.find("<p:txBody>")
    if tb_start < 0:
        raise ValueError("shape has no text body")
    tb_end = block.index("</p:txBody>", tb_start)
    body = block[tb_start:tb_end]
    first_p = body.find("<a:p>")
    head = body[:first_p]
    ppr = _first(r"<a:pPr\b[^>]*/>|<a:pPr\b.*?</a:pPr>", body)
    rprs = re.findall(r"<a:rPr\b[^>]*/>|<a:rPr\b.*?</a:rPr>", body, re.S)
    if not rprs:
        rprs = ['<a:rPr lang="id-ID"/>']
    rpr = rprs[0]
    url_rpr = rprs[-1]

    paras = []
    for line in lines:
        bullet = False
        stripped = line.strip()
        if stripped.startswith(("- ", "• ", "* ")):
            bullet = True
            stripped = stripped[2:].strip()
        p_ppr = ppr
        if bullet:
            p_ppr = make_bullet_ppr(ppr)
        if not stripped:
            end_rpr = rpr.replace("<a:rPr", "<a:endParaRPr", 1).replace("</a:rPr>", "</a:endParaRPr>")
            paras.append("<a:p>%s%s</a:p>" % (p_ppr, end_rpr))
            continue
        use = rpr
        if url_style_last and re.match(r"^(https?://|www\.)", stripped):
            use = url_rpr
        use = re.sub(r'lang="[^"]*"', 'lang="id-ID"', use, count=1)
        paras.append("<a:p>%s<a:r>%s<a:t>%s</a:t></a:r></a:p>" % (p_ppr, use, escape(stripped)))
    new_body = head + "".join(paras)
    return block[:tb_start] + new_body + block[tb_end:]


def make_bullet_ppr(ppr):
    if not ppr:
        ppr = '<a:pPr algn="l"></a:pPr>'
    if ppr.endswith("/>"):
        ppr = ppr[:-2] + "></a:pPr>"
    ppr = ppr.replace("<a:pPr", '<a:pPr marL="342900" indent="-342900"', 1)
    extra = ('<a:spcBef><a:spcPts val="600"/></a:spcBef>'
             '<a:buFont typeface="Arial"/><a:buChar char="&#8226;"/>')
    # spcBef/bu* must follow lnSpc and precede nothing else we keep.
    return ppr.replace("</a:pPr>", extra + "</a:pPr>")


def set_shape_text(xml, name, value, **kw):
    s, e = find_block(xml, name)
    block = xml[s:e]
    if block.startswith("<p:grpSp>"):
        # text lives in the first text box inside the group
        i = block.find('txBox="1"')
        if i < 0:
            raise ValueError("group %s has no text box" % name)
        ss = block.rfind("<p:sp>", 0, i)
        ee = block.index("</p:sp>", i) + len("</p:sp>")
        block = block[:ss] + set_text(block[ss:ee], value, **kw) + block[ee:]
    else:
        block = set_text(block, value, **kw)
    return xml[:s] + block + xml[e:]


def shift_x(xml, name, dx):
    s, e = find_block(xml, name)
    block = xml[s:e]
    m = re.search(r'<a:off x="(-?\d+)"', block)
    block = block[:m.start(1)] + str(int(m.group(1)) + dx) + block[m.end(1):]
    return xml[:s] + block + xml[e:]


def set_x_width(xml, name, x, w):
    s, e = find_block(xml, name)
    block = xml[s:e]
    block = re.sub(r'<a:off x="-?\d+"', '<a:off x="%d"' % x, block, count=1)
    block = re.sub(r'<a:ext cx="\d+"', '<a:ext cx="%d"' % w, block, count=1)
    return xml[:s] + block + xml[e:]


# ---------------------------------------------------------------------------
# Images
# ---------------------------------------------------------------------------
def image_size(path):
    with open(path, "rb") as f:
        data = f.read()
    if data[:8] == b"\x89PNG\r\n\x1a\n":
        w, h = struct.unpack(">II", data[16:24])
        return w, h, "png"
    if data[:2] == b"\xff\xd8":
        i = 2
        while i < len(data):
            if data[i] != 0xFF:
                i += 1
                continue
            marker = data[i + 1]
            if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h, w = struct.unpack(">HH", data[i + 5:i + 9])
                return w, h, "jpeg"
            if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
                i += 2
                continue
            seg = struct.unpack(">H", data[i + 2:i + 4])[0]
            i += 2 + seg
    raise ValueError("%s: only PNG and JPEG images are supported "
                     "(convert first, e.g. `sips -s format png in.webp --out out.png`)" % path)


_media_by_path = {}


def put_image(xml, rels, name, path, fit, geometry, media, inset=0.0):
    """Point the picture fill of shape/group `name` at a new image file.
    `inset` shrinks the picture shape on every side (fraction of its size)."""
    if not os.path.exists(path):
        raise SystemExit("image not found: %s" % path)
    iw, ih, kind = image_size(path)
    ext = "png" if kind == "png" else "jpeg"
    key = os.path.abspath(path)
    if key not in _media_by_path:
        media_name = "ppt/media/outline_img%d.%s" % (len(media) + 1, ext)
        with open(path, "rb") as f:
            media[media_name] = f.read()
        _media_by_path[key] = os.path.basename(media_name)
    target = _media_by_path[key]
    rid = "rIdImg%d" % (sum(1 for r in rels if 'Id="rIdImg' in r) + 1)
    rels.append('<Relationship Id="%s" Type="%s" Target="../media/%s"/>'
                % (rid, REL_IMAGE, target))

    s, e = find_block(xml, name)
    block = xml[s:e]
    i = block.find("<a:blipFill")
    ss = block.rfind("<p:sp>", 0, i)
    ee = block.index("</p:sp>", i) + len("</p:sp>")
    sp = block[ss:ee]
    m = re.search(r'<p:spPr><a:xfrm><a:off x="-?\d+" y="-?\d+"/><a:ext cx="(\d+)" cy="(\d+)"/>', sp)
    sw, sh = int(m.group(1)), int(m.group(2))
    s_ar, i_ar = sw / sh, iw / ih
    if fit == "cover":
        if i_ar > s_ar:
            c = int((1 - s_ar / i_ar) / 2 * 100000)
            crop = '<a:srcRect l="%d" r="%d"/>' % (c, c)
        else:
            c = int((1 - i_ar / s_ar) / 2 * 100000)
            crop = '<a:srcRect t="%d" b="%d"/>' % (c, c)
        stretch = "<a:stretch><a:fillRect/></a:stretch>"
    else:  # contain
        crop = ""
        if i_ar > s_ar:
            c = int((1 - s_ar / i_ar) / 2 * 100000)
            stretch = '<a:stretch><a:fillRect t="%d" b="%d"/></a:stretch>' % (c, c)
        else:
            c = int((1 - i_ar / s_ar) / 2 * 100000)
            stretch = '<a:stretch><a:fillRect l="%d" r="%d"/></a:stretch>' % (c, c)
    sp = re.sub(r"<a:blipFill>.*?</a:blipFill>",
                '<a:blipFill><a:blip r:embed="%s"/>%s%s</a:blipFill>' % (rid, crop, stretch),
                sp, count=1, flags=re.S)
    if geometry:
        sp = re.sub(r"<a:custGeom>.*?</a:custGeom>", geometry, sp, count=1, flags=re.S)
    if inset:
        m = re.search(r'<a:off x="(-?\d+)" y="(-?\d+)"/><a:ext cx="(\d+)" cy="(\d+)"/>', sp)
        x, y, w, h = (int(v) for v in m.groups())
        dx, dy = int(w * inset), int(h * inset)
        sp = sp[:m.start()] + '<a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>' % (
            x + dx, y + dy, w - 2 * dx, h - 2 * dy) + sp[m.end():]
    block = block[:ss] + sp + block[ee:]
    return xml[:s] + block + xml[e:]


# the template's card frame PNG has ~8% transparent margin around the photo
CARD_PHOTO_INSET = 0.08
ROUNDED = '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 7000"/></a:avLst></a:prstGeom>'


# ---------------------------------------------------------------------------
# Per-slide building
# ---------------------------------------------------------------------------
def check_limit(slide_no, field, value, limit):
    if value is None or limit is None:
        return
    text = " ".join(_lines(value))
    if len(text) > limit:
        warn("slide %d: '%s' has %d characters (comfortable limit ~%d) - it may overflow; "
             "shorten it or split the slide" % (slide_no, field, len(text), limit))


def check_word(slide_no, field, value, limit):
    if not value:
        return
    longest = max(" ".join(_lines(value)).split(), key=len, default="")
    if len(longest) > limit:
        warn("slide %d: word '%s' in '%s' is %d characters; this narrow box fits ~%d, so it "
             "will break mid-word - use a shorter word" % (slide_no, longest, field, len(longest), limit))


def build_slide(spec, slide_no, tpl, media, base_dir):
    stype = spec.get("type")
    if stype not in TYPES:
        raise SystemExit("slide %d: unknown type %r. Valid: %s" % (slide_no, stype, ", ".join(TYPES)))
    cfg = TYPES[stype]
    src = cfg["src"]
    xml = tpl["ppt/slides/slide%d.xml" % src].decode("utf-8")
    rels_xml = tpl["ppt/slides/_rels/slide%d.xml.rels" % src].decode("utf-8")
    rels = re.findall(r"<Relationship [^>]*/>", rels_xml)
    rels = [r for r in rels if REL_NOTES not in r]

    for name in cfg.get("remove", []):
        xml = remove_shape(xml, name)

    limits = cfg.get("limits", {})
    for field, shape in cfg["text"].items():
        value = spec.get(field)
        if field == "title" and not value and stype != "closing":
            raise SystemExit("slide %d (%s): 'title' is required" % (slide_no, stype))
        if value in (None, "", []):
            if not (stype == "closing" and field in ("title", "subtitle", "contact")):
                xml = remove_shape(xml, shape)
                continue
            # closing slide keeps its default bilingual text/address
            continue
        check_limit(slide_no, field, value, limits.get(field))
        xml = set_shape_text(xml, shape, value, url_style_last=(field == "contact"))

    if cfg.get("page"):
        if spec.get("page_number", True):
            xml = set_shape_text(xml, cfg["page"], "%02d" % slide_no)
        else:
            xml = remove_shape(xml, cfg["page"])

    def resolve(p):
        p = os.path.expanduser(p)
        return p if os.path.isabs(p) else os.path.join(base_dir, p)

    for field, (shape, fit, geom) in cfg.get("images", {}).items():
        if spec.get(field):
            xml = put_image(xml, rels, shape, resolve(spec[field]), spec.get("fit", fit), geom, media)
        elif field in cfg.get("required_images", []):
            raise SystemExit("slide %d (%s): '%s' is required - the template graphic is placeholder "
                             "art with lorem ipsum. Use content-photo or content-hero if there is "
                             "no chart/diagram image." % (slide_no, stype, field))

    if stype == "timeline":
        xml = build_timeline(xml, spec, slide_no)
    elif stype == "pillars":
        items = spec.get("items") or []
        if len(items) != 3:
            raise SystemExit("slide %d (pillars): needs exactly 3 items" % slide_no)
        for shape, item in zip(PILLAR_CAPTIONS, items):
            text = item if isinstance(item, str) else item.get("text", "")
            check_limit(slide_no, "pillar item", text, PILLAR_LIMIT)
            xml = set_shape_text(xml, shape, text)
    elif stype == "cards":
        items = spec.get("items") or []
        if len(items) != 3:
            raise SystemExit("slide %d (cards): needs exactly 3 items" % slide_no)
        for (grp, head, body), item in zip(CARD_COLS, items):
            check_limit(slide_no, "card heading", item.get("heading"), CARD_LIMITS["heading"])
            check_limit(slide_no, "card text", item.get("text"), CARD_LIMITS["text"])
            xml = set_shape_text(xml, head, item.get("heading", ""))
            if item.get("text"):
                xml = set_shape_text(xml, body, item["text"])
            else:
                xml = remove_shape(xml, body)
            if item.get("image"):
                xml = put_image(xml, rels, grp, resolve(item["image"]), "cover", ROUNDED, media,
                                inset=CARD_PHOTO_INSET)
            else:
                warn("slide %d (cards): card '%s' has no image - the template's placeholder "
                     "campus photo is used" % (slide_no, item.get("heading", "")))

    return xml, rels


def build_timeline(xml, spec, slide_no):
    steps = spec.get("steps") or []
    n = len(steps)
    if not 2 <= n <= 5:
        raise SystemExit("slide %d (timeline): needs 2-5 steps, got %d" % (slide_no, n))
    # Keep the LAST n columns so the colour ramp (grey -> yellow -> orange)
    # always ends on the brand colours, then centre them.
    cols = TIMELINE_COLS[5 - n:]
    for col in TIMELINE_COLS[:5 - n]:
        for name in col:
            xml = remove_shape(xml, name)
    # re-centre the remaining columns (keep the template's own spacing)
    def card_box(name):
        s, e = find_block(xml, name)
        m = re.search(r'<a:off x="(-?\d+)"[^>]*/><a:ext cx="(\d+)"', xml[s:e])
        return int(m.group(1)), int(m.group(2))
    first_x, card_w = card_box(cols[0][0])
    last_x, _ = card_box(cols[-1][0])
    span = last_x + card_w - first_x
    start = (SLIDE_W - span) // 2
    dx = start - first_x
    for col in cols:
        for name in col:
            xml = shift_x(xml, name, dx)
    margin = 300000
    xml = set_x_width(xml, "AutoShape 2", start - margin, span + 2 * margin)
    # the template line is rotated 180deg, which puts the arrowhead on the
    # left; un-rotate it so the arrow points forward in time
    s_, e_ = find_block(xml, "AutoShape 2")
    xml = xml[:s_] + re.sub(r'<a:xfrm rot="\d+">', "<a:xfrm>", xml[s_:e_], count=1) + xml[e_:]
    for col, step in zip(cols, steps):
        for key in ("label", "heading", "text"):
            check_limit(slide_no, "timeline " + key, step.get(key), TIMELINE_LIMITS[key])
            check_word(slide_no, "timeline " + key, step.get(key), TIMELINE_WORD_LIMITS[key])
        xml = set_shape_text(xml, col[1], step.get("label", ""))
        xml = set_shape_text(xml, col[2], step.get("heading", ""))
        if step.get("text"):
            xml = set_shape_text(xml, col[3], step["text"])
        else:
            xml = remove_shape(xml, col[3])
    return xml


def build_notes(tpl, src, slide_no, notes):
    xml = tpl["ppt/notesSlides/notesSlide%d.xml" % src].decode("utf-8")
    m = re.search(r'<p:sp>(?:(?!</p:sp>).)*?<p:ph type="body"(?:(?!</p:sp>).)*</p:sp>', xml, re.S)
    if m:
        block = m.group(0)
        tb = block.index("<p:txBody>")
        tbe = block.index("</p:txBody>")
        body = block[tb:tbe]
        head = body[:body.find("<a:p>")] if "<a:p>" in body else body
        paras = "".join('<a:p><a:r><a:rPr lang="id-ID" dirty="0"/><a:t>%s</a:t></a:r></a:p>' % escape(l)
                        for l in _lines(notes)) or "<a:p><a:endParaRPr lang=\"id-ID\"/></a:p>"
        block = block[:tb] + head + paras + block[tbe:]
        xml = xml[:m.start()] + block + xml[m.end():]
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="rId1" Type="%s" Target="../notesMasters/notesMaster1.xml"/>'
            '<Relationship Id="rId2" Type="%s" Target="../slides/slide%d.xml"/>'
            '</Relationships>' % (REL_NOTES_MASTER, REL_SLIDE, slide_no))
    return xml, rels


# ---------------------------------------------------------------------------
# Package assembly
# ---------------------------------------------------------------------------
def build(outline, out_path, base_dir):
    with zipfile.ZipFile(TEMPLATE) as z:
        tpl = {n: z.read(n) for n in z.namelist()}
    slides = outline.get("slides") or []
    if not slides:
        raise SystemExit("outline has no slides")

    out = {n: d for n, d in tpl.items()
           if not n.startswith(("ppt/slides/", "ppt/notesSlides/"))}
    media = {}
    for k, spec in enumerate(slides, 1):
        xml, rels = build_slide(spec, k, tpl, media, base_dir)
        rels.append('<Relationship Id="rIdNotes" Type="%s" Target="../notesSlides/notesSlide%d.xml"/>'
                    % (REL_NOTES, k))
        out["ppt/slides/slide%d.xml" % k] = xml.encode("utf-8")
        out["ppt/slides/_rels/slide%d.xml.rels" % k] = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            + "".join(rels) + "</Relationships>").encode("utf-8")
        nx, nr = build_notes(tpl, TYPES[spec["type"]]["src"], k, spec.get("notes", ""))
        out["ppt/notesSlides/notesSlide%d.xml" % k] = nx.encode("utf-8")
        out["ppt/notesSlides/_rels/notesSlide%d.xml.rels" % k] = nr.encode("utf-8")
    out.update(media)

    # presentation.xml + rels
    prels = out["ppt/_rels/presentation.xml.rels"].decode("utf-8")
    prels = re.sub(r'<Relationship [^>]*Type="%s"[^>]*/>' % re.escape(REL_SLIDE), "", prels)
    new = "".join('<Relationship Id="rIdSlide%d" Type="%s" Target="slides/slide%d.xml"/>'
                  % (k, REL_SLIDE, k) for k in range(1, len(slides) + 1))
    prels = prels.replace("</Relationships>", new + "</Relationships>")
    out["ppt/_rels/presentation.xml.rels"] = prels.encode("utf-8")

    pres = out["ppt/presentation.xml"].decode("utf-8")
    ids = "".join('<p:sldId id="%d" r:id="rIdSlide%d"/>' % (255 + k, k)
                  for k in range(1, len(slides) + 1))
    pres = re.sub(r"<p:sldIdLst>.*?</p:sldIdLst>", "<p:sldIdLst>%s</p:sldIdLst>" % ids, pres, flags=re.S)
    out["ppt/presentation.xml"] = pres.encode("utf-8")

    # content types
    ct = out["[Content_Types].xml"].decode("utf-8")
    ct = re.sub(r'<Override PartName="/ppt/(slides|notesSlides)/[^"]+"[^>]*/>', "", ct)
    add = "".join('<Override PartName="/ppt/slides/slide%d.xml" ContentType="%s"/>'
                  '<Override PartName="/ppt/notesSlides/notesSlide%d.xml" ContentType="%s"/>'
                  % (k, CT_SLIDE, k, CT_NOTES) for k in range(1, len(slides) + 1))
    ct = ct.replace("</Types>", add + "</Types>")
    out["[Content_Types].xml"] = ct.encode("utf-8")

    # app.xml counts
    if "docProps/app.xml" in out:
        app = out["docProps/app.xml"].decode("utf-8")
        app = re.sub(r"<Slides>\d+</Slides>", "<Slides>%d</Slides>" % len(slides), app)
        app = re.sub(r"<Notes>\d+</Notes>", "<Notes>%d</Notes>" % len(slides), app)
        out["docProps/app.xml"] = app.encode("utf-8")

    # drop media nobody references any more (keeps the file small)
    referenced = set()
    for n, d in out.items():
        if n.endswith(".rels"):
            for t in re.findall(r'Target="([^"]+)"', d.decode("utf-8")):
                referenced.add(os.path.basename(t))
    for n in [n for n in out if n.startswith("ppt/media/")]:
        if os.path.basename(n) not in referenced:
            del out[n]

    os.makedirs(os.path.dirname(os.path.abspath(out_path)), exist_ok=True)
    with zipfile.ZipFile(out_path, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("[Content_Types].xml", out.pop("[Content_Types].xml"))
        for n in sorted(out):
            z.writestr(n, out[n])
    return len(slides)


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("outline", nargs="?", help="JSON outline file")
    ap.add_argument("output", nargs="?", help="output .pptx path")
    ap.add_argument("--list-types", action="store_true", help="print the slide types and exit")
    a = ap.parse_args()
    if a.list_types:
        for k, v in TYPES.items():
            print("%-17s %s" % (k, v["desc"]))
        return
    if not a.outline or not a.output:
        ap.error("outline and output are required")
    with open(a.outline, encoding="utf-8") as f:
        outline = json.load(f)
    n = build(outline, a.output, os.path.dirname(os.path.abspath(a.outline)))
    print("Wrote %s (%d slides)" % (a.output, n))
    for w in warnings:
        print("WARNING:", w)


if __name__ == "__main__":
    main()
