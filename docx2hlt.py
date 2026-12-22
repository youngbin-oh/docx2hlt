#!/usr/bin/env python3
"""docx2hlt.py — convert a .docx file to NKEditor .hlt

Usage: python docx2hlt.py input.docx output.hlt

Parses the docx (zip+XML, no dependencies), emits a binary job file,
then drives TerConv.exe (32-bit helper that calls hwplt32.dll) to build
the .hlt document.
"""
import io
import os
import re
import struct
import subprocess
import sys
import time
import tempfile
import unicodedata
import zipfile
import zlib
from xml.etree import ElementTree as ET

try:
    from PIL import Image
    HAVE_PIL = True
except ImportError:
    HAVE_PIL = False

W = '{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
NS = {'w': 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
WP = '{http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing}'
R = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
V = '{urn:schemas-microsoft-com:vml}'
M = '{http://schemas.openxmlformats.org/officeDocument/2006/math}'

HERE = os.path.dirname(os.path.abspath(__file__))
TERCONV = os.path.join(HERE, 'TerConv.exe')
NK_DIR = r'C:\KipoNet\NKEditor'

MAX_CHUNK = 290          # bytes per TerInsertLine call (limit is 299)
STYLE_BOLD = 1
STYLE_ITALIC = 2
STYLE_UNDERLINE = 4
STYLE_STRIKE = 8
STYLE_SUB = 0x20         # TE char-style bits (mutually exclusive pair w/ super)
STYLE_SUPER = 0x10

# TE paragraph alignment flag bits (mutually exclusive group in para+0x18)
# 0x800 is the stock default (left). 0x1/0x2/0x400 -> center/right/justify,
# verified empirically below (PALIGN_MAP).
PALIGN_LEFT = 0x800
PALIGN_CENTER = 0x1
PALIGN_RIGHT = 0x2
PALIGN_JUSTIFY = 0x400


def _on(el):
    """True unless the on/off element is explicitly disabled."""
    return el is not None and el.get(W + 'val') not in ('0', 'false', 'off', 'none')


def _on_attr(v):
    """True for an on/off attribute value that is set (w:default="1")."""
    return v in ('1', 'true', 'on')


def run_props(run, base=None, styles=None):
    """Return (styleMask, sizeHalfPt, colorBGR) for a w:r run element.
    base: style-inherited (mask, sz, color) tuple to start from.
    A character style (w:rStyle) merges between base and direct rPr."""
    mask, sz, color = (base if base else (0, -1, -1))
    rpr = run.find(W + 'rPr')
    rst = None
    if rpr is not None and styles:
        rs = rpr.find(W + 'rStyle')
        if rs is not None:
            rst = styles.get(rs.get(W + 'val'))
    for src in ((rst[0] if rst else None), rpr):
        if src is None:
            continue
        om, oc, osz, ocol = (src if isinstance(src, tuple)
                             else rpr_props(src))
        mask = (mask & ~oc) | om          # explicit-off bits clear inherited
        if osz != -1:
            sz = osz
        if ocol != -1:
            color = ocol
    return mask, sz, color


def para_props(p, styles):
    """Paragraph attrs for a w:p: returns dict or None.
    Keys: left,right,first (twips; hanging -> negative first), jc (TE flag bits),
    before,after (twips). Merges paragraph-style pPr then direct pPr."""
    ppr = p.find(W + 'pPr')
    st = None
    sid = None
    if ppr is not None:
        ps = ppr.find(W + 'pStyle')
        if ps is not None:
            sid = ps.get(W + 'val')
            st = styles.get(sid)
    out = {}
    # centered / right-aligned through the style chain (a caption style based
    # on a centered one, or the default paragraph style): the loop below only
    # sees the style's own pPr. Inherited left/justify stays unset, as before.
    inh = styles.get('\x00pjc', ({}, None))[0].get(
        sid or styles.get('\x00pdef', (None, None))[0])
    if inh in ('center', 'right', 'end'):
        out['jc'] = PALIGN_CENTER if inh == 'center' else PALIGN_RIGHT
    for src in ((st[1] if st else None), ppr):
        if src is None:
            continue
        ind = src.find(W + 'ind')
        if ind is not None:
            def tw(name):
                v = ind.get(W + name)
                return int(v) if v and v.lstrip('-').isdigit() else None
            v = tw('left') if tw('left') is not None else tw('start')
            if v is not None:
                out['left'] = v
            v = tw('right') if tw('right') is not None else tw('end')
            if v is not None:
                out['right'] = v
            if tw('firstLine') is not None:
                out['first'] = tw('firstLine')
            if tw('hanging') is not None:
                out['first'] = -tw('hanging')
        jc = src.find(W + 'jc')
        if jc is not None:
            v = jc.get(W + 'val')
            out['jc'] = {'center': PALIGN_CENTER, 'right': PALIGN_RIGHT,
                         'end': PALIGN_RIGHT, 'both': PALIGN_JUSTIFY,
                         'distribute': PALIGN_JUSTIFY}.get(v, PALIGN_LEFT)
        sp = src.find(W + 'spacing')
        if sp is not None:
            for k, dst in (('before', 'before'), ('after', 'after')):
                v = sp.get(W + k)
                if v and v.isdigit():
                    out[dst] = int(v)
    return out or None


def _merge_props(base, over):
    """Cascade: `over` overrides `base` per field (-1 = inherit base's).
    Tuples are (mask, clearMask, sz, color) — clearMask removes inherited
    bits (e.g. <w:b w:val="0"/> beats a bold base style)."""
    if not over:
        return base
    mask, clr, sz, color = base
    om, oc, osz, ocol = over
    return (((mask & ~oc) | om), ((clr | oc) & ~om),
            osz if osz != -1 else sz,
            ocol if ocol != -1 else color)


def para_style_fmt(p, styles):
    """style-inherited (mask, sz, color) base for runs of this paragraph.
    docDefaults supplies the lowest-priority values."""
    dd = styles.get('\x00docdef')
    base = dd[0] if dd else (0, 0, -1, -1)
    ppr = p.find(W + 'pPr')
    if ppr is not None:
        ps = ppr.find(W + 'pStyle')
        if ps is not None:
            st = styles.get(ps.get(W + 'val'))
            if st:
                base = _merge_props(base, st[0])
    return (base[0], base[2], base[3])


# East Asian fonts that draw '～' (U+FF5E) at mid-height, by the start of the
# name (measured). 바탕, 굴림, 돋움, 궁서 and the HY fonts draw it raised, as
# NKEditor does; an unlisted font keeps the char as it is.
MID_TILDE_FONTS = ('맑은 고딕', 'malgun gothic', '함초롬', 'hcr ', '한컴',
                   'hancom', 'noto s')


def _ea_font(rpr, theme):
    """The East Asian font a w:rPr names (theme fonts resolved), or None."""
    rf = rpr.find(W + 'rFonts') if rpr is not None else None
    if rf is None:
        return None
    t = rf.get(W + 'eastAsiaTheme')
    if t:
        return theme.get('major' if t.startswith('major') else 'minor')
    return rf.get(W + 'eastAsia')


def _theme_ea_fonts(zf):
    """{'major'/'minor': Korean font} of the document theme."""
    out = {}
    try:
        root = ET.fromstring(zf.read('word/theme/theme1.xml'))
    except (KeyError, ET.ParseError):
        return out
    for k in ('major', 'minor'):
        f = root.find('.//' + A + k + 'Font')
        if f is None:
            continue
        ea = f.find(A + 'ea')
        name = ea.get('typeface') if ea is not None else None
        if not name:
            name = next((x.get('typeface') for x in f.findall(A + 'font')
                         if x.get('script') == 'Hang'), None)
        if name:
            out[k] = name
    return out


def mid_tilde_font(r, p, styles):
    """True when run `r` of paragraph `p` is set in a MID_TILDE_FONTS font.
    '～' is always drawn in the East Asian font: the run's own, else its
    character style's, the paragraph style's, the document default."""
    fonts, theme = styles.get('\x00eaf', (({}, {}), None))[0]
    rpr = r.find(W + 'rPr')
    name = _ea_font(rpr, theme)
    if not name and rpr is not None:
        rs = rpr.find(W + 'rStyle')
        name = fonts.get(rs.get(W + 'val')) if rs is not None else None
    if not name:
        ps = p.find(W + 'pPr/' + W + 'pStyle')
        sid = (ps.get(W + 'val') if ps is not None
               else styles.get('\x00pdef', (None, None))[0])
        name = fonts.get(sid) or fonts.get(None)
    return bool(name) and name.lower().startswith(MID_TILDE_FONTS)


def rpr_props(rpr):
    """(mask, clearMask, sizeHalfPt, colorBGR) from a w:rPr element
    (-1 = unspecified; clearMask = bits explicitly turned off)."""
    mask = clr = 0
    sz = color = -1
    if rpr is None:
        return mask, clr, sz, color
    for tag, bit in ((W + 'b', STYLE_BOLD), (W + 'i', STYLE_ITALIC),
                     (W + 'strike', STYLE_STRIKE), (W + 'dstrike', STYLE_STRIKE)):
        el = rpr.find(tag)
        if el is not None:
            if _on(el):
                mask |= bit
            else:
                clr |= bit
    u = rpr.find(W + 'u')
    if u is not None:
        if u.get(W + 'val') not in ('none', '0', 'false', 'off'):
            mask |= STYLE_UNDERLINE
        else:
            clr |= STYLE_UNDERLINE
    va = rpr.find(W + 'vertAlign')
    if va is not None:
        v = va.get(W + 'val')
        if v == 'subscript':
            mask, clr = (mask | STYLE_SUB) & ~STYLE_SUPER, clr | STYLE_SUPER
        elif v == 'superscript':
            mask, clr = (mask | STYLE_SUPER) & ~STYLE_SUB, clr | STYLE_SUB
        else:
            clr |= STYLE_SUB | STYLE_SUPER    # 'baseline' clears both
    szel = rpr.find(W + 'sz')
    if szel is not None:
        try:
            sz = int(szel.get(W + 'val'))
        except (TypeError, ValueError):
            pass
    cel = rpr.find(W + 'color')
    if cel is not None:
        cv = cel.get(W + 'val')
        if cv and cv != 'auto':
            try:
                rgb = int(cv, 16)
                color = (rgb & 0xFF) << 16 | (rgb & 0xFF00) | (rgb >> 16) & 0xFF
            except ValueError:
                pass
    return mask, clr, sz, color


def load_styles(zf):
    """styleId -> (runProps tuple, pPr element) from styles.xml."""
    out = {}
    try:
        root = ET.fromstring(zf.read('word/styles.xml'))
    except KeyError:
        return out
    raw = {}  # sid -> (props, basedOnId, pPr)
    for st in root.findall(W + 'style'):
        sid = st.get(W + 'styleId')
        if sid is None:
            continue
        bo = st.find(W + 'basedOn')
        raw[sid] = (rpr_props(st.find(W + 'rPr')),
                    bo.get(W + 'val') if bo is not None else None,
                    st.find(W + 'pPr'))

    # Resolve w:basedOn chains so each style's effective props include inherited
    # values (e.g. a body style that only overrides some attributes).
    def resolved(sid, seen=()):
        if sid in seen or sid not in raw:
            return (0, 0, -1, -1)
        props, boid, _ = raw[sid]
        base = resolved(boid, seen + (sid,)) if boid else (0, 0, -1, -1)
        return _merge_props(base, props)

    for sid, (_, _, ppr) in raw.items():
        out[sid] = (resolved(sid), ppr)

    # paragraph alignment through the basedOn chain (see para_props), and the
    # default paragraph style a paragraph without w:pStyle takes
    def chain_jc(sid, seen=()):
        while sid and sid not in seen and sid in raw:
            seen += (sid,)
            ppr = raw[sid][2]
            jc = ppr.find(W + 'jc') if ppr is not None else None
            if jc is not None and jc.get(W + 'val'):
                return jc.get(W + 'val')
            sid = raw[sid][1]
        return None
    # (value, None) like every other entry: load_numbering unpacks pairs
    out['\x00pjc'] = ({sid: chain_jc(sid) for sid in raw}, None)
    for st in root.findall(W + 'style'):
        if st.get(W + 'type') == 'paragraph' and _on_attr(st.get(W + 'default')):
            out['\x00pdef'] = (st.get(W + 'styleId'), None)
            break
    # East Asian font per style through the basedOn chain; None = docDefaults
    theme = _theme_ea_fonts(zf)
    own = {st.get(W + 'styleId'): _ea_font(st.find(W + 'rPr'), theme)
           for st in root.findall(W + 'style')}

    def chain_font(sid, seen=()):
        while sid and sid not in seen and sid in raw:
            if own.get(sid):
                return own[sid]
            seen += (sid,)
            sid = raw[sid][1]
        return None
    fonts = {sid: chain_font(sid) for sid in raw}
    fonts[None] = _ea_font(root.find(
        W + 'docDefaults/' + W + 'rPrDefault/' + W + 'rPr'), theme)
    out['\x00eaf'] = ((fonts, theme), None)
    # docDefaults: the document-wide run-property base (default font size etc.)
    dd = root.find(W + 'docDefaults')
    if dd is not None:
        rpr = dd.find('.//' + W + 'rPrDefault/' + W + 'rPr')
        if rpr is None:
            rpr = dd.find('.//' + W + 'rPr')
        if rpr is not None:
            out['\x00docdef'] = (rpr_props(rpr), None)
    return out


def load_rels(zf):
    """rId -> media target (e.g. 'media/image1.tif') from document rels."""
    out = {}
    try:
        root = ET.fromstring(zf.read('word/_rels/document.xml.rels'))
    except KeyError:
        return out
    for rel in root:
        rid = rel.get('Id')
        tgt = rel.get('Target', '')
        typ = rel.get('Type', '')
        if rid and 'image' in typ.lower():
            if not tgt.startswith('word/'):
                tgt = 'word/' + tgt.lstrip('/')
            out[rid] = tgt
    return out


def img_px_dims(data):
    """Return (width_px, height_px, dpi) from image file bytes, or None."""
    try:
        # PNG
        if data[:8] == b'\x89PNG\r\n\x1a\n':
            w, h = struct.unpack('>II', data[16:24])
            dpi = None
            # pHYs chunk
            i = 8
            while i + 8 < len(data):
                ln, typ = struct.unpack('>I4s', data[i:i + 8])
                if typ == b'pHYs' and ln >= 9:
                    xppm, yppm, unit = struct.unpack('>IIB', data[i + 8:i + 17])
                    if unit == 1 and xppm:
                        dpi = int(xppm * 0.0254)
                    break
                i += 8 + ln + 4
            return w, h, dpi
        # GIF
        if data[:6] in (b'GIF87a', b'GIF89a'):
            w, h = struct.unpack('<HH', data[6:10])
            return w, h, None
        # BMP
        if data[:2] == b'BM':
            w, h = struct.unpack('<ii', data[18:26])
            xppm = struct.unpack('<i', data[38:42])[0]
            dpi = int(xppm * 0.0254) if xppm else None
            return abs(w), abs(h), dpi
        # JPEG — parse SOF
        if data[:2] == b'\xff\xd8':
            i = 2
            while i + 9 < len(data):
                if data[i] == 0xff and data[i + 1] in (0xc0, 0xc1, 0xc2, 0xc5, 0xc6, 0xc7):
                    h, w = struct.unpack('>HH', data[i + 5:i + 9])
                    return w, h, None
                if data[i] == 0xff and data[i + 1] not in (0xff, 0x00) and data[i + 1] != 0xd8:
                    ln = struct.unpack('>H', data[i + 2:i + 4])[0]
                    i += 2 + ln
                else:
                    i += 1
            return None
        # TIFF (II / MM)
        if data[:2] in (b'II', b'MM'):
            fmt = '<' if data[:2] == b'II' else '>'
            ifd = struct.unpack(fmt + 'I', data[4:8])[0]
            n = struct.unpack(fmt + 'H', data[ifd:ifd + 2])[0]
            w = h = None
            xd = yd = None
            for i in range(n):
                e = ifd + 2 + i * 12
                tag, typ, cnt, val = struct.unpack(fmt + 'HHII', data[e:e + 12])
                if tag == 256:
                    w = val
                elif tag == 257:
                    h = val
                elif tag == 282:
                    xd = struct.unpack(fmt + 'II', data[val:val + 8])
                elif tag == 283:
                    yd = struct.unpack(fmt + 'II', data[val:val + 8])
            dpi = None
            if xd and xd[1]:
                dpi = xd[0] // xd[1]
            if w and h:
                return w, h, dpi
    except Exception:
        pass
    return None


# Subtrees whose content is not part of the visible document text:
# tracked deletions / move sources and property blocks.
MC = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
SKIP_SUBTREES = (W + 'del', W + 'moveFrom', W + 'pPr', W + 'rPr',
                 M + 'ctrlPr')
# mc:AlternateContent carries the same content twice (Choice + Fallback);
# reading both duplicates text-box text and images. Per the OOXML
# markup-compatibility rule we take the first Choice whose Requires prefixes
# we understand — DrawingML shapes/groups/canvases (their w:drawing holds the
# picture or text box) — and otherwise the Fallback (e.g. w16se:symEx emoji
# symbols, whose Fallback is the plain w:t character).
MC_UNDERSTOOD = {'wps', 'wpg', 'wpc', 'wpi', 'wp14', 'w14', 'a14'}


def mc_select(ac):
    """The branch of an mc:AlternateContent to read (or None)."""
    for alt in ac:
        if alt.tag == MC + 'Choice':
            req = (alt.get('Requires') or '').split()
            if req and all(r in MC_UNDERSTOOD for r in req):
                return alt
        elif alt.tag == MC + 'Fallback':
            return alt
    return None


def _find_skip_txbx(node, tag):
    """First descendant `tag` of node, not descending into text-box content
    (a text box's own pictures are handled when its paragraphs are walked)."""
    for ch in node:
        if ch.tag == W + 'txbxContent' or ch.tag in SKIP_SUBTREES:
            continue
        if ch.tag == MC + 'AlternateContent':
            ch = mc_select(ch)
            if ch is None:
                continue
        if ch.tag == tag:
            return ch
        hit = _find_skip_txbx(ch, tag)
        if hit is not None:
            return hit
    return None


def _math_text(node):
    """Linear text of an m:oMath, without tracked-deleted runs."""
    out = []
    for ch in node:
        if ch.tag in SKIP_SUBTREES:
            continue
        if ch.tag == M + 't':
            out.append(ch.text or '')
        out.append(_math_text(ch))
    return ''.join(out)


def main_story_omaths(root):
    """m:oMath elements in the order Word's doc.OMaths enumerates them:
    document order, main story only (text boxes and VML fallbacks are other
    stories / duplicates), tracked-deleted equations included. EqRender keys
    its eqNNNN.tif files by this ordinal."""
    out = []

    def walk(node):
        for ch in node:
            if ch.tag == W + 'txbxContent':
                continue
            if ch.tag == MC + 'AlternateContent':
                ch = mc_select(ch)
                if ch is None:
                    continue
            if ch.tag == M + 'oMath':
                out.append(ch)
            else:
                walk(ch)
    walk(root)
    return out


def top_level_tables(node):
    """The w:tbl elements that are not inside another table or a text box."""
    out = []
    for ch in node:
        if ch.tag == W + 'tbl':
            out.append(ch)
        elif ch.tag != W + 'txbxContent':
            out.extend(top_level_tables(ch))
    return out


# --- list numbering ----------------------------------------------------------
# Word list labels (bullets, "1.", "a)") are not text in document.xml - they
# come from numbering.xml - so they used to vanish (an English PCT spec: "- startPRB",
# "○ 3", "2."; a domestic spec: 64 "-"/"•" bullets) while the filed .hlt files carry
# them as text. Paragraph-number lists ("[%1]", "[00%1]" -> [0001]) are
# skipped: NKEditor numbers paragraphs itself.
NUMBERING = {}            # per document, filled by parse_docx

BULLET_MAP = {'': '•', '': '■', '': '□', '': '▶',
              '': '√', '': '―', '': '◆', '': '■',
              '': '●', '': '→', '': '⇒', 'o': '○',
              '': '○', '': '•'}


def load_numbering(zf, styles):
    try:
        root = ET.fromstring(zf.read('word/numbering.xml'))
    except KeyError:
        return {}
    absl = {}                                 # abstractNumId -> {ilvl: lvl}
    for a in root.findall(W + 'abstractNum'):
        lv = {}
        for l in a.findall(W + 'lvl'):
            def val(tag, d=None):
                e = l.find(W + tag)
                return e.get(W + 'val') if e is not None else d
            lv[int(l.get(W + 'ilvl', '0'))] = {
                'fmt': val('numFmt', 'decimal'), 'text': val('lvlText', ''),
                'start': int(val('start', '1') or 1),
                'suff': val('suff', 'tab')}
        absl[a.get(W + 'abstractNumId')] = lv
    nums = {}                                 # numId -> (aid, {ilvl: start})
    for n in root.findall(W + 'num'):
        an = n.find(W + 'abstractNumId')
        if an is None:
            continue
        ov = {}
        for o in n.findall(W + 'lvlOverride'):
            so = o.find(W + 'startOverride')
            if so is not None:
                ov[int(o.get(W + 'ilvl', '0'))] = int(so.get(W + 'val'))
        nums[n.get(W + 'numId')] = (an.get(W + 'val'), ov)
    snum = {}                                 # styleId -> (numId, ilvl)
    for sid, (_props, ppr) in styles.items():
        np_ = ppr.find(W + 'numPr') if ppr is not None else None
        if np_ is not None:
            e = np_.find(W + 'numId')
            i = np_.find(W + 'ilvl')
            if e is not None:
                snum[sid] = (e.get(W + 'val'),
                             int(i.get(W + 'val')) if i is not None else 0)
    return {'abs': absl, 'nums': nums, 'snum': snum, 'ctr': {},
            'started': set()}


def _fmt_num(n, fmt):
    if fmt in ('lowerLetter', 'upperLetter'):
        s = ''
        while n > 0:
            n, r = divmod(n - 1, 26)
            s = chr(97 + r) + s
        return s.upper() if fmt == 'upperLetter' else s
    if fmt in ('lowerRoman', 'upperRoman'):
        out = ''
        for v, r in ((1000, 'm'), (900, 'cm'), (500, 'd'), (400, 'cd'),
                     (100, 'c'), (90, 'xc'), (50, 'l'), (40, 'xl'), (10, 'x'),
                     (9, 'ix'), (5, 'v'), (4, 'iv'), (1, 'i')):
            while n >= v:
                out += r
                n -= v
        return out.upper() if fmt == 'upperRoman' else out
    if fmt == 'ganada' and 1 <= n <= 14:
        return '가나다라마바사아자차카타파하'[n - 1]
    if fmt == 'chosung' and 1 <= n <= 14:
        return 'ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ'[n - 1]
    if fmt == 'decimalEnclosedCircle' and 1 <= n <= 20:
        return chr(0x2460 + n - 1)
    if fmt == 'decimalZero':
        return '%02d' % n
    return str(n)


def list_label(p, styles):
    """The visible list label of paragraph `p` ('' if none), advancing the
    document's list counters."""
    if not NUMBERING:
        return ''
    ppr = p.find(W + 'pPr')
    nid, il = None, 0
    if ppr is not None:
        np_ = ppr.find(W + 'numPr')
        if np_ is not None:
            e = np_.find(W + 'numId')
            i = np_.find(W + 'ilvl')
            nid = e.get(W + 'val') if e is not None else None
            il = int(i.get(W + 'val')) if i is not None else 0
        if nid is None:
            ps = ppr.find(W + 'pStyle')
            if ps is not None and ps.get(W + 'val') in NUMBERING['snum']:
                nid, il2 = NUMBERING['snum'][ps.get(W + 'val')]
                il = il if np_ is not None and np_.find(W + 'ilvl') is not None \
                    else il2
    if not nid or nid == '0' or nid not in NUMBERING['nums']:
        return ''
    aid, ov = NUMBERING['nums'][nid]
    lv = NUMBERING['abs'].get(aid, {})
    if il not in lv:
        return ''
    ctr = NUMBERING['ctr'].setdefault(aid, {})
    if nid not in NUMBERING['started']:
        NUMBERING['started'].add(nid)
        for k, v in ov.items():             # "restart numbering" instance
            ctr[k] = v - 1
    ctr[il] = ctr.get(il, lv[il]['start'] - 1) + 1
    for k in [k for k in ctr if k > il]:
        del ctr[k]
    lvl = lv[il]
    text = lvl['text']
    if '[' in text or '【' in text:
        return ''                           # paragraph number: NKEditor's job
    if lvl['fmt'] == 'none':
        return ''
    if lvl['fmt'] == 'bullet':
        label = BULLET_MAP.get(text, text)
    else:
        def sub(m):
            k = int(m.group(1)) - 1
            f = lv.get(k, lvl)['fmt']
            return _fmt_num(ctr.get(k, lv.get(k, lvl)['start']), f)
        label = re.sub(r'%(\d)', sub, text)
    if not label.strip():
        return ''
    return label + ('' if lvl['suff'] == 'nothing' else ' ')


def _display_math_jc(p, styles):
    """Alignment (TE flag) of a paragraph that holds nothing but display
    equations (m:oMathPara): Word places those by the equation's own
    justification - m:oMathParaPr/m:jc, else the document default
    (settings.xml m:defJc), else centered - whatever the paragraph's w:jc
    says. None for any other paragraph."""
    maths = [ch for ch in p if ch.tag == M + 'oMathPara']
    if not maths:
        return None
    for ch in p:
        if ch.tag in SKIP_SUBTREES or ch.tag in (
                M + 'oMathPara', W + 'bookmarkStart', W + 'bookmarkEnd',
                W + 'proofErr'):
            continue
        if ch.tag == W + 'r' and not any(
                t.tag in (W + 'drawing', W + 'pict', W + 'object') or
                (t.tag == W + 't' and (t.text or '').strip()) for t in ch):
            continue
        return None             # text, pictures or inline math beside it
    jc = None
    pr = maths[0].find(M + 'oMathParaPr')
    j = pr.find(M + 'jc') if pr is not None else None
    if j is not None:
        jc = j.get(M + 'val')
    if not jc:
        jc = styles.get('\x00mjc', (None, None))[0]
    return {'left': PALIGN_LEFT, 'right': PALIGN_RIGHT}.get(jc, PALIGN_CENTER)


def para_runs(p, styles, rels, media, eqs=None):
    """Extract (runs, images, paraProps) from a w:p paragraph element.
    runs: [(text, mask, sizeHalfPt, colorBGR)];
    images: [(mediaTarget, cx, cy, pos)] — pos = text offset where the
    image sits inside the paragraph (for inline emission).
    OMML equations (m:oMath): `eqs` = (ordinal_by_element, {ordinal:
    (tif, w_mm, h_mm)}); a rendered equation is spliced in at its text
    offset, any other degrades to linear m:t text (submission rules only
    forbid non-image content in 식별항목, which we never emit, so plain text
    stays legal).
    The paragraph is walked as a tree (not p.iter()) so that runs nested in
    hyperlinks/fields/sdt are read exactly once, tracked deletions are
    skipped, and a text box's content is read once (Choice, not Fallback)."""
    base = para_style_fmt(p, styles)
    pp = para_props(p, styles)
    mjc = _display_math_jc(p, styles)
    if mjc is not None:
        pp = dict(pp or {})
        pp['jc'] = mjc
    runs = []
    images = []
    nchar = [0]
    eq_ord, eq_img = eqs if eqs else ({}, {})

    # raw (pre-substitution) paragraph text and, per report row added
    # here, the offset of its char in it: the 문맥 column is cut from this
    # around the char once the whole paragraph is read (it used to be the
    # first 40 chars of the run, which often did not contain the char)
    raw = []
    rawlen = [0]
    hits = []

    def add_text(text, mask, sz, color, ctx=None, mid=False):
        """Text of a run; a letter with combining marks in it goes in as a
        picture or as plain letters (see combining_clusters)."""
        if not text:
            return
        if (_MARK_START.match(text) and runs and raw
                and (not images or images[-1][3] < nchar[0])
                and runs[-1][0][-1:] == raw[-1][-1:]
                and not raw[-1][-1:].isspace()):
            # Word put the mark in a run of its own: take its letter back
            t0 = runs[-1][0]
            text = t0[-1] + text
            mask = runs[-1][1]
            runs[-1] = (t0[:-1],) + tuple(runs[-1][1:])
            if not runs[-1][0]:
                runs.pop()
            raw[-1] = raw[-1][:-1]
            rawlen[0] -= 1
            nchar[0] -= 1
        done = 0
        for a, b, kind, plain in combining_clusters(text, ''.join(raw)[-40:]):
            cl = text[a:b]
            hit = None
            if kind == 'mark':
                if COMB_DIR:
                    hit = add_combining(cl, mask)
                if not hit and len(cl) > 1:
                    continue            # letter stays, marks go (reported)
            add_plain(text[done:a], mask, sz, color, ctx, mid)
            if hit:
                images.append(hit + (nchar[0],))
            else:
                runs.append((plain, mask, sz, color))
                nchar[0] += len(plain)
            if hit or plain != unicodedata.normalize('NFC', cl):
                hits.append((len(CHAR_REPORT), rawlen[0]))
                CHAR_REPORT.append((cl, '(그림)' if hit else plain,
                                    ctx or ''))
            raw.append(cl)
            rawlen[0] += len(cl)
            done = b
        add_plain(text[done:], mask, sz, color, ctx, mid)

    def add_combining(cl, mask):
        """(media target, cx, cy) of the picture of `cl`, or None."""
        style = mask & (STYLE_BOLD | STYLE_ITALIC | STYLE_SUB | STYLE_SUPER)
        key = '%s%s:%x' % (COMB_PREFIX, unicodedata.normalize('NFC', cl),
                           style)
        if key not in COMB_SIZES:
            path = os.path.join(COMB_DIR, 'cmb%04d.tif' % len(COMB_SIZES))
            try:
                size = combining_tiff(cl, style, path)
            except Exception as e:
                size = None
                WARNINGS.append('결합 문자 %s: 그림으로 바꾸지 못함 (%r)'
                                % (cl, e))
            COMB_SIZES[key] = size and (path,) + size
        if not COMB_SIZES[key]:
            return None
        path, w_mm, h_mm = COMB_SIZES[key]
        media[key] = path
        return key, w_mm * 36000, h_mm * 36000

    def add_plain(text, mask, sz, color, ctx=None, mid=False):
        if text:
            k0 = len(CHAR_REPORT)
            pos = []
            clean = sanitize_text(text, CHAR_REPORT, ctx or '', pos, mid)
            for k, off in zip(range(k0, len(CHAR_REPORT)), pos):
                hits.append((k, rawlen[0] + off))
            raw.append(text)
            rawlen[0] += len(text)
            text = clean
            if text:
                runs.append((text, mask, sz, color))
                nchar[0] += len(text)

    def add_image(node):
        # embedded image rel id and display extent of a w:drawing / w:pict
        rid = None
        cx = cy = None
        ext = _find_skip_txbx(node, WP + 'extent')
        if ext is not None:
            cx = int(ext.get('cx', '0'))
            cy = int(ext.get('cy', '0'))
        blip = _find_skip_txbx(node, A + 'blip')
        if blip is not None:
            rid = blip.get(R + 'embed') or blip.get(R + 'link')
        if rid is None:
            imd = _find_skip_txbx(node, V + 'imagedata')
            if imd is not None:
                rid = imd.get(R + 'id')
            # VML (w:pict, OLE w:object previews such as MathType) carries
            # its size in the v:shape style, not a wp:extent
            shp = _find_skip_txbx(node, V + 'shape')
            if cx is None and shp is not None:
                st = dict(kv.split(':', 1) for kv in
                          (shp.get('style') or '').replace(' ', '').split(';')
                          if ':' in kv)

                def emu(v):
                    m = re.match(r'^([\d.]+)(pt|in|cm|mm|px)?$', v or '')
                    if not m:
                        return None
                    f = {'pt': 12700, 'in': 914400, 'cm': 360000,
                         'mm': 36000, 'px': 9525, None: 12700}[m.group(2)]
                    return int(float(m.group(1)) * f)
                cx, cy = emu(st.get('width')), emu(st.get('height'))
        if rid and rid in rels:
            tgt = rels[rid]
            if tgt in media:
                images.append((tgt, cx, cy, nchar[0]))

    def do_math(node):
        n = eq_ord.get(id(node))
        hit = eq_img.get(n) if n is not None else None
        if hit:
            # Word equation rendered by EqRender — registered under a
            # '@eq<N>' pseudo target
            tif, w_mm, h_mm = hit
            key = '@eq%d' % n
            media[key] = tif
            images.append((key, int(round(w_mm * 36000)),
                           int(round(h_mm * 36000)), nchar[0]))
        else:
            text = _math_text(node)
            add_text(text, 0, base[1], base[2], '(수식) ')

    def do_run(r):
        mask, sz, color = run_props(r, base, styles)
        buf = []

        def flush():
            text = ''.join(buf)
            add_text(text, mask, sz, color,
                     mid='～' in text and mid_tilde_font(r, p, styles))
            del buf[:]
        run_children(r, buf, flush)
        flush()

    def run_children(r, buf, flush):
        for ch in r:
            tag = ch.tag
            if tag in SKIP_SUBTREES:
                continue
            if tag == W + 't':
                buf.append(ch.text or '')
            elif tag == W + 'tab':
                buf.append('\t')
            elif tag in (W + 'br', W + 'cr'):
                buf.append(' ')
            elif tag == W + 'noBreakHyphen':
                buf.append('-')
            elif tag in (W + 'drawing', W + 'pict', W + 'object'):
                # w:object = embedded OLE (MathType equations etc.): its VML
                # preview image is what Word shows - it used to be dropped
                # without a trace (a domestic spec: 5 inline objects)
                flush()
                add_image(ch)
                if tag != W + 'object':
                    walk(ch)            # text-box paragraphs, if any
            elif tag == MC + 'AlternateContent':
                alt = mc_select(ch)
                if alt is not None:
                    run_children(alt, buf, flush)
            elif tag == M + 'oMath':
                flush()
                do_math(ch)

    def walk(node):
        for ch in node:
            tag = ch.tag
            if tag in SKIP_SUBTREES:
                continue
            if tag == W + 'r':
                do_run(ch)
            elif tag == MC + 'AlternateContent':
                alt = mc_select(ch)
                if alt is not None:
                    walk(alt)
            elif tag == M + 'oMath':
                do_math(ch)
            elif tag == W + 'p' and nchar[0]:
                # paragraph inside a text box: keep it word-separated from
                # the surrounding text
                add_text(' ', 0, base[1], base[2])
                walk(ch)
            else:
                walk(ch)

    label = list_label(p, styles)
    if label and not ''.join(t.text or '' for t in p.iter(W + 't')) \
            .lstrip().startswith('【'):
        add_text(label, 0, base[1], base[2])
    walk(p)
    if hits:
        whole = ''.join(raw)
        for k, off in hits:
            o, r, lab = CHAR_REPORT[k]
            pre, post = char_context(whole, off, n=len(o))
            CHAR_REPORT[k] = (o, r, (lab + pre, post))
    return runs, images, pp


# NKEditor's body paragraph: first line indented 800 twips in a 165 mm column
BODY_INDENT_MM = 800 / 1440.0 * 25.4


def _table_centered(tbl, w_mm):
    """Should the picture of this w:tbl sit centered? Yes when the table is
    centered in the docx (w:tblPr/w:jc), and also when it is too wide to
    stand beside the body paragraph's first-line indent: such a table spans
    the text column in Word, which an indented picture would not."""
    tpr = tbl.find(W + 'tblPr')
    jc = tpr.find(W + 'jc') if tpr is not None else None
    if jc is not None and jc.get(W + 'val') == 'center':
        return True
    return w_mm > PAGE_MM[0] - BODY_INDENT_MM


def iter_paragraphs(parent, styles, rels, media, eqs=None,
                    tbls=None, tstate=None, depth=0):
    """Yield (run-list, image-list, paraProps) from body.

    A top-level w:tbl becomes an image-only paragraph holding its
    EqRender TIFF (spliced under a '@tbl<N>' pseudo target, like '@eq'),
    preserving the table's visual grid; when no rendered image exists for
    that ordinal — or the table is nested inside a cell — the old
    flatten-to-cell-paragraphs behaviour applies. A table too long for
    one picture arrives as several (tbls[N] is a list, top to bottom):
    '@tbl<N>', '@tbl<N>.2', ... in that one paragraph. The paragraph is
    centered when the table is (see _table_centered)."""
    for child in parent:
        if child.tag == W + 'p':
            yield para_runs(child, styles, rels, media, eqs)
        elif child.tag == W + 'sdt':
            # structured-document-tag is a container — its sdtContent holds
            # block-level w:p/w:tbl at the same depth (also fixes sdt
            # content being silently dropped and table ordinals drifting)
            content = child.find(W + 'sdtContent')
            if content is not None:
                yield from iter_paragraphs(content, styles, rels, media,
                                           eqs, tbls, tstate, depth)
        elif child.tag == W + 'tbl':
            hit = None
            if depth == 0 and tbls is not None and tstate is not None:
                tstate[0] += 1
                hit = tbls.get(tstate[0])
            if depth == 0 and NATIVE_TABLES:
                # 표로 넣기: the table itself, for a 【표 N】 item (see
                # build_patent_xml); a paragraph with no runs or images
                # that carries it in its props
                if tstate is not None and tbls is None:
                    tstate[0] += 1
                blk = table_block(child, styles, rels, media, eqs)
                blk['ord'] = tstate[0] if tstate is not None else 0
                yield ([], [], {'table': blk})
                continue
            if hit:
                imgs = []
                for k, (tif, w_mm, h_mm) in enumerate(hit):
                    key = ('@tbl%d' % tstate[0] if k == 0 else
                           '@tbl%d.%d' % (tstate[0], k + 1))
                    media[key] = tif
                    imgs.append((key, int(round(w_mm * 36000)),
                                 int(round(h_mm * 36000)), 0))
                yield ([], imgs, ({'jc': PALIGN_CENTER}
                                  if _table_centered(child, hit[0][1])
                                  else {}))
                continue
            for tr in child.findall(W + 'tr'):
                for tc in tr.findall(W + 'tc'):
                    for item in iter_paragraphs(tc, styles, rels, media, eqs,
                                                tbls, tstate, depth + 1):
                        # a cell paragraph of a table that became a list of
                        # paragraphs: marked, so that the structured build
                        # does not center the pieces of a broken-up table
                        if item[2]:
                            item[2]['cell'] = True
                        yield item


def iter_blocks(parent, styles, rels, media, eqs=None):
    """Like iter_paragraphs, but a top-level w:tbl stays a table (the
    의견서 path emits it as a native OASIS table, not an image).
    Yields ('p', (runs, images, pp)) and ('tbl', {'grid': [dxa..],
    'rows': [[cell..]..]}); cell = {'paras': [...], 'span': n,
    'vmerge': None|'restart'|'continue'}. Nested tables flatten into their
    cell's paragraphs."""
    for child in parent:
        if child.tag == W + 'p':
            yield 'p', para_runs(child, styles, rels, media, eqs)
        elif child.tag == W + 'sdt':
            content = child.find(W + 'sdtContent')
            if content is not None:
                yield from iter_blocks(content, styles, rels, media, eqs)
        elif child.tag == W + 'tbl':
            yield 'tbl', table_block(child, styles, rels, media, eqs)


def table_block(tbl, styles, rels, media, eqs=None):
    """A w:tbl as {'grid': [dxa..], 'rows': [[cell..]..]}; cell =
    {'paras': [...], 'span': n, 'vmerge': None|'restart'|'continue'}.
    Nested tables flatten into their cell's paragraphs."""
    grid = []
    tg = tbl.find(W + 'tblGrid')
    if tg is not None:
        for gc in tg.findall(W + 'gridCol'):
            v = gc.get(W + 'w') or '0'
            grid.append(int(v) if v.isdigit() else 0)
    rows = []
    for tr in tbl.findall(W + 'tr'):
        cells = []
        for tc in tr.findall(W + 'tc'):
            span, vm = 1, None
            tcpr = tc.find(W + 'tcPr')
            if tcpr is not None:
                gs = tcpr.find(W + 'gridSpan')
                if gs is not None and (gs.get(W + 'val') or '').isdigit():
                    span = max(1, int(gs.get(W + 'val')))
                v = tcpr.find(W + 'vMerge')
                if v is not None:
                    vm = v.get(W + 'val') or 'continue'
            cells.append({'paras': list(iter_paragraphs(
                tc, styles, rels, media, eqs, depth=1)),
                'span': span, 'vmerge': vm})
        rows.append(cells)
    return {'grid': grid, 'rows': rows}


def oasis_table(t, inline, ns=None, br='<br/>', width=None):
    """OASIS exchange-table XML of a table_block: <table><tgroup cols>
    <colspec colwidth/>... <tbody><row><entry ...>. Column widths in
    1/1800 inch (NKEditor's own unit in an exported 의견서), shrunk to
    `width` when wider. inline(runs, images) renders a cell paragraph;
    the paragraphs of a cell are joined with `br`. Vertical merges become
    morerows, horizontal ones namest/nameend. ns: the xmlns of <tgroup>
    (the KIPO schemas take the OASIS namespace there; the PCT DTD has
    none)."""
    width = width or OPN_TABLE_WIDTH
    rows = t['rows']
    ncol = max([len(t['grid'])] +
               [sum(c['span'] for c in r) for r in rows] or [1])
    grid = (t['grid'] + [0] * ncol)[:ncol]
    if not any(grid):
        grid = [1] * ncol
    grid = [g or max(1, sum(grid) // ncol) for g in grid]
    widths = [g * 1800 // 1440 for g in grid]      # dxa -> 1/1800 inch
    if sum(widths) > width:
        widths = [w * width // sum(widths) for w in widths]
    pos = []                          # per row: [(col, cell)]
    for r in rows:
        col, lst = 1, []
        for c in r:
            lst.append((col, c))
            col += c['span']
        pos.append(lst)
    L = ['<table>', '<tgroup%s cols="%d">' % (
        " xmlns='%s'" % ns if ns else '', ncol)]
    for i, w in enumerate(widths):
        L.append('<colspec colnum="%d" colname="col%d" colwidth="%d"/>'
                 % (i + 1, i + 1, max(1, w)))
    L.append('<tbody>')
    for ri, lst in enumerate(pos):
        L.append('<row>')
        for col, c in lst:
            if c['vmerge'] == 'continue':
                continue
            more = 0
            if c['vmerge'] == 'restart':
                for below in pos[ri + 1:]:
                    if any(bc == col and b['vmerge'] == 'continue'
                           for bc, b in below):
                        more += 1
                    else:
                        break
            parts = [inline(runs, imgs) for runs, imgs, _pp in c['paras']]
            while parts and not parts[-1].strip():
                parts.pop()
            first_pp = c['paras'][0][2] if c['paras'] else None
            jc = (first_pp or {}).get('jc')
            a = {PALIGN_CENTER: 'center', PALIGN_RIGHT: 'right'}.get(
                jc, 'justify')
            attrs = 'align="%s"' % a
            if c['span'] > 1:
                attrs += ' namest="col%d" nameend="col%d"' % (
                    col, col + c['span'] - 1)
            else:
                attrs += ' colname="col%d"' % col
            if more:
                attrs += ' morerows="%d"' % more
            L.append('<entry %s>%s</entry>' % (attrs, br.join(parts)))
        L.append('</row>')
    L.append('</tbody></tgroup></table>')
    return ''.join(L)


# --- KIPO structured-document support -------------------------------------
# A real e-filing .hlt is a structured (SGML-tagged) document: the section
# headings are element boundaries that feed the structure tree and the
# 제출파일 export, not just styled text. The element set lives in the .frm
# skeleton (we use Patentd.frm). DOCX patent specs already mark sections with
# 【…】 headings; we map each onto the skeleton element whose marker matches.
#
# Keys below are the docx heading text with 【】 and whitespace stripped;
# values are the exact marker text the skeleton uses (spaces preserved).
ELEM_ALIASES = {
    '요약서': '요약서', '요약': '요약', '초록': '요약',
    '대표도': '대표도', '색인어': '색인어', '명세서': '명세서',
    '발명의명칭': '발명의 명칭', '발명의명세': '발명의 명칭',
    '발명의상세한설명': '발명의 상세한 설명', '발명의설명': '발명의 상세한 설명',
    '기술분야': '기술분야', '기술분야및배경기술': '기술분야',
    '배경기술': '배경기술', '발명의배경이되는기술': '배경기술',
    '배경이되는기술': '배경기술', '종래기술': '배경기술', '종래의기술': '배경기술',
    '종래기술설명': '배경기술', '선행기술': '배경기술',
    '발명의내용': '발명의 내용',
    '발명의목적': '해결하고자 하는 과제', '발명의과제': '해결하고자 하는 과제',
    '발명이해결하고자하는과제': '해결하고자 하는 과제',
    '발명이이루고자하는기술적과제': '해결하고자 하는 과제',
    '해결하고자하는과제': '해결하고자 하는 과제', '해결하려는과제': '해결하고자 하는 과제',
    '해결하고자하는기술적과제': '해결하고자 하는 과제', '기술적과제': '해결하고자 하는 과제',
    '과제의해결수단': '과제 해결 수단', '과제해결수단': '과제 해결 수단',
    '기술적해결방법': '과제 해결 수단', '발명의구성': '과제 해결 수단',
    '발명을달성하기위한수단': '과제 해결 수단',
    '발명의효과': '효과', '효과': '효과', '유리한효과': '효과', '발명의작용효과': '효과',
    '발명을실시하기위한구체적인내용': '발명의 실시를 위한 구체적인 내용',
    '발명의실시를위한구체적인내용': '발명의 실시를 위한 구체적인 내용',
    '발명을실시하기위한형태': '발명의 실시를 위한 구체적인 내용',
    '발명의실시를위한형태': '발명의 실시를 위한 구체적인 내용',
    '발명을실시하기위한방법': '발명의 실시를 위한 구체적인 내용',
    '구체적인실시예': '발명의 실시를 위한 구체적인 내용',
    '도면의간단한설명': '도면의 간단한 설명', '간단한도면설명': '도면의 간단한 설명',
    '도면설명': '도면의 간단한 설명', '부호의설명': '도면의 간단한 설명',
    '특허청구범위': '특허청구범위', '청구범위': '특허청구범위', '청구의범위': '특허청구범위',
    '청구항': '청구항 1',
    '도면': '도면', '서열목록': '서열목록', '서열목록프리텍스트': '서열목록',
}

# Element names whose docx heading carries a number that must be preserved in
# the body (청구항 1..N, 도 1..N): the skeleton has a single slot for them, so
# we keep the heading text as a content line rather than dropping it.
ELEM_KEEP_HEADING = ('청구항', '도 ')


def _norm_tag(s):
    return re.sub(r'\s+', '', s)


def canon_element(text):
    """If `text` is a patent section heading (【tag】 or a bare known element
    name), return (skeleton element display name, keep_heading). Else None."""
    t = text.strip()
    if not t:
        return None
    m = re.match(r'^【\s*(.+?)\s*】\s*$', t)
    if not m:
        return None                      # only 【…】 markers delimit sections
    inner = _norm_tag(m.group(1))
    # 청구항 N / 도 N carry an index -> map to the single skeleton slot but keep
    # the heading line so the number is preserved as visible content.
    mnum = re.match(r'^(청구항|도)\s*(\d+)', m.group(1))
    if mnum:
        base = mnum.group(1)
        tgt = '청구항 1' if base == '청구항' else '도 1'
        return (tgt, True)
    if inner in ELEM_ALIASES:
        return (ELEM_ALIASES[inner], False)
    return None


def clean_text(s):
    # strip chars that are control codes in the hlt text stream
    return re.sub(r'[\x00-\x08\x0b\x0e-\x1f]', '', s)


# --- KIPO-supported character set ------------------------------------------
# https://www.patent.go.kr/.../word.do lists every glyph the KIPO editor
# recognizes (KS X 1001 Hangul + 특수문자 + ASCII). Anything outside the set
# cannot survive the .hlt — it would turn into '?' at CP949 encode time. We
# substitute the closest supported glyph and record every change for review.
KIPO_CHARS_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                               'kipo_chars.txt')
_KIPO_CHARS = None


def kipo_chars():
    """The set of characters the KIPO editor can represent."""
    global _KIPO_CHARS
    if _KIPO_CHARS is None:
        try:
            with open(KIPO_CHARS_FILE, encoding='utf-8') as f:
                _KIPO_CHARS = set(f.read())
        except OSError:
            _KIPO_CHARS = None
    return _KIPO_CHARS


# Unsupported char -> ordered candidate replacements (first fully-supported
# wins). Multi-char strings are allowed ('‼'->'!!').
CHAR_SUBS = {
    '‖': ['∥'], '≈': ['≒', '≃'], '≅': ['≒'], '∼': ['∽', '~'], 'Ω': ['Ω'],
    '‐': ['-'], '‑': ['-'], '‒': ['-'], '–': ['-'], '—': ['―', '-'],
    '©': ['(C)'], '®': ['Ⓡ', '(R)'], '℗': ['(P)'],
    '°': ['˚'], '•': ['·'], '․': ['.'], '‥': ['..'],
    '‼': ['!!'], '⁉': ['!?'], '⁈': ['?!'], '⁇': ['??'],
    '㏒': ['log'], '㏑': ['ln'],
    '◦': ['ㅇ'], '∘': ['ㅇ'],
    'Ⓐ': ['(A)'], 'Ⓑ': ['(B)'], 'Ⓒ': ['(C)'], 'Ⓓ': ['(D)'],
    'µ': ['μ'],
    '’': ["'"], '‘': ["'"], 'ʼ': ["'"], '´': ["'"], '`': ["'"],
    '“': ['"'], '”': ['"'], '„': ['"'], '″': ['"'],
    '«': ['≪', '〈'], '»': ['≫', '〉'], '‹': ['〈'], '›': ['〉'],
    # the editor's 바탕체 draws ～ raised, ~ and ∼ at mid-height (seen on
    # screen): a raised tilde stays raised, a mid-height one mid-height
    '〜': ['∼', '~'], '˜': ['～', '~'], '﹣': ['-'], '−': ['-'],
    '⟦': ['〔'], '⟧': ['〕'], '⟪': ['≪'], '⟫': ['≫'],
    '∛': ['√'], '∜': ['√'], '∬': ['∫∫'], '∭': ['∫∫∫'], '∮': ['∫'],
    '⊕': ['(+)'], '⊖': ['(-)'], '⊗': ['(x)'], '⊙': ['(.)'], '⊘': ['(/)'],
    '⟹': ['⇒', '→'], '⇐': ['⇐', '←'], '⟸': ['⇐', '←'], '⇔': ['⇔', '↔'],
    '∆': ['△'], '∇': ['▽'],
    '⑪': ['(11)'], '⑫': ['(12)'], '⑬': ['(13)'], '⑭': ['(14)'],
    '⑮': ['(15)'], '⑯': ['(16)'], '⑰': ['(17)'], '⑱': ['(18)'],
    '⑲': ['(19)'], '⑳': ['(20)'],
    '⑴': ['(1)'], '⑵': ['(2)'], '⑶': ['(3)'], '⑷': ['(4)'], '⑸': ['(5)'],
    '⑹': ['(6)'], '⑺': ['(7)'], '⑻': ['(8)'], '⑼': ['(9)'], '⑽': ['(10)'],
    '♂': ['(남)'], '♀': ['(여)'],
    # invisible / zero-width junk that must never reach the editor
    ' ': [' '], '​': [''], '‌': [''], '‍': [''],
    '﻿': [''], '­': [''],
}


def _codepoints(s):
    return ' '.join('U+%04X' % ord(c) for c in s)


def char_context(text, off, span=18, n=1):
    """(before, after): the words around the `n` chars at text[off] - at most about `span`
    chars on each side, cut at a space when one is near so words stay
    whole, '…' where the paragraph goes on. The char itself is in neither."""
    t = re.sub(r'\s', ' ', text)
    a, b = max(0, off - span), min(len(t), off + n + span)
    if a > 0:
        sp = t.find(' ', a, off)
        if sp != -1:
            a = sp + 1
    if b < len(t):
        sp = t.rfind(' ', off + n, b)
        if sp != -1:
            b = sp
    pre = ('…' if a > 0 else '') + t[a:off]
    post = t[off + n:b] + ('…' if b < len(t) else '')
    return pre, post


def sanitize_text(s, report=None, where='', positions=None, mid_tilde=False):
    """Map every char not in the KIPO set to a supported substitute.
    Appends (orig, replacement, context) rows to `report` (or drops the char
    when nothing is mappable), and the char's offset in `s` to `positions`
    when given. mid_tilde: the source font draws '～' at mid-height (see
    MID_TILDE_FONTS), so it becomes '∼'. Returns the cleaned string."""
    allowed = kipo_chars()
    if allowed is None:
        return s
    out = []
    for i, ch in enumerate(s):
        to_mid = mid_tilde and ch == '～'
        if (ch in allowed or ch in '\t') and not to_mid:
            out.append(ch)
            continue
        repl = None
        for cand in (('∼', '~') if to_mid else CHAR_SUBS.get(ch, ())):
            if all(c in allowed for c in cand):
                repl = cand
                break
        if repl is None:
            repl = ''                       # unrepresentable: drop, but report
        if report is not None:
            report.append((ch, repl, where))
            if positions is not None:
                positions.append(i)
        out.append(repl)
    return ''.join(out)


# --- letters with a combining mark (x + U+0303) typed as text ---------------
# KIPO's set has no combining marks, so a typed "x̃" came out as a plain "x".
# On (COMBINING_TIFF), letter and marks together become one small inline G4
# TIFF. No Word is needed: Pillow draws it while the paragraphs are read, i.e.
# after render_objects() has done the equations and then the tables.
COMBINING_TIFF = True
COMB_DIR = None             # where the TIFFs go; None = no pictures (off, or
                            # a flat document, whose images are not inline)
COMB_PT = 12                # NKEditor's body text
COMB_SIZES = {}             # target -> (tif, w_mm, h_mm), None = cannot draw
COMB_PREFIX = '@cmb:'       # pseudo media target, like '@eq'
_MARKS = '\u0300-\u036f\u1ab0-\u1aff\u1dc0-\u1dff\u20d0-\u20f0\ufe20-\ufe2f'
_MARK_START = re.compile('[%s]+' % _MARKS)
_CLUSTER = re.compile('[^\\s%s][%s]+|[^\\W\\d_]' % (_MARKS, _MARKS))
COMB_FONTS = {              # by (bold, italic); the rest fill missing glyphs
    (0, 0): 'times.ttf', (1, 0): 'timesbd.ttf',
    (0, 1): 'timesi.ttf', (1, 1): 'timesbi.ttf'}
COMB_FALLBACK = (('cambria.ttc', 1), ('cambria.ttc', 0), ('seguisym.ttf', 0),
                 ('malgun.ttf', 0))


def _is_latin(c):
    return unicodedata.category(c)[0] == 'L' and \
        unicodedata.name(c, '').startswith('LATIN')


def combining_clusters(text, left=''):
    """Letters with combining marks in `text` that the KIPO set lacks:
    [(start, end, kind, plain)]. kind 'text': `plain` says the same in KIPO
    chars (one precomposed char, or the base letters of an ordinary word:
    Poincaré -> Poincare); 'mark': a symbol of its own (x̃, ã), whose marks
    carry meaning. `left`: the text before `text` in the paragraph."""
    allowed = kipo_chars()
    if allowed is None:
        return []
    out = []
    for m in _CLUSTER.finditer(text):
        cl = m.group(0)
        if len(cl) == 1 and (cl in allowed or cl in CHAR_SUBS):
            continue
        nfc = unicodedata.normalize('NFC', cl)
        if len(nfc) == 1 and nfc in allowed:
            out.append((m.start(), m.end(), 'text', nfc))
            continue
        nfd = unicodedata.normalize('NFD', cl)
        base, marks = nfd[0], nfd[1:]
        if not marks or not _MARK_START.fullmatch(marks):
            continue                    # no marks: not ours (Hangul, CJK)
        kind = 'mark'
        if len(nfc) == 1 and _is_latin(base) and base in allowed:
            # inside a word of 3+ letters it is spelling, not a symbol
            a, b = m.start(), m.end()
            before = left + text[:a]
            n = 1
            for seq in (reversed(before), text[b:]):
                for c in seq:
                    if _MARK_START.match(c):
                        continue
                    if not _is_latin(c):
                        break
                    n += 1
            if n >= 3:
                kind = 'text'
        out.append((m.start(), m.end(), kind, base))
    return out


_COMB_FONT_CACHE = {}


def _comb_glyph(ch, px, bold, italic):
    """Ink of one char as (mask image, top offset from the baseline), from
    the first font that has it; None when none has."""
    from PIL import ImageDraw, ImageFont
    fdir = os.path.join(os.environ.get('SystemRoot', r'C:\Windows'), 'Fonts')
    for name, idx in ((COMB_FONTS[(bold, italic)], 0),) + COMB_FALLBACK:
        key = (name, idx, px)
        if key not in _COMB_FONT_CACHE:
            try:
                _COMB_FONT_CACHE[key] = ImageFont.truetype(
                    os.path.join(fdir, name), px, index=idx,
                    layout_engine=ImageFont.Layout.BASIC)
            except (OSError, ValueError):
                _COMB_FONT_CACHE[key] = None
        font = _COMB_FONT_CACHE[key]
        if font is None:
            continue

        def ink(c):
            im = Image.new('L', (px * 4, px * 4))
            ImageDraw.Draw(im).text((px * 2, px * 2), c, font=font, fill=255,
                                    anchor='ls')
            bb = im.getbbox()
            return (im.crop(bb), bb[1] - px * 2) if bb else None
        got, missing = ink(ch), ink('\U0010fffd')
        if got is None or (missing and got[1] == missing[1] and
                           got[0].size == missing[0].size and
                           got[0].tobytes() == missing[0].tobytes()):
            continue
        return got
    return None


def _comb_letter(tgt):
    """'x̃' of the media target '@cmb:x̃:<style>'."""
    return tgt[len(COMB_PREFIX):].rsplit(':', 1)[0]


def unpicture_marks(runs, marks):
    """`runs` with the bare letter back in place of each picture in `marks`;
    the report rows of this paragraph then say the letter, not a picture."""
    out, off = [], 0
    todo = sorted(marks, key=lambda i: i[3])
    for r in list(runs) + [('', 0, -1, -1)]:
        text, k = r[0], 0
        end = off + len(text)
        while todo and (todo[0][3] < end or r[0] == ''):
            cl = _comb_letter(todo[0][0])
            at = max(k, todo[0][3] - off)
            out.append((text[k:at],) + tuple(r[1:]))
            out.append((unicodedata.normalize('NFD', cl)[0],) + tuple(r[1:]))
            k = at
            todo.pop(0)
        out.append((text[k:],) + tuple(r[1:]))
        off = end
    out = [r for r in out if r[0]]
    whole = ''.join(r[0] for r in out)
    for k, (o, rp, ctx) in enumerate(CHAR_REPORT):
        if rp != '(그림)' or not isinstance(ctx, tuple):
            continue
        base = unicodedata.normalize('NFD', o)[0]
        near = ''.join(c for c in unicodedata.normalize(
            'NFD', ctx[0] + base + ctx[1]) if not _MARK_START.match(c))
        flat = unicodedata.normalize('NFD', whole)
        if near.replace('…', '') in flat:
            CHAR_REPORT[k] = (o, base, ctx)
    return out


def combining_tiff(cluster, mask, path):
    """Draw a letter with its marks as a 1-bit 300dpi G4 TIFF of body-text
    size. Marks are centred over (under, across) the letter's ink. The canvas
    is whole mm, as the KIPO XML states sizes, so nothing gets stretched; the
    baseline is its lower edge, where the editor stands an inline picture.
    Returns (w_mm, h_mm), or None when a glyph is missing or a mark is of a
    kind not handled (double-width marks, enclosing circles)."""
    from PIL import ImageChops
    ss = 4                              # drawn 4x, then reduced
    small = mask & (STYLE_SUB | STYLE_SUPER)
    em = COMB_PT * G4_DPI / 72.0 * (0.65 if small else 1)
    px = int(round(em * ss))
    bold = 1 if mask & STYLE_BOLD else 0
    italic = 1 if mask & STYLE_ITALIC else 0
    nfd = unicodedata.normalize('NFD', cluster)
    base = nfd[0]
    above = [c for c in nfd[1:] if unicodedata.combining(c) == 230]
    if base in 'ij' and above:
        base = {'i': '\u0131', 'j': '\u0237'}[base]     # the mark takes the dot
    g = _comb_glyph(base, px, bold, italic)
    if g is None:
        return None
    gap = int(px * 0.08)
    parts = [(g[0], -g[0].size[0] / 2.0, g[1])]         # (ink, left, top)
    top, bottom = g[1], g[1] + g[0].size[1]
    # a slanted letter's top lies right of its middle
    lean = px * 0.05 if italic else 0
    for c in nfd[1:]:
        ccc = unicodedata.combining(c)
        mk = _comb_glyph(c, px, 0, 0)
        if mk is None or ccc not in (1, 202, 220, 230):
            return None
        w, h = mk[0].size
        if ccc == 230:
            y = top - gap - h
            top = y
            parts.append((mk[0], lean - w / 2.0, y))
        elif ccc == 1:
            y = (g[1] * 2 + g[0].size[1]) / 2.0 - h / 2.0
            parts.append((mk[0], -w / 2.0, y))
            top, bottom = min(top, y), max(bottom, y + h)
        else:
            y = bottom + (gap if ccc == 220 else 0)
            bottom = y + h
            parts.append((mk[0], -lean - w / 2.0, y))
    x0 = min(x for _i, x, _y in parts)
    x1 = max(x + i.size[0] for i, x, _y in parts)
    floor = max(bottom, 0)
    if mask & STYLE_SUPER:
        floor += px * 0.55              # white below: lifts the letter
    mm = G4_DPI * ss / 25.4
    w_mm = max(1, int(-(-((x1 - x0) / mm + 0.2) // 1)))
    h_mm = max(1, int(-(-((floor - top) / mm + 0.1) // 1)))
    W_, H_ = int(round(w_mm * mm)), int(round(h_mm * mm))
    ink = Image.new('L', (W_, H_))
    dx = (W_ - (x1 - x0)) / 2.0 - x0
    for im, x, y in parts:
        layer = Image.new('L', (W_, H_))
        layer.paste(im, (int(round(x + dx)), int(round(H_ - floor + y))))
        ink = ImageChops.lighter(ink, layer)
    size = (int(round(w_mm * G4_DPI / 25.4)), int(round(h_mm * G4_DPI / 25.4)))
    out = ink.resize(size, Image.LANCZOS).point(
        lambda v: 0 if v > 110 else 255, '1')
    out.save(path, 'TIFF', compression='group4', dpi=(G4_DPI, G4_DPI))
    return w_mm, h_mm


CHAR_REPORT = []          # (orig, replacement, context) rows; context is
                          # (text before, text after) the char once
                          # para_runs has read the whole paragraph


def _w_text(s):
    return ('<w:r><w:t xml:space="preserve">%s</w:t></w:r>'
            % (s.replace('&', '&amp;').replace('<', '&lt;')
               .replace('>', '&gt;')))


def write_charset_docx(path, warnings, rows, notes=(), tables=()):
    """Write the charset review report as a minimal Word document —
    a heading, warning lines, the long tables that were cut into several
    pictures (`tables`), image-conversion notes (first line bold,
    the rest indented), then a table of
    코드포인트 | 원본 | 치환 | 문맥."""
    from xml.sax.saxutils import escape as _esc
    trs = []
    hdr = ('<w:tr><w:trPr><w:tblHeader/></w:trPr>' +
           ''.join('<w:tc><w:p><w:r><w:rPr><w:b/></w:rPr>'
                   '<w:t>%s</w:t></w:r></w:p></w:tc>' % h
                   for h in ('코드포인트', '원본', '치환', '문맥')) +
           '</w:tr>')
    for orig, repl, ctx in rows:
        cells = [_w_text(c) for c in
                 (_codepoints(orig), orig, repl or '(삭제)')]
        if isinstance(ctx, tuple):
            # the original char, red and bold, between its neighbours
            cells.append(_w_text(ctx[0]) +
                         '<w:r><w:rPr><w:b/><w:color w:val="C00000"/>'
                         '</w:rPr><w:t xml:space="preserve">%s</w:t></w:r>'
                         % _esc(orig) + _w_text(ctx[1]))
        else:
            cells.append(_w_text(ctx))
        trs.append('<w:tr>' +
                   ''.join('<w:tc><w:p>%s</w:p></w:tc>' % c
                           for c in cells) +
                   '</w:tr>')
    warn_xml = ''.join(
        '<w:p><w:r><w:rPr><w:b/><w:color w:val="C00000"/></w:rPr>'
        '<w:t xml:space="preserve">!! %s</w:t></w:r></w:p>' % _esc(w)
        for w in warnings)
    warn_xml += ''.join(
        '<w:p><w:r><w:t xml:space="preserve">%s</w:t></w:r></w:p>' % _esc(t)
        for t in tables)
    warn_xml += ''.join(
        '<w:p>%s<w:r>%s<w:t xml:space="preserve">%s</w:t></w:r></w:p>' % (
            '<w:pPr><w:ind w:left="400"/></w:pPr>' if k else '',
            '' if k else '<w:rPr><w:b/></w:rPr>', _esc(n))
        for k, n in enumerate(notes))
    doc = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
           '<w:document xmlns:w="http://schemas.openxmlformats.org/'
           'wordprocessingml/2006/main"><w:body>'
           '<w:p><w:r><w:rPr><w:b/><w:sz w:val="32"/></w:rPr>'
           '<w:t>KIPO 미지원 문자 — 치환/삭제 내역</w:t></w:r></w:p>'
           + warn_xml +
           '<w:p/>'
           '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>'
           '<w:tblBorders>'
           '<w:top w:val="single" w:sz="4"/>'
           '<w:left w:val="single" w:sz="4"/>'
           '<w:bottom w:val="single" w:sz="4"/>'
           '<w:right w:val="single" w:sz="4"/>'
           '<w:insideH w:val="single" w:sz="4"/>'
           '<w:insideV w:val="single" w:sz="4"/>'
           '</w:tblBorders></w:tblPr>'
           + hdr + ''.join(trs) +
           '</w:tbl>'
           '<w:sectPr/></w:body></w:document>')
    ct = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
          '<Types xmlns="http://schemas.openxmlformats.org/package/2006/'
          'content-types">'
          '<Default Extension="rels" ContentType="application/vnd.'
          'openxmlformats-package.relationships+xml"/>'
          '<Default Extension="xml" ContentType="application/xml"/>'
          '<Override PartName="/word/document.xml" ContentType="application/'
          'vnd.openxmlformats-officedocument.wordprocessingml.document.'
          'main+xml"/></Types>')
    rels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<Relationships xmlns="http://schemas.openxmlformats.org/'
            'package/2006/relationships">'
            '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships/officeDocument" '
            'Target="word/document.xml"/></Relationships>')
    wrels = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
             '<Relationships xmlns="http://schemas.openxmlformats.org/'
             'package/2006/relationships"/>')
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as z:
        z.writestr('[Content_Types].xml', ct)
        z.writestr('_rels/.rels', rels)
        z.writestr('word/_rels/document.xml.rels', wrels)
        z.writestr('word/document.xml', doc)


def cp949(s):
    return clean_text(s).encode('cp949', errors='replace')


# --- PatentCAFDOC XML emission ---------------------------------------------
# NKEditor natively imports KIPO PatentCAFDOC XML (its own e-filing interchange
# format) and builds a fully-structured patent document — element tree, claims,
# summary, drawings and all. That is far more robust than manufacturing the
# binary .hlt element table by hand, so the converter emits this XML and lets
# NKEditor do the structured build, then saves the result as .hlt.
#
# Schema (from a real KIPO submission package, Epasl/ManageSample/*.mof):
#   <KIPO><PatentCAFDOC>
#     <description> invention-title | technical-field | background-art |
#       summary-of-invention{tech-problem,tech-solution,advantageous-effects} |
#       description-of-drawings | description-of-embodiments </description>
#     <claims><claim num><claim-text>…</claim-text></claim>…</claims>
#     <abstract><summary><p num>…</p></summary>
#       <abstract-figure><p num><figref num/></p></abstract-figure></abstract>
#     <drawings><figure num><img file he wi/></figure>…</drawings>
#   </PatentCAFDOC></KIPO>
# Body text uses <p num="0001">…</p>; inline markup is <sub><sup><u><br/>.

# normalized 【heading】 -> the XML section bucket that receives its content.
HEAD2XML = {
    '발명의설명': '_root', '명세서': '_root',
    '발명의명칭': 'title', '발명의명세': 'title', '발명의이름': 'title',
    '기술분야': 'techfield', '기술분야및배경기술': 'techfield',
    '배경기술': 'background', '발명의배경이되는기술': 'background',
    '배경이되는기술': 'background', '종래기술': 'background',
    '종래의기술': 'background', '종래기술설명': 'background',
    '선행기술': 'background', '배경기술및선행기술': 'background',
    # 【선행기술문헌】 <citation-list> with 【특허문헌】 <patent-literature> and
    # 【비특허문헌】 <non-patent-literature> (PatentCAFDOC.xsd, ST.36 1.6)
    '선행기술문헌': 'citation', '선행기술문헌목록': 'citation',
    '특허문헌': 'patlit', '비특허문헌': 'npatlit',
    # container: text right under it folds into its first sub-item
    '발명의내용': 'disclosure',
    # NKEditor shows <tech-problem> as 【해결하려는 과제】. The schema's
    # <tech-problem-for-soultion> (sic, "해결하고자 하는 과제") imports with
    # its heading dropped (tested 2026-11-16), so both names map here.
    '해결하고자하는과제': 'problem', '발명이해결하고자하는과제': 'problem',
    '발명의목적': 'problem',
    '발명의과제': 'problem', '기술적과제': 'problem',
    '해결하려는과제': 'problem', '발명이해결하고자하는과제': 'problem',
    '발명이해결하고자하는기술적과제': 'problem',
    '발명이이루고자하는기술적과제': 'problem',
    '해결하고자하는기술적과제': 'problem', '발명의기술적과제': 'problem',
    '과제의해결수단': 'solution', '과제해결수단': 'solution',
    '과제해결수단': 'solution', '기술적해결방법': 'solution',
    '발명의구성': 'solution', '발명을달성하기위한수단': 'solution',
    '발명의해결수단': 'solution', '수단': 'solution',
    '효과': 'effects', '발명의효과': 'effects', '유리한효과': 'effects',
    '발명의작용효과': 'effects', '유리한효과및작용': 'effects',
    '발명에따른효과': 'effects', '기술적효과': 'effects',
    '도면의간단한설명': 'drawdesc', '간단한도면설명': 'drawdesc',
    '도면설명': 'drawdesc', '도면의설명': 'drawdesc',
    # own items, not parts of the sections around them
    '부호의설명': 'refsigns', '도면부호의설명': 'refsigns',
    '주요부호의설명': 'refsigns', '도면의주요부분에대한부호의설명': 'refsigns',
    '산업상이용가능성': 'industrial', '산업상이용가능': 'industrial',
    '수탁번호': 'deposit', '서열목록자유텍스트': 'seqtext',
    '발명을실시하기위한구체적인내용': 'embodiments',
    '발명의실시를위한구체적인내용': 'embodiments',
    '발명을실시하기위한형태': 'embodiments',
    '발명의실시를위한형태': 'embodiments',
    '발명을실시하기위한방법': 'embodiments',
    '구체적인실시예': 'embodiments', '실시예': 'embodiments',
    '발명의상세한설명': 'embodiments', '상세한설명': 'embodiments',
    '발명의실시예': 'embodiments', '바람직한실시예': 'embodiments',
    '특허청구범위': 'claims', '청구범위': 'claims', '청구의범위': 'claims',
    '특허청구의범위': 'claims', '청구항목': 'claims',
    '요약서': 'abstract', '요약': 'summary', '초록': 'summary',
    '요약문': 'summary', '개요': 'summary',
    '대표도': 'absfig', '색인어': 'indexword',
    '도면': 'drawings', '도면들': 'drawings', '첨부도면': 'drawings',
}

# bucket -> XML element, in DTD emission order inside <description>
DESC_ORDER = ['techfield', 'background', 'problem', 'solution', 'effects',
              'drawdesc', 'embodiments']
BUCKET_TAG = {
    'techfield': 'technical-field', 'background': 'background-art',
    'problem': 'tech-problem', 'solution': 'tech-solution',
    'effects': 'advantageous-effects', 'drawdesc': 'description-of-drawings',
    'embodiments': 'description-of-embodiments',
}
SOI = ('problem', 'solution', 'effects')     # live inside <summary-of-invention>

# 국문 PCT (WIPO ST.36 application-body-v1-6.dtd) differs from PatentCAFDOC:
# <disclosure> / <mode-for-invention> instead of <summary-of-invention> /
# <description-of-embodiments>, <abstract> holds <p> directly (no 【요약】,
# no 대표도), and each <figure> holds exactly one <img>. Headings below
# override HEAD2XML in the PCT build only, so domestic output is unchanged.
PCT_HEAD2XML = {
    '발명의상세한설명': 'disclosure',
    '요약서': 'summary',
    '발명의실시를위한최선의형태': 'bestmode',
    '산업상이용가능성': 'industrial',
}
# Domestic items NKEditor's PCT명세서(국제출원) form does not have: the ST.36
# elements exist, but an import shows no heading for them, folds their text
# into the item before and loses <non-patent-literature> text altogether
# (sequence-list-text comes out as 【서열목록】). Kept as [ ] lines in PCT.
PCT_NO_ITEM = ('citation', 'patlit', 'npatlit', 'refsigns', 'deposit',
               'seqtext')
# 【수학식 N】/【표 N】/【화학식 N】 items (domestic only): a <p> holding
# <maths|tables|chemistry num="N"><img/></...>. maths/chemistry take one
# image, tables several. In PCT they stay [ ] lines (an ePCT PDF may break
# lines at such items - unverified - and the label line is kept as text).
OBJ_HEAD = re.compile(r'^【\s*(수학식|표|화학식)\s*(\d+[A-Za-z]?)\s*】$')
OBJ_TAG = {'수학식': 'maths', '표': 'tables', '화학식': 'chemistry'}
OBJ_NAME = {v: k for k, v in OBJ_TAG.items()}
# Tables. A 【표 N】 item must hold a real table: 제출파일 변환 fails when
# its content is not one (user report 2026-12-12). So
#   TABLE_MODE 'image' (표를 그림으로): every table is a picture paragraph
#     and every 【표 N】 label becomes a plain [표 N] line;
#   TABLE_MODE 'table' (표를 표로): every top-level body table becomes a
#     <tables num="N"><table> item - numbered by the 【표 N】 label right
#     before it (a caption line or two between them is kept in front of
#     the item), else by the next free number - in domestic and PCT
#     documents alike. A 【표 N】 with no table after it becomes [표 N].
# NATIVE_TABLES: TABLE_MODE 'table' for a spec/pct/pct_en conversion.
TABLE_MODE = 'image'
NATIVE_TABLES = False
TBL_LABEL = re.compile(r'^【\s*(표|table)\s*(\d+[A-Za-z]?)\s*】$', re.I)
TBL_CAPTION_MAX = 2       # caption lines allowed between a label and its table
PCT_TAG = {
    'drawdesc': 'description-of-drawings', 'bestmode': 'best-mode',
    'embodiments': 'mode-for-invention',
    'industrial': 'industrial-applicability',
}

# 영문 PCT (application-body lang="en", PCT명세서(국제출원) 영문서식): the same
# ST.36 elements under English headings (【Technical Field】, 【Mode for
# Invention】, 【CLAIMS】, 【Claim 1】, 【Figure 4A】 - the markers of
# filed English PCT .hlt files). Keys: heading lowercased, spaces and punctuation removed.
# 【ABSTRACT】 holds the abstract text itself (no 【요약】 sub-item).
HEAD2XML_EN = {
    'description': '_root', 'specification': '_root',
    'inventiontitle': 'title', 'titleofinvention': 'title',
    'titleoftheinvention': 'title',
    'technicalfield': 'techfield', 'fieldoftheinvention': 'techfield',
    'field': 'techfield',
    'backgroundart': 'background', 'background': 'background',
    'backgroundoftheinvention': 'background',
    'disclosure': 'disclosure', 'disclosureofinvention': 'disclosure',
    'summaryofinvention': 'disclosure', 'summaryoftheinvention': 'disclosure',
    'technicalproblem': 'problem',
    'technicalsolution': 'solution', 'solutiontoproblem': 'solution',
    'advantageouseffects': 'effects',
    'advantageouseffectsofinvention': 'effects',
    'descriptionofdrawings': 'drawdesc', 'briefdescriptionofdrawings': 'drawdesc',
    'briefdescriptionofthedrawings': 'drawdesc',
    'bestmode': 'bestmode', 'bestmodeforcarryingouttheinvention': 'bestmode',
    'modeforinvention': 'embodiments', 'modefortheinvention': 'embodiments',
    'descriptionofembodiments': 'embodiments',
    'detaileddescription': 'embodiments',
    'industrialapplicability': 'industrial',
    'claims': 'claims', 'whatisclaimedis': 'claims',
    'abstract': 'summary', 'abstractofthedisclosure': 'summary',
    'drawings': 'drawings', 'figures': 'drawings',
}


def _norm_en(s):
    return re.sub(r'[^a-z]', '', s.lower())


def canon_xml_section(text, en=False):
    """If `text` is a patent 【…】 heading, return (bucket, numstr).
    bucket '' means a pure container heading (no content of its own).
    numstr is set for 청구항 N / 도 N (Claim N / Figure N with en).
    Returns None for non-headings."""
    t = text.strip()
    if not t:
        return None
    m = re.match(r'^【\s*(.+?)\s*】\s*$', t)
    if not m:
        return None
    inner_raw = m.group(1).strip()
    if en:
        mnum = re.match(r'^(claim|figure|fig\.?)\s*(\d+)\s*([a-z]?)$',
                        inner_raw, re.I)
        if mnum:
            num = mnum.group(2) + mnum.group(3).upper()
            return ('claim' if mnum.group(1).lower() == 'claim'
                    else 'figure', num)
        key = _norm_en(inner_raw)
        if key in HEAD2XML_EN:
            return (HEAD2XML_EN[key], None)
        return None
    inner = _norm_tag(inner_raw)
    # 청구항 N  /  도 N  carry an index
    mnum = re.match(r'^(청구항|청구|도)\s*(\d+)([a-zA-Z]?)', inner_raw)
    if mnum:
        base = _norm_tag(mnum.group(1))
        num = mnum.group(2) + mnum.group(3).lower()
        return ('claim' if base in ('청구항', '청구') else 'figure', num)
    # 【실시예】 / 【실시예 N】: an <embodiments-example> inside 【발명을 실시하기
    # 위한 구체적인 내용】 (build_patent_xml falls back to the embodiments
    # section itself when no such section is open)
    mex = re.match(r'^실시예(\d+)?$', inner)
    if mex:
        return ('example', mex.group(1))
    if inner in HEAD2XML:
        return (HEAD2XML[inner], None)
    return None


def split_glued_headings(paras, en=False):
    """Split paragraphs where a patent 【section】 marker is glued to body
    text. A 【…】 that canonizes to a section is a heading even without the
    line break around it ("...한다.【대표도】" or "【대표도】도 6"): unsplit,
    it degrades to plain […] via unmark() and the section is silently lost —
    a missing 【대표도】 then makes the abstract pick a wrong default figure.
    (runs, images, pp) tuples; an image follows the fragment holding its
    anchor offset."""
    out = []
    for runs, images, pp in paras:
        text = ''.join(r[0] for r in runs)
        pts = [(m.start(), m.end()) for m in re.finditer(r'【[^【】]*】', text)
               if canon_xml_section(m.group(0), en) is not None
               or (not en and canon_element(m.group(0)) is not None)]
        if not pts:
            out.append((runs, images, pp))
            continue
        bounds = sorted({0, len(text)} | {p for ab in pts for p in ab})
        for a, b in zip(bounds, bounds[1:]):
            sub, off = [], 0
            for text2, m, sz, c in runs:
                n = off + len(text2)
                lo, hi = max(off, a), min(n, b)
                if hi > lo:
                    sub.append((text2[lo - off:hi - off], m, sz, c))
                off = n
            imgs = [(t, cx, cy, p - a) for t, cx, cy, p in images
                    if a <= p < b or (b == len(text) and p == len(text))]
            out.append((sub, imgs, pp))
    return out


def _esc(s):
    return (s.replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;'))


# 제출파일 변환 rejects a sub/superscript that is also bold, italic or
# underlined: "E-001 문자 스타일 중 BOLD, Italic, UnderLine과 아래첨자를 같이
# 사용 할 수 없습니다" (an English PCT spec: an italic N with italic subscript CSI-PORT).
# The script keeps its position; the B/I/U is dropped and reported.
SCRIPT_FIXED = []         # text of the runs whose B/I/U was dropped


def _script_plain(text, mask):
    if mask & (STYLE_SUB | STYLE_SUPER) and \
            mask & (STYLE_BOLD | STYLE_ITALIC | STYLE_UNDERLINE):
        SCRIPT_FIXED.append(text)
        mask &= ~(STYLE_BOLD | STYLE_ITALIC | STYLE_UNDERLINE)
    return mask


def runs_to_xml(runs):
    """Render a paragraph's runs to PatentCAFDOC inline markup.
    Applies <sub>/<sup>/<u>/<b>/<i> per run style; <br/> handled by caller."""
    out = []
    for text, mask, sz, color in runs:
        if not text:
            continue
        mask = _script_plain(text, mask)
        t = _esc(text)
        # wrap innermost->outermost; sub/sup mutually exclusive
        if mask & STYLE_SUB:
            t = '<sub>' + t + '</sub>'
        elif mask & STYLE_SUPER:
            t = '<sup>' + t + '</sup>'
        if mask & STYLE_UNDERLINE:
            t = '<u>' + t + '</u>'
        if mask & STYLE_BOLD:
            t = '<b>' + t + '</b>'
        if mask & STYLE_ITALIC:
            t = '<i>' + t + '</i>'
        out.append(t)
    return ''.join(out)


def _emit_figure_image(data, base, cx=None, cy=None, label=''):
    """Write one figure image for the KIPO XML. Returns (filename,
    img-format). IMAGE_CONVERT on (default): every image becomes a 1-bit
    300dpi Group-4 TIFF (normalize_g4). Off (--no-image-convert, for a
    domestic filing that keeps color or gray images): TIFF and JPEG pass
    through unchanged and other formats get the minimum re-encode the XML
    needs (near-bilevel art -> Group-4 TIFF, else JPEG q92)."""
    if IMAGE_CONVERT:
        tif = normalize_g4(data, cx, cy, label)
        with open(base + '.tif', 'wb') as fh:
            fh.write(tif)
        return os.path.basename(base) + '.tif', 'tif'
    if data[:4] in (b'II*\x00', b'MM\x00*'):
        with open(base + '.tif', 'wb') as fh:
            fh.write(data)
        try:
            if Image.open(io.BytesIO(data)).mode != '1':
                ASIS_NOT_BW.append(label)
        except Exception:
            pass
        return os.path.basename(base) + '.tif', 'tif'
    if data[:3] == b'\xff\xd8\xff':
        with open(base + '.jpg', 'wb') as fh:
            fh.write(data)
        ASIS_NOT_BW.append(label)
        return os.path.basename(base) + '.jpg', 'jpg'
    im = open_media(data)
    if im.mode != '1':
        g = im.convert('L')
        hist = g.histogram()
        tot = g.size[0] * g.size[1] or 1
        # near-bilevel line art (equations, tables, diagrams): <=3% midtones
        # -> threshold to 1-bit Group-4 TIFF: far smaller than JPEG and keeps
        # edges crisp; only true gray/color content goes to JPEG.
        bilevel = (len(g.getcolors(maxcolors=256) or ()) <= 2 or
                   sum(hist[56:200]) <= 0.03 * tot)
        if bilevel:
            im = g.point(lambda v: 255 if v > 127 else 0, '1')
        elif im.mode != 'RGB':
            im = im.convert('RGB')
    if im.mode == '1':
        im.save(base + '.tif', 'TIFF', compression='group4')
        return os.path.basename(base) + '.tif', 'tif'
    im.save(base + '.jpg', 'JPEG', quality=92)
    ASIS_NOT_BW.append(label)
    return os.path.basename(base) + '.jpg', 'jpg'


def build_patent_xml(src, paras, outdir, imgfiles, xml_name='spec.xml',
                     kind='spec'):
    """Emit a KIPO PatentCAFDOC xml (kind 'spec') or a WIPO application-body
    xml (kind 'pct', 국문 PCT) + pat* images into outdir.
    Returns the xml path, or None if the doc isn't patent-sectioned."""
    pct = kind in ('pct', 'pct_en')
    en = kind == 'pct_en'
    buckets = {}            # bucket -> list of (runs, images, centered) paras
    title = []
    claims = []             # [{'num', 'paras': [(runs, images)]}]
    figures = []            # [{'num', 'imgs': [(tgt,cx,cy,pos)]}]
    absfig = None
    absfig_img = []         # 대표도 inline images (rare; E-242 allows one)
    cur = 'title'           # default: leading text -> invention title
    cur_claim = None        # current claim dict while in 'claim'
    cur_fig = None          # current figure list while in 'figure'
    seen_heading = False
    examples = []           # 【실시예 N】: (bucket key, num) in document order
    seen_emb = False        # 【발명을 실시하기 위한 구체적인 내용】 opened
    order_seen = []         # buckets in the order their headings appear

    def add(bucket, runs, images, center=False):
        buckets.setdefault(bucket, []).append((runs, images, center))

    def centered(pp):
        return bool(pp) and pp.get('jc') == PALIGN_CENTER \
            and not pp.get('cell')

    def unmark(runs):
        """Rewrite stray 식별기호 【】 in body text to plain [ ] — KIPO forbids
        the brackets outside real identification items (E-206) and a bare
        【수학식 1】-style line would otherwise create an item whose content
        can't satisfy its PIC/TABLE rule (S-009)."""
        return [(r[0].replace('【', '[').replace('】', ']'),
                 r[1], r[2], r[3]) for r in runs]

    def strip_lead(runs, n):
        """runs minus their first n characters."""
        out = []
        for r in runs:
            if n >= len(r[0]):
                n -= len(r[0])
                continue
            out.append((r[0][n:],) + tuple(r[1:]))
            n = 0
        return out

    container = None        # 'claims' / 'drawings' / 'abstract' while cur == ''
    dropped = []            # (container, text) body text with no home
    unknown_heads = []      # (【heading】, section it fell into)
    # domestic 【수학식 N】/【표 N】/【화학식 N】 + the image paragraph after it
    # -> <maths|tables|chemistry num> (the item's content must be a picture
    # or table, S-009). obj_pending = (tag, num, label runs) until then.
    obj_pending = [None]
    obj_buf = []            # caption lines between a 【표 N】 and its table
    native = NATIVE_TABLES
    # numbers already taken by 【표 N】 labels: an unlabelled table gets
    # the next number none of them uses
    lab_nums = set()
    for r_, i_, p_ in paras:
        m_ = TBL_LABEL.match(''.join(x[0] for x in r_).strip())
        if m_:
            lab_nums.add(m_.group(2).upper())
    tbl_last = [0]
    plain_labels = []       # 【표 N】 written as [표 N]
    auto_nums = []          # (ordinal, number) of tables numbered here
    body_ok = lambda: bool(cur) and cur not in ('title', 'claim', 'figure',
                                                'absfig')

    def flush_obj(why):
        """The label never got its picture: keep it as a plain [ ] line."""
        tag, num, lab = obj_pending[0]
        obj_pending[0] = None
        add(cur, unmark(lab), [])
        if tag == 'tables':
            plain_labels.append(num)
        else:
            WARNINGS.append('【%s %s】: %s - 항목으로 만들지 않고 [ ] 줄로 둠'
                            % (OBJ_NAME[tag], num, why))
        for b in obj_buf:
            add(cur, *b)
        del obj_buf[:]

    def table_item(num, blk):
        if num.isdigit():
            tbl_last[0] = max(tbl_last[0], int(num))
        add(cur, {'obj': 'tables', 'num': num, 'table': blk}, [])

    def next_num():
        n = tbl_last[0] + 1
        while str(n) in lab_nums:
            n += 1
        tbl_last[0] = n
        return str(n)

    work = list(paras)
    k_ = 0
    while k_ < len(work):
        runs, images, pp = work[k_]
        k_ += 1
        text = ''.join(r[0] for r in runs)
        # a combining-mark letter is text that happens to be a picture: it
        # must not make its paragraph a drawing or an item's picture
        marks = [i for i in images if i[0].startswith(COMB_PREFIX)]
        sec = canon_xml_section(text, en)
        blk = (pp or {}).get('table')
        if obj_pending[0] and obj_pending[0][0] == 'tables':
            if blk is not None:
                tag, num, _lab = obj_pending[0]
                obj_pending[0] = None
                for b in obj_buf:       # captions stay in front of the item
                    add(cur, *b)
                del obj_buf[:]
                table_item(num, blk)
                continue
            if (sec is None and text.strip() and len(marks) == len(images)
                    and len(obj_buf) < TBL_CAPTION_MAX
                    and not TBL_LABEL.match(text.strip())
                    and not OBJ_HEAD.match(text.strip())):
                obj_buf.append((unmark(runs), images, centered(pp)))
                continue
            if sec is not None or text.strip() or images:
                flush_obj('')
        if blk is not None:
            if native and body_ok():
                num = next_num()
                auto_nums.append((blk.get('ord', 0), num))
                table_item(num, blk)
                continue
            # a table where no 【표 N】 item can stand (claims, title,
            # drawings): its cell paragraphs, as before
            WARNINGS.append('표(문서의 %d번째)가 【%s】 안에 있어 표로 넣지 못하고 '
                            '칸의 글자를 문단으로 풀어 넣음'
                            % (blk.get('ord', 0), {'claim': '청구항',
                               'title': '발명의 명칭', 'figure': '도면',
                               'absfig': '대표도'}.get(cur, cur or '?')))
            cells = []
            for row in blk['rows']:
                for c in row:
                    if c['vmerge'] == 'continue':
                        continue
                    for r_, i_, p_ in c['paras']:
                        cells.append((r_, i_, dict(p_ or {}, cell=True)))
            work[k_:k_] = cells
            continue
        if obj_pending[0] and (sec is not None or text.strip() or images):
            if sec is None and not text.strip() and images and (
                    obj_pending[0][0] == 'tables' or len(images) == 1):
                tag, num, _lab = obj_pending[0]
                obj_pending[0] = None
                add(cur, {'obj': tag, 'num': num}, images, centered(pp))
                continue
            flush_obj('다음 줄이 바로 다른 항목' if sec is not None else
                      '다음 문단이 그림이 아닌 글자 (수식 개체나 그림이어야 '
                      '항목이 됨)' if not images else
                      '다음 문단에 그림과 글자가 섞임' if text.strip() else
                      '다음 문단의 그림이 %d개 (1개여야 함)' % len(images))
        mt = (TBL_LABEL.match(text.strip())
              if sec is None and body_ok() else None)
        if mt:
            if native and not images:
                obj_pending[0] = ('tables', mt.group(2), runs)
                continue
            # no real table goes with it (표를 그림으로, or a label and a
            # picture in one paragraph): a plain [표 N] line - see TABLE_MODE
            plain_labels.append(mt.group(2))
        mo = (OBJ_HEAD.match(text.strip())
              if not mt and not pct and sec is None and body_ok() else None)
        if mo:
            tag = OBJ_TAG[mo.group(1)]
            if not images:
                obj_pending[0] = (tag, mo.group(2), runs)
                continue
            if tag == 'tables' or len(images) == 1:
                # label and picture in one paragraph
                add(cur, {'obj': tag, 'num': mo.group(2)}, images,
                    centered(pp))
                continue
        if pct and not en:
            mh = re.match(r'^【\s*(.+?)\s*】\s*$', text.strip())
            if mh and _norm_tag(mh.group(1)) in PCT_HEAD2XML:
                sec = (PCT_HEAD2XML[_norm_tag(mh.group(1))], None)
        if pct and sec is not None and sec[0] in PCT_NO_ITEM:
            # the PCT form has no such item: NKEditor merges the text into
            # the item before it (and drops 비특허문헌 text) - keep the line
            sec = None
        if sec is not None and sec[0] == 'example':
            if not seen_emb and sec[1] is None:
                # a bare 【실시예】 heading in place of the embodiments section
                sec = ('embodiments', None)
            elif pct:
                # ST.36 <mode-for-invention> holds no examples: keep the line
                sec = None
        if sec is not None:
            bucket, num = sec
            seen_heading = True
            cur_claim = None
            cur_fig = None
            container = None
            if bucket == '_root':
                cur = 'title'
            elif bucket == 'claim':
                cur_claim = {'num': num or str(len(claims) + 1), 'paras': []}
                claims.append(cur_claim)
                cur = 'claim'
            elif bucket == 'figure':
                cur_fig = {'num': num or str(len(figures) + 1), 'imgs': []}
                figures.append(cur_fig)
                cur = 'figure'
            elif bucket == 'absfig':
                cur = 'absfig'
            elif bucket == 'example':
                key = 'ex%d' % len(examples)
                examples.append((key, num))
                buckets.setdefault(key, [])
                cur = key
            elif bucket == 'claims' or bucket == 'drawings' or bucket == 'abstract':
                cur = ''          # container heading: no direct content
                container = bucket
            else:
                cur = bucket
                if bucket == 'embodiments':
                    seen_emb = True
                if bucket not in order_seen:
                    order_seen.append(bucket)
            continue
        # content paragraph
        if not text.strip() and not images:
            # blank line: keep section spacing but XML ignores empties
            continue
        mu = re.match(r'^【\s*([^【】]+?)\s*】$', text.strip())
        if mu and not re.match(r'(수학식|표|화학식|반응식|equation|math|table|'
                               r'formula|chemistry)\s*[\dA-Za-z]*$',
                               mu.group(1), re.I):
            # a 【heading】 the form has no element for: it stays a plain
            # [heading] line inside the current section - say so
            unknown_heads.append((mu.group(0), cur or container or '?'))
        mclaim = (re.match(r'^\s*(\d+)\s*\.\s*(?=\S)', text)
                  if container == 'claims' or (cur == 'claim' and cur_claim
                                               and cur_claim.get('auto'))
                  else None)
        if mclaim and int(mclaim.group(1)) != (
                int(cur_claim['num']) + 1 if cur == 'claim' else 1):
            mclaim = None       # "2." inside a claim body is not claim 2
        if mclaim:
            # claim set without 【청구항 N】/【Claim N】 headings: "1. A method
            # ..." paragraphs under 【CLAIMS】 (a filed English PCT spec) - each number opens
            # a claim, the number itself becomes the claim's num
            cur_claim = {'num': mclaim.group(1), 'paras': [], 'auto': True}
            claims.append(cur_claim)
            cur = 'claim'
            container = None
            runs = strip_lead(runs, mclaim.end())
            text = text[mclaim.end():]
            images = [(t, cx, cy, max(0, q - mclaim.end()))
                      for t, cx, cy, q in images]
        if marks and cur in ('title', 'figure', 'absfig', ''):
            # no inline picture can stand here: the letter without its mark
            if cur == 'title':
                WARNINGS.append(
                    '【발명의 명칭】에는 그림을 넣을 수 없어 결합 문자의 부호가 '
                    '빠짐: %s - 명칭을 직접 확인하세요' % ', '.join(
                        dict.fromkeys(_comb_letter(i[0]) for i in marks)))
            runs = unpicture_marks(runs, marks)
            text = ''.join(r[0] for r in runs)
            images = [i for i in images if i not in marks]
        if cur == 'figure' and cur_fig is not None:
            cur_fig['imgs'].extend(images)
        elif cur == 'claim' and cur_claim is not None:
            cur_claim['paras'].append((unmark(runs), images))
        elif cur == 'absfig':
            # 대표도: capture figure number referenced (e.g. "도 1"), or an
            # embedded representative image (E-242 allows exactly one).
            absfig_img.extend(images)
            mn = re.search(r'(\d+)([a-zA-Z]?)', text)
            if mn:
                absfig = mn.group(1) + mn.group(2).lower()
            elif figures:
                absfig = figures[0]['num']
        elif cur == 'title':
            if text.strip():
                title.append(''.join(r[0] for r in unmark(runs)).strip())
        elif cur:
            add(cur, unmark(runs), images, centered(pp))
        elif images:
            # stray image outside any content section -> own auto figure
            figures.append({'num': str(len(figures) + 1),
                            'imgs': list(images)})
        elif text.strip():
            dropped.append((container or cur or '?', text.strip()))
    if obj_pending[0]:
        flush_obj('문서 끝에 그림이 없음')
    if plain_labels:
        TBL_NOTES.append(
            '【표 N】 %d개를 [표 N]으로 바꿈 (%s) - 【표 N】 항목에는 실제 표가 '
            '와야 하는데 %s' % (len(plain_labels), ', '.join(
                '표 %s' % n for n in plain_labels[:12]) +
                (' 외' if len(plain_labels) > 12 else ''),
                '뒤에 표가 없음' if native else '표를 그림으로 넣었음'))
    for ordn, num in auto_nums:
        TBL_NOTES.append('표(문서의 %d번째): 앞에 【%s N】이 없음 - 【%s %s】 '
                         '항목으로 넣음' % (ordn, 'Table' if en else '표',
                                        'Table' if en else '표', num))

    if not seen_heading:
        return None                     # not a patent-sectioned doc
    sec_name = {
        'title': '발명의 명칭', 'techfield': '기술분야',
        'background': '배경기술', 'disclosure': '발명의 내용',
        'citation': '선행기술문헌', 'patlit': '특허문헌',
        'npatlit': '비특허문헌', 'refsigns': '부호의 설명',
        'deposit': '수탁번호', 'seqtext': '서열목록 자유텍스트',
        'problem': '해결하려는 과제', 'solution': '과제의 해결 수단',
        'effects': '발명의 효과', 'drawdesc': '도면의 간단한 설명',
        'bestmode': '최선의 형태', 'embodiments': '발명의 실시 내용',
        'industrial': '산업상 이용가능성', 'claims': '청구범위',
        'claim': '청구항', 'drawings': '도면', 'figure': '도',
        'abstract': '요약서', 'summary': '요약', 'absfig': '대표도'}
    for where, t in dropped:
        # body text right under a container heading (【청구범위】, 【도면】,
        # 【요약서】) has no XML slot - it used to vanish without a word
        WARNINGS.append('【%s】 바로 아래 문단은 넣을 자리가 없어 빠짐: "%s"'
                        % (sec_name.get(where, where), t[:60]))
    for h, where in unknown_heads:
        WARNINGS.append('지원하지 않는 제목 %s - 항목으로 만들지 않고 [ ] 본문 '
                        '줄로 앞 섹션(【%s】)에 넣음'
                        % (h, sec_name.get(where, where)))

    # --- write images + build <figure> list -------------------------------
    os.makedirs(outdir, exist_ok=True)
    fig_xml = []
    img_id = [0]
    # media target -> original bytes, for image emission
    media = {}
    with zipfile.ZipFile(src) as zf:
        for name in zf.namelist():
            if name.startswith('word/media/'):
                media[name] = zf.read(name)

    def emu_mm(v):
        # docx extent is EMU; KIPO img he/wi are whole mm (1mm = 36000 EMU)
        return max(1, int(round((v or 0) / 36000.0)))

    emitted_files = {}      # mediaTarget -> (fname, fmt); dedupe repeats
    file_seq = [0]          # pat%05d file counter

    def img_ref(tgt, cx, cy):
        """Write the image file on first use and return its <img> XML."""
        data = media.get(tgt)
        if data is None:
            # rendered-equation pseudo target ('@eqN') — bytes live in imgfiles
            try:
                with open(imgfiles[tgt], 'rb') as fh:
                    data = fh.read()
            except Exception:
                return ''
        if tgt in emitted_files:
            if emitted_files[tgt] is None:
                return ''
            fname, fmt = emitted_files[tgt]
        else:
            file_seq[0] += 1
            base = os.path.join(outdir, 'pat%05d' % file_seq[0])
            try:
                fname, fmt = _emit_figure_image(data, base, cx, cy,
                                                _img_label(tgt))
            except Exception as e:
                # an image Pillow can't open (e.g. a bare SVG) used to be
                # written raw under a .jpg name - leave it out and say so
                WARNINGS.append('그림 %s: 열 수 없는 형식이라 빠짐 (%s)'
                                % (_img_label(tgt), type(e).__name__))
                emitted_files[tgt] = None
                return ''
            emitted_files[tgt] = (fname, fmt)
        img_id[0] += 1
        wi, he = emu_mm(cx), emu_mm(cy)
        # KIPO page box is 165x222mm (E-218); clamp oversized extents
        # proportionally — he/wi are display dims, the file stays untouched.
        if wi > 165 or he > 222:
            s = min(165.0 / wi, 222.0 / he)
            wi, he = max(1, int(wi * s)), max(1, int(he * s))
        return ('<img id="i%04d" he="%d" wi="%d" file="%s" img-format="%s"/>'
                % (img_id[0], he, wi, fname, fmt))

    def runs_with_imgs(runs, images):
        """Paragraph body XML with <img> elements spliced at their original
        text offsets (equations/tables arrive as inline images)."""
        if not images:
            return runs_to_xml(runs)
        out, off = [], 0
        pending = sorted(images, key=lambda i: i[3])
        for text, mask, sz, color in runs:
            while pending and pending[0][3] <= off:
                t, cx, cy, _ = pending.pop(0)
                out.append(img_ref(t, cx, cy))
            out.append(runs_to_xml([(text, mask, sz, color)]))
            off += len(text)
        for t, cx, cy, _ in pending:
            out.append(img_ref(t, cx, cy))
        return ''.join(out)

    emitted_fignums = []
    for f in figures:
        if not f['imgs']:
            continue
        src_imgs = f['imgs']
        if pct and len(src_imgs) > 1:
            # ST.36 <figure> is (img): one image per 도
            WARNINGS.append('도 %s: 이미지 %d개 중 첫 번째만 넣음 (PCT 도면은 '
                            '도마다 이미지 1개)' % (f['num'], len(src_imgs)))
            src_imgs = src_imgs[:1]
        imgs = [img_ref(t, cx, cy) for (t, cx, cy, _p) in src_imgs]
        imgs = [i for i in imgs if i]
        if imgs:
            emitted_fignums.append(f['num'])
            fig_xml.append('<figure num="%s">%s</figure>' %
                           (_esc(f['num']), ''.join(imgs)))

    # --- assemble ---------------------------------------------------------
    def paras_xml(bucket, counter):
        rows = []

        def p_row(body, center, key):
            """One <p>; a centered one is noted for center_hlt_paragraphs
            (the XML cannot say it: see there)."""
            n = counter()
            rows.append('<p num="%04d">%s</p>' % (n, body))
            if center:
                CENTER_PARAS.append(('p', n, key, body.count('<img ')))

        for runs, images, center in buckets.get(bucket, []):
            if isinstance(runs, dict) and 'table' in runs:
                # 【표 N】 item with the table itself (표를 표로)
                rows.append('<p num="%04d"><tables num="%s">%s</tables></p>' % (
                    counter(), _esc(runs['num']), oasis_table(
                        runs['table'], runs_with_imgs,
                        None if pct else OASIS_NS)))
                continue
            if isinstance(runs, dict):
                # 【수학식 N】-style item: the element alone in its <p>
                inner = ''.join(img_ref(t, cx, cy) for t, cx, cy, _p in images)
                if inner:
                    n = counter()
                    rows.append('<p num="%04d"><%s num="%s">%s</%s></p>' % (
                        n, runs['obj'], _esc(runs['num']), inner,
                        runs['obj']))
                    if center:
                        CENTER_PARAS.append(('obj', n, '',
                                             inner.count('<img ')))
                continue
            if not runs and len(images) > 1 and all(
                    i[0].startswith('@tbl') for i in images):
                # a long table cut into several pictures: one <p> each.
                # Inside one <p> they are inline pictures that run on - two
                # narrow ones side by side - and neither import keeps them
                # apart (PCT drops a <br/>, the domestic one starts an
                # unnumbered paragraph that loses the alignment).
                for t, cx, cy, _p in images:
                    one = img_ref(t, cx, cy)
                    if one:
                        p_row(one, center, '')
                continue
            body = runs_with_imgs(runs, images)
            if not body.strip():
                continue
            p_row(body, center, ''.join(r[0] for r in runs))
        return ''.join(rows)

    _ctr = [0]
    def counter():
        _ctr[0] += 1
        return _ctr[0]

    # a (heading*,p+)+ section is only valid if it holds at least one <p>;
    # an empty one breaks NKEditor's submission export, so omit it.
    def sect(tag, bucket):
        body = paras_xml(bucket, counter)
        return '<%s>%s</%s>' % (tag, body, tag) if body else ''

    def citation_xml():
        """<citation-list>: text right under 【선행기술문헌】, then
        【특허문헌】 / 【비특허문헌】 (both must sit inside the list)."""
        body = (paras_xml('citation', counter) +
                sect('patent-literature', 'patlit') +
                sect('non-patent-literature', 'npatlit'))
        return '<citation-list>%s</citation-list>' % body if body else ''

    def tail_xml():
        """Items after the embodiments (부호의 설명, 산업상 이용가능성,
        수탁번호, 서열목록 자유텍스트) in the order the docx has them."""
        tags = {'refsigns': 'reference-signs-list',
                'industrial': 'industrial-applicability',
                'deposit': 'reference-to-deposited-biological-material',
                'seqtext': 'sequence-list-text'}
        keys = sorted(tags, key=lambda b: (order_seen.index(b)
                                           if b in order_seen else 99))
        return ''.join(sect(tags[b], b) for b in keys)

    if pct:
        return _write_pct_xml(outdir, xml_name, title, buckets, claims,
                              fig_xml, absfig or absfig_img, sect, paras_xml,
                              counter, runs_with_imgs, citation_xml, tail_xml,
                              lang='en' if en else 'ko')

    # text right under 【발명의 내용】 before any sub-item: fold it into the
    # first sub-item present (a summary-of-invention of bare p's otherwise)
    direct = buckets.pop('disclosure', [])
    if direct:
        for b in ('problem', 'solution', 'effects'):
            if buckets.get(b):
                buckets[b] = direct + buckets[b]
                direct = []
                break
    if direct:
        buckets['disclosure'] = direct
    def soi_xml():
        # built in place so <p num> runs in document order
        soi = (paras_xml('disclosure', counter) +
               sect('tech-problem', 'problem') +
               sect('tech-solution', 'solution') +
               sect('advantageous-effects', 'effects'))
        return ('<summary-of-invention>%s</summary-of-invention>' % soi
                if soi else '')

    def embodiments_xml():
        body = paras_xml('embodiments', counter)
        for key, num in examples:
            ex = paras_xml(key, counter)
            if ex:
                body += '<embodiments-example%s>%s</embodiments-example>' % (
                    ' ex-num="%s"' % _esc(num) if num else '', ex)
        return ('<description-of-embodiments>%s</description-of-embodiments>'
                % body if body else '')

    L = []
    L.append('<?xml version="1.0" encoding="euc-kr" ?>')
    L.append('<KIPO keapsVersion="4.02" editorKind="K" pageCount="1" '
             'xmlns="http://www.kipo.go.kr">')
    L.append('<PatentCAFDOC docflag="1.0" documentID="0">')
    L.append('<description>')
    L.append('<invention-title>%s</invention-title>' %
             _esc(' '.join(title)))
    L.append(sect('technical-field', 'techfield'))
    L.append(sect('background-art', 'background'))
    L.append(citation_xml())
    L.append(soi_xml())
    L.append(sect('description-of-drawings', 'drawdesc'))
    L.append(embodiments_xml())
    L.append(tail_xml())
    L.append('</description>')
    # claims
    L.append('<claims>')
    for c in claims:
        body = '<br/>'.join(runs_with_imgs(r, i) for r, i in c['paras']
                            if runs_with_imgs(r, i).strip())
        L.append('<claim num="%s"><claim-text>%s</claim-text></claim>' %
                 (_esc(c['num']), body))
    L.append('</claims>')
    # abstract
    L.append('<abstract><summary>%s</summary>' %
             paras_xml('summary', counter))
    # the abstract figure reference must resolve to an emitted <figure num>;
    # docx 대표도 text may name a group ("도 3") that emitted as 3a/3b.
    if absfig and absfig not in emitted_fignums:
        cand = [n for n in emitted_fignums if n.startswith(absfig)]
        absfig = cand[0] if cand else None
    if not absfig and emitted_fignums:
        absfig = emitted_fignums[0]
    if absfig_img:
        # 대표도 carried its own image (E-242 allows exactly one)
        inner = ''.join(img_ref(t, cx, cy) for t, cx, cy, _p in absfig_img[:1])
        L.append('<abstract-figure><p num="%04d">%s</p></abstract-figure>'
                 % (counter(), inner))
    elif absfig:
        L.append('<abstract-figure><p num="%04d"><figref num="%s"/></p>'
                 '</abstract-figure>' % (counter(), _esc(absfig)))
    L.append('</abstract>')
    # drawings
    L.append('<drawings>')
    L.extend(fig_xml)
    L.append('</drawings>')
    L.append('</PatentCAFDOC>')
    L.append('</KIPO>')
    xml = '\n'.join(L)
    xp = os.path.join(outdir, xml_name)
    with open(xp, 'wb') as f:
        f.write(xml.encode('cp949', 'replace'))
    return xp


def _write_pct_xml(outdir, xml_name, title, buckets, claims, fig_xml,
                   had_absfig, sect, paras_xml, counter, runs_with_imgs,
                   citation_xml, tail_xml, lang='ko'):
    """Assemble the 국문/영문 PCT application-body xml from
    build_patent_xml's parsed sections (same buckets/claims/figures as the
    domestic path)."""
    # text right under 【발명의 내용】 before any sub-heading: <disclosure> is
    # either sub-elements or plain p's, not both — fold it into the first
    # sub-section present, else emit it as the disclosure's own p's
    direct = buckets.pop('disclosure', [])
    if direct:
        for b in SOI:
            if buckets.get(b):
                buckets[b] = direct + buckets[b]
                direct = []
                break
    if direct:
        buckets['disclosure'] = direct
    if had_absfig:
        WARNINGS.append('【대표도】 무시함 (PCT 서식에는 대표도 항목이 없음)')

    L = ['<?xml version="1.0" encoding="euc-kr" ?>',
         '<!DOCTYPE application-body SYSTEM "application-body-v1-6.dtd" >',
         '<application-body lang="%s" dtd-version="1.6" country="KR">' % lang,
         '<description>',
         '<invention-title>%s</invention-title>' % _esc(' '.join(title)),
         sect('technical-field', 'techfield'),
         sect('background-art', 'background'),
         citation_xml()]
    soi = (sect('tech-problem', 'problem') +
           sect('tech-solution', 'solution') +
           sect('advantageous-effects', 'effects'))
    if soi:
        L.append('<disclosure>%s</disclosure>' % soi)
    elif direct:
        L.append(sect('disclosure', 'disclosure'))
    for b in ('drawdesc', 'bestmode', 'embodiments'):
        L.append(sect(PCT_TAG[b], b))
    L.append(tail_xml())            # 부호의 설명, 산업상 이용가능성, ...
    L.append('</description>')
    # the PCT import drops <br/> inside claim-text (claim lines run together:
    # "메모리; 및프로세싱 ..."); one sibling <claim-text> per line keeps them
    L.append('<claims>')
    for c in claims:
        lines = [runs_with_imgs(r, i) for r, i in c['paras']]
        body = ''.join('<claim-text>%s</claim-text>' % s
                       for s in lines if s.strip())
        L.append('<claim num="%s">%s</claim>' %
                 (_esc(c['num']), body or '<claim-text></claim-text>'))
    L.append('</claims>')
    abst = paras_xml('summary', counter)
    if abst:
        L.append('<abstract>%s</abstract>' % abst)
    if fig_xml:
        L.append('<drawings>')
        L.extend(fig_xml)
        L.append('</drawings>')
    L.append('</application-body>')
    xp = os.path.join(outdir, xml_name)
    with open(xp, 'wb') as f:
        f.write('\n'.join(L).encode('cp949', 'replace'))
    return xp


# --- OpinionDOC (의견서) XML emission ---------------------------------------
# Vocabulary from an NKEditor-exported 의견서 and DOCCommon.xsd:
#   <KIPO><OpinionDOC><Opinion> (P | BR)* </Opinion></OpinionDOC></KIPO>
#   <P indent="14|0" align="JUSTIFIED|LEFT|CENTER|RIGHT"> text, <B> <I> <U>
#     <SB>sub <SP>sup, <BR/>, <EMI id height width file/> (mm, opnNNNNN.jpg)
#   tables: <P indent="0" align="LEFT"><table><tgroup xmlns=OASIS cols>
#     <colspec colnum colname colwidth/> (1/1800 inch) <tbody><row>
#     <entry align colname | namest nameend | morerows> ... </entry>
# The Opinion element itself is the 【의견내용】 item, so a docx 【의견내용】
# line is dropped. Indent follows docx2hml's rule (verified against the
# firm's filed 의견서): 【...】 lines, bare [청구항 N] and 인용발명N captions
# 0, all other paragraphs 14.
OPN_TABLE_WIDTH = 11686       # full text width in colwidth units (165mm)
OASIS_NS = 'http://www.oasis-open.org/tables/exchange/1.0'


def runs_to_opn(runs):
    out = []
    for text, mask, sz, color in runs:
        if not text:
            continue
        mask = _script_plain(text, mask)
        t = _esc(text)
        if mask & STYLE_SUB:
            t = '<SB>' + t + '</SB>'
        elif mask & STYLE_SUPER:
            t = '<SP>' + t + '</SP>'
        if mask & STYLE_UNDERLINE:
            t = '<U>' + t + '</U>'
        if mask & STYLE_BOLD:
            t = '<B>' + t + '</B>'
        if mask & STYLE_ITALIC:
            t = '<I>' + t + '</I>'
        out.append(t)
    return ''.join(out)


def build_opinion_xml(src, blocks, outdir, imgfiles, xml_name='opinion.xml'):
    """Emit a KIPO OpinionDOC xml + opn* JPEG images into outdir.
    blocks: parse_docx(..., blocks=True) output. Returns the xml path."""
    os.makedirs(outdir, exist_ok=True)
    media = {}
    with zipfile.ZipFile(src) as zf:
        for name in zf.namelist():
            if name.startswith('word/media/'):
                media[name] = zf.read(name)
    seq = [0]

    def emi(tgt, cx, cy):
        data = media.get(tgt)
        if data is None:                 # rendered equation ('@eqN')
            try:
                with open(imgfiles[tgt], 'rb') as fh:
                    data = fh.read()
            except Exception:
                return ''
        # 의견서 images are not normalized to G4 (user rule 2026-11-05):
        # they stay JPEG as before, color included
        seq[0] += 1
        fname = 'opn%05d.jpg' % seq[0]
        path = os.path.join(outdir, fname)
        if data[:3] == b'\xff\xd8\xff':
            with open(path, 'wb') as fh:
                fh.write(data)
        else:
            im = open_media(data)
            if im.mode in ('RGBA', 'LA', 'P'):
                bg = Image.new('RGB', im.size, 'white')
                im = im.convert('RGBA')
                bg.paste(im, mask=im.split()[-1])
                im = bg
            elif im.mode != 'RGB':
                im = im.convert('RGB')
            im.save(path, 'JPEG', quality=92)
        wi = max(1, int(round((cx or 0) / 36000.0)))
        he = max(1, int(round((cy or 0) / 36000.0)))
        if wi > 165 or he > 222:         # KIPO page box, keep aspect
            s = min(165.0 / wi, 222.0 / he)
            wi, he = max(1, int(wi * s)), max(1, int(he * s))
        return '<EMI id="%d" height="%d" width="%d" file="%s"/>' % (
            seq[0], he, wi, fname)

    def inline(runs, images):
        if not images:
            return runs_to_opn(runs)
        out, off = [], 0
        pending = sorted(images, key=lambda i: i[3])
        for r in runs:
            while pending and pending[0][3] <= off:
                t, cx, cy, _ = pending.pop(0)
                out.append(emi(t, cx, cy))
            out.append(runs_to_opn([r]))
            off += len(r[0])
        out.extend(emi(t, cx, cy) for t, cx, cy, _ in pending)
        return ''.join(out)

    def align(pp, default):
        jc = (pp or {}).get('jc')
        return {PALIGN_CENTER: 'CENTER', PALIGN_RIGHT: 'RIGHT'}.get(jc, default)

    def table(t):
        return ('<P indent="0" align="LEFT">' +
                oasis_table(t, inline, OASIS_NS, '<BR/>') + '</P>')

    body = []
    for kind, item in blocks:
        if kind == 'tbl':
            if item['rows']:
                body.append(table(item))
            continue
        runs, images, pp = item
        text = ''.join(r[0] for r in runs).strip()
        if text == '【의견내용】' and not images:
            continue
        if not text and not images:
            body.append('<BR/>')
            continue
        flush = (text.startswith('【') or
                 re.match(r'^\[청구항\s*\d+\]$', text) or
                 re.match(r'^인용발명\d', text))
        body.append('<P indent="%d" align="%s">%s</P>' % (
            0 if flush else 14, align(pp, 'JUSTIFIED'), inline(runs, images)))
    # leading blank lines would sit right under the 【의견내용】 marker
    while body and body[0] == '<BR/>':
        body.pop(0)
    xml = '\n'.join(['<?xml version="1.0" encoding="euc-kr" ?>',
                     '<KIPO keapsVersion="4.02" editorKind="K" pageCount="1" '
                     'xmlns="http://www.kipo.go.kr">',
                     '<OpinionDOC>', '<Opinion>'] + body +
                    ['</Opinion>', '</OpinionDOC>', '</KIPO>'])
    xp = os.path.join(outdir, xml_name)
    with open(xp, 'wb') as f:
        f.write(xml.encode('cp949', 'replace'))
    return xp


def split_cp949(data, limit):
    """Split cp949 bytes at char boundaries into <=limit chunks."""
    chunks = []
    start = 0
    n = len(data)
    while start < n:
        end = min(start + limit, n)
        # don't split a 2-byte cp949 char: a lead byte 0x81-0xFE must pair
        # walk back if the byte at 'end-1' is an odd-count lead byte run
        if end < n:
            k = end - 1
            lead = 0
            while k >= start and 0x81 <= data[k] <= 0xFE:
                lead += 1
                k -= 1
            if lead % 2 == 1:
                end -= 1
            if end <= start:           # safety: at least one byte
                end = start + 1
        chunks.append(data[start:end])
        start = end
    return chunks


def build_job(paras, imgdir, imgfiles, skel=None):
    """paras: list of (runs, images, paraProps) -> job bytes.
    imgdir: dir for HLT%N.HIF staging. imgfiles: {mediaTarget: extractedPath}.
    skel: path to a .frm structured skeleton (Patentd.frm); when set the job is
          emitted section-tagged so TerConv fills the skeleton's elements.
    Job format:
      u32 imgDirLen; imgDir (utf8)
      u32 skelLen; skel (utf8)               # empty -> flat (unstructured) doc
      u32 secCount
        per section: u32 tagLen; tag (cp949) # element display name; ''=default
      u32 lineCount
      per line: u32 secIndex; u8 kind
        kind 0 (text): u32 len; bytes; u8 term; u32 nfmt;
                       fmts: u32 s,u32 e,u32 mask,i32 sizeX2,u32 colorBGR
        kind 1 (image): u32 pathLen; path(utf8);
                        i32 dispW_pt; i32 dispH_pt; i32 pxW; i32 pxH
      both end with: u8 hasPara; i32 left,right,first; u32 pflags;
                     i32 spBef, spAft, spBet   (twips)
    """
    lines = []          # (secIndex, lineTuple)
    sections = []       # index -> skeleton element display name ('' = default)
    secmap = {}
    hif = [0]           # next hif index

    def sec_index(name):
        if name not in secmap:
            secmap[name] = len(sections)
            sections.append(name)
        return secmap[name]

    sec_index('')       # section 0: content before the first 【…】 marker
    cur_sec = 0

    def para_spec(pp):
        """(hasPara, left,right,first, pflags, spB,spA,spBt)"""
        if not pp:
            return (0, 0, 0, 0, 0, 0, 0, 0)
        return (1,
                pp.get('left', 0), pp.get('right', 0), pp.get('first', 0),
                pp.get('jc', PALIGN_LEFT),
                pp.get('before', 0), pp.get('after', 0), 160)

    for runs, images, pp in paras:
        ps = para_spec(pp)
        ptext = ''.join(r[0] for r in runs).strip()
        elem = canon_element(ptext)
        if elem:
            name, keep = elem
            cur_sec = sec_index(name)
            if not keep:
                # The skeleton already draws the 【…】 element marker — emitting
                # the docx heading too would show it twice. Numbered elements
                # (청구항/도) keep their heading so the index isn't lost.
                continue
        # text part
        pieces = []
        fmts = []
        pos = 0
        for text, mask, sz, color in runs:
            b = cp949(text)
            if not b:
                continue
            if (mask or sz >= 0 or color >= 0) and len(b):
                fmts.append((pos, pos + len(b), mask, sz, color))
            pieces.append(b)
            pos += len(b)
        data = b''.join(pieces)

        if not data and not images:
            lines.append((cur_sec, ('t', b'', True, [], ps)))
            continue

        if data:
            chunks = split_cp949(data, MAX_CHUNK)
            base = 0
            for ci, ch in enumerate(chunks):
                last = ci == len(chunks) - 1 and not images
                lo, hi = base, base + len(ch)
                lf = []
                for (s, e, mk, sz, color) in fmts:
                    if e <= lo or s >= hi:
                        continue
                    lf.append((max(s, lo) - lo, min(e, hi) - lo, mk, sz, color))
                lines.append((cur_sec, ('t', ch, last, lf, ps)))
                base = hi

        for (tgt, cx, cy, pos) in images:
            path = imgfiles.get(tgt)
            if not path:
                continue
            data_b = open(path, 'rb').read()
            dims = img_px_dims(data_b)
            pxW = pxH = None
            dpi = None
            if dims:
                pxW, pxH, dpi = dims
            # display size in points: prefer docx extent (EMU/12700), else px->pt via dpi
            if cx and cy:
                dw, dh = cx // 12700, cy // 12700
            elif pxW and pxH:
                use_dpi = dpi or 96
                dw, dh = int(pxW * 72 / use_dpi), int(pxH * 72 / use_dpi)
            else:
                dw = dh = 0
            if not pxW or not pxH:
                pxW = int(dw * 96 / 72) if dw else 0
                pxH = int(dh * 96 / 72) if dh else 0
            lines.append((cur_sec, ('i', path, dw, dh, pxW, pxH, ps)))

    d = imgdir.encode('utf-8')
    sb = (skel or '').encode('utf-8')
    out = [struct.pack('<I', len(d)), d]
    out.append(struct.pack('<I', len(sb)))
    out.append(sb)
    out.append(struct.pack('<I', len(sections)))
    for s in sections:
        eb = s.encode('cp949', 'replace')
        out.append(struct.pack('<I', len(eb)))
        out.append(eb)
    out.append(struct.pack('<I', len(lines)))
    for sec, ln in lines:
        out.append(struct.pack('<I', sec))
        if ln[0] == 't':
            _, ch, term, lf, ps = ln
            out.append(b'\x00')
            out.append(struct.pack('<I', len(ch)))
            out.append(ch)
            out.append(b'\x01' if term else b'\x00')
            out.append(struct.pack('<I', len(lf)))
            for (s, e, mk, sz, color) in lf:
                out.append(struct.pack('<IIIiI', s, e, mk, sz, color & 0xFFFFFFFF))
        else:
            _, path, dw, dh, pw, ph, ps = ln
            pb = path.encode('utf-8')
            out.append(b'\x01')
            out.append(struct.pack('<I', len(pb)))
            out.append(pb)
            out.append(struct.pack('<iiii', dw, dh, pw, ph))
        if ps[0]:
            out.append(b'\x01')
            out.append(struct.pack('<iiiIiii', ps[1], ps[2], ps[3], ps[4], ps[5], ps[6], ps[7]))
        else:
            out.append(b'\x00')
    return b''.join(out)


def open_media(data):
    """Pillow image of docx media bytes. WMF/EMF (OLE previews such as
    MathType equations) load at 72 dpi by default - a 26x18 px blot once
    thresholded - so they are rasterized at 600 dpi on white."""
    im = Image.open(io.BytesIO(data))
    if im.format in ('WMF', 'EMF') or data[:4] == b'\xd7\xcd\xc6\x9a' \
            or data[40:44] == b' EMF':
        im.load(dpi=600)
        if im.mode in ('RGBA', 'LA', 'P'):
            bg = Image.new('RGB', im.size, 'white')
            bg.paste(im.convert('RGBA'), mask=im.convert('RGBA').split()[3])
            im = bg
    else:
        im.load()
    return im


G4_DPI = 300                  # KIPO submission images: 1-bit, 300dpi, Group 4
PAGE_MM = (165.0, 222.0)      # KIPO page box (E-218)
# image normalization record of the XML build: {'ok': [label], 'fixed':
# [note]}; the flat path's staging keeps its own until it is the one used
IMG_REPORT = {'ok': [], 'fixed': []}
FLAT_IMG_REPORT = {'ok': [], 'fixed': []}
# 이미지 자동 변환: on -> every spec/PCT/flat image becomes 1-bit 300dpi G4
# TIFF; off (--no-image-convert / GUI checkbox) -> images go in as they are
# (domestic filings may carry color). 의견서 images are never normalized.
IMAGE_CONVERT = True
# off (--no-review / GUI checkbox): no .rtf / .compare.docx after the .hlt
MAKE_REVIEW = True
ASIS_NOT_BW = []              # with conversion off: gray/color images kept


def _img_label(tgt):
    """Short name of a media target for reports ('image3.png', '수식 7')."""
    if tgt.startswith(COMB_PREFIX):
        return '결합 문자 ' + _comb_letter(tgt)
    if tgt.startswith('@eq'):
        return '수식 ' + tgt[3:]
    if tgt.startswith('@tbl'):
        return '표 ' + tgt[4:]
    return os.path.basename(tgt)


def _img_desc(im, data):
    """'PNG RGB 96dpi 400x300' style description of a source image."""
    fmt = im.format or ('TIFF' if data[:4] in (b'II*\x00', b'MM\x00*') else
                        'WMF' if data[:4] == b'\xd7\xcd\xc6\x9a' else
                        'EMF' if data[40:44] == b' EMF' else '?')
    comp = im.info.get('compression')
    dpi = _src_dpi(im)
    bits = {'1': '1비트', 'L': '회색조', 'P': '팔레트', 'RGB': '컬러',
            'RGBA': '컬러(투명)', 'LA': '회색조(투명)', 'CMYK': 'CMYK'
            }.get(im.mode, im.mode)
    parts = [fmt, bits]
    if fmt == 'TIFF':
        parts.append({'group4': 'G4', 'raw': '무압축', 'tiff_lzw': 'LZW',
                      'group3': 'G3', 'packbits': 'PackBits',
                      'tiff_adobe_deflate': 'Deflate', 'jpeg': 'JPEG압축'
                      }.get(comp, comp or '무압축'))
    parts.append('%ddpi' % round(dpi[0]) if dpi and dpi[0] else 'dpi없음')
    parts.append('%dx%d' % im.size)
    return ' '.join(parts)


def _src_dpi(im):
    """(xdpi, ydpi) of a source image, None when absent - Pillow reports a
    TIFF without ResolutionUnit as 1 dpi, which is no resolution at all."""
    dpi = im.info.get('dpi')
    if dpi and len(dpi) == 2 and dpi[0] >= 50 and dpi[1] >= 50:
        return dpi
    return None


def _is_g4_300(im, data):
    dpi = _src_dpi(im)
    return (data[:4] in (b'II*\x00', b'MM\x00*') and im.mode == '1'
            and im.info.get('compression') == 'group4'
            and bool(dpi) and abs(dpi[0] - G4_DPI) < 1
            and abs(dpi[1] - G4_DPI) < 1
            and getattr(im, 'n_frames', 1) == 1)


def normalize_g4(data, cx=None, cy=None, label='', report=None):
    """Return docx image bytes as a 1-bit 300dpi Group-4 TIFF - the one
    image format of a KIPO submission (equations, tables and drawings
    alike). A TIFF that already is single-page 1-bit G4 at 300dpi passes
    through byte for byte; anything else (PNG/JPEG/GIF/BMP/WMF/EMF, and
    TIFFs that are gray, color, uncompressed, LZW, G3 or not 300dpi) is
    rebuilt and listed in the review report:
      - transparency is flattened onto white;
      - size: the display extent (cx, cy EMU, clamped to the 165x222mm page
        box like the XML he/wi) at 300dpi; without an extent the source
        dpi, without a dpi the source pixels. Within 3% of the current size
        only the dpi tag changes (no resampling of finished drawings);
      - line art (<25% midtone pixels: drawings, equations, tables,
        antialiased text) is thresholded on the darkest channel, so thin
        or light-colored lines stay black; downscaling lowers the cutoff
        towards white so 1px lines survive;
      - continuous-tone content (photos, gradients) is Floyd-Steinberg
        dithered from luminance and reported, since it changes look.
    report: dict collecting 'ok' labels / 'fixed' notes (IMG_REPORT)."""
    from PIL import ImageChops
    if report is None:
        report = IMG_REPORT
    im = open_media(data)
    if _is_g4_300(im, data):
        report['ok'].append(label)
        return data
    before = _img_desc(im, data)
    src_dpi = _src_dpi(im)
    if getattr(im, 'n_frames', 1) > 1:
        im.seek(0)
    if im.mode in ('RGBA', 'LA', 'P', 'PA') or 'transparency' in im.info:
        rgba = im.convert('RGBA')
        bg = Image.new('RGB', im.size, 'white')
        bg.paste(rgba, mask=rgba.split()[3])
        im = bg
    elif im.mode == '1':
        im = im.convert('L')
    elif im.mode not in ('L', 'RGB'):
        im = im.convert('RGB')          # CMYK, I;16, ...

    # target pixel size at 300dpi
    w0, h0 = im.size
    tw, th = w0, h0
    if cx and cy and cx > 0 and cy > 0:
        wmm, hmm = cx / 36000.0, cy / 36000.0
        if wmm > PAGE_MM[0] or hmm > PAGE_MM[1]:
            s = min(PAGE_MM[0] / wmm, PAGE_MM[1] / hmm)
            wmm, hmm = wmm * s, hmm * s
        tw = max(1, int(round(wmm / 25.4 * G4_DPI)))
        th = max(1, int(round(hmm / 25.4 * G4_DPI)))
    else:
        if src_dpi and src_dpi[0] and src_dpi[1]:
            tw = max(1, int(round(w0 * G4_DPI / float(src_dpi[0]))))
            th = max(1, int(round(h0 * G4_DPI / float(src_dpi[1]))))
    if abs(tw - w0) <= 0.03 * w0 and abs(th - h0) <= 0.03 * h0:
        tw, th = w0, h0

    lum = im.convert('L')
    hist = lum.histogram()
    tot = w0 * h0 or 1
    photo = sum(hist[56:200]) > 0.25 * tot
    if photo:
        # mostly mid-gray: a photo/gradient, or line art on large flat
        # fills (gray boxes, shaded panels) - the latter keeps crisp text
        # and a dot screen through to_bilevel instead of dithering
        photo = not _is_shading_not_photo(lum)
    if photo:
        g = lum if (tw, th) == (w0, h0) else lum.resize((tw, th), Image.LANCZOS)
        out = g.convert('1')            # Floyd-Steinberg dither
        how = '디더링(사진/명암 그림)'
    else:
        if im.mode == 'RGB':
            r, gch, b = im.split()
            g = ImageChops.darker(ImageChops.darker(r, gch), b)
        else:
            g = lum
        scale = min(tw / float(w0), th / float(h0))
        if (tw, th) != (w0, h0):
            g = g.resize((tw, th), Image.LANCZOS)
        cut = 128 if scale >= 1 else min(200, int(255 * (1 - 0.5 * scale)))
        out = to_bilevel(g, cut)
        how = '흑백 변환' + (', 음영은 점무늬' if _has_shading(g) else '')
    buf = io.BytesIO()
    out.save(buf, 'TIFF', compression='group4', dpi=(G4_DPI, G4_DPI))
    report['fixed'].append('그림 %s: %s -> 1비트 G4 300dpi %dx%d (%s)' % (
        label or '?', before, tw, th, how))
    return buf.getvalue()


SHADE_CELL = 6               # dot-screen cell (px at 300dpi = 0.5 mm, 50 lpi)


def _screen_matrix(n=SHADE_CELL):
    """Clustered-dot threshold matrix (values 0..255): a dot grows from the
    cell centre outwards, so a shade prints as round dots on a regular
    grid (compresses well in G4, unlike dispersed dither)."""
    c = (n - 1) / 2.0
    cells = sorted(((x - c) ** 2 + (y - c) ** 2, y, x)
                   for y in range(n) for x in range(n))
    m = [[0] * n for _ in range(n)]
    for k, (_d, y, x) in enumerate(cells):
        m[y][x] = int((k + 0.5) * 256 / (n * n))
    return m


def to_bilevel(g, cut=128):
    """1-bit image of an 8-bit gray `g` that keeps shading visible: flat
    mid-gray areas (table cell shading, gray box fills) become a dot screen
    whose coverage follows their darkness (capped at 40% so black text on
    them stays legible; lighter than 240 - 5% shading - stays white);
    flat areas darker than 100 stay solid black (white text on them);
    everything else - text, lines, their antialiased edges - is black when
    darker than `cut` scaled to the lightest pixel around it (cut on
    white), so text inside a shaded cell keeps its weight and a thin clear
    rim instead of merging with the shading."""
    from PIL import ImageChops, ImageFilter
    lo, hi = g.filter(ImageFilter.MinFilter(5)), g.filter(ImageFilter.MaxFilter(5))
    flat = ImageChops.subtract(hi, lo).point(lambda v: 255 if v < 24 else 0)
    # strokes: darker than cut scaled to the local background (the lightest
    # pixel around): an antialiased stroke pixel then needs the same ink
    # coverage on a shaded cell as on white, so text keeps its weight and
    # the shading right next to it stays clear
    bright = g.filter(ImageFilter.MaxFilter(7))
    ref = bright.point(lambda v, c=cut: int(v * c / 255.0))
    ink = ImageChops.subtract(ref, g).point(lambda v: 255 if v > 0 else 0)
    # flat areas: solid black below 100, white from 240 (5% shading and
    # resampling ripple), dot screen between
    def cover(v):
        if v < 100:
            return 255
        if v >= 240:
            return 0
        return int(round(min(0.4, (240 - v) / 140.0 * 0.45) * 255))
    want = g.point(cover)
    n = SHADE_CELL
    m = _screen_matrix(n)
    tile = Image.new('L', (n, n))
    tile.putdata([m[y][x] for y in range(n) for x in range(n)])
    strip = Image.new('L', (g.size[0], n))
    for x in range(0, g.size[0], n):
        strip.paste(tile, (x, 0))
    thr = Image.new('L', g.size)
    for y in range(0, g.size[1], n):
        thr.paste(strip, (0, y))
    dots = ImageChops.subtract(want, thr).point(lambda v: 255 if v > 0 else 0)
    black = Image.composite(dots, ink, flat)        # 255 = black
    return black.point(lambda v: 0 if v else 255, '1')


def _flat_mid_hist(g):
    """Histogram of the flat (5x5 range < 24) pixels of `g` in the shading
    band 100..239 - the pixels to_bilevel turns into a dot screen."""
    from PIL import ImageChops, ImageFilter
    rng = ImageChops.subtract(g.filter(ImageFilter.MaxFilter(5)),
                              g.filter(ImageFilter.MinFilter(5)))
    mask = ImageChops.multiply(
        rng.point(lambda v: 255 if v < 24 else 0),
        g.point(lambda v: 255 if 100 <= v < 240 else 0))
    return g.histogram(mask)


def _has_shading(g):
    """True when flat shading covers more than 0.2% of `g`."""
    return sum(_flat_mid_hist(g)) > 0.002 * g.size[0] * g.size[1]


def _is_shading_not_photo(g):
    """Mostly mid-gray image: True when its flat mid-gray pixels are a few
    uniform fills (shaded boxes/cells: 8 gray levels hold >=80% of them),
    False for photos and gradients (tones spread over many levels)."""
    h = _flat_mid_hist(g)
    n = sum(h)
    if n < 0.3 * sum(g.histogram()[56:200]):
        return False                  # most midtones are not flat: a photo
    return sum(sorted(h, reverse=True)[:8]) >= 0.8 * n


# --- long tables -----------------------------------------------------------
# EqRender hands a table over at 300 dpi, at most 165 mm wide but as tall as
# it is - and in several parts when Word could not copy it in one picture.
# KIPO takes pictures of up to 165 x 222 mm (E-218), so a taller table goes
# in as several pictures, cut between rows. (It used to be one picture of
# the table's first Word page only: the rest was lost.)
#
# TABLE_METHOD 'pages' (the Word add-in's way): EqRender has Word break the
# table into pages of the picture's height and exports them (XPS), one
# picture per page - cut between rows by Word itself, in the layout Word
# shows (CopyAsPicture fits an auto-width table's columns again, leaves out
# the table style's paragraph spacing and clips a table wider than its
# frame). What that cannot do (a section with text columns, footnotes in the
# table) still goes the way described above, and 'image' sends every table
# that way. Set EQRENDER_TABLES in the environment to override.
TABLE_METHOD = 'pages'
TBL_MAX_PX = int(PAGE_MM[1] / 25.4 * G4_DPI)     # 222 mm at 300 dpi
TBL_SHRINK = 1.15       # up to this much too tall: one picture, scaled down
TBL_PAD = 6             # white rows at a cut edge (EqRender's crop padding)
TBL_NOTES = []          # review-report lines: tables cut up or scaled


def table_split_rows(root):
    """{top-level table ordinal: (rows, [row, ...])} for the tables with
    vertically merged cells: the rows (1-based) such a table can be split
    before without cutting a merged cell in two. EqRender splits a table
    that is too long for one picture between rows; told these
    (tblsplit.tsv), it keeps a merged cell and its rows in one part."""
    out = {}
    n = [0]

    def walk(parent):
        for ch in parent:
            if ch.tag == W + 'sdt':
                c = ch.find(W + 'sdtContent')
                if c is not None:
                    walk(c)
            elif ch.tag == W + 'tbl':
                n[0] += 1
                rows = ch.findall(W + 'tr')
                safe, merged = [], False
                for i, tr in enumerate(rows):
                    cont = False
                    for tc in tr.findall(W + 'tc'):
                        vm = tc.find(W + 'tcPr/' + W + 'vMerge')
                        if vm is not None and vm.get(W + 'val') != 'restart':
                            cont = True
                            break
                    merged = merged or cont
                    if i and not cont:
                        safe.append(i + 1)
                if merged:
                    out[n[0]] = (len(rows), safe)
    body = root.find(W + 'body')
    if body is not None:
        walk(body)
    return out


def _row_ink(g, cut=128, skip_vertical=0):
    """Number of dark pixels in each pixel row of gray image `g`.
    skip_vertical=N leaves out the pixels of vertical dark runs longer
    than N px - a table's vertical borders - so that a row holding nothing
    else counts 0 however many columns the table has there."""
    from PIL import ImageChops
    w, h = g.size
    bw = g.point(lambda v: 1 if v < cut else 0)
    if skip_vertical:
        # opening with a vertical segment of N+1 px: erode (a pixel stays
        # when the N below it are dark too), then dilate back down.
        # Doubling the reach each step needs ~2*log2(N) passes; offset()
        # wraps around, which the white padding rows make harmless.
        run, reach = bw, 1
        while reach <= skip_vertical:
            d = min(reach, skip_vertical + 1 - reach)
            run = ImageChops.darker(run, ImageChops.offset(run, 0, -d))
            reach += d
        reach = 1
        while reach <= skip_vertical:
            d = min(reach, skip_vertical + 1 - reach)
            run = ImageChops.lighter(run, ImageChops.offset(run, 0, d))
            reach += d
        bw = ImageChops.subtract(bw, run)
    data = bw.tobytes()
    return [data.count(b'\x01', y * w, (y + 1) * w) for y in range(h)]


def join_table_parts(paths):
    """One gray image of a table from the part pictures EqRender wrote (it
    splits a very long table between rows and copies each part on its own).
    Every part is cut down to its ink rows and the parts are stacked; where
    the upper part ends with a border line and the lower one starts with
    one, the lower line is dropped - both are the border between the same
    two rows."""
    imgs = [Image.open(p).convert('L') for p in paths]
    if len(imgs) == 1:
        return imgs[0]
    strips = []
    prev_line = False
    for g in imgs:
        ink = _row_ink(g)
        ys = [y for y, c in enumerate(ink) if c]
        if not ys:
            continue
        top, bot = ys[0], ys[-1] + 1
        line = 0.9 * max(ink)
        if prev_line:
            k = top
            while k < bot and k - top < 24 and ink[k] >= line:
                k += 1
            if k - top < 24:            # a line, not a dark shaded band
                top = k
        prev_line = ink[bot - 1] >= line
        strips.append(g.crop((0, top, g.size[0], bot)))
    if not strips:
        raise ValueError('empty table picture')
    out = Image.new('L', (max(s.size[0] for s in strips),
                          sum(s.size[1] for s in strips) + 2 * TBL_PAD), 255)
    y = TBL_PAD
    for s in strips:
        out.paste(s, (0, y))
        y += s.size[1]
    return out


def split_table_image(g, limit=None):
    """Pictures of table image `g` (gray, 300 dpi), top to bottom, none
    taller than `limit` px (the 222 mm page box).

    Up to 15% too tall - a table that fills one Word page - `g` stays one
    picture and is scaled down, as it always was. A longer table is cut
    into pieces of about equal height:
      - at a row border: a thin horizontal line with clear rows right above
        and below it (text of a vertically merged cell running across the
        line would show there). A full-width border is taken before one
        that stops at a merged cell. The border goes into both pieces, so
        each looks closed.
      - with no such border in reach (one row taller than the page box, or
        a table without horizontal lines): through a band of rows that hold
        no ink but the vertical borders - between two rows or two text
        lines.
      - failing that too, at the height limit."""
    limit = limit or TBL_MAX_PX
    w, h = g.size
    if h <= limit:
        return [g]
    if h <= limit * TBL_SHRINK:
        s = limit / float(h)
        return [g.resize((max(1, int(w * s)), limit), Image.LANCZOS)]
    ink = _row_ink(g)
    ys = [y for y, c in enumerate(ink) if c]
    first, last = (ys[0], ys[-1]) if ys else (0, h - 1)
    peak = max(ink) or 1
    # a clear row: no ink but the vertical borders (runs over 5 mm - no
    # glyph is that tall). Counting them out, not comparing against the
    # emptiest row: rows have as many vertical borders as they have cells.
    blank = [c <= 2 for c in _row_ink(g, skip_vertical=60)]
    cands = []              # (class, end of the upper piece, start of the lower)
    y = first
    while y <= last:
        if ink[y] >= 0.5 * peak:
            e = y
            while e <= last and ink[e] >= 0.5 * peak:
                e += 1
            if (e - y <= 24 and y - 2 >= first and e + 1 <= last
                    and (blank[y - 2] or blank[y - 1])
                    and (blank[e] or blank[e + 1])):
                cands.append((0 if max(ink[y:e]) >= 0.9 * peak else 1, e, y))
            y = e
        elif blank[y]:
            e = y
            while e <= last and blank[e]:
                e += 1
            if e - y >= 3:
                cands.append((2, (y + e) // 2, (y + e) // 2))
            y = e
        else:
            y += 1
    room = limit - 2 * TBL_PAD
    cuts = []
    top = 0
    while h - top > limit - TBL_PAD:
        n = -(-(h - top) // room)               # pieces still to make
        ideal = top + (h - top) / float(n)
        lo, hi = top + limit // 4, top + room
        best = None
        for cls, e, s in cands:
            if lo <= e <= hi and s > top:
                key = (cls, abs(e - ideal))
                if best is None or key < best[0]:
                    best = (key, e, s)
        if best is None:
            e = s = int(min(hi, ideal))
        else:
            e, s = best[1], best[2]
        cuts.append((e, s))
        top = s
    pieces = []
    top = 0
    for e, s in cuts + [(h, h)]:
        box = g.crop((0, top, w, e))
        pt, pb = (TBL_PAD if top else 0), (TBL_PAD if e < h else 0)
        if pt or pb:
            canvas = Image.new('L', (w, box.size[1] + pt + pb), 255)
            canvas.paste(box, (0, pt))
            box = canvas
        pieces.append(box)
        top = s
    return pieces


def image_report_lines(report):
    """Review-report lines for one IMG_REPORT: a count line, then every
    image that had to be converted (repeats of one image listed once)."""
    fixed = list(dict.fromkeys(report['fixed']))
    ok = len(set(report['ok']))
    if not fixed:
        return []
    return (['그림 %d개를 1비트 G4 300dpi TIFF로 바꿈 (이미 규격에 맞는 그림 %d개는 '
             '그대로 둠)' % (len(fixed), ok)] + fixed)


def media_to_tiff(data, out_tif, label=''):
    """Stage image bytes as a TIFF at out_tif for the flat TerConv path (the
    TE save path embeds TIFF verbatim but must ImageGear-decode PNG/JPEG,
    which fails on palette/odd PNGs). IMAGE_CONVERT on: a 1-bit 300dpi
    Group-4 TIFF; off: an uncompressed TIFF in the source's own mode.
    Returns True on success."""
    if IMAGE_CONVERT:
        try:
            tif = normalize_g4(data, label=label, report=FLAT_IMG_REPORT)
            with open(out_tif, 'wb') as fh:
                fh.write(tif)
            return True
        except Exception:
            return False
    try:
        im = open_media(data)
    except Exception:
        return False
    # normalize modes ImageGear's TIFF reader handles cleanly
    if im.mode in ('1',):
        pass                          # keep 1-bit (patent line drawings)
    elif im.mode in ('L', 'RGB'):
        pass
    else:
        im = im.convert('RGB')        # P, RGBA, LA, CMYK, I;16, ...
    dpi = im.info.get('dpi')
    try:
        if dpi:
            im.save(out_tif, 'TIFF', compression='raw', dpi=dpi)
        else:
            im.save(out_tif, 'TIFF', compression='raw')
        return True
    except Exception:
        return False


DOCCMP = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                      'DocCmp.exe')
EQRENDER = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                        'EqRender.exe')


WARNINGS = []             # conversion-level problems for the review report
REVIEW_ISSUES = []        # why .rtf / .compare.docx were not produced
REVIEW_NOTES = []         # .compare.docx made, but part of it needs a look


def _decode_output(b):
    """Child-process output -> str. DocCmp's .NET console writes UTF-8 or
    CP949 depending on the parent console's code page, so decoding with the
    locale codec alone raises on Korean paths."""
    if not b:
        return ''
    for enc in ('utf-8', 'cp949'):
        try:
            return b.decode(enc)
        except UnicodeDecodeError:
            pass
    return b.decode('utf-8', errors='replace')


def _clock(sec):
    return '%d분 %02d초' % divmod(int(sec), 60)


class Stage:
    """`with Stage('NKEditor에서 .hlt 저장'):` - prints the step and keeps
    its elapsed time ticking on one line until the block ends, so a long
    NKEditor/Word step does not look like a hang."""

    def __init__(self, label):
        self.label = label

    def __enter__(self):
        import threading
        self.t0 = time.time()
        self.stop = threading.Event()

        def tick():
            while not self.stop.wait(2):
                sys.stdout.write('\r  %s 중... (%s 경과)   '
                                 % (self.label, _clock(time.time() - self.t0)))
                sys.stdout.flush()
        sys.stdout.write('  %s 중...' % self.label)
        sys.stdout.flush()
        self.th = threading.Thread(target=tick, daemon=True)
        self.th.start()
        return self

    def __exit__(self, *exc):
        self.stop.set()
        self.th.join()
        sys.stdout.write('\r  %s %s (%s)%s\n'
                         % (self.label, '실패' if exc[0] else '끝',
                            _clock(time.time() - self.t0), ' ' * 20))
        sys.stdout.flush()
        return False


def run_with_progress(cmd, limit, imgdir, n_math, n_tbl, env=None):
    """subprocess.run(cmd, capture_output, text, timeout=limit), but showing
    one live status line meanwhile: EqRender prints nothing until it ends,
    and a long spec (788 equations) looked hung for minutes. The
    counts are the eqNNNN/tblNNNN files written so far."""
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE,
                            stderr=subprocess.PIPE, text=True,
                            errors='replace', env=env)
    t0 = time.time()
    shown = False
    while True:
        try:
            out, err = proc.communicate(timeout=2)
            break
        except subprocess.TimeoutExpired:
            if time.time() - t0 > limit:
                proc.kill()
                proc.communicate()
                if shown:
                    print(flush=True)
                raise
            try:
                names = os.listdir(imgdir)
            except OSError:
                names = []
            ne = sum(1 for n in names if n.startswith('eq')
                     and n.endswith('.tif'))
            # tblNNNN.tif only: a long table also writes tblNNNN_02.tif...
            nt = sum(1 for n in names if re.match(r'tbl\d{4}\.tif$', n))
            parts = []
            if n_math:
                parts.append('수식 %d/%d' % (min(ne, n_math), n_math))
            if n_tbl:
                parts.append('표 %d/%d' % (min(nt, n_tbl), n_tbl))
            sys.stdout.write('\r  그림 변환 중: %s  (%s 경과)   '
                             % (', '.join(parts), _clock(time.time() - t0)))
            sys.stdout.flush()
            shown = True
    if shown:
        sys.stdout.write('\r  그림 변환 끝: %s 걸림%s\n'
                         % (_clock(time.time() - t0), ' ' * 30))
        sys.stdout.flush()
    return subprocess.CompletedProcess(cmd, proc.returncode, out, err)


_WORD_COPIES = {}


def word_copy(src):
    """A copy of `src` under a fresh random name, for Word to open
    (EqRender, DocCmp). Once Word crashes or is killed while a file is
    open, it remembers the path and the next time asks, in a dialog that
    DisplayAlerts does not suppress, whether to open it or recover data -
    in our hidden Word nobody sees it, and every render/compare of that
    file then fails or hangs (seen 2026-12-15 on SP26931-PCT2.docx). A
    new name per run is never on that list. Falls back to `src` when the
    copy cannot be made."""
    key = os.path.abspath(src)
    hit = _WORD_COPIES.get(key)
    if hit and os.path.exists(hit):
        return hit
    import shutil
    try:
        d = tempfile.mkdtemp(prefix='d2h_wd')
        TEMP_DIRS.append(d)
        cp = os.path.join(d, 'd2h%s.docx' % os.urandom(3).hex())
        shutil.copyfile(src, cp)
    except OSError:
        return src
    _WORD_COPIES[key] = cp
    return cp


def render_objects(src, imgdir, tables=True):
    """Render the docx's OMML equations AND top-level tables to trimmed
    300dpi G4 TIFFs via EqRender.exe + Word COM (Range.CopyAsPicture ->
    EMF -> rasterize -> crop).

    Returns (eqs, tbls): eqs = {omath_ordinal: (tif, w_mm, h_mm)} keyed by
    the 1-based position in main_story_omaths() / Word's doc.OMaths,
    tbls = {top_level_ordinal: [(tif, w_mm, h_mm), ...]} - one picture per
    table, or several, top to bottom, for a table taller than the 222 mm
    page box (split_table_image). Both empty when the
    doc has neither equations nor tables. A missing ordinal (tracked
    deletion, render failure) degrades just that equation to linear text.

    If Word enumerates a different number of equations than the XML walk
    finds, ordinals can't be trusted to line up, so no equation image is
    used at all — a wrong equation in a patent spec is worse than linear
    text.

    Rendering can fail transiently — Word COM refuses automation while the
    user's own WINWORD shows a modal dialog, or a stale instance is still
    shutting down — so retry a few times before degrading to linear text
    (equations) / flattened cells (tables).

    tables=False: the caller emits tables natively (의견서) - only equations
    are wanted, and a doc without equations skips Word entirely."""
    empty = ({}, {})
    try:
        with zipfile.ZipFile(src) as zf:
            xml = zf.read('word/document.xml')
        root = ET.fromstring(xml)
        n_math = len(main_story_omaths(root))
        # equations in a table that becomes a picture come with the table
        n_intbl = sum(len(main_story_omaths(t)) for t in
                      top_level_tables(root)) if tables else 0
        n_tbl = (xml.count(b'<w:tbl>') + xml.count(b'<w:tbl ')) if tables else 0
        if n_math == 0 and n_tbl == 0:
            return empty
        hints = table_split_rows(root) if n_tbl else {}
        if hints:
            # where EqRender may split a table too long for one picture
            with open(os.path.join(imgdir, 'tblsplit.tsv'), 'w') as f:
                for k in sorted(hints):
                    f.write('%d\t%d\t%s\n' % (k, hints[k][0], ','.join(
                        str(r) for r in hints[k][1])))
        if not os.path.exists(EQRENDER):
            if n_math:
                WARNINGS.append('EqRender.exe 없음 — 수식이 선형 텍스트로 변환됨')
            if n_tbl:
                WARNINGS.append('EqRender.exe 없음 — 표가 텍스트 나열로 변환됨')
            return empty

        def read_map(name, prefix):
            out = {}
            path = os.path.join(imgdir, name)
            if os.path.exists(path):
                with open(path) as f:
                    for line in f:
                        idx, w, h = line.rstrip('\n').split('\t')
                        out[int(idx)] = (
                            os.path.join(imgdir,
                                         '%s%04d.tif' % (prefix, int(idx))),
                            float(w), float(h))
            return out

        tpaged = set()          # tables EqRender had Word break into pages
        tscale = {}             # their scale (1 = as large as in Word)

        def read_tblmap():
            """{ordinal: [part tif, ...]} from EqRender's tblmap.tsv
            ("ordinal, part, w_mm, h_mm": a very long table comes in
            several parts, tblNNNN.tif, tblNNNN_02.tif, ...). With two
            more columns, "page" and the table's scale, the parts are the
            pages Word broke the table into (EQRENDER_TABLES=pages): each
            is a picture as it is (tpaged, tscale)."""
            out = {}
            tpaged.clear()
            tscale.clear()
            path = os.path.join(imgdir, 'tblmap.tsv')
            if os.path.exists(path):
                with open(path) as f:
                    for line in f:
                        cols = line.rstrip('\n').split('\t')
                        if len(cols) == 3:
                            # an EqRender.exe from before the long-table
                            # change: "ordinal, w_mm, h_mm", one picture
                            cols.insert(1, '1')
                        if len(cols) < 4:
                            continue
                        idx, part = int(cols[0]), int(cols[1])
                        if len(cols) > 4 and cols[4] == 'page':
                            tpaged.add(idx)
                            try:
                                tscale[idx] = float(cols[5])
                            except (IndexError, ValueError):
                                pass
                        out.setdefault(idx, []).append((part, os.path.join(
                            imgdir, 'tbl%04d.tif' % idx if part == 1 else
                            'tbl%04d_%02d.tif' % (idx, part))))
            return {k: [p for _n, p in sorted(v)] for k, v in out.items()}

        last_err = ''
        eqs, tbls, e_expect, t_expect = {}, {}, None, None
        e_intbl = 0
        tcut = []               # (ordinal, mm): a row Word could not draw whole
        # Word renders ~1 object per 5-10 s on a long spec (e.g. 148
        # equations + 25 tables); a flat 600 s cut it off mid-way, and every
        # retry left another hidden WINWORD behind
        limit = max(600, 15 * (n_math + n_tbl) + 120)
        what = ', '.join(s for s in (
            '수식 %d개%s' % (n_math - n_intbl, ' (표 안의 %d개는 표와 함께)'
                             % n_intbl if n_intbl else '')
            if n_math else '',
            '표 %d개' % n_tbl if n_tbl else '') if s)
        print('Word로 %s를 그림으로 변환합니다 (개수가 많으면 몇 분 걸림)' % what,
              flush=True)
        # how EqRender makes a table's pictures (TABLE_METHOD); an
        # EQRENDER_TABLES already in the environment wins
        env = dict(os.environ)
        env.setdefault('EQRENDER_TABLES', TABLE_METHOD)
        if not tables:
            env['EQRENDER_SKIP_TBL'] = '1'
        for attempt in range(4):
            try:
                r = run_with_progress([EQRENDER, word_copy(src), imgdir],
                                      limit,
                                      imgdir, n_math - n_intbl, n_tbl,
                                      env=env)
                last_err = (r.stderr or r.stdout or '').strip()[-300:]
                eqs = read_map('eqmap.tsv', 'eq')
                tbls = read_tblmap()
                tcut = re.findall(r'^TBLCUT (\d+) ([\d.]+)', r.stdout or '',
                                  re.M)
                # expected counts come from EqRender's summary lines (it
                # alone knows deletion/nesting skips)
                e_total = e_expect = t_expect = None
                m = re.search(r'EQSUMMARY total=(\d+) skipped=(\d+) '
                              r'rendered=(\d+)', r.stdout or '')
                if m:
                    e_total = int(m.group(1))
                    e_expect = e_total - int(m.group(2))
                m = re.search(r'EQINTABLES pictured=(\d+)', r.stdout or '')
                e_intbl = int(m.group(1)) if m else 0
                m = re.search(r'TBLSUMMARY toplevel=(\d+) skipped=(\d+) '
                              r'rendered=(\d+)', r.stdout or '')
                if m:
                    t_expect = int(m.group(1)) - int(m.group(2))
                if not tables:
                    tbls, t_expect = {}, None
                if e_total is not None and e_total != n_math:
                    # deterministic mismatch — retrying won't help
                    WARNINGS.append(
                        '수식 개수 불일치(Word %d개, XML %d개) — 위치를 '
                        '보장할 수 없어 모든 수식을 선형 텍스트로 변환함'
                        % (e_total, n_math))
                    eqs = {}
                    e_expect = 0
                    if t_expect is None or len(tbls) == t_expect:
                        break
                if r.returncode == 0 and e_expect is not None \
                        and len(eqs) == e_expect \
                        and (t_expect is None or len(tbls) == t_expect):
                    break
                last_err = ('partial eq %d/%s tbl %d/%s'
                            % (len(eqs), e_expect, len(tbls), t_expect))
            except subprocess.TimeoutExpired:
                # slowness is not transient: another run would only time out
                # again (and orphan another Word)
                last_err = 'timeout %ds' % limit
                print('WARNING: object render incomplete (%s)' % last_err,
                      file=sys.stderr)
                break
            # transient Word COM contention — let a busy/modal WINWORD settle
            time.sleep(3 + attempt * 3)
        else:
            print('WARNING: object render incomplete (%s)' % last_err,
                  file=sys.stderr)
        if eqs:
            print('equations: rendered %d/%d to TIFF%s' % (
                len(eqs), n_math if e_expect is None else e_expect,
                ' (표 그림 안의 %d개는 따로 만들지 않음)' % e_intbl
                if e_intbl else ''))
        shaded = cut_up = 0
        for k, parts in list(tbls.items()):
            # EqRender leaves tables in gray and as tall as they are: cut a
            # long one into page-box pictures, then make each 1-bit 300dpi
            # G4 here with cell shading as a dot screen (cut 200 =
            # EqRender's own threshold for text on white)
            try:
                if k in tpaged:
                    # the pages Word broke the table into: pictures as they
                    # are (EqRender kept them inside the page box; should
                    # one be over it, the whole table is scaled down)
                    pieces = [Image.open(p).convert('L') for p in parts]
                    over = max(max(pc.size[0] / (PAGE_MM[0] / 25.4 * G4_DPI + 1),
                                   pc.size[1] / float(TBL_MAX_PX + 1))
                               for pc in pieces)
                    if over > 1:
                        pieces = [pc.resize((max(1, int(pc.size[0] / over)),
                                             max(1, int(pc.size[1] / over))),
                                            Image.LANCZOS) for pc in pieces]
                        tscale[k] = tscale.get(k, 1.0) / over
                    if any(_has_shading(pc) for pc in pieces):
                        shaded += 1
                    tall = None
                else:
                    g = join_table_parts(parts)
                    if _has_shading(g):
                        shaded += 1
                    tall = g.size[1] / float(G4_DPI) * 25.4
                    pieces = split_table_image(g)
                pics = []
                for n, pc in enumerate(pieces):
                    tif = os.path.join(imgdir, 'tblpic%04d_%02d.tif'
                                       % (k, n + 1))
                    to_bilevel(pc, 200).save(tif, 'TIFF', compression='group4',
                                             dpi=(G4_DPI, G4_DPI))
                    pics.append((tif, pc.size[0] / float(G4_DPI) * 25.4,
                                 pc.size[1] / float(G4_DPI) * 25.4))
                tbls[k] = pics
                if tall is None:
                    s = tscale.get(k, 1.0)
                    if len(pics) > 1:
                        cut_up += 1
                        TBL_NOTES.append(
                            '표(문서의 %d번째): 한 장(%dmm)보다 길어 그림 %d장으로 '
                            '나누어 넣음 (%s)' % (k, PAGE_MM[1], len(pics), ', '.join(
                                '%dmm' % round(p[2]) for p in pics)))
                    elif s < 0.995:
                        # one picture, drawn smaller: for its height (the
                        # 15% rule) or for its width, whichever asked for
                        # the smaller scale
                        w0, h0 = pics[0][1] / s, pics[0][2] / s
                        if PAGE_MM[1] / h0 < PAGE_MM[0] / w0 - 0.005:
                            TBL_NOTES.append(
                                '표(문서의 %d번째): 세로 %dmm라 한 장(%dmm)에 맞게 '
                                '%d%%로 줄여 넣음' % (k, round(h0), PAGE_MM[1],
                                                  round(100 * s)))
                        elif s < 0.97:
                            TBL_NOTES.append(
                                '표(문서의 %d번째): 가로 %dmm라 %d%%로 줄여 넣음'
                                % (k, round(w0), round(100 * s)))
                elif len(pics) > 1:
                    cut_up += 1
                    TBL_NOTES.append(
                        '표(문서의 %d번째): 세로 %dmm라 그림 %d장으로 나누어 넣음 '
                        '(%s)' % (k, round(tall), len(pics), ', '.join(
                            '%dmm' % round(p[2]) for p in pics)))
                elif tall > PAGE_MM[1] + 0.5:
                    TBL_NOTES.append(
                        '표(문서의 %d번째): 세로 %dmm라 한 장(%dmm)에 맞게 %d%%로 '
                        '줄여 넣음' % (k, round(tall), PAGE_MM[1],
                                    round(100 * PAGE_MM[1] / tall)))
            except Exception as e:
                WARNINGS.append('표 %d 흑백 변환 실패 (%s) - 표가 텍스트 '
                                '나열로 변환됨' % (k, type(e).__name__))
                del tbls[k]
        for k, mm in tcut:
            if int(k) in tbls:
                WARNINGS.append(
                    '표(문서의 %s번째): 한 행의 세로가 Word가 한 번에 그릴 수 있는 '
                    '한도(약 %dmm)를 넘음 - 그 행의 뒷부분이 빠졌을 수 있으니 원본과 '
                    '대조 필요' % (k, round(float(mm))))
        if tbls:
            print('tables: rendered %d to TIFF%s%s' % (
                len(tbls), ' (음영 있는 표 %d개는 점무늬로)' % shaded
                if shaded else '',
                ' (긴 표 %d개는 여러 장으로 나눔)' % cut_up if cut_up else ''))
            for note in TBL_NOTES:
                print('  ' + note)
        if n_math and (e_expect is None or len(eqs) < e_expect):
            WARNINGS.append('수식 렌더링 실패(%s) — %d개 수식이 선형 텍스트로 '
                            '변환됨. Word의 대화상자/팝업을 모두 닫고 다시 '
                            '변환하세요.'
                            % (last_err, (n_math if e_expect is None else e_expect)
                               - len(eqs)))
        if t_expect and len(tbls) < t_expect:
            WARNINGS.append('표 렌더링 실패(%s) — %d개 표가 텍스트 나열로 '
                            '변환됨' % (last_err, t_expect - len(tbls)))
        return eqs, tbls
    except Exception as e:
        WARNINGS.append('수식/표 렌더링 불가(%r) — 텍스트로 폴백됨' % e)
        print('WARNING: object render unavailable (%r)' % e,
              file=sys.stderr)
        return empty


def parse_docx(path, imgdir, eqs=None, tbls=None, blocks=False):
    """Parse docx; extract media to imgdir (as TIFF). Returns (paras, {mediaTarget: path}).
    eqs: {omath_ordinal: (tif, w_mm, h_mm)} from render_objects — spliced
    into paragraphs where each m:oMath appears.
    tbls: {ordinal: (tif, w_mm, h_mm)} rendered top-level tables — each
    becomes an image-only paragraph at the w:tbl's document position.
    blocks: return iter_blocks() output (tables kept as tables) instead."""
    imgfiles = {}
    tstate = [0]                          # top-level w:tbl ordinal counter
    with zipfile.ZipFile(path) as zf:
        styles = load_styles(zf)
        try:
            # where display equations stand unless one says otherwise
            dj = ET.fromstring(zf.read('word/settings.xml')).find(
                './/' + M + 'mathPr/' + M + 'defJc')
            if dj is not None and dj.get(M + 'val'):
                styles['\x00mjc'] = (dj.get(M + 'val'), None)
        except (KeyError, ET.ParseError):
            pass
        rels = load_rels(zf)
        NUMBERING.clear()
        NUMBERING.update(load_numbering(zf, styles))
        os.makedirs(imgdir, exist_ok=True)
        for name in zf.namelist():
            if name.startswith('word/media/'):
                base = os.path.basename(name)
                data = zf.read(name)
                # stage as TIFF so the HIF embed path works for every format
                # (append .tif to the full basename to keep names unique)
                tif = os.path.join(imgdir, base + '.tif')
                if HAVE_PIL and media_to_tiff(data, tif, base):
                    imgfiles[name] = tif
                else:
                    tgt = os.path.join(imgdir, base)
                    with open(tgt, 'wb') as f:
                        f.write(data)
                    imgfiles[name] = tgt
        root = ET.fromstring(zf.read('word/document.xml'))
    body = root.find(W + 'body')
    eqstate = None
    if eqs:
        eq_ord = {id(om): i + 1
                  for i, om in enumerate(main_story_omaths(body))}
        eqstate = (eq_ord, eqs)
    if blocks:
        return list(iter_blocks(body, styles, rels, imgfiles, eqstate)), imgfiles
    paras = list(iter_paragraphs(body, styles, rels, imgfiles, eqstate,
                                 tbls=tbls, tstate=tstate))
    return paras, imgfiles


# Patent specification skeleton: carries the KIPO element tree (요약서/명세서/
# 특허청구범위/도면 + subsections) so the output is a real structured 특허명세서
# rather than a flat doc. Built by NKEditor's own form engine.
SKEL_PATENT = os.path.join(NK_DIR, 'Epasl', 'FRM', 'Patentd.frm')


def _is_patent_doc(paras):
    return any(canon_xml_section(''.join(r[0] for r in runs).strip())
               for runs, _i, _pp in paras)


# --- document kind ---------------------------------------------------------
# NKEditor builds a different KIPO document from each XML root (verified by
# importing and saving one of each):
#   <KIPO><PatentCAFDOC>        -> 국내 특허 명세서
#   <application-body lang=ko>  -> 국문 PCT 국제출원 명세서 (【청구의 범위】,
#                                  【기술적 해결방법】 - the element set of the
#                                  filed WO0 .hlt files; header kind 03)
#   <KIPO><OpinionDOC>          -> 의견서 (【의견내용】, header kind 07)
# PCTPatentCAFDOC / PCTPatentDOC do NOT give the PCT form (the first builds a
# domestic spec, the second is pasted in as raw text). 보정서 .hlt files are
# made from the .fin, not from a docx, so an amendment docx is only detected
# (so its 【청구항 N】 lines can't pass it off as a spec) and goes flat.
KIND_LABEL = {'spec': '국내 특허 명세서', 'pct': '국문 PCT 명세서',
              'pct_en': '영문 PCT 명세서',
              'opinion': '의견서', 'amend': '보정서', 'flat': '일반 문서'}
# headings only the PCT international-application form uses
# (산업상 이용가능성 is a domestic item too - an import shows it - so it is
# no cue)
PCT_ONLY_HEADS = ('청구의범위', '기술적해결방법', '발명의실시를위한형태',
                  '발명의실시를위한최선의형태')
AMEND_HEADS = ('보정대상항목', '보정방법', '보정내용')
# case tokens in the path. Only KIPO filings become .hlt - the PCT
# international application (SP00001-WO0, ...-WO_SP.., SP00003-PCT) and the
# domestic application (P0000001-KR0) - so other country codes are not looked
# at. PCT/WO wins over KR: a PCT draft's filename may say "...-KR0 (SP00003-PCT)".
PCT_TOKEN = re.compile(r'(?<![A-Za-z])(?:WO|PCT)\d*(?![A-Za-z])')
KR_TOKEN = re.compile(r'(?<![A-Za-z])KR\d*(?![A-Za-z])')


def docx_lines(src):
    """Plain text of every w:p (body, cells, text boxes) — cheap, for kind
    detection before the full parse. Tracked deletions are w:delText, so
    they don't show up."""
    with zipfile.ZipFile(src) as zf:
        root = ET.fromstring(zf.read('word/document.xml'))
    return [''.join(t.text or '' for t in p.iter(W + 't'))
            for p in root.iter(W + 'p')]


def detect_kind(src, lines):
    """-> (kind, reason). kind in KIND_LABEL."""
    opinion = amend = None
    heads, pct_heads, en_heads = set(), [], []
    for line in lines:
        s = line.strip()
        for m in re.finditer(r'【\s*([^【】]+?)\s*】', s):
            inner = _norm_tag(m.group(1))
            en_sec = canon_xml_section(m.group(0), en=True)
            if en_sec and en_sec[0] not in ('claim', 'figure') \
                    and m.group(0) not in en_heads:
                en_heads.append(m.group(0))
            if inner == '의견내용':
                opinion = opinion or m.group(0)
            elif inner in AMEND_HEADS and s.startswith(m.group(0)):
                amend = amend or m.group(0)
            if inner in PCT_ONLY_HEADS:
                heads.add(inner)
                if m.group(0) not in pct_heads:
                    pct_heads.append(m.group(0))
            elif canon_xml_section(m.group(0)) is not None:
                heads.add(inner)
    if opinion:
        return 'opinion', opinion
    if amend:
        return 'amend', amend
    # a KR 의견서 may quote 【청구항 N】 lines, and a 보정서 is often a bare
    # claim set — either would pass for a spec by its headings
    base = os.path.basename(src)
    if '의견서' in base:
        return 'opinion', '파일명의 "의견서"'
    if '보정서' in base:
        return 'amend', '파일명의 "보정서"'
    # English ST.36 headings (【Technical Field】, 【CLAIMS】, ...): only the
    # English PCT form uses them, whatever the case folder says
    if len(en_heads) >= 3 and len(en_heads) > len(heads):
        return 'pct_en', ', '.join(en_heads[:3])
    if heads:
        # case token first: a KR0 working draft can carry PCT headings
        # (a KR0 "Processing" docx) yet was filed as a domestic spec
        path = os.path.abspath(src)
        tok = PCT_TOKEN.search(path)
        if tok:
            return 'pct', '경로의 사건 토큰 %s' % tok.group(0)
        tok = KR_TOKEN.search(path)
        if tok:
            return 'spec', '경로의 사건 토큰 %s' % tok.group(0)
        if pct_heads:
            return 'pct', ', '.join(pct_heads[:3])
        return 'spec', '특허 섹션 제목'
    return 'flat', '특허 섹션 제목 없음'


def convert_structured(src, dst, paras, imgfiles, kind='spec'):
    """docx -> KIPO xml for `kind` (spec: PatentCAFDOC, pct: application-body,
    opinion: OpinionDOC; `paras` is parse_docx(blocks=True) output for
    opinion) -> NKEditor builds the structured doc -> drives Save-As to a
    real .hlt at `dst`. Returns True on success."""
    import nkwin
    # NKEditor 6.x crashes (heap corruption 0xc0000374) on Save-As when the
    # opened xml has a long Korean name (a WO0 draft); the save-as
    # filename follows the xml stem, so keep both short and move the .hlt to
    # `dst` afterwards
    stem = 'd2h' + os.urandom(3).hex()
    scratch = tempfile.mkdtemp(prefix='d2h_xml')
    TEMP_DIRS.append(scratch)
    del SCRIPT_FIXED[:]
    del CENTER_PARAS[:]
    if kind == 'opinion':
        xmlpath = build_opinion_xml(src, paras, scratch, imgfiles,
                                    xml_name=stem + '.xml')
    else:
        xmlpath = build_patent_xml(src, paras, scratch, imgfiles,
                                   xml_name=stem + '.xml', kind=kind)
    if not xmlpath:
        return False
    if SCRIPT_FIXED:
        seen = []
        for s in SCRIPT_FIXED:
            if s not in seen:
                seen.append(s)
        WARNINGS.append('첨자 %d곳의 굵게/기울임/밑줄을 뺐음 (제출파일 변환 '
                        'E-001: 첨자와 같이 못 씀): %s'
                        % (len(SCRIPT_FIXED), ', '.join(seen[:8])))
    print('structured: emitted %s ->' % {
        'spec': 'PatentCAFDOC', 'pct': 'application-body',
        'pct_en': 'application-body (en)',
        'opinion': 'OpinionDOC'}[kind], xmlpath)
    with Stage('NKEditor에서 .hlt 저장'):
        saved = nkwin.nk_import_and_save_hlt(
            xmlpath, stem, out_dir=os.path.dirname(os.path.abspath(dst)))
    if not saved or not os.path.exists(saved):
        print('ERROR: NKEditor save-as did not produce a .hlt', file=sys.stderr)
        return False
    if os.path.abspath(saved) != os.path.abspath(dst):
        import shutil
        shutil.move(saved, dst)   # move — don't litter the dialog's folder
    if kind in PCT_KIND_TARGET:
        set_pct_intl_kind(dst, kind)
    if CENTER_PARAS:
        # the XML could not say "centered" (see center_hlt_paragraphs)
        total = len(CENTER_PARAS)
        try:
            done, missed = center_hlt_paragraphs(dst, CENTER_PARAS)
            print('center: 가운데 정렬 문단 %d개를 .hlt에 반영' % done)
            if missed:
                WARNINGS.append(
                    '가운데 정렬 문단 %d개 중 %d개는 .hlt에서 해당 문단을 확인하지 '
                    '못해 양쪽 정렬로 남음' % (total, missed))
        except Exception as e:
            WARNINGS.append(
                '가운데 정렬을 .hlt에 반영하지 못함 (%s) - 가운데 정렬이던 문단 '
                '%d개가 양쪽 정렬로 들어감'
                % (e if isinstance(e, ValueError) else repr(e), total))
    print('structured hlt ->', dst)
    return True


# .hlt header byte 0x20 is the document kind. NKEditor builds an imported
# application-body as kind 03 (PctPat.frm, PCT번역문 제출서 = 국내진입), whose
# 제출파일 변환 fails with E-259 "특허법 시행규칙에 따라 작성되지 않았습니다".
# A PCT명세서(국제출원) 한글서식 document (PctPatHD.frm, saved from a new doc)
# is kind 0x48 with an otherwise identical header; the same import with only
# this byte set to 0x48 passes 제출파일 변환 (verified on a Korean PCT draft, 2026-10-28).
HLT_KIND_OFFSET = 0x20
HLT_KIND_PCT_NATIONAL = 0x03
HLT_KIND_PCT_INTL_KO = 0x48
# PCT명세서(국제출원) 영문서식: filed English PCT .hlt files are 0x49
HLT_KIND_PCT_INTL_EN = 0x49
PCT_KIND_TARGET = {
    'pct': (HLT_KIND_PCT_INTL_KO, 'PCT명세서(국제출원) 한글서식'),
    'pct_en': (HLT_KIND_PCT_INTL_EN, 'PCT명세서(국제출원) 영문서식'),
}


def set_pct_intl_kind(path, kind='pct'):
    target, label = PCT_KIND_TARGET[kind]
    with open(path, 'r+b') as f:
        head = f.read(HLT_KIND_OFFSET + 1)
        if not head.startswith(b'HAN Lite Document'):
            WARNINGS.append('PCT 문서 종류 설정 실패 - .hlt 머리가 아님')
            return
        k = head[HLT_KIND_OFFSET]
        if k == target:
            return
        if k != HLT_KIND_PCT_NATIONAL:
            # unknown kind: leave it, but say so - 제출파일 변환 may reject it
            WARNINGS.append('PCT 문서 종류값이 예상(03)과 다름(%02x) - %s(%02x)'
                            '으로 바꾸지 않음' % (k, label, target))
            return
        f.seek(HLT_KIND_OFFSET)
        f.write(bytes([target]))
    print('pct: document type 03 -> %02x (%s)' % (target, label))


# .hlt header byte 0x17 says whether the body (from 0x108) is compressed
# (01: raw deflate, 4 KB window, + CRC32 + length trailer) or stored (00). NKEditor writes either, depending on its
# own 압축 저장 option ([SAVE] COMPRESS in C:\KipoNet\NKEditor\NKEditer.ini),
# so the same docx gave a 0.5 MB .hlt on one PC and 7 MB on another, with
# identical content (only this byte, the deflate and per-run heap
# addresses differed; verified on a Korean PCT spec, 2026-11-05).
HLT_COMPRESS_OFFSET = 0x17
HLT_BODY_OFFSET = 0x108


def compress_hlt(path):
    """Deflate a stored .hlt body in place (byte 0x17 00 -> 01), so the
    output size no longer depends on the PC's NKEditor save option. The
    result is checked by inflating it back before it replaces the file;
    anything unexpected leaves the file as NKEditor wrote it."""
    try:
        data = open(path, 'rb').read()
        if (not data.startswith(b'HAN Lite Document')
                or len(data) <= HLT_BODY_OFFSET
                or data[HLT_COMPRESS_OFFSET] != 0):
            return
        body = data[HLT_BODY_OFFSET:]
        packed = _deflate_hlt_body(body)
        if packed is None:
            WARNINGS.append('.hlt 압축 확인 실패 - 압축하지 않은 채로 둠')
            return
        head = bytearray(data[:HLT_BODY_OFFSET])
        head[HLT_COMPRESS_OFFSET] = 1
        tmp = path + '.d2hz'
        with open(tmp, 'wb') as f:
            f.write(bytes(head) + packed)
        replace_retry(tmp, path)
        print('hlt: 본문 압축 (NKEditor 압축 저장이 꺼져 있었음) %.1f MB -> %.1f MB'
              % (len(data) / 1e6, (HLT_BODY_OFFSET + len(packed)) / 1e6))
    except Exception as e:
        WARNINGS.append('.hlt 압축 실패 (%r) - 압축하지 않은 채로 둠' % e)


# --- centered paragraphs ---------------------------------------------------
# A paragraph that is centered in the docx - a table caption, a display
# equation, a table picture - came out as an indented, justified body
# paragraph: neither XML carries the alignment through NKEditor's import.
# The domestic reader does take <p align="center"> (verified 2026-12-11),
# but not for the picture of a 【표 N】 / 【수학식 N】 item, and the
# application-body (PCT) reader writes every body <p> with one fixed
# justified paragraph format, whatever its attributes. The editor itself
# keeps centered paragraphs in every form - the 【DESCRIPTION】 /
# 【발명의 설명】 title lines are centered - so the saved .hlt is corrected
# instead: each line of such a paragraph gets the paragraph format of those
# title lines (centered, no first-line indent, same line spacing).
#
# The .hlt body (from 0x108, deflated when byte 0x17 is 1) is the editor's
# text followed by its format tables:
#   0x2c    element records, 67 bytes each: name[51], u32 name length,
#           u32 index (1, 2, ...), two pointers; one more record ends them
#   text    the lines, each closed by CR LF. 0x15 before it ends a paragraph
#           (a paragraph the editor wrapped is several lines), a line of
#           0x0c alone is a page break, '_' stands for a picture
#   '~`!@#$%^&*()-+|=-TeCfMt' CR LF
#   ...     fonts, pictures
#   0xbf    then 12 bytes per line: u32 paragraph format, 8 more bytes
#   0xbf    u32 count, then 72 bytes per paragraph format: i32 left, right
#           and first-line indent (twips), u32 flags (bit 0 center, bit 1
#           right), ...
#   ...     tabs, styles
#   0xbf    then 8 bytes per line: u32 paragraph number (the <p num>;
#           repeated on every wrapped line), u32 element index (title lines)
# Only the 4-byte paragraph format of the lines concerned is rewritten, in
# place: nothing moves. A body that is not laid out exactly like this is
# left untouched and reported; so is a paragraph whose text is not the one
# the XML had under that number.
CENTER_PARAS = []       # ('p' | 'obj', <p num>, text, pictures) per build
HLT_FMT_MARK = b'~`!@#$%^&*()-+|=-TeCfMt\r\n'


def _hlt_layout(body):
    """-> (lines, line_tbl, fmt_count, fmt_tbl, num_tbl) of an .hlt body:
    its text lines and the offsets of the three tables described above.
    ValueError when the body is not laid out that way."""
    mark = body.find(HLT_FMT_MARK)
    if mark < 0:
        raise ValueError('서식 구분 표지 없음')
    off, elems, first = 0x2c, 0, b''
    while off + 67 <= mark:
        name = body[off:off + 51].split(b'\0', 1)[0]
        ln, idx = struct.unpack_from('<II', body, off + 51)
        if not name or ln != len(name) or idx != elems + 1:
            break
        first = first or name
        elems += 1
        off += 67
    start = off + 67
    raw = body[start:mark]
    if not elems or start >= mark or not raw.endswith(b'\r\n'):
        raise ValueError('요소 기록을 읽지 못함')
    lines = raw[:-2].split(b'\r\n')
    if lines[0].rstrip(b'\x15') != first:
        raise ValueError('본문 첫 줄이 첫 요소 제목이 아님')
    n, end = len(lines), len(body)
    found = []
    q = body.find(b'\xbf', mark + len(HLT_FMT_MARK))
    while q >= 0:
        t = q + 1 + 12 * n
        if t + 5 <= end and body[t] == 0xbf:
            cnt = struct.unpack_from('<I', body, t + 1)[0]
            u = t + 5 + 72 * cnt
            if (1 <= cnt <= 4096 and u < end and body[u] == 0xbf and
                    max(struct.unpack_from('<%dI' % (3 * n), body,
                                           q + 1)[0::3]) < cnt):
                found.append((q + 1, cnt, t + 5))
        q = body.find(b'\xbf', q + 1)
    if len(found) != 1:
        raise ValueError('줄별 문단 서식 표를 %d개 찾음' % len(found))
    line_tbl, cnt, fmt_tbl = found[0]
    nums = []
    q = body.find(b'\xbf', fmt_tbl + 72 * cnt)
    while q >= 0:
        t = q + 1 + 8 * n
        if t < end and body[t] == 0xbf:
            heads = [h for h in struct.unpack_from(
                '<%dI' % (2 * n), body, q + 1)[1::2] if h]
            if heads == list(range(1, elems + 1)):
                nums.append(q + 1)
        q = body.find(b'\xbf', q + 1)
    if len(nums) != 1:
        raise ValueError('줄별 문단 번호 표를 %d개 찾음' % len(nums))
    return lines, line_tbl, cnt, fmt_tbl, nums[0]


def _deflate_hlt_body(body):
    """`body` the way NKEditor stores a compressed one, or None when the
    stream does not inflate back to it. NKEditor's layout: raw deflate with
    a 4 KB window (its own files inflate with wbits 12, nothing smaller) +
    gzip-style trailer (CRC32, uncompressed length; both u32 LE). A 32
    KB-window stream makes NKEditor silently load only the first part of
    the document."""
    c = zlib.compressobj(9, zlib.DEFLATED, -12)
    packed = (c.compress(body) + c.flush() +
              struct.pack('<II', zlib.crc32(body) & 0xFFFFFFFF,
                          len(body) & 0xFFFFFFFF))
    o = zlib.decompressobj(-15)
    if o.decompress(packed) != body or o.unused_data != packed[-8:]:
        return None
    return packed


def center_hlt_paragraphs(path, targets):
    """Center the paragraphs `targets` (CENTER_PARAS) in the saved .hlt.
    Returns (centered, not found); raises ValueError when the file is not
    laid out as expected - it is then untouched."""
    data = open(path, 'rb').read()
    if not data.startswith(b'HAN Lite Document') or \
            len(data) <= HLT_BODY_OFFSET:
        raise ValueError('.hlt 머리가 아님')
    packed = data[HLT_COMPRESS_OFFSET] == 1
    body = data[HLT_BODY_OFFSET:]
    if packed:
        body = zlib.decompressobj(-15).decompress(body)
    lines, line_tbl, cnt, fmt_tbl, num_tbl = _hlt_layout(body)
    n = len(lines)
    fmts = [body[fmt_tbl + 72 * i:fmt_tbl + 72 * i + 72] for i in range(cnt)]

    def centered_like(i):
        """The centered, unindented format that is fmts[i] otherwise."""
        for k, f in enumerate(fmts):
            left, right, first, flags = struct.unpack_from('<iiiI', f)
            if (left, right, first) == (0, 0, 0) and flags & 3 == 1 \
                    and f[16:] == fmts[i][16:]:
                return k
        return None

    # paragraphs: (first line, last line, number, element index, text)
    paras, i = [], 0
    while i < n:
        j = i
        while j < n - 1 and lines[j] != b'\x0c' \
                and not lines[j].endswith(b'\x15'):
            j += 1
        num, head = struct.unpack_from('<II', body, num_tbl + 8 * i)
        text = b''.join(lines[i:j + 1]).rstrip(b'\x15') \
            .decode('cp949', 'replace')
        paras.append((i, j, num, head, text))
        i = j + 1

    def key(s):
        return ''.join(ch for ch in s if ch.isalnum())[:24]

    def bare(s):
        return ''.join(ch for ch in s if ch != '_' and not ch.isspace())

    def is_pics(text, count):
        return text.replace(' ', '') == '_' * count

    def same_para(got, text, pics):
        """Is .hlt paragraph `got` the <p> that held `text` and `pics`
        pictures? By its first letters and digits; a paragraph without any
        (a display equation followed by a comma) by everything it has."""
        if key(text):
            return key(got) == key(text)
        return (bare(got) == bare(text)
                and got.count('_') == pics + text.count('_'))

    out = bytearray(body)
    done = missed = 0
    for kind, num, text, pics in targets:
        hit = [k for k, p in enumerate(paras)
               if p[2] == num and p[4] != '\x0c'
               and bool(p[3]) == (kind == 'obj')]
        todo = []
        if len(hit) == 1 and kind == 'p':
            if same_para(paras[hit[0]][4], text, pics):
                todo = hit
        elif len(hit) == 1:
            # 【표 N】 / 【수학식 N】: the pictures are the unnumbered
            # paragraphs right under the title line
            nxt = paras[hit[0] + 1:hit[0] + 1 + pics]
            if len(nxt) == pics and all(
                    not p[2] and not p[3] and is_pics(p[4], 1) for p in nxt):
                todo = list(range(hit[0] + 1, hit[0] + 1 + pics))
        ok = bool(todo)
        for k in todo:
            for ln in range(paras[k][0], paras[k][1] + 1):
                at = line_tbl + 12 * ln
                to = centered_like(struct.unpack_from('<I', body, at)[0])
                if to is None:
                    ok = False
                else:
                    struct.pack_into('<I', out, at, to)
        if ok:
            done += 1
        else:
            missed += 1
    out = bytes(out)
    if out != body:
        if packed:
            out = _deflate_hlt_body(out)
            if out is None:
                raise ValueError('다시 압축한 본문이 확인에 실패함')
        tmp = path + '.d2hc'
        with open(tmp, 'wb') as f:
            f.write(data[:HLT_BODY_OFFSET] + out)
        replace_retry(tmp, path)
    return done, missed


def replace_retry(tmp, path, tries=20):
    """os.replace(tmp, path), retried for a few seconds: a .hlt that was
    just written is often held open for a moment by Dropbox or the virus
    scanner ("액세스가 거부되었습니다", seen on a 0.7 MB PCT .hlt,
    2026-12-12). tmp is removed when it still fails."""
    for k in range(tries):
        try:
            os.replace(tmp, path)
            return
        except PermissionError:
            if k == tries - 1:
                try:
                    os.remove(tmp)
                except OSError:
                    pass
                raise
            time.sleep(0.25 + 0.05 * k)


def fix_rtf(path):
    """NKEditor's RTF export can drop the root group's closing '}' (observed
    on docs with embedded images — the file ends mid-group and Word refuses
    to open it). Append the missing braces. Escaped \\{ \\} literals are
    skipped when counting."""
    data = open(path, 'rb').read()
    depth = 0
    i = 0
    n = len(data)
    while i < n:
        c = data[i:i + 1]
        if c == b'\\':                       # skip escaped char / control word
            i += 2
            continue
        if c == b'{':
            depth += 1
        elif c == b'}':
            depth -= 1
        i += 1
    if depth > 0:
        with open(path, 'ab') as f:
            f.write(b'}' * depth)


def _error_gist(text, limit=300):
    """The informative part of a .NET failure dump: the exception lines
    (its type and message, and those of inner exceptions), not the stack
    trace's '위치:'/'at' lines - keeping the last 200 chars used to leave
    only stack frames, as in 'target, Object[] providedArgs, ...'."""
    lines = [ln.strip() for ln in (text or '').splitlines() if ln.strip()]
    keep = [ln for ln in lines
            if not ln.startswith(('위치:', 'at ', '---'))]
    return ' / '.join(keep or lines)[:limit]


def make_review(src, dst):
    """Human-review artifacts after `dst` (.hlt) exists:
      - export the .hlt back to <stem>.rtf through NKEditor (what the
        editor actually ended up holding), and
      - Word-compare  src.docx  vs  that .rtf  into  <stem>.compare.docx
        (tracked-changes document — every dropped/substituted char and
        lost formatting shows up as a revision).
    Failures never fail the conversion; they are printed and recorded in
    REVIEW_ISSUES. If NKEditor crashes under the rtf export, it is retried
    once.

    NKEditor 6.3 (2026.10.22.01) dies with heap corruption (0xc0000374)
    while saving RTF when the .hlt it opened has a long path — reproduced
    at 146+ CP949 bytes (a case-folder Sent path is ~150), never at 44-136.
    So the export opens a byte-identical copy under a short temp path; the
    rtf still reflects the saved .hlt file, not the import session."""
    if not MAKE_REVIEW:
        print('review: 검토 파일(.rtf/.compare.docx) 만들기 꺼짐 - 생략')
        return
    import nkwin
    import shutil
    base = os.path.splitext(dst)[0]
    rtfdst = base + '.rtf'
    cmpdoc = base + '.compare.docx'

    def issue(msg):
        print('review: ' + msg, file=sys.stderr)
        REVIEW_ISSUES.append(msg)

    # unique stem: a same-named rtf left in the dialog's folder by an
    # earlier crashed run would trip nkwin's foreign-file guard
    tmpdir = tempfile.mkdtemp(prefix='d2hr')
    probe = os.path.join(tmpdir, 'd2h_%s.hlt' % os.urandom(3).hex())
    try:
        shutil.copyfile(dst, probe)
        rtf = None
        for attempt in (1, 2):
            try:
                with Stage('NKEditor에서 검토용 .rtf 내보내기'):
                    rtf = nkwin.nk_export_rtf(probe)
                why = nkwin.LAST_EXPORT_ERROR
                crashed = nkwin.LAST_EXPORT_CRASHED
            except Exception as e:
                rtf, why, crashed = None, repr(e), False
            if rtf and os.path.exists(rtf):
                break
            if attempt == 1 and crashed:
                print('review: rtf export - %s; retrying once' % why,
                      file=sys.stderr)
                time.sleep(3)      # let WER finish with the dead instance
                continue
            issue('rtf 내보내기 실패 - %s%s'
                  % (why or 'rtf 파일이 만들어지지 않음',
                     ' (재시도 후에도 실패)' if attempt == 2 else ''))
            return
        # the save-as dialog's last-used dir decides where NKEditor writes
        # (e.g. the user's Desktop) — move it, don't leave litter behind
        shutil.move(rtf, rtfdst)
    finally:
        shutil.rmtree(tmpdir, ignore_errors=True)
    fix_rtf(rtfdst)
    print('review: rtf ->', rtfdst)
    if not os.path.exists(DOCCMP):
        issue('비교 문서 생성 불가 - DocCmp.exe 없음')
        return
    try:
        for cand in (cmpdoc, base + '.compare-new.docx'):
            with Stage('Word로 원본 docx와 비교 문서 만들기'):
                r = subprocess.run([DOCCMP, word_copy(src), rtfdst, cand],
                                   capture_output=True, timeout=300)
            if r.returncode == 0 and os.path.exists(cand):
                for ln in _decode_output(r.stdout).splitlines():
                    # the compare doc exists: a WARN is a gap in it (e.g. a
                    # table not shown as a tracked deletion), not a failure
                    if ln.startswith('WARN '):
                        print('review: 비교 문서 경고 - ' + ln[5:],
                              file=sys.stderr)
                        REVIEW_NOTES.append('비교 문서 - ' + ln[5:])
                    elif ln.startswith(('tables shown', 'NOTE ')):
                        print('review: ' + ln)
                print('review: compare doc ->', cand)
                return
        issue('비교 문서 생성 실패 - %s' % _error_gist(
            _decode_output(r.stderr) or _decode_output(r.stdout)))
    except Exception as e:
        issue('비교 문서 생성 실패 - %r' % e)


def convert_one(src, dst, kind=None):
    """Convert a single .docx to .hlt. Returns 0 on success.
    kind: forced document kind (KIND_LABEL key), None = detect."""
    imgdir = tempfile.mkdtemp(prefix='d2h_img')
    TEMP_DIRS.append(imgdir)
    CHAR_REPORT.clear()
    del WARNINGS[:]
    del REVIEW_ISSUES[:]
    del REVIEW_NOTES[:]
    del TBL_NOTES[:]
    for rep_ in (IMG_REPORT, FLAT_IMG_REPORT):
        rep_['ok'][:] = []
        rep_['fixed'][:] = []
    del ASIS_NOT_BW[:]
    img_lines = []              # image_report_lines() of the path used
    if kind:
        why = '--kind 지정'
    else:
        kind, why = detect_kind(src, docx_lines(src))
    print('document type: %s (판별 근거: %s)' % (KIND_LABEL[kind], why))
    if kind == 'amend':
        # 보정서 .hlt is made from the .fin; keep its 【청구항 N】 lines from
        # turning it into a spec and convert it as a plain document
        print('  보정서는 .fin에서 만드는 문서라 구조 변환 대상이 아닙니다 - '
              '일반 문서로 변환합니다.')
        kind = 'flat'
    global NATIVE_TABLES
    NATIVE_TABLES = (TABLE_MODE == 'table'
                     and kind in ('spec', 'pct', 'pct_en'))
    if NATIVE_TABLES:
        print('tables: 표를 표로 넣음 (그림으로 바꾸지 않음)')
    global COMB_DIR
    COMB_SIZES.clear()
    COMB_DIR = (imgdir if COMBINING_TIFF and HAVE_PIL and kind != 'flat'
                else None)
    eqs, tbls = render_objects(src, imgdir, tables=(
        kind != 'opinion' and not NATIVE_TABLES))
    if kind == 'opinion':
        blocks, imgfiles = parse_docx(src, imgdir, eqs, blocks=True)
        paras = None            # flat fallback re-parses on demand
    else:
        paras, imgfiles = parse_docx(src, imgdir, eqs, tbls)
        paras = split_glued_headings(paras, en=(kind == 'pct_en'))

    def write_report():
        if not (CHAR_REPORT or WARNINGS or img_lines or TBL_NOTES):
            # clean state: remove reports from a previous run so stale
            # warnings can't be mistaken for problems in THIS output
            for stale in (os.path.splitext(dst)[0] + '.charset.txt',
                          os.path.splitext(dst)[0] + '.charset.docx'):
                try:
                    os.remove(stale)
                except OSError:
                    pass
            return
        # human-review trail: conversion warnings + every unsupported char
        # and what it became, as a Word table. A plain .charset.txt is
        # written only when the .docx cannot be (nothing reads it: it used
        # to be a second copy of the same report, user request 2026-12-12);
        # one left by an older version is removed.
        stem = os.path.splitext(dst)[0]
        rep = stem + '.charset.docx'
        try:
            write_charset_docx(rep, WARNINGS, CHAR_REPORT, img_lines,
                               TBL_NOTES)
            try:
                os.remove(stem + '.charset.txt')
            except OSError:
                pass
        except Exception as e:
            print('review: charset docx write failed (%r) - .charset.txt로 '
                  '대신 씀' % e, file=sys.stderr)
            rep = stem + '.charset.txt'
            with open(rep, 'w', encoding='utf-8') as f:
                for w in WARNINGS:
                    f.write('!! %s\n' % w)
                if WARNINGS:
                    f.write('\n')
                for ln in TBL_NOTES:
                    f.write('%s\n' % ln)
                if TBL_NOTES:
                    f.write('\n')
                for k, ln in enumerate(img_lines):
                    f.write('%s%s\n' % ('   ' if k else '', ln))
                if img_lines:
                    f.write('\n')
                f.write('chars not representable in KIPO editor — '
                        'substituted or dropped during conversion\n\n')
                for orig, repl, ctx in CHAR_REPORT:
                    if isinstance(ctx, tuple):
                        ctx = '%s[%s]%s' % (ctx[0], orig, ctx[1])
                    f.write('%s %r -> %r   %s\n' %
                            (_codepoints(orig), orig, repl or '(삭제)', ctx))
        subs = sum(1 for _o, r, _c in CHAR_REPORT if r)
        drops = len(CHAR_REPORT) - subs
        print('review: %d warnings, %d substituted, %d dropped — %s'
              % (len(WARNINGS), subs, drops, rep), file=sys.stderr)

    n_comb = sum(1 for _o, rp, _c in CHAR_REPORT if rp == '(그림)')
    if n_comb:
        print('combining: 결합 문자 %d곳을 그림으로 넣음 (%d종)'
              % (n_comb, sum(1 for v in COMB_SIZES.values() if v)))
    write_report()
    n_warn = len(WARNINGS)
    n_notes = len(TBL_NOTES)

    # Patent / PCT / 의견서 docs go through the real structured path: emit the
    # KIPO xml for that kind, let NKEditor build the element tree, then save
    # .hlt. Only plain docs use the flat TerConv pipeline. A failed
    # structured build used to fall back to flat as well, which handed back
    # a "일반 문서" .hlt for a spec with nothing but a stderr line to show
    # for it (user report 2026-12-10); it is now a failed conversion, and a
    # flat .hlt of such a document needs an explicit --kind=flat.
    if kind != 'flat' and not HAVE_PIL:
        print('ERROR: %s 변환에 필요한 Pillow가 없어 .hlt를 만들지 않았습니다 '
              '(일반 문서로 바꾸지 않음)' % KIND_LABEL[kind], file=sys.stderr)
        return 1
    if kind != 'flat':
        try:
            if convert_structured(src, dst,
                                  blocks if kind == 'opinion' else paras,
                                  imgfiles, kind):
                img_lines[:] = image_report_lines(IMG_REPORT)
                if not IMAGE_CONVERT and kind != 'opinion':
                    print('images: 자동 변환 꺼짐 - 그림을 원래 형식대로 넣음')
                    kept = list(dict.fromkeys(ASIS_NOT_BW))
                    if kind in ('pct', 'pct_en') and kept:
                        WARNINGS.append(
                            'PCT 출원인데 이미지 자동 변환이 꺼져 있어 흑백이 '
                            '아닌 그림 %d개가 그대로 들어감 (PCT는 흑백만 허용): '
                            '%s' % (len(kept), ', '.join(kept[:10])))
                if len(WARNINGS) > n_warn or img_lines or \
                        len(TBL_NOTES) > n_notes:
                    # the XML build / PCT kind step can add warnings
                    for w in WARNINGS[n_warn:]:
                        print('WARNING: %s' % w, file=sys.stderr)
                    for ln in TBL_NOTES[n_notes:]:
                        print('  ' + ln)
                    if img_lines:
                        print('images: ' + img_lines[0])
                    write_report()
                if IMAGE_CONVERT and not img_lines and IMG_REPORT['ok']:
                    print('images: 그림 %d개 모두 1비트 G4 300dpi TIFF 규격에 '
                          '맞음' % len(set(IMG_REPORT['ok'])))
                done = True
            else:
                done = False
        except Exception as e:
            print('structured path failed (%r)' % e, file=sys.stderr)
            done = False
        if not done:
            print('ERROR: %s 구조 변환에 실패해 .hlt를 만들지 않았습니다. '
                  '일반 문서로 바꾸지 않습니다 (일반 문서로 변환하려면 문서 '
                  '종류를 "일반 문서"로 지정하세요).' % KIND_LABEL[kind],
                  file=sys.stderr)
            return 1
        if done:
            # before the review export, which then also proves NKEditor
            # reads the compressed file
            n_w = len(WARNINGS)
            compress_hlt(dst)
            if len(WARNINGS) > n_w:
                for w in WARNINGS[n_w:]:
                    print('WARNING: %s' % w, file=sys.stderr)
                write_report()
            # outside the try: a review-file failure (an rtf still locked by
            # the editor) used to send a finished structured .hlt down the
            # flat path, which overwrote it
            if kind == 'opinion':
                # 의견서: no .rtf / .compare.docx (user rule 2026-11-19)
                print('review: 의견서 - 검토 파일(.rtf/.compare.docx) 생략')
                return 0
            try:
                make_review(src, dst)
            except Exception as e:
                print('review: 검토 파일 생성 실패 (%r)' % e, file=sys.stderr)
                REVIEW_ISSUES.append('검토 파일 생성 실패 - %r' % e)
            return 0
    if paras is None:
        paras, imgfiles = parse_docx(src, imgdir, eqs)

    job = build_job(paras, imgdir, imgfiles, None)
    nimg = sum(1 for r, i, pp in paras for _ in i)
    print(f'{len(paras)} paragraphs, {nimg} images -> {len(job)} job bytes')

    with tempfile.NamedTemporaryFile(suffix='.job', delete=False) as tf:
        tf.write(job)
        jobfile = tf.name

    # hwplt32's save embeds images by reading GetTempPath()\HLT%N.HIF — it does
    # NOT use the imagepath/imgdir we stage into. Point TerConv's TMP/TEMP at the
    # staging dir so GetTempPath() resolves there and reads OUR fresh HIF files
    # (otherwise it picks up stale HLT*.HIF left in the user temp root).
    env = dict(os.environ)
    env['TMP'] = env['TEMP'] = imgdir
    try:
        r = subprocess.run([TERCONV, jobfile, dst, NK_DIR],
                           capture_output=True, text=True, errors='replace',
                           timeout=240, env=env)
        sys.stdout.write(r.stdout or '')
        sys.stderr.write(r.stderr or '')
        if r.returncode != 0:
            return r.returncode
    finally:
        os.unlink(jobfile)

    if not os.path.exists(dst):
        print('ERROR: output not created', file=sys.stderr)
        return 1
    print('OK ->', dst)
    compress_hlt(dst)
    # staging converted every word/media file; report only the ones the
    # body actually uses (unreferenced leftovers are not in the .hlt)
    used = set(_img_label(tgt) for _r, ims, _p in paras for (tgt, *_x) in ims)
    for k in ('ok', 'fixed'):
        FLAT_IMG_REPORT[k][:] = [e for e in FLAT_IMG_REPORT[k]
                                 if (e if k == 'ok' else
                                     e[len('그림 '):].split(': ', 1)[0])
                                 in used]
    img_lines[:] = image_report_lines(FLAT_IMG_REPORT)
    if img_lines:
        print('images: ' + img_lines[0])
        write_report()
    elif IMAGE_CONVERT and FLAT_IMG_REPORT['ok']:
        print('images: 그림 %d개 모두 1비트 G4 300dpi TIFF 규격에 맞음'
              % len(set(FLAT_IMG_REPORT['ok'])))
    if kind == 'opinion':
        # 의견서 that fell back to flat: still no review files
        print('review: 의견서 - 검토 파일(.rtf/.compare.docx) 생략')
        return 0
    make_review(src, dst)
    return 0


def gui_setting(key, default=None):
    """A value docx2hlt_gui.exe saved in %APPDATA%\\docx2hlt\\gui.ini
    (key=value lines, UTF-8), or `default`."""
    try:
        path = os.path.join(os.environ.get('APPDATA', ''), 'docx2hlt',
                            'gui.ini')
        with open(path, encoding='utf-8-sig') as f:
            for line in f:
                k, sep, v = line.partition('=')
                if sep and k.strip() == key:
                    return v.strip() or default
    except OSError:
        pass
    return default


def main():
    # console is cp949 on stock Korean Windows — non-representable chars in
    # log messages (em dash, …) must not crash the run mid-conversion
    for s in (sys.stdout, sys.stderr):
        try:
            s.reconfigure(errors='replace')
        except Exception:
            pass
    args = [a for a in sys.argv[1:] if not a.startswith('--')]
    kind = 'flat' if '--flat' in sys.argv[1:] else None
    for a in sys.argv[1:]:
        if a.startswith('--kind='):
            kind = a.split('=', 1)[1]
            if kind not in KIND_LABEL:
                print('--kind must be one of: %s' % ', '.join(KIND_LABEL))
                return 2
    # the Explorer right-click wrapper passes this: its console closes on its
    # own after a successful conversion, which hid every review failure
    pause_on_review = '--pause-on-review-error' in sys.argv[1:]
    global IMAGE_CONVERT, MAKE_REVIEW, TABLE_MODE, COMBINING_TIFF
    # like the tables: the window's last choice unless an option says so
    COMBINING_TIFF = gui_setting('combining', '1') != '0'
    if '--combining-tiff' in sys.argv[1:]:
        COMBINING_TIFF = True
    if '--no-combining-tiff' in sys.argv[1:]:
        COMBINING_TIFF = False
    # 표를 그림으로(image) / 표로(table): --tables=, else what the window
    # last saved (so the right-click menu follows it), else image
    TABLE_MODE = gui_setting('tables', 'image')
    for a in sys.argv[1:]:
        if a.startswith('--tables='):
            TABLE_MODE = a.split('=', 1)[1].strip().lower()
    if TABLE_MODE not in ('image', 'table'):
        print('--tables must be image or table')
        return 2
    IMAGE_CONVERT = '--no-image-convert' not in sys.argv[1:]
    MAKE_REVIEW = '--no-review' not in sys.argv[1:]
    if '--nk-visible' in sys.argv[1:]:
        # read by nkwin at import - nothing has imported it yet
        os.environ['NKEDITOR_VISIBLE'] = '1'
    log_dir = None
    for a in sys.argv[1:]:
        if a.startswith('--log-dir='):
            log_dir = a.split('=', 1)[1].strip('"')
    if not args:
        print('usage: docx2hlt.py input.docx [output.hlt] [more.docx ...]')
        print('  output omitted -> <input>.hlt written next to each input')
        print('  --kind=spec|pct|pct_en|opinion|flat  override the detected kind '
              '(--flat = --kind=flat)')
        print('  --no-image-convert  이미지 자동 변환 끄기: 그림을 1비트 300dpi '
              'G4 TIFF로 바꾸지 않고 원래 형식대로 넣음 (국내 출원 컬러 그림)')
        print('  --tables=image|table  표를 그림으로(image, 기본) 또는 실제 표로'
              '(table) 넣음. 생략하면 창 프로그램에서 마지막으로 고른 값')
        print('  --combining-tiff | --no-combining-tiff  글자로 입력한 결합 문자'
              '(x̃ 등)를 그림으로 넣음 | 부호를 뺌. 생략하면 창 프로그램의 값')
        print('  --no-review  검토 파일(.rtf/.compare.docx)을 만들지 않음')
        print('  --nk-visible  NKEditor를 숨기지 않고 화면에 띄워 실행')
        print('  --log-dir=DIR  실행 로그(NKEditor 자동화 단계 포함)를 '
              'DIR\\<시각>_<파일>.log로 저장')
        return 2
    if log_dir:
        open_log(log_dir, args[0])
    # explicit output only in the classic 2-arg form; otherwise every arg is
    # a .docx and each writes <same name>.hlt in its own folder. Conversions
    # run sequentially — the structured path drives the NKEditor GUI.
    if len(args) == 2 and not args[1].lower().endswith('.docx'):
        jobs = [(args[0], args[1])]
    else:
        jobs = [(a, os.path.splitext(os.path.abspath(a))[0] + '.hlt')
                for a in args]
    rc = 0
    review_failed = []
    review_noted = []
    stale_views = []
    for src, dst in jobs:
        if len(jobs) > 1:
            print('=== %s' % src)
        try:
            r = convert_one(src, os.path.abspath(dst), kind)
        except Exception as e:
            print('FAILED %s: %r' % (src, e), file=sys.stderr)
            r = 1
        finally:
            remove_temp_dirs()
        if r:
            rc = r
        elif REVIEW_ISSUES:
            review_failed.append((src, REVIEW_ISSUES + REVIEW_NOTES))
        elif REVIEW_NOTES:
            review_noted.append((src, list(REVIEW_NOTES)))
        # an editor the user already had open on the output still shows the
        # old document; saving there would overwrite the new .hlt
        if not r:
            try:
                import nkwin
                pids = nkwin.editors_showing(dst)
            except Exception:
                pids = []
            if pids:
                stale_views.append((dst, pids))
    if review_failed:
        print()
        print('*** .hlt는 만들어졌지만 검토 파일(.rtf/.compare.docx)을 '
              '만들지 못했습니다 ***')
        for src, issues in review_failed:
            print('  %s' % os.path.basename(src))
            for msg in issues:
                print('    - %s' % msg)
    if review_noted:
        print()
        print('*** 검토 파일은 만들어졌지만 비교 문서에 확인할 점이 '
              '있습니다 ***')
        for src, notes in review_noted:
            print('  %s' % os.path.basename(src))
            for msg in notes:
                print('    - %s' % msg)
    if stale_views:
        print()
        print('*** 이미 열려 있던 NKEditor 창이 변환 전 .hlt를 보여 주고 '
              '있습니다 ***')
        for dst, pids in stale_views:
            print('  %s (NKEditor PID %s)'
                  % (os.path.basename(dst), ', '.join(map(str, pids))))
        print('  그 창에서 저장하면 새 .hlt를 덮어씁니다. 저장하지 말고 닫은 뒤 '
              '다시 여세요.')
    update_note = hidden_cleanup_report()
    if review_failed or review_noted or stale_views or update_note:
        if pause_on_review:
            try:
                input('\nEnter 키를 누르면 창이 닫힙니다...')
            except EOFError:
                pass
    if LOG_FH is not None:
        LOG_FH.write('\nexit code %d (%s)\n'
                     % (rc, time.strftime('%Y-%m-%d %H:%M:%S')))
        LOG_FH.flush()
    return rc


def hidden_cleanup_report():
    """Say what the hidden-desktop runs had to kill (nkwin.CLEANUP_REPORT)
    and whether a KIPO updater was among it. True when the user should act
    (an update is waiting, or something could not be ended)."""
    nkwin = sys.modules.get('nkwin')
    if nkwin is None:
        return False
    killed, alive = [], []
    for what, names in nkwin.CLEANUP_REPORT:
        (alive if what == 'alive' else killed).extend(names)
    updater = nkwin.UPDATE_SEEN or any(
        n.lower() in nkwin._UPDATER_EXES for n in killed)
    if killed:
        print('hidden: 숨김 실행 후 남은 KIPO 프로그램 종료 - %s'
              % ', '.join(sorted(set(killed))))
    if updater:
        print()
        print('*** %s ***' % UPDATE_MARK)
        print('  숨김 실행 중에는 KIPO 업데이트 안내에 답할 수 없어 업데이트 '
              '프로그램을 닫았습니다.')
        print('  NKEditor를 직접 실행해 업데이트를 진행한 뒤, 필요하면 다시 '
              '변환하세요.')
    if alive:
        print()
        print('*** 숨김 실행 후 종료되지 않은 프로그램이 있습니다: %s ***'
              % ', '.join(sorted(set(alive))))
        print('  작업 관리자에서 확인해 종료하세요.')
    return bool(updater or alive)


UPDATE_MARK = 'KIPO 업데이트가 있습니다'
LOG_FH = None
# a run's work folders in %TEMP% (d2h_img*, d2h_xml*): the generated XML
# holds the whole spec text and the staged TIFFs its drawings, so they are
# removed after each document instead of piling up there
TEMP_DIRS = []


def remove_temp_dirs():
    import shutil
    while TEMP_DIRS:
        shutil.rmtree(TEMP_DIRS.pop(), ignore_errors=True)


class _Tee(object):
    """stdout/stderr -> console as is, and -> the log file with each '\\r'
    progress redraw collapsed to its final state."""

    def __init__(self, stream, fh):
        self._s = stream
        self._fh = fh
        self._line = ''

    def write(self, x):
        n = self._s.write(x)
        self._line += x
        while '\n' in self._line:
            ln, self._line = self._line.split('\n', 1)
            ln = ln.rstrip('\r').split('\r')[-1]
            try:
                self._fh.write(ln.rstrip() + '\n')
            except Exception:
                pass
        return n

    def flush(self):
        self._s.flush()
        try:
            self._fh.flush()
        except Exception:
            pass

    def __getattr__(self, name):
        return getattr(self._s, name)


def open_log(log_dir, first_src):
    """Write this run's console output, plus nkwin's step trace, to
    log_dir\\<YYYYMMDD-HHMMSS>_<first docx stem>.log. Logs older than 90
    days there are deleted. A log that cannot be opened never stops the
    conversion."""
    global LOG_FH
    try:
        os.makedirs(log_dir, exist_ok=True)
        cutoff = time.time() - 90 * 86400
        for f in os.listdir(log_dir):
            p = os.path.join(log_dir, f)
            if f.endswith('.log') and os.path.getmtime(p) < cutoff:
                os.remove(p)
        stem = re.sub(r'[\\/:*?"<>|]', '_',
                      os.path.splitext(os.path.basename(first_src))[0])[:80]
        path = os.path.join(log_dir, '%s_%s.log'
                            % (time.strftime('%Y%m%d-%H%M%S'), stem))
        LOG_FH = io.open(path, 'w', encoding='utf-8')
    except Exception as e:
        print('WARNING: 로그 파일을 열지 못함 (%s): %s' % (log_dir, e),
              file=sys.stderr)
        return
    LOG_FH.write('docx2hlt %s\nargs: %s\n\n'
                 % (time.strftime('%Y-%m-%d %H:%M:%S'),
                    ' '.join(sys.argv[1:])))
    sys.stdout = _Tee(sys.stdout, LOG_FH)
    sys.stderr = _Tee(sys.stderr, LOG_FH)
    import nkwin
    nkwin.LOG_FILE = LOG_FH
    print('log -> %s' % path)


if __name__ == '__main__':
    sys.exit(main())
