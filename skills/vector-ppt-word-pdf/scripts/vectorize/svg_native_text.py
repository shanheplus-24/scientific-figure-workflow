"""Strict single-line SVG text for native PPTX. No font installation or substitution.

Widths come from the selected installed face via FreeType; the first baseline
uses fontinfo's calibrated PPT line model. These are layout metrics, not a
claim that SVG and PowerPoint rasterize identically.
"""
from functools import lru_cache
import math
import re
import unicodedata

from lxml import etree
from PIL import ImageFont, features
from svg_geometry import apply

NUMBER = r"[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?"
XML_SPACE = '{http://www.w3.org/XML/1998/namespace}space'
NATIVE_SCALE = 0.65  # PPT reduces glyph sizes itself when baseline is nonzero


def reject(reason):
    raise ValueError('unsupported SVG text: ' + reason)


def length(raw, parent=None):
    match = re.fullmatch(f'({NUMBER})(px|pt|%|em)?', str(raw).strip())
    if not match:
        reject('length ' + str(raw))
    n, unit = match.groups()
    if unit in ('%', 'em') and parent is None:
        reject('relative length without resolved parent: ' + str(raw))
    n = float(n) * ({'pt': 96 / 72, '%': (parent or 0) / 100, 'em': parent}.get(unit, 1))
    if not math.isfinite(n):
        reject('nonfinite length')
    return n


@lru_cache(maxsize=256)
def resolve(family, weight, style):
    try:
        from fontinfo import face
    except ImportError as exc:
        raise ValueError('SVG text requires installed-font lookup (Windows, fontTools)') from exc
    if weight not in ('normal', '400', 'semibold', 'demibold', '600', 'bold', '700'):
        reject('font-weight ' + weight)
    if style not in ('normal', 'italic'):
        reject('font-style ' + style)
    family = family.strip().strip('\"\'')
    if not family or ',' in family:
        reject('an explicit single font family is required, got ' + repr(family))
    if family.lower() == 'graphik' and weight in ('semibold', 'demibold', '600'):
        family = 'Graphik Semibold'
    named_heavy = family.lower().endswith(('semibold', 'demibold', ' bold'))
    bold = weight in ('700', 'bold') and not named_heavy
    italic = style == 'italic'
    ff = face(family, bold, italic)
    if not ff.found:
        reject('font not installed: ' + family)
    wanted = 600 if weight in ('600', 'semibold', 'demibold') else 700 if bold else None
    if (wanted and ff.weight != wanted) or ff.italic != italic or (not named_heavy and wanted is None and ff.weight != 400):
        reject(f'no exact {family} face for weight={weight}, style={style}')
    if ff.weight == 600 and not named_heavy:
        reject('semibold needs an independently addressable face name: ' + family)
    if family.casefold() == 'graphik' and bold:
        reject('Graphik Bold is not the house Semibold face; specify Graphik Semibold')
    return ff, ImageFont.truetype(ff.path, 2048, index=ff.index), bold, italic, family


def measure(text, st, size, color, baseline=0):
    ff, ft, bold, italic, family = resolve(st.get('font-family', ''), str(st.get('font-weight', 'normal')), st.get('font-style', 'normal'))
    for ch in text:
        if unicodedata.decomposition(ch).startswith(('<super>', '<sub>')):
            reject('Unicode script character; use ordinary text and native baseline-shift')
        if not ff.has_char(ch):
            reject(f'{family} lacks U+{ord(ch):04X}; specify a covering face in a tspan')
        # Our paragraphs are LTR. Don't treat bidi controls, RTL runs or a
        # complex script as a simple sequence of independent hmtx entries.
        if unicodedata.bidirectional(ch) in ('R', 'AL', 'AN') or unicodedata.category(ch) in ('Cc', 'Cf'):
            reject('bidirectional/control text')
        if not features.check('raqm') and (unicodedata.category(ch).startswith('M') or 0x900 <= ord(ch) <= 0x109f):
            reject('complex text requires a shaping engine')
    return dict(_text=text, face=family, font=ff, freetype=ft, bold=bold, italic=italic, underline=False,
                color=color, size=size, baseline=baseline, width=ft.getlength(text) * size / 2048)


def parse_label(el, matrix, style, clip, doc, parse_color):
    if clip is not None:
        reject('clipping a native label')
    a, b, c, d, _, _ = matrix
    scale = math.hypot(a, b)
    if not scale or not math.isclose(a, d, rel_tol=1e-9, abs_tol=1e-12) or not math.isclose(b, -c, rel_tol=1e-9, abs_tol=1e-12):
        reject('skewed, reflected or nonuniform transform')
    anchor = style.get('text-anchor', 'start')
    if anchor not in ('start', 'middle', 'end'):
        reject('text-anchor ' + anchor)
    pieces = []
    permitted = set(doc.INHERIT) | set(getattr(doc, 'LOCAL', ())) | {'x', 'y', 'class', 'style', 'id', XML_SPACE, 'baseline-shift'}

    def visit(node, st, parent_size, baseline, owner_size, preserve):
        for key in node.attrib:
            if key not in permitted and not (key == 'transform' and node is el) and not key.startswith(('aria-', 'data-')):
                reject('attribute ' + key)
        if st.get('display') == 'none':
            return
        if (st.get('clip-path', 'none') != 'none' or st.get('visibility', 'visible') != 'visible' or
                float(st.get('opacity', 1)) != 1 or float(st.get('fill-opacity', 1)) != 1 or st.get('stroke', 'none') != 'none'):
            reject('clipped, hidden, translucent or stroked run')
        if st.get('text-anchor', 'start') != anchor:
            reject('changing anchor inside a label')
        color = parse_color(st.get('fill', '#000000'), parse_color(st.get('color', '#000000')))
        if color is None:
            reject('invisible run')
        space = node.get(XML_SPACE, preserve)
        if space not in ('default', 'preserve'):
            reject('xml:space ' + space)
        size = length(st.get('font-size', 16), parent_size)
        if size <= 0:
            reject('nonpositive font-size')
        if baseline and size != parent_size:
            reject('changing size inside a native script')
        shift = st.get('baseline-shift', 'baseline')
        if shift not in ('baseline', '0', '0%', 'super', 'sub'):
            reject('baseline-shift ' + str(shift))
        if shift in ('super', 'sub'):
            if baseline or parent_size is None:
                reject('nested or standalone script')
            baseline = 30000 if shift == 'super' else -25000
            owner_size = parent_size
            if size == parent_size:
                size *= NATIVE_SCALE
            elif not .60 <= size / parent_size <= .75:
                reject('nonstandard native script size')
        positioned = node is not el and ('x' in node.attrib or 'y' in node.attrib)
        if positioned and (len(node) or node.get('x') is None or node.get('y') is None or baseline or anchor != 'start'):
            reject('independent tspan position requires x and y, start anchor, and no nested layout')

        def append(text):
            if not text:
                return
            text = text.replace('\t', ' ')
            text = text.replace('\n', ' ' if space == 'preserve' else '')
            pieces.append((text, st, size, color, baseline, owner_size or size, space, node if positioned else None))
        append(node.text)
        for child in node:
            if isinstance(child.tag, str):
                if child.tag != '{http://www.w3.org/2000/svg}tspan':
                    reject('child ' + etree.QName(child).localname)
                child_st = doc.style_of(child, dict(st, **{'font-size': str(size)}))
                visit(child, child_st, size, baseline, owner_size, space)
            append(child.tail)

    preserve = next((p.get(XML_SPACE) for p in el.iterancestors() if XML_SPACE in p.attrib), 'default')
    visit(el, style, None, 0, None, preserve)
    x, y = length(el.get('x', 0)), length(el.get('y', 0))
    positioned = any(p[-1] is not None for p in pieces)
    runs = []
    pending_space = None

    def flow(text, args):
        st, size, color, baseline, owner = args
        r = measure(text, st, size, color, baseline)
        r['owner'] = owner
        runs.append(r)

    for text, st, size, color, baseline, owner, space, node in pieces:
        args = st, size, color, baseline, owner
        if positioned:
            if node is None:
                if space == 'default' and not text.strip(' '):
                    continue  # XML writer indentation between explicit glyphs
                reject('mixed absolute and flowing spans')
            xs, ys = ([length(v) for v in re.split(r'[\s,]+', node.get(k).strip())] for k in ('x', 'y'))
            if len(xs) == len(ys) == 1:
                chunks = [text]
            elif len(xs) == len(text) and len(ys) in (1, len(text)):
                chunks = list(text)
                if len(ys) == 1:
                    ys *= len(text)
            else:
                reject('coordinate list does not match characters')
            for chunk, xx, yy in zip(chunks, xs, ys):
                r = measure(chunk, st, size, color)
                runs.append(dict(r, x=xx, y=yy, owner=size))
        elif space == 'preserve':
            if pending_space:
                flow(' ', pending_space)
                pending_space = None
            flow(text, args)
        else:
            # Collapse XML whitespace across tspan boundaries, not NBSPs.
            for token in re.findall(r' +|[^ ]+', text):
                if token.startswith(' '):
                    if runs and pending_space is None:
                        pending_space = args
                else:
                    if pending_space:
                        flow(' ', pending_space)
                        pending_space = None
                    flow(token, args)
    if not runs:
        return None
    if positioned:
        # Matplotlib emits glyphs grouped by face/size, not in reading order.
        # Recognise a single contiguous baseline + smaller super/subscripts;
        # fractions, stacks, unsupported spacing and multiline text must fail.
        runs.sort(key=lambda r: r['x'])
        base = max(runs, key=lambda r: r['size'])
        em, x, y = base['size'], runs[0]['x'], base['y']
        for r in runs:
            dy = (y - r['y']) / em
            if abs(dy) > 0.005:
                if not (.60 <= r['size'] / em <= .75 and .06 <= abs(dy) <= .8):
                    reject('not a native single-line script layout')
                r.update(baseline=round(100000 * dy), owner=em)
            # Verify cumulative origins (not just adjacent pairs): constant
            # small errors cannot add up to a visibly displaced exponent.
        cursor = x
        for r in runs:
            if abs(r['x'] - cursor) > .045 * em:
                reject('positioned glyph gap/overlap is not native run flow')
            cursor += r['width']
    em = max(r['owner'] for r in runs)
    # Merge equal styles back into editable words; measure the actual string,
    # including font kerning, not the number of code points.
    merged = []
    for r in runs:
        keys = ('face', 'bold', 'italic', 'color', 'size', 'baseline', 'owner')
        if merged and all(r[k] == merged[-1][k] for k in keys):
            merged[-1]['_text'] += r['_text']
        else:
            merged.append(r.copy())
    width = 0
    ascent = descent = 0
    for r in merged:
        ff = r.pop('font')
        r['size_ratio'] = r['owner'] / em
        font = r.pop('freetype')
        r['width'] = font.getlength(r['_text']) * r['size'] / 2048
        width += r['width']
        above = ff.ppt_baseline_em()
        ascent = max(ascent, above * r['size_ratio'])
        descent = max(descent, (ff.ppt_line_em() - above) * r['size_ratio'])
    shift = {'start': 0, 'middle': .5, 'end': 1}[anchor] * width
    bx, by = apply(matrix, x - shift, y)
    text = ''.join(r['_text'] for r in merged)
    line = dict(k='text', string=text, runs=merged, align={'start': 'l', 'middle': 'c', 'end': 'r'}[anchor],
                bx=bx, by=by, W=width * scale, baseline_em=ascent, line_em=ascent + descent,
                base=dict(em=em * scale, ux=a/scale, uy=b/scale))
    return {'t': 'text', 'text': text, 'line': line, 'clip': None}
