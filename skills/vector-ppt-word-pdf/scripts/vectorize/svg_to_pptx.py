"""Convert a supported SVG subset into editable PowerPoint shapes.

Requires lxml, Pillow and shapely. Usage:
  python svg_to_pptx.py input.svg output.pptx [--width-cm W --height-cm H] [--allow-approximate]

The API append_svg(pkg, slide_part, data, box_emu, ...) adds native shapes to a
slide of a pptx_package.Package. The box is (x, y, width, height) in EMU.
Standalone decks place the SVG's physical viewport at the top left of an 18 cm
page (width/height switches change only the page). append_svg takes an explicit
viewport, not a page size. Measured text remains native. Unsupported semantics
are refused; external images are never fetched.
"""
import argparse
import json
import re
from pathlib import Path

from lxml import etree

import svg_parse
from svg_dml_build import Builder
from pptx_package import NS, Package, house_canvas, new_deck, strip_nogrp, tostring

EMU_PER_INCH = 914400


def append_svg(pkg, slide_part, data, box_emu, *, allow_approximate=False):
    """Append editable shapes; reject warnings before modifying the package."""
    return _append_doc(pkg, slide_part, svg_parse.parse(data), box_emu, allow_approximate)


def _append_doc(pkg, slide_part, doc, box_emu, allow_approximate=False):
    x, y, w, h = box_emu
    if w <= 0 or h <= 0:
        raise ValueError('box dimensions must be positive')
    if doc.warnings:  # --allow-approximate is retained for CLI compatibility, never for losing content.
        raise ValueError('unsupported/approximate SVG features: ' + json.dumps(doc.warnings, sort_keys=True))
    root = etree.fromstring(pkg.parts[slide_part])
    tree = root.find('.//p:spTree', NS)
    if tree is None:
        raise ValueError('slide has no shape tree')
    ids = [int(n.get('id')) for n in root.xpath('.//p:cNvPr[@id]', namespaces=NS)]
    rels = pkg.rels(slide_part)
    pending = []

    def media(data):
        # Commit media only after parsing/building succeeds.
        rid = Package.add_rel(rels, 'image', '../media/pending%d.png' % len(pending))
        pending.append((rid, data))
        return rid

    # The SVG viewBox is fit to the target box per preserveAspectRatio.
    fx0, fy0, fx1, fy1 = doc.frame_px
    ar = (doc.root.get('preserveAspectRatio') or 'xMidYMid meet').strip()
    if ar != 'none':
        if ar not in ('xMidYMid meet', 'xMidYMid'):
            raise ValueError('unsupported preserveAspectRatio: ' + ar)
        scale = min(w / (fx1 - fx0), h / (fy1 - fy0))
        fw, fh = (fx1 - fx0) * scale, (fy1 - fy0) * scale
        x, y, w, h = x + (w - fw) / 2, y + (h - fh) / 2, fw, fh
    builder = Builder(doc, (x, y, w, h), id_start=max(ids, default=1),
                      media_cb=media, drop_page_bg=False)
    fragments = builder.build()
    wrapped = ('<root xmlns:p="%s" xmlns:a="%s" xmlns:r="%s">%s</root>' %
               (NS['p'], NS['a'], NS['r'], ''.join(fragments))).encode('utf-8')
    shapes = etree.fromstring(wrapped)
    for rid, data in pending:
        name = pkg.new_media(data, 'png')
        rels.xpath('./rel:Relationship[@Id=$rid]', namespaces=NS, rid=rid)[0].set('Target', '../media/' + name.rsplit('/', 1)[-1])
    count = len(shapes)
    for shape in list(shapes):
        tree.append(shape)
    pkg.parts[slide_part] = tostring(root)
    pkg.put_rels(slide_part, rels)
    return {'warnings': doc.warnings, 'stats': builder.stats, 'shapes': count,
            'group_locks_removed': strip_nogrp(pkg)}


def _length(value, fallback):
    if not value:
        return fallback
    m = re.fullmatch(r'\s*([+\-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+\-]?\d+)?)\s*(px|pt|pc|mm|cm|in)?\s*', value)
    if not m:
        raise ValueError('unsupported SVG length: ' + value)
    factor = {'': 1, 'px': 1, 'pt': 96/72, 'pc': 16, 'mm': 96/25.4, 'cm': 96/2.54, 'in': 96}[m.group(2) or '']
    n = float(m.group(1)) * factor
    if n <= 0:
        raise ValueError('SVG size must be positive')
    return n


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('input', type=Path)
    ap.add_argument('output', type=Path)
    ap.add_argument('--width-cm', type=float)
    ap.add_argument('--height-cm', type=float)
    ap.add_argument('--allow-approximate', action='store_true')
    args = ap.parse_args()
    if args.output.exists():
        ap.error('output already exists; refusing to overwrite')
    data = args.input.read_bytes()
    doc = svg_parse.parse(data)
    _, _, x1, y1 = doc.frame_px
    x0, y0, _, _ = doc.frame_px
    width = _length(doc.root.get('width'), x1 - x0) * EMU_PER_INCH / 96
    height = _length(doc.root.get('height'), y1 - y0) * EMU_PER_INCH / 96
    page = house_canvas(width, height, args.width_cm, args.height_cm)
    pkg = new_deck(*page)
    result = _append_doc(pkg, pkg.slide_parts()[0], doc, (0, 0, width, height), args.allow_approximate)
    result.update(page_emu=page, viewport_emu=[0, 0, round(width), round(height)])
    # Exclusive creation ensures a concurrently created file is never overwritten.
    with args.output.open('xb') as output:
        pkg.save(output)
    print(json.dumps(result, ensure_ascii=False, sort_keys=True))


if __name__ == '__main__':
    main()
