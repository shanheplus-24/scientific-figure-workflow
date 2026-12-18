"""Convert EMF pictures to editable PowerPoint shapes without changing the source.

Usage: python emf_to_pptx.py INPUT.emf|INPUT.pptx OUTPUT.pptx [--allow-warnings]
       [--report REPORT.json]

EMF inputs create an 18 cm-wide slide with the EMF at its native size, top left. PPTX inputs replace
supported embedded EMF/SVG pictures in paint order. OLE and alternate-content
objects are not unpacked. Unsupported content stops conversion before output.
Inspect the report and visually verify the output.
This is a faithful-style approximation, not a figure restyling tool. Font
metrics and clipping may differ from GDI; embedded bitmaps remain bitmaps.
Unsupported picture effects/masks and EMF+ records require separate handling.
Dependencies: lxml, numpy, Pillow, shapely >= 2.
"""
import argparse
import json
import math
import re
from pathlib import Path

from lxml import etree
import dml_build
import emf_parse
import pptx_package as pp

NS = pp.NS
R = '{%s}embed' % NS['r']
DECL = 'xmlns:p="%s" xmlns:a="%s" xmlns:r="%s"' % (NS['p'], NS['a'], NS['r'])


def build_group(pkg, part, relx, data, box, name, next_id, crop=(0, 0, 0, 0),
                transform='', gscale=(1, 1), allow_warnings=False):
    emf = emf_parse.parse(data)
    if emf.warnings:  # A compatibility flag must never publish missing or substituted primitives.
        raise ValueError('%s: unsupported or approximate EMF records: %s' % (name, emf.warnings))
    if not emf.prims:
        raise ValueError('%s: EMF has no supported drawing primitives' % name)
    if box[2] <= 0 or box[3] <= 0 or 1 - crop[0] - crop[2] <= 0 or 1 - crop[1] - crop[3] <= 0:
        raise ValueError('%s: invalid picture extent or crop' % name)

    def media(png):
        target = pkg.new_media(png, 'png')
        return pkg.add_rel(relx, 'image', '../media/' + target.rsplit('/', 1)[-1])

    builder = dml_build.Builder(emf, box, crop=crop, name=name, id_start=next_id,
                                media_cb=media, gscale=gscale, drop_page_bg=False)
    finished = builder.build()
    return pack_group(finished, box, name, transform, builder, emf.warnings)


def pack_group(children, box, name, transform, builder, warnings):
    if not children:
        raise ValueError('%s: no shapes generated' % name)
    x, y, w, h = map(int, box)
    gid = builder.nid + 1
    xml = ('<p:grpSp %s><p:nvGrpSpPr><p:cNvPr id="%d" name="%s"/>'
           '<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>'
           '<a:xfrm%s><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/>'
           '<a:chOff x="%d" y="%d"/><a:chExt cx="%d" cy="%d"/>'
           '</a:xfrm></p:grpSpPr>%s</p:grpSp>' %
           (DECL, gid, pp.xml_attr(name + ' (vector)'), transform, x, y, w, h,
            x, y, w, h, ''.join(children)))
    return etree.fromstring(xml.encode('utf-8')), gid + 1, {'name': name, 'warnings': warnings, 'stats': builder.stats}


def build_svg_group(pkg, part, relx, data, box, name, next_id, crop, transform, gs, allow_warnings):
    from svg_to_pptx import _length, Builder, svg_parse
    doc = svg_parse.parse(data)
    if any(crop) or not math.isclose(*gs, rel_tol=1e-8):
        raise ValueError('cropped SVG picture or nonuniform parent group is not supported: ' + name)
    if doc.warnings:
        raise ValueError('unsupported embedded SVG: ' + str(doc.warnings))
    x, y, w, h = box
    x0,y0,x1,y1 = doc.frame_px
    fw,fh=x1-x0,y1-y0
    iw,ih=_length(doc.root.get('width'), fw),_length(doc.root.get('height'), fh)
    if not math.isclose(w/h, iw/ih, rel_tol=1e-5):
        raise ValueError('stretched SVG picture unsupported: ' + name)
    ar = (doc.root.get('preserveAspectRatio') or 'xMidYMid meet').strip()
    if ar not in ('none', 'xMidYMid meet', 'xMidYMid'):
        raise ValueError('unsupported SVG preserveAspectRatio: ' + ar)
    if ar != 'none':
        k = min(w/fw, h/fh)
        paint = (x+(w-fw*k)/2, y+(h-fh*k)/2, fw*k, fh*k)
    else:
        paint = box
    def media(png):
        target = pkg.new_media(png, 'png')
        return pkg.add_rel(relx, 'image', '../media/' + target.rsplit('/', 1)[-1])
    builder=Builder(doc, paint, name=name, id_start=next_id, media_cb=media, gscale=gs, drop_page_bg=False)
    return pack_group(builder.build(), box, name, transform, builder, doc.warnings)


def convert_slide(pkg, part, allow_warnings, report, ole_preview=False):
    root = etree.fromstring(pkg.parts[part])
    relx = pkg.rels(part)
    if root.xpath('.//mc:AlternateContent[.//p:pic or .//p:graphicFrame or .//p:oleObj]', namespaces=NS):
        raise ValueError('alternate picture branch unsupported; supply source SVG/EMF: ' + part)
    if root.find('.//p:oleObj', NS) is not None and not ole_preview:
        raise ValueError('OLE is not an ordinary picture; --ole-preview permits supported static Origin previews only')
    rels = {r.get('Id'): r for r in relx}
    nid = max([int(e.get('id')) for e in root.iter(pp.q('p:cNvPr')) if e.get('id', '').isdigit()] + [1]) + 1

    def visit(parent, gs=(1., 1.)):
        nonlocal nid
        for el in list(parent):
            tag = etree.QName(el).localname
            if tag == 'grpSp':
                xf = el.find('p:grpSpPr/a:xfrm', NS)
                ext = xf.find('a:ext', NS) if xf is not None else None
                ch = xf.find('a:chExt', NS) if xf is not None else None
                if ext is not None and ch is not None and int(ch.get('cx')) and int(ch.get('cy')):
                    visit(el, (gs[0] * int(ext.get('cx')) / int(ch.get('cx')),
                               gs[1] * int(ext.get('cy')) / int(ch.get('cy'))))
                else:
                    visit(el, gs)
                continue
            original = el
            ole = el.find('.//p:oleObj', NS)
            if ole is not None:
                # Render the cached vector preview, not the OLE's active project/data.
                if (tag != 'graphicFrame' or len(el.findall('.//p:oleObj', NS)) != 1
                        or el.find('a:graphic/a:graphicData/p:oleObj', NS) is not ole
                        or not re.fullmatch(r'Origin\d*\.Graph(?:\.\d+)?', ole.get('progId',''), re.I)
                        or ole.get('showAsIcon','0') not in ('0','false')
                        or ole.find('p:embed', NS) is None or len(ole.findall('p:pic', NS)) != 1):
                    raise ValueError('unsupported OLE container (requires one embedded Origin vector preview)')
                objrel = rels.get(ole.get(pp.RID))
                if objrel is None or not objrel.get('Type','').endswith('/oleObject') or objrel.get('TargetMode') == 'External' or pkg.target(part,objrel.get('Target')) not in pkg.parts:
                    raise ValueError('unresolved/external Origin OLE object')
                el = ole.find('p:pic', NS)
            elif tag != 'pic':
                continue
            blip = el.find('p:blipFill/a:blip', NS)
            if blip is None:
                raise ValueError('picture lacks an image relationship')
            svgs = blip.findall('a:extLst/a:ext/asvg:svgBlip', NS)
            if len(svgs) > 1:
                raise ValueError('multiple embedded SVGs on one picture')
            rel = rels.get((svgs[0] if svgs else blip).get(R))
            if rel is None or rel.get('TargetMode') == 'External':
                raise ValueError('external or unresolved picture is not supported')
            target = pkg.target(part, rel.get('Target'))
            if target not in pkg.parts:
                raise ValueError('missing picture part: ' + target)
            kind = pp.media_kind(pkg.parts[target])
            if svgs and kind != 'svg':
                raise ValueError('SVG picture relationship does not target an SVG: ' + target)
            if kind == 'wmf':
                raise ValueError('embedded WMF unsupported; supply SVG or EMF')
            if kind not in ('emf','svg'):
                if ole is not None:
                    raise ValueError('Origin preview must be a vector EMF/SVG, not a raster thumbnail')
                continue
            xf = el.find('p:spPr/a:xfrm', NS)
            if xf is None or xf.find('a:off', NS) is None or xf.find('a:ext', NS) is None:
                raise ValueError('EMF picture lacks transform: ' + target)
            # Picture effects, image modifiers, tiled fills and non-rectangular masks
            # cannot be represented faithfully by this converter.
            sppr = el.find('p:spPr', NS)
            geom = sppr.find('a:prstGeom', NS)
            plain_tags = {pp.q('a:xfrm'), pp.q('a:prstGeom'), pp.q('a:noFill')}
            if any(k.tag not in plain_tags for k in sppr) or el.find('p:style', NS) is not None:
                raise ValueError('picture border/effect/style unsupported: ' + target)
            # Do not discard a bitmap effect alongside the standard SVG fallback extension.
            extensions = blip.xpath('./a:extLst/a:ext/*', namespaces=NS)
            if any(k.tag != pp.q('a:extLst') for k in blip) or any(k.tag not in (pp.q('asvg:svgBlip'),pp.q('a14:useLocalDpi')) for k in extensions):
                raise ValueError('unsupported picture modifier: ' + target)
            fr = el.find('p:blipFill/a:stretch/a:fillRect', NS)
            if (geom is not None and geom.get('prst') != 'rect') or el.find('p:blipFill/a:tile', NS) is not None or fr is None or any(int(v) for v in fr.attrib.values()):
                raise ValueError('unsupported picture tiling, fill rectangle or mask: ' + target)
            if ole is not None:
                frame_xf = original.find('p:xfrm', NS)
                if frame_xf is None or frame_xf.attrib or xf.attrib:
                    raise ValueError('unsupported or missing OLE preview transform')
                for child, keys in [('off',('x','y')), ('ext', ('cx','cy'))]:
                    fv, pv = frame_xf.find('a:'+child, NS), xf.find('a:'+child, NS)
                    if fv is None or pv is None or any(int(fv.get(k)) != int(pv.get(k)) for k in keys):
                        raise ValueError('OLE frame and preview placement do not match')
            off, ext = xf.find('a:off', NS), xf.find('a:ext', NS)
            box = tuple(int(v) for v in (off.get('x'), off.get('y'), ext.get('cx'), ext.get('cy')))
            src = el.find('p:blipFill/a:srcRect', NS)
            crop = tuple(int(src.get(k, '0')) / 100000 for k in ('l', 't', 'r', 'b')) if src is not None else (0, 0, 0, 0)
            transform = ''.join(' %s="%s"' % (k, xf.get(k)) for k in ('rot', 'flipH', 'flipV') if xf.get(k) is not None)
            nv = (original.find('p:nvGraphicFramePr/p:cNvPr', NS) if ole is not None else el.find('p:nvPicPr/p:cNvPr', NS))
            name = nv.get('name', kind.upper()) if nv is not None else kind.upper()
            make_group = build_group if kind == 'emf' else build_svg_group
            group, nid, item = make_group(pkg, part, relx, pkg.parts[target], box, name, nid, crop, transform, gs, allow_warnings)
            if nv is not None:
                # Keep the picture's original shape id, alt text and hyperlink children.
                nv_parent = group.find('p:nvGrpSpPr', NS)
                nv_parent.replace(nv_parent[0], nv)
            item.update(slide=part, media=target, kind=kind)
            if ole is not None:
                item.update(source='Origin OLE cached preview only', live_ole=False)
            report.append(item)
            parent.replace(original, group)
    tree = root.find('p:cSld/p:spTree', NS)
    if tree is None:
        raise ValueError('slide has no shape tree: ' + part)
    visit(tree)
    pkg.parts[part] = pp.tostring(root)
    pkg.put_rels(part, relx)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('input', type=Path)
    ap.add_argument('output', type=Path)
    ap.add_argument('--report', type=Path)
    ap.add_argument('--ole-preview', action='store_true', help='replace simple Origin OLE frames by their static EMF/SVG preview (no live data/activation in the output group)')
    ap.add_argument('--allow-warnings', action='store_true', help='legacy compatibility; unsupported records still fail')
    a = ap.parse_args()
    paths = [a.input.resolve(), a.output.resolve()] + ([a.report.resolve()] if a.report else [])
    if len(set(paths)) != len(paths) or a.output.exists() or (a.report and a.report.exists()):
        ap.error('input, output and report must be distinct; output/report must not exist')
    report = []
    if a.input.suffix.lower() == '.emf':
        data = a.input.read_bytes()
        emf = emf_parse.parse(data)
        x0, y0, x1, y1 = emf.frame
        w, h = int((x1 - x0) * 360), int((y1 - y0) * 360)
        if w <= 0 or h <= 0:
            raise ValueError('invalid EMF frame')
        pkg = pp.new_deck(*pp.house_canvas(w, h))
        part = pkg.slide_parts()[0]
        relx = pkg.rels(part)
        group, _, item = build_group(pkg, part, relx, data, (0, 0, w, h), a.input.stem, 2, allow_warnings=a.allow_warnings)
        root = etree.fromstring(pkg.parts[part])
        root.find('p:cSld/p:spTree', NS).append(group)
        pkg.parts[part] = pp.tostring(root)
        pkg.put_rels(part, relx)
        report.append(item)
    elif a.input.suffix.lower() == '.pptx':
        pkg = pp.Package(a.input)
        for part in pkg.slide_parts():
            convert_slide(pkg, part, a.allow_warnings, report, a.ole_preview)
        if not report:
            raise ValueError('no supported embedded vector pictures found')
    else:
        ap.error('input must be .emf or .pptx')
    locks = pp.strip_nogrp(pkg)
    print('Group locks removed:', locks)
    # Retain old media/relationships rather than removing possibly shared parts.
    # Exclusive create prevents accidental overwriting, including races.
    with a.output.open('xb') as f:
        pkg.save(f)
    if a.report:
        with a.report.open('x', encoding='utf-8') as f:
            json.dump(report, f, ensure_ascii=False, indent=2)
    print('Converted %d vector picture(s); output: %s' % (len(report), a.output))
    for item in report:
        print(item['name'], item['stats'], item['warnings'])


if __name__ == '__main__':
    main()
