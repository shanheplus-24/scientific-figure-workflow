"""Change only the selected characters in ordinary DrawingML runs of one slide part.
Usage: ppt_symbol_font.py in.pptx NEW.pptx slide-number-in-presentation chars family expected-count
Field runs are never split; a requested character there is an unsupported input.
"""
import re
import sys
import zipfile
from copy import deepcopy
from lxml import etree as E
from _cd_outputs import outputs
from _cd_slides import slide_order

A = '{http://schemas.openxmlformats.org/drawingml/2006/main}'
SPACE = '{http://www.w3.org/XML/1998/namespace}space'


def split_runs(xml, chars, font):
    if not chars or not font.strip():
        raise ValueError('empty character set or font')
    root = E.fromstring(xml.encode('utf-8') if isinstance(xml, str) else xml)
    texts = lambda: ''.join(t.text or '' for t in root.iter(A+'t'))
    before = texts()
    count = verified = 0
    for t in list(root.iter(A+'t')):
        val = t.text or ''
        if not any(c in chars for c in val):
            continue
        run = t.getparent()
        if (run.tag != A+'r' or len(run.findall(A+'t')) != 1 or len(run.findall(A+'rPr')) > 1
                or any(e.tag not in (A+'rPr', A+'t') for e in run) or len(t)):
            raise ValueError('unverified: not an ordinary one-text DrawingML run')
        for i, part in enumerate(re.split(f'([{re.escape(chars)}])', val)):
            if not part:
                continue
            new = deepcopy(run)
            new.tail = None
            nt = new.find(A+'t'); nt.text = part
            if part != part.strip():
                nt.set(SPACE, 'preserve')
            if i % 2:
                count += 1
                pr = new.find(A+'rPr')
                if pr is None:
                    pr = E.Element(A+'rPr'); new.insert(0, pr)
                # CT_TextCharacterProperties: latin/ea/cs/sym precede hyperlinks and extensions.
                for tag in ('latin', 'ea', 'cs', 'sym'):
                    nodes = pr.findall(A+tag)
                    if len(nodes) > 1:
                        raise ValueError('duplicate font selector')
                    el = nodes[0] if nodes else E.Element(A+tag)
                    if not nodes:
                        later = ('latin','ea','cs','sym','hlinkClick','hlinkMouseOver','rtl','extLst')
                        idx = next((j for j,e in enumerate(pr) if e.tag in [A+k for k in later[later.index(tag)+1:]]), len(pr))
                        pr.insert(idx, el)
                    el.set('typeface', font)
                verified += all(pr.find(A+k).get('typeface') == font for k in ('latin','ea','cs','sym'))
            run.addprevious(new)
        run.getprevious().tail = run.tail
        run.getparent().remove(run)
    if before != texts() or count != sum(c in chars for c in before) or count != verified:
        raise ValueError('text sequence or target count changed')
    return E.tostring(root, encoding='unicode'), count


def main(src, dst, slide, chars, font, expected):
    if int(slide)<1: raise ValueError('slide number must be positive')
    with outputs(dst) as (tmp,), zipfile.ZipFile(src) as zin:
        part=slide_order(zin)[int(slide)-1]
        if len(set(zin.namelist())) != len(zin.namelist()):
            raise ValueError('duplicate ZIP part')
        xml, count = split_runs(zin.read(part), chars, font)
        if count != int(expected):
            raise ValueError(f'{count} target characters, expected {expected}')
        with zipfile.ZipFile(tmp, 'x') as zout:
            for item in zin.infolist():
                zout.writestr(item, xml.encode('utf-8') if item.filename == part else zin.read(item))
    print(f'{part}: {count} target characters; full text sequence unchanged')


if __name__ == '__main__':
    main(*sys.argv[1:])
