"""Render a private copy of a PPTX with PowerPoint. Never overwrite or call Application.Quit().

Usage: render_pptx.py deck.pptx out_dir [--slides 1,3] [--dpi 600 | --width 4000]
       [--name 's{n:02d}.png'] [--pdf out.pdf]
PowerPoint writes only in private staging directories on the respective destination volumes.
"""
import argparse
import math
import os
import re
import shutil
import string
import tempfile
import time
import zipfile
from contextlib import ExitStack
from pathlib import Path, PureWindowsPath
from xml.etree import ElementTree as ET

BUSY = {-2147418111, -2147417846}
P = '{http://schemas.openxmlformats.org/presentationml/2006/main}'


def _retry(fn, timeout):
    import comtypes
    deadline = time.monotonic() + timeout
    while True:
        try:
            return fn()
        except (comtypes.COMError, OSError) as e:
            code = getattr(e, 'hresult', None)
            if code is None and e.args and isinstance(e.args[0], int):
                code = e.args[0]
            if code not in BUSY or time.monotonic() >= deadline:
                raise
            time.sleep(1)


def _filename(value, suffix):
    p = PureWindowsPath(value)
    if (not value or p.name != value or p.suffix.lower() != suffix or p.drive or
            value[-1] in '. ' or re.search(r'[<>:"/\\|?*\x00-\x1f]', value) or
            re.fullmatch(r'(?i:CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|(?:COM|LPT)[1-9¹²³])', value.split('.')[0].rstrip()) or
            len(value) > 240):
        raise ValueError('unsafe output name (one plain filename required): ' + value)
    return value


def _plan(deck, out_dir, slides, name, pdf):
    with zipfile.ZipFile(deck) as z:
        pres = ET.fromstring(z.read('ppt/presentation.xml'))
        count = len(pres.findall(P+'sldIdLst/'+P+'sldId'))
    want = list(range(1, count+1)) if slides is None else list(slides)
    if not want or len(set(want)) != len(want) or any(type(k) is not int or not 1 <= k <= count for k in want):
        raise ValueError('empty, repeated or out-of-range slide selection')
    for _, field, spec, conv in string.Formatter().parse(name):
        if field is not None and (field != 'n' or conv or not re.fullmatch(r'(?:0?[1-9][0-9]?)?d?', spec)):
            raise ValueError('output template supports only the slide number {n} or {n:02d}')
    targets = [out_dir/_filename(name.format(n=k), '.png') for k in want]
    if pdf is not None:
        p = Path(pdf)
        targets.append(p.parent.resolve()/_filename(p.name, '.pdf'))
    paths = [deck, *targets]
    if len({str(p).casefold() for p in paths}) != len(paths) or any(os.path.lexists(t) for t in targets):
        raise FileExistsError('source and all outputs must be distinct; output already exists or collides')
    return count, want, targets


def _render_stage(copy, want, staged, dpi, width, retry_s, count):
    # Imported only after all structural and destination checks pass.
    import comtypes
    import comtypes.client as cc
    from PIL import Image
    comtypes.CoInitialize()
    app = pres = None
    try:
        app = _retry(lambda: cc.CreateObject('PowerPoint.Application'), retry_s)
        pres = _retry(lambda: app.Presentations.Open(str(copy), True, False, False), retry_s)
        if _retry(lambda: pres.Slides.Count, retry_s) != count:
            raise ValueError('slide count changed between preflight and export')
        w = _retry(lambda: pres.PageSetup.SlideWidth, retry_s)
        h = _retry(lambda: pres.PageSetup.SlideHeight, retry_s)
        pw = width if width is not None else round(w / 72 * dpi)
        ph = round(pw * h / w)
        if min(pw, ph) <= 0:
            raise ValueError('invalid render dimensions')
        for page, dest in zip(want, staged):
            _retry(lambda: pres.Slides.Item(page).Export(str(dest), 'PNG', pw, ph), retry_s)
            with Image.open(dest) as im:
                if im.format != 'PNG' or im.size != (pw, ph):
                    raise ValueError('unexpected PNG format or dimensions')
                im.verify()
        if len(staged) > len(want):
            pdf = staged[-1]
            _retry(lambda: pres.SaveAs(str(pdf), 32), retry_s)
            with pdf.open('rb') as f:
                if not f.read(5) == b'%PDF-':
                    raise ValueError('PowerPoint did not export a PDF')
                f.seek(max(0,pdf.stat().st_size-1024))
                if b'%%EOF' not in f.read():
                    raise ValueError('incomplete PDF export')
    finally:
        try:
            if pres is not None:
                _retry(pres.Close, retry_s)
        finally:
            del pres, app
            comtypes.CoUninitialize()


def _publish(src, dest):
    # On Windows rename is exclusive; same-volume staging avoids copy fallbacks.
    # POSIX rename replaces an existing file, whereas hard link fails with EEXIST.
    if os.name == 'nt':
        os.rename(src, dest)
    else:
        os.link(src, dest)


def render(deck, out_dir, slides=None, dpi=600, width=None, name='s{n:02d}.png', pdf=None, retry_s=120):
    deck = Path(deck).resolve(strict=True)
    if deck.suffix.lower() != '.pptx' or not deck.is_file():
        raise ValueError('expected an existing .pptx source file')
    if not math.isfinite(dpi) or dpi <= 0 or (width is not None and (type(width) is not int or width <= 0)) or not math.isfinite(retry_s) or retry_s < 0:
        raise ValueError('invalid DPI, width or retry interval')
    out_dir = Path(out_dir).resolve()
    count, want, targets = _plan(deck, out_dir, slides, name, pdf)
    with ExitStack() as cleanup:
        folders = {}
        for parent in dict.fromkeys(t.parent for t in targets):
            parent.mkdir(parents=True, exist_ok=True)
            folders[parent] = Path(cleanup.enter_context(tempfile.TemporaryDirectory(prefix='ppt_render_', dir=parent)))
        copy = folders[out_dir]/'private_input.pptx'
        shutil.copyfile(deck, copy)
        staged = [folders[t.parent]/('export_%03d%s' % (n,t.suffix)) for n,t in enumerate(targets)]
        _render_stage(copy, want, staged, dpi, width, retry_s, count)
        published = []
        try:
            for src, dest in zip(staged, targets):
                identity = src.stat()
                if not identity.st_size:
                    raise ValueError('empty staged export')
                _publish(src, dest)
                published.append((dest, identity))
        except BaseException:
            for dest, identity in reversed(published):
                if dest.exists() and os.path.samestat(dest.stat(), identity):
                    dest.unlink()
            raise
    return targets[:len(want)]


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('deck')
    ap.add_argument('out_dir')
    ap.add_argument('--slides', default='')
    ap.add_argument('--dpi', type=float, default=600)
    ap.add_argument('--width', type=int)
    ap.add_argument('--name', default='s{n:02d}.png')
    ap.add_argument('--pdf')
    ap.add_argument('--retry-s', type=float, default=120)
    a = ap.parse_args()
    slides = [int(v) for v in a.slides.split(',')] if a.slides else None
    for f in render(a.deck,a.out_dir,slides,a.dpi,a.width,a.name,a.pdf,a.retry_s):
        print(f)


if __name__ == '__main__':
    main()
