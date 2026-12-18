"""Measure where PowerPoint draws text inside a zero-inset text box, to check fontinfo's placement model.

Builds a one-slide deck with a text box "HHHH" (and a superscript / subscript run) per font at --pt, renders it with
PowerPoint (render_pptx.py: own copy, read-only, never Quit) and measures, per font:
  * first baseline below the box top, in em (bottom of the 'H' stems), against fontinfo's ppt_baseline_em();
  * left edge of the first 'H' against the box left + the glyph's left side bearing;
  * the rendered size and raise / drop of baseline="30000" / "-25000" runs (from the cap heights).
Run it once per new house font; the dml_build text placement relies on these numbers.

Usage: python calibrate_ppt_text.py <work_dir> [--fonts "Arial,Times New Roman,Calibri"] [--pt 40] [--dpi 600]
"""
import argparse
import sys
from pathlib import Path

import numpy as np
from PIL import Image

sys.path.insert(0, str(Path(__file__).resolve().parent))
import fontinfo  # noqa: E402
from pptx_package import NSDECL, EMU_PER_PT, append_to_slide, new_deck, xml_attr  # noqa: E402
from render_pptx import render  # noqa: E402


def run(face, sz, text, base=None):
    b = ' baseline="%d"' % base if base else ""
    f = xml_attr(face)
    return ('<a:r><a:rPr lang="en-US" sz="%d" b="0"%s dirty="0"><a:solidFill><a:srgbClr val="000000"/></a:solidFill>'
            '<a:latin typeface="%s"/><a:ea typeface="%s"/><a:cs typeface="%s"/></a:rPr><a:t>%s</a:t></a:r>') % (sz, b, f, f, f, text)


def box(sid, x, y, w, h, runs):
    return ('<p:sp %s><p:nvSpPr><p:cNvPr id="%d" name="Text %d"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>'
            '<p:spPr><a:xfrm><a:off x="%d" y="%d"/><a:ext cx="%d" cy="%d"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>'
            '<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" rtlCol="0"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
            '<a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPts val="0"/></a:spcBef><a:spcAft><a:spcPts val="0"/></a:spcAft></a:pPr>'
            '%s</a:p></p:txBody></p:sp>') % (NSDECL, sid, sid, x, y, w, h, "".join(runs))


def dark_rows_cols(a, x0, y0, x1, y1):
    sub = a[y0:y1, x0:x1] < 128
    rows = np.nonzero(sub.any(axis=1))[0]
    cols = np.nonzero(sub.any(axis=0))[0]
    return rows, cols


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("work")
    ap.add_argument("--fonts", default="Arial,Times New Roman,Calibri,Segoe UI")
    ap.add_argument("--pt", type=float, default=40.0)
    ap.add_argument("--dpi", type=float, default=600.0)
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    work = Path(a.work)
    work.mkdir(parents=True, exist_ok=True)
    fonts = [f.strip() for f in a.fonts.split(",") if f.strip()]
    em = a.pt * EMU_PER_PT
    row = 2.4 * em
    x0 = 1.0 * em
    W = int(16 * em)
    H = int(row * len(fonts) + 2 * em)
    pkg = new_deck(W, H, 1)
    slide = pkg.slide_parts()[0]
    frags, layout = [], []
    sz = int(round(a.pt * 100))
    for k, f in enumerate(fonts):
        y = int(1.0 * em + k * row)
        frags.append(box(10 + 2 * k, int(x0), y, int(6 * em), int(1.2 * em), [run(f, sz, "HHHH")]))
        frags.append(box(11 + 2 * k, int(x0 + 7 * em), y, int(8 * em), int(1.2 * em),
                         [run(f, sz, "H"), run(f, sz, "H", 30000), run(f, sz, "H"), run(f, sz, "H", -25000)]))
        layout.append((f, y))
    append_to_slide(pkg, slide, frags)
    deck = work / "calib.pptx"
    pkg.save(deck)
    png = render(deck, work, [1], a.dpi, name="calib_s{n:02d}.png")[0]
    im = np.asarray(Image.open(png).convert("L")).astype(int)
    k_px = im.shape[1] / W  # px per EMU
    print("font                    baseline em (measured / model)   left px (measured / bearing)   sup size, raise | sub size, drop (em of base)")
    for f, y in layout:
        ff = fontinfo.face(f)
        X0, Y0 = int(x0 * k_px), int(y * k_px)
        X1, Y1 = int((x0 + 6 * em) * k_px), int((y + 1.6 * em) * k_px)
        rows, cols = dark_rows_cols(im, X0, Y0 - 5, X1, Y1)
        if not len(rows):
            print(f"{f:24s} nothing drawn")
            continue
        base_px = Y0 - 5 + rows.max() + 1
        top_px = Y0 - 5 + rows.min()
        base_em = (base_px - y * k_px) / (em * k_px)
        cap_px = base_px - top_px
        g = ff._cmap.get(ord("H"))
        lsb_em = ff._f["hmtx"][g][1] / ff.upm if g is not None else 0.0
        left_meas = X0 + cols.min() - x0 * k_px
        # second box: H H^sup H H_sub -> find the 4 glyph blobs by column gaps
        bx0, bx1 = int((x0 + 7 * em) * k_px), int((x0 + 15 * em) * k_px)
        sub = im[Y0 - int(0.8 * em * k_px):Y1 + int(0.4 * em * k_px), bx0:bx1] < 128
        colmask = sub.any(axis=0)
        blobs, cur = [], None
        for i, v in enumerate(colmask):
            if v and cur is None:
                cur = i
            if not v and cur is not None:
                blobs.append((cur, i))
                cur = None
        if cur is not None:
            blobs.append((cur, len(colmask)))
        info = ""
        if len(blobs) >= 4:
            def vert(b):
                rr = np.nonzero(sub[:, b[0]:b[1]].any(axis=1))[0]
                return rr.min(), rr.max() + 1
            t0, b0 = vert(blobs[0])
            t1, b1 = vert(blobs[1])
            t3, b3 = vert(blobs[3])
            hb = (b0 - t0)
            info = "%.3f, %+.3f | %.3f, %+.3f" % ((b1 - t1) / hb, (b0 - b1) / (em * k_px), (b3 - t3) / hb, (b0 - b3) / (em * k_px))
        print(f"{f:24s} {base_em:.4f} / {ff.ppt_baseline_em():.4f}  (found={ff.found})      {left_meas:6.1f} / {lsb_em * em * k_px:6.1f}"
              f"        cap {cap_px / (em * k_px):.3f} em   {info}")


if __name__ == "__main__":
    main()
