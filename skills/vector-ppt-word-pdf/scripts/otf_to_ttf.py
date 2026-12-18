"""Convert CFF-flavoured OpenType fonts (.otf) to TrueType outlines (.ttf) with fontTools (cu2qu, max error 1 unit),
keeping every other table (MATH, GSUB, GPOS, kern, names) and glyph order unchanged; advance widths are kept and
left side bearings are set to each outline's xMin as TrueType requires. Optionally rename the family for
side-by-side tests (pass the new name; '-' keeps the name, which is what the installed replacement needs).
Word's PDF export embeds TrueType fonts but not CFF ones. Writes new files only; installing them is a separate step
(install_fonts_hkcu.ps1). Keep the .otf files: they are the originals.
Usage: python otf_to_ttf.py <out_dir> <old family> <new family or -> <font.otf> [...]
e.g.   python otf_to_ttf.py "./Fonts/Graphik/TrueType" Graphik - ./Fonts/Graphik/*.otf
"""
import io
import os
import sys
import tempfile
from pathlib import Path

from fontTools.pens.cu2quPen import Cu2QuPen
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTFont, newTable
from fontTools.ttLib.tables._g_a_s_p import GASP_SYMMETRIC_GRIDFIT, GASP_SYMMETRIC_SMOOTHING, GASP_DOGRAY, GASP_GRIDFIT


def otf_to_ttf(font, max_err=1.0):
    order = font.getGlyphOrder()
    glyph_set = font.getGlyphSet()
    glyf = newTable("glyf")
    glyf.glyphOrder = order
    glyf.glyphs = {}
    for name in order:
        tt_pen = TTGlyphPen(glyph_set)
        glyph_set[name].draw(Cu2QuPen(tt_pen, max_err, reverse_direction=True))
        glyf[name] = tt_pen.glyph()
    font["loca"] = newTable("loca")
    font["glyf"] = glyf
    # TrueType rasterisers place a glyph by its hmtx left side bearing; CFF ignores it. Some CFF fonts carry
    # left side bearings that differ from the outline's xMin, which would shift those glyphs. Set lsb = xMin
    # (advance widths unchanged) so every glyph sits exactly where the CFF outline put it.
    hmtx = font["hmtx"].metrics
    for name in order:
        g = glyf[name]
        g.recalcBounds(glyf)
        adv = hmtx[name][0]
        hmtx[name] = (adv, g.xMin if getattr(g, "numberOfContours", 0) != 0 and hasattr(g, "xMin") else 0)
    maxp = newTable("maxp")
    maxp.tableVersion = 0x00010000
    for k in ("maxZones",):
        setattr(maxp, k, 1)
    for k in ("maxTwilightPoints", "maxStorage", "maxFunctionDefs", "maxInstructionDefs", "maxStackElements",
              "maxSizeOfInstructions", "maxComponentElements"):
        setattr(maxp, k, 0)
    font["maxp"] = maxp
    post = font["post"]
    post.formatType = 2.0
    post.extraNames = []
    post.mapping = {}
    post.glyphOrder = order
    font["head"].glyphDataFormat = 0
    del font["CFF "]
    if "VORG" in font:
        del font["VORG"]
    gasp = newTable("gasp")
    gasp.gaspRange = {0xFFFF: GASP_GRIDFIT | GASP_DOGRAY | GASP_SYMMETRIC_GRIDFIT | GASP_SYMMETRIC_SMOOTHING}
    font["gasp"] = gasp
    font.sfntVersion = "\x00\x01\x00\x00"


def rename(font, old, new):
    # Font identifiers only. Never rewrite copyright, trademark, licence, or attribution.
    for rec in font["name"].names:
        if rec.nameID not in {1, 3, 4, 6, 16, 18, 21, 25}:
            continue
        s = rec.toUnicode()
        compact = rec.nameID in {6, 25}
        replacement = new.replace(' ', '') if compact else new
        if old in s:
            rec.string = s.replace(old, replacement).encode(rec.getEncoding())
        elif old.replace(' ', '') in s:
            rec.string = s.replace(old.replace(' ', ''), new.replace(' ', '')).encode(rec.getEncoding())


def main(out_dir, old, new, *paths):
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    if not paths or not old.strip() or not new.strip():
        raise ValueError('supply the source family, destination family and at least one OTF')
    jobs = [(Path(p).resolve(strict=True), out / (Path(p).stem + '.ttf')) for p in paths]
    dests = [dst.resolve() for _, dst in jobs]
    if len(set(dests)) != len(dests) or set(dests).intersection(src for src, _ in jobs):
        raise ValueError('colliding input/output paths')
    for dst in dests:
        if dst.exists() or dst.is_symlink():
            raise FileExistsError(dst)
    # Convert and re-open every font before publishing anything. A same-volume hard link is
    # atomic and cannot overwrite an existing name, even in a race after preflight.
    with tempfile.TemporaryDirectory(dir=out) as tmp:
        staged = []
        for src, dst in jobs:
            with TTFont(src) as font:
                if 'CFF ' not in font or 'fvar' in font:
                    raise ValueError(f'expected a static CFF font: {src}')
                fs_type = font['OS/2'].fsType
                glyphs = font.getGlyphOrder()[:]
                otf_to_ttf(font)
                if new != '-':
                    rename(font, old, new)
                staged_file = Path(tmp) / dst.name
                font.save(staged_file)
            with TTFont(staged_file) as chk:
                if ('glyf' not in chk or chk.getGlyphOrder() != glyphs or chk['OS/2'].fsType != fs_type):
                    raise ValueError(f'conversion check failed: {src}')
                if new != '-' and not any(new in (chk['name'].getDebugName(i) or '') for i in (1, 16)):
                    raise ValueError(f'renamed family not found: {src}')
            staged.append((staged_file, dst))
        published = []
        try:
            for tmpfile, dst in staged:
                os.link(tmpfile, dst)
                published.append((tmpfile, dst))
        except BaseException:
            for tmpfile, dst in reversed(published):
                if dst.exists() and tmpfile.samefile(dst):
                    dst.unlink()
            raise
    for src, dst in jobs:
        print(f'{src.name} -> {dst} (outline, glyph order and embedding flags verified; not installed)')


if __name__ == "__main__":
    main(*sys.argv[1:])
