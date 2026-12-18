"""Installed-font lookup and metrics for the vectorizer (Windows font registry, fonts read with fontTools).

Used to place text the way GDI, SVG renderers and PowerPoint do:
  * cell ascent / descent (OS/2 usWinAscent / usWinDescent, as GDI uses them for LOGFONT cell heights and for
    TA_TOP / TA_BOTTOM alignment);
  * advance width of a string (hmtx through the best cmap; kerning ignored);
  * whether a family name is already a heavy face ("Graphik Semibold" with weight 600 must not get b="1" on top);
  * glyph index -> character, for EMF text written with ETO_GLYPH_INDEX (GDI+ / EMF+ dual files);
  * where PowerPoint puts the first baseline in a text box with zero insets and 100 % line spacing
    (ppt_baseline_em, calibrated with PowerPoint renders, see calibrate_ppt_text.py).
Families that are not installed fall back to Arial metrics and are listed by missing(); PowerPoint will substitute
them too, so the report shows them.

Command line:  python fontinfo.py "<family>" [--bold] [--italic] [--text "sample"]
"""
import argparse
import os
import sys
import winreg
from functools import lru_cache

from fontTools.ttLib import TTCollection, TTFont

FONT_DIR = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
REG_KEYS = [(winreg.HKEY_LOCAL_MACHINE, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts"),
            (winreg.HKEY_CURRENT_USER, r"SOFTWARE\Microsoft\Windows NT\CurrentVersion\Fonts")]
FALLBACK_FAMILY = "Arial"
HEAVY_WORDS = ("semibold", "demibold", "bold", "black", "heavy", "extrabold", "ultrabold")
_MISSING = set()


def _registry_fonts():
    out = []
    for hive, key in REG_KEYS:
        try:
            k = winreg.OpenKey(hive, key)
        except OSError:
            continue
        i = 0
        while True:
            try:
                name, data, _ = winreg.EnumValue(k, i)
            except OSError:
                break
            i += 1
            if not isinstance(data, str):
                continue
            path = data if os.path.isabs(data) else os.path.join(FONT_DIR, data)
            if path.lower().endswith((".ttf", ".otf", ".ttc", ".otc")) and os.path.isfile(path):
                disp = name.split(" (")[0].strip()
                out.append((disp, path))
    return out


@lru_cache(maxsize=None)
def _faces_in(path):
    """[(index, id1 family, id2 subfamily, id16 family, id4 full, weight, italic)] of a font file."""
    res = []
    try:
        fonts = TTCollection(path, lazy=True).fonts if path.lower().endswith((".ttc", ".otc")) else [TTFont(path, lazy=True)]
    except Exception:
        return res
    for i, f in enumerate(fonts):
        try:
            nm = f["name"]
            g = lambda n: (nm.getDebugName(n) or "")
            os2 = f["OS/2"] if "OS/2" in f else None
            weight = os2.usWeightClass if os2 is not None else 400
            italic = bool(os2.fsSelection & 1) if os2 is not None else bool(f["head"].macStyle & 2)
            res.append((i, g(1), g(2), g(16), g(4), weight, italic))
        except Exception:
            continue
    for font in fonts:
        font.close()
    return res


@lru_cache(maxsize=1)
def _all_fonts():
    return _registry_fonts()


def _candidates(family):
    fam = family.lower().strip()
    first = fam.split()[0] if fam.split() else fam
    cands = [(d, p) for d, p in _all_fonts() if first in d.lower()]
    return cands


def _match(family, bold, italic, cands):
    fam = family.lower().strip()
    best = None
    for disp, path in cands:
        for idx, f1, f2, f16, f4, weight, it in _faces_in(path):
            names = [f1.lower(), f16.lower(), f4.lower()]
            if fam not in names:
                continue
            score = (names.index(fam), 0 if it == italic else 1, abs((700 if bold else 400) - weight))
            if best is None or score < best[0]:
                best = (score, path, idx, f1, weight, it)
    return best


class FontFace:
    def __init__(self, family, path, index, found, weight, italic):
        self.family, self.path, self.index, self.found = family, path, index, found
        self.weight, self.italic = weight, italic
        f = TTFont(path, fontNumber=index, lazy=True)
        self._glyph_order = f.getGlyphOrder()
        self.upm = f["head"].unitsPerEm
        os2 = f["OS/2"] if "OS/2" in f else None
        hh = f["hhea"]
        if os2 is not None and (os2.usWinAscent or os2.usWinDescent):
            self.ascent, self.descent = os2.usWinAscent / self.upm, os2.usWinDescent / self.upm
        else:
            self.ascent, self.descent = hh.ascent / self.upm, abs(hh.descent) / self.upm
        self.hhea_ascent, self.hhea_descent = hh.ascent / self.upm, abs(hh.descent) / self.upm
        self.cap_height = (getattr(os2, "sCapHeight", 0) or 0) / self.upm if os2 is not None else 0.0
        self._cmap = f.getBestCmap() or {}
        self._hmtx = f["hmtx"].metrics
        f.close()
        self._rev = None

    def advance(self, text):
        """Advance width of text in em (missing characters count 0.5 em)."""
        w = 0.0
        for ch in text:
            g = self._cmap.get(ord(ch))
            if g is None:
                w += 0.5 * self.upm if not ch.isspace() else 0.25 * self.upm
            else:
                w += self._hmtx[g][0]
        return w / self.upm

    def char_advances(self, text):
        return [self.advance(ch) for ch in text]

    def has_char(self, ch):
        return ord(ch) in self._cmap

    def char_for_glyph(self, gid):
        if self._rev is None:
            order = self._glyph_order
            rev = {}
            for code, gname in sorted(self._cmap.items(), reverse=True):
                rev[gname] = chr(code)
            self._rev = (order, rev)
        order, rev = self._rev
        if 0 <= gid < len(order):
            return rev.get(order[gid])
        return None

    def ppt_baseline_em(self):
        """First baseline below the top of a PowerPoint text box (zero insets, lnSpc 100 %), in em."""
        return PPT_LINE_EM * self.ascent / ((self.ascent + self.descent) or 1.0)

    def ppt_line_em(self):
        return PPT_LINE_EM


# PowerPoint single line spacing is 1.2 x the font size; the first baseline sits at the font's ascent share of it.
PPT_LINE_EM = 1.2


@lru_cache(maxsize=None)
def face(family, bold=False, italic=False):
    """FontFace for a family as GDI / PowerPoint would pick it (fallback Arial, found=False)."""
    fam = (family or "").strip().strip("'\"") or FALLBACK_FAMILY
    hit = _match(fam, bold, italic, _candidates(fam))
    if hit is None:
        hit = _match(fam, bold, italic, _all_fonts())
    if hit is None:
        _MISSING.add(fam)
        if fam.lower() == FALLBACK_FAMILY.lower():
            raise SystemExit("fallback font %s not installed" % FALLBACK_FAMILY)
        fb = face(FALLBACK_FAMILY, bold, italic)
        return FontFace(fam, fb.path, fb.index, False, fb.weight, fb.italic)
    _, path, idx, f1, weight, it = hit
    return FontFace(fam, path, idx, True, weight, it)


def is_installed(family):
    return face(family).found


def family_is_heavy(family):
    """True when the family name itself is a heavy face (setting b="1" on it would embolden it twice)."""
    f = (family or "").lower()
    if any(w in f.split() or f.endswith(w) for w in HEAVY_WORDS):
        return True
    ff = face(family)
    return ff.found and ff.weight >= 600 and not any(w in f for w in ("light", "thin", "regular"))


def missing():
    return sorted(_MISSING)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("family")
    ap.add_argument("--bold", action="store_true")
    ap.add_argument("--italic", action="store_true")
    ap.add_argument("--text", default="Hg 0123")
    a = ap.parse_args()
    sys.stdout.reconfigure(encoding="utf-8")
    f = face(a.family, a.bold, a.italic)
    print(f"family {f.family!r} found={f.found} file={f.path} #{f.index} weight={f.weight} italic={f.italic}")
    print(f"upm {f.upm}  win ascent {f.ascent:.4f} descent {f.descent:.4f}  hhea {f.hhea_ascent:.4f}/{f.hhea_descent:.4f}"
          f"  cap {f.cap_height:.4f}")
    print(f"PowerPoint baseline {f.ppt_baseline_em():.4f} em, line {f.ppt_line_em():.3f} em, heavy family: {family_is_heavy(a.family)}")
    print(f"advance of {a.text!r}: {f.advance(a.text):.4f} em")


if __name__ == "__main__":
    main()
