"""Load a style profile of this skill (profiles/<name>.json), resolving "extends" by deep merge.

Every script that needs house values (fonts, sizes, line widths, palette, Word layout, PDF thresholds) reads them
from here instead of hard-coding them. A project profile lists only what differs from the profile it extends;
a value of null in a project profile means "not fixed for this project" (keep what the figure has).

Usage from a script:
    sys.path.insert(0, str(Path(__file__).resolve().parent))        # scripts/ (or .parent.parent from a subfolder)
    from house_profile import load_profile
    p = load_profile("default")          # or a path to a .json file
    p["colour"]["palette"]

Command line:  python house_profile.py <name or path>      prints the resolved profile as JSON
"""
import json
import os
import sys
from pathlib import Path

PROFILE_DIR = Path(__file__).resolve().parent.parent / "profiles"


def _merge(base, over):
    if isinstance(base, dict) and isinstance(over, dict):
        out = dict(base)
        for k, v in over.items():
            out[k] = _merge(base.get(k), v) if k in base else v
        return out
    return over


def _read(name_or_path):
    p = Path(name_or_path)
    if p.suffix.lower() != ".json":
        if p.name != str(name_or_path) or not p.name:
            raise SystemExit("Use a profile name or an explicit JSON path")
        p = PROFILE_DIR / f"{name_or_path}.json"
        if name_or_path != "default" and not p.exists():
            fallback = PROFILE_DIR.parents[2] / "skill-profiles" / "scientific-figure-workflow"
            external = os.environ.get("SCIENTIFIC_FIGURE_PROFILES")
            p = (Path(external) if external else fallback) / p.name
    if not p.is_file():
        raise SystemExit(f"profile not found: {p}")
    return json.loads(p.read_text(encoding="utf-8-sig")), p.resolve()


def load_profile(name_or_path="default", _seen=None):
    data, path = _read(name_or_path)
    seen = set(_seen or ())
    if path in seen:
        raise SystemExit(f"profile 'extends' loop at {path}")
    seen.add(path)
    parent = data.get("extends")
    if parent:
        ref = Path(parent)
        sibling = path.parent / (ref if ref.suffix else ref.with_suffix('.json'))
        # A path reference is relative to the declaring profile, never to process cwd.
        base = load_profile("default" if parent == "default" else
                            sibling if sibling.is_file() or ref.suffix or ref.parent != Path('.') else parent, seen)
        data = _merge(base, {k: v for k, v in data.items() if k != "extends"})
        data["extends"] = parent
    return data


def palette_hex(profile, raster=False):
    key = "raster_palette" if raster else "palette"
    return [c.upper() for c in profile["colour"][key]]


def series_colours(profile, n):
    """Colours for n ordered series: the profile's pick table up to 6, LCh steps along the palette beyond."""
    pal = palette_hex(profile)
    pick = profile["colour"]["series_pick"].get(str(n))
    if type(n) is not int or n < 1:
        raise ValueError('series count must be a positive integer')
    if pick is not None:
        if (len(pick) != n or any(type(i) is not int or not 1 <= i <= len(pal) for i in pick)
                or pick != sorted(set(pick))):
            raise ValueError(f'invalid ordered series_pick[{n}]: {pick}')
        return [pal[i - 1] for i in pick]
    if n <= len(pal):
        raise ValueError(f'missing series_pick[{n}]')
    from recolour.palette import lch_path  # scripts/recolour/palette.py
    return lch_path(pal, n)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        print(__doc__)
        sys.exit(2)
    sys.stdout.reconfigure(encoding="utf-8")
    print(json.dumps(load_profile(sys.argv[1]), ensure_ascii=False, indent=2))
