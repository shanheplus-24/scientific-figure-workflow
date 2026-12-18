#!/usr/bin/env python3
# Adapted for scientific-figure-workflow (style, validation or documentation).
"""Audit text font sizes and fonts used by PDF content-stream ``Tf`` operators.

This dependency-free check catches reduced mathtext superscripts/subscripts and
other glyph runs that can fall below a journal font-size floor even when the
parent matplotlib ``fontsize`` is compliant. It supports plain and FlateDecode
content streams, which covers normal matplotlib and cairo_pdf output.

It also resolves each ``Tf`` resource name to its ``/BaseFont`` and checks the
house fonts: by default only Graphik Regular/Italic, Graphik Semibold/Semibold
Italic and Latin Modern Math are allowed, and every font must be embedded.
Graphik Bold fails. For an ordinary system fallback the default house check additionally
requires a visible, embedded font and decoded characters absent from all configured house
faces. Missing evidence is REVIEW, not PASS. Formula-source coverage is a separate check.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zlib
from dataclasses import asdict, dataclass
from pathlib import Path


STREAM_START = re.compile(rb"stream\r?\n")
TF_OPERATOR = re.compile(
    rb"/([^\s/<>]+)\s+([-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][-+]?\d+)?)\s+Tf\b"
)
OBJECT = re.compile(rb"(\d+)\s+(\d+)\s+obj\b(.*?)\bendobj\b", re.S)
NAME_VALUE = rb"/([^\s/<>\[\]()]+)"
FONT_RESOURCES = re.compile(rb"/Font\s*(?:<<(.*?)>>|(\d+)\s+\d+\s+R)", re.S)
RESOURCE_ENTRY = re.compile(NAME_VALUE + rb"\s+(\d+)\s+\d+\s+R")
SUBSET_TAG = re.compile(r"^[A-Z]{6}\+")
# House fonts (PostScript names after the subset tag).
HOUSE_FONT_PATTERN = r"^(Graphik-(Regular|RegularItalic|Italic|Semibold|SemiboldItalic)|LatinModernMath-Regular)$"


@dataclass(frozen=True)
class TextRun:
    stream: int
    font: str
    size_pt: float
    base_font: str = ""


def _dictionary_part(body: bytes) -> bytes:
    """Object body without its stream payload."""
    marker = re.search(rb"\bstream\r?\n", body)
    return body[: marker.start()] if marker else body


def pdf_fonts(data: bytes) -> tuple[dict[str, dict[str, object]], dict[str, set[str]], list[str]]:
    """Return font records keyed by base name, resource-name -> base names, warnings."""
    objects: dict[int, bytes] = {}
    for match in OBJECT.finditer(data):
        objects[int(match.group(1))] = _dictionary_part(match.group(3))
    warnings: list[str] = []
    if b"/ObjStm" in data:
        warnings.append("PDF uses object streams; fonts inside them are not resolved by this dependency-free scan")
    descriptors: dict[str, bool] = {}
    fonts_by_object: dict[int, tuple[str, str]] = {}
    for number, body in objects.items():
        if re.search(rb"/Type\s*/FontDescriptor\b", body):
            name = re.search(rb"/FontName\s*" + NAME_VALUE, body)
            if name:
                key = SUBSET_TAG.sub("", name.group(1).decode("latin-1"))
                descriptors[key] = descriptors.get(key, False) or bool(re.search(rb"/FontFile[23]?\b", body))
        elif re.search(rb"/Type\s*/Font\b", body):
            base = re.search(rb"/BaseFont\s*" + NAME_VALUE, body)
            subtype = re.search(rb"/Subtype\s*" + NAME_VALUE, body)
            base_name = SUBSET_TAG.sub("", base.group(1).decode("latin-1")) if base else f"<object {number}>"
            fonts_by_object[number] = (base_name, subtype.group(1).decode("latin-1") if subtype else "?")
    records: dict[str, dict[str, object]] = {}
    for base_name, subtype in fonts_by_object.values():
        if subtype in {"CIDFontType0", "CIDFontType2"}:
            continue  # reported through its Type0 parent
        embedded = subtype == "Type3" or descriptors.get(base_name, False)
        records.setdefault(base_name, {"base_font": base_name, "subtype": subtype, "embedded": embedded})
    resources: dict[str, set[str]] = {}
    for match in FONT_RESOURCES.finditer(data):
        block = match.group(1)
        if block is None and match.group(2):
            block = objects.get(int(match.group(2)), b"")
        for entry in RESOURCE_ENTRY.finditer(block or b""):
            target = fonts_by_object.get(int(entry.group(2)))
            if target:
                resources.setdefault(entry.group(1).decode("latin-1"), set()).add(target[0])
    return records, resources, warnings


def decoded_streams(data: bytes) -> tuple[list[bytes], list[str]]:
    streams: list[bytes] = []
    warnings: list[str] = []
    cursor = 0
    stream_number = 0
    while True:
        match = STREAM_START.search(data, cursor)
        if not match:
            break
        stream_number += 1
        end = data.find(b"endstream", match.end())
        if end < 0:
            warnings.append(f"stream {stream_number} has no endstream marker")
            break
        # Keep the raw stream bytes. zlib accepts PDF's trailing line break,
        # while stripping could accidentally remove a legitimate compressed
        # byte that happens to equal CR or LF.
        payload = data[match.end() : end]
        header = data[max(0, match.start() - 2048) : match.start()]
        dictionary_start = header.rfind(b"<<")
        dictionary = header[dictionary_start:] if dictionary_start >= 0 else header
        if b"/FlateDecode" in dictionary:
            try:
                payload = zlib.decompress(payload)
            except zlib.error as exc:
                warnings.append(f"stream {stream_number} FlateDecode failed: {exc}")
                cursor = end + len(b"endstream")
                continue
        elif b"/Filter" in dictionary:
            warnings.append(f"stream {stream_number} uses an unsupported PDF filter")
            cursor = end + len(b"endstream")
            continue
        streams.append(payload)
        cursor = end + len(b"endstream")
    return streams, warnings


def _font_key(name):
    name = re.sub(r'#([0-9a-fA-F]{2})',lambda m: chr(int(m[1],16)),name)
    return re.sub(r'[\s_-]','',SUBSET_TAG.sub('',name)).lower()


_HOUSE_KEYS = {_font_key(n) for n in ('Graphik-Regular','Graphik-RegularItalic','Graphik-Italic',
    'Graphik-Semibold','Graphik-SemiboldItalic','LatinModernMath-Regular')}


def _fallback_status(points, embedded, coverage):
    if embedded is False or any(gid == 0 for _, gid in points):
        return 'fail'
    if not points or not embedded or coverage is None or any(cp in (0, 0xfffd) for cp, _ in points):
        return 'review'
    return 'fail' if any(cp in coverage for cp, _ in points) else 'allowed-fallback'


def _fallback_evidence(data):
    from fontTools.ttLib import TTFont
    import pymupdf
    from house_layout import GRAPHIK_DIR, GRAPHIK_FILES, MATH_FONT_FILE
    coverage = set()
    for path in [GRAPHIK_DIR / name for name in GRAPHIK_FILES] + [MATH_FONT_FILE]:
        with TTFont(path) as font:
            coverage.update(font.getBestCmap())
    import io
    by_name, embedded = {}, {}
    with pymupdf.open(stream=data, filetype='pdf') as doc:
        for page in doc:
            aliases = {}
            for xref, _, _, name, *_ in page.get_fonts(full=True):
                name = _font_key(name)
                program = doc.extract_font(xref)[3]
                embedded[name] = bool(program) and embedded.get(name, True)
                if program and not name in _HOUSE_KEYS:
                    with TTFont(io.BytesIO(program)) as face:
                        for number in (4, 6):
                            alias = face['name'].getDebugName(number)
                            if alias:
                                aliases.setdefault(_font_key(alias), set()).add(name)
            for span in page.get_texttrace():
                if span['type'] == 3 or not span['opacity']:
                    continue
                name = _font_key(span['font'])
                names = aliases.get(name, {name})
                if len(names) == 1:
                    by_name.setdefault(next(iter(names)), set()).update((c[0], c[1]) for c in span['chars'])
    return coverage, by_name, embedded


def audit_pdf(
    data: bytes,
    minimum_pt: float = 5.0,
    allow_fonts: str | None = HOUSE_FONT_PATTERN,
) -> dict[str, object]:
    streams, warnings = decoded_streams(data)
    records, resources, font_warnings = pdf_fonts(data)
    warnings.extend(font_warnings)
    runs: list[TextRun] = []
    for stream_index, stream in enumerate(streams, 1):
        for match in TF_OPERATOR.finditer(stream):
            try:
                font = match.group(1).decode("ascii", errors="replace")
                size = float(match.group(2))
            except ValueError:
                continue
            if size > 0:
                base = " | ".join(sorted(resources.get(font, set())))
                runs.append(TextRun(stream=stream_index, font=font, size_pt=size, base_font=base))
    below = [run for run in runs if run.size_pt < minimum_pt]

    usage: dict[str, dict[str, int]] = {}
    for run in runs:
        for base in (run.base_font.split(" | ") if run.base_font else [f"/{run.font}"]):
            sizes = usage.setdefault(base, {})
            key = f"{run.size_pt:g}"
            sizes[key] = sizes.get(key, 0) + 1
    used_names = set(usage) | set(records)
    fonts = []
    pattern = re.compile(allow_fonts) if allow_fonts else None
    coverage, by_name, embedded = None, {}, {}
    if allow_fonts == HOUSE_FONT_PATTERN and any(not pattern.fullmatch(n) for n in used_names):
        try:
            coverage, by_name, embedded = _fallback_evidence(data)
        except (OSError, ImportError, ValueError, RuntimeError, KeyError, TypeError) as exc:
            warnings.append(f'system fallback coverage not verified: {exc}')
    for name in sorted(used_names):
        record = records.get(name, {"base_font": name, "subtype": "?", "embedded": None})
        key = _font_key(name)
        allowed = key in _HOUSE_KEYS if allow_fonts == HOUSE_FONT_PATTERN else pattern is None or bool(pattern.fullmatch(name))
        state = 'pass' if allowed else 'fail'
        if pattern is not None and record['embedded'] is False:
            state = 'fail'
        elif pattern is not None and record['embedded'] is None:
            state = 'review'
        elif not allowed and allow_fonts == HOUSE_FONT_PATTERN and not name.lower().startswith('graphik'):
            state = _fallback_status(by_name.get(key, set()), embedded.get(key), coverage)
        fonts.append({**record, 'allowed': state in ('pass','allowed-fallback'), 'status': state,
                      'runs_by_size_pt': usage.get(name, {})})
    font_problems = [font for font in fonts if font['status'] == 'fail']
    return {
        "auditable": bool(runs),
        "minimum_required_pt": minimum_pt,
        "minimum_found_pt": min((run.size_pt for run in runs), default=None),
        "text_run_count": len(runs),
        "below_minimum_count": len(below),
        "below_minimum": [asdict(run) for run in below],
        "font_check": "off" if pattern is None else allow_fonts,
        "fonts": fonts,
        "font_problem_count": len(font_problems),
        "font_review_count": sum(font['status'] == 'review' for font in fonts),
        "verdict": ('FAIL' if below or font_problems else 'REVIEW' if not runs or warnings or
                    any(font['status'] == 'review' for font in fonts) else 'PASS'),
        "warnings": warnings,
    }


def render_text(path: Path, result: dict[str, object]) -> str:
    lines = [
        "Nature Figure PDF Text Audit",
        f"pdf: {path}",
        f"minimum required: {result['minimum_required_pt']:g} pt",
    ]
    if not result["auditable"]:
        lines.append("verdict: NOT AUDITABLE — no supported Tf text operators were found")
    else:
        lines.extend(
            [
                f"minimum found: {result['minimum_found_pt']:g} pt",
                f"text runs: {result['text_run_count']}",
                f"below minimum: {result['below_minimum_count']}",
                f"verdict: {result['verdict']} (font failures: {result['font_problem_count']}; require review: {result['font_review_count']})",
            ]
        )
    for run in result["below_minimum"]:
        lines.append(f"  - stream {run['stream']}: /{run['font']} {run['size_pt']:g} Tf")
    for warning in result["warnings"]:
        lines.append(f"warning: {warning}")
    lines.append("note: Tf scanning does not replace final-size visual inspection or account for every PDF transform")
    return "\n".join(lines)


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("pdf", type=Path, help="exported PDF figure")
    parser.add_argument("--min-pt", type=float, default=5.0, help="minimum allowed Tf font size in points")
    parser.add_argument("--json", action="store_true", help="emit machine-readable JSON")
    return parser


def main(argv: list[str] | None = None) -> int:
    args = build_parser().parse_args(argv)
    if args.min_pt <= 0:
        print("error: --min-pt must be positive", file=sys.stderr)
        return 2
    try:
        data = args.pdf.read_bytes()
    except OSError as exc:
        print(f"error: {exc}", file=sys.stderr)
        return 2
    if not data.startswith(b"%PDF-"):
        print(f"error: not a PDF file: {args.pdf}", file=sys.stderr)
        return 2
    result = audit_pdf(data, minimum_pt=args.min_pt)
    if args.json:
        print(json.dumps({"pdf": str(args.pdf), **result}, indent=2, ensure_ascii=False))
    else:
        print(render_text(args.pdf, result))
    return {'PASS': 0, 'FAIL': 1, 'REVIEW': 2}[result['verdict']]


if __name__ == "__main__":
    raise SystemExit(main())
