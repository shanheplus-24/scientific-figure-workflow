"""Offline DOCX integrity gate; this is not an Office renderer or a complete OOXML schema validator."""
import argparse
import re
import sys
from word_safety import Docx


def main(path):
    pkg=Docx(path)
    pattern=re.compile(rb'Claude|Anthropic|python-docx|lxml|OpenAI|Codex|ChatGPT',re.I)
    hits=[n for n in pkg.trees if pattern.search(pkg.raw[n])]
    print(f'CRC, content types, main document, internal relationships and story ranges checked; {len(pkg.stories)} story parts')
    for n in hits: print(f'REVIEW: tool string in {n} (inspect context; may be legitimate manuscript text)')
    return int(bool(hits))


if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('path')
    try: sys.exit(main(ap.parse_args().path))
    except Exception as exc: print(f'REFUSED: {exc}',file=sys.stderr); sys.exit(2)
