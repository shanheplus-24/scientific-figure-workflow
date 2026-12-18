"""Audit a Word-exported (and post-processed) PDF for the defects this workflow fixes.

  fonts     every font resource: embedded or not, type; fonts outside the allowed list with page numbers and the
            text they draw (with code points, so blanks such as U+2005 or a list tab are visible). A font outside
            the list is an *allowed fallback* when every character it draws is missing from all allowed fonts
            (the house rule: missing glyphs are filled by a system font, which must be embedded); otherwise it is
            a defect (e.g. the list-number tab Word draws in Arial). Also: visible / invisible text per font
            (invisible = render mode 3 or opacity 0); embedded font programs whose own name differs from the
            BaseFont (Word once embedded Arial under the name Graphik-Regular for Greek letters in SVG figures);
            glyphs drawn as .notdef (glyph id 0: the character is not in the font and nothing is drawn, e.g.
            U+02C9 in a Latin Modern Math equation accent)
  catalog   /PageMode (should be what Word wrote, normally absent; /UseAttachments opens the attachment panel),
            tagging (/MarkInfo /Marked, /StructTreeRoot), /Lang (expected --lang), bookmarks (outline entries;
            none means Word exported with CreateBookmarks=0), link annotations (internal / external), embedded
            files (Word adds one MathML file per equation)
  metadata  Info and XMP, scanned for tool strings; MuPDF's '% Written by MuPDF' comment line
  photos    effective dpi of every image drawn (min / median / max, the ones below --min-dpi)
  strokes   effective stroke widths in figure form XObjects: the thinnest per page, how many strokes sit at Word's
            ~0.872 pt floor (k not applied) and how many at 0.872/k pt (lines drawn thinner than the floor of the
            prepared SVG: they were thickened to it)
  --ref     full extracted Unicode text per page; annotation actions and destinations, bookmarks, attachment
            bytes, tagging, catalog, Info and XMP. A difference, CHECK or missing reference is nonzero.
            Equality of extraction does not prove glyph appearance: render comparison and source glyph-fit
            are separate gates. This is not a full PDF/UA semantic accessibility certification.

The allowed fonts, language, minimum dpi and k come from --profile (default: default) unless given explicitly.

Usage: python pdf_audit.py <file.pdf> [--profile default] [--allow "Graphik,Latin Modern Math"] [--min-dpi 300]
                           [--lang en-US] [--k 8] [--font-dir DIR] [--ref before.pdf] [--report out.txt]
                           [--no-strokes] [--no-bookmarks-ok]
"""
import argparse
import hashlib
import math
import pikepdf
from _cd_outputs import outputs
import io
import re
import sys
from collections import Counter, defaultdict
from pathlib import Path

import numpy as np
import pymupdf

sys.path.insert(0, str(Path(__file__).resolve().parent))
from house_profile import load_profile  # noqa: E402

TOOL = re.compile(r"Claude|Anthropic|OpenAI|ChatGPT|Codex|python|PyMuPDF|MuPDF|fontTools|lxml|reportlab|pikepdf", re.I)


def base(name):
    return name.split("+", 1)[1] if re.match(r"^[A-Z]{6}\+", name) else name


def norm(s):
    return re.sub(r"[\s\-_]", "", s).lower()


def allowed_cmap(families, font_dirs):
    """Union of the character maps of every installed face of the allowed families (regular/bold/italic)."""
    try:
        from prep_word_svgs import FontIndex, font_files
    except Exception:  # noqa: BLE001
        return None
    idx = FontIndex(font_files(font_dirs))
    cps = set()
    for fam in families:
        found = False
        for bold in (False, True):
            for ital in (False, True):
                r = idx.resolve(fam, bold, ital)
                if r and r[1] is not None:
                    found = True
                    cps |= set(r[1])
        if not found:
            return None
    return cps or None


def program_name(doc, xref):
    """Family / full name stored in the embedded font program itself (None when it cannot be read)."""
    try:
        from fontTools.ttLib import TTFont
        _name, _ext, _typ, buf = doc.extract_font(xref)
        if not buf:
            return None
        f = TTFont(io.BytesIO(buf), lazy=True)
        n = f["name"]
        return n.getDebugName(1) or n.getDebugName(4)
    except Exception:  # noqa: BLE001
        return None


def embedded_family_face(doc,xref,resource,allow):
    from fontTools.ttLib import TTFont
    try:
        with TTFont(io.BytesIO(doc.extract_font(xref)[3]),lazy=True) as font:
            names=font['name']; families={norm(base(v)) for i in (1,16) if (v:=names.getDebugName(i))}
            faces={norm(base(v)) for i in (4,6) if (v:=names.getDebugName(i))}
            return bool(families.intersection(allow)) and norm(resource) in faces
    except Exception:
        return False


BOLD = re.compile(r"(?<!semi)(?<!demi)bold", re.I)


def fonts_section(doc, allow, allow_names, font_dirs, out, semibold=None):
    res = {}
    for page in doc:
        for xref, ext, typ, bf, *_ in page.get_fonts(full=True):
            r = res.setdefault(base(bf), dict(types=set(), embedded=set(), pages=set(), xrefs=set()))
            r["types"].add(typ)
            r["embedded"].add(xref > 0 and bool(doc.extract_font(xref)[3]))
            r["pages"].add(page.number + 1)
            r["xrefs"].add(xref)
    # A foundry may use e.g. Graphik-RegularItalic rather than Graphik-Italic.
    # For a noncanonical face spelling, use the embedded program's actual family
    # AND full/PostScript name, not a permissive startswith family-name match.
    verified_faces=set()
    for resource,r in res.items():
        if r['xrefs'] and all(embedded_family_face(doc,x,resource,allow) for x in r['xrefs']):
            verified_faces.add(norm(resource))
    is_allowed = lambda f: (not allow) or norm(f) in verified_faces or any(norm(f) == x + suffix for x in allow for suffix in ('','regular','roman','mt','italic','semibold','semibolditalic','bold','boldmt','bolditalic','bolditalicmt','italicmt'))
    vis, inv = Counter(), Counter()
    foreign = defaultdict(list)
    foreign_cps = defaultdict(set)
    notdef = defaultdict(list)
    for page in doc:
        for span in page.get_texttrace():
            f = base(span["font"])
            n = len(span["chars"])
            (inv if span["type"] == 3 or span["opacity"] == 0 else vis)[f] += n
            for c in span["chars"]:
                if c[1] == 0 and len(notdef[f]) < 20:
                    notdef[f].append(f"p{page.number + 1} U+{c[0]:04X}")
            if not is_allowed(f):
                foreign_cps[f] |= {c[0] for c in span['chars']}
                txt = "".join(chr(c[0]) for c in span["chars"])
                cps = " ".join(f"U+{c[0]:04X}" for c in span["chars"] if c[0] > 126 or c[0] <= 32)
                if len(foreign[f]) < 12:
                    foreign[f].append(f"p{page.number + 1}: {txt[:40]!r} {cps[:80]}")
    have = allowed_cmap(allow_names, font_dirs) if foreign else None
    out.append("== fonts")
    bad = False
    for page in doc:
        spans = page.get_texttrace()
        if spans and not any(s['type']!=3 and s['opacity']>0 and any(c[1]>0 and (c[0]>32 or c[1]>3) for c in s['chars']) for s in spans):
            bad=True; out.append(f'  !! p{page.number+1}: no visible nonblank glyphs (invisible text is not a substitute)')
    if not sum(vis.values()):
        bad=True; out.append('  !! UNVERIFIED: no visible glyph trace in document')
    for f in set(inv) - set(vis):
        out.append(f'  !! UNVERIFIED: {f} used only for invisible text'); bad=True
    for f, r in sorted(res.items()):
        flag = "" if r["embedded"] == {True} else "  !! NOT EMBEDDED"
        bad |= r["embedded"] != {True}
        if not is_allowed(f):
            cps = foreign_cps.get(f, set())
            if have is not None and cps and not (cps & have):
                flag += "  fallback (allowed: the allowed fonts lack every character it draws)"
            elif have is not None and not cps:
                flag += "  !! outside the allowed fonts, draws only blanks (e.g. Word's list tab: pdf_space_font_swap.py)"
                bad = True
            else:
                inside = sorted(cps & have) if have else []
                flag += "  !! outside the allowed fonts" + (f" although they have {''.join(map(chr, inside[:12]))!r}" if inside else "")
                bad = True
        elif semibold and BOLD.search(f):
            flag += f"  !! bold face (the profile sets emphasis in {semibold}, not Bold or a synthetic bold)"
            bad = True
        for x in sorted(r["xrefs"]):
            pn = program_name(doc, x)
            if not pn:
                flag += f'  !! UNVERIFIED font program identity at xref {x}'; bad=True
            elif not (norm(pn) in norm(f) or norm(f)==norm(pn)):
                flag += f"  !! font program inside is '{pn}'"
                bad = True
                break
        pages = sorted(r["pages"])
        out.append(f"  {f} {sorted(r['types'])} pages {len(pages)} ({pages[0]}-{pages[-1]}){flag}")
    out.append(f"  visible chars by font: {dict(vis.most_common())}")
    out.append(f"  invisible chars by font: {dict(inv.most_common()) or 'none'}")
    for f, rows in foreign.items():
        out.append(f"  text in {f}:")
        out += [f"    {r}" for r in rows]
    if notdef:
        bad = True
        for f, rows in notdef.items():
            out.append(f"  !! .notdef glyphs (nothing drawn) in {f}: {', '.join(rows)}")
    else:
        out.append("  .notdef glyphs: none")
    return bad


def link_counts(doc):
    per_page, kinds = [], Counter()
    for page in doc:
        rows = []
        for ln in page.get_links():
            kind = "uri" if ln.get("uri") else "internal" if ln.get("kind") in (pymupdf.LINK_GOTO, pymupdf.LINK_NAMED) else "other"
            kinds[kind] += 1
            r = ln["from"]
            target = tuple(sorted((key,str(value)) for key,value in ln.items() if key not in ('xref','id','from')))
            rows.append((kind,*tuple(r),target))
        per_page.append(sorted(rows, key=str))
    return per_page, kinds


def check_tag_bindings(pdf,tree):
    """Cross-check reachable structure elements, parent number tree and painted MCIDs.
    This is a binding check, not semantic accessibility/reading-order certification.
    """
    pt={}; visited=set()
    def numbertree(node):
        if node.is_indirect:
            if node.objgen in visited: raise ValueError('cycle in ParentTree')
            visited.add(node.objgen)
        vals=node.get('/Nums',[])
        if len(vals)%2: raise ValueError('odd ParentTree Nums')
        for i in range(0,len(vals),2):
            key=int(vals[i]);
            if key in pt: raise ValueError('duplicate ParentTree key')
            pt[key]=vals[i+1]
        for kid in node.get('/Kids',[]): numbertree(kid)
    numbertree(tree.ParentTree)
    bound=set(); seen=set(); pages={p.obj.objgen for p in pdf.pages}
    def visit(kid,parent,page):
        if isinstance(kid,pikepdf.Array):
            for c in kid: visit(c,parent,page)
            return
        owner=page
        if isinstance(kid,pikepdf.Dictionary):
            page=kid.get('/Pg',page); owner=kid.get('/Stm',page)
            if page is not None and page.objgen not in pages: raise ValueError('invalid structure page')
            if kid.get('/Type')=='/OBJR':
                obj=kid.get('/Obj'); idx=obj.get('/StructParent') if obj is not None else None
                if idx not in pt or pt[idx].objgen!=parent.objgen: raise ValueError('bad OBJR parent binding')
                return
            if kid.get('/Type')=='/MCR': kid=kid.get('/MCID')
            else:
                if not kid.get('/S') or kid.get('/P') is None or kid.P.objgen!=parent.objgen or not kid.is_indirect or kid.objgen in seen: raise ValueError('invalid/repeated structure element or parent')
                seen.add(kid.objgen)
                if '/K' in kid: visit(kid.K,kid,page)
                return
        if not isinstance(kid,int) or kid<0 or owner is None: raise ValueError('unresolved MCID owner')
        idx=owner.get('/StructParents'); arr=pt.get(idx)
        if not isinstance(arr,pikepdf.Array) or kid>=len(arr) or arr[kid] is None or arr[kid].objgen!=parent.objgen: raise ValueError('bad MCID parent binding')
        bound.add((idx,kid))
    visit(tree.K,tree,None)
    painted=set()
    def events(seq,owner):
        for op,tag,props in seq:
            if op=='Form': events(props,tag)
            elif isinstance(props,pikepdf.Dictionary) and '/MCID' in props: painted.add((owner,int(props.MCID)))
    for p in pdf.pages: events(marked_events(p,p.resources),p.obj.get('/StructParents'))
    if not seen or bound!=painted: raise ValueError('marked content and structure MCIDs do not match')


def catalog_section(doc, path, out, lang, bookmarks_ok):
    cat = doc.pdf_catalog()
    pm = doc.xref_get_key(cat, "PageMode")
    mark = doc.xref_get_key(cat, "MarkInfo")
    st = doc.xref_get_key(cat, "StructTreeRoot")
    lg = doc.xref_get_key(cat, "Lang")
    with Path(path).open('rb') as source: head=source.read(2048)
    out.append("== catalog and metadata")
    out.append(f"  PageMode: {pm[1] if pm[0] != 'null' else 'absent'}"
               f"{'  !! opens the attachment panel' if 'UseAttachments' in pm[1] else ''}")
    out.append(f"  MarkInfo: {mark[1] if mark[0] != 'null' else 'absent'}; StructTreeRoot: {st[0] != 'null'}")
    got_lang = lg[1].strip("()") if lg[0] != "null" else None
    lang_bad = bool(lang) and (got_lang or "").lower() != lang.lower()
    out.append(f"  Lang: {got_lang or 'absent'}{f'  !! expected {lang} (set w:lang in the docx styles)' if lang_bad else ''}")
    toc = doc.get_toc()
    bm_bad = not toc and not bookmarks_ok
    out.append(f"  bookmarks: {len(toc)}{'  !! none (export with CreateBookmarks=1)' if bm_bad else ''}")
    _, kinds = link_counts(doc)
    out.append(f"  link annotations: {dict(kinds) or 'none'}")
    out.append(f"  embedded files: {doc.embfile_count()}; pages: {len(doc)}; repaired on open: {doc.is_repaired}")
    md = {k: v for k, v in doc.metadata.items() if v}
    out.append(f"  Info: {md}")
    hits = [f"Info {k}={v}" for k, v in md.items() if TOOL.search(str(v))]
    xmp = doc.get_xml_metadata() or ""
    hits += [f"XMP …{xmp[max(0, m.start() - 40):m.end() + 40]}…" for m in TOOL.finditer(xmp)]
    with pikepdf.open(path) as pdf:
        info=pdf.trailer.get('/Info',{}); hits += [f'Info {key}={v}' for key,v in info.items() if TOOL.search(str(v))]
        tree=pdf.Root.get('/StructTreeRoot'); marked=pdf.Root.get('/MarkInfo',{}).get('/Marked')
        tagged=(marked is True and isinstance(tree,pikepdf.Dictionary) and tree.get('/Type')=='/StructTreeRoot'
                and bool(tree.get('/K')) and isinstance(tree.get('/ParentTree'),pikepdf.Dictionary))
        if tagged:
            try: check_tag_bindings(pdf,tree)
            except (ValueError,AttributeError,TypeError,KeyError,IndexError,pikepdf.PdfError) as exc:
                out.append(f'  !! UNVERIFIED structure bindings: {exc}'); tagged=False
        else: out.append('  !! UNVERIFIED: no marked nonempty structure tree with a parent tree')
    if re.search(rb'(?m)^%\s*Written by MuPDF',head):
        hits.append("comment line '% Written by MuPDF' in the file header")
    out += [f"  !! {h}" for h in hits] or ["  no tool strings in Info, XMP or header"]
    return bool(hits) or not tagged or doc.is_repaired or 'UseAttachments' in pm[1] or lang_bad or bm_bad


def photo_section(doc, min_dpi, out, max_dpi=None):
    bad = False; rows=[]
    for page in doc:
        for im in page.get_image_info(xrefs=True):  # includes inline images and every placement
            a,b,c,d,_,_=im['transform']; dx,dy=math.hypot(a,b),math.hypot(c,d)
            if min(dx,dy)<=0: out.append(f'UNVERIFIED p{page.number+1}: singular image placement'); bad=True; continue
            px,py=72*im['width']/dx,72*im['height']/dy; rows.append((px,py))
            if min(px,py)<min_dpi-.001 or (max_dpi and max(px,py)>max_dpi+.001):
                out.append(f'  !! p{page.number+1} xref {im["xref"]}: {px:.1f} x {py:.1f} dpi'); bad=True
    out.append(f'== image placements: {len(rows)}, DPI axes range {np.min(rows) if rows else "-"} to {np.max(rows) if rows else "-"}; density only, not source sharpness')
    return bad


def stroke_section(doc, out, k):
    # MuPDF's graphics interpreter resolves page streams, inherited graphics state,
    # arbitrary resource names and nested Form Do, including identity transforms.
    counts=Counter(); floor=[]; scaled=[]; uncertain=[]
    for p in doc:
        for item in p.get_drawings():
            if 's' not in item['type'] or not item.get('stroke_opacity',1): continue
            w=item.get('width')
            if w is None or not math.isfinite(w): uncertain.append(p.number+1); continue
            counts[round(w,4)]+=1
            if .86<=w<=.885: floor.append(p.number+1)
            if k>1 and .985*.872/k<=w<=1.015*.872/k: scaled.append(p.number+1)
    # Display-list widths are scalar. Under shear/nonuniform scaling the line
    # width depends on path orientation; do not certify MuPDF's scalar as the
    # effective width. Scope the check to actual strokes, not rotated images.
    if doc.name and counts:
        with pikepdf.open(doc.name) as pdf:
            def nonuniform(stream,resources,ctm,active):
                stack=[]
                def linear(v):
                    a,b,c,d=map(float,v[:4]); return np.array([[a,c],[b,d]])
                for args,cmd in pikepdf.parse_content_stream(stream,operators='q Q cm Do S s B B* b b*'):
                    op=str(cmd)
                    if op=='q': stack.append(ctm.copy())
                    elif op=='Q': ctm=stack.pop()
                    elif op=='cm': ctm=ctm@linear(list(args))
                    elif op=='Do':
                        target=resources.get('/XObject',{})[str(args[0])]
                        if target.get('/Subtype')=='/Form':
                            if target.objgen in active: return True
                            mat=ctm@linear(list(target.get('/Matrix',[1,0,0,1,0,0])))
                            if nonuniform(target,target.get('/Resources',resources),mat,active|{target.objgen}): return True
                    elif not np.isclose(*np.linalg.svd(ctm,compute_uv=False),rtol=1e-6,atol=1e-10): return True
                return bool(stack)
            for i,page in enumerate(pdf.pages,1):
                if nonuniform(page,page.resources,np.eye(2),set()): uncertain.append(i)
    out.append(f'== painted stroke widths pt: {dict(sorted(counts.items()))}; ~0.872 pt pages {sorted(set(floor))}; ~0.872/k pages {sorted(set(scaled))}; unmeasured {sorted(set(uncertain))}')
    return bool(floor or scaled or uncertain)


def marked_events(stream,resources,active=frozenset()):
    """Resolve marked-content properties and Form calls; keep the tag nesting/order.
    Text is compared separately, without conflating ordinary resource renumbering with a change.
    """
    depth=0
    for operands,op in pikepdf.parse_content_stream(stream,operators='BMC BDC EMC MP DP Do'):
        op=str(op)
        if op=='Do':
            target=resources.get('/XObject',{}).get(str(operands[0]))
            if target is None: raise ValueError('UNVERIFIED unresolved XObject')
            if target.get('/Subtype')=='/Form':
                if target.objgen in active: raise ValueError('UNVERIFIED recursive Form')
                nested=list(marked_events(target,target.get('/Resources',resources),active|{target.objgen}))
                if nested: yield ('Form',target.get('/StructParents'),nested)
            continue
        if op=='EMC':
            depth-=1
            if depth<0: raise ValueError('unbalanced marked content')
            yield (op,None,None); continue
        if op in ('BMC','BDC'): depth+=1
        props=operands[1] if len(operands)>1 else None
        if isinstance(props,pikepdf.Name):
            props=resources.get('/Properties',{})[str(props)]
        yield (op,str(operands[0]),props)
    if depth: raise ValueError('unclosed marked content')


def semantic_parts(path):
    """Compare reachable PDF objects, not xref numbers or abbreviated reader summaries.
    Page references become page indices; repeated references/cycles are local graph edges.
    Names and byte strings remain distinct and decoded streams include a content digest.
    """
    with pikepdf.open(path) as pdf:
        pageids={p.obj.objgen:i for i,p in enumerate(pdf.pages)}
        def fingerprint(value):
            seen={}
            def canon(x):
                if x is None: return None
                objgen=getattr(x,'objgen',(0,0))
                if objgen in pageids: return ('page',pageids[objgen])
                if objgen!=(0,0):
                    if objgen in seen: return ('ref',seen[objgen])
                    seen[objgen]=len(seen)
                if isinstance(x,(tuple,list)): return tuple(canon(v) for v in x)
                if isinstance(x,pikepdf.Stream):
                    try:
                        data=x.read_bytes(); exclude=('/Length','/Filter','/DecodeParms')
                    except pikepdf.PdfError:
                        data=x.read_raw_bytes(); exclude=('/Length',)
                    return ('stream',[(k,canon(x[k])) for k in sorted(x.keys()) if k not in exclude],hashlib.sha256(data).hexdigest())
                if isinstance(x,pikepdf.Dictionary): return ('dict',[(k,canon(x[k])) for k in sorted(x.keys())])
                if isinstance(x,pikepdf.Array): return ('array',[canon(v) for v in x])
                if isinstance(x,pikepdf.String): return ('string',bytes(x))
                return (type(x).__name__,str(x))
            return hashlib.sha256(repr(canon(value)).encode('utf8')).hexdigest()
        root=pdf.Root
        result={key:fingerprint(root.get(key)) for key in set(root.keys())-{'/Pages'}}
        for key in ('/PageMode','/Lang','/MarkInfo','/StructTreeRoot','/Outlines','/Names','/Dests','/AF','/Metadata'):
            result.setdefault(key,fingerprint(None))
        result['Info']=fingerprint(pdf.trailer.get('/Info'))
        result['attachments']={str(n):fingerprint(f.obj) for n,f in pdf.attachments.items()}
        for i,page in enumerate(pdf.pages,1):
            result[f'p{i} links']=[fingerprint(an) for an in page.obj.get('/Annots',[]) if an.get('/Subtype')=='/Link']
            result[f'p{i} structure bindings']=fingerprint(page.obj.get('/StructParents'))
            result[f'p{i} marked content']=fingerprint(list(marked_events(page,page.resources)))
            result[f'p{i} metadata']=fingerprint(page.obj.get('/Metadata'))
            result[f'p{i} annotations']=[fingerprint(an) for an in page.obj.get('/Annots',[])]
            result[f'p{i} associated files']=fingerprint(page.obj.get('/AF'))
        return result


def ref_section(doc, ref, out):
    with pymupdf.open(ref) as r:
        # Do not normalize punctuation, Unicode, whitespace, case or newlines.
        diff=[i+1 for i in range(min(len(doc),len(r))) if doc[i].get_text()!=r[i].get_text()]
        count=len(doc)!=len(r)
    a,b=semantic_parts(doc.name),semantic_parts(ref)
    changed=[k for k in sorted(a.keys()|b.keys()) if a.get(k)!=b.get(k)]
    out.append(f'== full extracted Unicode text vs reference: differing pages {diff}; page count differs {count}')
    out.append(f'  semantic differences (links incl. remote file/actions, bookmarks, attachments, structure, catalog and metadata): {changed or "none"}')
    return bool(count or diff or changed)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("pdf")
    ap.add_argument("--profile", default="default")
    ap.add_argument("--allow", help="comma-separated font families; default: the profile's fonts.allowed")
    ap.add_argument("--min-dpi", type=float)
    ap.add_argument("--lang")
    ap.add_argument("--k", type=float)
    ap.add_argument("--font-dir", action="append", default=[])
    ap.add_argument("--ref")
    ap.add_argument("--report")
    ap.add_argument("--no-strokes", action="store_true")
    ap.add_argument("--no-bookmarks-ok", action="store_true", help="do not flag a PDF without bookmarks")
    a = ap.parse_args()
    prof = load_profile(a.profile)
    names = [x.strip() for x in (a.allow.split(",") if a.allow else list(dict.fromkeys(prof["fonts"]["allowed"]+[prof["word"]["font"],prof["word"]["emphasis_font"]]))) if x.strip()]
    allow = [norm(x) for x in names]
    min_dpi = a.min_dpi if a.min_dpi is not None else prof["pdf"]["photo_ppi_report_below"]
    lang = a.lang if a.lang is not None else prof["pdf"]["lang"]
    k = a.k if a.k is not None else prof["pdf"]["k"]
    doc = pymupdf.open(a.pdf)
    out = [f"PDF {a.pdf}  (profile {prof['name']}; allowed fonts {names})"]
    flags = [("fonts", fonts_section(doc, allow, names, a.font_dir, out, prof["fonts"].get("semibold"))),
             ("catalog/metadata", catalog_section(doc, a.pdf, out, lang, a.no_bookmarks_ok)),
             ("photo density (not sharpness)", photo_section(doc, min_dpi, out, prof["pdf"].get("photo_ppi_max")))]
    if not math.isfinite(k) or k<=0 or not math.isfinite(min_dpi) or min_dpi<0: ap.error('invalid k or DPI')
    if not a.no_strokes: flags.append(('strokes',stroke_section(doc,out,k)))
    else: flags.append(('strokes not verified',True))
    if a.ref: flags.append(('reference content',ref_section(doc,a.ref,out)))
    else: flags.append(('reference content not verified',True))
    out.append("== summary: " + ", ".join(f"{k} {'CHECK' if v else 'ok'}" for k, v in flags))
    text = "\n".join(out)
    if a.report:
        with outputs(a.report) as (target,): target.write_text(text + "\n", encoding="utf-8")
    print(text); doc.close()
    return int(any(v for _,v in flags))


if __name__ == "__main__":
    sys.stdout.reconfigure(encoding="utf-8")
    raise SystemExit(main())
