"""Offline OPC checks and exclusive, staged publication for the Word tools (transitional DOCX)."""
import os
import posixpath
import tempfile
import zipfile
from contextlib import ExitStack, contextmanager
from pathlib import Path
from urllib.parse import unquote, urlsplit

from lxml import etree as E

W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PR = 'http://schemas.openxmlformats.org/package/2006/relationships'
CT = 'http://schemas.openxmlformats.org/package/2006/content-types'
MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml'
q = lambda name: '{%s}%s' % (W, name)


def check(ok, reason):
    if not ok:
        raise ValueError(reason)


def xml(data):
    root = E.fromstring(data, E.XMLParser(resolve_entities=False, no_network=True, load_dtd=False))
    check(not root.getroottree().docinfo.doctype, 'DTD not supported')
    return root


def dump(root):
    return E.tostring(root, encoding='UTF-8', xml_declaration=True, standalone=True)


@contextmanager
def outputs(paths):
    """No clobber, including existing hardlinks, dangling symlinks and concurrent writers."""
    paths = [Path(p).absolute() for p in paths]
    keys = [os.path.normcase(str(p.resolve())) for p in paths]
    check(len(keys) == len(set(keys)), 'output paths collide')
    for p in paths:
        if os.path.lexists(p):
            raise FileExistsError(p)
        check(p.parent.is_dir(), f'output directory missing: {p.parent}')
    with ExitStack() as stack:
        stages = [Path(stack.enter_context(tempfile.TemporaryDirectory(dir=p.parent))) / p.name for p in paths]
        yield stages
        check(all(p.is_file() and p.stat().st_size for p in stages), 'empty or missing staged output')
        published = []
        try:
            for src, dst in zip(stages, paths):
                os.link(src, dst)
                published.append((src, dst))
        except BaseException:
            for src, dst in reversed(published):
                if dst.exists() and os.path.samefile(src, dst):
                    dst.unlink()
            raise


def rel_part(src):
    return posixpath.join(posixpath.dirname(src), '_rels', posixpath.basename(src) + '.rels')


def resolve(src, target):
    u = urlsplit(target)
    check(not (u.netloc or u.scheme or u.query), f'invalid internal target: {target}')
    path = unquote(u.path, errors='strict')
    check('\\' not in path and '\x00' not in path, f'invalid target: {target}')
    result = (src if not path else posixpath.normpath(path.lstrip('/') if path.startswith('/') else
                                                      posixpath.join(posixpath.dirname(src), path)))
    check(result and result != '..' and not result.startswith('../'), f'target escapes package: {target}')
    return result


class Docx:
    """Checked ZIP/content types, package graph, XML relationship uses and per-story range integrity."""
    def __init__(self, path):
        with zipfile.ZipFile(path) as z:
            infos = z.infolist()
            names = [i.filename for i in infos]
            check(len(names) == len({n.casefold() for n in names}), 'duplicate ZIP part')
            check(sum(i.file_size for i in infos) <= 512 * 1024**2, 'package exceeds 512 MiB limit')
            for i in infos:
                check(not i.flag_bits & 1 and not i.filename.startswith('/') and '\\' not in i.filename and
                      not any(v in ('', '.', '..') for v in i.filename.rstrip('/').split('/')), 'invalid ZIP member')
            self.raw = {i.filename: z.read(i) for i in infos if not i.is_dir()}  # CRC verified on read
            self.infos = infos
        check({'[Content_Types].xml', '_rels/.rels'} <= self.raw.keys(), 'missing OPC manifest/root relationships')
        types = xml(self.raw['[Content_Types].xml'])
        check(types.tag == '{%s}Types' % CT, 'incorrect manifest root')
        defaults, overrides = {}, {}
        for e in types:
            if not isinstance(e.tag, str):
                continue
            default = e.tag == '{%s}Default' % CT
            check(default or e.tag == '{%s}Override' % CT, 'unknown manifest entry')
            table = defaults if default else overrides
            key = e.get('Extension', '').lower() if default else unquote(e.get('PartName', '')).removeprefix('/')
            check(key and key not in table and e.get('ContentType'), 'invalid or duplicate content type')
            if not default:
                check(e.get('PartName', '').startswith('/') and key in self.raw, 'dangling content type override')
            table[key] = e.get('ContentType')
        self.types = {n: overrides.get(n, defaults.get(n.rsplit('.', 1)[-1].lower())) for n in self.raw if n != '[Content_Types].xml'}
        check(all(self.types.values()), 'part without content type')
        self.trees = {n: xml(self.raw[n]) for n, t in self.types.items() if t.endswith(('+xml','/xml')) or n.endswith(('.xml','.rels'))}
        self.rels = {}
        for n, tree in self.trees.items():
            if not n.endswith('.rels'):
                continue
            src = '' if n == '_rels/.rels' else posixpath.join(posixpath.dirname(posixpath.dirname(n)), posixpath.basename(n)[:-5])
            check(n == rel_part(src) and (not src or src in self.raw), f'orphan relationships: {n}')
            check(tree.tag == '{%s}Relationships' % PR, f'invalid relationships root: {n}')
            part = self.rels[src] = {}
            for e in tree:
                if not isinstance(e.tag, str):
                    continue
                rid, typ, target = (e.get(a) for a in ('Id','Type','Target'))
                mode = e.get('TargetMode','Internal')
                check(e.tag == '{%s}Relationship' % PR and rid and rid not in part and typ and target and mode in ('Internal','External'), f'invalid relationship in {n}')
                if mode == 'Internal':
                    dest = resolve(src, target)
                    check(dest in self.raw, f'dangling relationship {src}:{rid} -> {target}')
                part[rid] = (typ, mode, target)
        main = [(mode, t) for typ, mode, t in self.rels[''].values() if typ == R+'/officeDocument']
        check(len(main) == 1 and main[0][0] == 'Internal', 'expected one internal officeDocument relationship')
        self.main = resolve('', main[0][1])
        check(self.types[self.main] == MAIN and self.trees[self.main].tag == q('document') and
              len(self.trees[self.main].findall(q('body'))) == 1, 'not a transitional DOCX main document')
        for n, tree in self.trees.items():
            for e in tree.iter():
                for k, v in e.attrib.items():
                    if k.startswith('{'+R+'}'):
                        check(v in self.rels.get(n, {}), f'unresolved relationship {n}:{v}')
        self.stories = {n: t for n,t in self.trees.items() if t.tag in {q(v) for v in ('document','hdr','ftr','footnotes','endnotes','comments','glossaryDocument')} or next(t.iter(q('p')),None) is not None}
        seen={''}; todo=['']
        while todo:
            source=todo.pop()
            for typ,mode,target in self.rels.get(source,{}).values():
                if mode=='Internal':
                    n=resolve(source,target)
                    if n not in seen: seen.add(n); todo.append(n)
        orphan=set(self.types)-seen-{n for n in self.types if n.endswith('.rels')}
        check(not orphan,f'unreachable OPC parts: {sorted(orphan)[:3]}')
        expected={'styles':'styles','settings':'settings','numbering':'numbering','comments':'comments','footnotes':'footnotes','endnotes':'endnotes','header':'hdr','footer':'ftr'}
        for source,rr in self.rels.items():
            for typ,mode,target in rr.values():
                kind=typ.removeprefix(R+'/')
                if kind in expected:
                    n=resolve(source,target); check(mode=='Internal' and n in self.trees and self.trees[n].tag==q(expected[kind]) and self.types[n]=='application/vnd.openxmlformats-officedocument.wordprocessingml.'+kind+'+xml', f'invalid {kind} relationship/part')
        self.validate_story_roots()
        self.validate_ranges()

    def validate_story_roots(self):
        body=self.trees[self.main].find(q('body'))
        check(len(body.findall(q('sectPr')))<=1 and (body.find(q('sectPr')) is None or body[-1].tag==q('sectPr')),'misplaced final section')
        for n,t in self.stories.items():
            kind={q('footnotes'):'footnote',q('endnotes'):'endnote',q('comments'):'comment'}.get(t.tag)
            if kind: check(all(not isinstance(e.tag,str) or (e.tag==q(kind) and e.get(q('id')) is not None) for e in t),f'{n}: invalid {kind} document')
            blips=('{http://schemas.openxmlformats.org/drawingml/2006/main}blip','{http://schemas.microsoft.com/office/drawing/2016/SVG/main}svgBlip')
            for e in t.iter(*blips):
                for attr in ('embed','link'):
                    rid=e.get('{%s}%s'%(R,attr))
                    if rid:
                        typ,mode,tgt=self.rels[n][rid]; check(typ==R+'/image',f'{n}: image ID points to non-image relationship');
                        if attr=='embed':
                            check(mode=='Internal' and self.types[resolve(n,tgt)].startswith('image/'),f'{n}: embedded image is not an internal image part')
            for e in t.iter(q('headerReference'),q('footerReference'),q('hyperlink')):
                rid=e.get('{%s}id'%R)
                if rid is None and e.tag==q('hyperlink'): continue
                rr=self.rels.get(n,{}).get(rid); expected={q('headerReference'):'header',q('footerReference'):'footer',q('hyperlink'):'hyperlink'}[e.tag]
                check(rr and rr[0]==R+'/'+expected, f'{n}: missing/wrong {expected} relationship')
        defs={}; refs=[]
        for n,t in self.trees.items():
            if t.tag==q('numbering'):
                ab={a.get(q('abstractNumId')) for a in t.findall(q('abstractNum'))}
                nums=t.findall(q('num'))
                for num in nums:
                    i=num.get(q('numId')); ref=num.find(q('abstractNumId'))
                    check(i is not None and i not in defs and ref is not None and ref.get(q('val')) in ab,f'{n}: invalid numbering definition'); defs[i]=num
            for e in t.iter(q('numPr')):
                num=e.find(q('numId'))
                if num is not None: refs.append((n,num.get(q('val'))))
        for n,i in refs: check(i=='0' or i in defs,f'{n}: missing numbering definition {i}')

    def validate_ranges(self):
        comments = []
        references = []
        anchored = []
        for n, root in self.stories.items():
            comments.extend(e.get(q('id')) for e in root.iter(q('comment')))
            # Textboxes, individual notes and comments are separate field/range scopes.
            scope_tags = {q(x) for x in ('txbxContent','footnote','endnote','comment','docPartBody')}
            scopes = {}
            for e in root.iter():
                if not isinstance(e.tag,str) or not e.tag.startswith('{'+W+'}'):
                    continue
                k = E.QName(e).localname
                scope = next((a for a in e.iterancestors() if a.tag in scope_tags),root)
                starts, ends, stack = scopes.setdefault(scope, ({},set(),[]))
                if k in ('bookmarkStart','bookmarkEnd','commentRangeStart','commentRangeEnd'):
                    i = e.get(q('id')); key = (k.split('Start')[0].split('End')[0],i)
                    check(i is not None, f'{n}: missing {k} id')
                    if k.endswith('Start'):
                        check(key not in starts, f'{n}: duplicate {k} {i}')
                        starts[key] = True
                        if k == 'bookmarkStart':
                            check(bool(e.get(q('name'))), f'{n}: bookmark without name')
                    else:
                        check(key in starts and key not in ends, f'{n}: unmatched {k} {i}')
                        ends.add(key)
                elif k == 'commentReference':
                    references.append(e.get(q('id')))
                elif k == 'fldChar':
                    op = e.get(q('fldCharType'))
                    if op == 'begin': stack.append(False)
                    elif op == 'separate':
                        check(stack and not stack[-1], f'{n}: misplaced field separator'); stack[-1] = True
                    elif op == 'end':
                        check(stack, f'{n}: unmatched field end'); stack.pop()
                    else: raise ValueError(f'{n}: unknown field marker {op}')
            for starts, ends, stack in scopes.values():
                check(starts.keys() == ends and not stack, f'{n}: unbalanced ranges or fields')
                anchored.extend(i for kind,i in starts if kind == 'commentRange')
        hits={}; uses=[]
        for n,root in self.stories.items():
            for e in root.iter(q('bookmarkStart')):
                nm=e.get(q('name'),'').casefold(); check(nm and nm not in hits,f'duplicate/empty bookmark name: {nm}'); hits[nm]=n
            for e in root.iter(q('hyperlink')):
                a=e.get(q('anchor'))
                if a and not e.get('{%s}id'%R): uses.append((n,a))
            for ft,ref in [('footnote','footnoteReference'),('endnote','endnoteReference')]:
                definitions=[e.get(q('id')) for t in self.stories.values() for e in t.iter(q(ft))]
                check(len(definitions)==len(set(definitions)) and all(e.get(q('id')) in definitions for e in root.iter(q(ref))),f'{n}: invalid {ft} identifier')
        import shlex
        for n,root in self.stories.items():
            codes=[e.get(q('instr'),'') for e in root.iter(q('fldSimple'))]; stacks={}
            for e in root.iter(q('fldChar'),q('instrText')):
                scope=next((a for a in e.iterancestors() if a.tag in scope_tags),root); st=stacks.setdefault(scope,[])
                if e.tag==q('instrText'):
                    if st and st[-1][1]: st[-1][0]+=e.text or ''
                else:
                    kind=e.get(q('fldCharType'))
                    if kind=='begin': st.append(['',True])
                    elif kind=='separate': st[-1][1]=False
                    elif kind=='end': codes.append(st.pop()[0])
            for code in codes:
                if code.lstrip().split(None,1)[:1] and code.lstrip().split(None,1)[0].upper() in ('REF','PAGEREF','NOTEREF'):
                    words=shlex.split(code,posix=False); check(len(words)>1 and words[1].strip('"').casefold() in hits, f'{n}: unresolved field target: {code[:100]}')
        for n,a in uses: check(a.casefold() in hits,f'{n}: missing hyperlink anchor {a}')
        check(None not in comments and len(comments) == len(set(comments)) and set(anchored) <= set(references) <= set(comments), 'missing reference, range or duplicate comment identity')

    def write(self, dst, changes):
        check(not any(n.casefold().startswith('_xmlsignatures/') for n in self.raw) and not any('digital-signature' in t.lower() for t in self.types.values()) and not any('digital-signature' in typ.lower() for rr in self.rels.values() for typ,_,_ in rr.values()), 'refusing to invalidate signed package')
        with zipfile.ZipFile(dst, 'x', zipfile.ZIP_DEFLATED) as out:
            for i in self.infos:
                out.writestr(i, changes.get(i.filename, self.raw.get(i.filename,b'')))
            for n, data in changes.items():
                if n not in self.raw:
                    out.writestr(n,data)
        Docx(dst)
