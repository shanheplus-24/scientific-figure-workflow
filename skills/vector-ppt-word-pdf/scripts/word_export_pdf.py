"""Export a disposable DOCX copy to a new PDF in a verified private Word process.
Usage: word_export_pdf.py INPUT.docx NEW.pdf [bitmap 0|1] [bookmarks 0|1|2] [--lang en-US]
Checks the actual PDF catalog language; does not silently relabel or publish a mismatched PDF.
"""
import argparse
import shutil
import tempfile
from pathlib import Path
from word_safety import Docx,check,outputs
from word_com_guard import private_word


def require_doc_language(pkg, lang):
    from word_safety import q
    vals=[v for t in pkg.trees.values() for e in t.iter(q('lang')) for k,v in e.attrib.items() if k in (q('val'),q('eastAsia'),q('bidi'))]
    check(vals and all(v.casefold()==lang.casefold() for v in vals),'DOCX has missing or conflicting language declarations')
    # Require explicit effective coverage; do not guess from the text or Word UI locale.
    defaults=[e for t in pkg.trees.values() if t.tag==q('styles') for e in t.findall('/'.join(map(q,('docDefaults','rPrDefault','rPr','lang'))))]
    if not any(e.get(q('val'),'').casefold()==lang.casefold() for e in defaults):
        for name,root in pkg.stories.items():
            for run in root.iter(q('r')):
                if not any(x.tag in (q('t'),q('delText')) for x in run): continue
                e=run.find(q('rPr')+'/'+q('lang')); check(e is not None and e.get(q('val'),'').casefold()==lang.casefold(),f'{name}: missing run language')
    if any(t.xpath('//*[local-name()="t" and namespace-uri()="http://schemas.openxmlformats.org/drawingml/2006/main"]') for t in pkg.stories.values()):
        check(False,'DrawingML story text needs a separate language audit')
    for t in pkg.trees.values():
        if t.tag.endswith('}coreProperties'):
            core=t.find('{http://purl.org/dc/elements/1.1/}language')
            if core is not None and core.text: check(core.text.casefold()==lang.casefold(),'conflicting core document language')
    for root in pkg.stories.values():
        for e in root.iter():
            if e.get('lang'): check(e.get('lang').casefold()==lang.casefold(),'conflicting drawing language')


def repair_catalog(raw, stage, pkg, lang):
    """Incremental edit of a copy; compare every original PDF object and raw stream on reopen."""
    import re
    import pymupdf as fitz
    import pikepdf
    check(re.fullmatch(r'[A-Za-z]{2,3}(?:-[A-Za-z0-9]{2,8})*',lang),'invalid language tag')
    require_doc_language(pkg,lang)
    with pikepdf.open(raw,attempt_recovery=False) as original:
        check(not original.is_encrypted and '/Perms' not in original.Root and all(o.get('/FT')!='/Sig' and o.get('/Type')!='/Sig' for o in original.objects if isinstance(o,pikepdf.Dictionary)),'signed/encrypted PDF not eligible')
    raw=Path(raw); stage=Path(stage); check(not stage.exists(),'language correction requires a new file')
    # Write exactly one incremental catalog object. MuPDF's saveIncr also rewrites PageMode when
    # attachments exist; do not invoke a PDF writer for this operation. No xref renumbering.
    with fitz.open(raw) as doc, pikepdf.open(raw,attempt_recovery=False) as p:
        check(not doc.is_repaired and not doc.is_encrypted,'repaired/encrypted PDF not eligible')
        root,generation=p.Root.objgen; check(root==doc.pdf_catalog(),'PDF catalog disagreement')
        trailer=p.trailer; size=int(trailer.Size)
        check(set(trailer.keys()) <= {'/Size','/Root','/Info','/ID','/Prev','/Type','/W','/Index','/Length','/Filter','/DecodeParms','/XRefStm'},'unsupported original trailer keys')
        fields=[f'/Size {size} /Root {root} {generation} R'.encode('ascii')]
        if '/Info' in trailer:
            ino,igen=trailer.Info.objgen; check(ino>0,'non-indirect PDF Info'); fields.append(f'/Info {ino} {igen} R'.encode('ascii'))
        if '/ID' in trailer: fields.append(b'/ID '+trailer.ID.unparse())
        doc.xref_set_key(root,'Lang',fitz.get_pdf_str(lang)); body=doc.xref_object(root,compressed=False,ascii=True).encode('ascii')
    with raw.open('rb') as stream:
        stream.seek(max(0,raw.stat().st_size-4096)); matches=list(re.finditer(rb'startxref\s+(\d+)\s+%%EOF\s*$',stream.read())); check(len(matches)==1,'unrecognized last PDF xref'); prev=int(matches[0][1]); check(0<prev<raw.stat().st_size,'invalid previous xref')
    fields.append(f'/Prev {prev}'.encode('ascii'))
    with raw.open('rb') as inp, stage.open('xb') as out:
        shutil.copyfileobj(inp,out); out.write(b'\n'); offset=out.tell(); check(offset<10**10,'PDF exceeds xref table offset range')
        out.write(f'{root} {generation} obj\n'.encode()+body+b'\nendobj\n'); xref=out.tell()
        out.write(f'xref\n{root} 1\n{offset:010d} {generation:05d} n \ntrailer\n<< '.encode()+b' '.join(fields)+f' >>\nstartxref\n{xref}\n%%EOF\n'.encode())
    with fitz.open(raw) as a, fitz.open(stage) as b:
        root=a.pdf_catalog(); check(root==b.pdf_catalog() and len(a)==len(b),'PDF root/pages changed')
        for i in range(1,a.xref_length()):
            if i==root:
                keys=(set(a.xref_get_keys(i))|set(b.xref_get_keys(i)))-{'Lang'}
                check(all(a.xref_get_key(i,k)==b.xref_get_key(i,k) for k in keys),'another catalog entry changed')
            else:
                check(a.xref_object(i)==b.xref_object(i) and a.xref_stream_raw(i)==b.xref_stream_raw(i),f'PDF object {i} changed')
        check(a.xref_get_key(-1,'Info')==b.xref_get_key(-1,'Info'),'PDF Info changed')
    with pikepdf.open(stage,attempt_recovery=False) as p: check(str(p.Root.Lang)==lang,'PDF /Lang readback failed')


def main(src,pdf,bm='1',marks='1',lang='en-US',keep_word_pdf=None):
    import pikepdf
    check(str(bm) in ('0','1') and str(marks) in ('0','1','2'),'invalid bitmap/bookmark choice')
    with outputs([pdf]+([keep_word_pdf] if keep_word_pdf else [])) as stages, tempfile.TemporaryDirectory() as work:
        stage,raw=stages[0],stages[-1]
        local=Path(work)/'export-source.docx'; shutil.copyfile(src,local); pkg=Docx(local)
        for rr in pkg.rels.values():
            check(all(mode!='External' or typ.endswith('/hyperlink') for typ,mode,_ in rr.values()),'linked resource or external template requires review')
        with private_word(work) as app:
            d=app.Documents.Open(str(local),False,True,False)
            try:
                v=d.ActiveWindow.View; v.RevisionsFilter.Markup=0; v.RevisionsFilter.View=0
                d.ExportAsFixedFormat(OutputFileName=str(raw),ExportFormat=17,OpenAfterExport=False,OptimizeFor=0,Range=0,
                    Item=0,IncludeDocProps=False,KeepIRM=True,CreateBookmarks=int(marks),DocStructureTags=True,
                    BitmapMissingFonts=str(bm)=='1',UseISO19005_1=False)
            finally: d.Close(0)
        with pikepdf.open(raw,attempt_recovery=False) as p:
            actual=str(p.Root.get('/Lang','')); check(len(p.pages)>0,'empty Word PDF')
        if actual.casefold()!=lang.casefold():
            check(keep_word_pdf,f'PDF language {actual!r}, required {lang!r}; no correction authorized')
            repair_catalog(raw,stage,pkg,lang); actual=lang
        elif keep_word_pdf: shutil.copyfile(raw,stage)
    print(f'Exported {pdf}; PDF /Lang = {actual}. Bookmarks, links, fonts and rendering still need PDF audit.')

if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); ap.add_argument('src'); ap.add_argument('pdf'); ap.add_argument('bm',nargs='?',default='1'); ap.add_argument('marks',nargs='?',default='1'); ap.add_argument('--lang',default='en-US'); ap.add_argument('--keep-word-pdf',metavar='NEW_RAW.pdf',help='Explicitly authorize catalog language correction on verified single-language DOCX; also retain original export'); main(**vars(ap.parse_args()))
