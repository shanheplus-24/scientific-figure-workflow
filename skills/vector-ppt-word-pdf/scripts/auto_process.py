"""Inspect one supplied file and start the appropriate scientific figure/manuscript stage."""
import argparse
import hashlib
import json
import os
from pathlib import Path
import subprocess
import shutil
import sys
from uuid import uuid4
from zipfile import ZipFile
from lxml import etree

HERE=Path(__file__).resolve().parent
for sub in ('vectorize','word'):
    sys.path.insert(0,str(HERE/sub))


def route(src):
    suffix=src.suffix.lower()
    with src.open('rb') as f:
        head=f.read(1024)
    if suffix=='.png' and head.startswith(b'\x89PNG\r\n\x1a\n'): return 'png'
    if suffix=='.pdf' and b'%PDF-' in head: return 'pdf'
    if suffix=='.emf' and head[40:44]==b' EMF': return 'emf'
    if suffix=='.svg':
        tree=etree.parse(str(src),etree.XMLParser(resolve_entities=False,no_network=True,load_dtd=False))
        if tree.docinfo.doctype or any(isinstance(x,etree._Entity) for x in tree.iter()):
            raise ValueError('SVG DTD/entities require review')
        if etree.QName(tree.getroot()).localname=='svg': return 'svg'
    if suffix in ('.docx','.pptx'):
        with ZipFile(src) as z:
            paths=z.namelist()
            if len(paths)!=len(set(paths)) or any('vbaproject' in x.lower() or x.lower().startswith('_xmlsignatures/') for x in paths):
                raise ValueError('Duplicate, signed or macro-enabled package')
            if suffix=='.docx' and 'word/document.xml' in paths: return 'word'
            if suffix=='.pptx' and 'ppt/presentation.xml' in paths:
                return 'embedded' if any(x.lower().endswith(('.svg','.emf')) for x in paths) else 'native'
    raise ValueError('Unsupported or mismatched input. Check the format before conversion.')


def main():
    ap=argparse.ArgumentParser(description=__doc__)
    ap.add_argument('source',type=Path)
    ap.add_argument('--project',type=Path,default=Path.cwd())
    ap.add_argument('--profile',default='default')
    ap.add_argument('--inspect',action='store_true',help='Detect only, no writes')
    ap.add_argument('--word-font',help='Word family for this run only')
    ap.add_argument('--word-emphasis',help='Optional emphasis face for Word')
    ap.add_argument('--docx-only',action='store_true')
    ap.add_argument('--english',action='store_true',help='For verified English manuscripts permit checked PDF catalog repair')
    ap.add_argument('--plan',type=Path,help='Reviewed word-plan.json or png-plan.json matching this input')
    a=ap.parse_args()
    src=a.source.resolve(strict=True)
    kind=route(src)
    if a.inspect:
        print(kind)
        return
    if (a.english or a.docx_only or a.word_font or a.word_emphasis) and kind!='word': ap.error('Word options require DOCX')
    if a.plan and kind not in ('word','png'): ap.error('plan requires PNG or DOCX')
    root=a.project.resolve()
    work=root/'Validation'/('workflow-'+uuid4().hex[:12])
    out=root/'Output'
    work.mkdir(parents=True,exist_ok=False)
    base=src.stem+'-formatted'
    state={'route':kind,'sha256':hashlib.sha256(src.read_bytes()).hexdigest(),'status':'incomplete','files':[],'checks':[]}
    print('Validation',work,flush=True)

    def run(script,*args,review=False):
        p=subprocess.run([sys.executable,'-B',str(HERE/script),*map(str,args)],stdout=subprocess.PIPE,
                         stderr=subprocess.STDOUT,env={**os.environ,'PYTHONIOENCODING':'utf-8'})
        log=work/(Path(script).stem+'.log')
        log.write_bytes(p.stdout)
        if p.returncode and not (review and p.returncode==1 and b'Traceback' not in p.stdout):
            raise RuntimeError(f'{script} exited {p.returncode}. Inspect {log}')
        if p.returncode: state['checks'].append(log.name)

    def audit(pdf,faces=None):
        more=[]
        if faces:
            from house_profile import load_profile
            allowed=load_profile(a.profile)['fonts']['allowed']
            more=['--allow',','.join(dict.fromkeys(allowed+list(faces)))]
        run('pdf_audit.py',pdf,'--profile',a.profile,'--report',work/'pdf-audit.txt',*more,review=True)

    try:
        run('profile_check.py')
        if kind=='pdf':
            audit(src)
        elif kind=='native':
            run('recolour/scan_colours.py',src,work/'inventory','--profile',a.profile)
            state['checks'].append('Review inventory and assign series and panel roles before modifying native slides.')
        else:
            out.mkdir(exist_ok=True)
            doc,pdf,ppt=[out/(base+ext) for ext in ('.docx','.pdf','.pptx')]
            targets=([doc] if a.docx_only else [doc,pdf]) if kind=='word' else [ppt]
            if any(os.path.lexists(t) for t in targets):
                raise FileExistsError('Output exists. Choose a fresh --project directory.')
            if kind=='word':
                from auto_word import auto_word
                result=auto_word(src,doc,work,a.plan,word_font=a.word_font,word_emphasis=a.word_emphasis,profile_name=a.profile)
                state['files'].append(doc.name)
                state['checks'].append('word-plan.json')
                run('docx_sanity.py',doc,review=True)
                if not a.docx_only:
                    more=['--lang','en-US','--keep-word-pdf',work/'word-raw.pdf'] if a.english else []
                    rendered=work/'word-export.pdf'
                    run('word_export_pdf.py',doc,rendered,*more)
                    from word_safety import outputs
                    if result['drawings']:
                        from upres_pdf_photos import restore
                        try:
                            restored=work/'restored.pdf'
                            restore(doc,rendered,restored,work/'photo-check.txt')
                            rendered=restored
                        except Exception as exc:
                            state['checks'].append('Retained Word export. Review image match: '+str(exc))
                    with outputs([pdf]) as (stage,): shutil.copyfile(rendered,stage)
                    state['files'].append(pdf.name)
                    audit(pdf,result["word_fonts"])
            else:
                if kind=='png':
                    from png_rebuild import convert
                    convert(src,ppt,work,a.plan,a.profile)
                    state['checks'].append('png-plan.json')
                elif kind=='svg':
                    run('vectorize/svg_to_pptx.py',src,ppt)
                else:
                    run('vectorize/emf_to_pptx.py',src,ppt,'--report',work/'vectors.json')
                state['files'].append(ppt.name)
                run('recolour/scan_colours.py',ppt,work/'inventory','--profile',a.profile)
                state['checks'].append('Verify inventory, data semantics and rendered slide before delivery.')
        state['status']='review' if state['checks'] else 'processed'
    finally:
        (work/'result.json').write_text(json.dumps(state,ensure_ascii=False,indent=2),encoding='utf-8')
        print(json.dumps(state,ensure_ascii=False))


if __name__=='__main__':
    main()
