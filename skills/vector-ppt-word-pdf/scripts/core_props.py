"""Show core properties, or produce a NEW copy with updated dates/revision. Never edits an input.
Usage: core_props.py show A.docx ... | fix SOURCE.docx TARGET.docx NEW.docx | touch IN.docx NEW.docx
"""
import argparse
import datetime as dt
from copy import deepcopy
from lxml import etree as E
from word_safety import Docx, check, dump, outputs, resolve

CP='http://schemas.openxmlformats.org/package/2006/metadata/core-properties'
DT='http://purl.org/dc/terms/'


def core(pkg):
    targets=[resolve('', target) for typ,mode,target in pkg.rels[''].values() if typ.endswith('/metadata/core-properties') and mode=='Internal']
    check(len(targets)==1,'expected one core properties relationship')
    name=targets[0]; root=pkg.trees[name]
    check(root.tag=='{%s}coreProperties'%CP,'invalid core properties root')
    return name,root


def single(root,ns,k):
    nodes=root.findall('{%s}%s'%(ns,k)); check(len(nodes)==1,f'expected one {k}'); return nodes[0]


def show(paths):
    for path in paths:
        pkg=Docx(path); _,root=core(pkg); print(path)
        for e in root: print(E.QName(e).localname, e.text or '')
        for t in pkg.trees.values():
            if t.tag=='{http://schemas.openxmlformats.org/officeDocument/2006/extended-properties}Properties':
                for e in t:
                    if E.QName(e).localname in ('Company','Manager','Template','Application','AppVersion'): print(E.QName(e).localname,e.text or '')


def update(src,tgt,out,copy_date):
    with outputs([out]) as (staged,):
        source=Docx(src); target=Docx(tgt) if copy_date else source
        _,old=core(source); part,root=core(target)
        rev=int(single(old,CP,'revision').text)+1
        if copy_date:
            created=single(old,DT,'created'); prev=single(root,DT,'created'); root.replace(prev,deepcopy(created))
        else:
            single(root,DT,'modified').text=dt.datetime.now(dt.timezone.utc).strftime('%Y-%m-%dT%H:%M:%SZ')
        single(root,CP,'revision').text=str(rev)
        target.write(staged,{part:dump(root)})


def fix(src,tgt,out): update(src,tgt,out,True)
def touch(src,out): update(src,src,out,False)

if __name__=='__main__':
    ap=argparse.ArgumentParser(description=__doc__); sub=ap.add_subparsers(dest='cmd',required=True)
    sub.add_parser('show').add_argument('paths',nargs='+')
    for cmd,keys in [('touch',['src','out']),('fix',['src','tgt','out'])]:
        p=sub.add_parser(cmd)
        for k in keys: p.add_argument(k)
    args=vars(ap.parse_args()); globals()[args.pop('cmd')](**args)
