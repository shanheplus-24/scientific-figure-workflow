"""Read presentation order and internal targets without loading all media into memory."""
import posixpath
from lxml import etree as E

P='{http://schemas.openxmlformats.org/presentationml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
A='{http://schemas.openxmlformats.org/drawingml/2006/main}'


def relationships(z,part):
    parent=posixpath.dirname(part)
    relpath=posixpath.join(parent,'_rels',posixpath.basename(part)+'.rels')
    if relpath not in z.namelist(): return {}
    result={}
    for e in E.fromstring(z.read(relpath)):
        if e.get('TargetMode')=='External': continue
        rid=e.get('Id'); target=posixpath.normpath(posixpath.join(parent,e.get('Target'))).lstrip('/')
        if rid in result or target.startswith('../'): raise ValueError(f'invalid relationship in {part}')
        result[rid]=(e.get('Type','').rsplit('/',1)[-1],target)
    return result


def slide_order(z):
    part='ppt/presentation.xml'; doc=E.fromstring(z.read(part)); rels=relationships(z,part); order=[]
    for el in doc.findall(P+'sldIdLst/'+P+'sldId'):
        kind,target=rels[el.get(R+'id')]
        if kind!='slide' or target not in z.namelist() or target in order: raise ValueError('invalid slide relationship')
        order.append(target)
    if not order: raise ValueError('no slides in presentation order')
    return order


def theme_faces(z,slide):
    """Resolve the slide's own theme instead of taking the first theme in the ZIP."""
    part=slide
    for kind in ('slideLayout','slideMaster','theme'):
        rel=relationships(z,part).values()
        if any(k=='themeOverride' for k,_ in rel): return {}
        targets=[n for k,n in rel if k==kind]
        if len(targets)!=1: return {}
        part=targets[0]
    root=E.fromstring(z.read(part)); result={}
    for prop,key in (('majorFont','+mj-lt'),('minorFont','+mn-lt')):
        el=root.find('.//'+A+'fontScheme/'+A+prop+'/'+A+'latin')
        if el is not None and el.get('typeface'): result[key]=el.get('typeface')
    return result
