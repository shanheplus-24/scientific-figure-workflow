"""Synthetic package-level checks of physical geometry and editable paint semantics. No Office."""
import base64
import io
import os
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

from lxml import etree
from PIL import Image
import pptx_package as pp
from svg_to_pptx import append_svg, main

HERE = Path(__file__).resolve().parent
NS = pp.NS


def svg(body, viewport='viewBox="0 0 100 100"'):
    return f'<svg xmlns="http://www.w3.org/2000/svg" {viewport}>{body}</svg>'.encode()


def shapes(data):
    p = pp.new_deck(1000000, 1000000)
    part = p.slide_parts()[0]
    result = append_svg(p, part, data, (0, 0, 1000000, 1000000))
    return etree.fromstring(p.parts[part]), result, p


class VectorContract(unittest.TestCase):
    def test_canvas_is_not_viewport(self):
        with tempfile.TemporaryDirectory(dir=HERE) as d:
            src, dst = Path(d)/'in.svg', Path(d)/'out.pptx'
            src.write_bytes(svg('<rect width="100" height="100"/>', 'width="4cm" height="4cm" viewBox="0 0 100 100"'))
            for opts in ([], ['--width-cm', '18', '--height-cm', '8']):
                with patch.object(sys, 'argv', ['svg_to_pptx', str(src), str(dst), *opts]):
                    main()
                p = pp.Package(dst); dst.unlink()
                self.assertEqual(p.slide_size(), (6480000, (8 if opts else 4)*360000))
                xf = etree.fromstring(p.parts[p.slide_parts()[0]]).find('.//p:sp/p:spPr/a:xfrm', NS)
                self.assertEqual([c.attrib for c in xf], [{'x':'0', 'y':'0'}, {'cx':'1440000', 'cy':'1440000'}])
            with patch.object(sys, 'argv', ['svg_to_pptx', str(src), str(dst), '--width-cm', '3']):
                with self.assertRaisesRegex(ValueError, 'exceeds page'): main()
            self.assertFalse(dst.exists())

    def test_single_paint_group_opacity_and_pixelated_image_refusal(self):
        r,_,_=shapes(svg('<symbol id="dot"><circle cx="4" cy="4" r="2" opacity=".5"/></symbol><g opacity=".8"><use href="#dot" opacity=".25"/></g>'))
        self.assertEqual(r.xpath('.//a:alpha/@val',namespaces=NS),['10000'])
        with self.assertRaisesRegex(ValueError,'image-rendering'):
            shapes(svg('<image style="image-rendering:pixelated"/>'))

    def test_gradient_hard_edges_stroke_and_near_endpoint_alpha(self):
        data = svg('<linearGradient id="g"><stop stop-color="red"/><stop stop-color="blue"/>'
                   '<stop offset="1" stop-color="white" stop-opacity=".9998"/><stop offset="1" stop-color="black"/></linearGradient>'
                   '<rect width="100" height="50" fill="url(#g)" stroke="red"/><rect width="2" height="4" opacity=".0002"/>')
        r, _, _ = shapes(data)
        self.assertEqual(r.xpath('.//a:gs/@pos', namespaces=NS), ['0','0','100000','100000'])
        self.assertEqual(r.xpath('.//a:gs/a:srgbClr/@val', namespaces=NS), ['FF0000','0000FF','FFFFFF','000000'])
        self.assertEqual(r.xpath('.//a:alpha/@val', namespaces=NS), ['99980','20'])
        self.assertEqual(r.xpath('.//a:ln/a:solidFill/a:srgbClr/@val', namespaces=NS), ['FF0000'])

    def test_ellipse_paint_order_cells_and_clipped_stroke_role(self):
        data = svg('<symbol id="m"><circle cx="5" cy="5" r="3"/></symbol><use href="#m" x="10"/>'
                   + ''.join(f'<rect x="{i}" width="1" height="1" fill="#{i:02x}0304"/>' for i in range(6))
                   + ''.join(f'<path fill="none" stroke="{c}" d="M0 4L9 8"/>' for c in ('red','blue','red'))
                   + '<clipPath id="clip"><rect width="6" height="8"/></clipPath><path d="M-2 4L10 4" clip-path="url(#clip)" fill="none" stroke="black"/>')
        r, result, _ = shapes(data)
        self.assertEqual(result['shapes'], 11)
        self.assertEqual(result['stats']['outlined_clipped_strokes'], 1)
        self.assertTrue(r.xpath('.//p:cNvPr[starts-with(@name,"Outlined clipped stroke")]', namespaces=NS))
        self.assertEqual(r.xpath('.//p:sp/a:noFill|.//a:gradFill', namespaces=NS), [])
        self.assertTrue(r.xpath('.//a:prstGeom[@prst="ellipse"]', namespaces=NS))
        self.assertEqual(r.xpath('.//a:ln/a:solidFill/a:srgbClr/@val', namespaces=NS), ['FF0000','0000FF','FF0000'])

    def test_rotated_image_pixels_and_alpha(self):
        im = Image.new('RGBA', (2,1)); im.putdata([(24,18,90,95),(200,20,40,255)])
        f = io.BytesIO(); im.save(f,'PNG')
        raw = base64.b64encode(f.getvalue()).decode()
        r, _, p = shapes(svg(f'<image href="data:image/png;base64,{raw}" x="2" y="3" width="20" height="10" transform="translate(50 0) rotate(90)" opacity=".4"/>'))
        xf = r.find('.//p:pic/p:spPr/a:xfrm', NS)
        self.assertEqual(xf.attrib, {'rot':'5400000'})
        self.assertEqual([c.attrib for c in xf], [{'x':'320000','y':'70000'}, {'cx':'200000','cy':'100000'}])
        self.assertEqual(r.xpath('.//a:alphaModFix/@amt', namespaces=NS), ['40000'])
        with Image.open(io.BytesIO(next(v for k,v in p.parts.items() if k.startswith('ppt/media/')))) as out:
            self.assertEqual((out.size,out.tobytes()), (im.size,im.tobytes()))

    def test_locks_all_parts_both_spellings(self):
        p = pp.new_deck(1000000, 1000000,2)
        sources = [(p.slide_parts()[1], pp.pic_xml(2,'Picture','rId2',(0,0,5000,5000)), 'picLocks','true'),
                   ('ppt/slideMasters/slideMaster1.xml', None, 'grpSpLocks', '1'),
                   ('ppt/slideLayouts/slideLayout1.xml','<p:sp '+pp.NSDECL+'><p:nvSpPr><p:cNvPr id="2" name="Shape"/><p:cNvSpPr><a:spLocks/></p:cNvSpPr><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>','spLocks','true')]
        for part,fragment,tag,val in sources:
            root=etree.fromstring(p.parts[part]); tree=root.find('.//p:spTree',NS)
            if fragment:
                tree.append(etree.fromstring(fragment.encode())); e=tree.find('.//a:'+tag,NS)
            else:
                e=etree.SubElement(tree.find('.//p:cNvGrpSpPr',NS), pp.q('a:'+tag))
            e.set('noGrp',val); e.set('noChangeAspect','1'); p.parts[part]=pp.tostring(root)
        result=append_svg(p,p.slide_parts()[0],svg('<rect width="2" height="3"/>'),(0,0,1000000,1000000))
        self.assertEqual(result['group_locks_removed'],3)
        self.assertFalse(any(b'noGrp=' in v for v in p.parts.values()))
        self.assertEqual(sum(b'noChangeAspect="1"' in v for v in p.parts.values()),3)

    def test_embedded_svg_and_unchanged_locked_raster(self):
        import emf_to_pptx
        b = io.BytesIO(); Image.new('RGB',(1,1),'blue').save(b,'PNG'); png = b.getvalue()
        p = pp.new_deck(6480000,1800000); part=p.slide_parts()[0]
        pp.add_picture(p,part,png,(100,100,200,200),'first')
        pp.add_picture(p,part,svg('<rect width="30" height="10" fill="red"/>'),(300,400,100000,100000),'vector',fallback_png=png)
        pp.add_picture(p,part,png,(500,500,200,200),'last')
        r=etree.fromstring(p.parts[part]); r.find('.//a:picLocks',NS).set('noGrp','true'); p.parts[part]=pp.tostring(r)
        with tempfile.TemporaryDirectory(dir=HERE) as d:
            src,dst=Path(d)/'in.pptx',Path(d)/'out.pptx';p.save(src);before=src.read_bytes()
            with patch.object(sys,'argv',['emf_to_pptx',str(src),str(dst)]): emf_to_pptx.main()
            out=pp.Package(dst); self.assertEqual(before,src.read_bytes()); self.assertEqual(out.slide_size(),p.slide_size())
            tree=etree.fromstring(out.parts[part]).find('.//p:spTree',NS); items=list(tree)[2:]
            self.assertEqual([etree.QName(i).localname for i in items],['pic','grpSp','pic'])
            self.assertEqual([i.find('.//p:cNvPr',NS).get('name') for i in items],['first','vector','last'])
            self.assertEqual(items[1].find('.//a:off',NS).attrib, {'x':'300','y':'400'})
            self.assertEqual(items[1].xpath('.//p:sp/p:spPr/a:solidFill/a:srgbClr/@val',namespaces=NS), ['FF0000'])
            self.assertFalse(tree.xpath('.//*[@noGrp]'))

    def test_origin_static_preview_opt_in_only(self):
        import emf_to_pptx, json
        from test_emf_to_pptx import synthetic
        p=pp.new_deck(6480000,1800000); part=p.slide_parts()[0]
        pp.add_picture(p,part,synthetic(),(40,60,100000,100000),'vector preview')
        rels=p.rels(part); rid=p.add_rel(rels,'oleObject','../embeddings/oleObject1.bin'); p.put_rels(part,rels)
        p.parts['ppt/embeddings/oleObject1.bin']=b'synthetic opaque project - never executed';p.ensure_default('bin','application/vnd.openxmlformats-officedocument.oleObject')
        root=etree.fromstring(p.parts[part]);tree=root.find('.//p:spTree',NS);pic=tree.find('p:pic',NS)
        frame=etree.fromstring(('<p:graphicFrame '+pp.NSDECL+'><p:nvGraphicFramePr><p:cNvPr id="4" name="Graph 1"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>'
            '<p:xfrm><a:off x="40" y="60"/><a:ext cx="100000" cy="100000"/></p:xfrm>'
            '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj progId="Origin50.Graph" r:id="'+rid+'"><p:embed/></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>').encode())
        tree.replace(pic,frame);ole=frame.find('.//p:oleObj',NS);ole.append(pic); p.parts[part]=pp.tostring(root)
        with tempfile.TemporaryDirectory(dir=HERE) as d:
            src,dst,report=Path(d)/'in.pptx',Path(d)/'out.pptx',Path(d)/'out.json';p.save(src);before=src.read_bytes()
            args=['emf_to_pptx',str(src),str(dst),'--report',str(report)]
            with patch.object(sys,'argv',args),self.assertRaisesRegex(ValueError,'--ole-preview'): emf_to_pptx.main()
            self.assertFalse(dst.exists()); self.assertFalse(report.exists())
            with patch.object(sys,'argv',args+['--ole-preview']): emf_to_pptx.main()
            out=pp.Package(dst);r=etree.fromstring(out.parts[part]);self.assertFalse(r.xpath('.//p:oleObj',namespaces=NS));self.assertTrue(r.xpath('.//p:grpSp/p:sp',namespaces=NS))
            self.assertEqual(r.find('.//p:grpSp/p:nvGrpSpPr/p:cNvPr',NS).attrib,{'id':'4','name':'Graph 1'})
            self.assertEqual(src.read_bytes(),before); self.assertEqual(out.parts['ppt/embeddings/oleObject1.bin'],p.parts['ppt/embeddings/oleObject1.bin']); self.assertIs(json.loads(report.read_text())[0]['live_ole'],False)
            dst.unlink(); report.unlink();frame.find('p:xfrm/a:off',NS).set('x','90');p.parts[part]=pp.tostring(root);p.save(src)
            with patch.object(sys,'argv',args+['--ole-preview']),self.assertRaisesRegex(ValueError,'placement'): emf_to_pptx.main()
            self.assertFalse(dst.exists());self.assertFalse(report.exists())

    def test_tspan_visibility_display_opacity(self):
        root, _, _ = shapes(svg('<text font-family="Graphik" font-size="8" x="1" y="10">A<tspan display="none">X</tspan>B</text>'))
        self.assertEqual(''.join(root.xpath('.//a:t/text()',namespaces=NS)),'AB')
        for source in ('<text visibility="hidden" font-family="Graphik">A<tspan visibility="visible">B</tspan></text>',
                       '<text font-family="Graphik">A<tspan opacity=".5">B</tspan></text>'):
            with self.assertRaisesRegex(ValueError,'unsupported SVG text'): shapes(svg(source))

    @unittest.skipUnless(os.getenv('VECTOR_TEST_NATURE')=='1', 'actual sibling nature-figure integration is opt-in')
    def test_actual_nature_math_raster_with_svg_gradient(self):
        fixture = '''import sys
from pathlib import Path
sys.path.insert(0,sys.argv[1]); from house_layout import new_house_figure,save_house
import numpy as np
out=Path(sys.argv[2]); f,(a,b),_=new_house_figure(2); a.plot([0,1],[0.2,.8]);a.set_xlabel(r'$\\mathregular{MgCl_2}$')
b.imshow(np.array([[[0,24,200],[0,255,0]],[[200,180,0],[15,55,80]]],dtype=np.uint8),interpolation='bilinear');b.set_ylabel(r'$\\mathregular{x^2}$');save_house(f,out/'source',handoff_svg=out/'source.svg')
'''
        with tempfile.TemporaryDirectory(dir=HERE) as d:
            case=Path(d); src=case/'source.svg';dst=case/'out.pptx'
            env=dict(os.environ,MPLBACKEND='Agg',MPLCONFIGDIR=str(case/'mpl'),PYTHONDONTWRITEBYTECODE='1')
            subprocess.run([sys.executable,'-B','-c',fixture,str(HERE.parents[2]/'nature-figure'/'scripts'),d],check=True,env=env)
            # Matplotlib has no SVG linearGradient artist: add explicitly to its handoff.
            tree=etree.parse(str(src)); root=tree.getroot(); localns={'s':root.nsmap[None]}; grad=etree.fromstring(svg('<linearGradient id="extra"><stop stop-color="blue"/><stop offset="1" stop-color="red"/></linearGradient><rect x="100" y="2" width="10" height="2" fill="url(#extra)"/>')); root.extend(list(grad)); src.write_bytes(etree.tostring(tree))
            up_image=root.find('.//s:image',localns);pix=base64.b64decode(up_image.get('{http://www.w3.org/1999/xlink}href').split(',',1)[1]); orig=Image.open(io.BytesIO(pix)).convert('RGBA')
            with patch.object(sys,'argv',['svg_to_pptx',str(src),str(dst)]): main()
            p=pp.Package(dst);r=etree.fromstring(p.parts[p.slide_parts()[0]])
            self.assertEqual(len(r.xpath('.//a:gradFill',namespaces=NS)),1)
            baselines=list(map(int,r.xpath('.//a:rPr/@baseline',namespaces=NS)));self.assertTrue(min(baselines)<0<max(baselines))
            labels=[''.join(sp.xpath('.//a:t/text()',namespaces=NS)) for sp in r.xpath('.//p:sp[p:txBody]',namespaces=NS)]
            self.assertIn('MgCl2',labels);self.assertIn('x2',labels)
            media=[v for k,v in p.parts.items() if k.startswith('ppt/media/')];self.assertEqual(len(media),1)
            with Image.open(io.BytesIO(media[0])) as im:self.assertEqual((im.size,im.tobytes()),(orig.size,orig.tobytes()))

    @unittest.skipUnless(os.getenv('VECTOR_TEST_NATURE')=='1', 'actual sibling nature-figure integration is opt-in')
    def test_actual_nature_physical_handoff(self):
        # Run upstream with isolated matplotlib cache. No fonts installed or modified.
        upstream = HERE.parents[2]/'nature-figure'/'scripts'
        fixture = '''import sys
from pathlib import Path
sys.path.insert(0, sys.argv[1]); from house_layout import new_house_figure, save_house
import matplotlib.pyplot as plt
out=Path(sys.argv[2]); n=int(sys.argv[3]); f, axes, layout = new_house_figure(n)
for ax in axes:
    ax.plot([0,1,2],[0,1,0]); ax.set(xlim=(0,2),ylim=(0,1),xlabel='Time',ylabel='Mass')
save_house(f,out/'source',handoff_svg=out/'source.svg');plt.close(f)
'''
        with tempfile.TemporaryDirectory(dir=HERE) as d:
            for n in (1,2,3):
                case=Path(d)/str(n);case.mkdir();src=case/'source.svg';dst=case/'out.pptx'
                env=dict(os.environ,MPLBACKEND='Agg',MPLCONFIGDIR=str(case/'mpl'),PYTHONDONTWRITEBYTECODE='1')
                subprocess.run([sys.executable,'-B','-c',fixture,str(upstream),str(case),str(n)],check=True,env=env)
                with patch.object(sys,'argv',['svg_to_pptx',str(src),str(dst)]): main()
                p=pp.Package(dst); self.assertEqual(p.slide_size()[0],6480000)
                s=etree.parse(str(src));root=etree.fromstring(p.parts[p.slide_parts()[0]])
                labels=[''.join(e.itertext()) for e in s.xpath('//*[local-name()="text"]')]
                self.assertEqual(root.xpath('.//a:t/text()',namespaces=NS),labels)
                if n==1: self.assertEqual(len(labels),13)
                self.assertEqual(set(root.xpath('.//a:rPr/@sz',namespaces=NS)),{'700'})
                self.assertEqual(set(root.xpath('.//a:ln/@w',namespaces=NS)),{'10160'}) # 0.8 pt; clipped 1 pt data curves have native outlines
                self.assertEqual(len(root.xpath('.//p:cNvPr[starts-with(@name,"Outlined clipped stroke")]',namespaces=NS)),n)
                # Find each long horizontal frame edge by endpoints; check both x and width.
                spines=[]
                for sp in root.xpath('.//p:sp[p:spPr/a:ln[@w="10160"]]',namespaces=NS):
                    a=sp.find('p:spPr/a:xfrm/a:off',NS);b=sp.find('p:spPr/a:xfrm/a:ext',NS)
                    if int(b.get('cy'))<=2 and int(b.get('cx'))>100000:spines.append((int(a.get('x')),int(b.get('cx'))))
                self.assertEqual(len(spines),n)
                width_cm, gap_cm = {1:(4,0),2:(7.15,2),3:(4,2.15)}[n]
                for i,(x,w) in enumerate(spines):
                    self.assertLess(abs(x-(1.3+i*(width_cm+gap_cm))*360000),3)
                    self.assertLess(abs(w-width_cm*360000),3)

if __name__=='__main__': unittest.main()
