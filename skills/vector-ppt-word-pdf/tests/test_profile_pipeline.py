"""Synthetic B-stage regression tests. No user decks, Office, or installed fonts required."""
import contextlib
import hashlib
import io
import json
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock
from lxml import etree as E
from PIL import Image

ROOT=Path(__file__).resolve().parents[1]; sys.path.insert(0,str(ROOT/'scripts'))
import profile_check as gate
from house_profile import load_profile
from layout import layout_core as lc, apply_profile as layout
from recolour import deck, palette, scan_colours as scan, apply_mapping as mapping

A=deck.NS['a']; P=deck.NS['p']; R=deck.NS['r']; C=deck.NS['c']; cm=360000
NS=f'xmlns:a="{A}" xmlns:p="{P}" xmlns:r="{R}" xmlns:c="{C}"'
X=lambda s:E.fromstring(s.encode())

def xf(x,y,w,h,props=''):
    return f'<a:xfrm {props}><a:off x="{x}" y="{y}"/><a:ext cx="{w}" cy="{h}"/></a:xfrm>'

def shape(i,name,x=cm,y=cm,w=cm,h=cm,style='',geom='rect',text='',rot=''):
    geo=geom if geom.startswith('<') else f'<a:prstGeom prst="{geom}"><a:avLst/></a:prstGeom>'
    tx=(f'<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr sz="950"/><a:t>{text}</a:t></a:r></a:p></p:txBody>' if text else '')
    return f'<p:sp><p:nvSpPr><p:cNvPr id="{i}" name="{name}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>{xf(x,y,w,h,rot)}{geo}{style}</p:spPr>{tx}</p:sp>'

def slide(body,extra=''):
    return f'<p:sld {NS}><p:cSld><p:spTree>{body}</p:spTree></p:cSld>{extra}</p:sld>'

def rels(rows):
    return '<Relationships xmlns="'+deck.NS['pr']+'">'+''.join(f'<Relationship Id="rId{i}" Type="{R}/{typ}" Target="{target}"/>' for i,typ,target in rows)+'</Relationships>'

def make(path,body,extra='',more=None):
    pres=f'<p:presentation {NS}><p:sldIdLst><p:sldId id="256" r:id="rId1"/><p:sldId id="257" r:id="rId2"/></p:sldIdLst><p:sldSz cx="{18*cm}" cy="{12*cm}"/></p:presentation>'
    pkg={'ppt/presentation.xml':pres,'ppt/_rels/presentation.xml.rels':rels([(1,'slide','slides/s1.xml'),(2,'slide','slides/s2.xml')]),'ppt/slides/s1.xml':slide(body,extra),'ppt/slides/s2.xml':slide(shape(90,'Unselected')),'ppt/embeddings/keep.bin':b'unchanged'}
    pkg.update(more or {})
    with zipfile.ZipFile(path,'x') as z:
        for k,v in pkg.items():z.writestr(k,v)

def solid(h,mods=''):return f'<a:solidFill><a:srgbClr val="{h}">{mods}</a:srgbClr></a:solidFill>'

def grad():return '<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="000000"/></a:gs><a:gs pos="100000"><a:srgbClr val="FFFFFF"/></a:gs></a:gsLst><a:lin/></a:gradFill>'

def draft(path, folder,profile='default'):
    with mock.patch.object(sys,'argv',['scan',str(path),str(folder),'--slides','1','--profile',str(profile)]),contextlib.redirect_stdout(io.StringIO()):scan.main()
    return json.loads((folder/'mapping_draft.json').read_text('utf8')),json.loads((folder/'inventory.json').read_text('utf8'))

RULES='''## 4. 绘图
所有文字（标题、轴标题、刻度、图例、注释、数据标签、panel 编号）显式设为 **Graphik 7 pt**。需要加粗的地方用 Graphik Semibold，不用合成。公式和数学符号用 Latin Modern Math。主字体缺字时由系统字体补；公式里的字符必须是公式字体里有的。
| panel 编号 | Graphik Semibold 小写 a、b、c，7 pt，位于 panel 左上角 |
| 颜色 | 六色 `1D72B2 25819D 6BB2AD D1B47E EB9E78 C56E6F` |
坐标轴和刻度线 0.8 pt，数据曲线 1.0 pt，主刻度 3 pt，次刻度 1.5 pt。刻度文字距刻度 3.5 pt，轴标题距刻度文字 4 pt。都从主刻度开始、在主刻度结束。页面、图层、图例和文字框底色全部透明。
有序系列等间距取色：2 条取第 1、6 色；3 条取 1、3、6；4 条取 1、3、4、6；5 条取 1、2、3、5、6；6 条取 1–6；多于 6 条沿六色插值。
两组对比用蓝 + 红（`1D72B2`、`C56E6F`）。灰色只有一种 `A9ADBA`。1 组蓝；2 组蓝 + 红；3 组蓝 + 灰 + 红。
坐标轴、刻度、误差棒、等值线用纯黑；L < 30。默认不透明；浅色底每种颜色只有一档：25 % 该色。第 3 色用浅青 `B0DEDA`。
| 单图 | 按内容 | 4.0 × 3.6 cm |
| 每行 3 栏 | 18 cm | 4.0 × 3.6 cm |
| 每行 2 栏 | 18 cm | 4.0 × 3.6 cm，与每行 3 栏用同一网格，只占前两栏，不放大铺满 |
每行最多 3 栏；页宽一律 18 cm。单图按内容宽度放在页面左侧，不拉伸。
### 4.7 Word 稿件排版
默认结构：Letter，边距 1.90 cm；正文 Harding Text 10 pt，行距至少 21.2 pt，段后 8 pt，不对齐网格；每 5 行一个行号；图题、表题 9 pt Semibold、强调色 `1D72B2`；文档语言 en-US；PDF 生成书签。
改文字用修订、作者名留空；格式调整和换图不留修订。
## 5. 交付
'''

class B(unittest.TestCase):
    def setUp(self):
        tmp=tempfile.TemporaryDirectory();self.addCleanup(tmp.cleanup);self.dir=Path(tmp.name);self.src=self.dir/'input.pptx'; self.out=self.dir/'new.pptx'
        self.sample=self.dir/'sample.json'
        self.sample.write_text('{"name": "test-only", "extends": "default", "figure": {"plot_area_cm": {"standard": [4.2, 3.2]}, "line_pt": {"axis": 0.6, "tick": 0.6}, "text_pt": {"legend": 6}, "legend_key_cm": 0.24}, "colour": {"alpha_exceptions": [{"binding": "overlay", "scope": "slide", "keep": ["alpha", "gradient", "picture_alpha"]}, {"binding": "marker", "scope": "shapes", "keep": ["alpha", "gradient"]}, {"binding": "ribbon", "scope": "shapes", "roles": ["fill", "grad"], "keep": ["alpha"], "opacity": 0.75}]}}',encoding='utf8')
        patch=mock.patch.object(gate,'builtin_rules',return_value=[self.dir/'.claude/CLAUDE.md',self.dir/'.codex/AGENTS.md']);patch.start();self.addCleanup(patch.stop)
        for rel in ('.claude/CLAUDE.md','.codex/AGENTS.md'):
            p=self.dir/rel;p.parent.mkdir();p.write_text(RULES,encoding='utf8')
    def test_missing_rules_and_zero(self):
        self.assertTrue(gate.check(self.dir/'missing',load_profile())[0]);self.assertEqual(gate.check(self.dir/'missing',load_profile())[1],[])
        with mock.patch.object(sys,'argv',['check','--rules']),contextlib.redirect_stderr(io.StringIO()),self.assertRaises(SystemExit) as e:gate.main()
        self.assertNotEqual(e.exception.code,0)
    def test_rule_mutations(self):
        rules=self.dir/'.claude'/'CLAUDE.md'
        if not rules.exists():self.skipTest('live global rules unavailable')
        p=load_profile(); err,rows=gate.check(rules,p);self.assertFalse(err);self.assertGreater(len(rows),50)
        p['figure']['line_pt']['tick']=3;p['figure']['text_pt']['legend']=17;p['figure']['background']='white';p['figure']['layout']['max_columns']=8
        p['colour']['bars']['3']=['FFFFFF']*3;p['colour']['series_pick']['3']=[1,2,3];p['word']['body']['snap_to_grid']=True;p['word']['caption']['semibold']=False
        err,_=gate.check(rules,p);self.assertEqual(len(err),8,err)
        text=rules.read_text(encoding='utf-8-sig').replace('3 条取 1、3、6','3 条取 未确认');r=self.dir/'rule';r.write_text(text,encoding='utf8');self.assertTrue(gate.check(r,load_profile())[0])
    def test_relative_inheritance_and_series(self):
        (self.dir/'base.json').write_text(json.dumps({'extends':'default','colour':{'series_pick':{'3':[1,2,6]}}}));p=self.dir/'child.json';p.write_text('{"extends":"base.json"}')
        prof=load_profile(p); expected=[prof['colour']['palette'][i] for i in (0,1,5)]
        self.assertEqual(palette.series_colours(prof,3),expected);self.assertEqual(palette.class_colours(prof,3),expected);self.assertEqual(palette.grades(range(3),prof),expected)
        p.write_text('{"extends":"./child.json"}');self.assertRaises(SystemExit,load_profile,p)
    def test_exceptions_and_binding(self):
        p=load_profile(str(self.sample)); es,free=deck.load_exceptions(p);self.assertEqual((len(es),len(free)),(3,0));self.assertFalse(deck.excepted(es,1,[],'alpha'))
        binds={'overlay':{'absent':True},'marker':{'absent':True},'ribbon':{'slide':1,'ids':[3]}}
        es=mapping.bound_exceptions(p,binds,{1:{'3'}});chain=[('sp','3','band')];self.assertEqual(deck.excepted(es,1,chain,'alpha','fill')['opacity'],.75);self.assertFalse(deck.excepted(es,1,chain,'alpha','line'))
        test,_=deck.load_exceptions({'colour':{'alpha_exceptions':[{'id':3,'shape':'axis','slide':1,'keep':['alpha']}]}})
        self.assertFalse(deck.excepted(test,1,chain+[('grpSp','4','axis')],'alpha'));self.assertTrue(deck.excepted(test,1,[('sp','3','axis')],'alpha'))
    def test_scoped_colour_command_chart_and_rotation(self):
        axis=shape(2,'X axis',w=2*cm,h=0,geom='line',style='<a:ln>'+solid('808080')+'</a:ln>');b=shape(3,'bar',style=solid('808080'));native=shape(4,'dark',style=solid('000080'),w=2*cm,h=cm,rot='rot="5400000"')
        chart=f'<c:chartSpace {NS}><c:chart><c:ser><c:idx val="9"/><c:spPr>{grad()}</c:spPr><c:v>0.025</c:v></c:ser></c:chart></c:chartSpace>'
        make(self.src,axis+b+native,more={'ppt/slides/_rels/s1.xml.rels':rels([(1,'chart','../charts/chart1.xml')]),'ppt/charts/chart1.xml':chart})
        plan,inv=draft(self.src,self.dir/'scan');self.assertEqual(inv['slides'],[1]);self.assertEqual(inv['gradients'][0]['part'],'ppt/charts/chart1.xml');self.assertEqual(inv['gradients'][0]['id'],'9')
        self.assertEqual(plan['colours']['000080']['to'],'black');self.assertIsNone(plan['colours']['808080']['to']);self.assertEqual(plan['rules'][0]['to'],'black');self.assertEqual(next(r['box_cm'] for r in inv['uses'] if r['id']=='4'),[1.5,.5,2.5,2.5]);plan['approved']=True
        with self.assertRaisesRegex(ValueError,'unresolved'):mapping.apply(self.src,plan,self.out)
        self.assertFalse(self.out.exists());plan['rules'].append({'slide':1,'part':'ppt/slides/s1.xml','id':'3','role':'fill','hex':'808080','to':{'bar':[2,3]}})
        before=lc.sha256(self.src);report=mapping.apply(self.src,plan,self.out);self.assertEqual(report['edits'],3);self.assertEqual(lc.sha256(self.src),before)
        with zipfile.ZipFile(self.out) as z,zipfile.ZipFile(self.src) as a:
            self.assertEqual(z.read('ppt/slides/s2.xml'),a.read('ppt/slides/s2.xml'));self.assertEqual(z.read('ppt/charts/chart1.xml'),a.read('ppt/charts/chart1.xml'));self.assertIn(b'A9ADBA',z.read('ppt/slides/s1.xml'))
    def test_profile_scoped_opacity(self):
        make(self.src,shape(3,'band',style=solid('1D72B2','<a:alpha val="20000"/>')));plan,_=draft(self.src,self.dir/'scan',str(self.sample));plan['approved']=True
        with self.assertRaisesRegex(ValueError,'unbound'):mapping.apply(self.src,plan,self.out)
        plan['bindings'].update(overlay={'absent':True},marker={'absent':True},ribbon={'slide':1,'ids':[3]});mapping.apply(self.src,plan,self.out)
        with zipfile.ZipFile(self.out) as z:self.assertIn(b'75000',z.read('ppt/slides/s1.xml'))
    def test_theme_inheritance_and_visibility(self):
        ov='<p:clrMapOvr><a:overrideClrMapping tx1="accent2"/></p:clrMapOvr>'
        style='<a:ln><a:solidFill><a:schemeClr val="tx1"><a:shade val="80000"/><a:alphaMod val="0"/></a:schemeClr></a:solidFill></a:ln>'
        s=shape(3,'theme',style=solid('000080','<a:alphaOff val="-100000"/>')+style)
        more={'ppt/slides/_rels/s1.xml.rels':rels([(1,'slideLayout','../slideLayouts/l.xml')]),'ppt/slideLayouts/l.xml':f'<p:sldLayout {NS}>{ov}</p:sldLayout>', 'ppt/slideLayouts/_rels/l.xml.rels':rels([(1,'slideMaster','../slideMasters/m.xml')]),'ppt/slideMasters/m.xml':f'<p:sldMaster {NS}><p:clrMap tx1="accent1"/></p:sldMaster>','ppt/slideMasters/_rels/m.xml.rels':rels([(1,'theme','../theme/t.xml')]),'ppt/theme/t.xml':f'<a:theme {NS}><a:themeElements><a:clrScheme><a:accent1><a:scrgbClr r="50000" g="0" b="0"/></a:accent1><a:accent2><a:srgbClr val="FFFFFF"/></a:accent2></a:clrScheme></a:themeElements></a:theme>'};make(self.src,s,'<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>',more)
        d=lc.Deck(self.src);part=d.slide_parts[0];th=d.theme_of(part);i=lc.walk(d.xml(part),th)[0]
        with contextlib.closing(deck.Deck(self.src)) as rd:
            paints=deck.colour_uses(rd,1,part,{});self.assertEqual(i.line()['colour'],next(u.hex for u in paints if u.role=='line'));self.assertEqual(th.colours['accent1'],'BC0000');self.assertEqual(th.clrmap['tx1'],'accent1')
        self.assertIs(i.fill()['visible'],False);self.assertIs(i.line()['visible'],False)
    def test_text_group_and_missing_glyph(self):
        class Face:
            baseline_em=.98
            def bounds(self,c):return (0,0,.6,1)
            def advance(self,c):return .6
        class Fonts:
            def get(self,*a):return Face()
        theme=lc.Theme(None,{});leaf=X(slide(shape(7,'label',text='A'))).find('.//p:sp',lc.NS)
        def bbox(scale,fonts):return lc.Item(leaf,lc.Affine.scale(scale,scale),leaf,1,theme).ink_bbox(fonts)
        for scale in (1,2):
            bb=bbox(scale,Fonts());self.assertAlmostEqual((bb[2]-bb[0])/lc.EMU_PT,9.5*.6)
        with mock.patch.object(Face,'bounds',return_value=None),self.assertRaisesRegex(ValueError,'unverified ink'):bbox(2,Fonts())
    def test_text_inherits_defaults_property_by_property(self):
        theme=lc.Theme(None,{});theme.fonts={'+mn-lt':'Minor','+mj-lt':'Major'}
        theme.default_style=X(f'<p:defaultTextStyle {NS}><a:lvl1pPr algn="r"><a:defRPr sz="1400" b="1"/></a:lvl1pPr></p:defaultTextStyle>');theme.other_style=X(f'<p:otherStyle {NS}><a:lvl1pPr><a:defRPr sz="1100"/></a:lvl1pPr></p:otherStyle>')
        s=X(f'<p:sp {NS}><p:style><a:fontRef idx="major"/></p:style><p:txBody><a:lstStyle><a:lvl1pPr><a:defRPr sz="700"/></a:lvl1pPr></a:lstStyle><a:p><a:r><a:rPr i="1"/><a:t>x</a:t></a:r></a:p></p:txBody></p:sp>');p=lc.paragraphs(s.find('p:txBody',lc.NS),theme)[0];r=p.runs[0];self.assertEqual((p.algn,r.size,r.bold,r.italic,r.face),('r',7,True,True,'Major'))

    def test_table_and_arc_fail_closed(self):
        frame=X(f'<p:graphicFrame {NS}><a:tbl><a:tr><a:tc><a:txBody><a:p><a:r><a:t>table</a:t></a:r></a:p></a:txBody></a:tc></a:tr></a:tbl></p:graphicFrame>');i=lc.Item(frame,lc.Affine(),frame,0,None);self.assertEqual(i.text(),'table');self.assertRaises(ValueError,i.ink_bbox,None)
        geo='<a:custGeom><a:pathLst><a:path w="10" h="10"><a:moveTo><a:pt x="0" y="0"/></a:moveTo><a:arcTo/></a:path></a:pathLst></a:custGeom>';i=lc.walk(X(slide(shape(8,'arc',geom=geo))),None)[0];self.assertRaisesRegex(ValueError,'arcTo',i.paths)
    def test_actual_layout(self):
        geo='<a:custGeom><a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="80"/></a:moveTo><a:lnTo><a:pt x="100" y="15"/></a:lnTo></a:path></a:pathLst></a:custGeom>'
        stroke='<a:ln w="6000">'+solid('1D72B2')+'</a:ln>'
        s=shape(1,'frame',w=2*cm,h=2*cm)+shape(2,'curve',w=2*cm,h=2*cm,geom=geo,style=stroke)+shape(3,'label',x=cm,y=3*cm,text='legend')+shape(4,'key',w=cm//2,h=0,geom='line',style=stroke)+shape(5,'bar1',x=cm*3//2,y=2*cm,w=cm//4,h=cm)+shape(6,'bar2',x=2*cm,y=cm,w=cm//4,h=2*cm)
        make(self.src,s);spec={'slide':1,'figure_kind':'main','frame':'1','members':{'2':'data','3':'legend','4':'legend_line','5':'bar','6':'bar'},'bar_rows':[['5','6']]};plan={'source_sha256':lc.sha256(self.src),'panels':[spec]}
        stats=layout.apply(self.src,plan,self.out,str(self.sample));self.assertEqual(stats['panels'][0]['normalized_points_checked'],2);self.assertLess(stats['max_point_error_emu'],3)
        d=lc.Deck(self.out);part=d.slide_parts[0];i={s.id:s for s in lc.walk(d.xml(part),d.theme_of(part))};self.assertEqual(i['1'].ext,(round(4.2*cm),round(3.2*cm)));self.assertEqual(i['1'].line()['w'],7620);self.assertEqual(i['4'].ext[0],86400);self.assertEqual(i['3'].el.find('.//a:rPr',lc.NS).get('sz'),'600');self.assertAlmostEqual(i['5'].ext[0]/(i['6'].centre[0]-i['5'].centre[0]),.85,places=4)
        plan['source_sha256']='stale';self.assertRaises(ValueError,layout.apply,self.src,plan,self.dir/'bad.pptx','default');self.assertFalse((self.dir/'bad.pptx').exists())
    def test_indexed_png(self):
        im=Image.new('P',(3,1));im.putdata([1,0,1]);im.putpalette([255,127,3,0,1,2]+[0]*762);buf=io.BytesIO();im.save(buf,'PNG',transparency=0)
        out,digest=mapping.indexed_png(buf.getvalue(),{'0':{'palette':1},'1':{'palette':6}},load_profile());self.assertEqual(digest,hashlib.sha256(bytes([1,0,1])).hexdigest());im2=Image.open(io.BytesIO(out));self.assertEqual(im2.tobytes(),im.tobytes());self.assertEqual(im2.info['transparency'],0);self.assertEqual(im2.getpalette()[:3],[29,114,178]);self.assertRaises(ValueError,mapping.indexed_png,buf.getvalue(),{'0':'keep'},load_profile())
    def test_indexed_scalar_coordinates(self):
        im=Image.new('P',(3,1));im.putdata([0,1,2]);im.putpalette([10,20,30,40,50,60,70,80,90]+[0]*759);buf=io.BytesIO();im.save(buf,'PNG')
        out,_=mapping.indexed_png(buf.getvalue(),{'0':1,'1':.4,'2':0},load_profile(),'indexed_scalar');im2=Image.open(io.BytesIO(out));self.assertEqual(im2.tobytes(),bytes([0,1,2]));self.assertEqual(bytes(im2.getpalette()[:9]).hex().upper(),'C56E6FB0DEDA1D72B2')

    def test_real_package_two_stage_and_bitmap(self):
        # Real OPC package authored and independently reopened by python-pptx, never by Office.
        from pptx import Presentation
        from pptx.enum.shapes import MSO_SHAPE
        from pptx.dml.color import RGBColor
        from pptx.util import Cm
        prs=Presentation();prs.slide_width=Cm(18);s=prs.slides.add_slide(prs.slide_layouts[6]);frame=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Cm(1),Cm(1),Cm(3),Cm(3));frame.name='plot frame'
        curve=s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Cm(1.2),Cm(1.3),Cm(.3),Cm(1.5));curve.name='data bar';curve.fill.solid();curve.fill.fore_color.rgb=RGBColor.from_string('0088CD')
        img=Image.new('P',(3,1));img.putpalette([200,11,11,22,22,222]+[0]*762);img.putdata([0,1,0]);stream=io.BytesIO();img.save(stream,'PNG');stream.seek(0);pic=s.shapes.add_picture(stream,Cm(6),Cm(1),Cm(3),Cm(1));prs.save(self.src)
        plan,inv=draft(self.src,self.dir/'scan');plan['approved']=True
        for k,item in plan['colours'].items(): item['to']='keep'
        plan['rules']=[dict(slide=1,part='ppt/slides/slide1.xml',id=str(curve.shape_id),role='fill',hex='0088CD',to={'bar':[1,2]})]
        media=inv['pictures'][0]['media'];plan['rasters']=[dict(part=media,slide=1,id=str(pic.shape_id),kind='indexed_classes',entries={'0':{'palette':1},'1':{'palette':6}})]
        mid=self.dir/'mapped.pptx';rep=mapping.apply(self.src,plan,mid);self.assertIn(media,rep['unchanged_raster_indices']);s2=Presentation(mid).slides[0];self.assertEqual(str(s2.shapes[1].fill.fore_color.rgb),'1D72B2');outimg=Image.open(io.BytesIO(s2.shapes[2].image.blob));self.assertEqual(outimg.tobytes(),bytes([0,1,0]));self.assertEqual(outimg.getpalette()[:3],[29,114,178])
        geom={'source_sha256':lc.sha256(mid),'panels':[{'slide':1,'frame':str(frame.shape_id),'members':{str(curve.shape_id):'bar'}}]};layout.apply(mid,geom,self.out,'default');s3=Presentation(self.out).slides[0];self.assertEqual((s3.shapes[0].width,s3.shapes[0].height),(4*cm,round(3.6*cm)));self.assertEqual(s2.shapes[2].image.blob,s3.shapes[2].image.blob)

    def test_group_effect_not_double_counted(self):
        s=shape(2,'text',text='A').replace('<a:rPr sz="950"/>','<a:rPr sz="950"><a:effectLst><a:glow/></a:effectLst></a:rPr>');g='<p:grpSp><p:nvGrpSpPr><p:cNvPr id="1" name="group"/></p:nvGrpSpPr><p:grpSpPr/>'+s+'</p:grpSp>';make(self.src,g);_,inv=draft(self.src,self.dir/'scan');self.assertEqual([e['id'] for e in inv['effects']],['2'])

if __name__=='__main__': unittest.main(verbosity=2)
