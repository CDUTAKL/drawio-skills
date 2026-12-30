"""Portable checks for editability, renderer separation, controls and stale output."""
from pathlib import Path
import json
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from zipfile import ZipFile

from lxml import etree as ET
from PIL import Image
from pptx import Presentation

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from pptx_control import original_svg, outside, symbol_faces, summarize, glyph_probes
from pptx_face import verify_anonymous
from pptx_mixed import explicit_cjk
from pptx_labels import named_cjk_changes
from pptx_fit import candidates, ink_motion
from pptx_print import binding, main, prepare, print_svg, validate
from pptx_print_check import check


XML = """<svg width="680" height="210" viewBox="0 0 680 210" xmlns="http://www.w3.org/2000/svg">
<rect x="30" y="80" width="160" height="80" fill="#DCE9F0" rx="7"/>
<path d="M200 100H400V60H490" stroke="#245566" stroke-width="1.5" fill="none"/>
<text x="115" y="120" text-anchor="middle" font-family="Arial, Songti SC" font-size="24">负荷 MAE</text>
<text x="540" y="66" font-family="Arial" font-size="24">x<tspan font-size="15" baseline-shift="sub">i</tspan></text>
</svg>"""


class ReadbackCases(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name)
        self.src = self.root/'graph.svg'
        self.src.write_text(XML,encoding='utf8')
        self.work = self.root/'draft'
        self.work.mkdir()
        self.ppt,self.layout = prepare([self.src],self.work,'standard')

    def test_rebuild_without_art_and_retain_mixed_faces(self):
        self.src.unlink()
        self.assertEqual(self.layout,dict(profile='standard',canvases=[[680,210]]))
        with ZipFile(self.ppt) as package:
            self.assertFalse(any(name.startswith(('ppt/media/','ppt/embeddings/')) for name in package.namelist()))
        deck = Presentation(self.ppt)
        q = next(s for s in deck.slides[0].shapes if '负荷' in getattr(s,'text',''))
        run, = q.text_frame.paragraphs[0].runs
        run._r.rPr.xpath('./a:ea')[0].set('typeface','苹方-简')
        run.text = '实测 RMSE'
        q.left += 3500
        deck.save(self.ppt)
        main(['render',str(self.ppt),str(self.root/'new'),'--svg-only'])
        svg = ET.parse(str(self.root/'new/page001.svg'))
        tag = svg.find('{*}text')
        self.assertEqual('实测 RMSE',''.join(tag.itertext()))
        self.assertEqual('PingFang SC',tag.get('font-family'))
        self.assertEqual('Arial',tag[0].get('font-family'))
        self.assertEqual('sub',svg.findall('{*}text')[1][0].get('baseline-shift'))
        self.assertFalse(svg.findall('.//{*}image'))

    def test_canvas_and_render_budget(self):
        for pair in ([0,100],[float('nan'),10],[5000,5000],[True,70],[0.01,20],[40,50,3]):
            with self.subTest(pair=pair),self.assertRaises(ValueError):
                validate(dict(self.layout,canvases=[pair]),1,3)
        for layout in (dict(self.layout,source=self.src.name),dict(self.layout,profile='web'),
                       dict(self.layout,canvases=[])):
            with self.assertRaises(ValueError):
                validate(layout,1,1)
        for scale in (0,True,13,float('inf')):
            with self.assertRaises(ValueError):
                validate(self.layout,1,scale)

    def test_no_hidden_slide_or_duplicate_id(self):
        deck = Presentation(self.ppt)
        q = deck.slides[0].shapes[0]
        q._element.xpath('.//p:cNvPr')[0].set('hidden','1')
        with self.assertRaisesRegex(ValueError,'Page 1 object'):
            print_svg(deck,0,[680,210],'standard')
        deck = Presentation(self.ppt)
        nodes = deck.slides[0].shapes._spTree.xpath('.//p:cNvPr')
        nodes[1].set('id',nodes[0].get('id'))
        with self.assertRaisesRegex(ValueError,'Duplicate'):
            print_svg(deck,0,[680,210],'standard')

    def test_bind_native_file_scale_layout_and_every_output(self):
        for suffix in ('png','pdf','svg'):
            (self.work/f'page001.{suffix}').write_bytes(b'first')
        record = binding(self.ppt,self.layout,self.work,3)
        (self.work/'render.json').write_text(json.dumps(record),encoding='utf8')
        for suffix in ('svg','png','pdf'):
            file = self.work/f'page001.{suffix}'
            file.write_bytes(b'changed')
            with self.assertRaisesRegex(ValueError,'Stale'):
                check(self.ppt,self.layout,[self.src],self.work,self.root/'qa')
            file.write_bytes(b'first')
        deck = Presentation(self.ppt)
        deck.slides[0].shapes[0].left += 1
        deck.save(self.ppt)
        with self.assertRaisesRegex(ValueError,'Stale'):
            check(self.ppt,self.layout,[self.src],self.work,self.root/'qa')

    def test_failed_output_cleaned_and_existing_directory_not_replaced(self):
        marker = self.work/'keep'
        marker.write_bytes(b'keep')
        with self.assertRaises(FileExistsError):
            main(['create',str(self.work),str(self.src)])
        with patch('pptx_print.shutil.which',return_value=None),self.assertRaises(RuntimeError):
            main(['render',str(self.ppt),str(self.root/'failed')])
        self.assertEqual(marker.read_bytes(),b'keep')
        self.assertFalse((self.root/'failed').exists())


    def test_named_fallback_does_not_pass_just_because_it_is_another_known_font(self):
        source = explicit_cjk("Arial, '苹方-简', Songti SC")
        self.assertEqual(source,'PingFang SC')
        self.assertIsNone(explicit_cjk('Arial, Helvetica'))
        label = dict(runs=[dict(text='A 功率',cjkFamily=source)])
        glyphs = [dict(c='A',font='ArialMT'),dict(c='功',font='XYZ+PingFangSC-Bold'),
                  dict(c='率',font='SongtiSC-Regular')]
        self.assertEqual(named_cjk_changes(label,glyphs),[
            dict(index=3,character='率',expected='PingFang SC',actual='SongtiSC-Regular')])
        glyphs[-1]['font'] = 'CairoFont-0-0'
        self.assertEqual(named_cjk_changes(label,glyphs),[])
        label['runs'][0].pop('cjkFamily')
        glyphs[-1]['font'] = 'NotoSansCJKsc-Regular'
        self.assertEqual(named_cjk_changes(label,glyphs),[])

    def test_detect_anonymous_cjk_from_explicit_secondary_family(self):
        label = dict(shape=5,runs=[dict(text='字',family='Arial',cjkFamily='Songti SC')])
        font = 'CairoFont-1-1'
        with patch('pptx_face.outlines',return_value={(font,'字'):{'match'}}),patch(
                'pptx_face.samples',return_value={'字':{'match'}}) as probe:
            proof = verify_anonymous(None,[label])(label,[dict(c='字',font=font)])
            self.assertEqual(proof['characters'],1)
            probe.assert_called_once_with('Songti SC',False,False,'字')

    def test_anonymous_cjk_needs_all_actual_outlines(self):
        page = object()
        label = dict(shape=9,runs=[dict(text='负荷',family='PingFang SC')])
        font = 'CairoFont-2-1'
        got = [dict(c=c,font=font) for c in '负荷']
        actual = {(font,'负'):{'alpha'},(font,'荷'):{'beta'}}
        for expected in ({},{'负':{'alpha'}},{'负':{'alpha'},'荷':{'wrong'}}):
            with patch('pptx_face.outlines',return_value=actual),patch('pptx_face.samples',return_value=expected):
                self.assertIsNone(verify_anonymous(page,[label])(label,got))
        with patch('pptx_face.outlines',return_value=actual),patch(
                'pptx_face.samples',return_value={'负':{'alpha'},'荷':{'beta'}}):
            self.assertEqual(verify_anonymous(page,[label])(label,got)['characters'],2)
        with patch('pptx_face.outlines',side_effect=ValueError):
            self.assertIsNone(verify_anonymous(page,[label]))

    def test_control_rejects_external_art_and_keeps_local_references(self):
        self.src.write_text(XML.replace('</svg>','<use href="#inside"/></svg>'),encoding='utf8')
        self.assertIn(b'#inside',original_svg(self.src))
        for child in ('<use href="file:///other.svg"/>','<script/>','<image/>','<foreignObject/>'):
            self.src.write_text(XML.replace('</svg>',child+'</svg>'),encoding='utf8')
            with self.assertRaises(ValueError):
                original_svg(self.src)
        chars = [dict(c='A',box=[10,8,18,15]),dict(c=')',box=[18,8,22,15])]
        self.assertEqual(outside(chars,[0,0,19,20]),[dict(index=2,character=')',center=[20.,11.5])])


    def test_only_real_nonanonymous_symbol_font_changes_are_reported(self):
        x = [dict(c=c,font=f) for c,f in zip('1°（）',('Arial','AAAAAA+Helvetica','Type3','CairoFont-1-0'))]
        y = [dict(c=c,font='PingFangSC-Regular') for c in '1°（）']
        self.assertEqual(symbol_faces(x,y),[dict(index=2,character='°',originalFont='Helvetica',
                                                   exportFont='PingFangSC-Regular')])

    def test_symbol_diagnostics_are_anchored_to_original_and_never_expand_the_gate(self):
        image = Image.new('RGB',(80,40),'white')
        image.paste('black',(61,11,65,26))
        line = [dict(c='A',box=[24,10,31,26]),dict(c=')',box=[60,10,66,26])]
        frozen = [15,7,62,27]
        probe, = glyph_probes(image,image,line,frozen)
        self.assertEqual(frozen,[15,7,62,27])
        self.assertEqual(probe['sourceBox'],[59,9,67,27])
        self.assertEqual(probe['activeRgbError'],0)
        self.assertTrue(probe['originalCenterOutside'])
        missing, = glyph_probes(image,Image.new('RGB',image.size,'white'),line,frozen)
        self.assertGreater(missing['activeRgbError'],.9)

    def test_control_does_not_turn_a_missed_region_into_a_pass(self):
        checks = [dict(kind='page',exportPassed=True,aboveLimit=False),
                  dict(kind='text',mixed=True,rotated=False,exportPassed=False,aboveLimit=True),
                  dict(kind='text',mixed=True,rotated=True,exportPassed=True,aboveLimit=False),
                  dict(kind='end-center',exportPassed=False,aboveLimit=None)]
        stats = summarize([dict(exportPagePassed=False,checks=checks)])
        self.assertEqual(stats['exportPagesPassingAllChecks'],0)
        kinds = stats['byKind']
        self.assertEqual(kinds['page']['exportPassed'],1)
        self.assertEqual(kinds['text']['total'],2)
        self.assertEqual(kinds['mixedHorizontal']['bothFailed'],1)
        self.assertEqual(kinds['mixedRotated']['exportPassed'],1)
        self.assertEqual(kinds['endpointRegions']['controlUnmeasurable'],1)

    def test_ink_axis_sign_and_low_information(self):
        a = Image.new('RGB',(40,40),'white')
        b = a.copy()
        box = [0,0,40,40]
        self.assertEqual(ink_motion(a,b,box),0)
        a.paste('navy',(11,13,21,23))
        b.paste('navy',(12,12,22,22))
        self.assertAlmostEqual(ink_motion(a,b,box),-1)
        self.assertAlmostEqual(ink_motion(a,b,box,True),1)
        c = Image.new('RGB',(40,40),'white')
        c.paste('navy',(15,20,25,30))
        self.assertEqual(ink_motion(a,c,box),0)
        options = list(candidates([dict(dx=1),dict(dx=0)], [dict(dx=1)]))
        self.assertEqual(options,[dict(dx=1),dict(dx=0)])


if __name__=='__main__':
    unittest.main()
