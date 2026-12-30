"""Offline regressions for native slides and the final exported-page gate."""
import base64
import json
import shutil
import sys
import unittest
import urllib.parse
import warnings
import zlib
import zipfile
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import pymupdf
from PIL import Image, ImageDraw
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from editable_pptx import export
from pptx_checks import endpoint_boxes, inspect_frame, reference_frame, REPLICATE_LIMIT, connection_sites
from pptx_loop import run, deck_key, preserve_verified
from pptx_review import review
from pptx_labels import CJK_FONTS, source_regions, mixed_spacing
from pptx_refine import apply_edit, dominance, options, protect_labels, refine

SVG = '<svg viewBox="0 0 720 240" xmlns="http://www.w3.org/2000/svg">{}</svg>'
TIP = ('<defs><marker id="tip" markerUnits="userSpaceOnUse" markerWidth="16" markerHeight="14" '
       'orient="auto-start-reverse" refX="16" refY="7">'
       '<path d="M0 0L16 7L0 14Z" fill="#135A79"/></marker></defs>')
LINE = '<line x1="260" y1="120" x2="460" y2="120" stroke="#135A79" stroke-width="2" {}/>'
GRAPH = '<mxGraphModel pageWidth="600" pageHeight="160"><root>{}</root></mxGraphModel>'
EDGE = ('<mxCell id="e" edge="1" value="weight" style="startArrow=block;endArrow=block;">'
        '<mxGeometry relative="1"><mxPoint x="170" y="80" as="sourcePoint"/>'
        '<mxPoint x="430" y="80" as="targetPoint"/></mxGeometry></mxCell>')


class Deck(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.svg = self.folder/'case.svg'
        self.png = self.svg.with_suffix('.png')
        self.deck = self.svg.with_suffix('.pptx')
        self.pdf = self.svg.with_suffix('.pdf')

    def shapes(self, data, **kwargs):
        self.svg.write_text(SVG.format(data), encoding='utf8')
        self.manifest = export([self.svg], self.deck, **kwargs)
        return Presentation(self.deck).slides[0].shapes

    def test_freeforms_do_not_steal_the_following_label_or_connector_id(self):
        # 仅核对文字发现不了同号问题。按 ID 调整文本框，重开后检查箭头等图元不动。
        parts = [TIP+LINE.format('marker-end="url(#tip)"'),
                 '<path d="M90 20L120 65L40 60Z" fill="#135A79"/>',
                 '<path d="M20 40Q140 10 265 80" stroke="black" fill="none"/>']
        for i,part in enumerate(parts):
            with self.subTest(kind=i):
                label = '<text x="500" y="43" font-size="24" font-family="Arial">Index</text>'
                self.shapes(part+label+LINE.format(''))
                deck = Presentation(self.deck)
                shapes = deck.slides[0].shapes
                ids = [q.shape_id for q in shapes]
                self.assertEqual(len(ids),len(set(ids)))
                idx = self.manifest[0]['labels'][0]['shape']
                selected, = [s for s in shapes if s.shape_id==idx]
                self.assertEqual(selected.text,'Index')
                fixed = [q._element.xml for q in shapes if q.shape_id!=idx]
                selected.top += 6350
                deck.save(self.deck)
                result = Presentation(self.deck).slides[0].shapes
                self.assertEqual([q._element.xml for q in result if q.shape_id!=idx],fixed)
                self.assertEqual(next(q.top for q in result if q.shape_id==idx),selected.top)

    def test_invalid_pptx_with_duplicate_ids_is_blocked_before_pixel_comparison(self):
        self.shapes('<rect width="20" height="20"/><rect x="60" width="20" height="20"/>')
        presentation = Presentation(self.deck)
        shapes = presentation.slides[0].shapes
        shapes[1]._element.xpath('.//p:cNvPr')[0].set('id',str(shapes[0].shape_id))
        presentation.save(self.deck)
        with pymupdf.open() as pdf:
            pdf.new_page(width=960,height=540)
            pdf.save(self.pdf)
        Image.new('RGB',(720,240),'white').save(self.png)
        with self.assertRaisesRegex(ValueError,'Duplicate shape ID.*slide 1'):
            review(self.deck,self.pdf,[self.png],manifest=self.manifest,evidence=[])

    def test_scripts_punctuation_and_parent_font_survive(self):
        text = ('<text x="10" y="70" font-size="32" font-family="Arial">MRG<tspan>-GCN</tspan>'
                ' H<tspan font-size="21" baseline-shift="super">(1)</tspan>'
                ' e<tspan style="baseline-shift:sub; font-size:21px">(k)</tspan>!</text>')
        box = self.shapes(text)[0]
        runs = box.text_frame.paragraphs[0].runs
        self.assertEqual(box.text,'MRG-GCN H(1) e(k)!')
        self.assertEqual([run._r.rPr.get('baseline') for run in runs],
                         [None,None,None,'40000',None,'-20000',None])
        self.assertLess(runs[3].font.size, runs[2].font.size)
        self.assertEqual(runs[-1].font.size, runs[0].font.size)
        lo = self.shapes(text, libreoffice=True)[0].text_frame.paragraphs[0].runs
        # 补偿渲染器的二次缩小，实际字号及相对位置都应保持。
        self.assertAlmostEqual(lo[3].font.size.pt*.58,runs[3].font.size.pt,delta=.02)
        self.assertAlmostEqual(lo[3].font.size.pt*int(lo[3]._r.rPr.get('baseline'))/100000,
                               runs[3].font.size.pt*.4,delta=.02)

    def test_nested_group_and_use_translate_every_object(self):
        data = ('<defs><circle id="c" cx="5" cy="5" r="5"/></defs>'
                '<g transform="translate(100,20)"><g transform="translate(8)">'
                '<rect width="10" height="10"/><use href="#c"/>'
                '<line x2="30" stroke="black"/><text y="12">X</text></g></g>')
        with self.assertWarnsRegex(UserWarning,'Unspecified'):
            shapes = self.shapes(data)
        self.assertEqual(len(shapes), 4)
        for shape in shapes:
            self.assertAlmostEqual(shape.left/6350, 33.6+108*2.5733333, delta=.01)
        self.assertEqual(shapes[0].top,shapes[1].top)
        self.assertEqual(shapes[0].top,shapes[2].begin_y)

    def test_inherited_and_run_fonts_do_not_trigger_default_warning(self):
        data = ('<g font-size="12" style="font-family:Arial">'
                '<text x="21" y="35" font-family="inherit">A<tspan font-size="inherit">B</tspan></text></g>'
                '<text x="60" y="35"><tspan font-size="15" font-family="Arial">C</tspan></text>')
        with warnings.catch_warnings():
            warnings.simplefilter('error',UserWarning)
            shapes = self.shapes(data)
        self.assertEqual([s.text for s in shapes],['AB','C'])
        self.assertEqual(self.manifest[0]['fontWarnings'],[])
        with self.assertWarnsRegex(UserWarning,'font-family on missing'):
            shapes = self.shapes('<text id="missing" font-size="20">OK</text>')
        self.assertEqual(shapes[0].text,'OK')
        self.assertEqual(self.manifest[0]['fontWarnings'][0]['missing'],['font-family'])

    def test_beziers_are_native_with_exact_cubic_elevation(self):
        path = ('<g transform="translate(10,20)"><path id="wave" fill="none" stroke="#143659" '
                'd="M10 100 Q70 10 130 100 T250 100 L290 100 c0 -50 80 -50 90 0 S500 150 545 100"/></g>')
        shapes = self.shapes(path,libreoffice=True)
        self.assertEqual(len(shapes),1)
        shape = shapes[0]
        commands = shape._element.xpath('.//a:cubicBezTo')
        self.assertEqual(len(commands),4)
        self.assertEqual(len(shape._element.xpath('.//a:lnTo')),1)
        self.assertFalse(shape._element.xpath('.//a:close'))
        # Q(10,100;70,10;130,100) 等价的两个三次控制点为 (50,40)、(90,40)。
        for point,(x,y) in zip(commands[0],[(50,40),(90,40),(130,100)]):
            self.assertAlmostEqual((shape.left+int(point.get('x')))/6350,33+(x+10)*1853/720,delta=.001)
            self.assertAlmostEqual((shape.top+int(point.get('y')))/6350,231+(y+20)*618/240,delta=.001)
        page = self.manifest[0]
        self.assertEqual(page['wires'],[])
        self.assertEqual(len(page['endpoints']),2)
        self.assertEqual(page['curves'][0]['object'],'wave')
        self.assertEqual(page['endpoints'][0]['toward'],page['curves'][0]['parts'][0][1])
        shape.left += 6350
        shape.part.package.save(str(self.deck))
        self.assertEqual(len(Presentation(self.deck).slides[0].shapes[0]._element.xpath('.//a:cubicBezTo')),4)

    def test_curve_midsection_is_checked_but_chord_is_not_a_wire(self):
        self.shapes('<path fill="none" stroke="#345" d="M100 200 Q360 40 620 200"/>',libreoffice=True)
        page = self.manifest[0]
        ref = Image.new('RGB',(1920,1080),'#eeeeee')
        actual = ref.copy()
        ImageDraw.Draw(actual).rectangle((949,529,971,551),'black')
        report = inspect_frame(ref,actual,self.png,page['endpoints'],6350,curves=page['curves'])
        self.assertFalse(report['passed'])
        self.assertEqual({c['kind'] for c in report['checks'] if not c['passed']},{'curve'})
        self.assertEqual(len(report['manualReview']),1)

    def test_unsupported_curve_identifies_page_and_path(self):
        for data,extra in [
            ('M10 20A30 60 40 0 0 70 140',''),('M20 120Q30 40 50 90Z',''),
            ('M20 120Q30 40 50 90 M60 20L90 160',''),('M20 120Q20 120 20 120',''),
            ('M20 120Q30 40 50 90','stroke-dasharray="3 4"'),
            ('M20 120Q30 40 50 90','marker-start="url(#tip)"')]:
            with self.subTest(data=data,extra=extra),self.assertRaisesRegex(ValueError,'case.svg page 1: SVG path skip'):
                self.shapes(f'<path id="skip" fill="none" stroke="black" d="{data}" {extra}/>')
            self.assertFalse(self.deck.exists())

    def test_start_end_and_vertical_triangles(self):
        shapes = self.shapes(TIP+LINE.format('marker-start="url(#tip)" style="marker-end: url(#tip)"'))
        self.assertEqual([s.name for s in shapes][1:], ['marker-start','marker-end'])
        self.assertAlmostEqual(shapes[1].left, shapes[0].begin_x, delta=2)
        self.assertAlmostEqual(shapes[2].left+shapes[2].width, shapes[0].end_x, delta=2)
        # 两个真实三角形的第一顶点在相反侧，分别朝左、朝右。
        x = [s._element.xpath('.//a:moveTo/a:pt')[0].get('x') for s in list(shapes)[1:]]
        self.assertGreater(int(x[0]), int(x[1]))
        shapes = self.shapes(TIP+'<path d="M200 40H250V160" fill="none" stroke="black" marker-end="url(#tip)"/>')
        self.assertGreater(shapes[-1].height, shapes[-1].width)
        self.assertEqual(len(self.manifest[0]['endpoints']), 2)

    def test_split_path_marks_only_first_and_last_vertices(self):
        path = ('<path d="M260 120H330 M390 120H460" fill="none" stroke="#135A79" '
                'stroke-width="2" marker-end="url(#tip)"/>')
        outside = TIP.replace('refX="16"', 'refX="0"')
        shapes = self.shapes(outside + path, libreoffice=True)
        self.assertEqual([q.name for q in shapes if q.name.startswith('marker-')], ['marker-end'])
        self.assertEqual(len(self.manifest[0]['endpoints']), 4)
        self.assertAlmostEqual(shapes[-1].left, shapes[-2].end_x, delta=1)
        shapes = self.shapes(outside + path.replace('marker-end=', 'marker-start="url(#tip)" marker-end='))
        self.assertEqual([q.name for q in shapes if q.name.startswith('marker-')], ['marker-start','marker-end'])
        self.assertAlmostEqual(shapes[1].left+shapes[1].width, shapes[0].begin_x, delta=1)
        self.assertAlmostEqual(shapes[3].left, shapes[2].end_x, delta=1)

    def test_center_roi_detects_missing_and_spurious_outward_marker(self):
        self.shapes(LINE.format(''),libreoffice=True)
        endpoints = self.manifest[0]['endpoints']
        boxes = dict(endpoint_boxes(endpoints,6350))
        self.assertEqual(boxes['end-center'],[1194,517,1240,563])
        self.assertEqual(boxes['end'],[1171,517,1217,563])
        bare = Image.new('RGB',(1920,1080),'white')
        pen = ImageDraw.Draw(bare)
        pen.rectangle((100,400,702,680),'#CFE7F2')
        pen.line((702,540,1217,540),'#135A79',5)
        arrow = bare.copy()
        ImageDraw.Draw(arrow).polygon([(1217,522),(1258,540),(1217,558)],'#135A79')
        self.assertTrue(inspect_frame(arrow,arrow,self.png,endpoints,6350)['passed'])
        for a,b in [(bare,arrow),(arrow,bare)]:
            check = inspect_frame(a,b,self.png,endpoints,6350)
            self.assertFalse(check['passed'])
            by_kind = {item['kind']:item for item in check['checks']}
            self.assertTrue(by_kind['page']['passed'])
            self.assertTrue(by_kind['end']['passed'])
            self.assertFalse(by_kind['end-center']['passed'])
            self.assertGreater(by_kind['end-center']['error'],.2)

    def test_marker_units_and_viewbox(self):
        marker = TIP.replace('userSpaceOnUse','strokeWidth').replace('orient=', 'viewBox="0 0 32 28" orient=')
        shapes = self.shapes(marker+LINE.format('marker-end="url(#tip)"'))
        self.assertAlmostEqual(shapes[1].width/6350,16*2.5733333,delta=.001)

    def test_unsupported_geometry_does_not_silently_disappear(self):
        cases = ['<g transform="rotate(45)"/>','<g clip-path="url(#clip)"/>',
                 '<text>H<tspan dy="-1em">A</tspan></text>',
                 LINE.format('marker-end="url(#broken)"'),
                 '<rect opacity=".5" width="60" height="40"/>',
                 '<defs><style>.box{fill:red}</style></defs>',
                 '<use id="recursive" href="#recursive"/>',
                 '<path d="M2 2 C4 0 3 2 4 4"/>']
        for case in cases:
            with self.subTest(case=case), self.assertRaises(ValueError):
                self.shapes(case)
            self.assertFalse(self.deck.exists())

    def test_multipage_edges_text_and_compressed_page(self):
        second = GRAPH.format('<mxCell id="a" vertex="1" value="Layer2"><mxGeometry width="70" height="40"/></mxCell>')
        compressed = zlib.compress(urllib.parse.quote(second).encode())[2:-4]
        source = self.svg.with_suffix('.drawio')
        source.write_text('<mxfile><diagram>'+GRAPH.format(EDGE)+'</diagram><diagram>'
                          +base64.b64encode(compressed).decode()+'</diagram></mxfile>', encoding='utf8')
        manifest = export([source],self.deck)
        self.assertEqual([m['reference'].name for m in manifest],['case.p1.png','case.p2.png'])
        self.assertEqual([m['labels'][0]['object'] for m in manifest],['e','a'])
        slides = Presentation(self.deck).slides
        self.assertEqual(len(slides),2)
        edge, label = slides[0].shapes
        self.assertEqual(label.text,'weight')
        self.assertEqual(str(label.fill.fore_color.rgb),'FFFFFF')
        self.assertAlmostEqual(label.left+label.width/2, 12192000/2, delta=2)
        for tag in ('headEnd','tailEnd'):
            self.assertEqual(edge._element.xpath('.//a:'+tag)[0].get('type'),'triangle')
        self.assertIn('Layer2',[s.text for s in slides[1].shapes if s.has_text_frame])
        with self.assertRaisesRegex(FileNotFoundError, 'case.p1.png'):
            run(self.folder/'missing-reference',[source])
        missing = self.folder/'missing-reference'
        self.assertFalse(list(missing.glob('selected.*')))
        errors = json.loads((missing/'qa.json').read_text())['errors']
        self.assertEqual([(e['sourcePage'],e['reference']) for e in errors],[(1,'case.p1.png'),(2,'case.p2.png')])

    def test_source_bend_branch_directions_and_crossing(self):
        trunk = '<path id="trunk" d="M260 120H460" stroke="black" fill="none"/>'
        self.shapes(TIP+trunk+'<path id="leg" d="M360 120V44H410" fill="none" stroke="black" marker-end="url(#tip)"/>')
        sites = list(connection_sites(self.manifest[0]['wires'],6350))
        junction, = [r for r in sites if r['kind']=='branch']
        self.assertEqual({d['object'] for d in junction['directions']},{'leg','trunk'})
        turn, = [r for r in sites if r['kind']=='bend']
        self.assertEqual([d['markedEnds'] for d in turn['directions']],[[],['end']])
        self.assertEqual(turn['directions'][0]['to'],turn['directions'][1]['from'])
        self.shapes(trunk+'<path id="bridge" d="M360 80V180" stroke="black" fill="none"/>')
        wire = self.manifest[0]['wires']
        frame = Image.new('RGB',(1920,1080),'#bcd')
        report = inspect_frame(frame,frame,self.png,[],6350,wires=wire)
        types = [r['kind'] for r in report['checks']]
        self.assertIn('crossing',types)
        self.assertNotIn('branch',types)
        self.assertTrue(report['passed'])
        self.assertEqual(len(report['manualReview']),1)
        self.assertEqual(len(report['checks']),len({r['id'] for r in report['checks']}))

    def test_midspan_gap_fails_without_endpoint_changes(self):
        self.shapes(LINE.format(''),libreoffice=True)
        wire = self.manifest[0]
        ref = Image.new('RGB',(1920,1080),'#eeeeee')
        ImageDraw.Draw(ref).line((702,540,1217,540),'black',7)
        actual = ref.copy()
        ImageDraw.Draw(actual).rectangle((944,535,968,545),'#eeeeee')
        report = inspect_frame(ref,actual,self.png,wire['endpoints'],6350,wires=wire['wires'])
        self.assertFalse(report['passed'])
        self.assertEqual({r['kind'] for r in report['checks'] if not r['passed']},{'interior'})

    def test_mx_stencil_and_child_edge_label_fail_closed(self):
        for cell in ('<mxCell id="a" style="shape=mxgraph.cisco.router"><mxGeometry/></mxCell>',
                     EDGE+'<mxCell id="label" parent="e" value="edge"><mxGeometry/></mxCell>'):
            self.svg.write_text(GRAPH.format(cell), encoding='utf8')
            with self.assertRaises(ValueError):
                export([self.svg],self.deck)
            self.assertFalse(self.deck.exists())

    def test_rgb_roi_rejects_missing_tip_and_empty_comparison(self):
        self.shapes(LINE.format(''),libreoffice=True)
        endpoints = self.manifest[0]['endpoints']
        self.assertEqual(list(endpoint_boxes(endpoints,6350))[-1], ('end',[1171,517,1217,563]))
        blank = Image.new('RGB',(1920,1080),'white')
        self.assertFalse(inspect_frame(blank,blank,self.png,[],6350)['passed'])
        image = blank.copy()
        pen = ImageDraw.Draw(image)
        pen.rectangle((100,400,702,680),'#CFE7F2')
        pen.line((702,540,1217,540),'#135A79',5)
        expected = image.copy()
        ImageDraw.Draw(expected).polygon([(1176,522),(1217,540),(1176,558)],'#135A79')
        self.assertTrue(inspect_frame(expected,expected,self.png,endpoints,6350)['passed'])
        checks = inspect_frame(expected,image,self.png,endpoints,6350)['checks']
        self.assertEqual(REPLICATE_LIMIT,.035)
        self.assertTrue(checks[0]['passed'])
        self.assertFalse(checks[-1]['passed'])
        self.assertGreater(checks[-1]['error'],.2)

    def test_invalid_custom_roi_and_aspect_fail_closed(self):
        image = Image.new('RGB',(1920,1080),'blue')
        self.png.with_suffix('.regions.json').write_text('[[-1,0,9,9]]')
        with self.assertRaisesRegex(ValueError,'Invalid crop'):
            inspect_frame(image,image,self.png,[],6350)
        image.save(self.png)
        with self.assertRaisesRegex(ValueError,'aspect mismatch'):
            reference_frame(self.png,3)

    def test_source_aspect_corrects_only_subpixel_raster_rounding(self):
        for size in [(925,521),(925,520),(1853,1043),(1920,1080),(521,925)]:
            with self.subTest(size=size):
                Image.new('RGB',size,'black').save(self.png)
                raw = self.png.read_bytes()
                geometry = {}
                portrait = size[0]<size[1]
                frame = reference_frame(self.png, 9/16 if portrait else 16/9, geometry=geometry)
                self.assertEqual(geometry['size'],[586,1042] if portrait else [1853,1042])
                self.assertEqual(geometry['offset'],[667,19] if portrait else [33,19])
                self.assertEqual(geometry['mode'],'exact' if size==(1920,1080) else 'rounded-raster')
                self.assertLess(geometry['rasterDeviationPx'],1)
                self.assertEqual(frame.getpixel(tuple(geometry['offset'])),(0,0,0))
                self.assertEqual(self.png.read_bytes(),raw)
        # 原先按图片宽度的 0.2% 放行，在高清图上会掩盖实际裁边。
        for size in ((1920,1081),(3840,2163),(3840,2159)):
            Image.new('RGB',size,'black').save(self.png)
            with self.assertRaisesRegex(ValueError,'aspect mismatch'):
                reference_frame(self.png,16/9)

    def test_typography_pass_must_never_move_a_marker_or_change_the_text(self):
        label = '<text x="500" y="50" font-family="Arial" font-size="25">Index</text>'
        self.shapes(TIP+LINE.format('marker-end="url(#tip)"')+label)
        Image.new('RGB',(720,240),'blue').save(self.png)
        def render(cmd,**kwargs):
            with pymupdf.open() as doc:
                doc.new_page(width=960,height=540)
                doc.save(Path(cmd[-1]).with_suffix('.pdf'))
        for cause in ('tip','letter'):
            folder = self.folder/cause
            def wrong(ppt,pdf,refs,next_deck,*,evidence,**kwargs):
                deck = Presentation(ppt)
                shapes = deck.slides[0].shapes
                if cause=='tip':
                    shapes[1].left += 1
                else:
                    shapes[2].text = 'Other'
                if next_deck:
                    deck.save(next_deck)
                evidence.append(dict(passed=True))
                return [1],1
            with self.subTest(cause=cause), patch('pptx_loop.subprocess.run',side_effect=render), patch('pptx_loop.review',side_effect=wrong):
                with self.assertRaisesRegex(ValueError,'Unexpected artwork change'):
                    run(folder,[self.svg])
                self.assertIsNone(json.loads((folder/'qa.json').read_text())['selected'])
                self.assertFalse(list(folder.glob('selected.*')))

    def test_duplicate_cycle_ignores_zip_order_and_discards_pending_round(self):
        self.shapes('<text x="500" y="50" font-family="Arial" font-size="25">Cycle</text>'+LINE.format(''))
        Image.new('RGB',(720,240),'blue').save(self.png)
        folder = self.folder/'cycle'
        def render(cmd,**kwargs):
            with pymupdf.open() as doc:
                doc.new_page(width=960,height=540)
                doc.save(Path(cmd[-1]).with_suffix('.pdf'))
        def cycle(ppt,pdf,refs,next_deck,*,evidence,**kwargs):
            evidence.append(dict(passed=True))
            if ppt.name == 'round1.pptx':
                deck = Presentation(ppt)
                deck.slides[0].shapes[0].left += 6350
                deck.save(next_deck)
                return [2],1
            # 第二次调整回到初始幻灯片。ZIP 条目顺序不同不应触发第三次导出。
            first = folder/'round1.pptx'
            with zipfile.ZipFile(first) as a,zipfile.ZipFile(next_deck,'w') as b:
                for name in reversed(a.namelist()):
                    b.writestr(name,a.read(name))
            self.assertNotEqual(first.read_bytes(),next_deck.read_bytes())
            self.assertEqual(deck_key(first),deck_key(next_deck))
            return [1],1
        with patch('pptx_loop.subprocess.run',side_effect=render) as renderer,patch('pptx_loop.review',side_effect=cycle):
            report = run(folder,[self.svg])
        self.assertEqual(renderer.call_count,2)
        self.assertEqual(report['selected'],2)
        self.assertEqual(report['duplicateOf'],1)
        self.assertEqual(report['stopReason'],'duplicate-candidate')
        self.assertFalse(list(folder.glob('round3.*')))
        self.assertEqual((folder/'selected.pptx').read_bytes(),(folder/'round2.pptx').read_bytes())
        self.assertEqual((folder/'selected.pdf').read_bytes(),(folder/'round2.pdf').read_bytes())

    def test_no_round_artifacts_if_renderer_produced_no_pdf(self):
        self.shapes(LINE.format(''))
        Image.new('RGB',(720,240),'blue').save(self.png)
        folder = self.folder/'no-render'
        with patch('pptx_loop.subprocess.run'), self.assertRaises(FileNotFoundError):
            run(folder,[self.svg])
        self.assertEqual([p.name for p in folder.iterdir()],['qa.json'])
        self.assertIsNone(json.loads((folder/'qa.json').read_text())['selected'])

    def test_unset_font_stops_promotion_even_if_whole_page_passes(self):
        with self.assertWarns(UserWarning):
            self.shapes('<text id="tiny" x="200" y="33">small</text>')
        Image.new('RGB',(720,240),'#005588').save(self.png)
        def render(cmd,**kwargs):
            with pymupdf.open() as doc:
                page = doc.new_page(width=960,height=540)
                page.draw_rect((16.5,115.5,943,424.5),color=None,fill=(0,85/255,136/255))
                doc.save(Path(cmd[-1]).with_suffix('.pdf'))
        folder = self.folder/'font-risk'
        with patch('pptx_loop.subprocess.run',side_effect=render),self.assertWarns(UserWarning),self.assertRaisesRegex(ValueError,'font-family'):
            run(folder,[self.svg])
        report = json.loads((folder/'qa.json').read_text())
        self.assertEqual(report['stopReason'],'unspecified-font')
        item, = report['fontWarnings']
        self.assertEqual((item['object'],item['anchor'],item['sourcePage']),('tiny',[200,33],1))
        self.assertEqual(item['missing'],['font-family','font-size'])
        self.assertTrue(report['rounds'][0]['pages'][0]['checks'][0]['passed'])
        self.assertFalse(report['rounds'][0]['passed'])
        self.assertIsNone(report['selected'])
        self.assertFalse(list(folder.glob('selected.*')))

    def formula_fixture(self,case='correct'):
        """从独立的 PDF 排版生成参考与变体，不依赖操作系统中文字体或 LibreOffice。"""
        if case=='correct':
            self.shapes('<g font-family="Arial" font-size="24"><text id="first" x="100" y="132">'
                        'X<tspan font-size="17" baseline-shift="super">2</tspan></text>'
                        '<text id="second" x="390" y="132">X<tspan font-size="17" '
                        'baseline-shift="sub">2</tspan></text></g>',libreoffice=True)
        target=self.folder/f'{case}.pdf'
        with pymupdf.open() as pdf:
            page=pdf.new_page(width=960,height=540)
            page.draw_rect((16.5,115.5,943,424.5),color=None,fill=(.85,.9,.95))
            for i,x in enumerate((100,390)):
                if case=='empty' or case=='missing' and i==1:continue
                if case=='duplicate' and i==1:x=100
                first=(33+x*1853/720)/2
                y=(231+132*618/240)/2
                size=24*1853/1440
                small=17*1853/1440
                page.insert_text((first,y),'X',fontsize=size)
                dx=pymupdf.get_text_length('X',fontsize=size)
                shift=small*(.4 if i==0 else -.2)
                if case=='flat' and i==1:shift=0
                if case=='wrong' and i==0:shift*=-1
                if case=='missing-digit' and i==0:continue
                page.insert_text((first+dx,y-shift),'2',fontsize=small)
                if case=='hidden' and i==0:
                    page.draw_rect((first+dx,y-shift-small,first+dx+small,y-shift+small),
                                   color=None,fill=(.85,.9,.95))
            pdf.save(target)
            if case=='correct':
                pix=page.get_pixmap(matrix=pymupdf.Matrix(2,2))
                Image.frombytes('RGB',(pix.width,pix.height),pix.samples).crop((33,231,1886,849)).save(self.png)
        return target

    def axis_fixture(self,case='correct'):
        """基于 PDF 独立绘制两种轴向。验证失败时不能移动原始检查框。"""
        if case=='correct':
            self.shapes('<g font-family="Arial" font-size="24">'
                        '<text x="130" y="55" transform="rotate(90 130 55)">'
                        'R<tspan font-size="17" baseline-shift="super">2</tspan></text>'
                        '<text x="595" y="186" transform="rotate(-90 595 186)">'
                        'X<tspan font-size="17" baseline-shift="sub">3</tspan></text></g>',
                        libreoffice=True)
        target=self.folder/f'axis-{case}.pdf'
        with pymupdf.open() as doc:
            page=doc.new_page(width=960,height=540)
            page.draw_rect((16.5,115.5,943,424.5),color=None,fill=(.85,.9,.95))
            for s,x,y,base,digit in [(1,130,55,'R','2'),(-1,595,186,'X','3')]:
                if case=='empty':continue
                ux=1852.8/1440
                left=(33+x*1853/720)/2
                top=(231+y*618/240)/2
                size,small=24*ux,17*ux
                step=pymupdf.get_text_length(base,fontsize=size)
                angle=270 if s==1 else 90
                if case=='inverted':
                    angle=360-angle
                    top+=s*(step+pymupdf.get_text_length(digit,fontsize=small))
                    s=-s
                if case=='sideways':left+=s*size*.14
                if case=='too-far':left+=s*size*.45
                if case=='along':top+=s*size*.15
                shift=small*(.4 if digit=='2' else -.2)
                if case=='wrong-script':shift*=-1
                if case=='script-gap':step+=small*.72
                page.insert_text((left,top),base,fontsize=size,rotate=angle)
                page.insert_text((left+s*shift,top+s*step),digit,fontsize=small,rotate=angle)
            doc.save(target)
            if case=='correct':
                pix=page.get_pixmap(matrix=pymupdf.Matrix(2,2))
                Image.frombytes('RGB',(pix.width,pix.height),pix.samples).crop((33,231,1886,849)).save(self.png)
        return target

    def test_vertical_axes_read_direction_and_script_sign_from_pdf(self):
        original=self.axis_fixture()
        results=[]
        review(self.deck,original,[self.png],manifest=self.manifest,evidence=results)
        self.assertTrue(results[0]['passed'],results[0]['checks'])
        labels=results[0]['checks'][1:]
        self.assertEqual([c['sourceDirection'] for c in labels[::2]],[[0,1],[0,-1]])
        self.assertEqual([c['pdfDirections'] for c in labels[::2]],[[[0,1]],[[0,-1]]])
        self.assertGreater(labels[1]['pdfShift'][0],0)
        self.assertLess(labels[3]['pdfShift'][1],0)
        for case in ('inverted','along','wrong-script','script-gap','empty','too-far'):
            with self.subTest(case=case):
                rows=[]
                _,moves=review(self.deck,self.axis_fixture(case),[self.png],manifest=self.manifest,evidence=rows)
                checks=rows[0]['checks']
                self.assertTrue(checks[0]['passed'])
                self.assertFalse(rows[0]['passed'])
                self.assertEqual([r['box'] for r in checks[1:]],[r['box'] for r in labels])
                self.assertTrue(any(c['evidence']!='matched' for c in checks[1:]))
                self.assertEqual(moves,0)

    def test_vertical_uncertain_pdf_directions_and_duplicate_instances_need_review(self):
        from pptx_labels import pdf_chars
        original=self.axis_fixture()
        for case in ('missing-direction','ambiguous','undecodable'):
            with self.subTest(case=case):
                def uncertain(page,canvas):
                    glyphs=pdf_chars(page,canvas)
                    if case=='missing-direction':
                        glyphs[0]['direction']=None
                    elif case=='ambiguous':
                        glyphs+=glyphs[:2]
                    else:
                        glyphs[0]['c']='\ufffd'
                    return glyphs
                rows=[]
                with patch('pptx_labels.pdf_chars',side_effect=uncertain):
                    _,moves=review(self.deck,original,[self.png],manifest=self.manifest,evidence=rows)
                self.assertTrue(all(c['error']<=.035 for c in rows[0]['checks']))
                self.assertFalse(rows[0]['passed'])
                self.assertTrue(rows[0]['manualReview'])
                self.assertEqual(moves,0)

    def test_axis_correction_is_bounded_and_requires_reexport(self):
        self.axis_fixture()
        draft=self.folder/'axis-draft.pptx'
        rows=[]
        _,moves=review(self.deck,self.axis_fixture('sideways'),[self.png],draft,
                       manifest=self.manifest,evidence=rows)
        self.assertFalse(rows[0]['passed'])
        self.assertGreaterEqual(moves,2)
        for i,(old,new) in enumerate(zip(Presentation(self.deck).slides[0].shapes,
                                        Presentation(draft).slides[0].shapes)):
            self.assertEqual((old.text,old.rotation,old.top),(new.text,new.rotation,new.top))
            self.assertAlmostEqual((new.left-old.left)/6350,(-1 if i==0 else 1)*24*1852.8/720*.14,delta=.05)
        self.assertFalse(list(self.folder.glob('selected.*')))

    def test_axis_native_mismatch_and_nonorthogonal_rotation_are_withheld(self):
        original=self.axis_fixture()
        for case in ('native-angle','native-shift','native-position','slanted'):
            with self.subTest(case=case):
                deck=Presentation(self.deck)
                q=deck.slides[0].shapes[0]
                if case=='native-angle':
                    q.rotation=270
                elif case=='native-shift':
                    q.text_frame.paragraphs[0].runs[1]._r.rPr.set('baseline','1000')
                elif case=='native-position':
                    q.top+=20*6350
                else:
                    q.rotation=89.9
                    self.manifest[0]['labels'][0]['angle']=89.9
                file=self.folder/f'{case}.pptx'
                deck.save(file)
                rows=[]
                review(file,original,[self.png],manifest=self.manifest,evidence=rows)
                self.assertTrue(all(c['error']<=.035 for c in rows[0]['checks']))
                self.assertFalse(rows[0]['passed'])
                self.assertEqual(bool(rows[0]['manualReview']),case=='slanted')

    def test_fixed_label_boxes_detect_script_changes_despite_page_pass(self):
        original = self.formula_fixture()
        results = []
        review(self.deck,original,[self.png],manifest=self.manifest,evidence=results)
        original_boxes = {(r['label'],r['kind']):r['box'] for r in results[0]['checks'] if 'label' in r}
        self.assertEqual(len(original_boxes),4)
        self.assertTrue(results[0]['passed'])
        for variant in ('wrong','flat','missing','missing-digit','duplicate','empty','hidden'):
            with self.subTest(variant=variant):
                results=[]
                review(self.deck,self.formula_fixture(variant),[self.png],manifest=self.manifest,evidence=results)
                checks=results[0]['checks']
                self.assertTrue(checks[0]['passed'])
                self.assertFalse(results[0]['passed'])
                for item in checks[1:]:
                    self.assertEqual(item['box'],original_boxes[item['label'],item['kind']])
                if variant in ('wrong','flat'):
                    self.assertTrue(any('direction' in i.get('failure','') for i in checks))
                if variant=='empty':
                    self.assertTrue(results[0]['manualReview'])
                    self.assertFalse(any(i['passed'] for i in checks[1:]))
                if variant=='hidden':
                    self.assertTrue(any('unverifiedGlyphs' in i for i in checks))

    def test_wrong_native_baseline_blocks_matching_pdf(self):
        original = self.formula_fixture()
        deck = Presentation(self.deck)
        deck.slides[0].shapes[0].text_frame.paragraphs[0].runs[1]._r.rPr.set('baseline','0')
        deck.save(self.deck)
        results=[]
        review(self.deck,original,[self.png],manifest=self.manifest,evidence=results)
        self.assertFalse(results[0]['passed'])
        self.assertTrue(any('native script' in i.get('failure','') for i in results[0]['checks']))

    def test_default_loop_rejects_wrong_script_and_keeps_diagnostic_pairs(self):
        self.formula_fixture()
        bad=self.formula_fixture('wrong')
        folder=self.folder/'wrong'
        def fake_render(cmd,**kwargs):
            shutil.copyfile(bad,Path(cmd[-1]).with_suffix('.pdf'))
        with patch('pptx_loop.subprocess.run',side_effect=fake_render),self.assertRaisesRegex(ValueError,'No selected'):
            run(folder,[self.svg])
        report=json.loads((folder/'qa.json').read_text())
        self.assertIsNone(report['selected'])
        self.assertFalse(list(folder.glob('selected.*')))
        for step in report['rounds']:
            checks=step['pages'][0]['checks']
            self.assertTrue(checks[0]['passed'])
            problem=next(item for item in checks if item['kind']=='superscript')
            self.assertFalse(problem['passed'])
            self.assertEqual(problem['object'],'first')
            for key in ('referenceCrop','renderedCrop'):
                self.assertTrue((folder/problem[key]).is_file())

    def test_cjk_aliases_and_source_alignment(self):
        self.shapes('<g font-size="17" font-family="PingFang SC" transform="translate(40,30)">'
                    '<text id="han" x="320" y="100" text-anchor="middle">节点</text></g>',libreoffice=True)
        label,=self.manifest[0]['labels']
        region,=source_regions(label,6350,(1920,1080))
        self.assertAlmostEqual((region['box'][0]+region['box'][2])/2,959.5,delta=1)
        for face in ('PingFangSC-Regular','STSong','NotoSerifCJKsc','SourceHanSansCN','微软雅黑','苹方-简'):
            self.assertRegex(face,CJK_FONTS)
        self.assertNotRegex('UnknownFallback',CJK_FONTS)

    def test_spacing_measures_only_extra_advance_and_preserves_native_characters(self):
        title='测点 A1 记录'
        glyphs=[dict(x=30*i,spaceEnd=None) for i in range(6)]
        glyphs[2].update(x=85,spaceEnd=77.5)
        glyphs[4].update(x=160,spaceEnd=151.5)
        gaps=mixed_spacing(title,glyphs,32)
        self.assertEqual(gaps,[dict(after=1,excessPx=7.5),dict(after=4,excessPx=8.5)])
        self.assertEqual(mixed_spacing('测点 A1 记录',glyphs,10),[])
        self.assertEqual(mixed_spacing('测点  A1  记录',glyphs,32),[])
        shapes=self.shapes(f'<text x="160" y="55" font-family="PingFang SC" font-size="32">{title}</text>')
        q=shapes[0]
        x,y=q.left,q.top
        apply_edit(q,dict(gaps={1:-375,4:-425}),6350)
        self.assertEqual((q.left,q.top),(x,y))
        self.assertEqual(q.text,title)
        self.assertEqual([(r.text,r._r.rPr.get('spc')) for r in q.text_frame.paragraphs[0].runs],
                         [('测',None),('点 ','-375'),('A',None),('1 ','-425'),('记录',None)])
        q.part.package.save(str(self.deck))
        reread=Presentation(self.deck).slides[0].shapes[0]
        self.assertEqual(reread.text,title)
        self.assertEqual(len({r.font.name for r in reread.text_frame.paragraphs[0].runs}),1)

    def test_explicit_fallback_font_and_first_face_are_retained(self):
        from pptx_mixed import office_faces
        self.assertEqual(office_faces('Arial, "Songti SC", serif'),('Arial','宋体-简'))
        self.assertEqual(office_faces('PingFang SC, Arial'),('苹方-简','苹方-简'))
        self.assertEqual(office_faces('Helvetica, Times New Roman'),('Helvetica','苹方-简'))
        self.assertEqual(office_faces('Custom Sans'),('Custom Sans','Custom Sans'))
        data = ('<text font-family="Times New Roman, Songti SC" font-size="22" x="25" y="135">'
                '流量 Q<tspan baseline-shift="sub" font-size="14">3</tspan> (mL)</text>')
        box, = self.shapes(data,libreoffice=True)
        self.assertEqual(box.text,'流量 Q3 (mL)')
        runs = box.text_frame.paragraphs[0].runs
        self.assertEqual([r.font.name for r in runs],['Times New Roman']*3)
        self.assertEqual([r._r.xpath('./a:rPr/a:ea')[0].get('typeface') for r in runs],['宋体-简']*3)
        self.assertEqual([r._r.rPr.get('lang') for r in runs],['zh-CN','en-US','en-US'])
        self.assertLess(int(runs[1]._r.rPr.get('baseline')),0)
        self.assertEqual([r['sourceSize'] for r in self.manifest[0]['labels'][0]['runs']],[22,14,22])

    def test_optional_tracking_table_never_assumes_a_substitute_face(self):
        from pptx_mixed import font_tracking, _tracking_table
        table = ((11.,.025),(15.,.015),(20.,.005))
        with patch('pptx_mixed._tracking_table',return_value=table):
            self.assertAlmostEqual(font_tracking('Hint',13),.02)
            self.assertAlmostEqual(font_tracking('Hint',1),.025)
            self.assertAlmostEqual(font_tracking('Hint',35),.005)
            self.assertIsNone(font_tracking('Hint',float('nan')))
            self.assertIsNone(font_tracking('Hint',0))
        with patch('pptx_mixed._tracking_table',return_value=((11.,1.),)):
            self.assertIsNone(font_tracking('Bad',13))
        _tracking_table.cache_clear()
        self.addCleanup(_tracking_table.cache_clear)
        with patch('pptx_mixed.shutil.which',return_value=None):
            self.assertIsNone(font_tracking('Unknown',13))
        with patch('pptx_mixed.shutil.which',return_value='/local/fc-match'), \
                patch('pptx_mixed.subprocess.run') as lookup, patch('pptx_mixed.TTFont') as font:
            lookup.return_value.stdout = 'Substitute\n/tmp/badfont.ttf\n0\n'
            self.assertIsNone(font_tracking('Missing',13))
            self.assertIsNone(font_tracking('Bad\nPath',12))
            self.assertEqual(lookup.call_count,1)
            font.assert_not_called()

    def test_mixed_gap_proposals_round_trip_original_words_sizes_and_spaces(self):
        from pptx_mixed import mixed_choices
        value = '电流 DC (mA)'
        data = (f'<text font-family="PingFang SC" font-size="20" x="325" y="135" '
                f'text-anchor="middle">{value}</text>')
        box, = self.shapes(data,libreoffice=True)
        source, = self.manifest[0]['labels'][0]['runs']
        measured = dict(mixedSpacing=[dict(after=1,excessPx=10)],baselineCorrection=-.4)
        size = box.text_frame.paragraphs[0].runs[0].font.size
        t = .015*source['size']/6350
        with patch('pptx_mixed.font_tracking',return_value=.015):
            choices = list(mixed_choices(box,[measured],6350,source))
        first = choices[0]
        self.assertAlmostEqual(first['dx'],-t/2)
        self.assertAlmostEqual(first['dy'],-.4)
        self.assertEqual(first['tracking'],round(50*t))
        self.assertEqual(first['gaps'],{1:round(50*(t-10))})
        apply_edit(box,first,6350)
        box.part.package.save(str(self.deck))
        after, = Presentation(self.deck).slides[0].shapes
        self.assertEqual((after.shape_id,after.text),(box.shape_id,value))
        pieces = after.text_frame.paragraphs[0].runs
        self.assertEqual([q.text for q in pieces],['电','流 ','DC (mA)'])
        self.assertEqual([q.font.size for q in pieces],[size]*3)
        self.assertEqual({q.font.name for q in pieces},{'苹方-简'})
        self.assertEqual(int(pieces[1]._r.rPr.get('spc')),first['tracking']+first['gaps'][1])
        self.assertEqual(list(mixed_choices(after,[measured],6350,source)),[])

    def test_mixed_gap_requires_an_isolated_measured_space_and_an_ordinary_run(self):
        from pptx_mixed import mixed_choices
        value = '样本 A'
        box, = self.shapes(f'<text font-family="PingFang SC" font-size="20" x="12" y="95">{value}</text>')
        source, = self.manifest[0]['labels'][0]['runs']
        good = dict(mixedSpacing=[dict(after=1,excessPx=10)])
        for items,run in [([good,{}],source),([good],dict(source,shift=-100)),
                          ([good],dict(source,text='不同 A')),([dict(good,manualReview='check')],source),
                          ([dict(mixedSpacing=[dict(after=1,excessPx=90)])],source),
                          ([dict(mixedSpacing=[dict(after=0,excessPx=10)])],source),
                          ([dict(mixedSpacing=good['mixedSpacing']*2)],source)]:
            self.assertEqual(list(mixed_choices(box,items,6350,run)),[])
        box.rotation=35
        self.assertEqual(list(mixed_choices(box,[good],6350,source)),[])
        self.assertEqual(box.text,value)

    def test_mixed_space_end_follows_reading_direction_and_keeps_punctuation(self):
        from pptx_mixed import mixed_choices
        from pptx_labels import pdf_chars
        from unittest.mock import Mock
        for sign in (-1,1):
            page=Mock()
            page.rect.width=1920
            page.rect.height=1080
            chars=[dict(c=c,bbox=(8,y if sign>0 else y-span,30,y+span if sign>0 else y),origin=(15,y))
                   for c,y,span in [('图',150,40),(' ',150+sign*40,10),('(',150+sign*58,12)]]
            page.get_text.return_value={'blocks':[{'lines':[dict(dir=(0,sign),wmode=0,
                                      spans=[dict(font='PingFangSC-Regular',chars=chars)])]}]}
            glyphs=pdf_chars(page,(1920,1080))
            gaps=mixed_spacing('图 (',glyphs,40,sign)
            self.assertEqual(gaps,[dict(after=0,excessPx=8)])
            self.assertEqual(mixed_spacing('图  (',glyphs,40,sign),[])
            self.assertEqual(mixed_spacing('图 (',glyphs,40,-sign),[])
            box,=self.shapes(f'<text font-family="PingFang SC" font-size="18" x="200" y="100" '
                             f'text-anchor="end" transform="rotate({sign*90} 200 100)">图 (</text>')
            source,=self.manifest[0]['labels'][0]['runs']
            with patch('pptx_mixed.font_tracking',return_value=.02):
                trial=next(mixed_choices(box,[dict(axisSpacing=gaps,baselineCorrection=.5)],6350,source))
            self.assertAlmostEqual(trial['dx'],.5)
            self.assertAlmostEqual(trial['dy'],-sign*.02*source['size']/6350)

    def test_probe_gap_rejects_bad_pdf_before_ranking_a_perfect_rgb(self):
        box, = self.shapes('<text font-family="Arial" font-size="20" x="100" y="120">A B</text>',
                           libreoffice=True)
        src = self.manifest[0]['labels'][0]
        box0 = source_regions(src,6350,(1920,1080))[0]['box']
        title = dict(label=src['id'],shape=box.shape_id,kind='text',error=.8,limit=.035,
                     passed=False,evidence='matched',box=box0,pdfBaseline=src['anchor'][1]/6350)
        pages = [dict(checks=[title])]
        Image.new('RGB',(720,240),'white').save(self.png)
        next_file = self.folder/'candidate.pptx'
        def render(path,labels=('A C','A B')):
            with pymupdf.open() as pdf:
                for label in labels:
                    page=pdf.new_page(width=960,height=540)
                    page.insert_text(tuple(v/12700 for v in src['anchor']),label,fontsize=src['runs'][0]['size']/12700)
                pdf.save(path.with_suffix('.pdf'))
        render(self.deck,['A B'])
        edits = [dict(gaps={0:-8}),dict(gaps={0:-16})]
        with patch('pptx_refine.options',return_value=edits),patch('pptx_refine.active_error',return_value=0.):
            result = refine(self.deck,pages,[self.png],self.manifest,next_file,render)
        self.assertEqual([c['edit'] for c in result['chosen']],[edits[1]])
        self.assertEqual(Presentation(next_file).slides[0].shapes[0].text,'A B')

    def test_keep_each_accepted_label_and_revert_only_regressing_script(self):
        self.formula_fixture()
        before=self.deck
        second=self.folder/'changed.pptx'
        draft=self.folder/'rollback.pptx'
        deck=Presentation(before)
        a,b=deck.slides[0].shapes
        original_a,original_b=a.left,b.left
        a.left+=6350
        b.left-=6350
        deck.save(second)
        def pages(scores):
            return [dict(checks=[dict(label=f'T{id}',shape=id,error=v,evidence='matched')
                                 for id,vals in zip([a.shape_id,b.shape_id],scores) for v in vals])]
        history={}
        old=pages([[.12,.032],[.15,.09]])
        self.assertEqual(protect_labels(history,old,before,None),[])
        # 第一个对象的正文改善，原已合格的脚标退化。第二个对象两个框都改善。
        result=protect_labels(history,pages([[.02,.034],[.025,.03]]),second,draft)
        self.assertEqual([r['shape'] for r in result],[a.shape_id])
        final_a,final_b=Presentation(draft).slides[0].shapes
        self.assertEqual(final_a.left,original_a)
        self.assertEqual(final_b.left,original_b-6350)
        self.assertFalse(dominance([.12,.032],[.02,.034]))
        self.assertFalse(dominance([.13],[None]))
        self.assertTrue(dominance([.021,.034],[.021,.032]))

    def test_probe_scores_cannot_promote_an_unverified_combination(self):
        self.formula_fixture()
        folder=self.folder/'probe'
        def render(cmd,**kwargs):
            shutil.copyfile(self.folder/'correct.pdf',Path(cmd[-1]).with_suffix('.pdf'))
        def audit(ppt,pdf,refs,nextfile,*,evidence,**kwargs):
            result=.12 if ppt.name=='round1.pptx' else .16
            evidence.append(dict(passed=False,checks=[dict(label='T001',shape=2,error=result,
                                                            passed=False,evidence='matched')]))
            return [result],0
        def trial(ppt,pages,refs,manifest,nextfile,render,*,changed=(),attempted=()):
            deck=Presentation(ppt)
            deck.slides[0].shapes[0].top+=6350
            deck.save(nextfile)
            return dict(slides=1,chosen=[dict(slide=1,shape=2,probe=[.001])])
        with patch('pptx_loop.subprocess.run',side_effect=render) as renderer,patch('pptx_loop.review',side_effect=audit),patch('pptx_loop.refine',side_effect=trial),self.assertRaisesRegex(ValueError,'No selected'):
            run(folder,[self.svg])
        report=json.loads((folder/'qa.json').read_text())
        self.assertEqual(renderer.call_count,2)
        self.assertIsNone(report['selected'])
        self.assertEqual(report['rounds'][1]['labelRegressions'][0]['shape'],2)
        self.assertEqual(report['stopReason'],'duplicate-candidate')
        self.assertFalse(list(folder.glob('selected.*')))
        self.assertFalse(list(folder.glob('round3.*')))

    def test_only_verified_gains_survive_a_conflicting_coarse_baseline_adjustment(self):
        self.formula_fixture()
        export([self.svg,self.svg],self.deck,libreoffice=True)
        original=Presentation(self.deck)
        candidate=self.folder/'coarse.pptx'
        old,sub=original.slides[1].shapes
        shift=sub.text_frame.paragraphs[0].runs[1]._r.rPr.get('baseline')
        new=Presentation(self.deck)
        new.slides[0].shapes[1].left+=3175
        new.slides[1].shapes[0].top+=6350
        new.slides[1].shapes[1].text_frame.paragraphs[0].runs[1]._r.rPr.set('baseline','-9000')
        new.save(candidate)
        token=deck_key(candidate)
        checks=[dict(shape=sub.shape_id,label='T002',evidence='matched',error=v)
                for v in (.03,.045)]
        pages=[dict(checks=[]),dict(checks=checks)]
        key=(1,sub.shape_id)
        # 没有前轮证据、两框都未改善或脚标变差时，不得锁定对象。
        for proposal in ({},{key:[.03,.045]},{key:[.07,.04]}):
            self.assertEqual(preserve_verified(self.deck,candidate,pages,proposal),[])
        checks[1]['evidence']='manual'
        gain={key:[.06,.045]}
        self.assertEqual(preserve_verified(self.deck,candidate,pages,gain),[])
        self.assertEqual(deck_key(candidate),token)
        checks[1]['evidence']='matched'
        # 正文改善、下标持平，撤销新提议的基线粗调，保留其他对象和另一页的变化。
        kept=preserve_verified(self.deck,candidate,pages,gain)
        self.assertEqual(kept,[dict(slide=2,shape=sub.shape_id,before=[.06,.045],actual=[.03,.045])])
        result=Presentation(candidate)
        self.assertEqual(result.slides[0].shapes[1].left,original.slides[0].shapes[1].left+3175)
        self.assertEqual(result.slides[1].shapes[0].top,old.top+6350)
        runs=result.slides[1].shapes[1].text_frame.paragraphs[0].runs
        self.assertEqual(runs[1]._r.rPr.get('baseline'),shift)

    def test_native_western_second_pass_uses_nominal_size_and_signed_axis(self):
        from pptx_fit import trial_options
        for rotation,sign in ((0,1),(90,-1),(270,1)):
            with self.subTest(angle=rotation):
                shape=self.shapes('<text x="100" y="100" font-size="15" font-family="Arial">'
                                  '37</text>',libreoffice=True)[0]
                shape.rotation=rotation
                src=self.manifest[0]['labels'][0]
                row=dict(sourceBaseline=300.58,pdfBaseline=300.61,baselineCorrection=-.03)
                probe=list(trial_options(shape,[row],6350,src,True))[:48]
                initial=list(trial_options(shape,[row],6350,src,False))[:48]
                guided=[p for p in probe if 'tracking' in p]
                self.assertTrue(guided)
                self.assertFalse(any(abs(p.get('sizePercent',0))>.71 for p in initial))
                self.assertTrue(any(p['sizePercent']*sign>.8 for p in guided))
                self.assertTrue(any(p['sizePercent']*sign<-.8 for p in guided))
                self.assertTrue(all(abs(p['sizePercent'])<2 for p in guided))
                normal='dx' if rotation else 'dy'
                for choice in guided:
                    self.assertLess(choice['sizePercent']*choice['tracking'],0)
                    self.assertGreater((choice[normal]+.03)*sign*choice['sizePercent'],0)
                run=shape.text_frame.paragraphs[0].runs[0]
                before=(shape.text,run.font.name,run.font.bold,run.font.italic,run.font.color.rgb)
                apply_edit(shape,guided[0],6350)
                self.assertEqual(before,(shape.text,run.font.name,run.font.bold,run.font.italic,run.font.color.rgb))
                self.assertEqual(shape.rotation,rotation)
                self.assertEqual(len(shape.text_frame.paragraphs[0].runs),1)

    def test_native_western_optical_step_does_not_touch_mixed_or_script_runs(self):
        from pptx_fit import trial_options
        for body in ('电量 12','H<tspan baseline-shift="super">3</tspan>','节点','١٢'):
            shape=self.shapes('<text x="100" y="100" font-size="15" font-family="Arial">'
                              +body+'</text>',libreoffice=True)[0]
            row=dict(sourceBaseline=300.58,pdfBaseline=300.61,baselineCorrection=-.03)
            src=self.manifest[0]['labels'][0]
            plans=list(trial_options(shape,[row],6350,src,True))
            self.assertFalse(any('tracking' in p for p in plans))

    def test_han_tracking_is_bounded_symmetric_and_keeps_one_run(self):
        def proposals(value):
            box=self.shapes('<text x="2" y="20" font-family="PingFang SC" font-size="16">'+value+'</text>')[0]
            choices=list(options(box,[{}],6350))
            return box,[r for r in choices if 'tracking' in r and 'dx' in r],len(choices)
        for word in ['节点负荷','充电行为共现','数值'*15]:
            box,trial,count=proposals(word)
            self.assertEqual(len(trial),4)
            self.assertEqual(count,32)
            self.assertEqual(sum(c['tracking'] for c in trial),0)
            self.assertTrue(all(abs(c['tracking']/50)*(len(word)-1)<=5 for c in trial))
            apply_edit(box,trial[0],6350)
            self.assertEqual(box.text,word)
            self.assertEqual(len(box.text_frame.paragraphs[0].runs),1)
        for word in ('节点','功率 kW','第2层','Power'):
            self.assertEqual(proposals(word)[1],[])

    def test_probe_skips_passed_unknown_or_overlapping_regions(self):
        self.formula_fixture()
        pages=[dict(checks=[dict(label='T001',shape=2,passed=True,evidence='matched',box=[2,2,5,5],error=.02),
                            dict(label='T002',shape=3,passed=False,evidence='matched',box=[3,3,8,8],error=.05),
                            dict(label='T003',shape=4,passed=False,evidence='manual',box=[9,9,11,11],error=.2)])]
        self.assertEqual(refine(self.deck,pages,[],[],self.folder/'pending.pptx',self.fail),{})

    def test_two_native_probe_pages_use_real_pdf_pixels_and_detect_truncation(self):
        original=self.formula_fixture()
        wrong=self.formula_fixture('missing-digit')
        pages=[]
        review(self.deck,original,[self.png],manifest=self.manifest,evidence=pages)
        for check in pages[0]['checks']:
            if check.get('object')=='first':
                check.update(error=.1,passed=False)
        pending=self.folder/'trial.pptx'
        first,second=Presentation(self.deck).slides[0].shapes
        def pair(path):
            slides=Presentation(path).slides
            self.assertEqual([s.shapes[0].left-first.left for s in slides],[-3175,3175])
            self.assertEqual([s.shapes[1].left for s in slides],[second.left]*2)
            with pymupdf.open() as pdf:
                for file in (wrong,original):
                    with pymupdf.open(file) as page:
                        pdf.insert_pdf(page)
                pdf.save(path.with_suffix('.pdf'))
        with patch('pptx_refine.options',return_value=[dict(dx=-.5),dict(dx=.5)]):
            with self.assertRaisesRegex(ValueError,'Incomplete native'):
                refine(self.deck,pages,[self.png],self.manifest,pending,
                       lambda path:shutil.copyfile(original,path.with_suffix('.pdf')))
            self.assertFalse(pending.exists())
            report=refine(self.deck,pages,[self.png],self.manifest,pending,pair)
        self.assertEqual(report['slides'],2)
        self.assertEqual([r['edit'] for r in report['chosen']],[dict(dx=.5)])
        proposed=Presentation(pending).slides[0].shapes
        self.assertEqual([s.left for s in proposed],[first.left+3175,second.left])
        self.assertEqual([s.text for s in proposed],[first.text,second.text])

    def test_another_page_keeps_its_probe_even_during_moves_or_a_rollback_cycle(self):
        original=self.formula_fixture()
        shape=Presentation(self.deck).slides[0].shapes[0]
        for cycle in (False,True):
            with self.subTest(cycle=cycle):
                folder=self.folder/('cycle' if cycle else 'moving')
                positions=[]
                def render(cmd,**kwargs):
                    path=Path(cmd[-1])
                    using=Presentation(path)
                    with pymupdf.open() as pdf,pymupdf.open(original) as page:
                        for slide in using.slides:
                            pdf.insert_pdf(page)
                        pdf.save(path.with_suffix('.pdf'))
                def audit(ppt,pdf,refs,nextfile,*,evidence,**kwargs):
                    deck=Presentation(ppt)
                    a,b=[s.shapes[0] for s in deck.slides]
                    positions.append((a.left-shape.left,b.left-shape.left))
                    # 第一页持续提议移动，或在第二轮退化而恢复为原稿；
                    # 第二页仅依靠本地试排才能改善。停在重复整稿会漏掉第二页。
                    n=len(positions)
                    first=(.02 if n!=2 else .025) if cycle else .15-.01*n
                    errors=[first,.02 if b.left!=shape.left else .14]
                    for error in errors:
                        evidence.append(dict(passed=error<=.035,checks=[
                            dict(label='T001',shape=shape.shape_id,passed=error<=.035,
                                 box=[290,502,364,590],limit=.035,evidence='matched',error=error)]))
                    if nextfile and (not cycle or n==1):
                        a.left+=6350
                        deck.save(nextfile)
                        return errors,1
                    return errors,0
                with patch('pptx_loop.subprocess.run',side_effect=render),patch('pptx_loop.review',side_effect=audit),patch('pptx_refine.options',return_value=[dict(dx=.5)]):
                    if cycle:
                        report=run(folder,[self.svg,self.svg])
                    else:
                        with self.assertRaisesRegex(ValueError,'No selected'):
                            run(folder,[self.svg,self.svg])
                        report=json.loads((folder/'qa.json').read_text())
                self.assertEqual(positions[2],(0 if cycle else 12700,3175))
                probe=report['rounds'][1]['typographyProbe']
                self.assertEqual(probe['baseline'],'round1.pptx' if cycle else 'round2.pptx')
                self.assertEqual([r['slide'] for r in probe['chosen']],[2])
                self.assertEqual(report['selected'],3 if cycle else None)

    def test_pdf_gate_runs_on_real_pixels_and_rejects_count_mismatch(self):
        self.shapes(LINE.format(''),libreoffice=True)
        image = Image.new('RGB',(720,240),'#005588')
        image.save(self.png)
        with pymupdf.open() as doc:
            page = doc.new_page(width=960,height=540)
            page.draw_rect((16.5,115.5,943,424.5), color=None,fill=(0,85/255,136/255))
            doc.save(self.pdf)
        evidence = []
        review(self.deck,self.pdf,[self.png],manifest=self.manifest,evidence=evidence)
        self.assertTrue(evidence[0]['passed'])
        with self.assertRaisesRegex(ValueError, 'page counts'):
            review(self.deck,self.pdf,[])
        Image.new('RGB',(720,240),'#ee0077').save(self.png)
        with self.assertRaisesRegex(ValueError, 'comparison'):
            review(self.deck,self.pdf,[self.png])

    def test_failed_render_never_promotes(self):
        self.shapes(LINE.format(''))
        Image.new('RGB',(720,240),'white').save(self.png)
        def fake_render(cmd, **kwargs):
            with pymupdf.open() as doc:
                doc.new_page(width=960,height=540)
                doc.save(Path(cmd[-1]).with_suffix('.pdf'))
        folder = self.folder/'failed-review'
        with patch('pptx_loop.subprocess.run',side_effect=fake_render), self.assertRaisesRegex(ValueError,'No selected'):
            run(folder,[self.svg])
        self.assertEqual(list(folder.glob('selected.*')),[])
        self.assertFalse(list(folder.glob('round2.*')))
        report = json.loads((folder/'qa.json').read_text())
        self.assertIsNone(report['selected'])
        page = report['rounds'][0]['pages'][0]
        self.assertEqual((page['source'],page['slide']),('case.svg',1))
        for key in ('referenceCrop','renderedCrop'):
            self.assertTrue((folder/page['checks'][1][key]).is_file())


if __name__ == '__main__':
    unittest.main()
