"""Offline regressions for native slides and the final exported-page gate."""
import base64
import json
import sys
import unittest
import urllib.parse
import zlib
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import pymupdf
from PIL import Image, ImageDraw
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from editable_pptx import export
from pptx_checks import endpoint_boxes, inspect_frame, reference_frame, REPLICATE_LIMIT, connection_sites
from pptx_loop import run
from pptx_review import review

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
        shapes = self.shapes(data)
        self.assertEqual(len(shapes), 4)
        for shape in shapes:
            self.assertAlmostEqual(shape.left/6350, 33.6+108*2.5733333, delta=.01)
        self.assertEqual(shapes[0].top,shapes[1].top)
        self.assertEqual(shapes[0].top,shapes[2].begin_y)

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
        report = json.loads((folder/'qa.json').read_text())
        self.assertIsNone(report['selected'])
        page = report['rounds'][0]['pages'][0]
        self.assertEqual((page['source'],page['slide']),('case.svg',1))
        for key in ('referenceCrop','renderedCrop'):
            self.assertTrue((folder/page['checks'][1][key]).is_file())


if __name__ == '__main__':
    unittest.main()
