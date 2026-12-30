"""Diagnostic-only wire attribution, including refusal of ambiguous evidence."""
import copy
import io
from pathlib import Path
import subprocess
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from PIL import Image

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from pptx_attribution import _layers, annotate
from pptx_checks import active_error
from pptx_control import original_svg


class SplitTests(unittest.TestCase):
    def setUp(self):
        # 同色笔画。文字多出一处实际像素，检查分母仍取原图及导出的并集。
        self.ref,self.out,self.text,self.art = [Image.new('RGB',(24,12),'white') for _ in range(4)]
        for image in (self.ref,self.text):
            image.paste('black',(17,5,19,6))
        for image in (self.ref,self.art):
            image.paste('black',(2,5,4,6))
        self.out.paste(self.ref)
        self.out.paste((120,120,120),(18,5,20,6))
        self.out.paste((40,40,40),(2,5,3,6))
        self.row = dict(id='A',kind='end',box=[0,0,24,12],exportPassed=False,nearText=['T'],
                        exportError=active_error(self.ref,self.out,[0,0,24,12]))
        self.label = dict(id='T',kind='text',sourceText='x',evidence='matched',box=[14,0,24,12])
        self.glyph = dict(c='x',box=[16,2,21,9])
        self.measured = {'T':[self.glyph]}
        self.chars = [self.glyph]
        self.paint = [('fill-text',self.glyph['box']),('stroke-path',[1,4,5,7])]

    def assess(self,expected='unavailable',exc=None):
        old = copy.deepcopy(self.row)
        with patch('pptx_attribution._layers',return_value=(self.text,self.art),side_effect=exc) as render:
            annotate([self.row],[self.label],b'',None,2,None,self.ref,self.out,self.measured,
                     self.chars,self.paint)
        detail = self.row.pop('attribution',None)
        self.assertEqual(self.row,old)
        if expected is None:
            render.assert_not_called()
            self.assertIsNone(detail)
            return
        self.assertEqual(detail['status'],expected)
        if expected=='unavailable':
            self.assertTrue(detail['reason'])
            self.assertNotIn('text',detail)
        return detail

    def test_full_denominator_is_preserved(self):
        got = self.assess('split')
        a,b = got['text'],got['geometry']
        self.assertEqual((got['activePixels'],a['pixels'],b['pixels'],got['blankPixels']),(5,3,2,13))
        self.assertEqual((a['absoluteRgb'],b['absoluteRgb']),(765,120))
        self.assertAlmostEqual(a['contribution']+b['contribution'],self.row['exportError'])
        self.assertAlmostEqual(a['meanError'],1/3)
        self.assertAlmostEqual(a['shareOfError'],765/885)

    def test_no_added_work_for_pass_or_unrelated_failure(self):
        self.row['exportPassed'] = True
        self.assess(None)
        self.row.update(exportPassed=False,nearText=[])
        self.assess(None)
        self.row.pop('nearText')
        self.assess(None)

    def test_label_must_be_unique_and_verified(self):
        self.row['nearText'] = ['T','U']
        self.assess()
        self.row['nearText'] = ['T']
        self.label['evidence'] = 'unknown'
        self.assess()
        self.label.update(evidence='matched',manualReview=True)
        self.assess()

    def test_absent_or_unrelated_glyphs(self):
        self.chars.append(dict(c='z',box=[3,0,7,6]))
        self.assess()
        self.chars.pop()
        self.measured.clear()
        self.assess()

    def test_foreign_ink_in_glyph_box(self):
        for operation in ('fill-path','stroke-path','fill-image'):
            self.paint.append((operation,[17,4,18,7]))
            self.assess()
            self.paint.pop()
        self.paint.clear()
        self.assess()

    def test_disagreement_between_layers_or_fixed_box(self):
        self.text.paste('black',(2,5,3,6))
        self.assess()
        self.text.paste('white',(2,5,3,6))
        self.label['box'][0] = 18
        self.assess()

    def test_missing_export_geometry_and_content_outside_the_glyph(self):
        self.out.paste('black',(14,5,15,6))
        self.assess()
        self.out.paste('white',(0,0,16,12))
        self.assess()

    def test_one_pixel_gap_is_too_small(self):
        self.art.paste('black',(15,5,16,6))
        self.ref.paste('black',(15,5,16,6))
        self.label['box'][0] = 16
        self.row['exportError'] = active_error(self.ref,self.out,self.row['box'])
        self.assertIn('blank band',self.assess()['reason'])

    def test_no_silent_override_or_timeout(self):
        self.row['exportError'] += .01
        self.assertIn('original score',self.assess()['reason'])
        self.row['exportError'] = None
        self.assess()
        self.assess(exc=subprocess.TimeoutExpired('rsvg-convert',90))


class SourceTests(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.file = Path(tmp.name)/'local.svg'
        self.png = self.file.with_suffix('.png')
        self.svg = ('<svg xmlns="http://www.w3.org/2000/svg" width="120" height="50">'
                    '<g><text x="5" y="24"><tspan>A</tspan></text></g>'
                    '<path stroke="#224866" d="M83 10V45"/></svg>')

    def test_external_resources_rejected_before_render(self):
        with patch('subprocess.check_output') as command:
            for tag in ('<use href="file:///other.svg"/>','<script/>','<image/>','<style/>',
                        '<path fill="url(https://example.invalid/a)"/>',
                        '<path style="stroke:URL( file:///other.svg)"/>','<g xml:base="/tmp/"/>'):
                self.file.write_text(self.svg.replace('</svg>',tag+'</svg>'),encoding='utf8')
                with self.assertRaises(ValueError):
                    original_svg(self.file)
            self.file.write_text('<!DOCTYPE svg>'+self.svg,encoding='utf8')
            with self.assertRaises(ValueError):
                original_svg(self.file)
            self.file.write_text(self.svg.replace('</svg>','<use href="#a" fill="url(#b)"/></svg>'))
            with self.assertRaisesRegex(ValueError,'Unsupported SVG'):
                _layers(original_svg(self.file),self.png,2.4,None)
            command.assert_not_called()

    def test_source_and_recomposition_both_match_exactly(self):
        self.file.write_text(self.svg,encoding='utf8')
        raw = original_svg(self.file)
        # 单测模拟两个不相交的墨迹区域，验证拆分过程。渲染任务再跑真实 librsvg。
        binary = 'synthetic-layer-renderer'

        def paint(command,*,input,timeout):
            self.assertEqual(command,[binary,'-w','360','-h','150'])
            result = Image.new('RGBA',(360,150))
            if b'<text' in input:
                result.paste('black',(8,20,32,65))
            if b'<path' in input:
                result.paste('#224866',(249,30,252,135))
            buf = io.BytesIO()
            result.save(buf,format='PNG')
            return buf.getvalue()

        good = paint([binary,'-w','360','-h','150'],input=raw,timeout=90)
        self.png.write_bytes(good)
        with patch('subprocess.check_output',side_effect=paint):
            text,art = _layers(raw,self.png,2.4,binary)
        self.assertNotEqual(text.tobytes(),art.tobytes())
        blank = io.BytesIO()
        Image.new('RGBA',(360,150)).save(blank,format='PNG')
        with patch('subprocess.check_output',side_effect=[good,blank.getvalue(),blank.getvalue()]):
            with self.assertRaisesRegex(ValueError,'Recombined'):
                _layers(raw,self.png,2.4,binary)
        altered = Image.open(io.BytesIO(good)).convert('RGBA')
        altered.putpixel((0,0),(10,20,30,255))
        altered.save(self.png)
        with patch('subprocess.check_output',side_effect=paint),self.assertRaisesRegex(ValueError,'Original SVG'):
            _layers(raw,self.png,2.4,binary)


if __name__=='__main__':
    unittest.main()
