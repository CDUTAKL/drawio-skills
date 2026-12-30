"""Offline checks for same-label horizontal typography probes."""
from copy import deepcopy
from pathlib import Path
import sys
import unittest
from unittest.mock import patch

from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.shapes.autoshape import Shape
from pptx.util import Pt

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from pptx_fit import measured_mixed, trial_options
from pptx_refine import apply_edit, size_limited


class MixedTests(unittest.TestCase):
    def setUp(self):
        self.unit = 6350
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        self.q = slide.shapes.add_textbox(300000,500000,1500000,400000)
        self.q.text = '输入 35 kW'
        para = self.q.text_frame.paragraphs[0]
        para.alignment = PP_ALIGN.CENTER
        self.run = para.runs[0]
        self.run.font.size = Pt(20)
        self.run.font.name = 'PingFang SC'
        self.src = dict(text=self.q.text,align='middle',runs=[dict(text=self.q.text,family=self.run.font.name,
                        size=self.run.font.size,sourceSize=18,shift=0,bold=False,italic=False)])
        self.row = dict(evidence='matched',sourceText=self.q.text,pdfBox=[34.,80.,235.,138.],
                        sourceBaseline=126.72,pdfBaseline=127.02,baselineCorrection=-.30,passed=False,
                        mixedSpacing=[dict(after=1,excessPx=9.6)])
        self.base = dict(dx=-.35,dy=-.30,tracking=35,gaps={1:-445})

    def extra(self,**overrides):
        return list(measured_mixed(self.q,dict(self.row,**overrides),self.unit,self.base))

    def test_extra_keeps_original_text_object_fonts_and_spaces(self):
        before = self.q._element.xml
        values = self.extra()
        self.assertEqual(len(values),9)
        self.assertEqual(self.q._element.xml,before)
        for proposal in values:
            self.assertLessEqual(abs(proposal['sizePercent']),1.2)
            self.assertLess(proposal['tracking'],self.base['tracking'])
            shape = Shape(deepcopy(self.q._element),self.q._parent)
            apply_edit(shape,proposal,self.unit)
            self.assertEqual((shape.shape_id,shape.text),(self.q.shape_id,self.q.text))
            self.assertEqual([r.text for r in shape.text_frame.paragraphs[0].runs],['输','入 ','35 kW'])
            self.assertEqual({r.font.name for r in shape.text_frame.paragraphs[0].runs},{self.run.font.name})

    def test_preserve_passed_manual_unmatched_and_unmeasured(self):
        for item in (dict(passed=True),dict(manualReview=True),dict(evidence='failed'),
                     dict(failure='Unreliable PDF'),dict(mixedSpacing=[]),dict(pdfBox=None),
                     dict(sourceText='输入 34 kW'),dict(sourceBaseline=126.96)):
            self.assertFalse(self.extra(**item))
        self.assertTrue(self.extra(evidence='failed',spacingOverflow=True))
        self.q.rotation = 270
        self.assertFalse(self.extra())
        self.q.rotation = 0
        self.q.text_frame.paragraphs[0].add_run()
        self.assertFalse(self.extra())

    def test_guard_width_and_cumulative_size(self):
        self.assertFalse(self.extra(mixedSpacing=[dict(after=1,excessPx=4)]))
        self.run.font.size = Pt(20.36)
        self.assertTrue(self.extra())
        self.assertFalse(list(size_limited(self.q,self.src,self.extra())))
        self.assertTrue(list(size_limited(self.q,self.src,self.extra(sourceBaseline=126.34))))

    def test_extra_is_appended_and_is_not_repeated_in_second_batch(self):
        with patch('pptx_mixed.font_tracking',return_value=.0175):
            first = list(trial_options(self.q,[self.row],self.unit,self.src))
            second = list(trial_options(self.q,[self.row],self.unit,self.src,True))
        self.assertEqual(first[:-9],second)
        for actual,expected in zip(first[-9:],self.extra(),strict=True):
            self.assertAlmostEqual(actual.pop('dx'),expected.pop('dx'))
            self.assertEqual(actual,expected)
        self.assertEqual(len(first),48)
        self.src['runs'][0]['shift'] = 26000
        with patch('pptx_fit.measured_mixed') as called:
            list(trial_options(self.q,[self.row],self.unit,self.src))
            called.assert_not_called()


if __name__=='__main__':
    unittest.main()
