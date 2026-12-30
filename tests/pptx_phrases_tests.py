"""Real editable words, not a string recovered from a group name."""
from pathlib import Path
from tempfile import TemporaryDirectory
import sys
import unittest
from unittest.mock import patch

import numpy as np
from pptx import Presentation
from pptx.util import Pt

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from pptx_checks import require_unique_ids
from pptx_phrases import contents,edit_trial,group,pieces,plan,improved
from pptx_phrase_ink import fit,motion


class InkTests(unittest.TestCase):
    def test_one_word_one_spacing(self):
        self.assertIsNone(fit([None]))
        self.assertIsNone(fit([.1,-.1]))
        self.assertIsNone(fit([-5.,5.]))
        self.assertIsNone(fit([9.,None]))
        self.assertEqual(fit([3.,None,2.,1.5]),(3.,-.5))

    def test_recover_sign_and_reject_blank_and_clipped_glyphs(self):
        a = np.zeros((100,100),dtype=np.float32)
        b = a.copy()
        glyph = {'box':[22,8,80,92]}
        self.assertIsNone(motion(a,b,glyph))
        a[26:67,35:54]=255
        b[26:67,37:56]=255
        self.assertAlmostEqual(motion(a,b,glyph),-2)
        self.assertIsNone(motion(a,b,{'box':[0,8,80,92]}))

    def test_full_export_cannot_hide_one_bad_box(self):
        def record(a,b):
            return [dict(regressions=[],checks=[dict(passed=e<=.035,id=i,error=e,box=[1,2,3,4])
                                                 for i,e in enumerate([a,b])])]
        old = record(.04,.03)
        self.assertTrue(improved(old,record(.03,.03)))
        self.assertFalse(improved(old,record(.01,.031)))
        self.assertFalse(improved(old,old))
        new = record(.02,.02)
        new[0]['checks'][1]['passed'] = False
        self.assertFalse(improved(old,new))
        new[0]['regressions'] = ['R0001']
        self.assertFalse(improved(old,new))


class Phrases(unittest.TestCase):
    def setUp(self):
        self.unit = 6350
        self.data = dict(text='短期Q1计划',align='middle',anchor=[430*self.unit,230*self.unit],angle=0,
                         runs=[dict(shift=0,size=40*self.unit,sourceSize=24,family='A',
                                    italic=False,bold=False)])
        self.glyphs = [dict(c=c,font='A',x=x,y=230,box=[x,192,x+40,232])
                       for c,x in zip(self.data['text'],[310,350,400,440,490,530])]
        p = patch('pptx_phrases.font_tracking',return_value=0)
        p.start()
        self.addCleanup(p.stop)

    def test_word_boundaries(self):
        for s,expect in [('区域Y预测',['区域','Y','预测']),('试验17.5号',['试验','17.5','号']),
                         ('图1-1',['图','1-1']),('Week1节点',['Week1','节点'])]:
            self.assertEqual([s[i:j] for i,j in pieces(s)],expect)
        for bad in ('新E图','一二三','ABC','图 4','A.词组','会话\tA','QMH（输出）','R2第一\n层','汉X'*6):
            self.assertEqual(pieces(bad),[])

    def test_require_measured_gap_and_consistent_positions(self):
        proposal = plan(self.data,self.glyphs,self.unit)
        self.assertEqual(proposal['left'],310)
        self.assertEqual(proposal['gaps'],[10,10])
        for label in (dict(self.data,angle=90),dict(self.data,runs=self.data['runs']*2),
                      dict(self.data,runs=[dict(self.data['runs'][0],shift=2)])):
            self.assertIsNone(plan(label,self.glyphs,self.unit))
        for change in (dict(c='O'),dict(x=390),dict(x=460),dict(y=247)):
            row = [dict(g) for g in self.glyphs]
            row[2].update(change)
            self.assertIsNone(plan(self.data,row,self.unit))

    def make(self):
        deck = Presentation()
        slide = deck.slides.add_slide(deck.slide_layouts[6])
        obj = slide.shapes.add_textbox(10000,20000,300000,400000)
        obj.text = self.data['text']
        run = obj.text_frame.paragraphs[0].runs[0]
        run.font.name = 'A'
        run.font.size = Pt(20)
        other = slide.shapes.add_textbox(1,2,3,4)
        other.text = '对照'
        before = other._element.xml
        proposal = plan(self.data,self.glyphs,self.unit)
        self.assertEqual(group(slide.shapes,obj,obj,proposal,self.unit,10),13)
        self.assertEqual(slide.shapes[0].shape_id,obj.shape_id)
        self.assertEqual(slide.shapes[1]._element.xml,before)
        require_unique_ids(slide,1)
        return deck,slide.shapes[0],proposal

    def test_reopen_and_edit(self):
        deck,g,proposal = self.make()
        self.assertEqual(contents(g,proposal),self.data['text'])
        with TemporaryDirectory() as folder:
            path = Path(folder)/'words.pptx'
            deck.save(path)
            original = path.read_bytes()
            edit_trial(path,[{g.shape_id:proposal}],Path(folder)/'edit.pptx')
            self.assertEqual(path.read_bytes(),original)
            reopened = Presentation(path).slides[0].shapes[0]
            self.assertEqual(contents(reopened,proposal),self.data['text'])

    def test_style_position_or_content_change_rejected(self):
        for mutation in ('text','font','position'):
            _,g,proposal = self.make()
            word = g.shapes[1]
            if mutation=='text':
                word.text = 'Q2'
            elif mutation=='font':
                word.text_frame.paragraphs[0].runs[0].font.name = 'B'
            else:
                word.left += 12700
            with self.assertRaises(ValueError):
                contents(g,proposal)


if __name__=='__main__':
    unittest.main()
