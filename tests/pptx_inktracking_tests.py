"""Native tracking controls for mixed labels and rotated axes."""
from pathlib import Path
import sys
import unittest
from copy import deepcopy

import numpy as np
from PIL import Image
from pptx import Presentation
from pptx.enum.text import PP_ALIGN
from pptx.util import Pt

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
import pptx_inktracking as ink
from pptx_refine import apply_edit, axis_gap_probe, size_limited


class InkTrackTests(unittest.TestCase):
    def setUp(self):
        deck=Presentation()
        self.slide=deck.slides.add_slide(deck.slide_layouts[6])
        self.shape=self.slide.shapes.add_textbox(200000,300000,1000000,500000)
        self.shape.text='量测 75 (kW)'
        self.para=self.shape.text_frame.paragraphs[0]
        self.para.alignment=PP_ALIGN.CENTER
        self.run=self.para.runs[0]
        self.run.font.size=Pt(20)
        self.run.font.name='Arial'
        self.source=dict(text=self.shape.text,runs=[dict(text=self.shape.text,shift=0)])
        self.unit=6350
        self.row=dict(box=[0,0,220,56],pdfBox=[1.,5.,219.,50.],evidence='matched',passed=False)
        img=np.full((56,220,3),255,np.uint8)
        for p in (10,24,49,71,95,117,133,169,201):
            img[6:49,p:p+4,:]=25
        self.actual=Image.fromarray(img)
        self.ref=Image.fromarray(np.roll(img,1,axis=1))

    def options(self,**patch):
        before=self.shape._element.xml
        ret=list(ink.trial_retrack(self.ref,self.actual,self.shape,[dict(self.row,**patch)],self.source,self.unit))
        self.assertEqual(before,self.shape._element.xml)
        return ret

    def split(self):
        apply_edit(self.shape,dict(tracking=24,gaps={1:-450}),self.unit)
        self.assertEqual([r.text for r in self.para.runs],['量','测 ','75 (kW)'])

    def test_size_adjustments_are_bounded_against_source_not_last_round(self):
        source = dict(runs=[dict(size=Pt(20),shift=0)])
        self.split()
        for r in self.para.runs:
            r.font.size = Pt(20.36)
        edits = [dict(sizePercent=.7),dict(sizePercent=-.7),dict(dx=.25)]
        self.assertEqual(list(size_limited(self.shape,source,edits)),edits[1:])
        self.assertEqual(list(size_limited(self.shape,None,edits)),edits[2:])

    def test_script_size_uses_uncompensated_measurement(self):
        source = dict(runs=[dict(size=Pt(11.6),shift=Pt(3))])
        edits = [dict(sizePercent=-3,run=0),dict(sizePercent=.5,run=0)]
        self.assertEqual(list(size_limited(self.shape,source,edits)),edits[1:])

    def test_horizontal_motion_sign(self):
        origin,width,*_=ink.line_motion(self.ref,self.actual,self.row,0,40)
        self.assertAlmostEqual(origin,1.,delta=.04)
        self.assertAlmostEqual(width,0.,delta=.05)

    def test_axes_use_the_same_reading_coordinate(self):
        for angle in (90,270):
            ims=[Image.fromarray(np.rot90(np.asarray(im),-angle//90)) for im in (self.ref,self.actual)]
            row=dict(self.row,box=[0,0,56,220],pdfBox=[5.,1.,50.,219.])
            x,stretch,*_=ink.line_motion(*ims,row,angle,40)
            self.assertAlmostEqual(x,1.,delta=.04)
            self.assertAlmostEqual(stretch,0.,delta=.05)

    def test_missing_ink_has_no_motion(self):
        img=Image.new('RGB',(220,56),'white')
        self.assertIsNone(ink.line_motion(img,img,self.row,0,40))

    def test_generated_candidates_preserve_all_characters_and_style(self):
        self.split()
        opts=self.options()
        self.assertTrue(0<len(opts)<=27)
        for c in opts:
            shape=self.slide.shapes
            shape._spTree.insert_element_before(deepcopy(self.shape._element),'p:extLst')
            q=shape[-1]
            apply_edit(q,c,self.unit)
            self.assertEqual(q.text,self.source['text'])
            self.assertEqual(q.rotation,0)
            self.assertEqual({run.font.name for run in q.text_frame.paragraphs[0].runs},{'Arial'})

    def test_semantic_tail_split_retains_space_and_font(self):
        self.split()
        apply_edit(self.shape,dict(retrack=3,tailTracking=-19),self.unit)
        self.assertEqual([r.text for r in self.para.runs],['量','测 ','75 ','(kW)'])
        self.assertEqual([int(r._r.rPr.get('spc')) for r in self.para.runs],[27,-420,27,8])
        self.assertEqual(self.shape.text,self.source['text'])
        self.assertEqual(len(self.slide.shapes),1)

    def test_no_unverified_or_rich_text_edits(self):
        self.assertFalse(self.options())
        self.split()
        self.assertFalse(self.options(evidence='failed'))
        self.assertFalse(self.options(evidence='manual'))
        self.assertFalse(self.options(passed=True))
        self.source['runs'][0]['shift']=200
        self.assertFalse(self.options())
        self.source['runs'].append(dict(text='extra',shift=0))
        self.assertFalse(self.options())

    def test_axis_trial_requires_confirmed_pdf_direction_and_space(self):
        props=dict(nativeAngle=90,sourceDirection=[0,1],pdfDirections=[[0,1]],
                   axisSpacing=[dict(after=1,excessPx=7)],
                   failure='PDF character outside fixed source label')
        self.assertTrue(axis_gap_probe(props))
        self.assertFalse(axis_gap_probe(dict(props,axisSpacing=[])))
        self.assertFalse(axis_gap_probe(dict(props,pdfDirections=[[0,-1]])))
        self.assertFalse(axis_gap_probe(dict(props,failure='Wrong native axis label')))

    def test_edge_estimate_requires_overflow_and_preserves_full_tokens(self):
        base=dict(tracking=40,gaps={1:-420},dx=-.4,dy=0)
        self.row['spacingOverflow']=True
        glyphs=[[1,6,39,45],[201,6,215,45]]
        self.assertFalse(list(ink.fit_edges([base],self.shape,[self.row],glyphs,self.unit)))
        glyphs[-1]=[215,6,229,45]
        self.assertFalse(list(ink.fit_edges([{}],self.shape,[self.row],glyphs,self.unit)))
        self.assertFalse(list(ink.fit_edges([base],self.shape,[dict(self.row,spacingOverflow=False)],glyphs,self.unit)))
        choices=list(ink.fit_edges([base],self.shape,[self.row],glyphs,self.unit))
        self.assertTrue(0<len(choices)<=6)
        apply_edit(self.shape,choices[0],self.unit)
        self.assertEqual(self.shape.text,self.source['text'])


if __name__=='__main__':
    unittest.main()
