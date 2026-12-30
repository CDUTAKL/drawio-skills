"""Offline checks for the optional native stroke probe and audit trail."""
import sys
import unittest
from copy import deepcopy
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

import pymupdf as fitz
from PIL import Image, ImageDraw
from pptx import Presentation

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from editable_pptx import export
from pptx_strokes import (STEP, _apply, _audit, _checks, _diff, _plans,
                          calibrate, stroke_regressions)


class Strokes(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.folder = Path(temp.name)
        self.ppt = self.folder/'round1.pptx'
        self.next = self.folder/'round2.pptx'
        self.svg = self.folder/'example.svg'
        self.ref = self.svg.with_suffix('.png')
        # 独立构造整数像素参考图，不从待测 PPT 或 PDF 回填。
        ref = Image.new('RGB',(1853,1042),'white')
        ImageDraw.Draw(ref).rectangle((400,100,403,799),fill='black')
        ref.save(self.ref)
        self.rendered = []

    def make(self, body='<path stroke="black" stroke-width="4" d="M402 100V800"/>'):
        self.svg.write_text('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1853 1042">'+body+'</svg>')
        self.manifest = export([self.svg],self.ppt,libreoffice=True)
        self.source = Presentation(self.ppt)
        self.unit = self.source.slide_width/1920

    def render(self, path, *, offset=-2*STEP, limit=None):
        """确定性模拟量化偏差。各试排页仍从保存后重开的原生 PPT 逐线取值。"""
        self.rendered.append(path.name)
        deck = Presentation(path)
        with fitz.open() as pdf:
            for index,slide in enumerate(deck.slides):
                if limit is not None and index>=limit:
                    break
                page = pdf.new_page(width=1920,height=1080)
                for q in slide.shapes:
                    if not q._element.tag.endswith('}cxnSp'):
                        continue
                    a,b = ((x+offset)/self.unit for x in (q.begin_x,q.end_x))
                    page.draw_line((a,q.begin_y/self.unit),(b,q.end_y/self.unit),
                                   color=(0,0,0),width=q.line.width/self.unit)
            pdf.save(path.with_suffix('.pdf'))

    def checks(self,path):
        with fitz.open(path.with_suffix('.pdf')) as doc:
            return [dict(slide=1,checks=_checks(Presentation(path).slides[0],doc[0],
                                                 self.manifest[0],self.unit))]

    def test_keeps_original_and_fixes_quantization_in_native_candidate(self):
        self.make()
        self.render(self.ppt)
        old = self.checks(self.ppt)
        baseline = {p:p.read_bytes() for p in (self.ppt,self.ppt.with_suffix('.pdf'),self.svg,self.ref)}
        self.assertTrue(any(not r['passed'] for r in old[0]['checks']))
        probe = calibrate(self.ppt,self.manifest,self.render,self.next,pages=old)
        self.assertEqual(self.rendered,['round1.pptx','round2.probes.pptx'])
        self.assertEqual(probe['kind'],'strokes')
        self.assertFalse(probe['attempted'])
        self.assertTrue(0<probe['slides']<=240 and 0<probe['objects']<=60000)
        self.assertEqual(len(probe['chosen']),1)
        self.assertFalse(self.next.with_suffix('.pdf').exists())
        self.assertEqual(baseline,{p:p.read_bytes() for p in baseline})
        change, = probe['strokeChanges']
        a,b = self.source.slides[0].shapes[0],Presentation(self.next).slides[0].shapes[0]
        self.assertEqual(a.shape_id,b.shape_id)
        self.assertEqual(change['propertiesEmu']['x']['delta'],b.begin_x-a.begin_x)
        self.assertEqual(b.begin_x,b.end_x)
        self.assertEqual((a.begin_y,a.end_y),(b.begin_y,b.end_y))
        self.assertLessEqual(abs(b.begin_x-a.begin_x),3*STEP)
        self.assertLessEqual(abs(b.line.width-a.line.width),a.line.width*.05)
        self.render(self.next)
        final = self.checks(self.next)
        self.assertEqual(stroke_regressions(old,final,probe),[])
        self.assertTrue(all(r['passed'] for r in final[0]['checks']))

    def test_preserves_coarse_text_and_rejects_nontext_or_content_changes(self):
        self.make('<text x="90" y="40" font-family="Arial" font-size="16">ABC</text>'
                  '<path stroke="black" stroke-width="4" d="M402 100V800"/>')
        self.render(self.ppt)
        target = Presentation(self.ppt)
        label = target.slides[0].shapes[0]
        label.top += 6350
        target.save(self.next)
        self.assertTrue(calibrate(self.ppt,self.manifest,self.render,self.next)['chosen'])
        self.assertEqual(Presentation(self.next).slides[0].shapes[0]._element.xml,label._element.xml)
        target.slides[0].shapes[1].left += 1
        with self.assertRaisesRegex(ValueError,'non-text change'):
            _audit(self.source,target,self.manifest,set())
        label.text = 'ABD'
        with self.assertRaisesRegex(ValueError,'native text'):
            _audit(self.source,target,self.manifest,set())

    def test_does_not_promote_worse_trial_or_overwrite_baseline(self):
        self.make()
        self.render(self.ppt)
        with self.assertRaisesRegex(ValueError,'separate'):
            calibrate(self.ppt,self.manifest,self.render,self.ppt)
        result = calibrate(self.ppt,self.manifest,
                           lambda path:self.render(path,offset=30*STEP),self.next)
        self.assertGreater(result['slides'],0)
        self.assertFalse(result['chosen'])
        self.assertFalse(self.next.exists())
        with self.assertRaises(FileExistsError):
            calibrate(self.ppt,self.manifest,self.render,self.next)

    def test_budget_and_partial_pdf_fail_closed(self):
        self.make()
        self.render(self.ppt)
        for budget in ('OBJECT_LIMIT','PAGE_LIMIT'):
            with patch('pptx_strokes.'+budget,0):
                result = calibrate(self.ppt,self.manifest,self.render,self.next)
            self.assertEqual(result['slides'],0)
            self.assertFalse(self.next.exists())
        with self.assertRaisesRegex(ValueError,'Incomplete native stroke probe'):
            calibrate(self.ppt,self.manifest,lambda p:self.render(p,limit=1),self.next)
        self.assertFalse(self.next.exists())

    def test_passed_line_not_reprobed(self):
        self.make()
        self.render(self.ppt,offset=0)
        report = calibrate(self.ppt,self.manifest,self.render,self.next)
        self.assertFalse(report['strokeTargets'])
        self.assertFalse(self.next.exists())
        self.assertEqual(self.rendered,['round1.pptx'])

    def plans(self):
        rows = [dict(id='R1',kind='interior',directions=[],box=[0,0,1920,1080],passed=False)]
        return list(_plans(self.source.slides[0],self.manifest[0],rows,self.unit))

    def test_elbow_and_branch_remain_connected_in_both_directions(self):
        self.make('<g stroke="black" stroke-width="4" fill="none">'
                  '<path d="M402 800V100H20"/><path d="M440 275H402"/></g>')
        plan = self.plans()[0]
        objs = {q.shape_id:q for q in self.source.slides[0].shapes}
        axis,arm,corner,tick = objs.values()
        self.assertEqual(len(plan['neighbors']),2)
        self.assertEqual(plan['joints'],[corner.shape_id])
        fixed = (axis.begin_y,axis.end_y,arm.end_x,tick.begin_x,tick.end_y)
        _apply(objs,plan,(1,-2))
        self.assertEqual(fixed,(axis.begin_y,axis.end_y,arm.end_x,tick.begin_x,tick.end_y))
        self.assertEqual(axis.begin_x,axis.end_x)
        self.assertEqual(axis.end_x,arm.begin_x)
        self.assertEqual(axis.begin_x,tick.end_x)
        self.assertEqual(corner.left+corner.width//2,axis.begin_x)
        self.assertEqual(corner.width,axis.line.width)
        self.assertEqual(corner.height,arm.line.width)
        with self.assertRaisesRegex(ValueError,'Unexpected stroke adjustment'):
            _apply(objs,plan,(50,50))

    def test_skip_ambiguous_dashed_diagonal_and_arrow_geometry(self):
        self.make('<defs><marker id="tip"><path d="M0 0L3 1L0 2Z"/></marker></defs>'
                  '<g stroke="black" stroke-width="4" fill="none">'
                  '<path d="M402 100V800"/><path d="M402 100V800"/>'
                  '<path d="M500 100V800" stroke-dasharray="2 4"/>'
                  '<path d="M550 100L660 800"/>'
                  '<path d="M610 100V800" marker-end="url(#tip)"/></g>')
        self.assertEqual(self.plans(),[])

    def test_reverse_duplicates_and_diagonal_contacts(self):
        self.make('<g stroke="black" stroke-width="4" fill="none">'
                  '<path d="M402 100V800"/><path d="M402 800V100"/></g>')
        self.assertEqual(self.plans(),[])
        self.make('<g stroke="black" stroke-width="4" fill="none">'
                  '<path d="M402 100V800"/><path d="M302 700L502 900"/></g>')
        plan, = self.plans()
        self.assertTrue(all(not d for d,w in plan['choices']))

    def test_arrow_contact_allows_only_width_and_rejects_color_mutations(self):
        self.make('<defs><marker id="tip"><path d="M0 0L3 1L0 2Z"/></marker></defs>'
                  '<g stroke="black" stroke-width="4" fill="none">'
                  '<path d="M402 100V800"/><path d="M100 800H402" marker-end="url(#tip)"/></g>')
        plan, = self.plans()
        self.assertTrue(all(not d for d,w in plan['choices']))
        q = Presentation(self.ppt).slides[0].shapes[0]
        q.line.width += STEP
        q._element.xpath('.//a:srgbClr')[0].set('val','FF0000')
        with self.assertRaisesRegex(ValueError,'Unapproved stroke XML'):
            _diff(self.source.slides[0].shapes[0],q)

    def test_detects_even_subthreshold_regression_and_rejects_moved_check_box(self):
        old = [dict(checks=[dict(id='R1',kind='start',line='L1',box=[1,2,3,4],passed=True,error=.01)])]
        new = deepcopy(old)
        new[0]['checks'][0]['error'] = .02
        probe = dict(chosen=[dict(slide=1,shape=3,regions={'R1':{}})])
        problem, = stroke_regressions(old,new,probe)
        self.assertEqual(problem['shapes'],[3])
        self.assertFalse(problem['lost'])
        new[0]['checks'][0]['box'][0] += 1
        with self.assertRaisesRegex(ValueError,'changed source checks'):
            stroke_regressions(old,new,probe)


if __name__=='__main__':
    unittest.main()
