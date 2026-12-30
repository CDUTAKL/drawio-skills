"""Keep source identity and visible print output independent from editable file names."""
from io import BytesIO
import json
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from PIL import Image
from pptx import Presentation
import pymupdf as fitz

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from pptx_evidence import digest, source_evidence, verify_native, verify_sources
from pptx_print_check import replay_outputs
from pptx_control import compare_native
from pptx_loop import write_report, deck_key, run as run_native


def png(color):
    buf = BytesIO()
    Image.new('RGBA',(100,50),color).save(buf,'PNG')
    return buf.getvalue()


def pdf(color,date):
    with fitz.open() as page:
        page.new_page(width=100,height=50).draw_rect((5,5,50,20),color=None,fill=color)
        page.set_metadata({'creationDate':date})
        return page.tobytes()


def native_deck(path,nonce='original',left=30000):
    # 核对真实 ZIP 与幻灯片内容。文档属性可以变化，移动原生图元则必须改变候选键。
    deck = Presentation()
    deck.core_properties.title = nonce
    slide = deck.slides.add_slide(deck.slide_layouts[6])
    slide.shapes.add_textbox(left,10000,1000000,500000).text = 'Test'
    deck.save(path)


class ComparisonTests(unittest.TestCase):
    def sample(self,flags):
        checks = [dict(id=str(i),kind='text',box=[i,0,i+1,1],text=str(i),
                       exportPassed=passed,exportError=.02 if passed else .052)
                  for i,passed in enumerate(flags)]
        return [dict(source='s.svg',exportPagePassed=all(flags),checks=checks)]

    def test_more_successes_do_not_erase_an_old_pass(self):
        before = self.sample([True,False,False])
        after = self.sample([False,True,True])
        result = compare_native(before,after)
        self.assertEqual([c['id'] for c in result['lost']],['0'])
        self.assertEqual(len(result['gained']),2)
        self.assertFalse(result['preserved'])

    def test_page_loss_and_numeric_drift_are_separate(self):
        before = self.sample([True])
        after = self.sample([True])
        after[0]['checks'][0]['exportError'] = .025
        result = compare_native(before,after)
        self.assertEqual(len(result['increasedError']),1)
        self.assertTrue(result['preserved'])
        after[0]['exportPagePassed'] = False
        self.assertEqual(compare_native(before,after)['lostPages'],[1])

    def test_final_round_and_selected_file_are_separate(self):
        pages = self.sample([True])
        def summary(passed,selected):
            return dict(rounds=[dict(passed=True),dict(passed=passed)],selected=selected)
        for before,after,round_loss,selection_loss in [
                (summary(True,2),summary(False,1),True,False),
                (summary(False,1),summary(False,None),False,True),
                (summary(True,1),summary(False,None),True,True),
                (summary(False,None),summary(False,None),False,False),
                (summary(False,None),summary(True,2),False,False)]:
            with self.subTest(before=before,after=after):
                result = compare_native(pages,pages,reports=(before,after))
                self.assertEqual(result['lost'],[])
                self.assertEqual(result['lostPages'],[])
                self.assertEqual(result['lostRoundPass'],round_loss)
                self.assertEqual(result['lostSelection'],selection_loss)
                self.assertEqual(result['preserved'],not (round_loss or selection_loss))

    def test_identity_not_just_count(self):
        for key,value in (('box',[4,1,5,2]),('kind','end'),('text','other'),('id','0')):
            after = self.sample([True,False])
            after[0]['checks'][1][key] = value
            with self.assertRaises(ValueError):
                compare_native(self.sample([True,False]),after)


class EvidenceTests(unittest.TestCase):
    def setUp(self):
        scope = TemporaryDirectory()
        self.addCleanup(scope.cleanup)
        self.folder = Path(scope.name)
        self.src = self.folder/'input.svg'
        self.ref = self.folder/'input.png'
        self.src.write_bytes(b'<svg>ABC</svg>')
        self.ref.write_bytes(png('white'))
        self.sources = source_evidence([dict(sourceSha256=digest(self.src),reference=self.ref)])

    def test_reject_source_or_reference_changed_in_place(self):
        verify_sources(self.sources,[self.src])
        for file in [self.src,self.ref]:
            data = file.read_bytes()
            file.write_bytes(data+b' ')
            with self.assertRaisesRegex(ValueError,'differs from QA'):
                verify_sources(self.sources,[self.src])
            file.write_bytes(data)

    def test_regions_added_edited_deleted_and_old_manual_boxes(self):
        file = self.ref.with_suffix('.regions.json')
        boxes = [[1,2,10,12],[10,12,15,16]]
        pages = [dict(checks=[dict(kind='manual',box=b) for b in boxes])]
        legacy = [dict(self.sources[0])]
        legacy[0].pop('regions')
        verify_sources(legacy,[self.src],pages=[dict(checks=[])])
        file.write_text(json.dumps(boxes))
        with self.assertRaisesRegex(ValueError,'regions file'):
            verify_sources(self.sources,[self.src])
        stamped = source_evidence([dict(sourceSha256=digest(self.src),reference=self.ref)])
        verify_sources(stamped,[self.src])
        verify_sources(legacy,[self.src],pages=pages)
        file.write_text(json.dumps(boxes)+'\n')
        with self.assertRaisesRegex(ValueError,'regions file'):
            verify_sources(stamped,[self.src])
        for changed in (list(reversed(boxes)),None):
            if changed is None:
                file.unlink()
            else:
                file.write_text(json.dumps(changed))
            for evidence in (legacy,stamped):
                with self.assertRaisesRegex(ValueError,'regions file'):
                    verify_sources(evidence,[self.src],pages=pages)

    def test_multipage_region_files_bound_to_individual_references(self):
        refs = [self.folder/f'input.p{i}.png' for i in (1,2)]
        for ref in refs:
            ref.write_bytes(self.ref.read_bytes())
        records = [dict(sourceSha256=digest(self.src),reference=ref) for ref in refs]
        before = source_evidence(records)
        refs[1].with_suffix('.regions.json').write_text('[[4,1,8,3]]')
        after = source_evidence(records)
        self.assertEqual(before[0],after[0])
        self.assertNotEqual(before[1],after[1])

    def test_region_change_inside_final_round_is_rejected(self):
        self.src.write_text('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 50">'
                            '<rect x="5" y="5" width="30" height="10"/></svg>')
        folder = self.folder/'qa'
        def fake_render(cmd,**kw):
            Path(cmd[-1]).with_suffix('.pdf').write_bytes(pdf((0,0,0),'D:20240101010000'))
        def fake_review(*args,evidence,**kw):
            self.ref.with_suffix('.regions.json').write_text('[[1,2,10,12]]')
            evidence.append(dict(passed=True))
            return [0],0
        with patch('pptx_loop.subprocess.run',side_effect=fake_render), \
                patch('pptx_loop.review',side_effect=fake_review), \
                self.assertRaisesRegex(ValueError,'regions changed'):
            run_native(folder,[self.src])
        self.assertFalse(list(folder.glob('selected.*')))
        self.assertIsNone(json.loads((folder/'qa.json').read_text())['selected'])

    def test_do_not_trust_unbound_reports(self):
        for old in (None,[],[{}],self.sources*2):
            with self.assertRaises(ValueError):
                verify_sources(old,[self.src])

    def test_stable_qa_with_different_raw_bytes_and_rejected_stale_manifest(self):
        values = []
        artifacts = []
        for nonce in ('first','second'):
            location = self.folder/nonce
            location.mkdir()
            hashes = {}
            for ext in ('pdf','pptx'):
                f = location/('round1.'+ext)
                if ext=='pptx':
                    native_deck(f,nonce)
                else:
                    f.write_text(nonce+ext,encoding='utf8')
                hashes[ext] = digest(f)
            step = dict(round=1,exportSha256=hashes,passed=False,
                        candidateKey=deck_key(location/'round1.pptx'))
            write_report(location,dict(rounds=[step]))
            verify_native(location,step)
            values.append(digest(location/'qa.json'))
            artifacts.append(digest(location/'exports.json'))
        self.assertEqual(*values)
        self.assertNotEqual(*artifacts)
        (location/'qa.json').write_bytes(b'{}')
        with self.assertRaisesRegex(ValueError,'differs from QA'):
            verify_native(location,step)

    def test_bind_both_real_native_files(self):
        files = dict(pdf=self.folder/'round3.pdf',pptx=self.folder/'round3.pptx')
        files['pdf'].write_bytes(pdf((0,0,0),'D:20240101010000'))
        native_deck(files['pptx'])
        step = dict(round=3,exportSha256={k:digest(v) for k,v in files.items()},
                    candidateKey=deck_key(files['pptx']))
        verify_native(self.folder,step)
        with self.assertRaisesRegex(ValueError,'candidateKey'):
            verify_native(self.folder,dict(step,candidateKey=None))
        with self.assertRaisesRegex(ValueError,'Invalid native round'):
            verify_native(self.folder,dict(step,round='3'))
        for f in files.values():
            data = f.read_bytes()
            f.write_bytes(b'other content')
            with self.assertRaisesRegex(ValueError,'differs from QA'):
                verify_native(self.folder,step)
            f.write_bytes(data)

    def test_detached_manifest_has_priority_and_cannot_rebind_other_slides(self):
        ppt = self.folder/'round1.pptx'
        vector = self.folder/'round1.pdf'
        native_deck(ppt)
        vector.write_bytes(pdf((0,0,0),'D:20240101010000'))
        hashes = dict(pdf=digest(vector),pptx=digest(ppt))
        step = dict(round=1,exportSha256=hashes,candidateKey=deck_key(ppt))
        write_report(self.folder,dict(rounds=[step]))
        verify_native(self.folder,step)
        native_deck(ppt,left=850000)
        changed = dict(hashes,pptx=digest(ppt))
        with self.assertRaisesRegex(ValueError,'Conflicting'):
            verify_native(self.folder,dict(step,exportSha256=changed))
        path = self.folder/'exports.json'
        index = json.loads(path.read_text())
        index['exports']['1'] = changed
        path.write_text(json.dumps(index))
        with self.assertRaisesRegex(ValueError,'candidateKey'):
            verify_native(self.folder,step)
        # 伪造旧版内联字段时，独立清单对 QA 本身的校验不可被跳过。
        both = dict(step,exportSha256=changed,candidateKey=deck_key(ppt))
        (self.folder/'qa.json').write_text(json.dumps(dict(rounds=[both])))
        with self.assertRaisesRegex(ValueError,'manifest differs'):
            verify_native(self.folder,both)

    def test_visible_pdf_not_volatile_dates_and_png_transparency(self):
        file = self.src.with_suffix('.pdf')
        expected = dict(png=png('white'),pdf=pdf((0,0,0),'D:20240101010000'))
        file.write_bytes(pdf((0,0,0),'D:20250101010000'))
        with patch('pptx_print_check.rerender',side_effect=lambda svg,kind,*args:expected[kind]):
            replay_outputs(self.src,b'input',100)
            file.write_bytes(pdf((1,0,0),'D:20240101010000'))
            with self.assertRaisesRegex(ValueError,'PDF pixels'):
                replay_outputs(self.src,b'input',100)
            self.ref.write_bytes(png((255,255,255,0)))
            with self.assertRaisesRegex(ValueError,'PNG pixels'):
                replay_outputs(self.src,b'input',100)


if __name__=='__main__':
    unittest.main()
