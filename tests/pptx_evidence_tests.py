"""Keep source identity and visible print output independent from editable file names."""
from io import BytesIO
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from PIL import Image
import pymupdf as fitz

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from pptx_evidence import digest, source_evidence, verify_native, verify_sources
from pptx_print_check import replay_outputs


def png(color):
    buf = BytesIO()
    Image.new('RGBA',(100,50),color).save(buf,'PNG')
    return buf.getvalue()


def pdf(color,date):
    with fitz.open() as page:
        page.new_page(width=100,height=50).draw_rect((5,5,50,20),color=None,fill=color)
        page.set_metadata({'creationDate':date})
        return page.tobytes()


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

    def test_do_not_trust_unbound_reports(self):
        for old in (None,[],[{}],self.sources*2):
            with self.assertRaises(ValueError):
                verify_sources(old,[self.src])

    def test_bind_both_real_native_files(self):
        files = dict(pdf=self.folder/'round3.pdf',pptx=self.folder/'round3.pptx')
        for f in files.values():
            f.write_bytes(f.name.encode())
        step = dict(round=3,exportSha256={k:digest(v) for k,v in files.items()})
        verify_native(self.folder,step)
        for f in files.values():
            data = f.read_bytes()
            f.write_bytes(b'other content')
            with self.assertRaisesRegex(ValueError,'differs from QA'):
                verify_native(self.folder,step)
            f.write_bytes(data)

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
