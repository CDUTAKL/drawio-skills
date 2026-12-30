"""Test a controlled source-only replay independently from native acceptance."""
import io
from pathlib import Path
import sys
import tempfile
import unittest
from unittest.mock import patch

from PIL import Image,ImageDraw

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
import pptx_source_probe as probe


def bitmap(ink,transparent=(0,0,0,0),size=(360,180)):
    im = Image.new('RGBA',size,transparent)
    ImageDraw.Draw(im).rectangle([106,68,249,115],fill=ink)
    out = io.BytesIO()
    im.save(out,'PNG')
    return out.getvalue()


class SourceProbeTests(unittest.TestCase):
    def setUp(self):
        work = tempfile.TemporaryDirectory()
        self.addCleanup(work.cleanup)
        self.source = Path(work.name)/'sample.svg'
        self.source.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="360" height="180" viewBox="0 0 360 180">'
                               '<text x="180" y="110" text-anchor="middle" font-family="Arial" '
                               'font-size="48">Study</text></svg>',encoding='utf8')
        self.png = self.source.with_suffix('.png')
        self.png.write_bytes(bitmap('black'))

    def test_transparent_colour_not_a_change(self):
        image = probe.compare_pixels(self.png,bitmap('black',(52,147,221,0)))
        self.assertEqual(image['changedPixels'],0)
        self.assertEqual(image['referenceRgbSha256'],image['renderRgbSha256'])

    def test_new_canvas_not_counted_as_pixel_identical(self):
        image = probe.compare_pixels(self.png,bitmap('black',size=(361,180)))
        self.assertFalse(image['pixelIdentical'])
        self.assertIsNone(image['changedPixels'])

    def test_external_image_is_rejected(self):
        self.source.write_text('<svg xmlns="http://www.w3.org/2000/svg"><image href="outside"/></svg>')
        with patch.object(probe.shutil,'which',return_value='rsvg-convert'),self.assertRaises(ValueError):
            probe.run([self.source])

    def test_identical_and_changed_source_replays_keep_identical_regions(self):
        def run(raw):
            with patch.object(probe.shutil,'which',return_value='rsvg-convert'), \
                 patch.object(probe.subprocess,'check_output',side_effect=['fake 2.0',raw]):
                return probe.run([self.source])
        good,bad = run(bitmap('black')),run(bitmap('white'))
        self.assertTrue(good['pixelIdentical'])
        self.assertFalse(good['reviewNeeded'])
        self.assertTrue(bad['reviewNeeded'])
        self.assertTrue(bad['diagnosticOnly'])
        self.assertNotIn('selected',bad)
        self.assertEqual(good['inputSha256'],bad['inputSha256'])
        def boxes(report):
            return [(p['id'],p['kind'],p['box']) for p in report['pages'][0]['checks']]
        self.assertEqual(boxes(good),boxes(bad))
        self.assertEqual(boxes(good)[1][1],'text')
        self.assertIn('R0002',bad['pages'][0]['conflicts'])
        self.assertEqual(self.png.read_bytes(),bitmap('black'))

    def test_output_cannot_replace_an_existing_source(self):
        with patch.object(probe,'run',return_value={}),self.assertRaises(FileExistsError):
            probe.main([str(self.png),str(self.source)])
        self.assertEqual(self.png.read_bytes(),bitmap('black'))


if __name__=='__main__':
    unittest.main()
