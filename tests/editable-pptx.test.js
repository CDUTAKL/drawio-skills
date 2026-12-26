import test from 'node:test'
import assert from 'node:assert/strict'
import { spawnSync } from 'node:child_process'

test('editable PPTX keeps text and lines and removes theme shadows', t => {
  const python = process.env.DRAWIO_TEST_PYTHON || 'python3'
  if (!process.env.DRAWIO_TEST_PYTHON && spawnSync(python, ['-c', 'import pptx, lxml, PIL, fontTools']).status !== 0) {
    return t.skip('Optional PowerPoint dependencies unavailable')
  }
  const result = spawnSync(python, ['-B', '-c', `
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
from editable_pptx import export, Presentation
with TemporaryDirectory() as d:
    svg = Path(d)/'test.svg'
    svg.write_text('<svg viewBox="0 0 100 50"><text x="20" y="20" font-family="Songti SC">文字</text><line x1="5" y1="30" x2="90" y2="30" stroke="black"/></svg>', encoding='utf8')
    out = svg.with_suffix('.pptx')
    export([svg],out)
    shapes = Presentation(out).slides[0].shapes
    assert shapes[0].text == '文字' and shapes[1]._element.tag.endswith('cxnSp')
    with ZipFile(out) as z:
        assert '宋体-简' in z.read('ppt/slides/slide1.xml').decode()
        assert not any(b'outerShdw' in z.read(n) for n in z.namelist())
`], { cwd: 'skills/drawio/scripts/academic', encoding: 'utf8' })
  assert.equal(result.status, 0, result.stderr)
})
