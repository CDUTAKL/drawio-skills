"""Print from real native shapes twice. Run with rsvg-convert, fontconfig and a CJK face."""
import json
from pathlib import Path
import subprocess
import sys

from pptx import Presentation
from pptx_print_tests import XML
from pptx_control import original_svg, run
from pptx_attribution import _layers
from pptx_print import binding, main
from pptx_print_check import check
from pptx_source_probe import run as source_probe


def available_face():
    for family in ('Noto Sans CJK SC','PingFang SC','Source Han Sans SC'):
        face = subprocess.check_output(['fc-match','--format','%{family}',family],encoding='utf8')
        if family in face.split(','):
            return family
    raise ValueError('Install an explicit CJK font for this integration test')


def smoke(work):
    work.mkdir(parents=True)
    isolated = work/'isolated.svg'
    isolated.write_text('<svg xmlns="http://www.w3.org/2000/svg" width="120" height="50">'
                        '<g><text x="5" y="24"><tspan>A</tspan></text></g>'
                        '<path stroke="#224866" d="M83 10V45"/></svg>',encoding='utf8')
    ref = isolated.with_suffix('.png')
    ref.write_bytes(subprocess.check_output(['rsvg-convert','-w','360'],input=original_svg(isolated)))
    label,wire = _layers(original_svg(isolated),ref,2.4,'rsvg-convert')
    if label.tobytes()==wire.tobytes():
        raise AssertionError('Expected separate glyph and stroke layers')
    first,second = work/'first',work/'second'
    data = XML.replace('Arial, Songti SC',available_face()).replace('负荷 MAE','功率 kW')
    source = work/'mixed.svg'
    source.write_text(data,encoding='utf8')
    png = source.with_suffix('.png')
    subprocess.run(['rsvg-convert','-w','2040','-o',str(png),str(source)],check=True)
    before = source_probe([source])
    if before['reviewNeeded'] or not before['pixelIdentical']:
        raise AssertionError('Source preflight differs before native conversion')
    main(['create',str(first),str(source)])
    # 在原文和参考图不可见时重读真实 PPT，不能在缺少原图时回退成底图。
    ppt = first/'editable.pptx'
    saved = source.read_bytes(),png.read_bytes()
    source.unlink()
    png.unlink()
    main(['render',str(ppt),str(second)])
    if (first/'page001.svg').read_bytes()!=(second/'page001.svg').read_bytes():
        raise AssertionError('Reopening the native deck changed the graphics')
    source.write_bytes(saved[0])
    png.write_bytes(saved[1])
    layout = json.loads((first/'canvas.json').read_text('utf8'))
    result = check(ppt,layout,[source],second,work/'audit')
    if result['pages'][0]['referenceGeometry']['sourceAspect']!=680/210:
        raise AssertionError('Lost the original canvas before the independent control')
    labels = [c for c in result['pages'][0]['checks'] if 'label' in c]
    if (result['officeAppearanceVerified'] or not result['passed'] or
            {c['kind'] for c in labels}!={'text','subscript'}):
        raise AssertionError([c for c in result['pages'][0]['checks'] if not c['passed']])
    def regions(report):
        return [(r['id'],r['box'],r['kind']) for r in report['pages'][0]['checks']]
    if regions(before)!=regions(result):
        raise AssertionError('Preflight and final PDF must inspect the same regions')
    proof = work/'audit/print-qa.json'
    before = proof.read_bytes()
    report = run(proof,work/'control.json',[source],print_folder=second)
    if proof.read_bytes()!=before or not report['diagnosticOnly']:
        raise AssertionError('A separate control must not update the production verdict')
    derived = [c for c in report['pages'][0]['checks'] if c['kind']=='text']
    if not all(c['originDistancePx'] and max(c['originDistancePx'])<.2 for c in derived):
        raise AssertionError(derived)
    # 同名文件的内容发生变化时，不能拿旧图的验收记录解释新源稿。
    source.write_text(data.replace('#DCE9F0','#CC2020'),encoding='utf8')
    mismatch = check(ppt,layout,[source],second,work/'mismatch')
    if mismatch['passed'] or not mismatch['pages'][0]['sourceReferenceConflicts']:
        raise AssertionError('Changed SVG colour silently passed an old reference')
    try:
        run(proof,work/'wrong-source.json',[source],print_folder=second)
    except ValueError as exc:
        if 'differs from QA' not in str(exc):
            raise
    else:
        raise AssertionError('A same-name SVG was accepted as the previous source')
    source.write_bytes(saved[0])
    # 替换 PDF 后即使同步更新了该目录的文件清单，SVG 的真实重放仍须发现差异。
    pdf = first/'page001.pdf'
    subprocess.run(['rsvg-convert','-f','pdf','-o',str(pdf)],check=True,
                   input=data.replace('#DCE9F0','#CC2020').encode())
    (first/'render.json').write_text(json.dumps(binding(ppt,layout,first,3)),encoding='utf8')
    try:
        check(ppt,layout,[source],first,work/'wrong-pdf')
    except ValueError as exc:
        if 'PDF pixels' not in str(exc):
            raise
    else:
        raise AssertionError('A different PDF incorrectly passed verification')
    # 用户更新文字后必须重新生成。新图与旧原稿不匹配，不能靠背景色掩盖差异。
    deck = Presentation(ppt)
    shape = next(s for s in deck.slides[0].shapes if 'kW' in getattr(s,'text',''))
    shape.text_frame.paragraphs[0].runs[0].text = '电量 kWh'
    changed = first/'revision.pptx'
    deck.save(changed)
    main(['render',str(changed),str(work/'edited')])
    bad = work/'stale-control.json'
    try:
        run(proof,bad,[source],print_folder=work/'edited')
    except ValueError as exc:
        if 'differs from QA' not in str(exc) or bad.exists():
            raise
    else:
        raise AssertionError('Diagnostics silently measured an unrelated render')
    negative = check(changed,layout,[source],work/'edited',work/'negative')
    if negative['passed'] or not any(c.get('failure') for c in negative['pages'][0]['checks']):
        raise AssertionError('Changed editable text unexpectedly passed')
    print('Native readback, CJK outlines, scripts, wires and edited-text rejection verified.')


if __name__=='__main__':
    smoke(Path(sys.argv[1]))
