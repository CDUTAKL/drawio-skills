"""PR and local integration test. Requires rsvg-convert and LibreOffice soffice on PATH."""
import argparse
import json
import shutil
import subprocess
import tempfile
from pathlib import Path

import pymupdf
from pptx_export_tests import SVG, TIP, LINE, GRAPH, EDGE, export, run

BOXES = ('<rect x="40" y="60" width="220" height="120" fill="#CFE7F2"/>'
         '<rect x="460" y="60" width="220" height="120" fill="#A5D8CE"/>')
OUTSIDE = BOXES.replace('x="460" y="60" width="220"', 'x="476" y="60" width="204"')
SPLIT = ('<path d="M260 120H330 M390 120H460" fill="none" stroke="#135A79" '
         'stroke-width="2" marker-end="url(#tip)"/>')
TRUNK = BOXES+'<path id="trunk" d="M260 120H460" stroke="#135A79" stroke-width="5" fill="none"/>'
BRANCH = TRUNK+'<path id="branch" d="M360 120V44H410" stroke="#135A79" stroke-width="5" fill="none"/>'
CROSSING = TRUNK+'<path id="bridge" d="M360 60V180" stroke="#135A79" stroke-width="5" fill="none"/>'
CURVE = BOXES+'<path id="arc" d="M260 120Q360 36 460 120" stroke="#135A79" stroke-width="5" fill="none"/>'
CUBIC = BOXES+'<path id="wave" d="M260 120C320 40 400 200 460 120" stroke="#135A79" stroke-width="5" fill="none"/>'
TITLES = ('<g font-family="Arial" fill="#163D59" font-size="94">'
          '<text x="26" y="148" id="first">H<tspan baseline-shift="super" font-size="72">2</tspan></text>'
          '<text x="562" y="148" id="last">H<tspan baseline-shift="super" font-size="72">2</tspan></text></g>')
MIXED = """
<rect x="15" y="14" width="690" height="212" rx="12" fill="#F6F9FC" stroke="#9CB9D0"/>
<text x="48" y="64" font-family="Arial" font-size="24" font-weight="bold" fill="#183D53">MRG<tspan>-GCN</tspan></text>
<text x="323" y="64" font-family="Arial" font-size="32" fill="#183D53">H<tspan baseline-shift="super" font-size="21">(1)</tspan></text>
<text x="534" y="64" font-family="Arial" font-size="32" fill="#183D53">e<tspan baseline-shift="sub" font-size="21">(k)</tspan></text>
<rect x="47" y="127" width="142" height="55" fill="#CFE7F2" stroke="#135A79" stroke-width="2"/>
<line x1="189" y1="154.5" x2="294" y2="154.5" stroke="#135A79" stroke-width="3" marker-end="url(#tip)"/>
<rect x="294" y="127" width="122" height="55" fill="#A5D8CE" stroke="#135A79" stroke-width="2"/>
<line x1="416" y1="154.5" x2="520" y2="154.5" stroke="#135A79" stroke-width="3" marker-end="url(#tip)"/>
<g transform="translate(108 0)"><rect x="412" y="127" width="142" height="55" fill="#F8D79E" stroke="#A06B2D" stroke-width="2"/></g>
"""


def smoke(directory):
    directory = Path(directory).resolve()
    directory.mkdir(parents=True, exist_ok=False)
    files = []
    for name, data in [('plain',BOXES+LINE.format('')),
                       ('arrow',BOXES+LINE.format('marker-end="url(#tip)"')),
                       ('titles',TITLES), ('junction',BRANCH), ('crossing',CROSSING),
                       ('split',OUTSIDE+SPLIT), ('quad',CURVE), ('cubic',CUBIC),
                       ('forward',OUTSIDE+LINE.format('marker-end="url(#tip)"'))]:
        svg = directory/(name+'.svg')
        marker = TIP.replace('auto-start-reverse','auto')
        if name in ('split','forward'):
            marker = marker.replace('refX="16"','refX="0"')
        svg.write_text(SVG.format(marker+data), encoding='utf8')
        width = '3600' if name=='titles' else '2160'
        subprocess.run(['rsvg-convert','-w',width,'-o',str(svg.with_suffix('.png')),str(svg)],check=True)
        files.append(svg)
    passed = run(directory/'positive',files)
    selected = passed['rounds'][passed['selected']-1]['pages']
    sites = {page['reference']:{c['kind'] for c in page['checks']} for page in selected}
    if not {'bend','branch'} <= sites['junction.png']:
        raise AssertionError('Missing bend or branch check')
    if 'branch' in sites['crossing.png'] or 'crossing' not in sites['crossing.png']:
        raise AssertionError('Crossing inferred as a junction')
    if not {'text','superscript'} <= sites['titles.png']:
        raise AssertionError('Missing fixed source text or superscript checks')
    with pymupdf.open(directory/'positive'/'selected.pdf') as pdf:
        for page in selected:
            if page['reference'] in ('quad.png','cubic.png'):
                commands = [item[0] for path in pdf[page['slide']-1].get_drawings() for item in path['items']]
                if 'c' not in commands or 'curve' not in sites[page['reference']]:
                    raise AssertionError('Missing native curve or curve checks')
    for entry in (directory/'positive').glob('round*.pptx'):
        if not entry.with_suffix('.pdf').is_file():
            raise AssertionError('Unrendered round artifact')

    # 原有混排正例不做任何改字、改色或缩放。保留旧的整页和连线条件，另查
    # 新增的标签约束。部分渲染器仍会产生小字抗锯齿差异，必须如实拒选。
    mixed = directory/'mixed.svg'
    mixed.write_text(SVG.format(TIP.replace('auto-start-reverse','auto')+MIXED),encoding='utf8')
    subprocess.run(['rsvg-convert','-w','2160','-o',str(mixed.with_suffix('.png')),str(mixed)],check=True)
    folder = directory/'mixed-review'
    try:
        report = run(folder,[mixed])
    except ValueError as exc:
        if 'No selected' not in str(exc):
            raise
        report = json.loads((folder/'qa.json').read_text(encoding='utf8'))
    last = report['rounds'][-1]['pages'][0]['checks']
    if not all(r['passed'] for r in last if 'label' not in r):
        raise AssertionError('Regression in original page / arrow checks')
    text_checks = [r for r in last if 'label' in r]
    if ({r['kind'] for r in text_checks}!={'text','superscript','subscript'}
            or not all(r['evidence']=='matched' for r in text_checks)):
        raise AssertionError('Mixed text or script identity / positioning regression')
    if report['selected'] is None:
        if all(r['passed'] for r in text_checks) or list(folder.glob('selected.*')):
            raise AssertionError('Missing label failure evidence or stale selected files')
        print('Mixed text: native content passed, local RGB mismatch correctly withheld.')

    # 负例只移除末箭头，分别覆盖箭头朝向线内及线外的情况。
    for source, kind, name in [('arrow','end','negative'),('forward','end-center','negative-forward')]:
        original = directory/(source+'.svg')
        missing = directory/(source+'-missing.svg')
        missing.write_text(original.read_text(encoding='utf8').replace('marker-end="url(#tip)"',''), encoding='utf8')
        shutil.copyfile(original.with_suffix('.png'),missing.with_suffix('.png'))
        negative = directory/name
        try:
            run(negative,[missing])
        except ValueError as exc:
            if 'No selected' not in str(exc):
                raise
        else:
            raise AssertionError(f'Missing {source} marker incorrectly accepted')
        report = json.loads((negative/'qa.json').read_text(encoding='utf8'))
        checks = {r['kind']: r for r in report['rounds'][0]['pages'][0]['checks']}
        if not checks['page']['passed'] or checks[kind]['passed'] or list(negative.glob('selected.*')):
            raise AssertionError('Expected global pass, endpoint failure and no accepted file')

    # 移动分叉并保留输出端点。另用白色块覆盖直段中部，保证断连没有改变任何端点。
    for name, data, expected in [
        ('shift', BRANCH.replace('M360 120','M372 120'), 'branch'),
        ('gap', BRANCH+'<rect x="313" y="110" width="9" height="20" fill="#fff"/>', 'interior'),
        ('curve-gap', CURVE+'<rect x="354" y="72" width="12" height="12" fill="#fff"/>','curve')
    ]:
        candidate = directory/(name+'.svg')
        candidate.write_text(SVG.format(data), encoding='utf8')
        shutil.copyfile(directory/('quad.png' if name=='curve-gap' else 'junction.png'),candidate.with_suffix('.png'))
        folder = directory/('negative-'+name)
        try:
            run(folder,[candidate])
        except ValueError as exc:
            if 'No selected' not in str(exc):
                raise
        else:
            raise AssertionError(f'{name} incorrectly accepted')
        checks = json.loads((folder/'qa.json').read_text(encoding='utf8'))['rounds'][0]['pages'][0]['checks']
        bad = [c for c in checks if not c['passed']]
        if not checks[0]['passed'] or not any(c['kind']==expected for c in bad) or list(folder.glob('selected.*')):
            raise AssertionError(f'{name} should pass globally and fail locally')
        if name in ('gap','curve-gap') and any(c['kind']!=expected for c in bad):
            raise AssertionError('Gap example should leave all other checks intact')
        for c in bad:
            for part in ('referenceCrop','renderedCrop'):
                if not (folder/c[part]).is_file():
                    raise AssertionError('Missing diagnostic crop')

    # 多页用独立的 PDF 文本提取验证页序和边标签，不把这项检查冒充像素比较。
    drawio = directory/'multi.drawio'
    vertex = ('<mxCell id="n{}" vertex="1" style="rounded=0;fillColor=#DCE9FA;fontSize=25;" value="{}">'
              '<mxGeometry x="{}" y="50" width="140" height="60"/></mxCell>')
    left, right = vertex.format(1,'A',30), vertex.format(2,'B',430)
    drawio.write_text('<mxfile><diagram>'+GRAPH.format(left+right+EDGE)+'</diagram><diagram>'
                      +GRAPH.format(vertex.format(3,'Layer2',30))+'</diagram></mxfile>',encoding='utf8')
    export([drawio],drawio.with_suffix('.pptx'))
    with tempfile.TemporaryDirectory() as profile:
        subprocess.run(['soffice','-env:UserInstallation='+Path(profile).as_uri(),
                        '--headless','--convert-to','pdf','--outdir',str(directory),
                        str(drawio.with_suffix('.pptx'))],check=True,timeout=120)
    with pymupdf.open(drawio.with_suffix('.pdf')) as doc:
        if len(doc)!=2 or 'weight' not in doc[0].get_text() or 'Layer2' not in doc[1].get_text():
            raise AssertionError('Dropped edge label or page')
    print('PASS. Check positive/selected.pdf and multi.pdf for visual differences.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('output',help='Fresh directory for sources, PPTX, PDF and QA reports')
    smoke(parser.parse_args().output)
