"""Manual integration test. Requires rsvg-convert and LibreOffice soffice on PATH."""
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
                       ('mixed',MIXED),
                       ('split',OUTSIDE+SPLIT),
                       ('forward',OUTSIDE+LINE.format('marker-end="url(#tip)"'))]:
        svg = directory/(name+'.svg')
        marker = TIP.replace('auto-start-reverse','auto')
        if name in ('split','forward'):
            marker = marker.replace('refX="16"','refX="0"')
        svg.write_text(SVG.format(marker+data), encoding='utf8')
        subprocess.run(['rsvg-convert','-w','2160','-o',str(svg.with_suffix('.png')),str(svg)],check=True)
        files.append(svg)
    run(directory/'positive',files)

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
