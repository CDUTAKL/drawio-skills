import test from 'node:test';
import assert from 'node:assert/strict';
import { mkdtempSync, writeFileSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { spawnSync } from 'node:child_process';
import { deflateRawSync } from 'node:zlib';

const python = process.env.PYTHON || 'python3';
const skip = spawnSync(python, ['-c','import PIL,numpy']).status !== 0;
test('academic final export checks reject isolated defects and accept repairs', {skip}, t => {
  const dir = mkdtempSync(join(tmpdir(), 'figure-qa-'));
  t.after(() => rmSync(dir,{recursive:true,force:true}));
  const put = (name,data) => writeFileSync(join(dir,name),data);
  const generate = spawnSync(python,['-c',`
from PIL import Image,ImageDraw
for name,x in [('a',8),('b',8),('bad',1)]:
 im=Image.new('RGB',(64,32),'white')
 ImageDraw.Draw(im).rectangle((x,8,55,23),fill='black')
 im.save(name+'.png')
`],{cwd:dir});
  assert.equal(generate.status,0);
  const graph='<mxGraphModel><root><mxCell value="甲"/></root></mxGraphModel>';
  put('ok.drawio','<mxfile><diagram>'+deflateRawSync(encodeURIComponent(graph)).toString('base64')+'</diagram></mxfile>');
  put('bad.drawio','<mxGraphModel><root><mxCell style="shape=stencil(x)"/></root></mxGraphModel>');
  for (const [name,size] of [['ok',10],['bad',5]]) {
    put(name+'.svg','<svg viewBox="0 0 72 40"><text font-size="'+size+'">A</text><rect stroke-width="1" stroke-dasharray="4 2"/></svg>');
  }
  const region={name:'sample',box:[0,0,64,32],minLTRB:[5,5,5,5]};
  const checks={
    'font-fidelity': [{png:'a.png',reference:'b.png',regions:[region]},{png:'bad.png'}],
    'text-clearance': [{png:'a.png',regions:[region]},{png:'bad.png'}],
    'publication-scale': [{svg:'ok.svg',widthMm:25.4,pairs:[['#000','#fff']]},{svg:'bad.svg'}],
    'render-consistency': [{png:'a.png',exports:['b.png']},{exports:['bad.png']}],
    editability: [{source:'ok.drawio',labels:['甲']},{source:'bad.drawio'}]
  };
  for (const [key,[good,bad]] of Object.entries(checks)) {
    for (const [change,status] of [[bad,1],[{},0]]) {
      put('data.json',JSON.stringify({mode:'replicate',[key]:{...good,...change}}));
      const r=spawnSync(python,[resolve('skills/drawio/scripts/qa/validate-'+key+'.py'),'data.json'],{cwd:dir,encoding:'utf8'});
      assert.equal(r.status,status,key+r.stdout+r.stderr);
      const report=JSON.parse(r.stdout);
      assert.ok(report.results.every(x=>x.name!=='unverified'));
      assert.equal(report.unchecked.length,4);
    }
  }
});
