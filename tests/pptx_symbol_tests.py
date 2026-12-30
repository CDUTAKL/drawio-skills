"""Portable natural-symbol roundtrip controls. All font files are generated in a temporary folder."""
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
import json
import os
import shutil
import sys
import unittest

import pymupdf as fitz
from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTFont
from pptx import Presentation

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from editable_pptx import export
from pptx_loop import run
from pptx_refine import apply_edit, size_limited, refine
from pptx_symbols import _signature, _face, verify_deck, Budget


def synthetic_font(folder,label,delta=0):
    """生成自有测试字形，同名但边形不同的对照用于揭穿只读字族名的假阳性。"""
    font = FontBuilder(1000,isTTF=True)
    mapping = {ord(c):f'u{ord(c)}' for c in '中AC°±'}
    order = ['.notdef',*mapping.values()]
    font.setupGlyphOrder(order)
    font.setupCharacterMap(mapping)
    glyphs = {}
    for i,name in enumerate(order):
        pen = TTGlyphPen(None)
        pen.moveTo((50,0))
        pen.lineTo((50,600))
        pen.lineTo((300+delta,450+i*10))
        pen.lineTo((370,0))
        pen.closePath()
        glyphs[name] = pen.glyph()
    font.setupGlyf(glyphs)
    font.setupHorizontalMetrics({name:(500,50) for name in order})
    font.setupHorizontalHeader(ascent=800,descent=-200)
    font.setupNameTable(dict(familyName=label,styleName='Regular',psName=label,fullName=label))
    font.setupOS2(sTypoAscender=800,sTypoDescender=-200,usWinAscent=800,usWinDescent=200)
    font.setupPost()
    font.setupMaxp()
    path = folder/f'{label}-{delta}.ttf'
    font.save(path)
    with TTFont(path) as local:
        return path,_signature(local,mapping[ord('°')])


class Symbols(unittest.TestCase):
    def setUp(self):
        tmp = TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.folder = Path(tmp.name)
        self.symbol,sig = synthetic_font(self.folder,'DemoSymbol')
        self.other,_ = synthetic_font(self.folder,'DemoSymbol',35)
        self.host,_ = synthetic_font(self.folder,'NotoSansCJKDemo')
        self.src = self.folder/'input.svg'
        self.src.write_text('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 1920 1080">'
                            '<text x="200" y="350" font-family="NotoSansCJKDemo" font-size="28">中A°C</text></svg>',
                            encoding='utf8')
        self.raw = self.folder/'raw.pptx'
        self.manifest = export([self.src],self.raw,libreoffice=True)
        self.label = self.manifest[0]['labels'][0]
        self.deck = Presentation(self.raw)
        self.shape = self.deck.slides[0].shapes[0]
        self.unit = self.deck.slide_width/1920
        self.em = self.label['runs'][0]['size']/self.unit
        self.x,self.y = [i/self.unit for i in self.label['anchor']]
        self.plan = dict(index=2,visibleIndex=2,char='°',family='DemoSymbol',
                         postscript='DemoSymbol',glyph=sig,direction=[1,0],em=self.em,
                         origin=[self.x+self.em,self.y],probeOrigin=[self.x+self.em,self.y],
                         sourceFaces=['NotoSansCJKDemo']*3,before=0,after=0,sizeDelta=0)
        self.edit = dict(naturalSymbol=self.plan,sizePercent=.15)
        self.chosen = [dict(slide=1,shape=self.shape.shape_id,edit=self.edit)]
        self.out = self.folder/'chosen.pptx'
        apply_edit(self.shape,self.edit,self.unit)
        self.deck.save(self.out)

    def pdf(self,*,other=False,shift=0,missing=False,duplicate=False):
        path = self.folder/'response.pdf'
        with fitz.open() as doc:
            p = doc.new_page(width=1920,height=1080)
            for i,text in enumerate('中A°C'):
                symbol = i==2
                if symbol and missing:
                    continue
                font = (self.other if other else self.symbol) if symbol else self.host
                for _ in range(2 if symbol and duplicate else 1):
                    p.insert_text((self.x+i*self.em*.5+(shift if symbol else 0),self.y),text,
                                  fontfile=str(font),fontname='Sym' if symbol else 'Body',fontsize=self.em)
            # 测试 PDF 明确用 PostScript 名作为 BaseFont，与跨平台生成的字形实际名称一致。
            for xref,_,_,_,key,*_ in p.get_fonts():
                doc.xref_set_key(xref,'BaseFont','/DemoSymbol' if key=='Sym' else '/NotoSansCJKDemo')
            doc.save(path)
        return path

    def proof(self,**kwargs):
        pages = [dict(checks=[dict(kind='text',id='A',shape=self.shape.shape_id,
                                  box=[0,0,1920,1080],evidence='matched')])]
        return verify_deck(self.out,self.pdf(**kwargs),self.manifest,self.chosen,pages)[0]

    def test_actual_fonts_same_name_different_outline(self):
        self.assertTrue(self.proof()['passed'])
        item = self.proof(other=True)
        self.assertFalse(item['passed'])
        self.assertEqual(item['reason'],'embedded-glyph-mismatch')
        self.assertEqual(item['expectedFace'],item['face'])
        self.assertNotEqual(item['expectedGlyph'],item['glyph'])

    def test_shift_missing_and_duplicate_do_not_count_as_proven(self):
        self.assertEqual(self.proof(shift=.8)['reason'],'probe-origin-mismatch')
        self.assertEqual(self.proof(shift=3)['reason'],'source-origin-mismatch')
        self.assertFalse(self.proof(missing=True)['passed'])
        self.assertFalse(self.proof(duplicate=True)['passed'])
        self.plan.pop('probeOrigin')
        self.assertFalse(self.proof()['passed'])

    def test_native_name_and_guard_after_split(self):
        self.assertEqual(self.shape.text,self.label['text'])
        self.assertEqual([r.text for r in self.shape.text_frame.paragraphs[0].runs
                          if r.font.name=='DemoSymbol'],['°'])
        proposals = [dict(self.edit,sizePercent=n) for n in (-5,.1,3)]
        self.assertEqual(list(size_limited(self.shape,self.label,proposals)),[proposals[1]])
        self.shape.text_frame.paragraphs[0].runs[0].font.name='UndeclaredFace'
        self.deck.save(self.out)
        self.assertEqual(self.proof()['reason'],'unverified-text-or-native-runs')

    def test_optional_probes_bounded_and_wrong_sources_skipped(self):
        original=Presentation(self.raw).slides[0].shapes[0]
        args = (self.label,original,self.manifest[0]['aspect'],self.src,self.unit)
        b=Budget()
        with patch('pptx_symbols._detect',return_value=None) as lookup:
            for _ in range(20):
                self.assertEqual(b.trials(*args),[])
            self.assertEqual(lookup.call_count,8)
        with patch('pptx_symbols.shutil.which',return_value=None):
            self.assertEqual(Budget().trials(*args),[])
        with patch('pptx_symbols._detect',return_value=None) as lookup:
            lab = dict(self.label,runs=[dict(self.label['runs'][0],shift=1)])
            self.assertEqual(Budget().trials(lab,*args[1:]),[])
            self.assertEqual(Budget().trials(dict(lab,text='different'),*args[1:]),[])
            lookup.assert_not_called()

    def test_default_off_and_second_pass_never_escapes_total_size_limit(self):
        sid=self.shape.shape_id
        row=dict(shape=sid,sourceText=self.label['text'],kind='text',label='T001',
                 evidence='matched',passed=False,box=[224,330,304,365],error=.15,limit=.035)
        gate = dict(changed={(0,sid)},attempted={(0,sid)})
        def once():
            p=refine(self.raw,[dict(checks=[row])],[self.src],self.manifest,self.folder/'next.pptx',
                     lambda path:self.fail('Rejected candidates cannot be rendered'),**gate)
            self.assertEqual(p['slides'],0)
        with patch.dict(os.environ),patch('pptx_refine.options',return_value=[]), \
                patch('pptx_symbols.Budget') as create:
            os.environ.pop('DRAWIO_NATIVE_SYMBOLS',None)
            once()
            create.assert_not_called()
            os.environ['DRAWIO_NATIVE_SYMBOLS']='1'
            create.return_value.trials.return_value=[dict(self.edit,sizePercent=3.2)]
            once()
            create.return_value.trials.assert_called_once()

    def test_source_requires_matching_pixels_system_and_embedded_glyph(self):
        # 替代系统相关的两个子进程，返回本测试生成的文件。其他核对完全使用真实代码。
        _face.cache_clear()
        self.addCleanup(_face.cache_clear)
        ref = self.src.with_suffix('.png')
        with fitz.open(self.pdf()) as doc:
            data = doc.tobytes()
            png = doc[0].get_pixmap(alpha=True).tobytes('png')
        ref.write_bytes(png)
        def tool(command,**kwargs):
            if command[0]=='fc-match':
                name=self.symbol if command[-1].startswith(':postscriptname=') else self.host
                return str(name)+'\n0\n'
            self.assertEqual(command[0],'rsvg-convert')
            self.assertNotIn(b'href=',kwargs['input'])
            return png if command[-1]=='png' else data
        original=Presentation(self.raw).slides[0].shapes[0]
        args=(self.label,original,self.manifest[0]['aspect'],ref,self.unit)
        with patch('pptx_symbols.shutil.which',side_effect=lambda t:t), \
                patch('pptx_symbols.subprocess.check_output',side_effect=tool):
            candidates=Budget().trials(*args)
            self.assertTrue(0<len(candidates)<=16)
            self.assertEqual(candidates[0]['naturalSymbol']['glyph'],self.plan['glyph'])
            self.symbol=self.other
            _face.cache_clear()
            self.assertFalse(Budget().trials(*args))
            self.symbol,_=synthetic_font(self.folder,'DemoSymbol')
            _face.cache_clear()
            with fitz.open(self.pdf(shift=4)) as d:
                ref.write_bytes(d[0].get_pixmap(alpha=True).tobytes('png'))
            self.assertFalse(Budget().trials(*args))

    def test_final_deck_verification_is_mandatory_even_if_other_checks_pass(self):
        # 模拟外部渲染器的响应与其他检查均通过，仅实际 PDF 字形或位置有误。
        # 按同一执行路径确认升格失败，同时保留逐字证据、最终稿及对应页码。
        with fitz.open(self.pdf()) as doc:
            doc[0].get_pixmap(alpha=True).save(self.src.with_suffix('.png'))
        def audit(ppt,pdf,refs,nextfile,*,evidence,**kwargs):
            ok = ppt.stem=='round2'
            row = dict(label='T001',kind='text',id='R0002',shape=self.shape.shape_id,
                       passed=ok,error=.005 if ok else .06,evidence='matched',box=[224,330,304,365])
            evidence.append(dict(passed=ok,checks=[row],slide=1))
            return [row['error']],0
        def propose(ppt,pages,refs,manifest,nextfile,render,**kwargs):
            self.deck.save(nextfile)
            return dict(slides=1,chosen=[dict(self.chosen[0],before=[.06])])
        for name,args in (('wrong',{'other':True}),('moved',{'shift':.75}),('good',{})):
            folder=self.folder/name
            file=self.pdf(**args)
            def render(command,**kwargs):
                shutil.copyfile(file,Path(command[-1]).with_suffix('.pdf'))
            with self.subTest(case=name),patch('pptx_loop.subprocess.run',side_effect=render), \
                    patch('pptx_loop.review',side_effect=audit),patch('pptx_loop.refine',side_effect=propose):
                if not args:
                    report=run(folder,[self.src])
                    self.assertEqual(report['selected'],2)
                    self.assertTrue(report['symbolVerification'][0]['checks'][0]['passed'])
                    self.assertTrue((folder/'selected.pdf').exists())
                    continue
                with self.assertRaisesRegex(ValueError,'No selected'):
                    run(folder,[self.src])
                report=json.loads((folder/'qa.json').read_text())
                self.assertEqual(report['stopReason'],'unverified-native-symbol')
                self.assertIsNone(report['selected'])
                self.assertFalse(report['rounds'][-1]['passed'])
                self.assertTrue(report['rounds'][-1]['pages'][0]['passed'])
                fault=report['symbolVerification'][0]['checks'][0]
                self.assertFalse(fault['passed'])
                self.assertEqual((fault['slide'],fault['shape'],fault['region']),(1,self.shape.shape_id,'R0002'))
                self.assertTrue((folder/fault['referenceCrop']).is_file())
                self.assertTrue((folder/fault['renderedCrop']).is_file())
                self.assertFalse(list(folder.glob('selected.*')))
                self.assertTrue((folder/'round2.pdf').exists())


if __name__=='__main__':
    unittest.main()
