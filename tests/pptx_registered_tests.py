"""Named font proof tests. Temporary, local fonts only. No installed CJK face, Cairo or network."""
from pathlib import Path
import sys
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch
from xml.etree import ElementTree as ET

from fontTools.fontBuilder import FontBuilder
from fontTools.pens.ttGlyphPen import TTGlyphPen
from fontTools.ttLib import TTFont
from fontTools.ttLib.tables._c_m_a_p import CmapSubtable
import pymupdf as fitz
from pptx import Presentation

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from editable_pptx import export
from pptx_print_check import pdf_evidence
from pptx_registered import _expected, _MixedCoverage, office_verifier, registered_verifier
from pptx_labels import text_sites, pdf_chars


FAMILY = 'Songti Example'
REGULAR = 'STSongti-Example-Regular'
BOLD = 'STSongti-Example-Bold'
ITALIC = 'STSongti-Example-Italic'


def font_file(folder,name,letters='功率',*,family=FAMILY,ps=REGULAR,weight=400,
              extra_width=0,extra_point=0,symbol_point=0,italic=False):
    # 字库 A、B 可以同名但笔画不同。两份子集也可只留下各自第一个字，复现 GID 复用。
    builder = FontBuilder(1000,isTTF=True)
    names = {ord(c):'uni%04X'%ord(c) for c in letters}
    order = ['.notdef',*names.values()]
    builder.setupGlyphOrder(order)
    builder.setupCharacterMap(names)
    glyphs = {}
    for key in order:
        pen = TTGlyphPen(None)
        pen.moveTo((40,0))
        pen.lineTo((40,700))
        dx = symbol_point if key==names.get(ord('°')) else 0
        pen.lineTo((350+extra_point+dx,560 if key==names.get(ord('功')) else 480))
        pen.lineTo((710,0))
        pen.closePath()
        glyphs[key] = pen.glyph()
    builder.setupGlyf(glyphs)
    builder.setupHorizontalMetrics({name:(1000+extra_width,40) for name in order})
    builder.setupHorizontalHeader(ascent=800,descent=-200)
    style='Italic' if italic else 'Bold' if weight>500 else 'Regular'
    builder.setupNameTable(dict(familyName=family,styleName=style,fullName=family+' '+style,
                                psName=ps,typographicFamily=family,typographicSubfamily=style))
    builder.setupOS2(sTypoAscender=800,sTypoDescender=-200,usWinAscent=800,
                     usWinDescent=200,usWeightClass=weight)
    if italic:
        builder.font['head'].macStyle |= 2
        builder.font['OS/2'].fsSelection = 1
    builder.setupPost(italicAngle=-12 if italic else 0)
    builder.setupMaxp()
    file = folder/(name+'.ttf')
    builder.save(file)
    return file


def synthetic_pdf(fonts,*,broken_map=False):
    with fitz.open() as doc:
        page=doc.new_page(width=400,height=200)
        for i,(font,face,text) in enumerate(fonts):
            page.insert_text((65+i*22,90),text,fontsize=22,fontname=f'Lab{i}',
                             fontfile=str(font))
        for xref,_,_,_,key,*_ in page.get_fonts():
            i=int(key[3:])
            _,ps,text=fonts[i]
            doc.xref_set_key(xref,'BaseFont','/'+ps)
            cmapref=int(doc.xref_get_key(xref,'ToUnicode')[1].split()[0])
            if len(fonts)>1:
                mapping='\n'.join(f'<{j:04X}> <{ord(c):04X}>' for j,c in enumerate(text,1))
                if broken_map and i==1:
                    mapping='<0001> <529F>'
                doc.update_stream(cmapref,(
                    '/CIDInit /ProcSet findresource begin 12 dict begin begincmap\n'
                    '1 begincodespacerange\n<0000> <ffff>\nendcodespacerange\n'
                    f'{len(text)} beginbfchar\n{mapping}\nendbfchar\n'
                    'endcmap end end').encode('ascii'))
        return doc.tobytes()


def office_pdf(ttf,ps=REGULAR,*,wrong_map=False,wrong_symbol=False,third='°'):
    """构造独立的单字节 PDF。实际使用的三字均有可检查的矢量轮廓和 ToUnicode。"""
    with TTFont(ttf) as font:
        mac=CmapSubtable.newSubtable(0)
        mac.platformID,mac.platEncID,mac.language=1,0,0
        mac.cmap=dict(enumerate(font.getGlyphOrder()[1:],1))
        if wrong_map:
            mac.cmap[2]=mac.cmap[1]
        font['cmap'].tables=[mac]
        font.save(ttf)
    raw=ttf.read_bytes()
    with fitz.open() as doc:
        def resource(meta,data=None):
            x=doc.get_new_xref()
            doc.update_object(x,'<< '+meta+' >>')
            if data is not None:
                doc.update_stream(x,data)
            return f'{x} 0 R'
        page=doc.new_page(width=400,height=200)
        name='ABCDEZ+'+ps
        program=resource('/Length1 '+str(len(raw)),raw)
        descriptor=resource(f'/Type/FontDescriptor/FontName/{name}/Flags 4/FontBBox[0 0 1000 1000]'
                            f'/ItalicAngle 0/Ascent 800/Descent -200/CapHeight 700/StemV 80/FontFile2 {program}')
        unicode_map=resource('',(
            '/CIDInit/ProcSet findresource begin 12 dict begin begincmap\n'
            '1 begincodespacerange\n<00> <FF>\nendcodespacerange\n'
            '3 beginbfchar\n<01> <529F>\n<02> <7387>\n<03> <'
            +('00BA' if wrong_symbol else f'{ord(third):04X}')+'>\nendbfchar\nendcmap end end').encode('ascii'))
        face=resource(f'/Type/Font/Subtype/TrueType/BaseFont/{name}/FirstChar 0/LastChar 3'
                      f'/Widths[0 1000 1000 1000]/FontDescriptor {descriptor}/ToUnicode {unicode_map}')
        doc.xref_set_key(page.xref,'Resources',f'<</Font<</F1 {face}>>>>')
        contents=resource('',b'BT /F1 22 Tf 65 110 Td <010203> Tj ET')
        doc.xref_set_key(page.xref,'Contents',contents)
        return doc.tobytes()


class RegisteredFace(unittest.TestCase):
    def setUp(self):
        temp=TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root=Path(temp.name)
        self.regular=font_file(self.root,'regular')
        self.bold=font_file(self.root,'bold',ps=BOLD,weight=700,extra_point=80)
        self.library={REGULAR:self.regular,BOLD:self.bold}
        self.svg=self.root/'test.svg'
        self.svg.write_text('<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 200">'
                            f'<text x="65" y="90" font-family="{FAMILY}" font-size="22">功率</text></svg>',
                            encoding='utf8')
        self.ppt=self.root/'test.pptx'
        self.record=export([self.svg],self.ppt)[0]
        self.deck=Presentation(self.ppt)
        self.unit=self.deck.slide_width/1920
        self.label=self.record['labels'][0]
        self.assertEqual(self.label['runs'][0]['cjkFamily'],FAMILY)
        def lookup(command,**kwargs):
            # 只替代两个系统工具。其余读取实际本地 name/cmap 表与生成的嵌入 PDF。
            if command[0]=='fc-match':
                key=command[-1].split('=',1)[1]
                return f'{self.library[key]}\n0\n'
            self.assertEqual(command[0],'rsvg-convert')
            data=kwargs['input']
            self.assertNotIn(b'href=',data)
            face=ITALIC if b'font-style="italic"' in data else BOLD if b'font-weight="bold"' in data else REGULAR
            letters=''.join(ET.fromstring(data.decode('utf8')).itertext())
            return synthetic_pdf([(self.library[face],face,letters)])
        for p in (patch('pptx_registered.shutil.which',side_effect=lambda name:name),
                  patch('pptx_registered.subprocess.check_output',side_effect=lookup)):
            p.start()
            self.addCleanup(p.stop)
        _expected.cache_clear()
        self.addCleanup(_expected.cache_clear)

    def office_check(self,*,ps=REGULAR,weight=400,wrong_map=False,wrong_symbol=False,cache=None,**kw):
        self.library[REGULAR]=font_file(self.root,'local','功率°')
        file=font_file(self.root,'embedded','功率°',ps=ps,weight=weight,**kw)
        raw=office_pdf(file,ps,wrong_map=wrong_map,wrong_symbol=wrong_symbol)
        self.label['text']=self.label['runs'][0]['text']='功率°'
        slide=self.deck.slides[0]
        next(s for s in slide.shapes if s.has_text_frame).text='功率°'
        labels=[self.label]
        with fitz.open(stream=raw,filetype='pdf') as doc:
            page=doc[0]
            row,=text_sites(labels,slide,page,self.unit,(1920,1080),
                            verify_named=office_verifier(page,labels,cache=cache))
        return row

    def test_simple_truetype_registration_and_symbol(self):
        row=self.office_check()
        self.assertNotIn('manualReview',row)
        self.assertNotIn('failure',row)
        self.assertNotIn('namedFontChanges',row)
        self.assertEqual(row['registeredFontProof']['indices'],[1,2])
        self.assertEqual(row['registeredFontProof']['symbolIndices'],[3])

    def test_probe_cache_must_not_cross_documents_even_with_same_object_numbers(self):
        cache={}
        self.assertNotIn('manualReview',self.office_check(cache=cache))
        self.assertIn('manualReview',self.office_check(cache=cache,symbol_point=1))

    def test_simple_truetype_font_weight_and_mapping_must_match(self):
        for attrs in ({'ps':'OtherSongtiFace'},{'family':'Other Family'},
                      {'ps':BOLD,'weight':700},{'weight':700},{'wrong_map':True}):
            with self.subTest(attrs=attrs):
                row=self.office_check(**attrs)
                self.assertIn('manualReview',row)

    def test_simple_truetype_symbol_must_match_code_and_shape(self):
        row=self.office_check(symbol_point=1)
        self.assertIn('manualReview',row)
        self.assertEqual(row['registeredFontProof']['unverified'][0]['character'],'°')
        self.assertEqual(self.office_check(wrong_symbol=True)['failure'],'Missing, changed or reordered PDF characters')

    def test_normal_label_does_not_probe_or_mutate_office_render(self):
        self.label['runs'][0]['cjkFamily']='STSongti Example'
        with patch('pptx_registered._style',side_effect=AssertionError) as probe:
            row=self.office_check()
        probe.assert_not_called()
        self.assertNotIn('registeredFontProof',row)

    def check(self,file=None,ps=REGULAR,*,raw=None):
        raw = raw or synthetic_pdf([(file or self.regular,ps,'功率')])
        with fitz.open(stream=raw,filetype='pdf') as doc:
            row,=pdf_evidence(doc,self.record,self.deck.slides[0],self.unit)
        return row

    def test_true_registered_alternate_and_weight(self):
        row=self.check()
        self.assertNotIn('manualReview',row)
        self.assertNotIn('namedFontChanges',row)
        self.assertEqual(row['registeredFontProof']['characters'],2)
        self.assertEqual(row['registeredFontProof']['faces'][0]['postscript'],REGULAR)
        self.label['runs'][0]['bold']=True
        self.assertIn('manualReview',self.check())
        self.assertNotIn('manualReview',self.check(self.bold,BOLD))

    def test_same_name_does_not_prove_identity(self):
        for field in ('extra_width','extra_point'):
            with self.subTest(field=field):
                modified=font_file(self.root,field,**{field:6})
                refusal=self.check(modified)
                self.assertIn('manualReview',refusal)
                self.assertEqual(refusal['registeredFontProof']['characters'],0)
        self.assertIn('manualReview',self.check(self.bold,BOLD))
        other=font_file(self.root,'lookalike',ps='SongtiExample-Fake')
        self.assertIn('manualReview',self.check(other,'SongtiExample-Fake'))

    def test_missing_evidence_or_false_fontconfig_match_does_not_clear_mismatch(self):
        with patch('pptx_registered.shutil.which',return_value=None):
            self.assertIn('manualReview',self.check())
        for attributes in ({'family':'Other Family'},{'ps':'UnrelatedFace'}):
            with self.subTest(attributes=attributes):
                _expected.cache_clear()
                self.library[REGULAR]=font_file(self.root,'wrong',**attributes)
                self.assertIn('manualReview',self.check())

    def test_embedded_metadata_cannot_contradict_the_registered_face(self):
        # 故意保留完全相同的路径、字宽和 PDF BaseFont，只改变内嵌字库自身的声明。
        for attrs in ({'weight':700},{'family':'Another Family'},{'ps':'OtherFace'}):
            with self.subTest(attrs=attrs):
                altered=font_file(self.root,'metadata',**attrs)
                self.assertIn('manualReview',self.check(altered))

    def test_italic_requires_matching_local_and_embedded_flags(self):
        # 字宽与轮廓完全相同。改变内嵌字体的斜体声明，正体请求不得因此通过。
        altered = font_file(self.root,'wrong-slant',italic=True)
        self.assertIn('manualReview',self.check(altered))
        self.assertIn('manualReview',self.office_check(italic=True))
        self.label['text']=self.label['runs'][0]['text']='功率'
        self.deck.slides[0].shapes[0].text='功率'
        self.label['runs'][0]['italic']=True
        self.library[ITALIC]=font_file(self.root,'true-italic',ps=ITALIC,italic=True)
        _expected.cache_clear()
        row = self.check(self.library[ITALIC],ITALIC)
        self.assertNotIn('manualReview',row)
        self.assertTrue(row['registeredFontProof']['faces'][0]['italic'])
        self.assertIn('manualReview',self.check(font_file(self.root,'upright',ps=ITALIC),ITALIC))

    def test_inconsistent_slant_or_oblique_is_unproven(self):
        for field in ('angle','flag','oblique'):
            with self.subTest(field=field):
                file=font_file(self.root,field)
                with TTFont(file) as font:
                    if field=='angle':
                        font['post'].italicAngle=-12
                    else:
                        font['OS/2'].version=4
                        font['OS/2'].fsSelection=512 if field=='oblique' else 1
                    font.save(file)
                self.assertIn('manualReview',self.check(file))

    def label_for(self,shape,text):
        return dict(shape=shape,runs=[dict(self.label['runs'][0],text=text)])

    def test_bad_label_does_not_poison_registered_glyphs(self):
        # PDF 中三字都有真实轮廓，但预期字库缺最后一个字。只允许两个完备的字过线。
        for office,third in [(True,'⇌'),(True,'雾'),(False,'雾')]:
            with self.subTest(office=office,third=third):
                _expected.cache_clear()
                file=font_file(self.root,'third','功率'+third)
                raw=office_pdf(file,third=third) if office else synthetic_pdf([(file,REGULAR,'功率'+third)])
                with fitz.open(stream=raw,filetype='pdf') as doc:
                    page=doc[0]
                    got=pdf_chars(page,(400,200))
                    self.assertEqual(''.join(g['c'] for g in got),'功率'+third)
                    good,bad=self.label_for(1,'功率'),self.label_for(2,third)
                    for first in (good,bad):
                        verifier=registered_verifier(page,[good,bad],office=office)
                        verifier(first,got[:2] if first is good else got[2:])
                        self.assertEqual(verifier(good,got[:2])['indices'],[1,2])
                        self.assertEqual(verifier(bad,got[2:])['unverified'][0]['character'],third)
                    if office:
                        self.assertEqual(office_verifier(page,[good,bad])(good,got[:2])['indices'],[1,2])
                    mixed=self.label_for(3,'功率'+third)
                    result=registered_verifier(page,[mixed],office=office)(mixed,got)
                    self.assertEqual(result['characters'],0)
                    self.assertEqual(len(result['unverified']),3)

    def test_batch_first_and_bounded_label_probes(self):
        # 此处只验证调用次数。无论失败多少次，都不能把缺少登记证明的字形判为通过。
        labels=[self.label_for(i,chr(0x4e00+i)) for i in range(20)]
        def probe(group,error):
            with patch('pptx_registered._expected',side_effect=error) as lookup:
                verify=registered_verifier(None,group)
                for label in group*2:
                    glyphs=[dict(c=c,font=REGULAR) for r in label['runs'] for c in r['text']]
                    self.assertEqual(len(verify(label,glyphs)['unverified']),len(glyphs))
                return lookup.call_count
        self.assertEqual(probe(labels,_MixedCoverage()),1+8)
        self.assertEqual(probe(labels,ValueError('font mismatch')),1)
        self.assertEqual(probe(labels[:1],_MixedCoverage()),1)
        # 同样的字样只试一次。超过 64 个独立字符的标签不再拆试。
        self.assertEqual(probe(labels[:2]+[self.label_for(99,'一')],_MixedCoverage()),1+2)
        big=self.label_for(30,''.join(chr(0x5100+i) for i in range(65)))
        self.assertEqual(probe([big,labels[0]],_MixedCoverage()),1+1)
        # 四种样式，单个标签最多另做两次独立核验。
        for i,label in enumerate(labels[:2]):
            label['runs']=[dict(label['runs'][0],bold=b,italic=it) for b in (True,False) for it in (True,False)]
        self.assertEqual(probe(labels[:2],_MixedCoverage()),4+2+2)

    def test_shared_batch_does_not_retry_shape_or_metric_failure(self):
        for delta in (0,50):
            with self.subTest(delta=delta):
                raw=synthetic_pdf([(font_file(self.root,'change',extra_point=delta),REGULAR,'功率')])
                with fitz.open(stream=raw,filetype='pdf') as doc, patch(
                        'pptx_registered._expected',wraps=_expected) as lookup:
                    labels=[self.label_for(1,'功'),self.label_for(2,'率')]
                    got=pdf_chars(doc[0],(400,200))
                    verify=registered_verifier(doc[0],labels)
                    for label,g in zip(labels,got,strict=True):
                        self.assertEqual(verify(label,[g])['characters'],0 if delta else 1)
                    self.assertEqual(lookup.call_count,1)

    def test_gid_reuse_across_two_subsets(self):
        pair=[(font_file(self.root,'first','功'),REGULAR,'功'),
              (font_file(self.root,'second','率'),REGULAR,'率')]
        row=self.check(raw=synthetic_pdf(pair))
        self.assertNotIn('manualReview',row)
        self.assertEqual(row['registeredFontProof']['characters'],2)
        self.assertIn('manualReview',self.check(raw=synthetic_pdf(pair,broken_map=True)))

    def test_changed_one_glyph_cannot_borrow_the_adjacent_proof(self):
        pair=[(font_file(self.root,'first','功'),REGULAR,'功'),
              (font_file(self.root,'second','率',extra_point=15),REGULAR,'率')]
        row=self.check(raw=synthetic_pdf(pair))
        self.assertIn('manualReview',row)
        self.assertEqual(row['registeredFontProof']['indices'],[1])
        self.assertEqual(row['namedFontChanges'][0]['index'],2)

    def test_unproven_cid_to_gid_map_is_not_identity(self):
        pair=[(font_file(self.root,'first','功'),REGULAR,'功'),
              (font_file(self.root,'second','率'),REGULAR,'率')]
        with fitz.open(stream=synthetic_pdf(pair),filetype='pdf') as doc:
            font=doc[0].get_fonts()[0][0]
            desc=int(doc.xref_get_key(font,'DescendantFonts')[1][1:].split()[0])
            stream=doc.get_new_xref()
            doc.update_object(stream,'<<>>')
            doc.update_stream(stream,b'\x00\x00\x00\x01')
            doc.xref_set_key(desc,'CIDToGIDMap',f'{stream} 0 R')
            row=self.check(raw=doc.tobytes())
        self.assertIn('manualReview',row)
        self.assertEqual(row['registeredFontProof']['characters'],0)


if __name__=='__main__':
    unittest.main()
