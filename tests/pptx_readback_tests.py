"""Standalone readback tests. Save/reload each mutation, with no original art on disk."""
import io
from pathlib import Path
import sys
import unittest

from lxml import etree as ET
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.util import Pt

sys.path.insert(0, str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from editable_pptx import add_page
from pptx_print import print_svg


def reload_deck(deck):
    buf = io.BytesIO()
    deck.save(buf)
    return Presentation(buf)


def sample(path='M100 40 H200 V130 H90', width=4.5, profile='standard', named=True):
    # 后两段包含反向线。对非连线禁用翻转时，必须保留连线的方向标志。
    xml = f'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 800 450">
      <path d="{path}" stroke="#146C82" fill="none" stroke-width="{width}"/>
      <text x="100" y="300" font-family="PingFang SC" font-size="15" font-weight="bold">负荷 <tspan font-weight="normal">预测</tspan><tspan baseline-shift="sub">i</tspan></text>
      </svg>'''
    deck = Presentation()
    deck.slide_width,deck.slide_height = 12192000,6858000
    add_page(deck,ET.fromstring(xml.encode()),profile=='libreoffice',name_paths=named)
    return reload_deck(deck)


class Readback(unittest.TestCase):
    def svg(self,deck,profile='standard'):
        deck = reload_deck(deck)
        slide = deck.slides[0]
        original = slide._element.xml
        try:
            return ET.fromstring(print_svg(deck,0,(800,450),profile))
        finally:
            self.assertEqual(original,slide._element.xml,'Readback modified a native object')

    def test_explicit_no_autofit_is_harmless(self):
        deck = sample()
        expected = ET.tostring(self.svg(deck))
        deck.slides[0].shapes[-1].text_frame.auto_size = MSO_AUTO_SIZE.NONE
        self.assertEqual(expected,ET.tostring(self.svg(deck)))

    def test_unsupported_text_edits_are_located(self):
        for edit,reason in [
            ('top','vertically centered'),('bottom','vertically centered'),('wrap','wrapping'),
            ('autofit','auto-fit'),('spacing','spacing'),('after','spacing'),('tab','tab'),
            ('flipH','shape flip'),('flipV','shape flip'),('glow','effect'),('softEdge','effect')
        ]:
            with self.subTest(edit=edit):
                deck = sample()
                q = deck.slides[0].shapes[-1]
                frame = q.text_frame
                para = frame.paragraphs[0]
                if edit=='top':
                    frame.vertical_anchor = MSO_ANCHOR.TOP
                elif edit=='bottom':
                    frame.vertical_anchor = MSO_ANCHOR.BOTTOM
                elif edit=='wrap':
                    frame.word_wrap = True
                elif edit=='autofit':
                    frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
                elif edit=='spacing':
                    para.line_spacing = 2.0
                elif edit=='after':
                    para.space_after = Pt(8)
                elif edit=='tab':
                    para.runs[0].text = '负荷\t'
                elif edit.startswith('flip'):
                    q._element.xpath('./p:spPr/a:xfrm')[0].set(edit,'true' if edit=='flipV' else '1')
                else:
                    effect = OxmlElement('a:'+edit)
                    effect.set('rad','14000')
                    if edit=='glow':
                        color = OxmlElement('a:srgbClr')
                        color.set('val','C01010')
                        effect.append(color)
                    q._element.xpath('./p:spPr/a:effectLst')[0].append(effect)
                with self.assertRaisesRegex(ValueError,f'Page 1 object {q.shape_id}: .*{reason}'):
                    self.svg(deck)

    def test_chinese_font_size_bold_subscript_and_rotation(self):
        for profile in ('standard','libreoffice'):
            with self.subTest(profile=profile):
                deck = sample(profile=profile)
                q = deck.slides[0].shapes[-1]
                run,second,_ = q.text_frame.paragraphs[0].runs
                run.text = '站内  电量 & '
                run.font.size = Pt(22)
                run.font.bold = True
                second.text = '估计'
                second.font.bold = False
                q.rotation = -90
                original_name = q.name
                root = self.svg(deck,profile)
                label = root.find('{*}text')
                self.assertNotEqual(original_name,''.join(label.itertext()))
                self.assertEqual('站内  电量 & 估计i',''.join(label.itertext()))
                self.assertEqual('preserve',label.get('{http://www.w3.org/XML/1998/namespace}space'))
                self.assertTrue(label.get('transform').startswith('rotate(-90 '))
                self.assertEqual('bold',label.get('font-weight'))
                self.assertAlmostEqual(Pt(22)/(.965*12192000/800),float(label.get('font-size')),delta=.01)
                self.assertEqual('normal',label[0].get('font-weight'))
                self.assertEqual('sub',label[1].get('baseline-shift'))

    def test_only_canonical_right_angles_are_omitted(self):
        for width in (2,2.5):
            # 分别是原生半宽不整，以及原生宽度为偶数但 SVG 舍入后无法证明完全覆盖。
            self.assertEqual(2,len(self.svg(sample(width=width)).findall('{*}rect')))
        for width in (4.5,10):
            with self.subTest(width=width):
                deck = sample(width=width)
                self.assertEqual(2,sum(q.name.endswith('-miter') for q in deck.slides[0].shapes))
                svg = self.svg(deck)
                self.assertEqual([],svg.findall('{*}rect'))
                self.assertEqual('M100 40 L200 40 L200 130 L90 130',svg[0].get('d'))
        for profile,named in [('standard',False),('libreoffice',True)]:
            svg = self.svg(sample(profile=profile,named=named),profile)
            self.assertEqual(2,len(svg.findall('{*}rect')))
        # 形状太短时，直角虽相接，补片可能伸出端帽，必须保留。
        self.assertEqual(1,len(self.svg(sample('M199.5 40 H200 V130')).findall('{*}rect')))

    def test_edited_patch_is_retained(self):
        for edit in ('name','fill','width','move','outline','metadata','id','reorder','intervening'):
            with self.subTest(edit=edit):
                deck = sample()
                shapes = deck.slides[0].shapes
                q = shapes[3]
                if edit=='name':
                    q.name = 'kept'
                elif edit=='fill':
                    q.fill.fore_color.rgb = RGBColor(225,120,99)
                elif edit=='width':
                    q.width += 1
                elif edit=='move':
                    q.left += 1
                elif edit=='outline':
                    q.line.color.rgb = RGBColor(225,120,99)
                    q.line.width = Pt(1)
                elif edit=='metadata':
                    q._element.xpath('.//p:cNvPr')[0].set('descr','edited')
                elif edit=='id':
                    q._element.xpath('.//p:cNvPr')[0].set('id','785')
                elif edit=='reorder':
                    q._element.addprevious(shapes[4]._element)
                elif edit=='intervening':
                    q._element.addprevious(shapes[-1]._element)
                root = self.svg(deck)
                rects = root.findall('{*}rect')
                self.assertEqual(2 if edit in ('name','id','reorder','intervening') else 1,len(rects))
                if edit=='fill':
                    self.assertEqual('#E17863',rects[0].get('fill'))
                if edit=='outline':
                    self.assertEqual('#E17863',rects[0].get('stroke'))
                if edit=='move':
                    self.assertGreater(float(rects[0].get('x')),197.75004)
                if edit=='width':
                    self.assertGreater(float(rects[0].get('width')),4.50006)

    def test_split_or_restyled_wire_restores_patch(self):
        for edit in ('color','width','move','rename','disconnect','cap','bad-id','different-wire'):
            with self.subTest(edit=edit):
                deck = sample()
                shapes = deck.slides[0].shapes
                q = shapes[1]
                if edit=='color':
                    q.line.color.rgb = RGBColor(70,80,90)
                elif edit=='width':
                    q.line.width += 1
                elif edit=='move':
                    q.left += 1
                elif edit=='rename':
                    q.name = 'detached'
                elif edit=='disconnect':
                    q.begin_y += 1
                elif edit=='bad-id':
                    q._element.xpath('.//p:cNvPr')[0].set('id','785')
                elif edit=='different-wire':
                    q.name = 'Wire L002 segment 2'
                elif edit=='cap':
                    for s in list(shapes)[:3]:
                        s._element.xpath('./p:spPr/a:ln')[0].set('cap','rnd')
                root = self.svg(deck)
                self.assertEqual(1 if edit=='disconnect' else 2,len(root.findall('{*}rect')))
                spans = sum(p.get('d').count('L') for p in root.findall('{*}path'))
                self.assertEqual(3,spans+len(root.findall('{*}line')))
                if edit=='color':
                    self.assertEqual('#46505A',root[1].get('stroke'))

    def test_local_edit_does_not_repaint_the_other_corner(self):
        for changed,y in ((0,37.75),(2,127.75)):
            with self.subTest(segment=changed):
                deck = sample()
                deck.slides[0].shapes[changed].line.color.rgb = RGBColor(70,80,90)
                root = self.svg(deck)
                rect, = root.findall('{*}rect')
                self.assertAlmostEqual(float(rect.get('y')),y,delta=.0001)
                self.assertEqual('#146C82',rect.get('fill'))

    def test_extra_rectangle_with_identical_geometry_survives(self):
        from copy import deepcopy
        deck = sample()
        shapes = deck.slides[0].shapes
        dup = deepcopy(shapes[4]._element)
        dup.xpath('.//p:cNvPr')[0].set('id','999')
        shapes[4]._element.addnext(dup)
        self.assertEqual(1,len(self.svg(deck).findall('{*}rect')))


if __name__=='__main__':
    unittest.main(verbosity=2)
