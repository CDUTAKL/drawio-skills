"""Reject unrendered layers and unsupported visible edits after a real PPTX round trip."""
from copy import deepcopy
from io import BytesIO
from pathlib import Path
import sys
import unittest

from lxml import etree as ET
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml.xmlchemy import OxmlElement

sys.path.insert(0,str(Path(__file__).resolve().parents[1]/'skills/drawio/scripts/academic'))
from editable_pptx import add_page
from pptx_print import print_svg


def save(deck):
    blob = BytesIO()
    deck.save(blob)
    return blob.getvalue()


def child(parent,tag,**attrs):
    node = OxmlElement(tag)
    node.attrib.update(attrs)
    parent.append(node)
    return node


class VisibleReadback(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        # 只在内存中建立标准 PPT。每个反例独立读入、修改、保存后再次打开。
        deck = Presentation()
        deck.slide_width,deck.slide_height = 12192000,6858000
        add_page(deck,ET.fromstring(b'''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 400 200">
          <rect x="20" y="20" width="360" height="160" stroke="#003355" fill="#BCE8DD"/>
          <path d="M35 35 L65 50 L35 65 Z" fill="#555555" stroke="#123456"/>
          <text x="200" y="115" text-anchor="middle" font-size="40" font-family="Arial">ABC</text>
          </svg>'''),False,name_paths=True)
        cls.original = save(deck)
        cls.expected = print_svg(Presentation(BytesIO(cls.original)),0,(400,200),'standard')

    def fresh(self):
        self.deck = Presentation(BytesIO(self.original))
        self.slide = self.deck.slides[0]
        self.rect,self.path,self.label = self.slide.shapes
        self.frame = self.label.text_frame
        self.para = self.frame.paragraphs[0]

    def read(self):
        deck = Presentation(BytesIO(save(self.deck)))
        snapshot = deck.slides[0]._element.xml
        try:
            return print_svg(deck,0,(400,200),'standard')
        finally:
            self.assertEqual(snapshot,deck.slides[0]._element.xml)

    def test_equivalent_booleans_and_plain_edits(self):
        self.fresh()
        self.slide._element.set('show','true')
        self.label._element.xpath('./p:nvSpPr/p:cNvSpPr')[0].set('txBox','true')
        self.frame._bodyPr.attrib.update(dict(vert='horz',rot='0',rtlCol='false',numCol='1'))
        self.para._p.pPr.attrib.update(dict(marL='0',marR='0',indent='0',rtl='false'))
        child(self.para._p.pPr,'a:buNone')
        line = self.rect._element.xpath('./p:spPr/a:ln')[0]
        line.attrib.update(dict(cmpd='sng',algn='ctr'))
        child(line,'a:prstDash',val='solid')
        child(line,'a:headEnd',type='none')
        self.assertEqual(self.expected,self.read())
        self.para.runs[0].text = 'XYZ'
        self.label.rotation = 90
        self.rect.line.color.rgb = RGBColor(0xAB,0x12,0x34)
        svg = ET.fromstring(self.read())
        self.assertEqual(svg.find('{*}text').text,'XYZ')
        self.assertIn('rotate(90 ',svg.find('{*}text').get('transform'))
        self.assertEqual(svg.find('{*}rect').get('stroke'),'#AB1234')

    def test_text_semantics_and_orientation(self):
        for name,value in [('vert','vert'),('rot','5400000'),('numCol','2'),('upright','true'),
                           ('marL','1500000'),('marR','600'),('indent','-150'),('rtl','1'),
                           ('buChar','●'),('buAutoNum','arabicPeriod'),('fld','slidenum'),
                           ('prstTxWarp','textArchUp'),('defRPr','sng')]:
            with self.subTest(name=name):
                self.fresh()
                if name in ('marL','marR','indent','rtl'):
                    self.para._p.pPr.set(name,value)
                elif name=='buChar':
                    child(self.para._p.pPr,'a:buChar',char=value)
                elif name=='buAutoNum':
                    child(self.para._p.pPr,'a:buAutoNum',type=value)
                elif name=='prstTxWarp':
                    child(self.frame._bodyPr,'a:prstTxWarp',prst=value)
                elif name=='defRPr':
                    child(self.para._p.pPr,'a:defRPr',u=value)
                elif name=='fld':
                    self.para.clear()
                    child(self.para._p,'a:fld',type=value,id='{AA010203-1234-1234-1234-123456789ABC}')
                else:
                    self.frame._bodyPr.set(name,value)
                with self.assertRaisesRegex(ValueError,f'Page 1 object {self.label.shape_id}:'):
                    self.read()

    def test_paint_modifiers(self):
        for name,value in [('cmpd','dbl'),('algn','in'),('bevel',None),
                           ('fill','none'),('stroke','false')]:
            with self.subTest(name=name):
                self.fresh()
                if name in ('fill','stroke'):
                    self.path._element.xpath('.//a:path')[0].set(name,value)
                else:
                    ln = self.rect._element.xpath('./p:spPr/a:ln')[0]
                    if value is None:
                        child(ln,'a:'+name)
                    else:
                        ln.set(name,value)
                with self.assertRaisesRegex(ValueError,'Page 1 object'):
                    self.read()

    def test_unrendered_slide_layers(self):
        for edit in ('0','false','background','layout','master','theme','alternate','root'):
            with self.subTest(edit=edit):
                self.fresh()
                layout = self.slide.slide_layout
                master = layout.slide_master
                tree = self.slide.shapes._spTree
                if edit in ('0','false'):
                    self.slide._element.set('show',edit)
                elif edit=='background':
                    self.slide.background.fill.solid()
                    self.slide.background.fill.fore_color.rgb = RGBColor(200,0,0)
                elif edit in ('layout','master'):
                    node = deepcopy(self.rect._element)
                    node.xpath('.//p:cNvPr')[0].set('id','912')
                    (layout if edit=='layout' else master).shapes._spTree.append(node)
                elif edit=='theme':
                    theme = master.part.part_related_by(RT.THEME)
                    root = ET.fromstring(theme.blob)
                    root.find('./{*}themeElements/{*}clrScheme/{*}lt1/*').set('lastClr','FF0000')
                    theme.blob = ET.tostring(root)
                elif edit=='alternate':
                    ns = '{http://schemas.openxmlformats.org/markup-compatibility/2006}'
                    branch = ET.SubElement(tree,ns+'AlternateContent')
                    ET.SubElement(branch,ns+'Fallback').append(self.rect._element)
                else:
                    xf = child(tree.xpath('./p:grpSpPr')[0],'a:xfrm')
                    for name in ('off','ext','chOff','chExt'):
                        child(xf,'a:'+name,**(dict(x='500' if name=='off' else '0',y='0')
                              if name.lower().endswith('off') else dict(cx='5000',cy='5000')))
                with self.assertRaisesRegex(ValueError,'Page 1:'):
                    self.read()


if __name__=='__main__':
    unittest.main(verbosity=2)
