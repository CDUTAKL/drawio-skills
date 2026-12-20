"""Export basic academic SVG and draw.io geometry to native PowerPoint objects."""
import re,sys,math,base64,zlib,urllib.parse,html
from pathlib import Path
from lxml import etree as E
from fontTools.pens.recordingPen import RecordingPen
from fontTools.svgLib.path import parse_path
from pptx import Presentation
from pptx.util import Pt
from pptx.enum.shapes import MSO_SHAPE,MSO_CONNECTOR
from pptx.enum.text import PP_ALIGN,MSO_ANCHOR
from pptx.dml.color import RGBColor
from pptx.oxml.xmlchemy import OxmlElement
from PIL import ImageColor

def xml(b):return E.fromstring(b,E.XMLParser(resolve_entities=False,no_network=True))
def css(s):return dict(i.split(':',1) for i in s.split(';') if ':' in i)
def mx(root):
 d=root.find('diagram') if root.tag=='mxfile' else root
 if d.tag=='diagram':
  d=d[0] if len(d) else xml(urllib.parse.unquote(zlib.decompress(base64.b64decode(d.text),-15).decode()).encode())
 if d.tag!='mxGraphModel':raise ValueError('expected mxGraphModel')
 a=E.Element('svg',viewBox='0 0 '+d.get('pageWidth','1169')+' '+d.get('pageHeight','827'))
 boxes={}
 for c in d.findall('.//mxCell'):
  g=c.find('mxGeometry')
  if g is None:continue
  s=dict(i.split('=',1) for i in c.get('style','').split(';') if '=' in i)
  x,y,w,h=[float(g.get(i,0)) for i in ['x','y','width','height']]
  if c.get('parent') in boxes:
   X,Y=boxes[c.get('parent')][:2];x+=X;y+=Y
  boxes[c.get('id')]=(x,y,w,h)
  attr={'stroke':s.get('strokeColor','#000000'),'stroke-width':s.get('strokeWidth','1'),'fill':s.get('fillColor','#ffffff')}
  if s.get('dashed')=='1':attr['stroke-dasharray']=s.get('dashPattern','4 3')
  if c.get('edge'):
   def end(k):
    p=g.find('mxPoint[@as="'+k+'Point"]')
    if p is not None:return float(p.get('x',0)),float(p.get('y',0))
    X,Y,W,H=boxes[c.get(k)];q='exit' if k=='source' else 'entry'
    return X+W*float(s.get(q+'X',.5)),Y+H*float(s.get(q+'Y',.5))
   pts=[end('source')]+[(float(i.get('x')),float(i.get('y'))) for i in g.findall('Array/mxPoint')]+[end('target')]
   attr['fill']='none'
   if s.get('endArrow')!='none':attr['arrow']='1'
   E.SubElement(a,'polyline',points=' '.join('%s,%s'%i for i in pts),**attr)
   continue
  shape=s.get('shape',c.get('style','').split(';')[0])
  if shape=='triangle':
   p={'east':[(0,0),(1,.5),(0,1)],'west':[(1,0),(0,.5),(1,1)],'south':[(0,0),(.5,1),(1,0)],'north':[(0,1),(.5,0),(1,1)]}[s.get('direction','east')]
   E.SubElement(a,'polygon',points=' '.join(f'{x+i*w},{y+j*h}' for i,j in p),**attr)
  elif shape not in ['text','group']:
   E.SubElement(a,'rect',x=str(x),y=str(y),width=str(w),height=str(h),rx=str(float(s.get('arcSize',16))/2 if s.get('rounded')=='1' else 0),kind=shape,**attr)
  if c.get('value'):
   size=float(s.get('fontSize',12));style=int(s.get('fontStyle',0))
   val=html.unescape(re.sub('<[^>]*>','',re.sub('<br */?>','\n',c.get('value'))))
   for j,v in enumerate(val.splitlines()):
    E.SubElement(a,'text',{'font-family':s.get('fontFamily','Arial'),'font-size':str(size),'font-weight':str(700 if style&1 else 400),'font-style':'italic' if style&2 else 'normal','text-anchor':'middle','fill':s.get('fontColor','#000000'),'x':str(x+w/2),'y':str(y+h/2+.35*size+(j-(len(val.splitlines())-1)/2)*size*1.15)}).text=v
 return a

def export(files,out):
 prs=Presentation();prs.slide_width=12192000;prs.slide_height=6858000
 for file in files:
  a=xml(Path(file).read_bytes())
  if not a.tag.endswith('svg'):a=mx(a)
  x0,y0,W,H=map(float,a.get('viewBox').replace(',',' ').split())
  scale=min(prs.slide_width/W,prs.slide_height/H)*.965
  u=lambda x:round(float(x)*scale)
  X=lambda x:round(prs.slide_width/2+u(float(x)-x0-W/2))
  Y=lambda y:round(prs.slide_height/2+u(float(y)-y0-H/2))
  slide=prs.slides.add_slide(prs.slide_layouts[6]);sh=slide.shapes;sh.turbo_add_enabled=True
  defs={e.get('id'):e for e in a.iter() if e.get('id')}
  def color(v):return RGBColor(*ImageColor.getrgb(v)[:3])
  def paint(q,s):
   f=s.get('fill','black');b=s.get('stroke','none')
   if f.startswith('url(#'):
    stops=list(defs[f[5:-1]]);q.fill.gradient();q.fill.gradient_angle=275
    for st,r in zip(q.fill.gradient_stops,[stops[0],stops[-1]]):st.color.rgb=color(r.get('stop-color'))
   elif f=='none':q.fill.background()
   else:q.fill.solid();q.fill.fore_color.rgb=color(f)
   if b=='none':q.line.fill.background()
   else:
    q.line.color.rgb=color(b);q.line.width=max(1,u(s.get('stroke-width',1)))
    if s.get('stroke-dasharray','none')!='none':q.line.dash_style=4
  def draw(e,inherit={},dx=0,dy=0):
   if not isinstance(e.tag,str):return
   k=E.QName(e).localname
   if k in ('defs','metadata','title','desc','clipPath'):return
   s={**inherit,**e.attrib,**{i.strip():j.strip() for i,j in css(e.get('style','')).items()}}
   if k in ('svg','g'):
    for child in e:draw(child,{i:v for i,v in s.items() if i in ('fill','stroke','stroke-width','font-size','font-family')})
    return
   x=float(s.get('x',0))+dx;y=float(s.get('y',0))+dy
   if k=='use':
    draw(defs[e.get('{http://www.w3.org/1999/xlink}href')[1:]],{'stroke':s.get('stroke','black'),'stroke-width':s.get('stroke-width',1),'fill':'none'},x,y);return
   if k=='text':
    size=float(s.get('font-size','16').replace('px',''));v=''.join(e.itertext())
    if not v:return
    face=s.get('font-family','Arial').replace("'","").split(',')[0].strip()
    family=s.get('font-family','')
    east='宋体-简' if 'Songti' in family or '宋体' in family else ('黑体-简' if 'Heiti SC' in family else '苹方-简')
    if face in ('PingFang SC','Heiti SC','Songti SC'):face=east
    anchor=s.get('text-anchor','start');w=max(1.1,sum(1.03 if ord(ch)>255 else .66 for ch in v)+.4)*size;h=size*1.4
    angle=float(re.search('rotate\\(([-.0-9]+)',s.get('transform','rotate(0)'))[1])
    r=math.radians(angle);ox={'middle':0,'start':.5,'end':-.5}[anchor]*w;oy=-size*(.37 if re.search('[一-龥]',v) else .345)
    q=sh.add_textbox(X(x+ox*math.cos(r)-oy*math.sin(r)-w/2),Y(y+ox*math.sin(r)+oy*math.cos(r)-h/2),u(w),u(h));q.rotation=angle;q.name=v
    tf=q.text_frame;tf.auto_size=None;tf.word_wrap=False;tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    tf.margin_top=tf.margin_bottom=tf.margin_left=tf.margin_right=0
    p=tf.paragraphs[0];p.alignment={'middle':PP_ALIGN.CENTER,'start':PP_ALIGN.LEFT,'end':PP_ALIGN.RIGHT}[anchor]
    def run(t,z,sub=False):
     if not t:return
     b=p.add_run();b.text=t;f=b.font;f.name=face;f.size=Pt(max(1,u(z)/12700));f.bold=s.get('font-weight') in ('700','600','bold');f.italic=s.get('font-style')=='italic';f.color.rgb=color(s.get('fill','black'))
     pr=b._r.get_or_add_rPr();pr.set('lang','zh-CN' if re.search('[一-龥]',t) else 'en-US')
     for tag,font in [('ea',east),('cs',face)]:
      node=OxmlElement('a:'+tag);node.set('typeface',font);pr.append(node)
     if sub:pr.set('baseline','-20000')
    run(e.text,size)
    for c in e:run(c.text,float(c.get('font-size',size)),True);run(c.tail,size)
    return
   if k in ('rect','circle','ellipse'):
    if k!='rect':
     rx=float(s.get('r',s.get('rx')));ry=float(s.get('r',s.get('ry')));x=float(s['cx'])-rx;y=float(s['cy'])-ry;w,h=2*rx,2*ry;kind=MSO_SHAPE.OVAL
    else:
     if '%' in s.get('width','') or '%' in s.get('height',''):return
     w,h=float(s['width']),float(s['height']);rad=float(s.get('rx',0));kind={'ellipse':MSO_SHAPE.OVAL,'rhombus':MSO_SHAPE.DIAMOND}.get(s.get('kind'),MSO_SHAPE.ROUNDED_RECTANGLE if rad else MSO_SHAPE.RECTANGLE)
    q=sh.add_shape(kind,X(x),Y(y),u(w),u(h))
    if kind==MSO_SHAPE.ROUNDED_RECTANGLE:q.adjustments[0]=min(.5,rad/min(w,h))
    paint(q,s);return
   if k=='path':
    pen=RecordingPen();parse_path(s['d'],pen);parts=[]
    for op,pts in pen.value:
     if op=='moveTo':parts.append([])
     if op in ('moveTo','lineTo'):parts[-1].append(pts[0])
     elif op not in ('closePath','endPath'):raise ValueError('curved path requires flattening')
   elif k in ('polygon','polyline'):
    nums=list(map(float,re.split('[ ,\n]+',s['points'].strip())));parts=[list(zip(nums[::2],nums[1::2]))]
   elif k=='line':parts=[[(float(s['x'+j]),float(s['y'+j])) for j in '12']]
   else:raise ValueError(k)
   for part in parts:
    pts=[(X(i+dx),Y(j+dy)) for i,j in part]
    if len(pts)<2:continue
    if s.get('fill','black')=='none' or len(pts)==2:
     for start,end in zip(pts,pts[1:]):
      if start==end:continue
      q=sh.add_connector(MSO_CONNECTOR.STRAIGHT,*start,*end)
      if s.get('stroke','none')=='none':q.line.fill.background()
      else:
       q.line.color.rgb=color(s['stroke']);q.line.width=max(1,u(s.get('stroke-width',1)))
       if s.get('stroke-dasharray','none')!='none':q.line.dash_style=4
       if s.get('arrow') and end==pts[-1]:
        tip=OxmlElement('a:tailEnd');tip.set('type','triangle');q.line._get_or_add_ln().append(tip)
    else:
     if len(pts) in (4,5) and len(set(pts))==4 and len(set(i for i,j in pts))==2 and len(set(j for i,j in pts))==2:
      xx,yy=zip(*pts);paint(sh.add_shape(MSO_SHAPE.RECTANGLE,min(xx),min(yy),max(xx)-min(xx),max(yy)-min(yy)),s);continue
     b=sh.build_freeform(*pts[0]);b.add_line_segments(pts[1:],close=True);paint(b.convert_to_shape(),s)
  draw(a)
  for obj in sh:
   obj.shadow.inherit=False
   for ref in obj._element.xpath('./p:style/a:effectRef'):ref.set('idx','0')
  print(file,len(sh),flush=True)
 # Explicitly remove shadow definitions from the generated theme as well.
 for part in prs.part.package.iter_parts():
  if 'theme' in str(part.partname):
   tree=xml(part.blob)
   for tag in ['outerShdw','innerShdw','prstShdw']:
    for node in tree.findall('.//{*}'+tag):node.getparent().remove(node)
   part._blob=E.tostring(tree,encoding='UTF-8',xml_declaration=True)
 prs.save(out)
if __name__=='__main__':export(sys.argv[2:],sys.argv[1])
