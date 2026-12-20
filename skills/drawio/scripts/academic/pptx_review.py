"""Review a rendered native deck against ordered reference PNGs, optionally adjust baselines."""
import sys,re,zipfile,fitz,numpy as np
from PIL import Image
from pptx import Presentation
from pathlib import Path
from io import BytesIO
from lxml import etree as ET

def review(deck,pdf,refs,nextfile=None):
 doc=fitz.open(pdf);prs=Presentation(deck)
 assert len(doc)==len(refs)==len(prs.slides)
 with zipfile.ZipFile(deck) as z:
  for name in z.namelist():
   if name.startswith('ppt/') and name.endswith('.xml'):
    b=z.read(name)
    if re.search(rb'<a:(outerShdw|innerShdw|prstShdw)\b',b):raise ValueError('shadow: '+name)
 width=1920;height=1080
 assert abs(prs.slide_width/prs.slide_height-width/height)<.001
 unit=prs.slide_width/width;problems=[];edits=[];scores=[];moved=0
 for i,(page,slide,ref) in enumerate(zip(doc,prs.slides,refs)):
  src=Image.open(ref).convert('RGBA')
  sc=.965*min(width/src.width,height/src.height)
  size=tuple(round(d*sc) for d in src.size)
  a=Image.new('RGB',(width,height),'white');im=src.resize(size,Image.Resampling.LANCZOS)
  a.paste(im,((width-size[0])//2,(height-size[1])//2),im)
  pix=page.get_pixmap(matrix=fitz.Matrix(2,2))
  b=Image.frombytes('RGB',(pix.width,pix.height),pix.samples).crop((0,0,width,height))
  lines=[s for block in page.get_text('dict')['blocks'] for line in block.get('lines',[]) for s in line['spans']]
  fonts=set()
  for s in lines:
   if re.search('[一-龥]',s['text']):
    fonts.add(s['font'])
    if not re.search('Songti|PingFang|Heiti|SimSun|YaHei|NotoSansCJK',s['font'],re.I):problems.append((i+1,s['font'],s['text']))
  if not fonts and any(re.search('[一-龥]',getattr(q,'text','')) for q in slide.shapes):problems.append((i+1,'missing Chinese'))
  A,B=[np.asarray(img.convert('L'),dtype=np.int16) for img in [a,b]]
  err=np.abs(A-B);mask=(A<225)|(B<225);moves=[];nt=0
  for q in slide.shapes:
   if q._element.tag.endswith('}pic'):raise ValueError('picture on page '+str(i+1))
   if not getattr(q,'text',''):continue
   nt+=1
   if q.rotation:continue
   l,t,w,h=[round(v/unit) for v in (q.left,q.top,q.width,q.height)]
   # Bound the search to the central text band, avoiding box borders.
   x=max(0,l);r=min(width,l+w);y=max(8,t+round(.09*h));z=min(height-8,t+round(.91*h))
   if r<=x or z-y<5:continue
   band=B[y:z,x:r];limit=min(7,max(1,round(.16*h)))
   def loss(d):return np.abs(A[y+d:z+d,x:r]-band).mean()
   start=loss(0);best=min(range(-limit,limit+1),key=lambda d:loss(d)+abs(d)*.55)
   if best and loss(best)<start*.91:
    moves.append(best)
    if nextfile:q.top+=round(best*unit)
  scores.append(float(err.mean()));moved+=len(moves)
  print(Path(ref).stem,'N',len(slide.shapes),'text',nt,'CJK',','.join(sorted(fonts)),'MAE',round(err.mean(),3),'ink',round(err[mask].mean(),2),'moves',len(moves))
  # Native-object edit and reopen test uses a disposable in-memory copy.
  edits.append([next((q for q in slide.shapes if getattr(q,'text','')),None)]+[next((q for q in slide.shapes if q._element.tag.endswith('}'+k) and not getattr(q,'text','')),None) for k in ('sp','cxnSp')])
 if problems:raise ValueError(str(problems[:12]))
 if nextfile:
  if Path(deck).resolve()==Path(nextfile).resolve():raise ValueError('use a new candidate path')
  prs.save(nextfile)
 for q,box,edge in edits:
  if q is not None:q.text='回读测试'
  for item in (box,edge):
   if item is not None:item.left=123456
 buf=BytesIO();prs.save(buf);buf.seek(0)
 for slide,items in zip(Presentation(buf).slides,edits):
  for j,obj in enumerate(items):
   if obj is None:continue
   new=next(q for q in slide.shapes if q.shape_id==obj.shape_id)
   assert (new.text=='回读测试' if not j else new.left==123456)
 return scores,moved
if __name__=='__main__':
 review(sys.argv[1],sys.argv[2],sys.argv[4:],None if sys.argv[3]=='-' else sys.argv[3])
