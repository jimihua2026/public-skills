from reportlab.pdfgen import canvas
from reportlab.lib.units import mm
from reportlab.lib.utils import ImageReader
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfbase import pdfmetrics as fm
from reportlab.lib.pagesizes import A4
from pathlib import Path
from collections import defaultdict
import json,math
import os,sys
spec=json.loads(Path('spec.json').read_bytes())
cards=spec['cards']
pgms=sorted(Path('.').glob('page-*.pgm'),key=lambda p:int(p.stem.split('-')[1]))
if len(pgms)!=len(cards):raise ValueError('灰度文件数量异常')
for t,file in zip(cards,pgms):
 t['gray']=str(file)
 t['note']=t['print_note'] or t['note'].split('】',1)[-1]
 t['title']=t['print_title'] or t['title']
fontdir=Path(os.environ.get('PTCG_FONTS','C:/Windows/Fonts'))
for font,path in {'cn':'msyh.ttc','cnB':'msyhbd.ttc','jp':'YuGothM.ttc','jpB':'YuGothB.ttc','num':'segoeui.ttf','bold':'segoeuib.ttf'}.items():
 fm.registerFont(TTFont(font,str(fontdir/path)))
target=Path(sys.argv[1])
p=canvas.Canvas(str(target),pagesize=A4,pageCompression=1,pdfVersion=(1,4))
p.setTitle(spec['title']+'占位卡（A 款灰度版）')
p.setSubject('日文实体卡收藏清单，发行顺序，63 × 88 mm')
p.setAuthor('日文卡收藏册')
p.setLineJoin(1)
dark=.115;muted=.285;ink=.17
mins=defaultdict(lambda:99)
def width(s,f,sz):return fm.stringWidth(str(s),f,sz)/mm
def T(x,y,string,sz,font='cn',gray=dark,align='l',limit=None):
 s=str(string)
 assert all(ord(c) in fm.getFont(font).face.charWidths for c in s),(font,s)
 if limit is not None and limit<=0:raise ValueError(s)
 if limit:sz=min(sz,sz*limit/width(s,font,sz))
 w=width(s,font,sz)
 if align=='r':x-=w
 if align=='c':x-=w/2
 if y<88 and y>1 and limit:
  mins[font]=min(mins[font],sz)
  assert sz>=6.2,(s,sz)
 p.setFillGray(gray);p.setFont(font,sz)
 p.drawString(x*mm,-y*mm,s)
 return w
def line(x1,y1,x2,y2,gray,w=.16):
 p.setStrokeGray(gray);p.setLineWidth(w*mm)
 p.line(x1*mm,-y1*mm,x2*mm,-y2*mm)
def badge(s):
 size=min(7.2,7.2*25/width(s,'cnB',7.2));w=width(s,'cnB',size)+4.3
 assert size>=6.2,s
 p.setFillGray(.9)
 p.roundRect((59.5-w)*mm,-72.35*mm,w*mm,5*mm,mm,stroke=0,fill=1)
 T(59.5-w/2,71,s,size,'cnB',ink,'c')
 return w
def card(t):
 h=56.7;w=h*868/1212
 p.drawImage(ImageReader(t['gray']),(31.5-w/2)*mm,-(2.7+h)*mm,w*mm,h*mm)
 T(2.1,6.2,t['id'],8.05,'bold',ink,limit=8.1)
 T(59.7,6.2,'另列' if t['group']=='另列' else '占位',7.25,'cn',muted,'r')
 zh,jp=t['zh'],t['name']
 a=width(zh,'cnB',12);b=width(jp,'jpB',8.1)
 allow=min(a,max(24,53.6-b))
 if b>53.6-allow and width(jp,'jpB',6.3)>53.6-allow:allow=53.6-width(jp,'jpB',6.3)
 w=T(3.5,65.1,zh,12,'cnB',dark,'l',allow)
 T(59.5,64.9,jp,8.1,'jpB',muted,'r',53.6-w)
 badgewidth=badge(t['finish'])
 label=t['no'] if t['no'].endswith('/'+t['code']) else t['code']+'   '+t['no']
 T(3.5,71.25,label,10.6,'bold' if label.isascii() else 'cnB',ink,'l',53-badgewidth)
 T(3.5,77.0,t['note'],7.85,'cn',muted,'l',56)
 line(3.5,79.85,59.5,79.85,.695,.18)
 T(3.5,84.6,t['year'],7.6,'bold',muted)
 T(11.1,84.6,t['title'],7.15,'jp',muted,'l',48.4)
def marks():
 for x in (10.5,73.5,136.5,199.5):
  line(x,13.2,x,15.9,.35,.18);line(x,281.1,x,283.8,.35,.18)
 for y in (16.5,104.5,192.5,280.5):
  line(7.1,y,10,y,.35,.18);line(200,y,202.9,y,.35,.18)
 p.saveState();p.setDash([1.1,2.4])
 for x in (10.5,73.5,136.5,199.5):line(x,16.5,x,280.5,.65,.115)
 for y in (16.5,104.5,192.5,280.5):line(10.5,y,199.5,y,.65,.115)
 p.restoreState()
 for x in (73.5,136.5):
  for y in (104.5,192.5):
   line(x-.75,y,x+.75,y,.4,.13);line(x,y-.75,x,y+.75,.4,.13)
pages=math.ceil(len(cards)/9)
for i in range(pages):
 items=cards[i*9:i*9+9]
 p.translate(0,A4[1]);p.setLineJoin(1)
 p.bookmarkPage('p'+str(i))
 p.addOutlineEntry(f"打印页 {i+1:02}　{items[0]['id']} 至 {items[-1]['id']}",'p'+str(i),level=0)
 head=T(10.5,10.55,spec['title'],10,'cnB',limit=85)
 T(15+head,10.55,'日文卡占位卡',8.25,'cn',muted)

 T(199.5,10.55,'打印页  %02d / %02d'%(i+1,pages),8.15,'cnB',muted,'r')
 for j,t in enumerate(items):
  p.saveState();p.translate((10.5+j%3*63)*mm,-(16.5+j//3*88)*mm)
  card(t);p.restoreState()
 marks()
 T(10.5,289.65,'A4  /  100% 实际大小  /  单面打印  /  沿虚线裁切  /  单张 63 × 88 mm',7.6,'cn',muted)
 T(144.5,289.65,'50 mm',7.25,'num',muted,'r')
 line(149.5,288.7,199.5,288.7,ink,.21)
 for k in range(11):
  x=149.5+5*k;l=1.25 if k%5==0 else .73
  line(x,288.7-l,x,288.7+l,ink,.17)
 p.showPage()
p.save()
print(mins, target, target.stat().st_size)
