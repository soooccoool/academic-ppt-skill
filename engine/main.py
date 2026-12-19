#!/usr/bin/env python3
"""Small native PowerPoint baseline. Source wording is supplied by the plan, never invented."""
import argparse, copy, json, math, os, re, shutil, subprocess, sys, tempfile, hashlib, io
from pathlib import Path
from functools import lru_cache
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR, MSO_SHAPE_TYPE
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR, MSO_AUTO_SIZE
from pptx.oxml.xmlchemy import OxmlElement
from pptx.oxml.ns import qn
from PIL import Image, ImageOps, ImageFont, ImageDraw
import jsonschema
ROOT=Path(__file__).resolve().parents[1]
W,H=13.333333,7.5
EMU=914400
THEMES={
 'ink':dict(bg='FAF9F6',ink='263238',main='35565B',soft='E7EEEB',line='BAC9C5',accent='E6D8C4',muted='4F5C5E'),
 'scholar':dict(bg='FFFFFF',ink='242D35',main='304D69',soft='E9EFF5',line='BAC9D6',accent='EAE0CB',muted='53626E'),
 'oriental':dict(bg='F8F6EE',ink='252D28',main='315947',soft='E3E9DD',line='B9C8B7',accent='9B4635',muted='536358'),
 'warm':dict(bg='FDFBF8',ink='312D2A',main='824D49',soft='F2E8E4',line='D5C3BA',accent='E9DEC5',muted='675E58')}
LAYOUTS={'title','hierarchy','tree','columns','sequence','timeline','comparison','evidence','narrative','composite','gallery'}
DEFAULT_FONT='Microsoft YaHei' if sys.platform=='win32' else 'Noto Sans CJK SC'
WIN_FONTS={
 'microsoft yahei':('msyh.ttc','msyhbd.ttc'),'微软雅黑':('msyh.ttc','msyhbd.ttc'),
 'simsun':('simsun.ttc','simsun.ttc'),'宋体':('simsun.ttc','simsun.ttc'),
 'simhei':('simhei.ttf','simhei.ttf'),'黑体':('simhei.ttf','simhei.ttf'),
 'dengxian':('Deng.ttf','Dengb.ttf'),'等线':('Deng.ttf','Dengb.ttf'),
 'kaiti':('simkai.ttf','simkai.ttf'),'楷体':('simkai.ttf','simkai.ttf'),
 'noto sans cjk sc':('msyh.ttc','msyhbd.ttc'),
 'noto sans sc':('NotoSansSC-VF.ttf','NotoSansSC-VF.ttf')}
class FitError(ValueError):pass

def load(p):return json.loads(Path(p).read_text(encoding='utf-8'))
def save_json(p,x):Path(p).parent.mkdir(parents=True,exist_ok=True);Path(p).write_text(json.dumps(x,ensure_ascii=False,indent=2),encoding='utf-8')
def color(c):return RGBColor.from_string(c.lstrip('#').upper())
def inch(v):return Inches(v)
def flat(sh):
 for el in list(sh._element.findall(qn('p:style'))):sh._element.remove(el)
 return sh
def normalize(s):return re.sub(r'\s+','',s)
def walk(shapes):
 for s in shapes:
  yield s
  if s.shape_type==MSO_SHAPE_TYPE.GROUP: yield from walk(s.shapes)
def getshape(slide,id):
 for s in walk(slide.shapes):
  if s.shape_id==int(id):return s
 raise ValueError(f'shape id {id} not found')
def asset(planpath,p):
 p=Path(p)
 return p if p.is_absolute() else (Path(planpath).parent/p).resolve()
def winfont(family,bold):
 fdir=Path(os.environ.get('WINDIR','C:/Windows'))/'Fonts'
 pair=WIN_FONTS.get(family.strip().lower(),(family+'.ttf',family+'.ttf'))
 name=pair[1] if bold else pair[0]
 p=fdir/name
 if not p.exists():p=fdir/pair[0]
 if not p.exists():raise RuntimeError(f'Windows 字体未找到: {family}（{name}）')
 return str(p),0
@lru_cache(maxsize=20)
def fontmatch(family,bold=False):
 if shutil.which('fc-match'):
  out=subprocess.check_output(['fc-match','-f','%{file}\n%{index}\n%{family}',family+(':style=Bold' if bold else '')],text=True).splitlines()
  if not out or not Path(out[0]).exists():raise RuntimeError(f'font not found: {family}')
  if len(out)>2 and family.lower() not in out[2].lower():raise RuntimeError(f'字体 {family} 未安装或被替代为 {out[2]}，请设置可用字体')
  return out[0],int(out[1] or 0)
 if sys.platform=='win32' or os.environ.get('WINDIR'):return winfont(family,bold)
 raise RuntimeError('需要 fontconfig (fc-match) 测量中文字体')
@lru_cache(maxsize=200)
def fnt(family,pt,bold):
 p,i=fontmatch(family,bold);return ImageFont.truetype(p,round(pt*4),index=i)

def wrap(s,w,pt,family,bold=False):
 """Conservative 4x font measurement. Use explicit soft line breaks, preserve all text."""
 font=fnt(family,pt,bold);limit=w*72*4*.96
 if limit<=0:raise FitError('empty text width')
 # group ASCII words, allow Chinese boundaries; avoid leading punctuation and trailing opening punctuation
 out=[]
 for para in str(s).split('\n'):
  tokens=re.findall(r'[A-Za-z0-9]+(?:[.\-/][A-Za-z0-9]+)*|[ \t]+|.',para)
  line=''
  for t in tokens:
   if font.getlength(line+t)>limit and line:
    if t in '，。！？；：、）》】」』”’…' and len(line)>1:
     rest=line[-1];line=line[:-1];out.append(line);line=rest+t
    elif line[-1:] in '（《【「『“‘':
     rest=line[-1];out.append(line[:-1]);line=rest+t
    else:out.append(line);line=t
   else:line+=t
  out.append(line)
 # For short Chinese final lines, prefer a semantic punctuation break if available.
 if len(out)>1 and 0<len(out[-1])<=3 and len(out[-2])>12:
  prev=out[-2]; candidates=[i+1 for i,c in enumerate(prev) if c in '，。；：、）' and 4<=len(prev)-i-1<=12]
  if candidates:
   k=candidates[-1];out[-2:]=[prev[:k],prev[k:]+out[-1]]
 return out

def measure(text,w,pt,family,bold=False):
 lines=wrap(text,w,pt,family,bold);return lines,max(1,len(lines))*pt*1.25/72+.055

class Canvas:
 def __init__(self,prs,theme,font,body):
  self.prs=prs;self.t=theme;self.font=font;self.body=body;self.boxes=[];self.slide=None
 def start(self,p):
  self.slide=self.prs.slides.add_slide(self.prs.slide_layouts[6]);self.boxes=[];self.p=p;self.treatment=p.get('treatment','band')
  fill=self.slide.background.fill;fill.solid();fill.fore_color.rgb=color(self.t['bg'])
  if p.get('notes'): self.slide.notes_slide.notes_text_frame.text=p['notes']
  return self.slide
 def rect(self,x,y,w,h,fill=None,stroke=None,name='region'):
  sh=self.slide.shapes.add_shape(MSO_SHAPE.RECTANGLE,inch(x),inch(y),inch(w),inch(h));sh.name=name;flat(sh)
  if fill:sh.fill.solid();sh.fill.fore_color.rgb=color(fill)
  else:sh.fill.background()
  if stroke:sh.line.color.rgb=color(stroke);sh.line.width=Pt(.7)
  else:sh.line.fill.background()
  return sh
 def line(self,x,y,X,Y,c=None,pt=.8,name='rule'):
  sh=self.slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT,inch(x),inch(y),inch(X),inch(Y));sh.name=name;flat(sh);sh.line.color.rgb=color(c or self.t['line']);sh.line.width=Pt(pt);return sh
 def text(self,s,x,y,w,h=None,pt=None,bold=False,c=None,align='left',name='text'):
  pt=pt or self.body; lines,need=measure(s,w,pt,self.font,bold or (any(k in name for k in ('.body.','.claim.','.item.','.example.')) and any(x in s for x in self.p.get('emphasis',[]))))
  h=h if h is not None else need
  if need>h+.012:raise FitError(f'{self.p["id"]}/{name}: {need:.2f} in > {h:.2f} in at {pt}pt: {str(s)[:55]}')
  if x<-.001 or y<-.001 or x+w>W+.001 or y+h>H+.001:raise FitError(f'{self.p["id"]}/{name}: out of canvas')
  sh=self.slide.shapes.add_textbox(inch(x),inch(y),inch(w),inch(h));sh.name=name
  tf=sh.text_frame;tf.clear();tf.margin_left=tf.margin_right=tf.margin_top=tf.margin_bottom=0;tf.word_wrap=False;tf.auto_size=MSO_AUTO_SIZE.NONE;tf.vertical_anchor=MSO_ANCHOR.TOP
  p=tf.paragraphs[0];p.alignment={'left':PP_ALIGN.LEFT,'center':PP_ALIGN.CENTER,'right':PP_ALIGN.RIGHT}[align];p.space_before=Pt(0);p.space_after=Pt(0);p.line_spacing=Pt(pt*1.25)
  # Match exact source phrases across wrapped lines; emphasize in-place, never add duplicate text.
  flattext=''.join(lines); ranges=[]
  if any(k in name for k in ('.body.','.claim.','.item.','.example.')) or name in ('lead','takeaway'):
   for phrase in self.p.get('emphasis',[]):
    phrase=phrase.replace('\n','')
    if phrase:
     ranges.extend((m.start(),m.end()) for m in re.finditer(re.escape(phrase),flattext))
  cursor=0
  for i,l in enumerate(lines):
   if i:p.add_line_break()
   bounds=sorted({0,len(l)}|{max(0,min(len(l),v-cursor)) for a,b in ranges for v in (a,b)})
   for a,b in zip(bounds,bounds[1:]):
    if b==a:continue
    highlighted=any(lo<=cursor+a<hi for lo,hi in ranges)
    r=p.add_run();r.text=l[a:b];r.font.name=self.font;r.font.size=Pt(pt);r.font.bold=bold or highlighted;r.font.color.rgb=color(self.t['main'] if highlighted else c or self.t['ink'])
    rp=r._r.get_or_add_rPr();ea=OxmlElement('a:ea');ea.set('typeface',self.font);rp.append(ea)
   cursor+=len(l)
  self.boxes.append(dict(name=name,x=x,y=y,w=w,h=h,text=s,pt=pt));return h
 def img(self,path,x,y,w,h,name='material'):
  if not Path(path).is_file():raise ValueError(f'material missing: {path}')
  # Actual format may differ from extension (e.g. user-provided WebP named .jpg).
  with Image.open(path) as im:
   iw,ih=im.size;source=str(path)
   if im.format not in ('BMP','GIF','JPEG','PNG','TIFF','WMF'):
    source=io.BytesIO();im.convert('RGBA' if 'A' in im.getbands() else 'RGB').save(source,format='PNG');source.seek(0)
  sc=min(w/iw,h/ih);nw,nh=iw*sc,ih*sc
  sh=self.slide.shapes.add_picture(source,inch(x+(w-nw)/2),inch(y+(h-nh)/2),inch(nw),inch(nh));sh.name=name;return sh
 def header(self,p):
  y=.47
  if p.get('chapter'):
   self.text(p['chapter'],.58,y,12.15,pt=13,c=self.t['muted'],name='chapter');y+=.34
  y+=self.text(p['title'],.58,y,12.15,pt=32,bold=True,c=self.t['main'],name='slide-title')+.24
  if p.get('lead'):
   y+=self.text(p['lead'],.6,y,12.1,pt=self.body,c=self.t['ink'],name='lead')+.22
  bottom=7.10
  if p.get('source'):
   _,h=measure(p['source'],12.1,12,self.font);bottom-=h+.10
   self.text(p['source'],.6,bottom+.10,12.1,h,pt=12,c=self.t['muted'],name='source')
  if p.get('takeaway'):
   _,h=measure(p['takeaway'],11.78,self.body,self.font,True);bottom-=h+.32
   self.rect(.58,bottom,12.17,h+.18,self.t['soft'],name='takeaway-region')
   self.text(p['takeaway'],.77,bottom+.09,11.78,h,pt=self.body,bold=True,c=self.t['main'],name='takeaway');bottom-=.15
  if p.get('question'):
   _,h=measure(p['question'],11.78,self.body,self.font);bottom-=h+.24
   self.text(p['question'],.77,bottom,11.78,h,pt=self.body,c=self.t['main'],name='question');bottom-=.09
  if bottom<y+.45:raise FitError(f'{p["id"]}: header/footer leave no body')
  return .58,y,12.17,bottom-y
 def sectionparts(self,s,pt=None,heading=True):
  pt=pt or self.body; parts=[]
  if heading:parts.append(('heading',s['heading'],pt+4,True,self.t['main'],.10))
  if s.get('claim'):parts.append(('claim',s['claim'],pt,True,self.t['ink'],.10))
  if s.get('body'):parts.append(('body',s['body'],pt,False,self.t['ink'],.10))
  for item in s.get('items',[]):parts.append(('item','• '+item,pt,False,self.t['ink'],.07))
  if s.get('example'):parts.append(('example',s['example'],pt,False,self.t['muted'],.07))
  if s.get('source'):parts.append(('source',s['source'],12,False,self.t['muted'],.03))
  return parts
 def sectionheight(self,s,w,pt=None,heading=True):
  return sum(measure(a[1],w,a[2],self.font,a[3] or (a[0] in ('body','claim','item','example') and any(x in a[1] for x in self.p.get('emphasis',[]))))[1]+a[5] for a in self.sectionparts(s,pt,heading))
 def section(self,s,x,y,w,h,pt=None,heading=True,prefix='section'):
  need=self.sectionheight(s,w,pt,heading)
  if need>h+.01:raise FitError(f'{self.p["id"]}/{s["heading"]}: {need:.2f} > {h:.2f} in; change layout or split (no truncation)')
  for j,(role,t,sz,bold,c,gap) in enumerate(self.sectionparts(s,pt,heading)):
   y+=self.text(t,x,y,w,pt=sz,bold=bold,c=c,name=f'{prefix}.{role}.{j}')+gap
  return need
 def rows(self,sections,x,y,w,h,mode='narrative'):
  n=len(sections);g=.18
  labelw=2.28 if mode in ('hierarchy','sequence') else 0
  labelgap=.32 if labelw else 0
  right=w-labelw-labelgap
  needs=[]
  for s in sections:
   a=self.sectionheight(s,right,heading=not bool(labelw));b=measure(s['heading'],labelw-.20,22,self.font,True)[1]+.18 if labelw else 0
   needs.append(max(a+.04,b))
  avail=h-g*(n-1)
  if sum(needs)>avail+.01:raise FitError(f'{self.p["id"]}: rows need {sum(needs)+g*(n-1):.2f} in; available {h:.2f}; split/reflow')
  spare=avail-sum(needs);extra=min(.32,spare/n)
  for i,(s,need) in enumerate(zip(sections,needs)):
   rh=need+extra
   if mode=='hierarchy':
    if self.treatment=='band': self.rect(x,y,labelw,rh,self.t['soft'],name=f'section.{i}.region')
    elif self.treatment=='rule': self.line(x,y,x,y+rh,self.t['main'],1.1,name=f'section.{i}.rule')
    _,th=measure(s['heading'],labelw-.24,22,self.font,True)
    self.text(s['heading'],x+.12,y+(rh-th)/2,labelw-.24,th,pt=22,bold=True,c=self.t['main'],name=f'section.{i}.heading')
   elif mode=='sequence':
    # a fixed column of vertically aligned numbers, with actual ordered task label
    self.text(f'{i+1:02}',x,y+.035,.62,pt=23,bold=True,c=self.t['main'],name=f'step.{i}.number')
    self.text(s['heading'],x+.69,y+.035,labelw-.71,pt=20,bold=True,c=self.t['main'],name=f'section.{i}.heading')
   self.section(s,x+labelw+labelgap,y+.035,right,rh-.035,heading=not bool(labelw),prefix=f'section.{i}')
   y+=rh+g
   if i<n-1 and self.treatment!='open':self.line(x+(labelw+labelgap if mode=='hierarchy' else 0),y-g/2,x+w,y-g/2,name=f'divider.{i}')
 def tree(self,p,sections,x,y,w,h):
  rootw=1.63;branchw=1.85;lane=.57;gap=.24;dx=rootw+lane+branchw+gap;right=w-dx
  n=len(sections);needs=[max(self.sectionheight(s,right,heading=False),measure(s['heading'],branchw-.22,21,self.font,True)[1]+.20) for s in sections]
  g=.18;avail=h-g*(n-1)
  if sum(needs)>avail:raise FitError(f'{p["id"]}: tree exceeds available height; use fewer branches or split')
  extra=min(.32,(avail-sum(needs))/n);heights=[v+extra for v in needs];total=sum(heights)+g*(n-1)
  yy=y+(h-total)/2;centers=[];start=yy
  for rh in heights:centers.append(yy+rh/2);yy+=rh+g
  mid=(centers[0]+centers[-1])/2;root=p.get('root') or p['title'];_,th=measure(root,rootw-.22,21,self.font,True);root_h=max(.90,th+.28)
  self.rect(x,mid-root_h/2,rootw,root_h,self.t['main'],name='root');self.text(root,x+.11,mid-th/2,rootw-.22,th,pt=21,bold=True,c='FFFFFF',align='center',name='root.label')
  trunk=x+rootw+lane/2;bx=x+rootw+lane
  self.line(x+rootw,mid,trunk,mid,name='tree.root-edge');self.line(trunk,centers[0],trunk,centers[-1],name='tree.trunk')
  yy=start
  for i,(s,rh,cy) in enumerate(zip(sections,heights,centers)):
   self.line(trunk,cy,bx,cy,name=f'tree.branch.{i}');self.rect(bx,yy,branchw,rh,self.t['soft'],name=f'branch.{i}')
   _,th=measure(s['heading'],branchw-.22,21,self.font,True);self.text(s['heading'],bx+.11,cy-th/2,branchw-.22,th,pt=21,bold=True,c=self.t['main'],name=f'section.{i}.heading')
   self.section(s,x+dx,yy+.03,right,rh,heading=False,prefix=f'section.{i}');yy+=rh+g
 def cols(self,sections,x,y,w,h,timeline=False):
  n=len(sections);gap=.28;usable=w-gap*(n-1)
  if timeline:
   self.line(x+.18,y+.18,x+w-.18,y+.18,self.t['main'],1.1,'timeline');y+=.43;h-=.43
  # Choose weighted width candidates using real text heights; keep comparable columns near equal.
  eq=usable/n;lengths=[sum(len(str(a[1])) for a in self.sectionparts(s)) for s in sections];avg=max(1,sum(lengths)/n)
  candidates=[[eq]*n]
  for blend in [.22,.42,.65]:
   raw=[max(.72,min(1.45,1+blend*(v/avg-1))) for v in lengths];candidates.append([usable*v/sum(raw) for v in raw])
  # minimum meaningful text width, measure rather than truncate
  candidates=[a for a in candidates if min(a)>1.65]
  if not candidates:raise FitError('too many columns; use rows or split')
  def cost(a):return max(self.sectionheight(s,c-.22) for s,c in zip(sections,a))
  widths=min(candidates,key=cost)
  if cost(widths)>h-.10:raise FitError(f'{self.p["id"]}: columns need {cost(widths):.2f} in; available {h:.2f}; change layout or split')
  for i,(s,cw) in enumerate(zip(sections,widths)):
   if timeline:
    dot=self.slide.shapes.add_shape(MSO_SHAPE.OVAL,inch(x+cw/2-.055),inch(y-.305),inch(.11),inch(.11));dot.fill.solid();dot.fill.fore_color.rgb=color(self.t['main']);dot.line.fill.background();dot.name=f'node.{i}';flat(dot)
   if self.treatment=='band': self.rect(x,y,cw,.07,self.t['main'],name=f'accent.{i}')
   elif self.treatment=='rule': self.line(x,y,x+cw,y,self.t['main'],1.1,name=f'accent.{i}')
   self.section(s,x+.10,y+.20,cw-.22,h-.20,prefix=f'section.{i}')
   if i<n-1 and self.treatment!='open':self.line(x+cw+gap/2,y+.22,x+cw+gap/2,y+min(h-.10,cost(widths)+.22))
   x+=cw+gap
 def comparison(self,p,x,y,w,h):
  table=p['table'];headers=table['headers'];rows=table['rows'];n=len(headers)
  weights=table.get('weights',[.72]+[1]*(n-1));ws=[w*a/sum(weights) for a in weights]
  rh=[max(measure(t,c-.25,self.body,self.font,True)[1] for t,c in zip(headers,ws))+.24]
  for row in rows:rh.append(max(measure(t,c-.25,self.body,self.font,j==0)[1] for j,(t,c) in enumerate(zip(row,ws)))+.22)
  if sum(rh)>h:raise FitError(f'{p["id"]}: table needs {sum(rh):.2f} in; available {h:.2f}')
  for i,row in enumerate([headers]+rows):
   xx=x
   for j,(t,c) in enumerate(zip(row,ws)):
    fill=self.t['main'] if i==0 else self.t['soft'] if j==0 else None
    self.rect(xx,y,c,rh[i],fill,self.t['line'],f'cell.{i}.{j}.border')
    self.text(t,xx+.125,y+.105,c-.25,rh[i]-.20,pt=self.body,bold=(i==0 or j==0),c='FFFFFF' if i==0 else self.t['main'] if j==0 else self.t['ink'],name=f'cell.{i}.{j}')
    xx+=c
   y+=rh[i]
 def gallery(self,p,sections,x,y,w,h,planpath):
  # Group each title, evidence image/caption and its own full prose. Header reserves real synthesis.
  n=len(sections);gap=.30;cw=(w-gap*(n-1))/n
  if not 2<=n<=4 or cw<2.5:raise FitError(f'{p["id"]}: gallery requires 2–4 readable panels')
  headers=[measure(s['heading'],cw-.16,self.body+4,self.font,True)[1] for s in sections]
  hh=max(headers)+.16
  captions=[measure(s['material']['caption'],cw-.18,14,self.font)[1]+.09 if s.get('material') else 0 for s in sections]
  caph=max(captions)
  bodyh=max(self.sectionheight(s,cw-.16,heading=False) for s in sections)
  ih=min(2.15,h-hh-caph-bodyh-.34)
  if ih<.85:raise FitError(f'{p["id"]}: gallery with evidence and complete prose does not fit, choose two panels or split')
  for i,s in enumerate(sections):
   xx=x+i*(cw+gap)
   if self.treatment=='band':self.rect(xx,y,cw,.06,self.t['main'],name=f'gallery.{i}.accent')
   elif self.treatment=='rule':self.line(xx,y,xx+cw,y,self.t['main'],1.1,name=f'gallery.{i}.rule')
   self.text(s['heading'],xx+.08,y+.10,cw-.16,pt=self.body+4,bold=True,c=self.t['main'],name=f'section.{i}.heading')
   if s.get('material'):
    m=s['material'];self.img(asset(planpath,m['path']),xx+.08,y+hh,cw-.16,ih,name=f'gallery.{i}.material')
    self.text(m['caption'],xx+.08,y+hh+ih+.06,cw-.18,pt=14,c=self.t['muted'],name=f'gallery.{i}.caption')
   # For a text-only panel, do not reserve a meaningless image slot.
   sy=y+hh+ih+caph+.22 if s.get('material') else y+hh+.08
   self.section(s,xx+.08,sy,cw-.16,y+h-sy,heading=False,prefix=f'section.{i}')
   if i<n-1 and self.treatment!='open':self.line(xx+cw+gap/2,y+.1,xx+cw+gap/2,y+h,name=f'gallery.{i}.divider')
 def build(self,p,planpath):
  self.start(p);layout=p['layout'];sections=p.get('sections',[])
  if layout=='title':
   self.rect(.58,.73,.10,5.95,self.t['main'],name='title-accent')
   y=1.55
   if p.get('chapter'): y+=self.text(p['chapter'],.94,y,11.45,pt=19,c=self.t['muted'],name='chapter')+.28
   y+=self.text(p['title'],.94,y,11.45,pt=40,bold=True,c=self.t['main'],name='slide-title')+.32
   if p.get('lead'):y+=self.text(p['lead'],.96,y,11.2,pt=22,name='lead')+.25
   for i,s in enumerate(sections):y+=self.section(s,.96,y,11.2,6.82-y,prefix=f'section.{i}')+.15
   if p.get('source'):self.text(p['source'],.96,6.97,11.4,pt=12,c=self.t['muted'],name='source')
   return
  x,y,w,h=self.header(p)
  if layout in ('hierarchy','sequence','narrative'):self.rows(sections,x,y,w,h,layout)
  elif layout=='tree':self.tree(p,sections,x,y,w,h)
  elif layout in ('columns','timeline'):self.cols(sections,x,y,w,h,layout=='timeline')
  elif layout=='comparison':self.comparison(p,x,y,w,h)
  elif layout=='gallery':self.gallery(p,sections,x,y,w,h,planpath)
  elif layout=='evidence':
   m=p['material'];mw=w*float(m.get('fraction',.39));gap=.38;caption=m.get('caption','');ch=measure(caption,mw,14,self.font)[1]+.10 if caption else 0
   mx=x+w-mw if p.get('material_side')=='right' else x
   tx=x if p.get('material_side')=='right' else x+mw+gap
   if self.treatment=='band':self.rect(mx,y,mw,h-ch,self.t['soft'],name='material-region')
   elif self.treatment=='rule':self.line(mx,y,mx+mw,y,self.t['main'],1.1,name='material-rule')
   self.img(asset(planpath,m['path']),mx+.08,y+.08,mw-.16,h-ch-.16)
   if caption:self.text(caption,mx,y+h-ch+.06,mw,pt=14,c=self.t['muted'],name='material-caption')
   self.rows(sections,tx,y,w-mw-gap,h,'narrative')
  elif layout=='composite':
   # top knowledge branch, lower independent synthesis with optional material. Content controls height.
   if len(sections)<2:raise ValueError('composite needs at least 2 sections')
   upper=sections[:-1];lower=sections[-1];lh=self.sectionheight(lower,w-.34)+.20;uh=h-lh-.26
   self.cols(upper,x,y,w,uh)
   self.rect(x,y+uh+.26,w,lh,self.t['soft'],name='synthesis-region');self.section(lower,x+.17,y+uh+.37,w-.34,lh-.12,prefix='synthesis')
  else:raise ValueError(layout)

def validate(plan):
 jsonschema.validate(plan,load(ROOT/'engine/schema.json'))
 ids=[s['id'] for s in plan['slides']]
 if len(ids)!=len(set(ids)):raise ValueError('duplicate slide ids')
 for p in plan['slides']:
  if plan['mode']=='template':
   if 'template_page' not in p:raise ValueError('template_page required')
   continue
  l=p['layout'];ss=p.get('sections',[])
  if l!='title' and l!='comparison' and not ss:raise ValueError(f'{p["id"]}: sections required')
  if l=='gallery' and not all(sec.get('material') for sec in ss):raise ValueError('gallery requires sourced material in each panel; use evidence layout for asymmetric material/text')
  if l=='comparison':
   t=p['table'];n=len(t['headers']);
   if any(len(r)!=n for r in t['rows']):raise ValueError('table row length mismatch')
  eligible=[p.get('lead',''),p.get('takeaway','')]
  for sec in ss:
   eligible.extend([sec.get('claim',''),sec.get('body',''),sec.get('example',''),*sec.get('items',[])])
  for phrase in p.get('emphasis',[]):
   if not any(phrase in t for t in eligible):raise ValueError(f'{p["id"]}: emphasis must be an exact visible source phrase: {phrase}')
  for s in ss:
   if not any(s.get(k) for k in ['claim','body','items','example']) and not p.get('overview'):raise ValueError(f'{p["id"]}: empty knowledge section {s["heading"]}')

def scan(path):
 prs=Presentation(path);slides=[]
 for i,s in enumerate(prs.slides,1):
  shapes=[]
  for sh in walk(s.shapes):
   d={'id':sh.shape_id,'name':sh.name,'type':str(sh.shape_type),'box_in':[round(v/EMU,4) for v in [sh.left,sh.top,sh.width,sh.height]]}
   if sh.has_text_frame:d['text']=sh.text;d['runs']=[{'text':r.text,'pt':r.font.size.pt if r.font.size else None,'font':r.font.name} for p in sh.text_frame.paragraphs for r in p.runs]
   shapes.append(d)
  slides.append({'page':i,'slide_id':s.slide_id,'shapes':shapes})
 return {'file':str(path),'width':prs.slide_width/EMU,'height':prs.slide_height/EMU,'slides':slides}

def replace_text(sh,edit):
 if not sh.has_text_frame:raise ValueError(f'{sh.shape_id}: no text frame')
 tf=sh.text_frame;old=tf.paragraphs
 if 'expect' in edit and sh.text!=edit['expect']:raise ValueError(f'{sh.shape_id}: old text differs from expect')
 new=edit.get('paragraphs',edit.get('text','').split('\n'))
 # preserve paragraph properties and run styles; explicit paragraph runs supported for rich formatting
 for i,t in enumerate(new):
  if i<len(old):p=old[i]
  else:
   e=copy.deepcopy(old[-1]._p);tf._txBody.append(e);p=tf.paragraphs[-1]
  if isinstance(t,list):
   if len(t)!=len(p.runs):raise ValueError('explicit run replacement requires matching run count')
   for r,v in zip(p.runs,t):r.text=v
  else:
   runs=p.runs
   if runs:
    runs[0].text=t
    for r in runs[1:]:r.text=''
   else:p.add_run().text=t
   for fld in list(p._p.findall(qn('a:fld'))):p._p.remove(fld)
   for br in list(p._p.findall(qn('a:br'))):p._p.remove(br)
 for p in tf.paragraphs[len(new):]:tf._txBody.remove(p._p)
 for k,v in edit.get('box_in',{}).items():
  if k not in ['left','top','width','height']:raise ValueError('invalid box property')
  setattr(sh,k,inch(v))
 if 'font_pt' in edit:
  for p in tf.paragraphs:
   for r in p.runs:r.font.size=Pt(edit['font_pt'])

def select_template(plan,planpath):
 prs=Presentation(asset(planpath,plan['template']));lst=prs.slides._sldIdLst;original=list(lst);pages=[s['template_page'] for s in plan['slides']]
 if len(set(pages))!=len(pages):raise ValueError('baseline template reuse supports distinct original pages; duplicate externally or use custom cloning')
 for p in plan['slides']:
  if not 1<=p['template_page']<=len(original):raise ValueError('template page out of range')
  slide=prs.slides[p['template_page']-1]
  for e in p.get('edits',[]):replace_text(getshape(slide,e['shape_id']),e)
  if p.get('notes'):slide.notes_slide.notes_text_frame.text=p['notes']
 for i,el in enumerate(original,1):
  lst.remove(el)
  if i not in pages:prs.part.drop_rel(el.rId)
 for i in pages:lst.append(original[i-1])
 return prs

def build(planpath,out):
 plan=load(planpath);validate(plan)
 if plan['mode']=='template':prs=select_template(plan,planpath)
 else:
  prs=Presentation();prs.slide_width=inch(W);prs.slide_height=inch(H)
  theme=dict(THEMES[plan.get('theme','ink')]);theme.update(plan.get('colors',{}))
  c=Canvas(prs,theme,plan.get('font') or DEFAULT_FONT,plan.get('body_pt',18))
  for p in plan['slides']:
   c.body=p.get('body_pt',plan.get('body_pt',18));c.build(p,planpath)
 out=Path(out);out.parent.mkdir(parents=True,exist_ok=True);prs.save(out)
 # reopen before success
 assert len(Presentation(out).slides)==len(plan['slides']);print(f'Built {out} ({len(plan["slides"])} slides)')

def alltext(slide):
 return '\n'.join(s.text for s in walk(slide.shapes) if s.has_text_frame)
def expected(p):
 if 'template_page' in p:
  return [''.join(t) if isinstance(t,list) else t for e in p.get('edits',[]) for t in e.get('paragraphs',[e.get('text','')]) if t]
 out=[p.get(k,'') for k in ['chapter','title','lead','source','takeaway','question','root']]
 for s in p.get('sections',[]):
  out.extend(s.get(k,'') for k in ['heading','claim','body','example','source']);out.append(s.get('material',{}).get('caption',''));out.extend(s.get('items',[]))
 if p.get('material'):out.append(p['material'].get('caption',''))
 if p.get('table'):out+=p['table']['headers']+[a for row in p['table']['rows'] for a in row]
 return [a for a in out if a]

def render_powerpoint(path,d):
 """Windows fallback: export slides to PNG through PowerPoint COM (no LibreOffice needed)."""
 ps=('param([string]$In,[string]$OutDir)\n'
     '$ErrorActionPreference="Stop"\n'
     '$pp=New-Object -ComObject PowerPoint.Application\n'
     '$pres=$pp.Presentations.Open($In,$true,$false,$false)\n'
     '$pres.Export($OutDir,"PNG",1600,900)\n'
     '$pres.Close()\n'
     '$pp.Quit()\n')
 with tempfile.TemporaryDirectory() as td:
  sp=Path(td)/'export.ps1';sp.write_text(ps,encoding='utf-8-sig')
  raw=d/'_ppt_export'
  if raw.exists():shutil.rmtree(raw)
  raw.mkdir(parents=True)
  try:
   r=subprocess.run(['powershell','-NoProfile','-ExecutionPolicy','Bypass','-File',str(sp),'-In',str(path),'-OutDir',str(raw)],capture_output=True,text=True,timeout=240)
   if r.returncode:raise RuntimeError('PowerPoint export failed: '+r.stderr.strip()[:300])
   files=list(raw.iterdir());files.sort(key=lambda p:int(m.group()) if (m:=re.search(r'\d+',p.stem)) else 0)
   pages=[]
   for i,f in enumerate(files,1):
    dst=d/f'page-{i:02d}.png';shutil.move(str(f),str(dst));pages.append(dst)
   return pages
  finally:
   if raw.exists():shutil.rmtree(raw,ignore_errors=True)
def review(path,d,planpath=None,render=True):
 path=Path(path).resolve();d=Path(d).resolve();d.mkdir(parents=True,exist_ok=True);prs=Presentation(path);plan=load(planpath) if planpath else None;issues=[];warnings=[]
 if plan and len(prs.slides)!=len(plan['slides']):issues.append('page count mismatch')
 for i,s in enumerate(prs.slides,1):
  txt=alltext(s)
  if re.search(r'这里输入正文|这里输入小标题|这里可以添加主要内容|请输入您的标题|请输入论文题目',txt):issues.append(f'p{i}: sample text remains')
  if plan and i<=len(plan['slides']):
   for t in expected(plan['slides'][i-1]):
    # explicit wrapped lines normalized; no claim of semantic verification
    if normalize(t) not in normalize(txt):issues.append(f'p{i}: planned text not found: {t[:70]}')
  for sh in s.shapes:
   if sh.left<-EMU*.015 or sh.top<-EMU*.015 or sh.left+sh.width>prs.slide_width+EMU*.015 or sh.top+sh.height>prs.slide_height+EMU*.015:
    (warnings if plan and plan['mode']=='template' else issues).append(f'p{i}: out of bounds {sh.name}')
  if not txt.strip():warnings.append(f'p{i}: no editable text')
 if render:
  for old in d.glob('page-*.png'):old.unlink()
  office=shutil.which('libreoffice') or shutil.which('soffice')
  if office and shutil.which('pdftoppm'):
   with tempfile.TemporaryDirectory() as td:
    res=subprocess.run([office,f'-env:UserInstallation=file://{td}/lo','--headless','--convert-to','pdf','--outdir',str(d),str(path)],capture_output=True,text=True,timeout=180)
    pdf=d/(path.stem+'.pdf')
    if res.returncode or not pdf.exists():raise RuntimeError(res.stderr+' '+res.stdout)
   subprocess.run(['pdftoppm','-r','90','-png',str(pdf),str(d/'page')],check=True,timeout=180)
   pages=sorted(d.glob('page-*.png'),key=lambda p:int(p.stem.split('-')[-1]))
  elif sys.platform=='win32':
   pages=render_powerpoint(path,d)
  else:raise RuntimeError('LibreOffice/soffice or pdftoppm not available')
  if len(pages)!=len(prs.slides):issues.append('rendered page count mismatch')
  thumbw=480;thumbh=270;cols=3;rows=math.ceil(len(pages)/cols);mont=Image.new('RGB',(cols*(thumbw+16)+16,rows*(thumbh+38)+16),'#E8EAEC');draw=ImageDraw.Draw(mont)
  for i,p in enumerate(pages):
   im=Image.open(p).convert('RGB');im.thumbnail((thumbw,thumbh));x=16+i%cols*(thumbw+16);y=16+i//cols*(thumbh+38);mont.paste(im,(x,y));draw.text((x,y+thumbh+5),f'{i+1:02d}',fill='#233344')
  mont.save(d/'montage.png')
 report={'file':str(path),'sha256':hashlib.sha256(path.read_bytes()).hexdigest(),'pages':len(prs.slides),'issues':issues,'warnings':warnings,'rendered':render,'technical_status':'fail' if issues else 'pass','visual_review_required':True,'limitations':'Text coverage and top-level geometry only; visual, source and actual classroom validation are separate.'}
 save_json(d/'report.json',report);print(json.dumps(report,ensure_ascii=False,indent=2));return not issues

def patch(path,edits,out):
 prs=Presentation(path);e=load(edits)
 for a in e:
  s=next((s for s in prs.slides if s.slide_id==a.get('slide_id')),None) if 'slide_id' in a else prs.slides[a['page']-1]
  if s is None:raise ValueError('slide id not found')
  replace_text(getshape(s,a['shape_id']),a)
 prs.save(out);print('Patched',out)

def main():
 ap=argparse.ArgumentParser();sub=ap.add_subparsers(dest='cmd',required=True)
 s=sub.add_parser('catalog');s.add_argument('query',nargs='?',default='');
 s=sub.add_parser('scan');s.add_argument('pptx');s.add_argument('-o',required=True)
 s=sub.add_parser('build');s.add_argument('plan');s.add_argument('-o',required=True)
 s=sub.add_parser('review');s.add_argument('pptx');s.add_argument('-d',required=True);s.add_argument('--plan');s.add_argument('--no-render',action='store_true')
 s=sub.add_parser('patch');s.add_argument('pptx');s.add_argument('edits');s.add_argument('-o',required=True)
 a=ap.parse_args()
 try:
  if a.cmd=='catalog':
   r=load(ROOT/'resources/registry.json')['entries']; print(json.dumps([e for e in r if not a.query or a.query.lower() in json.dumps(e,ensure_ascii=False).lower()],ensure_ascii=False,indent=2))
  elif a.cmd=='scan':save_json(a.o,scan(a.pptx))
  elif a.cmd=='build':build(a.plan,a.o)
  elif a.cmd=='review':sys.exit(0 if review(a.pptx,a.d,a.plan,not a.no_render) else 2)
  elif a.cmd=='patch':patch(a.pptx,a.edits,a.o)
 except (FitError,ValueError,jsonschema.ValidationError,RuntimeError) as e:sys.exit(f'ERROR: {e}')
if __name__=='__main__':main()
