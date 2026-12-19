#!/usr/bin/env python3
"""Exercise decision rules, exact focus, alternate treatment and photo placement."""
import argparse,copy,json,subprocess,sys
from pathlib import Path
from pptx import Presentation
from pptx.enum.shapes import MSO_SHAPE_TYPE
ROOT=Path(__file__).resolve().parents[1];sys.path.insert(0,str(ROOT/'scripts'))
from select_design import select
def run(*a,ok=True):
 r=subprocess.run([sys.executable,str(ROOT/'engine/main.py'),*map(str,a)],capture_output=True,text=True,encoding='utf-8')
 assert (r.returncode==0)==ok,r.stdout+r.stderr
 return r.stdout+r.stderr
def main():
 ap=argparse.ArgumentParser();ap.add_argument('--out',required=True);ap.add_argument('--render',action='store_true');a=ap.parse_args();out=Path(a.out);out.mkdir(parents=True,exist_ok=True)
 for scene,relation,density in [('academic','argument','high'),('teaching','classification','high'),('cultural','evidence','medium'),('report','comparison','medium')]:
  q=select(scene,relation,density,'handdrawn');assert q['matched'] and q['layout_candidates'] and q['treatments'];assert (ROOT/q['reference']).is_file()
 assert select('academic','nonsense','high')['matched']==False
 # Synthetic fixtures are deliberately fictional and labeled.
 j=json.loads((ROOT/'tests/fixtures/academic.json').read_text(encoding='utf-8'));p=copy.deepcopy(j['slides'][0]);p['emphasis']=['布局示意图与模拟观察记录'];p['treatment']='open';p['density']='high'
 j['theme']='oriental';b=copy.deepcopy(p);b['id']='a1-rule';b['treatment']='rule'
 t=json.loads((ROOT/'tests/fixtures/teaching.json').read_text(encoding='utf-8'));ev=next(x for x in t['slides'] if x['layout']=='evidence');ev['material']['path']=str(ROOT/'resources/illustrations/plan-a.png');ev['material_side']='right';ev['treatment']='open'
 g=copy.deepcopy(j['slides'][-1]);g['id']='material-groups'
 for sec in g['sections']:sec['material']['path']=str((ROOT/'tests/fixtures'/sec['material']['path']).resolve())
 j['slides']=[p,b,ev,g];plan=out/'plan.json';plan.write_text(json.dumps(j,ensure_ascii=False),encoding='utf-8')
 ppt=out/'variants.pptx';run('build',plan,'-o',ppt);run('review',ppt,'-d',out/'review','--plan',plan,*([] if a.render else ['--no-render']))
 prs=Presentation(ppt);sa,sb,sc,sg=prs.slides
 assert not any('.region' in s.name for s in sa.shapes);assert any('.rule' in s.name for s in sb.shapes)
 for slide in (sa,sb):
  found=False
  for sh in slide.shapes:
   if not sh.has_text_frame:continue
   for par in sh.text_frame.paragraphs:
    for r in par.runs:
     if r.text=='布局示意图与模拟观察记录':
      assert r.font.bold and r.font.color.rgb is not None;found=True
  assert found,'focus not found'
 img=next(sh for sh in sc.shapes if sh.shape_type==MSO_SHAPE_TYPE.PICTURE);assert img.left>prs.slide_width/2
 assert any(sh.name=='gallery.0.material' for sh in sg.shapes);assert any(sh.name=='gallery.0.caption' for sh in sg.shapes);assert any(sh.name=='gallery.1.material' for sh in sg.shapes)
 p['emphasis']=['不存在的虚构重点'];plan.write_text(json.dumps(j,ensure_ascii=False),encoding='utf-8');assert 'exact visible source phrase' in run('build',plan,'-o',out/'bad.pptx',ok=False)
 p['emphasis']=['布局示意图与模拟观察记录'];plan.write_text(json.dumps(j,ensure_ascii=False),encoding='utf-8')
 print('PASS: recommendation, unmatched fallback, theme, open/rule, exact emphasis, right evidence, multi-evidence gallery, text coverage, rejection of ungrounded emphasis; rendered='+str(a.render))
if __name__=='__main__':main()
