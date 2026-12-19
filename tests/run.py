#!/usr/bin/env python3
"""Rebuild demo fixtures, check structural regression and optionally render."""
import argparse, copy, json, subprocess, sys, hashlib
from pathlib import Path
from pptx import Presentation
ROOT=Path(__file__).resolve().parents[1];ENGINE=ROOT/'engine/main.py'
def run(*args,ok=True):
 r=subprocess.run([sys.executable,str(ENGINE),*map(str,args)],text=True,capture_output=True)
 if (r.returncode==0)!=ok:raise AssertionError(f'{args}: {r.stdout}\n{r.stderr}')
 return r.stdout+r.stderr

def load(p):return json.loads(Path(p).read_text(encoding='utf8'))
def main():
 ap=argparse.ArgumentParser();ap.add_argument('--out',default='/tmp/skill-regression');ap.add_argument('--render',action='store_true');a=ap.parse_args();out=Path(a.out).resolve();out.mkdir(parents=True,exist_ok=True)
 results=[]
 for name in ['academic','teaching','template']:
  plan=ROOT/f'tests/fixtures/{name}.json';ppt=out/f'{name}.pptx';run('build',plan,'-o',ppt);run('review',ppt,'-d',out/name,'--plan',plan,*([] if a.render else ['--no-render']));results.append({'case':name,'pass':True,'rendered':a.render})
 # template source unchanged except explicit text objects; verify object IDs, geometry and nonedited shape XML
 p=load(ROOT/'tests/fixtures/template.json');orig=Presentation(ROOT/'resources/templates/demo-template.pptx');res=Presentation(out/'template.pptx')
 for sp,dest in zip(p['slides'],res.slides):
  src=orig.slides[sp['template_page']-1];changed={e['shape_id'] for e in sp['edits']};assert [s.shape_id for s in src.shapes]==[s.shape_id for s in dest.shapes]
  for x,y in zip(src.shapes,dest.shapes):
   assert (x.left,x.top,x.width,x.height)==(y.left,y.top,y.width,y.height)
   if x.shape_id not in changed:assert x._element.xml==y._element.xml, f'nonedited object changed {x.shape_id}'
 results.append({'case':'template-object-retention','pass':True})
 # local patch must leave other slides unchanged
 prs=Presentation(out/'academic.pptx');shape=next(s for s in prs.slides[0].shapes if s.name=='slide-title');edits=out/'patch.json';edits.write_text(json.dumps([{'page':1,'shape_id':shape.shape_id,'expect':shape.text,'text':'主要研究内容（测试）'}],ensure_ascii=False),encoding='utf-8');run('patch',out/'academic.pptx',edits,'-o',out/'patch.pptx');new=Presentation(out/'patch.pptx');assert all(a._element.xml==b._element.xml for a,b in zip(list(prs.slides)[1:],list(new.slides)[1:]));results.append({'case':'local-patch-retains-other-slides','pass':True})
 # overflow deliberately fails; no silently cut text
 q=load(ROOT/'tests/fixtures/academic.json');q['slides']=[q['slides'][0]];q['slides'][0]['sections'][0]['body']*=25;bad=out/'overflow.json';bad.write_text(json.dumps(q,ensure_ascii=False),encoding='utf-8');msg=run('build',bad,'-o',out/'overflow.pptx',ok=False);assert 'need' in msg or 'exceed' in msg;results.append({'case':'overflow-rejected','pass':True})
 # ensure indexed resources actually exist
 for e in load(ROOT/'resources/registry.json')['entries']:
  for v in e['paths']:assert (ROOT/'resources'/v).exists(),v
 results.append({'case':'registry-assets','pass':True});(out/'results.json').write_text(json.dumps(results,ensure_ascii=False,indent=2),encoding='utf-8');print(json.dumps(results,ensure_ascii=False,indent=2))
if __name__=='__main__':main()
