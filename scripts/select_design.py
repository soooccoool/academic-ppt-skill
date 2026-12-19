#!/usr/bin/env python3
"""Return inspectable recommendations, never fabricate facts or force a layout."""
import argparse,json
from pathlib import Path
CAT=Path(__file__).resolve().parents[1]/'resources/design-catalog.json'
def select(scene,relation,density,expression=None):
    c=json.loads(CAT.read_text(encoding='utf-8'))
    r=next((r for r in c['relations'] if relation.casefold()==r['id'] or relation in r['aliases']),None)
    if not r:
        return {'matched':False,'relation':relation,'guidance':'未匹配；改用真实主关系再检索一次，仍未匹配则按 design/decision.md 人工拟定，注明理由。','available':[r['id'] for r in c['relations']]}
    s=c['scenes'][scene];d=c['density'][density]
    return {'matched':True,'scene':scene,'relation':r['id'],'density':density,'suggested_theme':s['theme'],'alternative_themes':s['alternatives'],'scene_priority':s['priority'],'layout_candidates':r['layouts'],'treatments':[t for t in d['treatments'] if t in r['treatments']],'material':r['material'],'reference':('resources/references/'+r['case']) if r['case'] else None,'case_id':r.get('case_id'),'avoid':r['avoid'],'density_guidance':d['guidance'],'expression':c['expressions'].get(expression) if expression else None,'decision':'结合真实正文和材料决定；锁定全局主题，不连续换色；试排、核验来源及实际渲染。'}
if __name__=='__main__':
    p=argparse.ArgumentParser();p.add_argument('--scene',choices=['academic','teaching','cultural','report'],required=True);p.add_argument('--relation',required=True);p.add_argument('--density',choices=['high','medium','low'],required=True);p.add_argument('--expression',choices=['modern','oriental','handdrawn','documentary']);a=p.parse_args()
    print(json.dumps(select(a.scene,a.relation,a.density,a.expression),ensure_ascii=False,indent=2))
