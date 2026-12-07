# -*- coding: utf-8 -*-
import json,math
from openpyxl import load_workbook
cats=json.load(open('tmp/work_cats.json'))['cats']; res=json.load(open('tmp/work_cats.json'))['res']
wb=load_workbook('attachments/附件03_商家申请池.xlsx'); ws=wb.active
apps=[]
for r in ws.iter_rows(min_row=5,values_only=True):
    if not r[0]: continue
    apps.append({'id':r[0],'name':r[1],'cat':r[2],'status':r[3],'mgmv':r[5],'comp':r[6]})
QUAL={'已通过待激活','合同待签','保证金待缴'}
bycat={}
for a in apps: bycat.setdefault(a['cat'],[]).append(a)
tot_sel=0;tot_cov_contrib=0
for c in sorted(cats):
    d=cats[c]; rr=res[c]
    qual=[a for a in bycat.get(c,[]) if a['status'] in QUAL and a['comp']>=80]
    qual.sort(key=lambda a:-a['mgmv'])
    need=rr['need']
    sel=qual[:need] if need>0 else []
    contrib=sum(a['mgmv']*3*0.6 for a in sel)
    gap=rr['gap']
    if gap<=0:
        cov='—'; uncov='—'; ext='—'
    else:
        rate=contrib/gap*100
        uncov=gap-contrib
        ext=math.ceil(uncov/rr['contrib_base']) if uncov>0 else 0
        cov=f"{rate:.1f}"
        uncov=f"{uncov:,.0f}"
        ext=ext
    tot_sel+=len(sel)
    print(f"{c} need={need} qual={len(qual)} sel={len(sel)} contrib={contrib:,.0f} gap={gap:,.0f} cov={cov}% uncov={uncov} ext={ext}")
    for a in sel: print('   SEL',a['id'],a['name'],a['mgmv'],a['status'],a['comp'])
print('total selected',tot_sel)
