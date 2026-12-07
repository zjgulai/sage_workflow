# -*- coding: utf-8 -*-
import json,math
from openpyxl import load_workbook
wb=load_workbook('attachments/附件01_类目供给现状.xlsx'); ws=wb.active
cats={}
for r in ws.iter_rows(min_row=5,values_only=True):
    if not r[0]: continue
    cats[r[0]]={'name':r[1],'level':r[2],'merchants':r[3],'skus':r[4],'gmv30':r[5],'mom':r[6],'coef':float(r[7]),'target':r[8],'base':r[9]}
apps=[]
wb=load_workbook('attachments/附件03_商家申请池.xlsx'); ws=wb.active
for r in ws.iter_rows(min_row=5,values_only=True):
    if not r[0]: continue
    apps.append({'id':r[0],'name':r[1],'cat':r[2],'status':r[3],'date':r[4],'mgmv':r[5],'comp':r[6],'exp':r[7],'brands':r[8]})
# RC-01~03
print(f"{'cat':7}{'name':8}{'lv':3}{'pred':>12}{'gap':>12}{'rate%':>8}{'pri':>5}{'need':>5}")
res={}
tot_need=0
for c,d in cats.items():
    pred=d['gmv30']*3*d['coef']
    gap=d['target']-pred
    rate=gap/d['target']*100
    if rate<0: pri='无需招商'
    elif d['level']=='S' and rate>=20 or rate>=50: pri='P0'
    elif rate>=30: pri='P1'
    elif rate>=15: pri='P2'
    elif rate>=0: pri='P3'
    contrib_base=d['base']*3*0.6
    need=math.ceil(gap/contrib_base) if gap>0 else 0
    tot_need+=need
    res[c]={'pred':pred,'gap':gap,'rate':rate,'pri':pri,'need':need,'contrib_base':contrib_base}
    print(f"{c:7}{d['name']:8}{d['level']:3}{pred:>12,.0f}{gap:>12,.0f}{rate:>8.1f}{pri:>5}{need:>5}")
print('total need',tot_need)
json.dump({'cats':{k:{kk:(vv if not isinstance(vv,float) else vv) for kk,vv in v.items()} for k,v in cats.items()},'res':res},open('tmp/work_cats.json','w'),ensure_ascii=False,indent=1,default=str)
