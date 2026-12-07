# -*- coding: utf-8 -*-
import openpyxl, json
from datetime import date

wb=openpyxl.load_workbook('attachments/附件02_经营原始计数台账.xlsx',data_only=True)
ws=wb['经营原始计数台账'] if '经营原始计数台账' in wb.sheetnames else wb.worksheets[0]
def num(x):
    if x is None: return 0
    if isinstance(x,(int,float)): return x
    return float(str(x).replace(',','').strip())
rows=[]
for r in ws.iter_rows(min_row=3,values_only=True):
    if r[0] and str(r[0]).startswith('M-'):
        rows.append(dict(id=r[0],name=r[1],cat=r[2],gmv=num(r[3]),ord_=int(num(r[4])),exp=int(num(r[5])),clk=int(num(r[6])),
                         new=int(num(r[7])),rep=int(num(r[8])),ret=int(num(r[9])),ont=int(num(r[10])),adsp=num(r[11]),adgmv=num(r[12]),
                         ship=r[13],sku=r[14],oos=num(r[15])))
print('merchants:',len(rows))

# 入驻日期/违规积分 from 附件01
wb1=openpyxl.load_workbook('attachments/附件01_商家主数据与分层规则.xlsx',data_only=True)
ws1=wb1['商家主数据']
info={}
for r in ws1.iter_rows(min_row=3,values_only=True):
    if r[0] and str(r[0]).startswith('M-'):
        info[r[0]]=dict(join=r[3],vio=int(num(r[4])))
base=date(2025,11,1)

def tier(m):
    j=info[m['id']]['join']
    if isinstance(j,str): j=date.fromisoformat(j)
    days=(base-j).days
    if days<90 or m['gmv']<20000: return '新店',f'入驻{days}天' + ('<90' if days<90 else '') + (f'/GMV{m["gmv"]:.0f}<20000' if m['gmv']<20000 else '')
    if m['gmv']>=200000: return '头部','GMV>=200000'
    return '成长','20k<=GMV<200k'

GRP_MAP=[('纸尿裤','耗材复购'),('湿巾','耗材复购'),('日用品','耗材复购'),('洗护','耗材复购'),('家居清洁','耗材复购'),
         ('奶粉','高客单储备'),('辅食','高客单储备'),
         ('喂养','喂养'),('辅食喂养','喂养'),
         ('家居','家居寝具'),('床品','家居寝具'),
         ('玩具','玩具早教'),('早教玩具','玩具早教'),
         ('孕产','孕产服饰'),('服饰','孕产服饰'),('寝具','孕产服饰'),
         ('健康监测','健康监测'),('综合','综合')]
def grp(cat):
    for k,v in GRP_MAP:
        if k in cat: return v
    return '综合'

BENCH={'耗材复购':dict(cvr=4.2,aov=24,rep=0.36),'高客单储备':dict(cvr=3.0,aov=88,rep=0.16),
       '喂养':dict(cvr=3.6,aov=32,rep=0.26),'家居寝具':dict(cvr=3.4,aov=52,rep=0.18),
       '玩具早教':dict(cvr=3.2,aov=30,rep=0.14),'孕产服饰':dict(cvr=3.0,aov=48,rep=0.15),
       '健康监测':dict(cvr=3.8,aov=36,rep=0.12),'综合':dict(cvr=3.3,aov=42,rep=0.20)}

def health(cvr,aov,rep,g):
    b=BENCH[g]
    def lvl(val,bench,coef):
        if val>=bench: return '达标'
        if val>=bench*coef: return '关注'
        return '预警'
    # CVR coef 0.8, AOV 0.85, 复购 0.8
    ls=[lvl(cvr,b['cvr'],0.8),lvl(aov,b['aov'],0.85),lvl(rep*100,b['rep']*100,0.8)]
    order={'预警':2,'关注':1,'达标':0}
    worst=max(ls,key=lambda x:order[x])
    return worst,ls

out=[]
for m in rows:
    gmv,od,ex,ck=m['gmv'],m['ord_'],m['exp'],m['clk']
    aov=gmv/od; dgmv=gmv/30; ctr=ck/ex*100; cvr=od/ck*100
    newp=m['new']/od*100; rep=m['rep']/od*100; ret=m['ret']/od*100; ont=m['ont']/od*100
    roas=m['adgmv']/m['adsp'] if m['adsp']>0 else None
    adrate=m['adsp']/gmv*100; adsh=m['adgmv']/gmv*100
    t,why=tier(m); g=grp(m['cat'])
    hm,hl=health(cvr,aov,rep/100,g)
    # V-01
    v01=[]
    if not(0.5<=ctr<=15): v01.append(f'CTR={ctr:.2f}%超[0.5,15]')
    if not(0.5<=cvr<=30): v01.append(f'CVR={cvr:.2f}%超[0.5,30]')
    if aov<=0: v01.append('AOV<=0')
    # V-02: 新客+复购 vs 订单
    v02=''
    if m['new']+m['rep']>od: v02=f'新客+复购={m["new"]+m["rep"]}>订单{od}'
    out.append(dict(m=m,t=t,why=why,g=g,aov=aov,dgmv=dgmv,ctr=ctr,cvr=cvr,newp=newp,rep=rep,ret=ret,ont=ont,
                    roas=roas,adrate=adrate,adsh=adsh,hm=hm,hl=hl,v01=v01,v02=v02))

for o in sorted(out,key=lambda x:-x['m']['gmv']):
    m=o['m']
    print(f"{m['id']} {m['name'][:12]:<14} {o['t']:<3} {o['g']:<6} AOV={o['aov']:7.1f} 日GMV={o['dgmv']:9.0f} CTR={o['ctr']:5.2f}% CVR={o['cvr']:5.2f}% 新={o['newp']:5.1f}% 复={o['rep']:5.1f}% 退={o['ret']:5.1f}% 准={o['ont']:5.1f}% ROAS={o['roas'] if o['roas'] else '-':>6} 广费={o['adrate']:5.1f}% 归因={o['adsh']:5.1f}% 健康={o['hm']}({','.join(o['hl'])}) V01={'Y' if o['v01'] else 'N'}{o['v01']} V02={o['v02'] or 'N'}")

import collections
print('\n层级:',collections.Counter(o['t'] for o in out))
print('基准组:',collections.Counter(o['g'] for o in out))
print('健康:',collections.Counter(o['hm'] for o in out))
json.dump([{**{k:v for k,v in o.items() if k!='m'},'id':o['m']['id'],'name':o['m']['name'],'cat':o['m']['cat'],'gmv':o['m']['gmv'],'ord':o['m']['ord_'],'exp':o['m']['exp'],'clk':o['m']['clk'],'new':o['m']['new'],'rep':o['m']['rep'],'ret':o['m']['ret'],'ont':o['m']['ont'],'adsp':o['m']['adsp'],'adgmv':o['m']['adgmv']} for o in out],open('tmp_calc.json','w'),ensure_ascii=False,default=str)
