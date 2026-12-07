#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Scratch v3: full model check — merchants, candidates, greedy assignment."""
import math
from collections import defaultdict

CEN = {
    'SH-01': (-4.0, 0.0), 'SH-02': (3.0, 4.0), 'SH-03': (9.0, -3.0),
    'SH-04': (11.0, 5.0), 'SH-05': (-8.0, 6.0), 'SH-06': (-6.0, -6.0),
}
CEN_NAME = {'SH-01':'武林广场商圈','SH-02':'湖滨银泰商圈','SH-03':'滨江宝龙商圈',
            'SH-04':'钱江新城商圈','SH-05':'西溪湿地商圈','SH-06':'拱墅运河商圈'}

def dist(a,b): return math.hypot(a[0]-b[0], a[1]-b[1])
def ring_idx(dd):
    if dd<=3.0: return 1
    if dd<=5.0: return 2
    if dd<=8.0: return 3
    return 0
RING = {1:'L1',2:'L2',3:'L3',0:'L0'}

# (gid, name, x, y, top1, daily, peak, peak_hour)
GRIDS = [
 ('G01','武林核心区',      -2.50,  0.55,'喂养辅食',   200,24,19),
 ('G02','城西北片区',      -7.57,  1.30,'洗护清洁',   170,20,19),
 ('G03','笕桥南片区',      -7.29, -1.20,'寝居家居',   130,15,18),
 ('G04','城站南片区',       1.37, -3.10,'孕产用品',    90,10,19),
 ('G05','湖滨核心区',       3.90,  5.56,'玩具服饰',   240,29,19),
 ('G06','中山南路片区',    -0.38,  2.77,'纸尿裤湿巾', 190,23,20),
 ('G07','黄龙洞片区',       5.20,  0.19,'喂养辅食',   120,14,18),
 ('G08','北高峰片区',      -0.40,  9.89,'洗护清洁',   140,17,19),
 ('G09','滨江核心区',       9.85, -4.47,'寝居家居',   250,31,19),
 ('G10','江南宝龙片区',    12.20, -1.15,'孕产用品',   160,19,20),
 ('G11','西兴片区',        11.10, -0.36,'玩具服饰',   130,16,19),
 ('G12','浦沿片区',         6.78, -9.11,'纸尿裤湿巾', 200,25,19),
 ('G13','钱江核心区',      10.05,  3.35,'喂养辅食',   270,33,19),
 ('G14','下沙大学城片区',  14.84,  5.68,'洗护清洁',   210,26,18),
 ('G15','海月江景片区',     9.22,  9.89,'寝居家居',   110,13,19),
 ('G16','未来科技城远郊片区',19.00,  9.00,'玩具服饰',  60, 7,18),
 ('G17','西溪核心区',      -6.44,  5.10,'玩具服饰',   220,27,19),
 ('G18','文新片区',        -6.67,  9.66,'纸尿裤湿巾', 160,20,20),
 ('G19','留下片区',       -14.30,  7.11,'喂养辅食',   130,16,19),
 ('G20','转塘片区',        -9.47,  2.00,'洗护清洁',   100,12,18),
 ('G21','运河广场核心区',  -4.33, -5.70,'寝居家居',   230,28,19),
 ('G22','大关片区',        -1.96, -4.53,'喂养辅食',   150,18,19),
 ('G23','拱宸桥片区',     -11.72, -9.30,'玩具服饰',   120,14,19),
 ('G24','丁桥远郊片区',    -1.40,-13.97,'纸尿裤湿巾',  80, 9,18),
]
ALLCATS = ['纸尿裤湿巾','喂养辅食','洗护清洁','寝居家居','孕产用品','玩具服饰']
# (mid,name,type,x,y,tier,cats,level,score,daily_cap,peak_cap)
M = [
 ('M01','武林前置仓','前置仓',-4.5,-0.5,3,['纸尿裤湿巾','喂养辅食','洗护清洁','寝居家居','玩具服饰'],'头部',96,920,76),
 ('M02','武林母婴集合店','集合店',-2.5, 1.5,2,['纸尿裤湿巾','喂养辅食','洗护清洁','寝居家居'],'成长',91,640,50),
 ('M03','城西便利店','便利店',-5.5, 1.8,1,['纸尿裤湿巾','喂养辅食'],'新店',82,380,30),
 ('M04','湖滨前置仓','前置仓', 3.5, 4.5,3,['纸尿裤湿巾','喂养辅食','洗护清洁','寝居家居','孕产用品'],'头部',95,900,74),
 ('M05','湖滨母婴店','集合店', 1.5, 5.5,2,['纸尿裤湿巾','喂养辅食','玩具服饰'],'成长',88,560,46),
 ('M06','黄龙洞店','便利店', 4.5, 2.5,1,['喂养辅食','洗护清洁'],'新店',80,340,28),
 ('M07','滨江前置仓','前置仓', 9.5,-3.5,3,['纸尿裤湿巾','喂养辅食','洗护清洁','孕产用品','玩具服饰'],'头部',94,880,72),
 ('M08','江南宝龙店','集合店', 7.5,-1.5,2,['纸尿裤湿巾','喂养辅食','孕产用品','寝居家居'],'成长',89,600,48),
 ('M09','西兴店','便利店',10.5,-4.5,1,['洗护清洁','玩具服饰'],'新店',79,330,27),
 ('M10','钱江前置仓','前置仓',11.5, 5.5,3,['纸尿裤湿巾','喂养辅食','洗护清洁','寝居家居','玩具服饰'],'头部',95,940,78),
 ('M11','新天地母婴店','集合店', 9.5, 6.5,2,['喂养辅食','洗护清洁','纸尿裤湿巾'],'成长',87,580,47),
 ('M12','西溪前置仓','前置仓',-8.5, 6.5,3,['纸尿裤湿巾','喂养辅食','洗护清洁','玩具服饰','孕产用品'],'头部',93,860,70),
 ('M13','湿地母婴店','集合店',-6.5, 7.5,2,['纸尿裤湿巾','喂养辅食','玩具服饰'],'成长',86,540,44),
 ('M14','文新店','便利店',-9.5, 4.5,1,['纸尿裤湿巾','洗护清洁'],'新店',78,320,26),
 ('M15','运河前置仓','前置仓',-6.5,-6.5,3,['纸尿裤湿巾','喂养辅食','洗护清洁','寝居家居','玩具服饰'],'头部',92,840,68),
 ('M16','大关母婴店','集合店',-4.5,-7.5,2,['喂养辅食','寝居家居','纸尿裤湿巾'],'成长',85,520,43),
 ('M17','拱宸桥店','便利店',-7.5,-4.5,1,['洗护清洁','玩具服饰'],'新店',77,310,25),
 ('M18','未来科技城仓','区域仓',13.5, 7.0,2,['纸尿裤湿巾','喂养辅食','洗护清洁','寝居家居'],'成长',90,700,55),
 ('M19','武林湖滨界店','集合店', 0.5, 2.0,2,['纸尿裤湿巾','喂养辅食','玩具服饰'],'成长',84,500,42),
 ('M20','城南界店','集合店', 0.0,-5.0,2,['寝居家居','喂养辅食','洗护清洁'],'成长',83,480,40),
]
MID = {m[0]:m for m in M}

# grid enrichment
gdata={}
for gid,name,x,y,cat,daily,peak,ph in GRIDS:
    ds={c:dist((x,y),CEN[c]) for c in CEN}
    home=min(ds,key=ds.get); dd=ds[home]
    gdata[gid]=dict(name=name,x=x,y=y,cat=cat,daily=daily,peak=peak,ph=ph,
                    home=home,dd=round(dd,2),ring=ring_idx(dd))

# candidate check
def serves(m,g):
    """merchant m (tuple idx into M) serves grid g?"""
    mid,name,typ,x,y,tier,cats,lv,score,dcap,pcap = m
    g=gdata[grid_id]
    return (dist((x,y),CEN[g['home']])<=8.0 and g['ring']<=tier and g['cat'] in cats)

# assignment
order = sorted(GRIDS, key=lambda r:(-r[6], r[0]))
load = defaultdict(float)   # mid -> peak load
assign={}; nobak=[]; recruit=[]; overlapped=0
for gid,name,x,y,cat,daily,peak,ph in order:
    g=gdata[gid]
    if g['ring']==0:
        continue
    cands=[]
    for m in M:
        mid,mname,typ,mx,my,tier,cats,lv,score,dcap,pcap=m
        if dist((mx,my),CEN[g['home']])<=8.0 and g['ring']<=tier and cat in cats:
            cands.append((dist((mx,my),(x,y)), {'头部':0,'成长':1,'新店':2}.get(lv,3), -score, mid, m))
    cands.sort()
    if len(cands)>1: overlapped+=1
    chosen=None
    for _,_,_,mid,m in cands:
        cap=m[10]*0.9
        if load[mid]+0.7*peak <= cap+1e-9:
            chosen=(mid,m); break
    if not chosen:
        recruit.append(gid); continue
    pmid,pm=chosen
    assign[gid]=(pmid,None)
    load[pmid]+=0.7*peak
    # backup: after primary in sorted order, first with room for 0.3*peak
    pi=[i for i,c in enumerate(cands) if c[3]==pmid][0]
    for c in cands[pi+1:]:
        bmid,bm=c[3],c[4]
        if load[bmid]+0.3*peak <= bm[10]*0.9+1e-9:
            assign[gid]=(pmid,bmid); load[bmid]+=0.3*peak; break
    else:
        nobak.append(gid)

print('=== assignment ===')
for gid in sorted(assign):
    p,b=assign[gid]; g=gdata[gid]
    print(f"{gid} {g['name']:12s} {g['home']} {RING[g['ring']]} peak={g['peak']:2d} -> {p}({'—' if b is None else b})")
print('recruit:',recruit,' nobak:',nobak,' overlapped_grids:',overlapped)
print()
print('=== merchant loads ===')
for m in M:
    mid=m[0]; pcap=m[10]*0.9
    ld=load[mid]
    if ld>0 or any(a[0]==mid or a[1]==mid for a in assign.values()):
        print(f'{mid} {m[1]:12s} load={ld:6.1f} cap={pcap:5.1f} util={ld/pcap*100:5.1f}%')
unused=[m[0] for m in M if load[m[0]]==0]
print('zero-load:',unused)
