#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Scratch v2: spread-out centers, systematic ring placement."""
import math

CENTERS = {
    'SH-01': ('武林广场商圈', -4.0, 0.0),
    'SH-02': ('湖滨银泰商圈',  3.0, 4.0),
    'SH-03': ('滨江宝龙商圈',  9.0,-3.0),
    'SH-04': ('钱江新城商圈', 11.0, 5.0),
    'SH-05': ('西溪湿地商圈', -8.0, 6.0),
    'SH-06': ('拱墅运河商圈', -6.0,-6.0),
}
CEN = {k:(v[1],v[2]) for k,v in CENTERS.items()}

def d(a,b): return math.hypot(a[0]-b[0], a[1]-b[1])
def ring(x):
    if x<=3.0: return 'L1'
    if x<=5.0: return 'L2'
    if x<=8.0: return 'L3'
    return 'L0'

# per 商圈: list of (suffix, bearing_deg, dist_km) -> centroid = center + dist*(cos,sin)
# bearing: 0=E,90=N,180=W,270=S
import math as m
PLAN = {
 'SH-01': [('A',  20, 1.6), ('B', 160, 3.8), ('C', 250, 4.6), ('D', 330, 6.2)],
 'SH-02': [('A',  60, 1.8), ('B', 200, 3.6), ('C', 300, 4.4), ('D', 120, 6.8)],
 'SH-03': [('A', 300, 1.7), ('B',  30, 3.7), ('C', 140, 4.8), ('D', 250, 6.5)],
 'SH-04': [('A', 240, 1.9), ('B',  10, 3.9), ('C', 110, 5.2), ('D', 190, 8.6)],
 'SH-05': [('A', 330, 1.8), ('B',  70, 3.9), ('C', 170, 6.4), ('D', 260, 8.9)],
 'SH-06': [('A',  10, 1.7), ('B', 110, 4.1), ('C', 210, 6.6), ('D', 300, 9.2)],
}
CATS = ['纸尿裤湿巾','喂养辅食','洗护清洁','寝居家居','孕产用品','玩具服饰']
GRIDS=[]
gi=0
for sh, lst in PLAN.items():
    cx,cy = CEN[sh]
    for suf,brg,dist in lst:
        gi+=1
        x = cx + dist*m.cos(m.radians(brg)); y = cy + dist*m.sin(m.radians(brg))
        ds = {c: d((x,y),CEN[c]) for c in CEN}
        home = min(ds,key=ds.get); dd=ds[home]
        GRIDS.append((f'G{gi:02d}', sh, x, y, home, dd, ring(dd), CATS[(gi*7)%6]))
        print(f'G{gi:02d} plan={sh}-{suf} xy=({x:6.2f},{y:6.2f}) home={home} d={dd:5.2f} ring={ring(dd)} cat={CATS[(gi*7)%6]}')
print()
from collections import Counter
print(Counter(g[6] for g in GRIDS))
