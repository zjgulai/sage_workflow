# -*- coding: utf-8 -*-
# 独立复算（不依赖Excel），全部逻辑严格按 HEALTH-001~006
attrs = [
    # id, name, target, weight_attr, safe
    ('A1','安全可信',92,1.3),
    ('A2','专业科学',85,1.0),
    ('A3','高性价比',80,1.0),
    ('A4','温暖有温度',88,1.0),
    ('A5','中国智造品质',76,1.3),
]
segs = [('S1','新生儿父母',1.2,486,46.2),('S2','婴幼儿父母',1.0,512,41.5),('S3','孕产期/送礼',0.8,202,38.4)]
# 棉朵得分 [attr][seg] 顺序 S1,S2,S3
mian = {
 'A1':[78,82,80],
 'A2':[58,62,60],
 'A3':[74,78,70],
 'A4':[90,88,86],
 'A5':[70,68,72],
}
compA = {'A1':[90,91,89],'A2':[84,86,83],'A3':[52,55,50],'A4':[62,65,60],'A5':[58,60,57]}
compB = {'A1':[72,75,70],'A2':[55,58,54],'A3':[85,88,82],'A4':[84,86,83],'A5':[64,66,63]}
wa = {a[0]:a[3] for a in attrs}; tgt={a[0]:a[2] for a in attrs}
ws = {s[0]:s[2] for s in segs}
SUM_WS = sum(s[2] for s in segs); SUM_WA = sum(a[3] for a in attrs); DEN = SUM_WS*SUM_WA
print('权重校验 Σ人群=%.1f Σ属性=%.1f 分母=%.1f'%(SUM_WS,SUM_WA,DEN))

def rating(x):
    if x>=85: return '健康'
    if x>=75: return '良好'
    if x>=65: return '关注'
    return '风险'

print('\n=== ① 棉朵15格 健康分/评级 (HEALTH-001/002) ===')
stat={'健康':0,'良好':0,'关注':0,'风险':0}; risks=[]
for aid,name,t,w in attrs:
    for j,(sid,sname,sw,n,aided) in enumerate(segs):
        sc=mian[aid][j]; r=rating(sc); stat[r]+=1
        if r=='风险': risks.append((aid,name,sid,sname,sc))
        print(f'{aid} {name} × {sid} {sname}: 得分{sc} 评级[{r}] 目标{tgt[aid]} 差距{tgt[aid]-sc:+d} 属性权重{w} 人群权重{sw}')
print('评级统计:',stat,'合计',sum(stat.values()))
print('风险格:',[(a,n,s,sc) for a,n,s,sn,sc in risks])

def overall(data):
    return sum(data[aid][j]*ws[sid]*wa[aid] for aid,_,_,_ in attrs for j,(sid,_,_,_,_) in enumerate(segs))/DEN
def attr_index(data,aid):  # 人群权重加权, 分母Σ人群=3.0
    return sum(data[aid][j]*ws[sid] for j,(sid,_,_,_,_) in enumerate(segs))/SUM_WS
def seg_index(data,sid):   # 属性权重加权, 分母Σ属性=5.6
    j=[s[0] for s in segs].index(sid)
    return sum(data[aid][j]*wa[aid] for aid,_,_,_ in attrs)/SUM_WA

print('\n=== ② HEALTH-003 综合健康指数（保留1位小数）===')
for brand,data in [('棉朵',mian),('竞品A',compA),('竞品B',compB)]:
    print(f'[{brand}] 品牌综合指数 = {overall(data):.4f} → {round(overall(data),1)}')
print('\n-- 分属性指数（人群权重加权，分母3.0）--')
attr_idx={}
for brand,data in [('棉朵',mian),('竞品A',compA),('竞品B',compB)]:
    d={aid:attr_index(data,aid) for aid,_,_,_ in attrs}
    attr_idx[brand]=d
    print(brand, ' '.join(f'{aid}={v:.4f}({round(v,1)})' for aid,v in d.items()))
print('\n-- 分人群指数（属性权重加权，分母5.6）--')
seg_idx={}
for brand,data in [('棉朵',mian),('竞品A',compA),('竞品B',compB)]:
    d={sid:seg_index(data,sid) for sid,_,_,_,_ in segs}
    seg_idx[brand]=d
    print(brand, ' '.join(f'{sid}={v:.4f}({round(v,1)})' for sid,v in d.items()))

# 一致性校验
ov=overall(mian)
chk1=sum(attr_idx['棉朵'][aid]*wa[aid] for aid,_,_,_ in attrs)/SUM_WA
chk2=sum(seg_idx['棉朵'][sid]*ws[sid] for sid,_,_,_,_ in segs)/SUM_WS
print(f'\n一致性校验: 整体{ov:.4f} | 属性加权回推{chk1:.4f} | 人群加权回推{chk2:.4f}')

print('\n=== ③ HEALTH-004 竞品对标与位次 ===')
ovs={'棉朵':overall(mian),'竞品A':overall(compA),'竞品B':overall(compB)}
rank=sorted(ovs.items(),key=lambda kv:-kv[1])
for i,(b,v) in enumerate(rank,1): print(f'第{i}位 {b}: {v:.4f} → {round(v,1)}')
print('\n分属性差值（棉朵-竞品，>0领先/<0落后/=0持平）:')
for aid,name,_,_ in attrs:
    dA=attr_idx['棉朵'][aid]-attr_idx['竞品A'][aid]; dB=attr_idx['棉朵'][aid]-attr_idx['竞品B'][aid]
    def sig(d): return '领先' if d>0 else ('落后' if d<0 else '持平')
    print(f'{aid} {name}: 棉朵{round(attr_idx["棉朵"][aid],1)} vs A{round(attr_idx["竞品A"][aid],1)} 差{dA:+.1f}[{sig(dA)}] | vs B{round(attr_idx["竞品B"][aid],1)} 差{dB:+.1f}[{sig(dB)}]')
print('\n分人群差值:')
for sid,sname,_,_,_ in segs:
    dA=seg_idx['棉朵'][sid]-seg_idx['竞品A'][sid]; dB=seg_idx['棉朵'][sid]-seg_idx['竞品B'][sid]
    def sig(d): return '领先' if d>0 else ('落后' if d<0 else '持平')
    print(f'{sid} {sname}: 棉朵{round(seg_idx["棉朵"][sid],1)} vs A{round(seg_idx["竞品A"][sid],1)} {dA:+.1f}[{sig(dA)}] | vs B{round(seg_idx["竞品B"][sid],1)} {dB:+.1f}[{sig(dB)}]')

print('\n=== ④ 声量 T1（风险属性A2映射主题）证据 ===')
t1={'小红书':1240,'抖音':980,'TikTok Shop US':450,'Instagram':210,'Amazon US 评论区':320}
print('T1分渠道:',t1,'合计(口径混合)=',sum(t1.values()))
pos={'小红书':61,'抖音':68,'TikTok Shop US':72,'Instagram':74,'Amazon US 评论区':78}
ment={'小红书':8420,'抖音':12300,'TikTok Shop US':5610,'Instagram':3240,'Amazon US 评论区':15800}
for ch in t1: print(ch, '提及',ment[ch],'正向率',pos[ch],'% T1疑虑',t1[ch])
# 其他主题合计，供关注级参考
themes={'T1':[1240,980,450,210,320],'T2':[380,520,610,290,890],'T3':[560,720,380,240,150],'T4':[290,350,180,150,90],'T5':[410,680,520,260,1120]}
print('\n各主题五渠道合计（口径混合，仅量级参考）:',{k:sum(v) for k,v in themes.items()})

print('\n=== ⑤ 趋势（附件05）===')
print('知晓率 39.8% -> 43.1% (+3.3pct); 综合 61.8 -> 74.5 (+12.7)')
print('竞品本期指数: A=%.1f(Q3 74.5) B=%.1f(Q3 63.2)'%(overall(compA),overall(compB)))
