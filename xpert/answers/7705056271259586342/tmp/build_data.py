#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056271259586342 · 平台活动运营工作流/筛选活动报名商品（B3）
场景：棉朵BloomBaby 海外运营中心，基准日2025-11-01。
「BloomBaby 黑五大促」Amazon US+EU 联合 Deal Days 报名（2025-11-28~12-02，5天），
从在售SKU中按 ACT-01~08 规则筛选报名商品。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from xlsxutil import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
SHARED = '/Users/pray/project/xpert/answers/_shared/data'
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 读取共享数据：SKU总表 + 库存快照 ============
wb = openpyxl.load_workbook(os.path.join(SHARED, 'SKU总表.xlsx'), read_only=True)
ws = wb['SKU总表']
sku_master = {}
for row in ws.iter_rows(min_row=3, values_only=True):
    if not row[0]: continue
    sku_master[row[0]] = dict(code=row[0], name=row[1], cat1=row[2], cat2=row[3],
        lifecycle=row[4], cost=float(row[5]), price=float(row[6]),
        weight=float(row[7]), vol=float(row[8]), fba_head=float(row[9]), gm=float(row[10]), aging_risk=row[11])
wb.close()

wb = openpyxl.load_workbook(os.path.join(SHARED, '库存快照.xlsx'), read_only=True)
ws = wb['库存快照']
inv = {}
for row in ws.iter_rows(min_row=3, values_only=True):
    if not row[0]: continue
    inv[row[0]] = dict(hz=float(row[1]), fba_us=float(row[2]), fba_eu=float(row[3]), mx=float(row[4]),
        transit=float(row[5]), age90=float(row[6]), age180=float(row[7]), wavg=float(row[8]))
wb.close()

# ============ 活动参数（附件01/04） ============
ACT = dict(name='BloomBaby 黑五大促', window='2025-11-28~12-02', days=5,
           sites='Amazon US + Amazon EU(DE/UK) 联合报名',
           amz_share=0.80,      # Amazon渠道订单量占比（2025-10渠道订单流水口径）
           promo_mult=1.6,      # 大促期间周均销量放大系数
           cover_min=7.0,       # 覆盖天数下限
           rating_min=4.2, review_min=30,
           disc_lo=0.10, disc_hi=0.35,
           margin_min=0.30,
           list_min=60,
           age180_max=0.15,
           quota_per_cat=3)
# 大促日均需求 = 周均销量×0.80×1.6÷7
DAILY_FACTOR = ACT['amz_share']*ACT['promo_mult']/7

# ============ SKU级活动属性（附件02/03）：评分/评论/折扣/上架天数/季节适配 ============
# (rating, reviews, discount, list_days, seasonal_fit: 'Y'当季适配/'N'非当季/'NA'非季节性)
ATTR = {
 'BB-1000': (4.6,320,0.15,380,'NA'), 'BB-1100': (4.5,210,0.08,350,'NA'),
 'CS-200':  (4.4,150,0.18,300,'NA'), 'MB-300':  (4.3,90,0.20,280,'NA'),
 'NB-DB01': (4.7,480,0.10,400,'NA'), 'NB-DB02': (4.6,390,0.12,400,'NA'),
 'NB-Pull': (4.5,350,0.15,380,'NA'), 'FW-80':   (4.4,260,0.22,400,'NA'),
 'BF-150':  (4.6,300,0.15,300,'NA'), 'BF-250':  (4.5,180,0.15,45,'NA'),
 'FM-02':   (4.3,120,0.18,200,'NA'), 'SC-250':  (4.4,140,0.15,220,'NA'),
 'BS-4P':   (4.5,110,0.20,300,'NA'), 'CM-90':   (4.6,200,0.18,320,'NA'),
 'MP-60':   (4.5,160,0.15,300,'NA'), 'BS-300':  (4.2,95,0.15,350,'NA'),
 'CM-50':   (4.5,130,0.20,320,'NA'), 'TK-100':  (4.6,220,0.18,300,'NA'),
 'SW-60':   (4.3,100,0.38,250,'NA'), 'HT-01':   (4.4,170,0.15,280,'NA'),
 'NP-01':   (4.3,80,0.20,260,'NA'),  'TP-02':   (4.2,60,0.15,240,'NA'),
 'PT-03':   (4.1,45,0.15,200,'NA'),  'SW-01':   (4.4,140,0.20,280,'Y'),
 'BB-Rain': (4.3,110,0.15,260,'N'),  'CM-Winter':(4.5,130,0.18,200,'Y'),
 'TK-Xmas': (4.4,70,0.15,120,'Y'),
}
assert set(ATTR)==set(sku_master), set(ATTR)^set(sku_master)
assert set(inv)<=set(sku_master)

# ============ 逐SKU计算 ============
rows=[]
for code,m in sku_master.items():
    a=ATTR[code]; iv=inv.get(code)
    stock = (iv['fba_us']+iv['fba_eu']) if iv else 0.0
    wavg = iv['wavg'] if iv else 0.0
    age180 = iv['age180'] if iv else None
    daily_demand = wavg*DAILY_FACTOR
    cover = stock/daily_demand if daily_demand>0 else 0.0
    promo_price = round(m['price']*(1-a[2]),2)
    unit_cost = m['cost']+m['fba_head']
    margin = (promo_price-unit_cost)/promo_price if promo_price>0 else 0.0
    rows.append(dict(code=code,name=m['name'],cat1=m['cat1'],cat2=m['cat2'],
        lifecycle=m['lifecycle'],cost=m['cost'],fba_head=m['fba_head'],price=m['price'],
        rating=a[0],reviews=a[1],discount=a[2],list_days=a[3],seasonal=a[4],
        stock=stock,wavg=wavg,age180=age180,daily_demand=daily_demand,cover=cover,
        promo_price=promo_price,unit_cost=unit_cost,margin=margin,
        inv_missing = iv is None))

# ACT-01~07 逐项判定（记录首个失败规则）
def gate(r):
    fails=[]
    # ACT-01 生命周期+季节适配
    if r['lifecycle']=='季节性':
        ok = r['seasonal']=='Y'
    else:
        ok = r['lifecycle'] in ('成长期','成熟期')
    fails.append(('ACT-01',ok,'生命周期/季节适配'))
    # ACT-02 覆盖天数
    ok = r['cover']>=ACT['cover_min']-1e-9
    fails.append(('ACT-02',ok,'FBA可售覆盖≥%.0f天(%.1f天)'%(ACT['cover_min'],r['cover'])))
    # ACT-03 评分评论
    ok = r['rating']>=ACT['rating_min'] and r['reviews']>=ACT['review_min']
    fails.append(('ACT-03',ok,'评分≥%.1f且评论≥%d(%.1f/%d)'%(ACT['rating_min'],ACT['review_min'],r['rating'],r['reviews'])))
    # ACT-04 折扣带
    ok = ACT['disc_lo']-1e-9<=r['discount']<=ACT['disc_hi']+1e-9
    fails.append(('ACT-04',ok,'折扣率%.0f%%~%.0f%%(%.0f%%)'%(ACT['disc_lo']*100,ACT['disc_hi']*100,r['discount']*100)))
    # ACT-05 毛利率
    ok = r['margin']>=ACT['margin_min']-1e-9
    fails.append(('ACT-05',ok,'贡献毛利率≥%.0f%%(%.1f%%)'%(ACT['margin_min']*100,r['margin']*100)))
    # ACT-06 上架天数
    ok = r['list_days']>=ACT['list_min']
    fails.append(('ACT-06',ok,'上架≥%d天(%d天)'%(ACT['list_min'],r['list_days'])))
    # ACT-07 库龄
    ok = (r['age180'] is not None) and r['age180']<=ACT['age180_max']+1e-9
    fails.append(('ACT-07',ok,'库龄>180天占比≤%.0f%%(%s)'%(ACT['age180_max']*100,
        ('%.0f%%'%(r['age180']*100)) if r['age180'] is not None else '无记录')))
    first=None
    for rid,ok,note in fails:
        if not ok and first is None: first=(rid,note)
    return fails, first

for r in rows:
    r['gates'], r['first_fail'] = gate(r)
    r['gate_pass'] = all(g[1] for g in r['gates'])

# ACT-08 类目配额：过全部gate的SKU按一级类目分组，贡献毛利率降序取前quota_per_cat
passers=[r for r in rows if r['gate_pass']]
by_cat={}
for r in passers: by_cat.setdefault(r['cat1'],[]).append(r)
for c,ls in by_cat.items():
    ls.sort(key=lambda x:-x['margin'])
sel,alt=[],[]
for c,ls in by_cat.items():
    sel+=ls[:ACT['quota_per_cat']]; alt+=ls[ACT['quota_per_cat']:]
for r in rows:
    if r['gate_pass']:
        r['verdict']='入选' if r in sel else '备选'
        if r['verdict']=='备选': r['alt_reason']='类目配额ACT-08(%s类目入选>=%d，毛利率排名第%d)'%(
            r['cat1'],ACT['quota_per_cat'],[x['code'] for x in by_cat[r['cat1']]].index(r['code'])+1)
        else: r['alt_reason']='通过ACT-01~07全部硬门槛且类目配额内'
    else:
        r['verdict']='排除'; r['alt_reason']=r['first_fail'][0]+' '+r['first_fail'][1]

n_sel=len(sel); n_alt=len(alt); n_exc=len(rows)-n_sel-n_alt
print('入选%d 备选%d 排除%d 总%d'%(n_sel,n_alt,n_exc,len(rows)))
for r in sorted(rows,key=lambda x:(x['verdict']!='入选',x['cat1'],-x['margin'])):
    print('%-9s %-6s %-8s cover=%5.1f rate=%s/%d disc=%2.0f%% mgn=%4.1f%% age=%s list=%d → %s %s'%(
        r['code'],r['cat1'],r['verdict'],r['cover'],r['rating'],r['reviews'],
        r['discount']*100,r['margin']*100,
        ('%.0f%%'%(r['age180']*100)) if r['age180'] is not None else 'NA',
        r['list_days'],r['verdict'],r['alt_reason'][:40]))
# ACT-05 全通过确认
print('ACT-05最低毛利率: %.1f%% (%s)'%(min(r['margin'] for r in rows)*100,
      min(rows,key=lambda x:x['margin'])['code']))

# ============ 附件01 活动信息与报名概况 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='活动概况'
hdr=['项目','内容','说明']
data=[
 ['活动名称','BloomBaby 黑五大促（Amazon US+EU Deal Days联合报名）','海外运营中心统筹'],
 ['活动窗口','2025-11-28 ~ 12-02（共5天）','Amazon US Deal Days主场；EU站DE/UK同步参与同一报名批次'],
 ['报名截止','2025-11-15 23:59 (PST)','逾期不接受补报'],
 ['Deal类型','Lightning Deal + Best Deal 混合','秒杀位与长效促销位分开排期'],
 ['渠道范围','Amazon US / Amazon DE / Amazon UK','独立站与TikTok Shop不在本批次'],
 ['折扣带要求','大促价较现价折扣10%~35%','低于10%无活动流量扶持；高于35%触发价格异常审核'],
 ['大促销量假设','周均销量×1.6','黑五期间平台流量放大系数，2024黑五复盘值'],
 ['渠道占比假设','Amazon渠道订单量占比80%','按2025-10渠道订单流水口径（Amazon US+EU合计652/815单）'],
 ['活动预算','广告加投$45,000 + 平台活动服务费$8,500','不含商品让利，商品让利由各SKU毛利承担'],
 ['筛选基准日','2025-11-01','数据快照日，库存/评分均为该日口径'],
]
style_sheet(ws,hdr,data,[20,52,56],
 '棉朵BloomBaby · 附件01 黑五大促活动信息与报名概况（基准日2025-11-01）',
 notes=['口径说明：①折扣率=(现价-大促价)÷现价；②大促价=现价×(1-折扣率)，保留两位小数；③Amazon渠道占比80%为订单量口径非GMV口径。'])
wb.save(os.path.join(ATT,'附件01_活动信息与报名概况.xlsx'))

# ============ 附件02 SKU主数据与库存 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SKU主数据与库存'
hdr=['SKU编码','商品名称','一级类目','二级类目','生命周期','采购成本(USD)','FBA头程(USD)','建议零售价(USD)','FBA美西(件)','FBA欧洲(件)','可售合计(件)','在途(件)','库龄>180天占比','周均销量(件/全渠道)','上架天数']
data=[]
for r in rows:
    data.append([r['code'],r['name'],r['cat1'],r['cat2'],r['lifecycle'],
        '%.2f'%r['cost'],'%.2f'%r['fba_head'],'%.2f'%r['price'],
        '%.0f'%inv[r['code']]['fba_us'] if r['code'] in inv else '无记录',
        '%.0f'%inv[r['code']]['fba_eu'] if r['code'] in inv else '无记录',
        '%.0f'%r['stock'], '%.0f'%inv[r['code']]['transit'] if r['code'] in inv else '无记录',
        ('%.0f%%'%(r['age180']*100)) if r['age180'] is not None else '无记录',
        '%.0f'%r['wavg'], r['list_days']])
style_sheet(ws,hdr,data,[10,20,9,10,9,12,11,13,11,11,11,9,14,15,10],
 '棉朵BloomBaby · 附件02 在售SKU主数据与FBA库存（基准日2025-11-01，27个SKU）',
 notes=['口径说明：①数据裁剪自SKU总表与库存快照（2025-11-01）；②可售合计=FBA美西+FBA欧洲现货，不含在途/杭州仓/墨西哥仓；③TK-Xmas无库存快照记录，可售按0计；④周均销量为全渠道口径；⑤上架天数为Amazon首发上架至基准日天数。'])
wb.save(os.path.join(ATT,'附件02_SKU主数据与库存.xlsx'))

# ============ 附件03 评分与活动价格 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='评分与价格'
hdr=['SKU编码','商品名称','近30天平均评分','近30天评论数','现价(USD)','建议大促折扣率','大促价(USD)','大促日均需求(件)','FBA可售覆盖天数(天)','贡献毛利率(%)']
data=[]
for r in rows:
    data.append([r['code'],r['name'],'%.1f'%r['rating'],'%d'%r['reviews'],
        '%.2f'%r['price'],'%.0f%%'%(r['discount']*100),'%.2f'%r['promo_price'],
        '%.1f'%r['daily_demand'],'%.1f'%r['cover'],'%.1f'%(r['margin']*100)])
style_sheet(ws,hdr,data,[10,20,13,12,10,15,11,16,18,14],
 '棉朵BloomBaby · 附件03 商品评分与活动价格测算（基准日2025-11-01）',
 notes=['口径说明：①大促日均需求=周均销量×Amazon渠道占比80%×大促系数1.6÷7；②FBA可售覆盖天数=可售合计(FBA美西+欧洲)÷大促日均需求；③大促价=现价×(1-折扣率)；④贡献毛利率=(大促价-采购成本-FBA头程)÷大促价。'])
wb.save(os.path.join(ATT,'附件03_商品评分与活动价格.xlsx'))

# ============ 附件04 活动报名规则与门槛 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='报名规则'
hdr=['规则编号','层级','规则内容','阈值/口径','未通过处理']
rules=[
 ['ACT-01','SKU级硬门槛','生命周期与季节适配','生命周期=成长期/成熟期→通过；生命周期=季节性→须季节适配标记=当季适配(Y)才通过；其余→排除','该SKU不进入报名池'],
 ['ACT-02','SKU级硬门槛','FBA可售库存覆盖','可售合计(FBA美西+FBA欧洲)÷大促日均需求≥7天；大促日均需求=周均销量×80%×1.6÷7','该SKU不进入报名池'],
 ['ACT-03','SKU级硬门槛','商品评分与口碑','近30天平均评分≥4.2 且 近30天评论数≥30','该SKU不进入报名池'],
 ['ACT-04','SKU级硬门槛','大促折扣带','折扣率=(现价-大促价)÷现价 ∈[10%,35%]；低于10%无流量扶持，高于35%触发价格异常审核','该SKU不进入报名池'],
 ['ACT-05','SKU级硬门槛','贡献毛利率','(大促价-采购成本-FBA头程)÷大促价≥30%','该SKU不进入报名池'],
 ['ACT-06','SKU级硬门槛','商品上架天数','Amazon首发上架至基准日≥60天（新品冷启动期不报大促）','该SKU不进入报名池'],
 ['ACT-07','SKU级硬门槛','库龄风险','库龄>180天占比≤15%（库存快照口径）','该SKU不进入报名池'],
 ['ACT-08','类目配额','一级类目入选上限','同一一级类目入选SKU≤3个；过全部gate的SKU按贡献毛利率降序取前3，余者转备选池（备选池按毛利率排序递补）','超额SKU转入备选池'],
 ['OUT-1','交付要求','输出《黑五活动报名商品筛选结果》：筛选总览、SKU逐项判定（ACT-01~08逐条pass/fail）、入选清单（分渠道/类目）、备选池、排除明细（含首个失败规则编号与数值）','所有判定可由附件02/03数据复算','—'],
]
style_sheet(ws,hdr,rules,[10,14,44,62,26],
 '棉朵BloomBaby · 附件04 黑五大促报名规则与门槛（ACT-01~08，2025-11-01版）',
 notes=['口径说明：①ACT-01~07为SKU级硬门槛，按编号顺序判定，记录首个失败规则作为排除原因；②ACT-08为类目配额，仅对通过全部硬门槛的SKU生效；③季节适配标记由商品中心按当季需求判定（冬季=睡袋/连体睡衣/圣诞玩具适配，雨具不适配）；④评分与评论数为Amazon站点近30天口径。'])
wb.save(os.path.join(ATT,'附件04_活动报名规则与门槛.xlsx'))

# ============ deliverable 筛选结果报告 ============
wb=openpyxl.Workbook()
# Sheet1 筛选总览
ws=wb.active; ws.title='筛选总览'
hdr=['判定','SKU数','占比(÷27)','说明']
data=[
 ['入选','%d'%n_sel,'%.1f%%'%(n_sel/27*100),'通过ACT-01~07且在类目配额内'],
 ['备选','%d'%n_alt,'%.1f%%'%(n_alt/27*100),'通过ACT-01~07但类目配额ACT-08超额，按贡献毛利率排序递补'],
 ['排除','%d'%n_exc,'%.1f%%'%(n_exc/27*100),'任一硬门槛ACT-01~07未通过，按首个失败规则归类'],
 ['合计','27','100.0%','在售SKU全量27个'],
 [],
 ['排除原因分布','规则','SKU数','SKU编码'],
]
style_sheet(ws,hdr,data,[10,10,12,60],
 '棉朵BloomBaby · 黑五活动报名商品筛选结果（基准日2025-11-01）· 筛选总览',
 notes=['口径说明：①判定=入选/备选/排除三级；②占比分母=在售SKU总数27；③排除原因按首个失败规则编号归类，同一SKU只计一次。'])
# 追加排除分布到同sheet下方
r=ws.max_row+1
from openpyxl.styles import Font,Alignment,Border,Side,PatternFill
from openpyxl.utils import get_column_letter
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
exc_by={}
for r2 in rows:
    if r2['verdict']=='排除': exc_by.setdefault(r2['first_fail'][0],[]).append(r2['code'])
for rid in ['ACT-01','ACT-02','ACT-03','ACT-04','ACT-05','ACT-06','ACT-07']:
    ls=exc_by.get(rid,[])
    ws.cell(r,1,rid).border=THIN; ws.cell(r,2,'%d个'%len(ls)).border=THIN
    ws.cell(r,3,'、'.join(ls)).border=THIN
    for c in range(1,4): ws.cell(r,c).alignment=WRAP
    r+=1
ws.cell(r,1,'备选原因').font=Font(bold=True); r+=1
for r2 in alt:
    ws.cell(r,1,r2['code']+' '+r2['name']).border=THIN
    ws.cell(r,2,r2['alt_reason']).border=THIN
    for c in range(1,3): ws.cell(r,c).alignment=WRAP
    r+=1
for j,w in enumerate([10,10,12,60],1): ws.column_dimensions[get_column_letter(j)].width=w

# Sheet2 SKU逐项判定
ws2=wb.create_sheet('SKU逐项判定')
hdr2=['SKU编码','商品名称','一级类目','生命周期','覆盖天数','评分/评论','折扣率','大促价','贡献毛利率','上架天数','库龄180','ACT-01','ACT-02','ACT-03','ACT-04','ACT-05','ACT-06','ACT-07','判定','首个失败/备选原因']
data2=[]
for r in rows:
    gd={g[0]:('通过' if g[1] else '未过') for g in r['gates']}
    data2.append([r['code'],r['name'],r['cat1'],r['lifecycle'],'%.1f天'%r['cover'],
        '%.1f/%d'%(r['rating'],r['reviews']),'%.0f%%'%(r['discount']*100),'%.2f'%r['promo_price'],
        '%.1f%%'%(r['margin']*100),'%.0f天'%r['list_days'],
        ('%.0f%%'%(r['age180']*100)) if r['age180'] is not None else '无记录',
        gd['ACT-01'],gd['ACT-02'],gd['ACT-03'],gd['ACT-04'],gd['ACT-05'],gd['ACT-06'],gd['ACT-07'],
        r['verdict'],r['alt_reason']])
style_sheet(ws2,hdr2,data2,[9,18,8,8,9,10,8,8,10,8,9,7,7,7,7,7,7,7,7,44],
 '棉朵BloomBaby · ACT-01~08逐项判定明细（27个SKU）',
 notes=['口径说明：①覆盖天数=FBA可售合计÷大促日均需求；②折扣率=(现价-大促价)÷现价；③贡献毛利率=(大促价-采购成本-FBA头程)÷大促价；④判定三级：入选/备选/排除；⑤首个失败规则按ACT-01→07顺序取首个未通过项。'])

# Sheet3 入选清单
ws3=wb.create_sheet('入选清单')
hdr3=['排名','SKU编码','商品名称','一级类目','大促价(USD)','贡献毛利率(%)','FBA可售覆盖天数','评分','近30天评论数','入选依据']
data3=[]
allsel=sorted(sel,key=lambda x:(x['cat1'],-x['margin']))
for i,r in enumerate(allsel,1):
    data3.append([i,r['code'],r['name'],r['cat1'],'%.2f'%r['promo_price'],'%.1f'%(r['margin']*100),
        '%.1f天'%r['cover'],'%.1f'%r['rating'],'%d'%r['reviews'],'通过ACT-01~07+类目配额内'])
data3.append(['合计','%d个'%n_sel,'—','—','—','—','—','—','—','—'])
style_sheet(ws3,hdr3,data3,[6,10,20,9,11,13,15,8,13,26],
 '棉朵BloomBaby · 黑五活动报名商品筛选结果 · 入选清单（%d个SKU）'%n_sel,
 notes=['口径说明：①入选=通过ACT-01~07全部硬门槛且在ACT-08类目配额内；②排序按一级类目+贡献毛利率降序；③大促价=现价×(1-折扣率)。'])

# Sheet4 备选池
ws4=wb.create_sheet('备选池')
hdr4=['备选排名','SKU编码','商品名称','一级类目','贡献毛利率(%)','类目内毛利率排名','递补条件','说明']
data4=[]
for i,r in enumerate(sorted(alt,key=lambda x:-x['margin']),1):
    rank=[x['code'] for x in by_cat[r['cat1']]].index(r['code'])+1
    data4.append([i,r['code'],r['name'],r['cat1'],'%.1f'%(r['margin']*100),
        '第%d/%d名'%(rank,len(by_cat[r['cat1']])),
        '同类目入选SKU库存告急或退出时按毛利率排名递补','通过ACT-01~07全部硬门槛，仅因ACT-08类目配额超额转入备选'])
style_sheet(ws4,hdr4,data4,[9,10,20,9,13,14,50,44],
 '棉朵BloomBaby · 黑五活动报名商品筛选结果 · 备选池（%d个SKU）'%n_alt,
 notes=['口径说明：①备选池SKU已通过ACT-01~07全部硬门槛；②递补顺序=同类目内贡献毛利率降序；③备选SKU须在报名截止前完成Deal位排期确认。'])

# Sheet5 排除明细
ws5=wb.create_sheet('排除明细')
hdr5=['SKU编码','商品名称','一级类目','排除规则','失败口径数值','阈值要求','处置建议']
data5=[]
for r in sorted([x for x in rows if x['verdict']=='排除'],key=lambda x:x['first_fail'][0]):
    rid,note=r['first_fail']
    advice={'ACT-01':'季节错配，不报名本批次；转入对应季节活动池',
            'ACT-02':'FBA补货中，加仓达标后可递补下期活动',
            'ACT-03':'评分/评论不足，加强评价运营后复评',
            'ACT-04':'调整折扣至10%~35%区间后重新报审',
            'ACT-05':'毛利不足，压缩成本或放弃让利',
            'ACT-06':'新品冷启动期结束后再报',
            'ACT-07':'库龄>180天占比超标，先清理库龄库存'}.get(rid,'')
    data5.append([r['code'],r['name'],r['cat1'],rid,note,'见附件04对应规则',advice])
style_sheet(ws5,hdr5,data5,[10,20,9,10,44,16,44],
 '棉朵BloomBaby · 黑五活动报名商品筛选结果 · 排除明细（%d个SKU）'%n_exc,
 notes=['口径说明：①排除=任一硬门槛ACT-01~07未通过；②失败口径数值=该SKU在首个失败规则上的实测值；③同一SKU可能存在多个未通过项，本表仅列首个失败规则。'])
wb.save(os.path.join(DEL,'黑五活动报名商品筛选结果.xlsx'))

# ============ derived.json ============
derived=dict(
 act={k:v for k,v in ACT.items()}, daily_factor=DAILY_FACTOR,
 n_total=len(rows),n_sel=n_sel,n_alt=n_alt,n_exc=n_exc,
 sel=[r['code'] for r in allsel], alt=[r['code'] for r in alt],
 exc_by_rule={k:v for k,v in exc_by.items()},
 rows=[{k:(round(v,4) if isinstance(v,float) else v) for k,v in r.items() if k!='gates'}|{
        'verdict':r['verdict'],'reason':r['alt_reason'],
        'all_fails':[g[0] for g in r['gates'] if not g[1]]} for r in rows],
 min_margin=min(r['margin'] for r in rows), min_margin_code=min(rows,key=lambda x:x['margin'])['code'],
 cat_pass={c:[x['code'] for x in ls] for c,ls in by_cat.items()},
)
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('OK files:',len(os.listdir(ATT)),'att /',len(os.listdir(DEL)),'del')
