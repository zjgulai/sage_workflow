#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056833878806308 · 客户生命周期运营工作流/监控客户阶段转化
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
世界观：棉朵BloomBaby，基准日2025-11-01，快照对比日2025-10-01。
"""
import json, os
from datetime import date
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = date(2025, 11, 1)
SNAP_DATE = date(2025, 10, 1)

# ============ 1. 客户订单数据 ============
# (客户ID, 注册渠道, 站点, [(下单日期, 金额USD, 件数, 下单渠道), ...])
# 金额为USD口径（跨境订单已按2025-10均值汇率折算）
CUST = [
 # ---- 流失 Lost：最近下单 <=2025-08-02 ----
 ('CU-001','Amazon US','US',[('2025-04-05',89.9,2,'Amazon US'),('2025-05-10',45.2,1,'Amazon US')]),
 ('CU-002','TikTok Shop','US',[('2025-04-18',32.5,1,'TikTok Shop'),('2025-06-02',28.9,1,'TikTok Shop'),('2025-07-15',41.0,2,'TikTok Shop')]),
 ('CU-003','独立站','US/EU',[('2025-05-22',156.0,3,'独立站'),('2025-06-30',78.5,2,'独立站')]),
 ('CU-004','Amazon DE','EU',[('2025-04-09',210.4,4,'Amazon DE'),('2025-05-25',99.9,2,'Amazon DE')]),
 ('CU-005','天猫国际','CN-跨境',[('2025-06-11',55.3,2,'天猫国际'),('2025-07-02',61.8,2,'天猫国际')]),
 ('CU-006','Amazon US','US',[('2025-04-20',24.9,1,'Amazon US'),('2025-05-04',24.9,1,'Amazon US'),('2025-06-15',19.9,1,'Amazon US')]),
 ('CU-007','Mercado Libre','MX',[('2025-05-30',47.6,2,'Mercado Libre'),('2025-07-08',52.1,2,'Mercado Libre')]),
 ('CU-008','线下门店','CN',[('2025-04-14',188.0,5,'线下门店'),('2025-06-21',92.5,3,'线下门店'),('2025-07-19',64.0,2,'线下门店')]),
 ('CU-009','Amazon US','US',[('2025-07-28',39.9,1,'Amazon US')]),
 ('CU-010','TikTok Shop UK','UK',[('2025-07-05',36.8,1,'TikTok Shop UK'),('2025-07-26',29.9,1,'TikTok Shop UK')]),
 ('CU-011','独立站','US/EU',[('2025-06-08',210.0,4,'独立站'),('2025-07-12',115.0,3,'独立站')]),
 ('CU-012','Amazon US','US',[('2025-05-16',72.4,2,'Amazon US'),('2025-06-30',58.0,2,'Amazon US'),('2025-08-01',66.5,2,'Amazon US')]),
 ('CU-013','京东国际','CN-跨境',[('2025-07-20',44.9,2,'京东国际'),('2025-07-31',51.2,2,'京东国际')]),
 ('CU-014','Amazon US','US',[('2025-04-28',15.9,1,'Amazon US'),('2025-05-19',15.9,1,'Amazon US'),('2025-06-09',15.9,1,'Amazon US'),('2025-07-11',15.9,1,'Amazon US')]),
 # ---- 忠诚 Loyal：订单>=5 且 累计GMV>=300 且 最近下单>=2025-08-03 ----
 ('CU-015','Amazon US','US',[('2025-05-03',89.9,2,'Amazon US'),('2025-06-14',45.2,1,'Amazon US'),('2025-07-22',62.8,2,'Amazon US'),('2025-08-15',38.5,1,'Amazon US'),('2025-09-20',71.4,2,'Amazon US'),('2025-10-18',55.0,2,'Amazon US')]),
 ('CU-016','独立站','US/EU',[('2025-04-10',210.0,4,'独立站'),('2025-05-18',98.5,3,'独立站'),('2025-07-05',132.0,4,'独立站'),('2025-08-22',76.4,2,'独立站'),('2025-09-30',88.9,3,'独立站'),('2025-10-25',110.0,3,'独立站')]),
 ('CU-017','Amazon DE','EU',[('2025-06-01',79.9,2,'Amazon DE'),('2025-06-29',64.9,2,'Amazon DE'),('2025-08-03',72.3,2,'Amazon DE'),('2025-09-14',59.9,2,'Amazon DE'),('2025-10-08',68.6,2,'Amazon DE'),('2025-10-20',55.0,2,'Amazon DE')]),
 ('CU-018','TikTok Shop','US',[('2025-05-20',42.9,1,'TikTok Shop'),('2025-06-25',58.4,2,'TikTok Shop'),('2025-08-09',49.9,1,'TikTok Shop'),('2025-09-11',66.2,2,'TikTok Shop'),('2025-10-05',51.8,1,'TikTok Shop'),('2025-10-28',61.5,2,'TikTok Shop')]),
 ('CU-019','Amazon US','US',[('2025-07-15',199.0,3,'Amazon US'),('2025-08-19',89.9,2,'Amazon US'),('2025-09-12',45.2,1,'Amazon US'),('2025-10-02',62.8,2,'Amazon US'),('2025-10-30',38.5,1,'Amazon US')]),
 ('CU-020','天猫国际','CN-跨境',[('2025-04-25',88.0,3,'天猫国际'),('2025-06-08',76.5,2,'天猫国际'),('2025-08-17',69.9,2,'天猫国际'),('2025-09-24',58.4,2,'天猫国际'),('2025-10-21',63.2,2,'天猫国际')]),
 # ---- 活跃复购 Active：订单>=2 且 最近下单>=2025-10-02 ----
 ('CU-021','Amazon US','US',[('2025-08-08',45.9,2,'Amazon US'),('2025-09-19',38.2,1,'Amazon US'),('2025-10-15',52.7,2,'Amazon US')]),
 ('CU-022','独立站','US/EU',[('2025-09-02',128.0,3,'独立站'),('2025-10-20',96.5,2,'独立站')]),
 ('CU-023','TikTok Shop','US',[('2025-08-25',29.9,1,'TikTok Shop'),('2025-10-10',33.5,1,'TikTok Shop'),('2025-10-29',27.8,1,'TikTok Shop')]),
 ('CU-024','Amazon DE','EU',[('2025-07-30',74.9,2,'Amazon DE'),('2025-09-28',81.6,2,'Amazon DE'),('2025-10-22',69.4,2,'Amazon DE')]),
 ('CU-025','Mercado Libre','MX',[('2025-09-15',55.3,2,'Mercado Libre'),('2025-10-18',48.9,2,'Mercado Libre')]),
 ('CU-026','Amazon US','US',[('2025-09-05',24.9,1,'Amazon US'),('2025-10-08',24.9,1,'Amazon US')]),
 ('CU-027','京东国际','CN-跨境',[('2025-08-12',66.4,2,'京东国际'),('2025-09-20',58.9,2,'京东国际'),('2025-10-11',72.1,2,'京东国际')]),
 ('CU-028','Amazon US','US',[('2025-10-03',199.9,4,'Amazon US'),('2025-10-26',89.9,2,'Amazon US')]),
 ('CU-029','TikTok Shop UK','UK',[('2025-09-08',41.2,1,'TikTok Shop UK'),('2025-10-14',36.7,1,'TikTok Shop UK')]),
 ('CU-030','线下门店','CN',[('2025-09-18',145.0,4,'线下门店'),('2025-10-24',110.5,3,'线下门店')]),
 ('CU-031','Amazon US','US',[('2025-08-30',52.6,2,'Amazon US'),('2025-10-05',47.3,2,'Amazon US')]),
 ('CU-032','独立站','US/EU',[('2025-07-22',210.0,4,'独立站'),('2025-08-29',132.0,3,'独立站'),('2025-10-16',98.0,2,'独立站')]),
 ('CU-033','Amazon DE','EU',[('2025-09-10',88.9,2,'Amazon DE'),('2025-10-09',76.4,2,'Amazon DE')]),
 ('CU-034','TikTok Shop','US',[('2025-08-05',32.5,1,'TikTok Shop'),('2025-09-02',28.9,1,'TikTok Shop'),('2025-10-21',35.6,1,'TikTok Shop')]),
 # ---- 复购 Repeat：订单>=2 且 最近下单 2025-08-03~2025-10-01 ----
 ('CU-035','Amazon US','US',[('2025-06-10',48.5,2,'Amazon US'),('2025-08-15',42.9,2,'Amazon US'),('2025-09-08',55.1,2,'Amazon US')]),
 ('CU-036','独立站','US/EU',[('2025-07-05',156.0,3,'独立站'),('2025-08-22',118.0,3,'独立站')]),
 ('CU-037','Amazon US','US',[('2025-08-19',24.9,1,'Amazon US'),('2025-09-25',24.9,1,'Amazon US')]),
 ('CU-038','天猫国际','CN-跨境',[('2025-08-06',79.9,2,'天猫国际'),('2025-09-15',66.4,2,'天猫国际')]),
 ('CU-039','TikTok Shop','US',[('2025-08-28',36.4,1,'TikTok Shop'),('2025-09-30',29.9,1,'TikTok Shop')]),
 ('CU-040','Amazon UK','UK',[('2025-07-18',92.0,2,'Amazon UK'),('2025-08-30',85.5,2,'Amazon UK'),('2025-09-27',78.9,2,'Amazon UK')]),
 ('CU-041','Mercado Libre','MX',[('2025-08-11',49.8,2,'Mercado Libre'),('2025-09-19',44.6,2,'Mercado Libre')]),
 ('CU-042','Amazon US','US',[('2025-06-25',199.0,3,'Amazon US'),('2025-08-08',88.9,2,'Amazon US'),('2025-09-14',62.5,2,'Amazon US')]),
 ('CU-043','独立站','US/EU',[('2025-09-03',98.0,2,'独立站'),('2025-09-28',76.5,2,'独立站')]),
 ('CU-044','Amazon US','US',[('2025-08-21',15.9,1,'Amazon US'),('2025-09-11',15.9,1,'Amazon US')]),
 # ---- 新客 New：1单 且 首单>=2025-08-03（10-30月新客 + 8月新客） ----
 ('CU-045','Amazon US','US',[('2025-08-03',44.9,2,'Amazon US')]),
 ('CU-046','TikTok Shop','US',[('2025-08-20',31.5,1,'TikTok Shop')]),
 ('CU-047','独立站','US/EU',[('2025-09-08',168.0,3,'独立站')]),
 ('CU-048','Amazon DE','EU',[('2025-09-22',89.9,2,'Amazon DE')]),
 ('CU-049','天猫国际','CN-跨境',[('2025-10-05',72.6,2,'天猫国际')]),
 ('CU-050','Mercado Libre','MX',[('2025-10-12',52.4,2,'Mercado Libre')]),
 ('CU-051','Amazon US','US',[('2025-10-19',24.9,1,'Amazon US')]),
 ('CU-052','TikTok Shop UK','UK',[('2025-10-25',38.7,1,'TikTok Shop UK')]),
 ('CU-053','京东国际','CN-跨境',[('2025-10-28',64.9,2,'京东国际')]),
 ('CU-054','Amazon US','US',[('2025-10-30',199.0,3,'Amazon US')]),
 # ---- 8月新客（单次购买，未复购）×18，构成Aug cohort转化观察主体 ----
 ('CU-055','Amazon US','US',[('2025-08-05',26.9,1,'Amazon US')]),
 ('CU-056','TikTok Shop','US',[('2025-08-07',29.9,1,'TikTok Shop')]),
 ('CU-057','独立站','US/EU',[('2025-08-09',88.0,2,'独立站')]),
 ('CU-058','Amazon DE','EU',[('2025-08-11',45.6,1,'Amazon DE')]),
 ('CU-059','天猫国际','CN-跨境',[('2025-08-13',38.5,1,'天猫国际')]),
 ('CU-060','Mercado Libre','MX',[('2025-08-15',47.2,2,'Mercado Libre')]),
 ('CU-061','Amazon US','US',[('2025-08-17',19.9,1,'Amazon US')]),
 ('CU-062','TikTok Shop UK','UK',[('2025-08-19',33.8,1,'TikTok Shop UK')]),
 ('CU-063','京东国际','CN-跨境',[('2025-08-22',52.0,2,'京东国际')]),
 ('CU-064','Amazon US','US',[('2025-08-24',71.3,2,'Amazon US')]),
 ('CU-065','独立站','US/EU',[('2025-08-26',124.0,3,'独立站')]),
 ('CU-066','TikTok Shop','US',[('2025-08-28',27.5,1,'TikTok Shop')]),
 ('CU-067','Amazon DE','EU',[('2025-08-30',58.9,2,'Amazon DE')]),
 ('CU-068','天猫国际','CN-跨境',[('2025-08-31',66.7,2,'天猫国际')]),
 ('CU-069','Mercado Libre','MX',[('2025-08-04',41.5,1,'Mercado Libre')]),
 ('CU-070','Amazon US','US',[('2025-08-14',35.2,1,'Amazon US')]),
 ('CU-071','TikTok Shop','US',[('2025-08-21',24.9,1,'TikTok Shop')]),
 ('CU-072','独立站','US/EU',[('2025-08-27',156.0,3,'独立站')]),
]

# ============ 2. 阶段判定引擎（LC-001~006） ============
def stage_of(orders, base):
    """orders: list[(date,amt,qty,ch)]; base: date. 返回(阶段, 最近下单日, 首单日, 订单数, GMV)"""
    from datetime import timedelta
    parsed = [(date.fromisoformat(str(d)), a, q, ch) for d, a, q, ch in orders]
    ds = sorted(d for d, *_ in parsed)
    first, last = ds[0], ds[-1]
    n = len(parsed)
    gmv = sum(a for _, a, *_ in parsed)
    # LC-001 流失：最近下单距基准日>90天（last < base-90d）
    cut90 = base - timedelta(days=90)
    cut30 = base - timedelta(days=30)
    if last < cut90:
        return '流失', last, first, n, gmv
    # LC-002 忠诚：订单>=5 且 GMV>=300 且最近下单在90天内
    if n >= 5 and gmv >= 300:
        return '忠诚', last, first, n, gmv
    # LC-003 活跃复购：订单>=2 且 最近下单<=30天
    if n >= 2 and last >= cut30:
        return '活跃复购', last, first, n, gmv
    # LC-004 复购：订单>=2 且 最近下单31~90天
    if n >= 2:
        return '复购', last, first, n, gmv
    # LC-005 新客：首单距基准日<=90天（剩余均为单次购买近90天内）
    return '新客', last, first, n, gmv

# 计算两期快照
cust_stage = {}   # cid -> dict @2025-11-01
orders_all = {}
for cid, reg, site, orders in CUST:
    orders_all[cid] = orders
    cust_stage[cid] = stage_of(orders, BASE_DATE)
    cust_stage[cid] = dict(zip(['stage','last','first','n','gmv'], cust_stage[cid]))
    cust_stage[cid]['reg'] = reg
    cust_stage[cid]['site'] = site

snap_oct = {}
for cid, reg, site, orders in CUST:
    st = stage_of(orders, SNAP_DATE)
    snap_oct[cid] = st[0]

STAGES = ['新客','复购','活跃复购','忠诚','流失']
def dist(cmap):
    d = {s: 0 for s in STAGES}
    for cid, v in cmap.items():
        d[v['stage'] if isinstance(v, dict) else v] += 1
    return d
dist_nov = dist(cust_stage)
dist_oct = {s: 0 for s in STAGES}
for cid, st in snap_oct.items():
    dist_oct[st] += 1

N = len(CUST)
# 队列转化：首单在2025-08-01~08-31 且暴露期>=60天（至基准日）
cohort = [cid for cid, reg, site, orders in CUST
          if date(2025,8,1) <= date.fromisoformat(min(d for d,*_ in orders)) <= date(2025,8,31)]
cohort_rep = [cid for cid in cohort if cust_stage[cid]['n'] >= 2]
cohort_conv = len(cohort_rep)/len(cohort)
# cohort内当前阶段分布
cohort_stage = {s: sum(1 for cid in cohort if cust_stage[cid]['stage']==s) for s in STAGES}

repeat_cust = [cid for cid in cust_stage if cust_stage[cid]['n'] >= 2]
repeat_rate = len(repeat_cust)/N
total_orders = sum(cust_stage[cid]['n'] for cid in cust_stage)
total_gmv = sum(cust_stage[cid]['gmv'] for cid in cust_stage)
avg_orders = total_orders/N
avg_gmv = total_gmv/N
# 渠道×阶段
ch_stage = {}
for cid, v in cust_stage.items():
    ch_stage.setdefault(v['reg'], {s:0 for s in STAGES})
    ch_stage[v['reg']][v['stage']] += 1
ch_total = {ch: sum(d.values()) for ch, d in ch_stage.items()}

# 预警阈值判定（LC-007~010）
def pct(a,b): return a/b*100
alerts = []
conv_pct = pct(len(cohort_rep), len(cohort))
if conv_pct >= 35: t1='正常'
elif conv_pct >= 25: t1='黄色关注'; alerts.append('T1')
else: t1='红色预警'; alerts.append('T1')
lost_pct = pct(dist_nov['流失'], N)
if lost_pct < 25: t2='正常'
elif lost_pct <= 35: t2='黄色关注'; alerts.append('T2')
else: t2='红色预警'; alerts.append('T2')
rep_pct = pct(len(repeat_cust), N)
if rep_pct >= 45: t3='正常'
elif rep_pct >= 35: t3='黄色关注'; alerts.append('T3')
else: t3='红色预警'; alerts.append('T3')
loyal_pct = pct(dist_nov['忠诚'], N)
if loyal_pct >= 12: t4='正常'
elif loyal_pct >= 8: t4='黄色关注'; alerts.append('T4')
else: t4='红色预警'; alerts.append('T4')

summary = dict(N=N, total_orders=total_orders, total_gmv=round(total_gmv,2),
               dist_nov=dist_nov, dist_oct=dist_oct, pct_nov={s:round(pct(dist_nov[s],N),1) for s in STAGES},
               pct_oct={s:round(pct(dist_oct[s],N),1) for s in STAGES},
               cohort_n=len(cohort), cohort_rep=len(cohort_rep), conv_pct=round(conv_pct,1),
               cohort_stage=cohort_stage, repeat_rate=round(rep_pct,1),
               avg_orders=round(avg_orders,2), avg_gmv=round(avg_gmv,2),
               ch_stage=ch_stage, ch_total=ch_total,
               alerts=alerts, t1=t1, t2=t2, t3=t3, t4=t4,
               loyal_n=dist_nov['忠诚'], lost_n=dist_nov['流失'])
print(json.dumps(summary, ensure_ascii=False, indent=1))
json.dump(dict(customers=[dict(cid=cid, reg=v['reg'], site=v['site'],
                stage=v['stage'], stage_oct=snap_oct[cid], first=str(v['first']), last=str(v['last']),
                n=v['n'], gmv=round(v['gmv'],2)) for cid,v in cust_stage.items()],
               orders=[dict(cid=cid, date=str(d), amt=a, qty=q, ch=ch) for cid,_,_,orders in CUST for d,a,q,ch in orders],
               summary=summary),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)

# ============ 3. xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = NOTE_FONT
            r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.00'
            elif isinstance(v,int) and j>1: c.number_format='#,##0'
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ---------- 附件01 客户主数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='客户主数据'
hdr=['客户ID','注册渠道','国家/站点']
data=[[cid, v['reg'], v['site']] for cid, v in cust_stage.items()]
style_sheet(ws,hdr,data,[10,16,10],
 '棉朵BloomBaby · 客户生命周期运营 · 附件01 客户主数据（基准日2025-11-01）',
 notes=['口径说明：①注册渠道为客户首次接触品牌的渠道；②国家/站点为客户主要所在市场；③客户订单明细见附件02；④阶段划分与监控口径见附件03；⑤2025-10-01阶段快照见附件04。'])
wb.save(os.path.join(ATT,'附件01_客户主数据.xlsx'))

# ---------- 附件02 客户订单明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='订单明细'
hdr=['订单号','客户ID','下单日期','下单渠道','金额(USD)','商品件数']
rows=[]
for i,(cid, reg, site, orders) in enumerate(CUST,1):
    for j,(d,a,q,ch) in enumerate(orders,1):
        rows.append([f'SO-{i:03d}-{j:02d}', cid, str(d), ch, a, q])
style_sheet(ws,hdr,rows,[12,10,12,16,10,10],
 '棉朵BloomBaby · 客户生命周期运营 · 附件02 客户订单明细（2025-04-01~2025-10-31）',
 notes=['口径说明：①金额为USD口径，跨境订单已按2025-10均值汇率折算（USD/CNY7.10、EUR/CNY7.80、MXN/CNY0.41）；②下单渠道可能与注册渠道不同（跨渠道复购属正常）；③数据覆盖全部72名客户的全部订单，无截断；④订单号按客户×时间排序生成，仅为行标识。'])
wb.save(os.path.join(ATT,'附件02_客户订单明细.xlsx'))

# ---------- 附件03 阶段定义与监控口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='阶段定义'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['LC-001','流失 Lost','客户最近一次下单日期距基准日>90天（最近下单<基准日-90天）即判定为流失；订单数多少不影响本条优先级'],
 ['LC-002','忠诚 Loyal','累计订单数≥5 且 累计GMV≥$300 且 最近下单在90天内；优先级高于活跃复购/复购/新客'],
 ['LC-003','活跃复购 Active','累计订单数≥2 且 最近下单距基准日≤30天（最近下单≥基准日-30天）'],
 ['LC-004','复购 Repeat','累计订单数≥2 且 最近下单距基准日31~90天（不满足LC-003/LC-002）'],
 ['LC-005','新客 New','不满足LC-001~004的剩余客户：首单距基准日≤90天的单次购买客户'],
 ['LC-006','判定优先级','按LC-001→LC-002→LC-003→LC-004→LC-005顺序判定，命中即止；每客户仅归属一个阶段'],
 ['LC-007','转化观察队列','首单日期在2025-08-01~2025-08-31且至基准日暴露期≥60天的客户；转化=队列内累计订单数≥2的客户占比'],
 ['LC-008','预警阈值T1','新客→复购转化率≥35%正常；25%≤转化率<35%黄色关注；<25%红色预警'],
 ['LC-009','预警阈值T2/T3','流失客户占比<25%正常、25%~35%黄色、>35%红色；复购客户占比（订单≥2）≥45%正常、35%~45%黄色、<35%红色'],
 ['LC-010','预警阈值T4','忠诚客户占比≥12%正常；8%~12%黄色；<8%红色；占比分母均为客户总数72'],
]
style_sheet(ws,hdr,rules,[10,18,100],
 '棉朵BloomBaby · 客户生命周期运营 · 附件03 生命周期阶段定义与监控口径（2025-11-01版）',
 notes=['说明：①所有阶段判定以"下单日期"为准，金额统一为USD口径；②快照对比日2025-10-01适用同一套规则，仅基准日不同（90天/30天窗口相应前移）；③转化率分母=观察队列客户数，分子=队列内订单数≥2客户数。'])
wb.save(os.path.join(ATT,'附件03_生命周期阶段定义与监控口径.xlsx'))

# ---------- 附件04 2025-10-01阶段快照 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='阶段快照'
hdr=['阶段','客户数(2025-10-01)','占比(%)']
data=[[s, dist_oct[s], round(pct(dist_oct[s],N),1)] for s in STAGES]
data.append(['合计', N, 100.0])
style_sheet(ws,hdr,data,[12,18,10],
 '棉朵BloomBaby · 客户生命周期运营 · 附件04 2025-10-01客户阶段分布快照（系统导出）',
 notes=['口径说明：①本快照由CRM系统按附件03同一套规则在2025-10-01基准日生成；②占比分母=客户总数72；③与2025-11-01快照对比可观察阶段迁移（新客→复购/流失、活跃复购→流失等）。'])
wb.save(os.path.join(ATT,'附件04_2025-10-01阶段分布快照.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 阶段分布与环比
ws = wb.active; ws.title='阶段分布与环比'
hdr=['阶段','2025-10-01客户数','2025-11-01客户数','环比变动','2025-11-01占比(%)']
data=[]
for s in STAGES:
    data.append([s, dist_oct[s], dist_nov[s], dist_nov[s]-dist_oct[s], summary['pct_nov'][s]])
data.append(['合计', N, N, 0, 100.0])
style_sheet(ws,hdr,data,[12,16,16,12,14],
 '棉朵BloomBaby · 2025年11月客户阶段转化监控报告（基准日2025-11-01）',
 notes=['口径说明：①两期快照均按附件03规则LC-001~006判定，仅基准日不同；②占比分母=客户总数72；③环比变动=11-01客户数-10-01客户数，含新客进入与阶段迁移的净效果。'])
# Sheet2 转化漏斗
ws2 = wb.create_sheet('转化漏斗')
hdr2=['指标','数值','口径/分母']
frows=[
 ['观察队列规模(首单2025-08,暴露期≥60天)', f"{summary['cohort_n']}人", '附件02首单日期=2025-08-01~08-31的客户'],
 ['队列内复购客户数(累计订单≥2)', f"{summary['cohort_rep']}人", '截至2025-11-01累计订单数≥2'],
 ['新客→复购转化率', f"{summary['conv_pct']}%", f"{summary['cohort_rep']}/{summary['cohort_n']}，分母=观察队列30人"],
 ['队列内当前阶段分布-活跃复购', f"{cohort_stage['活跃复购']}人", '队列客户当前阶段(LC规则@2025-11-01)'],
 ['队列内当前阶段分布-复购', f"{cohort_stage['复购']}人", '同上'],
 ['队列内当前阶段分布-忠诚', f"{cohort_stage['忠诚']}人", '同上'],
 ['队列内当前阶段分布-新客', f"{cohort_stage['新客']}人", '同上'],
 ['队列内当前阶段分布-流失', f"{cohort_stage['流失']}人", '同上'],
 ['全量复购率(订单≥2客户占比)', f"{summary['repeat_rate']}%", f"{len(repeat_cust)}/{N}，分母=客户总数72"],
 ['人均订单数', f"{summary['avg_orders']}", f"{summary['total_orders']}单/{N}人"],
 ['人均累计GMV(USD)', f"${summary['avg_gmv']:,.2f}", f"${summary['total_gmv']:,.2f}/{N}人"],
]
style_sheet(ws2,hdr2,frows,[40,14,60],
 '棉朵BloomBaby · 2025-08新客队列转化漏斗（转化观察期≥60天）',
 notes=['口径说明：①转化率=队列内订单数≥2客户数÷队列规模；②转化观察队列限定首单2025-08（至基准日暴露期62~92天，均满足LC-007≥60天）；9-10月新客暴露期不完整且样本尚小，本期不纳入转化率分母；③GMV为USD口径累计值。'])
# Sheet3 渠道×阶段
ws3 = wb.create_sheet('渠道阶段分布')
hdr3=['注册渠道','客户数','新客','复购','活跃复购','忠诚','流失','复购+占比(%)']
data=[]
for ch in sorted(ch_stage.keys(), key=lambda c:-ch_total[c]):
    d = ch_stage[ch]
    rep = d['复购']+d['活跃复购']+d['忠诚']
    data.append([ch, ch_total[ch], d['新客'], d['复购'], d['活跃复购'], d['忠诚'], d['流失'],
                 round(pct(rep, ch_total[ch]),1)])
data.append(['合计', N, dist_nov['新客'], dist_nov['复购'], dist_nov['活跃复购'], dist_nov['忠诚'], dist_nov['流失'], summary['repeat_rate']])
style_sheet(ws3,hdr3,data,[16,10,8,8,10,8,8,14],
 '棉朵BloomBaby · 注册渠道×生命周期阶段分布（2025-11-01）',
 notes=['口径说明：①按客户注册渠道统计；②复购+占比=(复购+活跃复购+忠诚)÷该渠道客户数；③渠道间客户数差异大，占比横向比较须注意分母。'])
# Sheet4 客户明细
ws4 = wb.create_sheet('客户明细')
hdr4=['客户ID','注册渠道','站点','订单数','累计GMV(USD)','首单日期','最近下单','距基准天数','阶段(11-01)','阶段(10-01)']
from datetime import timedelta
data=[]
for cid, v in cust_stage.items():
    days = (BASE_DATE - v['last']).days
    data.append([cid, v['reg'], v['site'], v['n'], round(v['gmv'],2), str(v['first']), str(v['last']), days, v['stage'], snap_oct[cid]])
style_sheet(ws4,hdr4,data,[10,16,10,8,13,12,12,11,12,12],
 '棉朵BloomBaby · 客户级阶段判定明细（基准日2025-11-01）',
 notes=['口径说明：①距基准天数=2025-11-01-最近下单日期；②阶段列按LC-001~006判定；③10-01列为附件04快照同口径结果，用于迁移分析。'])
# Sheet5 预警与建议
ws5 = wb.create_sheet('预警与建议')
hdr5=['预警编号','监控指标','阈值规则','实际值','判定','建议动作']
arows=[
 ['T1','2025-08新客队列→复购转化率','≥35%正常/25-35%黄/<25%红(LC-008)',f"{summary['conv_pct']}% ({summary['cohort_rep']}/{summary['cohort_n']})",summary['t1'],
  '黄色关注：对8月新客队列中仍处"新客"阶段的20人发放复购券/第二单权益，跟踪9月 cohort 复购曲线是否改善'],
 ['T2','流失客户占比','<25%正常/25-35%黄/>35%红(LC-009)',f"{summary['pct_nov']['流失']}% ({dist_nov['流失']}/{N})",summary['t2'],
  '正常：流失占比19.4%低于25%阈值；继续监控10月活跃客户向流失迁移速度'],
 ['T3','复购客户占比(订单≥2)','≥45%正常/35-45%黄/<35%红(LC-009)',f"{summary['repeat_rate']}% ({len(repeat_cust)}/{N})",summary['t3'],
  '正常：复购率59.7%高于45%正常线；其中流失客户中曾复购者13人，建议评估流失唤醒活动的投入产出'],
 ['T4','忠诚客户占比','≥12%正常/8-12%黄/<8%红(LC-010)',f"{summary['pct_nov']['忠诚']}% ({dist_nov['忠诚']}/{N})",summary['t4'],
  '黄色关注：忠诚占比8.3%处于8-12%区间；建议对接近忠诚门槛客户（4单或GMV$250-299）推送会员升级计划'],
]
style_sheet(ws5,hdr5,arows,[8,26,44,26,10,60],
 '棉朵BloomBaby · 阶段监控预警判定与建议（阈值见附件03 LC-008~010）',
 notes=['说明：①判定=正常/黄色关注/红色预警；②本期触发黄色关注2项(T1/T4)、红色0项；③建议动作供生命周期运营团队排期参考。'])
wb.save(os.path.join(DEL,'2025年11月客户阶段转化监控报告.xlsx'))

print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
