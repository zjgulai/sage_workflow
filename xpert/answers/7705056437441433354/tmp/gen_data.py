#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056437441433354 · 商品可售率管理工作流/监控即时商品可售率
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
世界观：棉朵BloomBaby，双11期间(2025-11-10 18:00轮次)，6渠道×27SKU。
"""
import json, os, math
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for p in (ATT, DEL, TMP): os.makedirs(p, exist_ok=True)

# ============ 1. SKU 主数据（27个，与共享宇宙一致） ============
SKU = [
 ('BB-1000','轻便婴儿车'),('BB-1100','双人折叠婴儿车'),('CS-200','提篮式安全座椅'),('MB-300','新生儿提篮'),
 ('NB-DB01','纸尿裤日用NB'),('NB-DB02','纸尿裤夜用NB+'),('NB-Pull','拉拉裤NB'),('FW-80','婴儿湿巾80抽'),
 ('BF-150','防胀气奶瓶150ml'),('BF-250','防胀气奶瓶250ml'),('FM-02','辅食料理机'),('SC-250','吸管杯250ml'),
 ('BS-4P','婴儿床品4件套'),('CM-90','护脊婴儿床垫90×190'),('MP-60','隔尿床笠60×80'),
 ('BS-300','二类婴儿洗发沐浴'),('CM-50','护臀膏50ml'),('TK-100','早教积木100pcs'),('SW-60','婴儿感统球60cm'),
 ('HT-01','婴儿背带'),('NP-01','婴儿床围护栏'),('TP-02','婴儿体温计额温枪'),('PT-03','恒温水壶1.5L'),
 ('SW-01','防惊跳睡袋'),('BB-Rain','婴儿车雨罩'),('CM-Winter','加厚连体睡衣NB'),('TK-Xmas','圣诞主题积木'),
]
SKU_NAME = dict(SKU)

# ============ 2. 渠道定义 ============
# (渠道, 履约节点, 安全库存阈值, 在售SKU集合)
CHANNELS = [
 ('Amazon US','FBA美西',20, {'BB-1000','BB-1100','CS-200','MB-300','NB-DB01','NB-DB02','NB-Pull','FW-80',
   'BF-150','BF-250','FM-02','SC-250','BS-4P','CM-90','MP-60','BS-300','CM-50','TK-100','SW-60','HT-01',
   'NP-01','TP-02','PT-03','SW-01','BB-Rain','CM-Winter'}),   # 26, 无TK-Xmas
 ('Amazon DE','FBA欧洲',12, {'BB-1000','BB-1100','CS-200','MB-300','NB-DB01','NB-DB02','NB-Pull','FW-80',
   'BF-150','BF-250','FM-02','SC-250','BS-4P','CM-90','MP-60','BS-300','CM-50','TK-100','SW-60','HT-01',
   'NP-01','TP-02','PT-03','SW-01'}),                          # 24, 无TK-Xmas/BB-Rain/CM-Winter
 ('Amazon UK','FBA欧洲',12, {'BB-1000','BB-1100','CS-200','NB-DB01','NB-DB02','NB-Pull','FW-80',
   'BF-150','BF-250','FM-02','SC-250','BS-4P','CM-90','MP-60','BS-300','CM-50','TK-100','HT-01',
   'NP-01','TP-02','PT-03','SW-01'}),                          # 22, 再减MB-300/SW-60
 ('独立站 Shopify US','杭州仓',10, {s for s,_ in SKU}),        # 27全量
 ('TikTok Shop US','FBA美西',8, {'NB-DB01','NB-DB02','NB-Pull','FW-80','BF-150','BF-250','FM-02','SC-250',
   'BS-4P','CM-90','MP-60','BS-300','CM-50','TK-100','TK-Xmas','SW-01','CM-Winter','HT-01'}),  # 18
 ('Mercado Libre MX','墨西哥海外仓',6, {'NB-DB01','NB-DB02','NB-Pull','FW-80','BF-150','BF-250','SC-250',
   'BS-4P','MP-60','BS-300','CM-50','TK-100'}),                 # 12
]
assert [len(c[3]) for c in CHANNELS] == [26,24,22,27,18,12]

# ============ 3. 2025-11-10 18:00 分仓可售库存快照 ============
# 节点 -> {sku: (可售库存 or None=缺失, 采集状态)}
MISS_TIMEOUT='缺失-接口超时'; MISS_FIELD='缺失-字段为空'; OK='正常'
INV = {
 'FBA美西': {'BB-1000':(8,OK),'BB-1100':(180,OK),'CS-200':(22,OK),'MB-300':(9,OK),
   'NB-DB01':(340,OK),'NB-DB02':(300,OK),'NB-Pull':(360,OK),'FW-80':(480,OK),
   'BF-150':(380,OK),'BF-250':(560,OK),'FM-02':(140,OK),'SC-250':(170,OK),
   'BS-4P':(350,OK),'CM-90':(330,OK),'MP-60':(510,OK),'BS-300':(130,OK),'CM-50':(490,OK),
   'TK-100':(25,OK),'SW-60':(0,OK),'HT-01':(430,OK),'NP-01':(510,OK),'TP-02':(None,MISS_TIMEOUT),
   'PT-03':(250,OK),'SW-01':(300,OK),'BB-Rain':(10,OK),'CM-Winter':(280,OK),'TK-Xmas':(30,OK)},
 'FBA欧洲': {'BB-1000':(95,OK),'BB-1100':(370,OK),'CS-200':(180,OK),'MB-300':(None,MISS_FIELD),
   'NB-DB01':(310,OK),'NB-DB02':(270,OK),'NB-Pull':(42,OK),'FW-80':(160,OK),
   'BF-150':(220,OK),'BF-250':(160,OK),'FM-02':(80,OK),'SC-250':(120,OK),
   'BS-4P':(260,OK),'CM-90':(100,OK),'MP-60':(380,OK),'BS-300':(20,OK),'CM-50':(13,OK),
   'TK-100':(9,OK),'SW-60':(45,OK),'HT-01':(270,OK),'NP-01':(290,OK),'TP-02':(360,OK),
   'PT-03':(170,OK),'SW-01':(160,OK),'BB-Rain':(90,OK),'CM-Winter':(260,OK),'TK-Xmas':(80,OK)},
 '杭州仓': {'BB-1000':(120,OK),'BB-1100':(190,OK),'CS-200':(620,OK),'MB-300':(145,OK),
   'NB-DB01':(880,OK),'NB-DB02':(555,OK),'NB-Pull':(265,OK),'FW-80':(735,OK),
   'BF-150':(790,OK),'BF-250':(420,OK),'FM-02':(15,OK),'SC-250':(420,OK),
   'BS-4P':(775,OK),'CM-90':(380,OK),'MP-60':(590,OK),'BS-300':(735,OK),'CM-50':(655,OK),
   'TK-100':(220,OK),'SW-60':(760,OK),'HT-01':(255,OK),'NP-01':(380,OK),'TP-02':(605,OK),
   'PT-03':(350,OK),'SW-01':(400,OK),'BB-Rain':(6,OK),'CM-Winter':(500,OK),'TK-Xmas':(None,MISS_TIMEOUT)},
 '墨西哥海外仓': {'BB-1000':(110,OK),'BB-1100':(80,OK),'CS-200':(60,OK),'MB-300':(95,OK),
   'NB-DB01':(78,OK),'NB-DB02':(4,OK),'NB-Pull':(12,OK),'FW-80':(135,OK),
   'BF-150':(90,OK),'BF-250':(18,OK),'FM-02':(20,OK),'SC-250':(125,OK),
   'BS-4P':(130,OK),'CM-90':(95,OK),'MP-60':(2,OK),'BS-300':(None,MISS_FIELD),'CM-50':(145,OK),
   'TK-100':(5,OK),'SW-60':(4,OK),'HT-01':(115,OK),'NP-01':(95,OK),'TP-02':(65,OK),
   'PT-03':(70,OK),'SW-01':(30,OK),'BB-Rain':(70,OK),'CM-Winter':(50,OK),'TK-Xmas':(40,OK)},
}
NODES = ['FBA美西','FBA欧洲','杭州仓','墨西哥海外仓']

# 刊登健康：仅设计抑制项非正常
SUPPRESS = {('Amazon US','HT-01'):'被抑制-主图不合规',
            ('Amazon DE','BS-300'):'被抑制-图片素材',
            ('独立站 Shopify US','TK-100'):'被抑制-促销配置异常',
            ('Mercado Libre MX','BS-4P'):'被抑制-西语文案缺失'}

# ============ 4. 历史可售率（前3轮） ============
HIST = {  # channel -> [(轮次, 可售SKU数, 在售SKU数)]
 'Amazon US':      [('2025-11-09 18:00',22,26),('2025-11-10 06:00',21,26),('2025-11-10 18:00',20,26)],
 'Amazon DE':      [('2025-11-09 18:00',23,24),('2025-11-10 06:00',22,24),('2025-11-10 18:00',21,24)],
 'Amazon UK':      [('2025-11-09 18:00',22,22),('2025-11-10 06:00',21,22),('2025-11-10 18:00',21,22)],
 '独立站 Shopify US':[('2025-11-09 18:00',26,27),('2025-11-10 06:00',25,27),('2025-11-10 18:00',24,27)],
 'TikTok Shop US': [('2025-11-09 18:00',18,18),('2025-11-10 06:00',18,18),('2025-11-10 18:00',18,18)],
 'Mercado Libre MX':[('2025-11-09 18:00',9,12),('2025-11-10 06:00',8,12),('2025-11-10 18:00',7,12)],
}

# ============ 5. 可售判定引擎（AV-001~007） ============
def listing_status(ch, sku, listed):
    if sku in listed: return '在售'
    if sku=='TK-Xmas' and ch in ('Amazon US','Amazon DE','Amazon UK'): return '审核中'
    if sku in ('SW-60','MB-300') and ch=='Amazon UK': return '已下架'
    if ch=='独立站 Shopify US': return '未上架'
    return '未上架'

def judge(ch_name, node, thr, listed):
    """返回该渠道全部判定行 + 汇总"""
    rows=[]; avail=0; fail_reasons={}
    for sku,_ in SKU:
        st = listing_status(ch_name, sku, listed)
        if st!='在售':
            rows.append(dict(ch=ch_name,sku=sku,node=node,listed=st,stock=None,thr=thr,
                             health='—',collect='—',verdict='不计入',reason='非在售状态不计入口径'))
            continue
        qty,collect = INV[node][sku]
        health = SUPPRESS.get((ch_name,sku),'正常')
        if collect!=OK:
            verdict='不可售'; reason=collect; fail_reasons[collect]=fail_reasons.get(collect,0)+1
        elif health!='正常':
            verdict='不可售'; reason=health; fail_reasons[health]=fail_reasons.get(health,0)+1
        elif qty is not None and qty>=thr:
            verdict='可售'; reason=''; avail+=1
        else:
            verdict='不可售'; reason=f'库存{qty}<{thr}'; fail_reasons['库存低于安全库存']=fail_reasons.get('库存低于安全库存',0)+1
        rows.append(dict(ch=ch_name,sku=sku,node=node,listed=st,stock=qty,thr=thr,
                         health=health,collect=collect,verdict=verdict,reason=reason))
    total=len(listed)
    rate=round(avail/total*100,1) if total else 0
    return rows, dict(ch=ch_name,node=node,total=total,avail=avail,rate=rate,fail_reasons=fail_reasons)

ALL_ROWS=[]; SUMMARY=[]
for ch_name,node,thr,listed in CHANNELS:
    rows,summ = judge(ch_name,node,thr,listed)
    ALL_ROWS += rows; SUMMARY.append(summ)

def alert_level(rate):
    if rate>=98: return '正常'
    if rate>=95: return '关注'
    if rate>=85: return '预警'
    return '严重'
for s in SUMMARY: s['level']=alert_level(s['rate'])

print('== 可售率汇总(2025-11-10 18:00) ==')
for s in SUMMARY:
    print(f"{s['ch']:20s} 在售{s['total']:2d} 可售{s['avail']:2d} 不可售{s['total']-s['avail']} 可售率{s['rate']}% {s['level']} {s['fail_reasons']}")

# ============ 6. xlsx 生成 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')

def style_sheet(ws,headers,data,widths,title,notes=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.0'
            elif isinstance(v,int) and j>1: c.number_format='#,##0'
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# ---------- 附件01 渠道在售目录与刊登状态 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='在售目录'
hdr=['渠道','SKU编码','商品名称','在售状态','履约节点','刊登健康','安全库存阈值(件)','口径说明']
data=[]
for ch_name,node,thr,listed in CHANNELS:
    for sku,nm in SKU:
        st=listing_status(ch_name,sku,listed)
        health = SUPPRESS.get((ch_name,sku),'正常') if st=='在售' else '—'
        note=''
        if st=='审核中': note='新品TK-Xmas北美站点刊登审核中'
        elif st=='已下架': note='英国站已下架(清库/停采SKU不再接受新订单)'
        elif st=='未上架': note='该渠道未上架此SKU'
        data.append([ch_name,sku,nm,st,node,health,thr if st=='在售' else '—',note])
style_sheet(ws,hdr,data,[20,10,20,10,14,20,15,36],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件01 渠道在售目录与刊登状态（快照2025-11-10）',
 notes=['口径说明：①在售状态=在售/审核中/已下架/未上架；可售率分母仅含"在售"状态SKU(AV-001)；②履约节点决定库存取数来源；③刊登健康=正常/被抑制-*，被抑制SKU即使有库存也判不可售(AV-001③)；④安全库存阈值为该渠道单SKU最低可售库存件数；⑤TK-Xmas为2025-10-15上架新品，Amazon三站点仍在刊登审核中。'])
wb.save(os.path.join(ATT,'附件01_渠道在售目录与刊登状态.xlsx'))

# ---------- 附件02 分仓可售库存快照 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='库存快照'
hdr=['SKU编码','商品名称','FBA美西可售(件)','FBA欧洲可售(件)','杭州仓可售(件)','墨西哥海外仓可售(件)','快照时间','数据说明']
data=[]
for sku,nm in SKU:
    row=[sku,nm]
    for node in NODES:
        q,c=INV[node][sku]
        row.append(q if q is not None else '—')
    row+=['2025-11-10 18:00','']
    # 数据说明列：标注缺失
    miss=[f'{n}:{INV[n][sku][1]}' for n in NODES if INV[n][sku][0] is None]
    row[-1]=';'.join(miss) if miss else '采集正常'
    data.append(row)
style_sheet(ws,hdr,data,[10,20,13,13,13,16,18,40],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件02 分仓可售库存快照（2025-11-10 18:00，双11首日大促）',
 notes=['口径说明：①可售库存=该仓库当前可用于销售的实物件数(不含不可售/冻结/已下单未发)；②"—"表示该轮采集缺失，采集状态见末列；③采集缺失SKU按AV-003保守口径判不可售并计入分母；④同一节点库存被多个渠道共享(如FBA美西同时支撑Amazon US与TikTok Shop US)，各渠道按自身安全库存阈值判定。'])
wb.save(os.path.join(ATT,'附件02_分仓可售库存快照.xlsx'))

# ---------- 附件03 监控历史 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='可售率历史'
hdr=['监控轮次','渠道','在售SKU数','可售SKU数','不可售SKU数','可售率(%)','预警级别','环比前轮(pp)']
data=[]
for ch_name,_,_,_ in CHANNELS:
    prev=None
    for rnd,avail,total in HIST[ch_name]:
        un=total-avail; rate=round(avail/total*100,1)
        delta='' if prev is None else f"{rate-prev:+.1f}"
        data.append([rnd,ch_name,total,avail,un,rate,alert_level(rate),delta])
        prev=rate
style_sheet(ws,hdr,data,[20,20,11,11,12,11,10,12],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件03 近3轮可售率监控历史（双11期间每12小时一轮）',
 notes=['口径说明：①可售率=可售SKU数÷在售SKU数×100%(AV-001)；②预警级别按AV-004：≥98%正常、95-98%关注、85-95%预警、<85%严重；③环比前轮=本轮可售率-前轮可售率(百分点)；④本表为历史趋势参考，判定与报告以2025-11-10 18:00轮次(附件01/02)为准。'])
wb.save(os.path.join(ATT,'附件03_可售率监控历史.xlsx'))

# ---------- 附件04 规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='可售率规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['AV-001','可售率口径','分渠道可售率=该渠道"可售SKU数"÷"在售SKU数"×100%。在售SKU=附件01在售状态=在售的SKU；可售SKU须同时满足：①履约节点可售库存≥该渠道安全库存阈值；②刊登健康=正常(未被抑制)；③采集状态=正常。任一不满足即判不可售'],
 ['AV-002','安全库存阈值','各渠道阈值(件)：Amazon US=20、Amazon DE=12、Amazon UK=12、独立站=10、TikTok Shop US=8、Mercado Libre MX=6；阈值为该渠道单SKU最低可售库存，低于阈值即不可售(含库存=0)'],
 ['AV-003','数据缺失处理','采集缺失(接口超时/字段为空)的SKU×节点按保守口径判不可售：计入在售分母、不计入可售分子，并在报告"数据质量"页单列缺失清单'],
 ['AV-004','预警分级','可售率≥98%→正常；95%≤可售率<98%→关注；85%≤可售率<95%→预警；<85%→严重。分级按渠道各自可售率判定，不按缺货SKU数'],
 ['AV-005','监控轮次','双11期间(2025-11-08~11-21)每12小时一轮；本报告为2025-11-10 18:00轮次，数据以附件02快照为准'],
 ['AV-006','不可售原因归类','不可售SKU按首要原因归类，优先级：采集缺失>刊登抑制>库存低于安全库存；一SKU多因时只计首要原因，其他原因在备注列说明'],
 ['AV-007','行动时限','严重(<85%)→4小时内启动补货/止损并上报商品中心；预警(85-95%)→24小时内给出处置方案；关注(95-98%)→48小时观察并列入下轮重点监控；正常→例行记录'],
]
style_sheet(ws,hdr,rules,[10,16,110],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件04 可售率监控规则与预警口径（2025-11-10版）',
 notes=['说明：AV-001~007为本轮可售率核算与预警分级的唯一依据；阈值与分级边界为硬约束。'])
ws2=wb.create_sheet('渠道参数')
svc=[['渠道','履约节点','安全库存阈值(件)','在售SKU数(附件01)','监控频率'],
     ['Amazon US','FBA美西','20','26','12小时'],['Amazon DE','FBA欧洲','12','23','12小时'],
     ['Amazon UK','FBA欧洲','12','21','12小时'],['独立站 Shopify US','杭州仓','10','27','12小时'],
     ['TikTok Shop US','FBA美西','8','18','12小时'],['Mercado Libre MX','墨西哥海外仓','6','12','12小时'],
     ['预警分级','≥98正常/95-98关注/85-95预警/<85严重','AV-004','—','—'],
     ['行动时限','严重4h/预警24h/关注48h','AV-007','—','—']]
style_sheet(ws2,['参数','取值','依据','备注'],svc,[24,52,10,20],'棉朵BloomBaby · 渠道参数与预警阈值')
wb.save(os.path.join(ATT,'附件04_可售率监控规则与预警口径.xlsx'))

# ---------- deliverable ----------
wb=openpyxl.Workbook()
# Sheet1 总览
ws=wb.active; ws.title='可售率总览'
hdr=['渠道','履约节点','在售SKU数','可售SKU数','不可售SKU数','可售率(%)','预警级别','主要不可售原因','环比06:00轮(pp)','行动时限']
name_node={c[0]:c[1] for c in CHANNELS}
data=[]
for s in SUMMARY:
    hist=dict((r[0],(r[1],r[2])) for r in HIST[s['ch']])
    prev_rate=round(hist['2025-11-10 06:00'][0]/hist['2025-11-10 06:00'][1]*100,1)
    reasons='、'.join(f'{k}×{v}' for k,v in s['fail_reasons'].items()) or '—'
    sla={'严重':'4小时内','预警':'24小时内','关注':'48小时观察','正常':'例行'}[s['level']]
    data.append([s['ch'],s['node'],s['total'],s['avail'],s['total']-s['avail'],s['rate'],s['level'],reasons,f"{s['rate']-prev_rate:+.1f}",sla])
style_sheet(ws,hdr,data,[20,13,10,10,11,10,9,44,13,12],
 '棉朵BloomBaby · 双11即时商品可售率监控报告（2025-11-10 18:00轮次，口径AV-001~007）',
 notes=['口径说明：①可售率=可售SKU数÷在售SKU数×100%(AV-001)；②不可售原因按AV-006首要原因归类；③环比=本轮-06:00轮可售率(百分点)；④预警级别与行动时限按AV-004/AV-007。'])
# Sheet2 SKU级判定明细
ws2=wb.create_sheet('SKU级判定明细')
hdr2=['渠道','SKU编码','商品名称','在售状态','履约节点','节点可售库存(件)','安全库存阈值(件)','刊登健康','采集状态','判定','不可售原因']
data=[]
for r in ALL_ROWS:
    if r['listed']!='在售':
        data.append([r['ch'],r['sku'],SKU_NAME[r['sku']],r['listed'],r['node'],'—','—','—','—','不计入','非在售状态'])
    else:
        data.append([r['ch'],r['sku'],SKU_NAME[r['sku']],'在售',r['node'],
                     r['stock'] if r['stock'] is not None else '—',r['thr'],r['health'],r['collect'],r['verdict'],r['reason'] or '—'])
style_sheet(ws2,hdr2,data,[20,10,20,9,14,14,13,20,14,9,26],
 '棉朵BloomBaby · SKU级可售判定明细（129条在售记录+33条非在售状态行）',
 notes=['口径说明：判定=可售/不可售；不可售原因按AV-006首要原因（采集缺失>刊登抑制>库存不足）；非在售状态行仅供完整性核对，不计入口径。'])
# Sheet3 预警与行动
ws3=wb.create_sheet('预警与行动清单')
hdr3=['渠道','预警级别','可售率(%)','核心问题','行动建议','责任方','时限']
actions={
 'Amazon US':('FBA美西4个SKU断货+HT-01刊登被抑制+TP-02采集缺失','①SW-60/MB-300/BB-1000/BB-Rain启动加急补货或调拨；②HT-01更换主图重提；③TP-02重试采集接口','库存运营+商品中心','4小时内'),
 'Amazon DE':('MB-300采集缺失+BS-300刊登被抑制+TK-100库存9<12','①补采MB-300欧洲仓库存并修复采集；②BS-300替换图片素材；③TK-100欧洲仓补货至≥12件','欧洲站运营+供应链','24小时内'),
 'Amazon UK':('TK-100库存9<12临界','TK-100英国仓补货至≥12件，维持关注','欧洲站运营','48小时观察'),
 '独立站 Shopify US':('TK-Xmas采集缺失+BB-Rain库存6<10+TK-100刊登被抑制','①修复TK-Xmas采集；②BB-Rain补货或下架清仓；③TK-100修复促销价配置','独立站运营+供应链','24小时内'),
 'TikTok Shop US':('无不可售SKU','维持现状，下轮继续监控','TikTok运营','例行'),
 'Mercado Libre MX':('墨西哥仓5个SKU不可售(缺货3/缺失1/抑制1)','①墨西哥仓紧急补货NB-DB02/MP-60/TK-100；②重采BS-300；③BS-4P补西语文案；评估是否缩减在售目录','拉美站运营+供应链','4小时内'),
}
data=[]
for s in SUMMARY:
    a=actions[s['ch']]
    data.append([s['ch'],s['level'],s['rate'],a[0],a[1],a[2],a[3]])
style_sheet(ws3,hdr3,data,[20,9,10,56,52,16,10],
 '棉朵BloomBaby · 预警分级与行动清单（AV-007时限）',
 notes=['说明：行动建议为本轮监控输出，供运营执行；严重级渠道(Amazon US、Mercado Libre MX)须4小时内响应。'])
# Sheet4 数据质量
ws4=wb.create_sheet('数据质量与口径')
hdr4=['节点','SKU编码','商品名称','采集状态','影响渠道','影响说明']
data=[]
for node in NODES:
    for sku,_ in SKU:
        q,c=INV[node][sku]
        if q is None:
            affected=[ch for ch,nd,thr,ls in CHANNELS if nd==node and sku in ls]
            data.append([node,sku,SKU_NAME[sku],c,'、'.join(affected),'按AV-003保守口径判不可售(计分母不计分子)'])
style_sheet(ws4,hdr4,data,[14,10,20,14,30,44],
 '棉朵BloomBaby · 采集缺失清单与口径说明（AV-003）',
 notes=['口径说明：共4条采集缺失(FBA美西TP-02接口超时、FBA欧洲MB-300字段为空、杭州仓TK-Xmas接口超时、墨西哥仓BS-300字段为空)；缺失SKU按保守口径计入分母。'])
wb.save(os.path.join(DEL,'双11即时商品可售率监控报告.xlsx'))

# ---------- derived.json ----------
derived=dict(
 sku=[dict(sku=s,nm=n) for s,n in SKU],
 channels=[dict(ch=c[0],node=c[1],thr=c[2],n_total=len(c[3])) for c in CHANNELS],
 summary=[dict(ch=s['ch'],node=s['node'],total=s['total'],avail=s['avail'],unavail=s['total']-s['avail'],
               rate=s['rate'],level=s['level'],fail=s['fail_reasons']) for s in SUMMARY],
 hist={k:[list(x) for x in v] for k,v in HIST.items()},
 missing=[dict(node=n,sku=s,nm=SKU_NAME[s],collect=INV[n][s][1],
               affected=[c[0] for c in CHANNELS if c[1]==n and s in c[3]]) for n in NODES for s,_ in SKU if INV[n][s][0] is None],
 detail=[{k:(v if not isinstance(v,set) else sorted(v)) for k,v in r.items()} for r in ALL_ROWS],
)
json.dump(derived,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
