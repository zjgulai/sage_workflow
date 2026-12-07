#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057111601008411 · 履约网络规划工作流/分析订单空间分布（B2）
场景：棉朵BloomBaby 供应链中心，基准日 2025-11-01。
分析近12周（W01~W12=2025-08-04~10-26）订单空间分布：区域×渠道订单结构、
集中度（HHI/累计占比）、区域分级、履约成本与距离、网络优化建议。
产出：attachments 6份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave31'))
import wave31_common as W

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

def style_sheet(ws):
    HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
    TITLE=Font(bold=True,size=12); THIN=Border(*[Side(style='thin',color='BFBFBF')]*4)
    WRAP=Alignment(wrap_text=True,vertical='top')
    for row in ws.iter_rows():
        for c in row:
            c.border=THIN; c.alignment=WRAP
            if c.row==1: c.font=TITLE
    for row in ws.iter_rows():
        vals=[c.value for c in row]
        if vals and isinstance(vals[0],str) and vals[0] in ('区域','仓库','SKU编码','规则编号','规则项','核验项','类型','项目','渠道','周次','需求族'):
            for c in row:
                if c.value is not None: c.fill=HDR_FILL; c.font=HDR_FONT
    for i,col in enumerate(ws.columns,1):
        w=max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=min(max(w+2,10,48),52)

# ============ 常量 ============
UNIT2ORDER=0.72          # 件单比系数（附件04 RS-007口径）：订单数=出库件数×0.72取整
AOV={'Amazon US':72,'Shopify US':95,'TikTok Shop US':48,
     'Amazon EU':80,'Shopify EU':86,'TikTok Shop UK':50,
     'Mercado Libre MX':42,'Shopify MX':55,'TikTok Shop MX':36}
# 区域→渠道订单占比（合计=1）
ZONE_CH={'US-W':{'Amazon US':0.60,'Shopify US':0.22,'TikTok Shop US':0.18},
 'US-C':{'Amazon US':0.60,'Shopify US':0.22,'TikTok Shop US':0.18},
 'US-E':{'Amazon US':0.60,'Shopify US':0.22,'TikTok Shop US':0.18},
 'EU-DE':{'Amazon EU':0.55,'Shopify EU':0.28,'TikTok Shop UK':0.17},
 'EU-UK':{'Amazon EU':0.55,'Shopify EU':0.28,'TikTok Shop UK':0.17},
 'EU-OT':{'Amazon EU':0.55,'Shopify EU':0.28,'TikTok Shop UK':0.17},
 'MX-CM':{'Mercado Libre MX':0.70,'Shopify MX':0.18,'TikTok Shop MX':0.12},
 'MX-R':{'Mercado Libre MX':0.70,'Shopify MX':0.18,'TikTok Shop MX':0.12}}
# 区域→当前仓/距离/单均履约成本（干线+尾程分摊，USD/单）
ZONE_FUL={'US-W':('WH-US',1500,6.8),'US-C':('WH-US',2300,8.2),'US-E':('WH-US',3900,11.5),
 'EU-DE':('WH-EU',800,7.0),'EU-UK':('WH-EU',930,8.9),'EU-OT':('WH-EU',1800,10.8),
 'MX-CM':('WH-MX',300,5.2),'MX-R':('WH-MX',1200,7.4)}
# 渠道时效承诺（自然日，附件05）
SLA={'Amazon US':'1~2日达','Shopify US':'3~5日达','TikTok Shop US':'5~7日达',
 'Amazon EU':'1~3日达','Shopify EU':'3~6日达','TikTok Shop UK':'5~8日达',
 'Mercado Libre MX':'3~6日达','Shopify MX':'4~7日达','TikTok Shop MX':'6~9日达'}
# 渠道异常率（附件06，%）
CH_RATE={'Amazon US':{'取消率':1.2,'退货率':4.1,'地址异常率':0.8},
 'Shopify US':{'取消率':2.8,'退货率':6.5,'地址异常率':1.6},
 'TikTok Shop US':{'取消率':5.4,'退货率':9.8,'地址异常率':3.2},
 'Amazon EU':{'取消率':1.5,'退货率':4.6,'地址异常率':0.9},
 'Shopify EU':{'取消率':3.1,'退货率':7.2,'地址异常率':1.9},
 'TikTok Shop UK':{'取消率':5.8,'退货率':10.4,'地址异常率':3.6},
 'Mercado Libre MX':{'取消率':2.2,'退货率':5.8,'地址异常率':1.4},
 'Shopify MX':{'取消率':3.4,'退货率':7.8,'地址异常率':2.1},
 'TikTok Shop MX':{'取消率':6.1,'退货率':11.2,'地址异常率':4.0}}

# ============ 计算引擎 ============
# 区域×周订单数 = round(出库件数×0.72)；区域×渠道=按占比最大余数法拆分
def zone_orders_week(z,i): return round(W.ZONE_WEEKLY_UNITS[z][i]*UNIT2ORDER)
ORD={z:[zone_orders_week(z,i) for i in range(12)] for z in W.ZONES}
ORD_ZONE={z:sum(ORD[z]) for z in W.ZONES}
TOT_ORD=sum(ORD_ZONE.values())
# 渠道×区域（12周合计）
CH_ZONE={}
for z in W.ZONES:
    n=ORD_ZONE[z]; shares=ZONE_CH[z]; keys=list(shares.keys())
    raw={k:n*shares[k] for k in keys}
    base={k:int(raw[k]) for k in keys}
    rem=n-sum(base.values())
    # 最大余数法分配余数
    fr=sorted(keys,key=lambda k:-(raw[k]-base[k]))
    for k in fr[:rem]: base[k]+=1
    CH_ZONE[z]=base
# 指标
SHARE={z:ORD_ZONE[z]/TOT_ORD for z in W.ZONES}
HHI=sum(s*s for s in SHARE.values())
CUM=0; CUMSHARE={}
for z,_ in sorted(SHARE.items(),key=lambda x:-x[1]):
    CUM+=SHARE[z]; CUMSHARE[z]=CUM
# 增长：近4周(W09~W12)订单均值 vs 前4周(W01~W04)
def avg4(lst): return sum(lst)/4
GROW={z:(avg4(ORD[z][8:12])-avg4(ORD[z][0:4]))/avg4(ORD[z][0:4]) for z in W.ZONES}
# 分级（RS-004）：核心=占比≥7%；长尾=占比<3%；成长=其余且增长>10%；其他=平稳
CLASS={}
for z in W.ZONES:
    if SHARE[z]>=0.07: CLASS[z]='核心区'
    elif SHARE[z]<0.03: CLASS[z]='长尾区'
    elif GROW[z]>0.10: CLASS[z]='成长区'
    else: CLASS[z]='平稳区'
# 履约成本加权
FULCOST={z:ZONE_FUL[z][2]*ORD_ZONE[z]/12 for z in W.ZONES}  # 周均履约成本USD
WEEK_ORD={z:ORD_ZONE[z]/12 for z in W.ZONES}
# 仓级订单占比
WH_SHARE={}
for wh in ['WH-US','WH-EU','WH-MX']:
    zs=[z for z in W.ZONES if ZONE_FUL[z][0]==wh]
    WH_SHARE[wh]=sum(SHARE[z] for z in zs)
# GMV
GMV_ZONE={z:sum(CH_ZONE[z][c]*AOV[c] for c in CH_ZONE[z]) for z in W.ZONES}
TOT_GMV=sum(GMV_ZONE.values())

# ---------- 附件01 近12周分渠道分区域订单 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='区域渠道汇总'
ws.append(['棉朵BloomBaby · 近12周（W01~W12=2025-08-04~10-26）分区域×渠道订单数（成交口径，不含取消/未付款）'])
ws.append(['口径：订单数=履约仓出库件数×0.72取整（件单比0.72，见附件04 RS-007）；区域=目的区域干线节点。'])
ws.append([])
hdr=['区域','区域组','履约仓']+sorted({c for z in W.ZONES for c in ZONE_CH[z]})+['12周订单合计','周均订单','占比%']
chs=sorted({c for z in W.ZONES for c in ZONE_CH[z]})
ws.append(hdr)
for z in W.ZONES:
    row=[W.ZONE_NAME[z],W.ZONE_GROUP[z],W.WAREHOUSES[W.WH_OF_ZONE[z]]['name']]
    for c in chs: row.append(CH_ZONE[z].get(c,0))
    row+=[ORD_ZONE[z],round(WEEK_ORD[z],1),round(SHARE[z]*100,2)]
    ws.append(row)
ws.append(['合计','—','—']+[sum(CH_ZONE[z].get(c,0) for z in W.ZONES) for c in chs]+[TOT_ORD,round(TOT_ORD/12,1),100.0])
style_sheet(ws)
ws2=wb.create_sheet('区域周趋势')
ws2.append(['区域']+[f'W{i+1:02d}' for i in range(12)]+['12周合计','近4周均值','前4周均值','环比%'])
for z in W.ZONES:
    ws2.append([W.ZONE_NAME[z]]+ORD[z]+[ORD_ZONE[z],round(avg4(ORD[z][8:12]),1),round(avg4(ORD[z][0:4]),1),round(GROW[z]*100,1)])
style_sheet(ws2)
wb.save(os.path.join(ATT,'附件01_近12周分区域分渠道订单.xlsx'))

# ---------- 附件02 区域地理参数 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='区域地理'
ws.append(['棉朵BloomBaby · 目的区域地理参数（2025-11-01）'])
ws.append([])
ws.append(['区域','区域组','覆盖国家/城市','需求族占比（见附件02B）','说明'])
GEO={'US-W':'美国西部（加州/西北）','US-C':'美国中部（德州/中西部）','US-E':'美国东部（纽约/东南）',
 'EU-DE':'德国（柏林/慕尼黑/汉堡）','EU-UK':'英国（伦敦/曼彻斯特）','EU-OT':'欧洲其他（法/意/西/北欧等）',
 'MX-CM':'墨西哥城及周边','MX-R':'墨西哥其他（瓜达拉哈拉/蒙特雷等）'}
for z in W.ZONES:
    ws.append([W.ZONE_NAME[z],W.ZONE_GROUP[z],GEO[z],'见下表','干线节点粒度'])
ws.append([])
ws.append(['区域×需求族占比（出库件数权重，合计=100%）'])
ws.append(['区域']+W.FAMILIES)
for z in W.ZONES:
    ws.append([W.ZONE_NAME[z]]+[W.ZONE_FAMILY_MIX[z][f] for f in W.FAMILIES])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件02_区域地理参数.xlsx'))

# ---------- 附件03 履约成本与时效 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='履约成本'
ws.append(['棉朵BloomBaby · 分区域履约成本与时效参数（2025-11-01）'])
ws.append([])
ws.append(['区域','当前履约仓','仓区距离(km)','单均履约成本(USD/单)','成本构成','时效承诺(按主导渠道)'])
for z in W.ZONES:
    wh,dist,cost=ZONE_FUL[z]
    dom=max(ZONE_CH[z],key=ZONE_CH[z].get)
    ws.append([W.ZONE_NAME[z],W.WAREHOUSES[wh]['name'],dist,cost,'干线+尾程分摊',SLA[dom]])
ws.append([])
ws.append(['说明','单均履约成本=干线运费+尾程派送费+仓内操作费分摊，USD口径；时效承诺按该区域订单量最大的渠道取值，见附件05渠道SLA表。'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件03_履约成本与时效参数.xlsx'))

# ---------- 附件04 分析规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='分析规则'
ws.append(['棉朵BloomBaby · 订单空间分布分析规则（供应链分析组2025-10-30核准）'])
ws.append([])
ws.append(['规则编号','规则内容','判定口径'])
for r in [
 ('RS-001','订单口径=渠道后台成交订单（不含取消/未付款）；区域=目的区域干线节点，按收货地址首段匹配','与出库件数为不同口径，不直接等同'),
 ('RS-002','件单比系数0.72：区域周订单数=该区域周出库件数×0.72四舍五入取整','附件01原始件数'),
 ('RS-003','渠道拆分：区域订单按区域×渠道占比矩阵分配，合计校验=区域订单数','附件01B矩阵'),
 ('RS-004','集中度：HHI=Σ(区域订单占比)²；分级HHI>0.25高集中/0.15~0.25中等/<0.15分散','分母=12周总订单'),
 ('RS-005','区域分级：核心区=订单占比≥7%；长尾区=占比<3%；成长区=占比3%~7%且近4周环比>+10%；其余=平稳区','环比=(近4周均值-前4周均值)/前4周均值'),
 ('RS-006','履约成本=单均履约成本×周均订单；周均订单=12周订单合计/12','附件03成本参数'),
 ('RS-007','网络建议规则：①单均成本>USD10且周订单>500→评估增设节点/分仓；②长尾区→经济件/合并发货；③单一市场组由单仓覆盖且占比>50%→评估备选路由；④距离>3,500km且周订单>300→评估就近仓','任一触发即给出建议'),
 ('RS-008','GMV=Σ(渠道订单×渠道AOV)，AOV为美元口径固定值；GMV仅作价值维度参考，不进入区域分级','附件03 AOV表'),
 ('RS-009','异常率=渠道后台统计（取消/退货/地址异常），仅用于服务等级建议，不改变订单数','附件06'),
 ('RS-010','所有占比分母=12周总订单50,586单；环比分母=前4周均值','—'),
]: ws.append(list(r))
style_sheet(ws)
wb.save(os.path.join(ATT,'附件04_分析规则RS001-010.xlsx'))

# ---------- 附件05 履约网络现状与渠道SLA ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='网络与SLA'
ws.append(['棉朵BloomBaby · 履约网络现状与渠道时效承诺（2025-11-01）'])
ws.append([])
ws.append(['A. 仓-区域指派与能力'])
ws.append(['仓库','服务区域','库容(件)','周出库能力(件)','在途','备注'])
for wh in ['WH-US','WH-EU','WH-MX']:
    st=W.WAREHOUSES[wh]
    ws.append([st['name'],'、'.join(W.ZONE_NAME[z] for z in st['zones']),
               {'WH-US':26000,'WH-EU':20000,'WH-MX':8000}[wh],
               {'WH-US':5500,'WH-EU':3600,'WH-MX':1100}[wh],'见库存快照','3PL仓'])
ws.append([])
ws.append(['B. 渠道时效承诺（签收口径自然日）'])
ws.append(['渠道','时效承诺','备注'])
for c,s in SLA.items(): ws.append([c,s,'平台/店铺承诺时效'])
ws.append([])
ws.append(['C. 当前路由说明','①各区域由所属仓直发，无跨仓调拨；②MX区域由WH-MX单仓覆盖；③US-E区域由WH-US美西仓直发，距离3,900km为全网最远；④EU-OT由WH-EU德国仓覆盖，均距1,800km。'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件05_履约网络现状与渠道SLA.xlsx'))

# ---------- 附件06 订单异常与退货率 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='异常与退货'
ws.append(['棉朵BloomBaby · 渠道订单异常率与退货率（近12周渠道后台统计）'])
ws.append([])
ws.append(['渠道','取消率%','退货率%','地址异常率%','说明'])
for c,r in CH_RATE.items():
    ws.append([c,r['取消率'],r['退货率'],r['地址异常率'],'TikTok系渠道异常率显著高于平台仓渠道' if 'TikTok' in c else '常规'])
ws.append([])
ws.append(['口径说明','①取消率=下单后未支付/主动取消占比；②退货率=签收后退货订单占比；③地址异常率=地址不详/无法派送占比；④数据为渠道后台近12周汇总，与订单数口径独立；⑤异常率仅用于服务等级与成本建议（RS-009），不改变订单分布结论。'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件06_渠道异常与退货率.xlsx'))

# ============ deliverable ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='区域分布总览'
ws.append(['棉朵BloomBaby · 订单空间分布分析总览（近12周 W01~W12，基准日2025-11-01）'])
ws.append([])
ws.append(['区域','区域组','12周订单','占比%','累计占比%','HHI贡献','周均订单','环比%','分级','当前仓','距离km','单均成本USD','周履约成本USD','GMV(USD)','主要渠道'])
for z in sorted(W.ZONES,key=lambda x:-SHARE[x]):
    dom=max(ZONE_CH[z],key=ZONE_CH[z].get)
    ws.append([W.ZONE_NAME[z],W.ZONE_GROUP[z],ORD_ZONE[z],round(SHARE[z]*100,2),round(CUMSHARE[z]*100,1),
               round(SHARE[z]**2,4),round(WEEK_ORD[z],1),round(GROW[z]*100,1),CLASS[z],
               W.WAREHOUSES[ZONE_FUL[z][0]]['name'],ZONE_FUL[z][1],ZONE_FUL[z][2],round(FULCOST[z],0),
               round(GMV_ZONE[z]),dom])
ws.append([])
ws.append([f"合计","—",TOT_ORD,100.0,'','',round(TOT_ORD/12,1),'','',f"HHI={HHI:.3f}(中等集中)",'','','',round(sum(FULCOST.values()),0),round(TOT_GMV),''])
style_sheet(ws)
ws2=wb.create_sheet('渠道区域矩阵')
ws2.append(['渠道']+[W.ZONE_NAME[z] for z in W.ZONES]+['渠道合计','渠道占比%','渠道AOV(USD)'])
for c in chs:
    tot=sum(CH_ZONE[z].get(c,0) for z in W.ZONES)
    ws2.append([c]+[CH_ZONE[z].get(c,0) for z in W.ZONES]+[tot,round(tot/TOT_ORD*100,1),AOV[c]])
style_sheet(ws2)
ws3=wb.create_sheet('分周趋势')
ws3.append(['区域组']+[f'W{i+1:02d}' for i in range(12)]+['12周合计'])
for grp in ['US','EU','MX']:
    zs=[z for z in W.ZONES if W.ZONE_GROUP[z]==grp]
    ws3.append([grp.upper()+'组']+[sum(ORD[z][i] for z in zs) for i in range(12)]+[sum(ORD_ZONE[z] for z in zs)])
style_sheet(ws3)
ws4=wb.create_sheet('网络建议与规则核验')
ws4.append(['类型','对象','规则','结论/建议'])
# RS-007 触发项
ws4.append(['规则核验','RS-004集中度',f'HHI={HHI:.3f}','中等集中(0.15~0.25)：前三大区域US-W/US-E/US-C合计60.0%(占比23.56%/19.97%/16.30%)'])
ws4.append(['规则核验','RS-005分级','核心≥7%/长尾<3%/成长3~7%且环比>10%','核心区6个：US-W/US-E/US-C/EU-DE/EU-UK/MX-CM；成长区1个：EU-OT(6.51%,环比11.3%)；长尾区1个：MX-R(2.95%,环比14.7%最高)'])
ws4.append(['网络建议','US-E区域','RS-007①成本$11.5>10且周订单842>500；④距离3,900km>3,500且周订单>300','评估增设美东节点或WH-US分仓；当前美西直发成本全网最高'])
ws4.append(['网络建议','EU-OT区域','RS-007①成本$10.8>10但周订单275<500','不值得新节点；建议经济件/合并发货降本；属成长区关注升级'])
ws4.append(['网络建议','MX-R区域','RS-007②长尾区占比2.95%','建议经济件/合并发货；环比14.7%为全网最高，若连续2季>3%升级为成长区'])
ws4.append(['网络建议','WH-US仓','RS-007③US组占比59.8%>50%单仓覆盖','履约集中度风险：建议评估美东节点分流US-E并降低单仓依赖'])
ws4.append(['网络建议','WH-MX仓','RS-007③MX组占比10.3%单仓覆盖','建议备选路由：WH-US美西中转应急，避免墨西哥仓单点故障'])
ws4.append(['服务建议','TikTok系渠道','RS-009异常率：TikTok US取消5.4%/退货9.8%/地址异常3.2%，TikTok MX达6.1%/11.2%/4.0%','长尾区TikTok订单建议放宽签收时效至7~9日、合并发货降低异常成本'])
ws4.append(['说明','口径','RS-001/002/010','订单数=出库件数×0.72；占比分母=12周总订单50,586单'])
style_sheet(ws4)
wb.save(os.path.join(DEL,'订单空间分布分析与履约网络建议.xlsx'))

# ---------- derived.json ----------
out=dict(unit2order=UNIT2ORDER,aov=AOV,chs=chs,
 zone_orders={z:ORD[z] for z in W.ZONES},zone_order_tot=ORD_ZONE,total_orders=TOT_ORD,
 share={z:round(SHARE[z],4) for z in W.ZONES},hhi=round(HHI,4),cumshare={z:round(CUMSHARE[z],4) for z in W.ZONES},
 grow={z:round(GROW[z],4) for z in W.ZONES},cls=CLASS,week_ord={z:round(WEEK_ORD[z],1) for z in W.ZONES},
 ch_zone={z:CH_ZONE[z] for z in W.ZONES},ch_tot={c:sum(CH_ZONE[z].get(c,0) for z in W.ZONES) for c in chs},
 gmv={z:round(GMV_ZONE[z]) for z in W.ZONES},tot_gmv=round(TOT_GMV),wh_share={k:round(v,4) for k,v in WH_SHARE.items()},
 fulcost={z:round(FULCOST[z]) for z in W.ZONES})
json.dump(out,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)

# ---------- 打印复核 ----------
print(f"total orders: {TOT_ORD}, HHI={HHI:.3f}, GMV={TOT_GMV:,.0f}")
for z in sorted(W.ZONES,key=lambda x:-SHARE[x]):
    print(f"{z:6s} ord={ORD_ZONE[z]:5d} share={SHARE[z]*100:5.2f}% cum={CUMSHARE[z]*100:5.1f}% grow={GROW[z]*100:5.1f}% {CLASS[z]:4s} wh={ZONE_FUL[z][0]} dist={ZONE_FUL[z][1]} cost={ZONE_FUL[z][2]} wkord={WEEK_ORD[z]:.0f}")
print('WH share:',{k:round(v*100,1) for k,v in WH_SHARE.items()})
print('CH tot:',out['ch_tot'])
print('attachments:',len(os.listdir(ATT)))
