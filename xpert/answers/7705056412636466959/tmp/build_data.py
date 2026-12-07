#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056412636466959 · 履约网络规划工作流/预测区域履约需求（B2）
场景：棉朵BloomBaby 供应链中心，基准日 2025-11-01。
为 Q4+年货节（预测周期2025-11-03~2026-02-01，13周）做区域履约需求预测，
输出分仓（WH-US/WH-EU/WH-MX）补货计划、安全库存、分批到仓与下单窗口。
产出：attachments 6份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, math
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from datetime import date, timedelta

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
BASE_DATE = date(2025,11,1)   # 基准日
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave31'))
import wave31_common as W

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ xlsx 样式 ============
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
        if vals and isinstance(vals[0],str) and vals[0] in ('区域','仓库','SKU编码','规则编号','规则项','核验项','类型','项目','周次'):
            for c in row:
                if c.value is not None: c.fill=HDR_FILL; c.font=HDR_FONT
    for i,col in enumerate(ws.columns,1):
        w=max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=min(max(w+2,10),50)

# ============ 预测参数（与附件04/05/06 一致） ============
HORIZON_START=date(2025,11,3); HORIZON_WEEKS=13
F_WEEKS=[HORIZON_START+timedelta(days=7*i) for i in range(HORIZON_WEEKS)]
F_LABELS=[f'F{i+1:02d}' for i in range(HORIZON_WEEKS)]
BASE4=list(range(8,12))   # 近4周 W09~W12 下标
Z_COEF=1.65               # 安全库存服务水平系数（95%）
LEAD_WEEKS={'WH-US':5,'WH-EU':6,'WH-MX':7}   # 海运补货周期（周），附件06
# 季节指数（区域组×月份）
SEASONAL={'US':{11:1.22,12:1.30,1:1.02},'EU':{11:1.10,12:1.32,1:0.92},'MX':{11:1.05,12:1.18,1:1.22}}
# 大促周 uplift（区域组×预测周序号）
PROMO={('US',2):1.15,('US',3):1.15,('EU',2):1.08,('EU',3):1.08,('MX',2):1.03,('MX',3):1.03,
      ('US',5):1.18,('EU',5):1.22,('MX',5):1.05,
      ('US',7):1.20,('US',8):1.20,('EU',7):1.30,('EU',8):1.30,('MX',7):1.12,('MX',8):1.12,
      ('US',11):1.08,('US',12):1.08,('US',13):1.08,('EU',11):0.98,('EU',12):0.98,('EU',13):0.98,
      ('MX',11):1.18,('MX',12):1.18,('MX',13):1.18}
# 分仓现状（附件03）
WH_STOCK={
 'WH-US':dict(current=18500,intransit=3200,eta='F01~F03',cap_units=26000,cap_weekly=5500),
 'WH-EU':dict(current=12800,intransit=2100,eta='F01~F02',cap_units=20000,cap_weekly=3600),
 'WH-MX':dict(current=4600, intransit=900, eta='F02',    cap_units=8000, cap_weekly=1100),
}
HZ_SRC='杭州仓（补货源）'

# ============ 计算引擎 ============
def base_weekly(zone): return sum(W.ZONE_WEEKLY_UNITS[zone][i] for i in BASE4)/4
def wh_zones(wh): return [z for z in W.ZONES if W.WH_OF_ZONE[z]==wh]
def wh_base(wh): return sum(base_weekly(z) for z in wh_zones(wh))
def wh_hist_weekly(wh):
    zs=wh_zones(wh); return [sum(W.ZONE_WEEKLY_UNITS[z][i] for z in zs) for i in range(12)]
def month_of(d): return d.month

# 区域×预测周 forecast
FC={}   # (zone, fidx) -> units
for z in W.ZONES:
    grp=W.ZONE_GROUP[z]; b=base_weekly(z)
    for i,d in enumerate(F_WEEKS):
        m=month_of(d); seas=SEASONAL[grp][m]; promo=PROMO.get((grp,i+1),1.0)
        FC[(z,i+1)]=round(b*seas*promo)
# 仓级周预测
WH_FC={wh:[sum(FC[(z,i)] for z in wh_zones(wh)) for i in range(1,HORIZON_WEEKS+1)] for wh in WH_STOCK}
WH_HIST={wh:wh_hist_weekly(wh) for wh in WH_STOCK}
WH_SIGMA={wh:W.stdev(WH_HIST[wh]) for wh in WH_STOCK}
WH_SS={wh:round(Z_COEF*WH_SIGMA[wh]*math.sqrt(LEAD_WEEKS[wh])) for wh in WH_STOCK}
WH_DEMAND={wh:sum(WH_FC[wh]) for wh in WH_STOCK}
WH_AVAIL={wh:WH_STOCK[wh]['current']+WH_STOCK[wh]['intransit'] for wh in WH_STOCK}
WH_REQ={wh:max(0,WH_DEMAND[wh]+WH_SS[wh]-WH_AVAIL[wh]) for wh in WH_STOCK}
WH_PEAK={wh:max(range(1,HORIZON_WEEKS+1),key=lambda i:WH_FC[wh][i-1]) for wh in WH_STOCK}
WH_PEAK_UNITS={wh:WH_FC[wh][WH_PEAK[wh]-1] for wh in WH_STOCK}
# 覆盖周数：累计需求≤可用的最后一周（0=期初即缺口）
WH_COVER={}; WH_CUM={}
for wh in WH_STOCK:
    cum=0; cov=0
    for i,u in enumerate(WH_FC[wh],1):
        cum+=u
        if cum<=WH_AVAIL[wh]: cov=i
    WH_COVER[wh]=cov
# 海运首批到仓周：下单日(基准日)+L周 自然日所在预测周
AIR_DAYS=14  # 空运应急通道下单→到仓自然日（附件06）
WH_ORDER={}
for wh in WH_STOCK:
    sea_arr=BASE_DATE+timedelta(days=7*LEAD_WEEKS[wh])
    sea_arr_w=max(1,min(HORIZON_WEEKS,(sea_arr-HORIZON_START).days//7+1))
    peak_start=F_WEEKS[WH_PEAK[wh]-1]
    latest=peak_start-timedelta(days=7*LEAD_WEEKS[wh])
    days_left=(latest-BASE_DATE).days
    # 缺口：海运到仓周末仍存在累计缺口 → 首批须空运
    cum=0; deficit=0
    for i,u in enumerate(WH_FC[wh],1):
        cum+=u
        if i==sea_arr_w: deficit=max(0,cum-WH_AVAIL[wh]); break
    gap = WH_COVER[wh] < sea_arr_w and deficit>0
    air_qty = deficit if gap else 0
    # 覆盖周结束日 = F_WEEKS[cover-1]+6天；空运下单截止=覆盖周结束日-14自然日
    air_deadline = (F_WEEKS[WH_COVER[wh]-1]+timedelta(days=6-AIR_DAYS)).isoformat() if gap else None
    air_days_left = (date.fromisoformat(air_deadline)-BASE_DATE).days if gap else None
    WH_ORDER[wh]=dict(sea_arr=sea_arr.isoformat(),sea_arr_w=sea_arr_w,peak_start=peak_start.isoformat(),
        latest=latest.isoformat(),days_left=days_left,
        status=('已逾期' if days_left<0 else ('紧窗口' if days_left<=10 else '正常')),
        cover=WH_COVER[wh],gap=gap,deficit=deficit,air_qty=air_qty,
        air_deadline=air_deadline,air_days_left=air_days_left,
        air_status=('已逾期' if (air_days_left is not None and air_days_left<0) else ('紧窗口' if (air_days_left is not None and air_days_left<=10) else ('正常' if gap else '—'))))
# 分批到仓：海运部分=总需求-空运首批；每批≤库容余量
WH_SPARE={wh:max(0,WH_STOCK[wh]['cap_units']-WH_AVAIL[wh]) for wh in WH_STOCK}
WH_SEA_REQ={wh:max(0,WH_REQ[wh]-WH_ORDER[wh]['air_qty']) for wh in WH_STOCK}
WH_BATCH={wh:(math.ceil(WH_SEA_REQ[wh]/WH_SPARE[wh]) if WH_SPARE[wh]>0 else (1 if WH_SEA_REQ[wh]>0 else 0)) for wh in WH_STOCK}
# 近4周需求覆盖校验（F01~F04）
WH_NEAR={wh:sum(WH_FC[wh][:4]) for wh in WH_STOCK}
WH_FLAGS={}
for wh in WH_STOCK:
    f=[]
    over_weeks=[i for i in range(1,HORIZON_WEEKS+1) if WH_FC[wh][i-1]>WH_STOCK[wh]['cap_weekly']]
    if over_weeks: f.append(f"周出库超配周：{'/'.join('F%02d'%i for i in over_weeks)}(峰值F{WH_PEAK[wh]}={WH_PEAK_UNITS[wh]}件>能力{WH_STOCK[wh]['cap_weekly']}件)")
    o=WH_ORDER[wh]
    if o['gap']: f.append(f"海运到仓前缺口：F{o['cover']+1:02d}周末累计缺口{o['deficit']}件→首批空运{o['air_qty']}件")
    if o['status']=='已逾期': f.append('海运下单窗口已逾期')
    if o['status']=='紧窗口': f.append(f"海运下单窗口{o['days_left']}天")
    if o['gap'] and o['air_status']=='紧窗口': f.append(f"空运下单窗口{o['air_days_left']}天")
    if o['gap'] and o['air_status']=='已逾期': f.append('空运下单窗口已逾期')
    WH_FLAGS[wh]=f
# 区域平均件重/体积（族占比加权）
ZONE_AVG_WT={z:round(sum(W.ZONE_FAMILY_MIX[z][f]*W.FAM_WT[f] for f in W.FAMILIES),3) for z in W.ZONES}
ZONE_AVG_VOL={z:round(sum(W.ZONE_FAMILY_MIX[z][f]*W.FAM_VOL[f] for f in W.FAMILIES),4) for z in W.ZONES}

# ---------- 附件01 近12周分区域出库件数 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='区域周出库'
ws.append(['棉朵BloomBaby · 近12周分区域出库件数（W01~W12=2025-08-04~10-26，履约仓出库口径）'])
ws.append(['说明：件数=履约仓实际出库件数（签收口径）；区域=目的区域（干线节点），与渠道无关。'])
ws.append([])
hdr=['区域','区域组','履约仓']+[f'W{i+1:02d}' for i in range(12)]+['12周合计','近4周周均(W09~W12)','周环比趋势']
ws.append(hdr)
for z in W.ZONES:
    tot=sum(W.ZONE_WEEKLY_UNITS[z]); avg4=base_weekly(z)
    trend='上升' if W.ZONE_WEEKLY_UNITS[z][-1]>W.ZONE_WEEKLY_UNITS[z][0] else '平稳'
    ws.append([W.ZONE_NAME[z],W.ZONE_GROUP[z],W.WAREHOUSES[W.WH_OF_ZONE[z]]['name']]+W.ZONE_WEEKLY_UNITS[z]+[tot,round(avg4,1),trend])
ws.append([])
ws.append(['合计','—','—']+[W.zone_week_total(i) for i in range(12)]+[sum(W.zone_week_total(i) for i in range(12)),'',''])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件01_近12周分区域出库件数.xlsx'))

# ---------- 附件02 SKU族结构与仓容参数 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='SKU族与仓容'
ws.append(['棉朵BloomBaby · 需求族结构与仓容参数（2025-11-01）'])
ws.append([])
ws.append(['A. 需求族定义与物理属性'])
ws.append(['需求族','包含SKU','族级平均件重(kg)','族级平均单件体积(m³)','说明'])
fam_skus={}
for k,v in W.FAMILY.items(): fam_skus.setdefault(v,[]).append(k)
for f in W.FAMILIES:
    ws.append([f,'、'.join(fam_skus[f]),W.FAM_WT[f],W.FAM_VOL[f],'SKU总表2025-10-31口径'])
ws.append([])
ws.append(['B. 区域×需求族占比（出库件数权重，合计=100%）'])
ws.append(['区域']+W.FAMILIES)
for z in W.ZONES:
    ws.append([W.ZONE_NAME[z]]+[W.ZONE_FAMILY_MIX[z][f] for f in W.FAMILIES])
ws.append([])
ws.append(['C. 区域平均件重/体积（族占比加权，供入库重量与CBM估算）'])
ws.append(['区域','平均件重(kg/件)','平均单件体积(m³/件)'])
for z in W.ZONES:
    ws.append([W.ZONE_NAME[z],ZONE_AVG_WT[z],ZONE_AVG_VOL[z]])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件02_SKU族结构与仓容参数.xlsx'))

# ---------- 附件03 分仓库存与容量 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='分仓现状'
ws.append(['棉朵BloomBaby · 分仓库存与容量现状（2025-11-01快照）'])
ws.append([])
ws.append(['仓库','服务区域','当前可用库存(件)','在途库存(件)','在途ETA','库容上限(件)','周出库能力(件/周)','备注'])
for wh in ['WH-US','WH-EU','WH-MX']:
    st=WH_STOCK[wh]
    ws.append([W.WAREHOUSES[wh]['name'], '、'.join(W.ZONE_NAME[z] for z in W.WAREHOUSES[wh]['zones']),
               st['current'],st['intransit'],st['eta'],st['cap_units'],st['cap_weekly'],
               '3PL仓' if wh!='WH-MX' else '墨西哥城3PL'])
ws.append([])
ws.append(['补货源','杭州仓（中国）','—','—','—','—','—','海运补货唯一来源；空运为应急通道'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件03_分仓库存与容量.xlsx'))

# ---------- 附件04 预测规则与安全库存公式 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='预测规则'
ws.append(['棉朵BloomBaby · 区域履约需求预测规则（供应链计划部2025-10-30核准）'])
ws.append([])
ws.append(['规则编号','规则内容','判定口径'])
for r in [
 ('FC-001','预测基线=该区域近4周（W09~W12）周均出库件数','附件01数据'),
 ('FC-002','预测周需求=基线×季节指数[区域组×月份]×大促系数[区域组×周次]；季节指数US:11月1.22/12月1.30/1月1.02，EU:1.10/1.32/0.92，MX:1.05/1.18/1.22；大促系数见附件05','预测周期F01~F13=2025-11-03~2026-02-01共13周'),
 ('FC-003','预测结果四舍五入取整到件','—'),
 ('FC-004','安全库存=1.65×周需求标准差(样本标准差,n-1)×√海运周期周数；海运周期WH-US=5周/WH-EU=6周/WH-MX=7周','周需求标准差取附件01该仓12周历史周出库'),
 ('FC-005','仓级需求=该仓服务区域预测件数合计；仓级可用=期初库存+在途（在途ETA均在预测周期内，全额计入）','—'),
 ('FC-006','建议补货量=max(0,仓级13周需求+安全库存-可用)；覆盖周数=累计需求≤可用的最后一周；海运首批到仓日=基准日+海运周期(自然日)，若其所在周末仍有累计缺口(>0)→该缺口周须由空运首批覆盖','空运首批=下单日+14自然日到仓，运费+40%'),
 ('FC-007','空运首批量=海运到仓周末累计缺口(=当周末累计需求-可用)；海运补货量=建议补货量-空运首批量；分批到仓批数=ceil(海运补货量/库容余量)，库容余量=库容上限-期初-在途','库容余量为每批到仓上限'),
 ('FC-008','下单窗口：海运=峰值周开始日-海运周期(自然周)；空运=覆盖周结束日-14自然日；与基准日2025-11-01比较，<0已逾期、≤10天紧窗口、>10天正常','峰值周=13周预测件数最大周'),
 ('FC-009','约束校验：①任一预测周>周出库能力→超配标注；②覆盖周数<海运到仓周→缺口标注并触发空运；③下单窗口状态如上','—'),
 ('FC-010','入库重量=补货量×区域平均件重；CBM=补货量×区域平均单件体积（附件02C表）','用于装柜与运费估算'),
 ('FC-011','预测不含退货与缺货修正；退货率按近12周均值<5%忽略','—'),
]: ws.append(list(r))
style_sheet(ws)
wb.save(os.path.join(ATT,'附件04_预测规则与安全库存公式.xlsx'))

# ---------- 附件05 大促日历与渠道增量 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='大促日历'
ws.append(['棉朵BloomBaby · Q4~年货节大促日历与需求增量（2025-11~2026-02）'])
ws.append([])
ws.append(['大促','窗口','对应预测周','US系数','EU系数','MX系数','说明'])
for r in [
 ('双11','2025-11-08~11-21','F02~F03','×1.15','×1.08','×1.03','Amazon/TikTok大促，US弹性最强'),
 ('黑五','2025-11-28~12-02','F05','×1.18','×1.22','×1.05','EU站黑五为全年第二大促'),
 ('圣诞','2025-12-15~12-25','F07~F08','×1.20','×1.30','×1.12','EU系数最高；US与黑五叠加'),
 ('年货节','2026-01-10~02-17','F11~F13','×1.08','×0.98','×1.18','跨境年货节：MX/US拉动，EU淡季'),
 ('常规周','其余','F01/F04/F06/F09/F10','×1.00','×1.00','×1.00','仅季节指数'),
]: ws.append(list(r))
ws.append([])
ws.append(['预测周历','F01=11-03,F02=11-10,F03=11-17,F04=11-24,F05=12-01,F06=12-08,F07=12-15,F08=12-22,F09=12-29,F10=01-05,F11=01-12,F12=01-19,F13=01-26','月份归属：F01~F04=11月，F05~F09=12月，F10~F13=1月'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件05_大促日历与渠道增量.xlsx'))

# ---------- 附件06 补货周期与运输约束 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='补货周期'
ws.append(['棉朵BloomBaby · 补货周期与运输约束（2025-11版）'])
ws.append([])
ws.append(['仓库','补货源','海运周期(周)','空运应急(下单→到仓)','建议下单提前量','在途ETA','备注'])
for r in [
 ('WH-US 美西仓','杭州仓','5','14自然日','峰值周前5周','F01~F03','美西3PL；海运为主，急单空运+40%运费'),
 ('WH-EU 欧洲仓','杭州仓','6','14自然日','峰值周前6周','F01~F02','德国3PL；苏伊士/铁路备选'),
 ('WH-MX 墨西哥仓','杭州仓','7','14自然日','峰值周前7周','F02','墨西哥城3PL；美西中转或直航；急单空运'),
]: ws.append(list(r))
ws.append([])
ws.append(['约束说明','①海运周期按自然周计，自杭州仓出库至仓上架；②空运应急通道下单至到仓14自然日，运费约为海运+40%；③大促期船期可能+1周，已含在紧窗口判断内；④在途库存ETA均在预测周期内，到仓后计入可用；⑤空运仅用于覆盖"海运到仓前缺口"，不改变海运计划基准。'])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件06_补货周期与运输约束.xlsx'))

# ============ deliverable ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='分仓补货计划'
ws.append(['棉朵BloomBaby · Q4~年货节区域履约需求预测与分仓补货计划（基准日2025-11-01）'])
ws.append([])
ws.append(['仓库','服务区域','基线周均(件)','13周需求(件)','安全库存(件)','期初可用(件)','建议补货(件)','其中空运首批(件)','海运补货(件)','分批批数','覆盖周数','峰值周','峰值周件数','海运截止日','空运截止日','窗口状态','约束标记'])
for wh in ['WH-US','WH-EU','WH-MX']:
    st=WH_STOCK[wh]; zs=W.WAREHOUSES[wh]['zones']; o=WH_ORDER[wh]
    flags='；'.join(WH_FLAGS[wh]) or '—'
    ws.append([W.WAREHOUSES[wh]['name'],'、'.join(W.ZONE_NAME[z] for z in zs),round(wh_base(wh),1),
               WH_DEMAND[wh],WH_SS[wh],WH_AVAIL[wh],WH_REQ[wh],o['air_qty'],WH_SEA_REQ[wh],WH_BATCH[wh],
               f"F{o['cover']:02d}",f"F{WH_PEAK[wh]:02d}",WH_PEAK_UNITS[wh],o['latest'],o['air_deadline'] or '—',
               f"海运{o['status']}/空运{o['air_status']}",flags])
style_sheet(ws)
ws2=wb.create_sheet('区域周预测明细')
ws2.append(['区域','区域组','履约仓']+[f'F{i:02d}' for i in range(1,14)]+['13周合计'])
for z in W.ZONES:
    ws2.append([W.ZONE_NAME[z],W.ZONE_GROUP[z],W.WH_OF_ZONE[z]]+[FC[(z,i)] for i in range(1,14)]+[sum(FC[(z,i)] for i in range(1,14))])
style_sheet(ws2)
ws3=wb.create_sheet('分仓周预测')
ws3.append(['仓库']+[f'F{i:02d}' for i in range(1,14)]+['13周合计','峰值周','周出库能力','是否超配'])
for wh in ['WH-US','WH-EU','WH-MX']:
    over='是' if WH_PEAK_UNITS[wh]>WH_STOCK[wh]['cap_weekly'] else '否'
    ws3.append([W.WAREHOUSES[wh]['name']]+WH_FC[wh]+[WH_DEMAND[wh],f"F{WH_PEAK[wh]:02d}",WH_STOCK[wh]['cap_weekly'],over])
style_sheet(ws3)
ws4=wb.create_sheet('约束与说明')
ws4.append(['类型','对象','说明','处置建议'])
for wh in ['WH-US','WH-EU','WH-MX']:
    for fl in WH_FLAGS[wh]:
        ws4.append(['约束',W.WAREHOUSES[wh]['name'],fl,'按FC规则标注；超配周启用分仓/直发或临时增派'])
    if not WH_FLAGS[wh]:
        ws4.append(['正常',W.WAREHOUSES[wh]['name'],'无约束触发','按计划补货'])
for wh in ['WH-US','WH-EU','WH-MX']:
    o=WH_ORDER[wh]
    wt=o['air_qty']*ZONE_AVG_WT[wh_zones(wh)[0]]+WH_SEA_REQ[wh]*ZONE_AVG_WT[wh_zones(wh)[0]]
    vol=WH_REQ[wh]*ZONE_AVG_VOL[wh_zones(wh)[0]]
    ws4.append(['入库估算',W.WAREHOUSES[wh]['name'],f"补货{WH_REQ[wh]}件(空运{o['air_qty']}+海运{WH_SEA_REQ[wh]})≈{round(wt):,}kg/{round(vol,1)}m³（按首服务区域均值）",'装柜与运费估算用；空运溢价+40%运费'])
style_sheet(ws4)
wb.save(os.path.join(DEL,'区域履约需求预测与补货计划.xlsx'))

# ---------- derived.json ----------
out=dict(f_labels=F_LABELS,f_weeks=[d.isoformat() for d in F_WEEKS],
         zone_base={z:round(base_weekly(z),2) for z in W.ZONES},
         fc={(f'{z}|{i}'):FC[(z,i)] for z in W.ZONES for i in range(1,14)},
         wh=dict())
for wh in WH_STOCK:
    out['wh'][wh]=dict(zones=wh_zones(wh),base=round(wh_base(wh),2),hist=WH_HIST[wh],
        sigma=round(WH_SIGMA[wh],2),ss=WH_SS[wh],fc=WH_FC[wh],demand=WH_DEMAND[wh],
        avail=WH_AVAIL[wh],req=WH_REQ[wh],sea_req=WH_SEA_REQ[wh],batch=WH_BATCH[wh],spare=WH_SPARE[wh],
        peak=WH_PEAK[wh],peak_units=WH_PEAK_UNITS[wh],near4=WH_NEAR[wh],cover=WH_COVER[wh],
        order=WH_ORDER[wh],flags=WH_FLAGS[wh])
json.dump(out,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)

# ---------- 打印复核 ----------
print(f"{'wh':6s} {'base/wk':>8s} {'demand':>7s} {'SS':>5s} {'avail':>6s} {'cover':>5s} {'req':>7s} {'air':>6s} {'sea':>7s} {'batch':>5s} {'peak':>5s} {'pkU':>6s} {'capW':>5s} {'seaDl':>11s} {'airDl':>11s} flags")
for wh in ['WH-US','WH-EU','WH-MX']:
    o=WH_ORDER[wh]
    print(f"{wh:6s} {wh_base(wh):8.1f} {WH_DEMAND[wh]:7d} {WH_SS[wh]:5d} {WH_AVAIL[wh]:6d} F{o['cover']:02d} {WH_REQ[wh]:7d} {o['air_qty']:6d} {WH_SEA_REQ[wh]:7d} {WH_BATCH[wh]:5d} F{WH_PEAK[wh]:02d} {WH_PEAK_UNITS[wh]:6d} {WH_STOCK[wh]['cap_weekly']:5d} {o['latest']} {str(o['air_deadline'])} {WH_FLAGS[wh]}")
print('zone base:',{z:round(base_weekly(z),1) for z in W.ZONES})
print('attachments:',len(os.listdir(ATT)),'deliverable written')
