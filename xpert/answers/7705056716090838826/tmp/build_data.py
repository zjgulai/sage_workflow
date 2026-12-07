#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 技术事件等级判定任务数据生成器
任务：7705056716090838826 技术服务与事件响应工作流 > 识别技术事件等级
基准日：2025-11-01（双11启动日）；事件窗口：2025-10-27~11-01
生成：
  attachments/附件01_技术事件上报单.xlsx（12起事件）
  attachments/附件02_事件等级判定规则.xlsx（SE-01~SE-07）
  attachments/附件03_系统分级清单.xlsx（14个系统）
  attachments/附件04_监控指标阈值口径.xlsx
  deliverables/技术事件等级判定表.xlsx
  tmp/derived.json
判定口径（附件02权威）：
  B档=各关键指标命中档位最高者（B1>B2>B3）；S档=影响范围映射；
  矩阵SE-04；调整：SE-05①时长>2h且面向外部客户→P3升P2/P4升P3（内部不升级）；
  SE-05②支付/订单金额/库存数量/结算金额数据不一致→保底P2；
  自报等级仅参考（SE-06），差异须标注。
"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave89_common as C
from wave36_common import style_sheet

ROOT = Path('/Users/pray/project/xpert/answers/7705056716090838826')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'

# ============ 阈值（附件04） ============
THRESHOLDS = [
 ('交易成功率/页面可用率','≥97%','80%≤x<97%','<80%（含完全不可用）','B3不命中/B2降级/B1中断'),
 ('接口P95延迟','≤1500ms','>1500ms且≤3000ms','>3000ms','B3性能下降/B2降级命中'),
 ('接口错误率(5xx/超时)','≤0.5%','>0.5%且≤10%','>10%','B3/B2/B1'),
 ('预计GMV损失(USD)','=0不命中','≥10000且<50000','≥50000','B3(>0)/B2/B1'),
 ('受影响订单(笔/窗口)','=0不命中','≥200且<1000','≥1000','B3(>0)/B2/B1'),
 ('受影响用户(人)','=0不命中','≥10000且<50000','≥50000','B3(>0)/B2/B1'),
]
# 注意：预计损失/订单/用户 =0 时不命中；>0 且低于B2档→B3

# ============ 事件上报单（附件01） ============
# (编号, 上报时间, 系统编码, 影响渠道, 影响范围, 成功率%, P95ms, 错误率%, 预计损失USD, 受影响订单, 受影响用户, 数据一致性, 时长h, 自报等级, 报告人, 状态, 摘要)
E = [
 ('INC-101','2025-11-01 20:05','SYS-01','Shopify US;Shopify EU;TikTok Shop US','多渠道',
  34.2,11400,41.8,86000,3850,50000,'一致',2.5,'P2','葛朗台','已恢复',
  'PayCore支付网关上游Stripe API超时，三自营渠道支付成功率降至34.2%，22:00切备用通道恢复'),
 ('INC-102','2025-11-01 14:10','SYS-03','Shopify US;Shopify EU','双渠道',
  88.0,4200,9.2,21000,1050,26500,'一致',1.5,'P2','李斯特','已恢复',
  'OMS订单中心写入延迟，接口错误率9.2%，下单受理排队，15:30恢复'),
 ('INC-103','2025-10-30 06:20','SYS-04','FBA美西;FBA欧洲','双渠道',
  '—','—','—',8400,150,8400,'库存数量不一致（超卖敞口）',6.0,'P2','韩梅','已恢复',
  'WMS库存同步任务失败，FBA美西/欧洲系统库存与实盘不一致，10-31盘点修正'),
 ('INC-104','2025-10-31 21:15','SYS-05','Shopify EU','单渠道',
  99.1,2600,0.3,3200,96,4100,'一致',5.0,'P2','曹阳','已恢复',
  'SF-Web欧洲节点性能下降，P95延迟2.6s，次日02:00节点重启恢复'),
 ('INC-105','2025-10-29 08:30','SYS-09','客服通知域（订单/物流触达客户）','单系统(支撑系统)',
  '—','—','—',800,0,6200,'一致',3.0,'P4','弗兰克','已恢复',
  'Notify邮件短信队列积压，订单确认邮件延迟最长3小时，客服进线量上升'),
 ('INC-106','2025-10-27 02:40','SYS-08','内部','内部',
  '—','—','—',0,0,0,'一致',4.0,'P4','葛朗台','已恢复',
  'BI日报ETL任务失败3个，次日08:00补跑完成，无客户影响'),
 ('INC-107','2025-10-28 10:05','SYS-10','TikTok Shop US','单渠道',
  97.4,2200,0.4,1800,199,0,'一致',2.0,'P3','魏征','已恢复',
  'AdsAPI广告回传限流，重试后投放数据延迟2小时补齐'),
 ('INC-108','2025-10-31 03:10','SYS-11','MercadoLibre MX','单渠道',
  '—',2400,'—',2600,0,0,'一致',2.0,'P3','华子','已恢复',
  'ML-API刊登同步积压，接口P95延迟2.4s，09:00追平'),
 ('INC-109','2025-11-01 01:20','SYS-01','内部（支付域·对账子服务）','单系统(核心交易链路)',
  99.6,'—','—',0,0,0,'结算金额/对账数据不一致',4.0,'P3','邓超','监控中',
  'PayCore对账子服务中断4小时，交易走备用记账正常，但对账数据存在缺口待补'),
 ('INC-110','2025-10-29 09:15','SYS-14','内部（杭州仓作业）','内部',
  '—','—','—',0,0,0,'一致',2.5,'P4','褚鹏','已恢复',
  '仓储手持终端批量离线，拣货改纸质单，未影响客户订单'),
 ('INC-111','2025-10-30 16:05','SYS-02','Shopify EU','单渠道',
  99.8,'—',0.2,0,0,2300,'一致',0.67,'P4','曹阳','已恢复',
  'SF-Checkout欧洲区结算币种显示错误（EUR显示为USD符号），金额正确，40分钟修复'),
 ('INC-112','2025-11-01 19:35','SYS-13','TikTok Shop US','单渠道',
  '—',2800,'—',1100,0,0,'一致',0.67,'P3','严华','已恢复',
  '直播中控API超时，讲解商品卡加载延迟，自动重试兜底，40分钟恢复'),
]

# ============ 判定引擎（与附件02/04规则一致） ============
def b_hit(v, kind):
    """返回该指标命中的最高档 B1/B2/B3 或 None"""
    if v is None or v == '—':
        return None
    if kind == 'rate':      # 成功率/可用率 %
        if v < 80: return 'B1'
        if v < 97: return 'B2'
        return None
    if kind == 'p95':       # ms
        if v > 3000: return 'B2'
        if v > 1500: return 'B3'
        return None
    if kind == 'err':       # 错误率 %
        if v > 10: return 'B1'
        if v > 1: return 'B2'
        if v > 0.5: return 'B3'
        return None
    if kind == 'usd':       # 预计损失
        if v >= 50000: return 'B1'
        if v >= 10000: return 'B2'
        if v > 0: return 'B3'
        return None
    if kind == 'ord':       # 受影响订单
        if v >= 1000: return 'B1'
        if v >= 200: return 'B2'
        if v > 0: return 'B3'
        return None
    if kind == 'usr':       # 受影响用户
        if v >= 50000: return 'B1'
        if v >= 10000: return 'B2'
        if v > 0: return 'B3'
        return None

def s_tier(scope, channels):
    if scope.startswith('多渠道') or scope.startswith('全站'):
        return 'S1'
    if scope.startswith('双渠道') or scope.startswith('单渠道'):
        return 'S2'
    if scope.startswith('单系统(核心'):
        return 'S2'
    return 'S3'   # 单系统(支撑)/单区域/内部

MATRIX = {('B1','S1'):'P1',('B1','S2'):'P1',('B1','S3'):'P2',
          ('B2','S1'):'P1',('B2','S2'):'P2',('B2','S3'):'P3',
          ('B3','S1'):'P2',('B3','S2'):'P3',('B3','S3'):'P4'}
UP = {'P4':'P3','P3':'P2'}
CONSISTENCY_KEYS = ('支付成功率','订单金额','库存数量','结算金额')

def judge(e):
    eid, ts, sysc, ch, scope, rate, p95, err, loss, orders, users, consist, dur, self_lv, reporter, status, summary = e
    hits = []
    for kind, v in [('rate',rate),('p95',p95),('err',err),('usd',loss),('ord',orders),('usr',users)]:
        h = b_hit(v, kind)
        if h: hits.append((kind,h))
    b = max((h for _,h in hits), key=lambda x:{'B1':3,'B2':2,'B3':1}[x]) if hits else 'B3'
    s = s_tier(scope, ch)
    base = MATRIX[(b,s)]
    rank = {'P1':4,'P2':3,'P3':2,'P4':1}
    lvl_rank = rank[base]
    adj = []
    # SE-05① 时长>2h 且面向外部客户（影响渠道非"内部"）→ P3升P2/P4升P3
    external = not ch.startswith('内部')
    if dur > 2.0 and external and base in UP:
        lvl_rank = max(lvl_rank, rank[UP[base]])
        adj.append(f'时长{dur}h>2h且面向外部→{base}升{UP[base]}')
    # SE-05② 数据一致性保底P2（矩阵P3/P4时上调为P2）
    if consist != '一致' and any(k in consist for k in CONSISTENCY_KEYS) and rank[base] < rank['P2']:
        lvl_rank = max(lvl_rank, rank['P2'])
        adj.append(f'数据一致性({consist})→保底P2')
    lvl = {4:'P1',3:'P2',2:'P3',1:'P4'}[lvl_rank]
    diff = '' if self_lv == lvl else f'自报{self_lv}→判定{lvl}'
    return dict(eid=eid, b=b, s=s, base=base, lvl=lvl, adj=adj, diff=diff,
                hits=hits, consist=consist, dur=dur, self_lv=self_lv,
                sysc=sysc, ch=ch, scope=scope, rate=rate, p95=p95, err=err,
                loss=loss, orders=orders, users=users, status=status, summary=summary)

results = [judge(e) for e in E]
from collections import Counter
cnt = Counter(r['lvl'] for r in results)
print('levels:', dict(cnt))
for r in results:
    print(r['eid'], 'B%s+%s→%s→%s'%(r['b'],r['s'],r['base'],r['lvl']), 'adj=',r['adj'], 'diff=',r['diff'], 'hits=',r['hits'])

json.dump({'results':[ {k:(v if not isinstance(v,list) else v) for k,v in r.items()} for r in results],
            'level_counts':dict(cnt)},
          open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)

# ============ 附件01 上报单 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '事件上报单'
style_sheet(ws,
 ['事件编号','上报时间','系统编码','影响渠道','影响范围','成功率/可用率(%)','接口P95延迟(ms)','接口错误率(%)','预计GMV损失(USD)','受影响订单(笔)','受影响用户(人)','数据一致性','影响持续时长(h)','自报等级','报告人','状态','事件摘要'],
 [[e[0],e[1],e[2],e[3],e[4],e[5],e[6],e[7],e[8],e[9],e[10],e[11],e[12],e[13],e[14],e[15],e[16]] for e in E],
 [10,14,10,32,16,12,14,12,14,12,12,18,12,10,10,10,55],
 '棉朵BloomBaby · 技术事件上报单（2025-10-27~11-01，双11预热期）',
 notes=['口径：成功率/可用率指交易成功率或页面可用率；预计GMV损失为报告人预估；受影响订单/用户为事件窗口内口径；数据一致性=支付成功率/订单金额/库存数量/结算金额四类核对结果；影响范围与影响渠道为报告人登记口径，判定时须按附件02 SE-03/SE-06核对；自报等级仅供参考。'])
wb.save(ATT/'附件01_技术事件上报单.xlsx')

# ============ 附件02 判定规则 ============
RULES = [
 ('SE-01','判定框架','事件等级按三步判定：①按SE-02定业务影响档B1/B2/B3；②按SE-03定影响范围档S1/S2/S3；③按SE-04矩阵得初始等级；④按SE-05应用升级与保底调整；⑤按SE-06核对自报差异。最终等级∈{P1,P2,P3,P4}，P1最高。','本规则'),
 ('SE-02','业务影响档B','B档=附件01各关键指标命中档位的最高者（B1>B2>B3）。指标命中阈值见附件04：交易成功率/可用率<80%→B1、80%~<97%→B2；P95延迟>3000ms→B2、>1500ms→B3；错误率>10%→B1、>1%~≤10%→B2、>0.5%~≤1%→B3；预计GMV损失≥50000→B1、≥10000~<50000→B2、>0~<10000→B3；受影响订单≥1000→B1、≥200~<1000→B2、>0~<200→B3；受影响用户≥50000→B1、≥10000~<50000→B2、>0~<10000→B3。指标为"—"或0/一致的项不命中；全部指标均不命中→B3。','附件01指标列+附件04阈值'),
 ('SE-03','影响范围档S','S1=影响范围为"多渠道/全站"（≥3个渠道或站点）；S2=影响范围为"双渠道/单渠道"，或"单系统(核心交易链路)"；S3=影响范围为"单系统(支撑系统)/单区域/内部"。范围档以附件01"影响范围"登记值为准，并用"影响渠道"列与附件03系统分级清单核对一致性。','附件01影响范围/影响渠道列+附件03'),
 ('SE-04','等级映射矩阵','初始等级=B档×S档矩阵：B1+S1→P1、B1+S2→P1、B1+S3→P2；B2+S1→P1、B2+S2→P2、B2+S3→P3；B3+S1→P2、B3+S2→P3、B3+S3→P4。','本规则'),
 ('SE-05','升级与保底','①升级：影响持续时长>2h 且 事件面向外部客户（影响渠道非"内部"）→P3升P2、P4升P3；P2/P1不再上调；时长=2.0h不触发（须严格大于2h）；内部系统事件不触发①。②保底：事件涉及支付成功率、订单金额、库存数量、结算金额四类数据不一致→等级保底P2（矩阵结果为P3/P4时上调为P2，P1/P2不变）。','附件01时长/数据一致性列'),
 ('SE-06','数据权威与差异','事件等级判定以附件01关键指标、附件03系统分级、附件04阈值与本规则为准；上报单"自报等级"仅作参考。自报等级与判定等级不一致时，须在"差异标注"列写明"自报X→判定Y"及原因（低报/升级/保底）。','本规则'),
 ('SE-07','系统关键度适用','附件03分级为"核心交易链路"的系统（支付/订单/库存/前端/结算）发生交易中断或数据不一致时适用SE-05②保底；分级为"支撑系统"的系统不适用②，但适用①升级规则。系统分级以附件03为准。','附件03分级列'),
]
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '判定规则'
style_sheet(ws, ['规则编号','规则名称','规则内容','判定依据'],
    [list(r) for r in RULES], [10,18,95,24],
    '棉朵BloomBaby · 技术事件等级判定规则（SE-01~SE-07，技术运营组2025-11-01版）',
    notes=['适用范围：双11预热期技术事件分级；判定顺序=SE-02业务影响档→SE-03范围档→SE-04矩阵→SE-05调整→SE-06差异标注。'])
wb.save(ATT/'附件02_事件等级判定规则.xlsx')

# ============ 附件03 系统分级清单 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '系统分级清单'
style_sheet(ws, ['系统编码','系统名称','分级','所属域','关键功能'],
    [list(s) for s in C.IT_SYSTEMS], [10,24,12,10,60],
    '棉朵BloomBaby · IT系统分级清单（2025-11-01）',
    notes=['口径：核心交易链路=直接承载下单/支付/履约/结算的客户交易链路；支撑系统=不直接承载交易但影响运营效率与数据时效；分级为SE-05②保底与SE-03范围档判定依据。'])
wb.save(ATT/'附件03_系统分级清单.xlsx')

# ============ 附件04 阈值口径 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '阈值口径'
style_sheet(ws, ['指标项','正常','降级/性能命中','中断/严重命中','对应业务影响档'],
    [list(t) for t in THRESHOLDS], [24,16,26,30,40],
    '棉朵BloomBaby · 技术事件监控指标阈值口径（2025-11-01）',
    notes=['口径：交易成功率/页面可用率、接口P95延迟、接口错误率、预计GMV损失、受影响订单、受影响用户六类指标命中档位取最高者定B档（SE-02）；损失/订单/用户=0时不命中，>0且低于B2档命中B3；指标为"—"表示该事件不适用此项。'])
wb.save(ATT/'附件04_监控指标阈值口径.xlsx')

# ============ 交付物 ============
wbk = __import__('openpyxl').Workbook()
w = wbk.active; w.title = '等级判定总表'
HDR = ['事件编号','系统','影响渠道','影响范围','业务影响档B','范围档S','矩阵初始等级','调整说明','最终等级','自报等级','差异标注','判定依据']
BASIS = {
 'INC-101':'成功率34.2%<80%→B1、5xx41.8%>10%→B1、损失86000≥50000→B1、订单3850≥1000→B1、用户50000≥50000→B1；3渠道→S1；B1+S1=P1',
 'INC-102':'订单1050≥1000→B1（最高）、成功率88%→B2、错误率9.2%→B2、损失21000→B2、用户26500→B2；双渠道→S2；B1+S2=P1',
 'INC-103':'损失8400→B3、订单150→B3、用户8400→B3（全部指标低档）；双渠道→S2；B3+S2=P3；时长6h>2h且外部→P2；库存数量不一致→保底P2',
 'INC-104':'P95=2600ms→B3、损失3200→B3、订单96→B3、用户4100→B3（可用率99.1%不命中）；单渠道→S2；B3+S2=P3；时长5h>2h且外部→P2',
 'INC-105':'损失800→B3、用户6200→B3；单系统(支撑)→S3；B3+S3=P4；时长3h>2h且外部触达→P3',
 'INC-106':'全部指标不命中→B3；内部→S3；B3+S3=P4；内部事件不触发升级',
 'INC-107':'P95=2200ms→B3、损失1800→B3、订单199<200→B3（成功率97.4%不命中）；单渠道→S2；B3+S2=P3；时长2.0h不>2h不升级',
 'INC-108':'P95=2400ms→B3、损失2600→B3；单渠道→S2；B3+S2=P3；时长2.0h不升级',
 'INC-109':'全部客户指标不命中→B3；单系统(核心)→S2；B3+S2=P3；内部事件不触发时长升级；结算金额/对账数据不一致→保底P2',
 'INC-110':'全部指标不命中→B3；内部→S3；B3+S3=P4；内部事件不触发升级',
 'INC-111':'用户2300→B3（其余不命中）；单渠道→S2；B3+S2=P3；时长0.67h不升级',
 'INC-112':'P95=2800ms→B3、损失1100→B3；单渠道→S2；B3+S2=P3；时长0.67h不升级',
}
rows = []
SYSNAME = {s[0]: s[1] for s in C.IT_SYSTEMS}
for r in results:
    adj = '；'.join(r['adj']) if r['adj'] else '—'
    rows.append([r['eid'], SYSNAME.get(r['sysc'], r['sysc']), r['ch'], r['scope'],
                 r['b'], r['s'], r['base'], adj, r['lvl'], r['self_lv'],
                 r['diff'] if r['diff'] else '一致', BASIS[r['eid']]])
style_sheet(w, HDR, rows, [10,20,30,18,10,8,12,34,10,10,14,80],
    '棉朵BloomBaby · 技术事件等级判定总表（判定基准2025-11-01）',
    notes=['判定口径SE-01~SE-07；B档=指标命中最高档；S档=影响范围映射；调整=SE-05①升级/SE-05②保底；差异标注=自报vs判定。'])

w = wbk.create_sheet('判定要素明细')
DET = []
KIND_NAME = {'rate':'成功率/可用率','p95':'P95延迟','err':'错误率','usd':'预计损失','ord':'受影响订单','usr':'受影响用户'}
VAL_NAME = {'rate':'%','p95':'ms','err':'%','usd':'USD','ord':'笔','usr':'人'}
for r in results:
    for kind, h in r['hits']:
        DET.append([r['eid'], KIND_NAME[kind], r[{ 'rate':'rate','p95':'p95','err':'err','usd':'loss','ord':'orders','usr':'users'}[kind]], VAL_NAME[kind], h, '命中'])
    if not r['hits']:
        DET.append([r['eid'], '全部指标', '—', '—', 'B3', '无命中→默认B3'])
    DET.append([r['eid'], '数据一致性', r['consist'], '—', '保底判定', 'SE-05②' if r['consist']!='一致' else '—'])
style_sheet(w, ['事件编号','指标项','数值','单位','命中档位','说明'], DET, [10,20,20,8,12,30],
    '业务影响档B判定要素明细（SE-02）',
    notes=['每起事件列出全部命中指标及档位；未列指标为不命中项；数据一致性行用于SE-05②保底判定。'])

w = wbk.create_sheet('差异与调整清单')
ADJ = []
for r in results:
    if r['adj'] or r['diff']:
        ADJ.append([r['eid'], '；'.join(r['adj']) if r['adj'] else '—', r['diff'] if r['diff'] else '一致',
                    f"自报{r['self_lv']}→判定{r['lvl']}", BASIS[r['eid']][:60]])
style_sheet(w, ['事件编号','调整规则','差异标注','自报→判定','判定依据摘要'], ADJ, [10,40,16,16,70],
    '升级/保底调整与自报差异清单',
    notes=['仅列示发生SE-05调整或自报差异的事件；INC-101/102/111为低报、INC-104/105为时长升级（INC-103兼有）、INC-103/109为保底P2。'])

w = wbk.create_sheet('汇总统计')
style_sheet(w, ['统计项','数值','口径'],
    [['事件总数',12,'附件01全部事件'],
     ['P1',cnt.get('P1',0),'INC-101/INC-102'],
     ['P2',cnt.get('P2',0),'INC-103/INC-104/INC-109'],
     ['P3',cnt.get('P3',0),'INC-105/INC-107/INC-108/INC-111/INC-112'],
     ['P4',cnt.get('P4',0),'INC-106/INC-110'],
     ['自报差异事件数',sum(1 for r in results if r['diff']), 'SE-06：INC-101/102/105/109/111'],
     ['时长升级事件数',sum(1 for r in results if any('时长' in a for a in r['adj'])), 'SE-05①：INC-103/104/105'],
     ['保底P2事件数',sum(1 for r in results if any('保底' in a for a in r['adj'])), 'SE-05②：INC-103/INC-109']],
    [26,10,70], '汇总统计',
    notes=['计数须与等级判定总表一致。'])
wbk.save(DEL/'技术事件等级判定表.xlsx')
print('deliverable saved')
