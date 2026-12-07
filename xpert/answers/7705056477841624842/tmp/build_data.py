#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 双11预热期技术事件影响分析任务数据生成器
任务：7705056477841624842 技术服务与事件响应工作流 > 分析技术事件影响
基准日：2025-11-01（双11启动日）；分析窗口：2025-10-23~11-01
生成：
  attachments/附件01_技术事件台账.xlsx（8起事件）
  attachments/附件02_自营站小时订单与GMV基线.xlsx（3渠道×9天×6时段=162行）
  attachments/附件03_影响核算规则.xlsx（IM-01~IM-08）
  attachments/附件04_支付链路与系统清单.xlsx
  attachments/附件05_事件监控指标.xlsx
  deliverables/双11预热期技术事件影响分析报告.xlsx
  tmp/derived.json
口径（附件03权威）：
  核算范围=事件类型∈{交易中断,功能降级}且影响渠道⊆自营支付链路渠道{SF-US,SF-EU,TT-US}
  基线=事件日前7个自然日(不含当日)同时段小时订单数/GMV算术平均
  损失=max(0,基线-实际)逐小时逐渠道累加；实际>基线不计负损失
  支付失败未恢复=失败笔数-重试成功笔数（客户影响指标，不重复计入损失订单）
"""
import json, sys, random
from pathlib import Path
from datetime import date, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave89_common as C
from wave36_common import style_sheet

ROOT = Path('/Users/pray/project/xpert/answers/7705056477841624842')
ATT, DEL, TMP = ROOT/'attachments', ROOT/'deliverables', ROOT/'tmp'
random.seed(89001)

# ============ 渠道与AOV ============
CH_CFG = {
 'Shopify US':  dict(aov=72.0,  base=26.0),
 'Shopify EU':  dict(aov=78.5,  base=17.0),
 'TikTok Shop US': dict(aov=44.8, base=21.0),
}
HOURS = [18, 19, 20, 21, 22, 23]           # 小时桶 18:00-19:00 ~ 23:00-24:00
HOUR_MULT = {18:0.72, 19:0.88, 20:1.00, 21:0.94, 22:0.78, 23:0.55}
DAYS = [date(2025,10,23)+timedelta(days=i) for i in range(10)]  # 10-23~11-01（10天）

# 星期系数（Mon=0..Sun=6）
DOW_F = {0:0.98, 1:1.00, 2:1.00, 3:1.00, 4:1.10, 5:1.22, 6:1.12}
RAMP = {'2025-10-30':1.15, '2025-10-31':1.25, '2025-11-01':1.35}

# 事件日×渠道×小时桶 的订单系数（实际发生值=正常模型×系数）
# INC-01: 11-01 19:00-22:00 支付网关超时 → 桶19/20/21 全渠道崩塌
# INC-02: 10-30 20:00-22:00 独立站结算延迟 → 桶20/21 仅SF-US/SF-EU降级
OUTAGE = {
 ('2025-11-01','Shopify US',19):0.05, ('2025-11-01','Shopify US',20):0.03,
 ('2025-11-01','Shopify US',21):0.08,
 ('2025-11-01','Shopify EU',19):0.04, ('2025-11-01','Shopify EU',20):0.03,
 ('2025-11-01','Shopify EU',21):0.07,
 ('2025-11-01','TikTok Shop US',19):0.06, ('2025-11-01','TikTok Shop US',20):0.04,
 ('2025-11-01','TikTok Shop US',21):0.09,
 ('2025-10-30','Shopify US',20):0.58, ('2025-10-30','Shopify US',21):0.66,
 ('2025-10-30','Shopify EU',20):0.55, ('2025-10-30','Shopify EU',21):0.62,
}

# ============ 生成小时订单/GMV ============
rows = []
cell = {}
for d in DAYS:
    ds = d.isoformat()
    df = DOW_F[d.weekday()] * RAMP.get(ds, 1.0)
    for ch, cfg in CH_CFG.items():
        for h in HOURS:
            jit = random.uniform(0.92, 1.08)
            o = cfg['base'] * df * HOUR_MULT[h] * jit
            o *= OUTAGE.get((ds, ch, h), 1.0)
            orders = max(0, round(o))
            gmv = round(orders * cfg['aov'] * random.uniform(0.96, 1.04), 2)
            cell[(ds, ch, h)] = (orders, gmv)
            rows.append([ds, f'{h:02d}:00-{h+1:02d}:00', ch, orders, gmv])

# ============ 事件台账（附件01） ============
EVENTS = [
 ('INC-01','2025-11-01','PayCore支付网关','Shopify US;Shopify EU;TikTok Shop US','19:00-22:00','交易中断','P2','已恢复','上游Stripe API超时，三通道支付路由失败，22:00切换备用通道恢复'),
 ('INC-02','2025-10-30','SF-Checkout独立站结算','Shopify US;Shopify EU','20:00-22:00','功能降级','P3','已恢复','结算编排P95延迟升至9.8s，下单成功率降至61%，22:10回落'),
 ('INC-03','2025-10-28','WMS波次引擎','全渠道(履约)','02:00-02:50','履约时效','P3','已恢复','波次任务积压，拣货波次推迟50分钟，未影响库存准确性'),
 ('INC-04','2025-10-27','BI数据仓库','内部','02:00-06:00','内部影响','P4','已恢复','日报ETL任务失败，次日08:00补跑完成'),
 ('INC-05','2025-10-29','AdsAPI广告回传','TikTok Shop US','10:00-12:00','数据时效','P3','已恢复','TikTok投放回传API限流，数据延迟2小时补齐'),
 ('INC-06','2025-10-25','PayCore证书轮换','全渠道(支付)','03:00-04:00','计划内变更','P4','已完成','季度证书轮换例行变更，监控无异常'),
 ('INC-07','2025-10-31','ML-API刊登同步','MercadoLibre MX','03:00-09:00','数据时效','P3','已恢复','刊登同步任务积压6小时，09:00追平'),
 ('INC-08','2025-10-26','Notify邮件短信服务','客服通知域','08:00-20:00','体验影响','P3','已恢复','SMTP队列积压，订单确认邮件延迟最长4小时'),
]

# ============ 监控指标（附件05） ============
MON = [
 ('INC-01','支付成功率(窗口内)','34.2','%','PayCore三通道聚合，19:00-22:00'),
 ('INC-01','接口P95延迟','11,400','ms','PayCore网关侧'),
 ('INC-01','HTTP5xx率','41.8','%','支付接口'),
 ('INC-01','影响请求数','186,500','次','19:00-22:00窗口'),
 ('INC-01','支付失败订单笔数','3,214','笔','含重试前失败尝试'),
 ('INC-01','重试成功笔数','1,086','笔','15分钟内重试成功'),
 ('INC-02','下单成功率(窗口内)','61.0','%','SF-Checkout编排层'),
 ('INC-02','接口P95延迟','9,800','ms','结算接口'),
 ('INC-02','支付失败订单笔数','1,452','笔','含重试前失败尝试'),
 ('INC-02','重试成功笔数','689','笔','15分钟内重试成功'),
 ('INC-03','波次任务积压峰值','1,240','单','02:00-02:50'),
 ('INC-03','拣货波次平均推迟','50','分钟','未超SLA 2h'),
 ('INC-04','ETL任务失败数','3','个','日报/小时汇总/库存快照'),
 ('INC-05','广告回传成功率','78.4','%','10:00-12:00窗口'),
 ('INC-05','数据补齐完成时点','12:00','—','延迟2小时'),
 ('INC-06','支付成功率','99.4','%','变更窗口内'),
 ('INC-06','监控告警','0','条','无异常'),
 ('INC-07','刊登同步积压峰值','3,860','条','03:00-09:00'),
 ('INC-07','追平完成时点','09:00','—','延迟6小时'),
 ('INC-08','邮件发送成功率','91.2','%','08:00-20:00'),
 ('INC-08','最长延迟','4','小时','队列排空时点20:00'),
]

# ============ 计算损失（IM-02~IM-05） ============
def hour_range(start, end):
    """'19:00-22:00' -> [19,20,21]（桶开始时刻>=start且<end）"""
    s, e = start.split(':'), end.split(':')
    sh, eh = int(s[0]), int(e[0])
    return list(range(sh, eh))

def baseline_mean(date_str, ch, h, inc_date):
    """事件日前7个自然日(不含当日)同时段均值"""
    d0 = date(*map(int, inc_date.split('-')))
    vals_o, vals_g = [], []
    for i in range(1, 8):
        pd = (d0 - timedelta(days=i)).isoformat()
        o, g = cell[(pd, ch, h)]
        vals_o.append(o); vals_g.append(g)
    return sum(vals_o)/7, sum(vals_g)/7

detail = []
for ev in EVENTS:
    eid = ev[0]
    if not (ev[5] in ('交易中断','功能降级')):
        continue
    chans = ev[3].split(';')
    if not set(chans) <= {'Shopify US','Shopify EU','TikTok Shop US'}:
        continue
    hrs = hour_range(ev[4].split('-')[0], ev[4].split('-')[1])
    for ch in chans:
        for h in hrs:
            bo, bg = baseline_mean(ev[1], ch, h, ev[1])
            ao, ag = cell[(ev[1], ch, h)]
            lo, lg = round(max(0, bo-ao), 2), round(max(0, bg-ag), 2)
            detail.append([eid, ev[1], f'{h:02d}:00-{h+1:02d}:00', ch,
                           round(bo,2), ao, lo, round(bg,2), ag, lg])
# 汇总=明细逐格加总（保证各sheet可复算一致，IM-07）
tot_o = sum(r[6] for r in detail); tot_g = sum(r[9] for r in detail)
tot_o_r = round(tot_o, 2); tot_g_r = round(tot_g, 2)
fail_unrec = {}
for eid, metric, val, unit, note in MON:
    if metric in ('支付失败订单笔数', '重试成功笔数'):
        v = int(str(val).replace(',', ''))
        if metric == '支付失败订单笔数':
            fail_unrec[eid] = v
        else:
            fail_unrec[eid] = fail_unrec.get(eid, 0) - v
unrec_total = sum(fail_unrec.values())

# 汇总统计
quantified = [e[0] for e in EVENTS if e[5] in ('交易中断','功能降级') and set(e[3].split(';')) <= {'Shopify US','Shopify EU','TikTok Shop US'}]
itype = {'INC-01':'交易损失型','INC-02':'交易损失型','INC-03':'履约时效型','INC-04':'内部影响',
         'INC-05':'数据时效型','INC-06':'无业务影响','INC-07':'数据时效型','INC-08':'体验影响型'}

derived = {
 'quantified_events': quantified,
 'detail_rows': detail,
 'total_lost_orders': tot_o_r,
 'total_lost_gmv': tot_g_r,
 'unrecovered_pay_fail': fail_unrec,
 'unrecovered_total': unrec_total,
 'impact_types': itype,
 'n_events': len(EVENTS),
 'baseline_cells': len(rows),
}
print('quantified:', quantified)
print('lost_orders=%.2f lost_gmv=%.2f unrec=%s total=%d' % (tot_o_r, tot_g_r, fail_unrec, unrec_total))
for r in detail: print(r)
json.dump(derived, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)

# ============ 附件01 事件台账 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '事件台账'
style_sheet(ws, ['事件编号','发生日期','系统/服务','影响渠道','故障窗口','事件类型','自报影响等级','状态','备注'],
    [list(e) for e in EVENTS], [10,12,20,32,14,12,12,10,60],
    '棉朵BloomBaby · 技术事件台账（双11预热期 2025-10-23~11-01）',
    notes=['口径：影响渠道用英文渠道名；故障窗口为本地时间(UTC+8)；自报影响等级为值班员上报口径，仅作参考不作判定依据（IM-06）；本表不含损失结论，须按附件03规则核算。'])
wb.save(ATT/'附件01_技术事件台账.xlsx')

# ============ 附件02 小时订单与GMV基线 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '小时订单GMV'
style_sheet(ws, ['日期','小时桶','渠道','订单数(笔)','GMV(USD)'],
    rows, [12,14,16,12,12],
    '棉朵BloomBaby · 自营站小时订单与GMV（2025-10-23~11-01，18:00-24:00时段）',
    notes=['口径：仅含自营支付链路渠道（Shopify US/Shopify EU/TikTok Shop US）；Amazon与MercadoLibre由平台代收结算不在本表（IM-08）；订单数=支付成功成交订单；GMV已按2025-10月均汇率折算USD；事件当日数据为实际发生值，其余日期为基线候选值（IM-02）。'])
wb.save(ATT/'附件02_自营站小时订单与GMV基线.xlsx')

# ============ 附件03 核算规则 ============
RULES = [
 ('IM-01','核算范围','执行GMV损失核算的事件=附件01中"事件类型"∈{交易中断,功能降级} 且 "影响渠道"全部属于自营支付链路渠道{Shopify US,Shopify EU,TikTok Shop US}的事件；其余事件不执行GMV损失核算，仅按IM-06归类影响类型。','附件01事件类型/影响渠道列'),
 ('IM-02','基线口径','基线小时订单数=该渠道事件日前7个自然日（不含事件当日）同时段小时订单数的算术平均；基线小时GMV同理。基线数据取自附件02；事件当日数据为实际发生值不参与基线。','附件02'),
 ('IM-03','实际口径','事件窗口内实际订单数/GMV=附件02事件当日对应小时桶数值；小时桶与窗口对应关系：窗口起止时刻覆盖的每个整点小时桶（如19:00-22:00=19:00-20:00/20:00-21:00/21:00-22:00三个桶）。','附件02+附件01故障窗口'),
 ('IM-04','损失计算','单格损失订单=max(0,基线订单-实际订单)；单格损失GMV=max(0,基线GMV-实际GMV)；按事件×渠道×小时桶逐格计算后累加；实际高于基线的格子不计负损失、不冲抵其他格子。损失为保守下限：基线为前7日均值，未含大促环比增量需求。','本规则'),
 ('IM-05','支付失败影响','事件窗口内支付失败订单笔数与重试成功笔数取自附件05；支付失败未恢复笔数=支付失败笔数-重试成功笔数，作为客户影响指标单独列示，不重复计入IM-04损失订单（损失订单以基线差额为准）。','附件05'),
 ('IM-06','影响类型归类','事件影响类型归类：需核算事件→交易损失型；波次/拣货/物流时效类→履约时效型；数据同步/报表/回传延迟类→数据时效型；页面/通知等客户体验降级→体验影响型；内部系统→内部影响；计划内变更且无异常→无业务影响。','本规则'),
 ('IM-07','汇总口径','报告汇总=各事件损失订单合计、损失GMV合计、支付失败未恢复笔数合计；损失GMV合计须等于核算明细逐格加总；事件总数=附件01全部8起。','本规则'),
 ('IM-08','渠道范围','Amazon US/DE/UK与MercadoLibre MX交易由平台代收结算，不属于自营支付链路，本次核算不含平台站订单与损失；TikTok Shop UK并入TikTok Shop US支付中台不单列。','附件04'),
]
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '核算规则'
style_sheet(ws, ['规则编号','规则名称','规则内容','判定依据'],
    [list(r) for r in RULES], [10,18,95,24],
    '棉朵BloomBaby · 技术事件影响核算规则（IM-01~IM-08，技术运营组2025-11-01版）',
    notes=['适用范围：双11预热期技术事件复盘；判定顺序：IM-01圈定核算范围→IM-02/03取基线与实际→IM-04计算损失→IM-05客户影响→IM-06类型归类→IM-07汇总→IM-08渠道边界。'])
wb.save(ATT/'附件03_影响核算规则.xlsx')

# ============ 附件04 支付链路与系统清单 ============
CHAIN = [
 ('自营支付链路','Shopify US','SF-Checkout独立站结算 + PayCore支付网关','在链路内','平台代收：否'),
 ('自营支付链路','Shopify EU','SF-Checkout独立站结算 + PayCore支付网关','在链路内','平台代收：否'),
 ('自营支付链路','TikTok Shop US','TT-Pay支付中台 + PayCore支付网关','在链路内','平台代收：否'),
 ('自营支付链路','TikTok Shop UK','TT-Pay支付中台（并入US中台）','在链路内(并入US)','平台代收：否'),
 ('平台代收','Amazon US','Amazon结算体系','不在链路内','平台代收：是'),
 ('平台代收','Amazon DE','Amazon结算体系','不在链路内','平台代收：是'),
 ('平台代收','Amazon UK','Amazon结算体系','不在链路内','平台代收：是'),
 ('平台代收','MercadoLibre MX','Mercado Libre结算体系','不在链路内','平台代收：是'),
]
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '支付链路清单'
style_sheet(ws, ['链路归属','渠道','承载系统','核算范围判定','备注'],
    CHAIN, [12,18,46,18,14],
    '棉朵BloomBaby · 自营支付链路与渠道系统清单（2025-11-01）',
    notes=['口径：自营支付链路=交易由我方支付网关（PayCore/SF-Checkout/TT-Pay）承载并自行结算；平台代收渠道的支付与结算由平台完成，不计入IM-01核算范围。'])
wb.save(ATT/'附件04_支付链路与系统清单.xlsx')

# ============ 附件05 监控指标 ============
wb = __import__('openpyxl').Workbook(); ws = wb.active; ws.title = '监控指标'
style_sheet(ws, ['事件编号','监控指标项','数值','单位','口径备注'],
    [list(m) for m in MON], [10,26,12,8,40],
    '棉朵BloomBaby · 事件监控指标（双11预热期）',
    notes=['口径：指标为事件窗口内聚合值；支付失败笔数含重试前失败尝试，重试成功笔数为15分钟内重试成功部分（IM-05）；其余事件给出各自域关键指标。'])
wb.save(ATT/'附件05_事件监控指标.xlsx')

# ============ 交付物 ============
wbk = __import__('openpyxl').Workbook()
w = wbk.active; w.title = '事件影响总览'
hdr = ['事件编号','发生日期','系统/服务','影响渠道','故障窗口','事件类型','核算判定','影响类型','损失订单(笔)','损失GMV(USD)','支付失败未恢复(笔)','备注']
ov = {'INC-01':('是','交易损失型'),'INC-02':('是','交易损失型'),'INC-03':('否','履约时效型'),'INC-04':('否','内部影响'),
      'INC-05':('否','数据时效型'),'INC-06':('否','无业务影响'),'INC-07':('否','数据时效型'),'INC-08':('否','体验影响型')}
d_agg = {}
for r in detail:
    d_agg.setdefault(r[0], [0,0.0])
    d_agg[r[0]][0] += r[6]; d_agg[r[0]][1] += r[9]
drows = []
for e in EVENTS:
    eid = e[0]
    lo = round(d_agg.get(eid,[0,0])[0],2); lg = round(d_agg.get(eid,[0,0.0])[1],2)
    fr = fail_unrec.get(eid, 0)
    drows.append([eid, e[1], e[2], e[3], e[4], e[5], ov[eid][0], ov[eid][1],
                  lo if ov[eid][0]=='是' else '—', lg if ov[eid][0]=='是' else '—',
                  fr if fr else '—', e[8][:40]])
style_sheet(w, hdr, drows, [10,12,20,32,14,12,10,12,14,14,16,44],
    '棉朵BloomBaby · 双11预热期技术事件影响总览（基准日2025-11-01）',
    notes=['核算判定与影响类型按附件03 IM-01/IM-06；损失订单/损失GMV按IM-04逐格计算；支付失败未恢复按IM-05。'])

w = wbk.create_sheet('损失核算明细')
style_sheet(w, ['事件编号','日期','小时桶','渠道','基线订单','实际订单','损失订单','基线GMV(USD)','实际GMV(USD)','损失GMV(USD)'],
    detail, [10,12,14,16,12,10,10,14,14,14],
    'GMV损失核算明细（事件×渠道×小时桶，13格）',
    notes=['基线=事件日前7日(不含当日)同时段均值(IM-02)；损失=max(0,基线-实际)(IM-04)；实际>基线不计负损失。'])

w = wbk.create_sheet('监控佐证核对')
mon_rows = []
for eid, metric, val, unit, note in MON:
    mon_rows.append([eid, metric, val, unit, note])
style_sheet(w, ['事件编号','监控指标项','数值','单位','口径备注'],
    mon_rows, [10,26,12,8,40], '监控指标佐证（与附件05一致）',
    notes=['支付失败笔数-重试成功笔数=支付失败未恢复；其余指标用于事件类型与影响范围佐证。'])

w = wbk.create_sheet('汇总统计')
style_sheet(w, ['统计项','数值','口径'],
    [['事件总数', 8, '附件01全部事件'],
     ['执行GMV核算事件数', len(quantified), 'IM-01：'+','.join(quantified)],
     ['核算明细格数', len(detail), '事件×渠道×小时桶'],
     ['损失订单合计(笔)', tot_o_r, 'IM-04逐格加总'],
     ['损失GMV合计(USD)', tot_g_r, 'IM-04逐格加总，保守下限'],
     ['支付失败未恢复合计(笔)', unrec_total, 'IM-05：'+str(fail_unrec)],
     ['影响类型-交易损失型', 2, 'INC-01/INC-02'],
     ['影响类型-履约时效型', 1, 'INC-03'],
     ['影响类型-数据时效型', 2, 'INC-05/INC-07'],
     ['影响类型-体验影响型', 1, 'INC-08'],
     ['影响类型-内部影响', 1, 'INC-04'],
     ['影响类型-无业务影响', 1, 'INC-06']],
    [26,14,70], '汇总统计',
    notes=['计数须与事件影响总览/损失核算明细一致（IM-07）。'])
wbk.save(DEL/'双11预热期技术事件影响分析报告.xlsx')
print('deliverable saved; detail cells=%d' % len(detail))
