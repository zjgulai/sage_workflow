#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务1 模拟交付物 attempt_deliverable.xlsx —— 按 IM 规则从附件复算生成"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705056477841624842')
d = json.load(open(BASE/'tmp/derived.json'))
D = d['detail_rows']
OUT = BASE/'simulation/attempt_deliverable.xlsx'

wbk = openpyxl.Workbook()
w = wbk.active; w.title = '事件影响总览'
EVENTS = [
 ('INC-01','2025-11-01','PayCore支付网关','Shopify US;Shopify EU;TikTok Shop US','19:00-22:00','交易中断','已恢复','上游Stripe API超时，三通道支付路由失败，22:00切换备用通道恢复'),
 ('INC-02','2025-10-30','SF-Checkout独立站结算','Shopify US;Shopify EU','20:00-22:00','功能降级','已恢复','结算编排P95延迟升至9.8s，下单成功率降至61%，22:10回落'),
 ('INC-03','2025-10-28','WMS波次引擎','全渠道(履约)','02:00-02:50','履约时效','已恢复','波次任务积压，拣货波次推迟50分钟，未影响库存准确性'),
 ('INC-04','2025-10-27','BI数据仓库','内部','02:00-06:00','内部影响','已恢复','日报ETL任务失败，次日08:00补跑完成'),
 ('INC-05','2025-10-29','AdsAPI广告回传','TikTok Shop US','10:00-12:00','数据时效','已恢复','TikTok投放回传API限流，数据延迟2小时补齐'),
 ('INC-06','2025-10-25','PayCore证书轮换','全渠道(支付)','03:00-04:00','计划内变更','已完成','季度证书轮换例行变更，监控无异常'),
 ('INC-07','2025-10-31','ML-API刊登同步','MercadoLibre MX','03:00-09:00','数据时效','已恢复','刊登同步任务积压6小时，09:00追平'),
 ('INC-08','2025-10-26','Notify邮件短信服务','客服通知域','08:00-20:00','体验影响','已恢复','SMTP队列积压，订单确认邮件延迟最长4小时'),
]
itype = d['impact_types']; fr = d['unrecovered_pay_fail']
d_agg = {}
for r in D:
    a = d_agg.setdefault(r[0], [0.0, 0.0]); a[0] += r[6]; a[1] += r[9]
quant = {'INC-01','INC-02'}
rows = []
for e in EVENTS:
    eid = e[0]; q = '是' if eid in quant else '否'
    rows.append([eid, e[1], e[2], e[3], e[4], e[5], q, itype[eid],
                 round(d_agg.get(eid,[0,0])[0],2) if q=='是' else '—',
                 round(d_agg.get(eid,[0,0])[1],2) if q=='是' else '—',
                 fr.get(eid,'—'), e[7][:40]])
style_sheet(w, ['事件编号','发生日期','系统/服务','影响渠道','故障窗口','事件类型','核算判定','影响类型','损失订单(笔)','损失GMV(USD)','支付失败未恢复(笔)','备注'],
    rows, [10,12,20,32,14,12,10,12,14,14,16,44],
    '棉朵BloomBaby · 双11预热期技术事件影响总览（基准日2025-11-01）',
    notes=['核算判定与影响类型按附件03 IM-01/IM-06；损失按IM-04逐格计算。'])

w = wbk.create_sheet('损失核算明细')
style_sheet(w, ['事件编号','日期','小时桶','渠道','基线订单','实际订单','损失订单','基线GMV(USD)','实际GMV(USD)','损失GMV(USD)'],
    D, [10,12,14,16,12,10,10,14,14,14], 'GMV损失核算明细（13格）',
    notes=['基线=事件日前7日(不含当日)同时段均值(IM-02)；损失=max(0,基线-实际)(IM-04)。'])

w = wbk.create_sheet('监控佐证核对')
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
]
style_sheet(w, ['事件编号','监控指标项','数值','单位','口径备注'], MON, [10,26,12,8,40], '监控指标佐证（交易事件关键项）')

w = wbk.create_sheet('汇总统计')
style_sheet(w, ['统计项','数值','口径'],
    [['事件总数',8,'附件01全部事件'],
     ['执行GMV核算事件数',2,'IM-01：INC-01/INC-02'],
     ['核算明细格数',len(D),'事件×渠道×小时桶'],
     ['损失订单合计(笔)',d['total_lost_orders'],'IM-04逐格加总'],
     ['损失GMV合计(USD)',d['total_lost_gmv'],'IM-04逐格加总，保守下限'],
     ['支付失败未恢复合计(笔)',d['unrecovered_total'],'IM-05'],
     ['影响类型-交易损失型',2,'INC-01/INC-02'],
     ['影响类型-履约时效型',1,'INC-03'],
     ['影响类型-数据时效型',2,'INC-05/INC-07'],
     ['影响类型-体验影响型',1,'INC-08'],
     ['影响类型-内部影响',1,'INC-04'],
     ['影响类型-无业务影响',1,'INC-06']],
    [26,14,70], '汇总统计')
wbk.save(OUT)
print('sim deliverable saved')
