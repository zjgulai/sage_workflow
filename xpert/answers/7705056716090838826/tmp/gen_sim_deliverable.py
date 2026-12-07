#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务2 模拟交付物 attempt_deliverable.xlsx —— 按 SE 规则从附件复算生成"""
import json, sys
from pathlib import Path
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from wave36_common import style_sheet
import wave89_common as C
import openpyxl

BASE = Path('/Users/pray/project/xpert/answers/7705056716090838826')
d = json.load(open(BASE/'tmp/derived.json'))
R = d['results']; cnt = d['level_counts']
OUT = BASE/'simulation/attempt_deliverable.xlsx'
SYSNAME = {s[0]: s[1] for s in C.IT_SYSTEMS}

BASIS = {
 'INC-101':'成功率34.2%<80%→B1、5xx41.8%>10%→B1、损失86000≥50000→B1、订单3850≥1000→B1、用户50000≥50000→B1；3渠道→S1；B1+S1=P1',
 'INC-102':'订单1050≥1000→B1（最高）、成功率88%→B2、错误率9.2%→B2、损失21000→B2、用户26500→B2；双渠道→S2；B1+S2=P1',
 'INC-103':'损失8400→B3、订单150→B3、用户8400→B3；双渠道→S2；B3+S2=P3；时长6h>2h且外部→P2；库存数量不一致→保底P2',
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
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '等级判定总表'
rows = []
for r in R:
    rows.append([r['eid'], SYSNAME.get(r['sysc'], r['sysc']), r['ch'], r['scope'],
                 r['b'], r['s'], r['base'], '；'.join(r['adj']) if r['adj'] else '—',
                 r['lvl'], r['self_lv'], r['diff'] if r['diff'] else '一致', BASIS[r['eid']]])
style_sheet(w, ['事件编号','系统','影响渠道','影响范围','业务影响档B','范围档S','矩阵初始等级','调整说明','最终等级','自报等级','差异标注','判定依据'],
    rows, [10,20,30,18,10,8,12,34,10,10,14,80], '棉朵BloomBaby · 技术事件等级判定总表（判定基准2025-11-01）')

w = wbk.create_sheet('差异与调整清单')
ADJ = []
for r in R:
    if r['adj'] or r['diff']:
        ADJ.append([r['eid'], '；'.join(r['adj']) if r['adj'] else '—', r['diff'] if r['diff'] else '一致',
                    f"自报{r['self_lv']}→判定{r['lvl']}", BASIS[r['eid']][:60]])
style_sheet(w, ['事件编号','调整规则','差异标注','自报→判定','判定依据摘要'], ADJ, [10,40,16,16,70], '升级/保底调整与自报差异清单')

w = wbk.create_sheet('汇总统计')
style_sheet(w, ['统计项','数值','口径'],
    [['事件总数',12,'附件01全部事件'],
     ['P1',cnt.get('P1',0),'INC-101/INC-102'],
     ['P2',cnt.get('P2',0),'INC-103/INC-104/INC-109'],
     ['P3',cnt.get('P3',0),'INC-105/INC-107/INC-108/INC-111/INC-112'],
     ['P4',cnt.get('P4',0),'INC-106/INC-110'],
     ['自报差异事件数',5,'SE-06：INC-101/102/105/109/111'],
     ['时长升级事件数',3,'SE-05①：INC-103/104/105'],
     ['保底P2事件数',2,'SE-05②：INC-103/INC-109']],
    [26,10,70], '汇总统计')
wbk.save(OUT)
print('sim deliverable saved')
