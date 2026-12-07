#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056387861270281 供应商绩效与退出工作流 > 计算供应商质量指标
场景：2025Q3供应商质量绩效季评（基准日2025-11-01），7家直接供应商。
数据源：tmp/wave23/wave23_master.json（共享主数据）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
from xlsx_common import style_header, autowidth, write_title, wrap_all
import openpyxl

BASE = "/Users/pray/project/xpert/answers/7705056387861270281"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

M = json.load(open("/Users/pray/project/xpert/tmp/wave23/wave23_master.json"))
SUP = {s['code']: s for s in M['suppliers']}
SKU = {s['code']: s for s in M['skus']}
LOTS = M['lots']; COMPS = M['complaints']; CAPAS = M['capas']; POS = M['pos']
QAGG = M['agg']['quality']

# 质量考核供应商 = Q3有检验批次的直接供应商
Q_SUPS = [s for s in QAGG.keys()]
GRADE_CN = {'A':'优秀','B':'良好','C':'合格','D':'不合格'}

# ============ 附件01 来料检验批次台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "检验批次台账"
write_title(ws, "2025Q3发货批次来料检验台账（检验日期2025-07-08~10-06，基准日2025-11-01）", 12)
ws.append([])
ws.append(["检验单号","采购PO号","供应商编码","供应商名称","SKU编码","商品名称","批次数量","抽样数量","致命缺陷数","严重缺陷数","轻微缺陷数","检验日期"])
style_header(ws, ws.max_row, 12)
for L in sorted(LOTS, key=lambda x: x['inspect_date']):
    ws.append([L['lot_id'], L['po_id'], L['supplier'], SUP[L['supplier']]['name'], L['sku'],
               SKU[L['sku']]['name'], L['batch_qty'], L['sample_size'], L['crit'], L['major'], L['minor'], L['inspect_date']])
autowidth(ws, [13,13,10,26,10,18,10,10,10,10,10,12]); wrap_all(ws, 3)
wb.save(os.path.join(ATT, "附件01_来料检验批次台账.xlsx"))

# ============ 附件02 客诉与CAPA记录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "质量客诉明细"
write_title(ws, "2025Q3质量客诉记录（渠道退货/买家反馈归集，基准日2025-11-01）", 9)
ws.append([])
ws.append(["客诉单号","客诉日期","供应商编码","供应商名称","SKU编码","渠道","问题分类","涉及数量","处理状态"])
style_header(ws, ws.max_row, 9)
for c in sorted(COMPS, key=lambda x: x['date']):
    ws.append([c['cid'], c['date'], c['supplier'], SUP[c['supplier']]['name'], c['sku'],
               c['channel'], c['category'], c['qty'], c['status']])
autowidth(ws, [13,12,10,26,10,14,12,10,10]); wrap_all(ws, 3)
ws2 = wb.create_sheet("CAPA明细")
write_title(ws2, "2025Q3 CAPA纠正预防措施记录（基准日2025-11-01）", 10)
ws2.append([])
ws2.append(["CAPA编号","供应商编码","供应商名称","来源","关联客诉","SKU编码","问题描述","发起日期","要求关闭日","实际关闭日","状态"])
style_header(ws2, ws2.max_row, 11)
for c in sorted(CAPAS, key=lambda x: x['capa_id']):
    ws2.append([c['capa_id'], c['supplier'], SUP[c['supplier']]['name'], c['source'], c['ref'],
                c['sku'], c['issue'], c['open_date'], c['due_date'], c['close_date'] or '—', c['status']])
autowidth(ws2, [13,10,24,10,13,10,26,12,12,12,12]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件02_质量客诉与CAPA记录.xlsx"))

# ============ 附件03 季度发货量汇总 ============
# Q3发货量 = 实际发货日在2025-07-01~09-30的PO发货量（与agg口径一致）
from datetime import date
ship_q3 = {}
for p in POS:
    d = date.fromisoformat(p['actual'])
    if date(2025,7,1) <= d <= date(2025,9,30) and p['item_type']=='SKU':
        k = (p['supplier'], p['item'])
        ship_q3[k] = ship_q3.get(k, 0) + p['shipped']
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Q3发货量汇总"
write_title(ws, "2025Q3（2025-07-01~09-30）供应商发货量汇总（单位：销售单位/件）", 6)
ws.append([])
ws.append(["供应商编码","供应商名称","SKU编码","商品名称","Q3发货量","备注"])
style_header(ws, ws.max_row, 6)
rows = []
for sup_code in Q_SUPS:
    skus = sorted({k[1] for k in ship_q3 if k[0]==sup_code})
    for sku in skus:
        rows.append([sup_code, SUP[sup_code]['name'], sku, SKU[sku]['name'], ship_q3[(sup_code,sku)], ''])
    rows.append([sup_code, SUP[sup_code]['name'], '—','小计', sum(v for (s,_),v in ship_q3.items() if s==sup_code), ''])
for r in rows: ws.append(r)
ws.append([])
ws.append(["合计","—","—","—", sum(ship_q3.values()), ""])
autowidth(ws, [11,26,10,20,12,10]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
write_title(ws2, "发货量口径", 2)
ws2.append([]); ws2.append(["项目","口径"])
style_header(ws2, ws2.max_row, 2)
for k,v in [
 ("统计窗口","PO实际发货日（仓库签收出库日）落在2025-07-01~2025-09-30"),
 ("发货量","该批PO的发货数量合计（到货数量，未扣质量扣款）"),
 ("用途","客诉PPM分母=供应商Q3发货量合计；仅统计直接采购SKU（间接包装/五金不在本表）"),
 ("数据源","ERP采购订单发货记录2025-10月结账口径"),
]: ws2.append([k,v])
autowidth(ws2, [14,90]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件03_季度发货量汇总.xlsx"))

# ============ 附件04 质量指标计算规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "指标规则"
write_title(ws, "供应商质量指标计算规则 QC-2025-Q3（2025-11版）", 5)
ws.append([])
ws.append(["规则编号","规则内容","判定/计算条件","分母口径","权威参数"])
style_header(ws, ws.max_row, 5)
rules = [
 ("QC-01","批次判定：致命缺陷=0 且 严重缺陷≤档位上限 且 轻微缺陷≤档位上限 → 合格；否则不合格","抽样缺陷数 vs 档位上限","批次=一个PO发货批次的到货检验","档位表见下"),
 ("QC-02","抽样方案：按批次数量分档确定样本量与缺陷上限","批量≤500→样本20/严重≤1/轻微≤3；501~2000→50/2/6；2001~6000→80/3/10；>6000→125/5/16","致命缺陷上限恒为0","见下表"),
 ("QC-03","批次一次交验合格率 = 合格批次数 ÷ 检验批次数 ×100%","分母=该供应商台账全部检验批次（共96批）","批次口径，非件数","—"),
 ("QC-04","检验缺陷率 =（致命+严重+轻微缺陷合计）÷ 抽样数量合计 ×100%","分子=三类缺陷数之和","抽样口径","—"),
 ("QC-05","客诉PPM = 客诉涉及数量合计 ÷ 供应商Q3发货量 ×1,000,000","分母=附件03发货量","件数口径","—"),
 ("QC-06","CAPA按期关闭率 = 要求关闭日内实际关闭的CAPA数 ÷ 已关闭CAPA数 ×100%；未关闭/逾期未关闭不计入分母，单列","按期=实际关闭日≤要求关闭日","已关闭CAPA口径","—"),
 ("QC-07","质量等级：A优秀/B良好/C合格/D不合格，按下表逐级判定","见下表","—","—"),
 ("QC-08","考核范围：台账全部检验批次（检验日期2025-07-08~10-06，为2025Q3发货批次的到货检验，含10月上旬检验批次）；仅统计有检验批次的直接采购SKU供应商；间接供应商（包装/五金）不做来料质量考核","—","—","—"),
]
for r in rules: ws.append(list(r))
autowidth(ws, [10, 60, 50, 26, 14]); wrap_all(ws, 3)
ws2 = wb.create_sheet("抽样档位表")
write_title(ws2, "抽样方案档位表（QC-02）", 5)
ws2.append([]); ws2.append(["批次数量区间","样本量","致命上限","严重上限","轻微上限"])
style_header(ws2, ws2.max_row, 5)
for r in [("≤500",20,0,1,3),("501~2000",50,0,2,6),("2001~6000",80,0,3,10),(">6000",125,0,5,16)]:
    ws2.append(list(r))
autowidth(ws2, [14,10,10,10,10]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("质量等级")
write_title(ws3, "质量等级判定表（QC-07，自上而下命中即停）", 5)
ws3.append([]); ws3.append(["等级","批次一次交验合格率","客诉PPM","CAPA按期关闭率","判定说明"])
style_header(ws3, ws3.max_row, 5)
for r in [
 ("A 优秀","≥95%","≤1,100","≥90%","三项同时满足"),
 ("B 良好","≥90%","≤1,500","≥80%","未达A但三项同时满足B线"),
 ("C 合格","≥85%","≤2,000","≥60%","未达B但三项同时满足C线"),
 ("D 不合格","其余情形","—","—","任一项低于C线或多项不达标"),
]: ws3.append(list(r))
autowidth(ws3, [10, 24, 12, 16, 40]); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, "附件04_质量指标计算规则.xlsx"))

# ============ 附件05 供应商与SKU主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "供应商主数据"
write_title(ws, "供应商主数据（2025-11-01快照）", 8)
ws.append([])
ws.append(["供应商编码","供应商名称","类目范围","类型","国家","评级","状态","标准交期(天)"])
style_header(ws, ws.max_row, 8)
for s in M['suppliers']:
    ws.append([s['code'], s['name'], s['scope'], s['type'], s['country'], s['rating'], s['status'], s['lead_days']])
autowidth(ws, [11,28,34,8,8,8,22,14]); wrap_all(ws, 3)
ws2 = wb.create_sheet("SKU供应商映射")
write_title(ws2, "SKU-供应商映射（主供关系）", 4)
ws2.append([]); ws2.append(["供应商编码","供应商名称","供应SKU","SKU名称"])
style_header(ws2, ws2.max_row, 4)
for sup_code, skus in M['sku_sup'].items():
    for sku in skus:
        ws2.append([sup_code, SUP[sup_code]['name'], sku, SKU[sku]['name']])
autowidth(ws2, [11,28,12,22]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件05_供应商与SKU主数据.xlsx"))

# ============ Deliverable ============
def grade_of(s):
    v = QAGG[s]
    if v['lot_pass_rate'] >= 95 and v['ppm_cust'] <= 1100 and v['capa_rate'] >= 90: return 'A'
    if v['lot_pass_rate'] >= 90 and v['ppm_cust'] <= 1500 and v['capa_rate'] >= 80: return 'B'
    if v['lot_pass_rate'] >= 85 and v['ppm_cust'] <= 2000 and v['capa_rate'] >= 60: return 'C'
    return 'D'

wb = openpyxl.Workbook()
ws = wb.active; ws.title = "指标汇总"
write_title(ws, "2025Q3供应商质量指标汇总与评级（基准日2025-11-01）", 12)
ws.append([])
ws.append(["供应商编码","供应商名称","检验批次","合格批次","批次一次交验合格率(%)","致命缺陷","严重缺陷","轻微缺陷","抽样合计","检验缺陷率(%)",
           "客诉数","客诉涉及数量","Q3发货量","客诉PPM","CAPA已关闭/按期","CAPA按期关闭率(%)","质量等级"])
style_header(ws, ws.max_row, 17)
for s in Q_SUPS:
    v = QAGG[s]
    g = grade_of(s)
    ws.append([s, SUP[s]['name'], v['lots'], v['pass_lots'], v['lot_pass_rate'], v['crit'], v['major'], v['minor'],
               v['tot_sample'], v['defect_rate'], v['comp_cnt'], v['comp_qty'], v['ship_q3'], v['ppm_cust'],
               f"{v['capa_ontime']}/{v['capa_closed']}", v['capa_rate'], f"{g} {GRADE_CN[g]}"])
autowidth(ws, [11,26,10,10,16,10,10,10,10,12,9,12,11,10,14,14,10]); wrap_all(ws, 3)

ws2 = wb.create_sheet("缺陷分布")
write_title(ws2, "缺陷分布分析（2025Q3，分母=各供应商抽样合计）", 6)
ws2.append([]); ws2.append(["供应商编码","供应商名称","致命缺陷数","严重缺陷数","轻微缺陷数","缺陷合计","检验缺陷率(%)"])
style_header(ws2, ws2.max_row, 7)
for s in Q_SUPS:
    v = QAGG[s]
    ws2.append([s, SUP[s]['name'], v['crit'], v['major'], v['minor'], v['tot_def'], v['defect_rate']])
autowidth(ws2, [11,26,12,12,12,11,14]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("不合格批次清单")
write_title(ws3, "Q3不合格检验批次清单（判定依据QC-01/QC-02）", 9)
ws3.append([]); ws3.append(["检验单号","PO号","供应商","SKU","批次数量","样本量","致命","严重","轻微","不合格原因"])
style_header(ws3, ws3.max_row, 10)
def band_limit(bq):
    if bq <= 500: return (20,0,1,3)
    if bq <= 2000: return (50,0,2,6)
    if bq <= 6000: return (80,0,3,10)
    return (125,0,5,16)
for L in sorted([l for l in LOTS if l['judge']=='不合格'], key=lambda x:x['inspect_date']):
    _,cl,sl,ml = band_limit(L['batch_qty'])
    reason = []
    if L['crit']>0: reason.append('致命缺陷>0')
    if L['major']>sl: reason.append(f"严重{L['major']}>{sl}")
    if L['minor']>ml: reason.append(f"轻微{L['minor']}>{ml}")
    ws3.append([L['lot_id'], L['po_id'], SUP[L['supplier']]['name'], L['sku'], L['batch_qty'], L['sample_size'],
                L['crit'], L['major'], L['minor'], '；'.join(reason)])
autowidth(ws3, [13,13,22,10,10,9,8,8,8,30]); wrap_all(ws3, 3)
ws4 = wb.create_sheet("评级与建议")
write_title(ws4, "质量等级评定与改善建议", 4)
ws4.append([]); ws4.append(["供应商编码","供应商名称","质量等级","改善建议"])
style_header(ws4, ws4.max_row, 4)
for s in Q_SUPS:
    v = QAGG[s]; g = grade_of(s)
    if g == 'D':
        adv = '启动质量整改/退出评估：批次合格率%.1f%%、客诉PPM %.1f、CAPA按期率%.0f%%均不达标，冻结新单扩面，要求30天内提交8D整改并通过复验' % (v['lot_pass_rate'], v['ppm_cust'], v['capa_rate'])
    elif g == 'C':
        adv = '预警管理：CAPA按期率%.0f%%偏低、缺陷率%.2f%%偏高，要求60天内完成CAPA清理与来料检验强化，纳入月度质量审核' % (v['capa_rate'], v['defect_rate'])
    elif g == 'B':
        adv = '保持监控：客诉PPM %.1f 接近A线，持续跟踪批次质量，维持现有来料检验频次' % v['ppm_cust']
    else:
        adv = '优秀供应商：维持现有质量协议，可适当降低抽样比例（向供应商反馈）'
    ws4.append([s, SUP[s]['name'], f"{g} {GRADE_CN[g]}", adv])
autowidth(ws4, [11,26,12,80]); wrap_all(ws4, 3)
wb.save(os.path.join(DEL, "2025Q3供应商质量指标季评报告.xlsx"))

# ============ derived.json ============
derived = dict(
    quality={s: dict(QAGG[s], grade=grade_of(s)) for s in Q_SUPS},
    fail_lots=[dict(lot_id=l['lot_id'], supplier=l['supplier'], sku=l['sku'], batch=l['batch_qty'],
                    sample=l['sample_size'], crit=l['crit'], major=l['major'], minor=l['minor'],
                    date=l['inspect_date']) for l in LOTS if l['judge']=='不合格'],
    totals=dict(lots=len(LOTS), pass_lots=sum(1 for l in LOTS if l['judge']=='合格'),
                complaints=len(COMPS), capas=len(CAPAS)),
)
json.dump(derived, open(os.path.join(TMP, "derived.json"), "w"), ensure_ascii=False, indent=1)
print("quality grades:", {s: derived['quality'][s]['grade'] for s in Q_SUPS})
print("fail lots:", len(derived['fail_lots']), "deliverable+5 attachments done")
