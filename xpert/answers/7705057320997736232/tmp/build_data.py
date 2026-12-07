#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057320997736232 · 需求预测工作流/记录需求调整依据（台账核对角度）
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
核对逻辑：模型基线 vs 已发布预测 的差异 ↔ 调整台账记录 的一致性审计。
所有 golden 数字由 wave04_master 引擎计算基线，已发布值为给定数据，差异率可复算。
"""
import json, os, sys
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave04'))
import wave04_master as M

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ SKU 与基线 ============
ROWS = []
for m in M.SKU_META:
    c = m[0]
    st = M.weekly_stats(c)
    ROWS.append(dict(sku=c, name=m[1], cat=m[2], cat2=m[3], life=m[4],
                     status=m[7], launch=m[8], mean12=st['mean12'],
                     baseline=M.baseline_forecast(c)))
R = {r['sku']: r for r in ROWS}

# ============ 已发布预测（Q4预测V2.0，人工调整后） ============
# published = round(baseline × (1+δ))，δ为发布时实际调整幅度
PUBLISHED_DELTA = {
 'BB-1000': 0.12, 'TK-100': -0.10, 'SW-01': 0.09, 'CM-Winter': 0.20,
 'BS-300': -0.06, 'TK-Xmas': 0.25, 'BB-Rain': -0.15, 'SW-60': -0.05,
 'NP-01': 0.035, 'FM-02': 0.02, 'HT-01': 0.015,
}
PUBLISHED = {}
for r in ROWS:
    c = r['sku']
    if c in PUBLISHED_DELTA:
        PUBLISHED[c] = round(r['baseline'] * (1 + PUBLISHED_DELTA[c]))
    else:
        PUBLISHED[c] = r['baseline']

# ============ 调整台账（9条记录） ============
# 字段：台账编号/SKU/记录幅度/依据类型/证据编号/调整人/调整日期/审批人
LEDGER = [
 dict(no='J-2025-001', sku='BB-1000', rec=-0.12 * -1, typ='事件驱动', ev='E-02',
      who='张明', date='2025-10-20', appr='李四'),
 dict(no='J-2025-002', sku='TK-100', rec=-0.07, typ='异常修正', ev='AR-2025-041',
      who='李娜', date='2025-10-22', appr='李四'),
 dict(no='J-2025-003', sku='SW-01', rec=0.09, typ='趋势修正', ev='E-07',
      who='王强', date='2025-10-23', appr=''),
 dict(no='J-2025-004', sku='BS-300', rec=-0.06, typ='异常修正', ev='AR-2025-042',
      who='张明', date='2025-10-24', appr='李四'),
 dict(no='J-2025-005', sku='TK-Xmas', rec=0.25, typ='经验判断', ev='口头反馈',
      who='李娜', date='2025-10-25', appr='周八'),
 dict(no='J-2025-006', sku='BB-Rain', rec=-0.15, typ='趋势修正', ev='E-07',
      who='王强', date='2025-10-26', appr='郑十'),
 dict(no='J-2025-007', sku='SW-60', rec=-0.05, typ='趋势修正', ev='E-07',
      who='王强', date='2025-10-26', appr='李四'),
 dict(no='J-2025-008', sku='SW-60', rec=-0.05, typ='趋势修正', ev='E-07',
      who='王强', date='2025-10-27', appr='李四'),
 dict(no='J-2025-009', sku='NB-Pull', rec=0.05, typ='市场情报', ev='E-09',
      who='王强', date='2025-10-28', appr='李四'),
]
# 修正 J-001 记录幅度（+12%，写成正值）
LEDGER[0]['rec'] = 0.12

TYP_VALID = {'事件驱动', '异常修正', '趋势修正', '新品爬坡', '市场情报'}
REG_THRESHOLD = 0.03
# 审批人-权限层级对照（附件04第二表）：计划专员=1 < 需求计划主管=2 < 供应链总监=3
PERSON_LEVEL = {'郑十': 1, '李四': 2, '周八': 3}
LEVEL_NAME = {1: '计划专员', 2: '需求计划主管', 3: '供应链总监'}

def appr_need_level(delta):
    a = abs(delta)
    return 1 if a <= 0.10 else (2 if a <= 0.20 else 3)

def actual_delta(sku):
    b = R[sku]['baseline']; p = PUBLISHED[sku]
    return (p - b) / b if b else 0.0

def appr_level(delta):
    return LEVEL_NAME[appr_need_level(delta)]

# 台账记录级核对
LEDGER_CHECK = []
for j in LEDGER:
    sku = j['sku']; ad = actual_delta(sku)
    fields_ok = all([j['no'], sku, j['rec'] is not None, j['typ'], j['ev'], j['who'], j['date'], j['appr']])
    typ_ok = j['typ'] in TYP_VALID
    ev_ok = bool(j['ev'])
    rec_diff = abs(j['rec'] - ad) * 100  # 百分点
    mag_ok = rec_diff <= 2.0
    need_lv = appr_need_level(ad)
    need_appr = LEVEL_NAME[need_lv]
    appr_lv = PERSON_LEVEL.get(j['appr'], 0)
    appr_ok = appr_lv >= need_lv  # 审批人层级不得低于所需层级（越级审批不算权限违规）
    # 判定（按优先级）
    if abs(ad) < REG_THRESHOLD:
        verdict = '空登记'
        reason = f'该SKU实际差异{ad*100:+.1f}%<3%登记阈值，记录冗余（RC-007）'
    elif not fields_ok:
        verdict = '记录不完整'
        reason = '必填字段缺失（审批人为空），不满足RC-002（RC-002）'
    elif not typ_ok or (j['typ'] == '经验判断') or not ev_ok:
        verdict = '依据不足'
        reason = '依据类型超出字典或无证据编号，经验判断无书面说明（RC-003）'
    elif not appr_ok:
        verdict = '审批权限违规'
        reason = f"|差异|={abs(ad)*100:.1f}%应由{need_appr}审批，记录审批人为{j['appr'] or '空'}（RC-005）"
    elif not mag_ok:
        verdict = '幅度不符'
        reason = f"台账幅度{j['rec']*100:+.0f}%与实际差异{ad*100:+.1f}%相差{rec_diff:.1f}pp>2pp（RC-004）"
    else:
        verdict = '一致'
        reason = '记录完整、依据有效、幅度与审批相符（RC-002~005）'
    LEDGER_CHECK.append(dict(j, actual=ad, need_appr=need_appr, rec_diff_pp=round(rec_diff, 2),
                             verdict=verdict, reason=reason))

# SKU级核对
SKU_CHECK = []
for r in ROWS:
    sku = r['sku']; ad = actual_delta(sku); b = r['baseline']; p = PUBLISHED[sku]
    recs = [c for c in LEDGER_CHECK if c['sku'] == sku]
    need_reg = abs(ad) >= REG_THRESHOLD
    if not need_reg and not recs:
        verdict = '无调整' if ad == 0 else '差异未达登记阈值'
        note = '预测与基线一致，无需登记' if ad == 0 else f'差异{ad*100:+.1f}%<3%，属模型正常波动，无需登记（RC-001）'
    elif need_reg and not recs:
        verdict = '漏登记'
        note = f'差异{ad*100:+.1f}%≥3%属人工调整，但台账无记录（RC-001）'
    elif recs and not need_reg:
        verdict = '空登记'
        note = '台账有记录但实际差异<3%（RC-007）'
    else:
        # 有记录且达阈值：取最严重问题
        vs = [c['verdict'] for c in recs]
        if '重复登记' in vs or len(recs) > 1:
            verdict = '重复登记'
            note = f"同SKU同周期{len(recs)}条记录，按RC-006保留首次{recs[0]['no']}，其余标记重复"
        else:
            c = recs[0]
            verdict = c['verdict']
            note = c['reason']
    SKU_CHECK.append(dict(sku=sku, name=r['name'], cat=r['cat'], baseline=b, published=p,
                          diff=p - b, delta_pct=round(ad * 100, 2), need_reg=need_reg,
                          recs=[c['no'] for c in recs], verdict=verdict, note=note))

# 重复登记标记：J-008 是 SW-60 第二条
for c in LEDGER_CHECK:
    if c['no'] == 'J-2025-008':
        c['verdict'] = '重复登记'
        c['reason'] = '同SKU同周期第二条记录，按RC-006保留首次J-2025-007，此条标记重复'
# SW-60 SKU级结论改为"重复登记已标记"
for s in SKU_CHECK:
    if s['sku'] == 'SW-60':
        s['verdict'] = '重复登记已标记'
        s['note'] = '台账J-2025-007/J-2025-008两条记录，按RC-006保留首次，差异-5.0%本身已登记'

HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
            elif isinstance(v, int) and j > 2: c.number_format = '#,##0'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 SKU主数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU主数据'
hdr = ['SKU编码', '商品名称', '品类', '生命周期', '状态', '上架日期']
data = [[r['sku'], r['name'], r['cat'], r['life'], r['status'],
         r['launch'].isoformat() if r['launch'] else '—'] for r in ROWS]
style_sheet(ws, hdr, data, [12, 22, 9, 9, 9, 12],
 '棉朵BloomBaby · 需求调整依据台账核对项目 · 附件01 SKU主数据（基准日2025-11-01）')
wb.save(os.path.join(ATT, '附件01_SKU主数据.xlsx'))

# ---------- 附件02 模型基线预测 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '模型基线预测'
hdr = ['SKU编码', '商品名称', '原始周均(件/周)', 'Q4季节指数', '预测周期(周)', '模型基线Q4预测(件)', '基线口径']
data = []
for r in ROWS:
    if M.is_new(r['sku']):
        note = '新品：首个完整周销量×13×指数'
        rw = round(r['mean12'] * 12, 0)  # not used; show first week
        rw = M.WEEKLY_SALES[r['sku']][-1]
    else:
        note = '原始近12周周均×13×指数（未清洗）'
        rw = round(M.baseline_weekly_raw(r['sku']), 2)
    data.append([r['sku'], r['name'], rw, M.idx(r['sku']), M.HORIZON_WEEKS, r['baseline'], note])
style_sheet(ws, hdr, data, [12, 22, 14, 10, 12, 16, 44],
 '棉朵BloomBaby · 附件02 模型基线预测（Q4预测V1.0，2025-10-15发布）',
 notes=['口径说明：①模型基线=统计模型原始输出，未做人工调整；②预测周期=未来13周（2025-11-03~2026-02-01）；③新品TK-Xmas原始周均列示首个完整周销量52件。'])
wb.save(os.path.join(ATT, '附件02_模型基线预测.xlsx'))

# ---------- 附件03 已发布预测 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '已发布预测'
hdr = ['SKU编码', '商品名称', '模型基线Q4预测(件)', '已发布Q4预测(件)', '差异量(件)', '差异率', '是否达登记阈值(|差异|≥3%)']
data = []
for s in SKU_CHECK:
    data.append([s['sku'], s['name'], s['baseline'], s['published'], s['diff'],
                 f"{s['delta_pct']:+.2f}%", '是' if s['need_reg'] else '否'])
style_sheet(ws, hdr, data, [12, 22, 18, 16, 12, 10, 18],
 '棉朵BloomBaby · 附件03 已发布预测（Q4预测V2.0，2025-10-31发布，含人工调整）',
 notes=['口径说明：①已发布预测=模型基线经人工调整后的发布值；②差异率=(已发布-基线)/基线；③|差异率|≥3%视为人工调整，须在附件04台账中有对应记录（RC-001）。'])
wb.save(os.path.join(ATT, '附件03_已发布预测.xlsx'))

# ---------- 附件04 需求调整台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '调整台账'
hdr = ['台账编号', 'SKU编码', '商品名称', '调整幅度', '依据类型', '证据编号', '调整人', '调整日期', '审批人', '登记说明']
data = []
for j in LEDGER:
    note = ''
    if j['no'] == 'J-2025-003': note = '趋势修正申请，周均证据见附件02周度摘要'
    if j['no'] == 'J-2025-005': note = '新品爬坡上调，依据类型"经验判断"，证据编号为口头反馈非书面编号'
    if j['no'] == 'J-2025-008': note = '与J-2025-007同SKU同周期重复登记'
    data.append([j['no'], j['sku'], R[j['sku']]['name'], f"{j['rec']*100:+.0f}%", j['typ'],
                 j['ev'] or '—', j['who'], j['date'], j['appr'] or '—', note])
style_sheet(ws, hdr, data, [13, 10, 20, 10, 10, 14, 10, 12, 10, 44],
 '棉朵BloomBaby · 附件04 需求调整台账（Q4预测V2.0调整登记，2025-10-16~10-31）',
 notes=['口径说明：①台账为人工调整的登记载体，幅度为相对模型基线的百分比；②必填字段：台账编号/SKU/幅度/依据类型/证据编号/调整人/日期/审批人（RC-002）；③依据类型限事件驱动/异常修正/趋势修正/新品爬坡/市场情报（RC-003）。'])
ws2 = wb.create_sheet('审批人权限对照')
hdr2 = ['审批人', '权限层级', '可审批幅度范围']
data2 = [['郑十', '计划专员', '|差异幅度|≤10%'], ['李四', '需求计划主管', '10%<|差异幅度|≤20%'],
         ['周八', '供应链总监', '|差异幅度|>20%']]
style_sheet(ws2, hdr2, data2, [10, 14, 22],
 '棉朵BloomBaby · 审批人权限对照（RC-005）',
 notes=['说明：审批人层级不得低于调整幅度所需层级；越级审批（高层级审批低幅度调整）不构成权限违规。'])
wb.save(os.path.join(ATT, '附件04_需求调整台账.xlsx'))

# ---------- 附件05 调整登记与核对规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核对规则'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
 ['RC-001', '登记阈值', '|已发布预测-模型基线|/模型基线 ≥3%→视为人工调整，须在台账有对应记录；<3%→模型正常波动，不要求登记'],
 ['RC-002', '必填字段', '台账记录须含：台账编号/SKU编码/调整幅度/依据类型/证据编号/调整人/调整日期/审批人，缺任一→记录不完整'],
 ['RC-003', '依据类型与证据', '依据类型限：事件驱动/异常修正/趋势修正/新品爬坡/市场情报；字典外类型或"经验判断"无书面说明编号→依据不足'],
 ['RC-004', '幅度一致性', '|台账记录幅度-实际差异幅度|>2个百分点→幅度不符'],
 ['RC-005', '审批权限', '|差异幅度|≤10%→计划专员；10%<|幅度|≤20%→需求计划主管；>20%→供应链总监；审批人层级不足→审批权限违规'],
 ['RC-006', '重复登记', '同一SKU同一周期多条台账记录→保留首次提交，其余标记重复登记'],
 ['RC-007', '空登记', '台账记录存在但该SKU实际差异<3%（含0）→空登记（冗余记录）'],
 ['RC-008', '交付要求', '输出《需求调整依据台账核对表》：逐SKU核对结论+台账记录核对+违规与整改清单'],
]
style_sheet(ws, hdr, rules, [10, 16, 100],
 '棉朵BloomBaby · 需求调整依据台账核对项目 · 附件05 调整登记与核对规则',
 notes=['说明：核对顺序=登记阈值判定→台账匹配→字段完整性→依据有效性→审批权限→幅度一致性→重复/空登记标记。'])
wb.save(os.path.join(ATT, '附件05_调整登记与核对规则.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '逐SKU核对表'
hdr = ['SKU编码', '商品名称', '品类', '模型基线(件)', '已发布预测(件)', '差异量(件)', '差异率', '达登记阈值', '台账记录', '核对结论', '问题说明']
data = []
for s in SKU_CHECK:
    data.append([s['sku'], s['name'], s['cat'], s['baseline'], s['published'], s['diff'],
                 f"{s['delta_pct']:+.2f}%", '是' if s['need_reg'] else '否',
                 '、'.join(s['recs']) if s['recs'] else '—', s['verdict'], s['note']])
style_sheet(ws, hdr, data, [11, 20, 9, 13, 14, 10, 9, 11, 16, 18, 60],
 '棉朵BloomBaby · 需求调整依据台账核对表 · 逐SKU核对（基准日2025-11-01）',
 notes=['口径：差异率=(已发布-基线)/基线；达登记阈值=|差异率|≥3%（RC-001）；核对结论按RC-001~007判定。'])
ws2 = wb.create_sheet('台账记录核对')
hdr2 = ['台账编号', 'SKU编码', '记录幅度', '实际差异幅度', '幅度差(pp)', '必填字段', '依据类型', '审批权限', '核对结论', '结论原因']
data2 = []
for c in LEDGER_CHECK:
    data2.append([c['no'], c['sku'], f"{c['rec']*100:+.0f}%", f"{c['actual']*100:+.2f}%",
                  c['rec_diff_pp'], '完整' if all([c['no'],c['sku'],c['rec'] is not None,c['typ'],c['ev'],c['who'],c['date'],c['appr']]) else '缺失',
                  '有效' if c['typ'] in TYP_VALID and c['ev'] else '不足',
                  f"{j['appr']}({PERSON_LEVEL.get(j['appr'],0)}) / 应为{c['need_appr']}",
                  c['verdict'], c['reason']])
style_sheet(ws2, hdr2, data2, [13, 10, 10, 13, 10, 10, 10, 22, 13, 56],
 '棉朵BloomBaby · 台账记录核对（9条记录）')
ws3 = wb.create_sheet('违规与整改清单')
hdr3 = ['序号', '问题类型', '涉及SKU/记录', '规则', '整改建议']
issues = []
i = 1
for s in SKU_CHECK:
    if s['verdict'] == '漏登记':
        issues.append([i, '漏登记', f"{s['sku']} {s['name']}（差异{s['delta_pct']:+.1f}%）", 'RC-001',
                       '补登记调整台账，补充依据类型/证据编号/审批人；差异≥3%属人工调整不可缺省']); i += 1
    elif s['verdict'] == '空登记':
        issues.append([i, '空登记', f"{s['sku']} {s['name']}（记录{[c['no'] for c in LEDGER_CHECK if c['sku']==s['sku']] }，实际差异{s['delta_pct']:+.1f}%）", 'RC-007',
                       '核实该调整是否实际执行；未执行则撤销记录，已执行则更正已发布预测']); i += 1
for c in LEDGER_CHECK:
    if c['verdict'] == '幅度不符':
        issues.append([i, '幅度不符', f"{c['no']} {c['sku']}（记录{c['rec']*100:+.0f}% vs 实际{c['actual']*100:+.1f}%）", 'RC-004',
                       '更正台账幅度或复核已发布预测取值，确保台账与发布值一致']); i += 1
    elif c['verdict'] == '记录不完整':
        issues.append([i, '记录不完整', f"{c['no']} {c['sku']}（缺审批人）", 'RC-002',
                       '补齐审批人字段并确认审批层级与幅度匹配']); i += 1
    elif c['verdict'] == '依据不足':
        issues.append([i, '依据不足', f"{c['no']} {c['sku']}（经验判断无书面说明）", 'RC-003',
                       '补充书面依据（异常报告/事件证据编号）或将依据类型更正为字典内类型']); i += 1
    elif c['verdict'] == '审批权限违规':
        issues.append([i, '审批权限违规', f"{c['no']} {c['sku']}（|差异|={abs(c['actual'])*100:.1f}%，审批人={c['appr']}）", 'RC-005',
                       '按幅度提交需求计划主管补充审批，或更正审批人字段']); i += 1
    elif c['verdict'] == '重复登记':
        issues.append([i, '重复登记', f"{c['no']} {c['sku']}（与首次记录重复）", 'RC-006',
                       '保留首次提交记录，本条标记作废归档']); i += 1
style_sheet(ws3, hdr3, issues, [6, 14, 50, 10, 66],
 '棉朵BloomBaby · 违规与整改清单（8项问题）')
wb.save(os.path.join(DEL, '需求调整依据台账核对表.xlsx'))

json.dump(dict(rows=ROWS, published=PUBLISHED, ledger=LEDGER_CHECK, sku_check=SKU_CHECK,
               summary=dict(sku_total=len(ROWS), ledger_total=len(LEDGER_CHECK),
                            need_reg=sum(1 for s in SKU_CHECK if s['need_reg']),
                            issues=len(issues))),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('done. issues:', len(issues))
for s in SKU_CHECK:
    if s['verdict'] not in ('无调整', '差异未达登记阈值'):
        print(s['sku'], s['delta_pct'], s['verdict'], s['recs'])
for c in LEDGER_CHECK:
    print(c['no'], c['sku'], c['verdict'])
