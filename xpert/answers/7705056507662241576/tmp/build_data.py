#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056507662241576 · 需求预测工作流/记录需求调整依据（申请核验角度）
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由 wave04_master 引擎实际计算，保证可复算。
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

# ============ SKU 基线与证据数据 ============
ROWS = []
for m in M.SKU_META:
    c = m[0]
    st = M.weekly_stats(c)
    first_full = next((v for v in M.WEEKLY_SALES[c] if v > 0), 0) if M.is_new(c) else None
    ROWS.append(dict(
        sku=c, name=m[1], cat=m[2], cat2=m[3], life=m[4], cost=m[5], price=m[6],
        status=m[7], launch=m[8], idx=M.idx(c), is_new=M.is_new(c),
        mean12=st['mean12'], mean4=st['mean4'], sale4=st['sale4'],
        ret4=st['ret4'], ret_rate4=st['ret_rate4'], ret_rate12=st['ret_rate12'],
        raw_weekly=M.baseline_weekly_raw(c), first_full=first_full,
        baseline=M.baseline_forecast(c),
    ))
R = {r['sku']: r for r in ROWS}

# ============ 调整申请单（9份） ============
REQUESTS = [
 dict(no='R-2025-101', date='2025-10-20', sku='BB-1000', typ='事件驱动', delta=0.18, cycle='Q4整体',
      applicant='供应链计划-张明', reason='FBA美西断货+TikTok US下架致近3周销量截断，断货回补需求被低估，海运补货ETA2025-12-09',
      evidence='E-02、E-05', note=''),
 dict(no='R-2025-102', date='2025-10-22', sku='TK-100', typ='异常修正', delta=-0.12, cycle='Q4整体',
      applicant='商品计划-李娜', reason='10-21达人直播致W12销量940件约为常态2.7倍，异常识别报告建议剔除尖峰周',
      evidence='AR-2025-041、E-03', note=''),
 dict(no='R-2025-103', date='2025-10-23', sku='CM-Winter', typ='趋势修正', delta=0.25, cycle='Q4整体',
      applicant='渠道运营-王强', reason='近4周周均422.5件较12周均325.9件高29.6%，冬装爬坡超预期',
      evidence='E-07、附件02统计摘要', note=''),
 dict(no='R-2025-104', date='2025-10-24', sku='SW-01', typ='趋势修正', delta=0.08, cycle='Q4整体',
      applicant='商品计划-李娜', reason='近4周周均447.5件较12周均353.8件高26.5%，睡袋冬季需求前置',
      evidence='E-07、附件02统计摘要', note=''),
 dict(no='R-2025-105', date='2025-10-25', sku='BS-300', typ='异常修正', delta=-0.15, cycle='Q4整体',
      applicant='供应链计划-张明', reason='近4周退货率9.7%超类目基准4.0%达5.7个百分点，批次B2409退货集中',
      evidence='AR-2025-042、E-06', note=''),
 dict(no='R-2025-106', date='2025-10-26', sku='TK-Xmas', typ='新品爬坡', delta=0.30, cycle='Q4整体',
      applicant='商品计划-李娜', reason='圣诞新品首周52件，爬坡曲线显示Q4为唯一销售窗口，申请按爬坡平台期上调',
      evidence='E-05、E-10', note=''),
 dict(no='R-2025-107', date='2025-10-27', sku='FM-02', typ='事件驱动', delta=0.22, cycle='Q4整体',
      applicant='渠道运营-王强', reason='开学季（2026-02）备货前置叠加辅食机内容种草，申请上调Q4预测',
      evidence='E-09', note=''),
 dict(no='R-2025-108', date='2025-10-28', sku='NB-Pull', typ='市场情报', delta=0.10, cycle='Q4整体',
      applicant='渠道运营-王强', reason='听说竞品纸尿裤断货，拉拉裤可能承接溢出需求',
      evidence='无（口头反馈）', note='未附书面证据'),
 dict(no='R-2025-109', date='2025-10-30', sku='BB-1000', typ='事件驱动', delta=0.15, cycle='Q4整体',
      applicant='供应链计划-张明', reason='同R-2025-101断货回补理由，补充欧洲仓动销佐证',
      evidence='E-02', note='与R-2025-101同SKU同周期'),
]

# ============ 核验结果（由规则推导，脚本内固化保证一致） ============
# 规则: ①重复→驳回 ②依据缺失(市场情报无书面)→退回 ③幅度超上限→驳回 ④通过→采纳
CAP = {'事件驱动': (0.20, None), '异常修正': (0.15, -0.15), '趋势修正': (0.10, -0.10),
       '新品爬坡': (0.30, None), '市场情报': (0.10, -0.10)}
seen = {}
VERDICTS = []
for q in REQUESTS:
    v = dict(q)
    key = q['sku']
    if key in seen:
        v.update(verdict='驳回', reason='同SKU同周期重复申请，以首次提交R-2025-101为准（ADJ-003）',
                 approved=None, adjusted=None, approver=None)
    elif q['typ'] == '市场情报' and '无' in q['evidence']:
        v.update(verdict='退回补充材料', reason='市场情报类申请须附书面证据编号，口头反馈不予受理（ADJ-002/ADJ-007）',
                 approved=None, adjusted=None, approver=None)
    else:
        up_cap, lo_cap = CAP[q['typ']]
        over = q['delta'] > up_cap or (lo_cap is not None and q['delta'] < lo_cap)
        if over:
            v.update(verdict='驳回', reason=f"申请幅度{q['delta']*100:+.0f}%超出{q['typ']}上限（ADJ-003），可按上限重新提交",
                     approved=None, adjusted=None, approver=None)
        else:
            ad = round(R[q['sku']]['baseline'] * (1 + q['delta']))
            lvl = '计划专员' if abs(q['delta']) <= 0.10 else ('需求计划主管' if abs(q['delta']) <= 0.20 else '供应链总监')
            v.update(verdict='采纳', reason='依据齐全且幅度未超上限', approved=q['delta'],
                     adjusted=ad, approver=lvl)
    seen[key] = q['no']
    VERDICTS.append(v)

APPROVED = [v for v in VERDICTS if v['verdict'] == '采纳']
REJECTED = [v for v in VERDICTS if v['verdict'] == '驳回']
RETURNED = [v for v in VERDICTS if v['verdict'] == '退回补充材料']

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

# ---------- 附件01 SKU主数据与Q4预测基线 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU与基线预测'
hdr = ['SKU编码', '商品名称', '品类', '状态', '上架日期', '首周销量(件)', '12周周均(件/周)', '近4周周均(件/周)', '近4周退货率', 'Q4季节指数', '基线Q4预测(件)']
data = []
for r in ROWS:
    data.append([r['sku'], r['name'], r['cat'], r['status'],
                 r['launch'].isoformat() if r['launch'] else '—',
                 r['first_full'] if r['first_full'] is not None else '—',
                 round(r['mean12'], 2), round(r['mean4'], 2), round(r['ret_rate4'], 4),
                 r['idx'], r['baseline']])
style_sheet(ws, hdr, data, [12, 22, 9, 9, 12, 12, 14, 14, 12, 12, 15],
 '棉朵BloomBaby · 需求调整申请核验项目 · 附件01 SKU主数据与Q4预测基线（基准日2025-11-01）',
 notes=['口径说明：①基线Q4预测=统计模型原始输出（原始周均×13×季节指数，新品=首周销量×13×指数），已于2025-10-15发布，本次申请在其基础上调整；②近4周=W09~W12；③首周销量仅对上架不足8周的新品有意义。'])
wb.save(os.path.join(ATT, '附件01_SKU主数据与Q4预测基线.xlsx'))

# ---------- 附件02 近12周销量摘要 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '周度统计摘要'
hdr = ['SKU编码', '商品名称', '12周周均(件/周)', '近4周周均(件/周)', '周均偏差%', '近4周退货率', '12周退货率', '近4周销量合计(件)', '近4周退货(件)']
data = []
for r in ROWS:
    dev = (r['mean4'] - r['mean12']) / r['mean12'] * 100 if r['mean12'] else 0
    data.append([r['sku'], r['name'], round(r['mean12'], 2), round(r['mean4'], 2),
                 round(dev, 1), round(r['ret_rate4'], 4), round(r['ret_rate12'], 4),
                 r['sale4'], r['ret4']])
style_sheet(ws, hdr, data, [12, 22, 14, 14, 11, 12, 12, 15, 12],
 '棉朵BloomBaby · 附件02 近12周销量与退货统计摘要（W01~W12=2025-08-04~10-26）',
 notes=['口径说明：①周均偏差%=(近4周周均-12周周均)/12周周均，用于趋势修正类申请的依据核验；②近4周=W09~W12；③退货率=退货件数÷销量件数。'])
wb.save(os.path.join(ATT, '附件02_近12周销量与退货统计摘要.xlsx'))

# ---------- 附件03 需求调整申请单汇总 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '调整申请单'
hdr = ['申请单号', '提交日期', 'SKU编码', '商品名称', '申请类型', '申请调整幅度', '目标周期', '申请人', '申请依据摘要', '引用证据编号', '备注']
data = []
for q in REQUESTS:
    data.append([q['no'], q['date'], q['sku'], R[q['sku']]['name'], q['typ'],
                 f"{q['delta']*100:+.0f}%", q['cycle'], q['applicant'], q['reason'],
                 q['evidence'], q['note']])
style_sheet(ws, hdr, data, [13, 12, 10, 20, 10, 12, 10, 14, 60, 18, 22],
 '棉朵BloomBaby · 需求调整申请核验项目 · 附件03 需求调整申请单汇总（2025-10-16~10-31提交）',
 notes=['口径说明：①申请幅度为相对基线Q4预测的百分比调整；②目标周期本期均为Q4整体；③证据编号对应附件05证据材料汇编；④同一SKU同一周期仅受理一条申请（ADJ-003）。'])
wb.save(os.path.join(ATT, '附件03_需求调整申请单汇总.xlsx'))

# ---------- 附件04 需求调整管理规则与审批权限 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '调整管理规则'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
 ['ADJ-001', '受理范围', 'Q4预测锁定前（基准日2025-11-01）的调整申请；目标周期限Q4整体或指定月份；同一SKU同一周期仅受理一条申请，重复申请驳回，以首次提交为准'],
 ['ADJ-002', '申请类型与必备依据', '事件驱动→须引用附件05证据编号（E-xx）对应具体事件；异常修正→须引用异常识别报告编号（AR-2025-0xx）；趋势修正→须附近4周与12周周均对比数据（附件02统计摘要）；新品爬坡→须附上架日期与首周销量；市场情报→须书面证据（报告/数据文件编号），口头反馈不予受理'],
 ['ADJ-003', '调整幅度上限', '事件驱动≤+20%；异常修正±15%；趋势修正±10%；新品爬坡≤+30%；市场情报±10%。超出上限驳回，注明可按上限重新提交'],
 ['ADJ-004', '调整后预测计算', '调整后Q4预测=基线Q4预测×(1+批准幅度)，四舍五入取整；批准幅度=申请幅度（依据齐全且未超上限时）'],
 ['ADJ-005', '审批权限', '|批准幅度|≤10%→计划专员审批；10%<|幅度|≤20%→需求计划主管审批；>20%→供应链总监审批'],
 ['ADJ-006', '记录完整性', '核验记录须含申请单号/SKU/申请类型/申请幅度/引用证据/核验结论/批准幅度/调整后预测/审批层级/核验日期；驳回与退回同样登记并注明原因'],
 ['ADJ-007', '核验结论类型', '采纳/驳回/退回补充材料三类；退回补充限于依据材料缺失可补正情形，幅度超上限与重复申请一律驳回'],
]
style_sheet(ws, hdr, rules, [10, 18, 100],
 '棉朵BloomBaby · 需求调整申请核验项目 · 附件04 需求调整管理规则与审批权限',
 notes=['说明：以上规则为本次核验的唯一判定依据；核验顺序=重复申请→依据完整性→幅度上限→审批分级→调整后预测计算。'])
wb.save(os.path.join(ATT, '附件04_需求调整管理规则与审批权限.xlsx'))

# ---------- 附件05 证据材料汇编 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '证据材料汇编'
hdr = ['证据编号', '证据类型', '对应SKU/事项', '证据摘要', '形成日期', '提供方']
evs = [
 ['E-01', '事件记录', 'FW-80', 'W08（09-22~09-28）ERP迁移销量未归集，库存正常非断货', '2025-10-05', 'IT部/供应链中心'],
 ['E-02', '事件记录', 'BB-1000', '2025-10-06起FBA美西断货（海运延误），TikTok US合规下架至10-27；海运补货ETA2025-12-09', '2025-10-08', '海外运营中心'],
 ['E-03', '事件记录', 'TK-100', '2025-10-21 TikTok US达人@mommyhaul直播带货，W12周销量940件', '2025-10-26', '品牌营销中心'],
 ['E-04', '事件记录', 'FM-02、BF-250', '2025-09-29~10-12秋季会员日8折促销，结束后销量回落', '2025-10-13', '渠道运营'],
 ['E-05', '事件记录', 'TK-Xmas', '2025-10-20上架，首个完整周（W12）销量52件', '2025-10-27', '商品中心'],
 ['E-06', '事件记录', 'BS-300', '批次B2409包装标注错误引发集中退货，W11退55件/W12退62件', '2025-10-28', '客服中心'],
 ['E-07', '季节性背景', 'SW-01、CM-Winter、BB-Rain', '睡袋/冬装冬季爬坡、雨具入冬淡季且停采', '2025-10-30', '商品中心'],
 ['E-08', '口径说明', '全部SKU', '销量=全渠道周销量合计；退货=当周确认退货件数', '2025-10-31', '需求计划团队'],
 ['AR-2025-041', '异常识别报告', 'TK-100', 'W12销量940件>2×原始周均，判一次性尖峰，建议剔除后重算', '2025-10-27', '预测分析组'],
 ['AR-2025-042', '异常识别报告', 'BS-300', '近4周退货率9.7%>阈值8%，判退货异常，建议按超额退货率修正净需求', '2025-10-28', '预测分析组'],
 ['E-09', '活动日历', 'FM-02等', '开学季2026-02~03备货期；辅食机/学饮杯/床围护栏需求前置', '2025-10-15', '商品中心'],
 ['E-10', '参数表', 'TK-Xmas', '新品爬坡系数表：第1周1.00→第8周+平台期2.35', '2025-10-20', '需求计划团队'],
]
style_sheet(ws, hdr, evs, [14, 12, 18, 80, 12, 18],
 '棉朵BloomBaby · 附件05 证据材料汇编（E-01~E-10、AR-2025-041/042）',
 notes=['说明：申请单"引用证据编号"须能在本表或附件02统计摘要中找到对应材料；市场情报类申请须提供本表之外的书面证据编号方可受理。'])
wb.save(os.path.join(ATT, '附件05_证据材料汇编.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '申请核验记录'
hdr = ['申请单号', '提交日期', 'SKU编码', '商品名称', '申请类型', '申请幅度', '目标周期', '引用证据', '核验结论', '结论原因', '批准幅度', '调整后Q4预测(件)', '审批层级', '核验日期']
data = []
for v in VERDICTS:
    data.append([v['no'], v['date'], v['sku'], R[v['sku']]['name'], v['typ'],
                 f"{v['delta']*100:+.0f}%", v['cycle'], v['evidence'], v['verdict'],
                 v['reason'],
                 f"{v['approved']*100:+.0f}%" if v['approved'] is not None else '—',
                 v['adjusted'] if v['adjusted'] is not None else '—',
                 v['approver'] if v['approver'] else '—', '2025-11-01'])
style_sheet(ws, hdr, data, [13, 12, 10, 18, 10, 9, 10, 16, 13, 52, 9, 15, 12, 11],
 '棉朵BloomBaby · 需求调整依据记录表 · 申请核验记录（核验基准日2025-11-01）',
 notes=['说明：核验顺序=重复申请→依据完整性→幅度上限→审批分级→调整后预测计算（ADJ-001~007）；驳回与退回同样登记。'])
ws2 = wb.create_sheet('已批准调整明细')
hdr2 = ['SKU编码', '商品名称', '基线Q4预测(件)', '批准幅度', '调整后Q4预测(件)', '变化量(件)', '审批层级', '申请单号', '核验日期']
data2 = []
for v in APPROVED:
    b = R[v['sku']]['baseline']; a = v['adjusted']
    data2.append([v['sku'], R[v['sku']]['name'], b, f"{v['approved']*100:+.0f}%", a, a - b, v['approver'], v['no'], '2025-11-01'])
style_sheet(ws2, hdr2, data2, [12, 20, 16, 10, 16, 11, 12, 13, 11],
 '棉朵BloomBaby · 已批准调整明细（5笔）')
ws3 = wb.create_sheet('核验汇总')
appr_cnt = {}
appr_amt = {}
for v in APPROVED:
    appr_cnt[v['approver']] = appr_cnt.get(v['approver'], 0) + 1
    appr_amt[v['approver']] = appr_amt.get(v['approver'], 0) + (v['adjusted'] - R[v['sku']]['baseline'])
tot_delta = sum(v['adjusted'] - R[v['sku']]['baseline'] for v in APPROVED)
data3 = [
 ['申请总数', len(REQUESTS), '2025-10-16~10-31提交'],
 ['采纳', len(APPROVED), '依据齐全且幅度未超上限'],
 ['驳回', len(REJECTED), 'R-103/R-107幅度超上限；R-109重复申请'],
 ['退回补充材料', len(RETURNED), 'R-108市场情报无书面证据'],
 ['已批准调整SKU数', len(APPROVED), 'BB-1000、TK-100、SW-01、BS-300、TK-Xmas'],
 ['批准幅度范围', '+8% ~ +30%', '含负向-12%、-15%'],
 ['审批分布-计划专员', appr_cnt.get('计划专员', 0), f"金额影响{appr_amt.get('计划专员',0):+,}件"],
 ['审批分布-需求计划主管', appr_cnt.get('需求计划主管', 0), f"金额影响{appr_amt.get('需求计划主管',0):+,}件"],
 ['审批分布-供应链总监', appr_cnt.get('供应链总监', 0), f"金额影响{appr_amt.get('供应链总监',0):+,}件"],
 ['批准调整预测净变化(件)', tot_delta, '相对基线合计'],
]
style_sheet(ws3, ['项目', '数值', '说明'], data3, [26, 40, 50],
 '棉朵BloomBaby · 核验汇总')
wb.save(os.path.join(DEL, '需求调整依据记录表.xlsx'))

summary = dict(total=len(REQUESTS), approved=len(APPROVED),
               rejected=len(REJECTED), returned=len(RETURNED))
json.dump(dict(rows=ROWS, requests=VERDICTS, summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('done. verdicts:', [(v['no'], v['verdict'], v.get('adjusted')) for v in VERDICTS])
