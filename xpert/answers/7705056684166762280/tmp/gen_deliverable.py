#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""deliverables/NB-DB02渗漏问题客户体验影响评估报告.xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

D = json.load(open('/Users/pray/project/xpert/answers/7705056684166762280/tmp/derived_d02.json'))
OUT = '/Users/pray/project/xpert/answers/7705056684166762280/deliverables/NB-DB02渗漏问题客户体验影响评估报告.xlsx'
NB, CT = D['nb'], D['ctrl']
HDR_FILL = PatternFill('solid', fgColor='305496')
HDR_FONT = Font(bold=True, color='FFFFFF', size=11)
TITLE_FONT = Font(bold=True, size=14)
P0_FILL = PatternFill('solid', fgColor='F8CBAD')
P1_FILL = PatternFill('solid', fgColor='FCE4D6')
OK_FILL = PatternFill('solid', fgColor='E2EFDA')
THIN = Border(*[Side(style='thin', color='B0B0B0')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)

def pct(x): return f'{x*100:.1f}%'
def pctp(a, b): return f'{(a-b)*100:+.1f}pct'
def chg(a, b): return f'{(a-b)/b*100:+.1f}%' if b else '—'
def daily(n, d): return n / d

wb = Workbook()

# ===== Sheet1 评估结论总览 =====
ws = wb.active; ws.title = '评估结论总览'
ws.append(['棉朵BloomBaby · NB-DB02纸尿裤渗漏问题客户体验影响评估报告'])
ws['A1'].font = TITLE_FONT
ws.append(['评估基准', '事件起点2025-10-18；基线期2025-09-01~10-17(47天)，事件期2025-10-18~11-15(29天)；对照组=NB-DB01/NB-Pull/FW-80'])
ws.append(['事件定性', 'P0级商品质量事件：口碑、客服、售后三条证据链同步恶化，归因为NB-DB02特异性（对照组同期基本稳定）'])
ws.append([])
ws.append(['维度', '关键指标', '基线期', '事件期', '变化', '对照组同期', '超额恶化', '等级'])
for c in ws[ws.max_row]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
G = [
    ('口碑', '差评率(≤3星)', f"{NB['reviews']['pre']['neg3']}/{NB['reviews']['pre']['n']}={pct(NB['reviews']['pre']['neg3_rate'])}",
     f"{NB['reviews']['post']['neg3']}/{NB['reviews']['post']['n']}={pct(NB['reviews']['post']['neg3_rate'])}",
     pctp(NB['reviews']['post']['neg3_rate'], NB['reviews']['pre']['neg3_rate']),
     f"{pct(CT['reviews']['post']['neg3_rate'])}vs{pct(CT['reviews']['pre']['neg3_rate'])}",
     '+14.6pct', 'P0'),
    ('口碑', '低星率(≤2星)', f"{NB['reviews']['pre']['neg2']}/{NB['reviews']['pre']['n']}={pct(NB['reviews']['pre']['neg2_rate'])}",
     f"{NB['reviews']['post']['neg2']}/{NB['reviews']['post']['n']}={pct(NB['reviews']['post']['neg2_rate'])}",
     pctp(NB['reviews']['post']['neg2_rate'], NB['reviews']['pre']['neg2_rate']),
     f"{pct(CT['reviews']['post']['neg2_rate'])}vs{pct(CT['reviews']['pre']['neg2_rate'])}",
     '+18.3pct', 'P0'),
    ('口碑', '渗漏专项评论日均', f"{NB['reviews']['pre']['leak_kw']}/47={NB['reviews']['pre']['leak_kw']/47:.2f}",
     f"{NB['reviews']['post']['leak_kw']}/29={NB['reviews']['post']['leak_kw']/29:.2f}",
     f"{NB['reviews']['post']['leak_kw']/29/(NB['reviews']['pre']['leak_kw']/47):.1f}x",
     '对照组6→6条', '+4.8x', 'P0'),
    ('客服', 'SKU工单日均', f"{NB['tickets']['pre']}/47={NB['tickets']['pre']/47:.2f}",
     f"{NB['tickets']['post']}/29={NB['tickets']['post']/29:.2f}",
     f"{(NB['tickets']['post']/29)/(NB['tickets']['pre']/47):.1f}x",
     '渗漏标签全量3.9x', '+2.3x超额', 'P0'),
    ('售后', '退货率(申请日口径)', f"{NB['returns']['pre']['ret_orders']}/{NB['orders']['pre']['n']}={NB['returns']['pre']['ret_orders']/NB['orders']['pre']['n']*100:.2f}%",
     f"{NB['returns']['post']['ret_orders']}/{NB['orders']['post']['n']}={NB['returns']['post']['ret_orders']/NB['orders']['post']['n']*100:.2f}%",
     f"{NB['returns']['post']['ret_orders']/NB['orders']['post']['n']/(NB['returns']['pre']['ret_orders']/NB['orders']['pre']['n']):.1f}x",
     f"{pct(CT['returns']['post']['ret_orders']/CT['orders']['post']['n'])}vs{pct(CT['returns']['pre']['ret_orders']/CT['orders']['pre']['n'])}",
     '~4.0x', 'P0'),
    ('售后', '退款金额(已完成折CNY)', f"{NB['returns']['pre']['refund_cny']:,}",
     f"{NB['returns']['post']['refund_cny']:,}",
     chg(NB['returns']['post']['refund_cny'], NB['returns']['pre']['refund_cny']),
     f"{CT['returns']['post']['refund_cny']:,}vs{CT['returns']['pre']['refund_cny']:,}",
     '+2.1x', 'P1'),
    ('客服', '渗漏标签工单NB-DB02占比', '52/277=18.8%', '190/672=28.3%', '+9.5pct', '—', '+9.5pct', 'P1'),
    ('销售', '件数日均(对照组同口径)', f"{NB['orders']['pre']['units']}/47={NB['orders']['pre']['units']/47:.1f}",
     f"{NB['orders']['post']['units']}/29={NB['orders']['post']['units']/29:.1f}",
     f"+{(NB['orders']['post']['units']/29/(NB['orders']['pre']['units']/47)-1)*100:.1f}%",
     f"对照组+{(CT['orders']['post']['units']/29/(CT['orders']['pre']['units']/47)-1)*100:.1f}%",
     '-0.6pct', '正常'),
]
for g in G:
    ws.append(list(g))
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
        if g[7] == 'P0': c.fill = P0_FILL
        elif g[7] == 'P1': c.fill = P1_FILL
        else: c.fill = OK_FILL
for j, w in enumerate([8, 20, 22, 22, 12, 26, 12, 8], 1):
    ws.column_dimensions[chr(64 + j)].width = w
ws.append([])
ws.append(['货币化损失(事件期29天)', '已实现退款8,453 CNY + 退货成本核销估算3,930 CNY ≈ 12,383 CNY；另有审核中或有退款1,187 CNY。详见"影响量化"sheet。'])

# ===== Sheet2 证据链-评论口碑 =====
ws = wb.create_sheet('证据链-评论口碑')
ws.append(['NB-DB02评论影响（有效评论=星级1-5整数；差评=≤3星；低星=≤2星）'])
ws.append(['期间', '样本n', '差评数(≤3)', '差评率%', '低星数(≤2)', '低星率%', '平均星级', '渗漏专项评论', '专项日均'])
for c in ws[2]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for tag, nm, days_ in [('pre', '基线期(09-01~10-17)', 47), ('post', '事件期(10-18~11-15)', 29),
                       ('early', '事件早期(10-18~10-31)', 14), ('late', '事件延续(11-01~11-15)', 15)]:
    r = NB['reviews'][tag]
    ws.append([nm, r['n'], r['neg3'], round(r['neg3_rate'] * 100, 1), r['neg2'],
               round(r['neg2_rate'] * 100, 1), round(r['avg'], 2), r['leak_kw'],
               round(r['leak_kw'] / days_, 2)])
    for c in ws[ws.max_row]:
        c.border = THIN
ws.append([])
ws.append(['对照组同期', '样本n', '差评率%', '低星率%', '平均星级', '渗漏专项评论'])
for c in ws[ws.max_row]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for tag, nm in [('pre', '基线期'), ('post', '事件期'), ('early', '事件早期'), ('late', '事件延续')]:
    r = CT['reviews'][tag]
    ws.append([nm, r['n'], round(r['neg3_rate'] * 100, 1), round(r['neg2_rate'] * 100, 1),
               round(r['avg'], 2), r['leak_kw']])
    for c in ws[ws.max_row]:
        c.border = THIN
ws.append([])
ws.append(['结论', '差评率21.1%→36.9%(+15.8pct)而对照组仅20.1%→21.3%(+1.2pct)，超额恶化+14.6pct判P0；低星率+18.9pct超额+18.3pct判P0；平均星级4.23→3.59。事件早期(10-18~31)差评率峰值46.9%、平均星级3.29最差，延续期回落至27.5%/3.87但仍高于基线，事件未解除。'])
for j, w in enumerate([18, 9, 12, 10, 11, 10, 10, 13, 10], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ===== Sheet3 证据链-客服工单 =====
ws = wb.create_sheet('证据链-客服工单')
ws.append(['客服工单影响（有效工单=剔除测试单/垃圾邮件；MELI时区UTC-6已换算）'])
ws.append(['指标', '基线期(47天)', '事件期(29天)', '日均基线', '日均事件', '倍数', '判定'])
for c in ws[2]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
nb_t, lt = NB['tickets'], D['leak_tk']
rows = [
    ('NB-DB02 SKU关联工单', f"{nb_t['pre']}条", f"{nb_t['post']}条", f"{nb_t['pre']/47:.2f}", f"{nb_t['post']/29:.2f}",
     f"{(nb_t['post']/29)/(nb_t['pre']/47):.2f}x", 'P0(>2x,S-04)'),
    ('渗漏标签工单(全SKU)', f"{lt['pre']}条", f"{lt['post']}条", f"{lt['pre']/47:.2f}", f"{lt['post']/29:.2f}",
     f"{(lt['post']/29)/(lt['pre']/47):.2f}x", '专项爆发'),
    ('其中SKU=NB-DB02占比', '52/277=18.8%', '190/672=28.3%', '—', '—', '+9.5pct', 'P1(S-05)'),
]
for r in rows:
    ws.append(list(r))
    for c in ws[ws.max_row]:
        c.border = THIN
ws.append([])
ws.append(['结论', 'NB-DB02关联工单日均3.09→9.90(3.2x)判P0；渗漏标签工单日均5.89→23.17(3.9x)；渗漏问题向NB-DB02集中的占比18.8%→28.3%(+9.5pct)判P1，佐证事件为SKU特异性而非大盘物流/品类共性问题。'])
for j, w in enumerate([24, 14, 14, 10, 10, 8, 18], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ===== Sheet4 证据链-订单销售 =====
ws = wb.create_sheet('证据链-订单销售')
ws.append(['订单销售影响（窗口=下单时间UTC；件数=Σ件数；预估销售额=件数×USD11.9×7.10仅量级参照）'])
ws.append(['期间', 'NB订单', 'NB件数', 'NB件数日均', 'NB预估销售额CNY', '对照组订单', '对照组件数', '对照组件数日均', '件数增幅差'])
for c in ws[2]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
PRICE_CNY = 11.9 * 7.10
for tag, nm, dd in [('pre', '基线期(47天)', 47), ('post', '事件期(29天)', 29),
                    ('early', '事件早期(14天)', 14), ('late', '事件延续(15天)', 15)]:
    nb_o, ct_o = NB['orders'][tag], CT['orders'][tag]
    nb_rate = nb_o['units'] / dd; ct_rate = ct_o['units'] / dd
    ws.append([nm, nb_o['n'], nb_o['units'], round(nb_rate, 1),
               f"{round(nb_o['units'] * PRICE_CNY):,}", ct_o['n'], ct_o['units'],
               round(ct_rate, 1), '—'])
    for c in ws[ws.max_row]:
        c.border = THIN
# 增幅行
nb_g = (NB['orders']['post']['units'] / 29) / (NB['orders']['pre']['units'] / 47) - 1
ct_g = (CT['orders']['post']['units'] / 29) / (CT['orders']['pre']['units'] / 47) - 1
ws.append(['事件期vs基线期日均增幅', '', '', f"NB {nb_g*100:+.1f}%", '', '', '', f"对照 {ct_g*100:+.1f}%",
           f"差{(nb_g-ct_g)*100:+.1f}pct"])
for c in ws[ws.max_row]:
    c.font = Font(bold=True); c.border = THIN; c.fill = OK_FILL
ws.append([])
ws.append(['结论', 'NB-DB02件数日均+21.5%（对照组+22.1%，差-0.6pct<10pct判正常）：大促期订单量未受损反增，事件影响未传导至下单环节；但订单量占比32.2%→30.7%微降，需持续观察。差评与退货恶化发生在已购用户侧。'])
for j, w in enumerate([18, 9, 9, 12, 16, 11, 11, 13, 12], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ===== Sheet5 证据链-退货退款 =====
ws = wb.create_sheet('证据链-退货退款')
ws.append(['退货退款影响（退货率=退货退款去重订单/同期下单订单；退款=已完成折CNY）'])
ws.append(['期间', 'NB退货订单', 'NB退货件数', 'NB订单数', 'NB退货率%', 'NB退款CNY', '渗漏原因码', '对照组退货率%', '对照组退款CNY'])
for c in ws[2]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for tag, nm, dd in [('pre', '基线期(47天)', 47), ('post', '事件期(29天)', 29),
                    ('early', '事件早期(14天)', 14), ('late', '事件延续(15天)', 15)]:
    nb_r, nb_o, ct_r, ct_o = NB['returns'][tag], NB['orders'][tag], CT['returns'][tag], CT['orders'][tag]
    ws.append([nm, nb_r['ret_orders'], nb_r['ret_units'], nb_o['n'],
               round(nb_r['ret_orders'] / nb_o['n'] * 100, 2), f"{nb_r['refund_cny']:,}",
               nb_r['leak_reason'],
               round(ct_r['ret_orders'] / ct_o['n'] * 100, 2), f"{ct_r['refund_cny']:,}"])
    for c in ws[ws.max_row]:
        c.border = THIN
ws.append([])
ws.append(['类型拆分(事件期)', '退货退款订单/件数', '换货订单', '仅退款订单', '说明'])
for c in ws[ws.max_row]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
rp = NB['returns']['post']
ws.append(['NB-DB02', f"{rp['ret_orders']}单/{rp['ret_units']}件", rp['swap_orders'], rp['rf_orders'],
           '退货退款占绝对主导；渗漏原因码31条'])
for c in ws[ws.max_row]:
    c.border = THIN
ws.append([])
ws.append(['结论', '退货率3.11%→16.36%(5.3x)判P0，对照组仅2.70%→3.54%(1.3x)，超额恶化约4倍归因事件；退款金额2,658→8,453CNY(3.2x)判P1；渗漏原因码4→31条直接指向产品问题；延续期退货订单58单/退款5,335CNY较早期30单/2,740CNY继续放大，退货滞后高峰仍在释放。'])
for j, w in enumerate([16, 18, 10, 10, 11, 12, 10, 14, 14], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ===== Sheet6 影响量化与优先级 =====
ws = wb.create_sheet('影响量化与优先级')
ws.append(['货币化损失测算（事件期2025-10-18~11-15，29天）'])
ws.append(['项目', '计算', '金额(CNY)', '依据'])
for c in ws[2]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
cost_unit = (3.8 + 0.7) * 7.10
ws.append(['已实现退款损失', 'Σ已完成退款折CNY(退货退款8,075+仅退款378)', f"{NB['returns']['post']['refund_cny']:,}", '附件06退货明细,M-006/M-009'])
ws.append(['退货商品成本核销(估算)', f"{NB['returns']['post']['ret_units']}件×(3.8+0.7)USD×7.10", f"{round(NB['returns']['post']['ret_units']*cost_unit):,}", 'SKU总表成本口径,纸尿裤退货不可二次销售'])
ws.append(['或有退款(审核中)', '状态=审核中申请退款折CNY', '1,187', '单独列示不计入已实现'])
ws.append(['已实现+估算合计', '', f"{NB['returns']['post']['refund_cny'] + round(NB['returns']['post']['ret_units']*cost_unit):,}", '约12,383 CNY≈USD 1,744'])
for c in ws[ws.max_row]:
    c.border = THIN
    if c.column == 3: c.font = Font(bold=True)
ws.append([])
ws.append(['优先级判定（按附件02 S-01~S-10）'])
ws.append(['等级', '事项', '判定依据', '行动时限建议'])
for c in ws[ws.max_row]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for r in [
    ('P0', '口碑恶化：差评率+15.8pct/低星率+18.9pct超额>10pct', 'S-01/S-02超额恶化+14.6/+18.3pct', '本周内'),
    ('P0', '渗漏专项评论日均5.8x', 'S-03>3x', '本周内'),
    ('P0', 'SKU关联工单日均3.2x', 'S-04>2x', '本周内'),
    ('P0', '退货率5.3x(对照1.3x)', 'S-07>3x且超额~4x', '本周内'),
    ('P1', '渗漏标签工单NB-DB02占比+9.5pct', 'S-05≥5pct', '两周内'),
    ('P1', '退款金额3.2x(对照1.1x)', 'S-08>2x', '持续监控'),
    ('正常', '订单件数日均增幅与对照组持平(-0.6pct差)', 'S-06<10pct差', '纳入常规监控'),
]:
    ws.append(list(r))
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
        if r[0] == 'P0': c.fill = P0_FILL
        elif r[0] == 'P1': c.fill = P1_FILL
        else: c.fill = OK_FILL
for j, w in enumerate([8, 40, 30, 12], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ===== Sheet7 行动建议 =====
ws = wb.create_sheet('行动建议')
ws.append(['优先级', '建议', '责任方向', '验证指标'])
for c in ws[1]:
    c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for r in [
    ('P0', '启动NB-DB02批次排查：调取10月中旬后发货批次做渗漏复测，确认是否为特定批次/产线问题', '商品与供应链中心', '渗漏专项评论日均回落至基线2x内'),
    ('P0', '详情页与包装整改：补充夜用渗漏参数说明、使用指导与"渗漏包退"承诺，降低预期差', '品牌营销中心', '与描述不符/渗漏相关评论占比下降'),
    ('P0', '售后SOP升级：渗漏标签工单优先处理，48h内给出处置方案；退货退款进度主动通知', '售后客服部', '渗漏标签工单日均、退货退款进度工单回落'),
    ('P0', '差评干预：对事件期差评评论做官方回复与补偿券，遏制口碑继续恶化', '品牌营销中心', '差评率回落至基线+5pct内'),
    ('P1', '库存与在途处置：评估事件期NB-DB02库存去化方案（促销/搭赠/下架观察），库龄>180天占比17%需关注', '商品运营部+供应链中心', '库存周转与退货率'),
    ('P1', '监控延续：退货申请滞后高峰预计1~3周后继续释放，按周跟踪退货率与退款金额', 'CX运营组', '周度退货率回落'),
]:
    ws.append(list(r))
    for c in ws[ws.max_row]:
        c.border = THIN; c.alignment = WRAP
for j, w in enumerate([8, 60, 20, 34], 1):
    ws.column_dimensions[chr(64 + j)].width = w

# ===== Sheet8 口径说明 =====
ws = wb.create_sheet('口径说明')
ws.append(['项目', '口径'])
for n in [
    '事件起点2025-10-18（UTC）；基线期2025-09-01~10-17（47天）、事件期2025-10-18~11-15（29天）；早期10-18~10-31、延续期11-01~11-15。',
    '有效评论=星级1-5整数；差评=≤3星、低星=≤2星；渗漏专项评论=标题+正文含{渗,漏,闷湿,红屁屁}（宽口径含否定表述）。',
    '有效工单=剔除测试单/垃圾邮件；MELI工单时间戳UTC-6已+6h换算；SKU关联工单按"SKU=NB-DB02"筛选；渗漏标签工单按标签组筛选（全SKU）。',
    '订单量=订单记录数、件数=Σ件数；预估销售额=件数×USD11.9×7.10为建议零售价口径仅量级参照，非实际GMV。',
    '退货率=退货退款且状态≠已拒绝的去重订单/同期下单订单；换货/仅退款单独统计；退款金额=已完成按币种×汇率折CNY。',
    '对照组=NB-DB01/NB-Pull/FW-80合计；反事实=NB-DB02变化-对照组同期变化，归因为事件特异性影响。',
    '退货申请存在"妥投→申请"3~25天滞后：事件期退货率为下限估计，延续期数据仍在释放；订单量含双11大促增长，必须与对照组联合解读。',
    '货币化损失=已实现退款8,453CNY+退货成本核销估算3,930CNY（123件×USD4.5×7.10）；审核中或有退款1,187CNY单独列示。',
    '数据局限：评论为自选择样本；成本核销假设纸尿裤退货不可二次销售；未含差评对未来转化的长期影响（无法从附件量化）。',
]:
    ws.append(['', n])
for j, w in enumerate([8, 120], 1):
    ws.column_dimensions[chr(64 + j)].width = w

wb.save(OUT)
print('saved', OUT)
