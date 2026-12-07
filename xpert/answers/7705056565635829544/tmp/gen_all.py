#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056565635829544 · 零售损耗与防损工作流/制定零售防损措施
场景：2025-11-01 基于2025-09/10两月损耗台账做防损措施方案。
损耗率口径：实物损耗率=Σ实物损耗金额/当月出库成本；综合损耗率=(实物+平台扣款)/出库成本。
产出：attachments 5份 + deliverables 1份 + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave43_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056565635829544'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

uni = W.gen_loss_universe()
ROWS = uni['loss_rows']
MONTHS = ['2025-09', '2025-10']
WHS = W.WAREHOUSES
PHYS = W.PHYSICAL_TYPES

# ============ 引擎：损耗率 ============
def agg(month, wh=None, ltype=None):
    out = dict(phys_amt=0.0, deduct=0.0, phys_qty=0, rows=0)
    for r in ROWS:
        if r['month'] != month: continue
        if wh and r['wh'] != wh: continue
        if ltype and r['loss_type'] != ltype: continue
        if r['loss_type'] == W.DEDUCTION_TYPE:
            out['deduct'] += r['amount']
        elif r['loss_type'] in PHYS:
            out['phys_amt'] += r['amount']; out['phys_qty'] += r['qty']
        out['rows'] += 1
    return out

rate_tbl = {}   # (month, wh) -> dict
for m in MONTHS:
    for w in WHS:
        a = agg(m, w)
        out_cost = W.SHIP_BASE[(m, w)]['out_cost']
        rate_tbl[(m, w)] = dict(
            phys_amt=round(a['phys_amt'], 2), deduct=a['deduct'], phys_qty=a['phys_qty'],
            out_cost=out_cost, out_qty=W.SHIP_BASE[(m, w)]['out_qty'],
            phys_rate=a['phys_amt'] / out_cost, all_rate=(a['phys_amt'] + a['deduct']) / out_cost)
# 全仓合计
for m in MONTHS:
    pa = sum(rate_tbl[(m, w)]['phys_amt'] for w in WHS)
    dd = sum(rate_tbl[(m, w)]['deduct'] for w in WHS)
    oc = sum(rate_tbl[(m, w)]['out_cost'] for w in WHS)
    oq = sum(rate_tbl[(m, w)]['out_qty'] for w in WHS)
    rate_tbl[(m, 'ALL')] = dict(phys_amt=round(pa, 2), deduct=dd, phys_qty=sum(rate_tbl[(m, w)]['phys_qty'] for w in WHS),
                                out_cost=oc, out_qty=oq, phys_rate=pa / oc, all_rate=(pa + dd) / oc)

# 10月损耗类型结构（实物损耗金额占比，分母=当月全部仓实物损耗合计）
oct_phys_total = rate_tbl[('2025-10', 'ALL')]['phys_amt']
type_share = {}
for lt in PHYS:
    amt = sum(r['amount'] for r in ROWS if r['month'] == '2025-10' and r['loss_type'] == lt)
    qty = sum(r['qty'] for r in ROWS if r['month'] == '2025-10' and r['loss_type'] == lt)
    type_share[lt] = dict(amount=round(amt, 2), qty=qty, share=amt / oct_phys_total if oct_phys_total else 0)
# sep同口径对照
sep_phys_total = rate_tbl[('2025-09', 'ALL')]['phys_amt']
type_share_sep = {lt: round(sum(r['amount'] for r in ROWS if r['month'] == '2025-09' and r['loss_type'] == lt) / sep_phys_total, 4)
                  for lt in PHYS}

# SKU维度TOP损耗（10月，按金额）
sku_loss = {}
for r in ROWS:
    if r['month'] == '2025-10' and r['loss_type'] in PHYS:
        sku_loss[r['sku']] = sku_loss.get(r['sku'], 0) + r['amount']
top_sku = sorted(sku_loss.items(), key=lambda x: -x[1])[:10]

# 待查/处理中异常事项
open_items = [r for r in ROWS if r['status'] in ('处理中', '待查')]
open_by_wh = {}
for r in open_items:
    open_by_wh[r['wh']] = open_by_wh.get(r['wh'], 0) + r['amount']

# 盘点记录差异率（净差异=(盘亏-盘盈)/月均库存成本）
count_rows = []
for (m, w), c in W.COUNT_SPEC.items():
    net = c['loss_amt'] - c['gain_amt']
    count_rows.append(dict(month=m, wh=w, **c, net_diff=round(net, 2),
                           diff_rate=net / W.SHIP_BASE[(m, w)]['avg_inv']))

# ============ 附件01 损耗台账 ============
wb = Workbook(); ws = wb.active; ws.title = '损耗台账'
rows = [[r['month'], r['wh'], r['loss_type'], r['sku'], r['qty'], r['unit_cost'],
         r['amount'], r['cause'], r['status']] for r in ROWS]
W.style_sheet(ws,
    ['月份', '仓库', '损耗类型', 'SKU编码', '数量(件)', '单位成本(USD)', '损失金额(USD)', '原因说明', '处理状态'],
    rows, [10, 12, 10, 10, 9, 11, 12, 44, 9],
    '棉朵BloomBaby · 零售损耗台账（2025-09~2025-10，183行）',
    notes=['实物损耗类型：盘亏/运输破损/退货损耗/过期清仓/仓储异常/错发漏发/内部异常，金额=数量×单位成本。',
           '平台扣款为资金损耗：数量=0，金额=平台扣款额（FBA赔付/仓储费扣款等）。',
           '处理状态：已结案/处理中/待查；—表示该仓×月×类型无发生。',
           '数据源：WMS损耗台账+平台结算单，2025-11-01导出。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_损耗台账.xlsx'))

# ============ 附件02 出入库与库存基数 ============
wb = Workbook(); ws = wb.active; ws.title = '出入库基数'
rows = [[m, w, W.SHIP_BASE[(m, w)]['out_qty'], W.SHIP_BASE[(m, w)]['out_cost'],
         W.SHIP_BASE[(m, w)]['end_inv'], W.SHIP_BASE[(m, w)]['avg_inv']] for m in MONTHS for w in WHS]
W.style_sheet(ws, ['月份', '仓库', '出库件数', '出库成本(USD)', '期末库存成本(USD)', '月均库存成本(USD)'],
    rows, [10, 12, 10, 14, 16, 16],
    '棉朵BloomBaby · 各仓出入库与库存基数（2025-09/10）',
    notes=['出库成本=当月出库商品成本合计（损耗率分母）；月均库存成本=期初+期末均值（盘点差异率分母）。',
           '杭州仓服务独立站/天猫等自营渠道；FBA美西/欧洲/墨西哥海外仓对应亚马逊与 Mercado Libre 渠道。'],
    freeze=4)
ws2 = wb.create_sheet('盘点记录')
rows = [[c['month'], c['wh'], c['sku_cnt'], c['cover'], c['diff_sku'], c['loss_amt'],
         c['gain_amt'], c['net_diff'], round(c['diff_rate'] * 100, 3)] for c in count_rows]
W.style_sheet(ws2,
    ['月份', '仓库', '盘点SKU数', '盘点覆盖率', '差异SKU数', '盘亏金额(USD)', '盘盈金额(USD)',
     '净差异(USD)', '净差异率%(分母=月均库存成本)'],
    rows, [10, 12, 10, 10, 10, 12, 12, 12, 18],
    '棉朵BloomBaby · 月度循环盘点记录（COUNT_SPEC）',
    notes=['盘点覆盖率=当月实际盘点SKU数/应盘SKU数；净差异率>1.0%触发盘点专项（LR-04）。',
           '2025-10净差异率：FBA美西1.58%、墨西哥海外仓1.38%、FBA欧洲1.13%均超1.0%阈值；杭州仓0.12%正常。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件02_出入库与库存基数.xlsx'))

# ============ 附件03 防损阈值与判定规则 ============
wb = Workbook(); ws = wb.active; ws.title = '防损规则'
lr = W.LOSS_RULES
rules = [
    ['LR-01', '实物损耗率', f"实物损耗率=Σ实物损耗金额/当月出库成本（分母=附件02出库成本）",
     '整体水平监控', '实物损耗率>2.0%黄色关注，>3.0%红色预警', '月度'],
    ['LR-02', '综合损耗率', f"综合损耗率=(实物损耗+平台扣款)/当月出库成本；黄色>2.0%、红色>3.0%",
     '含资金损耗的全口径', '综合损耗率>2.0%黄色，>3.0%红色', '月度'],
    ['LR-03', '单仓专项核查', f"单仓实物损耗率>2.5%→该仓专项核查（{lr['wh_threshold']*100:.1f}%）",
     '仓库维度', '触发仓级专项核查', '月度'],
    ['LR-04', '盘点差异专项', f"盘点净差异率=(盘亏-盘盈)/月均库存成本>1.0%→盘点专项",
     '盘点准确性', '触发盘点流程专项', '月度'],
    ['LR-05', '损耗类型集中', f"单一实物损耗类型金额占当月实物损耗合计>40%→专项分析",
     '结构维度', '触发类型专项', '月度'],
    ['LR-06', '环比异动', f"实物损耗率环比上升>0.5pp→关注（{lr['mom_pp']*100:.1f}pp）",
     '趋势维度', '触发归因分析', '月度'],
    ['LR-07', '待查超期', '内部异常/高值SKU损耗状态=待查/处理中超30天→升级调查',
     '案件维度', '升级至风控/财务', '滚动'],
    ['LR-08', '平台扣款治理', '平台扣款环比增长>50%→扣款原因分类与申诉评估',
     '资金维度', '触发扣款专项', '月度'],
]
W.style_sheet(ws, ['规则编号', '规则名称', '判定公式/阈值', '监控维度', '触发动作', '频率'],
    rules, [10, 16, 56, 14, 26, 8],
    '棉朵BloomBaby · 零售防损判定规则（LP-2025-11版）',
    notes=['分母口径：实物损耗率/综合损耗率分母均为当月出库成本金额；盘点净差异率分母为月均库存成本。',
           '平台扣款仅计入综合损耗率，不计入实物损耗率。',
           '全部阈值为本期防损方案判定依据，须随方案发布执行。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件03_防损阈值与判定规则.xlsx'))

# ============ 附件04 历史防损措施 ============
wb = Workbook(); ws = wb.active; ws.title = '历史措施'
rows = [[m[0], m[1], m[2], m[3], m[4], m[5], m[6], m[7]] for m in W.PRIOR_MEASURES]
W.style_sheet(ws, ['措施编号', '适用范围', '措施内容', '上线日期', '上线前损耗率%', '当前损耗率%',
                   '变化(pp)', '执行状态与备注'],
    rows, [10, 14, 34, 12, 13, 12, 10, 34],
    '棉朵BloomBaby · 历史防损措施及效果（截至2025-10）',
    notes=['损耗率变化=上线后当前值-上线前值，负值为改善。',
           '8项措施全部执行中且均有0.1~0.7pp改善，但2025-10大促备货月损耗率仍环比上升0.73pp——',
           '说明存量措施对"备货期盘点差异+退货洪峰"场景覆盖不足，需新增针对性措施。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件04_历史防损措施与效果.xlsx'))

# ============ 附件05 异常与待查事项 ============
wb = Workbook(); ws = wb.active; ws.title = '异常事项'
rows = [[r['month'], r['wh'], r['loss_type'], r['sku'], r['qty'], r['unit_cost'],
         r['amount'], r['cause'], r['status']] for r in open_items]
W.style_sheet(ws,
    ['月份', '仓库', '损耗类型', 'SKU编码', '数量(件)', '单位成本(USD)', '损失金额(USD)', '原因说明', '处理状态'],
    rows, [10, 12, 10, 10, 9, 11, 12, 44, 9],
    '棉朵BloomBaby · 未结案异常与待查事项清单（截至2025-10-31）',
    notes=['仅列状态为处理中/待查的台账行；已结案行见附件01。',
           '高值SKU（≥$80）与内部异常待查项须按LR-07在30天内结案或升级。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件05_异常与待查事项清单.xlsx'))

# ============ deliverable ============
wb = Workbook()
ws = wb.active; ws.title = '损耗率总览'
rows = []
for m in MONTHS:
    for w in WHS + ['ALL']:
        t = rate_tbl[(m, w)]
        rows.append([m, w if w != 'ALL' else '全仓合计', t['phys_amt'], t['deduct'],
                     t['phys_qty'], t['out_cost'], round(t['phys_rate'] * 100, 2),
                     round(t['all_rate'] * 100, 2)])
W.style_sheet(ws,
    ['月份', '仓库', '实物损耗金额(USD)', '平台扣款(USD)', '实物损耗数量(件)',
     '出库成本(USD)', '实物损耗率%(分母=出库成本)', '综合损耗率%(含扣款)'],
    rows, [10, 12, 15, 12, 13, 14, 20, 18],
    '棉朵BloomBaby · 零售损耗率总览（2025-09 vs 2025-10）',
    notes=['实物损耗率=实物损耗金额/出库成本；综合损耗率=(实物损耗+平台扣款)/出库成本。',
           '阈值：实物损耗率>2.0%关注/>3.0%预警；单仓>2.5%专项核查；综合>2.0%黄/>3.0%红。'],
    freeze=4)
ws2 = wb.create_sheet('损耗结构分析')
rows = [[lt, type_share[lt]['amount'], type_share[lt]['qty'], round(type_share[lt]['share'] * 100, 1),
         type_share_sep[lt] * 100] for lt in PHYS]
rows.append(['平台扣款(资金)', rate_tbl[('2025-10', 'ALL')]['deduct'], '—',
             round(rate_tbl[('2025-10', 'ALL')]['deduct'] / oct_phys_total * 100, 1), '—'])
W.style_sheet(ws2, ['损耗类型', '10月金额(USD)', '10月数量(件)', '10月占实物损耗%', '9月占比%'],
    rows, [14, 13, 11, 16, 10],
    f'棉朵BloomBaby · 2025-10损耗类型结构（分母=当月实物损耗合计{oct_phys_total:,.0f} USD）',
    notes=['占比分母=2025-10全部仓实物损耗金额合计；平台扣款为资金损耗单列参照。',
           f"盘亏占比{type_share['盘亏']['share']*100:.1f}%>40%触发LR-05类型专项；退货损耗{type_share['退货损耗']['share']*100:.1f}%次之。"],
    freeze=4)
ws3 = wb.create_sheet('根因分析')
rows = [
    [f"盘亏({type_share['盘亏']['share']*100:.1f}%)", 'FBA美西/欧洲/墨西哥仓大促备货期循环盘点差异激增',
     '备货SKU激增+高位存储+盘点覆盖率下降(FBA美西0.68→0.66)', '库存准确性', 'LP-01/LP-03'],
    ['退货损耗(23.9%)', '纸尿裤/湿巾/护臀膏退货不可二次销售直接报损',
     '大促退货洪峰+退货分级上架执行不到位', '退货处理', 'LP-04'],
    ['运输破损(9.3%)', '大件尾程挤压+包装受潮', 'BB-1100/CM-90/BB-1000高值大件包装防护不足', '包装物流', 'LP-05'],
    ['仓储异常(8.1%)', '墨西哥仓雨季高温受潮霉变加重', '除湿改造未覆盖全部库区+无温湿度监控', '仓储环境', 'LP-02'],
    ['内部异常(5.3%)', 'TK-Xmas高值失窃嫌疑+大件出库差异待查', '待查案件超期未结+高值SKU监控缺失', '内控调查', 'LP-07'],
    ['错发漏发(4.5%)', '大促拣货压力下错发增加', 'BF-250/SC-250/TK-100拣货校验缺失', '拣货作业', 'LP-08'],
    ['平台扣款(资金)', 'FBA美西扣款4200→7900(+88%)', '扣款原因未分类，或含可申诉误扣', '平台结算', 'LP-06'],
    ['过期清仓(3.3%)', '洗护/护臀膏效期清仓', '效期预警覆盖率不足', '效期管理', 'LP-09'],
]
W.style_sheet(ws3, ['损耗类型/问题', '现象', '根因', '归因维度', '对应措施'],
    rows, [16, 40, 44, 10, 12], '损耗根因分析（2025-10）', freeze=4)
ws4 = wb.create_sheet('防损措施清单')
measures = [
    ['LP-01', 'FBA美西', '盘亏专项：高值SKU(≥$80)双人盘点+周2次循环盘点覆盖SKU扩至80%(现66%)',
     '仓储经理-李倩', '2025-11-15', '盘亏率-0.5pp', '月度盘点差异率复盘'],
    ['LP-02', '墨西哥海外仓', '防潮升级：温湿度IoT监控24h预警+受潮SKU隔离区+货架离地全覆盖',
     '海外仓主管-陈默', '2025-11-20', '仓储异常损耗-30%', '月度仓储异常金额环比'],
    ['LP-03', 'FBA美西/欧洲', '盘点差异闭环：差异SKU当周复盘会+盘盈盘亏电子台账+差异率>1%强制专项',
     '库存主管-王芳', '2025-11-10', '盘点净差异率<1%', 'COUNT_SPEC月度跟踪'],
    ['LP-04', '全渠道退货', '退货48h分级上架SOP强化：A/B/C三级时效考核+二次销售率目标≥75%',
     '退货主管-赵磊', '2025-11-30', '退货损耗率-0.3pp', '退货损耗金额/月'],
    ['LP-05', '全仓', '双11防损SOP：11-08~11-21高值SKU出入库双人复核+每日T+1对账+包装防护抽检',
     '运营总监-周琳', '2025-11-08', '大促期损耗率≤9月水平', '大促期周损耗率日报'],
    ['LP-06', 'FBA美西/欧洲', '平台扣款治理：扣款原因分类(赔付/仓储/误扣)+可申诉项30日内申诉',
     '财务BP-孙倩', '2025-11-25', '扣款申诉挽回率≥30%', '月度扣款分类报表'],
    ['LP-07', 'FBA美西', '内部异常调查：TK-Xmas/BB-1000/CM-90待查案件30天内结案+调监控录像',
     '风控专员-郑凯', '2025-11-30', '待查案件清零', 'LR-07超期升级'],
    ['LP-08', '杭州仓/FBA', '拣货校验：扫码复核+错发率KPI(目标<0.3%)+错发赔付联动',
     '仓储主管-李倩', '2025-11-20', '错发漏发损耗-40%', '月度错发金额'],
    ['LP-09', 'FBA欧洲/美西', '效期预警扩面：洗护/护臀膏类提前120天预警+清仓前移30天',
     '商品经理-刘洋', '2025-12-05', '过期清仓损耗-20%', '效期预警覆盖SKU数'],
]
W.style_sheet(ws4,
    ['措施编号', '适用范围', '措施内容', '责任人', '完成期限', '预期效果', '验证方式'],
    measures, [10, 14, 62, 14, 12, 22, 22],
    '棉朵BloomBaby · 新增零售防损措施清单（2025-11-01发布）',
    notes=['9项措施对应根因分析8类问题；LP-01/03/05针对盘亏主因，LP-02针对墨西哥仓储异常，LP-07处理待查案件。',
           '预期效果为方向性目标值，次月起按验证方式月度跟踪。'],
    freeze=4)
ws5 = wb.create_sheet('KPI与复盘')
rows = [
    ['核心KPI', '实物损耗率(全仓)=实物损耗金额/出库成本；综合损耗率=(实物+扣款)/出库成本',
     '红线', '综合>3.0%红色预警；单仓实物>2.5%专项核查'],
    ['次月目标', f"2025-11实物损耗率≤{rate_tbl[('2025-10','ALL')]['phys_rate']*100-0.3:.2f}%（10月{rate_tbl[('2025-10','ALL')]['phys_rate']*100:.2f}%环比降≥0.3pp）；综合损耗率≤2.30%（10月2.54%）",
     '依据', 'LP-01~09落地+双11 SOP执行'],
    ['复盘机制', '每月5日前出上月防损复盘：损耗率/类型结构/措施完成率/待查案件状态',
     '升级', '连续2月超阈或待查超30天→升级至运营VP'],
    ['与历史措施衔接', 'M-01~M-08继续执行；LP-05大促SOP为临时强化项，双11后评估是否固化',
     '边界', 'LP措施不替代历史措施，叠加执行'],
]
W.style_sheet(ws5, ['项目', '内容', '项目', '内容', '项目', '内容'],
    rows, [14, 56, 10, 56, 10, 40], '防损KPI与月度复盘机制', freeze=4)
ws6 = wb.create_sheet('口径说明')
W.style_sheet(ws6, ['项目', '口径'],
    [['实物损耗率', '分子=Σ实物损耗类型金额(盘亏/运输破损/退货损耗/过期清仓/仓储异常/错发漏发/内部异常)；分母=当月出库成本金额(附件02)'],
     ['综合损耗率', '分子=实物损耗金额+平台扣款金额；分母同上'],
     ['平台扣款', '资金损耗，数量=0，仅计入综合损耗率'],
     ['损耗类型占比', f"分母=当月全部仓实物损耗金额合计(2025-10为{oct_phys_total:,.0f} USD)"],
     ['盘点净差异率', '(盘亏金额-盘盈金额)/月均库存成本；>1.0%触发盘点专项'],
     ['待查/处理中', '台账处理状态≠已结案；LR-07要求30天内结案或升级'],
     ['数据快照', '台账2025-11-01导出，覆盖2025-09~10两个完整自然月']],
    [16, 110], '口径说明', freeze=4)
wb.save(os.path.join(DEL, '零售防损措施方案.xlsx'))

# ============ derived.json ============
derived = dict(
    months=MONTHS, whs=WHS,
    rate_tbl={f'{m}|{w}': {k: (round(v, 6) if isinstance(v, float) else v) for k, v in rate_tbl[(m, w)].items()}
              for m in MONTHS for w in WHS + ['ALL']},
    type_share={lt: {k: round(v, 6) if isinstance(v, float) else v for k, v in type_share[lt].items()} for lt in PHYS},
    type_share_sep=type_share_sep, oct_phys_total=round(oct_phys_total, 2),
    sep_phys_total=round(sep_phys_total, 2),
    top_sku=[[s, round(a, 2)] for s, a in top_sku],
    open_items_n=len(open_items), open_by_wh={k: round(v, 2) for k, v in open_by_wh.items()},
    count_rows=count_rows, prior=W.PRIOR_MEASURES,
    mom_pp=rate_tbl[('2025-10', 'ALL')]['phys_rate'] - rate_tbl[('2025-09', 'ALL')]['phys_rate'])
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# ============ 诊断打印 ============
for m in MONTHS:
    for w in WHS + ['ALL']:
        t = rate_tbl[(m, w)]
        print(m, w, 'phys$', round(t['phys_amt']), 'deduct', t['deduct'],
              'physRate', round(t['phys_rate'] * 100, 2), 'allRate', round(t['all_rate'] * 100, 2))
print('type_share Oct:', {k: round(v['share'] * 100, 1) for k, v in type_share.items()})
print('top_sku:', top_sku[:5])
print('open_items', len(open_items), open_by_wh)
for c in count_rows:
    print('count', c['month'], c['wh'], 'diff_rate', round(c['diff_rate'] * 100, 2), '%')
