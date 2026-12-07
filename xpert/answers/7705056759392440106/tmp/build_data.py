#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056759392440106 · 达人筛选与合作工作流/测算达人合作回报（B3）
场景：棉朵BloomBaby双11达人合作预算审批前，对9份合作提案按附件03测算规则
完成预估曝光→点击→订单→GMV→贡献毛利→ROI全链路测算，输出《双11达人合作回报测算表》。
预算$6,500，按ROI降序采纳。产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
from collections import Counter
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave51_common as W51
from wave51_common import CREATOR_BY_ID, PROPOSALS_T3, PLAT_NAME, style_sheet, SKU_ECON, BASE_DATE

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BUDGET = 6500
SELF_REPORT_TOL = 0.30   # 自报曝光与计算值偏差>30% → 标注

# ============ 回报测算（ROI-01~08实现） ============
def calc(p):
    c = CREATOR_BY_ID[p['cid']]
    hero, price, margin, cat1 = W51.sku_hero(p['skus'])
    # ROI-01 预估曝光 = 单条均播 × 条数 × 类型系数
    views = c['avg_views_90d'] * p['units'] * W51.TYPE_COEF[p['ctype']]
    # ROI-02 预估点击 = 曝光 × CTR(平台×类型)
    ctr = W51.CTR_TABLE[(p['plat'], p['ctype'])]
    clicks = views * ctr
    # ROI-03 预估订单 = 点击 × CVR(SKU一级类目)
    cvr = W51.CVR_BY_CAT1[cat1]
    orders = clicks * cvr
    # ROI-04/05 客单价=主推SKU零售价；GMV=订单×客单价
    aov = price
    gmv = orders * aov
    # ROI-06 贡献毛利 = GMV × 主推SKU毛利率目标
    contrib = gmv * margin
    # ROI-07 净回报与ROI
    net = contrib - p['fee']
    roi = net / p['fee']
    roas = gmv / p['fee']
    # ROI-08 分级
    if roi >= 1.5:
        band = '推荐采纳'
    elif roi >= 0.8:
        band = '备选观察'
    else:
        band = '不建议采纳'
    # 自报校验
    sr = p.get('self_report_views')
    if sr:
        dev = (sr - views) / views
        if abs(dev) > SELF_REPORT_TOL:
            flag = '自报偏高（%+.0f%%）' % (dev * 100) if dev > 0 else '自报偏低（%+.0f%%）' % (dev * 100)
        else:
            flag = '自报与计算值偏差≤30%，一致'
    else:
        flag = '未提供自报'
    return dict(p=p, c=c, hero=hero, hero_name=SKU_ECON[hero]['name'], price=price, margin=margin,
                cat1=cat1, skus=p['skus'], views=views, ctr=ctr, clicks=clicks, cvr=cvr,
                orders=orders, aov=aov, gmv=gmv, contrib=contrib, net=net, roi=roi, roas=roas,
                band=band, self_flag=flag)

results = [calc(p) for p in PROPOSALS_T3]
# 采纳：ROI降序，band≠不建议，累计fee≤预算
eligible = sorted([r for r in results if r['band'] != '不建议采纳'], key=lambda x: -x['roi'])
selected, cum = [], 0
for r in eligible:
    if cum + r['p']['fee'] <= BUDGET:
        selected.append(r); cum += r['p']['fee']
for r in results:
    r['adopt'] = '采纳' if r in selected else ('预算未入选' if r['band'] != '不建议采纳' else '不建议采纳')
sel_sorted = sorted(selected, key=lambda x: -x['roi'])
print('采纳%d个，预算使用$%d/$%d' % (len(selected), cum, BUDGET))
for r in sorted(results, key=lambda x: -x['roi']):
    print(' %-4s %-22s views=%.0f clicks=%.0f orders=%.1f gmv=%.0f contrib=%.0f net=%.0f ROI=%.2f ROAS=%.2f %s %s' % (
        r['p']['pid'], r['c']['handle'], r['views'], r['clicks'], r['orders'], r['gmv'],
        r['contrib'], r['net'], r['roi'], r['roas'], r['band'], r['adopt']))
sel_gmv = sum(r['gmv'] for r in selected)
sel_contrib = sum(r['contrib'] for r in selected)
sel_net = sum(r['net'] for r in selected)
print('选中合计: GMV=%.0f 贡献毛利=%.0f 净回报=%.0f' % (sel_gmv, sel_contrib, sel_net))

# ============ 附件01 合作提案清单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合作提案'
hdr = ['提案ID', '达人ID', '账号', '平台', '内容类型', '关联SKU', '主推SKU', '报价(USD)', '交付条数',
       '档期', '自报预估曝光', '合作备注']
data = []
for p in PROPOSALS_T3:
    c = CREATOR_BY_ID[p['cid']]
    hero = p['skus'][0]
    data.append([p['pid'], p['cid'], c['handle'], PLAT_NAME[p['plat']], p['ctype'],
                 '、'.join(p['skus']), '%s %s' % (hero, SKU_ECON[hero]['name']), p['fee'], p['units'],
                 p['window'], p['self_report_views'] if p['self_report_views'] else '未提供', p['note']])
style_sheet(ws, hdr, data, [8, 9, 20, 15, 11, 18, 20, 10, 9, 18, 13, 30],
 '棉朵BloomBaby · 附件01 双11达人合作提案清单（9份，基准日2025-11-01）',
 notes=['口径说明：①"主推SKU"=关联SKU清单首个，用于客单价与毛利率取值（ROI-04/06）；②"自报预估曝光"为达人报价单自报值，仅用于ROI-08校验，不作为测算输入；③报价为达人报价（USD），未含赠品与投流费用。'])
wb.save(os.path.join(ATT, '附件01_合作提案清单.xlsx'))

# ============ 附件02 达人主数据与SKU基准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '达人测算基数'
hdr = ['达人ID', '账号', '平台', '类目', '近90天单条平均曝光', '互动率(%)', '参考报价(USD/条)', '历史合作次数']
data = []
for p in PROPOSALS_T3:
    c = CREATOR_BY_ID[p['cid']]
    data.append([c['cid'], c['handle'], PLAT_NAME[c['plat']], c['category'], c['avg_views_90d'],
                 c['eng_rate'], c['fee_ref'], c['collabs']])
style_sheet(ws, hdr, data, [9, 20, 15, 12, 18, 10, 14, 12],
 '棉朵BloomBaby · 附件02 达人测算基数（9位提案达人，基准日2025-11-01）',
 notes=['口径说明：①"近90天单条平均曝光"为测算曝光基数（ROI-01）；②互动率与历史合作次数供参考，不进入测算公式；③粉丝数详见达人库。'])
ws2 = wb.create_sheet('SKU测算基准')
hdr2 = ['SKU编码', '商品名称', '一级类目', '建议零售价(USD)', '毛利率目标', '用途']
used_skus = sorted({s for p in PROPOSALS_T3 for s in p['skus']})
data2 = []
for s in used_skus:
    e = SKU_ECON[s]
    role = '主推件（客单价/毛利率取值）' if any(p['skus'][0] == s for p in PROPOSALS_T3) else '搭配件（不进入测算）'
    data2.append([s, e['name'], e['cat1'], e['price'], e['margin_target'], role])
style_sheet(ws2, hdr2, data2, [10, 18, 10, 14, 12, 30],
 '棉朵BloomBaby · 附件02 SKU测算基准（源自SKU总表2025-10-31）',
 notes=['口径说明：①客单价=主推SKU建议零售价（ROI-04）；②贡献毛利率=主推SKU毛利率目标（ROI-06）；③搭配件仅作内容场景参考，不进入数值测算。'])
wb.save(os.path.join(ATT, '附件02_达人主数据与SKU基准.xlsx'))

# ============ 附件03 测算规则与基准参数 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '测算规则'
hdr = ['规则编号', '规则名称', '公式/判定条件', '说明']
rules = [
 ['ROI-01', '预估曝光', '预估曝光 = 达人近90天单条平均曝光 × 交付条数 × 内容类型系数', '类型系数：短视频1.00/图文轮播0.70/直播切片1.30/长视频测评0.60；达人自报曝光不作为输入'],
 ['ROI-02', '预估点击', '预估点击 = 预估曝光 × CTR基准（平台×内容类型，见本表下方CTR表）', 'CTR为品牌历史达人合作基准'],
 ['ROI-03', '预估订单', '预估订单 = 预估点击 × CVR基准（主推SKU一级类目，见本表下方CVR表）', 'CVR为品牌历史达人合作基准'],
 ['ROI-04', '客单价', '客单价 = 主推SKU建议零售价（USD）', '主推SKU=关联SKU清单首个；搭配件不进入客单价'],
 ['ROI-05', '预估GMV', '预估GMV(USD) = 预估订单 × 客单价', 'GMV为渠道成交额口径（退款前）'],
 ['ROI-06', '贡献毛利', '贡献毛利(USD) = 预估GMV × 主推SKU毛利率目标', '毛利率目标源自SKU总表，不含平台佣金与履约费'],
 ['ROI-07', '净回报与ROI', '净回报 = 贡献毛利 − 报价；ROI = 净回报 ÷ 报价；ROAS = 预估GMV ÷ 报价', 'ROI>0表示贡献毛利覆盖报价'],
 ['ROI-08', '结论分级与采纳', 'ROI≥1.5→推荐采纳；0.8≤ROI<1.5→备选观察；ROI<0.8→不建议采纳；自报曝光与计算值偏差>30%→标注"自报偏高/偏低"；采纳=备选+推荐中按ROI降序累计报价≤预算', '预算约束见附件04'],
]
style_sheet(ws, hdr, rules, [10, 20, 90, 50],
 '棉朵BloomBaby · 附件03 达人合作回报测算规则（ROI-01~ROI-08，基准日2025-11-01）',
 notes=['口径说明：①全部金额单位USD；②百分比指标分母见各行公式；③测算为计划估计值，非承诺业绩。'])
ws2 = wb.create_sheet('CTR基准表')
hdr2 = ['平台', '内容类型', 'CTR(点击/曝光)']
data2 = [[p, t, '%.1f%%' % (v * 100)] for (p, t), v in sorted(W51.CTR_TABLE.items())]
style_sheet(ws2, hdr2, data2, [15, 14, 14],
 '棉朵BloomBaby · CTR基准表（分母=预估曝光）',
 notes=['口径说明：CTR=预估点击÷预估曝光；按平台×内容类型取值，无匹配组合不得使用。'])
ws3 = wb.create_sheet('CVR基准表')
hdr3 = ['SKU一级类目', 'CVR(订单/点击)']
data3 = [[k, '%.1f%%' % (v * 100)] for k, v in sorted(W51.CVR_BY_CAT1.items())]
style_sheet(ws3, hdr3, data3, [16, 16],
 '棉朵BloomBaby · CVR基准表（分母=预估点击）',
 notes=['口径说明：CVR=预估订单÷预估点击；按主推SKU一级类目取值。'])
ws4 = wb.create_sheet('类型系数')
hdr4 = ['内容类型', '曝光系数']
data4 = [[k, v] for k, v in W51.TYPE_COEF.items()]
style_sheet(ws4, hdr4, data4, [16, 12],
 '棉朵BloomBaby · 内容类型曝光系数（ROI-01）',
 notes=['口径说明：系数=该类型单条内容相对短视频的平均曝光倍率。'])
wb.save(os.path.join(ATT, '附件03_回报测算规则与基准参数.xlsx'))

# ============ 附件04 目标与预算 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '目标与预算'
hdr = ['项目', '内容', '说明']
data = [
 ['活动', '双11达人合作批次（TT-US/TT-UK/IG-US/IG-EU/YT-US）', '档期2025-11-05~11-18'],
 ['预算上限', 'USD 6,500', '达人报价合计上限，不含赠品与投流'],
 ['采纳规则', '按ROI降序采纳"推荐采纳"与"备选观察"提案，累计报价≤预算；ROI<0.8不建议采纳不进入预算', '见附件03 ROI-08'],
 ['业绩目标', '本批次达人渠道归因GMV≥USD 20,000；平均ROI≥0.8', '考核口径=预估口径复盘'],
 ['SKU策略', '主推消耗品NB-DB02/NB-Pull/NB-DB01/FW-80与大件BB-1000/CM-90/CS-200', '双11走量+利润组合'],
 ['风险提示', 'P-03自报曝光120万显著高于达人库均值，须按ROI-08校验标注', '自报仅供参考'],
 ['审批要求', '测算表经达人运营负责人复核后提交营销总监审批', '—'],
]
style_sheet(ws, hdr, data, [14, 80, 50],
 '棉朵BloomBaby · 附件04 双11达人合作目标与预算（基准日2025-11-01）',
 notes=['口径说明：①预算为硬约束，超支提案不得采纳；②GMV目标为归因口径（7天窗口）。'])
wb.save(os.path.join(ATT, '附件04_本次合作目标与预算.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '提案测算明细'
hdr = ['提案ID', '达人', '平台', '内容类型', '主推SKU', '报价USD', '交付条数', '预估曝光', 'CTR', '预估点击',
       'CVR', '预估订单', '客单价USD', '预估GMV USD', '毛利率', '贡献毛利USD', '净回报USD', 'ROI', 'ROAS',
       '结论分级', '采纳标记', '自报校验']
data = []
for r in sorted(results, key=lambda x: x['p']['pid']):
    data.append([r['p']['pid'], r['c']['handle'], PLAT_NAME[r['p']['plat']], r['p']['ctype'],
                 r['hero'], r['p']['fee'], r['p']['units'], round(r['views']),
                 '%.1f%%' % (r['ctr'] * 100), round(r['clicks']), '%.1f%%' % (r['cvr'] * 100),
                 '%.1f' % r['orders'], '%.1f' % r['aov'], '%.2f' % r['gmv'],
                 '%.2f' % r['margin'], '%.2f' % r['contrib'], '%.2f' % r['net'],
                 '%.2f' % r['roi'], '%.2f' % r['roas'], r['band'], r['adopt'], r['self_flag']])
style_sheet(ws, hdr, data, [8, 20, 15, 11, 10, 9, 9, 11, 8, 10, 8, 9, 10, 12, 8, 12, 10, 8, 8, 12, 11, 30],
 '棉朵BloomBaby · 双11达人合作回报测算表（基准日2025-11-01）· 提案测算明细',
 notes=['口径说明：①预估曝光=单条均播×条数×类型系数；②客单价=主推SKU零售价；③贡献毛利=GMV×主推SKU毛利率目标；④ROI=净回报÷报价，ROAS=GMV÷报价；⑤金额单位USD。'])
ws2 = wb.create_sheet('ROI排名与采纳建议')
hdr2 = ['排名', '提案ID', '达人', '报价USD', '预估GMV USD', '贡献毛利USD', 'ROI', 'ROAS', '结论分级', '采纳标记', '未采纳原因']
data2 = []
rank = 0
for r in sorted(results, key=lambda x: -x['roi']):
    rank += 1
    reason = {'采纳': '—', '预算未入选': '预算$%s已用完（累计报价$%s）' % (f'{BUDGET:,}', f'{cum:,.0f}'),
              '不建议采纳': 'ROI<0.8，贡献毛利不足以覆盖报价'}[r['adopt']]
    data2.append([rank, r['p']['pid'], r['c']['handle'], r['p']['fee'], '%.2f' % r['gmv'],
                  '%.2f' % r['contrib'], '%.2f' % r['roi'], '%.2f' % r['roas'], r['band'], r['adopt'], reason])
style_sheet(ws2, hdr2, data2, [7, 8, 20, 10, 13, 13, 8, 8, 12, 11, 40],
 '棉朵BloomBaby · ROI排名与采纳建议（按ROI降序）',
 notes=['口径说明：①采纳=推荐/备选中按ROI降序累计报价≤$6,500；②预算未入选=结论合格但预算耗尽；③不建议采纳=ROI<0.8。'])
ws3 = wb.create_sheet('预算执行汇总')
hdr3 = ['项目', '数值', '口径说明']
data3 = [
 ['预算上限(USD)', BUDGET, '附件04硬约束'],
 ['已采纳提案数', len(selected), 'ROI≥0.8且按ROI降序入预算'],
 ['已采纳报价合计(USD)', '%.2f' % cum, 'P-02+P-04+P-09+P-01'],
 ['预算剩余(USD)', '%.2f' % (BUDGET - cum), '—'],
 ['已采纳预估GMV合计(USD)', '%.2f' % sel_gmv, '4份提案测算GMV加总'],
 ['已采纳贡献毛利合计(USD)', '%.2f' % sel_contrib, '4份提案测算贡献毛利加总'],
 ['已采纳净回报合计(USD)', '%.2f' % sel_net, '贡献毛利合计−报价合计'],
 ['已采纳加权平均ROI', '%.2f' % (sel_net / cum), '净回报合计÷报价合计'],
 ['预算未入选提案', 'P-08(@mum.and.co.uk,ROI1.35)、P-07(@mom.life.hacks,ROI1.17)', '结论备选但预算耗尽，可下批次复评'],
 ['不建议采纳提案', 'P-05(ROI-0.10)、P-03(ROI-0.39)、P-06(ROI-0.74)', 'ROI<0.8，建议不投入'],
]
style_sheet(ws3, hdr3, data3, [30, 60, 50],
 '棉朵BloomBaby · 双11达人合作回报测算表 · 预算执行汇总',
 notes=['口径说明：加权平均ROI=已采纳净回报合计÷已采纳报价合计；GMV/毛利为测算估计值。'])
ws4 = wb.create_sheet('自报曝光校验')
hdr4 = ['提案ID', '达人', '计算预估曝光', '自报曝光', '偏差率', '校验结论']
data4 = []
for r in results:
    p = r['p']
    if p.get('self_report_views'):
        dev = (p['self_report_views'] - r['views']) / r['views'] * 100
        data4.append([p['pid'], r['c']['handle'], round(r['views']), p['self_report_views'],
                      '%+.1f%%' % dev, r['self_flag'] + '，测算以达人库均值为准'])
    else:
        data4.append([p['pid'], r['c']['handle'], round(r['views']), '未提供', '—', '无自报，不校验'])
style_sheet(ws4, hdr4, data4, [8, 20, 14, 13, 10, 46],
 '棉朵BloomBaby · 自报曝光校验（ROI-08）',
 notes=['口径说明：偏差率=(自报−计算)÷计算×100%；|偏差|>30%标注偏高/偏低；自报不作为测算输入。'])
wb.save(os.path.join(DEL, '双11达人合作回报测算表.xlsx'))

# ============ derived.json ============
derived = dict(
    budget=BUDGET, selected_pids=[r['p']['pid'] for r in sel_sorted],
    selected_fees={r['p']['pid']: r['p']['fee'] for r in sel_sorted},
    cum_fee=cum, remaining=BUDGET - cum,
    sel_gmv=sel_gmv, sel_contrib=sel_contrib, sel_net=sel_net,
    weighted_roi=sel_net / cum,
    results=[dict(pid=r['p']['pid'], cid=r['p']['cid'], handle=r['c']['handle'], plat=r['p']['plat'],
                  ctype=r['p']['ctype'], skus=r['p']['skus'], hero=r['hero'], fee=r['p']['fee'],
                  units=r['p']['units'], window=r['p']['window'],
                  views=round(r['views']), ctr=r['ctr'], clicks=round(r['clicks']),
                  cvr=r['cvr'], orders=round(r['orders'], 1), aov=r['aov'],
                  gmv=round(r['gmv'], 2), margin=r['margin'], contrib=round(r['contrib'], 2),
                  net=round(r['net'], 2), roi=round(r['roi'], 4), roas=round(r['roas'], 4),
                  band=r['band'], adopt=r['adopt'], self_flag=r['self_flag'],
                  self_report=r['p'].get('self_report_views')) for r in results],
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
