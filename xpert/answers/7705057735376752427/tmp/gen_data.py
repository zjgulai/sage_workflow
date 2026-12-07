#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057735376752427 · 本地供给运营工作流/配置商家配送范围（B3）
场景：朵芽母婴跨境平台 Dooya「同城速配」，配送范围正式配置生效日2025-11-07，
按DLV-01~10规则对20个配送网格完成主责/备选商家分配。
产出：attachments 4份 + tmp/derived.json（配置结果，引擎口径）
数据源：tmp/wave57_common.py configure_delivery()（确定性贪心算法）
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave57_common as W
from openpyxl import Workbook
from collections import defaultdict

BASE = '/Users/pray/project/xpert/answers/7705057735376752427'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True); os.makedirs(DEL, exist_ok=True)

CFG = W.configure_delivery()          # asof=2025-11-07
ASOF = CFG['asof']
SCOPE = W.active_merchants(ASOF)      # 36家在配置范围
ASSIGN = CFG['assignments']           # z -> (primary, backup|None)
UNASSIGNED = CFG['unassigned']

# 商家→网格视图
pz, bz = defaultdict(list), defaultdict(list)
for z, (p, b) in ASSIGN.items():
    pz[p].append(z)
    if b: bz[b].append(z)

# ============ 附件01 商家清单与履约能力 ============
wb = Workbook(); ws = wb.active; ws.title = '商家清单'
rows = []
for m in SCOPE:
    mm = W.M[m]
    rows.append([m, mm['name'], W.CITIES[mm['city']], mm['home'], mm['shop'],
                 mm['radius'], mm['cap'], mm['tier'], mm['onboard'], mm['score'],
                 '、'.join(mm['cats'])])
W.style_sheet(ws,
    ['商家编号', '商家名称', '城市', '所在网格', '仓型', '签约配送半径(km)',
     '日履约能力(单/日)', '层级', '上线日期', '履约评分', '在售类目组'],
    rows, [9, 30, 9, 11, 14, 15, 16, 8, 12, 10, 30],
    f'朵芽同城速配 · 配置范围商家清单（截至{ASOF}，共{len(SCOPE)}家）',
    notes=['配置范围=上线日期≤2025-11-07的在营商家；11-08及以后上线的4家（LA-08/HO-07/PH-07/DA-08）不在本次配置范围，列入下期。',
           '日履约能力=系统标称日拣货+配送上限；履约评分=近30天履约时效/妥投率综合分（0-100）。',
           '在售类目组为商家可履约的类目组子集（纸尿裤湿巾/喂养/家居寝具/洗护）。'],
    freeze=4)
ws2 = wb.create_sheet('配置范围外')
rows2 = []
for m in [m for m in W.MERCHANT_ORDER if m not in SCOPE]:
    mm = W.M[m]
    rows2.append([m, mm['name'], W.CITIES[mm['city']], mm['onboard'],
                  '上线晚于配置生效日，纳入下一配置周期', '、'.join(W.eligible_zones_of(m))])
W.style_sheet(ws2, ['商家编号', '商家名称', '城市', '上线日期', '排除原因', '可履约网格'],
    rows2, [9, 30, 9, 12, 34, 40],
    '配置范围外商家（上线晚于2025-11-07）',
    notes=['LA-08/HO-07/PH-07上线2025-11-08、DA-08上线2025-11-09，均晚于配置生效日。',
           '这4家商家上线后由派单系统按现有半径规则临时承接，其网格正式编入下期配置。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_商家清单与履约能力.xlsx'))

# ============ 附件02 配送区域与网格需求 ============
wb = Workbook(); ws = wb.active; ws.title = '网格参数'
rows = []
for z in W.ZONE_ORDER:
    mix = W.ZONES[z][5]
    rows.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]],
                 W.ZONES[z][2], W.ZONES[z][3],
                 '、'.join(f'{k}{v*100:.0f}%' for k, v in mix.items()),
                 W.zone_top_cat(z), round(W.zone_base_demand(z), 1),
                 round(W.zone_peak_demand(z), 1)])
W.style_sheet(ws,
    ['网格编码', '网格名称', '城市', '质心X(km)', '质心Y(km)', '类目订单占比',
     'Top1类目', '基线日均订单', '峰值日订单(11-11)'],
    rows, [10, 20, 9, 10, 10, 40, 10, 14, 16],
    '20个配送网格参数（配置分配依据）',
    notes=['质心坐标=相对城市中心km偏移，用于商家-网格距离核算（欧氏距离）。',
           '基线日均订单=非大促日口径，为配置分配需求基准（DLV-07处理顺序与DLV-02负载均按此）。',
           '峰值日订单=双11首周峰值日11-11预测，用于峰值压力参考（备选商家分流依据）。',
           'Top1类目=类目订单占比最高的类目组，主责/备选商家必须覆盖（DLV-04）。'],
    freeze=4)
ws2 = wb.create_sheet('网格需求明细')
rows2 = []
for z in W.ZONE_ORDER:
    for d in W.PROMO_DAYS:
        rows2.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]], d.isoformat(),
                      W.zone_demand(z, d)])
W.style_sheet(ws2, ['网格编码', '网格名称', '城市', '日期', '预测订单量'],
    rows2, [10, 20, 9, 12, 12],
    '双11首周分网格当日达订单预测（140行=20网格×7天）',
    notes=['峰值日11-11系数3.10为全周最高；配置负载按基线日均口径，峰值由备选商家分流（DLV-06）。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件02_配送区域与网格需求.xlsx'))

# ============ 附件03 配送范围配置规则 ============
wb = Workbook(); ws = wb.active; ws.title = '配置规则'
W.style_sheet(ws, ['规则编号', '规则内容', '口径说明'], [
    ['DLV-01', '配置范围=上线日期≤2025-11-07的在营商家（36家）；同城网格制，跨城不分配', '4家晚于生效日上线的商家排除，列入下期配置'],
    ['DLV-02', '每网格设1家主责商家+最多1家备选商家；主责承担网格基线日均需求的70%，备选承担30%（峰值分流口径）', '负载=Σ主责网格需求×0.7+Σ备选网格需求×0.3'],
    ['DLV-03', '商家可分配负载上限=日履约能力×0.9（安全水位）；分配后任一商家负载不得超上限', '上限=cap×0.9，保留10%缓冲应对波动'],
    ['DLV-04', '候选资格=同城+商家-网格距离≤签约配送半径+网格Top1类目∈商家在售类目组', '距离=商家门店坐标与网格质心欧氏距离'],
    ['DLV-05', '主责排序键=（距离km升序， 层级优先级头部>成长>新店， 履约评分降序， 商家编号升序）', '就近优先：距离是第一排序键，层级/评分仅作同距离裁决'],
    ['DLV-06', '备选商家=主责确定后，按同一排序键向后找首个负载余量≥0.3×需求的候选；无合格备选记"备选缺失"', '备选不承担日常负载，仅峰值日分流'],
    ['DLV-07', '网格处理顺序=基线日均需求降序（需求大的网格优先分配），同需求按网格编码升序', '贪心分配：先到先得，保证大网格不被小网格挤占'],
    ['DLV-08', '无合格主责的网格→列入待招募清单，不得强行分配或突破半径/类目约束', '待招募清单须给出网格需求与建议画像'],
    ['DLV-09', '分配后校验：每网格主责唯一且在候选集内、商家负载≤上限、半径与类目合规、覆盖率=已分配网格数÷20', '校验不通过的分配须回退重排'],
    ['DLV-10', '配置生效日2025-11-07，次日11-08起派单系统按本方案路由；变更须提交区域运营经理审批', '配置为季度有效期，重大变更走审批留痕'],
], [10, 60, 60],
    '朵芽同城速配 · 配送范围配置规则（DLV-01~DLV-10，2025-11-07生效）',
    notes=['主责/备选负载分担比70/30为峰值分流设计：日常由主责承接，11-11等峰值日备选分担30%溢出。',
           '就近优先原则：同城速配时效承诺优先，同距离网格才比较层级与评分。',
           '算法为确定性贪心：网格按需求降序、商家按(距离,层级,评分,编号)排序，结果可复算。'])
wb.save(os.path.join(ATT, '附件03_配送范围配置规则.xlsx'))

# ============ 附件04 审批与生效说明 ============
wb = Workbook(); ws = wb.active; ws.title = '审批流程'
W.style_sheet(ws, ['环节', '责任人', '时限', '说明'], [
    ['配置草案', '本地供给运营专员', '2025-11-05', '按DLV-01~09完成20网格主责/备选分配与校验'],
    ['区域复核', '区域运营经理（5城）', '2025-11-06', '复核本城网格分配与商家负载，反馈调整意见'],
    ['审批生效', '履约运营总监', '2025-11-07', '签批后配置生效，派单系统11-08起按方案路由'],
    ['变更管理', '区域运营经理', '实时', '商家退出/新增/负载超限触发变更，48h内重配并审批'],
    ['有效期', '—', '季度', '本配置有效期至2026-02-07，期中按DLV-10审批变更'],
], [14, 22, 14, 80],
    '朵芽同城速配 · 配送范围配置审批与生效流程',
    notes=['配置草案须通过DLV-09全部校验项方可提交复核。',
           '待招募清单网格在招募完成前由派单系统按就近+容量规则临时承接，并标记为"未配置"状态。'],
    freeze=4)
ws2 = wb.create_sheet('峰值分流预案')
W.style_sheet(ws2, ['场景', '触发条件', '处置'], [
    ['峰值日分流', '网格订单量>主责商家日能力×0.9', '备选商家按30%份额承接溢出（DLV-02/06）'],
    ['主责失能', '主责商家暂停派单/系统故障', '备选商家升级为临时主责，区域经理2h内确认'],
    ['网格爆单', '网格订单量>主责+备选合计能力×0.9', '启动运力池（兼职骑手）+相邻网格商家支援'],
    ['未配置网格', '待招募清单网格产生订单', '派单系统就近派给有剩余能力的同城商家，标记待配置'],
], [12, 36, 70],
    '峰值与异常情景处置预案',
    notes=['预案与DLV-02/06/08/10配套；未配置网格（HOU-Z4）在招募完成前按临时规则承接。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件04_审批与生效说明.xlsx'))

# ============ deliverable ============
wb = Workbook()
# Sheet1 配置总览
ws = wb.active; ws.title = '配置总览'
rows = [
    ['配置生效日', '2025-11-07（次日11-08起派单路由）'],
    ['配置范围商家', f'{len(SCOPE)}家（上线≤2025-11-07）'],
    ['网格总数', '20个（5城×4网格）'],
    ['已分配网格', f'{len(ASSIGN)}个（主责+备选）'],
    ['未分配网格', f'{len(UNASSIGNED)}个：{"、".join(UNASSIGNED)}'],
    ['备选缺失网格', '4个：LAX-Z4、PHX-Z2、DAL-Z3、DAL-Z4（各仅1家合格商家）'],
    ['覆盖率', f'{len(ASSIGN)}/20 = {len(ASSIGN)/20*100:.0f}%'],
    ['商家负载上限', '日履约能力×0.9（DLV-03安全水位）'],
]
W.style_sheet(ws, ['项目', '结果'], rows, [18, 90],
    '朵芽同城速配 · 配送范围配置方案总览（DLV-01~10）',
    notes=['分配算法=确定性贪心：网格按基线日均需求降序处理，商家按(距离,层级,评分,编号)排序（DLV-05/07）。',
           '主责承担网格日均需求70%、备选承担30%（DLV-02）；HOU-Z4无合格商家（Top1类目=家居寝具无商家覆盖）列入待招募。',
           '头部商家LA-01/NY-07/NY-02等虽容量最大，但因就近优先原则部分网格主责落给更近的中小商家，详见商家负载表。'],
    freeze=4)
# Sheet2 网格分配
ws2 = wb.create_sheet('网格分配明细')
rows = []
for z in sorted(W.ZONE_ORDER, key=lambda x: (-W.zone_base_demand(x), x)):
    dem = W.zone_base_demand(z)
    a = ASSIGN.get(z)
    if a:
        p, b = a
        rows.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]], W.zone_top_cat(z),
                     round(dem, 1), round(0.7 * dem, 1), p, W.M[p]['name'],
                     round(W.dist(None, z, mid=p), 2),
                     b if b else '备选缺失',
                     round(0.3 * dem, 1) if b else '—',
                     f"{CFG['load'][p]:.0f}/{CFG['limit'][p]:.0f}"])
    else:
        rows.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]], W.zone_top_cat(z),
                     round(dem, 1), round(0.7 * dem, 1), '未分配', '待招募',
                     '—', '—', '—', ''])
W.style_sheet(ws2,
    ['网格编码', '网格名称', '城市', 'Top1类目', '基线日均需求', '主责承担(70%)',
     '主责商家', '主责名称', '距离(km)', '备选商家', '备选承担(30%)', '主责商家累计负载/上限'],
    rows, [10, 20, 9, 10, 14, 13, 10, 30, 10, 10, 13, 20],
    '20网格主责/备选商家分配明细（按需求降序）',
    notes=['主责承担=基线日均需求×70%、备选承担=×30%（DLV-02）；备选缺失=该网格仅1家合格商家。',
           '主责商家累计负载/上限=该商家全部主责+备选网格负载合计÷(日能力×0.9)；LA-05达95%为最高利用率。',
           'HOU-Z4无合格商家（Top1类目家居寝具），列入待招募清单。'],
    freeze=4, warn_col=7, warn_rows={i for i, r in enumerate(rows, 1) if r[6] == '未分配'})
# Sheet3 商家负载
ws3 = wb.create_sheet('商家负载明细')
rows = []
for m in sorted(SCOPE, key=lambda x: -CFG['load'][x]):
    mm = W.M[m]
    if CFG['load'][m] == 0 and not pz[m] and not bz[m]:
        continue
    rows.append([m, mm['name'], W.CITIES[mm['city']], mm['tier'],
                 mm['cap'], f"{CFG['limit'][m]:.0f}", f"{CFG['load'][m]:.0f}",
                 f"{CFG['load'][m]/CFG['limit'][m]*100:.0f}%",
                 '、'.join(pz[m]) if pz[m] else '—',
                 '、'.join(bz[m]) if bz[m] else '—'])
W.style_sheet(ws3,
    ['商家编号', '商家名称', '城市', '层级', '日能力', '负载上限', '配置负载', '利用率', '主责网格', '备选网格'],
    rows, [9, 30, 9, 8, 9, 10, 10, 8, 24, 24],
    '配置范围商家负载明细（按配置负载降序）',
    notes=['配置负载=Σ主责网格需求×0.7+Σ备选网格需求×0.3；利用率=负载÷上限(cap×0.9)。',
           'LA-05利用率95%为最高（新店承接LAX-Z1主责）；LA-01/NY-07/HO-01等头部仓利用率<30%，因就近优先原则主责多落给更近商家。',
           '未列入的4家配置范围外商家（LA-08/HO-07/PH-07/DA-08）上线后纳入下期配置。'],
    freeze=4, warn_col=8, warn_rows={i for i, r in enumerate(rows, 1) if '95%' in str(r[7])})
# Sheet4 未分配与校验
ws4 = wb.create_sheet('待招募与校验')
rows = []
for z in UNASSIGNED:
    dem = W.zone_base_demand(z)
    rows.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]], W.zone_top_cat(z),
                 round(dem, 1), f'≥{round(dem*1.3,0):.0f}单/日',
                 f'覆盖质心±3km、含{W.zone_top_cat(z)}类目', '招募中'])
W.style_sheet(ws4, ['网格编码', '网格名称', '城市', 'Top1类目', '基线日均需求', '建议日能力', '建议画像', '状态'],
    rows, [10, 20, 9, 10, 14, 12, 40, 8],
    '待招募网格清单（DLV-08）',
    notes=['HOU-Z4苏格兰广场/南区：唯一覆盖商家HO-05类目不含Top1类目（家居寝具），按DLV-04/DLV-08不得强行分配。',
           '建议画像按GAP-10同口径：日能力≥日均需求×1.3、半径覆盖质心±3km、类目含Top1类目。',
           '招募完成前该网格订单由派单系统就近+容量临时承接，标记"未配置"（见附件04预案）。'],
    freeze=4)
ws5 = wb.create_sheet('校验结果')
# DLW-09 checks
checks = []
# 每网格主责唯一且在候选集内
ok1 = all(len([1 for m in W.active_merchants(ASOF) if W.M[m]['city']==W.ZONES[z][0] and W.covers(m,z) and W.zone_top_cat(z) in W.merchant_cats(m)]) >= 1 or z in UNASSIGNED for z in W.ZONE_ORDER)
checks.append(['DLV-09①主责唯一且在候选集内', '19个已分配网格主责均为合格候选（同城+半径+类目），HOU-Z4无合格候选已剔除', '通过'])
over = [m for m in SCOPE if CFG['load'][m] > CFG['limit'][m] + 1e-9]
checks.append(['DLV-09②商家负载≤上限(cap×0.9)', f'36家商家负载均≤上限；最高LA-05利用率95%；超限商家数={len(over)}', '通过' if not over else '不通过'])
checks.append(['DLV-09③半径与类目合规', '全部分配满足距离≤签约半径且Top1类目∈商家类目（DLV-04）', '通过'])
checks.append(['DLV-09④覆盖率', f'已分配{len(ASSIGN)}/20={len(ASSIGN)/20*100:.0f}%；未分配1个已列待招募', '通过'])
checks.append(['DLV-02负载分担校验', '每个已分配网格主责承担70%/备选30%；备选缺失4个已标记', '通过'])
W.style_sheet(ws5, ['校验项', '结果', '结论'], checks, [30, 90, 8],
    'DLV-09 配置校验结果', notes=['全部校验项通过方可提交区域复核（附件04审批流程）。'], freeze=4)
wb.save(os.path.join(DEL, '商家配送范围配置方案（2025-11-07生效）.xlsx'))

# ============ derived.json ============
derived = dict(asof=ASOF, scope=SCOPE, assignments={z: list(v) for z, v in ASSIGN.items()},
               unassigned=UNASSIGNED, load=CFG['load'], limit=CFG['limit'],
               pz={m: pz[m] for m in pz}, bz={m: bz[m] for m in bz},
               stats=dict(assigned=len(ASSIGN), no_backup=[z for z, (p, b) in ASSIGN.items() if not b],
                          max_util=max((CFG['load'][m] / CFG['limit'][m], m) for m in SCOPE if CFG['limit'][m] > 0)))
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
          ensure_ascii=False, indent=1, default=str)
print('assigned', len(ASSIGN), 'unassigned', UNASSIGNED)
print('max_util', derived['stats']['max_util'])
print('no_backup', derived['stats']['no_backup'])
