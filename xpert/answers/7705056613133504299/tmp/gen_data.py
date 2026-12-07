#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056613133504299 · 本地供给运营工作流/分析区域供给缺口（B3）
场景：朵芽母婴跨境平台 Dooya「同城速配」，基准日2025-11-05（双11启动前3天）
对20个配送网格做供需缺口分析。
产出：attachments 4份 + tmp/derived.json（缺口判定结果，引擎口径）
数据源：tmp/wave57_common.py（确定性生成）
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave57_common as W
from openpyxl import Workbook
from collections import defaultdict

BASE = '/Users/pray/project/xpert/answers/7705056613133504299'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True); os.makedirs(DEL, exist_ok=True)

ASOF = W.GAP_ASOF            # 2025-11-05
ACTIVE = W.active_merchants(ASOF)
SUP = W.supply_by_zone(ASOF)
DEM = W.demand_by_zone_week_avg()

# ============ 缺口判定（GAP口径，引擎侧预计算供 golden 一致性核对） ============
def tier(r):
    if r >= 1.2: return '充足'
    if r >= 0.9: return '紧张'
    if r >= 0.7: return '缺口'
    return '严重缺口'

tot_dem = sum(DEM.values()); tot_sup = sum(SUP.values())
zone_rows = {}
for z in W.ZONE_ORDER:
    r = SUP[z] / DEM[z] if SUP[z] else 0.0
    pri = round(DEM[z] * max(0.0, 1.2 - r), 1) if r < 1.2 else 0.0
    # 归因
    elig = [m for m in ACTIVE if W.ZONES[z][0] == W.M[m]['city'] and W.covers(m, z)
            and W.zone_top_cat(z) in W.merchant_cats(m)]
    if SUP[z] == 0:
        cause = '无覆盖'
    elif len(elig) == 1:
        cause = '单商家独撑'
    else:
        cause = '多商家能力不足'
    zone_rows[z] = dict(ratio=round(r, 4), tier=tier(r), supply=SUP[z], demand=DEM[z],
                        pri=pri, cause=cause, elig=elig,
                        top_cat=W.zone_top_cat(z))

# 11-09 全量上线后情景（管线商家全部上线）
SUP2 = W.supply_by_zone('2025-11-09')
zone_rows2 = {z: (round(SUP2[z] / DEM[z], 4) if SUP2[z] else 0.0) for z in W.ZONE_ORDER}

# ============ 附件01 双11首周分网格需求预测 ============
wb = Workbook(); ws = wb.active; ws.title = '网格×日需求'
rows = []
for z in W.ZONE_ORDER:
    for d in W.PROMO_DAYS:
        rows.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]], d.isoformat(),
                     W.zone_demand(z, d)])
W.style_sheet(ws, ['网格编码', '网格名称', '城市', '日期', '预测订单量'],
    rows, [10, 20, 9, 12, 12],
    '双11首周（2025-11-08~11-14）分网格当日达订单预测（140行=20网格×7天）',
    notes=['预测订单量=网格基线日均×大促日系数；系数：11-08:1.55/11-09:1.75/11-10:1.85/11-11:3.10/11-12:2.55/11-13:2.35/11-14:2.20。',
           '网格基线日均=预测订单量÷当日系数，可反推；网格质心坐标见附件02网格坐标表。',
           '本地速配SKU=耗材/喂养/家居/洗护快消品；各网格类目订单占比见附件02网格类目结构。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_双11首周分网格需求预测.xlsx'))

# ============ 附件02 在营商家供给覆盖数据 ============
wb = Workbook(); ws = wb.active; ws.title = '网格坐标与类目'
rows = []
for z in W.ZONE_ORDER:
    mix = W.ZONES[z][5]
    top = W.zone_top_cat(z)
    rows.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]],
                 W.ZONES[z][2], W.ZONES[z][3],
                 '、'.join(f'{k}{v*100:.0f}%' for k, v in mix.items()), top,
                 round(W.zone_base_demand(z), 1)])
W.style_sheet(ws, ['网格编码', '网格名称', '城市', '质心X(km)', '质心Y(km)', '类目订单占比', 'Top1类目', '基线日均订单'],
    rows, [10, 20, 9, 10, 10, 40, 10, 13],
    '20个配送网格坐标、类目结构与基线需求（坐标=相对城市中心km偏移）',
    notes=['质心坐标用于商家-网格距离核算；基线日均订单=非大促日口径。',
           'Top1类目=类目订单占比最高的类目组，供给匹配以此为准（GAP-02）。'],
    freeze=4)
ws2 = wb.create_sheet('在营商家供给')
rows2 = []
for m in ACTIVE:
    mm = W.M[m]
    ez = W.eligible_zones_of(m, ASOF)
    rows2.append([m, mm['name'], W.CITIES[mm['city']], mm['home'],
                  mm['radius'], mm['cap'], mm['tier'], mm['onboard'], mm['score'],
                  '、'.join(mm['cats']), '、'.join(ez)])
W.style_sheet(ws2,
    ['商家编号', '商家名称', '城市', '所在网格', '签约配送半径(km)', '日履约能力(单/日)',
     '层级', '上线日期', '履约评分', '在售类目组', '当前可履约网格'],
    rows2, [9, 30, 9, 11, 15, 16, 8, 12, 10, 30, 40],
    f'在营本地合作商家供给数据（基准日{ASOF}，共{len(ACTIVE)}家）',
    notes=['在营判定=上线日期≤2025-11-05；当前可履约网格=同城+半径覆盖+Top1类目匹配口径。',
           '日履约能力为系统标称上限；商家网格供给按等分口径分摊（GAP-02）。'],
    freeze=4)
ws3 = wb.create_sheet('招商管线')
pipe = [m for m in W.MERCHANT_ORDER if W.M[m]['onboard'] > ASOF]
rows3 = []
for m in pipe:
    mm = W.M[m]
    rows3.append([m, mm['name'], W.CITIES[mm['city']], mm['onboard'],
                  mm['cap'], mm['tier'], '、'.join(mm['cats']),
                  '、'.join(W.eligible_zones_of(m))])
W.style_sheet(ws3, ['商家编号', '商家名称', '城市', '预计上线日期', '日履约能力(单/日)',
                    '层级', '在售类目组', '可履约网格'],
    rows3, [9, 30, 9, 13, 16, 8, 26, 40],
    '已签约待上线商家管线（双11窗口内上线，供缺口缓解情景参考）',
    notes=['管线商家已签约、完成系统对接，按预计上线日期进入在营口径。',
           '缺口缓解情景=截至2025-11-09全部管线商家上线后的供给重估。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件02_在营商家供给覆盖数据.xlsx'))

# ============ 附件03 供给缺口评估规则 ============
wb = Workbook(); ws = wb.active; ws.title = '评估规则'
W.style_sheet(ws, ['规则编号', '指标/规则', '计算口径', '阈值与动作'], [
    ['GAP-01', '网格日均需求', '双11首周7天预测订单合计÷7', '需求口径=首周日均，非峰值日'],
    ['GAP-02', '网格可分配供给', 'Σ在营商家日履约能力÷该商家可履约网格数；可履约=同城+半径+Top1类目匹配', '等分口径：商家能力在其可履约网格间均分'],
    ['GAP-03', '供需比', '网格可分配供给÷网格日均需求', '核心指标，保留2位小数'],
    ['GAP-04', '缺口分级', '按供需比分级', '≥1.2充足；[0.9,1.2)紧张；[0.7,0.9)缺口；<0.7严重缺口；供给=0视为严重缺口'],
    ['GAP-05', '缺口优先级分', '日均需求×max(0,1.2-供需比)；供需比≥1.2记0', '越大越优先招募/调运力'],
    ['GAP-06', '城市供需比', 'Σ辖区网格可分配供给÷Σ辖区网格日均需求', '城市级汇总口径'],
    ['GAP-07', '缺口归因', '无覆盖=合格商家数0；单商家独撑=合格商家数1且供需比<1；多商家能力不足=合格商家数≥2且供需比<0.9', '归因决定处置路径'],
    ['GAP-08', '处置映射', '严重缺口→定向招募+扩半径评估；缺口→调运力/备选激活；紧张→监控+预案；充足→常规', '招募画像见GAP-10'],
    ['GAP-09', '数据口径', '百分比标注分母；基准日在营判定以附件02商家表为准', '管线商家不计入基准日供给'],
    ['GAP-10', '招募建议参数', '新商家日履约能力建议≥目标网格日均需求×1.3；半径建议覆盖网格质心±3km；类目须含网格Top1类目', '冗余系数1.3保证缓冲'],
], [10, 24, 58, 56],
    '朵芽同城速配 · 区域供给缺口评估规则（GAP-01~GAP-10，基准日2025-11-05）',
    notes=['供需比<1表示供给不足以覆盖日均需求；双11峰值日（11-11）需求为日均约2.8倍，缺口网格须按峰值复核。',
           '等分口径为保守估计：商家实际按订单热度分配能力，真实供给可能略高，但缺口网格结论方向不变。',
           '管线商家（附件02第三表）不计入基准日供给，仅用于缓解情景参考。'])
wb.save(os.path.join(ATT, '附件03_供给缺口评估规则.xlsx'))

# ============ 附件04 城市与站点背景 ============
wb = Workbook(); ws = wb.active; ws.title = '城市背景'
city_info = {
    'LAX': ('洛杉矶', '2025-10-15', 4, 0.86, '首批试点城，海滩区与内城需求分化大'),
    'NYC': ('纽约', '2025-10-15', 4, 1.08, '旗舰城，前置仓密度最高，跨河配送时效敏感'),
    'HOU': ('休斯顿', '2025-10-22', 4, 1.09, '能源城，南区家居寝具占比高、商家类目覆盖弱'),
    'PHX': ('凤凰城', '2025-11-01', 4, 1.09, '新开城，商家多为新店爬坡期'),
    'DAL': ('达拉斯', '2025-10-15', 4, 0.98, '首批试点城，北郊普莱诺需求强劲'),
}
rows = []
for c in ['LAX', 'NYC', 'HOU', 'PHX', 'DAL']:
    nm, od, nz, _, note = city_info[c]
    rows.append([nm, c, od, nz, note])
W.style_sheet(ws, ['城市', '城市编码', '开服日期', '网格数', '运营备注'],
    rows, [10, 10, 12, 8, 50],
    '朵芽同城速配 · 五城背景（2025-11-05基准）',
    notes=['开服日期=该城市本地速配正式上线日；网格数=配送网格划分数（每城4个）。',
           '运营备注为区域团队提供的定性背景，供缺口归因参考。'],
    freeze=4)
ws2 = wb.create_sheet('计划参数')
W.style_sheet(ws2, ['项目', '内容'], [
    ['计划名称', '朵芽同城速配 Local Express'],
    ['服务承诺', '当日达：14:00截单，22:00前送达；耗材/喂养/家居/洗护快消品'],
    ['履约时段', '每日10:00-22:00当地时间（应在线720min/日）'],
    ['分析基准日', '2025-11-05（双11启动前3天，在营商家32家）'],
    ['需求窗口', '双11首周2025-11-08~11-14预测'],
    ['商家总量', '在营32家+管线8家=40家（5城×8家）'],
    ['在营判定', '上线日期≤2025-11-05为在营；管线商家不计入基准供给'],
], [16, 90], '计划与口径说明', freeze=4)
wb.save(os.path.join(ATT, '附件04_城市与站点背景.xlsx'))

# ============ deliverable ============
wb = Workbook()
# Sheet1 缺口总览
ws = wb.active; ws.title = '缺口总览'
rows = []
for t in ['严重缺口', '缺口', '紧张', '充足']:
    zs = [z for z in W.ZONE_ORDER if zone_rows[z]['tier'] == t]
    rows.append([t, len(zs), '、'.join(zs)])
W.style_sheet(ws, ['缺口等级', '网格数', '网格清单'],
    rows, [10, 8, 90],
    '双11区域供给缺口总览（基准日2025-11-05，20网格）',
    notes=[f"供需比=可分配供给÷日均需求（GAP-03）；全网格日均需求合计{tot_dem:,.0f}单、可分配供给合计{tot_sup:,.0f}单/日，系统总量基本均衡但分布失衡。",
           '严重缺口6个：LAX-Z2/LAX-Z4/HOU-Z4/PHX-Z2/DAL-Z3/DAL-Z4；缺口3个：LAX-Z3/NYC-Z2/PHX-Z3；紧张3个：NYC-Z3/HOU-Z2/DAL-Z2；充足8个。',
           '供需比≥1.2为充足；HOU-Z4供给=0（无合格商家，Top1类目=家居寝具无商家覆盖）按GAP-04视为严重缺口。'],
    freeze=4, warn_col=1, warn_rows={1, 2})
# Sheet2 网格供需明细
ws2 = wb.create_sheet('网格供需明细')
rows = []
for z in sorted(W.ZONE_ORDER, key=lambda x: zone_rows[x]['pri'], reverse=True):
    zr = zone_rows[z]
    rows.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]], zr['top_cat'],
                 round(zr['demand'], 1), round(zr['supply'], 1),
                 f"{zr['ratio']:.2f}", zr['tier'], round(zr['pri'], 1), zr['cause'],
                 '、'.join(zr['elig']) if zr['elig'] else '无'])
W.style_sheet(ws2,
    ['网格编码', '网格名称', '城市', 'Top1类目', '日均需求(单)', '可分配供给(单/日)',
     '供需比', '缺口等级', '优先级分', '归因', '合格商家'],
    rows, [10, 20, 9, 10, 13, 15, 8, 10, 10, 14, 30],
    '20网格供需缺口明细（按优先级分降序）',
    notes=['日均需求=双11首周7天预测合计÷7（GAP-01）；可分配供给=Σ在营商家能力÷可履约网格数（GAP-02等分口径）。',
           '优先级分=日均需求×max(0,1.2-供需比)（GAP-05），0分=充足无需动作。',
           '归因口径见GAP-07；合格商家=在营+同城+半径+Top1类目匹配。'],
    freeze=4, warn_col=8, warn_rows={i for i, r in enumerate(rows, 1) if r[7] in ('严重缺口', '缺口')})
# Sheet3 城市汇总
ws3 = wb.create_sheet('城市汇总')
rows = []
city = defaultdict(lambda: [0.0, 0.0])
for z in W.ZONE_ORDER:
    c = W.ZONES[z][0]; city[c][0] += zone_rows[z]['supply']; city[c][1] += zone_rows[z]['demand']
for c in ['LAX', 'NYC', 'HOU', 'PHX', 'DAL']:
    s, d = city[c]
    r = s / d
    t = '供给偏紧' if r < 1.0 else ('基本均衡' if r < 1.15 else '供给充足')
    rows.append([W.CITIES[c], round(s, 0), round(d, 1), f"{r:.2f}", t])
W.style_sheet(ws3, ['城市', '可分配供给合计(单/日)', '日均需求合计(单)', '城市供需比', '判定'],
    rows, [10, 20, 18, 11, 12],
    '分城市供需汇总（GAP-06口径）',
    notes=['城市供需比=Σ辖区网格可分配供给÷Σ辖区网格日均需求；LAX 0.86为五城最低，DAL 0.98次之。',
           'NYC/HOU/PHX供需比1.08~1.09表面均衡，但NYC-Z2、PHX-Z2/Z3存在结构性缺口——城市均值掩盖网格失衡。'],
    freeze=4, warn_col=4, warn_rows={1, 5})
# Sheet4 缺口归因与招募建议
ws4 = wb.create_sheet('缺口归因与招募建议')
rows = []
GAP_ZONES = [z for z in W.ZONE_ORDER if zone_rows[z]['tier'] in ('严重缺口', '缺口')]
for z in sorted(GAP_ZONES, key=lambda x: -zone_rows[x]['pri']):
    zr = zone_rows[z]
    need_cap = round(zr['demand'] * 1.3, 0)
    rows.append([z, W.ZONES[z][1], W.CITIES[W.ZONES[z][0]], zr['tier'],
                 f"{zr['ratio']:.2f}", zr['cause'], zr['top_cat'],
                 need_cap, f"建议招募日能力≥{need_cap:.0f}单、覆盖质心±3km、含{zr['top_cat']}类目的商家",
                 '缓解' if zone_rows2[z] >= 0.9 else '仍缺口'])
W.style_sheet(ws4,
    ['网格编码', '网格名称', '城市', '缺口等级', '供需比', '归因', 'Top1类目',
     '建议日能力(单)', '招募画像', '11-09上线后情景'],
    rows, [10, 18, 9, 10, 8, 14, 10, 13, 56, 14],
    '缺口网格归因与定向招募建议（9个缺口/严重缺口网格）',
    notes=['建议日能力=网格日均需求×1.3冗余系数（GAP-10）；11-09情景=管线8家全部上线后供需比是否回到≥0.9。',
           'LAX-Z3/PHX-Z2/PHX-Z3预计被管线商家(LA-08/PH-07/PH-06)缓解；LAX-Z2缓解后仍<0.9需继续招募；LAX-Z4/HOU-Z4/NYC-Z2/DAL-Z3/DAL-Z4无管线覆盖须定向招募。'],
    freeze=4, warn_col=4, warn_rows={i for i, r in enumerate(rows, 1) if r[3] == '严重缺口'})
# Sheet5 口径说明
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['项目', '说明'], [
    ['报告名称', '双11区域供给缺口分析报告（基准日2025-11-05）'],
    ['数据来源', '附件01需求预测140行、附件02网格坐标/在营商家32家/管线8家、附件03规则GAP-01~10、附件04城市背景'],
    ['需求口径', '网格日均需求=双11首周7天预测合计÷7（GAP-01）'],
    ['供给口径', '可分配供给=Σ在营商家日能力÷可履约网格数，等分口径（GAP-02）；可履约=同城+半径+Top1类目'],
    ['供需比', '供给÷需求，2位小数；分级阈值1.2/0.9/0.7（GAP-04）'],
    ['优先级分', '日均需求×max(0,1.2-供需比)（GAP-05）'],
    ['结果', '严重缺口6/缺口3/紧张3/充足8；缺口优先级Top3=LAX-Z2(299)/HOU-Z4(295)/DAL-Z3(198)'],
], [16, 100], '口径与数据说明', freeze=4)
wb.save(os.path.join(DEL, '双11区域供给缺口分析报告.xlsx'))

# ============ derived.json ============
derived = dict(asof=ASOF, zones=zone_rows, zones_after=zone_rows2,
               city={c: dict(supply=round(city[c][0], 1), demand=round(city[c][1], 1),
                             ratio=round(city[c][0] / city[c][1], 4)) for c in city},
               totals=dict(demand=round(tot_dem, 1), supply=round(tot_sup, 1),
                           tiers={t: sum(1 for z in W.ZONE_ORDER if zone_rows[z]['tier'] == t)
                                  for t in ['严重缺口', '缺口', '紧张', '充足']}),
               active=len(ACTIVE), pipeline=len(pipe))
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
          ensure_ascii=False, indent=1, default=str)
print('tiers:', derived['totals']['tiers'])
print('city:', derived['city'])
for z in sorted(GAP_ZONES, key=lambda x: -zone_rows[x]['pri']):
    print(z, zone_rows[z]['tier'], zone_rows[z]['ratio'], 'pri', zone_rows[z]['pri'],
          'after', zone_rows2[z])
