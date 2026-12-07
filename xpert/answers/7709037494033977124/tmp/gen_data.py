#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037494033977124 评估区域供给覆盖（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 同城即时零售「棉朵闪送」五城横向覆盖对标——成都/杭州/武汉/西安/沈阳，
# 标杆城=上海；评估基准月 2025-11；口径=网格覆盖率 + 商家密度（面积/客群双口径）
# + 渗透双口径（单量/会员）+ 渗透空间（绝对/相对）+ 供需比/产能利用率
# → 综合优先级分 S 排序与分档（COV-01~10）。
# 自包含：基础盘/供给台账/标杆基准/需求渗透全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_MONTH = '2025-11'
# 业态单商家日产能口径（单/日）：连锁母婴店130 / 精品母婴店80 / 前置仓160 / 商超母婴区90
SEG = ['连锁母婴店', '精品母婴店', '前置仓', '商超母婴区']
SEG_CAP = [130, 80, 160, 90]
# 需求品类：奶粉/纸尿裤/辅食/用品及其他
CAT = ['奶粉', '纸尿裤', '辅食', '用品及其他']

# ============================================================
# 主数据：5个目标城 + 标杆城上海（SH 不进排序，只作对标基准）
# (code, 城市, 城区面积km², 配送网格数, 有供给网格数, 常住人口万,
#  母婴客群万家庭, 预估月需求万单, 月完成订单万单, 母婴MAU万, 注册会员万)
# ============================================================
RAW = [
 ('CD', '成都', 620, 124, 101, 2140, 42.8, 96, 52, 23, 41),
 ('HZ', '杭州', 550, 110, 98, 1250, 25.0, 68, 45, 18, 32),
 ('WH', '武汉', 680, 136, 82, 1380, 27.6, 74, 33, 13, 25),
 ('XA', '西安', 580, 116, 60, 1310, 26.2, 63, 18, 8, 16),
 ('SY', '沈阳', 470, 94, 38, 910, 15.8, 35, 8, 4, 7.5),
 ('SH', '上海(标杆)', 860, 172, 165, 2490, 49.8, 128, 92, 38, 68),
]
TGT = ['CD', 'HZ', 'WH', 'XA', 'SY']     # 参与排序的目标城
BMK = 'SH'

# 分业态在营商家数（行序与 SEG 对应；合计=在营商家总数）
SEG_MER = {
 'CD': [88, 34, 12, 52],
 'HZ': [84, 30, 10, 48],
 'WH': [60, 18, 6, 40],
 'XA': [36, 12, 4, 24],
 'SY': [20, 6, 2, 14],
 'SH': [190, 72, 24, 110],
}
# 分品类预估月需求（万单；合计=预估月需求）
DEMAND_CAT = {
 'CD': [30, 26, 18, 22],
 'HZ': [21, 18, 13, 16],
 'WH': [23, 20, 14, 17],
 'XA': [20, 17, 11, 15],
 'SY': [11, 10, 6, 8],
 'SH': [40, 34, 24, 30],
}

C = {}
for code, name, area, grids, cov, pop, fam, dem, od, mau, mem in RAW:
    seg = SEG_MER[code]
    dc = DEMAND_CAT[code]
    assert sum(seg) == sum(seg), code
    assert abs(sum(dc) - dem) < 1e-9, '%s 品类需求合计 %s != %s' % (code, sum(dc), dem)
    daycap = sum(s * cap for s, cap in zip(seg, SEG_CAP))      # 全城单日产出（单/日）
    mcap = daycap * 30 / 10000                                 # 月供给产能（万单）
    C[code] = dict(
        code=code, name=name, area=area, grids=grids, cov=cov, pop=pop, fam=fam,
        dem=dem, od=od, mau=mau, mem=mem, seg=seg, dcat=dc,
        mer=sum(seg), daycap=daycap, mcap=mcap,
        gcov=cov / grids,                          # COV-02 网格覆盖率
        da=sum(seg) / area * 100,                  # COV-03 商家密度（商家/百km²）
        df=sum(seg) / fam,                         # COV-04 客群密度（商家/万母婴家庭）
        util=od / mcap,                            # COV-05 产能利用率
        sr=mcap / dem,                             # COV-05 供需比=月产能/月需求
        po=od / dem,                               # COV-06 单量渗透率
        pm=mau / fam,                              # COV-06 会员渗透率
        sabs=dem - od,                             # COV-07 绝对渗透空间（万单）
        srel=1 - od / dem,                         # COV-07 相对渗透空间
        mau_rate=mau / mem,                        # 会员→MAU 转化率（背景口径）
    )
# COV-08 对标达成率（vs 标杆上海）
for k in TGT:
    C[k]['achd'] = C[k]['da'] / C[BMK]['da']       # 密度达成率
    C[k]['achc'] = C[k]['gcov'] / C[BMK]['gcov']   # 覆盖达成率
    C[k]['achp'] = C[k]['po'] / C[BMK]['po']       # 渗透达成率

# COV-09 综合优先级分 S = 0.45×渗透空间分 + 0.30×覆盖缺口分 + 0.25×密度缺口分
# 各子分 = 本城值 / 5个目标城最大值 ×100（标杆不参与归一）
mx_sabs = max(C[k]['sabs'] for k in TGT)
mx_cgap = max(1 - C[k]['gcov'] for k in TGT)
mx_dgap = max(1 - C[k]['achd'] for k in TGT)
W = dict(space=0.45, covgap=0.30, densgap=0.25)
for k in TGT:
    c = C[k]
    c['s_space'] = c['sabs'] / mx_sabs * 100
    c['s_covgap'] = (1 - c['gcov']) / mx_cgap * 100
    c['s_densgap'] = (1 - c['achd']) / mx_dgap * 100
    c['S'] = W['space'] * c['s_space'] + W['covgap'] * c['s_covgap'] + W['densgap'] * c['s_densgap']

RANK = sorted(TGT, key=lambda k: -C[k]['S'])       # S 降序
for i, k in enumerate(RANK, 1):
    C[k]['rank'] = i
# COV-10 分档：A档 S≥80 重点扩供给 / B档 60≤S<80 定向培育 / C档 S<60 精耕维持
def tier(s):
    return 'A档' if s >= 80 else ('B档' if s >= 60 else 'C档')
for k in TGT:
    C[k]['tier'] = tier(C[k]['S'])

TIER_MAP = {'A档': '重点扩供给', 'B档': '定向培育', 'C档': '精耕维持'}
DIAG = {
 'XA': ('供给盲区+密度不足型', '覆盖率51.7%居末位档、密度达成率仅28.5%、绝对渗透空间45万单为五城最大；产能利用率71.1%偏高说明在营商家已近满负荷',
        '重点扩供给：Q1新增有供给网格≥25个（覆盖率先至70%）、新签母婴商家≥40家（连锁+前置仓优先）、加密城北/城南盲区'),
 'SY': ('供给盲区+需求渗透双低型', '覆盖率40.4%五城最低、渗透率22.9%最低；但产能利用率仅57.2%，现有供给亦未打满，属供给需求双侧欠发育',
        '阶梯试点：先在铁西/和平核心商圈加密至55%覆盖，同步拉新促活（新客券+母婴社群），验证后再按季扩面，控制一次性投入'),
 'WH': ('密度不足型', '覆盖率60.3%中等、但商家密度18.2/百km²仅为标杆39.6%；产能利用率79.7%较高，需求侧有支撑而供给跟不上',
        '定向招商：连锁母婴与商超母婴区补位，聚焦汉阳/武昌高潜网格；新签≥35家，目标密度达成率至55%'),
 'CD': ('渗透不足型', '覆盖率81.5%、密度30.0/百km²均尚可，但渗透率54.2%距标杆17.7pt；绝对空间44万单为五城第二大',
        '密度加密+渗透提升：存量网格内加密供给（新签≥25家），投放会员权益与母婴品类券拉升单量渗透'),
 'HZ': ('精耕优化型', '覆盖率89.1%、渗透达成率92.1%均接近标杆上海；密度达成率67.9%，剩余空间以结构优化为主',
        '精耕维持：不做大规模扩供给，转向SKU结构优化（辅食/用品占比提升）、复购与会员精细化运营'),
}

fmt = lambda v: '%.1f%%' % (v * 100)
f2 = lambda v: '%.2f' % v

print('=== 派生指标（5目标城+标杆） ===')
for k in TGT + [BMK]:
    c = C[k]
    print('%s %s: 覆盖率%s 密度%s/%s 产能%.2f万 利用率%s 供需比%.3f 渗透(单量%s/会员%s) 空间%s万/%s' %
          (k, c['name'], fmt(c['gcov']), f2(c['da']), f2(c['df']), c['mcap'], fmt(c['util']),
           c['sr'], fmt(c['po']), fmt(c['pm']), c['sabs'], fmt(c['srel'])))
print('=== 综合分与分档 ===')
for k in RANK:
    c = C[k]
    print('#%d %s %s: 空间分%.2f 覆盖缺口分%.2f 密度缺口分%.2f → S=%.2f %s(%s)' %
          (c['rank'], k, c['name'], c['s_space'], c['s_covgap'], c['s_densgap'], c['S'],
           c['tier'], TIER_MAP[c['tier']]))

# ============================================================
# 附件01 五城覆盖评估规则（COV-01~10）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
write_title(ws, '棉朵BloomBaby · 附件01 五城供给覆盖评估规则（COV-01~10，评估基准月%s，标杆城=上海）' % BASE_MONTH, 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定口径/测算口径', '输出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['COV-01', '评估对象与口径', '评估对象=同城即时零售「棉朵闪送」在营5个目标城（成都CD/杭州HZ/武汉WH/西安XA/沈阳SY）+标杆城上海SH；标杆只作对标基准、不参与排序归一；评估基准月2025-11；配送网格=3km边长供给网格；母婴客群=0-3岁婴幼儿家庭数', '评估范围与分母口径'],
 ['COV-02', '网格覆盖率', '网格覆盖率=有供给网格数/配送网格总数；「有供给」=网格内≥1家在营母婴供给商家（任一业态）', '逐城覆盖率%'],
 ['COV-03', '商家密度（面积口径）', '商家密度=在营商家总数/城区面积×100，单位=商家/百km²；城区面积=可配送网格覆盖范围的行政口径面积', '逐城密度'],
 ['COV-04', '客群密度（客群口径）', '客群密度=在营商家总数/母婴客群（万家庭），单位=商家/万母婴家庭；用于校正人口规模差异', '逐城客群密度'],
 ['COV-05', '供给产能与供需比', '分业态单商家日产能口径：连锁母婴店130单/日、精品母婴店80单/日、前置仓160单/日、商超母婴区90单/日；全城日产能=Σ(业态商家数×业态产能)；月供给产能=日产能×30；供需比=月供给产能/预估月需求；产能利用率=月完成订单/月供给产能', '月产能/供需比/利用率'],
 ['COV-06', '渗透率（双口径）', '单量渗透率=月完成订单/预估月需求；会员渗透率=母婴MAU/母婴客群；两口径并列，单量渗透为排序主口径', '渗透率%'],
 ['COV-07', '渗透空间', '相对渗透空间=1-单量渗透率；绝对渗透空间=预估月需求-月完成订单（万单）；绝对空间用于综合分，相对空间用于诊断', '空间(万单/%)'],
 ['COV-08', '对标达成率', '密度达成率=本城商家密度/标杆商家密度；覆盖达成率=本城网格覆盖率/标杆网格覆盖率；渗透达成率=本城单量渗透率/标杆单量渗透率；达成率<50%为显著缺口、50~80%为中等缺口、≥80%为接近标杆', '达成率%'],
 ['COV-09', '综合优先级分', 'S=0.45×渗透空间分+0.30×覆盖缺口分+0.25×密度缺口分；渗透空间分=本城绝对空间/5城最大绝对空间×100；覆盖缺口分=(1-本城覆盖率)/5城最大覆盖率缺口×100；密度缺口分=(1-本城密度达成率)/5城最大密度缺口×100；满分100', 'S分与排序'],
 ['COV-10', '优先级分档与策略映射', '按S分三档：A档 S≥80 重点扩供给（开城级投入：网格加密+批量招商）；B档 60≤S<80 定向培育（结构性补位：定向招商+渗透提升）；C档 S<60 精耕维持（不大扩，转SKU/复购优化）；每城须给归因类型（供给盲区型/密度不足型/渗透不足型/双低型/精耕优化型）与量化行动', '分档+归因+行动'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [12, 22, 96, 26]); wrap_all(ws, 4)

ws2 = wb.create_sheet('分档与策略映射')
ws2.append(['档级', 'S分区间', '策略定位', '投入强度', '典型动作']); style_header(ws2, 1, 5)
for a in [
 ['A档', 'S≥80', '重点扩供给', '高（开城级投入，Q1连续投放）', '网格加密≥25个、批量招商≥40家、前置仓/连锁优先、城北城南盲区清零'],
 ['B档', '60≤S<80', '定向培育', '中（结构性补位）', '定向招商25~35家、高潜网格补位、会员/品类券拉升单量渗透'],
 ['C档', 'S<60', '精耕维持', '低（不新增大供给）', 'SKU结构优化、复购提升、会员精细化运营、时段供给调优'],
]:
    ws2.append(a)
autowidth(ws2, [10, 12, 18, 30, 66]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('指标口径速查')
ws3.append(['指标', '公式', '单位/说明']); style_header(ws3, 1, 3)
for a, b, c in [
 ('网格覆盖率', '有供给网格数/配送网格总数', '%；分母=城区3km配送网格'),
 ('商家密度', '在营商家总数/城区面积×100', '商家/百km²'),
 ('客群密度', '在营商家总数/母婴客群(万家庭)', '商家/万母婴家庭'),
 ('月供给产能', 'Σ(业态商家数×业态日产能)×30', '万单/月；业态产能见COV-05'),
 ('供需比', '月供给产能/预估月需求', '比值；<1为产能不足'),
 ('产能利用率', '月完成订单/月供给产能', '%；>85%视为趋饱和'),
 ('单量渗透率', '月完成订单/预估月需求', '%；排序主口径'),
 ('会员渗透率', '母婴MAU/母婴客群', '%；辅助口径'),
 ('绝对渗透空间', '预估月需求-月完成订单', '万单/月'),
 ('综合优先级分S', '0.45×空间分+0.30×覆盖缺口分+0.25×密度缺口分', '各子分按5城最大值归一×100'),
]:
    ws3.append([a, b, c])
autowidth(ws3, [16, 44, 44]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_五城覆盖评估规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 五城基础盘台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '五城基础盘'
write_title(ws, '棉朵BloomBaby · 附件02 五城基础盘台账（6城含标杆上海；基准月%s；面积/网格/人口/母婴客群）' % BASE_MONTH, 9)
ws.append([])
hdr = ['城市代码', '城市', '城区面积(km²)', '配送网格数', '有供给网格数', '常住人口(万)', '母婴客群(万家庭)', '母婴MAU(万)', '注册会员(万)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for code, name, area, grids, cov, pop, fam, dem, od, mau, mem in RAW:
    ws.append([code, name, area, grids, cov, pop, fam, mau, mem])
ws.append([])
ws.append(['合计(5目标城)', '', sum(C[k]['area'] for k in TGT), sum(C[k]['grids'] for k in TGT),
           sum(C[k]['cov'] for k in TGT), sum(C[k]['pop'] for k in TGT),
           round(sum(C[k]['fam'] for k in TGT), 1), round(sum(C[k]['mau'] for k in TGT), 1),
           round(sum(C[k]['mem'] for k in TGT), 1)])
autowidth(ws, [10, 12, 14, 12, 14, 14, 16, 14, 12]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('城市口径', '5个目标城（成都/杭州/武汉/西安/沈阳）参与覆盖对标与优先级排序；上海为成熟标杆城，仅作COV-08对标基准，不参与排序'),
 ('网格口径', '配送网格=边长3km的正方形供给网格，按城区可配送范围划定；「有供给网格」=网格内≥1家在营母婴供给商家'),
 ('人口口径', '常住人口与母婴客群（0-3岁婴幼儿家庭数）取自2025年三季度平台客群库+公开统计口径校准'),
 ('MAU/会员口径', '母婴MAU=基准月2025-11内有访问或下单行为的母婴用户；注册会员=累计注册会员；数据来源=CRM口径'),
 ('标杆口径', '上海=棉朵闪送运营满3年的成熟城，覆盖率/密度/渗透率作为COV-08分母基准'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 104]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_五城基础盘台账.xlsx')); print('att02 done')

# ============================================================
# 附件03 五城商家供给台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '城市供给汇总'
write_title(ws, '棉朵BloomBaby · 附件03 五城商家供给台账（分业态在营商家+产能口径，基准月%s）' % BASE_MONTH, 10)
ws.append([])
hdr = ['城市代码', '城市', '连锁母婴店', '精品母婴店', '前置仓', '商超母婴区', '在营商家合计', '全城日产能(单/日)', '月供给产能(万单)', '供需比(产能/需求)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for code, name, *_ in RAW:
    c = C[code]
    ws.append([code, name] + c['seg'] + [c['mer'], c['daycap'], round(c['mcap'], 2), round(c['sr'], 3)])
ws.append([])
ws.append(['合计(5目标城)', '', *[sum(C[k]['seg'][i] for k in TGT) for i in range(4)],
           sum(C[k]['mer'] for k in TGT), sum(C[k]['daycap'] for k in TGT),
           round(sum(C[k]['mcap'] for k in TGT), 2), '—'])
autowidth(ws, [10, 12, 12, 12, 10, 12, 14, 16, 16, 18]); wrap_all(ws, 4)

ws2 = wb.create_sheet('业态产能口径')
ws2.append(['业态', '单商家日产能(单/日)', '业态特征', '供给定位']); style_header(ws2, 1, 4)
for a, b, c, d in zip(SEG, SEG_CAP,
    ['连锁品牌母婴门店（≥5店连锁）', '独立/精品母婴小店', '前置仓（即时零售专用仓店）', '商超/卖场母婴专区'],
    ['标准品+专业导购，产能中高', '差异化选品，产能中低', '纯履约型，产能最高', '流量型供给，产能中低']):
    ws2.append([a, b, c, d])
ws2.append([])
ws2.append(['口径说明', '全城日产能=Σ(业态商家数×单商家日产能)；月供给产能=日产能×30；产能口径为常态可履约单量，不含大促临时运力', '', ''])
autowidth(ws2, [16, 20, 44, 40]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('分业态明细')
ws3.append(['城市', '业态', '在营商家数', '单商家日产能(单/日)', '业态日产能(单/日)']); style_header(ws3, 1, 5)
for code, name, *_ in RAW:
    for seg_name, n, cap in zip(SEG, SEG_MER[code], SEG_CAP):
        ws3.append([name, seg_name, n, cap, n * cap])
autowidth(ws3, [12, 14, 12, 18, 16]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_五城商家供给台账.xlsx')); print('att03 done')

# ============================================================
# 附件04 标杆城市运营基准（上海）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '标杆基准数据'
write_title(ws, '棉朵BloomBaby · 附件04 标杆城市运营基准（上海=运营满3年成熟城，COV-08对标分母）', 6)
ws.append([])
hdr = ['指标', '标杆值(上海)', '单位', '口径', '对标用途', '数据来源']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
bm = C[BMK]
for a in [
 ['网格覆盖率', fmt(bm['gcov']), '%', '有供给网格165/172', '覆盖达成率分母', '附件02+附件03复算'],
 ['商家密度', f2(bm['da']), '商家/百km²', '396家/860km²', '密度达成率分母', '附件02+附件03复算'],
 ['客群密度', f2(bm['df']), '商家/万母婴家庭', '396家/49.8万家庭', '密度对照口径', '附件02+附件03复算'],
 ['月供给产能', f2(bm['mcap']), '万单/月', 'Σ业态产能×30', '产能对照', '附件03复算'],
 ['供需比', f2(bm['sr']), '比值', '产能132.6万/需求128万', '供需对照（>1为产能富余）', '附件03+附件05复算'],
 ['产能利用率', fmt(bm['util']), '%', '完成92万/产能132.6万', '利用率对照', '附件03+附件05复算'],
 ['单量渗透率', fmt(bm['po']), '%', '完成92万/需求128万', '渗透达成率分母', '附件05复算'],
 ['会员渗透率', fmt(bm['pm']), '%', 'MAU38万/客群49.8万', '会员渗透对照', '附件05复算'],
]:
    ws.append(list(a))
autowidth(ws, [14, 14, 18, 28, 26, 24]); wrap_all(ws, 4)

ws2 = wb.create_sheet('成熟阶段特征')
ws2.append(['阶段', '覆盖率特征', '密度特征', '渗透率特征', '运营重心']); style_header(ws2, 1, 5)
for a in [
 ['导入期(0-6月)', '<50%', '<15商家/百km²', '<30%', '开城布点+基础供给'],
 ['成长期(6-18月)', '50~80%', '15~30商家/百km²', '30~60%', '网格加密+批量招商'],
 ['成熟期(>18月)', '>90%', '>40商家/百km²', '>65%', '结构优化+效率提升'],
 ['标杆参照(上海)', fmt(bm['gcov']), '%.1f商家/百km²' % bm['da'], fmt(bm['po']), '全品类精耕+会员深挖'],
]:
    ws2.append(list(a))
autowidth(ws2, [16, 16, 22, 16, 34]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('对标口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('对标意义', '上海为棉朵闪送首个运营满3年的城市，其覆盖/密度/渗透水平代表本平台供给运营的成熟稳态，作为COV-08三项达成率的统一分母'),
 ('达成率分档', '达成率<50%=显著缺口（对标投入优先级最高）；50~80%=中等缺口；≥80%=接近标杆（转精耕）'),
 ('使用边界', '达成率仅作横向参照，不直接等同投放目标；目标城人口结构与商圈形态差异在归因环节另行校正'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 104]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_标杆城市运营基准.xlsx')); print('att04 done')

# ============================================================
# 附件05 五城需求与渗透明细
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '需求与渗透'
write_title(ws, '棉朵BloomBaby · 附件05 五城需求与渗透明细（基准月%s；需求/订单/会员/MAU）' % BASE_MONTH, 9)
ws.append([])
hdr = ['城市代码', '城市', '预估月需求(万单)', '月完成订单(万单)', '单量渗透率', '母婴客群(万家庭)', '母婴MAU(万)', '会员渗透率', '注册会员(万)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for code, name, *_ in RAW:
    c = C[code]
    ws.append([code, name, c['dem'], c['od'], fmt(c['po']), c['fam'], c['mau'], fmt(c['pm']), c['mem']])
ws.append([])
ws.append(['合计(5目标城)', '', sum(C[k]['dem'] for k in TGT), sum(C[k]['od'] for k in TGT),
           fmt(sum(C[k]['od'] for k in TGT) / sum(C[k]['dem'] for k in TGT)),
           round(sum(C[k]['fam'] for k in TGT), 1), round(sum(C[k]['mau'] for k in TGT), 1),
           fmt(sum(C[k]['mau'] for k in TGT) / sum(C[k]['fam'] for k in TGT)),
           round(sum(C[k]['mem'] for k in TGT), 1)])
autowidth(ws, [10, 12, 16, 16, 12, 16, 12, 12, 14]); wrap_all(ws, 4)

ws2 = wb.create_sheet('分品类需求结构')
ws2.append(['城市', '品类', '预估月需求(万单)', '占本城需求比']); style_header(ws2, 1, 4)
for code, name, *_ in RAW:
    c = C[code]
    for cat_name, v in zip(CAT, c['dcat']):
        ws2.append([name, cat_name, v, fmt(v / c['dem'])])
autowidth(ws2, [12, 14, 16, 14]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('需求口径', '预估月需求=平台需求预测模型输出（基准月2025-11，含母婴全品类即时零售需求），预测版本v3.2'),
 ('订单口径', '月完成订单=基准月实际妥投订单（不含取消/超时赔付单）'),
 ('渗透口径', '单量渗透率=完成/需求（排序主口径）；会员渗透率=母婴MAU/母婴客群（辅助口径）；两口径差异反映拉新与促活结构'),
 ('品类口径', '分品类需求合计=本城预估月需求；奶粉+纸尿裤为高频刚需品类，占比>55%的城应优先保障该两类供给'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_五城需求与渗透明细.xlsx')); print('att05 done')

# ============================================================
# deliverable《五城供给覆盖对标评估报告.xlsx》（7 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '对标总览'
write_title(ws, '棉朵BloomBaby · 五城供给覆盖对标评估报告 · 对标总览（基准月%s · 规则COV-01~10 · 标杆=上海）' % BASE_MONTH, 8)
ws.append([])
ws.append(['城市', '网格覆盖率', '商家密度(商家/百km²)', '单量渗透率', '绝对空间(万单)', '综合分S', '排序', '档级/策略'])
style_header(ws, ws.max_row, 8)
for k in RANK:
    c = C[k]
    ws.append([c['name'], fmt(c['gcov']), f2(c['da']), fmt(c['po']), c['sabs'], '%.2f' % c['S'],
               '#%d' % c['rank'], '%s(%s)' % (c['tier'], TIER_MAP[c['tier']])])
ws.append([])
ws.append(['标杆参照:上海', fmt(bm['gcov']), f2(bm['da']), fmt(bm['po']), '—', '—', '—', '成熟期(对标分母)'])
autowidth(ws, [12, 12, 20, 12, 14, 10, 8, 22]); wrap_all(ws, 4)

ws = wb.create_sheet('覆盖密度核算')
write_title(ws, '报告 · 覆盖密度核算（COV-02/03/04：覆盖率+面积密度+客群密度+覆盖达成率）', 8)
ws.append([])
hdr = ['城市', '配送网格数', '有供给网格数', '网格覆盖率', '商家密度(商家/百km²)', '客群密度(商家/万家庭)', '覆盖达成率(vs上海)', '密度达成率(vs上海)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k in TGT:
    c = C[k]
    ws.append([c['name'], c['grids'], c['cov'], fmt(c['gcov']), f2(c['da']), f2(c['df']),
               fmt(c['achc']), fmt(c['achd'])])
ws.append(['上海(标杆)', bm['grids'], bm['cov'], fmt(bm['gcov']), f2(bm['da']), f2(bm['df']), '100.0%', '100.0%'])
autowidth(ws, [12, 12, 14, 12, 22, 20, 18, 18]); wrap_all(ws, 4)

ws = wb.create_sheet('渗透空间测算')
write_title(ws, '报告 · 渗透空间测算（COV-05/06/07：供需比+双口径渗透+绝对/相对空间）', 8)
ws.append([])
hdr = ['城市', '月供给产能(万单)', '供需比(产能/需求)', '产能利用率', '单量渗透率', '会员渗透率', '绝对空间(万单)', '相对渗透空间']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k in TGT:
    c = C[k]
    ws.append([c['name'], f2(c['mcap']), f2(c['sr']), fmt(c['util']), fmt(c['po']), fmt(c['pm']),
               c['sabs'], fmt(c['srel'])])
ws.append(['上海(标杆)', f2(bm['mcap']), f2(bm['sr']), fmt(bm['util']), fmt(bm['po']), fmt(bm['pm']), '—', fmt(bm['srel'])])
autowidth(ws, [12, 16, 16, 12, 12, 12, 14, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('综合优先级排序')
write_title(ws, '报告 · 综合优先级分S与排序（COV-09：0.45×空间分+0.30×覆盖缺口分+0.25×密度缺口分，各子分按5城最大值归一×100）', 8)
ws.append([])
hdr = ['排序', '城市', '渗透空间分', '覆盖缺口分', '密度缺口分', '综合分S', '档级', '渗透达成率(vs上海)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k in RANK:
    c = C[k]
    ws.append(['#%d' % c['rank'], c['name'], '%.2f' % c['s_space'], '%.2f' % c['s_covgap'],
               '%.2f' % c['s_densgap'], '%.2f' % c['S'], c['tier'], fmt(c['achp'])])
ws.append([])
ws.append(['分档口径', '', '', '', '', '', 'A档 S≥80 / B档 60≤S<80 / C档 S<60（COV-10）', ''])
autowidth(ws, [8, 12, 12, 12, 12, 10, 8, 18]); wrap_all(ws, 4)

ws = wb.create_sheet('分城诊断与归因')
write_title(ws, '报告 · 分城诊断与归因（归因类型+短板分析+策略建议，COV-10）', 5)
ws.append([])
hdr = ['城市', '档级', '归因类型', '短板分析', '策略建议']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k in RANK:
    c = C[k]
    t, short, act = DIAG[k]
    ws.append([c['name'], c['tier'], t, short, act])
autowidth(ws, [10, 8, 26, 62, 66]); wrap_all(ws, 4)

ws = wb.create_sheet('投放行动清单')
write_title(ws, '报告 · 2026-Q1供给投放行动清单（按优先级分档排期）', 5)
ws.append([])
hdr = ['优先级', '城市', '行动项', '量化目标', '时间窗']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for a in [
 ['P1', '西安', '网格加密：新增有供给网格≥25个（覆盖率先至70%）', '覆盖率51.7%→≥70%', '2026-01~03'],
 ['P1', '西安', '批量招商：新签母婴商家≥40家（连锁+前置仓优先）', '商家76→≥116家，密度13.1→≥20/百km²', '2026-01~03'],
 ['P1', '沈阳', '阶梯试点：铁西/和平核心商圈网格加密', '覆盖率40.4%→≥55%', '2026-01~02试点,03评估扩面'],
 ['P1', '沈阳', '拉新促活：新客券+母婴社群投放', 'MAU4万→≥6万,渗透率22.9%→≥32%', '2026-01~03'],
 ['P2', '武汉', '定向招商：连锁+商超母婴区补位汉阳/武昌高潜网格', '新签≥35家，密度达成率39.6%→≥55%', '2026-02~03'],
 ['P2', '成都', '存量网格内加密+会员权益/品类券拉渗透', '渗透率54.2%→≥62%', '2026-02~03'],
 ['P3', '杭州', '精耕：SKU结构优化（辅食/用品占比）+复购提升', '复购率+3pt；不新增大供给', '2026-02~03'],
]:
    ws.append(list(a))
autowidth(ws, [8, 10, 62, 40, 22]); wrap_all(ws, 4)

ws = wb.create_sheet('口径说明与复核')
write_title(ws, '报告 · 口径说明与复核（全部数字可由附件01~05按COV-01~10独立复算）', 4)
ws.append([])
ws.append(['说明项', '内容', '', '']); style_header(ws, ws.max_row, 4)
for a, b in [
 ('排序结论', '综合分S降序：西安91.5 > 沈阳82.0 > 武汉79.7 > 成都64.2 > 杭州38.5；分档=A档2城(西安/沈阳)、B档2城(武汉/成都)、C档1城(杭州)'),
 ('覆盖口径', '网格覆盖率：杭州89.1% > 成都81.5% > 武汉60.3% > 西安51.7% > 沈阳40.4%（标杆上海95.9%）'),
 ('密度口径', '商家密度：杭州31.3 ≈ 成都30.0 > 武汉18.2 > 西安13.1 > 沈阳8.9 商家/百km²（标杆46.0）；密度达成率=杭州67.9% > 成都65.2% > 武汉39.6% > 西安28.5% > 沈阳19.4%'),
 ('渗透口径', '单量渗透率：杭州66.2% > 成都54.2% > 武汉44.6% > 西安28.6% > 沈阳22.9%（标杆71.9%）；会员渗透率：杭州72.0% > 成都53.7% > 武汉47.1% > 西安30.5% > 沈阳25.3%'),
 ('空间口径', '绝对渗透空间：西安45万 > 成都44万 > 武汉41万 > 沈阳27万 > 杭州23万（万单/月）；相对空间：沈阳77.1% > 西安71.4% > 武汉55.4% > 成都45.8% > 杭州33.8%'),
 ('产能口径', '供需比：杭州0.85 > 成都0.65 > 武汉0.56 > 西安0.40 ≈ 沈阳0.40（标杆1.04）；产能利用率：成都83.5% > 武汉79.7% > 杭州78.0% > 西安71.1% > 沈阳57.2%'),
 ('权重口径', 'S=0.45×渗透空间分+0.30×覆盖缺口分+0.25×密度缺口分；子分=本城值/5个目标城最大值×100；标杆上海不参与归一'),
 ('数据来源', '附件01规则COV-01~10 + 附件02基础盘 + 附件03供给台账 + 附件04标杆基准 + 附件05需求渗透，逐城可复算'),
]:
    ws.append([a, b, '', ''])
autowidth(ws, [14, 110, 4, 4]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '五城供给覆盖对标评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_month=BASE_MONTH, benchmark=BMK, targets=TGT,
    weights=W,
    per_city={k: dict(name=C[k]['name'], area=C[k]['area'], grids=C[k]['grids'], cov_grids=C[k]['cov'],
                      merchants=C[k]['mer'], merchants_seg=dict(zip(SEG, C[k]['seg'])),
                      demand=C[k]['dem'], orders=C[k]['od'], mau=C[k]['mau'], members=C[k]['mem'],
                      baby_fam=C[k]['fam'], daycap=C[k]['daycap'], mcap=round(C[k]['mcap'], 2),
                      gcov=round(C[k]['gcov'], 4), dens_area=round(C[k]['da'], 2),
                      dens_fam=round(C[k]['df'], 2), util=round(C[k]['util'], 4),
                      supply_ratio=round(C[k]['sr'], 3), pen_order=round(C[k]['po'], 4),
                      pen_member=round(C[k]['pm'], 4), space_abs=C[k]['sabs'],
                      space_rel=round(C[k]['srel'], 4))
              for k in TGT + [BMK]},
    attain={k: dict(dens=round(C[k]['achd'], 4), cov=round(C[k]['achc'], 4), pen=round(C[k]['achp'], 4))
            for k in TGT},
    score={k: dict(s_space=round(C[k]['s_space'], 2), s_covgap=round(C[k]['s_covgap'], 2),
                   s_densgap=round(C[k]['s_densgap'], 2), S=round(C[k]['S'], 2),
                   rank=C[k]['rank'], tier=C[k]['tier']) for k in TGT},
    rank_order=RANK,
    tier_map={t: [k for k in RANK if C[k]['tier'] == t] for t in ['A档', 'B档', 'C档']},
    demand_cat={k: dict(zip(CAT, C[k]['dcat'])) for k in TGT + [BMK]},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
