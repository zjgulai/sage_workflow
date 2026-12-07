#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056270903332634 · 平台招商工作流/分析平台招商供给缺口（B4）
场景：朵芽母婴跨境平台 Dooya，2025-11-01（双11启动日）。
招商运营团队在 Q4 招商启动前，对 9 个一级类目的需求与在管商家供给做缺口分析，
输出《2025Q4平台招商供给缺口分析报告》，作为招商配额与名单筛选的输入。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave64_common.py（gap_analysis/supply_by_cat，确定性生成）。
"""
import json, os, sys
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave64_common as W
from wave36_common import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

GAP = W.gap_analysis()
SUP = W.supply_by_cat()
TOT_GMV = sum(g["gmv"] for g in GAP.values())
TOT_SEARCH = sum(W.DEMAND[c]["search"] for c in W.CAT_ORDER)

# ============ 附件01 类目需求数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '类目需求数据'
hdr = ['类目编码', '类目名称', '近90天搜索量(万次)', '搜索量环比(%)', '需求热度指数(0-100)', '需求侧备注']
notes = {
    'C01': '纸尿裤/湿巾刚需稳定，夏季峰值已过，Q4维持高位',
    'C02': '奶粉/辅食复购属性强，开学季+双11备货需求',
    'C03': '床品换季+寝具套装需求上升',
    'C04': '秋冬换季护肤需求季，内容种草带动搜索',
    'C05': '服饰季节性最强，搜索环比转负',
    'C06': '万圣节/圣诞/开学季玩具三波需求叠加',
    'C07': '换季婴儿车+安全座椅刚需，黑五大件主推',
    'C08': '秋冬流感季体温计/雾化器需求激增',
    'C09': '集合店长尾需求，波动性高',
}
rows = [[c, W.CATS[c]['name'], W.DEMAND[c]['search'], W.DEMAND[c]['mom'], W.DEMAND[c]['didx'], notes[c]]
        for c in W.CAT_ORDER]
style_sheet(ws, hdr, rows, [10, 12, 16, 14, 16, 50],
            '朵芽Dooya · 附件01 类目需求数据（基准日2025-11-01）',
            notes=['口径说明：①近90天=2025-08-03~2025-11-01（含首尾）；②搜索量为平台站内搜索指数，单位万次，已做类目归一；③搜索量环比=近90天搜索量对比上一90天（2025-05-06~08-02）；④需求热度指数=搜索量/转化率/复购三因子加权（0-100），权重由数据中台统一口径给定，本表直接采用；⑤需求侧数据不构成供给结论，供给对照见附件02/03。'])
wb.save(os.path.join(ATT, '附件01_类目需求数据.xlsx'))

# ============ 附件02 在管商家类目供给 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '在管商家明细'
hdr = ['商家ID', '商家名称', '主营类目（三级描述）', '商家层级', '入驻日期', '近30天GMV(USD)', '当前违规积分']
rows = []
for m in sorted(W.W62.MERCHANTS, key=lambda x: x[0]):
    mid, name, cat_raw, tier, join, pts, gmv, hist = m
    rows.append([mid, name, cat_raw, tier, join, gmv, pts])
style_sheet(ws, hdr, rows, [10, 20, 16, 10, 12, 15, 12],
            '朵芽Dooya · 附件02 在管商家类目供给（28家，在管商家池全量）',
            notes=['口径说明：①主营类目为三级描述，须按附件04映射表归并至一级类目后统计；②商家层级为平台经营分层（头部/成长/新店），与供给质量评估无关；③近30天GMV=2025-10-02~10-31全店成交GMV（USD）；④当前违规积分=处罚系统实时值；⑤本表只提供商家侧事实，不做缺口结论。'])
ws2 = wb.create_sheet('类目归并映射')
hdr2 = ['主营类目（三级描述）', '一级类目编码', '一级类目名称', '映射说明']
map_rows = [[raw, code, W.CATS[code]['name'],
             '直接归入' if raw in ('纸尿裤/湿巾', '奶粉', '喂养', '家居', '床品', '洗护', '服饰',
                                  '玩具', '孕产', '孕产/母婴', '孕产用品', '健康监测', '综合',
                                  '综合母婴', '日用品') else '复合描述按主营归并']
            for raw, code in sorted(W.CAT_MAP.items(), key=lambda x: (x[1], x[0]))]
style_sheet(ws2, hdr2, map_rows, [20, 12, 12, 30],
            '朵芽Dooya · 附件02 三级类目→一级类目映射（与附件04同文）',
            notes=['口径说明：①本表为唯一权威映射，主归属按类目主营属性判定；②"服饰/寝具"按服饰归入童装服饰；③"综合母婴/综合"为多类目集合店，单列综合母婴类目。'])
wb.save(os.path.join(ATT, '附件02_在管商家类目供给.xlsx'))

# ============ 附件03 招商配额与类目策略 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '招商配额'
hdr = ['类目编码', '类目名称', '类目风险等级', '目标在管商家数(家)', '目标月GMV(USD)',
       '类目资质要求', '本期招商备注']
remarks = {
    'C01': '存量GMV已超目标，新增以中腰部商家为主，避免头部份额继续集中',
    'C02': '高风险类目（食品），准入从严，资质完整度要求前置',
    'C03': '换季窗口期，优先补充床品/寝具腰部商家',
    'C04': '秋冬季刚需，洗护个护为Q4重点拉新类目',
    'C05': '搜索转负，招商配额从紧，优先履约稳定商家',
    'C06': '三波节日需求叠加，玩具类目扩容',
    'C07': '大件出行高客单，黑五主推，保证金门槛高',
    'C08': '单商家依赖风险最高，亟需补充第二梯队',
    'C09': '集合店补充长尾供给，管控品类混杂风险',
}
rows = [[c, W.CATS[c]['name'], W.CATS[c]['risk'], W.QUOTA[c]['n'], W.QUOTA[c]['gmv'],
         W.CATS[c]['qual'], remarks[c]] for c in W.CAT_ORDER]
style_sheet(ws, hdr, rows, [10, 12, 12, 16, 14, 46, 52],
            '朵芽Dooya · 附件03 招商配额与类目策略（2025Q4口径）',
            notes=['口径说明：①目标在管商家数=Q4末该类目应达到的在管商家总数（含现有）；②目标月GMV=单月全类目成交GMV目标（USD），用于衡量供给规模缺口；③类目风险等级决定后续准入审批层级；④资质要求为该类目入驻必须提交的核心资质；⑤配额为运营目标值，缺口计算口径见附件04。'])
wb.save(os.path.join(ATT, '附件03_招商配额与类目策略.xlsx'))

# ============ 附件04 供给缺口评估规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
hdr = ['规则编号', '规则项', '口径与公式', '阈值/分档']
rules = [
 ('GS-01', '一级类目归并', '附件02主营类目（三级）按附件02映射表归并至C01~C09一级类目；每家商家只计入一个一级类目', '9个一级类目'),
 ('GS-02', '在管商家数', '类目在管商家数=该类目下在管商家户数（不含申请池）', '整数'),
 ('GS-03', '近30天GMV', '类目近30天GMV=类目内商家近30天全店GMV之和（USD，2025-10-02~10-31）', 'USD'),
 ('GS-04', '商家数缺口', '商家数缺口=目标在管商家数−在管商家数；正值=缺口，负值=超配', '整数，可为负'),
 ('GS-05', 'GMV缺口率', 'GMV缺口率=max(0,(目标月GMV−类目近30天GMV)/目标月GMV)；现供给已超目标时缺口率=0', '0~1，保留4位'),
 ('GS-06', '缺口综合分', '缺口综合分=100×(0.5×商家数缺口率+0.5×GMV缺口率)；商家数缺口率=商家数缺口÷目标在管商家数（可为负值，超配时拉低分数）；GMV缺口率按GS-05（下限截断为0）', '0~100，保留1位'),
 ('GS-07', '缺口分级', '缺口综合分≥35→重大缺口；[15,35)→一般缺口；(0,15)→轻度缺口；=0时按供给是否超配分为"供给过剩"或"供给达标"', '四档'),
 ('GS-08', '供给集中度', '集中度=类目内近30天GMV最高商家GMV÷类目GMV；≥60%→高集中；[40%,60%)→中集中；<40%→低集中', '百分比'),
 ('GS-09', '建议新增商家数', '建议新增商家数=max(0,商家数缺口)；供给过剩类目建议新增=0', '整数'),
 ('GS-10', '搜索占比', '类目搜索占比=类目近90天搜索量÷全平台搜索量合计', '百分比，保留1位'),
]
style_sheet(ws, hdr, rules, [10, 16, 80, 40],
            '朵芽Dooya · 附件04 供给缺口评估规则（GS-01~GS-10，唯一判定依据）',
            notes=['口径说明：①商家数缺口率允许为负值（超配时），但GMV缺口率下限截断为0；②缺口综合分两项各占50%；③分级边界含左不含右：[15,35)含15不含35；④集中度分母=类目近30天GMV合计；⑤建议新增商家数仅按商家数缺口给出，不含GMV缺口的折算；⑥所有比率计算保留4位小数后再换算百分比展示（保留1位）。'])
wb.save(os.path.join(ATT, '附件04_供给缺口评估规则.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '类目供需总表'
hdr = ['类目编码', '类目名称', '需求热度指数', '搜索量(万次)', '搜索占比', '搜索环比',
       '在管商家数', '近30天GMV(USD)', 'GMV占比', '商家数缺口', 'GMV缺口率',
       '缺口综合分', '缺口等级', '集中度', '集中度档', '建议新增商家数']
rows = []
for c in W.CAT_ORDER:
    g = GAP[c]
    rows.append([c, W.CATS[c]['name'], g['didx'], g['search'], f"{g['search_share']*100:.1f}%",
                 f"{g['mom']:+d}%", g['n'], g['gmv'], f"{g['gmv']/TOT_GMV*100:.1f}%",
                 g['dN'], f"{g['gmv_gap']*100:.1f}%", g['score'], g['level'],
                 f"{g['conc']*100:.1f}%", g['conc_band'], g['new_need']])
# 按缺口综合分降序
rows_sorted = sorted(rows, key=lambda r: -float(r[11]) if isinstance(r[11], float) else -r[11])
# r[11]是score(float) —— 修正排序键
rows_sorted = sorted(rows, key=lambda r: -GAP[r[0]]['score'])
style_sheet(ws, hdr, rows_sorted, [9, 11, 11, 11, 9, 9, 11, 14, 9, 10, 10, 10, 10, 9, 9, 9, 13],
            '朵芽Dooya · 2025Q4平台招商供给缺口分析·类目供需总表（按缺口综合分降序）',
            notes=['口径：商家数缺口=目标在管商家数−在管商家数；GMV缺口率=max(0,(目标月GMV−近30天GMV)/目标月GMV)；缺口综合分=100×(0.5×商家缺口率+0.5×GMV缺口率)；集中度=类目内top1商家GMV占比；数据来源附件01~04，基准日2025-11-01。'])

ws2 = wb.create_sheet('商家供给明细')
hdr2 = ['商家ID', '商家名称', '主营类目', '一级类目', '商家层级', '入驻日期', '近30天GMV(USD)', '类目内GMV占比']
rows2 = []
for c in W.CAT_ORDER:
    for mid, name, tier, gmv, raw in sorted(SUP[c]['merchants'], key=lambda x: -x[3]):
        rows2.append([mid, name, raw, f"{c} {W.CATS[c]['name']}", tier, W.W62.MID[mid][4], gmv,
                      f"{gmv/SUP[c]['gmv']*100:.1f}%"])
style_sheet(ws2, hdr2, rows2, [10, 20, 14, 14, 10, 12, 15, 12],
            '朵芽Dooya · 在管商家供给明细（28家，按类目分组、类目内GMV降序）',
            notes=['口径：一级类目按附件02映射表归并；类目内GMV占比=商家近30天GMV÷类目GMV合计；层级为平台经营分层。'])

ws3 = wb.create_sheet('缺口结论与招商建议')
ins = [
 ['分析基准', '基准日2025-11-01；需求窗口近90天（2025-08-03~11-01）；供给窗口近30天（2025-10-02~10-31）；数据来源附件01~04。'],
 ['总体结论', '9个一级类目全部存在商家数缺口（合计缺口15家）；其中重大缺口5个（健康监测/洗护个护/出行孕产/玩具早教/童装服饰）、一般缺口3个（综合母婴/母婴耗材/家居寝具）、轻度缺口1个（喂养营养）。建议Q4新增商家15家。'],
 ['优先级排序', '按缺口综合分降序：健康监测79.8＞洗护个护56.6＞出行孕产46.1＞玩具早教37.3＞童装服饰36.3＞综合母婴34.4＞母婴耗材25.0＞家居寝具22.9＞喂养营养8.3。'],
 ['结构性发现1', '健康监测类目仅1家在管商家（健康宝贝M-1012，新店，近30天GMV仅$12,8k），GMV缺口率92.9%、集中度100%，单商家依赖风险最高，建议按配额新增2家并优先成长级商家。'],
 ['结构性发现2', '母婴耗材/喂养营养两大类目近30天GMV已超目标月GMV（覆盖率150.6%/157.1%），但商家数仍低于目标——缺口是结构性的（头部集中+腰部缺失），新增应定位中腰部商家而非继续放大头部。'],
 ['结构性发现3', '高集中类目（集中度≥60%）共4个：健康监测100%、综合母婴74.8%、出行孕产62.7%、洗护个护66.7%，均为重大缺口类目，新增商家同时承担分散集中度的作用。'],
 ['结构性发现4', '童装服饰搜索环比-5%（唯一负增长类目）但GMV缺口率47.5%、商家缺口25%，属"需求转弱但供给更弱"，建议从紧招商、优先履约稳定商家。'],
 ['招商建议', '①优先类目（重大缺口5个）合计建议新增9家；②一般缺口类目建议新增5家；③轻度缺口喂养营养建议新增1家；④各类目新增商家应满足附件03资质要求，筛选规则另行制定。'],
 ['口径提示', '①GMV缺口率下限截断为0，供给超配类目不体现为负缺口；②商家数缺口率允许为负；③建议新增商家数=商家数缺口正值部分，不含GMV缺口折算；④本分析不含申请池商家，申请侧供给另行评估。'],
]
style_sheet(ws3, ['类别', '内容'], ins, [16, 130],
            '朵芽Dooya · 供给缺口分析结论与招商建议',
            notes=['口径说明：本表为分析结论汇总，所有数字可由附件01~04按GS规则独立复算。'])
wb.save(os.path.join(DEL, '2025Q4平台招商供给缺口分析报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    gap={c: dict(n=GAP[c]['n'], gmv=GAP[c]['gmv'], dN=GAP[c]['dN'], dN_rate=GAP[c]['dN_rate'],
                 gmv_gap=GAP[c]['gmv_gap'], score=GAP[c]['score'], level=GAP[c]['level'],
                 conc=GAP[c]['conc'], conc_band=GAP[c]['conc_band'], new_need=GAP[c]['new_need'],
                 search=GAP[c]['search'], search_share=GAP[c]['search_share'], mom=GAP[c]['mom'],
                 didx=GAP[c]['didx'], tgt_n=GAP[c]['tgt_n'], tgt_gmv=GAP[c]['tgt_gmv'],
                 gmv_cover=GAP[c]['gmv_cover'], tier_cnt=GAP[c]['tier_cnt']) for c in W.CAT_ORDER},
    tot_gmv=TOT_GMV, tot_search=TOT_SEARCH,
    level_dist={lv: sum(1 for c in W.CAT_ORDER if GAP[c]['level'] == lv)
                for lv in ('重大缺口', '一般缺口', '轻度缺口', '供给过剩', '供给达标')},
    total_new_need=sum(GAP[c]['new_need'] for c in W.CAT_ORDER),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('tot_gmv', TOT_GMV, 'tot_search', TOT_SEARCH, 'new_need', sum(GAP[c]['new_need'] for c in W.CAT_ORDER))
