#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056091243646720 · 商家风险治理工作流/配置商家风险限制（B4·存量全量）
场景：朵芽母婴跨境平台 Dooya，2025-11-01（双11启动日）。
风险治理委员会已确认28家商家风险等级（A15/B7/C4/D2），本次为存量商家
全量配置 Q4 风险限制参数：保证金/账期/佣金/SKU/上新/广告/提现/大促资格，
含类目与新店调整、Q4大促窗口规则、例外审批路径。

产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave62_common.py compute_all() + 附件01等级结果（同模型复算）。
"""
import json, os, sys, math
from datetime import date
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave62_common as W
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PROF = W.compute_all()
ORDER = sorted(PROF.keys())
ASOF = date(2025, 11, 1)

# 在售SKU数（与经营指标台账同源）
SKUS = {"M-1001":12,"M-1002":14,"M-1003":8,"M-1016":9,"M-1004":15,"M-1005":9,"M-1006":11,
        "M-1007":12,"M-1010":8,"M-1011":6,"M-1013":3,"M-1017":16,"M-1019":9,"M-1021":12,
        "M-1022":4,"M-1025":10,"M-1028":9,"M-1008":7,"M-1009":10,"M-1012":5,"M-1014":6,
        "M-1015":8,"M-1018":11,"M-1020":5,"M-1023":18,"M-1024":14,"M-1026":9,"M-1027":7}

# ============ 限制参数计算（RL矩阵+调整规则） ============
def compute_limits(p):
    g = p['grade']; rl = W.RL_MATRIX[g]
    cat_high = W.cat_high_risk(p['category'])
    new_st = W.is_new_store(p['join'])
    # 保证金率
    dep_pct = rl['dep_pct'] + (2.0 if cat_high else 0.0)
    dep_req = round(p['gmv30d'] * dep_pct / 100)
    dep_cur = p['dep']
    dep_gap = max(0, dep_req - dep_cur)
    # 账期/佣金
    settle_days = rl['settle_days']; comm_add = rl['comm_add']
    # SKU上限
    sku_cap = rl['sku_cap']; sku_over = max(0, SKUS[p['mid']] - sku_cap) if sku_cap < 900 else 0
    # 月上新上限
    new_cap = rl['new_cap']
    if cat_high: new_cap = math.floor(new_cap * 0.5)
    if new_st: new_cap = math.floor(new_cap * 0.5)
    # 广告预算占比
    ad_pct = rl['ad_pct']
    if cat_high: ad_pct *= 0.7
    if new_st: ad_pct *= 0.5
    # Q4大促窗口（双11 11-08~11-21、黑五 11-28~12-02）：C级广告×0.5
    ad_pct_promo = ad_pct * 0.5 if (g == 'C') else ad_pct
    ad_cap = round(p['gmv30d'] * ad_pct / 100)
    ad_cap_promo = round(p['gmv30d'] * ad_pct_promo / 100)
    return dict(
        grade=g, dep_pct=dep_pct, dep_req=dep_req, dep_cur=dep_cur, dep_gap=dep_gap,
        settle_days=settle_days, comm_add=comm_add, sku_cap=sku_cap, sku_cur=SKUS[p['mid']],
        sku_over=sku_over, new_cap=new_cap, ad_pct=round(ad_pct, 2), ad_cap=ad_cap,
        ad_pct_promo=round(ad_pct_promo, 2), ad_cap_promo=ad_cap_promo,
        withdraw=rl['withdraw'], promo=rl['promo'],
        cat_high=cat_high, new_st=new_st,
    )

for k in ORDER:
    PROF[k]['lim'] = compute_limits(PROF[k])

# ============ 附件01 商家风险等级结果表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险等级结果'
hdr = ['商家ID', '商家名称', '经营分层', '主营类目', '入驻日期', '风险总分', '风险等级', 'D1合规', 'D2履约', 'D3财务', 'D4主体']
rows = [[p['mid'], p['name'], p['tier'], p['category'], p['join'], p['score'], p['grade'],
         p['D1'], p['D2'], p['D3'], p['D4']] for p in (PROF[k] for k in ORDER)]
style_sheet(ws, hdr, rows, [10, 20, 8, 12, 12, 10, 9, 8, 8, 8, 8],
            '朵芽Dooya · 附件01 商家风险等级结果表（风险治理委员会确认稿，基准日2025-11-01）',
            notes=['口径说明：①本表为已确认的风险等级输入，等级=A低风险/B中风险/C高风险/D极高风险；②总分=0.40D1+0.25D2+0.20D3+0.15D4；③D1~D4为四维度得分（0-100）；④经营分层为平台经营口径，与风险等级无关。'])
wb.save(os.path.join(ATT, '附件01_商家风险等级结果表.xlsx'))

# ============ 附件02 风险限制矩阵 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '限制矩阵'
hdr = ['规则编号', '限制项', 'A低风险', 'B中风险', 'C高风险', 'D极高风险', '口径说明']
rows = [
 ('RL-01', '保证金率（占近30天GMV）', '2%', '4%', '8%', '15%', '保证金要求=max(类目调整后费率×近30天GMV)；现有余额不足部分限期补缴'),
 ('RL-02', '结算账期', 'T+15', 'T+20', 'T+30', 'T+45', '自订单完成日起算的结算周期；D级另冻结提现至结清'),
 ('RL-03', '佣金附加率', '0%', '+0.5%', '+1.5%', '+3.0%', '在类目基础佣金上上浮，按成交GMV计提'),
 ('RL-04', '在售SKU上限', '60', '40', '20', '10', '超出上限的在售SKU须在5个工作日内下架；新店/清库另见附件03'),
 ('RL-05', '月上新数量上限', '30', '15', '5', '0', '每自然月新发布SKU数上限；D级上新须逐案审批（实际按0执行）'),
 ('RL-06', '广告预算上限（占近30天GMV）', '12%', '8%', '4%', '0%', '平台广告+站外广告合计月度预算上限；大促窗口另见附件03'),
 ('RL-07', '提现规则', '正常T+15', '正常T+20', '延长T+30+抽检', '冻结至结清', 'C级提现附加人工抽检；D级全部待结算款冻结'),
 ('RL-08', '大促参与资格', '全部大促可参与', '全部大促可参与', '限量参与（单活动≤2个类目）', '禁止参与', '双11/黑五/年货节等平台大促活动'),
]
style_sheet(ws, hdr, rows, [9, 22, 16, 16, 20, 18, 62],
            '朵芽Dooya · 附件02 风险限制矩阵（RL-01~RL-08，唯一判定依据）',
            notes=['口径说明：①矩阵为各风险等级的基础限制参数；②"近30天GMV"=2025-10-02~10-31全店成交GMV（USD）；③调整规则（类目/新店/Q4大促）在附件03叠加执行；④D级商家在冻结/清退流程中的参数以附件04例外规则为准。'])
wb.save(os.path.join(ATT, '附件02_风险限制矩阵.xlsx'))

# ============ 附件03 类目与场景调整规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '调整规则'
hdr = ['规则编号', '调整项', '适用条件', '调整内容', '叠加方式']
rows = [
 ('AD-01', '高风险类目识别', '主营类目含以下关键词：奶粉、辅食、健康监测、出行', '判定为高风险类目', '—'),
 ('AD-02', '高风险类目-保证金', '高风险类目商家', '保证金率+2个百分点（在RL-01基础上叠加）', '加法叠加'),
 ('AD-03', '高风险类目-上新', '高风险类目商家', '月上新上限减半（向下取整，最低0）', '乘法0.5后向下取整'),
 ('AD-04', '高风险类目-广告', '高风险类目商家', '广告预算占比×0.7', '乘法0.7'),
 ('AD-05', '新店识别', '入驻日期距2025-11-01不足90天（含90天内）', '判定为新店期商家', '—'),
 ('AD-06', '新店-广告', '新店期商家', '广告预算占比再×0.5', '乘法0.5（与AD-04可叠加）'),
 ('AD-07', '新店-上新', '新店期商家', '月上新上限再减半（向下取整，最低0）', '乘法0.5后向下取整（与AD-03可叠加）'),
 ('AD-08', 'Q4大促窗口-广告', '双11（11-08~11-21）与黑五（11-28~12-02）期间，C级商家', '广告预算上限在常规值基础上再×0.5', '乘法0.5（仅C级；D级本已为0）'),
 ('AD-09', '清库/冻结商家', '店铺状态=清库或冻结', '月上新=0、广告预算=0；清库商家SKU上限可申请放宽至现有在售量（不新增）', '覆盖RL-04/05/06'),
 ('AD-10', '参数取整', '所有计算值', '金额取整到美元；比例保留2位小数；上限取整到整数', '—'),
]
style_sheet(ws, hdr, rows, [9, 20, 44, 58, 26],
            '朵芽Dooya · 附件03 类目与场景调整规则（AD-01~AD-10）',
            notes=['口径说明：①"近30天GMV"=2025-10-02~10-31；②新店判定用入驻日期精确到日，与经营分层"新店"口径不同（分层新店含GMV<$20k的老店）；③AD-08仅作用于Q4两个大促窗口，窗口外C级按RL-06常规值；④AD-09清库/冻结覆盖经营类限制，不改变保证金/账期/佣金要求。'])
wb.save(os.path.join(ATT, '附件03_类目与场景调整规则.xlsx'))

# ============ 附件04 例外审批规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '例外与审批'
hdr = ['规则编号', '例外类型', '适用条件', '处理方式', '审批权限']
rows = [
 ('EX-01', '整改降档复评', 'C级商家完成全部L2违规整改且近90天无新增L2处罚', '可申请风险等级降档复评，复评通过后按新等级重配限制', '风控总监审批'),
 ('EX-02', '头部商家参数优化', '经营分层=头部 且 风险等级=B', '可申请保证金率/佣金附加在RL矩阵基础上下调，单项调整幅度≤30%', '风控总监审批（≤30%）；超30%报风险治理委员会'),
 ('EX-03', '新店保证金缓缴', '新店期商家且保证金补缴金额>$5,000', '保证金可分两期缴纳（50%+50%，第二期30日内），代价=结算账期+10天', '运营经理审批'),
 ('EX-04', '白名单观察', '连续2期风险等级=A 且 近90天无L2处罚 且 近30天GMV≥$200,000', '可申请限制参数豁免观察（广告/上新按A档上限执行，不视为降级）', '风控总监审批'),
 ('EX-05', '清退评估路径', '风险等级=D 且（店铺冻结 或 积分≥40）', '不再配置经营限制，直接进入清退评估流程（通知-申诉-清退三阶段）', '风险治理委员会'),
 ('EX-06', '参数调整幅度分级', '任何非矩阵参数调整', '调整幅度≤10%→运营经理；10%~30%→风控总监；>30%或等级豁免→风险治理委员会', '见左'),
]
style_sheet(ws, hdr, rows, [9, 20, 52, 62, 34],
            '朵芽Dooya · 附件04 例外审批规则（EX-01~EX-06）',
            notes=['口径说明：①例外均为"可申请"性质，非自动生效；②审批权限按调整幅度与例外类型分级；③EX-05清退评估不改变已生效限制，直至委员会决议；④本表为Q4风险限制配置的例外处理唯一依据。'])
wb.save(os.path.join(ATT, '附件04_例外审批规则.xlsx'))

# ============ 附件05 商家经营参数表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '经营参数'
hdr = ['商家ID', '商家名称', '近30天GMV(USD)', '当前保证金余额(USD)', '在售SKU数', '店铺状态', '结算状态']
rows = [[p['mid'], p['name'], p['gmv30d'], p['dep'], SKUS[p['mid']], p['status'], p['settle_name']]
        for p in (PROF[k] for k in ORDER)]
style_sheet(ws, hdr, rows, [10, 20, 15, 20, 11, 10, 20],
            '朵芽Dooya · 附件05 商家经营参数表（基准日2025-11-01）',
            notes=['口径说明：①近30天GMV=2025-10-02~10-31全店成交GMV（USD）；②当前保证金余额=商家账户实缴金额；③在售SKU数=当前可售链接数；④店铺状态=正常/限流/清库/冻结；⑤结算状态=正常/在途结算占比>30%/提现冻结。'])
wb.save(os.path.join(ATT, '附件05_商家经营参数表.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '风险限制配置总表'
hdr = ['商家ID', '商家名称', '风险等级', '保证金要求(USD)', '现有保证金', '补缴差额', '结算账期', '佣金附加',
       'SKU上限', '现有SKU', '超限数', '月上新上限', '广告预算上限(USD)', '大促期广告上限', '提现规则', '大促资格', '调整标记']
rows = []
for k in ORDER:
    p = PROF[k]; L = p['lim']
    adj = []
    if L['cat_high']: adj.append('高风险类目')
    if L['new_st']: adj.append('新店期')
    if p['status'] in ('清库', '冻结'): adj.append('清库/冻结覆盖')
    if L['grade'] == 'D': adj.append('清退评估路径')
    rows.append([p['mid'], p['name'], L['grade'], L['dep_req'], L['dep_cur'], L['dep_gap'],
                 f"T+{L['settle_days']}", f"+{L['comm_add']}%", L['sku_cap'], L['sku_cur'], L['sku_over'],
                 L['new_cap'], L['ad_cap'], L['ad_cap_promo'], L['withdraw'], L['promo'],
                 '、'.join(adj) if adj else '—'])
style_sheet(ws, hdr, rows, [10, 18, 9, 14, 13, 11, 10, 10, 9, 9, 8, 11, 15, 14, 20, 26, 24],
            '朵芽Dooya · Q4商家风险限制配置总表（基准日2025-11-01，按等级+总分排序口径：商家ID序）',
            notes=['口径：保证金要求=近30天GMV×(RL保证金率+类目调整)；广告上限=近30天GMV×广告占比（大促期=C级再×0.5）；补缴差额=max(0,要求-现有)；SKU超限=现有-上限（正值须下架）；清库/冻结商家按AD-09覆盖经营类限制。'])

ws2 = wb.create_sheet('补缴与差异分析')
hdr2 = ['商家ID', '商家名称', '风险等级', '保证金要求', '现有保证金', '补缴差额', '补缴率%(差额/要求)', '广告上限变化(现值→新值)', '说明']
rows2 = []
for k in ORDER:
    p = PROF[k]; L = p['lim']
    old_ad = round(p['gmv30d'] * W.RL_MATRIX[L['grade']]['ad_pct'] / 100)
    note = []
    if L['cat_high']: note.append('高风险类目')
    if L['new_st']: note.append('新店期')
    if L['grade'] == 'D': note.append('清退评估')
    rows2.append([k, p['name'], L['grade'], L['dep_req'], L['dep_cur'], L['dep_gap'],
                  f"{L['dep_gap']/L['dep_req']*100:.1f}%" if L['dep_req'] else '—',
                  f"${old_ad:,}→${L['ad_cap']:,}", '、'.join(note) if note else '常规'])
style_sheet(ws2, hdr2, rows2, [10, 18, 9, 13, 13, 11, 14, 22, 26],
            '朵芽Dooya · 保证金补缴与广告上限变化分析',
            notes=['口径：补缴率=补缴差额÷保证金要求；广告上限变化=RL矩阵基准值→调整后值（含类目/新店调整，不含Q4大促窗口×0.5）。'])

ws3 = wb.create_sheet('例外与审批清单')
hdr3 = ['商家ID', '商家名称', '风险等级', '经营分层', '候选例外类型', '适用条件核对', '建议处理', '审批层级']
rows3 = []
# EX-02 头部+B级
for k in ORDER:
    p = PROF[k]; L = p['lim']
    cands = []
    if p['tier'] == '头部' and L['grade'] == 'B':
        cands.append(('EX-02 头部商家参数优化', '满足：头部+B级', '可申请保证金率4%→3.5%、佣金+0.5%→+0.3%（幅度≤30%）', '风控总监'))
    if L['new_st'] and L['dep_gap'] > 5000:
        ov = '；该商家已触发EX-05清退评估，缓缴申请由风险治理委员会一并裁定' if L['grade'] == 'D' else ''
        cands.append(('EX-03 新店保证金缓缴', f"满足：新店期+补缴${L['dep_gap']:,}>$5,000", f'可申请50%+50%两期缴纳，代价账期+10天{ov}', '运营经理' if L['grade'] != 'D' else '风险治理委员会（与EX-05一并）'))
    if L['grade'] == 'D' and (p['status'] == '冻结' or p['points'] >= 40):
        cands.append(('EX-05 清退评估路径', '满足：D级+冻结/积分≥40', '不再配置经营限制，进入清退评估三阶段', '风险治理委员会'))
    if L['grade'] == 'C':
        if p['l2_90'] > 0:
            cands.append(('EX-01 整改降档复评', f"前置不满足：近90天有{p['l2_90']}条L2处罚", '需先完成L2整改且近90天无新增L2后方可申请', '—'))
        else:
            cands.append(('EX-01 整改降档复评', '前置条件初步满足：近90天无L2处罚', '待核查L2整改闭环状态后可申请降档复评', '风控总监'))
    # EX-04 白名单：连续2期A+近90天无L2+GMV≥200k
    if L['grade'] == 'A' and p['gmv30d'] >= 200000 and p['l2_90'] == 0:
        cands.append(('EX-04 白名单观察', '满足：A级+GMV≥$200k+近90天无L2（连续2期A级待上期数据佐证）', '可申请限制参数豁免观察（仍按A档上限）；本期为首期，待下期复核连续2期A', '风控总监'))
    for t, chk, act, auth in cands:
        rows3.append([k, p['name'], L['grade'], p['tier'], t, chk, act, auth])
style_sheet(ws3, hdr3, rows3, [10, 18, 9, 8, 24, 40, 56, 16],
            '朵芽Dooya · 例外申请候选清单（EX-01~EX-06适用性核对）',
            notes=['口径：例外均为"可申请"性质；EX-01需先核查整改闭环状态；EX-04要求连续2期A级（本期为首期，需下期复核）；清退评估不改变已生效限制直至委员会决议。'])

ws4 = wb.create_sheet('Q4执行计划与结论')
ins = [
 ['配置总量', f"28家商家全部完成Q4限制配置：A级15家按RL矩阵常规档；B级7家上调档；C级4家限制档；D级2家最高限制+清退评估路径"],
 ['保证金补缴', f"补缴差额合计${sum(PROF[k]['lim']['dep_gap'] for k in ORDER):,}；TOP3：小熊日记${PROF['M-1023']['lim']['dep_gap']:,}(D级要求$23,400/现有$1,544)、睡宝贝${PROF['M-1010']['lim']['dep_gap']:,}、优孕孕${PROF['M-1004']['lim']['dep_gap']:,}；补缴通知须在5个工作日内发出"],
 ['广告预算收缩', f"D级广告上限=0（2家）；C级常规4%→大促期2%（4家）；高风险类目×0.7+新店×0.5双重叠加商家广告上限最低（如童趣世界/康护康/糖果屋等新店C级）"],
 ['SKU与上新', f"SKU超限须下架：小熊日记现有18个>上限10个，须下架8个在售链接；D级上新=0；C级上新≤5（新店C级再减半至2）"],
 ['大促安排', '双11（11-08~11-21）与黑五（11-28~12-02）：C级广告预算再×0.5且大促资格限量（单活动≤2类目）；D级禁止参与；A/B级正常参与'],
 ['清退评估', 'D级2家进入EX-05路径：小熊日记（冻结+积分45）直接进入清退评估三阶段；童趣世界（清库+积分40）同路径但清库期限制配置仍执行'],
 ['例外申请', f"候选例外{len(rows3)}项：EX-02乐哆母婴参数优化（头部+B级）、EX-03新店保证金缓缴（小熊日记补缴$21,856>$5,000，与EX-05一并裁定）、EX-04白名单（小棉花家族/贝安萌/爱倍婴3家，连续2期A待复核）、EX-05清退（D级2家）、EX-01仅睡宝贝/糖果屋前置满足；审批权限按EX-06分级"],
 ['口径提示', '①新店判定按入驻<90天（M-1012/1015/1024虽经营分层为新店但入驻>90天，不适用AD-05/06/07）；②清库/冻结覆盖AD-09仅作用于经营类限制；③所有金额USD、比例保留2位小数；④配置结果为Q4执行基线，下期按整改与经营数据复评'],
]
style_sheet(ws4, ['类别', '内容'], ins, [16, 120],
            '朵芽Dooya · Q4风险限制配置执行计划与结论',
            notes=['口径说明：本表为配置结论汇总，所有数字可由附件01~05按RL/AD/EX规则独立复算。'])
wb.save(os.path.join(DEL, 'Q4商家风险限制配置表.xlsx'))

# ============ derived.json ============
json.dump(dict(
    lim={k: {kk: (round(vv, 4) if isinstance(vv, float) else vv) for kk, vv in PROF[k]['lim'].items()} for k in ORDER},
    dep_gap_total=sum(PROF[k]['lim']['dep_gap'] for k in ORDER),
    sku_over={k: PROF[k]['lim']['sku_over'] for k in ORDER if PROF[k]['lim']['sku_over'] > 0},
    new_store=[k for k in ORDER if PROF[k]['lim']['new_st']],
    cat_high=[k for k in ORDER if PROF[k]['lim']['cat_high']],
    grades={k: PROF[k]['grade'] for k in ORDER},
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('dep_gap_total:', sum(PROF[k]['lim']['dep_gap'] for k in ORDER))
print('sku_over:', {k: PROF[k]['lim']['sku_over'] for k in ORDER if PROF[k]['lim']['sku_over'] > 0})
print('new_store:', [k for k in ORDER if PROF[k]['lim']['new_st']])
print('cat_high:', [k for k in ORDER if PROF[k]['lim']['cat_high']])
