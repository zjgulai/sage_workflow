#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057212707983130 · 商家风险治理工作流/识别商家异常经营（B4）
场景：朵芽母婴跨境平台 Dooya，2025-11-01 双11启动日。
风控团队按 AB-01~10 异常识别规则对在管商家池28家做异常经营巡检，
输出《双11前商家异常经营识别报告》供大促前风险处置会使用。

产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave62_common.py compute_all()。
"""
import json, os, sys
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave62_common as W
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PROF = W.compute_all()
ORDER = sorted(PROF.keys())

# ============ 异常规则 AB-01~10（判定函数，规则原文进附件05） ============
def hits(p):
    """返回 [(规则号, 类别, 命中说明)]"""
    h = []
    # AB-01~06 经营类
    if p['ret_r'] > 0.08:
        h.append(('AB-01', '经营', f"退货率{p['ret_r']*100:.1f}%>8%（退货{p['ret_n']}/订单{p['orders']}）"))
    if p['med_r'] > 0.03:
        h.append(('AB-02', '经营', f"平台介入率{p['med_r']*100:.1f}%>3%（介入{p['med_n']}/订单{p['orders']}）"))
    if p['neg_r'] > 0.05:
        h.append(('AB-03', '经营', f"差评率{p['neg_r']*100:.1f}%>5%（差评{p['neg_n']}/订单{p['orders']}）"))
    if p['dsp_r'] > 0.015:
        h.append(('AB-04', '经营', f"支付纠纷率{p['dsp_r']*100:.1f}%>1.5%（纠纷{p['dsp_n']}/订单{p['orders']}）"))
    if p['ontime_r'] < 0.95:
        h.append(('AB-05', '经营', f"履约准时率{p['ontime_r']*100:.1f}%<95%（准时{p['ontime_n']}/订单{p['orders']}）"))
    if p['handle_h'] > 48:
        h.append(('AB-06', '经营', f"平均发货时长{p['handle_h']}h>48h"))
    # AB-07~08 财务类
    if p['dep_cov'] < 0.6:
        h.append(('AB-07', '财务', f"保证金覆盖度{p['dep_cov']*100:.0f}%<60%（余额${p['dep']:,}/应缴基数${p['gmv30d']*0.03:,.0f}）"))
    if p['settle'] != 0:
        h.append(('AB-08', '财务', f"结算状态={p['settle_name']}"))
    # AB-09 合规类
    if p['l2_90'] >= 1 or p['l2_12'] >= 2 or p['points'] >= 30:
        why = []
        if p['l2_90'] >= 1: why.append(f"近90天L2处罚{p['l2_90']}次")
        if p['l2_12'] >= 2: why.append(f"近12月L2处罚{p['l2_12']}次")
        if p['points'] >= 30: why.append(f"当前违规积分{p['points']}≥30")
        h.append(('AB-09', '合规', '；'.join(why)))
    # AB-10 主体类
    sub = []
    if p['rel_n'] >= 2: sub.append(f"关联商家{p['rel_n']}家≥2")
    if p['qual_d'] <= 30: sub.append(f"核心资质剩余{p['qual_d']}天≤30（含已过期）")
    if p['ctrl'] == 2: sub.append("实控人=本平台关联店铺处罚")
    if p['status'] in ('清库', '冻结'): sub.append(f"店铺状态={p['status']}")
    if sub:
        h.append(('AB-10', '主体', '；'.join(sub)))
    return h

def severity(hits_list):
    n = len(hits_list); cats = set(c for _, c, _ in hits_list)
    if n >= 5 or (n >= 4 and len(cats) >= 3):
        return 'P0'
    if n >= 3:
        return 'P1'
    return 'P2'

AB = {k: hits(PROF[k]) for k in ORDER}
SEV = {k: severity(AB[k]) for k in ORDER}
ABN = [k for k in ORDER if AB[k]]
CLEAN = [k for k in ORDER if not AB[k]]
SEV_NAME = {'P0': '极高危', 'P1': '高危', 'P2': '关注'}
SEV_ADVICE = {
 'P0': '立即处置：冻结提现通道、下架高风险SKU、24小时内发出整改通知并约谈商家，复评前限制新上架与广告投放',
 'P1': '限期整改：冻结上新权限与50%广告预算，7日内提交整改方案，活动期按周复评',
 'P2': '观察跟进：纳入风险观察名单，活动期复评，针对命中项出具经营指导',
}

# ============ 附件01 商家主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家主数据'
hdr = ['商家ID', '商家名称', '主营类目', '商家层级', '入驻日期', '当前违规积分', '近30天GMV(USD)']
rows = [[p['mid'], p['name'], p['category'], p['tier'], p['join'], p['points'], p['gmv30d']] for p in (PROF[k] for k in ORDER)]
style_sheet(ws, hdr, rows, [10, 20, 12, 8, 12, 12, 15],
            '朵芽Dooya · 附件01 商家主数据（28家，在管商家池）',
            notes=['口径说明：①商家层级为平台经营分层（头部/成长/新店），与风险分级无关；②入驻日期精确到日；③近30天GMV=2025-10-02~10-31全店成交GMV（USD）；④当前违规积分=处罚系统实时值。'])
wb.save(os.path.join(ATT, '附件01_商家主数据.xlsx'))

# ============ 附件02 近30天经营指标台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '经营指标台账'
hdr = ['商家ID', '商家名称', '近30天订单数', '准时履约订单数', '退货订单数', '平台介入订单数',
       '差评订单数', '支付纠纷订单数', '平均发货时长(h)']
rows = [[p['mid'], p['name'], p['orders'], p['ontime_n'], p['ret_n'], p['med_n'], p['neg_n'], p['dsp_n'], p['handle_h']]
        for p in (PROF[k] for k in ORDER)]
style_sheet(ws, hdr, rows, [10, 20, 13, 14, 11, 14, 11, 14, 15],
            '朵芽Dooya · 附件02 近30天经营指标台账（2025-10-02~10-31）',
            notes=['口径说明：①订单数=近30天全店成交订单数（件数口径）；②准时履约=承诺时效内妥投订单；③平台介入=买家申请平台介入且成立的订单；④差评=1~2星评价订单；⑤支付纠纷=chargeback+支付仲裁订单；⑥平均发货时长=从订单支付到出库的平均小时数；⑦各比率须按 附件05 AB-01~AB-06 口径自行计算（计数÷订单数）。'])
wb.save(os.path.join(ATT, '附件02_近30天经营指标台账.xlsx'))

# ============ 附件03 违规处罚台账 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '近12月处罚明细'
hdr = ['商家ID', '商家名称', '违规日期', '违规类型', '违规类型名称', '处罚动作', '处罚等级']
rows2 = []
for k in ORDER:
    p = PROF[k]
    for d, v, l in p['events']:
        act = 'L1警告' if l == 'L1' else ('L2下架处罚' if l == 'L2' else 'L3冻结处罚')
        rows2.append([k, p['name'], d.isoformat(), v, W.VT_NAMES[v], act, l])
style_sheet(ws, hdr, rows2, [10, 18, 12, 10, 18, 14, 10],
            '朵芽Dooya · 附件03 近12月违规处罚明细（2024-11-01~2025-11-01，含在办案件除外）',
            notes=['口径说明：①本表为近12个月已结案违规处罚记录；②处罚等级L1=警告/L2=下架扣分/L3=冻结店铺；③无记录商家不在本表出现；④L1警告不计入L2处罚次数（AB-09口径）；⑤违规类型编码：V-01极限词虚假宣传/V-02违禁品资质/V-03知识产权/V-04信息完整性/V-05站外导流/V-06描述不符。'])
ws2 = wb.create_sheet('商家积分快照')
hdr2 = ['商家ID', '商家名称', '当前违规积分']
rows3 = [[p['mid'], p['name'], p['points']] for p in (PROF[k] for k in ORDER)]
style_sheet(ws2, hdr2, rows3, [10, 20, 14],
            '朵芽Dooya · 附件03 商家当前违规积分快照（基准日2025-11-01）',
            notes=['口径说明：积分为处罚系统实时值，满分不设上限；AB-09以积分≥30为合规异常阈值。'])
wb.save(os.path.join(ATT, '附件03_违规处罚台账.xlsx'))

# ============ 附件04 财务与主体状态表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '财务与主体状态'
hdr = ['商家ID', '商家名称', '保证金余额(USD)', '结算状态', '关联商家数', '核心资质剩余天数',
       '实控人风险标记', '店铺状态']
rows = [[p['mid'], p['name'], p['dep'], p['settle_name'], p['rel_n'], p['qual_d'],
         {0: '无', 1: '其他平台处罚记录', 2: '本平台关联店铺处罚'}[p['ctrl']], p['status']]
        for p in (PROF[k] for k in ORDER)]
style_sheet(ws, hdr, rows, [10, 20, 15, 20, 11, 16, 22, 10],
            '朵芽Dooya · 附件04 财务与主体状态表（基准日2025-11-01）',
            notes=['口径说明：①保证金余额=商家账户实缴保证金（USD）；②结算状态三档：正常/在途结算占比>30%/提现冻结；③关联商家数=经风控核查确认的同收款账户、同法人或同注册地址关联店铺数（不含本店）；④核心资质剩余天数=最近一项到期核心经营资质的剩余天数，负数=已过期；⑤实控人风险标记为风控系统结论；⑥店铺状态=流量与在售权限状态。'])
ws2 = wb.create_sheet('字段字典')
hdr2 = ['字段', '取值', '说明']
rows2 = [
 ('结算状态', '正常 / 在途结算占比>30% / 提现冻结', '在途结算占比=未完结结算周期的待结算金额÷近30天GMV'),
 ('关联商家数', '0/1/2/≥3', '同一实控人或同一结算账户下的其他入驻店铺'),
 ('核心资质剩余天数', '整数，≤0=已过期', '覆盖类目经营所需的核心资质（如食品经营许可、二类医疗器械备案、3C认证等）'),
 ('实控人风险标记', '无 / 其他平台处罚记录 / 本平台关联处罚', '其他平台=抖音/天猫国际/亚马逊等；本平台=朵芽Dooya历史店铺'),
 ('店铺状态', '正常 / 限流 / 清库 / 冻结', '限流=推荐与搜索流量权重受限；清库=仅允许清仓销售；冻结=全店停售'),
]
style_sheet(ws2, hdr2, rows2, [20, 40, 70], '朵芽Dooya · 附件04 字段字典', notes=None)
wb.save(os.path.join(ATT, '附件04_财务与主体状态表.xlsx'))

# ============ 附件05 异常经营识别规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '异常判定规则'
hdr = ['规则编号', '异常类别', '判定条件', '阈值', '数据来源', '命中说明要求']
rules = [
 ('AB-01', '经营', '近30天退货率>8%', '退货订单÷近30天订单数>0.08', '附件02', '给出退货率%、退货订单数/订单数'),
 ('AB-02', '经营', '近30天平台介入率>3%', '平台介入订单÷近30天订单数>0.03', '附件02', '给出介入率%、介入订单数/订单数'),
 ('AB-03', '经营', '近30天差评率>5%', '差评订单÷近30天订单数>0.05', '附件02', '给出差评率%、差评订单数/订单数'),
 ('AB-04', '经营', '近30天支付纠纷率>1.5%', '支付纠纷订单÷近30天订单数>0.015', '附件02', '给出纠纷率%、纠纷订单数/订单数'),
 ('AB-05', '经营', '近30天履约准时率<95%', '准时履约订单÷近30天订单数<0.95', '附件02', '给出准时率%、准时订单数/订单数'),
 ('AB-06', '经营', '近30天平均发货时长>48小时', '发货总时长÷发货订单数>48', '附件02', '给出小时数'),
 ('AB-07', '财务', '保证金覆盖度<60%', '保证金余额÷(近30天GMV×3%)<0.6', '附件01/04', '给出覆盖度%、余额与基数'),
 ('AB-08', '财务', '结算状态异常', '在途结算占比>30% 或 提现冻结', '附件04', '给出结算状态取值'),
 ('AB-09', '合规', '合规异常（三选一）', '近90天L2处罚≥1次；或近12月L2处罚≥2次；或当前违规积分≥30', '附件02/03', '列明命中的子条件'),
 ('AB-10', '主体', '主体异常（任一）', '关联商家数≥2；或核心资质剩余≤30天（含已过期）；或实控人风险=本平台关联店铺处罚；或店铺状态∈{清库,冻结}', '附件04', '列明命中的子项'),
]
style_sheet(ws, hdr, rules, [9, 8, 30, 44, 12, 34],
            '朵芽Dooya · 附件05 商家异常经营识别规则（AB-01~AB-10，唯一判定依据）',
            notes=['口径说明：①近30天=2025-10-02~10-31，近90天=2025-08-03~11-01，近12月=2024-11-01~11-01（均含基准日）；②各比率=对应订单计数÷近30天订单总数；③L1警告不计入L2处罚次数；④保证金覆盖度分母=近30天GMV×3%（平台标准覆盖率）；⑤限流状态不触发AB-10，仅清库/冻结触发；⑥同一商家可命中多条规则，按命中项数与类别数定级。'])
ws2 = wb.create_sheet('异常分级与处置')
hdr2 = ['级别', '名称', '判定标准', '处置建议']
rows2 = [
 ('P0', '极高危', '命中≥5项；或命中≥4项且覆盖≥3个异常类别', SEV_ADVICE['P0']),
 ('P1', '高危', '命中3~4项（未达P0标准）', SEV_ADVICE['P1']),
 ('P2', '关注', '命中1~2项', SEV_ADVICE['P2']),
 ('—', '正常', '未命中任何AB规则', '常规经营，无异常标记'),
]
style_sheet(ws2, hdr2, rows2, [8, 10, 44, 90],
            '朵芽Dooya · 附件05 异常分级标准（AB-G01~G04）与处置建议',
            notes=['口径说明：异常类别=经营(AB-01~06)/财务(AB-07~08)/合规(AB-09)/主体(AB-10)四类；级别按"命中项数+覆盖类别数"判定，处置建议为风控团队标准动作。'])
wb.save(os.path.join(ATT, '附件05_异常经营识别规则.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '异常识别总表'
hdr = ['商家ID', '商家名称', '类目', '层级', '命中项数', '异常类别', '风险级别', '命中规则明细', '处置建议']
rows = []
for k in sorted(ABN, key=lambda k: (-len(AB[k]), k)):
    p = PROF[k]
    cats = '、'.join(sorted(set(c for _, c, _ in AB[k])))
    detail = '；'.join(f"{r}({c})" for r, c, _ in AB[k])
    rows.append([k, p['name'], p['category'], p['tier'], len(AB[k]), cats, SEV[k] + ' ' + SEV_NAME[SEV[k]], detail, SEV_ADVICE[SEV[k]]])
style_sheet(ws, hdr, rows, [10, 20, 12, 8, 9, 18, 12, 80, 70],
            '朵芽Dooya · 双11前商家异常经营识别总表（基准日2025-11-01，按命中项数降序）',
            notes=['口径：命中项数=AB-01~10命中条数；异常类别∈{经营,财务,合规,主体}；级别判定见附件05 AB-G01~G04。'])

ws2 = wb.create_sheet('规则命中明细')
hdr2 = ['商家ID', '商家名称', 'AB-01退货率', 'AB-02介入率', 'AB-03差评率', 'AB-04纠纷率', 'AB-05准时率', 'AB-06发货时长',
        'AB-07保证金', 'AB-08结算', 'AB-09合规', 'AB-10主体', '命中项数']
rows2 = []
for k in ORDER:
    p = PROF[k]
    flags = {r: '✓' for r, c, _ in AB[k]}
    rows2.append([k, p['name']] + [flags.get(f'AB-{i:02d}', '—') for i in range(1, 11)] + [len(AB[k])])
style_sheet(ws2, hdr2, rows2, [10, 20] + [9]*10 + [9],
            '朵芽Dooya · AB-01~10逐商家命中矩阵（28家全量）',
            notes=['口径：✓=命中该规则，—=未命中；比率类规则阈值与分母见附件05；命中项数=✓计数。'])

ws3 = wb.create_sheet('正常商家清单')
hdr3 = ['商家ID', '商家名称', '类目', '层级', '近30天GMV(USD)', '备注']
rows3 = []
for k in CLEAN:
    p = PROF[k]
    note = '新店爬坡期' if p['tier'] == '新店' else ('头部商家' if p['tier'] == '头部' else '常规经营')
    rows3.append([k, p['name'], p['category'], p['tier'], p['gmv30d'], note])
style_sheet(ws3, hdr3, rows3, [10, 20, 12, 8, 15, 14],
            f'朵芽Dooya · 未命中异常规则商家清单（{len(CLEAN)}家）',
            notes=['口径：未命中AB-01~10任一规则；清单仅作巡检留痕，不代表风险等级判定（等级测算属另一任务）。'])

ws4 = wb.create_sheet('分级统计与结论')
from collections import Counter
sev_c = Counter(SEV[k] for k in ABN)
cat_c = Counter(c for k in ABN for _, c, _ in AB[k])
gmv_abn = sum(PROF[k]['gmv30d'] for k in ABN)
tot_gmv = sum(PROF[k]['gmv30d'] for k in ORDER)
ins = [
 ['巡检范围', '在管商家池28家全量（2025-11-01基准日）'],
 ['异常商家数', f'{len(ABN)}家（占28家{len(ABN)/28*100:.1f}%）；近30天GMV合计${gmv_abn:,.0f}（占全池{gmv_abn/tot_gmv*100:.1f}%）'],
 ['正常商家数', f'{len(CLEAN)}家（占{len(CLEAN)/28*100:.1f}%）'],
 ['级别分布', f"P0极高危{sev_c['P0']}家（{', '.join(k for k in ABN if SEV[k]=='P0')}）；P1高危{sev_c['P1']}家（{', '.join(k for k in ABN if SEV[k]=='P1')}）；P2关注{sev_c['P2']}家（{', '.join(k for k in ABN if SEV[k]=='P2')}）"],
 ['类别分布', f"经营类命中{cat_c['经营']}项次、财务类{cat_c['财务']}项次、合规类{cat_c['合规']}项次、主体类{cat_c['主体']}项次（按命中项次数计）"],
 ['典型案例', 'M-1023小熊日记命中全部10条规则（经营6+财务2+合规1+主体1），P0级，店铺已冻结，建议启动清退评估；M-1010睡宝贝命中8条（经营6+财务2），合规记录干净但履约财务双失控，P0级'],
 ['结构性发现', '①经营类指标（退货/介入/差评/纠纷/准时/时效）贡献命中项数最多，与双11大促履约压力直接相关；②合规异常7家中5家同时命中财务或主体类，单一合规处罚不等于整体健康；③18家正常商家中新店占比高（安安妈/健康宝贝/小鹿妈妈等），新店爬坡期指标波动需在下轮巡检中继续观察'],
 ['口径提示', '①所有比率分母=近30天订单数，保证金覆盖度分母=近30天GMV×3%；②限流状态不触发AB-10（仅清库/冻结触发）；③本报告为异常识别结果，不替代风险等级测算与限制配置流程；④处置建议为标准动作，实际执行以风控审批为准'],
]
style_sheet(ws4, ['项目', '内容'], ins, [16, 120],
            '朵芽Dooya · 异常经营识别结论与统计（分析结论）',
            notes=['口径说明：所有命中判定可由附件01~05按AB规则独立复算。'])
wb.save(os.path.join(DEL, '双11前商家异常经营识别报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    abn={k: [r for r, c, _ in AB[k]] for k in ABN},
    sev={k: SEV[k] for k in ABN},
    clean=CLEAN,
    hits_detail={k: AB[k] for k in ABN},
    counts=dict(total=28, abn=len(ABN), clean=len(CLEAN),
                sev={s: sum(1 for k in ABN if SEV[k] == s) for s in ['P0', 'P1', 'P2']},
                cat={c: sum(1 for k in ABN for _, cc, _ in AB[k] if cc == c) for c in ['经营', '财务', '合规', '主体']},
                gmv_abn=gmv_abn, gmv_tot=tot_gmv),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('abn:', len(ABN), 'clean:', len(CLEAN))
for k in ABN: print(k, PROF[k]['name'], SEV[k], len(AB[k]), [r for r,_,_ in AB[k]])
