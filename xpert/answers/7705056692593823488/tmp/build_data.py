#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056692593823488 · 商家风险治理工作流/构建商家风险画像（B4）
场景：朵芽母婴跨境平台 Dooya，2025-11-01（双11启动日）。
风险运营团队基于近12月风险事件流与近30天经营指标，为在管商家池28家
构建多维风险画像，按画像规则划分风险原型，输出《商家风险画像报告》。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave62_common.py compute_all()/all_events()（确定性生成）。
"""
import json, os, sys
from collections import Counter, defaultdict
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave62_common as W
from wave36_common import style_sheet  # noqa: E402

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

PROF = W.compute_all()
ORDER = sorted(PROF.keys())
D30S, D30E = '2025-10-02', '2025-10-31'

# ============ 画像原型判定（附件03规则同文） ============
ARCH_RULE = {
 'AR-01': '多维失控型：D1/D2/D3/D4中≥3个维度得分≥60',
 'AR-02': '合规失信型：D1为最高维度且D1≥50（且不满足AR-01）',
 'AR-03': '履约承压型：D2为最高维度且D2≥50（且不满足AR-01）',
 'AR-04': '财务纠纷型：D3为最高维度且D3≥50（且不满足AR-01）',
 'AR-05': '主体关联型：D4为最高维度且D4≥40（且不满足AR-01）',
 'AR-06': '轻度波动型：最高维度<50但≥30',
 'AR-07': '经营平稳型：最高维度<30',
}
ARCH_NAME = {'AR-01': '多维失控型', 'AR-02': '合规失信型', 'AR-03': '履约承压型', 'AR-04': '财务纠纷型',
             'AR-05': '主体关联型', 'AR-06': '轻度波动型', 'AR-07': '经营平稳型'}

def dominant(p):
    dims = [('D1', p['D1']), ('D2', p['D2']), ('D3', p['D3']), ('D4', p['D4'])]
    mx = max(v for _, v in dims)
    # 并列取 D1>D2>D3>D4 顺序首个
    for n, v in dims:
        if v == mx:
            return n, mx
    return dims[0][0], mx

def archetype(p):
    dims = [p['D1'], p['D2'], p['D3'], p['D4']]
    if sum(1 for x in dims if x >= 60) >= 3:
        return 'AR-01'
    n, mx = dominant(p)
    thr = {'D1': 50, 'D2': 50, 'D3': 50, 'D4': 40}[n]
    if mx >= thr:
        return {'D1': 'AR-02', 'D2': 'AR-03', 'D3': 'AR-04', 'D4': 'AR-05'}[n]
    return 'AR-06' if mx >= 30 else 'AR-07'

def second_dim(p):
    dims = sorted([('D1', p['D1']), ('D2', p['D2']), ('D3', p['D3']), ('D4', p['D4'])],
                  key=lambda x: -x[1])
    return dims[1] if dims[1][1] >= 30 else None

def vio_profile(p):
    """违规画像标签：主要违规类型+最高处罚等级+近90天活跃"""
    if not p['events']:
        return '无违规记录', '-', 0
    from collections import Counter
    vc = Counter(v for _, v, _ in p['events'])
    top_v = vc.most_common(1)[0][0]
    lv = max(l for _, _, l in p['events'])
    n90 = sum(1 for d, _, _ in p['events'] if d.isoformat() >= '2025-08-03')
    return W.VT_NAMES[top_v], lv, n90

def tags(p):
    """画像标签集"""
    t = []
    # 履约标签
    if p['ontime_r'] < 0.95: t.append('履约时效失守')
    elif p['ontime_r'] < 0.98: t.append('履约时效承压')
    if p['handle_h'] > 48: t.append('发货时长超标')
    if p['ret_r'] > 0.08: t.append('退货率偏高')
    if p['med_r'] > 0.03: t.append('平台介入偏高')
    # 财务标签
    if p['neg_r'] > 0.05: t.append('差评口碑风险')
    if p['dsp_r'] > 0.015: t.append('支付纠纷风险')
    if p['dep_cov'] < 0.6: t.append('保证金覆盖不足')
    if p['settle'] == 2: t.append('提现冻结')
    elif p['settle'] == 1: t.append('结算在途偏高')
    # 主体标签
    if p['rel_n'] >= 2: t.append(f"关联商家{p['rel_n']}家")
    elif p['rel_n'] == 1: t.append('关联商家1家')
    if p['qual_d'] <= 0: t.append('资质已过期')
    elif p['qual_d'] <= 30: t.append('资质临期')
    if p['ctrl'] == 2: t.append('实控人本平台处罚')
    elif p['ctrl'] == 1: t.append('实控人他平台处罚')
    if p['status'] != '正常': t.append(f"店铺{p['status']}")
    return '、'.join(t) if t else '无显著标签'

for k in ORDER:
    p = PROF[k]
    p['arch'] = archetype(p)
    p['dom'] = dominant(p)[0]
    p['sec'] = second_dim(p)
    p['vio_top'], p['vio_lv'], p['vio_n90'] = vio_profile(p)
    evs = W.all_events(p)
    p['ev_all'] = evs
    p['ev_30d'] = sum(1 for d, _, _, _ in evs if d >= D30S)
    p['last_ev'] = evs[-1][0] if evs else '-'
    p['tags'] = tags(p)

ARCH_ORDER = ['AR-01', 'AR-02', 'AR-03', 'AR-04', 'AR-05', 'AR-06', 'AR-07']
TOT_GMV = sum(p['gmv30d'] for p in PROF.values())

# ============ 附件01 商家风险事件明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险事件明细'
hdr = ['事件ID', '商家ID', '商家名称', '事件日期', '事件类别', '事件类型编码', '事件描述', '事件等级']
rows = []; eid = 1
for k in ORDER:
    p = PROF[k]
    for d, cat, desc, lv in p['ev_all']:
        rows.append([f"EV-{eid:04d}", k, p['name'], d, cat, cat, desc, lv])
        eid += 1
style_sheet(ws, hdr, rows, [10, 10, 18, 12, 12, 14, 70, 12],
            '朵芽Dooya · 附件01 商家风险事件明细（近12月+近30天服务异常，按日期排序）',
            notes=['口径说明：①事件覆盖违规处罚（VIO）、服务异常（SVC）、财务异常（FIN）、主体异常（ENT）、状态异常（OPS）五类；②违规处罚取自处罚系统已结案记录；③SVC/FIN/ENT/OPS事件为风控系统按月度指标生成的预警事件，描述中含原始计数；④无事件商家不在本表出现，表示近12月无风险事件记录；⑤事件等级：违规=L1/L2/L3，预警=高/中/低。'])
wb.save(os.path.join(ATT, '附件01_商家风险事件明细.xlsx'))

# ============ 附件02 近30天经营指标快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '经营指标快照'
hdr = ['商家ID', '商家名称', '商家层级', '主营类目', '近30天GMV(USD)', '近30天订单数',
       '准时履约订单数', '退货订单数', '平台介入订单数', '差评订单数', '支付纠纷订单数', '平均发货时长(h)']
rows = [[p['mid'], p['name'], p['tier'], p['category'], p['gmv30d'], p['orders'],
         p['ontime_n'], p['ret_n'], p['med_n'], p['neg_n'], p['dsp_n'], p['handle_h']]
        for p in (PROF[k] for k in ORDER)]
style_sheet(ws, hdr, rows, [10, 20, 8, 12, 14, 13, 14, 11, 14, 11, 14, 15],
            '朵芽Dooya · 附件02 近30天经营指标快照（2025-10-02~10-31）',
            notes=['口径说明：①GMV=近30天全店成交GMV（USD）；②各比率=对应计数÷订单数，自行计算；③本表为画像分群的量化输入；④商家层级为经营分层（头部/成长/新店），与风险画像原型无关。'])
wb.save(os.path.join(ATT, '附件02_近30天经营指标快照.xlsx'))

# ============ 附件03 画像维度与分群规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '画像维度'
hdr = ['维度', '画像内容', '数据来源', '判定说明']
rows = [
 ('D1合规画像', '违规类型集中度、近90天活跃度、当前积分档、同类重复', '附件01违规事件+商家主数据积分', 'D1得分=min(100,近90天L2档+近12月L2档+积分档+同类重复组档)，档位见评分规则RS-01~04'),
 ('D2履约画像', '准时率、发货时长、退货率、平台介入率四项模式', '附件02计数', 'D2得分=min(100,四项分档和)，档位见RS-06~10'),
 ('D3财务画像', '差评率、支付纠纷率、保证金覆盖度、结算状态', '附件02计数+财务状态', 'D3得分=min(100,四项分档和)，档位见RS-11~15'),
 ('D4主体画像', '关联商家数、资质剩余天数、实控人风险、店铺状态', '风控主体档案', 'D4得分=min(100,四项分档和)，档位见RS-16'),
]
style_sheet(ws, hdr, rows, [12, 50, 20, 70],
            '朵芽Dooya · 附件03 画像维度定义（IM-01~IM-04）',
            notes=['口径说明：①画像维度与风险评分维度同源（D1~D4），分值计算规则沿用风险评分RS-01~16，本表不重复列出档位；②画像关注"风险模式"而非单一事件；③总分=0.40D1+0.25D2+0.20D3+0.15D4。'])
ws2 = wb.create_sheet('分群规则')
hdr2 = ['原型编号', '原型名称', '判定规则', '画像特征', '治理建议方向']
rows2 = [
 ('AR-01', '多维失控型', 'D1/D2/D3/D4中≥3个维度得分≥60', '合规+履约+财务（+主体）多维度同时高危，风险全面失控', '最高优先级：暂停扩张、限期整改、视情启动清退评估'),
 ('AR-02', '合规失信型', 'D1为最高维度且D1≥50（且不满足AR-01）', '违规处罚记录密集，合规是主要风险源', '合规整改优先：违规申诉/整改闭环，恢复信用前限制资源倾斜'),
 ('AR-03', '履约承压型', 'D2为最高维度且D2≥50（且不满足AR-01）', '履约时效/退货/介入指标系统性偏弱', '履约能力治理：发货时效、退货率、介入率纳入周考核'),
 ('AR-04', '财务纠纷型', 'D3为最高维度且D3≥50（且不满足AR-01）', '差评/支付纠纷/保证金/结算问题突出', '资金与口碑治理：保证金补足、纠纷专项、结算抽检'),
 ('AR-05', '主体关联型', 'D4为最高维度且D4≥40（且不满足AR-01）', '关联商家/资质/实控人/状态构成主要风险', '主体核查：关联店铺穿透、资质续期、实控人背调'),
 ('AR-06', '轻度波动型', '最高维度<50但≥30', '单项或两项维度中度抬升，尚未失控', '观察名单：按月复评，针对短板维度给出改进建议'),
 ('AR-07', '经营平稳型', '最高维度<30', '各维度低位，风险可控', '常规治理：保持现有权限与服务等级'),
]
style_sheet(ws2, hdr2, rows2, [10, 14, 46, 46, 50],
            '朵芽Dooya · 附件03 风险画像分群规则（AR-01~AR-07，唯一判定依据）',
            notes=['口径说明：①判定顺序：先判AR-01（≥3维≥60），再按最高维度归属AR-02~05，最后按最高维度分值区间归AR-06/07；②最高维度并列时按D1>D2>D3>D4顺序取首个为主画像，次高维度≥30时记为副画像；③副画像不改变原型归属。'])
wb.save(os.path.join(ATT, '附件03_画像维度与分群规则.xlsx'))

# ============ 附件04 商家背景与状态备注 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '商家池概况'
hdr = ['项目', '数值', '说明']
rows = [
 ['在管商家总数', '28家', '风险治理在管商家池（头部4/成长13/新店11）'],
 ['经营分层', '头部4·成长13·新店11', '平台经营分层口径，与风险画像原型无关'],
 ['画像窗口', '事件近12月+指标近30天', '违规事件2024-11-01~2025-11-01；经营指标2025-10-02~10-31'],
 ['数据主体', '商家池风险画像', '非棉朵BloomBaby自家SKU，主体为入驻商家'],
 ['基准日', '2025-11-01', '双11启动日，Q4风险治理专项基线'],
]
style_sheet(ws, hdr, rows, [18, 40, 76],
            '朵芽Dooya · 附件04 商家池背景',
            notes=['口径说明：①本表为画像分析的背景信息；②经营分层仅作结构参考，不参与画像原型判定。'])
ws2 = wb.create_sheet('商家状态备注')
hdr2 = ['商家ID', '商家名称', '经营分层', '主营类目', '当前状态备注', '画像解读提示']
notes_map = {
 'M-1023': ('冻结', '店铺已冻结停售，四维度风险全满分，画像=多维失控型标杆案例'),
 'M-1014': ('清库', '清仓销售中，积分40+近12月2次L2，合规维度主导'),
 'M-1020': ('清库', '清仓销售中，V-03知识产权L2+积分35'),
 'M-1010': ('限流', '流量权重受限，履约/财务双高危但合规干净——非合规风险样本'),
 'M-1026': ('限流', '流量受限，积分33+V-04重复违规'),
 'M-1008': ('限流', '新店限流，积分30+履约指标偏弱'),
 'M-1001': ('正常', '头部商家中唯一B级风险（D1=60），单一L2知识产权处罚'),
 'M-1025': ('限流', '成长商家限流，履约维度主导但总分30.2仅入B级'),
 'M-1017': ('正常', '财务维度95分全池最高（保证金55%+在途结算），但合规/履约维度低——财务纠纷型样本'),
}
rows2 = []
for k in ORDER:
    p = PROF[k]
    st, memo = notes_map.get(k, ('正常经营', '各维度低位或单项抬升，见画像原型判定'))
    rows2.append([k, p['name'], p['tier'], p['category'], st, memo])
style_sheet(ws2, hdr2, rows2, [10, 20, 8, 12, 12, 66],
            '朵芽Dooya · 附件04 商家状态备注（28家全量）',
            notes=['口径说明：①状态备注为运营侧已知信息；②"画像解读提示"仅提示口径注意事项，不构成原型判定依据——原型一律按附件03规则由数据判定。'])
wb.save(os.path.join(ATT, '附件04_商家背景与状态备注.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '画像总览'
hdr = ['商家ID', '商家名称', '经营分层', '主营类目', '风险原型', '主画像维度', '副画像',
       'D1合规', 'D2履约', 'D3财务', 'D4主体', '总分', '近30天事件数', '主要画像标签', '最近事件日期']
rows = []
for k in ORDER:
    p = PROF[k]
    sec = f"{p['sec'][0]}={p['sec'][1]}" if p['sec'] else '—'
    rows.append([p['mid'], p['name'], p['tier'], p['category'],
                 ARCH_NAME[p['arch']], p['dom'], sec,
                 p['D1'], p['D2'], p['D3'], p['D4'], p['score'], p['ev_30d'],
                 p['tags'], p['last_ev']])
rows_sorted = sorted(rows, key=lambda r: (ARCH_ORDER.index([a for a,n in ARCH_NAME.items() if n==r[4]][0]), -r[11]))
style_sheet(ws, hdr, rows_sorted, [10, 18, 8, 11, 12, 9, 10, 8, 8, 8, 8, 8, 12, 60, 12],
            '朵芽Dooya · 商家风险画像总览（基准日2025-11-01，按原型+总分排序）',
            notes=['口径：原型按附件03 AR-01~07规则判定；主画像=得分最高维度（并列按D1>D2>D3>D4）；副画像=次高维度≥30；总分=0.40D1+0.25D2+0.20D3+0.15D4；近30天事件数=2025-10-02~10-31事件条数。'])

ws2 = wb.create_sheet('原型分群统计')
hdr2 = ['原型', '名称', '商家数', '商家数占比', '近30天GMV(USD)', 'GMV占比', '共性特征', '治理建议']
arch_stats = []
for a in ARCH_ORDER:
    ps = [p for p in PROF.values() if p['arch'] == a]
    g = sum(p['gmv30d'] for p in ps)
    if not ps:
        feat = '—'; adv = '—'
    else:
        # 共性特征自动归纳
        feat_parts = []
        if a == 'AR-01': feat_parts.append('≥3维度得分≥60，风险全面失控')
        if a == 'AR-02': feat_parts.append('D1合规维度主导（均分%.0f）' % (sum(p['D1'] for p in ps)/len(ps)))
        if a == 'AR-03': feat_parts.append('D2履约维度主导（均分%.0f）' % (sum(p['D2'] for p in ps)/len(ps)))
        if a == 'AR-04': feat_parts.append('D3财务维度主导（均分%.0f）' % (sum(p['D3'] for p in ps)/len(ps)))
        if a == 'AR-06': feat_parts.append('单项维度30~49中度抬升')
        if a == 'AR-07': feat_parts.append('各维度<30，风险低位')
        feat = '；'.join(feat_parts)
        adv_map = {'AR-01': '最高优先级处置：暂停扩张+限期整改+清退评估',
                   'AR-02': '合规整改优先，恢复信用前限制资源倾斜',
                   'AR-03': '履约能力治理，发货/退货/介入纳入周考核',
                   'AR-04': '资金与口碑治理，保证金补足+纠纷专项',
                   'AR-05': '主体核查，关联穿透+资质续期+实控人背调',
                   'AR-06': '观察名单，按月复评+短板维度改进',
                   'AR-07': '常规治理，保持现有权限'}
        adv = adv_map[a]
    arch_stats.append([a, ARCH_NAME[a], len(ps), f"{len(ps)/28*100:.1f}%", g, f"{g/TOT_GMV*100:.1f}%", feat, adv])
style_sheet(ws2, hdr2, arch_stats, [10, 14, 9, 11, 15, 10, 60, 50],
            '朵芽Dooya · 风险画像原型分群统计（基准日2025-11-01）',
            notes=['口径：占比分母=28家商家数或全池近30天GMV合计$%.0f；原型按附件03规则判定。' % TOT_GMV])

ws3 = wb.create_sheet('重点商家画像卡')
hdr3 = ['商家ID', '商家名称', '风险原型', '维度得分(D1/D2/D3/D4)', '总分', '违规画像', '履约画像', '财务画像', '主体画像', '近30天事件', '关键事件摘要']
card_mids = ['M-1023', 'M-1014', 'M-1020', 'M-1004', 'M-1010', 'M-1017', 'M-1001', 'M-1026']
rows3 = []
for k in card_mids:
    p = PROF[k]
    ful = '准时%.1f%%/发货%dh/退货%.1f%%/介入%.1f%%' % (p['ontime_r']*100, p['handle_h'], p['ret_r']*100, p['med_r']*100)
    fin = '差评%.1f%%/纠纷%.1f%%/保证金%.0f%%/%s' % (p['neg_r']*100, p['dsp_r']*100, p['dep_cov']*100, p['settle_name'])
    ent = '关联%d家/资质%d天/%s/%s' % (p['rel_n'], p['qual_d'], {0:'实控人无风险',1:'实控人他平台处罚',2:'实控人本平台处罚'}[p['ctrl']], p['status'])
    vio = '%s（最高%s，近90天%d次）' % (p['vio_top'], p['vio_lv'], p['vio_n90']) if p['events'] else '无违规记录'
    ev_desc = '；'.join(f"{d[0]} {d[2][:30]}" for d in p['ev_all'][-3:])
    rows3.append([k, p['name'], ARCH_NAME[p['arch']], f"{p['D1']}/{p['D2']}/{p['D3']}/{p['D4']}",
                  p['score'], vio, ful, fin, ent, p['ev_30d'], ev_desc])
style_sheet(ws3, hdr3, rows3, [10, 18, 12, 18, 8, 34, 44, 44, 40, 11, 80],
            '朵芽Dooya · 重点商家风险画像卡（8家，按总分降序）',
            notes=['口径：画像卡为四维度得分+违规/履约/财务/主体四画像+近30天事件数的合成视图；事件摘要取最近3条。'])

ws4 = wb.create_sheet('画像洞察与建议')
ins = [
 ['原型分布', f"多维失控{arch_stats[0][2]}家/合规失信{arch_stats[1][2]}家/履约承压{arch_stats[2][2]}家/财务纠纷{arch_stats[3][2]}家/主体关联{arch_stats[4][2]}家/轻度波动{arch_stats[5][2]}家/平稳{arch_stats[6][2]}家；主体关联型无独立原型——主体风险（关联/资质/实控人/状态）均作为叠加因子存在（小熊日记D4=100、康护康45、童趣世界40、睡宝贝40）"],
 ['履约是最普遍风险源', f"履约承压型{arch_stats[2][2]}家占全池35.7%，且多数为D2=65档（发货时长36~48h+准时率95~98%档）；发货时长>36h是全池最普遍的扣分项——建议Q4将48h发货率纳入商家周报"],
 ['合规风险高度集中', f"合规失信型{arch_stats[1][2]}家+多维失控型中合规维度满分2家：全部L2处罚商家（乐哆/优孕孕/童趣世界/康护康/小熊日记）无一例外进入非平稳原型——L2处罚是原型跃迁的最强信号"],
 ['非合规风险可独立成型', '睡宝贝D1仅10分（无L2）但D2/D3双100分→总分55.0，画像=履约承压型（副画像财务）——合规干净不等于低风险，履约/财务维度必须纳入画像'],
 ['头部商家画像', '头部4家中小棉花家族/贝安萌/爱倍婴为平稳型（总分2.5~6.5），乐哆母婴为合规失信型（34.8，D1=60：V-03知识产权L2+积分12）——头部商家亦需合规画像监控'],
 ['新店画像', '新店11家中平稳4家（安安妈/健康宝贝/小鹿妈妈/绿绿园中绿绿园为轻度波动24.2）、履约承压5家、小熊日记多维失控——新店履约能力是画像短板'],
 ['财务纠纷型样本', '朵拉小屋D3=95全池最高（保证金55%+在途结算+差评5.2%），合规/履约维度低位——财务维度可独立主导画像，保证金覆盖度与结算状态须单独监控'],
 ['建议', '①AR-01两家本周内处置（小熊日记清退评估/童趣世界限期整改）；②AR-03履约承压型10家按发货时效分层治理，优先48h+商家；③AR-02合规失信型盯L2整改闭环；④AR-06/07按月复评，边界商家（康贝莱30.2/小小方块48.0/糖果屋52.0）重点关注；⑤画像结果作为Q4商家分层经营与风险限制配置的输入'],
]
style_sheet(ws4, ['类别', '内容'], ins, [18, 120],
            '朵芽Dooya · 商家风险画像洞察与建议（分析结论）',
            notes=['口径说明：本表为画像分析结论，所有数字可由附件01~04按AR规则独立复算。'])
wb.save(os.path.join(DEL, '商家风险画像报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    arch={k: dict(arch=p['arch'], dom=p['dom'], D=(p['D1'], p['D2'], p['D3'], p['D4']), score=p['score'],
                 ev30=p['ev_30d'], tags=p['tags']) for k, p in PROF.items()},
    arch_count={a: sum(1 for p in PROF.values() if p['arch'] == a) for a in ARCH_ORDER},
    arch_gmv={a: sum(p['gmv30d'] for p in PROF.values() if p['arch'] == a) for a in ARCH_ORDER},
    tot_gmv=TOT_GMV,
    n_events=sum(len(p['ev_all']) for p in PROF.values()),
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
dd = json.load(open(os.path.join(TMP, 'derived.json')))
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('arch:', {a: (dd['arch_count'][a], dd['arch_gmv'][a]) for a in ARCH_ORDER})
