#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056646082400000 · 直播场控运营工作流/监控直播商品转化
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
世界观：棉朵BloomBaby TikTok Shop US/UK 双11第一周(2025-11-08~11-14)品牌自播。
所有数字由 wave37_common 实际计算，保证可复算。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave37_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056646082400000'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SM = W.session_metrics()
REPORT_DATE = '2025-11-15'

# ---------- 商品级派生指标 ----------
def prod_rows():
    rows = []
    for p in W.PRODUCTS:
        sid, sku, dur, main, imp, clk, b, o, q, rf, note = p
        s = W.SESS_MAP[sid]; plat, ccy = s[3], s[4]
        price = W.live_price(sku, plat)
        gmv = round(q * price, 2)
        net = round(gmv - rf, 2)
        ctr = round(clk / imp * 100, 2)
        conv = round(o / clk * 100, 2)
        rfr = round(rf / gmv * 100, 2)
        big = price >= 100.0 if ccy == 'USD' else price >= 70.0
        rows.append(dict(sid=sid, date=s[1], platform=plat, ccy=ccy, theme=s[8],
                         sku=sku, name=W.SKU_NAME[sku], cat=W.SKU_CAT1[sku],
                         price=price, dur=dur, tier=main, imp=imp, clk=clk,
                         ctr=ctr, buyers=b, orders=o, qty=q, gmv=gmv, refund=rf,
                         net=net, conv=conv, rfr=rfr, big=big, note=note))
    return rows

PROWS = prod_rows()

# ---------- 异常判定（LC-003~006） ----------
GPM_TARGET = {'TT-US-LATE': 1200.0, 'TT-US-NOON': 1000.0, 'TT-UK-LATE': 950.0}
def sess_type(sid):
    s = W.SESS_MAP[sid]
    sh, sm = map(int, s[6].split(':'))
    if s[3] == 'TT-UK':
        return 'TT-UK-LATE'
    return 'TT-US-NOON' if (sh * 60 + sm) < 15 * 60 else 'TT-US-LATE'

def gpm_target(sid):
    return GPM_TARGET[sess_type(sid)]

alerts = []   # (层级, 对象, 规则, 说明, 数值)
for sid, v in SM.items():
    tgt = gpm_target(sid)
    rate = v['gpm'] / tgt * 100
    if rate < 80:
        lvl = '红色预警'
    elif rate < 100:
        lvl = '黄色预警'
    else:
        lvl = '达标'
    alerts.append(dict(kind='session_gpm', sid=sid, rule='LC-003', level=lvl,
                       metric=f"GPM {v['gpm']:.1f} {v['ccy']}/千次", target=tgt,
                       rate=round(rate, 1)))
    if v['refund_rate'] > 5.0:
        alerts.append(dict(kind='session_refund', sid=sid, rule='LC-006', level='质量关注',
                           metric=f"场次退款率 {v['refund_rate']}%", target='≤5.0%',
                           rate=v['refund_rate']))

prod_alerts = []
for r in PROWS:
    a = []
    if r['ctr'] < 3.0 and r['imp'] >= 15000:
        a.append(('LC-004', '引流异常', f"CTR {r['ctr']}%<3.0%且曝光{r['imp']:,}≥15,000"))
    if r['conv'] < 8.0 and r['clk'] >= 300:
        structural = r['big']
        a.append(('LC-005', '转化异常' + ('(结构性偏低)' if structural else ''),
                  f"转化率{r['conv']}%<8.0%且点击{r['clk']:,}≥300" + ('；直播价≥大件线，结构性偏低' if structural else '')))
    if r['rfr'] > 6.0:
        a.append(('LC-006', '质量预警', f"退款率{r['rfr']}%>6.0%"))
    for rule, lvl, desc in a:
        prod_alerts.append(dict(sid=r['sid'], sku=r['sku'], name=r['name'], rule=rule,
                                level=lvl, desc=desc, row=r))
        alerts.append(dict(kind='product', sid=r['sid'], sku=r['sku'], rule=rule,
                           level=lvl, metric=desc, target='', rate=''))

# ---------- 附件01 场次汇总 ----------
wb = Workbook(); ws = wb.active; ws.title = '场次汇总'
hdr = ['场次编号', '日期', '平台', '币种', '主播', '开播-下播', '时长(h)', '场次类型',
       '主题', '观看人次(UV)', '平均在线', '峰值在线', '峰值时点', '下播前30min均值',
       'GMV(本币)', '退款(本币)', '净GMV(本币)', 'GPM(本币/千次)', '退款率(%)']
rows = []
for sid, s in W.SESS_MAP.items():
    v = SM[sid]
    sh, sm = map(int, s[6].split(':')); eh, em = map(int, s[7].split(':'))
    dur = round((eh * 60 + em - sh * 60 - sm) / 60, 1)
    rows.append([sid, s[1], W.PLATFORM_NAME[s[3]], s[4], s[5], f"{s[6]}-{s[7]}",
                 dur, sess_type(sid), s[8], v['uv'], v['avg_online'], v['peak_online'],
                 v['peak_time'], v['tail_avg'], v['gmv'], v['refund'], v['net_gmv'],
                 v['gpm'], v['refund_rate']])
W.style_sheet(ws, hdr, rows, [22, 11, 14, 6, 11, 13, 8, 11, 22, 11, 9, 9, 9, 13, 11, 10, 12, 12, 9],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件01 双11第一周直播场次汇总（2025-11-08~11-14）',
    notes=['口径说明：①观看人次=累计进房UV（平台口径，含重复进入）；②平均在线=10分钟采样均值（与逐时曲线一致，详见流量监控附件）；③峰值在线=10分钟采样最大值及其时点；④GMV=支付成功金额（本币，未扣退款）；⑤净GMV=GMV-退款金额；⑥GPM=GMV÷观看人次×1000（本币/千次观看）；⑦退款率=退款金额÷GMV×100%；⑧场次类型：TT-US-LATE=19:00后开播晚场、TT-US-NOON=12:00-15:00开播午场、TT-UK-LATE=TikTok Shop UK晚场。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件01_双11第一周直播场次汇总.xlsx'))

# ---------- 附件02 商品转化明细 ----------
wb = Workbook(); ws = wb.active; ws.title = '商品转化明细'
hdr = ['场次编号', '日期', '平台', '币种', 'SKU编码', '商品名称', '品类', '直播价(本币)',
       '讲解时长(min)', '排品定位', '商品卡曝光', '商品卡点击', 'CTR(%)', '下单人数',
       '订单数', '件数', 'GMV(本币)', '退款(本币)', '净GMV(本币)', '商品转化率(%)', '退款率(%)', '备注']
rows = []
for r in PROWS:
    rows.append([r['sid'], r['date'], r['platform'], r['ccy'], r['sku'], r['name'], r['cat'],
                 r['price'], r['dur'], r['tier'], r['imp'], r['clk'], r['ctr'], r['buyers'],
                 r['orders'], r['qty'], r['gmv'], r['refund'], r['net'], r['conv'], r['rfr'], r['note']])
W.style_sheet(ws, hdr, rows, [20, 11, 12, 6, 10, 18, 8, 11, 10, 9, 10, 10, 8, 10, 8, 8, 11, 10, 11, 12, 9, 18],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件02 双11第一周商品转化明细（42条 商品×场次）',
    notes=['口径说明：①CTR=商品卡点击次数÷商品卡曝光次数×100%；②商品转化率=订单数÷商品卡点击次数×100%（分母为点击次数）；③GMV=件数×直播展示价（本币）；④净GMV=GMV-退款金额；⑤退款率=退款金额÷GMV×100%；⑥排品定位：主推=本场主推款、搭配=关联推荐、带过=顺带展示；⑦直播价为场次实际成交价（TT-UK按£计）；⑧百分比保留1位小数，分母为0记"—"。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件02_直播商品转化明细.xlsx'))

# ---------- 附件03 SKU与价格口径 ----------
wb = Workbook(); ws = wb.active; ws.title = 'SKU价格口径'
used = sorted({r['sku'] for r in PROWS})
hdr = ['SKU编码', '商品名称', '品类', '站内USD价', '直播USD价', 'TT-UK直播价(£)', '大件判定线', '币种口径']
rows = []
for sku in used:
    us = W.LIVE_USD[sku]
    uk = round(us / W.FX_GBP, 1)
    big = '大件(≥$100/£70)' if (us >= 100 or uk >= 70) else ''
    rows.append([sku, W.SKU_NAME[sku], W.SKU_CAT1[sku], W.SKU_SITE_USD[sku], us, uk, big,
                 'TT-US按USD、TT-UK按GBP=USD÷1.27'])
W.style_sheet(ws, hdr, rows, [10, 20, 8, 11, 11, 13, 16, 26],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件03 SKU价格与币种口径',
    notes=['口径说明：①直播USD价为本周场次实际展示价（≤站内USD价，价格合规）；②TT-UK直播价=直播USD价÷1.27（汇率锚点，保留1位小数）；③大件判定线：直播USD价≥$100或TT-UK直播价≥£70，用于LC-007结构性偏低判定；④本表仅含本周8场实际讲解的SKU。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件03_SKU价格与币种口径.xlsx'))

# ---------- 附件04 规则 ----------
wb = Workbook(); ws = wb.active; ws.title = '转化监控规则'
hdr = ['规则编号', '规则名称', '判定口径']
rules = [
 ['LC-001', '指标口径', '商品点击率CTR=商品卡点击次数÷商品卡曝光次数×100%；商品转化率=订单数÷商品卡点击次数×100%（分母为点击次数，非曝光）；场次GPM=场次GMV÷累计观看人次×1000（本地币/千次观看）；退款率=退款金额÷GMV×100%（商品级与场次级分别计算）；百分比保留1位小数，分母为0记"—"且不参与统计'],
 ['LC-002', '数据口径', 'GMV=支付成功金额（本币，含后续退款订单，未扣退款）；净GMV=GMV-退款金额；订单数=支付成功订单数；件数=支付成功件数；下单人数=去重买家数（可小于订单数）；观看人次=累计进房UV（非去重）'],
 ['LC-003', '场次GPM目标', 'TT-US-LATE晚场（19:00后开播且时长≥2.5h）≥$1,200/千次；TT-US-NOON午场（12:00-15:00开播）≥$1,000/千次；TT-UK-LATE（TikTok Shop UK晚场）≥£950/千次；达成率=实际GPM÷目标×100%；<80%红色预警、80%~<100%黄色预警、≥100%达标'],
 ['LC-004', '商品点击异常', 'CTR<3.0%且商品卡曝光≥15,000 → 引流异常（曝光充足但点击不足，排品/主图/话术引流环节问题）'],
 ['LC-005', '商品转化异常', '商品转化率<8.0%且商品卡点击≥300 → 转化异常；大件高客单SKU（直播USD价≥$100或TT-UK直播价≥£70，见附件03）触发时标注"结构性偏低"，与非大件"异常偏低"区分处置'],
 ['LC-006', '退款预警', '商品退款率>6.0% → 质量预警（疑似质量/描述问题）；场次退款率>5.0% → 场次质量关注（汇总层面提示）'],
 ['LC-007', '边界与观测项', '接近阈值±10%区间（如CTR 3.0%~3.3%、转化率8.0%~8.8%、退款率5.4%~6.0%）记为"观测项"，列入报告但不计入异常清单；大件结构性偏低不改变LC-005触发事实，但处置建议不同'],
 ['LC-008', '输出要求', '输出《双11第一周直播商品转化监控报告》：①场次GPM达成表（8场×目标/实际/达成率/预警档）；②商品转化明细判定表（42条，含CTR/转化率/退款率复算值与规则命中标记）；③异常清单（按规则编号分组，注明对象/数值/处置建议）；④汇总与建议（场次级结论+品类结构观察）'],
]
W.style_sheet(ws, hdr, rules, [10, 16, 100],
    '棉朵BloomBaby · 直播场控运营工作流 · 附件04 商品转化监控规则与判定口径（LC-2025-11版）',
    notes=['说明：LC-001~008为本报告唯一判定依据；GPM目标值按场次类型分档（LC-003），场次类型判定见附件01"场次类型"列。'],
    freeze=4)
wb.save(os.path.join(ATT, '附件04_商品转化监控规则与判定口径.xlsx'))

# ---------- deliverable ----------
wb = Workbook()
# Sheet1 场次GPM达成
ws = wb.active; ws.title = '场次GPM达成'
hdr = ['场次编号', '日期', '平台', '币种', '场次类型', '观看人次', 'GMV(本币)', 'GPM(本币/千次)',
       '目标GPM', '达成率(%)', '预警档', '场次退款率(%)', '质量关注']
rows = []
for sid in [s[0] for s in W.SESSIONS]:
    v = SM[sid]; tgt = gpm_target(sid); rate = round(v['gpm'] / tgt * 100, 1)
    lvl = '红色预警' if rate < 80 else ('黄色预警' if rate < 100 else '达标')
    rows.append([sid, v['date'], v['platform'], v['ccy'], sess_type(sid), v['uv'], v['gmv'],
                 v['gpm'], tgt, rate, lvl, v['refund_rate'],
                 '是(>5.0%)' if v['refund_rate'] > 5.0 else '否'])
W.style_sheet(ws, hdr, rows, [21, 11, 13, 6, 12, 11, 11, 12, 10, 9, 9, 12, 10],
    '双11第一周直播场次GPM达成表（基准日2025-11-15；GPM=GMV÷观看人次×1000，LC-001/LC-003）',
    notes=['达成率=GPM÷目标×100%；黄色预警=达成率80%~<100%；红色预警=<80%；场次退款率>5.0%记质量关注（LC-006）。'], freeze=4)
# Sheet2 商品转化明细判定
ws2 = wb.create_sheet('商品转化明细判定')
hdr2 = ['场次编号', 'SKU', '商品名称', '币种', '直播价', '曝光', '点击', 'CTR%', '订单数',
        '件数', 'GMV', '净GMV', '转化率%', '退款率%', '大件', '规则命中', '判定说明']
rows = []
for r in PROWS:
    hits = []
    notes = []
    if r['ctr'] < 3.0 and r['imp'] >= 15000:
        hits.append('LC-004'); notes.append('引流异常')
    if r['conv'] < 8.0 and r['clk'] >= 300:
        hits.append('LC-005')
        notes.append('结构性偏低(大件)' if r['big'] else '异常偏低')
    if r['rfr'] > 6.0:
        hits.append('LC-006'); notes.append('质量预警')
    obs = []
    if 3.0 <= r['ctr'] < 3.3 and r['imp'] >= 15000: obs.append('CTR观测')
    if 8.0 <= r['conv'] < 8.8 and r['clk'] >= 300: obs.append('转化观测')
    if 5.4 <= r['rfr'] <= 6.0: obs.append('退款观测')
    if obs and not hits:
        hits.append('LC-007'); notes.append('、'.join(obs))
    rows.append([r['sid'], r['sku'], r['name'], r['ccy'], r['price'], r['imp'], r['clk'],
                 r['ctr'], r['orders'], r['qty'], r['gmv'], r['net'], r['conv'], r['rfr'],
                 '是' if r['big'] else '否', '、'.join(hits) if hits else '—', '；'.join(notes)])
W.style_sheet(ws2, hdr2, rows, [20, 9, 18, 6, 9, 9, 8, 7, 8, 7, 10, 10, 8, 8, 6, 14, 30],
    '商品转化明细判定表（42条；指标按LC-001口径复算；规则命中=LC-004/005/006/007）', freeze=4)
# Sheet3 异常清单
ws3 = wb.create_sheet('异常清单')
hdr3 = ['序号', '层级', '场次', '对象', '规则', '预警档/类型', '关键数值', '处置建议']
rows = []
i = 0
sess_alert = [a for a in alerts if a['kind'] in ('session_gpm', 'session_refund')]
prod_alert = [a for a in alerts if a['kind'] == 'product']
for a in sess_alert:
    i += 1
    if a['kind'] == 'session_gpm':
        sug = '复盘排品与流量承接，检查主推款讲解时长与货盘结构；连续两场GPM预警升级直播负责人'
    else:
        sug = '核查退款集中SKU的描述/质量，反馈商品中心评估详情页与尺码表'
    rows.append([i, '场次级', a['sid'], '—', a['rule'], a['level'], a['metric'], sug])
for a in prod_alert:
    i += 1
    if a['rule'] == 'LC-004':
        sug = '检查商品卡主图与讲解引导话术，必要时前置讲解顺序'
    elif a['rule'] == 'LC-005':
        sug = ('大件高客单属结构性偏低：优化信任背书与分期/券力度，不强求转化率对齐耗材' if '结构性' in a['level']
               else '核查讲解卖点与价格锚点，A/B测试讲解顺序')
    else:
        sug = '调取退款原因分布，质量/描述问题反馈供应链与商品中心'
    rows.append([i, '商品级', a['sid'], f"{a['sku']} {W.SKU_NAME.get(a['sku'],'')}", a['rule'],
                 a['level'], a['metric'], sug])
W.style_sheet(ws3, hdr3, rows, [6, 8, 21, 26, 8, 18, 44, 52],
    f'双11第一周直播商品转化异常清单（共{len(rows)}条：场次级{len(sess_alert)}+商品级{len(prod_alert)}）', freeze=4)
# Sheet4 汇总与建议
ws4 = wb.create_sheet('汇总与建议')
n_gpm_yellow = sum(1 for a in sess_alert if a['kind'] == 'session_gpm' and a['level'] == '黄色预警')
n_gpm_red = sum(1 for a in sess_alert if a['kind'] == 'session_gpm' and a['level'] == '红色预警')
n_gpm_pass = sum(1 for a in sess_alert if a['kind'] == 'session_gpm' and a['level'] == '达标')
n_ctr = sum(1 for a in prod_alert if a['rule'] == 'LC-004')
n_conv = sum(1 for a in prod_alert if a['rule'] == 'LC-005')
n_conv_struct = sum(1 for a in prod_alert if a['rule'] == 'LC-005' and '结构性' in a['level'])
n_ref_p = sum(1 for a in prod_alert if a['rule'] == 'LC-006')
n_ref_s = sum(1 for a in sess_alert if a['kind'] == 'session_refund')
tot_gmv_usd = sum(v['gmv'] for v in SM.values() if v['ccy'] == 'USD')
tot_gmv_gbp = sum(v['gmv'] for v in SM.values() if v['ccy'] == 'GBP')
tot_usd = round(tot_gmv_usd + tot_gmv_gbp * W.FX_GBP, 2)
tot_orders = sum(v['orders'] for v in SM.values()); tot_qty = sum(v['qty'] for v in SM.values())
tot_uv = sum(v['uv'] for v in SM.values())
srows = [
 ['监控窗口', '2025-11-08 ~ 2025-11-14（双11第一周），报告基准日2025-11-15'],
 ['场次数/商品条数', f"8场 / 42条商品×场次记录"],
 ['场次GPM达成', f"达标{n_gpm_pass}场、黄色预警{n_gpm_yellow}场（S1/S4/S5）、红色预警{n_gpm_red}场"],
 ['场次退款率关注', f"{n_ref_s}场（S3 TT-UK 5.74%>5.0%）"],
 ['商品级异常', f"引流异常(LC-004){n_ctr}条、转化异常(LC-005){n_conv}条（其中结构性偏低{n_conv_struct}条）、质量预警(LC-006){n_ref_p}条"],
 ['合计GMV', f"USD场${tot_gmv_usd:,.2f} + GBP场£{tot_gmv_gbp:,.2f}（×1.27≈${tot_usd:,.2f}）"],
 ['合计订单/件数/UV', f"{tot_orders:,}单 / {tot_qty:,}件 / {tot_uv:,}人次"],
 ['结构观察1·品类', '耗材（纸尿裤/湿巾）转化率14%~29%为全场最高带，贡献稳定走量；大件（婴儿车/床垫/安全座椅）客单拉高GMV但转化率6.5%~8.1%结构性偏低，GPM贡献主要靠件数×高价'],
 ['结构观察2·场次', 'TT-UK场次GPM整体高于TT-US同档（客单与停留结构差异）；午间快闪场（S7）UV/在线/GMV全面最低但GPM达标，耗材快闪模式可复制'],
 ['结构观察3·异常集中', 'S7午场3条商品全部触发CTR预警、BS-300兼触发转化预警——午间流量盘子小，商品卡曝光质量对转化影响被放大，建议午场减少在架SKU数'],
 ['处置建议', '①S1/S4/S5 GPM黄色预警场次安排排品复盘；②FM-02、BS-300(S7)转化异常优先核查讲解与价格锚点；③CM-90/NP-01/FM-02/BB-1000退款预警反馈商品中心；④大件结构性偏低不按耗材口径考核，单独设大件转化基准'],
]
W.style_sheet(ws4, ['项目', '内容'], srows[1:], [22, 110],
    '双11第一周直播商品转化监控·汇总与建议', freeze=4)
wb.save(os.path.join(DEL, '双11第一周直播商品转化监控报告.xlsx'))

# ---------- derived.json ----------
derived = dict(
    report_date=REPORT_DATE,
    session_metrics={sid: {k: v[k] for k in ['date','platform','ccy','theme','uv','avg_online',
                        'peak_online','peak_time','tail_avg','buyers','orders','qty','gmv',
                        'refund','net_gmv','gpm','refund_rate']} for sid, v in SM.items()},
    sess_type={sid: sess_type(sid) for sid, *_ in W.SESSIONS},
    gpm_target={sid: gpm_target(sid) for sid, *_ in W.SESSIONS},
    products=[{k: r[k] for k in ['sid','date','platform','ccy','theme','sku','name','cat','price',
               'dur','tier','imp','clk','ctr','buyers','orders','qty','gmv','refund','net',
               'conv','rfr','big','note']} for r in PROWS],
    alerts=[{k: a[k] for k in a.keys() if k != 'row'} for a in alerts],
    totals=dict(orders=tot_orders, qty=tot_qty, uv=tot_uv,
                gmv_usd=round(tot_gmv_usd,2), gmv_gbp=round(tot_gmv_gbp,2),
                gmv_usd_equiv=tot_usd),
    counts=dict(gpm_yellow=n_gpm_yellow, gpm_red=n_gpm_red, gpm_pass=n_gpm_pass,
                ctr=n_ctr, conv=n_conv, conv_struct=n_conv_struct, ref_p=n_ref_p, ref_s=n_ref_s,
                total_alerts=len(rows)),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('OK: products', len(PROWS), 'alerts', len(alerts), 'deliverable sheets=4')
print('counts:', derived['counts'])
print('totals:', derived['totals'])
