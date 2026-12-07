#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057190922473226 · 客户分层与画像工作流/构建客户特征画像
场景：双11前全量客户分群画像（8类persona优先级判定）
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
from datetime import date
from collections import Counter, defaultdict
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave41'))
import wave41_master as W
import wave08_master as M

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = M.BASE_DATE  # 2025-11-01
D = W.D
CC = D['complaints_count']

# ============ 特征计算（PI-01~05 口径） ============
def features(c, os_):
    eff = M.effective_orders(os_)
    f = M.churn_eval(c, os_, ASOF)
    cons = sum(o['pay_amount'] for o in eff if o['cat'] in ('消耗品', '洗护'))
    tot = sum(o['pay_amount'] for o in eff)
    cons_share = round(cons / tot, 4) if tot > 0 else 0.0
    lapse = round(f['recency_days'] / f['cycle_days'], 3) if (f['cycle_days'] and f['recency_days'] is not None) else None
    return dict(
        cust_id=c['id'], register=c['register'], channel=c['channel'], country=c['country'],
        reg_days=(ASOF - date.fromisoformat(c['register'])).days,
        n_orders=f['n_orders'], n_eff=f['n_eff'], n_bad=f['n_bad'], return_rate=f['return_rate'],
        first_order=f['first_order'], last_order=f['last_order'], recency=f['recency_days'],
        main_cat=f['main_cat'] or '—', cycle=f['cycle_days'] or '—', lapse_ratio=lapse if lapse is not None else '—',
        freq365=f['freq_365d'], m365=f['m_365d'], m_life=f['m_lifetime'], aov=f['aov'],
        cons_share=cons_share, n_complaints=CC.get(c['id'], 0))

# ============ 画像判定（PI-06 优先级） ============
def persona(r):
    if r['n_eff'] == 0:
        return '未转化客户'
    lapse = r['lapse_ratio']
    if r['m_life'] >= 300 and r['n_eff'] >= 3 and lapse != '—' and lapse <= 1.0:
        return '高价值忠诚客'
    if lapse != '—' and lapse > 2.0:
        return '沉睡唤醒客'
    if r['aov'] >= 80 and r['n_eff'] >= 2 and r['main_cat'] in ('出行', '家居'):
        return '大件决策客'
    if r['n_eff'] >= 6 and r['cons_share'] >= 0.5:
        return '高频囤货客'
    if r['reg_days'] < 120 and r['main_cat'] in ('消耗品', '喂养', '洗护'):
        return '新手妈妈客'
    if r['aov'] < 40 and r['n_eff'] >= 3 and r['cons_share'] >= 0.5:
        return '价格敏感客'
    return '常规活跃客'

PERSONAS = ['未转化客户', '高价值忠诚客', '沉睡唤醒客', '大件决策客',
            '高频囤货客', '新手妈妈客', '价格敏感客', '常规活跃客']

ROWS = []
for c in D['customers']:
    os_ = [o for o in D['orders'] if o['cust_id'] == c['id'] and o['date'] < '2025-11-01']
    r = features(c, os_)
    r['persona'] = persona(r)
    ROWS.append(r)

P_DIST = Counter(r['persona'] for r in ROWS)
TOTAL = len(ROWS)

# 渠道×画像
CH = defaultdict(Counter)
for r in ROWS:
    CH[r['channel']][r['persona']] += 1
CH_TOT = Counter(r['channel'] for r in ROWS)

# 每画像画像卡统计
P_STATS = {}
for p in PERSONAS:
    sub = [r for r in ROWS if r['persona'] == p]
    eff_sub = [r for r in sub if r['n_eff'] > 0]
    P_STATS[p] = dict(
        n=len(sub),
        pct=round(len(sub) / TOTAL * 100, 1),
        avg_mlife=round(sum(r['m_life'] for r in sub) / len(sub), 1) if sub else 0,
        avg_aov=round(sum(r['aov'] for r in eff_sub) / len(eff_sub), 1) if eff_sub else 0,
        avg_cons=round(sum(r['cons_share'] for r in eff_sub) / len(eff_sub), 3) if eff_sub else 0,
        top_cat=Counter(r['main_cat'] for r in eff_sub).most_common(1)[0][0] if eff_sub else '—',
        top_ch=Counter(r['channel'] for r in sub).most_common(1)[0][0] if sub else '—',
        avg_complaints=round(sum(r['n_complaints'] for r in sub) / len(sub), 2) if sub else 0,
    )

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None, freeze=4):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float):
                c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(freeze, 1)

# ---------- 附件01 客户主数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
hdr = ['客户ID', '注册日期', '注册渠道', '国家/站点', '注册距基准日天数']
data = [[c['id'], c['register'], c['channel'], c['country'], (ASOF - date.fromisoformat(c['register'])).days]
        for c in D['customers']]
style_sheet(ws, hdr, data, [10, 12, 22, 10, 16],
            '棉朵BloomBaby · 双11客户画像项目 · 附件01 客户主数据（基准日2025-11-01）',
            notes=['口径说明：①客户ID为跨渠道去重唯一键；②注册渠道=首次成交归属渠道；③国家/站点取客户最近一次订单归属国；④本表不含任何行为指标，行为特征须由附件02订单明细与附件03客诉记录计算。'])
wb.save(os.path.join(ATT, '附件01_客户主数据.xlsx'))

# ---------- 附件02 订单明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单ID', '客户ID', '下单日期', '渠道', '国家/站点', 'SKU编码', '一级类目', '数量', '商品金额USD', '优惠券抵扣USD', '实付金额USD', '订单状态', '是否使用召回券']
data = [[o['order_id'], o['cust_id'], o['date'], o['channel'], o['country'], o['sku'], o['cat'],
         o['qty'], o['amount'], o['coupon_discount'], o['pay_amount'], o['status'], o['coupon']]
        for o in D['orders']]
style_sheet(ws, hdr, data, [11, 10, 12, 20, 10, 11, 9, 7, 12, 14, 12, 10, 14],
            f'棉朵BloomBaby · 附件02 订单明细（{min(o["date"] for o in D["orders"])} ~ {max(o["date"] for o in D["orders"]) }，全量{len(D["orders"])}笔）',
            notes=['口径说明：①金额单位USD（已按2025-10汇率折算：USD/CNY7.10、EUR/CNY7.80、MXN/CNY0.41、GBP按1.27折USD）；②商品金额=SKU标价×数量（券前）；③实付金额=商品金额−优惠券抵扣；④订单状态：已完成/已退款/退货中；⑤"是否使用召回券"=是仅见于2025-09召回活动处理组订单（满$60减$12）。'])
wb.save(os.path.join(ATT, '附件02_订单明细.xlsx'))

# ---------- 附件03 客诉与售后 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客诉记录'
hdr = ['客诉编号', '客户ID', '客诉日期', '渠道', '问题类型', '关联订单ID', '处理状态']
data = [[cp['cid'], cp['cust_id'], cp['date'], cp['channel'], cp['type'], cp['order_id'], cp['status']] for cp in D['complaints']]
style_sheet(ws, hdr, data, [11, 10, 12, 20, 16, 13, 10],
            '棉朵BloomBaby · 附件03 客诉与售后记录（2025-08~2025-11）',
            notes=['口径说明：①本表为客服系统导出的客诉工单，按客诉日期归属；②同一客户可有多条客诉；③问题类型为受理分类；④处理状态取快照时点状态。'])
wb.save(os.path.join(ATT, '附件03_客诉与售后记录.xlsx'))

# ---------- 附件04 画像分群规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分群规则'
hdr = ['规则编号', '规则名称', '判定/计算口径', '适用说明']
rules = [
 ['PI-01', '有效订单口径', '订单状态="已完成"计为有效订单；"已退款""退货中"不计入有效订单数与消费金额，但计入总订单数与退货率分子', '全部特征计算的基础口径'],
 ['PI-02', '统计窗口', '特征基准日=2025-11-01；订单取下单日期<2025-11-01的全部记录；"近365天"=下单日期距基准日≤365天（2024-11-01~2025-10-31）', '历史指标与窗口指标并存'],
 ['PI-03', '主购类目与复购周期', '主购类目=有效订单实付金额(GMV)占比最高的一级类目；复购周期天数按附件05类目基准表取值', '占比相同时取最近一次有效订单类目'],
 ['PI-04', '消耗品类目占比', 'consumable_share=（一级类目为"消耗品"或"洗护"的有效订单实付金额合计）÷全部有效订单实付金额合计，保留4位小数；无有效订单记0', '衡量囤货/复购型消费结构'],
 ['PI-05', '特征字段定义', 'n_orders=全部订单笔数；n_eff=有效订单数；n_bad=已退款+退货中笔数；return_rate=n_bad÷n_orders；first/last_order=首末次有效订单日期；recency_days=基准日−末次有效订单日期；m_lifetime=全部有效订单实付金额合计；m_365d=近365天有效订单实付金额合计；aov=m_lifetime÷n_eff；freq_365d=近365天有效订单数；lapse_ratio=recency_days÷主购类目复购周期（保留3位小数）；n_complaints=附件03中该客户客诉数', '字段计算细则见"特征字段定义"表'],
 ['PI-06', '客户画像判定（优先级）', '按顺序判定，命中即止：①n_eff=0→"未转化客户"；②m_lifetime≥300且n_eff≥3且lapse_ratio≤1.0→"高价值忠诚客"；③lapse_ratio>2.0→"沉睡唤醒客"；④aov≥80且n_eff≥2且主购类目∈{出行,家居}→"大件决策客"；⑤n_eff≥6且consumable_share≥0.5→"高频囤货客"；⑥注册距基准日<120天且主购类目∈{消耗品,喂养,洗护}→"新手妈妈客"；⑦aov<40且n_eff≥3且consumable_share≥0.5→"价格敏感客"；⑧其余→"常规活跃客"', '优先级即判定顺序，不得跳步；n_eff=0客户lapse_ratio为空，不参与②③判定'],
 ['PI-07', '边界值', 'lapse_ratio=1.0满足"≤1.0"条件；lapse_ratio=2.0不满足">2.0"，归入后续判定；consumable_share=0.5满足"≥0.5"；金额阈值含等号（≥300、≥80、<40）', '边界值按字面包含关系执行'],
 ['PI-08', '分布统计口径', '画像占比分母=客户总数1,800；渠道×画像交叉表中渠道内占比分母=该渠道客户数；人均指标分母=该画像客户数（aov/cons_share仅对n_eff>0客户计算）', '所有占比必须标注分母'],
 ['PI-09', '数据质量', '无有效订单客户的main_cat/aov/lapse_ratio/consumable_share记"—"或0；客诉计数含全部客诉类型；订单币种已统一折算USD', '缺失值不得用0冒充真实值'],
]
style_sheet(ws, hdr, rules, [10, 18, 95, 32],
            '棉朵BloomBaby · 双11客户画像项目 · 附件04 画像分群规则（PI-01~09）',
            notes=['说明：本规则为画像判定的唯一口径；画像优先级按PI-06自上而下执行，命中即止；所有特征字段定义见下方"特征字段定义"表。'])
ws2 = wb.create_sheet('特征字段定义')
hdr2 = ['特征字段', '计算公式/口径', '数据来源']
feats = [
 ['n_orders', '客户全部订单笔数（含已退款/退货中）', '附件02'],
 ['n_eff', '有效订单数（状态=已完成）', '附件02'],
 ['n_bad', '非有效订单数（已退款+退货中）', '附件02'],
 ['return_rate', 'n_bad÷n_orders，四舍五入4位小数', '附件02'],
 ['first_order / last_order', '首/末次有效订单日期', '附件02'],
 ['recency_days', '基准日−末次有效订单日期（天）', '附件02'],
 ['m_lifetime', '全部有效订单实付金额合计(USD)', '附件02'],
 ['m_365d', '近365天有效订单实付金额合计(USD)', '附件02'],
 ['aov', 'm_lifetime÷n_eff，保留2位小数', '计算字段'],
 ['freq_365d', '近365天有效订单数', '附件02'],
 ['main_cat', '有效订单实付金额最高的一级类目', '附件02+附件05'],
 ['cycle_days', '主购类目的复购周期天数（附件05）', '附件05'],
 ['lapse_ratio', 'recency_days÷cycle_days，保留3位小数', '计算字段'],
 ['consumable_share', '消耗品+洗护实付金额占比，保留4位小数', '附件02'],
 ['n_complaints', '附件03中该客户客诉工单数', '附件03'],
 ['reg_days', '基准日−注册日期（天）', '附件01'],
 ['persona', 'PI-06画像标签', '计算字段'],
]
style_sheet(ws2, hdr2, feats, [20, 62, 14], '棉朵BloomBaby · 特征字段定义表')
ws3 = wb.create_sheet('画像定义')
hdr3 = ['画像标签', '判定条件（PI-06）', '画像解读与双11运营建议']
persona_defs = [
 ['未转化客户', 'n_eff=0（注册但无有效订单）', '注册未产生有效消费：检查首购漏斗与新客礼包触达，双11以低门槛首单券激活'],
 ['高价值忠诚客', 'm_lifetime≥$300 且 n_eff≥3 且 lapse_ratio≤1.0', '高消费+在复购周期内：双11主推高客单套装与新品优先购，专属客服通道'],
 ['沉睡唤醒客', 'lapse_ratio>2.0（超过2倍复购周期未购）', '流失风险高：大额唤醒券+召回短信/邮件，优先消耗品囤货装'],
 ['大件决策客', 'aov≥$80 且 n_eff≥2 且主购类目∈{出行,家居}', '高客单决策型：双11大件满减/以旧换新/分期方案，内容种草+对比测评'],
 ['高频囤货客', 'n_eff≥6 且 consumable_share≥0.5', '消耗品高频复购：囤货装折扣+订阅制+爆款纸尿裤/湿巾组合'],
 ['新手妈妈客', '注册<120天 且主购类目∈{消耗品,喂养,洗护}', '新生儿家庭：新手礼包+喂养/洗护组合推荐+月龄成长关怀内容'],
 ['价格敏感客', 'aov<$40 且 n_eff≥3 且 consumable_share≥0.5', '低客单高频：小额券+凑单满减+引流款组合，控制折扣深度'],
 ['常规活跃客', '以上均不命中', '中等活跃：常规品宣+复购提醒+类目扩展推荐'],
]
style_sheet(ws3, hdr3, persona_defs, [14, 52, 62], '棉朵BloomBaby · 八类客户画像定义（PI-06）')
wb.save(os.path.join(ATT, '附件04_画像分群规则.xlsx'))

# ---------- 附件05 SKU主数据与品类周期 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU主数据'
hdr = ['SKU编码', '商品名称', '一级类目', '二级类目', '采购成本USD', '建议零售价USD']
data = [[m[0], m[1], m[2], m[3], m[4], m[5]] for m in M.SKU_META]
style_sheet(ws, hdr, data, [11, 24, 9, 10, 13, 15],
            '棉朵BloomBaby · 附件05 SKU主数据（2025-10-31快照）')
ws2 = wb.create_sheet('品类复购周期基准')
hdr2 = ['一级类目', '复购周期天数', '口径说明']
cyc = [
 ['消耗品', 30, '纸尿裤/湿巾等高频消耗品，月度复购'],
 ['喂养', 120, '奶瓶/辅食器具/水具，季度级复购'],
 ['家居', 240, '床品/床垫/护栏等耐用品，约8个月'],
 ['洗护', 90, '洗发沐浴/护肤，季度级复购'],
 ['玩具', 180, '益智/感统玩具，约半年'],
 ['出行', 365, '婴儿车/安全座椅/背带，大件年购'],
 ['健康', 365, '监测仪器，年购'],
 ['服饰', 180, '季节性服饰，约半年'],
]
style_sheet(ws2, hdr2, cyc, [10, 14, 50],
            '棉朵BloomBaby · 品类复购周期基准表（PI-03引用）',
            notes=['说明：复购周期为品类中位复购间隔，供沉睡比计算；客户主购类目按PI-03确定。'])
wb.save(os.path.join(ATT, '附件05_SKU主数据与品类复购周期.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户画像明细'
hdr = ['客户ID', '注册日期', '注册渠道', '国家', '总订单数', '有效订单数', '退货率',
       '首单日期', '末单日期', '沉睡天数', '主购类目', '复购周期天', '沉睡比',
       '近365天订单数', '近365天消费USD', '历史累计消费USD', '客单价USD',
       '消耗品类目占比', '客诉次数', '注册距基准日天数', '客户画像']
data = []
for r in ROWS:
    data.append([r['cust_id'], r['register'], r['channel'], r['country'], r['n_orders'], r['n_eff'],
                 r['return_rate'], r['first_order'] or '—', r['last_order'] or '—',
                 r['recency'] if r['recency'] is not None else '—', r['main_cat'], r['cycle'],
                 r['lapse_ratio'], r['freq365'], r['m365'], r['m_life'], r['aov'],
                 r['cons_share'], r['n_complaints'], r['reg_days'], r['persona']])
style_sheet(ws, hdr, data, [10, 11, 20, 8, 9, 10, 8, 11, 11, 9, 9, 10, 8, 10, 13, 14, 10, 14, 8, 14, 12],
            f'棉朵BloomBaby · 客户画像明细（基准日2025-11-01，客户全量{TOTAL}名）',
            notes=['口径：全部特征字段按附件04 PI-01~05计算；画像标签按PI-06优先级判定；无有效订单客户相关字段记"—"。'], freeze=4)

ws2 = wb.create_sheet('画像分布与画像卡')
hdr2 = ['客户画像', '客户数', '占比(分母=1,800)', '人均累计消费USD', '人均客单价USD', '人均消耗品占比', 'Top主购类目', 'Top注册渠道', '人均客诉数']
data2 = []
for p in PERSONAS:
    s = P_STATS[p]
    data2.append([p, s['n'], f"{s['n']}/{TOTAL}={s['pct']}%", s['avg_mlife'], s['avg_aov'],
                  s['avg_cons'], s['top_cat'], s['top_ch'], s['avg_complaints']])
data2.append(['合计', TOTAL, '100.0%', '', '', '', '', '', ''])
style_sheet(ws2, hdr2, data2, [14, 9, 18, 16, 14, 16, 12, 20, 12],
            '棉朵BloomBaby · 画像分布与画像卡汇总')

ws3 = wb.create_sheet('渠道×画像交叉')
channels = sorted(CH_TOT.keys(), key=lambda c: -CH_TOT[c])
hdr3 = ['注册渠道', '渠道客户数'] + PERSONAS
for p in PERSONAS:
    pass
data3 = []
for ch in channels:
    row = [ch, CH_TOT[ch]] + [CH[ch].get(p, 0) for p in PERSONAS]
    data3.append(row)
data3.append(['合计', TOTAL] + [P_DIST.get(p, 0) for p in PERSONAS])
style_sheet(ws3, hdr3, data3, [20, 10] + [9] * 8,
            '棉朵BloomBaby · 渠道×画像交叉分布（行内占比=该画像数÷渠道客户数）')

ws4 = wb.create_sheet('口径说明')
notes4 = [
 '1. 数据基准日2025-11-01；订单窗口=全部历史订单（2024-08-03~2025-10-31）；近365天=2024-11-01~2025-10-31。',
 '2. 有效订单=状态"已完成"；"已退款""退货中"计入总订单数与退货率分子，不计入有效订单数与消费金额。',
 '3. 主购类目=有效订单实付金额占比最高的一级类目；复购周期按附件05品类基准；lapse_ratio=沉睡天数÷复购周期。',
 '4. consumable_share=（消耗品+洗护）有效订单实付金额÷全部有效订单实付金额；aov=累计消费÷有效订单数。',
 '5. 画像判定按PI-06优先级顺序执行，命中即止；n_eff=0客户不参与②③判定，直接归"未转化客户"。',
 '6. 画像占比分母=客户总数1,800；渠道内占比分母=该渠道客户数；人均aov/cons_share仅对n_eff>0客户计算。',
 '7. 本表为画像工程产出：特征字段可由附件01-05独立复算；画像标签为双11营销分层输入。',
]
for i, n in enumerate(notes4, 1):
    ws4.cell(i, 1, n).alignment = WRAP
ws4.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '双11客户画像分群报告.xlsx'))

# ---------- derived.json ----------
json.dump(dict(rows=ROWS, persona_dist=dict(P_DIST), persona_stats=P_STATS,
               channel_cross={ch: dict(CH[ch]) for ch in channels},
               channel_tot=dict(CH_TOT), total=TOTAL,
               orders=len(D['orders']), complaints=len(D['complaints'])),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('attachments:', len(os.listdir(ATT)), 'deliverable written')
print('persona dist:', dict(P_DIST))
print('total:', TOTAL)
