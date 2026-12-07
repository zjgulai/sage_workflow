#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056325848305459 · 客户流失预警与召回工作流/构建客户流失特征
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由 wave08_master 引擎实际计算，保证可复算。
"""
import json, os, sys
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave08'))
import wave08_master as M

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = M.build()
CC = D['complaints_count']
ASOF = M.BASE_DATE

# ============ 逐客户特征（2025-11-01 基准） ============
def avg_interval(os_):
    eff = sorted(date.fromisoformat(o['date']) for o in M.effective_orders(os_))
    if len(eff) < 2: return None
    gaps = [(eff[i+1]-eff[i]).days for i in range(len(eff)-1)]
    return round(sum(gaps)/len(gaps), 1)

def risk_score_ch06(feat, complaints_by_cust, lapse_ratio):
    """CH-06 风险评分（第三轮口径切换）：沉睡度输入=特征字段定义「lapse_ratio 保留3位小数」的
    舍入后字段值，而非 recency_days÷cycle_days 未舍入原始比值；其余分量与 M.risk_score 一致。"""
    ratio = lapse_ratio if lapse_ratio is not None else 0.0
    r = min(ratio / M.CHURN_MULT, 1.0) * 100
    f = max(0.0, 1 - feat['freq_365d'] / 6.0) * 100
    m = feat['m_365d']
    msc = 100 if m < 50 else (70 if m < 200 else (40 if m < 600 else 15))
    ncomp = complaints_by_cust.get(feat['cust_id'], 0)
    c = min(ncomp * 30 + feat['return_rate'] * 80, 100)
    raw = 0.35 * r + 0.25 * f + 0.20 * msc + 0.20 * c
    score = int(raw + 0.5)
    return score, dict(r=round(r,1), f=round(f,1), m=msc, c=round(c,1))

ROWS = []
for c in D['customers']:
    os_ = [o for o in D['orders'] if o['cust_id'] == c['id'] and o['date'] < '2025-11-01']
    f = M.churn_eval(c, os_, ASOF)
    lab, ratio = M.churn_label(f, ASOF)
    lapse_ratio = round(f['recency_days'] / f['cycle_days'], 3) if f['cycle_days'] and f['recency_days'] is not None else None
    score, comp = risk_score_ch06(f, CC, lapse_ratio) if f['n_eff'] > 0 else (None, None)
    cps = [cp for cp in D['complaints'] if cp['cust_id'] == c['id']]
    last_cp = max((cp['date'] for cp in cps), default=None)
    ROWS.append(dict(
        cust_id=c['id'], register=c['register'], channel=c['channel'], country=c['country'],
        n_orders=f['n_orders'], n_eff=f['n_eff'], n_bad=f['n_bad'], return_rate=f['return_rate'],
        first_order=f['first_order'], last_order=f['last_order'], recency=f['recency_days'],
        main_cat=f['main_cat'], cycle=f['cycle_days'], lapse_ratio=lapse_ratio,
        freq365=f['freq_365d'], m365=f['m_365d'], m_life=f['m_lifetime'], aov=f['aov'],
        avg_int=avg_interval(os_), n_complaints=len(cps), last_complaint=last_cp,
        label=lab, risk=score, risk_comp=comp))

LABEL_ORDER = ['活跃','流跃观察' ,'流失预警','流失','单次流失','新客观察期','无有效订单']
from collections import Counter
LABEL_DIST = Counter(r['label'] for r in ROWS)
ELIGIBLE = [r for r in ROWS if r['label'] in ('流失','流失预警','单次流失')]
RISK_DIST = Counter()
for r in ROWS:
    if r['risk'] is None: RISK_DIST['—'] += 1
    elif r['risk'] >= 70: RISK_DIST['高(≥70)'] += 1
    elif r['risk'] >= 40: RISK_DIST['中(40-69)'] += 1
    else: RISK_DIST['低(<40)'] += 1

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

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
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(freeze, 1)

# ---------- 附件01 客户主数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
hdr = ['客户ID', '注册日期', '注册渠道', '国家/站点', '注册距基准日天数']
data = []
for c in D['customers']:
    days = (ASOF - date.fromisoformat(c['register'])).days
    data.append([c['id'], c['register'], c['channel'], c['country'], days])
style_sheet(ws, hdr, data, [10, 12, 22, 10, 16],
 '棉朵BloomBaby · 客户流失特征建设项目 · 附件01 客户主数据（基准日2025-11-01）',
 notes=['口径说明：①客户ID为跨渠道去重唯一键（邮箱/手机号哈希合并）；②注册渠道=首次成交归属渠道；③国家/站点取客户最近一次订单归属国；④本表不含任何行为指标，行为特征须由附件02订单明细与附件03客诉记录计算。'])
wb.save(os.path.join(ATT, '附件01_客户主数据.xlsx'))

# ---------- 附件02 订单明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单ID', '客户ID', '下单日期', '渠道', '国家/站点', 'SKU编码', '一级类目', '数量', '商品金额USD', '优惠券抵扣USD', '实付金额USD', '订单状态', '是否使用召回券']
data = []
for o in D['orders']:
    data.append([o['order_id'], o['cust_id'], o['date'], o['channel'], o['country'], o['sku'], o['cat'],
                 o['qty'], o['amount'], o['coupon_discount'], o['pay_amount'], o['status'], o['coupon']])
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

# ---------- 附件04 流失判定与特征口径规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
hdr = ['规则编号', '规则名称', '判定/计算口径', '适用说明']
rules = [
 ['CH-01', '有效订单口径', '订单状态="已完成"计为有效订单；"已退款""退货中"不计入有效订单数与消费金额，但计入总订单数与退货率分子', '全部特征计算的基础口径'],
 ['CH-02', '统计窗口', '特征基准日=2025-11-01；订单取下单日期<2025-11-01的全部记录；"近365天"=下单日期距基准日≤365天（2024-11-01~2025-10-31）', '历史指标与窗口指标并存'],
 ['CH-03', '主购类目与复购周期', '主购类目=有效订单实付金额(GMV)占比最高的一级类目；复购周期天数按附件05类目基准表取值', '占比相同时取最近一次有效订单类目'],
 ['CH-04', '沉睡天数与沉睡比', '沉睡天数=基准日−最近一次有效订单日期（天）；沉睡比=沉睡天数÷主购类目复购周期', '无有效订单客户沉睡天数为空'],
 ['CH-05', '客户标签判定', '①注册距基准日<120天→"新客观察期"；②无有效订单→"无有效订单"；③沉睡比≤1.0→"活跃"；④1.0<沉睡比≤2.0→"流失预警"；⑤沉睡比>2.0且有效订单≥2→"流失"；⑥沉睡比>2.0且有效订单=1→"单次流失"。判定顺序：①→②→③~⑥', '边界值：沉睡比=1.0归"活跃"，=2.0归"流失预警"'],
 ['CH-06', '流失风险评分', '仅对有有效订单客户计算，0-100分（无有效订单客户不评分，记"—"）：风险分=0.35×沉睡度+0.25×频次+0.20×金额+0.20×体验。沉睡度=min(沉睡比÷2.0,1)×100；频次=max(0,1−近365天有效订单数÷6)×100；金额=m_365d<50→100，50~200→70，200~600→40，≥600→15；体验=min(客诉次数×30+退货率×80,100)。退货率=（已退款+退货中）÷总订单数', '四舍五入取整'],
 ['CH-07', '风险等级', '风险分≥70→高风险；40~69→中风险；<40→低风险', '召回优先级参考'],
]
style_sheet(ws, hdr, rules, [10, 16, 90, 30],
 '棉朵BloomBaby · 客户流失特征建设项目 · 附件04 流失判定与特征口径规则',
 notes=['说明：本规则为特征工程的唯一判定口径；所有特征字段定义见附件05参数表与交付物字段说明；标签边界按CH-05顺序判定，不得跳步。'])
ws2 = wb.create_sheet('特征字段定义')
hdr2 = ['特征字段', '计算公式/口径', '数据来源']
feats = [
 ['n_orders', '客户全部订单笔数（含已退款/退货中）', '附件02'],
 ['n_eff', '有效订单数（状态=已完成）', '附件02'],
 ['n_bad', '非有效订单数（已退款+退货中）', '附件02'],
 ['return_rate', 'n_bad÷n_orders，四舍五入4位小数', '附件02'],
 ['first_order / last_order', '首/末次有效订单日期', '附件02'],
 ['recency_days', '基准日−末次有效订单日期（天）', '附件02'],
 ['main_cat', '有效订单实付金额最高的一级类目', '附件02+附件05'],
 ['cycle_days', '主购类目的复购周期天数（附件05）', '附件05'],
 ['lapse_ratio', 'recency_days÷cycle_days，保留3位小数', '计算字段'],
 ['freq_365d', '近365天有效订单数', '附件02'],
 ['m_365d', '近365天有效订单实付金额合计(USD)', '附件02'],
 ['m_lifetime', '全部有效订单实付金额合计(USD)', '附件02'],
 ['aov', 'm_lifetime÷n_eff，保留2位小数', '计算字段'],
 ['avg_interval_days', '相邻有效订单间隔天数均值（n_eff≥2时计算）', '附件02'],
 ['n_complaints', '附件03中该客户客诉工单数', '附件03'],
 ['last_complaint', '最近一次客诉日期', '附件03'],
 ['label', 'CH-05标签', '计算字段'],
 ['risk_score', 'CH-06风险评分', '计算字段'],
]
style_sheet(ws2, hdr2, feats, [20, 60, 14],
 '棉朵BloomBaby · 特征字段定义表')
wb.save(os.path.join(ATT, '附件04_流失判定与特征口径规则.xlsx'))

# ---------- 附件05 SKU主数据与品类复购周期 ----------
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
 '棉朵BloomBaby · 品类复购周期基准表（CH-03引用）',
 notes=['说明：复购周期为品类中位复购间隔，供沉睡比计算；客户主购类目按CH-03确定。'])
wb.save(os.path.join(ATT, '附件05_SKU主数据与品类复购周期.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '流失特征明细'
hdr = ['客户ID', '注册日期', '注册渠道', '国家', '总订单数', '有效订单数', '退款/退货单数', '退货率',
       '首单日期', '末单日期', '沉睡天数', '主购类目', '复购周期天', '沉睡比',
       '近365天订单数', '近365天消费USD', '历史累计消费USD', '客单价USD', '平均复购间隔天',
       '客诉次数', '最近客诉日期', '流失标签', '风险评分', '风险等级']
data = []
for r in ROWS:
    lvl = '—' if r['risk'] is None else ('高' if r['risk']>=70 else ('中' if r['risk']>=40 else '低'))
    data.append([r['cust_id'], r['register'], r['channel'], r['country'], r['n_orders'], r['n_eff'],
                 r['n_bad'], r['return_rate'], r['first_order'] or '—', r['last_order'] or '—',
                 r['recency'] if r['recency'] is not None else '—', r['main_cat'] or '—',
                 r['cycle'] if r['cycle'] else '—', r['lapse_ratio'] if r['lapse_ratio'] is not None else '—',
                 r['freq365'], r['m365'], r['m_life'], r['aov'],
                 r['avg_int'] if r['avg_int'] is not None else '—',
                 r['n_complaints'], r['last_complaint'] or '—', r['label'],
                 r['risk'] if r['risk'] is not None else '—', lvl])
style_sheet(ws, hdr, data, [10,11,20,8,9,10,11,8,11,11,9,9,10,8,10,13,14,10,12,8,12,9,11,9,8],
 '棉朵BloomBaby · 客户流失特征表（基准日2025-11-01，客户全量1,800名）',
 notes=['口径：全部字段按附件04 CH-01~07 计算；沉睡比>2.0为流失判定区；风险评分仅对有有效订单客户计算；平均复购间隔需有效订单≥2笔。'], freeze=4)
ws2 = wb.create_sheet('标签与风险分布')
hdr2 = ['统计项', '数值', '占比(分母=1,800)']
data2 = []
for lab in ['活跃','流失预警','流失','单次流失','新客观察期','无有效订单']:
    n = LABEL_DIST.get(lab, 0)
    data2.append([f'标签-{lab}', n, f'{n}/1800={n/1800*100:.1f}%'])
data2.append(['召回候选合计(预警+流失+单次流失)', len(ELIGIBLE), f'{len(ELIGIBLE)}/1800={len(ELIGIBLE)/1800*100:.1f}%'])
for k in ['高(≥70)','中(40-69)','低(<40)','—']:
    n = RISK_DIST.get(k,0)
    data2.append([f'风险等级-{k}', n, f'{n}/1800={n/1800*100:.1f}%' if k!='—' else '无有效订单客户不评分'])
# 标签×风险交叉
for lab in ['流失预警','流失','单次流失']:
    sub = [r for r in ROWS if r['label']==lab]
    hi = sum(1 for r in sub if r['risk'] and r['risk']>=70)
    mid = sum(1 for r in sub if r['risk'] and 40<=r['risk']<70)
    lo = sum(1 for r in sub if r['risk'] is not None and r['risk']<40)
    data2.append([f'{lab}-高风险数', hi, f'占该标签{hi}/{len(sub)}={hi/len(sub)*100:.1f}%'])
    data2.append([f'{lab}-中风险数', mid, f'占该标签{mid}/{len(sub)}={mid/len(sub)*100:.1f}%'])
    data2.append([f'{lab}-低风险数', lo, f'占该标签{lo}/{len(sub)}={lo/len(sub)*100:.1f}%'])
style_sheet(ws2, hdr2, data2, [30, 10, 30],
 '棉朵BloomBaby · 客户流失特征表 · 标签与风险分布汇总')
ws3 = wb.create_sheet('口径说明')
notes3 = [
 '1. 数据基准日2025-11-01；订单窗口=全部历史订单（2024-08~2025-10）；近365天=2024-11-02~2025-10-31。',
 '2. 有效订单=状态"已完成"；"已退款""退货中"计入总订单数与退货率分子，不计入有效订单数与消费金额。',
 '3. 主购类目=有效订单实付金额占比最高的一级类目；复购周期按附件05品类基准。',
 '4. 标签判定顺序：新客观察期(注册<120天)→无有效订单→活跃(沉睡比≤1.0)→流失预警(≤2.0)→流失/单次流失(>2.0)。',
 '5. 风险评分=0.35×沉睡度+0.25×频次+0.20×金额+0.20×体验，仅对有有效订单客户计算，四舍五入取整；沉睡度=min(沉睡比÷2,1)×100，沉睡比按上表保留3位小数字段值代入。',
 '6. 本表为特征工程产出：特征字段可由附件01-05独立复算；标签与风险等级为下游召回分层输入。',
]
for i, n in enumerate(notes3, 1):
    ws3.cell(i, 1, n).alignment = WRAP
ws3.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '客户流失特征表.xlsx'))

# ---------- derived.json ----------
json.dump(dict(rows=ROWS, label_dist=dict(LABEL_DIST), risk_dist=dict(RISK_DIST),
               eligible=len(ELIGIBLE), total=len(ROWS),
               orders=len(D['orders']), complaints=len(D['complaints'])),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('attachments:', len(os.listdir(ATT)), 'deliverable written')
print('label dist:', dict(LABEL_DIST))
print('risk dist:', dict(RISK_DIST), 'eligible:', len(ELIGIBLE))
