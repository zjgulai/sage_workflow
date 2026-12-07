#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057424440364843 · 客户分层与画像工作流/构建客户特征画像
场景：客户×宝宝月龄阶段二维画像（月龄推断+价值分层）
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
AGE_NAME = {'A': '0-6月', 'B': '7-12月', 'C': '1-3岁', 'D': '3-6岁'}
V_NAME = {'高价值': '高价值', '中价值': '中价值', '普通价值': '普通价值', '未转化': '未转化'}

# ============ 特征与推断（AI-01~06 口径） ============
def infer_age(os_):
    """AI-04：最近6笔有效订单按笔数投票；平局取最近一笔订单月龄段；n_eff=0→未购"""
    eff = sorted(M.effective_orders(os_), key=lambda o: o['date'], reverse=True)
    if not eff:
        return '未购', 0, 0.0, '—', Counter()
    win = eff[:6]
    votes = Counter(W.SKU_AGE[o['sku']] for o in win)
    mx = max(votes.values())
    tied = [k for k, v in votes.items() if v == mx]
    if len(tied) == 1:
        stage = tied[0]
    else:
        stage = W.SKU_AGE[win[0]['sku']]  # 平局取最近一笔订单月龄段
    conf = round(mx / len(win), 2)
    # 置信度等级 AI-05
    if len(eff) < 3:
        lvl = '样本不足'
    elif conf >= 0.67:
        lvl = '高'
    elif conf >= 0.34:
        lvl = '中'
    else:
        lvl = '低'
    return stage, len(win), conf, lvl, votes

def value_tier(m_life, n_eff):
    if n_eff == 0: return '未转化'
    if m_life >= 250: return '高价值'
    if m_life >= 100: return '中价值'
    return '普通价值'

ROWS = []
for c in D['customers']:
    os_ = [o for o in D['orders'] if o['cust_id'] == c['id'] and o['date'] < '2025-11-01']
    f = M.churn_eval(c, os_, ASOF)
    eff = M.effective_orders(os_)
    stage, win_n, conf, lvl, votes = infer_age(os_)
    vt = value_tier(f['m_lifetime'], f['n_eff'])
    # 首购月龄段与月龄变化
    first_eff = min(eff, key=lambda o: o['date']) if eff else None
    first_stage = W.SKU_AGE[first_eff['sku']] if first_eff else '—'
    if stage == '未购' or first_stage == '—':
        migration = '—'
    else:
        order_idx = {'A': 0, 'B': 1, 'C': 2, 'D': 3}
        migration = '月龄升级' if order_idx[stage] > order_idx[first_stage] else (
            '月龄回流' if order_idx[stage] < order_idx[first_stage] else '月龄稳定')
    label = f'{stage}段-{vt}' if stage != '未购' else '未购-未转化'
    ROWS.append(dict(
        cust_id=c['id'], register=c['register'], channel=c['channel'], country=c['country'],
        n_eff=f['n_eff'], m_life=f['m_lifetime'], m365=f['m_365d'], aov=f['aov'],
        win_n=win_n, votes={k: votes.get(k, 0) for k in 'ABCD'},
        stage=stage, conf=conf, conf_lvl=lvl,
        first_stage=first_stage, migration=migration,
        value=vt, label=label, n_complaints=CC.get(c['id'], 0)))

STAGE_DIST = Counter(r['stage'] for r in ROWS)
VALUE_DIST = Counter(r['value'] for r in ROWS)
MIG_DIST = Counter(r['migration'] for r in ROWS)
# 二维矩阵
MATRIX = defaultdict(Counter)
for r in ROWS:
    MATRIX[r['stage']][r['value']] += 1
STAGES = ['A', 'B', 'C', 'D', '未购']
VALUES = ['高价值', '中价值', '普通价值', '未转化']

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
            '棉朵BloomBaby · 客户月龄画像项目 · 附件01 客户主数据（基准日2025-11-01）',
            notes=['口径说明：①客户ID为跨渠道去重唯一键；②注册渠道=首次成交归属渠道；③国家/站点取客户最近一次订单归属国；④本表不含任何行为指标，月龄与价值特征须由附件02订单明细计算。'])
wb.save(os.path.join(ATT, '附件01_客户主数据.xlsx'))

# ---------- 附件02 订单明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '订单明细'
hdr = ['订单ID', '客户ID', '下单日期', '渠道', '国家/站点', 'SKU编码', '一级类目', '数量', '商品金额USD', '优惠券抵扣USD', '实付金额USD', '订单状态', '是否使用召回券']
data = [[o['order_id'], o['cust_id'], o['date'], o['channel'], o['country'], o['sku'], o['cat'],
         o['qty'], o['amount'], o['coupon_discount'], o['pay_amount'], o['status'], o['coupon']]
        for o in D['orders']]
style_sheet(ws, hdr, data, [11, 10, 12, 20, 10, 11, 9, 7, 12, 14, 12, 10, 14],
            f'棉朵BloomBaby · 附件02 订单明细（{min(o["date"] for o in D["orders"])} ~ {max(o["date"] for o in D["orders"])}，全量{len(D["orders"])}笔）',
            notes=['口径说明：①金额单位USD（已按2025-10汇率折算）；②商品金额=SKU标价×数量（券前）；③实付金额=商品金额−优惠券抵扣；④订单状态：已完成/已退款/退货中；⑤SKU月龄适用段映射见附件03。'])
wb.save(os.path.join(ATT, '附件02_订单明细.xlsx'))

# ---------- 附件03 SKU月龄适用段映射 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU月龄映射'
hdr = ['SKU编码', '商品名称', '一级类目', '二级类目', '月龄段代码', '月龄段名称', '主适用月龄段说明']
age_note = {
 'A': '新生儿期高频刚需：NB纸尿裤/新生儿提篮/防惊跳睡袋/护臀膏/小规格奶瓶/婴儿洗护',
 'B': '婴儿期过渡期：拉拉裤/大规格奶瓶/辅食机/吸管杯/恒温水壶/湿巾',
 'C': '幼儿期大件与家居：床品/床垫/护栏/睡袋/积木/感统球/婴儿车/安全座椅/背带',
 'D': '学龄前延展：节日款积木/额温枪/加厚连体睡衣',
}
data = []
for m in M.SKU_META:
    code = m[0]
    st = W.SKU_AGE[code]
    data.append([code, m[1], m[2], m[3], st, AGE_NAME[st], age_note[st]])
style_sheet(ws, hdr, data, [11, 24, 9, 10, 10, 10, 60],
            '棉朵BloomBaby · 附件03 SKU月龄适用段映射表（26个SKU，画像口径）',
            notes=['口径说明：①每个SKU映射唯一"主适用月龄段"，用于客户月龄推断投票；②月龄段为画像分析口径，不代表商品适用年龄的全部范围；③月龄段定义：A=0-6月、B=7-12月、C=1-3岁、D=3-6岁。'])
wb.save(os.path.join(ATT, '附件03_SKU月龄适用段映射表.xlsx'))

# ---------- 附件04 月龄推断与画像规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '推断规则'
hdr = ['规则编号', '规则名称', '判定/计算口径', '适用说明']
rules = [
 ['AI-01', '有效订单口径', '订单状态="已完成"计为有效订单；"已退款""退货中"不计入有效订单数与消费金额，但计入总订单数与退货率分子', '全部特征计算的基础口径'],
 ['AI-02', '统计窗口', '特征基准日=2025-11-01；订单取下单日期<2025-11-01的全部记录；"近365天"=下单日期距基准日≤365天', '历史指标与窗口指标并存'],
 ['AI-03', '月龄段定义', 'A=0-6月（新生儿）、B=7-12月（婴儿）、C=1-3岁（幼儿）、D=3-6岁（学龄前）；SKU→月龄段映射以附件03为唯一依据', '画像口径，非商品适用年龄说明'],
 ['AI-04', '月龄段推断', '取客户最近6笔有效订单（不足6笔取全部），按订单笔数统计各月龄段出现次数（每笔订单计1票，不论金额/件数）；月龄段=票数最高者；票数并列时取统计窗口内最近一笔订单对应的月龄段；n_eff=0→"未购"', '推断窗口=min(n_eff,6)笔订单'],
 ['AI-05', '置信度与等级', '置信度=众数段票数÷统计窗口订单数（min(n_eff,6)），保留2位小数；置信度等级：n_eff=0→"—"；n_eff<3→"样本不足"；置信度≥0.67→"高"；0.34~0.66→"中"；<0.34→"低"', '单票/双票客户置信度参考性弱，强制样本不足'],
 ['AI-06', '价值层级', 'm_lifetime=全部有效订单实付金额合计(USD)；n_eff=0→"未转化"；m_lifetime≥250→"高价值"；100~250→"中价值"；<100→"普通价值"', '金额阈值含等号（≥250、≥100）'],
 ['AI-07', '首购月龄段与月龄变化', '首购月龄段=首笔有效订单SKU的月龄段；月龄变化=当前推断月龄段与首购月龄段比较：段序号更大→"月龄升级"、相同→"月龄稳定"、更小→"月龄回流"；未购或无首购→"—"', '段序号A=0,B=1,C=2,D=3'],
 ['AI-08', '分布统计口径', '月龄段/价值层级/二维分群占比分母=客户总数1,800；矩阵单元格占比分母可按行（月龄段）或列（价值层级）标注，须写明分母', '所有占比必须标注分母'],
]
style_sheet(ws, hdr, rules, [10, 18, 95, 32],
            '棉朵BloomBaby · 客户月龄画像项目 · 附件04 月龄推断与画像规则（AI-01~08）',
            notes=['说明：本规则为月龄画像的唯一口径；处理顺序=AI-01/02特征计算→AI-04月龄推断→AI-05置信度→AI-06价值层级→AI-07月龄变化→AI-08分布统计，不得跳步。'])
wb.save(os.path.join(ATT, '附件04_月龄推断与画像规则.xlsx'))

# ---------- 附件05 客诉与售后 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客诉记录'
hdr = ['客诉编号', '客户ID', '客诉日期', '渠道', '问题类型', '关联订单ID', '处理状态']
data = [[cp['cid'], cp['cust_id'], cp['date'], cp['channel'], cp['type'], cp['order_id'], cp['status']] for cp in D['complaints']]
style_sheet(ws, hdr, data, [11, 10, 12, 20, 16, 13, 10],
            '棉朵BloomBaby · 附件05 客诉与售后记录（2025-08~2025-11）',
            notes=['口径说明：①本表为客服系统导出的客诉工单，按客诉日期归属；②同一客户可有多条客诉；③问题类型为受理分类；④处理状态取快照时点状态；⑤客诉数作为画像体验维度参考，不参与月龄推断。'])
wb.save(os.path.join(ATT, '附件05_客诉与售后记录.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户月龄画像明细'
hdr = ['客户ID', '注册日期', '注册渠道', '国家', '有效订单数', '历史累计消费USD', '近365天消费USD',
       '客单价USD', '统计窗口订单数', 'A段票数', 'B段票数', 'C段票数', 'D段票数',
       '推断月龄段', '月龄段名称', '置信度', '置信度等级', '首购月龄段', '月龄变化',
       '价值层级', '二维分群标签', '客诉次数']
data = []
for r in ROWS:
    data.append([r['cust_id'], r['register'], r['channel'], r['country'], r['n_eff'],
                 r['m_life'], r['m365'], r['aov'], r['win_n'],
                 r['votes']['A'], r['votes']['B'], r['votes']['C'], r['votes']['D'],
                 r['stage'], AGE_NAME.get(r['stage'], '未购'), r['conf'], r['conf_lvl'],
                 r['first_stage'], r['migration'], r['value'], r['label'], r['n_complaints']])
style_sheet(ws, hdr, data, [10, 11, 20, 8, 10, 14, 13, 10, 12, 9, 9, 9, 9, 11, 10, 8, 10, 10, 10, 14, 16, 8],
            f'棉朵BloomBaby · 客户月龄画像明细（基准日2025-11-01，客户全量{len(ROWS)}名）',
            notes=['口径：月龄推断按AI-04最近6笔有效订单投票；置信度按AI-05；价值层级按AI-06；月龄变化按AI-07；无有效订单客户相关字段记"未购/—"。'], freeze=4)

ws2 = wb.create_sheet('月龄段×价值层级矩阵')
hdr2 = ['月龄段', '月龄段名称'] + [f'{v}客户数' for v in VALUES] + ['月龄段合计', '月龄段占比(分母=1,800)']
data2 = []
for st in STAGES:
    row = [st, AGE_NAME.get(st, '未购')]
    for v in VALUES:
        row.append(MATRIX[st].get(v, 0))
    tot = sum(MATRIX[st].values())
    row += [tot, f'{tot}/{len(ROWS)}={tot / len(ROWS) * 100:.1f}%']
    data2.append(row)
data2.append(['合计', '—'] + [VALUE_DIST.get(v, 0) for v in VALUES] + [len(ROWS), '100.0%'])
style_sheet(ws2, hdr2, data2, [9, 10] + [11] * 4 + [11, 20],
            '棉朵BloomBaby · 月龄段×价值层级二维矩阵')

ws3 = wb.create_sheet('渠道×月龄段分布')
channels = sorted({r['channel'] for r in ROWS}, key=lambda c: -sum(1 for r in ROWS if r['channel'] == c))
hdr3 = ['注册渠道', '客户数', 'A段(0-6月)', 'B段(7-12月)', 'C段(1-3岁)', 'D段(3-6岁)', '未购']
data3 = []
for ch in channels:
    sub = [r for r in ROWS if r['channel'] == ch]
    row = [ch, len(sub)] + [sum(1 for r in sub if r['stage'] == s) for s in 'ABCD'] + [sum(1 for r in sub if r['stage'] == '未购')]
    data3.append(row)
data3.append(['合计', len(ROWS)] + [STAGE_DIST.get(s, 0) for s in 'ABCD'] + [STAGE_DIST.get('未购', 0)])
style_sheet(ws3, hdr3, data3, [20, 9, 11, 11, 10, 10, 8],
            '棉朵BloomBaby · 渠道×月龄段分布')

ws4 = wb.create_sheet('月龄变化分布')
hdr4 = ['月龄变化', '客户数', '占比(分母=1,800)']
data4 = [[k, MIG_DIST.get(k, 0), f"{MIG_DIST.get(k, 0)}/{len(ROWS)}={MIG_DIST.get(k, 0) / len(ROWS) * 100:.1f}%"]
         for k in ['月龄升级', '月龄稳定', '月龄回流', '—']]
style_sheet(ws4, hdr4, data4, [14, 9, 20], '棉朵BloomBaby · 月龄变化分布（首购月龄段 vs 当前推断月龄段）')

ws5 = wb.create_sheet('口径说明')
notes5 = [
 '1. 数据基准日2025-11-01；订单窗口=全部历史订单（2024-08-03~2025-10-31）；有效订单=状态"已完成"。',
 '2. 月龄段定义：A=0-6月、B=7-12月、C=1-3岁、D=3-6岁；SKU→月龄段映射以附件03为唯一依据（画像口径）。',
 '3. 月龄推断=最近6笔有效订单按笔数投票，平局取最近一笔订单月龄段；置信度=众数票数÷窗口订单数；n_eff<3置信度等级记"样本不足"。',
 '4. 价值层级按m_lifetime分档：≥$250高价值、$100~250中价值、<$100普通价值、n_eff=0未转化。',
 '5. 月龄变化=当前推断段与首购月龄段比较（段序号A=0,B=1,C=2,D=3）；未购客户记"—"。',
 '6. 二维分群标签=月龄段-价值层级；矩阵占比分母已在表内标注；全部指标可由附件01-05独立复算。',
]
for i, n in enumerate(notes5, 1):
    ws5.cell(i, 1, n).alignment = WRAP
ws5.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '客户月龄画像与价值分层表.xlsx'))

# ---------- derived.json ----------
json.dump(dict(rows=ROWS, stage_dist=dict(STAGE_DIST), value_dist=dict(VALUE_DIST),
               mig_dist=dict(MIG_DIST), matrix={k: dict(v) for k, v in MATRIX.items()},
               total=len(ROWS), orders=len(D['orders']), complaints=len(D['complaints'])),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('attachments:', len(os.listdir(ATT)), 'deliverable written')
print('stage:', dict(STAGE_DIST))
print('value:', dict(VALUE_DIST))
print('migration:', dict(MIG_DIST))
