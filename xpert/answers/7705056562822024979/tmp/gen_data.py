#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7705056562822024979 分类客户体验问题 — 10月CX问题分类
附件01 工单明细(本地时间导出,UTC-6 MELI)
附件02 商品评论明细(10月,全星级+无效星级噪声)
附件03 CX问题分类标准与归属矩阵(分类树/标签映射/关键词规则/部门映射/统计口径)
附件04 2025年9月分类基线(同口径聚合)
产出 derived_cls.json。
"""
import os, sys, json, datetime as dt
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave45_common as W
from openpyxl import Workbook

TID = '7705056562822024979'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
OUT = f'{BASE}/attachments'
os.makedirs(OUT, exist_ok=True)

u = W.load_universe()
OCT = (dt.date(2025, 10, 1), dt.date(2025, 10, 31))
SEP = (dt.date(2025, 9, 1), dt.date(2025, 9, 30))

DEPT_MAP = {
    ('物流配送', '配送时效'): '履约与物流中心', ('物流配送', '包裹异常'): '履约与物流中心',
    ('物流配送', '地址与派送'): '履约与物流中心',
    ('商品质量', '渗漏漏尿'): '商品与供应链中心', ('商品质量', '功能缺陷'): '商品与供应链中心',
    ('商品质量', '外观瑕疵'): '商品与供应链中心', ('商品质量', '安全合规'): '商品与供应链中心',
    ('商品质量', '与描述不符'): '品牌营销中心',
    ('退换货售后', '退货退款进度'): '售后客服部', ('退换货售后', '换货'): '售后客服部',
    ('退换货售后', '仅退款补偿'): '售后客服部', ('退换货售后', '售后政策咨询'): '售后客服部',
    ('商品咨询', '规格尺寸'): '商品运营部', ('商品咨询', '使用方法'): '商品运营部',
    ('商品咨询', '库存与补货'): '供应链中心', ('商品咨询', '产品对比'): '商品运营部',
    ('账号与支付', '登录与账号'): '平台账号与支付组', ('账号与支付', '支付与扣款'): '平台账号与支付组',
    ('账号与支付', '发票与凭证'): '财务法务部',
    ('促销与价格', '优惠券与活动'): '品牌营销中心', ('促销与价格', '价格异议'): '品牌营销中心',
    ('促销与价格', '会员与积分'): '品牌营销中心',
    ('其他', '其他'): 'CX运营组',
}
json.dump({f'{k[0]}|{k[1]}': v for k, v in DEPT_MAP.items()},
          open(f'{BASE}/tmp/dept_map.json', 'w'), ensure_ascii=False, indent=1)

def sheet(wb, name, title, headers, rows, notes=None):
    ws = wb.create_sheet(name)
    ws.append([title]); ws.append(headers)
    for r in rows:
        ws.append(r)
    if notes:
        ws.append([])
        for n in notes:
            ws.append(['说明', n])
    return ws

# ============ 附件01 工单明细（同任务A导出口径） ============
tk_rows = W.all_ticket_export_rows(u['tickets'])
win_lo, win_hi = '2025-09-28', '2025-11-03'
tk_exp = [r for r in tk_rows if win_lo <= str(r['创建时间'])[:10] <= win_hi]
tk_exp.sort(key=lambda r: r['工单号'])
print('附件01 tickets:', len(tk_exp))
COLS = ['工单号', '渠道', '创建时间', '问题分类_标签', '问题描述', 'SKU', '商品品类',
        '优先级', '状态', '来源', '是否测试单', '是否垃圾邮件']
wb = Workbook(write_only=True)
sheet(wb, '工单明细', '棉朵BloomBaby · 2025年10月客户体验问题分类 · 附件01 客服工单明细',
      COLS, [[r[c] for c in COLS] for r in tk_exp],
      notes=['本表按渠道本地时间导出：MercadoLibre渠道工单时间戳为墨西哥城时间(UTC-6)，其余渠道为UTC；统计10月问题须先统一换算UTC再按创建日期过滤至2025-10-01~10-31。',
             '问题分类_标签为客服系统原始标签（口径映射见附件03"工单标签映射"表）；问题描述为客户原话摘要。',
             '是否测试单/是否垃圾邮件为导出标记，有效工单须剔除。'])
wb.save(f'{OUT}/附件01_客服工单明细_2025年10月.xlsx')

# ============ 附件02 商品评论明细 ============
rv_all = []
for r in u['reviews']:
    rv_all.append({
        '评论ID': r['评论ID'], 'SKU': r['SKU'], '商品名称': r['商品名称'], '品类': r['品类'],
        '渠道': r['渠道'], '国家': r['国家'], '星级': r['星级'], '标题': r['标题'],
        '正文': r['正文'], '有用数': r['有用数'], '日期': r['日期'],
        '已验证购买': r['已验证购买'], '关联订单号': r['关联订单号']})
rv_rows = [r for r in rv_all if '2025-09-28' <= r['日期'] <= '2025-11-03']
rv_rows = [dict(r) for r in rv_rows]
rv_rows.sort(key=lambda r: r['评论ID'])
# 无效星级噪声 ~12条
import random
rng = random.Random(777)
for i in range(12):
    base = dict(rng.choice(rv_rows))
    base['评论ID'] = f'RVX{i+1:03d}'
    base['星级'] = rng.choice(['', '4星', 0, 6, '三', '10'])
    base['标题'] = '（星级缺失记录）'
    base['正文'] = ''
    rv_rows.append(base)
rv_rows.sort(key=lambda r: r['评论ID'])
print('附件02 reviews:', len(rv_rows))
RCOLS = ['评论ID', 'SKU', '商品名称', '品类', '渠道', '国家', '星级', '标题', '正文',
         '有用数', '日期', '已验证购买', '关联订单号']
wb = Workbook(write_only=True)
sheet(wb, '评论明细', '棉朵BloomBaby · 2025年10月客户体验问题分类 · 附件02 商品评论明细',
      RCOLS, [[r[c] for c in RCOLS] for r in rv_rows],
      notes=['星级为平台原始字段，取值应为1-5整数；非整数/越界/空值为无效样本不参与分类。',
             '日期为评论发布日期；统计10月问题评论须按日期过滤至2025-10-01~10-31且星级≤3。',
             '标题+正文合并作为问题判定文本；4-5星评论不属于"体验问题"反馈范围。'])
wb.save(f'{OUT}/附件02_商品评论明细_2025年10月.xlsx')

# ============ 附件03 分类标准与归属矩阵 ============
wb = Workbook(write_only=True)
# Sheet1 分类树+部门映射
ws = wb.create_sheet('分类标准')
ws.append(['棉朵BloomBaby · CX问题分类标准（2025-10月报适用）'])
ws.append(['说明', '三级分类用于问题颗粒度参考；统计输出按一级+二级分类（L1/L2，共7个L1、23个L2）。每个反馈只能归入一个L1/L2。'])
ws.append(['一级分类(L1)', '二级分类(L2)', '三级分类参考(L3)', '归属部门'])
l3map = {}
for l1, l2, l3, labels, kws in W.TAXONOMY:
    l3map.setdefault((l1, l2), []).append(l3)
for l1 in ['物流配送', '商品质量', '退换货售后', '商品咨询', '账号与支付', '促销与价格', '其他']:
    for l2 in sorted({k[1] for k in DEPT_MAP if k[0] == l1}):
        ws.append([l1, l2, '、'.join(l3map.get((l1, l2), ['—'])), DEPT_MAP[(l1, l2)]])
ws.append([])
ws.append(['归属部门说明', '履约与物流中心=妥投时效/包裹异常/末端派送；商品与供应链中心=产品质量与安全；品牌营销中心=详情页描述与促销价格；售后客服部=退换货与退款赔付；商品运营部=规格使用与选购咨询；供应链中心=库存补货计划；平台账号与支付组=登录支付；财务法务部=发票凭证；CX运营组=未分类兜底。'])

# Sheet2 工单标签映射
ws = wb.create_sheet('工单标签映射')
ws.append(['问题分类_标签', '一级分类(L1)', '二级分类(L2)', '说明'])
for lb in sorted(W.LABEL2L12):
    l1, l2 = W.LABEL2L12[lb]
    ws.append([lb, l1, l2, '标签无法映射的工单归入 其他-其他 并在备注说明'])
ws.append([])
ws.append(['说明', '工单分类=按"问题分类_标签"字段查本表映射；同一标签只对应一个L1/L2；标签缺失或未收录的归入 其他-其他。'])

# Sheet3 评论关键词规则
ws = wb.create_sheet('评论关键词规则')
ws.append(['序号', '一级分类(L1)', '二级分类(L2)', '关键词组（标题+正文任一命中即归入，按序号从上到下先命中先判定）'])
for i, (l12, kws) in enumerate(W.REVIEW_KW_RULES, 1):
    ws.append([i, l12[0], l12[1], '、'.join(kws)])
ws.append([])
ws.append(['说明', '评论分类=将"标题+正文"合并文本按本表序号顺序做子串匹配，先命中先归入对应L1/L2；全部未命中归入 其他-其他。'])

# Sheet4 统计口径
ws = wb.create_sheet('统计口径')
ws.append(['编号', '规则', '口径定义'])
for r in [
    ('C-001', '统计窗口', '2025-10-01至2025-10-31；工单创建时间先按渠道时区换算UTC（MercadoLibre=UTC-6+6h）再按日期过滤；评论按日期字段直接过滤。'),
    ('C-002', '有效工单', '剔除"是否测试单=是"与"是否垃圾邮件=是"的记录；时间戳异常不影响分类归属。'),
    ('C-003', '有效评论', '星级为1-5整数且≤3的评论纳入问题分类；4-5星、非整数、越界、空值为无效样本不参与。'),
    ('C-004', '一单一问题', '每条工单/评论只归入一个L1/L2；工单按标签映射，评论按关键词规则顺序判定。'),
    ('C-005', '合并口径', '客户体验问题总量=有效工单数+有效问题评论数；分类计数分别给出工单/评论构成。'),
    ('C-006', '环比基线', '环比=2025-09同口径分类计数（见附件04基线表）；占比=该L1/L2计数/当期问题总量。'),
    ('C-007', '归属聚合', '部门负载=该部门归属L2的工单+评论合计数及占比；部门映射见"分类标准"表。'),
]:
    ws.append(list(r))
wb.save(f'{OUT}/附件03_CX问题分类标准与归属矩阵.xlsx')
print('saved 附件03')

# ============ 分类计算 ============
def classify_period(t0, t1):
    """返回 {source: {(l1,l2): {'n':int,'ch':Counter,'cat':Counter}}} 与总量"""
    res = {'ticket': {}, 'review': {}}
    meta = {'ticket_valid': 0, 'review_valid': 0, 'ticket_unmapped': 0}
    from collections import Counter
    for r in tk_rows:
        if r['是否测试单'] == '是' or r['是否垃圾邮件'] == '是':
            continue
        created = W.local_to_utc(r['渠道'], r['创建时间'])
        if not W.in_win(created, t0, t1):
            continue
        meta['ticket_valid'] += 1
        l12 = W.classify_ticket_label(r['问题分类_标签'])
        if l12 is None:
            l12 = ('其他', '其他'); meta['ticket_unmapped'] += 1
        e = res['ticket'].setdefault(l12, {'n': 0, 'ch': Counter(), 'cat': Counter()})
        e['n'] += 1; e['ch'][r['渠道']] += 1; e['cat'][r['商品品类'] or '—'] += 1
    for r in rv_all:
        if r['评论ID'].startswith('RVX'):
            continue
        try:
            star = int(str(r['星级']).strip())
        except (ValueError, TypeError):
            continue
        if not (1 <= star <= 5) or star > 3:
            continue
        d = W.pt(r['日期'])
        if d is None or not W.in_win(d, t0, t1):
            continue
        meta['review_valid'] += 1
        l12 = W.classify_review_text(r['标题'], r['正文'])
        e = res['review'].setdefault(l12, {'n': 0, 'ch': Counter(), 'cat': Counter()})
        e['n'] += 1; e['ch'][r['渠道']] += 1; e['cat'][r['品类']] += 1
    return res, meta

oct_cls, oct_meta = classify_period(*OCT)
sep_cls, sep_meta = classify_period(*SEP)
print('oct meta:', oct_meta, 'sep meta:', sep_meta)

def pack(cls):
    # ch/cat 必须用 Counter：Counter.update 是计数累加，dict.update 会对同名键覆盖
    # （工单与评论共用 8 个渠道键，dict.update 会让评论侧完全覆盖工单侧）
    from collections import Counter
    out = {}
    for src in ('ticket', 'review'):
        for (l1, l2), e in cls[src].items():
            key = f'{l1}|{l2}'
            out.setdefault(key, {'ticket': 0, 'review': 0, 'total': 0,
                                 'ch': Counter(), 'cat': Counter(), 'dept': DEPT_MAP[(l1, l2)]})
            out[key][src] = e['n']
            out[key]['total'] += e['n']
            out[key]['ch'].update(e['ch'])
            out[key]['cat'].update(e['cat'])
    return out

oct_p = pack(oct_cls); sep_p = pack(sep_cls)
tot_oct = sum(v['total'] for v in oct_p.values())
tot_sep = sum(v['total'] for v in sep_p.values())
# L1 汇总
def l1_agg(p):
    agg = {}
    for k, v in p.items():
        l1 = k.split('|')[0]
        agg.setdefault(l1, {'ticket': 0, 'review': 0, 'total': 0})
        agg[l1]['ticket'] += v['ticket']; agg[l1]['review'] += v['review']; agg[l1]['total'] += v['total']
    return agg
l1_oct = l1_agg(oct_p); l1_sep = l1_agg(sep_p)
# 渠道×L1 矩阵（合计工单+评论）
CHS = ['Amazon US', 'Amazon DE', 'Amazon UK', 'TikTok Shop US', 'TikTok Shop UK',
       'MercadoLibre MX', 'Shopify US', 'Shopify EU']
L1S = ['物流配送', '商品质量', '退换货售后', '商品咨询', '账号与支付', '促销与价格', '其他']
ch_l1 = {ch: {l1: 0 for l1 in L1S} for ch in CHS}
for k, v in oct_p.items():
    l1 = k.split('|')[0]
    for ch, n in v['ch'].items():
        if ch in ch_l1:
            ch_l1[ch][l1] += n
# 品类×L1
CATL1 = {}
for k, v in oct_p.items():
    l1 = k.split('|')[0]
    for cat, n in v['cat'].items():
        CATL1.setdefault(cat, {l1: 0 for l1 in L1S})[l1] += n
# 部门负载
dept_load = {}
for k, v in oct_p.items():
    dep = v['dept']
    dept_load.setdefault(dep, {'total': 0, 'l2s': {}})
    dept_load[dep]['total'] += v['total']
    dept_load[dep]['l2s'][k.split('|')[1]] = v['total']

# ============ 附件04 2025年9月分类基线 ============
wb = Workbook(write_only=True)
ws = wb.create_sheet('9月分类基线')
ws.append(['棉朵BloomBaby · 2025年9月客户体验问题分类基线（同口径聚合值）'])
ws.append(['一级分类(L1)', '二级分类(L2)', '工单数', '评论数', '合计', '占比%', '归属部门'])
tot_sep = sum(v['total'] for v in sep_p.values())
for l1 in L1S:
    for l2 in sorted({k[1] for k in DEPT_MAP if k[0] == l1}):
        key = f'{l1}|{l2}'
        v = sep_p.get(key)
        if not v:
            ws.append([l1, l2, 0, 0, 0, 0.0, DEPT_MAP[(l1, l2)]])
        else:
            ws.append([l1, l2, v['ticket'], v['review'], v['total'],
                       round(v['total'] / tot_sep * 100, 2), v['dept']])
ws.append([])
ws.append(['说明', '基线=2025-09-01~09-30同口径分类计数（有效工单+星级≤3有效评论，口径见附件03"统计口径"C-001~C-007）；占比=该L2计数/9月问题总量%d。' % tot_sep])
# L1 汇总 sheet
ws2 = wb.create_sheet('9月L1汇总')
ws2.append(['一级分类(L1)', '工单数', '评论数', '合计', '占比%'])
for l1 in L1S:
    a = l1_sep.get(l1, {'ticket': 0, 'review': 0, 'total': 0})
    ws2.append([l1, a['ticket'], a['review'], a['total'],
                round(a['total'] / tot_sep * 100, 2) if tot_sep else 0])
ws2.append([])
ws2.append(['说明', '9月问题总量=%d（有效工单+有效问题评论）。' % tot_sep])
wb.save(f'{OUT}/附件04_2025年9月分类基线.xlsx')
print('saved 附件04, sep total:', tot_sep)

derived = {
    'meta': {'oct': oct_meta, 'sep': sep_meta, 'tot_oct': tot_oct, 'tot_sep': tot_sep},
    'l2': {k: {'ticket': v['ticket'], 'review': v['review'], 'total': v['total'],
               'dept': v['dept'],
               'sep_total': sep_p.get(k, {}).get('total', 0)} for k, v in oct_p.items()},
    'l1': {l1: {'oct': l1_oct.get(l1, {'total': 0}), 'sep': l1_sep.get(l1, {'total': 0})}
           for l1 in L1S},
    'ch_l1': ch_l1, 'cat_l1': CATL1, 'dept': dept_load,
}
# 补 sep l2 明细用于环比
derived['l2_sep'] = {k: v['total'] for k, v in sep_p.items()}
with open(f'{BASE}/tmp/derived_cls.json', 'w') as f:
    json.dump(derived, f, ensure_ascii=False, indent=1, default=lambda o: dict(o) if hasattr(o, 'items') else str(o))
print('tot_oct:', tot_oct, 'tot_sep:', tot_sep)
for k, v in sorted(derived['l1'].items(), key=lambda x: -x[1]['oct']['total']):
    print(k, v['oct'], 'sep:', v['sep'])
