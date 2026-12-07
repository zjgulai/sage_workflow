#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立验证：仅从 attachments/*.xlsx 复算10月分类，逐项比对 deliverables xlsx。
不复用 gen_data 的中间产物；附件03的映射/关键词规则从文件解析后应用。"""
import datetime as dt
from collections import Counter, defaultdict
from openpyxl import load_workbook

BASE = '/Users/pray/project/xpert/answers/7705056562822024979'
OCT = (dt.date(2025, 10, 1), dt.date(2025, 10, 31))
SEP = (dt.date(2025, 9, 1), dt.date(2025, 9, 30))
L1S = ['物流配送', '商品质量', '退换货售后', '商品咨询', '账号与支付', '促销与价格', '其他']
CHS = ['Amazon US', 'Amazon DE', 'Amazon UK', 'TikTok Shop US', 'TikTok Shop UK',
       'MercadoLibre MX', 'Shopify US', 'Shopify EU']

fails = []
def check(name, got, exp, tol=0):
    ok = (abs(got - exp) <= tol) if isinstance(exp, (int, float)) and isinstance(got, (int, float)) else got == exp
    print(('PASS' if ok else 'FAIL'), name, 'got=', got, 'exp=', exp)
    if not ok:
        fails.append(name)

# ---------- 解析附件03 ----------
wb = load_workbook(f'{BASE}/attachments/附件03_CX问题分类标准与归属矩阵.xlsx')
ws = wb['工单标签映射']
rows = list(ws.iter_rows(values_only=True))
label_map = {}
for r in rows[1:]:
    if r and r[0] and r[1] and str(r[0]) not in ('说明',) and not str(r[0]).startswith('问题分类'):
        label_map[str(r[0]).strip()] = (str(r[1]), str(r[2]))
ws = wb['评论关键词规则']
kw_rules = []
for r in list(ws.iter_rows(values_only=True))[1:]:
    if r and isinstance(r[0], int):
        kws = [k.strip() for k in str(r[3]).split('、') if k.strip()]
        kw_rules.append((r[0], str(r[1]), str(r[2]), kws))
kw_rules.sort(key=lambda x: x[0])
ws = wb['分类标准']
dept_map = {}
for r in list(ws.iter_rows(values_only=True)):
    if r and r[0] in L1S and r[1] and str(r[1]) not in ('二级分类(L2)',):
        dept_map[(str(r[0]), str(r[1]))] = str(r[3])
wb.close()
print(f'rules loaded: labels={len(label_map)} kw_rules={len(kw_rules)} depts={len(dept_map)}')

def classify_ticket(label):
    return label_map.get(str(label).strip(), ('其他', '其他'))

def classify_review(title, body):
    text = f'{title or ""}{body or ""}'
    for _, l1, l2, kws in kw_rules:
        if any(k in text for k in kws):
            return (l1, l2)
    return ('其他', '其他')

def local_to_utc(ch, s):
    try:
        d = dt.datetime.strptime(str(s)[:19], '%Y-%m-%d %H:%M:%S')
    except Exception:
        return None
    return d + dt.timedelta(hours=6) if ch == 'MercadoLibre MX' else d

# ---------- 附件01 工单 ----------
wb = load_workbook(f'{BASE}/attachments/附件01_客服工单明细_2025年10月.xlsx', read_only=True)
ws = wb.active
rows = list(ws.iter_rows(values_only=True))
hdr = list(rows[1])
ix = {c: i for i, c in enumerate(hdr)}
tk_valid = 0
oct_l12 = Counter(); oct_l12_ch = defaultdict(Counter); oct_l12_cat = defaultdict(Counter)
sep_l12 = Counter()
for r in rows[2:]:
    if not r or len(r) < len(hdr) or r[ix['工单号']] is None:
        continue
    if str(r[ix['是否测试单']]) == '是' or str(r[ix['是否垃圾邮件']]) == '是':
        continue
    u = local_to_utc(r[ix['渠道']], r[ix['创建时间']])
    if u is None:
        continue
    d = u.date()
    if SEP[0] <= d <= SEP[1]:
        l12 = classify_ticket(r[ix['问题分类_标签']])
        sep_l12[l12] += 1
        continue
    if not (OCT[0] <= d <= OCT[1]):
        continue
    tk_valid += 1
    l12 = classify_ticket(r[ix['问题分类_标签']])
    oct_l12[l12] += 1
    oct_l12_ch[l12][r[ix['渠道']]] += 1
    oct_l12_cat[l12][str(r[ix['商品品类']] or '—')] += 1
wb.close()
print('valid oct tickets:', tk_valid, ' sep tickets:', sum(sep_l12.values()))

# ---------- 附件02 评论 ----------
wb = load_workbook(f'{BASE}/attachments/附件02_商品评论明细_2025年10月.xlsx', read_only=True)
ws = wb.active
rows = list(ws.iter_rows(values_only=True))
hdr = list(rows[1])
ix = {c: i for i, c in enumerate(hdr)}
rv_valid = 0; rv_bad = 0; rv_oct_all = 0
oct_rv = Counter(); sep_rv = Counter()
for r in rows[2:]:
    if not r or len(r) < len(hdr) or r[ix['评论ID']] is None:
        continue
    star = r[ix['星级']]
    try:
        s = int(str(star).strip())
    except (ValueError, TypeError):
        rv_bad += 1
        continue
    if not (1 <= s <= 5):
        rv_bad += 1
        continue
    d = dt.datetime.strptime(str(r[ix['日期']])[:10], '%Y-%m-%d').date()
    if SEP[0] <= d <= SEP[1]:
        if s <= 3:
            sep_rv[classify_review(r[ix['标题']], r[ix['正文']])] += 1
        continue
    if not (OCT[0] <= d <= OCT[1]):
        continue
    rv_oct_all += 1
    if s > 3:
        continue
    rv_valid += 1
    oct_rv[classify_review(r[ix['标题']], r[ix['正文']])] += 1
wb.close()
print('valid oct problem reviews:', rv_valid, '(oct all-star:', rv_oct_all, ') bad-star:', rv_bad,
      ' sep problem reviews:', sum(sep_rv.values()))

# ---------- 合并 ----------
def merge(tk_c, rv_c):
    out = defaultdict(lambda: {'ticket': 0, 'review': 0, 'total': 0})
    for k, n in tk_c.items():
        out[k]['ticket'] += n; out[k]['total'] += n
    for k, n in rv_c.items():
        out[k]['review'] += n; out[k]['total'] += n
    return out

oct_m = merge(oct_l12, oct_rv)
sep_m = merge(sep_l12, sep_rv)
TOT = sum(v['total'] for v in oct_m.values())
TOT_S = sum(v['total'] for v in sep_m.values())
print('TOTAL oct:', TOT, 'sep:', TOT_S)

# ---------- 比对交付物 ----------
wb = load_workbook(f'{BASE}/deliverables/2025年10月客户体验问题分类统计与归属分析.xlsx')

# Sheet1 L1
ws = wb['分类总览L1']
rows = list(ws.iter_rows(values_only=True))
for r in rows[2:9]:
    l1 = r[0]
    exp = sum(v['total'] for k, v in oct_m.items() if k[0] == l1)
    check(f'L1 {l1} total', r[3], exp)
    # 9月列改在附件04比对段统一校验（附件01仅含9-28起边界，无法复算全月9月）
ws = wb['分类明细L2']
rows = list(ws.iter_rows(values_only=True))
l2_seen = 0
for r in rows[1:]:
    if not r or not r[0] or r[0] in ('说明', '备注') or str(r[0]).startswith('一级'):
        continue
    if r[1] is None or str(r[1]).startswith('工单按'):
        continue
    l1, l2 = str(r[0]), str(r[1])
    exp = oct_m.get((l1, l2), {'total': 0})['total']
    check(f'L2 {l1}|{l2}', r[4], exp)
    l2_seen += 1
check('L2 rows', l2_seen, len(oct_m))

# Sheet3 渠道xL1
ws = wb['渠道xL1']
rows = list(ws.iter_rows(values_only=True))
ch_calc = {ch: Counter() for ch in CHS}
for (l1, l2), chs in oct_l12_ch.items():
    for ch, n in chs.items():
        ch_calc[ch][l1] += n
for ch, n in oct_rv.items():
    pass  # review channel handled below
# rebuild review channel counter
rv_ch = defaultdict(Counter)
wb2 = load_workbook(f'{BASE}/attachments/附件02_商品评论明细_2025年10月.xlsx', read_only=True)
ws2 = wb2.active
rows2 = list(ws2.iter_rows(values_only=True))
hdr2 = list(rows2[1]); ix2 = {c: i for i, c in enumerate(hdr2)}
for r in rows2[2:]:
    if not r or len(r) < len(hdr2) or r[ix2['评论ID']] is None:
        continue
    try:
        s = int(str(r[ix2['星级']]).strip())
    except (ValueError, TypeError):
        continue
    if not (1 <= s <= 5) or s > 3:
        continue
    d = dt.datetime.strptime(str(r[ix2['日期']])[:10], '%Y-%m-%d').date()
    if not (OCT[0] <= d <= OCT[1]):
        continue
    l12 = classify_review(r[ix2['标题']], r[ix2['正文']])
    rv_ch[l12[0]][r[ix2['渠道']]] += 1
wb2.close()
for ch in CHS:
    for l1 in L1S:
        n_tk = sum(n for (a, b), c in oct_l12_ch.items() if a == l1 for ch2, n in c.items() if ch2 == ch)
        n_rv = sum(n for a, c in rv_ch.items() if a == l1 for ch2, n in c.items() if ch2 == ch)
        ch_calc[ch][l1] = n_tk + n_rv
hdr_row = rows[0]
for r in rows[1:9]:
    ch = r[0]
    for j, l1 in enumerate(L1S, 1):
        check(f'ch {ch} {l1}', r[j], ch_calc[ch][l1])
    check(f'ch {ch} total', r[8], sum(ch_calc[ch].values()))
wb.close()

# ---------- 附件04 基线：内部一致性 + 与交付物9月列一致 ----------
# 注意：附件01导出窗口仅含9-28起3天边界，无法从附件01复算全月9月基线；
# 附件04为预聚合基线（权威参照），此处校验其内部勾稽与交付物引用一致性。
wb = load_workbook(f'{BASE}/attachments/附件04_2025年9月分类基线.xlsx')
ws = wb['9月L1汇总']
rows = list(ws.iter_rows(values_only=True))
sep_l1_file = {}
for r in rows[1:8]:
    if r and r[0] in L1S:
        sep_l1_file[r[0]] = r[3]
TOT_S_FILE = sum(sep_l1_file.values())
check('附件04 sep L1合计', TOT_S_FILE, 4852)
# L2 sheet 合计应等于 L1 合计
ws = wb['9月分类基线']
rows = list(ws.iter_rows(values_only=True))
l2_sum = 0
sep_l2_file = {}
for r in rows[2:]:
    if r and r[0] in L1S and r[1] and not str(r[1]).startswith('二级'):
        l2_sum += r[4] or 0
        sep_l2_file[(str(r[0]), str(r[1]))] = r[4]
check('附件04 L2合计=总量', l2_sum, TOT_S_FILE)
# L1 sheet 的 L2 行合计应等于 9月L1汇总
l1_from_l2 = Counter()
for (l1, l2), n in sep_l2_file.items():
    l1_from_l2[l1] += n
for l1 in L1S:
    check(f'附件04 L2→L1 {l1}', l1_from_l2[l1], sep_l1_file[l1])
# 交付物 9月列 vs 附件04
wb_d = load_workbook(f'{BASE}/deliverables/2025年10月客户体验问题分类统计与归属分析.xlsx')
ws = wb_d['分类总览L1']
for r in list(ws.iter_rows(values_only=True))[2:9]:
    if r and r[0] in L1S:
        check(f'deliverable sep L1 {r[0]}', r[5], sep_l1_file[r[0]])
ws = wb_d['分类明细L2']
for r in list(ws.iter_rows(values_only=True))[1:]:
    if r and r[0] in L1S and r[1] and not str(r[1]).startswith('二级'):
        check(f'deliverable sep L2 {r[0]}|{r[1]}', r[6], sep_l2_file.get((str(r[0]), str(r[1])), 0))
wb_d.close()
wb.close()

print()
print('RESULT:', 'ALL VERIFIED' if not fails else f'{len(fails)} FAILURES: {fails[:10]}')
