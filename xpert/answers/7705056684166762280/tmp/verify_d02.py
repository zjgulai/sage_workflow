#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立验证：从 attachments/*.xlsx 重算 NB-DB02 影响评估核心指标，与 golden/derived 比对。"""
import sys, json, datetime as dt, collections
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave45_common as W
from openpyxl import load_workbook

BASE = '/Users/pray/project/xpert/answers/7705056684166762280'
ES = dt.date(2025, 10, 18)
B0, B1 = dt.date(2025, 9, 1), dt.date(2025, 10, 17)
E0, E1 = dt.date(2025, 10, 18), dt.date(2025, 11, 15)
EARLY = (dt.date(2025,10,18), dt.date(2025,10,31))
LATE = (dt.date(2025,11,1), dt.date(2025,11,15))
CTRL = ('NB-DB01', 'NB-Pull', 'FW-80')
LEAK_LABELS = {'漏尿', '渗漏', '闷湿', '纸尿裤漏', '红屁屁', '闷热'}
LEAK_KW = ['渗', '漏', '闷湿', '红屁屁']
FXC = {'USD':1.0,'EUR':0.91,'GBP':1/1.27,'MXN':17.32,'CNY':7.10}
ERR = []

def ck(name, got, exp, tol=0.005):
    ok = abs(got - exp) <= tol if isinstance(exp, float) else got == exp
    print(('PASS' if ok else 'FAIL'), name, 'got=', got, 'exp=', exp)
    if not ok: ERR.append(name)

def rows_of(path, sheet=None):
    wb = load_workbook(path, read_only=True)
    names = wb.sheetnames
    ws = wb[sheet] if sheet else wb[names[0]]
    data = list(ws.iter_rows(values_only=True))
    wb.close()
    hdr_i = next(i for i, r in enumerate(data) if r and r[0] == '评论ID' or (r and r[0] == '工单号') or (r and r[0] == '订单号') or (r and r[0] == '退货单号'))
    hdr = list(data[hdr_i])
    out = []
    for r in data[hdr_i+1:]:
        if not r or r[0] in (None, '说明') or (isinstance(r[0], str) and not r[0].strip()):
            continue
        if len(r) < len(hdr): r = list(r) + [None]*(len(hdr)-len(r))
        out.append(dict(zip(hdr, r)))
    return out, names

def p(d): return 'pre' if d < ES else 'post'

def valid_star(r):
    try:
        s = int(str(r['星级']).strip()); return 1 <= s <= 5
    except Exception: return False

def rv_stats(rows, t0, t1):
    sub = [r for r in rows if valid_star(r) and t0 <= dt.date.fromisoformat(str(r['日期'])[:10]) <= t1]
    n = len(sub)
    if not n: return dict(n=0)
    return dict(n=n,
        neg3=sum(1 for r in sub if int(str(r['星级'])) <= 3),
        neg2=sum(1 for r in sub if int(str(r['星级'])) <= 2),
        avg=sum(int(str(r['星级'])) for r in sub)/n,
        leak=sum(1 for r in sub if any(k in str(r['标题'])+str(r['正文']) for k in LEAK_KW)))

def tk_count(rows, t0, t1):
    n = 0
    for r in rows:
        if str(r['是否测试单']) == '是' or str(r['是否垃圾邮件']) == '是': continue
        d = W.local_to_utc(str(r['渠道']), str(r['创建时间'])[:19])
        if d and t0 <= d.date() <= t1: n += 1
    return n

def od_stats(rows, t0, t1):
    sub = [r for r in rows if W.pt(str(r['下单时间'])[:19]) and t0 <= W.pt(str(r['下单时间'])[:19]).date() <= t1]
    return len(sub), sum(int(r['件数']) for r in sub)

def rt_stats(rows, t0, t1):
    sub = [r for r in rows if W.pt(str(r['申请日期'])[:10]) and t0 <= W.pt(str(r['申请日期'])[:10]).date() <= t1]
    ret_o = {r['订单号'] for r in sub if r['类型'] == '退货退款' and r['状态'] != '已拒绝'}
    sw = {r['订单号'] for r in sub if r['类型'] == '换货' and r['状态'] != '已拒绝'}
    rf = {r['订单号'] for r in sub if r['类型'] == '仅退款'}
    ru = sum(int(r['件数']) for r in sub if r['类型'] == '退货退款' and r['状态'] != '已拒绝')
    lr = sum(1 for r in sub if str(r['原因码']) == '渗漏漏尿')
    cny = 0.0
    for r in sub:
        if r['状态'] == '已完成':
            try: cny += float(r['实际退款金额'] or 0) / FXC.get(str(r['币种']), 1.0) * 7.10
            except Exception: pass
    return dict(ret=len(ret_o), units=ru, swap=len(sw), rf=len(rf), leak=lr, cny=round(cny))

# ============ 读取附件 ============
rv_nb, _ = rows_of(f'{BASE}/attachments/附件03_商品评论明细.xlsx', 'NB-DB02评论')
rv_ct, _ = rows_of(f'{BASE}/attachments/附件03_商品评论明细.xlsx', '对照组评论')
tk_nb, _ = rows_of(f'{BASE}/attachments/附件04_客服工单明细.xlsx', 'NB-DB02工单')
tk_lk, _ = rows_of(f'{BASE}/attachments/附件04_客服工单明细.xlsx', '渗漏标签工单')
od_nb, _ = rows_of(f'{BASE}/attachments/附件05_订单销售明细.xlsx', 'NB-DB02订单')
od_ct, _ = rows_of(f'{BASE}/attachments/附件05_订单销售明细.xlsx', '对照组订单')
rt_nb, _ = rows_of(f'{BASE}/attachments/附件06_退货退款明细.xlsx', 'NB-DB02退货')
rt_ct, _ = rows_of(f'{BASE}/attachments/附件06_退货退款明细.xlsx', '对照组退货')
print('rows:', len(rv_nb), len(rv_ct), len(tk_nb), len(tk_lk), len(od_nb), len(od_ct), len(rt_nb), len(rt_ct))
assert len(rv_nb) == 426 and len(rv_ct) == 752 and len(tk_nb) == 442 and len(tk_lk) == 962
assert len(od_nb) == 1277 and len(od_ct) == 2772 and len(rt_nb) == 159 and len(rt_ct) == 230

# ============ 评论 ============
for tag, (t0, t1) in [('pre', (B0, B1)), ('post', (E0, E1)), ('early', EARLY), ('late', LATE)]:
    s = rv_stats(rv_nb, * (t0, t1)); c = rv_stats(rv_ct, * (t0, t1))
    print('NB rv', tag, s); print('CT rv', tag, c)
nb_pre, nb_post = rv_stats(rv_nb, B0, B1), rv_stats(rv_nb, E0, E1)
ct_pre, ct_post = rv_stats(rv_ct, B0, B1), rv_stats(rv_ct, E0, E1)
ck('nb neg3 post', round(nb_post['neg3'] / nb_post['n'], 4), 0.369, 0.005)
ck('nb neg2 post', round(nb_post['neg2'] / nb_post['n'], 4), 0.303, 0.005)
ck('nb avg post', round(nb_post['avg'], 2), 3.59, 0.01)
ck('nb leak post', nb_post['leak'], 57, 0)
ck('nb neg3 pre', round(nb_pre['neg3'] / nb_pre['n'], 4), 0.211, 0.005)
ck('nb avg pre', round(nb_pre['avg'], 2), 4.23, 0.01)
ck('nb n post', nb_post['n'], 198, 0)
ck('ct neg3 post', round(ct_post['neg3'] / ct_post['n'], 4), 0.213, 0.005)
ck('ct neg3 pre', round(ct_pre['neg3'] / ct_pre['n'], 4), 0.201, 0.005)
ck('excess neg3', round((nb_post['neg3']/nb_post['n'] - nb_pre['neg3']/nb_pre['n']) - (ct_post['neg3']/ct_post['n'] - ct_pre['neg3']/ct_pre['n']), 4), 0.146, 0.005)

# ============ 工单 ============
nb_tk_pre = tk_count(tk_nb, B0, B1); nb_tk_post = tk_count(tk_nb, E0, E1)
lk_pre = tk_count(tk_lk, B0, B1); lk_post = tk_count(tk_lk, E0, E1)
nb_in_lk_pre = tk_count([r for r in tk_lk if str(r['SKU']) == 'NB-DB02'], B0, B1)
nb_in_lk_post = tk_count([r for r in tk_lk if str(r['SKU']) == 'NB-DB02'], E0, E1)
ck('nb tickets pre', nb_tk_pre, 145, 0); ck('nb tickets post', nb_tk_post, 287, 0)
ck('leak tk pre', lk_pre, 277, 0); ck('leak tk post', lk_post, 672, 0)
ck('nb in leak pre', nb_in_lk_pre, 52, 0); ck('nb in leak post', nb_in_lk_post, 190, 0)
ck('share post', round(nb_in_lk_post / lk_post, 4), 0.283, 0.005)
ck('tk daily x', round((nb_tk_post/29)/(nb_tk_pre/47), 2), 3.20, 0.05)

# ============ 订单 ============
nb_o_pre = od_stats(od_nb, B0, B1); nb_o_post = od_stats(od_nb, E0, E1)
ct_o_pre = od_stats(od_ct, B0, B1); ct_o_post = od_stats(od_ct, E0, E1)
ck('nb orders pre', nb_o_pre, (739, 998), 0)
ck('nb orders post', nb_o_post, (538, 748), 0)
ck('ct orders pre', ct_o_pre, (1557, 2139), 0)
ck('ct orders post', ct_o_post, (1215, 1611), 0)
nb_g = (nb_o_post[1]/29)/(nb_o_pre[1]/47)-1; ct_g = (ct_o_post[1]/29)/(ct_o_pre[1]/47)-1
ck('units growth diff', round((nb_g-ct_g)*100, 1), -0.6, 0.3)
ck('nb order share post', round(nb_o_post[0]/(nb_o_post[0]+ct_o_post[0]), 4), 0.307, 0.005)

# ============ 退货 ============
nb_r_pre = rt_stats(rt_nb, B0, B1); nb_r_post = rt_stats(rt_nb, E0, E1)
ct_r_pre = rt_stats(rt_ct, B0, B1); ct_r_post = rt_stats(rt_ct, E0, E1)
ck('nb ret pre', (nb_r_pre['ret'], nb_r_pre['units'], nb_r_pre['cny'], nb_r_pre['leak']), (23, 33, 2658, 4), 0)
ck('nb ret post', (nb_r_post['ret'], nb_r_post['units'], nb_r_post['cny'], nb_r_post['leak']), (88, 123, 8453, 31), 0)
ck('nb ret_rate post', round(nb_r_post['ret']/nb_o_post[0], 4), 0.1636, 0.005)
ck('nb ret_rate pre', round(nb_r_pre['ret']/nb_o_pre[0], 4), 0.0311, 0.005)
ck('ct ret_rate post', round(ct_r_post['ret']/ct_o_post[0], 4), 0.0354, 0.005)
ck('ct ret_rate pre', round(ct_r_pre['ret']/ct_o_pre[0], 4), 0.0270, 0.005)
ck('ct refund post', ct_r_post['cny'], 5833, 0)
# 延续期退货
nb_r_late = rt_stats(rt_nb, *LATE); nb_o_late = od_stats(od_nb, *LATE)
ck('late ret_orders', nb_r_late['ret'], 58, 0)
ck('late refund cny', nb_r_late['cny'], 5558, 0)

# ============ 货币化 ============
cost = round(nb_r_post['units'] * 4.5 * 7.10)
ck('writeoff est', cost, 3930, 5)
ck('total loss', nb_r_post['cny'] + cost, 12383, 5)

# ============ deliverable 可打开+关键值抽查 ============
wb = load_workbook(f'{BASE}/deliverables/NB-DB02渗漏问题客户体验影响评估报告.xlsx')
names = wb.sheetnames
need = ['评估结论总览', '证据链-评论口碑', '证据链-客服工单', '证据链-订单销售', '证据链-退货退款', '影响量化与优先级', '行动建议', '口径说明']
ck('sheets', all(n in names for n in need), True, 0)
ws = wb['评估结论总览']
blob = ' '.join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
for tok in ['36.9', '16.36', '8,453', '12,383', 'P0', '28.3']:
    ck(f'deliverable contains {tok}', tok in blob, True, 0)

print()
print('RESULT:', 'ALL VERIFIED' if not ERR else f'FAILED: {ERR}')
