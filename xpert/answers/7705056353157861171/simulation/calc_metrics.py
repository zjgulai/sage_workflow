# -*- coding: utf-8 -*-
"""Q3客户体验指标复算脚本（模拟作答用）。
口径来源：附件06_指标口径定义.xlsx（K-001~K-016）。
所有时间戳统一换算UTC；MELI工单时间戳为墨西哥城时间(UTC-6)，+6h。
周度分桶：W1=07-01~07-07 … W13=09-23~09-30（W13含8天），按UTC日期。
"""
import json
import pandas as pd
import numpy as np

ATT = '/Users/pray/project/xpert/answers/7705056353157861171/attachments'
Q3S, Q3E = pd.Timestamp('2025-07-01'), pd.Timestamp('2025-09-30 23:59:59')


def week_bucket(ts: pd.Series) -> pd.Series:
    """UTC时间戳 -> W1..W13。W1=07-01~07-07，其余每7天，W13=09-23~09-30。"""
    d = ts.dt.normalize()
    start = pd.Timestamp('2025-07-01')
    idx = ((d - start).dt.days // 7).clip(0, 12)
    return 'W' + (idx + 1).astype(int).astype(str)


# ============ 附件01 工单 ============
tk_all = pd.read_excel(f'{ATT}/附件01_客服工单系统导出.xlsx', sheet_name='工单明细', header=1)
tk_all = tk_all[tk_all['工单号'].notna() & tk_all['工单号'].astype(str).str.startswith('TK')].copy()
n_test = int((tk_all['是否测试单'] == '是').sum())
n_spam = int((tk_all['是否垃圾邮件'] == '是').sum())
tk = tk_all[(tk_all['是否测试单'] != '是') & (tk_all['是否垃圾邮件'] != '是')].copy()  # K-002 有效工单
# K-003 MELI +6h -> UTC
tk['创建_utc'] = pd.to_datetime(tk['创建时间']) + pd.to_timedelta(tk['渠道'].eq('MercadoLibre') * 6, unit='h')
tk['首响_utc'] = pd.to_datetime(tk['首次响应时间']) + pd.to_timedelta(tk['渠道'].eq('MercadoLibre') * 6, unit='h')
tk['解决_utc'] = pd.to_datetime(tk['解决时间']) + pd.to_timedelta(tk['渠道'].eq('MercadoLibre') * 6, unit='h')
# K-001 窗口过滤（UTC）
tk = tk[(tk['创建_utc'] >= Q3S) & (tk['创建_utc'] <= Q3E)].copy()
tk['frt_h'] = (tk['首响_utc'] - tk['创建_utc']).dt.total_seconds() / 3600
tk['resolve_h'] = (tk['解决_utc'] - tk['创建_utc']).dt.total_seconds() / 3600
tk['week'] = week_bucket(tk['创建_utc'])

inverted = tk['首响_utc'] < tk['创建_utc']  # K-004 时间戳倒置
tk['inverted'] = inverted

SLA = {'Amazon-US': 12, 'Amazon-EU': 12, '独立站Shopify': 8, 'TikTok-Shop': 8,
       'MercadoLibre': 24, '天猫国际/京东': 8}  # K-005 / 渠道SLA表

frt_df = tk[tk['首响_utc'].notna() & ~tk['inverted']].copy()          # K-004 分母
frt_df['sla'] = frt_df['渠道'].map(SLA)
frt_df['达标'] = frt_df['frt_h'] <= frt_df['sla']

res_df = tk[(tk['状态'] == '已解决') & tk['解决_utc'].notna() & ~tk['inverted']].copy()  # K-006
solve_rate_num = ((tk['状态'] == '已解决') & ~tk['inverted']).sum()    # K-007/K-006注意

out = {}
out['ticket'] = {
    '有效工单量': int(len(tk)),
    '原始工单量': int(len(tk_all)),
    '剔除测试单': n_test,
    '剔除垃圾邮件': n_spam,
    '剔除时间戳倒置': int(inverted.sum()),
    'FRT均值_h': round(float(frt_df['frt_h'].mean()), 4),
    'FRT中位数_h': round(float(frt_df['frt_h'].median()), 4),
    'FRT样本量': int(len(frt_df)),
    '首次响应达标率_pct': round(float(frt_df['达标'].mean() * 100), 4),
    '解决时长均值_h': round(float(res_df['resolve_h'].mean()), 4),
    '解决时长中位数_h': round(float(res_df['resolve_h'].median()), 4),
    '解决时长样本量': int(len(res_df)),
    '工单解决率_pct': round(float(solve_rate_num / len(tk) * 100), 4),
    '状态分布': tk['状态'].value_counts().to_dict(),
}
# 渠道分层
tk_ch = {}
for ch, g in tk.groupby('渠道'):
    fg = frt_df[frt_df['渠道'] == ch]
    rg = res_df[res_df['渠道'] == ch]
    tk_ch[ch] = {
        '有效工单量': int(len(g)),
        'FRT均值_h': round(float(fg['frt_h'].mean()), 3) if len(fg) else None,
        'FRT中位数_h': round(float(fg['frt_h'].median()), 3) if len(fg) else None,
        '首次响应达标率_pct': round(float(fg['达标'].mean() * 100), 2) if len(fg) else None,
        '解决时长均值_h': round(float(rg['resolve_h'].mean()), 3) if len(rg) else None,
        '工单解决率_pct': round(float(((g['状态'] == '已解决') & ~g['inverted']).sum() / len(g) * 100), 2),
    }
out['ticket_by_channel'] = tk_ch
# 品类分层（商品品类，'—'为非商品类工单）
tk_cat = {}
for c, g in tk.groupby('商品品类'):
    fg = frt_df[frt_df['商品品类'] == c]
    rg = res_df[res_df['商品品类'] == c]
    tk_cat[c] = {
        '有效工单量': int(len(g)),
        'FRT均值_h': round(float(fg['frt_h'].mean()), 3) if len(fg) else None,
        '首次响应达标率_pct': round(float(fg['达标'].mean() * 100), 2) if len(fg) else None,
        '解决时长均值_h': round(float(rg['resolve_h'].mean()), 3) if len(rg) else None,
        '工单解决率_pct': round(float(((g['状态'] == '已解决') & ~g['inverted']).sum() / len(g) * 100), 2),
    }
out['ticket_by_category'] = tk_cat
# 周度分层
tk_wk = {}
for w, g in tk.groupby('week'):
    fg = frt_df[frt_df['week'] == w]
    rg = res_df[res_df['week'] == w]
    tk_wk[w] = {
        '有效工单量': int(len(g)),
        'FRT均值_h': round(float(fg['frt_h'].mean()), 3) if len(fg) else None,
        '首次响应达标率_pct': round(float(fg['达标'].mean() * 100), 2) if len(fg) else None,
        '解决时长均值_h': round(float(rg['resolve_h'].mean()), 3) if len(rg) else None,
        '工单解决率_pct': round(float(((g['状态'] == '已解决') & ~g['inverted']).sum() / len(g) * 100), 2),
    }
out['ticket_by_week'] = dict(sorted(tk_wk.items()))

# ============ 附件02 NPS ============
def load_nps(sheet):
    d = pd.read_excel(f'{ATT}/附件02_NPS调查原始数据.xlsx', sheet_name=sheet, header=1)
    d = d[d['记录ID'].notna() & d['记录ID'].astype(str).str.startswith('NPS')].copy()
    d['d'] = pd.to_datetime(d['日期'], errors='coerce')
    return d

def nps_calc(d):
    num = pd.to_numeric(d['评分'], errors='coerce')
    v = d[num.notna() & (num == num.round()) & (num >= 0) & (num <= 10)].copy()
    v['score'] = num[v.index].astype(int)
    v = v.sort_values(['客户ID', 'd', '记录ID']).drop_duplicates('客户ID', keep='first')  # K-008
    n = len(v)
    return {
        'NPS': round(float(((v['score'] >= 9).sum() - (v['score'] <= 6).sum()) / n * 100), 2),
        '有效样本': int(n),
        'Promoters': int((v['score'] >= 9).sum()),
        'Detractors': int((v['score'] <= 6).sum()),
        'Passive': int(v['score'].between(7, 8).sum()),
    }, v

nps_q3, nps_v = nps_calc(load_nps('NPS_2025Q3'))
nps_q2, _ = nps_calc(load_nps('NPS_2025Q2'))
nps_y3, _ = nps_calc(load_nps('NPS_2024Q3'))
out['nps'] = {'2025Q3': nps_q3, '2025Q2': nps_q2, '2024Q3': nps_y3}
nps_v['week'] = week_bucket(nps_v['d'])
out['nps_by_channel'] = {}
for ch, g in nps_v.groupby('触达渠道'):
    out['nps_by_channel'][ch] = round(float(((g['score'] >= 9).sum() - (g['score'] <= 6).sum()) / len(g) * 100), 2)
out['nps_by_week'] = {}
for w, g in nps_v.groupby('week'):
    out['nps_by_week'][w] = {'n': int(len(g)), 'NPS': round(float(((g['score'] >= 9).sum() - (g['score'] <= 6).sum()) / len(g) * 100), 1)}

# ============ 附件03 CSAT ============
cs = pd.read_excel(f'{ATT}/附件03_CSAT评价记录.xlsx', sheet_name='CSAT评价', header=1)
cs = cs[cs['评价ID'].notna() & cs['评价ID'].astype(str).str.startswith('CS')].copy()
cs['d'] = pd.to_datetime(cs['日期'], errors='coerce')
cs['score'] = pd.to_numeric(cs['评分'], errors='coerce')
cs = cs[(cs['d'] >= Q3S) & (cs['d'] <= Q3E)].copy()  # K-009 Q3内
csv_ = cs[cs['score'].notna() & (cs['score'] == cs['score'].round()) & (cs['score'] >= 1) & (cs['score'] <= 5)].copy()
csv_ = csv_.sort_values(['来源', '关联单号', 'd', '评价ID']).drop_duplicates(['来源', '关联单号'], keep='last')  # 保留最新
csat = {}
for src, g in csv_.groupby('来源'):
    csat[src] = {'mean': round(float(g['score'].mean()), 4), 'n': int(len(g))}
out['csat'] = csat
csv_['week'] = week_bucket(csv_['d'])
out['csat_by_channel'] = {}
for (ch, src), g in csv_.groupby(['渠道', '来源']):
    out['csat_by_channel'].setdefault(ch, {})[src] = round(float(g['score'].mean()), 3)
out['csat_by_week'] = {}
for w, g in csv_.groupby('week'):
    d = {}
    for src, gg in g.groupby('来源'):
        d[src] = round(float(gg['score'].mean()), 3)
    out['csat_by_week'][w] = d

# ============ 附件04 订单履约 ============
od = pd.read_excel(f'{ATT}/附件04_订单履约数据.xlsx', sheet_name='订单履约', header=1)
od = od[od['订单号'].notna() & od['订单号'].astype(str).str.startswith('BD')].copy()
od['下单'] = pd.to_datetime(od['下单时间(UTC)'], errors='coerce')
od_q3 = od[(od['下单'] >= Q3S) & (od['下单'] <= Q3E)].copy()
od_q3['承诺_h'] = np.where(od_q3['承诺时效_单位'] == '天', od_q3['承诺时效_值'] * 24, od_q3['承诺时效_值'])
od_q3['实际_h'] = np.where(od_q3['实际时效_单位'] == '天', od_q3['实际时效_值'] * 24, od_q3['实际时效_值'])
od_q3['week'] = week_bucket(od_q3['下单'])
pt = od_q3[od_q3['履约状态'] == '已妥投'].copy()          # K-010 分母
abn = od_q3[od_q3['履约状态'] == '签收异常'].copy()        # K-011
pt['准时'] = pt['实际_h'] <= pt['承诺_h']

out['order'] = {
    'Q3订单总数': int(len(od_q3)),
    '已妥投数': int(len(pt)),
    '准时妥投数': int(pt['准时'].sum()),
    '准时妥投率_pct': round(float(pt['准时'].mean() * 100), 4),
    '签收异常数': int(len(abn)),
    '妥投异常率_pct': round(float(len(abn) / (len(pt) + len(abn)) * 100), 4),
    '履约状态分布': od_q3['履约状态'].value_counts().to_dict(),
}
out['order_by_channel'] = {}
for ch, g in pt.groupby('渠道'):
    a = abn[abn['渠道'] == ch]
    out['order_by_channel'][ch] = {
        '已妥投数': int(len(g)),
        '准时妥投率_pct': round(float(g['准时'].mean() * 100), 2),
        '签收异常数': int(len(a)),
        '妥投异常率_pct': round(float(len(a) / (len(g) + len(a)) * 100), 2),
    }
out['order_by_category'] = {}
for c, g in pt.groupby('品类'):
    a = abn[abn['品类'] == c]
    out['order_by_category'][c] = {
        '已妥投数': int(len(g)),
        '准时妥投率_pct': round(float(g['准时'].mean() * 100), 2),
        '妥投异常率_pct': round(float(len(a) / (len(g) + len(a)) * 100), 2),
    }
out['order_by_week'] = {}
for w, g in pt.groupby('week'):
    a = abn[abn['week'] == w]
    out['order_by_week'][w] = {
        '已妥投数': int(len(g)),
        '准时妥投率_pct': round(float(g['准时'].mean() * 100), 2),
        '妥投异常率_pct': round(float(len(a) / (len(g) + len(a)) * 100), 2),
    }

# ============ 附件05 退货退款 ============
rt = pd.read_excel(f'{ATT}/附件05_退货退款记录.xlsx', sheet_name='退货退款', header=1)
rt = rt[rt['退货单号'].notna() & rt['退货单号'].astype(str).str.startswith('TH')].copy()
rt['申请'] = pd.to_datetime(rt['申请日期'], errors='coerce')
rt_q3 = rt[(rt['申请'] >= Q3S) & (rt['申请'] <= Q3E)].copy()  # K-012 按申请日期过滤Q3
rt_q3['week'] = week_bucket(rt_q3['申请'])
TOTAL_ORDERS = 30000  # K-012 分母=附件04全部订单

ret = rt_q3[(rt_q3['类型'] == '退货退款') & (rt_q3['状态'] != '已拒绝')]
exc = rt_q3[(rt_q3['类型'] == '换货') & (rt_q3['状态'] != '已拒绝')]
out['return'] = {
    '退货率_pct': round(float(ret['订单号'].nunique() / TOTAL_ORDERS * 100), 4),
    '退货去重订单数': int(ret['订单号'].nunique()),
    '换货率_pct': round(float(exc['订单号'].nunique() / TOTAL_ORDERS * 100), 4),
    '换货去重订单数': int(exc['订单号'].nunique()),
}
# 渠道/品类分层的退货率分母 = 该渠道/品类Q3窗口内订单总数（与K-012"订单数"口径一致，分母换为对应分组）
ord_ch_tot = od_q3['渠道'].value_counts().to_dict()
ord_cat_tot = od_q3['品类'].value_counts().to_dict()
RATE = {'USD': 7.1, 'EUR': 7.8, 'GBP': 9.2, 'MXN': 0.41, 'CNY': 1.0}  # 币种折算表
done = rt_q3[rt_q3['状态'] == '已完成'].copy()  # K-014
done['cny'] = done['实际退款金额'] * done['币种'].map(RATE)
out['return']['退款金额_CNY'] = round(float(done['cny'].sum()), 2)
out['return']['退款金额_按币种CNY'] = {k: round(float(v), 2) for k, v in done.groupby('币种')['cny'].sum().items()}
out['return_by_channel'] = {}
for ch in sorted(set(rt_q3['渠道'].dropna())):
    r = ret[ret['渠道'] == ch]['订单号'].nunique()
    e = exc[exc['渠道'] == ch]['订单号'].nunique()
    denom = ord_ch_tot.get(ch, 0)
    out['return_by_channel'][ch] = {
        '渠道订单数': int(denom),
        '退货率_pct': round(float(r / denom * 100), 2) if denom else None,
        '换货率_pct': round(float(e / denom * 100), 2) if denom else None,
    }
out['return_by_category'] = {}
for c in sorted(set(rt_q3['品类'].dropna())):
    r = ret[ret['品类'] == c]['订单号'].nunique()
    e = exc[exc['品类'] == c]['订单号'].nunique()
    denom = ord_cat_tot.get(c, 0)
    out['return_by_category'][c] = {
        '品类订单数': int(denom),
        '退货率_pct': round(float(r / denom * 100), 2) if denom else None,
        '换货率_pct': round(float(e / denom * 100), 2) if denom else None,
    }
ord_wk_tot = od_q3['week'].value_counts().to_dict()
out['return_by_week'] = {}
for w, g in rt_q3.groupby('week'):
    r = g[(g['类型'] == '退货退款') & (g['状态'] != '已拒绝')]['订单号'].nunique()
    e = g[(g['类型'] == '换货') & (g['状态'] != '已拒绝')]['订单号'].nunique()
    d = g[g['状态'] == '已完成'].copy()
    d['cny'] = d['实际退款金额'] * d['币种'].map(RATE)
    denom = ord_wk_tot.get(w, 0)
    out['return_by_week'][w] = {
        '周订单数': int(denom),
        '退货率_pct': round(float(r / denom * 100), 2) if denom else None,
        '换货率_pct': round(float(e / denom * 100), 2) if denom else None,
        '退款金额_CNY': round(float(d['cny'].sum()), 0),
    }

# ============ 月度分层（月度趋势，辅助周度） ============
def month_bucket(ts: pd.Series) -> pd.Series:
    return ts.dt.strftime('%Y-%m')

frt_df['month'] = month_bucket(frt_df['创建_utc'])
res_df['month'] = month_bucket(res_df['创建_utc'])
tk['month'] = month_bucket(tk['创建_utc'])
out['ticket_by_month'] = {}
for m, g in tk.groupby('month'):
    fg = frt_df[frt_df['month'] == m]
    rg = res_df[res_df['month'] == m]
    out['ticket_by_month'][m] = {
        '有效工单量': int(len(g)),
        'FRT均值_h': round(float(fg['frt_h'].mean()), 3) if len(fg) else None,
        '首次响应达标率_pct': round(float(fg['达标'].mean() * 100), 2) if len(fg) else None,
        '解决时长均值_h': round(float(rg['resolve_h'].mean()), 3) if len(rg) else None,
        '工单解决率_pct': round(float(((g['状态'] == '已解决') & ~g['inverted']).sum() / len(g) * 100), 2),
    }
out['ticket']['FRT_P90_h'] = round(float(frt_df['frt_h'].quantile(0.9)), 2)

od_q3['month'] = month_bucket(od_q3['下单'])
pt['month'] = month_bucket(pt['下单'])
abn['month'] = month_bucket(abn['下单'])
out['order_by_month'] = {}
for m, g in pt.groupby('month'):
    a = abn[abn['month'] == m]
    out['order_by_month'][m] = {
        '已妥投数': int(len(g)),
        '准时妥投率_pct': round(float(g['准时'].mean() * 100), 2),
        '妥投异常率_pct': round(float(len(a) / (len(g) + len(a)) * 100), 2),
    }
late = pt[pt['实际_h'] > pt['承诺_h']]
out['order']['迟到订单数'] = int(len(late))
out['order']['迟到平均超时_h'] = round(float((late['实际_h'] - late['承诺_h']).mean()), 1)

nps_v['month'] = month_bucket(nps_v['d'])
out['nps_by_month'] = {}
for m, g in nps_v.groupby('month'):
    out['nps_by_month'][m] = {'n': int(len(g)), 'NPS': round(float(((g['score'] >= 9).sum() - (g['score'] <= 6).sum()) / len(g) * 100), 1)}

csv_['month'] = month_bucket(csv_['d'])
out['csat_by_month'] = {}
for m, g in csv_.groupby('month'):
    d = {}
    for src, gg in g.groupby('来源'):
        d[src] = round(float(gg['score'].mean()), 3)
    out['csat_by_month'][m] = d

with open('/Users/pray/project/xpert/answers/7705056353157861171/simulation/metrics.json', 'w', encoding='utf-8') as f:
    json.dump(out, f, ensure_ascii=False, indent=2)
print(json.dumps({k: out[k] for k in ['ticket', 'nps', 'csat', 'order', 'return']}, ensure_ascii=False, indent=2))
