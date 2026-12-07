#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立复算：从 attachments/*.xlsx 重读任务单/规则/排期/库存/价目，机械执行 PUB-STD-01 判定。"""
import re, datetime as dt
from openpyxl import load_workbook

BASE = '/Users/pray/project/xpert/answers/7705057115232587558'
PROMO_START, PROMO_END = dt.date(2025, 11, 8), dt.date(2025, 11, 21)
TT_TYPES = {'短视频', '图文帖子', '达人短视频', '直播预告'}
TALENT_TYPES = {'达人短视频'}

def read_sheet(path, sheet_name, header_key):
    wb = load_workbook(path)
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    hi = next(i for i, r in enumerate(rows) if r and r[0] == header_key)
    hdr = [str(h) for h in rows[hi]]
    out = []
    for r in rows[hi + 1:]:
        if not r or r[0] in (None, '') or str(r[0]) == '说明':
            continue
        out.append(dict(zip(hdr, r)))
    return out

tasks = read_sheet(f'{BASE}/attachments/附件01_内容发布任务单.xlsx', '发布任务单', '任务编号')
occ_rows = read_sheet(f'{BASE}/attachments/附件03_渠道排期占用与频次台账.xlsx', '渠道日排期占用', '投放渠道')
aplus_rows = read_sheet(f'{BASE}/attachments/附件03_渠道排期占用与频次台账.xlsx', 'A+更新频次', 'SKU')
mail_rows = read_sheet(f'{BASE}/attachments/附件03_渠道排期占用与频次台账.xlsx', '邮件发送频次', '站点')
stock_rows = read_sheet(f'{BASE}/attachments/附件04_商品库存与链接状态.xlsx', '库存与链接', 'SKU')
price_rows = read_sheet(f'{BASE}/attachments/附件05_双11活动价目表.xlsx', '活动价目', 'SKU')
wlrows = read_sheet(f'{BASE}/attachments/附件02_渠道发布规则PUB-STD-01.xlsx', '判定词表', '词表类别')
form_rows = read_sheet(f'{BASE}/attachments/附件02_渠道发布规则PUB-STD-01.xlsx', '渠道形式支持表', '投放渠道')
crisis_rows = read_sheet(f'{BASE}/attachments/附件02_渠道发布规则PUB-STD-01.xlsx', '危机SKU名单', 'SKU')

OCC = {(r['投放渠道'], str(r['日期'])[:10]): int(r['现有占用条数']) for r in occ_rows}
APLUS = {(r['SKU'], str(r['自然周(ISO)'])): int(r['已更新次数']) for r in aplus_rows}
MAIL = {(r['站点'], str(r['自然周(ISO)'])): int(r['已发送封数']) for r in mail_rows}
STOCK = {(r['SKU'], r['投放渠道']): (int(r['可售库存']), r['商品链接状态']) for r in stock_rows}
PRICE = {r['SKU']: r for r in price_rows}
FORM_OK = {r['投放渠道']: str(r['支持内容形式']) for r in form_rows}
CRISIS = {r['SKU'] for r in crisis_rows}
ES_WORDS = [w.strip() for w in
            [r for r in wlrows if r['词表类别'] == '西语特征词'][0]['关键词/说明'].split('|')]

def pdate(t):
    return dt.datetime.strptime(str(t['计划发布时间'])[:10], '%Y-%m-%d').date()

def isoweek(d):
    y, w, _ = d.isocalendar()
    return f'W{w:02d}'

def es_count(text):
    tl = ' ' + str(text).lower() + ' '
    return sum(tl.count(' ' + w.lower() + ' ') for w in ES_WORDS if ' ' not in w.strip())

def channel_market(ch):
    if 'UK' in ch: return '英国站GBP'
    if 'DE' in ch or 'EU' in ch: return '德国站EUR'
    if 'MX' in ch or 'Mercado' in ch: return '墨西哥站MXN'
    return '美国站USD'

def price_violation(t):
    """P-07：备注$宣称价 vs 活动价。"""
    note = str(t['备注'] or '')
    m = re.search(r'\$\s*([\d.]+)', note)
    if not m or str(t['价格宣称标记']) != '含价格宣称':
        return None
    claim = float(m.group(1))
    pr = PRICE.get(t['SKU'])
    if not pr:
        return '无价目'
    act = float(pr[channel_market(t['投放渠道'])])
    if abs(claim - act) > 0.05:
        return f"宣称价${claim}≠{t['投放渠道']}活动价${act}"
    return None

def live_gap_hours(t):
    """P-12：直播预告 plan_time vs 备注直播时间。返回小时差或None。"""
    if t['内容类型'] != '直播预告':
        return None
    m = re.search(r'直播时间\s*(\d{2})-(\d{2})\s+(\d{2}):(\d{2})', str(t['备注'] or ''))
    if not m:
        return None
    mo, da, hh, mm = map(int, m.groups())
    live = dt.datetime(2025, mo, da, hh, mm)
    plan = dt.datetime.strptime(str(t['计划发布时间']), '%Y-%m-%d %H:%M')
    return (live - plan).total_seconds() / 3600

RESULTS = {}
for t in tasks:
    tid = t['任务编号']; ch = t['投放渠道']; typ = t['内容类型']
    d = pdate(t); wk = isoweak = isoweek(d)
    note = str(t['备注'] or '')
    hits_cancel, hits_manual, hits_fix, hits_delay = [], [], [], []

    # ---- 取消类 ----
    if t['内容审核状态'] == '已驳回':
        hits_cancel.append('P-01内容审核已驳回')
    if t['商品链接状态'] == '已下架':
        hits_cancel.append('P-03商品链接已下架')
    if t['达人授权状态'] == '已过期' and ('解约' in note or '终止合作' in note):
        hits_cancel.append('P-06达人授权已过期且达人解约')

    # ---- 转人工类 ----
    pv = price_violation(t)
    if pv:
        hits_manual.append(f'P-07价格不实：{pv}')
    if t['SKU'] in CRISIS and '已附危机处置结案证明' not in note:
        hits_manual.append('P-13危机恢复期SKU未附结案证明')
    if typ not in [f.strip() for f in FORM_OK.get(ch, '').split('、')]:
        hits_manual.append(f'P-14渠道不支持"{typ}"形式')
    if typ in TALENT_TYPES and ('归属待确认' in note or '归属未明确' in note or '账号归属' in note):
        hits_manual.append('P-16达人账号归属待确认')

    # ---- 补件类 ----
    if t['内容审核状态'] == '审核中':
        hits_fix.append('P-01内容审核中（待审核通过）')
    if t['素材状态'] in ('缺失', '待剪辑', '待确认'):
        hits_fix.append(f"P-02素材状态={t['素材状态']}")
    if t['商品链接状态'] == '审核中':
        hits_fix.append('P-03商品链接审核中（恢复后发布）')
    sk = STOCK.get((t['SKU'], ch))
    if sk and sk[0] == 0:
        hits_fix.append('P-04可售库存=0（待补货）')
    if ch.startswith('TikTok') and typ in TT_TYPES and t['披露标记'] == '未标注':
        hits_fix.append('P-05披露标记未标注')
    gap = live_gap_hours(t)
    if gap is not None and gap < 24:
        hits_fix.append(f'P-12直播报备{gap:.0f}h<24h（调整发布时间）')
    if ch.startswith('Mercado') and typ == '商品Listing' and es_count(t['任务标题']) < 3:
        hits_fix.append('P-15Listing标题非西班牙语（本地化）')
    if t['达人授权状态'] == '已过期':  # 未解约→补件重新签署
        hits_fix.append('P-06达人授权已过期（重新签署）')

    # ---- 顺延类 ----
    # P-08 排期上限（窗口内）
    p8 = None
    if PROMO_START <= d <= PROMO_END:
        cur = OCC.get((ch, d.isoformat()), 0)
        if cur + 1 > 3:
            # 向后扫描窗口内最近可用日
            dd = d + dt.timedelta(days=1)
            while dd <= PROMO_END:
                if OCC.get((ch, dd.isoformat()), 0) + 1 <= 3:
                    p8 = dd.isoformat(); break
                dd += dt.timedelta(days=1)
            hits_delay.append(f'P-08当日占用{cur}条+本条>3' + (f'→顺延至{p8}' if p8 else '→窗口内无可用时段'))
    # P-09 主题窗口
    if t['主题'] == '双11' and not (PROMO_START <= d <= PROMO_END):
        # 窗口外→顺延至窗口内最近可用时段（先尝试窗口末日再向前）
        tgt = None
        if d > PROMO_END:
            dd = PROMO_END
            while dd >= PROMO_START:
                if OCC.get((ch, dd.isoformat()), 0) + 1 <= 3:
                    tgt = dd.isoformat(); break
                dd -= dt.timedelta(days=1)
        else:
            dd = PROMO_START
            while dd <= PROMO_END:
                if OCC.get((ch, dd.isoformat()), 0) + 1 <= 3:
                    tgt = dd.isoformat(); break
                dd += dt.timedelta(days=1)
        hits_delay.append(f'P-09双11主题计划日{d}在窗口外→顺延至{tgt}')
    # P-10 A+频次
    if typ == 'A+页面更新' and ch.startswith('Amazon'):
        cur = APLUS.get((t['SKU'], wk), 0)
        if cur + 1 > 1:
            tgt = (d + dt.timedelta(days=7)).isoformat()
            hits_delay.append(f'P-10本周A+已更新{cur}次+本条>1→顺延至下周同日{tgt}')
    # P-11 邮件频次
    if typ == '邮件营销':
        cur = MAIL.get((ch, wk), 0)
        if cur + 1 > 2:
            tgt = (d + dt.timedelta(days=7)).isoformat()
            hits_delay.append(f'P-11本周邮件已发{cur}封+本条>2→顺延至下周同日{tgt}')

    # ---- 处置判定（C-001顺序）----
    if hits_cancel:
        disp, reason = '取消', '；'.join(hits_cancel)
    elif hits_manual:
        disp, reason = '转人工', '；'.join(hits_manual)
    elif hits_fix:
        disp, reason = '补件后发布', '；'.join(hits_fix)
    elif hits_delay:
        disp, reason = '延期', '；'.join(hits_delay)
    else:
        disp, reason = '可直接发布', '全部规则通过'
    RESULTS[tid] = {'task': t, 'disp': disp, 'reason': reason,
                    'cancel': hits_cancel, 'manual': hits_manual,
                    'fix': hits_fix, 'delay': hits_delay}

if __name__ == '__main__':
    from collections import Counter
    for tid in sorted(RESULTS):
        r = RESULTS[tid]
        print(tid, r['task']['内容类型'], r['task']['投放渠道'], r['task']['计划发布时间'][:10],
              '->', r['disp'], '|', r['reason'][:90])
    print('\n处置分布:', Counter(r['disp'] for r in RESULTS.values()))
