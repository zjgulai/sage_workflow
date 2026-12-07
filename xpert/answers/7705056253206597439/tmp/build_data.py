#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务3 7705056253206597439 圣诞季全渠道内容日历 — 数据构建+排期引擎+交付物"""
import os, sys, json, pickle, datetime as dt
from collections import defaultdict
from openpyxl import Workbook

TMP = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W36
import wave46_common as W46

ANS = os.path.dirname(TMP)
ATT = os.path.join(ANS, 'attachments')
DEL = os.path.join(ANS, 'deliverables')

W0, W1 = dt.date(2025, 12, 1), dt.date(2025, 12, 31)
# 主题周（XM-002）
THEME_WEEK = {1: (dt.date(2025, 12, 1), dt.date(2025, 12, 7)),
              2: (dt.date(2025, 12, 8), dt.date(2025, 12, 14)),
              3: (dt.date(2025, 12, 15), dt.date(2025, 12, 21)),
              4: (dt.date(2025, 12, 22), dt.date(2025, 12, 31))}
BLACKOUT = {dt.date(2025, 12, 24), dt.date(2025, 12, 25)}   # 节日高峰日
SOCIAL = {'TT-US', 'TT-UK', 'IG-US', 'IG-EU'}
CH_CAP = {
    'TT-US':  {'day': 2, 'week': 12, 'peak_day': 1, 'peak_types': ['短视频', '直播切片']},
    'TT-UK':  {'day': 1, 'week': 6,  'peak_day': 1, 'peak_types': ['短视频', '直播切片']},
    'IG-US':  {'day': 1, 'week': 6,  'peak_day': 1, 'peak_types': ['短视频']},
    'IG-EU':  {'day': 1, 'week': 5,  'peak_day': 1, 'peak_types': ['短视频']},
    'YT-US':  {'day': 1, 'week': 2,  'peak_day': 1, 'peak_types': None},
    'SF-US':  {'day': 1, 'week': 2,  'peak_day': 1, 'peak_types': None},
    'SF-EU':  {'day': 1, 'week': 1,  'peak_day': 1, 'peak_types': None},
    'ML-MX':  {'day': 1, 'week': 1,  'peak_day': 1, 'peak_types': None},
}
SKU_GAP = 7


def sheet(wb, name, headers, rows, widths, title, notes=None, freeze=4, warn_col=None):
    ws = wb.create_sheet(name)
    W36.style_sheet(ws, headers, rows, widths, title, notes=notes,
                    freeze=freeze, warn_col=warn_col)
    return ws


def iso_week(d):
    y, w, _ = d.isocalendar()
    return f'{y}-W{w:02d}'


def parse_day(s):
    return dt.date.fromisoformat(s)


def base_earliest(item):
    return max(parse_day(item['素材就绪日']) + dt.timedelta(days=int(item['制作周期天数'])), W0)


def can_place(item, d, day_cnt, week_cnt, last_sku_date):
    """XM-003/004/008 单点判定"""
    ch, ctype, sku = item['渠道code'], item['内容类型'], item['关联SKU']
    cap = CH_CAP[ch]
    if item['内容属性'] == '促销引流' and d in BLACKOUT:
        return False, '节日高峰日禁促销引流'
    if d in BLACKOUT and ch in SOCIAL:
        if ctype not in cap['peak_types']:
            return False, '节日高峰日类型限制'
        if day_cnt.get((ch, d), 0) >= cap['peak_day']:
            return False, '节日高峰日槽位已满'
    if day_cnt.get((ch, d), 0) >= cap['day']:
        return False, '渠道日槽位已满'
    if week_cnt.get((ch, iso_week(d)), 0) >= cap['week']:
        return False, '渠道周槽位已满'
    prevs = last_sku_date.get((ch, sku), [])
    # XM-008 间隔为对称约束：贪心按评分序出队，已排条目可能晚于候选日，须取绝对差并核对全部历史日期
    if any(abs((d - p).days) < SKU_GAP for p in prevs):
        return False, '同渠道同SKU间隔不足7天'
    return True, ''


def try_place(item, lo, hi, day_cnt, week_cnt, last_sku_date):
    """扫描[lo,hi]∩[W0,W1]取首个可行日；返回(date, fail_reasons)"""
    lo = max(lo, W0); hi = min(hi, W1)
    fail = defaultdict(int)
    d = lo
    while d <= hi:
        ok, why = can_place(item, d, day_cnt, week_cnt, last_sku_date)
        if ok:
            return d, fail
        fail[why] += 1
        d += dt.timedelta(days=1)
    return None, fail


def occupy(item, d, day_cnt, week_cnt, last_sku_date):
    day_cnt[(item['渠道code'], d)] += 1
    week_cnt[(item['渠道code'], iso_week(d))] += 1
    last_sku_date.setdefault((item['渠道code'], item['关联SKU']), []).append(d)


def schedule(items):
    """XM-009：先排非派生(主内容)，再排派生；排序=优先级desc→目标周asc→最早可发日asc→编号asc"""
    masters = [i for i in items if i['是否派生内容'] == '否']
    derived = [i for i in items if i['是否派生内容'] == '是']
    day_cnt, week_cnt = defaultdict(int), defaultdict(int)
    last_sku_date = {}
    assigned, unassigned = [], []

    def enrich(it, lo, hi):
        return {**it, '排定日期': '', '未排入原因': '',
                '最早可发日': lo.isoformat(), '窗口下界': lo.isoformat(),
                '窗口上界': hi.isoformat()}

    # ---- 第一阶段：主内容 ----
    order = sorted(masters, key=lambda x: (-x['优先级评分'], x['目标周'],
                                           base_earliest(x).isoformat(), x['内容编号']))
    master_date = {}
    for it in order:
        e = base_earliest(it)
        ws, we = THEME_WEEK[it['目标周']]
        lo, hi = max(e, ws), min(we, W1)
        if lo > hi:
            unassigned.append(enrich(it, lo, hi) | {'未排入原因': '素材就绪/制作周期导致最早可发日晚于目标周'})
            continue
        d, fail = try_place(it, lo, hi, day_cnt, week_cnt, last_sku_date)
        if d is None:
            reason = max(fail.items(), key=lambda kv: kv[1])[0] if fail else '无可用槽位'
            unassigned.append(enrich(it, lo, hi) | {'未排入原因': reason})
        else:
            row = enrich(it, lo, hi) | {'排定日期': d.isoformat()}
            assigned.append(row)
            master_date[it['内容编号']] = d
            occupy(it, d, day_cnt, week_cnt, last_sku_date)

    # ---- 第二阶段：派生内容 ----
    order2 = sorted(derived, key=lambda x: (-x['优先级评分'], x['目标周'],
                                            base_earliest(x).isoformat(), x['内容编号']))
    for it in order2:
        mid = it['主内容编号']
        if mid not in master_date:
            unassigned.append(enrich(it, base_earliest(it), W1) |
                              {'未排入原因': f'主内容{mid}未排入，派生窗口无法确定'})
            continue
        md = master_date[mid]
        e = max(base_earliest(it), md + dt.timedelta(days=1))
        ws, we = THEME_WEEK[it['目标周']]
        hi = min(we, W1, md + dt.timedelta(days=3))
        lo = max(e, ws)
        if lo > hi:
            unassigned.append(enrich(it, lo, hi) |
                              {'未排入原因': '主内容发布日距目标周末尾不足，派生1~3天窗口与目标周无交集'})
            continue
        d, fail = try_place(it, lo, hi, day_cnt, week_cnt, last_sku_date)
        if d is None:
            reason = max(fail.items(), key=lambda kv: kv[1])[0] if fail else '无可用槽位'
            unassigned.append(enrich(it, lo, hi) | {'未排入原因': reason})
        else:
            row = enrich(it, lo, hi) | {'排定日期': d.isoformat()}
            assigned.append(row)
            occupy(it, d, day_cnt, week_cnt, last_sku_date)

    return assigned, unassigned


def main():
    with open('/Users/pray/project/xpert/tmp/wave46_universe.pkl', 'rb') as f:
        u = pickle.load(f)
    items = u['backlog_xmas']
    print(f'backlog: {len(items)} (derived={sum(1 for i in items if i["是否派生内容"]=="是")})')
    assigned, unassigned = schedule(items)
    print(f'assigned: {len(assigned)}  unassigned: {len(unassigned)}')
    for x in unassigned:
        print('  unassigned:', x['内容编号'], x['渠道code'], x['主题'],
              x['窗口下界'], '->', x['窗口上界'], '|', x['未排入原因'])

    # ---------- 附件01 需求清单 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '需求清单',
          ['内容编号', '渠道', '渠道code', '内容类型', '主题', '关联SKU', '目标人群段',
           '优先级评分', '素材就绪日', '制作周期天数', '目标周', '内容属性',
           '是否派生内容', '主内容编号', '备注'],
          [[i['内容编号'], i['渠道'], i['渠道code'], i['内容类型'], i['主题'], i['关联SKU'],
            i['目标人群段'], i['优先级评分'], i['素材就绪日'], i['制作周期天数'],
            f"W{i['目标周']}", i['内容属性'], i['是否派生内容'], i['主内容编号'],
            i['备注']] for i in items],
          [10, 20, 10, 12, 14, 12, 14, 10, 12, 12, 8, 10, 12, 12, 44],
          '附件01 圣诞季全渠道内容需求清单（2025-12-01~12-31排期输入）',
          notes=['目标周：W1=12-01~07礼品指南预热、W2=12-08~14倒计时场景、W3=12-15~21折扣预热UGC、W4=12-22~31节日当天售后；'
                 '内容属性∈{促销引流,种草测评,节日问候,售后关怀}；派生内容须在主内容发布后1~3天内发布；'
                 '优先级评分0-100由内容团队按历史表现+节日节点评定。'])
    wb.save(os.path.join(ATT, '附件01_圣诞季内容需求清单.xlsx'))

    # ---------- 附件02 主题周历与节日节点 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '主题周历',
          ['主题周', '日期范围', '主题定位', '内容属性导向'],
          [['W1', '2025-12-01~12-07', '礼品指南预热周', '种草测评为主，铺垫圣诞礼物清单与选购指南'],
           ['W2', '2025-12-08~12-14', '倒计时+场景灵感周', '场景种草+床品搭配+品牌故事'],
           ['W3', '2025-12-15~12-21', '折扣预热+UGC征集周', '促销预热+UGC买家秀+派生内容集中周'],
           ['W4', '2025-12-22~12-31', '节日当天+年终售后周', '节日问候+售后关怀+年终召回（12-24/25禁促销引流）']],
          [8, 20, 30, 50],
          '附件02 圣诞季主题周历（XM-002）',
          notes=['主题周为排期窗口约束；每条内容的排定日期必须落在其目标周范围内。'])
    sheet(wb, '节日节点',
          ['日期', '节点', '规则影响'],
          [['2025-12-24', '平安夜', '节日高峰日：社媒渠道每日≤1条且仅短视频/直播切片(IG仅短视频)；全渠道禁促销引流属性内容'],
           ['2025-12-25', '圣诞节', '同12-24：社媒高峰日限制+全渠道禁促销引流；节日问候向内容为主'],
           ['2025-12-26~12-31', '节后/年终周', '恢复正常槽位；售后关怀与年终召回内容集中期']],
          [14, 12, 80],
          '附件02 节日节点与黑名单规则（XM-004）',
          notes=['促销引流属性=备注或属性列标记为促销引流的内容；12-24/25当日任何渠道均不得排入。'])
    wb.save(os.path.join(ATT, '附件02_圣诞季主题周与节点.xlsx'))

    # ---------- 附件03 渠道槽位与产能 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '渠道槽位',
          ['渠道', '市场', '日上限', '周上限(ISO)', '节日高峰日上限', '高峰日允许类型'],
          [[W46.CCH_NAME[c], W46.CCH_MKT[c], CH_CAP[c]['day'], CH_CAP[c]['week'],
            CH_CAP[c]['peak_day'],
            '不限' if CH_CAP[c]['peak_types'] is None else '/'.join(CH_CAP[c]['peak_types'])]
           for c in CH_CAP],
          [20, 8, 8, 12, 14, 30],
          '附件03 渠道槽位配置（XM-003）',
          notes=['周上限按ISO周统计；节日高峰日=12-24~25；高峰日限制仅适用社媒渠道(TT/IG)，YT/SF/ML不受类型限制但促销引流仍全渠道禁发。'])
    sheet(wb, '团队产能',
          ['角色', '人数', '日产能(条)', '周产能(条)', '职责说明'],
          [['脚本策划', 1, 2, 10, '选题脚本/分镜/文案'],
           ['拍摄剪辑', 2, 2, 10, '实拍+剪辑+字幕包装'],
           ['内容审核', 1, 4, 20, '合规/事实核查/品牌调性'],
           ['社媒运营', 2, 6, 30, '排期发布/数据回收/评论维护']],
          [14, 8, 12, 12, 40],
          '附件03 内容团队产能（12月排期）',
          notes=['年终档产能不变；圣诞季内容制作高峰在11月下旬~12月中旬，素材就绪日已在需求清单体现。'],
          freeze=3)
    wb.save(os.path.join(ATT, '附件03_渠道槽位与产能.xlsx'))

    # ---------- 附件04 排期规则 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '排期规则',
          ['规则编号', '规则名称', '规则内容', '参数/阈值'],
          [
              ['XM-001', '排期窗口', '本次排期覆盖2025-12-01至2025-12-31共31天（圣诞季全渠道周期）', '起止日固定'],
              ['XM-002', '主题周约束', '每条内容的排定日期必须落在其目标周范围内：W1=12-01~07、W2=12-08~14、W3=12-15~21、W4=12-22~31', '目标周见附件01'],
              ['XM-003', '渠道槽位', '日上限：TT-US≤2、其余渠道≤1；周上限(ISO)：TT-US≤12、TT-UK≤6、IG-US≤6、IG-EU≤5、YT-US≤2、SF-US≤2、SF-EU≤1、ML-MX≤1', '见附件03'],
              ['XM-004', '节日高峰日', '12-24~12-25：①社媒渠道(TT/IG)每日≤1条且仅短视频/直播切片(IG仅短视频)，YT/SF/ML不受类型限制；②全渠道禁止排入"促销引流"属性内容', '黑名单2天'],
              ['XM-005', '最早可发日', '最早可发日=max(素材就绪日+制作周期天数, 2025-12-01)', '自然日'],
              ['XM-006', '分配顺序', '非派生内容先排：按优先级评分降序→目标周升序→最早可发日升序→内容编号升序，逐日取窗口内首个可行日；派生内容后排：同排序键，窗口=[max(最早可发日,主内容日+1), min(目标周末,12-31,主内容日+3)]', '两阶段贪心'],
              ['XM-007', '派生约束', '派生内容排定日必须∈[主内容排定日+1, 主内容排定日+3]且∈其目标周；主内容未排入则派生内容一并未排入', '跟随1~3天'],
              ['XM-008', '同渠道同SKU间隔', '同一渠道同一关联SKU两次发布间隔≥7天', '间隔7天'],
              ['XM-009', '未排入处理', '未排入内容须注明原因（时间窗冲突/槽位满/高峰日限制/SKU间隔/主内容未排入）与建议', '必须注明'],
          ],
          [10, 18, 95, 36],
          '附件04 圣诞季内容排期规则（XM-001~009）',
          notes=['本规则为排期唯一权威依据；所有排定日期必须可由XM-006算法从附件01~03独立复算。'])
    wb.save(os.path.join(ATT, '附件04_排期规则XM-001~009.xlsx'))

    # ---------- 附件05 历史基线（复用perf聚合） ----------
    from collections import defaultdict as dd
    agg = dd(lambda: {'n': 0, 'imp': 0, 'inter': 0, 'clk': 0, 'ord': 0, 'gmv': 0.0})
    for p in u['perf']:
        k = (p['渠道'], p['渠道code'], p['内容类型'])
        a = agg[k]
        a['n'] += 1; a['imp'] += p['曝光']
        a['inter'] += p['点赞'] + p['评论'] + p['分享']
        a['clk'] += p['点击']; a['ord'] += p['归因订单']; a['gmv'] += p['GMV']
    base_rows = []
    for (chn, cc, ct), a in sorted(agg.items()):
        if a['n'] < 5:
            continue
        base_rows.append([chn, cc, ct, a['n'], a['imp'], a['inter'], a['clk'],
                          a['ord'], round(a['gmv'], 2),
                          round(a['inter'] / a['imp'], 4),
                          round(a['clk'] / a['imp'], 4),
                          round(a['ord'] / a['clk'], 4) if a['clk'] else 0,
                          round(a['gmv'] / a['imp'] * 1000, 2)])
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '表现基线',
          ['渠道', '渠道code', '内容类型', '样本数', '总曝光', '总互动', '总点击',
           '总归因订单', '总GMV_USD', '平均互动率', '平均CTR', '平均CVR', '千次曝光GMV'],
          base_rows, [20, 10, 12, 8, 12, 10, 10, 12, 14, 12, 10, 10, 14],
          '附件05 历史内容表现基线（2025-08-01~10-31）',
          notes=['样本数<5不纳入；平均互动率=(点赞+评论+分享)/曝光；CTR=点击/曝光；CVR=归因订单/点击；千次曝光GMV=总GMV/总曝光×1000。'])
    wb.save(os.path.join(ATT, '附件05_历史内容表现基线.xlsx'))

    # ---------- 交付物 ----------
    allr = sorted(assigned + unassigned,
                  key=lambda x: (x['排定日期'] or '9999', x['渠道code'], x['内容编号']))
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '排期总表',
          ['内容编号', '渠道', '内容类型', '主题', '关联SKU', '目标人群段', '优先级评分',
           '目标周', '内容属性', '是否派生', '主内容编号', '窗口下界', '窗口上界',
           '排定日期', '状态', '未排入原因'],
          [[x['内容编号'], x['渠道'], x['内容类型'], x['主题'], x['关联SKU'], x['目标人群段'],
            x['优先级评分'], x['目标周'], x['内容属性'], x['是否派生内容'], x['主内容编号'],
            x['窗口下界'], x['窗口上界'], x['排定日期'],
            '已排期' if x['排定日期'] else '未排入', x['未排入原因']] for x in allr],
          [10, 20, 12, 14, 12, 14, 10, 8, 10, 10, 12, 12, 12, 12, 8, 34],
          '圣诞季全渠道内容发布排期总表（2025-12-01~12-31）',
          notes=['排定日期由XM-006两阶段算法生成；派生内容窗口=[主内容日+1,主内容日+3]∩目标周。'],
          freeze=4)

    cal = defaultdict(list)
    for x in assigned:
        cal[(x['排定日期'], x['渠道code'])].append(x['内容编号'])
    dates = [d.isoformat() for d in W46.daterange(W0, W1)]
    chs = list(CH_CAP.keys())
    cal_rows = [[d] + ['、'.join(cal.get((d, c), [])) for c in chs] for d in dates]
    sheet(wb, '发布日历',
          ['日期'] + [W46.CCH_NAME[c] for c in chs], cal_rows,
          [12] + [16] * len(chs),
          '发布日历矩阵（单元格=当日该渠道排定内容编号）',
          notes=['12-24~25节日高峰日：社媒渠道仅短视频/直播切片且≤1条/日，促销引流全渠道禁发；空白=当日无排期。'],
          freeze=1)

    sheet(wb, '未排入清单',
          ['内容编号', '渠道', '内容类型', '主题', '优先级评分', '窗口下界', '窗口上界',
           '未排入原因', '处理建议'],
          [[x['内容编号'], x['渠道'], x['内容类型'], x['主题'], x['优先级评分'],
            x['窗口下界'], x['窗口上界'], x['未排入原因'],
            '顺延至1月第一周重新排期' if '主内容' not in x['未排入原因'] else '随主内容顺延']
           for x in unassigned],
          [10, 20, 12, 14, 10, 12, 12, 36, 24],
          '未排入内容清单及原因',
          notes=['未排入=窗口内无可行槽位或派生依赖断裂；原因取约束扫描期频次最高项。'])

    # 主题周×属性分布统计
    dist_rows = []
    for wk in [1, 2, 3, 4]:
        ws_, we_ = THEME_WEEK[wk]
        for attr in ['促销引流', '种草测评', '节日问候', '售后关怀']:
            cnt = sum(1 for x in assigned if x['目标周'] == wk and x['内容属性'] == attr)
            tot = sum(1 for x in items if x['目标周'] == wk and x['内容属性'] == attr)
            dist_rows.append([f'W{wk}', f'{ws_.isoformat()}~{we_.isoformat()}', attr, tot, cnt])
    sheet(wb, '主题周分布',
          ['主题周', '日期范围', '内容属性', '需求数', '已排数'],
          dist_rows, [8, 24, 10, 8, 8],
          '主题周×内容属性排期分布',
          notes=['已排数/需求数反映各周排期完成度；W4促销引流受12-24/25黑名单挤压。'],
          freeze=3)

    util_rows = []
    weeks = sorted({iso_week(d) for d in W46.daterange(W0, W1)})
    for ch in chs:
        cap = CH_CAP[ch]
        for wk in weeks:
            wdays = [d for d in W46.daterange(W0, W1) if iso_week(d) == wk]
            used = sum(1 for x in assigned if x['渠道code'] == ch and iso_week(parse_day(x['排定日期'])) == wk)
            cap_avail = min(cap['day'] * len(wdays), cap['week'])
            util_rows.append([W46.CCH_NAME[ch], ch, wk, len(wdays), used, cap_avail,
                              round(used / cap_avail, 3) if cap_avail else 0])
    sheet(wb, '槽位利用率',
          ['渠道', '渠道code', '周', '周天数', '已排条数', '可用槽位', '利用率'],
          util_rows, [20, 10, 10, 8, 10, 10, 8],
          '渠道×ISO周槽位利用率',
          notes=['可用槽位=min(日上限×周天数, 周上限)；12月共5个ISO周(W49~W53)。'],
          freeze=3)

    sheet(wb, '口径说明',
          ['项目', '说明'],
          [['排期窗口', '2025-12-01~12-31共31天，覆盖圣诞季四个主题周'],
           ['主题周', 'W1=12-01~07礼品指南预热、W2=12-08~14倒计时场景、W3=12-15~21折扣预热UGC、W4=12-22~31节日当天售后；排定日必须∈目标周'],
           ['节日高峰日', '12-24~25：社媒渠道每日≤1条且仅短视频/直播切片(IG仅短视频)；全渠道禁促销引流属性内容'],
           ['最早可发日', 'max(素材就绪日+制作周期天数, 12-01)'],
           ['派生约束', '派生内容排定日∈[主内容日+1,主内容日+3]∩目标周；主内容未排入→派生未排入'],
           ['分配顺序', '非派生先排：优先级desc→目标周asc→最早可发日asc→编号asc；派生后排同键'],
           ['槽位约束', '日上限+ISO周上限+高峰日类型/条数限制+同渠道同SKU≥7天间隔'],
           ['未排入判定', '窗口内无可行日；原因=约束扫描期频次最高项'],
           ['利用率分母', '可用槽位=min(日上限×周天数, 周上限)，按渠道×ISO周统计']],
          [16, 110],
          '排期口径说明', notes=['所有数字可由附件01~05按XM-001~009独立复算。'])
    wb.save(os.path.join(DEL, '2025年圣诞季全渠道内容发布排期表.xlsx'))

    # ---------- derived ----------
    derived = {
        'window': ['2025-12-01', '2025-12-31'],
        'n_items': len(items),
        'n_assigned': len(assigned), 'n_unassigned': len(unassigned),
        'n_derived': sum(1 for i in items if i['是否派生内容'] == '是'),
        'schedule': [{'id': x['内容编号'], 'ch': x['渠道code'], 'date': x['排定日期'],
                      'ctype': x['内容类型'], 'topic': x['主题'], 'sku': x['关联SKU'],
                      'attr': x['内容属性'], 'week': x['目标周'], 'score': x['优先级评分'],
                      'derived': x['是否派生内容'], 'master': x['主内容编号'],
                      'lo': x['窗口下界'], 'hi': x['窗口上界']} for x in assigned],
        'unassigned': [{'id': x['内容编号'], 'ch': x['渠道code'], 'reason': x['未排入原因'],
                        'lo': x['窗口下界'], 'hi': x['窗口上界'], 'score': x['优先级评分'],
                        'topic': x['主题'], 'attr': x['内容属性'], 'week': x['目标周'],
                        'derived': x['是否派生内容'], 'master': x['主内容编号']}
                       for x in unassigned],
        'dist': dist_rows,
        'utilization': [{'ch': r[1], 'week': r[2], 'used': r[4], 'cap': r[5],
                         'rate': r[6]} for r in util_rows],
    }
    with open(os.path.join(TMP, 'derived.json'), 'w') as f:
        json.dump(derived, f, ensure_ascii=False, indent=1)
    print('derived saved; assigned', len(assigned), 'unassigned', len(unassigned))


if __name__ == '__main__':
    main()
