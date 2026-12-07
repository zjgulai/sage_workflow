#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务2 7705056270022070026 双11社媒内容发布排期 — 数据构建+排期引擎+交付物"""
import os, sys, json, pickle, datetime as dt
from collections import defaultdict
from openpyxl import Workbook

TMP = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W36
import wave46_common as W46


def sheet(wb, name, headers, rows, widths, title, notes=None, freeze=4, warn_col=None):
    ws = wb.create_sheet(name)
    W36.style_sheet(ws, headers, rows, widths, title, notes=notes,
                    freeze=freeze, warn_col=warn_col)
    return ws

ANS = os.path.dirname(TMP)
ATT = os.path.join(ANS, 'attachments')
DEL = os.path.join(ANS, 'deliverables')

W0, W1 = dt.date(2025, 11, 1), dt.date(2025, 11, 21)
PEAK = {dt.date(2025, 11, 11), dt.date(2025, 11, 12), dt.date(2025, 11, 13)}
SOCIAL = {'TT-US', 'TT-UK', 'IG-US', 'IG-EU'}
# 渠道槽位：日上限/周上限/峰值日上限/峰值日允许类型(None=不受峰值限制)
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
SKU_GAP = 7  # 同渠道同SKU最小间隔(天)
# 达人档期（附件02权威表）
INFL = {'DU-TT1': (dt.date(2025, 11, 5), dt.date(2025, 11, 8)),
        'DU-TT2': (dt.date(2025, 11, 10), dt.date(2025, 11, 14)),
        'DU-IG1': (dt.date(2025, 11, 12), dt.date(2025, 11, 16))}


def iso_week(d):
    y, w, _ = d.isocalendar()
    return f'{y}-W{w:02d}'


def parse_day(s):
    return dt.date.fromisoformat(s)


def compute_windows(item):
    """最早可发日/截止日：素材就绪+制作周期；达人档期取交集。"""
    ready = parse_day(item['素材就绪日'])
    lead = int(item['制作周期天数'])
    earliest = max(ready + dt.timedelta(days=lead), W0)
    deadline = min(parse_day(item['截止日']), W1)
    cid = item['内容编号']
    if cid in INFL:
        ws, we = INFL[cid]
        earliest = max(earliest, ws)
        deadline = min(deadline, we)
    return earliest, deadline


def can_place(item, d, day_cnt, week_cnt, last_sku_date):
    """单点判定：日/周/峰值/类型/SKU间隔。返回(ok, reason_if_fail)"""
    ch, ctype, sku = item['渠道code'], item['内容类型'], item['关联SKU']
    cap = CH_CAP[ch]
    if d in PEAK and ch in SOCIAL:
        if ctype not in cap['peak_types']:
            return False, '峰值日类型限制'
        if day_cnt.get((ch, d), 0) >= cap['peak_day']:
            return False, '峰值日槽位已满'
    if day_cnt.get((ch, d), 0) >= cap['day']:
        return False, '渠道日槽位已满'
    if week_cnt.get((ch, iso_week(d)), 0) >= cap['week']:
        return False, '渠道周槽位已满'
    prevs = last_sku_date.get((ch, sku), [])
    # SC-007 间隔为对称约束：贪心按评分序出队，已排条目可能晚于候选日，须取绝对差并核对全部历史日期
    if any(abs((d - p).days) < SKU_GAP for p in prevs):
        return False, '同渠道同SKU间隔不足7天'
    return True, ''


def schedule(items):
    """SC-006贪心：优先级desc→截止日asc→最早可发日asc→编号asc；逐日取首个可行日。"""
    enriched = []
    for it in items:
        e, dl = compute_windows(it)
        enriched.append({**it, '最早可发日': e.isoformat(), '有效截止日': dl.isoformat()})
    order = sorted(enriched, key=lambda x: (-x['优先级评分'], x['有效截止日'],
                                            x['最早可发日'], x['内容编号']))
    day_cnt, week_cnt = defaultdict(int), defaultdict(int)
    last_sku_date = {}
    assigned, unassigned = [], []
    for it in order:
        e, dl = parse_day(it['最早可发日']), parse_day(it['有效截止日'])
        if e > dl or e > W1:
            unassigned.append({**it, '排定日期': '', '未排入原因':
                               '素材就绪/制作周期/达人档期导致最早可发日晚于截止日'})
            continue
        fail_why = defaultdict(int)
        placed = None
        d = e
        while d <= dl and d <= W1:
            ok, why = can_place(it, d, day_cnt, week_cnt, last_sku_date)
            if ok:
                placed = d
                break
            fail_why[why] += 1
            d += dt.timedelta(days=1)
        if placed is None:
            reason = max(fail_why.items(), key=lambda kv: kv[1])[0] if fail_why else '无可用槽位'
            unassigned.append({**it, '排定日期': '', '未排入原因': reason})
        else:
            it2 = {**it, '排定日期': placed.isoformat(), '未排入原因': ''}
            assigned.append(it2)
            day_cnt[(it['渠道code'], placed)] += 1
            week_cnt[(it['渠道code'], iso_week(placed))] += 1
            last_sku_date.setdefault((it['渠道code'], it['关联SKU']), []).append(placed)
    return assigned, unassigned


def hist_baseline(perf):
    """附件03：渠道×内容类型 历史基线（2025-08-01~10-31）"""
    agg = defaultdict(lambda: {'n': 0, 'imp': 0, 'eng': 0.0, 'clk': 0, 'ord': 0,
                               'gmv': 0.0, 'inter': 0})
    for p in perf:
        k = (p['渠道'], p['渠道code'], p['内容类型'])
        a = agg[k]
        inter = p['点赞'] + p['评论'] + p['分享']
        a['n'] += 1; a['imp'] += p['曝光']; a['eng'] += inter / p['曝光']
        a['clk'] += p['点击']; a['ord'] += p['归因订单']; a['gmv'] += p['GMV']
        a['inter'] += inter
    rows = []
    for (ch_name, ch_code, ctype), a in sorted(agg.items()):
        if a['n'] < 5:
            continue
        rows.append({'渠道': ch_name, '渠道code': ch_code, '内容类型': ctype,
                     '样本数': a['n'], '总曝光': a['imp'], '总互动': a['inter'],
                     '总点击': a['clk'], '总归因订单': a['ord'], '总GMV_USD': round(a['gmv'], 2),
                     '平均互动率': round(a['eng'] / a['n'], 4),
                     '平均CTR': round(a['clk'] / a['imp'], 4),
                     '平均CVR': round(a['ord'] / a['clk'], 4) if a['clk'] else 0,
                     '千次曝光GMV': round(a['gmv'] / a['imp'] * 1000, 2)})
    return rows


def main():
    with open('/Users/pray/project/xpert/tmp/wave46_universe.pkl', 'rb') as f:
        u = pickle.load(f)
    items = u['backlog_du11']
    print(f'backlog: {len(items)}')
    assigned, unassigned = schedule(items)
    print(f'assigned: {len(assigned)}  unassigned: {len(unassigned)}')
    for x in unassigned:
        print('  unassigned:', x['内容编号'], x['渠道code'], x['主题'],
              x['最早可发日'], '->', x['有效截止日'], '|', x['未排入原因'])

    # ---------- 附件 ----------
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '需求清单',
          ['内容编号', '渠道', '渠道code', '内容类型', '主题', '关联SKU', '目标人群段',
           '优先级评分', '素材就绪日', '制作周期天数', '截止日', '备注'],
          [[i['内容编号'], i['渠道'], i['渠道code'], i['内容类型'], i['主题'], i['关联SKU'],
            i['目标人群段'], i['优先级评分'], i['素材就绪日'], i['制作周期天数'],
            i['截止日'], i['备注']] for i in items],
          [10, 20, 10, 12, 14, 12, 14, 10, 12, 12, 12, 46],
          '附件01 双11社媒内容需求清单（2025-11-01~11-21排期输入）',
          notes=['优先级评分由内容团队按历史表现+大促节点综合评定（0-100）；'
                 '素材就绪日为素材/脚本/拍摄素材最早可开工日；制作周期天数=素材就绪到可发布的自然日数；'
                 '达人合作内容的档期约束见附件02达人档期表；截止日为空窗口则默认11-21。'])
    wb.save(os.path.join(ATT, '附件01_双11内容需求清单.xlsx'))

    infl_rows = []
    for cid, (s, e) in INFL.items():
        it = next(x for x in items if x['内容编号'] == cid)
        infl_rows.append([cid, it['渠道'], it['主题'], s.isoformat(), e.isoformat(),
                          '发布日必须落在档期窗口内', it['备注']])
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '达人档期',
          ['内容编号', '渠道', '主题', '档期开始', '档期结束', '约束说明', '备注'],
          infl_rows, [10, 20, 14, 12, 12, 30, 50],
          '附件02 达人合作档期表（排期硬约束）',
          notes=['仅达人合作内容受档期约束；档期外发布视为违约，须重新谈档。'])
    sheet(wb, '团队产能',
          ['角色', '人数', '日产能(条)', '周产能(条)', '职责说明'],
          [['脚本策划', 1, 2, 10, '选题脚本/分镜/文案'],
           ['拍摄剪辑', 2, 2, 10, '实拍+剪辑+字幕包装'],
           ['内容审核', 1, 4, 20, '合规/事实核查/品牌调性'],
           ['社媒运营', 2, 6, 30, '排期发布/数据回收/评论维护']],
          [14, 8, 12, 12, 40],
          '附件02 内容团队产能',
          notes=['产能为理论上限；大促期(11-08~11-21)审核人力扩充至2人，日产能升至8条；'
                 '排期以渠道槽位与SKU间隔为硬约束，产能约束已在制作周期天数中体现。'],
          freeze=3)
    wb.save(os.path.join(ATT, '附件02_内容团队产能与达人档期.xlsx'))

    base = hist_baseline(u['perf'])
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '表现基线',
          ['渠道', '渠道code', '内容类型', '样本数', '总曝光', '总互动', '总点击',
           '总归因订单', '总GMV_USD', '平均互动率', '平均CTR', '平均CVR', '千次曝光GMV'],
          [[r['渠道'], r['渠道code'], r['内容类型'], r['样本数'], r['总曝光'], r['总互动'],
            r['总点击'], r['总归因订单'], r['总GMV_USD'], r['平均互动率'], r['平均CTR'],
            r['平均CVR'], r['千次曝光GMV']] for r in base],
          [20, 10, 12, 8, 12, 10, 10, 12, 14, 12, 10, 10, 14],
          '附件03 历史内容表现基线（2025-08-01~10-31）',
          notes=['样本数<5的渠道×类型组合不纳入基线；'
                 '平均互动率=(点赞+评论+分享)/曝光；平均CTR=点击/曝光；平均CVR=归因订单/点击；'
                 '千次曝光GMV=总GMV/总曝光×1000，GMV已折USD。'])
    wb.save(os.path.join(ATT, '附件03_历史内容表现基线.xlsx'))

    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '排期规则',
          ['规则编号', '规则名称', '规则内容', '参数/阈值'],
          [
              ['SC-001', '排期窗口', '本次排期覆盖2025-11-01至2025-11-21共21天（双11大促周期）', '起止日固定'],
              ['SC-002', '渠道日槽位', '各渠道每日最多发布条数：TT-US≤2、TT-UK≤1、IG-US≤1、IG-EU≤1、YT-US≤1、SF-US≤1、SF-EU≤1、ML-MX≤1', '日上限见右'],
              ['SC-003', '渠道周槽位', '各渠道每ISO周最多发布条数：TT-US≤12、TT-UK≤6、IG-US≤6、IG-EU≤5、YT-US≤2、SF-US≤2、SF-EU≤1、ML-MX≤1', '周上限见右'],
              ['SC-004', '大促峰值日限制', '2025-11-11~11-13为峰值日：社媒渠道(TT/IG)当日每渠道≤1条且仅限短视频/直播切片(IG仅短视频)；YT/SF/ML不受峰值限制', '峰值日3天'],
              ['SC-005', '最早可发日', '最早可发日=max(素材就绪日+制作周期天数, 2025-11-01)；达人合作内容再取max(档期开始日)', '自然日'],
              ['SC-006', '排期分配算法', '①计算每条内容最早可发日与有效截止日=min(截止日,2025-11-21,达人档期结束)；②全部内容按优先级评分降序→有效截止日升序→最早可发日升序→内容编号升序排序；③逐条扫描[最早可发日,有效截止日]内每日，取首个满足SC-002~005与SC-007的日期排入；④窗口内无可行日→未排入并注明主因', '贪心确定性算法'],
              ['SC-007', '同渠道同SKU间隔', '同一渠道同一关联SKU两次发布间隔≥7天（按排定日期计算）', '间隔7天'],
              ['SC-008', '未排入处理', '未排入内容须在清单中注明原因（时间窗冲突/槽位满/SKU间隔/峰值限制）与建议（顺延至12月第一周/替换素材/放弃）', '必须注明'],
          ],
          [10, 18, 90, 40],
          '附件04 双11内容排期规则（SC-001~008）',
          notes=['本规则为排期唯一权威依据；所有排定日期必须可由SC-006算法从附件01~03独立复算。'])
    wb.save(os.path.join(ATT, '附件04_排期规则SC-001~008.xlsx'))

    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '渠道规范',
          ['渠道', '市场', '主打类型', '日常频次建议', '内容时长/规格', '禁发/合规要点'],
          [['TikTok Shop US', 'US', '短视频15-60s/直播切片', '1-2条/日', '竖屏9:16，字幕必备', '禁绝对化用语；价格需标注"双11价"'],
           ['TikTok Shop UK', 'UK', '短视频15-60s/直播切片', '1条/日', '竖屏9:16', '禁绝对化用语；GBP计价'],
           ['Instagram US', 'US', '图文轮播/Reels', '1条/日', '轮播≤10页；Reels≤90s', '禁医疗暗示；#ad须标注达人合作'],
           ['Instagram EU', 'EU', '图文轮播/Reels', '1条/日', '轮播≤10页；Reels≤90s', 'GDPR受众授权；禁医疗暗示'],
           ['YouTube US', 'US', '长视频测评3-8min', '每周≤2条', '横屏16:9，前3秒钩子', '测评须标注样品来源；禁虚假对比'],
           ['Shopify US 独立站', 'US', '博客文章/商品视频', '每周≤2篇', '博客800-1500字；视频≤60s', 'SEO标题规范；价格与Listing一致'],
           ['Shopify EU 独立站', 'EU', '博客文章/商品视频', '每周≤1篇', '博客800-1500字', '多语言版本；价格与Listing一致'],
           ['Mercado Libre MX', 'MX', '商品视频/图文轮播', '每周≤1条', '视频≤45s；西语文案', '西语母语审核；禁夸大功效']],
          [20, 8, 18, 14, 24, 40],
          '附件05 渠道内容规范要点',
          notes=['规范为发布前检查项；达人合作内容须在文案中标注合作关系。'])
    wb.save(os.path.join(ATT, '附件05_渠道内容规范.xlsx'))

    # ---------- 交付物 ----------
    allr = sorted(assigned + unassigned,
                  key=lambda x: (x['排定日期'] or '9999', x['渠道code'], x['内容编号']))
    wb = Workbook(); wb.remove(wb.active)
    sheet(wb, '排期总表',
          ['内容编号', '渠道', '内容类型', '主题', '关联SKU', '目标人群段', '优先级评分',
           '素材就绪日', '制作周期天数', '最早可发日', '有效截止日', '排定日期', '状态', '未排入原因'],
          [[x['内容编号'], x['渠道'], x['内容类型'], x['主题'], x['关联SKU'], x['目标人群段'],
            x['优先级评分'], x['素材就绪日'], x['制作周期天数'], x['最早可发日'],
            x['有效截止日'], x['排定日期'],
            '已排期' if x['排定日期'] else '未排入', x['未排入原因']] for x in allr],
          [10, 20, 12, 14, 12, 14, 10, 12, 12, 12, 12, 12, 8, 30],
          '双11社媒内容发布排期总表（2025-11-01~11-21）',
          notes=['排定日期由SC-006算法生成；已排期=状态"已排期"；未排入见"未排入清单"表。'],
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
          notes=['峰值日11-11~13社媒渠道仅短视频/直播切片；空白=当日无排期。'],
          freeze=1)

    sheet(wb, '未排入清单',
          ['内容编号', '渠道', '内容类型', '主题', '优先级评分', '最早可发日',
           '有效截止日', '未排入原因', '处理建议'],
          [[x['内容编号'], x['渠道'], x['内容类型'], x['主题'], x['优先级评分'],
            x['最早可发日'], x['有效截止日'], x['未排入原因'],
            '顺延至12月第一周重新排期' if '素材' not in x['未排入原因'] else '补齐素材后顺延']
           for x in unassigned],
          [10, 20, 12, 14, 10, 12, 12, 34, 26],
          '未排入内容清单及原因',
          notes=['未排入=在[最早可发日,有效截止日]窗口内无可行槽位；原因取扫描期间出现频次最高的约束。'],
          warn_col=7)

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
          '渠道×周槽位利用率',
          notes=['可用槽位=min(日上限×周天数, 周上限)；峰值日限制不改变槽位总量上限。'],
          freeze=3)

    sheet(wb, '口径说明',
          ['项目', '说明'],
          [['排期窗口', '2025-11-01~11-21共21天，覆盖双11预热(11-01~07)+爆发(11-08~13)+尾期(11-14~21)'],
           ['最早可发日', 'max(素材就绪日+制作周期天数, 11-01)；达人内容再取max(档期开始)'],
           ['有效截止日', 'min(需求清单截止日, 11-21, 达人档期结束)'],
           ['分配顺序', '优先级评分降序→有效截止日升序→最早可发日升序→内容编号升序'],
           ['槽位约束', '日上限+周上限+峰值日(11-11~13)类型与条数限制+同渠道同SKU≥7天间隔'],
           ['峰值日规则', '11-11~13社媒渠道(TT/IG)每日≤1条且仅短视频/直播切片(IG仅短视频)；YT/SF/ML不受限'],
           ['未排入判定', '窗口内无可行日；原因=扫描期出现频次最高的约束类型'],
           ['利用率分母', '可用槽位=min(日上限×周天数, 周上限)，按渠道×ISO周统计'],
           ['达人档期', 'DU-TT1:11-05~08、DU-TT2:11-10~14、DU-IG1:11-12~16，发布日必须落在窗口内']],
          [16, 110],
          '排期口径说明', notes=['所有数字可由附件01~05按SC-001~008独立复算。'])
    wb.save(os.path.join(DEL, '2025年双11社媒内容发布排期表.xlsx'))

    # ---------- derived ----------
    derived = {
        'window': ['2025-11-01', '2025-11-21'],
        'n_items': len(items), 'n_assigned': len(assigned), 'n_unassigned': len(unassigned),
        'schedule': [{'id': x['内容编号'], 'ch': x['渠道code'], 'date': x['排定日期'],
                      'ctype': x['内容类型'], 'topic': x['主题'], 'sku': x['关联SKU'],
                      'score': x['优先级评分'], 'earliest': x['最早可发日'],
                      'deadline': x['有效截止日']} for x in assigned],
        'unassigned': [{'id': x['内容编号'], 'ch': x['渠道code'], 'reason': x['未排入原因'],
                        'earliest': x['最早可发日'], 'deadline': x['有效截止日'],
                        'score': x['优先级评分'], 'topic': x['主题']} for x in unassigned],
        'utilization': [{'ch': r[0], 'week': r[2], 'used': r[4], 'cap': r[5],
                         'rate': r[6]} for r in util_rows],
        'hist_baseline_n': len(base),
    }
    with open(os.path.join(TMP, 'derived.json'), 'w') as f:
        json.dump(derived, f, ensure_ascii=False, indent=1)
    print('derived saved; assigned', len(assigned), 'unassigned', len(unassigned))


if __name__ == '__main__':
    main()
