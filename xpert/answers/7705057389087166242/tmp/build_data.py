#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057389087166242 · 媒体关系工作流/匹配媒体沟通对象（B3）
场景：棉朵BloomBaby品牌营销中心，Q4四大沟通任务（圣诞礼品指南/黑五战报/
NB-DB03上市预热/东南亚站战略解读）需匹配媒体沟通对象。基准日2025-11-01。
输入：4项沟通任务、30家媒体机构库、18位记者联系人库、近期沟通状态快照
（沿用双11预热沟通轮台账数据）、匹配规则MATCH-01~08。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, datetime as dt
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave50_common as W50
from wave50_common import MEDIA, JOURNALISTS, MEDIA_BY_ID, BASE_DATE, style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 附件04 数据源：双11预热沟通轮台账（任务7705056692594446080归一结果） ============
# 每机构：最近有效沟通日期（合并组取最晚成员日）、最进展归一状态、主题、有效记录数、备注
# 数据来自该任务 tmp/derived.json 41条归一记录 + 原始登记核对
CONTACT = {
 'M01': dict(last='2025-10-21', status='已联系未回复', topic='双11大促预热', n=1, note=''),
 'M02': dict(last='2025-10-23', status='已回复', topic='双11大促预热', n=2, note='含刘洋未回复跟进1条'),
 'M04': dict(last='2025-10-29', status='已约稿', topic='新品预热-NB-DB03', n=1, note='11-06视频采访已排期'),
 'M05': dict(last='2025-10-29', status='已刊发', topic='新品预热-NB-DB03', n=3, note='测评稿已刊发评分4.5'),
 'M06': dict(last='2025-10-25', status='已失效', topic='新品预热-NB-DB03', n=1, note='联系人Rachel Kim已离职'),
 'M07': dict(last='2025-10-29', status='已回复', topic='双11大促预热', n=1, note=''),
 'M08': dict(last='2025-10-28', status='已约稿', topic='圣诞专题预热', n=1, note='12月专题采访已约'),
 'M09': dict(last='2025-10-28', status='已婉拒', topic='品牌故事', n=1, note=''),
 'M10': dict(last='2025-10-27', status='已联系未回复', topic='儿童房专题/家居节预热', n=1, note='另有1条待补全记录（10-30状态缺失）'),
 'M11': dict(last='2025-10-23', status='已联系未回复', topic='圣诞专题预热', n=1, note=''),
 'M12': dict(last='2025-10-26', status='已联系未回复', topic='品牌故事', n=1, note=''),
 'M13': dict(last='2025-10-29', status='已约稿', topic='品牌出海专访', n=1, note='11-05专访已约'),
 'M14': dict(last='2025-10-29', status='已刊发', topic='新品预热-NB-DB03/黑五预热', n=2, note='测评稿已刊发；另有1条渠道待补全'),
 'M17': dict(last='2025-10-31', status='已约稿', topic='双11消费数据', n=1, note='数据采访已约'),
 'M18': dict(last='2025-10-30', status='已回复', topic='跨境电商观察', n=1, note=''),
 'M19': dict(last='2025-10-29', status='已失效', topic='品牌出海观察', n=1, note='原记者已离职'),
 'M21': dict(last='2025-10-27', status='已联系未回复', topic='品牌本地报道', n=1, note=''),
 'M22': dict(last='2025-10-29', status='已婉拒', topic='圣诞专题预热', n=1, note=''),
 'M23': dict(last='2025-10-30', status='已联系未回复', topic='本地消费观察', n=1, note=''),
 'M24': dict(last='2025-10-29', status='已约稿', topic='双11大促战报', n=1, note='战报数据采访已约'),
 'M25': dict(last='2025-10-26', status='已回复', topic='双11大促战报', n=1, note=''),
 'M27': dict(last='2025-10-28', status='已刊发', topic='双11大促预热', n=1, note='通稿已刊发'),
 'M28': dict(last='2025-10-25', status='已联系未回复', topic='新品预热-NB-DB03', n=1, note=''),
}
# 无沟通记录的机构：M03,M15,M16,M20,M26,M29,M30

def days_since(iso):
    return (BASE_DATE - dt.date.fromisoformat(iso)).days

# ============ 附件01 沟通任务定义 ============
TASKS = [
 dict(tid='TASK-A', name='圣诞礼品指南专题', evt='EVT-2025-12.01',
      goal='为2025-12-01启动的圣诞礼品指南专题（联合北美3家母婴连锁店线下陈列）筛选媒体与联系人，触达C端家庭决策人',
      types=['时尚生活', '本地生活', '母婴垂直'], tiers=['T1', 'T2', 'T3'],
      topics=['家居设计', '儿童房', '收纳', 'kids rooms', 'home decor', 'kids products', '消费文化', 'lifestyle brands'],
      max_n=8, budget=15000, deadline='2025-11-20',
      msgs='F-14圣诞专题机制、NB-DB03预热卖点、F-07用户规模'),
 dict(tid='TASK-B', name='黑五预热战报', evt='黑五2025-11-28~12-02',
      goal='为黑五大促战报数据采访筛选财经/行业/母婴媒体，支撑战报数据口径发布',
      types=['财经商业', '行业垂直', '母婴垂直'], tiers=['T1', 'T2'],
      topics=['跨境电商', 'e-commerce', 'cross-border', '零售', 'retail', 'consumer', 'Amazon卖家', '选品', '产业', '出海企业', '品牌出海'],
      max_n=6, budget=12000, deadline='2025-11-15',
      msgs='F-01 GMV口径、F-02累计出货、F-10活动机制（须11-21前口径）'),
 dict(tid='TASK-C', name='NB-DB03上市预热', evt='新品上市2025-12-15',
      goal='为NB-DB03云感纸尿裤上市预热筛选母婴+科技媒体，铺垫测评与种草内容',
      types=['母婴垂直', '科技数码'], tiers=['T1', 'T2'],
      topics=['母婴消费', '用品测评', '母婴用品', 'newborn essentials', 'kids products', 'baby gear',
              'postpartum', 'pregnancy', 'new parent', '产品评测', '产品深度评测', '科技趋势', 'children health'],
      max_n=10, budget=18000, deadline='2025-11-10',
      msgs='F-03上市信息、F-04认证、F-12卖点（发布会前口径受限）'),
 dict(tid='TASK-D', name='东南亚站战略解读', evt='战略规划2026Q1',
      goal='为2026年Q1东南亚站上线规划筛选财经/科技/行业媒体做行业解读（L3信息，仅"计划"表述）',
      types=['财经商业', '科技数码', '行业垂直'], tiers=['T1', 'T2'],
      topics=['跨境电商', 'e-commerce', 'cross-border', '品牌出海', '出海企业', '商业深度', '科技产业',
              '产业', 'Amazon运营', 'startups', 'tech business', 'global business'],
      max_n=6, budget=10000, deadline='2025-11-12',
      msgs='F-05东南亚规划（L3法务审定）、F-11市场覆盖'),
]

# ============ MATCH-01~07 评分实现 ============
COOP_SCORE = lambda c: 20 if c >= 5 else 15 if c >= 3 else 10 if c >= 1 else 5
GRADE_SCORE = {'A': 15, 'B': 10, 'C': 5, '-': 0}
TIER_RANK = {'T1': 3, 'T2': 2, 'T3': 1}

def media_status(mid):
    """返回 (days, status)；无记录→(None,'无记录')"""
    c = CONTACT.get(mid)
    if not c:
        return None, '无记录'
    return days_since(c['last']), c['status']

def match_task(task):
    """对单任务执行 MATCH-01~07，返回 dict"""
    cands, excluded = [], []
    for m in MEDIA:
        # MATCH-01 类型准入 + 未建档不参与（媒体库均为已建档）
        if m['mtype'] not in task['types']:
            continue
        days, st = media_status(m['id'])
        # MATCH-03 排除规则
        if st in ('已刊发', '已约稿') and days is not None and days <= 30:
            excluded.append((m, 'EX-3a 在途稿件（%s，%d天前）' % (st, days)))
            continue
        if st == '已婉拒' and days is not None and days <= 90:
            excluded.append((m, 'EX-3b 近期婉拒（%d天前）' % days))
            continue
        if st == '已联系未回复' and days is not None and days <= 7:
            excluded.append((m, 'EX-3c 触达冷却期（未回复%d天）' % days))
            continue
        # MATCH-04 评分
        topic_hit = len(set(m['topics']) & set(task['topics']))
        topic_score = min(topic_hit, 4) * 10
        tier_score = 20 if m['tier'] in task['tiers'] else 10
        coop_score = COOP_SCORE(m['coop'])
        grade_score = GRADE_SCORE[m['grade']]
        # 状态修正
        status_adj, status_note = 0, ''
        if st == '已回复':
            status_adj, status_note = 5, '已回复+5'
        elif st == '已联系未回复' and days is not None and days > 7:
            status_adj, status_note = -10, '未回复超7天-10'
        elif st == '已失效':
            status_adj, status_note = -10, '联系人失效-10'
        elif st == '无记录':
            status_note = '无记录'
        else:
            status_note = st if st != '已联系未回复' else '已联系未回复'
        score = topic_score + tier_score + coop_score + grade_score + status_adj
        # MATCH-05 排序键：分数降序→层级→刊例价升序→机构ID
        cands.append(dict(m=m, score=score, topic_hit=topic_hit, topic_score=topic_score,
                          tier_score=tier_score, coop_score=coop_score, grade_score=grade_score,
                          status_adj=status_adj, status_note=status_note, days=days, st=st,
                          sort_key=(-score, -TIER_RANK[m['tier']], m['rate'], m['id'])))
    cands.sort(key=lambda x: x['sort_key'])
    # MATCH-07 预算与家数贪心
    selected, skipped_budget = [], []
    cum = 0
    for c in cands:
        if len(selected) >= task['max_n']:
            break
        if cum + c['m']['rate'] > task['budget']:
            skipped_budget.append(c)
            continue
        cum += c['m']['rate']
        c['cum_cost'] = cum
        selected.append(c)
    # MATCH-05/06 联系人推荐
    for c in selected:
        c['journo'] = recommend_journo(c['m']['id'], task['topics'])
    return dict(task=task, candidates=cands, excluded=excluded,
                selected=selected, skipped_budget=skipped_budget, cost=cum)

def recommend_journo(mid, topics):
    """MATCH-06：偏好话题交集最多→回复率高者；无联系人→待补全；已失效→不推荐"""
    js = [j for j in JOURNALISTS if j['mid'] == mid]
    if not js:
        return dict(name='待补全（机构前台/官网）', reason='联系人库无该机构记录', reply=None, dead=False)
    # 已失效机构：联系人不推荐
    days, st = media_status(mid)
    if st == '已失效':
        return dict(name='不推荐（原联系人已离职，待补全继任者）', reason='沟通状态=已失效', reply=None, dead=True)
    tset = set(topics)
    best = max(js, key=lambda j: (len(set(j['prefs']) & tset), j['reply']))
    hits = len(set(best['prefs']) & tset)
    reason = '偏好话题命中%d项（%s）' % (hits, '、'.join(sorted(set(best['prefs']) & tset)) or '无') if hits else '偏好话题无命中，按回复率%.0f%%推荐' % (best['reply'] * 100)
    return dict(name=best['name'], reason=reason, reply=best['reply'], dead=False,
                title=best['title'], column=best['column'])

results = [match_task(t) for t in TASKS]

for res in results:
    t = res['task']
    print('=== %s %s ===' % (t['tid'], t['name']))
    print(' 候选%d家 排除%d家 入选%d家 预算$%d 实际$%d' % (
        len(res['candidates']) + len(res['excluded']), len(res['excluded']),
        len(res['selected']), t['budget'], res['cost']))
    for c in res['selected']:
        m = c['m']
        print('  %-4s %-16s score=%2d 话题%d 层级%d 合作%d 等级%d 状态%+d | %s | %s $%d' % (
            m['id'], m['name'][:14], c['score'], c['topic_score'], c['tier_score'],
            c['coop_score'], c['grade_score'], c['status_adj'], c['status_note'],
            c['journo']['name'][:16], m['rate']))
    for m, why in res['excluded']:
        print('  排除 %-4s %-16s %s' % (m['id'], m['name'][:14], why))
    for c in res['skipped_budget']:
        print('  跳过(预算) %-4s %-16s score=%d rate=$%d' % (c['m']['id'], c['m']['name'][:14], c['score'], c['m']['rate']))

# ============ 附件01 沟通任务与目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '沟通任务'
hdr = ['任务编号', '任务名称', '关联活动', '沟通目标', '适用媒体类型', '目标层级', '关键主题（受控词）', '家数上限', '预算(USD)', '素材截止日', '核心信息']
data = [[t['tid'], t['name'], t['evt'], t['goal'], '、'.join(t['types']), '、'.join(t['tiers']),
         '、'.join(t['topics']), t['max_n'], t['budget'], t['deadline'], t['msgs']] for t in TASKS]
style_sheet(ws, hdr, data, [9, 16, 20, 56, 20, 10, 60, 9, 11, 12, 40],
 '棉朵BloomBaby · 附件01 Q4媒体沟通任务与目标（基准日2025-11-01）',
 notes=['口径说明：①"关键主题"使用受控词表，与附件02覆盖话题、附件03偏好话题同一词表；②家数上限与预算为硬约束（MATCH-07）；③素材截止日=向入选媒体发送口径素材的最后日期。'])
wb.save(os.path.join(ATT, '附件01_沟通任务与目标.xlsx'))

# ============ 附件02 媒体机构库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '媒体机构库'
hdr = ['机构ID', '机构名称', '媒体类型', '层级', '月访问量(万)', '城市', '语言', '单次合作刊例价(USD)', '集团归属', '受众画像标签', '覆盖话题', '历史合作次数', '最近联系日期', '关系等级', '简称/别名']
alias_rev = {}
for a, mid in W50.MEDIA_ALIAS.items():
    alias_rev.setdefault(mid, []).append(a)
data = []
for m in MEDIA:
    aliases = '、'.join(sorted(set(alias_rev.get(m['id'], [])) - {m['name']}))
    data.append([m['id'], m['name'], m['mtype'], m['tier'], m['uv'], m['city'], m['lang'],
                 m['rate'], m['group'], '、'.join(m['audience']), '、'.join(m['topics']),
                 m['coop'], m['last'] or '—', m['grade'], aliases])
style_sheet(ws, hdr, data, [8, 18, 10, 6, 12, 12, 8, 16, 9, 30, 30, 11, 12, 8, 30],
 '棉朵BloomBaby · 附件02 媒体机构库（PR CRM，2025-11-01版）',
 notes=['口径说明：①"覆盖话题"为受控词表，匹配时与任务关键主题做交集；②刊例价为单次合作参考价（USD），用于MATCH-07预算约束；③层级T1=权威/T2=垂直/T3=本地长尾；④集团归属用于识别同集团媒体。'])
wb.save(os.path.join(ATT, '附件02_媒体机构库.xlsx'))

# ============ 附件03 记者联系人库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '记者联系人库'
hdr = ['姓名', '所属机构ID', '所属机构', '职务', '专栏/方向', '偏好话题', '历史回复率', '最近联系日期', '联系邮箱（脱敏）']
data = [[j['name'], j['mid'], MEDIA_BY_ID[j['mid']]['name'], j['title'], j['column'],
         '、'.join(j['prefs']), '%.0f%%' % (j['reply'] * 100), j['last'], j['email']] for j in JOURNALISTS]
style_sheet(ws, hdr, data, [12, 9, 18, 16, 16, 30, 10, 12, 18],
 '棉朵BloomBaby · 附件03 媒体联系人库（2025-11-01版）',
 notes=['口径说明：①"偏好话题"为受控词表，与任务关键主题做交集；②历史回复率=历史沟通中对方有效回复占比；③联系人已失效的机构不推荐原联系人（MATCH-05）；④库外机构标记"待补全（机构前台/官网）"。'])
wb.save(os.path.join(ATT, '附件03_记者联系人库.xlsx'))

# ============ 附件04 近期沟通状态快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '沟通状态快照'
hdr = ['机构ID', '机构名称', '媒体类型', '层级', '最近沟通日期', '距基准日(天)', '归一状态', '沟通主题', '有效记录数', '备注']
data = []
for m in MEDIA:
    c = CONTACT.get(m['id'])
    if c:
        data.append([m['id'], m['name'], m['mtype'], m['tier'], c['last'], days_since(c['last']),
                     c['status'], c['topic'], c['n'], c['note']])
    else:
        data.append([m['id'], m['name'], m['mtype'], m['tier'], '—', '—', '无记录', '—', 0, '双11预热轮未触达'])
style_sheet(ws, hdr, data, [8, 18, 10, 6, 12, 11, 12, 26, 10, 40],
 '棉朵BloomBaby · 附件04 近期沟通状态快照（双11预热轮归一结果，基准日2025-11-01）',
 notes=['口径说明：①本表为双11预热媒体沟通轮（2025-10-20~11-01）归一后的机构级状态快照；②"归一状态"取该机构全部有效记录中进展最高者（进展序：已刊发>已约稿>已回复>已婉拒>已失效>已联系未回复）；③"最近沟通日期"取有效记录中最晚日期；④待补全记录不进入状态判定，见备注。'])
wb.save(os.path.join(ATT, '附件04_近期沟通状态快照.xlsx'))

# ============ 附件05 匹配规则与评分口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '匹配规则'
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
rules = [
 ['MATCH-01', '候选范围', '任务"适用媒体类型"内的已建档机构为候选池；未在附件02机构库的主体不参与匹配', '类型不符→不入候选'],
 ['MATCH-02', '层级适配分', '机构层级∈任务目标层级→20分；∉目标层级→10分（仍可入选，不硬排除）', '层级分计入总分'],
 ['MATCH-03', '排除与状态修正', 'a)距基准日≤30天内状态∈{已刊发,已约稿}→排除（在途稿件不重复触达）；b)≤90天内已婉拒→排除；c)已联系未回复且距今≤7天→排除（触达冷却）；d)已联系未回复>7天→-10分；e)已失效→-10分且联系人不推荐；f)已回复→+5分', '排除项列入排除清单并注明规则编号'],
 ['MATCH-04', '匹配评分', '匹配分=MIN(话题交集数,4)×10 + 层级分 + 合作分 + 等级分 + 状态修正；合作分=历史合作次数≥5→20/3-4→15/1-2→10/0→5；等级分=A→15/B→10/C→5/-→0；话题交集=机构覆盖话题∩任务关键主题（受控词精确匹配）', '分数越高越优先'],
 ['MATCH-05', '同分排序', '匹配分相同→层级高者优先（T1>T2>T3）→刊例价升序→机构ID升序', '排序唯一确定'],
 ['MATCH-06', '联系人推荐', '在入选机构的联系人库记录中，偏好话题与任务关键主题交集最多者优先；交集并列取历史回复率高者；无联系人记录→"待补全（机构前台/官网）"；机构状态=已失效→不推荐原联系人', '推荐结果列入联系人明细'],
 ['MATCH-07', '预算与家数约束', '按MATCH-05排序评估候选：刊例价累计超任务预算→跳过该媒体继续下一候选；入选数达任务家数上限→停止', '跳过项列入预算跳过清单'],
 ['MATCH-08', '优先级分级', '匹配分≥80→P0优先触达；60-79→P1重点跟进；<60→P2常规维护', '优先级列入匹配清单'],
 ['OUT-1', '交付要求', '输出《Q4媒体沟通对象匹配清单》：匹配结果明细（任务×媒体×联系人×分数×优先级×成本）、任务覆盖核对、排除与预算跳过清单、联系人推荐明细、预算汇总五部分', '—'],
]
style_sheet(ws, hdr, rules, [10, 16, 100, 40],
 '棉朵BloomBaby · 附件05 媒体沟通对象匹配规则（MATCH-01~08，2025-11-01版）',
 notes=['口径说明：①处理顺序=候选准入→排除判定→评分→排序→预算贪心→联系人推荐；②受控词表=附件01关键主题/附件02覆盖话题/附件03偏好话题三方共用；③同一机构可入选多个任务（不同主题），触达时按素材截止日错峰。'])
wb.save(os.path.join(ATT, '附件05_匹配规则与评分口径.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '匹配结果明细'
hdr = ['任务编号', '任务名称', '优先级', '机构ID', '媒体名称', '媒体类型', '层级', '匹配分', '话题分', '层级分', '合作分', '等级分', '状态修正', '推荐联系人', '刊例价(USD)', '入选依据']
data = []
for res in results:
    t = res['task']
    for i, c in enumerate(res['selected'], 1):
        m = c['m']
        prio = 'P0' if c['score'] >= 80 else 'P1' if c['score'] >= 60 else 'P2'
        data.append([t['tid'], t['name'], prio, m['id'], m['name'], m['mtype'], m['tier'],
                     c['score'], c['topic_score'], c['tier_score'], c['coop_score'],
                     c['grade_score'], '%+d' % c['status_adj'], c['journo']['name'], m['rate'],
                     '第%d顺位；%s' % (i, c['status_note'])])
style_sheet(ws, hdr, data, [9, 15, 7, 8, 18, 10, 6, 8, 8, 8, 8, 8, 10, 22, 11, 26],
 '棉朵BloomBaby · Q4媒体沟通对象匹配清单 · 匹配结果明细（%d条）' % sum(len(r['selected']) for r in results),
 notes=['口径说明：①匹配分=话题分+层级分+合作分+等级分+状态修正（MATCH-04）；②优先级P0≥80/P1 60-79/P2<60（MATCH-08）；③推荐联系人按MATCH-06；④刊例价为单次合作参考价，用于预算核算。'])
ws2 = wb.create_sheet('任务覆盖核对')
hdr2 = ['任务编号', '任务名称', '候选池(家)', '排除(家)', '入选(家)', '家数上限', '预算(USD)', '实际费用(USD)', '预算结余(USD)', '预算跳过(家)']
data2 = []
for res in results:
    t = res['task']
    data2.append([t['tid'], t['name'], len(res['candidates']) + len(res['excluded']), len(res['excluded']),
                  len(res['selected']), t['max_n'], t['budget'], res['cost'],
                  t['budget'] - res['cost'], len(res['skipped_budget'])])
style_sheet(ws2, hdr2, data2, [9, 16, 11, 9, 9, 9, 11, 13, 13, 12],
 '棉朵BloomBaby · 匹配清单 · 任务覆盖核对（MATCH-07）',
 notes=['口径说明：①候选池=类型准入后的机构数；②实际费用=入选媒体刊例价合计；③预算跳过=因累计费用超预算被跳过的候选数。'])
ws3 = wb.create_sheet('排除与跳过清单')
hdr3 = ['任务编号', '类型', '机构ID', '媒体名称', '匹配分', '刊例价(USD)', '排除/跳过原因']
data3 = []
for res in results:
    t = res['task']
    for m, why in res['excluded']:
        data3.append([t['tid'], '排除', m['id'], m['name'], '—', m['rate'], why])
    for c in res['skipped_budget']:
        data3.append([t['tid'], '预算跳过', c['m']['id'], c['m']['name'], c['score'], c['m']['rate'],
                      '累计费用超预算$%d（MATCH-07）' % t['budget']])
style_sheet(ws3, hdr3, data3, [9, 9, 8, 18, 8, 11, 46],
 '棉朵BloomBaby · 匹配清单 · 排除与预算跳过清单',
 notes=['口径说明：①排除=命中MATCH-03a/b/c规则；②预算跳过=排序中因累计刊例价超预算被跳过（MATCH-07）；③同一机构可因不同任务被分别排除或入选。'])
ws4 = wb.create_sheet('联系人推荐明细')
hdr4 = ['任务编号', '机构ID', '媒体名称', '推荐联系人', '联系人状态', '推荐依据', '历史回复率']
data4 = []
for res in results:
    t = res['task']
    for c in res['selected']:
        j = c['journo']
        data4.append([t['tid'], c['m']['id'], c['m']['name'], j['name'],
                      '已失效不推荐' if j.get('dead') else ('待补全' if '待补全' in j['name'] else '可推荐'),
                      j['reason'], ('%.0f%%' % (j['reply'] * 100)) if j.get('reply') else '—'])
style_sheet(ws4, hdr4, data4, [9, 8, 18, 24, 12, 50, 11],
 '棉朵BloomBaby · 匹配清单 · 联系人推荐明细（MATCH-06）',
 notes=['口径说明：①推荐=偏好话题∩任务关键主题最多、并列取回复率高者；②"待补全"=联系人库无该机构记录，触达前需补全；③"已失效不推荐"=机构沟通状态为已失效，须重新建档联系人。'])
ws5 = wb.create_sheet('预算汇总')
hdr5 = ['任务编号', '任务名称', '预算(USD)', '实际费用(USD)', '结余(USD)', '入选家数', 'P0家数', 'P1家数', 'P2家数']
data5 = []
for res in results:
    t = res['task']
    sel = res['selected']
    p0 = sum(1 for c in sel if c['score'] >= 80); p1 = sum(1 for c in sel if 60 <= c['score'] < 80); p2 = sum(1 for c in sel if c['score'] < 60)
    data5.append([t['tid'], t['name'], t['budget'], res['cost'], t['budget'] - res['cost'],
                  len(sel), p0, p1, p2])
style_sheet(ws5, hdr5, data5, [9, 16, 11, 13, 11, 9, 9, 9, 9],
 '棉朵BloomBaby · 匹配清单 · 预算汇总',
 notes=['口径说明：①实际费用=入选媒体刊例价合计（MATCH-07）；②优先级分布按MATCH-08分级。'])
wb.save(os.path.join(DEL, 'Q4媒体沟通对象匹配清单.xlsx'))

# ============ derived.json ============
derived = dict(
    base_date='2025-11-01',
    tasks=[dict(
        tid=res['task']['tid'], name=res['task']['name'],
        candidate_n=len(res['candidates']) + len(res['excluded']),
        excluded_n=len(res['excluded']), selected_n=len(res['selected']),
        cost=res['cost'], budget=res['task']['budget'],
        skipped_budget_n=len(res['skipped_budget']),
        selected=[dict(rank=i + 1, mid=c['m']['id'], name=c['m']['name'], score=c['score'],
                       topic_score=c['topic_score'], tier_score=c['tier_score'],
                       coop_score=c['coop_score'], grade_score=c['grade_score'],
                       status_adj=c['status_adj'], status_note=c['status_note'],
                       rate=c['m']['rate'], tier=c['m']['tier'], mtype=c['m']['mtype'],
                       journo=c['journo']['name'], journo_reason=c['journo']['reason'],
                       prio='P0' if c['score'] >= 80 else 'P1' if c['score'] >= 60 else 'P2')
                  for i, c in enumerate(res['selected'])],
        excluded=[dict(mid=m['id'], name=m['name'], reason=why) for m, why in res['excluded']],
        skipped_budget=[dict(mid=c['m']['id'], name=c['m']['name'], score=c['score'], rate=c['m']['rate'])
                        for c in res['skipped_budget']],
    ) for res in results],
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
