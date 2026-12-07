#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037477776461604 媒体关系工作流 > 匹配媒体沟通对象
场景：棉朵BloomBaby「BB-1000V2轻便婴儿车」2026年1月上市，发布会2025-11-15已披露
  参数（整机减重至9.2公斤/建议零售价219美元）。双11期间（基准日2025-11-20）完成
  发布期媒体清单匹配，覆盖三波次触达：
    W1 上市前市场预热稿 / W2 深度解读与测评排期 / W3 上市周跟踪稿
与参考题（7705057389087166242 Q4四任务匹配）差异：
  - 单一新品三波次触达结构（非四任务并列）；
  - 新增"口径权限"准入维度（全量/常规/受限）与"产品线专长/产品线经验"评分维度；
  - 状态排除窗口改为21/60/5天（参考题30/90/7）；
  - 匹配分7分项（主题+产品线+受众+层级+合作+等级+状态修正），优先级阈值100/75；
  - 同分排序第二键=产品线贴合度（主推>关联>无）；联系人推荐三级排序。
输入：附件01三波次任务、附件02媒体机构库（30家+产品线专长+口径权限）、
  附件03记者联系人库（18人+产品线经验）、附件04近期沟通状态快照（双11触达轮
  归一，基准日2025-11-20）、附件05规则SEL-01~08+词表。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, datetime as dt

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all
import wave50_common as W50   # 共享媒体宇宙：MEDIA/JOURNALISTS/MEDIA_BY_ID/MEDIA_ALIAS

BASE = os.path.join(ROOT, "answers", "7709037477776461604")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

MEDIA = W50.MEDIA
JOURNALISTS = W50.JOURNALISTS
MEDIA_BY_ID = W50.MEDIA_BY_ID

BASE_DATE = dt.date(2025, 11, 20)          # 跟踪/匹配基准日（发布会后5天，双11进行中）
PRODUCT = "BB-1000V2轻便婴儿车"
LAUNCH = "2026年1月"

# ============ 附件02 增量维度：产品线专长 / 口径权限 ============
# 产品线词表：婴儿车/母婴/家居/科技数码/消费/服饰/玩具/喂养
LINES = {
 'M01': ['婴儿车', '母婴', '家居'], 'M02': ['母婴', '喂养'], 'M03': ['母婴', '玩具'],
 'M04': ['婴儿车', '母婴', '服饰'], 'M05': ['婴儿车', '母婴'], 'M06': ['母婴', '服饰'],
 'M07': ['婴儿车', '母婴', '家居'], 'M08': ['家居', '消费'], 'M09': ['服饰', '家居'],
 'M10': ['家居', '母婴'], 'M11': ['家居', '母婴', '婴儿车'], 'M12': ['家居', '服饰'],
 'M13': ['科技数码', '消费'], 'M14': ['科技数码'], 'M15': ['科技数码'],
 'M16': ['科技数码', '消费'], 'M17': ['消费'], 'M18': ['消费'], 'M19': ['科技数码', '消费'],
 'M20': ['消费'], 'M21': ['消费', '母婴'], 'M22': ['母婴', '家居'], 'M23': ['消费'],
 'M24': ['消费'], 'M25': ['消费'], 'M26': ['科技数码', '消费'], 'M27': ['母婴', '消费'],
 'M28': ['母婴', '家居', '玩具'], 'M29': ['服饰', '家居', '消费'], 'M30': ['消费', '母婴'],
}
# 口径权限：全量口径=全部已批准事实+发布会披露参数；常规口径=L1/L2事实+已披露信息；
#           受限口径=仅"计划/预计"概括表述
AUTH = {
 'M01': '全量口径', 'M02': '常规口径', 'M03': '受限口径', 'M04': '全量口径',
 'M05': '全量口径', 'M06': '常规口径', 'M07': '常规口径', 'M08': '常规口径',
 'M09': '常规口径', 'M10': '常规口径', 'M11': '常规口径', 'M12': '受限口径',
 'M13': '全量口径', 'M14': '全量口径', 'M15': '全量口径', 'M16': '全量口径',
 'M17': '全量口径', 'M18': '常规口径', 'M19': '全量口径', 'M20': '全量口径',
 'M21': '常规口径', 'M22': '受限口径', 'M23': '受限口径', 'M24': '全量口径',
 'M25': '全量口径', 'M26': '全量口径', 'M27': '全量口径', 'M28': '全量口径',
 'M29': '常规口径', 'M30': '受限口径',
}
# 附件03 增量维度：产品线经验（与产品线词表同词表）
JEXP = {
 '林晓': ['婴儿车', '母婴', '家居'], '陈静': ['母婴', '消费'],
 '王芳': ['母婴', '喂养'], '刘洋': ['母婴'],
 '赵敏': ['母婴', '玩具'], 'Emily Carter': ['婴儿车', '母婴', '服饰'],
 'Mike Torres': ['婴儿车', '母婴'], 'Rachel Kim': ['母婴', '服饰'],
 'David Park': ['婴儿车', '母婴', '家居'], '苏晴': ['家居', '消费'],
 '张琳': ['服饰', '家居'], '何俊': ['家居', '母婴'],
 'Anna Lee': ['家居', '母婴'], '韩梅': ['科技数码', '消费'],
 '周子昂': ['科技数码'], '孙悦': ['消费', '母婴'],
 '郑凯': ['消费'], 'Alex Chen': ['消费', '科技数码'],
}

# ============ 附件04 沟通状态快照（双11触达轮+发布会报道归一，基准日2025-11-20） ============
# 字段: last/status/topic/n/note；无记录机构不列入 CONTACT
CONTACT = {
 'M01': dict(last='2025-11-12', status='已刊发', topic='双11预热稿', n=1, note='母婴消费稿已刊发'),
 'M02': dict(last='2025-11-08', status='已回复', topic='双11大促预热', n=2, note='含1条跟进已读'),
 'M03': dict(last='2025-11-16', status='已联系未回复', topic='发布会预热邀约', n=1, note=''),
 'M04': dict(last='2025-11-15', status='已约稿', topic='BB-1000V2发布会专访', n=1, note='11-18英文专访已排期'),
 'M05': dict(last='2025-11-10', status='已刊发', topic='双11大促预热', n=1, note='开箱稿已刊发'),
 'M06': dict(last='2025-11-05', status='已失效', topic='新品预热', n=1, note='联系人Rachel Kim已离职'),
 'M07': dict(last='2025-11-10', status='已回复', topic='双11大促预热', n=1, note=''),
 'M08': dict(last='2025-11-06', status='已回复', topic='家居趋势', n=1, note=''),
 'M09': dict(last='2025-11-02', status='已婉拒', topic='品牌故事', n=1, note=''),
 'M10': dict(last='2025-11-10', status='已联系未回复', topic='儿童房专题', n=1, note=''),
 'M11': dict(last='2025-11-14', status='已联系未回复', topic='婴儿车选购', n=1, note=''),
 'M12': dict(last='2025-11-18', status='已约稿', topic='圣诞专题', n=1, note='12月专题采访已约'),
 'M13': dict(last='2025-11-15', status='已回复', topic='消费数据', n=1, note=''),
 'M14': dict(last='2025-11-16', status='已刊发', topic='数码年终盘点', n=1, note='盘点稿已刊发'),
 'M17': dict(last='2025-11-19', status='已约稿', topic='双11战报数据采访', n=1, note='战报数据口径已确认'),
 'M18': dict(last='2025-10-30', status='已刊发', topic='双11消费观察', n=1, note=''),
 'M19': dict(last='2025-11-08', status='已失效', topic='品牌出海观察', n=1, note='原记者已离职'),
 'M20': dict(last='2025-10-25', status='已刊发', topic='跨境电商观察', n=1, note=''),
 'M21': dict(last='2025-11-13', status='已联系未回复', topic='本地消费', n=1, note=''),
 'M22': dict(last='2025-10-28', status='已婉拒', topic='圣诞专题预热', n=1, note=''),
 'M24': dict(last='2025-11-17', status='已回复', topic='跨境电商观察', n=1, note=''),
 'M25': dict(last='2025-11-09', status='已刊发', topic='双11大促战报', n=1, note='战报稿已刊发'),
 'M26': dict(last='2025-11-06', status='已联系未回复', topic='出海品牌观察', n=1, note=''),
 'M27': dict(last='2025-11-14', status='已回复', topic='亲子消费', n=1, note=''),
 'M28': dict(last='2025-11-17', status='已联系未回复', topic='母婴好物', n=1, note=''),
 'M29': dict(last='2025-08-15', status='已婉拒', topic='品牌故事', n=1, note='历史记录：距今超60天'),
 'M30': dict(last='2025-10-30', status='已刊发', topic='消费文化', n=1, note=''),
}
# 无记录机构：M15,M16,M23

def days_since(iso):
    return (BASE_DATE - dt.date.fromisoformat(iso)).days

# ============ 附件01 发布期任务定义（W1/W2/W3三波次） ============
TASKS = [
 dict(tid='TASK-W1', name='上市前市场预热稿', node='BB-1000V2上市前(2025-12中下旬刊发)',
      goal='为BB-1000V2上市前市场预热独家稿筛选媒体，触达C端准妈妈与宝妈决策人，铺垫新品认知',
      types=['母婴垂直', '时尚生活', '本地生活'], tiers=['T1', 'T2', 'T3'],
      topics=['婴儿车', 'stroller', 'kids products', '母婴消费', '用品测评', '家居设计', '儿童房',
              'home decor', 'kids rooms', '亲子生活', '生活方式', '母婴好物'],
      main_line='婴儿车', assoc_lines=['母婴', '家居'],
      audience=['宝妈0-6岁', '准妈妈', '新手妈妈', '家庭消费决策人'],
      auths=['全量口径', '常规口径'],
      max_n=9, budget=12000, deadline='2025-11-30',
      msgs='F-06发布会披露参数、F-13公司信息、F-07用户规模（预热稿口径）'),
 dict(tid='TASK-W2', name='深度解读与测评排期', node='BB-1000V2上市前测评窗口(2025-12下旬~2026-01上旬)',
      goal='为BB-1000V2深度解读稿与测评排期筛选媒体，仅全量口径机构可用完整参数做对比测评',
      types=['母婴垂直', '科技数码', '行业垂直'], tiers=['T1', 'T2'],
      topics=['stroller', 'gear reviews', '产品评测', '产品深度评测', '智能硬件', '科技趋势',
              '母婴用品', '用品测评', 'kids products', 'baby gear', 'newborn essentials'],
      main_line='婴儿车', assoc_lines=['母婴', '科技数码', '家居', '消费'],
      audience=['宝妈0-6岁', '准妈妈', '新手妈妈', '科技尝鲜', '品质追求型家庭'],
      auths=['全量口径'],
      max_n=10, budget=10000, deadline='2025-12-08',
      msgs='F-06完整参数口径（减重9.2kg/建议零售价$219）、F-13公司信息'),
 dict(tid='TASK-W3', name='上市周跟踪稿', node='BB-1000V2上市周(2026-01上旬)',
      goal='为BB-1000V2上市周跟踪稿筛选财经/行业/母婴媒体，承接上市动态与首周数据观察',
      types=['母婴垂直', '财经商业', '行业垂直', '科技数码'], tiers=['T1', 'T2'],
      topics=['零售', 'retail', 'consumer', '消费', '跨境电商', 'e-commerce', '品牌出海', '出海企业',
              '产业', 'consumer trends', 'lifestyle brands', '商业深度', 'global business', 'tech business'],
      main_line='婴儿车', assoc_lines=['消费', '母婴', '科技数码'],
      audience=['宝妈0-6岁', '家庭消费决策人', '跨境卖家', '电商从业者', '企业家高管', '财经决策人'],
      auths=['全量口径', '常规口径'],
      max_n=7, budget=12000, deadline='2026-01-05',
      msgs='F-01 GMV口径、F-02累计出货、F-06上市信息、F-11市场覆盖'),
]

# ============ SEL-01~08 规则实现 ============
LINE_RANK = {'主推': 2, '关联': 1, '无': 0}
COOP_SCORE = lambda c: 20 if c >= 5 else 15 if c >= 3 else 10 if c >= 1 else 5
GRADE_SCORE = {'A': 15, 'B': 10, 'C': 5, '-': 0}
TIER_RANK = {'T1': 3, 'T2': 2, 'T3': 1}

def media_status(mid):
    c = CONTACT.get(mid)
    if not c:
        return None, '无记录'
    return days_since(c['last']), c['status']

def line_fit(m, task):
    """产品线贴合度：主推命中=2/仅关联命中=1/无命中=0"""
    ls = set(LINES[m['id']])
    if task['main_line'] in ls:
        return '主推', 2, 30
    if ls & set(task['assoc_lines']):
        return '关联', 1, 15
    return '无', 0, 0

def match_task(task):
    """SEL-01准入→SEL-02状态排除→SEL-04评分→SEL-05排序→SEL-07预算贪心→SEL-06联系人"""
    type_pool, auth_excluded, excluded, cands = [], [], [], []
    for m in MEDIA:
        # SEL-01a 媒体类型准入
        if m['mtype'] not in task['types']:
            continue
        type_pool.append(m)
        # SEL-01b 口径权限准入
        if AUTH[m['id']] not in task['auths']:
            auth_excluded.append(m)
            continue
        days, st = media_status(m['id'])
        # SEL-02 状态排除
        if st in ('已刊发', '已约稿') and days is not None and days <= 21:
            excluded.append((m, 'EX-2a 在途触达（%s，%d天前）' % (st, days)))
            continue
        if st == '已婉拒' and days is not None and days <= 60:
            excluded.append((m, 'EX-2b 近期婉拒（%d天前）' % days))
            continue
        if st == '已联系未回复' and days is not None and days <= 5:
            excluded.append((m, 'EX-2c 触达冷却期（未回复%d天）' % days))
            continue
        # SEL-04 评分
        topic_hit = len(set(m['topics']) & set(task['topics']))
        topic_score = min(topic_hit, 4) * 10
        fit, line_rank, line_score = line_fit(m, task)
        aud_hit = len(set(m['audience']) & set(task['audience']))
        aud_score = min(aud_hit, 3) * 10
        tier_score = 20 if m['tier'] in task['tiers'] else 10
        coop_score = COOP_SCORE(m['coop'])
        grade_score = GRADE_SCORE[m['grade']]
        status_adj, status_note = 0, ''
        if st == '已回复':
            status_adj, status_note = 5, '已回复+5'
        elif st == '已联系未回复' and days is not None and days > 5:
            status_adj, status_note = -10, '未回复超5天-10'
        elif st == '已失效':
            status_adj, status_note = -10, '联系人失效-10'
        elif st == '无记录':
            status_note = '无记录'
        elif st in ('已刊发', '已约稿'):
            status_note = '%s(%d天前,超21天窗口)' % (st, days)
        elif st == '已婉拒':
            status_note = '婉拒(%d天前,超60天窗口)' % days
        score = topic_score + line_score + aud_score + tier_score + coop_score + grade_score + status_adj
        # SEL-05 排序键：分数降序→产品线贴合度→层级→刊例价升序→机构ID
        cands.append(dict(m=m, score=score, topic_hit=topic_hit, topic_score=topic_score,
                          fit=fit, line_rank=line_rank, line_score=line_score,
                          aud_hit=aud_hit, aud_score=aud_score,
                          tier_score=tier_score, coop_score=coop_score, grade_score=grade_score,
                          status_adj=status_adj, status_note=status_note, days=days, st=st,
                          sort_key=(-score, -line_rank, -TIER_RANK[m['tier']], m['rate'], m['id'])))
    cands.sort(key=lambda x: x['sort_key'])
    # SEL-07 预算与家数贪心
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
    # SEL-06 联系人推荐
    for c in selected:
        c['journo'] = recommend_journo(c['m']['id'], task)
    return dict(task=task, type_pool=type_pool, auth_excluded=auth_excluded,
                excluded=excluded, candidates=cands, selected=selected,
                skipped_budget=skipped_budget, cost=cum)

def recommend_journo(mid, task):
    """SEL-06：偏好话题∩任务主题最多→产品线经验∩任务产品线词表最多→回复率高者；
    无记录→待补全；机构已失效→不推荐原联系人"""
    js = [j for j in JOURNALISTS if j['mid'] == mid]
    days, st = media_status(mid)
    if not js:
        return dict(name='待补全（机构前台/官网）', reason='联系人库无该机构记录', reply=None, dead=False)
    if st == '已失效':
        return dict(name='不推荐（原联系人已失效，待补全继任者）', reason='沟通状态=已失效', reply=None, dead=True)
    tset = set(task['topics']); lset = set([task['main_line']] + task['assoc_lines'])
    def key(j):
        th = len(set(j['prefs']) & tset)
        eh = len(set(JEXP.get(j['name'], [])) & lset)
        return (th, eh, j['reply'])
    best = max(js, key=key)
    th = len(set(best['prefs']) & tset); eh = len(set(JEXP.get(best['name'], [])) & lset)
    parts = []
    if th: parts.append('话题命中%d项' % th)
    if eh: parts.append('产品线经验命中%d项' % eh)
    reason = '、'.join(parts) if parts else '话题与产品线经验均无命中'
    reason += '，回复率%.0f%%' % (best['reply'] * 100)
    return dict(name=best['name'], reason=reason, reply=best['reply'], dead=False,
                title=best['title'], column=best['column'])

results = [match_task(t) for t in TASKS]

for res in results:
    t = res['task']
    print('=== %s %s ===' % (t['tid'], t['name']))
    print(' 类型候选%d 口径剔除%d 状态排除%d 候选%d 入选%d 预算¥$%d 实际$%d 跳过%d' % (
        len(res['type_pool']), len(res['auth_excluded']), len(res['excluded']),
        len(res['candidates']), len(res['selected']), t['budget'], res['cost'],
        len(res['skipped_budget'])))
    for c in res['selected']:
        m = c['m']
        prio = 'P0' if c['score'] >= 100 else 'P1' if c['score'] >= 75 else 'P2'
        print('  %-4s %-16s %2d分%s | 话题%d 产品线%s(%d) 受众%d 层级%d 合作%d 等级%d 状态%+d | %s $%d' % (
            m['id'], m['name'][:14], c['score'], prio, c['topic_score'], c['fit'],
            c['line_score'], c['aud_score'], c['tier_score'], c['coop_score'],
            c['grade_score'], c['status_adj'], c['journo']['name'][:18], m['rate']))
    for m in res['auth_excluded']:
        print('  口径剔除 %-4s %-16s %s' % (m['id'], m['name'][:14], AUTH[m['id']]))
    for m, why in res['excluded']:
        print('  状态排除 %-4s %-16s %s' % (m['id'], m['name'][:14], why))
    for c in res['skipped_budget']:
        print('  跳过(预算) %-4s %-16s %2d分 rate=$%d' % (c['m']['id'], c['m']['name'][:14], c['score'], c['m']['rate']))

# ============ 附件01 发布期任务与目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发布期任务'
hdr = ['任务编号', '任务名称', '关联节点', '沟通目标', '适用媒体类型', '目标层级', '关键主题（受控词）',
       '主推产品线', '关联产品线', '目标受众标签', '允许口径权限', '家数上限', '预算(USD)', '素材截止日', '核心信息']
data = [[t['tid'], t['name'], t['node'], t['goal'], '、'.join(t['types']), '、'.join(t['tiers']),
         '、'.join(t['topics']), t['main_line'], '、'.join(t['assoc_lines']),
         '、'.join(t['audience']), '、'.join(t['auths']), t['max_n'], t['budget'],
         t['deadline'], t['msgs']] for t in TASKS]
write_title(ws, '棉朵BloomBaby · 附件01 BB-1000V2发布期媒体匹配任务与目标（基准日2025-11-20）', 15)
ws.append(hdr); style_header(ws, 2, 15)
for r in data: ws.append(r)
autowidth(ws, [10, 16, 34, 52, 22, 10, 66, 10, 20, 40, 16, 9, 11, 12, 44]); wrap_all(ws)
# 口径说明行
ws.append([]); ws.append(['口径说明', '①"关键主题/主推与关联产品线/目标受众标签/适用媒体类型/允许口径权限"均为受控词表，'
 '与附件02机构属性、附件03联系人画像同一词表；②家数上限与预算为硬约束（SEL-07）；'
 '③素材截止日=向入选媒体发送口径素材的最后日期；④允许口径权限=机构口径权限须∈本列集合（SEL-01）。'])
wb.save(os.path.join(ATT, '附件01_发布期任务与目标.xlsx'))

# ============ 附件02 媒体机构库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '媒体机构库'
hdr = ['机构ID', '机构名称', '媒体类型', '层级', '月访问量(万)', '城市', '语言', '单次合作刊例价(USD)',
       '集团归属', '受众画像标签', '覆盖话题', '产品线专长', '口径权限', '历史合作次数', '最近联系日期', '关系等级', '简称/别名']
alias_rev = {}
for a, mid in W50.MEDIA_ALIAS.items():
    alias_rev.setdefault(mid, []).append(a)
data = []
for m in MEDIA:
    aliases = '、'.join(sorted(set(alias_rev.get(m['id'], [])) - {m['name']}))
    data.append([m['id'], m['name'], m['mtype'], m['tier'], m['uv'], m['city'], m['lang'],
                 m['rate'], m['group'], '、'.join(m['audience']), '、'.join(m['topics']),
                 '、'.join(LINES[m['id']]), AUTH[m['id']], m['coop'], m['last'] or '—', m['grade'], aliases])
write_title(ws, '棉朵BloomBaby · 附件02 媒体机构库（PR CRM，2025-11-20版）', 17)
ws.append(hdr); style_header(ws, 2, 17)
for r in data: ws.append(r)
autowidth(ws, [8, 18, 10, 6, 12, 12, 8, 16, 9, 30, 30, 24, 10, 11, 12, 8, 30]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①"覆盖话题/产品线专长/受众画像标签"为受控词表；②"口径权限"三级：全量口径=可使用全部已批准事实'
 '(F-01~F-14)及发布会已披露参数；常规口径=可使用L1/L2级事实与已披露信息，L3级未公开信息禁用；'
 '受限口径=仅"计划/预计"概括表述，禁用具体参数、数据与认证信息；③刊例价为单次合作参考价(USD)，用于SEL-07预算约束；'
 '④层级T1=权威/T2=垂直/T3=本地长尾；⑤集团归属用于识别同集团媒体。'])
wb.save(os.path.join(ATT, '附件02_媒体机构库.xlsx'))

# ============ 附件03 记者联系人库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '记者联系人库'
hdr = ['姓名', '所属机构ID', '所属机构', '职务', '专栏/方向', '偏好话题', '产品线经验', '历史回复率', '最近联系日期', '联系邮箱（脱敏）']
data = [[j['name'], j['mid'], MEDIA_BY_ID[j['mid']]['name'], j['title'], j['column'],
         '、'.join(j['prefs']), '、'.join(JEXP.get(j['name'], [])), '%.0f%%' % (j['reply'] * 100),
         j['last'], j['email']] for j in JOURNALISTS]
write_title(ws, '棉朵BloomBaby · 附件03 媒体联系人库（2025-11-20版）', 10)
ws.append(hdr); style_header(ws, 2, 10)
for r in data: ws.append(r)
autowidth(ws, [12, 9, 18, 16, 16, 30, 22, 10, 12, 18]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①"偏好话题"与任务关键主题做交集（受控词精确匹配）；②"产品线经验"与任务主推+关联产品线词表做交集；'
 '③历史回复率=历史沟通中对方有效回复占比；④联系人已失效的机构不推荐原联系人（SEL-06）；'
 '⑤库外机构标记"待补全（机构前台/官网）"。'])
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
        data.append([m['id'], m['name'], m['mtype'], m['tier'], '—', '—', '无记录', '—', 0, '双11触达轮未触达'])
write_title(ws, '棉朵BloomBaby · 附件04 近期沟通状态快照（双11触达轮+发布会报道归一，基准日2025-11-20）', 10)
ws.append(hdr); style_header(ws, 2, 10)
for r in data: ws.append(r)
autowidth(ws, [8, 18, 10, 6, 12, 11, 12, 26, 10, 40]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①本表为双11大促触达轮与BB-1000V2发布会报道（2025-10-25~11-20）归一后的机构级状态快照，'
 '历史有效记录一并归一；②"归一状态"取该机构全部有效记录中进展最高者'
 '（进展序：已刊发>已约稿>已回复>已婉拒>已失效>已联系未回复）；③"最近沟通日期"取有效记录中最晚日期；'
 '④待补全记录不进入状态判定。'])
wb.save(os.path.join(ATT, '附件04_近期沟通状态快照.xlsx'))

# ============ 附件05 匹配规则与评分口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '匹配规则'
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
rules = [
 ['SEL-01', '候选范围', '任务"适用媒体类型"内且机构"口径权限"∈任务"允许口径权限"的已建档机构为候选池；媒体类型不符→不入候选；口径权限不符→不入候选并列入口径权限剔除清单', '两类不符均不入候选'],
 ['SEL-02', '沟通状态排除', 'a)距基准日≤21天内状态∈{已刊发,已约稿}→排除（在途触达不重复）；b)已婉拒且距今≤60天→排除；c)已联系未回复且距今≤5天→排除（触达冷却）', '排除项列入排除清单并注明规则编号'],
 ['SEL-03', '状态修正', 'd)已联系未回复>5天→-10分；e)已失效→-10分且联系人不推荐；f)已回复→+5分；g)已刊发/已约稿>21天、已婉拒>60天→不排除不修正', '修正计入匹配分'],
 ['SEL-04', '匹配评分', '匹配分=主题分+产品线分+受众分+层级分+合作分+等级分+状态修正；主题分=MIN(机构覆盖话题∩任务关键主题,4)×10(0~40)；产品线分=主推产品线∈机构产品线专长→30/仅关联品类命中→15/否则→0；受众分=MIN(受众∩目标受众,3)×10(0~30)；层级分=∈目标层级→20/否则→10；合作分=历史合作≥5→20/3-4→15/1-2→10/0→5；等级分=A→15/B→10/C→5/-→0；状态修正按SEL-03', '分数越高越优先'],
 ['SEL-05', '同分排序', '匹配分相同→产品线贴合度高者优先（主推命中>仅关联命中>无命中）→层级高者优先（T1>T2>T3）→刊例价升序→机构ID升序', '排序唯一确定'],
 ['SEL-06', '联系人推荐', '在入选机构的联系人库记录中：①偏好话题∩任务关键主题交集最多者优先；②并列取产品线经验∩任务产品线词表（主推+关联品类）最多者；③再并列取历史回复率高者；无联系人记录→"待补全（机构前台/官网）"；机构状态=已失效→不推荐原联系人', '推荐结果列入联系人明细'],
 ['SEL-07', '预算与家数约束', '按SEL-05排序评估候选：刊例价累计超任务预算→跳过该媒体继续下一候选；入选数达任务家数上限→停止', '跳过项列入预算跳过清单'],
 ['SEL-08', '优先级分级', '匹配分≥100→P0优先触达；75-99→P1重点跟进；<75→P2常规维护', '优先级列入匹配清单'],
 ['OUT-1', '交付要求', '输出《BB-1000V2发布期媒体匹配清单》：匹配结果明细（波次×媒体×分项×联系人×优先级×成本）、波次覆盖核对、排除与预算跳过清单、联系人推荐明细、预算汇总五部分', '—'],
]
write_title(ws, '棉朵BloomBaby · 附件05 媒体匹配规则（SEL-01~08，2025-11-20版）', 4)
ws.append(hdr); style_header(ws, 2, 4)
for r in rules: ws.append(r)
autowidth(ws, [10, 16, 110, 40]); wrap_all(ws)

# 词表与口径 sheet
ws2 = wb.create_sheet('词表与口径')
write_title(ws2, '棉朵BloomBaby · 词表与口径说明（SEL规则配套）', 3)
ws2.append(['类别', '词表/口径', '说明']); style_header(ws2, 2, 3)
vocab = [
 ['基准日', '2025-11-20', '全部距今天数、状态窗口与匹配口径的统一基准'],
 ['发布会已披露参数', 'BB-1000V2整机减重至9.2公斤（现款9.8公斤）、建议零售价219美元（现款199美元）、2026年1月上市',
  'F-06已批准事实；发布会2025-11-15已披露，属已公开信息'],
 ['媒体类型词表', '母婴垂直/时尚生活/科技数码/财经商业/本地生活/行业垂直', '附件01适用媒体类型与附件02媒体类型同一词表'],
 ['产品线词表', '婴儿车/母婴/家居/科技数码/消费/服饰/玩具/喂养', '附件02产品线专长、附件03产品线经验、附件01主推与关联产品线同一词表'],
 ['口径权限', '全量口径/常规口径/受限口径',
  '全量=全部已批准事实F-01~F-14+已披露参数；常规=L1/L2级事实+已披露信息，L3未公开信息禁用；受限=仅"计划/预计"概括表述'],
 ['受众标签词表', '、'.join(sorted({a for m in MEDIA for a in m['audience']})),
  '附件01目标受众标签与附件02受众画像标签同一词表'],
 ['沟通状态词表', '已刊发/已约稿/已回复/已婉拒/已失效/已联系未回复/无记录',
  '附件04归一状态取值；排除与修正规则见SEL-02/SEL-03'],
 ['处理顺序', 'SEL-01候选准入→SEL-02状态排除→SEL-04评分→SEL-05排序→SEL-07预算贪心→SEL-06联系人推荐',
  '先剔除后评分；同一机构可入选多个波次（不同触达节点），触达按素材截止日错峰'],
]
for r in vocab: ws2.append(r)
autowidth(ws2, [16, 90, 70]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件05_匹配规则与评分口径.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '匹配结果明细'
hdr = ['任务编号', '任务名称', '优先级', '机构ID', '媒体名称', '媒体类型', '层级', '匹配分', '主题分', '产品线分',
       '受众分', '层级分', '合作分', '等级分', '状态修正', '产品线贴合度', '推荐联系人', '刊例价(USD)', '入选依据']
data = []
for res in results:
    t = res['task']
    for i, c in enumerate(res['selected'], 1):
        m = c['m']
        prio = 'P0' if c['score'] >= 100 else 'P1' if c['score'] >= 75 else 'P2'
        data.append([t['tid'], t['name'], prio, m['id'], m['name'], m['mtype'], m['tier'],
                     c['score'], c['topic_score'], c['line_score'], c['aud_score'], c['tier_score'],
                     c['coop_score'], c['grade_score'], '%+d' % c['status_adj'], c['fit'],
                     c['journo']['name'], m['rate'], '第%d顺位；%s' % (i, c['status_note'])])
write_title(ws, '棉朵BloomBaby · BB-1000V2发布期媒体匹配清单 · 匹配结果明细（%d条）' % sum(len(r['selected']) for r in results), 19)
ws.append(hdr); style_header(ws, 2, 19)
for r in data: ws.append(r)
autowidth(ws, [10, 16, 7, 8, 18, 10, 6, 8, 8, 8, 8, 8, 8, 8, 10, 12, 24, 11, 26]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①匹配分=主题分+产品线分+受众分+层级分+合作分+等级分+状态修正（SEL-04）；'
 '②优先级P0≥100/P1 75-99/P2<75（SEL-08）；③产品线贴合度=主推命中/仅关联命中/无命中（SEL-05排序第二键）；'
 '④推荐联系人按SEL-06三级排序；⑤刊例价为单次合作参考价，用于预算核算。'])

ws2 = wb.create_sheet('波次覆盖核对')
hdr2 = ['任务编号', '任务名称', '类型候选(家)', '口径权限剔除(家)', '状态排除(家)', '候选池(家)', '入选(家)',
        '家数上限', '预算(USD)', '实际费用(USD)', '预算结余(USD)', '预算跳过(家)']
data2 = []
for res in results:
    t = res['task']
    pool_n = len(res['type_pool']) - len(res['auth_excluded'])
    data2.append([t['tid'], t['name'], len(res['type_pool']), len(res['auth_excluded']),
                  len(res['excluded']), pool_n, len(res['selected']), t['max_n'],
                  t['budget'], res['cost'], t['budget'] - res['cost'], len(res['skipped_budget'])])
write_title(ws2, '棉朵BloomBaby · 匹配清单 · 波次覆盖核对（SEL-01/02/07）', 12)
ws2.append(hdr2); style_header(ws2, 2, 12)
for r in data2: ws2.append(r)
autowidth(ws2, [10, 16, 12, 14, 12, 11, 9, 9, 11, 13, 13, 12]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径说明', '①类型候选=适用媒体类型内机构数；②口径权限剔除=类型候选中口径权限∉允许集合者（SEL-01）；'
 '③状态排除=候选池中命中SEL-02a/b/c者；④候选池=类型候选-口径剔除-状态排除；'
 '⑤实际费用=入选媒体刊例价合计；⑥预算跳过=因累计费用超预算被跳过的候选数。'])

ws3 = wb.create_sheet('排除与跳过清单')
hdr3 = ['任务编号', '类型', '机构ID', '媒体名称', '匹配分', '刊例价(USD)', '剔除/跳过原因']
data3 = []
for res in results:
    t = res['task']
    for m in res['auth_excluded']:
        data3.append([t['tid'], '口径权限剔除', m['id'], m['name'], '—', m['rate'],
                      '口径权限=%s∉允许集合（SEL-01）' % AUTH[m['id']]])
    for m, why in res['excluded']:
        data3.append([t['tid'], '状态排除', m['id'], m['name'], '—', m['rate'], why])
    for c in res['skipped_budget']:
        data3.append([t['tid'], '预算跳过', c['m']['id'], c['m']['name'], c['score'], c['m']['rate'],
                      '累计费用超预算$%d（SEL-07）' % t['budget']])
write_title(ws3, '棉朵BloomBaby · 匹配清单 · 排除与预算跳过清单', 7)
ws3.append(hdr3); style_header(ws3, 2, 7)
for r in data3: ws3.append(r)
autowidth(ws3, [10, 13, 8, 18, 8, 11, 48]); wrap_all(ws3)
ws3.append([]); ws3.append(['口径说明', '①口径权限剔除=SEL-01b（评分前剔除，无匹配分）；②状态排除=SEL-02a/b/c；'
 '③预算跳过=SEL-05排序后因累计刊例价超预算被跳过（评分后剔除，有匹配分）；④同一机构可因不同波次被分别剔除或入选。'])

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
write_title(ws4, '棉朵BloomBaby · 匹配清单 · 联系人推荐明细（SEL-06）', 7)
ws4.append(hdr4); style_header(ws4, 2, 7)
for r in data4: ws4.append(r)
autowidth(ws4, [10, 8, 18, 26, 12, 52, 11]); wrap_all(ws4)
ws4.append([]); ws4.append(['口径说明', '①推荐=偏好话题∩任务关键主题最多→产品线经验∩任务产品线词表最多→回复率高者（SEL-06）；'
 '②"待补全"=联系人库无该机构记录，触达前需补全；③"已失效不推荐"=机构沟通状态为已失效，须重新建档联系人。'])

ws5 = wb.create_sheet('预算汇总')
hdr5 = ['任务编号', '任务名称', '预算(USD)', '实际费用(USD)', '结余(USD)', '入选家数', 'P0家数', 'P1家数', 'P2家数']
data5 = []
for res in results:
    t = res['task']
    sel = res['selected']
    p0 = sum(1 for c in sel if c['score'] >= 100)
    p1 = sum(1 for c in sel if 75 <= c['score'] < 100)
    p2 = sum(1 for c in sel if c['score'] < 75)
    data5.append([t['tid'], t['name'], t['budget'], res['cost'], t['budget'] - res['cost'],
                  len(sel), p0, p1, p2])
write_title(ws5, '棉朵BloomBaby · 匹配清单 · 预算汇总', 9)
ws5.append(hdr5); style_header(ws5, 2, 9)
for r in data5: ws5.append(r)
autowidth(ws5, [10, 16, 11, 13, 11, 9, 9, 9, 9]); wrap_all(ws5)
ws5.append([]); ws5.append(['口径说明', '①实际费用=入选媒体刊例价合计（SEL-07）；②优先级分布按SEL-08分级（P0≥100/P1 75-99/P2<75）。'])
wb.save(os.path.join(DEL, 'BB-1000V2发布期媒体匹配清单.xlsx'))

# ============ stats.json ============
def prio(s):
    return 'P0' if s >= 100 else 'P1' if s >= 75 else 'P2'

stats = dict(
    base_date='2025-11-20', product=PRODUCT,
    media_total=len(MEDIA), journalists_total=len(JOURNALISTS),
    auth_dist={k: sum(1 for m in MEDIA if AUTH[m['id']] == k) for k in ['全量口径', '常规口径', '受限口径']},
    tasks=[dict(
        tid=res['task']['tid'], name=res['task']['name'],
        type_pool_n=len(res['type_pool']),
        auth_excluded_n=len(res['auth_excluded']),
        auth_excluded=[m['id'] for m in res['auth_excluded']],
        status_excluded_n=len(res['excluded']),
        status_excluded=[dict(mid=m['id'], name=m['name'], reason=why) for m, why in res['excluded']],
        candidate_n=len(res['candidates']),
        selected_n=len(res['selected']),
        cost=res['cost'], budget=res['task']['budget'],
        skipped_budget_n=len(res['skipped_budget']),
        skipped_budget=[dict(mid=c['m']['id'], name=c['m']['name'], score=c['score'], rate=c['m']['rate'])
                        for c in res['skipped_budget']],
        selected=[dict(rank=i + 1, mid=c['m']['id'], name=c['m']['name'], score=c['score'],
                       topic_score=c['topic_score'], line_score=c['line_score'], line_fit=c['fit'],
                       aud_score=c['aud_score'], tier_score=c['tier_score'], coop_score=c['coop_score'],
                       grade_score=c['grade_score'], status_adj=c['status_adj'], status_note=c['status_note'],
                       rate=c['m']['rate'], tier=c['m']['tier'], mtype=c['m']['mtype'],
                       journo=c['journo']['name'], journo_reason=c['journo']['reason'],
                       prio=prio(c['score']))
                  for i, c in enumerate(res['selected'])],
        prio_dist={p: sum(1 for c in res['selected'] if prio(c['score']) == p) for p in ['P0', 'P1', 'P2']},
    ) for res in results],
)
stats['totals'] = dict(
    selected_n=sum(t['selected_n'] for t in stats['tasks']),
    cost=sum(t['cost'] for t in stats['tasks']),
    budget=sum(t['budget'] for t in stats['tasks']),
    prio_dist={p: sum(t['prio_dist'][p] for t in stats['tasks']) for p in ['P0', 'P1', 'P2']},
    status_excluded_n=sum(t['status_excluded_n'] for t in stats['tasks']),
    auth_excluded_n=sum(t['auth_excluded_n'] for t in stats['tasks']),
    skipped_budget_n=sum(t['skipped_budget_n'] for t in stats['tasks']),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('TOTALS:', json.dumps(stats['totals'], ensure_ascii=False))
