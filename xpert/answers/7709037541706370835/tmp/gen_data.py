#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037541706370835 媒体关系工作流 > 匹配媒体沟通对象
场景：棉朵BloomBaby「NB-DB02夜用纸尿裤NB+」批次NB2511B质量缺陷召回
  （召回审批编号XL-2025-081，定性=批次性质量缺陷/非安全事件：
    尺码偏小与魔术贴粘合偏差，措施=免费退换+批次复检），
  召回公告已于2025-11-24发布。公告次日（基准日2025-11-25）进入
  72小时舆情应对窗口，对30家建档媒体做三档优先级匹配：
    必须触达（24h窗口）/ 可延后（72h窗口）/ 不触达（本周期）
与姊妹题差异：
  - 6461604（BB-1000V2三波次发布匹配）：波次×类型准入×口径权限×状态窗口排除；
  - 6868（TikTok达人-媒体联动）：对象类型准入×内容形态×品类贴合度；
  - 本题：全库评估+不触达硬判定NEX-a~e+危机信号（未回应问询/报道立场）
    +危机优先级分7分项+三档判定+档内排序+危机专项预算贪心。
输入：附件01三档定义与事件口径、附件02媒体机构库（30家+口径权限）、
  附件03记者联系人库（18人）、附件04舆情与问询状态快照（事件报道立场/
  问询回应状态/常规归一状态，基准日2025-11-25）、附件05规则CRI-01~08+词表。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys, datetime as dt

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all
import wave50_common as W50   # 共享媒体宇宙：MEDIA/JOURNALISTS/MEDIA_BY_ID/MEDIA_ALIAS

BASE = os.path.join(ROOT, "answers", "7709037541706370835")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

MEDIA = W50.MEDIA
JOURNALISTS = W50.JOURNALISTS
MEDIA_BY_ID = W50.MEDIA_BY_ID

BASE_DATE = dt.date(2025, 11, 25)          # 舆情应对基准日（公告次日）
EVENT = "NB-DB02夜用纸尿裤NB+批次NB2511B召回"
BUDGET = 30000                              # 危机专项预算(USD)
DEFER_MIN = 45                              # 可延后档危机分下限

# ============ 产品线专长 / 口径权限（媒体主数据，与6461604同一口径） ============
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
# 口径权限：全量口径=全部已批准事实+召回批次明细；常规口径=L1/L2事实+已披露信息；
#           受限口径=仅"计划/预计"概括表述（无法承接召回批次明细→NEX-a）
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
# 附件03 增量维度：产品线经验（主数据字段保留；本题联系人推荐仅用偏好话题+回复率）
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

# ============ 母婴受众标签集（S4受众关联分口径，受控词表） ============
MATERNAL_AUD = {'宝妈0-6岁', '准妈妈', '新手妈妈', '新生儿家庭', '0-3岁家庭', '二胎家庭', '家庭消费决策人'}

# ============ 事件议题词表（联系人推荐话题交集口径） ============
EVENT_TOPICS = {'母婴消费', '母婴用品', '用品测评', '育儿指南', '育儿干货', '新生儿护理',
                '孕期护理', 'safety testing', 'children health', 'baby gear',
                'newborn essentials', 'kids products', 'new parent', 'postpartum',
                '亲子', '母婴好物', '消费', 'consumer', 'retail', '品牌故事',
                '母婴行业', '产品质量', '召回', '纸尿裤'}

# ============ 附件04 舆情与问询状态快照（基准日2025-11-25） ============
# CONTACT: 常规归一状态（双11+召回两轮沟通归一，取进展最高者）
#   字段: last/status/topic/n/note
CONTACT = {
 'M01': dict(last='2025-11-20', status='已回复', topic='双11大促协同', n=2, note='召回口径同步请求已回复'),
 'M02': dict(last='2025-11-24', status='已刊发', topic='召回公告转载', n=1, note='正面稿：公告+主动担责评价'),
 'M04': dict(last=None, status='无记录', topic='—', n=0, note='召回问询来自未建档频道'),
 'M05': dict(last='2025-11-21', status='已回复', topic='测评合作沟通', n=1, note=''),
 'M06': dict(last='2025-11-05', status='已失效', topic='新品预热', n=1, note='联系人Rachel Kim已离职'),
 'M07': dict(last='2025-11-10', status='已回复', topic='双11大促预热', n=1, note=''),
 'M08': dict(last='2025-11-05', status='已婉拒', topic='品牌故事', n=1, note=''),
 'M09': dict(last=None, status='无记录', topic='—', n=0, note=''),
 'M10': dict(last='2025-11-10', status='已联系未回复', topic='儿童房专题', n=1, note=''),
 'M11': dict(last='2025-11-14', status='已联系未回复', topic='婴儿车选购', n=1, note=''),
 'M12': dict(last='2025-11-18', status='已约稿', topic='圣诞专题', n=1, note='12月专题采访已约'),
 'M13': dict(last='2025-11-15', status='已回复', topic='消费数据', n=1, note=''),
 'M14': dict(last='2025-11-19', status='已回复', topic='智能硬件盘点', n=1, note=''),
 'M15': dict(last='2025-11-20', status='已约稿', topic='年度科技趋势', n=1, note='在途稿件含触达通道'),
 'M16': dict(last=None, status='无记录', topic='—', n=0, note=''),
 'M17': dict(last='2025-11-23', status='已回复', topic='召回事件核实', n=2, note='财经线记者来函核实'),
 'M18': dict(last='2025-11-16', status='已回复', topic='跨境电商观察', n=1, note=''),
 'M19': dict(last='2025-11-08', status='已失效', topic='品牌出海观察', n=1, note='原记者已离职'),
 'M20': dict(last=None, status='无记录', topic='—', n=0, note=''),
 'M21': dict(last='2025-11-13', status='已联系未回复', topic='本地消费', n=1, note=''),
 'M22': dict(last='2025-10-28', status='已婉拒', topic='圣诞专题预热', n=1, note=''),
 'M24': dict(last='2025-11-21', status='已回复', topic='跨境电商观察', n=1, note=''),
 'M25': dict(last='2025-11-09', status='已回复', topic='卖家生态', n=1, note=''),
 'M26': dict(last='2025-11-06', status='已联系未回复', topic='出海品牌观察', n=1, note=''),
 'M27': dict(last='2025-11-14', status='已回复', topic='亲子消费', n=1, note=''),
 'M28': dict(last='2025-11-24', status='已回复', topic='召回核实请求', n=2, note='平台频道已回核实函，聚合报道仍发'),
 'M29': dict(last='2025-09-20', status='已婉拒', topic='品牌故事', n=1, note='历史记录：距今66天超婉拒窗口'),
 'M30': dict(last='2025-11-19', status='已刊发', topic='消费文化观察', n=1, note='非事件稿：双11消费观察'),
}
# 无记录机构（CONTACT未列）：M03, M23

# EV: 事件舆情信号（召回公告及其前后报道/问询归一）
#   cov=报道立场(负面/中性/正面/None), cov_n=篇数, cov_last=最近报道日期,
#   inq=事件问询数, inq_date=最近问询日期, inq_ch=问询渠道, inq_status=回应状态(未回应/已回应)
EV = {
 'M01': dict(cov='负面', cov_n=2, cov_last='2025-11-22', cov_note='漏尿投诉发酵+批次质疑',
             inq=0, inq_status='—'),
 'M02': dict(cov='正面', cov_n=1, cov_last='2025-11-24', cov_note='公告转载+主动担责评价',
             inq=0, inq_status='—'),
 'M04': dict(cov=None, cov_n=0, cov_last=None, cov_note='',
             inq=1, inq_date='2025-11-24', inq_ch='邮件', inq_status='未回应', inq_note='问召回是否波及美国在售批次'),
 'M05': dict(cov='中性', cov_n=1, cov_last='2025-11-24', cov_note='公告转述+复检标准说明',
             inq=1, inq_date='2025-11-24', inq_ch='邮件', inq_status='已回应', inq_note='复检标准问询已书面回复'),
 'M07': dict(cov=None, cov_n=0, cov_last=None, cov_note='',
             inq=1, inq_date='2025-11-24', inq_ch='官网留言', inq_status='未回应', inq_note='问退换流程与涉事批次范围'),
 'M09': dict(cov=None, cov_n=0, cov_last=None, cov_note='',
             inq=1, inq_date='2025-11-24', inq_ch='邮件', inq_status='未回应', inq_note='问品牌回应与后续整改'),
 'M13': dict(cov='负面', cov_n=1, cov_last='2025-11-22', cov_note='品控质疑+出海品牌信任讨论',
             inq=0, inq_status='—'),
 'M14': dict(cov='中性', cov_n=1, cov_last='2025-11-24', cov_note='公告快讯转载',
             inq=0, inq_status='—'),
 'M16': dict(cov=None, cov_n=0, cov_last=None, cov_note='',
             inq=1, inq_date='2025-11-23', inq_ch='邮件', inq_status='未回应', inq_note='问召回对Q4出海计划影响'),
 'M17': dict(cov='负面', cov_n=1, cov_last='2025-11-23', cov_note='召回成本与品控体系质疑',
             inq=0, inq_status='—'),
 'M18': dict(cov='中性', cov_n=1, cov_last='2025-11-23', cov_note='召回公告转述',
             inq=0, inq_status='—'),
 'M20': dict(cov='中性', cov_n=1, cov_last='2025-11-24', cov_note='公告快讯',
             inq=1, inq_date='2025-11-24', inq_ch='邮件', inq_status='已回应', inq_note='公告细节问询已书面回复'),
 'M21': dict(cov=None, cov_n=0, cov_last=None, cov_note='',
             inq=1, inq_date='2025-11-24', inq_ch='电话', inq_status='未回应', inq_note='本地媒体问杭州总部回应'),
 'M24': dict(cov='中性', cov_n=1, cov_last='2025-11-23', cov_note='卖家端影响分析转述',
             inq=0, inq_status='—'),
 'M25': dict(cov=None, cov_n=0, cov_last=None, cov_note='',
             inq=1, inq_date='2025-11-24', inq_ch='邮件', inq_status='未回应', inq_note='问Amazon在售链接是否下架'),
 'M26': dict(cov='中性', cov_n=1, cov_last='2025-11-24', cov_note='召回快讯',
             inq=1, inq_date='2025-11-23', inq_ch='邮件', inq_status='已回应', inq_note='批次范围问询已书面回复'),
 'M27': dict(cov=None, cov_n=0, cov_last=None, cov_note='',
             inq=1, inq_date='2025-11-23', inq_ch='官方后台', inq_status='未回应', inq_note='亲子频道问母婴安全整改'),
 'M28': dict(cov='负面', cov_n=3, cov_last='2025-11-24', cov_note='投诉聚合报道3篇，舆情发酵主阵地',
             inq=0, inq_status='—'),
}

def days_since(iso):
    return (BASE_DATE - dt.date.fromisoformat(iso)).days if iso else None

def contact_status(mid):
    c = CONTACT.get(mid)
    if not c or not c['last']:
        return None, '无记录'
    return days_since(c['last']), c['status']

# ============ CRI-01~08 规则实现 ============
REL_SCORE = lambda c: 12 if c >= 5 else 9 if c >= 3 else 5 if c >= 1 else 2
GRADE_SCORE = {'A': 8, 'B': 5, 'C': 2, '-': 0}
TIER_SCORE = {'T1': 20, 'T2': 12, 'T3': 5}
TIER_RANK = {'T1': 3, 'T2': 2, 'T3': 1}
INQ_SCORE = {'未回应': 45, '已回应': 15, '—': 0}
COV_SCORE = {'负面': 40, '中性': 15, '正面': 0, None: 0}

def evaluate(m):
    """返回 dict: nex(不触达硬判定规则或None), score, subs, signals"""
    mid = m['id']
    ev = EV.get(mid, dict(cov=None, cov_n=0, cov_last=None, inq=0, inq_status='—'))
    days, st = contact_status(mid)
    # CRI-02 不触达硬判定（a→e 取首个命中）
    nex = None
    if AUTH[mid] == '受限口径':
        nex = 'NEX-a 口径权限=受限口径（召回批次明细须常规口径以上授权）'
    elif st == '已失效':
        nex = 'NEX-b 归一状态=已失效（无可触达联系人）'
    elif st == '已婉拒' and days is not None and days <= 60:
        nex = 'NEX-c 已婉拒且距今%d天≤60天' % days
    elif ev['cov'] == '正面' and days_since(ev['cov_last']) is not None and days_since(ev['cov_last']) <= 14:
        nex = 'NEX-d 事件报道立场=正面且刊发%d天≤14天（已完成正向触达）' % days_since(ev['cov_last'])
    elif st == '已约稿':
        nex = 'NEX-e 归一状态=已约稿（在途稿件已含触达通道）'
    # CRI-04 危机优先级分
    s1 = INQ_SCORE.get(ev['inq_status'], 0) if ev['inq'] else 0
    s2 = COV_SCORE.get(ev['cov'], 0)
    s3 = TIER_SCORE[m['tier']]
    aud_hits = len(set(m['audience']) & MATERNAL_AUD)
    s4 = min(aud_hits, 3) * 5
    s5 = REL_SCORE(m['coop'])
    s6 = GRADE_SCORE[m['grade']]
    if st == '已回复':
        s7, adj_note = 5, '已回复+5'
    elif st == '已联系未回复' and days is not None and days > 5:
        s7, adj_note = -5, '未回复%d天>5天-5' % days
    else:
        s7, adj_note = 0, ('无记录' if st == '无记录' else '%s' % st)
        if st == '已婉拒':
            adj_note = '婉拒%d天前(>60天窗口,不修正)' % days
        elif st == '已刊发':
            adj_note = '已刊发%d天前(非事件稿,不修正)' % days
    score = s1 + s2 + s3 + s4 + s5 + s6 + s7
    inq_days = days_since(ev['inq_date']) if ev.get('inq_date') and ev['inq_status'] == '未回应' else 0
    return dict(m=m, ev=ev, days=days, st=st, nex=nex,
                s1=s1, s2=s2, s3=s3, s4=s4, s5=s5, s6=s6, s7=s7,
                aud_hits=aud_hits, score=score, adj_note=adj_note,
                inq_days=inq_days,
                must_signal=(ev['inq_status'] == '未回应') or (ev['cov'] == '负面'))

ALL = [evaluate(m) for m in MEDIA]
# CRI-05 三档判定
nex_list, must, defer, no_score = [], [], [], []
for c in ALL:
    if c['nex']:
        nex_list.append(c); continue
    if c['must_signal']:
        must.append(c)
    elif c['score'] >= DEFER_MIN:
        defer.append(c)
    else:
        no_score.append(c)
# CRI-06 档内排序：危机分降序→未回应问询天数降序→层级→刊例价升序→ID
def sort_key(c):
    return (-c['score'], -c['inq_days'], -TIER_RANK[c['m']['tier']], c['m']['rate'], c['m']['id'])
must.sort(key=sort_key); defer.sort(key=sort_key)
# CRI-07 预算贪心：必须触达档全额计入；可延后档按序评估，超预算→结转下期
cum = sum(c['m']['rate'] for c in must)
defer_exec, defer_carry = [], []
for c in defer:
    if cum + c['m']['rate'] <= BUDGET:
        cum += c['m']['rate']; c['cum_cost'] = cum; defer_exec.append(c)
    else:
        defer_carry.append(c)

def recommend_journo(mid):
    """CRI-08：偏好话题∩事件议题词表最多→历史回复率高者；库外→待补全；已失效→不推荐"""
    js = [j for j in JOURNALISTS if j['mid'] == mid]
    days, st = contact_status(mid)
    if not js:
        return dict(name='待补全（机构前台/官网）', reason='联系人库无该机构记录', reply=None, dead=False)
    if st == '已失效':
        return dict(name='不推荐（原联系人已失效，待补全继任者）', reason='沟通状态=已失效', reply=None, dead=True)
    best = max(js, key=lambda j: (len(set(j['prefs']) & EVENT_TOPICS), j['reply']))
    th = len(set(best['prefs']) & EVENT_TOPICS)
    reason = ('话题命中%d项' % th) if th else '话题无命中'
    reason += '，回复率%.0f%%' % (best['reply'] * 100)
    return dict(name=best['name'], reason=reason, reply=best['reply'], dead=False,
                title=best['title'], column=best['column'])

for c in must + defer:
    c['journo'] = recommend_journo(c['m']['id'])

def tier_label(c):
    return '必须触达' if c in must else '可延后'

print('=== 必须触达 %d家 $%d ===' % (len(must), sum(c['m']['rate'] for c in must)))
for c in must:
    print('  %-4s %-14s %3d分 信号:%s | %d+%d+%d+%d+%d+%d%+d | %s $%d' % (
        c['m']['id'], c['m']['name'][:12], c['score'],
        ('未回应问询' if c['ev']['inq_status'] == '未回应' else '负面报道'),
        c['s1'], c['s2'], c['s3'], c['s4'], c['s5'], c['s6'], c['s7'],
        c['journo']['name'][:14], c['m']['rate']))
print('=== 可延后 %d家 (执行%d 结转%d) ===' % (len(defer), len(defer_exec), len(defer_carry)))
for c in defer:
    tag = '执行' if c in defer_exec else '结转'
    print('  %-4s %-14s %3d分 %s $%d' % (c['m']['id'], c['m']['name'][:12], c['score'], tag, c['m']['rate']))
print('=== 不触达 %d家 ===' % (len(nex_list) + len(no_score)))
for c in nex_list:
    print('  %-4s %-14s %s' % (c['m']['id'], c['m']['name'][:12], c['nex']))
for c in no_score:
    print('  %-4s %-14s 危机分%d<45 低分不触达' % (c['m']['id'], c['m']['name'][:12], c['score']))
print('TOTAL cost $%d / $%d' % (cum, BUDGET))

# ============ 附件01 召回舆情应对任务与档位定义 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '三档触达任务'
hdr = ['档位编号', '档位名称', '触达目标', '判定口径（CRI-02/05）', 'SLA窗口', '触达方式',
       '口径授权要求', '本档家数', '预算口径', '核心口径/素材']
data = [
 ['TIER-M1', '必须触达', '对已发未回应问询与已刊发负面报道的媒体做义务性回应，控制舆情扩散与事实偏差扩散',
  '未回应事件问询 OR 事件报道立场=负面（硬信号优先于分数）',
  '24小时（2025-11-26 18:00前）', '主动书面回应+召回口径包+发言人采访邀约（F-09林晚秋）',
  '口径权限≥常规口径（受限口径已NEX-a剔除）', len(must), '全额计入危机专项预算',
  '召回公告口径（批次NB2511B范围/免费退换/批次复检/XL-2025-081）+FAQ+Q&A预案'],
 ['TIER-M2', '可延后', '对中性报道/已回应问询/高关联但无硬信号的媒体做常规同步，维持信息一致',
  '危机优先级分≥%d且无硬信号' % DEFER_MIN,
  '72小时（2025-11-28 18:00前）', '公告与FAQ同步函+问答要点；视舆情复评升降档',
  '口径权限≥常规口径', len(defer), '按CRI-06序占用剩余预算，超额结转下期',
  '召回公告+FAQ简版（同口径，不追加独家信息）'],
 ['TIER-M3', '不触达', '本周期不主动触达：NEX硬排除或危机分<%d' % DEFER_MIN,
  'NEX-a~e命中 OR 危机优先级分<%d' % DEFER_MIN,
  '本周期（2025-11-28复评）', '不主动触达；来询走统一口径函',
  '—', len(nex_list) + len(no_score), '不产生费用',
  '统一口径函备查（不主动发送）'],
]
write_title(ws, '棉朵BloomBaby · 附件01 NB-DB02召回舆情期媒体触达任务与档位定义（基准日2025-11-25）', 10)
ws.append(hdr); style_header(ws, 2, 10)
for r in data: ws.append(r)
autowidth(ws, [10, 10, 44, 40, 22, 40, 30, 9, 30, 46]); wrap_all(ws)
ws.append([])
ws.append(['事件信息', '事件=NB-DB02「夜用纸尿裤NB+」批次NB2511B质量缺陷召回（审批编号XL-2025-081，'
 '定性=批次性质量缺陷/非安全事件：尺码偏小与魔术贴粘合偏差）；措施=免费退换+第三方批次复检；'
 '公告日=2025-11-24；舆情发酵起点=2025-11-17~19黑猫投诉与社媒集中反馈；发言人=品牌营销中心总监林晚秋（F-09）。'])
ws.append(['词表口径', '①危机专项预算=$%d（单次合作刊例价计，CRI-07）；②母婴受众标签集=%s；'
 '③事件议题词表=%s；④复评点=2025-11-28（结转媒体与档位复核）。' % (
  BUDGET, '、'.join(sorted(MATERNAL_AUD)), '、'.join(sorted(EVENT_TOPICS)))])
wb.save(os.path.join(ATT, '附件01_召回舆情应对任务与档位定义.xlsx'))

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
write_title(ws, '棉朵BloomBaby · 附件02 媒体机构库（PR CRM，2025-11-25版）', 17)
ws.append(hdr); style_header(ws, 2, 17)
for r in data: ws.append(r)
autowidth(ws, [8, 18, 10, 6, 12, 12, 8, 16, 9, 30, 30, 24, 10, 11, 12, 8, 30]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①"覆盖话题/产品线专长/受众画像标签"为受控词表；②"口径权限"三级：全量口径=可使用全部已批准事实'
 '(F-01~F-14)及召回批次明细；常规口径=可使用L1/L2级事实与已披露信息，L3级未公开信息禁用；'
 '受限口径=仅"计划/预计"概括表述，禁用具体参数、批次明细与数据——本题NEX-a硬判定项；'
 '③刊例价为单次合作参考价(USD)，用于CRI-07预算约束；④层级T1=权威/T2=垂直/T3=本地长尾。'])
wb.save(os.path.join(ATT, '附件02_媒体机构库.xlsx'))

# ============ 附件03 记者联系人库 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '记者联系人库'
hdr = ['姓名', '所属机构ID', '所属机构', '职务', '专栏/方向', '偏好话题', '产品线经验', '历史回复率', '最近联系日期', '联系邮箱（脱敏）']
data = [[j['name'], j['mid'], MEDIA_BY_ID[j['mid']]['name'], j['title'], j['column'],
         '、'.join(j['prefs']), '、'.join(JEXP.get(j['name'], [])), '%.0f%%' % (j['reply'] * 100),
         j['last'], j['email']] for j in JOURNALISTS]
write_title(ws, '棉朵BloomBaby · 附件03 媒体联系人库（2025-11-25版）', 10)
ws.append(hdr); style_header(ws, 2, 10)
for r in data: ws.append(r)
autowidth(ws, [12, 9, 18, 16, 16, 30, 22, 10, 12, 18]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①"偏好话题"与事件议题词表做交集（受控词精确匹配，CRI-08）；'
 '②历史回复率=历史沟通中对方有效回复占比；③联系人已失效的机构不推荐原联系人；'
 '④库外机构标记"待补全（机构前台/官网）"。'])
wb.save(os.path.join(ATT, '附件03_记者联系人库.xlsx'))

# ============ 附件04 舆情与问询状态快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '舆情与问询快照'
hdr = ['机构ID', '机构名称', '媒体类型', '层级', '事件报道篇数', '最近报道日期', '报道立场',
       '事件问询数', '最近问询日期', '问询渠道', '问询回应状态', '常规归一状态', '最近常规沟通日期', '距基准日(天)', '备注']
data = []
for m in MEDIA:
    c = CONTACT.get(m['id'])
    ev = EV.get(m['id'], dict(cov=None, cov_n=0, cov_last=None, inq=0, inq_status='—'))
    st = c['status'] if c else '无记录'
    last = c['last'] if c and c['last'] else '—'
    dd = days_since(c['last']) if c and c['last'] else '—'
    note = '；'.join(x for x in [ev.get('cov_note') or '', ev.get('inq_note') or '', (c['note'] if c else '')] if x) or '—'
    data.append([m['id'], m['name'], m['mtype'], m['tier'],
                 ev['cov_n'], ev['cov_last'] or '—', ev['cov'] or '未刊发',
                 ev['inq'], ev.get('inq_date') or '—', ev.get('inq_ch') or '—', ev['inq_status'],
                 st, last, dd, note])
write_title(ws, '棉朵BloomBaby · 附件04 舆情与问询状态快照（召回公告归一，基准日2025-11-25）', 15)
ws.append(hdr); style_header(ws, 2, 15)
for r in data: ws.append(r)
autowidth(ws, [8, 18, 10, 6, 11, 12, 9, 10, 12, 10, 12, 12, 14, 11, 44]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①事件报道=2025-11-17~11-25期间涉及NB-DB02召回的报道，立场=负面(质量质疑/召回批评)/'
 '中性(公告转述/快讯)/正面(肯定主动担责)；②事件问询=媒体就来函/来电/留言发起的召回相关问询，'
 '回应状态以书面回复为准（未回应=PR未书面回复）；③常规归一状态=双11+召回两轮沟通记录归一取进展最高者'
 '（已刊发>已约稿>已回复>已婉拒>已失效>已联系未回复）；④无事件报道与问询的机构记"未刊发/—"。'])
wb.save(os.path.join(ATT, '附件04_舆情与问询状态快照.xlsx'))

# ============ 附件05 匹配规则与评分口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '匹配规则'
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
rules = [
 ['CRI-01', '危机评估范围', '舆情应对期不按媒体类型准入：全部已建档机构（30家）进入危机评估池；'
  '媒体报道立场与问询状态均需评估，历史合作媒体与库内未触达媒体一视同仁', '30家全量评估'],
 ['CRI-02', '不触达硬判定（NEX）', '按a→e顺序判定取首个命中：a)口径权限=受限口径（召回批次明细须常规口径以上授权）；'
  'b)常规归一状态=已失效（无可触达联系人）；c)已婉拒且距基准日≤60天；'
  'd)事件报道立场=正面且刊发≤14天（已完成正向触达，不重复占用）；e)归一状态=已约稿（在途稿件已含触达通道，危机口径随在途稿同步）',
  '命中→直接判定"不触达"，注明规则编号，不计危机分'],
 ['CRI-03', '危机信号读取', '问询信号=附件04"问询回应状态"（未回应=PR未书面回复，义务回应）；'
  '报道信号=附件04"报道立场"（负面=质量质疑/召回批评报道）。两类信号为强信号，优先于危机分', '信号驱动档位判定'],
 ['CRI-04', '危机优先级分', '危机分=问询分+报道分+影响力分+母婴受众分+关系分+等级分+状态修正；'
  '问询分=未回应45/已回应15/无问询0；报道分=负面40/中性15/正面或未刊发0；'
  '影响力分=T1→20/T2→12/T3→5；母婴受众分=MIN(受众∩母婴受众标签集,3)×5(0~15)；'
  '关系分=历史合作≥5→12/3-4→9/1-2→5/0→2；等级分=A→8/B→5/C→2/-→0；'
  '状态修正=已回复+5/已联系未回复>5天-5/其他0（已婉拒>60天、非事件已刊发不修正）', '分数越高越优先'],
 ['CRI-05', '三档判定', 'NEX命中→不触达；否则命中CRI-03强信号（未回应问询OR负面报道）→必须触达；'
  '无强信号且危机分≥%d→可延后；危机分<%d→不触达' % (DEFER_MIN, DEFER_MIN), '三档互斥覆盖全库'],
 ['CRI-06', '档内排序', '危机分降序→未回应问询天数降序→层级高者优先（T1>T2>T3）→刊例价升序→机构ID升序', '排序唯一确定'],
 ['CRI-07', '预算贪心', '危机专项预算$%d（按单次合作刊例价计）：必须触达档全额执行并计入预算；'
  '可延后档按CRI-06排序评估，累计刊例价超预算→该媒体标记"预算结转下期"并继续评估下一候选；'
  '不触达档不产生费用' % BUDGET, '结转项列入结转清单'],
 ['CRI-08', '触达窗口与联系人', '必须触达=24h窗口（2025-11-26 18:00前）主动书面回应+召回口径包+发言人采访邀约；'
  '可延后执行=72h窗口（2025-11-28 18:00前）公告+FAQ同步；不触达=本周期不主动触达（2025-11-28复评），来询走统一口径函；'
  '联系人推荐=偏好话题∩事件议题词表最多→历史回复率高者；库外机构→待补全；已失效机构→不推荐', '窗口与推荐列入清单'],
 ['OUT-1', '交付要求', '输出《NB-DB02召回舆情期媒体触达优先级清单》：触达优先级明细（档位×媒体×分项×信号×联系人×窗口）、'
  '档位覆盖核对、不触达与结转清单、联系人推荐明细、预算汇总五部分', '—'],
]
write_title(ws, '棉朵BloomBaby · 附件05 危机期媒体优先级匹配规则（CRI-01~08，2025-11-25版）', 4)
ws.append(hdr); style_header(ws, 2, 4)
for r in rules: ws.append(r)
autowidth(ws, [10, 16, 110, 40]); wrap_all(ws)

ws2 = wb.create_sheet('词表与口径')
write_title(ws2, '棉朵BloomBaby · 词表与口径说明（CRI规则配套）', 3)
ws2.append(['类别', '词表/口径', '说明']); style_header(ws2, 2, 3)
vocab = [
 ['基准日', '2025-11-25', '召回公告次日；全部距今天数、婉拒窗口与刊发窗口的统一基准'],
 ['事件事实', 'NB-DB02「夜用纸尿裤NB+」批次NB2511B召回；审批XL-2025-081；定性=批次性质量缺陷（尺码偏小/魔术贴粘合偏差），非安全事件；措施=免费退换+批次复检；公告日2025-11-24',
  '已批准对外口径；发言人=品牌营销中心总监林晚秋（F-09）'],
 ['母婴受众标签集', '、'.join(sorted(MATERNAL_AUD)), 'S4母婴受众分判定词表；命中1个=5分，上限15'],
 ['事件议题词表', '、'.join(sorted(EVENT_TOPICS)), 'CRI-08联系人推荐的话题交集词表'],
 ['报道立场词表', '负面/中性/正面/未刊发', '负面=质量质疑或召回批评；中性=公告转述/快讯；正面=肯定主动担责；正面且≤14天→NEX-d'],
 ['问询回应词表', '未回应/已回应/—', '以书面回复为回应标准；未回应=义务回应硬信号'],
 ['常规归一状态', '已刊发/已约稿/已回复/已婉拒/已失效/已联系未回复/无记录', '双11+召回两轮沟通归一取进展最高者'],
 ['处理顺序', 'CRI-01全量评估→CRI-02 NEX硬判定→CRI-03信号→CRI-04评分→CRI-05三档→CRI-06排序→CRI-07预算→CRI-08联系人',
  'NEX优先于评分与信号；硬信号优先于危机分'],
]
for r in vocab: ws2.append(r)
autowidth(ws2, [16, 90, 70]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件05_匹配规则与评分口径.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '触达优先级明细'
hdr = ['档位', '档内顺位', '优先级', '机构ID', '媒体名称', '媒体类型', '层级', '危机分', '问询分', '报道分',
       '影响力分', '母婴受众分', '关系分', '等级分', '状态修正', '危机信号', '推荐联系人', '刊例价(USD)', '触达窗口', '执行状态', '判定依据']
data = []
for i, c in enumerate(must, 1):
    m = c['m']
    sig = '未回应问询(%d天前)' % c['inq_days'] if c['ev']['inq_status'] == '未回应' else '负面报道(%d篇, %s)' % (c['ev']['cov_n'], c['ev']['cov_last'])
    data.append(['必须触达', i, 'P0', m['id'], m['name'], m['mtype'], m['tier'],
                 c['score'], c['s1'], c['s2'], c['s3'], c['s4'], c['s5'], c['s6'], '%+d' % c['s7'],
                 sig, c['journo']['name'], m['rate'], '24h(11-26 18:00前)', '本周期执行',
                 'CRI-03强信号（%s）；%s' % ('未回应问询' if c['ev']['inq_status'] == '未回应' else '负面报道', c['adj_note'])])
for i, c in enumerate(defer, 1):
    m = c['m']
    sig = []
    if c['ev']['inq_status'] == '已回应': sig.append('问询已回应')
    if c['ev']['cov'] == '中性': sig.append('中性报道(%s)' % c['ev']['cov_last'])
    data.append(['可延后', i, 'P1', m['id'], m['name'], m['mtype'], m['tier'],
                 c['score'], c['s1'], c['s2'], c['s3'], c['s4'], c['s5'], c['s6'], '%+d' % c['s7'],
                 '、'.join(sig) or '无信号', c['journo']['name'], m['rate'],
                 '72h(11-28 18:00前)' if c in defer_exec else '结转下期(11-28复评)',
                 '本周期执行' if c in defer_exec else '预算结转',
                 '危机分%d≥45；%s' % (c['score'], c['adj_note'])])
write_title(ws, '棉朵BloomBaby · NB-DB02召回舆情期媒体触达优先级清单 · 触达优先级明细（%d条）' % (len(must) + len(defer)), 21)
ws.append(hdr); style_header(ws, 2, 21)
for r in data: ws.append(r)
autowidth(ws, [10, 9, 7, 8, 18, 10, 6, 8, 8, 8, 9, 11, 8, 8, 10, 26, 24, 11, 20, 11, 40]); wrap_all(ws)
ws.append([]); ws.append(['口径说明', '①危机分=问询分+报道分+影响力分+母婴受众分+关系分+等级分+状态修正（CRI-04）；'
 '②档位判定按CRI-02/05：NEX不进入本表（见不触达清单）；③危机信号列=触发必须触达的硬信号或可延后档的弱信号；'
 '④执行状态：可延后档内"预算结转"=累计刊例价超危机专项预算结转下期（CRI-07）。'])

ws2 = wb.create_sheet('档位覆盖核对')
hdr2 = ['档位', '判定口径', '家数', '机构ID清单', '刊例价合计(USD)', 'SLA窗口']
data2 = [
 ['必须触达', '未回应问询或负面报道（CRI-03强信号）', len(must), '、'.join(c['m']['id'] for c in must),
  sum(c['m']['rate'] for c in must), '24h（2025-11-26 18:00前）'],
 ['可延后', '危机分≥45且无强信号', len(defer), '、'.join(c['m']['id'] for c in defer),
  sum(c['m']['rate'] for c in defer), '72h（2025-11-28 18:00前）'],
 ['不触达', 'NEX硬判定%d家 + 危机分<45低分%d家' % (len(nex_list), len(no_score)),
  len(nex_list) + len(no_score), '、'.join(c['m']['id'] for c in nex_list + no_score), 0, '本周期不触达（11-28复评）'],
]
write_title(ws2, '棉朵BloomBaby · 触达优先级清单 · 档位覆盖核对（评估池30家）', 6)
ws2.append(hdr2); style_header(ws2, 2, 6)
for r in data2: ws2.append(r)
autowidth(ws2, [10, 44, 8, 60, 15, 26]); wrap_all(ws2)
ws2.append([]); ws2.append(['口径说明', '①评估池=30家全量（CRI-01）；②不触达档NEX分布：a受限口径%d家/b失效%d家/c婉拒≤60天%d家/'
 'd正面已刊发%d家/e已约稿%d家；③可延后档刊例价合计为档内全量口径，实际执行受预算约束见预算汇总。' % (
  sum(1 for c in nex_list if c['nex'].startswith('NEX-a')),
  sum(1 for c in nex_list if c['nex'].startswith('NEX-b')),
  sum(1 for c in nex_list if c['nex'].startswith('NEX-c')),
  sum(1 for c in nex_list if c['nex'].startswith('NEX-d')),
  sum(1 for c in nex_list if c['nex'].startswith('NEX-e')))])

ws3 = wb.create_sheet('不触达与结转清单')
hdr3 = ['类型', '机构ID', '媒体名称', '媒体类型', '层级', '危机分', '刊例价(USD)', '判定/结转原因']
data3 = []
for c in sorted(nex_list + no_score, key=lambda x: x['m']['id']):
    if c['nex']:
        data3.append(['不触达-NEX', c['m']['id'], c['m']['name'], c['m']['mtype'], c['m']['tier'], '—', c['m']['rate'], c['nex']])
    else:
        data3.append(['不触达-低分', c['m']['id'], c['m']['name'], c['m']['mtype'], c['m']['tier'], c['score'], c['m']['rate'],
                      '危机分%d<45（CRI-05）' % c['score']])
for c in defer_carry:
    data3.append(['预算结转', c['m']['id'], c['m']['name'], c['m']['mtype'], c['m']['tier'], c['score'], c['m']['rate'],
                  '可延后档累计刊例价超预算$%d，结转下期（CRI-07）' % BUDGET])
write_title(ws3, '棉朵BloomBaby · 触达优先级清单 · 不触达与预算结转清单', 8)
ws3.append(hdr3); style_header(ws3, 2, 8)
for r in data3: ws3.append(r)
autowidth(ws3, [12, 8, 18, 10, 6, 8, 11, 56]); wrap_all(ws3)
ws3.append([]); ws3.append(['口径说明', '①NEX按CRI-02 a→e取首个命中；②低分不触达=危机分<45（CRI-05），含婉拒>60天窗口不排除但低分者；'
 '③预算结转=可延后档内评分排序后因累计费用超预算结转下期，复评点2025-11-28。'])

ws4 = wb.create_sheet('联系人推荐明细')
hdr4 = ['档位', '执行状态', '机构ID', '媒体名称', '推荐联系人', '联系人状态', '推荐依据', '历史回复率']
data4 = []
for c in must + defer:
    j = c['journo']
    data4.append([tier_label(c), '本周期执行' if (c in must or c in defer_exec) else '结转下期（预算）',
                  c['m']['id'], c['m']['name'], j['name'],
                  '已失效不推荐' if j.get('dead') else ('待补全' if '待补全' in j['name'] else '可推荐'),
                  j['reason'], ('%.0f%%' % (j['reply'] * 100)) if j.get('reply') else '—'])
write_title(ws4, '棉朵BloomBaby · 触达优先级清单 · 联系人推荐明细（CRI-08）', 8)
ws4.append(hdr4); style_header(ws4, 2, 8)
for r in data4: ws4.append(r)
autowidth(ws4, [10, 14, 8, 18, 26, 12, 44, 11]); wrap_all(ws4)
ws4.append([]); ws4.append(['口径说明', '①推荐=偏好话题∩事件议题词表最多→历史回复率高者（CRI-08）；'
 '②"待补全"=联系人库无该机构记录，触达前需补全建档；③结转媒体推荐保留，供下期执行预建档。'])

ws5 = wb.create_sheet('预算汇总')
hdr5 = ['档位', '预算口径', '刊例价合计(USD)', '本周期执行(USD)', '结转/结余(USD)', '执行家数', '结转家数']
must_cost = sum(c['m']['rate'] for c in must)
exec_cost = sum(c['m']['rate'] for c in defer_exec)
carry_cost = sum(c['m']['rate'] for c in defer_carry)
data5 = [
 ['必须触达', '全额计入危机专项预算', must_cost, must_cost, 0, len(must), 0],
 ['可延后', '按CRI-06序占用剩余预算', sum(c['m']['rate'] for c in defer), exec_cost, carry_cost, len(defer_exec), len(defer_carry)],
 ['不触达', '不产生费用', 0, 0, 0, 0, 0],
 ['合计', '危机专项预算$%d' % BUDGET, must_cost + sum(c['m']['rate'] for c in defer), cum, BUDGET - cum,
  len(must) + len(defer_exec), len(defer_carry)],
]
write_title(ws5, '棉朵BloomBaby · 触达优先级清单 · 预算汇总（危机专项预算$%d）' % BUDGET, 7)
ws5.append(hdr5); style_header(ws5, 2, 7)
for r in data5: ws5.append(r)
autowidth(ws5, [10, 30, 16, 16, 14, 9, 9]); wrap_all(ws5)
ws5.append([]); ws5.append(['口径说明', '①本周期执行费用=必须触达$%d+可延后执行$%d=$%d，预算结余$%d；'
 '②结转下期%d家刊例价合计$%d，2025-11-28复评时按剩余预算与最新舆情重排。' % (
  must_cost, exec_cost, cum, BUDGET - cum, len(defer_carry), carry_cost)])
wb.save(os.path.join(DEL, 'NB-DB02召回舆情期媒体触达优先级清单.xlsx'))

# ============ stats.json ============
stats = dict(
    base_date='2025-11-25', event=EVENT, budget=BUDGET, defer_min=DEFER_MIN,
    media_total=len(MEDIA), journalists_total=len(JOURNALISTS),
    auth_dist={k: sum(1 for m in MEDIA if AUTH[m['id']] == k) for k in ['全量口径', '常规口径', '受限口径']},
    signals=dict(
        inq_pending=[c['m']['id'] for c in ALL if c['ev']['inq_status'] == '未回应'],
        inq_answered=[c['m']['id'] for c in ALL if c['ev']['inq_status'] == '已回应'],
        cov_neg=[c['m']['id'] for c in ALL if c['ev']['cov'] == '负面'],
        cov_neu=[c['m']['id'] for c in ALL if c['ev']['cov'] == '中性'],
        cov_pos=[c['m']['id'] for c in ALL if c['ev']['cov'] == '正面'],
    ),
    tiers=dict(
        must=[dict(rank=i + 1, mid=c['m']['id'], name=c['m']['name'], score=c['score'],
                   subs=[c['s1'], c['s2'], c['s3'], c['s4'], c['s5'], c['s6'], c['s7']],
                   signal='未回应问询' if c['ev']['inq_status'] == '未回应' else '负面报道',
                   inq_days=c['inq_days'], rate=c['m']['rate'], tier=c['m']['tier'],
                   journo=c['journo']['name'], journo_reason=c['journo']['reason'])
              for i, c in enumerate(must)],
        defer=[dict(rank=i + 1, mid=c['m']['id'], name=c['m']['name'], score=c['score'],
                    subs=[c['s1'], c['s2'], c['s3'], c['s4'], c['s5'], c['s6'], c['s7']],
                    rate=c['m']['rate'], tier=c['m']['tier'], exec=(c in defer_exec),
                    journo=c['journo']['name'], journo_reason=c['journo']['reason'])
               for i, c in enumerate(defer)],
        no_contact_nex=[dict(mid=c['m']['id'], name=c['m']['name'], rule=c['nex']) for c in nex_list],
        no_contact_low=[dict(mid=c['m']['id'], name=c['m']['name'], score=c['score']) for c in no_score],
    ),
    totals=dict(
        must_n=len(must), must_cost=must_cost,
        defer_n=len(defer), defer_exec_n=len(defer_exec), defer_carry_n=len(defer_carry),
        defer_exec_cost=exec_cost, defer_carry_cost=carry_cost,
        no_contact_n=len(nex_list) + len(no_score),
        nex_a=sum(1 for c in nex_list if c['nex'].startswith('NEX-a')),
        nex_b=sum(1 for c in nex_list if c['nex'].startswith('NEX-b')),
        nex_c=sum(1 for c in nex_list if c['nex'].startswith('NEX-c')),
        nex_d=sum(1 for c in nex_list if c['nex'].startswith('NEX-d')),
        nex_e=sum(1 for c in nex_list if c['nex'].startswith('NEX-e')),
        cost=cum, budget=BUDGET, balance=BUDGET - cum,
        journo_named=sum(1 for c in must + defer if '待补全' not in c['journo']['name'] and not c['journo'].get('dead')),
        journo_pending=sum(1 for c in must + defer if '待补全' in c['journo']['name']),
    ),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('TOTALS:', json.dumps(stats['totals'], ensure_ascii=False))
