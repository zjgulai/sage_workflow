#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037473922584383 发布商业内容（P1 meta_hit=true）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌营销中心，双12大促（发布窗口2025-12-05~12-12，高潮日12-12）
# 排期锁定前，对20条待发布商业内容任务（6平台）执行档期冲突/频控/授权有效性核验，
# 按 SCH-STD-02 规则（SCH-01~10 + 判定口径 C-01~05）输出《双12商业内容发布排期执行单》。
# 处置顺序：取消→转人工→补件后发布→延期→按期发布；同批次任务互不占位、独立判定。
# 自包含：平台参数/台账/授权/资源位全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_DATE = dt.date(2025, 12, 1)          # 核查基准日
WIN_START, WIN_END = dt.date(2025, 12, 5), dt.date(2025, 12, 12)   # 双12发布窗口

def D(s):
    return dt.date.fromisoformat(s)

def iso_w(d):
    return 'W%02d' % d.isocalendar()[1]

# ============ 平台参数表（附件02，SCH-STD-02） ============
# (code, 平台名, 日上限(None=不设), 周上限(None=不设), 支持形态)
PLAT = OrderedDict([
 ('DY',  dict(name='抖音电商',        day_cap=3, week_cap=None, forms=['短视频', '直播口播切片', '图文'])),
 ('RED', dict(name='小红书',          day_cap=2, week_cap=None, forms=['图文笔记', '短视频', '达人合作笔记'])),
 ('TT',  dict(name='TikTok Shop US',  day_cap=3, week_cap=None, forms=['短视频', '达人合作视频'])),
 ('KS',  dict(name='快手',            day_cap=2, week_cap=None, forms=['短视频', '直播口播切片'])),
 ('WX',  dict(name='微信视频号',      day_cap=2, week_cap=4,    forms=['短视频', '直播口播切片', '图文'])),
 ('AMZ', dict(name='Amazon Posts',    day_cap=None, week_cap=2, forms=['图文'])),
])

# ============ 排期占用台账（附件03，非本批已锁定内容） ============
# 平台日占用：同平台同日已锁定商业内容条数（未列=0）
OCC_DAY = {
 ('DY', '2025-12-06'): 2, ('DY', '2025-12-07'): 1, ('DY', '2025-12-08'): 3,
 ('DY', '2025-12-09'): 1, ('DY', '2025-12-10'): 3, ('DY', '2025-12-12'): 2,
 ('RED', '2025-12-06'): 1, ('RED', '2025-12-09'): 2, ('RED', '2025-12-12'): 1,
 ('TT', '2025-12-08'): 2, ('TT', '2025-12-09'): 1, ('TT', '2025-12-11'): 3,
 ('KS', '2025-12-07'): 1, ('KS', '2025-12-12'): 2,
 ('WX', '2025-12-08'): 1, ('WX', '2025-12-09'): 1, ('WX', '2025-12-11'): 1, ('WX', '2025-12-12'): 1,
}
# 平台周占用（WX/AMZ 按 ISO 自然周）：(code, ISO周) -> 已占用条数明细
OCC_WEEK = {
 ('WX', 'W50'): ['2025-12-08', '2025-12-09', '2025-12-11', '2025-12-12'],
 ('AMZ', 'W49'): [],
 ('AMZ', 'W50'): ['2025-12-09', '2025-12-12'],
}
# 达人周频台账：同达人同 ISO 自然周已发商业合作条数（未列=0）
KOL_WEEK = {
 ('KOL-TT-09', 'W50'): ['2025-12-08'],
}
# SKU 近7日已发台账：(code, SKU) -> [已发布日期]，用于 SCH-04 滚动窗核对
SKU_7D = {
 ('DY', 'NB-DB03'): ['2025-12-02', '2025-12-04'],
 ('RED', 'NB-DB03'): ['2025-12-03'],
 ('KS', 'BB-1000V2'): ['2025-12-01'],
}

# ============ 达人授权与报备台账（附件04） ============
# kol: (授权起始, 授权到期, 授权状态, 蒲公英报备号, 报备有效期, 备注)
AUTH = OrderedDict([
 ('KOL-RED-02', ('2025-06-01', '2025-11-30', '已解约', 'PD-77022', '2026-02-28', '达人单方面终止合作，授权已随解约失效')),
 ('KOL-RED-03', ('2025-09-01', '2026-01-15', '有效',   'PD-77001', '2026-02-28', '蒲公英报备在期')),
 ('KOL-RED-05', ('2025-10-01', '2026-03-31', '有效',   'PD-90210', '2026-04-30', '本人报备号为PD-90210')),
 ('KOL-RED-07', ('2025-11-01', '2026-04-30', '有效',   'PD-88421', '2026-05-31', '报备号PD-88421登记达人为本账号')),
 ('KOL-TT-09',  ('2025-07-15', '2025-12-31', '有效',   '—',        '—',          'TikTok达人，披露标记按SCH-10核对')),
 ('KOL-TT-11',  ('2025-05-20', '2025-11-28', '续约中', '—',        '—',          '续约合同流程中，新授权书未归档')),
 ('KOL-TT-15',  ('2025-08-01', '2026-01-31', '有效',   '—',        '—',          '备用达人')),
])

# ============ 资源位（附件05） ============
# task_id -> (资源位名称, 锁定日期)
RESOURCE = {
 'T-03': ('抖音商城双12主会场资源位', '2025-12-10'),
 'T-19': ('小红书双12会场资源位',     '2025-12-11'),
}
RESOURCE_FREE = ('KS-RES-03', '快手品牌狂欢日资源位', '2025-12-12', '品牌方已释放，本批任务未绑定')

# ============ 发布任务单（附件01，20条） ============
# (tid, code, 形态, 标题, SKU, 计划日期, 时段, 审核, 素材, 达人, 披露, 报备号, 备注)
TASKS = [
 ('T-01', 'RED', '达人合作笔记', '双12必囤：NB-DB03云感纸尿裤开箱实测', 'NB-DB03', '2025-12-09', '日间档', '通过', '已就绪', 'KOL-RED-02', '—', 'PD-77022', '达人11月底解约'),
 ('T-02', 'KS',  '短视频',       'BB-1000V2双12到手价实测：一键折叠带娃出行', 'BB-1000V2', '2025-12-07', '黄金档', '驳回', '已就绪', '—', '—', '—', '审核驳回：价格表述违规'),
 ('T-03', 'DY',  '短视频',       '双12主会场：棉朵BloomBaby全场满减攻略', 'BF-150', '2025-12-10', '黄金档', '通过', '已就绪', '—', '—', '—', '绑定商城主会场资源位'),
 ('T-04', 'RED', '达人合作笔记', '双12母婴清单：PT-03恒温睡袋冬夜实测', 'PT-03', '2025-12-10', '日间档', '通过', '已就绪', 'KOL-RED-05', '—', 'PD-88421', '报备号系达人机构提供'),
 ('T-05', 'TT',  '达人合作视频', 'BF-150防胀气奶瓶双12囤货指南', 'BF-150', '2025-12-08', '日间档', '通过', '已就绪', 'KOL-TT-11', '是', '—', '达人授权续约流程中'),
 ('T-06', 'DY',  '短视频',       'HT-01吸奶器双12首发：静音模式实测', 'HT-01', '2025-12-06', '日间档', '审核中', '已就绪', '—', '—', '—', '终审排队中'),
 ('T-07', 'KS',  '直播口播切片', '双12直播高光：SC-250辅食餐具套组秒杀时刻', 'SC-250', '2025-12-09', '黄金档', '通过', '剪辑中', '—', '—', '—', '切片待出片'),
 ('T-08', 'TT',  '短视频',       'TK-100学饮杯双12好价：宝宝自主喝水神器', 'TK-100', '2025-12-09', '日间档', '通过', '已就绪', '—', '否', '—', '带货短视频'),
 ('T-09', 'DY',  '图文',         '双12预告：CM-90棉柔巾全家桶到手攻略', 'CM-90', '2025-12-03', '日间档', '通过', '已就绪', '—', '—', '—', '排期早于窗口'),
 ('T-10', 'DY',  '短视频',       'BF-150奶瓶双12返场：防胀气结构拆解', 'BF-150', '2025-12-08', '黄金档', '通过', '已就绪', '—', '—', '—', ''),
 ('T-11', 'WX',  '直播口播切片', '双12直播战报：CM-90棉柔巾万箱秒杀', 'CM-90', '2025-12-12', '黄金档', '通过', '已就绪', '—', '—', '—', ''),
 ('T-12', 'AMZ', '图文',         'FW-80辅食机双12套装：新手爸妈厨房帮手', 'FW-80', '2025-12-10', '日间档', '通过', '已就绪', '—', '—', '—', ''),
 ('T-13', 'DY',  '短视频',       'NB-DB03双12加购提醒：云感表层锁水实测', 'NB-DB03', '2025-12-07', '日间档', '通过', '已就绪', '—', '—', '—', 'SKU频控观察对象'),
 ('T-14', 'TT',  '达人合作视频', 'SC-250餐具双12开箱：海外妈妈圈爆款', 'SC-250', '2025-12-10', '日间档', '通过', '已就绪', 'KOL-TT-09', '是', '—', ''),
 ('T-15', 'DY',  '直播口播切片', '双12直播讲解：BF-150奶瓶奶嘴流速怎么选', 'BF-150', '2025-12-07', '黄金档', '通过', '已就绪', '—', '—', '—', ''),
 ('T-16', 'RED', '图文笔记',     '双12囤货清单：PT-03睡袋+棉柔巾组合实测', 'PT-03', '2025-12-06', '日间档', '通过', '已就绪', '—', '—', '—', '自营账号发布'),
 ('T-17', 'TT',  '短视频',       'CM-90 cotton tissue 12.12 deal review', 'CM-90', '2025-12-08', '日间档', '通过', '已就绪', '—', '是', '—', ''),
 ('T-18', 'KS',  '短视频',       'SC-250餐具双12专场：耐摔实测', 'SC-250', '2025-12-07', '日间档', '通过', '已就绪', '—', '—', '—', ''),
 ('T-19', 'RED', '达人合作笔记', '双12母婴好物：NB-DB03纸尿裤7天试用报告', 'NB-DB03', '2025-12-11', '日间档', '通过', '已就绪', 'KOL-RED-03', '—', 'PD-77001', '绑定会场资源位'),
 ('T-20', 'AMZ', '图文',         'FW-80 holiday bundle: 12.12 gift set for new parents', 'FW-80', '2025-12-05', '日间档', '通过', '已就绪', '—', '—', '—', ''),
]
assert len(TASKS) == 20

# ============ 判定引擎（与附件02 SCH-01~10 + 口径 C-01~05 一致） ============
def sku_count(code, sku, d):
    """SCH-04：候选日发布后，同SKU同平台7日滚动窗（含d，向前6日）内已发条数（不含本任务）"""
    lo = d - dt.timedelta(days=6)
    return sum(1 for s in SKU_7D.get((code, sku), []) if lo <= D(s) <= d)

def feasible_day(code, sku, d):
    """日上限 + SKU频控（台账口径，本批互不占位）"""
    p = PLAT[code]
    if p['day_cap'] is not None and OCC_DAY.get((code, d.isoformat()), 0) + 1 > p['day_cap']:
        return False
    if sku_count(code, sku, d) + 1 > 2:
        return False
    return True

def scan_next(code, sku, d):
    """C-03：自 d 起逐日向后扫描首个满足日上限+SKU频控的日期（不限窗口）"""
    cur = d
    while not feasible_day(code, sku, cur):
        cur += dt.timedelta(days=1)
    return cur

def judge(t):
    """返回 dict(处置, 命中规则, 新档期, 说明, 风险标注)"""
    tid, code, form, title, sku, plan_s, slot, audit, mat, kol, disc, bao, note = t
    plan = D(plan_s)
    hits = []
    # ---- 取消：SCH-06 授权过期且解约 / SCH-09 审核驳回 ----
    if kol != '—':
        a = AUTH[kol]
        if a[2] == '已解约':
            hits.append(('SCH-06', '达人授权到期日%s且状态=已解约' % a[1]))
            return dict(disp='取消', hits=hits, new=None,
                        note='达人%s授权已于%s到期且解约，内容不得发布' % (kol, a[1]))
    if audit == '驳回':
        hits.append(('SCH-09', '内容审核状态=驳回'))
        return dict(disp='取消', hits=hits, new=None, note='审核驳回内容不得发布')
    # ---- 转人工：SCH-08 资源位冲突 / SCH-07 报备不符 ----
    res = RESOURCE.get(tid)
    if res:
        rd = D(res[1])
        if rd != plan:
            hits.append(('SCH-08', '计划日%s≠资源位锁定日%s' % (plan_s, res[1])))
            return dict(disp='转人工', hits=hits, new=None,
                        note='计划日期与资源位%s锁定日%s不一致' % (res[0], res[1]))
        if PLAT[code]['day_cap'] is not None and OCC_DAY.get((code, res[1]), 0) + 1 > PLAT[code]['day_cap']:
            hits.append(('SCH-08', '资源位日%s该账号已锁定%d条=日上限%d' % (res[1], OCC_DAY[(code, res[1])], PLAT[code]['day_cap'])))
            hits.append(('SCH-02', '同平台同日全部商业内容≤%d' % PLAT[code]['day_cap']))
            return dict(disp='转人工', hits=hits, new=None,
                        note='资源位%s须%s当日发布，当日%s已锁定%d条达日上限，须与平台侧协调挤占或调换' % (res[0], res[1], code, OCC_DAY[(code, res[1])]))
    if code == 'RED' and kol != '—':
        reg = AUTH[kol][3]
        if bao == '—':
            hits.append(('SCH-07', '小红书达人合作笔记缺蒲公英报备号'))
            return dict(disp='补件后发布', hits=hits, new=None, note='补蒲公英报备号后重核')
        owner = [k for k, v in AUTH.items() if v[3] == bao]
        if not owner or owner[0] != kol:
            hits.append(('SCH-07', '报备号%s登记达人为%s，与本任务达人%s不符' % (bao, owner[0] if owner else '无', kol)))
            return dict(disp='转人工', hits=hits, new=None,
                        note='报备号%s与达人%s不一致，须与达人机构核对重新报备' % (bao, kol))
    # ---- 补件：SCH-06 续约中 / SCH-09 审核中 / SCH-10 素材缺失或披露未标 ----
    if kol != '—' and AUTH[kol][2] == '续约中' and plan > D(AUTH[kol][1]):
        hits.append(('SCH-06', '授权%s已到期，状态=续约中' % AUTH[kol][1]))
        return dict(disp='补件后发布', hits=hits, new=None,
                    note='待新授权书归档后按原档期%s重核（当日占用有余量）' % plan_s)
    if audit == '审核中':
        hits.append(('SCH-09', '内容审核状态=审核中'))
        return dict(disp='补件后发布', hits=hits, new=None, note='审核通过后按原档期%s发布' % plan_s)
    if mat in ('缺失', '剪辑中'):
        hits.append(('SCH-10', '素材状态=%s' % mat))
        return dict(disp='补件后发布', hits=hits, new=None, note='素材到位后按原档期%s发布' % plan_s)
    if code == 'TT' and disc == '否':
        hits.append(('SCH-10', 'TikTok带货/达人内容披露标记=否'))
        return dict(disp='补件后发布', hits=hits, new=None, note='补标广告披露后按原档期%s发布' % plan_s)
    # ---- 延期：SCH-01 窗口 / SCH-02 日上限 / SCH-03 周上限 / SCH-04 SKU频控 / SCH-05 达人周频 ----
    if plan < WIN_START:
        hits.append(('SCH-01', '计划日%s早于发布窗口%s' % (plan_s, WIN_START.isoformat())))
        nd = scan_next(code, sku, WIN_START)
        return dict(disp='延期', hits=hits, new=nd, note='顺延至窗口内首个满足档期要求的日期%s' % nd.isoformat())
    if plan > WIN_END:
        hits.append(('SCH-01', '计划日%s晚于发布窗口%s' % (plan_s, WIN_END.isoformat())))
        return dict(disp='延期', hits=hits, new=WIN_END, note='双12主题内容不得晚于12-12，改期至窗口末日')
    p = PLAT[code]
    if p['week_cap'] is not None:
        w = iso_w(plan)
        used = len(OCC_WEEK.get((code, w), []))
        if used + 1 > p['week_cap']:
            hits.append(('SCH-03', '%s %s已占用%d条=周上限%d' % (code, w, used, p['week_cap'])))
            nd = plan + dt.timedelta(days=7)
            note = '顺延至下一自然周%s同一星期几%s' % (iso_w(nd), nd.isoformat())
            risk = '错过双12窗口（%s~%s），须运营确认' % (WIN_START.isoformat(), WIN_END.isoformat()) if nd > WIN_END else ''
            return dict(disp='延期', hits=hits, new=nd, note=note, risk=risk)
    if kol != '—':
        w = iso_w(plan)
        used = len(KOL_WEEK.get((kol, w), []))
        if used + 1 > 1:
            hits.append(('SCH-05', '达人%s %s已发商业合作%d条=周上限1' % (kol, w, used)))
            nd = plan + dt.timedelta(days=7)
            return dict(disp='延期', hits=hits, new=nd, note='顺延至下一自然周%s同一星期几%s' % (iso_w(nd), nd.isoformat()))
    if sku_count(code, sku, plan) + 1 > 2:
        hist = [s for s in SKU_7D.get((code, sku), []) if plan - dt.timedelta(days=6) <= D(s) <= plan]
        hits.append(('SCH-04', '%s近7日（%s~%s）已发%d条=上限2' % (sku, (plan - dt.timedelta(days=6)).isoformat(), plan_s, len(hist))))
        nd = scan_next(code, sku, plan + dt.timedelta(days=1))
        return dict(disp='延期', hits=hits, new=nd, note='顺延至%s：滚动窗内已发条数降至上限内' % nd.isoformat())
    if p['day_cap'] is not None and OCC_DAY.get((code, plan_s), 0) + 1 > p['day_cap']:
        hits.append(('SCH-02', '%s %s已锁定%d条=日上限%d' % (code, plan_s, OCC_DAY[(code, plan_s)], p['day_cap'])))
        nd = scan_next(code, sku, plan + dt.timedelta(days=1))
        note = '顺延至%s（当日占用%d条有余量）' % (nd.isoformat(), OCC_DAY.get((code, nd.isoformat()), 0))
        risk = '错过双12窗口，须运营确认' if nd > WIN_END else ''
        return dict(disp='延期', hits=hits, new=nd, note=note, risk=risk)
    # ---- 按期发布 ----
    extra = ''
    if res:
        extra = '资源位%s锁定日%s与计划一致' % (res[0], res[1])
    return dict(disp='按期发布', hits=hits, new=plan, note=extra or '全部规则通过')

results = OrderedDict()
for t in TASKS:
    r = judge(t)
    r.setdefault('risk', '')
    results[t[0]] = r
    print('%-5s %-4s %-12s %s -> %-6s %-22s 新档期=%s %s' % (
        t[0], t[1], t[2], t[5], r['disp'], '/'.join(h[0] for h in r['hits']),
        r['new'].isoformat() if r['new'] else '—', r.get('risk') or ''))

DIST = OrderedDict((k, sum(1 for r in results.values() if r['disp'] == k))
                   for k in ['按期发布', '延期', '补件后发布', '转人工', '取消'])
print('处置分布:', dict(DIST))
RULE_HITS = {}
for t in TASKS:
    for h in results[t[0]]['hits']:
        RULE_HITS[h[0]] = RULE_HITS.get(h[0], 0) + 1
print('规则命中:', RULE_HITS)
assert DIST == {'按期发布': 6, '延期': 6, '补件后发布': 4, '转人工': 2, '取消': 2}, DIST

TBL = {t[0]: t for t in TASKS}

# ============ 附件01 双12商业内容发布任务单 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发布任务单'
write_title(ws, '棉朵BloomBaby · 附件01 双12商业内容发布任务单（导出日2025-12-01，发布窗口2025-12-05~12-12）', 14)
ws.append([])
hdr = ['任务ID', '平台', '内容形态', '内容标题', 'SKU', '计划发布日期', '计划时段', '内容审核状态',
       '素材状态', '达人ID', '披露标记', '蒲公英报备号', '绑定资源位', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for t in TASKS:
    tid, code, form, title, sku, plan_s, slot, audit, mat, kol, disc, bao, note = t
    res = RESOURCE.get(tid)
    ws.append([tid, PLAT[code]['name'], form, title, sku, plan_s, slot, audit, mat, kol, disc, bao,
               ('%s（%s）' % (res[0], res[1])) if res else '—', note])
autowidth(ws, [8, 15, 13, 46, 10, 13, 9, 12, 10, 12, 9, 13, 26, 22])
wrap_all(ws, ws.max_row - len(TASKS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('任务口径', '本表为内容运营系统导出的双12大促商业内容发布任务20条，覆盖6个平台；任务按平台独立判定，同批次任务互不占位'),
 ('平台编码', '抖音电商=DY、小红书=RED、TikTok Shop US=TT、快手=KS、微信视频号=WX、Amazon Posts=AMZ；平台参数（日/周上限、支持形态）见附件02'),
 ('字段说明', '「达人ID/披露标记/蒲公英报备号」仅适用于对应类型内容，不适用记"—"；「绑定资源位」任务须在资源位锁定日当日发布（SCH-08）；「披露标记」仅TikTok带货/达人内容强制'),
 ('判定流程', '按附件02 SCH-01~10与判定口径C-01~05执行：取消→转人工→补件后发布→延期→按期发布，命中即定'),
]:
    ws2.append([a, b])
autowidth(ws2, [12, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_双12商业内容发布任务单.xlsx')); print('att01 done')

# ============ 附件02 发布排期规则SCH-STD-02 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '排期规则'
write_title(ws, '棉朵BloomBaby · 附件02 发布排期规则 SCH-STD-02（SCH-01~10，双12版 2025-12-01）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['SCH-01', '发布窗口', '双12发布窗口=2025-12-05~2025-12-12（含首尾，12-12为高潮日）；计划日早于窗口→顺延至窗口内首个满足档期要求的日期；计划日晚于窗口→改期至窗口末日12-12（双12主题内容不得晚于12-12发布）', '延期'],
 ['SCH-02', '平台日上限', '同平台同日全部商业内容≤日上限（含已锁定排期，占用以附件03为准）：抖音3/小红书2/TikTok Shop3/快手2/视频号2；超限→顺延至首个满足日上限的日期；Amazon Posts不设日上限', '延期'],
 ['SCH-03', '平台周上限', '视频号同ISO自然周≤4条、Amazon Posts同ISO自然周≤2次（含已锁定，附件03周台账）；超限→顺延至下一自然周同一星期几；顺延出双12窗口须在报告中标注', '延期'],
 ['SCH-04', 'SKU频控', '同SKU同平台任意7日滚动窗（含发布日向前6日）内全部商业内容≤2条（含台账近7日已发，附件03）；超限→向后顺延至首个满足滚动窗的日期', '延期'],
 ['SCH-05', '达人周频控', '同达人同ISO自然周商业合作内容≤1条（含台账已发，附件03）；超限→顺延至下一自然周同一星期几', '延期'],
 ['SCH-06', '达人授权有效性', '达人合作内容须 授权到期日≥实际发布日（含顺延新档期）；授权已到期且状态=已解约→取消；已到期且状态=续约中→补件（新授权书归档后重核档期）；有效但到期日<实际发布日→补件（授权展期函）', '取消/补件'],
 ['SCH-07', '小红书报备', '小红书达人合作笔记须蒲公英报备号与附件04报备台账一致且在有效期内；报备号缺失→补件；报备号登记达人与任务达人不一致或报备失效→转人工', '补件/转人工'],
 ['SCH-08', '资源位锁定', '绑定资源位任务须在资源位锁定日当日发布；资源位日该账号发布条件不满足（日上限超限等）→转人工协调，不得自行顺延；计划日与资源位日不一致→转人工', '转人工'],
 ['SCH-09', '内容审核状态', '内容审核状态=驳回→取消；审核中→补件（审核通过后按原档期重核）；通过→继续核验', '取消/补件'],
 ['SCH-10', '素材与披露', '素材状态=缺失/剪辑中→补件；TikTok带货/达人内容披露标记=否→补件；小红书自营（非达人）笔记不要求蒲公英报备', '补件'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [9, 14, 105, 12]); wrap_all(ws, ws.max_row - len(rules) + 1)
ws2 = wb.create_sheet('平台参数表')
ws2.append(['平台编码', '平台', '日上限(条/日)', '周上限(条/ISO自然周)', '支持内容形态']); style_header(ws2, 1, 5)
for code, p in PLAT.items():
    ws2.append([code, p['name'], p['day_cap'] if p['day_cap'] is not None else '不设（适用周上限）',
                p['week_cap'] if p['week_cap'] is not None else '—', '、'.join(p['forms'])])
autowidth(ws2, [9, 16, 22, 24, 40]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('判定口径')
ws3.append(['口径编号', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('C-01', '处置顺序：取消→转人工→补件后发布→延期→按期发布，命中即定；同一任务命中多条规则时分类取顺序首个，其余命中规则在明细中列示'),
 ('C-02', '独立判定：同批次20条任务互不占位，占用一律以附件03台账为准；延期任务新档期同样按台账核对，不回写台账'),
 ('C-03', '顺延扫描：逐日向后扫描至首个满足全部档期要求（日上限+SKU频控）的日期；周上限/达人周频超限顺延至下一自然周同一星期几；延期处置必须给出具体新日期与依据'),
 ('C-04', 'ISO自然周：周一至周日；W49=2025-12-01~12-07、W50=2025-12-08~12-14、W51=2025-12-15~12-21'),
 ('C-05', '交付要求：《双12商业内容发布排期执行单.xlsx》含发布执行明细、规则命中明细、处置统计、口径说明四表；全部数字可由附件01~05按SCH-01~10复算'),
]:
    ws3.append([a, b])
autowidth(ws3, [9, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_发布排期规则SCH-STD-02.xlsx')); print('att02 done')

# ============ 附件03 平台排期占用与频次台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '平台日占用'
write_title(ws, '棉朵BloomBaby · 附件03 平台排期占用与频次台账（锁定口径2025-12-01）', 4)
ws.append([])
hdr = ['平台编码', '平台', '日期', '已锁定商业内容(条)', '日上限', '占用说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for (code, d), n in sorted(OCC_DAY.items(), key=lambda x: (x[0][0], x[0][1])):
    p = PLAT[code]
    ws.append([code, p['name'], d, n, p['day_cap'] if p['day_cap'] is not None else '—',
               '已满' if p['day_cap'] is not None and n >= p['day_cap'] else '有余量'])
autowidth(ws, [9, 15, 12, 18, 8, 10]); wrap_all(ws, ws.max_row - len(OCC_DAY) + 1)
ws2 = wb.create_sheet('周频次台账')
ws2.append(['平台编码', '平台', 'ISO自然周', '已锁定/已发(条)', '周上限', '明细日期']); style_header(ws2, 1, 6)
for (code, w), ds in sorted(OCC_WEEK.items()):
    p = PLAT[code]
    ws2.append([code, p['name'], w, len(ds), p['week_cap'], '、'.join(ds) if ds else '—'])
autowidth(ws2, [9, 15, 10, 16, 8, 40]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('达人周频台账')
ws3.append(['达人ID', 'ISO自然周', '已发商业合作(条)', '明细日期', '周上限']); style_header(ws3, 1, 5)
for (kol, w), ds in sorted(KOL_WEEK.items()):
    ws3.append([kol, w, len(ds), '、'.join(ds), 1])
for kol in ['KOL-RED-02', 'KOL-RED-03', 'KOL-RED-05', 'KOL-TT-11']:
    ws3.append([kol, 'W50', 0, '—', 1])
autowidth(ws3, [12, 10, 16, 24, 8]); wrap_all(ws3, 2)
ws4 = wb.create_sheet('SKU近7日已发台账')
ws4.append(['平台编码', '平台', 'SKU', '近7日已发布日期', '已发(条)']); style_header(ws4, 1, 5)
for (code, sku), ds in sorted(SKU_7D.items()):
    ws4.append([code, PLAT[code]['name'], sku, '、'.join(ds), len(ds)])
autowidth(ws4, [9, 15, 10, 40, 8]); wrap_all(ws4, 2)
ws5 = wb.create_sheet('口径说明')
ws5.append(['说明项', '内容']); style_header(ws5, 1, 2)
for a, b in [
 ('台账口径', '本台账为截至2025-12-01各平台已锁定/已发布商业内容占用，是SCH-02~05核对的唯一占用基准；未列示的平台×日期占用=0'),
 ('独立判定', '同批次20条待发布任务互不占位：某任务判定延期后不回写台账，其余任务仍按本台账核对'),
 ('SKU频控', '「近7日已发布日期」为该SKU该平台近7日内已发布记录；判定时以候选发布日向前6日（含发布日共7日滚动窗）计数，含本任务≤2'),
 ('达人周频', '同达人同ISO自然周已发本品牌商业合作条数，上限1条；未列示达人记0条'),
]:
    ws5.append([a, b])
autowidth(ws5, [12, 110]); wrap_all(ws5, 2)
wb.save(os.path.join(ATT, '附件03_平台排期占用与频次台账.xlsx')); print('att03 done')

# ============ 附件04 达人授权与报备台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '达人授权台账'
write_title(ws, '棉朵BloomBaby · 附件04 达人授权与报备台账（口径2025-12-01）', 7)
ws.append([])
hdr = ['达人ID', '授权起始日', '授权到期日', '授权状态', '蒲公英报备号', '报备有效期至', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for kol, a in AUTH.items():
    ws.append([kol, a[0], a[1], a[2], a[3], a[4], a[5]])
autowidth(ws, [12, 12, 12, 10, 13, 13, 52]); wrap_all(ws, ws.max_row - len(AUTH) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('授权状态', '有效=授权在期内可发布；续约中=授权已到期、续约合同流程中（新授权书未归档，按SCH-06补件）；已解约=合作终止、授权失效（按SCH-06取消）'),
 ('核对口径', '授权到期日须≥任务实际发布日（含延期后的新档期）；报备号仅适用于小红书达人合作笔记，须与本台账达人一致且在报备有效期内'),
 ('TikTok达人', 'TikTok达人合作走平台披露标记（SCH-10）与授权到期核对，不适用蒲公英报备号'),
]:
    ws2.append([a, b])
autowidth(ws2, [12, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_达人授权与报备台账.xlsx')); print('att04 done')

# ============ 附件05 双12档期资源位与主题窗口 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资源位与主题窗口'
write_title(ws, '棉朵BloomBaby · 附件05 双12档期资源位与主题窗口（2025-12-01）', 5)
ws.append([])
hdr = ['资源位编号', '资源位名称', '锁定日期', '绑定任务', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ws.append(['DY-RES-01', '抖音商城双12主会场资源位', '2025-12-10', 'T-03', '平台招商资源位，须锁定日当日发布，不可顺延（SCH-08）'])
ws.append(['RED-RES-02', '小红书双12会场资源位', '2025-12-11', 'T-19', '会场合作资源位，须锁定日当日发布'])
ws.append(list(RESOURCE_FREE[:4]) + [RESOURCE_FREE[3]] if False else
          [RESOURCE_FREE[0], RESOURCE_FREE[1], RESOURCE_FREE[2], '—', RESOURCE_FREE[3]])
autowidth(ws, [11, 26, 12, 10, 60]); wrap_all(ws, ws.max_row - 3 + 1)
ws2 = wb.create_sheet('主题窗口与节点')
ws2.append(['项目', '内容', '说明']); style_header(ws2, 1, 3)
for a, b, c in [
 ('发布窗口', '2025-12-05 ~ 2025-12-12', '双12大促发布窗口（含首尾），全部双12主题内容须在窗口内发布（SCH-01）'),
 ('预热期', '2025-12-05 ~ 2025-12-11', '种草/攻略/清单类内容主排期'),
 ('品类日', '2025-12-10', '母婴品类主推日，抖音商城主会场资源位当日生效'),
 ('高潮日', '2025-12-12', '双12当日，直播/战报/返场类内容主排期'),
 ('核查基准日', '2025-12-01', '排期锁定前核验日，台账与授权口径均以该日为准'),
]:
    ws2.append([a, b, c])
autowidth(ws2, [12, 26, 80]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_双12档期资源位与主题窗口.xlsx')); print('att05 done')

# ============ deliverable《双12商业内容发布排期执行单.xlsx》 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '发布执行明细'
write_title(ws, '棉朵BloomBaby · 双12商业内容发布排期执行单 · 发布执行明细（核查基准日2025-12-01）', 12)
ws.append([])
hdr = ['任务ID', '平台', '内容形态', '内容标题', 'SKU', '计划发布日期', '处置分类', '命中规则',
       '判定依据', '建议档期/动作', '新档期', '风险标注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for t in TASKS:
    tid, code, form, title, sku, plan_s, slot, audit, mat, kol, disc, bao, note = t
    r = results[tid]
    hit_s = '、'.join(h[0] for h in r['hits']) or '—'
    basis = '；'.join(h[1] for h in r['hits']) or '全部规则通过'
    if r['disp'] == '按期发布':
        act = '按原计划%s %s发布' % (plan_s, slot)
        nd = plan_s
    elif r['disp'] == '延期':
        act = r['note']
        nd = r['new'].isoformat()
    elif r['disp'] == '补件后发布':
        act = r['note']
        nd = '补件到位后按原档期%s' % plan_s
    elif r['disp'] == '转人工':
        act = r['note']
        nd = '—'
    else:
        act = r['note']
        nd = '—'
    ws.append([tid, PLAT[code]['name'], form, title, sku, plan_s, r['disp'], hit_s, basis, act, nd, r.get('risk') or '—'])
autowidth(ws, [8, 15, 13, 42, 10, 13, 10, 12, 52, 52, 16, 24])
wrap_all(ws, ws.max_row - len(TASKS) + 1)

ws2 = wb.create_sheet('规则命中明细')
write_title(ws2, '棉朵BloomBaby · 执行单 · 规则命中与冲突明细（SCH-01~10）', 6)
ws2.append([])
hdr2 = ['规则编号', '规则名称', '命中任务', '命中次数', '判定依据摘要', '处置']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
rule_name = {r[0]: r[1] for r in rules}
rule_disp = {r[0]: r[3] for r in rules}
for rid in ['SCH-%02d' % i for i in range(1, 11)]:
    tasks_hit = [t[0] for t in TASKS if any(h[0] == rid for h in results[t[0]]['hits'])]
    if not tasks_hit:
        ws2.append([rid, rule_name[rid], '—', 0, '本批未命中', rule_disp[rid]])
        continue
    basis = '；'.join('%s：%s' % (t[0], h[1]) for t in TASKS for h in results[t[0]]['hits'] if h[0] == rid)
    ws2.append([rid, rule_name[rid], '、'.join(tasks_hit), len(tasks_hit), basis, rule_disp[rid]])
autowidth(ws2, [9, 14, 16, 8, 90, 12]); wrap_all(ws2, ws2.max_row - 11 + 1)

ws3 = wb.create_sheet('处置统计')
write_title(ws3, '棉朵BloomBaby · 执行单 · 处置统计（分母=20条任务）', 5)
ws3.append([])
ws3.append(['处置分类', '任务数', '占比', '任务ID', '说明']); style_header(ws3, ws3.max_row, 5)
disp_note = {
 '按期发布': '全部规则通过，按计划日期与时段发布',
 '延期': '给出顺延后的具体新档期；T-11顺延至12-19错过双12窗口已标注',
 '补件后发布': '补件到位后按原档期发布（原档期占用均有余量）',
 '转人工': '资源位冲突与报备不符须人工协调，不得自行顺延',
 '取消': '审核驳回/授权过期且解约，内容不得发布',
}
for k in ['按期发布', '延期', '补件后发布', '转人工', '取消']:
    ids = [t[0] for t in TASKS if results[t[0]]['disp'] == k]
    ws3.append([k, len(ids), '%d/20=%.1f%%' % (len(ids), len(ids) / 20 * 100), '、'.join(ids), disp_note[k]])
ws3.append(['合计', 20, '100.0%', '—', '—'])
autowidth(ws3, [12, 8, 12, 40, 56]); wrap_all(ws3, ws3.max_row - 6 + 1)
ws3b = wb.create_sheet('平台×处置交叉')
ws3b.append(['平台', '按期发布', '延期', '补件后发布', '转人工', '取消', '合计']); style_header(ws3b, 1, 7)
for code, p in PLAT.items():
    row = [p['name']]
    for k in ['按期发布', '延期', '补件后发布', '转人工', '取消']:
        row.append(sum(1 for t in TASKS if t[1] == code and results[t[0]]['disp'] == k))
    row.append(sum(1 for t in TASKS if t[1] == code))
    ws3b.append(row)
autowidth(ws3b, [16, 10, 8, 12, 10, 8, 8]); wrap_all(ws3b, 2)

ws4 = wb.create_sheet('口径说明')
write_title(ws4, '棉朵BloomBaby · 执行单 · 口径说明', 2)
ws4.append([])
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('核查基准日', '2025-12-01；发布窗口2025-12-05~12-12（12-12高潮日）；规则依据附件02 SCH-STD-02'),
 ('处置顺序', '取消→转人工→补件后发布→延期→按期发布，命中即定（C-01）；多规则命中列示于命中规则列'),
 ('占用口径', '同批次任务互不占位，占用以附件03台账为准（C-02）；日上限含台账已锁定内容'),
 ('顺延口径', '逐日向后扫描至首个满足日上限与SKU频控的日期；周上限/达人周频顺延至下一ISO自然周同一星期几（C-03/C-04）'),
 ('授权口径', '授权到期日须≥实际发布日（含顺延新档期）；解约→取消、续约中→补件、报备不符→转人工'),
 ('数据来源', '附件01任务单20条 + 附件03台账 + 附件04授权报备 + 附件05资源位窗口；全部判定可复算'),
]:
    ws4.append([a, b])
autowidth(ws4, [12, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(DEL, '双12商业内容发布排期执行单.xlsx')); print('deliverable done')

# ============ stats.json（关键数字自洽证据） ============
stats = dict(
    base_date=BASE_DATE.isoformat(), window=[WIN_START.isoformat(), WIN_END.isoformat()],
    task_n=len(TASKS), platforms=list(PLAT.keys()),
    distribution=DIST,
    rule_hits=OrderedDict((rid, RULE_HITS.get(rid, 0)) for rid in ['SCH-%02d' % i for i in range(1, 11)]),
    postponements=OrderedDict((t[0], results[t[0]]['new'].isoformat())
                              for t in TASKS if results[t[0]]['disp'] == '延期'),
    cancelled=[t[0] for t in TASKS if results[t[0]]['disp'] == '取消'],
    manual=[t[0] for t in TASKS if results[t[0]]['disp'] == '转人工'],
    supplement=[t[0] for t in TASKS if results[t[0]]['disp'] == '补件后发布'],
    ontime=[t[0] for t in TASKS if results[t[0]]['disp'] == '按期发布'],
    risk_flags=OrderedDict((t[0], results[t[0]]['risk']) for t in TASKS if results[t[0]].get('risk')),
    platform_dist=OrderedDict((PLAT[c]['name'], sum(1 for t in TASKS if t[1] == c)) for c in PLAT),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
