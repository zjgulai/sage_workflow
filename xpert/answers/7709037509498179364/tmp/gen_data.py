#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037509498179364 配置商家经营权限：生成 5 份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 跨境母婴平台 · 双12大促（2025-12-05~12-14）临时权限治理。
#   审批基准日=2025-12-04，30条临时权限申请按 TP-01~07 逐条判定
#   （批准18/驳回12），18项授权到期自动回收（窗口2025-12-05~12-14），
#   回收核验日2025-12-15按附件05快照比对排查遗漏（异常3→遗漏3→补回收3）。
# 差异化：与同 s3 参考题（日常权限包配置）及 T2（新店开业权限包）/T6（子账号RBAC）
#   区分——本题为大促临时授权全生命周期治理（申请-审批-授权-回收-核验闭环）。
# 自包含：全部数据本文件内确定性生成；判定由 judge() 按规则实算，不硬编码。
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

# ============ 治理口径常量 ============
BASE_DATE = '2025-12-04'          # 审批基准日（受理截止）
WIN_S, WIN_E = '2025-12-05', '2025-12-14'   # 授权窗口（双12大促10天）
MAX_DAYS = 10
AUDIT_DATE = '2025-12-15'         # 回收核验日

# ============ 权限项定义 T1~T5 ============
ITEMS = {
    'T1': '营销推广-大促活动操作（直播提报/秒杀报名/平台券投放）',
    'T2': '商品改价-大促价操作（单次改价幅度≤20%，超出仍走店长审批）',
    'T3': '数据看板-类目对标（类目大盘与竞品对标数据）',
    'T4': '子账号临时扩容（客服坐席上限临时+2）',
    'T5': '大额退款处理（单笔≤订单30%阈值内审批下放至运营）',
}
# 权限包可申请矩阵（TP-03）；观察包全部不可（TP-01）
MATRIX = {
    '自营包': {'T1', 'T2', 'T3', 'T5'},     # 自营无子账号体系→T4不适用
    '旗舰包': {'T1', 'T2', 'T3', 'T4'},     # 旗舰客服走平台统一客服→T5不适用
    '专营包': {'T1', 'T3', 'T4', 'T5'},     # 专营改价仍走平台审批→T2不适用
    '观察包': set(),
}
PACK_CAP = {'自营包': 3, '旗舰包': 8, '专营包': 5, '观察包': 3}   # 子账号上限

# ============ 商家名册（20家） ============
# (mid, 名称, 类型, 经营等级, 违规扣分, 开店天数, 当前子账号数)
MER_RAW = [
    ('M-1401', '棉朵自营旗舰店', '自营', '金牌', 0, 420, 2),
    ('M-1402', 'BloomBaby自营仓', '自营', '金牌', 0, 400, 2),
    ('M-1403', '乐贝母婴旗舰', '旗舰', '金牌', 2, 380, 5),
    ('M-1404', '云朵宝贝旗舰', '旗舰', '银牌', 4, 340, 6),
    ('M-1405', '星芽旗舰', '旗舰', '银牌', 0, 310, 7),
    ('M-1406', '童梦玩具旗舰', '旗舰', '普通', 7, 290, 4),
    ('M-1407', '安睡寝具专营', '专营', '银牌', 1, 260, 4),
    ('M-1408', '萌萌辅食专营', '专营', '普通', 2, 240, 3),
    ('M-1409', '宝贝出行专营', '专营', '普通', 8, 230, 5),
    ('M-1410', '优孕生活专营', '专营', '银牌', 0, 210, 4),
    ('M-1411', '蜜糖喂养专营', '专营', '普通', 5, 195, 3),
    ('M-1412', '乐游车品专营', '专营', '普通', 2, 185, 5),
    ('M-1413', '小鹿家居专营', '专营', '普通', 0, 175, 4),
    ('M-1414', '彩虹尿裤专营', '专营', '银牌', 1, 165, 5),
    ('M-1415', '果粒洗护专营', '专营', '普通', 4, 155, 2),
    ('M-1416', '全能母婴专营', '专营', '普通', 6, 145, 4),
    ('M-1417', '新芽母婴店', '专营', '新商家', 0, 32, 1),
    ('M-1418', '初语婴童', '专营', '新商家', 0, 47, 2),
    ('M-1419', '糖果集合店', '专营', '新商家', 2, 55, 2),
    ('M-1420', '环球宝贝专营', '专营', '银牌', 0, 95, 4),
]


def base_pack(mtype, days):
    """权限包归位：按类型，开店<60天→观察包（TP-01口径输入）。"""
    if days < 60:
        return '观察包'
    return {'自营': '自营包', '旗舰': '旗舰包', '专营': '专营包'}[mtype]


MERCHANTS = {}
for mid, name, mtype, lvl, viol, days, subs in MER_RAW:
    pack = base_pack(mtype, days)
    MERCHANTS[mid] = dict(mid=mid, name=name, mtype=mtype, lvl=lvl, viol=viol,
                          days=days, subs=subs, pack=pack, cap=PACK_CAP[pack])

# ============ 临时权限申请流水（30条） ============
# (申请编号, 申请时间, mid, 权限项, 申请生效日, 申请到期日, 扩容量, 事由)
REQ_RAW = [
    ('TR-01', '2025-11-28 09:12', 'M-1401', 'T1', '2025-12-05', '2025-12-14', 0, '双12直播排期与平台券投放'),
    ('TR-02', '2025-11-28 10:05', 'M-1407', 'T1', '2025-12-05', '2025-12-14', 0, '大促活动位提报'),
    ('TR-03', '2025-11-28 11:40', 'M-1403', 'T1', '2025-12-05', '2025-12-14', 0, '双12秒杀报名与券投放'),
    ('TR-04', '2025-11-28 14:22', 'M-1402', 'T1', '2025-12-05', '2025-12-14', 0, '自营仓大促活动操作'),
    ('TR-05', '2025-11-29 09:31', 'M-1404', 'T1', '2025-12-05', '2025-12-14', 0, '大促会场提报'),
    ('TR-06', '2025-11-29 10:18', 'M-1404', 'T2', '2025-12-08', '2025-12-12', 0, '双12峰值改价'),
    ('TR-07', '2025-11-29 13:55', 'M-1406', 'T1', '2025-12-05', '2025-12-14', 0, '大促营销提报'),
    ('TR-08', '2025-11-29 15:07', 'M-1403', 'T3', '2025-12-05', '2025-12-14', 0, '类目大盘对标分析'),
    ('TR-09', '2025-11-30 09:44', 'M-1408', 'T1', '2025-12-05', '2025-12-10', 0, '辅食专场活动'),
    ('TR-10', '2025-11-30 11:26', 'M-1405', 'T1', '2025-12-08', '2025-12-12', 0, '双12峰值营销'),
    ('TR-11', '2025-11-30 14:02', 'M-1417', 'T1', '2025-12-05', '2025-12-14', 0, '新店大促试水'),
    ('TR-12', '2025-12-01 09:15', 'M-1409', 'T5', '2025-12-05', '2025-12-14', 0, '大促退款高峰处理'),
    ('TR-13', '2025-12-01 10:33', 'M-1407', 'T1', '2025-12-05', '2025-12-14', 0, '重复提交（系统重发）'),
    ('TR-14', '2025-12-01 11:47', 'M-1403', 'T4', '2025-12-05', '2025-12-14', 2, '客服坐席增援+2'),
    ('TR-15', '2025-12-01 14:29', 'M-1408', 'T2', '2025-12-05', '2025-12-14', 0, '大促自主改价'),
    ('TR-16', '2025-12-01 16:08', 'M-1411', 'T1', '2025-12-05', '2025-12-14', 0, '喂养专场提报'),
    ('TR-17', '2025-12-02 09:22', 'M-1408', 'T5', '2025-12-05', '2025-12-14', 0, '大促售后退款处理'),
    ('TR-18', '2025-12-02 10:51', 'M-1412', 'T4', '2025-12-05', '2025-12-14', 3, '客服外包坐席+3'),
    ('TR-19', '2025-12-02 13:36', 'M-1404', 'T4', '2025-12-08', '2025-12-14', 2, '峰值期坐席增援+2'),
    ('TR-20', '2025-12-02 15:19', 'M-1413', 'T1', '2025-12-05', '2025-12-20', 0, '大促及返场延续营销'),
    ('TR-21', '2025-12-02 16:44', 'M-1413', 'T3', '2025-12-05', '2025-12-14', 0, '家居类目对标分析'),
    ('TR-22', '2025-12-03 09:37', 'M-1411', 'T5', '2025-12-08', '2025-12-14', 0, '峰值退款处理'),
    ('TR-23', '2025-12-03 10:58', 'M-1416', 'T4', '2025-12-05', '2025-12-14', 2, '客服坐席+2'),
    ('TR-24', '2025-12-03 13:21', 'M-1418', 'T3', '2025-12-05', '2025-12-14', 0, '新店类目学习'),
    ('TR-25', '2025-12-03 14:52', 'M-1407', 'T4', '2025-12-08', '2025-12-14', 2, '坐席增援+2'),
    ('TR-26', '2025-12-03 16:10', 'M-1415', 'T3', '2025-12-08', '2025-12-12', 0, '洗护类目对标'),
    ('TR-27', '2025-12-04 09:03', 'M-1405', 'T5', '2025-12-05', '2025-12-14', 0, '大促退款处理'),
    ('TR-28', '2025-12-04 10:27', 'M-1420', 'T1', '2025-12-05', '2025-12-14', 0, '跨境专场提报'),
    ('TR-29', '2025-12-04 11:39', 'M-1420', 'T5', '2025-12-08', '2025-12-14', 0, '跨境退款处理'),
    ('TR-30', '2025-12-04 14:16', 'M-1402', 'T2', '2025-12-08', '2025-12-12', 0, '自营大促价调整'),
]


def judge(req, approved_keys):
    """按 TP-01~07 逐条判定。返回 (判定, 依据规则, 原因)。approved_keys=已批准(商家,权限项)集合。"""
    m = MERCHANTS[req['mid']]
    item, s, e, qty = req['item'], req['start'], req['end'], req['qty']
    # TP-01 观察包不开放临时授权
    if m['pack'] == '观察包':
        return '驳回', 'TP-01', '观察包商家（开店%d天<60天）观察期内不开放临时授权' % m['days']
    # TP-02 风控门槛：扣分≥6全驳；3≤扣分<6不可批T2
    if m['viol'] >= 6:
        return '驳回', 'TP-02', '违规扣分%d≥6，全部临时申请驳回（风控拦截）' % m['viol']
    if m['viol'] >= 3 and item == 'T2':
        return '驳回', 'TP-02', '违规扣分%d∈[3,6)，改价权限不放量（T2专项驳回，其余项不受影响）' % m['viol']
    # TP-03 权限包×权限项矩阵
    if item not in MATRIX[m['pack']]:
        return '驳回', 'TP-03', '%s不可申请%s（矩阵外权限项）' % (m['pack'], item)
    # TP-04 单次扩容≤+2
    if item == 'T4' and qty > 2:
        return '驳回', 'TP-04', '单次扩容申请+%d超过+2上限' % qty
    # TP-05 授权窗口：生效≥12-05、到期≤12-14、时长≤10天；越界驳回不截断
    dur = _days(s, e)
    if s < WIN_S or e > WIN_E or dur > MAX_DAYS:
        return '驳回', 'TP-05', '申请窗口%s~%s越界（生效不得早于%s、到期不得晚于%s、时长≤%d天），不做截断须重新申请' % (s, e, WIN_S, WIN_E, MAX_DAYS)
    # TP-06 一商一项一次：同商同项已有前序批准→后者驳回
    if (req['mid'], item) in approved_keys:
        return '驳回', 'TP-06', '同商家同权限项重复申请，以前序已批准申请为准'
    # TP-07 已持有豁免：金牌T3类目对标属基线权益
    if item == 'T3' and m['lvl'] == '金牌':
        return '驳回', 'TP-07', '数据看板基线已含类目对标（金牌权益），无需临时授权'
    return '批准', '—', '符合TP-01~07全部准入条件'


def _days(s, e):
    from datetime import date
    ds = date.fromisoformat(s); de = date.fromisoformat(e)
    return (de - ds).days + 1


# ============ 逐条判定（顺序处理，前序批准占用 TP-06 名额） ============
REQS, approved_keys = [], set()
for rid, ts, mid, item, s, e, qty, reason in REQ_RAW:
    verdict, rule, why = judge(dict(mid=mid, item=item, start=s, end=e, qty=qty), approved_keys)
    if verdict == '批准':
        approved_keys.add((mid, item))
    REQS.append(dict(rid=rid, ts=ts, mid=mid, item=item, start=s, end=e, qty=qty,
                     reason=reason, verdict=verdict, rule=rule, why=why,
                     dur=_days(s, e)))

APPROVED = [r for r in REQS if r['verdict'] == '批准']
REJECTED = [r for r in REQS if r['verdict'] == '驳回']

# ============ 授权台账 G-01~G-18 ============
GRANTS = []
for i, r in enumerate(APPROVED, 1):
    m = MERCHANTS[r['mid']]
    new_cap = m['cap'] + 2 if r['item'] == 'T4' else m['cap']
    GRANTS.append(dict(gid='G-%02d' % i, rid=r['rid'], mid=r['mid'], name=m['name'],
                       item=r['item'], start=r['start'], end=r['end'], dur=r['dur'],
                       pack=m['pack'], cap_after=new_cap,
                       mode='到期日23:59系统自动回收'))

# ============ 回收执行记录（3项系统异常，其余成功） ============
REVOKE_FAIL = {   # gid -> (异常原因, 快照残留证据)
    'G-08': ('回收作业执行异常：坐席上限回落失败，作业标记待重试', '坐席上限快照=10（旗舰基线8）'),
    'G-10': ('回收作业超时未执行：队列积压跳过', '快照临时权限项仍生效T5'),
    'G-15': ('权限缓存未刷新：回收指令已下发但生效标记残留', '快照临时权限项仍生效T3'),
}
for g in GRANTS:
    if g['gid'] in REVOKE_FAIL:
        g['revoke'] = '异常'
        g['revoke_err'] = REVOKE_FAIL[g['gid']][0]
        g['revoke_evidence'] = REVOKE_FAIL[g['gid']][1]
    else:
        g['revoke'] = '成功'
        g['revoke_err'] = ''
        g['revoke_evidence'] = ''

LEAKS = [g for g in GRANTS if g['revoke'] == '异常']          # 遗漏=异常且快照确认
REVOKE_OK = [g for g in GRANTS if g['revoke'] == '成功']

# ============ 回收核验日权限快照（附件05；3处残留+金牌基线非残留） ============
SNAP = []
for mid, m in MERCHANTS.items():
    temp_items, seat_cap = [], m['cap']
    for g in LEAKS:
        if g['mid'] == mid:
            temp_items.append('%s（%s残留）' % (g['item'], g['gid']))
            if g['item'] == 'T4':
                seat_cap = g['cap_after']
    board = '本店+类目对标' if m['lvl'] == '金牌' else '本店'
    SNAP.append(dict(mid=mid, name=m['name'], pack=m['pack'], lvl=m['lvl'],
                     board=board, temp='；'.join(temp_items) if temp_items else '—',
                     seat_cap=seat_cap))

# ============ 统计量（stats.json 全部实算） ============
N_REQ, N_OK, N_RJ = len(REQS), len(APPROVED), len(REJECTED)
BY_ITEM = {k: sum(1 for r in APPROVED if r['item'] == k) for k in ITEMS}
BY_RULE = {}
for r in REJECTED:
    BY_RULE[r['rule']] = BY_RULE.get(r['rule'], 0) + 1
OK_MIDS = sorted({r['mid'] for r in APPROVED})
N_GRANT = len(GRANTS)
N_OK_REV, N_LEAK = len(REVOKE_OK), len(LEAKS)
PACK_N = {}
for m in MERCHANTS.values():
    PACK_N[m['pack']] = PACK_N.get(m['pack'], 0) + 1

# ============================================================
# 附件01 大促临时权限治理规则（TP-01~08 + 权限项定义 + 矩阵）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '治理规则'
write_title(ws, '棉朵母婴跨境平台BloomBaby · 附件01 双12大促临时权限治理规则（TP-01~08，审批基准日%s）' % BASE_DATE, 4)
ws.append([])
ws.append(['说明：①本规则集为临时权限申请审批与回收治理唯一口径依据；②判定顺序：TP-01资格→TP-02风控→TP-03矩阵→TP-04幅度→TP-05窗口→TP-06重复→TP-07已持有；③TP-08为到期回收与遗漏排查口径。', None, None, None])
ws.append([])
hdr = ['规则编号', '规则名称', '口径', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
RULES = [
    ('TP-01', '申请资格', '仅正式商家（基础权限包≠观察包）可申请临时权限；观察包/开店<60天商家观察期内不开放临时授权，申请即驳回', '观察包归位以开店天数<60天为准'),
    ('TP-02', '风控门槛', '违规扣分≥6→全部临时申请驳回（风控拦截）；3≤扣分<6→可申请但不可批T2商品改价（改价不放量给有违规记录商家），其余权限项正常判定', '扣分以风控系统实时值为准，≥6含边界'),
    ('TP-03', '权限项矩阵', '按权限包×权限项可申请矩阵判定：自营包可申请T1/T2/T3/T5（无子账号体系T4不适用）；旗舰包T1/T2/T3/T4（客服走平台统一客服T5不适用）；专营包T1/T3/T4/T5（改价走平台审批T2不适用）；观察包全部不可', '矩阵外申请一律驳回'),
    ('TP-04', '扩容幅度', 'T4单次临时扩容≤+2坐席；批准后临时坐席上限=基础包上限+2（旗舰8→10、专营5→7、观察3→5）；申请+3及以上→驳回', '扩容仅窗口内有效'),
    ('TP-05', '授权窗口', '生效日不得早于%s、到期日不得晚于%s、单次授权时长≤%d天；越界申请一律驳回，不做自动截断，须重新申请' % (WIN_S, WIN_E, MAX_DAYS), '窗口外授权破坏统一回收口径'),
    ('TP-06', '一商一项一次', '同商家同权限项以先到申请为准；重复提交（含系统重发）后者驳回', '按申请时间顺序处理'),
    ('TP-07', '已持有豁免', '申请项已含在商家基线权益内→驳回「权益已持有」；金牌商家数据看板基线已含类目对标，申请T3→驳回', '金牌为经营等级既有分层'),
    ('TP-08', '到期回收与遗漏排查', '全部批准项于到期日23:59由系统自动回收；回收核验日%s比对回收后权限快照与基线：①仍生效临时项=回收遗漏→当日补回收并登记；②金牌等基线既有权益不得误判为遗漏' % AUDIT_DATE, '回收异常进入人工复核队列'),
]
for r in RULES: ws.append(list(r))
autowidth(ws, [10, 16, 90, 30]); wrap_all(ws, 3)

ws2 = wb.create_sheet('权限项定义')
write_title(ws2, '棉朵BloomBaby · 附件01 临时权限项定义（T1~T5，仅窗口内生效）', 4)
ws2.append([])
hdr = ['权限项', '定义', '窗口内生效范围', '回收方式']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for k in ['T1', 'T2', 'T3', 'T4', 'T5']:
    extra = {
        'T1': '大促活动提报/直播排期/平台券投放的操作权限',
        'T2': '大促价调整操作权限；单次改价幅度>20%仍走店长审批（敏感操作规则不变）',
        'T3': '数据看板由「本店」临时升级为「本店+类目对标」',
        'T4': '子账号坐席上限临时+2（登记扩容后上限值）',
        'T5': '单笔退款≤订单30%阈值内的审批下放至运营角色',
    }[k]
    ws2.append([k, ITEMS[k], extra, '到期日23:59系统自动回收'])
autowidth(ws2, [8, 46, 70, 24]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('权限项矩阵')
write_title(ws3, '棉朵BloomBaby · 附件01 权限包×权限项可申请矩阵（TP-03）', 7)
ws3.append([])
hdr = ['权限包'] + list(ITEMS.keys()) + ['子账号上限', '说明']
ws3.append(hdr); style_header(ws3, ws3.max_row, len(hdr))
NOTE = {'自营包': '自营无子账号体系，T4不适用',
        '旗舰包': '客服走平台统一客服中心，T5退款下放不适用',
        '专营包': '改价仍走平台审批，T2不适用',
        '观察包': '观察期不开放临时授权（TP-01）'}
for p in ['自营包', '旗舰包', '专营包', '观察包']:
    row = [p] + [('可申请' if k in MATRIX[p] else '—') for k in ITEMS] + [PACK_CAP[p], NOTE[p]]
    ws3.append(row)
autowidth(ws3, [10] + [10] * 5 + [12, 50]); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, '附件01_大促临时权限治理规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 商家名册与基线权限快照（20家）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家名册'
write_title(ws, '棉朵BloomBaby · 附件02 商家名册与基线权限快照（20家在管商家，基准日%s）' % BASE_DATE, 8)
ws.append([])
ws.append(['口径说明：①基础权限包按商家类型归位，开店天数<60天→观察包；②违规扣分=风控系统实时值（TP-02门槛输入）；③当前子账号数=已开通坐席（不含店长）；④经营等级金牌的数据看板基线已含类目对标（TP-07输入）。', None, None, None, None, None, None, None])
ws.append([])
hdr = ['商家编码', '商家名称', '商家类型', '经营等级', '违规扣分', '开店天数', '当前子账号数', '基础权限包']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid, m in MERCHANTS.items():
    ws.append([mid, m['name'], m['mtype'], m['lvl'], m['viol'], m['days'], m['subs'], m['pack']])
autowidth(ws, [10, 18, 9, 9, 9, 9, 12, 11]); wrap_all(ws, 3)

ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('名册口径', '20家为截至2025-12-04的在管商家；基础权限包分布：自营2/旗舰4/专营11/观察3'),
    ('观察包归位', '开店天数<60天→观察包：M-1417（32天）/M-1418（47天）/M-1419（55天）；M-1420开店95天为专营包'),
    ('风控输入', '违规扣分≥6：M-1406(7)/M-1409(8)/M-1416(6恰达线)；3≤扣分<6：M-1404(4)/M-1411(5)/M-1415(4)（该档仅T2改价不批，其余项正常判定）'),
    ('金牌名单', 'M-1401/M-1402/M-1403经营等级=金牌，数据看板基线=本店+类目对标'),
    ('子账号上限', '自营3/旗舰8/专营5/观察3；T4临时扩容后上限=基础+2'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_商家名册与基线权限快照.xlsx')); print('att02 done')

# ============================================================
# 附件03 临时权限申请流水（30条）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '申请流水'
write_title(ws, '棉朵BloomBaby · 附件03 临时权限申请流水（30条，受理窗口2025-11-28~12-04）', 8)
ws.append([])
ws.append(['口径说明：①授权窗口限制=生效≥%s、到期≤%s、时长≤%d天；②扩容量仅T4项有效（单次≤+2）；③流水按申请时间排序，审批按同顺序处理（TP-06前序批准占用名额）。' % (WIN_S, WIN_E, MAX_DAYS), None, None, None, None, None, None, None])
ws.append([])
hdr = ['申请编号', '申请时间', '商家编码', '商家名称', '权限项', '申请生效日', '申请到期日', '扩容量', '申请事由']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in REQS:
    ws.append([r['rid'], r['ts'], r['mid'], MERCHANTS[r['mid']]['name'], r['item'],
               r['start'], r['end'], r['qty'] if r['qty'] else '—', r['reason']])
autowidth(ws, [9, 15, 9, 16, 7, 11, 11, 7, 30]); wrap_all(ws, 3)

ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('流水口径', '30条为受理期内全部有效提交；TR-13为商家系统重发的重复申请（TP-06输入）'),
    ('窗口口径', '授权窗口%s~%s共10天；申请到期日晚于%s属越界（TP-05输入，如TR-20申请至12-20）' % (WIN_S, WIN_E, WIN_E)),
    ('扩容口径', 'T4扩容量字段：TR-18申请+3超单次上限（TP-04输入）；其余T4申请均+2'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_临时权限申请流水.xlsx')); print('att03 done')

# ============================================================
# 附件04 临时权限回收执行记录（18项授权作业日志）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '回收作业日志'
write_title(ws, '棉朵BloomBaby · 附件04 临时权限回收执行记录（授权台账G-01~G-18系统回收作业日志）', 8)
ws.append([])
ws.append(['口径说明：①台账=审批批准的18项授权（G-01~G-18对应TR批准项）；②回收方式=到期日23:59系统自动回收；③状态=作业执行结果，异常项进入%s人工复核队列；④本表为回收执行证据，遗漏确认须与附件05快照比对。' % AUDIT_DATE, None, None, None, None, None, None, None])
ws.append([])
hdr = ['授权编号', '申请编号', '商家编码', '权限项', '生效日', '到期日', '时长(天)', '回收方式', '作业批次', '回收状态', '异常原因']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for g in GRANTS:
    batch = 'RVK-' + g['end'].replace('-', '') + '-2359'
    ws.append([g['gid'], g['rid'], g['mid'], g['item'], g['start'], g['end'], g['dur'],
               g['mode'], batch, g['revoke'], g['revoke_err'] or '—'])
autowidth(ws, [9, 9, 9, 7, 11, 11, 9, 24, 17, 9, 46]); wrap_all(ws, 3)

ws2 = wb.create_sheet('作业汇总')
write_title(ws2, '棉朵BloomBaby · 附件04 回收作业汇总（截至%s作业扫描）' % AUDIT_DATE, 4)
ws2.append([])
ws2.append(['汇总项', '数值', '说明', ''])
style_header(ws2, ws2.max_row, 4)
ws2.append(['应回收授权数', N_GRANT, '批准项全部进入自动回收', ''])
ws2.append(['回收成功', N_OK_REV, '到期日23:59自动回收完成', ''])
ws2.append(['回收异常', N_LEAK, '异常项：%s' % '、'.join('%s %s' % (g['gid'], g['mid']) for g in LEAKS), ''])
ws2.append(['人工复核队列', N_LEAK, '%s 08:00前转入复核，待与附件05快照比对确认' % AUDIT_DATE, ''])
autowidth(ws2, [16, 10, 80, 4]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件04_临时权限回收执行记录.xlsx')); print('att04 done')

# ============================================================
# 附件05 回收核验日权限快照（2025-12-15）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '权限快照'
write_title(ws, '棉朵BloomBaby · 附件05 回收核验日权限快照（%s 08:00系统导出，20家）' % AUDIT_DATE, 7)
ws.append([])
ws.append(['口径说明：①快照=回收核验日各商家当前生效权限状态；②「仍生效临时权限项」列应为空（—），非空即疑似回收遗漏；③数据看板等级为基线口径——金牌商家基线=本店+类目对标（TP-07既有权益，非临时授权残留）；④子账号坐席上限对照基础包上限（自营3/旗舰8/专营5/观察3）。', None, None, None, None, None, None, None])
ws.append([])
hdr = ['商家编码', '商家名称', '基础权限包', '经营等级', '数据看板当前等级', '仍生效临时权限项', '子账号坐席上限当前值']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SNAP:
    ws.append([s['mid'], s['name'], s['pack'], s['lvl'], s['board'], s['temp'], s['seat_cap']])
autowidth(ws, [10, 18, 11, 9, 20, 26, 18]); wrap_all(ws, 3)

ws2 = wb.create_sheet('快照口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('快照时间', '%s 08:00系统导出，覆盖20家在管商家' % AUDIT_DATE),
    ('比对基准', '基线=附件02名册权限包；临时项应全部回收（到期日最晚%s）' % WIN_E),
    ('误报排除', '金牌商家数据看板=本店+类目对标为基线权益（非临时授权），比对时不得计为遗漏；本快照中M-1401/M-1402/M-1403属此列'),
    ('坐席比对', '坐席上限当前值应与基础包上限一致；M-1403快照值=10>旗舰基线8，为T4扩容残留证据'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_回收核验日权限快照.xlsx')); print('att05 done')

# ============================================================
# deliverable《双12大促临时权限治理台账.xlsx》（6表）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '治理总览'
write_title(ws, '棉朵BloomBaby · 双12大促临时权限治理台账 · 治理总览（审批基准日%s · 授权窗口%s~%s · 核验日%s）' % (BASE_DATE, WIN_S, WIN_E, AUDIT_DATE), 5)
ws.append([])
for a, b in [
    ('治理对象', '双12大促（%s~%s共10天）商家临时经营权限全生命周期：申请-审批-授权-回收-核验' % (WIN_S, WIN_E)),
    ('申请审批', '30条申请：批准18条（覆盖11家商家）+驳回12条；批准项分布T1×9/T2×1/T3×2/T4×3/T5×3；驳回按规则TP-01×2/TP-02×4/TP-03×2/TP-04×1/TP-05×1/TP-06×1/TP-07×1'),
    ('回收核验', '18项授权到期自动回收：成功15项/异常3项（G-08/G-10/G-15）；核验日快照比对确认遗漏3处并全部补回收'),
    ('误报排除', 'M-1403数据看板=本店+类目对标系金牌基线权益（TR-08已按TP-07驳回），不计遗漏'),
    ('治理结论', '批准率60.0%%（18/30）；自动回收成功率83.3%%（15/18）；%s补回收后商家权限口径已全部回到基线' % AUDIT_DATE),
]:
    ws.append([a, b]); style_header(ws, ws.max_row, 1)
ws.append([])
hdr = ['指标', '数值', '口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
    ('申请总数', N_REQ, '受理窗口2025-11-28~12-04全部提交'),
    ('批准', N_OK, 'TP-01~07逐条判定通过'),
    ('驳回', N_RJ, '规则分布：TP-01×2/TP-02×4/TP-03×2/TP-04×1/TP-05×1/TP-06×1/TP-07×1'),
    ('授权台账项', N_GRANT, 'G-01~G-18，窗口均在%s~%s内' % (WIN_S, WIN_E)),
    ('回收成功/异常', '%d/%d' % (N_OK_REV, N_LEAK), '附件04作业日志'),
    ('遗漏确认/补回收', '%d/%d' % (N_LEAK, N_LEAK), '附件05快照比对确认，%s补回收完成' % AUDIT_DATE),
]:
    ws.append(list(r))
autowidth(ws, [18, 80, 60]); wrap_all(ws, 3)

ws2 = wb.create_sheet('申请审批结果')
write_title(ws2, '棉朵BloomBaby · 申请审批结果（30条逐条判定：批准%d/驳回%d）' % (N_OK, N_RJ), 10)
ws2.append([])
hdr = ['申请编号', '商家编码', '商家名称', '权限包', '违规扣分', '权限项', '申请窗口', '扩容量', '判定', '依据规则', '原因']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
for r in REQS:
    m = MERCHANTS[r['mid']]
    ws2.append([r['rid'], r['mid'], m['name'], m['pack'], m['viol'], r['item'],
                '%s~%s' % (r['start'], r['end']), r['qty'] if r['qty'] else '—',
                r['verdict'], r['rule'], r['why']])
autowidth(ws2, [9, 9, 16, 9, 9, 7, 23, 7, 7, 9, 60]); wrap_all(ws2, 3)

ws3 = wb.create_sheet('授权生效台账')
write_title(ws3, '棉朵BloomBaby · 授权生效台账（G-01~G-%d，回收方式=到期日23:59系统自动回收）' % N_GRANT, 10)
ws3.append([])
hdr = ['授权编号', '申请编号', '商家编码', '商家名称', '权限包', '权限项', '生效日', '到期日', '时长(天)', '扩容后坐席上限']
ws3.append(hdr); style_header(ws3, ws3.max_row, len(hdr))
for g in GRANTS:
    ws3.append([g['gid'], g['rid'], g['mid'], g['name'], g['pack'], g['item'],
                g['start'], g['end'], g['dur'],
                '%d（%s基线%d+2）' % (g['cap_after'], g['pack'], PACK_CAP[g['pack']]) if g['item'] == 'T4' else '—'])
autowidth(ws3, [9, 9, 9, 16, 9, 7, 11, 11, 9, 24]); wrap_all(ws3, 3)

ws4 = wb.create_sheet('回收执行核验')
write_title(ws4, '棉朵BloomBaby · 回收执行核验（应回收%d/成功%d/异常%d）' % (N_GRANT, N_OK_REV, N_LEAK), 7)
ws4.append([])
hdr = ['授权编号', '商家编码', '权限项', '到期日', '回收方式', '回收状态', '异常原因/说明']
ws4.append(hdr); style_header(ws4, ws4.max_row, len(hdr))
for g in GRANTS:
    ws4.append([g['gid'], g['mid'], g['item'], g['end'], g['mode'], g['revoke'],
                g['revoke_err'] or '自动回收完成'])
ws4.append([])
ws4.append(['核验结论', '应回收%d项：成功%d项、异常%d项（%s），异常均进入%s人工复核队列' % (N_GRANT, N_OK_REV, N_LEAK, '、'.join(g['gid'] for g in LEAKS), AUDIT_DATE), '', '', '', '', ''])
autowidth(ws4, [9, 9, 7, 11, 24, 9, 60]); wrap_all(ws4, 3)

ws5 = wb.create_sheet('遗漏风险排查')
write_title(ws5, '棉朵BloomBaby · 回收遗漏风险排查（附件05快照×基线比对，%s）' % AUDIT_DATE, 6)
ws5.append([])
hdr = ['序号', '商家编码', '排查项', '快照证据', '判定', '处置']
ws5.append(hdr); style_header(ws5, ws5.max_row, len(hdr))
for i, g in enumerate(LEAKS, 1):
    item_name = {'T4': 'T4坐席扩容残留', 'T5': 'T5大额退款残留', 'T3': 'T3类目对标残留'}[g['item']]
    ws5.append(['遗漏%d' % i, g['mid'], item_name, '%s；授权%s' % (g['revoke_evidence'], g['gid']),
                '回收遗漏确认', '%s补回收完成，权限回落至基线' % AUDIT_DATE])
ws5.append(['误报排除', 'M-1403', '数据看板=本店+类目对标',
            '快照显示类目对标生效', '金牌基线权益（T3申请TR-08已按TP-07驳回，非授权残留）', '不计遗漏，无需处置'])
ws5.append([])
for a, b in [
    ('排查结论', '快照比对20家：确认回收遗漏3处（G-08 M-1403/G-10 M-1408/G-15 M-1415），与附件04异常日志一一对应；金牌基线权益1处排除误报；%s补回收后快照复核干净' % AUDIT_DATE),
    ('机制建议', '①T4坐席类回收增加回落值二次校验（上限值回读比对）；②快照比对纳入每次大促标准收尾动作；③异常队列与快照比对T+0联动'),
]:
    ws5.append([a, b])
autowidth(ws5, [9, 9, 22, 40, 46, 30]); wrap_all(ws5, 3)

ws6 = wb.create_sheet('口径说明')
ws6.append(['说明项', '内容']); style_header(ws6, 1, 2)
for a, b in [
    ('审批基准', '审批基准日%s；规则依据附件01 TP-01~08；判定顺序TP-01→02→03→04→05→06→07，前序驳回即终止' % BASE_DATE),
    ('窗口口径', '授权窗口%s~%s共10天；批准项窗口全部合法（生效≥12-05、到期≤12-14、时长≤10天）' % (WIN_S, WIN_E)),
    ('台账口径', 'G-01~G-18与批准TR编号一一对应；T4扩容后上限旗舰10/专营7'),
    ('回收口径', '附件04作业日志为执行证据；附件05快照为遗漏确认证据；两者须一致（3异常=3遗漏）'),
    ('基线比对', '金牌数据看板类目对标属基线权益；比对只认「仍生效临时权限项」与坐席上限回落'),
]:
    ws6.append([a, b])
autowidth(ws6, [14, 120]); wrap_all(ws6, 2)
wb.save(os.path.join(DEL, '双12大促临时权限治理台账.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    windows=dict(accept='2025-11-28~12-04受理', base_date=BASE_DATE,
                 grant='%s~%s(10天)' % (WIN_S, WIN_E), audit=AUDIT_DATE),
    merchants=dict(total=len(MERCHANTS), pack_dist=PACK_N,
                   gold=['M-1401', 'M-1402', 'M-1403'],
                   viol_ge6=[m['mid'] for m in MERCHANTS.values() if m['viol'] >= 6],
                   obs=[m['mid'] for m in MERCHANTS.values() if m['pack'] == '观察包']),
    requests=dict(total=N_REQ, approved=N_OK, rejected=N_RJ,
                  approved_by_item=BY_ITEM, rejected_by_rule=BY_RULE,
                  approved_merchants=OK_MIDS, n_approved_merchants=len(OK_MIDS),
                  rejected_ids=[r['rid'] for r in REJECTED]),
    grants=dict(total=N_GRANT, t4_caps={g['gid']: g['cap_after'] for g in GRANTS if g['item'] == 'T4'},
                revoke_ok=N_OK_REV, revoke_fail=N_LEAK,
                fail_ids=[g['gid'] for g in LEAKS]),
    audit=dict(leaks=[dict(gid=g['gid'], mid=g['mid'], item=g['item'], evidence=g['revoke_evidence']) for g in LEAKS],
               n_leak=N_LEAK, n_fix=N_LEAK,
               false_positive='M-1403金牌基线类目对标排除（TR-08已驳回）'),
    ratios=dict(approve_rate=round(N_OK / N_REQ, 4), revoke_rate=round(N_OK_REV / N_GRANT, 4)),
)
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('KEY: req %d ok %d rj %d | by_item %s | by_rule %s | grant %d ok %d leak %d %s' % (
    N_REQ, N_OK, N_RJ, BY_ITEM, BY_RULE, N_GRANT, N_OK_REV, N_LEAK, [g['gid'] for g in LEAKS]))
