#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037455093616427 更新交易风险状态（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 反欺诈风控组 2025-11-16 双11期间风控周复核——
# 客户/商家风险状态机流转（正常→观察→限制→冻结→申诉恢复），触发条件判定+
# 多触发仲裁+时长门槛+申诉结论映射+冻结期订单处置+流转留痕。
# 状态机逻辑在本脚本中真实计算（非硬编码期末状态），stats.json 为自洽证据。
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from datetime import date, timedelta
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

REVIEW = date(2025, 11, 16)          # 本周期复核生效日
D = lambda s: date.fromisoformat(s)

# ============ 1. 账户状态快照（期初，附件01数据源） ============
# (entity_id, 类型, 渠道, 期初状态, 状态起始日, 30日风险评分, 备注)
ENTITIES = [
    # ---- 客户 NORM 16 ----
    ('C-1001', '客户', '自营APP',   'NORM', '2025-06-01', 12, ''),
    ('C-1002', '客户', '天猫',      'NORM', '2025-05-20',  8, ''),
    ('C-1003', '客户', '抖音',      'NORM', '2025-07-11', 15, ''),
    ('C-1004', '客户', '快手',      'NORM', '2025-04-02', 10, ''),
    ('C-1005', '客户', '跨境',      'NORM', '2025-06-18', 22, ''),
    ('C-1006', '客户', '自营APP',   'NORM', '2025-08-30', 18, ''),
    ('C-1008', '客户', '线下门店',  'NORM', '2025-03-15',  9, ''),
    ('C-1009', '客户', '天猫',      'NORM', '2025-09-01', 14, ''),
    ('C-1010', '客户', '抖音',      'NORM', '2025-07-25', 11, ''),
    ('C-1011', '客户', '快手',      'NORM', '2025-05-11', 16, ''),
    ('C-1012', '客户', '自营APP',   'NORM', '2025-08-05', 13, ''),
    ('C-1013', '客户', '天猫',      'NORM', '2025-06-30', 19, ''),
    ('C-1014', '客户', '跨境',      'NORM', '2025-09-10', 21, ''),
    ('C-1016', '客户', '线下门店',  'NORM', '2025-04-18', 10, ''),
    ('C-1017', '客户', '天猫',      'NORM', '2025-07-08', 17, ''),
    ('C-1018', '客户', '抖音',      'NORM', '2025-08-22', 12, ''),
    # ---- 客户 WATCH 6 ----
    ('C-1019', '客户', '自营APP',   'WATCH', '2025-10-05', 31, ''),
    ('C-1020', '客户', '天猫',      'WATCH', '2025-09-20', 28, ''),
    ('C-1021', '客户', '抖音',      'WATCH', '2025-10-28', 35, ''),
    ('C-1022', '客户', '快手',      'WATCH', '2025-08-15', 26, ''),
    ('C-1023', '客户', '自营APP',   'WATCH', '2025-10-02', 33, ''),
    ('C-1024', '客户', '跨境',      'WATCH', '2025-09-05', 29, ''),
    # ---- 客户 LIMITED 6 ----
    ('C-1025', '客户', '天猫',      'LIMITED', '2025-09-10', 44, ''),
    ('C-1026', '客户', '自营APP',   'LIMITED', '2025-08-10', 47, ''),
    ('C-1027', '客户', '抖音',      'LIMITED', '2025-10-20', 41, ''),
    ('C-1028', '客户', '线下门店',  'LIMITED', '2025-09-28', 39, ''),
    ('C-1029', '客户', '天猫',      'LIMITED', '2025-10-05', 43, ''),
    ('C-1030', '客户', '跨境',      'LIMITED', '2025-08-25', 48, ''),
    # ---- 客户 FROZEN 3 ----
    ('C-1007', '客户', '自营APP',   'FROZEN', '2025-09-02', 62, '申诉中'),
    ('C-1015', '客户', '天猫',      'FROZEN', '2025-10-05', 58, '申诉中'),
    ('C-1031', '客户', '抖音',      'FROZEN', '2025-10-28', 66, '申诉中'),
    # ---- 商家 NORM 4 ----
    ('M-2001', '商家', '天猫',      'NORM', '2025-05-01', 10, ''),
    ('M-2002', '商家', '抖音',      'NORM', '2025-06-12', 15, ''),
    ('M-2003', '商家', '快手',      'NORM', '2025-07-20', 18, ''),
    ('M-2004', '商家', '跨境',      'NORM', '2025-04-15', 20, ''),
    # ---- 商家 WATCH 1 ----
    ('M-2005', '商家', '天猫',      'WATCH', '2025-09-25', 33, ''),
    # ---- 商家 LIMITED 1 ----
    ('M-2006', '商家', '抖音',      'LIMITED', '2025-08-30', 46, ''),
    # ---- 商家 FROZEN 1 ----
    ('M-2007', '商家', '快手',      'FROZEN', '2025-10-12', 61, '申诉中'),
]
N_ENT = len(ENTITIES)                                   # 38
assert N_ENT == 38
STATES = ['NORM', 'WATCH', 'LIMITED', 'FROZEN']
CN = {'NORM': '正常', 'WATCH': '观察', 'LIMITED': '限制', 'FROZEN': '冻结'}

# ============ 2. 触发事件明细（附件02数据源，本周期 2025-11-09~11-15） ============
# (event_id, entity_id, 触发代码, 严重级, 条件名, 事件日期, 事件摘要, 证据编号)
EVENTS = [
    ('EVT-001', 'C-1002', 'S1-2', 'S1', '新设备/异地登录', '2025-11-12',
     '新设备+异省IP首次登录并下单', 'EV-20251112-031'),
    ('EVT-002', 'C-1003', 'S1-1', 'S1', '单笔金额偏离', '2025-11-13',
     '单笔$1,280.00 > 3×近30日日常均值$186.67', 'EV-20251113-047'),
    ('EVT-003', 'C-1005', 'S2-1', 'S2', '拒付确认≥1笔', '2025-11-09',
     '拒付1笔$89.00已由发卡行确认', 'EV-20251109-012'),
    ('EVT-004', 'C-1006', 'S1-3', 'S1', '30天拦截累计≥3', '2025-11-11',
     '近30天风控拦截累计5次', 'EV-20251111-026'),
    ('EVT-005', 'C-1009', 'S1-4', 'S1', '名单疑似命中', '2025-11-14',
     '收货手机号近似黑名单（前缀模糊），未复核确认', 'EV-20251114-058'),
    ('EVT-006', 'C-1011', 'S1-5', 'S1', '退款率≥10%且<20%', '2025-11-10',
     '近90天退款率12.4%', 'EV-20251110-019'),
    ('EVT-007', 'C-1013', 'S2-3', 'S2', '羊毛党疑似确认', '2025-11-12',
     '同设备指纹关联4个账号批量注册领券', 'EV-20251112-033'),
    ('EVT-008', 'C-1014', 'S1-1', 'S1', '单笔金额偏离', '2025-11-13',
     '单笔$428.00 > 3×日常均值$132.00', 'EV-20251113-044'),
    ('EVT-009', 'C-1014', 'S3-1', 'S3', '盗刷确认≥1笔', '2025-11-14',
     '盗刷确认2笔合计$356.40（含EVT-008关联订单）', 'EV-20251114-061'),
    ('EVT-010', 'C-1017', 'S1-6', 'S1', '深夜批量≥3笔', '2025-11-13',
     '0-6点批量下单3笔合计$264.00', 'EV-20251113-052'),
    ('EVT-011', 'C-1019', 'S1-5', 'S1', '退款率≥10%且<20%', '2025-11-11',
     '近90天退款率17.8%', 'EV-20251111-029'),
    ('EVT-012', 'C-1021', 'S1-2', 'S1', '新设备/异地登录', '2025-11-12',
     '新设备登录后修改收货地址', 'EV-20251112-036'),
    ('EVT-013', 'C-1021', 'S2-1', 'S2', '拒付确认≥1笔', '2025-11-13',
     '拒付1笔$64.50已确认', 'EV-20251113-049'),
    ('EVT-014', 'C-1023', 'S3-2', 'S3', '账号接管确认', '2025-11-15',
     '异地登录+改密+批量下单，接管特征确认', 'EV-20251115-071'),
    ('EVT-015', 'C-1027', 'S1-3', 'S1', '30天拦截累计≥3', '2025-11-11',
     '近30天风控拦截累计3次', 'EV-20251111-027'),
    ('EVT-016', 'C-1027', 'S2-1', 'S2', '拒付确认≥1笔', '2025-11-14',
     '拒付1笔$42.00已确认', 'EV-20251114-063'),
    ('EVT-017', 'C-1028', 'S3-1', 'S3', '盗刷确认≥1笔', '2025-11-12',
     '盗刷确认1笔$128.00', 'EV-20251112-038'),
    ('EVT-018', 'M-2001', 'M-S2-2', 'S2', '商家恶意刷单疑似', '2025-11-12',
     '同IP批量好评+异常物流单号', 'EV-20251112-035'),
    ('EVT-019', 'M-2002', 'M-S1-1', 'S1', '商家地址集中异常', '2025-11-13',
     '新收货地址集中单一园区，疑似代发', 'EV-20251113-050'),
    ('EVT-020', 'M-2004', 'S4-1', 'S4', '黑名单复核确认', '2025-11-15',
     '售假高危名单复核确认命中（特批）', 'EV-20251115-073'),
    ('EVT-021', 'M-2005', 'M-S1-2', 'S1', '商家价格异常线索', '2025-11-10',
     '标题价格与类目基线偏离>40%', 'EV-20251110-021'),
    ('EVT-022', 'M-2005', 'M-S2-1', 'S2', '商家差评投诉超阈', '2025-11-10',
     '近30天差评率9.2%且投诉6件', 'EV-20251110-022'),
]
N_EVT = len(EVENTS)                                   # 22
assert N_EVT == 22
SEV_RANK = {'S1': 1, 'S2': 2, 'S3': 3, 'S4': 4}
SEV_CN = {'S1': '观察级', 'S2': '限制级', 'S3': '冻结级', 'S4': '特批冻结级'}
EV_BY_ENT = {}
for ev in EVENTS:
    EV_BY_ENT.setdefault(ev[1], []).append(ev)
N_EVT_ENT = len(EV_BY_ENT)                            # 18
assert N_EVT_ENT == 18

# ============ 3. 申诉与复核台账（附件04数据源） ============
# 申诉案件：(case_id, entity_id, 提交日, 结论日, 结论, 冻结前状态(回滚目标), 冻结生效日, 申诉摘要)
APPEALS = [
    ('AP-2025-041', 'C-1007', '2025-10-20', '2025-11-10', '不成立', None,
     '2025-09-02', '盗刷团伙关联证据链完整，申诉证据不足'),
    ('AP-2025-052', 'C-1015', '2025-10-25', '2025-11-12', '成立（误伤）', 'WATCH',
     '2025-10-05', '冻结前为观察状态；10-05因家人共用设备被误判盗刷'),
    ('AP-2025-058', 'C-1031', '2025-11-02', '2025-11-14', '部分成立', 'LIMITED',
     '2025-10-28', '冻结期6笔订单中2笔系正常复购，证据部分采信'),
    ('AP-2025-049', 'M-2007', '2025-10-30', '2025-11-13', '不成立', None,
     '2025-10-12', '售假复核证据充分，申诉不成立'),
]
# 限制期满复核：(review_id, entity_id, 复核日, 结论, 摘要)
REVIEWS = [
    ('RV-2025-018', 'C-1026', '2025-11-10', '通过',
     '限制期98天无新增触发，人工复核通过'),
]
RV_PASS = {r[1] for r in REVIEWS if r[3] == '通过'}
AP_BY_ENT = {a[1]: a for a in APPEALS}

# 冻结窗口被拦截订单：(entity_id, order_id, 下单日, 金额, 支付方式, 拦截动作)
FROZEN_ORDERS = [
    # C-1015 冻结窗口 2025-10-05~11-12（申诉成立→回滚WATCH）
    ('C-1015', 'SO-88120', '2025-10-18', 128.50, '支付宝', '整单拦截'),
    ('C-1015', 'SO-88147', '2025-10-24',  96.20, '微信支付', '整单拦截'),
    ('C-1015', 'SO-88203', '2025-11-02', 210.60, '支付宝', '整单拦截'),
    ('C-1015', 'SO-88251', '2025-11-09',  77.00, '云闪付', '整单拦截'),
    # C-1031 冻结窗口 2025-10-28~11-14（申诉部分成立→降级LIMITED）
    ('C-1031', 'SO-88410', '2025-11-01',  98.50, '支付宝', '整单拦截'),
    ('C-1031', 'SO-88422', '2025-11-03', 156.00, '微信支付', '整单拦截'),
    ('C-1031', 'SO-88435', '2025-11-06', 220.80, '支付宝', '整单拦截'),
    ('C-1031', 'SO-88448', '2025-11-08', 480.00, '云闪付', '整单拦截'),
    ('C-1031', 'SO-88459', '2025-11-10', 520.30, '支付宝', '整单拦截'),
    ('C-1031', 'SO-88466', '2025-11-12', 620.40, '微信支付', '整单拦截'),
    # C-1007 冻结窗口 2025-09-02~11-10（申诉不成立→维持FROZEN）
    ('C-1007', 'SO-87501', '2025-09-15',  45.00, '支付宝', '整单拦截'),
    ('C-1007', 'SO-87544', '2025-09-28',  68.50, '微信支付', '整单拦截'),
    ('C-1007', 'SO-87590', '2025-10-08',  32.00, '云闪付', '整单拦截'),
    ('C-1007', 'SO-87612', '2025-10-15', 120.00, '支付宝', '整单拦截'),
    ('C-1007', 'SO-87635', '2025-10-22',  89.90, '微信支付', '整单拦截'),
    ('C-1007', 'SO-87658', '2025-10-29',  55.00, '支付宝', '整单拦截'),
    ('C-1007', 'SO-87680', '2025-11-03', 210.00, '云闪付', '整单拦截'),
    ('C-1007', 'SO-87702', '2025-11-08', 505.00, '支付宝', '整单拦截'),
    # M-2007 冻结窗口 2025-10-12~11-13（申诉不成立→维持FROZEN）
    ('M-2007', 'MO-55201', '2025-10-15', 320.00, '平台担保', '订单冻结'),
    ('M-2007', 'MO-55214', '2025-10-18', 180.50, '平台担保', '订单冻结'),
    ('M-2007', 'MO-55230', '2025-10-21',  95.00, '平台担保', '订单冻结'),
    ('M-2007', 'MO-55247', '2025-10-24', 240.00, '平台担保', '订单冻结'),
    ('M-2007', 'MO-55263', '2025-10-27', 150.00, '平台担保', '订单冻结'),
    ('M-2007', 'MO-55280', '2025-10-30',  88.90, '平台担保', '订单冻结'),
    ('M-2007', 'MO-55297', '2025-11-03', 132.00, '平台担保', '订单冻结'),
    ('M-2007', 'MO-55310', '2025-11-06', 210.00, '平台担保', '订单冻结'),
    ('M-2007', 'MO-55324', '2025-11-11', 144.00, '平台担保', '订单冻结'),
]
LIMIT_CAP = 500.0        # LIMITED 单笔限额（附件05口径）

# ============ 4. 状态机计算（TRANS-01~10，真实判定非硬编码） ============
# 规则摘要（附件03全文）：
# TRANS-01 合法流转边：NORM→{WATCH,LIMITED,FROZEN*}；WATCH→{NORM,LIMITED,FROZEN}；
#   LIMITED→{NORM,FROZEN}；FROZEN→仅申诉恢复。*NORM/WATCH→FROZEN 仅 S3/S4 触发。
# TRANS-02 触发严重级：S1观察/S2限制/S3冻结/S4特批冻结（条件表见附件03）。
# TRANS-03 多触发取最高级，同级并列全部留痕。
# TRANS-04 WATCH→NORM 需观察≥30天且本周期无S1+触发（自动）；LIMITED→NORM 需≥90天
#   +人工复核通过+无S1+触发；时长自进入该状态次日计。
# TRANS-05 WATCH内新增S1→观察期自触发确认次日重计30天；LIMITED内新增S2→限制期
#   自触发确认次日重计90天；LIMITED内S1→维持不重置。
# TRANS-06 FROZEN不因新触发改变，仅经申诉：成立→回滚冻结前状态/部分成立→LIMITED/
#   不成立→维持FROZEN；回滚生效=结论次日00:00。
# TRANS-07 S4 特批直达 FROZEN（任意状态），留痕注明特批事由。
# TRANS-08 冻结期订单按回滚后状态处置（NORM/WATCH全恢复；LIMITED≤$500恢复、>$500转复核）。
# TRANS-09 渠道处置映射见附件05。TRANS-10 统计口径见附件05。

def entity_events(eid):
    return EV_BY_ENT.get(eid, [])

def max_sev(evs):
    if not evs:
        return None, []
    m = max(SEV_RANK[e[3]] for e in evs)
    return [k for k, v in SEV_RANK.items() if v == m][0], [e for e in evs if SEV_RANK[e[3]] == m]

def days_in_state(since):
    return (REVIEW - since).days

TRANS = {}   # eid -> dict(result)
for eid, etype, ch, st0, since_s, score, note in ENTITIES:
    since = D(since_s)
    evs = entity_events(eid)
    sev, drivers = max_sev(evs)
    has_s1p = sev is not None
    rec = dict(eid=eid, etype=etype, ch=ch, st0=st0, st1=st0, since=since_s,
               sev=sev, drivers=[d[0] for d in drivers], evs=[e[0] for e in evs],
               ttype='维持', eff='', reset='', basis='', appeal='')

    if st0 == 'FROZEN':
        app = AP_BY_ENT.get(eid)
        assert app, f'{eid} FROZEN 缺申诉记录'
        concl = app[4]
        rec['appeal'] = app[0]
        if concl == '成立（误伤）':
            target = app[5]                      # 回滚冻结前状态
            rec['st1'] = target
            rec['ttype'] = '申诉回滚-误伤成立'
            rec['eff'] = (D(app[3]) + timedelta(days=1)).isoformat()   # 结论次日生效
            rec['basis'] = f"{app[0]}申诉成立，回滚至冻结前状态{CN[target]}"
        elif concl == '部分成立':
            rec['st1'] = 'LIMITED'
            rec['ttype'] = '申诉降级-部分成立'
            rec['eff'] = (D(app[3]) + timedelta(days=1)).isoformat()
            rec['basis'] = f"{app[0]}部分成立，降级至限制，限制期自生效日重计90天"
        else:
            rec['st1'] = 'FROZEN'
            rec['ttype'] = '维持'
            rec['eff'] = '-'
            rec['basis'] = f"{app[0]}申诉不成立，维持冻结"
    else:
        if sev in ('S3', 'S4'):
            rec['st1'] = 'FROZEN'
            rec['ttype'] = '升级-冻结'
            drv = max(drivers, key=lambda e: D(e[5]))
            rec['eff'] = drv[5]
            rec['basis'] = (f"{sev}触发（{drv[2]} {drv[4]}），{'特批直达' if sev=='S4' else '确认欺诈直达'}冻结"
                            if st0 != 'FROZEN' else '')
            if sev == 'S4':
                rec['basis'] += '（TRANS-07特批）'
        elif sev == 'S2':
            if st0 in ('NORM', 'WATCH'):
                rec['st1'] = 'LIMITED'
                rec['ttype'] = '升级-限制'
                drv = max(drivers, key=lambda e: D(e[5]))
                rec['eff'] = drv[5]
                rec['basis'] = f"S2触发（{drv[2]} {drv[4]}），流转至限制"
            else:  # LIMITED 内 S2 → 维持+限制期重计
                rec['st1'] = 'LIMITED'
                rec['ttype'] = '维持-限制期重计'
                last = max(D(e[5]) for e in evs)
                rec['reset'] = (last + timedelta(days=1)).isoformat()
                rec['basis'] = 'LIMITED内新增S2触发，限制期自触发确认次日重计90天（TRANS-05）'
        elif sev == 'S1':
            if st0 == 'NORM':
                rec['st1'] = 'WATCH'
                rec['ttype'] = '升级-观察'
                drv = max(drivers, key=lambda e: D(e[5]))
                rec['eff'] = drv[5]
                rec['basis'] = f"S1触发（{drv[2]} {drv[4]}），流转至观察"
            elif st0 == 'WATCH':
                rec['st1'] = 'WATCH'
                rec['ttype'] = '维持-观察期重计'
                last = max(D(e[5]) for e in evs)
                rec['reset'] = (last + timedelta(days=1)).isoformat()
                rec['basis'] = 'WATCH内新增S1触发，观察期自触发确认次日重计30天（TRANS-05）'
            else:  # LIMITED 内 S1 → 维持不重置
                rec['st1'] = 'LIMITED'
                rec['ttype'] = '维持'
                rec['basis'] = 'LIMITED内新增S1触发，维持限制且限制期不重置（TRANS-05）'
        else:
            # 无 S1+ 触发：检查恢复条件（TRANS-04）
            age = days_in_state(since)
            if st0 == 'WATCH' and age >= 30:
                rec['st1'] = 'NORM'
                rec['ttype'] = '降级-观察期满恢复'
                rec['eff'] = REVIEW.isoformat()
                rec['basis'] = f'观察{age}天≥30天且本周期无S1+触发，自动恢复正常（TRANS-04）'
            elif st0 == 'LIMITED' and age >= 90 and eid in RV_PASS:
                rec['st1'] = 'NORM'
                rec['ttype'] = '降级-限制期满复核通过'
                rec['eff'] = REVIEW.isoformat()
                rec['basis'] = f'限制{age}天≥90天+人工复核通过+无S1+触发，恢复正常（TRANS-04）'
            else:
                rec['st1'] = st0
                rec['ttype'] = '维持'
                rec['eff'] = '-'
                if st0 == 'WATCH':
                    rec['basis'] = f'观察{age}天<30天或不满足恢复条件，维持观察'
                elif st0 == 'LIMITED':
                    why = []
                    if age < 90:
                        why.append(f'限制{age}天<90天')
                    if eid not in RV_PASS:
                        why.append('无复核通过记录')
                    rec['basis'] = '、'.join(why) + '，维持限制' if why else '维持限制'
                else:
                    rec['basis'] = '本周期无触发事件，维持正常'
    TRANS[eid] = rec

# ============ 5. 汇总计算 ============
def dist(rows, key):
    return {s: sum(1 for r in rows if r[key] == s) for s in STATES}

dist0_all = dist(TRANS.values(), 'st0')
dist1_all = dist(TRANS.values(), 'st1')
dist0_c = dist([r for r in TRANS.values() if r['etype'] == '客户'], 'st0')
dist1_c = dist([r for r in TRANS.values() if r['etype'] == '客户'], 'st1')
dist0_m = dist([r for r in TRANS.values() if r['etype'] == '商家'], 'st0')
dist1_m = dist([r for r in TRANS.values() if r['etype'] == '商家'], 'st1')

TTYPE_CNT = {}
for r in TRANS.values():
    TTYPE_CNT[r['ttype']] = TTYPE_CNT.get(r['ttype'], 0) + 1
CHANGED = sum(1 for r in TRANS.values() if r['st0'] != r['st1'])
KEPT = N_ENT - CHANGED
UPGRADE = sum(v for k, v in TTYPE_CNT.items() if k.startswith('升级'))
DOWNGRADE = TTYPE_CNT.get('降级-观察期满恢复', 0) + TTYPE_CNT.get('降级-限制期满复核通过', 0)
APPEAL_CHG = TTYPE_CNT.get('申诉回滚-误伤成立', 0) + TTYPE_CNT.get('申诉降级-部分成立', 0)
RESET_CNT = TTYPE_CNT.get('维持-观察期重计', 0) + TTYPE_CNT.get('维持-限制期重计', 0)
assert CHANGED + KEPT == N_ENT
assert UPGRADE + DOWNGRADE + APPEAL_CHG == CHANGED, (UPGRADE, DOWNGRADE, APPEAL_CHG, CHANGED)

# 申诉统计
AP_CNT = {'成立（误伤）': 0, '部分成立': 0, '不成立': 0}
for a in APPEALS:
    AP_CNT[a[4]] += 1
assert sum(AP_CNT.values()) == len(APPEALS) == 4
N_FROZEN0 = dist0_all['FROZEN']                       # 4
FROZEN_RATE0 = N_FROZEN0 / N_ENT

# 冻结期订单处置（TRANS-08）
ORD_DISP = {'恢复履约': [], '转复核队列': [], '维持冻结': []}
for eid, oid, od, amt, pay, act in FROZEN_ORDERS:
    st1 = TRANS[eid]['st1']
    if st1 in ('NORM', 'WATCH'):
        ORD_DISP['恢复履约'].append((eid, oid, od, amt, pay))
    elif st1 == 'LIMITED':
        if amt <= LIMIT_CAP:
            ORD_DISP['恢复履约'].append((eid, oid, od, amt, pay))
        else:
            ORD_DISP['转复核队列'].append((eid, oid, od, amt, pay))
    else:
        ORD_DISP['维持冻结'].append((eid, oid, od, amt, pay))
ORD_SUM = {k: (len(v), round(sum(x[3] for x in v), 2)) for k, v in ORD_DISP.items()}
ORD_BY_ENT = {}
for eid, oid, od, amt, pay, act in FROZEN_ORDERS:
    o = ORD_BY_ENT.setdefault(eid, [0, 0.0])
    o[0] += 1
    o[1] += amt
ORD_BY_ENT = {k: (v[0], round(v[1], 2)) for k, v in ORD_BY_ENT.items()}
N_ORD = len(FROZEN_ORDERS)
AMT_ORD = round(sum(x[3] for x in FROZEN_ORDERS), 2)
assert sum(v[0] for v in ORD_SUM.values()) == N_ORD == 27
assert abs(sum(v[1] for v in ORD_SUM.values()) - AMT_ORD) < 0.005
assert abs(sum(v[1] for v in ORD_BY_ENT.values()) - AMT_ORD) < 0.005

# 本周期新冻结（非申诉路径进入FROZEN的流转）
NEW_FROZEN = [r for r in TRANS.values() if r['st1'] == 'FROZEN' and r['st0'] != 'FROZEN']
assert len(NEW_FROZEN) == 4
NEW_FROZEN_AMT = {'C-1014': 356.40, 'C-1023': 210.75, 'C-1028': 128.00, 'M-2004': 3280.00}

# 触发级统计（按账户最高级）
SEV_CNT = {}
for r in TRANS.values():
    if r['sev']:
        SEV_CNT[r['sev']] = SEV_CNT.get(r['sev'], 0) + 1
assert sum(SEV_CNT.values()) == N_EVT_ENT == 18

def pc(a, b):
    return f'{a}/{b}={a/b*100:.1f}%' if b else '—'

print('== 状态机结果 ==')
print('期初分布', dist0_all, '| 期末分布', dist1_all)
print('流转类型', TTYPE_CNT)
print('流转', CHANGED, '维持', KEPT, '| 升级', UPGRADE, '降级', DOWNGRADE, '申诉流转', APPEAL_CHG, '重计', RESET_CNT)
print('申诉', AP_CNT, '| 复核通过', RV_PASS)
print('冻结期订单', ORD_SUM, '合计', N_ORD, '笔 $%.2f' % AMT_ORD)
print('新冻结', [r['eid'] for r in NEW_FROZEN])

# ============ 6. 附件01 风险账户状态快照 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '账户状态快照'
write_title(ws, '棉朵BloomBaby · 附件01 风险账户状态快照（期初=2025-11-16复核前在管账户）', 7)
ws.append([])
hdr = ['账户ID', '类型', '主渠道', '期初状态', '状态起始日', '30日风险评分', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for eid, etype, ch, st0, since_s, score, note in ENTITIES:
    ws.append([eid, etype, ch, f'{CN[st0]}({st0})', since_s, score, note])
autowidth(ws, [10, 8, 12, 14, 12, 14, 10]); wrap_all(ws, ws.max_row - N_ENT + 1)

ws2 = wb.create_sheet('期初状态分布')
write_title(ws2, '棉朵BloomBaby · 附件01 · 期初状态分布汇总（分母=在管账户38）', 6)
ws2.append([])
hdr2 = ['类型', '正常NORM', '观察WATCH', '限制LIMITED', '冻结FROZEN', '合计']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for label, d0 in [('客户', dist0_c), ('商家', dist0_m), ('合计', dist0_all)]:
    ws2.append([label, d0['NORM'], d0['WATCH'], d0['LIMITED'], d0['FROZEN'], sum(d0.values())])
autowidth(ws2, [10, 10, 10, 12, 10, 10]); wrap_all(ws2, ws2.max_row - 4 + 1)
ws2.append([])
ws2.append(['口径', '期初状态=2025-11-16复核执行前各账户当前风险状态；状态起始日=进入当前状态日期，时长门槛自该日起算（TRANS-04）'])
style_header(ws2, ws2.max_row, 2); wrap_all(ws2, ws2.max_row)
wb.save(os.path.join(ATT, '附件01_风险账户状态快照.xlsx')); print('att01 done')

# ============ 7. 附件02 触发事件明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '触发事件明细'
write_title(ws, '棉朵BloomBaby · 附件02 触发事件明细（本周期2025-11-09~11-15，风控周复核取数窗口）', 8)
ws.append([])
hdr = ['事件ID', '账户ID', '触发代码', '严重级', '触发条件', '事件日期', '事件摘要', '证据编号']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for ev in EVENTS:
    ws.append([ev[0], ev[1], ev[2], f'{SEV_CN[ev[3]]}({ev[3]})', ev[4], ev[5], ev[6], ev[7]])
autowidth(ws, [10, 10, 10, 14, 20, 12, 52, 20]); wrap_all(ws, ws.max_row - N_EVT + 1)

ws2 = wb.create_sheet('事件类型字典')
write_title(ws2, '棉朵BloomBaby · 附件02 · 触发代码与严重级对照（判定条件详见附件03触发判定表）', 4)
ws2.append([])
hdr2 = ['触发代码', '适用对象', '严重级', '判定条件摘要']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in [
    ['S1-1', '客户', 'S1', '单笔金额>近30日日常均值×3'],
    ['S1-2', '客户', 'S1', '新设备或异地IP登录'],
    ['S1-3', '客户', 'S1', '30天内风控拦截累计≥3次'],
    ['S1-4', '客户', 'S1', '名单疑似命中（未复核确认）'],
    ['S1-5', '客户', 'S1', '退款率≥10%且<20%'],
    ['S1-6', '客户', 'S1', '0-6点批量下单≥3笔'],
    ['S2-1', '客户', 'S2', '拒付确认≥1笔'],
    ['S2-3', '客户', 'S2', '羊毛党疑似确认（同设备/收货关联≥3账号）'],
    ['S3-1', '客户', 'S3', '盗刷确认≥1笔'],
    ['S3-2', '客户', 'S3', '账号接管确认'],
    ['S4-1', '通用', 'S4', '黑名单复核确认命中（特批）'],
    ['M-S1-1', '商家', 'S1', '新收货地址集中异常（疑似代发）'],
    ['M-S1-2', '商家', 'S1', '价格/标题与类目基线偏离>40%'],
    ['M-S2-1', '商家', 'S2', '差评率≥8%且投诉≥5件'],
    ['M-S2-2', '商家', 'S2', '恶意刷单疑似确认（同IP批量好评/异常物流）'],
]:
    ws2.append(r)
autowidth(ws2, [10, 8, 8, 64]); wrap_all(ws2, ws2.max_row - 15 + 1)
wb.save(os.path.join(ATT, '附件02_触发事件明细.xlsx')); print('att02 done')

# ============ 8. 附件03 状态机规则与流转条件 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '状态定义与流转边'
write_title(ws, '棉朵BloomBaby · 附件03 状态机规则 TRANS-01~10（2025-11-16复核周期版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '处置/输出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['TRANS-01', '状态定义与合法流转边',
  '状态：NORM正常/WATCH观察/LIMITED限制/FROZEN冻结。合法流转边：NORM→{WATCH,LIMITED,FROZEN}；WATCH→{NORM,LIMITED,FROZEN}；LIMITED→{NORM,FROZEN}；FROZEN→仅申诉恢复（TRANS-06）。NORM/WATCH→FROZEN仅允许S3/S4触发；LIMITED→WATCH、跨级跳转（除S3/S4→FROZEN）一律非法',
  '流转判定先校验合法边，再按触发级定目标态'],
 ['TRANS-02', '触发严重级判定',
  'S1观察级：S1-1单笔>3×日常均值/S1-2新设备异地/S1-3拦截累计≥3/S1-4名单疑似/S1-5退款率≥10%且<20%/S1-6深夜批量≥3笔；S2限制级：S2-1拒付≥1笔/S2-3羊毛党疑似；S3冻结级：S3-1盗刷确认/S3-2账号接管；S4特批：S4-1黑名单复核确认/S4-2司法协查。商家触发码M-S1-*/M-S2-*同级映射（差评投诉/刷单疑似/售假确认）',
  '同一账户按最高触发级处置'],
 ['TRANS-03', '多触发仲裁',
  '同一账户本周期多条触发→取最高严重级决定目标状态；同级多事件全部列入留痕依据；触发级不叠加换算状态',
  '留痕依据列全部事件ID'],
 ['TRANS-04', '恢复时长门槛',
  'WATCH→NORM：观察期≥30天（自进入WATCH次日计）且本周期无S1+触发，复核日自动恢复；LIMITED→NORM：限制期≥90天+人工复核通过记录（附件04）+本周期无S1+触发；时长不足或有新触发均不恢复',
  '恢复生效=复核日2025-11-16'],
 ['TRANS-05', '观察/限制期重计',
  'WATCH内新增S1触发→维持WATCH且观察期自触发确认次日重计30天；LIMITED内新增S2触发→维持LIMITED且限制期自触发确认次日重计90天；LIMITED内新增S1→维持LIMITED且限制期不重置',
  '重计须留痕（起算日=触发确认次日）'],
 ['TRANS-06', '冻结与申诉恢复',
  'FROZEN不因新触发改变状态；仅经申诉结论流转：成立（误伤）→回滚至冻结前状态（以流转留痕/申诉台账登记的冻结前状态为准）；部分成立→降级LIMITED且限制期自生效日重计90天；不成立→维持FROZEN。回滚/降级生效=申诉结论次日00:00',
  '申诉案件见附件04'],
 ['TRANS-07', '特批直达冻结',
  'S4触发（黑名单复核确认/司法协查）→任意状态直达FROZEN，跳过中间级；留痕必须注明特批事由与证据编号',
  '特批流转单独标注'],
 ['TRANS-08', '冻结期订单处置',
  '冻结窗口内被拦截订单按回滚后状态处置：NORM/WATCH→全部恢复履约（解冻重发）；LIMITED→单笔≤$500恢复履约、>$500转限制期复核队列人工确认（不自动放行）；维持FROZEN→订单维持冻结。统计窗口=冻结生效日至申诉结论生效日',
  '冻结期订单明细见附件04'],
 ['TRANS-09', '渠道处置映射',
  'NORM全通道正常；WATCH正常交易+风控提示标记不拦截；LIMITED先享后付关闭+单笔≤$500+地址变更人工确认（商家另加新品上架审核）；FROZEN全部通道冻结+在途订单拦截+余额/优惠券冻结（商家加货款结算冻结+在售链接下架）。客户与商家处置差异见附件05',
  '处置明细见附件05'],
 ['TRANS-10', '统计口径',
  '流转笔数=账户×本周期唯一终态流转（申诉回滚/降级计入流转）；占比分母=期初在管账户38；误伤率=申诉成立数÷期初冻结账户数；冻结期订单统计=冻结窗口内被拦截订单（客户整单拦截/商家订单冻结）',
  '分布与占比须注明分母'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 18, 100, 40]); wrap_all(ws, ws.max_row - len(rules) + 1)

ws2 = wb.create_sheet('状态定义')
write_title(ws2, '棉朵BloomBaby · 附件03 · 四状态定义与处置摘要', 4)
ws2.append([])
hdr2 = ['状态', '中文名', '定义', '对客户处置', '对商家处置']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in [
    ['NORM', '正常', '无未解除风控限制，可正常交易', '全通道正常', '全通道正常'],
    ['WATCH', '观察', '存在S1级触发或观察期内，持续监控', '正常交易+风控提示标记', '正常交易+风控提示标记'],
    ['LIMITED', '限制', '存在S2级触发或限制期内，交易受限', '先享后付关闭+单笔≤$500+地址变更人工确认', '先享后付关闭+单笔≤$500+新品上架人工审核'],
    ['FROZEN', '冻结', '确认欺诈/特批/申诉未通过，全渠道冻结', '全部通道冻结+在途订单拦截+余额优惠券冻结', '全部通道冻结+货款结算冻结+在售链接强制下架'],
]:
    ws2.append(r)
autowidth(ws2, [8, 8, 44, 52, 52]); wrap_all(ws2, ws2.max_row - 5 + 1)

ws3 = wb.create_sheet('申诉结论映射')
write_title(ws3, '棉朵BloomBaby · 附件03 · 申诉结论→状态映射（TRANS-06）', 4)
ws3.append([])
hdr3 = ['申诉结论', '目标状态', '生效时间', '附加处置']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for r in [
    ['成立（误伤）', '回滚至冻结前状态（查留痕/申诉台账）', '结论次日00:00',
     '冻结期订单按回滚后状态处置（TRANS-08）；回滚后若为WATCH则观察期自生效日重计30天'],
    ['部分成立', 'LIMITED', '结论次日00:00',
     '限制期自生效日重计90天；冻结期订单按LIMITED规则逐笔校验处置'],
    ['不成立', '维持FROZEN', '—', '冻结期订单维持冻结，不解冻'],
]:
    ws3.append(r)
autowidth(ws3, [14, 44, 16, 72]); wrap_all(ws3, ws3.max_row - 4 + 1)
wb.save(os.path.join(ATT, '附件03_状态机规则与流转条件.xlsx')); print('att03 done')

# ============ 9. 附件04 申诉与复核台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '申诉案件'
write_title(ws, '棉朵BloomBaby · 附件04 申诉案件台账（本周期结论4件）', 8)
ws.append([])
hdr = ['案件ID', '账户ID', '申诉提交日', '结论日', '结论', '冻结前状态(回滚目标)',
       '冻结生效日', '申诉摘要']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for a in APPEALS:
    ws.append([a[0], a[1], a[2], a[3], a[4], a[5] or '—', a[6], a[7]])
autowidth(ws, [14, 10, 12, 12, 12, 20, 12, 60]); wrap_all(ws, ws.max_row - len(APPEALS) + 1)

ws2 = wb.create_sheet('复核记录')
write_title(ws2, '棉朵BloomBaby · 附件04 · 人工复核记录（LIMITED→NORM 恢复前置条件）', 5)
ws2.append([])
hdr2 = ['复核ID', '账户ID', '复核类型', '复核日', '结论/摘要']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in REVIEWS:
    ws2.append([r[0], r[1], '限制期满复核', r[2], f'{r[3]}：{r[4]}'])
autowidth(ws2, [14, 10, 16, 12, 70]); wrap_all(ws2, ws2.max_row - len(REVIEWS) + 1)
ws2.append([])
ws2.append(['说明', 'LIMITED→NORM 须同时满足：限制期≥90天（附件01状态起始日）+本表复核通过+本周期无S1+触发（TRANS-04）；WATCH→NORM 无需人工复核，仅时长+无触发双条件'])
style_header(ws2, ws2.max_row, 2); wrap_all(ws2, ws2.max_row)

ws3 = wb.create_sheet('冻结期订单明细')
write_title(ws3, '棉朵BloomBaby · 附件04 · 冻结窗口被拦截订单明细（处置按TRANS-08）', 7)
ws3.append([])
hdr3 = ['账户ID', '订单ID', '下单日', '金额($)', '支付方式', '冻结窗口拦截动作', '回滚后状态']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
for eid, oid, od, amt, pay, act in FROZEN_ORDERS:
    ws3.append([eid, oid, od, amt, pay, act, f'{CN[TRANS[eid]["st1"]]}({TRANS[eid]["st1"]})'])
autowidth(ws3, [10, 12, 12, 10, 12, 16, 18]); wrap_all(ws3, ws3.max_row - len(FROZEN_ORDERS) + 1)
ws3.append([])
ws3.append(['合计', '', '', AMT_ORD, '', f'{N_ORD}笔', ''])
style_header(ws3, ws3.max_row, 7)

ws4 = wb.create_sheet('处置计算口径')
write_title(ws4, '棉朵BloomBaby · 附件04 · 冻结期订单处置口径（TRANS-08）', 2)
ws4.append([])
ws4.append(['口径项', '内容']); style_header(ws4, 1, 2)
for a, b in [
    ('统计窗口', '冻结生效日（附件01状态起始日/流转留痕）至申诉结论生效日（结论次日）内被系统拦截的订单'),
    ('回滚NORM/WATCH', '全部恢复履约（解冻重发），不重走支付风控'),
    ('回滚LIMITED', f'单笔≤${LIMIT_CAP:.0f}恢复履约；>${LIMIT_CAP:.0f}转限制期复核队列人工确认，不自动放行'),
    ('维持FROZEN', '订单维持冻结，待申诉终局或司法流程'),
    ('本期订单量', f'{N_ORD}笔合计${AMT_ORD:,.2f}：恢复履约{ORD_SUM["恢复履约"][0]}笔${ORD_SUM["恢复履约"][1]:,.2f}、转复核{ORD_SUM["转复核队列"][0]}笔${ORD_SUM["转复核队列"][1]:,.2f}、维持冻结{ORD_SUM["维持冻结"][0]}笔${ORD_SUM["维持冻结"][1]:,.2f}'),
]:
    ws4.append([a, b])
autowidth(ws4, [18, 130]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件04_申诉与复核台账.xlsx')); print('att04 done')

# ============ 10. 附件05 渠道处置映射与统计口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户处置映射'
write_title(ws, '棉朵BloomBaby · 附件05 渠道处置映射 · 客户账户（状态→处置动作）', 5)
ws.append([])
hdr = ['期末状态', '通道交易', '支付方式', '订单与账户', '营销触达']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
    ['NORM 正常', '全通道正常', '全部支付方式', '正常履约', '正常触达'],
    ['WATCH 观察', '正常交易+风控提示标记（不拦截）', '全部支付方式', '正常履约，异常订单进入抽检', '正常触达'],
    ['LIMITED 限制', '正常交易但受限', '先享后付/花呗类关闭；单笔≤$500；收货地址变更人工确认', '超限额订单转人工确认', '优惠券使用受限'],
    ['FROZEN 冻结', '全部通道冻结', '全部支付方式冻结', '在途订单拦截；余额/红包/优惠券冻结；售后入口关闭', '停发营销'],
]:
    ws.append(r)
autowidth(ws, [14, 44, 44, 52, 24]); wrap_all(ws, ws.max_row - 5 + 1)

ws2 = wb.create_sheet('商家处置映射')
write_title(ws2, '棉朵BloomBaby · 附件05 渠道处置映射 · 商家账户（状态→处置动作）', 5)
ws2.append([])
hdr2 = ['期末状态', '店铺经营', '交易与结算', '商品管理', '流量与活动']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for r in [
    ['NORM 正常', '正常经营', '正常结算', '正常上架', '正常活动报名'],
    ['WATCH 观察', '正常经营+风控提示', '正常结算', '正常上架，类目抽检', '正常报名'],
    ['LIMITED 限制', '正常经营但受限', '先享后付关闭+单笔≤$500', '新品上架人工审核', '活动报名受限'],
    ['FROZEN 冻结', '全部通道冻结', '货款结算冻结', '在售链接强制下架', '全部活动退出'],
]:
    ws2.append(r)
autowidth(ws2, [14, 32, 44, 36, 32]); wrap_all(ws2, ws2.max_row - 5 + 1)

ws3 = wb.create_sheet('统计口径')
write_title(ws3, '棉朵BloomBaby · 附件05 · 报告统计口径（TRANS-10）', 2)
ws3.append([])
ws3.append(['口径项', '定义']); style_header(ws3, 1, 2)
for a, b in [
    ('在管账户', f'期初状态快照38个账户（客户31+商家7，附件01）；占比分母=38'),
    ('流转笔数', '账户×本周期唯一终态流转；申诉回滚/申诉降级计入流转；维持不计'),
    ('流转类型', '升级-观察/升级-限制/升级-冻结/降级-观察期满恢复/降级-限制期满复核通过/申诉回滚-误伤成立/申诉降级-部分成立/维持（含观察期重计、限制期重计）'),
    ('误伤率', '申诉成立（误伤）数÷期初冻结账户数；本期期初冻结4户、成立1户'),
    ('冻结期订单', '冻结生效日至申诉结论生效日内被拦截订单；处置按回滚后状态（TRANS-08）'),
    ('复核周期', '本报告为2025-11-16双11期间风控周复核；触发取数窗口2025-11-09~11-15'),
]:
    ws3.append([a, b])
autowidth(ws3, [16, 120]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_渠道处置映射与统计口径.xlsx')); print('att05 done')

# ============ 11. deliverable《交易风险状态流转报告.xlsx》 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '状态流转明细'
write_title(ws, '棉朵BloomBaby · 交易风险状态流转报告 · 状态流转明细（复核日2025-11-16，留痕编号LS-001~038）', 12)
ws.append([])
hdr = ['留痕编号', '账户ID', '类型', '渠道', '期初状态', '期末状态', '流转类型',
       '最高触发级', '依据规则', '触发/申诉事件', '生效/重计时间', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
LEDGER = []
seq = 0
for eid in sorted(TRANS.keys()):
    r = TRANS[eid]
    seq += 1
    lid = f'LS-{seq:03d}'
    evtxt = '、'.join(r['evs']) if r['evs'] else (r['appeal'] or '—')
    timetxt = r['eff'] if r['eff'] not in ('', '-') else (r['reset'] if r['reset'] else '—')
    note = ''
    if r['ttype'] == '维持-观察期重计':
        note = f"观察期重计起算{r['reset']}"
    elif r['ttype'] == '维持-限制期重计':
        note = f"限制期重计起算{r['reset']}"
    elif r['st0'] == 'FROZEN':
        note = f"申诉{AP_BY_ENT[eid][4]}"
    LEDGER.append([lid, eid, r['etype'], r['ch'], f'{CN[r["st0"]]}({r["st0"]})',
                   f'{CN[r["st1"]]}({r["st1"]})', r['ttype'],
                   SEV_CN.get(r['sev'], '—') + (f'({r["sev"]})' if r['sev'] else ''),
                   r['basis'], evtxt, timetxt, note])
    ws.append(LEDGER[-1])
autowidth(ws, [9, 9, 7, 9, 13, 13, 20, 13, 52, 22, 14, 20]); wrap_all(ws, ws.max_row - len(LEDGER) + 1)

ws2 = wb.create_sheet('状态分布对比')
write_title(ws2, '棉朵BloomBaby · 流转报告 · 期初vs期末状态分布（分母=在管账户38）', 7)
ws2.append([])
hdr2 = ['类型', '状态', '期初', '期末', '净变动', '期末占比(%)', '备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for label, d0, d1 in [('客户', dist0_c, dist1_c), ('商家', dist0_m, dist1_m), ('合计', dist0_all, dist1_all)]:
    for s in STATES:
        ws2.append([label, f'{CN[s]}({s})', d0[s], d1[s], d1[s] - d0[s],
                    f'{d1[s]/N_ENT*100:.1f}%', '期末占比分母=38' if label == '合计' else ''])
autowidth(ws2, [8, 14, 8, 8, 10, 12, 30]); wrap_all(ws2, ws2.max_row - 13 + 1)

ws3 = wb.create_sheet('流转统计')
write_title(ws3, '棉朵BloomBaby · 流转报告 · 流转分类统计', 4)
ws3.append([])
hdr3 = ['统计维度', '类别', '笔数', '占比(分母=38)']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
stat_rows = []
for k in ['升级-观察', '升级-限制', '升级-冻结', '降级-观察期满恢复', '降级-限制期满复核通过',
          '申诉回滚-误伤成立', '申诉降级-部分成立', '维持', '维持-观察期重计', '维持-限制期重计']:
    stat_rows.append(['流转类型', k, TTYPE_CNT.get(k, 0), f'{TTYPE_CNT.get(k,0)/N_ENT*100:.1f}%'])
for k in ['S1', 'S2', 'S3', 'S4']:
    stat_rows.append(['账户最高触发级', SEV_CN[k], SEV_CNT.get(k, 0), f'{SEV_CNT.get(k,0)/N_ENT*100:.1f}%'])
stat_rows += [
    ['汇总', '状态变更流转', CHANGED, f'{CHANGED/N_ENT*100:.1f}%'],
    ['汇总', '维持（含重计）', KEPT, f'{KEPT/N_ENT*100:.1f}%'],
    ['汇总', '其中：升级', UPGRADE, f'{UPGRADE/N_ENT*100:.1f}%'],
    ['汇总', '其中：降级恢复', DOWNGRADE, f'{DOWNGRADE/N_ENT*100:.1f}%'],
    ['汇总', '其中：申诉流转', APPEAL_CHG, f'{APPEAL_CHG/N_ENT*100:.1f}%'],
    ['汇总', '其中：维持重计', RESET_CNT, f'{RESET_CNT/N_ENT*100:.1f}%'],
]
for r in stat_rows:
    ws3.append(r)
autowidth(ws3, [16, 24, 8, 14]); wrap_all(ws3, ws3.max_row - len(stat_rows) + 1)

ws4 = wb.create_sheet('申诉与回滚判例')
write_title(ws4, '棉朵BloomBaby · 流转报告 · 申诉案件与冻结期订单处置判例', 8)
ws4.append([])
hdr4 = ['案件ID', '账户ID', '结论', '回滚/目标状态', '生效日', '冻结期订单', '处置结果', '判例说明']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
def ord_txt(eid):
    n, amt = ORD_BY_ENT[eid]
    return f'{n}笔${amt:,.2f}'

def c1031_disp():
    le = [x for x in ORD_DISP['恢复履约'] if x[0] == 'C-1031']
    gt = [x for x in ORD_DISP['转复核队列'] if x[0] == 'C-1031']
    return (f'≤${LIMIT_CAP:.0f}恢复{len(le)}笔${sum(x[3] for x in le):,.2f}；'
            f'>${LIMIT_CAP:.0f}转复核{len(gt)}笔${sum(x[3] for x in gt):,.2f}')

case_rows = [
    ['AP-2025-041', 'C-1007', '不成立', '维持FROZEN', '—', ord_txt('C-1007'), '维持冻结',
     '盗刷团伙证据链完整，申诉证据不足→维持冻结'],
    ['AP-2025-052', 'C-1015', '成立（误伤）', '回滚WATCH', '2025-11-13', ord_txt('C-1015'),
     '全部恢复履约（解冻重发）',
     '误伤判例：家人共用设备被误判盗刷；回滚后WATCH观察期自11-13重计30天'],
    ['AP-2025-058', 'C-1031', '部分成立', '降级LIMITED', '2025-11-15', ord_txt('C-1031'),
     c1031_disp(),
     '部分成立判例：2笔正常复购获采信→降级限制而非回滚正常，限制期重计90天'],
    ['AP-2025-049', 'M-2007', '不成立', '维持FROZEN', '—', ord_txt('M-2007'), '维持冻结',
     '售假复核证据充分→维持冻结，货款结算继续冻结'],
]
for r in case_rows:
    ws4.append(r)
autowidth(ws4, [14, 10, 14, 16, 12, 22, 52, 64]); wrap_all(ws4, ws4.max_row - len(case_rows) + 1)
ws4.append([])
ws4.append(['冻结期订单汇总', f'{N_ORD}笔${AMT_ORD:,.2f}', '', '', '', '',
            f'恢复履约{ORD_SUM["恢复履约"][0]}笔${ORD_SUM["恢复履约"][1]:,.2f}；'
            f'转复核{ORD_SUM["转复核队列"][0]}笔${ORD_SUM["转复核队列"][1]:,.2f}；'
            f'维持冻结{ORD_SUM["维持冻结"][0]}笔${ORD_SUM["维持冻结"][1]:,.2f}', ''])
style_header(ws4, ws4.max_row, 8)

ws5 = wb.create_sheet('渠道处置影响')
write_title(ws5, '棉朵BloomBaby · 流转报告 · 期末状态渠道处置影响（客户/商家分列）', 5)
ws5.append([])
hdr5 = ['对象', '期末状态', '账户数', '主要处置动作', '涉及渠道']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
disp_map = {
    'NORM': '全通道正常交易',
    'WATCH': '正常交易+风控提示标记（不拦截）',
    'LIMITED': '先享后付关闭+单笔≤$500+变更人工确认',
    'FROZEN': '全部通道冻结+在途订单拦截+资产冻结',
}
for label, d1 in [('客户', dist1_c), ('商家', dist1_m)]:
    for s in STATES:
        chs = sorted({r['ch'] for r in TRANS.values() if r['etype'] == label and r['st1'] == s})
        ws5.append([label, f'{CN[s]}({s})', d1[s], disp_map[s], '、'.join(chs) if chs else '—'])
autowidth(ws5, [8, 14, 8, 56, 40]); wrap_all(ws5, ws5.max_row - 8 + 1)

ws6 = wb.create_sheet('口径与留痕校验')
write_title(ws6, '棉朵BloomBaby · 流转报告 · 口径与留痕校验说明', 2)
ws6.append([])
ws6.append(['说明项', '内容']); style_header(ws6, 1, 2)
notes = [
    ('复核周期', '2025-11-16双11期间风控周复核；触发取数窗口2025-11-09~11-15；申诉结论生效日=结论次日00:00'),
    ('留痕编号', 'LS-001~038按账户ID排序，每账户一条终态留痕；流转22笔、维持16笔（含观察期重计1笔、限制期重计1笔）'),
    ('分母口径', '状态分布/流转占比分母=期初在管账户38（客户31+商家7）；误伤率分母=期初冻结账户4'),
    ('时长门槛', 'WATCH→NORM需观察≥30天+本周期无S1+触发（自动）；LIMITED→NORM需≥90天+复核通过+无触发；本期C-1030限制83天未达90天不恢复、C-1019观察42天但新增S1不恢复'),
    ('多触发仲裁', 'C-1014(S1+S3)、C-1021(S1+S2)、C-1027(S1+S2)、M-2005(S1+S2)四户多触发，均按最高级处置并全部事件留痕'),
    ('特批流转', 'M-2004黑名单复核确认S4特批直达冻结（TRANS-07），留痕注明特批事由'),
    ('申诉判例', '成立1户(C-1015误伤回滚WATCH)、部分成立1户(C-1031降级LIMITED)、不成立2户(C-1007/M-2007维持FROZEN)；冻结期订单27笔$5,294.10按TRANS-08处置'),
    ('数据源', '附件01状态快照/附件02触发事件/附件03规则TRANS-01~10/附件04申诉复核台账/附件05处置映射与口径'),
]
for a, b in notes:
    ws6.append([a, b])
autowidth(ws6, [14, 130]); wrap_all(ws6, 2)
wb.save(os.path.join(DEL, '交易风险状态流转报告.xlsx')); print('deliverable done')

# ============ 12. stats.json ============
stats = dict(
    review_date=REVIEW.isoformat(), window='2025-11-09~11-15',
    n_entities=N_ENT, n_cust=sum(1 for e in ENTITIES if e[1] == '客户'),
    n_merch=sum(1 for e in ENTITIES if e[1] == '商家'),
    dist0=dist0_all, dist1=dist1_all,
    dist0_cust=dist0_c, dist1_cust=dist1_c, dist0_merch=dist0_m, dist1_merch=dist1_m,
    n_events=N_EVT, n_evt_entities=N_EVT_ENT,
    multi_trigger=[r['eid'] for r in TRANS.values() if len(r['evs']) > 1],
    sev_cnt_accounts=SEV_CNT, sev_cnt_events={s: sum(1 for e in EVENTS if e[3] == s) for s in SEV_RANK},
    transitions={k: v for k, v in TTYPE_CNT.items()},
    changed=CHANGED, kept=KEPT, upgrade=UPGRADE, downgrade=DOWNGRADE,
    appeal_changed=APPEAL_CHG, reset_cnt=RESET_CNT,
    new_frozen=[r['eid'] for r in NEW_FROZEN],
    new_frozen_amt=NEW_FROZEN_AMT,
    new_frozen_amt_total=round(sum(NEW_FROZEN_AMT.values()), 2),
    appeals={a[1]: dict(case=a[0], concl=a[4], eff=(D(a[3]) + timedelta(days=1)).isoformat() if a[4] != '不成立' else None,
                        rollback=a[5], frozen_since=a[6]) for a in APPEALS},
    appeal_cnt=AP_CNT, reviews_pass=sorted(RV_PASS),
    frozen_orders=dict(total_orders=N_ORD, total_amt=AMT_ORD,
                       restore_orders=ORD_SUM['恢复履约'][0], restore_amt=ORD_SUM['恢复履约'][1],
                       review_orders=ORD_SUM['转复核队列'][0], review_amt=ORD_SUM['转复核队列'][1],
                       frozen_orders=ORD_SUM['维持冻结'][0], frozen_amt=ORD_SUM['维持冻结'][1],
                       limit_cap=LIMIT_CAP),
    per_entity={eid: dict(st0=r['st0'], st1=r['st1'], ttype=r['ttype'], sev=r['sev'],
                          eff=r['eff'], reset=r['reset'], basis=r['basis']) for eid, r in TRANS.items()},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
