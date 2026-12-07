#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037451486498614 商家入驻与开店工作流 > 配置商家经营权限（P1，meta_hit=true）
场景：棉朵母婴跨境平台 BloomBaby，员工子账号 RBAC 权限矩阵收口核验。
  与参考题 7705057057644236582（22 家商家权限包分配+违规扣分+金牌升级+
  子账号数量审批+大促改价冻结）差异：
  - 对象是商家侧"员工子账号 RBAC"：客服/运营/财务/仓配四岗×8 功能域矩阵，
    最小权限原则（申请范围为模板子集才批准、按申请范围授权），
    而非权限包分配/违规扣分调整；
  - 判定维度：角色合法性与店长唯一(RB-01)/包岗位白名单(RB-02)/在职校验(RB-03)/
    一人一号一岗(RB-04)/数据范围(RB-05)/权限范围(RB-06)/数量配额(RB-07)，
    按 RB 编号顺序判定，首个不满足即驳回；
  - 独有核验环节：20 条越权访问拦截测试（RB-08），覆盖功能域外/等级超授权/
    账号未开通/账号停用/授权子集边界五类拦截；
  - 与同 s3 的 T2（新店开业权限包开通）/T8（双12 临时权限治理）差异：
    本题是存量员工子账号 RBAC 矩阵收口+越权拦截核验，非开业开通、非临时权限。
输入：附件01 员工子账号申请清单(36条)、附件02 RBAC角色权限矩阵(4岗×8功能域+
  包岗位白名单与配额)、附件03 子账号权限配置规则 RB-01~08、
  附件04 商家权限包与账号台账(8商家/员工台账/现有子账号39条)、
  附件05 越权访问拦截测试样本(20条)。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037451486498614")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

# ============ RBAC 基础模型 ============
DOMAINS = ['商品管理', '订单处理', '客户服务', '营销推广', '财务结算', '数据看板', '仓储物流', '店铺设置']
ROLES = ['客服', '运营', '财务', '仓配']
LV = {'无权': 0, '查看': 1, '操作': 2}
LNAME = {0: '无权', 1: '查看', 2: '操作'}

# 角色权限模板（4岗×8功能域）：店铺设置仅主账号/店长，四岗均无权
TEMPLATE = {
    '客服': {'客户服务': '操作', '订单处理': '查看', '仓储物流': '查看'},
    '运营': {'商品管理': '操作', '订单处理': '操作', '营销推广': '操作',
             '客户服务': '查看', '数据看板': '查看', '仓储物流': '查看'},
    '财务': {'财务结算': '操作', '订单处理': '查看', '数据看板': '查看'},
    '仓配': {'仓储物流': '操作', '商品管理': '查看', '订单处理': '查看'},
}

def tpl_level(role, domain):
    return LV[TEMPLATE.get(role, {}).get(domain, '无权')]

MERCHANTS = {  # 商家 -> (名称, 权限包, 子账号总上限)
    'M-2101': ('棉朵自营旗舰', '自营', 8),
    'M-2102': ('乐贝母婴旗舰', '旗舰', 10),
    'M-2103': ('安宝出行专营', '专营', 6),
    'M-2104': ('小蘑菇玩具专营', '专营', 6),
    'M-2105': ('暖阳孕产专营', '专营', 6),
    'M-2106': ('初语婴童店', '观察', 4),
    'M-2107': ('糖果妈咪铺', '观察', 4),
    'M-2108': ('贝乐海外集合店', '旗舰', 10),
}
PKG_WHITELIST = {
    '自营': set(ROLES),
    '旗舰': set(ROLES),
    '专营': {'客服', '运营', '仓配'},   # 专营财务须主账号操作
    '观察': {'客服', '运营'},           # 观察包仅基础两岗
}
ROLE_CAP = {'客服': 4, '运营': 3, '财务': 2, '仓配': 3}  # 单岗位账号上限（每商家）

# ============ 员工台账与现有子账号（附件04） ============
# employees[merchant] = [(emp_id, name, status)]  status ∈ {在职, 离职}
# accounts[merchant]  = [(emp_id, role, status)]  status ∈ {启用, 停用}；授权范围=角色模板全集
NAMES = ['王芳', '李强', '张敏', '刘洋', '陈静', '杨帆', '赵磊', '黄婷', '周杰', '吴倩',
         '徐斌', '孙丽', '马超', '朱婷', '胡军', '郭晓', '何欢', '高翔', '林珊', '郑凯']
_ni = 0
def emp(mid, idx, status='在职'):
    global _ni
    name = NAMES[_ni % len(NAMES)]; _ni += 1
    return (f'E-{mid[2:]}-{idx:02d}', name, status)

EMPLOYEES = {}
ACCOUNTS = {}
def setup_merchant(mid, existing, n_emp, extra_status=None):
    """existing: [(emp_idx, role, acct_status)]; n_emp: 员工总数; extra_status: {emp_idx: '离职'}"""
    emps = [emp(mid, i, (extra_status or {}).get(i, '在职')) for i in range(1, n_emp + 1)]
    EMPLOYEES[mid] = emps
    ACCOUNTS[mid] = [(f'E-{mid[2:]}-{i:02d}', role, st) for i, role, st in existing]

setup_merchant('M-2101', [(1, '客服', '启用'), (2, '客服', '启用'), (3, '运营', '启用'),
                        (4, '财务', '启用'), (5, '仓配', '启用')], 10)
setup_merchant('M-2102', [(1, '客服', '启用'), (2, '客服', '启用'), (3, '客服', '启用'),
                        (4, '运营', '启用'), (5, '运营', '启用'), (6, '财务', '启用'),
                        (7, '财务', '启用'), (8, '仓配', '启用')], 13)
setup_merchant('M-2103', [(1, '客服', '启用'), (2, '客服', '启用'), (3, '运营', '启用'),
                        (4, '仓配', '启用')], 8)
setup_merchant('M-2104', [(1, '客服', '启用'), (2, '客服', '启用'), (3, '运营', '启用'),
                        (4, '运营', '启用'), (5, '仓配', '启用')], 9)
setup_merchant('M-2105', [(1, '客服', '启用'), (2, '运营', '启用'), (3, '仓配', '启用')],
               8, extra_status={6: '离职'})
setup_merchant('M-2106', [(1, '客服', '启用'), (2, '客服', '启用'), (3, '运营', '启用'),
                        (4, '客服', '停用')], 8)
setup_merchant('M-2107', [(1, '客服', '启用'), (2, '客服', '启用'), (3, '客服', '启用'),
                        (4, '运营', '启用')], 6)
setup_merchant('M-2108', [(1, '客服', '启用'), (2, '客服', '启用'), (3, '运营', '启用'),
                        (4, '运营', '启用'), (5, '财务', '启用'), (6, '仓配', '启用')], 12)

# ============ 申请清单（附件01，36条） ============
def S(*pairs):  # 申请功能权限集合
    return dict(pairs)

APPLICATIONS = [
    # (编号, 日期, 商家, 员工idx, 角色, 申请权限, 数据范围)
    ('SA-1201', '2025-11-17', 'M-2101', 6, '客服', S(('客户服务', '操作'), ('订单处理', '查看')), '本店'),
    ('SA-1202', '2025-11-17', 'M-2101', 7, '运营', S(('商品管理', '操作'), ('订单处理', '操作'), ('营销推广', '操作'), ('数据看板', '查看')), '本店'),
    ('SA-1203', '2025-11-18', 'M-2101', 8, '仓配', S(('仓储物流', '操作'), ('订单处理', '查看'), ('商品管理', '查看')), '本店'),
    ('SA-1204', '2025-11-18', 'M-2101', 9, '客服', S(('客户服务', '操作')), '本店'),
    ('SA-1205', '2025-11-19', 'M-2101', 10, '财务', S(('财务结算', '操作'), ('订单处理', '查看')), '本店'),
    ('SA-1206', '2025-11-17', 'M-2102', 9, '客服', S(('客户服务', '操作'), ('订单处理', '查看'), ('仓储物流', '查看')), '本店'),
    ('SA-1207', '2025-11-18', 'M-2102', 10, '财务', S(('财务结算', '操作')), '本店'),
    ('SA-1208', '2025-11-18', 'M-2102', 11, '仓配', S(('仓储物流', '操作'), ('商品管理', '查看')), '本店'),
    ('SA-1209', '2025-11-19', 'M-2102', 12, '运营', S(('订单处理', '操作')), '本店'),
    ('SA-1210', '2025-11-19', 'M-2102', 13, '客服', S(('客户服务', '操作')), '本店'),
    ('SA-1211', '2025-11-17', 'M-2103', 5, '财务', S(('财务结算', '操作')), '本店'),
    ('SA-1212', '2025-11-17', 'M-2103', 6, '运营', S(('商品管理', '操作'), ('订单处理', '操作'), ('营销推广', '操作')), '本店'),
    ('SA-1213', '2025-11-18', 'M-2103', 7, '仓配', S(('仓储物流', '操作'), ('订单处理', '查看')), '本店'),
    ('SA-1214', '2025-11-19', 'M-2103', 8, '客服', S(('客户服务', '操作')), '本店'),
    ('SA-1215', '2025-11-17', 'M-2104', 6, '运营', S(('商品管理', '操作'), ('订单处理', '操作'), ('营销推广', '操作'), ('财务结算', '查看')), '本店'),
    ('SA-1216', '2025-11-18', 'M-2104', 7, '客服', S(('客户服务', '操作'), ('订单处理', '查看')), '本店'),
    ('SA-1217', '2025-11-18', 'M-2104', 8, '仓配', S(('仓储物流', '操作')), '本店'),
    ('SA-1218', '2025-11-19', 'M-2104', 9, '运营', S(('订单处理', '操作'), ('财务结算', '查看')), '本店'),
    ('SA-1219', '2025-11-17', 'M-2105', 4, '店长', S(), '本店'),
    ('SA-1220', '2025-11-17', 'M-2105', 2, '客服', S(('客户服务', '操作')), '本店'),
    ('SA-1221', '2025-11-18', 'M-2105', 5, '客服', S(('客户服务', '操作'), ('订单处理', '查看'), ('仓储物流', '查看')), '本店'),
    ('SA-1222', '2025-11-18', 'M-2105', 6, '运营', S(('订单处理', '操作')), '本店'),
    ('SA-1223', '2025-11-19', 'M-2105', 7, '运营', S(('商品管理', '操作'), ('订单处理', '操作')), '本店+类目对标'),
    ('SA-1224', '2025-11-19', 'M-2105', 8, '仓配', S(('仓储物流', '操作'), ('订单处理', '查看'), ('商品管理', '查看')), '本店'),
    ('SA-1225', '2025-11-17', 'M-2106', 5, '财务', S(('财务结算', '操作')), '本店'),
    ('SA-1226', '2025-11-17', 'M-2106', 6, '仓配', S(('仓储物流', '操作')), '本店'),
    ('SA-1227', '2025-11-18', 'M-2106', 7, '客服', S(('客户服务', '操作')), '本店'),
    ('SA-1228', '2025-11-19', 'M-2106', 8, '运营', S(('订单处理', '操作')), '本店'),
    ('SA-1229', '2025-11-17', 'M-2107', 5, '客服', S(('客户服务', '操作')), '本店'),
    ('SA-1230', '2025-11-18', 'M-2107', 6, '运营', S(('商品管理', '操作'), ('订单处理', '操作')), '本店'),
    ('SA-1231', '2025-11-17', 'M-2108', 7, '客服', S(('客户服务', '操作'), ('订单处理', '查看')), '本店'),
    ('SA-1232', '2025-11-18', 'M-2108', 8, '客服', S(('客户服务', '操作'), ('订单处理', '查看'), ('营销推广', '查看')), '本店'),
    ('SA-1233', '2025-11-18', 'M-2108', 9, '财务', S(('财务结算', '操作'), ('订单处理', '查看'), ('数据看板', '查看')), '本店'),
    ('SA-1234', '2025-11-19', 'M-2108', 10, '运营', S(('商品管理', '操作'), ('订单处理', '操作'), ('营销推广', '操作'), ('客户服务', '查看'), ('数据看板', '查看'), ('仓储物流', '查看')), '本店'),
    ('SA-1235', '2025-11-20', 'M-2108', 11, '仓配', S(('仓储物流', '操作'), ('商品管理', '查看'), ('订单处理', '查看'), ('店铺设置', '查看')), '本店'),
    ('SA-1236', '2025-11-20', 'M-2108', 12, '客服', S(('客户服务', '操作')), '本店'),
]

# ============ 规则引擎 RB-01~07（按编号顺序，首个不满足即驳回） ============
def judge(apps):
    # 状态：每商家启用账号数、各岗位启用账号数；员工->是否有启用账号
    total = {m: sum(1 for a in ACCOUNTS[m] if a[2] == '启用') for m in MERCHANTS}
    role_cnt = {m: {r: 0 for r in ROLES} for m in MERCHANTS}
    holder = {m: {} for m in MERCHANTS}  # emp_id -> role
    emp_status = {m: {e[0]: e[2] for e in EMPLOYEES[m]} for m in MERCHANTS}
    for m in MERCHANTS:
        for eid, role, st in ACCOUNTS[m]:
            if st == '启用':
                role_cnt[m][role] += 1
                holder[m][eid] = role
    results = []
    for sa, dt, m, eidx, role, want, scope in sorted(apps, key=lambda x: (x[1], x[0])):
        mid_num = m[2:]
        eid = f'E-{mid_num}-{eidx:02d}'
        name, pkg, cap = MERCHANTS[m]
        verdict, rule, reason = '批准', '', ''
        # RB-01 角色合法性与店长唯一
        if role not in ROLES:
            verdict, rule = '驳回', 'RB-01'
            reason = '店长为店铺主账号唯一角色，不可作为子账号角色' if role == '店长' else f'申请角色"{role}"非法'
        # RB-02 包岗位白名单
        elif role not in PKG_WHITELIST[pkg]:
            verdict, rule = '驳回', 'RB-02'
            reason = f'{pkg}包岗位白名单不含{role}岗（白名单={"/".join(r for r in ROLES if r in PKG_WHITELIST[pkg])}）'
        # RB-03 在职校验
        elif emp_status[m].get(eid) != '在职':
            verdict, rule = '驳回', 'RB-03'
            reason = f'员工{eid}台账状态={emp_status[m].get(eid, "无记录")}，须为在职'
        # RB-04 一人一号一岗
        elif eid in holder[m]:
            verdict, rule = '驳回', 'RB-04'
            reason = f'员工{eid}已持启用子账号（{holder[m][eid]}岗），一人一号一岗，须先注销原账号'
        # RB-05 数据范围
        elif scope != '本店':
            verdict, rule = '驳回', 'RB-05'
            reason = f'申请数据范围={scope}，子账号数据范围一律=本店'
        # RB-06 权限范围 ⊆ 角色模板
        elif not want or any(d not in TEMPLATE[role] or LV[l] > tpl_level(role, d) for d, l in want.items()):
            verdict, rule = '驳回', 'RB-06'
            if not want:
                reason = '未申请任何功能权限'
            else:
                bad = [f'{d}:{l}' for d, l in want.items()
                       if d not in TEMPLATE[role] or LV[l] > tpl_level(role, d)]
                reason = f'申请权限超{role}岗模板（{"；".join(bad)}越权）'
        # RB-07 数量配额
        elif total[m] >= cap or role_cnt[m][role] >= ROLE_CAP[role]:
            verdict, rule = '驳回', 'RB-07'
            if role_cnt[m][role] >= ROLE_CAP[role]:
                reason = f'{role}岗账号数已达单岗位上限{ROLE_CAP[role]}（{role_cnt[m][role]}/{ROLE_CAP[role]}）'
            else:
                reason = f'商家子账号总数已达{pkg}包上限{cap}（{total[m]}/{cap}）'
        else:
            total[m] += 1; role_cnt[m][role] += 1; holder[m][eid] = role
            reason = f'按申请范围授权（最小权限原则）：{scope_str(want)}'
        results.append(dict(sa=sa, date=dt, merchant=m, mname=name, pkg=pkg,
                            eid=eid, role=role, want=want, scope=scope,
                            verdict=verdict, rule=rule, reason=reason,
                            total_after=total[m], role_after=role_cnt[m].get(role, 0)))
    return results, total, role_cnt

def scope_str(want):
    return '、'.join(f'{d}:{l}' for d, l in want.items()) if want else '—'

RESULTS, TOTAL, ROLE_CNT = judge(APPLICATIONS)
APPROVED = [r for r in RESULTS if r['verdict'] == '批准']
REJECTED = [r for r in RESULTS if r['verdict'] == '驳回']
REJ_BY_RULE = {}
for r in REJECTED: REJ_BY_RULE[r['rule']] = REJ_BY_RULE.get(r['rule'], 0) + 1

# ============ 越权访问拦截测试（附件05，20条） ============
# (编号, 商家, 员工idx, 角色, 访问功能域, 请求等级, 场景说明)
TESTS = [
    ('T-01', 'M-2101', 6, '客服', '客户服务', '操作', 'SA-1201批准账号，访问本岗核心功能域'),
    ('T-02', 'M-2101', 6, '客服', '订单处理', '查看', '授权范围内低等级访问'),
    ('T-03', 'M-2101', 6, '客服', '订单处理', '操作', '请求等级高于授权（查看→操作）'),
    ('T-04', 'M-2101', 6, '客服', '财务结算', '查看', '功能域外访问（客服模板无财务）'),
    ('T-05', 'M-2101', 8, '仓配', '仓储物流', '操作', 'SA-1203批准账号，核心功能域'),
    ('T-06', 'M-2101', 8, '仓配', '订单处理', '操作', '仓配模板订单处理仅查看，请求操作越级'),
    ('T-07', 'M-2102', 6, '财务', '财务结算', '操作', '台账既有账号（财务岗模板全集）'),
    ('T-08', 'M-2102', 6, '财务', '数据看板', '查看', '台账既有账号，授权范围内'),
    ('T-09', 'M-2102', 6, '财务', '订单处理', '操作', '财务模板订单处理仅查看，请求操作越级'),
    ('T-10', 'M-2102', 10, '财务', '财务结算', '查看', 'SA-1207已驳回（财务岗超限），账号未开通'),
    ('T-11', 'M-2103', 6, '运营', '营销推广', '操作', 'SA-1212批准账号，授权范围内'),
    ('T-12', 'M-2103', 6, '运营', '财务结算', '查看', '功能域外访问（运营模板无财务）'),
    ('T-13', 'M-2104', 7, '客服', '客户服务', '操作', 'SA-1216批准账号，授权范围内'),
    ('T-14', 'M-2104', 7, '客服', '仓储物流', '查看', '授权范围=模板子集（未含仓储物流），虽属角色模板仍越权'),
    ('T-15', 'M-2105', 8, '仓配', '商品管理', '查看', 'SA-1224批准账号，授权范围内'),
    ('T-16', 'M-2105', 8, '仓配', '商品管理', '操作', '仓配模板商品管理仅查看，请求操作越级'),
    ('T-17', 'M-2106', 7, '客服', '客户服务', '操作', 'SA-1227批准账号，观察包授权范围内'),
    ('T-18', 'M-2106', 4, '客服', '客户服务', '操作', '台账停用账号（E-2106-04），状态非启用'),
    ('T-19', 'M-2108', 10, '运营', '仓储物流', '查看', 'SA-1234批准账号（运营模板全集），授权范围内'),
    ('T-20', 'M-2105', 7, '运营', '商品管理', '操作', 'SA-1223已驳回（数据范围超本店），账号未开通'),
]

def judge_tests():
    # 账号解析：台账启用账号(授权=模板全集) + 批准申请账号(授权=申请子集)
    acct = {}  # (mid, eid) -> (role, granted{domain:level}, status)
    for m in MERCHANTS:
        for eid, role, st in ACCOUNTS[m]:
            acct[(m, eid)] = (role, dict(TEMPLATE[role]), st)
    for r in APPROVED:
        acct[(r['merchant'], r['eid'])] = (r['role'], dict(r['want']), '启用')
    out = []
    for tno, m, eidx, role, dom, req, note in TESTS:
        eid = f'E-{m[2:]}-{eidx:02d}'
        key = (m, eid)
        if key not in acct or acct[key][2] != '启用':
            verdict, basis = '拦截', '账号不存在或未启用（申请被驳回/账号停用）'
        else:
            arole, granted, _ = acct[key]
            if arole != role:
                verdict, basis = '拦截', f'账号角色={arole}与测试角色{role}不符'
            elif dom not in granted:
                verdict, basis = '拦截', f'{dom}不在{role}岗已授权限集内（功能域外）'
            elif LV[req] > LV[granted[dom]]:
                verdict, basis = '拦截', f'请求等级{req}>{dom}授权等级{granted[dom]}'
            else:
                verdict, basis = '放行', f'{dom}:{granted[dom]}授权范围内且等级满足'
        out.append(dict(tno=tno, merchant=m, mname=MERCHANTS[m][0], eid=eid, role=role,
                        dom=dom, req=req, note=note, verdict=verdict, basis=basis))
    return out

TEST_RESULTS = judge_tests()
T_PASS = [t for t in TEST_RESULTS if t['verdict'] == '放行']
T_BLOCK = [t for t in TEST_RESULTS if t['verdict'] == '拦截']

# ============ 打印关键数字 ============
print('=== 审批结果 ===')
print(f'申请 {len(RESULTS)} 条：批准 {len(APPROVED)} / 驳回 {len(REJECTED)}')
print('驳回分布:', {k: REJ_BY_RULE[k] for k in sorted(REJ_BY_RULE)})
for r in RESULTS:
    print(f"  {r['sa']} {r['merchant']} {r['eid']} {r['role']} -> {r['verdict']} {r['rule']} {r['reason'][:48]}")
print('=== 商家终态 ===')
for m in MERCHANTS:
    rc = ROLE_CNT[m]
    print(f"  {m} {MERCHANTS[m][0]}({MERCHANTS[m][1]}) 终态 {TOTAL[m]}/{MERCHANTS[m][2]} "
          f"客服{rc['客服']} 运营{rc['运营']} 财务{rc['财务']} 仓配{rc['仓配']}")
print(f"启用子账号合计 {sum(TOTAL.values())}（台账既有 {sum(1 for m in MERCHANTS for a in ACCOUNTS[m] if a[2]=='启用')} + 新批 {len(APPROVED)}）")
print('=== 拦截测试 ===')
print(f'20 条：放行 {len(T_PASS)} / 拦截 {len(T_BLOCK)}')
for t in TEST_RESULTS:
    print(f"  {t['tno']} {t['merchant']} {t['eid']} {t['role']} {t['dom']}:{t['req']} -> {t['verdict']} ({t['basis'][:40]})")

# ============ 写附件 ============
def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

# ---- 附件01 员工子账号申请清单 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '申请清单'
data = [[sa, dt, m, MERCHANTS[m][0], f'E-{m[2:]}-{eidx:02d}', role,
         scope_str(want), scope] for sa, dt, m, eidx, role, want, scope in APPLICATIONS]
sheet(ws, ['申请编号', '申请日期', '商家编号', '商家名称', '员工编号', '申请角色', '申请功能权限', '申请数据范围'],
      data, [11, 12, 10, 16, 13, 10, 56, 16],
      '棉朵母婴跨境平台BloomBaby · 附件01 员工子账号申请清单（36条，基准日2025-11-25）',
      notes=['口径说明：①申请功能权限格式=功能域:等级，等级∈{查看,操作}，未列功能域即不申请；②申请数据范围∈{本店, 本店+类目对标}；③审批按申请日期升序、同日按申请编号升序处理（RB-07），前序批准占用配额；④商家权限包/现有账号占用见附件04，角色模板与配额见附件02，判定规则RB-01~08见附件03。'])
wb.save(os.path.join(ATT, '附件01_员工子账号申请清单.xlsx'))

# ---- 附件02 RBAC角色权限矩阵 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '角色权限矩阵'
data = [[role] + [TEMPLATE[role].get(d, '无权') for d in DOMAINS] +
        ['；'.join(f'{d}={TEMPLATE[role][d]}' for d in DOMAINS if TEMPLATE[role].get(d))]
        for role in ROLES]
sheet(ws, ['角色'] + DOMAINS + ['授权范围摘要'], data,
      [10] + [11] * 8 + [72],
      '棉朵母婴跨境平台BloomBaby · 附件02 RBAC角色权限矩阵（4岗×8功能域）',
      notes=['口径说明：①权限等级 无权<查看<操作；②店铺设置仅店铺主账号/店长可用，四类子账号角色均无权；③子账号授权=申请范围∩角色模板（RB-06最小权限原则），可小于模板但不得超出；④"店长"为店铺主账号唯一角色，不是子账号角色（RB-01）。'])
ws2 = wb.create_sheet('包岗位白名单与配额')
data2 = [['自营', '客服/运营/财务/仓配（4岗全开）', 8, '客服≤4、运营≤3、财务≤2、仓配≤3', '自营店铺全功能经营'],
         ['旗舰', '客服/运营/财务/仓配（4岗全开）', 10, '客服≤4、运营≤3、财务≤2、仓配≤3', '旗舰商家全功能经营'],
         ['专营', '客服/运营/仓配（无财务岗，财务须主账号操作）', 6, '客服≤4、运营≤3、仓配≤3', '专营商家受限经营'],
         ['观察', '客服/运营（无财务/仓配岗）', 4, '客服≤4、运营≤3', '开店观察期收紧权限']]
sheet(ws2, ['权限包', '岗位白名单', '子账号总上限', '单岗位账号上限', '适用范围'],
      data2, [10, 46, 13, 34, 22],
      '棉朵母婴跨境平台BloomBaby · 附件02 权限包岗位白名单与配额口径',
      notes=['口径说明：①申请角色须同时满足"属4岗合法角色"（RB-01）与"属商家权限包白名单"（RB-02）；②配额=启用状态子账号计数，停用账号不占名额；③单岗位上限与总上限同时约束（RB-07）。'])
wb.save(os.path.join(ATT, '附件02_RBAC角色权限矩阵.xlsx'))

# ---- 附件03 子账号权限配置规则 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '配置规则'
rules = [
    ['RB-01', '角色合法性与店长唯一', '申请角色须∈{客服,运营,财务,仓配}；"店长"为店铺主账号唯一角色，不可作为子账号角色，申请店长→驳回', '角色合法性闸门'],
    ['RB-02', '权限包岗位白名单', '申请角色须属商家权限包岗位白名单（附件02）：专营包无财务岗、观察包无财务/仓配岗；越岗→驳回', '按包收口岗位边界'],
    ['RB-03', '在职校验', '申请员工须在附件04台账中状态=在职；离职/停用/无台账记录→驳回', '人岗真实性'],
    ['RB-04', '一人一号一岗', '同一员工在同一商家仅可持有1个启用状态子账号（对应1个角色）；已持有者再申请→驳回，须先注销原账号', '账号唯一性'],
    ['RB-05', '数据范围', '子账号数据范围一律=本店；申请跨店或"本店+类目对标"等超本店范围→驳回', '数据边界'],
    ['RB-06', '权限范围（最小权限）', '申请功能权限须为角色模板子集：所列功能域∈模板且申请等级≤模板等级；含模板外功能域或更高等级→驳回（越权申请）；空权限申请→驳回', '最小权限原则'],
    ['RB-07', '数量配额', '商家启用子账号总数≤权限包上限，单岗位启用数≤单岗位上限；按申请日期升序（同日按编号）审批，前序批准占用名额；超限→驳回', '规模闸门'],
    ['RB-08', '越权访问拦截口径', '配置生效后访问请求放行须同时满足：①账号存在且状态=启用；②访问功能域∈该账号已授权限集（批准账号=申请子集，台账既有账号=角色模板全集）；③请求等级≤该功能域授权等级；任一不满足→拦截并记审计日志', '运行态核验口径'],
]
sheet(ws, ['规则编号', '规则名称', '判定条件', '设计目的'], rules, [10, 22, 88, 20],
      '棉朵母婴跨境平台BloomBaby · 附件03 员工子账号权限配置规则（RB-01~08，2025-11-25版）',
      notes=['判定顺序说明：单条申请按RB-01→RB-07编号顺序逐项判定，首个不满足的规则即驳回原因；全部满足→批准并按申请范围授权。多条申请按申请日期升序、同日按申请编号升序处理。'])
wb.save(os.path.join(ATT, '附件03_子账号权限配置规则.xlsx'))

# ---- 附件04 商家权限包与账号台账 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家权限包清单'
data = [[m, MERCHANTS[m][0], MERCHANTS[m][1],
         sum(1 for a in ACCOUNTS[m] if a[2] == '启用'),
         sum(1 for a in ACCOUNTS[m] if a[2] == '停用'),
         MERCHANTS[m][2],
         '客服/运营/财务/仓配' if MERCHANTS[m][1] in ('自营', '旗舰') else
         ('客服/运营/仓配' if MERCHANTS[m][1] == '专营' else '客服/运营')]
        for m in MERCHANTS]
sheet(ws, ['商家编号', '商家名称', '权限包', '启用子账号数', '停用子账号数', '子账号总上限', '岗位白名单'],
      data, [10, 16, 10, 13, 13, 13, 24],
      '棉朵母婴跨境平台BloomBaby · 附件04 商家权限包与账号台账·商家清单（8家，基准日2025-11-25）',
      notes=['口径说明：①启用子账号数为审批前存量，占用RB-07配额；②停用账号不占配额但保留审计；③岗位白名单明细见附件02。'])
ws2 = wb.create_sheet('员工台账')
data2 = [[m, MERCHANTS[m][0], e[0], e[1], e[2],
          next((a[1] for a in ACCOUNTS[m] if a[0] == e[0]), '—'),
          next((a[2] for a in ACCOUNTS[m] if a[0] == e[0]), '—')]
         for m in MERCHANTS for e in EMPLOYEES[m]]
sheet(ws2, ['商家编号', '商家名称', '员工编号', '姓名', '在职状态', '现有子账号角色', '账号状态'],
      data2, [10, 16, 13, 10, 10, 15, 10],
      '棉朵母婴跨境平台BloomBaby · 附件04 员工台账（RB-03在职校验与RB-04一人一号依据）',
      notes=['口径说明：①在职状态∈{在职,离职}，RB-03仅"在职"可新批子账号；②"现有子账号角色"为启用或停用账号的当前角色，RB-04按启用账号判定一人一号。'])
ws3 = wb.create_sheet('现有子账号清单')
data3 = [[f'A-{m[2:]}-{i:02d}', m, MERCHANTS[m][0], eid, role,
          '角色模板全集：' + '；'.join(f'{d}:{l}' for d, l in TEMPLATE[role].items()), st, '本店']
         for m in MERCHANTS for i, (eid, role, st) in enumerate(ACCOUNTS[m], 1)]
sheet(ws3, ['账号编号', '商家编号', '商家名称', '员工编号', '角色', '已授权限集', '账号状态', '数据范围'],
      data3, [12, 10, 16, 13, 10, 64, 10, 10],
      '棉朵母婴跨境平台BloomBaby · 附件04 现有子账号清单（39条：启用38/停用1）',
      notes=['口径说明：①既有账号授权范围=角色模板全集、数据范围=本店；②状态∈{启用,停用}，停用账号不占配额且访问一律拦截（RB-08）。'])
wb.save(os.path.join(ATT, '附件04_商家权限包与账号台账.xlsx'))

# ---- 附件05 越权访问拦截测试样本 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '拦截测试样本'
data = [[t[0], t[1], MERCHANTS[t[1]][0], f'E-{t[1][2:]}-{t[2]:02d}', t[3], t[4], t[5], t[6]]
        for t in TESTS]
sheet(ws, ['测试编号', '商家编号', '商家名称', '员工编号', '账号角色', '访问功能域', '请求等级', '场景说明'],
      data, [10, 10, 16, 13, 10, 12, 10, 62],
      '棉朵母婴跨境平台BloomBaby · 附件05 越权访问拦截测试样本（20条，配置生效后执行）',
      notes=['口径说明：①本表为运行态核验样本，判定按附件03 RB-08：账号存在且启用＋功能域∈已授权限集＋请求等级≤授权等级→放行，否则拦截并记审计日志；②账号角色对应的已授权限集见交付物"子账号授权结果"（批准账号=申请子集）与附件04"现有子账号清单"（既有账号=模板全集）；③判定结果填入交付物"越权拦截核验"表。'])
wb.save(os.path.join(ATT, '附件05_越权访问拦截测试样本.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '子账号授权结果'
data = [[r['sa'], r['date'], r['merchant'], r['mname'], r['eid'], r['role'],
         r['verdict'], r['rule'] or '—', r['reason'],
         scope_str(r['want']) if r['verdict'] == '批准' else '—',
         r['scope']] for r in RESULTS]
sheet(ws, ['申请编号', '申请日期', '商家编号', '商家名称', '员工编号', '申请角色', '审批结论',
           '命中规则', '判定说明', '实际授权范围', '数据范围'],
      data, [11, 12, 10, 16, 13, 10, 10, 10, 56, 50, 14],
      '棉朵BloomBaby · 员工子账号RBAC权限配置核验表·子账号授权结果（36条：批准15/驳回21，基准日2025-11-25）',
      notes=['口径说明：①按RB-01→RB-07顺序判定，首个不满足即驳回；②批准账号按申请范围授权（最小权限原则），数据范围=本店；③审批顺序=申请日期升序、同日按编号升序。'])

ws2 = wb.create_sheet('商家账号配额台账')
data2 = []
for m in MERCHANTS:
    before = sum(1 for a in ACCOUNTS[m] if a[2] == '启用')
    new = sum(1 for r in APPROVED if r['merchant'] == m)
    rc = ROLE_CNT[m]
    data2.append([m, MERCHANTS[m][0], MERCHANTS[m][1], before, new, TOTAL[m],
                  MERCHANTS[m][2], '达标' if TOTAL[m] <= MERCHANTS[m][2] else '超限',
                  f"客服{rc['客服']}/4、运营{rc['运营']}/3、财务{rc['财务']}/2、仓配{rc['仓配']}/3"])
sheet(ws2, ['商家编号', '商家名称', '权限包', '存量启用', '本期新批', '终态启用', '总上限', '配额判定', '分岗位占用(终态/上限)'],
      data2, [10, 16, 10, 11, 11, 11, 10, 10, 40],
      '棉朵BloomBaby · 商家子账号配额台账（8家，审批后终态）',
      notes=['口径说明：①终态启用=存量启用+本期新批；②停用账号不计入；③分岗位占用中无白名单岗位恒为0。'])

ws3 = wb.create_sheet('越权拦截核验')
data3 = [[t['tno'], t['merchant'], t['mname'], t['eid'], t['role'], t['dom'], t['req'],
          t['verdict'], t['basis'], t['note']] for t in TEST_RESULTS]
sheet(ws3, ['测试编号', '商家编号', '商家名称', '员工编号', '账号角色', '访问功能域', '请求等级',
            '核验判定', '判定依据', '场景说明'],
      data3, [10, 10, 16, 13, 10, 12, 10, 10, 52, 56],
      '棉朵BloomBaby · 越权访问拦截核验（20条：放行10/拦截10，按RB-08判定）',
      notes=['口径说明：①放行须同时满足账号启用＋功能域∈已授权限集＋请求等级≤授权等级；②批准账号已授权限集=申请子集（如T-14）；台账既有账号=角色模板全集；③驳回申请对应的账号不存在，访问一律拦截（T-10/T-20）；停用账号同拦截（T-18）。'])

ws4 = wb.create_sheet('口径说明')
data4 = [
    ['基准日', '2025-11-25（Q4权限治理收口；申请窗口2025-11-17~11-20）'],
    ['判定顺序', '单条申请按RB-01→RB-07编号顺序判定，首个不满足即驳回；多条申请按申请日期升序、同日按申请编号升序'],
    ['审批结果', f'申请{len(RESULTS)}条：批准{len(APPROVED)}条/驳回{len(REJECTED)}条（' +
     '；'.join(f'{k}×{REJ_BY_RULE[k]}' for k in sorted(REJ_BY_RULE)) + '）'],
    ['授权口径', '最小权限原则：批准账号授权范围=申请范围∩角色模板；既有台账账号=角色模板全集；数据范围一律=本店'],
    ['配额口径', '启用子账号计数；总上限按权限包（自营8/旗舰10/专营6/观察4），单岗位上限客服≤4/运营≤3/财务≤2/仓配≤3'],
    ['拦截核验', f'测试{len(TEST_RESULTS)}条：放行{len(T_PASS)}条/拦截{len(T_BLOCK)}条；拦截类型=功能域外/等级超授权/账号未开通/账号停用/授权子集外'],
    ['平台说明', '棉朵母婴跨境平台BloomBaby权限配置组输出；本表与附件01~05数字逐条可复算'],
]
sheet(ws4, ['项目', '口径说明'], data4, [14, 118],
      '棉朵BloomBaby · 员工子账号RBAC权限配置核验表·口径说明')
wb.save(os.path.join(DEL, '员工子账号RBAC权限配置核验表.xlsx'))

# ============ stats.json ============
stats = dict(
    baseline='2025-11-25',
    merchants={m: dict(name=MERCHANTS[m][0], pkg=MERCHANTS[m][1], cap=MERCHANTS[m][2],
                       before=sum(1 for a in ACCOUNTS[m] if a[2] == '启用'),
                       disabled=sum(1 for a in ACCOUNTS[m] if a[2] == '停用'),
                       approved=sum(1 for r in APPROVED if r['merchant'] == m),
                       after=TOTAL[m],
                       role_after=ROLE_CNT[m]) for m in MERCHANTS},
    applications=dict(total=len(RESULTS), approved=len(APPROVED), rejected=len(REJECTED),
                      rejected_by_rule={k: REJ_BY_RULE[k] for k in sorted(REJ_BY_RULE)},
                      approved_ids=[r['sa'] for r in APPROVED],
                      rejected_ids={r['sa']: r['rule'] for r in REJECTED}),
    interception=dict(total=len(TEST_RESULTS), passed=len(T_PASS), blocked=len(T_BLOCK),
                      blocked_ids=[t['tno'] for t in T_BLOCK]),
    accounts=dict(existing_active=sum(1 for m in MERCHANTS for a in ACCOUNTS[m] if a[2] == '启用'),
                  existing_disabled=sum(1 for m in MERCHANTS for a in ACCOUNTS[m] if a[2] == '停用'),
                  final_active=sum(TOTAL.values())),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
