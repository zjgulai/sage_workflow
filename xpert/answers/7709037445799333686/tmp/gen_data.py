#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037445799333686 配置转化实验方案（P2 meta_hit=false）
# 场景：棉朵BloomBaby年货节前置转化实验批的实验平台配置与上线前校验；关键数字均机械重算。
import hashlib
import json
import os
import sys
from collections import Counter, OrderedDict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
BATCH = '2026年货节前置转化实验批'
FREEZE_AT = '2025-11-24 18:00'
DEBUG_WINDOW = '2025-11-25 10:00~2025-11-27 20:00'
LAUNCH_AT = '2025-12-01 10:00'
PHASE_END = '2025-12-14 24:00'
PHASE_DAYS = 14
TOTAL_DAILY_UV = 480000
BUCKETS = 10000
PLATFORMS = [('App', 240000), ('小程序', 144000), ('H5', 96000)]

# ============ 流量层与实验配置 ============
LAYERS = OrderedDict([
    ('L1', {'name': '页面结构层', 'salt': 'layer-structure-v7', 'cap': 3500,
            'scope': '首页/分类页/商详页骨架与信息架构类实验'}),
    ('L2', {'name': '权益激励层', 'salt': 'layer-incentive-v7', 'cap': 2500,
            'scope': '券、运费、满减等利益点类实验'}),
    ('L3', {'name': '结算链路层', 'salt': 'layer-checkout-v7', 'cap': 2000,
            'scope': '结算页、收银台、地址与支付方式类实验'}),
    ('L4', {'name': '内容信任层', 'salt': 'layer-trust-v7', 'cap': 1000,
            'scope': '评价、认证、内容背书类实验'}),
])

# groups: (组ID, 组名, 比例%)
EXPERIMENTS = [
    {'id': 'EXP-P01', 'name': '商详首屏信息密度重组', 'layer': 'L1', 'owner': '页面运营组',
     'surface': '商详页首屏', 'metric': '商详点击→加购率', 'start': 0, 'end': 1399,
     'groups': [('control', '对照组', 50), ('A', '信息精简版', 30), ('B', '卖点强化版', 20)]},
    {'id': 'EXP-P02', 'name': '分类页筛选路径缩短', 'layer': 'L1', 'owner': '页面运营组',
     'surface': '分类页筛选区', 'metric': '筛选后商品点击率', 'start': 1400, 'end': 2449,
     'groups': [('control', '对照组', 50), ('A', '短路径版', 50)]},
    {'id': 'EXP-I01', 'name': '会员券门槛梯度', 'layer': 'L2', 'owner': '会员运营组',
     'surface': '券中心+结算页', 'metric': '下单转化率', 'start': 0, 'end': 999,
     'groups': [('control', '对照组', 40), ('A', '低门槛版', 30), ('B', '高面额版', 30)]},
    {'id': 'EXP-I02', 'name': '运费门槛提示简化', 'layer': 'L2', 'owner': '交易运营组',
     'surface': '结算页运费区', 'metric': '下单→支付率', 'start': 1000, 'end': 1749,
     'groups': [('control', '对照组', 60), ('A', '简化提示版', 40)]},
    {'id': 'EXP-C01', 'name': '结算页地址智能填充', 'layer': 'L3', 'owner': '交易产品组',
     'surface': '结算页地址模块', 'metric': '地址提交成功率', 'start': 0, 'end': 799,
     'groups': [('control', '对照组', 50), ('A', '智能填充版', 50)]},
    {'id': 'EXP-C02', 'name': '支付方式排序优化', 'layer': 'L3', 'owner': '交易产品组',
     'surface': '支付收银台', 'metric': '支付成功率', 'start': 800, 'end': 1399,
     'groups': [('control', '对照组', 50), ('A', '常用优先版', 25), ('B', '补贴优先版', 25)]},
    {'id': 'EXP-T01', 'name': '搜索评价摘要卡前置', 'layer': 'L4', 'owner': '内容运营组',
     'surface': '搜索结果页', 'metric': '搜索结果点击→加购率', 'start': 0, 'end': 499,
     'groups': [('control', '对照组', 70), ('A', '摘要卡前置版', 30)]},
]
EXP = {e['id']: e for e in EXPERIMENTS}
HOLDOUTS = {
    'L1': ('HOLDOUT-L1', 2450, 2949),
    'L2': ('HOLDOUT-L2', 1750, 2249),
    'L3': ('HOLDOUT-L3', 1400, 1799),
    'L4': ('HOLDOUT-L4', 500, 699),
}


def uv_for_buckets(n):
    return int(TOTAL_DAILY_UV * n / BUCKETS)


def pct_layer(n):
    return round(n / BUCKETS * 100 + 1e-9, 1)


def group_rows(exp):
    rows = []
    pos = 0
    total = exp['end'] - exp['start'] + 1
    for gid, gname, pct in exp['groups']:
        assert (total * pct) % 100 == 0, f"{exp['id']} 组{gid}桶位不是整数"
        width = total * pct // 100
        rows.append({'exp_id': exp['id'], 'group_id': gid, 'group_name': gname, 'pct': pct,
                     'pos_start': pos, 'pos_end': pos + width - 1, 'width': width,
                     'uv': uv_for_buckets(width)})
        pos += width
    assert pos == total
    assert sum(r['uv'] for r in rows) == uv_for_buckets(total)
    return rows


GROUPS = {e['id']: group_rows(e) for e in EXPERIMENTS}
for e in EXPERIMENTS:
    e['buckets'] = e['end'] - e['start'] + 1
    e['uv'] = uv_for_buckets(e['buckets'])
    e['traffic_pct'] = pct_layer(e['buckets'])

LAYER_STATS = {}
for lid, layer in LAYERS.items():
    exps = [e for e in EXPERIMENTS if e['layer'] == lid]
    hid, hs, he = HOLDOUTS[lid]
    used = sum(e['buckets'] for e in exps) + (he - hs + 1)
    LAYER_STATS[lid] = {
        'experiments': exps, 'holdout': (hid, hs, he, he - hs + 1, uv_for_buckets(he - hs + 1)),
        'used': used, 'used_uv': uv_for_buckets(used), 'headroom': layer['cap'] - used,
        'headroom_uv': uv_for_buckets(layer['cap'] - used),
        'cap_uv': uv_for_buckets(layer['cap']),
        'cap_usage_pct': round(used / layer['cap'] * 100 + 1e-9, 1),
    }

EXPERIMENT_EXPOSURE_UV = sum(e['uv'] for e in EXPERIMENTS)
HOLDOUT_UV = sum(v['holdout'][4] for v in LAYER_STATS.values())
CAP_TOTAL = sum(x['cap'] for x in LAYERS.values())
CAP_TOTAL_UV = uv_for_buckets(CAP_TOTAL)


def overlap(a, b):
    return max(0, min(a[1], b[1]) - max(a[0], b[0]) + 1)


# 层内实验+holdout桶位连续且不重叠。
for lid, st in LAYER_STATS.items():
    ranges = sorted([(e['start'], e['end']) for e in st['experiments']] + [(st['holdout'][1], st['holdout'][2])])
    assert ranges[0][0] == 0
    for i in range(1, len(ranges)):
        assert ranges[i][0] == ranges[i - 1][1] + 1, f'{lid} 层内桶位重叠或有缝'
    assert st['used'] <= LAYERS[lid]['cap']
assert sum(p[1] for p in PLATFORMS) == TOTAL_DAILY_UV
assert CAP_TOTAL == 9000 and CAP_TOTAL_UV == 432000
assert EXPERIMENT_EXPOSURE_UV == 292800 and HOLDOUT_UV == 76800

# ============ 哈希分流 ============
def hash_bucket(user_key, layer_id):
    digest = hashlib.sha256(f"{LAYERS[layer_id]['salt']}:{user_key}".encode('utf-8')).hexdigest()
    return int(digest[:12], 16) % BUCKETS, digest


def locate(layer_id, bucket):
    for e in LAYER_STATS[layer_id]['experiments']:
        if e['start'] <= bucket <= e['end']:
            pos = bucket - e['start']
            for g in GROUPS[e['id']]:
                if g['pos_start'] <= pos <= g['pos_end']:
                    return {'exp_id': e['id'], 'group_id': g['group_id'], 'group_name': g['group_name'], 'pos': pos}
    hid, hs, he, _, _ = LAYER_STATS[layer_id]['holdout']
    if hs <= bucket <= he:
        return {'exp_id': hid, 'group_id': 'holdout', 'group_name': '层内空白预留', 'pos': bucket - hs}
    return {'exp_id': 'IDLE', 'group_id': '-', 'group_name': '未占用流量', 'pos': '-'}


HASH_CASES = [
    ('bb_u_10023', 'L1', '7afb8817cd31506e', 1201, 'EXP-P01', 'B'),
    ('bb_u_10040', 'L1', '655d27b783dc244a', 2172, 'EXP-P02', 'A'),
    ('bb_u_10001', 'L2', '0c93fadfb4e7923e', 663, 'EXP-I01', 'A'),
    ('bb_u_10031', 'L2', '695fdca774afbba7', 1503, 'EXP-I02', 'A'),
    ('bb_u_10018', 'L3', '7d0dfae4b9eac1e4', 650, 'EXP-C01', 'A'),
    ('bb_u_10027', 'L3', '2f880c464bd99225', 1257, 'EXP-C02', 'B'),
    ('bb_u_10051', 'L4', 'b3f25de4e87fd1e5', 351, 'EXP-T01', 'A'),
]
HASH_ROWS = []
for user, lid, prefix, expected_bucket, expected_exp, expected_group in HASH_CASES:
    bucket, digest = hash_bucket(user, lid)
    loc = locate(lid, bucket)
    row = {'user': user, 'layer': lid, 'digest16': digest[:16], 'bucket': bucket, **loc}
    assert digest[:16] == prefix and bucket == expected_bucket
    assert loc['exp_id'] == expected_exp and loc['group_id'] == expected_group
    HASH_ROWS.append(row)
ORTH_USER = 'bb_u_10010'
ORTH_ROWS = []
for lid in LAYERS:
    bucket, digest = hash_bucket(ORTH_USER, lid)
    loc = locate(lid, bucket)
    ORTH_ROWS.append({'user': ORTH_USER, 'layer': lid, 'digest16': digest[:16], 'bucket': bucket, **loc})
assert [r['bucket'] for r in ORTH_ROWS] == [695, 148, 950, 647]
assert [r['exp_id'] for r in ORTH_ROWS] == ['EXP-P01', 'EXP-I01', 'EXP-C02', 'HOLDOUT-L4']

# ============ URL 参数与 Cookie 透传 ============
COOKIE_SECONDS = 30 * 24 * 3600
QA_FORCE_SECONDS = 2 * 3600
MAX_CTX_ENTRIES = 10
MAX_CTX_LEN = 512
MAX_URL_LEN = 1024
BASE_URL = 'https://m.bloombaby.cn/item/BB-1000'
PROD_URL = BASE_URL + '?utm_source=crm&bb_exp=EXP-P01&bb_group=A'
QA_URL = PROD_URL + '&qa_token=QA7'
CTX = '|'.join(sorted(['EXP-P01:B@1201', 'EXP-I01:A@663', 'EXP-C01:A@650']))
assert COOKIE_SECONDS == 2592000 and QA_FORCE_SECONDS == 7200
assert len(PROD_URL) <= MAX_URL_LEN and len(QA_URL) <= MAX_URL_LEN
assert len(CTX) <= MAX_CTX_LEN and CTX.count('|') + 1 <= MAX_CTX_ENTRIES
PARAM_RULES = [
    ('PR-01', '身份优先级', '登录user_id > device_id > anonymous_id；登录后用user_id重算并保持跨端一致', 'user_id最高', '重同步≤2s', '跨端向量一致'),
    ('PR-02', '生产环境强制参数', 'bb_exp/bb_group只作透传诊断，不得覆盖哈希分组', '哈希结果最高', '无TTL', '无token时强制参数被忽略'),
    ('PR-03', 'QA强制参数', 'bb_exp+bb_group+qa_token三件套齐全才可强制分组', '仅QA环境优先', f'{QA_FORCE_SECONDS}s', '事件is_qa=1并剔除生产指标'),
    ('PR-04', '上下文字符串', '格式exp_id:group@bucket，按exp_id字典序竖线连接', '服务端写入最高', f'≤{MAX_CTX_ENTRIES}条/≤{MAX_CTX_LEN}字符', '超长拒绝写入'),
    ('PR-05', 'H5 Cookie', 'bb_exp_ctx一方Cookie；Secure、SameSite=Lax、Path=/、不存PII', '服务端最新值最高', f'Max-Age={COOKIE_SECONDS}s', '30天过期'),
    ('PR-06', 'App/小程序存储', 'storage key=bb_exp_ctx；登录、冷启动、支付回调后与服务端对账', '服务端最新值最高', '30天本地有效', '不一致则重写'),
    ('PR-07', '重定向与分享', '302链保留utm参数；移除qa_token/bb_group强制参数；不把强制参数写进分享链接', '安全规则最高', '即时生效', '分享链接无QA参数'),
]

# ============ 埋点事件与联调 ============
COMMON = ['event_id', 'event_name', 'event_time', 'user_key', 'session_id', 'platform',
          'app_version', 'page_id', 'exp_id', 'layer_id', 'group_id', 'bucket']
EVENT_SCHEMA = OrderedDict([
    ('exp_impression', {'name': '实验曝光', 'required': COMMON + ['exposure_target'],
                         'optional': ['utm_source', 'client_ip_city', 'network_type', 'trace_id']}),
    ('exp_click', {'name': '实验点击', 'required': COMMON + ['target_id'],
                    'optional': ['utm_source', 'network_type', 'trace_id']}),
    ('exp_conversion', {'name': '实验转化', 'required': COMMON + ['order_id', 'order_amount', 'currency', 'conversion_type'],
                         'optional': ['coupon_id', 'payment_type', 'sku_id', 'utm_source', 'trace_id']}),
])
EXPOSURES, CLICKS, CONVERSIONS = 12000, 3600, 540
assert CLICKS * 100 // EXPOSURES == 30 and CONVERSIONS * 100 // CLICKS == 15
assert CONVERSIONS * 1000 // EXPOSURES == 45
assert len(EVENT_SCHEMA['exp_impression']['required']) == 13
assert len(EVENT_SCHEMA['exp_click']['required']) == 13
assert len(EVENT_SCHEMA['exp_conversion']['required']) == 16
EVENT_CASES = [
    ('TC-001', '正例', 'H5曝光字段完整', '接受', '接受'), ('TC-002', '正例', 'App曝光字段完整', '接受', '接受'),
    ('TC-003', '正例', '小程序曝光字段完整', '接受', '接受'), ('TC-004', '正例', '曝光→点击user_key一致', '接受', '接受'),
    ('TC-005', '正例', '点击→转化30分钟内可归因', '接受', '接受'), ('TC-006', '正例', '转化order_id唯一', '接受', '接受'),
    ('TC-007', '正例', '跨端登录后user_key一致', '接受', '接受'), ('TC-008', '正例', 'QA流量is_qa=1', '接受', '接受'),
    ('TC-009', '正例', '控制组group_id=control', '接受', '接受'), ('TC-010', '正例', 'bucket与配置一致', '接受', '接受'),
    ('TC-011', '正例', '跨层正交事件可共存', '接受', '接受'), ('TC-012', '正例', '上下文条数≤10', '接受', '接受'),
    ('TC-101', '反例', '缺exp_id', '拒绝', '拒绝'), ('TC-102', '反例', 'group_id不在实验配置内', '拒绝', '拒绝'),
    ('TC-103', '反例', 'bucket超出0~9999', '拒绝', '拒绝'), ('TC-104', '反例', 'event_time非毫秒时间戳', '拒绝', '拒绝'),
    ('TC-105', '反例', '转化缺order_id', '拒绝', '拒绝'), ('TC-106', '反例', '重复event_id第二条', '去重拒绝', '去重拒绝'),
]
CASE_TYPE = Counter(x[1] for x in EVENT_CASES)
assert CASE_TYPE['正例'] == 12 and CASE_TYPE['反例'] == 6 and len(EVENT_CASES) == 18

# ============ 上线检查单与冲突消解 ============
CHECKLIST = [
    ('实验元信息', '实验ID全局唯一且冻结后不得复用', '阻断', '实验平台Owner', '配置快照', '通过'),
    ('实验元信息', '每个实验有owner、主指标、观察窗和停止时间', '阻断', '实验平台Owner', '实验清单', '通过'),
    ('实验元信息', '配置冻结时间与联调窗口已写入发布日历', '提示', '项目管理', '发布日历', '通过'),
    ('流量分层', '4个层cap合计≤10,000桶', '阻断', '流量管理员', '层规则', '通过'),
    ('流量分层', '同层实验与holdout桶位无重叠', '阻断', '流量管理员', '桶位扫描', '通过'),
    ('流量分层', '每实验组比例合计=100%', '阻断', '流量管理员', '守恒校验', '通过'),
    ('流量分层', '每组桶位宽度为整数且合计=实验桶位', '阻断', '流量管理员', '守恒校验', '通过'),
    ('流量分层', '层cap余量非负且留有余量', '提示', '流量管理员', '层占用表', '通过'),
    ('哈希与身份', '四层salt版本固定为v7并写入配置快照', '阻断', '实验平台Owner', '配置快照', '通过'),
    ('哈希与身份', 'user_id/device_id/anonymous_id优先级写入SDK', '阻断', '客户端工程', 'SDK评审', '通过'),
    ('哈希与身份', '7条分组测试向量全部命中预期组', '阻断', 'QA', '哈希向量表', '通过'),
    ('哈希与身份', '同一user_id跨App/小程序/H5结果一致', '阻断', 'QA', '跨端用例', '通过'),
    ('参数透传', '生产环境强制参数不得覆盖哈希分组', '阻断', '客户端工程', '参数用例', '通过'),
    ('参数透传', 'QA强制参数三件套齐全且2小时过期', '阻断', 'QA', '参数用例', '通过'),
    ('参数透传', 'Cookie/storage上下文条数与长度上限生效', '阻断', '客户端工程', '边界用例', '通过'),
    ('参数透传', '分享与302链路剥离QA强制参数', '提示', '客户端工程', '链接扫描', '通过'),
    ('埋点联调', '曝光/点击/转化必填字段完整率=100%', '阻断', '数据工程', '联调汇总', '通过'),
    ('埋点联调', '事件链路user_key、exp_id、group_id一致', '阻断', '数据工程', '链路抽样', '通过'),
    ('埋点联调', 'QA流量is_qa=1且不进入生产指标', '阻断', '数据工程', '事件审计', '通过'),
    ('埋点联调', '重复event_id按首条保留、后续去重', '阻断', '数据工程', '反例用例', '通过'),
    ('埋点联调', '18条联调用例全部符合预期', '阻断', 'QA', '联调用例', '通过'),
    ('发布治理', '上线前生成配置快照与回滚上一版指针', '阻断', '实验平台Owner', '快照编号', '通过'),
    ('发布治理', '上线后24h只做配置审计，不做效果显著性结论', '提示', '数据分析', '审计排程', '通过'),
    ('发布治理', '配置类告警接收人覆盖实验平台/客户端/数据工程', '提示', '项目管理', '告警名单', '通过'),
]
CHECK_COUNTER = Counter(x[0] for x in CHECKLIST)
SEVERITY = Counter(x[2] for x in CHECKLIST)
assert len(CHECKLIST) == 24 and all(x[5] == '通过' for x in CHECKLIST)
assert SEVERITY['阻断'] == 19 and SEVERITY['提示'] == 5
assert sum(CHECK_COUNTER.values()) == 24

CF01_PROP = (1200, 1599)
CF01_OVER_P01 = overlap(CF01_PROP, (EXP['EXP-P01']['start'], EXP['EXP-P01']['end']))
CF01_OVER_P02 = overlap(CF01_PROP, (EXP['EXP-P02']['start'], EXP['EXP-P02']['end']))
CF01_OVER = CF01_OVER_P01 + CF01_OVER_P02
CF01_ALT = (2950, 3349)
assert (CF01_OVER_P01, CF01_OVER_P02, CF01_OVER) == (200, 200, 400)
assert CF01_ALT[1] - CF01_ALT[0] + 1 == CF01_PROP[1] - CF01_PROP[0] + 1 and CF01_ALT[1] < LAYERS['L1']['cap']
assert overlap(CF01_ALT, (EXP['EXP-P01']['start'], EXP['EXP-P01']['end'])) == 0
assert overlap(CF01_ALT, (EXP['EXP-P02']['start'], EXP['EXP-P02']['end'])) == 0
assert overlap(CF01_ALT, (LAYER_STATS['L1']['holdout'][1], LAYER_STATS['L1']['holdout'][2])) == 0
CF02_OVERLAP_UV = int(EXP['EXP-P01']['uv'] * EXP['EXP-T01']['traffic_pct'] / 100)
assert CF02_OVERLAP_UV == 3360
CONFLICTS = [
    ('CF-01', '拟新增EXP-P03申请L1桶位1200~1599', f'与EXP-P01重叠{CF01_OVER_P01}桶、与EXP-P02重叠{CF01_OVER_P02}桶，共{CF01_OVER}桶',
     f'拒绝原申请；改用L1余量桶位{CF01_ALT[0]}~{CF01_ALT[1]}（{CF01_ALT[1] - CF01_ALT[0] + 1}桶）或重新申请', '已消解'),
    ('CF-02', '拟把EXP-T01扩展到商详首屏', f'与EXP-P01同 surface；按独立层期望重叠{CF02_OVERLAP_UV:,} UV/日，超过1,000 UV/日评审阈值',
     '不得同期独立上线；须改2×2联合设计或错峰，当前T01仅保留搜索结果页', '已消解'),
    ('CF-03', 'EXP-I01与EXP-I02同属L2', '桶位0~999与1000~1749相邻不重叠，重叠0桶', '允许并行；层内互斥成立', '通过'),
    ('CF-04', '生产URL携带bb_group=A但无qa_token', '违反PR-02，可能把调试链接误当生产分流', '忽略强制参数；事件记录hash_group为准', '通过'),
    ('CF-05', '草稿实验复用EXP-P01编号', '实验ID不唯一，曝光归因会串组', '拒绝提交；新实验必须新ID', '已消解'),
    ('CF-06', '拟在实验中途更换L1 salt', '同一用户桶位会漂移，破坏跨端稳定分组', '禁止中途改salt；新算法必须新实验ID', '已消解'),
]


def fill(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv(ws, title, rows):
    fill(ws, title, ['项目', '内容'], rows, [24, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)


# ============ 附件01 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '实验批次口径'
kv(ws, f'{BRAND} · {BATCH} · 配置口径', [
    ('品牌', BRAND), ('实验批次', BATCH), ('配置冻结', FREEZE_AT), ('联调窗口', DEBUG_WINDOW),
    ('计划上线', LAUNCH_AT), ('首期观察窗', f'2025-12-01~2025-12-14，共{PHASE_DAYS}天'),
    ('承接端', 'App+小程序+H5；PC不进入本期实验'),
    ('合格日UV', f'{TOTAL_DAILY_UV:,}'), ('任务边界', '只做实验启动前平台配置、分流、透传、埋点与上线检查；不做实验效果显著性检验'),
])
ws = wb.create_sheet('渠道UV')
fill(ws, '合格日UV分端结构', ['端', 'UV', '占比'], [(n, f'{v:,}', f'{v / TOTAL_DAILY_UV * 100:.1f}%') for n, v in PLATFORMS] + [('合计', f'{TOTAL_DAILY_UV:,}', '100.0%')], [18, 14, 12])
ws = wb.create_sheet('流量层规则')
fill(ws, '正交流量层与cap规则', ['层ID', '层名', 'salt', 'cap桶位', 'cap比例', '名义cap UV/日', '层scope', '互斥/正交规则'],
     [(lid, x['name'], x['salt'], x['cap'], f'{pct_layer(x["cap"])}%', f'{LAYER_STATS[lid]["cap_uv"]:,}', x['scope'],
       '同层桶位不得重叠；不同层独立salt，可正交共存') for lid, x in LAYERS.items()] +
     [('合计', '-', '-', CAP_TOTAL, f'{pct_layer(CAP_TOTAL)}%', f'{CAP_TOTAL_UV:,}', '名义cap合计，不代表互斥用户拆分', 'cap合计≤10,000桶')],
     [8, 14, 22, 10, 10, 15, 44, 48])
ws = wb.create_sheet('实验清单')
fill(ws, '并行实验清单（7个）', ['实验ID', '实验名', '层', 'owner', 'surface', '主指标', '桶位范围', '桶位', '流量比例', '预期曝光UV/日'],
     [(e['id'], e['name'], e['layer'], e['owner'], e['surface'], e['metric'], f'{e["start"]}~{e["end"]}', e['buckets'], f'{e["traffic_pct"]}%', f'{e["uv"]:,}') for e in EXPERIMENTS],
     [11, 24, 7, 14, 20, 20, 14, 8, 10, 16])
save(wb, ATT, '附件01_实验组合与流量分层规则.xlsx')

# ============ 附件02 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '桶位分配'
rows = []
for lid, st in LAYER_STATS.items():
    for e in st['experiments']:
        rows.append((lid, e['id'], e['name'], f'{e["start"]}~{e["end"]}', e['buckets'], f'{e["traffic_pct"]}%', f'{e["uv"]:,}'))
    h = st['holdout']
    rows.append((lid, h[0], '层内空白预留', f'{h[1]}~{h[2]}', h[3], f'{pct_layer(h[3])}%', f'{h[4]:,}'))
    rows.append((lid, 'cap余量', '未分配但保留在层cap内', f'{st["used"]}~{LAYERS[lid]["cap"] - 1}', st['headroom'], f'{pct_layer(st["headroom"])}%', f'{st["headroom_uv"]:,}'))
fill(ws, '层内桶位分配与互斥校验', ['层', '对象', '说明', '桶位范围', '桶位数', '占总桶位', '预期UV/日'], rows, [7, 13, 28, 14, 9, 11, 14])
ws = wb.create_sheet('实验分组比例')
gr = []
for e in EXPERIMENTS:
    for g in GROUPS[e['id']]:
        gr.append((e['id'], e['name'], g['group_id'], g['group_name'], f'{g["pct"]}%', f'{g["pos_start"]}~{g["pos_end"]}', g['width'], f'{g["uv"]:,}'))
fill(ws, '每实验分流比例守恒校验', ['实验ID', '实验名', '组ID', '组名', '比例', '相对位置', '位置桶位', '预期UV/日'], gr, [11, 24, 9, 14, 8, 14, 10, 14])
ws = wb.create_sheet('哈希算法规则')
kv(ws, '分流哈希一致性规则', [
    ('canonical user key', '登录user_id > device_id > anonymous_id；登录后以user_id为唯一权威键'),
    ('hash_input', 'layer_salt + ":" + canonical_user_key；四层salt分别为layer-structure/incentive/checkout/trust-v7'),
    ('bucket算法', 'SHA256十六进制摘要前12位转整数，对10,000取模；算法与salt在实验期内冻结'),
    ('组内定位', '先按层内桶位范围确定实验，再用bucket-start得到相对位置，按组宽度顺序落入control/A/B'),
    ('跨端一致性', '同一user_id在App/小程序/H5使用同一salt与算法，结果必须一致；设备匿名ID不得覆盖登录ID'),
    ('正交性', '不同层salt不同，同一用户可同时进入多个层各一个实验；同层只能进入一个实验或holdout'),
])
ws = wb.create_sheet('哈希测试向量')
fill(ws, '跨端稳定分组测试向量', ['用户key', '层', 'SHA256前16位', 'bucket', '命中对象', '组ID', '组名', '相对位置'],
     [(r['user'], r['layer'], r['digest16'], r['bucket'], r['exp_id'], r['group_id'], r['group_name'], r['pos']) for r in HASH_ROWS],
     [14, 7, 20, 9, 13, 9, 14, 10])
ws = wb.create_sheet('正交性示例')
fill(ws, f'{ORTH_USER} 四层正交示例', ['用户key', '层', 'SHA256前16位', 'bucket', '命中对象', '组ID', '组名'],
     [(r['user'], r['layer'], r['digest16'], r['bucket'], r['exp_id'], r['group_id'], r['group_name']) for r in ORTH_ROWS],
     [14, 7, 20, 9, 15, 9, 16])
save(wb, ATT, '附件02_分流比例与哈希分组规则.xlsx')

# ============ 附件03 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '参数与Cookie规则'
fill(ws, 'URL参数与Cookie透传规则', ['规则ID', '对象', '规则', '优先级', 'TTL/上限', '校验口径'], PARAM_RULES, [9, 18, 70, 20, 24, 28])
ws = wb.create_sheet('参数映射')
fill(ws, 'URL/Cookie/storage/埋点字段映射', ['载体', '键/字段', '写入方', '读取方', '生产是否可改分组', '说明'], [
    ('URL query', 'bb_exp', 'QA/诊断工具', '实验SDK', '否', '无qa_token时仅记录诊断值'),
    ('URL query', 'bb_group', 'QA/诊断工具', '实验SDK', '否', '生产环境不得覆盖hash_group'),
    ('URL query', 'qa_token', 'QA平台', '实验SDK', 'QA环境是', '与bb_exp/bb_group三件套齐全才生效'),
    ('Cookie/storage', 'bb_exp_ctx', '服务端/实验SDK', '客户端+埋点SDK', '否', '只保存哈希分组上下文，不存PII'),
    ('埋点字段', 'exp_id/group_id/bucket', '埋点SDK', '数据工程', '否', '必须与bb_exp_ctx或服务端结果一致'),
    ('埋点字段', 'is_qa/forced_by', '实验SDK', '数据工程', 'QA环境是', 'QA流量剔除生产指标'),
], [16, 22, 20, 20, 18, 54])
ws = wb.create_sheet('透传用例')
fill(ws, 'URL参数与Cookie联调用例', ['用例', '输入/上下文', '预期行为', '关键数字', '判定'], [
    ('PC-01', PROD_URL, '无qa_token，bb_group=A被忽略；bb_u_10023仍按L1 bucket1201进EXP-P01/B', f'URL长度{len(PROD_URL)}字符≤{MAX_URL_LEN}', '通过'),
    ('PC-02', QA_URL, 'QA三件套齐全；可强制A组2小时，事件is_qa=1并剔除生产指标', f'TTL={QA_FORCE_SECONDS}s；URL长度{len(QA_URL)}字符', '通过'),
    ('PC-03', CTX, '上下文按exp_id字典序连接；服务端写入优先级最高', f'{CTX.count("|") + 1}条/{len(CTX)}字符，上限{MAX_CTX_ENTRIES}条/{MAX_CTX_LEN}字符', '通过'),
    ('PC-04', '登录前anonymous_id→登录后bb_u_10010', '登录后用user_id重算并覆盖匿名上下文；跨端一致', '重同步≤2s', '通过'),
    ('PC-05', '302分享链含utm_source与qa_token', '保留utm_source，剥离qa_token/bb_group强制参数', '分享链接QA参数=0', '通过'),
], [9, 78, 66, 34, 9])
ws = wb.create_sheet('优先级矩阵')
fill(ws, '身份与参数优先级矩阵', ['场景', '第一优先级', '第二优先级', '第三优先级', '冲突处理'], [
    ('未登录H5', 'device_id', 'anonymous_id', '-', '不得使用URL强制参数覆盖'),
    ('登录后跨端', 'user_id', 'device_id', 'anonymous_id', 'user_id结果覆盖匿名上下文'),
    ('QA联调', '有效qa_token三件套', 'user_id哈希', 'cookie上下文', '强制仅2小时且is_qa=1'),
    ('生产回流/分享', 'user_id哈希', '服务端上下文', 'cookie上下文', '剥离QA强制参数'),
], [20, 28, 24, 24, 52])
save(wb, ATT, '附件03_URL参数与Cookie透传规则.xlsx')

# ============ 附件04 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '事件字典'
fill(ws, '实验埋点事件字典', ['事件名', '中文名', '必填字段数', '选填字段数', '必填字段', '选填字段', '入库校验'],
     [(eid, x['name'], len(x['required']), len(x['optional']), '、'.join(x['required']), '、'.join(x['optional']),
       '必填缺失/类型错误/枚举非法即拒绝') for eid, x in EVENT_SCHEMA.items()], [18, 12, 11, 11, 90, 54, 34])
ws = wb.create_sheet('字段标准')
fill(ws, '核心字段标准', ['字段', '类型', '口径', '示例'], [
    ('event_id', 'string', '端侧UUID；同事件重试不得变化', 'evt_8f3a_x1'), ('event_time', 'int64', '毫秒时间戳', '1733011200000'),
    ('user_key', 'string', 'canonical user key', 'bb_u_10023'), ('session_id', 'string', '单端会话ID', 's_20251201_001'),
    ('platform', 'enum', 'App/mini_program/H5', 'App'), ('exp_id', 'enum', '必须在已冻结实验清单内', 'EXP-P01'),
    ('layer_id', 'enum', 'L1/L2/L3/L4', 'L1'), ('group_id', 'enum', 'control/A/B或holdout', 'B'),
    ('bucket', 'int', '0~9999整数，且与hash计算一致', '1201'), ('order_id', 'string', '转化事件必填且全局唯一', 'BB202512010001'),
    ('order_amount', 'decimal', '支付金额，币种字段必填', '189.00'), ('conversion_type', 'enum', 'paid_order为转化主口径', 'paid_order'),
], [18, 12, 60, 24])
ws = wb.create_sheet('联调汇总')
fill(ws, '埋点联调漏斗与质量汇总', ['项目', '数值', '计算/口径', '判定'], [
    ('曝光事件', f'{EXPOSURES:,}', '三端联调样本合计', '通过'), ('点击事件', f'{CLICKS:,}', f'{CLICKS:,}/{EXPOSURES:,}=30.0%', '通过'),
    ('转化事件', f'{CONVERSIONS:,}', f'{CONVERSIONS:,}/{CLICKS:,}=15.0%；{CONVERSIONS:,}/{EXPOSURES:,}=4.5%', '通过'),
    ('必填字段完整率', '100.0%', '曝光12,000/12,000；点击3,600/3,600；转化540/540', '通过'),
    ('event_id唯一率', '100.0%', '首条保留，重复反例被去重拒绝', '通过'),
    ('联调用例', '18/18通过', '正例12条接受+反例6条按预期拒绝/去重', '通过'),
], [24, 18, 76, 10])
ws = wb.create_sheet('联调用例')
fill(ws, '埋点联调用例（18条）', ['用例ID', '类型', '场景', '预期', '实际', '判定'], [x + ('通过',) for x in EVENT_CASES], [10, 8, 54, 14, 14, 8])
save(wb, ATT, '附件04_埋点事件字典与联调用例.xlsx')

# ============ 附件05 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '上线检查单'
fill(ws, '配置上线前检查单（24项）', ['类别', '检查项', '级别', '责任人', '证据', '状态'], CHECKLIST, [14, 62, 8, 16, 18, 8])
ws = wb.create_sheet('检查单汇总')
fill(ws, '上线检查单汇总', ['维度', '数量', '通过', '说明'],
     [('总检查项', len(CHECKLIST), len(CHECKLIST), '24/24通过')] +
     [(k, v, v, f'{k}类别全部通过') for k, v in sorted(CHECK_COUNTER.items())] +
     [('阻断项', SEVERITY['阻断'], SEVERITY['阻断'], f'阻断项{SEVERITY["阻断"]}/{SEVERITY["阻断"]}通过'), ('提示项', SEVERITY['提示'], SEVERITY['提示'], f'提示项{SEVERITY["提示"]}/{SEVERITY["提示"]}通过')],
     [18, 10, 10, 42])
ws = wb.create_sheet('冲突消解判例')
fill(ws, '冲突实验消解判例（6例）', ['判例ID', '冲突输入', '定量/定性判断', '消解规则', '最终状态'], CONFLICTS, [9, 46, 58, 62, 10])
ws = wb.create_sheet('配置审计边界')
kv(ws, '上线后24小时配置审计边界（非效果检验）', [
    ('审计对象', '桶位命中、跨端一致性、参数透传、埋点完整率、QA流量剔除、配置版本一致性'),
    ('禁止越界', '上线后24小时不得输出实验效果显著性结论；不计算p值、不以转化差异做扩量决策'),
    ('配置回滚条件', '分组漂移、强制参数泄露、必填字段缺失、event_id重复失控、配置版本不一致任一发生即回滚到上一快照'),
    ('快照要求', '配置冻结后生成只读快照；任何变更必须新版本号+审批+重新跑18条联调用例'),
])
save(wb, ATT, '附件05_上线检查单与冲突消解判例.xlsx')

# ============ 交付物 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '配置总览'
kv(ws, f'{BRAND} · {BATCH}平台配置与校验方案', [
    ('配置结论', 'GO：流量分层、分流守恒、哈希一致性、参数透传、埋点联调与上线检查全部通过'),
    ('并行实验', f'{len(EXPERIMENTS)}个实验/4个正交流量层；实验名义曝光{EXPERIMENT_EXPOSURE_UV:,} UV/日'),
    ('流量cap', f'四层cap合计{CAP_TOTAL:,}桶={pct_layer(CAP_TOTAL)}%，名义cap UV {CAP_TOTAL_UV:,}/日；cap合计≤10,000桶'),
    ('层内互斥', '同层实验桶位相邻不重叠；层内空白预留作为holdout；不同层独立salt正交'),
    ('上线边界', '本方案是启动前配置与校验口径，不包含实验效果显著性检验'),
    ('时间', f'冻结{FREEZE_AT}；联调{DEBUG_WINDOW}；上线{LAUNCH_AT}；首期{PHASE_DAYS}天至{PHASE_END}'),
])
ws = wb.create_sheet('流量分层与互斥')
fill(ws, '流量层cap、占用与余量', ['层', '层名', 'cap桶位/比例', '实验桶位', 'holdout桶位', '已用/占比', 'cap余量', '互斥判定'],
     [(lid, x['name'], f'{x["cap"]:,}/{pct_layer(x["cap"])}%', sum(e['buckets'] for e in LAYER_STATS[lid]['experiments']),
       LAYER_STATS[lid]['holdout'][3], f'{LAYER_STATS[lid]["used"]:,}/{LAYER_STATS[lid]["cap_usage_pct"]}%',
       LAYER_STATS[lid]['headroom'], '通过：桶位无重叠') for lid, x in LAYERS.items()],
     [7, 14, 18, 11, 12, 18, 10, 28])
ws = wb.create_sheet('分流守恒与哈希')
fill(ws, '实验分组守恒明细', ['实验ID', '桶位范围', '实验UV/日', '组ID', '比例', '位置范围', '位置桶位', '组UV/日', '守恒判定'],
     [(e['id'], f'{e["start"]}~{e["end"]}', f'{e["uv"]:,}', g['group_id'], f'{g["pct"]}%', f'{g["pos_start"]}~{g["pos_end"]}', g['width'], f'{g["uv"]:,}', '通过')
      for e in EXPERIMENTS for g in GROUPS[e['id']]], [11, 14, 13, 9, 8, 14, 10, 12, 12])
ws = wb.create_sheet('哈希测试向量')
fill(ws, '哈希一致性与正交性验证', ['用户key', '层', 'digest前16位', 'bucket', '命中对象', '组ID', '组名', '判定'],
     [(r['user'], r['layer'], r['digest16'], r['bucket'], r['exp_id'], r['group_id'], r['group_name'], '通过') for r in HASH_ROWS] +
     [(r['user'], r['layer'], r['digest16'], r['bucket'], r['exp_id'], r['group_id'], r['group_name'], '正交示例') for r in ORTH_ROWS],
     [14, 7, 20, 9, 14, 9, 15, 11])
ws = wb.create_sheet('参数透传配置')
fill(ws, 'URL参数与Cookie透传配置结论', ['规则ID', '对象', '配置结论', '关键上限/TTL', '验证结果'],
     [(rid, obj, rule, limit, '通过') for rid, obj, rule, _, limit, _ in PARAM_RULES], [9, 18, 82, 26, 10])
ws = wb.create_sheet('埋点校验方案')
fill(ws, '埋点事件字段完整性与链路口径', ['事件', '必填字段数', '选填字段数', '核心追加字段', '联调样本', '完整性判定'],
     [('exp_impression', 13, 4, 'exposure_target', f'{EXPOSURES:,}', '100%通过'),
      ('exp_click', 13, 3, 'target_id', f'{CLICKS:,}', '100%通过'),
      ('exp_conversion', 16, 5, 'order_id/order_amount/currency/conversion_type', f'{CONVERSIONS:,}', '100%通过')],
     [18, 12, 12, 48, 14, 16])
ws = wb.create_sheet('联调用例判定')
fill(ws, '联调用例判定汇总', ['类型', '条数', '预期', '实际', '判定'],
     [('正例', CASE_TYPE['正例'], '接受', '接受', '12/12通过'), ('反例', CASE_TYPE['反例'], '拒绝或去重', '拒绝或去重', '6/6通过'), ('合计', len(EVENT_CASES), '全部符合预期', '全部符合预期', '18/18通过')],
     [12, 10, 22, 22, 16])
ws = wb.create_sheet('上线检查单')
fill(ws, '配置上线前检查单结论', ['类别', '检查项', '级别', '责任人', '状态'], [(a, b, c, d, f) for a, b, c, d, _, f in CHECKLIST], [14, 66, 8, 16, 8])
ws = wb.create_sheet('冲突消解判例')
fill(ws, '冲突实验消解判例与最终配置边界', ['判例ID', '冲突输入', '定量/定性判断', '消解规则', '最终状态'], CONFLICTS, [9, 46, 58, 62, 10])
save(wb, DEL, '棉朵BloomBaby转化实验平台配置与校验方案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('meta', {'brand': BRAND, 'batch': BATCH, 'freeze_at': FREEZE_AT, 'debug_window': DEBUG_WINDOW,
               'launch_at': LAUNCH_AT, 'phase_end': PHASE_END, 'phase_days': PHASE_DAYS,
               'scope': '实验启动前平台配置与校验；不含效果显著性检验'}),
    ('traffic', OrderedDict([
        ('total_daily_uv', TOTAL_DAILY_UV), ('platform_uv', dict(PLATFORMS)),
        ('bucket_count', BUCKETS), ('cap_total_buckets', CAP_TOTAL), ('cap_total_pct', pct_layer(CAP_TOTAL)),
        ('cap_total_uv', CAP_TOTAL_UV), ('experiment_exposure_uv', EXPERIMENT_EXPOSURE_UV),
        ('holdout_uv', HOLDOUT_UV),
        ('layers', {lid: {'cap': LAYERS[lid]['cap'], 'cap_uv': LAYER_STATS[lid]['cap_uv'],
                            'used': LAYER_STATS[lid]['used'], 'used_uv': LAYER_STATS[lid]['used_uv'],
                            'headroom': LAYER_STATS[lid]['headroom'], 'cap_usage_pct': LAYER_STATS[lid]['cap_usage_pct']}
                     for lid in LAYERS}),
    ])),
    ('experiments', {e['id']: {'name': e['name'], 'layer': e['layer'], 'range': [e['start'], e['end']],
                                 'buckets': e['buckets'], 'traffic_pct': e['traffic_pct'], 'uv': e['uv'],
                                 'groups': {g['group_id']: {'pct': g['pct'], 'width': g['width'], 'uv': g['uv'],
                                                             'pos_range': [g['pos_start'], g['pos_end']]}
                                             for g in GROUPS[e['id']]}} for e in EXPERIMENTS}),
    ('hash', {'algorithm': 'SHA256前12位转整数 mod 10000；layer_salt:canonical_user_key',
               'vectors': HASH_ROWS, 'orthogonal_user': ORTH_USER, 'orthogonal_rows': ORTH_ROWS}),
    ('params', {'cookie_seconds': COOKIE_SECONDS, 'qa_force_seconds': QA_FORCE_SECONDS,
                 'max_ctx_entries': MAX_CTX_ENTRIES, 'max_ctx_len': MAX_CTX_LEN, 'max_url_len': MAX_URL_LEN,
                 'prod_url_len': len(PROD_URL), 'qa_url_len': len(QA_URL), 'ctx': CTX, 'ctx_len': len(CTX)}),
    ('events', {'schema_counts': {k: {'required': len(v['required']), 'optional': len(v['optional'])} for k, v in EVENT_SCHEMA.items()},
                 'exposures': EXPOSURES, 'clicks': CLICKS, 'conversions': CONVERSIONS,
                 'click_rate_pct': round(CLICKS / EXPOSURES * 100, 1),
                 'click_to_conversion_pct': round(CONVERSIONS / CLICKS * 100, 1),
                 'exposure_to_conversion_pct': round(CONVERSIONS / EXPOSURES * 100, 1),
                 'case_total': len(EVENT_CASES), 'case_positive': CASE_TYPE['正例'], 'case_negative': CASE_TYPE['反例']}),
    ('checklist', {'total': len(CHECKLIST), 'passed': len(CHECKLIST), 'by_category': dict(CHECK_COUNTER),
                    'blocking': SEVERITY['阻断'], 'warning': SEVERITY['提示']}),
    ('conflicts', {'cf01_overlap_p01': CF01_OVER_P01, 'cf01_overlap_p02': CF01_OVER_P02,
                    'cf01_overlap_total': CF01_OVER, 'cf01_alternative_range': list(CF01_ALT),
                    'cf02_expected_overlap_uv': CF02_OVERLAP_UV, 'case_count': len(CONFLICTS)}),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; experiment_uv', EXPERIMENT_EXPOSURE_UV, 'cap_uv', CAP_TOTAL_UV, 'cases', len(EVENT_CASES))
