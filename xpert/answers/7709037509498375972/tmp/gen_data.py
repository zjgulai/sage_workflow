#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037509498375972 发布门店排班计划（P2 meta_hit=false）
场景：棉朵BloomBaby 北美3合作店（LA-P01 洛杉矶 PST / NY-P01 纽约 EST / SEA-P01 西雅图 PST）
24名员工 × 7天（2025-12-22~12-28 圣诞周）= 63个店日班次槽，USD 口径（汇率基准 USD/CNY=7.10）。
核心核查：
1) Fair Workweek 14天提前预告校验（跨PST/EST/UTC/BJT精确时间转换，识别SEA-P01迟发违规与LA-P01跨时区边界合规）；
2) 发布后临时变更（CHG-01~10）与v1.0迟发触发的 Predictability Pay（USD核算、E1~E4豁免及反豁免判例）；
3) Clopening（收晚班接次日早班<10h休息）红线拦截与书面同意津贴（含10.0h精确合规边界）；
4) 跨时区多语种推送（en-US/es-US/zh-CN）与48h/24h签收回执闭环及放行门禁裁决。
与姊妹题差异化：T5为国内2直营店常态周CNY；T8为国内直营店双12前夜14h突发紧急重发；本题聚焦北美3合作店跨时区Fair Workweek法定预告与罚薪合规。
"""
import json
import os
import sys
from datetime import datetime, timedelta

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

TID = '7709037509498375972'
FX_USD_CNY = 7.10
AUDIT_CHECKPOINT_UTC = datetime(2025, 12, 22, 2, 0)  # 2025-12-21 18:00 PST / 21:00 EST / 2025-12-22 10:00 BJT
WEEK_DAYS = [
    ('2025-12-22', '周一', '常规峰值'),
    ('2025-12-23', '周二', '节前高峰'),
    ('2025-12-24', '周三', '平安夜(提前闭店)'),
    ('2025-12-25', '周四', '圣诞节(缩短营业)'),
    ('2025-12-26', '周五', '拆礼日(早开大促)'),
    ('2025-12-27', '周六', '周末高峰'),
    ('2025-12-28', '周日', '周日收官'),
]
SHIFTS = ['S1', 'S2', 'S3']
SHIFT_NAME = {'S1': '早班', 'S2': '中班', 'S3': '晚班'}

# ============================================================
# 1. 门店配置与跨时区发布锚点
# ============================================================
STORES = [
    dict(
        store='LA-P01',
        name='棉朵BloomBaby 洛杉矶合作店',
        city='Los Angeles, CA',
        tz='PST',
        utc_offset=-8,
        cutoff_local='2025-12-08 17:00',
        publish_v1_local='2025-12-08 16:55',
        note='当地时间12-08 16:55发布（折合北京时间12-09 08:55），未超17:00 PST红线',
    ),
    dict(
        store='NY-P01',
        name='棉朵BloomBaby 纽约合作店',
        city='New York, NY',
        tz='EST',
        utc_offset=-5,
        cutoff_local='2025-12-08 17:00',
        publish_v1_local='2025-12-08 16:40',
        note='当地时间12-08 16:40发布（提前20分钟），折合北京时间12-09 05:40',
    ),
    dict(
        store='SEA-P01',
        name='棉朵BloomBaby 西雅图合作店',
        city='Seattle, WA',
        tz='PST',
        utc_offset=-8,
        cutoff_local='2025-12-08 17:00',
        publish_v1_local='2025-12-10 09:30',
        note='当地时间12-10 09:30发布，较12-08 17:00 PST迟发40.5小时；12-22/12-23班次预告不足14天',
    ),
]
STORE_MAP = {s['store']: s for s in STORES}


def parse_dt(s):
    return datetime.strptime(s, '%Y-%m-%d %H:%M')


def to_utc(dt_local, store_id):
    return dt_local - timedelta(hours=STORE_MAP[store_id]['utc_offset'])


def to_bjt(dt_utc):
    return dt_utc + timedelta(hours=8)


def fmt_dt(dt):
    return dt.strftime('%Y-%m-%d %H:%M')


def shift_times(date_str, shift_code):
    """按日期类型与班次返回 (开始HH:MM, 结束HH:MM, 计薪工时h)。"""
    if date_str == '2025-12-24':
        m = {'S1': ('07:30', '13:30', 6.0), 'S2': ('12:00', '18:00', 6.0), 'S3': ('15:00', '21:00', 6.0)}
    elif date_str == '2025-12-25':
        m = {'S1': ('09:00', '14:00', 5.0), 'S2': ('12:00', '17:00', 5.0), 'S3': ('16:00', '21:00', 5.0)}
    elif date_str == '2025-12-26':
        m = {'S1': ('07:00', '13:00', 6.0), 'S2': ('12:30', '18:30', 6.0), 'S3': ('16:00', '22:00', 6.0)}
    else:
        m = {'S1': ('07:30', '13:30', 6.0), 'S2': ('12:30', '18:30', 6.0), 'S3': ('16:00', '22:00', 6.0)}
    return m[shift_code]


def hours_between(t1, t2):
    return round((t2 - t1).total_seconds() / 3600.0, 2)


# ============================================================
# 2. 24名员工档案（每店8人，含时薪USD、母语、渠道、Clopening同意状态）
# ============================================================
EMPLOYEES = [
    # LA-P01 (PST)
    dict(emp='E01', store='LA-P01', name='Mia Chen', role='资深育儿顾问', emp_type='全职', rate=28.00, lang='zh-CN', ch='App+SMS', clop_consent='是', consent_id='CLOP-LA-01', gfe_max=36),
    dict(emp='E02', store='LA-P01', name='Carlos Rivera', role='门店导购', emp_type='全职', rate=24.00, lang='es-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E03', store='LA-P01', name='Hannah Brooks', role='资深育儿顾问', emp_type='全职', rate=27.00, lang='en-US', ch='App+Email', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E04', store='LA-P01', name='Sofia Gomez', role='收银专员', emp_type='全职', rate=22.00, lang='es-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=32),
    dict(emp='E05', store='LA-P01', name='Tyler Reed', role='兼职导购', emp_type='兼职', rate=20.00, lang='en-US', ch='SMS+Email', clop_consent='否', consent_id='', gfe_max=30),
    dict(emp='E06', store='LA-P01', name='Elena Morales', role='理货补货员', emp_type='全职', rate=23.00, lang='es-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E07', store='LA-P01', name='Mateo Diaz', role='门店导购', emp_type='兼职', rate=21.00, lang='es-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=28),
    dict(emp='E08', store='LA-P01', name='Chloe Lin', role='兼职导购', emp_type='兼职', rate=22.00, lang='zh-CN', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=28),
    # NY-P01 (EST)
    dict(emp='E09', store='NY-P01', name='Rachel Vance', role='资深育儿顾问', emp_type='全职', rate=30.00, lang='en-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E10', store='NY-P01', name='David Kim', role='资深育儿顾问', emp_type='全职', rate=28.00, lang='en-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E11', store='NY-P01', name='Carmen Ortiz', role='门店导购', emp_type='全职', rate=25.00, lang='es-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E12', store='NY-P01', name='Liam Patel', role='收银专员', emp_type='全职', rate=24.00, lang='en-US', ch='App+Email', clop_consent='否', consent_id='', gfe_max=32),
    dict(emp='E13', store='NY-P01', name='Grace Wu', role='门店导购', emp_type='兼职', rate=23.00, lang='zh-CN', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=28),
    dict(emp='E14', store='NY-P01', name='Diego Morales', role='理货补货员', emp_type='全职', rate=25.00, lang='es-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E15', store='NY-P01', name='Olivia Brown', role='兼职导购', emp_type='兼职', rate=23.00, lang='en-US', ch='SMS+Email', clop_consent='否', consent_id='', gfe_max=28),
    dict(emp='E16', store='NY-P01', name='Ethan Zhang', role='兼职导购', emp_type='兼职', rate=24.00, lang='zh-CN', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=28),
    # SEA-P01 (PST)
    dict(emp='E17', store='SEA-P01', name='Noah Evans', role='资深育儿顾问', emp_type='全职', rate=28.00, lang='en-US', ch='App+SMS', clop_consent='是', consent_id='CLOP-SEA-01', gfe_max=36),
    dict(emp='E18', store='SEA-P01', name='Lucia Sanchez', role='门店导购', emp_type='全职', rate=24.00, lang='es-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E19', store='SEA-P01', name='Kevin Park', role='资深育儿顾问', emp_type='全职', rate=26.00, lang='en-US', ch='App+Email', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E20', store='SEA-P01', name='Maya Patel', role='收银专员', emp_type='全职', rate=23.00, lang='en-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=32),
    dict(emp='E21', store='SEA-P01', name='Jason Wu', role='理货补货员', emp_type='全职', rate=25.00, lang='zh-CN', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=36),
    dict(emp='E22', store='SEA-P01', name='Isabella Cruz', role='兼职导购', emp_type='兼职', rate=22.00, lang='es-US', ch='SMS+Email', clop_consent='否', consent_id='', gfe_max=28),
    dict(emp='E23', store='SEA-P01', name='Ryan Foster', role='门店导购', emp_type='兼职', rate=22.00, lang='en-US', ch='App+SMS', clop_consent='否', consent_id='', gfe_max=28),
    dict(emp='E24', store='SEA-P01', name='Sophie Chen', role='兼职导购', emp_type='兼职', rate=23.00, lang='zh-CN', ch='App+Email', clop_consent='否', consent_id='', gfe_max=28),
]
EMP_MAP = {e['emp']: e for e in EMPLOYEES}

# ============================================================
# 3. 63个店日班次槽需求与 v1.0 初始排班分配
# ============================================================
DAY_DEMAND = {
    '2025-12-22': {'S1': 1, 'S2': 2, 'S3': 2},
    '2025-12-23': {'S1': 2, 'S2': 2, 'S3': 2},
    '2025-12-24': {'S1': 2, 'S2': 2, 'S3': 1},
    '2025-12-25': {'S1': 1, 'S2': 1, 'S3': 1},
    '2025-12-26': {'S1': 2, 'S2': 2, 'S3': 2},
    '2025-12-27': {'S1': 2, 'S2': 2, 'S3': 2},
    '2025-12-28': {'S1': 1, 'S2': 2, 'S3': 1},
}

# v1.0 排班明细（每条为门店、日期、班次、员工列表）
V1_PLAN = {
    'LA-P01': {
        '2025-12-22': {'S1': ['E03'], 'S2': ['E04', 'E06'], 'S3': ['E01', 'E07']},
        '2025-12-23': {'S1': ['E01', 'E03'], 'S2': ['E04', 'E06'], 'S3': ['E07', 'E08']},
        '2025-12-24': {'S1': ['E01', 'E03'], 'S2': ['E02', 'E06'], 'S3': ['E07']},
        '2025-12-25': {'S1': ['E05'], 'S2': ['E08'], 'S3': ['E03']},
        '2025-12-26': {'S1': ['E01', 'E03'], 'S2': ['E02', 'E05'], 'S3': ['E04', 'E08']},
        '2025-12-27': {'S1': ['E01', 'E06'], 'S2': ['E02'], 'S3': ['E04', 'E07']},  # S2缺1人由CHG-06开放认领补齐
        '2025-12-28': {'S1': ['E02'], 'S2': ['E05', 'E08'], 'S3': ['E06']},
    },
    'NY-P01': {
        '2025-12-22': {'S1': ['E10'], 'S2': ['E12', 'E13'], 'S3': ['E09', 'E11']},
        '2025-12-23': {'S1': ['E10', 'E15'], 'S2': ['E12', 'E14'], 'S3': ['E11', 'E16']},
        '2025-12-24': {'S1': ['E10', 'E13'], 'S2': ['E15', 'E16'], 'S3': ['E14']},
        '2025-12-25': {'S1': ['E12'], 'S2': ['E13'], 'S3': ['E16']},
        '2025-12-26': {'S1': ['E10', 'E15'], 'S2': ['E11', 'E14'], 'S3': ['E09', 'E13']},
        '2025-12-27': {'S1': ['E09', 'E12'], 'S2': ['E11', 'E14'], 'S3': ['E15', 'E16']},  # E09触发无同意Clopening阻断
        '2025-12-28': {'S1': ['E10'], 'S2': ['E12', 'E13'], 'S3': ['E11']},
    },
    'SEA-P01': {
        '2025-12-22': {'S1': ['E19'], 'S2': ['E20', 'E21'], 'S3': ['E18', 'E23']},
        '2025-12-23': {'S1': ['E17', 'E19'], 'S2': ['E21', 'E22'], 'S3': ['E20', 'E24']},
        '2025-12-24': {'S1': ['E21', 'E23'], 'S2': ['E18', 'E20'], 'S3': ['E24']},
        '2025-12-25': {'S1': ['E22'], 'S2': ['E19'], 'S3': ['E23']},
        '2025-12-26': {'S1': ['E18', 'E20'], 'S2': ['E21', 'E24'], 'S3': ['E17', 'E22']},
        '2025-12-27': {'S1': ['E17', 'E19'], 'S2': ['E20', 'E23'], 'S3': ['E18', 'E24']},  # E17触发有同意Clopening
        '2025-12-28': {'S1': ['E19'], 'S2': ['E21', 'E22'], 'S3': []},  # S3空缺1人待补
    },
}

# ============================================================
# 4. 发布后变更记录（CHG-01~10，当地时间录入）
# ============================================================
CHANGES = [
    dict(chg='CHG-01', store='LA-P01', emp='E02', date='2025-12-23', shift='S2',
         action='新增班次', notice_local='2025-12-15 10:00',
         orig_start='-', orig_end='-', orig_h=0.0,
         new_start='12:30', new_end='18:30', new_h=6.0,
         initiator='店长排班调整', written_confirm='是', exempt_claim='否',
         reason='节前备货高峰增派中班支援（需求编外新增1人）', demand_delta=1),
    dict(chg='CHG-02', store='NY-P01', emp='E10', date='2025-12-22', shift='S1',
         action='加时改时段', notice_local='2025-12-21 15:00',
         orig_start='07:30', orig_end='13:30', orig_h=6.0,
         new_start='07:00', new_end='14:00', new_h=7.0,
         initiator='店长排班调整', written_confirm='是', exempt_claim='否',
         reason='开周早盘理货提早30分钟开班并延长1小时', demand_delta=0),
    dict(chg='CHG-03', store='LA-P01', emp='E04', date='2025-12-26', shift='S3',
         action='减时缩班', notice_local='2025-12-18 11:00',
         orig_start='16:00', orig_end='22:00', orig_h=6.0,
         new_start='18:00', new_end='22:00', new_h=4.0,
         initiator='店长排班调整', written_confirm='是', exempt_claim='否',
         reason='拆礼日晚间客流预测后移，缩减收银早段2小时', demand_delta=0),
    dict(chg='CHG-04', store='NY-P01', emp='E12', date='2025-12-22', shift='S2',
         action='取消班次', notice_local='2025-12-21 13:00',
         orig_start='12:30', orig_end='18:30', orig_h=6.0,
         new_start='-', new_end='-', new_h=0.0,
         initiator='店长排班调整', written_confirm='是', exempt_claim='否',
         reason='周一午班预测客流下调，核减中班需求编制（2→1）并取消班次', demand_delta=-1),
    dict(chg='CHG-05', store='NY-P01', emp='E14', date='2025-12-24', shift='S3->S2',
         action='员工主动换班', notice_local='2025-12-17 14:00',
         orig_start='15:00', orig_end='21:00', orig_h=6.0,
         new_start='12:00', new_end='18:00', new_h=6.0,
         initiator='员工主动申请', written_confirm='是', exempt_claim='E1-员工主动书面换班',
         reason='E14主动申请平安夜由晚班对调至中班（与E16双向书面确认互换）', demand_delta=0,
         swap_partner='E16'),
    dict(chg='CHG-06', store='LA-P01', emp='E05', date='2025-12-27', shift='S2',
         action='认领空缺班次', notice_local='2025-12-20 10:00',
         orig_start='-', orig_end='-', orig_h=0.0,
         new_start='12:30', new_end='18:30', new_h=6.0,
         initiator='员工主动认领', written_confirm='是', exempt_claim='E2-公开空缺班次自愿认领',
         reason='LA-P01 12-27中班原空缺1槽发布群内招领，E05主动点击认领补位', demand_delta=0),
    dict(chg='CHG-07', store='SEA-P01', emp='E19', date='2025-12-25', shift='S2',
         action='<=15min微调', notice_local='2025-12-20 14:00',
         orig_start='12:00', orig_end='17:00', orig_h=5.0,
         new_start='12:15', new_end='17:15', new_h=5.0,
         initiator='店长排班调整', written_confirm='是', exempt_claim='E3-起止微调<=15min且工时不变',
         reason='圣诞节午间交接窗口延后15分钟，总计薪工时仍为5.0h', demand_delta=0),
    dict(chg='CHG-08', store='LA-P01', emp='E06', date='2025-12-24', shift='S2',
         action='改时段(无书面)', notice_local='2025-12-20 16:00',
         orig_start='12:00', orig_end='18:00', orig_h=6.0,
         new_start='13:00', new_end='19:00', new_h=6.0,
         initiator='店长代操作', written_confirm='否', exempt_claim='拟申报E1但无书面确认',
         reason='店长代改理货时段并备注“已口头电话沟通”，系统未见员工书面确认', demand_delta=0),
    dict(chg='CHG-09', store='SEA-P01', emp='E21', date='2025-12-24', shift='S1',
         action='加时延长', notice_local='2025-12-19 15:00',
         orig_start='07:30', orig_end='13:30', orig_h=6.0,
         new_start='07:30', new_end='15:30', new_h=8.0,
         initiator='店长排班调整', written_confirm='是', exempt_claim='否',
         reason='平安夜礼盒理货补货延长2小时至15:30', demand_delta=0),
    dict(chg='CHG-10', store='SEA-P01', emp='E18', date='2025-12-22', shift='S3',
         action='减时缩班', notice_local='2025-12-21 17:00',
         orig_start='16:00', orig_end='22:00', orig_h=6.0,
         new_start='18:00', new_end='22:00', new_h=4.0,
         initiator='店长排班调整', written_confirm='否', exempt_claim='否',
         reason='SEA-P01周一晚班客流偏低，开班前23小时临时删减2小时（与v1.0迟发独立计罚）', demand_delta=0),
]

# ============================================================
# 5. 推送与签收回执原始数据（v1.0 24人 + v1.1 10条变更）
# ============================================================
# 仅标出特殊异常员工，其余21人均为正确语种且48h内送达签收
V1_PUSH_OVERRIDES = {
    'E07': dict(sent_lang='en-US', delivery='已送达', ack_status='未签收', ack_local='-',
                issue='母语偏好es-US但错发en-US英文模板，员工未理解内容未签收'),
    'E15': dict(sent_lang='en-US', delivery='已送达', ack_status='逾期签收', ack_delay_h=54.5,
                issue='超出48h SLA（于54.5小时后补签），记为48h未达标'),
    'E22': dict(sent_lang='es-US', delivery='推送失败', ack_status='未签收', ack_delay_h=None,
                issue='主渠道SMS号码停机失败，尚未切换App+Email补推导致未签收'),
}
# v1.0 正常员工默认签收耗时（小时，确定性生成，均 <= 36h）
V1_ACK_HOURS = {
    'E01': 3.5, 'E02': 8.2, 'E03': 6.0, 'E04': 14.5, 'E05': 21.0, 'E06': 18.4, 'E08': 11.0,
    'E09': 4.2, 'E10': 5.8, 'E11': 12.6, 'E12': 19.3, 'E13': 9.1, 'E14': 7.5, 'E16': 16.0,
    'E17': 6.5, 'E18': 15.2, 'E19': 10.4, 'E20': 22.8, 'E21': 13.7, 'E23': 27.5, 'E24': 19.0,
}

V11_ACK_OVERRIDES = {
    'CHG-08': dict(delivery='已送达', ack_status='拒签/未确认', ack_local='-',
                   issue='店长代操作未获书面确认，已超24h确认SLA仍未签收'),
    'CHG-10': dict(delivery='已送达', ack_status='待签收(24h内)', ack_local='-',
                   issue='2025-12-21 17:00 PST刚下发（距复核仅1h，24h窗口内），待人工电话追签'),
}
V11_ACK_HOURS = {
    'CHG-01': 5.2, 'CHG-02': 1.8, 'CHG-03': 9.4, 'CHG-04': 2.5,
    'CHG-05': 0.5, 'CHG-06': 0.2, 'CHG-07': 8.0, 'CHG-09': 6.3,
}


# ============================================================
# 6. 核心重算引擎
# ============================================================
def eval_store_14day():
    """FW-01：14天提前预告校验（跨时区精确比较）。"""
    out = {}
    for s in STORES:
        sid = s['store']
        cut_loc = parse_dt(s['cutoff_local'])
        pub_loc = parse_dt(s['publish_v1_local'])
        cut_utc = to_utc(cut_loc, sid)
        pub_utc = to_utc(pub_loc, sid)
        diff_h = round((pub_loc - cut_loc).total_seconds() / 3600.0, 2)
        compliant = pub_loc <= cut_loc
        out[sid] = dict(
            store=sid, name=s['name'], tz=s['tz'], utc_offset=s['utc_offset'],
            cutoff_local=fmt_dt(cut_loc), cutoff_utc=fmt_dt(cut_utc), cutoff_bjt=fmt_dt(to_bjt(cut_utc)),
            publish_local=fmt_dt(pub_loc), publish_utc=fmt_dt(pub_utc), publish_bjt=fmt_dt(to_bjt(pub_utc)),
            diff_hours=diff_h,
            status='合规(按时)' if compliant else f'违规迟发(+{diff_h:.2f}h)',
            compliant=compliant,
            pub_local_date=pub_loc.date(),
        )
    return out


def build_v1_assignments(store_14d):
    """展开 v1.0 全部个人排班明细，并计算 FW-01 迟发罚薪。"""
    rows = []
    idx = 1
    for s in STORES:
        sid = s['store']
        pub_date = store_14d[sid]['pub_local_date']
        is_late_store = not store_14d[sid]['compliant']
        for d_str, wd, dtype in WEEK_DAYS:
            s_date = datetime.strptime(d_str, '%Y-%m-%d').date()
            notice_days = (s_date - pub_date).days
            for sc in SHIFTS:
                st, et, hrs = shift_times(d_str, sc)
                for emp_id in V1_PLAN[sid][d_str][sc]:
                    e = EMP_MAP[emp_id]
                    late_triggered = is_late_store and (notice_days < 14)
                    late_pay = round(e['rate'], 2) if late_triggered else 0.0
                    rows.append(dict(
                        rec_id=f'SH-{idx:03d}',
                        store=sid,
                        date=d_str,
                        weekday=wd,
                        shift=sc,
                        shift_name=SHIFT_NAME[sc],
                        start_str=st,
                        end_str=et,
                        start_dt=parse_dt(f'{d_str} {st}'),
                        end_dt=parse_dt(f'{d_str} {et}'),
                        hours=hrs,
                        emp=emp_id,
                        emp_name=e['name'],
                        role=e['role'],
                        rate=e['rate'],
                        reg_pay=round(hrs * e['rate'], 2),
                        notice_days=notice_days,
                        late_triggered=late_triggered,
                        late_pay=late_pay,
                    ))
                    idx += 1
    return rows


def eval_changes():
    """FW-02：重算 CHG-01~10 Predictability Pay 与豁免判定。"""
    out = []
    for c in CHANGES:
        sid = c['store']
        e = EMP_MAP[c['emp']]
        notice_dt = parse_dt(c['notice_local'])
        # 取原班次与新班次开始时间较早者作为基准时间
        cand = []
        if c['orig_start'] != '-':
            cand.append(parse_dt(f"{c['date']} {c['orig_start']}"))
        if c['new_start'] != '-':
            cand.append(parse_dt(f"{c['date']} {c['new_start']}"))
        ref_start = min(cand)
        lead_h = hours_between(notice_dt, ref_start)
        delta_h = round(c['new_h'] - c['orig_h'], 2)

        # 豁免校验（必须有书面确认）
        exempt = False
        exempt_note = '不适用豁免'
        if c['chg'] == 'CHG-05' and c['initiator'] == '员工主动申请' and c['written_confirm'] == '是':
            exempt = True
            exempt_note = '豁免成立（E1：员工主动发起且书面确认=是）'
        elif c['chg'] == 'CHG-06' and c['initiator'] == '员工主动认领' and c['written_confirm'] == '是':
            exempt = True
            exempt_note = '豁免成立（E2：公开空缺班次自愿认领且书面确认=是）'
        elif c['chg'] == 'CHG-07':
            orig_s = parse_dt(f"{c['date']} {c['orig_start']}")
            new_s = parse_dt(f"{c['date']} {c['new_start']}")
            shift_min = abs((new_s - orig_s).total_seconds() / 60.0)
            if shift_min <= 15.0 and delta_h == 0.0:
                exempt = True
                exempt_note = f'豁免成立（E3：时段微调{int(shift_min)}分钟≤15min且Δh=0）'
        elif c['chg'] == 'CHG-08':
            exempt = False
            exempt_note = '豁免不成立（店长代操作且员工书面确认=否，反豁免红线）'

        # 计薪档位与金额
        if exempt or lead_h >= 336.0:
            tier = '豁免/$0' if exempt else '>=14天($0)'
            formula = '豁免免付' if exempt else '提前>=336h免付'
            pay_usd = 0.0
        elif lead_h >= 24.0:
            if delta_h >= 0:
                tier = '[24h,14d) 增/改(≥0h)'
                pay_usd = round(1.0 * e['rate'], 2)
                formula = f"1.0 × ${e['rate']:.2f}/h = ${pay_usd:.2f}"
            else:
                lost_h = -delta_h
                tier = '[24h,14d) 减/消(<0h)'
                pay_usd = round(0.5 * lost_h * e['rate'], 2)
                formula = f"0.5 × {lost_h:.1f}h × ${e['rate']:.2f}/h = ${pay_usd:.2f}"
        else:
            if delta_h >= 0:
                tier = '<24h 超临期增/改'
                pay_usd = round(2.0 * e['rate'], 2)
                formula = f"2.0 × ${e['rate']:.2f}/h = ${pay_usd:.2f}"
            else:
                lost_h = -delta_h
                tier = '<24h 超临期减/消'
                pay_usd = round(1.0 * lost_h * e['rate'], 2)
                formula = f"1.0 × {lost_h:.1f}h × ${e['rate']:.2f}/h = ${pay_usd:.2f}"

        out.append(dict(
            **c,
            emp_name=e['name'],
            rate=e['rate'],
            ref_start=fmt_dt(ref_start),
            lead_h=lead_h,
            delta_h=delta_h,
            exempt=exempt,
            exempt_note=exempt_note,
            tier=tier,
            formula=formula,
            pay_usd=pay_usd,
            pay_cny=round(pay_usd * FX_USD_CNY, 2),
        ))
    return out


def build_effective_shifts(v1_rows, chg_evals):
    """将 v1.0 排班明细与 CHG-01~10 合成 v1.1 有效排班，同时标注 Clopening（阻断拆出）。"""
    eff = []
    # 深拷贝基础记录
    by_key = {}
    for r in v1_rows:
        item = dict(r)
        item['version'] = 'v1.0'
        item['status'] = '有效'
        item['chg_ref'] = '-'
        eff.append(item)
        by_key[(r['store'], r['date'], r['shift'], r['emp'])] = item

    # 应用变更
    for c in chg_evals:
        sid = c['store']
        d = c['date']
        emp = c['emp']
        e = EMP_MAP[emp]
        if c['chg'] == 'CHG-01':
            st, et = c['new_start'], c['new_end']
            eff.append(dict(
                rec_id=f"ADD-{c['chg']}", store=sid, date=d,
                weekday=dict((x[0], x[1]) for x in WEEK_DAYS)[d],
                shift=c['shift'], shift_name=SHIFT_NAME[c['shift']],
                start_str=st, end_str=et,
                start_dt=parse_dt(f'{d} {st}'), end_dt=parse_dt(f'{d} {et}'),
                hours=c['new_h'], emp=emp, emp_name=e['name'], role=e['role'],
                rate=e['rate'], reg_pay=round(c['new_h'] * e['rate'], 2),
                notice_days=8, late_triggered=False, late_pay=0.0,
                version='v1.1新增', status='有效', chg_ref=c['chg'],
            ))
        elif c['chg'] == 'CHG-06':
            st, et = c['new_start'], c['new_end']
            eff.append(dict(
                rec_id=f"ADD-{c['chg']}", store=sid, date=d,
                weekday=dict((x[0], x[1]) for x in WEEK_DAYS)[d],
                shift=c['shift'], shift_name=SHIFT_NAME[c['shift']],
                start_str=st, end_str=et,
                start_dt=parse_dt(f'{d} {st}'), end_dt=parse_dt(f'{d} {et}'),
                hours=c['new_h'], emp=emp, emp_name=e['name'], role=e['role'],
                rate=e['rate'], reg_pay=round(c['new_h'] * e['rate'], 2),
                notice_days=7, late_triggered=False, late_pay=0.0,
                version='v1.1认领', status='有效', chg_ref=c['chg'],
            ))
        elif c['chg'] == 'CHG-05':
            # E14 S3 -> S2, paired with E16 S2 -> S3
            r14 = by_key[(sid, d, 'S3', 'E14')]
            r16 = by_key[(sid, d, 'S2', 'E16')]
            r14.update(shift='S2', shift_name=SHIFT_NAME['S2'],
                       start_str='12:00', end_str='18:00',
                       start_dt=parse_dt(f'{d} 12:00'), end_dt=parse_dt(f'{d} 18:00'),
                       version='v1.1对调', chg_ref='CHG-05')
            r16.update(shift='S3', shift_name=SHIFT_NAME['S3'],
                       start_str='15:00', end_str='21:00',
                       start_dt=parse_dt(f'{d} 15:00'), end_dt=parse_dt(f'{d} 21:00'),
                       version='v1.1对调', chg_ref='CHG-05')
        else:
            item = by_key[(sid, d, c['shift'], emp)]
            if c['new_h'] == 0.0:
                item.update(hours=0.0, reg_pay=0.0, start_str='-', end_str='-',
                            version='v1.1取消', status='已取消', chg_ref=c['chg'])
            else:
                item.update(start_str=c['new_start'], end_str=c['new_end'],
                            start_dt=parse_dt(f"{d} {c['new_start']}"),
                            end_dt=parse_dt(f"{d} {c['new_end']}"),
                            hours=c['new_h'], reg_pay=round(c['new_h'] * e['rate'], 2),
                            version='v1.1调整', chg_ref=c['chg'])
    return eff


def eval_clopening(eff_shifts):
    """FW-03：扫描全部员工跨日连续班次，识别 <10.0h Clopening 与 ==10.0h 边界。"""
    active = [r for r in eff_shifts if r['status'] == '有效']
    by_emp = {}
    for r in active:
        by_emp.setdefault(r['emp'], []).append(r)
    pairs = []
    for emp_id in sorted(by_emp.keys()):
        lst = sorted(by_emp[emp_id], key=lambda x: x['start_dt'])
        e = EMP_MAP[emp_id]
        for i in range(len(lst) - 1):
            a, b = lst[i], lst[i + 1]
            # 同日不重复（确保无同日冲突）
            assert a['date'] != b['date'], f"同日双班冲突: {emp_id} {a['date']}"
            gap_h = hours_between(a['end_dt'], b['start_dt'])
            if gap_h <= 11.5:  # 记录全部紧凑衔接（<=11.5h）供审计核对
                if gap_h < 10.0:
                    if e['clop_consent'] == '是':
                        verdict = '有条件放行(计发$100津贴)'
                        premium = 100.00
                        blocked = False
                        b['clop_flag'] = f'放行(+${premium:.0f})'
                    else:
                        verdict = '红线阻断(BLOCK-无书面同意)'
                        premium = 0.00
                        blocked = True
                        b['status'] = '红线阻断'
                        b['clop_flag'] = 'BLOCK'
                else:
                    verdict = '合规边界(>=10.0h放行)'
                    premium = 0.00
                    blocked = False
                pairs.append(dict(
                    store=e['store'], emp=emp_id, emp_name=e['name'],
                    prev_date=a['date'], prev_shift=f"{a['shift_name']}({a['start_str']}-{a['end_str']})",
                    next_date=b['date'], next_shift=f"{b['shift_name']}({b['start_str']}-{b['end_str']})",
                    gap_h=gap_h, consent=e['clop_consent'], consent_id=e['consent_id'] or '-',
                    verdict=verdict, premium_usd=premium, blocked=blocked,
                ))
    return pairs


def eval_slots(eff_shifts):
    """核算 63 个店日班次槽（v1.0 vs v1.1 有效覆盖与缺编槽位）。"""
    slots = []
    for s in STORES:
        sid = s['store']
        for d_str, wd, dtype in WEEK_DAYS:
            for sc in SHIFTS:
                st, et, hrs = shift_times(d_str, sc)
                req_v1 = DAY_DEMAND[d_str][sc]
                # CHG-01 需求+1，CHG-04 需求-1
                req_delta = sum(c['demand_delta'] for c in CHANGES
                                if c['store'] == sid and c['date'] == d_str and c['shift'] == sc)
                req_eff = req_v1 + req_delta
                v1_emps = V1_PLAN[sid][d_str][sc]
                eff_active = [r for r in eff_shifts
                              if r['store'] == sid and r['date'] == d_str and r['shift'] == sc and r['status'] == '有效']
                eff_blocked = [r for r in eff_shifts
                               if r['store'] == sid and r['date'] == d_str and r['shift'] == sc and r['status'] == '红线阻断']
                gap = req_eff - len(eff_active)
                if eff_blocked:
                    cov_status = f'缺编{gap}人(Clopening阻断)'
                elif gap > 0:
                    cov_status = f'缺编{gap}人(未排满)'
                else:
                    cov_status = '满编合规'
                slots.append(dict(
                    slot_id=f'{sid}-{d_str.replace("-", "")[4:]}-{sc}',
                    store=sid, date=d_str, weekday=wd, shift=sc, shift_name=SHIFT_NAME[sc],
                    time_range=f'{st}-{et}', hours=hrs,
                    req_v1=req_v1, v1_assigned=len(v1_emps), v1_list=','.join(v1_emps) or '-',
                    req_eff=req_eff, eff_assigned=len(eff_active),
                    eff_list=','.join(r['emp'] for r in eff_active) or '-',
                    blocked_list=','.join(r['emp'] for r in eff_blocked) or '-',
                    gap=gap, cov_status=cov_status,
                ))
    return slots


def eval_pushes(store_14d, chg_evals):
    """FW-05：核算 v1.0 24人推送与48h签收 + v1.1 10条变更24h确认闭环。"""
    v1_pushes = []
    for e in EMPLOYEES:
        sid = e['store']
        pub_loc = parse_dt(STORE_MAP[sid]['publish_v1_local'])
        pub_utc = to_utc(pub_loc, sid)
        ov = V1_PUSH_OVERRIDES.get(e['emp'])
        if ov:
            sent_lang = ov['sent_lang']
            delivery = ov['delivery']
            ack_status = ov['ack_status']
            delay_h = ov.get('ack_delay_h')
            ack_loc = fmt_dt(pub_loc + timedelta(hours=delay_h)) if delay_h else '-'
            issue = ov['issue']
            sla_ok = False
        else:
            sent_lang = e['lang']
            delivery = '已送达'
            ack_status = '48h内签收'
            delay_h = V1_ACK_HOURS[e['emp']]
            ack_loc = fmt_dt(pub_loc + timedelta(hours=delay_h))
            issue = '正常闭环'
            sla_ok = delay_h <= 48.0
        lang_ok = (sent_lang == e['lang'])
        v1_pushes.append(dict(
            store=sid, tz=STORE_MAP[sid]['tz'], emp=e['emp'], emp_name=e['name'],
            pref_lang=e['lang'], sent_lang=sent_lang, lang_match='是' if lang_ok else '否(错发)',
            channel=e['ch'], push_local=fmt_dt(pub_loc), push_utc=fmt_dt(pub_utc),
            push_bjt=fmt_dt(to_bjt(pub_utc)), delivery=delivery,
            ack_status=ack_status, ack_local=ack_loc, ack_delay_h=delay_h if delay_h is not None else '-',
            sla_48h='达标' if sla_ok else '未达标', issue=issue,
        ))

    v11_pushes = []
    for c in chg_evals:
        sid = c['store']
        e = EMP_MAP[c['emp']]
        not_loc = parse_dt(c['notice_local'])
        not_utc = to_utc(not_loc, sid)
        elapsed_h = hours_between(not_utc, AUDIT_CHECKPOINT_UTC)
        ov = V11_ACK_OVERRIDES.get(c['chg'])
        if ov:
            delivery = ov['delivery']
            ack_status = ov['ack_status']
            delay_h = '-'
            ack_loc = '-'
            sla_24h = '超时未确认' if elapsed_h > 24.0 else '24h窗口内待确认'
            issue = ov['issue']
        else:
            delivery = '已送达'
            ack_status = '24h内确认'
            delay_h = V11_ACK_HOURS[c['chg']]
            ack_loc = fmt_dt(not_loc + timedelta(hours=delay_h))
            sla_24h = '达标'
            issue = '正常确认'
        v11_pushes.append(dict(
            chg=c['chg'], store=sid, tz=STORE_MAP[sid]['tz'], emp=c['emp'], emp_name=e['name'],
            pref_lang=e['lang'], sent_lang=e['lang'], notice_local=fmt_dt(not_loc),
            notice_utc=fmt_dt(not_utc), delivery=delivery, ack_status=ack_status,
            ack_local=ack_loc, ack_delay_h=delay_h, elapsed_to_audit_h=elapsed_h,
            sla_24h=sla_24h, issue=issue,
        ))
    return v1_pushes, v11_pushes


# ============================================================
# 运行全量计算并校验一致性
# ============================================================
STORE_14D = eval_store_14day()
V1_ROWS = build_v1_assignments(STORE_14D)
CHG_EVALS = eval_changes()
EFF_SHIFTS = build_effective_shifts(V1_ROWS, CHG_EVALS)
CLOP_PAIRS = eval_clopening(EFF_SHIFTS)
assert [p['emp'] for p in CLOP_PAIRS if p['blocked']] == ['E09'], f"Unexpected blocked Clopening: {CLOP_PAIRS}"
assert [p['emp'] for p in CLOP_PAIRS if p['premium_usd'] > 0] == ['E01', 'E17']
SLOTS = eval_slots(EFF_SHIFTS)
V1_PUSHES, V11_PUSHES = eval_pushes(STORE_14D, CHG_EVALS)

# 校验每名员工有效周工时均 < 40h（避免混入FLSA加班口径）
EMP_WEEKLY = []
for e in EMPLOYEES:
    eid = e['emp']
    hrs = round(sum(r['hours'] for r in EFF_SHIFTS if r['emp'] == eid and r['status'] == '有效'), 2)
    reg_pay = round(sum(r['reg_pay'] for r in EFF_SHIFTS if r['emp'] == eid and r['status'] == '有效'), 2)
    assert hrs < 40.0, f'{eid} 周工时 {hrs} >= 40h!'
    EMP_WEEKLY.append(dict(emp=eid, store=e['store'], name=e['name'], hours=hrs, reg_pay=reg_pay, gfe_max=e['gfe_max']))


def summarize_stores():
    summary = []
    for s in STORES:
        sid = s['store']
        s_slots = [x for x in SLOTS if x['store'] == sid]
        s_eff = [r for r in EFF_SHIFTS if r['store'] == sid and r['status'] == '有效']
        s_v1 = [r for r in V1_ROWS if r['store'] == sid]
        s_chg = [c for c in CHG_EVALS if c['store'] == sid]
        s_clop = [p for p in CLOP_PAIRS if p['store'] == sid]
        s_vp = [p for p in V1_PUSHES if p['store'] == sid]
        s_v11p = [p for p in V11_PUSHES if p['store'] == sid]

        v1_late_cnt = sum(1 for r in s_v1 if r['late_triggered'])
        v1_late_usd = round(sum(r['late_pay'] for r in s_v1), 2)
        chg_usd = round(sum(c['pay_usd'] for c in s_chg), 2)
        pred_usd = round(v1_late_usd + chg_usd, 2)
        clop_usd = round(sum(p['premium_usd'] for p in s_clop), 2)
        clop_blocked = sum(1 for p in s_clop if p['blocked'])
        total_pen_usd = round(pred_usd + clop_usd, 2)
        total_pen_cny = round(total_pen_usd * FX_USD_CNY, 2)
        reg_hours = round(sum(r['hours'] for r in s_eff), 2)
        reg_usd = round(sum(r['reg_pay'] for r in s_eff), 2)
        full_slots = sum(1 for x in s_slots if x['gap'] == 0)
        v1_ack_48 = sum(1 for p in s_vp if p['sla_48h'] == '达标')
        v1_ack_all = sum(1 for p in s_vp if p['ack_status'] != '未签收')
        v11_ack_ok = sum(1 for p in s_v11p if p['sla_24h'] == '达标')
        unack_total = sum(1 for p in s_vp if p['ack_status'] == '未签收') + sum(1 for p in s_v11p if p['sla_24h'] != '达标')

        # Gate checks
        g1 = clop_blocked == 0
        g2 = full_slots == len(s_slots)
        g4 = unack_total == 0
        reasons = []
        if not g1:
            reasons.append(f'Clopening阻断{clop_blocked}项')
        if not g2:
            reasons.append(f'缺编{sum(x["gap"] for x in s_slots)}人')
        if not STORE_14D[sid]['compliant']:
            reasons.append('14天迟发合规核销')
        if unack_total > 0:
            reasons.append(f'未闭环签收{unack_total}项')
        if total_pen_usd > 0 and STORE_14D[sid]['compliant']:
            reasons.append(f'罚薪${total_pen_usd:.0f}预算核销')
        if not g1:
            verdict = f"红线阻断(BLOCK-{'/'.join(reasons)})"
        elif reasons:
            verdict = f"有条件暂缓放行(HOLD-{'/'.join(reasons)})"
        else:
            verdict = '通过放行'

        summary.append(dict(
            store=sid, name=s['name'], tz=s['tz'],
            slots_total=len(s_slots), slots_full=full_slots,
            req_eff=sum(x['req_eff'] for x in s_slots),
            eff_assigned=sum(x['eff_assigned'] for x in s_slots),
            gap_headcount=sum(x['gap'] for x in s_slots),
            v1_14d_status=STORE_14D[sid]['status'],
            v1_late_shifts=v1_late_cnt,
            v1_late_usd=v1_late_usd,
            chg_count=len(s_chg),
            chg_pay_usd=chg_usd,
            pred_pay_usd=pred_usd,
            clop_consent_cnt=sum(1 for p in s_clop if p['premium_usd'] > 0),
            clop_blocked_cnt=clop_blocked,
            clop_usd=clop_usd,
            total_penalty_usd=total_pen_usd,
            total_penalty_cny=total_pen_cny,
            eff_reg_hours=reg_hours,
            eff_reg_usd=reg_usd,
            v1_ack_48h=v1_ack_48,
            v1_ack_all=v1_ack_all,
            v11_ack_ok=v11_ack_ok,
            unack_open=unack_total,
            gate_verdict=verdict,
        ))
    return summary


STORE_SUMMARY = summarize_stores()


def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 7. 生成 5 份输入附件 (.xlsx)
# ============================================================
def generate_attachments():
    # ---------- 附件01 门店班次槽与排班计划 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    st_rows = []
    for s in STORES:
        d = STORE_14D[s['store']]
        st_rows.append([s['store'], s['name'], s['city'], s['tz'], f"UTC{s['utc_offset']}",
                        d['cutoff_local'], d['cutoff_utc'], d['cutoff_bjt'],
                        d['publish_local'], d['publish_utc'], d['publish_bjt'], s['note']])
    write_table(wb, '门店与时区配置', '棉朵BloomBaby 北美3合作店时区与v1.0发布记录（2025圣诞周）',
                ['门店编码', '门店名称', '城市', '当地时区', 'UTC偏移',
                 '14天红线(本地)', '14天红线(UTC)', '14天红线(BJT)',
                 'v1.0实际发布(本地)', 'v1.0实际发布(UTC)', 'v1.0实际发布(BJT)', '备注'],
                st_rows, [10, 26, 16, 10, 10, 18, 18, 18, 18, 18, 18, 46])

    tpl_rows = []
    for d_str, wd, dtype in WEEK_DAYS:
        for sc in SHIFTS:
            st, et, hrs = shift_times(d_str, sc)
            tpl_rows.append([d_str, wd, dtype, sc, SHIFT_NAME[sc], st, et, hrs, DAY_DEMAND[d_str][sc]])
    write_table(wb, '班次模板与日需求', '圣诞周（2025-12-22~12-28）单店班次模板与编制需求',
                ['日期', '星期', '日期类型', '班次代码', '班次名称', '开始时间(本地)', '结束时间(本地)', '单人计薪工时h', '单店需求人数'],
                tpl_rows, [12, 8, 18, 10, 10, 14, 14, 14, 14])

    slot_rows = []
    for s in STORES:
        sid = s['store']
        for d_str, wd, _ in WEEK_DAYS:
            for sc in SHIFTS:
                st, et, hrs = shift_times(d_str, sc)
                emps = V1_PLAN[sid][d_str][sc]
                slot_rows.append([
                    f'{sid}-{d_str.replace("-", "")[4:]}-{sc}', sid, d_str, wd, sc, SHIFT_NAME[sc],
                    f'{st}-{et}', hrs, DAY_DEMAND[d_str][sc], len(emps), ','.join(emps) or '未排人'
                ])
    write_table(wb, '63槽位排班总表', 'v1.0 63个店日班次槽位明细（3店×7天×3班次）',
                ['槽位ID', '门店编码', '日期', '星期', '班次代码', '班次名称', '时段(本地)', '工时h', '需求编制', 'v1.0实排人数', 'v1.0排入员工'],
                slot_rows, [18, 10, 12, 8, 10, 10, 14, 8, 10, 12, 20])

    v1_detail_rows = [[
        r['rec_id'], r['store'], r['date'], r['weekday'], r['shift_name'],
        r['start_str'], r['end_str'], r['hours'], r['emp'], r['emp_name'],
        r['role'], f"{r['rate']:.2f}", f"{r['reg_pay']:.2f}"
    ] for r in V1_ROWS]
    write_table(wb, 'v1.0个人排班明细', f'v1.0 个人班次分配明细（共{len(V1_ROWS)}条班次）',
                ['班次ID', '门店', '日期', '星期', '班次', '开始(本地)', '结束(本地)', '工时h', '员工ID', '姓名', '岗位', '时薪USD', '常规薪资USD'],
                v1_detail_rows, [10, 10, 12, 8, 8, 12, 12, 8, 10, 16, 14, 10, 12])

    write_table(wb, '口径说明', '门店班次槽与排班计划口径说明',
                ['项目', '定义'], [
                    ['排班周范围', '2025-12-22（周一）至 2025-12-28（周日），共7天，3店×7天×3班=63个店日班次槽'],
                    ['跨时区基准', 'LA-P01/SEA-P01为PST(UTC-8，慢BJT 16h)；NY-P01为EST(UTC-5，慢BJT 13h)'],
                    ['v1.0发布时间', '均以门店当地时间与14天预告红线(2025-12-08 17:00本地)比对'],
                    ['空缺与补齐', 'v1.0阶段LA-P01 12-27中班预留1槽待认领(后由CHG-06补齐)，SEA-P01 12-28晚班空缺1槽'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件01_门店班次槽与排班计划.xlsx'))

    # ---------- 附件02 北美员工档案与合规协议 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    emp_rows = [[
        e['emp'], e['store'], e['name'], e['role'], e['emp_type'], f"{e['rate']:.2f}",
        e['lang'], e['ch'], e['clop_consent'], e['consent_id'] or '无', e['gfe_max']
    ] for e in EMPLOYEES]
    write_table(wb, '员工花名册', '北美3合作店员工档案与多语种偏好（共24人）',
                ['员工ID', '所属门店', '姓名', '岗位', '用工类型', '基准时薪USD', '母语偏好', '主推送渠道', 'Clopening书面同意', '同意书编号', 'GFE周工时上限h'],
                emp_rows, [10, 10, 16, 14, 10, 12, 10, 12, 16, 14, 16])

    clop_docs = [
        ['CLOP-LA-01', 'LA-P01', 'E01', 'Mia Chen', '是', '2025-12-01', '2025-12-22~2026-01-04', '员工电子签确认自愿跨日间隔<10h补位，按FW-03计发$100/次津贴'],
        ['CLOP-SEA-01', 'SEA-P01', 'E17', 'Noah Evans', '是', '2025-12-03', '2025-12-22~2026-01-04', '员工电子签确认自愿跨日间隔<10h补位，按FW-03计发$100/次津贴'],
        ['未签署', 'NY-P01', 'E09', 'Rachel Vance', '否', '-', '-', '员工明确拒绝签署Clopening自愿同意书，严禁排入<10h收早衔接班次'],
    ]
    write_table(wb, 'Clopening同意书台账', 'Fair Workweek Clopening书面自愿同意书备案',
                ['协议编号', '门店', '员工ID', '姓名', '有效签署', '签署日期', '适用周期', '备注'],
                clop_docs, [14, 10, 10, 16, 10, 12, 22, 60])

    write_table(wb, '口径说明', '员工档案与协议口径',
                ['项目', '定义'], [
                    ['货币口径', '全部时薪为美元（USD），不含加班溢价（全员圣诞周有效工时均<40h）'],
                    ['语种代码', 'en-US=美式英语；es-US=美式西班牙语；zh-CN=简体中文，推送须100%匹配'],
                    ['Clopening同意', '仅持有有效期内书面自愿同意书方可有条件排入<10h班次并计发$100津贴；未签署者一票阻断'],
                ], [20, 90])
    wb.save(os.path.join(ATT, '附件02_北美员工档案与合规协议.xlsx'))

    # ---------- 附件03 发布后排班变更与豁免台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    chg_rows = [[
        c['chg'], c['store'], STORE_MAP[c['store']]['tz'], c['emp'], EMP_MAP[c['emp']]['name'],
        c['date'], c['shift'], c['action'], c['notice_local'],
        c['orig_start'], c['orig_end'], c['orig_h'],
        c['new_start'], c['new_end'], c['new_h'],
        c['initiator'], c['written_confirm'], c['exempt_claim'], c['demand_delta'], c['reason']
    ] for c in CHANGES]
    write_table(wb, 'v1.1变更申请明细', 'v1.0发布后排班变更明细（CHG-01~CHG-10，当地时间）',
                ['变更单号', '门店', '时区', '员工ID', '姓名', '班次日期', '班次', '变更类型', '变更通知时间(本地)',
                 '原开始', '原结束', '原工时h', '新开始', '新结束', '新工时h', '发起方', '员工书面确认', '申报豁免项', '编制需求变动', '变更原因说明'],
                chg_rows, [10, 10, 8, 8, 14, 12, 10, 14, 18, 8, 8, 8, 8, 8, 8, 14, 12, 24, 12, 48])

    ex_rows = [
        ['CHG-05', 'E14 / E16', 'E1', '已附双方系统互换电子签名（SWAP-NY-1224）', '员工主动换班且书面确认=是，豁免成立'],
        ['CHG-06', 'E05', 'E2', 'Open Shift 群招领主动点击确认日志（OPEN-LA-1227）', '自愿认领公开空缺班次且书面确认=是，豁免成立'],
        ['CHG-07', 'E19', 'E3', '班次起止偏移+15min，5.0h→5.0h（Δh=0）', '满足<=15分钟且总工时不变，豁免成立'],
        ['CHG-08', 'E06', '拟申报E1(无效)', '仅店长操作日志，备注“已口头电话沟通”，系统书面确认=否', '反豁免判例：无书面确认不能豁免，须照计Predictability Pay'],
    ]
    write_table(wb, '豁免与审批凭证', '豁免条件核验与凭证台账',
                ['变更单号', '涉及员工', '豁免条款', '系统凭证摘要', '合规判定口径'],
                ex_rows, [10, 12, 16, 46, 46])

    write_table(wb, '口径说明', '变更记录口径说明',
                ['项目', '定义'], [
                    ['提前量计算', 'lead_hours = min(原班次开始, 新班次开始) - 变更通知时间，均按门店当地时间精确到小时'],
                    ['编制需求变动', '+1表示临时新增编外班次需求；-1表示客流下调核减编制需求（核减后不计为缺编）；0表示原需求编制不变'],
                    ['与v1.0去重', 'SEA-P01 CHG-10(12-22减时)与该店v1.0迟发属两次独立违规事件，分别计罚不互抵'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件03_发布后排班变更与豁免台账.xlsx'))

    # ---------- 附件04 跨时区多语种推送与签收回执 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    v1p_rows = [[
        p['store'], p['tz'], p['emp'], p['emp_name'], p['pref_lang'], p['sent_lang'],
        p['channel'], p['push_local'], p['push_utc'], p['push_bjt'],
        p['delivery'], p['ack_status'], p['ack_local'], p['ack_delay_h'], p['issue']
    ] for p in V1_PUSHES]
    write_table(wb, 'v1.0首次发布推送回执', 'v1.0 全员24人推送与48h签收回执台账',
                ['门店', '时区', '员工ID', '姓名', '母语偏好', '实发模板语种', '推送渠道',
                 '推送时间(本地)', '推送时间(UTC)', '推送时间(BJT)', '送达状态', '签收状态', '签收时间(本地)', '签收耗时h', '异常备注'],
                v1p_rows, [10, 8, 8, 14, 10, 12, 12, 18, 18, 18, 10, 12, 18, 10, 44])

    v11p_rows = [[
        p['chg'], p['store'], p['tz'], p['emp'], p['emp_name'], p['pref_lang'], p['sent_lang'],
        p['notice_local'], p['notice_utc'], p['delivery'], p['ack_status'], p['ack_local'],
        p['ack_delay_h'], p['elapsed_to_audit_h'], p['issue']
    ] for p in V11_PUSHES]
    write_table(wb, 'v1.1变更通知确认回执', 'v1.1 变更通知推送与24h确认回执台账（截至复核时刻 2025-12-21 18:00 PST）',
                ['变更单号', '门店', '时区', '员工ID', '姓名', '母语偏好', '实发语种',
                 '通知时间(本地)', '通知时间(UTC)', '送达状态', '确认状态', '确认时间(本地)', '确认耗时h', '距复核已过h', '异常备注'],
                v11p_rows, [10, 10, 8, 8, 14, 10, 10, 18, 18, 10, 16, 18, 10, 12, 44])

    tz_rows = [
        ['LA-P01 / SEA-P01', 'PST (UTC-8)', '16小时（北京时间比美西快16h）', '2025-12-08 17:00 PST', '2025-12-09 01:00 UTC', '2025-12-09 09:00 BJT'],
        ['NY-P01', 'EST (UTC-5)', '13小时（北京时间比美东快13h）', '2025-12-08 17:00 EST', '2025-12-08 22:00 UTC', '2025-12-09 06:00 BJT'],
        ['复核基准时点', '跨区统一快照', '2025-12-21 18:00 PST = 21:00 EST', '2025-12-21 18:00 PST', '2025-12-22 02:00 UTC', '2025-12-22 10:00 BJT'],
    ]
    write_table(wb, '时区换算对照', '跨时区时间换算对照表（2025年12月冬令时）',
                ['门店/节点', '时区', '与BJT时差', '本地时间参考', 'UTC时间', '北京时间BJT'],
                tz_rows, [18, 14, 28, 22, 22, 22])

    write_table(wb, '口径说明', '推送与签收口径',
                ['项目', '定义'], [
                    ['v1.0 签收SLA', '门店v1.0正式推送后48小时内送达且员工完成系统签收，且下发语种须与母语偏好一致'],
                    ['v1.1 确认SLA', '变更通知下发后24小时内确认；距开班<24h且尚未确认须由店长电话兜底或换人'],
                    ['冬令时口径', '2025年12月北美处于冬令时（PST=UTC-8，EST=UTC-5），无夏令时偏移'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件04_跨时区多语种推送与签收回执.xlsx'))

    # ---------- 附件05 FairWorkweek规则与发布管控口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['FW-01', '14天提前预告红线', '圣诞周（2025-12-22~12-28）v1.0正式排班须于2025-12-08 17:00:00（门店当地时间）前完成发布。若晚于该红线，凡班次日期minus发布本地日期<14天的在岗班次，均按1.0×基准时薪计发迟发Predictability Pay。', '按门店本地时间判定'],
        ['FW-02', '变更Predictability Pay', 'v1.0发布后店长发起变更，按lead_hours=min(原开始,新开始)-通知时间计罚：[24h,336h)增/改(Δh≥0)付1.0×时薪，减/消付0.5×减少工时×时薪；<24h增/改付2.0×时薪，减/消付1.0×减少工时×时薪；≥336h免付。', '豁免须书面确认'],
        ['FW-03', 'Clopening跨日休息红线', '同一员工跨日两班次间隔rest_hours=次日开始-前日结束必须≥10.0h（恰好10.0h合规放行）。若<10.0h：无员工书面自愿同意书→一票阻断(BLOCK)严禁发布/执行；已有书面同意书→有条件放行并计发$100.00/次津贴。', '严格<10h判定'],
        ['FW-04', '复合事件独立计罚', '同一班次若既受v1.0迟发影响又遭v1.1店长临期减时，分属两项违约事件，分别计罚不互抵；Predictability Pay与Clopening津贴分项独立累加。', '防漏算去重原则'],
        ['FW-05', '跨时区多语种签收闭环', '按门店当地时间推送，下发模板语种（en-US/es-US/zh-CN）须与员工母语偏好100%一致。v1.0签收SLA=48h，v1.1变更确认SLA=24h；送达失败/语种错发/超时未确认均记为未闭环异常须重发或人工兜底。', '冬令时PST/EST'],
        ['FW-06', '发布放行四项硬门禁', 'Gate-1：无未解除Clopening阻断(BLOCK=0)；Gate-2：63槽位有效满编无缺口；Gate-3：全部Predictability Pay与Clopening津贴完成预算核销；Gate-4：v1.0 48h签收与v1.1 24h确认异常清零。任一未过即HOLD/BLOCK。', '四门禁一票制'],
        ['FW-07', '货币与汇率换算口径', '北美3店原币统一为USD（保留2位小数）；集团总部汇总汇报按品牌基准汇率USD/CNY=7.10折算人民币（CNY=USD×7.10）。', '品牌统一汇率'],
        ['FW-08', '周工时与业务边界', '本批24名员工圣诞周有效工时均<40h（18~36h），不触发FLSA周40h加班费；仅覆盖北美3合作店圣诞周，不混用国内直营店（SH-S01/CD-S01）CNY口径。', '口径边界声明'],
    ]
    write_table(wb, '管控规则总表', '棉朵BloomBaby 北美合作店排班发布与Fair Workweek管控规则（FW-01~08）',
                ['规则编号', '规则名称', '规则正文与计算口径', '执行约束'], rules, [12, 22, 102, 24])

    pp_mat = [
        ['提前量 ≥ 336h (≥14天)', '任意变更', '无需书面豁免', '$0.00', '充足预告免付'],
        ['24h ≤ 提前量 < 336h', '新增/加时/改时段(Δh≥0)', '无豁免', '1.0 × 员工基准时薪', '包含v1.0迟发不足14天班次'],
        ['24h ≤ 提前量 < 336h', '减时/缩班/取消(Δh<0)', '无豁免', '0.5 × 减少工时 × 员工基准时薪', '补偿被削减工时50%'],
        ['提前量 < 24h (超临期)', '新增/加时/改时段(Δh≥0)', '无豁免', '2.0 × 员工基准时薪', '双倍可预测性津贴'],
        ['提前量 < 24h (超临期)', '减时/缩班/取消(Δh<0)', '无豁免', '1.0 × 减少工时 × 员工基准时薪', '全额补偿被削减工时'],
        ['任意提前量', 'E1: 员工主动申请换班', '员工书面确认=是', '$0.00', '口头沟通无书面确认不成立'],
        ['任意提前量', 'E2: 自愿认领Open Shift', '员工书面确认=是', '$0.00', '群内公开招领主动确认'],
        ['任意提前量', 'E3: 起止微调≤15min且Δh=0', '时间偏移≤15min', '$0.00', '超出15min按改时段计罚'],
        ['任意提前量', 'E4: 市政/不可抗力闭店', '附官方公告编号', '$0.00', '门店级停业豁免'],
    ]
    write_table(wb, 'PredictabilityPay矩阵', 'Predictability Pay 分档与豁免速查表（USD）',
                ['提前量区间', '变更类型', '豁免前置条件', '计发公式(USD)', '说明'], pp_mat, [24, 24, 20, 30, 36])

    cl_mat = [
        ['rest_hours < 10.0h', '否（未签署书面同意书）', '红线阻断(BLOCK)', '$0.00(禁止执行)', '必须撤换次日早班人员并补员'],
        ['rest_hours < 10.0h', '是（有效同意书备案）', '有条件放行', '$100.00 / 次', '对标NYC Fair Workweek津贴'],
        ['rest_hours == 10.0h', '不限', '合规边界放行', '$0.00', '满足≥10.0h最低安全休息线'],
        ['rest_hours > 10.0h', '不限', '正常合规', '$0.00', '正常跨日班次衔接'],
    ]
    write_table(wb, 'Clopening与签收红线', 'Clopening休息间隔判定标准与签收SLA',
                ['跨日休息间隔', '员工书面同意书', '判定结论', 'Clopening津贴(USD)', '管控动作'],
                cl_mat, [20, 24, 22, 18, 42])

    dict_rows = [
        ['USD/CNY基准汇率', '7.10', '财务汇报统一折算基准，保留2位小数'],
        ['总违规补偿成本', 'v1.0迟发Predictability Pay + v1.1变更Predictability Pay + Clopening津贴', '与常规排班薪资分列对比'],
        ['槽位满编率', '有效满编槽位数 ÷ 63', '须扣除被Clopening BLOCK撤下的无效班次'],
        ['48h签收率', 'v1.0推送48h内正确送达并签收人数 ÷ 24', '语种错发/推送失败/超48h补签均不计入达标'],
    ]
    write_table(wb, '货币汇率与字段字典', '核心指标公式与审计留痕字典',
                ['字段/指标', '基准/公式', '审计说明'], dict_rows, [22, 54, 48])
    wb.save(os.path.join(ATT, '附件05_FairWorkweek规则与发布管控口径.xlsx'))


# ============================================================
# 8. 生成交付物（6 Sheet 审计台账）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 发布总览与门禁裁决
    ov_rows = []
    for st in STORE_SUMMARY:
        ov_rows.append([
            st['store'], st['name'], st['tz'], f"{st['slots_full']}/{st['slots_total']}",
            f"{st['eff_assigned']}/{st['req_eff']}", st['gap_headcount'], st['v1_14d_status'],
            st['v1_late_shifts'], f"${st['v1_late_usd']:.2f}", f"${st['chg_pay_usd']:.2f}",
            f"${st['pred_pay_usd']:.2f}", f"{st['clop_consent_cnt']}放行/{st['clop_blocked_cnt']}阻断",
            f"${st['clop_usd']:.2f}", f"${st['total_penalty_usd']:.2f}", f"¥{st['total_penalty_cny']:.2f}",
            f"${st['eff_reg_usd']:.2f}", f"{st['v1_ack_48h']}/8", f"{st['v11_ack_ok']}/{len([p for p in V11_PUSHES if p['store']==st['store']])}",
            st['gate_verdict']
        ])
    # 合计行
    tot_slots = sum(x['slots_total'] for x in STORE_SUMMARY)
    tot_full = sum(x['slots_full'] for x in STORE_SUMMARY)
    tot_req = sum(x['req_eff'] for x in STORE_SUMMARY)
    tot_eff = sum(x['eff_assigned'] for x in STORE_SUMMARY)
    tot_gap = sum(x['gap_headcount'] for x in STORE_SUMMARY)
    tot_late_cnt = sum(x['v1_late_shifts'] for x in STORE_SUMMARY)
    tot_late_usd = round(sum(x['v1_late_usd'] for x in STORE_SUMMARY), 2)
    tot_chg_usd = round(sum(x['chg_pay_usd'] for x in STORE_SUMMARY), 2)
    tot_pred_usd = round(sum(x['pred_pay_usd'] for x in STORE_SUMMARY), 2)
    tot_clop_c = sum(x['clop_consent_cnt'] for x in STORE_SUMMARY)
    tot_clop_b = sum(x['clop_blocked_cnt'] for x in STORE_SUMMARY)
    tot_clop_usd = round(sum(x['clop_usd'] for x in STORE_SUMMARY), 2)
    tot_pen_usd = round(sum(x['total_penalty_usd'] for x in STORE_SUMMARY), 2)
    tot_pen_cny = round(sum(x['total_penalty_cny'] for x in STORE_SUMMARY), 2)
    tot_reg_usd = round(sum(x['eff_reg_usd'] for x in STORE_SUMMARY), 2)
    tot_v1_48 = sum(x['v1_ack_48h'] for x in STORE_SUMMARY)
    tot_v11_ok = sum(x['v11_ack_ok'] for x in STORE_SUMMARY)
    ov_rows.append([
        '全网合计', '北美3合作店汇总', 'PST/EST', f'{tot_full}/{tot_slots}', f'{tot_eff}/{tot_req}',
        tot_gap, '2合规/1迟发(SEA)', tot_late_cnt, f'${tot_late_usd:.2f}', f'${tot_chg_usd:.2f}',
        f'${tot_pred_usd:.2f}', f'{tot_clop_c}放行/{tot_clop_b}阻断', f'${tot_clop_usd:.2f}',
        f'${tot_pen_usd:.2f}', f'¥{tot_pen_cny:.2f}', f'${tot_reg_usd:.2f}',
        f'{tot_v1_48}/24', f'{tot_v11_ok}/{len(V11_PUSHES)}',
        '暂缓全网放行(NY阻断1+SEA迟发/缺槽+待闭环签收4项)'
    ])
    write_table(wb, '发布总览与门禁裁决', '棉朵BloomBaby 北美3店圣诞周（2025-12-22~12-28）排班发布管控总览',
                ['门店', '门店名称', '时区', '满编槽位', '有效人次/需求', '缺编人次', '14天预告校验',
                 '迟发班次数', 'v1.0迟发USD', 'v1.1变更USD', 'Predictability合计USD', 'Clopening明细',
                 'Clopening津贴USD', '违规罚薪合计USD', '折合CNY(7.10)', '有效常规人工USD', 'v1.0 48h签收', 'v1.1 24h确认', '门禁裁决结论'],
                ov_rows, [10, 24, 10, 10, 12, 10, 18, 10, 12, 12, 16, 14, 14, 14, 14, 14, 12, 12, 36])

    # Sheet 2: 14天预告与时区校验
    tz_check_rows = []
    for s in STORES:
        sid = s['store']
        d = STORE_14D[sid]
        s_v1 = [r for r in V1_ROWS if r['store'] == sid]
        late_days = sorted({r['date'] for r in s_v1 if r['late_triggered']})
        tz_check_rows.append([
            sid, s['name'], s['tz'], d['cutoff_local'], d['cutoff_utc'], d['cutoff_bjt'],
            d['publish_local'], d['publish_utc'], d['publish_bjt'], d['diff_hours'],
            d['status'], ','.join(late_days) if late_days else '无(全周7天>=14天)',
            sum(1 for r in s_v1 if r['late_triggered']),
            f"${sum(r['late_pay'] for r in s_v1):.2f}",
            s['note']
        ])
    write_table(wb, '14天预告与时区校验', 'Fair Workweek 14天提前预告跨时区精确核验（PST/EST/UTC/BJT）',
                ['门店', '门店名称', '时区', '红线(本地)', '红线(UTC)', '红线(BJT)',
                 '实发(本地)', '实发(UTC)', '实发(BJT)', '相对红线偏差h', '校验结论',
                 '不足14天班次日', '触发班次数', '迟发罚薪USD', '跨时区边界判定说明'],
                tz_check_rows, [10, 24, 8, 18, 18, 18, 18, 18, 18, 12, 18, 22, 10, 12, 46])

    # Sheet 3: PredictabilityPay核算明细
    pp_rows = []
    # 先列 v1.0 迟发班次明细
    for r in V1_ROWS:
        if r['late_triggered']:
            pp_rows.append([
                'FW-01 v1.0迟发', r['rec_id'], r['store'], r['emp'], r['emp_name'], r['date'],
                r['shift_name'], f"{r['hours']:.1f}h", f"${r['rate']:.2f}", f"提前{r['notice_days']}天(<14天)",
                'v1.0整店迟发40.5h', '不适用', f"1.0 × ${r['rate']:.2f}", f"${r['late_pay']:.2f}",
                f"¥{r['late_pay']*FX_USD_CNY:.2f}", 'SEA-P01 12-10 09:30发布距本班次<14天'
            ])
    # 再列 CHG-01~10
    for c in CHG_EVALS:
        pp_rows.append([
            'FW-02 发布后变更', c['chg'], c['store'], c['emp'], c['emp_name'], c['date'],
            c['shift'], f"{c['orig_h']:.1f}→{c['new_h']:.1f}h(Δ{c['delta_h']:+.1f}h)",
            f"${c['rate']:.2f}", f"{c['lead_h']:.1f}h", c['tier'], c['exempt_note'],
            c['formula'], f"${c['pay_usd']:.2f}", f"¥{c['pay_cny']:.2f}", c['reason']
        ])
    write_table(wb, 'PredictabilityPay核算明细', f'Predictability Pay 全量可复算明细（v1.0迟发11笔+v1.1变更10笔，合计${tot_pred_usd:.2f}）',
                ['规则来源', '单号/班次ID', '门店', '员工ID', '姓名', '班次日期', '班次', '工时变动',
                 '基准时薪', '提前量', '计罚档位', '豁免核验结论', '计算公式', 'Predictability Pay(USD)', '折合CNY(7.10)', '业务说明'],
                pp_rows, [16, 12, 10, 8, 14, 12, 10, 16, 10, 14, 18, 28, 24, 16, 14, 46])

    # Sheet 4: Clopening与槽位覆盖检查
    cl_rows = [[
        p['store'], p['emp'], p['emp_name'], p['prev_date'], p['prev_shift'],
        p['next_date'], p['next_shift'], f"{p['gap_h']:.1f}h", p['consent'], p['consent_id'],
        p['verdict'], f"${p['premium_usd']:.2f}", f"¥{p['premium_usd']*FX_USD_CNY:.2f}"
    ] for p in CLOP_PAIRS]
    write_table(wb, 'Clopening与槽位覆盖', '跨日连续班次Clopening校验（含<10h与10.0h边界）与63槽位覆盖明细',
                ['门店', '员工ID', '姓名', '前日日期', '前日班次', '次日日期', '次日班次', '间隔小时',
                 '书面同意', '协议编号', '合规裁决', 'Clopening津贴USD', '折合CNY(7.10)'],
                cl_rows, [10, 8, 14, 12, 20, 12, 20, 10, 10, 14, 24, 16, 14])
    # 在同一 Sheet 下方追加 63槽位明细（或只列全量63槽位在后面！）
    ws_cl = wb['Clopening与槽位覆盖']
    start_row = ws_cl.max_row + 2
    ws_cl.cell(row=start_row, column=1, value='【附表】63个店日班次槽v1.1有效覆盖全量审计明细（共63槽）').font = openpyxl.styles.Font(bold=True, size=11)
    hdr_row = start_row + 1
    slot_hdrs = ['槽位ID', '门店', '日期', '星期', '班次', '时段', 'v1.0需求', 'v1.0实排', 'v1.1核定需求', 'v1.1有效人数', '有效在岗员工', '阻断人员', '缺编人数']
    for ci, h in enumerate(slot_hdrs, 1):
        ws_cl.cell(row=hdr_row, column=ci, value=h)
    style_header(ws_cl, hdr_row, len(slot_hdrs))
    for x in SLOTS:
        ws_cl.append([
            x['slot_id'], x['store'], x['date'], x['weekday'], x['shift_name'], x['time_range'],
            x['req_v1'], x['v1_assigned'], x['req_eff'], x['eff_assigned'], x['eff_list'],
            x['blocked_list'], x['gap']
        ])
    wrap_all(ws_cl, min_row=2)

    # Sheet 5: 跨时区多语种推送闭环
    push_rows = []
    for p in V1_PUSHES:
        push_rows.append([
            'v1.0首推(48h SLA)', p['store'], p['tz'], p['emp'], p['emp_name'],
            p['pref_lang'], p['sent_lang'], p['lang_match'], p['push_local'], p['delivery'],
            p['ack_status'], p['ack_local'], str(p['ack_delay_h']), p['sla_48h'], p['issue']
        ])
    for p in V11_PUSHES:
        push_rows.append([
            f"v1.1变更({p['chg']})", p['store'], p['tz'], p['emp'], p['emp_name'],
            p['pref_lang'], p['sent_lang'], '是', p['notice_local'], p['delivery'],
            p['ack_status'], p['ack_local'], str(p['ack_delay_h']), p['sla_24h'], p['issue']
        ])
    write_table(wb, '跨时区多语种推送闭环', 'v1.0全员24人 + v1.1变更10单 多语种推送与签收SLA跟踪',
                ['批次/单号', '门店', '时区', '员工ID', '姓名', '母语偏好', '实发语种', '语种匹配',
                 '推送时间(本地)', '送达状态', '签收/确认状态', '签收时间(本地)', '耗时h', 'SLA判定', '异常处置与追签闭环'],
                push_rows, [16, 10, 8, 8, 14, 10, 10, 10, 18, 10, 14, 18, 8, 16, 46])

    # Sheet 6: 口径说明与数据血缘
    cal_rows = [
        ['14天提前预告红线(FW-01)', '排班周首日前第14日17:00门店当地时间（2025-12-08 17:00 PST/EST）；迟发班次按1.0×基准时薪计罚', '附件01/05'],
        ['Predictability Pay(FW-02)', '[24h,336h)增/改1.0×时薪、减/消0.5×失工时×时薪；<24h增/改2.0×时薪、减/消1.0×失工时×时薪；E1~E4豁免须书面确认', '附件03/05'],
        ['Clopening红线(FW-03)', '跨日休息<10.0h无书面同意一票阻断(BLOCK)；有书面同意计发$100/次津贴；恰好10.0h合规放行', '附件02/05'],
        ['复合事件独立计罚(FW-04)', 'SEA-P01 CHG-10(E18 12-22晚班)既因v1.0迟发计$24.00，又因v1.1<24h减2h计$48.00，不相互抵扣', '附件03/05'],
        ['推送语种与SLA(FW-05)', '模板须匹配en-US/es-US/zh-CN；v1.0 48h内送达签收（21/24=87.5%）；v1.1 24h确认（8/10达标，1拒签1待签）', '附件04/05'],
        ['货币汇率与周工时(FW-07/08)', '全员有效周工时均<40h（无FLSA加班费）；所有USD费用按品牌基准汇率7.10折算CNY', '附件02/05'],
    ]
    write_table(wb, '口径说明与数据血缘', 'Fair Workweek 合规指标口径与数据溯源说明',
                ['口径项目', '公式/判定规则', '依据来源'], cal_rows, [24, 90, 18])

    wb.save(os.path.join(DEL, '北美门店圣诞周排班发布管控与合规审计台账.xlsx'))


def build_stats():
    total_v1_late_usd = round(sum(x['v1_late_usd'] for x in STORE_SUMMARY), 2)
    total_chg_usd = round(sum(x['chg_pay_usd'] for x in STORE_SUMMARY), 2)
    total_pred_usd = round(total_v1_late_usd + total_chg_usd, 2)
    total_clop_usd = round(sum(x['clop_usd'] for x in STORE_SUMMARY), 2)
    total_pen_usd = round(total_pred_usd + total_clop_usd, 2)
    total_pen_cny = round(total_pen_usd * FX_USD_CNY, 2)
    total_reg_usd = round(sum(x['eff_reg_usd'] for x in STORE_SUMMARY), 2)
    total_reg_cny = round(total_reg_usd * FX_USD_CNY, 2)
    total_reg_hours = round(sum(x['eff_reg_hours'] for x in STORE_SUMMARY), 2)

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 北美3合作店（LA-P01/NY-P01/SEA-P01）圣诞周排班发布与Fair Workweek合规管控',
        week='2025-12-22~2025-12-28',
        fx_usd_cny=FX_USD_CNY,
        stores_count=len(STORES),
        employees_count=len(EMPLOYEES),
        slots_total=len(SLOTS),
        slots_full=sum(1 for x in SLOTS if x['gap'] == 0),
        slots_gap_list=[x['slot_id'] for x in SLOTS if x['gap'] > 0],
        v1_assignments_count=len(V1_ROWS),
        req_v1_total=sum(x['req_v1'] for x in SLOTS),
        req_eff_total=sum(x['req_eff'] for x in SLOTS),
        eff_assigned_total=sum(x['eff_assigned'] for x in SLOTS),
        gap_headcount_total=sum(x['gap'] for x in SLOTS),
        advance_14d=STORE_14D,
        v1_late_shifts_total=sum(x['v1_late_shifts'] for x in STORE_SUMMARY),
        v1_late_usd_total=total_v1_late_usd,
        changes={c['chg']: dict(
            store=c['store'], emp=c['emp'], date=c['date'], action=c['action'],
            lead_h=c['lead_h'], delta_h=c['delta_h'], rate=c['rate'],
            exempt=c['exempt'], tier=c['tier'], pay_usd=c['pay_usd'], pay_cny=c['pay_cny']
        ) for c in CHG_EVALS},
        chg_pay_usd_total=total_chg_usd,
        predictability_pay_usd_total=total_pred_usd,
        predictability_pay_cny_total=round(total_pred_usd * FX_USD_CNY, 2),
        clopening_pairs=CLOP_PAIRS,
        clopening_consent_count=sum(1 for p in CLOP_PAIRS if p['premium_usd'] > 0),
        clopening_blocked_count=sum(1 for p in CLOP_PAIRS if p['blocked']),
        clopening_boundary_10h_count=sum(1 for p in CLOP_PAIRS if p['gap_h'] == 10.0),
        clopening_premium_usd_total=total_clop_usd,
        clopening_premium_cny_total=round(total_clop_usd * FX_USD_CNY, 2),
        total_compliance_penalty_usd=total_pen_usd,
        total_compliance_penalty_cny=total_pen_cny,
        eff_reg_hours_total=total_reg_hours,
        eff_reg_usd_total=total_reg_usd,
        eff_reg_cny_total=total_reg_cny,
        penalty_to_labor_pct=round(total_pen_usd / total_reg_usd * 100, 2),
        push_v1=dict(
            total=len(V1_PUSHES),
            on_time_48h=sum(1 for p in V1_PUSHES if p['sla_48h'] == '达标'),
            late_ack=sum(1 for p in V1_PUSHES if p['ack_status'] == '逾期签收'),
            unacked=sum(1 for p in V1_PUSHES if p['ack_status'] == '未签收'),
            lang_mismatch=[p['emp'] for p in V1_PUSHES if p['lang_match'] != '是'],
            delivery_failed=[p['emp'] for p in V1_PUSHES if p['delivery'] != '已送达'],
        ),
        push_v11=dict(
            total=len(V11_PUSHES),
            confirmed_24h=sum(1 for p in V11_PUSHES if p['sla_24h'] == '达标'),
            disputed_overdue=[p['chg'] for p in V11_PUSHES if p['sla_24h'] == '超时未确认'],
            pending_within_24h=[p['chg'] for p in V11_PUSHES if p['sla_24h'] == '24h窗口内待确认'],
        ),
        store_summary={x['store']: x for x in STORE_SUMMARY},
        max_emp_weekly_hours=max(x['hours'] for x in EMP_WEEKLY),
    )
    # 清理 date 对象确保可 JSON 序列化
    for sid in stats['advance_14d']:
        stats['advance_14d'][sid].pop('pub_local_date', None)
    return stats


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('slots:', f"{stats['slots_full']}/{stats['slots_total']}", 'gaps:', stats['slots_gap_list'],
          'eff_assigned:', f"{stats['eff_assigned_total']}/{stats['req_eff_total']}")
    print('v1_late:', stats['v1_late_shifts_total'], 'shifts $', stats['v1_late_usd_total'],
          '| chg_pay $', stats['chg_pay_usd_total'], '| total_pred $', stats['predictability_pay_usd_total'])
    print('clopening: consent=', stats['clopening_consent_count'], 'blocked=', stats['clopening_blocked_count'],
          'boundary10h=', stats['clopening_boundary_10h_count'], 'premium $', stats['clopening_premium_usd_total'])
    print('TOTAL PENALTY:', f"${stats['total_compliance_penalty_usd']:.2f}", f"¥{stats['total_compliance_penalty_cny']:.2f}",
          '| reg_usd:', f"${stats['eff_reg_usd_total']:.2f}", '| max_emp_h:', stats['max_emp_weekly_hours'])
    print('push_v1:', stats['push_v1'], '| push_v11:', stats['push_v11'])


if __name__ == '__main__':
    main()
