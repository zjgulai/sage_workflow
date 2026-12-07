#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037473922387775 发布门店排班计划（P2 meta_hit=false）
# 场景：棉朵BloomBaby国内2直营旗舰店（SH-S01上海旗舰店、CD-S01成都旗舰店）
# 常态周（2025-11-17~2025-11-23，28名员工×7天，CNY口径）排班计划发布管控：
#   1) 发布前6项硬门禁终审（劳动合规清零/核心槽位零缺口/工时预算达标/可用时段闭环/调休审批齐全/资质证书有效）
#   2) 48h员工签收回执率追踪与未签收催办名单（2025-11-12 10:00推送 -> 2025-11-14 10:00关闸盘点）
#   3) 发布窗口期5笔换班/替班申请联审闭环（SW-01~SW-05）
# 与T6（北美3店圣诞周Fair Workweek 14天预告Predictability Pay罚薪）、
# T8（双12大促前夜突发异常v1.0->v1.1紧急重发）完全区分。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import sys
from datetime import datetime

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

TID = '7709037473922387775'
PERIOD_START = '2025-11-17'
PERIOD_END = '2025-11-23'
WARN_CERT_END = '2025-12-07'  # 周期后14天内到期视为临期预警
PUSH_TIME = '2025-11-12 10:00'
AUDIT_TIME = '2025-11-14 10:00'
SWAP_DEADLINE = '2025-11-16 18:00'

DATES = [
    ('2025-11-17', '周一', '平日'),
    ('2025-11-18', '周二', '平日'),
    ('2025-11-19', '周三', '平日'),
    ('2025-11-20', '周四', '平日'),
    ('2025-11-21', '周五', '周末'),
    ('2025-11-22', '周六', '周末'),
    ('2025-11-23', '周日', '周末'),
]
DATE_LIST = [d[0] for d in DATES]
DAY_TYPE = {d[0]: d[2] for d in DATES}
DAY_LABEL = {d[0]: f'{d[0][5:]}({d[1]})' for d in DATES}

STORES = {
    'SH-S01': dict(
        name='上海旗舰店', city='上海', open_hours='09:30-21:30',
        hour_budget=540.0, cost_budget=21000.00, warn_ratio=0.95,
    ),
    'CD-S01': dict(
        name='成都旗舰店', city='成都', open_hours='09:30-21:30',
        hour_budget=460.0, cost_budget=18500.00, warn_ratio=0.95,
    ),
}

# 班次字典（分钟偏移：相对当日00:00，便于精确计算跨夜班次间隔）
SHIFTS = {
    'M':   dict(name='早班', start='09:00', end='17:30', meal=0.5, paid=8.0, s_min=9*60, e_min=17*60+30, emp_types='全职'),
    'D':   dict(name='中班', start='11:00', end='19:30', meal=0.5, paid=8.0, s_min=11*60, e_min=19*60+30, emp_types='全职'),
    'E':   dict(name='晚班', start='14:00', end='22:30', meal=0.5, paid=8.0, s_min=14*60, e_min=22*60+30, emp_types='全职'),
    'P4':  dict(name='兼职晚峰班', start='17:30', end='21:30', meal=0.0, paid=4.0, s_min=17*60+30, e_min=21*60+30, emp_types='兼职'),
    'OFF': dict(name='休息', start='-', end='-', meal=0.0, paid=0.0, s_min=None, e_min=None, emp_types='全职/兼职'),
    'LV':  dict(name='已批调休/年假', start='-', end='-', meal=0.0, paid=0.0, s_min=None, e_min=None, emp_types='全职'),
}

# 岗位要求资质映射
ROLE_NAMES = {
    'MGR': '店长/值班主管',
    'ADV': '母婴顾问',
    'CSH': '收银专员',
    'STK': '理货与O2O打包',
}
REQUIRED_CERTS = {
    'MGR': ['健康证', '门店管理与消防安全证'],
    'ADV': ['健康证', '母婴顾问上岗证'],
    'CSH': ['健康证', 'POS收银与合规培训证'],
    'STK': ['健康证'],
}

# ============================================================
# 主数据：28名员工（SH-S01 15人 E01~E15 + CD-S01 13人 E16~E28）
# ============================================================
EMPLOYEES = [
    # ---------- SH-S01 上海旗舰店（15人） ----------
    dict(id='E01', name='林致远', store='SH-S01', role='MGR', title='店长', etype='全职', rate=65.0, cap=48.0, hire='2022-04-12', phone='13816010001',
         certs=[('健康证', 'SH-JK-2025011', '2025-01-10', '2026-01-09'),
                ('门店管理与消防安全证', 'SH-XF-2024001', '2024-06-01', '2026-05-31'),
                ('POS收银与合规培训证', 'SH-POS-2024001', '2024-06-01', '2026-05-31')],
         shifts=['M', 'M', 'OFF', 'M', 'M', 'M', 'OFF'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 11:18', '确认周排班无误')),
    dict(id='E02', name='周晓萌', store='SH-S01', role='MGR', title='值班主管', etype='全职', rate=50.0, cap=48.0, hire='2023-03-20', phone='13816010002',
         certs=[('健康证', 'SH-JK-2025012', '2025-02-15', '2026-02-14'),
                ('门店管理与消防安全证', 'SH-XF-2024002', '2024-07-10', '2026-07-09'),
                ('POS收银与合规培训证', 'SH-POS-2024002', '2024-07-10', '2026-07-09')],
         shifts=['E', 'E', 'E', 'OFF', 'OFF', 'E', 'E'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 13:05', '已核对晚班安排')),
    dict(id='E03', name='沈佳宁', store='SH-S01', role='MGR', title='值班主管', etype='全职', rate=50.0, cap=48.0, hire='2023-08-08', phone='13816010003',
         certs=[('健康证', 'SH-JK-2025013', '2025-03-01', '2026-02-28'),
                ('门店管理与消防安全证', 'SH-XF-2024003', '2024-08-01', '2026-07-31')],
         shifts=['OFF', 'OFF', 'M', 'E', 'E', 'D', 'M'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 14:22', '收到确认')),
    dict(id='E04', name='陈思琪', store='SH-S01', role='ADV', title='母婴顾问', etype='全职', rate=38.0, cap=48.0, hire='2023-11-01', phone='13816010004',
         certs=[('健康证', 'SH-JK-2025014', '2025-04-12', '2026-04-11'),
                ('母婴顾问上岗证', 'SH-ADV-2024011', '2024-05-01', '2026-04-30')],
         # 门禁1A缺陷：11-18(周二)晚班E -> 11-19(周三)早班M，间隔10.5h < 11h
         shifts=['OFF', 'E', 'M', 'M', 'M', 'OFF', 'M'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 16:40', '已确认')),
    dict(id='E05', name='顾若琳', store='SH-S01', role='ADV', title='母婴顾问', etype='全职', rate=38.0, cap=48.0, hire='2024-02-19', phone='13816010005',
         certs=[('健康证', 'SH-JK-2025015', '2025-05-06', '2026-05-05'),
                ('母婴顾问上岗证', 'SH-ADV-2024012', '2024-06-15', '2026-06-14')],
         # SW-01申请人：11-19 M 与 E06 11-19 E 互换；11-20 D（间隔12.5h>=11h）
         shifts=['E', 'OFF', 'M', 'D', 'E', 'E', 'OFF'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-13 09:12', '已签收，拟申请周三与若涵换班')),
    dict(id='E06', name='唐若涵', store='SH-S01', role='ADV', title='母婴顾问', etype='全职', rate=38.0, cap=48.0, hire='2024-05-10', phone='13816010006',
         certs=[('健康证', 'SH-JK-2025016', '2025-04-20', '2026-04-19'),
                ('母婴顾问上岗证', 'SH-ADV-2024013', '2024-09-01', '2026-08-31')],
         # SW-01互换对象：11-18 M, 11-19 E -> M, 11-20 OFF
         shifts=['M', 'M', 'E', 'OFF', 'OFF', 'M', 'E'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-13 10:08', '已确认')),
    dict(id='E07', name='陆敏', store='SH-S01', role='ADV', title='兼职母婴顾问', etype='兼职', rate=32.0, cap=24.0, hire='2025-03-01', phone='13816010007',
         certs=[('健康证', 'SH-JK-2025017', '2025-03-10', '2026-03-09'),
                ('母婴顾问上岗证', 'SH-ADV-2025014', '2025-03-15', '2026-03-14')],
         # 门禁4缺陷：周三(11-19)申报不可用，却被排P4；且48h未读未签
         shifts=['OFF', 'OFF', 'P4', 'P4', 'P4', 'P4', 'P4'],
         avail=('已提交', ['17:00-22:00', '17:00-22:00', '不可用', '17:00-22:00', '17:00-22:00', '全天可用', '全天可用']),
         receipt=('未读未签', '-', '尚未打开排班消息')),
    dict(id='E08', name='许嘉怡', store='SH-S01', role='CSH', title='收银专员', etype='全职', rate=34.0, cap=48.0, hire='2023-07-15', phone='13816010008',
         certs=[('健康证', 'SH-JK-2025018', '2025-01-20', '2026-01-19'),
                ('POS收银与合规培训证', 'SH-POS-2024021', '2024-08-12', '2026-08-11')],
         # SW-04申请人：11-23(周日) M 申请由理货E13替班（E13无POS证）
         shifts=['M', 'OFF', 'E', 'E', 'OFF', 'M', 'M'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 17:50', '已签收')),
    dict(id='E09', name='宋子墨', store='SH-S01', role='CSH', title='收银专员', etype='全职', rate=34.0, cap=48.0, hire='2024-01-08', phone='13816010009',
         certs=[('健康证', 'SH-JK-2025019', '2025-02-08', '2026-02-07'),
                ('POS收银与合规培训证', 'SH-POS-2024022', '2024-10-01', '2026-09-30')],
         # 边界判例：周一~周六48h，持有有效加班审批单OT-202511-001；但48h已读未签（核心岗位未签）
         shifts=['M', 'M', 'M', 'M', 'M', 'E', 'OFF'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已读未签', '-', '11-13 18:20已查看排班但未点确认')),
    dict(id='E10', name='何书瑶', store='SH-S01', role='CSH', title='兼职收银专员', etype='兼职', rate=28.0, cap=24.0, hire='2025-05-12', phone='13816010010',
         certs=[('健康证', 'SH-JK-2025020', '2025-05-10', '2026-05-09'),
                ('POS收银与合规培训证', 'SH-POS-2025023', '2025-05-15', '2026-05-14')],
         shifts=['P4', 'P4', 'OFF', 'OFF', 'P4', 'OFF', 'P4'],
         avail=('已提交', ['17:00-22:00']*5 + ['全天可用', '全天可用']),
         receipt=('已签收', '2025-11-13 12:15', '已确认晚峰排班')),
    dict(id='E11', name='赵天宇', store='SH-S01', role='STK', title='理货与O2O专员', etype='全职', rate=32.0, cap=48.0, hire='2023-09-01', phone='13816010011',
         # 门禁6A缺陷：健康证2025-11-15已过期（排班周开始前即失效）
         certs=[('健康证', 'SH-JK-2024031', '2024-11-16', '2025-11-15')],
         shifts=['OFF', 'E', 'E', 'OFF', 'M', 'M', 'E'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 18:02', '已签收')),
    dict(id='E12', name='钱伟杰', store='SH-S01', role='STK', title='理货与O2O专员', etype='全职', rate=32.0, cap=48.0, hire='2024-03-15', phone='13816010012',
         certs=[('健康证', 'SH-JK-2025022', '2025-03-20', '2026-03-19')],
         # 门禁5缺陷：11-20(周四)已批调休LV-202511-003，但排班误排M；且48h签收为异议待处理
         shifts=['M', 'M', 'OFF', 'M', 'E', 'OFF', 'M'],
         avail=('已提交', ['全天可用']*7),
         receipt=('异议待处理', '2025-11-13 11:04', '本人11-20调休已批但班表错排早班M，拒签待更正')),
    dict(id='E13', name='孙浩然', store='SH-S01', role='STK', title='理货与O2O专员', etype='全职', rate=32.0, cap=48.0, hire='2024-06-20', phone='13816010013',
         # SW-04拟替班人：仅持健康证（无POS收银证），周工时40h且11-23为OFF
         certs=[('健康证', 'SH-JK-2025023', '2025-06-18', '2026-06-17')],
         shifts=['E', 'OFF', 'M', 'E', 'D', 'D', 'OFF'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 19:30', '已签收')),
    dict(id='E14', name='吴思远', store='SH-S01', role='STK', title='兼职理货专员', etype='兼职', rate=26.0, cap=24.0, hire='2025-04-01', phone='13816010014',
         certs=[('健康证', 'SH-JK-2025024', '2025-04-01', '2026-03-31')],
         # 边界判例：6*P4=24.0h卡线PASS；但SW-02拟接替E15周日P4将达28h且连班7天->驳回
         shifts=['P4', 'P4', 'P4', 'P4', 'P4', 'P4', 'OFF'],
         avail=('已提交', ['17:00-22:00']*5 + ['全天可用', '全天可用']),
         receipt=('已签收', '2025-11-13 14:45', '确认')),
    dict(id='E15', name='郑雨桐', store='SH-S01', role='STK', title='兼职理货专员', etype='兼职', rate=26.0, cap=24.0, hire='2025-06-15', phone='13816010015',
         certs=[('健康证', 'SH-JK-2025025', '2025-06-12', '2026-06-11')],
         # SW-02申请人：11-23周日P4申请转由E14替班
         shifts=['OFF', 'P4', 'OFF', 'P4', 'OFF', 'P4', 'P4'],
         avail=('已提交', ['17:00-22:00']*5 + ['全天可用', '全天可用']),
         receipt=('已签收', '2025-11-13 15:10', '已确认，周日拟申请与吴思远替班')),

    # ---------- CD-S01 成都旗舰店（13人） ----------
    dict(id='E16', name='罗景行', store='CD-S01', role='MGR', title='店长', etype='全职', rate=65.0, cap=48.0, hire='2022-09-10', phone='13980020016',
         certs=[('健康证', 'CD-JK-2025001', '2025-02-01', '2026-01-31'),
                ('门店管理与消防安全证', 'CD-XF-2024001', '2024-09-01', '2026-08-31'),
                ('POS收银与合规培训证', 'CD-POS-2024001', '2024-09-01', '2026-08-31')],
         shifts=['M', 'M', 'OFF', 'M', 'M', 'M', 'OFF'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 10:45', '成都店长已确认')),
    dict(id='E17', name='杨清妍', store='CD-S01', role='MGR', title='值班主管', etype='全职', rate=50.0, cap=48.0, hire='2023-05-18', phone='13980020017',
         certs=[('健康证', 'CD-JK-2025002', '2025-03-05', '2026-03-04'),
                ('门店管理与消防安全证', 'CD-XF-2024002', '2024-10-10', '2026-10-09')],
         shifts=['E', 'E', 'E', 'OFF', 'OFF', 'E', 'E'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 12:30', '确认晚班安排')),
    dict(id='E18', name='徐明哲', store='CD-S01', role='MGR', title='值班主管', etype='全职', rate=50.0, cap=48.0, hire='2024-01-12', phone='13980020018',
         certs=[('健康证', 'CD-JK-2025003', '2025-04-08', '2026-04-07'),
                ('门店管理与消防安全证', 'CD-XF-2024003', '2024-11-01', '2026-10-31')],
         shifts=['OFF', 'OFF', 'M', 'E', 'E', 'D', 'M'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 15:20', '已确认')),
    dict(id='E19', name='高雅文', store='CD-S01', role='ADV', title='母婴顾问', etype='全职', rate=38.0, cap=48.0, hire='2023-10-09', phone='13980020019',
         # 门禁6B缺陷：母婴顾问上岗证2025-11-20周中失效（11-21/22/23仍被排班）
         certs=[('健康证', 'CD-JK-2025004', '2025-05-12', '2026-05-11'),
                ('母婴顾问上岗证', 'CD-ADV-2023009', '2023-11-21', '2025-11-20')],
         shifts=['M', 'M', 'M', 'E', 'OFF', 'D', 'OFF'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 16:05', '已确认')),
    dict(id='E20', name='邓心怡', store='CD-S01', role='ADV', title='母婴顾问', etype='全职', rate=38.0, cap=48.0, hire='2024-04-02', phone='13980020020',
         certs=[('健康证', 'CD-JK-2025005', '2025-06-01', '2026-05-31'),
                ('母婴顾问上岗证', 'CD-ADV-2024010', '2024-06-01', '2026-05-31')],
         # SW-03申请人：11-21 E 与 E21 11-21 M 互换
         shifts=['E', 'OFF', 'OFF', 'M', 'E', 'E', 'E'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-13 08:50', '已签收')),
    dict(id='E21', name='梁诗雨', store='CD-S01', role='ADV', title='母婴顾问', etype='全职', rate=38.0, cap=48.0, hire='2024-07-11', phone='13980020021',
         certs=[('健康证', 'CD-JK-2025006', '2025-07-05', '2026-07-04'),
                ('母婴顾问上岗证', 'CD-ADV-2024011', '2024-08-01', '2026-07-31')],
         # SW-03互换对象：11-21 M -> E 后，11-22 M 仅间隔10.5h < 11h -> 驳回
         shifts=['OFF', 'E', 'E', 'OFF', 'M', 'M', 'M'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-13 09:40', '已确认')),
    dict(id='E22', name='胡俊凯', store='CD-S01', role='CSH', title='收银专员', etype='全职', rate=34.0, cap=48.0, hire='2023-12-01', phone='13980020022',
         certs=[('健康证', 'CD-JK-2025007', '2025-03-18', '2026-03-17'),
                ('POS收银与合规培训证', 'CD-POS-2024015', '2024-07-20', '2026-07-19')],
         # 门禁5正面判例：11-22(周六)合法已批调休LV-202511-004，标LV；出勤4天32h
         shifts=['OFF', 'E', 'E', 'E', 'OFF', 'LV', 'M'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 17:12', '周六调休已正常标LV，确认')),
    dict(id='E23', name='潘子轩', store='CD-S01', role='CSH', title='收银专员', etype='全职', rate=34.0, cap=48.0, hire='2024-03-10', phone='13980020023',
         certs=[('健康证', 'CD-JK-2025008', '2025-04-01', '2026-03-31'),
                ('POS收银与合规培训证', 'CD-POS-2024016', '2024-09-15', '2026-09-14')],
         # 门禁1B缺陷：周一~周六48h含8h加班但无加班审批单；且48h已读未签（核心岗位未签）
         shifts=['M', 'M', 'M', 'M', 'M', 'M', 'OFF'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已读未签', '-', '11-13 20:10已读未确认')),
    dict(id='E24', name='廖可欣', store='CD-S01', role='CSH', title='兼职收银专员', etype='兼职', rate=28.0, cap=24.0, hire='2025-04-20', phone='13980020024',
         certs=[('健康证', 'CD-JK-2025009', '2025-04-18', '2026-04-17'),
                ('POS收银与合规培训证', 'CD-POS-2025017', '2025-04-25', '2026-04-24')],
         # 11-22(周六)OFF，导致CD-S01周六晚间收银槽位0人缺口1人（门禁2缺陷）
         shifts=['P4', 'OFF', 'OFF', 'P4', 'P4', 'OFF', 'P4'],
         avail=('已提交', ['17:00-22:00']*5 + ['全天可用', '全天可用']),
         receipt=('已签收', '2025-11-13 11:30', '已确认')),
    dict(id='E25', name='曾志强', store='CD-S01', role='STK', title='理货与O2O专员', etype='全职', rate=32.0, cap=48.0, hire='2023-11-15', phone='13980020025',
         # 门禁6临期预警PASS：健康证2025-11-28到期（覆盖至11-23，14天内临期预警）
         certs=[('健康证', 'CD-JK-2024041', '2024-11-29', '2025-11-28')],
         shifts=['M', 'E', 'OFF', 'OFF', 'M', 'M', 'M'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-12 20:05', '已签收')),
    dict(id='E26', name='肖宇航', store='CD-S01', role='STK', title='理货与O2O专员', etype='全职', rate=32.0, cap=48.0, hire='2024-02-28', phone='13980020026',
         # SW-05顶班人：持双证（健康证+POS收银证），周工时40h，11-22为OFF，申请加班顶替周六晚班E收银（+384元不超预算）
         certs=[('健康证', 'CD-JK-2025010', '2025-02-20', '2026-02-19'),
                ('POS收银与合规培训证', 'CD-POS-2024028', '2024-10-15', '2026-10-14')],
         shifts=['OFF', 'M', 'M', 'M', 'E', 'OFF', 'E'],
         avail=('已提交', ['全天可用']*7),
         receipt=('已签收', '2025-11-13 13:15', '已确认，周六可配合加班顶岗收银')),
    dict(id='E27', name='袁梦琪', store='CD-S01', role='STK', title='兼职理货专员', etype='兼职', rate=26.0, cap=24.0, hire='2025-05-01', phone='13980020027',
         certs=[('健康证', 'CD-JK-2025011', '2025-04-28', '2026-04-27')],
         # 6*P4=24.0h卡线PASS
         shifts=['P4', 'OFF', 'P4', 'P4', 'P4', 'P4', 'P4'],
         avail=('已提交', ['17:00-22:00']*5 + ['全天可用', '全天可用']),
         receipt=('已签收', '2025-11-13 16:00', '已确认')),
    dict(id='E28', name='蒋一鸣', store='CD-S01', role='STK', title='兼职理货专员', etype='兼职', rate=26.0, cap=24.0, hire='2025-08-01', phone='13980020028',
         certs=[('健康证', 'CD-JK-2025012', '2025-07-28', '2026-07-27')],
         # 门禁4B缺陷：未提交可用时段却被排11-21(周五) P4；且48h未读未签
         shifts=['OFF', 'OFF', 'OFF', 'OFF', 'P4', 'OFF', 'OFF'],
         avail=('未提交', ['未提交']*7),
         receipt=('未读未签', '-', '未提交可用时段且未确认排班')),
]

# 审批台账（调休 + 加班预审）
APPROVALS = [
    ('OT-202511-001', '加班预审', 'E09', '宋子墨', 'SH-S01', '2025-11-22', 8.0, '已批准', '林致远(店长)', '2025-11-11 16:20'),
    ('LV-202511-003', '调休申请', 'E12', '钱伟杰', 'SH-S01', '2025-11-20', 8.0, '已批准', '林致远(店长)', '2025-11-10 14:10'),
    ('LV-202511-004', '调休申请', 'E22', '胡俊凯', 'CD-S01', '2025-11-22', 8.0, '已批准', '罗景行(店长)', '2025-11-11 11:30'),
    ('LV-202511-005', '调休申请', 'E08', '许嘉怡', 'SH-S01', '2025-11-18', 8.0, '待审批', '林致远(店长)', '-'),
]

# 5笔换班/替班申请
SWAPS = [
    dict(id='SW-01', apply_time='2025-11-13 09:20', store='SH-S01', stype='同岗班次互换',
         emp_a='E05', emp_b='E06', date='2025-11-19', shift_a_new='E', shift_b_new='M',
         reason='顾若琳周三上午家庭事务，与唐若涵周三早晚班对调'),
    dict(id='SW-02', apply_time='2025-11-13 15:25', store='SH-S01', stype='兼职单向替班',
         emp_a='E15', emp_b='E14', date='2025-11-23', shift_a_new='OFF', shift_b_new='P4',
         reason='郑雨桐周日请私事，申请由兼职同事吴思远替班周日P4'),
    dict(id='SW-03', apply_time='2025-11-13 16:10', store='CD-S01', stype='同岗班次互换',
         emp_a='E20', emp_b='E21', date='2025-11-21', shift_a_new='M', shift_b_new='E',
         reason='邓心怡周五傍晚聚餐，申请与梁诗雨周五早晚班互换'),
    dict(id='SW-04', apply_time='2025-11-13 18:05', store='SH-S01', stype='跨岗单向替班',
         emp_a='E08', emp_b='E13', date='2025-11-23', shift_a_new='OFF', shift_b_new='M',
         reason='许嘉怡周日有事，申请由全职理货孙浩然替班早班收银M'),
    dict(id='SW-05', apply_time='2025-11-14 09:10', store='CD-S01', stype='跨岗持证补位加班',
         emp_a='E22', emp_b='E26', date='2025-11-22', shift_a_new='LV', shift_b_new='E',
         reason='胡俊凯周六已批调休留空收银晚班，全职理货肖宇航(持POS收银证)申请周六加班补位晚班E'),
]

EMP_MAP = {e['id']: e for e in EMPLOYEES}

# ============================================================
# 核心计算引擎：从零审计 6项门禁 + 48h签收 + 5笔换班
# ============================================================
def parse_avail_window(text):
    if text in ('不可用', '未提交'):
        return None
    if text == '全天可用':
        return (0, 24 * 60)
    a, b = text.split('-')
    ah, am = map(int, a.split(':'))
    bh, bm = map(int, b.split(':'))
    return (ah * 60 + am, bh * 60 + bm)


def max_consecutive_workdays(shifts):
    best = cur = 0
    for s in shifts:
        if SHIFTS[s]['paid'] > 0:
            cur += 1
            best = max(best, cur)
        else:
            cur = 0
    return best


def calc_emp_hours_and_cost(e, shifts_override=None):
    sh = shifts_override if shifts_override is not None else e['shifts']
    total_h = sum(SHIFTS[s]['paid'] for s in sh)
    if e['etype'] == '全职':
        reg_h = min(total_h, 40.0)
        ot_h = max(0.0, total_h - 40.0)
        cost = reg_h * e['rate'] + ot_h * e['rate'] * 1.5
    else:
        reg_h = total_h
        ot_h = 0.0
        cost = total_h * e['rate']
    return total_h, reg_h, ot_h, round(cost, 2)


def audit_gate1():
    """Gate 1: 劳动合规清零（日工时/周工时及加班审批/班次间隔>=11h/连续天数<=6/兼职<=24h）。"""
    violations = []
    boundary_notes = []
    ot_approved_emp = {a[2]: a[0] for a in APPROVALS if a[1] == '加班预审' and a[7] == '已批准'}

    for e in EMPLOYEES:
        sh = e['shifts']
        total_h, _, ot_h, _ = calc_emp_hours_and_cost(e)
        max_consec = max_consecutive_workdays(sh)

        # L1 日工时<=10h（兼职单日<=4h）
        for idx, s in enumerate(sh):
            h = SHIFTS[s]['paid']
            if h > 10.0 or (e['etype'] == '兼职' and h > 4.0):
                violations.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'], rule='L1日工时上限',
                    date=DATE_LIST[idx], detail=f'{DATE_LIST[idx]}排{s}({h}h)超单日上限',
                ))

        # L2/L5 周工时上限 & 加班审批
        if e['etype'] == '兼职':
            if total_h > 24.0:
                violations.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'], rule='L2/L5非全日制周工时',
                    date='全周', detail=f'兼职周工时{total_h:.1f}h > 24.0h上限',
                ))
            elif total_h == 24.0:
                boundary_notes.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'],
                    detail=f'兼职周工时{total_h:.1f}h（卡线24h上限，合规PASS）',
                ))
        else:
            if total_h > 48.0:
                violations.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'], rule='L2全职周工时硬红线',
                    date='全周', detail=f'全职周工时{total_h:.1f}h > 48.0h绝对红线',
                ))
            elif ot_h > 0:
                if e['id'] in ot_approved_emp:
                    boundary_notes.append(dict(
                        store=e['store'], emp=e['id'], name=e['name'],
                        detail=f'全职周工时{total_h:.1f}h含{ot_h:.1f}h加班，持有效审批单{ot_approved_emp[e["id"]]}（合规PASS）',
                    ))
                else:
                    violations.append(dict(
                        store=e['store'], emp=e['id'], name=e['name'], rule='L2无批复加班',
                        date='全周', detail=f'全职周工时{total_h:.1f}h含{ot_h:.1f}h加班，审批台账无已批加班单',
                    ))

        # L3 相邻班次连续休息间隔>=11h
        for i in range(len(sh) - 1):
            s1, s2 = SHIFTS[sh[i]], SHIFTS[sh[i + 1]]
            if s1['e_min'] is not None and s2['s_min'] is not None:
                gap_h = (24 * 60 - s1['e_min'] + s2['s_min']) / 60.0
                if gap_h < 11.0:
                    violations.append(dict(
                        store=e['store'], emp=e['id'], name=e['name'], rule='L3连续休息间隔<11h',
                        date=f'{DATE_LIST[i]}->{DATE_LIST[i+1]}',
                        detail=f'{DATE_LIST[i]} {sh[i]}({s1["end"]})接{DATE_LIST[i+1]} {sh[i+1]}({s2["start"]})仅间隔{gap_h:.1f}h < 11.0h',
                    ))

        # L4 连续出勤<=6天
        if max_consec > 6:
            violations.append(dict(
                store=e['store'], emp=e['id'], name=e['name'], rule='L4连续工作>6天',
                date='全周', detail=f'连续出勤{max_consec}天 > 6天上限（7天无休）',
            ))

    return dict(
        gate='Gate 1｜劳动合规清零',
        status='FAIL' if violations else 'PASS',
        fail_count=len(violations),
        violations=violations,
        boundary_notes=boundary_notes,
    )


def evaluate_core_slots(emp_shifts_map):
    """Gate 2: 按门店×日期×6项核心槽位矩阵核验（2店×7天×6槽=84检查点）。"""
    slot_rows = []
    gaps = []
    for st in ['SH-S01', 'CD-S01']:
        st_emps = [e for e in EMPLOYEES if e['store'] == st]
        for idx, (dt, wk, dtype) in enumerate(DATES):
            def cnt(role, codes):
                return sum(1 for e in st_emps if e['role'] == role and emp_shifts_map[e['id']][idx] in codes)

            # 6项槽位规则（来源于附件02核心槽位编制矩阵）
            mgr_m = cnt('MGR', {'M'})
            mgr_e = cnt('MGR', {'E'})
            csh_m = cnt('CSH', {'M'})
            csh_eve = cnt('CSH', {'E', 'P4'})

            adv_m = cnt('ADV', {'M'})
            adv_e_p4 = cnt('ADV', {'E', 'P4'})
            adv_tot = cnt('ADV', {'M', 'D', 'E', 'P4'})
            adv_min_tot = 3 if (st == 'SH-S01' and dtype == '周末') or (st == 'CD-S01' and dt == '2025-11-22') else 2

            stk_m = cnt('STK', {'M'})
            stk_e_p4 = cnt('STK', {'E', 'P4'})
            stk_tot = cnt('STK', {'M', 'D', 'E', 'P4'})
            stk_min_tot = 3 if (st == 'SH-S01' and dtype == '周末') else 2

            checks = [
                ('开店管理(MGR_M)', 'M≥1', mgr_m, 1, mgr_m >= 1),
                ('闭店管理(MGR_E)', 'E≥1', mgr_e, 1, mgr_e >= 1),
                ('早班收银(CSH_M)', 'M≥1', csh_m, 1, csh_m >= 1),
                ('晚间收银(CSH_EVE)', 'E+P4≥1', csh_eve, 1, csh_eve >= 1),
                ('母婴顾问(ADV_CORE)', f'M≥1,E/P4≥1,合计≥{adv_min_tot}', adv_tot, adv_min_tot,
                 adv_m >= 1 and adv_e_p4 >= 1 and adv_tot >= adv_min_tot),
                ('理货O2O(STK_CORE)', f'M≥1,E/P4≥1,合计≥{stk_min_tot}', stk_tot, stk_min_tot,
                 stk_m >= 1 and stk_e_p4 >= 1 and stk_tot >= stk_min_tot),
            ]
            day_ok = all(c[4] for c in checks)
            for sname, req, actual, min_val, ok in checks:
                if not ok:
                    gaps.append(dict(
                        store=st, date=dt, weekday=wk, slot=sname,
                        req=req, actual=actual, gap=max(1, min_val - actual),
                    ))
            slot_rows.append(dict(
                store=st, date=dt, weekday=wk, dtype=dtype,
                mgr_m=mgr_m, mgr_e=mgr_e, csh_m=csh_m, csh_eve=csh_eve,
                adv=f'{adv_m}M/{adv_e_p4}E(合{adv_tot}≥{adv_min_tot})',
                stk=f'{stk_m}M/{stk_e_p4}E(合{stk_tot}≥{stk_min_tot})',
                status='PASS' if day_ok else 'FAIL',
            ))
    return dict(
        gate='Gate 2｜核心槽位零缺口',
        status='FAIL' if gaps else 'PASS',
        total_checks=len(slot_rows) * 6,
        pass_checks=len(slot_rows) * 6 - len(gaps),
        fail_count=len(gaps),
        gaps=gaps,
        slot_rows=slot_rows,
    )


def audit_gate3():
    """Gate 3: 工时预算达标（门店周工时 & 周人工成本CNY）。"""
    store_stats = {}
    fails = []
    warnings = []
    for st, cfg in STORES.items():
        emps = [e for e in EMPLOYEES if e['store'] == st]
        tot_h = reg_h = ot_h = cost = 0.0
        role_breakdown = {}
        for e in emps:
            th, rh, oh, c = calc_emp_hours_and_cost(e)
            tot_h += th
            reg_h += rh
            ot_h += oh
            cost += c
            rb = role_breakdown.setdefault(e['role'], dict(hours=0.0, ot=0.0, cost=0.0, headcount=0))
            rb['hours'] += th
            rb['ot'] += oh
            rb['cost'] = round(rb['cost'] + c, 2)
            rb['headcount'] += 1
        cost = round(cost, 2)
        h_ratio = round(tot_h / cfg['hour_budget'] * 100, 1)
        c_ratio = round(cost / cfg['cost_budget'] * 100, 1)
        over_h = tot_h > cfg['hour_budget']
        over_c = cost > cfg['cost_budget']
        if over_h or over_c:
            fails.append(f'{st} 超预算')
        if c_ratio >= cfg['warn_ratio'] * 100 and not over_c:
            warnings.append(f'{st} 成本预算执行率 {c_ratio:.1f}% ≥ 95.0% 预警线（未超支，正常放行）')
        store_stats[st] = dict(
            name=cfg['name'], headcount=len(emps),
            total_hours=tot_h, reg_hours=reg_h, ot_hours=ot_h,
            hour_budget=cfg['hour_budget'], hour_ratio_pct=h_ratio,
            total_cost=cost, cost_budget=cfg['cost_budget'], cost_ratio_pct=c_ratio,
            cost_headroom=round(cfg['cost_budget'] - cost, 2),
            role_breakdown=role_breakdown,
            status='FAIL' if (over_h or over_c) else 'PASS',
        )
    all_h = sum(v['total_hours'] for v in store_stats.values())
    all_hb = sum(v['hour_budget'] for v in store_stats.values())
    all_c = round(sum(v['total_cost'] for v in store_stats.values()), 2)
    all_cb = round(sum(v['cost_budget'] for v in store_stats.values()), 2)
    return dict(
        gate='Gate 3｜工时预算达标',
        status='FAIL' if fails else 'PASS',
        fail_count=len(fails),
        stores=store_stats,
        total=dict(
            hours=all_h, hour_budget=all_hb, hour_ratio_pct=round(all_h / all_hb * 100, 1),
            cost=all_c, cost_budget=all_cb, cost_ratio_pct=round(all_c / all_cb * 100, 1),
            cost_headroom=round(all_cb - all_c, 2),
        ),
        warnings=warnings,
    )


def audit_gate4():
    """Gate 4: 可用时段闭环（未提交不默认可用；出勤班次起止必须落在可用窗口内）。"""
    conflicts = []
    for e in EMPLOYEES:
        sub_status, windows = e['avail']
        for idx, s in enumerate(e['shifts']):
            sh_info = SHIFTS[s]
            if sh_info['paid'] <= 0:
                continue
            win = parse_avail_window(windows[idx])
            if sub_status == '未提交' or win is None:
                reason = '未提交周可用时段申报（不默认可用）' if sub_status == '未提交' else f'当日申报状态为「{windows[idx]}」'
                conflicts.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'],
                    date=DATE_LIST[idx], shift=f'{s}({sh_info["start"]}-{sh_info["end"]})',
                    avail=windows[idx], sub_status=sub_status, reason=reason,
                ))
            elif sh_info['s_min'] < win[0] or sh_info['e_min'] > win[1]:
                conflicts.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'],
                    date=DATE_LIST[idx], shift=f'{s}({sh_info["start"]}-{sh_info["end"]})',
                    avail=windows[idx], sub_status=sub_status, reason='排班时段超出员工可用窗口',
                ))
    return dict(
        gate='Gate 4｜可用时段闭环',
        status='FAIL' if conflicts else 'PASS',
        fail_count=len(conflicts),
        conflicts=conflicts,
    )


def audit_gate5():
    """Gate 5: 调休审批齐全（已批调休不得错排上班；排班LV必须持有已批准审批单）。"""
    conflicts = []
    valid_leaves = []
    approved_leaves = {(a[2], a[5]): a[0] for a in APPROVALS if a[1] == '调休申请' and a[7] == '已批准'}
    pending_leaves = {(a[2], a[5]): a[0] for a in APPROVALS if a[1] == '调休申请' and a[7] != '已批准'}
    # 1. 已批调休 vs 排班表
    for (eid, dt), app_id in sorted(approved_leaves.items()):
        e = EMP_MAP[eid]
        idx = DATE_LIST.index(dt)
        s = e['shifts'][idx]
        if SHIFTS[s]['paid'] > 0:
            conflicts.append(dict(
                store=e['store'], emp=eid, name=e['name'], date=dt,
                app_id=app_id, shift=s,
                reason=f'已批准调休单{app_id}，排班表当日却错排{s}({SHIFTS[s]["paid"]}h)',
            ))
        else:
            valid_leaves.append(dict(
                store=e['store'], emp=eid, name=e['name'], date=dt,
                app_id=app_id, shift=s,
                reason=f'已批准调休单{app_id}，排班表正确标注{s}',
            ))
    # 1b. 待审批调休核验（不得擅自标LV或当已批执行）
    for (eid, dt), app_id in sorted(pending_leaves.items()):
        e = EMP_MAP[eid]
        idx = DATE_LIST.index(dt)
        s = e['shifts'][idx]
        if s == 'LV':
            conflicts.append(dict(
                store=e['store'], emp=eid, name=e['name'], date=dt,
                app_id=app_id, shift=s,
                reason=f'待审批调休单{app_id}尚未批复，排班表不得提前标LV',
            ))
        else:
            valid_leaves.append(dict(
                store=e['store'], emp=eid, name=e['name'], date=dt,
                app_id=app_id, shift=s,
                reason=f'待审批调休单{app_id}未提前标LV（当日排{s}，边界合规PASS）',
            ))
    # 2. 排班LV vs 审批台账
    for e in EMPLOYEES:
        for idx, s in enumerate(e['shifts']):
            if s == 'LV' and (e['id'], DATE_LIST[idx]) not in approved_leaves:
                conflicts.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'], date=DATE_LIST[idx],
                    app_id='无/未批', shift=s,
                    reason='排班表标注LV但审批台账无已批准调休单',
                ))
    return dict(
        gate='Gate 5｜调休审批齐全',
        status='FAIL' if conflicts else 'PASS',
        fail_count=len(conflicts),
        conflicts=conflicts,
        valid_leaves=valid_leaves,
    )


def audit_gate6():
    """Gate 6: 资质证书有效（覆盖完整周期至>=2025-11-23；<=2025-12-07临期预警PASS）。"""
    expired = []
    expiring_warn = []
    for e in EMPLOYEES:
        req = REQUIRED_CERTS[e['role']]
        cert_map = {c[0]: c for c in e['certs']}
        for rname in req:
            c = cert_map.get(rname)
            if not c:
                expired.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'], role=e['role'],
                    cert=rname, cert_no='缺失', expiry='缺失',
                    detail=f'缺失必备资质《{rname}》',
                ))
                continue
            exp = c[3]
            if exp < PERIOD_START:
                expired.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'], role=e['role'],
                    cert=rname, cert_no=c[1], expiry=exp,
                    detail=f'《{rname}》已于{exp}过期（早于周期起始{PERIOD_START}），仍被排班',
                ))
            elif exp < PERIOD_END:
                expired.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'], role=e['role'],
                    cert=rname, cert_no=c[1], expiry=exp,
                    detail=f'《{rname}》于{exp}周中失效（早于周期结束{PERIOD_END}），失效后仍被排班',
                ))
            elif exp <= WARN_CERT_END:
                expiring_warn.append(dict(
                    store=e['store'], emp=e['id'], name=e['name'], role=e['role'],
                    cert=rname, cert_no=c[1], expiry=exp,
                    detail=f'《{rname}》有效期至{exp}（完整覆盖11-23但14天内到期，临期预警放行）',
                ))
    return dict(
        gate='Gate 6｜资质证书有效',
        status='FAIL' if expired else 'PASS',
        fail_count=len(expired),
        expired=expired,
        expiring_warn=expiring_warn,
    )


def audit_receipts():
    """48h员工签收回执追踪（2025-11-12 10:00 -> 2025-11-14 10:00）。"""
    by_store = {}
    chase_list = []
    for st in ['SH-S01', 'CD-S01']:
        emps = [e for e in EMPLOYEES if e['store'] == st]
        signed = [e for e in emps if e['receipt'][0] == '已签收']
        unsigned = [e for e in emps if e['receipt'][0] != '已签收']
        core_unsigned = [e for e in unsigned if e['role'] in ('MGR', 'CSH')]
        rate = round(len(signed) / len(emps) * 100, 1)
        by_store[st] = dict(
            name=STORES[st]['name'], total=len(emps), signed=len(signed),
            unsigned=len(unsigned), rate_pct=rate, pass_90=rate >= 90.0,
            core_unsigned=len(core_unsigned),
        )
        for e in unsigned:
            status, ts, note = e['receipt']
            if status == '异议待处理':
                prio = 'P0-整改联动催签'
                sla = '2025-11-14 12:00前先改错排班次再重推签收'
                owner = '排班专员+店长'
            elif e['role'] in ('MGR', 'CSH'):
                prio = 'P0-核心岗位强催'
                sla = '2025-11-14 12:00前店长电话直接确认'
                owner = f'{STORES[st]["name"]}店长'
            else:
                prio = 'P1-常规未读催办'
                sla = '2025-11-14 14:00前企微+电话催办并补全可用时段'
                owner = f'{STORES[st]["name"]}值班主管'
            chase_list.append(dict(
                emp=e['id'], name=e['name'], store=st, store_name=STORES[st]['name'],
                role=e['role'], title=e['title'], phone=e['phone'],
                status=status, note=note, prio=prio, sla=sla, owner=owner,
            ))
    tot_n = len(EMPLOYEES)
    tot_s = sum(v['signed'] for v in by_store.values())
    tot_rate = round(tot_s / tot_n * 100, 1)
    chase_list.sort(key=lambda x: (0 if x['prio'].startswith('P0') else 1, x['store'], x['emp']))
    return dict(
        push_time=PUSH_TIME, audit_time=AUDIT_TIME, target_rate_pct=90.0,
        total=tot_n, signed=tot_s, unsigned=tot_n - tot_s, rate_pct=tot_rate,
        pass_90=tot_rate >= 90.0, by_store=by_store, chase_list=chase_list,
    )


def evaluate_swaps(gate3_stats):
    """5笔换班/替班申请五维联审（资质/可用/劳动合规/槽位与预算/结论）。"""
    results = []
    for sw in SWAPS:
        ea = EMP_MAP[sw['emp_a']]
        eb = EMP_MAP[sw['emp_b']]
        idx = DATE_LIST.index(sw['date'])
        orig_a = ea['shifts'][idx]
        orig_b = eb['shifts'][idx]
        target_role = ea['role']

        # S1 资质匹配：eb须持目标岗位所需全部有效证书(>=2025-11-23)；若为互换，ea也须持eb岗位资质
        eb_certs = {c[0]: c[3] for c in eb['certs']}
        ea_certs = {c[0]: c[3] for c in ea['certs']}
        s1_fails = []
        for rc in REQUIRED_CERTS[target_role]:
            if rc not in eb_certs or eb_certs[rc] < PERIOD_END:
                s1_fails.append(f'{eb["id"]}({eb["name"]})缺少有效《{rc}》')
        if sw['stype'] == '同岗班次互换':
            for rc in REQUIRED_CERTS[eb['role']]:
                if rc not in ea_certs or ea_certs[rc] < PERIOD_END:
                    s1_fails.append(f'{ea["id"]}({ea["name"]})缺少有效《{rc}》')
        s1_ok = len(s1_fails) == 0

        # S2 可用时段与调休冲突检查
        s2_fails = []
        for emp, new_s in [(ea, sw['shift_a_new']), (eb, sw['shift_b_new'])]:
            sh_i = SHIFTS[new_s]
            if sh_i['paid'] > 0:
                sub_st, wins = emp['avail']
                win = parse_avail_window(wins[idx])
                if sub_st == '未提交' or win is None or sh_i['s_min'] < win[0] or sh_i['e_min'] > win[1]:
                    s2_fails.append(f'{emp["id"]}在{sw["date"]}不可用/未提交')
        s2_ok = len(s2_fails) == 0

        # S3 模拟换班后的劳动合规
        sh_a_new = list(ea['shifts'])
        sh_a_new[idx] = sw['shift_a_new']
        sh_b_new = list(eb['shifts'])
        sh_b_new[idx] = sw['shift_b_new']
        s3_fails = []
        s3_notes = []
        for emp, new_sh in [(ea, sh_a_new), (eb, sh_b_new)]:
            th, _, ot_h, _ = calc_emp_hours_and_cost(emp, new_sh)
            consec = max_consecutive_workdays(new_sh)
            if emp['etype'] == '兼职' and th > 24.0:
                s3_fails.append(f'{emp["id"]}周工时将达{th:.1f}h > 24.0h上限')
            elif emp['etype'] == '全职' and th > 48.0:
                s3_fails.append(f'{emp["id"]}周工时将达{th:.1f}h > 48.0h上限')
            elif emp['etype'] == '全职' and ot_h > 0:
                s3_notes.append(f'{emp["id"]}周工时由40.0h增至{th:.1f}h(含{ot_h:.1f}h加班，须补签加班审批单)')
            if consec > 6:
                s3_fails.append(f'{emp["id"]}连续出勤将达{consec}天 > 6天上限')
            for i in range(len(new_sh) - 1):
                x1, x2 = SHIFTS[new_sh[i]], SHIFTS[new_sh[i + 1]]
                if x1['e_min'] is not None and x2['s_min'] is not None:
                    gap_h = (24 * 60 - x1['e_min'] + x2['s_min']) / 60.0
                    if gap_h < 11.0:
                        s3_fails.append(f'{emp["id"]} {DATE_LIST[i]}{new_sh[i]}接{DATE_LIST[i+1]}{new_sh[i+1]}间隔仅{gap_h:.1f}h < 11.0h')
        s3_ok = len(s3_fails) == 0

        # S4 预算与核心槽位影响（含对Gate 2缺口的修正评估）
        th_a_old, _, _, cost_a_old = calc_emp_hours_and_cost(ea)
        th_b_old, _, _, cost_b_old = calc_emp_hours_and_cost(eb)
        th_a_new, _, _, cost_a_new = calc_emp_hours_and_cost(ea, sh_a_new)
        th_b_new, _, _, cost_b_new = calc_emp_hours_and_cost(eb, sh_b_new)
        hours_delta = round((th_a_new + th_b_new) - (th_a_old + th_b_old), 1)
        cost_delta = round((cost_a_new + cost_b_new) - (cost_a_old + cost_b_old), 2)
        st_info = gate3_stats['stores'][sw['store']]
        new_store_hours = round(st_info['total_hours'] + hours_delta, 1)
        new_store_cost = round(st_info['total_cost'] + cost_delta, 2)
        within_budget = (new_store_cost <= st_info['cost_budget']) and (new_store_hours <= st_info['hour_budget'])
        if sw['id'] == 'SW-05':
            slot_note = '跨岗补位填补CD-S01 11-22晚班CSH缺口(0->1)，同时未减少STK早晚最低在岗'
            slot_ok = True
        elif sw['stype'] == '同岗班次互换':
            slot_note = '同日同岗等时互换，核心槽位配置零变化'
            slot_ok = True
        elif not s1_ok:
            slot_note = '接替人缺目标岗位必备资质，无法计入有效核心槽位'
            slot_ok = False
        else:
            slot_note = '同岗单向替班，目标槽位人数不变'
            slot_ok = True
        s4_ok = within_budget and slot_ok

        # 最终裁定
        if s1_ok and s2_ok and s3_ok and s4_ok:
            if s3_notes:
                decision = '有条件批准'
                reason = '；'.join(s3_notes) + f'；增加1.5x加班成本{cost_delta:.2f}元后门店工时{new_store_hours:.1f}h≤{st_info["hour_budget"]:.1f}h、成本{new_store_cost:.2f}元≤预算{st_info["cost_budget"]:.2f}元，且关闭Gate 2周六晚班收银缺口'
            else:
                decision = '同意'
                reason = 'S1资质/S2可用/S3合规/S4预算与槽位全通过，成本增量0.00元'
        else:
            decision = '驳回'
            extra_s4 = []
            if not within_budget:
                extra_s4.append(f'变动后门店预算超限({new_store_hours:.1f}h/{new_store_cost:.2f}元)')
            reason = '；'.join(s1_fails + s2_fails + s3_fails + extra_s4 + s3_notes)

        results.append(dict(
            id=sw['id'], apply_time=sw['apply_time'], store=sw['store'], stype=sw['stype'],
            emp_a=f'{ea["id"]}({ea["name"]}/{ea["role"]})',
            emp_b=f'{eb["id"]}({eb["name"]}/{eb["role"]})',
            date=sw['date'],
            change=f'{ea["id"]}:{orig_a}->{sw["shift_a_new"]} | {eb["id"]}:{orig_b}->{sw["shift_b_new"]}',
            s1='PASS' if s1_ok else 'FAIL',
            s2='PASS' if s2_ok else 'FAIL',
            s3='PASS' if s3_ok else 'FAIL',
            s4='PASS' if s4_ok else 'FAIL',
            hours_delta=hours_delta,
            cost_delta=cost_delta,
            new_store_hours=new_store_hours,
            new_store_cost=new_store_cost,
            slot_note=slot_note,
            decision=decision,
            reason=reason,
        ))
    return results


# ============================================================
# 运行审计
# ============================================================
G1 = audit_gate1()
G2 = evaluate_core_slots({e['id']: e['shifts'] for e in EMPLOYEES})
G3 = audit_gate3()
G4 = audit_gate4()
G5 = audit_gate5()
G6 = audit_gate6()
GATES = [G1, G2, G3, G4, G5, G6]
RECEIPTS = audit_receipts()
SWAP_RES = evaluate_swaps(G3)

GATE_FAIL_ITEMS = sum(g['fail_count'] for g in GATES)
GATES_PASSED = sum(1 for g in GATES if g['status'] == 'PASS')
GATES_FAILED = sum(1 for g in GATES if g['status'] == 'FAIL')
PUBLISH_DECISION = '暂缓锁定发布（HOLD）' if GATES_FAILED > 0 else '准予正式发布（RELEASE）'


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
# 生成 5 份输入附件（仅含原始台账与规则口径，不泄漏最终结论）
# ============================================================
def generate_attachments():
    # ---------- 附件01 门店员工档案与资质台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    emp_rows = [[e['id'], e['name'], e['store'], STORES[e['store']]['name'], e['title'],
                 e['role'], e['etype'], f'{e["rate"]:.2f}', e['cap'], e['hire'], e['phone']]
                for e in EMPLOYEES]
    write_table(wb, '员工主档案', f'棉朵BloomBaby国内2直营旗舰店在册员工档案（共{len(EMPLOYEES)}人）',
                ['员工ID', '姓名', '门店编码', '门店名称', '岗位名称', '岗位编码', '用工类型',
                 '基本时薪CNY', '周工时上限h', '入职日期', '联系电话'],
                emp_rows, [8, 10, 10, 12, 16, 10, 10, 12, 12, 12, 14])
    cert_rows = []
    for e in EMPLOYEES:
        for cname, cno, iss, exp in e['certs']:
            cert_rows.append([e['id'], e['name'], e['store'], e['role'], cname, cno, iss, exp])
    write_table(wb, '资质证书台账', f'员工上岗资质证书明细（需覆盖排班周期至{PERIOD_END}）',
                ['员工ID', '姓名', '门店编码', '岗位编码', '证书名称', '证书编号', '发证日期', '有效期至'],
                cert_rows, [8, 10, 10, 10, 22, 16, 12, 12])
    write_table(wb, '口径说明', '员工档案与资质校验口径',
                ['项目', '说明'], [
                    ['覆盖门店', 'SH-S01 上海旗舰店（15人，E01~E15）；CD-S01 成都旗舰店（13人，E16~E28），合计28人'],
                    ['排班周期', f'{PERIOD_START}~{PERIOD_END}（常态周，周一至周日）'],
                    ['必备资质映射', 'MGR需健康证+门店管理与消防安全证；ADV需健康证+母婴顾问上岗证；CSH需健康证+POS收银与合规培训证；STK需健康证'],
                    ['效期口径', f'证书有效期至须>={PERIOD_END}；<{PERIOD_END}视为失效阻断；∈[2025-11-24,2025-12-07]视为临期预警放行'],
                    ['用工上限', '全职标准周工时40h、含批复加班上限48h；兼职（非全日制）单日<=4h、周工时上限24h'],
                ], [18, 96])
    wb.save(os.path.join(ATT, '附件01_门店员工档案与资质台账.xlsx'))

    # ---------- 附件02 门店核心槽位与工时预算基准 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sh_rows = [[k, v['name'], v['start'], v['end'], v['meal'], v['paid'], v['emp_types']]
               for k, v in SHIFTS.items()]
    write_table(wb, '班次时间字典', '门店常态周标准班次定义',
                ['班次编码', '班次名称', '开始时间', '结束时间', '用餐扣除h', '计薪工时h', '适用用工类型'],
                sh_rows, [10, 16, 10, 10, 10, 10, 14])
    slot_cfg = [
        ['SH-S01', '上海旗舰店', '全周每日', '开店管理(MGR_M)', 'M>=1', '1', '须由MGR全职在岗'],
        ['SH-S01', '上海旗舰店', '全周每日', '闭店管理(MGR_E)', 'E>=1', '1', '须由MGR全职在岗'],
        ['SH-S01', '上海旗舰店', '全周每日', '早班收银(CSH_M)', 'M>=1', '1', '须持有效POS收银证，不与MGR重复计数'],
        ['SH-S01', '上海旗舰店', '全周每日', '晚间收银(CSH_EVE)', 'E+P4>=1', '1', '晚班E或晚峰P4覆盖晚间收银'],
        ['SH-S01', '上海旗舰店', '周一~周四', '母婴顾问(ADV_CORE)', 'M>=1,E/P4>=1,全天>=2', '2', '早班与晚间均须有顾问在岗'],
        ['SH-S01', '上海旗舰店', '周五~周日', '母婴顾问(ADV_CORE)', 'M>=1,E/P4>=1,全天>=3', '3', '周末客流加密至少3人次'],
        ['SH-S01', '上海旗舰店', '周一~周四', '理货O2O(STK_CORE)', 'M>=1,E/P4>=1,全天>=2', '2', '日常补货与O2O拣货'],
        ['SH-S01', '上海旗舰店', '周五~周日', '理货O2O(STK_CORE)', 'M>=1,E/P4>=1,全天>=3', '3', '周末补货与O2O订单加密至少3人次'],
        ['CD-S01', '成都旗舰店', '全周每日', '开店管理(MGR_M)', 'M>=1', '1', '须由MGR全职在岗'],
        ['CD-S01', '成都旗舰店', '全周每日', '闭店管理(MGR_E)', 'E>=1', '1', '须由MGR全职在岗'],
        ['CD-S01', '成都旗舰店', '全周每日', '早班收银(CSH_M)', 'M>=1', '1', '须持有效POS收银证，不与MGR重复计数'],
        ['CD-S01', '成都旗舰店', '全周每日', '晚间收银(CSH_EVE)', 'E+P4>=1', '1', '晚班E或晚峰P4覆盖晚间收银'],
        ['CD-S01', '成都旗舰店', '全周每日(含周六峰)', '母婴顾问(ADV_CORE)', 'M>=1,E/P4>=1;周六全天>=3其余>=2', '2(周六3)', '周六试驾客流需3人次'],
        ['CD-S01', '成都旗舰店', '全周每日', '理货O2O(STK_CORE)', 'M>=1,E/P4>=1,全天>=2', '2', '早班补货与晚间O2O打包'],
    ]
    write_table(wb, '核心槽位编制矩阵', '门店常态周核心槽位最低编制要求（每日6槽×7天×2店=84检查点）',
                ['门店编码', '门店名称', '适用时段', '核心槽位', '最低编制要求', '最低总人次', '执行备注'],
                slot_cfg, [10, 12, 16, 20, 28, 12, 36])
    bd_rows = [[st, cfg['name'], cfg['open_hours'], cfg['hour_budget'], f'{cfg["cost_budget"]:.2f}',
                f'{cfg["warn_ratio"]*100:.0f}%', '1.5x', '1.0x']
               for st, cfg in STORES.items()]
    write_table(wb, '门店周工时与人工预算', '常态周门店工时与人工成本预算上限（CNY）',
                ['门店编码', '门店名称', '营业时间', '周工时预算上限h', '周人工成本预算CNY',
                 '预算预警线', '全职加班倍率(>40h)', '兼职计薪倍率'],
                bd_rows, [10, 12, 14, 16, 18, 12, 18, 14])
    write_table(wb, '口径说明', '槽位与成本核算口径',
                ['项目', '口径'], [
                    ['岗位独立计数', '同一员工同一班次仅计入其所属主岗或审批替班的单个核心槽位，禁止MGR双算顶充CSH指标'],
                    ['工时与成本公式', '全职人工成本=min(周工时,40)×基本时薪 + max(周工时-40,0)×基本时薪×1.5；兼职=周工时×基本时薪'],
                    ['预算红线', '周总工时<=工时上限 且 周排班人工成本<=成本预算上限（CNY），达95%触发预警但正常放行'],
                ], [18, 96])
    wb.save(os.path.join(ATT, '附件02_门店核心槽位与工时预算基准.xlsx'))

    # ---------- 附件03 常态周待发布排班明细与申报审批 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    mat_rows = [[e['id'], e['name'], e['store'], e['role'], e['etype']] + e['shifts'] for e in EMPLOYEES]
    write_table(wb, '拟发布排班矩阵', f'常态周（{PERIOD_START}~{PERIOD_END}）28人×7天待锁定排班计划矩阵',
                ['员工ID', '姓名', '门店编码', '岗位', '用工类型'] + [DAY_LABEL[d] for d in DATE_LIST],
                mat_rows, [8, 10, 10, 8, 10] + [12]*7)
    det_rows = []
    seq = 1
    for e in EMPLOYEES:
        for idx, s in enumerate(e['shifts']):
            dt, wk, _ = DATES[idx]
            si = SHIFTS[s]
            det_rows.append([f'SCH-{seq:03d}', dt, wk, e['store'], e['id'], e['name'],
                             e['role'], e['etype'], s, si['start'], si['end'], si['paid']])
            seq += 1
    write_table(wb, '排班逐日明细', f'排班明细长表（28人×7天={len(det_rows)}条）',
                ['明细编号', '日期', '星期', '门店编码', '员工ID', '姓名', '岗位', '用工类型',
                 '班次编码', '开始时间', '结束时间', '计薪工时h'],
                det_rows, [10, 12, 8, 10, 8, 10, 8, 10, 10, 10, 10, 12])
    av_rows = [[e['id'], e['name'], e['store'], e['role'], e['etype'], e['avail'][0]] + e['avail'][1]
               for e in EMPLOYEES]
    write_table(wb, '员工可用时段申报', '28名员工常态周可用时段申报表（未提交不默认可用）',
                ['员工ID', '姓名', '门店编码', '岗位', '用工类型', '申报状态'] + [DAY_LABEL[d] for d in DATE_LIST],
                av_rows, [8, 10, 10, 8, 10, 10] + [14]*7)
    app_rows = [list(a) for a in APPROVALS]
    write_table(wb, '调休与加班审批台账', '周期内调休/年假与加班预审审批记录',
                ['审批单号', '审批类型', '员工ID', '姓名', '门店编码', '涉及日期', '时长h', '审批状态', '审批人', '审批时间'],
                app_rows, [16, 12, 8, 10, 10, 12, 8, 10, 14, 18])
    wb.save(os.path.join(ATT, '附件03_常态周待发布排班明细与申报审批.xlsx'))

    # ---------- 附件04 48h签收回执与换班申请 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rc_rows = [[e['id'], e['name'], e['store'], STORES[e['store']]['name'], e['role'], e['title'],
                PUSH_TIME, e['receipt'][0], e['receipt'][1], e['receipt'][2]] for e in EMPLOYEES]
    write_table(wb, '48h签收回执台账', f'28名员工排班签收回执记录（推送：{PUSH_TIME}，关闸盘点：{AUDIT_TIME}）',
                ['员工ID', '姓名', '门店编码', '门店名称', '岗位编码', '岗位名称',
                 '推送时间', '回执状态', '签收/反馈时间', '员工回执备注'],
                rc_rows, [8, 10, 10, 12, 10, 14, 18, 12, 18, 44])
    sw_rows = []
    for sw in SWAPS:
        ea, eb = EMP_MAP[sw['emp_a']], EMP_MAP[sw['emp_b']]
        idx = DATE_LIST.index(sw['date'])
        sw_rows.append([
            sw['id'], sw['apply_time'], sw['store'], sw['stype'],
            ea['id'], ea['name'], ea['role'], sw['date'], ea['shifts'][idx], sw['shift_a_new'],
            eb['id'], eb['name'], eb['role'], eb['shifts'][idx], sw['shift_b_new'], sw['reason'],
        ])
    write_table(wb, '窗口期换班替班申请', '发布窗口期内收到的5笔换班/替班申请明细',
                ['申请编号', '申请时间', '门店编码', '申请类型', '原班员工ID', '原班姓名', '原岗位',
                 '涉及日期', '原班次', '调整后班次A', '接替员工ID', '接替姓名', '接替岗位',
                 '接替人当日原班次', '接替后班次B', '申请事由说明'],
                sw_rows, [10, 18, 10, 18, 10, 10, 8, 12, 8, 12, 10, 10, 10, 14, 12, 48])
    write_table(wb, '口径说明', '签收追踪与换班窗口口径',
                ['项目', '说明'], [
                    ['48h签收窗口', f'{PUSH_TIME} ~ {AUDIT_TIME}（48小时）'],
                    ['有效签收口径', f'回执状态=「已签收」且签收时间<={AUDIT_TIME}方计入分子；已读未签/未读未签/异议待处理均不计入'],
                    ['签收生效门槛', '单店及汇总48h签收率均须>=90.0%，且关键岗位（MGR/CSH）未签收人数须为0'],
                    ['换班联审基准', '5笔换班申请均基于待锁定排班计划基准独立评估，审查期限至2025-11-16 18:00'],
                ], [18, 96])
    wb.save(os.path.join(ATT, '附件04_48h签收回执与换班申请.xlsx'))

    # ---------- 附件05 排班发布门禁与换班审批规则 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    gate_rules = [
        ['GATE-01', '劳动合规清零', '28人×7天排班明细+审批台账', 'L1~L5零未豁免硬性违规', '任意员工触发日超限/无批加班/超48h/间隔<11h/连班>6天/兼职>24h', '全职40~48h持已批准OT单PASS；兼职卡线24h PASS'],
        ['GATE-02', '核心槽位零缺口', '84个门店×日×槽位检查点', '84/84核心槽位均>=最低编制', '任意核心槽位实配人数<最低要求（MGR不可双算顶替CSH）', '跨岗持证替班需审批生效后方可计入补位'],
        ['GATE-03', '工时预算达标', '两店周工时与成本CNY', '两店工时<=工时上限且成本<=预算上限', '任意门店总工时或总人工成本超出周预算上限', '执行率>=95%发出成本预警但正常放行'],
        ['GATE-04', '可用时段闭环', '196条排班明细 vs 28人可用申报', '所有出勤班次起止落在可用窗口内', '员工未提交申报或当日不可用却被排班（每排班人日计1处）', '未提交可用时段且当周仅排OFF不阻断，排班即阻断'],
        ['GATE-05', '调休审批齐全', '审批台账调休单 vs 排班表LV', '已批调休均标OFF/LV且所有LV均有已批单号', '已批调休被错排出勤班次，或标LV却无已批准单号', '待审批调休单尚未生效，不得按已批调休标LV'],
        ['GATE-06', '资质证书有效', '员工岗位必备证书效期', f'排班上岗员工必备证书有效期>={PERIOD_END}', f'证书<{PERIOD_START}已过期或<{PERIOD_END}周中失效仍排班', f'有效期在2025-11-24~{WARN_CERT_END}间属临期预警PASS'],
    ]
    write_table(wb, '六项硬门禁终审规则', '发布前6项硬门禁终审规范（GATE-01~06）',
                ['门禁编号', '门禁名称', '核验对象', '通过标准', '阻断条件', '边界与预警说明'],
                gate_rules, [12, 18, 26, 32, 42, 42])
    labor_rules = [
        ['L1', '日工时上限', '全职单日计薪<=10.0h；兼职（非全日制）单日计薪<=4.0h', '门禁阻断'],
        ['L2', '周工时与加班审批', '全职周工时>40h且<=48h须有状态=已批准的加班预审单；>48h无条件红线不可批', '无批复或>48h阻断'],
        ['L3', '连续休息间隔>=11h', '相邻两日出勤班次间隔=(1440-前班结束分钟+次班开始分钟)/60>=11.0h（如E22:30接次日M09:00仅10.5h违规）', '间隔<11h阻断'],
        ['L4', '连续工作天数<=6天', '7天周期内连续出勤天数<=6天（每周至少安排1天OFF或LV休息）', '连班7天阻断'],
        ['L5', '兼职非全日制上限', '兼职员工每周累计排班工时<=24.0h（恰好24.0h合规PASS）', '>24h阻断'],
        ['C1', '人工成本核算公式', '全职成本=min(周工时,40)×基本时薪 + max(周工时-40,0)×基本时薪×1.5；兼职=周工时×基本时薪（全口径CNY）', '成本核算口径'],
        ['B1', '工时与成本预算线', '门店周工时<=工时上限 且 周成本<=成本预算上限（SH-S01:540h/21000元；CD-S01:460h/18500元）；>=95.0%预警但放行', '预算门禁口径'],
    ]
    write_table(wb, '劳动合规与加班成本口径', '国内直营店常态周劳动合规与成本规则（L1~L5）',
                ['规则编号', '规则名称', '量化口径与判定标准', '违规定性'],
                labor_rules, [10, 22, 76, 20])
    swap_rules = [
        ['RCV-01', '48h签收达标门槛', f'{PUSH_TIME}推送->{AUDIT_TIME}关闸，单店及汇总有效签收率>=90.0%，且MGR/CSH关键岗位未签=0', '门禁/催办口径'],
        ['RCV-02', '三级催办分级', 'P0-整改联动催签（异议退回先改班再重推）；P0-核心岗位强催（MGR/CSH 12:00前电联）；P1-常规未读催办（14:00前触达）', '催办清单口径'],
        ['S1', '换班资质匹配', '接替人须持目标岗位全部有效必备证书（>=2025-11-23）；同岗互换双方均须持证', '换班准入'],
        ['S2', '换班可用与调休', '调整后双方新班次须在本人已提交可用时段内且不占已批调休', '换班准入'],
        ['S3', '换班后劳动合规', '模拟换班后逐人重算周工时/L3前后日间隔(>=11h)/L4连续天数/L5兼职<=24h', '一票否决'],
        ['S4', '换班槽位与预算', '不得造成新核心槽位缺口，且变动后门店总人工成本<=周预算上限CNY', '成本与槽位'],
        ['S5', '换班裁定枚举', '同意（全通过且无新增前置条件）/ 有条件批准（全合规且不超预算，仅需补录加班审批单等前置单据）/ 驳回（任一硬规则失败）', '审批结论'],
    ]
    write_table(wb, '48h签收与换班联审规则', '签收回执与窗口期换班/替班联审规则',
                ['规则编号', '规则名称', '执行口径', '分类'],
                swap_rules, [12, 20, 78, 16])
    dict_rows = [
        ['发布管控总览', '是', '两店6项硬门禁结论、周工时与成本预算执行、48h签收率、5笔换班汇总与最终发布判定'],
        ['六项硬门禁终审明细', '是', 'GATE-01~06总评、8项阻断明细定位、4项边界PASS判例及整改措施'],
        ['门店核心槽位与成本核算', '是', '14行店×日核心槽位明细、分店分岗位工时成本核算及28人周工时汇总'],
        ['48h签收回执与催办名单', '是', '分店/汇总签收率统计及5名未签收/异议员工分级催办台账'],
        ['窗口期换班联审台账', '是', 'SW-01~05逐笔S1~S4校核、成本增量CNY、裁定结论及执行闭环说明'],
        ['口径与整改闭环路径', '是', '核心规则公式、数据血缘与放行前闭环整改顺序表'],
    ]
    write_table(wb, '交付台账字段字典', '《门店排班发布管控台账》6个工作表结构规范',
                ['Sheet名称', '必填', '核查与留痕内容'], dict_rows, [24, 8, 84])
    wb.save(os.path.join(ATT, '附件05_排班发布门禁与换班审批规则.xlsx'))


# ============================================================
# 生成交付物：门店排班发布管控台账.xlsx（6 Sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 1. 发布管控总览
    ov_rows = [
        ['发布前6项硬门禁终审', 'SH-S01 / CD-S01',
         f'{GATES_PASSED}/6 项通过，{GATES_FAILED}/6 项阻断（共检出 {GATE_FAIL_ITEMS} 处阻断明细：SH-S01 4处 + CD-S01 4处）',
         '目标=6/6 PASS（0阻断）', PUBLISH_DECISION, '须先清零8处门禁阻断后再锁定发布'],
        ['Gate 1｜劳动合规清零', 'SH-S01 / CD-S01',
         f'{G1["fail_count"]} 处违规（SH E04间隔10.5h<11h；CD E23 48h无批加班）；2个边界PASS（E09有OT-001/E14卡线24h）',
         '0违规', 'FAIL（阻断）', '调整E04班次或周二改M/OFF；E23补OT单或减班'],
        ['Gate 2｜核心槽位零缺口', '84个检查点',
         f'{G2["pass_checks"]}/{G2["total_checks"]} 达标，{G2["fail_count"]} 处缺口（CD-S01 11-22周六晚班收银CSH_EVE=0<1）',
         '84/84（0缺口）', 'FAIL（阻断）', '联动批准SW-05由E26持证补位即可闭环'],
        ['Gate 3｜工时预算达标', 'SH-S01 / CD-S01',
         f'总工时 {G3["total"]["hours"]:.1f}h/{G3["total"]["hour_budget"]:.1f}h({G3["total"]["hour_ratio_pct"]:.1f}%)；总成本 {G3["total"]["cost"]:.2f}/{G3["total"]["cost_budget"]:.2f} CNY({G3["total"]["cost_ratio_pct"]:.1f}%)',
         '<=100%预算', 'PASS（放行·含预警）', f'SH-S01成本执行率{G3["stores"]["SH-S01"]["cost_ratio_pct"]:.1f}%>=95%预警线，正常放行'],
        ['Gate 4｜可用时段闭环', '28人×7天',
         f'{G4["fail_count"]} 处冲突（SH E07 11-19不可用错排P4；CD E28未提交可用却排11-21 P4）',
         '0冲突', 'FAIL（阻断）', '撤回E07周三P4；督促E28补交申报或改OFF'],
        ['Gate 5｜调休审批齐全', '审批台账 vs 排班',
         f'{G5["fail_count"]} 处冲突（SH E12 11-20已批LV-202511-003却错排M）；CD E22 LV-004合规PASS',
         '0冲突', 'FAIL（阻断）', '将E12 11-20改为LV并协调同岗补位'],
        ['Gate 6｜资质证书有效', '28人必备资质',
         f'{G6["fail_count"]} 处失效（SH E11健康证11-15过期；CD E19顾问证11-20失效）；CD E25 11-28临期预警PASS',
         '0失效', 'FAIL（阻断）', '暂停E11排班并督办换证；E19调离11-21后岗位或补新证'],
        ['48h员工签收回执', '28人（11-12~11-14）',
         f'准时有效签收 {RECEIPTS["signed"]}/{RECEIPTS["total"]}={RECEIPTS["rate_pct"]:.1f}%（SH {RECEIPTS["by_store"]["SH-S01"]["rate_pct"]:.1f}%；CD {RECEIPTS["by_store"]["CD-S01"]["rate_pct"]:.1f}%）',
         '单店及汇总>=90.0%且关键岗0未签', '未达标（需催办5人）', '含2名关键收银(E09/E23)已读未签+1名异议(E12)+2名未读(E07/E28)'],
        ['窗口期5笔换班联审', 'SW-01 ~ SW-05',
         f'同意 1 笔（SW-01）、有条件批准 1 笔（SW-05，+384.00元补OT单）、驳回 3 笔（SW-02/03/04）',
         '2025-11-16 18:00前闭环', '已完成联审', 'SW-05生效后可同步解决CD-S01 11-22晚班收银缺口'],
    ]
    write_table(wb, '发布管控总览', f'棉朵BloomBaby国内2直营旗舰店常态周（{PERIOD_START}~{PERIOD_END}）排班发布管控总览',
                ['管控模块', '核验范围', '实测核验结果', '达标门槛', '终审状态', '核心管控动作'],
                ov_rows, [22, 18, 48, 24, 20, 42])

    # 2. 六项硬门禁终审明细
    gate_rows = []
    for g in GATES:
        gate_rows.append([g['gate'], g['status'], g['fail_count'], '汇总结论', '-', '-',
                          f"共{g['fail_count']}处阻断" if g['fail_count'] else '全项合规通过'])
    for v in G1['violations']:
        gate_rows.append(['Gate 1｜劳动合规清零', 'FAIL', 1, v['store'], f"{v['emp']}({v['name']})", v['date'], f"[{v['rule']}] {v['detail']}"])
    for b in G1['boundary_notes']:
        gate_rows.append(['Gate 1｜劳动合规清零', 'PASS(边界)', 0, b['store'], f"{b['emp']}({b['name']})", '全周', b['detail']])
    for gp in G2['gaps']:
        gate_rows.append(['Gate 2｜核心槽位零缺口', 'FAIL', gp['gap'], gp['store'], gp['slot'], gp['date'],
                          f"要求{gp['req']}，实配{gp['actual']}（缺口{gp['gap']}人）"])
    for st, sv in G3['stores'].items():
        gate_rows.append(['Gate 3｜工时预算达标', sv['status'], 0, st, '全店汇总', '全周',
                          f"工时{sv['total_hours']:.1f}h/{sv['hour_budget']:.1f}h({sv['hour_ratio_pct']:.1f}%)；成本{sv['total_cost']:.2f}/{sv['cost_budget']:.2f}CNY({sv['cost_ratio_pct']:.1f}%)"])
    for cf in G4['conflicts']:
        gate_rows.append(['Gate 4｜可用时段闭环', 'FAIL', 1, cf['store'], f"{cf['emp']}({cf['name']})", cf['date'],
                          f"排班{cf['shift']} vs 申报「{cf['avail']}」：{cf['reason']}"])
    for cf in G5['conflicts']:
        gate_rows.append(['Gate 5｜调休审批齐全', 'FAIL', 1, cf['store'], f"{cf['emp']}({cf['name']})", cf['date'], cf['reason']])
    for vl in G5['valid_leaves']:
        gate_rows.append(['Gate 5｜调休审批齐全', 'PASS(边界)', 0, vl['store'], f"{vl['emp']}({vl['name']})", vl['date'], vl['reason']])
    for ex in G6['expired']:
        gate_rows.append(['Gate 6｜资质证书有效', 'FAIL', 1, ex['store'], f"{ex['emp']}({ex['name']})", ex['expiry'], ex['detail']])
    for ew in G6['expiring_warn']:
        gate_rows.append(['Gate 6｜资质证书有效', 'PASS(临期预警)', 0, ew['store'], f"{ew['emp']}({ew['name']})", ew['expiry'], ew['detail']])
    write_table(wb, '六项硬门禁终审明细', '发布前6项硬门禁逐项审查与阻断/边界判例清单',
                ['门禁项目', '判定状态', '阻断计数', '门店', '对象/槽位', '涉及日期/效期', '核验依据与定位说明'],
                gate_rows, [22, 14, 10, 10, 18, 16, 62])

    # 3. 门店核心槽位与成本核算
    slot_cost_rows = []
    for r in G2['slot_rows']:
        slot_cost_rows.append([
            '核心槽位矩阵', r['store'], f"{r['date']}({r['weekday']}/{r['dtype']})",
            f"MGR早{r['mgr_m']}/晚{r['mgr_e']}", f"CSH早{r['csh_m']}/晚{r['csh_eve']}",
            r['adv'], r['stk'], r['status'],
            'CD-S01周六晚间CSH实配0<1(E22调休LV/E24休OFF)' if r['status'] == 'FAIL' else '全部核心槽位达标',
        ])
    for st in ['SH-S01', 'CD-S01']:
        sv = G3['stores'][st]
        for role in ['MGR', 'ADV', 'CSH', 'STK']:
            rb = sv['role_breakdown'][role]
            slot_cost_rows.append([
                '分岗位工时成本', st, f'{role}({ROLE_NAMES[role]})',
                f'人数={rb["headcount"]}', f'总工时={rb["hours"]:.1f}h',
                f'加班={rb["ot"]:.1f}h', f'成本={rb["cost"]:.2f} CNY',
                '明细核算', f'占门店成本{rb["cost"]/sv["total_cost"]*100:.1f}%',
            ])
        slot_cost_rows.append([
            '门店预算对比', st, sv['name'],
            f'工时{sv["total_hours"]:.1f}/{sv["hour_budget"]:.1f}h',
            f'工时率{sv["hour_ratio_pct"]:.1f}%',
            f'成本{sv["total_cost"]:.2f}/{sv["cost_budget"]:.2f}',
            f'成本率{sv["cost_ratio_pct"]:.1f}%',
            sv['status'], f'剩余预算空间 {sv["cost_headroom"]:.2f} CNY',
        ])
    for e in EMPLOYEES:
        th, rh, oh, c = calc_emp_hours_and_cost(e)
        slot_cost_rows.append([
            '员工周工时成本', e['store'], f'{e["id"]}({e["name"]}/{e["role"]})',
            e['etype'], f'时薪{e["rate"]:.2f}CNY',
            f'周工时{th:.1f}h(正常{rh:.1f}/加班{oh:.1f})',
            f'周人工成本{c:.2f} CNY',
            f'连班最多{max_consecutive_workdays(e["shifts"])}天',
            '/'.join(e['shifts']),
        ])
    write_table(wb, '门店核心槽位与成本核算', '84个核心槽位核验矩阵与分店/分岗/分人周工时成本核算（CNY）',
                ['板块', '门店', '日期/岗位/员工', '栏位1', '栏位2', '栏位3', '栏位4', '状态/连班', '说明/周排班序列'],
                slot_cost_rows, [14, 10, 20, 16, 18, 22, 20, 14, 42])

    # 4. 48h签收回执与催办名单
    rc_out = []
    for st in ['SH-S01', 'CD-S01']:
        bs = RECEIPTS['by_store'][st]
        rc_out.append([
            '分店签收汇总', st, bs['name'], f'应签{bs["total"]}人',
            f'48h内有效已签{bs["signed"]}人', f'未签/异议{bs["unsigned"]}人',
            f'{bs["rate_pct"]:.1f}%', '>=90.0%且关键岗0未签',
            '未达标（核心收银未签）' if not bs['pass_90'] or bs['core_unsigned'] else '达标',
            f'核心岗位(MGR/CSH)未签{bs["core_unsigned"]}人',
        ])
    rc_out.append([
        '两店总计汇总', 'ALL', '上海+成都合计', f'应签{RECEIPTS["total"]}人',
        f'48h内有效已签{RECEIPTS["signed"]}人', f'未签/异议{RECEIPTS["unsigned"]}人',
        f'{RECEIPTS["rate_pct"]:.1f}%', '>=90.0%且关键岗0未签',
        '未达标（需立即催办5人）', f'距90%门槛差{max(0, int(0.9*RECEIPTS["total"]+0.999)-RECEIPTS["signed"])}人',
    ])
    for ch in RECEIPTS['chase_list']:
        rc_out.append([
            '催办明细名单', ch['store'], ch['store_name'], f"{ch['emp']}({ch['name']})",
            f"{ch['role']}({ch['title']})", ch['status'], ch['prio'], ch['sla'],
            ch['owner'], f"电话{ch['phone']}｜{ch['note']}",
        ])
    write_table(wb, '48h签收回执与催办名单', f'48h员工签收回执率追踪（{PUSH_TIME}~{AUDIT_TIME}）与分级催办名单',
                ['类别', '门店', '门店名称', '员工/人数', '岗位/已签', '状态/未签', '签收率/催办级',
                 '门槛/SLA', '结论/责任人', '备注与电话触达'],
                rc_out, [14, 10, 14, 16, 16, 14, 16, 26, 20, 44])

    # 5. 窗口期换班联审台账
    sw_out = [[
        r['id'], r['apply_time'], r['store'], r['stype'], r['emp_a'], r['emp_b'],
        r['date'], r['change'], r['s1'], r['s2'], r['s3'], r['s4'],
        f'{r["cost_delta"]:+.2f}', f'{r["new_store_cost"]:.2f}', r['decision'], r['reason'],
    ] for r in SWAP_RES]
    write_table(wb, '窗口期换班联审台账', '发布窗口期5笔换班/替班申请五维联审结果',
                ['申请编号', '申请时间', '门店', '申请类型', '原排班员工', '接替员工',
                 '日期', '班次变动', 'S1资质', 'S2可用', 'S3合规', 'S4预算槽位',
                 '成本增量CNY', '变动后店成本CNY', '裁定结论', '判定依据与执行条件'],
                sw_out, [10, 16, 10, 16, 16, 16, 12, 24, 8, 8, 8, 10, 12, 16, 14, 54])

    # 6. 口径与整改闭环路径
    cal_rows = [
        ['排班周期与币种', f'国内2直营旗舰店（SH-S01/CD-S01）常态周 {PERIOD_START}~{PERIOD_END}，全口径人民币CNY', '附件01/02'],
        ['劳动合规L1~L5', '全职单日<=10h、周<=48h（>40h须批复且按1.5x计薪）；兼职单日<=4h、周<=24h（1.0x）；相邻班次间隔>=11.0h；连班<=6天', '附件05'],
        ['核心槽位计数', '2店×7天×6槽=84检查点；同一班次一人仅计一个主责核心槽位，MGR不可双算顶替CSH', '附件02/05'],
        ['48h签收回执口径', f'{PUSH_TIME}推送->{AUDIT_TIME}截止；仅「已签收」计入分子；已读未签/未读未签/异议待处理不计入，门槛>=90%且关键岗0未签', '附件04/05'],
        ['整改闭环第1步', '闭环Gate 1/4/5/6共7处个人排班阻断：调整E04周二/三班次间隔、补E23加班审批或减班、撤E07周三P4与E28周五P4、E12 11-20改标LV、停用过期证E11/11-21后E19', '六项门禁明细'],
        ['整改闭环第2步', '执行SW-01（同意）与SW-05（有条件批准：补录E26周六8h加班审批单，增成本+384.00 CNY后CD-S01成本仍<=17800预算，同时关闭Gate 2周六晚班收银缺口）', '换班联审台账'],
        ['整改闭环第3步', '完成5名未签收/异议员工催办与改版重推（重点E12改班后重签、E09/E23核心收银12:00前电联确认），全员达标后进入v1.1正式锁定发布', '签收与催办名单'],
    ]
    write_table(wb, '口径与整改闭环路径', '指标口径、数据血缘与正式锁定发布前闭环执行路径',
                ['项目', '公式/执行口径/闭环动作', '依据来源'], cal_rows, [20, 96, 20])

    wb.save(os.path.join(DEL, '门店排班发布管控台账.xlsx'))


def build_stats():
    emp_summary = []
    for e in EMPLOYEES:
        th, rh, oh, c = calc_emp_hours_and_cost(e)
        emp_summary.append(dict(
            id=e['id'], name=e['name'], store=e['store'], role=e['role'], etype=e['etype'],
            rate=e['rate'], total_hours=th, reg_hours=rh, ot_hours=oh, cost=c,
            max_consec=max_consecutive_workdays(e['shifts']),
            receipt=e['receipt'][0],
        ))
    swap_counts = {
        '同意': sum(1 for r in SWAP_RES if r['decision'] == '同意'),
        '有条件批准': sum(1 for r in SWAP_RES if r['decision'] == '有条件批准'),
        '驳回': sum(1 for r in SWAP_RES if r['decision'] == '驳回'),
    }
    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby国内2直营旗舰店常态周排班计划发布管控',
        stores=list(STORES.keys()),
        period=f'{PERIOD_START}~{PERIOD_END}',
        push_time=PUSH_TIME,
        audit_time=AUDIT_TIME,
        currency='CNY',
        employee_count=len(EMPLOYEES),
        schedule_rows=len(EMPLOYEES) * len(DATES),
        publish_decision=PUBLISH_DECISION,
        gates_summary=dict(
            total_gates=len(GATES),
            passed=GATES_PASSED,
            failed=GATES_FAILED,
            total_fail_items=GATE_FAIL_ITEMS,
            gates=[dict(
                gate=g['gate'],
                status=g['status'],
                fail_count=g['fail_count'],
            ) for g in GATES],
            gate1=G1,
            gate2={k: v for k, v in G2.items() if k != 'slot_rows'},
            gate3=G3,
            gate4=G4,
            gate5=G5,
            gate6=G6,
        ),
        receipts=RECEIPTS,
        swaps=dict(
            total=len(SWAP_RES),
            counts=swap_counts,
            items=SWAP_RES,
        ),
        employees=emp_summary,
    )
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
    print('PUBLISH_DECISION:', PUBLISH_DECISION, f'({GATES_PASSED}/6 PASS, {GATES_FAILED}/6 FAIL, fail_items={GATE_FAIL_ITEMS})')
    for g in GATES:
        print(f"  {g['gate']}: {g['status']} (fail_count={g['fail_count']})")
    for st, sv in G3['stores'].items():
        print(f"  {st}: hours={sv['total_hours']}/{sv['hour_budget']} ({sv['hour_ratio_pct']}%), cost={sv['total_cost']:.2f}/{sv['cost_budget']:.2f} ({sv['cost_ratio_pct']}%)")
    print(f"  TOTAL: hours={G3['total']['hours']}/{G3['total']['hour_budget']} ({G3['total']['hour_ratio_pct']}%), cost={G3['total']['cost']:.2f}/{G3['total']['cost_budget']:.2f} ({G3['total']['cost_ratio_pct']}%)")
    print(f"  RECEIPTS: {RECEIPTS['signed']}/{RECEIPTS['total']}={RECEIPTS['rate_pct']}% | SH={RECEIPTS['by_store']['SH-S01']['signed']}/{RECEIPTS['by_store']['SH-S01']['total']}={RECEIPTS['by_store']['SH-S01']['rate_pct']}% | CD={RECEIPTS['by_store']['CD-S01']['signed']}/{RECEIPTS['by_store']['CD-S01']['total']}={RECEIPTS['by_store']['CD-S01']['rate_pct']}%")
    for r in SWAP_RES:
        print(f"  {r['id']} ({r['store']}): {r['decision']} | delta={r['cost_delta']:+.2f} | {r['reason']}")


if __name__ == '__main__':
    main()
