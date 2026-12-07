#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037511326863158 发布门店排班计划（P2 meta_hit=false）
# 场景：棉朵BloomBaby国内2直营旗舰店（SH-S01上海旗舰店、CD-S01成都旗舰店）
# 双12大促前夜突发异常紧急重发控制（2025-12-12 20:00触发，距12-13 10:00开店仅剩14h，CNY口径）。
# 突发冲击：3名关键岗位员工流感请假（12-13~12-14）+ 周六预估客流上调+35%（O2O+40%）。
# 产出：attachments 5份 + deliverables 1份（7 sheet）+ tmp/stats.json。
import json
import os
import sys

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

TID = '7709037511326863158'
SCENARIO = '棉朵BloomBaby双12前夜门店排班v1.1紧急重发控制（SH-S01/CD-S01，距开店14h，CNY）'
TRIGGER_TIME = '2025-12-12 20:00'
OPEN_TIME = '2025-12-13 10:00'
TRACK_SNAPSHOT = '2025-12-12 23:30'
WEEK_DATES = [
    ('2025-12-08', '周一', '冻结'),
    ('2025-12-09', '周二', '冻结'),
    ('2025-12-10', '周三', '冻结'),
    ('2025-12-11', '周四', '冻结'),
    ('2025-12-12', '周五', '冻结'),
    ('2025-12-13', '周六', '可重发'),
    ('2025-12-14', '周日', '可重发'),
]

# 班次定义
SHIFTS = {
    'M': ('早班(M)', '09:30-18:00', 8.0, 9.5, 18.0),
    'A': ('中班(A)', '12:00-20:30', 8.0, 12.0, 20.5),
    'E': ('晚班(E)', '14:00-22:30', 8.0, 14.0, 22.5),
    'E_INV': ('晚班盘点(E)', '14:30-23:00', 8.0, 14.5, 23.0),
    'P4_E': ('晚高峰短班(P4)', '18:00-22:00', 4.0, 18.0, 22.0),
    'P4_D': ('日间短班(P4)', '14:00-18:00', 4.0, 14.0, 18.0),
}

# 门店基础信息
STORES = {
    'SH-S01': dict(name='上海旗舰店', region='华东区', manager='陈思敏', open_hours='10:00-22:00',
                   fcst_sat_v10=680, fcst_sat_o2o_v10=160,
                   fcst_sun_v10=620, fcst_sun_o2o_v10=145,
                   traffic_up_sat=0.35, o2o_up_sat=0.40),
    'CD-S01': dict(name='成都旗舰店', region='西南区', manager='张承志', open_hours='10:00-22:00',
                   fcst_sat_v10=520, fcst_sat_o2o_v10=120,
                   fcst_sun_v10=480, fcst_sun_o2o_v10=110,
                   traffic_up_sat=0.35, o2o_up_sat=0.40),
}

# 劳动合规与薪酬阈值（附件05固化）
RULES_PARAM = {
    'L1_min_rest_hours': 11.0,
    'L2_max_consec_days': 6,
    'L3_ft_std_week_hours': 40.0,
    'L3_ft_max_week_hours': 50.0,
    'L3_ft_max_daily_ot': 3.0,
    'L3_pt_max_daily_hours': 4.0,
    'L3_pt_max_week_hours': 24.0,
    'mult_std': 1.0,
    'mult_weekend_ot': 2.0,
    'mult_weekday_ot': 1.5,
    'cross_store_allowance': 50.0,
    'sick_allowance_ratio': 0.70,
}

# ============================================================
# 主数据1：28名门店在编员工 + Mon-Fri排班 + v1.0周末排班
# 格式：week_v10 为7天 dict {'2025-12-08': (shift_code, role, slot_id) or None}
# ============================================================
STORE_STAFF = [
    # ---------- SH-S01 上海旗舰店（15人） ----------
    dict(eid='SH-E01', name='陈思敏', store='SH-S01', emp_type='全职', role='值班店长',
         certs=['值班店长授权', '顾问认证', '大件安装认证', '收银权限', '闭店结算'], wage=55.0,
         mon_fri=[('2025-12-09', 'M', '值班店长'), ('2025-12-10', 'M', '值班店长'), ('2025-12-12', 'M', '值班店长')],
         wk_v10=[('2025-12-13', 'M', '值班店长', 'SH-1213-M-MGR1'), ('2025-12-14', 'M', '值班店长', 'SH-1214-M-MGR1')],
         avail_sat='原排早班(可留任)', avail_sun='原排早班(可留任)', sick=False),
    dict(eid='SH-E02', name='林致远', store='SH-S01', emp_type='全职', role='育婴顾问',
         certs=['顾问认证', '大件安装认证', '收银权限'], wage=42.0,
         mon_fri=[('2025-12-08', 'A', '育婴顾问'), ('2025-12-09', 'A', '育婴顾问'),
                  ('2025-12-11', 'A', '育婴顾问'), ('2025-12-12', 'A', '育婴顾问')],
         wk_v10=[('2025-12-13', 'A', '育婴顾问', 'SH-1213-A-CONS1')],
         avail_sat='原排中班(可留任)', avail_sun='原休可应急支援(早/中/晚班均可)', sick=False),
    dict(eid='SH-E03', name='周晓雯', store='SH-S01', emp_type='全职', role='育婴顾问',
         certs=['顾问认证', '大件安装认证', '门店急救资质'], wage=42.0,
         mon_fri=[('2025-12-08', 'M', '育婴顾问'), ('2025-12-09', 'M', '育婴顾问'), ('2025-12-12', 'M', '育婴顾问')],
         wk_v10=[('2025-12-13', 'M', '育婴顾问', 'SH-1213-M-CONS1'), ('2025-12-14', 'M', '育婴顾问', 'SH-1214-M-CONS1')],
         avail_sat='突发流感病假不可出勤', avail_sun='突发流感病假不可出勤', sick=True),
    dict(eid='SH-E04', name='许雅婷', store='SH-S01', emp_type='全职', role='育婴顾问',
         certs=['顾问认证', '大件安装认证'], wage=40.0,
         mon_fri=[('2025-12-08', 'E', '育婴顾问'), ('2025-12-09', 'E', '育婴顾问'), ('2025-12-10', 'E', '育婴顾问')],
         wk_v10=[('2025-12-13', 'E', '育婴顾问', 'SH-1213-E-CONS1'), ('2025-12-14', 'E', '育婴顾问', 'SH-1214-E-CONS1')],
         avail_sat='原排晚班(可留任)', avail_sun='原排晚班(可留任)', sick=False),
    dict(eid='SH-E05', name='顾明哲', store='SH-S01', emp_type='全职', role='育婴顾问',
         certs=['顾问认证'], wage=38.0,
         mon_fri=[('2025-12-08', 'M', '育婴顾问'), ('2025-12-09', 'M', '育婴顾问'), ('2025-12-12', 'M', '育婴顾问')],
         wk_v10=[('2025-12-14', 'A', '育婴顾问', 'SH-1214-A-CONS1')],
         avail_sat='原休可应急支援(早/中班均可，无大件认证)', avail_sun='原排中班(可留任)', sick=False),
    dict(eid='SH-E06', name='唐婉清', store='SH-S01', emp_type='全职', role='收银员',
         certs=['收银权限', '闭店结算'], wage=36.0,
         mon_fri=[('2025-12-08', 'M', '收银员'), ('2025-12-09', 'M', '收银员'), ('2025-12-11', 'M', '收银员')],
         wk_v10=[('2025-12-13', 'M', '收银员', 'SH-1213-M-CASH1'), ('2025-12-14', 'M', '收银员', 'SH-1214-M-CASH1')],
         avail_sat='原排早班(可留任)', avail_sun='原排早班(可配合跨班调至晚班)', sick=False),
    dict(eid='SH-E07', name='沈佳妮', store='SH-S01', emp_type='全职', role='收银员',
         certs=['收银权限'], wage=35.0,
         mon_fri=[('2025-12-08', 'A', '收银员'), ('2025-12-09', 'A', '收银员'), ('2025-12-10', 'A', '收银员')],
         wk_v10=[('2025-12-13', 'A', '收银员', 'SH-1213-A-CASH1')],
         avail_sat='原排中班(可留任)', avail_sun='原休可应急支援(早/中班均可，无闭店权限)', sick=False),
    dict(eid='SH-E08', name='陆子轩', store='SH-S01', emp_type='全职', role='收银员',
         certs=['收银权限', '闭店结算'], wage=36.0,
         mon_fri=[('2025-12-08', 'E', '收银员'), ('2025-12-11', 'E', '收银员'), ('2025-12-12', 'E', '收银员')],
         wk_v10=[('2025-12-13', 'E', '收银员', 'SH-1213-E-CASH1'), ('2025-12-14', 'E', '收银员', 'SH-1214-E-CASH1')],
         avail_sat='突发流感病假不可出勤', avail_sun='突发流感病假不可出勤', sick=True),
    dict(eid='SH-E09', name='王珂', store='SH-S01', emp_type='全职', role='收银员',
         certs=['收银权限', '闭店结算', '顾问认证'], wage=37.0,
         mon_fri=[('2025-12-08', 'E', '收银员'), ('2025-12-09', 'E', '收银员'),
                  ('2025-12-10', 'E', '收银员'), ('2025-12-11', 'E', '收银员')],
         wk_v10=[],
         avail_sat='原休可应急支援(仅中/晚班可出)', avail_sun='家中有老人体检陪诊不可出勤', sick=False),
    dict(eid='SH-E10', name='赵一鸣', store='SH-S01', emp_type='全职', role='理货员',
         certs=['理货陈列', '收银权限'], wage=32.0,
         mon_fri=[('2025-12-08', 'M', '理货员'), ('2025-12-09', 'M', '理货员'),
                  ('2025-12-10', 'M', '理货员'), ('2025-12-11', 'M', '理货员'),
                  ('2025-12-12', 'E_INV', '理货员')],
         wk_v10=[],
         avail_sat='周五盘点至23:00(已满40h且连上5天，未获有效联签)', avail_sun='原休(需防7天连班)', sick=False),
    dict(eid='SH-E11', name='孙悦', store='SH-S01', emp_type='全职', role='理货员',
         certs=['理货陈列', 'O2O打包系统权限'], wage=33.0,
         mon_fri=[('2025-12-08', 'M', '理货员'), ('2025-12-10', 'M', '理货员'), ('2025-12-12', 'M', '理货员')],
         wk_v10=[('2025-12-13', 'M', '理货员', 'SH-1213-M-STCK1'), ('2025-12-14', 'M', '理货员', 'SH-1214-M-STCK1')],
         avail_sat='原排早班(可留任)', avail_sun='原排早班(可留任)', sick=False),
    dict(eid='SH-E12', name='周涛', store='SH-S01', emp_type='全职', role='理货员',
         certs=['理货陈列', 'O2O打包系统权限'], wage=33.0,
         mon_fri=[('2025-12-09', 'A', '理货员'), ('2025-12-11', 'A', '理货员'), ('2025-12-12', 'A', '理货员')],
         wk_v10=[('2025-12-13', 'A', '理货员', 'SH-1213-A-STCK1'), ('2025-12-14', 'A', '理货员', 'SH-1214-A-STCK1')],
         avail_sat='原排中班(可留任)', avail_sun='原排中班(可留任)', sick=False),
    dict(eid='SH-E13', name='冯露', store='SH-S01', emp_type='全职', role='O2O打包',
         certs=['O2O打包系统权限', '理货陈列'], wage=34.0,
         mon_fri=[('2025-12-08', 'E', 'O2O打包'), ('2025-12-09', 'E', 'O2O打包'), ('2025-12-10', 'E', 'O2O打包')],
         wk_v10=[('2025-12-13', 'E', 'O2O打包', 'SH-1213-E-O2O1'), ('2025-12-14', 'E', 'O2O打包', 'SH-1214-E-O2O1')],
         avail_sat='原排晚班(可留任)', avail_sun='原排晚班(可留任)', sick=False),
    dict(eid='SH-E14', name='吴晨曦', store='SH-S01', emp_type='全职', role='O2O打包',
         certs=['O2O打包系统权限', '理货陈列'], wage=34.0,
         mon_fri=[('2025-12-10', 'A', 'O2O打包'), ('2025-12-11', 'A', 'O2O打包'), ('2025-12-12', 'A', 'O2O打包')],
         wk_v10=[('2025-12-13', 'A', 'O2O打包', 'SH-1213-A-O2O1'), ('2025-12-14', 'A', 'O2O打包', 'SH-1214-A-O2O1')],
         avail_sat='原排中班(可留任)', avail_sun='原排中班(可留任)', sick=False),
    dict(eid='SH-E15', name='何佳琪', store='SH-S01', emp_type='长期兼职', role='理货员',
         certs=['理货陈列', 'O2O打包系统权限', '收银权限'], wage=30.0,
         mon_fri=[('2025-12-08', 'P4_D', '理货员'), ('2025-12-09', 'P4_D', '理货员'),
                  ('2025-12-11', 'P4_D', '理货员'), ('2025-12-12', 'P4_D', '理货员')],
         wk_v10=[],
         avail_sat='非全日制兼职仅可出4h晚高峰短班(18:00-22:00)', avail_sun='原休(周日不排)', sick=False),

    # ---------- CD-S01 成都旗舰店（13人） ----------
    dict(eid='CD-E01', name='张承志', store='CD-S01', emp_type='全职', role='值班店长',
         certs=['值班店长授权', '顾问认证', '大件安装认证', '收银权限', '闭店结算'], wage=50.0,
         mon_fri=[('2025-12-09', 'M', '值班店长'), ('2025-12-10', 'M', '值班店长'), ('2025-12-12', 'M', '值班店长')],
         wk_v10=[('2025-12-13', 'M', '值班店长', 'CD-1213-M-MGR1'), ('2025-12-14', 'M', '值班店长', 'CD-1214-M-MGR1')],
         avail_sat='原排早班(可留任)', avail_sun='原排早班(可留任)', sick=False),
    dict(eid='CD-E02', name='陈思琪', store='CD-S01', emp_type='全职', role='育婴顾问',
         certs=['顾问认证', '大件安装认证'], wage=38.0,
         mon_fri=[('2025-12-08', 'M', '育婴顾问'), ('2025-12-09', 'M', '育婴顾问'), ('2025-12-11', 'M', '育婴顾问')],
         wk_v10=[('2025-12-13', 'M', '育婴顾问', 'CD-1213-M-CONS1'), ('2025-12-14', 'M', '育婴顾问', 'CD-1214-M-CONS1')],
         avail_sat='原排早班(可留任)', avail_sun='原排早班(可留任)', sick=False),
    dict(eid='CD-E03', name='刘浩然', store='CD-S01', emp_type='全职', role='育婴顾问',
         certs=['顾问认证', '大件安装认证', '理货陈列'], wage=38.0,
         mon_fri=[('2025-12-08', 'A', '育婴顾问'), ('2025-12-09', 'A', '育婴顾问'),
                  ('2025-12-11', 'A', '育婴顾问'), ('2025-12-12', 'A', '育婴顾问')],
         wk_v10=[('2025-12-13', 'A', '育婴顾问', 'CD-1213-A-CONS1')],
         avail_sat='原排中班(可留任)', avail_sun='家中有事不可出勤', sick=False),
    dict(eid='CD-E04', name='杨晓敏', store='CD-S01', emp_type='全职', role='育婴顾问',
         certs=['顾问认证'], wage=36.0,
         mon_fri=[('2025-12-08', 'E', '育婴顾问'), ('2025-12-09', 'E', '育婴顾问'), ('2025-12-10', 'E', '育婴顾问')],
         wk_v10=[('2025-12-13', 'E', '育婴顾问', 'CD-1213-E-CONS1'), ('2025-12-14', 'E', '育婴顾问', 'CD-1214-E-CONS1')],
         avail_sat='原排晚班(可留任)', avail_sun='原排晚班(可留任)', sick=False),
    dict(eid='CD-E05', name='廖思琪', store='CD-S01', emp_type='全职', role='O2O打包',
         certs=['O2O打包系统权限', '理货陈列'], wage=34.0,
         mon_fri=[('2025-12-08', 'M', 'O2O打包'), ('2025-12-09', 'M', 'O2O打包'), ('2025-12-12', 'M', 'O2O打包')],
         wk_v10=[('2025-12-13', 'A', 'O2O打包', 'CD-1213-A-O2O1'), ('2025-12-14', 'M', 'O2O打包', 'CD-1214-M-O2O1')],
         avail_sat='突发流感病假不可出勤', avail_sun='突发流感病假不可出勤', sick=True),
    dict(eid='CD-E06', name='邓伟', store='CD-S01', emp_type='全职', role='育婴顾问',
         certs=['顾问认证', 'O2O打包系统权限'], wage=36.0,
         mon_fri=[('2025-12-08', 'M', '育婴顾问'), ('2025-12-09', 'M', '育婴顾问'),
                  ('2025-12-11', 'M', '育婴顾问'), ('2025-12-12', 'M', '育婴顾问')],
         wk_v10=[],
         avail_sat='原休可应急支援(早/中班均可)', avail_sun='原休可应急支援(已核准休息日加班)', sick=False),
    dict(eid='CD-E07', name='罗静', store='CD-S01', emp_type='全职', role='收银员',
         certs=['收银权限', '闭店结算'], wage=34.0,
         mon_fri=[('2025-12-08', 'M', '收银员'), ('2025-12-10', 'M', '收银员'), ('2025-12-12', 'M', '收银员')],
         wk_v10=[('2025-12-13', 'M', '收银员', 'CD-1213-M-CASH1'), ('2025-12-14', 'E', '收银员', 'CD-1214-E-CASH1')],
         avail_sat='原排早班(可留任)', avail_sun='原排晚班(可留任)', sick=False),
    dict(eid='CD-E08', name='谢文博', store='CD-S01', emp_type='全职', role='收银员',
         certs=['收银权限', '闭店结算'], wage=34.0,
         mon_fri=[('2025-12-09', 'A', '收银员'), ('2025-12-10', 'A', '收银员'), ('2025-12-11', 'A', '收银员')],
         wk_v10=[('2025-12-13', 'A', '收银员', 'CD-1213-A-CASH1'), ('2025-12-14', 'A', '收银员', 'CD-1214-A-CASH1')],
         avail_sat='原排中班(可留任)', avail_sun='原排中班(可留任)', sick=False),
    dict(eid='CD-E09', name='何敏', store='CD-S01', emp_type='全职', role='收银员',
         certs=['收银权限'], wage=33.0,
         mon_fri=[('2025-12-08', 'E', '收银员'), ('2025-12-09', 'E', '收银员'),
                  ('2025-12-11', 'E', '收银员'), ('2025-12-12', 'E', '收银员')],
         wk_v10=[('2025-12-13', 'E', '收银员', 'CD-1213-E-CASH1')],
         avail_sat='原排晚班(可留任)', avail_sun='原休(有私事不可出)', sick=False),
    dict(eid='CD-E10', name='彭子豪', store='CD-S01', emp_type='全职', role='理货员',
         certs=['理货陈列', 'O2O打包系统权限'], wage=31.0,
         mon_fri=[('2025-12-08', 'M', '理货员'), ('2025-12-09', 'M', '理货员'), ('2025-12-10', 'M', '理货员')],
         wk_v10=[('2025-12-13', 'A', '理货员', 'CD-1213-A-STCK1'), ('2025-12-14', 'A', '理货员', 'CD-1214-A-STCK1')],
         avail_sat='原排中班(可留任)', avail_sun='原排中班(可留任)', sick=False),
    dict(eid='CD-E11', name='蒋雪梅', store='CD-S01', emp_type='全职', role='O2O打包',
         certs=['O2O打包系统权限', '理货陈列'], wage=32.0,
         mon_fri=[('2025-12-08', 'M', '理货员'), ('2025-12-09', 'M', '理货员'), ('2025-12-12', 'M', '理货员')],
         wk_v10=[('2025-12-13', 'E', '理货员', 'CD-1213-E-STCK1'), ('2025-12-14', 'A', 'O2O打包', 'CD-1214-A-O2O1')],
         avail_sat='原排晚班(可留任)', avail_sun='原排中班(可留任)', sick=False),
    dict(eid='CD-E12', name='曾俊杰', store='CD-S01', emp_type='长期兼职', role='收银员',
         certs=['理货陈列', '收银权限'], wage=28.0,
         mon_fri=[('2025-12-08', 'P4_D', '理货员'), ('2025-12-09', 'P4_D', '理货员'),
                  ('2025-12-10', 'P4_D', '理货员'), ('2025-12-11', 'P4_D', '理货员'),
                  ('2025-12-12', 'P4_D', '理货员')],
         wk_v10=[],
         avail_sat='非全日制兼职仅可出4h晚高峰短班(18:00-22:00，无O2O权限)', avail_sun='周日达24h及6连班上限不可排', sick=False),
    dict(eid='CD-E13', name='林峰', store='CD-S01', emp_type='全职', role='O2O打包',
         certs=['O2O打包系统权限', '理货陈列'], wage=32.0,
         mon_fri=[('2025-12-08', 'M', '理货员'), ('2025-12-09', 'M', 'O2O打包'),
                  ('2025-12-10', 'M', '理货员'), ('2025-12-11', 'M', 'O2O打包'),
                  ('2025-12-12', 'M', 'O2O打包')],
         wk_v10=[],
         avail_sat='周一~五满40h，已签休息日加班审批可用于周六中班', avail_sun='周六后已连续出勤6天，周日禁排', sick=False),
]

# ============================================================
# 主数据2：应急备援池与外援名单（4人）
# ============================================================
STANDBY_POOL = [
    dict(eid='EX-01', name='苏婉宁', store='SH-S01', emp_type='跨店机动', role='育婴顾问',
         certs=['顾问认证', '大件安装认证', '门店急救资质'], wage=45.0, allowance=50.0,
         mon_fri_hours=32.0, mon_fri_days=4, last_fri_end=18.0,
         avail_sat='12-13早/中班全天可用(区域机动直调上海店)', avail_sun='12-14回杭州总部支援不可出',
         note='华东区机动顾问，周一~四在总部实训32h，周五轮休'),
    dict(eid='EX-02', name='陆佳颖', store='SH-S01', emp_type='协议外援', role='收银员',
         certs=['收银权限'], wage=38.0, allowance=0.0,
         mon_fri_hours=0.0, mon_fri_days=0, last_fri_end=None,
         avail_sat='12-13早/中/晚全天可用', avail_sun='12-14暂未签约',
         note='棉朵双12签约大促外援小时工，协议时薪38元(无加班倍率)'),
    dict(eid='EX-03', name='张凯文', store='SH-S01', emp_type='协议外援', role='O2O打包',
         certs=['O2O打包系统权限', '理货陈列'], wage=35.0, allowance=0.0,
         mon_fri_hours=0.0, mon_fri_days=0, last_fri_end=None,
         avail_sat='12-13中班可用', avail_sun='12-14已排他区仓',
         note='棉朵签约同城闪购O2O外援，协议时薪35元'),
    dict(eid='EX-04', name='钟宇航', store='CD-S01', emp_type='协议外援', role='O2O打包',
         certs=['O2O打包系统权限', '理货陈列'], wage=32.0, allowance=0.0,
         mon_fri_hours=0.0, mon_fri_days=0, last_fri_end=None,
         avail_sat='12-13中班可用', avail_sun='12-14已被他店大促外援预定不可出',
         note='成都大促认证O2O外援，协议时薪32元，周日已锁单'),
]

# ============================================================
# 主数据3：突发请假单 & 周末v1.1重估编制需求
# ============================================================
SICK_LEAVES = [
    dict(leave_id='LV-20251212-01', eid='SH-E03', name='周晓雯', store='SH-S01',
         role='育婴顾问', report_time='2025-12-12 18:15',
         dates=['2025-12-13', '2025-12-14'], reason='甲型流感高热39.2℃，附三甲医院急诊病假条',
         affected_slots=['SH-1213-M-CONS1', 'SH-1214-M-CONS1'],
         cert_warning='原岗位需持有「大件安装认证」，不可由普通无证顾问直接顶替'),
    dict(leave_id='LV-20251212-02', eid='SH-E08', name='陆子轩', store='SH-S01',
         role='收银员', report_time='2025-12-12 18:50',
         dates=['2025-12-13', '2025-12-14'], reason='急性流感伴发热，医生建议居家隔离48h',
         affected_slots=['SH-1213-E-CASH1', 'SH-1214-E-CASH1'],
         cert_warning='晚班主收银必须持有「收银权限+闭店结算」双资质'),
    dict(leave_id='LV-20251212-03', eid='CD-E05', name='廖思琪', store='CD-S01',
         role='O2O打包', report_time='2025-12-12 19:20',
         dates=['2025-12-13', '2025-12-14'], reason='流感确诊，社区卫生服务中心病假证明已核验',
         affected_slots=['CD-1213-A-O2O1', 'CD-1214-M-O2O1'],
         cert_warning='必须持有「O2O打包系统权限」，无系统权限员工不可顶岗'),
]

# 周末各门店×日期×班次×岗位的 v1.0需求 vs 病假后剩余 vs v1.1目标需求
# 需求行：(store, date, shift_code, role, v10_req, sick_lost, v11_req, min_cert, slot_hours, cause)
DEMAND_MATRIX = [
    # SH-S01 12-13 周六（客流680->918 +35%，O2O 160->224 +40%）
    ('SH-S01', '2025-12-13', 'M', '值班店长', 1, 0, 1, '值班店长授权', 8.0, '无变动'),
    ('SH-S01', '2025-12-13', 'M', '育婴顾问', 1, 1, 2, '大件安装认证(至少1人)/顾问认证', 8.0, '病假缺口+客流扩编'),
    ('SH-S01', '2025-12-13', 'M', '收银员', 1, 0, 1, '收银权限', 8.0, '无变动'),
    ('SH-S01', '2025-12-13', 'M', '理货员', 1, 0, 1, '理货陈列', 8.0, '无变动'),
    ('SH-S01', '2025-12-13', 'A', '育婴顾问', 1, 0, 1, '顾问认证', 8.0, '无变动'),
    ('SH-S01', '2025-12-13', 'A', '收银员', 1, 0, 2, '收银权限', 8.0, '客流扩编'),
    ('SH-S01', '2025-12-13', 'A', '理货员', 1, 0, 1, '理货陈列', 8.0, '无变动'),
    ('SH-S01', '2025-12-13', 'A', 'O2O打包', 1, 0, 2, 'O2O打包系统权限', 8.0, '客流扩编'),
    ('SH-S01', '2025-12-13', 'E', '育婴顾问', 1, 0, 1, '顾问认证', 8.0, '无变动'),
    ('SH-S01', '2025-12-13', 'E', '收银员', 1, 1, 1, '收银权限+闭店结算', 8.0, '病假缺口'),
    ('SH-S01', '2025-12-13', 'E', '理货员', 0, 0, 1, '理货陈列(4h晚高峰补货短班)', 4.0, '客流扩编'),
    ('SH-S01', '2025-12-13', 'E', 'O2O打包', 1, 0, 1, 'O2O打包系统权限', 8.0, '无变动'),
    # SH-S01 12-14 周日（客流620/O2O 145 不变）
    ('SH-S01', '2025-12-14', 'M', '值班店长', 1, 0, 1, '值班店长授权', 8.0, '无变动'),
    ('SH-S01', '2025-12-14', 'M', '育婴顾问', 1, 1, 1, '大件安装认证', 8.0, '病假缺口'),
    ('SH-S01', '2025-12-14', 'M', '收银员', 1, 0, 1, '收银权限(跨班联动调入)', 8.0, '跨班调出联动补位'),
    ('SH-S01', '2025-12-14', 'M', '理货员', 1, 0, 1, '理货陈列', 8.0, '无变动'),
    ('SH-S01', '2025-12-14', 'A', '育婴顾问', 1, 0, 1, '顾问认证', 8.0, '无变动'),
    ('SH-S01', '2025-12-14', 'A', '理货员', 1, 0, 1, '理货陈列', 8.0, '无变动'),
    ('SH-S01', '2025-12-14', 'A', 'O2O打包', 1, 0, 1, 'O2O打包系统权限', 8.0, '无变动'),
    ('SH-S01', '2025-12-14', 'E', '育婴顾问', 1, 0, 1, '顾问认证', 8.0, '无变动'),
    ('SH-S01', '2025-12-14', 'E', '收银员', 1, 1, 1, '收银权限+闭店结算', 8.0, '病假缺口'),
    ('SH-S01', '2025-12-14', 'E', 'O2O打包', 1, 0, 1, 'O2O打包系统权限', 8.0, '无变动'),
    # CD-S01 12-13 周六（客流520->702 +35%，O2O 120->168 +40%）
    ('CD-S01', '2025-12-13', 'M', '值班店长', 1, 0, 1, '值班店长授权', 8.0, '无变动'),
    ('CD-S01', '2025-12-13', 'M', '育婴顾问', 1, 0, 2, '顾问认证', 8.0, '客流扩编'),
    ('CD-S01', '2025-12-13', 'M', '收银员', 1, 0, 1, '收银权限', 8.0, '无变动'),
    ('CD-S01', '2025-12-13', 'A', '育婴顾问', 1, 0, 1, '顾问认证', 8.0, '无变动'),
    ('CD-S01', '2025-12-13', 'A', '收银员', 1, 0, 1, '收银权限', 8.0, '无变动'),
    ('CD-S01', '2025-12-13', 'A', '理货员', 1, 0, 1, '理货陈列', 8.0, '无变动'),
    ('CD-S01', '2025-12-13', 'A', 'O2O打包', 1, 1, 2, 'O2O打包系统权限', 8.0, '病假缺口+客流扩编'),
    ('CD-S01', '2025-12-13', 'E', '育婴顾问', 1, 0, 1, '顾问认证', 8.0, '无变动'),
    ('CD-S01', '2025-12-13', 'E', '收银员', 1, 0, 2, '收银权限(含4h晚高峰收银短班)', 4.0, '客流扩编'),
    ('CD-S01', '2025-12-13', 'E', '理货员', 1, 0, 1, '理货陈列', 8.0, '无变动'),
    # CD-S01 12-14 周日（客流480/O2O 110 不变）
    ('CD-S01', '2025-12-14', 'M', '值班店长', 1, 0, 1, '值班店长授权', 8.0, '无变动'),
    ('CD-S01', '2025-12-14', 'M', '育婴顾问', 1, 0, 1, '顾问认证', 8.0, '无变动'),
    ('CD-S01', '2025-12-14', 'M', 'O2O打包', 1, 1, 1, 'O2O打包系统权限', 8.0, '病假缺口'),
    ('CD-S01', '2025-12-14', 'A', '收银员', 1, 0, 1, '收银权限', 8.0, '无变动'),
    ('CD-S01', '2025-12-14', 'A', '理货员', 1, 0, 1, '理货陈列', 8.0, '无变动'),
    ('CD-S01', '2025-12-14', 'A', 'O2O打包', 1, 0, 1, 'O2O打包系统权限', 8.0, '无变动'),
    ('CD-S01', '2025-12-14', 'E', '育婴顾问', 1, 0, 1, '顾问认证', 8.0, '无变动'),
    ('CD-S01', '2025-12-14', 'E', '收银员', 1, 0, 1, '收银权限+闭店结算', 8.0, '无变动'),
]

# ============================================================
# 主数据4：加班/外援/跨店审批单（OT-01~OT-08）
# ============================================================
OT_APPROVALS = [
    dict(ot_id='OT-20251212-01', ot_type='跨店机动支援', store='SH-S01', eid='EX-01', name='苏婉宁',
         target_date='2025-12-13', shift='M', req_h=8.0, app_h=8.0, status='已审批',
         approver1='区域人力BP-林敏', approver2='区域运营经理-周建国', dual_signed='是',
         apply_t='2025-12-12 20:25', approve_t='2025-12-12 21:05',
         target_slot='SH-1213-M-CONS1', note='华东机动大件顾问调入上海旗舰店'),
    dict(ot_id='OT-20251212-02', ot_type='外援小时工增补', store='SH-S01', eid='EX-02', name='陆佳颖',
         target_date='2025-12-13', shift='A', req_h=8.0, app_h=8.0, status='已审批',
         approver1='区域人力BP-林敏', approver2='区域运营经理-周建国', dual_signed='是',
         apply_t='2025-12-12 20:30', approve_t='2025-12-12 21:10',
         target_slot='SH-1213-A-CASH2', note='周六中班客流+35%收银增配'),
    dict(ot_id='OT-20251212-03', ot_type='外援小时工增补', store='SH-S01', eid='EX-03', name='张凯文',
         target_date='2025-12-13', shift='A', req_h=8.0, app_h=8.0, status='已审批',
         approver1='区域人力BP-林敏', approver2='区域运营经理-周建国', dual_signed='是',
         apply_t='2025-12-12 20:32', approve_t='2025-12-12 21:12',
         target_slot='SH-1213-A-O2O2', note='周六中班O2O同城闪购+40%打包增配'),
    dict(ot_id='OT-20251212-04', ot_type='休息日超40h加班', store='SH-S01', eid='SH-E02', name='林致远',
         target_date='2025-12-14', shift='M', req_h=8.0, app_h=8.0, status='已审批',
         approver1='上海店长-陈思敏', approver2='区域运营经理-周建国', dual_signed='是',
         apply_t='2025-12-12 20:45', approve_t='2025-12-12 22:40',
         target_slot='SH-1214-M-CONS1', note='22:40完成区域经理加急联签，补齐周日大件顾问'),
    dict(ot_id='OT-20251212-05', ot_type='外援小时工增补', store='CD-S01', eid='EX-04', name='钟宇航',
         target_date='2025-12-13', shift='A', req_h=8.0, app_h=8.0, status='已审批',
         approver1='区域人力BP-林敏', approver2='区域运营经理-周建国', dual_signed='是',
         apply_t='2025-12-12 20:38', approve_t='2025-12-12 21:18',
         target_slot='CD-1213-A-O2O1', note='顶替CD-E05周六中班O2O打包'),
    dict(ot_id='OT-20251212-06', ot_type='休息日超40h加班', store='CD-S01', eid='CD-E13', name='林峰',
         target_date='2025-12-13', shift='A', req_h=8.0, app_h=8.0, status='已审批',
         approver1='成都店长-张承志', approver2='区域运营经理-周建国', dual_signed='是',
         apply_t='2025-12-12 20:42', approve_t='2025-12-12 21:35',
         target_slot='CD-1213-A-O2O2', note='成都周六O2O+40%增配，2.0x加班合规'),
    dict(ot_id='OT-20251212-07', ot_type='休息日超40h加班', store='SH-S01', eid='SH-E10', name='赵一鸣',
         target_date='2025-12-13', shift='E', req_h=8.0, app_h=4.0, status='审批不合规(驳回)',
         approver1='上海店长-陈思敏', approver2='缺区域经理联签', dual_signed='否',
         apply_t='2025-12-12 20:50', approve_t='2025-12-12 21:20',
         target_slot='SH-1213-E-STCK2', note='异常拦截：单签越权(>4h未联签)且核准4h<8h，改用SH-E15兼职4h短班'),
    dict(ot_id='OT-20251212-08', ot_type='休息日超40h加班', store='CD-S01', eid='CD-E06', name='邓伟',
         target_date='2025-12-14', shift='M', req_h=8.0, app_h=8.0, status='已审批',
         approver1='成都店长-张承志', approver2='区域运营经理-周建国', dual_signed='是',
         apply_t='2025-12-12 20:55', approve_t='2025-12-12 22:45',
         target_slot='CD-1214-M-O2O1', note='22:45完成区域经理加急联签，补齐周日O2O打包'),
]

# ============================================================
# 主数据5：v1.1 最终决策方案（14个变更/新增槽位 + 6个被规则拦截的淘汰候选审计）
# ============================================================
DECIDED_CHANGES = [
    # SH-S01 12-13 周六
    dict(slot_id='SH-1213-M-CONS1', store='SH-S01', date='2025-12-13', shift='M', role='育婴顾问',
         change_type='病假替班', gap_cause='病假缺口(SH-E03)', req_cert='大件安装认证',
         old_eid='SH-E03', old_name='周晓雯', new_eid='EX-01', new_name='苏婉宁',
         hours=8.0, pay_mode='跨店机动1.0x+津贴', ot_id='OT-20251212-01',
         note='华东机动大件顾问跨店顶岗，满足大件安装认证与急救资质'),
    dict(slot_id='SH-1213-M-CONS2', store='SH-S01', date='2025-12-13', shift='M', role='育婴顾问',
         change_type='客流扩编', gap_cause='客流+35%新增', req_cert='顾问认证',
         old_eid='-', old_name='-', new_eid='SH-E05', new_name='顾明哲',
         hours=8.0, pay_mode='标准40h内1.0x', ot_id='店长周内常规调度',
         note='原周排32h，周六增排早班后恰达40h，零加班倍率'),
    dict(slot_id='SH-1213-A-CASH2', store='SH-S01', date='2025-12-13', shift='A', role='收银员',
         change_type='客流扩编', gap_cause='客流+35%新增', req_cert='收银权限',
         old_eid='-', old_name='-', new_eid='EX-02', new_name='陆佳颖',
         hours=8.0, pay_mode='协议外援1.0x', ot_id='OT-20251212-02',
         note='外援小时工按38元/h签约补位，避免全职2.0x高成本'),
    dict(slot_id='SH-1213-A-O2O2', store='SH-S01', date='2025-12-13', shift='A', role='O2O打包',
         change_type='客流扩编', gap_cause='O2O+40%新增', req_cert='O2O打包系统权限',
         old_eid='-', old_name='-', new_eid='EX-03', new_name='张凯文',
         hours=8.0, pay_mode='协议外援1.0x', ot_id='OT-20251212-03',
         note='闪购外援按35元/h增配中班打包'),
    dict(slot_id='SH-1213-E-CASH1', store='SH-S01', date='2025-12-13', shift='E', role='收银员',
         change_type='病假替班', gap_cause='病假缺口(SH-E08)', req_cert='收银权限+闭店结算',
         old_eid='SH-E08', old_name='陆子轩', new_eid='SH-E09', new_name='王珂',
         hours=8.0, pay_mode='标准40h内1.0x', ot_id='店长周内常规调度',
         note='王珂周排32h且周五休息，顶替晚班闭店主收银达40h'),
    dict(slot_id='SH-1213-E-STCK2', store='SH-S01', date='2025-12-13', shift='P4_E', role='理货员',
         change_type='客流扩编', gap_cause='客流+35%新增', req_cert='理货陈列',
         old_eid='-', old_name='-', new_eid='SH-E15', new_name='何佳琪',
         hours=4.0, pay_mode='兼职4h短班1.0x', ot_id='店长周内常规调度',
         note='18:00-22:00晚高峰4h补货短班，兼职周工时16->20h<=24h合规'),
    # SH-S01 12-14 周日
    dict(slot_id='SH-1214-M-CONS1', store='SH-S01', date='2025-12-14', shift='M', role='育婴顾问',
         change_type='病假替班', gap_cause='病假缺口(SH-E03)', req_cert='大件安装认证',
         old_eid='SH-E03', old_name='周晓雯', new_eid='SH-E02', new_name='林致远',
         hours=8.0, pay_mode='休息日加班2.0x', ot_id='OT-20251212-04',
         note='周六中20:30->周日早09:30间隔13h>=11h；周总48h<=50h，获双签加班审批'),
    dict(slot_id='SH-1214-M-CASH1', store='SH-S01', date='2025-12-14', shift='M', role='收银员',
         change_type='跨班联动补位', gap_cause='跨班调出空缺(SH-E06调往Sun-E)', req_cert='收银权限',
         old_eid='SH-E06', old_name='唐婉清', new_eid='SH-E07', new_name='沈佳妮',
         hours=8.0, pay_mode='标准40h内1.0x', ot_id='店长周内常规调度',
         note='沈佳妮无闭店结算权，恰可补早班收银；周排32->40h零加班费'),
    dict(slot_id='SH-1214-E-CASH1', store='SH-S01', date='2025-12-14', shift='E', role='收银员',
         change_type='跨班调配替病假', gap_cause='病假缺口(SH-E08)', req_cert='收银权限+闭店结算',
         old_eid='SH-E08', old_name='陆子轩', new_eid='SH-E06', new_name='唐婉清',
         hours=8.0, pay_mode='跨班调配1.0x', ot_id='店长跨班变更核准',
         note='唐婉清由原周日早班跨班调至晚班闭店主收银，40h不变零加班成本'),
    # CD-S01 12-13 周六
    dict(slot_id='CD-1213-M-CONS2', store='CD-S01', date='2025-12-13', shift='M', role='育婴顾问',
         change_type='客流扩编', gap_cause='客流+35%新增', req_cert='顾问认证',
         old_eid='-', old_name='-', new_eid='CD-E06', new_name='邓伟',
         hours=8.0, pay_mode='标准40h内1.0x', ot_id='店长周内常规调度',
         note='邓伟Mon-Fri 32h，周六早班补齐至40h零加班费'),
    dict(slot_id='CD-1213-A-O2O1', store='CD-S01', date='2025-12-13', shift='A', role='O2O打包',
         change_type='病假替班', gap_cause='病假缺口(CD-E05)', req_cert='O2O打包系统权限',
         old_eid='CD-E05', old_name='廖思琪', new_eid='EX-04', new_name='钟宇航',
         hours=8.0, pay_mode='协议外援1.0x', ot_id='OT-20251212-05',
         note='成都认证O2O外援32元/h顶替病假空缺'),
    dict(slot_id='CD-1213-A-O2O2', store='CD-S01', date='2025-12-13', shift='A', role='O2O打包',
         change_type='客流扩编', gap_cause='O2O+40%新增', req_cert='O2O打包系统权限',
         old_eid='-', old_name='-', new_eid='CD-E13', new_name='林峰',
         hours=8.0, pay_mode='休息日加班2.0x', ot_id='OT-20251212-06',
         note='周排40->48h<=50h，连续出勤6天<=6天，已获双签加班审批'),
    dict(slot_id='CD-1213-E-CASH2', store='CD-S01', date='2025-12-13', shift='P4_E', role='收银员',
         change_type='客流扩编', gap_cause='客流+35%新增', req_cert='收银权限',
         old_eid='-', old_name='-', new_eid='CD-E12', new_name='曾俊杰',
         hours=4.0, pay_mode='兼职4h短班1.0x', ot_id='店长周内常规调度',
         note='18:00-22:00晚高峰收银4h短班，兼职周工时20->24h踩线达标'),
    # CD-S01 12-14 周日
    dict(slot_id='CD-1214-M-O2O1', store='CD-S01', date='2025-12-14', shift='M', role='O2O打包',
         change_type='病假替班', gap_cause='病假缺口(CD-E05)', req_cert='O2O打包系统权限',
         old_eid='CD-E05', old_name='廖思琪', new_eid='CD-E06', new_name='邓伟',
         hours=8.0, pay_mode='休息日加班2.0x', ot_id='OT-20251212-08',
         note='邓伟持O2O系统权限，周六早->周日早间隔15.5h，总48h<=50h且已双签'),
]

# 被规则/门禁拦截的候选核验样本（在交付物Sheet2显式留痕）
TRAP_CANDIDATES = [
    dict(slot_id='SH-1213-M-CONS1', cand_eid='SH-E05', cand_name='顾明哲',
         gate='L4岗位资质门禁', result='拦截淘汰',
         detail='仅持「顾问认证」，缺少「大件安装认证」，不可顶替SH-E03大件顾问槽位（改排至SH-1213-M-CONS2普通顾问扩编）'),
    dict(slot_id='SH-1214-E-CASH1', cand_eid='SH-E07', cand_name='沈佳妮',
         gate='L4岗位资质门禁', result='拦截淘汰',
         detail='缺少「闭店结算」权限，不可直接顶替晚班闭店主收银；改由SH-E06跨班调入晚班、SH-E07补早班'),
    dict(slot_id='SH-1213-M-STCK', cand_eid='SH-E10', cand_name='赵一鸣',
         gate='L1连班间隔红线', result='拦截淘汰',
         detail='12-12大促盘点至23:00下班，距次日早班09:30仅隔10.5h < 11.0h红线'),
    dict(slot_id='SH-1213-E-STCK2', cand_eid='SH-E10', cand_name='赵一鸣',
         gate='EMG-03审批五要素', result='拦截淘汰',
         detail='OT-20251212-07仅门店单签越权（缺区域运营经理联签）且核准4h<申请8h，驳回；改由SH-E15兼职4h短班'),
    dict(slot_id='CD-1213-A-O2O2', cand_eid='CD-E12', cand_name='曾俊杰',
         gate='L3兼职上限+L4资质', result='拦截淘汰',
         detail='非全日制兼职单日上限4h且周已排20h余4h（无法顶8h正班），且无「O2O打包系统权限」'),
    dict(slot_id='CD-1214-M-O2O1', cand_eid='CD-E13', cand_name='林峰',
         gate='L2连班天数+L3周上限', result='拦截淘汰',
         detail='周六已加班达6天连班上限且48h；若周日再排将触发连续出勤7天(>6天)及周工时56h(>50h)双违规'),
    dict(slot_id='CD-1214-M-O2O1', cand_eid='EX-04', cand_name='钟宇航',
         gate='可用性声明冲突', result='拦截淘汰',
         detail='附件02声明12-14周日已被他店大促外援锁单不可出勤；改由已双签OT-08的CD-E06邓伟顶岗'),
]

# ============================================================
# 主数据6：截至 2025-12-12 23:30 签收追踪日志
# ============================================================
# 变更直涉(13人): SLA T-4h (12-13 06:00); 病假核销(3人): 即时核销; 留任未变动(16人): SLA T-2h (12-13 08:00)
PENDING_SIGNOFF = {
    # 3名变更直涉人员待签收（均为Sat-E或Sun-M，不影响12-13早班09:30开店）
    'SH-E09': ('待签收-超时预警', None, 2, '备选兜底：T-4h(06:00)未回执由店长电话确认或启动EX-02延签+店长带班闭店'),
    'SH-E15': ('待签收', None, 1, '备选兜底：T-4h(06:00)未回执由中班SH-E12延时1h衔接或由SH-E11分担'),
    'SH-E07': ('待签收', None, 1, '备选兜底：周日早班前仍有34h，T-4h未确认由区域外援EX-02替补周日早班'),
    # 4名留任未变动人员待阅知确认
    'SH-E10': ('待签收', None, 1, '周末轮休未出勤，T-2h完成群公告阅知即可'),
    'SH-E11': ('待签收', None, 1, '周六早班人员，07:30晨会前现场/App双补签'),
    'CD-E03': ('待签收', None, 1, '周六中班人员，10:00前完成App确认'),
    'CD-E08': ('待签收', None, 1, '周六中班人员，10:00前完成App确认'),
}

# ============================================================
# 核心重算引擎（所有指标与合规判断均从主数据动态计算）
# ============================================================
ALL_PERSON_MAP = {p['eid']: dict(p) for p in STORE_STAFF}
for ex in STANDBY_POOL:
    ALL_PERSON_MAP[ex['eid']] = dict(ex)


def person_mon_fri_stats(p):
    if 'mon_fri' in p:
        hrs = sum(SHIFTS[s][2] for _, s, _ in p['mon_fri'])
        days = len(p['mon_fri'])
        fri_items = [x for x in p['mon_fri'] if x[0] == '2025-12-12']
        fri_end = SHIFTS[fri_items[-1][1]][4] if fri_items else None
        return hrs, days, fri_end
    return p['mon_fri_hours'], p['mon_fri_days'], p['last_fri_end']


def build_schedules():
    # v1.0 全周排班明细（96 Mon-Fri + 39 周末 = 135）
    v10_rows = []
    for p in STORE_STAFF:
        for d, sc, role in p['mon_fri']:
            sname, trange, hrs, st, en = SHIFTS[sc]
            v10_rows.append(dict(
                slot_id=f"{p['store']}-{d.replace('-', '')[4:]}-{sc}-{p['eid']}",
                store=p['store'], date=d, shift=sc, shift_name=sname, trange=trange,
                hours=hrs, start_h=st, end_h=en, role=role,
                eid=p['eid'], name=p['name'], emp_type=p['emp_type'], wage=p['wage'],
                frozen='冻结(已执行)', status='v1.0已发布签收'
            ))
        for d, sc, role, slot_id in p['wk_v10']:
            sname, trange, hrs, st, en = SHIFTS[sc]
            v10_rows.append(dict(
                slot_id=slot_id, store=p['store'], date=d, shift=sc, shift_name=sname, trange=trange,
                hours=hrs, start_h=st, end_h=en, role=role,
                eid=p['eid'], name=p['name'], emp_type=p['emp_type'], wage=p['wage'],
                frozen='可重发(周末)', status='v1.0已发布签收'
            ))

    # v1.1 周末排班明细：从 v1.0 周末39槽出发，移除6个病假+1个跨班调出，加入14个DECIDED_CHANGES
    sick_slot_set = {s for lv in SICK_LEAVES for s in lv['affected_slots']}
    moved_out_set = {'SH-1214-M-CASH1'}  # SH-E06 由周日早班跨班调至周日晚班

    v11_wk = []
    for r in v10_rows:
        if r['date'] not in ('2025-12-13', '2025-12-14'):
            continue
        if r['slot_id'] in sick_slot_set or r['slot_id'] in moved_out_set:
            continue
        v11_wk.append(dict(r, origin='原排留任', ot_id='无(原排留任)', pay_mode='标准1.0x', allowance=0.0))

    for ch in DECIDED_CHANGES:
        p = ALL_PERSON_MAP[ch['new_eid']]
        sc = ch['shift']
        sname, trange, hrs, st, en = SHIFTS[sc]
        allowance = p.get('allowance', 0.0) if ch['new_eid'] == 'EX-01' else 0.0
        v11_wk.append(dict(
            slot_id=ch['slot_id'], store=ch['store'], date=ch['date'], shift=sc,
            shift_name=sname, trange=trange, hours=hrs, start_h=st, end_h=en,
            role=ch['role'], eid=p['eid'], name=p['name'], emp_type=p['emp_type'],
            wage=p['wage'], frozen='v1.1紧急重发', status='v1.1拟发布',
            origin=ch['change_type'], ot_id=ch['ot_id'], pay_mode=ch['pay_mode'],
            allowance=allowance
        ))
    return v10_rows, v11_wk


V10_ALL, V11_WK = build_schedules()
V10_WK = [r for r in V10_ALL if r['date'] in ('2025-12-13', '2025-12-14')]


def compute_person_week_hours_and_compliance(schedule_wk):
    """按人重算全周工时、连续出勤天数、连班最小间隔、加班小时数与合规状态。"""
    # 建立每人每天排班映射
    by_person = {}
    for eid, p in ALL_PERSON_MAP.items():
        day_map = {}
        if 'mon_fri' in p:
            for d, sc, role in p['mon_fri']:
                _, _, hrs, st, en = SHIFTS[sc]
                day_map[d] = (sc, hrs, st, en)
        else:
            # standby EX-01..04 周一~四32h按4天(08-11)记录用于连续天数与工时上限校核
            if p['mon_fri_days'] == 4:
                for d in ['2025-12-08', '2025-12-09', '2025-12-10', '2025-12-11']:
                    day_map[d] = ('M', 8.0, 9.5, 18.0)
        by_person[eid] = day_map

    for r in schedule_wk:
        eid = r['eid']
        d = r['date']
        assert d not in by_person[eid], f'同人同日重复排班: {eid} {d}'
        by_person[eid][d] = (r['shift'], r['hours'], r['start_h'], r['end_h'])

    all_dates = [d for d, _, _ in WEEK_DATES]
    out = {}
    for eid, p in ALL_PERSON_MAP.items():
        dmap = by_person[eid]
        total_h = sum(v[1] for v in dmap.values())
        # 最长连续出勤天数
        max_consec = 0
        cur = 0
        for d in all_dates:
            if d in dmap:
                cur += 1
                max_consec = max(max_consec, cur)
            else:
                cur = 0
        # 相邻班次最小休息间隔（小时）
        min_gap = None
        for i in range(len(all_dates) - 1):
            d1, d2 = all_dates[i], all_dates[i + 1]
            if d1 in dmap and d2 in dmap:
                gap = (24.0 - dmap[d1][3]) + dmap[d2][2]
                min_gap = gap if min_gap is None else min(min_gap, gap)

        emp_type = p['emp_type']
        max_daily = max((v[1] for v in dmap.values()), default=0.0)
        if emp_type == '长期兼职':
            ot_h = max(0.0, total_h - RULES_PARAM['L3_pt_max_week_hours'])
            compliant = (
                total_h <= RULES_PARAM['L3_pt_max_week_hours']
                and max_daily <= RULES_PARAM['L3_pt_max_daily_hours']
                and max_consec <= RULES_PARAM['L2_max_consec_days']
                and (min_gap is None or min_gap >= RULES_PARAM['L1_min_rest_hours'])
            )
        elif emp_type == '协议外援':
            ot_h = 0.0
            compliant = (
                max_consec <= RULES_PARAM['L2_max_consec_days']
                and (min_gap is None or min_gap >= RULES_PARAM['L1_min_rest_hours'])
            )
        else:
            ot_h = max(0.0, total_h - RULES_PARAM['L3_ft_std_week_hours'])
            compliant = (
                total_h <= RULES_PARAM['L3_ft_max_week_hours']
                and max_consec <= RULES_PARAM['L2_max_consec_days']
                and (min_gap is None or min_gap >= RULES_PARAM['L1_min_rest_hours'])
            )
        out[eid] = dict(total_h=total_h, ot_h=ot_h, work_days=len(dmap),
                        max_consec=max_consec, min_gap=min_gap, compliant=compliant,
                        day_map=dmap)
    return out


COMP_V10 = compute_person_week_hours_and_compliance(V10_WK)
COMP_V11 = compute_person_week_hours_and_compliance(V11_WK)


def compute_slot_cost(row, comp_map):
    """按人×班次准确计算该周末槽位直接人工费用（CNY）。"""
    eid = row['eid']
    emp_type = row['emp_type']
    hrs = row['hours']
    wage = row['wage']
    allow = row.get('allowance', 0.0)
    if emp_type in ('协议外援', '长期兼职', '跨店机动'):
        mult = 1.0
    else:
        # 全职员工：若全周>40h，超出40h的部分若落在周日/周六最后新增/加班班次则按2.0x计
        total_h = comp_map[eid]['total_h']
        ot_h = comp_map[eid]['ot_h']
        if ot_h > 0:
            # 确认哪一天触发了加班（v1.1中SH-E02为12-14、CD-E13为12-13、CD-E06为12-14）
            dmap = comp_map[eid]['day_map']
            last_wk_day = max(dmap.keys())
            if row['date'] == last_wk_day:
                mult = 2.0
            else:
                mult = 1.0
        else:
            mult = 1.0
    cost = hrs * wage * mult + allow
    return mult, round(cost, 2)


def enrich_costs():
    for r in V10_WK:
        mult, cost = compute_slot_cost(r, COMP_V10)
        r['mult'] = mult
        r['cost'] = cost
    for r in V11_WK:
        mult, cost = compute_slot_cost(r, COMP_V11)
        r['mult'] = mult
        r['cost'] = cost


enrich_costs()


# 验证审批五要素
def audit_ot_approvals():
    res = []
    for ot in OT_APPROVALS:
        p = ALL_PERSON_MAP[ot['eid']]
        c1 = bool(ot['ot_id'])
        c2 = ot['status'] == '已审批'
        c3 = ot['dual_signed'] == '是'
        c4 = ot['app_h'] >= ot['req_h']
        c5 = ot['target_date'] in ('2025-12-13', '2025-12-14')
        passed = c1 and c2 and c3 and c4 and c5
        res.append(dict(ot, c1=c1, c2=c2, c3=c3, c4=c4, c5=c5, passed=passed,
                        emp_type=p['emp_type']))
    return res


OT_AUDITS = audit_ot_approvals()


# 计算签收追踪（全员32人：28在编 + 4备援）
def build_signoff_rows():
    changed_eids = {ch['new_eid'] for ch in DECIDED_CHANGES}
    sick_eids = {lv['eid'] for lv in SICK_LEAVES}
    rows = []
    for eid, p in ALL_PERSON_MAP.items():
        if eid in changed_eids:
            cat = '变更直涉'
            sla = '2025-12-13 06:00 (T-4h)'
            ch = '企业微信+排班App强确认'
        elif eid in sick_eids:
            cat = '病假核销'
            sla = '即时核销(已停班)'
            ch = '病假电子单+班次移除确认'
        else:
            cat = '留任未变动'
            sla = '2025-12-13 08:00 (T-2h)'
            ch = '企业微信群公告+App阅知'

        if eid in PENDING_SIGNOFF:
            st, st_time, remind, backup = PENDING_SIGNOFF[eid]
        else:
            st = '已签收'
            # 确定性签收时间戳（20:35~23:10之间）
            idx = list(ALL_PERSON_MAP.keys()).index(eid)
            hh = 20 + (idx % 3)
            mm = (15 + idx * 7) % 60
            st_time = f'2025-12-12 {hh:02d}:{mm:02d}'
            remind = 1
            backup = '已完成确认，无需兜底'

        rows.append(dict(
            eid=eid, name=p['name'], store=p['store'], emp_type=p['emp_type'],
            cat=cat, channel=ch, send_time='2025-12-12 20:30',
            sla=sla, status=st, sign_time=st_time, remind=remind, backup=backup
        ))
    return rows


SIGNOFF_ROWS = build_signoff_rows()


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
# 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01：v1.0已发布排班基线与周工时台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    s1_rows = [[r['slot_id'], r['store'], r['date'], r['shift_name'], r['trange'],
                r['hours'], r['role'], r['eid'], r['name'], r['emp_type'],
                f"{r['wage']:.2f}", r['frozen'], r['status']] for r in V10_ALL]
    write_table(wb, 'v1.0排班明细', 'v1.0已发布全周排班明细（2025-12-08~12-14，共135槽位）',
                ['槽位ID', '门店', '日期', '班次', '时段', '净工时h', '岗位',
                 '员工ID', '姓名', '用工类型', '基础时薪CNY', '重发边界', 'v1.0状态'],
                s1_rows, [20, 9, 12, 13, 13, 9, 10, 9, 9, 10, 12, 14, 15])

    s2_rows = []
    for p in STORE_STAFF:
        mf_h, mf_d, fri_end = person_mon_fri_stats(p)
        v10_h = COMP_V10[p['eid']]['total_h']
        wk_h = v10_h - mf_h
        std_cap = RULES_PARAM['L3_pt_max_week_hours'] if p['emp_type'] == '长期兼职' else RULES_PARAM['L3_ft_std_week_hours']
        rem_std = max(0.0, std_cap - v10_h)
        fri_txt = f"{fri_end:.1f}点" if fri_end is not None else '周五轮休'
        sat_txt = next((f"{SHIFTS[s][0]}({r})" for d, s, r, _ in p['wk_v10'] if d == '2025-12-13'), '休息')
        sun_txt = next((f"{SHIFTS[s][0]}({r})" for d, s, r, _ in p['wk_v10'] if d == '2025-12-14'), '休息')
        s2_rows.append([p['eid'], p['name'], p['store'], p['emp_type'], p['role'],
                        mf_d, mf_h, fri_txt, sat_txt, sun_txt, wk_h, v10_h, rem_std])
    write_table(wb, '员工周一至周五已排工时', '28名在编员工冻结窗工时与v1.0周末余量（CNY口径）',
                ['员工ID', '姓名', '门店', '用工类型', '主岗位', 'Mon-Fri出勤天',
                 'Mon-Fri工时h', '12-12收班', 'v1.0周六', 'v1.0周日', 'v1.0周末工时h',
                 'v1.0周总工时h', '1.0x标准余量h'],
                s2_rows, [9, 9, 9, 10, 10, 14, 14, 11, 18, 18, 14, 14, 14])

    sum_rows = []
    for st in ('SH-S01', 'CD-S01'):
        for d, wd, bd in WEEK_DATES:
            sub = [r for r in V10_ALL if r['store'] == st and r['date'] == d]
            sum_rows.append([st, d, wd, bd, len(sub), sum(r['hours'] for r in sub),
                             sum(1 for r in sub if r['shift'] == 'M'),
                             sum(1 for r in sub if r['shift'] == 'A'),
                             sum(1 for r in sub if r['shift'].startswith('E')),
                             sum(1 for r in sub if r['shift'].startswith('P4'))])
    write_table(wb, '门店日班次汇总', 'v1.0分门店分日班次与工时汇总',
                ['门店', '日期', '星期', '重发边界', '总槽位数', '总工时h',
                 '早班人次', '中班人次', '晚班人次', '短班人次'],
                sum_rows, [9, 12, 8, 11, 10, 10, 10, 10, 10, 10])
    wb.save(os.path.join(ATT, '附件01_v1.0已发布排班基线与周工时台账.xlsx'))

    # ---------- 附件02：员工花名册技能资质与应急可用性 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    e_rows = [[p['eid'], p['name'], p['store'], p['emp_type'], p['role'],
               '、'.join(p['certs']), f"{p['wage']:.2f}",
               '是' if p['sick'] else '否', COMP_V10[p['eid']]['total_h'],
               p['avail_sat'], p['avail_sun']] for p in STORE_STAFF]
    write_table(wb, '门店在编员工花名册', '28名在编员工技能资质与时薪档案（CNY）',
                ['员工ID', '姓名', '门店', '用工类型', '主岗位', '持有技能资质',
                 '基础时薪CNY', '突发病假', 'v1.0周总工时h', '12-13周六应急可用性', '12-14周日应急可用性'],
                e_rows, [9, 9, 9, 10, 10, 32, 12, 10, 14, 34, 34])

    ex_rows = [[ex['eid'], ex['name'], ex['store'], ex['emp_type'], ex['role'],
                '、'.join(ex['certs']), f"{ex['wage']:.2f}", f"{ex['allowance']:.2f}",
                ex['mon_fri_hours'], ex['mon_fri_days'], ex['avail_sat'], ex['avail_sun'], ex['note']]
               for ex in STANDBY_POOL]
    write_table(wb, '应急备援池与外援名单', '跨店机动与协议外援备选池（4人，CNY）',
                ['人员ID', '姓名', '支援门店', '用工性质', '可任岗位', '持有技能资质',
                 '协议/基础时薪CNY', '跨店补贴CNY/班', '周一至四已排h', '周一至四出勤天',
                 '12-13周六可用性', '12-14周日可用性', '备注'],
                ex_rows, [9, 9, 10, 10, 10, 30, 16, 15, 14, 14, 28, 28, 38])

    av_rows = []
    for p in STORE_STAFF:
        av_rows.append([p['eid'], p['name'], p['store'], p['emp_type'],
                        p['avail_sat'], p['avail_sun'],
                        '不可排(病假)' if p['sick'] else ('受限(4h/日且<=24h/周)' if p['emp_type'] == '长期兼职' else '可调度')])
    for ex in STANDBY_POOL:
        av_rows.append([ex['eid'], ex['name'], ex['store'], ex['emp_type'],
                        ex['avail_sat'], ex['avail_sun'], '备援池(需OT/外援审批单)'])
    write_table(wb, '周末应急可用性申报', '全员32人12-13~12-14应急可用时段与限制声明',
                ['人员ID', '姓名', '门店', '用工类型', '12-13周六可用时段', '12-14周日可用时段', '调度限制说明'],
                av_rows, [9, 9, 9, 10, 38, 38, 28])
    wb.save(os.path.join(ATT, '附件02_员工花名册技能资质与应急可用性.xlsx'))

    # ---------- 附件03：突发异常与周末客流重估单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    lv_rows = [[lv['leave_id'], lv['eid'], lv['name'], lv['store'], lv['role'],
                lv['report_time'], '、'.join(lv['dates']), len(lv['dates']),
                '、'.join(lv['affected_slots']), lv['reason'], lv['cert_warning']] for lv in SICK_LEAVES]
    write_table(wb, '突发请假异常明细', '2025-12-12 晚突发流感病假请假明细（3人×2天=6槽位）',
                ['请假单号', '员工ID', '姓名', '门店', '岗位', '上报时间',
                 '请假日期', '天数', '受影响v1.0槽位ID', '请假原因与凭证', '关键资质缺失警告'],
                lv_rows, [16, 9, 9, 9, 10, 18, 22, 7, 34, 34, 42])

    fc_rows = []
    for st, info in STORES.items():
        sat_v11 = round(info['fcst_sat_v10'] * (1 + info['traffic_up_sat']))
        sat_o2o_v11 = round(info['fcst_sat_o2o_v10'] * (1 + info['o2o_up_sat']))
        fc_rows.append([st, info['name'], '2025-12-13', '周六', info['fcst_sat_v10'], sat_v11, '+35.0%',
                        info['fcst_sat_o2o_v10'], sat_o2o_v11, '+40.0%', 'FCST-20251212-EMG(晴好+同城闪购加码)'])
        fc_rows.append([st, info['name'], '2025-12-14', '周日', info['fcst_sun_v10'], info['fcst_sun_v10'], '0.0%',
                        info['fcst_sun_o2o_v10'], info['fcst_sun_o2o_v10'], '0.0%', '维持v1.0基准(仅补病假缺口)'])
    write_table(wb, '周末客流与单量重估', '双12周末客流与同城O2O单量重估单',
                ['门店', '门店名称', '日期', '星期', 'v1.0预估客流', 'v1.1重估客流', '客流增幅',
                 'v1.0预估O2O单', 'v1.1重估O2O单', 'O2O增幅', '重估依据'],
                fc_rows, [9, 12, 12, 8, 13, 13, 10, 14, 14, 10, 34])

    dm_rows = []
    for st, d, sc, role, v10_req, sick_lost, v11_req, min_cert, sh_h, cause in DEMAND_MATRIX:
        rem = v10_req - sick_lost
        gap = v11_req - rem
        dm_rows.append([st, d, SHIFTS[sc][0], role, v10_req, sick_lost, rem, v11_req, gap, sh_h, min_cert, cause])
    write_table(wb, 'v1.0与v1.1岗位编制需求对比', '周末门店×日期×班次×岗位需求重算与净缺口矩阵',
                ['门店', '日期', '班次', '岗位', 'v1.0原人数', '病假减员', '病假后剩余',
                 'v1.1目标人数', '净待补缺口', '缺口班次工时h', '最低资质门槛', '缺口成因'],
                dm_rows, [9, 12, 13, 10, 11, 10, 11, 12, 11, 13, 28, 20])
    wb.save(os.path.join(ATT, '附件03_突发异常与周末客流重估单.xlsx'))

    # ---------- 附件04：加班审批单与紧急签收追踪表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ot_rows = [[ot['ot_id'], ot['ot_type'], ot['store'], ot['eid'], ot['name'],
                ot['target_date'], SHIFTS[ot['shift']][0], ot['req_h'], ot['app_h'],
                ot['status'], ot['approver1'], ot['approver2'], ot['dual_signed'],
                ot['apply_t'], ot['approve_t'], ot['target_slot'], ot['note']]
               for ot in OT_APPROVALS]
    write_table(wb, '紧急加班与外援审批台账', '双12前夜应急加班/跨店/外援审批台账（OT-01~OT-08）',
                ['审批单号', '申请类型', '门店', '候选员工ID', '姓名', '日期', '班次',
                 '申请时长h', '核准时长h', '审批状态', '初审人', '联签人', '双签完备',
                 '申请时间', '审批时间', '关联目标槽位', '审批备注'],
                ot_rows, [16, 14, 9, 11, 9, 12, 12, 10, 10, 16, 18, 18, 10, 17, 17, 18, 42])

    sg_rows = [[r['eid'], r['name'], r['store'], r['emp_type'], r['cat'], r['channel'],
                r['send_time'], r['sla'], r['status'], r['sign_time'] or '未签收',
                r['remind'], r['backup']] for r in SIGNOFF_ROWS]
    write_table(wb, 'v1.1签收追踪快照', f'v1.1全员签收追踪实时快照（截至 {TRACK_SNAPSHOT}，共32人）',
                ['人员ID', '姓名', '门店', '用工类型', '追踪分类', '通知触达渠道',
                 '下发时间', '签收红线SLA', '当前状态', '签收时间', '催签次数', '兜底预案说明'],
                sg_rows, [9, 9, 9, 10, 12, 24, 17, 22, 18, 17, 10, 44])

    bk_rows = [[r['eid'], r['name'], r['store'], r['cat'], r['sla'], r['status'], r['backup']]
               for r in SIGNOFF_ROWS if r['status'] != '已签收']
    write_table(wb, '应急备选兜底清单', '未签收人员兜底预案与T-4h/T-2h切换条件（7人待签收）',
                ['人员ID', '姓名', '门店', '追踪分类', '签收红线SLA', '当前状态', '超时切换兜底预案'],
                bk_rows, [9, 9, 9, 12, 22, 18, 56])
    wb.save(os.path.join(ATT, '附件04_加班审批单与紧急签收追踪表.xlsx'))

    # ---------- 附件05：紧急重发控制规则与审批合规口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['EMG-01', '应急窗口与冻结边界',
         '触发时刻2025-12-12 20:00（距12-13 10:00开店仅剩14h）。12-08~12-12历史及当日排班彻底冻结不可篡改，仅核计已发生工时与周五下班时刻；v1.1重发控制严格限定于12-13(周六)~12-14(周日)。',
         '冻结历史，只调未来两天'],
        ['EMG-02', '劳动合规四项硬门禁(L1-L4)',
         'L1相邻班次休息间隔>=11.0h；L2单周连续出勤<=6天；L3全职周标准40h/应急总工时<=50h/单日加班<=3h，非全日制兼职单日<=4h且周工时<=24h；L4岗位资质(大件安装/闭店结算/O2O系统权限/店长授权)100%硬匹配。',
         '任一违规一票拦截'],
        ['EMG-03', '加班与外援审批五要素',
         '所有超40h加班/跨店机动/外援增补须同时满足：(1)审批单号匹配；(2)状态=已审批；(3)审批人权限达标(超4h/跨店/外援须店长或人力BP+区域运营经理双签)；(4)核准时长>=实际排班时长；(5)日期覆盖周末窗口。',
         '缺一要素禁止排入v1.1'],
        ['EMG-04', '替班增补成本优先级',
         '按成本与合规最优四级梯队调度：(1)周工时<40h富余全职跨班补位(1.0x)或跨班联动调配(1.0x)；(2)合规非全日制兼职4h高峰短班(1.0x)；(3)签约协议外援(协议价1.0x)/跨店机动(1.0x+50元津贴)；(4)已双签核准的休息日全职加班(2.0x)。',
         '严禁未用尽1.0x直接高成本2.0x'],
        ['EMG-05', '客流+35%需求重算口径',
         '周六客流+35%且O2O+40%，各班次核心岗依附件03重估需求表核增7个班次(含5个8h正班与2个18:00-22:00 4h晚高峰短班)；周日客流维持v1.0基准不变，仅填补3名病假造成的3个周日缺口。',
         '与附件03需求表逐槽对齐'],
        ['EMG-06', '人工成本增量核算口径(CNY)',
         '主考核口径为在岗排班直接工时成本(v1.1周末直接工资-v1.0周末直接工资)：全职40h内周末排班按1.0x计，全周超40h部分落在周末末班按2.0x计；协议外援与兼职按1.0x计；跨店机动加计50.00 CNY/班津贴。另附列70%法定病假津贴备查口径。',
         '人民币CNY精确到分'],
        ['EMG-07', '变更分类与14h紧急签收SLA',
         '全员分三类追踪：(1)变更直涉人员须T-4h(12-13 06:00)前双渠道强确认，且所有次日早班直涉人员发版当晚必须清零；(2)病假人员完成电子单核销移除；(3)留任未变动人员须T-2h(08:00)前阅知确认；开店前T-1h(09:00)签收覆盖100%或触发备选切换。',
         '分层限时催签与兜底'],
        ['EMG-08', '紧急重发准入判定门槛',
         '当且仅当：(1)周末缺口补齐率=100%；(2)L1-L4合规违规=0；(3)v1.1所有加班/外援槽位审批五要素闭环率=100%；(4)次日早班变更人员签收=100%且未签收人员均已绑定备选兜底时，判定「准予紧急发布v1.1(追踪T-1h清零)」。',
         '不满足任一项即阻断发布'],
    ]
    write_table(wb, '紧急重发控制规则总表', '双12前夜门店排班v1.1紧急重发控制规则（EMG-01~08）',
                ['规则编号', '规则名称', '规则正文与计算口径', '执行约束'],
                rules, [12, 24, 96, 26])

    th_rows = [
        ['L1 连班休息间隔下限', '≥ 11.0 小时', '前一日下班至次日上班最小间隔(如23:00下班→次日09:30仅10.5h违规)'],
        ['L2 连续出勤天数上限', '≤ 6 天', '周一至周日连续排班不得达7天'],
        ['L3 全职周标准工时', '40.0 小时', '40h以内周末排班按1.0x正常轮班计薪'],
        ['L3 全职应急周工时上限', '≤ 50.0 小时', '含紧急加班单周最多50h，且单日加班≤3h'],
        ['L3 非全日制兼职上限', '单日≤4.0h 且 周≤24.0h', '法定非全日制用工红线，严禁顶8h正班'],
        ['L4 关键岗位资质', '100% 硬匹配', '大件安装认证/闭店结算/O2O打包系统权限/店长授权缺一不可'],
        ['加班倍率(休息日超40h)', '2.0 倍基础时薪', '仅对周累计超过40h的周末班次计2.0x'],
        ['协议外援/兼职倍率', '1.0 倍协议时薪', '按协议或兼职时薪1.0x结算，不叠加2.0x'],
        ['跨店机动补贴', '50.00 CNY / 班', '区域机动顾问跨店支援固定交通与驻店津贴'],
        ['病假津贴备查口径', '基础时薪 × 70%', '单列备查：病假冲减在岗工时成本之外的法定病假工资预算影响'],
    ]
    write_table(wb, '劳动力法规阈值与倍率表', '劳动法规阈值、加班倍率与薪酬口径参数表',
                ['参数项', '标准阈值/倍率', '适用说明'], th_rows, [24, 22, 72])

    sla_rows = [
        ['门店常规调度(≤40h内/≤24h兼职)', '门店店长单签即可', '周内富余工时调剂、纯跨班调配、合规4h兼职短班'],
        ['全职休息日加班(>40h或>4h)', '店长初审 + 区域运营经理联签', '缺区域经理联签或核准时长不足均判无效(EMG-03)'],
        ['跨店机动 / 协议外援增补', '区域人力BP + 区域运营经理双签', '须在排班发布前完成审批落库'],
        ['签收SLA-变更直涉人员', 'T-4h (2025-12-13 06:00前)', '企业微信+排班App强确认；早班变更人员需发版当晚100%确认'],
        ['签收SLA-留任未变动人员', 'T-2h (2025-12-13 08:00前)', '群公告+App阅知；T-1h(09:00)开店前清零兜底'],
    ]
    write_table(wb, '审批权限与签收SLA表', '审批层级权限与14h紧急签收SLA矩阵',
                ['场景/对象', '权限或SLA要求', '超时/违规处置动作'], sla_rows, [28, 32, 60])
    wb.save(os.path.join(ATT, '附件05_紧急重发控制规则与审批合规口径.xlsx'))


# ============================================================
# 计算全量统计并生成交付物（6 sheet）
# ============================================================
def build_summary_metrics():
    v10_wk_hours = sum(r['hours'] for r in V10_WK)
    v11_wk_hours = sum(r['hours'] for r in V11_WK)
    v10_wk_cost = round(sum(r['cost'] for r in V10_WK), 2)
    v11_wk_cost = round(sum(r['cost'] for r in V11_WK), 2)
    net_cost_delta = round(v11_wk_cost - v10_wk_cost, 2)

    sick_slots = [r for r in V10_WK if any(r['slot_id'] in lv['affected_slots'] for lv in SICK_LEAVES)]
    sick_hours = sum(r['hours'] for r in sick_slots)
    sick_wage_removed = round(sum(r['cost'] for r in sick_slots), 2)
    sick_allowance_70 = round(sick_wage_removed * RULES_PARAM['sick_allowance_ratio'], 2)

    # 分店核算
    by_store = {}
    for st in ('SH-S01', 'CD-S01'):
        s_v10 = [r for r in V10_WK if r['store'] == st]
        s_v11 = [r for r in V11_WK if r['store'] == st]
        s_sick = [r for r in sick_slots if r['store'] == st]
        c10 = round(sum(r['cost'] for r in s_v10), 2)
        c11 = round(sum(r['cost'] for r in s_v11), 2)
        h10 = sum(r['hours'] for r in s_v10)
        h11 = sum(r['hours'] for r in s_v11)
        ot_h = sum(r['hours'] for r in s_v11 if r['mult'] == 2.0)
        by_store[st] = dict(
            v10_slots=len(s_v10), v11_slots=len(s_v11),
            v10_hours=h10, v11_hours=h11, hours_delta=round(h11 - h10, 1),
            v10_cost=c10, v11_cost=c11, cost_delta=round(c11 - c10, 2),
            sick_slots=len(s_sick), sick_hours=sum(r['hours'] for r in s_sick),
            sick_cost_removed=round(sum(r['cost'] for r in s_sick), 2),
            ot_2x_hours=ot_h,
            sick_allowance_70=round(sum(r['cost'] for r in s_sick) * 0.70, 2),
        )

    # 新方案14个变更槽位成本与分项拆解
    v11_changed_rows = [r for r in V11_WK if r['origin'] != '原排留任']
    changed_cost_total = round(sum(r['cost'] for r in v11_changed_rows), 2)
    moved_out_cost = round(sum(r['cost'] for r in V10_WK if r['slot_id'] == 'SH-1214-M-CASH1'), 2)
    # 检验恒等式：v11_wk_cost - v10_wk_cost == changed_cost_total - sick_wage_removed - moved_out_cost
    assert round(changed_cost_total - sick_wage_removed - moved_out_cost, 2) == net_cost_delta

    # OT 与合规划分
    ot_2x_hours_total = sum(r['hours'] for r in V11_WK if r['mult'] == 2.0)
    ot_2x_cost_total = round(sum(r['cost'] for r in V11_WK if r['mult'] == 2.0), 2)
    ot_2x_premium_only = round(sum(r['hours'] * r['wage'] * 1.0 for r in V11_WK if r['mult'] == 2.0), 2)
    ext_cost_total = round(sum(r['cost'] for r in v11_changed_rows if r['emp_type'] in ('协议外援', '跨店机动')), 2)
    std_fill_cost_total = round(sum(r['cost'] for r in v11_changed_rows if r['mult'] == 1.0 and r['emp_type'] in ('全职', '长期兼职')), 2)

    # 签收统计
    sign_total = len(SIGNOFF_ROWS)
    sign_done = sum(1 for r in SIGNOFF_ROWS if r['status'] == '已签收')
    sign_changed = [r for r in SIGNOFF_ROWS if r['cat'] == '变更直涉']
    sign_changed_done = sum(1 for r in sign_changed if r['status'] == '已签收')
    sign_sick = [r for r in SIGNOFF_ROWS if r['cat'] == '病假核销']
    sign_sick_done = sum(1 for r in sign_sick if r['status'] == '已签收')
    sign_unchanged = [r for r in SIGNOFF_ROWS if r['cat'] == '留任未变动']
    sign_unchanged_done = sum(1 for r in sign_unchanged if r['status'] == '已签收')
    sat_m_changed_eids = {ch['new_eid'] for ch in DECIDED_CHANGES if ch['date'] == '2025-12-13' and ch['shift'] == 'M'}
    sat_m_changed_done = sum(1 for r in SIGNOFF_ROWS if r['eid'] in sat_m_changed_eids and r['status'] == '已签收')

    # 全员合规性校验（v1.1 全部32人）
    non_comp_v11 = [eid for eid, c in COMP_V11.items() if not c['compliant']]
    assert not non_comp_v11, f'v1.1存在合规违规人员: {non_comp_v11}'

    # 审批校验
    ot_passed = [a for a in OT_AUDITS if a['passed']]
    ot_rejected = [a for a in OT_AUDITS if not a['passed']]

    # 需求缺口
    total_target_gaps = sum(max(0, v11_req - (v10_req - sick_lost)) for _, _, _, _, v10_req, sick_lost, v11_req, _, _, _ in DEMAND_MATRIX)
    surge_added_slots = sum(max(0, v11_req - v10_req) for _, _, _, _, v10_req, _, v11_req, _, _, _ in DEMAND_MATRIX)
    surge_added_hours = sum(max(0, v11_req - v10_req) * sh_h for _, _, _, _, v10_req, _, v11_req, _, sh_h, _ in DEMAND_MATRIX)

    return dict(
        v10_full_week_slots=len(V10_ALL),
        v10_frozen_slots=len(V10_ALL) - len(V10_WK),
        v10_wk_slots=len(V10_WK),
        v11_wk_slots=len(V11_WK),
        v11_full_week_slots=len(V10_ALL) - len(V10_WK) + len(V11_WK),
        unchanged_wk_slots=sum(1 for r in V11_WK if r['origin'] == '原排留任'),
        changed_or_added_wk_slots=len(v11_changed_rows),
        sick_leave_staff=len(SICK_LEAVES),
        sick_leave_slots=len(sick_slots),
        sick_leave_hours=sick_hours,
        sick_wage_removed=sick_wage_removed,
        sick_allowance_70=sick_allowance_70,
        surge_added_slots=surge_added_slots,
        surge_added_hours=surge_added_hours,
        total_target_gaps=total_target_gaps,
        gap_fill_rate='100.0%',
        v10_wk_hours=v10_wk_hours,
        v11_wk_hours=v11_wk_hours,
        wk_hours_delta=round(v11_wk_hours - v10_wk_hours, 1),
        v10_wk_cost=v10_wk_cost,
        v11_wk_cost=v11_wk_cost,
        net_cost_delta=net_cost_delta,
        net_cost_delta_pct=round(net_cost_delta / v10_wk_cost * 100, 2),
        net_cost_with_sick_allowance=round(net_cost_delta + sick_allowance_70, 2),
        changed_cost_total=changed_cost_total,
        moved_out_cost=moved_out_cost,
        ot_2x_hours_total=ot_2x_hours_total,
        ot_2x_cost_total=ot_2x_cost_total,
        ot_2x_premium_only=ot_2x_premium_only,
        ext_cost_total=ext_cost_total,
        std_fill_cost_total=std_fill_cost_total,
        cross_store_allowance=50.0,
        ot_requests_total=len(OT_AUDITS),
        ot_passed_count=len(ot_passed),
        ot_rejected_count=len(ot_rejected),
        trap_candidates_blocked=len(TRAP_CANDIDATES),
        v11_compliance_violations=len(non_comp_v11),
        signoff_total=sign_total,
        signoff_done=sign_done,
        signoff_rate_pct=round(sign_done / sign_total * 100, 1),
        signoff_changed_total=len(sign_changed),
        signoff_changed_done=sign_changed_done,
        signoff_changed_pending=len(sign_changed) - sign_changed_done,
        signoff_sick_total=len(sign_sick),
        signoff_sick_done=sign_sick_done,
        signoff_unchanged_total=len(sign_unchanged),
        signoff_unchanged_done=sign_unchanged_done,
        sat_m_changed_total=len(sat_m_changed_eids),
        sat_m_changed_done=sat_m_changed_done,
        by_store=by_store,
        release_verdict='准予紧急发布v1.1（需持续追踪7名待签收人员于T-4h/T-2h/T-1h清零）',
    )


STATS_SUMMARY = build_summary_metrics()


def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    M = STATS_SUMMARY

    # ---------- Sheet 1: 执行摘要与发布判定 ----------
    sum_rows = [
        ['触发与响应窗口', f'{TRIGGER_TIME} 触发 → {OPEN_TIME} 开店（仅剩 14h）；重发限定 12-13~12-14，12-08~12-12 历史冻结', 'EMG-01'],
        ['双突发冲击规模', f"3名关键岗位流感病假({M['sick_leave_slots']}槽/{M['sick_leave_hours']}h) + 周六客流上调+35%/O2O+40%(新增{M['surge_added_slots']}槽/{M['surge_added_hours']}h)", '附件03'],
        ['总缺口与补齐率', f"净待补缺口 {M['total_target_gaps']} 槽位(6病假+7扩编)，实补 {M['total_target_gaps']}/{M['total_target_gaps']} = {M['gap_fill_rate']}（含1笔跨班联动共14个槽位变更）", 'EMG-05/08'],
        ['排班槽位与工时对比', f"全周 {M['v10_full_week_slots']}→{M['v11_full_week_slots']} 槽；周末 {M['v10_wk_slots']}→{M['v11_wk_slots']} 槽；周末工时 {M['v10_wk_hours']}h→{M['v11_wk_hours']}h（净增 +{M['wk_hours_delta']}h）", '附件01/03'],
        ['劳动合规与门禁拦截', f"v1.1 全员32人 L1-L4 违规数 = {M['v11_compliance_violations']}；过程成功拦截 {M['trap_candidates_blocked']} 项违规/无证/越权候选", 'EMG-02'],
        ['加班与外援审批闭环', f"台账 {M['ot_requests_total']} 单中 {M['ot_passed_count']} 单五要素全过，{M['ot_rejected_count']} 单越权/短批(OT-07)已拦截淘汰，v1.1 实排审批闭环率 100.0%", 'EMG-03'],
        ['2.0x加班与1.0x优先调度', f"全周超40h加班仅 {M['ot_2x_hours_total']}h(3人×8h，加班费合计 {M['ot_2x_cost_total']:.2f} CNY)，其余11槽全部通过富余1.0x/跨班/兼职4h/外援1.0x化解", 'EMG-04'],
        ['周末直接人工成本增量(CNY)', f"v1.0 {M['v10_wk_cost']:.2f} → v1.1 {M['v11_wk_cost']:.2f} CNY，净增 +{M['net_cost_delta']:.2f} CNY (+{M['net_cost_delta_pct']}%)；若含70%病假津贴备查则总增 +{M['net_cost_with_sick_allowance']:.2f} CNY", 'EMG-06'],
        ['分店成本明细(SH/CD)', f"SH-S01: {M['by_store']['SH-S01']['v10_cost']:.2f}→{M['by_store']['SH-S01']['v11_cost']:.2f} (+{M['by_store']['SH-S01']['cost_delta']:.2f} CNY)；CD-S01: {M['by_store']['CD-S01']['v10_cost']:.2f}→{M['by_store']['CD-S01']['v11_cost']:.2f} (+{M['by_store']['CD-S01']['cost_delta']:.2f} CNY)", 'EMG-06'],
        ['紧急签收追踪快照(23:30)', f"全员 {M['signoff_done']}/{M['signoff_total']} ({M['signoff_rate_pct']}%) 已签收；次日早班变更 {M['sat_m_changed_done']}/{M['sat_m_changed_total']} (100%) 清零；待签收7人(3变更+4留任)均已绑定兜底", 'EMG-07'],
        ['v1.1 最终发布判定', M['release_verdict'], 'EMG-08'],
    ]
    write_table(wb, '执行摘要与发布判定', '双12前夜门店排班v1.1紧急重发控制执行摘要与准入判定（CNY）',
                ['控制维度', '核心指标与审计结论', '规则依据'], sum_rows, [26, 88, 16])

    # ---------- Sheet 2: 受影响槽位诊断与候选核验 ----------
    diag_rows = []
    for ch in DECIDED_CHANGES:
        p = ALL_PERSON_MAP[ch['new_eid']]
        c11 = COMP_V11[ch['new_eid']]
        gap_txt = f"{c11['min_gap']:.1f}h" if c11['min_gap'] is not None else '首日无连班'
        diag_rows.append([
            ch['slot_id'], ch['store'], ch['date'], SHIFTS[ch['shift']][0], ch['role'],
            ch['gap_cause'], ch['req_cert'], '入选调度', f"{ch['new_eid']} {ch['new_name']}({p['emp_type']})",
            f"周总{c11['total_h']}h/连班{c11['max_consec']}天/最小间隔{gap_txt}/资质匹配",
            ch['ot_id'], ch['note']
        ])
    for tp in TRAP_CANDIDATES:
        diag_rows.append([
            tp['slot_id'], tp['slot_id'][:2] + '-S01', '2025-12-13/14', '-', '-',
            '候选比选核验', tp['gate'], tp['result'], f"{tp['cand_eid']} {tp['cand_name']}",
            tp['detail'], 'OT-07(若涉)' if 'OT-07' in tp['detail'] else '不通过拦截', '已剔除并改派合规人选'
        ])
    write_table(wb, '受影响槽位诊断与候选核验', '14个变更槽位选中方案与7项违规/越权候选拦截留痕',
                ['槽位ID', '门店', '日期', '班次', '岗位', '缺口/诊断成因', '资质/门禁要求',
                 '核验结论', '候选人', 'L1-L4工时与资质校核详情', '审批单号/依据', '调度决策说明'],
                diag_rows, [18, 8, 13, 12, 10, 20, 22, 10, 18, 46, 18, 36])

    # ---------- Sheet 3: v1.0与v1.1变更对比清单 ----------
    diff_rows = []
    # 1. 6个病假撤班行（展示原人撤班与替代对照）
    for ch in DECIDED_CHANGES:
        p_new = ALL_PERSON_MAP[ch['new_eid']]
        v11_item = next(r for r in V11_WK if r['slot_id'] == ch['slot_id'])
        old_str = f"{ch['old_eid']} {ch['old_name']}" if ch['old_eid'] != '-' else '无(v1.0未设此槽)'
        if ch['old_eid'] != '-':
            old_v10 = next(r for r in V10_WK if r['slot_id'] == ch['slot_id'])
            old_cost = old_v10['cost']
            old_h = old_v10['hours']
        else:
            old_cost = 0.0
            old_h = 0.0
        diff_rows.append([
            ch['slot_id'], ch['store'], ch['date'], SHIFTS[ch['shift']][0], SHIFTS[ch['shift']][1],
            ch['role'], ch['change_type'], old_str, old_h, f"{old_cost:.2f}",
            f"{ch['new_eid']} {ch['new_name']}({p_new['emp_type']})", ch['hours'],
            f"{v11_item['wage']:.2f}", f"{v11_item['mult']:.1f}x", f"{v11_item.get('allowance', 0.0):.2f}",
            f"{v11_item['cost']:.2f}", f"{v11_item['cost'] - old_cost:+.2f}", ch['ot_id'],
            '已发强确认' if ch['new_eid'] not in PENDING_SIGNOFF else PENDING_SIGNOFF[ch['new_eid']][0]
        ])
    # 附加：病假撤出与留任不变汇总说明行
    diff_rows.append([
        'SUMMARY-UNCHANGED', 'SH+CD', '12-13~12-14', '早/中/晚', '-', '全岗位',
        '原排留任(32槽)', f"原32槽留任人员", sum(r['hours'] for r in V11_WK if r['origin'] == '原排留任'),
        f"{sum(r['cost'] for r in V11_WK if r['origin'] == '原排留任'):.2f}",
        '同原32槽人员', sum(r['hours'] for r in V11_WK if r['origin'] == '原排留任'),
        '-', '1.0x', '0.00', f"{sum(r['cost'] for r in V11_WK if r['origin'] == '原排留任'):.2f}",
        '+0.00', '无需重批', '留任阅知追踪'
    ])
    write_table(wb, 'v1.0与v1.1变更对比清单', 'v1.0→v1.1 周末排班逐槽位Diff对比清单（14变更槽+32留任槽汇总，CNY）',
                ['槽位ID', '门店', '日期', '班次', '时段', '岗位', '变更类型',
                 'v1.0原排人员', 'v1.0工时h', 'v1.0费用CNY', 'v1.1新排人员', 'v1.1工时h',
                 '时薪CNY', '倍率', '跨店津贴', 'v1.1费用CNY', '费用差额CNY', '审批依据', '23:30签收态'],
                diff_rows, [18, 8, 12, 12, 12, 10, 14, 16, 10, 12, 20, 10, 10, 7, 10, 12, 12, 18, 16])

    # ---------- Sheet 4: v1.1周末完整排班表 ----------
    v11_sorted = sorted(V11_WK, key=lambda x: (x['store'], x['date'], x['start_h'], x['slot_id']))
    v11_rows = []
    for r in v11_sorted:
        c = COMP_V11[r['eid']]
        gap_txt = f"{c['min_gap']:.1f}h" if c['min_gap'] is not None else '首班无前序'
        v11_rows.append([
            r['slot_id'], r['store'], r['date'], r['shift_name'], r['trange'], r['role'],
            r['eid'], r['name'], r['emp_type'], r['origin'], r['hours'],
            f"{r['wage']:.2f}", f"{r['mult']:.1f}x", f"{r.get('allowance', 0.0):.2f}", f"{r['cost']:.2f}",
            c['total_h'], c['max_consec'], gap_txt, '合规通过' if c['compliant'] else '违规', r['ot_id']
        ])
    write_table(wb, 'v1.1周末完整排班表', '12-13~12-14 v1.1 最终可执行全量班表（46槽位，100%合规）',
                ['槽位ID', '门店', '日期', '班次', '时段', '岗位', '员工ID', '姓名', '用工类型',
                 '排班来源', '工时h', '时薪CNY', '倍率', '津贴CNY', '槽位费用CNY',
                 'v1.1周累计h', '最长连班天', '最小间隔', 'L1-L4判定', '审批依据'],
                v11_rows, [18, 8, 12, 12, 12, 10, 9, 9, 10, 14, 8, 10, 7, 10, 12, 12, 11, 11, 10, 18])

    # ---------- Sheet 5: 成本增量核算明细 ----------
    sh_new_rows = [r for r in V11_WK if r['store'] == 'SH-S01' and r['origin'] != '原排留任']
    cd_new_rows = [r for r in V11_WK if r['store'] == 'CD-S01' and r['origin'] != '原排留任']
    moved_rows = [r for r in V10_WK if r['slot_id'] == 'SH-1214-M-CASH1']
    moved_h = sum(r['hours'] for r in moved_rows)
    moved_c = round(sum(r['cost'] for r in moved_rows), 2)
    changed_h_tot = sum(r['hours'] for r in V11_WK if r['origin'] != '原排留任')
    cost_rows = [
        ['上海旗舰店(SH-S01)', 'v1.0周末基线(21槽)', M['by_store']['SH-S01']['v10_hours'], f"{M['by_store']['SH-S01']['v10_cost']:.2f}", '全员40h内1.0x排班'],
        ['上海旗舰店(SH-S01)', '病假撤班冲减(4槽)', -M['by_store']['SH-S01']['sick_hours'], f"{-M['by_store']['SH-S01']['sick_cost_removed']:.2f}", 'SH-E03与SH-E08病假移除；70%法定病假津贴备查=' + f"{M['by_store']['SH-S01']['sick_allowance_70']:.2f}元"],
        ['上海旗舰店(SH-S01)', '跨班调出(SH-E06 Sun-M)', -moved_h, f"{-moved_c:.2f}", '唐婉清由Sun-M调至Sun-E(净工时与成本平移)'],
        ['上海旗舰店(SH-S01)', f'v1.1新排替换与扩编({len(sh_new_rows)}槽)', sum(r['hours'] for r in sh_new_rows), f"{sum(r['cost'] for r in sh_new_rows):.2f}", '含EX-01跨店50元津贴+SH-E02 2.0x加班8h+EX-02/03外援+SH-E15兼职4h'],
        ['上海旗舰店(SH-S01)', 'SH-S01周末净增量合计', M['by_store']['SH-S01']['hours_delta'], f"{M['by_store']['SH-S01']['cost_delta']:+.2f}", f"v1.1总额 {M['by_store']['SH-S01']['v11_cost']:.2f} CNY"],
        ['成都旗舰店(CD-S01)', 'v1.0周末基线(18槽)', M['by_store']['CD-S01']['v10_hours'], f"{M['by_store']['CD-S01']['v10_cost']:.2f}", '全员40h内1.0x排班'],
        ['成都旗舰店(CD-S01)', '病假撤班冲减(2槽)', -M['by_store']['CD-S01']['sick_hours'], f"{-M['by_store']['CD-S01']['sick_cost_removed']:.2f}", 'CD-E05病假移除；70%法定病假津贴备查=' + f"{M['by_store']['CD-S01']['sick_allowance_70']:.2f}元"],
        ['成都旗舰店(CD-S01)', f'v1.1新排替换与扩编({len(cd_new_rows)}槽)', sum(r['hours'] for r in cd_new_rows), f"{sum(r['cost'] for r in cd_new_rows):.2f}", '含CD-E06/E13 2.0x加班16h+EX-04外援8h+CD-E12兼职4h'],
        ['成都旗舰店(CD-S01)', 'CD-S01周末净增量合计', M['by_store']['CD-S01']['hours_delta'], f"{M['by_store']['CD-S01']['cost_delta']:+.2f}", f"v1.1总额 {M['by_store']['CD-S01']['v11_cost']:.2f} CNY"],
        ['两店合并总计', 'v1.0 → v1.1 直接成本净增量', M['wk_hours_delta'], f"{M['net_cost_delta']:+.2f}", f"增幅 +{M['net_cost_delta_pct']}%；含70%病假津贴备查总增 +{M['net_cost_with_sick_allowance']:.2f} CNY"],
        ['两店合并-费用结构拆解', '2.0x加班费 / 外援跨店 / 1.0x常规补位', changed_h_tot, f"{M['changed_cost_total']:.2f}", f"2.0x加班={M['ot_2x_cost_total']:.2f}元(溢价{M['ot_2x_premium_only']:.2f}元) + 外援跨店={M['ext_cost_total']:.2f}元 + 1.0x补位={M['std_fill_cost_total']:.2f}元"],
    ]
    write_table(wb, '成本增量核算明细', '分店人工成本增量拆解与费用结构审计（CNY）',
                ['门店/范围', '成本构成项', '工时变动h', '金额CNY', '明细与口径说明'],
                cost_rows, [22, 30, 12, 14, 68])

    # ---------- Sheet 6: 加班审批五要素审计 ----------
    ot_audit_rows = []
    for a in OT_AUDITS:
        ot_audit_rows.append([
            a['ot_id'], a['ot_type'], a['store'], f"{a['eid']} {a['name']}",
            a['target_date'], SHIFTS[a['shift']][0], a['req_h'], a['app_h'],
            a['status'], '通过' if a['c1'] else '缺失', '通过' if a['c2'] else '未审批',
            '通过' if a['c3'] else '越权/缺联签', '通过' if a['c4'] else '核准不足',
            '通过' if a['c5'] else '越窗', '通过(纳入v1.1)' if a['passed'] else '拦截驳回(禁用)',
            a['target_slot'], a['note']
        ])
    write_table(wb, '加班审批五要素审计', 'OT-01~OT-08 五要素逐单合规审计（EMG-03）',
                ['审批单号', '申请类型', '门店', '员工', '日期', '班次', '申请h', '核准h',
                 '原始状态', '要素1单号匹配', '要素2已审批', '要素3权限联签', '要素4核准时长',
                 '要素5窗口覆盖', '五要素结论', '关联槽位', '审计备注'],
                ot_audit_rows, [16, 14, 9, 16, 12, 12, 8, 8, 15, 13, 12, 14, 13, 13, 16, 18, 42])

    # ---------- Sheet 7: 紧急签收追踪与兜底预案 ----------
    tr_rows = [[r['eid'], r['name'], r['store'], r['emp_type'], r['cat'], r['sla'],
                r['status'], r['sign_time'] or '未签收', r['remind'], r['backup']]
               for r in SIGNOFF_ROWS]
    write_table(wb, '紧急签收追踪与兜底预案', f'14h紧急重发全员签收追踪与超时兜底预案（快照 {TRACK_SNAPSHOT}，全员32人）',
                ['人员ID', '姓名', '门店', '用工类型', '追踪分类', '签收红线SLA',
                 '当前状态', '签收时间', '催签次数', '兜底预案与分级升级动作'],
                tr_rows, [10, 12, 9, 10, 12, 22, 18, 17, 10, 56])

    wb.save(os.path.join(DEL, '双12前夜门店排班v1.1紧急重发控制报告.xlsx'))


def main():
    generate_attachments()
    generate_deliverable()
    # 核验体积
    files = sorted([os.path.join(ATT, f) for f in os.listdir(ATT) if f.endswith('.xlsx')] +
                   [os.path.join(DEL, f) for f in os.listdir(DEL) if f.endswith('.xlsx')])
    for fp in files:
        sz = os.path.getsize(fp)
        assert sz >= 3000, f'文件过小({sz}B): {fp}'
        print(f'  {os.path.basename(fp)}: {sz} B')

    # 输出完整 stats.json
    stats = dict(
        tid=TID,
        scenario=SCENARIO,
        trigger_time=TRIGGER_TIME,
        open_time=OPEN_TIME,
        snapshot_time=TRACK_SNAPSHOT,
        currency='CNY',
        stores=list(STORES.keys()),
        roster=dict(
            in_store_total=len(STORE_STAFF),
            sh_in_store=sum(1 for p in STORE_STAFF if p['store'] == 'SH-S01'),
            cd_in_store=sum(1 for p in STORE_STAFF if p['store'] == 'CD-S01'),
            standby_pool=len(STANDBY_POOL),
            total_tracked_people=len(ALL_PERSON_MAP),
        ),
        incidents=dict(
            sick_leaves=[dict(leave_id=lv['leave_id'], eid=lv['eid'], name=lv['name'],
                              store=lv['store'], slots=lv['affected_slots']) for lv in SICK_LEAVES],
            traffic_surge_sat='+35%',
            o2o_surge_sat='+40%',
            sh_sat_traffic=f"{STORES['SH-S01']['fcst_sat_v10']}->{round(STORES['SH-S01']['fcst_sat_v10']*1.35)}",
            cd_sat_traffic=f"{STORES['CD-S01']['fcst_sat_v10']}->{round(STORES['CD-S01']['fcst_sat_v10']*1.35)}",
            sh_sat_o2o=f"{STORES['SH-S01']['fcst_sat_o2o_v10']}->{round(STORES['SH-S01']['fcst_sat_o2o_v10']*1.40)}",
            cd_sat_o2o=f"{STORES['CD-S01']['fcst_sat_o2o_v10']}->{round(STORES['CD-S01']['fcst_sat_o2o_v10']*1.40)}",
        ),
        summary=STATS_SUMMARY,
        decided_changes=[
            dict(
                slot_id=ch['slot_id'], store=ch['store'], date=ch['date'], shift=ch['shift'],
                role=ch['role'], change_type=ch['change_type'],
                old_eid=ch['old_eid'], new_eid=ch['new_eid'], new_name=ch['new_name'],
                hours=ch['hours'], ot_id=ch['ot_id'],
                v11_cost=next(r['cost'] for r in V11_WK if r['slot_id'] == ch['slot_id']),
                v11_mult=next(r['mult'] for r in V11_WK if r['slot_id'] == ch['slot_id']),
                v11_week_total_h=COMP_V11[ch['new_eid']]['total_h'],
                v11_max_consec=COMP_V11[ch['new_eid']]['max_consec'],
                v11_min_gap=COMP_V11[ch['new_eid']]['min_gap'],
            ) for ch in DECIDED_CHANGES
        ],
        ot_audits=[
            dict(ot_id=a['ot_id'], eid=a['eid'], name=a['name'], status=a['status'],
                 req_h=a['req_h'], app_h=a['app_h'], passed=a['passed']) for a in OT_AUDITS
        ],
        traps=[dict(slot_id=t['slot_id'], eid=t['cand_eid'], name=t['cand_name'], gate=t['gate'])
               for t in TRAP_CANDIDATES],
    )
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('stats written ->', sp)
    print(json.dumps(STATS_SUMMARY, ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
