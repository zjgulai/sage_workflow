#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037381387849508 核验客户身份一致性（P2 meta_hit=false）
# 场景：棉朵BloomBaby国内多账号同人识别。8个疑似簇20个账号，按设备指纹/
# 手机号/收货地址相似度/支付账户/登录IP五维证据链打分→置信度分级→合并/
# 保留/人工复核决策。含C2薅羊毛多账号判例与C3家庭账户误判边界判例。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import sys
import datetime as dt
from itertools import combinations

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

TID = '7709037381387849508'
AUDIT_DATE = '2025-11-25'

# ============================================================
# 主数据：8个疑似簇 × 20个账号。
# 证据字段全部为原始输入，五维得分、分级、决策均由本脚本重算。
# ============================================================
ACCOUNTS = [
    # ---------- C1：同人（手机号主备交叉+同设备+同支付账户） ----------
    dict(cluster='C1', account='A-1001', channel='天猫', reg='2023-03-15 14:22',
         member='M-100231', level='金卡', points=1280, baby='8月龄', stage='婴幼4-12月',
         orders90=12, gmv=4860.30, gift='否',
         phone_main='138****2201', phone_backup='-', carrier='移动', region='杭州',
         realname='王莉', id_mask='3301**********3215', birthday='1988-06-12', verified='已实名',
         device='D-8821', model='iPhone 15 Pro', os='iOS 18', login_days90=45, last_login='2025-11-24 21:08',
         ip='113.108.24.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.05), ('6-12点', 0.10), ('12-18点', 0.25), ('18-24点', 0.60)],
         addr=[('绿城桂花城', '6栋', '1502', '王莉', '住宅', 18, '是')],
         pay_type='支付宝', pay_hash='PAY-A7F2', card_tail='5520', pay_name='王莉'),
    dict(cluster='C1', account='A-1002', channel='小程序', reg='2024-09-02 09:41',
         member='M-102288', level='银卡', points=640, baby='8月龄', stage='婴幼4-12月',
         orders90=5, gmv=1230.00, gift='是',
         phone_main='136****8842', phone_backup='138****2201', carrier='联通', region='杭州',
         realname='王莉', id_mask='3301**********3215', birthday='1988-06-12', verified='已实名',
         device='D-8821', model='iPhone 15 Pro', os='iOS 18', login_days90=20, last_login='2025-11-23 22:15',
         ip='113.108.24.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.08), ('6-12点', 0.12), ('12-18点', 0.20), ('18-24点', 0.60)],
         addr=[('绿城桂花城', '6栋', '1502', '王莉莉', '住宅', 5, '是')],
         pay_type='支付宝', pay_hash='PAY-A7F2', card_tail='5520', pay_name='王莉'),
    # ---------- C2：薅羊毛多账号（同设备+72h内注册+全领新人礼+同卡尾） ----------
    dict(cluster='C2', account='A-2001', channel='小程序', reg='2025-11-20 10:14',
         member='M-31001', level='普通', points=80, baby='3月龄', stage='新生儿0-3月',
         orders90=2, gmv=89.80, gift='是',
         phone_main='159****3301', phone_backup='-', carrier='移动', region='杭州',
         realname='陈晨', id_mask='-', birthday='-', verified='未实名',
         device='D-9900', model='Redmi K70', os='Android 15', login_days90=6, last_login='2025-11-22 11:02',
         ip='175.16.88.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.30), ('6-12点', 0.10), ('12-18点', 0.35), ('18-24点', 0.25)],
         addr=[('阳光花园', '3栋', '502', '陈晨', '住宅', 2, '是')],
         pay_type='支付宝', pay_hash='PAY-C201', card_tail='8831', pay_name='陈*'),
    dict(cluster='C2', account='A-2002', channel='小程序', reg='2025-11-20 15:42',
         member='M-31002', level='普通', points=60, baby='6月龄', stage='婴幼4-12月',
         orders90=1, gmv=66.50, gift='是',
         phone_main='137****5578', phone_backup='-', carrier='移动', region='杭州',
         realname='陈辰', id_mask='-', birthday='-', verified='未实名',
         device='D-9900', model='Redmi K70', os='Android 15', login_days90=5, last_login='2025-11-22 14:26',
         ip='175.16.88.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.28), ('6-12点', 0.12), ('12-18点', 0.35), ('18-24点', 0.25)],
         addr=[('阳光花园', '7栋', '丰巢柜A12', '陈辰', '快递柜', 1, '是')],
         pay_type='微信', pay_hash='PAY-C202', card_tail='8831', pay_name='陈*'),
    dict(cluster='C2', account='A-2003', channel='抖音', reg='2025-11-21 09:03',
         member='M-31003', level='普通', points=45, baby='新生儿', stage='新生儿0-3月',
         orders90=1, gmv=72.00, gift='是',
         phone_main='186****9920', phone_backup='-', carrier='移动', region='杭州',
         realname='陈晨', id_mask='-', birthday='-', verified='未实名',
         device='D-9900', model='Redmi K70', os='Android 15', login_days90=4, last_login='2025-11-23 00:12',
         ip='175.16.88.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.32), ('6-12点', 0.10), ('12-18点', 0.33), ('18-24点', 0.25)],
         addr=[('阳光花园', '3栋', '丰巢柜A12', '陈晨', '快递柜', 1, '是')],
         pay_type='支付宝', pay_hash='PAY-C203', card_tail='8831', pay_name='陈*'),
    dict(cluster='C2', account='A-2004', channel='小程序', reg='2025-11-21 21:37',
         member='M-31004', level='普通', points=30, baby='1岁', stage='1-3岁',
         orders90=1, gmv=58.90, gift='是',
         phone_main='152****1147', phone_backup='-', carrier='移动', region='杭州',
         realname='小陈', id_mask='-', birthday='-', verified='未实名',
         device='D-9900', model='Redmi K70', os='Android 15', login_days90=3, last_login='2025-11-22 23:48',
         ip='175.16.88.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.30), ('6-12点', 0.10), ('12-18点', 0.35), ('18-24点', 0.25)],
         addr=[('阳光花园', '12栋', '菜鸟驿站', '小陈', '代收点', 1, '是')],
         pay_type='微信', pay_hash='PAY-C204', card_tail='8831', pay_name='陈*'),
    # ---------- C3：家庭账户边界（共享设备/同住/同宽带，实名证件全异） ----------
    dict(cluster='C3', account='A-3001', channel='天猫', reg='2022-06-10 19:55',
         member='M-20501', level='金卡', points=2200, baby='2岁', stage='1-3岁',
         orders90=9, gmv=3120.60, gift='否',
         phone_main='139****6614', phone_backup='-', carrier='电信', region='杭州',
         realname='李婷', id_mask='3301**********8847', birthday='1990-03-22', verified='已实名',
         device='D-5508', model='iPhone 14', os='iOS 17', login_days90=38, last_login='2025-11-24 20:33',
         ip='60.12.33.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.04), ('6-12点', 0.16), ('12-18点', 0.30), ('18-24点', 0.50)],
         addr=[('幸福里', '8栋', '1702', '李婷', '住宅', 14, '是')],
         pay_type='支付宝', pay_hash='PAY-F301', card_tail='3306', pay_name='李婷'),
    dict(cluster='C3', account='A-3002', channel='小程序', reg='2023-11-05 11:20',
         member='M-20502', level='银卡', points=930, baby='2岁', stage='1-3岁',
         orders90=6, gmv=1850.40, gift='否',
         phone_main='133****7529', phone_backup='-', carrier='电信', region='杭州',
         realname='张桂芳', id_mask='3301**********0924', birthday='1962-09-08', verified='已实名',
         device='D-5501', model='iPad Air', os='iPadOS 18', login_days90=27, last_login='2025-11-24 10:44',
         ip='60.12.33.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.02), ('6-12点', 0.35), ('12-18点', 0.40), ('18-24点', 0.23)],
         addr=[('幸福里', '8栋', '1702', '张桂芳', '住宅', 8, '是')],
         pay_type='微信', pay_hash='PAY-F302', card_tail='7715', pay_name='张桂芳'),
    dict(cluster='C3', account='A-3003', channel='门店', reg='2024-02-18 15:08',
         member='M-20503', level='普通', points=310, baby='2岁', stage='1-3岁',
         orders90=3, gmv=640.20, gift='否',
         phone_main='189****3360', phone_backup='-', carrier='电信', region='杭州',
         realname='李国强', id_mask='3301**********4451', birthday='1959-12-01', verified='已实名',
         device='D-5501', model='iPad Air', os='iPadOS 18', login_days90=15, last_login='2025-11-23 16:27',
         ip='60.12.33.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.01), ('6-12点', 0.42), ('12-18点', 0.37), ('18-24点', 0.20)],
         addr=[('幸福里', '8栋', '1702', '李国强', '住宅', 3, '是')],
         pay_type='支付宝', pay_hash='PAY-F303', card_tail='9182', pay_name='李国强'),
    # ---------- C4：独立（仅同城IP弱信号） ----------
    dict(cluster='C4', account='A-4001', channel='京东', reg='2024-05-20 13:16',
         member='M-40801', level='普通', points=150, baby='6月龄', stage='婴幼4-12月',
         orders90=3, gmv=720.00, gift='否',
         phone_main='150****8233', phone_backup='-', carrier='移动', region='杭州',
         realname='孙悦', id_mask='3301**********7780', birthday='1994-07-19', verified='已实名',
         device='D-7601', model='Huawei P60', os='HarmonyOS 4', login_days90=11, last_login='2025-11-20 19:40',
         ip='112.17.90.x', city='杭州', ip_type='移动网络',
         slots=[('0-6点', 0.06), ('6-12点', 0.22), ('12-18点', 0.32), ('18-24点', 0.40)],
         addr=[('江南豪园', '2栋', '803', '孙悦', '住宅', 3, '是')],
         pay_type='银行卡直连', pay_hash='PAY-H401', card_tail='2904', pay_name='孙悦'),
    dict(cluster='C4', account='A-4002', channel='抖音', reg='2025-01-11 20:31',
         member='M-40802', level='普通', points=90, baby='1岁', stage='1-3岁',
         orders90=2, gmv=410.50, gift='否',
         phone_main='186****4471', phone_backup='-', carrier='联通', region='杭州',
         realname='何静', id_mask='3301**********5539', birthday='1991-01-05', verified='已实名',
         device='D-7602', model='iPhone 14', os='iOS 17', login_days90=9, last_login='2025-11-19 22:05',
         ip='112.17.45.x', city='杭州', ip_type='移动网络',
         slots=[('0-6点', 0.10), ('6-12点', 0.18), ('12-18点', 0.22), ('18-24点', 0.50)],
         addr=[('城市之光', '5栋', '1104', '何静', '住宅', 2, '是')],
         pay_type='微信', pay_hash='PAY-H402', card_tail='6107', pay_name='何静'),
    # ---------- C5：同人（主手机号一致+证件一致，跨渠道） ----------
    dict(cluster='C5', account='A-5001', channel='天猫', reg='2023-08-19 10:05',
         member='M-51101', level='银卡', points=860, baby='14月龄', stage='1-3岁',
         orders90=7, gmv=2040.70, gift='否',
         phone_main='139****7716', phone_backup='-', carrier='移动', region='杭州',
         realname='刘芳', id_mask='3302**********6620', birthday='1992-11-30', verified='已实名',
         device='D-8801', model='iPhone 15', os='iOS 18', login_days90=30, last_login='2025-11-24 12:18',
         ip='101.68.120.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.05), ('6-12点', 0.20), ('12-18点', 0.35), ('18-24点', 0.40)],
         addr=[('世纪城', '9栋', '802', '刘芳', '住宅', 9, '是')],
         pay_type='支付宝', pay_hash='PAY-G501', card_tail='6674', pay_name='刘芳'),
    dict(cluster='C5', account='A-5002', channel='抖音', reg='2024-12-02 21:47',
         member='M-51102', level='普通', points=120, baby='14月龄', stage='1-3岁',
         orders90=2, gmv=350.00, gift='是',
         phone_main='139****7716', phone_backup='-', carrier='移动', region='杭州',
         realname='刘芳', id_mask='3302**********6620', birthday='1992-11-30', verified='已实名',
         device='D-8810', model='Xiaomi 14', os='Android 14', login_days90=8, last_login='2025-11-21 23:02',
         ip='101.68.77.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.12), ('6-12点', 0.15), ('12-18点', 0.23), ('18-24点', 0.50)],
         addr=[('世纪城', '9栋', '802', '刘芳', '住宅', 2, '是')],
         pay_type='微信', pay_hash='PAY-G502', card_tail='6674', pay_name='刘芳'),
    # ---------- C6：疑似（同设备+同写字楼IP，实名不同，二手设备/同事边界） ----------
    dict(cluster='C6', account='A-6001', channel='小程序', reg='2024-04-22 08:52',
         member='M-61001', level='普通', points=210, baby='10月龄', stage='婴幼4-12月',
         orders90=4, gmv=880.00, gift='否',
         phone_main='158****2045', phone_backup='-', carrier='移动', region='杭州',
         realname='张伟', id_mask='3301**********9018', birthday='1993-05-14', verified='已实名',
         device='D-7712', model='iPhone 13', os='iOS 17', login_days90=22, last_login='2025-10-30 09:12',
         ip='122.233.66.x', city='杭州', ip_type='写字楼宽带',
         slots=[('0-6点', 0.03), ('6-12点', 0.38), ('12-18点', 0.40), ('18-24点', 0.19)],
         addr=[('河畔公寓', '5栋', '301', '张伟', '住宅', 4, '是')],
         pay_type='支付宝', pay_hash='PAY-J601', card_tail='1140', pay_name='张伟'),
    dict(cluster='C6', account='A-6002', channel='抖音', reg='2025-09-15 16:40',
         member='M-61002', level='普通', points=45, baby='未填写', stage='未分层',
         orders90=1, gmv=99.00, gift='是',
         phone_main='135****8893', phone_backup='-', carrier='移动', region='杭州',
         realname='刘洋', id_mask='3301**********2763', birthday='1995-08-27', verified='已实名',
         device='D-7712', model='iPhone 13', os='iOS 17', login_days90=6, last_login='2025-11-18 13:55',
         ip='122.233.66.x', city='杭州', ip_type='写字楼宽带',
         slots=[('0-6点', 0.05), ('6-12点', 0.35), ('12-18点', 0.38), ('18-24点', 0.22)],
         addr=[('河畔公寓', '5栋', '1802', '刘洋', '住宅', 1, '是')],
         pay_type='微信', pay_hash='PAY-J602', card_tail='9032', pay_name='刘洋'),
    # ---------- C7：独立（同归属地手机号+同城IP弱信号） ----------
    dict(cluster='C7', account='A-7001', channel='天猫', reg='2023-02-14 12:30',
         member='M-70801', level='银卡', points=1120, baby='18月龄', stage='1-3岁',
         orders90=8, gmv=2680.00, gift='否',
         phone_main='137****5524', phone_backup='-', carrier='移动', region='杭州',
         realname='周洁', id_mask='3301**********3357', birthday='1990-10-02', verified='已实名',
         device='D-6401', model='vivo X100', os='Android 14', login_days90=25, last_login='2025-11-23 21:36',
         ip='115.193.14.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.04), ('6-12点', 0.20), ('12-18点', 0.30), ('18-24点', 0.46)],
         addr=[('翡翠湾', '11栋', '2201', '周洁', '住宅', 10, '是')],
         pay_type='支付宝', pay_hash='PAY-K701', card_tail='4820', pay_name='周洁'),
    dict(cluster='C7', account='A-7002', channel='京东', reg='2024-10-30 14:15',
         member='M-70802', level='普通', points=340, baby='2岁', stage='1-3岁',
         orders90=4, gmv=1150.00, gift='否',
         phone_main='136****9907', phone_backup='-', carrier='移动', region='杭州',
         realname='吴珊', id_mask='3301**********7206', birthday='1992-02-15', verified='已实名',
         device='D-6402', model='OPPO Find X7', os='Android 14', login_days90=13, last_login='2025-11-22 18:24',
         ip='115.193.208.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.06), ('6-12点', 0.24), ('12-18点', 0.30), ('18-24点', 0.40)],
         addr=[('金色江南', '4栋', '603', '吴珊', '住宅', 5, '是')],
         pay_type='银行卡直连', pay_hash='PAY-K702', card_tail='8356', pay_name='吴珊'),
    # ---------- C8：同人（同设备+手机号主备交叉+同支付账户+同住门牌） ----------
    dict(cluster='C8', account='A-8001', channel='京东', reg='2022-11-11 09:12',
         member='M-81101', level='金卡', points=3420, baby='8月龄', stage='婴幼4-12月',
         orders90=15, gmv=5980.50, gift='否',
         phone_main='135****9902', phone_backup='-', carrier='移动', region='杭州',
         realname='赵敏', id_mask='3301**********4482', birthday='1991-04-18', verified='已实名',
         device='D-3302', model='iPhone 16', os='iOS 18', login_days90=50, last_login='2025-11-24 22:41',
         ip='183.157.42.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.05), ('6-12点', 0.18), ('12-18点', 0.27), ('18-24点', 0.50)],
         addr=[('金色家园', '2栋', '601', '赵敏', '住宅', 20, '是')],
         pay_type='微信', pay_hash='WX-9B31', card_tail='4458', pay_name='赵敏'),
    dict(cluster='C8', account='A-8002', channel='小程序', reg='2023-05-06 16:33',
         member='M-81102', level='银卡', points=980, baby='8月龄', stage='婴幼4-12月',
         orders90=6, gmv=1520.30, gift='是',
         phone_main='150****3187', phone_backup='-', carrier='联通', region='杭州',
         realname='赵敏', id_mask='3301**********4482', birthday='1991-04-18', verified='已实名',
         device='D-3302', model='iPhone 16', os='iOS 18', login_days90=24, last_login='2025-11-24 19:12',
         ip='183.157.42.x', city='杭州', ip_type='家庭宽带',
         slots=[('0-6点', 0.07), ('6-12点', 0.15), ('12-18点', 0.28), ('18-24点', 0.50)],
         addr=[('金色家园', '2栋', '601', '赵敏', '住宅', 7, '是')],
         pay_type='微信', pay_hash='WX-9B31', card_tail='4458', pay_name='赵敏'),
    dict(cluster='C8', account='A-8003', channel='门店', reg='2024-08-22 11:26',
         member='M-81103', level='普通', points=210, baby='孕期', stage='孕期',
         orders90=2, gmv=430.00, gift='否',
         phone_main='136****5509', phone_backup='135****9902', carrier='电信', region='杭州',
         realname='赵敏', id_mask='3301**********4482', birthday='1991-04-18', verified='已实名',
         device='D-3303', model='门店POS建档', os='-', login_days90=4, last_login='2025-11-16 15:50',
         ip='183.157.96.x', city='杭州', ip_type='门店网络',
         slots=[('0-6点', 0.00), ('6-12点', 0.30), ('12-18点', 0.50), ('18-24点', 0.20)],
         addr=[('金色家园', '2栋', '601', '赵女士', '住宅', 2, '是')],
         pay_type='银行卡直连', pay_hash='PAY-L803', card_tail='4458', pay_name='赵敏'),
]

CLUSTERS = {
    'C1': dict(signal='同设备指纹+手机号主备交叉', source='设备指纹聚类+手机号交叉索引'),
    'C2': dict(signal='同设备指纹+72h内集中注册', source='风控注册行为聚类'),
    'C3': dict(signal='同住地址+同家庭宽带IP+共享设备', source='地址与IP聚类'),
    'C4': dict(signal='同城IP弱信号（误报候选）', source='IP同城粗筛'),
    'C5': dict(signal='主手机号完全一致', source='手机号精确聚类'),
    'C6': dict(signal='同设备指纹+同写字楼IP', source='设备指纹聚类'),
    'C7': dict(signal='同归属地手机号+同城IP（误报候选）', source='归属地粗筛'),
    'C8': dict(signal='同设备指纹+手机号主备交叉+同支付账户', source='设备+支付聚类'),
}

GIFT_VALUE = 99.0  # 双11新人礼券包面值
LEVEL_ORDER = {'金卡': 3, '银卡': 2, '普通': 1}


def pct(x, digits=1):
    return f'{x * 100:.{digits}f}%'


def roundn(x, n=2):
    return round(float(x), n)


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


def accounts_of(cid):
    return [a for a in ACCOUNTS if a['cluster'] == cid]


def reg_dt(a):
    return dt.datetime.strptime(a['reg'], '%Y-%m-%d %H:%M')


def slot_overlap(a, b):
    """登录时段重叠率=逐时段min占比求和（辅助证据，不进总分）。"""
    return sum(min(dict(a['slots'])[s], dict(b['slots'])[s]) for s, _ in a['slots'])


# ============================================================
# 五维证据评分（IDM-02 分档）
# ============================================================
def score_device(accs):
    devs = [a['device'] for a in accs]
    if len(devs) != len(set(devs)):
        shared = sorted({d for d in devs if devs.count(d) > 1})
        return 30, f"簇内共用设备指纹{'/'.join(shared)}"
    models = {(a['model'], a['os']) for a in accs}
    if len(models) != len(accs):
        return 8, '无共用设备但存在相同设备型号+系统版本'
    return 0, '设备指纹完全不同'


def score_phone(accs):
    mains = [a['phone_main'] for a in accs]
    if len(mains) != len(set(mains)):
        return 25, '存在两账号主手机号完全一致'
    all_phones = []
    for a in accs:
        all_phones += [a['phone_main']] + ([a['phone_backup']] if a['phone_backup'] != '-' else [])
    if len(all_phones) != len(set(all_phones)):
        return 15, '存在主手机号与备用手机号交叉一致'
    if len({(a['region'], a['carrier']) for a in accs}) == 1:
        return 5, f"全部手机号同归属地同运营商（{accs[0]['region']}{accs[0]['carrier']}）"
    return 0, '手机号无一致要素'


HONORIFICS = {'女士', '先生', '小姐', '老师'}


def recipient_score(n1, n2):
    if n1 == n2:
        return 1.0
    if n1[0] != n2[0]:
        return 0.0
    g1, g2 = n1[1:], n2[1:]
    if g1 in HONORIFICS or g2 in HONORIFICS:
        return 0.5
    if g1 and g2 and (g1 in g2 or g2 in g1):
        return 0.5
    return 0.0


def addr_sim(x, y):
    s = 0.0
    s += 0.30 if x[0] == y[0] else 0.0
    s += 0.25 if x[1] == y[1] else 0.0
    s += 0.25 if x[2] == y[2] else 0.0
    s += 0.20 * recipient_score(x[3], y[3])
    return s


def score_address(accs):
    best, note = 0.0, '无有效地址对'
    for a, b in combinations(accs, 2):
        for x in a['addr']:
            for y in b['addr']:
                s = addr_sim(x, y)
                if s > best:
                    best = s
                    note = (f"{a['account']}({x[0]}{x[1]}{x[2]}/{x[3]}) vs "
                            f"{b['account']}({y[0]}{y[1]}{y[2]}/{y[3]})")
    if best >= 0.9:
        return 20, best, f"相似度{best:.2f}（{note}）"
    if best >= 0.7:
        return 12, best, f"相似度{best:.2f}（{note}）"
    if best >= 0.5:
        return 6, best, f"相似度{best:.2f}（{note}）"
    return 0, best, f"最高相似度{best:.2f}（{note}）"


def score_payment(accs):
    hashes = [a['pay_hash'] for a in accs]
    if len(hashes) != len(set(hashes)):
        return 15, '存在同一支付账户哈希'
    tails = [a['card_tail'] for a in accs]
    if len(tails) != len(set(tails)):
        shared = sorted({t for t in tails if tails.count(t) > 1})
        return 10, f"绑定银行卡尾号一致（{','.join(shared)}）"
    names = [a['pay_name'] for a in accs]
    if len(names) != len(set(names)):
        return 5, '支付账户实名相同但账户不同'
    return 0, '支付要素无一致'


def score_ip(accs):
    segs = [a['ip'] for a in accs]
    if len(segs) != len(set(segs)):
        return 10, f"常用IP同/24网段（{accs[0]['ip']}）"
    if len({a['city'] for a in accs}) == 1:
        return 5, f"仅同城市（{accs[0]['city']}）不同网段"
    return 0, '城市不同'


EVIDENCE = {}
for cid in CLUSTERS:
    accs = accounts_of(cid)
    d_pts, d_note = score_device(accs)
    p_pts, p_note = score_phone(accs)
    a_pts, a_sim, a_note = score_address(accs)
    pay_pts, pay_note = score_payment(accs)
    ip_pts, ip_note = score_ip(accs)
    total = d_pts + p_pts + a_pts + pay_pts + ip_pts
    regs = sorted(reg_dt(a) for a in accs)
    reg_window_h = roundn((regs[-1] - regs[0]).total_seconds() / 3600, 1)
    id_masks = {a['id_mask'] for a in accs if a['id_mask'] != '-'}
    hard = []
    # IDM-04 硬性确认：簇内证件号脱敏一致
    if len(accs) > 1 and len(id_masks) == 1 and len(accs) == len([a for a in accs if a['id_mask'] != '-']):
        hard.append('IDM-04')
    # IDM-05/08 硬性排除：实名+证件+生日均不同（仅在分数档位可能确认/疑似时登记为决策相关命中）
    band = '确认同人' if total >= 75 else ('疑似同人' if total >= 50 else '独立账户')
    if (band != '独立账户'
            and len({a['realname'] for a in accs}) == len(accs)
            and len({a['id_mask'] for a in accs}) == len(accs)
            and len({a['birthday'] for a in accs}) == len(accs)):
        hard.append('IDM-05/08')
    # IDM-07 薅羊毛：共用设备+≥3账号72h内注册+全部领新人礼
    shared_dev = d_pts == 30
    if shared_dev and len(accs) >= 3 and reg_window_h <= 72 and all(a['gift'] == '是' for a in accs):
        hard.append('IDM-07')
    EVIDENCE[cid] = dict(
        device=(d_pts, d_note), phone=(p_pts, p_note), address=(a_pts, a_sim, a_note),
        payment=(pay_pts, pay_note), ip=(ip_pts, ip_note), total=total, band=band,
        hard=hard, reg_window_h=reg_window_h,
        overlap=roundn(max((slot_overlap(a, b) for a, b in combinations(accs, 2)), default=0), 2),
    )

# 最终置信度与决策
FINAL = {}
for cid, e in EVIDENCE.items():
    if 'IDM-07' in e['hard']:
        conf, decision = '确认同人（风控口径）', '合并+风控标记'
        route = 'IDM-07升级'
    elif 'IDM-05/08' in e['hard']:
        conf, decision = '疑似同人', '人工复核'
        route = ('IDM-05/08硬排除→家庭边界复核' if cid == 'C3'
                 else 'IDM-05/08硬排除→人工复核')
    elif e['band'] == '确认同人':
        conf, decision = '确认同人', '合并'
        route = '分数≥75' + ('+IDM-04' if 'IDM-04' in e['hard'] else '')
    elif 'IDM-04' in e['hard']:
        conf, decision = '确认同人', '合并'
        route = 'IDM-04升级'
    elif e['band'] == '疑似同人':
        conf, decision = '疑似同人', '人工复核'
        route = '分数50-74'
    else:
        conf, decision = '独立账户', '保留'
        route = '分数<50'
    FINAL[cid] = dict(confidence=conf, decision=decision, route=route)


def pick_master(accs):
    return sorted(accs, key=lambda a: (-LEVEL_ORDER[a['level']], reg_dt(a), -a['gmv']))[0]


MERGE = {}
for cid, f in FINAL.items():
    if f['decision'].startswith('合并'):
        accs = accounts_of(cid)
        master = pick_master(accs)
        subs = [a['account'] for a in accs if a['account'] != master['account']]
        stages = {a['stage'] for a in accs}
        active = max(accs, key=lambda a: a['login_days90'])
        MERGE[cid] = dict(master=master['account'], subs=subs,
                          points=sum(a['points'] for a in accs),
                          stage_conflict='是' if len(stages) > 1 else '否',
                          stage_final=active['stage'])

RETAIN_REASON = {
    'C4': '仅同城IP单一弱信号，设备/手机号/地址/支付四项全异，判独立账户',
    'C7': '仅同归属地手机号+同城IP，均为粗筛噪声级信号，判独立账户',
}
REVIEW_ACTION = {
    'C3': '家庭关系核验：外呼确认同住亲属关系→建立家庭关联标签FAMILY-C3→保留独立会员资产',
    'C6': '设备流转核验：核对D-7712登录时间线是否二手流转→收货人比对→必要时视频核身',
}

# ============================================================
# 附件生成
# ============================================================
def generate_attachments():
    # 附件01 疑似账号簇与注册档案
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    cl_rows = []
    for cid in sorted(CLUSTERS):
        accs = accounts_of(cid)
        e = EVIDENCE[cid]
        cl_rows.append([cid, len(accs), '/'.join(a['account'] for a in accs),
                        '/'.join(sorted({a['channel'] for a in accs})),
                        CLUSTERS[cid]['signal'], CLUSTERS[cid]['source'],
                        f"{accs[0]['reg'].split(' ')[0]}~{accs[-1]['reg'].split(' ')[0]}",
                        f"注册跨度{e['reg_window_h']}h" if len(accs) > 1 else '-'])
    write_table(wb, '疑似簇清单', '疑似同人账号簇清单（CRM初筛，待证据链核验）',
                ['簇ID', '账号数', '账号列表', '注册渠道', '聚类触发信号', '候选生成规则', '注册时间范围', '注册跨度'],
                cl_rows, [8, 8, 30, 26, 36, 30, 26, 14])
    acc_rows = []
    for a in ACCOUNTS:
        acc_rows.append([a['account'], a['cluster'], a['channel'], a['reg'], a['member'], a['level'],
                         a['points'], a['baby'], a['stage'], a['orders90'], a['gmv'], a['gift']])
    write_table(wb, '账号注册档案', '疑似账号注册与会员资产档案（数据截至2025-11-24）',
                ['账号ID', '簇ID', '注册渠道', '注册时间', '会员号', '会员等级', '积分余额',
                 '宝宝月龄标签', '生命周期阶段', '近90天订单数', '累计GMV元', '领取新人礼'],
                acc_rows, [12, 8, 10, 18, 12, 10, 10, 14, 14, 14, 12, 12])
    write_table(wb, '字段说明', '注册档案字段口径',
                ['字段', '口径'], [
                    ['注册时间', '账号建档时间（UTC+8），门店渠道为POS建档时间'],
                    ['会员等级', '普通/银卡/金卡，按IDM-06作主账号第一优先级'],
                    ['积分余额', '截至2025-11-24可用积分，合并时累加至主账号'],
                    ['宝宝月龄标签', '客户自填或画像推断的当前标签，用于生命周期阶段判定'],
                    ['生命周期阶段', '孕期/新生儿0-3月/婴幼4-12月/1-3岁/未分层'],
                    ['领取新人礼', '是否领取过双11新人礼券包（面值99元）'],
                    ['候选簇说明', '簇为初筛候选，不代表已确认同人，须经IDM证据链核验'],
                ], [20, 80])
    wb.save(os.path.join(ATT, '附件01_疑似账号簇与注册档案.xlsx'))

    # 附件02 设备与登录行为证据
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    dev_rows = [[a['account'], a['cluster'], a['device'], a['model'], a['os'],
                 a['login_days90'], a['last_login']] for a in ACCOUNTS]
    write_table(wb, '设备指纹明细', '账号主设备指纹明细（近90天）',
                ['账号ID', '簇ID', '设备指纹', '设备型号', '操作系统', '近90天登录天数', '最近登录时间'],
                dev_rows, [12, 8, 12, 18, 14, 16, 20])
    ip_rows = [[a['account'], a['cluster'], a['ip'], a['city'], a['ip_type'],
                '家用/常用' if a['ip_type'] in ('家庭宽带', '门店网络') else '移动/办公',
                a['last_login'].split(' ')[0]] for a in ACCOUNTS]
    write_table(wb, '常用IP与登录画像', '账号常用登录IP段画像',
                ['账号ID', '簇ID', '常用IP段（/24脱敏）', '城市', 'IP类型', '网络属性', '最近登录日期'],
                ip_rows, [12, 8, 20, 10, 14, 14, 16])
    slot_rows = []
    for a in ACCOUNTS:
        for slot, share in a['slots']:
            slot_rows.append([a['account'], a['cluster'], slot, share])
    write_table(wb, '登录时段分布', '近90天登录时段分布（各账号占比合计=1.00）',
                ['账号ID', '簇ID', '时段', '占比'], slot_rows, [12, 8, 12, 10])
    write_table(wb, '口径说明', '设备与登录证据口径',
                ['项目', '口径'], [
                    ['设备指纹', '终端指纹SDK生成，同设备重装/换账号仍命中同一指纹'],
                    ['IP段', '脱敏到/24网段（如113.108.24.x），同网段记10分，仅同城市记5分'],
                    ['登录时段重叠率', '逐时段min占比求和，仅作行为辅助证据，不进五维总分'],
                    ['近90天登录天数', '2025-08-26~2025-11-24内有登录的自然日数'],
                ], [22, 84])
    wb.save(os.path.join(ATT, '附件02_设备与登录行为证据.xlsx'))

    # 附件03 手机号与实名要素证据
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ph_rows = [[a['account'], a['cluster'], a['phone_main'], a['phone_backup'],
                a['carrier'], a['region'],
                '一致' if a['verified'] == '已实名' else '未核验'] for a in ACCOUNTS]
    write_table(wb, '手机号要素', '账号手机号要素（脱敏）',
                ['账号ID', '簇ID', '主手机号', '备用手机号', '运营商', '归属地', '手机实名核验状态'],
                ph_rows, [12, 8, 16, 16, 10, 10, 18])
    rn_rows = [[a['account'], a['cluster'], a['realname'], a['id_mask'], a['birthday'],
                a['verified'], '注册实名' if a['verified'] == '已实名' else '缺省'] for a in ACCOUNTS]
    write_table(wb, '实名要素', '账号实名要素（脱敏）',
                ['账号ID', '簇ID', '实名姓名', '证件号脱敏', '生日', '实名状态', '实名来源'],
                rn_rows, [12, 8, 12, 22, 14, 12, 14])
    write_table(wb, '脱敏与匹配口径', '手机号与实名要素脱敏/匹配口径',
                ['项目', '口径'], [
                    ['手机号脱敏', '前3位+****+后4位；主手机号一致记25分，主备交叉一致记15分，全部同归属地同运营商记5分'],
                    ['证件号脱敏', '前4位+**********+后4位；簇内完全一致命中IDM-04硬性确认'],
                    ['实名一致性', 'IDM-05要求实名姓名、证件号、生日三者一致才可确认同人；三者均不同则硬性排除'],
                    ['未实名账号', 'id_mask/生日记「-」，不参与证件一致判定'],
                ], [22, 90])
    wb.save(os.path.join(ATT, '附件03_手机号与实名要素证据.xlsx'))

    # 附件04 收货地址与支付账户证据
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ad_rows = []
    for a in ACCOUNTS:
        for i, ad in enumerate(a['addr'], 1):
            ad_rows.append([a['account'], a['cluster'], f"{a['account']}-ADDR{i}",
                            ad[3], '浙江省', '杭州市', a['addr'][0][0] and '—',
                            ad[0], ad[1], ad[2], ad[4], ad[5], ad[6]])
    write_table(wb, '收货地址明细', '收货地址结构化明细（脱敏至门牌粒度）',
                ['账号ID', '簇ID', '地址ID', '收件人', '省', '市', '区县', '小区', '楼栋', '门牌',
                 '地址类型', '近90天使用次数', '默认地址'],
                ad_rows, [12, 8, 18, 10, 8, 8, 8, 14, 10, 14, 10, 16, 10])
    pay_rows = [[a['account'], a['cluster'], a['pay_type'], a['pay_hash'], a['card_tail'],
                 a['pay_name'], '有效'] for a in ACCOUNTS]
    write_table(wb, '支付账户明细', '支付账户与绑定银行卡明细（脱敏）',
                ['账号ID', '簇ID', '支付账户类型', '支付账户哈希', '绑定银行卡尾号', '账户实名', '绑定状态'],
                pay_rows, [12, 8, 14, 16, 16, 12, 10])
    write_table(wb, '相似度输入口径', '地址相似度与支付证据输入口径',
                ['项目', '口径'], [
                    ['地址相似度', '同小区0.30+同楼栋0.25+同门牌0.25+收件人一致度×0.20；收件人完全一致=1.0、姓氏相同且名字为包含/称谓变体=0.5、不同=0；簇内取所有账号地址对的最大值'],
                    ['地址分档', '相似度≥0.9→20分；0.7~0.9→12分；0.5~0.7→6分；<0.5→0分'],
                    ['支付证据', '同一支付账户哈希→15分；同一绑定银行卡尾号→10分；支付账户实名相同但账户不同→5分'],
                    ['省市区字段', '本批账号均为浙江省杭州市，区县字段在原始数据中略去，小区/楼栋/门牌为相似度计算输入'],
                ], [22, 96])
    wb.save(os.path.join(ATT, '附件04_收货地址与支付账户证据.xlsx'))

    # 附件05 证据权重规则与决策口径
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['IDM-01', '证据维度与权重', '五维证据权重：设备指纹30、手机号25、收货地址20、支付账户15、登录IP10；总分=各维得分之和，满分100。', '权重不可调整'],
        ['IDM-02', '分档取值', '设备：簇内共用设备指纹=30/同型号同系统=8/不同=0；手机号：主号一致=25/主备交叉=15/同归属地同运营商=5/无=0；地址：相似度≥0.9=20、0.7~0.9=12、0.5~0.7=6、<0.5=0；支付：同支付账户=15/同卡尾=10/同实名=5/无=0；IP：同/24网段=10/仅同城=5/不同城=0。', '各维只取最高命中档'],
        ['IDM-03', '置信度分级', '总分≥75→确认同人；50~74→疑似同人；<50→独立账户。分级为分数档位初判，须再经IDM-04/05/07/08硬规则校正。', '硬规则优先于分数'],
        ['IDM-04', '硬性确认', '簇内账号证件号脱敏完全一致，且均已实名→无论分数直接判确认同人。', '实名要素为最强证据'],
        ['IDM-05', '硬性排除', '簇内账号实名姓名、证件号、生日三者均不一致→无论分数不得判确认同人，最高疑似，转人工复核。', '防止家庭/合租误判'],
        ['IDM-06', '决策矩阵与主账号', '确认同人→合并；疑似同人→人工复核；独立账户→保留。合并主账号=等级最高→注册最早→累计GMV最高。', '主账号承接全部会员资产'],
        ['IDM-07', '薅羊毛附加规则', '同一设备指纹+簇内≥3个账号在72h内注册+全部领取新人礼→升级确认同人（风控口径），合并至最早注册账号，标记「批量账号薅羊毛」，其余账号新人礼券包发起回收复核，设备指纹与卡尾加入风控观察名单。', '处置=合并+风控，不止合并'],
        ['IDM-08', '家庭账户边界', '共享设备/同住地址/同家庭宽带IP且实名、证件、生日全异→判家庭账户边界，不合并；建议家庭关联标签，共享收货偏好但保留独立会员资产。', '高频误判源'],
        ['IDM-09', '合并影响处理', '被合并账号积分累加至主账号；等级取主账号；宝宝月龄/生命周期阶段冲突时取近90天活跃账号标签，其余标签记滞后；被合并账号置「已合并-关联注销」，历史订单归集至主账号客户视图。', '不得删除历史订单'],
        ['IDM-10', '留痕与复核时效', '每簇留痕字段=簇ID/账号/五维得分/命中规则/最终置信度/决策/复核人/复核时限/结果回写；人工复核SLA=5个工作日；合并决策抽检10%质检。', '缺字段视为未留痕'],
    ]
    write_table(wb, 'IDM规则总表', '多账号同人证据链规则IDM-01~10',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules, [12, 22, 100, 30])
    write_table(wb, '证据分档取值表', '五维证据分档取值速查',
                ['维度', '满分', '档位', '得分', '说明'], [
                    ['设备指纹', 30, '簇内共用设备指纹', 30, '同设备重装/换账号仍命中'],
                    ['设备指纹', 30, '相同设备型号+系统版本', 8, '无共用但机型一致'],
                    ['手机号', 25, '主手机号完全一致', 25, '簇内存在两账号主号相同'],
                    ['手机号', 25, '主备手机号交叉一致', 15, '一方主号=另一方备用号'],
                    ['手机号', 25, '全部同归属地同运营商', 5, '弱信号'],
                    ['收货地址', 20, '相似度≥0.9', 20, '簇内地址对最大值'],
                    ['收货地址', 20, '0.7~0.9', 12, '同小区同楼栋级别'],
                    ['收货地址', 20, '0.5~0.7', 6, '同小区或同楼栋级别'],
                    ['支付账户', 15, '同一支付账户哈希', 15, '簇内存在同账户'],
                    ['支付账户', 15, '同一银行卡尾号', 10, '簇内存在同卡尾'],
                    ['支付账户', 15, '账户实名相同但账户不同', 5, '弱信号'],
                    ['登录IP', 10, '同/24网段', 10, '簇内存在同网段'],
                    ['登录IP', 10, '仅同城市', 5, '弱信号'],
                ], [14, 8, 30, 8, 40])
    write_table(wb, '决策矩阵', '置信度→决策矩阵',
                ['最终置信度', '决策', '处置要求'], [
                    ['确认同人', '合并', '按IDM-06选主账号，按IDM-09处理资产与标签冲突'],
                    ['确认同人（风控口径）', '合并+风控标记', '按IDM-07追加券回收复核与观察名单'],
                    ['疑似同人', '人工复核', '按IDM-10进复核队列，5个工作日'],
                    ['独立账户', '保留', '记录排除理由，防止误合并'],
                ], [22, 18, 70])
    write_table(wb, '留痕字段字典', '核验留痕字段字典',
                ['字段', '必填', '说明'], [
                    ['簇ID/账号ID', '是', '与附件01一致'],
                    ['五维得分', '是', '设备/手机号/地址/支付/IP逐项得分与依据'],
                    ['命中规则', '是', 'IDM规则编号；无硬规则命中写「仅分数判定」'],
                    ['最终置信度', '是', '确认同人/疑似同人/独立账户（风控口径单独标注）'],
                    ['决策', '是', '合并/人工复核/保留'],
                    ['主账号', '合并必填', '按IDM-06选取'],
                    ['复核动作', '复核必填', '外呼核验/证件补验/收货人比对等'],
                    ['复核时限', '复核必填', 'SLA=5个工作日'],
                    ['结果回写', '是', '复核结论回写簇状态'],
                ], [22, 12, 72])
    wb.save(os.path.join(ATT, '附件05_证据权重规则与决策口径.xlsx'))


# ============================================================
# 交付物：多账号同人身份核验台账（8 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    ov_rows = []
    for cid in sorted(CLUSTERS):
        accs = accounts_of(cid)
        e, f = EVIDENCE[cid], FINAL[cid]
        m = MERGE.get(cid)
        ov_rows.append([cid, len(accs), '/'.join(a['account'] for a in accs),
                        e['total'], e['band'], '/'.join(e['hard']) if e['hard'] else '仅分数判定',
                        f['confidence'], f['decision'],
                        f"主账号{m['master']}，注销{len(m['subs'])}个副账号" if m else
                        ('复核队列' if f['decision'] == '人工复核' else '保留独立')])
    write_table(wb, '核验总览', '多账号同人核验总览（8簇20账号）',
                ['簇ID', '账号数', '账号', '证据总分', '分数档位', '命中硬规则', '最终置信度', '决策', '主账号/处置'],
                ov_rows, [8, 8, 34, 10, 12, 16, 18, 16, 40])

    ev_rows = []
    for cid in sorted(CLUSTERS):
        e = EVIDENCE[cid]
        ev_rows.append([cid, f"设备指纹：{e['device'][0]}分", e['device'][1]])
        ev_rows.append([cid, f"手机号：{e['phone'][0]}分", e['phone'][1]])
        ev_rows.append([cid, f"收货地址：{e['address'][0]}分", e['address'][2]])
        ev_rows.append([cid, f"支付账户：{e['payment'][0]}分", e['payment'][1]])
        ev_rows.append([cid, f"登录IP：{e['ip'][0]}分", e['ip'][1]])
        ev_rows.append([cid, f"总分：{e['total']}分", f"分数档位={e['band']}；最终={FINAL[cid]['confidence']}（{FINAL[cid]['route']}）"])
    write_table(wb, '证据链打分', '证据链五维打分明细（可由附件02/03/04复算）',
                ['簇ID', '维度/得分', '取分依据'], ev_rows, [8, 22, 96])

    conf_rows = []
    for cid in sorted(CLUSTERS):
        e, f = EVIDENCE[cid], FINAL[cid]
        conf_rows.append([cid, e['total'], e['band'],
                          '/'.join(e['hard']) if e['hard'] else '无',
                          f['confidence'], f['route'], f['decision']])
    write_table(wb, '置信度分级与硬规则', '分数档位→硬规则校正→最终置信度',
                ['簇ID', '总分', '分数档位初判', '命中硬规则', '最终置信度', '判定路径', '决策'],
                conf_rows, [8, 10, 16, 18, 20, 30, 16])

    mg_rows = []
    for cid in sorted(MERGE):
        m = MERGE[cid]
        accs = accounts_of(cid)
        mg_rows.append([cid, '/'.join(a['account'] for a in accs), m['master'],
                        '/'.join(m['subs']), len(m['subs']),
                        next(a['level'] for a in accs if a['account'] == m['master']),
                        m['points'], m['stage_conflict'],
                        f"取活跃标签{m['stage_final']}" if m['stage_conflict'] == '是' else '无冲突',
                        FINAL[cid]['route']])
    write_table(wb, '合并决策明细', '合并簇主账号与资产归并明细',
                ['簇ID', '簇内账号', '主账号', '被合并注销账号', '注销数', '等级归属', '积分合并', '阶段冲突', '冲突处理', '判定路径'],
                mg_rows, [8, 40, 12, 34, 8, 10, 12, 10, 24, 30])

    c2 = accounts_of('C2')
    wool_rows = [
        ['注册时间窗', f"{min(reg_dt(a) for a in c2):%Y-%m-%d %H:%M} ~ {max(reg_dt(a) for a in c2):%Y-%m-%d %H:%M}", f"跨度{EVIDENCE['C2']['reg_window_h']}h，<72h阈值", '附件01注册档案'],
        ['设备指纹', 'D-9900（Redmi K70/Android 15）', '4账号共用同一设备指纹', '附件02设备明细'],
        ['手机号', '159****3301/137****5578/186****9920/152****1147', '均不同，但同归属地同运营商（杭州移动）→5分', '附件03手机号要素'],
        ['收货地址', '阳光花园同小区；3栋502/7栋丰巢柜A12/3栋丰巢柜A12/12栋菜鸟驿站', '最优地址对相似度0.75→12分，门牌分散规避同址检测', '附件04地址明细'],
        ['支付账户', '4个支付账户不同，但绑定银行卡尾号均为8831', '同卡尾→10分', '附件04支付明细'],
        ['登录IP', '同/24网段175.16.88.x', '10分', '附件02IP画像'],
        ['实名状态', '4账号均未实名', '证件要素缺失，按IDM-07风控口径确认', '附件03实名要素'],
        ['新人礼', f"4账号各领{int(GIFT_VALUE)}元新人礼券包", 'IDM-07触发要件', '附件01注册档案'],
        ['订单行为', '各账号仅1~2笔券后订单', '典型套利性首单', '附件01注册档案'],
        ['登录时段', f"簇内最高时段重叠率{EVIDENCE['C2']['overlap']:.2f}", '凌晨0-6点占比约30%，高度同轨', '附件02时段分布'],
        ['证据总分', f"{EVIDENCE['C2']['total']}分（疑似档位）", 'IDM-07升级为确认同人（风控口径）', 'IDM-07'],
        ['处置', '合并至A-2001（注册最早）+风控标记「批量账号薅羊毛」',
         '回收A-2002/A-2003/A-2004共3份新人礼券包；设备D-9900与卡尾8831入观察名单', 'IDM-06/07'],
    ]
    write_table(wb, '薅羊毛判例C2', '薅羊毛多账号判例：C2证据链与处置',
                ['判例项', '证据值', '判定', '来源'], wool_rows, [16, 56, 52, 20])

    c3 = accounts_of('C3')
    fam_rows = [
        ['共享设备', 'A-3002/A-3003共用家庭iPad D-5501（iPadOS 18）', '设备维度30分——家庭共用设备的典型假阳性', '附件02设备明细'],
        ['同住地址', '幸福里8栋1702三账号同门牌', '相似度0.80→12分——同住家庭成员同址', '附件04地址明细'],
        ['同宽带IP', '同/24网段60.12.33.x（家庭宽带）', '10分——家庭宽带天然同网段', '附件02IP画像'],
        ['实名要素', '李婷/张桂芳/李国强；证件脱敏、生日三者全异', '命中IDM-05硬性排除+IDM-08家庭边界', '附件03实名要素'],
        ['手机号', '139****6614/133****7529/189****3360', '均不同，仅同归属地同运营商→5分', '附件03手机号要素'],
        ['宝宝标签', '三账号同为2岁', '同一孩子由家庭成员分别照护，非同人证据', '附件01注册档案'],
        ['证据总分', f"{EVIDENCE['C3']['total']}分（疑似档位）", '分数接近合并阈值但被硬规则拦截', 'IDM-03/05'],
        ['误判代价', '若按设备+地址合并：3个独立会员的积分/等级/权益被错并', '家庭成员投诉与资产纠纷高风险', 'IDM-08'],
        ['处置', '不合并；建立家庭关联标签FAMILY-C3共享收货偏好，保留独立会员资产',
         '入人工复核队列，5个工作日内完成家庭关系核验', 'IDM-08/10'],
    ]
    write_table(wb, '家庭边界判例C3', '家庭账户误判边界判例：C3证据链与处置',
                ['判例项', '证据值', '判定', '来源'], fam_rows, [16, 56, 52, 20])

    rv_rows = [
        ['C3', 'A-3001/A-3002/A-3003', EVIDENCE['C3']['total'], '疑似同人',
         REVIEW_ACTION['C3'], '外呼核验+证件比对', '5个工作日', '数据治理组-复核员B'],
        ['C6', 'A-6001/A-6002', EVIDENCE['C6']['total'], '疑似同人',
         REVIEW_ACTION['C6'], '设备流转核验+收货人比对', '5个工作日', '数据治理组-复核员B'],
        ['C4', 'A-4001/A-4002', EVIDENCE['C4']['total'], '独立账户',
         RETAIN_REASON['C4'], '无需复核', '-', '数据治理组-复核员B'],
        ['C7', 'A-7001/A-7002', EVIDENCE['C7']['total'], '独立账户',
         RETAIN_REASON['C7'], '无需复核', '-', '数据治理组-复核员B'],
    ]
    write_table(wb, '复核队列与留痕', '人工复核队列与留痕（IDM-10）',
                ['簇ID', '账号', '总分', '置信度', '复核动作/保留理由', '复核方式', '复核时限', '复核人'],
                rv_rows, [8, 30, 8, 12, 66, 30, 12, 20])

    cal_rows = [
        ['证据总分', '设备30+手机号25+地址20+支付15+IP10', 'IDM-01/02，各维只取最高命中档'],
        ['地址相似度', '同小区0.30+同楼栋0.25+同门牌0.25+收件人一致度×0.20', '收件人：全同1.0/姓氏同+包含或称谓0.5/不同0；簇内取最大值'],
        ['置信度分级', '≥75确认/50-74疑似/<50独立', 'IDM-03分数档位初判'],
        ['硬规则', 'IDM-04证件一致硬确认；IDM-05实名三要素全异硬排除；IDM-07羊毛升级；IDM-08家庭边界', '硬规则优先于分数档位'],
        ['决策', '确认→合并；疑似→复核；独立→保留', 'IDM-06决策矩阵'],
        ['主账号', '等级最高→注册最早→GMV最高', 'IDM-06'],
        ['合并影响', '积分累加；等级取主账号；阶段冲突取近90天活跃标签；副账号关联注销不删单', 'IDM-09'],
        ['复核SLA', '人工复核5个工作日；抽检10%', 'IDM-10'],
    ]
    write_table(wb, '口径说明', '指标口径与数据血缘说明',
                ['口径项', '公式/定义', '依据'], cal_rows, [20, 72, 60])

    wb.save(os.path.join(DEL, '多账号同人身份核验台账.xlsx'))


def build_stats():
    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby国内多账号同人识别核验',
        audit_date=AUDIT_DATE,
        clusters=len(CLUSTERS),
        accounts=len(ACCOUNTS),
        evidence={
            cid: dict(
                device=EVIDENCE[cid]['device'][0], phone=EVIDENCE[cid]['phone'][0],
                address=EVIDENCE[cid]['address'][0], address_sim=roundn(EVIDENCE[cid]['address'][1], 2),
                payment=EVIDENCE[cid]['payment'][0], ip=EVIDENCE[cid]['ip'][0],
                total=EVIDENCE[cid]['total'], band=EVIDENCE[cid]['band'],
                hard=EVIDENCE[cid]['hard'], route=FINAL[cid]['route'],
                confidence=FINAL[cid]['confidence'], decision=FINAL[cid]['decision'],
                reg_window_h=EVIDENCE[cid]['reg_window_h'],
                slot_overlap=EVIDENCE[cid]['overlap'],
            ) for cid in sorted(CLUSTERS)
        },
        decision_summary=dict(
            merge=sorted(cid for cid, f in FINAL.items() if f['decision'].startswith('合并')),
            review=sorted(cid for cid, f in FINAL.items() if f['decision'] == '人工复核'),
            retain=sorted(cid for cid, f in FINAL.items() if f['decision'] == '保留'),
            merged_accounts_after=len(ACCOUNTS) - sum(len(m['subs']) for m in MERGE.values()),
            deactivated=sum(len(m['subs']) for m in MERGE.values()),
        ),
        merge={cid: MERGE[cid] for cid in sorted(MERGE)},
        wool=dict(cluster='C2', accounts=4, gift_value=GIFT_VALUE,
                  reclaim=3, device='D-9900', card_tail='8831'),
        family=dict(cluster='C3', accounts=3, device='D-5501', tag='FAMILY-C3'),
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
    for cid in sorted(CLUSTERS):
        e, f = EVIDENCE[cid], FINAL[cid]
        print(cid, 'total=', e['total'], 'band=', e['band'], 'hard=', e['hard'],
              '->', f['confidence'], f['decision'])
    print('summary', json.dumps(stats['decision_summary'], ensure_ascii=False))


if __name__ == '__main__':
    main()
