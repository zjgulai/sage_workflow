#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037538660470571 跟踪商家任务完成（P2 meta_hit=false）
# 场景：棉朵BloomBaby双12大促前高风险商家合规整改与履约兜底强制任务（16商×28项）倒计时跟踪与强风控处置。
# 时间锚点：当前跟踪截点 2025-12-06 18:00；双12大促准入锁定死线 2025-12-08 18:00（距锁仓48h）。
# 与T5（11月日常成长激励任务月末验收与正向权益解锁）差异化：本任务聚焦大促前强合规整改、
# 五阶段状态机、负小时逾期倒计时、L1/L2/L3分级升级、造假一票熔断、复检打回时限不足拦截及木桶短板整店锁定。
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

TID = '7709037538660470571'
T_NOW_STR = '2025-12-06 18:00'
T_D12_STR = '2025-12-08 18:00'
T_NOW = datetime.strptime(T_NOW_STR, '%Y-%m-%d %H:%M')
T_D12 = datetime.strptime(T_D12_STR, '%Y-%m-%d %H:%M')

# REC-01 各阶段当前最小闭环耗时（小时）
MIN_NEED_H = {
    '闭环通过': 0.0,
    '熔断终止': 0.0,
    '初审通过待复检': 8.0,
    '已提交待初审': 12.0,
    '复检打回重改': 16.0,
    '已下发': 18.0,
}

# REC-07 保证金冻结与违约金扣罚参数（与附件04/05严格一致）
L3_OVERDUE_PENALTY_RATE = 0.30
FRAUD_PENALTY_RATE = 1.00
L2_FREEZE_RATE = 0.50

# ============================================================
# 主输入数据：16家高风险母婴合作商家 + 28项强制整改任务 + 原始提交/核验流水
# 注意：附件01~04仅写入原始客观输入与流水记录，状态机现态、倒计时、缓冲、
# 分级升级与整店锁定结论均由本脚本按 REC-01~08 现场推导复算。
# ============================================================
MERCHANTS = [
    dict(mid='M01', code='MB-201', name='贝安母婴旗舰店', cat='纸尿裤', mode='品牌授权',
         risk_trigger='Q4抽检批次荧光剂边际波动', deposit=100000.0, gmv_exp=680000.0, slots=6,
         locked_units=8500, r48_rate=0.962, oversell_rate=0.002, comp_rate=0.008),
    dict(mid='M02', code='MB-202', name='萌宝优品专营店', cat='洗护', mode='严选联营',
         risk_trigger='微生物菌落边缘预警+历史超卖', deposit=80000.0, gmv_exp=520000.0, slots=4,
         locked_units=6200, r48_rate=0.948, oversell_rate=0.009, comp_rate=0.014),
    dict(mid='M03', code='MB-203', name='初晴母婴供应链', cat='喂养', mode='品牌授权',
         risk_trigger='奶瓶耐温抽检样品复验要求', deposit=60000.0, gmv_exp=390000.0, slots=3,
         locked_units=4800, r48_rate=0.971, oversell_rate=0.001, comp_rate=0.006),
    dict(mid='M04', code='MB-204', name='乐童育儿专卖店', cat='玩具', mode='入驻合作',
         risk_trigger='积木小零件3C标识抽检补核', deposit=50000.0, gmv_exp=310000.0, slots=3,
         locked_units=3600, r48_rate=0.955, oversell_rate=0.004, comp_rate=0.011),
    dict(mid='M05', code='MB-205', name='暖芽婴童馆', cat='辅食', mode='入驻合作',
         risk_trigger='辅食临期客诉+冷链断链+重金属复检', deposit=80000.0, gmv_exp=460000.0, slots=5,
         locked_units=5400, r48_rate=0.912, oversell_rate=0.012, comp_rate=0.029),
    dict(mid='M06', code='MB-206', name='星愿孕婴专营店', cat='出行装备', mode='严选联营',
         risk_trigger='大件物流48h揽收不达标+警示说明缺失', deposit=120000.0, gmv_exp=590000.0, slots=4,
         locked_units=2900, r48_rate=0.845, oversell_rate=0.015, comp_rate=0.032),
    dict(mid='M07', code='MB-207', name='安米母婴优选', cat='奶粉', mode='品牌授权',
         risk_trigger='跨境批次检验检疫单据缺项+温控监测', deposit=150000.0, gmv_exp=840000.0, slots=6,
         locked_units=9100, r48_rate=0.934, oversell_rate=0.005, comp_rate=0.018),
    dict(mid='M08', code='MB-208', name='云朵贝贝联营店', cat='纸尿裤', mode='严选联营',
         risk_trigger='双11拉拉裤吸水量客诉+大促爆款缺口', deposit=100000.0, gmv_exp=620000.0, slots=5,
         locked_units=10000, r48_rate=0.928, oversell_rate=0.018, comp_rate=0.025),
    dict(mid='M09', code='MB-209', name='知恩婴童旗舰店', cat='洗护', mode='品牌授权',
         risk_trigger='护臀膏警示语合规整改', deposit=60000.0, gmv_exp=280000.0, slots=2,
         locked_units=3100, r48_rate=0.941, oversell_rate=0.006, comp_rate=0.019),
    dict(mid='M10', code='MB-210', name='可乐熊母婴馆', cat='辅食', mode='入驻合作',
         risk_trigger='果泥配料表一致+运力包+热封气密性复检', deposit=80000.0, gmv_exp=430000.0, slots=4,
         locked_units=5100, r48_rate=0.919, oversell_rate=0.011, comp_rate=0.022),
    dict(mid='M11', code='MB-211', name='柔润宝贝专营店', cat='纸尿裤', mode='入驻合作',
         risk_trigger='湿巾PH值复检+预售防刷单风控配置', deposit=70000.0, gmv_exp=360000.0, slots=3,
         locked_units=4700, r48_rate=0.930, oversell_rate=0.013, comp_rate=0.017),
    dict(mid='M12', code='MB-212', name='糖豆童品授权店', cat='玩具', mode='品牌授权',
         risk_trigger='毛绒缝线拉力抽检+先涨后降价格核验', deposit=50000.0, gmv_exp=290000.0, slots=3,
         locked_units=3400, r48_rate=0.924, oversell_rate=0.007, comp_rate=0.021),
    dict(mid='M13', code='MB-213', name='小鹿之家母婴店', cat='喂养', mode='入驻合作',
         risk_trigger='硅胶吸管杯塑化剂邻苯迁移复检', deposit=60000.0, gmv_exp=240000.0, slots=2,
         locked_units=2700, r48_rate=0.938, oversell_rate=0.004, comp_rate=0.015),
    dict(mid='M14', code='MB-214', name='晴天娃娃孕婴店', cat='出行装备', mode='严选联营',
         risk_trigger='推车刹车锁止安全核验+大件专仓排班兜底', deposit=90000.0, gmv_exp=480000.0, slots=4,
         locked_units=2200, r48_rate=0.908, oversell_rate=0.008, comp_rate=0.016),
    dict(mid='M15', code='MB-215', name='优蓓营养联营店', cat='辅食', mode='严选联营',
         risk_trigger='DHA凝胶糖果临期拦截阈值误设', deposit=70000.0, gmv_exp=350000.0, slots=3,
         locked_units=4000, r48_rate=0.946, oversell_rate=0.005, comp_rate=0.012),
    dict(mid='M16', code='MB-216', name='倍爱出行专营店', cat='家居', mode='品牌授权',
         risk_trigger='护脊床垫甲醛抽检与入仓标签整改', deposit=80000.0, gmv_exp=410000.0, slots=3,
         locked_units=1900, r48_rate=0.958, oversell_rate=0.003, comp_rate=0.009),
]
MERCH_MAP = {m['mid']: m for m in MERCHANTS}

# 28 项强制整改任务主清单 + 原始提交流水 + 原始初审/复检/防伪流水
TASKS = [
    # ---------- M01 (2 tasks -> all closed) ----------
    dict(tid='T01', mid='M01', task_type='质量安全抽检', name='纸尿裤荧光增白剂第三方CMA复测',
         core='是', issued='2025-12-03 10:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-001', 1, '2025-12-04 10:00', 'CMA第三方质检报告', 'CMA-2025-88101', '华测检测CTI', '自报已完成'),
         ],
         checks=[
             ('CHK-001', 1, '初审', '2025-12-04 13:30', '通过', '报告编号/批号与在库批次一致'),
             ('CHK-002', 1, '防伪核验', '2025-12-04 14:00', '通过', 'CMA官网接口验真一致'),
             ('CHK-003', 1, '实物复检', '2025-12-05 11:00', '通过', '留样紫外复照未检出可迁移性荧光物质'),
         ],
         unsub_note=''),
    dict(tid='T02', mid='M01', task_type='仓容与履约兜底', name='华东前置仓双12峰值仓容锁仓回执',
         core='是', issued='2025-12-03 10:00', deadline='2025-12-08 18:00',
         subs=[
             ('SUB-002', 1, '2025-12-05 09:30', '前置仓锁仓回执', 'WH-HD-20251205-01', '棉朵杭州一号协作仓', '自报已完成'),
         ],
         checks=[
             ('CHK-004', 1, '初审', '2025-12-05 13:00', '通过', '仓容面积与日均峰值2400单匹配'),
             ('CHK-005', 1, '系统复检', '2025-12-06 10:20', '通过', 'WMS锁仓接口已锁定8500件预留货位'),
         ],
         unsub_note=''),

    # ---------- M02 (2 tasks -> all closed, T04 has r1 reject -> r2 pass) ----------
    dict(tid='T03', mid='M02', task_type='质量安全抽检', name='二类婴儿洗护微生物菌落复检',
         core='是', issued='2025-12-03 10:00', deadline='2025-12-06 18:00',
         subs=[
             ('SUB-003', 1, '2025-12-04 14:00', 'CMA微生物检测报告', 'CMA-2025-88109', 'SGS通标标准', '自报已完成'),
         ],
         checks=[
             ('CHK-006', 1, '初审', '2025-12-04 17:30', '通过', '菌落总数<10CFU/g符合婴童洗护标准'),
             ('CHK-007', 1, '防伪核验', '2025-12-04 18:00', '通过', 'SGS电子签章核验真伪无误'),
             ('CHK-008', 1, '实物复检', '2025-12-05 16:00', '通过', '大货留样抽测微生物合格'),
         ],
         unsub_note=''),
    dict(tid='T04', mid='M02', task_type='大促价格与超卖治理', name='历史超卖SKU库存锁量与防超卖阈值配置',
         core='是', issued='2025-12-03 10:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-004', 1, '2025-12-03 15:00', 'SKU库存锁定截屏', 'ERP-LK-20251203-04', '商家ERP导表', '自报已完成'),
             ('SUB-005', 2, '2025-12-04 16:00', '库存硬锁API回执', 'ERP-LK-20251204-14', '平台库存风控网关', '自报重改完成'),
         ],
         checks=[
             ('CHK-009', 1, '初审', '2025-12-03 18:00', '通过', '截屏显示安全库存预留20%'),
             ('CHK-010', 1, '系统复检', '2025-12-04 09:00', '打回', '系统压测发现超卖自动熔断阈值未开启，打回重配API硬锁'),
             ('CHK-011', 2, '初审', '2025-12-05 09:30', '通过', '已绑定库存风控网关实时扣减'),
             ('CHK-012', 2, '系统复检', '2025-12-06 11:40', '通过', '6200件库存硬锁与超卖自动下架阈值验证通过'),
         ],
         unsub_note=''),

    # ---------- M03 (1 task -> closed) ----------
    dict(tid='T05', mid='M03', task_type='质量安全抽检', name='PPSU奶瓶耐温防胀气阀安全抽检报告',
         core='是', issued='2025-12-03 11:00', deadline='2025-12-07 12:00',
         subs=[
             ('SUB-006', 1, '2025-12-04 11:20', '国标GB4806耐温测试报告', 'CNAS-2025-77312', '谱尼测试PONY', '自报已完成'),
         ],
         checks=[
             ('CHK-013', 1, '初审', '2025-12-04 15:00', '通过', '180度沸水循环耐温与双酚A未检出'),
             ('CHK-014', 1, '防伪核验', '2025-12-04 15:30', '通过', 'CNAS报告官网验证有效'),
             ('CHK-015', 1, '实物复检', '2025-12-05 14:10', '通过', '防胀气硅胶阀回弹力复检达标'),
         ],
         unsub_note=''),

    # ---------- M04 (1 task -> closed) ----------
    dict(tid='T06', mid='M04', task_type='质量安全抽检', name='早教积木小零件防吞咽3C复验',
         core='是', issued='2025-12-03 11:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-007', 1, '2025-12-04 16:40', '3C玩具安全测试证书', 'CCC-2025-55208', '中检集团CCIC', '自报已完成'),
         ],
         checks=[
             ('CHK-016', 1, '初审', '2025-12-05 09:00', '通过', '适用年龄标签与3C认证编码一致'),
             ('CHK-017', 1, '防伪核验', '2025-12-05 09:20', '通过', '认监委3C证书状态有效'),
             ('CHK-018', 1, '实物复检', '2025-12-06 13:20', '通过', '小零件测试筒实测全部不可吞咽'),
         ],
         unsub_note=''),

    # ---------- M05 (3 tasks -> T07/T08 closed, T09 CMA tamper fraud!) ----------
    dict(tid='T07', mid='M05', task_type='效期溯源合规', name='婴幼儿果泥临期批次下架与效期溯源整改',
         core='是', issued='2025-12-03 12:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-008', 1, '2025-12-04 09:00', '临期批次下架清点表', 'BAT-20251204-07', '华东仓效期台账', '自报已完成'),
         ],
         checks=[
             ('CHK-019', 1, '初审', '2025-12-04 12:30', '通过', '剩余保质期<1/2批次已全部锁库'),
             ('CHK-020', 1, '系统复检', '2025-12-05 15:00', '通过', '在售批次效期条码扫描全部合规'),
         ],
         unsub_note=''),
    dict(tid='T08', mid='M05', task_type='仓容与履约兜底', name='辅食专用冷链干线运力兜底协议',
         core='是', issued='2025-12-03 12:00', deadline='2025-12-08 18:00',
         subs=[
             ('SUB-009', 1, '2025-12-05 10:00', '冷链干线保底协议', 'LOG-CL-20251205-08', '顺丰冷运', '自报已完成'),
         ],
         checks=[
             ('CHK-021', 1, '初审', '2025-12-05 14:00', '通过', '双12期间日均3000票冷链运力盖章确认'),
             ('CHK-022', 1, '系统复检', '2025-12-06 09:50', '通过', '干线电子面单通道联调成功'),
         ],
         unsub_note=''),
    dict(tid='T09', mid='M05', task_type='质量安全抽检', name='高铁米粉重金属铅砷第三方CMA抽检报告',
         core='是', issued='2025-12-03 12:00', deadline='2025-12-07 12:00',
         subs=[
             ('SUB-010', 1, '2025-12-05 16:20', 'CMA重金属检测报告', 'CMA-2025-99401-F', '第三方检测中心(待验)', '自报已完成'),
         ],
         checks=[
             ('CHK-023', 1, '初审', '2025-12-05 19:30', '通过', '页面扫描件各项指标显示合格（待防伪复核）'),
             ('CHK-024', 1, '防伪核验', '2025-12-06 14:30', '篡改伪造', '扫码验真原件为2024-06旧批次，商家PS篡改报告日期与生产批号'),
         ],
         unsub_note=''),

    # ---------- M06 (2 tasks -> T10 waybill fraud!, T11 submitted pending initial review buffer=+12h) ----------
    dict(tid='T10', mid='M06', task_type='仓容与履约兜底', name='安全提篮大件物流保底揽收运力底单核验',
         core='是', issued='2025-12-03 12:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-011', 1, '2025-12-05 11:40', '大件物流揽收底单与运力明细', 'WB-20251205-FAKE', '快运合作方(待验)', '自报已完成'),
         ],
         checks=[
             ('CHK-025', 1, '防伪核验', '2025-12-06 15:10', '篡改伪造', '物流API直连核验显示180张揽收底单系虚构单号且伪造过磅重量'),
         ],
         unsub_note=''),
    dict(tid='T11', mid='M06', task_type='效期溯源合规', name='安全座椅警示标识与核心安全说明书更新',
         core='是', issued='2025-12-03 12:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-012', 1, '2025-12-06 16:10', '说明书与商详合规截屏', 'DOC-CS-20251206-11', '商家内容后台', '自报已完成'),
         ],
         checks=[],
         unsub_note=''),

    # ---------- M07 (2 tasks -> T12 closed, T13 unsubmitted overdue -8h L3) ----------
    dict(tid='T12', mid='M07', task_type='仓容与履约兜底', name='一段奶粉恒温仓存储监控接入',
         core='是', issued='2025-12-03 14:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-013', 1, '2025-12-04 15:10', 'WMS温湿度IoT接入回执', 'IOT-20251204-12', '华南保税恒温仓', '自报已完成'),
         ],
         checks=[
             ('CHK-026', 1, '初审', '2025-12-04 18:30', '通过', '15~25度恒温监控点位齐全'),
             ('CHK-027', 1, '系统复检', '2025-12-05 17:20', '通过', '平台监控大屏实时回传连续24h达标'),
         ],
         unsub_note=''),
    dict(tid='T13', mid='M07', task_type='效期溯源合规', name='进口批次通关检验检疫证明补录',
         core='是', issued='2025-12-03 14:00', deadline='2025-12-06 10:00',
         subs=[],
         checks=[],
         unsub_note='商家反馈清关单据在口岸报关行流转中，截至12-06 18:00仍未上传任何凭证'),

    # ---------- M08 (2 tasks -> T14 rejected & overdue 0h L3, T15 passed init waiting reinspect +40h) ----------
    dict(tid='T14', mid='M08', task_type='质量安全抽检', name='拉拉裤透气膜与吸水倍率抽检整改',
         core='是', issued='2025-12-03 14:00', deadline='2025-12-06 18:00',
         subs=[
             ('SUB-014', 1, '2025-12-04 10:00', '内部实验室吸收倍率报告', 'LAB-20251204-14', '合作工厂质检室', '自报已完成'),
         ],
         checks=[
             ('CHK-028', 1, '初审', '2025-12-04 14:00', '通过', '自检数据表单齐全送平台实物复检'),
             ('CHK-029', 1, '实物复检', '2025-12-05 16:30', '打回', '平台品控拆包实测回渗量18.4g超出国标上限15g，打回重改批次'),
         ],
         unsub_note='复检打回后商家未在12-06 18:00截止前重提交合格批次'),
    dict(tid='T15', mid='M08', task_type='大促价格与超卖治理', name='大促爆款兜底库存加车10000件核验',
         core='是', issued='2025-12-04 09:00', deadline='2025-12-08 18:00',
         subs=[
             ('SUB-015', 1, '2025-12-06 11:00', '爆款加车锁库申请单', 'INV-20251206-15', '杭州中心仓', '自报已完成'),
         ],
         checks=[
             ('CHK-030', 1, '初审', '2025-12-06 14:30', '通过', '库存清单核对满10000件，待平台系统复检锁量'),
         ],
         unsub_note=''),

    # ---------- M09 (1 task -> submitted after -6h overdue L3) ----------
    dict(tid='T16', mid='M09', task_type='效期溯源合规', name='婴儿护臀膏包装警示语标签换标整改',
         core='是', issued='2025-12-03 15:00', deadline='2025-12-06 12:00',
         subs=[
             ('SUB-016', 1, '2025-12-06 17:15', '换标实拍图与批次清点单', 'LBL-20251206-16', '商家自有包装车间', '自报延迟提交'),
         ],
         checks=[],
         unsub_note='逾期5小时15分后才压哨上传，截至18:00已逾期6小时尚未进入初审'),

    # ---------- M10 (3 tasks -> T17/T18 closed, T19 rejected & insufficient time L2!) ----------
    dict(tid='T17', mid='M10', task_type='效期溯源合规', name='果泥配料表页面一致性整改',
         core='是', issued='2025-12-03 15:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-017', 1, '2025-12-04 13:20', '商详页配料表与实物标签对照', 'PG-20251204-17', '平台内容质检系统', '自报已完成'),
         ],
         checks=[
             ('CHK-031', 1, '初审', '2025-12-04 16:40', '通过', '配料表排序及致敏原标红完整'),
             ('CHK-032', 1, '系统复检', '2025-12-05 15:50', '通过', '主图及详情页OCR与罐身实物一致'),
         ],
         unsub_note=''),
    dict(tid='T18', mid='M10', task_type='仓容与履约兜底', name='48h揽收运力应急包签署',
         core='是', issued='2025-12-03 15:00', deadline='2025-12-08 18:00',
         subs=[
             ('SUB-018', 1, '2025-12-05 10:40', '备用快递应急揽收协议', 'EXP-20251205-18', '中通/圆通双备选', '自报已完成'),
         ],
         checks=[
             ('CHK-033', 1, '初审', '2025-12-05 14:10', '通过', '双网点应急揽收承诺日产能5000单'),
             ('CHK-034', 1, '系统复检', '2025-12-06 11:00', '通过', '电子面单备用路由测试打通'),
         ],
         unsub_note=''),
    dict(tid='T19', mid='M10', task_type='质量安全抽检', name='辅食热封包装气密性实物抽检整改',
         core='是', issued='2025-12-04 09:00', deadline='2025-12-07 06:00',
         subs=[
             ('SUB-019', 1, '2025-12-05 09:00', '热封包装气密性抽检单', 'PKG-20251205-19', '宁波产线抽检室', '自报已完成'),
         ],
         checks=[
             ('CHK-035', 1, '初审', '2025-12-05 12:30', '通过', '自测压差记录完整，转平台品控实物复检'),
             ('CHK-036', 1, '实物复检', '2025-12-06 14:00', '打回', '负压水浴复检出现2袋热封微渗漏，打回整批返工重封'),
         ],
         unsub_note=''),

    # ---------- M11 (2 tasks -> T20 passed init normal, T21 unsubmitted insufficient time L2!) ----------
    dict(tid='T20', mid='M11', task_type='大促价格与超卖治理', name='双12预售限购防刷单风控配置',
         core='是', issued='2025-12-04 10:00', deadline='2025-12-08 18:00',
         subs=[
             ('SUB-020', 1, '2025-12-06 09:50', '单ID限购与黑产拦截规则截屏', 'SEC-20251206-20', '商家营销中心', '自报已完成'),
         ],
         checks=[
             ('CHK-037', 1, '初审', '2025-12-06 13:10', '通过', '单账号限购3件及高危设备拦截已配置，待系统复检'),
         ],
         unsub_note=''),
    dict(tid='T21', mid='M11', task_type='质量安全抽检', name='医护级湿巾PH值批次复检报告上传',
         core='是', issued='2025-12-04 10:00', deadline='2025-12-07 06:00',
         subs=[],
         checks=[],
         unsub_note='商家反馈第三方机构周末加急排队，截至12-06 18:00仍未上传报告'),

    # ---------- M12 (2 tasks -> T22 deadline-exact pending init L2, T23 slight overdue -2h awaiting reinspect L2) ----------
    dict(tid='T22', mid='M12', task_type='质量安全抽检', name='毛绒安抚玩具缝线拉力检测补交',
         core='是', issued='2025-12-04 10:00', deadline='2025-12-06 18:00',
         subs=[
             ('SUB-021', 1, '2025-12-06 17:40', '缝线拉力70N测试报告', 'TOY-20251206-22', '威凯检测CVC', '自报压线提交'),
         ],
         checks=[],
         unsub_note=''),
    dict(tid='T23', mid='M12', task_type='大促价格与超卖治理', name='大促价保先涨后降价格校验清单',
         core='是', issued='2025-12-04 10:00', deadline='2025-12-06 16:00',
         subs=[
             ('SUB-022', 1, '2025-12-05 14:20', '30天最低成交价核对表', 'PRC-20251205-23', '价格合规后台', '自报已完成'),
         ],
         checks=[
             ('CHK-038', 1, '初审', '2025-12-06 10:30', '通过', '近30天基准价核验无虚标，已排入平台价格系统自动复检'),
         ],
         unsub_note=''),

    # ---------- M13 (1 task -> rejected insufficient time L2) ----------
    dict(tid='T24', mid='M13', task_type='质量安全抽检', name='硅胶吸管杯塑化剂邻苯迁移检测整改',
         core='是', issued='2025-12-04 11:00', deadline='2025-12-07 06:00',
         subs=[
             ('SUB-023', 1, '2025-12-05 10:15', '邻苯二甲酸酯迁移检测报告', 'CMA-2025-66318', '广电计量GRGT', '自报已完成'),
         ],
         checks=[
             ('CHK-039', 1, '初审', '2025-12-05 13:45', '通过', '检测数值合格，转批号真实性系统复检'),
             ('CHK-040', 1, '系统复检', '2025-12-06 13:30', '打回', '送检样品批号未盖生产厂骑缝章且与入仓批次差1位，打回重检盖章'),
         ],
         unsub_note=''),

    # ---------- M14 (2 tasks -> T25 closed, T26 unsubmitted buffer=0h L1 boundary!) ----------
    dict(tid='T25', mid='M14', task_type='质量安全抽检', name='婴儿推车刹车锁定装置安全核验',
         core='是', issued='2025-12-04 11:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-024', 1, '2025-12-04 16:00', '斜坡驻车刹车测试视频与报告', 'STR-20251204-25', '宁波质检院', '自报已完成'),
         ],
         checks=[
             ('CHK-041', 1, '初审', '2025-12-05 09:20', '通过', '12度斜坡双轮锁止测试通过'),
             ('CHK-042', 1, '实物复检', '2025-12-06 10:50', '通过', '抽检样品刹车片耐久500次无松动'),
         ],
         unsub_note=''),
    dict(tid='T26', mid='M14', task_type='仓容与履约兜底', name='大件专仓48h出库兜底班次排班提交',
         core='是', issued='2025-12-04 11:00', deadline='2025-12-07 12:00',
         subs=[],
         checks=[],
         unsub_note='商家反馈大件专仓夜班装卸外包合同盖章审批中，预计今晚22:00前上传'),

    # ---------- M15 (1 task -> rejected buffer=+8h L1) ----------
    dict(tid='T27', mid='M15', task_type='效期溯源合规', name='DHA凝胶糖果临期预警拦截阈值设置',
         core='是', issued='2025-12-04 12:00', deadline='2025-12-07 18:00',
         subs=[
             ('SUB-025', 1, '2025-12-05 13:00', 'ERP效期自动拦截配置截屏', 'EXP-20251205-27', '商家WMS系统', '自报已完成'),
         ],
         checks=[
             ('CHK-043', 1, '初审', '2025-12-05 16:20', '通过', '配置表单显示已激活效期拦截规则'),
             ('CHK-044', 1, '系统复检', '2025-12-06 15:40', '打回', '系统实测阈值误设为剩余3天而非标准90天（小数位误配），打回重改'),
         ],
         unsub_note=''),

    # ---------- M16 (1 task -> passed init waiting reinspect buffer=+40h normal!) ----------
    dict(tid='T28', mid='M16', task_type='质量安全抽检', name='婴儿护脊床垫甲醛抽检与入仓标签整改',
         core='是', issued='2025-12-04 14:00', deadline='2025-12-08 18:00',
         subs=[
             ('SUB-026', 1, '2025-12-06 10:20', '甲醛释放量CMA报告及新标拍照', 'CMA-2025-71028', '国检集团CTC', '自报已完成'),
         ],
         checks=[
             ('CHK-045', 1, '初审', '2025-12-06 14:00', '通过', '甲醛检测值0.015mg/m3远低于国标，已排期12-07上午系统与入仓复检'),
         ],
         unsub_note=''),
]


# ============================================================
# 状态机与强风控引擎（严格执行 REC-01 ~ REC-08）
# ============================================================
def derive_task_state(t):
    """REC-01：仅根据附件02(subs)与附件03(checks)客观日志推导当前所处五阶段状态机。"""
    # 1. REC-04 防伪核验一票熔断优先
    for chk in t['checks']:
        if chk[2] == '防伪核验' and chk[4] == '篡改伪造':
            return '熔断终止', True, chk[5]

    if not t['subs']:
        return '已下发', False, ''

    max_round = max(s[1] for s in t['subs'])
    round_checks = [c for c in t['checks'] if c[1] == max_round]
    init_chk = [c for c in round_checks if c[2] == '初审']
    re_chk = [c for c in round_checks if c[2] in ('实物复检', '系统复检')]

    if not init_chk:
        return '已提交待初审', False, ''
    latest_init = init_chk[-1]
    if latest_init[4] != '通过':
        return '复检打回重改', False, latest_init[5]
    if not re_chk:
        return '初审通过待复检', False, ''
    latest_re = re_chk[-1]
    if latest_re[4] == '打回':
        return '复检打回重改', False, latest_re[5]
    if latest_re[4] == '通过':
        return '闭环通过', False, ''
    return '初审通过待复检', False, ''


def evaluate_task(t):
    state, is_fraud, fraud_or_reject_note = derive_task_state(t)
    dl = datetime.strptime(t['deadline'], '%Y-%m-%d %H:%M')
    rem_h = round((dl - T_NOW).total_seconds() / 3600.0, 1)
    rem_d = round(rem_h / 24.0, 2)
    d12_rem_h = round((T_D12 - T_NOW).total_seconds() / 3600.0, 1)
    min_need = MIN_NEED_H[state]
    buffer_h = round(rem_h - min_need, 1) if state not in ('闭环通过', '熔断终止') else 0.0

    # REC-03 / REC-04 / REC-05 分级判定
    rules_hit = ['REC-01', 'REC-02']
    if state == '闭环通过':
        tier = '已闭环（正常）'
        tier_rank = 0
        action = '任务达标闭环；若同店全部必改项闭环则解锁准入'
        sla = '—'
    elif is_fraud:
        tier = 'L3（造假熔断）'
        tier_rank = 4
        rules_hit += ['REC-04', 'REC-07']
        action = '凭证篡改伪造一票熔断：任务终止、整店永久淘汰出双12并全额罚没履约保证金'
        sla = '立即执行（0h）'
    elif rem_h <= -6.0 or (rem_h <= 0.0 and state in ('已下发', '复检打回重改')):
        tier = 'L3（逾期熔断）'
        tier_rank = 3
        rules_hit += ['REC-03', 'REC-07']
        if state == '复检打回重改':
            rules_hit.append('REC-05')
        action = '触发L3大促熔断：整店禁入双12、清退预热坑位、冻结100%保证金并计提30%违约金'
        sla = '立即锁定（≤1h）'
    elif buffer_h < 0.0 or rem_h < 0.0:
        tier = 'L2（限流移出预热池）'
        tier_rank = 2
        rules_hit += ['REC-03', 'REC-07']
        if state == '复检打回重改':
            rules_hit.append('REC-05')
            reason = '复检打回重改且剩余时间不足16h最小重改重审耗时'
        elif rem_h < 0.0:
            reason = '任务轻微逾期（<6h）且尚待复检'
        elif state == '已提交待初审':
            reason = '截点压线待初审，剩余时间不足12h最小初审+复检耗时'
        else:
            reason = '尚未提交凭证，剩余时间不足18h最小闭环耗时'
        action = f'{reason}→触发L2限流降权+临时移出双12预热池+冻结50%保证金'
        sla = '2h内限流移池'
    elif buffer_h <= 12.0:
        tier = 'L1（紧急督办）'
        tier_rank = 1
        rules_hit += ['REC-03', 'REC-07']
        action = f'有效缓冲仅{buffer_h:.1f}h（∈[0,12]h）→保留预热资格，每2小时L1强提醒督办'
        sla = '2h高频督办'
    else:
        tier = '正常推进'
        tier_rank = 0
        rules_hit += ['REC-03']
        action = f'有效缓冲{buffer_h:.1f}h（>12h），按正常排期推进复检'
        sla = '常规跟踪（12h）'

    return dict(
        tid=t['tid'], mid=t['mid'], task_type=t['task_type'], name=t['name'],
        core=t['core'], issued=t['issued'], deadline=t['deadline'],
        state=state, is_fraud=is_fraud, fraud_or_reject_note=fraud_or_reject_note,
        rem_h=rem_h, rem_d=rem_d, d12_rem_h=d12_rem_h,
        min_need_h=min_need, buffer_h=buffer_h,
        tier=tier, tier_rank=tier_rank,
        rules_hit=rules_hit, action=action, sla=sla,
        sub_rounds=len(t['subs']),
    )


TASK_RES = {t['tid']: evaluate_task(t) for t in TASKS}


def evaluate_merchant(m):
    """REC-06 木桶短板整店锁定 + REC-07 保证金/坑位处置汇总。"""
    mtasks = [TASK_RES[t['tid']] for t in TASKS if t['mid'] == m['mid']]
    n_tot = len(mtasks)
    n_closed = sum(1 for r in mtasks if r['state'] == '闭环通过')
    n_unclosed = n_tot - n_closed
    worst_rank = max(r['tier_rank'] for r in mtasks)
    shortboard_tasks = [r['tid'] for r in mtasks if r['tier_rank'] == worst_rank and r['state'] != '闭环通过']
    if not shortboard_tasks and n_unclosed > 0:
        shortboard_tasks = [r['tid'] for r in mtasks if r['state'] != '闭环通过']

    dep = m['deposit']
    slots = m['slots']

    if n_unclosed == 0:
        store_status = '解锁恢复双12准入'
        store_tier = '解锁准入'
        frozen_amt = 0.0
        penalty_amt = 0.0
        retained_slots = slots
        removed_slots = 0
        rule_ref = 'REC-06（全部闭环通过）'
        disp = '全部强制整改项已闭环，准予恢复双12锁仓准入与预热坑位'
    elif worst_rank == 4:
        store_status = '永久淘汰熔断（禁入）'
        store_tier = 'L3-造假永久淘汰'
        frozen_amt = dep
        penalty_amt = round(dep * FRAUD_PENALTY_RATE, 2)
        retained_slots = 0
        removed_slots = slots
        rule_ref = 'REC-04+REC-06+REC-07'
        disp = '凭证造假一票永久淘汰出双12，清退全部坑位并全额罚没100%保证金'
    elif worst_rank == 3:
        store_status = 'L3熔断锁定（禁入）'
        store_tier = 'L3-逾期熔断锁定'
        frozen_amt = dep
        penalty_amt = round(dep * L3_OVERDUE_PENALTY_RATE, 2)
        retained_slots = 0
        removed_slots = slots
        rule_ref = 'REC-03+REC-06+REC-07'
        disp = '触发L3逾期熔断，整店禁入双12、清退全部坑位、冻结100%保证金并扣除30%违约金'
    elif worst_rank == 2:
        store_status = 'L2锁定暂缓（移出预热池）'
        store_tier = 'L2-限流移池锁定'
        frozen_amt = round(dep * L2_FREEZE_RATE, 2)
        penalty_amt = 0.0
        retained_slots = 0
        removed_slots = slots
        rule_ref = 'REC-03/05+REC-06+REC-07'
        disp = '触发L2限流降权，临时移出双12预热池并冻结50%保证金，限期加急重审'
    elif worst_rank == 1:
        store_status = 'L1锁定待验（保留预热·未解锁）'
        store_tier = 'L1-紧急督办锁定'
        frozen_amt = 0.0
        penalty_amt = 0.0
        retained_slots = slots
        removed_slots = 0
        rule_ref = 'REC-03+REC-06+REC-07'
        disp = '保留双12预热坑位但整店准入仍为锁定待验，触发L1每2h强督办'
    else:
        store_status = '正常锁定待验（待闭环解锁）'
        store_tier = '正常跟进锁定'
        frozen_amt = 0.0
        penalty_amt = 0.0
        retained_slots = slots
        removed_slots = 0
        rule_ref = 'REC-03+REC-06'
        disp = '剩余复检正常推进，但未闭环前整店双12最终准入仍保持锁定待验'

    is_shortboard_contrast = (n_closed > 0 and n_unclosed > 0)
    return dict(
        mid=m['mid'], code=m['code'], name=m['name'], cat=m['cat'], mode=m['mode'],
        n_tasks=n_tot, n_closed=n_closed, n_unclosed=n_unclosed,
        worst_rank=worst_rank, shortboard_tasks=shortboard_tasks,
        is_shortboard_contrast=is_shortboard_contrast,
        store_status=store_status, store_tier=store_tier,
        deposit=dep, frozen_amt=frozen_amt, penalty_amt=penalty_amt,
        gmv_exp=m['gmv_exp'], slots=slots,
        retained_slots=retained_slots, removed_slots=removed_slots,
        rule_ref=rule_ref, disp=disp,
    )


MERCH_RES = {m['mid']: evaluate_merchant(m) for m in MERCHANTS}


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
# 5 份输入附件生成
# ============================================================
def generate_attachments():
    # ---------- 附件01 高风险商家池与双12强制整改任务清单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = [
        [m['mid'], m['code'], m['name'], m['cat'], m['mode'], m['risk_trigger'],
         m['deposit'], m['gmv_exp'], m['slots'], m['locked_units']]
        for m in MERCHANTS
    ]
    write_table(wb, '高风险商家档案', f'棉朵BloomBaby双12高风险母婴商家池（截点 {T_NOW_STR}，共16家）',
                ['商家ID', '商家编码', '商家名称', '主营品类', '合作模式', '入池风险触发原因',
                 '现存履约保证金(CNY)', '双12预估备货GMV敞口(CNY)', '当前预热坑位数', '已锁备货件数'],
                m_rows, [10, 10, 18, 10, 10, 34, 20, 24, 14, 14])

    t_rows = [
        [t['tid'], t['mid'], MERCH_MAP[t['mid']]['name'], t['task_type'], t['name'],
         t['core'], t['issued'], t['deadline'], '2025-12-08 18:00']
        for t in TASKS
    ]
    write_table(wb, '强制整改任务清单', f'双12大促前强制整改与履约兜底任务清单（共28项，基准截点 {T_NOW_STR}）',
                ['任务ID', '商家ID', '商家名称', '任务分类', '整改任务名称',
                 '是否核心必改项', '下发时间', '任务截止时间', '双12大促最终锁仓死线'],
                t_rows, [10, 10, 18, 18, 34, 14, 18, 18, 22])

    b_rows = [
        ['质量安全抽检', 'CMA/CNAS/3C安全类第三方检测与平台品控实物复检', '需前置留样与实验室排期，通常前置截止于12-06~12-07', '12h(初审4h+复检8h)'],
        ['效期溯源合规', '批次效期拦截、清关检疫单据、配料表及包装警示语换标', '直接影响婴幼儿入口安全与合法上架，属一票必改项', '12h(初审4h+复检8h)'],
        ['仓容与履约兜底', '前置仓锁仓、冷链干线、48h大件揽收协议与夜班排班', '保障双12峰值72h内履约兜底能力', '12h(初审4h+复检8h)'],
        ['大促价格与超卖治理', '爆款加车锁库、防刷单阈值与30天价格先涨后降校验', '防范大促超卖客诉与价格合规处罚', '12h(初审4h+复检8h)'],
    ]
    write_table(wb, '任务分类与时效基线', '四大强制整改任务分类说明',
                ['任务分类', '覆盖范围', '大促准入关联要求', '标准审检耗时参考'],
                b_rows, [20, 44, 42, 22])
    wb.save(os.path.join(ATT, '附件01_高风险商家池与双12强制整改任务清单.xlsx'))

    # ---------- 附件02 商家整改提交与凭证提报流水 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sub_rows = []
    unsub_rows = []
    for t in TASKS:
        if not t['subs']:
            unsub_rows.append([t['tid'], t['mid'], MERCH_MAP[t['mid']]['name'],
                               t['name'], t['deadline'], '未提交任何凭证', t['unsub_note']])
        else:
            for s in t['subs']:
                sub_rows.append([s[0], t['tid'], t['mid'], MERCH_MAP[t['mid']]['name'],
                                 s[1], s[2], s[3], s[4], s[5], s[6]])
            if t['unsub_note']:
                unsub_rows.append([t['tid'], t['mid'], MERCH_MAP[t['mid']]['name'],
                                   t['name'], t['deadline'], '打回后未重提/逾期压哨提交', t['unsub_note']])
    write_table(wb, '商家提交凭证流水', f'截至 {T_NOW_STR} 商家整改提交凭证原始流水',
                ['提交流水号', '任务ID', '商家ID', '商家名称', '提交轮次', '提交时间',
                 '凭证类型', '凭证编号', '出证机构/关联系统', '商家自报状态'],
                sub_rows, [12, 10, 10, 18, 10, 18, 22, 20, 20, 14])
    write_table(wb, '未提交与超时说明', '未提交或打回未重提/延迟说明台账',
                ['任务ID', '商家ID', '商家名称', '整改任务名称', '任务截止时间', '提报状态摘要', '商家反馈说明'],
                unsub_rows, [10, 10, 18, 30, 18, 24, 52])
    wb.save(os.path.join(ATT, '附件02_商家整改提交与凭证提报流水.xlsx'))

    # ---------- 附件03 平台初审与实物系统复检核验记录 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    chk_rows = []
    fraud_rows = []
    for t in TASKS:
        for c in t['checks']:
            chk_rows.append([c[0], t['tid'], t['mid'], MERCH_MAP[t['mid']]['name'],
                             c[1], c[2], c[3], c[4], c[5]])
            if c[2] == '防伪核验':
                fraud_rows.append([c[0], t['tid'], t['mid'], MERCH_MAP[t['mid']]['name'],
                                   t['subs'][-1][4], c[3], c[4], c[5]])
    write_table(wb, '初审与复检流水', f'平台合规初审、实物/系统复检与防伪核验原始流水（截至 {T_NOW_STR}）',
                ['核验流水号', '任务ID', '商家ID', '商家名称', '对应轮次', '核验环节',
                 '核验完成时间', '核验结论', '核验细项说明'],
                chk_rows, [12, 10, 10, 18, 10, 12, 18, 12, 54])
    write_table(wb, '凭证防伪核验台账', '高风险质检报告与物流底单接口验真记录',
                ['核验流水号', '任务ID', '商家ID', '商家名称', '被核验凭证编号',
                 '验真时间', '防伪核验结论', '接口返回明细'],
                fraud_rows, [12, 10, 10, 18, 20, 18, 14, 54])
    wb.save(os.path.join(ATT, '附件03_平台初审与实物系统复检核验记录.xlsx'))

    # ---------- 附件04 双12大促履约与保证金风控台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    slot_rows = [
        [m['mid'], m['name'], m['slots'], m['locked_units'], m['gmv_exp'],
         f"{m['r48_rate']*100:.1f}%", f"{m['oversell_rate']*100:.1f}%",
         f"{m['comp_rate']*100:.1f}%", m['deposit'], '在池待验']
        for m in MERCHANTS
    ]
    write_table(wb, '大促锁仓与预热池配置', f'16家高风险商家双12预热池坑位与履约监控快照（{T_NOW_STR}）',
                ['商家ID', '商家名称', '双12预热坑位数', '已锁备货件数', '预估备货GMV敞口(CNY)',
                 '近7天48h揽收率', '近7天超卖率', '近7天品控客诉率', '现存履约保证金(CNY)', '锁仓前预热状态'],
                slot_rows, [10, 18, 14, 14, 22, 16, 14, 16, 20, 14])
    fin_rows = [
        ['L3-造假永久淘汰', 'REC-04+REC-07', '100%冻结', '100%全额罚没', '全部清退（永久淘汰出双12）', '以商家现存履约保证金全额计罚'],
        ['L3-逾期熔断锁定', 'REC-03+REC-07', '100%冻结', '30%违约金扣罚', '全部锁定清退（禁入双12）', '扣除30%违约金，剩余70%冻结至大促结束清算'],
        ['L2-限流移池锁定', 'REC-03/05+REC-07', '50%冻结', '0%（暂不扣罚）', '全部临时移出预热池+全店限流', '限期加急重审通过后方可申请恢复'],
        ['L1-紧急督办锁定', 'REC-03+REC-07', '0%冻结', '0%', '保留预热坑位（未闭环前暂不解锁最终锁仓）', '每2h自动强提醒督办'],
        ['正常跟进锁定', 'REC-03+REC-06', '0%冻结', '0%', '保留预热坑位（待复检闭环后解锁）', '正常排期复检'],
        ['解锁恢复准入', 'REC-06', '0%冻结', '0%', '全部保留并恢复双12正式准入', '全部强制整改项闭环通过后自动解锁'],
    ]
    write_table(wb, '保证金与坑位处置基准', '不同风控等级对应的保证金冻结、违约金扣罚与预热坑位处置基准',
                ['整店风控分级', '规则依据', '保证金冻结比例', '违约金扣罚比例', '双12预热坑位处置', '备注口径'],
                fin_rows, [18, 18, 16, 16, 32, 44])
    wb.save(os.path.join(ATT, '附件04_双12大促履约与保证金风控台账.xlsx'))

    # ---------- 附件05 整改状态机与强风控处置规则口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['REC-01', '五阶段状态机与最小耗时',
         '任务状态严格依附件02提报与附件03核验流水唯一确定：已下发(无提报，剩余最小耗时18h) → 已提交待初审(有提报无初审，12h) → 初审通过待复检(初审通过无复检，8h) → 复检打回重改(最新轮次复检或初审打回，16h) → 闭环通过(复检通过，0h) / 熔断终止(防伪核验篡改伪造，0h)。',
         '存在多轮提报时按最新提交轮次判定'],
        ['REC-02', '倒计时与有效缓冲计算',
         '以2025-12-06 18:00为当前截点T_now，双12最终锁仓死线2025-12-08 18:00（距锁仓48.0h）。任务剩余小时 rem_h = (任务截止时间 - T_now) / 3600s（已逾期记负值），剩余天数 = rem_h/24；有效缓冲 buffer_h = rem_h - 当前阶段最小闭环耗时。',
         '闭环通过与熔断终止任务buffer_h记0'],
        ['REC-03', 'L1/L2/L3分级升级规则',
         '除已闭环与造假外：①L3(大促熔断)：rem_h ≤ -6h，或(rem_h ≤ 0h 且 状态∈{已下发,复检打回重改})；②L2(限流移出预热池)：未达L3但 buffer_h < 0h 或 rem_h < 0h；③L1(紧急督办)：未达L2/L3且 0h ≤ buffer_h ≤ 12h；④正常推进：rem_h ≥ 0h 且 buffer_h > 12h。',
         '境界值：buffer_h=0h/12h均属L1；rem_h=-6h属L3'],
        ['REC-04', '凭证造假一票熔断',
         '附件03防伪核验结论为「篡改伪造」时（如PS篡改CMA检测报告批号日期、虚构运单号伪造揽收重量底单），无视剩余时间与同店其他子项进度，直接置任务为「熔断终止」(L3-造假)，整店永久淘汰出双12并罚没100%保证金。',
         '最高优先级红线，一票直判淘汰'],
        ['REC-05', '复检打回且时限不足拦截',
         '任务处于「复检打回重改」时需重新完成商家重改+初审+再复检（最小耗时16h）。若尚未逾期但剩余小时 rem_h < 16h（即buffer_h < 0h），立即强制拦截升级为L2限流移出预热池；若已逾期（rem_h ≤ 0h）直接升L3逾期熔断。',
         '禁止继续按正常流程等待自然到期'],
        ['REC-06', '木桶短板整店锁定规则',
         '同一商家名下有1~3项强制整改任务时，整店最终准入状态由名下所有任务最差风控等级（短板）决定：含任意1项造假→永久淘汰熔断；含任意1项L3→L3熔断锁定（禁入）；含任意1项L2→L2锁定暂缓（移出预热池）；含任意1项L1或正常推进（未全部闭环）→锁定待验（未解锁）；仅当全部强制任务均「闭环通过」方准予「解锁恢复双12准入」。',
         '即使其他子项100%闭环，只要1项未过整店仍锁'],
        ['REC-07', '分级处置动作与资金/坑位口径',
         'L3-造假：清退全部预热坑位、冻结100%保证金并全额罚没100%违约金；L3-逾期熔断：清退全部坑位、冻结100%保证金并扣除30%违约金；L2：临时移出全部预热坑位+限流+冻结50%保证金；L1/正常未闭环：保留预热坑位但整店不解锁（L1每2h强督办）；解锁准入：冻结0、罚没0、恢复全部坑位。',
         '金额按元保留2位小数复算'],
        ['REC-08', '台账字段与审计血缘字典',
         '交付台账须包含6个工作表：整店准入与风控总览/28项任务状态机与倒计时明细/分级预警与强风控处置清单/木桶短板与三大判例专题/大促坑位与保证金影响汇总/口径与数据血缘说明；每项结论须可回溯至附件01~04原始流水编号。',
         '禁止跳过中间计算列直出结论'],
    ]
    write_table(wb, '风控规则总表', '双12高风险商家整改状态机与强风控规则 REC-01~08',
                ['规则编号', '规则名称', '规则正文（唯一权威口径）', '边界与执行说明'],
                rules, [12, 24, 96, 36])

    sm_rows = [
        ['已下发', '附件02无提交记录', 18.0, '商家整改6h+初审4h+复检8h', '仅当rem_h<18h即进入buffer<0负缓冲'],
        ['已提交待初审', '附件02有提交，附件03最新轮无初审', 12.0, '初审4h+复检8h', '压线提交若rem_h<12h则转L2'],
        ['初审通过待复检', '最新轮初审通过，无实物/系统复检', 8.0, '实物/系统复检8h', '轻微逾期(-6<rem_h<0)判L2而非L3'],
        ['复检打回重改', '最新轮复检打回（或初审打回）且未重提', 16.0, '重改4h+重初审4h+再复检8h', '命中REC-05：rem_h<16h强制L2，rem_h≤0h直接L3'],
        ['闭环通过', '最新轮初审通过且实物/系统复检通过', 0.0, '已完结0h', '全部子项均闭环方解锁整店'],
        ['熔断终止', '附件03防伪核验结论为篡改伪造', 0.0, '强制终止0h', '命中REC-04：一票永久淘汰出双12'],
    ]
    write_table(wb, '状态机耗时对照', '五阶段状态机判定与最小闭环耗时对照表（REC-01）',
                ['状态名称', '日志判定条件', '最小闭环耗时(h)', '耗时构成说明', '关键风控边界'],
                sm_rows, [18, 36, 16, 28, 44])

    tier_rows = [
        ['L3（造假熔断）', '防伪核验=篡改伪造', '立即执行（0h）', '冻结100%保证金+扣罚100%', '永久淘汰出双12，清退全部预热坑位'],
        ['L3（逾期熔断）', 'rem_h ≤ -6h 或 (rem_h ≤ 0h 且 状态∈{已下发,复检打回重改})', '立即锁定（≤1h）', '冻结100%保证金+扣罚30%', '大促熔断禁入双12，清退全部预热坑位'],
        ['L2（限流移出预热池）', '非L3，且 (buffer_h < 0h 或 rem_h < 0h)', '2h内限流移池', '冻结50%保证金+扣罚0', '临时移出双12预热池+全店限流降权'],
        ['L1（紧急督办）', '非L2/L3，且 0h ≤ buffer_h ≤ 12h', '2h高频督办', '冻结0+扣罚0', '保留预热资格但整店锁定待验，每2h催办'],
        ['正常推进', 'rem_h ≥ 0h 且 buffer_h > 12h', '常规跟踪（12h）', '冻结0+扣罚0', '保留预热资格但未闭环前暂不解锁最终锁仓'],
        ['已闭环（正常）', '状态=闭环通过', '—', '冻结0+扣罚0', '单任务通过；整店全通过后解锁准入'],
    ]
    write_table(wb, '分级升级决策表', 'L1/L2/L3与正常/闭环分级判定阈值速查（REC-03/05/07）',
                ['任务风控等级', '数学判定条件', 'SLA要求', '保证金处置', '预热池与准入处置'],
                tier_rows, [22, 48, 16, 26, 42])
    wb.save(os.path.join(ATT, '附件05_整改状态机与强风控处置规则口径.xlsx'))


# ============================================================
# 交付物：双12高风险商家整改倒计时与风控处置台账（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: 整店准入与风控总览（16行）
    s1_rows = []
    for m in MERCHANTS:
        mr = MERCH_RES[m['mid']]
        s1_rows.append([
            m['mid'], m['code'], m['name'], m['cat'], m['mode'],
            mr['n_tasks'], mr['n_closed'], mr['n_unclosed'],
            ','.join(mr['shortboard_tasks']) if mr['shortboard_tasks'] else '无（全部闭环）',
            mr['store_tier'], mr['store_status'],
            m['deposit'], mr['frozen_amt'], mr['penalty_amt'],
            m['slots'], mr['retained_slots'], mr['removed_slots'],
            m['gmv_exp'], mr['rule_ref'], mr['disp']
        ])
    write_table(wb, '整店准入与风控总览', f'16家高风险商家整店准入锁定与风控处置总览（截点 {T_NOW_STR}）',
                ['商家ID', '商家编码', '商家名称', '主营品类', '合作模式',
                 '强制任务数', '已闭环数', '未闭环/熔断数', '木桶短板任务ID',
                 '整店风控分级', '整店双12准入结论',
                 '现存保证金(CNY)', '冻结保证金(CNY)', '扣罚违约金(CNY)',
                 '原预热坑位数', '保留坑位数', '移出/清退坑位数',
                 '备货GMV敞口(CNY)', '命中规则', '处置说明'],
                s1_rows, [8, 10, 18, 10, 10, 10, 10, 12, 16, 18, 24, 16, 16, 16, 12, 12, 14, 18, 22, 46])

    # Sheet 2: 28项任务状态机与倒计时明细
    s2_rows = []
    for t in TASKS:
        r = TASK_RES[t['tid']]
        mr = MERCH_RES[t['mid']]
        s2_rows.append([
            r['tid'], r['mid'], MERCH_MAP[r['mid']]['name'], r['task_type'], r['name'],
            r['core'], r['sub_rounds'], r['state'],
            r['issued'], r['deadline'], r['rem_h'], r['rem_d'], r['d12_rem_h'],
            r['min_need_h'], r['buffer_h'],
            r['tier'], '+'.join(r['rules_hit']), r['sla'], mr['store_status'], r['action']
        ])
    write_table(wb, '28项任务状态机与倒计时明细', f'28项强制整改任务五阶段状态机与倒计时复算明细（截点 {T_NOW_STR}）',
                ['任务ID', '商家ID', '商家名称', '任务分类', '整改任务名称',
                 '核心必改', '提交轮次', '当前状态机状态',
                 '下发时间', '任务截止时间', '距截止剩余小时(h)', '距截止剩余天数(d)', '距双12锁仓(h)',
                 '阶段最小闭环耗时(h)', '有效时间缓冲(h)',
                 '单任务风控等级', '命中规则链', '处置SLA', '所属整店结论', '处置动作说明'],
                s2_rows, [8, 8, 18, 16, 32, 10, 10, 16, 18, 18, 16, 16, 14, 18, 16, 20, 26, 14, 22, 48])

    # Sheet 3: 分级预警与强风控处置清单（16项未闭环任务按紧迫度排序）
    unclosed = [TASK_RES[t['tid']] for t in TASKS if TASK_RES[t['tid']]['state'] != '闭环通过']
    unclosed.sort(key=lambda r: (-r['tier_rank'], r['buffer_h'], r['tid']))
    s3_rows = []
    for idx, r in enumerate(unclosed, 1):
        mr = MERCH_RES[r['mid']]
        owner = ('平台风控治理组+法务' if r['tier_rank'] == 4 else
                 ('平台风控治理组+类目负责人' if r['tier_rank'] == 3 else
                  ('商家运营督导+品控复检组' if r['tier_rank'] == 2 else '专属商家运营专员')))
        s3_rows.append([
            idx, r['tid'], r['mid'], MERCH_MAP[r['mid']]['name'], r['name'],
            r['state'], r['rem_h'], r['min_need_h'], r['buffer_h'],
            r['tier'], r['sla'], owner, mr['store_status'],
            mr['frozen_amt'], mr['penalty_amt'], mr['removed_slots'], r['action']
        ])
    write_table(wb, '分级预警与强风控处置清单', '16项未闭环/熔断任务强风控分级处置队列（按L3造假→L3逾期→L2→L1→正常排序）',
                ['处置顺位', '任务ID', '商家ID', '商家名称', '整改任务名称',
                 '当前状态', '剩余小时(h)', '最小耗时(h)', '缓冲小时(h)',
                 '风控等级', '处置SLA', '责任团队', '整店准入状态',
                 '整店冻结保证金(CNY)', '整店扣罚违约金(CNY)', '清退/移出坑位', '具体拦截与催办要求'],
                s3_rows, [10, 8, 8, 18, 30, 16, 12, 12, 12, 20, 14, 22, 22, 18, 18, 14, 48])

    # Sheet 4: 木桶短板与三大判例专题
    case_rows = [
        ['判例1：凭证造假一票熔断（M05/M06）', 'M05(T09) / M06(T10)', 'REC-04+REC-06',
         'M05暖芽婴童馆名下T07/T08均已闭环通过（2/3完成），但T09高铁米粉CMA报告经防伪接口验真系PS篡改日期批号；M06星愿孕婴专营店T10伪造180张物流揽收底单（哪怕T11处于L1待初审）。依REC-04直接一票永久淘汰出双12，清退5+4=9个坑位，全额罚没保证金80,000+120,000=200,000元。'],
        ['判例2：复检打回且时限不足强拦截（M10/M13/M08）', 'M10(T19) / M13(T24) / M08(T14)', 'REC-05+REC-03',
         'M10可乐熊母婴馆T17/T18均已闭环通过，但T19辅食气密性初审通过后实物复检打回，距12-07 06:00仅剩12.0h < 重改重审最小耗时16.0h（buffer=-4.0h），依据REC-05虽未逾期仍强制升L2限流移出预热池并冻结50%保证金(40,000元)；M13(T24)同理buffer=-4.0h升L2；M08(T14)复检打回且rem_h=0.0h已无缓冲，直接升L3熔断。'],
        ['判例3：木桶短板整店锁定反差（M05/M07/M10/M14）', 'M05 / M07 / M10 / M14', 'REC-06',
         '以上4家商家均已完成50%~67%子项闭环（共计6项已闭环子项），但各自因1项短板任务（M05 T09造假、M07 T13未提交逾期-8h、M10 T19打回时限不足、M14 T26未提交buffer=0h），整店分别被锁定为「永久淘汰」「L3熔断锁定」「L2锁定暂缓」「L1锁定待验」，无一例准予解锁。'],
        ['判例4：双边界值精确判定（T26/T11/T22/T23/T16）', 'T26 / T11 / T22 / T23 / T16', 'REC-02+REC-03',
         'T26(M14)已下发rem_h=+18h、最小耗时18h→buffer=0.0h，精准落入L1下界[0,12]h；T11(M06)待初审rem_h=+24h、最小耗时12h→buffer=+12.0h，精准落入L1上界（但整店仍被T10连坐淘汰）；T22(M12)在17:40压哨提交待初审，rem_h=0h→buffer=-12h落入L2；T23(M12)初审已过仅逾期-2h(> -6h)→判L2而非L3；T16(M09)逾期6h(rem_h=-6h)才压哨提交→严格命中rem_h≤-6h升L3逾期熔断。'],
        ['判例5：子项正常推进但整店受短板连坐（M06/M08/M11）', 'T11(M06) / T15(M08) / T20(M11)', 'REC-06',
         'T15(buffer=+40h)与T20(buffer=+40h)在单任务维度均属「正常推进」，但M08因T14触发L3熔断导致T15一并停摆锁店；M11因T21未提交buffer=-6h触发L2导致整店被移出预热池。仅M16(T28)全店无短板处于正常锁定待验（待复检后解锁）。'],
    ]
    write_table(wb, '木桶短板与三大判例专题', '三大强风控判例与边界值审计专题说明',
                ['判例主题', '涉及商家/任务', '核心规则依据', '完整审计判定逻辑与数值复算'],
                case_rows, [32, 26, 18, 92])

    # Sheet 5: 大促坑位与保证金影响汇总
    tier_order = [
        '解锁准入',
        '正常跟进锁定',
        'L1-紧急督办锁定',
        'L2-限流移池锁定',
        'L3-逾期熔断锁定',
        'L3-造假永久淘汰',
    ]
    s5_rows = []
    tot_m = len(MERCHANTS)
    tot_t = len(TASKS)
    tot_dep = sum(m['deposit'] for m in MERCHANTS)
    tot_frz = sum(MERCH_RES[m['mid']]['frozen_amt'] for m in MERCHANTS)
    tot_pen = sum(MERCH_RES[m['mid']]['penalty_amt'] for m in MERCHANTS)
    tot_gmv = sum(m['gmv_exp'] for m in MERCHANTS)
    tot_slots = sum(m['slots'] for m in MERCHANTS)
    tot_ret = sum(MERCH_RES[m['mid']]['retained_slots'] for m in MERCHANTS)
    tot_rem = sum(MERCH_RES[m['mid']]['removed_slots'] for m in MERCHANTS)

    for tr in tier_order:
        grp = [MERCH_RES[m['mid']] for m in MERCHANTS if MERCH_RES[m['mid']]['store_tier'] == tr]
        s5_rows.append([
            tr, len(grp), f'{len(grp)/tot_m*100:.1f}%',
            sum(g['n_tasks'] for g in grp), sum(g['n_closed'] for g in grp),
            sum(g['n_unclosed'] for g in grp),
            sum(g['deposit'] for g in grp), sum(g['frozen_amt'] for g in grp),
            sum(g['penalty_amt'] for g in grp), sum(g['gmv_exp'] for g in grp),
            sum(g['slots'] for g in grp), sum(g['retained_slots'] for g in grp),
            sum(g['removed_slots'] for g in grp),
            ','.join(g['mid'] for g in grp),
        ])
    s5_rows.append([
        '合计（16家高风险商家）', tot_m, '100.0%',
        tot_t, sum(MERCH_RES[m['mid']]['n_closed'] for m in MERCHANTS),
        sum(MERCH_RES[m['mid']]['n_unclosed'] for m in MERCHANTS),
        tot_dep, tot_frz, tot_pen, tot_gmv, tot_slots, tot_ret, tot_rem,
        'M01~M16全池',
    ])
    write_table(wb, '大促坑位与保证金影响汇总', f'整店分层准入、保证金冻结罚没与双12坑位GMV影响汇总（截点 {T_NOW_STR}）',
                ['整店风控分级', '商家数', '商家占比', '强制任务数', '已闭环任务数', '未闭环/熔断任务数',
                 '现存保证金(CNY)', '冻结保证金(CNY)', '扣罚违约金(CNY)', '备货GMV敞口(CNY)',
                 '原预热坑位', '保留坑位', '清退/移出坑位', '包含商家ID'],
                s5_rows, [20, 10, 10, 12, 14, 16, 16, 16, 16, 18, 12, 12, 14, 24])

    # Sheet 6: 口径与数据血缘说明
    cal_rows = [
        ['时间锚点口径', f'当前跟踪截点 T_now={T_NOW_STR}；双12大促最终锁仓死线 T_D12={T_D12_STR}（距锁仓48.0h）', '附件01/05 REC-02'],
        ['倒计时与缓冲公式', 'rem_h=(任务截止时间-T_now)/3600s（已逾期取负值）；buffer_h=rem_h-当前阶段最小闭环耗时（闭环/熔断记0）', '附件05 REC-02'],
        ['状态机流转推导', '已下发(18h)→已提交待初审(12h)→初审通过待复检(8h)→复检打回重改(16h)→闭环通过(0h)/熔断终止(0h)；按附件02最新轮次与附件03核验记录推导', '附件02/03/05 REC-01'],
        ['L1/L2/L3分级判定', '造假→L3造假熔断；rem_h≤-6h 或 (rem_h≤0h且∈{已下发,复检打回重改})→L3逾期熔断；非L3且(buffer_h<0h或rem_h<0h)→L2；0≤buffer_h≤12h→L1；buffer_h>12h→正常推进', '附件05 REC-03'],
        ['复检打回时限拦截', '复检打回重改需最小16h重改重审：0<rem_h<16h强制拦截升L2限流移池；rem_h≤0h直接升L3熔断', '附件05 REC-05'],
        ['木桶短板整店锁定', '同商名下任1子项造假→永久淘汰；任1项L3→L3熔断；任1项L2→L2移池；任1项L1/正常未闭环→锁定待验；仅全闭环→解锁恢复双12准入', '附件05 REC-06'],
        ['保证金与坑位口径', 'L3造假冻结100%+扣罚100%；L3逾期冻结100%+扣罚30%；L2冻结50%+扣罚0+移出预热池；L1/正常未闭环冻结0+保留坑位但暂不解锁', '附件04/05 REC-07'],
        ['数据血缘溯源', '商家与任务基础属性←附件01；提报轮次与时间戳←附件02；初审/复检/防伪验真←附件03；保证金/坑位/GMV敞口←附件04', '本台账'],
    ]
    write_table(wb, '口径与数据血缘说明', '双12强风控跟踪指标口径与附件数据血缘说明',
                ['口径项目', '公式/判定规则定义', '权威规则与附件来源'],
                cal_rows, [22, 92, 26])

    wb.save(os.path.join(DEL, '双12高风险商家整改倒计时与风控处置台账.xlsx'))


def build_stats():
    state_counts = {}
    for s in ['已下发', '已提交待初审', '初审通过待复检', '复检打回重改', '闭环通过', '熔断终止']:
        state_counts[s] = [t['tid'] for t in TASKS if TASK_RES[t['tid']]['state'] == s]

    task_tier_counts = {}
    for tr in ['已闭环（正常）', '正常推进', 'L1（紧急督办）', 'L2（限流移出预热池）', 'L3（逾期熔断）', 'L3（造假熔断）']:
        task_tier_counts[tr] = [t['tid'] for t in TASKS if TASK_RES[t['tid']]['tier'] == tr]

    store_tier_counts = {}
    for tr in ['解锁准入', '正常跟进锁定', 'L1-紧急督办锁定', 'L2-限流移池锁定', 'L3-逾期熔断锁定', 'L3-造假永久淘汰']:
        store_tier_counts[tr] = [m['mid'] for m in MERCHANTS if MERCH_RES[m['mid']]['store_tier'] == tr]

    unlocked = store_tier_counts['解锁准入']
    locked_total = [m['mid'] for m in MERCHANTS if m['mid'] not in unlocked]

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby双12大促前高风险商家合规整改与履约兜底强制任务倒计时跟踪与强风控处置',
        t_now=T_NOW_STR,
        t_d12_lock=T_D12_STR,
        hours_to_d12_lock=round((T_D12 - T_NOW).total_seconds() / 3600.0, 1),
        currency='CNY',
        merchants_total=len(MERCHANTS),
        tasks_total=len(TASKS),
        submission_records=sum(len(t['subs']) for t in TASKS),
        inspection_records=sum(len(t['checks']) for t in TASKS),
        min_need_h=MIN_NEED_H,
        task_state_counts={k: len(v) for k, v in state_counts.items()},
        task_state_ids=state_counts,
        task_tier_counts={k: len(v) for k, v in task_tier_counts.items()},
        task_tier_ids=task_tier_counts,
        store_tier_counts={k: len(v) for k, v in store_tier_counts.items()},
        store_tier_ids=store_tier_counts,
        unlocked_merchants=unlocked,
        locked_or_eliminated_merchants=locked_total,
        shortboard_contrast_merchants=[m['mid'] for m in MERCHANTS if MERCH_RES[m['mid']]['is_shortboard_contrast']],
        financial_summary=dict(
            total_deposit_cny=sum(m['deposit'] for m in MERCHANTS),
            frozen_deposit_cny=sum(MERCH_RES[m['mid']]['frozen_amt'] for m in MERCHANTS),
            penalty_deduction_cny=sum(MERCH_RES[m['mid']]['penalty_amt'] for m in MERCHANTS),
            total_gmv_exposure_cny=sum(m['gmv_exp'] for m in MERCHANTS),
            unlocked_gmv_cny=sum(m['gmv_exp'] for m in MERCHANTS if m['mid'] in unlocked),
            eliminated_or_l3_gmv_cny=sum(m['gmv_exp'] for m in MERCHANTS if MERCH_RES[m['mid']]['worst_rank'] >= 3),
            l2_delisted_gmv_cny=sum(m['gmv_exp'] for m in MERCHANTS if MERCH_RES[m['mid']]['worst_rank'] == 2),
            l1_or_normal_locked_gmv_cny=sum(m['gmv_exp'] for m in MERCHANTS if m['mid'] in locked_total and MERCH_RES[m['mid']]['worst_rank'] <= 1),
        ),
        slot_summary=dict(
            total_slots=sum(m['slots'] for m in MERCHANTS),
            retained_unlocked_slots=sum(MERCH_RES[m['mid']]['retained_slots'] for m in MERCHANTS if m['mid'] in unlocked),
            retained_pending_slots=sum(MERCH_RES[m['mid']]['retained_slots'] for m in MERCHANTS if m['mid'] not in unlocked),
            removed_slots=sum(MERCH_RES[m['mid']]['removed_slots'] for m in MERCHANTS),
        ),
        tasks={t['tid']: TASK_RES[t['tid']] for t in TASKS},
        merchants={m['mid']: MERCH_RES[m['mid']] for m in MERCHANTS},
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
    print('task_state_counts:', json.dumps(stats['task_state_counts'], ensure_ascii=False))
    print('task_tier_counts:', json.dumps(stats['task_tier_counts'], ensure_ascii=False))
    print('store_tier_counts:', json.dumps(stats['store_tier_counts'], ensure_ascii=False))
    print('financial:', json.dumps(stats['financial_summary'], ensure_ascii=False))
    print('slots:', json.dumps(stats['slot_summary'], ensure_ascii=False))
    for t in TASKS:
        r = TASK_RES[t['tid']]
        print(f"{r['tid']} ({r['mid']}) state={r['state']} rem={r['rem_h']}h min={r['min_need_h']}h buf={r['buffer_h']}h -> {r['tier']}")


if __name__ == '__main__':
    main()
