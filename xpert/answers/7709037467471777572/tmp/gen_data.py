#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467471777572 评估供应商质量体系（P2 meta_hit=false）
# 场景：ISO9001+婴童纺织品认证双层评分+现场审核问题分级整改；关键数字均机械重算。
import json
import os
import sys
from collections import Counter, OrderedDict
from datetime import date, timedelta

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
SUPPLIER = '湖州云棉婴童服饰有限公司'
SITE = '湖州织里工厂'
AUDIT_DATE = date(2025, 11, 12)
REPORT_DATE = date(2025, 11, 14)
PRODUCT_SCOPE = '婴幼儿A类针织爬服/睡袋（CRW-L01云柔长袖连体爬服、SLP-L04安睡长袖一体睡袋）'
PILOT_ORDER = 6000
ANNUAL_PLAN = 120000
FIRST_BULK_DATE = date(2026, 1, 5)


def fmt(d):
    return d.isoformat() if isinstance(d, date) else d


def add_calendar_days(start, days):
    return start + timedelta(days=days)


def add_business_days(start, days):
    cur = start
    left = days
    while left:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            left -= 1
    return cur


def r2(x):
    return round(x + 1e-9, 2)


# ============ 认证证照与标准输入 ============
CERTS = [
    OrderedDict([
        ('id', 'CERT-01'), ('item', 'ISO 9001:2015质量管理体系认证'),
        ('cert_no', 'CN-QMS-24-31876'), ('scope', '婴幼儿针织服装的设计、生产和检验'),
        ('issue', date(2024, 3, 18)), ('expiry', date(2027, 3, 17)),
        ('status', '有效'), ('coverage', '覆盖拟供范围'),
        ('gap', '证书覆盖设计与生产；须核对现场执行与程序文件一致性'),
    ]),
    OrderedDict([
        ('id', 'CERT-02'), ('item', 'GOTS Version 7.0范围证书'),
        ('cert_no', 'GOTS-CN-2025-0418'), ('scope', '有机棉针织服装裁剪、缝制、包装'),
        ('issue', date(2025, 4, 10)), ('expiry', date(2026, 4, 9)),
        ('status', '有效'), ('coverage', '部分覆盖'),
        ('gap', '外发数码印花工序未纳入本厂范围证书；化学品批准投入物清单维护不足'),
    ]),
    OrderedDict([
        ('id', 'CERT-03'), ('item', 'OEKO-TEX STANDARD 100 Product Class I'),
        ('cert_no', 'SH025-182345'), ('scope', '棉针织面料及成品爬服'),
        ('issue', date(2025, 7, 1)), ('expiry', date(2026, 6, 30)),
        ('status', '有效'), ('coverage', '部分覆盖'),
        ('gap', '证书覆盖基布与爬服成品；按扣、印花浆料仍需批次级证据'),
    ]),
    OrderedDict([
        ('id', 'CERT-04'), ('item', 'GB 31701-2015 A类成品型式检验报告（CRW-L01）'),
        ('cert_no', 'ITSL-2025-0928-31701'), ('scope', '甲醛、pH、色牢度、可分解致癌芳香胺、重金属、邻苯、绳带附件'),
        ('issue', date(2025, 9, 28)), ('expiry', date(2026, 9, 27)),
        ('status', '有效'), ('coverage', '覆盖'),
        ('gap', '报告批次号需与入库批号建立一一映射'),
    ]),
    OrderedDict([
        ('id', 'CERT-05'), ('item', 'GB 31701-2015 A类成品型式检验报告（SLP-L04）'),
        ('cert_no', 'ITSL-2025-1009-31701'), ('scope', '甲醛、pH、色牢度、可分解致癌芳香胺、重金属、邻苯、绳带附件'),
        ('issue', date(2025, 10, 9)), ('expiry', date(2026, 10, 8)),
        ('status', '有效'), ('coverage', '覆盖'),
        ('gap', '覆盖睡袋成品；辅料批次证据仍需联动'),
    ]),
    OrderedDict([
        ('id', 'CERT-06'), ('item', '按扣/附件小部件与邻苯批次检测报告'),
        ('cert_no', 'ACC-2024-1031-056'), ('scope', '树脂按扣、织唛、印花浆料批次'),
        ('issue', date(2024, 10, 31)), ('expiry', date(2025, 10, 31)),
        ('status', '已过期'), ('coverage', '不覆盖'),
        ('gap', '已超过12个月，不能作为2026春款准入有效证据'),
    ]),
]
for c in CERTS:
    c['days_remaining'] = (c['expiry'] - AUDIT_DATE).days

# ============ 体系文件审核层（权重合计100） ============
DOC_ITEMS = [
    OrderedDict([
        ('code', 'DOC-01'), ('name', 'ISO 9001:2015体系结构与文件控制'), ('weight', 30), ('score', 86),
        ('basis', 'ISO 9001:2015 4.4/7.5/8.5；质量手册、程序文件、受控记录'),
        ('gap', '外来标准版本清单与现场作业指导书受控副本存在2项部分符合'),
    ]),
    OrderedDict([
        ('code', 'DOC-02'), ('name', '质量职责、内审与管理评审'), ('weight', 20), ('score', 82),
        ('basis', 'ISO 9001:2015 5.3/9.2/9.3/10.2'),
        ('gap', '质量目标未充分分解到夜班班组；CAPA有效性评价模板不完整'),
    ]),
    OrderedDict([
        ('code', 'DOC-03'), ('name', '婴童纺织品A类合规文件'), ('weight', 25), ('score', 84),
        ('basis', 'GB 31701-2015、GB 18401-2010；36个月及以下婴幼儿纺织产品A类'),
        ('gap', 'CRW-L01批次检测报告映射表与附件小部件拉力测试规范部分缺失'),
    ]),
    OrderedDict([
        ('code', 'DOC-04'), ('name', 'GOTS 7.0与化学品/受限物质文件'), ('weight', 15), ('score', 70),
        ('basis', 'GOTS Version 7.0；RSL/MRSL、批准投入物、交易证书与分包工序控制'),
        ('gap', '化学品仓双人双锁规程与染化料批次出入库台账规范缺失'),
    ]),
    OrderedDict([
        ('code', 'DOC-05'), ('name', '检验报告、计量与外包检测记录'), ('weight', 10), ('score', 83),
        ('basis', 'ISO 9001:2015 7.1.5/8.6；第三方检测报告、计量校准、留样'),
        ('gap', '电子天平再校准计划与实验原始记录电子备份规范部分缺失'),
    ]),
]
DOC_COUNTS = OrderedDict([
    ('DOC-01', {'required': 12, 'complete': 10, 'partial': 2, 'missing': 0}),
    ('DOC-02', {'required': 8, 'complete': 6, 'partial': 2, 'missing': 0}),
    ('DOC-03', {'required': 10, 'complete': 8, 'partial': 2, 'missing': 0}),
    ('DOC-04', {'required': 9, 'complete': 4, 'partial': 3, 'missing': 2}),
    ('DOC-05', {'required': 7, 'complete': 5, 'partial': 2, 'missing': 0}),
])
for item in DOC_ITEMS:
    item['weighted'] = r2(item['weight'] * item['score'] / 100)
DOC_SCORE = r2(sum(i['weight'] * i['score'] for i in DOC_ITEMS) / 100)
DOC_REQUIRED_TOTAL = sum(v['required'] for v in DOC_COUNTS.values())
DOC_COMPLETE_TOTAL = sum(v['complete'] for v in DOC_COUNTS.values())
DOC_PARTIAL_TOTAL = sum(v['partial'] for v in DOC_COUNTS.values())
DOC_MISSING_TOTAL = sum(v['missing'] for v in DOC_COUNTS.values())
DOC_COMPLETE_RATE = round(DOC_COMPLETE_TOTAL / DOC_REQUIRED_TOTAL * 100 + 1e-9, 1)

DOC_REGISTER = OrderedDict([
    ('DOC-01', [
        ('质量手册QM-01与过程相互作用图', '完整'), ('文件控制程序QP-01', '完整'),
        ('记录控制程序QP-02', '完整'), ('质量方针与2025质量目标', '完整'),
        ('组织职责与授权矩阵', '完整'), ('风险与机遇管理程序', '完整'),
        ('生产变更控制程序', '完整'), ('设备维护程序', '完整'),
        ('培训能力管理程序', '完整'), ('文件分发回收台账', '完整'),
        ('外来标准版本识别清单', '部分'), ('作业指导书受控副本清单', '部分'),
    ]),
    ('DOC-02', [
        ('内部审核程序QP-09', '完整'), ('2025年度内审计划', '完整'),
        ('2025Q2内审报告', '完整'), ('管理评审程序QP-10', '完整'),
        ('2025管理评审纪要', '完整'), ('纠正措施程序QP-12', '完整'),
        ('夜班质量目标分解表', '部分'), ('CAPA有效性评价模板', '部分'),
    ]),
    ('DOC-03', [
        ('GB 31701-2015标准文本与条款分解', '完整'), ('GB 18401-2010标准文本', '完整'),
        ('婴童A类成品验收规范', '完整'), ('绳带与附件安全设计规范', '完整'),
        ('甲醛/偶氮/邻苯检测计划', '完整'), ('耐唾液色牢度检验规程', '完整'),
        ('标签与龄段标识控制程序', '完整'), ('产品放行合规检查表', '完整'),
        ('CRW-L01批次检测报告映射表', '部分'), ('附件/纽扣小部件拉力测试规范', '部分'),
    ]),
    ('DOC-04', [
        ('GOTS 7.0标准与实施手册', '完整'), ('GOTS范围证书覆盖工序表', '完整'),
        ('GOTS交易证书TC核验程序', '完整'), ('有机棉投入物物料清单', '完整'),
        ('批准化学品投入物清单', '部分'), ('化学品仓双人双锁规程', '缺失'),
        ('染化料批次出入库台账规范', '缺失'), ('分包印花厂GOTS资质控制程序', '部分'),
        ('RSL/MRSL更新与传达程序', '部分'),
    ]),
    ('DOC-05', [
        ('计量器具台账', '完整'), ('校准年度计划', '完整'),
        ('第三方检测机构名录', '完整'), ('检验报告真伪核验程序', '完整'),
        ('留样管理规程', '完整'), ('电子天平再校准计划', '部分'),
        ('实验原始记录电子备份规范', '部分'),
    ]),
])

# ============ 现场审核层：7维度权重合计100 ============
SITE_DIMS = [
    OrderedDict([('code', 'D1'), ('name', '质量组织与文件控制'), ('weight', 12), ('target_score', 88)]),
    OrderedDict([('code', 'D2'), ('name', '面辅料与外包供应商控制'), ('weight', 14), ('target_score', 82)]),
    OrderedDict([('code', 'D3'), ('name', '生产过程与工艺纪律'), ('weight', 18), ('target_score', 73)]),
    OrderedDict([('code', 'D4'), ('name', '检验测试与计量设备'), ('weight', 16), ('target_score', 83)]),
    OrderedDict([('code', 'D5'), ('name', '化学品与婴童安全专项'), ('weight', 16), ('target_score', 68)]),
    OrderedDict([('code', 'D6'), ('name', '追溯与不合格品隔离'), ('weight', 14), ('target_score', 84)]),
    OrderedDict([('code', 'D7'), ('name', '人员培训卫生与持续改进'), ('weight', 10), ('target_score', 84)]),
]
CP_WEIGHTS = [10, 20, 30, 25, 15]
CHECKPOINT_DEFS = OrderedDict([
    ('D1', [
        ('质量手册过程架构与现场职责一致', 80, '手册覆盖主要过程，但夜班职责接口描述不足'),
        ('文件版本与受控发放', 80, 'WI-SEW-018现场Rev.C与受控清单Rev.D不一致'),
        ('质量记录保存与检索', 88, '纸质记录保存完整，检索平均12分钟'),
        ('质量目标分解与KPI看板', 94, '一次合格率/投诉率/准时交付均分解到月度'),
        ('内审与管理评审落实', 94, '2025Q2内审与管理评审证据闭环'),
    ]),
    ('D2', [
        ('面辅料供应商准入审批', 74, '2家外包商年度复评未完成'),
        ('外包染整/印花厂过程控制', 74, '外包批号回传不完整'),
        ('来料检验AQL执行', 81, '抽检动作执行但2批样本量偏低'),
        ('合格供方年度复评', 88, '主面料供应商复评资料完整'),
        ('辅料证书与批次核验', 90, '主面料和填充棉批次证书核验及时'),
    ]),
    ('D3', [
        ('裁片/缝制作业指导书现场符合', 65, '现场版本不一致且2处步骤未按指导书执行'),
        ('断针与金属异物控制', 65, '夜班2天记录缺失，2枚针尖无法闭环'),
        ('关键工序参数记录', 72, '针距/温度/压力参数记录存在漏项'),
        ('首件检验与巡检', 79, '首件尺寸2项未填实测值'),
        ('返工返修闭环', 81, '返修品有标识但复检签名滞后'),
    ]),
    ('D4', [
        ('实验室能力边界识别', 75, '甲醛/偶氮依赖外包，内部只做pH与色牢度'),
        ('色牢度/甲醛自检频次', 75, '耐唾液色牢度报告批次映射不一致'),
        ('第三方送检计划', 82, '年度计划存在，但附件报告已过期'),
        ('计量器具校准', 89, '12台设备中11台在有效期内'),
        ('检验记录完整与放行授权', 91, '放行授权清楚，记录抽查10批中9批完整'),
    ]),
    ('D5', [
        ('化学品仓双人双锁与分区', 60, '未执行双人双锁，未批准助剂与合格助剂混放'),
        ('RSL/MRSL清单更新与传达', 60, '2025-07后未见版本评审记录'),
        ('染化料出入库台账与批次追溯', 67, '2025-10-28~11-05三笔领用记录缺失'),
        ('GOTS批准化学品投入物核对', 74, '2桶印花助剂不在批准投入物清单'),
        ('婴童A类重点物质检测联动', 76, '化学品异常未触发成品加严检测规则'),
    ]),
    ('D6', [
        ('原料批次条码与追溯', 76, '主料条码完整，外包印花批回传缺口'),
        ('裁床-缝制-包装批次链', 76, '批次链可追但需人工拼接'),
        ('不合格品隔离区标识', 83, '隔离区存在但周界地标磨损'),
        ('追溯演练时效', 90, '演练4小时45分完成，超内部目标45分钟'),
        ('召回模拟与记录', 92, '召回模拟覆盖渠道库存和消费者通知'),
    ]),
    ('D7', [
        ('关键岗位培训矩阵', 76, '针控与化学品安全培训矩阵未覆盖2名新员工'),
        ('新员工上岗考核', 76, '新员工考核记录不完整'),
        ('车间卫生/虫害控制', 83, '虫害点检正常，化学品仓清洁记录漏签'),
        ('纠正措施CAPA有效性', 90, '近6个月CAPA关闭率92%，有有效性复核'),
        ('持续改善提案与复盘', 92, '改善提案有月度复盘，9月一项未关闭'),
    ]),
])

CHECKPOINTS = []
for dim in SITE_DIMS:
    code = dim['code']
    for idx, ((name, score, evidence), weight) in enumerate(zip(CHECKPOINT_DEFS[code], CP_WEIGHTS), 1):
        CHECKPOINTS.append(OrderedDict([
            ('cp_id', f'{code}-{idx:02d}'), ('dim', code), ('checkpoint', name),
            ('weight', weight), ('score', score), ('weighted', r2(weight * score / 100)),
            ('evidence', evidence),
        ]))
    calc = r2(sum(cp['weight'] * cp['score'] for cp in CHECKPOINTS if cp['dim'] == code) / 100)
    dim['score'] = calc
    dim['weighted'] = r2(dim['weight'] * dim['score'] / 100)
SITE_SCORE = r2(sum(d['weight'] * d['score'] for d in SITE_DIMS) / 100)

# ============ 问题分级、整改期限与复审 ============
SEVERITY_RULES = OrderedDict([
    ('致命', OrderedDict([
        ('definition', '可能导致婴幼儿产品强制安全项目失控、禁用化学品进入产品、证书/追溯失效或法规禁止销售'),
        ('containment_cal_days', 1), ('plan_bd_days', 3), ('closure_cal_days', 15),
        ('evidence', '立即隔离/停用+根因分析+纠正证据+责任SQE现场验证+必要时第三方复测'),
        ('review', '必须现场复审；复审前不得准入或下达大货订单'),
    ])),
    ('严重', OrderedDict([
        ('definition', '可能削弱关键过程控制或批次证据链，短期内存在不合格品流出风险'),
        ('containment_cal_days', 2), ('plan_bd_days', 5), ('closure_cal_days', 30),
        ('evidence', '临时遏制+根因分析+纠正证据+责任SQE书面验证+抽样复查'),
        ('review', '证据验证后纳入复审；复审时严重项关闭率须100%'),
    ])),
    ('一般', OrderedDict([
        ('definition', '局部执行偏差或记录不完整，尚未直接破坏强制安全项目'),
        ('containment_cal_days', 5), ('plan_bd_days', 10), ('closure_cal_days', 60),
        ('evidence', '纠正证据+责任人确认+书面验证'),
        ('review', '书面验证；复审时一般项关闭率原则上≥90%'),
    ])),
    ('观察', OrderedDict([
        ('definition', '最佳实践差距或效率改进机会，不构成不符合项'),
        ('containment_cal_days', None), ('plan_bd_days', None), ('closure_cal_days', 90),
        ('evidence', '改善记录或管理看板更新'),
        ('review', '下次例行审核验证'),
    ])),
])

FINDINGS = [
    OrderedDict([('id', 'F-01'), ('severity', '致命'), ('dim', 'D5'),
                 ('title', '未批准印花助剂混放且领用台账断链'),
                 ('detail', '化学品仓未执行双人双锁；2桶未列入GOTS批准投入物清单的印花助剂与合格助剂混放；2025-10-28~11-05三笔领用记录缺失，无法排除进入婴幼儿产品生产。'),
                 ('requirement', '立即停用并隔离未批准助剂，盘点2025-10-01以来全部染化料批次，补充领用链并完成受影响面料/成品风险排查。'),
                 ('owner', '供应商质量负责人+仓储负责人')]),
    OrderedDict([('id', 'S-01'), ('severity', '严重'), ('dim', 'D3'),
                 ('title', '夜班断针记录缺失且针尖无法闭环'),
                 ('detail', '2025-11-04与2025-11-06夜班断针记录缺失；断针回收盒2枚针尖无法与残针闭环；金属探测机灵敏度点检仅白班执行。'),
                 ('requirement', '补建夜班断针闭环和金属探测点检频次，追溯两晚生产批次并完成金属探测复验。'),
                 ('owner', '生产经理+现场QA')]),
    OrderedDict([('id', 'S-02'), ('severity', '严重'), ('dim', 'D2'),
                 ('title', '外包印花/绣花供应商复评与批号回传不完整'),
                 ('detail', '2家外包印花/绣花供应商未完成年度复评；最近一批印花面料缺少外包厂批号回传，影响外包过程追溯。'),
                 ('requirement', '暂停新增外发，完成年度复评、批号回传接口和外包批次对账。'),
                 ('owner', '采购负责人+SQE')]),
    OrderedDict([('id', 'S-03'), ('severity', '严重'), ('dim', 'D4'),
                 ('title', '耐唾液色牢度报告批次映射不一致'),
                 ('detail', 'CRW-L01 2025-10面料耐唾液色牢度第三方报告批次号与工厂入库批号不一致，无法直接支撑2个入库批。'),
                 ('requirement', '重新建立报告—面料—入库批映射；无法映射批次补测合格前不得放行。'),
                 ('owner', '实验室负责人+质量工程师')]),
    OrderedDict([('id', 'G-01'), ('severity', '一般'), ('dim', 'D1'),
                 ('title', '现场作业指导书版本不一致'),
                 ('detail', '缝制现场WI-SEW-018为Rev.C，受控清单已为Rev.D。'),
                 ('requirement', '回收旧版并复核所有关键工序受控副本。'),
                 ('owner', '文控专员')]),
    OrderedDict([('id', 'G-02'), ('severity', '一般'), ('dim', 'D3'),
                 ('title', '缝纫机保养记录漏签'),
                 ('detail', '3台缝纫机2025-11上旬日保养记录漏签。'),
                 ('requirement', '补全保养责任确认并增加班组长复核。'),
                 ('owner', '设备管理员')]),
    OrderedDict([('id', 'G-03'), ('severity', '一般'), ('dim', 'D3'),
                 ('title', '首件检验尺寸实测值漏填'),
                 ('detail', '首件检验记录有2项尺寸未填写实测值。'),
                 ('requirement', '规范首件实测值填写与复核。'),
                 ('owner', '现场QA')]),
    OrderedDict([('id', 'G-04'), ('severity', '一般'), ('dim', 'D4'),
                 ('title', '电子天平再校准计划缺失'),
                 ('detail', '1台电子天平校准证书2025-11-20到期，暂无再校准计划。'),
                 ('requirement', '在到期前完成校准或停用隔离。'),
                 ('owner', '计量管理员')]),
    OrderedDict([('id', 'G-05'), ('severity', '一般'), ('dim', 'D6'),
                 ('title', '追溯演练超过内部时效目标'),
                 ('detail', '2025-09追溯演练耗时4小时45分，超过内部4小时目标。'),
                 ('requirement', '优化批次链电子索引并复测演练时效。'),
                 ('owner', '质量工程师')]),
    OrderedDict([('id', 'G-06'), ('severity', '一般'), ('dim', 'D7'),
                 ('title', '新员工针控与化学品安全复训缺失'),
                 ('detail', '9月入职6名新员工中2人未完成针控与化学品安全复训。'),
                 ('requirement', '补训并补考，未合格前不得独立上岗。'),
                 ('owner', '人事培训专员')]),
    OrderedDict([('id', 'G-07'), ('severity', '一般'), ('dim', 'D5'),
                 ('title', '化学品仓温湿度记录缺趋势复核'),
                 ('detail', '化学品仓温湿度记录连续5日缺失趋势复核签字。'),
                 ('requirement', '补建日复核与异常升级规则。'),
                 ('owner', '仓储负责人')]),
    OrderedDict([('id', 'O-01'), ('severity', '观察'), ('dim', 'D1'),
                 ('title', '质量目标未细分到夜班班组'),
                 ('detail', '质量目标仅到车间月度，未细分夜班班组。'),
                 ('requirement', '建议按班组分解并纳入看板。'),
                 ('owner', '质量经理')]),
    OrderedDict([('id', 'O-02'), ('severity', '观察'), ('dim', 'D2'),
                 ('title', '合格供方名录缺证书到期提醒字段'),
                 ('detail', '名录有有效期但未设置自动提醒。'),
                 ('requirement', '建议增加到期前60/30天提醒。'),
                 ('owner', '采购负责人')]),
    OrderedDict([('id', 'O-03'), ('severity', '观察'), ('dim', 'D4'),
                 ('title', '实验原始记录未统一电子备份'),
                 ('detail', '纸质记录完整，但电子备份口径不统一。'),
                 ('requirement', '建议统一扫描备份和命名规则。'),
                 ('owner', '实验室负责人')]),
    OrderedDict([('id', 'O-04'), ('severity', '观察'), ('dim', 'D6'),
                 ('title', '不合格品区地标磨损'),
                 ('detail', '隔离区有标识但周界地标磨损。'),
                 ('requirement', '建议重划地标并点检。'),
                 ('owner', '现场QA')]),
    OrderedDict([('id', 'O-05'), ('severity', '观察'), ('dim', 'D7'),
                 ('title', '改善看板一项复盘行动未关闭'),
                 ('detail', '9月改善看板有一项复盘行动未关闭。'),
                 ('requirement', '建议明确责任人与关闭日期。'),
                 ('owner', '持续改善专员')]),
]

for f in FINDINGS:
    rule = SEVERITY_RULES[f['severity']]
    cdays = rule['containment_cal_days']
    pdays = rule['plan_bd_days']
    f['containment_due'] = add_calendar_days(AUDIT_DATE, cdays) if cdays is not None else None
    f['plan_due'] = add_business_days(AUDIT_DATE, pdays) if pdays is not None else None
    f['closure_due'] = add_calendar_days(AUDIT_DATE, rule['closure_cal_days'])

FINDING_COUNTS = Counter(f['severity'] for f in FINDINGS)
FATAL_COUNT = FINDING_COUNTS['致命']
SEVERE_COUNT = FINDING_COUNTS['严重']
GENERAL_COUNT = FINDING_COUNTS['一般']
OBS_COUNT = FINDING_COUNTS['观察']
CLOSURE_DUE = {sev: add_calendar_days(AUDIT_DATE, rule['closure_cal_days']) for sev, rule in SEVERITY_RULES.items()}
MAX_CRITICAL_DUE = max(CLOSURE_DUE['致命'], CLOSURE_DUE['严重'])
EARLIEST_REAUDIT = add_business_days(MAX_CRITICAL_DUE, 5)

# ============ 综合评分、评级与边界判例 ============
LAYER_WEIGHTS = OrderedDict([('体系文件审核', 0.20), ('现场审核', 0.80)])
DOC_CONTRIBUTION = r2(DOC_SCORE * LAYER_WEIGHTS['体系文件审核'])
SITE_CONTRIBUTION = r2(SITE_SCORE * LAYER_WEIGHTS['现场审核'])
COMPOSITE = r2(DOC_CONTRIBUTION + SITE_CONTRIBUTION)
D5_SCORE = next(d['score'] for d in SITE_DIMS if d['code'] == 'D5')


def rating_for(score, fatal, severe):
    if fatal >= 1 or score < 70:
        return 'D', '不予准入'
    if score >= 90 and severe == 0:
        return 'A', '直接准入'
    if score >= 80 and severe <= 3:
        return 'B', '条件准入'
    if score >= 70:
        return 'C', '暂缓准入，整改后复审'
    return 'D', '不予准入'


SCORE_ONLY_RATING, SCORE_ONLY_DECISION = rating_for(COMPOSITE, 0, SEVERE_COUNT)
FINAL_RATING, FINAL_DECISION = rating_for(COMPOSITE, FATAL_COUNT, SEVERE_COUNT)
BOUNDARY_CASES = [
    OrderedDict([('case', 'BC-01'), ('desc', '实际综合加权分80.00压线；剔除致命项仅看分数与严重项'),
                 ('score', COMPOSITE), ('fatal', 0), ('severe', SEVERE_COUNT),
                 ('rating', SCORE_ONLY_RATING), ('decision', SCORE_ONLY_DECISION),
                 ('rule_check', 'B级区间左闭右开：[80,90)；80.00不降为C；严重项3项等于B级上限')]),
    OrderedDict([('case', 'BC-02'), ('desc', '实际评估：致命项1项达到一票否决阈值'),
                 ('score', COMPOSITE), ('fatal', FATAL_COUNT), ('severe', SEVERE_COUNT),
                 ('rating', FINAL_RATING), ('decision', FINAL_DECISION),
                 ('rule_check', '致命项≥1即D，分数不能抵销')]),
    OrderedDict([('case', 'BC-03'), ('desc', '反事实压线：79.98分且无致命项'),
                 ('score', 79.98), ('fatal', 0), ('severe', 3),
                 ('rating', rating_for(79.98, 0, 3)[0]), ('decision', rating_for(79.98, 0, 3)[1]),
                 ('rule_check', '评分保留两位小数，不得四舍五入为80.00后升档')]),
    OrderedDict([('case', 'BC-04'), ('desc', '反事实高分否决：92.00分但致命项1项'),
                 ('score', 92.00), ('fatal', 1), ('severe', 0),
                 ('rating', rating_for(92.00, 1, 0)[0]), ('decision', rating_for(92.00, 1, 0)[1]),
                 ('rule_check', '高分不能覆盖致命项；证书/化学品失控优先')]),
]

# ============ 机械勾稽断言 ============
assert sum(i['weight'] for i in DOC_ITEMS) == 100
assert sum(d['weight'] for d in SITE_DIMS) == 100
assert abs(sum(LAYER_WEIGHTS.values()) - 1.0) < 1e-9
assert DOC_SCORE == 82.00, DOC_SCORE
assert SITE_SCORE == 79.50, SITE_SCORE
assert COMPOSITE == 80.00, COMPOSITE
assert DOC_CONTRIBUTION == 16.40 and SITE_CONTRIBUTION == 63.60
assert [d['score'] for d in SITE_DIMS] == [88.0, 82.0, 73.0, 83.0, 68.0, 84.0, 84.0]
assert len(CHECKPOINTS) == 35
assert all(sum(cp['weight'] for cp in CHECKPOINTS if cp['dim'] == d['code']) == 100 for d in SITE_DIMS)
assert DOC_REQUIRED_TOTAL == 46
assert DOC_COMPLETE_TOTAL == 33
assert DOC_PARTIAL_TOTAL == 11
assert DOC_MISSING_TOTAL == 2
assert DOC_COMPLETE_RATE == 71.7
assert len(DOC_REGISTER['DOC-01']) == 12 and len(DOC_REGISTER['DOC-04']) == 9
assert len(FINDINGS) == 16
assert (FATAL_COUNT, SEVERE_COUNT, GENERAL_COUNT, OBS_COUNT) == (1, 3, 7, 5)
assert SCORE_ONLY_RATING == 'B' and FINAL_RATING == 'D' and FINAL_DECISION == '不予准入'
assert fmt(CLOSURE_DUE['致命']) == '2025-11-27'
assert fmt(CLOSURE_DUE['严重']) == '2025-12-12'
assert fmt(CLOSURE_DUE['一般']) == '2026-01-11'
assert fmt(CLOSURE_DUE['观察']) == '2026-02-10'
assert fmt(add_business_days(AUDIT_DATE, 3)) == '2025-11-17'
assert fmt(add_business_days(AUDIT_DATE, 5)) == '2025-11-19'
assert fmt(add_business_days(AUDIT_DATE, 10)) == '2025-11-26'
assert fmt(EARLIEST_REAUDIT) == '2025-12-19'
assert CERTS[1]['days_remaining'] == 148 and CERTS[2]['days_remaining'] == 230


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [24, 110])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 附件01 评分评级与整改规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '双层评分权重'
rows = [
    ('综合层', '体系文件审核', f'{LAYER_WEIGHTS["体系文件审核"] * 100:.0f}%', '文件层得分×20%计入综合分'),
    ('综合层', '现场审核', f'{LAYER_WEIGHTS["现场审核"] * 100:.0f}%', '现场层得分×80%计入综合分'),
]
rows += [('文件审核层', i['code'] + ' ' + i['name'], f'{i["weight"]}%', i['basis']) for i in DOC_ITEMS]
rows += [('现场审核层', d['code'] + ' ' + d['name'], f'{d["weight"]}%', '现场维度得分×维度权重计入现场审核分') for d in SITE_DIMS]
fill_sheet(ws, '供应商质量体系双层评分权重（文件20%+现场80%）',
           ['层级', '评分对象', '权重', '计算/标准依据'], rows, [14, 46, 10, 90])
ws = wb.create_sheet('评级与准入映射')
fill_sheet(ws, '综合评级A/B/C/D与准入决策映射', ['评级', '分数与问题门槛', '准入决策', '执行要求'], [
    ('A', '综合分≥90，致命项=0，严重项=0', '直接准入', '可纳入合格供应商；首批大货前按常规检验计划执行'),
    ('B', '80≤综合分<90，致命项=0，严重项≤3', '条件准入', '严重项100%关闭前不得扩大订单；一般项按计划跟踪'),
    ('C', '70≤综合分<80，致命项=0', '暂缓准入，整改后复审', '不得下达大货订单；完成整改并通过复审后再评级'),
    ('D', '综合分<70，或致命项≥1，或证据造假', '不予准入', '本次不得准入；致命项关闭后必须全维度现场复审'),
], [8, 44, 24, 88])
ws = wb.create_sheet('问题分级整改规则')
sev_rows = []
for sev, rule in SEVERITY_RULES.items():
    sev_rows.append((sev, rule['definition'],
                     '不适用' if rule['containment_cal_days'] is None else f"{rule['containment_cal_days']}个自然日",
                     '不适用' if rule['plan_bd_days'] is None else f"{rule['plan_bd_days']}个工作日",
                     f"{rule['closure_cal_days']}个自然日", rule['evidence'], rule['review']))
fill_sheet(ws, '问题分级与整改期限规则（自审核日次日起算）',
           ['级别', '判定定义', '临时遏制期限', '纠正计划期限', '关闭证据期限', '证据要求', '复审/验证方式'],
           sev_rows, [9, 50, 16, 16, 16, 66, 54])
ws = wb.create_sheet('复审触发与边界规则')
fill_sheet(ws, '复审触发条件与边界判定优先级', ['规则编号', '规则', '判定口径'], [
    ('RR-01', '致命项关闭证据齐全且经责任SQE现场验证', '未满足不得安排准入复审'),
    ('RR-02', '严重项关闭率100%，一般项关闭率原则上≥90%', '按问题ID逐项核销'),
    ('RR-03', 'D5化学品与婴童安全专项复审得分≥80', '低分维度不得只靠其他维度拉平'),
    ('RR-04', '复审后综合分≥85且致命项=0、严重未关闭项=0', '达到后方可重新映射B级或以上'),
    ('RR-05', '综合分保留两位小数，不为跨档而四舍五入', '79.98仍为C区间，不得升为B'),
    ('RR-06', '致命项一票否决优先于任何高分', '即使综合分≥90，致命项≥1仍判D'),
    ('RR-07', 'B级分数区间左闭右开[80,90)', '80.00在分数层面达到B线下限'),
], [10, 72, 72])
ws = wb.create_sheet('口径说明')
kv_sheet(ws, '评分与整改口径说明', [
    ('评分口径', '文件审核得分=Σ（文件项权重×文件项得分）/100；现场审核得分=Σ（现场维度权重×维度得分）/100；综合分=文件审核×20%+现场审核×80%。'),
    ('维度得分来源', '每个现场维度由5个检查点构成，检查点权重固定为10/20/30/25/15，维度得分=Σ（检查点权重×检查点得分）/100。'),
    ('问题口径', '同一证据链只计一个问题ID；问题级别按最高风险定级；整改期限从审核日2025-11-12次日起算。'),
    ('准入口径', '评分档与问题门槛同时满足才可映射A/B/C；致命项≥1或证据造假直接D。'),
    ('边界口径', '综合分80.00为B级分数线下限；但一票否决优先于分数线。'),
])
save(wb, ATT, '附件01_评分评级与整改规则.xlsx')

# ============ 附件02 认证证照与体系文件审核 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '证照与标准清单'
cert_rows = []
for c in CERTS:
    cert_rows.append((c['id'], c['item'], c['cert_no'], c['scope'], fmt(c['issue']), fmt(c['expiry']),
                      c['days_remaining'], c['status'], c['coverage'], c['gap']))
fill_sheet(ws, '认证证照与婴童纺织品标准证据清单（审核日2025-11-12）',
           ['编号', '证照/标准证据', '证书/报告编号', '覆盖范围', '签发日期', '有效期至', '剩余天数', '状态', '覆盖性', '缺口/审核关注'],
           cert_rows, [9, 36, 22, 58, 12, 12, 10, 9, 11, 66])
ws = wb.create_sheet('文件审核评分')
doc_rows = [(i['code'], i['name'], i['weight'], i['score'], i['weighted'], i['basis'], i['gap']) for i in DOC_ITEMS]
doc_rows.append(('合计', '体系文件审核得分', 100, '', DOC_SCORE, 'Σ权重×得分/100', ''))
fill_sheet(ws, '体系文件审核评分卡（总分82.00）',
           ['文件项', '名称', '权重%', '得分', '加权分', '标准/证据依据', '主要缺口'],
           doc_rows, [9, 36, 9, 9, 10, 66, 70])
ws = wb.create_sheet('体系文件清单')
reg_rows = []
status_map = {'完整': 'complete', '部分': 'partial', '缺失': 'missing'}
for code, docs in DOC_REGISTER.items():
    for idx, (docname, status) in enumerate(docs, 1):
        reg_rows.append((f'{code}-{idx:02d}', code, docname, status,
                         '可直接采信' if status == '完整' else ('需补充或修订后采信' if status == '部分' else '缺失，需建立')))
fill_sheet(ws, '体系文件清单与完整性状态（46项）',
           ['文件编号', '所属文件项', '文件名称', '状态', '采信口径'], reg_rows, [11, 11, 56, 9, 40])
ws = wb.create_sheet('文件缺口统计')
count_rows = []
for item in DOC_ITEMS:
    c = DOC_COUNTS[item['code']]
    count_rows.append((item['code'], item['name'], c['required'], c['complete'], c['partial'], c['missing'],
                       f"{pct1(c['complete'], c['required'])}%", item['score'], item['gap']))
count_rows.append(('合计', '全部文件项', 46, 33, 11, 2, f'{pct1(33, 46)}%', DOC_SCORE, '完整率仅作证据概览，不替代加权评分'))
fill_sheet(ws, '体系文件完整性统计（46项：完整33/部分11/缺失2）',
           ['文件项', '名称', '应备数', '完整', '部分', '缺失', '完整率', '文件项得分', '缺口说明'],
           count_rows, [9, 36, 9, 8, 8, 8, 10, 11, 80])
save(wb, ATT, '附件02_认证证照与体系文件审核.xlsx')

# ============ 附件03 现场审核检查表与评分底稿 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '维度权重汇总'
dim_rows = [(d['code'], d['name'], d['weight'], d['score'], d['weighted']) for d in SITE_DIMS]
dim_rows.append(('合计', '现场审核得分', 100, '', SITE_SCORE))
fill_sheet(ws, '现场审核维度权重汇总（总分79.50）',
           ['维度', '名称', '权重%', '维度得分', '加权分'], dim_rows, [9, 36, 9, 11, 10])
ws = wb.create_sheet('检查点评分明细')
cp_rows = [(cp['cp_id'], cp['dim'], cp['checkpoint'], cp['weight'], cp['score'], cp['weighted'], cp['evidence'])
           for cp in CHECKPOINTS]
fill_sheet(ws, '现场审核检查点评分明细（35个检查点）',
           ['检查点ID', '维度', '检查点', '权重%', '得分', '加权贡献', '现场证据/偏差'],
           cp_rows, [11, 8, 42, 9, 9, 11, 82])
ws = wb.create_sheet('现场抽样记录')
fill_sheet(ws, '现场审核抽样覆盖记录', ['抽样对象', '样本量', '覆盖范围', '结论'], [
    ('人员访谈', 12, '质量经理/文控/采购/仓储/生产/实验室/夜班班组', '覆盖关键岗位'),
    ('生产批次记录', 6, 'CRW-L01与SLP-L04近3个月各3批', '5批可追溯，1批外包印花断链'),
    ('来料检验记录', 10, '主面料/辅料/包装材料', '8批完整，2批样本量偏低'),
    ('断针与金属探测记录', 14, '2025-10-30~11-12连续14天', '夜班2天缺失'),
    ('化学品台账', 30, '2025-10-14~11-12连续30天', '三笔领用缺失'),
    ('计量设备证书', 12, '电子天平/钢尺/验针机/温湿度计', '11台有效，1台临期'),
    ('追溯演练记录', 2, '2025-09成品正反向追溯演练', '4小时45分完成'),
    ('培训记录', 20, '关键岗位与新员工', '2名新员工复训缺失'),
    ('不合格品台账', 8, '近6个月不合格与返工记录', '隔离有效但地标磨损'),
    ('GOTS交易证书', 6, '近6个月有机棉投入与外包记录', '主链完整，分包印花覆盖不足'),
], [22, 10, 64, 70])
ws = wb.create_sheet('维度推导公式')
formula_rows = []
for d in SITE_DIMS:
    cps = [cp for cp in CHECKPOINTS if cp['dim'] == d['code']]
    formula = '+'.join(f"{cp['weight']}×{cp['score']}" for cp in cps) + f"={int(sum(cp['weight'] * cp['score'] for cp in cps))}"
    formula_rows.append((d['code'], d['name'], formula, f"{d['score']:.2f}", f"现场贡献={d['weight']}×{d['score']:.2f}/100={d['weighted']:.2f}"))
fill_sheet(ws, '维度得分加权推导公式', ['维度', '名称', '检查点权重×得分加总', '维度得分', '现场层贡献'],
           formula_rows, [9, 36, 82, 11, 40])
save(wb, ATT, '附件03_现场审核检查表与评分底稿.xlsx')

# ============ 附件04 问题分级与整改期限台账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '问题明细'
finding_rows = []
for f in FINDINGS:
    finding_rows.append((f['id'], f['severity'], f['dim'], f['title'], f['detail'], f['requirement'],
                         fmt(f['containment_due']) if f['containment_due'] else '不适用',
                         fmt(f['plan_due']) if f['plan_due'] else '不适用', fmt(f['closure_due']), f['owner'], '待整改'))
fill_sheet(ws, '现场审核问题明细与整改期限倒排（16项）',
           ['问题ID', '级别', '维度', '问题标题', '事实证据', '整改要求', '临时遏制期限', '纠正计划期限', '关闭证据期限', '责任方', '状态'],
           finding_rows, [9, 8, 8, 34, 76, 72, 14, 14, 14, 24, 9])
ws = wb.create_sheet('分级统计')
fill_sheet(ws, '问题分级统计与关闭期限', ['级别', '数量', '问题ID', '关闭证据期限', '复审要求'], [
    ('致命', FATAL_COUNT, '、'.join(f['id'] for f in FINDINGS if f['severity'] == '致命'), fmt(CLOSURE_DUE['致命']), SEVERITY_RULES['致命']['review']),
    ('严重', SEVERE_COUNT, '、'.join(f['id'] for f in FINDINGS if f['severity'] == '严重'), fmt(CLOSURE_DUE['严重']), SEVERITY_RULES['严重']['review']),
    ('一般', GENERAL_COUNT, '、'.join(f['id'] for f in FINDINGS if f['severity'] == '一般'), fmt(CLOSURE_DUE['一般']), SEVERITY_RULES['一般']['review']),
    ('观察', OBS_COUNT, '、'.join(f['id'] for f in FINDINGS if f['severity'] == '观察'), fmt(CLOSURE_DUE['观察']), SEVERITY_RULES['观察']['review']),
    ('合计', len(FINDINGS), '全部16项', '—', '—'),
], [9, 8, 58, 14, 76])
ws = wb.create_sheet('整改倒排计划')
fill_sheet(ws, '整改倒排里程碑（审核日2025-11-12）', ['里程碑', '日期', '推导', '责任/输出'], [
    ('审核完成', fmt(AUDIT_DATE), '现场审核日', '审核组出具问题清单'),
    ('报告签发', fmt(REPORT_DATE), '审核后2个自然日', '质量评估报告与整改通知'),
    ('致命项临时遏制', fmt(add_calendar_days(AUDIT_DATE, 1)), '审核日+1个自然日', '停用未批准助剂并隔离库存'),
    ('致命项纠正计划', fmt(add_business_days(AUDIT_DATE, 3)), '审核日后3个工作日', '根因分析与纠正计划'),
    ('严重项临时遏制', fmt(add_calendar_days(AUDIT_DATE, 2)), '审核日+2个自然日', '夜班批次追溯与外包暂停'),
    ('严重项纠正计划', fmt(add_business_days(AUDIT_DATE, 5)), '审核日后5个工作日', '三项严重问题计划'),
    ('一般项纠正计划', fmt(add_business_days(AUDIT_DATE, 10)), '审核日后10个工作日', '七项一般问题计划'),
    ('致命项关闭证据', fmt(CLOSURE_DUE['致命']), '审核日+15个自然日', '致命项现场验证资料'),
    ('严重项关闭证据', fmt(CLOSURE_DUE['严重']), '审核日+30个自然日', '严重项100%关闭'),
    ('一般项关闭证据', fmt(CLOSURE_DUE['一般']), '审核日+60个自然日', '一般项书面验证'),
    ('观察项改善截止', fmt(CLOSURE_DUE['观察']), '审核日+90个自然日', '下次例行审核验证'),
    ('最早全维度现场复审', fmt(EARLIEST_REAUDIT), '致命/严重最晚关闭日+5个工作日', '复审准备与现场排期'),
], [24, 14, 36, 76])
ws = wb.create_sheet('证据与复审规则')
fill_sheet(ws, '整改证据与复审触发规则', ['规则', '要求'], [
    ('致命项证据', SEVERITY_RULES['致命']['evidence']),
    ('严重项证据', SEVERITY_RULES['严重']['evidence']),
    ('一般项证据', SEVERITY_RULES['一般']['evidence']),
    ('观察项证据', SEVERITY_RULES['观察']['evidence']),
    ('复审触发', '致命项关闭证据齐全+严重项100%关闭+D5复审得分≥80+综合分≥85且无新致命项'),
    ('复审方式', '致命项涉及化学品与婴童安全，必须全维度现场复审；不得仅做文件桌面评审'),
], [24, 120])
save(wb, ATT, '附件04_问题分级与整改期限台账.xlsx')

# ============ 附件05 准入决策边界判例与复审输入 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '供应商与拟供范围'
kv_sheet(ws, '供应商画像与拟供范围', [
    ('品牌方', BRAND),
    ('供应商', SUPPLIER),
    ('审核工厂', SITE),
    ('拟供范围', PRODUCT_SCOPE),
    ('首单试产规模', f'{PILOT_ORDER:,}件'),
    ('首年框架协议预测', f'{ANNUAL_PLAN:,}件'),
    ('首批大货原计划', fmt(FIRST_BULK_DATE)),
    ('现场审核日', fmt(AUDIT_DATE)),
    ('报告签发日', fmt(REPORT_DATE)),
    ('准入约束', '未完成准入决策前不得创建正式合格供应商状态，不得下达首批大货订单'),
])
ws = wb.create_sheet('综合评分输入')
fill_sheet(ws, '双层评分输入与综合分推导', ['层级', '得分', '综合权重', '贡献', '关键证据'], [
    ('体系文件审核', f'{DOC_SCORE:.2f}', '20%', f'{r2(DOC_SCORE * 0.20):.2f}', '文件项得分86/82/84/70/83，权重30/20/25/15/10'),
    ('现场审核', f'{SITE_SCORE:.2f}', '80%', f'{r2(SITE_SCORE * 0.80):.2f}', '维度得分88/82/73/83/68/84/84，权重12/14/18/16/16/14/10'),
    ('综合加权分', f'{COMPOSITE:.2f}', '100%', f'{COMPOSITE:.2f}', '0.20×82.00+0.80×79.50=80.00'),
], [18, 12, 12, 12, 100])
ws = wb.create_sheet('边界判例')
bc_rows = [(b['case'], b['desc'], f"{b['score']:.2f}", b['fatal'], b['severe'], b['rating'], b['decision'], b['rule_check'])
           for b in BOUNDARY_CASES]
fill_sheet(ws, '加权分压线与致命项一票否决边界判例',
           ['判例', '描述', '综合分', '致命项', '严重项', '评级', '准入决策', '规则校验'],
           bc_rows, [9, 54, 10, 9, 9, 8, 20, 76])
ws = wb.create_sheet('复审触发条件')
fill_sheet(ws, '复审触发条件与最早排期', ['触发项', '门槛', '当前状态/日期', '结论'], [
    ('致命项关闭证据', '100%关闭并现场验证', f"关闭期限{fmt(CLOSURE_DUE['致命'])}", '未满足前不得复审准入'),
    ('严重项关闭证据', '100%关闭', f"关闭期限{fmt(CLOSURE_DUE['严重'])}", '复审前置条件'),
    ('D5专项复审', 'D5得分≥80', '本次D5=68.00', '必须复核化学品仓和投入物清单'),
    ('综合复审分', '复审综合分≥85且致命项=0', '本次80.00且致命1项', '本次不予准入'),
    ('最早复审排期', '致命/严重最晚关闭日+5个工作日', fmt(EARLIEST_REAUDIT), '不得早于该日'),
    ('首批大货约束', '复审通过且评级≥B', f'原计划{fmt(FIRST_BULK_DATE)}', '未通过则切换备份供应商'),
], [24, 46, 34, 72])
ws = wb.create_sheet('准入决策输出')
fill_sheet(ws, '本次准入决策输出', ['判定项', '结果', '说明'], [
    ('分数线判定', f'{SCORE_ONLY_RATING}级分数线（{SCORE_ONLY_DECISION}）', '综合分80.00且严重项3项，若无致命项则刚达到B级下限'),
    ('一票否决判定', '触发', '致命项1项≥1，优先级高于分数'),
    ('最终评级', FINAL_RATING, 'D级'),
    ('准入决策', FINAL_DECISION, '本次不予准入；不得下达首批大货；整改复审通过后重新评级'),
    ('可保留动作', '整改观察', '允许供应商按倒排计划提交整改证据，但不等同于准入'),
], [20, 30, 100])
save(wb, ATT, '附件05_准入决策边界判例与复审输入.xlsx')

# ============ 交付物：质量体系评估与准入决策表 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '评估总览'
kv_sheet(ws, f'{BRAND} · {SUPPLIER}质量体系评估总览', [
    ('评估对象', f'{SUPPLIER}{SITE}；拟供范围：{PRODUCT_SCOPE}'),
    ('审核日期', fmt(AUDIT_DATE)),
    ('报告日期', fmt(REPORT_DATE)),
    ('文件审核得分', f'{DOC_SCORE:.2f}（权重20%，贡献{r2(DOC_SCORE * 0.20):.2f}）'),
    ('现场审核得分', f'{SITE_SCORE:.2f}（权重80%，贡献{r2(SITE_SCORE * 0.80):.2f}）'),
    ('综合加权分', f'{COMPOSITE:.2f}=0.20×{DOC_SCORE:.2f}+0.80×{SITE_SCORE:.2f}'),
    ('问题分布', f'致命{FATAL_COUNT}项、严重{SEVERE_COUNT}项、一般{GENERAL_COUNT}项、观察{OBS_COUNT}项，共{len(FINDINGS)}项'),
    ('分数线判定', f'{SCORE_ONLY_RATING}级分数线；80.00为B级下限，严重项3项等于B级上限'),
    ('最终评级', f'{FINAL_RATING}级；致命项1项触发一票否决'),
    ('准入决策', f'{FINAL_DECISION}；不得下达首批大货订单；完成整改并现场复审后重新评级'),
    ('最早复审排期', fmt(EARLIEST_REAUDIT)),
])
ws = wb.create_sheet('文件审核评分')
doc_rows2 = [(i['code'], i['name'], i['weight'], i['score'], i['weighted'], i['gap']) for i in DOC_ITEMS]
doc_rows2.append(('合计', '体系文件审核得分', 100, '', DOC_SCORE, '贡献=82.00×20%=16.40'))
fill_sheet(ws, '体系文件审核评分（ISO9001+婴童纺织品认证证据）',
           ['文件项', '名称', '权重%', '得分', '加权分', '主要缺口'], doc_rows2, [9, 38, 9, 9, 10, 90])
ws = wb.create_sheet('现场审核评分')
dim_rows2 = [(d['code'], d['name'], d['weight'], d['score'], d['weighted'],
              '；'.join(cp['checkpoint'] for cp in CHECKPOINTS if cp['dim'] == d['code'])) for d in SITE_DIMS]
dim_rows2.append(('合计', '现场审核得分', 100, '', SITE_SCORE, '贡献=79.50×80%=63.60'))
fill_sheet(ws, '现场审核七维度评分卡', ['维度', '名称', '权重%', '维度得分', '加权分', '检查点覆盖'],
           dim_rows2, [9, 36, 9, 11, 10, 105])
ws = wb.create_sheet('综合评级与准入决策')
fill_sheet(ws, '综合评级推导与准入决策', ['步骤', '计算/门槛', '结果', '解释'], [
    ('文件层贡献', f'{DOC_SCORE:.2f}×20%', f'{r2(DOC_SCORE * 0.20):.2f}', '体系文件审核'),
    ('现场层贡献', f'{SITE_SCORE:.2f}×80%', f'{r2(SITE_SCORE * 0.80):.2f}', '现场审核'),
    ('综合加权分', f'{r2(DOC_SCORE * 0.20):.2f}+{r2(SITE_SCORE * 0.80):.2f}', f'{COMPOSITE:.2f}', '保留两位小数'),
    ('分数线映射', '[80,90)且致命0且严重≤3', SCORE_ONLY_RATING, '严重项3项等于上限，80.00压线仍属B分数线'),
    ('一票否决', '致命项≥1', '触发', '实际致命项1项'),
    ('最终评级', '否决优先于分数', FINAL_RATING, 'D级'),
    ('准入决策', 'D级映射', FINAL_DECISION, '本次不予准入，整改复审后再议'),
], [18, 42, 20, 92])
ws = wb.create_sheet('问题分级整改台账')
finding_rows2 = []
for f in FINDINGS:
    finding_rows2.append((f['id'], f['severity'], f['dim'], f['title'],
                          fmt(f['containment_due']) if f['containment_due'] else '不适用',
                          fmt(f['plan_due']) if f['plan_due'] else '不适用', fmt(f['closure_due']),
                          f['owner'], f['requirement']))
fill_sheet(ws, '问题分级整改台账（16项）',
           ['问题ID', '级别', '维度', '问题标题', '遏制期限', '计划期限', '关闭期限', '责任方', '整改要求'],
           finding_rows2, [9, 8, 8, 36, 14, 14, 14, 24, 84])
ws = wb.create_sheet('复审倒排与触发条件')
fill_sheet(ws, '复审倒排与触发条件', ['里程碑/触发项', '日期/门槛', '推导或状态', '通过条件'], [
    ('致命项关闭证据', fmt(CLOSURE_DUE['致命']), '审核日+15个自然日', '关闭证据齐全且现场验证'),
    ('严重项关闭证据', fmt(CLOSURE_DUE['严重']), '审核日+30个自然日', '3项严重问题100%关闭'),
    ('一般项关闭证据', fmt(CLOSURE_DUE['一般']), '审核日+60个自然日', '关闭率原则上≥90%'),
    ('观察项改善截止', fmt(CLOSURE_DUE['观察']), '审核日+90个自然日', '下次例行审核验证'),
    ('最早全维度现场复审', fmt(EARLIEST_REAUDIT), '致命/严重最晚关闭日+5个工作日', '完成复审准备'),
    ('D5专项复审门槛', '≥80.00', '本次D5=68.00', '化学品与婴童安全专项必须达标'),
    ('复审综合分门槛', '≥85.00且致命项=0', '本次80.00且致命1项', '达到后才可重新映射B级或以上'),
    ('首批大货约束', fmt(FIRST_BULK_DATE), '原计划日期', '复审通过且评级≥B前不得下达'),
], [26, 24, 48, 78])
ws = wb.create_sheet('边界判例与口径复核')
bc_rows2 = [(b['case'], b['desc'], f"{b['score']:.2f}", b['fatal'], b['severe'], b['rating'], b['decision'], b['rule_check'])
            for b in BOUNDARY_CASES]
bc_rows2.append(('CHK', '本表关键勾稽', '80.00', FATAL_COUNT, SEVERE_COUNT, FINAL_RATING, FINAL_DECISION,
                 '82.00×20%+79.50×80%=80.00；1/3/7/5合计16；边界判定与规则一致'))
fill_sheet(ws, '边界判例与口径复核', ['判例', '描述', '综合分', '致命项', '严重项', '评级', '准入决策', '规则校验'],
           bc_rows2, [9, 54, 10, 9, 9, 8, 20, 82])
save(wb, DEL, '云棉服饰婴童纺织品质量体系评估与准入决策表.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('scenario', OrderedDict([
        ('brand', BRAND), ('supplier', SUPPLIER), ('site', SITE), ('product_scope', PRODUCT_SCOPE),
        ('audit_date', fmt(AUDIT_DATE)), ('report_date', fmt(REPORT_DATE)),
        ('pilot_order_units', PILOT_ORDER), ('annual_plan_units', ANNUAL_PLAN),
        ('first_bulk_date', fmt(FIRST_BULK_DATE)),
    ])),
    ('scoring', OrderedDict([
        ('layer_weights', {'document': LAYER_WEIGHTS['体系文件审核'], 'onsite': LAYER_WEIGHTS['现场审核']}),
        ('document_score', DOC_SCORE),
        ('document_contribution', r2(DOC_SCORE * LAYER_WEIGHTS['体系文件审核'])),
        ('document_items', {i['code']: {'name': i['name'], 'weight': i['weight'], 'score': i['score'], 'weighted': i['weighted']} for i in DOC_ITEMS}),
        ('onsite_score', SITE_SCORE),
        ('onsite_contribution', r2(SITE_SCORE * LAYER_WEIGHTS['现场审核'])),
        ('site_dimensions', {d['code']: {'name': d['name'], 'weight': d['weight'], 'score': d['score'], 'weighted': d['weighted']} for d in SITE_DIMS}),
        ('composite_score', COMPOSITE),
        ('formula', f'0.20×{DOC_SCORE:.2f}+0.80×{SITE_SCORE:.2f}={COMPOSITE:.2f}'),
    ])),
    ('document_evidence', OrderedDict([
        ('required', sum(v['required'] for v in DOC_COUNTS.values())),
        ('complete', sum(v['complete'] for v in DOC_COUNTS.values())),
        ('partial', sum(v['partial'] for v in DOC_COUNTS.values())),
        ('missing', sum(v['missing'] for v in DOC_COUNTS.values())),
        ('complete_rate_pct', pct1(33, 46)),
        ('by_item', DOC_COUNTS),
    ])),
    ('certificates', OrderedDict([
        ('count', len(CERTS)),
        ('expired_count', sum(1 for c in CERTS if c['status'] == '已过期')),
        ('gots_days_remaining', CERTS[1]['days_remaining']),
        ('oeko_tex_days_remaining', CERTS[2]['days_remaining']),
        ('iso9001_days_remaining', CERTS[0]['days_remaining']),
    ])),
    ('checkpoints', OrderedDict([
        ('count', len(CHECKPOINTS)),
        ('per_dimension', len(CHECKPOINTS) // len(SITE_DIMS)),
        ('weights', CP_WEIGHTS),
        ('dimension_scores', {d['code']: d['score'] for d in SITE_DIMS}),
    ])),
    ('findings', OrderedDict([
        ('total', len(FINDINGS)),
        ('fatal', FATAL_COUNT), ('severe', SEVERE_COUNT), ('general', GENERAL_COUNT), ('observation', OBS_COUNT),
        ('ids_by_severity', {sev: [f['id'] for f in FINDINGS if f['severity'] == sev] for sev in SEVERITY_RULES}),
        ('closure_due', {sev: fmt(d) for sev, d in CLOSURE_DUE.items()}),
        ('fatal_plan_due', fmt(add_business_days(AUDIT_DATE, 3))),
        ('severe_plan_due', fmt(add_business_days(AUDIT_DATE, 5))),
        ('general_plan_due', fmt(add_business_days(AUDIT_DATE, 10))),
    ])),
    ('rating', OrderedDict([
        ('score_only_rating', SCORE_ONLY_RATING), ('score_only_decision', SCORE_ONLY_DECISION),
        ('final_rating', FINAL_RATING), ('final_decision', FINAL_DECISION),
        ('fatal_veto_triggered', FATAL_COUNT >= 1),
        ('boundary_cases', BOUNDARY_CASES),
    ])),
    ('timeline', OrderedDict([
        ('fatal_containment_due', fmt(add_calendar_days(AUDIT_DATE, 1))),
        ('severe_containment_due', fmt(add_calendar_days(AUDIT_DATE, 2))),
        ('earliest_reaudit_date', fmt(EARLIEST_REAUDIT)),
        ('reaudit_d5_min_score', 80.0), ('reaudit_composite_min_score', 85.0),
    ])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; composite', COMPOSITE, 'rating', FINAL_RATING, 'findings', len(FINDINGS))
