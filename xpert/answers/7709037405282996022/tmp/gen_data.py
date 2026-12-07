#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037405282996022 记录供应商准入结论（P1 meta_hit=true）
# 场景：棉朵BloomBaby纸尿裤SAP芯体新供应商首次准入评审会结论；条件通过+整改条款+复核倒排。
# 全部关键数字由本脚本重算并断言：五维加权分、票决比例、产能覆盖率、试单上限、倒排日期。

import calendar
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

TID = '7709037405282996022'
SUPPLIER = '杭州澄芯高分子材料有限公司'
CAND_ID = 'NC-SAP-003'
BATCH = 'ONB-SAP-2026-01'
PRODUCT = '纸尿裤SAP芯体材料（适配NB-DB01日用/夜用/拉拉裤）'
MEETING_DATE = date(2025, 12, 18)
D0 = date(2025, 12, 19)  # 评审结论登记暨整改通知日
MAJOR_DUE = D0 + timedelta(days=15)
EVIDENCE_DUE = D0 + timedelta(days=21)
REVIEW_DATE = D0 + timedelta(days=28)
FINAL_DEADLINE = D0 + timedelta(days=30)


def add_months(d, months):
    idx = d.month - 1 + months
    year = d.year + idx // 12
    month = idx % 12 + 1
    day = min(d.day, calendar.monthrange(year, month)[1])
    return date(year, month, day)


ACTIVATION_VALID_UNTIL = add_months(FINAL_DEADLINE, 6) - timedelta(days=1)

DIM_WEIGHTS = OrderedDict([
    ('资质合规', 0.20),
    ('质量体系', 0.25),
    ('技术样品', 0.25),
    ('交付产能', 0.15),
    ('商务财务', 0.15),
])
PASS_SCORE = 90.0
COND_MIN_SCORE = 75.0
SUPPORT_MIN_RATIO = 2 / 3
REJECT_BLOCK_RATIO = 1 / 3
QUORUM_MIN = 8
COMMITTEE_SIZE = 9
COVER_TARGET = 1.20
COVER_MIN = 1.00
TRIAL_CAP_PCT = 0.30

ANNUAL_CAPACITY_T = 1600.0
UTILIZATION_CAP = 0.80
PEAK_DEMAND_T = 78.0
EXTERNAL_LOAD_T = 24.0
EFFECTIVE_MONTHLY_T = ANNUAL_CAPACITY_T / 12 * UTILIZATION_CAP
AVAILABLE_T = EFFECTIVE_MONTHLY_T - EXTERNAL_LOAD_T
COVERAGE = AVAILABLE_T / PEAK_DEMAND_T
TRIAL_CAP_T = round(PEAK_DEMAND_T * TRIAL_CAP_PCT, 1)

# 附件02：资质合规证据。score_weight 为维度内百分权重。
QUAL_ITEMS = [
    dict(id='QZ-01', item='营业执照与经营范围', evidence='统一社会信用代码/经营范围含高分子吸水树脂制造；主体与开票信息一致',
         expiry='长期', weight=20, score=95, status='通过', veto_link='V-01'),
    dict(id='QZ-02', item='生产许可与环评批复双证勾稽', evidence='生产许可证SC-ZJ-2024-118有效期至2027-09-30；环评批复杭环审[2023]76号；地址/主体一致',
         expiry='2027-09-30', weight=25, score=90, status='通过', veto_link='V-01'),
    dict(id='QZ-03', item='体系证书有效期联动', evidence=f'ISO9001有效至2026-08-20；ISO14001有效至2026-01-15，早于复核会{REVIEW_DATE.isoformat()}',
         expiry='2026-01-15', weight=15, score=85, status='有条件', veto_link='RC-04'),
    dict(id='QZ-04', item='第三方检测报告与批次勾稽', evidence='报告TR-SAP-2511-07覆盖试产批SAP-2511-A/B；残留丙烯酸单体612mg/kg≤800；荧光增白剂阴性；微生物合格',
         expiry='2026-11-11', weight=25, score=82, status='通过', veto_link='V-02'),
    dict(id='QZ-05', item='合规声明与外部风险名单', evidence='近24个月无重大质量事故/监管处罚；经营异常/失信/重大税收违法名单交叉核验均为0命中',
         expiry='核验日2025-12-18', weight=15, score=90, status='通过', veto_link='V-03'),
]

VETO_ITEMS = [
    ('V-01', '生产许可/环评批复缺失、失效或主体不一致', 'QZ-02', '未触发',
     '生产许可证有效至2027-09-30，环评批复主体与地址一致'),
    ('V-02', '安全否决指标超标或检测报告造假', 'QZ-04', '未触发',
     '残留丙烯酸单体612mg/kg≤800；荧光增白剂阴性；微生物指标合格；报告批次与试产批一致'),
    ('V-03', '近24个月重大质量事故或监管处罚未闭环', 'QZ-05', '未触发',
     '外部风险名单0命中，无未闭环处罚'),
    ('V-04', '伪造准入材料或未申报利益冲突', '附件05委员声明+供应商承诺', '未触发',
     '9名委员均完成利益冲突声明；材料抽查未发现伪造'),
    ('V-05', '产能/工艺与申报严重不符，低于最低安全供给线', 'CP-01', '未触发',
     f'可供给覆盖率{COVERAGE*100:.1f}%≥100%最低线；但低于120%目标线，转入整改条款RC-05'),
]

DOC_ITEMS = [
    ('QD-01', '质量手册与变更控制', 20, 86, '变更控制含客户通知节点，但模板缺客户专用条款'),
    ('QD-02', '原材料批次追溯制度', 20, 88, '制度覆盖树脂/无纺布/热熔胶三级批号'),
    ('QD-03', '过程检验与首件确认', 20, 84, '首件记录有2批缺班次签认'),
    ('QD-04', '不合格品隔离与处置', 20, 82, '隔离区标识完整，处置审批链需补强'),
    ('QD-05', '记录保存与数据完整性', 20, 80, '纸质记录保存5年，电子备份策略不完整'),
]
ONSITE_ITEMS = [
    ('QA-01', '生产现场与洁净管理', 20, 78, '车间压差与人员更衣流程基本符合'),
    ('QA-02', '设备维护与计量校准', 20, 76, '2台在线水分仪校准证书过期12天'),
    ('QA-03', '实验室检测能力', 20, 84, '吸收速度/保液量/回渗量设备齐全'),
    ('QA-04', '仓储批次隔离', 20, 82, 'FIFO执行有3托标签方向不一致'),
    ('QA-05', 'EHS与污水在线监测', 20, 75, '11月污水在线监测比对报告缺失'),
]
DOC_SCORE = sum(w * s for _, _, w, s, _ in DOC_ITEMS) / 100
ONSITE_SCORE = sum(w * s for _, _, w, s, _ in ONSITE_ITEMS) / 100
QUALITY_SCORE = round(DOC_SCORE * 0.40 + ONSITE_SCORE * 0.60, 2)

ISSUES = [
    ('QI-01', '重大', 'QA-02', '2台在线水分仪校准证书过期12天', 'RC-01'),
    ('QI-02', '重大', 'QD-02/QA-04', '批次追溯演练5.0小时，超过≤2小时目标', 'RC-02'),
    ('QI-03', '重大', 'QA-05', '11月污水在线监测比对报告缺失', 'RC-03'),
    ('QI-04', '一般', 'QD-03', '2批首件检验记录缺班次签认', 'RC-06'),
    ('QI-05', '一般', 'QA-04', '3托原材料FIFO标签方向不一致', 'RC-06'),
    ('QI-06', '一般', 'QD-05', '留样室温度记录缺1天', 'RC-06'),
    ('QI-07', '一般', 'QD-01', '变更通知模板缺客户专用条款', 'RC-06'),
    ('QI-08', '一般', 'QA-01', '2名新操作员复训记录缺考核签名', 'RC-06'),
]

TECH_ITEMS = [
    ('TS-01', '吸收速度', '≤20秒', '17.8秒', 20, 88, '通过'),
    ('TS-02', '保液量', '≥28g/g', '31.2g/g', 25, 90, '通过'),
    ('TS-03', '回渗量', '≤0.8g', '0.62g', 20, 86, '通过'),
    ('TS-04', '残留丙烯酸单体', '≤800mg/kg', '612mg/kg', 20, 82, '通过（安全关键项）'),
    ('TS-05', '批次一致性CV', '≤5.0%', '3.4%', 15, 84, '通过'),
]
TECH_SCORE = sum(w * s for _, _, _, _, w, s, _ in TECH_ITEMS) / 100

CAPACITY_ITEMS = [
    ('CP-01', '可供给覆盖率', '≥120%目标（首月安全库存可计入缓冲）；<100%触发V-05', f'{COVERAGE*100:.1f}%', 35, 70, '有条件'),
    ('CP-02', '线速稳定性', '过程能力Cpk≥1.33', 'Cpk=1.33', 20, 82, '通过'),
    ('CP-03', '标准交付周期', '≤14天', '12天', 20, 80, '通过'),
    ('CP-04', '备份产线恢复', '≤48小时', '72小时', 15, 75, '有条件'),
    ('CP-05', '仓储与物流保障', '安全库存库位≥600吨', '可用库位800吨', 10, 85, '通过'),
]
CAPACITY_SCORE = sum(w * s for _, _, _, _, w, s, _ in CAPACITY_ITEMS) / 100

FIN_ITEMS = [
    ('CF-01', '报价竞争力', '≤基准价15,200元/吨', '14,800元/吨，低2.6%', 35, 80, '通过'),
    ('CF-02', '账期与交付条款', '账期≥45天且支持分批交付', '60天账期；支持杭州仓分批交付', 20, 85, '通过'),
    ('CF-03', '财务三表勾稽', '流动比率≥1.2且资产负债率≤65%', '流动比率1.36；资产负债率58%；经营现金流为正', 20, 78, '通过'),
    ('CF-04', '外部风险名单交叉', '经营异常/失信/重大税收违法=0命中', '0命中', 15, 90, '通过'),
    ('CF-05', '质量保证金接受度', '接受合同额5%质量保证金', '首轮仅确认3%，须复核前签署5%补充条款', 10, 70, '有条件'),
]
FIN_SCORE = sum(w * s for _, _, _, _, w, s, _ in FIN_ITEMS) / 100
D1_SCORE = sum(x['weight'] * x['score'] for x in QUAL_ITEMS) / 100
DIMENSIONS = OrderedDict([
    ('资质合规', round(D1_SCORE, 2)),
    ('质量体系', round(QUALITY_SCORE, 2)),
    ('技术样品', round(TECH_SCORE, 2)),
    ('交付产能', round(CAPACITY_SCORE, 2)),
    ('商务财务', round(FIN_SCORE, 2)),
])
WEIGHTED_TOTAL = round(sum(DIMENSIONS[k] * DIM_WEIGHTS[k] for k in DIM_WEIGHTS), 2)

VOTES = [
    ('M01', '供应链经理', '出席', '无冲突', '条件通过', '产能缓冲不足，须先补双线排产'),
    ('M02', '品类采购负责人', '出席', '无冲突', '通过', '价格与账期满足年货节备货窗口'),
    ('M03', '供应商质量工程师', '出席', '无冲突', '条件通过', '校准与追溯演练须15天内闭环'),
    ('M04', '质量经理', '出席', '无冲突', '条件通过', '一般问题5项须复核前提交证据'),
    ('M05', '研发经理', '出席', '无冲突', '条件通过', '样品性能达标，批次一致性可接受'),
    ('M06', '财务经理', '出席', '无冲突', '条件通过', '财务风险可控，但质保金条款须补足'),
    ('M07', '法务合规专员', '出席', '无冲突', '条件通过', '未见一票否决项；证书续期须写入条件'),
    ('M08', 'EHS经理', '出席', '无冲突', '不通过', '污水在线监测比对缺月，倾向复核后再议'),
    ('M09', '计划经理', '出席', '无冲突', '弃权', '旺季负荷模型证据不足，无法形成判断'),
]

RECTIFICATIONS = [
    dict(id='RC-01', severity='重大', source='QI-01', clause='完成2台在线水分仪及关联计量器具复校，上传校准证书与台账截图',
         owner='供应商质量负责人', verifier='棉朵SQE', due=MAJOR_DUE, evidence='校准证书/台账/照片'),
    dict(id='RC-02', severity='重大', source='QI-02', clause='完成批号扫码链路改造并重跑追溯演练，单次演练≤2小时',
         owner='供应商生产负责人', verifier='棉朵SQE+研发', due=MAJOR_DUE, evidence='追溯演练记录/系统截图'),
    dict(id='RC-03', severity='重大', source='QI-03', clause='补齐2025年11月与12月污水在线监测比对报告及设备校准记录',
         owner='供应商EHS负责人', verifier='棉朵EHS经理', due=MAJOR_DUE, evidence='比对报告/校准记录'),
    dict(id='RC-04', severity='证书联动', source='QZ-03', clause='ISO14001证书2026-01-15到期，须提交续证或认证机构阶段审核通过证明',
         owner='供应商体系负责人', verifier='法务合规专员', due=EVIDENCE_DUE, evidence='续证证书/认证机构证明'),
    dict(id='RC-05', severity='产能条件', source='CP-01/CP-04', clause='提交双线排产、20吨安全库存与备份产线48小时恢复方案，证明旺季峰值月可供给覆盖率≥120%（首月安全库存可计入缓冲）',
         owner='供应商计划负责人', verifier='供应链经理', due=EVIDENCE_DUE, evidence='排产表/安全库存承诺/恢复演练方案'),
    dict(id='RC-06', severity='一般问题包', source='QI-04~QI-08', clause='闭环5项一般问题：首件签认、FIFO标签、留样温度记录、变更通知模板、复训签名',
         owner='供应商质量负责人', verifier='棉朵质量经理', due=EVIDENCE_DUE, evidence='整改照片/记录/模板'),
    dict(id='RC-07', severity='商务条款', source='CF-05', clause='签署合同额5%质量保证金补充条款，未签署不得切换为条件准入-试单',
         owner='供应商商务负责人', verifier='法务合规专员+财务经理', due=REVIEW_DATE, evidence='合同补充条款'),
]

RULES = [
    ('RA-01', '评审对象', '仅适用于新供应商首次准入；不适用年度复评或退出程序。本题对象=纸尿裤SAP芯体材料候选供应商。', '首次准入'),
    ('RA-02', '会议有效性', f'评审委员会{COMMITTEE_SIZE}人；出席人数≥{QUORUM_MIN}人会议有效；弃权计入出席但不计入有效票分母。', f'≥{QUORUM_MIN}/{COMMITTEE_SIZE}'),
    ('RA-03', '五维加权分', '总分=资质合规20%+质量体系25%+技术样品25%+交付产能15%+商务财务15%；各维度内部按附件列示权重加权。', '保留2位小数'),
    ('RA-04', '一票否决优先', '任一V项判定触发即结论=不通过，不再使用票数或加权分覆盖。', 'V-01~V-05'),
    ('RA-05', '无条件通过', '无否决项且无重大问题，总分≥90，且通过+条件通过票≥2/3有效票。', '≥90'),
    ('RA-06', '条件通过', '无否决项且无致命问题，75≤总分<90；通过+条件通过票≥2/3有效票；不通过票<1/3有效票。', '75~89.99'),
    ('RA-07', '不通过', '总分<75，或任一一票否决项触发，或存在致命问题，或不通过票≥1/3有效票。', '硬阻断'),
    ('RA-08', '整改倒排', 'D0=结论登记暨整改通知日；重大问题D+15；证书/产能/一般问题D+21；复核会D+28；系统状态切换D+30。日期均按日历日推导。', 'D+15/21/28/30'),
    ('RA-09', '复核联动', '复核会须逐项验收RC条款；全部闭环且不通过票<1/3方可切换为「条件准入-试单」；条件准入有效期=激活日+6个月-1天；任一重大项未闭环或ISO14001续证失败则转「暂缓准入」并冷却6个月。', '复核联动'),
    ('RA-10', '试单限制', '条件准入-试单阶段首月采购量≤峰值月需求30%，且不得作为唯一供应源；试单批次须100%来料检验。', '≤30%'),
    ('RA-11', '输出要求', '交付xlsx须含结论登记、否决项判定链、票数与加权评分明细、整改条款倒排、复核联动、口径说明六个工作表；审批单号规则=APV-SAP-评审年份-三位候选序号，NC-SAP-003在2026批次登记为APV-SAP-2026-003。', '六表+单号规则'),
]


def fmt_date(d):
    return d.isoformat()


def vote_stats():
    cnt = Counter(v[4] for v in VOTES)
    valid = cnt['通过'] + cnt['条件通过'] + cnt['不通过']
    support = cnt['通过'] + cnt['条件通过']
    return {
        'count': cnt,
        'attendance': sum(1 for v in VOTES if v[2] == '出席'),
        'valid': valid,
        'support': support,
        'support_ratio': support / valid,
        'reject_ratio': cnt['不通过'] / valid,
        'quorum_ok': sum(1 for v in VOTES if v[2] == '出席') >= QUORUM_MIN,
    }


def conclusion(vs):
    veto_hit = any(v[3] == '触发' for v in VETO_ITEMS)
    critical_n = sum(1 for x in ISSUES if x[1] == '致命')
    major_n = sum(1 for x in ISSUES if x[1] == '重大')
    if veto_hit or critical_n or WEIGHTED_TOTAL < COND_MIN_SCORE or vs['reject_ratio'] >= REJECT_BLOCK_RATIO:
        return '不通过'
    if WEIGHTED_TOTAL >= PASS_SCORE and major_n == 0 and vs['support_ratio'] >= SUPPORT_MIN_RATIO:
        return '通过'
    if COND_MIN_SCORE <= WEIGHTED_TOTAL < PASS_SCORE and vs['support_ratio'] >= SUPPORT_MIN_RATIO:
        return '条件通过'
    return '暂缓'


def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def build_attachment1():
    wb, ws = new_book()
    ws.title = '评审规则'
    write_table(ws, '棉朵BloomBaby · SAP芯体新供应商首次准入 · 附件01 评审规则与结论口径（RA-01~11）',
                ['规则编号', '规则名称', '判定口径', '阈值/输出'], RULES, [10, 18, 100, 20])
    ws = wb.create_sheet('结论状态机')
    rows = [
        ('审核中', '评审会召开前的台账状态', '资质/质量/技术/产能/商务证据已收集，未形成结论'),
        ('条件通过', '本次评审会建议结论', '须完成RC-01~RC-07并通过D+28复核会'),
        ('条件准入-试单', '复核通过后状态', '首月采购≤峰值月需求30%；不得单一供源；试单批100%来料检验'),
        ('暂缓准入', '复核失败状态', '重大项未闭环/证书续证失败/复核不通过票≥1/3；冷却6个月'),
        ('不通过', '评审会硬阻断', '任一V项触发/总分<75/致命问题/不通过票≥1/3'),
    ]
    write_table(ws, '准入结论状态机（首次准入口径，与年度复评/退出程序无关）',
                ['状态', '进入条件', '后续动作'], rows, [18, 42, 76])
    save_wb(wb, os.path.join(ATT, '附件01_准入评审规则与结论口径.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '资质核验清单'
    rows = [(x['id'], x['item'], x['evidence'], x['expiry'], x['weight'], x['score'], x['status'], x['veto_link']) for x in QUAL_ITEMS]
    write_table(ws, '棉朵BloomBaby · SAP芯体新供应商 · 附件02 资质核验与有效期联动',
                ['证据编号', '核验项', '证据与勾稽', '有效期/核验日', '维度内权重%', '得分', '状态', '联动项'],
                rows, [10, 24, 76, 18, 12, 9, 10, 12])
    ws = wb.create_sheet('一票否决证据')
    rows = [(v[0], v[1], v[2], v[3], v[4], '触发则不通过且票决/分数不得覆盖' if v[3] == '触发' else '未触发，继续进入评分与票决')
             for v in VETO_ITEMS]
    write_table(ws, '一票否决项判定链（证据→交叉核验→结论）',
                ['否决项', '判定标准', '证据来源', '判定', '核验事实', '后续处理'],
                rows, [10, 42, 22, 10, 72, 38])
    save_wb(wb, os.path.join(ATT, '附件02_资质核验与一票否决证据.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '体系文件评分'
    write_table(ws, '棉朵BloomBaby · SAP芯体新供应商 · 附件03 体系文件评分（占质量体系40%）',
                ['编号', '审核项', '权重%', '得分', '发现'], DOC_ITEMS, [10, 28, 10, 9, 78])
    ws = wb.create_sheet('现场审核评分')
    write_table(ws, '现场审核评分（占质量体系60%）',
                ['编号', '审核项', '权重%', '得分', '发现'], ONSITE_ITEMS, [10, 28, 10, 9, 78])
    ws = wb.create_sheet('问题分级清单')
    rows = [(x[0], x[1], x[2], x[3], x[4],
             '重大问题D+15闭环' if x[1] == '重大' else '一般问题包D+21闭环') for x in ISSUES]
    critical_n = sum(1 for x in ISSUES if x[1] == '致命')
    major_n = sum(1 for x in ISSUES if x[1] == '重大')
    minor_n = sum(1 for x in ISSUES if x[1] == '一般')
    write_table(ws, f'现场与文件问题分级清单（{critical_n}项致命/{major_n}项重大/{minor_n}项一般）',
                ['问题编号', '分级', '来源', '事实描述', '整改条款', '时限规则'], rows,
                [10, 10, 15, 76, 12, 24])
    save_wb(wb, os.path.join(ATT, '附件03_质量体系双层审核与问题分级.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '技术样品检测'
    write_table(ws, '棉朵BloomBaby · SAP芯体新供应商 · 附件04 技术样品检测（权重合计100%）',
                ['编号', '检测项', '准入标准', '实测值', '权重%', '得分', '结论'], TECH_ITEMS,
                [10, 22, 20, 18, 10, 9, 18])
    ws = wb.create_sheet('产能交付测算')
    rows = [(x[0], x[1], x[2], x[3], x[4], x[5], x[6]) for x in CAPACITY_ITEMS]
    write_table(ws, f'产能交付测算（有效月产能=年产能{ANNUAL_CAPACITY_T:.0f}吨÷12×{UTILIZATION_CAP:.0%}；可供给=有效月产能-外部承诺{EXTERNAL_LOAD_T:.0f}吨）',
                ['编号', '项目', '标准', '实测/测算', '权重%', '得分', '结论'], rows,
                [10, 22, 28, 24, 10, 9, 12])
    ws = wb.create_sheet('商务财务核验')
    rows = [(x[0], x[1], x[2], x[3], x[4], x[5], x[6]) for x in FIN_ITEMS]
    write_table(ws, '商务财务核验（报价/账期/三表/外部名单/质保金）',
                ['编号', '项目', '标准', '实测/核验', '权重%', '得分', '结论'], rows,
                [10, 22, 34, 46, 10, 9, 12])
    ws = wb.create_sheet('关键推导')
    rows = [
        ('有效月产能', f'{ANNUAL_CAPACITY_T:.0f}÷12×{UTILIZATION_CAP:.0%}', f'{EFFECTIVE_MONTHLY_T:.2f}吨/月'),
        ('可供给量', f'{EFFECTIVE_MONTHLY_T:.2f}-{EXTERNAL_LOAD_T:.0f}', f'{AVAILABLE_T:.2f}吨/月'),
        ('覆盖率', f'{AVAILABLE_T:.2f}÷{PEAK_DEMAND_T:.0f}', f'{COVERAGE*100:.1f}%（目标≥120%，最低≥100%）'),
        ('试单上限', f'{PEAK_DEMAND_T:.0f}×{TRIAL_CAP_PCT:.0%}', f'{TRIAL_CAP_T:.1f}吨/首月'),
    ]
    write_table(ws, '关键推导（程序重算口径）', ['指标', '公式', '结果'], rows, [18, 34, 42])
    save_wb(wb, os.path.join(ATT, '附件04_技术产能商务财务评审数据.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '委员票决'
    write_table(ws, '棉朵BloomBaby · SAP芯体新供应商首次准入评审会 · 附件05 委员票决（2025-12-18）',
                ['委员编号', '角色', '出席状态', '利益冲突声明', '票决', '理由'], VOTES,
                [10, 20, 10, 14, 12, 66])
    ws = wb.create_sheet('整改建议底稿')
    rows = [(x['id'], x['severity'], x['source'], x['clause'], x['owner'], x['verifier'],
             f"D+{(x['due'] - D0).days}", fmt_date(x['due']), x['evidence']) for x in RECTIFICATIONS]
    write_table(ws, '整改建议底稿（评审会提交版；到期日由D0按日历日推导）',
                ['条款编号', '性质', '来源', '整改条款', '供应商责任方', '棉朵复核方', '倒排', '到期日', '验收证据'],
                rows, [10, 12, 14, 82, 20, 20, 9, 13, 34])
    ws = wb.create_sheet('会议事实')
    rows = [
        ('会议日期', fmt_date(MEETING_DATE)),
        ('登记/通知日D0', fmt_date(D0)),
        ('评审批次', BATCH),
        ('候选供应商', f'{CAND_ID} {SUPPLIER}'),
        ('标的', PRODUCT),
        ('会议性质', '新供应商首次准入评审；不是年度复评，不涉及退出程序'),
        ('台账当前状态', '审核中（评审会前）'),
        ('弃权口径', 'M09弃权计入出席，不计入有效票分母'),
    ]
    write_table(ws, '评审会议事实', ['项目', '内容'], rows, [22, 100])
    save_wb(wb, os.path.join(ATT, '附件05_评审会票决与整改建议底稿.xlsx'))


def build_deliverable(vs, final_conclusion):
    wb, ws = new_book()
    ws.title = '结论登记'
    rows = [
        ('登记单号', 'APV-SAP-2026-003'),
        ('评审批次', BATCH),
        ('候选供应商', f'{CAND_ID} {SUPPLIER}'),
        ('标的', PRODUCT),
        ('评审会日期', fmt_date(MEETING_DATE)),
        ('结论登记日D0', fmt_date(D0)),
        ('会议有效性', f"出席{vs['attendance']}/{COMMITTEE_SIZE}≥{QUORUM_MIN}，会议有效"),
        ('票决分布', f"通过{vs['count']['通过']}票/条件通过{vs['count']['条件通过']}票/不通过{vs['count']['不通过']}票/弃权{vs['count']['弃权']}票；有效票={vs['valid']}"),
        ('支持率', f"{vs['support']}/{vs['valid']}={vs['support_ratio']*100:.1f}%≥66.7%"),
        ('反对率', f"{vs['count']['不通过']}/{vs['valid']}={vs['reject_ratio']*100:.1f}%<33.3%"),
        ('加权总分', f'{WEIGHTED_TOTAL:.2f}分（75~89.99为条件通过带）'),
        ('一票否决', 'V-01~V-05全部未触发'),
        ('评审结论', final_conclusion),
        ('限制条款', f'首月试单≤{TRIAL_CAP_T:.1f}吨（峰值月需求{PEAK_DEMAND_T:.0f}吨×{TRIAL_CAP_PCT:.0%}）；不得单一供源；试单批100%来料检验'),
        ('复核节点', f'D+15={fmt_date(MAJOR_DUE)}；D+21={fmt_date(EVIDENCE_DUE)}；D+28复核会={fmt_date(REVIEW_DATE)}；D+30状态切换={fmt_date(FINAL_DEADLINE)}'),
        ('准入有效期', f'复核通过并于{fmt_date(FINAL_DEADLINE)}激活后，条件准入有效期至{fmt_date(ACTIVATION_VALID_UNTIL)}'),
    ]
    write_table(ws, '棉朵BloomBaby · SAP芯体新供应商首次准入 · Sheet1 结论登记',
                ['登记字段', '登记内容'], rows, [22, 110])

    ws = wb.create_sheet('否决项判定链')
    rows = [(v[0], v[1], v[2], v[3], v[4], '未触发→继续评分与票决') for v in VETO_ITEMS]
    write_table(ws, 'Sheet2 一票否决项判定链', ['否决项', '判定标准', '证据来源', '判定', '核验事实', '链路结论'],
                rows, [10, 42, 22, 10, 74, 30])

    ws = wb.create_sheet('票数与加权评分明细')
    rows = []
    for k in DIMENSIONS:
        rows.append((k, f'{DIM_WEIGHTS[k]*100:.0f}%', f'{DIMENSIONS[k]:.2f}', f'{DIMENSIONS[k] * DIM_WEIGHTS[k]:.4f}'))
    rows.append(('合计', '100%', '', f'{WEIGHTED_TOTAL:.2f}'))
    rows.append(('票决', f"有效票{vs['valid']}",
                 f"通过{vs['count']['通过']}/条件通过{vs['count']['条件通过']}/不通过{vs['count']['不通过']}/弃权{vs['count']['弃权']}",
                 f"支持率{vs['support_ratio']*100:.1f}%；反对率{vs['reject_ratio']*100:.1f}%"))
    write_table(ws, 'Sheet3 票数与加权评分明细', ['维度/项目', '权重或分母', '得分/票分布', '加权贡献/比例'],
                rows, [20, 18, 42, 32])

    ws = wb.create_sheet('整改条款倒排')
    rows = []
    for x in RECTIFICATIONS:
        rows.append((x['id'], x['severity'], x['source'], x['clause'], x['owner'], x['verifier'],
                     f"D+{(x['due'] - D0).days}", fmt_date(x['due']), x['evidence']))
    write_table(ws, 'Sheet4 整改条款与倒排（D0=2025-12-19，日历日）',
                ['条款编号', '性质', '来源', '整改条款', '供应商责任方', '棉朵复核方', '倒排', '到期日', '验收证据'],
                rows, [10, 12, 14, 82, 20, 20, 9, 13, 34])

    ws = wb.create_sheet('复核联动')
    rows = [
        ('D0', fmt_date(D0), '登记结论并发出整改通知', 'RC-01~RC-07启动'),
        ('D+15', fmt_date(MAJOR_DUE), '重大项材料截止', 'RC-01/02/03未齐→复核会直接判暂缓准入'),
        ('D+21', fmt_date(EVIDENCE_DUE), '证书/产能/一般问题材料截止', 'RC-04/05/06未齐→不得进入试单'),
        ('D+28', fmt_date(REVIEW_DATE), '复核会逐项验收并投票', '全部闭环且不通过票<1/3→条件准入-试单'),
        ('D+30', fmt_date(FINAL_DEADLINE), '系统状态切换日', '复核通过则当日激活；未激活视为暂缓准入并冷却6个月'),
    ]
    write_table(ws, 'Sheet5 复核联动（倒排日期均由D0程序推导）',
                ['节点', '日期', '动作', '联动规则'], rows, [10, 14, 42, 82])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('首次准入口径', '本题只处理新供应商首次准入；不引用年度复评、不通过退出或切换程序。'),
        ('有效票分母', '弃权计入出席但不计入有效票；有效票=通过+条件通过+不通过=8。'),
        ('支持率', f"支持率=(通过+条件通过)÷有效票={vs['support']}÷{vs['valid']}={vs['support_ratio']*100:.1f}%；阈值≥2/3。"),
        ('反对率', f"反对率=不通过÷有效票={vs['count']['不通过']}÷{vs['valid']}={vs['reject_ratio']*100:.1f}%；阈值<1/3。"),
        ('总分', f"总分={DIMENSIONS['资质合规']:.2f}×20%+{DIMENSIONS['质量体系']:.2f}×25%+{DIMENSIONS['技术样品']:.2f}×25%+{DIMENSIONS['交付产能']:.2f}×15%+{DIMENSIONS['商务财务']:.2f}×15%={WEIGHTED_TOTAL:.2f}。"),
        ('质量体系', f"质量体系=体系文件{DOC_SCORE:.2f}×40%+现场审核{ONSITE_SCORE:.2f}×60%={QUALITY_SCORE:.2f}。"),
        ('产能覆盖率', f"有效月产能={ANNUAL_CAPACITY_T:.0f}÷12×{UTILIZATION_CAP:.0%}={EFFECTIVE_MONTHLY_T:.2f}吨；可供给={EFFECTIVE_MONTHLY_T:.2f}-{EXTERNAL_LOAD_T:.0f}={AVAILABLE_T:.2f}吨；覆盖率={AVAILABLE_T:.2f}÷{PEAK_DEMAND_T:.0f}={COVERAGE*100:.1f}%。"),
        ('试单上限', f"首月试单上限=峰值月需求{PEAK_DEMAND_T:.0f}吨×{TRIAL_CAP_PCT:.0%}={TRIAL_CAP_T:.1f}吨。"),
        ('日期推导', f"D0={fmt_date(D0)}；D+15={fmt_date(MAJOR_DUE)}；D+21={fmt_date(EVIDENCE_DUE)}；D+28={fmt_date(REVIEW_DATE)}；D+30={fmt_date(FINAL_DEADLINE)}；均按日历日。"),
        ('有效期推导', f"复核通过并于{fmt_date(FINAL_DEADLINE)}激活后，有效期={fmt_date(FINAL_DEADLINE)}+6个月-1天={fmt_date(ACTIVATION_VALID_UNTIL)}。"),
        ('证书联动', f'ISO14001到期日2026-01-15早于复核会{fmt_date(REVIEW_DATE)}，因此RC-04必须在D+21前提交续证证据。'),
    ]
    write_table(ws, 'Sheet6 口径说明', ['口径项', '口径内容'], rows, [22, 120])
    save_wb(wb, os.path.join(DEL, 'SAP芯体新供应商准入评审结论登记表.xlsx'))


def write_stats(vs, final_conclusion):
    dim_detail = OrderedDict()
    for k in DIMENSIONS:
        dim_detail[k] = {'weight': DIM_WEIGHTS[k], 'score': DIMENSIONS[k],
                         'weighted': round(DIMENSIONS[k] * DIM_WEIGHTS[k], 4)}
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby纸尿裤SAP芯体新供应商首次准入评审会；结论=条件通过；整改条款+复核倒排',
        'supplier': {'candidate_id': CAND_ID, 'name': SUPPLIER, 'batch': BATCH, 'product': PRODUCT},
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705056510754606898 ability文本6个条目，去除旧后缀[5/6]后pick全选合成[6/6]',
            'ability_pick': [0, 1, 2, 3, 4, 5],
        },
        'dates': {
            'meeting_date': fmt_date(MEETING_DATE), 'D0': fmt_date(D0),
            'D+15_major_due': fmt_date(MAJOR_DUE), 'D+21_evidence_due': fmt_date(EVIDENCE_DUE),
            'D+28_review_date': fmt_date(REVIEW_DATE), 'D+30_status_switch_date': fmt_date(FINAL_DEADLINE),
            'activation_valid_until_if_passed': fmt_date(ACTIVATION_VALID_UNTIL),
        },
        'score': {
            'dimension_weights': DIM_WEIGHTS,
            'dimension_scores': dim_detail,
            'weighted_total': WEIGHTED_TOTAL,
            'quality_doc_score': DOC_SCORE,
            'quality_onsite_score': ONSITE_SCORE,
            'quality_formula': '84.00×40%+79.00×60%=81.00',
        },
        'votes': {
            'committee_size': COMMITTEE_SIZE,
            'attendance': vs['attendance'],
            'distribution': dict(vs['count']),
            'valid_denominator': vs['valid'],
            'support_count': vs['support'],
            'support_ratio_pct': round(vs['support_ratio'] * 100, 1),
            'reject_ratio_pct': round(vs['reject_ratio'] * 100, 1),
            'quorum_ok': vs['quorum_ok'],
        },
        'veto': {
            'items': [v[0] for v in VETO_ITEMS],
            'triggered': [v[0] for v in VETO_ITEMS if v[3] == '触发'],
            'all_clear': all(v[3] == '未触发' for v in VETO_ITEMS),
        },
        'capacity': {
            'annual_capacity_t': ANNUAL_CAPACITY_T,
            'utilization_cap': UTILIZATION_CAP,
            'effective_monthly_t': round(EFFECTIVE_MONTHLY_T, 2),
            'external_load_t': EXTERNAL_LOAD_T,
            'available_t': round(AVAILABLE_T, 2),
            'peak_demand_t': PEAK_DEMAND_T,
            'coverage_pct': round(COVERAGE * 100, 1),
            'coverage_target_pct': COVER_TARGET * 100,
            'coverage_minimum_pct': COVER_MIN * 100,
            'trial_cap_t': TRIAL_CAP_T,
        },
        'issues': {
            'critical': sum(1 for x in ISSUES if x[1] == '致命'),
            'major': sum(1 for x in ISSUES if x[1] == '重大'),
            'minor': sum(1 for x in ISSUES if x[1] == '一般'),
            'rectification_count': len(RECTIFICATIONS),
        },
        'conclusion': final_conclusion,
        'equations': {
            'score': (f"{WEIGHTED_TOTAL:.2f}={DIMENSIONS['资质合规']:.2f}×20%+{DIMENSIONS['质量体系']:.2f}×25%"
                      f"+{DIMENSIONS['技术样品']:.2f}×25%+{DIMENSIONS['交付产能']:.2f}×15%+{DIMENSIONS['商务财务']:.2f}×15%"),
            'votes': (f"有效票{vs['valid']}=通过{vs['count']['通过']}+条件通过{vs['count']['条件通过']}+不通过{vs['count']['不通过']}；"
                      f"支持率{vs['support']}/{vs['valid']}={vs['support_ratio']*100:.1f}%；"
                      f"反对率{vs['count']['不通过']}/{vs['valid']}={vs['reject_ratio']*100:.1f}%"),
            'coverage': f"{COVERAGE*100:.1f}%=({ANNUAL_CAPACITY_T:.0f}÷12×{UTILIZATION_CAP:.0%}-{EXTERNAL_LOAD_T:.0f})÷{PEAK_DEMAND_T:.0f}",
            'trial_cap': f"{TRIAL_CAP_T:.1f}吨={PEAK_DEMAND_T:.0f}吨×{TRIAL_CAP_PCT:.0%}",
            'dates': f"D0={fmt_date(D0)}；D+15={fmt_date(MAJOR_DUE)}；D+21={fmt_date(EVIDENCE_DUE)}；D+28={fmt_date(REVIEW_DATE)}；D+30={fmt_date(FINAL_DEADLINE)}",
        },
        'boundary_cases': [
            f'ISO14001有效期2026-01-15早于复核会{fmt_date(REVIEW_DATE)}，必须作为RC-04续证条件',
            f'可供给覆盖率{COVERAGE*100:.1f}%高于100%最低线故未触发V-05，但低于120%目标线故进入RC-05',
            'M09弃权计入出席但不计入有效票分母',
            'M08投不通过但未达到1/3有效票，不能推翻条件通过',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate(vs, final_conclusion):
    assert abs(sum(DIM_WEIGHTS.values()) - 1.0) < 1e-9
    assert sum(x['weight'] for x in QUAL_ITEMS) == 100
    assert sum(x[2] for x in DOC_ITEMS) == 100
    assert sum(x[2] for x in ONSITE_ITEMS) == 100
    assert sum(x[4] for x in TECH_ITEMS) == 100
    assert sum(x[4] for x in CAPACITY_ITEMS) == 100
    assert sum(x[4] for x in FIN_ITEMS) == 100
    assert abs(D1_SCORE - 88.25) < 1e-9, D1_SCORE
    assert abs(DOC_SCORE - 84.0) < 1e-9, DOC_SCORE
    assert abs(ONSITE_SCORE - 79.0) < 1e-9, ONSITE_SCORE
    assert abs(QUALITY_SCORE - 81.0) < 1e-9, QUALITY_SCORE
    assert abs(TECH_SCORE - 86.3) < 1e-9, TECH_SCORE
    assert abs(CAPACITY_SCORE - 76.65) < 1e-9, CAPACITY_SCORE
    assert abs(FIN_SCORE - 81.1) < 1e-9, FIN_SCORE
    assert abs(WEIGHTED_TOTAL - 83.14) < 1e-9, WEIGHTED_TOTAL
    assert len(VOTES) == COMMITTEE_SIZE
    assert vs['attendance'] == 9 and vs['quorum_ok'] is True
    assert vs['count']['通过'] == 1 and vs['count']['条件通过'] == 6
    assert vs['count']['不通过'] == 1 and vs['count']['弃权'] == 1
    assert vs['valid'] == 8 and vs['support'] == 7
    assert round(vs['support_ratio'] * 100, 1) == 87.5
    assert round(vs['reject_ratio'] * 100, 1) == 12.5
    assert all(v[3] == '未触发' for v in VETO_ITEMS)
    assert final_conclusion == '条件通过'
    assert sum(1 for x in ISSUES if x[1] == '重大') == 3
    assert sum(1 for x in ISSUES if x[1] == '一般') == 5
    assert len(RECTIFICATIONS) == 7
    assert round(COVERAGE * 100, 1) == 106.0
    assert COVER_MIN <= COVERAGE < COVER_TARGET
    assert abs(TRIAL_CAP_T - 23.4) < 1e-9
    assert MAJOR_DUE == date(2026, 1, 3)
    assert EVIDENCE_DUE == date(2026, 1, 9)
    assert REVIEW_DATE == date(2026, 1, 16)
    assert FINAL_DEADLINE == date(2026, 1, 18)
    assert ACTIVATION_VALID_UNTIL == date(2026, 7, 17)
    assert ACTIVATION_VALID_UNTIL == add_months(FINAL_DEADLINE, 6) - timedelta(days=1)
    assert date(2026, 1, 15) < REVIEW_DATE  # ISO14001到期早于复核会
    print(f"validate OK: 总分{WEIGHTED_TOTAL:.2f} 票决{vs['count']['通过']}+{vs['count']['条件通过']}+{vs['count']['不通过']}+弃权{vs['count']['弃权']} 结论{final_conclusion} 覆盖{COVERAGE*100:.1f}% 试单{TRIAL_CAP_T:.1f}吨")


def main():
    vs = vote_stats()
    final_conclusion = conclusion(vs)
    validate(vs, final_conclusion)
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable(vs, final_conclusion)
    write_stats(vs, final_conclusion)
    print(f'conclusion={final_conclusion} total={WEIGHTED_TOTAL:.2f} trial_cap={TRIAL_CAP_T:.1f}t')


if __name__ == '__main__':
    main()
