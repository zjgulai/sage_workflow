#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037519274430244 定义供应商寻源条件（P1 meta_hit=true）
# 场景：棉朵BloomBaby纸尿裤SAP芯体2026年度框架寻源需求书——技术规格+需求量+准入门槛+评分权重+日历倒排。
# 全部关键数字由本脚本重算并断言：净用量/年采购量/月均/峰值/产能门槛/预算/报价上限/权重/倒排日期。

import json
import os
import sys
from collections import OrderedDict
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

TID = '7709037519274430244'
PROJECT = 'SRC-2026-021'
PRODUCT = '纸尿裤SAP芯体用高吸水树脂（适配NB-DB01日用/夜用/拉拉裤）'
T0 = date(2025, 12, 1)          # 需求书发布日
S0 = date(2026, 4, 1)           # 年度框架执行日（倒排锚点）
FRAME_END = date(2027, 3, 31)   # 框架期限

# ---------- 需求量推导（附件01） ----------
# (编码, 款名, 2026计划产量(片), SAP单耗(g/片))
PRODUCTION = [
    ('NB-DB01-R', '日用纸尿裤', 26_000_000, 8.0),
    ('NB-DB01-N', '夜用纸尿裤', 11_000_000, 12.0),
    ('NB-DB01-L', '拉拉裤', 6_000_000, 10.0),
]
LOSS_RATE = 0.02
PEAK_FACTOR = 1.5
SAFETY_FACTOR = 1.3

NET_T = [q * g / 1e6 for _, _, q, g in PRODUCTION]          # 208, 132, 60
NET_TOTAL_T = sum(NET_T)                                    # 400
ANNUAL_T = NET_TOTAL_T * (1 + LOSS_RATE)                    # 408
MONTHLY_T = ANNUAL_T / 12                                   # 34
PEAK_T = MONTHLY_T * PEAK_FACTOR                            # 51
CAP_REQ_T = PEAK_T * SAFETY_FACTOR                          # 66.3
BACKUP_MIN_T = PEAK_T                                       # 51 备供最低可供线
MOQ_MAX_T = MONTHLY_T / 2                                   # 17
FIRST_BATCH_T = MONTHLY_T                                   # 34
LEAD_STD_D = 14
LEAD_URGENT_D = 7
SAMPLE_LEAD_D = 10
TOTAL_PIECES = sum(q for _, _, q, _ in PRODUCTION)          # 43,000,000

# 月度分布：7月与11月峰值系数1.5，其余10个月系数0.9（合计=12）
MONTH_FACTORS = OrderedDict([
    ('2026-04', 0.9), ('2026-05', 0.9), ('2026-06', 0.9), ('2026-07', PEAK_FACTOR),
    ('2026-08', 0.9), ('2026-09', 0.9), ('2026-10', 0.9), ('2026-11', PEAK_FACTOR),
    ('2026-12', 0.9), ('2027-01', 0.9), ('2027-02', 0.9), ('2027-03', 0.9),
])
MONTH_T = OrderedDict((m, round(MONTHLY_T * f, 1)) for m, f in MONTH_FACTORS.items())

# ---------- 商务参数（附件03） ----------
BENCH_PRICE = 15_200.0          # 含13%增值税到厂基准价 元/吨
BUDGET = ANNUAL_T * BENCH_PRICE  # 6,201,600
PRICE_CAP = BENCH_PRICE * 1.05   # 15,960 报价门槛上限
BAND_100 = BENCH_PRICE * 0.90    # 13,680
PRICE_BANDS = [
    (f'≤{BAND_100:,.0f}元/吨（基准价-10%）', 100),
    (f'({BAND_100:,.0f},{BENCH_PRICE:,.0f}]元/吨', 85),
    (f'({BENCH_PRICE:,.0f},{PRICE_CAP:,.0f}]元/吨', 60),
    (f'>{PRICE_CAP:,.0f}元/吨（超预算上限）', '淘汰'),
]
TERMS = [
    ('T-01', '账期', '货到票到≥60天；年度框架内不得缩短'),
    ('T-02', '质量保证金', '合同额5%，框架期满无未决质量事项后30天释放'),
    ('T-03', '逾期违约', '逾期交付0.5%/日违约金，上限10%；逾期>7天可切换备供份额'),
    ('T-04', '价格联动', '年度内涨价幅度>5%须双方书面协商；年降承诺≥2%'),
    ('T-05', '份额分配', '主供70%/备供30%；备供连续2批验证不合格则份额回切主供并启动递补'),
    ('T-06', '知识产权与保密', '配方与工艺资料保密期5年，侵权连带赔偿'),
    ('T-07', '独家性', '非独家供应；首批交付后30天内主供享有优先续订权'),
    ('T-08', '合规承诺', 'REACH/RoHS/CPSIA持续合规；法规更新须30天内书面通知'),
]

# ---------- 技术规格（附件02，TS-01~10） ----------
# (id, 参数, 单位, 标准值/限值, 公差或边界, 检测方法, 关键等级, 联动)
TS_ITEMS = [
    ('TS-01', '自由吸液倍率（0.9%生理盐水）', 'g/g', '≥52', '下限值，无正偏差上限', 'GB/T 22875茶袋法', '关键', '不达标→技术维度0分'),
    ('TS-02', '加压吸收倍率AUL（0.7psi）', 'g/g', '≥22', '下限值', 'GB/T 22875加压法', '关键', '不达标→技术维度0分'),
    ('TS-03', '离心保水率CRC', 'g/g', '≥32', '下限值', 'GB/T 22875离心法', '关键', '不达标→技术维度0分'),
    ('TS-04', '吸收速度（旋涡法）', 's', '≤35', '上限值', '旋涡法', '一般', '偏差≤容差→75分'),
    ('TS-05', '粒径分布150~850μm占比', '%', '≥90', '细粉<150μm≤5%；粗粒>850μm≤2%', '筛分法', '一般', '偏差≤容差→75分'),
    ('TS-06', '残留丙烯酸单体', 'mg/kg', '≤800', '800mg/kg=800ppm同值；安全限值', 'HPLC', '安全关键', '超标→V-02一票否决'),
    ('TS-07', '含水量', '%', '≤6.0', '上限值', '烘箱法105℃', '一般', '偏差≤容差→75分'),
    ('TS-08', 'pH值（1%分散液）', '—', '5.5~6.5', '区间值', 'pH计法', '一般', '偏差≤容差→75分'),
    ('TS-09', '荧光增白剂', '—', '阴性', '不得检出', '紫外/荧光检测', '安全关键', '检出→V-02一票否决'),
    ('TS-10', '批次一致性（吸液倍率CV）', '%', '≤5.0', '3批平行样CV', '按TS-01方法三批平行', '关键', '不达标→技术维度0分'),
]
TEST_RULES = [
    ('检测批次', '须覆盖3个生产批次平行样，任一批次安全关键项超标即判定整体不达标'),
    ('机构要求', 'CNAS认可或ILAC互认实验室出具；不接受供应商自检报告单独申报'),
    ('报告时效', '出具日距申报截止≤12个月；TS-06/TS-09须为近6个月内报告'),
    ('复测规则', '一般项争议允许复测1次，取样与封样由棉朵SQE现场见证'),
]

# ---------- 门槛分级（附件04） ----------
VETO_ITEMS = [
    ('V-01', '生产许可或环评批复缺失、失效或主体不一致', '许可证/环评批复原件核验', '触发即淘汰，票决与分数不得覆盖'),
    ('V-02', '安全关键指标超标或检测报告造假', 'TS-06残留单体>800mg/kg、TS-09荧光增白剂检出、微生物不合格', '触发即淘汰并列入供应商黑名单'),
    ('V-03', '近24个月重大质量事故或监管处罚未闭环', '经营异常/失信/处罚名单交叉核验', '触发即淘汰'),
    ('V-04', '伪造申报材料或未申报利益冲突', '材料抽查+利益冲突声明', '触发即淘汰并追责'),
    ('V-05', f'可供有效月产能<{BACKUP_MIN_T:.0f}吨（峰值月需求最低安全线）', '产能证明+现场核验', '触发即淘汰'),
]
MANDATORY = [
    ('M-01', '企业资质', '营业执照有效期≥2026-12-31；经营范围含高吸水树脂/SAP/高分子材料制造', '执照副本+经营范围页', '附件04 MB-03'),
    ('M-02', '经营年限', '企业成立≥3年', '执照成立日期', '附件04 MB-03'),
    ('M-03', '质量体系', 'ISO9001证书有效期覆盖2026年度框架期', '体系证书（可官网查验）', '附件04 MB-03'),
    ('M-04', '环境体系', 'ISO14001证书有效（化工类强制项）', '体系证书', '附件04 MB-03'),
    ('M-05', '产能门槛', f'主供有效月产能≥{CAP_REQ_T:.1f}吨；备供候选可放宽至≥{BACKUP_MIN_T:.0f}吨', '设备清单/产线说明/产能数据', f'峰值{PEAK_T:.0f}吨×安全系数{SAFETY_FACTOR}'),
    ('M-06', '交付门槛', f'MOQ≤{MOQ_MAX_T:.0f}吨；标准交期≤{LEAD_STD_D}天；样品交付≤{SAMPLE_LEAD_D}天', '报价单+交付承诺', '附件01交付参数'),
    ('M-07', '报价门槛', f'含13%增值税到厂价≤{PRICE_CAP:,.0f}元/吨', '报价单', f'基准价{BENCH_PRICE:,.0f}×1.05'),
    ('M-08', '合规与检测', 'REACH/RoHS/CPSIA合规声明+CNAS/ILAC检测报告≤12个月', '声明函+检测报告', '附件02检测口径'),
]
BONUS = [
    ('B-01', '双基地或备份产线', '两处及以上生产基地或可验证备份产线'),
    ('B-02', 'IATF16949或ISO45001有效证书', '任一有效证书'),
    ('B-03', '卫材/母婴头部客户案例≥2个', '近三年合同或验收证明'),
    ('B-04', '账期≥75天或VMI寄售', '商务条款承诺'),
    ('B-05', f'报价≤{BAND_100:,.0f}元/吨（基准价-10%）', '报价单'),
]

# ---------- 评分权重（附件04 MB-05） ----------
DIM_WEIGHTS = OrderedDict([
    ('S1 技术符合度', 0.30),
    ('S2 商务竞争力', 0.30),
    ('S3 质量体系与合规', 0.25),
    ('S4 交付与服务', 0.15),
])
SCORE_RULES = [
    ('S1 技术符合度', '30%', '全部达标且安全项余量≥20%→100；全部达标→90；仅1项一般项偏差≤容差→75；关键项不达标→0（联动M-08）'),
    ('S2 商务竞争力', '30%', f'价格分档：≤{BAND_100:,.0f}→100；({BAND_100:,.0f},{BENCH_PRICE:,.0f}]→85；({BENCH_PRICE:,.0f},{PRICE_CAP:,.0f}]→60；>{PRICE_CAP:,.0f}→淘汰（M-07）'),
    ('S3 质量体系与合规', '25%', 'ISO9001有效→40；ISO14001→+20；近12个月批次合格率≥99.5%→+30/≥99%→+20/≥98%→+10；无重大质量事故→+10；封顶100'),
    ('S4 交付与服务', '15%', f'交期≤10天→40/≤{LEAD_STD_D}天→30；紧急响应≤48小时→20；安全库存承诺≥15吨→20；驻场技术支持或VMI→20；封顶100'),
]
ELIM_RULES = [
    ('E-01', '淘汰线', '任一V项触发；任一M项不满足；加权总分<60'),
    ('E-02', '观察名单', '60≤总分<75；允许材料补正1次（不得改报价），补正后复评'),
    ('E-03', '定点候选', '总分≥75；按总分排序取前2家进入定点'),
    ('E-04', '决胜顺序', '总分相同依次比：S1技术分→S2商务分→报价低者'),
    ('E-05', '份额与递补', '主供70%/备供30%；主供须独立满足66.3吨/月；备供连续2批验证不合格份额回切主供并启动递补'),
]

# ---------- 管理办法 MB-01~10（附件04） ----------
MB_RULES = [
    ('MB-01', '需求书结构', '八个必备部分：项目概况/技术规格/需求量与交付/准入门槛/评分权重/商务条款/日历与申报/口径说明', '八部分'),
    ('MB-02', '一票否决', 'V-01~V-05任一触发即淘汰，票决与评分不得覆盖', '5项'),
    ('MB-03', '必备门槛', 'M-01~M-08任一不满足即淘汰；每项须含判定标准+证据要求+阈值来源', '8项'),
    ('MB-04', '加分项', 'B-01~B-05用于决胜与份额倾斜，不得替代必备门槛', '5项'),
    ('MB-05', '评分校验', '4个维度、权重合计=100%、商务权重≥25%、每维有可复算计分规则；产能门槛=峰值月需求×1.3', '100%校验'),
    ('MB-06', '淘汰线', '总分<60淘汰；60~74.99观察名单（补正1次不得改报价）；≥75定点候选', '60/75'),
    ('MB-07', '决胜规则', '总分→S1技术分→S2商务分→报价低者', '顺序固定'),
    ('MB-08', '份额规则', '定点≤2家；主供70%/备供30%；主供须满足峰值全量承接门槛', '70/30'),
    ('MB-09', '商务条款基线', '采纳附件03 T-01~T-08公司标准条款，不得放宽质保与违约责任', '8项'),
    ('MB-10', '申报有效性', 'D1~D8缺项或逾期申报无效；材料造假触发V-04', 'D1~D8'),
]

# ---------- 寻源日历（附件05，S0倒排） ----------
MILESTONES = [
    ('MS-01', '需求书发布', S0 - timedelta(days=121), 'S0-121', '对外发布与报名开启'),
    ('MS-02', '申报截止', S0 - timedelta(days=107), 'S0-107', 'D1~D8文件包提交截止，逾期无效'),
    ('MS-03', '资格预审结果', S0 - timedelta(days=93), 'S0-93', 'V/M项预审，短名单≤5家'),
    ('MS-04', '送样与文件包截止', S0 - timedelta(days=79), 'S0-79', '3批次样品各5kg+检测/商务文件'),
    ('MS-05', '检测与文件评审完成', S0 - timedelta(days=58), 'S0-58', 'CNAS报告复核+技术/商务评分'),
    ('MS-06', '现场审核窗口', S0 - timedelta(days=51), 'S0-51~S0-44', f'窗口期{(S0-timedelta(days=51)).isoformat()}~{(S0-timedelta(days=44)).isoformat()}'),
    ('MS-07', '定点评审会', S0 - timedelta(days=30), 'S0-30', '评分排序+决胜+定点≤2家'),
    ('MS-08', '合同签署', S0 - timedelta(days=16), 'S0-16', '年度框架合同+T-01~T-08条款'),
    ('MS-09', '首批到货', S0 - timedelta(days=6), 'S0-6', f'首批{FIRST_BATCH_T:.0f}吨到仓，距S0缓冲≥3天'),
]
AUDIT_END = S0 - timedelta(days=44)
BUFFER_D = (S0 - MILESTONES[-1][2]).days

DOCS = [
    ('D1', '营业执照副本', '含经营范围页，加盖供应商公章'),
    ('D2', 'ISO9001/ISO14001证书', '有效期内，可官网查验'),
    ('D3', '生产许可+环评批复', '主体与地址一致'),
    ('D4', 'CNAS/ILAC检测报告', '覆盖3批次，出具日≤12个月'),
    ('D5', '产能证明', '设备清单+产线说明+近6个月月产能数据'),
    ('D6', '含税到厂报价单', '含13%增值税到厂价，注明MOQ/交期/账期'),
    ('D7', '样品', '3个生产批次各5kg，附批次号'),
    ('D8', '企业简介+客户案例', '卫材/母婴客户案例证明材料'),
]
BOUNDARY = [
    ('净用量vs采购量', '净用量400吨=Σ产量×单耗；采购量408吨=净用量×(1+2.0%损耗)；不得把400吨直接当采购量，也不得在采购量上扣损耗'),
    ('峰值vs月均', '产能门槛用峰值月51吨×1.3=66.3吨/月；月均34吨仅用于交付节奏与MOQ推导'),
    ('单位口径', '残留单体800mg/kg=800ppm同值；申报换算不得另设阈值'),
    ('报价口径', '统一为含13%增值税到厂价；FOB/出厂价申报须折算后参与分档'),
    ('观察名单边界', '60~74.99补正仅限材料补正，不得改报价与技术参数；补正后复评1次'),
    ('备供边界', f'备供候选产能可放宽至≥{BACKUP_MIN_T:.0f}吨/月，但份额上限30%且不得单独承接峰值月'),
]


def fmt(v):
    return f'{v:,.0f}' if v == int(v) else f'{v:,.1f}'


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
    ws.title = '产量计划'
    rows = [(code, name, f'{q:,}', f'{g:.1f}', f'{t:.0f}') for (code, name, q, g), t in zip(PRODUCTION, NET_T)]
    rows.append(('合计', '', f'{TOTAL_PIECES:,}', '—', f'{NET_TOTAL_T:.0f}'))
    write_table(ws, '棉朵BloomBaby · SRC-2026-021 · 附件01 2026年度产量与SAP净用量测算',
                ['SKU编码', '款名', '2026计划产量(片)', 'SAP单耗(g/片)', 'SAP净用量(吨)'],
                rows, [14, 14, 18, 14, 14])
    ws = wb.create_sheet('用量推导')
    rows = [
        ('净用量合计', f'{NET_T[0]:.0f}+{NET_T[1]:.0f}+{NET_T[2]:.0f}', f'{NET_TOTAL_T:.0f}吨', 'Σ产量×单耗'),
        ('损耗率', '来料检验/上机/仓储综合损耗', f'{LOSS_RATE:.1%}', '附件01口径，净用量上浮'),
        ('年采购量', f'{NET_TOTAL_T:.0f}×(1+{LOSS_RATE:.1%})', f'{ANNUAL_T:.0f}吨', '年度框架订货量基数'),
        ('月均需求', f'{ANNUAL_T:.0f}÷12', f'{MONTHLY_T:.0f}吨', '交付节奏基准'),
        ('峰值月需求', f'{MONTHLY_T:.0f}×峰值系数{PEAK_FACTOR}', f'{PEAK_T:.0f}吨', '7月/11月双峰（夏季+双11备货）'),
        ('产能门槛', f'{PEAK_T:.0f}×安全系数{SAFETY_FACTOR}', f'{CAP_REQ_T:.1f}吨/月', '主供全量承接线（MB-05）'),
        ('备供最低可供线', '峰值月需求', f'≥{BACKUP_MIN_T:.0f}吨/月', 'V-05最低安全线'),
        ('MOQ上限', f'{MONTHLY_T:.0f}÷2', f'≤{MOQ_MAX_T:.0f}吨', '半月用量，保持交付柔性'),
        ('首批交付', '月均需求', f'{FIRST_BATCH_T:.0f}吨', 'S0前到仓铺垫'),
        ('标准交期', '框架内订单', f'≤{LEAD_STD_D}天', 'ex-factory'),
        ('紧急补单', '断供风险场景', f'≤{LEAD_URGENT_D}天', '触发逾期违约条款T-03'),
        ('样品交付', '申报送样', f'≤{SAMPLE_LEAD_D}天', '3批次各5kg'),
    ]
    write_table(ws, '用量与交付参数推导（程序重算口径）',
                ['指标', '推导式/口径', '结果', '用途说明'], rows, [18, 34, 14, 46])
    ws = wb.create_sheet('月度需求分布')
    rows = [(m, f'{f:.1f}', f'{t:.1f}', '峰值月' if f == PEAK_FACTOR else '') for (m, f), t in zip(MONTH_FACTORS.items(), MONTH_T.values())]
    rows.append(('合计', '12.0', f'{sum(MONTH_T.values()):.1f}', '应=年采购量408吨'))
    write_table(ws, f'月度需求分布（框架期{S0.isoformat()}~{FRAME_END.isoformat()}；峰值系数{PEAK_FACTOR}）',
                ['月份', '需求系数', '需求量(吨)', '备注'], rows, [12, 10, 12, 40])
    save_wb(wb, os.path.join(ATT, '附件01_2026年度产量与SAP用量测算.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '技术规格字段'
    write_table(ws, '棉朵BloomBaby · SRC-2026-021 · 附件02 SAP芯体技术规格与检测口径（TS-01~10）',
                ['编号', '参数', '单位', '标准值/限值', '公差/边界', '检测方法', '关键等级', '偏差联动'],
                TS_ITEMS, [9, 30, 8, 12, 34, 20, 10, 30])
    ws = wb.create_sheet('检测口径')
    write_table(ws, '检测报告与复测口径', ['口径项', '要求'], TEST_RULES, [14, 90])
    ws = wb.create_sheet('关键等级规则')
    rows = [
        ('安全关键', 'TS-06/TS-09', '超标或检出即触发V-02一票否决，不走评分扣减'),
        ('关键', 'TS-01/02/03/10', '任一不达标→技术维度0分，且视为M-08检测不满足'),
        ('一般', 'TS-04/05/07/08', '仅允许1项偏差在容差带内，技术分降至75；≥2项偏差视为关键项不达标'),
    ]
    write_table(ws, '关键等级与偏差处置规则', ['关键等级', '适用项', '偏差处置'], rows, [12, 22, 80])
    save_wb(wb, os.path.join(ATT, '附件02_SAP芯体技术规格与检测口径.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '价格口径'
    rows = [
        ('预算基准价', f'{BENCH_PRICE:,.0f}元/吨', '含13%增值税到厂价；2025年在供均价14,900元/吨+市场波动约2%'),
        ('年度采购预算', f'{BUDGET:,.0f}元', f'=年采购量{ANNUAL_T:.0f}吨×{BENCH_PRICE:,.0f}元/吨'),
        ('报价门槛上限', f'{PRICE_CAP:,.0f}元/吨', f'=基准价×1.05；超限即M-07不满足（淘汰）'),
        ('非到厂价换算', 'FOB/出厂价申报', '须加运费+保险+税费折算为含13%税到厂价后参与分档'),
    ]
    write_table(ws, '棉朵BloomBaby · SRC-2026-021 · 附件03 商务基线与价格口径',
                ['口径项', '数值', '推导/说明'], rows, [16, 20, 76])
    ws = wb.create_sheet('报价分档')
    rows = [(b, str(s), 'M-07不满足' if s == '淘汰' else '进入S2计分') for b, s in PRICE_BANDS]
    write_table(ws, '报价分档计分（S2商务竞争力输入）',
                ['报价区间（含13%税到厂价）', 'S2得分', '门槛判定'], rows, [40, 10, 20])
    ws = wb.create_sheet('商务条款基线')
    write_table(ws, '商务条款基线T-01~T-08（MB-09公司标准，不得放宽质保与违约责任）',
                ['条款编号', '条款', '基线'], TERMS, [10, 16, 88])
    save_wb(wb, os.path.join(ATT, '附件03_商务基线与价格口径.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '管理办法'
    write_table(ws, '棉朵BloomBaby · SRC-2026-021 · 附件04 寻源管理办法MB-01~10',
                ['规则编号', '规则名称', '判定口径', '输出/阈值'], MB_RULES, [10, 16, 92, 14])
    ws = wb.create_sheet('一票否决')
    write_table(ws, '一票否决项V-01~V-05（任一触发即淘汰）',
                ['否决项', '判定标准', '证据/核验', '后果'], VETO_ITEMS, [9, 50, 40, 40])
    ws = wb.create_sheet('必备门槛')
    write_table(ws, '必备门槛M-01~M-08（任一不满足即淘汰；每项三要素：判定标准/证据/阈值来源）',
                ['编号', '门槛项', '判定标准', '证据要求', '阈值来源'], MANDATORY, [9, 14, 56, 30, 26])
    ws = wb.create_sheet('加分项')
    write_table(ws, '加分项B-01~B-05（决胜与份额倾斜用，不得替代必备门槛）',
                ['编号', '加分项', '证据要求'], BONUS, [9, 44, 60])
    ws = wb.create_sheet('评分权重')
    rules_map = {x[0]: x[2] for x in SCORE_RULES}
    rows = [(k, f'{w*100:.0f}%', rules_map[k]) for k, w in DIM_WEIGHTS.items()]
    rows.append(('合计', '100%', '权重合计校验=100%；商务权重30%≥25%（MB-05）'))
    write_table(ws, '评分维度与权重（MB-05：4维/合计100%/商务≥25%）',
                ['维度', '权重', '计分规则'], rows, [18, 8, 100])
    ws = wb.create_sheet('淘汰决胜')
    write_table(ws, '淘汰、决胜与份额规则（MB-06~08）',
                ['规则编号', '规则', '口径'], ELIM_RULES, [10, 14, 100])
    save_wb(wb, os.path.join(ATT, '附件04_寻源管理办法与门槛评分规则.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '寻源日历'
    rows = [(m[0], m[1], m[3], m[2].isoformat() if m[0] != 'MS-06' else f"{m[2].isoformat()}~{AUDIT_END.isoformat()}", m[4]) for m in MILESTONES]
    write_table(ws, f'棉朵BloomBaby · SRC-2026-021 · 附件05 寻源日历（S0={S0.isoformat()}年度框架执行日倒排）',
                ['节点编号', '节点', '倒排规则', '日期', '动作/联动'], rows, [10, 20, 14, 24, 56])
    ws = wb.create_sheet('申报清单')
    write_table(ws, '申报材料清单D1~D8（缺项或逾期申报无效，MB-10）',
                ['编号', '材料', '要求'], DOCS, [8, 30, 76])
    ws = wb.create_sheet('边界口径')
    write_table(ws, '边界判例与口径声明（复算与申报争议处理基准）',
                ['口径项', '声明'], BOUNDARY, [18, 110])
    save_wb(wb, os.path.join(ATT, '附件05_寻源日历与申报要求.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '总览'
    rows = [
        ('需求书编号', f'{PROJECT}-RS-V1.0'),
        ('寻源项目', f'{PROJECT} 纸尿裤SAP芯体2026年度框架寻源'),
        ('标的', PRODUCT),
        ('发布日', T0.isoformat()),
        ('框架执行期', f'{S0.isoformat()}~{FRAME_END.isoformat()}（现合约2026-03-31到期衔接）'),
        ('产量基数', f'{TOTAL_PIECES:,}片（日用2,600万/夜用1,100万/拉拉裤600万）'),
        ('年采购量', f'{ANNUAL_T:.0f}吨（净用量{NET_TOTAL_T:.0f}吨×(1+损耗{LOSS_RATE:.1%})）'),
        ('定点策略', '定点≤2家；主供70%/备供30%；主供须独立满足66.3吨/月峰值承接'),
        ('结构基线', 'MB-01八部分：项目概况/技术规格/需求量与交付/准入门槛/评分权重/商务条款/日历与申报/口径说明'),
    ]
    write_table(ws, '棉朵BloomBaby · 《SAP芯体2026年度寻源需求书》Sheet1 项目概况',
                ['字段', '内容'], rows, [16, 104])

    ws = wb.create_sheet('技术规格')
    write_table(ws, 'Sheet2 技术规格（字段化，TS-01~10；安全关键→V-02，关键→技术0分，一般→限1项偏差75分）',
                ['编号', '参数', '单位', '标准值/限值', '公差/边界', '检测方法', '关键等级', '偏差联动'],
                TS_ITEMS, [9, 30, 8, 12, 34, 20, 10, 30])

    ws = wb.create_sheet('需求量与交付')
    rows = [
        ('净用量', f'{NET_T[0]:.0f}+{NET_T[1]:.0f}+{NET_T[2]:.0f}={NET_TOTAL_T:.0f}吨', 'Σ产量×单耗（208+132+60）'),
        ('年采购量', f'{NET_TOTAL_T:.0f}×(1+{LOSS_RATE:.1%})={ANNUAL_T:.0f}吨', '损耗率上浮'),
        ('月均需求', f'{ANNUAL_T:.0f}÷12={MONTHLY_T:.0f}吨', '交付节奏基准'),
        ('峰值月需求', f'{MONTHLY_T:.0f}×{PEAK_FACTOR}={PEAK_T:.0f}吨', '7月/11月双峰'),
        ('产能门槛', f'{PEAK_T:.0f}×{SAFETY_FACTOR}={CAP_REQ_T:.1f}吨/月', '主供全量承接线'),
        ('MOQ上限', f'{MONTHLY_T:.0f}÷2={MOQ_MAX_T:.0f}吨', '半月用量'),
        ('首批交付', f'{FIRST_BATCH_T:.0f}吨', 'S0前到仓'),
        ('交期', f'标准≤{LEAD_STD_D}天/紧急≤{LEAD_URGENT_D}天/样品≤{SAMPLE_LEAD_D}天', 'ex-factory'),
    ]
    write_table(ws, 'Sheet3 需求量与交付参数（推导链完整保留）',
                ['指标', '推导式与结果', '说明'], rows, [16, 40, 40])

    ws = wb.create_sheet('准入门槛')
    rows = [('一票否决', v[0], v[1], v[3]) for v in VETO_ITEMS]
    rows += [('必备', m[0], m[1] + '：' + m[2], f'证据：{m[3]}；来源：{m[4]}') for m in MANDATORY]
    rows += [('加分', b[0], b[1], f'证据：{b[2]}') for b in BONUS]
    write_table(ws, 'Sheet4 准入门槛三级分级（V-01~05 / M-01~08 / B-01~05）',
                ['级别', '编号', '判定标准', '证据/后果'], rows, [10, 9, 64, 54])

    ws = wb.create_sheet('评分权重')
    rows = [(k, f'{w*100:.0f}%', next(x[2] for x in SCORE_RULES if x[0] == k)) for k, w in DIM_WEIGHTS.items()]
    rows.append(('合计', '100%', '权重合计校验=100%；商务权重30%≥25%'))
    write_table(ws, 'Sheet5 评分维度与权重（合计100%校验通过）',
                ['维度', '权重', '计分规则'], rows, [18, 8, 100])

    ws = wb.create_sheet('商务条款与淘汰决胜')
    rows = [(t[0], t[1], t[2]) for t in TERMS]
    rows += [(e[0], e[1], e[2]) for e in ELIM_RULES]
    write_table(ws, 'Sheet6 商务条款基线T-01~08与淘汰/决胜/份额规则E-01~05',
                ['编号', '条款/规则', '口径'], rows, [10, 18, 106])

    ws = wb.create_sheet('寻源日历')
    rows = [(m[0], m[1], m[3], m[2].isoformat() if m[0] != 'MS-06' else f"{m[2].isoformat()}~{AUDIT_END.isoformat()}", m[4]) for m in MILESTONES]
    write_table(ws, f'Sheet7 寻源日历（S0={S0.isoformat()}倒排）与申报清单D1~D8',
                ['节点', '名称', '倒排规则', '日期', '联动'], rows, [9, 20, 14, 24, 56])
    for c, h in enumerate(['编号', '材料', '要求'], 1):
        ws.cell(row=len(rows) + 5, column=c, value=h)
    style_header(ws, len(rows) + 5, 3)
    for r, d in enumerate(DOCS, len(rows) + 6):
        for c, v in enumerate(d, 1):
            ws.cell(row=r, column=c, value=v)
    wrap_all(ws, min_row=len(rows) + 5)

    ws = wb.create_sheet('口径说明')
    write_table(ws, 'Sheet8 口径说明与边界判例', ['口径项', '声明'], BOUNDARY, [18, 110])
    save_wb(wb, os.path.join(DEL, 'SAP芯体2026年度寻源需求书.xlsx'))


def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby纸尿裤SAP芯体2026年度框架寻源需求书：技术规格+需求量+准入门槛+评分权重+日历倒排',
        'project': PROJECT,
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705057151898914560 ability文本5个条目，去除旧后缀[5/6]后pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'demand': {
            'production': [{'code': c, 'qty_pcs': q, 'sap_g_per_pc': g, 'net_t': t}
                           for (c, _, q, g), t in zip(PRODUCTION, NET_T)],
            'total_pieces': TOTAL_PIECES,
            'net_total_t': NET_TOTAL_T,
            'loss_rate': LOSS_RATE,
            'annual_purchase_t': ANNUAL_T,
            'monthly_avg_t': MONTHLY_T,
            'peak_factor': PEAK_FACTOR,
            'peak_month_t': PEAK_T,
            'safety_factor': SAFETY_FACTOR,
            'capacity_requirement_t_per_month': CAP_REQ_T,
            'backup_min_t_per_month': BACKUP_MIN_T,
            'moq_max_t': MOQ_MAX_T,
            'first_batch_t': FIRST_BATCH_T,
            'month_distribution': MONTH_T,
            'month_distribution_sum_t': round(sum(MONTH_T.values()), 1),
        },
        'commercial': {
            'benchmark_price_per_t': BENCH_PRICE,
            'annual_budget_yuan': BUDGET,
            'price_cap_per_t': PRICE_CAP,
            'price_band_100': BAND_100,
            'price_bands': PRICE_BANDS,
        },
        'scoring': {
            'weights': DIM_WEIGHTS,
            'weight_sum': sum(DIM_WEIGHTS.values()),
            'commercial_weight_ok': DIM_WEIGHTS['S2 商务竞争力'] >= 0.25,
            'eliminate_below': 60, 'observation_band': '60~74.99', 'nomination_min': 75,
            'share': {'main': 0.70, 'backup': 0.30},
        },
        'thresholds': {
            'veto_count': len(VETO_ITEMS),
            'mandatory_count': len(MANDATORY),
            'bonus_count': len(BONUS),
            'tech_spec_count': len(TS_ITEMS),
            'safety_critical': [x[0] for x in TS_ITEMS if x[6] == '安全关键'],
        },
        'calendar': {
            'S0': S0.isoformat(), 'T0_publish': T0.isoformat(),
            'milestones': [{'id': m[0], 'name': m[1], 'rule': m[3],
                            'date': m[2].isoformat() if m[0] != 'MS-06'
                            else f"{m[2].isoformat()}~{AUDIT_END.isoformat()}"} for m in MILESTONES],
            'first_batch_buffer_days': BUFFER_D,
        },
        'equations': {
            'net': f'{NET_TOTAL_T:.0f}={NET_T[0]:.0f}+{NET_T[1]:.0f}+{NET_T[2]:.0f}',
            'annual': f'{ANNUAL_T:.0f}={NET_TOTAL_T:.0f}×(1+{LOSS_RATE:.1%})',
            'monthly': f'{MONTHLY_T:.0f}={ANNUAL_T:.0f}÷12',
            'peak': f'{PEAK_T:.0f}={MONTHLY_T:.0f}×{PEAK_FACTOR}',
            'capacity': f'{CAP_REQ_T:.1f}={PEAK_T:.0f}×{SAFETY_FACTOR}',
            'moq': f'{MOQ_MAX_T:.0f}={MONTHLY_T:.0f}÷2',
            'budget': f'{BUDGET:,.0f}={ANNUAL_T:.0f}×{BENCH_PRICE:,.0f}',
            'price_cap': f'{PRICE_CAP:,.0f}={BENCH_PRICE:,.0f}×1.05',
            'weights': '30%+30%+25%+15%=100%',
            'calendar': f'T0={T0.isoformat()}=S0-121；首批{(S0-timedelta(days=6)).isoformat()}=S0-6',
        },
        'boundary_cases': [
            '净用量400吨≠年采购量408吨：损耗率2.0%在净用量上上浮，不得在采购量上扣减',
            '产能门槛用峰值月51吨×1.3=66.3吨/月，不是月均34吨',
            'TS-06残留单体800mg/kg=800ppm同值，安全关键项超标即V-02否决不扣分',
            '报价统一含13%增值税到厂价；>15,960元/吨为M-07门槛淘汰不是低分',
            '备供候选产能可放宽至≥51吨/月但份额上限30%，不得单独承接峰值月',
            '观察名单60~74.99补正不得改报价，补正后仅复评1次',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 需求量
    assert [round(t) for t in NET_T] == [208, 132, 60]
    assert NET_TOTAL_T == 400.0
    assert ANNUAL_T == 408.0, ANNUAL_T
    assert abs(MONTHLY_T - 34.0) < 1e-9
    assert abs(PEAK_T - 51.0) < 1e-9
    assert abs(CAP_REQ_T - 66.3) < 1e-9
    assert abs(MOQ_MAX_T - 17.0) < 1e-9 and abs(FIRST_BATCH_T - 34.0) < 1e-9
    assert TOTAL_PIECES == 43_000_000
    # 月度分布勾稽
    assert abs(sum(MONTH_FACTORS.values()) - 12.0) < 1e-9
    assert abs(sum(MONTH_T.values()) - ANNUAL_T) < 1e-9, sum(MONTH_T.values())
    # 商务
    assert BUDGET == 6_201_600.0
    assert abs(PRICE_CAP - 15_960.0) < 1e-9
    assert abs(BAND_100 - 13_680.0) < 1e-9
    assert BAND_100 < BENCH_PRICE < PRICE_CAP
    # 权重
    assert len(DIM_WEIGHTS) == 4
    assert abs(sum(DIM_WEIGHTS.values()) - 1.0) < 1e-9
    assert DIM_WEIGHTS['S2 商务竞争力'] >= 0.25
    # 门槛分级
    assert len(VETO_ITEMS) == 5 and len(MANDATORY) == 8 and len(BONUS) == 5
    assert len(TS_ITEMS) >= 8
    assert [x[0] for x in TS_ITEMS if x[6] == '安全关键'] == ['TS-06', 'TS-09']
    assert f'{CAP_REQ_T:.1f}' in MANDATORY[4][2]  # M-05 含66.3
    assert f'{PRICE_CAP:,.0f}' in MANDATORY[6][2]  # M-07 含15,960
    # 日历倒排
    assert T0 == S0 - timedelta(days=121)
    assert MILESTONES[1][2] == date(2025, 12, 15)   # 申报截止
    assert MILESTONES[2][2] == date(2025, 12, 29)   # 预审
    assert MILESTONES[3][2] == date(2026, 1, 12)    # 送样
    assert MILESTONES[4][2] == date(2026, 2, 2)     # 检测完成
    assert MILESTONES[5][2] == date(2026, 2, 9) and AUDIT_END == date(2026, 2, 16)
    assert MILESTONES[6][2] == date(2026, 3, 2)     # 定点
    assert MILESTONES[7][2] == date(2026, 3, 16)    # 签约
    assert MILESTONES[8][2] == date(2026, 3, 26)    # 首批到货
    assert BUFFER_D == 6 and BUFFER_D >= 3          # 首批距S0缓冲
    assert len(DOCS) == 8
    print(f'validate OK: 净量{NET_TOTAL_T:.0f}t 采购{ANNUAL_T:.0f}t 月均{MONTHLY_T:.0f}t '
          f'峰值{PEAK_T:.0f}t 门槛{CAP_REQ_T:.1f}t/月 预算{BUDGET:,.0f} 权重Σ100% 首批缓冲{BUFFER_D}d')


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print(f'done tid={TID} annual={ANNUAL_T:.0f}t cap_req={CAP_REQ_T:.1f}t/m budget={BUDGET:,.0f}')


if __name__ == '__main__':
    main()
