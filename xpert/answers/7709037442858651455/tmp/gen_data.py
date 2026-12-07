#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037442858651455 公司战略与年度规划工作流 > 提交公司战略审批（P1，meta_hit=true）
场景：棉朵BloomBaby《2027年度战略规划方案（V1.3）》常规年度报批——报董事会前合规核验。
主线：章程必备材料+前置程序文件+附件清单完整性 → G-01~G-06门禁逐项 → 前置程序版本一致性
      → 报送摘要 vs 测算底稿一致性核对 → 会签路由（战略委/财务委/董事会）→ 审批建议。
与同 s3 姊妹题差异：T5=出海重大事项（升级路径+附条件通过）、T6=预算追加调整（变更门禁+退回重报）；
本题=年度常规报批，核心判例=前置程序版本失效+报送数据勘误→退回补充修正。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = os.path.join(PKG, 'tmp')
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

TID = '7709037442858651455'
D0 = Decimal('0')
CENT = Decimal('0.01')


def D(x):
    return Decimal(str(x))


def q2(x):
    return D(x).quantize(CENT, rounding=ROUND_HALF_UP)


def f2(x):
    return float(q2(x))


def m1(x):
    """万元，1位小数"""
    return f'{q2(x):,.1f}'


def pct(num, den, nd=2):
    return round(float(num) / float(den) * 100, nd)


def npv(rate, invest, cfs):
    """NPV = -invest + Σ CF_t/(1+rate)^t，rate=0.10，3年"""
    r = D(str(rate))
    total = -D(str(invest))
    for t, cf in enumerate(cfs, 1):
        total += D(str(cf)) / ((D('1') + r) ** t)
    return q2(total)


def write_table(ws, title, headers, rows, widths=None, start_row=1):
    write_title(ws, title, len(headers))
    hr = start_row + 1
    for c, h in enumerate(headers, 1):
        ws.cell(row=hr, column=c, value=h)
    style_header(ws, hr, len(headers))
    for r, row in enumerate(rows, hr + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(row=hr + 1, column=1)
    return hr + len(rows) + 1


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


# ======================================================================
# 一、年度目标（GMV，万元）—— 分季度/分渠道/分品类，合计严格闭合
# ======================================================================
GMV_2026 = 44580.0          # 2026年度GMV（预计/基数）
GMV_2027 = 52860.0          # 2027年度GMV目标
GROWTH = GMV_2027 / GMV_2026 - 1   # ≈ +18.56%

Q_GMV = [
    ('Q1', 11240.0), ('Q2', 12680.0), ('Q3', 12540.0), ('Q4', 16400.0),
]
CH_GMV = [
    ('自营电商', 18450.0), ('天猫旗舰店', 14200.0), ('抖音直播', 9860.0),
    ('快手渠道', 4120.0), ('线下门店', 3680.0), ('跨境渠道', 2550.0),
]
CAT_GMV = [
    ('纸尿裤', 18200.0), ('奶粉', 11800.0), ('辅食', 7650.0),
    ('洗护', 6420.0), ('玩具', 5180.0), ('出行装备', 3610.0),
]
assert abs(sum(v for _, v in Q_GMV) - GMV_2027) < 1e-6
assert abs(sum(v for _, v in CH_GMV) - GMV_2027) < 1e-6
assert abs(sum(v for _, v in CAT_GMV) - GMV_2027) < 1e-6
Q4_GMV = dict(Q_GMV)['Q4']
Q4_SHARE = Q4_GMV / GMV_2027          # ≈ 31.02%

# ======================================================================
# 二、财务预测（损益，万元）—— 2026E vs 2027E
# ======================================================================
REV_2026 = 33150.0
REV_2027 = 38240.0
GROSS_MARGIN = D('0.468')             # 毛利率 46.80%
GROSS = q2(D(str(REV_2027)) * GROSS_MARGIN)          # 毛利 ≈ 17,896.3
COST = q2(D(str(REV_2027)) - GROSS)                   # 营业成本 ≈ 20,343.7
SELL_EXP = D('8980.0')
ADMIN_EXP = D('3180.0')
RD_EXP = D('2360.0')
FIN_EXP = D('-60.0')                    # 财务费用（利息收入净额）
OPEX = q2(SELL_EXP + ADMIN_EXP + RD_EXP + FIN_EXP)   # 期间费用 ≈ 14,460.0
OP_PROFIT = q2(GROSS - OPEX)            # 营业利润 ≈ 3,436.3
NONOP = D('86.0')                       # 营业外收支净额
PRE_TAX = q2(OP_PROFIT + NONOP)         # 利润总额 ≈ 3,522.3
TAX_RATE = D('0.25')
TAX = q2(PRE_TAX * TAX_RATE)            # 所得税 ≈ 880.6
NET_2027 = q2(PRE_TAX - TAX)            # 净利润 ≈ 2,641.7
NET_2026 = D('2220.0')
NET_MARGIN = NET_2027 / D(str(REV_2027))            # ≈ 6.91%
REV_GROWTH = REV_2027 / REV_2026 - 1                # ≈ +15.37%
NET_GROWTH = float(NET_2027) / float(NET_2026) - 1  # ≈ +18.99%

# ======================================================================
# 三、战略举措组合（6项：5入选+1暂缓）—— NPV 由分年现金流@10%重算
# ======================================================================
# (编号, 举措, 初始投资, 第1/2/3年经营现金流, 状态, 暂缓原因)
DISCOUNT = D('0.10')
# (编号, 举措, 初始投资, CF3年, 状态, 备注, NPV, 静态回收期)
INITIATIVES = []
for code, name, invest, cfs, status, note in [
    ('A', '品类纵深：高端奶粉/有机辅食/敏感肌洗护扩容', 2600.0, [1150.0, 1680.0, 2050.0], '入选', ''),
    ('B', '内容电商升级：抖音/快手直播与短视频矩阵', 2200.0, [-150.0, 1300.0, 1900.0], '入选', ''),
    ('C', '线下门店焕新：「棉朵之家」86店改造', 1700.0, [560.0, 890.0, 1120.0], '入选', ''),
    ('D', '私域会员体系：全渠道会员与复购', 900.0, [480.0, 620.0, 750.0], '入选', ''),
    ('E', '供应链数字化：智能仓与履约时效', 1500.0, [640.0, 880.0, 1060.0], '入选', ''),
    ('F', '新品类孵化：孕产期营养与孕妈洗护', 1000.0, [-470.0, 620.0, 800.0], '暂缓', '基准NPV<0且静态回收期>3年，列入2028储备'),
]:
    it_npv = npv(DISCOUNT, invest, cfs)
    it_pb = round(invest / (sum(cfs) / 3.0), 2)
    INITIATIVES.append((code, name, invest, cfs, status, note, it_npv, it_pb))

SELECTED = [it for it in INITIATIVES if it[4] == '入选']
DEFERRED = [it for it in INITIATIVES if it[4] == '暂缓']
INVEST_TOTAL = q2(sum(D(str(it[2])) for it in SELECTED))          # 8,900
NPV_TOTAL = q2(sum(it[6] for it in SELECTED))                      # ≈ 3,144.1
CF1_TOTAL = q2(sum(D(str(it[3][0])) for it in SELECTED))           # 2,680
CASH_NEED_Y1 = q2(INVEST_TOTAL - CF1_TOTAL)                        # 首年净现金消耗 ≈ 6,220
CASH_AVAIL = D('8000.0')                                           # 可用战略现金上限
NPV_ALL = q2(sum(it[6] for it in INITIATIVES))
assert INVEST_TOTAL == D('8900.0')
assert NPV_TOTAL > 0
assert CASH_NEED_Y1 <= CASH_AVAIL

# ======================================================================
# 四、预算分配（预算盘子 9,500万）—— 部门归口合计=盘子
# ======================================================================
BUDGET_POOL = D('9500.0')
BUDGET_DEPT = [
    ('品类商品中心', 2600.0, '举措A'),
    ('渠道运营中心', 2200.0, '举措B'),
    ('线下零售中心', 1700.0, '举措C'),
    ('用户运营中心', 900.0, '举措D'),
    ('供应链中心', 1500.0, '举措E'),
    ('战略投资管理部', 600.0, '机动金/PMO'),
]
BUDGET_ALLOC_TOTAL = q2(sum(D(str(v)) for _, v, _ in BUDGET_DEPT))
assert BUDGET_ALLOC_TOTAL == BUDGET_POOL
DEPT_OF_INIT = {'A': '品类商品中心', 'B': '渠道运营中心', 'C': '线下零售中心',
                'D': '用户运营中心', 'E': '供应链中心'}
for it in SELECTED:
    dept_amt = [v for n, v, t in BUDGET_DEPT if t == f'举措{it[0]}']
    assert len(dept_amt) == 1 and D(str(dept_amt[0])) == D(str(it[2])), (it[0], dept_amt)

# ======================================================================
# 五、竞争位置评估（6品类得分）—— 弱势品类须有处置
# ======================================================================
COMP_SCORES = [
    ('纸尿裤', 78.5, '领先位置', '维持份额与利润双提升'),
    ('奶粉', 72.3, '有竞争力', '高端化与HMO/有机配方差异化'),
    ('辅食', 68.4, '有竞争力', '有机辅食与年龄段细分'),
    ('洗护', 61.2, '中游跟随', '敏感肌专研线收缩低效SKU'),
    ('玩具', 55.8, '中游跟随', 'IP联名与安全认证溢价'),
    ('出行装备', 48.6, '弱势', '收缩SKU至核心3个+退出低效渠道，2027年内止损'),
]
WEAK_CATS = [c for c in COMP_SCORES if c[1] < 50.0]
assert [c[0] for c in WEAK_CATS] == ['出行装备']

# ======================================================================
# 六、风险登记（8条，四要素）
# ======================================================================
RISKS = [
    ('R-01', '奶粉原料（乳清蛋白/乳糖）国际价格大幅波动', '高', '供应链中心',
     '年度锁价协议覆盖70%用量+国产替代双源采购', '原料价格环比上涨超12%'),
    ('R-02', '抖音/快手平台流量与佣金政策调整', '高', '渠道运营中心',
     '多平台预算配比+自营私域沉淀降低单平台依赖', '单平台佣金率上调超2pct或流量下降20%'),
    ('R-03', '高端奶粉赛道竞品价格战', '中', '商品中心',
     '差异化配方（HMO/有机）+会员权益对冲', '竞品同规格产品降价超10%'),
    ('R-04', '线下门店客流持续下滑', '高', '线下零售中心',
     '门店焕新+社区团购联动+坪效考核', '季度门店客流同比下降超8%'),
    ('R-05', '供应链履约时效与破损率超标', '中', '供应链中心',
     '区域仓前置+承运商KPI考核', '48小时履约率低于92%'),
    ('R-06', '跨境市场监管政策变化', '中', '海外运营中心',
     '本地合规顾问+多市场分散布局', '目标市场出台新准入限制'),
    ('R-07', '核心岗位人才流失（商品/供应链）', '中', '人力资源部',
     '股权激励+关键岗位AB角', '核心岗位年离职率超10%'),
    ('R-08', '食品安全舆情事件', '低', '质量管理部',
     '全链路溯源+应急预案季度演练', '出现食品安全投诉或媒体报道'),
]
assert len(RISKS) == 8

# ======================================================================
# 七、版本与前置程序（核心判例：V1.3报送 vs V1.2审议 → 前置程序失效）
# ======================================================================
SUBMIT_VER = 'V1.3'
REVIEW_VER = 'V1.2'
SUBMIT_DATE = '2026-11-20'
SUBMIT_FINAL_DATE = '2026-11-28'
VERSION_CHANGES = [
    ('VC-01', '渠道预算分配调整', '天猫旗舰店-200万、抖音直播+200万（渠道运营中心内部结构调整，总额不变）'),
    ('VC-02', '风险登记变更', '新增「线下门店客流持续下滑」风险条目并细化触发条件'),
    ('VC-03', 'Q4目标调整', 'Q4单季GMV目标由16,200万调整为16,400万'),
]
PRELIM = [
    ('P-01', '战略发展委员会前置审议会议纪要', '2026-11-05', REVIEW_VER, '战略发展委员会', '前置审议通过（对V1.2）'),
    ('P-02', '总经理办公会审议会议纪要', '2026-11-10', REVIEW_VER, '总经理办公室', '审议通过（对V1.2）'),
    ('P-03', '财务委员会预算审议意见', '2026-11-12', REVIEW_VER, '财务委员会', '预算方案审议通过（对V1.2）'),
]

# ======================================================================
# 八、审批材料清单（13项：章程必备6+前置程序3+附件4）
# ======================================================================
MATERIALS = [
    ('B-01', '2027年度战略规划方案正文', '章程必备', SUBMIT_VER, '战略部', '2026-11-28', '方案七要素：愿景/目标/市场研判/举措/预算/风险/评估机制'),
    ('B-02', '2026年度战略执行回顾与评估报告', '章程必备', 'V1.0', '战略部', '2026-11-28', '上年度目标达成率与偏差分析'),
    ('B-03', '行业趋势与市场规模分析报告', '章程必备', 'V1.1', '战略情报组', '2026-11-28', '母婴电商行业增速区间与竞争格局'),
    ('B-04', '财务预测与预算测算底稿', '章程必备', 'V1.3', '财务部', '2026-11-28', '损益预测+举措投资+预算分配勾稽'),
    ('B-05', '风险评估与应对预案', '章程必备', 'V1.3', '风险管理部', '2026-11-28', '8条风险四要素登记'),
    ('B-06', '信息披露与关联交易声明', '章程必备', 'V1.3', '法务合规部', '2026-11-28', '无未披露关联交易声明'),
    ('Q-01', '战略发展委员会前置审议会议纪要', '前置程序', REVIEW_VER, '战略发展委员会', '2026-11-05', '对应版本V1.2'),
    ('Q-02', '总经理办公会审议会议纪要', '前置程序', REVIEW_VER, '总经理办公室', '2026-11-10', '对应版本V1.2'),
    ('Q-03', '财务委员会预算审议意见', '前置程序', REVIEW_VER, '财务委员会', '2026-11-12', '对应版本V1.2'),
    ('F-01', '战略举措组合测算明细', '附件清单', SUBMIT_VER, '战略部', '2026-11-28', '6举措NPV/现金流/回收期（对应附件03）'),
    ('F-02', '分渠道与品类GMV拆分表', '附件清单', SUBMIT_VER, '战略部', '2026-11-28', '季度/渠道/品类三维拆分（对应附件02）'),
    ('F-03', '分季度财务预测明细', '附件清单', SUBMIT_VER, '财务部', '2026-11-28', '季度损益预测（对应附件02/03）'),
    ('F-04', '里程碑与责任矩阵', '附件清单', SUBMIT_VER, 'PMO', '2026-11-28', '关键节点/责任部门/交付物'),
]
N_MATERIALS = len(MATERIALS)
assert N_MATERIALS == 13

# ======================================================================
# 九、门禁规则 G-01~G-06 与会签路由（附件04）
# ======================================================================
GATES = [
    ('G-01', '方案要素与上游成果完整性',
     '方案正文含章程七要素；竞争位置评估覆盖全部6品类；得分<50弱势品类须给出处置方案',
     'B-01/附件03竞争评估'),
    ('G-02', '前置程序有效性',
     '报送定稿版本须与前置审议版本一致；发生预算分配/风险条目/目标数值变更属实质变更，须重新履行战略发展委员会前置审议并同步更新相关纪要',
     'Q-01~Q-03/版本变更记录/管理办法'),
    ('G-03', '目标合理性',
     '年度GMV增速∈行业可比区间[5%,25%]；净利率≥对标下限5.0%；Q4单季占比≤35%',
     '附件02目标/附件04阈值'),
    ('G-04', '财务测算合规',
     '战略专项预算分配合计=盘子9,500万（BR-01总盘子约束）；入选组合初始投资≤授权阈值；基准NPV合计>0；首年净现金消耗≤可用战略现金8,000万',
     'B-04/附件03预算与举措明细'),
    ('G-05', '风险登记完整性',
     '风险登记册≥8条，每条含风险等级、责任部门、缓释措施、触发条件四要素',
     'B-05/附件05风险登记'),
    ('G-06', '会签与一致性',
     '会签表覆盖门禁要求的责任部门；报送摘要关键数字与上游明细一致',
     '附件04会签矩阵/附件05报送稿 vs 附件03'),
]
SIGNOFF = [
    ('战略目标与举措组合', '战略发展委员会、董事会战略与发展委员会', '年度目标与举措须经战略条线前置审议与董事会专门委员会审议'),
    ('财务预测与预算', '财务委员会、财务部', '预算总额与分配须财务委员会审议，财务部复核测算'),
    ('风险预案', '风险管理委员会、各风险责任部门', '高等级风险须责任部门确认缓释可行性'),
    ('合规与关联交易', '法务合规部、董事会办公室', '信息披露与关联交易声明须法务合规部核验'),
]
APPROVAL_LEVEL = '董事会'   # 年度战略规划属章程规定董事会职权；无对外投资/新增板块→不触发股东大会

# ======================================================================
# 十、报送稿埋点（附件05 与权威明细不一致处）—— 4处
# ======================================================================
# 权威值来自附件03/02；报送值为战略部报送稿写入值
REPORT_ERRORS = [
    # (核对项, 报送值, 权威值, 单位, 说明)
    ('入选组合初始投资合计', 9200.0, float(INVEST_TOTAL), '万元',
     '报送=A2,600+B2,200+C1,700+D900+E1,500误加总为9,200；权威=8,900'),
    ('战略专项预算分配合计', 9700.0, float(BUDGET_ALLOC_TOTAL), '万元',
     '报送9,700>盘子9,500超200万，违反BR-01；权威=9,500'),
    ('奶粉品类2027目标GMV', 12400.0, 11800.0, '万元',
     '报送12,400 vs 明细11,800，差+600'),
    ('Q4单季GMV', 17600.0, Q4_GMV, '万元',
     '报送17,600 vs 明细16,400，差+1,200；致分季度合计54,060与年度52,860不勾稽'),
]
REPORT_CONSISTENT = [
    ('年度GMV目标', GMV_2027, '万元'),
    ('GMV同比增速', round(GROWTH * 100, 2), '%'),
    ('营业收入', REV_2027, '万元'),
    ('毛利率', round(float(GROSS) / REV_2027 * 100, 2), '%'),
    ('净利润', float(NET_2027), '万元'),
    ('净利率', round(float(NET_MARGIN) * 100, 2), '%'),
    ('入选举措数量', len(SELECTED), '项'),
    ('入选组合基准NPV合计', float(NPV_TOTAL), '万元'),
    ('预算盘子', float(BUDGET_POOL), '万元'),
    ('风险登记条数', len(RISKS), '条'),
]

# ======================================================================
# 十一、里程碑与责任矩阵（F-04）
# ======================================================================
MILESTONES = [
    ('MS-01', '2026-12-05', 'V1.3方案董事会审议', '董事会办公室', '待审议'),
    ('MS-02', '2026-12-12', '前置程序补正完成（若退回）', '战略发展委员会', '更新后纪要'),
    ('MS-03', '2026-12-20', '2027年度预算正式下达', '财务部', '预算批复'),
    ('MS-04', '2027-01-31', '举措A/B启动并完成首月里程碑', '品类商品中心/渠道运营中心', '月度经营分析'),
    ('MS-05', '2027-06-30', '举措C门店改造50%完成', '线下零售中心', '改造验收单'),
    ('MS-06', '2027-09-30', '举措E智能仓一期投产', '供应链中心', '投产报告'),
    ('MS-07', '2027-12-31', '2027年度目标达成评估', '战略部', '年度评估报告'),
]

# ======================================================================
# 十二、附件01 审批材料清单与节点要求
# ======================================================================
def build_attachment1():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '材料清单'
    rows = [[m[0], m[1], m[2], m[3], m[4], m[5], m[6]] for m in MATERIALS]
    write_table(ws, '附件01-1 审批材料清单（章程必备+前置程序+附件，共13项）',
                ['编号', '材料名称', '类别', '版本', '责任部门', '报送日期', '内容要点'], rows,
                [8, 40, 12, 12, 16, 14, 62])

    ws = wb.create_sheet('节点要求')
    rows = [
        ('ND-01', '报送截止', '每年11月30日前报董事会办公室，逾期顺延至下一次董事会会议'),
        ('ND-02', '会签时限', '会签部门自收文之日起5个工作日内反馈，逾期视为同意'),
        ('ND-03', '补正规则', '门禁不通过项须在5个工作日内补正后重新提交，重新提交重新起算会签时限'),
        ('ND-04', '版本一致性', '报送定稿版本须与前置审议版本一致；发生预算分配/风险条目/目标数值变更属实质变更，须重新履行战略发展委员会前置审议并同步更新总办会与财委会纪要'),
        ('ND-05', '受理前置', '章程必备材料与前置程序文件缺失即不予受理；材料齐备但程序失效的退回补正'),
        ('ND-06', '留痕要求', '审批核验全过程留痕，门禁判定与一致性差异须可追溯到附件数据'),
    ]
    write_table(ws, '附件01-2 审批节点与程序要求', ['编号', '事项', '要求'], rows, [10, 18, 100])
    save_wb(wb, os.path.join(ATT, '附件01_审批材料清单与节点要求.xlsx'))


# ======================================================================
# 十三、附件02 战略目标与财务预测
# ======================================================================
def build_attachment2():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '年度目标总表'
    rows = [
        ('GMV（万元）', m1(GMV_2026), m1(GMV_2027), f'{GROWTH*100:+.2f}%', '2026E→2027目标'),
        ('营业收入（万元）', m1(REV_2026), m1(REV_2027), f'{REV_GROWTH*100:+.2f}%', '损益口径'),
        ('毛利率', '-', f'{float(GROSS)/REV_2027*100:.2f}%', '2026E 46.80%→2027E 46.80%', '持平'),
        ('净利润（万元）', m1(NET_2026), m1(NET_2027), f'{NET_GROWTH*100:+.2f}%', '2026E→2027E'),
        ('净利率', '-', f'{float(NET_MARGIN)*100:.2f}%', '对标下限5.0%', '达标'),
    ]
    write_table(ws, '附件02-1 2027年度战略目标总表（2026E→2027E）',
                ['指标', '2026E', '2027E/目标', '同比', '口径/说明'], rows, [18, 14, 16, 12, 40])

    ws = wb.create_sheet('分季度GMV')
    rows = []
    for q, v in Q_GMV:
        rows.append([q, m1(v), f'{v/GMV_2027*100:.2f}%'])
    rows.append(['合计', m1(GMV_2027), '100.00%'])
    write_table(ws, '附件02-2 分季度GMV目标（万元）', ['季度', 'GMV目标', '占比'], rows, [10, 16, 12])

    ws = wb.create_sheet('分渠道GMV')
    rows = []
    for ch, v in CH_GMV:
        rows.append([ch, m1(v), f'{v/GMV_2027*100:.2f}%'])
    rows.append(['合计', m1(GMV_2027), '100.00%'])
    write_table(ws, '附件02-3 分渠道GMV目标（万元）', ['渠道', 'GMV目标', '占比'], rows, [14, 16, 12])

    ws = wb.create_sheet('分品类GMV')
    rows = []
    for cat, v in CAT_GMV:
        rows.append([cat, m1(v), f'{v/GMV_2027*100:.2f}%'])
    rows.append(['合计', m1(GMV_2027), '100.00%'])
    write_table(ws, '附件02-4 分品类GMV目标（万元）', ['品类', 'GMV目标', '占比'], rows, [12, 16, 12])

    ws = wb.create_sheet('财务预测摘要')
    rows = [
        ('营业收入', m1(REV_2027)),
        ('减：营业成本', m1(COST)),
        ('毛利', m1(GROSS)),
        ('毛利率', f'{float(GROSS)/REV_2027*100:.2f}%'),
        ('减：销售费用', m1(SELL_EXP)),
        ('减：管理费用', m1(ADMIN_EXP)),
        ('减：研发费用', m1(RD_EXP)),
        ('减：财务费用', m1(FIN_EXP)),
        ('期间费用合计', m1(OPEX)),
        ('营业利润', m1(OP_PROFIT)),
        ('加：营业外收支净额', m1(NONOP)),
        ('利润总额', m1(PRE_TAX)),
        ('减：所得税（25%）', m1(TAX)),
        ('净利润', m1(NET_2027)),
        ('净利率', f'{float(NET_MARGIN)*100:.2f}%'),
    ]
    write_table(ws, '附件02-5 2027年度财务预测摘要（万元）', ['损益项目', '金额'], rows, [30, 18])
    save_wb(wb, os.path.join(ATT, '附件02_战略目标与财务预测.xlsx'))


# ======================================================================
# 十四、附件03 上游成果明细（权威数据）
# ======================================================================
def build_attachment3():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '竞争位置评估'
    rows = [[c[0], c[1], c[2], c[3]] for c in COMP_SCORES]
    write_table(ws, '附件03-1 竞争位置评估明细（6品类，得分0-100）',
                ['品类', '竞争得分', '位置分档', '处置/策略说明'], rows, [12, 12, 14, 70])

    ws = wb.create_sheet('举措组合测算')
    rows = []
    for it in INITIATIVES:
        rows.append([it[0], it[1], m1(it[2]), m1(it[3][0]), m1(it[3][1]), m1(it[3][2]),
                     m1(it[6]), f'{it[7]:.2f}', it[4], it[5] if it[5] else '—'])
    rows.append(['合计(入选A~E)', '5项', m1(INVEST_TOTAL), m1(CF1_TOTAL),
                 m1(sum(it[3][1] for it in SELECTED)), m1(sum(it[3][2] for it in SELECTED)),
                 m1(NPV_TOTAL), '—', '入选', '暂缓F列入2028储备'])
    rows.append(['合计(全部6项)', '6项', m1(sum(D(str(it[2])) for it in INITIATIVES)),
                 m1(sum(D(str(it[3][0])) for it in INITIATIVES)),
                 m1(sum(D(str(it[3][1])) for it in INITIATIVES)),
                 m1(sum(D(str(it[3][2])) for it in INITIATIVES)),
                 m1(NPV_ALL), '—', '含暂缓', '—'])
    write_table(ws, '附件03-2 战略举措组合测算明细（NPV=基准@10%/3年，万元）',
                ['编号', '举措', '初始投资', '第1年CF', '第2年CF', '第3年CF', '基准NPV', '静态回收期(年)', '状态', '备注'],
                rows, [8, 44, 12, 12, 12, 12, 12, 16, 10, 30])

    ws = wb.create_sheet('预算分配明细')
    rows = []
    for name, amt, tag in BUDGET_DEPT:
        rows.append([name, m1(amt), tag, f'{float(amt)/float(BUDGET_POOL)*100:.2f}%'])
    rows.append(['合计', m1(BUDGET_ALLOC_TOTAL), '盘子9,500万', '100.00%'])
    write_table(ws, '附件03-3 战略专项预算分配明细（万元，预算盘子9,500万）',
                ['归口部门', '分配金额', '对应举措/用途', '占比'], rows, [18, 14, 22, 12])

    ws = wb.create_sheet('财务预测底稿')
    rows = [
        ('GMV_2027', m1(GMV_2027), '分季度/渠道/品类三维拆分见附件02，合计闭合'),
        ('营业收入REV_2027', m1(REV_2027), 'GMV×综合确认率72.36%（自营+平台佣金混合口径）'),
        ('毛利GROSS', m1(GROSS), f'REV×毛利率{float(GROSS_MARGIN)*100:.2f}%'),
        ('营业成本COST', m1(COST), 'REV-GROSS'),
        ('期间费用OPEX', m1(OPEX), '销售+管理+研发+财务'),
        ('营业利润', m1(OP_PROFIT), 'GROSS-OPEX'),
        ('利润总额', m1(PRE_TAX), '营业利润+营业外净额86'),
        ('净利润', m1(NET_2027), '利润总额×(1-25%)'),
        ('首年净现金消耗', m1(CASH_NEED_Y1), '入选组合初始投资-首年经营现金流合计'),
        ('可用战略现金', m1(CASH_AVAIL), '门禁G-04约束上限'),
    ]
    write_table(ws, '附件03-4 财务预测底稿（权威口径，万元）', ['项目', '金额/值', '计算说明'], rows, [22, 16, 70])

    ws = wb.create_sheet('里程碑责任矩阵')
    rows = [[m[0], m[1], m[2], m[3], m[4]] for m in MILESTONES]
    write_table(ws, '附件03-5 里程碑与责任矩阵（F-04）', ['编号', '计划日期', '里程碑', '责任部门', '交付物'], rows,
                [10, 14, 40, 30, 24])
    save_wb(wb, os.path.join(ATT, '附件03_上游成果明细.xlsx'))


# ======================================================================
# 十五、附件04 审批门禁规则与会签路由
# ======================================================================
def build_attachment4():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '门禁规则'
    rows = [[g[0], g[1], g[2], g[3]] for g in GATES]
    write_table(ws, '附件04-1 审批门禁规则 G-01~G-06', ['门禁', '主题', '判定规则', '依据材料'], rows,
                [8, 24, 100, 30])

    ws = wb.create_sheet('会签矩阵')
    rows = [[s[0], s[1], s[2]] for s in SIGNOFF]
    write_table(ws, '附件04-2 会签路由矩阵', ['审批事项', '会签部门', '会签要求'], rows, [26, 50, 70])

    ws = wb.create_sheet('审批层级规则')
    rows = [
        ('AR-01', '年度战略规划', '属公司章程规定的董事会职权，须经董事会审议批准；前置程序为战略发展委员会审议+总经理办公会审议+财务委员会预算审议'),
        ('AR-02', '终审层级判定', '年度战略规划终审=董事会；若涉及单项对外投资>净资产5%或新增业务板块→升级股东大会'),
        ('AR-03', '本案适用', '本方案无对外投资、无新增业务板块，单项举措投资最大2,600万<阈值→终审=董事会，不触发股东大会'),
        ('AR-04', '会签时限', '会签部门5个工作日内反馈，逾期视为同意；门禁不通过项补正后重新起算'),
        ('AR-05', '补正规则', '退回补充项须在5个工作日内补正后重新提交，已通过门禁不受影响'),
    ]
    write_table(ws, '附件04-3 审批层级与时限规则', ['规则号', '主题', '内容'], rows, [10, 22, 110])

    ws = wb.create_sheet('目标合理性阈值')
    rows = [
        ('TH-01', 'GMV增速区间', '[5%, 25%]', '行业母婴电商可比增速区间', '本案+18.56%→达标'),
        ('TH-02', '净利率下限', '≥5.0%', '母婴电商对标下限', '本案6.91%→达标'),
        ('TH-03', 'Q4单季占比上限', '≤35%', '旺季集中度控制', '本案31.02%→达标'),
        ('TH-04', '预算盘子', '9,500万', 'BR-01战略专项投资总盘子约束', '权威分配合计=9,500→达标'),
        ('TH-05', '首年净现金消耗上限', '≤8,000万', '可用战略现金约束', '本案6,220万→达标'),
        ('TH-06', '基准NPV', '>0', '入选组合价值门槛', '本案3,144.1万→达标'),
    ]
    write_table(ws, '附件04-4 门禁量化阈值', ['阈值号', '指标', '阈值', '依据', '本案判定'], rows, [10, 26, 16, 50, 26])
    save_wb(wb, os.path.join(ATT, '附件04_审批门禁规则与会签路由.xlsx'))


# ======================================================================
# 十六、附件05 审批报送摘要与风险登记（含4处埋点）
# ======================================================================
def build_attachment5():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '报送摘要'
    rows = [
        ('方案名称', '棉朵BloomBaby 2027年度战略规划方案'),
        ('报送版本', f'{SUBMIT_VER}（{SUBMIT_DATE}定稿，{SUBMIT_FINAL_DATE}报送）'),
        ('报送部门', '战略部'),
        ('年度GMV目标（万元）', m1(GMV_2027)),
        ('GMV同比增速', f'{GROWTH*100:+.2f}%'),
        ('营业收入（万元）', m1(REV_2027)),
        ('毛利率', f'{float(GROSS)/REV_2027*100:.2f}%'),
        ('净利润（万元）', m1(NET_2027)),
        ('净利率', f'{float(NET_MARGIN)*100:.2f}%'),
        ('入选战略举措', 'A/B/C/D/E共5项'),
        ('入选组合基准NPV合计（万元）', m1(NPV_TOTAL)),
        ('入选组合初始投资合计（万元）', m1(REPORT_ERRORS[0][1])),
        ('战略专项预算分配合计（万元）', m1(REPORT_ERRORS[1][1])),
        ('奶粉品类2027目标GMV（万元）', m1(REPORT_ERRORS[2][1])),
        ('Q4单季GMV（万元）', m1(REPORT_ERRORS[3][1])),
        ('预算盘子（万元）', m1(BUDGET_POOL)),
        ('风险登记条数', str(len(RISKS))),
    ]
    write_table(ws, '附件05-1 战略部报送摘要（报董事会前核验稿）', ['项目', '报送值'], rows, [34, 60])

    ws = wb.create_sheet('材料报送状态')
    rows = [[m[0], m[1], m[2], '已报送', m[5]] for m in MATERIALS]
    write_table(ws, '附件05-2 报送材料状态（13项）', ['编号', '材料名称', '类别', '状态', '报送日期'], rows,
                [8, 40, 12, 10, 14])

    ws = wb.create_sheet('版本与程序信息')
    rows = [
        ('方案报送版本', f'{SUBMIT_VER}', SUBMIT_DATE),
        ('前置审议版本', REVIEW_VER, '战略发展委员会/总办会/财委会纪要对应版本'),
        ('版本变更记录', 'V1.2→V1.3共3项实质变更', '见下'),
    ]
    for vc in VERSION_CHANGES:
        rows.append((vc[0], vc[1], vc[2]))
    write_table(ws, '附件05-3 版本与前置程序信息', ['项目', '内容', '说明'], rows, [18, 30, 90])

    ws = wb.create_sheet('风险登记摘要')
    rows = [[r[0], r[1], r[2], r[3], r[4], r[5]] for r in RISKS]
    write_table(ws, '附件05-4 风险登记册（8条，四要素）',
                ['编号', '风险事项', '等级', '责任部门', '缓释措施', '触发条件'], rows,
                [8, 40, 8, 18, 56, 40])
    save_wb(wb, os.path.join(ATT, '附件05_审批报送摘要与风险登记.xlsx'))


# ======================================================================
# 十七、交付物《2027年度战略规划审批提交包》
# ======================================================================
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = '材料完整性核验'
    rows = [[m[0], m[1], m[2], m[3], '已报送', '齐备'] for m in MATERIALS]
    rows.append(['合计', f'{N_MATERIALS}项必需材料', '—', '—', '全部报送', '材料完整性满足'])
    write_table(ws, '材料完整性核验（13项：章程必备6+前置程序3+附件4）',
                ['编号', '材料名称', '类别', '版本', '报送状态', '核验结论'], rows,
                [8, 40, 12, 12, 12, 18])

    ws = wb.create_sheet('前置程序与版本核验')
    rows = [
        ('报送定稿版本', f'{SUBMIT_VER}', SUBMIT_DATE, '战略部报送'),
        ('前置审议版本', REVIEW_VER, '战略发展委员会/总办会/财委会纪要对应', '三份纪要均为V1.2'),
        ('版本一致性', '不一致', '报送V1.3 ≠ 审议V1.2', '须重新履行前置程序'),
    ]
    for vc in VERSION_CHANGES:
        rows.append((vc[0], vc[1], vc[2], '实质变更'))
    write_table(ws, '前置程序与版本一致性核验', ['项目', '内容', '说明', '判定'], rows,
                [18, 26, 80, 18])

    ws = wb.create_sheet('门禁评估G1-G6')
    gate_results = [
        ('G-01', '方案要素与上游成果完整性', '通过',
         '方案七要素齐全；竞争评估6品类全覆盖；弱势品类出行装备48.6有处置方案（收缩SKU+退出低效渠道）'),
        ('G-02', '前置程序有效性', '不通过',
         '报送V1.3与审议V1.2不一致；V1.2→V1.3发生3项实质变更（预算调整/风险新增/目标调整）未重新履行前置审议'),
        ('G-03', '目标合理性', '通过',
         'GMV增速+18.56%∈[5%,25%]；净利率6.91%≥5.0%；Q4占比31.02%≤35%'),
        ('G-04', '财务测算合规', '不通过',
         '报送预算分配合计9,700万>盘子9,500万超200万违反BR-01；权威明细=9,500万'),
        ('G-05', '风险登记完整性', '通过',
         '8条风险均含等级/责任部门/缓释措施/触发条件四要素，满足≥8条要求'),
        ('G-06', '会签与一致性', '不通过',
         '材料齐备、会签覆盖，但报送摘要4处关键数字与上游明细不一致'),
    ]
    write_table(ws, '门禁评估结果（G-01~G-06）',
                ['门禁', '主题', '判定', '证据/说明'], gate_results, [8, 30, 10, 100])

    ws = wb.create_sheet('一致性核对差异')
    rows = []
    for e in REPORT_ERRORS:
        rows.append([e[0], m1(e[1]), m1(e[2]), f'{float(e[1])-float(e[2]):+.1f}', e[4]])
    write_table(ws, '一致性核对差异清单（报送稿 vs 附件03明细，4处）',
                ['核对项', '报送值(万元)', '权威值(万元)', '差异', '说明'], rows, [30, 16, 16, 12, 70])
    ws2 = wb.create_sheet('一致项清单')
    rows = [[c[0], str(c[1]), c[2]] for c in REPORT_CONSISTENT]
    write_table(ws2, '一致性核对一致项（10项）', ['核对项', '核对值', '单位'], rows, [24, 16, 10])

    ws = wb.create_sheet('会签路由')
    rows = [[s[0], s[1], s[2]] for s in SIGNOFF]
    rows.append(['终审层级', APPROVAL_LEVEL, '年度战略规划属章程规定董事会职权；无对外投资/新增板块→不触发股东大会'])
    write_table(ws, '会签路由与审批层级', ['审批事项/层级', '会签部门/结论', '说明'], rows, [26, 50, 80])

    ws = wb.create_sheet('审批建议')
    rows = [
        ('审批建议', '退回补充修正后重新提交'),
        ('理由', 'G-02前置程序有效性、G-04财务测算合规、G-06会签与一致性三项不通过；G-02为程序性失效（版本变更未重新审议），G-04/G-06由报送数据错误引起'),
        ('修正清单①', '重新履行前置程序：战略发展委员会对V1.3重新审议并同步更新总经理办公会/财务委员会纪要（或将V1.3回退至V1.2口径）'),
        ('修正清单②', '修正4处报送数据：①组合初始投资9,200→8,900万；②预算分配合计9,700→9,500万；③奶粉GMV 12,400→11,800万；④Q4 GMV 17,600→16,400万'),
        ('不受影响项', 'G-01/03/05已通过门禁不受影响；修正后复评可进入会签流程'),
        ('会签提示', '退回补正期间不进入会签；补正完成并复评通过后按会签矩阵流转至董事会审议'),
    ]
    write_table(ws, '审批建议与修正清单', ['项目', '内容'], rows, [20, 120])
    save_wb(wb, os.path.join(DEL, '棉朵BloomBaby2027年度战略规划审批提交包.xlsx'))


# ======================================================================
# 十八、stats.json
# ======================================================================
def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby《2027年度战略规划方案V1.3》常规年度报批：材料完整性+前置程序版本+G-01~G-06门禁+报送一致性+会签路由',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包ability文本5个条目去[5/6]后缀，pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'period': {'plan_year': 2027, 'approval_base_date': SUBMIT_FINAL_DATE,
                   'submit_version': SUBMIT_VER, 'review_version': REVIEW_VER},
        'materials': {'total': N_MATERIALS,
                      'charter': sum(1 for m in MATERIALS if m[2] == '章程必备'),
                      'prelim': sum(1 for m in MATERIALS if m[2] == '前置程序'),
                      'attach': sum(1 for m in MATERIALS if m[2] == '附件清单'),
                      'all_submitted': True},
        'targets': {
            'gmv_2026': GMV_2026, 'gmv_2027': GMV_2027,
            'gmv_growth_pct': round(GROWTH * 100, 2),
            'q4_share_pct': round(Q4_SHARE * 100, 2),
            'rev_2027': REV_2027, 'gross_margin_pct': round(float(GROSS) / REV_2027 * 100, 2),
            'net_profit_2027': float(NET_2027), 'net_margin_pct': round(float(NET_MARGIN) * 100, 2),
            'quarterly': {q: v for q, v in Q_GMV},
            'channels': {c: v for c, v in CH_GMV},
            'categories': {c: v for c, v in CAT_GMV},
        },
        'initiatives': {
            'selected': [{'code': it[0], 'name': it[1], 'invest': it[2], 'cf': it[3],
                          'npv': float(it[6]), 'payback': it[7]} for it in SELECTED],
            'deferred': [{'code': it[0], 'name': it[1], 'invest': it[2], 'cf': it[3],
                          'npv': float(it[6]), 'payback': it[7], 'reason': it[5]} for it in DEFERRED],
            'invest_total': float(INVEST_TOTAL),
            'npv_total': float(NPV_TOTAL),
            'cf1_total': float(CF1_TOTAL),
            'cash_need_y1': float(CASH_NEED_Y1),
            'cash_avail': float(CASH_AVAIL),
            'discount_rate': 0.10,
        },
        'budget': {'pool': float(BUDGET_POOL), 'alloc_total': float(BUDGET_ALLOC_TOTAL),
                   'by_dept': {n: v for n, v, _ in BUDGET_DEPT}},
        'competition': {c[0]: {'score': c[1], 'tier': c[2], 'action': c[3]} for c in COMP_SCORES},
        'risks': {'count': len(RISKS),
                  'by_level': {lv: sum(1 for r in RISKS if r[2] == lv) for lv in ('高', '中', '低')}},
        'version': {'submit': SUBMIT_VER, 'review': REVIEW_VER,
                    'changes': [{'code': v[0], 'item': v[1], 'desc': v[2]} for v in VERSION_CHANGES],
                    'prelim': [{'code': p[0], 'doc': p[1], 'date': p[2], 'version': p[3]} for p in PRELIM]},
        'gates': {'G-01': '通过', 'G-02': '不通过', 'G-03': '通过',
                  'G-04': '不通过', 'G-05': '通过', 'G-06': '不通过'},
        'discrepancies': [{'item': e[0], 'reported': e[1], 'authoritative': e[2],
                           'diff': float(e[1]) - float(e[2])} for e in REPORT_ERRORS],
        'consistent_items': len(REPORT_CONSISTENT),
        'signoff': {'departments': [s[1] for s in SIGNOFF], 'final_level': APPROVAL_LEVEL,
                    'triggers_shareholders': False},
        'verdict': '退回补充修正后重新提交',
    }
    path = os.path.join(TMP, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    print('write stats.json', os.path.getsize(path))


def main():
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print('DONE', TID,
          'materials', N_MATERIALS,
          'invest', float(INVEST_TOTAL),
          'npv', float(NPV_TOTAL),
          'cash_y1', float(CASH_NEED_Y1),
          'gmv_growth', f'{GROWTH*100:+.2f}%')
    print('NPV_ALL', float(NPV_ALL), 'CF1', float(CF1_TOTAL))


if __name__ == '__main__':
    main()
