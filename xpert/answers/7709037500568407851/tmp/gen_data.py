#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037500568407851 评估商品安全风险（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby BF-150奶瓶消毒后仍有异味客诉，按微生物检测×婴儿脆弱度×使用频次×后果矩阵评估。
# 主线为微生物风险；不扩展到玩具窒息或化学残留。
import json, os, sys, datetime as dt
from collections import OrderedDict
from statistics import median
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
BASE_DATE = '2026-01-18'
WINDOW = '2025-12-20~2026-01-15'
EVENT = 'MB-2026-0118-01'
PRODUCT = 'BF-150宽口径防胀气PP奶瓶（240mL，V3导气阀）'
COMPONENT = 'SV-2511-07硅胶导气阀组件'
CONTROL_COMPONENT = 'SV-2509-03旧版导气阀组件'
APC_LIMIT = 20  # CFU/50cm²，企业风险筛查阈值，不是国家强制限值

# ============ 客诉底账：40件有效去重客诉 ============
# (批次, 客诉数, 退回检测数)；前四行使用SV-2511-07，BF150-2509A为旧阀对照。
COMPLAINT_PLAN = [
    ('BF150-2511C', 23, 16), ('BF150-2511D', 7, 6), ('GS-2511G', 1, 1), ('SP-VV-2511', 1, 1),
    ('BF150-2509A', 5, 5), ('批次待补全', 3, 0),
]
AFFECTED_BATCHES = {'BF150-2511C', 'BF150-2511D', 'GS-2511G', 'SP-VV-2511'}
complaints = []
case_no = 0
for batch, n, ret_n in COMPLAINT_PLAN:
    for j in range(n):
        case_no += 1
        affected = batch in AFFECTED_BATCHES
        age_cycle = [0, 0, 1, 1, 2, 0, 1, 2, 3, 0] if affected else [0, 1, 2, 2, 3]
        age_idx = age_cycle[(case_no + j) % len(age_cycle)]
        age = ['0-3月龄', '4-6月龄', '7-12月龄', '13-24月龄'][age_idx]
        fragile = '医学脆弱' if (case_no % 6 == 0 and age_idx < 3) else '足月健康'
        feeds = [7, 6, 4, 2][age_idx] + (1 if case_no % 5 == 0 and age_idx < 2 else 0)
        sterilizer = ['蒸汽消毒器', '紫外线消毒柜', '沸水煮烫'][case_no % 3]
        cleaning = '按说明拆洗' if case_no % 4 else '导气阀未完全拆洗'
        symptom = '无不适报告'
        if affected and len([c for c in complaints if c[9] == '轻度胃肠不适自述' and c[1] in AFFECTED_BATCHES]) < 9 and j % 2 == 0:
            symptom = '轻度胃肠不适自述'
        elif batch == 'BF150-2509A' and j == 0:
            symptom = '轻度胃肠不适自述'
        date = (dt.date(2025, 12, 20) + dt.timedelta(days=(case_no - 1) % 27)).isoformat()
        complaints.append((f'C-2601-{case_no:03d}', batch, date, age, fragile, feeds, sterilizer, cleaning,
                           3 + case_no % 3, symptom, '是' if j < ret_n else '否'))

complaint_total = len(complaints)
identified = [c for c in complaints if c[1] != '批次待补全']
affected_cases = [c for c in complaints if c[1] in AFFECTED_BATCHES]
control_cases = [c for c in complaints if c[1] == 'BF150-2509A']
returned_affected = [c for c in affected_cases if c[10] == '是']
returned_control = [c for c in control_cases if c[10] == '是']
assert complaint_total == 40 and len(identified) == 37
assert len(affected_cases) == 32 and len(control_cases) == 5
assert len(returned_affected) == 24 and len(returned_control) == 5
affected_case_rate = len(affected_cases) / len(identified)
affected_rate_per_10k = len(affected_cases) / 27400 * 10000
control_rate_per_10k = len(control_cases) / 20000 * 10000
complaint_rr = affected_rate_per_10k / control_rate_per_10k

# ============ 微生物检测：66件样品 ============
# 菌落总数单位=CFU/50cm²；大肠菌群/沙门氏菌/金黄色葡萄球菌/克罗诺杆菌均为定性检出口径。
def micro_rows(prefix, group, batch, values, coli_pos, sample_type, note):
    out = []
    for i, apc in enumerate(values, 1):
        coli = '检出' if i in coli_pos else '未检出'
        salmonella = staph = cronobacter = '未检出'
        pathogen_hit = '检出' in (salmonella, staph, cronobacter)
        result = '阳性' if apc > APC_LIMIT or coli == '检出' or pathogen_hit else '阴性'
        out.append((f'{prefix}-{i:02d}', group, batch, sample_type, apc, coli, salmonella, staph, cronobacter, result, note))
    return out

MICRO = []
MICRO += micro_rows('CRA', '客诉退回-受影响阀批', 'SV-2511-07相关', [180,145,120,96,88,75,68,60,52,48,42,36,30,25,22,4,6,8,10,12,14,15,16,18], {1,2,3,4,5}, '导气阀沟槽+内壁50cm²涂抹', '家庭使用后按自述消毒流程采样')
MICRO += micro_rows('CRC', '客诉退回-旧阀对照', 'SV-2509-03相关', [32,8,10,12,14], set(), '导气阀沟槽+内壁50cm²涂抹', '旧阀批次客诉退回对照')
MICRO += micro_rows('RTA', '留样未拆封-受影响阀批', 'SV-2511-07相关', [0,1,2,3,4,5,5,6,8,10,12,14], set(), '成品内壁50cm²涂抹', '出厂留样未使用')
MICRO += micro_rows('CHA', '标准化使用挑战-受影响阀批', 'SV-2511-07相关', [160,120,90,72,64,50,40,26,6,8,10,12,14,16,18], {1,2,3}, '导气阀沟槽+内壁50cm²涂抹', '7天模拟喂养+按说明清洗+蒸汽消毒')
MICRO += micro_rows('CHC', '标准化使用挑战-旧阀对照', 'SV-2509-03相关', [35,24,3,5,6,8,10,12,14,16], set(), '导气阀沟槽+内壁50cm²涂抹', '同一挑战条件旧阀对照')
assert len(MICRO) == 66


def summarize_micro(group):
    rows = [r for r in MICRO if r[1] == group]
    n = len(rows)
    apc_exceed = sum(1 for r in rows if r[4] > APC_LIMIT)
    coli = sum(1 for r in rows if r[5] == '检出')
    pathogens = sum(1 for r in rows if '检出' in (r[6], r[7], r[8]))
    positive = sum(1 for r in rows if r[9] == '阳性')
    return OrderedDict([
        ('n', n), ('apc_exceed', apc_exceed), ('apc_rate', apc_exceed / n),
        ('coliform', coli), ('coli_rate', coli / n), ('pathogen', pathogens),
        ('positive', positive), ('positive_rate', positive / n),
        ('apc_mean', sum(r[4] for r in rows) / n), ('apc_median', median([r[4] for r in rows])),
        ('apc_max', max(r[4] for r in rows)),
    ])

GROUPS = ['客诉退回-受影响阀批', '客诉退回-旧阀对照', '留样未拆封-受影响阀批', '标准化使用挑战-受影响阀批', '标准化使用挑战-旧阀对照']
MS = {g: summarize_micro(g) for g in GROUPS}
assert MS['标准化使用挑战-受影响阀批']['positive'] == 8
assert MS['标准化使用挑战-受影响阀批']['coliform'] == 3
assert MS['标准化使用挑战-受影响阀批']['pathogen'] == 0
challenge_rr = MS['标准化使用挑战-受影响阀批']['positive_rate'] / MS['标准化使用挑战-旧阀对照']['positive_rate']

# ============ 暴露与脆弱度参数：400户购买者喂养调查 ============
# (人群, 样本数, 日均喂养次数, 受影响奶瓶喂养占比, 脆弱度分值, ≥4次/日户数)
SURVEY = [
    ('0-3月龄足月健康', 76, 6.2, 0.88, 5, 70),
    ('0-3月龄医学脆弱', 18, 6.4, 0.90, 5, 17),
    ('4-6月龄足月健康', 98, 5.4, 0.82, 4, 88),
    ('4-6月龄医学脆弱', 14, 5.6, 0.84, 5, 13),
    ('7-12月龄足月健康', 118, 4.2, 0.68, 3, 82),
    ('7-12月龄医学脆弱', 10, 4.4, 0.72, 4, 8),
    ('13-24月龄', 66, 2.8, 0.42, 2, 22),
]
survey_n = sum(r[1] for r in SURVEY)
weighted_v = sum(r[1] * r[4] for r in SURVEY) / survey_n
mean_feeds = sum(r[1] * r[2] for r in SURVEY) / survey_n
feeding_event_weight = sum(r[1] * r[2] for r in SURVEY)
p_use = sum(r[1] * r[2] * r[3] for r in SURVEY) / feeding_event_weight
high_freq = sum(r[5] for r in SURVEY)
zero_six_n = sum(r[1] for r in SURVEY if r[0].startswith(('0-3月龄', '4-6月龄')))
fragile_n = sum(r[1] for r in SURVEY if '医学脆弱' in r[0])
zero_six_share = zero_six_n / survey_n
fragile_share = fragile_n / survey_n
assert survey_n == 400 and high_freq == 300
assert (zero_six_n, fragile_n) == (206, 42)

# ============ 批次树与库存销量 ============
# (成品/套装批次, 产品形态, 使用组件批, 生产量, 消费者已交付, 平台仓, 在途, 门店, 渠道未售退回隔离)
BATCH_ROWS = [
    ('BF150-2511C', 'BF-150奶瓶成品', COMPONENT, 18000, 14600, 1200, 900, 800, 500),
    ('BF150-2511D', 'BF-150奶瓶成品', COMPONENT, 12000, 8900, 1100, 700, 900, 400),
    ('GS-2511G', '新生儿礼盒（含BF-150）', COMPONENT, 4000, 2600, 700, 200, 400, 100),
    ('SP-VV-2511', '单只导气阀替换装', COMPONENT, 2000, 1300, 400, 100, 150, 50),
]
assert all(sum(row[4:9]) == row[3] for row in BATCH_ROWS)
produced = sum(r[3] for r in BATCH_ROWS)
delivered = sum(r[4] for r in BATCH_ROWS)
platform_wh = sum(r[5] for r in BATCH_ROWS)
in_transit = sum(r[6] for r in BATCH_ROWS)
store_inv = sum(r[7] for r in BATCH_ROWS)
return_q = sum(r[8] for r in BATCH_ROWS)
non_delivered = produced - delivered
assert (produced, delivered, non_delivered) == (36000, 27400, 8600)
assert platform_wh + in_transit + store_inv + return_q == non_delivered

# ============ 风险公式计算（附件05 MR-01~08） ============
p_microbe = MS['标准化使用挑战-受影响阀批']['positive_rate']
p_joint = p_microbe * p_use
expected_events = mean_feeds * p_use * p_microbe

def p_score(p):
    return 5 if p >= 0.50 else 4 if p >= 0.30 else 3 if p >= 0.15 else 2 if p >= 0.05 else 1

P = p_score(p_joint)
H = 5 if MS['标准化使用挑战-受影响阀批']['pathogen'] else (4 if MS['标准化使用挑战-受影响阀批']['coliform'] else (3 if MS['标准化使用挑战-受影响阀批']['apc_exceed'] else (2 if MS['标准化使用挑战-受影响阀批']['positive'] else 1)))
C_BASE = 5 if MS['标准化使用挑战-受影响阀批']['pathogen'] else (3 if MS['标准化使用挑战-受影响阀批']['coliform'] else (2 if MS['标准化使用挑战-受影响阀批']['apc_exceed'] else 1))
V_ADJ = 2 if weighted_v >= 4.5 else 1 if weighted_v >= 3.5 else 0 if weighted_v >= 2.5 else -1
C = min(5, C_BASE + V_ADJ)
RISK = P * C
LEVEL = '极高' if RISK >= 17 else '高' if RISK >= 10 else '中' if RISK >= 5 else '低'
RECALL = '建议启动二级主动召回（公司风险响应分级，以回收/更换SV-2511-07导气阀组件为主）'
assert (round(p_joint, 4), P, round(weighted_v, 3), C, RISK, LEVEL) == (0.4071, 4, 3.645, 4, 16, '高')

print('客诉: 有效40，受影响32/批次明确37=86.5%%；受影响 %.2f/万 vs 对照 %.2f/万，RR=%.2f' % (affected_rate_per_10k, control_rate_per_10k, complaint_rr))
print('挑战: 受影响阳性8/15=53.3%%，大肠菌群3/15=20.0%%，致病菌0；对照阳性2/10=20.0%%，RR=%.2f' % challenge_rr)
print('暴露: p_microbe=%.4f p_use=%.4f p_joint=%.2f%% P=%d；Vbar=%.3f C=%d；RISK=%d %s' % (p_microbe, p_use, p_joint*100, P, weighted_v, C, RISK, LEVEL))
print('批次: 生产36000，已交付27400，未交付8600；结论=', RECALL)

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客诉明细'
write_title(ws, f'{BRAND} · 附件01 奶瓶消毒后异味客诉工单与婴儿暴露画像（窗口{WINDOW}，事件{EVENT}）', 11)
ws.append([])
hdr = ['客诉编号','商品/组件批次','日期','婴儿月龄','免疫状态','日均喂养次数','消毒方式','清洗执行','异味强度1-5','健康自述','退回检测']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in complaints: ws.append(list(c))
autowidth(ws, [13,15,12,10,10,11,13,15,11,18,9]); wrap_all(ws, ws.max_row - len(complaints) + 1)
ws = wb.create_sheet('汇总口径')
ws.append(['指标','数值','口径说明']); style_header(ws, 1, 3)
for a,b,c in [
    ('有效客诉', complaint_total, f'{WINDOW}去重后异味类客诉；剔除重复工单与无法联系但保留批次待补全记录'),
    ('受影响批客诉', f'{len(affected_cases)}/{len(identified)}={affected_case_rate*100:.1f}%', '分母剔除3件批次待补全；受影响=使用SV-2511-07的四个成品/组件批次'),
    ('对照批客诉', len(control_cases), 'BF150-2509A使用SV-2509-03旧版导气阀'),
    ('客诉率对比', f'受影响{affected_rate_per_10k:.2f}/万件 vs 对照{control_rate_per_10k:.2f}/万件，RR={complaint_rr:.2f}', '受影响已交付27,400件；对照批BF150-2509A已交付20,000件'),
    ('退回检测样本', f'受影响{len(returned_affected)}件；对照{len(returned_control)}件', '退回样本进入附件02 CRA/CRC组'),
    ('健康自述边界', '受影响批9件轻度胃肠不适自述，无就诊确诊、无病原学证据', '只能作为后果线索，不能作为致病菌感染因果证据'),
]: ws.append([a,b,c])
autowidth(ws, [16,34,86]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件01_客诉工单与婴儿暴露画像.xlsx')); print('att01 done')

# ============ 附件02 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '检测明细'
write_title(ws, f'{BRAND} · 附件02 微生物检测明细与判定（菌落总数内控阈值≤{APC_LIMIT} CFU/50cm²）', 11)
ws.append([])
hdr = ['样品编号','分组','批次','采样部位/方式','菌落总数CFU/50cm²','大肠菌群/50cm²','沙门氏菌/50cm²','金黄色葡萄球菌/50cm²','克罗诺杆菌/50cm²','综合判定','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in MICRO: ws.append(list(r))
autowidth(ws, [10,24,16,28,15,14,14,18,15,9,42]); wrap_all(ws, ws.max_row - len(MICRO) + 1)
ws = wb.create_sheet('分组汇总')
hdr = ['分组','n','菌落总数超限','超限率','大肠菌群检出','致病菌检出','任一阳性','阳性率','均值','中位数','最大值']
ws.append(hdr); style_header(ws, 1, len(hdr))
for g in GROUPS:
    s = MS[g]
    ws.append([g, s['n'], s['apc_exceed'], f"{s['apc_rate']*100:.1f}%", s['coliform'], s['pathogen'], s['positive'], f"{s['positive_rate']*100:.1f}%", f"{s['apc_mean']:.1f}", s['apc_median'], s['apc_max']])
autowidth(ws, [28,6,13,10,13,11,9,9,9,9,9]); wrap_all(ws, 2)
ws = wb.create_sheet('方法口径')
ws.append(['项目','口径']); style_header(ws, 1, 2)
for a,b in [
    ('采样口径', '参照GB 14934-2016附录A，以与奶液/口唇接触表面50cm²为采样单位；导气阀拆解后对沟槽与内壁合并取样。奶瓶为家庭重复使用食品接触用品，GB 14934作为消毒食品容器参照口径，不声明其为奶瓶产品强制认证标准。'),
    ('菌落总数', f'检验方法参照GB 4789.2-2022并适配表面涂抹液；企业风险筛查阈值≤{APC_LIMIT} CFU/50cm²，来源于2025-08~12月旧阀结构挑战均值+3σ=18.6向上取整，不是国家强制限值。'),
    ('大肠菌群/沙门氏菌', '限量参照GB 14934-2016：大肠菌群/50cm²不得检出、沙门氏菌/50cm²不得检出；方法分别按GB 14934附录B/C，确认方法参照GB 4789.3-2025、GB 4789.4-2024。'),
    ('补充致病菌', '金黄色葡萄球菌参照GB 4789.10-2016；克罗诺杆菌参照GB 4789.40-2024。二者为婴儿喂养场景加做筛查项，非GB 14934明示限量项。'),
    ('挑战试验', '7天模拟家庭使用：每日配方奶喂养、中性洗涤剂拆洗、蒸汽消毒10分钟；第7天消毒后采样。对照组唯一差异为SV-2509-03旧版导气阀。n=15/10为筛查性挑战，点估计按MR-04进入矩阵，不做总体率置信推断。'),
    ('解释边界', '异味是感官线索，不等于微生物超标；微生物阳性也不直接证明已发生感染。风险评估须结合暴露频次、婴儿脆弱度与后果矩阵。'),
]: ws.append([a,b])
autowidth(ws, [18,116]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件02_微生物检测明细与判定.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '使用频次调查'
write_title(ws, f'{BRAND} · 附件03 婴儿免疫力脆弱度与使用频次参数（购买者调查n=400）', 7)
ws.append([])
hdr = ['人群分组','样本数','日均喂养次数','受影响奶瓶喂养占比','脆弱度分值1-5','≥4次/日户数','口径说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in SURVEY:
    note = '医学脆弱=早产/低出生体重/医生提示免疫低下；0-3月龄本身免疫系统未成熟，健康足月儿仍按5分顶格' if r[0].startswith('0-3') else ('年龄增长后基础脆弱度下降；医学脆弱上调' if '医学' in r[0] else '按年龄段基础脆弱度')
    ws.append(list(r) + [note])
autowidth(ws, [22,8,13,17,14,12,66]); wrap_all(ws, ws.max_row - len(SURVEY) + 1)
ws = wb.create_sheet('加权参数')
ws.append(['参数','数值','计算']); style_header(ws, 1, 3)
for a,b,c in [
    ('调查样本量', survey_n, '76+18+98+14+118+10+66'),
    ('加权脆弱度Vbar', f'{weighted_v:.3f}', 'Σ(样本数×脆弱度分值)/400'),
    ('日均喂养次数', f'{mean_feeds:.3f}次/日', 'Σ(样本数×日均喂养次数)/400'),
    ('受影响奶瓶使用概率p_use', f'{p_use:.4f}={p_use*100:.2f}%', 'Σ(样本数×日均喂养次数×受影响奶瓶喂养占比)/Σ(样本数×日均喂养次数)；含义=受影响订单家庭内随机一次喂养使用该奶瓶的概率'),
    ('高频使用家庭占比', f'{high_freq}/{survey_n}={high_freq/survey_n*100:.1f}%', '≥4次/日喂养家庭占比'),
]: ws.append([a,b,c])
autowidth(ws, [26,24,92]); wrap_all(ws, 2)
ws = wb.create_sheet('脆弱度定义')
ws.append(['分值','定义','后果含义']); style_header(ws, 1, 3)
for r in [
    (5, '0-6月龄医学脆弱或0-3月龄婴儿；胃酸屏障/肠道菌群/免疫球蛋白储备未成熟', '同等污染暴露下更可能发生脱水、发热或需就医'),
    (4, '4-6月龄足月健康或7-12月龄医学脆弱', '仍为高敏感人群'),
    (3, '7-12月龄足月健康', '有一定免疫成熟度但仍低于成人'),
    (2, '13-24月龄', '后果通常较轻'),
    (1, '24月龄以上或成人', '本题销售对象基本不适用'),
]: ws.append(list(r))
autowidth(ws, [8,70,56]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件03_婴儿免疫力脆弱度与使用频次参数.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '批次树'
write_title(ws, f'{BRAND} · 附件04 批次追溯树与库存销量分布（基准日{BASE_DATE}）', 7)
ws.append([])
hdr = ['层级','上游批次','下游批次','数量','扩散逻辑','受影响判定','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
tree_rows = [
    ('原料', 'SIL-2510-18食品级硅胶', COMPONENT, 36000, '硅胶原料→模压导气阀组件', '受影响', '2025-11起切换V3迷宫沟槽；沟槽深度1.6mm'),
    ('组件', COMPONENT, 'BF150-2511C', 18000, '组件批号写入奶瓶成品追溯码', '受影响', '成品奶瓶'),
    ('组件', COMPONENT, 'BF150-2511D', 12000, '组件批号写入奶瓶成品追溯码', '受影响', '成品奶瓶'),
    ('组件', COMPONENT, 'GS-2511G', 4000, '礼盒内装1只BF-150，沿用组件批', '受影响', '1套=1个暴露单位，不得因礼盒组合而漏算'),
    ('组件', COMPONENT, 'SP-VV-2511', 2000, '同组件单独售后替换装', '受影响', '单只装，1件=1个暴露单位；已售替换装也可进入家庭使用'),
    ('对照', 'SIL-2509-09食品级硅胶', CONTROL_COMPONENT, 22000, '旧版V2导气阀', '对照', '沟槽深度0.8mm'),
    ('对照', CONTROL_COMPONENT, 'BF150-2509A', 20000, '旧阀成品批次', '对照', '已交付20,000件，用于客诉率对照'),
]
for r in tree_rows: ws.append(list(r))
autowidth(ws, [8,22,20,10,38,12,48]); wrap_all(ws, ws.max_row - len(tree_rows) + 1)
ws = wb.create_sheet('库存销量分布')
hdr = ['批次','产品形态','使用组件批','生产量','消费者已交付','平台仓','在途','门店','渠道未售退回隔离','合计校验']
ws.append(hdr); style_header(ws, 1, len(hdr))
for r in BATCH_ROWS:
    ws.append(list(r) + [sum(r[4:9])])
ws.append(['合计','','',produced,delivered,platform_wh,in_transit,store_inv,return_q,sum([delivered,platform_wh,in_transit,store_inv,return_q])])
autowidth(ws, [15,26,22,10,10,9,8,8,10,10]); wrap_all(ws, 2)
ws = wb.create_sheet('扩散判定')
ws.append(['规则','判定']); style_header(ws, 1, 2)
for a,b in [
    ('扩散主键', '不是奶瓶成品批号单点扩散，而是SV-2511-07组件批号扩散；凡BOM写入该组件的成品、礼盒、售后替换装全部圈入。'),
    ('圈入范围', f'四个下游批次合计{produced:,}个暴露单位：BF150-2511C 18,000、BF150-2511D 12,000、GS-2511G 4,000、SP-VV-2511 2,000；礼盒1套含1只奶瓶，替换装1件含1只阀。'),
    ('排除范围', 'SV-2509-03旧阀及其成品BF150-2509A不圈入召回对象，仅作为对照。'),
    ('交付暴露', f'已交付{delivered:,}件；平台仓{platform_wh:,}+在途{in_transit:,}+门店{store_inv:,}=7,550件可冻结拦截，渠道未售退回隔离{return_q:,}件纳入逆向处置；消费者已交付为客服通知与客诉率分母。'),
    ('根因线索', 'V3导气阀迷宫沟槽深度1.6mm且刷具无法到达底部；旧阀0.8mm可触及。标准化挑战差异支持可清洁性缺陷，不支持出厂即污染。'),
]: ws.append([a,b])
autowidth(ws, [16,112]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件04_批次追溯树与库存销量分布.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
write_title(ws, f'{BRAND} · 附件05 微生物风险评估规则与召回判定矩阵（MR-01~08）', 4)
ws.append([])
hdr = ['规则编号','规则名称','公式/判定条件','备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
RULES = [
    ('MR-01','证据分层', '优先级=标准化使用挑战>留样未拆封>客诉退回>客诉自述；客诉异味仅为触发信号，不单独定因', '防止把家庭使用污染误判为产品缺陷'),
    ('MR-02','微生物判定', f'菌落总数>{APC_LIMIT} CFU/50cm²、大肠菌群检出、任一致病菌检出，任一成立即样品阳性；致病菌=沙门氏菌/金黄色葡萄球菌/克罗诺杆菌', '菌落总数为企业风险筛查阈值；大肠菌群/沙门氏菌参照GB 14934-2016'),
    ('MR-03','危害等级H', '致病菌检出H=5；大肠菌群检出H=4；仅菌落总数超阈值H=3；未超但有检出趋势H=2；全阴性H=1', '本题挑战组大肠菌群检出且致病菌未检出→H=4'),
    ('MR-04','暴露概率P', 'p_microbe=标准化挑战受影响组任一阳性率；p_use=受影响订单家庭内随机一次喂养使用该奶瓶的概率，按喂养事件加权；p_event=p_microbe×p_use，规则假定使用选择与瓶次残留状态独立。分级：<5%=1，5%~<15%=2，15%~<30%=3，30%~<50%=4，≥50%=5', 'p_use来自400户购买者喂养调查'),
    ('MR-05','婴儿脆弱度修正', 'Vbar=Σ(样本数×脆弱度分值)/400；Vbar≥4.5后果+2，3.5~<4.5后果+1，2.5~<3.5后果+0，<2.5后果-1；C上限5', '体现婴儿免疫脆弱度，不把年龄当标签装饰'),
    ('MR-06','后果矩阵', 'C_base：致病菌检出=5；大肠菌群检出=3；仅菌落总数超阈值=2；无异常=1。风险分=P×C；1~4低、5~9中、10~16高、17~25极高', 'C_base为一般人群可逆后果基准，V_ADJ修正后得到C'),
    ('MR-07','召回与否判定', '极高风险或致病菌确认污染→一级响应；高风险且缺陷因果链成立→二级主动召回；中风险且可通过说明/警示控制→三级纠正措施；低风险→不召回仅监测', '召回义务按《消费品召回管理暂行规定》评估；消费品无统一法定一/二/三级，本表为公司分级并参照食品召回分级精神，最终以监管沟通为准'),
    ('MR-08','召回范围', '按缺陷组件批扩散，不按单个SKU截断；同组件进入成品、礼盒、售后替换装均纳入；未交付库存冻结，已交付件通知停用/更换', '批次树见附件04'),
]
for r in RULES: ws.append(list(r))
autowidth(ws, [9,18,98,44]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws = wb.create_sheet('概率后果矩阵')
ws.append(['P\\C','1轻微','2较轻','3中等','4严重','5极重']); style_header(ws, 1, 6)
for p in range(1, 6):
    row = [f'P{p}']
    for c in range(1, 6):
        score = p*c
        row.append(f'{score} ' + ('极高' if score >= 17 else '高' if score >= 10 else '中' if score >= 5 else '低'))
    ws.append(row)
autowidth(ws, [10,12,12,12,12,12]); wrap_all(ws, 2)
ws = wb.create_sheet('召回分级判定')
ws.append(['级别','触发条件','本题适用性']); style_header(ws, 1, 3)
for a,b,c in [
    ('一级响应', '极高风险，或沙门氏菌/金黄色葡萄球菌/克罗诺杆菌等致病菌确认污染，或出现严重健康损害', '不适用：三类致病菌均未检出，且无确诊严重病例'),
    ('二级主动召回', '高风险且标准化挑战、批次树、结构证据形成缺陷因果链；危害可逆但婴儿高脆弱、高频暴露', '适用：P×C=4×4=16高；挑战阳性率53.3%且大肠菌群20.0%'),
    ('三级纠正措施', '中风险且主要通过说明书、警示、标签或使用方法纠偏即可控制', '不足够：按说明清洗消毒后仍有阳性残留，单靠说明无法控制'),
    ('不召回/监测', '低风险或证据不能区分产品缺陷与家庭使用污染', '不适用：受影响与对照挑战阳性率RR=2.67，客诉率RR=4.67'),
]: ws.append([a,b,c])
autowidth(ws, [14,72,72]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件05_风险评估规则与召回判定矩阵.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估概况与结论'
write_title(ws, f'{BRAND} · 奶瓶消毒场景微生物风险评估报告（事件{EVENT} · 基准日{BASE_DATE}）', 3)
ws.append([])
rows = [
    ('评估对象', f'{PRODUCT}；缺陷候选组件={COMPONENT}；客诉窗口{WINDOW}', '附件01/04'),
    ('触发信号', f'有效客诉40件；批次明确37件中受影响批32件（86.5%）；受影响客诉率{affected_rate_per_10k:.2f}/万件，对照批{control_rate_per_10k:.2f}/万件，RR={complaint_rr:.2f}', '客诉聚集但需排除使用污染'),
    ('关键检测事实', '标准化挑战受影响组任一阳性8/15=53.3%，大肠菌群3/15=20.0%，致病菌0/15；旧阀对照任一阳性2/10=20.0%，致病菌0/10；留样未拆封0/12阳性', '附件02'),
    ('风险推导', f'p_event={p_microbe*100:.1f}%×{p_use*100:.2f}%={p_joint*100:.1f}%→P=4；Vbar={weighted_v:.3f}→后果+1；C_base=3（大肠菌群）→C=4；P×C=4×4=16→高风险', '附件03/05'),
    ('结论', f'{LEVEL}风险；{RECALL}', '不是一级：致病菌未检出且无严重确诊病例；不能不召回：按说明清洗消毒后仍有可清洁性缺陷证据'),
]
for r in rows: ws.append(list(r))
style_header(ws, 2, 3); autowidth(ws, [16,92,34]); wrap_all(ws, 3)
ws = wb.create_sheet('检测判定与批次关联')
hdr = ['证据层','样本/批次','关键数字','解释','对缺陷因果链的作用']
ws.append(hdr); style_header(ws, 1, len(hdr))
for r in [
    ('客诉聚集', '受影响vs旧阀', f'32/37=86.5%；客诉率RR={complaint_rr:.2f}', '异味投诉显著集中于SV-2511-07扩散批', '触发信号'),
    ('客诉退回', 'CRA vs CRC', '受影响任一阳性15/24=62.5%、大肠菌群5/24=20.8%；旧阀1/5=20.0%、大肠菌群0', '使用后退回样本支持残留判断，但清洗习惯有混杂', '佐证证据'),
    ('留样未拆封', 'RTA', '0/12阳性，大肠菌群/致病菌均0', '不支持出厂即微生物污染', '排除制造污染主因'),
    ('标准化挑战', 'CHA vs CHC', '受影响8/15=53.3% vs旧阀2/10=20.0%，RR=2.67；受影响大肠菌群3/15', '同一清洗消毒流程下新阀仍残留，指向结构可清洁性缺陷；点估计按MR-04入矩阵，不作总体率置信推断', '核心因果证据'),
    ('结构差异', 'SV-2511-07 vs SV-2509-03', '迷宫沟槽深度1.6mm vs 0.8mm，刷具无法到达底部', '为生物膜/奶垢残留提供物理解释', '机制证据'),
]: ws.append(list(r))
autowidth(ws, [15,20,44,46,24]); wrap_all(ws, 2)
ws = wb.create_sheet('暴露与脆弱度量化')
hdr = ['参数','数值','来源/公式','风险含义']
ws.append(hdr); style_header(ws, 1, len(hdr))
for r in [
    ('p_microbe', f'{p_microbe*100:.1f}%', '标准化挑战受影响组任一阳性8/15', '按说明清洗消毒后仍出现微生物残留的瓶次概率'),
    ('p_use', f'{p_use*100:.2f}%', '400户调查按喂养事件加权：受影响订单家庭内随机一次喂养使用该奶瓶概率', '使用频次进入概率链'),
    ('p_event', f'{p_joint*100:.1f}%', 'p_microbe×p_use', '受影响订单家庭内随机一次喂养暴露于微生物残留奶瓶的事件概率'),
    ('日均暴露事件', f'{expected_events:.2f}次/日', f'{mean_feeds:.3f}次/日×p_use×p_microbe', '高频使用放大实际暴露负担'),
    ('Vbar', f'{weighted_v:.3f}', 'Σ(户数×脆弱度分值)/400', f'0-6月龄占{zero_six_share*100:.1f}%，医学脆弱占{fragile_share*100:.1f}%，触发后果+1'),
    ('高频家庭', '300/400=75.0%', '≥4次/日喂养', '高频喂养家庭占多数，单次残留会转化为重复暴露'),
]: ws.append(list(r))
autowidth(ws, [16,22,52,54]); wrap_all(ws, 2)
ws = wb.create_sheet('风险矩阵与等级判定')
hdr = ['环节','取值','判定依据','说明']
ws.append(hdr); style_header(ws, 1, len(hdr))
for r in [
    ('微生物危害H', 'H=4', '大肠菌群检出；致病菌未检出', '指示肠道/环境污染风险，但非致病菌确证'),
    ('暴露概率P', 'P=4', f'p_event={p_joint*100:.1f}%，落在30%~<50%档', '检出概率×使用频次概率'),
    ('基础后果C_base', '3', '大肠菌群检出、无致病菌', '一般人群多为可逆胃肠不适'),
    ('脆弱度修正', '+1', 'Vbar=3.645≥3.5且<4.5', '婴儿免疫脆弱使脱水/就医后果上调'),
    ('最终后果C', '4', 'min(5,3+1)', '严重但通常可逆'),
    ('风险分', '16', 'P×C=4×4', '10~16=高风险'),
    ('风险等级', LEVEL, '附件05 MR-06', '达到主动召回评估门槛'),
]: ws.append(list(r))
autowidth(ws, [18,18,44,54]); wrap_all(ws, 2)
ws = wb.create_sheet('召回建议与控制措施')
hdr = ['事项','建议','数量/期限','依据']
ws.append(hdr); style_header(ws, 1, len(hdr))
for r in [
    ('召回与否', '建议召回：二级主动召回', '即刻启动决策会签', '高风险16 + 缺陷因果链成立'),
    ('召回对象', 'SV-2511-07扩散的全部四个下游批次', '生产量36,000件', 'BF150-2511C/D、GS-2511G、SP-VV-2511'),
    ('消费者动作', '停用受影响导气阀；免费更换V4可拆洗阀或整品退款；原瓶身经检查无破损并消毒后，可在更换合格阀后使用', '通知已交付27,400件对应订单', '缺陷集中在阀组件，避免过度销毁'),
    ('库存控制', '平台仓、在途、门店立即冻结拦截', '7,550件', '平台仓3,400+在途1,900+门店2,250'),
    ('逆向处置', '渠道未售退回隔离件与召回回收件拆出阀组件销毁；瓶身按复检分级处理', '渠道退回隔离1,050件+后续回收', '防止缺陷组件二次流通'),
    ('临时风险控制', '客服推送拆卸刷洗+煮沸/蒸汽消毒指引，但不能替代召回', '召回通知同步', '挑战证明说明清洗仍不可完全控制'),
    ('否一级理由', '不启动一级响应', '致病菌0/66且无严重确诊', '风险严重但尚无生命危害或侵袭性感染证据'),
    ('否不召回理由', '不得仅监测或改说明', '受影响挑战阳性率53.3%、客诉率RR=4.67', '产品可清洁性缺陷在标准使用下仍复现'),
]: ws.append(list(r))
autowidth(ws, [16,70,28,44]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '奶瓶消毒场景微生物风险评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
    ('event', EVENT), ('base_date', BASE_DATE), ('window', WINDOW),
    ('complaints', OrderedDict([('total', complaint_total), ('identified', len(identified)), ('affected', len(affected_cases)), ('control', len(control_cases)), ('affected_share_identified_pct', round(affected_case_rate*100, 1)), ('affected_rate_per_10k', round(affected_rate_per_10k, 2)), ('control_rate_per_10k', round(control_rate_per_10k, 2)), ('rate_rr', round(complaint_rr, 2))])),
    ('micro', {g: OrderedDict([('n', MS[g]['n']), ('apc_exceed', MS[g]['apc_exceed']), ('apc_rate_pct', round(MS[g]['apc_rate']*100, 1)), ('coliform', MS[g]['coliform']), ('coli_rate_pct', round(MS[g]['coli_rate']*100, 1)), ('pathogen', MS[g]['pathogen']), ('positive', MS[g]['positive']), ('positive_rate_pct', round(MS[g]['positive_rate']*100, 1)), ('apc_mean', round(MS[g]['apc_mean'], 1)), ('apc_max', MS[g]['apc_max'])]) for g in GROUPS}),
    ('challenge_rr', round(challenge_rr, 2)),
    ('exposure', OrderedDict([('survey_n', survey_n), ('weighted_vulnerability', round(weighted_v, 3)), ('zero_six_month_n', zero_six_n), ('zero_six_month_pct', round(zero_six_share*100, 1)), ('medically_fragile_n', fragile_n), ('medically_fragile_pct', round(fragile_share*100, 1)), ('mean_feeds_per_day', round(mean_feeds, 3)), ('p_use', round(p_use, 4)), ('p_use_weighting', '喂养事件加权'), ('high_freq_n', high_freq), ('p_microbe', round(p_microbe, 4)), ('p_joint', round(p_joint, 4)), ('expected_events_per_day', round(expected_events, 2))])),
    ('risk', OrderedDict([('H', H), ('P', P), ('C_base', C_BASE), ('V_adj', V_ADJ), ('C', C), ('score', RISK), ('level', LEVEL), ('recall', RECALL)])),
    ('batch_scope', OrderedDict([('component', COMPONENT), ('produced', produced), ('delivered', delivered), ('non_delivered', non_delivered), ('freezable_inventory', platform_wh + in_transit + store_inv), ('platform_wh', platform_wh), ('in_transit', in_transit), ('store_inv', store_inv), ('return_quarantine', return_q), ('batches', [r[0] for r in BATCH_ROWS])])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
