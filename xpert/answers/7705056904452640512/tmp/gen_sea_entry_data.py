#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 东南亚品类进入评估任务数据生成器
任务：7705056904452640512 品类战略规划工作流 > 识别品类增长机会（东南亚新市场）
生成：
  attachments/附件01_东南亚品类市场数据.xlsx
  attachments/附件02_品类资产与供应链适配.xlsx
  attachments/附件03_进入机会评分规则.xlsx
  attachments/附件04_东南亚进入约束.xlsx
  deliverables/东南亚品类进入评估报告.xlsx
  tmp/derived.json
与任务7705056309922500362共享：9个一级类目、SKU数、供应链评级。
东南亚市场为独立口径（泰国+越南Shopee/Lazada/TikTok Shop覆盖市场）。
"""
import json
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill

ROOT = Path('/Users/pray/project/xpert/answers/7705056904452640512')

# ============ 附件01 东南亚品类市场数据（TH+VN，USD M） ============
SEA = {
    '消耗品': dict(th=341, vn=279, mkt=620, cagr=9.0, cr5=42, median=6.8, band=(2.2, 11.5), gate='中'),
    '喂养':   dict(th=268, vn=212, mkt=480, cagr=13.0, cr5=30, median=9.5, band=(3.5, 35.0), gate='中'),
    '家居':   dict(th=215, vn=175, mkt=390, cagr=10.0, cr5=38, median=15.0, band=(5.0, 48.0), gate='低'),
    '出行':   dict(th=190, vn=160, mkt=350, cagr=7.0, cr5=48, median=58.0, band=(18.0, 240.0), gate='高'),
    '洗护':   dict(th=145, vn=115, mkt=260, cagr=6.0, cr5=40, median=4.9, band=(1.8, 9.5), gate='中'),
    '玩具':   dict(th=180, vn=150, mkt=330, cagr=14.0, cr5=24, median=12.5, band=(4.5, 38.0), gate='中'),
    '健康':   dict(th=68, vn=52, mkt=120, cagr=8.0, cr5=36, median=15.0, band=(6.0, 45.0), gate='高'),
    '服饰':   dict(th=118, vn=92, mkt=210, cagr=11.0, cr5=34, median=12.8, band=(5.0, 34.0), gate='低'),
    '配件':   dict(th=48, vn=37, mkt=85, cagr=4.0, cr5=46, median=8.5, band=(3.0, 20.0), gate='低'),
}

# ============ 附件02 品类资产与供应链适配 ============
# skus=在售SKU数(与任务A一致) direct=可直接售SKU数 cert=需新增认证/备案SKU数
# direct/cert由下方sku_detail明细聚合，保持一致
# lead=供应链交期(天,海运+清关到仓) pack=包装合规 price=SEA目标零售价(USD)
FIT = {
    '消耗品': dict(lead=38, pack='需整改', price=6.9,
                 note='纸尿裤尺码/规格需泰语越南语标注;湿巾可直售'),
    '喂养':   dict(lead=40, pack='达标', price=6.5,
                 note='奶瓶/吸管杯通用;辅食机需电压插头适配+泰国FDA食品接触'),
    '家居':   dict(lead=45, pack='需整改', price=24.0,
                 note='床笠可直售;床垫需尺寸标注+甲醛/REACH类报告'),
    '出行':   dict(lead=52, pack='需整改', price=120.0,
                 note='仅背带可直售;安全座椅需ECE R44+泰国DIT/越南QCVN认证'),
    '洗护':   dict(lead=36, pack='需整改', price=5.2,
                 note='两国化妆品/日化备案;洗发沐浴与护臀膏均需备案'),
    '玩具':   dict(lead=42, pack='需整改', price=14.0,
                 note='EN71基础上需TISI(泰)/QCVN(越)玩具认证;圣诞SKU季节不符'),
    '健康':   dict(lead=30, pack='达标', price=19.0,
                 note='额温枪需泰国FDA二类+越南MDAL认证;建议空运小批量验证'),
    '服饰':   dict(lead=48, pack='达标', price=14.0,
                 note='加厚连体睡衣纺织品A类+印花合规即可上架'),
    '配件':   dict(lead=50, pack='需整改', price=9.0,
                 note='婴儿车雨罩需按东南亚车架尺寸改款+吊牌本地化'),
}
# SKU级明细：(SKU, 是否可直接售, 是否需新增认证/备案, 适配说明)
SKU_DETAIL = {
    '消耗品': [('NB-DB01', '否', '是', '需泰语/越南语规格标签+纸尿裤注册备案'),
              ('NB-DB02', '否', '是', '需泰语/越南语规格标签+纸尿裤注册备案'),
              ('NB-Pull', '是', '否', '标签可在履约环节加贴'),
              ('FW-80', '是', '否', '可直售')],
    '喂养':   [('BF-150', '是', '否', '可直售'), ('BF-250', '是', '否', '可直售'),
              ('FM-02', '否', '是', '需电压/插头适配+泰国FDA食品接触备案'),
              ('SC-250', '是', '否', '可直售'), ('PT-03', '否', '否', '需电压适配(改款非认证)')],
    '家居':   [('BS-4P', '是', '否', '可直售'), ('CM-90', '否', '是', '需尺寸标注+甲醛/REACH类报告'),
              ('MP-60', '是', '否', '可直售'), ('NP-01', '否', '否', '需尺寸标注(改款非认证)'),
              ('SW-01', '否', '否', '需尺码标注(改款非认证)')],
    '出行':   [('BB-1000', '否', '否', '需说明书本地化'), ('BB-1100', '否', '否', '需说明书本地化'),
              ('CS-200', '否', '是', '需ECE R44+泰国DIT/越南QCVN认证'),
              ('MB-300', '否', '是', '需提篮安全认证'), ('HT-01', '是', '否', '可直售')],
    '洗护':   [('BS-300', '否', '是', '需泰国FDA化妆品备案+越南化妆品备案'),
              ('CM-50', '否', '是', '需泰国FDA化妆品备案+越南化妆品备案')],
    '玩具':   [('TK-100', '否', '是', '需警示语本地化+TISI/QCVN玩具认证'),
              ('SW-60', '否', '是', '需TISI/QCVN玩具认证'),
              ('TK-Xmas', '否', '是', '需TISI/QCVN认证且季节不符暂缓')],
    '健康':   [('TP-02', '否', '是', '需泰国FDA二类+越南MDAL认证')],
    '服饰':   [('CM-Winter', '是', '否', '纺织品A类+印花合规即可上架')],
    '配件':   [('BB-Rain', '否', '是', '需改款+东南亚车配安全标准符合性确认')],
}
# 汇总 direct/cert
for cat, rows in SKU_DETAIL.items():
    FIT[cat]['skus'] = len(rows)
    FIT[cat]['direct'] = sum(1 for r in rows if r[1] == '是')
    FIT[cat]['cert'] = sum(1 for r in rows if r[2] == '是')
SUPPLY = {'消耗品': 'A', '喂养': 'A', '家居': 'A-', '出行': 'B+', '洗护': 'A',
          '玩具': 'B', '健康': 'B', '服饰': 'C+', '配件': 'C'}
SUPPLY_SCORE = {'A': 95, 'A-': 88, 'B+': 82, 'B': 75, 'C+': 65, 'C': 55}

# ============ 评分 ============
def s_price(price, median):
    r = price / median
    if 0.8 <= r <= 1.3:
        return 100
    if r > 1.3:
        return max(0.0, 100 - (r - 1.3) / 0.3 * 100)
    return 75.0  # r<0.8 低价走量型

results = {}
for cat in SEA:
    m = SEA[cat]; f = FIT[cat]
    s1 = min(m['cagr'] * 6, 100)
    s2 = 100 - m['cr5']
    s3 = s_price(f['price'], m['median'])
    s4 = min(m['mkt'] / 8, 100)
    M = 0.35*s1 + 0.25*s2 + 0.20*s3 + 0.20*s4
    f1 = f['direct'] / f['skus'] * 100
    f2 = (1 - f['cert'] / f['skus']) * 100
    f3 = SUPPLY_SCORE[SUPPLY[cat]]
    f4 = max(0, 100 - max(f['lead'] - 30, 0) * 2)
    F = 0.35*f1 + 0.25*f2 + 0.20*f3 + 0.20*f4
    T = 0.55*M + 0.45*F
    veto = (m['gate'] == '高' and f2 < 50)
    if veto:
        grade = '不进入'
    elif T >= 72:
        grade = '首批进入'
    elif T >= 58:
        grade = '二批评估'
    elif T >= 45:
        grade = '暂缓'
    else:
        grade = '不进入'
    results[cat] = dict(m, **{k: f[k] for k in ('direct','cert','lead','pack','price','note')},
                        skus=f['skus'], supply=SUPPLY[cat],
                        s1=round(s1,1), s2=s2, s3=round(s3,1), s4=round(s4,1), M=round(M,1),
                        f1=round(f1,1), f2=round(f2,1), f3=f3, f4=f4, F=round(F,1),
                        T=round(T,1), veto=veto, grade=grade)

order = sorted(results, key=lambda c: -results[c]['T'])
print('排名:')
for i, c in enumerate(order, 1):
    r = results[c]
    print(f"{i}. {c:4s} T={r['T']:5.1f} M={r['M']:5.1f} F={r['F']:5.1f} veto={r['veto']} -> {r['grade']}")

total_mkt = sum(m['mkt'] for m in SEA.values())
print('SEA市场合计:', total_mkt)

# ============ 附件01 ============
wb1 = openpyxl.Workbook()
ws = wb1.active
ws.title = '东南亚品类市场'
ws.append(['棉朵BloomBaby · 东南亚品类市场数据（泰国+越南，2025年度，基准日2025-11-01）'])
ws.append(['口径：市场=泰国+越南通过Shopee/Lazada/TikTok Shop等线上渠道可触达的母婴品类市场；金额USD M；CAGR为近3年复合增速；CR5为前5名合计份额；合规门槛：低=标签/纺织品类合规即可，中=需完成化妆品/食品接触/玩具类备案认证，高=需专项器械或强制认证'])
ws.append([])
ws.append(['一级类目', '泰国市场(USD M)', '越南市场(USD M)', '合计(USD M)', '市场CAGR%', 'CR5%', 'SEA中位价(USD)',
           '价格带下限', '价格带上限', '合规门槛', '市场备注'])
notes = {'消耗品': '纸尿裤+湿巾，复购刚需', '喂养': '奶瓶/辅食/水具', '家居': '床品/床垫/护栏',
         '出行': '婴儿车/座椅/背带，大件', '洗护': '洗护/护肤', '玩具': '益智/感统玩具',
         '健康': '监测器械', '服饰': '季节服饰', '配件': '车配/雨具'}
for c in order:
    m = SEA[c]
    ws.append([c, m['th'], m['vn'], m['mkt'], m['cagr'], m['cr5'], m['median'],
               m['band'][0], m['band'][1], m['gate'], notes[c]])
ws.append([])
ws.append(['合计', sum(m['th'] for m in SEA.values()), sum(m['vn'] for m in SEA.values()),
           round(total_mkt, 1), '', '', '', '', '', '', '泰国占比约56%'])
for row in ws.iter_rows(min_row=4, max_row=4):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([10, 16, 16, 14, 12, 10, 16, 12, 12, 12, 30], 'ABCDEFGHIJK'):
    ws.column_dimensions[col].width = w
wb1.save(ROOT / 'attachments/附件01_东南亚品类市场数据.xlsx')

# ============ 附件02 ============
wb2 = openpyxl.Workbook()
ws = wb2.active
ws.title = '品类资产与适配'
ws.append(['棉朵BloomBaby · 品类资产与东南亚供应链适配（2025-11-01）'])
ws.append(['口径：在售SKU数取自SKU主数据；可直接售=无需改款/认证/电压适配即可上架的SKU数；需新增认证=需完成东南亚合规备案或认证的SKU数；交期=海运+清关到曼谷/胡志明仓天数；SEA目标价=商品中心按东南亚价格带拟定零售价(USD)'])
ws.append(['一级类目', '在售SKU数', '可直接售SKU数', '需新增认证SKU数', '供应链交期(天)', '包装合规', 'SEA目标价(USD)', '供应链评级', '适配备注'])
for c in order:
    f = FIT[c]
    ws.append([c, f['skus'], f['direct'], f['cert'], f['lead'], f['pack'], f['price'],
               SUPPLY[c], f['note']])
for row in ws.iter_rows(min_row=4, max_row=4):
    for c in row:
        c.font = Font(bold=True)
        c.fill = PatternFill('solid', fgColor='DDEBF7')
for w, col in zip([10, 12, 16, 18, 16, 12, 16, 12, 70], 'ABCDEFGHI'):
    ws.column_dimensions[col].width = w

ws2 = wb2.create_sheet('SKU级适配明细')
ws2.append(['一级类目', '在售SKU', '可直接售', '需新增认证/备案', '适配说明'])
for c in order:
    for sku, direct, cert, note in SKU_DETAIL[c]:
        ws2.append([c, sku, direct, cert, note])
for row in ws2.iter_rows(min_row=2):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([10, 12, 12, 16, 60], 'ABCDE'):
    ws2.column_dimensions[col].width = w
wb2.save(ROOT / 'attachments/附件02_品类资产与供应链适配.xlsx')

# ============ 附件03 评分规则 ============
wb3 = openpyxl.Workbook()
ws = wb3.active
ws.title = '进入评分规则'
ws.append(['棉朵BloomBaby · 东南亚品类进入机会评分规则（2025-10-28版，海外运营中心批准）'])
ws.append(['规则编号', '规则名称', '规则内容'])
rules = [
    ('SEA-01', '市场吸引力M',
     'M=0.35×S1+0.25×S2+0.20×S3+0.20×S4；S1增速分=min(东南亚市场CAGR×6,100)；S2竞争分=100−CR5；S3价格带分：SEA目标价/SEA中位价比值r∈[0.8,1.3]得100分，r>1.3按max(0,100−(r−1.3)/0.3×100)计，r<0.8按75分计（低价走量型）；S4规模分=min(泰国+越南市场规模÷8,100)；数据取自附件01/02'),
    ('SEA-02', '进入可行性F',
     'F=0.35×F1+0.25×F2+0.20×F3+0.20×F4；F1直接可售占比=可直接售SKU数÷在售SKU数×100；F2认证就绪度=(1−需新增认证SKU数÷在售SKU数)×100；F3供应链评级分：A=95、A-=88、B+=82、B=75、C+=65、C=55；F4交期分=max(0,100−max(交期−30,0)×2)；数据取自附件02'),
    ('SEA-03', '综合得分',
     'T=0.55×M+0.45×F，保留1位小数；市场吸引力权重略高于可行性，因东南亚为增量市场选品'),
    ('SEA-04', '合规一票否决',
     '东南亚合规门槛=高 且 F2<50（认证就绪度不足五成）的品类直接判"不进入"，不参与T值分级；本规则与T值分级并行，取更严格者'),
    ('SEA-05', '进入分级',
     'T≥72→首批进入；58≤T<72→二批评估；45≤T<58→暂缓；T<45→不进入；首批进入品类数≤3个，按T降序取前3（若并列按M降序）'),
    ('SEA-06', '数据口径',
     '市场数据为泰国+越南可及市场（Shopee/Lazada/TikTok Shop覆盖）；SEA目标价为商品中心拟定零售价(USD)；在售SKU数以SKU主数据为准；所有得分可由附件01/02字段按公式复算'),
    ('SEA-07', '时间窗口',
     '2026Q2东南亚站上线；首批品类须在2026-02-28前完成选品冻结；二批品类Q3评审；合规认证周期计入进入时间表'),
    ('SEA-08', '交付要求',
     '输出《东南亚品类进入评估报告》：含评分口径、逐品类M/F/T得分明细、四级分级清单、首批品类进入模式与时间建议、TH/VN市场拆分分析'),
]
for r in rules:
    ws.append(list(r))
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([10, 20, 130], 'ABC'):
    ws.column_dimensions[col].width = w
wb3.save(ROOT / 'attachments/附件03_进入机会评分规则.xlsx')

# ============ 附件04 ============
wb4 = openpyxl.Workbook()
ws = wb4.active
ws.title = '进入约束'
ws.append(['棉朵BloomBaby · 东南亚进入约束（2025-10-28版，海外运营中心批准）'])
ws.append(['约束编号', '约束类型', '内容'])
cons = [
    ('SEA-RC-01', '预算上限',
     '2026年东南亚站总预算280万美元：首批品类合计投入≤120万美元（二批品类合计≤60万、暂缓品类≤20万）；单一首批品类预算≤70万美元'),
    ('SEA-RC-02', '团队编制',
     '东南亚团队编制6人：泰国2人、越南2人、跨境供应链1人、本地化运营1人；首批品类每个配置≥1名专职运营'),
    ('SEA-RC-03', '进入模式',
     '首批品类以"跨境直邮+本地仓预售"模式上线：首批SKU先走跨境直邮验证动销，本地仓（曼谷/胡志明）Q3评估建仓；二批品类仅直邮'),
    ('SEA-RC-04', '渠道矩阵',
     '泰国：Shopee TH+TikTok Shop TH+Lazada TH；越南：Shopee VN+TikTok Shop VN；首发站点按品类T值与市场规模确定，泰国为优先市场'),
    ('SEA-RC-05', '合规红线',
     '合规门槛=高的品类（出行/健康）进入前须完成专项认证并通过法务审查；认证周期>6个月的品类自动顺延至二批之后'),
    ('SEA-RC-06', '退出机制',
     '首批品类上线后90天GMV<预期50%启动复盘；连续两个季度未达标品类降级为维持观察，不再追加投入'),
]
for r in cons:
    ws.append(list(r))
for row in ws.iter_rows(min_row=3):
    for c in row:
        c.alignment = Alignment(vertical='center', wrap_text=True)
for w, col in zip([14, 14, 130], 'ABC'):
    ws.column_dimensions[col].width = w
wb4.save(ROOT / 'attachments/附件04_东南亚进入约束.xlsx')

# ============ 交付物 ============
wbk = openpyxl.Workbook()
w = wbk.active
w.title = '评分口径'
w.append(['东南亚品类进入评估报告（评估基准日 2025-11-01）'])
w.append([])
w.append(['项目', '内容'])
w.append(['数据来源', '附件01东南亚品类市场、附件02品类资产与适配、附件03规则SEA-01~08、附件04约束SEA-RC-01~06'])
w.append(['市场口径', '泰国+越南Shopee/Lazada/TikTok Shop可及市场，USD M'])
w.append(['市场吸引力M', 'M=0.35×S1+0.25×S2+0.20×S3+0.20×S4（增速/竞争/价格带/规模）'])
w.append(['进入可行性F', 'F=0.35×F1+0.25×F2+0.20×F3+0.20×F4（可售占比/认证就绪/供应链/交期）'])
w.append(['综合得分', 'T=0.55×M+0.45×F；合规门槛高且F2<50→不进入'])
w.append(['分级', '≥72首批/58~72二批/45~58暂缓/<45不进入；首批≤3个'])

w = wbk.create_sheet('逐品类得分明细')
w.append(['优先级', '一级类目', 'S1增速', 'S2竞争', 'S3价格带', 'S4规模', '市场吸引力M',
          'F1可售', 'F2认证', 'F3供应链', 'F4交期', '进入可行性F', '综合得分T', '合规否决', '分级', '关键驱动/约束'])
notes_map = {
    '服饰': '唯一F1=100可直接售品类;增速11%+门槛低;但盘子小(210M)且仅1 SKU',
    '喂养': '增速13%+CR5仅30%最分散;辅食机需电压适配+FDA认证是主要约束',
    '消耗品': '刚需复购+增速9%;但需新增认证2个SKU(纸尿裤注册备案),交期38天',
    '玩具': '增速14%最高+CR5=24%最分散;但3个SKU全部需TISI/QCVN认证,F1=F2=0可行性垫底',
    '家居': '可行性尚可(直售2/5);但SEA目标价24为中位价1.6倍,S3=0高端受限',
    '洗护': 'M=54.1尚可;但2个SKU均需两国化妆品备案,F1=F2=0,F=36.6',
    '健康': '合规门槛高+F2=0触发一票否决:FDA二类+MDAL认证周期长',
    '出行': '大件高端化价格带错位(S3=0)+安全座椅认证壁垒+交期52天最长',
    '配件': '增速4%+规模85M最小+需改款+交期50天,全线最弱',
}
for i, c in enumerate(order):
    r = results[c]
    w.append([i+1, c, r['s1'], r['s2'], r['s3'], r['s4'], r['M'],
              r['f1'], r['f2'], r['f3'], r['f4'], r['F'], r['T'],
              '是' if r['veto'] else '否', r['grade'], notes_map[c]])

w = wbk.create_sheet('分级与首批建议')
w.append(['分级', '品类数', '品类清单', '建议动作'])
groups = {'首批进入': [], '二批评估': [], '暂缓': [], '不进入': []}
for c in order:
    groups[results[c]['grade']].append(c)
act = {'首批进入': '跨境直邮+本地仓预售,泰国首发越南跟进,2026Q2上线',
       '二批评估': '完成认证/改款后Q3评审,仅直邮模式',
       '暂缓': '等待市场或认证条件成熟,不投入预算',
       '不进入': '不进入;合规否决品类待认证路径明确后重评'}
for g, cats_ in groups.items():
    w.append([g, len(cats_), '、'.join(cats_), act[g]])
w.append([])
w.append(['合计', 9, '、'.join(order), '首批品类数≤3符合SEA-05'])

w = wbk.create_sheet('TH-VN市场拆分')
w.append(['一级类目', '泰国(USD M)', '越南(USD M)', '泰国占比%', '首批建议市场顺序'])
for c in ['服饰', '喂养', '消耗品', '玩具']:
    m = SEA[c]
    w.append([c, m['th'], m['vn'], round(m['th'] / m['mkt'] * 100, 1),
              '泰国首发→越南30天跟进' if c in ('服饰', '喂养') else '二批评估后定'])
w.append([])
w.append(['说明', '泰国市场规模占东南亚合计约56%', '越南增速更快但客单更低', '', ''])

w = wbk.create_sheet('汇总校验')
w.append(['校验项', '数值', '说明'])
w.append(['品类总数', 9, '一级类目全量'])
w.append(['在售SKU总数', 27, '与SKU主数据一致'])
w.append(['东南亚市场合计(USD M)', round(total_mkt, 1), 'TH+VN可及市场'])
w.append(['首批进入品类数', len(groups['首批进入']), '、'.join(groups['首批进入'])])
w.append(['不进入品类数', len(groups['不进入']), '、'.join(groups['不进入'])])
w.append(['合规否决触发', '健康', '门槛高+F2=0'])

for wsx in wbk.worksheets:
    for row in wsx.iter_rows():
        for c in row:
            c.alignment = Alignment(vertical='center', wrap_text=(wsx.title != '逐品类得分明细'))
wbk.save(ROOT / 'deliverables/东南亚品类进入评估报告.xlsx')

# ============ derived.json ============
out = {
    'cats': {c: results[c] for c in order},
    'order': order,
    'grade_groups': {g: groups[g] for g in groups},
    'total_mkt': round(total_mkt, 1),
    'th_total': sum(m['th'] for m in SEA.values()),
    'vn_total': sum(m['vn'] for m in SEA.values()),
}
json.dump(out, open(ROOT / 'tmp/derived.json', 'w'), ensure_ascii=False, indent=1)
print('DONE')
