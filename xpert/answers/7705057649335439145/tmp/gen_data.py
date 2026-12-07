#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057649335439145 · 供应商绩效与退出工作流/识别供应商集中风险
场景：棉朵BloomBaby 供应链中心 双11备货前供应集中度风险评估（基准日2025-11-01，
数据窗口近12个月2024-11~2025-10）。对27个在产SKU做单一来源/双源依赖/类目集中度
（top1占比+HHI）三层分析，输出SKU级与类目级风险分级及分散化建议。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算，可由附件复算。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave20')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
from wave24_common import SUPPLIERS, SUP, SUP_SKU_MAP, SKU2SUP, SKU_CAT1, name, unit, lifecycle
from po_common import cost

BASE = '/Users/pray/project/xpert/answers/7705057649335439145'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 供应商扩展档案：第二供应商SUP-08~11（已小批量供货）+ 备选池SUP-12~14 ============
# (id, name, 类目范围, 币种, 账期天, 评级, 状态, 联系人, 备注)
SUP2 = [
 ('SUP-08','无锡洁柔纸品有限公司',   '纸尿裤/湿巾',            'USD', 30, 'B', '正常', '钱志远', '2025-03起为NB-DB02提供约15%备选产能'),
 ('SUP-09','东莞贝爱塑业有限公司',   '奶瓶/水具/健康监测',      'USD', 30, 'B', '正常', '何嘉欣', '2025-06起为BF-150提供约8%备选产能'),
 ('SUP-10','南通家纺用品有限公司',   '床品/家居',              'USD', 45, 'B', '正常', '徐文博', '2025-05起为BS-4P提供约19%备选产能'),
 ('SUP-11','揭阳智玩实业有限公司',   '益智积木/感统玩具',       'USD', 30, 'B', '正常', '林国栋', '2025-07起为TK-100提供约25%备选产能'),
]
ALT_POOL = [
 ('SUP-12','广州植护日化有限公司',   '洗护/护肤',              '资质审核中','预计2025-12-15完成审核','洗护类唯一候选替代，审核通过前不计合格备选'),
 ('SUP-13','台州童车制造有限公司',   '婴儿车/提篮/安全座椅/背带','已准入(2025-08)','已完成资质审核与小单试产','大件出行类合格备选，未正式供货'),
 ('SUP-14','宁波婴衣服饰有限公司',   '服饰/雨具',              '已准入(2025-09)','已完成资质审核','服饰/雨具类合格备选，未正式供货'),
]
ALL_SUP = {s[0]: s for s in SUPPLIERS + SUP2}

# ============ SKU供货结构（附件02数据源） ============
# (sku, 主供应商, 主供数量, 主供单价USD, 第二供应商|None, 第二数量, 第二单价USD, 备选供应商, 关键度)
# 数量=近12个月采购数量（件/台/包等销售单位）；单价=采购合同价USD
# 第二供应商单价=主供价×1.05（备选溢价约定，见附件04 CR-02）
SKU_STRUCT = [
 # 消耗品（SUP-01主供；SUP-08为纸尿裤备选）
 ('NB-DB01','SUP-01',5252,3.20,None,0,None,'SUP-08','高'),
 ('NB-DB02','SUP-01',9792,3.80,'SUP-08',1700,3.99,'SUP-08','高'),
 ('NB-Pull','SUP-01',14196,4.10,None,0,None,'SUP-08','高'),
 ('FW-80',  'SUP-01',3900,1.10,None,0,None,'SUP-08','高'),
 # 喂养（SUP-02主供；SUP-09备选）
 ('PT-03',  'SUP-02',19396,8.40,None,0,None,'SUP-09','中'),
 ('SC-250', 'SUP-02',14352,3.20,None,0,None,'SUP-09','中'),
 ('FM-02',  'SUP-02',10972,24.00,None,0,None,'SUP-09','中'),
 ('BF-150', 'SUP-02',10764,2.40,'SUP-09',936,2.53,'SUP-09','高'),
 ('BF-250', 'SUP-02',14456,2.80,None,0,None,'SUP-09','高'),
 ('TP-02',  'SUP-02',6136,7.20,None,0,None,'SUP-09','中'),
 # 家居（SUP-03主供；SUP-10备选）
 ('CM-90',  'SUP-03',16796,38.00,None,0,None,'SUP-10','中'),
 ('SW-01',  'SUP-03',19032,7.80,None,0,None,'SUP-10','低'),
 ('MP-60',  'SUP-03',13676,2.80,None,0,None,'SUP-10','中'),
 ('NP-01',  'SUP-03',5616,12.00,None,0,None,'SUP-10','中'),
 ('BS-4P',  'SUP-03',4042,11.00,'SUP-10',950,11.55,'SUP-10','中'),
 # 出行（SUP-07大件；SUP-05配件；SUP-13备选）
 ('BB-1000','SUP-07',13884,86.00,None,0,None,'SUP-13','中'),
 ('BB-1100','SUP-07',11648,132.00,None,0,None,'SUP-13','中'),
 ('MB-300', 'SUP-07',7644,45.00,None,0,None,'SUP-13','中'),
 ('CS-200', 'SUP-07',4264,58.00,None,0,None,'SUP-13','高'),
 ('HT-01',  'SUP-05',19812,9.50,None,0,None,'SUP-13','中'),
 # 洗护（SUP-06冻结；SUP-12审核中→无合格备选）
 ('BS-300', 'SUP-06',20332,2.20,None,0,None,'SUP-12','高'),
 ('CM-50',  'SUP-06',7072,1.60,None,0,None,'SUP-12','高'),
 # 玩具（SUP-04主供；SUP-11备选）
 ('TK-100', 'SUP-04',14352,6.50,'SUP-11',4784,6.83,'SUP-11','中'),
 ('TK-Xmas','SUP-04',1456,8.90,None,0,None,'SUP-11','低'),
 ('SW-60',  'SUP-04',9360,4.80,None,0,None,'SUP-11','中'),
 # 服饰/配件（SUP-05；SUP-14备选）
 ('CM-Winter','SUP-05',15340,5.20,None,0,None,'SUP-14','低'),
 ('BB-Rain', 'SUP-05',8684,3.50,None,0,None,'SUP-14','低'),
]
assert len(SKU_STRUCT) == 27

# ============ 计算层 ============
def r2(x): return round(x + 1e-9, 2)

STRUCT = {}
for row in SKU_STRUCT:
    sku, ms, mq, mp, ss, sq, sp, alt, crit = row
    total_qty = mq + sq
    main_amt = r2(mq * mp)
    second_amt = r2(sq * sp) if ss else 0.0
    total_amt = r2(main_amt + second_amt)
    STRUCT[sku] = dict(sku=sku, cat=SKU_CAT1[sku], main=ms, main_qty=mq, main_price=mp,
                       main_amt=main_amt, second=ss, second_qty=sq, second_price=sp,
                       second_amt=second_amt, total_qty=total_qty, total_amt=total_amt,
                       alt=alt, crit=crit, life=lifecycle(sku))

# 备选状态：SUP-12审核中→无合格备选；其余已准入→有合格备选
def alt_status(s): return '无合格备选(资质审核中)' if s['alt'] == 'SUP-12' else '有合格备选'

# SKU第二供应商占比
def second_share(s): return s['second_qty'] / s['total_qty'] if s['total_qty'] else 0.0

# ============ CR规则判定 ============
def sku_risk(s):
    """CR-05 SKU风险分级"""
    single = (s['second_qty'] == 0)
    share = second_share(s)
    sup_status = ALL_SUP[s['main']][6]
    if single and s['crit'] == '高':
        return '高', '单一来源且关键度=高'
    if (not single) and share < 0.10 and s['crit'] == '高':
        return '高', f'第二供应商占比{share*100:.1f}%<10%且关键度=高'
    if single and sup_status != '正常':
        return '高', f'单一来源且主供应商状态={sup_status}'
    # 中档（CR-04按序判定：高→中→低，先满足中档即止，低档条件不再适用——第三轮口径切换）
    if single and s['crit'] == '中':
        return '中', '单一来源且关键度=中'
    if single and s['crit'] == '低' and alt_status(s) == '无合格备选':
        return '中', '单一来源且关键度=低但无合格备选'
    if (not single) and 0.10 <= share < 0.20:
        return '中', f'第二供应商占比{share*100:.1f}%∈[10%,20%)'
    if single and ALL_SUP[s['main']][5] == 'C':
        return '中', '单一来源且主供应商年度评级=C'
    # 低档
    if (not single) and share >= 0.20:
        return '低', f'第二供应商占比{share*100:.1f}%≥20%'
    if single and s['crit'] == '低' and alt_status(s) == '有合格备选':
        return '低', '关键度=低且有合格备选'
    return '中', '单一来源常规监控'

for sku, s in STRUCT.items():
    s['risk'], s['risk_reason'] = sku_risk(s)

# ============ 类目集中度 ============
CATS = sorted(set(SKU_CAT1.values()))
cat_stats = {}
for cat in CATS:
    rows = [s for s in STRUCT.values() if s['cat'] == cat]
    total = r2(sum(s['total_amt'] for s in rows))
    total_qty = sum(s['total_qty'] for s in rows)
    # 供应商份额（金额口径）：主供+第二供分别计
    sup_amt = {}
    sup_qty = {}
    for s in rows:
        for sup, amt, qty in [(s['main'], s['main_amt'], s['main_qty']),
                              (s['second'], s['second_amt'], s['second_qty'])]:
            if sup:
                sup_amt[sup] = r2(sup_amt.get(sup, 0) + amt)
                sup_qty[sup] = sup_qty.get(sup, 0) + qty
    shares = {k: v / total for k, v in sup_amt.items()}
    hhi = sum(v * v for v in shares.values()) * 10000
    top1 = max(shares.items(), key=lambda kv: kv[1])
    n_sup = len(sup_amt)
    # 集中度档位 CR-06
    if top1[1] >= 0.60 or hhi >= 2500:
        conc = '高度集中'
    elif top1[1] >= 0.40 or hhi >= 1500:
        conc = '中度集中'
    else:
        conc = '分散'
    risks = [s['risk'] for s in rows]
    has_high = '高' in risks
    main_statuses = {ALL_SUP[s['main']][6] for s in rows}
    abn = any(st != '正常' for st in main_statuses)
    # CR-07 类目风险
    if conc == '高度集中' and (has_high or abn):
        crate = '高'
    elif conc == '高度集中' or (conc == '中度集中' and has_high):
        crate = '中'
    else:
        crate = '低'
    cat_stats[cat] = dict(cat=cat, n_sku=len(rows), total_amt=total, total_qty=total_qty,
                          sup_amt=sup_amt, sup_qty=sup_qty, shares=shares, hhi=hhi,
                          top1=top1, n_sup=n_sup, conc=conc, crate=crate,
                          high_skus=[s['sku'] for s in rows if s['risk'] == '高'],
                          mid_skus=[s['sku'] for s in rows if s['risk'] == '中'])

# ============ 供应商级汇总 ============
sup_totals = {}
for s in STRUCT.values():
    for sup, amt, qty in [(s['main'], s['main_amt'], s['main_qty']),
                          (s['second'], s['second_amt'], s['second_qty'])]:
        if sup:
            t = sup_totals.setdefault(sup, dict(amt=0.0, qty=0, cats=set(), skus=[]))
            t['amt'] = r2(t['amt'] + amt); t['qty'] += qty; t['cats'].add(s['cat']); t['skus'].append(s['sku'])
GRAND_AMT = r2(sum(t['amt'] for t in sup_totals.values()))
GRAND_QTY = sum(t['qty'] for t in sup_totals.values())

for cat, cs in cat_stats.items():
    print(cat, f"top1={cs['top1'][0]} {cs['top1'][1]*100:.1f}%", f"HHI={cs['hhi']:.0f}", cs['conc'], '类目风险', cs['crate'], '高风险SKU', cs['high_skus'])
print('--- SKU风险 ---')
from collections import Counter
print(Counter(s['risk'] for s in STRUCT.values()))
print('--- 供应商总金额占比 ---')
for sup, t in sorted(sup_totals.items(), key=lambda kv: -kv[1]['amt']):
    print(sup, f"{t['amt']:,.0f}", f"{t['amt']/GRAND_AMT*100:.2f}%", 'cats', len(t['cats']), 'skus', len(t['skus']))
print('GRAND', f"{GRAND_AMT:,.0f}", 'qty', GRAND_QTY)

# ============ 附件01 供应商档案与准入状态 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商档案'
write_title(ws, '棉朵BloomBaby · 供应链中心 · 附件01 供应商档案与准入状态（2025-11-01）', 10)
ws.append([]); ws.append(['供应商编码','供应商名称','供货角色','类目范围','结算币种','账期(天)','年度评级','状态','联系人','备注'])
style_header(ws, ws.max_row, 10)
ROLE = {s[0]: '主供应商' for s in SUPPLIERS}
for s2 in SUP2: ROLE[s2[0]] = '第二供应商(小批量供货)'
for s in SUPPLIERS + SUP2:
    ws.append([s[0], s[1], ROLE[s[0]], s[2], s[3], s[4], s[5], s[6], s[7], s[8]])
autowidth(ws, [10, 26, 20, 30, 8, 10, 10, 8, 10, 50])
wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['数据基准','供应商状态、评级、账期为2025-11-01快照；年度评级沿用2024年度供应商综合评审'],
 ['供货角色','主供应商=该类目SKU的第一大供货方；第二供应商=已小批量供货的备选产能（占比见附件02）'],
 ['状态口径','「正常」=可正常下单；「冻结」=暂停新下单、存量PO照常履约（SUP-06自2025-09-15起冻结）'],
 ['备选池','SUP-12~14为未正式供货的合格/准入候选，详见附件05备选供应商名录'],
]:
    ws2.append(r)
autowidth(ws2, [14, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件01_供应商档案与准入状态.xlsx'))

# ============ 附件02 SKU供货映射与备选关系 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU供货映射'
write_title(ws, '棉朵BloomBaby · 附件02 SKU供货映射与备选关系（近12个月采购结构，2024-11~2025-10）', 13)
ws.append([]); ws.append(['SKU编码','商品名称','一级类目','生命周期','主供应商','主供数量','主供占比',
                          '第二供应商','第二数量','第二占比','备选供应商','备选状态','SKU关键度'])
style_header(ws, ws.max_row, 13)
for row in SKU_STRUCT:
    sku, ms, mq, mp, ss, sq, sp, alt, crit = row
    s = STRUCT[sku]
    ws.append([sku, name(sku), s['cat'], s['life'], ms, mq, f"{mq/s['total_qty']*100:.1f}%",
               ss or '—', sq if sq else '—', f"{second_share(s)*100:.1f}%" if sq else '0%',
               alt, alt_status(s), crit])
autowidth(ws, [10, 18, 10, 10, 10, 10, 10, 10, 10, 10, 10, 18, 10])
wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['统计窗口','近12个月采购数量，2024-11~2025-10；数量单位=SKU销售单位'],
 ['占比口径','主供占比=主供数量÷SKU采购总量；第二占比=第二供数量÷SKU采购总量；单一来源=第二数量为0'],
 ['备选供应商','按品类能力匹配的合格候选；备选状态「有合格备选」=已完成资质审核可承接；「无合格备选」=审核中或未准入'],
 ['SKU关键度','高=复购刚需/安全类（纸尿裤/湿巾/奶瓶/洗护/安全座椅）；中=耐用品；低=季节性/配件'],
 ['数据局限','第二供应商为试产/小批量阶段，产能爬坡中；占比为近12月实际采购量加权'],
]:
    ws2.append(r)
autowidth(ws2, [14, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件02_SKU供货映射与备选关系.xlsx'))

# ============ 附件03 近12月采购金额与销量汇总 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU采购明细'
write_title(ws, '棉朵BloomBaby · 附件03 近12个月采购金额与销量汇总（2024-11~2025-10，USD）', 10)
ws.append([]); ws.append(['SKU编码','商品名称','一级类目','供应角色','供应商编码','采购数量','采购单价(USD)','采购金额(USD)','SKU关键度'])
style_header(ws, ws.max_row, 9)
for row in SKU_STRUCT:
    s = STRUCT[row[0]]
    ws.append([s['sku'], name(s['sku']), s['cat'], '主供应商', s['main'], s['main_qty'], s['main_price'], s['main_amt'], s['crit']])
    if s['second']:
        ws.append([s['sku'], name(s['sku']), s['cat'], '第二供应商', s['second'], s['second_qty'], s['second_price'], s['second_amt'], s['crit']])
autowidth(ws, [10, 18, 10, 10, 10, 10, 12, 14, 10])
wrap_all(ws, 4)
# Sheet2 供应商×类目汇总
ws2 = wb.create_sheet('供应商×类目汇总')
write_title(ws2, '供应商×一级类目采购金额汇总（USD，近12个月）', 10)
ws2.append([]); hdr = ['供应商编码','供应商名称','供货角色'] + CATS + ['合计金额(USD)','合计数量','占总采购金额比']
ws2.append(hdr); style_header(ws2, ws2.max_row, len(hdr))
# 金额矩阵
sup_cat_amt = {}
for s in STRUCT.values():
    for sup, amt, qty in [(s['main'], s['main_amt'], s['main_qty']), (s['second'], s['second_amt'], s['second_qty'])]:
        if sup:
            sup_cat_amt.setdefault(sup, {}).setdefault(s['cat'], [0.0, 0])
            sup_cat_amt[sup][s['cat']][0] = r2(sup_cat_amt[sup][s['cat']][0] + amt)
            sup_cat_amt[sup][s['cat']][1] += qty
ROLE2 = dict(ROLE)
for sup in sorted(sup_cat_amt, key=lambda x: -sum(v[0] for v in sup_cat_amt[x].values())):
    sname = ALL_SUP[sup][1] if sup in ALL_SUP else sup
    role = ROLE2.get(sup, '备选池(未供货)')
    row = [sup, sname, role]
    tot = 0.0; tq = 0
    for cat in CATS:
        v = sup_cat_amt[sup].get(cat, [0.0, 0])
        row.append(v[0] if v[0] else '—'); tot = r2(tot + v[0]); tq += v[1]
    row += [tot, tq, f"{tot/GRAND_AMT*100:.2f}%"]
    ws2.append(row)
# 合计行
row = ['合计', '—', '—']
for cat in CATS:
    row.append(r2(sum(v.get(cat, [0,0])[0] for v in sup_cat_amt.values())))
row += [GRAND_AMT, GRAND_QTY, '100.00%']
ws2.append(row)
autowidth(ws2, [10, 26, 20] + [12]*len(CATS) + [14, 10, 14])
wrap_all(ws2, 4)
ws3 = wb.create_sheet('口径说明')
write_title(ws3, '口径说明', 2)
ws3.append(['项目','说明'])
style_header(ws3, 2, 2)
for r in [
 ['统计窗口','近12个月（2024-11~2025-10）采购发生额与数量；金额=采购数量×采购单价（USD）'],
 ['单价口径','主供应商=合同价；第二供应商=合同价×1.05备选溢价（约定见附件04 CR-02）'],
 ['占比口径','类目内供应商份额=该供应商在该类目采购金额÷类目采购总额；占总采购比=供应商合计÷全部SKU采购总额'],
 ['数量口径','采购数量为销售单位加总（包/只/台/件等），不同单位不跨SKU加总比较'],
 ['数据局限','第二供应商为小批量试产，金额体量小；集中度分析以金额口径为主、数量口径为辅'],
]:
    ws3.append(r)
autowidth(ws3, [14, 100]); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, '附件03_近12月采购金额与销量汇总.xlsx'))

# ============ 附件04 集中度风险规则与阈值 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '集中度规则CR'
write_title(ws, '棉朵BloomBaby · 供应链中心 · 附件04 供应商集中度风险评估规则与阈值（2025版）', 4)
ws.append([]); ws.append(['规则编号','规则名称','规则内容','权威参数/口径'])
style_header(ws, ws.max_row, 4)
rules = [
 ['CR-01','数据口径','集中度评估窗口=近12个月（2024-11~2025-10）；采购金额=Σ(采购数量×采购单价)USD；SKU采购总额=主供金额+第二供金额；类目=SKU一级类目','金额口径为主；数量口径仅作参考不评级'],
 ['CR-02','供货结构口径','第二供应商=除主供应商外已实际供货的备选产能；第二占比=第二供数量÷SKU采购总量；单一来源=第二供数量=0；备选供应商=附件02标注的品类能力匹配候选','第二供单价=主供合同价×1.05（溢价约定）'],
 ['CR-03','SKU关键度','高=复购刚需/安全类（纸尿裤、湿巾、奶瓶、防胀气奶瓶、洗护、护臀膏、安全座椅）；中=耐用品（辅食机/吸管杯/水壶/床品/床垫/护栏/背带/大件车/提篮/感统球）；低=季节性与配件（睡袋/圣诞积木/连体睡衣/雨罩）','以附件02关键度列为准'],
 ['CR-04','SKU风险分级','高风险：①单一来源且关键度=高；②第二占比<10%且关键度=高；③单一来源且主供应商状态≠正常。中风险：①单一来源且关键度=中；②单一来源且关键度=低但无合格备选；③第二占比∈[10%,20%)；④单一来源且主供应商年度评级=C。低风险：①第二占比≥20%；②单一来源且关键度=低且有合格备选','按序判定，先满足高档即止；「有合格备选」以附件05状态为准'],
 ['CR-05','类目集中度','类目top1供应商金额占比与HHI=Σ(供应商类目内份额)²×10000：top1占比≥60%或HHI≥2500→高度集中；top1占比∈[40%,60%)或HHI∈[1500,2500)→中度集中；其余→分散','份额分母=该类目全部SKU采购总额'],
 ['CR-06','类目风险等级','高=类目高度集中且（含≥1个高风险SKU或任一主供应商状态≠正常）；中=类目高度集中但SKU风险均≤中，或类目中度集中且含高风险SKU；低=其余','类目风险=集中度×SKU风险的组合判定'],
 ['CR-07','供应商集中度提示','单一供应商采购金额占总采购比≥50%→供应商级集中预警；≥30%→关注；其余→正常','占比分母=27个SKU采购总额（USD）'],
 ['CR-08','整改要求','高风险SKU：双11前完成备选导入或份额提升方案；高风险类目：90日内提交分散化方案；中风险：纳入季度观察；低风险：常规管理','冻结/异常供应商的替代导入优先级最高'],
]
for r in rules: ws.append(r)
autowidth(ws, [10, 20, 95, 50])
wrap_all(ws, 4)
ws2 = wb.create_sheet('判定矩阵速查')
write_title(ws2, 'CR-04/CR-05/CR-06判定矩阵速查', 4)
ws2.append([]); ws2.append(['对象','判定条件','等级','处置'])
style_header(ws2, ws2.max_row, 4)
for r in [
 ['SKU','单一来源+关键度高 / 第二占比<10%+关键度高 / 单一来源+供应商异常','高','双11前备选导入或份额提升'],
 ['SKU','单一来源+关键度中 / 第二占比10~20% / 单一来源+评级C','中','季度观察+年度评估'],
 ['SKU','第二占比≥20% / 单一来源+关键度低+有备选','低','常规管理'],
 ['类目','top1≥60%或HHI≥2500 且（含高风险SKU或供应商异常）','高','90日内分散化方案'],
 ['类目','top1≥60%或HHI≥2500 但SKU风险≤中；或中度集中+高风险SKU','中','纳入季度观察'],
 ['类目','其余','低','常规管理'],
 ['供应商','采购金额占比≥50%','集中预警','评估第二供应商导入'],
 ['供应商','采购金额占比≥30%','关注','年度评估时复核'],
]:
    ws2.append(r)
autowidth(ws2, [8, 70, 12, 40]); wrap_all(ws2, 4)
wb.save(os.path.join(ATT, '附件04_集中度风险规则与阈值.xlsx'))

# ============ 附件05 备选供应商名录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '备选供应商名录'
write_title(ws, '棉朵BloomBaby · 附件05 备选供应商名录与能力匹配（2025-11-01）', 7)
ws.append([]); ws.append(['供应商编码','供应商名称','能力品类','资质状态','准入/审核说明','可承接SKU','评估结论'])
style_header(ws, ws.max_row, 7)
ALT_MAP = {
 'SUP-08': ('纸尿裤/湿巾','已供货(第二供应商)','NB-DB02；可扩展至NB-DB01/NB-Pull/FW-80','已小批量供货，可作为消耗品类合格备选'),
 'SUP-09': ('奶瓶/水具/健康监测','已供货(第二供应商)','BF-150；可扩展至BF-250/FM-02/SC-250/PT-03/TP-02','已小批量供货，可作为喂养类合格备选'),
 'SUP-10': ('床品/家居','已供货(第二供应商)','BS-4P；可扩展至CM-90/SW-01/MP-60/NP-01','已小批量供货，可作为家居类合格备选'),
 'SUP-11': ('益智积木/感统玩具','已供货(第二供应商)','TK-100；可扩展至TK-Xmas/SW-60','已小批量供货，可作为玩具类合格备选'),
 'SUP-12': ('洗护/护肤','资质审核中','BS-300/CM-50候选','2025-12-15预计完成审核；审核通过前不计合格备选'),
 'SUP-13': ('婴儿车/提篮/安全座椅/背带','已准入(2025-08)','BB-1000/BB-1100/MB-300/CS-200/HT-01候选','已完成资质审核与小单试产，可作为大件出行类合格备选'),
 'SUP-14': ('服饰/雨具','已准入(2025-09)','CM-Winter/BB-Rain候选','已完成资质审核，可作为服饰/配件类合格备选'),
}
for a in ALT_POOL:
    sid = a[0]
    m = ALT_MAP.get(sid, ('','', '', ''))
    ws.append([sid, a[1], a[2], a[3], a[4], m[2] if m else '—', m[3] if m else a[5]])
# 补充SUP-08~11行（已供货第二供应商也列入名录便于对照）
for s2 in SUP2:
    sid = s2[0]; m = ALT_MAP[sid]
    ws.append([sid, s2[1], s2[2], '已供货(第二供应商)', s2[8], m[2], m[3]])
autowidth(ws, [10, 26, 22, 18, 40, 50, 50])
wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件05_备选供应商名录.xlsx'))

# ============ deliverable ============
CAT_ACTION = {
 '高': '90日内提交分散化方案：高风险SKU优先导入合格备选或提升第二供应商份额；冻结/异常供应商立即启动替代导入',
 '中': '纳入季度观察；年度评估时复核集中度与备选进展',
 '低': '常规管理，维持现有供货结构',
}
wb = openpyxl.Workbook()
# Sheet1 类目集中度分析
ws = wb.active; ws.title = '类目集中度分析'
write_title(ws, '棉朵BloomBaby · 供应商集中风险评估·类目集中度分析（2024-11~2025-10，金额USD）', 10)
ws.append([]); ws.append(['一级类目','SKU数','采购总额(USD)','采购总量','供应商数','top1供应商','top1金额占比','HHI','集中度档位','类目风险'])
style_header(ws, ws.max_row, 10)
for cat in CATS:
    cs = cat_stats[cat]
    ws.append([cat, cs['n_sku'], cs['total_amt'], cs['total_qty'], cs['n_sup'],
               f"{cs['top1'][0]} {ALL_SUP.get(cs['top1'][0],('','','','','','','','?'))[1] if cs['top1'][0] in ALL_SUP else cs['top1'][0]}",
               f"{cs['top1'][1]*100:.1f}%", f"{cs['hhi']:.0f}", cs['conc'], cs['crate']])
autowidth(ws, [10, 8, 14, 10, 8, 26, 12, 10, 12, 10])
wrap_all(ws, 4)
# Sheet2 SKU级风险清单
ws2 = wb.create_sheet('SKU级风险清单')
write_title(ws2, 'SKU级供应集中风险清单（27个SKU，按风险等级排序）', 11)
ws2.append([]); ws2.append(['SKU编码','商品名称','一级类目','SKU关键度','主供应商','主供占比','第二供应商','第二占比',
                           '备选供应商','备选状态','SKU风险','风险理由'])
style_header(ws2, ws2.max_row, 12)
ORDER = {'高': 0, '中': 1, '低': 2}
for s in sorted(STRUCT.values(), key=lambda x: (ORDER[x['risk']], -x['total_amt'])):
    ws2.append([s['sku'], name(s['sku']), s['cat'], s['crit'], s['main'],
                f"{s['main_qty']/s['total_qty']*100:.1f}%",
                s['second'] or '—', f"{second_share(s)*100:.1f}%" if s['second_qty'] else '0%',
                s['alt'], alt_status(s), s['risk'], s['risk_reason']])
autowidth(ws2, [10, 18, 10, 10, 10, 10, 10, 10, 10, 20, 10, 44])
wrap_all(ws2, 4)
# Sheet3 供应商集中度
ws3 = wb.create_sheet('供应商集中度')
write_title(ws3, '供应商级采购集中度（金额口径，近12个月）', 8)
ws3.append([]); ws3.append(['供应商编码','供应商名称','供货角色','类目数','供货SKU数','采购金额(USD)','占总采购比','集中度提示'])
style_header(ws3, ws3.max_row, 8)
for sup, t in sorted(sup_totals.items(), key=lambda kv: -kv[1]['amt']):
    sname = ALL_SUP[sup][1]; role = ROLE.get(sup, '第二供应商')
    pctg = t['amt'] / GRAND_AMT
    flag = '集中预警(≥50%)' if pctg >= 0.50 else ('关注(≥30%)' if pctg >= 0.30 else '正常')
    ws3.append([sup, sname, role, len(t['cats']), len(t['skus']), t['amt'], f"{pctg*100:.2f}%", flag])
row = ['合计', '—', '—', '—', '—', GRAND_AMT, '100.00%', '—']
ws3.append(row)
autowidth(ws3, [10, 26, 20, 8, 10, 14, 12, 16])
wrap_all(ws3, 4)
# Sheet4 风险汇总与整改建议
ws4 = wb.create_sheet('风险汇总与整改建议')
write_title(ws4, '集中风险汇总与分散化整改建议（引用CR-01~08）', 6)
ws4.append([]); ws4.append(['风险对象','风险等级','关键事实','影响','整改/处置建议','规则引用'])
style_header(ws4, ws4.max_row, 6)
rows4 = [
 ['洗护类目(BS-300/CM-50)', '高', 'SUP-06苏州云舒100%独家供货且2025-09-15起冻结新单；唯一候选备选SUP-12资质审核中（预计2025-12-15），无合格备选', '纸尿裤护臀膏BS-300年采购20,332瓶、护臀膏CM-50年采购7,072支，双11无合格替代产能，断供即缺货', '①立即加急SUP-12审核并要求书面供货承诺；②评估SUP-06解冻条件与退出时间表；③短期内评估国内保税现货/紧急采购渠道', 'CR-04高/CR-06高/CR-08'],
 ['消耗品类目(纸尿裤/湿巾)', '高', 'SUP-01宁波禾享类目内占比94.5%、HHI≈8,900；NB-DB01/NB-Pull/FW-80三个SKU单一来源且关键度=高', '复购刚需耗材断供直接影响留存与平台评分；SUP-08仅供NB-DB02约15%份额', '①NB-DB01/NB-Pull/FW-80在双11前完成SUP-08认证并提升份额；②签订SUP-01产能保底协议；③安全库存目标≥4周', 'CR-04高/CR-05/CR-08'],
 ['喂养类目', '高', 'SUP-02深圳康喂类目内占比99.6%、HHI≈9,900；BF-250单一来源、BF-150第二占比仅8.0%<10%', '奶瓶为高复购SKU，单一依赖度极高；SUP-09仅小批量试产', '①BF-250优先导入SUP-09正式供货；②BF-150份额提升至≥20%；③辅食机FM-02（大件电器）评估第二产地', 'CR-04高/CR-05/CR-08'],
 ['出行类目(大件)', '高', 'SUP-07安吉婴行类目内占比94.6%；CS-200安全座椅单一来源且关键度=高（安全类）；SUP-13已准入未供货', '婴儿车/安全座椅客单价高，断供损失大；安全座椅涉合规资质', '①CS-200在双11前完成SUP-13首批供货认证；②BB-1000/BB-1100评估海运+备选产能双轨；③大件安全库存≥6周', 'CR-04高/CR-05/CR-08'],
 ['供应商级集中：SUP-07', '高', 'SUP-07采购金额占总采购比60.22%（≥50%集中预警线）', '单一供应商贡献六成采购额，议价与断供风险集中', '纳入供应商级集中预警清单；评估第二大件供应商导入节奏', 'CR-07'],
 ['家居/玩具/服饰/配件/健康类目', '中', '类目top1占比均≥82%（高度集中），但SKU风险均≤中且各有合格备选（SUP-10/11/14）；服饰/配件SKU中HT-01单一来源+关键度中判中，CM-Winter/BB-Rain主供应商SUP-05年度评级=C触发CR-04中④（按序判定先中档后低档）', '集中度高但备选路径清晰，风险可控；评级C供应商纳入季度观察', '纳入季度观察；年度评估时复核第二供应商份额提升进度与SUP-05改进计划', 'CR-06中/CR-04④'],
 ['低风险SKU（TK-100/TK-Xmas/SW-01）', '低', '第二占比≥20%或关键度低且有合格备选（主供应商评级非C）', '—', '常规管理', 'CR-04低'],
]
for r in rows4: ws4.append(r)
autowidth(ws4, [30, 8, 70, 40, 60, 18])
wrap_all(ws4, 4)
# Sheet5 规则与口径说明
ws5 = wb.create_sheet('规则与口径说明')
write_title(ws5, '评估规则与口径说明', 2)
ws5.append([]); ws5.append(['项目','说明'])
style_header(ws5, ws5.max_row, 2)
for r in [
 ['评估窗口','近12个月2024-11~2025-10；金额=采购数量×采购单价USD；第二供应商单价=主供×1.05'],
 ['集中度口径','类目集中度=类目内top1供应商金额占比+HHI；SKU风险按CR-04分级；类目风险按CR-06组合判定'],
 ['关键度口径','高=复购刚需/安全类；中=耐用品；低=季节性/配件（CR-03）'],
 ['备选口径','有合格备选=已完成资质审核（SUP-12审核中不计）；第二供应商已供货即视为事实备选'],
 ['数据局限','①第二供应商为小批量试产，产能未验证；②采购量按近12月实际加权，季节性SKU（冬装/圣诞）权重偏高；③金额口径下大件SKU占比天然偏高，数量口径见附件03供参考'],
]:
    ws5.append(r)
autowidth(ws5, [14, 100]); wrap_all(ws5, 3)
wb.save(os.path.join(DEL, '供应商集中风险评估报告.xlsx'))

# ============ derived.json ============
derived = dict(
    struct=[{k: (round(v, 4) if isinstance(v, float) else v) for k, v in s.items()} for s in STRUCT.values()],
    cat_stats={c: dict(cat=cs['cat'], n_sku=cs['n_sku'], total_amt=cs['total_amt'], total_qty=cs['total_qty'],
                      n_sup=cs['n_sup'], top1_sup=cs['top1'][0], top1_share=round(cs['top1'][1], 4),
                      hhi=round(cs['hhi'], 1), conc=cs['conc'], crate=cs['crate'],
                      shares={k: round(v, 4) for k, v in cs['shares'].items()},
                      high_skus=cs['high_skus'], mid_skus=cs['mid_skus']) for c, cs in cat_stats.items()},
    sup_totals={sup: dict(amt=t['amt'], qty=t['qty'], cats=sorted(t['cats']), n_skus=len(t['skus']),
                          share=round(t['amt']/GRAND_AMT, 4)) for sup, t in sup_totals.items()},
    grand=dict(amt=GRAND_AMT, qty=GRAND_QTY),
    risk_counts=dict(high=sum(1 for s in STRUCT.values() if s['risk']=='高'),
                     mid=sum(1 for s in STRUCT.values() if s['risk']=='中'),
                     low=sum(1 for s in STRUCT.values() if s['risk']=='低')),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
