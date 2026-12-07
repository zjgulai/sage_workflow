#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488291729206 提交市场进入审批（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，已营欧盟市场（荷兰仓+Amazon欧洲统一账户+CE/EN71/CPNP合规体系），
# 将存量EU运营向北欧五国延伸——低风险增量审批（非新市场立项），VP级绿色通道，增量预算上限€600k。
# 规则体系NE-01~08：全集圈定→NE-02四维加权评分→分批归属（≥70进入/55-69观察/<55暂缓）
# →预算汇总与上限校验→ROI/回收期测算→风险P×I分级→审批链核对→决议起草。
# 与同s3姊妹题差异化：T1=GCC新市场立项（董事会级+全量合规投入+渠道保证金重头），
# T5=墨西哥模式对比上会（联营vs直营）；本题=存量EU延伸增量审批（合规/仓配/账户复用+VP级通道+分批门径）。
# 自包含：市场底表/规则/EU基线/预算底账/风险排期全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
TOPIC = '北欧市场扩展审批申请'
VP_CAP = 1_000_000            # NE-05：VP级绿色通道上限（<€1,000k无需董事会）
BUDGET_CAP = 600_000          # NE-05：本次增量预算上限
GMV_FLOOR = 1_200_000         # NE-06：首年增量GMV门槛
PAYBACK_MAX = 18              # NE-06：投资回收期上限（月）
PHASE_A_DATE = '2026-05-01'
PHASE_B_DATE = '2026-08-01'
GATE_DAYS = 90                # Phase B门径：Phase A上线满90天
KPI_GMV, KPI_RET, KPI_SCORE = 'GMV达成率≥80%', '退货率≤8%', '店铺评分≥4.5'

# ============ 附件01 北欧五国市场评估底表（NE-02四维子分） ============
WEIGHTS = OrderedDict([('市场规模', 0.30), ('渠道可达性', 0.25), ('合规复用度', 0.25), ('物流时效', 0.20)])
# (市场代码, 市场, 欧盟属性, 规模, 渠道, 合规, 物流, 母婴电商规模€M, 0-4岁人口(万), 主要渠道, 尾程时效(天))
MKTS = [
 ('SE', '瑞典',   '欧盟成员', 86, 82, 92, 88, 612, 52.1, 'Amazon欧洲站+CDON+自营商城', '2-3'),
 ('DK', '丹麦',   '欧盟成员', 78, 80, 92, 86, 428, 30.9, 'Amazon欧洲站+自营商城', '2-3'),
 ('NO', '挪威',   'EEA（非欧盟关税区）', 74, 72, 82, 76, 385, 28.6, 'Amazon欧洲站+本地平台+自营商城', '3-5'),
 ('FI', '芬兰',   '欧盟成员', 68, 66, 92, 72, 305, 26.4, 'Amazon欧洲站+自营商城', '3-5'),
 ('IS', '冰岛',   'EEA（非欧盟关税区）', 42, 38, 82, 40, 38, 2.1, '本地平台', '7-10'),
]
def score(m):
    return round(m[3]*0.30 + m[4]*0.25 + m[5]*0.25 + m[6]*0.20, 2)
SCORES = OrderedDict((m[0], score(m)) for m in MKTS)
assert SCORES == {'SE': 86.9, 'DK': 83.6, 'NO': 75.9, 'FI': 74.3, 'IS': 50.6}, SCORES

# ============ 分批归属（NE-03/NE-04：≥70进入/55-69观察/<55暂缓） ============
def band(s):
    return '进入' if s >= 70 else ('观察' if s >= 55 else '暂缓')
BANDS = OrderedDict((c, band(s)) for c, s in SCORES.items())
ENTER = [c for c in SCORES if BANDS[c] == '进入']
DEFER = [c for c in SCORES if BANDS[c] == '暂缓']
assert ENTER == ['SE', 'DK', 'NO', 'FI'] and DEFER == ['IS'], (ENTER, DEFER)
ranked = sorted(ENTER, key=lambda c: -SCORES[c])
PHASE_A, PHASE_B = ranked[:2], ranked[2:]
assert PHASE_A == ['SE', 'DK'] and PHASE_B == ['NO', 'FI'], (PHASE_A, PHASE_B)

# ============ 附件03 存量EU运营基线与复用映射 ============
EU_ASSETS = [
 ('仓储物流', '荷兰鹿特丹中心仓（12,000㎡，全欧48h达）+泛欧尾程协议', '五国直发复用，仅新增北欧尾程承运商接入'),
 ('合规体系', 'CE标志+EN71玩具安全+化妆品CPNP通报+GPSR负责人+婴配/食品EU注册', '欧盟成员（SE/DK/FI）全量复用=92分；EEA（NO/IS）CE适用但需清关接入=82分'),
 ('销售账户', 'Amazon欧洲统一账户（德/法/荷/意/西已营）+自营商城多语言站', '统一账户延伸至se/dk/no/fi站点，无需新开主体'),
 ('客服与退货', 'EU多语客服中心（英/德/法）+14天无理由退货体系', '新增北欧四语外包客服坐席，退货政策沿用'),
 ('2025年EU基线业绩', 'EU区GMV €8.6M，复购率31%，平均客单价€42', '北欧测算锚：按0-4岁人口与电商渗透率比例外推'),
]
REUSE = OrderedDict((m[0], m[5]) for m in MKTS)  # 合规复用度子分
assert [REUSE[c] for c in ('SE', 'DK', 'FI')] == [92, 92, 92]
assert [REUSE[c] for c in ('NO', 'IS')] == [82, 82]

# ============ 附件04 增量投入与ROI测算底账 ============
# (行号, 阶段, 预算项, 金额€, 说明)
BUDGET = [
 ('BA-01', 'Phase A', '标签与合规本地化（瑞典语/丹麦语标签+说明书）', 36000, '复用CE/CPNP底证，仅语言层增量'),
 ('BA-02', 'Phase A', '渠道入驻与保证金（Amazon欧洲账户延伸+CDON入驻）', 48000, '存量账户延伸，费率沿用EU协议'),
 ('BA-03', 'Phase A', '首批备货（荷兰仓直发库存）', 118000, '纸尿裤/洗护/喂养三大类目共42个SKU'),
 ('BA-04', 'Phase A', '上市营销（KOL+站内广告90天）', 85000, '瑞典/丹麦双语投放'),
 ('BA-05', 'Phase A', '尾程物流接入（PostNord/GLS接口与费率谈判）', 22000, '荷兰仓至北欧干+尾程'),
 ('BB-01', 'Phase B', '标签与合规本地化（挪威语/芬兰语）', 28000, ''),
 ('BB-02', 'Phase B', '渠道入驻与保证金', 40000, ''),
 ('BB-03', 'Phase B', '首批备货', 92000, ''),
 ('BB-04', 'Phase B', '上市营销（KOL+站内广告90天）', 68000, ''),
 ('BB-05', 'Phase B', '挪威清关接入与关税筹划（非欧盟关税区DDP+VOEC）', 25000, '挪威专属增量项'),
]
PHASE_A_SUM = sum(b[3] for b in BUDGET if b[1] == 'Phase A')
PHASE_B_SUM = sum(b[3] for b in BUDGET if b[1] == 'Phase B')
TOTAL_INVEST = PHASE_A_SUM + PHASE_B_SUM
assert PHASE_A_SUM == 309000 and PHASE_B_SUM == 253000 and TOTAL_INVEST == 562000
HEADROOM = BUDGET_CAP - TOTAL_INVEST
assert HEADROOM == 38000

GMV = OrderedDict([('SE', 560000), ('DK', 360000), ('NO', 240000), ('FI', 220000)])
GMV_TOTAL = sum(GMV.values()); assert GMV_TOTAL == 1380000
MARGIN_RATE = 0.28
CONTRIB = GMV_TOTAL * 28 // 100; assert CONTRIB == 386400
PAYBACK = TOTAL_INVEST / (CONTRIB / 12)   # ≈17.45个月
assert 17.0 < PAYBACK < 18.0, PAYBACK
assert GMV_TOTAL >= GMV_FLOOR and PAYBACK <= PAYBACK_MAX and TOTAL_INVEST <= BUDGET_CAP

# ============ 附件05 风险登记与渠道排期 ============
# (编号, 风险, 概率P, 影响I, 缓释措施, 责任人)
RISKS = [
 ('R-01', '挪威非欧盟关税区清关延误', 3, 3, 'DDP模式+挪威本地清关行预签约+首批提前21天发运', '供应链负责人'),
 ('R-02', '北欧本地品牌（Libero/Bambo Nature）价格竞争', 3, 4, '差异化SKU组合+首年价保+会员复购券包', '国际市场负责人'),
 ('R-03', '冬季尾程时效波动（极夜/冰雪）', 3, 3, '荷兰仓安全库存上浮15%+多承运商冗余', '物流负责人'),
 ('R-04', '四国VAT/挪威VOEC注册延迟', 2, 4, '税务代理提前60天启动+IOSS过渡方案', '财务负责人'),
 ('R-05', '标签翻译错误致合规瑕疵', 2, 3, '母语审校双签+EU通报文本模板复用', '合规负责人'),
 ('R-06', '丹麦/瑞典退换货法规差异', 1, 3, '沿用EU 14天无理由退货政策+本地条款备案', '法务'),
]
RISK_SCORES = OrderedDict((r[0], r[2]*r[3]) for r in RISKS)
def rband(s):
    return '红' if s >= 15 else ('黄' if s >= 8 else '绿')
RISK_BANDS = OrderedDict((k, rband(v)) for k, v in RISK_SCORES.items())
assert RISK_SCORES == {'R-01': 9, 'R-02': 12, 'R-03': 9, 'R-04': 8, 'R-05': 6, 'R-06': 3}
assert list(RISK_BANDS.values()).count('黄') == 4 and list(RISK_BANDS.values()).count('绿') == 2
assert '红' not in RISK_BANDS.values()

SCHEDULE = [
 ('Phase A筹备', '瑞典/丹麦', '2026-02-01~2026-04-30', 'VAT注册/标签本地化/渠道入驻/首批备货入荷兰仓'),
 ('Phase A上市', '瑞典/丹麦', PHASE_A_DATE, 'Amazon欧洲站延伸+CDON+自营商城北欧版'),
 ('Phase A门径评估', '瑞典/丹麦', '2026-07-30', f'上线满{GATE_DAYS}天KPI：{KPI_GMV}/{KPI_RET}/{KPI_SCORE}'),
 ('Phase B上市', '挪威/芬兰', PHASE_B_DATE, '门径达标触发；挪威DDP清关通道同步启用'),
 ('冰岛复评', '冰岛', '2027-04-01', '暂缓12个月后按NE-02重新评分'),
]

MKT = {m[0]: m for m in MKTS}
print('总分', SCORES)
print('分批: Phase A', PHASE_A, 'Phase B', PHASE_B, '暂缓', DEFER)
print(f'预算: A={PHASE_A_SUM} B={PHASE_B_SUM} 合计={TOTAL_INVEST} 余量={HEADROOM}')
print(f'GMV={GMV_TOTAL} 贡献={CONTRIB} 回收期={PAYBACK:.2f}月')
print('风险', RISK_SCORES, RISK_BANDS)

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '五国市场评估底表'
write_title(ws, f'{BRAND} · 附件01 北欧五国市场评估底表（NE-02四维评分，增量审批基准）', 11)
ws.append([])
hdr = ['市场代码', '市场', '欧盟属性', '市场规模(30%)', '渠道可达性(25%)', '合规复用度(25%)', '物流时效(20%)',
       '加权总分', '母婴电商规模(€M)', '0-4岁人口(万)', '尾程时效(天)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m in MKTS:
    ws.append([m[0], m[1], m[2], m[3], m[4], m[5], m[6], SCORES[m[0]], m[7], m[8], m[10]])
autowidth(ws, [9, 8, 20, 13, 14, 14, 13, 10, 15, 13, 11]); wrap_all(ws, ws.max_row - len(MKTS) + 1)
ws2 = wb.create_sheet('评分子分依据')
ws2.append(['市场', '维度', '子分依据']); style_header(ws2, 1, 3)
for m in MKTS:
    for dim, s, note in [
        ('市场规模', m[3], f'母婴电商规模€{m[7]}M、0-4岁人口{m[8]}万、人均消费力'),
        ('渠道可达性', m[4], f'主要渠道={m[9]}'),
        ('合规复用度', m[5], f'{m[2]}：' + ('CE/EN71/CPNP/GPSR全量复用' if m[2] == '欧盟成员' else 'EEA适用CE但非欧盟关税区需清关接入')),
        ('物流时效', m[6], f'荷兰仓尾程{m[10]}天'),
    ]:
        ws2.append([m[1], dim, f'{s}分——{note}'])
autowidth(ws2, [8, 12, 90]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('评分口径', '加权总分=市场规模×30%+渠道可达性×25%+合规复用度×25%+物流时效×20%（NE-02），四维子分均为0-100专家评分，底表留存评分依据'),
 ('分批门槛', '总分≥70→进入；55-69→观察；<55→暂缓12个月复评（NE-03）'),
 ('评估基准', '存量EU运营延伸视角：渠道/合规/物流子分以现有EU资产可直接复用程度为锚，非从零进入市场评估'),
 ('本期结论', f'进入4国（SE{SCORES["SE"]}/DK{SCORES["DK"]}/NO{SCORES["NO"]}/FI{SCORES["FI"]}），观察档为空，暂缓1国（IS{SCORES["IS"]}）'),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_北欧五国市场评估底表.xlsx')); print('att01 done')

# ============ 附件02 ============
RULES = [
 ('NE-01', '审批类型与全集', '本申请为存量EU运营向北欧延伸的增量审批（非新市场立项）；全集=附件01北欧五国；以复用存量EU资产为测算锚', '与新市场立项（董事会级、全量投入）分属不同审批口径'),
 ('NE-02', '市场评分', '加权总分=市场规模×30%+渠道可达性×25%+合规复用度×25%+物流时效×20%；四维子分0-100，以附件01底表为准', '权重固定，子分须附评分依据'),
 ('NE-03', '分批门槛', '总分≥70→进入名单；55-69→观察（本期资源不投放）；<55→暂缓12个月后按NE-02复评', '档位边界含本数'),
 ('NE-04', '分批排期与门径', f'Phase A=评分前二，上市{PHASE_A_DATE}；Phase B=其余进入市场，门径=Phase A上线满{GATE_DAYS}天且{KPI_GMV}、{KPI_RET}、{KPI_SCORE}，上市{PHASE_B_DATE}；门径未达标则Phase B顺延复评', '门径把Phase B投入与Phase A实证绑定'),
 ('NE-05', '审批层级与预算上限', f'增量预算<€{VP_CAP:,}→跨境电商事业部VP级绿色通道终审，无需董事会；本次申请总额≤€{BUDGET_CAP:,}；存量EU资产投入不计入增量预算', '超€1,000k自动升级董事会立项口径'),
 ('NE-06', 'ROI门槛', f'首年增量GMV≥€{GMV_FLOOR:,}；投资回收期≤{PAYBACK_MAX}个月；边际贡献率按增量口径（复用EU仓/客服/合规，不计存量分摊固定成本）', '三项门槛须同时达标方可建议批准'),
 ('NE-07', '风险登记', '风险评分=概率P(1-5)×影响I(1-5)；≥15红（须降级后方可上会）/8-14黄/<8绿；全部风险须有缓释措施与责任人', '存在未降级红色风险不得提交'),
 ('NE-08', '审批链与字段', '审批链=国际市场负责人初审→财务复核→跨境电商VP终审；申请必含字段=申请类型/市场评分/分批归属/增量预算/ROI回收期/风险等级/渠道排期', '字段缺一退件'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批规则'
write_title(ws, f'{BRAND} · 附件02 市场扩展审批规则（NE-01~08，存量EU延伸增量审批）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 18, 100, 36]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('审批链与字段规范')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('审批层级', f'增量预算<€{VP_CAP:,}走VP级绿色通道：国际市场负责人初审→财务复核→跨境电商VP终审；≥€1,000k升级董事会立项（本申请€{TOTAL_INVEST:,}，VP级适用）'),
 ('必含字段', '申请类型/市场评分/分批归属/增量预算/ROI回收期/风险等级/渠道排期（NE-08）'),
 ('门槛汇总', f'NE-05预算≤€{BUDGET_CAP:,}；NE-06 GMV≥€{GMV_FLOOR:,}且回收期≤{PAYBACK_MAX}月；NE-07无未降级红色风险'),
 ('口径区分', '增量审批≠新市场立项：合规/仓配/账户全量复用存量EU资产，预算仅计增量项；新市场立项另走董事会级全量预算与模式对比议程'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_市场扩展审批规则NE.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '存量EU运营基线'
write_title(ws, f'{BRAND} · 附件03 存量EU运营基线与北欧复用映射（增量审批测算锚）', 3)
ws.append([])
hdr = ['资产域', '存量基线', '北欧复用方式']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for a in EU_ASSETS: ws.append(list(a))
autowidth(ws, [14, 52, 52]); wrap_all(ws, ws.max_row - len(EU_ASSETS) + 1)
ws = wb.create_sheet('逐市场复用判定')
write_title(ws, '合规复用度判定（欧盟成员全量复用=92；EEA非欧盟关税区=82，清关接入为增量项）', 5)
ws.append([])
hdr = ['市场', '欧盟属性', 'CE/EN71复用', 'CPNP/化妆品复用', '关税区属性', '合规复用度子分', '增量合规项']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m in MKTS:
    eu = m[2] == '欧盟成员'
    ws.append([m[1], m[2], '全量复用' if eu else 'EEA互认适用', '全量复用' if eu else 'EEA互认适用',
               '欧盟关税区' if eu else '非欧盟关税区（需清关接入）', m[5],
               '标签本地化+VAT注册' if eu else '标签本地化+清关/VOEC安排+VAT注册'])
autowidth(ws, [8, 20, 14, 16, 26, 14, 36]); wrap_all(ws, ws.max_row - len(MKTS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('复用≠零投入', '存量资产复用免除新市场立项的全量投入（建仓/新主体/全类目认证），但标签本地化、尾程接入、挪威清关、VAT注册仍为增量项，已列入附件04预算'),
 ('挪威差异', '挪威为EEA非欧盟关税区：CE/EN71互认适用，但进口须清关并适用VOEC增值税安排——BB-05预算€25k专属覆盖'),
 ('基线业绩锚', '2025年EU区GMV €8.6M/复购率31%/客单价€42，为北欧GMV外推与边际贡献率28%测算的锚'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_存量EU运营基线与复用映射.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '增量预算底账'
write_title(ws, f'{BRAND} · 附件04 增量投入与ROI测算底账（NE-05上限€600,000 · NE-06 GMV≥€1,200,000且回收期≤18月）', 5)
ws.append([])
hdr = ['行号', '阶段', '预算项', '金额(€)', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for b in BUDGET: ws.append(list(b))
ws.append(['小计', 'Phase A', '', PHASE_A_SUM, ''])
ws.append(['小计', 'Phase B', '', PHASE_B_SUM, ''])
ws.append(['合计', '两阶段', f'≤上限€{BUDGET_CAP:,}，余量€{HEADROOM:,}机动金', TOTAL_INVEST, ''])
autowidth(ws, [8, 10, 52, 11, 40]); wrap_all(ws, ws.max_row - len(BUDGET) - 2)
ws = wb.create_sheet('GMV与回收期测算')
write_title(ws, '首年增量GMV与投资回收期（增量口径：复用EU仓/客服/合规，不计存量分摊固定成本）', 4)
ws.append([])
hdr = ['市场', '首年GMV预测(€)', '测算依据', '边际贡献率', '边际贡献(€)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
BASIS = {'SE': '0-4岁人口52.1万×EU客单价€42×渗透率外推', 'DK': '0-4岁人口30.9万×EU客单价外推',
         'NO': '0-4岁人口28.6万×EEA客单价外推（含DDP溢价）', 'FI': '0-4岁人口26.4万×EU客单价外推'}
for c, g in GMV.items():
    ws.append([MKT[c][1], g, BASIS[c], MARGIN_RATE, round(g*MARGIN_RATE)])
ws.append(['合计', GMV_TOTAL, f'≥NE-06门槛€{GMV_FLOOR:,}', '', round(CONTRIB)])
autowidth(ws, [8, 15, 52, 12, 13]); wrap_all(ws, ws.max_row - len(GMV))
ws2 = wb.create_sheet('门槛核对')
ws2.append(['门槛项', 'NE规则', '门槛值', '测算值', '结论']); style_header(ws2, 1, 5)
for row in [
 ('增量预算', 'NE-05', f'≤€{BUDGET_CAP:,}', f'€{TOTAL_INVEST:,}（余量€{HEADROOM:,}）', '达标'),
 ('首年GMV', 'NE-06', f'≥€{GMV_FLOOR:,}', f'€{GMV_TOTAL:,}', '达标'),
 ('投资回收期', 'NE-06', f'≤{PAYBACK_MAX}个月', f'{PAYBACK:.1f}个月', '达标'),
 ('审批层级', 'NE-05', f'<€{VP_CAP:,}→VP级', f'€{TOTAL_INVEST:,}', 'VP级绿色通道适用'),
]: ws2.append(list(row))
autowidth(ws2, [14, 9, 22, 26, 20]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_增量投入与ROI测算底账.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险登记'
write_title(ws, f'{BRAND} · 附件05 风险登记与渠道排期（NE-07分级：≥15红/8-14黄/<8绿）', 7)
ws.append([])
hdr = ['风险编号', '风险描述', '概率P', '影响I', '评分', '等级', '缓释措施', '责任人']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RISKS:
    s = RISK_SCORES[r[0]]
    ws.append([r[0], r[1], r[2], r[3], s, RISK_BANDS[r[0]], r[4], r[5]])
autowidth(ws, [9, 40, 7, 7, 7, 7, 52, 14]); wrap_all(ws, ws.max_row - len(RISKS) + 1)
ws = wb.create_sheet('渠道排期')
write_title(ws, f'分批排期：Phase A {PHASE_A_DATE}上市 → 满{GATE_DAYS}天门径评估 → Phase B {PHASE_B_DATE}上市', 4)
ws.append([])
hdr = ['节点', '覆盖市场', '时间', '内容/门径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SCHEDULE: ws.append(list(s))
autowidth(ws, [16, 14, 24, 70]); wrap_all(ws, ws.max_row - len(SCHEDULE) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('分级口径', '评分=P(1-5)×I(1-5)：≥15红（须降级后方可上会）、8-14黄、<8绿；本期黄4项/绿2项/无红色'),
 ('渠道口径', '渠道=Amazon欧洲统一账户延伸至se/dk/no/fi站点+本地平台入驻+自营商城北欧版；不新建独立主体与账户体系（存量延伸特征）'),
 ('门径口径', f'Phase B放行条件=Phase A上线满{GATE_DAYS}天且三项KPI同时达标（{KPI_GMV}/{KPI_RET}/{KPI_SCORE}），未达标顺延复评'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_风险登记与渠道排期.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批申请概况'
write_title(ws, f'{BRAND} · 北欧市场扩展审批申请（存量EU运营延伸 · 依据附件02 NE-01~08）', 2)
ws.append([])
for a, b in [
 ('申请类型', '存量EU运营向北欧五国延伸的低风险增量审批（非新市场立项）：合规/仓配/账户全量复用EU存量资产，仅计增量投入'),
 ('审批层级', f'跨境电商事业部VP级绿色通道（增量预算€{TOTAL_INVEST:,}<€{VP_CAP:,}，无需董事会；NE-05）'),
 ('预算合规', f'申请总额€{TOTAL_INVEST:,}≤上限€{BUDGET_CAP:,}，余量€{HEADROOM:,}机动金'),
 ('市场结论', f'五国评分SE{SCORES["SE"]}/DK{SCORES["DK"]}/NO{SCORES["NO"]}/FI{SCORES["FI"]}/IS{SCORES["IS"]}：进入4国、冰岛暂缓12个月复评'),
 ('ROI结论', f'首年增量GMV €{GMV_TOTAL:,}≥€{GMV_FLOOR:,}；边际贡献€{int(CONTRIB):,}/年（28%）；回收期≈{PAYBACK:.1f}个月≤{PAYBACK_MAX}'),
 ('风险结论', '六项风险黄4/绿2/无红色，全部有缓释与责任人（NE-07）'),
 ('决议建议', f'批准Phase A（瑞典/丹麦）{PHASE_A_DATE}上市；Phase B（挪威/芬兰）门径达标后{PHASE_B_DATE}上市；冰岛暂缓'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [16, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('市场评分与分批')
hdr = ['市场', '欧盟属性', '市场规模(30%)', '渠道可达性(25%)', '合规复用度(25%)', '物流时效(20%)', '加权总分', '分批归属', '排期/门径']
ws.append(hdr); style_header(ws, 1, len(hdr))
for m in MKTS:
    c = m[0]
    if c in PHASE_A:
        ph, sch = f'Phase A', f'{PHASE_A_DATE}上市'
    elif c in PHASE_B:
        ph, sch = f'Phase B', f'{PHASE_B_DATE}上市（门径：{KPI_GMV}/{KPI_RET}/{KPI_SCORE}）'
    else:
        ph, sch = '暂缓', '12个月后按NE-02复评'
    ws.append([m[1], m[2], m[3], m[4], m[5], m[6], SCORES[c], ph, sch])
ws.append(['门槛', '', '', '', '', '', '', '≥70进入/55-69观察/<55暂缓', ''])
autowidth(ws, [8, 20, 13, 14, 14, 13, 10, 20, 56]); wrap_all(ws, 2)

ws = wb.create_sheet('增量投入与ROI测算')
hdr = ['行号', '阶段', '预算项', '金额(€)', '说明']
ws.append(hdr); style_header(ws, 1, len(hdr))
for b in BUDGET: ws.append(list(b))
ws.append(['合计', 'Phase A €%s + Phase B €%s' % (f'{PHASE_A_SUM:,}', f'{PHASE_B_SUM:,}'),
           f'≤上限€{BUDGET_CAP:,}（余量€{HEADROOM:,}）', TOTAL_INVEST, ''])
for c, g in GMV.items():
    ws.append(['GMV', f'首年增量GMV—{MKT[c][1]}', BASIS[c], g, f'边际贡献€{int(round(g*MARGIN_RATE)):,}'])
ws.append(['ROI', 'NE-06核对', f'GMV €{GMV_TOTAL:,}≥€{GMV_FLOOR:,}；贡献率28%→€{int(CONTRIB):,}/年；回收期≈{PAYBACK:.1f}月≤{PAYBACK_MAX}月', '', '三项门槛全部达标'])
autowidth(ws, [8, 24, 60, 11, 40]); wrap_all(ws, 2)

ws = wb.create_sheet('风险登记与缓释')
hdr = ['风险编号', '风险描述', 'P', 'I', '评分', '等级', '缓释措施', '责任人']
ws.append(hdr); style_header(ws, 1, len(hdr))
for r in RISKS:
    ws.append([r[0], r[1], r[2], r[3], RISK_SCORES[r[0]], RISK_BANDS[r[0]], r[4], r[5]])
ws.append(['分级', '≥15红/8-14黄/<8绿', '', '', '', '黄4/绿2/红0', '无未降级红色风险，可上会（NE-07）', ''])
autowidth(ws, [9, 40, 5, 5, 7, 12, 52, 14]); wrap_all(ws, 2)

ws = wb.create_sheet('审批链与决议口径')
hdr = ['说明项', '内容']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('审批链', '国际市场负责人初审→财务复核→跨境电商VP终审（NE-08；增量<€1,000k不适用董事会立项）'),
 ('必含字段核对', '申请类型✓/市场评分✓/分批归属✓/增量预算✓/ROI回收期✓/风险等级✓/渠道排期✓——NE-08七项齐全'),
 ('决议口径', f'批准：Phase A瑞典/丹麦{PHASE_A_DATE}上市，预算€{PHASE_A_SUM:,}；附条件批准：Phase B挪威/芬兰，门径=Phase A满{GATE_DAYS}天+{KPI_GMV}+{KPI_RET}+{KPI_SCORE}，达标后{PHASE_B_DATE}上市，预算€{PHASE_B_SUM:,}；冰岛暂缓12个月复评'),
 ('口径区分', '本申请=存量EU延伸增量审批（复用合规/仓配/账户，VP级，上限€600k）；区别于新市场立项（董事会级、全量合规与渠道投入、模式对比议程）与渠道模式对比上会（联营vs直营）'),
 ('数字复算', f'全部数字可由附件01~05按NE-01~08复算：总分{"/".join(str(v) for v in SCORES.values())}、预算€{TOTAL_INVEST:,}、GMV €{GMV_TOTAL:,}、回收期≈{PAYBACK:.1f}月、风险黄4绿2'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '北欧市场扩展审批申请.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('approval_type', '存量EU运营延伸·低风险增量审批'),
 ('approval_level', 'VP级绿色通道'), ('vp_cap', VP_CAP), ('budget_cap', BUDGET_CAP),
 ('weights', WEIGHTS),
 ('scores', SCORES),
 ('bands', BANDS),
 ('phase_a', OrderedDict([('markets', PHASE_A), ('launch', PHASE_A_DATE), ('budget', PHASE_A_SUM)])),
 ('phase_b', OrderedDict([('markets', PHASE_B), ('launch', PHASE_B_DATE), ('budget', PHASE_B_SUM),
                          ('gate', f'{GATE_DAYS}天+{KPI_GMV}+{KPI_RET}+{KPI_SCORE}')])),
 ('deferred', OrderedDict([('markets', DEFER), ('reason', '总分<55'), ('review', '2027-04-01')])),
 ('budget', OrderedDict([('phase_a', PHASE_A_SUM), ('phase_b', PHASE_B_SUM),
                         ('total', TOTAL_INVEST), ('headroom', HEADROOM), ('within_cap', True)])),
 ('roi', OrderedDict([('gmv_by_market', GMV), ('gmv_total', GMV_TOTAL), ('gmv_floor', GMV_FLOOR),
                      ('margin_rate', MARGIN_RATE), ('contrib', int(CONTRIB)),
                      ('payback_months', round(PAYBACK, 1)), ('payback_max', PAYBACK_MAX)])),
 ('risks', OrderedDict([('scores', RISK_SCORES), ('bands', RISK_BANDS),
                        ('yellow', 4), ('green', 2), ('red', 0)])),
 ('reuse_scores', REUSE),
 ('closure', '五国=进入4(SE/DK/NO/FI)+暂缓1(IS)；预算562k≤600k；GMV1380k≥1200k；回收期17.5月≤18；无红色风险'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
