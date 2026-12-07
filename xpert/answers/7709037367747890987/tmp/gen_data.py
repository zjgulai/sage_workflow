#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037367747890987 提交市场进入审批（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，国际市场拓展团队中东GCC市场进入立项审批上会
# （申请编号AP-2026-001，上会日2026-02-12，首年口径=启动后四个季度Q1~Q4）。
# 审批三件套：①合规预算（一次性+年付归集）②渠道保证金（可退占用vs不可退费用）
# ③首年ROI测算（毛利-费用→净收益/总投入，含悲观情形敏感性）。
# 规则体系AR-01~08：口径圈定→合规归集→保证金红线→毛利测算→期间费用→ROI与决策矩阵→回收期→上会材料。
# 与同s3姊妹题差异化：T5=墨西哥渠道模式对比上会；T8=北欧存量延伸低风险审批；
# 本题=GCC新市场立项（3国×3类目准入矩阵+分销/直营混合渠道+悲观情形闸门），决策=附条件通过。
# 自包含：规则/合规明细/渠道方案/预测参数/上会台账全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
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
APPLY_NO = 'AP-2026-001'
MEET_DATE = '2026-02-12'        # 投委会上会日
CURRENCY = '万元人民币'
DEPOSIT_CAP = 0.40              # 单一渠道保证金占保证金总额上限（AR-06）
ROI_PASS = 0.15                 # 基准/悲观ROI批准线（AR-05）
ROI_FLOOR = 0.10                # 悲观ROI否决线
INVEST_CAP = 600.0              # 董事会授权新兴市场单笔进入投入上限（万元，AR-06）
CAP_RATE = 0.05                 # 资金占用成本年化率
MKT_RATE = 0.12                 # 首年营销费率（GMV×12%）
PESS_GMV = 0.70                 # 悲观情形GMV系数（-30%）

def R1(x):
    return round(x + 1e-9, 1)

# ============ 附件02 GCC合规预算明细（CM-01~CM-13） ============
# (编号, 合规事项, 国别, 适用类目, 监管依据, 费用万元, 费用性质, 办理周期)
CMS = [
 ('CM-01', 'SASO SABER产品符合性证书（PCoC）', '沙特', '婴儿纸尿裤', '沙特SASO技术法规·SABER平台', 8.5, '一次性', '6周'),
 ('CM-02', 'SABER批次符合性证书（SCoC）年费', '沙特', '婴儿纸尿裤', '按批次/年度核发', 3.2, '年付', '随批次'),
 ('CM-03', 'SFDA eCosma化妆品注册（8个SKU）', '沙特', '婴童洗护', '沙特SFDA化妆品注册路径', 7.6, '一次性', '10周'),
 ('CM-04', 'SFDA食品接触材料及喂养用品许可', '沙特', '喂养用品', '沙特SFDA食品接触路径', 6.8, '一次性', '8周'),
 ('CM-05', '阿联酋ECAS符合性认证', '阿联酋', '婴儿纸尿裤', '阿联酋MOIAT·ECAS计划', 5.4, '一次性', '5周'),
 ('CM-06', '阿联酋Montaji化妆品注册', '阿联酋', '婴童洗护', '阿联酋Montaji注册路径', 4.9, '一次性', '8周'),
 ('CM-07', '阿联酋食品接触产品注册', '阿联酋', '喂养用品', '阿联酋食品接触注册', 3.8, '一次性', '6周'),
 ('CM-08', '科威特KUCAS PAI认证', '科威特', '婴儿纸尿裤', '科威特PAI·KUCAS计划', 3.6, '一次性', '6周'),
 ('CM-09', '科威特KUCAS TIR洗护注册', '科威特', '婴童洗护', '科威特TIR注册路径', 3.2, '一次性', '6周'),
 ('CM-10', 'GSO清真认证（洗护+喂养共用，3年期）', 'GCC共用', '婴童洗护/喂养用品', 'GSO认可清真认证机构', 4.5, '一次性', '12周'),
 ('CM-11', '阿拉伯语标签与包装合规改造（3类目SKU）', 'GCC共用', '全部3类目', 'GCC标签法规·阿语强制项', 9.6, '一次性', '4周'),
 ('CM-12', 'GCC本地代理与注册持有人年服务费（3国）', 'GCC共用', '全部3类目', '当地代理服务合同', 12.0, '年付', '年度'),
 ('CM-13', '年度监督抽检与证书维护费', 'GCC共用', '全部3类目', '持证后年度监督', 6.0, '年付', '年度'),
]
assert len(CMS) == 13
ONE_OFF = R1(sum(c[5] for c in CMS if c[6] == '一次性'))
ANNUAL = R1(sum(c[5] for c in CMS if c[6] == '年付'))
COMP_TOTAL = R1(ONE_OFF + ANNUAL)
assert abs(ONE_OFF - 57.9) < 0.05 and abs(ANNUAL - 21.2) < 0.05 and abs(COMP_TOTAL - 79.1) < 0.05, (ONE_OFF, ANNUAL, COMP_TOTAL)
# 国别×类目准入覆盖矩阵（3国×3类目=9格，喂养科威特=阿联酋注册+转口口径）
COVER = [
 ('沙特', '婴儿纸尿裤', 'SABER PCoC+SCoC（CM-01/02）'),
 ('沙特', '婴童洗护', 'SFDA eCosma+清真（CM-03/10）'),
 ('沙特', '喂养用品', 'SFDA食品接触+清真（CM-04/10）'),
 ('阿联酋', '婴儿纸尿裤', 'ECAS（CM-05）'),
 ('阿联酋', '婴童洗护', 'Montaji+清真（CM-06/10）'),
 ('阿联酋', '喂养用品', '阿联酋食品接触注册+清真（CM-07/10）'),
 ('科威特', '婴儿纸尿裤', 'KUCAS PAI（CM-08）'),
 ('科威特', '婴童洗护', 'KUCAS TIR+清真（CM-09/10）'),
 ('科威特', '喂养用品', '阿联酋注册证书+转口贸易进入（不独立注册，首批出货前完成合规确认）'),
]
assert len(COVER) == 9

# ============ 附件03 渠道方案与保证金明细（CH-01~CH-05） ============
# (编号, 渠道, 覆盖市场, 模式, 可退保证金万元, 不可退费用万元, 佣金率/供货折让, 账期)
CHS = [
 ('CH-01', 'Amazon中东站（阿联酋+沙特）', '阿联酋/沙特', '平台直营', 1.4, 4.2, '佣金率13%', '—'),
 ('CH-02', 'Noon（沙特站）', '沙特', '平台直营', 3.5, 1.0, '佣金率15%', '—'),
 ('CH-03', 'Mumzworld母婴平台分销', '阿联酋/沙特', '分销供货', 8.0, 0.0, '供货折让32%', '60天'),
 ('CH-04', 'KA母婴连锁分销（Babyshop等）', '沙特', '分销供货', 10.0, 4.0, '供货折让35%', '75天'),
 ('CH-05', 'GCC清关履约服务商（3PL）', 'GCC共用', '履约服务', 6.0, 0.0, '履约费用计入物流率', '—'),
]
DEPOSIT = R1(sum(c[4] for c in CHS))
CH_FEE = R1(sum(c[5] for c in CHS))
assert abs(DEPOSIT - 28.9) < 0.05 and abs(CH_FEE - 9.2) < 0.05, (DEPOSIT, CH_FEE)
DEP_MAX = max(c[4] for c in CHS)
DEP_MAX_CH = [c[1] for c in CHS if c[4] == DEP_MAX][0]
DEP_MAX_PCT = DEP_MAX / DEPOSIT
assert abs(DEP_MAX_PCT - 10.0 / 28.9) < 1e-9 and DEP_MAX_PCT <= DEPOSIT_CAP

# ============ 附件04 首年经营预测与成本结构 ============
# (渠道, 毛利结构说明, 毛利率, [Q1,Q2,Q3,Q4 GMV万元])
GMV = OrderedDict([
 ('Amazon中东站', ('GMV×(1-佣金13%-物流12%-COGS38%)', 0.37, [80, 140, 220, 300])),
 ('Noon沙特', ('GMV×(1-佣金15%-物流14%-COGS40%)', 0.31, [40, 90, 160, 240])),
 ('Mumzworld分销', ('GMV×(1-折让32%-物流5%-COGS37%)', 0.26, [0, 60, 100, 140])),
 ('KA连锁分销', ('GMV×(1-折让35%-物流4%-COGS37%)', 0.24, [0, 0, 80, 120])),
])
GMV_Q = [R1(sum(v[2][q] for v in GMV.values())) for q in range(4)]
GMV_T = R1(sum(GMV_Q))
assert GMV_Q == [120.0, 290.0, 560.0, 800.0] and abs(GMV_T - 1770.0) < 0.05, (GMV_Q, GMV_T)
PROFIT_CH = OrderedDict((k, R1(sum(v[2]) * v[1])) for k, v in GMV.items())
PROFIT_Q = [R1(sum(v[2][q] * v[1] for v in GMV.values())) for q in range(4)]
PROFIT_T = R1(sum(PROFIT_Q))
assert abs(PROFIT_CH['Amazon中东站'] - 273.8) < 0.05 and abs(PROFIT_CH['Noon沙特'] - 164.3) < 0.05
assert abs(PROFIT_CH['Mumzworld分销'] - 78.0) < 0.05 and abs(PROFIT_CH['KA连锁分销'] - 48.0) < 0.05
assert PROFIT_Q == [42.0, 95.3, 176.2, 250.6] and abs(PROFIT_T - 564.1) < 0.05, (PROFIT_Q, PROFIT_T)
# 期间费用
MKT_T = R1(GMV_T * MKT_RATE)                      # 营销投放 212.4
MKT_Q = [R1(g * MKT_RATE) for g in GMV_Q]         # 14.4/34.8/67.2/96.0
HR_T = 86.4                                       # 人力摊销4人×1.8万×12月
HR_Q = 21.6
STOCK = 95.0                                      # 首批铺货库存成本（进入总投入占用）
CAP_COST = round((DEPOSIT + STOCK) * CAP_RATE, 3) # 资金占用成本 (28.9+95)*5%=6.195
assert abs(MKT_T - 212.4) < 0.05 and abs(CAP_COST - 6.195) < 0.005
# 总投入与净收益（AR-04口径）
INVEST_T = R1(COMP_TOTAL + CH_FEE + MKT_T + HR_T + DEPOSIT + STOCK)
assert abs(INVEST_T - 511.0) < 0.05, INVEST_T     # 79.1+9.2+212.4+86.4+28.9+95
EXP_T = R1(COMP_TOTAL + CH_FEE + MKT_T + HR_T + CAP_COST)
NET_T = R1(PROFIT_T - EXP_T)                      # 564.1-393.3=170.8
assert abs(EXP_T - 393.3) < 0.05 and abs(NET_T - 170.8) < 0.05, (EXP_T, NET_T)
ROI_BASE = NET_T / INVEST_T
assert abs(ROI_BASE - 170.8 / 511.0) < 1e-9
ROI_BASE_PCT = R1(ROI_BASE * 100)
assert abs(ROI_BASE_PCT - 33.4) < 0.05, ROI_BASE_PCT
# 悲观情形：GMV×0.7，营销费同步缩（费率不变），其余费用与占用不变
PROFIT_P = R1(PROFIT_T * PESS_GMV)
MKT_P = R1(MKT_T * PESS_GMV)
EXP_P = R1(COMP_TOTAL + CH_FEE + MKT_P + HR_T + CAP_COST)
NET_P = R1(PROFIT_P - EXP_P)
ROI_P = NET_P / INVEST_T
ROI_P_PCT = R1(ROI_P * 100)
assert abs(PROFIT_P - 394.9) < 0.05 and abs(NET_P - 65.3) < 0.05 and abs(ROI_P_PCT - 12.8) < 0.05, (PROFIT_P, NET_P, ROI_P_PCT)
# 决策矩阵（AR-05）：基准≥15%且10%≤悲观<15%→附条件通过
assert ROI_BASE >= ROI_PASS and ROI_FLOOR <= ROI_P < ROI_PASS
DECISION = '附条件通过'
# 回收期（AR-07）：期初占用=一次性合规57.9+年付合规21.2+渠道费9.2+保证金28.9+铺货95=212.2
UPFRONT = R1(ONE_OFF + ANNUAL + CH_FEE + DEPOSIT + STOCK)
assert abs(UPFRONT - 212.2) < 0.05, UPFRONT
NET_Q = [R1(PROFIT_Q[i] - MKT_Q[i] - HR_Q) for i in range(4)]
assert NET_Q == [6.0, 38.9, 87.4, 133.0], NET_Q
cum, payback = 0.0, None
for i, n in enumerate(NET_Q):
    if cum + n >= UPFRONT:
        payback = i * 3 + R1((UPFRONT - cum) / n * 3)
        break
    cum += n
assert payback is not None and abs(payback - 10.8) < 0.05, payback

print('合规预算 一次性', ONE_OFF, '+年付', ANNUAL, '=', COMP_TOTAL)
print('保证金', DEPOSIT, '渠道费', CH_FEE, '单一最大', DEP_MAX, DEP_MAX_CH, f'{DEP_MAX_PCT*100:.1f}%')
print('GMV', GMV_Q, GMV_T, '毛利', PROFIT_Q, PROFIT_T)
print('营销', MKT_T, '人力', HR_T, '资金成本', CAP_COST, '铺货', STOCK)
print('总投入', INVEST_T, '费用', EXP_T, '净收益', NET_T, f'ROI基准{ROI_BASE_PCT}% 悲观{ROI_P_PCT}%')
print('期初占用', UPFRONT, '季度净贡献', NET_Q, '回收期', payback, '月', '决策', DECISION)

# ============ 附件01 立项审批规则 ============
RULES = [
 ('AR-01', '审批口径', f'立项审批三件套=合规预算+渠道保证金+首年ROI测算，合并上会（投委会{MEET_DATE}）；申请编号{APPLY_NO}；市场范围=GCC首阶段3国（沙特/阿联酋/科威特）、首营3类目（婴儿纸尿裤/婴童洗护/喂养用品）；金额单位一律{CURRENCY}', '本次为新市场立项审批，存量市场延伸审批另走简化流程'),
 ('AR-02', '合规预算归集', f'合规预算=一次性投入{ONE_OFF}万（10项认证/注册/改造）+首年年付{ANNUAL}万（3项年费/服务费），首年口径合计{COMP_TOTAL}万；只计GCC新增市场口径，不得混入存量市场年审费用', '一次性与年付分列，年付仅计首年12个月'),
 ('AR-03', '渠道保证金口径', f'保证金台账区分可退保证金（计资金占用，不入费用）与不可退渠道费用（计入首年费用）；可退保证金合计{DEPOSIT}万、不可退渠道费用{CH_FEE}万', '保证金性质误归集会同时扭曲ROI分子与分母'),
 ('AR-04', '首年ROI公式', '首年净收益=毛利合计-首年费用合计（合规+渠道费+营销+人力+资金占用成本）；ROI=首年净收益/首年总投入；首年总投入=合规+渠道费+营销+人力+可退保证金+首批铺货（资金占用成本不入分母）', '分母含占用资金口径，须与附件05授权额度核验'),
 ('AR-05', '决策矩阵', f'基准ROI≥{ROI_PASS*100:.0f}%且悲观ROI≥{ROI_PASS*100:.0f}%→批准；基准≥{ROI_PASS*100:.0f}%且{ROI_FLOOR*100:.0f}%≤悲观<{ROI_PASS*100:.0f}%→附条件通过（设Q2末ROI闸门复核）；基准{ROI_FLOOR*100:.0f}%~{ROI_PASS*100:.0f}%或悲观<{ROI_FLOOR*100:.0f}%→退回补充论证；基准<{ROI_FLOOR*100:.0f}%→否决', '悲观情形=GMV×0.7且营销费率不变'),
 ('AR-06', '红线上限', f'单一渠道保证金≤保证金总额{DEPOSIT_CAP*100:.0f}%（本期最大{DEP_MAX_CH} {DEP_MAX}万={DEP_MAX_PCT*100:.1f}%达标）；首年总投入≤董事会授权额度{INVEST_CAP:.0f}万；3国×3类目准入矩阵须全覆盖（缺失一格即暂缓）', '红线任一触发→暂缓而非否决'),
 ('AR-07', '回收期口径', '期初资金占用=一次性合规+年付合规+渠道费+可退保证金+首批铺货；季度净贡献=季度毛利-季度营销-季度人力；回收期=累计净贡献覆盖期初占用的月份（线性插值，不计资金占用成本）', '回收期阈值=≤18个月'),
 ('AR-08', '上会材料与复核', '上会材料必含=立项概况与审批结论/合规预算汇总/渠道保证金与费用/首年ROI测算/敏感性分析/口径与复核说明6个部分；复核链=市场专员测算→国际业务负责人初审→财务复核ROI→合规负责人预算确认→投委会终审', '材料字段规范与复核链留痕可回溯'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '立项审批规则'
write_title(ws, f'{BRAND} · 附件01 市场进入立项审批规则（AR-01~08 · 申请{APPLY_NO} · 上会日{MEET_DATE}）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 16, 100, 36]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('决策矩阵与红线')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('决策矩阵（AR-05）', f'基准ROI {ROI_BASE_PCT}%≥15% 且 悲观ROI {ROI_P_PCT}%∈[10%,15%) → 附条件通过：立项批准+设Q2末ROI闸门复核'),
 ('红线上限（AR-06）', f'单一保证金{DEP_MAX_PCT*100:.1f}%≤40%；总投入{INVEST_T}万≤授权{INVEST_CAP:.0f}万；准入覆盖9/9；三项红线全部达标'),
 ('附条件条款', '①Q2末ROI闸门复核（悲观情形跌破10%即暂停追加投入）②分销类保证金18万分批至Q2合同签署日缴纳③科威特喂养转口路径首批出货前完成合规确认'),
 ('悲观情形口径（AR-05）', f'GMV×0.7（营销费率{MKT_RATE*100:.0f}%不变同步缩，其余费用与资金占用不变）：毛利{PROFIT_P}万、净收益{NET_P}万、ROI {ROI_P_PCT}%'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_市场进入立项审批规则.xlsx')); print('att01 done')

# ============ 附件02 GCC合规预算明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合规预算明细'
write_title(ws, f'{BRAND} · 附件02 GCC合规预算明细（CM-01~CM-13 · 首年口径合计{COMP_TOTAL}万）', 8)
ws.append([])
hdr = ['编号', '合规事项', '国别', '适用类目', '监管依据', '费用（万元）', '费用性质', '办理周期']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CMS: ws.append(list(c))
ws.append(['小计', f'一次性投入{ONE_OFF}万（10项）+首年年付{ANNUAL}万（3项）=首年合规预算{COMP_TOTAL}万', '', '', '', COMP_TOTAL, '', ''])
autowidth(ws, [9, 40, 10, 18, 28, 12, 10, 10]); wrap_all(ws, ws.max_row - len(CMS))
ws = wb.create_sheet('准入覆盖矩阵')
write_title(ws, '首阶段3国×3类目准入路径覆盖核查（9/9全覆盖，AR-06红线达标）', 3)
ws.append([])
hdr = ['国别', '类目', '准入路径（对应合规事项编号）']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in COVER: ws.append(list(row))
autowidth(ws, [10, 14, 60]); wrap_all(ws, ws.max_row - len(COVER) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('归集口径（AR-02）', f'一次性投入{ONE_OFF}万=CM-01~CM-11中一次性项（10项）；首年年付{ANNUAL}万=CM-02/CM-12/CM-13（3项）；首年口径合计{COMP_TOTAL}万'),
 ('存量边界', 'GCC为新增市场，全部合规费用均为新增投入；不得混入欧美/东南亚存量市场年审费用'),
 ('覆盖核查', '3国×3类目=9格准入路径全部有对应合规事项；科威特喂养用品按阿联酋注册+转口贸易口径进入（AR-06附条件③）'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_GCC合规预算明细.xlsx')); print('att02 done')

# ============ 附件03 渠道方案与保证金明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道与保证金明细'
write_title(ws, f'{BRAND} · 附件03 渠道方案与保证金明细（CH-01~CH-05 · 可退保证金{DEPOSIT}万/不可退费用{CH_FEE}万）', 8)
ws.append([])
hdr = ['编号', '渠道/服务商', '覆盖市场', '合作模式', '可退保证金（万元）', '不可退费用（万元）', '佣金率/供货折让', '账期']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CHS: ws.append(list(c))
ws.append(['小计', f'可退保证金合计{DEPOSIT}万（计资金占用）/不可退渠道费用{CH_FEE}万（计入首年费用）', '', '', DEPOSIT, CH_FEE, '', ''])
autowidth(ws, [9, 30, 14, 11, 16, 16, 20, 8]); wrap_all(ws, ws.max_row - len(CHS))
ws2 = wb.create_sheet('保证金红线核查')
ws2.append(['核查项', '口径', '结果', '判定']); style_header(ws2, 1, 4)
for a, b, c, d in [
 ('保证金性质区分', f'可退保证金{DEPOSIT}万计资金占用不入费用；不可退费用{CH_FEE}万（Amazon月租4.2+Noon入驻1.0+KA进场4.0）计入首年费用', f'{DEPOSIT}/{CH_FEE}', '达标'),
 ('单一渠道占比', f'单一渠道保证金≤总额{DEPOSIT_CAP*100:.0f}%（AR-06）', f'{DEP_MAX_CH} {DEP_MAX}万/{DEPOSIT}万={DEP_MAX_PCT*100:.1f}%', '达标'),
 ('保证金分批缴纳', '平台类保证金4.9万随入驻首批缴纳；分销类18万（Mumzworld 8+KA 10）于Q2合同签署日缴纳；3PL押金6万随首柜缴纳', '4.9+18+6=28.9', '分批安排'),
 ('账期资金提示', '分销渠道账期60/75天，应收账款占用已在首年毛利与资金占用成本口径中体现', '60天/75天', '提示'),
]: ws2.append([a, b, c, d])
autowidth(ws2, [16, 72, 30, 10]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_渠道方案与保证金明细.xlsx')); print('att03 done')

# ============ 附件04 首年经营预测与成本结构 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分渠道GMV预测'
write_title(ws, f'{BRAND} · 附件04 首年经营预测与成本结构（首年=启动后Q1~Q4 · GMV合计{GMV_T}万元）', 8)
ws.append([])
hdr = ['渠道', '毛利结构', '毛利率', 'Q1(万)', 'Q2(万)', 'Q3(万)', 'Q4(万)', '全年GMV(万)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for k, (desc, rate, qs) in GMV.items():
    ws.append([k, desc, f'{rate*100:.0f}%', *qs, R1(sum(qs))])
ws.append(['合计', '', '', *GMV_Q, GMV_T])
autowidth(ws, [20, 44, 9, 9, 9, 9, 9, 12]); wrap_all(ws, ws.max_row - len(GMV))
ws = wb.create_sheet('毛利测算')
hdr = ['渠道', '毛利率', 'Q1毛利(万)', 'Q2毛利(万)', 'Q3毛利(万)', 'Q4毛利(万)', '全年毛利(万)']
ws.append(hdr); style_header(ws, 1, len(hdr))
for k, (desc, rate, qs) in GMV.items():
    ws.append([k, f'{rate*100:.0f}%', *[R1(q * rate) for q in qs], PROFIT_CH[k]])
ws.append(['合计', '', *PROFIT_Q, PROFIT_T])
autowidth(ws, [20, 9, 11, 11, 11, 11, 12]); wrap_all(ws, 2)
ws2 = wb.create_sheet('期间费用与情形参数')
ws2.append(['参数项', '取值', '口径']); style_header(ws2, 1, 3)
for a, b, c in [
 ('首年营销投放', f'{MKT_T}万', f'GMV×{MKT_RATE*100:.0f}%，分季{"/".join(str(m) for m in MKT_Q)}万'),
 ('首年人力摊销', f'{HR_T}万', 'GCC项目组4人×1.8万/月×12月（季度21.6万）'),
 ('资金占用成本', f'{CAP_COST}万', f'(可退保证金{DEPOSIT}+首批铺货{STOCK})×年化{CAP_RATE*100:.0f}%'),
 ('首批铺货库存', f'{STOCK}万', '首批备货成本，计入总投入占用不入费用'),
 ('悲观情形参数', f'GMV×{PESS_GMV}', 'GMV下修30%；营销费率不变同步缩；合规/渠道费/人力/资金占用不变（AR-05）'),
 ('营销分季', '/'.join(f'{m}' for m in MKT_Q) + '万', '季度GMV×12%'),
]: ws2.append([a, b, c])
autowidth(ws2, [16, 18, 90]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_首年经营预测与成本结构.xlsx')); print('att04 done')

# ============ 附件05 上会材料清单与审批台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '立项审批台账'
write_title(ws, f'{BRAND} · 附件05 上会材料清单与立项审批台账（申请{APPLY_NO} · 上会日{MEET_DATE}）', 6)
ws.append([])
hdr = ['要素', '内容', '状态', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for a, b, c, d in [
 ('申请编号/申请人', f'{APPLY_NO} / 国际市场拓展部·市场进入专员', '已登记', '2026-01-28立项申请受理'),
 ('市场范围', 'GCC首阶段3国（沙特/阿联酋/科威特）×首营3类目（纸尿裤/洗护/喂养）', '已圈定', '埃及/卡塔尔等第二批次市场另案'),
 ('审批三件套', f'合规预算{COMP_TOTAL}万 + 渠道保证金{DEPOSIT}万(费用{CH_FEE}万) + 首年ROI测算(基准{ROI_BASE_PCT}%/悲观{ROI_P_PCT}%)', '齐备', '附件02/03/04为底账'),
 ('授权额度核验', f'首年总投入{INVEST_T}万 ≤ 董事会授权新兴市场单笔上限{INVEST_CAP:.0f}万（AR-06）', '达标', '授权文件BD-2025-19'),
 ('前置条件', '①科威特喂养转口路径合规确认 ②分销合同账期与保证金条款法务复核 ③清真认证机构签约', '进行中', '不影响上会决策，列入决议附条件'),
]: ws.append([a, b, c, d])
autowidth(ws, [18, 74, 10, 40]); wrap_all(ws, ws.max_row - 4)
ws = wb.create_sheet('审批链')
hdr = ['节点', '角色', '职责', '时限']
ws.append(hdr); style_header(ws, 1, len(hdr))
for row in [
 ('N1', '市场进入专员', '测算与材料编制（本报告）', '2026-02-05前'),
 ('N2', '国际业务负责人', '初审：市场假设与渠道方案合理性', '2026-02-07前'),
 ('N3', '财务', '复核：ROI/回收期/资金占用口径复算', '2026-02-09前'),
 ('N4', '合规负责人', '确认：合规预算归集与准入覆盖', '2026-02-10前'),
 ('N5', '投资评审委员会', '终审决议：批准/附条件/退回/否决', MEET_DATE),
]: ws.append(list(row))
autowidth(ws, [8, 20, 52, 14]); wrap_all(ws, 2)
ws2 = wb.create_sheet('上会材料清单')
ws2.append(['序号', '材料项', '对应底账', '必备性']); style_header(ws2, 1, 4)
for i, (a, b, c) in enumerate([
 ('立项概况与审批结论', '本报告Sheet1', '必备'),
 ('合规预算汇总', '附件02', '必备'),
 ('渠道保证金与费用汇总', '附件03', '必备'),
 ('首年ROI测算', '附件04+AR-04口径', '必备'),
 ('敏感性分析（基准/悲观）', '附件04情形参数+AR-05', '必备'),
 ('口径与复核说明', 'AR-01~08', '必备'),
], 1): ws2.append([i, a, b, c])
autowidth(ws2, [8, 34, 40, 10]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_上会材料清单与审批台账.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '立项概况与审批结论'
write_title(ws, f'{BRAND} · 中东GCC市场进入立项审批测算报告（申请{APPLY_NO} · 上会日{MEET_DATE} · 依据附件01 AR-01~08）', 2)
ws.append([])
for a, b in [
 ('市场范围', 'GCC首阶段3国（沙特/阿联酋/科威特）×首营3类目（婴儿纸尿裤/婴童洗护/喂养用品），准入覆盖9/9'),
 ('合规预算', f'首年口径{COMP_TOTAL}万=一次性投入{ONE_OFF}万（10项认证/注册/改造）+年付{ANNUAL}万（3项年费/服务费）'),
 ('渠道保证金', f'可退保证金{DEPOSIT}万（计资金占用，单一最大{DEP_MAX_CH}{DEP_MAX}万占{DEP_MAX_PCT*100:.1f}%≤40%）；不可退渠道费用{CH_FEE}万计入费用'),
 ('首年ROI', f'基准：毛利{PROFIT_T}万-费用{EXP_T}万=净收益{NET_T}万，ROI=净收益/总投入{INVEST_T}万={ROI_BASE_PCT}%'),
 ('敏感性', f'悲观情形GMV×0.7：毛利{PROFIT_P}万、净收益{NET_P}万、ROI {ROI_P_PCT}%∈[10%,15%)'),
 ('审批结论', f'{DECISION}：基准ROI≥15%且悲观ROI∈[10%,15%)（AR-05决策矩阵）；回收期约{payback}个月（Q4内）≤18个月阈值'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [16, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('合规预算汇总')
hdr = ['归集项', '金额（万元）', '构成', '明细溯源']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b, c, d in [
 ('一次性投入', ONE_OFF, '10项认证/注册/改造（SABER/SFDA/ECAS/KUCAS/清真/阿语标签）', '附件02 CM-01~CM-11一次性项'),
 ('首年年付', ANNUAL, '3项（SCoC年费3.2+代理年服12.0+监督维护6.0）', '附件02 CM-02/12/13'),
 ('首年合规预算合计', COMP_TOTAL, '一次性+年付（AR-02口径）', '附件02全表'),
]: ws.append([a, b, c, d])
autowidth(ws, [18, 14, 60, 30]); wrap_all(ws, 2)

ws = wb.create_sheet('渠道保证金与费用')
hdr = ['渠道/服务商', '模式', '可退保证金（万元）', '不可退费用（万元）', '佣金率/折让', '账期']
ws.append(hdr); style_header(ws, 1, len(hdr))
for c in CHS:
    ws.append([c[1], c[3], c[4], c[5], c[6], c[7]])
ws.append(['合计', '可退计资金占用/不可退计费用', DEPOSIT, CH_FEE, f'单一最大{DEP_MAX_PCT*100:.1f}%≤40%', ''])
autowidth(ws, [30, 24, 16, 16, 24, 8]); wrap_all(ws, 2)

ws = wb.create_sheet('首年ROI测算')
hdr = ['项目', '金额/取值', '口径']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b, c in [
 ('首年GMV', f'{GMV_T}万', f'分季 {GMV_Q[0]}/{GMV_Q[1]}/{GMV_Q[2]}/{GMV_Q[3]}万；Amazon740+Noon530+Mumzworld300+KA200'),
 ('首年毛利', f'{PROFIT_T}万', '分渠道毛利率37%/31%/26%/24%（结构见附件04）'),
 ('首年费用合计', f'{EXP_T}万', f'合规{COMP_TOTAL}+渠道费{CH_FEE}+营销{MKT_T}+人力{HR_T}+资金占用{CAP_COST}'),
 ('首年净收益', f'{NET_T}万', '毛利-费用合计（AR-04）'),
 ('首年总投入', f'{INVEST_T}万', f'合规{COMP_TOTAL}+渠道费{CH_FEE}+营销{MKT_T}+人力{HR_T}+保证金{DEPOSIT}+铺货{STOCK}（≤授权{INVEST_CAP:.0f}万）'),
 ('基准ROI', f'{ROI_BASE_PCT}%', f'{NET_T}/{INVEST_T}（AR-04）'),
 ('投资回收期', f'{payback}个月', f'期初占用{UPFRONT}万，季度净贡献{"/".join(str(n) for n in NET_Q)}万，Q4内覆盖（AR-07）'),
]: ws.append([a, b, c])
autowidth(ws, [16, 22, 96]); wrap_all(ws, 2)

ws = wb.create_sheet('敏感性分析')
hdr = ['情形', 'GMV（万）', '毛利（万）', '费用（万）', '净收益（万）', 'ROI', '决策矩阵落位（AR-05）']
ws.append(hdr); style_header(ws, 1, len(hdr))
ws.append(['基准情形', GMV_T, PROFIT_T, EXP_T, NET_T, f'{ROI_BASE_PCT}%', '基准≥15%'])
ws.append(['悲观情形（GMV×0.7）', R1(GMV_T * PESS_GMV), PROFIT_P, EXP_P, NET_P, f'{ROI_P_PCT}%', '10%≤悲观<15%'])
ws.append(['决策落位', '', '', '', '', DECISION, '立项批准+附条件条款（Q2末ROI闸门/保证金分批/转口合规确认）'])
autowidth(ws, [20, 12, 12, 12, 13, 10, 60]); wrap_all(ws, 2)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项', '内容']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('口径复算', f'合规{COMP_TOTAL}=一次性{ONE_OFF}+年付{ANNUAL}；保证金{DEPOSIT}可退/{CH_FEE}费用；GMV{GMV_T}→毛利{PROFIT_T}；净收益{NET_T}；总投入{INVEST_T}；ROI基准{ROI_BASE_PCT}%/悲观{ROI_P_PCT}%；回收期{payback}个月；全部由附件01~05按AR-01~08复算'),
 ('附条件条款', '①Q2末ROI闸门复核（悲观跌破10%即暂停追加投入）②分销保证金18万分批至Q2缴纳③科威特喂养转口路径首批出货前合规确认'),
 ('红线核验', f'单一保证金{DEP_MAX_PCT*100:.1f}%≤40%；总投入{INVEST_T}万≤授权{INVEST_CAP:.0f}万；准入覆盖9/9（AR-06全达标）'),
 ('复核链', '市场专员测算→国际业务负责人初审→财务复核ROI→合规负责人预算确认→投委会终审（附件05 N1~N5）'),
 ('口径区分', '本报告为新市场立项审批（GCC增量投入），与存量市场延伸的简化审批（T8北欧口径）及渠道模式对比审批（T5墨西哥口径）分属不同上会口径'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '中东GCC市场进入立项审批测算报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('apply_no', APPLY_NO), ('meet_date', MEET_DATE), ('currency', CURRENCY),
 ('compliance', OrderedDict([('one_off', ONE_OFF), ('annual', ANNUAL), ('total', COMP_TOTAL),
                             ('items_n', len(CMS)), ('cover', '9/9')])),
 ('channel', OrderedDict([('deposit', DEPOSIT), ('fee', CH_FEE),
                          ('max_single', DEP_MAX), ('max_single_pct', R1(DEP_MAX_PCT * 100)),
                          ('cap', 40)])),
 ('gmv', OrderedDict([('q', GMV_Q), ('total', GMV_T),
                      ('by_channel', OrderedDict((k, R1(sum(v[2]))) for k, v in GMV.items()))])),
 ('profit', OrderedDict([('q', PROFIT_Q), ('total', PROFIT_T), ('by_channel', PROFIT_CH)])),
 ('opex', OrderedDict([('marketing', MKT_T), ('hr', HR_T), ('capital_cost', CAP_COST), ('stock', STOCK)])),
 ('invest_total', INVEST_T), ('expense_total', EXP_T), ('net_income', NET_T),
 ('roi', OrderedDict([('base_pct', ROI_BASE_PCT), ('pess_pct', ROI_P_PCT),
                      ('pess_gmv', R1(GMV_T * PESS_GMV)), ('pess_net', NET_P)])),
 ('payback_months', payback), ('upfront', UPFRONT), ('net_q', NET_Q),
 ('decision', DECISION), ('invest_cap', INVEST_CAP),
 ('closure', '合规79.1=57.9+21.2；投入511=79.1+9.2+212.4+86.4+28.9+95；净利170.8=564.1-393.3；ROI=170.8/511=33.4%'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
