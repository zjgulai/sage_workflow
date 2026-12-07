#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037464602873642 提交市场进入审批（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，墨西哥市场进入审批上会（2026-03-10渠道战略委员会）。
# 两模式对比：A=渠道商联营（本土分销集团2,400网点，扣率32%，公司供货到岸）
#             B=直营（S.A. de C.V.主体+Mercado Libre/Amazon MX+3PL海外仓）。
# 规则体系DR-01~08：审批口径→DR-02同口径损益（GMV→确认收入→边际→EBIT）→NPV/回收期/ROI
# →DR-03六维加权评分（分差≥0.3推高分）→DR-04红区否决→DR-05预算与授权→DR-06切换条款→
# DR-07决议项与止损→DR-08复核链。
# 与同s3姊妹题差异化：T1=GCC合规预算+保证金+首年ROI单市场审批；T8=北欧存量延伸低风险增量；
# 本题=高不确定新市场的「模式二选一」，核心=同口径三年损益对比+评分阈值决策+联营→直营切换触发条款。
# 自包含：市场参数/条款/成本/评分/风险全部内联；金额单位=万美元；样式复用 tmp/package_template/xlsx_common.py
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
MTG = '2026-03-10渠道战略委员会'
FX = 18.0          # 汇率锁定 1USD = 18.0MXN
DISC = 0.12        # NPV折现率12%
COGS = 0.38        # 产品成本率38%GMV（两模式同，附件01）
INB = 0.08         # 头程+关税+清关综合费率8%GMV（两模式同，附件01）
U = '万美元'

def r2(x):
    return round(x + 1e-9, 2)

def r3(x):
    return round(x + 1e-9, 3)

# ============ 附件02 模式A 渠道商联营条款与测算 ============
A_GMV = [160.0, 300.0, 420.0]                    # 终端GMV三年
A_Q1 = [30.0, 38.0, 42.0, 50.0]                  # Y1季度节奏（DR-07止损线基数）
assert r2(sum(A_Q1)) == 160.0
A_RATE, A_SHARE, A_MKT = 0.32, 0.68, 0.05        # 扣率32%/净收入率68%/营销分担5%GMV
A_FIX = 24.0                                     # 品牌支持费12+派驻团队12=24万/年
A_ONE = 8.0                                      # 一次性市场准入费（Y1）
A_DEP = 15.0                                     # 渠道保证金（可退，资金占用不入损益）
A_DSO = 60                                       # 分销商账期60天
A_MARGIN = A_SHARE - COGS - INB - A_MKT
assert r2(A_MARGIN) == 0.17
A_REV = [r2(g * A_SHARE) for g in A_GMV]         # 108.8/204/285.6
A_MC = [r2(g * A_MARGIN) for g in A_GMV]         # 27.2/51/71.4
A_EBIT = [r2(A_MC[0] - A_FIX - A_ONE), r2(A_MC[1] - A_FIX), r2(A_MC[2] - A_FIX)]
assert A_EBIT == [-4.8, 27.0, 47.4], A_EBIT
A_EBIT_CUM = r2(sum(A_EBIT)); assert A_EBIT_CUM == 69.6
A_AR = [r2(rv * A_DSO / 365) for rv in A_REV]    # 应收占用 17.88/33.53/46.95
assert A_AR[0] == 17.88
A_NPV = r2(sum(e / (1 + DISC) ** (i + 1) for i, e in enumerate(A_EBIT)))
assert A_NPV == 50.98, A_NPV
A_PAYBACK = r2(12 + (-A_EBIT[0]) / (A_EBIT[1] / 12))     # 12+4.8/2.25=14.13
assert A_PAYBACK == 14.13
A_MKT_3Y = r2(sum(g * A_MKT for g in A_GMV))             # 44
A_INVEST = r2(A_ONE + A_FIX * 3 + A_MKT_3Y)              # 8+72+44=124
A_ROI = r2(A_EBIT_CUM / A_INVEST * 100)                  # 56.13%
assert A_INVEST == 124.0 and A_ROI == 56.13, (A_INVEST, A_ROI)
A_BUDGET_Y1 = r2(A_ONE + A_FIX + A_GMV[0] * A_MKT)       # 8+24+8=40
A_AR_LINE = 20.0                                         # 应收周转额度授权（17.88上浮取整）
A_AUTH = r2(A_BUDGET_Y1 + A_DEP + A_AR_LINE)             # 40+15+20=75
assert A_BUDGET_Y1 == 40.0 and A_AUTH == 75.0

# ============ 附件03 模式B 直营成本结构与测算 ============
B_GMV = [90.0, 260.0, 540.0]
B_Q1 = [15.0, 20.0, 25.0, 30.0]
assert r2(sum(B_Q1)) == 90.0
B_COMM, B_FUL, B_RET = 0.14, 0.11, 0.03          # 佣金+支付14%/尾程11%/退货3%
B_FIX = 36.0                                     # 团队30+3PL仓固定6=36万/年
B_ONE = 6.0                                      # 一次性主体注册（Y1）
B_MARGIN = 1 - B_COMM - B_FUL - B_RET - COGS - INB
assert r2(B_MARGIN) == 0.26
B_MKT_Y = [25.0, r2(B_GMV[1] * 0.10), r2(B_GMV[2] * 0.10)]   # 25/26/54
B_MC = [r2(g * B_MARGIN) for g in B_GMV]         # 23.4/67.6/140.4
B_EBIT = [r2(B_MC[0] - B_FIX - B_ONE - B_MKT_Y[0]),
          r2(B_MC[1] - B_FIX - B_MKT_Y[1]),
          r2(B_MC[2] - B_FIX - B_MKT_Y[2])]
assert B_EBIT == [-43.6, 5.6, 50.4], B_EBIT
B_EBIT_CUM = r2(sum(B_EBIT)); assert B_EBIT_CUM == 12.4
B_NPV = r2(sum(e / (1 + DISC) ** (i + 1) for i, e in enumerate(B_EBIT)))
assert B_NPV == 1.41, B_NPV
B_PAYBACK = r2(24 + (-(B_EBIT[0] + B_EBIT[1])) / (B_EBIT[2] / 12))   # 24+38/4.2=33.05
assert B_PAYBACK == 33.05
B_INVEST = r2(B_ONE + B_FIX * 3 + sum(B_MKT_Y))                      # 6+108+105=219
B_ROI = r2(B_EBIT_CUM / B_INVEST * 100)                              # 5.66%
assert B_INVEST == 219.0 and B_ROI == 5.66, (B_INVEST, B_ROI)
B_BUDGET_Y1 = r2(B_ONE + B_FIX + B_MKT_Y[0])                         # 6+36+25=67
assert B_BUDGET_Y1 == 67.0

# ============ 附件04 六维加权评分 ============
# (维度, 权重, A得分, B得分)
DIMS = [
 ('财务贡献（3年NPV与累计EBIT）', 0.25, 4.5, 3.0),
 ('市场控制力（定价权/数据/品牌资产）', 0.20, 2.5, 4.5),
 ('上市速度（TTM：A约4个月/B约9个月）', 0.15, 4.5, 2.5),
 ('合规与伙伴风险（低风险高分）', 0.15, 3.0, 3.5),
 ('资本占用效率（占用低高分）', 0.15, 4.0, 2.5),
 ('退出灵活性', 0.10, 3.5, 3.0),
]
assert r2(sum(d[1] for d in DIMS)) == 1.0
A_SCORE = r3(sum(w * a for _, w, a, _ in DIMS))
B_SCORE = r3(sum(w * b for _, w, _, b in DIMS))
DIFF = r3(A_SCORE - B_SCORE)
assert (A_SCORE, B_SCORE, DIFF) == (3.7, 3.225, 0.475), (A_SCORE, B_SCORE, DIFF)
assert DIFF >= 0.3     # DR-03阈值→推荐模式A
A_SCORE_TXT = f'{A_SCORE:.2f}'   # '3.70'
B_SCORE_TXT = f'{B_SCORE:.3f}'   # '3.225'
DIFF_TXT = f'{DIFF:.3f}'         # '0.475'

# ============ 附件05 风险矩阵 ============
# (编号, 风险, 概率, 影响, 缓解措施)
RISKS = [
 ('R-01', '汇率风险：MXN对美元贬值使美元计GMV与利润缩水', 4, 3, '美元结算+合同季度调价条款；自然对冲部分USD计价成本'),
 ('R-02', '分销商窜货/控价违约：低价乱价冲击品牌价格体系', 3, 4, '合同控价与窜货违约条款+违约金；区域独家以合规履约换续约'),
 ('R-03', '合规延迟：NOM认证与西语标签周期拉长影响上架', 3, 3, 'T-90天启动认证预审；标签双语包材先行备案'),
 ('R-04', '关税政策调整：墨西哥进口关税/审查政策变化', 2, 4, '到岸价条款留再议价机制；跟踪USMCA与墨海关公告'),
 ('R-05', '需求不及预期：GMV爬坡低于计划', 3, 4, '止损线=连续2季度实际GMV<计划60%启动退出/切换评估'),
 ('R-06', '分销商回款信用：账期60天回款违约', 2, 4, '保证金15万部分对冲+应收额度20万上限+信用保险询价'),
]
RED = [r for r in RISKS if r[2] * r[3] >= 16 or (r[2] >= 4 and r[3] >= 4)]
def zone(r):
    v = r[2] * r[3]
    return '红区' if (v >= 16 or (r[2] >= 4 and r[3] >= 4)) else ('黄区' if v >= 9 else '绿区')
assert RED == [] and [r[2] * r[3] for r in RISKS] == [12, 12, 9, 8, 12, 8]

# ============ 敏感性四情景（Y1 EBIT，按DR-02口径） ============
A_Y1_BASE = A_EBIT[0]; B_Y1_BASE = B_EBIT[0]
S1_A = r2(A_GMV[0] * 0.8 * A_MARGIN - A_FIX - A_ONE)      # 128×0.17-32=-10.24
S1_B = r2(B_GMV[0] * 0.8 * B_MARGIN - B_FIX - B_ONE - B_MKT_Y[0])  # 72×0.26-67=-48.28
S2_A = r2(A_GMV[0] * 0.9 * A_MARGIN - A_FIX - A_ONE)      # 144×0.17-32=-7.52
S2_B = r2(B_GMV[0] * 0.9 * B_MARGIN - B_FIX - B_ONE - B_MKT_Y[0])  # 81×0.26-67=-45.94
S3_A = r2(A_GMV[0] * (A_SHARE - 0.03 - COGS - INB - A_MKT) - A_FIX - A_ONE)  # 160×0.14-32=-9.6
assert (S1_A, S1_B, S2_A, S2_B, S3_A) == (-10.24, -48.28, -7.52, -45.94, -9.6)

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '市场基本面'
write_title(ws, f'{BRAND} · 附件01 墨西哥市场基本面（{MTG}上会材料底稿）', 4)
ws.append([])
hdr = ['项目', '数值', '口径/来源', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in [
 ('墨西哥母婴电商市场规模（2026E）', '约320,000万美元（32亿美元）', 'Euromonitor口径外推+行业协会数据', '纸尿裤/喂养/洗护/玩具为核心品类'),
 ('母婴电商年增速（2024-2028E CAGR）', '14%', '行业报告', '拉美电商增速第一梯队'),
 ('线上渗透率（母婴品类）', '约18%', '行业报告', '平台集中度：Mercado Libre约50%份额'),
 ('品牌三年目标量级', '终端GMV 400万~540万美元', '占细分线上市场约0.13%~0.17%', '对应两模式Y3 GMV区间'),
 ('客单价基准AOV', '28美元', '公司现有品类跨境均值', '纸尿裤+快消复购为主'),
]:
    ws.append(list(row))
autowidth(ws, [34, 26, 30, 36]); wrap_all(ws, 4)
ws = wb.create_sheet('公共测算参数')
write_title(ws, '公共测算参数（两模式共用同一口径，DR-02）', 4)
ws.append([])
hdr = ['参数', '取值', '说明', '适用范围']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in [
 ('汇率锁定', f'1 USD = {FX} MXN', '测算期三年固定，敏感性另测MXN-10%情景', '两模式'),
 ('金额单位', '万美元（USD 10k）', '全部测算数字以万美元列示', '全部附件与交付物'),
 ('墨西哥增值税IVA', '16%', '终端含税价口径；IVA由终端消费者承担，不在公司损益展开', '两模式'),
 ('产品成本率', '38% 终端GMV', '供货成本（出厂价口径）', '两模式'),
 ('头程+关税+清关综合费率', '8% 终端GMV', '海运头程+进口关税+清关代理打包', '两模式（A公司供货到岸/B公司进口入仓）'),
 ('NPV折现率', '12%/年', '三年期，EBIT为现金流近似', '两模式'),
 ('投资回收期口径', '累计EBIT转正月，月内线性内插', '从上线月起算', '两模式'),
 ('三年ROI口径', '累计EBIT ÷ 非货物性投入', '投入=一次性费用+固定费用+营销费用；COGS/佣金等变动成本已在边际内', '两模式'),
]:
    ws.append(list(row))
autowidth(ws, [30, 22, 46, 30]); wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('两模式可比性', '两模式共用同一市场盘与同一成本口径（产品38%/头程8%/汇率18.0/折现12%），仅渠道结构、确认收入口径与费用结构不同，保证损益对比同口径'),
 ('确认收入差异', 'A联营=分销商按扣率32%结算，公司确认净收入68%GMV；B直营=公司直接面向消费者，确认GMV全额但承担平台佣金/履约/退货'),
 ('GMV路径差异', 'A依托分销商现成2,400网点起量快（Y1 160万）但Y3上限420万；B主体注册+建仓爬坡慢（Y1 90万）但自控渠道Y3达540万反超'),
]:
    ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_墨西哥市场基本面与公共测算参数.xlsx')); print('att01 done')

# ============ 附件02 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商务条款'
write_title(ws, f'{BRAND} · 附件02 渠道商联营方案商务条款（候选分销商：墨西哥本土母婴分销集团）', 4)
ws.append([])
hdr = ['条款项', '条款内容', '测算取值', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in [
 ('合作主体', '墨西哥本土母婴分销集团（覆盖2,400家母婴店/药房网点+自营电商）', '—', '独家谈判期45天'),
 ('分销商扣率', '终端GMV的32%（含分销毛利/零售毛利/本地仓储配送）', '公司确认收入=GMV×68%', '控价条款约束最低零售价'),
 ('市场准入费', '一次性渠道准入与网点进场费', '8万美元（Y1）', '合同生效后30天内支付'),
 ('渠道保证金', '履约保证金（可退）', '15万美元', '资金占用，不计损益'),
 ('品牌支持费', '年度品牌与动销支持固定费', '12万美元/年', '含培训/物料/联合促销'),
 ('营销分担', '公司分担终端营销费用', '5% 终端GMV', '与分销商营销计划挂钩'),
 ('派驻团队', '公司派驻墨西哥团队（品类+运营）', '12万美元/年（2人）', '计入固定费用'),
 ('结算账期', '分销商回款账期60天', '应收占用=净收入×60/365', '应收周转额度20万美元'),
 ('控价与窜货', '最低零售价条款+窜货违约金', '违约按批次货值30%罚', 'DR-06合同必备'),
 ('直营切换条款', '连续2季度GMV≥100万美元或联营满24个月可启动直营切换评估', '切换违约金≤5万美元', 'DR-06合同必备'),
]:
    ws.append(list(row))
autowidth(ws, [16, 52, 26, 26]); wrap_all(ws, 4)
ws = wb.create_sheet('三年测算底稿')
write_title(ws, '模式A三年损益测算（万美元）', 6)
ws.append([])
hdr = ['行项', 'Y1', 'Y2', 'Y3', '三年合计', '口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in [
 ('终端GMV', *A_GMV, r2(sum(A_GMV)), 'Y1季度节奏30/38/42/50'),
 ('公司确认收入（GMV×68%）', *A_REV, r2(sum(A_REV)), '扣率32%后净额'),
 ('边际贡献（GMV×17%）', *A_MC, r2(sum(A_MC)), '68%-38%产品-8%头程-5%营销分担'),
 ('固定费用（品牌支持12+派驻12）', 24, 24, 24, 72, '/年'),
 ('一次性费用（准入费）', 8, 0, 0, 8, 'Y1'),
 ('EBIT', *A_EBIT, A_EBIT_CUM, '边际-固定-一次性'),
 ('资金占用备忘：保证金', 15, 15, 15, '—', '可退，不入损益'),
 ('资金占用备忘：应收（净收入×60/365）', *A_AR, '—', 'Y1=17.88→授权额度20'),
]:
    ws.append(list(row))
autowidth(ws, [38, 10, 10, 10, 12, 38]); wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件02_渠道商联营方案商务条款与三年测算.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '成本结构'
write_title(ws, f'{BRAND} · 附件03 直营方案成本结构（S.A. de C.V.主体+平台自营+3PL海外仓）', 4)
ws.append([])
hdr = ['成本项', '结构', '测算取值', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in [
 ('主体设立（一次性）', 'S.A. de C.V.注册+RFC税号+进口商登记+商标注册', '6万美元（Y1）', 'TTM约9个月含建仓'),
 ('本地团队（固定）', '编制6人：国家经理/运营/客服/财务', '30万美元/年', '墨西哥城'),
 ('3PL海外仓（固定）', '仓租与系统对接最低消费', '6万美元/年', '尾程计费另列变动'),
 ('平台佣金+支付', 'Mercado Libre/Amazon MX佣金+支付手续费', '14% 终端GMV', '变动成本'),
 ('尾程履约', '3PL拣配+尾程派送', '11% 终端GMV', '变动成本'),
 ('退货损耗', '母婴品类退货与二次上架损耗', '3% 终端GMV', '变动成本'),
 ('营销费用', 'Y1品牌建设投入固定；Y2起随GMV', 'Y1=25万美元；Y2/Y3=10% GMV', 'Y2=26/Y3=54'),
 ('产品成本与头程', '同附件01公共口径', '38%+8% GMV', '两模式同'),
]:
    ws.append(list(row))
autowidth(ws, [22, 50, 28, 24]); wrap_all(ws, 4)
ws = wb.create_sheet('三年测算底稿')
write_title(ws, '模式B三年损益测算（万美元）', 6)
ws.append([])
hdr = ['行项', 'Y1', 'Y2', 'Y3', '三年合计', '口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in [
 ('终端GMV（=公司确认收入）', *B_GMV, r2(sum(B_GMV)), 'Y1季度节奏15/20/25/30；Y3反超A'),
 ('边际贡献（GMV×26%）', *B_MC, r2(sum(B_MC)), '100%-14%佣金-11%尾程-3%退货-38%产品-8%头程'),
 ('固定费用（团队30+仓固定6）', 36, 36, 36, 108, '/年'),
 ('一次性费用（主体注册）', 6, 0, 0, 6, 'Y1'),
 ('营销费用', *B_MKT_Y, r2(sum(B_MKT_Y)), 'Y1固定25；Y2/Y3=10%GMV'),
 ('EBIT', *B_EBIT, B_EBIT_CUM, '边际-固定-一次性-营销'),
 ('资金占用备忘：最大累计资金需求', 43.6, 38.0, '—', '—', '累计EBIT谷底（无保证金）'),
]:
    ws.append(list(row))
autowidth(ws, [38, 10, 10, 10, 12, 40]); wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件03_直营方案成本结构与三年测算.xlsx')); print('att03 done')

# ============ 附件04 ============
RULES = [
 ('DR-01', '审批口径', '本会审批对象=墨西哥市场进入模式二选一（A渠道商联营/B直营）；上会材料必含两模式三年损益对比、加权评分、风险否决检查、首年预算与授权、决议项；金额单位=万美元，汇率锁定1USD=18.0MXN', '决议需覆盖模式+预算+资金额度+Gate+授权边界'),
 ('DR-02', '财务测算口径', 'EBIT=终端GMV×边际贡献率-固定费用-一次性费用（计发生年）-营销；NPV=ΣEBIT/(1+12%)^t（t=1..3，EBIT为现金流近似）；回收期=累计EBIT转正月内插；三年ROI=累计EBIT÷非货物性投入（一次性+固定+营销）', '两模式同口径方可对比'),
 ('DR-03', '评分与推荐', '六维加权评分（权重25/20/15/15/15/10%）：财务贡献/市场控制力/上市速度/合规与伙伴风险/资本占用效率/退出灵活性；各维1-5分；加权分差≥0.3→推荐高分模式；<0.3→须提出分阶段路径说明', '阈值为硬性规则'),
 ('DR-04', '否决条件', '附件05风险矩阵中任一模式命中红区（分值≥16或概率≥4且影响≥4）且无缓解措施→该模式不得推荐；全部红区则退回重评', '本期R-01~06无红区'),
 ('DR-05', '预算与授权口径', '首年预算=一次性费用+固定费用+营销费用；资金授权=首年预算+渠道保证金+应收周转额度；应收额度按净收入Y1×账期/365上浮取整；B模式对照预算同口径列示', '保证金与应收为资金占用非损益'),
 ('DR-06', '合同必备条款', '若推荐联营：合同必含①控价与窜货违约条款②直营切换触发条款（连续2季度GMV≥100万美元或联营满24个月，切换违约金≤5万美元）③分销商回款账期≤60天', '切换条款保留模式演进通道'),
 ('DR-07', '决议项与止损', '决议项5条=模式批准/总授权金额/合同必备条款/Gate节点（上线6个月首年Gate复评+12个月直营切换评估）/授权边界（渠道战略总监±10%预算内签变更）；止损线=连续2季度实际GMV<计划60%启动退出/切换评估', '决议须可执行可追踪'),
 ('DR-08', '复算与复核', '全部数字可由附件01~05按DR-01~08复算；复核链=渠道战略专员编制→财务复核→渠道战略委员会终审；与单市场合规预算审批差异=本题须两模式同口径对比+评分阈值决策', '复核记录随上会材料归档'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批规则DR-01~08'
write_title(ws, f'{BRAND} · 附件04 两模式加权评分模型与审批规则（{MTG}）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 16, 100, 30]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws = wb.create_sheet('六维加权评分')
write_title(ws, '六维加权评分（DR-03，1-5分）', 6)
ws.append([])
hdr = ['维度', '权重', '模式A得分', 'A加权', '模式B得分', 'B加权']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for d, w, a, b in DIMS:
    ws.append([d, f'{w*100:.0f}%', a, r2(w * a), b, r2(w * b)])
ws.append(['加权总分', '100%', '', A_SCORE_TXT, '', B_SCORE_TXT])
ws.append(['分差（A-B）', '', '', DIFF, '', '≥0.3→推荐高分模式A（DR-03）'])
autowidth(ws, [42, 8, 11, 9, 11, 26]); wrap_all(ws, 4)
wb.save(os.path.join(ATT, '附件04_两模式加权评分模型与审批规则.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '风险评估矩阵'
write_title(ws, f'{BRAND} · 附件05 风险评估矩阵（红区=分值≥16或概率≥4且影响≥4，DR-04）', 7)
ws.append([])
hdr = ['风险编号', '风险描述', '概率(1-5)', '影响(1-5)', '风险分值', '分区', '缓解措施']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RISKS:
    ws.append([r[0], r[1], r[2], r[3], r[2] * r[3], zone(r), r[4]])
autowidth(ws, [9, 44, 10, 10, 10, 8, 52]); wrap_all(ws, ws.max_row - len(RISKS) + 1)
ws = wb.create_sheet('敏感性参数')
write_title(ws, '敏感性四情景（Y1 EBIT，万美元，按DR-02口径复算）', 5)
ws.append([])
hdr = ['情景', '假设变化', '模式A Y1 EBIT', '模式B Y1 EBIT', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for row in [
 ('S0 基准', '附件02/03底稿', A_Y1_BASE, B_Y1_BASE, 'A亏损4.8万可控/B亏损43.6万为建仓成本'),
 ('S1 GMV-20%', '两模式GMV同步-20%', S1_A, S1_B, 'A=-10.24仍可控/B亏损扩大至-48.28'),
 ('S2 汇率MXN-10%', '美元计GMV-10%，成本口径不变', S2_A, S2_B, '美元结算条款对A保护更强'),
 ('S3 扣率+3pt', '分销商扣率32%→35%（仅A）', S3_A, '不适用', '谈判不利情景A=-9.6仍未失控'),
]:
    ws.append(list(row))
autowidth(ws, [16, 34, 16, 16, 44]); wrap_all(ws, 4)
ws2 = wb.create_sheet('止损与触发')
ws2.append(['项目', '口径']); style_header(ws2, 1, 2)
for a, b in [
 ('止损线（DR-07）', '上线后连续2季度实际GMV<季度计划60%→启动退出/切换评估；A模式Y1季度计划30/38/42/50万美元，对应止损线18/22.8/25.2/30万美元'),
 ('切换触发（DR-06）', '连续2季度GMV≥100万美元或联营满24个月→启动直营切换评估，切换违约金≤5万美元'),
 ('否决检查（DR-04）', 'R-01~06分值12/12/9/8/12/8，无红区→两模式均可进入评分推荐，不触发否决'),
]:
    ws2.append([a, b])
autowidth(ws2, [20, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_风险评估矩阵与敏感性参数.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批概要与决议项'
write_title(ws, f'{BRAND} · 墨西哥市场进入审批上会材料（{MTG} · 依据附件04 DR-01~08 · 单位{U}）', 2)
ws.append([])
for a, b in [
 ('审批对象', '墨西哥市场进入模式二选一：模式A=渠道商联营（本土分销集团2,400网点，扣率32%，公司供货到岸）；模式B=直营（S.A. de C.V.主体+Mercado Libre/Amazon MX自营+3PL海外仓）'),
 ('公共口径', f'汇率锁定1USD={FX}MXN、产品成本率38%GMV、头程关税清关综合费率8%GMV、NPV折现率12%、金额单位{U}（附件01）'),
 ('对比结论', f'加权评分A {A_SCORE_TXT} vs B {B_SCORE_TXT}（分差{DIFF_TXT}≥0.3）；NPV A {A_NPV} vs B {B_NPV}；回收期A {A_PAYBACK:.1f}月 vs B {B_PAYBACK:.1f}月；ROI A {A_ROI:.1f}% vs B {B_ROI:.1f}%'),
 ('推荐结论', '按DR-03推荐模式A渠道商联营先行；按DR-06在联营合同嵌入直营切换触发条款（连续2季度GMV≥100万美元或联营满24个月，切换违约金≤5万美元），保留12个月后切换通道'),
 ('决议项1', '批准以渠道商联营模式进入墨西哥市场'),
 ('决议项2', f'核准总授权{A_AUTH}万美元=首年预算40+渠道保证金15+应收账款周转额度20（≈{r2(A_AUTH*FX)}万MXN）'),
 ('决议项3', '联营合同必备：控价与窜货违约条款+直营切换触发条款+回款账期≤60天（DR-06）'),
 ('决议项4', 'Gate节点：上线后6个月首年Gate复评+12个月直营切换评估；止损线=连续2季度实际GMV<计划60%启动退出/切换评估（DR-07）'),
 ('决议项5', '授权边界：渠道战略总监在±10%预算内签变更，超限重报委员会（DR-07）'),
]:
    ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [14, 130]); wrap_all(ws, 3)

ws = wb.create_sheet('两模式三年损益对比')
hdr = ['指标', 'A渠道商联营', 'B直营', '口径说明']
ws.append(hdr); style_header(ws, 1, len(hdr))
for row in [
 ('终端GMV（Y1/Y2/Y3）', '160/300/420', '90/260/540', 'B爬坡慢但Y3反超（540>420）'),
 ('公司确认收入口径', 'GMV×68%（扣率32%）', 'GMV全额', '确认口径不同为两模式本质差异'),
 ('确认收入（Y1/Y2/Y3）', '/'.join(str(x) for x in A_REV), '/'.join(str(x) for x in B_GMV), 'A净收入合计598.4'),
 ('边际贡献率', '17%', '26%', 'A=68-38-8-5；B=100-14-11-3-38-8'),
 ('固定费用（/年）', '24（品牌支持12+派驻12）', '36（团队30+仓固定6）', 'B重资产自营'),
 ('一次性费用（Y1）', '8（准入费）', '6（主体注册）', '计发生年'),
 ('营销费用（Y1/Y2/Y3）', '8/15/21（5%GMV）', '25/26/54（Y1固定后10%GMV）', '—'),
 ('EBIT（Y1/Y2/Y3）', '/'.join(str(x) for x in A_EBIT), '/'.join(str(x) for x in B_EBIT), '—'),
 ('累计EBIT', str(A_EBIT_CUM), str(B_EBIT_CUM), '三年合计'),
 ('NPV@12%', str(A_NPV), str(B_NPV), 'ΣEBIT/(1+12%)^t'),
 ('投资回收期', f'{A_PAYBACK:.1f}月', f'{B_PAYBACK:.1f}月', '累计EBIT转正月内插'),
 ('三年ROI', f'{A_ROI:.1f}%（投入124）', f'{B_ROI:.1f}%（投入219）', '累计EBIT÷非货物性投入'),
 ('首年预算', '40', '67', 'DR-05口径'),
 ('资金占用', '保证金15+应收20（额度）', '最大累计资金需求43.6', '保证金可退不入损益'),
]:
    ws.append(list(row))
autowidth(ws, [26, 40, 40, 40]); wrap_all(ws, 2)

ws = wb.create_sheet('加权评分与推荐结论')
hdr = ['维度', '权重', 'A得分', 'A加权', 'B得分', 'B加权']
ws.append(hdr); style_header(ws, 1, len(hdr))
for d, w, a, b in DIMS:
    ws.append([d, f'{w*100:.0f}%', a, r2(w * a), b, r2(w * b)])
ws.append(['加权总分', '100%', '', A_SCORE_TXT, '', B_SCORE_TXT])
ws.append(['分差与推荐', 'DR-03', '', f'A-B={DIFF_TXT}≥0.3', '', f'推荐模式A渠道商联营；B模式以DR-06切换条款保留（B在控制力与Y3上限540万占优，12个月Gate再评估）'])
autowidth(ws, [40, 8, 11, 18, 11, 60]); wrap_all(ws, 2)

ws = wb.create_sheet('首年预算与资金授权')
hdr = ['项目', '金额（万美元）', '分项/口径', '备注']
ws.append(hdr); style_header(ws, 1, len(hdr))
for row in [
 ('A首年预算合计', 40, '准入费8+品牌支持12+派驻团队12+营销分担8（160×5%）', 'DR-05'),
 ('渠道保证金', 15, '履约保证金（可退）', '资金占用不入损益'),
 ('应收账款周转额度', 20, '净收入Y1 108.8×账期60/365=17.88，上浮取整授权', '额度上限管理'),
 ('总授权（决议项2）', A_AUTH, '40+15+20', f'≈{r2(A_AUTH*FX)}万MXN（汇率{FX}）'),
 ('对照：B首年预算', 67, '注册6+固定36+营销25', '若选B所需预算口径同DR-05'),
]:
    ws.append(list(row))
autowidth(ws, [24, 15, 60, 34]); wrap_all(ws, 2)

ws = wb.create_sheet('风险评估与敏感性')
hdr = ['风险编号', '风险', '分值', '分区', '缓解措施']
ws.append(hdr); style_header(ws, 1, len(hdr))
for r in RISKS:
    ws.append([r[0], r[1], r[2] * r[3], zone(r), r[4]])
ws.append(['否决检查', 'DR-04：无红区（红区线=分值≥16或概率≥4且影响≥4）→两模式均不否决', '', '', ''])
ws.append([])
hdr2 = ['敏感性情景', '假设', 'A Y1 EBIT', 'B Y1 EBIT', '结论']
ws.append(hdr2); style_header(ws, ws.max_row, len(hdr2))
for row in [
 ('S0 基准', '底稿', A_Y1_BASE, B_Y1_BASE, ''),
 ('S1 GMV-20%', 'GMV×0.8', S1_A, S1_B, 'A各情景亏损≤10.24万可控，B建仓亏损基数大→佐证联营先行'),
 ('S2 MXN-10%', '美元GMV×0.9', S2_A, S2_B, ''),
 ('S3 扣率+3pt', '仅A，边际14%', S3_A, '不适用', ''),
 ('止损触发', '连续2季度实际GMV<计划60%→退出/切换评估', '', '', 'A的Y1季度止损线18/22.8/25.2/30万'),
]:
    ws.append(list(row))
autowidth(ws, [14, 44, 8, 8, 52]); wrap_all(ws, 2)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项', '内容']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('口径复算', f'公共口径=附件01（汇率{FX}/成本38%/头程8%/折现12%）；A边际17%×GMV 160/300/420→EBIT -4.8/27/47.4累计69.6；B边际26%×GMV 90/260/540→EBIT -43.6/5.6/50.4累计12.4；NPV {A_NPV}/{B_NPV}；回收期{A_PAYBACK:.1f}/{B_PAYBACK:.1f}月；ROI {A_ROI:.1f}%/{B_ROI:.1f}%；评分{A_SCORE_TXT}/{B_SCORE_TXT}分差{DIFF_TXT}；授权{A_AUTH}万≈{r2(A_AUTH*FX)}万MXN'),
 ('确认收入口径', 'A按GMV×68%确认净收入（扣率32%）；B按GMV全额确认并自担佣金/履约/退货；保证金与应收为资金占用不计损益（DR-02/05）'),
 ('决策规则', 'DR-03分差0.475≥0.3→推荐高分模式A；DR-04无红区不否决；DR-06合同必备控价+切换触发+账期条款；DR-07决议项5条+止损线60%'),
 ('敏感性口径', '四情景按DR-02同公式复算：S1 GMV-20%→A -10.24/B -48.28；S2 MXN-10%→A -7.52/B -45.94；S3扣率+3pt→A -9.6（B不适用）'),
 ('复核链', '渠道战略专员编制→财务复核→渠道战略委员会终审签批（DR-08）；全部数字可由附件01~05按DR-01~08复算'),
 ('审批类型区分', '本题=高不确定新市场进入的「模式二选一」审批，核心为同口径损益对比+评分阈值决策+模式切换条款，与单市场合规预算审批及存量市场低风险增量审批口径不同'),
]:
    ws.append([a, b])
autowidth(ws, [16, 130]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '墨西哥市场进入审批上会材料.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('meeting', MTG), ('fx', FX), ('disc', DISC), ('cogs', COGS), ('inb', INB), ('unit', U),
 ('model_a', OrderedDict([
   ('name', '渠道商联营'), ('gmv', A_GMV), ('gmv_total', r2(sum(A_GMV))), ('q1_ramp', A_Q1),
   ('net_rate', A_SHARE), ('net_rev', A_REV), ('margin', A_MARGIN), ('mc', A_MC),
   ('fixed', A_FIX), ('oneoff', A_ONE), ('ebit', A_EBIT), ('ebit_cum', A_EBIT_CUM),
   ('npv', A_NPV), ('payback_month', A_PAYBACK), ('invest', A_INVEST), ('roi_pct', A_ROI),
   ('budget_y1', A_BUDGET_Y1), ('deposit', A_DEP), ('dso', A_DSO), ('ar_y1', A_AR[0]),
   ('ar_line', A_AR_LINE), ('auth_total', A_AUTH), ('auth_mxn', r2(A_AUTH * FX)),
 ])),
 ('model_b', OrderedDict([
   ('name', '直营'), ('gmv', B_GMV), ('gmv_total', r2(sum(B_GMV))), ('q1_ramp', B_Q1),
   ('margin', B_MARGIN), ('mc', B_MC), ('fixed', B_FIX), ('oneoff', B_ONE),
   ('mkt', B_MKT_Y), ('ebit', B_EBIT), ('ebit_cum', B_EBIT_CUM),
   ('npv', B_NPV), ('payback_month', B_PAYBACK), ('invest', B_INVEST), ('roi_pct', B_ROI),
   ('budget_y1', B_BUDGET_Y1), ('max_cash_need', 43.6),
 ])),
 ('score', OrderedDict([('weights', [d[1] for d in DIMS]),
   ('a_detail', [d[2] for d in DIMS]), ('b_detail', [d[3] for d in DIMS]),
   ('a', A_SCORE), ('b', B_SCORE), ('diff', DIFF), ('threshold', 0.3), ('recommend', 'A渠道商联营')])),
 ('risks', OrderedDict([('n', len(RISKS)), ('values', [r[2] * r[3] for r in RISKS]),
   ('red_line', '>=16 or (p>=4 and i>=4)'), ('red_n', len(RED))])),
 ('sensitivity_y1_ebit', OrderedDict([
   ('s0_base', [A_Y1_BASE, B_Y1_BASE]), ('s1_gmv_-20', [S1_A, S1_B]),
   ('s2_mxn_-10', [S2_A, S2_B]), ('s3_rebate_+3pt', [S3_A, 'n/a'])])),
 ('stoploss', '连续2季度实际GMV<计划60%→退出/切换评估；A的Y1季度止损线18/22.8/25.2/30万'),
 ('switch_trigger', '连续2季度GMV≥100万美元或联营满24个月；切换违约金≤5万美元'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
print('A: EBIT', A_EBIT, 'cum', A_EBIT_CUM, 'NPV', A_NPV, 'payback', A_PAYBACK, 'ROI', A_ROI)
print('B: EBIT', B_EBIT, 'cum', B_EBIT_CUM, 'NPV', B_NPV, 'payback', B_PAYBACK, 'ROI', B_ROI)
print('score A/B/diff', A_SCORE, B_SCORE, DIFF, '| auth', A_AUTH, 'USD =', r2(A_AUTH * FX), 'MXN')
