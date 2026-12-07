#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037494033354532 编写产品需求说明：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby数字化产品中心 OMS订单系统拆合单逻辑改造V2.0 PRD
# 数据窗口=2025-09-01~11-30（近90天），基准日2025-12-01，迭代窗口2026-01-05~02-27
# 自包含：全部规则/数据内联；样式助手复用 tmp/package_template/xlsx_common.py
#
# 关键可复算口径：
#   拆单率 = 51,300 ÷ 285,000 = 18.0%
#   拆单包裹 = 37,500×2 + 9,000×3 + 3,600×4 + 1,200×5.5 = 123,000；增量包裹 = 123,000-51,300 = 71,700
#   增量物流成本 = 71,700 × ¥8.5 = ¥609,450/90天 → 月均 ¥203,150
#   目标拆单率12% → 拆单34,200 → 增量包裹47,880 → 增量成本¥406,980/90天 → 月均¥135,660，降33.2%
#   合单成功率 21,375÷42,750 = 50.0% → 目标70% → 多合8,550单 → 省¥72,675/90天 → 月均¥24,225
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

# ============ 基线数据（附件01） ============
ORDERS = 285000            # 近90天订单总量
SPLIT_ORDERS = 51300       # 拆单订单
SPLIT_RATE = SPLIT_ORDERS / ORDERS                       # 18.0%
DIST = [                   # 拆单订单包裹数分布 (包裹数, 订单数)
    (2, 37500), (3, 9000), (4, 3600), ('5及以上(均值5.5)', 1200)]
SPLIT_PKGS = 37500 * 2 + 9000 * 3 + 3600 * 4 + 1200 * 5.5  # 123,000
EXTRA_PKGS = SPLIT_PKGS - SPLIT_ORDERS                   # 71,700
AVG_PKGS = SPLIT_PKGS / SPLIT_ORDERS                     # 2.397≈2.4
PKG_COST = 8.5                                           # 单包裹平均物流成本(标品)
EXTRA_COST_90 = EXTRA_PKGS * PKG_COST                    # 609,450
EXTRA_COST_MO = EXTRA_COST_90 / 3                        # 203,150
# 拆单可避免性分布（附件01 D-10）
AVOID = [('同区域多仓可合并满足（合并寻源可消除）', 19494, '38.0%'),
         ('主仓满足率≥90%仅差个别SKU（阈值策略可消除）', 12312, '24.0%'),
         ('必须拆单（跨区域/大件生鲜/预售豁免）', 19494, '38.0%')]
assert sum(x[1] for x in AVOID) == SPLIT_ORDERS
# 合单
MERGE_SCENE = 42750        # 同地址同日多单合单场景订单
MERGED = 21375             # 成功合单
MERGE_RATE = MERGED / MERGE_SCENE                        # 50.0%
MERGE_WAIT = 18.2                                        # 平均等待h（窗口24h）
SLA_SHIP = 48                                            # 承诺发货时效h
# 客诉（附件02）
COMPLAINTS = 4286
COMP_TOP = [
    ('CS-T1', '同一订单分包裹到货不齐/多次签收', 1457, '34.0%'),
    ('CS-T2', '合单等待超承诺发货时效', 943, '22.0%'),
    ('CS-T3', '售后/退款状态错乱（包裹退回但订单状态未更新）', 643, '15.0%'),
    ('CS-T4', '物流轨迹割裂/多包裹查件困难', 471, '11.0%'),
    ('CS-T5', '其他履约类问题', 772, '18.0%')]
assert sum(x[2] for x in COMP_TOP) == COMPLAINTS
AFTERSALE = 8592           # 售后工单（≈订单3.0%）
AS_SPLIT = 2180            # 拆单订单售后工单
AS_MERGE = 1030            # 合单组售后工单
AS_STATE = 1290            # 状态错乱工单
# 目标测算
T_SPLIT_RATE = 0.12
T_SPLIT_ORD = int(ORDERS * T_SPLIT_RATE)                 # 34,200
T_EXTRA_PKGS = T_SPLIT_ORD * 2.4 - T_SPLIT_ORD           # 口径=按平均2.4包：82,080-34,200=47,880
T_EXTRA_COST_90 = T_EXTRA_PKGS * PKG_COST                # 406,980
T_EXTRA_COST_MO = T_EXTRA_COST_90 / 3                    # 135,660
COST_DROP = (EXTRA_COST_MO - T_EXTRA_COST_MO) / EXTRA_COST_MO   # 33.2%
T_MERGE_RATE = 0.70
T_MERGED = round(MERGE_SCENE * T_MERGE_RATE)             # 29,925
MERGE_EXTRA = T_MERGED - MERGED                          # 8,550
MERGE_SAVE_90 = MERGE_EXTRA * PKG_COST                   # 72,675
MERGE_SAVE_MO = MERGE_SAVE_90 / 3                        # 24,225
TOTAL_SAVE_MO = (EXTRA_COST_MO - T_EXTRA_COST_MO) + MERGE_SAVE_MO  # 91,715
print('SPLIT_RATE %.4f AVG_PKGS %.3f EXTRA_PKGS %s EXTRA_COST_90 %s MO %s' % (
    SPLIT_RATE, AVG_PKGS, EXTRA_PKGS, EXTRA_COST_90, EXTRA_COST_MO))
print('T: split_ord %s extra_pkgs %s cost90 %s mo %s drop %.4f' % (
    T_SPLIT_ORD, T_EXTRA_PKGS, T_EXTRA_COST_90, T_EXTRA_COST_MO, COST_DROP))
print('MERGE_RATE %.4f T_MERGED %s extra %s save90 %s save_mo %s TOTAL_SAVE_MO %s' % (
    MERGE_RATE, T_MERGED, MERGE_EXTRA, MERGE_SAVE_90, MERGE_SAVE_MO, TOTAL_SAVE_MO))

CUR_RULES = [
    ('R-01', '拆单触发', '订单内任一SKU在单一仓库库存满足率<100%→按仓拆分为多个包裹', '2024-06-01'),
    ('R-02', '拆单上限', '不限制单订单拆出的包裹数（窗口内峰值7包裹/单）', '2024-06-01'),
    ('R-03', '寻源范围', '不允许同区域多仓合并视为一个履约单元，按单仓独立判定', '2024-06-01'),
    ('R-04', '合单规则', '同收货地址+同一自然日内付款的订单→合并发货，固定等待窗口24h', '2024-06-01'),
    ('R-05', '合单释放', '无强制释放兜底：合单组内任一订单未齐→整组等待至24h窗口结束', '2024-06-01'),
    ('R-06', '售后粒度', '拆单订单售后仅支持整单粒度申请/审核/退款，不可按包裹处理', '2024-06-01'),
    ('R-07', '退款方式', '整单实付退款，不支持按包裹维度分摊退款金额', '2024-06-01'),
]
RUN_DATA = [
    ('D-01', '订单总量', '285,000单', '2025-09-01~11-30（近90天口径，月均=合计÷3）'),
    ('D-02', '拆单订单数', '51,300单', '发生过拆单的订单数'),
    ('D-03', '拆单率', '18.0%', '=51,300÷285,000'),
    ('D-04', '拆单包裹总数', '123,000个', '按包裹数分布合计'),
    ('D-05', '拆单订单平均包裹数', '2.4个', '=123,000÷51,300=2.397'),
    ('D-06', '相对单包发货的增量包裹数', '71,700个', '=123,000-51,300'),
    ('D-07', '合单场景订单数', '42,750单', '同收货地址+同日付款多单场景'),
    ('D-08', '成功合单数', '21,375单', '合单成功率=50.0%'),
    ('D-09', '合单平均等待时长', '18.2h', '固定窗口24h内实际均值'),
    ('D-10', '拆单可避免性分布', '可合并寻源38%/满足率阈值24%/必须拆38%', '见sheet3明细'),
]
PKG_DIST = [
    ('2包裹', 37500, '73.1%', 75000),
    ('3包裹', 9000, '17.5%', 27000),
    ('4包裹', 3600, '7.0%', 14400),
    ('5包裹及以上(均值5.5)', 1200, '2.3%', 6600),
]
assert sum(r[1] for r in PKG_DIST) == SPLIT_ORDERS
assert sum(r[3] for r in PKG_DIST) == int(SPLIT_PKGS)

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '现行规则V1.0'
write_title(ws, '棉朵BloomBaby · 附件01 OMS现行拆合单规则V1.0（2024-06-01生效）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '生效日期']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in CUR_RULES:
    ws.append(list(r))
autowidth(ws, [10, 12, 80, 14]); wrap_all(ws, ws.max_row - len(CUR_RULES) + 1)

ws = wb.create_sheet('近90天运行数据')
write_title(ws, '棉朵BloomBaby · 附件01 OMS拆合单运行数据（2025-09-01~11-30，基准日2025-12-01）', 4)
ws.append([])
hdr = ['数据编号', '指标项', '数值', '口径说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RUN_DATA:
    ws.append(list(r))
autowidth(ws, [10, 30, 40, 50]); wrap_all(ws, ws.max_row - len(RUN_DATA) + 1)

ws = wb.create_sheet('拆单分布与可避免性')
write_title(ws, '棉朵BloomBaby · 附件01 拆单订单包裹数分布与可避免性分析', 4)
ws.append([])
hdr = ['包裹数', '订单数', '占拆单订单比', '产生包裹数']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in PKG_DIST:
    ws.append(list(r))
ws.append(['合计', SPLIT_ORDERS, '100%', int(SPLIT_PKGS)])
autowidth(ws, [18, 12, 14, 14]); wrap_all(ws, ws.max_row - len(PKG_DIST) + 1)
ws.append([])
hdr2 = ['可避免性分类', '订单数', '占比', '对应改造策略']
ws.append(hdr2); style_header(ws, ws.max_row, len(hdr2))
for name, n, p in AVOID:
    s = '必须拆单（豁免清单）' if '必须' in name else ('合并寻源（FR-01）' if '同区域' in name else '满足率阈值（FR-02）')
    ws.append([name, n, p, s])
ws.append(['可避免拆单小计', 31806, '62.0%', 'FR-01+FR-02消除后理论拆单率≈6.8%'])
wrap_all(ws, ws.max_row - len(AVOID) - 1)
wb.save(os.path.join(ATT, '附件01_OMS现行拆合单规则与运行数据.xlsx')); print('att01 done')

# ============ 附件02 客诉与售后工单分析 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '履约类客诉分布'
write_title(ws, '棉朵BloomBaby · 附件02 履约类客诉分布（2025-09-01~11-30，合计4,286条）', 5)
ws.append([])
hdr = ['客诉编号', '客诉类型', '工单量(条)', '占比', '口径说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for cid, name, n, p in COMP_TOP:
    ws.append([cid, name, n, p, '占履约类客诉总量比，分母=4,286'])
autowidth(ws, [10, 46, 12, 10, 40]); wrap_all(ws, ws.max_row - len(COMP_TOP) + 1)

ws = wb.create_sheet('售后工单分析')
write_title(ws, '棉朵BloomBaby · 附件02 售后工单分析（2025-09-01~11-30，合计8,592单）', 4)
ws.append([])
hdr = ['工单编号', '工单类型', '工单量(单)', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
as_rows = [
    ('AS-01', '拆单订单售后工单', AS_SPLIT, '占售后工单25.4%；因R-06仅支持整单粒度，部分包裹退货须整单挂起'),
    ('AS-02', '合单组售后工单', AS_MERGE, '合单包裹中部分商品售后时无法按包裹拆分'),
    ('AS-03', '状态错乱工单', AS_STATE, '包裹已退回但订单/退款状态未更新，须人工修正（TOP3客诉直接来源）'),
    ('AS-04', '其他售后工单', AFTERSALE - AS_SPLIT - AS_MERGE - AS_STATE, '与拆合单逻辑无直接关联'),
]
for r in as_rows:
    ws.append(list(r))
assert sum(r[2] for r in as_rows) == AFTERSALE
autowidth(ws, [10, 26, 12, 70]); wrap_all(ws, ws.max_row - len(as_rows) + 1)

ws = wb.create_sheet('口径说明')
ws.append(['说明项', '内容']); style_header(ws, 1, 2)
for a, b in [
    ('客诉口径', '履约类客诉=支付后至签收完成阶段与履约/发货/包裹相关的客诉工单，不含商品质量类；月均=合计÷3≈1,429条'),
    ('售后率', '售后工单8,592单÷订单总量285,000=3.01%≈3.0%'),
    ('TOP3判读', 'TOP1分包裹到货不齐(34.0%)与拆单率/包裹数正相关；TOP2合单等待(22.0%)与固定24h窗口正相关；TOP3状态错乱(15.0%)与R-06/R-07整单粒度正相关'),
]:
    ws.append([a, b])
autowidth(ws, [12, 110]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件02_客诉与售后工单分析.xlsx')); print('att02 done')

# ============ 附件03 物流成本与时效数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '物流成本参数'
write_title(ws, '棉朵BloomBaby · 附件03 物流成本与拆单增量成本测算口径', 4)
ws.append([])
hdr = ['参数编号', '参数项', '数值', '口径说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
cost_rows = [
    ('COST-01', '标品单包裹平均物流成本', '¥8.5/包裹', '三通一达+顺丰混合首重均价（标品，不含大件）'),
    ('COST-02', '拆单增量物流成本', '¥609,450/90天→月均¥203,150', '=增量包裹71,700×¥8.5；月均=合计÷3'),
    ('COST-03', '大件物流成本', '¥35/包裹', '大件/生鲜品类独立履约，不参与合并寻源与增量测算'),
    ('COST-04', '合单单次节省', '≈¥8.5/次', '每成功合单减少1个包裹发货成本'),
    ('SLA-01', '承诺发货时效', '48h', '付款→揽收承诺时效；合单强制释放兜底=距时效2h'),
    ('TIME-01', '分包裹到达时间差中位数', '1.9天', '拆单多包裹跨区域配送到达时间差，TOP1客诉直接原因'),
]
for r in cost_rows:
    ws.append(list(r))
autowidth(ws, [10, 30, 30, 70]); wrap_all(ws, ws.max_row - len(cost_rows) + 1)

ws = wb.create_sheet('分仓时效矩阵')
write_title(ws, '棉朵BloomBaby · 附件03 分仓→区域配送时效矩阵（天，标品）', 6)
ws.append([])
hdr = ['发货仓', '华东', '华南', '华北', '西南', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
    ('华东中心仓(主仓)', 1.2, 2.1, 2.3, 2.8, 'SKU最全，满足率基线92%'),
    ('华南区域仓', 2.2, 1.3, 3.1, 2.6, '区域仓覆盖本区域+邻区'),
    ('华北区域仓', 2.4, 3.2, 1.4, 2.9, ''),
    ('西南区域仓', 2.7, 2.5, 3.0, 1.5, ''),
]:
    ws.append(list(r))
autowidth(ws, [20, 8, 8, 8, 8, 40]); wrap_all(ws, ws.max_row - 4 + 1)

ws = wb.create_sheet('口径说明')
ws.append(['说明项', '内容']); style_header(ws, 1, 2)
for a, b in [
    ('增量成本口径', '增量包裹=拆单包裹总数-拆单订单数（相对理想单包发货）；增量物流成本=增量包裹×标品单包成本¥8.5；大件品类拆单为业务必需不计入可避免拆单'),
    ('区域仓组', '同区域仓组=同城市或同大区可当日调拨的仓集合（华东组/华南组/华北组/西南组），合并寻源仅在组内生效'),
    ('时效口径', '分仓时效为付款→签收自然日均值；合单等待消耗承诺发货时效预算'),
]:
    ws.append([a, b])
autowidth(ws, [14, 110]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件03_物流成本与时效数据.xlsx')); print('att03 done')

# ============ 附件04 PRD编写规范与验收要求 ============
PRD_RULES = [
    ('RD-01', '必备章节完整性', 'PRD须含10个章节：①产品概述与背景②现状与问题分析③目标与KPI④业务规则现状与改造点⑤核心功能需求⑥拆合单规则逻辑⑦接口与系统依赖⑧数据迁移与兼容性⑨验收标准⑩风险与灰度计划；缺任一章节视为不完整', 'PRD模板'),
    ('RD-02', '需求溯源', '每条功能需求须标注来源编号：CUR-=现行规则/运行数据（附件01）、CS-=客诉售后（附件02）、COST-=物流成本（附件03）、OPS-=运营目标（附件04 KPI）、SYS-=系统约束（附件05）；无来源编号的需求不予采纳', '需求清单来源列'),
    ('RD-03', 'KPI量化约束', '四项硬KPI须同时满足：拆单率≤12.0%（基线18.0%）；合单成功率≥70%（基线50.0%）；合单平均等待≤6h（基线18.2h）；月均拆单增量物流成本较基线降≥30%（基线¥203,150）', '附件01/03基线'),
    ('RD-04', '拆单规则约束', '①同区域仓组内多仓可合并为一个虚拟履约单元判定满足度；②主仓满足率≥90%且缺货SKU≤1个→禁止拆单，缺货行走补发/协商退款子流程；③标品单订单包裹上限=2，大件/生鲜/预售豁免上限=3', '附件01规则+附件03仓组'),
    ('RD-05', '合单规则约束', '①合单窗口由固定24h改为付款后6h动态滚动窗口，同收货地址+同收货人命中即合；②距承诺发货时效（48h）前2h未满足合单条件→强制释放单独发货；③预售/定制订单不参与合单', '附件01/03时效'),
    ('RD-06', '售后联动约束', '①拆单订单售后支持按包裹粒度申请/审核/退款；②合单包裹内部分售后→自动拆分包裹状态机，未售后包裹继续履约；③退款按包裹内商品实付金额+分摊运费计算并保留分摊明细', '附件02售后数据'),
    ('RD-07', '验收标准量化', '每条关键功能需求须给可量化验收指标（如拆单率、合单率、等待时长、状态同步时延、分摊误差≤0.01元），定性描述不予验收', '验收标准列'),
    ('RD-08', '灰度与兼容', '灰度计划三阶段：华东试点仓+5%订单2周→30%订单2周→100%；上线前在途订单按rule_version=V1旧规则走完，V2仅对新付款订单生效；回滚条件=拆单率>20%持续3天或合单客诉≥基线2倍或状态错乱工单>50单/天', '附件05灰度方案'),
]
KPI_ROWS = [
    ('KPI-1', '拆单率', '≤12.0%', '基线18.0%；可避免拆单62%理论可至6.8%，考虑执行偏差定≤12%'),
    ('KPI-2', '合单成功率', '≥70%', '基线50.0%'),
    ('KPI-3', '合单平均等待时长', '≤6h', '基线18.2h（固定窗口24h）'),
    ('KPI-4', '月均拆单增量物流成本', '≤¥135,700（较基线降≥30%）', '基线¥203,150/月；12%测算值¥135,660/月，降33.2%'),
    ('KPI-5', '履约类客诉月均量', '≤860条（降≥40%）', '基线≈1,429条/月（4,286÷3）'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'PRD规范'
write_title(ws, '棉朵BloomBaby · 附件04 PRD编写规范与验收要求（RD-01~RD-08，产品中心2025-12-01版）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '判定依据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in PRD_RULES:
    ws.append(list(r))
autowidth(ws, [10, 18, 100, 26]); wrap_all(ws, ws.max_row - len(PRD_RULES) + 1)
ws = wb.create_sheet('运营与评审KPI目标')
write_title(ws, '棉朵BloomBaby · 附件04 运营与评审KPI目标（改造上线后T+90天考核）', 4)
ws.append([])
hdr = ['目标编号', '指标项', '目标值', '基线与口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in KPI_ROWS:
    ws.append(list(r))
autowidth(ws, [10, 26, 30, 70]); wrap_all(ws, ws.max_row - len(KPI_ROWS) + 1)
wb.save(os.path.join(ATT, '附件04_PRD编写规范与验收要求.xlsx')); print('att04 done')

# ============ 附件05 研发资源与系统约束 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '系统依赖与接口约束'
write_title(ws, '棉朵BloomBaby · 附件05 研发资源与系统约束（2025-12-01版）', 4)
ws.append([])
hdr = ['依赖编号', '依赖系统/接口', '约束内容', '影响']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
sys_rows = [
    ('SYS-01', 'WMS寻源/锁库接口', 'QPS上限500；合并寻源判定须在一次寻源调用内返回仓组满足度', 'FR-01/FR-02实时判定'),
    ('SYS-02', '订单中台规则引擎', '拆合单规则以规则版本rule_version管理，V1/V2可并行；切换以付款时间为准', '灰度与回滚'),
    ('SYS-03', '售后系统状态机', '包裹粒度状态同步延迟≤5min；须新增包裹级售后事件', 'FR-06/FR-07'),
    ('SYS-04', '决策日志服务', '每次拆/合决策须记录规则版本+命中条件+耗时，支持7天内回放', 'FR-08可观测'),
    ('SYS-05', '客服工作台', '人工干预入口须有权限控制与操作审计', 'FR-10'),
    ('REL-01', '迭代窗口', '2026-01-05~02-27共8周；后端4人+规则引擎1人+测试2人+UED 0.5人', '排期'),
    ('REL-02', '灰度方案', 'Phase1华东试点仓+5%订单2周→Phase2 30%订单2周→Phase3 100%；双规则并行期日志双写', 'RD-08'),
    ('REL-03', '回滚条件', '拆单率>20%持续3天，或合单相关客诉≥基线2倍，或状态错乱工单>50单/天→回滚V1', 'RD-08'),
]
for r in sys_rows:
    ws.append(list(r))
autowidth(ws, [10, 24, 70, 22]); wrap_all(ws, ws.max_row - len(sys_rows) + 1)
ws = wb.create_sheet('口径说明')
ws.append(['说明项', '内容']); style_header(ws, 1, 2)
for a, b in [
    ('在途兼容', '上线前已生成/在途订单全部按V1旧规则履约完成；V2仅对切换生效点后新付款订单生效；rule_version字段贯穿订单、包裹、售后单据'),
    ('数据迁移', '无历史数据迁移需求；需对规则引擎新增V2规则集与仓组配置表，配置变更走审批'),
]:
    ws.append([a, b])
autowidth(ws, [14, 110]); wrap_all(ws, 2)
wb.save(os.path.join(ATT, '附件05_研发资源与系统约束.xlsx')); print('att05 done')

# ============ deliverable《OMS拆合单逻辑改造V2.0产品需求说明书.xlsx》 ============
FR_ROWS = [
    ('FR-01', '同区域多仓合并寻源：同区域仓组内多仓合并为虚拟履约单元参与库存满足度判定，组内可满足则不拆单', 'CUR-03/COST-02/OPS-01', '分包裹到货不齐34%+拆单率18%', 'P0'),
    ('FR-02', '主仓满足率阈值拆单：主仓满足率≥90%且缺货SKU≤1个→禁止拆单，缺货行走"到货补发/协商退款"子流程', 'CUR-01/COST-02/OPS-01', '满足率阈值可避免24%拆单', 'P0'),
    ('FR-03', '拆单包裹数上限：标品单订单≤2包裹，大件/生鲜/预售豁免≤3；超限订单转人工审核', 'CUR-02/COST-02', '包裹数上限兜底，峰值7包→≤3', 'P0'),
    ('FR-04', '动态合单窗口：固定24h→付款后6h滚动窗口，同收货地址+同收货人命中即合', 'CUR-04/CS-T2/OPS-02', '合单等待超时22%', 'P0'),
    ('FR-05', '合单强制释放：距承诺发货时效（48h）前2h仍未满足合单条件→强制拆出单独发货', 'CUR-05/CS-T2/SLA-01', '合单等待超时22%', 'P0'),
    ('FR-06', '售后包裹粒度状态机：拆单订单售后按包裹申请/审核/退款；合单包裹内部分售后自动拆分，未售后包裹继续履约', 'CUR-06/CS-T3/SYS-03', '状态错乱15%+AS-03工单1,290', 'P0'),
    ('FR-07', '退款按包裹实付分摊：按包裹内商品实付金额+分摊运费退款，分摊误差≤0.01元并保留明细', 'CUR-07/CS-T3', '状态错乱15%', 'P1'),
    ('FR-08', '拆合单决策日志：每次拆/合决策记录规则版本、命中条件、耗时，支持7天内回放审计', 'SYS-04/OPS-04', '灰度可观测与回溯', 'P1'),
    ('FR-09', '履约成本监控看板：拆单率/增量包裹数/增量物流成本/合单成功率日更看板，超阈值告警', 'COST-02/OPS-05', 'KPI跟踪与回滚依据', 'P1'),
    ('FR-10', '人工干预入口：客服可强制合单/提前拆单/豁免上限，全程权限控制与操作审计', 'CS-T4/SYS-05', '长尾异常兜底', 'P2'),
]
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '产品概述'
write_title(w, 'OMS拆合单逻辑改造V2.0产品需求说明书 · 产品概述与背景', 2)
w.append([])
w.append(['章节', '内容']); style_header(w, w.max_row, 2)
for r in [
    ('产品名称', '棉朵BloomBaby OMS订单系统拆合单逻辑改造V2.0（数字化产品中心项目）'),
    ('改造背景', '现行V1.0规则（2024-06-01生效）近90天拆单率18.0%、增量物流成本月均¥203,150；履约类客诉TOP3（分包裹到货34%/合单等待22%/状态错乱15%）均与拆合单逻辑直接相关'),
    ('改造范围', 'OMS拆单策略（合并寻源+满足率阈值+包裹上限）、合单策略（动态窗口+强制释放）、售后联动（包裹粒度状态机+分摊退款）；不含大件/生鲜独立履约链路'),
    ('目标用户', '内部：履约运营、客服、售后处理；外部：棉朵BloomBaby全渠道下单用户'),
    ('基准日/数据窗口', '基准日2025-12-01；基线数据窗口2025-09-01~11-30（近90天，月均=合计÷3）'),
    ('迭代窗口', '2026-01-05~02-27（8周），灰度三阶段上线（附件05 REL-02）'),
    ('版本', 'V1.0 需求评审稿，依据附件04 RD-01~RD-08编写'),
]:
    w.append(list(r))
autowidth(w, [18, 120]); wrap_all(w, 3)

w = wbk.create_sheet('现状与问题分析')
write_title(w, 'OMS V2.0 PRD · 现状与问题分析（基线=附件01/02/03）', 5)
w.append([])
hdr = ['问题域', '基线数值', '问题描述', '根因规则', '来源']
w.append(hdr); style_header(w, w.max_row, len(hdr))
for r in [
    ('拆单过多', '拆单率18.0%（51,300/285,000）；平均2.4包/单；增量包裹71,700', '62%拆单可避免（合并寻源38%+满足率阈值24%），理论可降至6.8%', 'R-01/R-02/R-03', '附件01'),
    ('拆单成本高', '增量物流成本¥609,450/90天→月均¥203,150', '增量包裹×单包成本¥8.5', '附件03 COST-01/02', '附件03'),
    ('合单低效', '成功率50.0%（21,375/42,750）；平均等待18.2h', '固定24h窗口+无强制释放→等待超时客诉943条', 'R-04/R-05', '附件01/02'),
    ('售后割裂', '状态错乱工单1,290；拆单售后2,180', '整单粒度售后无法按包裹处理，TOP3客诉15%', 'R-06/R-07', '附件02'),
]:
    w.append(list(r))
autowidth(w, [14, 44, 60, 16, 10]); wrap_all(w, w.max_row - 4 + 1)

w = wbk.create_sheet('目标与KPI')
write_title(w, 'OMS V2.0 PRD · 目标与KPI（RD-03，上线后T+90天考核）', 5)
w.append([])
hdr = ['目标编号', '指标项', '基线', '目标值', '测算说明']
w.append(hdr); style_header(w, w.max_row, len(hdr))
for r in [
    ('KPI-1', '拆单率', '18.0%', '≤12.0%', '可避免62%理论6.8%，考虑执行偏差与豁免品类定≤12%'),
    ('KPI-2', '合单成功率', '50.0%', '≥70%', '动态窗口+强制释放；测算29,925/42,750'),
    ('KPI-3', '合单平均等待', '18.2h', '≤6h', '窗口6h滚动+距时效2h强制释放'),
    ('KPI-4', '月均拆单增量物流成本', '¥203,150', '≤¥135,700（降≥30%）', '12%→34,200单×1.4增量包×¥8.5=¥406,980/90天→月均¥135,660，降33.2%'),
    ('KPI-5', '履约类客诉月均量', '≈1,429条', '≤860条（降≥40%）', 'TOP3客诉对应FR-01/02/03/04/05/06/07落地后跟踪'),
    ('KPI-6', '月度履约成本节省（参考）', '—', '≈¥91,715/月', '拆单侧67,490+合单侧24,225（8,550×8.5÷3）'),
]:
    w.append(list(r))
autowidth(w, [10, 26, 14, 26, 70]); wrap_all(w, w.max_row - 6 + 1)

w = wbk.create_sheet('核心功能需求')
write_title(w, 'OMS V2.0 PRD · 核心功能需求清单（FR-01~10，RD-02溯源）', 5)
w.append([])
hdr = ['需求编号', '功能需求', '来源编号', '对应痛点/目标', '优先级']
w.append(hdr); style_header(w, w.max_row, len(hdr))
for r in FR_ROWS:
    w.append(list(r))
autowidth(w, [10, 70, 22, 36, 8]); wrap_all(w, w.max_row - len(FR_ROWS) + 1)

w = wbk.create_sheet('拆合单规则逻辑')
write_title(w, 'OMS V2.0 PRD · 拆合单规则逻辑V2.0（RD-04/RD-05决策表）', 5)
w.append([])
hdr = ['规则编号', '规则名称', '判定逻辑（伪代码）', '约束/豁免', '替代旧规则']
w.append(hdr); style_header(w, w.max_row, len(hdr))
for r in [
    ('V2-S1', '合并寻源判定', 'IF 同区域仓组合并库存满足率=100% THEN 不拆单，按组内仓拆分为组内子任务但同一包裹发货', '仅同区域仓组内生效（华东/华南/华北/西南组）', 'R-03'),
    ('V2-S2', '满足率阈值', 'IF 主仓满足率≥90% AND 缺货SKU数≤1 THEN 禁止拆单→缺货行转补发/协商退款子流程', '缺货行须用户确认或自动补发SLA 72h', 'R-01'),
    ('V2-S3', '包裹上限', '标品单订单包裹数≤2；超限订单转人工审核合并行', '大件/生鲜/预售豁免≤3', 'R-02'),
    ('V2-M1', '动态合单窗口', '付款后6h滚动窗口内，同收货地址+同收货人订单命中即合', '预售/定制订单不参与合单', 'R-04'),
    ('V2-M2', '强制释放', '距承诺发货时效（48h）前2h合单组仍未齐→强制拆出单独发货', '释放后不得再合', 'R-05'),
    ('V2-A1', '售后粒度', '售后申请/审核/退款均以包裹为单位；合单包裹部分售后自动拆分状态机', '未售后包裹继续履约不挂起', 'R-06'),
    ('V2-A2', '退款分摊', '退款=包裹内商品实付金额+按金额比例分摊运费，误差≤0.01元', '分摊明细落库可查', 'R-07'),
]:
    w.append(list(r))
autowidth(w, [10, 16, 70, 40, 10]); wrap_all(w, w.max_row - 7 + 1)

w = wbk.create_sheet('接口与系统依赖')
write_title(w, 'OMS V2.0 PRD · 接口与系统依赖（附件05）', 4)
w.append([])
hdr = ['依赖编号', '依赖系统/接口', '改造点', '约束']
w.append(hdr); style_header(w, w.max_row, len(hdr))
for r in [
    ('SYS-01', 'WMS寻源/锁库接口', '新增仓组满足度聚合返回', 'QPS≤500，一次调用返回'),
    ('SYS-02', '订单中台规则引擎', 'V1/V2规则版本并行，按付款时间路由', 'rule_version贯穿订单/包裹/售后'),
    ('SYS-03', '售后系统状态机', '新增包裹级售后事件与状态同步', '同步延迟≤5min'),
    ('SYS-04', '决策日志服务', '拆/合决策全量记录+回放', '保留≥7天'),
    ('SYS-05', '客服工作台', '人工干预入口+权限+审计', '操作留痕可审计'),
]:
    w.append(list(r))
autowidth(w, [10, 22, 46, 44]); wrap_all(w, w.max_row - 5 + 1)

w = wbk.create_sheet('数据迁移与兼容')
write_title(w, 'OMS V2.0 PRD · 数据迁移与兼容性（RD-08）', 2)
w.append([])
w.append(['项目', '内容']); style_header(w, w.max_row, 2)
for r in [
    ('在途订单兼容', '上线前已生成/在途订单按V1旧规则履约完成；V2仅对切换点后新付款订单生效'),
    ('数据迁移', '无历史数据迁移；新增V2规则集与仓组配置表，配置变更走审批'),
    ('并行期', '双规则并行期决策日志双写；看板按rule_version分维度统计'),
]:
    w.append(list(r))
autowidth(w, [18, 110]); wrap_all(w, 3)

w = wbk.create_sheet('验收标准')
write_title(w, 'OMS V2.0 PRD · 验收标准（RD-07量化）', 4)
w.append([])
hdr = ['需求编号', '验收指标', '量化标准', '测试方法']
w.append(hdr); style_header(w, w.max_row, len(hdr))
for r in [
    ('FR-01', '合并寻源命中', '仿真回放近90天订单：可避免拆单消除≥90%；理论拆单率≤8%', '历史订单回放'),
    ('FR-02', '满足率阈值', '满足率≥90%且缺货SKU≤1的订单拆单数=0；缺货行补发SLA≤72h', '用例集+回放'),
    ('FR-03', '包裹上限', '标品订单包裹数>2占比=0（豁免品类≤3）', '生产抽检+日志'),
    ('FR-04', '合单成功率/等待', '合单成功率≥70%；平均等待≤6h', '灰度期对比组'),
    ('FR-05', '强制释放', '合单组发货超承诺时效率=0；释放时点在时效-2h±5min', '日志审计'),
    ('FR-06', '包裹粒度售后', '包裹级售后工单处理正确率100%；状态同步延迟≤5min', '端到端用例'),
    ('FR-07', '退款分摊', '分摊误差≤0.01元/单；明细可查率100%', '抽样复核'),
    ('FR-08/09', '决策日志/看板', '决策记录覆盖率100%；看板日更及时率≥99%', '日志+看板核对'),
    ('整体', 'KPI验收', '灰度100%后T+90天：拆单率≤12%、合单≥70%、等待≤6h、月均增量成本≤¥135,700', '生产数据考核'),
]:
    w.append(list(r))
autowidth(w, [10, 22, 60, 20]); wrap_all(w, w.max_row - 9 + 1)

w = wbk.create_sheet('风险与灰度计划')
write_title(w, 'OMS V2.0 PRD · 风险与灰度计划（RD-08）', 4)
w.append([])
hdr = ['风险/阶段', '内容', '应对/条件', '责任方']
w.append(hdr); style_header(w, w.max_row, len(hdr))
for r in [
    ('Phase1灰度', '华东试点仓+5%订单，2周', '看板日更监控；异常回滚V1', '产品+研发'),
    ('Phase2灰度', '30%订单，2周', '对比组验证KPI趋势', '产品+运营'),
    ('Phase3全量', '100%订单', 'T+90天KPI考核', '产品中心'),
    ('回滚条件', '拆单率>20%持续3天／合单客诉≥基线2倍／状态错乱工单>50单/天', '任一触发→切回V1并复盘', '研发值班'),
    ('风险-寻源性能', '合并寻源增加WMS调用复杂度', 'QPS≤500压测+缓存仓组映射', 'WMS侧'),
    ('风险-合单释放', '强制释放可能降低合单率', '释放阈值2h经仿真标定；看板跟踪', '产品'),
    ('风险-售后状态机', '包裹级状态机改造跨系统联调周期长', 'SYS-03提前联调；并行期双写对账', '售后系统'),
    ('版本记录', 'V1.0需求评审稿2025-12-01', '—', '—'),
]:
    w.append(list(r))
autowidth(w, [18, 56, 44, 12]); wrap_all(w, w.max_row - 8 + 1)
wbk.save(os.path.join(DEL, 'OMS拆合单逻辑改造V2.0产品需求说明书.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    window='2025-09-01~11-30（近90天，月均=÷3）', base_date='2025-12-01',
    orders=ORDERS, split_orders=SPLIT_ORDERS, split_rate=round(SPLIT_RATE * 100, 2),
    pkg_dist=PKG_DIST, split_pkgs=int(SPLIT_PKGS), avg_pkgs=round(AVG_PKGS, 3),
    extra_pkgs=int(EXTRA_PKGS), pkg_cost=PKG_COST,
    extra_cost_90=EXTRA_COST_90, extra_cost_mo=EXTRA_COST_MO,
    avoidable={'合并寻源': 19494, '满足率阈值': 12312, '必须拆': 19494, '可避免占比': '62.0%', '理论拆单率': '6.8%'},
    merge_scene=MERGE_SCENE, merged=MERGED, merge_rate=round(MERGE_RATE * 100, 2),
    merge_wait_h=MERGE_WAIT, sla_ship_h=SLA_SHIP,
    complaints=COMPLAINTS, complaints_mo=round(COMPLAINTS / 3, 1),
    comp_top=COMP_TOP, aftersale=AFTERSALE, as_split=AS_SPLIT, as_merge=AS_MERGE, as_state=AS_STATE,
    target=dict(split_rate=T_SPLIT_RATE, split_orders=T_SPLIT_ORD, extra_pkgs=T_EXTRA_PKGS,
                extra_cost_90=T_EXTRA_COST_90, extra_cost_mo=T_EXTRA_COST_MO,
                cost_drop_pct=round(COST_DROP * 100, 1),
                merge_rate=T_MERGE_RATE, merged=T_MERGED, merge_extra=MERGE_EXTRA,
                merge_save_90=MERGE_SAVE_90, merge_save_mo=MERGE_SAVE_MO,
                total_save_mo=TOTAL_SAVE_MO, kpi5_complaints_mo=860),
    formulas=dict(
        split_rate='51300/285000=18.0%',
        extra_pkgs='37500*2+9000*3+3600*4+1200*5.5-51300=71700',
        extra_cost_mo='71700*8.5/3=203150',
        t_cost_mo='285000*0.12*1.4*8.5/3=135660',
        cost_drop='(203150-135660)/203150=33.2%',
        merge_save_mo='(42750*0.7-21375)*8.5/3=24225'),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
