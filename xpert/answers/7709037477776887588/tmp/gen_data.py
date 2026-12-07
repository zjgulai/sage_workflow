#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037477776887588 提交商品下架审批（P1 meta_hit=true，meta借自7705057634844118847）：
# 生成5份附件 + deliverable《监管责令召回级商品下架审批单》+ stats.json
# 场景：棉朵BloomBaby品质与合规部——2025-12-12 14:00收到总局责令召回通知RM-2025-1212
# （BB-Soothe硅胶安抚奶嘴亚硝胺迁移超GB 28482限值2.1倍，一级安全缺陷；48h召回计划/72h全渠道下架），
# 同步EU RAPEX通报A12/03456/25（Amazon EU已售N2批次）。18:00提交审批单DA-2025-1212-01上三级审批链。
# 受影响批次4个（SIL-2516领料映射）：10,800件=在库2,450+在途650+已售7,700；排除2批（SIL-2510/2519合格）。
# 自包含：批次/库存/已售/证据/审批链全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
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

# ============ 时间口径 ============
NOTICE_RECV = dt.datetime(2025, 12, 12, 14, 0)   # 收到总局责令通知
PLAN_DUE = NOTICE_RECV + dt.timedelta(hours=48)        # 召回计划截止 12-14 14:00
DELIST_DUE = NOTICE_RECV + dt.timedelta(hours=72)      # 全渠道下架截止 12-15 14:00
SUBMIT = dt.datetime(2025, 12, 12, 18, 0)              # 审批单提交
L1_SIGNED = dt.datetime(2025, 12, 12, 21, 40)          # L1实际签署
L1_LIMIT = SUBMIT + dt.timedelta(hours=4)              # 22:00
L2_LIMIT = L1_SIGNED + dt.timedelta(hours=6)           # 12-13 03:40
L3_LIMIT = L2_LIMIT + dt.timedelta(hours=6)            # 12-13 09:40
L3_PLAN = SUBMIT + dt.timedelta(hours=16)              # 终审计划 ≤12-13 10:00
EVI_DUE = dt.datetime(2025, 12, 13, 12, 0)             # 补证截止
DOM_DDL = dt.datetime(2025, 12, 13, 12, 0)             # 国内渠道下架目标
XBD_DDL = dt.datetime(2025, 12, 14, 6, 0)              # 跨境渠道下架目标
ALL_DDL = dt.datetime(2025, 12, 14, 12, 0)             # 全渠道复核目标
BUFFER_PLAN_H = (PLAN_DUE - L3_PLAN).total_seconds() / 3600   # 48h缓冲=28h
BUFFER_DEL_H = (DELIST_DUE - ALL_DDL).total_seconds() / 3600  # 72h缓冲=26h
print('48h计划截止=%s 72h下架截止=%s 终审计划=%s 缓冲=%.0fh/%.0fh'
      % (PLAN_DUE, DELIST_DUE, L3_PLAN, BUFFER_PLAN_H, BUFFER_DEL_H))

# ============ 附件02 原料批次追溯映射 ============
# (原料批次, 到货日, 供应商, 复测亚硝胺mg/kg, 限值, 结论, 处置)
SIL = [
 ('SIL-2510', '2025-08-05', '信合硅胶SUP-S', 0.006, 0.01, '合格', '批次排除，维持在售'),
 ('SIL-2516', '2025-08-12', '信合硅胶SUP-S', 0.021, 0.01, '不合格（超2.1倍）', '受影响原料，全部领用批次召回'),
 ('SIL-2519', '2025-09-28', '信合硅胶SUP-S', 0.008, 0.01, '合格', '批次排除，维持在售'),
]
# (生产批次, SKU, 款式, 生产窗口, 领用原料批次, 生产量, 受影响)
BATCHES = [
 ('PB-20250820-N1', 'BB-Soothe-N1', '0-6月标准款', '2025-08-18~08-20', 'SIL-2516', 2400, True),
 ('PB-20250910-N1', 'BB-Soothe-N1', '0-6月标准款', '2025-09-08~09-10', 'SIL-2516', 2600, True),
 ('PB-20250922-N2', 'BB-Soothe-N2', '6-18月款', '2025-09-20~09-22', 'SIL-2516', 3000, True),
 ('PB-20251015-N2', 'BB-Soothe-N2', '6-18月款', '2025-10-13~10-15', 'SIL-2516', 2800, True),
 ('PB-20251005-N1', 'BB-Soothe-N1', '0-6月标准款', '2025-10-03~10-05', 'SIL-2510', 2200, False),
 ('PB-20251102-N3', 'BB-Soothe-N3', '夜光款', '2025-10-31~11-02', 'SIL-2519', 2000, False),
]
AFF = [b for b in BATCHES if b[6]]
EXC = [b for b in BATCHES if not b[6]]
prod_aff = sum(b[5] for b in AFF)
print('受影响批次%d个 生产量合计%d；排除%d个' % (len(AFF), prod_aff, len(EXC)))

# ============ 附件03 在库与在途明细（批次×仓） ============
# 在库: (批次, 仓, 数量) — 含排除批次（快照全量，审批单标记排除）
WH = ['杭州保税仓', '东莞保税仓', '京东仓', 'FBA美西', 'FBA欧洲']
ONHAND = [
 ('PB-20250820-N1', '杭州保税仓', 180), ('PB-20250820-N1', '东莞保税仓', 120),
 ('PB-20250910-N1', '杭州保税仓', 260), ('PB-20250910-N1', '东莞保税仓', 140),
 ('PB-20250910-N1', '京东仓', 200),
 ('PB-20250922-N2', '杭州保税仓', 150), ('PB-20250922-N2', 'FBA美西', 380),
 ('PB-20250922-N2', 'FBA欧洲', 420),
 ('PB-20251015-N2', '杭州保税仓', 180), ('PB-20251015-N2', '东莞保税仓', 120),
 ('PB-20251015-N2', 'FBA美西', 300),
 ('PB-20251005-N1', '杭州保税仓', 220), ('PB-20251005-N1', '京东仓', 160),
 ('PB-20251102-N3', '东莞保税仓', 150), ('PB-20251102-N3', 'FBA美西', 100),
]
# 在途: (批次, 线路, 仓/去向, 数量, ETA)
INTRANSIT = [
 ('PB-20250910-N1', '海运', 'FBA美西', 150, '2025-12-20'),
 ('PB-20250922-N2', '空运', 'FBA欧洲', 200, '2025-12-16'),
 ('PB-20251015-N2', '干线配送', '京东仓', 120, '2025-12-13'),
 ('PB-20251015-N2', '海运', 'FBA美西', 180, '2025-12-22'),
 ('PB-20251102-N3', '陆运', '杭州保税仓', 90, '2025-12-14'),
]
aff_ids = {b[0] for b in AFF}
onh_aff = [r for r in ONHAND if r[0] in aff_ids]
itr_aff = [r for r in INTRANSIT if r[0] in aff_ids]
onh_by_wh = {w: sum(q for _, w2, q in onh_aff if w2 == w) for w in WH}
itr_by_dest = {}
for _, route, dest, q, eta in itr_aff:
    itr_by_dest[dest] = itr_by_dest.get(dest, 0) + q
onh_aff_total = sum(q for _, _, q in onh_aff)
itr_aff_total = sum(q for _, _, _, q, _ in itr_aff)
onh_exc_total = sum(q for b, _, q in ONHAND if b not in aff_ids)
itr_exc_total = sum(q for b, _, _, q, _ in INTRANSIT if b not in aff_ids)
print('在库：受影响%d（%s）；在途：受影响%d（%s）；排除批次在库%d/在途%d'
      % (onh_aff_total, onh_by_wh, itr_aff_total, itr_by_dest, onh_exc_total, itr_exc_total))

# ============ 附件04 已售与渠道台账 ============
CHANNELS = ['天猫旗舰', '京东自营', '拼多多旗舰', 'Amazon US', 'Amazon EU', 'TikTok Shop US', '线下母婴店分销']
# 已售: (批次, 渠道, 件数)
SOLD = [
 ('PB-20250820-N1', '天猫旗舰', 500), ('PB-20250820-N1', '京东自营', 400),
 ('PB-20250820-N1', '拼多多旗舰', 300), ('PB-20250820-N1', 'Amazon US', 400),
 ('PB-20250820-N1', 'Amazon EU', 300), ('PB-20250820-N1', '线下母婴店分销', 200),
 ('PB-20250910-N1', '天猫旗舰', 700), ('PB-20250910-N1', '京东自营', 500),
 ('PB-20250910-N1', '拼多多旗舰', 200), ('PB-20250910-N1', 'Amazon US', 300),
 ('PB-20250910-N1', 'TikTok Shop US', 150),
 ('PB-20250922-N2', '天猫旗舰', 600), ('PB-20250922-N2', '京东自营', 400),
 ('PB-20250922-N2', 'Amazon US', 400), ('PB-20250922-N2', 'Amazon EU', 400),
 ('PB-20250922-N2', 'TikTok Shop US', 50),
 ('PB-20251015-N2', '天猫旗舰', 500), ('PB-20251015-N2', '京东自营', 400),
 ('PB-20251015-N2', '拼多多旗舰', 300), ('PB-20251015-N2', 'Amazon US', 300),
 ('PB-20251015-N2', 'Amazon EU', 200), ('PB-20251015-N2', 'TikTok Shop US', 200),
 ('PB-20251005-N1', '天猫旗舰', 400), ('PB-20251005-N1', '京东自营', 300),
 ('PB-20251005-N1', '拼多多旗舰', 150), ('PB-20251005-N1', '线下母婴店分销', 100),
 ('PB-20251102-N3', 'Amazon EU', 350), ('PB-20251102-N3', 'TikTok Shop US', 100),
]
sold_aff = [r for r in SOLD if r[0] in aff_ids]
sold_by_ch = {c: sum(q for _, c2, q in sold_aff if c2 == c) for c in CHANNELS}
sold_aff_total = sum(q for _, _, q in sold_aff)
sold_exc_total = sum(q for b, _, q in SOLD if b not in aff_ids)
# 勾稽：每批 生产量 = 在库+在途+已售
for b in AFF:
    bid, prod = b[0], b[5]
    o = sum(q for bb, _, q in ONHAND if bb == bid)
    i = sum(q for bb, _, _, q, _ in INTRANSIT if bb == bid)
    s = sum(q for bb, _, q in SOLD if bb == bid)
    assert o + i + s == prod, f'{bid} {o}+{i}+{s}!={prod}'
exposure = onh_aff_total + itr_aff_total + sold_aff_total
assert exposure == prod_aff
print('已售：受影响%d（%s）排除%d；暴露合计%d' % (sold_aff_total, sold_by_ch, sold_exc_total, exposure))

# ============ 附件05 证据材料清单口径（12项） ============
# (编号, 材料名, 提供方, 对应附件, 状态, 补齐截止, 备注)
EVID = [
 ('E-01', '监管责令通知原件扫描（RM-2025-1212）', '品质与合规部', '附件01', '已齐', '—', '2025-12-12 14:00签收'),
 ('E-02', 'EU RAPEX通报摘要（A12/03456/25）', '海外运营专员', '附件01', '已齐', '—', '覆盖Amazon EU已售N2批次'),
 ('E-03', '第三方复测报告（SGS-2025-128893）', '品控经理', '附件01', '已齐', '—', '亚硝胺0.021mg/kg vs 限值0.01'),
 ('E-04', '原料出厂检验与供应协议（SUP-S）', '供应链专员', '附件02', '已齐', '—', '含SIL批次出厂检验值'),
 ('E-05', '批次追溯映射表（SIL→生产批次）', '商品安全专员', '附件02', '已齐', '—', 'ERP领料记录导出'),
 ('E-06', '在库库存快照（分仓）', '仓储运营', '附件03', '已齐', '—', '基准2025-12-12 12:00'),
 ('E-07', '在途库存明细', '物流专员', '附件03', '已齐', '—', '含ETA与线路'),
 ('E-08', '已售台账（分渠道）', '渠道运营专员', '附件04', '已齐', '—', 'SKU×渠道已售'),
 ('E-09', '投诉与不良事件汇总（23件）', '客服运营', '附件01', '已齐', '—', '异味发粘18+疑似不良事件5，均已回访'),
 ('E-10', '召回处置方案终稿（退供/销毁/通知SOP）', '商品安全专员', '附件05', '待补', '2025-12-13 12:00', '法务会签中，初稿已完成'),
 ('E-11', '对外公告与客服话术终稿', '品牌公关+客服', '附件05', '待补', '2025-12-13 12:00', '草稿待法务审定'),
 ('E-12', '财务影响测算', '财务分析师', '附件05', '已齐', '—', '召回成本89.31万元'),
]
ev_ok = sum(1 for e in EVID if e[4] == '已齐')
ev_pend = [e[0] for e in EVID if e[4] == '待补']
print('证据材料%d项：已齐%d 待补%d %s' % (len(EVID), ev_ok, len(ev_pend), ev_pend))

# ============ 审批链 ============
CHAIN = [
 ('L1', '品质与合规部负责人', '初审：证据完整性+下架范围准确性+紧急程度复核', '提交后4h',
  L1_LIMIT, '已通过（签署%s，用时3h40m）' % L1_SIGNED.strftime('%Y-%m-%d %H:%M'), '商品安全高级主管'),
 ('L2', '法务与风险管理部负责人', '复核：监管义务与召回计划合规性+对外公告口径+供应商合同追偿', 'L1通过后6h',
  L2_LIMIT, '在途（限至%s）' % L2_LIMIT.strftime('%Y-%m-%d %H:%M'), '法务副总监'),
 ('L3', '召回委员会（召集人总经理；成员供应链VP/客服VP/财务总监）',
  '终审：批准执行+召回预算授权+公告发布与豁免裁决', 'L2通过后6h',
  L3_LIMIT, '待审（限至%s）' % L3_LIMIT.strftime('%Y-%m-%d %H:%M'), '轮值委员多数决'),
]

# ============ 财务测算 ============
COST_UNIT, REFUND = 38, 89
cost_rows = [
 ('在库封存销毁', onh_aff_total, COST_UNIT, onh_aff_total * COST_UNIT, '2,450件×¥38成本价，销毁含处置费'),
 ('在途拦截货值', itr_aff_total, COST_UNIT, itr_aff_total * COST_UNIT, '650件×¥38货值，到仓隔离退供'),
 ('已售退款补偿', sold_aff_total, REFUND, sold_aff_total * REFUND, '7,700件×¥89（¥79退款+¥10优惠券）'),
 ('检测与公告费用', '—', '—', 50000, 'SGS加测+公告发布+媒体监测'),
 ('逆向物流预估', '—', '—', 40000, '客户退回+FBA移除+销毁运输'),
]
cost_total = sum(r[3] for r in cost_rows)
print('财务影响合计=%d' % cost_total)

# ============ 附件01 监管通报与检测证据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监管通报摘要'
write_title(ws, '棉朵BloomBaby · 附件01 监管通报与检测证据（签收2025-12-12 14:00；E-01/E-02/E-03/E-09）', 4)
ws.append([])
hdr = ['通报/证据项', '关键字段', '内容', '对审批的影响']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for a, b, c, d in [
 ['总局责令召回通知', '文号/签发', 'RM-2025-1212；国家市场监督管理总局缺陷产品管理中心，2025-12-12签发，同日14:00签收', '触发监管责令召回级下架审批（AP-01）'],
 ['总局责令召回通知', '产品/原因', 'BB-Soothe硅胶安抚奶嘴N1/N2款；硅胶部件N-亚硝基化合物迁移量超标，一级安全缺陷（摄入型化学风险）', '缺陷等级=一级 → AP-02判定P0-特急'],
 ['总局责令召回通知', '责令事项', '①48h内提交召回计划与下架审批（至2025-12-14 14:00）；②72h内完成全渠道下架（至2025-12-15 14:00）；③每日17:00进展报告；④通知已售消费者并安排退回补偿', '监管时限=审批与执行硬约束（AP-06）'],
 ['EU RAPEX通报', '编号/覆盖', 'A12/03456/25，通报国德国，风险类别化学风险，措施责令停售+召回；覆盖Amazon EU已售的N2批次（PB-20250922-N2/PB-20251015-N2）', '双法域并集处理（AP-07），EU按GPSR回复'],
 ['SGS复测报告', '报告号/结论', 'SGS-2025-128893（2025-12-11）：SIL-2516成品抽验亚硝胺迁移0.021mg/kg vs GB 28482-2012/EN 12868限值0.01mg/kg；SIL-2510=0.006、SIL-2519=0.008合格；成品PB-20250922-N2加测0.019不合格', '不合格原料批次=SIL-2516，排除批次有复测依据'],
 ['投诉与不良事件', '汇总口径', '累计23件：异味/硅胶发粘反馈18件；疑似不良事件5件（N1批3件、N2批2件，均已回访核查、无住院就医记录）', '纳入E-09证据材料，支持一级缺陷定性'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [18, 14, 88, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('检测报告摘要')
ws2.append(['检项', '对象', '检测值', '限值', '结论', '检测机构/日期'])
style_header(ws2, 1, 6)
for r in [
 ['N-亚硝基化合物迁移量', '原料批次SIL-2516', '0.021mg/kg', '0.01mg/kg（GB 28482-2012/EN 12868）', '不合格（超2.1倍）', 'SGS / 2025-12-11'],
 ['N-亚硝基化合物迁移量', '原料批次SIL-2510', '0.006mg/kg', '0.01mg/kg', '合格', 'SGS / 2025-12-11'],
 ['N-亚硝基化合物迁移量', '原料批次SIL-2519', '0.008mg/kg', '0.01mg/kg', '合格', 'SGS / 2025-12-11'],
 ['N-亚硝基化合物迁移量', '成品抽验PB-20250922-N2', '0.019mg/kg', '0.01mg/kg', '不合格', 'SGS / 2025-12-11'],
 ['出厂检验（历史）', 'SIL-2510/SIL-2516/SIL-2519', '0.005/未检出项漏检/0.007mg/kg', '0.01mg/kg', 'SIL-2516出厂检验漏检亚硝胺项', 'SUP-S出厂检验 / 到货日'],
]:
    ws2.append(list(r))
autowidth(ws2, [24, 26, 26, 34, 26, 26]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('投诉与不良事件汇总')
ws3.append(['类别', '件数', '涉及批次', '核查结论'])
style_header(ws3, 1, 4)
for r in [
 ['异味/硅胶发粘反馈', 18, 'N1/N2各批次', '与亚硝胺迁移异味特征一致，支持缺陷定性'],
 ['疑似不良事件（皮疹/胃肠不适自述）', 5, 'N1批3件/N2批2件', '均已回访核查，无住院就医记录；按一级安全事件口径纳入证据'],
 ['合计', 23, '—', '全部闭环回访，无新增在途投诉'],
]:
    ws3.append(list(r))
autowidth(ws3, [30, 10, 22, 60]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_监管通报与检测证据.xlsx')); print('att01 done')

# ============ 附件02 原料批次追溯映射 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SIL原料批次台账'
write_title(ws, '棉朵BloomBaby · 附件02 原料批次追溯映射（E-04/E-05；领料映射判定受影响批次）', 7)
ws.append([])
hdr = ['原料批次', '到货日', '供应商', '复测亚硝胺(mg/kg)', '限值(mg/kg)', '复测结论', '处置口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in SIL:
    ws.append(list(r))
autowidth(ws, [12, 12, 16, 18, 14, 20, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('生产批次领料映射')
write_title(ws2, '生产批次×原料领料映射（ERP领料记录；受影响=领用SIL-2516）', 7)
ws2.append([])
hdr = ['生产批次', 'SKU', '款式', '生产窗口', '领用原料批次', '生产量(件)', '受影响判定']
ws2.append(hdr); style_header(ws2, ws.max_row, len(hdr))
for b in BATCHES:
    ws2.append([b[0], b[1], b[2], b[3], b[4], b[5], '受影响' if b[6] else '排除（原料复测合格）'])
ws2.append(['合计', '', '', '', '受影响4批', prod_aff, '暴露合计=生产量10,800'])
autowidth(ws2, [16, 14, 14, 20, 14, 12, 22]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('BOM适用与排除边界')
ws3.append(['口径项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('原料适用', 'SIL-2xxx硅胶仅用于BB-Soothe安抚奶嘴系列奶嘴/咬胶部件；N3夜光款硅胶配方同系列但领用独立批次SIL-2519'),
 ('受影响判定', '以ERP领料记录为准：领用SIL-2516的4个生产批次全部受影响，与生产日期无关'),
 ('排除边界', 'PB-20251005-N1（SIL-2510复测0.006合格）与PB-20251102-N3（SIL-2519复测0.008合格）不复召，维持在售'),
 ('公告边界', '对外公告须声明：仅SIL-2516相关批次召回，同系列其他批次经SGS复测合格，防止同系列恐慌性退货'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_原料批次追溯映射.xlsx')); print('att02 done')

# ============ 附件03 在库与在途库存明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在库明细（批次×仓）'
write_title(ws, '棉朵BloomBaby · 附件03 在库与在途库存明细（基准2025-12-12 12:00；E-06/E-07）', 5)
ws.append([])
hdr = ['生产批次', 'SKU', '仓库', '在库数量(件)', '受影响标记']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
sku_map = {b[0]: b[1] for b in BATCHES}
for b, w, q in ONHAND:
    ws.append([b, sku_map[b], w, q, '受影响' if b in aff_ids else '排除批次（不冻结）'])
ws.append(['受影响小计', '', '', onh_aff_total, ''])
ws.append(['排除批次小计', '', '', onh_exc_total, ''])
autowidth(ws, [16, 14, 14, 14, 20]); wrap_all(ws, 4)

ws2 = wb.create_sheet('在途明细')
write_title(ws2, '在途库存明细（到仓一律隔离不上架）', 6)
ws2.append([])
hdr = ['生产批次', '线路', '去向仓/渠道', '在途数量(件)', 'ETA', '受影响标记']
ws2.append(hdr); style_header(ws2, ws.max_row, len(hdr))
for b, route, dest, q, eta in INTRANSIT:
    ws2.append([b, route, dest, q, eta, '受影响' if b in aff_ids else '排除批次'])
ws2.append(['受影响小计', '', '', itr_aff_total, '', ''])
ws2.append(['排除批次小计', '', '', itr_exc_total, '', ''])
autowidth(ws2, [16, 12, 16, 14, 12, 18]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('分仓合计（受影响）')
ws3.append(['仓库/去向', '在库(件)', '在途(件)', '处置'])
style_header(ws3, 1, 4)
for w in WH:
    ws3.append([w, onh_by_wh[w], itr_by_dest.get(w, 0),
                '冻结封存待销毁' if w != '京东仓' or True else ''])
ws3.append(['合计', onh_aff_total, itr_aff_total, '在库2,450冻结+在途650隔离'])
autowidth(ws3, [14, 12, 12, 30]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_在库与在途库存明细.xlsx')); print('att03 done')

# ============ 附件04 已售与渠道台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '已售明细（批次×渠道）'
write_title(ws, '棉朵BloomBaby · 附件04 已售与渠道台账（截至2025-12-12 12:00；E-08；退款口径¥89/件）', 4)
ws.append([])
hdr = ['生产批次', '渠道', '已售(件)', '受影响标记']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for b, c, q in SOLD:
    ws.append([b, c, q, '受影响' if b in aff_ids else '排除批次（正常销售）'])
ws.append(['受影响小计', '', sold_aff_total, ''])
ws.append(['排除批次小计', '', sold_exc_total, ''])
autowidth(ws, [16, 18, 12, 22]); wrap_all(ws, 4)

ws2 = wb.create_sheet('分渠道合计与在售清单')
write_title(ws2, '分渠道已售合计（受影响4批）+在售渠道清单', 5)
ws2.append([])
hdr = ['渠道', '法域', '受影响已售(件)', '当前在售状态', '下架动作口径']
ws2.append(hdr); style_header(ws2, ws.max_row, len(hdr))
ch_meta = {
 '天猫旗舰': ('CN', '在售', '后台下架+退款通道+站内信/短信通知'),
 '京东自营': ('CN', '在售', '自营采销下架+客服外呼'),
 '拼多多旗舰': ('CN', '在售', '后台下架+平台报备'),
 'Amazon US': ('US', '在售', 'ASIN级停售+库存冻结+buyer-seller消息'),
 'Amazon EU': ('EU', '在售', 'ASIN级停售+GPSR/RAPEX回复+退款'),
 'TikTok Shop US': ('US', '在售', '商品封禁+达人直播撤品+邮件通知'),
 '线下母婴店分销': ('CN', '在售', '经销商下架通知+到店召回海报'),
}
for c in CHANNELS:
    ws2.append([c, ch_meta[c][0], sold_by_ch[c], ch_meta[c][1], ch_meta[c][2]])
ws2.append(['合计', '', sold_aff_total, '', '已售7,700件全量通知+退款¥89/件'])
autowidth(ws2, [16, 8, 14, 12, 50]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('口径说明')
ws3.append(['口径项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('已售口径', '已付款且已发货（含已签收）订单件数，截至2025-12-12 12:00；未发货在途订单另由渠道下架时拦截'),
 ('单价口径', 'BB-Soothe零售均价¥89/件；召回补偿=全额退款¥79+关怀券¥10'),
 ('渠道口径', '国内渠道=天猫/京东/拼多多/线下分销（CN法域）；跨境渠道=Amazon US/EU、TikTok Shop US（US/EU法域）'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_已售与渠道台账.xlsx')); print('att04 done')

# ============ 附件05 审批规则与证据口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批规则AP-01~10'
write_title(ws, '棉朵BloomBaby · 附件05 审批规则与证据口径（AP-01~10；审批单编制依据）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定/执行口径', '审批输出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in [
 ['AP-01', '任务口径', '本任务对象=监管责令召回级下架审批：监管书面责令（总局/RAPEX）触发，输出审批单+证据包+三级审批链；区别于企业自查主动下架审批', '审批单DA-2025-1212-01'],
 ['AP-02', '紧急程度三级判定', '判定要素=缺陷等级/监管介入/暴露规模/法域数。P0-特急：一级安全缺陷（健康危害物质/窒息/重度伤害）或监管责令且有法定时限→三级审批≤16h，执行≤监管时限；P1-紧急：二级缺陷或平台限期下架→审批≤48h；P2-常规：三级瑕疵/商业性下架→≤5个工作日', '紧急程度+时限分配'],
 ['AP-03', '证据材料标准', '审批受理须12项材料（E-01~12）：监管通报/外部通报/检测报告/出厂检验与协议/批次追溯/在库快照/在途明细/已售台账/投诉汇总/处置方案/公告话术/财务测算', '证据清单逐项核对'],
 ['AP-04', '三级审批链', 'L1品质与合规部负责人初审（提交后4h）→L2法务与风险管理部负责人复核（L1通过后6h）→L3召回委员会终审（L2通过后6h）；合计≤16h；各级签署留痕，缺席按替补规则', '审批链路由+签署状态'],
 ['AP-05', '下架范围口径', 'SKU×批次×渠道：受影响批次在库冻结+在途拦截（到仓隔离不上架）+已售全量召回通知；范围以ERP领料映射核定而非生产日期', '范围明细表'],
 ['AP-06', '监管时限口径', '自收到通报时点起算：48h内提交召回计划与下架审批；72h内完成全渠道下架；每日17:00进展报告；内部执行目标须早于监管时限留复核缓冲', '时限承诺表'],
 ['AP-07', '多法域处理', '多法域通报取并集：总局覆盖国内渠道全部受影响批次，RAPEX覆盖Amazon EU已售N2批次；EU侧按GPSR/Safety Gate流程回复并同步成员国措施', '法域并集说明'],
 ['AP-08', '排除边界', '复检合格的同系列批次不复召、维持在售；审批单与对外公告均须声明排除边界，防止过度召回与恐慌性退货', '排除批次声明'],
 ['AP-09', '条件受理与补证', '缺项≤2且非关键证据（E-01~03为关键不可缺）→条件受理继续流转；补证截止≤L3终审时限；逾期退回补正', '条件受理标记+补证截止'],
 ['AP-10', '审批留痕与状态机', '状态机：草稿→已提交→L1通过→L2在途→L3待审→批准/退回；每级记录签署人、时点、意见；审批单号贯穿全部附件索引', '状态快照+留痕字段'],
]:
    ws.append(list(r))
autowidth(ws, [10, 20, 100, 24]); wrap_all(ws, 4)

ws2 = wb.create_sheet('紧急程度判定表')
ws2.append(['判定要素', '本题取值', '口径'])
style_header(ws2, 1, 3)
for a, b, c in [
 ('缺陷等级', '一级安全缺陷：亚硝胺迁移0.021超GB 28482限值0.01（2.1倍），摄入型化学风险', '一级→基准P0'),
 ('监管介入', '总局书面责令+法定时限（48h/72h/日报）', '维持P0且时限取严'),
 ('暴露规模', '10,800件（已售7,700）≥10,000', '维持P0'),
 ('法域数', '双法域：中国总局+EU RAPEX', '并行双轨，不降级'),
 ('输出', 'P0-特急：三级审批≤16h，执行≤监管时限', '提交2025-12-12 18:00'),
]:
    ws2.append([a, b, c])
autowidth(ws2, [12, 78, 30]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('证据材料清单标准')
ws3.append(['编号', '材料名', '提供方', '对应附件', '状态', '补齐截止', '备注'])
style_header(ws3, 1, 7)
for e in EVID:
    ws3.append(list(e))
autowidth(ws3, [8, 40, 16, 10, 8, 16, 34]); wrap_all(ws3, 2)

ws4 = wb.create_sheet('审批链制度')
ws4.append(['层级', '审批主体', '审批要点', '时限', '时限截止', '当前状态', '缺席替补'])
style_header(ws4, 1, 7)
for lv, who, pts, sla, lim, st, sub in CHAIN:
    ws4.append([lv, who, pts, sla, lim.strftime('%Y-%m-%d %H:%M'), st, sub])
ws4.append(['合计', '', '三级审批总时限≤16h', '', '', '终审≤%s' % L3_PLAN.strftime('%Y-%m-%d %H:%M'), ''])
autowidth(ws4, [6, 44, 56, 14, 16, 30, 16]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件05_审批规则与证据口径.xlsx')); print('att05 done')

# ============ deliverable《监管责令召回级商品下架审批单.xlsx》7 sheets ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批单总览'
write_title(ws, '棉朵BloomBaby · 监管责令召回级商品下架审批单 · DA-2025-1212-01（提交2025-12-12 18:00）', 4)
ws.append([])
ws.append(['字段', '内容', '依据/口径', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['审批单号', 'DA-2025-1212-01', 'AP-10留痕编号', '贯穿证据包索引'],
 ['申请部门/编制', '品质与合规部 / 商品安全专员', 'AP-01', '提交时点2025-12-12 18:00'],
 ['申请事项', 'BB-Soothe硅胶安抚奶嘴N1/N2款监管责令召回级全渠道下架并启动召回', 'RM-2025-1212 + RAPEX A12/03456/25', '双法域并集（AP-07）'],
 ['紧急程度', 'P0-特急（一级安全缺陷+监管法定时限+暴露10,800+双法域）', 'AP-02判定表', '三级审批≤16h'],
 ['下架范围', '2 SKU×4批次；暴露10,800件=在库2,450+在途650+已售7,700', '附件02~04；AP-05', '排除2批（SIL-2510/2519合格）'],
 ['证据材料', '12项：已齐10 / 待补2（E-10/E-11）', 'AP-03/AP-09', '补证截止2025-12-13 12:00'],
 ['审批链', '三级：L1初审（已通过21:40）→L2复核（在途限至03:40）→L3终审（待审限至09:40）', 'AP-04', '合计16h，终审≤12-13 10:00'],
 ['监管时限', '召回计划≤12-14 14:00（48h）；全渠道下架≤12-15 14:00（72h）；每日17:00进展', 'AP-06', '内部目标早于监管26h'],
 ['财务影响', '召回成本合计893,100元', '附件05口径', 'L3预算授权依据'],
 ['审批单状态', '已提交→L1通过→L2在途→L3待审（快照2025-12-12 22:00）', 'AP-10状态机', '条件受理标记'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [16, 66, 30, 30]); wrap_all(ws, 4)

ws = wb.create_sheet('紧急程度判定')
write_title(ws, '紧急程度判定（AP-02逐项要素→P0-特急）', 4)
ws.append([])
ws.append(['判定要素', '本题取值', '判定规则', '判定贡献']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['缺陷等级', '一级安全缺陷：亚硝胺迁移0.021mg/kg超GB 28482-2012限值0.01mg/kg（2.1倍）', '一级缺陷（健康危害物质）→基准P0', 'P0'],
 ['监管介入', '总局书面责令+法定时限（48h召回计划/72h全渠道下架/每日17:00进展）', '监管责令且有法定时限→维持P0且时限取严', 'P0+时限约束'],
 ['暴露规模', '10,800件（在库2,450/在途650/已售7,700）', '暴露≥10,000→维持P0', 'P0'],
 ['法域数', '双法域：中国总局+EU Safety Gate（RAPEX A12/03456/25）', '多法域并发→并行双轨不降级', 'P0'],
 ['输出结论', 'P0-特急：三级审批≤16h（18:00提交→终审≤12-13 10:00）；执行≤监管时限且内部目标更早', 'AP-02输出', '终审早于48h截止约28h'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [12, 66, 44, 24]); wrap_all(ws, 4)

ws = wb.create_sheet('证据材料清单')
write_title(ws, '证据材料清单（AP-03/09：12项=已齐10+待补2，补证截止2025-12-13 12:00）', 7)
ws.append([])
ws.append(['编号', '材料名', '提供方', '对应附件', '状态', '补齐截止', '备注'])
style_header(ws, ws.max_row, 7)
for e in EVID:
    ws.append(list(e))
ws.append(['核对结论', '已齐%d / 待补%d（%s）；按AP-09条件受理继续流转，逾期退回补正'
           % (ev_ok, len(ev_pend), '/'.join(ev_pend)), '', '', '', '', ''])
autowidth(ws, [8, 42, 16, 10, 8, 16, 36]); wrap_all(ws, 4)

ws = wb.create_sheet('下架范围与暴露明细')
write_title(ws, '下架范围与暴露明细（AP-05/AP-08；勾稽：每批在库+在途+已售=生产量）', 7)
ws.append([])
ws.append(['生产批次', 'SKU', '生产量', '在库冻结', '在途拦截', '已售召回通知', '判定'])
style_header(ws, ws.max_row, 7)
for b in BATCHES:
    bid = b[0]
    o = sum(q for bb, _, q in ONHAND if bb == bid)
    i = sum(q for bb, _, _, q, _ in INTRANSIT if bb == bid)
    s = sum(q for bb, _, q in SOLD if bb == bid)
    ws.append([bid, b[1], b[5], o, i, s,
               '受影响（领用SIL-2516）' if b[6] else '排除（%s复测合格）' % b[4]])
ws.append(['受影响合计', '', prod_aff, onh_aff_total, itr_aff_total, sold_aff_total,
           '暴露合计10,800=生产量'])
autowidth(ws, [16, 14, 10, 12, 12, 14, 28]); wrap_all(ws, 4)
ws.append([])
ws.append(['分仓在库（受影响）', '杭州770/东莞380/京东仓200/FBA美西680/FBA欧洲420=2,450', '', '', '', '', ''])
ws.append(['在途去向（受影响）', 'FBA美西330/FBA欧洲200/京东干线120=650', '', '', '', '', ''])
ws.append(['分渠道已售（受影响）', '天猫2,300/京东1,700/拼多多800/Amazon US 1,400/Amazon EU 900/TikTok Shop 400/线下分销200=7,700', '', '', '', '', ''])

ws = wb.create_sheet('三级审批链')
write_title(ws, '三级审批链（AP-04：合计≤16h；快照2025-12-12 22:00）', 7)
ws.append([])
ws.append(['层级', '审批主体', '审批要点', '时限', '时限截止', '状态/签署留痕', '缺席替补'])
style_header(ws, ws.max_row, 7)
for lv, who, pts, sla, lim, st, sub in CHAIN:
    ws.append([lv, who, pts, sla, lim.strftime('%Y-%m-%d %H:%M'), st, sub])
ws.append(['时限对照', '提交2025-12-12 18:00 → 终审≤2025-12-13 10:00（16h）；早于监管48h截止12-14 14:00约28h', '', '', '', '', ''])
autowidth(ws, [6, 46, 56, 14, 16, 34, 16]); wrap_all(ws, 4)

ws = wb.create_sheet('执行与监管承诺')
write_title(ws, '执行与监管承诺（AP-05/06/07；内部目标早于监管时限26h）', 4)
ws.append([])
ws.append(['承诺项', '内容', '时限/口径', '依据']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['国内渠道下架', '天猫旗舰/京东自营/拼多多旗舰/线下分销下架+退款通道开启', '2025-12-13 12:00前', 'AP-06'],
 ['跨境渠道下架', 'Amazon US/EU、TikTok Shop US：ASIN级停售+库存冻结+达人撤品（多时区窗口）', '2025-12-14 06:00前', 'AP-06'],
 ['全渠道复核', '残余曝光扫描+下架复核确认', '2025-12-14 12:00前（早于监管72h时限26h）', 'AP-06'],
 ['在途拦截', '650件在途到仓隔离不上架；FBA按ASIN级冻结', '即时指令，到仓执行', 'AP-05'],
 ['已售通知', '已售7,700件全量触达（站内信/短信/邮件/Amazon buyer-seller），含退回指引与补偿¥89/件', '终审批准后24h内启动', 'AP-05'],
 ['监管报备', '提交召回计划（含本审批单与证据包）；每日17:00进展报告至复核完成', '≤2025-12-14 14:00；日报', 'AP-06'],
 ['EU法域', '按GPSR/Safety Gate流程回复RAPEX通报A12/03456/25并同步成员国措施', '与72h下架同步', 'AP-07'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [14, 76, 36, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('财务影响测算')
write_title(ws, '财务影响测算（L3终审预算授权依据；合计893,100元）', 5)
ws.append([])
ws.append(['测算项', '数量', '单价/口径', '金额(元)', '备注']); style_header(ws, ws.max_row, 5)
for name, qty, unit, amt, note in cost_rows:
    ws.append([name, qty, unit if unit == '—' else '¥%d/件' % unit, amt, note])
ws.append(['合计', '', '', cost_total, '在库93,100+在途24,700+已售685,300+检测公告50,000+逆向物流40,000'])
autowidth(ws, [18, 12, 14, 14, 52]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '监管责令召回级商品下架审批单.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    notice_recv=NOTICE_RECV.isoformat(), submit=SUBMIT.isoformat(),
    deadlines=dict(plan_due=PLAN_DUE.isoformat(), delist_due=DELIST_DUE.isoformat(),
                   l1_limit=L1_LIMIT.isoformat(), l1_signed=L1_SIGNED.isoformat(),
                   l2_limit=L2_LIMIT.isoformat(), l3_limit=L3_LIMIT.isoformat(),
                   l3_plan=L3_PLAN.isoformat(), evi_due=EVI_DUE.isoformat(),
                   dom_ddl=DOM_DDL.isoformat(), xbd_ddl=XBD_DDL.isoformat(),
                   all_ddl=ALL_DDL.isoformat(),
                   buffer_plan_h=BUFFER_PLAN_H, buffer_delist_h=BUFFER_DEL_H),
    batches=dict(total=len(BATCHES), affected=[b[0] for b in AFF], excluded=[b[0] for b in EXC],
                 prod_aff=prod_aff, prod_exc=sum(b[5] for b in EXC),
                 sil_bad='SIL-2516(0.021>0.01)', sil_ok=['SIL-2510(0.006)', 'SIL-2519(0.008)']),
    exposure=dict(onhand=onh_aff_total, intransit=itr_aff_total, sold=sold_aff_total,
                  total=exposure, onhand_by_wh=onh_by_wh, intransit_by_dest=itr_by_dest,
                  sold_by_ch=sold_by_ch),
    excluded_stock=dict(onhand=onh_exc_total, intransit=itr_exc_total, sold=sold_exc_total),
    evidence=dict(total=len(EVID), ok=ev_ok, pending=ev_pend, due=EVI_DUE.strftime('%Y-%m-%d %H:%M')),
    urgency='P0-特急',
    chain=dict(levels=['L1品质与合规部负责人初审', 'L2法务与风险管理部复核', 'L3召回委员会终审'],
               sla_h=[4, 6, 6], total_h=16,
               status=['已通过(21:40)', '在途', '待审']),
    complaints=dict(total=23, odor=18, adverse=5, adverse_n1=3, adverse_n2=2, hospitalized=0),
    finance=dict(total=cost_total, breakdown={r[0]: r[3] for r in cost_rows},
                 refund_unit=REFUND, cost_unit=COST_UNIT),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
