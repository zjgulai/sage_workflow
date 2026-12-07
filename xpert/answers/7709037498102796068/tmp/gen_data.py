#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037498102796068 生成商品下架清单（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品质与合规部批次召回下架清单——供应商SUP-W无纺布原料批次RM-2510-A
# 微生物超标→一级质量召回事件R-2025-1119-01，审批单REC-AP-2025-1121-03已批准。
# 清单对象：确认召回6 SKU（FG-B1015/1016/1017）+预防性隔离2 SKU（FG-B1018），
# 5仓（华东DC嘉兴/华南DC东莞/西南DC成都/FBA-US/FBA-DE），处置去向=退供/销毁/返工。
# 处置依据附件01 RCL-01~10；在库快照2025-11-23 24:00；清单基准日2025-11-24。
# 自包含：SKU映射/在库/在途/退回全部内联；样式复用 tmp/package_template/xlsx_common.py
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

BASE = dt.date(2025, 11, 24)          # 清单基准日（周一）
SNAP = '2025-11-23 24:00'             # 在库快照时点
EVENT = 'R-2025-1119-01'              # 召回事件号
APPROVAL = 'REC-AP-2025-1121-03'      # 召回级下架审批单号
CONFIRM = 'SUP-W-RT-2025112'          # 供应商退供确认函号

# ============================================================
# 主数据：8个SKU（原料批次→成品批次→SKU→分类）
# (sku, 商品名, 成品批次, 原料批次, 箱规(件/箱), 分类)
# ============================================================
SKUS = [
 ('WT-80-01', '手口湿巾80片装', 'FG-B1015', 'RM-2510-A', 24, '确认召回'),
 ('WT-80-03', '手口湿巾80片×3连包', 'FG-B1015', 'RM-2510-A', 8, '确认召回'),
 ('WT-80-06', '手口湿巾80片×6箱规', 'FG-B1016', 'RM-2510-A', 4, '确认召回'),
 ('WT-20-01', '便携湿巾20片装', 'FG-B1016', 'RM-2510-A', 48, '确认召回'),
 ('WT-20-05', '便携湿巾20片×5连包', 'FG-B1017', 'RM-2510-A', 12, '确认召回'),
 ('WT-400-1', '家庭装湿巾400片桶装', 'FG-B1017', 'RM-2510-A', 6, '确认召回'),
 ('WT-80-02', '手口湿巾80片×2连包', 'FG-B1018', 'RM-2510-B', 12, '预防性隔离'),
 ('WT-20-02', '便携湿巾20片×2连包', 'FG-B1018', 'RM-2510-B', 24, '预防性隔离'),
]
assert len(SKUS) == 8
SKU = {s[0]: s for s in SKUS}
RECALL_SKUS = [s[0] for s in SKUS if s[5] == '确认召回']
ISOLATE_SKUS = [s[0] for s in SKUS if s[5] == '预防性隔离']
assert len(RECALL_SKUS) == 6 and len(ISOLATE_SKUS) == 2

# ============================================================
# 附件03 在库快照（2025-11-23 24:00）：(sku, 仓库, 整箱未拆件数, 拆零/可售件数)
# FBA行为混储可售库存，整箱列记0、全部计入拆零/可售列（RCL-07一律销毁）
# ============================================================
STOCK = [
 ('WT-80-01', '华东DC(嘉兴)', 1200, 86),
 ('WT-80-03', '华东DC(嘉兴)', 480, 21),
 ('WT-80-06', '华东DC(嘉兴)', 240, 0),
 ('WT-20-01', '华东DC(嘉兴)', 960, 45),
 ('WT-20-05', '华东DC(嘉兴)', 360, 18),
 ('WT-400-1', '华东DC(嘉兴)', 120, 7),
 ('WT-80-02', '华东DC(嘉兴)', 600, 33),
 ('WT-20-02', '华东DC(嘉兴)', 480, 12),
 ('WT-80-01', '华南DC(东莞)', 720, 52),
 ('WT-80-03', '华南DC(东莞)', 240, 15),
 ('WT-20-01', '华南DC(东莞)', 480, 30),
 ('WT-20-05', '华南DC(东莞)', 180, 9),
 ('WT-400-1', '华南DC(东莞)', 96, 4),
 ('WT-80-02', '华南DC(东莞)', 360, 20),
 ('WT-80-01', '西南DC(成都)', 480, 38),
 ('WT-80-06', '西南DC(成都)', 160, 6),
 ('WT-20-05', '西南DC(成都)', 120, 5),
 ('WT-80-02', '西南DC(成都)', 240, 8),
 ('WT-80-01', 'FBA-US', 0, 340),
 ('WT-80-03', 'FBA-US', 0, 120),
 ('WT-20-01', 'FBA-US', 0, 260),
 ('WT-80-01', 'FBA-DE', 0, 180),
 ('WT-20-01', 'FBA-DE', 0, 140),
]
assert len(STOCK) == 23
# 箱规整除校验：国内行整箱数须被箱规整除
for sku, wh, case_qty, each_qty in STOCK:
    if not wh.startswith('FBA') and case_qty:
        assert case_qty % SKU[sku][4] == 0, (sku, wh, case_qty, SKU[sku][4])

# ============================================================
# 附件04 在途与召回退回台账
# 采购在途PO：(po号, sku, 目的仓, 件数, 预计到仓, 运输方式)
PO = [
 ('PO-2511-09', 'WT-80-06', '华东DC(嘉兴)', 400, '2025-11-26', '陆运'),
 ('PO-2511-11', 'WT-20-05', '华南DC(东莞)', 240, '2025-11-28', '陆运'),
 ('PO-2511-14', 'WT-80-01', 'FBA-US', 480, '2025-12-10', '海运'),
]
# 仓间调拨：(调拨号, sku, 起→讫, 件数, 预计到仓)
TRANSFER = [
 ('TR-1187', 'WT-80-01', '华东DC(嘉兴)→西南DC(成都)', 240, '2025-11-25'),
 ('TR-1190', 'WT-20-02', '华东DC(嘉兴)→华南DC(东莞)', 120, '2025-11-26'),
]
# 已售召回退回：(sku, 退回在途, 已退仓)
RETURNS = [
 ('WT-80-01', 57, 132),
 ('WT-80-03', 21, 48),
 ('WT-20-01', 35, 71),
 ('WT-400-1', 4, 9),
 ('WT-80-06', 12, 26),
 ('WT-20-05', 15, 33),
]
for sku, q in [(p[1], p[3]) for p in PO] + [(t[1], t[3]) for t in TRANSFER]:
    assert q % SKU[sku][4] == 0, ('整箱在途须整除', sku, q)

# ============================================================
# 处置去向计算（RCL-02~08）
# 退供=国内确认召回整箱+国内PO在途+召回SKU调拨在途
# 销毁=国内确认召回拆零+FBA在库+FBA在途PO+已售退回
# 返工=隔离批全部在库+隔离SKU调拨在途（复检合格后）
# ============================================================
is_fba = lambda wh: wh.startswith('FBA')
ret_total = sum(a + b for _, a, b in RETURNS)
ret_intransit = sum(a for _, a, _ in RETURNS)
ret_back = sum(b for _, _, b in RETURNS)

gongying = dict(stock_case=0, po=0, tr=0)
xiaohui = dict(stock_each=0, fba_stock=0, fba_po=0, ret=ret_total)
fangong = dict(stock=0, tr=0)
wh_dis = {}   # 仓别处置小计 {仓: {去向: qty}}

def dis_of(row):
    sku, wh, case_q, each_q = row
    cls = SKU[sku][5]
    if cls == '预防性隔离':
        return [(case_q + each_q, '返工', 'RCL-06')]
    if is_fba(wh):
        return [(each_q, '销毁', 'RCL-07')]
    out = []
    if case_q:
        out.append((case_q, '退供', 'RCL-02'))
    if each_q:
        out.append((each_q, '销毁', 'RCL-03'))
    return out

for row in STOCK:
    sku, wh, case_q, each_q = row
    for q, d, _ in dis_of(row):
        wh_dis.setdefault(wh, {}).setdefault(d, 0)
        wh_dis[wh][d] += q
    cls = SKU[sku][5]
    if cls == '预防性隔离':
        fangong['stock'] += case_q + each_q
    elif is_fba(wh):
        xiaohui['fba_stock'] += each_q
    else:
        gongying['stock_case'] += case_q
        xiaohui['stock_each'] += each_q

for po, sku, wh, q, eta, mode in PO:
    if is_fba(wh):
        xiaohui['fba_po'] += q
    else:
        gongying['po'] += q
for tr, sku, route, q, eta in TRANSFER:
    if SKU[sku][5] == '预防性隔离':
        fangong['tr'] += q
    else:
        gongying['tr'] += q

T_GY = gongying['stock_case'] + gongying['po'] + gongying['tr']          # 退供
T_XH = xiaohui['stock_each'] + xiaohui['fba_stock'] + xiaohui['fba_po'] + xiaohui['ret']  # 销毁
T_FG = fangong['stock'] + fangong['tr']                                 # 返工
TOTAL = T_GY + T_XH + T_FG
STOCK_TOTAL = sum(c + e for _, _, c, e in STOCK)
PO_TOTAL = sum(p[3] for p in PO)
TR_TOTAL = sum(t[3] for t in TRANSFER)
print('退供=%d 销毁=%d 返工=%d 总量=%d' % (T_GY, T_XH, T_FG, TOTAL))
print('在库=%d 在途=%d(PO%d+调拨%d) 退回=%d' % (STOCK_TOTAL, PO_TOTAL + TR_TOTAL, PO_TOTAL, TR_TOTAL, ret_total))
assert T_GY == 6716 and T_XH == 2319 and T_FG == 1873 and TOTAL == 10908
assert STOCK_TOTAL == 8965 and PO_TOTAL + TR_TOTAL == 1480 and ret_total == 463

# ============================================================
# 附件01 批次召回处置规则 RCL-01~10
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '处置规则'
write_title(ws, '棉朵BloomBaby · 附件01 批次召回处置规则（RCL-01~10，事件%s，审批单%s，清单基准日%s）' % (EVENT, APPROVAL, BASE.isoformat()), 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定口径/处置口径', '处置输出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['RCL-01', '清单范围', '本清单对象=确认召回批次FG-B1015/FG-B1016/FG-B1017覆盖的6个SKU（原料批次RM-2510-A微生物超标，品控复检确认）+预防性隔离批次FG-B1018的2个SKU（原料RM-2510-B初检合格，同产线相邻批须全量复检）；共8个SKU×5仓', 'SKU分类清单'],
 ['RCL-02', '国内在库整箱退供', '国内DC（华东/华南/西南）确认召回SKU的整箱未拆库存→退供SUP-W：《召回退供确认函》%s已签，供应商全量回收并承担逆向运费；整箱数须被该SKU箱规整除；11-30前完成装运' % CONFIRM, '退供装运单'],
 ['RCL-03', '国内在库拆零销毁', '国内DC确认召回SKU的拆零/可售散件→第三方监督销毁：不得并入退供（已拆封不可回流供应商），销毁证明+影像留档，移交后5个工作日内收回证明', '销毁证明+影像'],
 ['RCL-04', '采购在途PO处置', '国内采购在途PO→不拦截转售、到仓不拆箱整箱并入退供；FBA海运在途→到仓即触发Removal Order销毁，不入可售库存；在途量并入对应处置去向总量', '在途处置标记'],
 ['RCL-05', '仓间调拨在途处置', '调拨在途批到仓即隔离，按SKU分类并入处置：确认召回SKU整箱→退供；预防性隔离SKU→并入返工复检；不得在中转仓拆销', '调拨到仓隔离记录'],
 ['RCL-06', '预防性隔离批返工', 'FG-B1018在库与在途全量隔离：微生物全量复检合格→返工（补喷追溯码+贴复检合格标）解封重新上架；复检不合格→并入销毁；复检报告出具前不得解封', '复检报告+返工记录'],
 ['RCL-07', 'FBA海外处置', 'FBA仓在库与海运在途一律按Amazon召回规程走Removal Order销毁，服务商出具销毁证明；不退运回国（跨境退运成本与时效不可行）、不并入国内退供量；7日内提交Removal Order', 'Removal Order+销毁证明'],
 ['RCL-08', '已售召回退回处置', '已售召回退回件（退回在途+已退仓）→销毁（已开封/使用风险，不入退供）；按SKU逐笔登记订单号/退回单号闭环，随退随销', '退回登记台账+销毁记录'],
 ['RCL-09', '数量口径', '在库=%s WMS快照（整箱未拆与拆零/可售分列）；在途=截至基准日未到仓采购PO与仓间调拨；已售退回=召回启动后客服登记退回台账；清单基准日=%s' % (SNAP, BASE.isoformat()), '数量自洽底稿'],
 ['RCL-10', '处置优先级', 'P1=拆零与已售退回销毁项（防二次流出，48小时内移交第三方）；P2=国内整箱退供（11-30前装运）；P3=FBA销毁（7日内提交Removal Order）；P4=隔离返工（复检报告出具前不得解封）', '执行排程'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [12, 22, 96, 26]); wrap_all(ws, 4)

ws2 = wb.create_sheet('处置去向定义')
ws2.append(['去向', '定义', '适用对象', '执行方']); style_header(ws2, 1, 4)
for a, b, c, d in [
 ['退供', '整箱未拆商品退回供应商SUP-W，供应商承担逆向运费与后续处置', '国内DC确认召回整箱+国内在途PO+召回调拨整箱', '仓储物流+供应商'],
 ['销毁', '第三方监督销毁并出具销毁证明与影像留档，不得回流任何渠道', '拆零/可售散件+FBA库存与在途+已售召回退回', '第三方销毁服务商'],
 ['返工', '隔离复检合格后补喷追溯码+贴复检合格标解封；不合格并入销毁', '预防性隔离批FG-B1018全部库存与在途', '品控+代工厂'],
]:
    ws2.append([a, b, c, d])
autowidth(ws2, [10, 52, 48, 20]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('优先级口径')
ws3.append(['优先级', '对象', '时限', '控制点']); style_header(ws3, 1, 4)
for a, b, c, d in [
 ['P1', '拆零336件+已售退回463件销毁项', '48小时内（2025-11-26前）移交', '防止二次流出，移交即取得签收凭证'],
 ['P2', '国内退供6,716件', '2025-11-30前完成装运', '整箱装运+供应商签收单'],
 ['P3', 'FBA销毁1,520件', '7日内（2025-12-01前）提交Removal Order', '订单号回执+销毁证明回收'],
 ['P4', '隔离批1,873件', '复检报告出具前不得解封', '全量复检报告+返工合格标'],
]:
    ws3.append([a, b, c, d])
autowidth(ws3, [8, 40, 32, 44]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件01_批次召回处置规则.xlsx')); print('att01 done')

# ============================================================
# 附件02 受影响SKU与批次映射（8 SKU）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '批次映射'
write_title(ws, '棉朵BloomBaby · 附件02 受影响SKU与批次映射（原料批次→成品批次→SKU，事件%s）' % EVENT, 8)
ws.append([])
hdr = ['SKU', '商品名', '成品批次', '领用原料批次', '箱规(件/箱)', '清单分类', '分类依据', '默认处置去向']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    sku, name, fg, rm, cs, cls = s
    basis = ('原料RM-2510-A微生物超标（菌落总数/霉菌酵母菌），品控复检确认' if cls == '确认召回'
             else '同产线相邻批，原料RM-2510-B初检合格但须全量复检')
    dispo = '整箱退供/拆零销毁/FBA销毁' if cls == '确认召回' else '隔离返工（复检合格后）'
    ws.append([sku, name, fg, rm, cs, cls, basis, dispo])
autowidth(ws, [11, 24, 12, 14, 12, 12, 52, 30]); wrap_all(ws, 4)

ws2 = wb.create_sheet('事件与审批')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('召回事件', '%s：供应商SUP-W 2025-11-19通报无纺布原料批次RM-2510-A微生物超标，品控2025-11-20复检确认为一级质量召回事件' % EVENT),
 ('审批单', '%s：监管责令召回级下架审批单，2025-11-21批准' % APPROVAL),
 ('退供确认函', '%s：SUP-W签署《召回退供确认函》，确认全量回收并承担逆向运费' % CONFIRM),
 ('时间线', '通报2025-11-19→复检确认2025-11-20→审批2025-11-21→在库快照%s→清单基准日%s' % (SNAP, BASE.isoformat())),
 ('分类口径', '确认召回=领用超标原料批次的成品批（FG-B1015/1016/1017）；预防性隔离=同产线相邻批原料初检合格待复检（FG-B1018）'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_受影响SKU与批次映射.xlsx')); print('att02 done')

# ============================================================
# 附件03 仓库在库快照（23行）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在库快照'
write_title(ws, '棉朵BloomBaby · 附件03 仓库在库快照（WMS快照时点%s，23行：整箱未拆/拆零可售分列）' % SNAP, 8)
ws.append([])
hdr = ['SKU', '商品名', '成品批次', '仓库', '整箱未拆(件)', '折合箱数', '拆零/可售(件)', '行合计(件)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, wh, case_q, each_q in STOCK:
    cs = SKU[sku][4]
    boxes = '' if is_fba(wh) or not case_q else case_q // cs
    ws.append([sku, SKU[sku][1], SKU[sku][2], wh, case_q, boxes, each_q, case_q + each_q])
autowidth(ws, [11, 24, 12, 16, 14, 10, 14, 12]); wrap_all(ws, 4)

ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('快照口径', 'WMS于%s抽取；整箱未拆=原箱未开封库存，拆零/可售=已拆箱散件与可售拣选库存' % SNAP),
 ('FBA口径', 'FBA行为平台混储可售库存，无整箱/拆零之分，全部计入拆零/可售列；按RCL-07一律销毁'),
 ('箱规校验', '国内行整箱件数须被附件02箱规整除（如WT-80-01华东1,200=50箱×24）；校验不通过即数据异常须复核WMS'),
 ('仓别范围', '华东DC(嘉兴)/华南DC(东莞)/西南DC(成都)/FBA-US/FBA-DE共5仓；无线下门店与第三方云仓库存'),
 ('合计口径', '在库合计8,965件=国内DC整箱7,516+国内拆零409+FBA可售1,040'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_仓库在库快照.xlsx')); print('att03 done')

# ============================================================
# 附件04 在途与召回退回台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '采购在途PO'
write_title(ws, '棉朵BloomBaby · 附件04 在途与召回退回台账（截至%s；采购PO 3条/仓间调拨2条/已售退回6个SKU）' % BASE.isoformat(), 7)
ws.append([])
hdr = ['PO号', 'SKU', '目的仓', '在途件数', '预计到仓', '运输方式', '处置指向']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for po, sku, wh, q, eta, mode in PO:
    dispo = '到仓不拆箱整箱并入退供' if not is_fba(wh) else '到仓触发Removal Order销毁，不入可售'
    ws.append([po, sku, wh, q, eta, mode, dispo])
autowidth(ws, [13, 11, 16, 12, 12, 10, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('仓间调拨')
ws2.append(['调拨号', 'SKU', '线路(起→讫)', '在途件数', '预计到仓', '处置指向']); style_header(ws2, 1, 6)
for tr, sku, route, q, eta in TRANSFER:
    dispo = '到仓隔离后整箱并入退供' if SKU[sku][5] == '确认召回' else '到仓并入隔离返工'
    ws2.append([tr, sku, route, q, eta, dispo])
autowidth(ws2, [10, 11, 30, 12, 12, 40]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('已售召回退回')
ws3.append(['SKU', '商品名', '退回在途(件)', '已退仓(件)', '小计(件)', '处置指向']); style_header(ws3, 1, 6)
for sku, a, b in RETURNS:
    ws3.append([sku, SKU[sku][1], a, b, a + b, '销毁（已开封/使用风险，不入退供）+登记闭环'])
ws3.append(['合计', '', ret_intransit, ret_back, ret_total, ''])
style_header(ws3, ws3.max_row, 6)
autowidth(ws3, [11, 24, 14, 12, 12, 48]); wrap_all(ws3, 2)

ws4 = wb.create_sheet('口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('在途口径', '截至%s仍未到仓的采购PO与仓间调拨；已到仓未入库部分已计入在库快照拆零' % BASE.isoformat()),
 ('拦截口径', '在途批不拦截转售：国内PO到仓不拆箱整箱退供，FBA海运在途到仓即触发Removal销毁（RCL-04）'),
 ('调拨口径', '调拨批到仓即隔离，按SKU分类并入处置：召回SKU整箱退供、隔离SKU返工（RCL-05）'),
 ('退回去径', '已售召回退回=召回启动后客服登记退回台账；463件=退回在途144+已退仓319，按RCL-08销毁并登记闭环'),
 ('合计口径', '在途合计1,480件=采购PO 1,120（国内640+FBA海运480）+仓间调拨360；退回合计463件'),
]:
    ws4.append([a, b])
autowidth(ws4, [14, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件04_在途与召回退回台账.xlsx')); print('att04 done')

# ============================================================
# 附件05 处置执行要求
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '退供执行要求'
write_title(ws, '棉朵BloomBaby · 附件05 处置执行要求（退供确认函/销毁服务商/返工复检/FBA Removal口径）', 4)
ws.append([])
ws.append(['项目', '内容', '责任方', '时限']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ('退供范围', '国内DC确认召回整箱未拆库存+国内采购在途PO+召回SKU调拨整箱，合计6,716件；拆零与已售退回不入退供', '仓储物流', '—'),
 ('退供确认函', '%s：SUP-W全量回收确认，供应商承担逆向运费，按退供装运单逐箱签收' % CONFIRM, '采购+供应商', '装运前生效'),
 ('装运时限', '2025-11-30前完成全部退供装运（P2优先级）', '仓储物流', '2025-11-30'),
 ('结算口径', '退供批次按采购价冲减应付，运费由供应商承担；破损件按实签收数核销', '财务', '签收后5个工作日'),
]:
    ws.append([a, b, c, d])
autowidth(ws, [16, 78, 16, 20]); wrap_all(ws, 4)

ws2 = wb.create_sheet('销毁执行要求')
ws2.append(['项目', '内容', '责任方', '时限']); style_header(ws2, 1, 4)
for a, b, c, d in [
 ('销毁范围', '国内拆零336件+FBA库存1,040件+FBA在途480件+已售退回463件，合计2,319件', '品质与合规', '—'),
 ('销毁方式', '第三方有资质销毁服务商监督销毁（粉碎/焚烧），出具销毁证明并留影像', '第三方服务商', '—'),
 ('P1时限', '拆零+已售退回合计799件为P1优先级，48小时内（2025-11-26前）移交销毁', '仓储物流', '2025-11-26'),
 ('证明回收', '销毁证明+影像于移交后5个工作日内回收归档，按批次登记可审计', '品质与合规', '移交后5个工作日'),
]:
    ws2.append([a, b, c, d])
autowidth(ws2, [16, 78, 16, 20]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('返工复检要求')
ws3.append(['项目', '内容', '责任方', '时限']); style_header(ws3, 1, 4)
for a, b, c, d in [
 ('隔离范围', 'FG-B1018全部库存1,753件+调拨在途TR-1190 120件，合计1,873件（WT-80-02/WT-20-02）', '品质与合规', '—'),
 ('复检要求', '微生物全量复检（菌落总数/霉菌酵母菌/致病菌），由具备CMA资质实验室出具报告', '品控+实验室', '报告出具前不得解封'),
 ('返工动作', '复检合格→补喷追溯码+贴复检合格标后解封重新上架；复检不合格→并入销毁', '代工厂+仓储', '复检合格后5个工作日'),
]:
    ws3.append([a, b, c, d])
autowidth(ws3, [16, 78, 16, 20]); wrap_all(ws3, 2)

ws4 = wb.create_sheet('FBA Removal口径')
ws4.append(['项目', '内容', '责任方', '时限']); style_header(ws4, 1, 4)
for a, b, c, d in [
 ('处置范围', 'FBA-US在库720件+海运在途480件=1,200件；FBA-DE在库320件；合计1,520件', '海外运营', '—'),
 ('执行口径', '按Amazon召回规程提交Removal Order选销毁；海运在途到仓即触发，不入可售库存；不退运回国、不并入国内退供', '海外运营+服务商', '7日内（2025-12-01前）下单'),
 ('证明口径', 'Removal Order订单号回执+服务商销毁证明回收归档', '海外运营', '证明出具后归档'),
]:
    ws4.append([a, b, c, d])
autowidth(ws4, [16, 78, 16, 24]); wrap_all(ws4, 2)

ws5 = wb.create_sheet('执行时限总表')
ws5.append(['优先级', '处置项', '件数', '时限']); style_header(ws5, 1, 4)
for a, b, c, d in [
 ('P1', '拆零+已售退回销毁项移交', 799, '48小时内（2025-11-26前）'),
 ('P2', '国内退供装运', 6716, '2025-11-30前'),
 ('P3', 'FBA Removal Order提交', 1520, '7日内（2025-12-01前）'),
 ('P4', '隔离批复检与解封判定', 1873, '复检报告出具前不得解封'),
]:
    ws5.append([a, b, c, d])
autowidth(ws5, [8, 34, 10, 34]); wrap_all(ws5, 2)
wb.save(os.path.join(ATT, '附件05_处置执行要求.xlsx')); print('att05 done')

# ============================================================
# deliverable《批次召回下架清单.xlsx》（6 sheets）
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清单总览'
write_title(ws, '棉朵BloomBaby · 批次召回下架清单 · 清单总览（基准日%s · 快照%s · 事件%s · 审批单%s）' % (BASE.isoformat(), SNAP, EVENT, APPROVAL), 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['清单对象', '8个SKU×5仓：确认召回6个SKU（FG-B1015/1016/1017）+预防性隔离2个SKU（FG-B1018）', '附件02批次映射；RCL-01', '原料RM-2510-A微生物超标'],
 ['清单总量', '10,908件=在库8,965+在途1,480+已售退回463', '附件03/04；RCL-09', '在途=PO 1,120+调拨360'],
 ['处置分布', '退供6,716 / 销毁2,319 / 返工1,873（分母=10,908）', 'RCL-02~08', '构成见处置去向汇总表'],
 ['退供', '6,716件→SUP-W（确认函%s，11-30前装运，供应商承担运费）' % CONFIRM, 'RCL-02/04/05', '整箱5,836+PO 640+调拨240'],
 ['销毁', '2,319件→第三方监督销毁（证明+影像留档）', 'RCL-03/04/07/08', '拆零336+FBA 1,040+FBA在途480+退回463'],
 ['返工', '1,873件→隔离复检合格后补喷追溯码解封；不合格并入销毁', 'RCL-05/06', '在库1,753+调拨在途120'],
 ['优先级', 'P1拆零+退回销毁48h内移交 / P2退供11-30前装运 / P3 FBA销毁7日内下单 / P4隔离批复检前不解封', 'RCL-10；附件05', 'P1件数=336+463=799'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [12, 62, 28, 46]); wrap_all(ws, 4)

ws = wb.create_sheet('SKU×仓库下架明细')
write_title(ws, '清单 · SKU×仓库在库下架明细（23行，快照%s；整箱/拆零双口径处置）' % SNAP, 10)
ws.append([])
hdr = ['SKU', '商品名', '成品批次', '分类', '仓库', '整箱未拆(件)', '整箱处置', '拆零/可售(件)', '拆零处置', '行合计']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sku, wh, case_q, each_q in STOCK:
    cls = SKU[sku][5]
    if cls == '预防性隔离':
        cd = ed = '返工'
    elif is_fba(wh):
        cd, ed = '—', '销毁'
    else:
        cd, ed = ('退供' if case_q else '—'), ('销毁' if each_q else '—')
    ws.append([sku, SKU[sku][1], SKU[sku][2], cls, wh, case_q, cd, each_q, ed, case_q + each_q])
autowidth(ws, [11, 24, 12, 12, 16, 13, 10, 14, 10, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('在途与退回处置')
write_title(ws, '清单 · 在途拦截与已售退回处置（采购PO 3条/调拨2条/退回6个SKU，截至%s）' % BASE.isoformat(), 8)
ws.append([])
ws.append(['类别', '单号/SKU', '数量(件)', '目的仓/线路', '预计到仓', '处置去向', '依据', '备注']); style_header(ws, ws.max_row, 8)
for po, sku, wh, q, eta, mode in PO:
    d = '销毁' if is_fba(wh) else '退供'
    ws.append(['采购在途', po + '（' + sku + '）', q, wh, eta, d, 'RCL-04' + ('/07' if is_fba(wh) else ''),
               mode + '在途，' + ('到仓触发Removal销毁不入可售' if is_fba(wh) else '到仓不拆箱整箱并入退供')])
for tr, sku, route, q, eta in TRANSFER:
    d = '返工' if SKU[sku][5] == '预防性隔离' else '退供'
    ws.append(['仓间调拨', tr + '（' + sku + '）', q, route, eta, d, 'RCL-05' + ('/06' if d == '返工' else ''),
               '到仓隔离后按SKU分类并入处置'])
for sku, a, b in RETURNS:
    ws.append(['已售召回退回', sku, a + b, '客服退回台账', '随退随到', '销毁', 'RCL-08',
               '退回在途%d+已退仓%d；登记订单号闭环' % (a, b)])
autowidth(ws, [14, 24, 10, 30, 12, 10, 12, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('处置去向汇总')
write_title(ws, '清单 · 处置去向汇总（去向×构成，总量10,908件）', 6)
ws.append([])
hdr = ['处置去向', '构成项', '件数', '执行方', '时限', '依据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for a, b, c, d, e, f in [
 ('退供', '国内DC整箱未拆（华东3,360/华南1,716/西南760）', gongying['stock_case'], '仓储物流', '11-30前装运', 'RCL-02'),
 ('退供', '国内采购在途PO（PO-2511-09 400件/PO-2511-11 240件）', gongying['po'], '仓储物流', '到仓即退', 'RCL-04'),
 ('退供', '仓间调拨在途（TR-1187 WT-80-01 240件）', gongying['tr'], '仓储物流', '到仓并入', 'RCL-05'),
 ('销毁', '国内DC拆零/可售（华东177/华南110/西南49）', xiaohui['stock_each'], '第三方销毁', '48h内移交(P1)', 'RCL-03'),
 ('销毁', 'FBA可售库存（FBA-US 720/FBA-DE 320）', xiaohui['fba_stock'], '海外运营', 'Removal 7日内下单', 'RCL-07'),
 ('销毁', 'FBA海运在途（PO-2511-14 WT-80-01 480件）', xiaohui['fba_po'], '海外运营', '到仓触发销毁', 'RCL-04/07'),
 ('销毁', '已售召回退回（在途144+已退仓319）', xiaohui['ret'], '第三方销毁', '随退随销', 'RCL-08'),
 ('返工', 'FG-B1018在库（华东1,125/华南380/西南248）', fangong['stock'], '品控+代工厂', '复检报告出具前不解封', 'RCL-06'),
 ('返工', '调拨在途（TR-1190 WT-20-02 120件）', fangong['tr'], '品控+代工厂', '到仓并入隔离', 'RCL-05/06'),
]:
    ws.append([a, b, c, d, e, f])
ws.append([])
ws.append(['合计', '退供6,716 / 销毁2,319 / 返工1,873', TOTAL, '', '分母=10,908', ''])
style_header(ws, ws.max_row, 6)
autowidth(ws, [10, 52, 10, 16, 24, 12]); wrap_all(ws, 4)

ws = wb.create_sheet('FBA海外处置')
write_title(ws, '清单 · FBA海外处置（Removal Order销毁，不退运回国、不并入国内退供，RCL-07）', 7)
ws.append([])
hdr = ['仓别', 'SKU', '在库(件)', '在途PO(件)', '小计(件)', '处置', '时限']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
fba_rows = {}
for sku, wh, case_q, each_q in STOCK:
    if is_fba(wh):
        fba_rows.setdefault(wh, {})[sku] = each_q
po_fba = {p[1]: p for p in PO if is_fba(p[2])}
for wh in ['FBA-US', 'FBA-DE']:
    for sku, q in sorted(fba_rows.get(wh, {}).items()):
        po_q = po_fba[sku][3] if sku in po_fba and po_fba[sku][2] == wh else 0
        ws.append([wh, sku, q, po_q, q + po_q, 'Removal Order销毁', '7日内（2025-12-01前）下单'])
ws.append([])
ws.append(['合计', 'FBA-US 1,200 / FBA-DE 320', sum(v for m in fba_rows.values() for v in m.values()) + sum(p[3] for p in PO if is_fba(p[2])), '', 1520, '销毁证明由服务商出具并归档', ''])
autowidth(ws, [10, 11, 10, 12, 10, 22, 24]); wrap_all(ws, 4)

ws = wb.create_sheet('复核与口径说明')
write_title(ws, '清单 · 复核与闭环清单（7项）+ 口径说明', 4)
ws.append([])
ws.append(['序号', '复核/闭环项', '责任方/依据', '时限']); style_header(ws, ws.max_row, 4)
for a in [
 ('1', '在库快照与WMS复核：23行快照与WMS账实一致（差异即时登记）', '仓储物流 / RCL-09', '2025-11-24'),
 ('2', '箱规整除校验：国内行整箱数全部被对应SKU箱规整除（已校验通过）', '品质与合规 / 附件02', '已完成'),
 ('3', '在途PO/调拨拦截与到仓确认：5条逐条跟踪到仓并入对应去向', '仓储物流 / RCL-04/05', '2025-11-25~12-10逐条'),
 ('4', '已售退回登记闭环：463件随退随销，订单号/退回单号逐笔登记', '客服+仓储 / RCL-08', '随退随到'),
 ('5', '退供装运与供应商签收：6,716件按确认函%s逐箱签收' % CONFIRM, '仓储物流+采购 / RCL-02', '2025-11-30前'),
 ('6', '销毁证明与影像回收：国内销毁+FBA Removal证明归档可审计', '品质与合规 / RCL-03/07', '移交后5个工作日'),
 ('7', '隔离批复检报告跟踪与解封判定：1,873件复检合格方返工解封', '品控 / RCL-06', '报告出具前不得解封'),
]:
    ws.append(list(a))
ws.append([])
ws.append(['说明项', '内容', '', '']); style_header(ws, ws.max_row, 4)
for a, b in [
 ('清单口径', '对象=确认召回6 SKU（FG-B1015/1016/1017）+预防性隔离2 SKU（FG-B1018）；处置去向=退供/销毁/返工三类（RCL-01~10）'),
 ('数量口径', '在库=2025-11-23 24:00快照；在途=截至2025-11-24未到仓PO/调拨；退回=客服召回登记台账'),
 ('分布口径', '退供6,716（整箱5,836+PO 640+调拨240）/销毁2,319（拆零336+FBA 1,040+FBA在途480+退回463）/返工1,873（在库1,753+调拨120），总量10,908'),
 ('数据来源', '全部数量可由附件02~05按RCL-01~10独立复算'),
]:
    ws.append([a, b, '', ''])
autowidth(ws, [7, 66, 34, 26]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '批次召回下架清单.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    base_date=BASE.isoformat(), snapshot=SNAP, event=EVENT, approval=APPROVAL, confirm=CONFIRM,
    sku=dict(total=len(SKUS), recall=len(RECALL_SKUS), isolate=len(ISOLATE_SKUS),
             recall_skus=RECALL_SKUS, isolate_skus=ISOLATE_SKUS,
             batches=dict(recall=['FG-B1015', 'FG-B1016', 'FG-B1017'], isolate=['FG-B1018'],
                          material='RM-2510-A')),
    stock_rows=len(STOCK), warehouses=sorted({w for _, w, _, _ in STOCK}),
    totals=dict(grand=TOTAL, stock=STOCK_TOTAL, intransit=PO_TOTAL + TR_TOTAL,
                po=PO_TOTAL, transfer=TR_TOTAL, returns=ret_total,
                returns_intransit=ret_intransit, returns_back=ret_back),
    disposition=dict(
        return_to_supplier=dict(total=T_GY, stock_case=gongying['stock_case'],
                                po=gongying['po'], transfer=gongying['tr']),
        destroy=dict(total=T_XH, domestic_each=xiaohui['stock_each'],
                     fba_stock=xiaohui['fba_stock'], fba_po=xiaohui['fba_po'],
                     returns=xiaohui['ret']),
        rework=dict(total=T_FG, stock=fangong['stock'], transfer=fangong['tr'])),
    by_warehouse=wh_dis,
    stock_detail={f'{s}|{w}': dict(case=c, each=e) for s, w, c, e in STOCK},
    po={p[0]: dict(sku=p[1], wh=p[2], qty=p[3], eta=p[4]) for p in PO},
    transfer={t[0]: dict(sku=t[1], route=t[2], qty=t[3], eta=t[4]) for t in TRANSFER},
    returns={r[0]: dict(intransit=r[1], back=r[2]) for r in RETURNS},
    priority=dict(P1=dict(qty=xiaohui['stock_each'] + ret_total, due='2025-11-26'),
                  P2=dict(qty=T_GY, due='2025-11-30'),
                  P3=dict(qty=xiaohui['fba_stock'] + xiaohui['fba_po'], due='2025-12-01'),
                  P4=dict(qty=T_FG, due='复检报告出具前不解封')),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
