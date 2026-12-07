#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037473921257279 创建商品主数据（P2 meta_hit=false）
# 场景：棉朵BloomBaby云柔安睡婴儿纸尿裤M码52片，从采购合同到可售状态的单商品六门禁建档；关键数字均机械重算。
import hashlib
import json
import os
import sys
from collections import OrderedDict
from datetime import datetime, date

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
PRODUCT = '云柔安睡婴儿纸尿裤M码52片'
SKU = 'BB-DIA-M052'
APP_NO = 'NPI-20260306-017'
CONTRACT_NO = 'PC-2026-0188'
SUPPLIER_CODE = 'S-10237'
SUPPLIER = '杭州柔芯新材料科技有限公司'
SUPPLIER_ITEM = 'RC-M52-2602'
TARGET_SALE_AT = '2026-03-20 10:00'


def r2(x):
    return round(x + 1e-9, 2)


def r1(x):
    return round(x + 1e-9, 1)


def hours(a, b):
    fmt = '%Y-%m-%d %H:%M'
    return round((datetime.strptime(b, fmt) - datetime.strptime(a, fmt)).total_seconds() / 3600, 2)


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [22, 116])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path

# ============ 合同、金额、保质期与物流 ============
ORDER_QTY = 12000
PACKS_PER_CARTON = 24
CARTONS = ORDER_QTY // PACKS_PER_CARTON
TAX_RATE = 0.13
NET_UNIT = 30.00
VAT_UNIT = 3.90
GROSS_UNIT = 33.90
NET_AMOUNT = ORDER_QTY * NET_UNIT
VAT_AMOUNT = ORDER_QTY * VAT_UNIT
GROSS_AMOUNT = ORDER_QTY * GROSS_UNIT
DEPOSIT = GROSS_AMOUNT * 0.30
BALANCE_PAYMENT = GROSS_AMOUNT * 0.70
PROD_DATE = date(2026, 2, 18)
EXPIRY_DATE = date(2029, 2, 17)
INBOUND_DATE = date(2026, 3, 18)
SHELF_DAYS = (EXPIRY_DATE - PROD_DATE).days
REMAIN_DAYS = (EXPIRY_DATE - INBOUND_DATE).days
REMAIN_PCT = REMAIN_DAYS / SHELF_DAYS * 100
CARTON_VOLUME = 42 * 31 * 36 / 1_000_000
TOTAL_VOLUME = CARTON_VOLUME * CARTONS
TOTAL_WEIGHT = 8.8 * CARTONS
PALLETS = 20
CARTONS_PER_PALLET = 25

COMMERCIAL_CHECKS = [
    ('C01供应商主体', '供应商编码、名称、统一社会信用资料齐备', '通过'), ('C02合同编号', f'{CONTRACT_NO}与采购订单号可关联', '通过'),
    ('C03商品身份', f'{PRODUCT}、供应商货号{SUPPLIER_ITEM}、拟定SKU {SKU}一致', '通过'), ('C04首单数量', f'{ORDER_QTY}包，达到MOQ 6,000包', '通过'),
    ('C05订单倍数', f'{ORDER_QTY}/{PACKS_PER_CARTON}={CARTONS}箱，为整箱倍数', '通过'), ('C06价格条款', '含税33.90元/包、不含税30.00元/包明确', '通过'),
    ('C07税率', '增值税率13%，单位税额3.90元/包', '通过'), ('C08付款条款', '30%预付款+70%验收款', '通过'),
    ('C09交付日期', '2026-03-18送达华东中心仓', '通过'), ('C10保质期', '36个月且到货剩余比例≥90%', '通过'),
    ('C11质量协议', 'QA-2026-019已签署并覆盖批次追溯', '通过'), ('C12包装层级', '1箱=24包，销售单元与运输箱分离', '通过'),
    ('C13条码附件', '附件存在；正确性由G2独立复核', '通过'), ('C14发票类型', '13%增值税专用发票', '通过'),
    ('C15退换货条款', '质量缺陷批次的退货与销毁责任明确', '通过'), ('C16违约条款', '延期交付和错码赔付责任明确', '通过'),
    ('C17渠道授权', '线上4渠道与线下门店销售授权齐备', '通过'), ('C18预测确认', '28天首发预测已提供', '通过'),
]
ONLINE_FORECAST = [('官方商城/APP', 980), ('天猫旗舰店', 2080), ('京东自营店', 1690), ('抖音旗舰店', 1130)]
STORE_FORECAST = [('A类24店', 24, 21, 504), ('B类36店', 36, 16, 576), ('C类36店', 36, 12, 432)]
ONLINE_ALLOC = [('华东线上仓', 3500), ('华南线上仓', 2500), ('西南线上仓', 1200), ('华北线上仓', 800)]
STORE_ALLOC = [('A类门店', 24, 48, 1152), ('B类门店', 36, 36, 1296), ('C类门店', 36, 28, 1008)]
NON_SELL_ALLOC = [('质量留样', 240), ('营销样品', 200), ('损耗/检测预留', 104)]
ONLINE_FORECAST_TOTAL = sum(x[1] for x in ONLINE_FORECAST)
STORE_FORECAST_TOTAL = sum(x[3] for x in STORE_FORECAST)
FORECAST_28D = ONLINE_FORECAST_TOTAL + STORE_FORECAST_TOTAL
DAILY_FORECAST = FORECAST_28D / 28
ONLINE_ALLOC_TOTAL = sum(x[1] for x in ONLINE_ALLOC)
STORE_ALLOC_TOTAL = sum(x[3] for x in STORE_ALLOC)
NON_SELL_TOTAL = sum(x[1] for x in NON_SELL_ALLOC)
SELLABLE_ALLOC = ONLINE_ALLOC_TOTAL + STORE_ALLOC_TOTAL
COVERAGE_DAYS = SELLABLE_ALLOC / DAILY_FORECAST
# ============ EAN-13、跨库扫描与纠错 ============
def ean_calc(base12):
    odd = sum(int(d) for i, d in enumerate(base12) if i % 2 == 0)
    even = sum(int(d) for i, d in enumerate(base12) if i % 2 == 1)
    weighted = odd + 3 * even
    check = (10 - weighted % 10) % 10
    return odd, even, weighted, check, base12 + str(check)

UNIT_BASE = '697580130052'
CASE_BASE = '697580130053'
U_ODD, U_EVEN, U_WEIGHTED, U_CHECK, UNIT_EAN = ean_calc(UNIT_BASE)
C_ODD, C_EVEN, C_WEIGHTED, C_CHECK, CASE_EAN = ean_calc(CASE_BASE)
SCAN_ROWS = [
    ('ERP在售商品条码表', 2481236, 0), ('待审核新品申请池', 18942, 0), ('停用/归档条码池', 94318, 0),
    ('供应商货号映射表', 62407, 0), ('跨境保税商品池', 8264, 0), ('门店POS本地码表', 41209, 0), ('平台刊登草稿池', 5812, 0),
]
SCAN_TOTAL_ROWS = sum(x[1] for x in SCAN_ROWS)
COMPARISONS = SCAN_TOTAL_ROWS * 2
EXACT_CONFLICTS = sum(x[2] for x in SCAN_ROWS)
BARCODE_RECTIFY_HOURS = hours('2026-03-07 10:20', '2026-03-07 15:40')
# ============ 类目树、渠道映射与属性模板 ============
INTERNAL_LEAF = 'CAT-04-02-03-01'
INTERNAL_PATH = '母婴用品/婴童尿裤/婴儿纸尿裤/夜用透气纸尿裤'
CATEGORY_MAP = [
    ('官方商城/APP', 'OM-610204', '母婴用品>尿裤湿巾>婴儿纸尿裤>夜用纸尿裤', '一对多', '主叶子一对一；另入安睡夜用、M码精选2个导购合集', '通过'),
    ('天猫旗舰店', 'TM-520318', '母婴>婴童尿裤>纸尿裤>M码', '多对一', '夜用透气/超薄日用共用平台叶子；用场景和吸收量属性补偿', '通过'),
    ('京东自营店', 'JD-882104', '母婴>尿裤湿巾>婴儿纸尿裤>M码', '多对一', '粗叶子合并；用尺码、片数、芯体厚度属性补偿', '通过'),
    ('抖音旗舰店', 'DY-771206', '母婴亲子>婴童用品>纸尿裤>透气纸尿裤', '一对一', '平台叶子可直接承接', '通过'),
    ('门店POS', 'POS-04-02-03', '门店商品>纸品尿裤>婴儿纸尿裤>夜用', '一对一', '内部类目镜像映射', '通过'),
]
ATTRS = [
    ('R01', '必填', '商品中文名称', '棉朵云柔安睡婴儿纸尿裤M码52片', '合同/标签样张', '已填', ''), ('R02', '必填', '品牌', BRAND, '商标授权资料', '已填', ''),
    ('R03', '必填', '商品类型', '婴儿纸尿裤', '内部类目树', '已填', ''), ('R04', '必填', '尺码', 'M', '检测报告/标签样张', '已填', ''),
    ('R05', '必填', '适用体重', '6-11kg', '检测报告/标签样张', '已填', ''), ('R06', '必填', '片数', '52片', '合同/标签样张', '已填', ''),
    ('R07', '必填', '净含量/规格', '52片/包', '合同/标签样张', '已填', ''), ('R08', '必填', '执行标准', 'GB/T 28004.1-2021', '检测报告TR-260218-DIA52', '已填', ''),
    ('R09', '必填', '卫生标准', '一次性使用卫生用品卫生标准（按有效版本核验）', '卫生指标报告HY-260220-118', '已填', ''), ('R10', '必填', '保质期', '36个月', '合同/标签样张', '已填', ''),
    ('R11', '必填', '批次喷码规则', 'YYYYMMDD+线体+批次', '批次追溯声明TRB-260215-02', '已填', ''), ('R12', '必填', '产地', '浙江省杭州市', '供应商资料/标签样张', '已填', ''),
    ('R13', '必填', '供应商', SUPPLIER, '合同/营业执照', '已填', ''), ('R14', '必填', '材质构成', '无纺布、高分子吸收树脂、绒毛浆、透气膜、橡筋', '成品检测报告', '已填', ''),
    ('R15', '必填', '中文标签样张', 'IMG-BBDIA-M52-LBL-V3', '标签样张', '已填', ''), ('R16', '必填', '售后规则', '未开封7天无理由；开封质量问题按售后政策', '售后政策', '已填', ''),
    ('O01', '选填', '系列名称', '云柔安睡', '品牌资料', '已填', ''), ('O02', '选填', '香型', '无香', '成品检测报告', '已填', ''),
    ('O03', '选填', '包装主色', '云朵白+浅蓝', '图片包', '已填', ''), ('O04', '选填', '核心卖点1', '轻薄芯体', '检测报告/页面草案', '已填', ''),
    ('O05', '选填', '核心卖点2', '3D柔压表层', '产品资料', '已填', ''), ('O06', '选填', '使用场景', '夜间/长时间更换间隔', '吸收性能报告', '已填', ''),
    ('O07', '选填', '尿显提示', '有', '标签样张', '已填', ''), ('O08', '选填', '腰围类型', '弹力腰围', '产品资料', '已填', ''),
    ('O09', '选填', '门店导购一句话卖点', '', '待零售运营补充', '未填', '非阻断'), ('O10', '选填', '会员试用装关联SKU', '', '待会员运营确认', '未填', '非阻断'),
    ('C01', '条件必填', '护肤成分宣称对应成分声明', '柔润护肤表层；成分声明已附', '成品检测报告', '已填', '触发'), ('C02', '条件必填', '吸收量/时长宣称对应检测依据', '夜间安睡12小时；吸收性能报告已附', 'ABS-260221-52M', '已填', '触发'),
    ('C03', '条件必填', '跨境销售对应备案/通关字段', '不适用（不跨境）', '-', '不适用', '未触发'), ('C04', '条件必填', '消毒/医护级宣称对应许可证据', '不适用（无该宣称）', '-', '不适用', '未触发'),
    ('C05', '条件必填', '环保包装宣称对应认证依据', '外箱30%再生纸浆；认证已附', 'RC-260311-04', '已填', '触发；初始缺失后补齐'), ('C06', '条件必填', '门店销售对应POS尺寸重量', '单包0.34kg；箱规24包；箱尺寸42×31×36cm', 'LOG-260310-08', '已填', '触发'),
    ('C07', '条件必填', '组合装/赠品装对应组件明细', '不适用（单品销售）', '-', '不适用', '未触发'), ('C08', '条件必填', '敏感肌/低敏宣称对应试验证据', '皮肤刺激性/斑贴试验已附', 'DERM-260122-07', '已填', '触发；初始缺失后补齐'),
]
REQ_N = sum(1 for x in ATTRS if x[1] == '必填')
OPT_N = sum(1 for x in ATTRS if x[1] == '选填')
COND_N = sum(1 for x in ATTRS if x[1] == '条件必填')
COND_TRIGGERED = [x for x in ATTRS if x[1] == '条件必填' and x[5] == '已填']
COND_NA = [x for x in ATTRS if x[1] == '条件必填' and x[5] == '不适用']
MANDATORY_APPLICABLE = REQ_N + len(COND_TRIGGERED)
INITIAL_MISSING = ['C05环保包装认证依据', 'C08敏感肌斑贴试验证据']
INITIAL_MANDATORY_DONE = MANDATORY_APPLICABLE - len(INITIAL_MISSING)
OPT_FILLED = sum(1 for x in ATTRS if x[1] == '选填' and x[5] == '已填')
TOTAL_FILLED = REQ_N + len(COND_TRIGGERED) + OPT_FILLED
FILL_RATE = TOTAL_FILLED / len(ATTRS) * 100
EVIDENCE = [
    ('E01营业执照', 'SUP-BIZ-203105', '2031-05-31', '有效'), ('E02质量协议', 'QA-2026-019', '2027-12-31', '有效'),
    ('E03成品检测报告', 'TR-260218-DIA52', '2027-02-20', '有效'), ('E04卫生指标报告', 'HY-260220-118', '2027-02-20', '有效'),
    ('E05皮肤刺激性/斑贴试验', 'DERM-260122-07', '2027-01-22', '有效'), ('E06吸收性能报告', 'ABS-260221-52M', '2027-02-21', '有效'),
    ('E07中文标签样张', 'IMG-BBDIA-M52-LBL-V3', '版本受控', '有效'), ('E08条码确认函', 'BC-260307-01', '长期留档', '有效'),
    ('E09环保包装认证', 'RC-260311-04', '2028-03-10', '有效'), ('E10商品图片包', 'IMG-260309-12P', '版本受控', '有效'),
    ('E11物流尺寸重量确认', 'LOG-260310-08', '版本受控', '有效'), ('E12批次追溯声明', 'TRB-260215-02', '2027-02-15', '有效'),
]
# ============ 价格、毛利、门禁、版本与发布 ============
STANDARD_PRICE = 79.90
PROMO_PRICE = 69.90
STANDARD_NET_PRICE = STANDARD_PRICE / (1 + TAX_RATE)
PROMO_NET_PRICE = PROMO_PRICE / (1 + TAX_RATE)
STANDARD_MARGIN = (STANDARD_NET_PRICE - NET_UNIT) / STANDARD_NET_PRICE * 100
PROMO_MARGIN = (PROMO_NET_PRICE - NET_UNIT) / PROMO_NET_PRICE * 100
MARGIN_FLOOR = 45.0
ATTR_RECTIFY_HOURS = hours('2026-03-10 16:30', '2026-03-12 10:15')
FINAL_SCHEDULE_AT = '2026-03-16 18:00'
LEAD_TO_SCHEDULE_HOURS = hours('2026-03-06 09:30', FINAL_SCHEDULE_AT)
LEAD_TO_SALE_HOURS = hours('2026-03-06 09:30', TARGET_SALE_AT)
SCHEDULE_BUFFER_HOURS = hours(FINAL_SCHEDULE_AT, TARGET_SALE_AT)
PROMO_WINDOW_HOURS = hours(TARGET_SALE_AT, '2026-04-03 22:00')
GATES = [
    ('G1', '合同与供应商条款', '采购经理', '2026-03-06 14:00', '通过', '18/18项检查合格，无退回'),
    ('G2', '条码与编码唯一性', '数据治理专员', '2026-03-07 16:10', '整改后通过', '10:20因错码退回；15:40补正；扫描冲突0'),
    ('G3', '类目树与渠道映射', '类目运营经理', '2026-03-09 11:00', '通过', '5/5销售通道落叶子，映射冲突0'),
    ('G4', '属性与证据链', '质量合规经理', '2026-03-12 10:15', '整改后通过', '3月10日因2项条件证据缺失退回；补齐后21/21'),
    ('G5', '价格库存物流商务', '财务/供应链联合节点', '2026-03-13 15:30', '通过', '毛利51.5%高于45%，覆盖43.4天在21~45天'),
    ('G6', '发布模拟与最终排定', '主数据管家', FINAL_SCHEDULE_AT, '通过', '100/100端点模拟成功，内容检查27/27'),
]
APPROVAL_FLOW = [
    ('2026-03-06 09:30', '提交申请', '品类经理', '创建v0.1并提交G1'),
    ('2026-03-06 14:00', 'G1通过', '采购经理', '合同条款18/18合格'),
    ('2026-03-07 10:20', 'G2退回', '数据治理专员', '合同附件条码末位4与重算6不一致'),
    ('2026-03-07 15:40', 'G2补证', '供应商质量联络人', '提交条码确认函BC-260307-01'),
    ('2026-03-07 16:10', 'G2通过', '数据治理专员', 'EAN算法、层级、唯一性全部通过'),
    ('2026-03-09 11:00', 'G3通过', '类目运营经理', '5个销售通道叶子类目映射完成'),
    ('2026-03-10 16:30', 'G4退回', '质量合规经理', '环保包装认证与敏感肌斑贴试验证据缺失'),
    ('2026-03-12 10:15', 'G4通过', '质量合规经理', '2项证据补齐，适用必填21/21'),
    ('2026-03-13 15:30', 'G5通过', '财务/供应链联合节点', '毛利、库存、预测覆盖、物流容量达标'),
    ('2026-03-16 18:00', 'G6通过并排定', '主数据管家', 'v1.1排定2026-03-20 10:00可售'),
]
VERSION_BASE = [
    ('v0.1', '2026-03-06 09:30', '品类经理', '新建草稿', 68), ('v0.2', '2026-03-07 15:40', '数据治理专员', '条码纠错与确认函挂接', 2),
    ('v0.3', '2026-03-09 11:00', '类目运营经理', '内部叶子与5通道映射', 7), ('v0.4', '2026-03-12 10:15', '质量合规经理', '2项条件证据补齐', 4),
    ('v1.0', '2026-03-13 15:30', '财务/供应链联合节点', '价格库存商务批准', 9), ('v1.1', FINAL_SCHEDULE_AT, '主数据管家', '发布排定与生效窗口', 6),
]
VERSIONS = []
for ver, ts, actor, summary, changed in VERSION_BASE:
    digest = hashlib.sha256(f'{SKU}|{ver}|{ts}|{summary}'.encode()).hexdigest()[:12]
    VERSIONS.append((ver, ts, actor, summary, changed, digest))
STORE_COUNT = sum(x[1] for x in STORE_ALLOC)
ENDPOINT_TOTAL = len(ONLINE_FORECAST) + STORE_COUNT
ENDPOINTS = []
for ch, _ in ONLINE_FORECAST:
    ENDPOINTS.append(('线上渠道', ch, ch, 1, '通过', '27/27', PROMO_PRICE, '库存同步成功'))
for cls, cnt, per_store, total in STORE_ALLOC:
    for i in range(1, cnt + 1):
        ENDPOINTS.append(('门店POS', f'{cls[0]}类门店-{i:02d}', '门店POS', 1, '通过', '27/27', PROMO_PRICE, f'首批{per_store}包'))
assert len(ENDPOINTS) == ENDPOINT_TOTAL == 100
# ============ 机械勾稽断言 ============
assert ORDER_QTY % PACKS_PER_CARTON == 0 and CARTONS == 500
assert r2(NET_AMOUNT) == 360000 and r2(VAT_AMOUNT) == 46800 and r2(GROSS_AMOUNT) == 406800
assert r2(DEPOSIT) == 122040 and r2(BALANCE_PAYMENT) == 284760 and r2(DEPOSIT + BALANCE_PAYMENT) == r2(GROSS_AMOUNT)
assert UNIT_EAN == '6975801300526' and (U_ODD, U_EVEN, U_WEIGHTED, U_CHECK) == (27, 19, 84, 6)
assert CASE_EAN == '6975801300533' and (C_ODD, C_EVEN, C_WEIGHTED, C_CHECK) == (27, 20, 87, 3)
assert SCAN_TOTAL_ROWS == 2712188 and COMPARISONS == 5424376 and EXACT_CONFLICTS == 0
assert (REQ_N, OPT_N, COND_N, len(ATTRS)) == (16, 10, 8, 34)
assert len(COND_TRIGGERED) == 5 and len(COND_NA) == 3 and MANDATORY_APPLICABLE == 21
assert INITIAL_MANDATORY_DONE == 19 and OPT_FILLED == 8 and TOTAL_FILLED == 29 and len(EVIDENCE) == 12
assert ONLINE_ALLOC_TOTAL == 8000 and STORE_ALLOC_TOTAL == 3456 and NON_SELL_TOTAL == 544
assert SELLABLE_ALLOC == 11456 and ONLINE_ALLOC_TOTAL + STORE_ALLOC_TOTAL + NON_SELL_TOTAL == ORDER_QTY
assert FORECAST_28D == 7392 and DAILY_FORECAST == 264 and r1(COVERAGE_DAYS) == 43.4
assert r2(STANDARD_MARGIN) == 57.57 and r2(PROMO_MARGIN) == 51.50 and PROMO_MARGIN >= MARGIN_FLOOR
assert r2(BARCODE_RECTIFY_HOURS) == 5.33 and ATTR_RECTIFY_HOURS == 41.75
assert LEAD_TO_SCHEDULE_HOURS == 248.5 and LEAD_TO_SALE_HOURS == 336.5 and SCHEDULE_BUFFER_HOURS == 88.0 and PROMO_WINDOW_HOURS == 348.0
# ============ 附件01 采购合同与商业条款 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '合同核心条款'
kv_sheet(ws, f'{BRAND} · 附件01 采购合同核心条款（{CONTRACT_NO}）', [
    ('新品申请', f'{APP_NO}；2026-03-06 09:30提交；目标可售{TARGET_SALE_AT}。'),
    ('商品', f'{PRODUCT}；拟定SKU={SKU}；供应商货号{SUPPLIER_ITEM}。'),
    ('供应商', f'{SUPPLIER_CODE} {SUPPLIER}。'),
    ('首单', f'{ORDER_QTY:,}包；箱规{PACKS_PER_CARTON}包/箱；合计{CARTONS}箱。'),
    ('价格税率', f'含税{GROSS_UNIT:.2f}元/包=不含税{NET_UNIT:.2f}+13%增值税{VAT_UNIT:.2f}。'),
    ('付款', f'30%预付款{DEPOSIT:,.0f}元+70%验收款{BALANCE_PAYMENT:,.0f}元。'),
    ('保质期', f'生产{PROD_DATE}，到期{EXPIRY_DATE}；到货{INBOUND_DATE}剩余{REMAIN_DAYS}/{SHELF_DAYS}天={REMAIN_PCT:.1f}%。'),
])
ws = wb.create_sheet('首单价格测算')
rows = [('首单数量', ORDER_QTY, '包'), ('箱规', PACKS_PER_CARTON, '包/箱'), ('箱数', CARTONS, '箱'), ('不含税单价', NET_UNIT, '元/包'),
        ('单位税额', VAT_UNIT, '元/包'), ('含税单价', GROSS_UNIT, '元/包'), ('不含税金额', NET_AMOUNT, '元'), ('进项税额', VAT_AMOUNT, '元'),
        ('含税金额', GROSS_AMOUNT, '元'), ('预付款30%', DEPOSIT, '元'), ('验收款70%', BALANCE_PAYMENT, '元')]
fill_sheet(ws, '首单金额与付款勾稽', ['项目', '数值', '单位/口径'], rows, [24, 18, 48])
ws = wb.create_sheet('商业检查清单')
fill_sheet(ws, 'G1商业条款18项检查', ['检查项', '证据/规则', '结论'], COMMERCIAL_CHECKS, [22, 86, 12])
ws = wb.create_sheet('交付物流与预测')
rows = [('单箱尺寸', '42×31×36cm', '物流确认LOG-260310-08'), ('单箱体积', CARTON_VOLUME, 'm³/箱'), ('总体积', TOTAL_VOLUME, 'm³/500箱'),
        ('单箱毛重', 8.8, 'kg/箱'), ('总毛重', TOTAL_WEIGHT, 'kg'), ('托盘装载', f'{PALLETS}托×{CARTONS_PER_PALLET}箱={PALLETS * CARTONS_PER_PALLET}箱', '整托'),
        ('线上28天预测', ONLINE_FORECAST_TOTAL, '包'), ('门店28天预测', STORE_FORECAST_TOTAL, '包'), ('合计28天预测', FORECAST_28D, '包'), ('日均需求', DAILY_FORECAST, '包/天')]
fill_sheet(ws, '交付、物流容量与28天需求预测', ['项目', '数值', '说明'], rows, [24, 30, 58])
save(wb, ATT, '附件01_采购合同与商业条款.xlsx')
# ============ 附件02 条码与编码唯一性核验 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = 'EAN13校验算法'
digit_rows = []
for label, base, odd, even, weighted, check, full in [
    ('销售单元', UNIT_BASE, U_ODD, U_EVEN, U_WEIGHTED, U_CHECK, UNIT_EAN), ('运输箱', CASE_BASE, C_ODD, C_EVEN, C_WEIGHTED, C_CHECK, CASE_EAN)]:
    digit_rows += [(label, i + 1, d, 1 if i % 2 == 0 else 3, int(d) * (1 if i % 2 == 0 else 3), '') for i, d in enumerate(base)]
    digit_rows.append((label, '汇总', f'奇数位和{odd}', f'偶数位和{even}', f'加权和{weighted}', f'校验位{check}；完整码{full}'))
fill_sheet(ws, 'EAN-13逐位权重与校验位复算', ['对象', '位置', '数字/汇总', '权重/口径', '加权值/结果', '结论'], digit_rows, [12, 10, 18, 16, 16, 46])
ws = wb.create_sheet('包装层级编码')
fill_sheet(ws, '销售单元与运输箱编码层级', ['层级', '编码', '换算', '用途', '禁止事项'],
           [('销售单元', UNIT_EAN, '1包', 'POS扫码、线上订单履约、消费者识别', '不得用箱码替代'),
            ('运输箱', CASE_EAN, f'1箱={PACKS_PER_CARTON}包', '仓配收货、托盘扫描、门店补货', '不得作为零售单元上架')], [14, 20, 18, 54, 38])
ws = wb.create_sheet('跨库唯一性扫描')
rows = [(name, cnt, conflict, '销售单元+箱码各比对一轮') for name, cnt, conflict in SCAN_ROWS]
rows.append(('合计', SCAN_TOTAL_ROWS, EXACT_CONFLICTS, f'总比对{COMPARISONS:,}次'))
fill_sheet(ws, '7个库表跨库唯一性扫描', ['库表', '扫描行数', '精确冲突', '口径'], rows, [34, 16, 12, 46])
ws = wb.create_sheet('错码纠错')
fill_sheet(ws, '合同附件错码发现与供应商纠正闭环', ['时点', '事件', '证据', '结论'],
           [('2026-03-06 09:30', '合同附件随申请提交，销售单元码写作6975801300524', '合同附件扫描件', '待G2核验'),
            ('2026-03-07 10:20', '按前12位697580130052重算校验位应为6，末位4不匹配', 'EAN-13算法复算表', 'G2退回'),
            ('2026-03-07 15:40', f'供应商确认正确码为{UNIT_EAN}', '条码确认函BC-260307-01', '补正完成'),
            ('2026-03-07 16:10', '算法、层级、跨库唯一性复核通过', '数据治理复核记录', 'G2通过'),
            ('防呆提示', '近邻码6975801300534未入库且自身校验位非法', '录入风险清单', '不计冲突，保留提示')], [20, 78, 36, 28])
save(wb, ATT, '附件02_条码与编码唯一性核验.xlsx')
# ============ 附件03 类目树与渠道映射 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '内部类目树'
fill_sheet(ws, '内部类目树层级路径', ['层级', '编码', '名称', '说明'],
           [('L1', 'CAT-04', '母婴用品', '品牌主数据一级类目'), ('L2', 'CAT-04-02', '婴童尿裤', '尿裤湿巾业务二级类目'),
            ('L3', 'CAT-04-02-03', '婴儿纸尿裤', '按产品形态划分'), ('L4叶子', INTERNAL_LEAF, '夜用透气纸尿裤', '本商品归属叶子；承接34项属性模板')], [12, 20, 28, 70])
ws = wb.create_sheet('渠道类目映射')
fill_sheet(ws, '5个销售通道叶子类目映射', ['销售通道', '目标节点', '平台类目路径', '映射类型', '规则/补偿', '结论'], CATEGORY_MAP, [18, 16, 54, 12, 72, 10])
ws = wb.create_sheet('映射规则库')
fill_sheet(ws, '一对一、一对多、多对一映射规则', ['规则', '定义', '本题应用', '优先级/边界'],
           [('一对一', '一个内部叶子只映射一个外部叶子', '门店POS、抖音', '最高优先级；不得同时挂多个主类目'),
            ('一对多', '一个内部叶子在主类目外进入多个导购/曝光合集', '官方商城主叶子+安睡夜用+M码精选', '导购合集不改变主类目；库存与价格仍按同一SKU'),
            ('多对一', '多个内部叶子因平台粒度较粗映射到同一外部叶子', '天猫/京东通用纸尿裤叶子承接夜用透气与超薄日用', '必须用尺码、场景、吸收量、厚度等必填属性补偿'),
            ('叶子约束', '所有销售通道主类目必须落到叶子节点', '5/5通道已满足', '中间节点挂载直接阻断'),
            ('冲突处理', '跨通道回指不同内部叶子时以商品关键属性复核', '本题冲突0；人工复核2个多对一通道', '复核结果需写入版本留痕')], [14, 52, 56, 60])
ws = wb.create_sheet('属性继承与补偿')
fill_sheet(ws, '类目属性继承与多对一补偿', ['来源', '数量/内容', '本题结论'],
           [('内部叶子模板', '纸尿裤34项=必填16+选填10+条件必填8', '全部继承到新品建档'),
            ('多对一补偿属性', '尺码=M、适用体重6-11kg、夜用场景、52片、吸收时长12小时、芯体结构', '用于天猫/京东粗叶子下的搜索与筛选'),
            ('映射覆盖', '5/5销售通道主类目落叶子', '覆盖率100%'),
            ('映射冲突', '0项', '无跨通道回指冲突')], [22, 76, 62])
save(wb, ATT, '附件03_类目树与渠道映射.xlsx')
# ============ 附件04 属性模板与证照证据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '类目差异模板对比'
fill_sheet(ws, '类目差异化属性模板对比', ['类目', '总项数', '必填', '选填', '条件必填', '差异示例'],
           [('婴儿纸尿裤', 34, 16, 10, 8, '尺码、适用体重、片数、吸收量/时长、敏感肌宣称证据'),
            ('婴幼儿配方奶粉', 41, 23, 8, 10, '段位、配料表、营养成分、注册/备案、冲调说明、进口通关'),
            ('婴童洗护', 36, 18, 10, 8, '化妆品备案、全成分、适用年龄、微生物限值、功效宣称证据')], [22, 12, 10, 10, 12, 88])
ws = wb.create_sheet('属性模板明细')
fill_sheet(ws, '纸尿裤模板34项属性明细（最终状态）', ['编号', '属性类型', '字段', '最终值', '证据/来源', '状态', '备注'], ATTRS, [10, 12, 30, 56, 34, 12, 34])
ws = wb.create_sheet('条件必填触发')
cond_rows = [(x[0], x[2], x[6], x[3], x[4], x[5]) for x in ATTRS if x[1] == '条件必填']
fill_sheet(ws, '8条条件必填触发规则与适用结果', ['编号', '条件字段', '触发口径', '最终值', '证据', '状态'], cond_rows, [10, 42, 22, 62, 30, 14])
ws = wb.create_sheet('证据链核验')
fill_sheet(ws, '12份证据有效性与用途', ['证据', '编号/版本', '有效期/控制口径', '结论'], EVIDENCE, [34, 30, 28, 12])
ws = wb.create_sheet('整改闭环')
fill_sheet(ws, 'G4属性证据退回与整改闭环', ['节点', '事实', '数量/口径', '结论'],
           [('首次核验', '2026-03-10 16:30，适用必填只完成19/21', '缺环保包装认证依据、敏感肌斑贴试验证据', '退回'),
            ('补齐动作', '供应商与质量合规在2026-03-12前补齐C05/C08证据', '2项条件证据', '完成'),
            ('最终核验', f'适用必填{MANDATORY_APPLICABLE}/{MANDATORY_APPLICABLE}=100%，选填{OPT_FILLED}/{OPT_N}，总填充{TOTAL_FILLED}/{len(ATTRS)}={FILL_RATE:.1f}%', '12/12证据有效', '通过'),
            ('非阻断缺口', '门店导购一句话卖点、会员试用装关联SKU为空', '2项均为选填', '可售后优化')], [18, 82, 46, 24])
save(wb, ATT, '附件04_属性模板与证照证据.xlsx')
# ============ 附件05 六门禁审批与发布参数 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '六门禁规则'
fill_sheet(ws, '从采购合同到可售状态的六门禁规则', ['门禁', '核验对象', '硬规则', '责任角色', '通过证据'],
           [('G1', '合同与供应商条款', '18项商业条款齐备；首单、MOQ、倍数、付款、保质期明确', '采购经理', '合同/订单/质量协议'),
            ('G2', '条码与编码唯一性', 'EAN-13校验位正确；包装层级不混用；跨库精确冲突为0', '数据治理专员', '算法复算+扫描报告+确认函'),
            ('G3', '类目树与渠道映射', '内部叶子明确；5个销售通道均落叶子；映射规则留痕', '类目运营经理', '类目映射表'),
            ('G4', '属性与证据链', '适用必填100%；触发条件必填有证据；证据有效', '质量合规经理', '属性模板+证据链'),
            ('G5', '价格库存物流商务', '首发毛利≥45%；库存勾稽闭合；覆盖21~45天；物流容量可履约', '财务/供应链联合节点', '价格测算+库存分配'),
            ('G6', '发布模拟与最终排定', '100个端点模拟成功；内容检查27/27；审批链与生效窗口完整', '主数据管家', '发布模拟+版本留痕')], [10, 26, 82, 24, 44])
ws = wb.create_sheet('审批执行流水')
fill_sheet(ws, '审批、退回与整改执行流水', ['时间', '动作', '责任角色', '留痕摘要'], APPROVAL_FLOW, [20, 22, 28, 92])
ws = wb.create_sheet('版本留痕')
fill_sheet(ws, '主数据版本留痕（v0.1~v1.1）', ['版本', '时间', '操作者', '差异摘要', '变更字段数', '审计摘要哈希'], VERSIONS, [10, 20, 28, 52, 12, 20])
ws = wb.create_sheet('生效与发布矩阵')
fill_sheet(ws, '生效时间窗、库存分配与发布覆盖', ['对象', '数量/时间', '勾稽/规则'],
           [('线上可售分配', ONLINE_ALLOC_TOTAL, '华东3,500+华南2,500+西南1,200+华北800'),
            ('门店可售分配', STORE_ALLOC_TOTAL, 'A类1,152+B类1,296+C类1,008'),
            ('非售样本/预留', NON_SELL_TOTAL, '质量留样240+营销样品200+损耗/检测预留104'),
            ('首单闭合', ORDER_QTY, f'{ONLINE_ALLOC_TOTAL}+{STORE_ALLOC_TOTAL}+{NON_SELL_TOTAL}=12,000'),
            ('需求覆盖', f'{COVERAGE_DAYS:.1f}天', f'可售{SELLABLE_ALLOC}/日均{DAILY_FORECAST:.0f}，门禁21~45天'),
            ('可售生效', TARGET_SALE_AT, f'排定后缓冲{SCHEDULE_BUFFER_HOURS:.0f}小时'),
            ('首发价窗口', f'{TARGET_SALE_AT}~2026-04-03 22:00', f'{PROMO_PRICE:.2f}元，持续{PROMO_WINDOW_HOURS:.0f}小时后回79.90元')], [24, 34, 92])
ws = wb.create_sheet('端点模拟明细')
fill_sheet(ws, '100个发布端点G6模拟明细', ['端点类型', '端点', '销售通道', '模拟批次数', '发布结果', '内容检查', '价格', '库存同步'], ENDPOINTS, [12, 24, 18, 12, 12, 12, 12, 24])
ws = wb.create_sheet('监控与回退')
fill_sheet(ws, '上线监控指标与单商品回退预案', ['事项', '阈值/动作', '责任方', '恢复条件'],
           [('可售状态一致性', '4线上+96门店=100/100一致', '主数据管家', '不一致端点修复并重新模拟'),
            ('价格一致性', '首发价69.90元；窗口结束自动回79.90元；不一致为0', '电商运营/零售运营', '价格版本重新发布'),
            ('库存同步成功率', '≥99.5%；覆盖跌破21天预警', '供应链计划', '库存同步恢复且覆盖回区间'),
            ('订单条码映射成功率', '100%映射到6975801300526销售单元', '数据治理专员', '错码清理并回归G2'),
            ('高危质量客诉', '24小时响应100%；任一高危事件触发复核', '质量合规经理', '质量复核关闭'),
            ('单商品回退', '异常15分钟内冻结SKU并回到“已批准不可售”', '主数据管家', '只重走受影响门禁，不套用批量导入错误行机制')], [24, 70, 24, 52])
save(wb, ATT, '附件05_六门禁审批与发布参数.xlsx')
# ============ 交付物：单品建档与可售门禁评审 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '建档总览'
kv_sheet(ws, f'{BRAND} · {PRODUCT}主数据建档与可售门禁评审（{APP_NO}）', [
    ('最终结论', f'六门禁全部通过；允许{TARGET_SALE_AT}以v1.1进入可售状态。'),
    ('商品身份', f'SKU={SKU}；销售单元EAN-13={UNIT_EAN}；箱码{CASE_EAN}；1箱={PACKS_PER_CARTON}包。'),
    ('商业勾稽', f'{ORDER_QTY:,}包/{CARTONS}箱；不含税{NET_AMOUNT:,.0f}+税额{VAT_AMOUNT:,.0f}=含税{GROSS_AMOUNT:,.0f}元。'),
    ('属性证据', f'适用必填{MANDATORY_APPLICABLE}/{MANDATORY_APPLICABLE}；证据{len(EVIDENCE)}/{len(EVIDENCE)}有效；总填充{TOTAL_FILLED}/{len(ATTRS)}={FILL_RATE:.1f}%。'),
    ('发布覆盖', f'{ENDPOINT_TOTAL}个端点=4线上+{STORE_COUNT}门店，模拟{ENDPOINT_TOTAL}/{ENDPOINT_TOTAL}成功。'),
    ('整改闭环', f'G2错码整改{BARCODE_RECTIFY_HOURS:.2f}小时；G4证据整改{ATTR_RECTIFY_HOURS:.2f}小时；共2次退回。'),
])
ws = wb.create_sheet('合同商业核验')
fill_sheet(ws, '合同、金额、付款、保质期与物流核验', ['主题', '计算/证据', '结论'],
           [('首单箱规', f'{ORDER_QTY}/{PACKS_PER_CARTON}={CARTONS}箱', '闭合'), ('金额', f'{NET_AMOUNT:,.0f}+{VAT_AMOUNT:,.0f}={GROSS_AMOUNT:,.0f}元', '闭合'),
            ('付款', f'{DEPOSIT:,.0f}+{BALANCE_PAYMENT:,.0f}={GROSS_AMOUNT:,.0f}元', '闭合'),
            ('保质期', f'{REMAIN_DAYS}/{SHELF_DAYS}天={REMAIN_PCT:.1f}%≥90%', '通过'),
            ('物流', f'{TOTAL_VOLUME:.3f}m³；{TOTAL_WEIGHT:,.0f}kg；{PALLETS}托×{CARTONS_PER_PALLET}箱', '可履约')], [22, 82, 18])
ws = wb.create_sheet('条码编码唯一性')
fill_sheet(ws, 'EAN-13算法、层级、唯一性与纠错结论', ['项目', '结果', '审计说明'],
           [('销售单元算法', f'{U_ODD}+3×{U_EVEN}={U_WEIGHTED}；校验位{U_CHECK}；完整码{UNIT_EAN}', '通过'),
            ('箱码算法', f'{C_ODD}+3×{C_EVEN}={C_WEIGHTED}；校验位{C_CHECK}；完整码{CASE_EAN}', '通过'),
            ('跨库扫描', f'{SCAN_TOTAL_ROWS:,}行×2个码={COMPARISONS:,}次比对；冲突{EXACT_CONFLICTS}', '通过'),
            ('错码整改', f'6975801300524→{UNIT_EAN}；{BARCODE_RECTIFY_HOURS:.2f}小时补正', '闭环')], [22, 82, 28])
ws = wb.create_sheet('类目映射方案')
fill_sheet(ws, '内部叶子到5个销售通道的映射方案', ['销售通道', '目标节点', '平台路径', '映射类型', '补偿/规则', '结论'], CATEGORY_MAP, [18, 16, 54, 12, 72, 10])
ws = wb.create_sheet('属性证据链')
fill_sheet(ws, '属性完成率、条件触发与证据有效性', ['指标', '数值', '口径/结论'],
           [('模板结构', '34=16必填+10选填+8条件必填', '纸尿裤类目模板'), ('条件触发', '5触发/3未触发', '适用必填=16+5=21'),
            ('初始完成', f'{INITIAL_MANDATORY_DONE}/{MANDATORY_APPLICABLE}', '缺2项条件证据，G4退回'), ('最终完成', f'{MANDATORY_APPLICABLE}/{MANDATORY_APPLICABLE}=100%', '整改后通过'),
            ('总填充率', f'{TOTAL_FILLED}/{len(ATTRS)}={FILL_RATE:.1f}%', '2个未填项均为选填非阻断'), ('证据有效性', '12/12', '全部有效')], [24, 34, 72])
ws = wb.create_sheet('价格库存物流')
fill_sheet(ws, '价格毛利、库存分配、预测覆盖与物流结论', ['项目', '计算', '结论'],
           [('标准价毛利', f'79.90/1.13={STANDARD_NET_PRICE:.2f}；({STANDARD_NET_PRICE:.2f}-30)/{STANDARD_NET_PRICE:.2f}={STANDARD_MARGIN:.1f}%', '通过'),
            ('首发价毛利', f'69.90/1.13={PROMO_NET_PRICE:.2f}；({PROMO_NET_PRICE:.2f}-30)/{PROMO_NET_PRICE:.2f}={PROMO_MARGIN:.1f}%≥45%', '通过'),
            ('库存闭合', f'12,000=线上{ONLINE_ALLOC_TOTAL}+门店{STORE_ALLOC_TOTAL}+非售{NON_SELL_TOTAL}', '闭合'),
            ('覆盖天', f'{SELLABLE_ALLOC}/({FORECAST_28D}/28)={COVERAGE_DAYS:.1f}天', '21~45天区间内'),
            ('物流', f'{TOTAL_VOLUME:.3f}m³，{TOTAL_WEIGHT:,.0f}kg，{PALLETS}托', '可履约')], [22, 94, 24])
ws = wb.create_sheet('六门禁审批结论')
fill_sheet(ws, 'G1~G6逐项审批结论', ['门禁', '对象', '责任角色', '完成时间', '结论', '证据/说明'], GATES, [10, 28, 26, 20, 16, 72])
ws = wb.create_sheet('版本生效窗口')
fill_sheet(ws, '版本留痕、状态机与生效时间窗', ['项目', '内容', '审计结论'],
           [('版本链', 'v0.1草稿→v0.2条码纠错→v0.3类目映射→v0.4证据补齐→v1.0商务批准→v1.1发布排定', '6版完整'),
            ('审批链', '采购、数据治理、类目运营、质量合规、财务/供应链联合节点、主数据管家', '6角色签署'),
            ('状态机', '草稿→审核中→退回整改→已批准→已排定→可售', '禁止直接改已生效关键字段'),
            ('排定缓冲', f'{FINAL_SCHEDULE_AT}排定，距开售{SCHEDULE_BUFFER_HOURS:.0f}小时', '满足T-48h最低缓冲'),
            ('价格窗口', f'{TARGET_SALE_AT}~2026-04-03 22:00首发价{PROMO_PRICE:.2f}元，{PROMO_WINDOW_HOURS:.0f}小时后回79.90元', '窗口明确')], [22, 104, 36])
ws = wb.create_sheet('发布监控回退')
fill_sheet(ws, '发布模拟、上线监控与单商品回退', ['项目', '基线/阈值', '处置'],
           [('发布端点', f'{ENDPOINT_TOTAL}/{ENDPOINT_TOTAL}成功=4线上+{STORE_COUNT}门店', '任一端点失败不得开售'),
            ('内容检查', '27/27通过', '标题、图片、类目、条码、价格、库存、售后全量核对'),
            ('监控指标', '可售状态100%、价格一致100%、库存同步≥99.5%、订单条码映射100%、高危客诉24h响应100%', '日报监控'),
            ('回退动作', '异常15分钟内冻结SKU并回到“已批准不可售”', '修复后只重走受影响门禁'),
            ('场景边界', '本方案是单个新品端到端建档', '不套用Excel批量导入或批量错误行隔离机制')], [24, 94, 58])
save(wb, DEL, '云柔安睡纸尿裤M52主数据建档与可售门禁评审.xlsx')
# ============ stats.json ============
stats = OrderedDict([
    ('application_no', APP_NO), ('contract_no', CONTRACT_NO), ('brand', BRAND), ('sku', SKU), ('product', PRODUCT),
    ('supplier', OrderedDict([('code', SUPPLIER_CODE), ('name', SUPPLIER), ('supplier_item', SUPPLIER_ITEM)])),
    ('contract', OrderedDict([
        ('order_qty_packs', ORDER_QTY), ('packs_per_carton', PACKS_PER_CARTON), ('cartons', CARTONS),
        ('net_unit_yuan', NET_UNIT), ('vat_unit_yuan', VAT_UNIT), ('gross_unit_yuan', GROSS_UNIT),
        ('net_amount_yuan', r2(NET_AMOUNT)), ('vat_amount_yuan', r2(VAT_AMOUNT)), ('gross_amount_yuan', r2(GROSS_AMOUNT)),
        ('deposit_yuan', r2(DEPOSIT)), ('balance_payment_yuan', r2(BALANCE_PAYMENT)),
        ('identity', '12000*30=360000; 12000*3.9=46800; 360000+46800=406800; 122040+284760=406800'),
        ('shelf_days', SHELF_DAYS), ('remaining_days_at_inbound', REMAIN_DAYS), ('remaining_pct', r1(REMAIN_PCT)),
        ('total_volume_m3', round(TOTAL_VOLUME, 3)), ('total_weight_kg', r1(TOTAL_WEIGHT)), ('pallets', PALLETS),
    ])),
    ('barcode', OrderedDict([
        ('unit_base12', UNIT_BASE), ('unit_odd_sum', U_ODD), ('unit_even_sum', U_EVEN), ('unit_weighted_sum', U_WEIGHTED),
        ('unit_check_digit', U_CHECK), ('unit_ean13', UNIT_EAN), ('case_base12', CASE_BASE), ('case_weighted_sum', C_WEIGHTED),
        ('case_check_digit', C_CHECK), ('case_ean13', CASE_EAN), ('scan_rows', SCAN_TOTAL_ROWS), ('gtins_scanned', 2),
        ('comparisons', COMPARISONS), ('exact_conflicts', EXACT_CONFLICTS), ('wrong_contract_code', '6975801300524'),
        ('correction_evidence', 'BC-260307-01'), ('correction_hours', BARCODE_RECTIFY_HOURS),
    ])),
    ('category', OrderedDict([
        ('internal_leaf', INTERNAL_LEAF), ('internal_path', INTERNAL_PATH), ('channels_mapped', len(CATEGORY_MAP)),
        ('coverage', '5/5=100%'), ('conflicts', 0), ('manual_review_multi_to_one_channels', 2),
        ('mapping_types', sorted(set(x[3] for x in CATEGORY_MAP))),
    ])),
    ('attributes', OrderedDict([
        ('template_total', len(ATTRS)), ('required', REQ_N), ('optional', OPT_N), ('conditional', COND_N),
        ('conditional_triggered', len(COND_TRIGGERED)), ('conditional_not_triggered', len(COND_NA)),
        ('mandatory_applicable', MANDATORY_APPLICABLE), ('initial_mandatory_done', INITIAL_MANDATORY_DONE),
        ('initial_missing', INITIAL_MISSING), ('final_mandatory_done', MANDATORY_APPLICABLE),
        ('optional_filled', OPT_FILLED), ('total_filled', TOTAL_FILLED), ('fill_rate_pct', r1(FILL_RATE)),
        ('evidence_total', len(EVIDENCE)), ('evidence_valid', len(EVIDENCE)),
    ])),
    ('commercial', OrderedDict([
        ('standard_price_yuan', STANDARD_PRICE), ('standard_net_price_yuan', r2(STANDARD_NET_PRICE)), ('standard_margin_pct', r2(STANDARD_MARGIN)),
        ('promo_price_yuan', PROMO_PRICE), ('promo_net_price_yuan', r2(PROMO_NET_PRICE)), ('promo_margin_pct', r2(PROMO_MARGIN)), ('margin_floor_pct', MARGIN_FLOOR),
        ('online_alloc', ONLINE_ALLOC_TOTAL), ('store_alloc', STORE_ALLOC_TOTAL), ('non_sell_alloc', NON_SELL_TOTAL), ('sellable_alloc', SELLABLE_ALLOC),
        ('forecast_28d', FORECAST_28D), ('daily_forecast', r2(DAILY_FORECAST)), ('coverage_days', r1(COVERAGE_DAYS)), ('coverage_range_days', '21~45'),
        ('inventory_identity', f'{ORDER_QTY}={ONLINE_ALLOC_TOTAL}+{STORE_ALLOC_TOTAL}+{NON_SELL_TOTAL}'),
    ])),
    ('workflow', OrderedDict([
        ('gates', len(GATES)), ('gates_passed', len(GATES)), ('rework_loops', 2),
        ('barcode_rectify_hours', BARCODE_RECTIFY_HOURS), ('attribute_rectify_hours', ATTR_RECTIFY_HOURS),
        ('versions', len(VERSIONS)), ('approval_roles', 6), ('final_version', 'v1.1'), ('final_schedule_at', FINAL_SCHEDULE_AT),
        ('lead_to_schedule_hours', LEAD_TO_SCHEDULE_HOURS), ('lead_to_sale_hours', LEAD_TO_SALE_HOURS), ('schedule_buffer_hours', SCHEDULE_BUFFER_HOURS),
    ])),
    ('publish', OrderedDict([
        ('online_channels', len(ONLINE_FORECAST)), ('stores', STORE_COUNT), ('endpoint_total', ENDPOINT_TOTAL),
        ('simulation_pass', ENDPOINT_TOTAL), ('content_checks_per_endpoint', '27/27'), ('target_sale_at', TARGET_SALE_AT),
        ('promo_window_hours', PROMO_WINDOW_HOURS), ('rollback_freeze_minutes', 15),
    ])),
])
with open(os.path.join(HERE, 'stats.json'), 'w') as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print('stats.json done;', stats['contract']['identity'], ';', stats['commercial']['inventory_identity'])
