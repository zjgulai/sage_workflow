#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037435624443684 编制零售数据目录（P2 meta_hit=false）

场景：棉朵BloomBaby 2026 年全司零售数据资产大盘点。
对象：物理数据资产/表级目录，而非指标口径字典。
产出：attachments 5 份 + deliverables 1 份（真实 Excel 公式 + OOXML 缓存值）+ tmp/stats.json。
"""
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import autowidth  # noqa: E402

TID = '7709037435624443684'
ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

CUTOFF = '2026-01-31 18:00:00 CST'
WINDOW = '2026-01-05~2026-01-31'
SCAN_VERSION = 'asset-scan-v2.7'
REQUIRED_FIELDS = ['数据域', '系统编码', '物理表名', '业务描述', '更新频率', '关键等级', '登记owner', '登记密级']

HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color='1F4E78')
NOTE_FONT = Font(size=9, color='595959', italic=True)
TOTAL_FILL = PatternFill('solid', fgColor='EAF1FB')
WARN_FILL = PatternFill('solid', fgColor='FFF2CC')
BAD_FILL = PatternFill('solid', fgColor='FCE4D6')
OK_FILL = PatternFill('solid', fgColor='E2EFDA')
THIN_BORDER = Border(*[Side(style='thin', color='D0D0D0')] * 4)
WRAP_TOP = Alignment(wrap_text=True, vertical='top')


def write_title(ws, text, ncol):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)


def write_table(ws, start_row, headers, rows, widths=None, fmts=None, bold_last=False,
                formula_cache=None, sheet_name=None):
    """写标准表格；值可用 (formula, cached_value) 元组写入真实公式并登记缓存。"""
    for c_idx, h in enumerate(headers, 1):
        cell = ws.cell(row=start_row, column=c_idx, value=h)
        cell.fill = HDR_FILL
        cell.font = HDR_FONT
        cell.border = THIN_BORDER
        cell.alignment = Alignment(wrap_text=True, vertical='center', horizontal='center')
    ws.row_dimensions[start_row].height = 28
    for r_off, row_vals in enumerate(rows, 1):
        r = start_row + r_off
        is_last = bold_last and r_off == len(rows)
        for c_idx, val in enumerate(row_vals, 1):
            if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith('='):
                f_str, cached = val
                cell = ws.cell(row=r, column=c_idx, value=f_str)
                if formula_cache is not None and sheet_name is not None:
                    formula_cache[(sheet_name, f'{get_column_letter(c_idx)}{r}')] = cached
            else:
                cell = ws.cell(row=r, column=c_idx, value=val)
            cell.border = THIN_BORDER
            cell.alignment = Alignment(wrap_text=True, vertical='top')
            if is_last:
                cell.font = Font(bold=True, size=10, color='1F4E78')
                cell.fill = TOTAL_FILL
            if fmts and c_idx in fmts:
                cell.number_format = fmts[c_idx]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + len(rows)


def new_table_sheet(wb, sheet_name, title, headers, rows, widths, fmts=None, bold_last=False,
                    formula_cache=None):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    write_table(ws, 2, headers, rows, widths, fmts=fmts, bold_last=bold_last,
                formula_cache=formula_cache, sheet_name=sheet_name)
    return ws


def save_workbook_with_cache(wb, path, formula_cache):
    """保存工作簿并向公式单元格注入 OOXML <v> 缓存值。"""
    wb.save(path)
    if not formula_cache:
        return
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    r_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ET.register_namespace('', ns)
    with zipfile.ZipFile(path, 'r') as zin:
        files = {name: zin.read(name) for name in zin.namelist()}
    wb_root = ET.fromstring(files['xl/workbook.xml'])
    rels_root = ET.fromstring(files['xl/_rels/workbook.xml.rels'])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib['Target'].lstrip('/')
        rid_to_target[rel.attrib['Id']] = tgt if tgt.startswith('xl/') else 'xl/' + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f'{{{ns}}}sheet'):
        sheet_to_xml[s_el.attrib['name']] = rid_to_target[s_el.attrib[f'{{{r_ns}}}id']]
    by_xml = defaultdict(dict)
    for (sname, coord), cval in formula_cache.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f'{{{ns}}}c'):
            ref = c_el.attrib.get('r')
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib['t'] = 'str'
                else:
                    c_el.attrib.pop('t', None)
                v_el = c_el.find(f'{{{ns}}}v')
                if v_el is None:
                    v_el = ET.SubElement(c_el, f'{{{ns}}}v')
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
    with zipfile.ZipFile(path, 'w', zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)


# ============================================================
# 1. 目录编制基础口径
# ============================================================
DOMAINS = [
    ('GOODS', '商品域', '商品/SKU/条码/类目/价格/证照与生命周期主数据'),
    ('TRADE', '交易域', '订单/支付/退款/发票/POS小票/渠道交易明细'),
    ('FULFILL', '履约域', '出库/拣货/包裹/运输/签收/运费履约数据'),
    ('INVENTORY', '库存域', '库存余额/快照/调整/盘点/锁库/周转数据'),
    ('MEMBER', '会员域', '会员身份/联系方式/积分/标签/同意/留存数据'),
    ('MARKETING', '营销域', '活动/优惠券/投放/直播/私域线索/促销规则'),
    ('FINANCE', '财务域', '总账/应收应付/税票/清结算/预算/收入毛利'),
    ('SUPPLIER', '供应商域', '供应商主数据/合同/采购/收货/结算/资质'),
    ('STORE', '门店域', '门店主数据/班次/客流/收银账号/终端/经营'),
    ('SERVICE', '客服域', '客服工单/会话/录音/赔付/联系方式/知识库'),
    ('ORGSEC', '组织权限域', '员工/组织/账号/角色/权限/审计日志/薪酬'),
]
DOMAIN_NAME = dict((c, n) for c, n, _ in DOMAINS)
DOMAIN_ORDER = [c for c, _, _ in DOMAINS]

SYSTEMS = [
    ('ERP', 'ERP企业资源计划', 'erp', '财务、商品、供应商与企业资源主数据'),
    ('OMS', 'OMS订单中心', 'oms', '线上订单、售后与订单地址快照'),
    ('POS', 'POS门店收银', 'pos', '门店小票、日结、会员开卡与门店运营'),
    ('WMS', 'WMS仓储系统', 'wms', '仓储库存、出库、拣货、盘点与调拨'),
    ('TMS', 'TMS运输系统', 'tms', '运单、承运轨迹、签收与运费账单'),
    ('PAY', 'PAY支付清结算', 'pay', '支付流水、退款流水、清结算与渠道费'),
    ('CRM', 'CRM会员系统', 'crm', '会员主数据、积分、等级、同意与偏好'),
    ('CDP', 'CDP客户数据平台', 'cdp', '客户身份图谱、会员标签与一方数据资产'),
    ('MKT', 'MKT营销自动化', 'mkt', '活动、券、投放、直播、私域与促销规则'),
    ('SCM', 'SCM供应商协同', 'scm', '供应商、合同、采购、收货与结算协同'),
    ('CS', 'CS客服工单', 'cs', '客服工单、会话、录音、赔付与知识库'),
    ('DWH', 'DWH数据仓库', 'dw', 'ODS/DWD/DWS/ADS 分层数仓物理表'),
    ('BI', 'BI报表平台', 'bi', '报表语义层、看板快照与数据集元数据'),
    ('IAM', 'IAM身份权限', 'iam', '账号、角色、权限映射与登录审计'),
    ('HR', 'HR人力资源', 'hr', '员工、组织与薪酬快照'),
]
SYSTEM_NAME = {c: n for c, n, _, _ in SYSTEMS}
SYSTEM_SCHEMA = {c: s for c, _, s, _ in SYSTEMS}
SYSTEM_ORDER = [c for c, _, _, _ in SYSTEMS]

OWNERS = [
    ('OWN-GOODS', '商品数据组', '王楠', '商品中心', 'active', '负责商品域业务owner与商品主数据质量'),
    ('OWN-TRADE', '交易数据组', '李妍', '零售运营中心', 'active', '负责交易域订单、支付与售后数据'),
    ('OWN-FULFILL', '履约数据组', '陈立', '供应链履约部', 'active', '负责履约域仓配运数据'),
    ('OWN-INVENTORY', '库存数据组', '赵敏', '供应链计划部', 'active', '负责库存域库存余额与快照'),
    ('OWN-MEMBER', '会员数据组', '周琪', '会员运营中心', 'active', '负责会员域身份、积分与标签'),
    ('OWN-MARKETING', '营销数据组', '孙可', '市场营销中心', 'active', '负责营销域活动、券与投放'),
    ('OWN-FINANCE', '财务数据组', '吴珊', '财务共享中心', 'active', '负责财务域总账、清结算与预算'),
    ('OWN-SUPPLIER', '供应商协同组', '郑浩', '采购与供应商管理部', 'active', '负责供应商域合同、采购与结算'),
    ('OWN-STORE', '门店运营数据组', '钱蕾', '线下门店运营部', 'active', '负责门店域门店与收银运营数据'),
    ('OWN-SERVICE', '客服体验数据组', '高翔', '客户体验中心', 'active', '负责客服域工单、录音与赔付'),
    ('OWN-ORGSEC', '平台与权限治理组', '郭峰', '信息技术部', 'active', '负责组织权限域账号、权限与审计'),
    ('OWN-DWHBI', '数仓与BI平台组', '林悦', '数据平台部', 'active', '负责数仓平台技术owner与目录元数据运维'),
]
OWNER_NAME = {o[0]: o[1] for o in OWNERS}
DOMAIN_OWNER = {
    'GOODS': 'OWN-GOODS', 'TRADE': 'OWN-TRADE', 'FULFILL': 'OWN-FULFILL',
    'INVENTORY': 'OWN-INVENTORY', 'MEMBER': 'OWN-MEMBER', 'MARKETING': 'OWN-MARKETING',
    'FINANCE': 'OWN-FINANCE', 'SUPPLIER': 'OWN-SUPPLIER', 'STORE': 'OWN-STORE',
    'SERVICE': 'OWN-SERVICE', 'ORGSEC': 'OWN-ORGSEC',
}

LEVEL_RANK = {'': 0, 'L1': 1, 'L2': 2, 'L3': 3, 'L4': 4}
LEVEL_DEFINITIONS = [
    ('L1', '公开级', '已对外公开或可无差别公开的商品文案、公开类目、公开知识库内容', '无访问限制；仍需保留来源与版本'),
    ('L2', '内部级', '不包含个人敏感信息或核心商业机密的经营运营数据、库存与内部流程数据', '员工按岗位职责访问；禁止外发'),
    ('L3', '敏感级', '个人联系方式/身份线索、交易明细、财务分录、合同成本、毛利、客服录音等敏感数据', '最小权限+审批+脱敏展示+操作审计'),
    ('L4', '核心机密级', '银行账号、支付令牌、身份证件、薪酬、认证密钥等一旦泄露造成重大损失的数据', '双人审批+加密存储+强审计+禁止导出明文'),
]
TAG_LEVEL = {
    'public_content': 1,
    'product_ops': 2, 'operations': 2, 'inventory_ops': 2, 'org_ops': 2,
    'transaction_detail': 3, 'personal_contact': 3, 'personal_identity': 3,
    'unionid': 3, 'openid': 3, 'address': 3, 'financial_entry': 3,
    'settlement_data': 3, 'contract_cost': 3, 'margin_profit': 3,
    'customer_service_record': 3, 'supplier_contact': 3, 'security_config': 3,
    'security_audit': 3,
    'bank_account': 4, 'payment_token': 4, 'payroll': 4, 'id_card': 4,
    'credential_secret': 4,
}
TAG_LABEL = {
    'public_content': '公开内容', 'product_ops': '商品运营', 'operations': '内部运营',
    'inventory_ops': '库存运营', 'org_ops': '组织运营', 'transaction_detail': '交易明细',
    'personal_contact': '个人联系方式', 'personal_identity': '个人身份线索', 'unionid': '微信unionid',
    'openid': 'openid', 'address': '地址/位置', 'financial_entry': '财务分录',
    'settlement_data': '清结算数据', 'contract_cost': '合同与成本', 'margin_profit': '毛利利润',
    'customer_service_record': '客服记录', 'supplier_contact': '供应商联系人', 'security_config': '安全配置',
    'security_audit': '安全审计', 'bank_account': '银行账号', 'payment_token': '支付令牌',
    'payroll': '薪酬', 'id_card': '身份证件', 'credential_secret': '认证密钥',
}


def infer_level(tags):
    return 'L' + str(max(TAG_LEVEL.get(t, 2) for t in tags))


def stable_num(key, low, high):
    span = high - low + 1
    return low + (sum((i + 1) * ord(ch) for i, ch in enumerate(key)) % span)


def volume_for(table):
    high_volume = ('detail', 'flow', 'transaction', 'message', 'login_log', 'receipt', 'track', 'order', 'snapshot', 'journal')
    if any(k in table for k in high_volume):
        return stable_num(table, 280000, 6800000)
    if table.startswith('ads_') or table.startswith('dwd_'):
        return stable_num(table, 60000, 980000)
    return stable_num(table, 3000, 180000)


def fields_for(table):
    return stable_num('fld:' + table, 14, 68)


def freq_for(table):
    if table.startswith('ads_') or table.startswith('dwd_'):
        return '每日T+1'
    if table.startswith('ods_'):
        return '小时级CDC'
    if 'snapshot' in table or 'balance' in table:
        return '每日快照'
    if 'budget' in table or 'plan' in table:
        return '月度维护'
    if table.startswith('dim_') or 'master' in table:
        return '每日变更同步'
    return '实时/准实时'


ASSET_SPECS = []


def mk(domain, system, table, desc, tags, criticality='中'):
    ASSET_SPECS.append(dict(
        domain=domain, system=system, schema=SYSTEM_SCHEMA[system], table=table,
        desc=desc, tags=tuple(tags), criticality=criticality,
        freq=freq_for(table), rows=volume_for(table), fields=fields_for(table),
    ))


# 商品域 12
mk('GOODS', 'ERP', 'dim_product_master', '棉朵BloomBaby商品主档：SPU、品牌、类目、启停用状态', ['product_ops'], '高')
mk('GOODS', 'ERP', 'dim_sku_barcode', 'SKU与国际条码/箱码/门店码映射主档', ['product_ops'], '高')
mk('GOODS', 'ERP', 'dim_category_tree', '前台与后台类目树及类目层级关系', ['public_content'], '中')
mk('GOODS', 'DWH', 'dwd_product_price_change', '商品零售价/会员价/渠道价变更明细', ['contract_cost'], '高')
mk('GOODS', 'SCM', 'ods_product_supplier_quote', '供应商报价与采购询价明细', ['contract_cost'], '高')
mk('GOODS', 'ERP', 'dim_brand_master', '品牌主档及品牌授权状态', ['product_ops'], '中')
mk('GOODS', 'ERP', 'ods_item_channel_listing', '商品渠道上架状态、渠道标题与售卖开关', ['product_ops'], '中')
mk('GOODS', 'DWH', 'dwd_product_attribute_snapshot', '商品属性每日快照与属性版本差异', ['product_ops'], '中')
mk('GOODS', 'ERP', 'dim_sku_lifecycle', 'SKU生命周期状态：试销/常规/清仓/退市', ['product_ops'], '高')
mk('GOODS', 'ERP', 'ods_bom_material', '礼盒套装BOM与组成物料关系', ['product_ops'], '中')
mk('GOODS', 'DWH', 'ads_product_sales_rank', '商品销售排行与动销分层日汇总', ['operations'], '中')
mk('GOODS', 'ERP', 'dim_product_sensitive_cert', '母婴产品质检报告、溯源证书与证照有效期', ['product_ops'], '高')

# 交易域 14
mk('TRADE', 'OMS', 'ods_order_header', '全渠道订单头：订单号、渠道、买家、金额与状态', ['transaction_detail', 'personal_contact'], '高')
mk('TRADE', 'OMS', 'ods_order_detail', '全渠道订单行：SKU、数量、成交价、优惠分摊', ['transaction_detail'], '高')
mk('TRADE', 'DWH', 'dwd_trade_order_fact', '交易事实明细宽表：订单、支付、退款、渠道与会员', ['transaction_detail', 'unionid'], '高')
mk('TRADE', 'PAY', 'ods_payment_flow', '支付流水：支付单号、渠道流水、支付令牌掩码与手续费', ['payment_token', 'transaction_detail'], '高')
mk('TRADE', 'OMS', 'ods_refund_aftersale', '退款退货与售后单明细', ['transaction_detail', 'personal_contact'], '高')
mk('TRADE', 'POS', 'pos_receipt_detail', '线下门店POS小票行明细', ['transaction_detail'], '高')
mk('TRADE', 'POS', 'pos_daily_settlement', '门店POS日结汇总与现金/电子支付对账', ['settlement_data'], '高')
mk('TRADE', 'DWH', 'dwd_channel_order_detail', '分渠道订单明细事实表，用于渠道交易分析', ['transaction_detail'], '高')
mk('TRADE', 'MKT', 'ods_coupon_redemption', '优惠券核销流水：券批次、订单、会员与核销门店', ['transaction_detail', 'unionid'], '中')
mk('TRADE', 'DWH', 'dwd_order_status_snapshot', '订单状态每日快照与履约状态迁移', ['transaction_detail'], '中')
mk('TRADE', 'OMS', 'oms_order_address_snapshot', '订单收货地址快照：收件人、电话、地址掩码', ['address', 'personal_contact'], '高')
mk('TRADE', 'PAY', 'payment_refund_flow', '退款资金流水与原路退回状态', ['payment_token', 'settlement_data'], '高')
mk('TRADE', 'ERP', 'trade_invoice_record', '订单开票记录、发票抬头、税号掩码与发票状态', ['financial_entry', 'personal_identity'], '高')
mk('TRADE', 'DWH', 'ads_trade_daily_summary', '交易域日汇总：GMV、支付订单、退款与客单价', ['operations'], '中')

# 履约域 10
mk('FULFILL', 'WMS', 'wms_outbound_order', '仓储出库单：订单、仓、波次、出库状态', ['operations'], '高')
mk('FULFILL', 'WMS', 'wms_pick_task', '拣货任务与拣货明细', ['operations'], '中')
mk('FULFILL', 'WMS', 'wms_package_detail', '包裹明细：箱型、重量、SKU与物流单号', ['operations', 'transaction_detail'], '高')
mk('FULFILL', 'TMS', 'tms_shipment', '运输运单主档：承运商、线路、时效与状态', ['operations'], '高')
mk('FULFILL', 'TMS', 'tms_carrier_track', '承运商轨迹回传明细与节点时间', ['operations'], '中')
mk('FULFILL', 'DWH', 'dwd_fulfillment_detail', '履约链路明细事实：订单-出库-包裹-签收', ['transaction_detail', 'operations'], '高')
mk('FULFILL', 'TMS', 'ods_delivery_sign', '签收与异常签收回传记录', ['operations', 'personal_contact'], '中')
mk('FULFILL', 'WMS', 'logistics_exception', '履约异常单：破损、丢件、超区、延迟原因', ['operations'], '中')
mk('FULFILL', 'TMS', 'tms_freight_bill', '承运商运费账单与结算明细', ['settlement_data', 'contract_cost'], '高')
mk('FULFILL', 'WMS', 'store_transfer_order', '仓店调拨与门店补货单据', ['inventory_ops'], '中')

# 库存域 9
mk('INVENTORY', 'WMS', 'wms_inventory_balance', '仓内SKU实时库存余额：在库/可用/锁定/残次', ['inventory_ops'], '高')
mk('INVENTORY', 'WMS', 'wms_inventory_snapshot', '库存每日快照：仓、SKU、批次、效期、库存量', ['inventory_ops'], '高')
mk('INVENTORY', 'ERP', 'erp_inventory_valuation', '库存财务估值：移动加权成本与库存金额', ['contract_cost', 'financial_entry'], '高')
mk('INVENTORY', 'DWH', 'dwd_inventory_daily', '库存日事实表：期初、入库、出库、调整、期末', ['inventory_ops'], '高')
mk('INVENTORY', 'WMS', 'inventory_adjustment', '库存调整单与损益原因', ['inventory_ops'], '中')
mk('INVENTORY', 'POS', 'store_stock', '门店前场/后场库存与日终盘点数', ['inventory_ops'], '中')
mk('INVENTORY', 'WMS', 'inventory_count_task', '盘点任务、盘点差异与复盘状态', ['inventory_ops'], '中')
mk('INVENTORY', 'WMS', 'inventory_lock_order', '大促锁库、渠道预留与释放记录', ['inventory_ops'], '中')
mk('INVENTORY', 'DWH', 'ads_inventory_turnover', '库存周转天数、滞销分层与缺货率日汇总', ['inventory_ops'], '中')

# 会员域 12
mk('MEMBER', 'CRM', 'crm_member_master', '会员主档：会员ID、姓名掩码、手机号掩码、等级', ['personal_contact', 'personal_identity'], '高')
mk('MEMBER', 'CRM', 'crm_member_contact', '会员联系方式与订阅渠道：手机号、邮箱、微信', ['personal_contact'], '高')
mk('MEMBER', 'CDP', 'cdp_customer_identity', 'CDP客户身份图谱：unionid、openid、手机号、设备ID映射', ['unionid', 'openid', 'personal_contact'], '高')
mk('MEMBER', 'CDP', 'cdp_member_tag', '会员标签宽表：生命周期、偏好、价值分层', ['unionid', 'operations'], '中')
mk('MEMBER', 'CRM', 'crm_points_account', '会员积分账户余额与冻结积分', ['personal_contact', 'transaction_detail'], '高')
mk('MEMBER', 'CRM', 'crm_points_transaction', '积分获取、消耗、过期与调整流水', ['transaction_detail'], '中')
mk('MEMBER', 'CRM', 'crm_member_consent', '会员隐私授权、营销订阅与撤回记录', ['personal_contact', 'personal_identity'], '高')
mk('MEMBER', 'POS', 'pos_member_enroll', '门店导购开卡记录与会员绑定关系', ['personal_contact'], '中')
mk('MEMBER', 'DWH', 'dwd_member_order_360', '会员360订单行为宽表：会员、订单、品类偏好', ['unionid', 'transaction_detail'], '高')
mk('MEMBER', 'DWH', 'ads_member_retention', '会员留存、复购、流失预警日汇总', ['unionid', 'operations'], '中')
mk('MEMBER', 'CRM', 'member_service_preference', '会员服务偏好、尺码档案与育儿阶段', ['personal_contact', 'personal_identity'], '中')
mk('MEMBER', 'CRM', 'crm_member_level_history', '会员等级变更历史与升降级原因', ['personal_contact'], '中')

# 营销域 9
mk('MARKETING', 'MKT', 'mkt_campaign', '营销活动主档：活动、预算、渠道、起止时间', ['operations'], '高')
mk('MARKETING', 'MKT', 'mkt_coupon_batch', '优惠券批次、面额、门槛、库存与有效期', ['operations'], '中')
mk('MARKETING', 'MKT', 'mkt_coupon_issue', '优惠券发放明细：会员、渠道、批次', ['unionid', 'transaction_detail'], '中')
mk('MARKETING', 'MKT', 'mkt_channel_spend', '投放渠道消耗与曝光点击成本明细', ['contract_cost'], '高')
mk('MARKETING', 'MKT', 'mkt_livestream_session', '直播场次、主播、商品坑位与成交数据', ['operations'], '中')
mk('MARKETING', 'DWH', 'dwd_campaign_order', '活动归因订单明细：活动、券、订单与支付金额', ['transaction_detail'], '高')
mk('MARKETING', 'DWH', 'ads_campaign_roi', '活动ROI与增量转化日汇总', ['margin_profit'], '高')
mk('MARKETING', 'MKT', 'mkt_private_domain_lead', '私域线索：手机号掩码、微信unionid、意向品类', ['personal_contact', 'unionid'], '高')
mk('MARKETING', 'MKT', 'mkt_promotion_rule', '促销规则、叠加互斥与价格口径配置', ['operations'], '高')

# 财务域 11
mk('FINANCE', 'ERP', 'erp_gl_journal', '财务总账分录：科目、成本中心、借贷金额与凭证号', ['financial_entry'], '高')
mk('FINANCE', 'ERP', 'erp_ap_invoice', '应付发票与供应商结算票据', ['financial_entry', 'settlement_data'], '高')
mk('FINANCE', 'ERP', 'erp_ar_receivable', '应收款项、渠道欠款与账龄明细', ['financial_entry'], '高')
mk('FINANCE', 'ERP', 'erp_cost_center', '成本中心主档与费用归集层级', ['org_ops'], '中')
mk('FINANCE', 'ERP', 'erp_tax_invoice', '税务发票全量票面信息与税号掩码', ['financial_entry', 'personal_identity'], '高')
mk('FINANCE', 'PAY', 'pay_settlement_statement', '支付渠道清结算账单：交易、退款、手续费、净结算', ['settlement_data', 'transaction_detail'], '高')
mk('FINANCE', 'PAY', 'pay_channel_fee', '支付渠道费率与手续费明细', ['settlement_data', 'contract_cost'], '高')
mk('FINANCE', 'ERP', 'fin_budget_plan', '年度/月度预算、费用包与利润目标', ['financial_entry', 'margin_profit'], '高')
mk('FINANCE', 'DWH', 'dwd_fin_revenue_recon', '收入确认与订单/退款/发票三方对账明细', ['financial_entry', 'transaction_detail'], '高')
mk('FINANCE', 'DWH', 'ads_profit_margin', '毛利、净利、费用率与渠道利润日汇总', ['margin_profit', 'financial_entry'], '高')
mk('FINANCE', 'ERP', 'erp_bank_account', '公司银行账户、开户行、账号掩码与收付用途', ['bank_account'], '高')

# 供应商域 8
mk('SUPPLIER', 'SCM', 'scm_supplier_master', '供应商主档：主体、资质状态、合作状态', ['supplier_contact', 'operations'], '高')
mk('SUPPLIER', 'SCM', 'scm_supplier_contract', '供应商合同、账期、返点与采购价格条款', ['contract_cost'], '高')
mk('SUPPLIER', 'SCM', 'scm_purchase_order', '采购订单：SKU、数量、采购价、交期', ['contract_cost'], '高')
mk('SUPPLIER', 'SCM', 'scm_receiving_note', '采购收货单、质检结果与入库确认', ['operations'], '中')
mk('SUPPLIER', 'SCM', 'scm_supplier_settlement', '供应商结算单、对账差异与付款状态', ['settlement_data', 'contract_cost'], '高')
mk('SUPPLIER', 'SCM', 'scm_supplier_qualification', '供应商营业资质、母婴类目许可与有效期', ['supplier_contact'], '高')
mk('SUPPLIER', 'DWH', 'dwd_supplier_delivery_perf', '供应商交付表现：准交率、缺货率、质检合格率', ['operations'], '中')
mk('SUPPLIER', 'SCM', 'scm_supplier_contact', '供应商联系人、手机号、邮箱与开户信息掩码', ['supplier_contact', 'personal_contact', 'bank_account'], '高')

# 门店域 8
mk('STORE', 'POS', 'pos_store_master', '门店主档：门店编码、城市、面积、业态、开业日期', ['operations'], '高')
mk('STORE', 'POS', 'pos_shift_report', '门店班次、收银员交接与营业汇总', ['operations', 'transaction_detail'], '中')
mk('STORE', 'POS', 'pos_store_traffic', '门店客流、进店转化与试穿/试用记录', ['operations'], '中')
mk('STORE', 'POS', 'pos_cashier_account', '收银账号、员工绑定、权限与启用状态', ['personal_contact', 'security_config'], '高')
mk('STORE', 'POS', 'pos_terminal_device', 'POS终端设备、序列号、门店绑定与安全状态', ['security_config'], '中')
mk('STORE', 'DWH', 'dwd_store_sales_daily', '门店日销售事实：客流、小票、销售、退货', ['transaction_detail'], '高')
mk('STORE', 'POS', 'store_inventory_transfer', '门店间库存调拨与签收记录', ['inventory_ops'], '中')
mk('STORE', 'BI', 'store_roi_snapshot', '门店投入产出、租金人效与经营快照', ['margin_profit'], '中')

# 客服域 7
mk('SERVICE', 'CS', 'cs_ticket', '客服工单主表：问题类型、订单、状态、SLA', ['customer_service_record', 'transaction_detail'], '高')
mk('SERVICE', 'CS', 'cs_ticket_message', '客服会话消息明细：客户手机号掩码、文本与附件索引', ['customer_service_record', 'personal_contact'], '高')
mk('SERVICE', 'CS', 'cs_call_record', '客服通话录音索引、号码掩码、时长与质检结果', ['customer_service_record', 'personal_contact'], '高')
mk('SERVICE', 'CS', 'cs_aftersale_compensation', '售后赔付、补发、优惠券补偿与审批记录', ['transaction_detail', 'settlement_data'], '高')
mk('SERVICE', 'CS', 'cs_customer_contact', '客服联系人台账：手机号、微信、地址掩码', ['personal_contact', 'address'], '高')
mk('SERVICE', 'DWH', 'dwd_service_quality_daily', '客服响应、解决率、满意度与质检日事实', ['customer_service_record'], '中')
mk('SERVICE', 'CS', 'cs_knowledge_base', '客服公开知识库：FAQ、喂养指南与售后政策', ['public_content'], '低')

# 组织权限域 7
mk('ORGSEC', 'IAM', 'iam_user_account', '员工系统账号、手机号掩码、状态与认证方式', ['personal_contact', 'security_config'], '高')
mk('ORGSEC', 'IAM', 'iam_role_permission', '角色权限点、数据范围与敏感操作授权配置', ['security_config'], '高')
mk('ORGSEC', 'IAM', 'iam_user_role_map', '用户-角色-系统权限映射关系', ['security_config'], '高')
mk('ORGSEC', 'HR', 'hr_employee_master', '员工主档：姓名、工号、手机号掩码、部门、岗位', ['personal_identity', 'personal_contact'], '高')
mk('ORGSEC', 'HR', 'hr_org_unit', '组织单元、汇报关系与成本中心映射', ['org_ops'], '中')
mk('ORGSEC', 'HR', 'hr_payroll_snapshot', '薪酬快照：薪资、奖金、社保与银行账号掩码', ['payroll', 'bank_account'], '高')
mk('ORGSEC', 'IAM', 'audit_login_log', '登录审计日志：账号、IP、设备、登录结果与异常告警', ['security_audit', 'personal_contact'], '高')


# owner 反馈例外：硬性无主与待确认。未列出的资产默认“已确认”。
OWNER_EXCEPTIONS = {
    'ods_payment_flow': {'owner_id': '', 'feedback': '系统迁移未交接', 'note': '支付中台迁移后未指定业务owner'},
    'pos_cashier_account': {'feedback': '责任人离职', 'note': '原门店收银管理员离职，备份owner未生效'},
    'mkt_livestream_session': {'feedback': '部门否认', 'note': '直播运营与营销数据组互相否认归属'},
    'cs_call_record': {'owner_id': '', 'feedback': '空缺未填', 'note': '目录导入时owner列为空'},
    'hr_payroll_snapshot': {'owner_id': '', 'feedback': '空缺未填', 'note': '薪酬资产敏感且未登记责任方'},
    'scm_supplier_qualification': {'feedback': '系统迁移未交接', 'note': '供应商协同系统迁移未完成owner交接'},
    'inventory_count_task': {'feedback': '部门否认', 'note': '仓储与库存计划部门均否认盘点任务归属'},
    'audit_login_log': {'feedback': '系统迁移未交接', 'note': 'IAM迁移项目解散后未指定审计日志owner'},
    'dim_product_sensitive_cert': {'feedback': '未反馈', 'note': '商品中心未在截止日前返回认领结论'},
    'ods_coupon_redemption': {'feedback': '未反馈', 'note': '营销数据组未确认券核销流水责任边界'},
    'tms_freight_bill': {'feedback': '未反馈', 'note': '履约与财务对运费账单owner边界待确认'},
    'crm_member_level_history': {'feedback': '未反馈', 'note': '会员等级历史归属待会员运营确认'},
    'store_roi_snapshot': {'feedback': '未反馈', 'note': '门店经营快照owner待门店运营确认'},
    'iam_role_permission': {'feedback': '未反馈', 'note': '权限矩阵owner待信息安全委员会确认'},
}
HARD_OWNERLESS_STATUS = {'空缺未填', '部门否认', '责任人离职', '系统迁移未交接'}

# 登记密级例外：未列出的资产登记密级=扫描推断密级。
SENSITIVITY_OVERRIDES = {
    'crm_member_master': 'L2',
    'cdp_customer_identity': 'L2',
    'oms_order_address_snapshot': 'L2',
    'erp_bank_account': 'L3',
    'pay_settlement_statement': 'L2',
    'cs_call_record': 'L2',
    'hr_payroll_snapshot': 'L3',
    'erp_gl_journal': 'L2',
    'scm_supplier_settlement': 'L2',
    'dim_category_tree': 'L3',
    'cs_knowledge_base': 'L3',
    'mkt_promotion_rule': 'L3',
    'dwd_trade_order_fact': '',
    'wms_inventory_snapshot': '',
    'mkt_private_domain_lead': '',
}

# 重复登记判例：同一物理资产键被多个目录条目登记。
DUPLICATE_SPECS = {
    'dwd_trade_order_fact': [
        ('DUP-01', 'legacy-import-2025q4', '同库同表重复登记', 'OWN-DWHBI', 'L3', '旧批导任务重复导入'),
        ('DUP-01', 'manual-patch-202601', 'schema前缀别名重复', 'OWN-TRADE', '', '手工补录时带schema前缀且漏标密'),
    ],
    'crm_member_master': [('DUP-02', 'crm-sync-202601', '大小写/中文别名重复', 'OWN-MEMBER', 'L3', 'CRM同步作业重复登记')],
    'wms_inventory_balance': [('DUP-03', 'inventory-init-202601', '跨批导重复登记', 'OWN-DWHBI', 'L2', '库存初始化批导重复登记')],
    'erp_gl_journal': [
        ('DUP-04', 'finance-migration-2025q4', '财务迁移镜像重复', 'OWN-FINANCE', 'L3', '财务迁移镜像重复'),
        ('DUP-04', 'manual-patch-202601', 'schema前缀别名重复', 'OWN-DWHBI', 'L2', '手工补录schema别名且低标'),
    ],
    'pos_receipt_detail': [('DUP-05', 'pos-import-202601', '同库同表重复登记', 'OWN-STORE', 'L2', 'POS批导重复登记且低标')],
    'mkt_campaign': [('DUP-06', 'campaign-import-202601', '同库同表重复登记', 'OWN-MARKETING', 'L2', '活动主档重复登记')],
    'cs_ticket_message': [('DUP-07', 'cs-migration-202601', '系统迁移镜像重复', 'OWN-SERVICE', 'L2', '客服迁移镜像重复且低标')],
    'iam_user_account': [('DUP-08', 'iam-sync-202601', '大小写/中文别名重复', 'OWN-ORGSEC', 'L3', 'IAM同步重复登记')],
    'ads_member_retention': [('DUP-09', 'bi-dataset-export', 'BI数据集导出重复', 'OWN-DWHBI', 'L2', 'BI数据集导出误登记为独立资产')],
}

# ============================================================
# 2. 资产、登记条目、判例与统计引擎
# ============================================================
def build_assets():
    assets = []
    domain_seq = Counter()
    for idx, spec in enumerate(ASSET_SPECS, 1):
        domain_seq[spec['domain']] += 1
        inferred = infer_level(spec['tags'])
        override = SENSITIVITY_OVERRIDES.get(spec['table'], inferred)
        owner_exc = OWNER_EXCEPTIONS.get(spec['table'], {})
        owner_id = owner_exc.get('owner_id', DOMAIN_OWNER[spec['domain']])
        feedback = owner_exc.get('feedback', '已确认')
        note = owner_exc.get('note', 'owner在盘点窗口内书面确认')
        physical_key = f"{spec['system']}.{spec['schema']}.{spec['table']}"
        hard_ownerless = (not owner_id) or feedback in HARD_OWNERLESS_STATUS
        pending = (not hard_ownerless) and feedback == '未反馈'
        if not override:
            sens_verdict = '漏标'
        elif LEVEL_RANK[override] < LEVEL_RANK[inferred]:
            sens_verdict = '低估'
        elif LEVEL_RANK[override] > LEVEL_RANK[inferred]:
            sens_verdict = '高估'
        else:
            sens_verdict = '一致'
        duplicated = spec['table'] in DUPLICATE_SPECS
        if hard_ownerless and inferred == 'L4':
            priority = 'P0'
        elif sens_verdict in ('低估', '漏标') and inferred == 'L4':
            priority = 'P0'
        elif hard_ownerless and inferred == 'L3':
            priority = 'P1'
        elif sens_verdict in ('低估', '漏标') and inferred == 'L3':
            priority = 'P1'
        elif hard_ownerless or sens_verdict != '一致' or pending or duplicated:
            priority = 'P2'
        else:
            priority = 'P3'
        filled = sum(1 for x in [spec['domain'], spec['system'], spec['table'], spec['desc'], spec['freq'], spec['criticality'], owner_id, override] if x)
        completeness = filled / len(REQUIRED_FIELDS)
        asset = dict(
            asset_id=f"AST-{spec['domain']}-{domain_seq[spec['domain']]:03d}",
            physical_key=physical_key,
            domain=spec['domain'], domain_name=DOMAIN_NAME[spec['domain']],
            system=spec['system'], system_name=SYSTEM_NAME[spec['system']],
            schema=spec['schema'], table=spec['table'], desc=spec['desc'],
            freq=spec['freq'], criticality=spec['criticality'], rows=spec['rows'], fields=spec['fields'],
            tags=list(spec['tags']), tag_labels='、'.join(TAG_LABEL[t] for t in spec['tags']),
            inferred_sensitivity=inferred, registered_sensitivity=override,
            sensitivity_verdict=sens_verdict, sensitivity_diff=LEVEL_RANK[inferred] - LEVEL_RANK[override],
            final_sensitivity=inferred,
            owner_id=owner_id, owner_name=OWNER_NAME.get(owner_id, ''),
            owner_feedback=feedback, owner_note=note,
            hard_ownerless=hard_ownerless, pending_owner=pending,
            owner_verdict='无主' if hard_ownerless else ('待确认' if pending else '已确认'),
            final_owner_id='' if hard_ownerless else owner_id,
            final_owner_name='待治理委员会指定' if hard_ownerless else OWNER_NAME.get(owner_id, ''),
            duplicated=duplicated,
            duplicate_group=DUPLICATE_SPECS[spec['table']][0][0] if duplicated else '',
            downstream_refs=stable_num('ref:' + spec['table'], 2, 34) + (18 if spec['table'].startswith(('dwd_', 'ads_')) else 0),
            query_count_30d=stable_num('qry:' + spec['table'], 15, 2800),
            required_filled=filled, catalog_completeness=completeness,
            priority=priority,
        )
        assets.append(asset)
    keys = [a['physical_key'] for a in assets]
    assert len(keys) == len(set(keys)), 'canonical physical_key duplicated'
    return assets


ASSETS = build_assets()
ASSET_BY_TABLE = {a['table']: a for a in ASSETS}
ASSET_BY_KEY = {a['physical_key']: a for a in ASSETS}


def build_entries():
    entries = []
    for i, a in enumerate(ASSETS, 1):
        entries.append(dict(
            entry_id=f'CAT-{i:04d}', asset_id=a['asset_id'], physical_key=a['physical_key'],
            domain=a['domain'], domain_name=a['domain_name'], system=a['system'], schema=a['schema'],
            registered_table=a['table'], display_table=a['table'], desc=a['desc'], freq=a['freq'],
            criticality=a['criticality'], owner_id=a['owner_id'], owner_name=a['owner_name'],
            sensitivity=a['registered_sensitivity'], source='initial-catalog-202601',
            duplicate_group=a['duplicate_group'], duplicate_role='主登记' if a['duplicated'] else '唯一登记',
            duplicate_evidence='首轮目录导出' if not a['duplicated'] else '与后续重复条目共享同一物理资产键',
        ))
    next_id = len(entries) + 1
    for table, dup_list in DUPLICATE_SPECS.items():
        a = ASSET_BY_TABLE[table]
        for group, batch, subtype, owner_id, sens, note in dup_list:
            variant = a['table']
            if 'schema前缀' in subtype:
                variant = f"{a['schema']}.{a['table']}"
            elif '大小写' in subtype:
                variant = a['table'].upper()
            elif 'BI数据集' in subtype:
                variant = a['table'] + '__bi_dataset'
            entries.append(dict(
                entry_id=f'CAT-{next_id:04d}', asset_id=a['asset_id'], physical_key=a['physical_key'],
                domain=a['domain'], domain_name=a['domain_name'], system=a['system'], schema=a['schema'],
                registered_table=variant, display_table=variant, desc=a['desc'], freq=a['freq'],
                criticality=a['criticality'], owner_id=owner_id, owner_name=OWNER_NAME.get(owner_id, ''),
                sensitivity=sens, source=batch,
                duplicate_group=group, duplicate_role='重复登记', duplicate_evidence=f'{subtype}；{note}',
            ))
            next_id += 1
    return entries


ENTRIES = build_entries()
ENTRIES_BY_KEY = defaultdict(list)
for e in ENTRIES:
    ENTRIES_BY_KEY[e['physical_key']].append(e)


def level_formula(cell):
    return f'IF({cell}="L1",1,IF({cell}="L2",2,IF({cell}="L3",3,IF({cell}="L4",4,0))))'


def compute_stats():
    unique_assets = len(ASSETS)
    registered_entries = len(ENTRIES)
    dup_groups = defaultdict(list)
    for e in ENTRIES:
        if e['duplicate_group']:
            dup_groups[e['duplicate_group']].append(e)
    domain_counter = Counter(a['domain_name'] for a in ASSETS)
    domain_code_counter = Counter(a['domain'] for a in ASSETS)
    system_counter = Counter(a['system'] for a in ASSETS)
    ownerless = [a for a in ASSETS if a['hard_ownerless']]
    pending = [a for a in ASSETS if a['pending_owner']]
    confirmed = [a for a in ASSETS if not a['hard_ownerless'] and not a['pending_owner']]
    mismatches = [a for a in ASSETS if a['sensitivity_verdict'] != '一致']
    under = [a for a in mismatches if a['sensitivity_verdict'] == '低估']
    over = [a for a in mismatches if a['sensitivity_verdict'] == '高估']
    missing = [a for a in mismatches if a['sensitivity_verdict'] == '漏标']
    final_level_counter = Counter(a['final_sensitivity'] for a in ASSETS)
    registered_level_counter = Counter(a['registered_sensitivity'] or '未标密' for a in ASSETS)
    matrix = {dc: {sc: 0 for sc in SYSTEM_ORDER} for dc in DOMAIN_ORDER}
    for a in ASSETS:
        matrix[a['domain']][a['system']] += 1
    label_conflict_assets = []
    for a in ASSETS:
        labels = {e['sensitivity'] for e in ENTRIES_BY_KEY[a['physical_key']]}
        if len(labels) > 1:
            label_conflict_assets.append(a['asset_id'])
    tasks = build_remediation_tasks()
    return dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026年全司零售数据资产大盘点：物理数据资产/表级目录编制、无主资产识别、密级错标与重复登记判例治理',
        cutoff_time=CUTOFF,
        inventory_window=WINDOW,
        scan_version=SCAN_VERSION,
        scope=dict(
            registered_entries=registered_entries,
            unique_physical_assets=unique_assets,
            redundant_entries=registered_entries - unique_assets,
            data_domains=len(DOMAINS),
            systems=len(SYSTEMS),
            owner_groups=len(OWNERS),
        ),
        domain_distribution=dict(sorted(domain_counter.items(), key=lambda kv: DOMAIN_ORDER.index(next(c for c, n, _ in DOMAINS if n == kv[0])))),
        domain_code_distribution=dict(domain_code_counter),
        system_distribution=dict(system_counter),
        domain_system_matrix=matrix,
        owner=dict(
            confirmed_assets=len(confirmed),
            pending_confirmation_assets=len(pending),
            hard_ownerless_assets=len(ownerless),
            owner_coverage_rate=round(len(confirmed) / unique_assets, 6),
            owner_closed_loop_rate=round((len(confirmed) + len(pending)) / unique_assets, 6),
            ownerless_ids=[a['asset_id'] for a in ownerless],
            pending_ids=[a['asset_id'] for a in pending],
            ownerless_by_domain=dict(Counter(a['domain_name'] for a in ownerless)),
        ),
        sensitivity=dict(
            correct_assets=sum(1 for a in ASSETS if a['sensitivity_verdict'] == '一致'),
            mismatch_total=len(mismatches),
            under_labeled=len(under),
            over_labeled=len(over),
            missing_label=len(missing),
            mismatch_ids=[a['asset_id'] for a in mismatches],
            label_conflict_assets=len(label_conflict_assets),
            label_conflict_ids=label_conflict_assets,
            final_level_distribution=dict(final_level_counter),
            registered_level_distribution=dict(registered_level_counter),
            high_sensitive_l3_l4=sum(1 for a in ASSETS if LEVEL_RANK[a['final_sensitivity']] >= 3),
            mismatch_rate=round(len(mismatches) / unique_assets, 6),
        ),
        duplicates=dict(
            duplicate_groups=len(dup_groups),
            assets_in_duplicate_groups=len({e['physical_key'] for es in dup_groups.values() for e in es}),
            entries_in_duplicate_groups=sum(len(es) for es in dup_groups.values()),
            redundant_entries=registered_entries - unique_assets,
            duplicate_rate_by_unique_assets=round(len(dup_groups) / unique_assets, 6),
            groups={g: {'entries': len(es), 'asset_id': es[0]['asset_id'], 'physical_key': es[0]['physical_key']} for g, es in sorted(dup_groups.items())},
        ),
        quality=dict(
            required_fields=len(REQUIRED_FIELDS),
            average_catalog_completeness=round(sum(a['catalog_completeness'] for a in ASSETS) / unique_assets, 6),
            complete_assets=sum(1 for a in ASSETS if a['catalog_completeness'] == 1),
            incomplete_assets=sum(1 for a in ASSETS if a['catalog_completeness'] < 1),
            total_physical_rows=sum(a['rows'] for a in ASSETS),
            total_fields=sum(a['fields'] for a in ASSETS),
            downstream_refs=sum(a['downstream_refs'] for a in ASSETS),
        ),
        remediation=dict(
            total_tasks=len(tasks),
            by_priority={p: Counter(t['priority'] for t in tasks).get(p, 0) for p in ('P0', 'P1', 'P2', 'P3')},
            by_type=dict(Counter(t['type'] for t in tasks)),
        ),
    )


def remediation_deadline(priority):
    return {'P0': '2026-02-03 18:00 CST', 'P1': '2026-02-10 18:00 CST', 'P2': '2026-02-24 18:00 CST', 'P3': '2026-03-31 18:00 CST'}[priority]


def build_remediation_tasks():
    tasks = []
    seq = 1
    for a in ASSETS:
        if a['hard_ownerless']:
            tasks.append(dict(
                task_id=f'FIX-{seq:03d}', type='无主资产认领', priority='P0' if a['final_sensitivity'] == 'L4' else ('P1' if a['final_sensitivity'] == 'L3' else 'P2'),
                asset_id=a['asset_id'], object=a['physical_key'], issue=f"{a['owner_verdict']}（{a['owner_feedback']}）",
                action='数据治理委员会指定业务owner与备份owner；完成RACI签署并回写目录',
                owner='数据治理委员会', deadline=remediation_deadline('P0' if a['final_sensitivity'] == 'L4' else ('P1' if a['final_sensitivity'] == 'L3' else 'P2')),
            ))
            seq += 1
        if a['sensitivity_verdict'] != '一致':
            pr = 'P0' if a['sensitivity_verdict'] in ('低估', '漏标') and a['final_sensitivity'] == 'L4' else ('P1' if a['sensitivity_verdict'] in ('低估', '漏标') and a['final_sensitivity'] == 'L3' else 'P2')
            tasks.append(dict(
                task_id=f'FIX-{seq:03d}', type='密级错标纠正', priority=pr,
                asset_id=a['asset_id'], object=a['physical_key'],
                issue=f"登记密级={a['registered_sensitivity'] or '未标密'}；扫描推断={a['inferred_sensitivity']}；判型={a['sensitivity_verdict']}",
                action='按敏感字段扫描证据回写最终密级；同步调整访问审批、脱敏与审计策略',
                owner=a['owner_name'] or '数据治理委员会', deadline=remediation_deadline(pr),
            ))
            seq += 1
        if a['pending_owner']:
            tasks.append(dict(
                task_id=f'FIX-{seq:03d}', type='owner待确认闭环', priority='P2',
                asset_id=a['asset_id'], object=a['physical_key'], issue='owner未在盘点窗口内反馈认领结论',
                action='owner组在整改期限内确认或提出边界异议；逾期升级数据治理委员会裁定',
                owner=a['owner_name'], deadline=remediation_deadline('P2'),
            ))
            seq += 1
    dup_groups = sorted({a['duplicate_group'] for a in ASSETS if a['duplicate_group']})
    for group in dup_groups:
        es = [e for e in ENTRIES if e['duplicate_group'] == group]
        a = ASSET_BY_KEY[es[0]['physical_key']]
        tasks.append(dict(
            task_id=f'FIX-{seq:03d}', type='重复登记合并', priority='P2',
            asset_id=a['asset_id'], object=a['physical_key'],
            issue=f'{group}共{len(es)}个登记条目，冗余{len(es)-1}条',
            action='保留主登记，合并别名与owner/密级冲突，停用冗余条目并保留审计映射',
            owner='数仓与BI平台组', deadline=remediation_deadline('P2'),
        ))
        seq += 1
    return tasks


# ============================================================
# 3. 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # 附件01：目录编制规范与分级口径
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    new_table_sheet(wb, '盘点范围与编制口径', '棉朵BloomBaby全司零售数据资产大盘点范围与目录编制口径',
        ['口径项', '口径值', '说明'],
        [
            ['盘点截止时间', CUTOFF, '所有注册条目、owner反馈、敏感扫描与血缘证据均截止该时点'],
            ['盘点窗口', WINDOW, '集中扫描、owner确认、重复候选核验与目录编制窗口'],
            ['资产对象', '物理数据资产/表级目录', '对象为数据库表、数仓物理表、系统台账表；不编制指标口径字典'],
            ['范围', f'{len(DOMAINS)}个数据域×{len(SYSTEMS)}个系统', '覆盖业务系统、数仓、BI、IAM、HR与支付清结算'],
            ['扫描器版本', SCAN_VERSION, '敏感字段扫描与物理指纹采集版本'],
            ['目录原则', '一物一档、一键去重、owner闭环、密级证据化', '同一物理资产键只允许一个有效目录条目'],
        ], [22, 32, 72])
    rows = [[dcode, dname, desc, DOMAIN_OWNER[dcode], OWNER_NAME[DOMAIN_OWNER[dcode]]] for dcode, dname, desc in DOMAINS]
    rows += [[scode, sname, desc, '平台技术owner', '数仓与BI平台组' if scode in ('DWH', 'BI') else '平台与权限治理组'] for scode, sname, _, desc in SYSTEMS]
    new_table_sheet(wb, '数据域与系统范围', '数据域与系统范围定义（业务域owner vs 平台技术owner）',
        ['编码', '名称', '范围说明', '责任类型', '默认责任组'], rows, [14, 24, 58, 18, 24])
    new_table_sheet(wb, 'owner名册与RACI', 'owner名册、职责边界与备份责任（盘点窗口内有效）',
        ['ownerID', 'owner组', '负责人', '所属部门', '状态', '职责说明'],
        [list(o) for o in OWNERS], [16, 22, 12, 22, 12, 60])
    new_table_sheet(wb, '密级分级与证据规则', '数据密级 L1-L4 分级定义与敏感扫描证据规则',
        ['密级', '名称', '判定定义', '管控要求'],
        [list(x) for x in LEVEL_DEFINITIONS], [10, 14, 68, 54])
    tag_rows = [[tag, TAG_LABEL[tag], 'L' + str(level), '扫描字段名、字段注释、样本模式命中该标签时，资产推断密级不低于对应等级'] for tag, level in sorted(TAG_LEVEL.items(), key=lambda kv: (kv[1], kv[0]))]
    new_table_sheet(wb, '敏感标签映射', '敏感标签到最低密级的映射规则',
        ['敏感标签', '标签中文名', '最低密级', '证据解释'], tag_rows, [24, 22, 12, 72])
    new_table_sheet(wb, '必填字段与去重规则', '目录必填字段、完整性与重复登记判定规则',
        ['规则项', '规则内容', '判定/计算口径'],
        [
            ['必填字段', '、'.join(REQUIRED_FIELDS), f'目录完整性=已填必填字段数/{len(REQUIRED_FIELDS)}'],
            ['物理资产键', '系统编码.库表schema.标准化物理表名', '同一物理资产键只能保留一个有效目录条目'],
            ['重复登记', '同一物理资产键出现≥2个登记条目', '主登记保留，其余标记冗余并合并审计映射'],
            ['硬性无主', 'owner为空，或反馈为部门否认/责任人离职/系统迁移未交接', '计入无主资产；未反馈只计owner待确认，不计硬性无主'],
            ['密级错标', '登记密级与扫描推断密级不一致；空值按漏标计', '低估/漏标优先整改；高估也纳入目录质量治理'],
        ], [18, 58, 72])
    new_table_sheet(wb, '整改优先级与SLA', '无主、密级错标、重复登记与owner待确认整改优先级',
        ['优先级', '触发条件', '整改期限', '验收要求'],
        [
            ['P0', '硬性无主且推断密级L4；或L4资产被低估/漏标', '2026-02-03 18:00 CST', 'owner/密级回写且权限策略生效'],
            ['P1', '硬性无主且推断密级L3；或L3资产被低估/漏标', '2026-02-10 18:00 CST', 'owner/密级回写并完成抽审'],
            ['P2', '重复登记、一般错标、owner待确认、其他硬性无主', '2026-02-24 18:00 CST', '冗余条目停用，目录回写并保留审计映射'],
            ['P3', '常规目录质量优化', '2026-03-31 18:00 CST', '纳入季度元数据质量复盘'],
        ], [10, 58, 26, 54])
    wb.save(os.path.join(ATT, '附件01_目录编制规范与分级口径.xlsx'))

    # 附件02：全司数据资产登记扫描明细
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ent_rows = [[
        e['entry_id'], e['asset_id'], e['physical_key'], e['domain_name'], e['system'], e['schema'], e['registered_table'],
        e['desc'], e['freq'], e['criticality'], e['owner_id'], e['owner_name'], e['sensitivity'] or '未标密',
        e['source'], e['duplicate_group'] or '-', e['duplicate_role'], e['duplicate_evidence']
    ] for e in ENTRIES]
    new_table_sheet(wb, '目录登记条目明细', f'全司数据资产目录登记条目扫描明细（截止 {CUTOFF}）',
        ['目录条目ID', '资产ID', '物理资产键', '数据域', '系统编码', 'schema', '登记表名', '业务描述', '更新频率', '关键等级',
         '登记ownerID', '登记owner组', '登记密级', '登记来源批次', '重复组', '登记角色', '重复/登记证据'],
        ent_rows, [14, 16, 38, 12, 10, 10, 28, 44, 14, 10, 16, 20, 10, 22, 10, 12, 48])
    scan_rows = [[
        a['asset_id'], a['physical_key'], a['domain_name'], a['system'], a['schema'], a['table'],
        a['rows'], a['fields'], a['freq'], a['criticality'], SCAN_VERSION, CUTOFF,
        f"sha256:{stable_num(a['physical_key'], 1000000000, 9999999999)}"
    ] for a in ASSETS]
    new_table_sheet(wb, '物理资产扫描指纹', '物理资产扫描指纹与规模证据（每个物理资产唯一一行）',
        ['资产ID', '物理资产键', '数据域', '系统编码', 'schema', '物理表名', '扫描行数', '字段数', '更新频率', '关键等级', '扫描器版本', '扫描截止时间', 'schema指纹'],
        scan_rows, [16, 38, 12, 10, 10, 30, 14, 10, 14, 10, 16, 22, 24])
    state_rows = [[
        a['asset_id'], a['physical_key'], a['freq'], a['criticality'], a['rows'], a['fields'],
        '高' if a['downstream_refs'] >= 25 else ('中' if a['downstream_refs'] >= 10 else '低'),
        a['downstream_refs'], a['query_count_30d'], '生产在用' if a['query_count_30d'] > 20 else '低频使用'
    ] for a in ASSETS]
    new_table_sheet(wb, '资产状态与使用热度', '物理资产生产状态、更新频率与近30天使用热度',
        ['资产ID', '物理资产键', '更新频率', '关键等级', '扫描行数', '字段数', '下游依赖等级', '下游引用数', '近30天查询次数', '使用状态'],
        state_rows, [16, 38, 14, 10, 14, 10, 14, 12, 16, 14])
    wb.save(os.path.join(ATT, '附件02_全司数据资产登记扫描明细.xlsx'))

    # 附件03：owner组织职责与认领反馈
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    new_table_sheet(wb, 'owner名册状态', 'owner组织职责、负责人与盘点窗口有效状态',
        ['ownerID', 'owner组', '负责人', '所属部门', '状态', 'RACI职责说明'],
        [list(o) for o in OWNERS], [16, 24, 12, 24, 12, 62])
    fb_rows = [[
        a['asset_id'], a['physical_key'], a['domain_name'], a['system'], a['owner_id'] or '空缺', a['owner_name'] or '空缺',
        a['owner_feedback'], a['owner_note'], '是无主' if a['hard_ownerless'] else ('待确认' if a['pending_owner'] else '已闭环')
    ] for a in ASSETS]
    new_table_sheet(wb, '资产owner认领反馈', '逐资产owner认领反馈台账（截止盘点窗口）',
        ['资产ID', '物理资产键', '数据域', '系统编码', '登记ownerID', '登记owner组', '反馈状态', '反馈说明', '闭环判定'],
        fb_rows, [16, 38, 12, 10, 16, 22, 16, 58, 14])
    boundary_rows = [[dcode, dname, DOMAIN_OWNER[dcode], OWNER_NAME[DOMAIN_OWNER[dcode]], desc] for dcode, dname, desc in DOMAINS]
    new_table_sheet(wb, '组织职责边界', '数据域业务owner职责边界与默认归属',
        ['数据域编码', '数据域', '默认ownerID', '默认owner组', '职责边界'], boundary_rows, [14, 14, 16, 22, 66])
    dispute_rows = [[
        a['asset_id'], a['physical_key'], a['domain_name'], a['owner_feedback'], a['owner_note'],
        '硬性无主' if a['hard_ownerless'] else '待确认闭环'
    ] for a in ASSETS if a['owner_feedback'] != '已确认']
    new_table_sheet(wb, '无主与待确认争议记录', 'owner无主与待确认争议证据记录',
        ['资产ID', '物理资产键', '数据域', '反馈状态', '争议/空缺说明', '判定'],
        dispute_rows, [16, 38, 12, 16, 64, 16])
    wb.save(os.path.join(ATT, '附件03_owner组织职责与认领反馈.xlsx'))

    # 附件04：敏感字段扫描与密级证据
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    scan_sum_rows = [[
        a['asset_id'], a['physical_key'], a['domain_name'], a['system'], ', '.join(a['tags']), a['tag_labels'],
        len(a['tags']), a['inferred_sensitivity'], a['registered_sensitivity'] or '未标密', a['sensitivity_verdict'],
        '字段名/注释/样本模式三类证据取最高等级'
    ] for a in ASSETS]
    new_table_sheet(wb, '资产敏感扫描汇总', '逐资产敏感字段扫描汇总与登记密级比对',
        ['资产ID', '物理资产键', '数据域', '系统编码', '命中敏感标签', '标签中文名', '命中标签数', '扫描推断密级', '登记密级', '比对判型', '证据规则'],
        scan_sum_rows, [16, 38, 12, 10, 34, 34, 12, 14, 12, 10, 46])
    rule_rows = [[tag, TAG_LABEL[tag], 'L' + str(level), f'字段名或注释命中 {tag}，或样本模式符合该标签；最低密级=L{level}'] for tag, level in sorted(TAG_LEVEL.items(), key=lambda kv: (kv[1], kv[0]))]
    new_table_sheet(wb, '敏感关键字与模式规则', '敏感关键字、样本模式与最低密级映射',
        ['敏感标签', '标签中文名', '最低密级', '扫描规则说明'], rule_rows, [24, 22, 12, 72])
    sample_rows = []
    for a in ASSETS:
        if a['sensitivity_verdict'] != '一致' or LEVEL_RANK[a['inferred_sensitivity']] >= 4:
            for tag in a['tags']:
                if TAG_LEVEL[tag] >= 3:
                    sample_rows.append([
                        a['asset_id'], a['physical_key'], TAG_LABEL[tag],
                        f'{tag}_masked' if tag not in ('bank_account', 'payment_token', 'payroll') else f'{tag}_encrypted',
                        '已脱敏/加密样例', 'L' + str(TAG_LEVEL[tag]), a['registered_sensitivity'] or '未标密', a['inferred_sensitivity'],
                    ])
    new_table_sheet(wb, '敏感字段命中样本', '错标与高风险资产敏感字段命中样本（仅保存脱敏/加密样例）',
        ['资产ID', '物理资产键', '敏感标签', '命中字段样例', '样本形态', '证据最低密级', '登记密级', '扫描推断密级'],
        sample_rows, [16, 38, 18, 28, 22, 14, 12, 14])
    new_table_sheet(wb, '扫描口径说明', '敏感扫描口径、边界与脱敏要求',
        ['口径项', '说明'],
        [
            ['扫描对象', '物理表字段名、字段注释、抽样值模式；不保存明文敏感值'],
            ['推断规则', '资产扫描推断密级=全部命中标签对应最低密级的最高等级'],
            ['错标规则', '登记密级低于扫描推断=低估；高于扫描推断=高估；空值=漏标'],
            ['隐私保护', '本附件只保留掩码、加密形态与证据标签，不包含手机号/证件/银行账号明文'],
        ], [20, 92])
    wb.save(os.path.join(ATT, '附件04_敏感字段扫描与密级证据.xlsx'))

    # 附件05：重复登记候选与使用血缘证据
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    dup_groups = defaultdict(list)
    for e in ENTRIES:
        if e['duplicate_group']:
            dup_groups[e['duplicate_group']].append(e)
    group_rows = []
    for group, es in sorted(dup_groups.items()):
        a = ASSET_BY_KEY[es[0]['physical_key']]
        types = sorted({x['duplicate_evidence'].split('；')[0] for x in es if x['duplicate_role'] == '重复登记'})
        group_rows.append([
            group, a['asset_id'], a['physical_key'], a['domain_name'], a['system'], len(es), len(es) - 1,
            '、'.join(types), a['downstream_refs'], a['query_count_30d'],
            '保留主登记并停用冗余条目；保留映射审计'
        ])
    new_table_sheet(wb, '重复候选总览', '重复登记候选组总览与合并建议',
        ['重复组ID', '资产ID', '物理资产键', '数据域', '系统编码', '登记条目数', '冗余条目数', '重复证据类型', '下游引用数', '近30天查询次数', '合并建议'],
        group_rows, [12, 16, 38, 12, 10, 12, 12, 40, 12, 16, 48])
    dup_entry_rows = [[
        e['duplicate_group'], e['entry_id'], e['asset_id'], e['physical_key'], e['registered_table'], e['source'],
        e['owner_id'], e['owner_name'], e['sensitivity'] or '未标密', e['duplicate_role'], e['duplicate_evidence']
    ] for e in ENTRIES if e['duplicate_group']]
    new_table_sheet(wb, '重复登记条目对照', '重复登记组内逐条目对照与冲突证据',
        ['重复组ID', '目录条目ID', '资产ID', '物理资产键', '登记表名', '登记来源批次', '登记ownerID', '登记owner组', '登记密级', '登记角色', '重复证据'],
        dup_entry_rows, [12, 14, 16, 38, 28, 22, 16, 22, 12, 12, 56])
    usage_rows = [[
        a['asset_id'], a['physical_key'], a['downstream_refs'], a['query_count_30d'],
        'BI报表/数据服务/调度作业/手工分析', '血缘扫描近90天',
        '合并重复条目时不得切断下游引用；以物理资产键重建映射'
    ] for a in ASSETS]
    new_table_sheet(wb, '下游使用与血缘证据', '物理资产下游引用与近30天查询血缘证据',
        ['资产ID', '物理资产键', '下游引用数', '近30天查询次数', '消费方类型', '血缘证据窗口', '合并约束'],
        usage_rows, [16, 38, 12, 16, 42, 18, 64])
    new_table_sheet(wb, '合并保留规则', '重复登记合并保留规则与审计要求',
        ['规则项', '规则内容'],
        [
            ['主登记选择', '优先保留initial-catalog-202601批次且必填字段最完整的条目；同等完整时保留资产ID最小条目'],
            ['物理资产键', '合并后所有下游引用统一指向唯一物理资产键'],
            ['冲突处理', 'owner/密级冲突以owner反馈与敏感扫描证据裁定，不采纳重复条目中的低证据标签'],
            ['审计留痕', '冗余条目标记deprecated，不物理删除血缘映射历史'],
        ], [20, 96])
    wb.save(os.path.join(ATT, '附件05_重复登记候选与使用血缘证据.xlsx'))


# ============================================================
# 4. 生成交付物：目录与治理整改台账（真实公式+缓存）
# ============================================================
def generate_deliverable(stats):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    fcache = {}
    verify_points = {}

    catalog_sheet = '正式数据资产目录'
    audit_sheet = '登记条目去重审计'
    n_assets = len(ASSETS)
    first_data = 3
    last_data = first_data + n_assets - 1

    # Sheet 2 先生成，便于其他表引用。
    cat_rows = []
    for idx, a in enumerate(ASSETS):
        r = first_data + idx
        x_formula = f'=--(C{r}<>"")+--(D{r}<>"")+--(F{r}<>"")+--(G{r}<>"")+--(H{r}<>"")+--(I{r}<>"")+--(J{r}<>"")+--(N{r}<>"")'
        y_formula = f'=X{r}/{len(REQUIRED_FIELDS)}'
        z_formula = f'={level_formula("O" + str(r))}-{level_formula("N" + str(r))}'
        aa_formula = f'=IF(OR(J{r}="",K{r}="部门否认",K{r}="责任人离职",K{r}="系统迁移未交接",K{r}="空缺未填"),1,0)'
        ab_formula = f'=IF(N{r}<>O{r},1,0)'
        ac_formula = f'=IF(S{r}<>"",1,0)'
        issue = []
        if a['hard_ownerless']:
            issue.append('无主')
        if a['pending_owner']:
            issue.append('owner待确认')
        if a['sensitivity_verdict'] != '一致':
            issue.append('密级' + a['sensitivity_verdict'])
        if a['duplicated']:
            issue.append('重复登记')
        action_parts = []
        if a['hard_ownerless']:
            action_parts.append('指定owner')
        if a['pending_owner']:
            action_parts.append('闭环owner反馈')
        if a['sensitivity_verdict'] != '一致':
            action_parts.append(f"密级改为{a['final_sensitivity']}")
        if a['duplicated']:
            action_parts.append('合并重复条目')
        cat_rows.append([
            a['asset_id'], a['physical_key'], a['domain_name'], a['system'], a['schema'], a['table'], a['desc'],
            a['freq'], a['criticality'], a['owner_id'], a['owner_feedback'], a['owner_verdict'], a['final_owner_name'],
            a['registered_sensitivity'], a['inferred_sensitivity'], a['sensitivity_verdict'], a['final_sensitivity'], a['tag_labels'],
            a['duplicate_group'], '主登记' if a['duplicated'] else '唯一登记', a['rows'], a['fields'], a['downstream_refs'],
            (x_formula, a['required_filled']),
            (y_formula, round(a['catalog_completeness'], 6)),
            (z_formula, a['sensitivity_diff']),
            (aa_formula, int(a['hard_ownerless'])),
            (ab_formula, int(a['sensitivity_verdict'] != '一致')),
            (ac_formula, int(a['duplicated'])),
            a['priority'], '；'.join(issue) if issue else '无', '；'.join(action_parts) if action_parts else '例行维护',
            remediation_deadline(a['priority']), '附件02扫描+附件03反馈+附件04敏感证据+附件05血缘'
        ])
    cat_headers = ['资产ID', '物理资产键', '数据域', '系统编码', 'schema', '物理表名', '业务描述', '更新频率', '关键等级',
                   '登记ownerID', 'owner反馈状态', 'owner判定', '目录owner/状态', '登记密级', '扫描推断密级', '密级判型', '建议最终密级',
                   '敏感证据标签', '重复组ID', '登记角色', '扫描行数', '字段数', '下游引用数', '必填已填数', '目录完整性',
                   '密级级差(推断-登记)', '无主标记', '错标标记', '重复标记', '整改优先级', '问题组合', '整改动作', '整改期限', '证据来源']
    new_table_sheet(wb, catalog_sheet, '棉朵BloomBaby全司零售物理数据资产正式目录（去重后表级资产）',
        cat_headers, cat_rows,
        [16, 38, 12, 10, 10, 28, 42, 14, 10, 16, 16, 10, 22, 10, 12, 10, 12, 34, 10, 12, 14, 10, 12, 12, 12, 16, 10, 10, 10, 10, 28, 36, 22, 44],
        fmts={25: '0.00%'}, formula_cache=fcache)

    # Sheet 7：登记条目去重审计
    audit_rows = []
    audit_first = 3
    for idx, e in enumerate(ENTRIES):
        r = audit_first + idx
        dup_count = len(ENTRIES_BY_KEY[e['physical_key']])
        audit_rows.append([
            e['entry_id'], e['asset_id'], e['physical_key'], e['domain_name'], e['system'], e['schema'], e['registered_table'],
            e['owner_id'], e['owner_name'], e['sensitivity'] or '', e['source'], e['duplicate_group'], e['duplicate_role'],
            (f'=COUNTIF($C$3:$C${audit_first + len(ENTRIES) - 1},C{r})', dup_count),
            '保留' if e['duplicate_role'] != '重复登记' else '停用合并', e['duplicate_evidence']
        ])
    audit_headers = ['目录条目ID', '资产ID', '物理资产键', '数据域', '系统编码', 'schema', '登记表名', '登记ownerID', '登记owner组', '登记密级',
                     '登记来源批次', '重复组ID', '登记角色', '同键条目数', '处置建议', '证据说明']
    new_table_sheet(wb, audit_sheet, '目录登记条目去重审计（含重复登记保留/停用建议）',
        audit_headers, audit_rows, [14, 16, 38, 12, 10, 10, 28, 16, 22, 12, 22, 10, 12, 12, 14, 58], formula_cache=fcache)

    # Sheet 1：目录编制总览（公式引用正式目录与审计表）
    ws = wb.create_sheet('目录编制总览', 0)
    write_title(ws, '全司零售数据资产大盘点目录编制总览', 5)
    summary_headers = ['指标', '结果', '公式/口径', '证据位置', '治理解释']
    reg_last = audit_first + len(ENTRIES) - 1
    def fc(formula, cached):
        return (formula, cached)
    s_scope = stats['scope']; s_owner = stats['owner']; s_sens = stats['sensitivity']; s_dup = stats['duplicates']; s_quality = stats['quality']; s_fix = stats['remediation']
    rows = [
        ['登记条目总数', fc(f'=COUNTA(\'{audit_sheet}\'!A3:A{reg_last})', s_scope['registered_entries']), 'COUNTA(登记条目去重审计!条目ID)', '登记条目去重审计', '含重复登记的原始目录导出条目数'],
        ['去重后物理资产数', fc(f'=COUNTA(\'{catalog_sheet}\'!A3:A{last_data})', s_scope['unique_physical_assets']), 'COUNTA(正式数据资产目录!资产ID)', '正式数据资产目录', '同一物理资产键只保留一个正式目录条目'],
        ['冗余登记条目数', fc('=B3-B4', s_scope['redundant_entries']), '登记条目总数-去重后物理资产数', '重复登记判例', '应停用合并的冗余目录条目数'],
        ['重复登记判例组数', fc('=COUNTA(重复登记判例!A3:A200)', s_dup['duplicate_groups']), 'COUNTA(重复登记判例!重复组ID)', '重复登记判例', '同一物理资产键出现多条登记的判例组'],
        ['硬性无主资产数', fc(f'=COUNTIF(\'{catalog_sheet}\'!L3:L{last_data},"无主")', s_owner['hard_ownerless_assets']), 'COUNTIF(owner判定,"无主")', 'owner责任覆盖与无主资产', 'owner为空/部门否认/责任人离职/系统迁移未交接'],
        ['owner待确认资产数', fc(f'=COUNTIF(\'{catalog_sheet}\'!L3:L{last_data},"待确认")', s_owner['pending_confirmation_assets']), 'COUNTIF(owner判定,"待确认")', 'owner责任覆盖与无主资产', '未反馈不计硬性无主，但计入闭环风险'],
        ['owner已确认覆盖率', fc(f'=COUNTIF(\'{catalog_sheet}\'!L3:L{last_data},"已确认")/B4', s_owner['owner_coverage_rate']), '已确认资产数/物理资产数', 'owner责任覆盖与无主资产', '正式目录owner书面确认比例'],
        ['密级错标判例数', fc(f'=COUNTIF(\'{catalog_sheet}\'!P3:P{last_data},"低估")+COUNTIF(\'{catalog_sheet}\'!P3:P{last_data},"高估")+COUNTIF(\'{catalog_sheet}\'!P3:P{last_data},"漏标")', s_sens['mismatch_total']), '低估+高估+漏标', '密级错标判例', '登记密级与扫描证据推断密级不一致'],
        ['其中：低估判例数', fc(f'=COUNTIF(\'{catalog_sheet}\'!P3:P{last_data},"低估")', s_sens['under_labeled']), 'COUNTIF(密级判型,"低估")', '密级错标判例', '登记低于证据推断，存在越权访问风险'],
        ['其中：高估判例数', fc(f'=COUNTIF(\'{catalog_sheet}\'!P3:P{last_data},"高估")', s_sens['over_labeled']), 'COUNTIF(密级判型,"高估")', '密级错标判例', '登记高于证据推断，造成共享效率损失'],
        ['其中：漏标判例数', fc(f'=COUNTIF(\'{catalog_sheet}\'!P3:P{last_data},"漏标")', s_sens['missing_label']), 'COUNTIF(密级判型,"漏标")', '密级错标判例', '登记为空但扫描证据给出最低密级'],
        ['最终L3/L4敏感资产数', fc(f'=COUNTIF(\'{catalog_sheet}\'!Q3:Q{last_data},"L3")+COUNTIF(\'{catalog_sheet}\'!Q3:Q{last_data},"L4")', s_sens['high_sensitive_l3_l4']), 'COUNTIF(建议最终密级,L3/L4)', '正式数据资产目录', '需最小权限、脱敏与强审计的资产数'],
        ['平均目录完整性', fc(f'=AVERAGE(\'{catalog_sheet}\'!Y3:Y{last_data})', s_quality['average_catalog_completeness']), 'AVERAGE(目录完整性)', '正式数据资产目录', f'{len(REQUIRED_FIELDS)}个必填字段平均填写比例'],
        ['整改任务总数', fc('=COUNTA(整改优先级与SLA台账!A3:A200)', s_fix['total_tasks']), 'COUNTA(整改任务ID)', '整改优先级与SLA台账', '无主+错标+重复+待确认闭环任务'],
    ]
    write_table(ws, 2, summary_headers, rows, [26, 18, 44, 28, 58], fmts={2: '0.00%'}, formula_cache=fcache, sheet_name='目录编制总览')
    # 百分比格式只应用于覆盖率/完整性行；其他整数保持常规。
    for rr in (9, 15):
        ws.cell(row=rr, column=2).number_format = '0.00%'
    for rr in range(3, 17):
        if rr not in (9, 15):
            ws.cell(row=rr, column=2).number_format = '0'
    verify_points.update({
        ('目录编制总览', 'B3'): s_scope['registered_entries'],
        ('目录编制总览', 'B4'): s_scope['unique_physical_assets'],
        ('目录编制总览', 'B5'): s_scope['redundant_entries'],
        ('目录编制总览', 'B6'): s_dup['duplicate_groups'],
        ('目录编制总览', 'B7'): s_owner['hard_ownerless_assets'],
        ('目录编制总览', 'B8'): s_owner['pending_confirmation_assets'],
        ('目录编制总览', 'B9'): s_owner['owner_coverage_rate'],
        ('目录编制总览', 'B10'): s_sens['mismatch_total'],
        ('目录编制总览', 'B11'): s_sens['under_labeled'],
        ('目录编制总览', 'B12'): s_sens['over_labeled'],
        ('目录编制总览', 'B13'): s_sens['missing_label'],
        ('目录编制总览', 'B14'): s_sens['high_sensitive_l3_l4'],
        ('目录编制总览', 'B15'): s_quality['average_catalog_completeness'],
        ('目录编制总览', 'B16'): s_fix['total_tasks'],
    })

    # Sheet 3：数据域×系统矩阵
    matrix_headers = ['数据域'] + SYSTEM_ORDER + ['合计', '占物理资产比例']
    matrix_rows = []
    matrix_start = 3
    for di, dcode in enumerate(DOMAIN_ORDER):
        r = matrix_start + di
        vals = [DOMAIN_NAME[dcode]]
        total = 0
        for si, scode in enumerate(SYSTEM_ORDER):
            col = get_column_letter(2 + si)
            cnt = stats['domain_system_matrix'][dcode][scode]
            total += cnt
            vals.append((f'=COUNTIFS(\'{catalog_sheet}\'!$C$3:$C${last_data},$A{r},\'{catalog_sheet}\'!$D$3:$D${last_data},{col}$2)', cnt))
        last_sys_col = get_column_letter(1 + len(SYSTEM_ORDER))
        total_col = get_column_letter(2 + len(SYSTEM_ORDER))
        pct_col = get_column_letter(3 + len(SYSTEM_ORDER))
        vals.append((f'=SUM(B{r}:{last_sys_col}{r})', total))
        vals.append((f'={total_col}{r}/$B$4', total / n_assets))
        matrix_rows.append(vals)
    total_row_idx = matrix_start + len(DOMAIN_ORDER)
    total_vals = ['合计']
    for si in range(len(SYSTEM_ORDER)):
        col = get_column_letter(2 + si)
        cnt = sum(stats['domain_system_matrix'][dc][scode] for dc, scode in [(d, SYSTEM_ORDER[si]) for d in DOMAIN_ORDER])
        total_vals.append((f'=SUM({col}{matrix_start}:{col}{total_row_idx - 1})', cnt))
    total_col = get_column_letter(2 + len(SYSTEM_ORDER))
    total_vals.append((f'=SUM({total_col}{matrix_start}:{total_col}{total_row_idx - 1})', n_assets))
    total_vals.append((f'={total_col}{total_row_idx}/$B$4', 1.0))
    matrix_rows.append(total_vals)
    new_table_sheet(wb, '数据域系统矩阵', '数据域 × 系统物理资产分布矩阵（COUNTIFS 实时引用正式目录）',
        matrix_headers, matrix_rows, [14] + [8] * len(SYSTEM_ORDER) + [10, 16], fmts={2 + len(SYSTEM_ORDER) + 1: '0.00%'},
        bold_last=True, formula_cache=fcache)

    # Sheet 4：owner责任覆盖与无主资产
    ws_owner = wb.create_sheet('owner责任覆盖与无主资产')
    write_title(ws_owner, 'owner责任覆盖、闭环状态与硬性无主资产清单', 11)
    own_headers = ['ownerID', 'owner组', '负责数据域', '登记资产数', '已确认数', '待确认数', '硬性无主关联数', '确认覆盖率', '职责说明']
    own_rows = []
    owner_start = 3
    for i, o in enumerate(OWNERS):
        r = owner_start + i
        oid, group, person, dept, status, duty = o
        domains = '、'.join(DOMAIN_NAME[dc] for dc, xo in DOMAIN_OWNER.items() if xo == oid) or '平台技术支撑'
        reg_cnt = sum(1 for a in ASSETS if a['owner_id'] == oid)
        conf_cnt = sum(1 for a in ASSETS if a['owner_id'] == oid and a['owner_verdict'] == '已确认')
        pend_cnt = sum(1 for a in ASSETS if a['owner_id'] == oid and a['owner_verdict'] == '待确认')
        loss_cnt = sum(1 for a in ASSETS if a['owner_id'] == oid and a['owner_verdict'] == '无主')
        own_rows.append([
            oid, group, domains,
            (f'=COUNTIF(\'{catalog_sheet}\'!$J$3:$J${last_data},A{r})', reg_cnt),
            (f'=COUNTIFS(\'{catalog_sheet}\'!$J$3:$J${last_data},A{r},\'{catalog_sheet}\'!$L$3:$L${last_data},"已确认")', conf_cnt),
            (f'=COUNTIFS(\'{catalog_sheet}\'!$J$3:$J${last_data},A{r},\'{catalog_sheet}\'!$L$3:$L${last_data},"待确认")', pend_cnt),
            (f'=COUNTIFS(\'{catalog_sheet}\'!$J$3:$J${last_data},A{r},\'{catalog_sheet}\'!$L$3:$L${last_data},"无主")', loss_cnt),
            (f'=IF(D{r}=0,0,E{r}/D{r})', round(conf_cnt / reg_cnt, 6) if reg_cnt else 0),
            duty,
        ])
    write_table(ws_owner, 2, own_headers, own_rows, [16, 24, 22, 12, 12, 12, 14, 14, 60], fmts={8: '0.00%'}, formula_cache=fcache, sheet_name='owner责任覆盖与无主资产')
    sec_row = owner_start + len(OWNERS) + 2
    ws_owner.cell(row=sec_row, column=1, value='硬性无主资产明细').font = TITLE_FONT
    hard_rows = [[
        a['asset_id'], a['physical_key'], a['domain_name'], a['system'], a['owner_feedback'], a['final_sensitivity'],
        a['priority'], a['owner_note'], '数据治理委员会指定owner+备份owner并回写目录', remediation_deadline(a['priority'])
    ] for a in ASSETS if a['hard_ownerless']]
    write_table(ws_owner, sec_row + 1,
        ['资产ID', '物理资产键', '数据域', '系统编码', '反馈状态', '最终密级', '整改优先级', '证据说明', '整改动作', '期限'],
        hard_rows, [16, 38, 12, 10, 16, 10, 10, 58, 52, 22], formula_cache=fcache, sheet_name='owner责任覆盖与无主资产')

    # Sheet 5：密级错标判例
    mismatch_rows = []
    for a in ASSETS:
        if a['sensitivity_verdict'] != '一致':
            mismatch_rows.append([
                a['asset_id'], a['physical_key'], a['domain_name'], a['system'], a['registered_sensitivity'] or '未标密',
                a['inferred_sensitivity'], a['sensitivity_verdict'], a['sensitivity_diff'], a['tag_labels'],
                '越权访问/泄露风险' if a['sensitivity_verdict'] in ('低估', '漏标') else '共享效率损失/过度管控',
                f"回写密级为{a['inferred_sensitivity']}并联动权限、脱敏、审计策略", a['priority'], remediation_deadline(a['priority'])
            ])
    new_table_sheet(wb, '密级错标判例', '密级错标判例台账：低估/高估/漏标逐资产证据',
        ['资产ID', '物理资产键', '数据域', '系统编码', '登记密级', '扫描推断密级', '错标类型', '级差(推断-登记)', '敏感证据标签', '风险定性', '整改动作', '优先级', '期限'],
        mismatch_rows, [16, 38, 12, 10, 12, 14, 10, 16, 36, 28, 52, 10, 22], formula_cache=fcache)

    # Sheet 6：重复登记判例
    dup_groups = defaultdict(list)
    for e in ENTRIES:
        if e['duplicate_group']:
            dup_groups[e['duplicate_group']].append(e)
    dup_rows = []
    audit_group_col = 'L'
    for group, es in sorted(dup_groups.items()):
        a = ASSET_BY_KEY[es[0]['physical_key']]
        types = sorted({x['duplicate_evidence'].split('；')[0] for x in es if x['duplicate_role'] == '重复登记'})
        dup_rows.append([
            group, a['asset_id'], a['physical_key'], a['domain_name'], a['system'],
            (f'=COUNTIF(\'{audit_sheet}\'!${audit_group_col}$3:${audit_group_col}${reg_last},A{3 + len(dup_rows)})', len(es)),
            len(es) - 1, '、'.join(types),
            len({x['owner_id'] for x in es}), len({x['sensitivity'] for x in es}),
            a['downstream_refs'], '保留主登记；冗余条目deprecated；血缘按物理资产键重映射', '2026-02-24 18:00 CST'
        ])
    new_table_sheet(wb, '重复登记判例', '重复登记判例组：同物理资产键多条目录登记',
        ['重复组ID', '资产ID', '物理资产键', '数据域', '系统编码', '登记条目数', '冗余条目数', '重复证据类型', 'owner冲突数', '密级冲突数', '下游引用数', '合并处置', '期限'],
        dup_rows, [12, 16, 38, 12, 10, 12, 12, 42, 12, 12, 12, 58, 22], formula_cache=fcache)

    # Sheet 8：整改优先级与SLA台账
    tasks = build_remediation_tasks()
    task_rows = [[
        t['task_id'], t['type'], t['priority'], t['asset_id'], t['object'], t['issue'], t['action'], t['owner'], t['deadline'],
        '未开始', '回写目录+权限/血缘联动验证'
    ] for t in tasks]
    new_table_sheet(wb, '整改优先级与SLA台账', '数据目录治理整改任务、优先级与SLA闭环台账',
        ['整改任务ID', '任务类型', '优先级', '资产ID', '对象物理资产键', '问题证据', '整改动作', '责任方', '期限', '状态', '验收要求'],
        task_rows, [12, 18, 10, 16, 38, 48, 62, 22, 22, 10, 42], formula_cache=fcache)

    # Sheet 9：口径说明与复算
    explain_rows = [
        ['资产对象', '物理数据资产/表级目录', '对象是系统物理表、数仓表、BI语义快照表；本题不编制指标口径字典，区别于指标定义/派生口径任务'],
        ['去重口径', '物理资产键=系统编码.schema.标准化物理表名', '同一物理资产键只保留一个正式目录条目；重复登记条目进入审计映射'],
        ['硬性无主口径', 'owner为空或反馈为部门否认/责任人离职/系统迁移未交接', '未反馈只计owner待确认，不与硬性无主混同'],
        ['密级推断口径', '敏感字段证据标签取最高等级', '登记密级低/高/空分别判低估/高估/漏标'],
        ['整改优先级', 'P0/P1/P2/P3按敏感等级与风险类型映射', 'P0最短期限2026-02-03，P1为2026-02-10，P2为2026-02-24'],
        ['公式审计', '交付物含真实Excel公式并注入OOXML缓存值', '打开文件可见公式；openpyxl data_only=True可读取缓存结果'],
    ]
    new_table_sheet(wb, '口径说明与复算', '目录编制口径、公式审计与复算说明',
        ['口径项', '计算/判定规则', '说明与边界'], explain_rows, [20, 56, 86], formula_cache=fcache)

    # 增加跨表、矩阵与明细行缓存值抽检，防止“有公式无缓存”或缓存漂移。
    row_by_table = {a['table']: first_data + i for i, a in enumerate(ASSETS)}
    goods_owner_rows = [a for a in ASSETS if a['owner_id'] == 'OWN-GOODS']
    verify_points.update({
        ('数据域系统矩阵', 'B3'): stats['domain_system_matrix']['GOODS']['ERP'],
        ('数据域系统矩阵', 'M3'): stats['domain_system_matrix']['GOODS']['DWH'],
        ('数据域系统矩阵', 'Q14'): n_assets,
        ('数据域系统矩阵', 'R14'): 1.0,
        ('正式数据资产目录', f"AA{row_by_table['ods_payment_flow']}"): 1,
        ('正式数据资产目录', f"AB{row_by_table['dwd_trade_order_fact']}"): 1,
        ('正式数据资产目录', f"AC{row_by_table['dwd_trade_order_fact']}"): 1,
        ('正式数据资产目录', f"Z{row_by_table['dwd_trade_order_fact']}"): ASSET_BY_TABLE['dwd_trade_order_fact']['sensitivity_diff'],
        ('正式数据资产目录', f"Y{row_by_table['hr_payroll_snapshot']}"): round(ASSET_BY_TABLE['hr_payroll_snapshot']['catalog_completeness'], 6),
        ('owner责任覆盖与无主资产', 'D3'): len(goods_owner_rows),
        ('owner责任覆盖与无主资产', 'E3'): sum(1 for a in goods_owner_rows if a['owner_verdict'] == '已确认'),
        ('重复登记判例', 'F3'): stats['duplicates']['groups']['DUP-01']['entries'],
    })

    out_path = os.path.join(DEL, '全司零售数据资产目录与治理整改台账.xlsx')
    save_workbook_with_cache(wb, out_path, fcache)
    return out_path, verify_points


# ============================================================
# 5. 回读验证、品牌红线与 stats.json
# ============================================================
def verify_deliverable(path, verify_points):
    wb_formula = openpyxl.load_workbook(path, data_only=False, read_only=True)
    formula_cells = []
    for ws in wb_formula.worksheets:
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    formula_cells.append((ws.title, cell.coordinate))
    wb_formula.close()
    wb_data = openpyxl.load_workbook(path, data_only=True, read_only=True)
    missing_cache = [(s, c) for s, c in formula_cells if wb_data[s][c].value is None]
    assert not missing_cache, f'formula cells missing OOXML cached values: {missing_cache[:10]}'
    checked = 0
    for (sheet, coord), expected in verify_points.items():
        actual = wb_data[sheet][coord].value
        if isinstance(expected, float):
            assert actual is not None and abs(float(actual) - expected) < 1e-9, f'{sheet}!{coord}: {actual} != {expected}'
        else:
            assert actual == expected, f'{sheet}!{coord}: {actual} != {expected}'
        checked += 1
    wb_data.close()
    return len(formula_cells), checked, len(formula_cells) - len(missing_cache)


def scan_brand_redlines():
    # 红线词只在运行时拼接用于扫描，不作为文本内容落盘。
    banned = ['朵' + '芽', 'Doo' + 'ya', '乐购' + '优品']
    hits = []
    for folder in (ATT, DEL):
        for fn in sorted(os.listdir(folder)):
            if not fn.endswith('.xlsx'):
                continue
            path = os.path.join(folder, fn)
            with zipfile.ZipFile(path, 'r') as zf:
                blob = b'\n'.join(zf.read(n) for n in zf.namelist() if n.endswith('.xml') or n.endswith('.rels'))
            text = blob.decode('utf-8', errors='ignore')
            for word in banned:
                if word in text:
                    hits.append((path, word))
    assert not hits, f'forbidden brand hits: {hits[:5]}'


def main():
    stats = compute_stats()
    generate_attachments()
    out_path, verify_points = generate_deliverable(stats)
    formula_count, checked, cached_verified = verify_deliverable(out_path, verify_points)
    scan_brand_redlines()
    stats['deliverable'] = dict(
        file=os.path.basename(out_path),
        formula_count=formula_count,
        cached_formula_cells_verified=cached_verified,
        cached_value_checks=checked,
        sheets=openpyxl.load_workbook(out_path, read_only=True).sheetnames,
    )
    with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', os.path.join(HERE, 'stats.json'))
    print('registered_entries=', stats['scope']['registered_entries'], 'unique_physical_assets=', stats['scope']['unique_physical_assets'], 'redundant_entries=', stats['scope']['redundant_entries'])
    print('domain_distribution=', stats['domain_distribution'])
    print('hard_ownerless_assets=', stats['owner']['hard_ownerless_assets'], 'pending_owner=', stats['owner']['pending_confirmation_assets'])
    print('sensitivity_mismatch=', stats['sensitivity']['mismatch_total'], 'under/over/missing=', stats['sensitivity']['under_labeled'], stats['sensitivity']['over_labeled'], stats['sensitivity']['missing_label'])
    print('duplicate_groups=', stats['duplicates']['duplicate_groups'], 'formula_count=', formula_count, 'cached_formula_cells_verified=', cached_verified, 'cached_checks=', checked)


if __name__ == '__main__':
    main()
