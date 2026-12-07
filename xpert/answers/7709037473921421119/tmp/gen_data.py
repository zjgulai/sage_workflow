#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
wave_41 T6 (7709037473921421119): 更新订单处理状态（黑五网一北美全渠道异常处置后订单状态流转更新与OMS/海外仓WMS回写核验）
从零构建 5 份输入附件 (.xlsx) 与 1 份多 Sheet 审计台账交付物 (.xlsx)，并实时计算全部统计指标输出至 tmp/stats.json。
所有派生指标均由原始明细与规则表程序化计算，禁止硬编码。
"""
import json
import os
import sys
from collections import Counter, defaultdict
from openpyxl import Workbook

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
import xlsx_common as xc  # noqa: E402

ATT_DIR = os.path.join(PKG, "attachments")
DLV_DIR = os.path.join(PKG, "deliverables")
os.makedirs(ATT_DIR, exist_ok=True)
os.makedirs(DLV_DIR, exist_ok=True)

FX_USD_CNY = 7.10
SNAPSHOT_TIME = "2025-11-30 20:00 PST"
HIGH_AMOUNT_USD = 200.00
TIMEOUT_LIMIT_MIN = 30
RETRY_LIMIT = 3

# 附件04：合法状态机转移矩阵 (current_state, target_state) -> (required_evidence_types, always_need_approval, high_amt_need_approval, desc)
ALLOWED_TRANSITIONS = {
    ("PENDING_HOLD", "READY_TO_SHIP"): ({"支付网关回执"}, False, False, "支付异常核验通过后释放至待发运"),
    ("PENDING_HOLD", "CANCELLED"): ({"客户取消确认", "主管特批单"}, False, True, "支付超时或客户取消后关闭订单"),
    ("ADDRESS_HOLD", "READY_TO_SHIP"): ({"客户地址确认函"}, False, False, "地址核对修正后释放至待发运"),
    ("ADDRESS_HOLD", "CANCELLED"): ({"客户取消确认", "主管特批单"}, False, True, "无法触达客户或地址不可达取消"),
    ("STOCK_HOLD", "READY_TO_SHIP"): ({"补库调拨单"}, False, False, "海外仓补库或调拨到位后释放待发运"),
    ("STOCK_HOLD", "CANCELLED"): ({"客户取消确认", "主管特批单"}, False, True, "海外仓缺货且客户同意取消"),
    ("RISK_HOLD", "READY_TO_SHIP"): ({"风控放行工单"}, False, True, "风控复核放行至待发运（>=200USD须主管审批）"),
    ("RISK_HOLD", "CANCELLED"): ({"风控放行工单", "主管特批单"}, False, True, "确认欺诈或高风控拒单取消"),
    ("READY_TO_SHIP", "SHIPPED"): ({"补库调拨单", "支付网关回执", "客户地址确认函", "风控放行工单"}, False, False, "海外仓出库回传运单后推进至已发运"),
    ("READY_TO_SHIP", "CANCELLED"): ({"客户取消确认", "主管特批单"}, False, True, "截单成功取消（>=200USD须主管审批）"),
    ("READY_TO_SHIP", "ADDRESS_HOLD"): ({"客户地址确认函"}, False, False, "发运前客户临时改址挂起"),
}

TERMINAL_STATES = {"CANCELLED", "REFUNDED", "SHIPPED"}

# 附件03 Sheet2：WMS 状态 -> OMS 等价状态映射
WMS_TO_OMS_MAP = {
    "READY_TO_SHIP": "READY_TO_SHIP",
    "PICKING": "READY_TO_SHIP",
    "SHIPPED": "SHIPPED",
    "CANCELLED": "CANCELLED",
    "HOLD": "ADDRESS_HOLD",
}

# 棉朵BloomBaby 北美核心 SKU
SKUS = [
    ("BB-1000-GRY", "棉朵轻便折叠婴儿车-星云灰", 289.00),
    ("CS-200-BLK", "棉朵提篮式安全座椅-曜石黑", 245.00),
    ("MB-300-CRM", "棉朵便携新生儿安全提篮-燕麦奶", 168.00),
    ("FM-02-WHT", "棉朵智能恒温辅食机-云朵白", 129.00),
    ("BS-4-OAT", "棉朵有机棉婴儿床品四件套-燕麦色", 88.00),
    ("CM-90-STD", "棉朵透气护脊婴儿床垫-标准款", 156.00),
    ("NB-DB01-M", "棉朵柔护纸尿裤M码4包装", 64.00),
    ("FW-80-6P", "棉朵纯水婴儿湿巾80抽6包装", 36.00),
    ("BF-150-2P", "棉朵PPSU防胀气奶瓶2支装", 48.00),
    ("SC-250-PNK", "棉朵重力球吸管学饮杯-樱花粉", 28.00),
    ("TK-100-WOOD", "棉朵榉木早教感官积木礼盒", 74.00),
]

# 46 笔原始订单数据构造：(seq, channel, wh, sku_idx, qty, exc_type, cur_state, tgt_state, applicant, req_time,
#                      action, ev_id, ev_type, ev_status, approver, app_status, app_time, ev_note,
#                      wms_state, send_time, resp_time, latency, err_code, retries)
RAW_ORDERS = [
    # --- A. 更新成功 (24笔：20笔直连一致 + 4笔 WMS=PICKING 映射一致) ---
    (1, "Shopify独立站", "US-EAST-3PL", 0, 1, "支付待核验", "PENDING_HOLD", "READY_TO_SHIP", "交易异常专员", "2025-11-30 10:05",
     "核对Stripe结算成功回执释放", "EV-BF-001", "支付网关回执", "完整", "北美运营主管", "已审批", "2025-11-30 10:02", "Gateway TXN已入账",
     "READY_TO_SHIP", "2025-11-30 10:06", "2025-11-30 10:12", 6, "OK", 0),
    (2, "Amazon US", "US-WEST-FBA", 1, 1, "风控挂起", "RISK_HOLD", "READY_TO_SHIP", "风控专员", "2025-11-30 10:12",
     "买家实名与账单地址复核通过", "EV-BF-002", "风控放行工单", "完整", "北美风控主管", "已审批", "2025-11-30 10:10", "高额单已完成双人复核",
     "READY_TO_SHIP", "2025-11-30 10:13", "2025-11-30 10:21", 8, "OK", 0),
    (3, "TikTok Shop US", "US-LA-3PL", 2, 1, "地址异常", "ADDRESS_HOLD", "READY_TO_SHIP", "北美客服专员", "2025-11-30 10:18",
     "买家邮件确认门牌号并更新USPS标准地址", "EV-BF-003", "客户地址确认函", "完整", "客服组长", "已审批", "2025-11-30 10:15", "USPS校验通过",
     "PICKING", "2025-11-30 10:19", "2025-11-30 10:28", 9, "OK", 0),
    (4, "Amazon US", "US-WEST-FBA", 3, 1, "库存锁库失败", "STOCK_HOLD", "READY_TO_SHIP", "供应链调度专员", "2025-11-30 10:25",
     "美西FBA补货上架完成重新锁库", "EV-BF-004", "补库调拨单", "完整", "供应链主管", "已审批", "2025-11-30 10:20", "FBA入库批次#W48上架",
     "READY_TO_SHIP", "2025-11-30 10:26", "2025-11-30 10:35", 9, "OK", 0),
    (5, "Shopify独立站", "US-EAST-3PL", 4, 2, "地址异常", "ADDRESS_HOLD", "READY_TO_SHIP", "北美客服专员", "2025-11-30 10:32",
     "补充公寓单元号Apt 4B", "EV-BF-005", "客户地址确认函", "完整", "客服组长", "已审批", "2025-11-30 10:30", "UPS地址校验通过",
     "PICKING", "2025-11-30 10:33", "2025-11-30 10:44", 11, "OK", 0),
    (6, "TikTok Shop US", "US-LA-3PL", 6, 2, "支付待核验", "PENDING_HOLD", "READY_TO_SHIP", "交易异常专员", "2025-11-30 10:40",
     "TikTok结算回执核销通过", "EV-BF-006", "支付网关回执", "完整", "交易主管", "已审批", "2025-11-30 10:38", "批次清算成功",
     "READY_TO_SHIP", "2025-11-30 10:41", "2025-11-30 10:48", 7, "OK", 0),
    (7, "Amazon US", "US-WEST-FBA", 5, 1, "地址异常", "ADDRESS_HOLD", "CANCELLED", "北美客服专员", "2025-11-30 10:48",
     "买家主动放弃修改申请取消", "EV-BF-007", "客户取消确认", "完整", "客服组长", "已审批", "2025-11-30 10:45", "站内信留痕",
     "CANCELLED", "2025-11-30 10:49", "2025-11-30 10:55", 6, "OK", 0),
    (8, "Shopify独立站", "US-LA-3PL", 0, 1, "风控挂起", "RISK_HOLD", "CANCELLED", "风控专员", "2025-11-30 10:55",
     "命中盗卡特征经主管审批取消", "EV-BF-008", "主管特批单", "完整", "北美风控主管", "已审批", "2025-11-30 10:52", "高额欺诈单审批关单",
     "CANCELLED", "2025-11-30 10:56", "2025-11-30 11:04", 8, "OK", 0),
    (9, "Amazon US", "US-WEST-FBA", 7, 3, "支付待核验", "PENDING_HOLD", "READY_TO_SHIP", "交易异常专员", "2025-11-30 11:05",
     "Amazon Pay预授权转实扣完成", "EV-BF-009", "支付网关回执", "完整", "交易主管", "已审批", "2025-11-30 11:01", "授权码一致",
     "READY_TO_SHIP", "2025-11-30 11:06", "2025-11-30 11:18", 12, "OK", 0),
    (10, "TikTok Shop US", "US-EAST-3PL", 8, 2, "库存锁库失败", "STOCK_HOLD", "READY_TO_SHIP", "供应链调度专员", "2025-11-30 11:12",
     "美东3PL释放安全库存锁库成功", "EV-BF-010", "补库调拨单", "完整", "供应链主管", "已审批", "2025-11-30 11:09", "调拨单TR-1130-10",
     "PICKING", "2025-11-30 11:13", "2025-11-30 11:27", 14, "OK", 0),
    (11, "Shopify独立站", "US-EAST-3PL", 1, 1, "库存锁库失败", "STOCK_HOLD", "CANCELLED", "北美客服专员", "2025-11-30 11:20",
     "高额安全座椅缺货买家同意取消", "EV-BF-011", "客户取消确认", "完整", "北美运营主管", "已审批", "2025-11-30 11:18", "高额单主管已批",
     "CANCELLED", "2025-11-30 11:21", "2025-11-30 11:30", 9, "OK", 0),
    (12, "Amazon US", "US-WEST-FBA", 10, 2, "地址异常", "ADDRESS_HOLD", "READY_TO_SHIP", "北美客服专员", "2025-11-30 11:28",
     "邮编纠偏90210→90211", "EV-BF-012", "客户地址确认函", "完整", "客服组长", "已审批", "2025-11-30 11:25", "买家工单确认",
     "READY_TO_SHIP", "2025-11-30 11:29", "2025-11-30 11:39", 10, "OK", 0),
    (13, "Shopify独立站", "US-LA-3PL", 9, 3, "支付待核验", "PENDING_HOLD", "CANCELLED", "交易异常专员", "2025-11-30 11:35",
     "PayPal扣款失败买家取消重拍", "EV-BF-013", "客户取消确认", "完整", "交易主管", "已审批", "2025-11-30 11:33", "工单#TT-8821",
     "CANCELLED", "2025-11-30 11:36", "2025-11-30 11:44", 8, "OK", 0),
    (14, "Amazon US", "US-WEST-FBA", 2, 1, "风控挂起", "RISK_HOLD", "READY_TO_SHIP", "风控专员", "2025-11-30 11:45",
     "老客历史复购验证放行", "EV-BF-014", "风控放行工单", "完整", "风控组长", "已审批", "2025-11-30 11:42", "低风险(<200USD)",
     "READY_TO_SHIP", "2025-11-30 11:46", "2025-11-30 11:57", 11, "OK", 0),
    (15, "TikTok Shop US", "US-LA-3PL", 3, 1, "地址异常", "ADDRESS_HOLD", "READY_TO_SHIP", "北美客服专员", "2025-11-30 11:55",
     "补充收件人联系电话与街道名", "EV-BF-015", "客户地址确认函", "完整", "客服组长", "已审批", "2025-11-30 11:52", "FedEx可派送",
     "PICKING", "2025-11-30 11:56", "2025-11-30 12:10", 14, "OK", 0),
    (16, "Shopify独立站", "US-EAST-3PL", 5, 1, "支付待核验", "PENDING_HOLD", "READY_TO_SHIP", "交易异常专员", "2025-11-30 12:08",
     "Shop Pay分期放款确认", "EV-BF-016", "支付网关回执", "完整", "交易主管", "已审批", "2025-11-30 12:05", "实收已入账",
     "READY_TO_SHIP", "2025-11-30 12:09", "2025-11-30 12:24", 15, "OK", 0),
    (17, "Amazon US", "US-WEST-FBA", 6, 2, "库存锁库失败", "STOCK_HOLD", "READY_TO_SHIP", "供应链调度专员", "2025-11-30 12:20",
     "从美西备仓划拨补足", "EV-BF-017", "补库调拨单", "完整", "供应链主管", "已审批", "2025-11-30 12:17", "调拨单TR-1130-17",
     "READY_TO_SHIP", "2025-11-30 12:21", "2025-11-30 12:36", 15, "OK", 0),
    (18, "TikTok Shop US", "US-EAST-3PL", 4, 1, "风控挂起", "RISK_HOLD", "CANCELLED", "风控专员", "2025-11-30 12:30",
     "批量刷单嫌疑取消", "EV-BF-018", "风控放行工单", "完整", "北美风控主管", "已审批", "2025-11-30 12:28", "风控拒单留痕",
     "CANCELLED", "2025-11-30 12:31", "2025-11-30 12:41", 10, "OK", 0),
    (19, "Shopify独立站", "US-LA-3PL", 10, 1, "地址异常", "READY_TO_SHIP", "ADDRESS_HOLD", "北美客服专员", "2025-11-30 12:42",
     "出库前买家来电修改收货地址挂起", "EV-BF-019", "客户地址确认函", "完整", "客服组长", "已审批", "2025-11-30 12:40", "未打单成功挂起",
     "HOLD", "2025-11-30 12:43", "2025-11-30 12:51", 8, "OK", 0),
    (20, "Amazon US", "US-WEST-FBA", 8, 2, "支付待核验", "READY_TO_SHIP", "SHIPPED", "履约调度专员", "2025-11-30 12:55",
     "FBA出库回传UPS运单同步已发运", "EV-BF-020", "支付网关回执", "完整", "履约组长", "已审批", "2025-11-30 12:52", "运单1Z999AA101",
     "SHIPPED", "2025-11-30 12:56", "2025-11-30 13:05", 9, "OK", 0),
    (21, "Shopify独立站", "US-EAST-3PL", 7, 2, "地址异常", "READY_TO_SHIP", "CANCELLED", "北美客服专员", "2025-11-30 13:05",
     "打单前成功截单取消", "EV-BF-021", "客户取消确认", "完整", "客服组长", "已审批", "2025-11-30 13:02", "金额<200USD",
     "CANCELLED", "2025-11-30 13:06", "2025-11-30 13:18", 12, "OK", 0),
    (22, "TikTok Shop US", "US-LA-3PL", 2, 1, "支付待核验", "PENDING_HOLD", "READY_TO_SHIP", "交易异常专员", "2025-11-30 13:18",
     "支付渠道对账补单成功", "EV-BF-022", "支付网关回执", "完整", "交易主管", "已审批", "2025-11-30 13:15", "回执核销无误",
     "READY_TO_SHIP", "2025-11-30 13:19", "2025-11-30 13:33", 14, "OK", 0),
    (23, "Amazon US", "US-WEST-FBA", 4, 2, "库存锁库失败", "STOCK_HOLD", "READY_TO_SHIP", "供应链调度专员", "2025-11-30 13:30",
     "退货良品回库重新锁定", "EV-BF-023", "补库调拨单", "完整", "供应链主管", "已审批", "2025-11-30 13:26", "良品检验入库",
     "READY_TO_SHIP", "2025-11-30 13:31", "2025-11-30 13:49", 18, "OK", 0),
    (24, "Shopify独立站", "US-EAST-3PL", 3, 1, "风控挂起", "RISK_HOLD", "READY_TO_SHIP", "风控专员", "2025-11-30 13:45",
     "银行3DS验证通过放行", "EV-BF-024", "风控放行工单", "完整", "风控组长", "已审批", "2025-11-30 13:40", "3DS校验通过",
     "READY_TO_SHIP", "2025-11-30 13:46", "2025-11-30 14:02", 16, "OK", 0),

    # --- B. 待重试同步 (3笔：ERR_PENDING_LAG, 耗时 <=30m 含刚好30m边界, 重试<3) ---
    (25, "Shopify独立站", "US-EAST-3PL", 5, 1, "地址异常", "ADDRESS_HOLD", "READY_TO_SHIP", "北美客服专员", "2025-11-30 14:10",
     "客户确认新地址后推仓", "EV-BF-025", "客户地址确认函", "完整", "客服组长", "已审批", "2025-11-30 14:06", "凭证齐全",
     "HOLD", "2025-11-30 14:11", "2025-11-30 14:29", 18, "ERR_PENDING_LAG", 1),
    (26, "Amazon US", "US-WEST-FBA", 6, 3, "库存锁库失败", "STOCK_HOLD", "READY_TO_SHIP", "供应链调度专员", "2025-11-30 14:25",
     "FBA补库单已生效待仓端消费队列", "EV-BF-026", "补库调拨单", "完整", "供应链主管", "已审批", "2025-11-30 14:21", "黑五峰值队列延迟",
     "HOLD", "2025-11-30 14:26", "2025-11-30 14:50", 24, "ERR_PENDING_LAG", 2),
    (27, "TikTok Shop US", "US-LA-3PL", 10, 2, "支付待核验", "PENDING_HOLD", "READY_TO_SHIP", "交易异常专员", "2025-11-30 14:40",
     "TikTok回执确认释放，刚好30分钟同步边界", "EV-BF-027", "支付网关回执", "完整", "交易主管", "已审批", "2025-11-30 14:37", "30分钟边界不触发超时回滚",
     "HOLD", "2025-11-30 14:41", "2025-11-30 15:11", 30, "ERR_PENDING_LAG", 2),

    # --- C. 回滚-同步超时 (4笔：ERR_TIMEOUT_30M, 耗时 >30m; 2笔 >=200USD P0, 2笔 <200USD P1) ---
    (28, "Shopify独立站", "US-EAST-3PL", 0, 1, "风控挂起", "RISK_HOLD", "READY_TO_SHIP", "风控专员", "2025-11-30 15:00",
     "高额婴儿车风控放行推仓超时", "EV-BF-028", "风控放行工单", "完整", "北美风控主管", "已审批", "2025-11-30 14:55", "美东3PL接口超时38m",
     "SYNC_TIMEOUT", "2025-11-30 15:01", "2025-11-30 15:39", 38, "ERR_TIMEOUT_30M", 3),
    (29, "Amazon US", "US-WEST-FBA", 1, 1, "支付待核验", "PENDING_HOLD", "READY_TO_SHIP", "交易异常专员", "2025-11-30 15:15",
     "高额安全座椅支付核销推仓超时", "EV-BF-029", "支付网关回执", "完整", "北美运营主管", "已审批", "2025-11-30 15:12", "FBA回写超时46m",
     "SYNC_TIMEOUT", "2025-11-30 15:16", "2025-11-30 16:02", 46, "ERR_TIMEOUT_30M", 3),
    (30, "TikTok Shop US", "US-LA-3PL", 3, 1, "地址异常", "ADDRESS_HOLD", "READY_TO_SHIP", "北美客服专员", "2025-11-30 15:30",
     "地址修正后推美西自营仓超时", "EV-BF-030", "客户地址确认函", "完整", "客服组长", "已审批", "2025-11-30 15:26", "LA仓网关超时35m",
     "SYNC_TIMEOUT", "2025-11-30 15:31", "2025-11-30 16:06", 35, "ERR_TIMEOUT_30M", 3),
    (31, "Shopify独立站", "US-EAST-3PL", 8, 2, "库存锁库失败", "STOCK_HOLD", "READY_TO_SHIP", "供应链调度专员", "2025-11-30 15:45",
     "补库释放推仓超时54m", "EV-BF-031", "补库调拨单", "完整", "供应链主管", "已审批", "2025-11-30 15:41", "3PL API无响应",
     "SYNC_TIMEOUT", "2025-11-30 15:46", "2025-11-30 16:40", 54, "ERR_TIMEOUT_30M", 3),

    # --- D. 回滚-仓端冲突 (3笔：2笔 ERR_OOS_LOCK 回滚至 STOCK_HOLD，1笔 ERR_STATE_CONFLICT 回滚至原态) ---
    (32, "Amazon US", "US-WEST-FBA", 0, 1, "支付待核验", "PENDING_HOLD", "READY_TO_SHIP", "交易异常专员", "2025-11-30 16:00",
     "支付释放但美西FBA实库已被大促抢空拒单", "EV-BF-032", "支付网关回执", "完整", "北美运营主管", "已审批", "2025-11-30 15:56", "WMS拒单缺货，按ST-04回滚至STOCK_HOLD",
     "REJECTED_OOS", "2025-11-30 16:01", "2025-11-30 16:12", 11, "ERR_OOS_LOCK", 1),
    (33, "TikTok Shop US", "US-LA-3PL", 4, 2, "地址异常", "ADDRESS_HOLD", "READY_TO_SHIP", "北美客服专员", "2025-11-30 16:15",
     "地址修正释放但LA仓床品实物不足拒单", "EV-BF-033", "客户地址确认函", "完整", "客服组长", "已审批", "2025-11-30 16:10", "按ST-04回滚至STOCK_HOLD待调拨",
     "REJECTED_OOS", "2025-11-30 16:16", "2025-11-30 16:28", 12, "ERR_OOS_LOCK", 1),
    (34, "Shopify独立站", "US-EAST-3PL", 1, 1, "风控挂起", "READY_TO_SHIP", "CANCELLED", "北美客服专员", "2025-11-30 16:30",
     "买家申请截单取消但美东3PL已装车发运", "EV-BF-034", "客户取消确认", "完整", "北美运营主管", "已审批", "2025-11-30 16:25", "实仓已SHIPPED，OMS截单冲突回滚原态",
     "SHIPPED", "2025-11-30 16:31", "2025-11-30 16:40", 9, "ERR_STATE_CONFLICT", 1),

    # --- E. 拦截-非法跨态 (4笔：ST-01 拦截，不触发 WMS 回写) ---
    (35, "Amazon US", "US-WEST-FBA", 2, 1, "支付待核验", "PENDING_HOLD", "SHIPPED", "履约调度专员", "2025-11-30 16:45",
     "试图从支付挂起直接跳至已发运", "EV-BF-035", "支付网关回执", "完整", "履约组长", "已审批", "2025-11-30 16:42", "跳过READY_TO_SHIP非法跨态",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
    (36, "Shopify独立站", "US-EAST-3PL", 0, 1, "风控挂起", "RISK_HOLD", "SHIPPED", "运营专员", "2025-11-30 17:00",
     "试图绕过待发运将风控单直推已发运", "EV-BF-036", "风控放行工单", "完整", "北美风控主管", "已审批", "2025-11-30 16:56", "非法跨态拦截",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
    (37, "TikTok Shop US", "US-LA-3PL", 5, 1, "地址异常", "ADDRESS_HOLD", "SHIPPED", "北美客服专员", "2025-11-30 17:12",
     "地址挂起态直接申请变更为已发运", "EV-BF-037", "客户地址确认函", "完整", "客服组长", "已审批", "2025-11-30 17:09", "须先转READY_TO_SHIP",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
    (38, "Amazon US", "US-WEST-FBA", 6, 2, "库存锁库失败", "STOCK_HOLD", "SHIPPED", "供应链调度专员", "2025-11-30 17:25",
     "缺货挂起态直接申请变更为已发运", "EV-BF-038", "补库调拨单", "完整", "供应链主管", "已审批", "2025-11-30 17:21", "非法跨态拦截",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),

    # --- F. 拦截-终态逆转 (2笔：ST-01 拦截，P0 1h 高危风险) ---
    (39, "Shopify独立站", "US-LA-3PL", 1, 1, "风控挂起", "CANCELLED", "READY_TO_SHIP", "运营专员", "2025-11-30 17:40",
     "试图将已取消终态订单强行复活发运", "EV-BF-039", "主管特批单", "完整", "北美运营主管", "已审批", "2025-11-30 17:36", "终态CANCELLED不可逆转，须重新下单",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
    (40, "Amazon US", "US-WEST-FBA", 0, 1, "地址异常", "SHIPPED", "CANCELLED", "北美客服专员", "2025-11-30 17:55",
     "试图将已发运终态订单直接改为取消", "EV-BF-040", "客户取消确认", "完整", "客服组长", "已审批", "2025-11-30 17:52", "已发运终态不可直接取消，须走售后拦截/退货",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),

    # --- G. 拦截-缺凭证或未审批 (6笔：ST-02 拦截，含2缺凭证+2不匹配+2高额缺审批) ---
    (41, "TikTok Shop US", "US-LA-3PL", 3, 1, "地址异常", "ADDRESS_HOLD", "READY_TO_SHIP", "北美客服专员", "2025-11-30 18:10",
     "口头称买家已确认但未上传地址确认函", "无", "缺失", "缺失", "-", "未提交", "-", "缺凭证强改拦截",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
    (42, "Amazon US", "US-WEST-FBA", 7, 2, "支付待核验", "PENDING_HOLD", "READY_TO_SHIP", "交易异常专员", "2025-11-30 18:22",
     "未附支付网关入账回执申请强行释放", "无", "缺失", "缺失", "-", "未提交", "-", "缺支付回执拦截",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
    (43, "Shopify独立站", "US-EAST-3PL", 9, 2, "库存锁库失败", "STOCK_HOLD", "READY_TO_SHIP", "供应链调度专员", "2025-11-30 18:35",
     "上传客户聊天截图冒充补库调拨单", "EV-BF-043", "客户地址确认函", "不匹配", "供应链主管", "已审批", "2025-11-30 18:31", "凭证类型不匹配",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
    (44, "TikTok Shop US", "US-EAST-3PL", 10, 1, "地址异常", "ADDRESS_HOLD", "CANCELLED", "北美客服专员", "2025-11-30 18:48",
     "错传支付回执作为取消凭证", "EV-BF-044", "支付网关回执", "不匹配", "客服组长", "已审批", "2025-11-30 18:45", "凭证类型与取消动作不匹配",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
    (45, "Amazon US", "US-WEST-FBA", 0, 1, "风控挂起", "RISK_HOLD", "READY_TO_SHIP", "风控专员", "2025-11-30 19:05",
     "高额婴儿车($289)风控放行凭证完整但主管待审批", "EV-BF-045", "风控放行工单", "完整", "北美风控主管", "待审批", "-", "高额>=200USD未完成主管审批拦截",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
    (46, "Shopify独立站", "US-EAST-3PL", 1, 1, "支付待核验", "PENDING_HOLD", "CANCELLED", "交易异常专员", "2025-11-30 19:20",
     "高额安全座椅($245)取消凭证完整但未提交主管审批", "EV-BF-046", "客户取消确认", "完整", "北美运营主管", "未提交", "-", "高额>=200USD取消未审批拦截",
     "NOT_TRIGGERED", "-", "-", 0, "BLOCKED_PRECHECK", 0),
]

assert len(RAW_ORDERS) == 46, f"Expected 46 orders, got {len(RAW_ORDERS)}"


def evaluate_order(r):
    """严格依据 ST-01 ~ ST-06 规则程序化计算每笔订单的校验与处置结果。"""
    (seq, channel, wh, sku_idx, qty, exc_type, cur_state, tgt_state, applicant, req_time,
     action, ev_id, ev_type, ev_status, approver, app_status, app_time, ev_note,
     wms_state, send_time, resp_time, latency, err_code, retries) = r

    req_id = f"UPD-BF25-{seq:03d}"
    ord_id = f"BF25-US-{seq:03d}"
    batch_id = f"SYNC-1130-{seq:03d}" if wms_state != "NOT_TRIGGERED" else "N/A"
    sku_code, sku_name, unit_price = SKUS[sku_idx]
    amt_usd = round(unit_price * qty, 2)
    amt_cny = round(amt_usd * FX_USD_CNY, 2)

    # ST-01: 状态机合法性前置校验
    if cur_state in TERMINAL_STATES:
        st01_res = "不通过-终态逆转"
        st01_pass = False
    elif (cur_state, tgt_state) not in ALLOWED_TRANSITIONS:
        st01_res = "不通过-非法跨态"
        st01_pass = False
    else:
        st01_res = "通过"
        st01_pass = True

    # ST-02: 凭证与审批完整性校验
    if not st01_pass:
        st02_res = "未执行(ST-01已拦截)"
        st02_pass = False
    else:
        req_ev_types, always_app, high_amt_app, _ = ALLOWED_TRANSITIONS[(cur_state, tgt_state)]
        need_app = always_app or (high_amt_app and amt_usd >= HIGH_AMOUNT_USD)
        if ev_status != "完整" or ev_type not in req_ev_types:
            st02_res = f"不通过-凭证{ev_status}"
            st02_pass = False
        elif need_app and app_status != "已审批":
            st02_res = f"不通过-高额缺审批({app_status})"
            st02_pass = False
        else:
            st02_res = "通过"
            st02_pass = True

    precheck_pass = st01_pass and st02_pass

    # ST-03 & ST-04: OMS-WMS 回写一致性与回滚判定
    mapped_oms = WMS_TO_OMS_MAP.get(wms_state, "-")
    rollback_flag = False
    rollback_usd = 0.0
    rollback_cny = 0.0

    if not precheck_pass:
        sync_verdict = "未触发回写"
        if st01_res == "不通过-终态逆转":
            final_verdict = "拦截-终态逆转"
        elif st01_res == "不通过-非法跨态":
            final_verdict = "拦截-非法跨态"
        else:
            final_verdict = "拦截-缺凭证或未审批"
        final_oms_state = cur_state
    else:
        if err_code == "OK" and mapped_oms == tgt_state and latency <= TIMEOUT_LIMIT_MIN:
            sync_verdict = "一致(含映射)" if wms_state != tgt_state else "一致"
            final_verdict = "更新成功"
            final_oms_state = tgt_state
        elif err_code == "ERR_PENDING_LAG" and latency <= TIMEOUT_LIMIT_MIN and retries < RETRY_LIMIT:
            sync_verdict = "滞后待重试"
            final_verdict = "待重试同步"
            final_oms_state = cur_state
        elif err_code == "ERR_TIMEOUT_30M" or latency > TIMEOUT_LIMIT_MIN:
            sync_verdict = "超时回滚"
            final_verdict = "回滚-同步超时"
            final_oms_state = cur_state
            rollback_flag = True
        elif err_code == "ERR_OOS_LOCK":
            sync_verdict = "仓端缺货冲突回滚"
            final_verdict = "回滚-仓端冲突"
            final_oms_state = "STOCK_HOLD"
            rollback_flag = True
        elif err_code == "ERR_STATE_CONFLICT":
            sync_verdict = "仓端终态冲突回滚"
            final_verdict = "回滚-仓端冲突"
            final_oms_state = cur_state
            rollback_flag = True
        else:
            sync_verdict = "异常回滚"
            final_verdict = "回滚-同步超时"
            final_oms_state = cur_state
            rollback_flag = True

    if rollback_flag:
        rollback_usd = amt_usd
        rollback_cny = amt_cny

    # ST-05: 响应优先级与 SLA
    if (rollback_flag and amt_usd >= HIGH_AMOUNT_USD) or final_verdict == "拦截-终态逆转":
        priority = "P0"
        sla = "1h"
    elif rollback_flag or final_verdict == "拦截-非法跨态":
        priority = "P1"
        sla = "2h"
    elif final_verdict in {"拦截-缺凭证或未审批", "待重试同步"}:
        priority = "P2"
        sla = "4h"
    else:
        priority = "P3"
        sla = "归档留痕"

    # 责任岗位
    if final_verdict == "更新成功":
        owner = "OMS自动归档"
    elif final_verdict == "待重试同步":
        owner = "OMS系统运维(15m轮询)"
    elif final_verdict == "回滚-同步超时":
        owner = "OMS运维+海外仓接口组"
    elif err_code == "ERR_OOS_LOCK":
        owner = "供应链调度专员"
    elif err_code == "ERR_STATE_CONFLICT":
        owner = "交易异常专员+海外仓主管"
    elif final_verdict == "拦截-终态逆转":
        owner = "交易异常主管+客服主管"
    elif final_verdict == "拦截-非法跨态":
        owner = "交易异常专员"
    else:
        owner = f"{applicant}+对应审批主管"

    return {
        "seq": seq,
        "req_id": req_id,
        "ord_id": ord_id,
        "batch_id": batch_id,
        "channel": channel,
        "wh": wh,
        "sku_code": sku_code,
        "sku_name": sku_name,
        "qty": qty,
        "amt_usd": amt_usd,
        "amt_cny": amt_cny,
        "exc_type": exc_type,
        "cur_state": cur_state,
        "tgt_state": tgt_state,
        "applicant": applicant,
        "req_time": req_time,
        "action": action,
        "ev_id": ev_id,
        "ev_type": ev_type,
        "ev_status": ev_status,
        "approver": approver,
        "app_status": app_status,
        "app_time": app_time,
        "ev_note": ev_note,
        "wms_state": wms_state,
        "mapped_oms": mapped_oms,
        "send_time": send_time,
        "resp_time": resp_time,
        "latency": latency,
        "err_code": err_code,
        "retries": retries,
        "st01_res": st01_res,
        "st02_res": st02_res,
        "precheck_pass": precheck_pass,
        "sync_verdict": sync_verdict,
        "final_verdict": final_verdict,
        "final_oms_state": final_oms_state,
        "rollback_flag": rollback_flag,
        "rollback_usd": rollback_usd,
        "rollback_cny": rollback_cny,
        "priority": priority,
        "sla": sla,
        "owner": owner,
    }


def write_att01(records):
    wb = Workbook()
    ws = wb.active
    ws.title = "待更新订单清单"
    headers = [
        "更新申请单号", "订单号", "渠道", "海外仓代码", "SKU编码", "商品名称", "数量",
        "订单金额(USD)", "异常类型", "当前OMS状态", "申请目标状态", "申请人岗位", "申请提交时间(PST)"
    ]
    xc.write_title(ws, f"附件01：棉朵BloomBaby 黑五网一北美全渠道待更新异常订单明细（快照：{SNAPSHOT_TIME}，共{len(records)}笔）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for r in records:
        ws.append([
            r["req_id"], r["ord_id"], r["channel"], r["wh"], r["sku_code"], r["sku_name"], r["qty"],
            r["amt_usd"], r["exc_type"], r["cur_state"], r["tgt_state"], r["applicant"], r["req_time"]
        ])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [15, 14, 15, 14, 14, 28, 7, 14, 13, 15, 15, 14, 18])

    ws2 = wb.create_sheet("快照与基础口径")
    xc.write_title(ws2, "数据快照与主币种说明", 3)
    ws2.append(["参数项", "取值", "说明"])
    xc.style_header(ws2, 2, 3)
    meta_rows = [
        ("品牌主体", "棉朵BloomBaby", "北美全渠道B2C大促异常订单状态流转核验"),
        ("快照时间", SNAPSHOT_TIME, "2025黑五网一（11-28~12-02）高峰期异常处置日切快照"),
        ("覆盖渠道", "Shopify独立站 / Amazon US / TikTok Shop US", "全为北美B2C线上渠道，不含国内渠道"),
        ("覆盖海外仓", "US-WEST-FBA / US-EAST-3PL / US-LA-3PL", "对应美西FBA、美东第三方仓与美西自营海外仓"),
        ("主货币与汇率", f"USD（对照汇率 USD/CNY={FX_USD_CNY:.2f}）", "金额均以USD为主口径，CNY仅作总部财务汇总对照"),
        ("订单总数", len(records), "单笔异常处置后状态更新申请，不含拆单/合单"),
    ]
    for mr in meta_rows:
        ws2.append(list(mr))
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [18, 36, 46])

    path = os.path.join(ATT_DIR, "附件01_北美黑五待更新异常订单明细.xlsx")
    wb.save(path)
    return path


def write_att02(records):
    wb = Workbook()
    ws = wb.active
    ws.title = "处置凭证与审批明细"
    headers = [
        "更新申请单号", "订单号", "异常处置动作", "凭证编号", "凭证类型",
        "凭证完整度", "审批人", "审批状态", "审批时间(PST)", "备注"
    ]
    xc.write_title(ws, f"附件02：棉朵BloomBaby 异常处置凭证与审批记录（共{len(records)}笔）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for r in records:
        ws.append([
            r["req_id"], r["ord_id"], r["action"], r["ev_id"], r["ev_type"],
            r["ev_status"], r["approver"], r["app_status"], r["app_time"], r["ev_note"]
        ])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [15, 14, 34, 12, 16, 11, 14, 10, 18, 30])

    path = os.path.join(ATT_DIR, "附件02_异常处置凭证与审批记录.xlsx")
    wb.save(path)
    return path


def write_att03(records):
    wb = Workbook()
    ws = wb.active
    ws.title = "OMS_WMS回写日志"
    headers = [
        "回写批次号", "更新申请单号", "订单号", "海外仓代码", "OMS预写目标状态",
        "WMS回写状态", "回写发送时间(PST)", "WMS应答时间(PST)", "同步耗时(分钟)", "回写错误码", "重试次数"
    ]
    xc.write_title(ws, f"附件03：OMS与北美海外仓WMS状态回写日志（快照：{SNAPSHOT_TIME}）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for r in records:
        ws.append([
            r["batch_id"], r["req_id"], r["ord_id"], r["wh"], r["tgt_state"],
            r["wms_state"], r["send_time"], r["resp_time"], r["latency"], r["err_code"], r["retries"]
        ])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [16, 15, 14, 14, 17, 16, 18, 18, 13, 20, 9])

    ws2 = wb.create_sheet("WMS_OMS状态映射表")
    xc.write_title(ws2, "海外仓WMS回写状态与OMS等价状态映射字典", 4)
    ws2.append(["WMS回写状态", "映射OMS等价状态", "是否视为一致(当错误码OK且耗时<=30m)", "业务说明"])
    xc.style_header(ws2, 2, 4)
    map_rows = [
        ("READY_TO_SHIP", "READY_TO_SHIP", "是", "仓端已接收待发运指令并完成库位分配"),
        ("PICKING", "READY_TO_SHIP", "是（映射等价）", "仓端已快速进入波次拣货，属待发运后的正常推进，OMS口径视为与READY_TO_SHIP一致"),
        ("SHIPPED", "SHIPPED", "是", "仓端已完成出库扫描并回传承运商运单"),
        ("CANCELLED", "CANCELLED", "是", "仓端已成功截单释放库位"),
        ("HOLD", "ADDRESS_HOLD", "仅目标为ADDRESS_HOLD时为是", "仓端保持挂起态；若目标为READY_TO_SHIP则表示尚未释放成功"),
        ("SYNC_TIMEOUT", "无（超时失败）", "否（触发ST-04回滚）", "超过30分钟未获仓端确认"),
        ("REJECTED_OOS", "无（缺货拒单）", "否（触发ST-04回滚至STOCK_HOLD）", "大促峰值实库不足导致WMS拒单"),
        ("NOT_TRIGGERED", "未发仓", "不适用（前置拦截未触发）", "ST-01/ST-02拦截订单不向WMS下发指令"),
    ]
    for mr in map_rows:
        ws2.append(list(mr))
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [18, 22, 28, 48])

    path = os.path.join(ATT_DIR, "附件03_OMS与海外仓WMS回写状态日志.xlsx")
    wb.save(path)
    return path


def write_att04():
    wb = Workbook()
    ws = wb.active
    ws.title = "合法转移矩阵"
    headers = ["规则序号", "当前OMS状态", "允许目标状态", "所需凭证类型（任一）", "高额审批门槛(USD)", "业务说明"]
    xc.write_title(ws, "附件04：棉朵BloomBaby 北美OMS订单状态机合法转移矩阵", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    for i, ((cur, tgt), (evs, always_app, high_app, desc)) in enumerate(ALLOWED_TRANSITIONS.items(), 1):
        thr = "全部须主管审批" if always_app else (f">=${HIGH_AMOUNT_USD:.2f}须主管审批" if high_app else "常规组长/无需额外高额审批")
        ws.append([f"TR-{i:02d}", cur, tgt, " / ".join(sorted(evs)), thr, desc])
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [10, 16, 16, 36, 24, 38])

    ws2 = wb.create_sheet("禁止转移与终态清单")
    xc.write_title(ws2, "禁止跨态跳转与终态锁定说明", 4)
    ws2.append(["拦截类型", "典型示例(当前->目标)", "规则条款", "处置说明"])
    xc.style_header(ws2, 2, 4)
    forbid_rows = [
        ("非法跨态", "PENDING_HOLD -> SHIPPED", "ST-01", "挂起态禁止跳过READY_TO_SHIP直接推进至SHIPPED"),
        ("非法跨态", "RISK_HOLD -> SHIPPED", "ST-01", "风控挂起单须先放行至READY_TO_SHIP，严禁直跳SHIPPED"),
        ("非法跨态", "ADDRESS_HOLD -> SHIPPED", "ST-01", "地址挂起单须先完成地址确认释放至READY_TO_SHIP"),
        ("非法跨态", "STOCK_HOLD -> SHIPPED", "ST-01", "缺货挂起单须先补库锁库释放至READY_TO_SHIP"),
        ("终态逆转", "CANCELLED -> READY_TO_SHIP", "ST-01 / ST-05", "CANCELLED为不可逆终态，严禁复活发运，定级P0(1h)"),
        ("终态逆转", "SHIPPED -> CANCELLED", "ST-01 / ST-05", "SHIPPED为履约终态，不可直接改为取消，须走退货/拦截工单，定级P0(1h)"),
        ("终态锁定", "REFUNDED -> 任意状态", "ST-01", "REFUNDED为财务闭环终态，禁止任何状态变更"),
    ]
    for fr in forbid_rows:
        ws2.append(list(fr))
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [14, 28, 16, 52])

    path = os.path.join(ATT_DIR, "附件04_订单状态机合法转移矩阵.xlsx")
    wb.save(path)
    return path


def write_att05():
    wb = Workbook()
    ws = wb.active
    ws.title = "状态更新与回滚规则"
    headers = ["规则编码", "规则名称", "判定条件与阈值", "执行动作与口径要求"]
    xc.write_title(ws, "附件05：棉朵BloomBaby 订单处理状态更新、回写核验与回滚口径（ST-01~ST-08）", len(headers))
    ws.append(headers)
    xc.style_header(ws, 2, len(headers))
    rules = [
        ("ST-01", "状态机合法性前置校验",
         "检查(当前OMS状态 -> 申请目标状态)是否存在于《附件04》合法转移矩阵；同时检查当前状态是否属于终态(CANCELLED/REFUNDED/SHIPPED)。",
         "终态逆转判「拦截-终态逆转」，未在矩阵内的跨态判「拦截-非法跨态」；均不触发WMS回写，OMS保持原态。"),
        ("ST-02", "凭证与高额审批完整性校验",
         "仅对ST-01通过的订单校验：① 凭证完整度须为「完整」且凭证类型命中《附件04》所需凭证；② 凡命中高额审批条款（RISK_HOLD->READY_TO_SHIP 或 任意->CANCELLED）且订单金额>=200.00 USD，须满足审批状态==「已审批」。",
         "缺凭证、凭证不匹配或高额缺审批均判「拦截-缺凭证或未审批」，不触发WMS回写，OMS保持原态。"),
        ("ST-03", "OMS-WMS回写一致性判定",
         "仅针对通过ST-01与ST-02的已放行订单（共34笔）：① 一致：回写错误码==OK、WMS映射等价状态==申请目标状态（含PICKING映射为READY_TO_SHIP）、同步耗时<=30分钟；② 滞后待重试：回写错误码==ERR_PENDING_LAG、同步耗时<=30分钟（含30分钟边界）且重试次数<3；③ 超时回滚：回写错误码==ERR_TIMEOUT_30M或同步耗时>30分钟；④ 仓端冲突回滚：回写错误码为ERR_OOS_LOCK或ERR_STATE_CONFLICT。",
         "一致判「更新成功」（执行后OMS状态=目标状态）；滞后判「待重试同步」（纳入15分钟轮询队列，暂不回滚）；超时与冲突触发ST-04回滚。"),
        ("ST-04", "超时与冲突回滚处置",
         "对触发回滚的订单按错误码区分目标回滚态：ERR_TIMEOUT_30M与ERR_STATE_CONFLICT回滚至变更前「当前OMS状态」；ERR_OOS_LOCK（仓端缺货拒单）统一回滚至「STOCK_HOLD」以便供应链补货/转仓。",
         "记录回滚金额（USD）及CNY对照（USD×7.10，保留2位小数），并按ST-05优先级与责任岗位派单跟进。"),
        ("ST-05", "响应优先级与SLA矩阵",
         "P0(1h响应)：单笔金额>=200.00 USD的回滚单（超时/冲突）或「拦截-终态逆转」单；P1(2h响应)：单笔金额<200.00 USD的回滚单或「拦截-非法跨态」单；P2(4h响应)：「拦截-缺凭证或未审批」单或「待重试同步」单；P3(归档留痕)：「更新成功」单。",
         "所有异常队列须按 优先级(P0->P3) -> 订单金额(USD)降序 -> 申请提交时间升序 排列。"),
        ("ST-06", "货币与汇率折算口径",
         "北美全渠道订单统一采用 USD 为主口径（保留2位小数）；人民币汇总对照固定采用基准汇率 USD/CNY = 7.10（2025-10均值），单笔与汇总均精确到分。",
         "不得混用国内CNY主口径或更改汇率基准。"),
        ("ST-07", "核心核验比率口径",
         "前置校验通过率=已放行笔数÷总申请笔数(46)；前置校验拦截率=拦截笔数÷总申请笔数(46)；OMS-WMS回写一致率=更新成功笔数÷已放行笔数(34，不含前置拦截未发仓订单)；最终状态更新成功率=更新成功笔数÷总申请笔数(46)；回滚率(占已放行)=触发回滚笔数÷已放行笔数(34)。",
         "严禁将OMS-WMS回写一致率分母误用为46（总申请笔数）。"),
        ("ST-08", "场景边界与姊妹题区隔",
         "本题限定为2025年黑五网一北美全渠道（Shopify/Amazon US/TikTok Shop US）单笔异常处置后状态更新与海外仓WMS回写核验。",
         "不涉及国内渠道、不涉及拆单/合单批量状态更新，与2026年货节国内批量状态更新任务彻底区隔。"),
    ]
    for rl in rules:
        ws.append(list(rl))
    xc.wrap_all(ws, 2)
    xc.autowidth(ws, [10, 22, 52, 48])

    ws2 = wb.create_sheet("字段字典与数据血缘")
    xc.write_title(ws2, "关键输出字段与附件溯源关系", 4)
    ws2.append(["输出字段", "权威来源", "计算/判定公式", "容差要求"])
    xc.style_header(ws2, 2, 4)
    dict_rows = [
        ("ST-01状态机校验", "附件01 + 附件04", "核对(当前OMS状态, 申请目标状态)是否在合法矩阵及是否触碰终态", "精确匹配，容差0"),
        ("ST-02凭证审批校验", "附件01 + 附件02 + 附件04", "核对凭证完整度、凭证类型及高额(>=200USD)审批状态", "精确匹配，容差0"),
        ("OMS-WMS一致判定", "附件03 + 附件05(ST-03)", "基于映射表核对WMS状态、错误码与同步耗时(<=30m)", "精确匹配，容差0"),
        ("回滚金额(USD/CNY)", "附件01 + 附件05(ST-04/06)", "回滚单订单金额之和；CNY=round(USD×7.10, 2)", "金额容差±0.01"),
        ("OMS-WMS回写一致率", "deliverable回写台账", "更新成功笔数 ÷ 前置校验通过笔数(34)", "百分比容差±0.1pp"),
    ]
    for dr in dict_rows:
        ws2.append(list(dr))
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [20, 24, 48, 22])

    path = os.path.join(ATT_DIR, "附件05_状态更新规则与回滚口径.xlsx")
    wb.save(path)
    return path


def compute_stats(records):
    total = len(records)
    total_usd = round(sum(r["amt_usd"] for r in records), 2)
    total_cny = round(sum(r["amt_cny"] for r in records), 2)

    passed = [r for r in records if r["precheck_pass"]]
    blocked = [r for r in records if not r["precheck_pass"]]
    success = [r for r in records if r["final_verdict"] == "更新成功"]
    picking_mapped = [r for r in success if r["wms_state"] == "PICKING"]
    pending_retry = [r for r in records if r["final_verdict"] == "待重试同步"]
    rollbacks = [r for r in records if r["rollback_flag"]]
    rb_timeout = [r for r in rollbacks if r["final_verdict"] == "回滚-同步超时"]
    rb_conflict = [r for r in rollbacks if r["final_verdict"] == "回滚-仓端冲突"]
    rb_oos = [r for r in rb_conflict if r["err_code"] == "ERR_OOS_LOCK"]
    rb_state_conf = [r for r in rb_conflict if r["err_code"] == "ERR_STATE_CONFLICT"]

    blk_illegal = [r for r in blocked if r["final_verdict"] == "拦截-非法跨态"]
    blk_terminal = [r for r in blocked if r["final_verdict"] == "拦截-终态逆转"]
    blk_ev_app = [r for r in blocked if r["final_verdict"] == "拦截-缺凭证或未审批"]
    blk_missing_ev = [r for r in blk_ev_app if r["ev_status"] == "缺失"]
    blk_mismatch_ev = [r for r in blk_ev_app if r["ev_status"] == "不匹配"]
    blk_high_unapp = [r for r in blk_ev_app if r["ev_status"] == "完整"]

    rb_usd = round(sum(r["rollback_usd"] for r in rollbacks), 2)
    rb_cny = round(sum(r["rollback_cny"] for r in rollbacks), 2)
    rb_timeout_usd = round(sum(r["rollback_usd"] for r in rb_timeout), 2)
    rb_conflict_usd = round(sum(r["rollback_usd"] for r in rb_conflict), 2)
    blocked_usd = round(sum(r["amt_usd"] for r in blocked), 2)
    blocked_cny = round(sum(r["amt_cny"] for r in blocked), 2)
    success_usd = round(sum(r["amt_usd"] for r in success), 2)
    success_cny = round(sum(r["amt_cny"] for r in success), 2)

    by_channel = {}
    for ch in ["Shopify独立站", "Amazon US", "TikTok Shop US"]:
        sub = [r for r in records if r["channel"] == ch]
        sub_pass = [r for r in sub if r["precheck_pass"]]
        sub_ok = [r for r in sub if r["final_verdict"] == "更新成功"]
        sub_rb = [r for r in sub if r["rollback_flag"]]
        sub_blk = [r for r in sub if not r["precheck_pass"]]
        by_channel[ch] = {
            "total": len(sub),
            "passed": len(sub_pass),
            "blocked": len(sub_blk),
            "success": len(sub_ok),
            "pending_retry": sum(1 for r in sub if r["final_verdict"] == "待重试同步"),
            "rollback": len(sub_rb),
            "amt_usd": round(sum(r["amt_usd"] for r in sub), 2),
            "rollback_usd": round(sum(r["rollback_usd"] for r in sub_rb), 2),
            "sync_consistency_pct": round(len(sub_ok) / len(sub_pass) * 100, 1) if sub_pass else 0.0,
        }

    by_wh = {}
    for wh in ["US-WEST-FBA", "US-EAST-3PL", "US-LA-3PL"]:
        sub = [r for r in records if r["wh"] == wh]
        sub_pass = [r for r in sub if r["precheck_pass"]]
        sub_ok = [r for r in sub if r["final_verdict"] == "更新成功"]
        sub_rb = [r for r in sub if r["rollback_flag"]]
        by_wh[wh] = {
            "total": len(sub),
            "passed": len(sub_pass),
            "blocked": sum(1 for r in sub if not r["precheck_pass"]),
            "success": len(sub_ok),
            "pending_retry": sum(1 for r in sub if r["final_verdict"] == "待重试同步"),
            "rollback": len(sub_rb),
            "rollback_usd": round(sum(r["rollback_usd"] for r in sub_rb), 2),
            "sync_consistency_pct": round(len(sub_ok) / len(sub_pass) * 100, 1) if sub_pass else 0.0,
        }

    prio_counts = dict(Counter(r["priority"] for r in records))
    p0_orders = [r["ord_id"] for r in sorted(records, key=lambda x: (-x["amt_usd"], x["req_time"])) if r["priority"] == "P0"]

    stats = {
        "tid": "7709037473921421119",
        "snapshot_time": SNAPSHOT_TIME,
        "fx_usd_cny": FX_USD_CNY,
        "total_orders": total,
        "total_usd": total_usd,
        "total_cny": total_cny,
        "precheck_passed_count": len(passed),
        "precheck_passed_pct": round(len(passed) / total * 100, 1),
        "precheck_blocked_count": len(blocked),
        "precheck_blocked_pct": round(len(blocked) / total * 100, 1),
        "blocked_usd": blocked_usd,
        "blocked_cny": blocked_cny,
        "blocked_breakdown": {
            "illegal_transition": len(blk_illegal),
            "illegal_transition_ids": [r["ord_id"] for r in blk_illegal],
            "terminal_reversal": len(blk_terminal),
            "terminal_reversal_ids": [r["ord_id"] for r in blk_terminal],
            "evidence_or_approval": len(blk_ev_app),
            "missing_evidence": len(blk_missing_ev),
            "missing_evidence_ids": [r["ord_id"] for r in blk_missing_ev],
            "mismatch_evidence": len(blk_mismatch_ev),
            "mismatch_evidence_ids": [r["ord_id"] for r in blk_mismatch_ev],
            "high_amt_unapproved": len(blk_high_unapp),
            "high_amt_unapproved_ids": [r["ord_id"] for r in blk_high_unapp],
        },
        "success_count": len(success),
        "success_usd": success_usd,
        "success_cny": success_cny,
        "picking_mapped_count": len(picking_mapped),
        "picking_mapped_ids": [r["ord_id"] for r in picking_mapped],
        "oms_wms_consistency_pct": round(len(success) / len(passed) * 100, 1),
        "final_update_success_pct": round(len(success) / total * 100, 1),
        "pending_retry_count": len(pending_retry),
        "pending_retry_ids": [r["ord_id"] for r in pending_retry],
        "rollback_count": len(rollbacks),
        "rollback_rate_of_passed_pct": round(len(rollbacks) / len(passed) * 100, 1),
        "rollback_usd": rb_usd,
        "rollback_cny": rb_cny,
        "rollback_breakdown": {
            "sync_timeout_count": len(rb_timeout),
            "sync_timeout_ids": [r["ord_id"] for r in rb_timeout],
            "sync_timeout_usd": rb_timeout_usd,
            "wms_conflict_count": len(rb_conflict),
            "wms_conflict_ids": [r["ord_id"] for r in rb_conflict],
            "wms_conflict_usd": rb_conflict_usd,
            "oos_lock_count": len(rb_oos),
            "oos_lock_ids": [r["ord_id"] for r in rb_oos],
            "state_conflict_count": len(rb_state_conf),
            "state_conflict_ids": [r["ord_id"] for r in rb_state_conf],
        },
        "priority_counts": {p: prio_counts.get(p, 0) for p in ["P0", "P1", "P2", "P3"]},
        "p0_order_ids": p0_orders,
        "by_channel": by_channel,
        "by_warehouse": by_wh,
    }
    return stats


def write_deliverable(records, stats):
    wb = Workbook()

    # Sheet 1: 核验总览与KPI
    ws1 = wb.active
    ws1.title = "核验总览与KPI"
    xc.write_title(ws1, f"棉朵BloomBaby 北美黑五订单处理状态更新与OMS/WMS回写核验总览（快照：{SNAPSHOT_TIME}）", 5)
    ws1.append(["指标分类", "核心指标", "数值（笔/比率）", "金额(USD)", "人民币对照(CNY@7.10)"])
    xc.style_header(ws1, 2, 5)
    kpi_rows = [
        ("总体规模", "待更新异常订单总数", f"{stats['total_orders']} 笔", stats["total_usd"], stats["total_cny"]),
        ("前置校验(ST-01/02)", "前置校验通过（触发WMS回写）", f"{stats['precheck_passed_count']} 笔（{stats['precheck_passed_pct']:.1f}%）",
         round(stats["total_usd"] - stats["blocked_usd"], 2), round(stats["total_cny"] - stats["blocked_cny"], 2)),
        ("前置校验(ST-01/02)", "前置校验拦截（未触发WMS）", f"{stats['precheck_blocked_count']} 笔（{stats['precheck_blocked_pct']:.1f}%）",
         stats["blocked_usd"], stats["blocked_cny"]),
        ("拦截细分", "├ 非法跨态拦截(ST-01)", f"{stats['blocked_breakdown']['illegal_transition']} 笔", "-", "-"),
        ("拦截细分", "├ 终态逆转拦截(ST-01/P0)", f"{stats['blocked_breakdown']['terminal_reversal']} 笔", "-", "-"),
        ("拦截细分", "└ 缺凭证或高额未审批拦截(ST-02)", f"{stats['blocked_breakdown']['evidence_or_approval']} 笔（缺凭证2/不匹配2/高额未审批2）", "-", "-"),
        ("回写核验(ST-03)", "更新成功（OMS-WMS一致，含4笔PICKING映射）", f"{stats['success_count']} 笔（一致率 {stats['oms_wms_consistency_pct']:.1f}%；总成功率 {stats['final_update_success_pct']:.1f}%）",
         stats["success_usd"], stats["success_cny"]),
        ("回写核验(ST-03)", "滞后待重试同步（耗时<=30m且重试<3）", f"{stats['pending_retry_count']} 笔", "-", "-"),
        ("回滚处置(ST-04)", "触发回滚合计（超时4笔+仓端冲突3笔）", f"{stats['rollback_count']} 笔（占已放行 {stats['rollback_rate_of_passed_pct']:.1f}%）",
         stats["rollback_usd"], stats["rollback_cny"]),
        ("回滚细分", "├ 同步超时回滚(ERR_TIMEOUT_30M)", f"{stats['rollback_breakdown']['sync_timeout_count']} 笔",
         stats["rollback_breakdown"]["sync_timeout_usd"], round(stats["rollback_breakdown"]["sync_timeout_usd"] * FX_USD_CNY, 2)),
        ("回滚细分", "└ 仓端冲突回滚(缺货拒单2+终态冲突1)", f"{stats['rollback_breakdown']['wms_conflict_count']} 笔",
         stats["rollback_breakdown"]["wms_conflict_usd"], round(stats["rollback_breakdown"]["wms_conflict_usd"] * FX_USD_CNY, 2)),
        ("响应队列(ST-05)", "优先级分布（P0/P1/P2/P3）",
         f"P0={stats['priority_counts']['P0']} / P1={stats['priority_counts']['P1']} / P2={stats['priority_counts']['P2']} / P3={stats['priority_counts']['P3']}", "-", "-"),
    ]
    for kr in kpi_rows:
        ws1.append(list(kr))

    ws1.append([])
    ws1.append(["渠道维度汇总", "总笔数", "已放行 / 拦截", "更新成功(一致率)", "回滚笔数 / 回滚金额(USD)"])
    xc.style_header(ws1, ws1.max_row, 5)
    for ch, d in stats["by_channel"].items():
        ws1.append([ch, d["total"], f"{d['passed']} / {d['blocked']}", f"{d['success']}（{d['sync_consistency_pct']:.1f}%）", f"{d['rollback']} 笔 / ${d['rollback_usd']:.2f}"])

    ws1.append([])
    ws1.append(["海外仓维度汇总", "总笔数", "已放行 / 拦截", "更新成功(一致率)", "回滚笔数 / 回滚金额(USD)"])
    xc.style_header(ws1, ws1.max_row, 5)
    for wh, d in stats["by_warehouse"].items():
        ws1.append([wh, d["total"], f"{d['passed']} / {d['blocked']}", f"{d['success']}（{d['sync_consistency_pct']:.1f}%）", f"{d['rollback']} 笔 / ${d['rollback_usd']:.2f}"])

    xc.wrap_all(ws1, 2)
    xc.autowidth(ws1, [20, 34, 38, 18, 24])

    # Sheet 2: 订单状态更新明细 (46行)
    ws2 = wb.create_sheet("订单状态更新明细")
    headers2 = [
        "更新申请单号", "订单号", "渠道", "海外仓", "SKU编码", "订单金额(USD)", "金额(CNY)",
        "当前OMS状态", "申请目标状态", "ST-01状态机校验", "ST-02凭证审批校验",
        "WMS回写状态", "同步耗时(分)", "OMS-WMS一致判定", "最终处置结论", "执行后OMS状态",
        "是否回滚", "回滚金额(USD)", "优先级", "SLA", "责任岗位"
    ]
    xc.write_title(ws2, "全部46笔北美黑五异常订单状态更新与核验明细", len(headers2))
    ws2.append(headers2)
    xc.style_header(ws2, 2, len(headers2))
    prio_rank = {"P0": 0, "P1": 1, "P2": 2, "P3": 3}
    for r in records:
        ws2.append([
            r["req_id"], r["ord_id"], r["channel"], r["wh"], r["sku_code"], r["amt_usd"], r["amt_cny"],
            r["cur_state"], r["tgt_state"], r["st01_res"], r["st02_res"],
            r["wms_state"], r["latency"], r["sync_verdict"], r["final_verdict"], r["final_oms_state"],
            "是" if r["rollback_flag"] else "否", r["rollback_usd"], r["priority"], r["sla"], r["owner"]
        ])
    xc.wrap_all(ws2, 2)
    xc.autowidth(ws2, [15, 13, 14, 13, 13, 13, 12, 14, 14, 16, 20, 15, 11, 16, 17, 14, 9, 13, 8, 10, 22])

    # Sheet 3: 非法跳转与缺凭证拦截清单 (12行)
    ws3 = wb.create_sheet("非法跳转与缺凭证拦截清单")
    headers3 = [
        "优先级", "更新申请单号", "订单号", "渠道", "订单金额(USD)", "当前->目标状态",
        "拦截类型", "ST-01/ST-02校验详情", "凭证状态/审批状态", "执行后OMS状态", "SLA", "整改要求"
    ]
    xc.write_title(ws3, f"前置校验拦截订单清单（共{stats['precheck_blocked_count']}笔，均未触发WMS回写）", len(headers3))
    ws3.append(headers3)
    xc.style_header(ws3, 2, len(headers3))
    blocked_sorted = sorted([r for r in records if not r["precheck_pass"]], key=lambda x: (prio_rank[x["priority"]], -x["amt_usd"], x["req_time"]))
    for r in blocked_sorted:
        if r["final_verdict"] == "拦截-终态逆转":
            remedy = "严禁逆转终态；CANCELLED需引导重新下单，SHIPPED须走售后拦截/退货流程"
        elif r["final_verdict"] == "拦截-非法跨态":
            remedy = "退回原申请，按状态机先合法流转至READY_TO_SHIP后再由仓端触发出库"
        elif r["ev_status"] == "完整":
            remedy = "订单金额>=200USD，须补齐对应主管审批状态为「已审批」后重新提交"
        else:
            remedy = "补齐完整且类型匹配的处置凭证后重新提交前置校验"
        ws3.append([
            r["priority"], r["req_id"], r["ord_id"], r["channel"], r["amt_usd"], f"{r['cur_state']} -> {r['tgt_state']}",
            r["final_verdict"], f"ST-01:{r['st01_res']} | ST-02:{r['st02_res']}", f"{r['ev_type']}({r['ev_status']}) / {r['app_status']}",
            r["final_oms_state"], r["sla"], remedy
        ])
    xc.wrap_all(ws3, 2)
    xc.autowidth(ws3, [8, 15, 13, 14, 13, 26, 17, 32, 24, 15, 9, 40])

    # Sheet 4: OMS_WMS回写核验与回滚台账 (34行)
    ws4 = wb.create_sheet("OMS_WMS回写核验与回滚台账")
    headers4 = [
        "优先级", "回写批次号", "订单号", "渠道", "海外仓", "订单金额(USD)", "目标状态",
        "WMS回写状态", "映射OMS状态", "耗时(分)", "错误码", "重试", "一致判定",
        "执行后OMS状态", "回滚金额(USD)", "回滚金额(CNY)", "SLA", "责任岗位"
    ]
    xc.write_title(ws4, f"已放行订单OMS-WMS回写核验与回滚台账（共{stats['precheck_passed_count']}笔，一致率{stats['oms_wms_consistency_pct']:.1f}%）", len(headers4))
    ws4.append(headers4)
    xc.style_header(ws4, 2, len(headers4))
    passed_sorted = sorted([r for r in records if r["precheck_pass"]], key=lambda x: (prio_rank[x["priority"]], -x["amt_usd"], x["req_time"]))
    for r in passed_sorted:
        ws4.append([
            r["priority"], r["batch_id"], r["ord_id"], r["channel"], r["wh"], r["amt_usd"], r["tgt_state"],
            r["wms_state"], r["mapped_oms"], r["latency"], r["err_code"], r["retries"], r["sync_verdict"],
            r["final_oms_state"], r["rollback_usd"], r["rollback_cny"], r["sla"], r["owner"]
        ])
    xc.wrap_all(ws4, 2)
    xc.autowidth(ws4, [8, 15, 13, 14, 13, 13, 14, 14, 14, 9, 18, 6, 16, 14, 13, 13, 10, 22])

    # Sheet 5: 典型判例与边界说明
    ws5 = wb.create_sheet("典型判例与边界说明")
    headers5 = ["判例编号", "判例类型", "代表订单号", "业务事实与规则依据", "正确处置与防错要点"]
    xc.write_title(ws5, "关键边界判例与防错审计说明（6类核心判例）", len(headers5))
    ws5.append(headers5)
    xc.style_header(ws5, 2, len(headers5))
    cases = [
        ("CASE-01", "WMS PICKING 映射等价", ", ".join(stats["picking_mapped_ids"]),
         "4笔订单目标状态为READY_TO_SHIP，海外仓WMS已快速进入波次拣货并回写PICKING，错误码OK且耗时9~14分钟<=30m。依据附件03映射表与ST-03，PICKING映射等价于READY_TO_SHIP。",
         "判定为「一致(含映射) / 更新成功」，严禁因字面字符串不等而误判为状态冲突或触发回滚。"),
        ("CASE-02", "高额订单缺主管审批拦截", ", ".join(stats["blocked_breakdown"]["high_amt_unapproved_ids"]),
         "BF25-US-045($289.00, RISK_HOLD->READY_TO_SHIP)与BF25-US-046($245.00, PENDING_HOLD->CANCELLED)凭证完整且类型匹配，但审批状态分别为待审批/未提交，触碰ST-02 >=200USD高额审批红线。",
         "前置拦截「拦截-缺凭证或未审批」(P2/4h)，不触发WMS回写；防止只审凭证完整度而漏审高额审批。"),
        ("CASE-03", "终态逆转P0高危拦截", ", ".join(stats["blocked_breakdown"]["terminal_reversal_ids"]),
         "BF25-US-039试图将CANCELLED复活为READY_TO_SHIP，BF25-US-040试图将SHIPPED改为CANCELLED，均触碰ST-01终态锁定规则。",
         "拦截「拦截-终态逆转」并按ST-05定级P0(1h响应)，防止已退款/已出库订单资损或客诉升级。"),
        ("CASE-04", "30分钟同步滞后边界", ", ".join(stats["pending_retry_ids"]),
         "BF25-US-025(18m/1次)、BF25-US-026(24m/2次)、BF25-US-027(刚好30m/2次)错误码均为ERR_PENDING_LAG，耗时<=30m且重试<3次。",
         "按ST-03进入「待重试同步」(P2/4h，15m轮询队列)，暂不回滚；BF25-US-027刚好卡在30m闭区间边界，不得误判超时。"),
        ("CASE-05", "缺货拒单特殊回滚至STOCK_HOLD", ", ".join(stats["rollback_breakdown"]["oos_lock_ids"]),
         "BF25-US-032($289.00, 原态PENDING_HOLD)与BF25-US-033($176.00, 原态ADDRESS_HOLD)经前置放行后被海外仓以ERR_OOS_LOCK拒单。",
         "按ST-04特殊条款回滚至STOCK_HOLD（而非原态），以便供应链直接介入补货或转仓；BF25-US-032>=200USD定级P0(1h)。"),
        ("CASE-06", "一致率分母口径辨析(34 vs 46)", "全部34笔已放行订单",
         "46笔总申请中12笔被ST-01/ST-02前置拦截未向WMS发仓，仅34笔实际触发OMS-WMS回写，其中24笔更新成功。",
         f"按ST-07，OMS-WMS回写一致率=24/34={stats['oms_wms_consistency_pct']:.1f}%，最终状态更新成功率=24/46={stats['final_update_success_pct']:.1f}%，严禁混淆两个分母。"),
    ]
    for cs in cases:
        ws5.append(list(cs))
    xc.wrap_all(ws5, 2)
    xc.autowidth(ws5, [11, 24, 24, 46, 44])

    # Sheet 6: 口径与规则索引
    ws6 = wb.create_sheet("口径与规则索引")
    headers6 = ["索引项", "权威定义", "数据血缘"]
    xc.write_title(ws6, "审计口径与规则索引（ST-01~ST-08）", len(headers6))
    ws6.append(headers6)
    xc.style_header(ws6, 2, len(headers6))
    idx_rows = [
        ("ST-01 状态机前置校验", "仅允许《附件04》合法转移矩阵内流转；终态(CANCELLED/REFUNDED/SHIPPED)严禁逆转", "附件01 + 附件04"),
        ("ST-02 凭证与高额审批", "凭证须完整且类型匹配；RISK_HOLD->READY_TO_SHIP及任意->CANCELLED且>=200.00USD须主管已审批", "附件01 + 附件02 + 附件04"),
        ("ST-03 回写一致性判定", "一致(OK且耗时<=30m，含PICKING->READY_TO_SHIP)；滞后(ERR_PENDING_LAG且<=30m且重试<3)；超时(>30m/ERR_TIMEOUT_30M)与冲突(ERR_OOS_LOCK/ERR_STATE_CONFLICT)回滚", "附件03 + 附件05"),
        ("ST-04 回滚目标态", "超时与终态冲突回滚至变更前原态；ERR_OOS_LOCK回滚至STOCK_HOLD", "附件03 + 附件05"),
        ("ST-05 优先级与SLA", "P0(1h):>=200USD回滚或终态逆转；P1(2h):<200USD回滚或非法跨态；P2(4h):缺凭证/未审批或待重试；P3:更新成功归档", "附件01 + 附件05"),
        ("ST-06 币种与汇率", f"USD主口径，CNY对照按USD/CNY={FX_USD_CNY:.2f}折算（保留2位小数）", "附件01 + 附件05"),
        ("ST-07 核心比率分母", "前置通过率/拦截率/总成功率分母=46；OMS-WMS回写一致率与回滚率分母=34(已放行)", "deliverable总览与回写台账"),
        ("ST-08 场景边界", "2025黑五网一北美全渠道单笔异常状态更新与海外仓回写核验，不含国内渠道与拆单/合单", "附件01 + 附件05"),
    ]
    for ir in idx_rows:
        ws6.append(list(ir))
    xc.wrap_all(ws6, 2)
    xc.autowidth(ws6, [24, 62, 24])

    path = os.path.join(DLV_DIR, "北美黑五订单处理状态更新与回写核验台账.xlsx")
    wb.save(path)
    return path


def main():
    records = [evaluate_order(r) for r in RAW_ORDERS]
    stats = compute_stats(records)

    files = [
        write_att01(records),
        write_att02(records),
        write_att03(records),
        write_att04(),
        write_att05(),
        write_deliverable(records, stats),
    ]

    stats_path = os.path.join(HERE, "stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)

    print("=== Generated files & sizes ===")
    for p in files:
        sz = os.path.getsize(p)
        print(f"  {os.path.relpath(p, PKG)}: {sz} bytes")
        assert sz >= 3000, f"File too small (<3000B): {p} ({sz}B)"
    print(f"=== Stats written to {os.path.relpath(stats_path, PKG)} ===")
    print(json.dumps(stats, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
