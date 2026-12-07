#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Wave 41 T2 (tid=7709037479513394986) 数据生成与规则匹配重算引擎
场景：2025年双12开售首日（2025-12-12 20:00 CST 快照）棉朵BloomBaby 国内 52 笔待分流订单规则匹配
纯 CNY 口径，严格执行首匹配优先级（First-Match Priority），所有指标由脚本实时计算写入 tmp/stats.json。
"""
import json
import os
import sys
from datetime import datetime
from collections import Counter, defaultdict

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

PKG = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
ATT_DIR = os.path.join(PKG, "attachments")
DLV_DIR = os.path.join(PKG, "deliverables")
TMP_DIR = os.path.join(PKG, "tmp")

os.makedirs(ATT_DIR, exist_ok=True)
os.makedirs(DLV_DIR, exist_ok=True)

SNAPSHOT_STR = "2025-12-12 20:00"
SNAPSHOT_DT = datetime.strptime(SNAPSHOT_STR, "%Y-%m-%d %H:%M")

# ---------------------------------------------------------------------------
# 1. 基础主数据：SKU、仓网与门店、规则优先级库、分流通道与SLA
# ---------------------------------------------------------------------------
SKUS = [
    # sku, name, category, tag, price_cny, weight_kg, store_ok, note
    ("BB-1000", "棉朵轻便折叠婴儿车", "大件出行", "大件重货", 1299.00, 8.6, "否", "需大件木架加固与预约上门"),
    ("CS-200", "棉朵提篮式安全座椅", "大件出行", "大件重货", 899.00, 6.2, "否", "大件重货，需专车防震配送"),
    ("CM-90", "棉朵护脊婴儿床垫", "大件家居", "大件重货", 689.00, 7.4, "否", "超长超重件，仅走大件专车"),
    ("CL-100", "棉朵益生菌冷藏辅食包", "冷链营养", "冷链温控", 268.00, 1.2, "否", "2-8℃温控，须顺丰冷链+干冰"),
    ("CL-200", "棉朵有机低温鲜炖泥礼组", "冷链营养", "冷链温控", 358.00, 1.8, "否", "2-8℃温控，禁滞留过夜"),
    ("GF-888", "棉朵新生儿臻享大礼盒(12件套)", "礼赠套组", "母婴礼盒", 1680.00, 4.2, "是", "含手写祝福卡与定制防震礼袋"),
    ("GF-666", "棉朵满月挚爱成长礼盒(8件套)", "礼赠套组", "母婴礼盒", 1280.00, 3.1, "是", "单盒<1500元，多件或凑单≥1500走礼盒尊享"),
    ("NB-DB01", "棉朵云柔纸尿裤日用装(NB/S)", "纸尿裤耗材", "普通标品", 149.00, 1.5, "是", "高频刚需，门店与主仓常备"),
    ("NB-NY01", "棉朵安心夜用拉拉裤(L/XL)", "纸尿裤耗材", "普通标品", 169.00, 1.6, "是", "高频刚需，支持同城达极速配"),
    ("FW-80", "棉朵纯水婴儿手口湿巾(80抽×6)", "护理耗材", "普通标品", 79.00, 2.4, "是", "常备标品"),
    ("BF-150", "棉朵防胀气宽口径奶瓶(150ml)", "喂养器具", "普通标品", 129.00, 0.4, "是", "支持门店前置履约"),
    ("FM-02", "棉朵智能蒸汽辅食机", "喂养电器", "普通标品", 459.00, 2.3, "是", "带电标品，主仓/门店均有现货"),
    ("SC-250", "棉朵重力球学饮吸管杯(250ml)", "喂养器具", "普通标品", 89.00, 0.3, "是", "常备标品"),
    ("BS-4", "棉朵A类纯棉床品四件套", "婴童家居", "普通标品", 329.00, 1.9, "是", "常备标品"),
    ("MP-60", "棉朵透气竹纤维隔尿垫(2条装)", "婴童家居", "普通标品", 118.00, 0.7, "是", "常备标品"),
    ("BS-300", "棉朵温和洗发沐浴露(300ml)", "洗护日化", "普通标品", 98.00, 0.5, "是", "常备标品"),
    ("CM-50", "棉朵氧化锌护臀膏(50g)", "洗护日化", "普通标品", 68.00, 0.2, "是", "常备标品"),
    ("TK-100", "棉朵原木早教启蒙积木", "益智玩具", "普通标品", 199.00, 1.4, "是", "常备标品"),
]
SKU_MAP = {s[0]: s for s in SKUS}

NODES = [
    # code, name, city, type, hyper_km, redir_km, cap_shift, booked, warn_pct, support_cold, support_bulky, carrier
    ("HZ-W01", "杭州华东中心仓", "杭州(全国辐射)", "中心仓", "不适用", "不适用", 500, 180, 80, "是(冷链专道30单/h)", "是(大件专车20单/h)", "顺丰标快/中通/顺丰冷链/德邦大件"),
    ("SH-S01", "棉朵上海静安直营体验店", "上海", "直营前置门店", 8.0, 15.0, 12, 4, 80, "否", "否", "同城达骑手/顺丰同城急送"),
    ("CD-S01", "棉朵成都太古里直营体验店", "成都", "直营前置门店", 8.0, 15.0, 10, 3, 80, "否", "否", "同城达骑手/达达快送"),
]

# 规则优先级库（R-01 ~ R-12，严格首匹配优先级）
RULES = [
    {
        "id": "R-01", "prio": 1, "name": "支付未闭环拦截",
        "group": "P0拦截类",
        "cond_text": "支付状态 ∈ {支付挂起, 部分支付, 支付风控冻结}",
        "channel": "CH-PAY-HOLD", "channel_name": "支付异常挂起队列",
        "team": "交易支付运营组", "resp_sla": 30, "done_sla": 120,
        "escalate": "是", "esc_to": "支付风控专员",
        "action": "暂停推单至WMS，触发支付网关对账与人工核验"
    },
    {
        "id": "R-02", "prio": 2, "name": "高危防刷与欺诈拦截",
        "group": "P0拦截类",
        "cond_text": "风控评分 ≥ 80 OR 同设备24h下单数 ≥ 5 OR 收货地址校验 = 黑名单地址",
        "channel": "CH-RISK-BLOCK", "channel_name": "风控反欺诈拦截队列",
        "team": "交易风控组", "resp_sla": 15, "done_sla": 60,
        "escalate": "是", "esc_to": "交易风控主管",
        "action": "冻结履约与大促优惠券核销，复核设备指纹与实名信息"
    },
    {
        "id": "R-03", "prio": 3, "name": "全渠道缺货异常拦截",
        "group": "P0拦截类",
        "cond_text": "库存占用状态 = 全渠道缺货",
        "channel": "CH-OOS-EXCEP", "channel_name": "缺货异常客服队列",
        "team": "供应链调度与客服组", "resp_sla": 30, "done_sla": 240,
        "escalate": "是", "esc_to": "供应链调度主管",
        "action": "锁定异常池，2小时内联系客户协商换品/延迟发货/全额退款"
    },
    {
        "id": "R-04", "prio": 4, "name": "地址异常与偏远禁运复核",
        "group": "P0拦截类",
        "cond_text": "收货地址校验 ∈ {缺门牌号, 敏感偏远禁运}",
        "channel": "CH-ADDR-CHECK", "channel_name": "地址核验外呼队列",
        "team": "客服外呼组", "resp_sla": 60, "done_sla": 360,
        "escalate": "否", "esc_to": "—",
        "action": "外呼或企微确认完整门牌/偏远附加运费或更换可用承运商"
    },
    {
        "id": "R-05", "prio": 5, "name": "冷链温控加急专道",
        "group": "P1特种履约类",
        "cond_text": "商品特性标签 = 冷链温控",
        "channel": "CH-COLD-EXP", "channel_name": "冷链温控直发通道",
        "team": "冷链履约专班", "resp_sla": 30, "done_sla": 120,
        "escalate": "否", "esc_to": "—",
        "action": "强制路由杭州仓顺丰冷链+干冰温控包装，禁止滞留过夜"
    },
    {
        "id": "R-06", "prio": 6, "name": "大件婴儿车/重货专车通道",
        "group": "P1特种履约类",
        "cond_text": "商品特性标签 = 大件重货",
        "channel": "CH-BULKY-TRUCK", "channel_name": "大件专车履约通道",
        "team": "大件物流调度组", "resp_sla": 60, "done_sla": 480,
        "escalate": "否", "esc_to": "—",
        "action": "分配大件木架加固与预约送货上门，核验电梯与楼层配送要求"
    },
    {
        "id": "R-07", "prio": 7, "name": "大额母婴礼盒尊享审核通道",
        "group": "P1特种履约类",
        "cond_text": "商品特性标签 = 母婴礼盒 AND 实付金额CNY ≥ 1500",
        "channel": "CH-GIFT-VIP", "channel_name": "大额礼盒专属审单通道",
        "team": "礼赠专席履约组", "resp_sla": 30, "done_sla": 240,
        "escalate": "是", "esc_to": "大客礼赠专员",
        "action": "人工复核手写祝福卡/防震礼袋/电子发票后走顺丰标快专发"
    },
    {
        "id": "R-08", "prio": 8, "name": "主仓缺货转门店前置履约",
        "group": "P1特种履约类",
        "cond_text": "库存占用状态 = 主仓缺货-门店有货 AND 绑定前置门店 ∈ {SH-S01, CD-S01} AND 距最近直营店km ≤ 15",
        "channel": "CH-STORE-REDIR", "channel_name": "直营门店调拨履约通道",
        "team": "门店履约调度组", "resp_sla": 30, "done_sla": 180,
        "escalate": "否", "esc_to": "—",
        "action": "由杭州华东仓改派至对应直营门店(SH-S01/CD-S01)拣货，同城骑手揽收"
    },
    {
        "id": "R-09", "prio": 9, "name": "同城达小时购门店直发通道",
        "group": "P1特种履约类",
        "cond_text": "履约模式 = 门店同城达 AND 绑定前置门店 ∈ {SH-S01, CD-S01} AND 距最近直营店km ≤ 8",
        "channel": "CH-HYPERLOCAL", "channel_name": "同城达门店极速通道",
        "team": "门店履约调度组", "resp_sla": 15, "done_sla": 120,
        "escalate": "否", "esc_to": "—",
        "action": "直推SH-S01/CD-S01门店POS打单拣货，呼叫同城达120分钟极速送达"
    },
    {
        "id": "R-10", "prio": 10, "name": "黑金VIP大额优先履约通道",
        "group": "P2优先与抽检类",
        "cond_text": "会员等级 = 黑金VIP AND 实付金额CNY ≥ 800",
        "channel": "CH-VIP-FAST", "channel_name": "黑金VIP优先履约通道",
        "team": "VIP履约专班", "resp_sla": 30, "done_sla": 240,
        "escalate": "否", "esc_to": "—",
        "action": "插队进入杭州华东仓VIP波次，优先顺丰标快发出并短信同步单号"
    },
    {
        "id": "R-11", "prio": 11, "name": "中危风控人工抽检通道",
        "group": "P2优先与抽检类",
        "cond_text": "风控评分 ∈ [60, 79] OR 同设备24h下单数 ∈ [3, 4]",
        "channel": "CH-RISK-AUDIT", "channel_name": "中危风控人工复核通道",
        "team": "交易风控组", "resp_sla": 60, "done_sla": 240,
        "escalate": "否", "esc_to": "—",
        "action": "风控专员抽检历史退货率与促销券叠加合规性，通过后自动放行"
    },
    {
        "id": "R-12", "prio": 12, "name": "常规标品自动直发通道(兜底)",
        "group": "P3常规放行类",
        "cond_text": "以上规则均未命中（默认兜底规则）",
        "channel": "CH-STD-AUTO", "channel_name": "华东仓常规自动直发通道",
        "team": "OMS自动审单中心", "resp_sla": 120, "done_sla": 720,
        "escalate": "否", "esc_to": "—",
        "action": "OMS自动审单放行至杭州华东仓常规波次，按渠道约定承运商发出"
    },
]
RULE_MAP = {r["id"]: r for r in RULES}

CHANNEL_COMMIT = [
    ("微信小程序商城", "48小时内发货（礼盒/VIP 24小时内）", "超时赔付订单金额5%（最低¥5，最高¥50）", "支持直连企微客服外呼与黑金VIP优先波次"),
    ("天猫官方旗舰店", "48小时内揽收（双12大促延长至72小时，冷链/大件除外）", "延迟发货赔付5%（最低¥5，最高¥50）", "须严防刷单套券与缺货违约扣分"),
    ("京东自营POP", "24小时内出库（大件预约配送除外）", "超时赔付订单金额5%或京豆补偿", "对大件重货预约时效与地址完整性考核严格"),
    ("同城达小时购", "门店接单后120分钟内送达（覆盖半径≤8km）", "超时30分钟赔付¥10无门槛券", "仅限SH-S01/CD-S01 8km内订单，超距自动降级至中心仓快递"),
]

# ---------------------------------------------------------------------------
# 2. 52 笔双12国内待分流订单原始明细（纯 CNY，含多规则冲突与边界测试案例）
# ---------------------------------------------------------------------------
# 字段顺序:
# (order_id, order_time, channel, fulfill_mode, province, city, dist_km, store_id,
#  sku, qty, amount_cny, pay_status, risk_score, dev_24h, addr_status, vip_level, stock_status, customer_note)
RAW_ORDERS = [
    # --- R-01 支付未闭环拦截 (5笔, 含与冷链/防刷/礼盒/VIP多规则冲突) ---
    ("D12-25001", "2025-12-12 17:40", "微信小程序商城", "仓发快递", "浙江省", "杭州", None, "无",
     "CL-100", 2, 536.00, "支付挂起", 25, 1, "正常", "金卡会员", "已锁库-杭州华东仓", "冷链急发"),
    ("D12-25002", "2025-12-12 18:10", "天猫官方旗舰店", "仓发快递", "广东省", "深圳", None, "无",
     "BB-1000", 1, 1299.00, "支付风控冻结", 84, 2, "正常", "新客", "已锁库-杭州华东仓", "无"),
    ("D12-25003", "2025-12-12 19:20", "京东自营POP", "仓发快递", "北京市", "北京", None, "无",
     "GF-888", 1, 1680.00, "部分支付", 18, 1, "正常", "黑金VIP", "已锁库-杭州华东仓", "需手写祝福卡"),
    ("D12-25004", "2025-12-12 19:35", "微信小程序商城", "门店同城达", "上海市", "上海", 3.2, "SH-S01",
     "NB-DB01", 3, 447.00, "支付挂起", 30, 1, "正常", "普通会员", "已锁库-SH-S01", "今晚急用"),
    ("D12-25005", "2025-12-12 19:45", "天猫官方旗舰店", "仓发快递", "江苏省", "南京", None, "无",
     "FM-02", 2, 918.00, "支付风控冻结", 66, 3, "缺门牌号", "普通会员", "已锁库-杭州华东仓", "无"),

    # --- R-02 高危防刷与欺诈拦截 (5笔, 含风控=80边界、设备=5边界、黑名单地址，且与大件/冷链/缺货冲突) ---
    ("D12-25006", "2025-12-12 18:50", "天猫官方旗舰店", "仓发快递", "广东省", "广州", None, "无",
     "NB-DB01", 6, 894.00, "已支付", 80, 2, "正常", "新客", "已锁库-杭州华东仓", "大促凑单"),
    ("D12-25007", "2025-12-12 19:10", "微信小程序商城", "仓发快递", "湖北省", "武汉", None, "无",
     "NB-NY01", 4, 676.00, "已支付", 52, 5, "正常", "普通会员", "已锁库-杭州华东仓", "无"),
    ("D12-25008", "2025-12-12 19:25", "京东自营POP", "大件专车", "北京市", "北京", None, "无",
     "BB-1000", 1, 1299.00, "已支付", 88, 6, "正常", "新客", "已锁库-杭州华东仓", "请尽快发出"),
    ("D12-25009", "2025-12-12 19:50", "天猫官方旗舰店", "仓发快递", "浙江省", "杭州", None, "无",
     "GF-888", 1, 1680.00, "已支付", 45, 1, "黑名单地址", "普通会员", "全渠道缺货", "送人礼盒"),
    ("D12-25010", "2025-12-12 19:52", "微信小程序商城", "仓发快递", "四川省", "成都", 4.5, "CD-S01",
     "CL-200", 2, 716.00, "已支付", 91, 4, "正常", "新客", "已锁库-杭州华东仓", "无"),

    # --- R-03 全渠道缺货异常拦截 (3笔, 含与地址异常/礼盒/VIP冲突) ---
    ("D12-25011", "2025-12-12 15:30", "天猫官方旗舰店", "仓发快递", "广东省", "深圳", None, "无",
     "CS-200", 1, 899.00, "已支付", 22, 1, "正常", "黑金VIP", "全渠道缺货", "急用安全座椅"),
    ("D12-25012", "2025-12-12 19:15", "微信小程序商城", "仓发快递", "上海市", "上海", 6.1, "SH-S01",
     "GF-888", 1, 1680.00, "已支付", 15, 1, "缺门牌号", "黑金VIP", "全渠道缺货", "请电话确认地址"),
    ("D12-25013", "2025-12-12 19:40", "京东自营POP", "仓发快递", "重庆市", "重庆", None, "无",
     "FM-02", 1, 459.00, "已支付", 19, 1, "正常", "金卡会员", "全渠道缺货", "无"),

    # --- R-04 地址异常与偏远禁运复核 (4笔, 含缺门牌号/敏感偏远禁运，且与冷链/大件/礼盒冲突) ---
    ("D12-25014", "2025-12-12 13:20", "天猫官方旗舰店", "仓发快递", "新疆维吾尔自治区", "乌鲁木齐", None, "无",
     "CL-100", 2, 536.00, "已支付", 16, 1, "敏感偏远禁运", "普通会员", "已锁库-杭州华东仓", "冷链能到吗"),
    ("D12-25015", "2025-12-12 18:30", "京东自营POP", "大件专车", "西藏自治区", "拉萨", None, "无",
     "CM-90", 1, 689.00, "已支付", 20, 1, "敏感偏远禁运", "金卡会员", "已锁库-杭州华东仓", "无"),
    ("D12-25016", "2025-12-12 19:10", "微信小程序商城", "仓发快递", "上海市", "上海", 5.0, "SH-S01",
     "GF-888", 1, 1680.00, "已支付", 12, 1, "缺门牌号", "黑金VIP", "已锁库-杭州华东仓", "需礼品卡"),
    ("D12-25017", "2025-12-12 19:35", "天猫官方旗舰店", "仓发快递", "陕西省", "西安", None, "无",
     "BS-4", 2, 658.00, "已支付", 28, 1, "缺门牌号", "普通会员", "已锁库-杭州华东仓", "无"),

    # --- R-05 冷链温控加急专道 (4笔, 含与VIP/中危风控冲突) ---
    ("D12-25018", "2025-12-12 17:45", "微信小程序商城", "仓发快递", "上海市", "上海", 4.0, "SH-S01",
     "CL-200", 3, 1074.00, "已支付", 14, 1, "正常", "黑金VIP", "已锁库-杭州华东仓", "请多加冰袋"),
    ("D12-25019", "2025-12-12 19:15", "天猫官方旗舰店", "仓发快递", "浙江省", "杭州", None, "无",
     "CL-100", 2, 536.00, "已支付", 64, 1, "正常", "普通会员", "已锁库-杭州华东仓", "无"),
    ("D12-25020", "2025-12-12 19:40", "京东自营POP", "仓发快递", "北京市", "北京", None, "无",
     "CL-100", 1, 268.00, "已支付", 18, 1, "正常", "金卡会员", "已锁库-杭州华东仓", "不要放驿站"),
    ("D12-25021", "2025-12-12 19:50", "微信小程序商城", "仓发快递", "广东省", "深圳", None, "无",
     "CL-200", 1, 358.00, "已支付", 21, 1, "正常", "普通会员", "已锁库-杭州华东仓", "无"),

    # --- R-06 大件婴儿车/重货专车通道 (5笔, 含与VIP/中危风控冲突) ---
    ("D12-25022", "2025-12-12 11:30", "京东自营POP", "大件专车", "北京市", "北京", None, "无",
     "BB-1000", 1, 1299.00, "已支付", 11, 1, "正常", "黑金VIP", "已锁库-杭州华东仓", "送货前电联"),
    ("D12-25023", "2025-12-12 18:45", "天猫官方旗舰店", "大件专车", "广东省", "广州", None, "无",
     "CS-200", 1, 899.00, "已支付", 68, 2, "正常", "普通会员", "已锁库-杭州华东仓", "无"),
    ("D12-25024", "2025-12-12 19:15", "微信小程序商城", "大件专车", "上海市", "上海", 7.2, "SH-S01",
     "BB-1000", 1, 1299.00, "已支付", 15, 1, "正常", "金卡会员", "已锁库-杭州华东仓", "有电梯"),
    ("D12-25025", "2025-12-12 19:30", "京东自营POP", "大件专车", "江苏省", "南京", None, "无",
     "CM-90", 1, 689.00, "已支付", 23, 1, "正常", "普通会员", "已锁库-杭州华东仓", "无"),
    ("D12-25026", "2025-12-12 19:45", "天猫官方旗舰店", "大件专车", "湖北省", "武汉", None, "无",
     "CS-200", 2, 1798.00, "已支付", 19, 1, "正常", "黑金VIP", "已锁库-杭州华东仓", "双胞胎急用"),

    # --- R-07 大额母婴礼盒尊享审核通道 (4笔, 含≥1500边界、与VIP/中危风控/同城达冲突) ---
    ("D12-25027", "2025-12-12 15:40", "微信小程序商城", "仓发快递", "浙江省", "杭州", None, "无",
     "GF-888", 1, 1680.00, "已支付", 10, 1, "正常", "黑金VIP", "已锁库-杭州华东仓", "手写祝福卡：祝宝宝健康"),
    ("D12-25028", "2025-12-12 19:10", "天猫官方旗舰店", "仓发快递", "北京市", "北京", None, "无",
     "GF-666", 2, 2560.00, "已支付", 65, 3, "正常", "金卡会员", "已锁库-杭州华东仓", "需开发票"),
    ("D12-25029", "2025-12-12 19:35", "微信小程序商城", "门店同城达", "上海市", "上海", 4.8, "SH-S01",
     "GF-888", 1, 1500.00, "已支付", 12, 1, "正常", "金卡会员", "已锁库-SH-S01", "满减后实付正好1500"),
    ("D12-25030", "2025-12-12 19:50", "京东自营POP", "仓发快递", "广东省", "深圳", None, "无",
     "GF-888", 1, 1680.00, "已支付", 17, 1, "正常", "普通会员", "已锁库-杭州华东仓", "请加防震气泡"),

    # --- R-08 主仓缺货转门店前置履约 (5笔: SH-S01×2, CD-S01×3; 含15.0km边界) ---
    ("D12-25031", "2025-12-12 16:40", "微信小程序商城", "仓发快递", "上海市", "上海", 9.5, "SH-S01",
     "NB-DB01", 4, 596.00, "已支付", 15, 1, "正常", "金卡会员", "主仓缺货-门店有货", "无"),
    ("D12-25032", "2025-12-12 19:15", "天猫官方旗舰店", "仓发快递", "上海市", "上海", 15.0, "SH-S01",
     "BF-150", 2, 258.00, "已支付", 20, 1, "正常", "普通会员", "主仓缺货-门店有货", "正好15km边界"),
    ("D12-25033", "2025-12-12 19:20", "微信小程序商城", "仓发快递", "四川省", "成都", 6.8, "CD-S01",
     "NB-NY01", 3, 507.00, "已支付", 18, 1, "正常", "金卡会员", "主仓缺货-门店有货", "无"),
    ("D12-25034", "2025-12-12 19:35", "京东自营POP", "仓发快递", "四川省", "成都", 12.4, "CD-S01",
     "FM-02", 2, 918.00, "已支付", 14, 1, "正常", "黑金VIP", "主仓缺货-门店有货", "急用辅食机"),
    ("D12-25035", "2025-12-12 19:45", "天猫官方旗舰店", "仓发快递", "四川省", "成都", 10.2, "CD-S01",
     "BS-4", 1, 329.00, "已支付", 22, 1, "正常", "普通会员", "主仓缺货-门店有货", "无"),

    # --- R-09 同城达小时购门店直发通道 (7笔: SH-S01×4, CD-S01×3; 含8.0km边界 -> SH-S01共6/8=75.0%, CD-S01共6/7=85.7%预警!) ---
    ("D12-25036", "2025-12-12 17:50", "同城达小时购", "门店同城达", "上海市", "上海", 2.4, "SH-S01",
     "NB-DB01", 2, 298.00, "已支付", 10, 1, "正常", "金卡会员", "已锁库-SH-S01", "宝宝断粮急用"),
    ("D12-25037", "2025-12-12 19:30", "同城达小时购", "门店同城达", "上海市", "上海", 5.6, "SH-S01",
     "FW-80", 3, 237.00, "已支付", 16, 1, "正常", "普通会员", "已锁库-SH-S01", "放前台"),
    ("D12-25038", "2025-12-12 19:48", "同城达小时购", "门店同城达", "上海市", "上海", 8.0, "SH-S01",
     "FM-02", 2, 918.00, "已支付", 13, 1, "正常", "黑金VIP", "已锁库-SH-S01", "正好8km边界"),
    ("D12-25039", "2025-12-12 19:52", "同城达小时购", "门店同城达", "上海市", "上海", 3.9, "SH-S01",
     "BS-300", 2, 196.00, "已支付", 19, 1, "正常", "普通会员", "已锁库-SH-S01", "无"),
    ("D12-25040", "2025-12-12 19:35", "同城达小时购", "门店同城达", "四川省", "成都", 3.1, "CD-S01",
     "NB-NY01", 2, 338.00, "已支付", 12, 1, "正常", "金卡会员", "已锁库-CD-S01", "无"),
    ("D12-25041", "2025-12-12 19:49", "同城达小时购", "门店同城达", "四川省", "成都", 6.5, "CD-S01",
     "BF-150", 3, 387.00, "已支付", 24, 1, "正常", "普通会员", "已锁库-CD-S01", "无"),
    ("D12-25042", "2025-12-12 19:54", "同城达小时购", "门店同城达", "四川省", "成都", 7.8, "CD-S01",
     "TK-100", 2, 398.00, "已支付", 17, 1, "正常", "金卡会员", "已锁库-CD-S01", "无"),

    # --- R-10 黑金VIP大额优先履约通道 (3笔, 含礼盒<1500未中R-07降级至R-10、同城达超距9.2km未中R-09降级至R-10、与R-11冲突) ---
    ("D12-25043", "2025-12-12 18:20", "微信小程序商城", "仓发快递", "浙江省", "杭州", None, "无",
     "GF-666", 1, 1280.00, "已支付", 15, 1, "正常", "黑金VIP", "已锁库-杭州华东仓", "单件礼盒<1500元"),
    ("D12-25044", "2025-12-12 19:20", "同城达小时购", "门店同城达", "上海市", "上海", 9.2, "SH-S01",
     "FM-02", 2, 918.00, "已支付", 21, 1, "正常", "黑金VIP", "已锁库-杭州华东仓", "超同城达8km半径降级仓发"),
    ("D12-25045", "2025-12-12 19:40", "天猫官方旗舰店", "仓发快递", "北京市", "北京", None, "无",
     "BS-4", 3, 987.00, "已支付", 62, 1, "正常", "黑金VIP", "已锁库-杭州华东仓", "无"),

    # --- R-11 中危风控人工抽检通道 (3笔, 含风控=79边界、设备=4边界、风控=60边界) ---
    ("D12-25046", "2025-12-12 15:10", "天猫官方旗舰店", "仓发快递", "广东省", "广州", None, "无",
     "NB-DB01", 3, 447.00, "已支付", 79, 2, "正常", "普通会员", "已锁库-杭州华东仓", "风控79分边界"),
    ("D12-25047", "2025-12-12 18:50", "微信小程序商城", "仓发快递", "江苏省", "南京", None, "无",
     "SC-250", 4, 356.00, "已支付", 48, 4, "正常", "普通会员", "已锁库-杭州华东仓", "同设备4单边界"),
    ("D12-25048", "2025-12-12 19:25", "京东自营POP", "仓发快递", "重庆市", "重庆", None, "无",
     "MP-60", 3, 354.00, "已支付", 60, 1, "正常", "新客", "已锁库-杭州华东仓", "风控60分边界"),

    # --- R-12 常规标品自动直发通道(兜底) (4笔, 含门店调拨超15km边界18.2km未中R-08、同城达超8km边界11.5km未中R-09、VIP金额799<800未中R-10) ---
    ("D12-25049", "2025-12-12 17:20", "微信小程序商城", "仓发快递", "上海市", "上海", 18.2, "SH-S01",
     "NB-NY01", 2, 338.00, "已支付", 14, 1, "正常", "金卡会员", "主仓缺货-门店有货", "超15km门店调拨半径，回落华东仓兜底补调"),
    ("D12-25050", "2025-12-12 18:40", "同城达小时购", "门店同城达", "四川省", "成都", 11.5, "CD-S01",
     "CM-50", 3, 204.00, "已支付", 18, 1, "正常", "普通会员", "已锁库-杭州华东仓", "超8km同城半径，自动回落华东仓直发"),
    ("D12-25051", "2025-12-12 19:10", "天猫官方旗舰店", "仓发快递", "浙江省", "杭州", None, "无",
     "BS-4", 2, 799.00, "已支付", 20, 1, "正常", "黑金VIP", "已锁库-杭州华东仓", "黑金VIP实付799<800未中R-10"),
    ("D12-25052", "2025-12-12 19:50", "京东自营POP", "仓发快递", "陕西省", "西安", None, "无",
     "TK-100", 2, 398.00, "已支付", 12, 1, "正常", "普通会员", "已锁库-杭州华东仓", "无"),
]

assert len(RAW_ORDERS) == 52, f"Expected 52 orders, got {len(RAW_ORDERS)}"


# ---------------------------------------------------------------------------
# 3. 规则求值引擎（严格按附件02规则条件逐条独立评估，再取首匹配最高优先级）
# ---------------------------------------------------------------------------
def eval_all_rules(order):
    """返回该订单满足的全部规则ID列表（按优先级升序）；若R-01~R-11均未满足则返回['R-12']。"""
    matched = []
    sku_tag = SKU_MAP[order["sku"]][3]
    dist = order["dist_km"]  # float or None

    # R-01: 支付状态 ∈ {支付挂起, 部分支付, 支付风控冻结}
    if order["pay_status"] in {"支付挂起", "部分支付", "支付风控冻结"}:
        matched.append("R-01")
    # R-02: 风控评分 ≥ 80 OR 同设备24h下单数 ≥ 5 OR 收货地址校验 = 黑名单地址
    if order["risk_score"] >= 80 or order["dev_24h"] >= 5 or order["addr_status"] == "黑名单地址":
        matched.append("R-02")
    # R-03: 库存占用状态 = 全渠道缺货
    if order["stock_status"] == "全渠道缺货":
        matched.append("R-03")
    # R-04: 收货地址校验 ∈ {缺门牌号, 敏感偏远禁运}
    if order["addr_status"] in {"缺门牌号", "敏感偏远禁运"}:
        matched.append("R-04")
    # R-05: 商品特性标签 = 冷链温控
    if sku_tag == "冷链温控":
        matched.append("R-05")
    # R-06: 商品特性标签 = 大件重货
    if sku_tag == "大件重货":
        matched.append("R-06")
    # R-07: 商品特性标签 = 母婴礼盒 AND 实付金额CNY ≥ 1500
    if sku_tag == "母婴礼盒" and order["amount_cny"] >= 1500.0:
        matched.append("R-07")
    # R-08: 库存占用状态 = 主仓缺货-门店有货 AND 绑定前置门店 ∈ {SH-S01, CD-S01} AND 距最近直营店km ≤ 15
    if (
        order["stock_status"] == "主仓缺货-门店有货"
        and order["store_id"] in {"SH-S01", "CD-S01"}
        and dist is not None
        and dist <= 15.0
    ):
        matched.append("R-08")
    # R-09: 履约模式 = 门店同城达 AND 绑定前置门店 ∈ {SH-S01, CD-S01} AND 距最近直营店km ≤ 8
    if (
        order["fulfill_mode"] == "门店同城达"
        and order["store_id"] in {"SH-S01", "CD-S01"}
        and dist is not None
        and dist <= 8.0
    ):
        matched.append("R-09")
    # R-10: 会员等级 = 黑金VIP AND 实付金额CNY ≥ 800
    if order["vip_level"] == "黑金VIP" and order["amount_cny"] >= 800.0:
        matched.append("R-10")
    # R-11: 风控评分 ∈ [60, 79] OR 同设备24h下单数 ∈ [3, 4]
    if (60 <= order["risk_score"] <= 79) or (3 <= order["dev_24h"] <= 4):
        matched.append("R-11")

    if not matched:
        matched.append("R-12")
    return matched


def process_orders():
    results = []
    for raw in RAW_ORDERS:
        (
            oid, otime, channel, fmode, prov, city, dist_km, store_id,
            sku, qty, amt, pay_st, risk_sc, dev24, addr_st, vip, stock_st, note
        ) = raw
        sku_info = SKU_MAP[sku]
        order = {
            "order_id": oid,
            "order_time": otime,
            "channel": channel,
            "fulfill_mode": fmode,
            "province": prov,
            "city": city,
            "dist_km": dist_km,
            "store_id": store_id,
            "sku": sku,
            "sku_name": sku_info[1],
            "sku_tag": sku_info[3],
            "qty": qty,
            "amount_cny": round(float(amt), 2),
            "pay_status": pay_st,
            "risk_score": risk_sc,
            "dev_24h": dev24,
            "addr_status": addr_st,
            "vip_level": vip,
            "stock_status": stock_st,
            "customer_note": note,
        }
        matched = eval_all_rules(order)
        win_id = matched[0]
        suppressed = matched[1:]
        rule = RULE_MAP[win_id]

        odt = datetime.strptime(otime, "%Y-%m-%d %H:%M")
        wait_min = int((SNAPSHOT_DT - odt).total_seconds() // 60)
        resp_overdue = wait_min > rule["resp_sla"]
        done_overdue = wait_min > rule["done_sla"]
        done_buf = rule["done_sla"] - wait_min

        order.update({
            "all_matched": matched,
            "matched_count": len(matched),
            "win_rule": win_id,
            "win_rule_name": rule["name"],
            "is_conflict": len(matched) > 1,
            "suppressed_rules": suppressed,
            "channel_code": rule["channel"],
            "channel_name": rule["channel_name"],
            "rule_group": rule["group"],
            "team": rule["team"],
            "resp_sla_min": rule["resp_sla"],
            "done_sla_min": rule["done_sla"],
            "wait_min": wait_min,
            "resp_overdue": resp_overdue,
            "done_overdue": done_overdue,
            "done_buf_min": done_buf,
            "escalate": rule["escalate"],
            "esc_to": rule["esc_to"],
            "action": rule["action"],
        })
        results.append(order)
    return results


# ---------------------------------------------------------------------------
# 4. 写入 5 份输入附件
# ---------------------------------------------------------------------------
def build_att01(orders):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "待分流订单明细"
    headers = [
        "订单号", "下单时间(CST)", "销售渠道", "履约模式", "收货省份", "收货城市",
        "距最近直营店km", "绑定前置门店", "主SKU编码", "主SKU名称", "商品特性标签",
        "件数", "实付金额CNY", "支付状态", "风控评分", "同设备24h下单数",
        "收货地址校验", "会员等级", "库存占用状态", "客户备注"
    ]
    write_title(ws, f"棉朵BloomBaby · 2025双12国内待分流订单明细（快照时间：{SNAPSHOT_STR} CST，共{len(orders)}笔，纯CNY）", len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))

    for i, o in enumerate(orders, 3):
        vals = [
            o["order_id"], o["order_time"], o["channel"], o["fulfill_mode"], o["province"], o["city"],
            o["dist_km"] if o["dist_km"] is not None else "—", o["store_id"], o["sku"], o["sku_name"],
            o["sku_tag"], o["qty"], o["amount_cny"], o["pay_status"], o["risk_score"], o["dev_24h"],
            o["addr_status"], o["vip_level"], o["stock_status"], o["customer_note"]
        ]
        for c, v in enumerate(vals, 1):
            ws.cell(row=i, column=c, value=v)
            if c == 13:
                ws.cell(row=i, column=c).number_format = "#,##0.00"

    autowidth(ws, [12, 17, 16, 12, 16, 10, 14, 13, 11, 24, 12, 7, 13, 13, 10, 14, 14, 10, 18, 26])
    wrap_all(ws, 2)

    ws2 = wb.create_sheet("字段口径说明")
    write_title(ws2, "待分流订单字段说明与数据规范", 4)
    h2 = ["字段名", "数据类型", "枚举/取值说明", "规则匹配用途"]
    for c, h in enumerate(h2, 1):
        ws2.cell(row=2, column=c, value=h)
    style_header(ws2, 2, 4)
    meta_rows = [
        ("下单时间(CST)", "时间", "YYYY-MM-DD HH:MM，统一北京时间", "与快照时间2025-12-12 20:00求差得已等待分钟数，用于SLA逾期判定"),
        ("距最近直营店km", "数值/—", "上海订单为距SH-S01距离，成都订单为距CD-S01距离，非两城为—", "R-08(≤15km)与R-09(≤8km)判定依据；—视为不满足距离条件"),
        ("绑定前置门店", "文本", "SH-S01 / CD-S01 / 无", "R-08与R-09门店履约判定依据，并用于计算各门店负荷率"),
        ("商品特性标签", "枚举", "普通标品 / 大件重货 / 冷链温控 / 母婴礼盒", "R-05(冷链)、R-06(大件)、R-07(母婴礼盒)判定依据"),
        ("实付金额CNY", "金额", "人民币元，保留2位小数（纯CNY口径，无外币折算）", "R-07(≥1500)与R-10(≥800)判定依据及渠道/规则金额汇总"),
        ("支付状态", "枚举", "已支付 / 支付挂起 / 部分支付 / 支付风控冻结", "R-01最高优先级支付闭环拦截依据"),
        ("风控评分", "整数", "0~100分，越高风险越高", "R-02(≥80高危)与R-11(60~79中危)判定依据"),
        ("同设备24h下单数", "整数", "同一设备指纹近24小时累计下单笔数", "R-02(≥5防刷拦截)与R-11(3~4中危抽检)判定依据"),
        ("收货地址校验", "枚举", "正常 / 缺门牌号 / 敏感偏远禁运 / 黑名单地址", "黑名单地址命中R-02；缺门牌号/敏感偏远禁运命中R-04"),
        ("库存占用状态", "枚举", "已锁库-杭州华东仓 / 已锁库-SH-S01 / 已锁库-CD-S01 / 主仓缺货-门店有货 / 全渠道缺货", "全渠道缺货命中R-03；主仓缺货-门店有货且≤15km命中R-08"),
    ]
    for i, r in enumerate(meta_rows, 3):
        for c, v in enumerate(r, 1):
            ws2.cell(row=i, column=c, value=v)
    autowidth(ws2, [18, 12, 42, 46])
    wrap_all(ws2, 2)

    p = os.path.join(ATT_DIR, "附件01_双12国内待分流订单明细.xlsx")
    wb.save(p)
    return p


def build_att02():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "规则优先级库"
    headers = [
        "规则ID", "优先级", "规则名称", "规则分组", "触发条件表达式（精确口径）",
        "映射分流通道", "通道名称", "负责团队", "响应SLA(分)", "完结SLA(分)", "升级标记", "升级接收人", "标准处置动作"
    ]
    write_title(ws, "棉朵BloomBaby · 国内订单处理规则优先级库（R-01~R-12，严格首匹配优先级裁决）", len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))

    for i, r in enumerate(RULES, 3):
        vals = [
            r["id"], r["prio"], r["name"], r["group"], r["cond_text"],
            r["channel"], r["channel_name"], r["team"], r["resp_sla"], r["done_sla"],
            r["escalate"], r["esc_to"], r["action"]
        ]
        for c, v in enumerate(vals, 1):
            ws.cell(row=i, column=c, value=v)

    autowidth(ws, [9, 8, 24, 14, 46, 16, 22, 18, 11, 11, 9, 15, 42])
    wrap_all(ws, 2)

    ws2 = wb.create_sheet("优先级裁决说明")
    write_title(ws2, "首匹配优先级（First-Match Priority）与冲突裁决说明", 3)
    for c, h in enumerate(["条款编号", "条款名称", "执行规范"], 1):
        ws2.cell(row=2, column=c, value=h)
    style_header(ws2, 2, 3)
    notes = [
        ("FM-01", "严格首匹配原则", "每笔订单从优先级1（R-01）向优先级12（R-12）依次评估，最终仅命中优先级最高（编号最小）的1条规则，不得重复分流至多个通道。"),
        ("FM-02", "冲突记录与压制留痕", "若单笔订单同时满足≥2条规则（R-01~R-11），须在交付物中完整列出「全部满足规则」「最终命中规则」及「被压制规则」，便于风控与履约复核。"),
        ("FM-03", "拦截优先于履约", "P0拦截类（R-01~R-04）优先级严格高于P1特种履约类（R-05~R-09）与P2优先抽检类（R-10~R-11），确保支付未闭环、欺诈、缺货、地址异常订单不流入仓库打单。"),
        ("FM-04", "边界闭区间口径", "所有阈值比较均严格按表达式符号执行：≥80含80、≥5含5、≥1500含1500、≤15含15.0、≤8含8.0、≥800含800、[60,79]含60与79、[3,4]含3与4。"),
        ("FM-05", "超距/不达标自动回落", "主仓缺货但距门店>15km（不满足R-08）或同城达订单距门店>8km（不满足R-09）或母婴礼盒实付<1500（不满足R-07）时，继续向下匹配R-10/R-11/R-12，直至R-12兜底。"),
        ("FM-06", "100%覆盖零漏单", "R-12为无条件兜底规则，仅在R-01~R-11全部不满足时触发，确保52笔订单100%完成分流且不出现未匹配状态。"),
    ]
    for i, r in enumerate(notes, 3):
        for c, v in enumerate(r, 1):
            ws2.cell(row=i, column=c, value=v)
    autowidth(ws2, [12, 22, 76])
    wrap_all(ws2, 2)

    p = os.path.join(ATT_DIR, "附件02_订单处理规则优先级库.xlsx")
    wb.save(p)
    return p


def build_att03():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "仓网与门店参数"
    headers = [
        "节点编码", "节点名称", "覆盖城市", "节点类型", "同城达最大半径(km)",
        "缺货转门店最大半径(km)", "20:00班次容量上限(单)", "当前已排单量(单)",
        "剩余可用容量(单)", "负荷预警阈值(%)", "支持冷链", "支持大件", "合作承运商"
    ]
    write_title(ws, "棉朵BloomBaby · 国内中心仓与直营前置门店履约参数表（2025-12-12 20:00班次）", len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))

    for i, n in enumerate(NODES, 3):
        code, name, city, ntype, hkm, rkm, cap, booked, warn, scold, sbulky, carrier = n
        rem = cap - booked
        vals = [code, name, city, ntype, hkm, rkm, cap, booked, rem, warn, scold, sbulky, carrier]
        for c, v in enumerate(vals, 1):
            ws.cell(row=i, column=c, value=v)
    autowidth(ws, [11, 24, 15, 14, 16, 18, 18, 15, 15, 14, 18, 18, 30])
    wrap_all(ws, 2)

    ws2 = wb.create_sheet("SKU特性与基础参数")
    h2 = ["SKU编码", "商品名称", "商品品类", "商品特性标签", "参考单价CNY", "单件重量(kg)", "支持门店直发", "履约备注"]
    write_title(ws2, "棉朵BloomBaby · 本批订单涉及SKU特性主数据（18款）", len(h2))
    for c, h in enumerate(h2, 1):
        ws2.cell(row=2, column=c, value=h)
    style_header(ws2, 2, len(h2))
    for i, s in enumerate(SKUS, 3):
        for c, v in enumerate(s, 1):
            ws2.cell(row=i, column=c, value=v)
            if c == 5:
                ws2.cell(row=i, column=c).number_format = "#,##0.00"
    autowidth(ws2, [12, 28, 14, 14, 13, 13, 13, 34])
    wrap_all(ws2, 2)

    p = os.path.join(ATT_DIR, "附件03_国内仓网与门店同城履约参数.xlsx")
    wb.save(p)
    return p


def build_att04():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "分流通道SLA配置"
    headers = [
        "通道编码", "通道名称", "对应规则ID", "通道优先级分组", "负责团队",
        "响应SLA(分钟)", "完结SLA(分钟)", "是否强制升级", "升级接收人", "通道处理动作"
    ]
    write_title(ws, "棉朵BloomBaby · 国内订单分流通道与SLA配置表（12通道）", len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for i, r in enumerate(RULES, 3):
        vals = [
            r["channel"], r["channel_name"], r["id"], r["group"], r["team"],
            r["resp_sla"], r["done_sla"], r["escalate"], r["esc_to"], r["action"]
        ]
        for c, v in enumerate(vals, 1):
            ws.cell(row=i, column=c, value=v)
    autowidth(ws, [16, 22, 11, 15, 18, 13, 13, 13, 15, 44])
    wrap_all(ws, 2)

    ws2 = wb.create_sheet("渠道履约时效承诺")
    h2 = ["销售渠道", "平台承诺发货/送达时效", "超时赔付口径(CNY)", "双12大促履约特别说明"]
    write_title(ws2, "棉朵BloomBaby · 国内四大销售渠道双12履约承诺与赔付口径", len(h2))
    for c, h in enumerate(h2, 1):
        ws2.cell(row=2, column=c, value=h)
    style_header(ws2, 2, len(h2))
    for i, r in enumerate(CHANNEL_COMMIT, 3):
        for c, v in enumerate(r, 1):
            ws2.cell(row=i, column=c, value=v)
    autowidth(ws2, [18, 36, 36, 44])
    wrap_all(ws2, 2)

    p = os.path.join(ATT_DIR, "附件04_分流通道与SLA配置表.xlsx")
    wb.save(p)
    return p


def build_att05():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "匹配口径与计算规则"
    headers = ["口径编号", "口径主题", "精确定义与公式"]
    write_title(ws, "双12国内订单处理规则匹配 · 计算口径与边界定义（基准快照：2025-12-12 20:00 CST）", 3)
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, 3)

    calibers = [
        ("C-01", "快照基准与币种口径", "快照基准时间固定为 2025-12-12 20:00 CST（北京时间）；全部订单均为国内渠道纯人民币（CNY）口径，金额四舍五入保留2位小数，不涉及外币汇率折算。"),
        ("C-02", "首匹配优先级裁决", "按附件02规则优先级 1→12（R-01→R-12）逐条判断：先记录所有满足条件的规则集合（仅R-01~R-11），取优先级最高（编号最小）的规则作为「最终命中规则」，其余满足规则记入「被压制规则」；若R-01~R-11均不满足，则唯一命中兜底规则R-12。"),
        ("C-03", "冲突订单定义", "单笔订单在R-01~R-11中同时满足≥2条规则时，标记为「是（发生规则冲突）」，并须在《冲突裁决与边界案例清单》中逐笔说明胜出依据。"),
        ("C-04", "边界降级/回落口径", "1) 母婴礼盒实付<1500不命中R-07；2) 主仓缺货-门店有货但距门店>15.0km不命中R-08；3) 门店同城达但距门店>8.0km不命中R-09；4) 黑金VIP实付<800不命中R-10；5) 风控评分79分或同设备4单不命中R-02而命中R-11。上述未命中高优规则的订单继续向下匹配。"),
        ("C-05", "已等待时长与SLA逾期", "已等待分钟数 = (2025-12-12 20:00 - 下单时间) 换算为整数分钟；若 已等待分钟数 > 响应SLA(分) 则判定「响应已逾期」；若 已等待分钟数 > 完结SLA(分) 则判定「完结已逾期」；剩余完结缓冲(分) = 完结SLA(分) - 已等待分钟数（负值表示已超期分钟数）。"),
        ("C-06", "升级标记口径", "按最终命中规则对应的升级标记判定：命中 R-01/R-02/R-03/R-07 的订单强制标记「升级=是」并指派对应升级接收人；其余规则为「否」。"),
        ("C-07", "门店前置履约负荷核验", "门店新分配单量 = 最终命中 R-08（主仓缺货转门店）与 R-09（同城达门店直发）且绑定该门店的订单之和；门店余量负荷率 = 新分配单量 / 剩余可用容量 × 100%；当余量负荷率 ≥ 80.0% 时触发「负荷预警」，需调度临时增派骑手或分流至中心仓。"),
        ("C-08", "汇总勾稽一致性", "全部52笔订单按规则、按通道、按销售渠道、按优先级分组的笔数之和必须严格等于52笔，金额之和必须严格等于全部订单实付金额总计（分位一致）。"),
    ]
    for i, r in enumerate(calibers, 3):
        for c, v in enumerate(r, 1):
            ws.cell(row=i, column=c, value=v)
    autowidth(ws, [12, 24, 82])
    wrap_all(ws, 2)

    ws2 = wb.create_sheet("验收标准")
    h2 = ["验收项", "检查维度", "达标标准"]
    write_title(ws2, "交付物《双12国内订单规则匹配与分流表.xlsx》验收标准（AC-01~AC-08）", 3)
    for c, h in enumerate(h2, 1):
        ws2.cell(row=2, column=c, value=h)
    style_header(ws2, 2, 3)
    acs = [
        ("AC-01", "结构完整性", "交付物须包含6个Sheet：订单规则匹配明细、规则与通道汇总、渠道与分组交叉汇总、冲突裁决与边界案例清单、SLA逾期与门店负荷预警、汇总指标看板。"),
        ("AC-02", "全量覆盖无漏单", "明细表严格52行对应D12-25001~D12-25052，每单均精确命中唯一规则（R-01~R-12），无空值、无重复分流。"),
        ("AC-03", "首匹配优先级裁决", "全部多规则冲突订单均按优先级最小原则裁决，且完整列示「全部满足规则」与「被压制规则」。"),
        ("AC-04", "边界条件精确判定", "严格执行闭区间阈值（风控80/79/60、设备5/4、礼盒1500/1280、距离8.0/9.2/11.5/15.0/18.2km、VIP 800/799）。"),
        ("AC-05", "SLA时效与逾期准确", "全部52笔订单按2025-12-12 20:00精确计算已等待分钟数、响应/完结SLA逾期标记与剩余缓冲分钟。"),
        ("AC-06", "升级清单完整", "准确识别所有命中R-01/R-02/R-03/R-07的升级订单并标注对应升级接收人。"),
        ("AC-07", "门店负荷率预警", "基于R-08+R-09汇总SH-S01与CD-S01新分配单量，与附件03剩余容量勾稽并准确标记≥80%预警节点。"),
        ("AC-08", "全链路数字自洽", "明细汇总、通道汇总、渠道汇总、看板及文本汇报中的单量、金额CNY、冲突数、逾期数、升级数100%一致。"),
    ]
    for i, r in enumerate(acs, 3):
        for c, v in enumerate(r, 1):
            ws2.cell(row=i, column=c, value=v)
    autowidth(ws2, [10, 20, 82])
    wrap_all(ws2, 2)

    p = os.path.join(ATT_DIR, "附件05_匹配口径与验收标准.xlsx")
    wb.save(p)
    return p


# ---------------------------------------------------------------------------
# 5. 生成交付物（6 Sheet 审计工作簿）与 stats.json
# ---------------------------------------------------------------------------
def build_deliverable_and_stats(orders):
    wb = openpyxl.Workbook()

    # --- Sheet 1: 订单规则匹配明细 (52 rows) ---
    ws1 = wb.active
    ws1.title = "订单规则匹配明细"
    h1 = [
        "订单号", "下单时间(CST)", "销售渠道", "履约模式", "收货城市", "距店km", "前置门店",
        "主SKU", "商品特性", "实付金额CNY", "支付状态", "风控分", "24h设备单", "地址校验",
        "会员等级", "库存占用状态", "全部满足规则", "满足数", "最终命中规则", "命中规则名称",
        "规则冲突", "被压制规则", "分流通道", "通道分组", "负责团队",
        "响应SLA(分)", "完结SLA(分)", "已等待(分)", "响应SLA状态", "完结SLA状态", "剩余完结缓冲(分)",
        "升级标记", "升级接收人", "执行动作"
    ]
    write_title(ws1, f"棉朵BloomBaby · 双12国内52笔待分流订单规则匹配明细（基准：{SNAPSHOT_STR} CST，纯CNY）", len(h1))
    for c, h in enumerate(h1, 1):
        ws1.cell(row=2, column=c, value=h)
    style_header(ws1, 2, len(h1))

    for i, o in enumerate(orders, 3):
        vals = [
            o["order_id"], o["order_time"], o["channel"], o["fulfill_mode"], o["city"],
            o["dist_km"] if o["dist_km"] is not None else "—", o["store_id"],
            o["sku"], o["sku_tag"], o["amount_cny"], o["pay_status"], o["risk_score"],
            o["dev_24h"], o["addr_status"], o["vip_level"], o["stock_status"],
            ",".join(o["all_matched"]), o["matched_count"], o["win_rule"], o["win_rule_name"],
            "是" if o["is_conflict"] else "否",
            ",".join(o["suppressed_rules"]) if o["suppressed_rules"] else "—",
            o["channel_code"], o["rule_group"], o["team"],
            o["resp_sla_min"], o["done_sla_min"], o["wait_min"],
            "已逾期" if o["resp_overdue"] else "正常",
            "已逾期" if o["done_overdue"] else "正常",
            o["done_buf_min"],
            o["escalate"], o["esc_to"], o["action"]
        ]
        for c, v in enumerate(vals, 1):
            ws1.cell(row=i, column=c, value=v)
            if c == 10:
                ws1.cell(row=i, column=c).number_format = "#,##0.00"
    autowidth(ws1, [11, 16, 15, 11, 9, 8, 9, 9, 10, 12, 12, 7, 9, 13, 9, 17, 15, 7, 11, 22, 8, 13, 15, 13, 16, 10, 10, 10, 11, 11, 13, 8, 14, 38])
    wrap_all(ws1, 2)

    # --- Sheet 2: 规则与通道汇总 ---
    ws2 = wb.create_sheet("规则与通道汇总")
    h2 = [
        "规则ID", "优先级", "规则名称", "规则分组", "分流通道", "命中单数", "单数占比",
        "实付金额CNY", "金额占比", "冲突胜出单数", "响应逾期单数", "完结逾期单数", "需升级单数"
    ]
    write_title(ws2, "按规则与分流通道汇总（R-01~R-12，共52笔）", len(h2))
    for c, h in enumerate(h2, 1):
        ws2.cell(row=2, column=c, value=h)
    style_header(ws2, 2, len(h2))

    total_n = len(orders)
    total_amt = round(sum(o["amount_cny"] for o in orders), 2)
    rule_stats = {}
    row_idx = 3
    for r in RULES:
        rid = r["id"]
        sub = [o for o in orders if o["win_rule"] == rid]
        cnt = len(sub)
        amt = round(sum(o["amount_cny"] for o in sub), 2)
        conf_cnt = sum(1 for o in sub if o["is_conflict"])
        resp_ov = sum(1 for o in sub if o["resp_overdue"])
        done_ov = sum(1 for o in sub if o["done_overdue"])
        esc_cnt = sum(1 for o in sub if o["escalate"] == "是")
        rule_stats[rid] = {
            "name": r["name"], "group": r["group"], "channel": r["channel"],
            "count": cnt, "pct": round(cnt / total_n * 100, 1),
            "amount_cny": amt, "amt_pct": round(amt / total_amt * 100, 1),
            "conflict_wins": conf_cnt, "resp_overdue": resp_ov, "done_overdue": done_ov,
            "escalate": esc_cnt, "orders": [o["order_id"] for o in sub]
        }
        vals = [
            rid, r["prio"], r["name"], r["group"], r["channel"], cnt, f"{cnt/total_n*100:.1f}%",
            amt, f"{amt/total_amt*100:.1f}%", conf_cnt, resp_ov, done_ov, esc_cnt
        ]
        for c, v in enumerate(vals, 1):
            ws2.cell(row=row_idx, column=c, value=v)
            if c == 8:
                ws2.cell(row=row_idx, column=c).number_format = "#,##0.00"
        row_idx += 1

    tot_conf = sum(1 for o in orders if o["is_conflict"])
    tot_resp_ov = sum(1 for o in orders if o["resp_overdue"])
    tot_done_ov = sum(1 for o in orders if o["done_overdue"])
    tot_esc = sum(1 for o in orders if o["escalate"] == "是")
    tot_row = ["合计", "—", "全部12条规则", "全部分组", "全部12通道", total_n, "100.0%", total_amt, "100.0%", tot_conf, tot_resp_ov, tot_done_ov, tot_esc]
    for c, v in enumerate(tot_row, 1):
        ws2.cell(row=row_idx, column=c, value=v)
        if c == 8:
            ws2.cell(row=row_idx, column=c).number_format = "#,##0.00"
    style_header(ws2, row_idx, len(h2))
    autowidth(ws2, [9, 8, 25, 14, 16, 10, 10, 14, 10, 12, 12, 12, 11])
    wrap_all(ws2, 2)

    # --- Sheet 3: 渠道与分组交叉汇总 ---
    ws3 = wb.create_sheet("渠道与分组交叉汇总")
    h3 = ["销售渠道", "订单数", "占比", "实付金额CNY", "P0拦截类", "P1特种履约类", "P2优先与抽检类", "P3常规放行类", "需升级单数", "响应逾期单数", "完结逾期单数"]
    write_title(ws3, "按销售渠道与通道优先级分组交叉汇总", len(h3))
    for c, h in enumerate(h3, 1):
        ws3.cell(row=2, column=c, value=h)
    style_header(ws3, 2, len(h3))

    channels_order = ["微信小程序商城", "天猫官方旗舰店", "京东自营POP", "同城达小时购"]
    groups_order = ["P0拦截类", "P1特种履约类", "P2优先与抽检类", "P3常规放行类"]
    channel_stats = {}
    r3 = 3
    for ch in channels_order:
        sub = [o for o in orders if o["channel"] == ch]
        cnt = len(sub)
        amt = round(sum(o["amount_cny"] for o in sub), 2)
        g_cnts = {g: sum(1 for o in sub if o["rule_group"] == g) for g in groups_order}
        esc_c = sum(1 for o in sub if o["escalate"] == "是")
        rov = sum(1 for o in sub if o["resp_overdue"])
        dov = sum(1 for o in sub if o["done_overdue"])
        channel_stats[ch] = {
            "count": cnt, "pct": round(cnt / total_n * 100, 1),
            "amount_cny": amt, "groups": g_cnts,
            "escalate": esc_c, "resp_overdue": rov, "done_overdue": dov
        }
        vals = [ch, cnt, f"{cnt/total_n*100:.1f}%", amt, g_cnts["P0拦截类"], g_cnts["P1特种履约类"], g_cnts["P2优先与抽检类"], g_cnts["P3常规放行类"], esc_c, rov, dov]
        for c, v in enumerate(vals, 1):
            ws3.cell(row=r3, column=c, value=v)
            if c == 4:
                ws3.cell(row=r3, column=c).number_format = "#,##0.00"
        r3 += 1

    group_stats = {}
    for g in groups_order:
        sub = [o for o in orders if o["rule_group"] == g]
        group_stats[g] = {
            "count": len(sub),
            "pct": round(len(sub) / total_n * 100, 1),
            "amount_cny": round(sum(o["amount_cny"] for o in sub), 2),
            "escalate": sum(1 for o in sub if o["escalate"] == "是"),
            "resp_overdue": sum(1 for o in sub if o["resp_overdue"]),
            "done_overdue": sum(1 for o in sub if o["done_overdue"]),
        }
    tot3 = [
        "合计", total_n, "100.0%", total_amt,
        group_stats["P0拦截类"]["count"], group_stats["P1特种履约类"]["count"],
        group_stats["P2优先与抽检类"]["count"], group_stats["P3常规放行类"]["count"],
        tot_esc, tot_resp_ov, tot_done_ov
    ]
    for c, v in enumerate(tot3, 1):
        ws3.cell(row=r3, column=c, value=v)
        if c == 4:
            ws3.cell(row=r3, column=c).number_format = "#,##0.00"
    style_header(ws3, r3, len(h3))

    # Table 2 in Sheet 3: 按优先级分组汇总
    r3 += 2
    ws3.cell(row=r3, column=1, value="按通道优先级分组汇总").font = openpyxl.styles.Font(bold=True, size=11)
    r3 += 1
    h3b = ["通道优先级分组", "包含规则", "订单数", "单数占比", "实付金额CNY", "金额占比", "需升级单数", "响应逾期单数", "完结逾期单数"]
    for c, h in enumerate(h3b, 1):
        ws3.cell(row=r3, column=c, value=h)
    style_header(ws3, r3, len(h3b))
    r3 += 1
    grp_rules = {
        "P0拦截类": "R-01~R-04",
        "P1特种履约类": "R-05~R-09",
        "P2优先与抽检类": "R-10~R-11",
        "P3常规放行类": "R-12",
    }
    for g in groups_order:
        gs = group_stats[g]
        vals = [g, grp_rules[g], gs["count"], f"{gs['pct']:.1f}%", gs["amount_cny"], f"{gs['amount_cny']/total_amt*100:.1f}%", gs["escalate"], gs["resp_overdue"], gs["done_overdue"]]
        for c, v in enumerate(vals, 1):
            ws3.cell(row=r3, column=c, value=v)
            if c == 5:
                ws3.cell(row=r3, column=c).number_format = "#,##0.00"
        r3 += 1
    autowidth(ws3, [18, 13, 10, 14, 14, 14, 15, 13, 11, 12, 12])
    wrap_all(ws3, 2)

    # --- Sheet 4: 冲突裁决与边界案例清单 ---
    ws4 = wb.create_sheet("冲突裁决与边界案例清单")
    h4 = ["案例类别", "订单号", "销售渠道", "实付金额CNY", "全部满足规则", "最终命中规则", "被压制规则", "关键特征摘要", "首匹配/边界裁决依据"]
    write_title(ws4, "多规则冲突裁决清单与关键边界案例留痕", len(h4))
    for c, h in enumerate(h4, 1):
        ws4.cell(row=2, column=c, value=h)
    style_header(ws4, 2, len(h4))

    conflict_orders = [o for o in orders if o["is_conflict"]]
    boundary_ids = {
        "D12-25006": "风控评分=80（闭区间≥80触发R-02高危拦截）",
        "D12-25007": "同设备24h下单数=5（闭区间≥5触发R-02防刷拦截）",
        "D12-25029": "母婴礼盒实付=¥1,500.00（闭区间≥1500触发R-07，压制R-09同城达）",
        "D12-25032": "主仓缺货-门店有货且距SH-S01=15.0km（闭区间≤15.0触发R-08）",
        "D12-25038": "同城达小时购且距SH-S01=8.0km（闭区间≤8.0触发R-09，压制R-10 VIP）",
        "D12-25043": "母婴礼盒GF-666实付=¥1,280.00<1500（不触发R-07，向下命中R-10黑金VIP）",
        "D12-25044": "同城达小时购距SH-S01=9.2km>8.0km（不触发R-09，向下命中R-10黑金VIP）",
        "D12-25046": "风控评分=79（<80不触发R-02，落入[60,79]命中R-11中危抽检）",
        "D12-25047": "同设备24h下单数=4（<5不触发R-02，落入[3,4]命中R-11中危抽检）",
        "D12-25048": "风控评分=60（闭区间[60,79]下限触发R-11中危抽检）",
        "D12-25049": "主仓缺货-门店有货但距SH-S01=18.2km>15.0km（不触发R-08，回落R-12常规兜底）",
        "D12-25050": "同城达小时购距CD-S01=11.5km>8.0km（不触发R-09，回落R-12常规兜底）",
        "D12-25051": "黑金VIP实付=¥799.00<800（不触发R-10，回落R-12常规兜底）",
    }
    r4 = 3
    for o in conflict_orders:
        feat = f"支付={o['pay_status']}｜风控={o['risk_score']}/设备{o['dev_24h']}｜地址={o['addr_status']}｜特性={o['sku_tag']}｜库存={o['stock_status']}｜会员={o['vip_level']}"
        reason = f"同时满足{','.join(o['all_matched'])}，按首匹配优先级{o['win_rule']}(优先级{RULE_MAP[o['win_rule']]['prio']})胜出，压制{','.join(o['suppressed_rules'])}"
        if o["order_id"] in boundary_ids:
            reason += f"；叠加边界：{boundary_ids[o['order_id']]}"
        vals = ["多规则冲突", o["order_id"], o["channel"], o["amount_cny"], ",".join(o["all_matched"]), o["win_rule"], ",".join(o["suppressed_rules"]), feat, reason]
        for c, v in enumerate(vals, 1):
            ws4.cell(row=r4, column=c, value=v)
            if c == 4:
                ws4.cell(row=r4, column=c).number_format = "#,##0.00"
        r4 += 1

    # Pure boundary cases (non-conflict)
    for o in orders:
        if o["order_id"] in boundary_ids and not o["is_conflict"]:
            feat = f"距店={o['dist_km']}km｜风控={o['risk_score']}/设备{o['dev_24h']}｜特性={o['sku_tag']}｜会员={o['vip_level']}｜库存={o['stock_status']}"
            vals = ["阈值边界判定", o["order_id"], o["channel"], o["amount_cny"], ",".join(o["all_matched"]), o["win_rule"], "—", feat, boundary_ids[o["order_id"]]]
            for c, v in enumerate(vals, 1):
                ws4.cell(row=r4, column=c, value=v)
                if c == 4:
                    ws4.cell(row=r4, column=c).number_format = "#,##0.00"
            r4 += 1

    autowidth(ws4, [14, 12, 16, 13, 15, 11, 13, 46, 52])
    wrap_all(ws4, 2)

    # --- Sheet 5: SLA逾期与门店负荷预警 ---
    ws5 = wb.create_sheet("SLA逾期与门店负荷预警")
    h5 = ["订单号", "下单时间(CST)", "最终命中规则", "分流通道", "负责团队", "已等待(分)", "响应SLA(分)", "响应状态", "完结SLA(分)", "完结状态", "剩余完结缓冲(分)", "升级标记", "升级接收人"]
    write_title(ws5, f"SLA逾期订单清单（响应逾期或完结逾期，按剩余完结缓冲升序，基准：{SNAPSHOT_STR} CST）", len(h5))
    for c, h in enumerate(h5, 1):
        ws5.cell(row=2, column=c, value=h)
    style_header(ws5, 2, len(h5))

    sla_overdue_list = sorted([o for o in orders if o["resp_overdue"] or o["done_overdue"]], key=lambda x: (x["done_buf_min"], x["order_id"]))
    r5 = 3
    for o in sla_overdue_list:
        vals = [
            o["order_id"], o["order_time"], o["win_rule"], o["channel_code"], o["team"],
            o["wait_min"], o["resp_sla_min"], "已逾期" if o["resp_overdue"] else "正常",
            o["done_sla_min"], "已逾期" if o["done_overdue"] else "正常",
            o["done_buf_min"], o["escalate"], o["esc_to"]
        ]
        for c, v in enumerate(vals, 1):
            ws5.cell(row=r5, column=c, value=v)
        r5 += 1

    # Table 2: 仓网与门店负荷核验
    r5 += 2
    ws5.cell(row=r5, column=1, value="直营前置门店与中心仓20:00班次负荷核验").font = openpyxl.styles.Font(bold=True, size=11)
    r5 += 1
    h5b = ["节点编码", "节点名称", "班次容量上限", "当前已排单量", "剩余可用容量", "本批新分配单量", "其中R-08调拨", "其中R-09同城达", "余量负荷率", "负荷状态(≥80%预警)"]
    for c, h in enumerate(h5b, 1):
        ws5.cell(row=r5, column=c, value=h)
    style_header(ws5, r5, len(h5b))
    r5 += 1

    node_stats = {}
    for n in NODES:
        code, name, city, ntype, hkm, rkm, cap, booked, warn, scold, sbulky, carrier = n
        rem = cap - booked
        if code in {"SH-S01", "CD-S01"}:
            r08_c = sum(1 for o in orders if o["win_rule"] == "R-08" and o["store_id"] == code)
            r09_c = sum(1 for o in orders if o["win_rule"] == "R-09" and o["store_id"] == code)
            alloc = r08_c + r09_c
        else:
            # HZ-W01 handles non-blocked, non-store-fulfilled orders: R-05, R-06, R-07(except SH-S01 locked), R-10, R-11, R-12
            # Specifically count orders routed to HZ-W01 warehouse dispatch (R-05, R-06, R-07, R-10, R-11, R-12)
            r08_c = 0
            r09_c = 0
            alloc = sum(1 for o in orders if o["win_rule"] in {"R-05", "R-06", "R-07", "R-10", "R-11", "R-12"})
        util = round(alloc / rem * 100, 1)
        status = "负荷预警(≥80%)" if util >= warn else "正常"
        node_stats[code] = {
            "name": name, "cap": cap, "booked": booked, "remaining": rem,
            "allocated": alloc, "r08": r08_c, "r09": r09_c, "util_pct": util, "status": status
        }
        vals = [code, name, cap, booked, rem, alloc, r08_c, r09_c, f"{util:.1f}%", status]
        for c, v in enumerate(vals, 1):
            ws5.cell(row=r5, column=c, value=v)
        r5 += 1

    autowidth(ws5, [12, 18, 12, 16, 18, 11, 11, 10, 11, 10, 14, 9, 15])
    wrap_all(ws5, 2)

    # --- Sheet 6: 汇总指标看板 ---
    ws6 = wb.create_sheet("汇总指标看板")
    h6 = ["指标类别", "核心指标项", "计算结果", "口径与核对说明"]
    write_title(ws6, f"棉朵BloomBaby · 双12国内订单规则匹配汇总指标看板（{SNAPSHOT_STR} CST）", 4)
    for c, h in enumerate(h6, 1):
        ws6.cell(row=2, column=c, value=h)
    style_header(ws6, 2, 4)

    kpi_rows = [
        ("总体规模", "待分流订单总数", f"{total_n}笔", "D12-25001~D12-25052，100%完成唯一规则匹配，0漏单"),
        ("总体规模", "订单实付总金额(CNY)", f"¥{total_amt:,.2f}", "纯CNY国内口径，无外币折算"),
        ("分组分布", "P0拦截类(R-01~R-04)", f"{group_stats['P0拦截类']['count']}笔 ({group_stats['P0拦截类']['pct']:.1f}%) / ¥{group_stats['P0拦截类']['amount_cny']:,.2f}", "R-01支付5+R-02防刷5+R-03缺货3+R-04地址4"),
        ("分组分布", "P1特种履约类(R-05~R-09)", f"{group_stats['P1特种履约类']['count']}笔 ({group_stats['P1特种履约类']['pct']:.1f}%) / ¥{group_stats['P1特种履约类']['amount_cny']:,.2f}", "R-05冷链4+R-06大件5+R-07礼盒4+R-08转门店5+R-09同城达7"),
        ("分组分布", "P2优先与抽检类(R-10~R-11)", f"{group_stats['P2优先与抽检类']['count']}笔 ({group_stats['P2优先与抽检类']['pct']:.1f}%) / ¥{group_stats['P2优先与抽检类']['amount_cny']:,.2f}", "R-10黑金VIP3+R-11中危抽检3"),
        ("分组分布", "P3常规放行类(R-12兜底)", f"{group_stats['P3常规放行类']['count']}笔 ({group_stats['P3常规放行类']['pct']:.1f}%) / ¥{group_stats['P3常规放行类']['amount_cny']:,.2f}", "含超距/金额不达标回落兜底4笔"),
        ("冲突裁决", "多规则冲突订单数", f"{tot_conf}笔 ({tot_conf/total_n*100:.1f}%)", "同时满足≥2条规则，严格按首匹配最高优先级裁决并留痕"),
        ("SLA监控", "响应SLA已逾期单数", f"{tot_resp_ov}笔 ({tot_resp_ov/total_n*100:.1f}%)", "已等待分钟数 > 对应通道响应SLA(分)"),
        ("SLA监控", "完结SLA已逾期单数", f"{tot_done_ov}笔 ({tot_done_ov/total_n*100:.1f}%)", "已等待分钟数 > 对应通道完结SLA(分)，须立即优先处置"),
        ("升级管理", "强制升级订单数", f"{tot_esc}笔 ({tot_esc/total_n*100:.1f}%)", "命中R-01(5)+R-02(5)+R-03(3)+R-07(4)共17笔"),
        ("门店负荷", "SH-S01上海店余量负荷率", f"{node_stats['SH-S01']['allocated']}/{node_stats['SH-S01']['remaining']} = {node_stats['SH-S01']['util_pct']:.1f}%（{node_stats['SH-S01']['status']}）", f"R-08调拨{node_stats['SH-S01']['r08']}单 + R-09同城达{node_stats['SH-S01']['r09']}单"),
        ("门店负荷", "CD-S01成都店余量负荷率", f"{node_stats['CD-S01']['allocated']}/{node_stats['CD-S01']['remaining']} = {node_stats['CD-S01']['util_pct']:.1f}%（{node_stats['CD-S01']['status']}）", f"R-08调拨{node_stats['CD-S01']['r08']}单 + R-09同城达{node_stats['CD-S01']['r09']}单，超80%触发预警"),
    ]
    for i, r in enumerate(kpi_rows, 3):
        for c, v in enumerate(r, 1):
            ws6.cell(row=i, column=c, value=v)
    autowidth(ws6, [14, 26, 36, 56])
    wrap_all(ws6, 2)

    dlv_path = os.path.join(DLV_DIR, "双12国内订单规则匹配与分流表.xlsx")
    wb.save(dlv_path)

    stats = {
        "tid": "7709037479513394986",
        "snapshot": SNAPSHOT_STR + " CST",
        "currency": "CNY",
        "total_orders": total_n,
        "total_amount_cny": total_amt,
        "conflict_count": tot_conf,
        "conflict_pct": round(tot_conf / total_n * 100, 1),
        "conflict_orders": [
            {
                "order_id": o["order_id"],
                "win_rule": o["win_rule"],
                "suppressed": o["suppressed_rules"],
                "all_matched": o["all_matched"],
            }
            for o in conflict_orders
        ],
        "resp_overdue_count": tot_resp_ov,
        "resp_overdue_pct": round(tot_resp_ov / total_n * 100, 1),
        "resp_overdue_orders": [o["order_id"] for o in orders if o["resp_overdue"]],
        "done_overdue_count": tot_done_ov,
        "done_overdue_pct": round(tot_done_ov / total_n * 100, 1),
        "done_overdue_orders": [
            {"order_id": o["order_id"], "win_rule": o["win_rule"], "wait_min": o["wait_min"], "done_sla": o["done_sla_min"], "done_buf": o["done_buf_min"]}
            for o in orders if o["done_overdue"]
        ],
        "escalate_count": tot_esc,
        "escalate_pct": round(tot_esc / total_n * 100, 1),
        "escalate_by_rule": {
            rid: rule_stats[rid]["escalate"] for rid in rule_stats if rule_stats[rid]["escalate"] > 0
        },
        "rule_stats": rule_stats,
        "group_stats": group_stats,
        "channel_stats": channel_stats,
        "node_stats": node_stats,
    }
    stats_path = os.path.join(TMP_DIR, "stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    return dlv_path, stats_path, stats


def main():
    orders = process_orders()
    p1 = build_att01(orders)
    p2 = build_att02()
    p3 = build_att03()
    p4 = build_att04()
    p5 = build_att05()
    dlv, st_path, stats = build_deliverable_and_stats(orders)
    print("Generated attachments & deliverable:")
    for p in [p1, p2, p3, p4, p5, dlv]:
        print(f"  {os.path.basename(p)}: {os.path.getsize(p)} B")
    print(f"Stats written to {st_path}")
    print(f"Total orders={stats['total_orders']}, Total CNY=¥{stats['total_amount_cny']:,.2f}")
    print(f"Conflicts={stats['conflict_count']} ({stats['conflict_pct']}%), Escalate={stats['escalate_count']} ({stats['escalate_pct']}%)")
    print(f"Resp overdue={stats['resp_overdue_count']} ({stats['resp_overdue_pct']}%), Done overdue={stats['done_overdue_count']} ({stats['done_overdue_pct']}%)")
    print("Store load:", {k: (v["allocated"], v["remaining"], v["util_pct"], v["status"]) for k, v in stats["node_stats"].items()})


if __name__ == "__main__":
    main()
