#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037456608481087 客户投诉处理工作流 > 制定投诉解决方案（P1，meta_hit=true）
场景：棉朵BloomBaby 跨境客服中心——黑五+圣诞季跨境订单潮，2025-11-24~12-02
积压跨境工单30张（TikTok Shop TH/MY、Shopee SG、Lazada PH、Amazon JP/US、自营独立站），
核实环节已完成，按R-01~R-08制定可执行解决方案并量化成本。
与同 s3 姊妹题 T1（7709037436701642550，国内常规批量方案）差异：本题为跨境专项口径——
7个跨境渠道/6币种（USD/THB/MYR/SGD/PHP/JPY）多币种折算、海外仓/保税直发/直邮三种履约模式、
客户当地时区客服在线时段首响口径、跨境退货窗口与关税/VAT差异、清关扣货/平台纠纷/大额税费等
跨境升级标记。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json，全部数字由本脚本重算。
金额统一折算USD（附件04汇率）。
"""
import json
import os
import re
import sys
from datetime import datetime, timedelta, time as dtime
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "wave33"))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import wave33_common as W33  # noqa: E402  style_sheet + wave17_master SKU

M = W33.M  # wave17_master：SKU 主数据（0码1名2类1 3类2 4单位5周期6成本7MSRP 8重9体积10履约成本11B2B价12箱规）

TID = "7709037456608481087"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
NOW = datetime(2025, 12, 3, 9, 0)          # 方案制定基准时间（CST=UTC+8）
ASOF = "2025-12-03"
BATCH_NOTE = "黑五+圣诞季跨境积压清理（跨境专项口径）"


def r2(x):
    return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def rmul(a, b):
    """Decimal 精确乘后 HALF_UP 取分（R-04「四舍五入至分」按十进制精确值口径）。"""
    return float((Decimal(str(a)) * Decimal(str(b))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def rsum2(xs):
    return float(sum(Decimal(str(x)) for x in xs).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


# ============ 一、渠道 / 币种 / 时区 / 退货窗口 / 平台介入（附件04镜像） ============
# tz=客户当地UTC时差；window=签收日起算退货窗口（自然日）；mediate=平台介入时限(h)，None=自建无平台介入
CHANNELS = {
    "TT-TH":  dict(name="TikTok Shop 泰国",    ccy="THB", tz=7,  window=15, mediate=72),
    "TT-MY":  dict(name="TikTok Shop 马来西亚", ccy="MYR", tz=8,  window=15, mediate=72),
    "SH-SG":  dict(name="Shopee 新加坡",        ccy="SGD", tz=8,  window=15, mediate=48),
    "LZ-PH":  dict(name="Lazada 菲律宾",       ccy="PHP", tz=8,  window=15, mediate=72),
    "AMZ-JP": dict(name="Amazon 日本",          ccy="JPY", tz=9,  window=30, mediate=48),
    "AMZ-US": dict(name="Amazon 美国",          ccy="USD", tz=-5, window=30, mediate=48),
    "SF-XB":  dict(name="自营独立站",           ccy="USD", tz=None, window=14, mediate=None),
}
CH_KEYS = list(CHANNELS.keys())

# 汇率（2025-12-03，原币→USD=原币金额÷rate；1USD可兑rate单位原币）
FX = {"USD": 1.0, "THB": 33.50, "MYR": 4.20, "SGD": 1.32, "PHP": 58.00, "JPY": 150.00}


def to_usd(amount, ccy):
    return r2(amount / FX[ccy])


# 履约模式标准妥投时效（自然日，签收日估算=下单日+时效，误差±3天）
TRANSIT = {"海外仓": 5, "保税直发": 10, "直邮": 16}
MODES = ["海外仓", "保税直发", "直邮"]
STATUSES = ["运输中-正常", "运输中-超时", "清关扣货", "海关查验", "派送中",
            "派送中-异常", "已签收-按时", "已签收-超时", "退回-拒收"]

# ============ 二、规则常量（附件01镜像） ============
VERDICTS = ["属实", "部分属实", "不属实", "待核实"]
SLA_FIRST = {"P0": 4, "P1": 12, "P2": 24}        # 首响时限（小时，当地在线时段口径）
SLA_RESOLVE = {"P0": 24, "P1": 48, "P2": 72}     # 解决方案时限（小时，CST口径）
SLA_VERIFY = 24                                   # 待核实工单补充证据时限（小时，CST口径）
SERVICE_H = (9, 21)                               # 客户当地客服在线时段 [09:00,21:00)
# 善意补偿费率（订单金额USD）与上限
COMP_RATE = {("属实", "P0"): 0.05, ("属实", "P1"): 0.02, ("属实", "P2"): 0.01,
             ("部分属实", "P0"): 0.03, ("部分属实", "P1"): 0.015, ("部分属实", "P2"): 0.005}
COMP_CAP = {"P0": 20.0, "P1": 10.0, "P2": 5.0}    # 普通客户上限USD；VIP×1.5
# 部分退款比例（订单金额USD）
PARTIAL = {("物流延误", "部分属实"): 0.50, ("未收到货", "部分属实"): 0.50,
           ("包裹破损", "部分属实"): 0.30, ("发错漏发", "部分属实"): 0.30,
           ("质量问题", "部分属实", "P0"): 0.50, ("质量问题", "部分属实", "P1"): 0.25,
           ("质量问题", "部分属实", "P2"): 0.10,
           ("描述不符", "属实"): 0.30, ("描述不符", "部分属实"): 0.15,
           ("质量问题", "属实", "P1"): 0.50, ("质量问题", "属实", "P2"): 0.20}
ROOT_CAUSE = {"物流延误": "承运商配送", "未收到货": "承运商配送", "包裹破损": "包装运输",
              "发错漏发": "仓储拣货", "退款未到账": "支付渠道", "质量问题": "产品质量",
              "描述不符": "页面描述", "关税费用争议": "关税申报", "退货运费争议": "退货物流"}
PREVENT = {"承运商配送": "与承运商重谈跨境干线时效SLA并启用在途异常预警；超时单自动触发客诉前置",
           "包装运输": "跨境加固外箱与内衬，破损件拍照留证纳入承运商索赔；直邮小包限重复核",
           "仓储拣货": "海外仓拣货复核率提升至双扫，发货视频留存30天；多SKU订单分仓规则复核",
           "支付渠道": "跨境退款时效SLA监控（平台3-5工作日/跨境卡组织5-10工作日），超时自动催办",
           "产品质量": "批次抽检+来料检验升级，安全敏感类目100%全检；跨境仓破损复检前置",
           "页面描述": "多语言详情页参数与实物对版审核，翻译稿变更双人确认",
           "关税申报": "申报价格与完税价一致性校验，清关补税纳入供应商协同与定价复核",
           "退货物流": "退货运费规则页面明示，跨境退货轨迹全程可视并按市场政策执行",
           "清关延误": "清关资料预审+HS归类复核，易扣货SKU优先走海外仓履约并提前备齐报关单",
           "客户误解": "强化签收凭证、清关节点与物流轨迹多语言通知",
           "待判定": "核实完成后按根因归类并回填预防措施"}
RESEND_WORDS = ("补发", "重发", "换货")
RETURN_TYPES = {"包裹破损", "发错漏发", "质量问题", "描述不符"}
ABNORMAL_SHIP = ("超时", "退回", "清关", "查验", "异常")
CUSTOMS_SHIP = ("清关扣货", "海关查验")

# ============ 三、SKU 成本 / 头程 / 库存 / 安全标记（附件03镜像） ============
def sku_cost(s):
    return M.SKU[s][6]


def sku_fulfill(s):
    """单件履约成本USD（海外仓头程/仓储分摊口径，源自SKU主数据fba_usd）。"""
    return M.SKU[s][10]


def sku_cat1(s):
    return M.SKU[s][2]


STOCK = {s[0]: "现货" for s in M.SKUS}
STOCK["TK-Xmas"] = "缺货-补货中"
STOCK["BB-1100"] = "缺货-补货中"
MED_DEVICE = {"TP-02"}
SAFETY_CATS = {"出行", "健康"}


def parse_items(s):
    out = []
    if not s:
        return out
    for part in s.split("+"):
        m = re.match(r"([A-Za-z0-9\-]+)×(\d+)", part.strip())
        if m:
            out.append((m.group(1), int(m.group(2))))
    return out


def all_in_stock(s):
    return all(STOCK.get(sku, "现货") == "现货" for sku, _ in parse_items(s))


def resend_cost(s):
    """跨境补发成本=Σ（供货成本USD+单件履约成本USD)×数量。"""
    return r2(sum((sku_cost(sku) + sku_fulfill(sku)) * q for sku, q in parse_items(s)))


def is_safety(items_str):
    return any(sku_cat1(s) in SAFETY_CATS or s in MED_DEVICE for s, _ in parse_items(items_str))


# ============ 四、工单数据（附件02） ============
# 字段：cid,ch,tier,odate,amt,ccy,items,dispute,mode,status,ctype,sev,verdict,
#       desc,expect,plat,refund_init,recv,agent,tz,d_amt,d_ccy,d_note,tax
TICKETS = [
    # ---- 质量问题·安全敏感·P0 ----
    dict(cid="CP-2001", ch="TT-TH", tier="VIP", odate="2025-11-22", amt=2190, ccy="THB",
         items="CS-200×1+TP-02×1", dispute="CS-200×1", mode="海外仓", status="已签收-按时",
         ctype="质量问题", sev="P0", verdict="属实",
         desc="提篮式安全座椅卡扣锁止失效存在脱落安全隐患；体温计测温偏差±0.5℃",
         expect="退款+补偿", plat="无", refund_init="", recv="2025-11-26 10:00", agent="林夕",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 物流延误·保税直发·时区离线顺延 ----
    dict(cid="CP-2002", ch="TT-MY", tier="普通", odate="2025-11-15", amt=189, ccy="MYR",
         items="NB-Pull×2+FW-80×3", dispute="NB-Pull×1", mode="保税直发", status="运输中-超时",
         ctype="物流延误", sev="P1", verdict="属实",
         desc="承诺11-22前送达，至今仍在干线运输已超时9天，婴儿纸尿裤急用",
         expect="退款", plat="无", refund_init="", recv="2025-11-25 22:00", agent="陈晨",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 未收到货·海外仓·退回拒收·补发替代 ----
    dict(cid="CP-2003", ch="SH-SG", tier="普通", odate="2025-11-08", amt=45, ccy="SGD",
         items="BF-250×1+SC-250×1", dispute="BF-250×1", mode="海外仓", status="退回-拒收",
         ctype="未收到货", sev="P1", verdict="属实",
         desc="包裹派送三次无人签收后退回，新加坡客户称当时人在家",
         expect="重发", plat="无", refund_init="", recv="2025-11-27 15:30", agent="王倩",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 包裹破损·直邮·部分属实·代缴税费 ----
    dict(cid="CP-2004", ch="LZ-PH", tier="普通", odate="2025-11-08", amt=890, ccy="PHP",
         items="CM-50×2+BS-300×1", dispute="CM-50×1", mode="直邮", status="已签收-按时",
         ctype="包裹破损", sev="P2", verdict="部分属实",
         desc="反馈外箱压瘪，抽查3件内件2件完好1件护臀膏管身裂纹",
         expect="退款", plat="无", refund_init="", recv="2025-11-28 11:00", agent="张磊",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=12.5),
    # ---- 质量问题·AMZ-JP·退货窗口内 ----
    dict(cid="CP-2005", ch="AMZ-JP", tier="VIP", odate="2025-11-10", amt=4980, ccy="JPY",
         items="NB-DB01×4+FW-80×2", dispute="", mode="海外仓", status="已签收-按时",
         ctype="质量问题", sev="P1", verdict="属实",
         desc="纸尿裤内层结块吸收性差，客户要求退货退款",
         expect="退货", plat="无", refund_init="", recv="2025-11-29 16:00", agent="何静",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 关税费用争议·我方申报错误·属实 ----
    dict(cid="CP-2006", ch="AMZ-US", tier="普通", odate="2025-11-08", amt=89, ccy="USD",
         items="TK-100×2+SW-60×1", dispute="", mode="海外仓", status="已签收-按时",
         ctype="关税费用争议", sev="P1", verdict="属实",
         desc="客户被海关按申报价代扣关税$42，核实为我方低报申报价格所致",
         expect="退税", plat="无", refund_init="", recv="2025-11-30 09:30", agent="陈晨",
         tz=None, d_amt=42, d_ccy="USD", d_note="我方低报申报价格致海关多收关税", tax=0.0),
    # ---- 退货运费争议·部分属实·独立站时区 ----
    dict(cid="CP-2007", ch="SF-XB", tier="普通", odate="2025-11-05", amt=76, ccy="USD",
         items="BF-150×2+SC-250×1", dispute="", mode="保税直发", status="已签收-按时",
         ctype="退货运费争议", sev="P2", verdict="部分属实",
         desc="客户称退货被收取$18运费，与页面承诺的平台补贴不符，核实仅$9属实",
         expect="退运费", plat="无", refund_init="", recv="2025-12-01 03:00", agent="何静",
         tz=-8, d_amt=18, d_ccy="USD", d_note="平台代扣退货运费与承诺不符", tax=0.0),
    # ---- 关税费用争议·清关扣货·大额·平台纠纷·多触发升级 ----
    dict(cid="CP-2008", ch="TT-TH", tier="普通", odate="2025-11-12", amt=3290, ccy="THB",
         items="BB-1000×1", dispute="BB-1000×1", mode="保税直发", status="清关扣货",
         ctype="关税费用争议", sev="P1", verdict="属实",
         desc="婴儿车包裹清关被扣，海关补征关税฿4,200，客户已发起平台纠纷",
         expect="退税+补偿", plat="进行中", refund_init="", recv="2025-11-27 14:20", agent="林夕",
         tz=None, d_amt=4200, d_ccy="THB", d_note="保税直发申报不实致海关补征关税", tax=0.0),
    # ---- 发错漏发·直邮·VIP·补发缺失件 ----
    dict(cid="CP-2009", ch="LZ-PH", tier="VIP", odate="2025-11-05", amt=1450, ccy="PHP",
         items="NP-01×2+BS-4P×1", dispute="NP-01×1", mode="直邮", status="已签收-按时",
         ctype="发错漏发", sev="P1", verdict="属实",
         desc="订单应发2个床围护栏漏发1个，另称床品缺1件枕套未证实",
         expect="补发", plat="无", refund_init="", recv="2025-11-26 09:45", agent="张磊",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=8.0),
    # ---- 描述不符·退货窗口外·部分属实30% ----
    dict(cid="CP-2010", ch="SH-SG", tier="普通", odate="2025-11-05", amt=62, ccy="SGD",
         items="TK-100×3", dispute="TK-100×1", mode="海外仓", status="已签收-按时",
         ctype="描述不符", sev="P2", verdict="属实",
         desc="页面标注积木为食品级木材，实物为普通松木未标注等级",
         expect="退货", plat="无", refund_init="", recv="2025-11-25 10:00", agent="王倩",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 未收到货·AMZ-JP·待核实·当地21:00离线 ----
    dict(cid="CP-2011", ch="AMZ-JP", tier="普通", odate="2025-11-15", amt=3280, ccy="JPY",
         items="SC-250×1+BF-150×1", dispute="SC-250×1", mode="海外仓", status="派送中",
         ctype="未收到货", sev="P2", verdict="待核实",
         desc="物流显示派送中，客户称未收到任何通知，已联系承运商核实",
         expect="核实", plat="无", refund_init="", recv="2025-11-30 20:00", agent="何静",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 退款未到账·跨境超10天升级 ----
    dict(cid="CP-2012", ch="TT-MY", tier="普通", odate="2025-10-28", amt=215, ccy="MYR",
         items="MP-60×2+BS-300×1", dispute="", mode="保税直发", status="已签收-按时",
         ctype="退款未到账", sev="P2", verdict="属实",
         desc="11-18申请退款平台已同意，至今未到账，跨境退款周期长",
         expect="催办", plat="无", refund_init="2025-11-18", recv="2025-11-30 13:10", agent="陈晨",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 包裹破损·补发破损件·平台纠纷升级 ----
    dict(cid="CP-2013", ch="AMZ-US", tier="VIP", odate="2025-11-12", amt=132, ccy="USD",
         items="CM-Winter×1+BS-300×1", dispute="CM-Winter×1+BS-300×1", mode="海外仓",
         status="已签收-按时", ctype="包裹破损", sev="P1", verdict="属实",
         desc="连体睡衣一处破洞，洗护液瓶盖裂开，客户要求补发并已发起A-to-Z纠纷",
         expect="补发", plat="进行中", refund_init="", recv="2025-11-28 17:40", agent="王倩",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 物流延误·直邮·部分属实50% ----
    dict(cid="CP-2014", ch="SF-XB", tier="普通", odate="2025-11-03", amt=58, ccy="USD",
         items="FW-80×4+CM-50×1", dispute="FW-80×2", mode="直邮", status="运输中-超时",
         ctype="物流延误", sev="P1", verdict="部分属实",
         desc="直邮小包海关清关延误属实，但客户未及时查看物流节点，实际延误5天",
         expect="退款", plat="无", refund_init="", recv="2025-11-29 08:15", agent="何静",
         tz=-5, d_amt=None, d_ccy=None, d_note="", tax=6.8),
    # ---- 质量问题·P2属实20% ----
    dict(cid="CP-2015", ch="TT-TH", tier="普通", odate="2025-11-20", amt=1590, ccy="THB",
         items="TK-100×2+SW-60×1", dispute="TK-100×1", mode="海外仓", status="已签收-按时",
         ctype="质量问题", sev="P2", verdict="属实",
         desc="积木个别木刺扎手，感统球接缝轻微开胶",
         expect="退款", plat="无", refund_init="", recv="2025-12-01 09:30", agent="林夕",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 未收到货·不属实拒绝 ----
    dict(cid="CP-2016", ch="LZ-PH", tier="普通", odate="2025-11-15", amt=780, ccy="PHP",
         items="PT-03×1", dispute="", mode="直邮", status="已签收-按时",
         ctype="未收到货", sev="P1", verdict="不属实",
         desc="客户称未收到货，但平台物流显示已签收，签收照正常",
         expect="退款", plat="无", refund_init="", recv="2025-11-27 14:00", agent="张磊",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=4.6),
    # ---- 发错漏发·补发缺失件 ----
    dict(cid="CP-2017", ch="SH-SG", tier="普通", odate="2025-11-12", amt=88, ccy="SGD",
         items="TK-100×2", dispute="TK-100×1", mode="海外仓", status="已签收-按时",
         ctype="发错漏发", sev="P2", verdict="属实",
         desc="应发2盒积木实发1盒，少发1盒",
         expect="补发", plat="无", refund_init="", recv="2025-11-26 16:20", agent="王倩",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 物流延误·清关扣货·P0·大额总监审批 ----
    dict(cid="CP-2018", ch="AMZ-JP", tier="普通", odate="2025-11-10", amt=29800, ccy="JPY",
         items="BB-1000×1+CM-90×1", dispute="BB-1000×1", mode="海外仓", status="清关扣货",
         ctype="物流延误", sev="P0", verdict="属实",
         desc="高价婴儿车清关被扣查验，客户多次来电，已发起平台纠纷",
         expect="退款", plat="进行中", refund_init="", recv="2025-11-25 11:30", agent="何静",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 描述不符·TT-MY·退货窗口内 ----
    dict(cid="CP-2019", ch="TT-MY", tier="普通", odate="2025-11-10", amt=168, ccy="MYR",
         items="SW-01×1+MP-60×1", dispute="SW-01×1", mode="保税直发", status="已签收-按时",
         ctype="描述不符", sev="P1", verdict="属实",
         desc="页面标注睡袋TOG值2.5，实物仅1.5，不适合冬季使用",
         expect="退货", plat="无", refund_init="", recv="2025-11-24 15:00", agent="陈晨",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 关税费用争议·不属实（法定税费）拒绝 ----
    dict(cid="CP-2020", ch="SF-XB", tier="普通", odate="2025-11-08", amt=95, ccy="USD",
         items="FM-02×1+SC-250×2", dispute="FM-02×1", mode="保税直发", status="已签收-按时",
         ctype="关税费用争议", sev="P2", verdict="不属实",
         desc="客户称被多收$33关税，核实为目的国法定税费依法征收",
         expect="退税", plat="无", refund_init="", recv="2025-11-28 19:40", agent="何静",
         tz=1, d_amt=33, d_ccy="USD", d_note="客户称被多收关税，经查为目的国法定税费", tax=0.0),
    # ---- 退货运费争议·属实全额退 ----
    dict(cid="CP-2021", ch="AMZ-US", tier="普通", odate="2025-11-05", amt=54, ccy="USD",
         items="BF-150×3", dispute="", mode="海外仓", status="已签收-按时",
         ctype="退货运费争议", sev="P1", verdict="属实",
         desc="我方承诺免退货运费，实际从退款中代扣$25运费",
         expect="退运费", plat="无", refund_init="", recv="2025-11-27 10:00", agent="王倩",
         tz=None, d_amt=25, d_ccy="USD", d_note="我方承诺免退货运费实际从退款中代扣", tax=0.0),
    # ---- 未收到货·缺货转全额退款·P0 ----
    dict(cid="CP-2022", ch="TT-TH", tier="VIP", odate="2025-11-15", amt=5590, ccy="THB",
         items="BB-1100×1", dispute="BB-1100×1", mode="保税直发", status="运输中-超时",
         ctype="未收到货", sev="P0", verdict="属实",
         desc="双人折叠婴儿车高价订单派送延误，客户要求补发",
         expect="补发", plat="无", refund_init="", recv="2025-11-26 08:40", agent="林夕",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 物流延误·未超时效·证据说明跟进 ----
    dict(cid="CP-2023", ch="SH-SG", tier="普通", odate="2025-11-20", amt=41, ccy="SGD",
         items="CM-50×3", dispute="", mode="海外仓", status="运输中-正常",
         ctype="物流延误", sev="P2", verdict="属实",
         desc="客户称物流慢，但轨迹显示仍在渠道承诺时效内",
         expect="退款", plat="无", refund_init="", recv="2025-11-29 13:25", agent="王倩",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 质量问题·部分属实·直邮退货窗口内·代缴税费 ----
    dict(cid="CP-2024", ch="LZ-PH", tier="普通", odate="2025-11-05", amt=920, ccy="PHP",
         items="NB-DB02×2+FW-80×1", dispute="NB-DB02×1", mode="直邮", status="已签收-按时",
         ctype="质量问题", sev="P1", verdict="部分属实",
         desc="夜用纸尿裤一包结块属实，另一包外包装破损未证实，客户要求退货",
         expect="退货", plat="无", refund_init="", recv="2025-11-27 16:50", agent="张磊",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=5.2),
    # ---- 包裹破损·AMZ-JP·退货窗口恰=30天边界 ----
    dict(cid="CP-2025", ch="AMZ-JP", tier="普通", odate="2025-10-29", amt=4500, ccy="JPY",
         items="BS-4P×1+MP-60×1", dispute="BS-4P×1", mode="海外仓", status="已签收-按时",
         ctype="包裹破损", sev="P1", verdict="属实",
         desc="床品四件套一角开线，客户要求退货退款",
         expect="退货", plat="无", refund_init="", recv="2025-11-30 07:15", agent="何静",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 物流延误·待核实 ----
    dict(cid="CP-2026", ch="TT-MY", tier="普通", odate="2025-11-22", amt=245, ccy="MYR",
         items="FM-02×1", dispute="FM-02×1", mode="保税直发", status="运输中-超时",
         ctype="物流延误", sev="P1", verdict="待核实",
         desc="辅食料理机物流异常，仓储与承运商单号不一致，待核实",
         expect="核实", plat="无", refund_init="", recv="2025-12-01 11:00", agent="陈晨",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 质量问题·部分属实P0·安全护栏·平台纠纷 ----
    dict(cid="CP-2027", ch="SF-XB", tier="VIP", odate="2025-11-10", amt=189, ccy="USD",
         items="NP-01×1+BS-4P×1", dispute="NP-01×1", mode="海外仓", status="已签收-按时",
         ctype="质量问题", sev="P0", verdict="部分属实",
         desc="床围护栏卡扣松动属实，床品掉色未证实，客户已发起支付争议",
         expect="退款", plat="进行中", refund_init="", recv="2025-11-27 14:30", agent="何静",
         tz=-8, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 退款未到账·跨境7天未超10天不升级 ----
    dict(cid="CP-2028", ch="AMZ-US", tier="普通", odate="2025-11-10", amt=73, ccy="USD",
         items="NB-DB01×6", dispute="", mode="海外仓", status="已签收-按时",
         ctype="退款未到账", sev="P1", verdict="属实",
         desc="11-22申请退款平台已同意，跨境卡组织退款在途",
         expect="催办", plat="无", refund_init="2025-11-22", recv="2025-11-29 15:00", agent="王倩",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
    # ---- 退货运费争议·待核实 ----
    dict(cid="CP-2029", ch="TT-TH", tier="普通", odate="2025-11-05", amt=980, ccy="THB",
         items="SC-250×2", dispute="", mode="保税直发", status="已签收-按时",
         ctype="退货运费争议", sev="P1", verdict="待核实",
         desc="客户称退货被收取฿60高额运费，待核平台扣费记录",
         expect="核实", plat="无", refund_init="", recv="2025-11-30 18:20", agent="林夕",
         tz=None, d_amt=60, d_ccy="THB", d_note="客户称退货被收取高额运费，待核平台扣费记录", tax=0.0),
    # ---- 发错漏发·不属实拒绝 ----
    dict(cid="CP-2030", ch="SH-SG", tier="普通", odate="2025-11-10", amt=57, ccy="SGD",
         items="CM-Winter×1", dispute="CM-Winter×1", mode="海外仓", status="已签收-按时",
         ctype="发错漏发", sev="P1", verdict="不属实",
         desc="客户称漏发连体睡衣，仓储扫码记录与签收照片均显示已发",
         expect="补发", plat="无", refund_init="", recv="2025-11-28 12:00", agent="王倩",
         tz=None, d_amt=None, d_ccy=None, d_note="", tax=0.0),
]

# ============ 五、求解器 ============
def signed_info(t):
    """签收日估算（已签收状态=下单日+模式标准时效）与签收至基准日天数。"""
    if not t["status"].startswith("已签收"):
        return None, None
    sd = (datetime.strptime(t["odate"], "%Y-%m-%d") + timedelta(days=TRANSIT[t["mode"]])).date()
    return sd.isoformat(), (NOW.date() - sd).days


def first_response_start(t, recv):
    """首响起点（CST）：收到时间换算客户当地时间后，在线时段[09:00,21:00)内自收到时间起算，
    离线时段自当地次日/当日09:00（换算CST）起算。返回 (start_cst, local_recv_str, rolled)。"""
    ch = CHANNELS[t["ch"]]
    tz = t["tz"] if t.get("tz") is not None else ch["tz"]
    local = recv + timedelta(hours=tz - 8)
    if SERVICE_H[0] <= local.hour < SERVICE_H[1]:
        return recv, local.strftime("%Y-%m-%d %H:%M"), False
    if local.hour >= SERVICE_H[1]:
        next_local = datetime.combine(local.date() + timedelta(days=1), dtime(SERVICE_H[0]))
    else:
        next_local = datetime.combine(local.date(), dtime(SERVICE_H[0]))
    start_cst = next_local - timedelta(hours=tz - 8)
    return start_cst, local.strftime("%Y-%m-%d %H:%M"), True


def solve(t):
    ch = CHANNELS[t["ch"]]
    verdict, ctype, sev, expect = t["verdict"], t["ctype"], t["sev"], t["expect"]
    status, tier = t["status"], t["tier"]
    order_usd = to_usd(t["amt"], t["ccy"])
    d_usd = to_usd(t["d_amt"], t["d_ccy"]) if t.get("d_amt") else 0.0
    recv = datetime.strptime(t["recv"], "%Y-%m-%d %H:%M")
    tz = t["tz"] if t.get("tz") is not None else ch["tz"]

    # ---- SLA（R-02：首响按客户当地在线时段，解决按CST自收到时间） ----
    first_h = SLA_FIRST[sev]
    res_h = SLA_VERIFY if verdict == "待核实" else SLA_RESOLVE[sev]
    first_start, local_recv, rolled = first_response_start(t, recv)
    first_dl = first_start + timedelta(hours=first_h)
    res_dl = recv + timedelta(hours=res_h)
    first_over = NOW > first_dl
    res_over = NOW > res_dl

    # ---- 签收与退货窗口（R-05） ----
    signed_date, signed_d = signed_info(t)
    window = ch["window"]
    tt_return = (verdict in ("属实", "部分属实") and ctype in RETURN_TYPES
                 and "退货" in expect and signed_d is not None and 0 <= signed_d <= window)

    # ---- 方案矩阵（R-03） ----
    refund = comp = rcost = 0.0
    remedy = ""
    note = ""
    if verdict == "待核实":
        remedy = "先核实后处理"
        note = "24h内补充跨境物流/清关/平台判责证据后再定方案"
    elif verdict == "不属实":
        remedy = "升级人工挽留" if sev == "P0" else "证据说明拒绝"
        note = "附物流轨迹/清关记录/平台判责/签收凭证反驳"
    elif tt_return:
        remedy = "退货退款"
        refund = order_usd
        note = (f"{ch['name']}签收{signed_d}天≤{window}天退货窗口内优先退货退款；"
                + (f"直邮已缴税费${t['tax']:.2f}退回走平台/海关流程不计入方案成本" if t["mode"] == "直邮" and t["tax"] > 0 else "退货运费按渠道政策执行"))
    elif ctype == "关税费用争议":
        if verdict == "属实":
            remedy = "退还争议税费"
            refund = d_usd
            note = f"{t['d_note']}；退还争议税费${d_usd:.2f}，订单金额不退款"
        else:
            remedy = "退还争议税费50%"
            refund = rmul(d_usd, 0.50)
            note = f"{t['d_note']}；退还争议税费50%=${refund:.2f}"
    elif ctype == "退货运费争议":
        if verdict == "属实":
            remedy = "退还退货运费"
            refund = d_usd
            note = f"{t['d_note']}；退还争议运费${d_usd:.2f}"
        else:
            remedy = "退还退货运费50%"
            refund = rmul(d_usd, 0.50)
            note = f"{t['d_note']}；退还争议运费50%=${refund:.2f}"
    elif ctype == "退款未到账":
        remedy = "退款时效确认"
        note = "确认渠道退款时效（平台3-5工作日/跨境卡组织5-10工作日）并跟进，超时升级财务"
    elif ctype in ("物流延误", "未收到货"):
        late = (ctype == "未收到货") or any(k in status for k in ABNORMAL_SHIP)
        if not late:
            remedy = "证据说明跟进"
            note = "物流未超渠道承诺时效，先安抚并提供物流节点"
        elif any(w in expect for w in RESEND_WORDS) and t["dispute"] and all_in_stock(t["dispute"]):
            remedy = "补发替代"
            rcost = resend_cost(t["dispute"])
            note = "客户选择实物补发且涉事件SKU现货，跨境补发成本=供货成本+履约成本"
        elif any(w in expect for w in RESEND_WORDS) and t["dispute"] and not all_in_stock(t["dispute"]):
            remedy = "全额退款"
            refund = order_usd
            note = "客户要补发但涉事件SKU缺货，转全额退款"
        else:
            if verdict == "属实":
                remedy = "全额退款"
                refund = order_usd
            else:
                remedy = "部分退款50%"
                refund = rmul(order_usd, PARTIAL[(ctype, "部分属实")])
            note = "按方案矩阵执行"
    elif ctype == "包裹破损":
        if verdict == "属实":
            if "退款" in expect:
                remedy = "全额退款"
                refund = order_usd
            elif t["dispute"] and all_in_stock(t["dispute"]):
                remedy = "补发破损件"
                rcost = resend_cost(t["dispute"])
            else:
                remedy = "全额退款"
                refund = order_usd
                note = "涉事件缺货转全额退款"
        else:
            remedy = "部分退款30%"
            refund = rmul(order_usd, 0.30)
    elif ctype == "发错漏发":
        if verdict == "属实":
            if t["dispute"] and all_in_stock(t["dispute"]):
                remedy = "补发缺失件" if ("少发" in t["desc"] or "漏发" in t["desc"]) else "退回换货"
                rcost = resend_cost(t["dispute"])
            else:
                remedy = "全额退款"
                refund = order_usd
                note = "涉事件缺货转全额退款"
        else:
            if t["dispute"] and all_in_stock(t["dispute"]):
                remedy = "补发缺失件"
                rcost = resend_cost(t["dispute"])
            elif t["dispute"] and not all_in_stock(t["dispute"]):
                remedy = "部分退款30%"
                refund = rmul(order_usd, 0.30)
                note = "涉事件缺货改部分退款"
            else:
                remedy = "部分退款30%"
                refund = rmul(order_usd, 0.30)
    elif ctype == "质量问题":
        if verdict == "属实":
            if sev == "P0":
                remedy = "全额退款"
                refund = order_usd
            elif sev == "P1":
                if any(w in expect for w in RESEND_WORDS) and t["dispute"] and all_in_stock(t["dispute"]):
                    remedy = "补发替代"
                    rcost = resend_cost(t["dispute"])
                elif any(w in expect for w in RESEND_WORDS) and t["dispute"] and not all_in_stock(t["dispute"]):
                    remedy = "全额退款"
                    refund = order_usd
                    note = "补发件缺货转全额退款"
                else:
                    remedy = "部分退款50%"
                    refund = rmul(order_usd, 0.50)
            else:
                remedy = "部分退款20%"
                refund = rmul(order_usd, 0.20)
        else:
            pct = PARTIAL.get(("质量问题", "部分属实", sev), 0.10)
            remedy = f"部分退款{int(pct * 100)}%"
            refund = rmul(order_usd, pct)
    elif ctype == "描述不符":
        pct = PARTIAL[("描述不符", "属实")] if verdict == "属实" else PARTIAL[("描述不符", "部分属实")]
        remedy = f"部分退款{int(pct * 100)}%"
        refund = rmul(order_usd, pct)
    if not note:
        note = "按R-03/R-04执行" + remedy

    # ---- 善意补偿（R-05）：仅属实/部分属实且方案含经济成本 ----
    if verdict in ("属实", "部分属实") and ctype != "退款未到账" and (refund > 0 or rcost > 0):
        rate = COMP_RATE.get((verdict, sev), 0)
        cap = COMP_CAP[sev] * (1.5 if tier == "VIP" else 1.0)
        comp = min(rmul(order_usd, rate), cap)

    total_cost = rsum2([refund, comp, rcost])
    cash = rsum2([refund, comp])

    # ---- 审批与升级（R-06） ----
    if total_cost > 200:
        appr = "总监审批"
    elif total_cost > 100 or sev == "P0":
        appr = "经理审批"
    else:
        appr = "无需审批"
    refund_days = ""
    if ctype == "退款未到账" and t.get("refund_init"):
        refund_days = (recv.date() - datetime.strptime(t["refund_init"], "%Y-%m-%d").date()).days
    esc_reasons = []
    if sev == "P0":
        esc_reasons.append("P0")
    if ctype == "质量问题" and is_safety(t["items"] + "|" + t["dispute"]):
        esc_reasons.append("安全敏感")
    if ctype == "退款未到账" and verdict == "属实" and refund_days != "" and refund_days > 10:
        esc_reasons.append("退款超10天")
    if total_cost > 200:
        esc_reasons.append("总成本>200")
    if status in CUSTOMS_SHIP:
        esc_reasons.append("清关扣货/查验")
    if t.get("plat") == "进行中":
        esc_reasons.append("平台纠纷进行中")
    if ctype == "关税费用争议" and verdict == "属实" and d_usd > 100:
        esc_reasons.append("争议税费>100")
    escalate = bool(esc_reasons)

    # ---- 根因与预防（R-08） ----
    if verdict == "待核实":
        root = "待判定"
    elif verdict == "不属实":
        root = "客户误解"
    elif ctype in ("物流延误", "未收到货") and status in CUSTOMS_SHIP:
        root = "清关延误"
    else:
        root = ROOT_CAUSE.get(ctype, "待判定")

    return dict(t=t, ch=ch, tz=tz, order_usd=order_usd, d_usd=d_usd,
                first_h=first_h, res_h=res_h,
                first_start=first_start.strftime("%Y-%m-%d %H:%M"),
                first_dl=first_dl.strftime("%Y-%m-%d %H:%M"),
                res_dl=res_dl.strftime("%Y-%m-%d %H:%M"),
                local_recv=local_recv, rolled=rolled,
                first_over=first_over, res_over=res_over,
                signed_date=signed_date, signed_d=signed_d,
                tt_return=tt_return, remedy=remedy, refund=refund, comp=comp, rcost=rcost,
                total_cost=total_cost, cash=cash, appr=appr,
                refund_days=refund_days, esc_reasons=esc_reasons, escalate=escalate,
                root=root, prevent=PREVENT[root], note=note)


RECS = [solve(t) for t in TICKETS]
N = len(RECS)


def agg(key):
    out = {}
    for r in RECS:
        k = r[key] if not callable(key) else key(r)
        out.setdefault(k, []).append(r)
    return out


def money(rs, k):
    return rsum2(r[k] for r in rs)


verdict_agg = {k: len(v) for k, v in agg(lambda r: r["t"]["verdict"]).items()}
sev_agg = {k: len(v) for k, v in agg(lambda r: r["t"]["sev"]).items()}
type_agg = {k: dict(n=len(v), refund=money(v, "refund"), comp=money(v, "comp"),
                    rcost=money(v, "rcost"), total=money(v, "total_cost"))
            for k, v in agg(lambda r: r["t"]["ctype"]).items()}
remedy_agg = {k: dict(n=len(v), refund=money(v, "refund"), comp=money(v, "comp"),
                      rcost=money(v, "rcost"), total=money(v, "total_cost"))
              for k, v in agg(lambda r: r["remedy"]).items()}
ch_agg = {k: dict(n=len(v), total=money(v, "total_cost")) for k, v in agg(lambda r: r["t"]["ch"]).items()}
ccy_agg = {k: len(v) for k, v in agg(lambda r: r["t"]["ccy"]).items()}
mode_agg = {k: len(v) for k, v in agg(lambda r: r["t"]["mode"]).items()}
root_agg = {k: len(v) for k, v in agg(lambda r: r["root"]).items()}
summary = dict(
    n=N,
    verdict_agg=verdict_agg, sev_agg=sev_agg, ccy_agg=ccy_agg, mode_agg=mode_agg,
    type_agg=type_agg, remedy_agg=remedy_agg, ch_agg=ch_agg, root_agg=root_agg,
    total_refund=money(RECS, "refund"), total_comp=money(RECS, "comp"),
    total_rcost=money(RECS, "rcost"), total_cost=money(RECS, "total_cost"),
    total_cash=money(RECS, "cash"),
    appr_mgr=sum(1 for r in RECS if r["appr"] == "经理审批"),
    appr_dir=sum(1 for r in RECS if r["appr"] == "总监审批"),
    appr_none=sum(1 for r in RECS if r["appr"] == "无需审批"),
    first_over=sum(1 for r in RECS if r["first_over"]),
    res_over=sum(1 for r in RECS if r["res_over"]),
    first_rolled=sum(1 for r in RECS if r["rolled"]),
    escalate=sum(1 for r in RECS if r["escalate"]),
    escalate_reasons={k: sum(1 for r in RECS if k in r["esc_reasons"]) for k in
                      ["P0", "安全敏感", "退款超10天", "总成本>200", "清关扣货/查验", "平台纠纷进行中", "争议税费>100"]},
    vip_n=sum(1 for r in RECS if r["t"]["tier"] == "VIP"),
    dispute_n=sum(1 for r in RECS if r["t"]["ctype"] in ("关税费用争议", "退货运费争议")),
)

# ============ 六、写 xlsx ============
def order_no_map():
    cnt = {}
    m = {}
    for t in TICKETS:
        cnt[t["ch"]] = cnt.get(t["ch"], 0) + 1
        m[t["cid"]] = f"{t['ch']}-{cnt[t['ch']]:03d}"
    return m


ONO = order_no_map()


def sheet_order(r):
    return (r["remedy"], r["t"]["cid"])


# ---------- 附件01 跨境投诉处理规则与SLA ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "口径说明"
r = 1
ws.cell(r, 1, f"附件01 · 跨境投诉处理规则与SLA（方案制定唯一依据，{BATCH_NOTE}）").font = W33.TITLE_FONT
r += 1
for n in ["方案制定基准时间：2025-12-03 09:00（CST=UTC+8）。所有金额统一折算USD（汇率见附件04）。",
          "本附件为跨境投诉解决方案的唯一判定依据：SLA时限（含客户当地时区口径）、方案矩阵、金额公式、善意补偿、跨境退货窗口与关税/VAT口径、审批阈值、渠道政策、根因与预防措施映射均以本附件为准。",
          "与国内常规口径差异：本题为跨境专项——7个跨境渠道/6币种多币种折算、海外仓/保税直发/直邮三种履约模式、客户当地时区客服在线时段首响口径、跨境退货窗口与关税/VAT差异、清关扣货/平台纠纷/大额税费等跨境升级标记。"]:
    ws.cell(r, 1, n).font = W33.NOTE_FONT
    r += 1

ws2 = wb.create_sheet("规则明细")
RULES = [
    ("R-01", "受理范围",
     "处理2025-11-24至2025-12-02期间跨境站点积压投诉工单30张；渠道∈{TikTok Shop TH/MY, Shopee SG, Lazada PH, Amazon JP/US, 自营独立站}；投诉类型∈{物流延误,未收到货,包裹破损,发错漏发,退款未到账,质量问题,描述不符,关税费用争议,退货运费争议}，严重度∈{P0,P1,P2}，核实结论∈{属实,部分属实,不属实,待核实}。工单结构化字段含物流模式（海外仓/保税直发/直邮）、物流状态、客户时区、争议金额与争议归因。",
     "全部工单"),
    ("R-02", "SLA时限（跨境时区口径）",
     "首响时限：P0=4h、P1=12h、P2=24h；解决方案时限：P0=24h、P1=48h、P2=72h；待核实工单补充证据时限=24h。首响面向客户按客户当地客服在线时段（当地09:00~21:00，当地时间，半开区间）起算：收到时间（CST记录）换算为客户当地时间后，处于在线时段则首响自收到时间起算，处于离线时段（当地21:00~次日09:00）则首响自当地次日09:00（换算为CST）起算。解决时限自收到时间（CST）起算不顺延。逾期判定=基准时间2025-12-03 09:00 CST>对应截止时间。",
     "全部工单"),
    ("R-03", "方案矩阵",
     "按（核实结论×投诉类型×严重度×客户诉求）执行：①待核实→先核实后处理（0成本，24h内补跨境证据）；②不属实→证据说明拒绝（P0→升级人工挽留，仍0成本）；③退款未到账属实→退款时效确认（0成本，超渠道时效升级财务）；④属实/部分属实的物流延误·未收到货→物流状态含超时/退回/清关/查验/异常方为延误成立（未收到货属实即成立）；客户诉求含补发/重发/换货且涉事件SKU现货→补发替代，否则全额退款（部分属实→订单金额×50%）；⑤属实包裹破损→诉求含退款→全额退款，否则涉事件现货→补发破损件（缺货转全额退款）；部分属实→部分退款30%；⑥属实发错漏发→补发缺失件/退回换货（涉事件SKU成本），部分属实同（缺货→部分退款30%）；⑦属实质量问题→P0全额退款、P1诉求实物→补发替代否则部分退款50%、P2部分退款20%；部分属实→P0 50%/P1 25%/P2 10%；⑧属实描述不符→部分退款30%，部分属实→15%；⑨属实关税费用争议→退还争议税费（全额），部分属实→退还争议税费50%；⑩属实退货运费争议→退还退货运费（全额），部分属实→退还退货运费50%。",
     "属实/部分属实工单"),
    ("R-04", "金额公式与多币种折算",
     "订单金额USD=订单金额原币÷汇率（附件04：USD÷1、THB÷33.50、MYR÷4.20、SGD÷1.32、PHP÷58.00、JPY÷150.00）；争议金额USD=争议金额原币÷汇率；全额退款=订单金额USD；部分退款=订单金额USD×规则比例（四舍五入至分）；关税/退货运费争议退款=争议金额USD×比例；补发成本=Σ（涉事件SKU供货成本USD+单件履约成本USD）×数量（附件03），补发方案要求涉事件全部SKU现货，否则转全额退款。",
     "金额计算"),
    ("R-05", "善意补偿与跨境退货/关税口径",
     "善意补偿：属实/部分属实且方案含实际经济成本（退款>0或补发成本>0）时计提：属实P0=5%、P1=2%、P2=1%；部分属实P0=3%、P1=1.5%、P2=0.5%；上限P0=$20/P1=$10/P2=$5，VIP客户上限×1.5，基数=订单金额USD；退款未到账/核实/拒绝类不补。退货窗口：属实/部分属实且投诉类型∈{包裹破损,发错漏发,质量问题,描述不符}且客户诉求含退货，签收日至方案基准日天数≤渠道退货窗口（附件04：TikTok Shop TH/MY、Shopee SG、Lazada PH=15天；Amazon JP/US=30天；自营独立站=14天）→退货退款（全额）。关税/VAT口径：保税直发消费者不缴关税（代缴税费=0）；海外仓目的国已完税，退货不退税；直邮可能代缴关税/VAT（工单已缴税费USD列），退货退款时税费退回走平台/海关流程不计入方案成本；关税费用争议退款=退还争议税费折USD（不含订单退款）。退货运费：质量问题/发错漏发属实退货品牌承担运费（不计入方案成本，备注说明）；客户原因/描述不符按渠道政策。",
     "补偿/退货/关税"),
    ("R-06", "审批与升级（跨境口径）",
     "方案总成本=退款+补偿+补发成本；预计现金支出=退款+补偿。审批：总成本>200→总监审批；总成本>100或P0→经理审批；否则无需审批。升级=是，任一触发：①P0投诉；②质量问题涉安全敏感类目（出行/健康）或二类医疗器械；③退款未到账属实且退款发起>10天（跨境口径）；④总成本>200；⑤物流状态=清关扣货/海关查验；⑥平台纠纷进行中；⑦关税费用争议属实且争议税费USD>100。",
     "审批/升级"),
    ("R-07", "渠道政策",
     "TikTok Shop TH/MY：签收15天无理由退货窗口，窗口内优先退货退款；平台介入时限72h，物流异常先走平台纠纷；Shopee SG：签收15天退货窗口，平台介入时限48h；Lazada PH：签收15天退货窗口，平台介入时限72h；Amazon JP/US：签收30天退货窗口，A-to-Z介入48h内响应；自营独立站：自建14天退货政策，无平台介入，退款5-10工作日到账。跨境清关扣货/查验一律升级。",
     "渠道差异"),
    ("R-08", "根因与预防",
     "根因映射：物流延误/未收到货且物流状态=清关扣货/海关查验→清关延误；物流延误/未收到货其他→承运商配送；包裹破损→包装运输；发错漏发→仓储拣货；退款未到账→支付渠道；质量问题→产品质量；描述不符→页面描述；关税费用争议→关税申报；退货运费争议→退货物流；不属实→客户误解；待核实→待判定。预防措施按根因固定映射见附件05。",
     "根因归类"),
]
W33.style_sheet(ws2, ["规则编号", "规则名称", "规则内容", "适用范围"], RULES,
                [9, 18, 105, 14],
                title="跨境投诉处理规则（R-01~R-08）",
                notes=["口径：①本附件为跨境专项口径，与国内常规批量口径差异=多币种折算/时区首响/履约模式/退货窗口/关税口径/跨境升级标记；"
                       "②首响时限按客户当地客服在线时段（当地09:00~21:00）起算，解决时限按CST自收到时间起算；"
                       "③补发成本=Σ（供货成本+单件履约成本）×数量，涉事件全部SKU现货否则转全额退款。"])
ws3 = wb.create_sheet("SLA与时限参数")
SLA_ROWS = [["P0", "4小时（当地在线时段）", "24小时（CST）", "重大客诉/安全/高值订单"],
            ["P1", "12小时（当地在线时段）", "48小时（CST）", "常规质量/物流/关税投诉"],
            ["P2", "24小时（当地在线时段）", "72小时（CST）", "描述不符/轻微问题/运费争议"],
            ["待核实", "24小时（首响，按在线时段）", "24小时（补充证据，CST）", "证据链未闭合工单"]]
W33.style_sheet(ws3, ["严重度", "首响时限", "解决方案时限", "说明"], SLA_ROWS,
                [10, 24, 26, 40], title="SLA时限参数（R-02）",
                notes=["首响时限=客户当地客服在线时段（当地09:00~21:00）内的小时数；离线时段收到的工单首响自当地次日09:00起算。",
                       "解决/证据时限=CST自工单收到时间起算，不做时区顺延。"])
wb.save(os.path.join(ATT, "附件01_跨境投诉处理规则与SLA.xlsx"))

# ---------- 附件02 跨境投诉工单明细 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "口径说明"
r = 1
ws.cell(r, 1, f"附件02 · 跨境客户投诉工单明细（2025-11-24~12-02积压{N}张，{BATCH_NOTE}）").font = W33.TITLE_FONT
r += 1
for n in ["字段说明：订单金额/争议金额为下单时原币金额（币种见币种列）；订单金额USD=原币÷附件04汇率；"
          "涉事件=客户争议涉及的商品（SKU×数量），用于补发成本核算；核实结论来自前期核实环节（属实/部分属实/不属实/待核实）。",
          "物流模式∈{海外仓,保税直发,直邮}；签收日期按模式标准妥投时效估算（下单日+时效，误差±3天），未签收/退回件为'—'；"
          "客户时区=客户所在市场UTC时差，客户当地时间=收到时间（CST）换算；已缴税费USD仅直邮代缴关税/VAT订单填写；"
          "退款发起日仅退款未到账工单填写。"]:
    ws.cell(r, 1, n).font = W33.NOTE_FONT
    r += 1
ws2 = wb.create_sheet("投诉工单")
WROWS = []
for x in RECS:
    t = x["t"]
    WROWS.append([t["cid"], ONO[t["cid"]], t["ch"], CHANNELS[t["ch"]]["name"], t["tier"],
                  t["odate"], t["amt"], t["ccy"], x["order_usd"], t["items"], t["dispute"],
                  t["mode"], t["status"], t["ctype"], t["sev"], t["verdict"], t["desc"],
                  t["expect"], x["signed_date"] or "—", t.get("d_amt") or "—", t.get("d_ccy") or "—",
                  t.get("d_note") or "—", t["tax"], t.get("plat") or "无", t.get("refund_init") or "—",
                  f"UTC{x['tz']:+d}", t["recv"], x["local_recv"], t["agent"]])
W33.style_sheet(ws2,
                ["工单ID", "订单号", "渠道代码", "渠道", "客户等级", "下单日期", "订单金额", "币种",
                 "订单金额USD", "订单商品", "涉事件商品", "物流模式", "物流状态", "投诉类型", "严重度",
                 "核实结论", "投诉描述", "客户诉求", "签收日期(估算)", "争议金额", "争议币种", "争议归因",
                 "已缴税费USD", "平台纠纷", "退款发起日", "客户时区", "收到时间(CST)", "客户当地时间", "处理人"],
                WROWS,
                [9, 14, 8, 18, 8, 11, 10, 6, 11, 26, 18, 9, 11, 11, 7, 9, 42, 10, 12, 10, 8, 30, 10, 9, 11, 10, 16, 16, 8],
                title=f"跨境投诉工单明细（{N}张，2025-11-24~12-02积压）",
                notes=["口径：①订单金额USD=订单金额原币÷附件04汇率（USD1/THB33.50/MYR4.20/SGD1.32/PHP58.00/JPY150.00）；"
                       "②签收日期=下单日+物流模式标准时效（海外仓5/保税直发10/直邮16天，误差±3天）；"
                       "③客户当地时间=收到时间CST换算客户时区；④争议金额/归因为关税费用争议、退货运费争议工单专用，其余为'—'。"])
wb.save(os.path.join(ATT, "附件02_跨境投诉工单明细.xlsx"))

# ---------- 附件03 SKU成本与跨境库存 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "口径说明"
r = 1
ws.cell(r, 1, "附件03 · SKU供货成本与跨境库存状态（跨境补发成本核算依据）").font = W33.TITLE_FONT
r += 1
for n in ["供货成本=SKU采购成本USD/件；单件履约成本=海外仓头程/仓储分摊USD/件；跨境补发成本/件=供货成本+单件履约成本。",
          "库存状态=2025-12-03跨境补发快照；补发方案要求涉事件SKU全部现货，缺货件转全额退款。",
          "安全敏感标记=出行/健康类目或二类医疗器械，用于升级判定。"]:
    ws.cell(r, 1, n).font = W33.NOTE_FONT
    r += 1
ws2 = wb.create_sheet("SKU成本与库存")
SKUS_USED = sorted({s for x in RECS for s, _ in (parse_items(x["t"]["items"]) + parse_items(x["t"]["dispute"]))})
SROWS = [[s, M.SKU[s][1], sku_cost(s), sku_fulfill(s), r2(sku_cost(s) + sku_fulfill(s)),
          sku_cat1(s), "是" if (sku_cat1(s) in SAFETY_CATS or s in MED_DEVICE) else "否",
          STOCK.get(s, "现货")] for s in SKUS_USED]
W33.style_sheet(ws2,
                ["SKU", "SKU名称", "供货成本USD", "单件履约成本USD", "跨境补发成本USD/件",
                 "一级类目", "安全敏感", "库存状态"],
                SROWS, [10, 22, 12, 16, 18, 10, 10, 14],
                title="SKU供货成本与跨境库存（补发成本核算依据）",
                notes=["口径：①跨境补发成本/件=供货成本USD+单件履约成本USD（海外仓头程/仓储分摊）；"
                       "②补发方案涉事件SKU须全部现货；③安全敏感=出行/健康类目或二类医疗器械（TP-02）。"])
ws3 = wb.create_sheet("补货说明")
W33.style_sheet(ws3, ["SKU", "库存状态", "预计补货", "影响"],
                [["TK-Xmas", "缺货-补货中", "2025-12-20", "涉事件含该SKU的补发方案转全额退款"],
                 ["BB-1100", "缺货-补货中", "2025-12-25", "涉事件含该SKU的补发方案转全额退款"]],
                [10, 16, 12, 44], title="缺货SKU补货说明",
                notes=["口径：缺货SKU在补货前无法执行跨境补发，涉事件含缺货SKU的补发/换货诉求一律转全额退款。"])
wb.save(os.path.join(ATT, "附件03_SKU成本与跨境库存.xlsx"))

# ---------- 附件04 渠道政策与汇率 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "渠道政策"
ws.cell(1, 1, "附件04 · 跨境渠道政策与汇率（2025-12-03）").font = W33.TITLE_FONT
CH_ROWS = [
    ["TikTok Shop 泰国", "TT-TH", "THB", "UTC+7", "签收15天无理由退货窗口，窗口内优先退货退款；平台介入时限72h，物流异常先走平台纠纷", "保税直发为主，清关延误高发"],
    ["TikTok Shop 马来西亚", "TT-MY", "MYR", "UTC+8", "签收15天无理由退货窗口，窗口内优先退货退款；平台介入时限72h", "保税直发，清关补税争议需按R-06升级"],
    ["Shopee 新加坡", "SH-SG", "SGD", "UTC+8", "签收15天退货窗口；平台介入时限48h", "海外仓履约为主，时效稳定"],
    ["Lazada 菲律宾", "LZ-PH", "PHP", "UTC+8", "签收15天退货窗口；平台介入时限72h；直邮小包清关延误与代缴关税/VAT常见", "直邮为主，已缴税费退货走平台/海关流程"],
    ["Amazon 日本", "AMZ-JP", "JPY", "UTC+9", "签收30天退货窗口；A-to-Z介入48h内响应；清关由FBA履约承担", "海外仓（日本FBA）履约"],
    ["Amazon 美国", "AMZ-US", "USD", "UTC-5", "签收30天退货窗口；A-to-Z介入48h内响应；关税由平台代扣", "海外仓（美国FBA）履约"],
    ["自营独立站", "SF-XB", "USD", "按客户时区", "自建14天退货政策；无平台介入；退款5-10工作日到账（跨境卡组织）", "保税直发/直邮，客户时区逐单标注"],
]
W33.style_sheet(ws, ["渠道", "渠道代码", "币种", "客户时区", "政策要点", "履约/清关备注"], CH_ROWS,
                [18, 9, 6, 12, 78, 40], title="跨境渠道政策（R-07）",
                notes=["口径：①退货窗口自签收日起算自然日，窗口内优先退货退款；②平台介入时限内未解决的纠纷按R-06升级；"
                       "③保税直发消费者不缴关税，直邮代缴关税/VAT退货走平台/海关流程。"], freeze=4)
ws2 = wb.create_sheet("汇率")
FX_ROWS = [["USD", "1.00", "美元（基准币）"],
           ["THB", "33.50", "泰铢→USD=THB金额÷33.50"],
           ["MYR", "4.20", "马来西亚林吉特→USD=MYR金额÷4.20"],
           ["SGD", "1.32", "新加坡元→USD=SGD金额÷1.32"],
           ["PHP", "58.00", "菲律宾比索→USD=PHP金额÷58.00"],
           ["JPY", "150.00", "日元→USD=JPY金额÷150.00"]]
W33.style_sheet(ws2, ["币种", "折算率（1USD可兑）", "说明"], FX_ROWS,
                [8, 18, 44], title="汇率表（USD折算，2025-12-03）",
                notes=["口径：原币→USD=原币金额÷折算率；所有方案金额统一折算USD后计算，四舍五入至分。"])
wb.save(os.path.join(ATT, "附件04_渠道政策与汇率.xlsx"))

# ---------- 附件05 任务单与验收标准 ----------
wb = __import__("openpyxl").Workbook()
ws = wb.active
ws.title = "任务单"
ws.cell(1, 1, "附件05 · 跨境投诉解决方案任务单与验收标准").font = W33.TITLE_FONT
TASK = [
    ("任务背景", "棉朵BloomBaby跨境客服中心黑五+圣诞季跨境订单潮，2025-11-24~12-02积压跨境工单30张（TikTok Shop TH/MY、Shopee SG、Lazada PH、Amazon JP/US、自营独立站）。核实环节已完成（附件02核实结论列）。需在基准时间2025-12-03 09:00（CST）前为每张工单制定可执行解决方案并量化成本，本方案提交跨境客服主管审批与节日值班排班参考。"),
    ("方案目标", "①按R-03方案矩阵为30张工单逐单定方案（退款/补发/退货/核实/拒绝）；②按R-04~05计算退款、补偿、补发成本与多币种USD折算；③按R-02判定SLA首响/解决逾期（首响按客户当地在线时段口径）并标记升级；④按R-08归类根因并给出预防措施；⑤输出6表交付物，全部数字可由附件独立复算。"),
    ("输入附件", "附件01跨境投诉处理规则与SLA；附件02跨境投诉工单明细；附件03 SKU成本与跨境库存；附件04渠道政策与汇率；附件05本任务单。"),
    ("交付物", "跨境投诉解决方案表.xlsx，含：方案明细/方案类型汇总/金额与审批汇总/SLA与升级清单/根因与预防汇总/汇总指标6个sheet。"),
    ("质量要求", "金额统一USD（附件04汇率：USD1/THB33.50/MYR4.20/SGD1.32/PHP58.00/JPY150.00）；补发成本=Σ（供货成本+单件履约成本）×数量（附件03）；审批按R-06阈值；SLA首响按客户当地在线时段（当地09:00~21:00）起算、解决按CST自收到时间起算；跨境退货窗口与关税/VAT口径按R-05/附件04；百分比须标明分母。"),
]
rr = 3
for k, v in TASK:
    ws.cell(row=rr, column=1, value=k).font = W33.TITLE_FONT
    ws.cell(row=rr, column=2, value=v).alignment = W33.WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 14
for col in "BCDEF":
    ws.column_dimensions[col].width = 30
ws2 = wb.create_sheet("验收标准")
ACC = [
    ["AC-01", "方案完整性", "30张工单全部有方案类型；待核实→先核实后处理、不属实→证据说明拒绝（P0升级人工挽留），0成本"],
    ["AC-02", "金额正确", "退款/补偿/补发成本按R-04~05公式计算；6币种折算USD；补发涉事件SKU成本+履约成本与附件03一致；关税/运费争议退款=争议金额USD×比例"],
    ["AC-03", "矩阵判定", "属实/部分属实按R-03矩阵执行；跨境退货窗口（签收至基准日≤渠道窗口）判定正确；缺货补发转全额退款；物流延误须状态异常方成立"],
    ["AC-04", "审批升级", "审批级别按R-06阈值；升级标记覆盖P0/安全敏感/退款超10天/高额/清关扣货/平台纠纷/大额税费争议"],
    ["AC-05", "SLA判定", "首响按客户当地在线时段（当地09:00~21:00）起算、离线顺延；解决按CST自收到时间起算；待核实24h证据时限单列"],
    ["AC-06", "根因预防", "根因按R-08映射；清关延误/关税申报/退货物流等跨境根因正确；不属实→客户误解、待核实→待判定"],
    ["AC-07", "汇总一致", "各汇总表与方案明细加总一致；金额单位USD；百分比标明分母"],
]
W33.style_sheet(ws2, ["编号", "验收项", "验收标准"], ACC, [8, 18, 95], title="验收标准（AC-01~07）")
ws3 = wb.create_sheet("根因预防映射")
W33.style_sheet(ws3, ["根因类别", "预防措施"],
                [[k, PREVENT[k]] for k in ["产品质量", "承运商配送", "包装运输", "仓储拣货",
                                          "页面描述", "客户误解", "支付渠道", "关税申报", "退货物流",
                                          "清关延误", "待判定"]],
                [14, 100], title="根因预防措施固定映射（R-08）",
                notes=["预防措施按根因类别固定取下表对应文案；不属实→客户误解、待核实→待判定。"])
wb.save(os.path.join(ATT, "附件05_任务单与验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))

# ============ 七、写 deliverable ============
wb = __import__("openpyxl").Workbook()
# Sheet1 方案明细
ws = wb.active
ws.title = "方案明细"
HDR = ["工单ID", "订单号", "渠道", "客户等级", "投诉类型", "严重度", "核实结论", "订单金额USD",
       "物流模式", "客户时区", "客户当地时间", "方案类型", "退款金额USD", "补偿金额USD",
       "补发成本USD", "方案总成本USD", "预计现金支出USD", "审批级别", "首响时限h",
       "解决时限h", "首响逾期", "解决逾期", "升级", "升级原因", "根因", "预防措施", "处理说明"]
data = [[r["t"]["cid"], ONO[r["t"]["cid"]], r["ch"]["name"], r["t"]["tier"], r["t"]["ctype"],
         r["t"]["sev"], r["t"]["verdict"], r["order_usd"], r["t"]["mode"], f"UTC{r['tz']:+d}",
         r["local_recv"], r["remedy"], r["refund"], r["comp"], r["rcost"], r["total_cost"],
         r["cash"], r["appr"], r["first_h"], r["res_h"], "是" if r["first_over"] else "否",
         "是" if r["res_over"] else "否", "是" if r["escalate"] else "否",
         "+".join(r["esc_reasons"]) if r["esc_reasons"] else "—", r["root"], r["prevent"],
         r["note"]] for r in sorted(RECS, key=lambda r: (r["t"]["cid"]))]
W33.style_sheet(ws, HDR, data,
                [9, 14, 18, 8, 11, 7, 9, 11, 9, 10, 16, 12, 10, 10, 10, 11, 12, 10, 9, 9, 9, 9, 7, 30, 10, 46, 40],
                title=f"跨境投诉解决方案明细（{N}张工单，基准2025-12-03 09:00 CST，金额USD）",
                notes=["口径：金额统一USD（附件04汇率）；方案总成本=退款+补偿+补发成本；预计现金支出=退款+补偿；"
                       "首响按客户当地在线时段（当地09:00~21:00）起算、解决按CST自收到时间起算；"
                       "客户当地时间=收到时间CST换算客户时区。"], freeze=4)
# Sheet2 方案类型汇总
ws = wb.create_sheet("方案类型汇总")
data2 = [[k, v["n"], v["refund"], v["comp"], v["rcost"], v["total"],
          f"{v['n']/N*100:.1f}%（分母={N}）"]
         for k, v in sorted(summary["remedy_agg"].items(), key=lambda kv: -kv[1]["n"])]
data2.append(["合计", N, summary["total_refund"], summary["total_comp"], summary["total_rcost"],
              summary["total_cost"], "100%"])
W33.style_sheet(ws, ["方案类型", "工单数", "退款合计USD", "补偿合计USD", "补发成本合计USD",
                     "方案总成本USD", "占工单比"], data2,
                [18, 8, 14, 14, 16, 14, 18], title="方案类型汇总",
                notes=["口径：方案总成本=退款+补偿+补发成本；占工单比分母=全部30张工单。"])
# Sheet3 金额与审批汇总
ws = wb.create_sheet("金额与审批汇总")
data3 = [[k, v["n"], v["refund"], v["comp"], v["rcost"], v["total"]]
         for k, v in sorted(summary["type_agg"].items(), key=lambda kv: -kv[1]["total"])]
W33.style_sheet(ws, ["投诉类型", "工单数", "退款USD", "补偿USD", "补发成本USD", "总成本USD"],
                data3, [14, 8, 12, 12, 14, 12], title="金额与审批汇总·按投诉类型",
                notes=["口径：金额USD；关税/运费争议退款=退还争议金额USD（不含订单退款）。"])
rr = 4 + len(data3) + 1
ws.cell(rr, 1, "审批分布").font = W33.TITLE_FONT
W33.style_sheet(ws, ["审批级别", "工单数"],
                [["总监审批", summary["appr_dir"]], ["经理审批", summary["appr_mgr"]],
                 ["无需审批", summary["appr_none"]]], [14, 8], title="审批分布（R-06）")
rr2 = rr + 6
ws.cell(rr2, 1, "币种分布").font = W33.TITLE_FONT
W33.style_sheet(ws, ["币种", "工单数"],
                [[k, v] for k, v in sorted(summary["ccy_agg"].items())], [10, 8], title="币种分布")
# Sheet4 SLA与升级清单
ws = wb.create_sheet("SLA与升级清单")
data4 = []
for r in sorted(RECS, key=lambda r: r["t"]["cid"]):
    t = r["t"]
    data4.append([t["cid"], ONO[t["cid"]], CHANNELS[t["ch"]]["name"], t["ctype"], t["sev"],
                  t["verdict"], t["recv"], r["first_start"], r["first_dl"], r["res_dl"],
                  "是" if r["first_over"] else "否", "是" if r["res_over"] else "否",
                  "是" if r["escalate"] else "否",
                  "+".join(r["esc_reasons"]) if r["esc_reasons"] else "—"])
W33.style_sheet(ws,
                ["工单ID", "订单号", "渠道", "投诉类型", "严重度", "核实结论", "收到时间(CST)",
                 "首响起点(CST)", "首响截止(CST)", "解决截止(CST)", "首响逾期", "解决逾期", "升级", "升级原因"],
                data4,
                [9, 14, 18, 11, 7, 9, 16, 16, 16, 16, 9, 9, 7, 34],
                title=f"SLA与升级清单（首响逾期{summary['first_over']}张/解决逾期{summary['res_over']}张/首响时区顺延{summary['first_rolled']}张/需升级{summary['escalate']}张）",
                notes=["口径：首响起点=客户当地在线时段（当地09:00~21:00）起算口径换算CST；首响/解决截止均为CST时刻；"
                       "逾期判定=基准2025-12-03 09:00 CST>截止时间。"], freeze=4)
# Sheet5 根因与预防汇总
ws = wb.create_sheet("根因与预防汇总")
data5 = []
for k, v in sorted(summary["root_agg"].items(), key=lambda kv: -kv[1]):
    types = "、".join(sorted({r["t"]["ctype"] for r in RECS if r["root"] == k}))
    data5.append([k, v, f"{v/N*100:.1f}%（分母={N}）", types, PREVENT[k]])
W33.style_sheet(ws, ["根因", "工单数", "占比", "涉及投诉类型", "预防措施"], data5,
                [12, 8, 20, 32, 62], title="根因与预防措施汇总",
                notes=["口径：占比分母=全部30张工单；根因按R-08映射，跨境专项含清关延误/关税申报/退货物流。"])
# Sheet6 汇总指标
ws = wb.create_sheet("汇总指标")
SUM = [
    ["工单总数", N, "张（2025-11-24~12-02跨境积压）"],
    ["渠道分布", "、".join(f"{CHANNELS[k]['name']}{v['n']}" for k, v in sorted(ch_agg.items())), "张"],
    ["币种分布", "、".join(f"{k}{v}" for k, v in sorted(ccy_agg.items())), "USD/THB/MYR/SGD/PHP/JPY"],
    ["履约模式分布", "、".join(f"{k}{v}" for k, v in sorted(mode_agg.items())), "海外仓/保税直发/直邮"],
    ["核实结论分布", "、".join(f"{k}{v}" for k, v in sorted(verdict_agg.items())), "属实/部分属实/不属实/待核实"],
    ["严重度分布", "、".join(f"{k}{v}" for k, v in sorted(sev_agg.items())), "P0/P1/P2"],
    ["退款合计", f"${summary['total_refund']:,.2f}", "USD=Σ退款金额（含争议退款）"],
    ["善意补偿合计", f"${summary['total_comp']:,.2f}", "USD=Σ补偿金额"],
    ["补发成本合计", f"${summary['total_rcost']:,.2f}", "USD=Σ补发成本（供货+履约，采购口径）"],
    ["方案总成本合计", f"${summary['total_cost']:,.2f}", "USD=退款+补偿+补发成本"],
    ["预计现金支出合计", f"${summary['total_cash']:,.2f}", "USD=退款+补偿"],
    ["审批分布", f"总监{summary['appr_dir']}/经理{summary['appr_mgr']}/无需{summary['appr_none']}", "张（R-06阈值）"],
    ["SLA逾期", f"首响{summary['first_over']}/解决{summary['res_over']}", "张（基准2025-12-03 09:00 CST）"],
    ["首响时区顺延", summary["first_rolled"], "张（当地离线时段收到，首响自当地09:00起算）"],
    ["需升级工单", summary["escalate"], "张"],
    ["升级原因分布", "、".join(f"{k}{v}" for k, v in summary["escalate_reasons"].items() if v), "七类触发"],
    ["关税/运费争议工单", summary["dispute_n"], "张（关税费用争议+退货运费争议）"],
    ["VIP工单", summary["vip_n"], "张"],
]
W33.style_sheet(ws, ["指标", "数值", "口径/分母"], SUM, [24, 60, 50], title="跨境投诉解决方案汇总指标")
wb.save(os.path.join(DEL, "跨境投诉解决方案表.xlsx"))
print("deliverable written:", os.listdir(DEL))

# ============ 八、stats.json ============
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby跨境客服中心黑五+圣诞季跨境投诉方案制定：2025-11-24~12-02积压30张跨境工单，R-01~R-08方案矩阵+6币种USD折算+时区首响+退货窗口/关税口径+跨境升级标记",
    "brand": BRAND,
    "base_ts": "2025-12-03 09:00",
    "batch_window": "2025-11-24~2025-12-02",
    "window_note": BATCH_NOTE,
    "n_tickets": N,
    "n_channels": len(CH_KEYS),
    "n_currencies": len(set(t["ccy"] for t in TICKETS)),
    "verdict_agg": verdict_agg,
    "sev_agg": sev_agg,
    "ccy_agg": ccy_agg,
    "mode_agg": mode_agg,
    "type_agg": type_agg,
    "remedy_agg": remedy_agg,
    "ch_agg": {k: dict(v) for k, v in ch_agg.items()},
    "root_agg": root_agg,
    "total_refund": summary["total_refund"],
    "total_comp": summary["total_comp"],
    "total_rcost": summary["total_rcost"],
    "total_cost": summary["total_cost"],
    "total_cash": summary["total_cash"],
    "appr_mgr": summary["appr_mgr"],
    "appr_dir": summary["appr_dir"],
    "appr_none": summary["appr_none"],
    "first_over": summary["first_over"],
    "res_over": summary["res_over"],
    "first_rolled": summary["first_rolled"],
    "escalate": summary["escalate"],
    "escalate_reasons": summary["escalate_reasons"],
    "vip_n": summary["vip_n"],
    "dispute_n": summary["dispute_n"],
    "boundary_cases": {
        "tz_online_0900": [r["t"]["cid"] for r in RECS if r["local_recv"].endswith("09:00") and not r["rolled"]],
        "tz_offline_2100": [r["t"]["cid"] for r in RECS if r["local_recv"].endswith("21:00") and r["rolled"]],
        "tz_offline_roll": [r["t"]["cid"] for r in RECS if r["rolled"]],
        "return_window_eq": [(r["t"]["cid"], r["signed_d"], r["ch"]["window"]) for r in RECS
                             if r["signed_d"] is not None and r["signed_d"] == r["ch"]["window"]],
        "return_window_miss": [(r["t"]["cid"], r["signed_d"], r["ch"]["window"]) for r in RECS
                               if r["signed_d"] is not None and r["signed_d"] > r["ch"]["window"]
                               and "退货" in r["t"]["expect"] and r["t"]["verdict"] in ("属实", "部分属实")
                               and r["t"]["ctype"] in RETURN_TYPES],
        "stockout_to_full_refund": [r["t"]["cid"] for r in RECS if "缺货" in r["note"]],
        "dispute_refund": [(r["t"]["cid"], r["d_usd"], r["refund"]) for r in RECS
                           if r["t"]["ctype"] in ("关税费用争议", "退货运费争议") and r["refund"] > 0],
        "refund_over10d": [(r["t"]["cid"], r["refund_days"]) for r in RECS if r["refund_days"] != ""],
        "customs_hold": [r["t"]["cid"] for r in RECS if r["t"]["status"] in CUSTOMS_SHIP],
    },
    "fx": FX,
    "transit_days": TRANSIT,
    "return_windows": {k: CHANNELS[k]["window"] for k in CH_KEYS},
    "safety_skus": sorted(MED_DEVICE) + [s for s in SKUS_USED if sku_cat1(s) in SAFETY_CATS],
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=1, default=str)

# ============ 九、打印摘要 ============
print(f"{TID}: tickets={N} channels={len(CH_KEYS)} currencies={stats['n_currencies']} "
      f"verdicts={verdict_agg} sev={sev_agg} ccy={ccy_agg} mode={mode_agg}")
print("remedies:", {k: v["n"] for k, v in remedy_agg.items()})
print(f"money: refund={summary['total_refund']} comp={summary['total_comp']} "
      f"rcost={summary['total_rcost']} total={summary['total_cost']} cash={summary['total_cash']}")
print(f"appr: dir={summary['appr_dir']} mgr={summary['appr_mgr']} none={summary['appr_none']} "
      f"first_over={summary['first_over']} res_over={summary['res_over']} rolled={summary['first_rolled']} "
      f"escalate={summary['escalate']} vip={summary['vip_n']} dispute={summary['dispute_n']}")
print("root:", root_agg)
print("esc_reasons:", summary["escalate_reasons"])
print("type_agg:", json.dumps(type_agg, ensure_ascii=False))
print("boundary:", json.dumps(stats["boundary_cases"], ensure_ascii=False, default=str))
print("--- per-ticket ---")
for r in sorted(RECS, key=lambda r: r["t"]["cid"]):
    t = r["t"]
    print(f"  {t['cid']} {ONO[t['cid']]} {t['ch']:6s} {t['ctype']:8s} {t['sev']} {t['verdict']:4s} "
          f"{r['remedy']:12s} ref={r['refund']:8.2f} comp={r['comp']:6.2f} rc={r['rcost']:6.2f} "
          f"tot={r['total_cost']:8.2f} appr={r['appr']:6s} esc={int(r['escalate'])} "
          f"fo={int(r['first_over'])} ro={int(r['res_over'])} roll={int(r['rolled'])} root={r['root']}")
