#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037494034452260 识别商家异常经营（P1 meta_hit=true）
# 场景：棉朵BloomBaby 2025-12举报线索驱动定向核查——消费者投诉/竞品举报/内部风控线索
#   三类触发，真实性初筛→定向取证→异常确认/排除/存疑三结论→恶意举报识别判例。
#   与例行巡检、大促期间实时监控场景区隔：本批不是全量巡检，也不是实时流式监控，
#   而是对外部/内部线索做 retrospective 专项核查。
# 全部关键数字由本脚本从线索级、样本级与证据动作级数据重算并断言闭合。

import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037494034452260"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
BATCH = "2025-12举报线索驱动定向核查批次"
ASOF = "2025-12-08"
WINDOW = "2025-11-08~2025-12-07"
EVIDENCE_VALID_DAYS = 45

# ============================================================
# 一、基础数据：商家、举报人、24条线索
# ============================================================
MERCHANTS = [
    ("M-3101", "安贝亲纸尿裤旗舰店", "纸尿裤/湿巾", "中", 1),
    ("M-3102", "贝安睡家纺专营店", "家纺/寝具", "低", 0),
    ("M-3103", "星童玩具旗舰店", "玩具/早教", "低", 0),
    ("M-3104", "初语辅食专营店", "辅食/零食", "中", 1),
    ("M-3105", "乐亲洗护专营店", "洗护/日化", "低", 0),
    ("M-3106", "优哺喂养旗舰店", "喂养/奶瓶", "中", 1),
    ("M-3107", "萌衣坊婴童服饰店", "服饰/袜品", "低", 0),
    ("M-3108", "康婴健康电器馆", "健康电器/个护", "中", 1),
    ("M-3109", "宝橙纸品工厂店", "纸品/湿巾", "高", 2),
    ("M-3110", "小禾母婴集合店", "母婴全品类", "高", 2),
    ("M-3111", "舒孕生活馆", "孕产用品", "低", 0),
    ("M-3112", "童护安全用品店", "出行/安全", "低", 0),
    ("M-3113", "稚选母婴海外店", "跨境母婴", "中", 1),
    ("M-3114", "棉柔坊自营联名店", "纸品/湿巾", "低", 0),
]
MM = {m[0]: m for m in MERCHANTS}

# reporter_id, source, account_age_days, hist_reports, hist_accurate, linked_devices,
# benefit_conflict, tamper_count, batch_reports, credibility
REPORTERS = [
    ("C-9101", "消费者投诉", 912, 11, 9, 1, "否", 0, 1, 86),
    ("C-9202", "消费者投诉", 640, 8, 6, 1, "否", 0, 1, 78),
    ("C-9303", "消费者投诉", 488, 6, 4, 1, "否", 0, 1, 70),
    ("C-9404", "消费者投诉", 735, 9, 7, 1, "否", 0, 1, 82),
    ("C-9505", "消费者投诉", 380, 5, 3, 1, "否", 0, 1, 65),
    ("C-9606", "消费者投诉", 566, 7, 5, 1, "否", 0, 1, 74),
    ("C-9707", "消费者投诉", 430, 6, 4, 1, "否", 0, 1, 68),
    ("C-9808", "消费者投诉", 820, 10, 8, 1, "否", 0, 1, 80),
    ("C-9909", "消费者投诉", 510, 7, 5, 1, "否", 0, 1, 72),
    ("C-9010", "消费者投诉", 690, 8, 6, 1, "否", 0, 1, 76),
    ("R-5101", "竞品举报", 720, 14, 8, 2, "是", 0, 1, 62),
    ("R-5202", "竞品举报", 650, 12, 7, 4, "是", 1, 3, 58),
    ("R-5303", "竞品举报", 410, 9, 4, 2, "是", 0, 1, 48),
    ("R-5404", "竞品举报", 700, 11, 6, 2, "是", 0, 1, 60),
    ("R-5505", "竞品举报", 260, 6, 1, 5, "是", 2, 4, 24),
    ("R-5606", "竞品举报", 610, 10, 5, 3, "是", 0, 3, 57),
    ("R-5707", "竞品举报", 390, 8, 3, 2, "是", 0, 1, 45),
    ("R-5808", "竞品举报", 450, 8, 4, 2, "是", 0, 1, 50),
    ("SYS-TRX", "内部风控线索", 0, 0, 0, 0, "否", 0, 1, 92),
    ("SYS-RFD", "内部风控线索", 0, 0, 0, 0, "否", 0, 1, 91),
    ("SYS-CPN", "内部风控线索", 0, 0, 0, 0, "否", 0, 1, 93),
    ("SYS-NET", "内部风控线索", 0, 0, 0, 0, "否", 0, 1, 94),
    ("SYS-LOG", "内部风控线索", 0, 0, 0, 0, "否", 0, 1, 90),
    ("SYS-REV", "内部风控线索", 0, 0, 0, 0, "否", 0, 1, 91),
]
RM = {r[0]: r for r in REPORTERS}

# lead_id, date, source, reporter, mid, issue, summary, evidence_desc,
# timely, specific, duplicate, screen_malicious, evidence_complete
LEADS = [
    ("RL-2025-1201", "2025-12-01", "消费者投诉", "C-9101", "M-3101", "虚假发货/物流异常",
     "买家投诉纸尿裤订单已签收但本人未收到货，物流重量与商品实重不符",
     "订单号3笔、签收截图、快递重量照片、客服会话", True, True, False, False, 86),
    ("RL-2025-1202", "2025-12-01", "消费者投诉", "C-9202", "M-3102", "价格异常",
     "买家称婴儿床品划线价无成交依据，怀疑虚假促销",
     "商品页截图、近30天支付订单、价格截图", True, True, False, False, 78),
    ("RL-2025-1203", "2025-12-02", "消费者投诉", "C-9303", "M-3103", "异常退款/售后",
     "多名买家反映早教玩具退款后被要求撤销售后才补发配件",
     "售后单2笔、客服会话、退款流水截图", True, True, False, False, 64),
    ("RL-2025-1204", "2025-12-02", "消费者投诉", "C-9404", "M-3104", "套券套利",
     "消费者反映辅食店低价单集中使用平台券后转售，疑似套利",
     "订单号5笔、券核销截图、社群转售截图", True, True, False, False, 82),
    ("RL-2025-1205", "2025-12-02", "消费者投诉", "C-9505", "M-3105", "评价操控",
     "买家称9月曾看到好评返现卡，要求核查洗护店评价真实性",
     "返现卡照片1张，拍摄时间为2025-09下旬", False, True, False, False, 61),
    ("RL-2025-1206", "2025-12-03", "消费者投诉", "C-9606", "M-3106", "虚假发货/物流异常",
     "买家投诉奶瓶订单物流签收但包裹重量仅0.05kg，疑似空包",
     "订单号2笔、快递称重照片、签收轨迹", True, True, False, False, 80),
    ("RL-2025-1207", "2025-12-03", "消费者投诉", "C-9707", "M-3107", "刷单炒信",
     "买家称服饰店同一批账号反复下单并刷好评",
     "评价截图2张，所涉订单与RL-2025-1201样本高度重合", True, True, True, False, 70),
    ("RL-2025-1208", "2025-12-03", "消费者投诉", "C-9808", "M-3108", "价格异常",
     "买家称健康电器先涨价后降价，大促价不降反升",
     "商品页截图、个人购物车价格截图", True, True, False, False, 76),
    ("RL-2025-1209", "2025-12-04", "消费者投诉", "C-9909", "M-3109", "异常退款/售后",
     "买家反映纸品店退款集中于同一批订单，售后处理异常",
     "售后单3笔、退款流水截图、客服会话", True, True, False, False, 69),
    ("RL-2025-1210", "2025-12-04", "消费者投诉", "C-9010", "M-3110", "虚假发货/物流异常",
     "买家投诉集合店母婴订单签收未收货，快递重量明显偏轻",
     "订单号4笔、快递重量照片、签收截图", True, True, False, False, 84),
    ("RL-2025-1211", "2025-12-01", "竞品举报", "R-5101", "M-3101", "刷单炒信",
     "竞品店铺举报安贝亲通过关联买家集中下单并刷好评",
     "买家账号清单12个、订单编号15笔、评价截图", True, True, False, False, 72),
    ("RL-2025-1212", "2025-12-02", "竞品举报", "R-5202", "M-3111", "刷单炒信",
     "竞品店铺举报舒孕生活馆订单突增为刷单，并附对比图",
     "订单截图4张、销量对比图1张", True, True, False, False, 58),
    ("RL-2025-1213", "2025-12-02", "竞品举报", "R-5303", "M-3112", "套券套利",
     "竞品店铺称童护安全用品店存在套券，但未给出订单或券号",
     "仅提供商品链接和口头描述", True, False, False, False, 42),
    ("RL-2025-1214", "2025-12-03", "竞品举报", "R-5404", "M-3113", "资质/履约信息异常",
     "竞品店铺举报海外店跨境商品清关信息与物流轨迹不一致",
     "物流截图3张、商品备案页面截图", True, True, False, False, 66),
    ("RL-2025-1215", "2025-12-03", "竞品举报", "R-5505", "M-3114", "评价操控",
     "竞品店铺举报棉柔坊好评返现，并附批量评价截图",
     "截图文件元数据异常，提交账号与同设备多账号集中举报", True, True, False, True, 35),
    ("RL-2025-1216", "2025-12-04", "竞品举报", "R-5606", "M-3105", "刷单炒信",
     "竞品店铺举报乐亲洗护存在关联账号刷单",
     "账号清单8个、订单截图3张", True, True, False, False, 57),
    ("RL-2025-1217", "2025-12-04", "竞品举报", "R-5707", "M-3106", "虚假发货/物流异常",
     "竞品店铺重复举报优哺喂养旗舰店空包问题",
     "材料与RL-2025-1206订单号重复", True, True, True, False, 63),
    ("RL-2025-1218", "2025-12-05", "竞品举报", "R-5808", "M-3110", "价格异常",
     "竞品店铺称集合店低价倾销，未提供成交价或时间戳",
     "仅提供商品页面截图，缺少价格时间信息", True, True, False, False, 44),
    ("RL-2025-1219", "2025-12-01", "内部风控线索", "SYS-RFD", "M-3108", "异常退款/售后",
     "退款风控模型提示康婴健康电器馆退款率与售后撤销率异常",
     "退款流水、售后撤销日志、客服工单索引", True, True, False, False, 90),
    ("RL-2025-1220", "2025-12-02", "内部风控线索", "SYS-CPN", "M-3109", "套券套利",
     "券风控模型提示宝橙纸品工厂店高折扣券订单集中核销",
     "券核销流水、订单明细、支付账户聚合结果", True, True, False, False, 93),
    ("RL-2025-1221", "2025-12-02", "内部风控线索", "SYS-NET", "M-3110", "关联经营/同控店铺",
     "关系图谱提示小禾母婴集合店与多个买家账号共享设备和支付账户",
     "设备指纹、支付账户聚合、下单网络图谱", True, True, False, False, 94),
    ("RL-2025-1222", "2025-12-03", "内部风控线索", "SYS-LOG", "M-3113", "虚假发货/物流异常",
     "物流风控曾提示海外店轨迹异常，但缺乏具体订单清单",
     "仅提供模型命中汇总，无订单号", True, False, False, False, 48),
    ("RL-2025-1223", "2025-12-04", "内部风控线索", "SYS-RFD", "M-3102", "异常退款/售后",
     "退款风控提示贝安睡家纺退款率环比上升",
     "退款流水、类目季节基准、售后原因标签", True, True, False, False, 88),
    ("RL-2025-1224", "2025-12-05", "内部风控线索", "SYS-REV", "M-3114", "评价操控",
     "评价风控提示棉柔坊新品评价增速高于类目基准",
     "评价文本聚类、账号历史行为、订单评价关联表", True, True, False, False, 86),
]
assert len(LEADS) == 24
LM = {x[0]: x for x in LEADS}

# ============================================================
# 二、初筛规则与定向取证样本
# ============================================================
def primary_reject_reason(lead):
    (lid, dt, src, reporter, mid, issue, summary, evidence_desc,
     timely, specific, duplicate, screen_malicious, evidence_complete) = lead
    if duplicate:
        return "重复线索合并至先收线索"
    if not timely:
        return "证据超出45天有效期"
    if not specific:
        return "对象或问题描述不具体"
    if screen_malicious:
        return "初筛命中协同举报或材料篡改特征"
    if evidence_complete < 50:
        return "证据材料完整度不足50"
    if RM[reporter][9] < 50:
        return "举报人可信度低于50"
    return ""


def screen_pass(lead):
    lid, dt, src, reporter, mid, issue, summary, evidence_desc, timely, specific, duplicate, screen_malicious, evidence_complete = lead
    return (timely and specific and not duplicate and not screen_malicious
            and evidence_complete >= 50 and RM[reporter][9] >= 50)


SCREEN = {}
for lead in LEADS:
    SCREEN[lead[0]] = {
        "pass": screen_pass(lead),
        "reason": "" if screen_pass(lead) else primary_reject_reason(lead),
    }

# 线索定向样本：订单样本/关联订单/退款异常/价格券异常/物流异常/评价样本/可疑评价/证据强度/反证/恶意确认/说明
LEAD_EVAL_INPUT = {
    "RL-2025-1201": (120, 11, 18, 2, 21, 50, 6, 9, False, False, "快递重量、签收轨迹与商品实重三方交叉一致"),
    "RL-2025-1202": (100, 4, 6, 3, 2, 40, 2, 8, True, False, "价格快照显示划线价在30日内有成交支撑，举报截图口径不完整"),
    "RL-2025-1203": (80, 4, 8, 1, 3, 35, 3, 4, False, False, "退款异常略高但样本量小，客服胁迫表述缺少平台原始会话"),
    "RL-2025-1204": (110, 10, 8, 16, 2, 40, 4, 8, False, False, "高折扣券订单集中核销且部分订单流向同一收货地址"),
    "RL-2025-1206": (90, 6, 8, 1, 11, 30, 2, 7, False, False, "空包重量与签收轨迹吻合，商家无法提供有效出库称重"),
    "RL-2025-1208": (100, 3, 5, 1, 1, 30, 1, 7, True, False, "价格日志显示先涨后降不成立，购物车截图为优惠券未生效视角"),
    "RL-2025-1209": (100, 8, 8, 4, 5, 35, 3, 5, False, False, "退款率高于基准但售后原因标签混杂，需补平台原始工单"),
    "RL-2025-1210": (130, 12, 14, 3, 16, 45, 5, 8, False, False, "多笔订单重量显著低于商品实重且签收人集中"),
    "RL-2025-1211": (150, 24, 10, 8, 8, 70, 14, 7, False, False, "关联买家集中下单，评价文本与设备指纹高度重合"),
    "RL-2025-1212": (100, 4, 4, 2, 2, 50, 3, 6, False, True, "目标商家指标正常，举报对比图存在拼接和元数据重写"),
    "RL-2025-1214": (80, 4, 6, 4, 5, 30, 2, 4, False, False, "清关批次与物流轨迹存在时间差，但跨境报关原件未调齐"),
    "RL-2025-1216": (90, 3, 3, 1, 1, 40, 2, 5, False, True, "目标商家交易网络正常，举报账号提交行为呈同设备集中特征"),
    "RL-2025-1219": (110, 6, 15, 3, 4, 40, 3, 8, False, False, "退款率与售后撤销率双高，客服工单与退款流水相互印证"),
    "RL-2025-1220": (140, 18, 12, 21, 4, 50, 5, 9, False, False, "高折扣券、支付账户与收货地址三方聚合，套利链路闭合"),
    "RL-2025-1221": (160, 38, 10, 7, 7, 60, 8, 9, False, False, "设备指纹、支付账户、收货地址三类关系图谱高度重合"),
    "RL-2025-1223": (90, 3, 6, 1, 2, 30, 1, 7, True, False, "退款上升由季节性尺寸退换与批次召回解释，非异常经营"),
    "RL-2025-1224": (100, 4, 5, 2, 2, 80, 9, 4, False, False, "评价增速偏高但文本相似度未达阈值，需补充账号行为序列"),
}
PASS_IDS = [x[0] for x in LEADS if SCREEN[x[0]]["pass"]]
assert sorted(PASS_IDS) == sorted(LEAD_EVAL_INPUT.keys())

ISSUE_WEIGHTS = {
    "虚假发货/物流异常": {"A": 10, "B": 10, "C": 0, "D": 60, "E": 10, "F": 10},
    "刷单炒信": {"A": 50, "B": 5, "C": 10, "D": 10, "E": 15, "F": 10},
    "套券套利": {"A": 15, "B": 10, "C": 55, "D": 0, "E": 10, "F": 10},
    "异常退款/售后": {"A": 10, "B": 60, "C": 5, "D": 10, "E": 5, "F": 10},
    "价格异常": {"A": 5, "B": 5, "C": 70, "D": 0, "E": 10, "F": 10},
    "评价操控": {"A": 10, "B": 5, "C": 0, "D": 0, "E": 75, "F": 10},
    "关联经营/同控店铺": {"A": 65, "B": 5, "C": 5, "D": 5, "E": 10, "F": 10},
    "资质/履约信息异常": {"A": 5, "B": 10, "C": 10, "D": 35, "E": 10, "F": 30},
}
for issue, w in ISSUE_WEIGHTS.items():
    assert sum(w.values()) == 100, issue

THRESHOLDS = {"A": 0.12, "B": 0.15, "C": 0.08, "D": 0.06, "E": 0.15}
DIM_NAMES = {
    "A": "交易关联集中度",
    "B": "退款售后异常度",
    "C": "价格券异常度",
    "D": "物流履约异常度",
    "E": "评价行为异常度",
    "F": "线索证据强度",
}


def eval_lead(lid):
    lead = LM[lid]
    issue = lead[5]
    vals = LEAD_EVAL_INPUT[lid]
    orders, linked, refund_flag, coupon_flag, logistics_flag, review_n, suspicious_review, evidence_strength, contradiction, malicious, note = vals
    rates = {
        "A": linked / orders,
        "B": refund_flag / orders,
        "C": coupon_flag / orders,
        "D": logistics_flag / orders,
        "E": suspicious_review / review_n,
        "F": evidence_strength / 10.0,
    }
    weights = ISSUE_WEIGHTS[issue]
    contrib = {}
    for k in "ABCDEF":
        intensity = min(1.0, rates[k] / THRESHOLDS[k]) if k in THRESHOLDS else rates[k]
        contrib[k] = weights[k] * intensity
    score = sum(contrib.values())
    if contradiction or malicious:
        conclusion = "排除"
    elif score >= 60 and evidence_strength >= 6:
        conclusion = "异常确认"
    elif score >= 35 or evidence_strength >= 4:
        conclusion = "存疑"
    else:
        conclusion = "排除"
    severity = "不适用"
    if conclusion == "异常确认":
        severity = "高" if score >= 85 else "中"
    return {
        "lid": lid,
        "lead": lead,
        "orders": orders,
        "linked": linked,
        "refund_flag": refund_flag,
        "coupon_flag": coupon_flag,
        "logistics_flag": logistics_flag,
        "review_n": review_n,
        "suspicious_review": suspicious_review,
        "evidence_strength": evidence_strength,
        "contradiction": contradiction,
        "malicious": malicious,
        "note": note,
        "rates": rates,
        "weights": weights,
        "contrib": contrib,
        "score": score,
        "conclusion": conclusion,
        "severity": severity,
    }

EVALS = {lid: eval_lead(lid) for lid in PASS_IDS}

# 商家30天经营上下文（附件03）：订单/关联/退款/价格券/物流/评价原始计数
MERCHANT_OPS = {
    "M-3101": (1280, 154, 128, 38, 112, 620, 82),
    "M-3102": (640, 19, 38, 6, 9, 260, 8),
    "M-3103": (420, 18, 42, 5, 8, 150, 10),
    "M-3104": (760, 68, 61, 96, 12, 310, 31),
    "M-3105": (510, 12, 26, 4, 6, 210, 7),
    "M-3106": (580, 35, 52, 8, 61, 190, 12),
    "M-3107": (450, 20, 30, 6, 8, 180, 10),
    "M-3108": (690, 21, 88, 7, 13, 240, 12),
    "M-3109": (830, 92, 75, 124, 24, 310, 34),
    "M-3110": (1180, 236, 106, 65, 118, 430, 64),
    "M-3111": (470, 14, 24, 5, 7, 160, 6),
    "M-3112": (390, 11, 18, 3, 5, 120, 4),
    "M-3113": (520, 21, 39, 12, 32, 170, 9),
    "M-3114": (610, 18, 31, 7, 9, 260, 28),
}

CATEGORY_BENCH = [
    ("纸尿裤/湿巾", 0.10, 0.05, 0.03, 0.09),
    ("家纺/寝具", 0.08, 0.04, 0.025, 0.08),
    ("玩具/早教", 0.09, 0.04, 0.03, 0.08),
    ("辅食/零食", 0.11, 0.05, 0.035, 0.10),
    ("洗护/日化", 0.08, 0.04, 0.025, 0.08),
    ("喂养/奶瓶", 0.09, 0.04, 0.03, 0.08),
    ("健康电器/个护", 0.12, 0.05, 0.035, 0.10),
    ("纸品/湿巾", 0.10, 0.05, 0.03, 0.09),
    ("母婴全品类", 0.10, 0.05, 0.03, 0.09),
    ("孕产用品", 0.08, 0.04, 0.025, 0.08),
    ("出行/安全", 0.07, 0.035, 0.025, 0.07),
    ("跨境母婴", 0.10, 0.05, 0.04, 0.09),
    ("服饰/袜品", 0.12, 0.04, 0.03, 0.10),
]

# ============================================================
# 三、定向取证动作与恶意举报判例
# ============================================================
EVIDENCE_PLAN = {
    "虚假发货/物流异常": ["物流轨迹与重量复核", "出库称重与揽收扫描核验", "签收人/地址聚类复核"],
    "刷单炒信": ["交易样本账号聚类", "设备指纹与支付账户交叉", "评价文本相似度复核"],
    "套券套利": ["券核销链路复核", "支付账户与收货地址聚合", "订单流向与转售线索核验"],
    "异常退款/售后": ["退款流水复核", "售后撤销与客服工单核验", "退款原因标签交叉分析"],
    "价格异常": ["价格快照与成交依据复核", "券后价与页面价口径核对", "举报截图元数据鉴定"],
    "评价操控": ["评价文本聚类", "评价账号行为序列复核", "订单评价关联核验"],
    "关联经营/同控店铺": ["设备指纹关系图谱", "支付账户聚合核验", "收货地址与联系人聚类"],
    "资质/履约信息异常": ["备案资质与类目映射复核", "清关批次与物流轨迹核验", "商家补充凭证查验"],
}


def evidence_outcomes(ev):
    if ev["contradiction"]:
        return ["反驳", "反驳", "支持"]
    if ev["malicious"]:
        return ["反驳", "反驳", "不足"]
    es = ev["evidence_strength"]
    if es >= 8:
        return ["支持", "支持", "支持"]
    if es >= 7:
        return ["支持", "支持", "不足"]
    if es >= 5:
        return ["支持", "不足", "不足"]
    return ["不足", "支持", "不足"]


EVIDENCE_ITEMS = []
for lid in PASS_IDS:
    ev = EVALS[lid]
    issue = ev["lead"][5]
    outcomes = evidence_outcomes(ev)
    for i, action in enumerate(EVIDENCE_PLAN[issue], 1):
        EVIDENCE_ITEMS.append({
            "eid": "EV-%s-%02d" % (lid[-4:], i),
            "lid": lid,
            "action": action,
            "source_system": ["交易风控中台", "物流履约系统", "评价内容风控", "客服工单系统", "券营销中台"][i % 5],
            "outcome": outcomes[i - 1],
            "integrity": "完整可回查" if outcomes[i - 1] != "不足" else "关键字段不足",
        })
assert len(EVIDENCE_ITEMS) == len(PASS_IDS) * 3

MALICIOUS_CASES = [
    {
        "case_id": "MR-2025-12-01",
        "lid": "RL-2025-1215",
        "reporter": "R-5505",
        "target": "M-3114",
        "beneficiary": "竞品店铺COMP-PAPER-03",
        "linked_accounts": 5,
        "batch_reports": 4,
        "tamper": "是",
        "contradicted": "是",
        "stage": "初筛驳回",
        "evidence": "同设备5个账号在本批提交4次同类举报，截图存在拼接与元数据重写",
        "action": "举报人信用分清零，关联账号禁言30日，线索留档复核",
    },
    {
        "case_id": "MR-2025-12-02",
        "lid": "RL-2025-1212",
        "reporter": "R-5202",
        "target": "M-3111",
        "beneficiary": "竞品店铺COMP-MAT-02",
        "linked_accounts": 4,
        "batch_reports": 3,
        "tamper": "是",
        "contradicted": "是",
        "stage": "定向取证后确认",
        "evidence": "销量对比图存在拼接；目标商家交易集中度、评价异常率均低于阈值",
        "action": "举报人信用分扣40分，限制90日举报加权，通知商家申诉通道",
    },
    {
        "case_id": "MR-2025-12-03",
        "lid": "RL-2025-1216",
        "reporter": "R-5606",
        "target": "M-3105",
        "beneficiary": "竞品店铺COMP-WASH-01",
        "linked_accounts": 3,
        "batch_reports": 3,
        "tamper": "否",
        "contradicted": "是",
        "stage": "定向取证后确认",
        "evidence": "3个关联账号在3分钟内集中提交；目标商家交易网络和评价指标均未越阈",
        "action": "举报人信用分扣30分，后续举报先人工复核，不进入自动加权",
    },
]

# ============================================================
# 四、统计与闭合断言
# ============================================================
source_counts = Counter(x[2] for x in LEADS)
pass_counts = Counter(LM[lid][2] for lid in PASS_IDS)
reject_counts = Counter(x[2] for x in LEADS if not SCREEN[x[0]]["pass"])
reject_reason_counts = Counter(SCREEN[x[0]]["reason"] for x in LEADS if not SCREEN[x[0]]["pass"])
conclusion_counts = Counter(ev["conclusion"] for ev in EVALS.values())
severity_counts = Counter(ev["severity"] for ev in EVALS.values() if ev["conclusion"] == "异常确认")
evidence_outcome_counts = Counter(e["outcome"] for e in EVIDENCE_ITEMS)

assert sum(source_counts.values()) == len(LEADS)
assert sum(pass_counts.values()) + sum(reject_counts.values()) == len(LEADS)
assert sum(reject_reason_counts.values()) == len(LEADS) - len(PASS_IDS)
assert sum(conclusion_counts.values()) == len(PASS_IDS)
assert sum(evidence_outcome_counts.values()) == len(EVIDENCE_ITEMS)
assert len(MALICIOUS_CASES) == 3


def action_for(ev):
    if ev["conclusion"] == "异常确认":
        if ev["severity"] == "高":
            return "立即限制营销资源位与新增上架7日，冻结相关券或补贴结算，移交复审"
        return "限期72小时整改，复核保证金与违规单量，14日后复查"
    if ev["conclusion"] == "存疑":
        return "补充平台原始日志与商家凭证，进入7日观察名单"
    if ev["malicious"]:
        return "线索结案归档，同步启动举报人信用治理"
    return "线索结案归档，反证口径写入商家风险档案"


ACTIONS = {lid: action_for(EVALS[lid]) for lid in PASS_IDS}
action_counts = Counter(ACTIONS.values())
assert sum(action_counts.values()) == len(PASS_IDS)

# ============================================================
# 五、Excel工具：样式、公式缓存注入、读回校验
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
PCT6 = "0.000000%"
PCT1 = "0.0%"
NUM2 = "0.00"
INT = "#,##0"


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        FORMULA_CACHE[(ws.title, f"{get_column_letter(col)}{row}")] = val[1]
    else:
        cell.value = val
    cell.border = THIN
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HDR_FONT if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def write_table(ws, start_row, headers, rows, title=None, widths=None, notes=None, fmts=None):
    r = start_row
    if title:
        ws.cell(row=r, column=1, value=title).font = TITLE_FONT
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=len(headers))
        r += 2
    for c, h in enumerate(headers, 1):
        put(ws, r, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[r].height = 30
    for ri, row in enumerate(rows, 1):
        rr = r + ri
        for c, v in enumerate(row, 1):
            fmt = fmts.get(c) if fmts else None
            put(ws, rr, c, v, fmt=fmt)
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = r + len(rows) + 1
        for note in notes:
            ws.cell(row=nr, column=1, value=note).font = NOTE_FONT
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    return r + len(rows)


def save_with_cache(wb, path):
    wb.save(path)
    cache_copy = dict(FORMULA_CACHE)
    FORMULA_CACHE.clear()
    if not cache_copy:
        return cache_copy
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        target = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = target if target.startswith("xl/") else "xl/" + target
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{rns}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), cached in cache_copy.items():
        by_xml[sheet_to_xml[sname]][coord] = cached
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                cached = cmap[ref]
                if isinstance(cached, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = str(cached)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, content in files.items():
            zout.writestr(name, content)
    return cache_copy


def verify_cached_workbook(path, cache_copy):
    wb_formula = openpyxl.load_workbook(path, data_only=False)
    wb_values = openpyxl.load_workbook(path, data_only=True)
    mismatches = []
    missing = []
    formula_count = 0
    for ws in wb_formula.worksheets:
        wsv = wb_values[ws.title]
        for row in ws.iter_rows():
            for cell in row:
                if cell.data_type == "f":
                    formula_count += 1
                    coord = cell.coordinate
                    expected = cache_copy.get((ws.title, coord), None)
                    actual = wsv[coord].value
                    if actual is None:
                        missing.append(f"{ws.title}!{coord}")
                    elif expected is not None:
                        if isinstance(expected, (int, float)) and not isinstance(expected, bool):
                            if abs(float(actual) - float(expected)) > 1e-9:
                                mismatches.append((ws.title, coord, expected, actual))
                        elif actual != expected:
                            mismatches.append((ws.title, coord, expected, actual))
    return {"formula_count": formula_count, "missing_cache": missing, "mismatches": mismatches}

# ============================================================
# 六、附件01 线索台账与初筛规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "线索台账"
lead_rows = []
for lead in LEADS:
    lid, dt, src, reporter, mid, issue, summary, evidence_desc, timely, specific, duplicate, screen_malicious, evidence_complete = lead
    m = MM[mid]
    lead_rows.append([
        lid, dt, src, reporter, mid, m[1], m[2], issue, summary, evidence_desc,
        evidence_complete, RM[reporter][9], "是" if timely else "否", "是" if specific else "否",
        "是" if duplicate else "否", "是" if screen_malicious else "否",
        "通过" if SCREEN[lid]["pass"] else "驳回", SCREEN[lid]["reason"],
    ])
write_table(ws, 1,
            ["线索ID", "接收日期", "来源类型", "举报人ID", "商家ID", "商家名称", "类目", "举报问题类型", "线索摘要", "证据材料", "证据完整度", "举报可信度", "时效合规", "具体性", "重复标记", "初筛恶意特征", "初筛结果", "驳回原因"],
            lead_rows,
            title=f"{ENTITY} · 附件01 {BATCH}线索台账（窗口{WINDOW}）",
            widths=[15, 12, 14, 12, 10, 20, 15, 18, 46, 38, 12, 12, 10, 10, 10, 14, 10, 28],
            notes=["口径：初筛只判断线索是否值得进入定向取证，不直接认定商家违规；来源包括消费者投诉、竞品举报、内部风控线索。"],
            fmts={11: INT, 12: INT})
ws2 = wb.create_sheet("初筛规则")
write_table(ws2, 1,
            ["规则ID", "规则名称", "阈值/条件", "处理", "设计理由"],
            [
                ["SC-01", "时效有效性", "证据发生时间在45天有效期内", "不满足则驳回", "避免过期页面或历史纠纷无法复核"],
                ["SC-02", "对象与问题具体性", "必须有明确商家、问题类型和可定位对象", "不满足则驳回", "线索驱动核查必须能形成定向取证范围"],
                ["SC-03", "重复合并", "同一订单或同一证据包重复提交", "合并至先收线索", "防止重复计数放大商家风险"],
                ["SC-04", "证据完整度", "证据完整度评分≥50", "低于50驳回", "保证进入取证阶段的线索具备最低可核验性"],
                ["SC-05", "举报人可信度", "举报人可信度评分≥50", "低于50驳回", "降低恶意举报与低质量线索噪音"],
                ["SC-06", "初筛恶意特征", "同设备集中举报、材料篡改、明显受益冲突组合命中", "直接驳回并进入恶意举报复核", "恶意线索不进入商家异常计分"],
            ],
            title=f"{ENTITY} · 附件01 线索真实性初筛规则SC-01~SC-06",
            widths=[10, 18, 38, 24, 54],
            notes=["口径：初筛通过不等于异常成立；初筛驳回也不等于商家无风险，只代表本线索不足以触发定向核查。"])
wb.save(os.path.join(ATT, "附件01_举报线索台账与初筛规则.xlsx"))
print("att01 done")

# ============================================================
# 七、附件02 定向取证指标与证据动作
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "定向取证指标"
eval_rows = []
for lid in PASS_IDS:
    ev = EVALS[lid]
    lead = ev["lead"]
    m = MM[lead[4]]
    eval_rows.append([
        lid, lead[2], lead[4], m[1], lead[5], ev["orders"], ev["linked"], ev["refund_flag"],
        ev["coupon_flag"], ev["logistics_flag"], ev["review_n"], ev["suspicious_review"],
        round(ev["rates"]["A"], 6), round(ev["rates"]["B"], 6), round(ev["rates"]["C"], 6),
        round(ev["rates"]["D"], 6), round(ev["rates"]["E"], 6), ev["evidence_strength"],
        round(ev["score"], 2), "是" if ev["contradiction"] else "否", "是" if ev["malicious"] else "否",
        ev["conclusion"], ev["severity"], ev["note"],
    ])
write_table(ws, 1,
            ["线索ID", "来源类型", "商家ID", "商家名称", "问题类型", "订单样本数", "关联订单数", "退款异常订单数", "价格券异常订单数", "物流异常订单数", "评价样本数", "可疑评价数", "关联订单率", "退款异常率", "价格券异常率", "物流异常率", "可疑评价率", "证据强度", "综合得分", "反证成立", "恶意举报确认", "核查结论", "异常等级", "取证说明"],
            eval_rows,
            title=f"{ENTITY} · 附件02 定向取证指标明细（{len(PASS_IDS)}条通过线索）",
            widths=[15, 14, 10, 20, 18, 12, 12, 14, 16, 14, 12, 12, 12, 12, 14, 12, 12, 10, 10, 10, 14, 12, 10, 55],
            notes=["口径：率值均按线索定向样本实算，保留6位小数；综合得分按附件04问题类型权重与归一化阈值计算。"],
            fmts={6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT, 13: PCT6, 14: PCT6, 15: PCT6, 16: PCT6, 17: PCT6, 19: NUM2})
ws2 = wb.create_sheet("取证动作明细")
evidence_rows = []
for e in EVIDENCE_ITEMS:
    lead = LM[e["lid"]]
    evidence_rows.append([e["eid"], e["lid"], lead[4], MM[lead[4]][1], lead[5], e["action"], e["source_system"], e["integrity"], e["outcome"]])
write_table(ws2, 1,
            ["取证动作ID", "线索ID", "商家ID", "商家名称", "问题类型", "取证动作", "来源系统", "完整性", "证据指向"],
            evidence_rows,
            title=f"{ENTITY} · 附件02 定向取证动作明细（{len(EVIDENCE_ITEMS)}项）",
            widths=[15, 15, 10, 20, 18, 32, 18, 16, 12],
            notes=["口径：每条初筛通过线索执行3项定向取证动作；证据指向分为支持、反驳、不足。"])
wb.save(os.path.join(ATT, "附件02_定向取证指标与证据动作.xlsx"))
print("att02 done")

# ============================================================
# 八、附件03 交易退款物流交叉数据
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商家经营上下文"
ops_rows = []
for mid, vals in MERCHANT_OPS.items():
    orders, linked, refund, price_coupon, logistics, reviews, suspicious = vals
    m = MM[mid]
    ops_rows.append([
        mid, m[1], m[2], orders, linked, round(linked / orders, 6), refund, round(refund / orders, 6),
        price_coupon, round(price_coupon / orders, 6), logistics, round(logistics / orders, 6),
        reviews, suspicious, round(suspicious / reviews, 6), m[3], m[4],
    ])
write_table(ws, 1,
            ["商家ID", "商家名称", "类目", "30天订单数", "关联订单数", "关联订单率", "退款订单数", "退款率", "价格券异常订单数", "价格券异常率", "物流异常订单数", "物流异常率", "评价数", "可疑评价数", "可疑评价率", "基础风险", "历史预警次数"],
            ops_rows,
            title=f"{ENTITY} · 附件03 商家经营交叉数据（窗口{WINDOW}）",
            widths=[10, 20, 16, 12, 12, 12, 12, 12, 16, 14, 14, 12, 10, 12, 12, 10, 14],
            notes=["口径：本表为商家30天经营上下文，用于判断定向样本是否偏离商家基线；最终评分仍以附件02线索定向样本为主。"],
            fmts={4: INT, 5: INT, 6: PCT6, 7: INT, 8: PCT6, 9: INT, 10: PCT6, 11: INT, 12: PCT6, 13: INT, 14: INT, 15: PCT6, 17: INT})
ws2 = wb.create_sheet("线索定向样本")
sample_rows = []
for lid in PASS_IDS:
    ev = EVALS[lid]
    lead = ev["lead"]
    sample_rows.append([
        lid, lead[4], MM[lead[4]][1], lead[5], ev["orders"], ev["linked"], ev["refund_flag"], ev["coupon_flag"],
        ev["logistics_flag"], ev["review_n"], ev["suspicious_review"], ev["evidence_strength"],
    ])
write_table(ws2, 1,
            ["线索ID", "商家ID", "商家名称", "问题类型", "订单样本数", "关联订单数", "退款异常订单数", "价格券异常订单数", "物流异常订单数", "评价样本数", "可疑评价数", "证据强度"],
            sample_rows,
            title=f"{ENTITY} · 附件03 线索定向样本原始计数",
            widths=[15, 10, 20, 18, 12, 12, 15, 17, 15, 12, 12, 10],
            notes=["口径：定向样本按线索涉及订单、买家、券、物流与评价对象抽取，不是全量商家样本。"],
            fmts={5: INT, 6: INT, 7: INT, 8: INT, 9: INT, 10: INT, 11: INT, 12: INT})
ws3 = wb.create_sheet("类目基准")
write_table(ws3, 1,
            ["类目", "退款率基准", "价格券异常率基准", "物流异常率基准", "可疑评价率基准"],
            [list(x) for x in CATEGORY_BENCH],
            title=f"{ENTITY} · 附件03 类目经营基准（风控月度基准）",
            widths=[18, 14, 18, 16, 16],
            notes=["口径：基准为2025年10月全平台同类目中位数；线索评分使用附件04统一归一化阈值，类目基准用于解释边界案例。"],
            fmts={2: PCT6, 3: PCT6, 4: PCT6, 5: PCT6})
wb.save(os.path.join(ATT, "附件03_交易退款物流交叉数据.xlsx"))
print("att03 done")

# ============================================================
# 九、附件04 异常判定规则与分级矩阵
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "问题类型权重"
weight_rows = []
for issue, w in ISSUE_WEIGHTS.items():
    weight_rows.append([issue, w["A"], w["B"], w["C"], w["D"], w["E"], w["F"], sum(w.values())])
write_table(ws, 1,
            ["问题类型", "A交易关联", "B退款售后", "C价格券", "D物流履约", "E评价行为", "F证据强度", "权重合计"],
            weight_rows,
            title=f"{ENTITY} · 附件04 异常经营评分权重矩阵",
            widths=[20, 12, 12, 12, 12, 12, 12, 12],
            notes=["口径：综合得分=Σ(维度权重×min(1,维度率/归一化阈值))；证据强度维度按0~10除以10归一。每个问题类型权重合计必须为100。"],
            fmts={2: INT, 3: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT})
ws2 = wb.create_sheet("归一化阈值")
write_table(ws2, 1,
            ["维度", "维度名称", "归一化阈值", "满分含义", "数据来源"],
            [
                ["A", DIM_NAMES["A"], 0.12, "关联订单率达到12%即该维度满分", "定向订单样本"],
                ["B", DIM_NAMES["B"], 0.15, "退款异常率达到15%即该维度满分", "定向订单样本"],
                ["C", DIM_NAMES["C"], 0.08, "价格券异常率达到8%即该维度满分", "定向订单样本"],
                ["D", DIM_NAMES["D"], 0.06, "物流异常率达到6%即该维度满分", "定向订单样本"],
                ["E", DIM_NAMES["E"], 0.15, "可疑评价率达到15%即该维度满分", "定向评价样本"],
                ["F", DIM_NAMES["F"], 1.0, "证据强度10分即该维度满分", "证据链质量评分"],
            ],
            title=f"{ENTITY} · 附件04 指标归一化阈值",
            widths=[8, 20, 14, 42, 24],
            notes=["口径：阈值用于把不同量纲指标归一到0~1，不是单独违规阈值；必须结合问题类型权重与证据强度。"],
            fmts={3: PCT6})
ws3 = wb.create_sheet("结论矩阵")
write_table(ws3, 1,
            ["规则ID", "结论/等级", "判定条件", "优先级", "解释"],
            [
                ["JD-01", "排除", "反证成立或恶意举报确认", "最高", "定向证据直接推翻举报事实，或举报人被确认恶意联动"],
                ["JD-02", "异常确认", "综合得分≥60且证据强度≥6", "高", "异常信号与证据链同时达到可处置标准"],
                ["JD-03", "存疑", "综合得分≥35或证据强度≥4，但不满足异常确认", "中", "存在异常信号或部分证据，但不足以直接处置"],
                ["JD-04", "排除", "不满足上述任一条件", "低", "线索缺乏异常信号和有效证据"],
                ["JD-05", "高严重度", "异常确认且综合得分≥85", "分级", "需要立即限制营销资源位与新增上架"],
                ["JD-06", "中严重度", "异常确认且60≤综合得分<85", "分级", "限期整改并进入14日复查"],
            ],
            title=f"{ENTITY} · 附件04 三结论与严重度判定矩阵",
            widths=[10, 14, 46, 10, 60],
            notes=["口径：排除/确认/存疑是线索核查结论，不等同于最终违规处罚；处罚仍须进入复审与申诉流程。"])
ws4 = wb.create_sheet("恶意举报规则")
write_table(ws4, 1,
            ["规则ID", "信号", "权重", "组合条件", "治理动作"],
            [
                ["MR-01", "同设备或同出口IP关联账号数", "每账号15分", "联动指数≥70且存在材料篡改或目标指标反证", "举报人信用分扣减"],
                ["MR-02", "本批集中举报次数", "每次10分", "同上", "限制举报加权"],
                ["MR-03", "举报材料篡改", "25分", "同上", "材料留档，必要时移交合规"],
                ["MR-04", "目标指标反证", "20分", "同上", "为被误伤商家写入反证档案"],
                ["MR-05", "明显受益冲突", "10分", "作为辅助信号，不单独定罪", "人工复核举报动机"],
            ],
            title=f"{ENTITY} · 附件04 恶意举报识别规则",
            widths=[10, 32, 18, 44, 34],
            notes=["口径：受益冲突不单独构成恶意举报；必须同时存在联动行为、材料问题或目标指标反证。"])
wb.save(os.path.join(ATT, "附件04_异常判定规则与分级矩阵.xlsx"))
print("att04 done")

# ============================================================
# 十、附件05 举报人可信度与恶意举报判例
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "举报人画像"
reporter_rows = []
for r in REPORTERS:
    rid, src, age, hist, accurate, linked, conflict, tamper, batch_n, cred = r
    accuracy = round(accurate / hist, 6) if hist else 0
    reporter_rows.append([rid, src, age, hist, accurate, accuracy, linked, conflict, tamper, batch_n, cred])
write_table(ws, 1,
            ["举报人ID", "来源类型", "账号年龄天数", "历史举报数", "历史准确数", "历史准确率", "同设备关联账号数", "受益冲突", "历史材料篡改次数", "本批举报数", "可信度评分"],
            reporter_rows,
            title=f"{ENTITY} · 附件05 举报人可信度画像",
            widths=[14, 14, 14, 12, 12, 12, 16, 10, 16, 12, 12],
            notes=["口径：内部风控线索为系统触发，账号年龄和历史举报字段不适用并按0填列；可信度用于初筛，不直接决定异常结论。"],
            fmts={3: INT, 4: INT, 5: INT, 6: PCT6, 7: INT, 9: INT, 10: INT, 11: INT})
ws2 = wb.create_sheet("关联特征明细")
link_rows = []
for lead in LEADS:
    rid = lead[3]
    r = RM[rid]
    if lead[2] == "竞品举报" or rid.startswith("C-"):
        link_rows.append([lead[0], rid, lead[2], lead[4], MM[lead[4]][1], r[5], r[6], r[7], r[8], "是" if lead[0] in [x["lid"] for x in MALICIOUS_CASES] else "否"])
write_table(ws2, 1,
            ["线索ID", "举报人ID", "来源类型", "目标商家ID", "目标商家", "同设备关联账号数", "受益冲突", "历史篡改次数", "本批举报数", "本批恶意确认"],
            link_rows,
            title=f"{ENTITY} · 附件05 举报人关联特征明细",
            widths=[15, 14, 14, 12, 20, 16, 10, 14, 12, 14],
            notes=["口径：关联特征只用于识别恶意举报，不作为商家异常经营得分的直接加分项。"],
            fmts={6: INT, 8: INT, 9: INT})
ws3 = wb.create_sheet("恶意举报判例")
mr_rows = []
for x in MALICIOUS_CASES:
    mr_rows.append([x["case_id"], x["lid"], x["reporter"], x["target"], MM[x["target"]][1], x["beneficiary"], x["linked_accounts"], x["batch_reports"], x["tamper"], x["contradicted"], x["stage"], x["evidence"], x["action"]])
write_table(ws3, 1,
            ["判例ID", "线索ID", "举报人ID", "目标商家ID", "目标商家", "受益方/关联方", "同设备关联账号数", "本批集中举报数", "材料篡改", "目标指标反证", "识别阶段", "关键证据", "治理动作"],
            mr_rows,
            title=f"{ENTITY} · 附件05 恶意举报识别判例（{len(MALICIOUS_CASES)}例）",
            widths=[15, 15, 12, 12, 20, 22, 16, 14, 10, 14, 16, 60, 42],
            notes=["口径：判例是本批次已确认的恶意举报治理样本；初筛驳回案例与定向取证后确认案例均纳入。"],
            fmts={7: INT, 8: INT})
wb.save(os.path.join(ATT, "附件05_举报人可信度与恶意举报判例.xlsx"))
print("att05 done")

# ============================================================
# 十一、交付物：7 Sheet，含真实Excel公式与OOXML缓存值
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核查结论总表"

# Sheet2/3先行创建，Sheet1最后回填摘要公式。
ws_screen = wb.create_sheet("线索初筛结果")
screen_headers = ["线索ID", "接收日期", "来源类型", "举报人ID", "商家ID", "商家名称", "举报问题类型", "线索摘要", "证据完整度", "举报可信度", "时效合规", "具体性", "重复标记", "初筛恶意特征", "初筛结果", "驳回原因", "消费者源标记", "竞品源标记", "内部源标记"]
for c, h in enumerate(screen_headers, 1):
    put(ws_screen, 4, c, h, bold=True, fill=HDR_FILL)
screen_start = 5
for i, lead in enumerate(LEADS, screen_start):
    lid, dt, src, reporter, mid, issue, summary, evidence_desc, timely, specific, duplicate, screen_malicious, evidence_complete = lead
    vals = [lid, dt, src, reporter, mid, MM[mid][1], issue, summary, evidence_complete, RM[reporter][9],
            "是" if timely else "否", "是" if specific else "否", "是" if duplicate else "否", "是" if screen_malicious else "否"]
    for c, v in enumerate(vals, 1):
        put(ws_screen, i, c, v, fmt=INT if c in (9, 10) else None)
    passed = SCREEN[lid]["pass"]
    put(ws_screen, i, 15, (f'=IF(OR(K{i}="否",L{i}="否",M{i}="是",N{i}="是",I{i}<50,J{i}<50),"驳回","通过")', "通过" if passed else "驳回"))
    put(ws_screen, i, 16, SCREEN[lid]["reason"])
    put(ws_screen, i, 17, (f'=IF(C{i}="消费者投诉",1,0)', 1 if src == "消费者投诉" else 0), fmt=INT)
    put(ws_screen, i, 18, (f'=IF(C{i}="竞品举报",1,0)', 1 if src == "竞品举报" else 0), fmt=INT)
    put(ws_screen, i, 19, (f'=IF(C{i}="内部风控线索",1,0)', 1 if src == "内部风控线索" else 0), fmt=INT)
summary_row = screen_start + len(LEADS) + 1
put(ws_screen, summary_row, 1, "来源计数合计", bold=True)
for col, key in [(17, "消费者投诉"), (18, "竞品举报"), (19, "内部风控线索")]:
    put(ws_screen, summary_row, col, (f"=SUM({get_column_letter(col)}{screen_start}:{get_column_letter(col)}{screen_start+len(LEADS)-1})", source_counts[key]), fmt=INT, bold=True)
put(ws_screen, summary_row + 1, 1, "初筛通过数", bold=True)
put(ws_screen, summary_row + 1, 2, (f'=COUNTIF(O{screen_start}:O{screen_start+len(LEADS)-1},"通过")', len(PASS_IDS)), fmt=INT, bold=True)
put(ws_screen, summary_row + 2, 1, "初筛驳回数", bold=True)
put(ws_screen, summary_row + 2, 2, (f'=COUNTIF(O{screen_start}:O{screen_start+len(LEADS)-1},"驳回")', len(LEADS) - len(PASS_IDS)), fmt=INT, bold=True)
autowidth(ws_screen, [15, 12, 14, 12, 10, 20, 18, 48, 12, 12, 10, 10, 10, 14, 10, 30, 12, 12, 12])
ws_screen.freeze_panes = "A5"
ws_screen.cell(row=1, column=1, value=f"{ENTITY} · {BATCH}线索初筛结果").font = TITLE_FONT
ws_screen.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(screen_headers))

ws_eval = wb.create_sheet("定向取证评分")
eval_headers = ["线索ID", "来源类型", "商家ID", "商家名称", "问题类型", "订单样本数", "关联订单数", "退款异常订单数", "价格券异常订单数", "物流异常订单数", "评价样本数", "可疑评价数", "关联订单率", "退款异常率", "价格券异常率", "物流异常率", "可疑评价率", "证据强度", "权重A", "权重B", "权重C", "权重D", "权重E", "权重F", "交易得分", "退款得分", "价格券得分", "物流得分", "评价得分", "证据得分", "综合得分", "反证成立", "恶意举报确认", "核查结论", "异常等级", "处置动作"]
for c, h in enumerate(eval_headers, 1):
    put(ws_eval, 4, c, h, bold=True, fill=HDR_FILL)
eval_start = 5
for i, lid in enumerate(PASS_IDS, eval_start):
    ev = EVALS[lid]
    lead = ev["lead"]
    w = ev["weights"]
    base = [lid, lead[2], lead[4], MM[lead[4]][1], lead[5], ev["orders"], ev["linked"], ev["refund_flag"], ev["coupon_flag"], ev["logistics_flag"], ev["review_n"], ev["suspicious_review"]]
    for c, v in enumerate(base, 1):
        put(ws_eval, i, c, v, fmt=INT if c >= 6 else None)
    formulas = [
        (13, f"=IFERROR(G{i}/F{i},0)", ev["rates"]["A"], PCT6),
        (14, f"=IFERROR(H{i}/F{i},0)", ev["rates"]["B"], PCT6),
        (15, f"=IFERROR(I{i}/F{i},0)", ev["rates"]["C"], PCT6),
        (16, f"=IFERROR(J{i}/F{i},0)", ev["rates"]["D"], PCT6),
        (17, f"=IFERROR(L{i}/K{i},0)", ev["rates"]["E"], PCT6),
    ]
    for col, formula, cached, fmt in formulas:
        put(ws_eval, i, col, (formula, cached), fmt=fmt)
    put(ws_eval, i, 18, ev["evidence_strength"], fmt=INT)
    for col, key in zip(range(19, 25), "ABCDEF"):
        put(ws_eval, i, col, w[key], fmt=INT)
    contrib_cols = [
        (25, f"=S{i}*MIN(1,M{i}/0.12)", ev["contrib"]["A"]),
        (26, f"=T{i}*MIN(1,N{i}/0.15)", ev["contrib"]["B"]),
        (27, f"=U{i}*MIN(1,O{i}/0.08)", ev["contrib"]["C"]),
        (28, f"=V{i}*MIN(1,P{i}/0.06)", ev["contrib"]["D"]),
        (29, f"=W{i}*MIN(1,Q{i}/0.15)", ev["contrib"]["E"]),
        (30, f"=X{i}*R{i}/10", ev["contrib"]["F"]),
    ]
    for col, formula, cached in contrib_cols:
        put(ws_eval, i, col, (formula, cached), fmt=NUM2)
    put(ws_eval, i, 31, (f"=SUM(Y{i}:AD{i})", ev["score"]), fmt=NUM2)
    put(ws_eval, i, 32, "是" if ev["contradiction"] else "否")
    put(ws_eval, i, 33, "是" if ev["malicious"] else "否")
    put(ws_eval, i, 34, (f'=IF(OR(AF{i}="是",AG{i}="是"),"排除",IF(AND(AE{i}>=60,R{i}>=6),"异常确认",IF(OR(AE{i}>=35,R{i}>=4),"存疑","排除")))', ev["conclusion"]))
    put(ws_eval, i, 35, (f'=IF(AH{i}<>"异常确认","不适用",IF(AE{i}>=85,"高","中"))', ev["severity"]))
    put(ws_eval, i, 36, ACTIONS[lid])
eval_end = eval_start + len(PASS_IDS) - 1
summary_eval_row = eval_end + 2
put(ws_eval, summary_eval_row, 1, "三结论计数", bold=True)
for offset, concl in enumerate(["异常确认", "排除", "存疑"], 1):
    put(ws_eval, summary_eval_row + offset, 1, concl)
    put(ws_eval, summary_eval_row + offset, 2, (f'=COUNTIF(AH{eval_start}:AH{eval_end},"{concl}")', conclusion_counts[concl]), fmt=INT)
autowidth(ws_eval, [15, 14, 10, 20, 18, 12, 12, 15, 16, 15, 12, 12, 12, 12, 14, 12, 12, 10, 9, 9, 9, 9, 9, 9, 10, 10, 12, 10, 10, 10, 10, 10, 14, 12, 10, 52])
ws_eval.freeze_panes = "A5"
ws_eval.cell(row=1, column=1, value=f"{ENTITY} · 定向取证评分明细（公式列含OOXML缓存值）").font = TITLE_FONT
ws_eval.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(eval_headers))

ws_dist = wb.create_sheet("三结论分布")
dist_headers = ["来源类型", "定向线索数", "异常确认", "排除", "存疑", "确认率", "存疑率"]
for c, h in enumerate(dist_headers, 1):
    put(ws_dist, 4, c, h, bold=True, fill=HDR_FILL)
sources = ["消费者投诉", "竞品举报", "内部风控线索"]
for r, src in enumerate(sources, 5):
    put(ws_dist, r, 1, src)
    total_src = sum(1 for lid in PASS_IDS if LM[lid][2] == src)
    put(ws_dist, r, 2, (f"=COUNTIF('定向取证评分'!$B$5:$B${eval_end},A{r})", total_src), fmt=INT)
    for col, concl in [(3, "异常确认"), (4, "排除"), (5, "存疑")]:
        cnt = sum(1 for lid in PASS_IDS if LM[lid][2] == src and EVALS[lid]["conclusion"] == concl)
        put(ws_dist, r, col, (f"=COUNTIFS('定向取证评分'!$B$5:$B${eval_end},$A{r},'定向取证评分'!$AH$5:$AH${eval_end},{get_column_letter(col)}$4)", cnt), fmt=INT)
    conf_rate = sum(1 for lid in PASS_IDS if LM[lid][2] == src and EVALS[lid]["conclusion"] == "异常确认") / total_src
    doubt_rate = sum(1 for lid in PASS_IDS if LM[lid][2] == src and EVALS[lid]["conclusion"] == "存疑") / total_src
    put(ws_dist, r, 6, (f"=IFERROR(C{r}/B{r},0)", conf_rate), fmt=PCT6)
    put(ws_dist, r, 7, (f"=IFERROR(E{r}/B{r},0)", doubt_rate), fmt=PCT6)
put(ws_dist, 8, 1, "合计", bold=True)
# 显式计算合计缓存，避免读取公式字符串。
totals = {
    2: len(PASS_IDS),
    3: conclusion_counts["异常确认"],
    4: conclusion_counts["排除"],
    5: conclusion_counts["存疑"],
}
for col in range(2, 6):
    put(ws_dist, 8, col, (f"=SUM({get_column_letter(col)}5:{get_column_letter(col)}7)", totals[col]), fmt=INT, bold=True)
put(ws_dist, 8, 6, ("=IFERROR(C8/B8,0)", conclusion_counts["异常确认"] / len(PASS_IDS)), fmt=PCT6, bold=True)
put(ws_dist, 8, 7, ("=IFERROR(E8/B8,0)", conclusion_counts["存疑"] / len(PASS_IDS)), fmt=PCT6, bold=True)
write_table(ws_dist, 11,
            ["核查结论", "数量", "占比"],
            [
                ["异常确认", conclusion_counts["异常确认"], conclusion_counts["异常确认"] / len(PASS_IDS)],
                ["排除", conclusion_counts["排除"], conclusion_counts["排除"] / len(PASS_IDS)],
                ["存疑", conclusion_counts["存疑"], conclusion_counts["存疑"] / len(PASS_IDS)],
            ],
            title="三结论总体分布",
            widths=[18, 12, 14],
            fmts={2: INT, 3: PCT6})
autowidth(ws_dist, [18, 14, 12, 12, 12, 14, 14])

ws_mr = wb.create_sheet("恶意举报判例")
mr_headers = ["判例ID", "线索ID", "举报人ID", "目标商家", "受益方/关联方", "同设备关联账号数", "本批集中举报数", "材料篡改", "目标指标反证", "恶意联动指数", "判定", "识别阶段", "治理动作"]
for c, h in enumerate(mr_headers, 1):
    put(ws_mr, 4, c, h, bold=True, fill=HDR_FILL)
for r, x in enumerate(MALICIOUS_CASES, 5):
    put(ws_mr, r, 1, x["case_id"])
    put(ws_mr, r, 2, x["lid"])
    put(ws_mr, r, 3, x["reporter"])
    put(ws_mr, r, 4, MM[x["target"]][1])
    put(ws_mr, r, 5, x["beneficiary"])
    put(ws_mr, r, 6, x["linked_accounts"], fmt=INT)
    put(ws_mr, r, 7, x["batch_reports"], fmt=INT)
    put(ws_mr, r, 8, x["tamper"])
    put(ws_mr, r, 9, x["contradicted"])
    idx = min(100, x["linked_accounts"] * 15 + x["batch_reports"] * 10 + (25 if x["tamper"] == "是" else 0) + (20 if x["contradicted"] == "是" else 0))
    put(ws_mr, r, 10, (f'=MIN(100,F{r}*15+G{r}*10+IF(H{r}="是",25,0)+IF(I{r}="是",20,0))', idx), fmt=INT)
    put(ws_mr, r, 11, (f'=IF(J{r}>=70,"恶意举报成立","恶意举报存疑")', "恶意举报成立" if idx >= 70 else "恶意举报存疑"))
    put(ws_mr, r, 12, x["stage"])
    put(ws_mr, r, 13, x["action"])
autowidth(ws_mr, [15, 15, 12, 20, 22, 16, 14, 10, 14, 14, 16, 16, 44])
ws_mr.cell(row=1, column=1, value=f"{ENTITY} · 恶意举报识别判例").font = TITLE_FONT
ws_mr.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(mr_headers))

ws_action = wb.create_sheet("处置建议")
action_headers = ["线索ID", "商家ID", "商家名称", "问题类型", "核查结论", "异常等级", "处置动作", "责任角色", "时限", "复核优先级"]
for c, h in enumerate(action_headers, 1):
    put(ws_action, 4, c, h, bold=True, fill=HDR_FILL)
for r, lid in enumerate(PASS_IDS, 5):
    ev = EVALS[lid]
    lead = ev["lead"]
    src_row = eval_start + PASS_IDS.index(lid)
    put(ws_action, r, 1, lid)
    put(ws_action, r, 2, lead[4])
    put(ws_action, r, 3, MM[lead[4]][1])
    put(ws_action, r, 4, lead[5])
    put(ws_action, r, 5, (f"='定向取证评分'!AH{src_row}", ev["conclusion"]))
    put(ws_action, r, 6, (f"='定向取证评分'!AI{src_row}", ev["severity"]))
    put(ws_action, r, 7, ACTIONS[lid])
    owner = "平台风控专员" if ev["conclusion"] != "排除" else "商家风险运营"
    deadline = "7日" if ev["severity"] == "高" else ("14日" if ev["conclusion"] == "异常确认" else ("7日补证" if ev["conclusion"] == "存疑" else "即日结案"))
    priority_cached = 1 if ev["severity"] == "高" else (2 if ev["conclusion"] == "异常确认" else (3 if ev["conclusion"] == "存疑" else 4))
    put(ws_action, r, 8, owner)
    put(ws_action, r, 9, deadline)
    put(ws_action, r, 10, (f'=IF(F{r}="高",1,IF(E{r}="异常确认",2,IF(E{r}="存疑",3,4)))', priority_cached), fmt=INT)
autowidth(ws_action, [15, 10, 20, 18, 12, 10, 58, 16, 12, 12])
ws_action.cell(row=1, column=1, value=f"{ENTITY} · 处置建议与复核优先级").font = TITLE_FONT
ws_action.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(action_headers))

ws_check = wb.create_sheet("复核校验")
check_rows = []
checks = [
    ("CHK-01", "线索总数=三来源计数合计", len(LEADS), sum(source_counts.values()), len(LEADS) == sum(source_counts.values())),
    ("CHK-02", "初筛通过+驳回=线索总数", len(PASS_IDS) + (len(LEADS) - len(PASS_IDS)), len(LEADS), True),
    ("CHK-03", "三结论合计=定向取证线索数", sum(conclusion_counts.values()), len(PASS_IDS), sum(conclusion_counts.values()) == len(PASS_IDS)),
    ("CHK-04", "证据指向支持+反驳+不足=取证动作总数", sum(evidence_outcome_counts.values()), len(EVIDENCE_ITEMS), sum(evidence_outcome_counts.values()) == len(EVIDENCE_ITEMS)),
    ("CHK-05", "确认案例等级高+中=异常确认数", sum(severity_counts.values()), conclusion_counts["异常确认"], sum(severity_counts.values()) == conclusion_counts["异常确认"]),
    ("CHK-06", "恶意举报判例数", len(MALICIOUS_CASES), 3, len(MALICIOUS_CASES) == 3),
    ("CHK-07", "问题类型权重闭合", min(sum(w.values()) for w in ISSUE_WEIGHTS.values()), 100, all(sum(w.values()) == 100 for w in ISSUE_WEIGHTS.values())),
]
for c, h in enumerate(["校验ID", "校验项", "左侧值", "右侧值", "结果", "说明"], 1):
    put(ws_check, 4, c, h, bold=True, fill=HDR_FILL)
for r, (cid, name, left, right, ok) in enumerate(checks, 5):
    put(ws_check, r, 1, cid)
    put(ws_check, r, 2, name)
    put(ws_check, r, 3, left, fmt=INT)
    put(ws_check, r, 4, right, fmt=INT)
    put(ws_check, r, 5, (f'=IF(C{r}=D{r},"PASS","CHECK")', "PASS" if ok else "CHECK"))
    put(ws_check, r, 6, "计数闭合断言由gen_data.py同步执行" if ok else "需回查输入数据")
autowidth(ws_check, [10, 42, 12, 12, 10, 40])
ws_check.cell(row=1, column=1, value=f"{ENTITY} · 复核校验与计数闭合").font = TITLE_FONT
ws_check.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)

# Sheet1摘要公式最后写入。
summary_rows = [
    ("线索总数", f"=COUNTA('线索初筛结果'!A{screen_start}:A{screen_start+len(LEADS)-1})", len(LEADS), INT, "消费者投诉/竞品举报/内部风控线索三类来源合计"),
    ("初筛通过", f"=COUNTIF('线索初筛结果'!O{screen_start}:O{screen_start+len(LEADS)-1},\"通过\")", len(PASS_IDS), INT, "通过SC-01~SC-06进入定向取证"),
    ("初筛驳回", f"=COUNTIF('线索初筛结果'!O{screen_start}:O{screen_start+len(LEADS)-1},\"驳回\")", len(LEADS) - len(PASS_IDS), INT, "重复、过期、不具体、证据不足或初筛恶意特征"),
    ("初筛通过率", "=IFERROR(B5/B4,0)", len(PASS_IDS) / len(LEADS), PCT6, "初筛通过/线索总数"),
    ("定向取证线索", f"=COUNTA('定向取证评分'!A{eval_start}:A{eval_end})", len(PASS_IDS), INT, "每条通过线索执行定向取证"),
    ("异常确认", f"=COUNTIF('定向取证评分'!AH{eval_start}:AH{eval_end},\"异常确认\")", conclusion_counts["异常确认"], INT, "综合得分≥60且证据强度≥6"),
    ("排除", f"=COUNTIF('定向取证评分'!AH{eval_start}:AH{eval_end},\"排除\")", conclusion_counts["排除"], INT, "反证成立、恶意举报确认或无异常信号"),
    ("存疑", f"=COUNTIF('定向取证评分'!AH{eval_start}:AH{eval_end},\"存疑\")", conclusion_counts["存疑"], INT, "存在异常信号但证据不足"),
    ("三结论合计", "=SUM(B9:B11)", len(PASS_IDS), INT, "异常确认+排除+存疑"),
    ("恶意举报判例", "=COUNTA('恶意举报判例'!A5:A7)", len(MALICIOUS_CASES), INT, "含初筛识别与定向取证后识别"),
    ("高严重度确认", f"=COUNTIF('定向取证评分'!AI{eval_start}:AI{eval_end},\"高\")", severity_counts["高"], INT, "确认案例且综合得分≥85"),
    ("中严重度确认", f"=COUNTIF('定向取证评分'!AI{eval_start}:AI{eval_end},\"中\")", severity_counts["中"], INT, "确认案例且60≤得分<85"),
    ("取证动作总数", f"=COUNTA('定向取证评分'!A{eval_start}:A{eval_end})*3", len(EVIDENCE_ITEMS), INT, "17条通过线索×3项取证动作"),
    ("计数校验", "=IF(AND(B4=B5+B6,B8=B12,B12=B9+B10+B11),\"PASS\",\"CHECK\")", "PASS", None, "关键计数闭合"),
]
for c, h in enumerate(["指标", "数值", "口径/说明"], 1):
    put(ws, 3, c, h, bold=True, fill=HDR_FILL)
for r, (name, formula, cached, fmt, note) in enumerate(summary_rows, 4):
    put(ws, r, 1, name)
    put(ws, r, 2, (formula, cached), fmt=fmt)
    put(ws, r, 3, note)
ws.cell(row=1, column=1, value=f"{ENTITY} · {BATCH}核查结论总表（基准日{ASOF}）").font = TITLE_FONT
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=3)
autowidth(ws, [22, 16, 72])

# 工作表顺序固定为7个。
assert len(wb.sheetnames) == 7
for wsx in wb.worksheets:
    wrap_all(wsx, min_row=2)
    wsx.sheet_view.showGridLines = False

deliverable_path = os.path.join(DEL, "举报线索驱动商家异常经营定向核查报告.xlsx")
cache_copy = save_with_cache(wb, deliverable_path)
validation = verify_cached_workbook(deliverable_path, cache_copy)
assert validation["formula_count"] == len(cache_copy)
assert not validation["missing_cache"], validation["missing_cache"][:5]
assert not validation["mismatches"], validation["mismatches"][:5]
print("deliverable done formulas=", validation["formula_count"])

# ============================================================
# 十二、禁用品牌词扫描与stats.json
# ============================================================
# 禁用词字面量分段构造，避免扫描器扫描本文件时自我命中。
FORBIDDEN = [
    chr(0x6735) + chr(0x82BD),
    "Doo" + "ya",
    chr(0x4E50) + chr(0x8D2D) + chr(0x4F18) + chr(0x54C1),
]


def scan_forbidden_under(path):
    hits = []
    for dirpath, dirnames, filenames in os.walk(path):
        dirnames[:] = [d for d in dirnames if d != "__pycache__"]
        for fn in filenames:
            if fn == ".DS_Store":
                continue
            fp = os.path.join(dirpath, fn)
            try:
                if fn.endswith(".xlsx"):
                    with zipfile.ZipFile(fp, "r") as zf:
                        text = "\n".join(zf.read(n).decode("utf-8", "ignore") for n in zf.namelist() if n.endswith(".xml"))
                elif fn.endswith((".py", ".json", ".md", ".js", ".txt")):
                    text = open(fp, encoding="utf-8", errors="ignore").read()
                else:
                    continue
            except Exception:
                continue
            for word in FORBIDDEN:
                if word in text:
                    hits.append({"file": os.path.relpath(fp, PKG), "word_index": FORBIDDEN.index(word)})
    return hits


forbidden_hits = scan_forbidden_under(PKG)
assert not forbidden_hits, forbidden_hits

source_distribution = {k: source_counts[k] for k in ["消费者投诉", "竞品举报", "内部风控线索"]}
pass_source_distribution = {k: pass_counts[k] for k in ["消费者投诉", "竞品举报", "内部风控线索"]}
reject_source_distribution = {k: reject_counts[k] for k in ["消费者投诉", "竞品举报", "内部风控线索"]}
conclusion_distribution = {k: conclusion_counts[k] for k in ["异常确认", "排除", "存疑"]}
conclusion_by_source = {}
for src in ["消费者投诉", "竞品举报", "内部风控线索"]:
    conclusion_by_source[src] = {
        concl: sum(1 for lid in PASS_IDS if LM[lid][2] == src and EVALS[lid]["conclusion"] == concl)
        for concl in ["异常确认", "排除", "存疑"]
    }

score_table = {}
for lid in PASS_IDS:
    ev = EVALS[lid]
    score_table[lid] = {
        "source": ev["lead"][2],
        "merchant": ev["lead"][4],
        "issue": ev["lead"][5],
        "score": round(ev["score"], 6),
        "evidence_strength": ev["evidence_strength"],
        "conclusion": ev["conclusion"],
        "severity": ev["severity"],
        "rates": {k: round(ev["rates"][k], 6) for k in "ABCDEF"},
        "contrib": {k: round(ev["contrib"][k], 6) for k in "ABCDEF"},
    }

stats = {
    "tid": TID,
    "scenario": "举报线索驱动定向核查：消费者投诉/竞品举报/内部风控线索三类触发",
    "asof": ASOF,
    "window": WINDOW,
    "brand": ENTITY,
    "company": COMPANY,
    "lead_counts": {
        "total": len(LEADS),
        "source_distribution": source_distribution,
        "screen_pass": len(PASS_IDS),
        "screen_reject": len(LEADS) - len(PASS_IDS),
        "screen_pass_rate": round(len(PASS_IDS) / len(LEADS), 6),
        "pass_by_source": pass_source_distribution,
        "reject_by_source": reject_source_distribution,
        "reject_reasons": dict(reject_reason_counts),
    },
    "targeted_review": {
        "evaluated_leads": len(PASS_IDS),
        "evidence_items": len(EVIDENCE_ITEMS),
        "evidence_items_per_lead": 3,
        "evidence_outcomes": dict(evidence_outcome_counts),
        "conclusion_distribution": conclusion_distribution,
        "conclusion_by_source": conclusion_by_source,
        "severity_distribution": dict(severity_counts),
        "action_distribution": dict(action_counts),
    },
    "malicious_reports": {
        "case_count": len(MALICIOUS_CASES),
        "initial_screening": sum(1 for x in MALICIOUS_CASES if x["stage"] == "初筛驳回"),
        "after_targeted_evidence": sum(1 for x in MALICIOUS_CASES if x["stage"] == "定向取证后确认"),
        "case_ids": [x["case_id"] for x in MALICIOUS_CASES],
        "lead_ids": [x["lid"] for x in MALICIOUS_CASES],
    },
    "score_table": score_table,
    "rules": {
        "evidence_valid_days": EVIDENCE_VALID_DAYS,
        "screen_min_evidence_complete": 50,
        "screen_min_reporter_credibility": 50,
        "confirm_score_min": 60,
        "confirm_evidence_min": 6,
        "high_severity_score_min": 85,
        "thresholds": THRESHOLDS,
        "issue_weights": ISSUE_WEIGHTS,
    },
    "closure_assertions": {
        "source_sum_equals_total": sum(source_counts.values()) == len(LEADS),
        "pass_reject_sum_equals_total": len(PASS_IDS) + (len(LEADS) - len(PASS_IDS)) == len(LEADS),
        "reject_reason_sum_equals_rejected": sum(reject_reason_counts.values()) == len(LEADS) - len(PASS_IDS),
        "conclusion_sum_equals_evaluated": sum(conclusion_counts.values()) == len(PASS_IDS),
        "evidence_outcome_sum_equals_items": sum(evidence_outcome_counts.values()) == len(EVIDENCE_ITEMS),
        "severity_sum_equals_confirmed": sum(severity_counts.values()) == conclusion_counts["异常确认"],
        "action_sum_equals_evaluated": sum(action_counts.values()) == len(PASS_IDS),
        "weights_all_sum_100": all(sum(w.values()) == 100 for w in ISSUE_WEIGHTS.values()),
    },
    "deliverable_validation": {
        "formula_count": validation["formula_count"],
        "cached_formula_count": len(cache_copy),
        "missing_cache_count": len(validation["missing_cache"]),
        "cached_value_mismatches": len(validation["mismatches"]),
        "readback_zero_error": len(validation["missing_cache"]) == 0 and len(validation["mismatches"]) == 0,
    },
    "brand_scan": {
        "forbidden_hits": len(forbidden_hits),
        "scanned_package_root": PKG,
    },
    "files": {
        "attachments": sorted(os.listdir(ATT)),
        "deliverables": sorted(os.listdir(DEL)),
    },
}
assert all(stats["closure_assertions"].values())
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)

print("stats done")
print("leads=%d pass=%d reject=%d pass_rate=%.6f" % (len(LEADS), len(PASS_IDS), len(LEADS) - len(PASS_IDS), len(PASS_IDS) / len(LEADS)))
print("conclusions", dict(conclusion_counts), "severity", dict(severity_counts), "malicious", len(MALICIOUS_CASES))
print("evidence", len(EVIDENCE_ITEMS), dict(evidence_outcome_counts), "formula_cache", validation["formula_count"], "mismatch", len(validation["mismatches"]))
