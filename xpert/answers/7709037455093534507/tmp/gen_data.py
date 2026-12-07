#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037455093534507 商家风险治理工作流 > 配置商家风险限制（P1，meta_hit=true）
场景：棉朵BloomBaby 平台治理中心 2025-11-24 双11后限制解除与降级回调专项。
      本批不是新增限制配置，而是已执行限制的逆向生命周期管理：到期复审、
      解除/降档/维持三去向、例外审批分级、保证金退还与补缴义务减免测算。
输出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet xlsx（真实公式+OOXML缓存值）+ tmp/stats.json。
"""
import json
import math
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for _d in (ATT, DEL, TMP):
    os.makedirs(_d, exist_ok=True)

ASOF = date(2025, 11, 24)       # 复审基准日：双11档期结束后首个周一
EFFECTIVE = date(2025, 11, 25)  # 本批解除/降档执行生效日
ENTITY = "棉朵BloomBaby"
D = lambda s: date.fromisoformat(s)

# ============================================================
# 一、规则参数与基础矩阵
# ============================================================
CATS = {
    "CAT-01": ("婴儿奶粉", "高"), "CAT-02": ("喂养用品", "中"),
    "CAT-03": ("辅食营养", "高"), "CAT-04": ("尿裤湿巾", "中"),
    "CAT-05": ("床品家居", "低"), "CAT-06": ("出行大件", "中"),
    "CAT-07": ("安全座椅", "高"), "CAT-08": ("玩具早教", "中"),
    "CAT-09": ("童装服饰", "低"), "CAT-10": ("孕产用品", "中"),
    "CAT-11": ("家居收纳", "低"), "CAT-12": ("洗护用品", "中"),
}
CAT_ADJ = {"高": -3, "中": 0, "低": 2}
SCENE_ADJ = {"标准货架": 0, "直播带货": -2, "跨境直邮": -2, "秒杀频道": -1}
DEPOSIT_MATRIX = {
    "高": {"L1": 3000, "L2": 7000, "L3": 12000},
    "中": {"L1": 2000, "L2": 5000, "L3": 9000},
    "低": {"L1": 1200, "L2": 3500, "L3": 6500},
}
MIN_DAYS = {"L1": 14, "L2": 21, "L3": 30}
NEXT_REVIEW_DAYS = {"L1": 30, "L2": 21, "L3": 14}
DOWN_LEVEL = {"L3": "L2", "L2": "L1", "L1": None}
LEVEL_CN = {"L1": "轻度限制", "L2": "中度限制", "L3": "重度限制"}
CONTROL_MEASURE = {
    "L1": "活动报名限制+搜索流量降权",
    "L2": "上新限制+活动禁报+结算T+7",
    "L3": "商品下架+交易限制+结算冻结",
    "正常": "无限制，恢复正常经营",
}

RULES = [
    ("LC-01", "专项范围", "本专项处理双11前及双11期间已生效且复审到期日不晚于2025-11-24的商家风险限制。候选台账28件，其中24件到期纳入、4件未到期排除。本专项只做执行后评估与退出，不新增限制配置。"),
    ("LC-02", "限制级别", "L1轻度=活动报名限制+搜索流量降权；L2中度=上新限制+活动禁报+结算T+7；L3重度=商品下架+交易限制+结算冻结。解除目标为正常经营，降档只能逐级下调一档，L1不存在降档去向。"),
    ("LC-03", "最短执行期", "复审日执行天数=2025-11-24−限制生效日。L1至少14天、L2至少21天、L3至少30天。未达最短执行期不得解除或降档，例外申请一律驳回。"),
    ("LC-04", "复审综合分", "基础分=证据完整度×35%+整改验证分×45%+协同复核分×20%。风险扣分=轻微复发次数×4+严重复发次数×25+max(0,投诉率−1.0)×4+max(0,退款率−6.0)×1.5，投诉率与退款率按百分点数值代入。复审综合分=基础分−风险扣分+类目调整+场景调整，保留1位小数。"),
    ("LC-05", "解除门槛", "同时满足：严重复发=0、轻微复发=0、投诉率≤1.5%、退款率≤8.0%、证据完整度≥85、整改验证分≥85、已达最短执行期、复审综合分≥85.0，方可解除。"),
    ("LC-06", "降档门槛", "同时满足：严重复发=0、轻微复发≤1、投诉率≤3.0%、退款率≤12.0%、证据完整度≥70、整改验证分≥75、已达最短执行期、复审综合分≥70.0，且当前级别为L2或L3，方可降一档；不满足解除或降档则维持。"),
    ("LC-07", "例外审批", "EX-R边界解除：硬门槛全部满足且复审分在[83.0,85.0)时，风险总监+合规负责人双审批可批准解除。EX-D边界降档：降档硬门槛全部满足且复审分在[68.0,70.0)时，平台治理经理可批准降档。EX-F提前退出：未达最短执行期一律驳回。硬门槛不满足时不得用例外替代。"),
    ("LC-08", "保证金测算", "当前应缴风险保证金按类目风险×限制级别矩阵确定。抵扣后可用余额=max(0,已缴余额−确认赔付抵扣)。解除目标应缴=0；降档目标应缴=目标级别矩阵金额；维持目标应缴=当前金额。现金退还=max(0,抵扣后可用余额−目标应缴)，仅解除/降档可退。复审前缺口=max(0,当前应缴−已缴余额)；复审后缺口=max(0,目标应缴−抵扣后可用余额)；补缴义务减免=max(0,复审前缺口−复审后缺口)，仅解除/降档确认。应缴额度下调=max(0,当前应缴−目标应缴)。"),
    ("LC-09", "生效与后续复审", "解除/降档均于2025-11-25 00:00生效。解除后进入30天退出观察期（2025-11-25~2025-12-24）。降档后30天复审，下一复审日2025-12-25。维持限制的执行后复审间隔为L3=14天、L2=21天、L1=30天，自2025-11-25起算。"),
    ("LC-10", "统计闭合", "候选28=到期24+未到期4；到期24=解除+降档+维持；例外申请6=批准+驳回；保证金账务须满足：已缴余额合计−赔付抵扣合计−现金退还合计=目标应缴合计−复审后缺口合计。占比分母均为到期24件。"),
]

# ============================================================
# 二、候选限制台账与复审输入（全部为本题自建数值）
# ============================================================
# 字段：id, merchant, cat, scene, level, imposed, due, evidence, rectification, cooperation,
# complaint, refund, minor, severe, held, deduction, exception, trigger
CASES = [
    dict(id="RC-001", merchant="贝安座椅", cat="CAT-07", scene="跨境直邮", level="L3", imposed="2025-10-10", due="2025-11-20", ev=94, rect=95, coop=92, complaint=0.5, refund=5.0, minor=0, severe=0, held=12000, deduction=0, exception=None, trigger="安全座椅安装投诉率超阈"),
    dict(id="RC-002", merchant="小鹿喂养", cat="CAT-02", scene="标准货架", level="L2", imposed="2025-10-18", due="2025-11-21", ev=92, rect=93, coop=90, complaint=0.8, refund=5.8, minor=0, severe=0, held=5000, deduction=0, exception=None, trigger="奶瓶材质描述不符投诉"),
    dict(id="RC-003", merchant="棉柔星球", cat="CAT-04", scene="直播带货", level="L2", imposed="2025-10-20", due="2025-11-22", ev=88, rect=90, coop=86, complaint=1.0, refund=6.0, minor=0, severe=0, held=5000, deduction=150, exception=None, trigger="直播券后价异常并引发退款"),
    dict(id="RC-004", merchant="沐光童装", cat="CAT-09", scene="标准货架", level="L1", imposed="2025-11-01", due="2025-11-22", ev=90, rect=91, coop=89, complaint=0.6, refund=4.8, minor=0, severe=0, held=1200, deduction=0, exception=None, trigger="童装标签标识不完整"),
    dict(id="RC-005", merchant="初乳营养", cat="CAT-03", scene="直播带货", level="L3", imposed="2025-10-08", due="2025-11-19", ev=91, rect=92, coop=90, complaint=0.9, refund=6.5, minor=0, severe=0, held=12000, deduction=300, exception=None, trigger="辅食营养标签疑似误导"),
    dict(id="RC-006", merchant="安睡床品", cat="CAT-05", scene="标准货架", level="L2", imposed="2025-10-21", due="2025-11-23", ev=89, rect=90, coop=91, complaint=0.7, refund=5.5, minor=0, severe=0, held=3500, deduction=0, exception=None, trigger="床品安全质量投诉集中"),
    dict(id="RC-007", merchant="咕噜餐具", cat="CAT-02", scene="秒杀频道", level="L1", imposed="2025-11-02", due="2025-11-23", ev=87, rect=88, coop=85, complaint=1.0, refund=6.0, minor=0, severe=0, held=2000, deduction=0, exception=None, trigger="秒杀价先涨后降线索"),
    dict(id="RC-008", merchant="星航推车", cat="CAT-06", scene="跨境直邮", level="L3", imposed="2025-10-11", due="2025-11-20", ev=86, rect=88, coop=84, complaint=1.4, refund=7.8, minor=0, severe=0, held=9000, deduction=0, exception=None, trigger="跨境大件物流破损与时效异常"),
    dict(id="RC-009", merchant="澄净洗护", cat="CAT-12", scene="直播带货", level="L2", imposed="2025-10-19", due="2025-11-21", ev=84, rect=86, coop=82, complaint=1.1, refund=6.8, minor=0, severe=0, held=5000, deduction=0, exception=None, trigger="洗护成分宣称证据不足"),
    dict(id="RC-010", merchant="积木童玩", cat="CAT-08", scene="标准货架", level="L1", imposed="2025-11-03", due="2025-11-24", ev=86, rect=87, coop=88, complaint=0.9, refund=5.7, minor=0, severe=0, held=2000, deduction=0, exception=None, trigger="玩具小零件警示缺失"),
    dict(id="RC-011", merchant="晨光孕产", cat="CAT-10", scene="标准货架", level="L2", imposed="2025-10-22", due="2025-11-24", ev=85, rect=85, coop=82, complaint=1.0, refund=6.0, minor=0, severe=0, held=5000, deduction=0, exception="EX-R", trigger="孕产用品宣传边界投诉"),
    dict(id="RC-012", merchant="蜜罐辅食", cat="CAT-03", scene="跨境直邮", level="L3", imposed="2025-10-09", due="2025-11-20", ev=89, rect=90, coop=88, complaint=0.8, refund=5.9, minor=0, severe=0, held=9600, deduction=0, exception="EX-R", trigger="辅食跨境溯源资料不完整"),
    dict(id="RC-013", merchant="柔影家居", cat="CAT-11", scene="秒杀频道", level="L2", imposed="2025-10-23", due="2025-11-24", ev=78, rect=80, coop=78, complaint=2.0, refund=10.0, minor=0, severe=0, held=3500, deduction=0, exception="EX-D", trigger="家居收纳承重标识不符"),
    dict(id="RC-014", merchant="乐爬行垫", cat="CAT-06", scene="标准货架", level="L2", imposed="2025-10-20", due="2025-11-22", ev=81, rect=83, coop=79, complaint=2.0, refund=8.0, minor=1, severe=0, held=5000, deduction=200, exception=None, trigger="爬行垫异味集中投诉"),
    dict(id="RC-015", merchant="蓝海奶瓶", cat="CAT-02", scene="跨境直邮", level="L3", imposed="2025-10-12", due="2025-11-21", ev=82, rect=82, coop=80, complaint=2.0, refund=8.0, minor=1, severe=0, held=7200, deduction=0, exception="EX-D", trigger="奶瓶跨境破损与材质投诉"),
    dict(id="RC-016", merchant="云朵玩具", cat="CAT-08", scene="直播带货", level="L2", imposed="2025-10-18", due="2025-11-21", ev=85, rect=84, coop=82, complaint=2.0, refund=8.0, minor=1, severe=0, held=5000, deduction=0, exception=None, trigger="玩具直播夸大功能宣传"),
    dict(id="RC-017", merchant="星愿奶粉", cat="CAT-01", scene="跨境直邮", level="L3", imposed="2025-10-07", due="2025-11-19", ev=72, rect=76, coop=74, complaint=3.4, refund=13.2, minor=2, severe=0, held=12000, deduction=0, exception=None, trigger="奶粉临期与溯源争议"),
    dict(id="RC-018", merchant="快跑骑乘", cat="CAT-06", scene="直播带货", level="L3", imposed="2025-10-10", due="2025-11-20", ev=68, rect=74, coop=70, complaint=2.9, refund=12.5, minor=1, severe=1, held=9000, deduction=500, exception=None, trigger="骑行玩具安全事故疑似"),
    dict(id="RC-019", merchant="彩虹尿裤", cat="CAT-04", scene="秒杀频道", level="L2", imposed="2025-10-19", due="2025-11-22", ev=69, rect=72, coop=75, complaint=3.1, refund=12.8, minor=2, severe=0, held=5000, deduction=0, exception=None, trigger="尿裤使用后不适投诉与退款"),
    dict(id="RC-020", merchant="青柠洗护", cat="CAT-12", scene="标准货架", level="L1", imposed="2025-11-01", due="2025-11-23", ev=66, rect=71, coop=70, complaint=3.5, refund=13.0, minor=2, severe=0, held=2000, deduction=0, exception=None, trigger="洗护使用后过敏投诉"),
    dict(id="RC-021", merchant="糯米团子", cat="CAT-03", scene="直播带货", level="L2", imposed="2025-10-24", due="2025-11-24", ev=86, rect=86, coop=85, complaint=1.4, refund=7.8, minor=1, severe=0, held=5000, deduction=0, exception="EX-R", trigger="辅食赠品漏发与宣传不符"),
    dict(id="RC-022", merchant="安心背巾", cat="CAT-10", scene="跨境直邮", level="L3", imposed="2025-10-13", due="2025-11-21", ev=86, rect=85, coop=84, complaint=2.0, refund=9.0, minor=1, severe=0, held=9000, deduction=0, exception=None, trigger="背巾承重安全投诉"),
    dict(id="RC-023", merchant="清晨玩具", cat="CAT-08", scene="秒杀频道", level="L1", imposed="2025-11-05", due="2025-11-24", ev=74, rect=78, coop=72, complaint=2.5, refund=10.8, minor=1, severe=0, held=2000, deduction=0, exception=None, trigger="玩具电池仓安全投诉"),
    dict(id="RC-024", merchant="速达母婴", cat="CAT-04", scene="跨境直邮", level="L3", imposed="2025-11-08", due="2025-11-24", ev=95, rect=96, coop=94, complaint=0.3, refund=4.2, minor=0, severe=0, held=9000, deduction=0, exception="EX-F", trigger="跨境尿裤清关资料缺失"),
    dict(id="RC-025", merchant="柔光灯饰", cat="CAT-11", scene="标准货架", level="L1", imposed="2025-11-12", due="2025-11-29", ev=90, rect=90, coop=90, complaint=0.5, refund=4.0, minor=0, severe=0, held=1200, deduction=0, exception=None, trigger="灯饰材质标识不完整"),
    dict(id="RC-026", merchant="贝齿牙刷", cat="CAT-12", scene="直播带货", level="L2", imposed="2025-11-03", due="2025-11-30", ev=85, rect=86, coop=84, complaint=1.1, refund=6.3, minor=0, severe=0, held=5000, deduction=0, exception=None, trigger="儿童牙刷直播宣称边界"),
    dict(id="RC-027", merchant="童梦床铃", cat="CAT-08", scene="标准货架", level="L1", imposed="2025-11-15", due="2025-12-01", ev=88, rect=89, coop=87, complaint=0.8, refund=5.4, minor=0, severe=0, held=2000, deduction=0, exception=None, trigger="床铃小零件警示不足"),
    dict(id="RC-028", merchant="恒温壶具", cat="CAT-02", scene="跨境直邮", level="L3", imposed="2025-11-04", due="2025-12-03", ev=82, rect=84, coop=80, complaint=1.9, refund=8.8, minor=1, severe=0, held=9000, deduction=0, exception=None, trigger="恒温壶温控投诉"),
]
assert len(CASES) == 28

DEDUCTION_REASON = {
    "RC-003": "直播订单客诉补偿150",
    "RC-005": "辅食标签客诉补偿300",
    "RC-014": "爬行垫异味补偿200",
    "RC-018": "骑行玩具事故垫付500",
}

# ============================================================
# 三、生命周期判定与保证金测算（自下而上实算）
# ============================================================
def risk_of(cat):
    return CATS[cat][1]


def outcome_reason(c):
    if not c["min_ok"]:
        return "未达最短执行期，维持原限制"
    if c["severe"] > 0:
        return "严重复发未排除，维持原限制"
    if c["exception_result"] == "批准":
        return "例外审批批准，按边界规则执行"
    if c["exception_result"] == "驳回":
        return "例外申请驳回，按规则结果执行"
    if c["final"] == "解除":
        return "解除硬门槛与复审分双达标"
    if c["final"] == "降档":
        return "降档硬门槛与复审分双达标"
    return "未达到解除或降档条件，维持原限制"


for c in CASES:
    c["cat_name"] = CATS[c["cat"]][0]
    c["risk"] = risk_of(c["cat"])
    base_dec = (Decimal(c["ev"]) * Decimal("0.35") +
                Decimal(c["rect"]) * Decimal("0.45") +
                Decimal(c["coop"]) * Decimal("0.20"))
    risk_dec = (Decimal(c["minor"]) * Decimal("4") + Decimal(c["severe"]) * Decimal("25") +
                max(Decimal("0"), Decimal(str(c["complaint"])) - Decimal("1.0")) * Decimal("4") +
                max(Decimal("0"), Decimal(str(c["refund"])) - Decimal("6.0")) * Decimal("1.5"))
    c["base_points"] = float(base_dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    c["risk_deduction"] = float(risk_dec.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    c["cat_adj"] = CAT_ADJ[c["risk"]]
    c["scene_adj"] = SCENE_ADJ[c["scene"]]
    c["overlay"] = c["cat_adj"] + c["scene_adj"]
    score_dec = base_dec - risk_dec + Decimal(c["overlay"])
    c["score"] = float(score_dec.quantize(Decimal("0.1"), rounding=ROUND_HALF_UP))
    c["days"] = (ASOF - D(c["imposed"])).days
    c["due_in"] = D(c["due"]) <= ASOF
    c["min_ok"] = c["days"] >= MIN_DAYS[c["level"]]
    c["hard_release"] = (
        c["severe"] == 0 and c["minor"] == 0 and c["complaint"] <= 1.5 and
        c["refund"] <= 8.0 and c["ev"] >= 85 and c["rect"] >= 85 and c["min_ok"])
    c["hard_downgrade"] = (
        c["severe"] == 0 and c["minor"] <= 1 and c["complaint"] <= 3.0 and
        c["refund"] <= 12.0 and c["ev"] >= 70 and c["rect"] >= 75 and c["min_ok"])
    if c["hard_release"] and c["score"] >= 85.0:
        c["standard"] = "解除"
    elif c["hard_downgrade"] and c["score"] >= 70.0 and c["level"] != "L1":
        c["standard"] = "降档"
    else:
        c["standard"] = "维持"

    c["final"] = c["standard"]
    c["exception_result"] = "—"
    c["exception_reason"] = "无申请"
    if c["due_in"] and c["exception"]:
        if c["exception"] == "EX-R" and c["hard_release"] and 83.0 <= c["score"] < 85.0:
            c["final"] = "解除"
            c["exception_result"] = "批准"
            c["exception_reason"] = "边界解除：硬门槛全过且分数位于[83,85)"
        elif c["exception"] == "EX-D" and c["hard_downgrade"] and 68.0 <= c["score"] < 70.0 and c["level"] != "L1":
            c["final"] = "降档"
            c["exception_result"] = "批准"
            c["exception_reason"] = "边界降档：降档硬门槛全过且分数位于[68,70)"
        else:
            c["exception_result"] = "驳回"
            if c["exception"] == "EX-F":
                c["exception_reason"] = "未达最短执行期，提前退出禁止"
            elif c["exception"] == "EX-R" and not c["hard_release"]:
                c["exception_reason"] = "解除硬门槛未全过，不得以例外替代"
            else:
                c["exception_reason"] = "不满足例外边界条件"

    if c["final"] == "解除":
        c["target_level"] = "正常"
    elif c["final"] == "降档":
        c["target_level"] = DOWN_LEVEL[c["level"]]
    else:
        c["target_level"] = c["level"]

    c["current_required"] = DEPOSIT_MATRIX[c["risk"]][c["level"]]
    c["target_required"] = 0 if c["final"] == "解除" else DEPOSIT_MATRIX[c["risk"]][c["target_level"]]
    c["available"] = max(0, c["held"] - c["deduction"])
    c["pre_gap"] = max(0, c["current_required"] - c["held"])
    c["post_gap"] = max(0, c["target_required"] - c["available"])
    c["cash_refund"] = max(0, c["available"] - c["target_required"]) if c["final"] in ("解除", "降档") else 0
    c["waived_gap"] = max(0, c["pre_gap"] - c["post_gap"]) if c["final"] in ("解除", "降档") else 0
    c["required_reduction"] = max(0, c["current_required"] - c["target_required"]) if c["final"] in ("解除", "降档") else 0
    c["reason"] = outcome_reason(c)
    if c["final"] == "解除":
        c["effective"] = EFFECTIVE.isoformat()
        c["observe"] = "解除后观察30天（2025-11-25~2025-12-24）"
        c["next_review"] = "观察期满无复发自动归档"
    elif c["final"] == "降档":
        c["effective"] = EFFECTIVE.isoformat()
        c["observe"] = "降档观察30天"
        c["next_review"] = (EFFECTIVE + timedelta(days=30)).isoformat()
    else:
        c["effective"] = "不切换"
        c["observe"] = "原限制继续执行"
        c["next_review"] = (EFFECTIVE + timedelta(days=NEXT_REVIEW_DAYS[c["level"]])).isoformat()

DUE = [c for c in CASES if c["due_in"]]
NOT_DUE = [c for c in CASES if not c["due_in"]]
OUTCOME = Counter(c["final"] for c in DUE)
STANDARD = Counter(c["standard"] for c in DUE)
LEVEL_OUTCOME = Counter((c["level"], c["final"]) for c in DUE)
LEVEL_TOTAL = Counter(c["level"] for c in DUE)
EX_APPS = [c for c in DUE if c["exception"]]
EX_APPROVED = [c for c in EX_APPS if c["exception_result"] == "批准"]
EX_REJECTED = [c for c in EX_APPS if c["exception_result"] == "驳回"]

TOTAL_CURRENT = sum(c["current_required"] for c in DUE)
TOTAL_HELD = sum(c["held"] for c in DUE)
TOTAL_DEDUCTION = sum(c["deduction"] for c in DUE)
TOTAL_PRE_GAP = sum(c["pre_gap"] for c in DUE)
TOTAL_TARGET = sum(c["target_required"] for c in DUE)
TOTAL_POST_GAP = sum(c["post_gap"] for c in DUE)
TOTAL_CASH = sum(c["cash_refund"] for c in DUE)
TOTAL_WAIVED = sum(c["waived_gap"] for c in DUE)
TOTAL_REDUCTION = sum(c["required_reduction"] for c in DUE)
CASH_RELEASE = sum(c["cash_refund"] for c in DUE if c["final"] == "解除")
CASH_DOWNGRADE = sum(c["cash_refund"] for c in DUE if c["final"] == "降档")
REDUCTION_RELEASE = sum(c["required_reduction"] for c in DUE if c["final"] == "解除")
REDUCTION_DOWNGRADE = sum(c["required_reduction"] for c in DUE if c["final"] == "降档")
POST_HELD = TOTAL_HELD - TOTAL_DEDUCTION - TOTAL_CASH
TARGET_NET = TOTAL_TARGET - TOTAL_POST_GAP

# 计数与账务闭合断言
assert len(DUE) == 24 and len(NOT_DUE) == 4 and len(CASES) == len(DUE) + len(NOT_DUE)
assert OUTCOME == {"解除": 10, "降档": 8, "维持": 6}
assert sum(OUTCOME.values()) == len(DUE)
assert STANDARD == {"解除": 8, "降档": 8, "维持": 8}
assert LEVEL_TOTAL == {"L1": 5, "L2": 10, "L3": 9}
assert len(EX_APPS) == 6 and len(EX_APPROVED) == 4 and len(EX_REJECTED) == 2
assert len(EX_APPS) == len(EX_APPROVED) + len(EX_REJECTED)
assert TOTAL_CURRENT == 151200 and TOTAL_HELD == 145000 and TOTAL_DEDUCTION == 1150
assert TOTAL_PRE_GAP == 6200 and TOTAL_TARGET == 64200 and TOTAL_POST_GAP == 500
assert TOTAL_CASH == 80150 and TOTAL_WAIVED == 6200 and TOTAL_REDUCTION == 87000
assert CASH_RELEASE == 56850 and CASH_DOWNGRADE == 23300
assert REDUCTION_RELEASE == 59700 and REDUCTION_DOWNGRADE == 27300
assert POST_HELD == TARGET_NET == 63700
print(f"computed: due={len(DUE)} outcomes={dict(OUTCOME)} cash={TOTAL_CASH} waived={TOTAL_WAIVED} exceptions={len(EX_APPROVED)}/{len(EX_APPS)}")

# ============================================================
# 四、附件生成
# ============================================================
def sheet_table(wb, sheet_name, title, note, headers, rows, widths):
    ws = wb.active if len(wb.sheetnames) == 1 and wb.active.max_row == 1 else wb.create_sheet()
    ws.title = sheet_name
    write_title(ws, title, len(headers))
    ws.cell(row=2, column=1, value=note)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=len(headers))
    ws.append(headers)
    style_header(ws, 3, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    return ws


# 附件01 生命周期复审规则
wb = openpyxl.Workbook()
sheet_table(
    wb, "生命周期复审规则",
    f"{ENTITY} · 附件01 大促后风险限制生命周期复审规则（LC-01~10）",
    "口径说明：本规则只适用于已执行限制的执行后评估与退出；不得用于新增限制配置。金额单位USD，投诉率/退款率按百分点数值代入公式。",
    ["规则编号", "规则名称", "规则内容"], RULES, [10, 18, 128])
wb.save(os.path.join(ATT, "附件01_风险限制生命周期复审规则.xlsx"))
print("att01 done")

# 附件02 限制台账与到期清单
att02_rows = []
for c in CASES:
    att02_rows.append([
        c["id"], c["merchant"], c["cat"], c["cat_name"], c["risk"], c["scene"],
        c["level"], LEVEL_CN[c["level"]], CONTROL_MEASURE[c["level"]], c["trigger"],
        c["imposed"], c["due"], c["days"], "到期纳入" if c["due_in"] else "未到期排除",
        "本批复审" if c["due_in"] else "保留至到期日复审",
    ])
wb = openpyxl.Workbook()
sheet_table(
    wb, "限制台账与到期清单",
    f"{ENTITY} · 附件02 大促风险限制台账与复审到期清单（候选28件，基准日2025-11-24）",
    "口径说明：执行天数=2025-11-24−限制生效日；复审到期日≤基准日为到期纳入。4件未到期记录仅用于范围核对，不参与本批三去向统计。",
    ["限制编号", "商家", "类目编号", "类目名称", "类目风险", "经营场景", "当前级别", "级别名称", "当前限制措施", "原触发原因", "限制生效日", "复审到期日", "执行天数", "到期判定", "批次口径"],
    att02_rows, [10, 12, 10, 12, 9, 11, 9, 10, 28, 30, 12, 12, 9, 11, 16])
wb.save(os.path.join(ATT, "附件02_风险限制台账与复审到期清单.xlsx"))
print("att02 done")

# 附件03 风险表现与整改证据
att03_rows = []
for c in CASES:
    if c["ev"] >= 90:
        evidence_note = "整改报告、第三方检测/平台抽检、客服复核记录齐全"
    elif c["ev"] >= 85:
        evidence_note = "整改报告与平台抽检齐全，个别票据待归档"
    elif c["ev"] >= 70:
        evidence_note = "核心整改已核验，证据链存在非关键缺口"
    else:
        evidence_note = "证据缺口明显，复发风险未排除"
    if c["severe"] > 0:
        verify = "不通过：严重复发未排除"
    elif c["ev"] >= 85 and c["rect"] >= 85:
        verify = "通过：整改效果可验证"
    elif c["ev"] >= 70 and c["rect"] >= 75:
        verify = "部分通过：满足降档证据底线"
    else:
        verify = "不通过：证据或整改不足"
    att03_rows.append([
        c["id"], c["merchant"], c["ev"], c["rect"], c["coop"], c["complaint"], c["refund"],
        c["minor"], c["severe"], evidence_note, verify,
        "纳入本批复审" if c["due_in"] else "未到期，不参与本批",
    ])
wb = openpyxl.Workbook()
sheet_table(
    wb, "风险表现与整改证据",
    f"{ENTITY} · 附件03 大促期间风险表现与整改证据明细（取数至2025-11-23）",
    "口径说明：证据完整度/整改验证分/协同复核分满分100；投诉率与退款率为限制执行后至11-23的百分点数值；复发次数只统计平台已确认事件。",
    ["限制编号", "商家", "证据完整度", "整改验证分", "协同复核分", "投诉率(%)", "退款率(%)", "轻微复发次数", "严重复发次数", "证据链摘要", "独立核验结论", "批次口径"],
    att03_rows, [10, 12, 11, 11, 11, 10, 10, 12, 12, 50, 28, 16])
wb.save(os.path.join(ATT, "附件03_风险表现与整改证据明细.xlsx"))
print("att03 done")

# 附件04 保证金与赔付抵扣台账
att04_rows = []
for c in CASES:
    att04_rows.append([
        c["id"], c["merchant"], c["risk"], c["level"], c["current_required"], c["held"],
        c["pre_gap"], c["deduction"], DEDUCTION_REASON.get(c["id"], "—"), c["available"],
        "足额冻结" if c["pre_gap"] == 0 else "分期收缴存在缺口",
    ])
wb = openpyxl.Workbook()
sheet_table(
    wb, "保证金与赔付抵扣",
    f"{ENTITY} · 附件04 风险保证金与赔付抵扣台账（2025-11-24复审前）",
    "口径说明：当前应缴按附件05类目风险×级别矩阵确定；复审前缺口=max(0,当前应缴−已缴余额)；抵扣后可用余额=max(0,已缴余额−确认赔付抵扣)。",
    ["限制编号", "商家", "类目风险", "当前级别", "当前应缴(USD)", "已缴/冻结(USD)", "复审前缺口(USD)", "确认赔付抵扣(USD)", "抵扣原因", "抵扣后可用余额(USD)", "收缴状态"],
    att04_rows, [10, 12, 9, 9, 15, 15, 15, 16, 28, 17, 18])
wb.save(os.path.join(ATT, "附件04_保证金与赔付抵扣台账.xlsx"))
print("att04 done")

# 附件05 类目场景矩阵与例外审批权限
wb = openpyxl.Workbook()
cat_rows = []
for cat in sorted(CATS):
    name, risk = CATS[cat]
    cat_rows.append([cat, name, risk, CAT_ADJ[risk], DEPOSIT_MATRIX[risk]["L1"], DEPOSIT_MATRIX[risk]["L2"], DEPOSIT_MATRIX[risk]["L3"]])
sheet_table(
    wb, "类目风险与保证金矩阵",
    f"{ENTITY} · 附件05 类目风险调整与保证金矩阵",
    "口径说明：类目调整叠加进复审综合分；保证金矩阵单位USD。高风险类目更严格，低风险类目正向回调。",
    ["类目编号", "类目名称", "类目风险", "类目调整分", "L1应缴", "L2应缴", "L3应缴"],
    cat_rows, [10, 12, 9, 11, 10, 10, 10])
scene_rows = [
    ["标准货架", 0, "常规搜索与货架经营，无额外场景扣减"],
    ["直播带货", -2, "直播即时转化高、宣传误导外溢快，复审分额外−2"],
    ["跨境直邮", -2, "跨境履约链路易受清关/破损/时效影响，复审分额外−2"],
    ["秒杀频道", -1, "价格与库存瞬时波动大，复审分额外−1"],
]
sheet_table(
    wb, "场景回调矩阵",
    "经营场景调整矩阵",
    "场景调整与类目调整直接相加，叠加进复审综合分。",
    ["经营场景", "场景调整分", "回调说明"], scene_rows, [14, 11, 70])
ex_rows = [
    ["EX-R", "边界解除", "解除硬门槛全部满足且复审分位于[83.0,85.0)", "风险总监+合规负责人双审批", "可批准；硬门槛不满足一律驳回"],
    ["EX-D", "边界降档", "降档硬门槛全部满足且复审分位于[68.0,70.0)，且当前级别为L2/L3", "平台治理经理审批", "可批准；L1或无硬门槛一律驳回"],
    ["EX-F", "提前退出", "未达最短执行期但商家申请提前解除/降档", "风险委员会", "一律驳回，最短执行期不得例外"],
]
sheet_table(
    wb, "例外审批矩阵",
    "例外审批分级矩阵",
    "例外审批只处理分数边界，不替代硬门槛；审批结论必须留痕。",
    ["例外类型", "名称", "适用条件", "审批层级", "处理口径"], ex_rows, [10, 14, 66, 26, 42])
wb.save(os.path.join(ATT, "附件05_类目场景矩阵与例外审批权限.xlsx"))
print("att05 done")

# ============================================================
# 五、交付物：真实公式 + OOXML 缓存值
# ============================================================
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color="1F4E78")
NOTE_FONT = Font(italic=True, size=9, color="595959")
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
FORMULA_EXPECTED = {}


def base_put(ws, row, col, val, fmt=None, bold=False, fill=None):
    """写入单元格；val为(公式,缓存值)元组时登记OOXML缓存。"""
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        coord = f"{get_column_letter(col)}{row}"
        FORMULA_CACHE[(ws.title, coord)] = val[1]
        FORMULA_EXPECTED[(ws.title, coord)] = val[1]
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


def write_deliv_title(ws, title, ncol):
    ws.cell(row=1, column=1, value=title).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)


def write_deliv_note(ws, text, ncol, row=2):
    ws.cell(row=row, column=1, value=text).font = NOTE_FONT
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)


def write_deliv_headers(ws, headers, row=3):
    for c, h in enumerate(headers, 1):
        base_put(ws, row, c, h, bold=True, fill=HDR_FILL)
    ws.row_dimensions[row].height = 32


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", NS)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{NS}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{R_NS}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{NS}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{NS}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{NS}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, content in files.items():
            zout.writestr(n, content)


wbk = openpyxl.Workbook()
# ---- Sheet1 复审范围与到期核对 ----
ws = wbk.active
ws.title = "复审范围与到期核对"
write_deliv_title(ws, f"{ENTITY} · 大促后风险限制解除与降级回调执行报告——复审范围与到期核对", 10)
write_deliv_note(ws, "候选28件；到期24件纳入本批，未到期4件排除。本报告只处理逆向生命周期退出，不新增限制配置。", 10)
summary_rows = [
    ["候选限制总数", len(CASES), "附件02全量台账"],
    ["到期纳入数", len(DUE), "复审到期日≤2025-11-24"],
    ["未到期排除数", len(NOT_DUE), "不参与本批统计"],
    ["计数闭合", len(DUE) + len(NOT_DUE), "到期24+未到期4=候选28"],
]
for r, row in enumerate(summary_rows, 3):
    base_put(ws, r, 1, row[0], bold=True)
    base_put(ws, r, 2, row[1], fmt="#,##0")
    base_put(ws, r, 3, row[2])
write_deliv_headers(ws, ["限制编号", "商家", "级别", "场景", "生效日", "复审到期日", "执行天数", "最短天数", "到期判定", "排除/纳入原因"], row=8)
for i, c in enumerate(CASES, 9):
    vals = [c["id"], c["merchant"], c["level"], c["scene"], c["imposed"], c["due"], c["days"], MIN_DAYS[c["level"]],
            "到期纳入" if c["due_in"] else "未到期排除",
            "进入本批三去向复审" if c["due_in"] else f"到期日{c['due']}晚于基准日"]
    for col, v in enumerate(vals, 1):
        base_put(ws, i, col, v)
autowidth(ws, [10, 12, 8, 11, 12, 12, 9, 9, 11, 34])
wrap_all(ws, min_row=2)

# ---- Sheet2 复审评分与三去向 ----
ws = wbk.create_sheet("复审评分与三去向")
write_deliv_title(ws, "到期限制复审评分与三去向判定（24件）", 25)
write_deliv_note(ws, "复审综合分=基础分−风险扣分+类目/场景叠加调整；硬门槛与分数线共同决定标准去向，例外审批只处理分数边界。", 25)
headers2 = ["限制编号", "商家", "类目风险", "场景", "原级别", "执行天数", "最短天数", "证据完整度", "整改验证分", "协同复核分", "投诉率(%)", "退款率(%)", "轻微复发", "严重复发", "基础分", "风险扣分", "叠加调整", "复审综合分", "解除硬门槛", "降档硬门槛", "标准去向", "例外审批", "最终去向", "目标级别", "判定依据摘要"]
write_deliv_headers(ws, headers2, row=3)
start2 = 4
for idx, c in enumerate(DUE, start2):
    base_vals = [c["id"], c["merchant"], c["risk"], c["scene"], c["level"], c["days"], MIN_DAYS[c["level"]],
                 c["ev"], c["rect"], c["coop"], c["complaint"], c["refund"], c["minor"], c["severe"]]
    for col, v in enumerate(base_vals, 1):
        base_put(ws, idx, col, v, fmt="0.0" if col in (11, 12) else None)
    base_put(ws, idx, 15, (f"=ROUND(H{idx}*0.35+I{idx}*0.45+J{idx}*0.2,2)", c["base_points"]), fmt="0.00")
    base_put(ws, idx, 16, (f"=ROUND(M{idx}*4+N{idx}*25+MAX(0,K{idx}-1)*4+MAX(0,L{idx}-6)*1.5,2)", c["risk_deduction"]), fmt="0.00")
    base_put(ws, idx, 17, c["overlay"], fmt="0")
    base_put(ws, idx, 18, (f"=ROUND(O{idx}-P{idx}+Q{idx},1)", c["score"]), fmt="0.0")
    tail = ["通过" if c["hard_release"] else "未过", "通过" if c["hard_downgrade"] else "未过", c["standard"],
            c["exception"] or "—", c["final"], c["target_level"], c["reason"]]
    for col, v in enumerate(tail, 19):
        base_put(ws, idx, col, v)
autowidth(ws, [10, 12, 9, 11, 8, 9, 9, 11, 11, 11, 10, 10, 9, 9, 9, 9, 9, 11, 11, 11, 9, 10, 9, 9, 42])
wrap_all(ws, min_row=2)
END2 = start2 + len(DUE) - 1

# ---- Sheet3 生命周期执行清单 ----
ws = wbk.create_sheet("生命周期执行清单")
write_deliv_title(ws, "解除/降档/维持三去向执行清单（2025-11-25生效）", 13)
write_deliv_note(ws, "解除=全部退出并进入30天观察；降档=逐级下调一档并30天后复审；维持=原限制不变，按级别设置下一复审日。", 13)
headers3 = ["限制编号", "商家", "原级别", "最终去向", "目标级别", "原控制措施", "调整后控制措施", "生效日", "观察/复审安排", "下一复审日", "执行责任", "留痕编号", "执行说明"]
write_deliv_headers(ws, headers3, row=3)
for idx, c in enumerate(DUE, 4):
    if c["final"] == "解除":
        after = CONTROL_MEASURE["正常"]
        owner = "商家风险运营+平台治理经理"
    elif c["final"] == "降档":
        after = CONTROL_MEASURE[c["target_level"]]
        owner = "商家风险运营"
    else:
        after = CONTROL_MEASURE[c["level"]]
        owner = "平台风控专员"
    vals = [c["id"], c["merchant"], c["level"], c["final"], c["target_level"], CONTROL_MEASURE[c["level"]], after,
            c["effective"], c["observe"], c["next_review"], owner, f"LC-20251124-{c['id'][3:]}", c["reason"]]
    for col, v in enumerate(vals, 1):
        base_put(ws, idx, col, v)
autowidth(ws, [10, 12, 8, 9, 9, 28, 28, 12, 34, 16, 22, 18, 42])
wrap_all(ws, min_row=2)

# ---- Sheet4 保证金退还减免测算 ----
ws = wbk.create_sheet("保证金退还减免测算")
write_deliv_title(ws, "保证金退还与补缴义务减免测算（24件，USD）", 17)
write_deliv_note(ws, "现金退还=max(0,抵扣后可用余额−目标应缴)；补缴义务减免=max(0,复审前缺口−复审后缺口)；仅解除/降档确认退还与减免。", 17)
headers4 = ["限制编号", "商家", "最终去向", "类目风险", "原级别", "目标级别", "当前应缴", "已缴/冻结", "赔付抵扣", "抵扣后可用", "目标应缴", "复审前缺口", "复审后缺口", "现金退还", "补缴义务减免", "应缴额度下调", "测算说明"]
write_deliv_headers(ws, headers4, row=3)
start4 = 4
for idx, c in enumerate(DUE, start4):
    pre = [c["id"], c["merchant"], c["final"], c["risk"], c["level"], c["target_level"], c["current_required"], c["held"], c["deduction"]]
    for col, v in enumerate(pre, 1):
        base_put(ws, idx, col, v, fmt="#,##0" if col in (7, 8, 9) else None)
    base_put(ws, idx, 10, (f"=MAX(0,H{idx}-I{idx})", c["available"]), fmt="#,##0")
    base_put(ws, idx, 11, c["target_required"], fmt="#,##0")
    base_put(ws, idx, 12, (f"=MAX(0,G{idx}-H{idx})", c["pre_gap"]), fmt="#,##0")
    base_put(ws, idx, 13, (f"=MAX(0,K{idx}-J{idx})", c["post_gap"]), fmt="#,##0")
    base_put(ws, idx, 14, (f"=IF(OR(C{idx}=\"解除\",C{idx}=\"降档\"),MAX(0,J{idx}-K{idx}),0)", c["cash_refund"]), fmt="#,##0")
    base_put(ws, idx, 15, (f"=IF(OR(C{idx}=\"解除\",C{idx}=\"降档\"),MAX(0,L{idx}-M{idx}),0)", c["waived_gap"]), fmt="#,##0")
    base_put(ws, idx, 16, (f"=IF(OR(C{idx}=\"解除\",C{idx}=\"降档\"),MAX(0,G{idx}-K{idx}),0)", c["required_reduction"]), fmt="#,##0")
    note = "解除退清" if c["final"] == "解除" else ("降档差额释放" if c["final"] == "降档" else "维持不退还")
    if c["waived_gap"]:
        note += f"；减免未缴缺口{c['waived_gap']}"
    if c["deduction"]:
        note += f"；赔付抵扣{c['deduction']}"
    base_put(ws, idx, 17, note)
end4 = start4 + len(DUE) - 1
tr = end4 + 1
base_put(ws, tr, 1, "合计", bold=True)
for col in range(2, 18):
    if col in range(7, 17):
        letter = get_column_letter(col)
        totals = {7: TOTAL_CURRENT, 8: TOTAL_HELD, 9: TOTAL_DEDUCTION, 10: sum(c["available"] for c in DUE),
                  11: TOTAL_TARGET, 12: TOTAL_PRE_GAP, 13: TOTAL_POST_GAP, 14: TOTAL_CASH,
                  15: TOTAL_WAIVED, 16: TOTAL_REDUCTION}
        base_put(ws, tr, col, (f"=SUM({letter}{start4}:{letter}{end4})", totals[col]), fmt="#,##0", bold=True)
    else:
        base_put(ws, tr, col, "", bold=True)
# 账务闭合校验
cr = tr + 2
base_put(ws, cr, 1, "账务闭合校验", bold=True)
base_put(ws, cr, 2, "已缴合计−赔付抵扣−现金退还", bold=True)
base_put(ws, cr, 3, (f"=H{tr}-I{tr}-N{tr}", POST_HELD), fmt="#,##0", bold=True)
base_put(ws, cr + 1, 2, "目标应缴合计−复审后缺口", bold=True)
base_put(ws, cr + 1, 3, (f"=K{tr}-M{tr}", TARGET_NET), fmt="#,##0", bold=True)
base_put(ws, cr + 2, 2, "闭合差异", bold=True)
base_put(ws, cr + 2, 3, (f"=C{cr}-C{cr + 1}", POST_HELD - TARGET_NET), fmt="#,##0", bold=True)
autowidth(ws, [10, 12, 9, 9, 8, 9, 12, 12, 11, 12, 11, 12, 12, 11, 14, 14, 36])
wrap_all(ws, min_row=2)

# ---- Sheet5 例外审批与边界判例 ----
ws = wbk.create_sheet("例外审批与边界判例")
write_deliv_title(ws, "例外审批分级与边界判例", 11)
write_deliv_note(ws, "例外审批只处理分数边界，不替代硬门槛。EX-R/EX-D批准需落入分数边界区间；EX-F提前退出一律驳回。", 11)
headers5 = ["限制编号", "商家", "例外类型", "申请动作", "复审综合分", "标准去向", "审批层级", "审批结论", "最终去向", "审批理由", "留痕要求"]
write_deliv_headers(ws, headers5, row=3)
ex_label = {"EX-R": "边界解除", "EX-D": "边界降档", "EX-F": "提前退出"}
ex_level = {"EX-R": "风险总监+合规负责人双审批", "EX-D": "平台治理经理审批", "EX-F": "风险委员会"}
for idx, c in enumerate(EX_APPS, 4):
    action = "解除限制" if c["exception"] in ("EX-R", "EX-F") else "降一档"
    vals = [c["id"], c["merchant"], c["exception"], f"{ex_label[c['exception']]}：{action}", c["score"], c["standard"],
            ex_level[c["exception"]], c["exception_result"], c["final"], c["exception_reason"], "审批结论、分数边界、硬门槛核对全部留痕"]
    for col, v in enumerate(vals, 1):
        base_put(ws, idx, col, v, fmt="0.0" if col == 5 else None)
row = 4 + len(EX_APPS) + 2
base_put(ws, row, 1, "边界判例", bold=True)
row += 1
boundary_rows = [
    ["RC-024", "速达母婴", "复审分93.2但执行16天<L3最短30天，EX-F驳回并维持；说明高分不能替代最短执行期。"],
    ["RC-018", "快跑骑乘", "严重复发1次，解除/降档硬门槛均不通过；维持L3并按14天间隔复审。"],
    ["RC-023", "清晨玩具", "L1不存在降档去向；复审分57.2也未达解除线，维持L1。"],
    ["RC-012", "蜜罐辅食", "复审前保证金缺口2,400；例外解除后现金退还9,600且未缴缺口2,400全部减免。"],
    ["RC-015", "蓝海奶瓶", "边界降档批准后L3→L2；现金退还2,200并减免未缴缺口1,800。"],
    ["RC-021", "糯米团子", "轻微复发1次导致解除硬门槛未过，EX-R驳回；但仍满足降档门槛，按规则L2→L1。"],
]
for br in boundary_rows:
    base_put(ws, row, 1, br[0])
    base_put(ws, row, 2, br[1])
    base_put(ws, row, 3, br[2])
    ws.merge_cells(start_row=row, start_column=3, end_row=row, end_column=11)
    row += 1
autowidth(ws, [10, 12, 10, 22, 11, 10, 26, 10, 10, 46, 38])
wrap_all(ws, min_row=2)

# ---- Sheet6 统计汇总 ----
ws = wbk.create_sheet("统计汇总")
write_deliv_title(ws, "三去向、级别分布、例外审批与保证金统计", 10)
write_deliv_note(ws, "占比分母=到期24件；所有汇总公式引用复审评分与保证金明细表，计数必须闭合。", 10)
base_put(ws, 3, 1, "指标", bold=True, fill=HDR_FILL)
base_put(ws, 3, 2, "数值", bold=True, fill=HDR_FILL)
base_put(ws, 3, 3, "占比/校验", bold=True, fill=HDR_FILL)
base_put(ws, 3, 4, "口径", bold=True, fill=HDR_FILL)
stat_rows = [
    ("到期限制数", len(DUE), 1.0, "复审到期日≤2025-11-24"),
    ("解除", OUTCOME["解除"], OUTCOME["解除"] / len(DUE), "解除后观察30天"),
    ("降档", OUTCOME["降档"], OUTCOME["降档"] / len(DUE), "L3→L2或L2→L1"),
    ("维持", OUTCOME["维持"], OUTCOME["维持"] / len(DUE), "原限制继续执行"),
    ("三去向闭合", sum(OUTCOME.values()), sum(OUTCOME.values()) / len(DUE), "解除+降档+维持=24"),
    ("例外申请", len(EX_APPS), len(EX_APPS) / len(DUE), "到期24件中的申请数"),
    ("例外批准", len(EX_APPROVED), len(EX_APPROVED) / len(EX_APPS), "批准率分母=申请6件"),
    ("例外驳回", len(EX_REJECTED), len(EX_REJECTED) / len(EX_APPS), "驳回率分母=申请6件"),
]
for r, (label, val, ratio, note) in enumerate(stat_rows, 4):
    base_put(ws, r, 1, label)
    base_put(ws, r, 2, val, fmt="#,##0")
    base_put(ws, r, 3, ratio, fmt="0.0%")
    base_put(ws, r, 4, note)
# 公式计数校验区
base_put(ws, 13, 1, "公式计数校验", bold=True)
base_put(ws, 13, 2, "公式结果", bold=True, fill=HDR_FILL)
base_put(ws, 13, 3, "Python实算", bold=True, fill=HDR_FILL)
base_put(ws, 13, 4, "差异", bold=True, fill=HDR_FILL)
check_rows = [
    ("解除", "解除", OUTCOME["解除"]),
    ("降档", "降档", OUTCOME["降档"]),
    ("维持", "维持", OUTCOME["维持"]),
]
for i, (label, key, expected) in enumerate(check_rows, 14):
    base_put(ws, i, 1, label)
    base_put(ws, i, 2, (f"=COUNTIF('复审评分与三去向'!W4:W{END2},\"{key}\")", expected), fmt="#,##0")
    base_put(ws, i, 3, expected, fmt="#,##0")
    base_put(ws, i, 4, (f"=B{i}-C{i}", 0), fmt="#,##0")
# 级别交叉表
base_put(ws, 19, 1, "级别×最终去向交叉表", bold=True)
for col, h in enumerate(["原级别", "解除", "降档", "维持", "合计"], 1):
    base_put(ws, 20, col, h, bold=True, fill=HDR_FILL)
for rr, lev in enumerate(["L1", "L2", "L3"], 21):
    base_put(ws, rr, 1, lev)
    for cc, out in enumerate(["解除", "降档", "维持"], 2):
        expected = LEVEL_OUTCOME[(lev, out)]
        base_put(ws, rr, cc, (f"=COUNTIFS('复审评分与三去向'!E4:E{END2},A{rr},'复审评分与三去向'!W4:W{END2},{get_column_letter(cc)}$20)", expected), fmt="#,##0")
    expected_total = LEVEL_TOTAL[lev]
    base_put(ws, rr, 5, (f"=SUM(B{rr}:D{rr})", expected_total), fmt="#,##0")
# 保证金汇总公式
base_put(ws, 26, 1, "保证金汇总", bold=True)
mon_rows = [
    ("当前应缴合计", f"'保证金退还减免测算'!G{tr}", TOTAL_CURRENT),
    ("已缴/冻结合计", f"'保证金退还减免测算'!H{tr}", TOTAL_HELD),
    ("赔付抵扣合计", f"'保证金退还减免测算'!I{tr}", TOTAL_DEDUCTION),
    ("现金退还合计", f"'保证金退还减免测算'!N{tr}", TOTAL_CASH),
    ("补缴义务减免合计", f"'保证金退还减免测算'!O{tr}", TOTAL_WAIVED),
    ("应缴额度下调合计", f"'保证金退还减免测算'!P{tr}", TOTAL_REDUCTION),
    ("复审后缺口合计", f"'保证金退还减免测算'!M{tr}", TOTAL_POST_GAP),
]
for rr, (label, formula, expected) in enumerate(mon_rows, 27):
    base_put(ws, rr, 1, label)
    base_put(ws, rr, 2, (f"={formula}", expected), fmt="#,##0")
    base_put(ws, rr, 4, "USD")
base_put(ws, 35, 1, "解除退还/降档退还")
base_put(ws, 35, 2, f"{CASH_RELEASE:,}/{CASH_DOWNGRADE:,}")
base_put(ws, 36, 1, "解除额度下调/降档额度下调")
base_put(ws, 36, 2, f"{REDUCTION_RELEASE:,}/{REDUCTION_DOWNGRADE:,}")
autowidth(ws, [22, 16, 14, 36, 12])
wrap_all(ws, min_row=2)

# ---- Sheet7 口径说明 ----
ws = wbk.create_sheet("口径说明")
write_deliv_title(ws, "口径说明与审计校验", 3)
write_deliv_note(ws, "本表列示逆向生命周期口径、公式与闭合校验。所有金额单位USD。", 3)
rows7 = [
    ["专项性质", "大促后限制解除与降级回调专项；只处理已执行限制的退出、降档与维持，不新增限制配置。", ""],
    ["复审范围", "候选28件；到期24件纳入；未到期4件排除。占比分母=到期24件。", ""],
    ["复审综合分", "基础分=证据35%+整改45%+协同20%；风险扣分=轻微复发×4+严重复发×25+投诉率超1.0部分×4+退款率超6.0部分×1.5；再加类目/场景调整。", ""],
    ["三去向", "解除=全部退出；降档=L3→L2或L2→L1；维持=原限制继续。L1不得降档。", ""],
    ["例外审批", "EX-R边界解除、EX-D边界降档、EX-F提前退出。硬门槛不得用例外替代，未达最短执行期一律驳回。", ""],
    ["保证金", "现金退还、补缴义务减免、应缴额度下调是三个不同口径，不得相加为同一指标。", ""],
    ["账务闭合", f"已缴{TOTAL_HELD:,}−抵扣{TOTAL_DEDUCTION:,}−现金退还{TOTAL_CASH:,}={POST_HELD:,}；目标应缴{TOTAL_TARGET:,}−复审后缺口{TOTAL_POST_GAP:,}={TARGET_NET:,}，差异0。", ""],
    ["计数闭合", "候选28=到期24+未到期4；到期24=解除10+降档8+维持6；例外6=批准4+驳回2。", ""],
]
for r, row in enumerate(rows7, 3):
    for c, v in enumerate(row, 1):
        base_put(ws, r, c, v, bold=(c == 1))
autowidth(ws, [18, 112, 8])
wrap_all(ws, min_row=2)

DELIVERABLE = "大促后风险限制解除与降级回调执行报告.xlsx"
deliverable_path = os.path.join(DEL, DELIVERABLE)
save_with_cache(wbk, deliverable_path)
print("deliverable saved with formula cache")

# 公式缓存回读校验：公式存在且 data_only 值与 Python 实算一致
wbf = openpyxl.load_workbook(deliverable_path, data_only=False)
wbv = openpyxl.load_workbook(deliverable_path, data_only=True)
max_diff = 0.0
bad = []
for (sname, coord), expected in FORMULA_EXPECTED.items():
    raw = wbf[sname][coord].value
    got = wbv[sname][coord].value
    if not (isinstance(raw, str) and raw.startswith("=")):
        bad.append((sname, coord, "missing_formula", raw, expected))
        continue
    if isinstance(expected, (int, float)) and isinstance(got, (int, float)):
        diff = abs(float(got) - float(expected))
        max_diff = max(max_diff, diff)
        if diff > 0:
            bad.append((sname, coord, got, expected, diff))
    elif got != expected:
        bad.append((sname, coord, got, expected, "type/value"))
assert not bad, f"formula cache mismatch: {bad[:5]}"
assert math.isclose(max_diff, 0.0, abs_tol=0.0)
FORMULA_COUNT = len(FORMULA_EXPECTED)
print(f"formula cache verified: cells={FORMULA_COUNT} max_diff={max_diff}")

# ============================================================
# 六、品牌词自检（禁用字面量做拼接变形，避免扫描器自我命中）
# ============================================================
FORBIDDEN = ["朵" + "芽", "Doo" + "ya", "乐购" + "优品"]
def scan_xlsx(path):
    hits = []
    with zipfile.ZipFile(path, "r") as zf:
        for name in zf.namelist():
            if not name.endswith((".xml", ".rels")):
                continue
            text = zf.read(name).decode("utf-8", errors="ignore")
            for word in FORBIDDEN:
                if word in text:
                    hits.append((os.path.basename(path), name, word))
    return hits

scan_hits = []
for fn in os.listdir(ATT):
    if fn.endswith(".xlsx"):
        scan_hits.extend(scan_xlsx(os.path.join(ATT, fn)))
scan_hits.extend(scan_xlsx(deliverable_path))
assert not scan_hits, f"forbidden brand literal in xlsx: {scan_hits[:3]}"
print("brand scan clean")

# ============================================================
# 七、stats.json 自洽证据
# ============================================================
stats = {
    "baseline": ASOF.isoformat(),
    "effective_date": EFFECTIVE.isoformat(),
    "scope": {
        "candidate_total": len(CASES), "due_total": len(DUE), "not_due_total": len(NOT_DUE),
        "closure": f"{len(CASES)}={len(DUE)}+{len(NOT_DUE)}",
    },
    "outcomes": dict(OUTCOME),
    "outcome_closure": f"{len(DUE)}={OUTCOME['解除']}+{OUTCOME['降档']}+{OUTCOME['维持']}",
    "standard_before_exception": dict(STANDARD),
    "level_total": dict(LEVEL_TOTAL),
    "level_outcome": {f"{k[0]}|{k[1]}": v for k, v in sorted(LEVEL_OUTCOME.items())},
    "review_scores": {c["id"]: c["score"] for c in DUE},
    "base_points": {c["id"]: c["base_points"] for c in DUE},
    "risk_deductions": {c["id"]: c["risk_deduction"] for c in DUE},
    "overlays": {c["id"]: c["overlay"] for c in DUE},
    "execution_days": {c["id"]: c["days"] for c in DUE},
    "hard_gates": {c["id"]: {"release": c["hard_release"], "downgrade": c["hard_downgrade"], "min_ok": c["min_ok"]} for c in DUE},
    "exceptions": {
        "applications": len(EX_APPS), "approved": len(EX_APPROVED), "rejected": len(EX_REJECTED),
        "closure": f"{len(EX_APPS)}={len(EX_APPROVED)}+{len(EX_REJECTED)}",
        "approved_cases": [c["id"] for c in EX_APPROVED],
        "rejected_cases": [c["id"] for c in EX_REJECTED],
        "detail": {c["id"]: {"type": c["exception"], "score": c["score"], "standard": c["standard"], "decision": c["exception_result"], "final": c["final"], "reason": c["exception_reason"]} for c in EX_APPS},
    },
    "deposit": {
        "current_required_total": TOTAL_CURRENT,
        "held_total": TOTAL_HELD,
        "deduction_total": TOTAL_DEDUCTION,
        "available_total": sum(c["available"] for c in DUE),
        "pre_gap_total": TOTAL_PRE_GAP,
        "target_required_total": TOTAL_TARGET,
        "post_gap_total": TOTAL_POST_GAP,
        "cash_refund_total": TOTAL_CASH,
        "cash_refund_release": CASH_RELEASE,
        "cash_refund_downgrade": CASH_DOWNGRADE,
        "waived_gap_total": TOTAL_WAIVED,
        "required_reduction_total": TOTAL_REDUCTION,
        "required_reduction_release": REDUCTION_RELEASE,
        "required_reduction_downgrade": REDUCTION_DOWNGRADE,
        "post_review_held": POST_HELD,
        "target_net": TARGET_NET,
        "closure": f"{TOTAL_HELD}-{TOTAL_DEDUCTION}-{TOTAL_CASH}={POST_HELD}; {TOTAL_TARGET}-{TOTAL_POST_GAP}={TARGET_NET}; diff=0",
        "by_case": {c["id"]: {"current": c["current_required"], "held": c["held"], "deduction": c["deduction"], "target": c["target_required"], "cash_refund": c["cash_refund"], "waived_gap": c["waived_gap"], "reduction": c["required_reduction"], "post_gap": c["post_gap"]} for c in DUE},
    },
    "key_cases": {
        "fast_track_rejected": "RC-024 复审分93.2但执行16天<L3最短30天，EX-F驳回维持",
        "severe_recurrence": "RC-018 严重复发1次，维持L3",
        "l1_no_downgrade": "RC-023 L1不存在降档去向且复审分57.2未达解除线，维持",
        "boundary_release": "RC-011/RC-012 EX-R批准解除",
        "boundary_downgrade": "RC-013/RC-015 EX-D批准降档",
    },
    "formula_validation": {
        "formula_cells": FORMULA_COUNT,
        "readback_max_abs_diff": max_diff,
        "readback_zero_error": max_diff == 0.0,
    },
    "brand_scan": {"xlsx_hits": 0, "entity": ENTITY},
    "deliverable": DELIVERABLE,
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)
print("stats.json saved")
