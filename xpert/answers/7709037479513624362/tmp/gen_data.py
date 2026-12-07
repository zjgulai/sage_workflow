#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037479513624362 客户咨询处理工作流 > 匹配客服处理规则（P1，meta_hit=true）
场景：棉朵BloomBaby 双11售后退换规则批量匹配。基准日 2025-11-18，客服系统导出
天猫/京东/抖音/小程序四端 20 张待分派工单。任务：按 8 类意图体系做复合意图归类，
逐案计算类目差异化退换窗口与保修期，按渠道/客户等级与规则上限计算首次响应截止，
判定升级路径，并显式覆盖窗口恰好边界日判例。

产出：attachments 5 份 xlsx + deliverables 1 份 xlsx + tmp/stats.json。
所有规则命中、窗口状态、保修状态、响应时限、升级判定与统计均由本脚本从明细重算。
"""
import json
import os
import sys
from collections import Counter
from datetime import date, datetime, timedelta

import openpyxl
from openpyxl.utils import get_column_letter

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

TID = "7709037479513624362"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = date(2025, 11, 18)
ASOF_S = ASOF.isoformat()

# ================= 一、8类意图体系与规则库 =================
INTENTS = {
    "I1": {"name": "安全隐患", "priority": 1},
    "I2": {"name": "投诉舆情", "priority": 2},
    "I3": {"name": "履约物流", "priority": 3},
    "I6": {"name": "商品差错", "priority": 4},
    "I7": {"name": "退款账务", "priority": 5},
    "I5": {"name": "质量保修", "priority": 6},
    "I4": {"name": "售后退换", "priority": 7},
    "I8": {"name": "咨询及其他", "priority": 8},
}

def intent_label(code):
    return f"{code}{INTENTS[code]['name']}"

RULES = [
    {"id": "BB-R01", "name": "安全隐患紧急处置", "priority": "P0", "cap_h": 1,
     "trigger": "工单存在人身安全、健康不良反应、疑似过敏、误食/窒息或结构失效伤人风险",
     "action": "立即安抚并提示停用/隔离商品，锁定批次与证据，建立质量安全事件"},
    {"id": "BB-R02", "name": "投诉舆情升级", "priority": "P0", "cap_h": 2,
     "trigger": "明确威胁曝光、差评扩散、媒体/监管/平台投诉，或已形成舆情风险表述",
     "action": "先稳定情绪并确认事实，承诺限时回电，不做超出授权赔偿承诺"},
    {"id": "BB-R03", "name": "未收到货/物流异常", "priority": "P1", "cap_h": 4,
     "trigger": "过预计送达日未收到、物流停滞≥24小时、系统签收但客户否认收货",
     "action": "核查承运商轨迹与派送记录，优先恢复履约；退款诉求暂作次意图登记"},
    {"id": "BB-R04", "name": "运输破损/少件漏发", "priority": "P1", "cap_h": 4,
     "trigger": "到货外箱/内件破损、漏液、少件或漏发，且属于履约交付差异",
     "action": "核验照片/视频与装箱记录，按破损补发、换货或退款处理"},
    {"id": "BB-R05", "name": "错发商品/型号", "priority": "P1", "cap_h": 4,
     "trigger": "实收商品/SKU/颜色/型号与订单明细不一致",
     "action": "核对订单SKU、仓内拣货记录与客户实物，优先补发正确商品"},
    {"id": "BB-R06", "name": "窗口内退货退款", "priority": "P2", "cap_h": 8,
     "trigger": "个人原因退货退款，申请日≤签收日+类目退货窗口天数，且符合商品状态约束",
     "action": "生成退货地址与逆向物流指引，入库验收后原路退款"},
    {"id": "BB-R07", "name": "窗口外退货协商", "priority": "P2", "cap_h": 12,
     "trigger": "个人原因退货退款，申请日>签收日+类目退货窗口天数",
     "action": "告知窗口外原则不可退；按客户等级/商品状态做善意协商或拒绝留痕"},
    {"id": "BB-R08", "name": "窗口内换货", "priority": "P2", "cap_h": 8,
     "trigger": "换货诉求，申请日≤签收日+类目换货窗口天数，且符合商品状态约束",
     "action": "校验库存后创建换货单，旧品入库验收或免检后发出新品"},
    {"id": "BB-R09", "name": "保修内质量维修", "priority": "P1", "cap_h": 12,
     "trigger": "质量/功能故障，已超退换窗口但申请日≤签收日+类目保修天数",
     "action": "创建保修工单，核验故障证据与批次，安排免费维修/部件更换"},
    {"id": "BB-R10", "name": "保修期外质量处理", "priority": "P3", "cap_h": 24,
     "trigger": "质量/功能故障，申请日>签收日+类目保修天数，或类目无保修且已超售后窗口",
     "action": "告知过保口径，提供付费维修/配件或善意方案评估"},
    {"id": "BB-R11", "name": "退款进度/支付异常", "priority": "P1", "cap_h": 4,
     "trigger": "重复扣款、金额不符、退款未到账、原路退回失败等账务异常",
     "action": "核对支付流水与退款流水，冻结重复金额并发起财务复核"},
    {"id": "BB-R12", "name": "使用咨询/产品咨询", "priority": "P3", "cap_h": 8,
     "trigger": "尺码、用法、护理、适配、保养等咨询，无售后处置诉求",
     "action": "引用知识库与商品页事实答复，必要时给安全使用提醒"},
    {"id": "BB-R13", "name": "无法归类/信息不足", "priority": "P1", "cap_h": 4,
     "trigger": "诉求动作不明确、关键事实缺失或无法落入其他规则",
     "action": "转二线客服补全事实，先做澄清提问，不直接承诺退换/赔偿"},
]
RULE = {r["id"]: r for r in RULES}
assert len(RULES) == 13 and len(RULE) == 13

# ================= 二、类目售后窗口与保修参数 =================
POLICIES = {
    "纸尿裤": {"return_days": 15, "exchange_days": 15, "warranty_days": 0,
               "condition": "未开封且外包装完好；消耗品不设保修", "scope": "不适用"},
    "奶粉": {"return_days": 15, "exchange_days": 15, "warranty_days": 0,
             "condition": "未拆封且防伪封签完整；消耗品不设保修", "scope": "不适用"},
    "辅食": {"return_days": 15, "exchange_days": 15, "warranty_days": 0,
             "condition": "未拆封且在保质期内；消耗品不设保修", "scope": "不适用"},
    "洗护": {"return_days": 7, "exchange_days": 7, "warranty_days": 0,
             "condition": "未拆封且泵头/封口完整；消耗品不设保修", "scope": "不适用"},
    "玩具": {"return_days": 15, "exchange_days": 30, "warranty_days": 180,
             "condition": "个人原因退换需未拆封；质量故障不受未拆封限制", "scope": "电子/结构功能故障180天"},
    "出行装备": {"return_days": 30, "exchange_days": 30, "warranty_days": 365,
               "condition": "个人原因退换需未使用且配件齐全；质量故障不受未使用限制", "scope": "车架/铰链/制动等功能故障365天"},
}

# ================= 三、渠道×等级首次响应矩阵 =================
CHANNELS = ["天猫", "京东", "抖音", "小程序"]
LEVELS = ["普通", "银卡", "VIP"]
SLA_MATRIX = {
    "天猫": {"普通": 4.0, "银卡": 3.0, "VIP": 2.0},
    "京东": {"普通": 4.0, "银卡": 3.0, "VIP": 2.0},
    "抖音": {"普通": 2.0, "银卡": 1.5, "VIP": 1.0},
    "小程序": {"普通": 6.0, "银卡": 4.0, "VIP": 3.0},
}

# ================= 四、工单事实（附件01） =================
# 字段含义见附件01/05。信号列是客服系统从工单事实抽取的客观特征，不是最终规则标签。
TICKETS = [
    dict(id="BB1101", created="2025-11-18 08:35", channel="天猫", level="普通", order="TM202511150018", sku="NB-DB01-L", product="棉朵纸尿裤L码", category="纸尿裤", sign="2025-11-04", amount=129.00,
         text="纸尿裤买多了，未开封，想退两包并退款。", action="退货退款", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="未开封", extra="客户无投诉表述"),
    dict(id="BB1102", created="2025-11-18 09:05", channel="天猫", level="VIP", order="TM202511090126", sku="BS-300", product="婴儿洗发沐浴露", category="洗护", sign="2025-11-10", amount=89.00,
         text="沐浴露香味不喜欢，未开封，想退货。", action="退货退款", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="未开封", extra="VIP客户，态度平稳"),
    dict(id="BB1103", created="2025-11-18 09:20", channel="抖音", level="银卡", order="DY202511020071", sku="TK-100", product="早教积木套装", category="玩具", sign="2025-11-03", amount=159.00,
         text="早教积木买重复了，包装没拆，今天想退。", action="退货退款", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="未拆封", extra="申请日需按边界日口径判断"),
    dict(id="BB1104", created="2025-11-18 10:05", channel="京东", level="普通", order="JD202510190233", sku="BB-1000", product="轻便婴儿车", category="出行装备", sign="2025-10-20", amount=899.00,
         text="婴儿车尺寸不合适，未使用，想退货退款。", action="退货退款", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="未使用，配件齐全", extra="高客单退货"),
    dict(id="BB1105", created="2025-11-18 10:40", channel="小程序", level="普通", order="XM202511010355", sku="MF-02", product="婴幼儿营养奶粉2段", category="奶粉", sign="2025-11-03", amount=268.00,
         text="奶粉段位买错，罐体未拆封，想退货。", action="退货退款", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="未拆封，封签完整", extra="申请日需按边界日口径判断"),
    dict(id="BB1106", created="2025-11-18 11:10", channel="天猫", level="银卡", order="TM202510280166", sku="NB-DB01-XL", product="棉朵纸尿裤XL码", category="纸尿裤", sign="2025-10-31", amount=139.00,
         text="纸尿裤尺码不合适，未开封，想退。", action="退货退款", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="未开封", extra="客户接受解释，未要求升级"),
    dict(id="BB1107", created="2025-11-18 11:35", channel="抖音", level="普通", order="DY202511020097", sku="SF-150", product="果蔬辅食礼盒", category="辅食", sign="2025-11-03", amount=79.00,
         text="辅食口味选错，未开封，不想退钱，换成果蔬味。", action="换货", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="未开封", extra="只需换货不需退款"),
    dict(id="BB1108", created="2025-11-18 12:05", channel="京东", level="VIP", order="JD202505200188", sku="ET-60", product="早教故事机", category="玩具", sign="2025-05-25", amount=329.00,
         text="早教故事机用了几个月后无法开机，希望保修维修。", action="维修", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="电子功能故障", payment="无", goods_state="已使用", extra="故障视频已上传"),
    dict(id="BB1109", created="2025-11-18 13:00", channel="天猫", level="普通", order="TM202411150092", sku="BB-1100", product="双人折叠婴儿车", category="出行装备", sign="2024-11-18", amount=1299.00,
         text="婴儿车遮阳篷铰链损坏，不能正常折叠遮阳，要求保修。", action="维修", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="结构功能故障", payment="无", goods_state="已使用", extra="无夹伤/坠落/侵权伤害描述"),
    dict(id="BB1110", created="2025-11-18 14:20", channel="小程序", level="银卡", order="XM202505100044", sku="MT-80", product="音乐积木桌", category="玩具", sign="2025-05-15", amount=199.00,
         text="积木音乐模块不响了，想知道还能不能维修、费用怎么算。", action="维修", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="电子功能故障", payment="无", goods_state="已使用", extra="客户未明确威胁投诉"),
    dict(id="BB1111", created="2025-11-18 09:50", channel="抖音", level="普通", order="DY202511100210", sku="NB-DB01-M", product="棉朵纸尿裤M码", category="纸尿裤", sign="", amount=119.00,
         text="订单过了预计送达日还没到，物流30小时不动，再不解决就退款。", action="退款", safety=False, complaint=False, logistics="物流停滞", stagnant_h=30, error="无", quality="无", payment="无", goods_state="未收货", extra="预计送达日2025-11-16"),
    dict(id="BB1112", created="2025-11-18 10:15", channel="天猫", level="普通", order="TM202511060301", sku="MF-01", product="婴幼儿营养奶粉1段", category="奶粉", sign="", amount=286.00,
         text="奶粉订单物流停滞96小时，孩子快断粮了，要求先处理退款。", action="退款", safety=False, complaint=False, logistics="物流停滞", stagnant_h=96, error="无", quality="无", payment="无", goods_state="未收货", extra="物流最后更新2025-11-14 10:20"),
    dict(id="BB1113", created="2025-11-18 15:05", channel="京东", level="普通", order="JD202511140089", sku="BS-300-2", product="婴儿洗发沐浴露双支装", category="洗护", sign="2025-11-16", amount=139.00,
         text="沐浴露到货外箱压破，瓶身漏液，要求处理。", action="退换处理", safety=False, complaint=False, logistics="无", stagnant_h=0, error="运输破损", quality="无", payment="无", goods_state="到货破损", extra="破损照片2张"),
    dict(id="BB1114", created="2025-11-18 16:10", channel="抖音", level="VIP", order="DY202511120022", sku="TK-100-P", product="早教积木套装粉色款", category="玩具", sign="2025-11-15", amount=169.00,
         text="收到的是TK-100蓝色款，但我拍的是粉色款，要求换正确型号。", action="换货", safety=False, complaint=False, logistics="无", stagnant_h=0, error="错发商品", quality="无", payment="无", goods_state="未拆封", extra="实物颜色与订单SKU不一致"),
    dict(id="BB1115", created="2025-11-18 17:30", channel="天猫", level="银卡", order="TM202511110276", sku="SF-80", product="婴幼儿辅食米粉", category="辅食", sign="2025-11-12", amount=158.00,
         text="辅食订单被重复扣款158元，请核查退回多扣金额。", action="退款", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="重复扣款", goods_state="已签收", extra="两笔扣款流水尾号相同"),
    dict(id="BB1116", created="2025-11-18 18:20", channel="小程序", level="普通", order="XM202511080331", sku="NB-DB01-NB", product="棉朵纸尿裤NB码", category="纸尿裤", sign="2025-11-11", amount=99.00,
         text="新生儿NB码和S码怎么选？红屁屁护理要注意什么？", action="咨询", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="已签收", extra="无退换诉求"),
    dict(id="BB1117", created="2025-11-18 19:05", channel="天猫", level="VIP", order="TM202511130045", sku="BS-300", product="婴儿洗发沐浴露", category="洗护", sign="2025-11-14", amount=89.00,
         text="宝宝用后皮肤发红，疑似过敏，已停用，要求退款并给说法。", action="退款", safety=True, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="已拆封使用", extra="健康不良反应信号"),
    dict(id="BB1118", created="2025-11-18 20:10", channel="京东", level="普通", order="JD202511070308", sku="TK-100", product="早教积木套装", category="玩具", sign="2025-11-09", amount=159.00,
         text="积木表面有多处划痕，客服一直不解决，今晚不给方案就曝光到平台并投诉。", action="赔偿/解决", safety=False, complaint=True, logistics="无", stagnant_h=0, error="无", quality="外观质量问题", payment="无", goods_state="已使用", extra="明确曝光与投诉威胁"),
    dict(id="BB1119", created="2025-11-18 21:40", channel="抖音", level="银卡", order="DY202511080117", sku="BB-1000", product="轻便婴儿车", category="出行装备", sign="2025-11-10", amount=899.00,
         text="这个东西不太行，你们看着办。", action="不明确", safety=False, complaint=False, logistics="无", stagnant_h=0, error="无", quality="无", payment="无", goods_state="已签收", extra="未说明退货/换货/维修/咨询"),
    dict(id="BB1120", created="2025-11-18 22:55", channel="小程序", level="VIP", order="XM202511130208", sku="MF-02", product="婴幼儿营养奶粉2段", category="奶粉", sign="2025-11-17", amount=268.00,
         text="物流显示已签收但我没有收到，快递也说不上来，要求退款。", action="退款", safety=False, complaint=False, logistics="签收争议", stagnant_h=0, error="无", quality="无", payment="无", goods_state="未实际收到", extra="系统签收但客户否认收货"),
]
assert len(TICKETS) == 20 and len({t["id"] for t in TICKETS}) == 20

# ================= 五、计算：意图、窗口/保修、规则、时限、升级 =================
def parse_dt(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M")

def parse_date(s):
    return date.fromisoformat(s) if s else None

def detect_intents(t):
    codes = set()
    if t["safety"]:
        codes.add("I1")
    if t["complaint"]:
        codes.add("I2")
    if t["logistics"] in {"未收到货", "物流停滞", "签收争议"}:
        codes.add("I3")
    if t["error"] in {"运输破损", "少件漏发", "错发商品"}:
        codes.add("I6")
    if t["payment"] != "无":
        codes.add("I7")
    # 非退货场景中的独立退款/赔偿诉求进入退款账务；普通“退货退款”不重复计 I7。
    if t["action"] == "退款" and t["payment"] == "无":
        codes.add("I7")
    if t["quality"] != "无":
        codes.add("I5")
    if t["action"] in {"退货退款", "换货", "退换处理"} and not (t["safety"] or t["complaint"]):
        codes.add("I4")
    if t["action"] == "咨询" or not codes:
        codes.add("I8")
    ordered = sorted(codes, key=lambda c: INTENTS[c]["priority"])
    return ordered

def deadlines(t):
    p = POLICIES[t["category"]]
    sign = parse_date(t["sign"])
    app = parse_dt(t["created"]).date()
    out = {
        "sign_date": sign,
        "app_date": app,
        "return_deadline": sign + timedelta(days=p["return_days"]) if sign else None,
        "exchange_deadline": sign + timedelta(days=p["exchange_days"]) if sign else None,
        "warranty_deadline": sign + timedelta(days=p["warranty_days"]) if sign and p["warranty_days"] else None,
    }
    for key in ("return", "exchange", "warranty"):
        dl = out[f"{key}_deadline"]
        if dl is None:
            out[f"{key}_status"] = "不适用"
            out[f"{key}_outside_days"] = None
        else:
            diff = (app - dl).days
            out[f"{key}_outside_days"] = max(diff, 0)
            out[f"{key}_status"] = "窗口内" if diff <= 0 else f"窗口外{diff}天"
            if key == "warranty":
                out[f"{key}_status"] = "保修期内" if diff <= 0 else f"保修期外{diff}天"
    return out

def match_rule(t, d):
    if t["safety"]:
        return "BB-R01"
    if t["complaint"]:
        return "BB-R02"
    if t["logistics"] in {"未收到货", "物流停滞", "签收争议"}:
        return "BB-R03"
    if t["error"] == "运输破损" or t["error"] == "少件漏发":
        return "BB-R04"
    if t["error"] == "错发商品":
        return "BB-R05"
    if t["payment"] != "无":
        return "BB-R11"
    if t["quality"] != "无" or t["action"] == "维修":
        if d["warranty_deadline"] is not None and d["app_date"] <= d["warranty_deadline"]:
            return "BB-R09"
        return "BB-R10"
    if t["action"] == "退货退款":
        return "BB-R06" if d["return_deadline"] is not None and d["app_date"] <= d["return_deadline"] else "BB-R07"
    if t["action"] == "换货":
        return "BB-R08" if d["exchange_deadline"] is not None and d["app_date"] <= d["exchange_deadline"] else "BB-R07"
    if t["action"] == "咨询":
        return "BB-R12"
    return "BB-R13"

def escalation(t, rule_id, d):
    vip = t["level"] == "VIP"
    amt = t["amount"]
    q = t["quality"]
    if rule_id == "BB-R01":
        return True, "质量安全组→客服主管", "强制：安全/健康不良反应信号"
    if rule_id == "BB-R02":
        return True, "客服主管→品牌合规联络员", "强制：明确曝光/投诉舆情风险"
    if rule_id == "BB-R03":
        if t["stagnant_h"] >= 72:
            return True, "物流专员", f"条件触发：物流停滞{t['stagnant_h']}小时≥72小时"
        if t["logistics"] == "签收争议":
            return True, "物流专员", "条件触发：系统签收但客户否认收货"
        return False, "不升级", f"条件未触发：停滞{t['stagnant_h']}小时<72小时且非签收争议"
    if rule_id == "BB-R04":
        if amt >= 300:
            return True, "仓储质控组", f"条件触发：破损工单金额{amt:.2f}元≥300元"
        return False, "不升级", f"条件未触发：破损工单金额{amt:.2f}元<300元"
    if rule_id == "BB-R05":
        if vip or amt >= 500:
            why = "VIP客户" if vip else f"工单金额{amt:.2f}元≥500元"
            return True, "仓储主管", f"条件触发：错发且{why}"
        return False, "不升级", "条件未触发：非VIP且金额<500元"
    if rule_id == "BB-R06":
        if amt >= 500:
            return True, "售后主管", f"条件触发：退货金额{amt:.2f}元≥500元"
        return False, "不升级", f"条件未触发：退货金额{amt:.2f}元<500元"
    if rule_id == "BB-R07":
        outside = d["return_outside_days"] or 0
        if (vip and outside <= 7) or amt >= 500:
            return True, "售后主管", f"条件触发：VIP且窗口外{outside}天≤7天" if vip else f"条件触发：金额{amt:.2f}元≥500元"
        return False, "不升级", f"条件未触发：非VIP且金额{amt:.2f}元<500元"
    if rule_id == "BB-R08":
        if amt >= 500:
            return True, "售后主管", f"条件触发：换货金额{amt:.2f}元≥500元"
        return False, "不升级", f"条件未触发：换货金额{amt:.2f}元<500元且无缺货事实"
    if rule_id == "BB-R09":
        if "电子" in q or "结构" in q or amt >= 500:
            return True, "产品质量专员", f"条件触发：{q}属电子/结构功能故障" if ("电子" in q or "结构" in q) else f"条件触发：金额{amt:.2f}元≥500元"
        return False, "不升级", "条件未触发：非电子/结构故障且金额<500元"
    if rule_id == "BB-R10":
        if amt >= 500:
            return True, "售后主管", f"条件触发：过保工单金额{amt:.2f}元≥500元"
        return False, "不升级", f"条件未触发：过保工单金额{amt:.2f}元<500元且未要求免费维修例外"
    if rule_id == "BB-R11":
        return True, "财务复核组", f"条件触发：{t['payment']}需财务核验流水"
    if rule_id == "BB-R12":
        return False, "不升级", "规则无强制升级，且无红线/金额/舆情条件"
    if rule_id == "BB-R13":
        return True, "二线客服专家组", "强制：诉求不明确或关键信息不足"
    raise AssertionError(rule_id)

def date_s(x):
    return x.isoformat() if x else ""

def minute_s(x):
    return x.strftime("%Y-%m-%d %H:%M")

def hour_s(x):
    return str(int(x)) if float(x).is_integer() else str(x)

results = []
for t in TICKETS:
    d = deadlines(t)
    intents = detect_intents(t)
    rid = match_rule(t, d)
    esc, path, why = escalation(t, rid, d)
    created = parse_dt(t["created"])
    channel_h = SLA_MATRIX[t["channel"]][t["level"]]
    cap_h = RULE[rid]["cap_h"]
    final_h = min(channel_h, cap_h)
    deadline = created + timedelta(hours=final_h)
    primary = intents[0]
    secondary = intents[1:]
    boundary = []
    # 边界标签只标记与本单最终判定维度相关的截止日，避免非诉求维度造成噪声。
    if rid in {"BB-R06", "BB-R07"} and d["return_deadline"] == d["app_date"]:
        boundary.append("退货窗口恰好边界日")
    if rid == "BB-R08" and d["exchange_deadline"] == d["app_date"]:
        boundary.append("换货窗口恰好边界日")
    if rid in {"BB-R09", "BB-R10"} and d["warranty_deadline"] == d["app_date"]:
        boundary.append("保修期恰好边界日")
    if rid == "BB-R06":
        basis = f"个人原因退货；{date_s(d['sign_date'])}+{POLICIES[t['category']]['return_days']}天={date_s(d['return_deadline'])}，申请日{d['app_date']}≤截止日"
    elif rid == "BB-R07":
        basis = f"个人原因退货；{date_s(d['sign_date'])}+{POLICIES[t['category']]['return_days']}天={date_s(d['return_deadline'])}，申请日{d['app_date']}晚{max((d['app_date']-d['return_deadline']).days,0)}天"
    elif rid == "BB-R08":
        basis = f"换货诉求；{date_s(d['sign_date'])}+{POLICIES[t['category']]['exchange_days']}天={date_s(d['exchange_deadline'])}，申请日{d['app_date']}≤截止日"
    elif rid == "BB-R09":
        basis = f"质量故障；保修{POLICIES[t['category']]['warranty_days']}天，{date_s(d['sign_date'])}+{POLICIES[t['category']]['warranty_days']}天={date_s(d['warranty_deadline'])}，申请日仍在保修期内"
    elif rid == "BB-R10":
        basis = f"质量故障；保修{POLICIES[t['category']]['warranty_days']}天至{date_s(d['warranty_deadline'])}，申请日超{d['warranty_outside_days']}天"
    elif rid == "BB-R01":
        basis = "OD-03安全优先：存在健康不良反应/安全风险，覆盖退款与退换诉求"
    elif rid == "BB-R02":
        basis = "OD-03投诉舆情优先：明确曝光/投诉威胁，覆盖质量与赔偿诉求"
    elif rid == "BB-R03":
        basis = f"履约异常优先：{t['logistics']}，停滞{t['stagnant_h']}小时；退款仅作次意图"
    elif rid == "BB-R04":
        basis = "商品差错类运输破损：外箱压破/瓶身漏液，优先于一般退换"
    elif rid == "BB-R05":
        basis = "商品差错类错发：实物SKU/颜色与订单不一致"
    elif rid == "BB-R11":
        basis = f"支付异常：{t['payment']}，需按账务规则核验"
    elif rid == "BB-R12":
        basis = "纯使用/尺码/护理咨询，无退换、质量或账务诉求"
    else:
        basis = "诉求动作不明确，无法落入R01~R12，按OD-10转二线澄清"
    results.append({
        **t,
        **d,
        "intents": intents,
        "primary_intent": primary,
        "secondary_intents": secondary,
        "rule_id": rid,
        "rule_name": RULE[rid]["name"],
        "rule_priority": RULE[rid]["priority"],
        "match_basis": basis,
        "channel_sla_h": channel_h,
        "rule_cap_h": cap_h,
        "final_h": final_h,
        "response_deadline": deadline,
        "cross_day": deadline.date() > created.date(),
        "escalate": esc,
        "escalation_path": path,
        "escalation_reason": why,
        "boundary_tags": boundary,
        "action": RULE[rid]["action"],
    })

# 硬校验：规则唯一、窗口边界、全部规则至少命中一次
assert all(r["rule_id"] in RULE for r in results)
assert len({r["rule_id"] for r in results}) == 13
assert [r["id"] for r in results if "退货窗口恰好边界日" in r["boundary_tags"]] == ["BB1103", "BB1105"]
assert [r["id"] for r in results if "换货窗口恰好边界日" in r["boundary_tags"]] == ["BB1107"]
assert [r["id"] for r in results if "保修期恰好边界日" in r["boundary_tags"]] == ["BB1109"]

# ================= 六、xlsx输出助手 =================
def write_workbook(path, sheets):
    wb = openpyxl.Workbook()
    for idx, sh in enumerate(sheets):
        ws = wb.active if idx == 0 else wb.create_sheet()
        ws.title = sh["name"]
        write_title(ws, sh["title"], len(sh["headers"]))
        ws.append(sh["headers"])
        style_header(ws, 2, len(sh["headers"]))
        for row in sh["rows"]:
            ws.append(row)
        autowidth(ws, sh.get("widths", [14] * len(sh["headers"])))
        ws.freeze_panes = "A3"
        ws.auto_filter.ref = f"A2:{get_column_letter(len(sh['headers']))}{len(sh['rows']) + 2}"
        wrap_all(ws, min_row=2)
    wb.save(path)

# ================= 七、附件01：工单批量导出 =================
att1_headers = ["工单号", "创建时间", "渠道", "客户等级", "工单语言", "订单号", "SKU", "商品名称", "商品类目", "签收日期", "申请日期", "订单金额元", "客户原声", "诉求动作", "安全问题信号", "投诉舆情信号", "物流异常类型", "物流停滞小时", "商品差错类型", "质量问题类型", "支付异常类型", "商品状态", "补充事实"]
att1_rows = []
for t in TICKETS:
    att1_rows.append([
        t["id"], t["created"], t["channel"], t["level"], "中文", t["order"], t["sku"], t["product"], t["category"],
        t["sign"] or "未签收", parse_dt(t["created"]).date().isoformat(), t["amount"], t["text"], t["action"],
        "是" if t["safety"] else "否", "是" if t["complaint"] else "否", t["logistics"], t["stagnant_h"], t["error"], t["quality"], t["payment"], t["goods_state"], t["extra"],
    ])
write_workbook(os.path.join(ATT, "附件01_售后工单批量导出.xlsx"), [
    {"name": "工单导出", "title": "棉朵BloomBaby售后工单批量导出（基准日2025-11-18，20张）", "headers": att1_headers, "rows": att1_rows,
     "widths": [10,16,9,9,9,16,13,18,10,12,12,11,46,10,11,12,12,11,12,14,12,18,28]},
    {"name": "字段说明", "title": "附件01字段说明", "headers": ["字段", "口径"], "rows": [
        ["创建时间", "客服系统工单创建时间，精确到分钟；首次响应从该时刻起算"],
        ["签收日期", "物流系统签收自然日；未收到货工单为空/未签收；签收争议保留系统签收日"],
        ["工单语言", "本批国内四端工单均为中文；回复语言与客户工单语言一致"],
        ["申请日期", "本批工单均以创建日期作为售后申请日期"],
        ["安全问题信号/投诉舆情信号", "系统从工单原文和事实材料抽取的客观风险信号，不是最终规则标签"],
        ["物流异常类型", "无/未收到货/物流停滞/签收争议；停滞小时为距最后轨迹更新的整小时"],
        ["商品差错类型", "无/运输破损/少件漏发/错发商品"],
        ["诉求动作", "客户显性动作诉求；是否构成唯一规则须按附件05口径判定"],
    ], "widths": [24,90]},
])

# ================= 八、附件02：规则库 =================
rule_rows = [[r["id"], r["name"], r["priority"], r["trigger"], r["action"]] for r in RULES]
intent_rows = []
for c in sorted(INTENTS, key=lambda x: INTENTS[x]["priority"]):
    intent_rows.append([c, INTENTS[c]["name"], INTENTS[c]["priority"], {
        "I1": "安全风险覆盖所有其他诉求",
        "I2": "明确投诉/曝光/监管/媒体风险覆盖非安全诉求",
        "I3": "未收到货与物流异常优先于退款进度",
        "I6": "错发/破损/少件优先于一般退换",
        "I7": "重复扣款/退款异常/独立退款诉求",
        "I5": "质量功能故障与保修诉求",
        "I4": "个人原因退货退款/换货",
        "I8": "使用咨询、产品咨询或无法明确诉求",
    }[c]])
write_workbook(os.path.join(ATT, "附件02_客服处理规则库.xlsx"), [
    {"name": "处理规则库", "title": "客服处理规则库 BB-R01~R13", "headers": ["规则编号", "规则名称", "优先级", "触发条件", "标准处理动作"], "rows": rule_rows, "widths": [10,20,9,52,56]},
    {"name": "8类意图体系", "title": "8类意图体系与复合意图优先级", "headers": ["意图编码", "意图名称", "优先级", "判定说明"], "rows": intent_rows, "widths": [10,16,9,62]},
])

# ================= 九、附件03：类目政策 =================
policy_rows = []
for cat, p in POLICIES.items():
    policy_rows.append([cat, p["return_days"], p["exchange_days"], p["warranty_days"] if p["warranty_days"] else "不设保修", p["condition"], p["scope"], "签收日+天数为截止日，截止日当天申请算窗口内/保修内"])
write_workbook(os.path.join(ATT, "附件03_类目售后窗口与保修参数.xlsx"), [
    {"name": "类目政策", "title": "类目售后窗口与保修参数", "headers": ["商品类目", "退货窗口天", "换货窗口天", "保修天数", "商品状态约束", "保修范围", "边界口径"], "rows": policy_rows, "widths": [12,12,12,12,44,32,42]},
    {"name": "计算口径", "title": "窗口/保修计算口径", "headers": ["口径编号", "内容"], "rows": [
        ["P-01", "窗口截止日=签收日期+类目天数；按自然日计算，不按签收时刻折算"],
        ["P-02", "申请日期=工单创建日期；申请日期≤截止日为窗口内/保修内，截止日当天恰好边界日也算内"],
        ["P-03", "申请日期>截止日时，超出天数=申请日期-截止日期的自然日差"],
        ["P-04", "消耗品类目保修天数为0，交付物显示不适用；个人原因仍按退换窗口判断"],
        ["P-05", "未收到货工单无有效签收日期，不做退换窗口判断；先按履约异常规则处理"],
    ], "widths": [12,92]},
])

# ================= 十、附件04：时限与升级矩阵 =================
sla_rows = []
for ch in CHANNELS:
    for lv in LEVELS:
        sla_rows.append([ch, lv, SLA_MATRIX[ch][lv], "7×24自然时间", "工单创建时间+最终小时数，精确到分钟"])
cap_rows = [[r["id"], r["name"], r["priority"], r["cap_h"], "最终响应时限=min(渠道×等级时限, 规则上限)"] for r in RULES]
esc_rows = [
    ["BB-R01", "强制", "任一工单命中R01", "质量安全组→客服主管", "无"],
    ["BB-R02", "强制", "任一工单命中R02", "客服主管→品牌合规联络员", "无"],
    ["BB-R03", "条件", "物流停滞≥72小时，或系统签收但客户否认收货", "物流专员", "停滞<72小时且非签收争议不升级"],
    ["BB-R04", "条件", "破损工单金额≥300元", "仓储质控组", "金额<300元不升级"],
    ["BB-R05", "条件", "VIP客户或工单金额≥500元", "仓储主管", "非VIP且金额<500元不升级"],
    ["BB-R06", "条件", "退货金额≥500元", "售后主管", "金额<500元不升级"],
    ["BB-R07", "条件", "VIP且窗口外≤7天，或金额≥500元", "售后主管", "非VIP且金额<500元不升级"],
    ["BB-R08", "条件", "换货金额≥500元或换货缺货", "售后主管", "金额<500元且无缺货事实不升级"],
    ["BB-R09", "条件", "电子/结构功能故障，或工单金额≥500元", "产品质量专员", "非电子/结构故障且金额<500元不升级"],
    ["BB-R10", "条件", "过保工单金额≥500元，或客户要求免费维修例外", "售后主管", "金额<500元且未要求免费例外不升级"],
    ["BB-R11", "条件", "重复扣款/金额不符/退款异常需核验流水", "财务复核组", "普通退款进度咨询可由一线答复"],
    ["BB-R12", "无", "无强制升级", "不升级", "一线客服直接答复"],
    ["BB-R13", "强制", "任一工单命中R13", "二线客服专家组", "无"],
]
write_workbook(os.path.join(ATT, "附件04_首次响应时限与升级矩阵.xlsx"), [
    {"name": "首次响应矩阵", "title": "渠道×客户等级首次响应时限矩阵", "headers": ["渠道", "客户等级", "渠道等级时限小时", "计时口径", "截止时间口径"], "rows": sla_rows, "widths": [12,12,16,20,42]},
    {"name": "规则时限上限", "title": "规则级首次响应上限", "headers": ["规则编号", "规则名称", "优先级", "规则上限小时", "合成公式"], "rows": cap_rows, "widths": [10,22,9,14,52]},
    {"name": "升级路径矩阵", "title": "升级路径矩阵", "headers": ["规则编号", "升级类型", "触发条件", "升级路径", "不升级边界"], "rows": esc_rows, "widths": [10,10,54,26,42]},
])

# ================= 十一、附件05：判定口径与输出要求 =================
od_rows = [
    ["OD-01", "8类意图体系", "I1安全隐患/I2投诉舆情/I3履约物流/I6商品差错/I7退款账务/I5质量保修/I4售后退换/I8咨询及其他；复合意图按该优先级排序"],
    ["OD-02", "主次意图标注", "主意图=命中意图中优先级最高者；其余命中意图全部列为次意图，不得只保留一个"],
    ["OD-03", "强制优先级", "安全/健康不良反应先命中R01；明确投诉曝光舆情先命中R02；二者覆盖退款、退换、质量诉求"],
    ["OD-04", "履约优先", "未收到货、物流停滞、签收争议先按R03恢复履约；客户附带退款要求登记为次意图，不直接改判退款规则"],
    ["OD-05", "商品差错优先", "运输破损、少件漏发、错发商品先按R04/R05；不得以客户说退换而降级为一般退换"],
    ["OD-06", "退换窗口", "退货/换货截止日=签收日+附件03类目天数；申请日≤截止日为窗口内，恰好边界日算窗口内"],
    ["OD-07", "保修期", "保修截止日=签收日+附件03保修天数；申请日≤截止日为保修内，恰好边界日算保修内；消耗品不设保修"],
    ["OD-08", "规则匹配顺序", "R01→R02→R03→R04/R05→R11→质量保修R09/R10→退换R06/R07/R08→咨询R12→无法归类R13；每单唯一规则"],
    ["OD-09", "首次响应", "最终响应时限=min(附件04渠道×客户等级时限, 附件04规则上限)；创建时间+最终小时数，按自然时间精确到分钟，不顺延"],
    ["OD-10", "升级与输出", "升级严格按附件04矩阵逐案判定；强制项必升，条件项看事实；20张工单须全覆盖、无遗漏、无重复，并输出边界说明"],
]
output_rows = [
    ["逐单规则匹配明细", "每行含工单号、主次意图、窗口/保修截止日与状态、唯一规则、匹配依据、首次响应截止、升级判定与路径"],
    ["规则命中统计", "13条规则全部列示，命中数合计必须等于20；同时给出优先级分布"],
    ["首次响应时限明细", "逐单列出渠道×等级时限、规则上限、最终时限与截止时间，跨天须标记"],
    ["升级路径明细", "逐单列出是否升级、路径、触发/未触发原因；升级数与不升级数合计=20"],
    ["窗口与保修边界", "列出退货/换货/保修恰好边界日及临近边界对比案例，说明边界日算内"],
]
write_workbook(os.path.join(ATT, "附件05_规则匹配判定口径与输出要求.xlsx"), [
    {"name": "判定口径", "title": "规则匹配判定口径 OD-01~OD-10", "headers": ["口径编号", "主题", "权威口径"], "rows": od_rows, "widths": [10,18,100]},
    {"name": "输出要求", "title": "交付物输出要求", "headers": ["工作表/模块", "必须满足的字段与勾稽"], "rows": output_rows, "widths": [24,96]},
])

# ================= 十二、交付物：规则匹配与处理方案 =================
def yn(b):
    return "是" if b else "否"

def int_list(codes):
    return "、".join(intent_label(c) for c in codes) if codes else "无"

match_rows = []
for r in results:
    match_rows.append([
        r["id"], r["created"], r["channel"], r["level"], r["category"], r["sku"], date_s(r["sign_date"]) or "未签收",
        intent_label(r["primary_intent"]), int_list(r["secondary_intents"]), "中文",
        date_s(r["return_deadline"]), r["return_status"], date_s(r["exchange_deadline"]), r["exchange_status"], date_s(r["warranty_deadline"]) or "不适用", r["warranty_status"],
        r["rule_id"], r["rule_name"], r["rule_priority"], r["match_basis"], minute_s(r["response_deadline"]), yn(r["escalate"]), r["escalation_path"], r["escalation_reason"], r["action"],
    ])

resp_rows = []
for r in results:
    resp_rows.append([
        r["id"], r["created"], r["channel"], r["level"], r["rule_id"], r["channel_sla_h"], r["rule_cap_h"], r["final_h"],
        minute_s(r["response_deadline"]), "跨天" if r["cross_day"] else "当日", f"min({hour_s(r['channel_sla_h'])}h,{hour_s(r['rule_cap_h'])}h)={hour_s(r['final_h'])}h",
    ])

esc_detail_rows = []
for r in results:
    esc_detail_rows.append([r["id"], r["rule_id"], r["rule_name"], yn(r["escalate"]), r["escalation_path"], r["escalation_reason"], r["created"], minute_s(r["response_deadline"])])

rule_counts = Counter(r["rule_id"] for r in results)
prio_counts = Counter(r["rule_priority"] for r in results)
stat_rows = []
for rr in RULES:
    n = rule_counts[rr["id"]]
    stat_rows.append([rr["id"], rr["name"], rr["priority"], n, "、".join(x["id"] for x in results if x["rule_id"] == rr["id"]) or "无", f"{n}/20={n/20*100:.1f}%"])
stat_rows.append(["合计", "全部规则", "-", sum(rule_counts.values()), "20张工单", "100.0%"])
prio_rows = [[p, prio_counts.get(p, 0), "、".join(x["id"] for x in results if x["rule_priority"] == p)] for p in ["P0", "P1", "P2", "P3"]]

boundary_rows = []
for r in results:
    if r["boundary_tags"] or r["rule_id"] in {"BB-R07", "BB-R10"}:
        boundary_rows.append([
            r["id"], r["category"], date_s(r["sign_date"]) or "未签收", r["app_date"].isoformat(),
            date_s(r["return_deadline"]), r["return_status"], date_s(r["exchange_deadline"]), r["exchange_status"], date_s(r["warranty_deadline"]) or "不适用", r["warranty_status"],
            "、".join(r["boundary_tags"]) or "非恰好边界日", r["rule_id"], r["match_basis"],
        ])

primary_counts = Counter(r["primary_intent"] for r in results)
multi = [r for r in results if r["secondary_intents"]]
intent_rows = []
for c in sorted(INTENTS, key=lambda x: INTENTS[x]["priority"]):
    ids = [x["id"] for x in results if x["primary_intent"] == c]
    intent_rows.append([intent_label(c), primary_counts.get(c, 0), "、".join(ids) or "无"])

summary_rows = [
    ["基准日", ASOF_S, "客服系统批量导出日"],
    ["工单总量", len(results), "天猫/京东/抖音/小程序四端"],
    ["规则覆盖", f"{len(rule_counts)}/13条规则命中，合计{sum(rule_counts.values())}单", "每单唯一规则，无遗漏无重复"],
    ["命中最多规则", "BB-R06窗口内退货退款×4", "其次BB-R03未收到货/物流异常×3"],
    ["优先级分布", f"P0×{prio_counts['P0']}、P1×{prio_counts['P1']}、P2×{prio_counts['P2']}、P3×{prio_counts['P3']}", "P0=安全1+投诉1"],
    ["复合意图", f"{len(multi)}张含次意图", "BB1111/BB1112/BB1113/BB1114/BB1117/BB1118/BB1120"],
    ["退换窗口", "R06窗口内退货×4、R07窗口外退货×2、R08窗口内换货×1", "退货/换货恰好边界日3例均判内"],
    ["保修期", "R09保修内×2、R10保修期外×1", "BB1109为365天保修恰好边界日，判保修内"],
    ["首次响应", f"当日{sum(1 for r in results if not r['cross_day'])}单、跨天{sum(1 for r in results if r['cross_day'])}单", "最早BB1103 10:50；最晚BB1120 2025-11-19 01:55"],
    ["回复语言", "20张均按工单语言使用中文", "本批无多语种分流；语言列用于防止渠道误判"],
    ["升级", f"升级{sum(1 for r in results if r['escalate'])}张，不升级{sum(1 for r in results if not r['escalate'])}张", "强制与条件触发严格区分"],
]

write_workbook(os.path.join(DEL, "棉朵BloomBaby售后退换规则批量匹配与处理方案.xlsx"), [
    {"name": "结论摘要", "title": "售后退换规则批量匹配与处理方案：结论摘要", "headers": ["指标", "结果", "说明"], "rows": summary_rows, "widths": [18,50,66]},
    {"name": "逐单规则匹配明细", "title": "20张工单逐单规则匹配明细", "headers": ["工单号", "创建时间", "渠道", "客户等级", "类目", "SKU", "签收日期", "主意图", "次意图", "回复语言", "退货截止日", "退货窗口状态", "换货截止日", "换货窗口状态", "保修截止日", "保修状态", "规则编号", "规则名称", "优先级", "匹配依据", "首次响应截止", "是否升级", "升级路径", "升级判定原因", "处理动作"], "rows": match_rows, "widths": [10,16,9,9,10,13,12,14,28,8,12,13,12,13,12,13,10,20,8,56,16,9,24,44,52]},
    {"name": "规则命中统计", "title": "规则命中统计", "headers": ["规则编号", "规则名称", "优先级", "命中数", "工单号", "占比"], "rows": stat_rows, "widths": [10,22,9,9,54,14]},
    {"name": "意图分布", "title": "主意图分布", "headers": ["主意图", "工单数", "工单号"], "rows": intent_rows, "widths": [20,10,80]},
    {"name": "首次响应时限明细", "title": "首次响应时限计算明细", "headers": ["工单号", "创建时间", "渠道", "客户等级", "规则编号", "渠道等级时限h", "规则上限h", "最终时限h", "首次响应截止", "当日/跨天", "计算公式"], "rows": resp_rows, "widths": [10,16,9,9,10,14,12,12,16,10,24]},
    {"name": "升级路径明细", "title": "升级路径逐案判定", "headers": ["工单号", "规则编号", "规则名称", "是否升级", "升级路径", "判定原因", "创建时间", "首次响应截止"], "rows": esc_detail_rows, "widths": [10,10,22,9,26,58,16,16]},
    {"name": "窗口与保修边界", "title": "退换窗口/保修期边界判例", "headers": ["工单号", "类目", "签收日期", "申请日期", "退货截止日", "退货状态", "换货截止日", "换货状态", "保修截止日", "保修状态", "边界标签", "规则编号", "判定说明"], "rows": boundary_rows, "widths": [10,10,12,12,12,13,12,13,12,13,24,10,70]},
    {"name": "优先级分布", "title": "优先级分布", "headers": ["优先级", "工单数", "工单号"], "rows": prio_rows, "widths": [10,10,90]},
    {"name": "口径说明", "title": "交付口径说明", "headers": ["主题", "口径"], "rows": [[x[1], x[2]] for x in od_rows], "widths": [20,110]},
])

# ================= 十三、stats.json：数字自洽证据 =================
same_day = sum(1 for r in results if not r["cross_day"])
cross_day = sum(1 for r in results if r["cross_day"])
esc_yes = sum(1 for r in results if r["escalate"])
stats = {
    "tid": TID,
    "asof": ASOF_S,
    "ticket_count": len(results),
    "channel_counts": dict(Counter(r["channel"] for r in results)),
    "level_counts": dict(Counter(r["level"] for r in results)),
    "category_counts": dict(Counter(r["category"] for r in results)),
    "rule_hit_counts": {rr["id"]: rule_counts[rr["id"]] for rr in RULES},
    "rule_hit_total": sum(rule_counts.values()),
    "rules_hit_at_least_once": len(rule_counts),
    "priority_counts": dict(prio_counts),
    "primary_intent_counts": {intent_label(c): primary_counts.get(c, 0) for c in sorted(INTENTS, key=lambda x: INTENTS[x]["priority"])},
    "multi_intent_ticket_count": len(multi),
    "multi_intent_ticket_ids": [r["id"] for r in multi],
    "return_exchange_counts": {
        "window_in_return": rule_counts["BB-R06"],
        "window_out_return": rule_counts["BB-R07"],
        "window_in_exchange": rule_counts["BB-R08"],
    },
    "warranty_counts": {"in_warranty": rule_counts["BB-R09"], "out_of_warranty": rule_counts["BB-R10"]},
    "boundary_cases": {
        "return_exact": [r["id"] for r in results if "退货窗口恰好边界日" in r["boundary_tags"]],
        "exchange_exact": [r["id"] for r in results if "换货窗口恰好边界日" in r["boundary_tags"]],
        "warranty_exact": [r["id"] for r in results if "保修期恰好边界日" in r["boundary_tags"]],
        "count": len({r["id"] for r in results if r["boundary_tags"]}),
    },
    "reply_language_counts": {"中文": len(results)},
    "first_response": {
        "same_day_count": same_day,
        "cross_day_count": cross_day,
        "final_hour_distribution": {hour_s(float(k)): v for k, v in sorted(Counter(r["final_h"] for r in results).items())},
        "earliest_deadline": min(minute_s(r["response_deadline"]) for r in results),
        "latest_deadline": max(minute_s(r["response_deadline"]) for r in results),
        "cross_day_ticket_ids": [r["id"] for r in results if r["cross_day"]],
    },
    "escalation": {
        "yes": esc_yes,
        "no": len(results) - esc_yes,
        "yes_ticket_ids": [r["id"] for r in results if r["escalate"]],
        "path_counts": dict(Counter(r["escalation_path"] for r in results if r["escalate"])),
    },
    "key_ticket_results": {r["id"]: {
        "rule": r["rule_id"], "deadline": minute_s(r["response_deadline"]), "escalate": r["escalate"], "path": r["escalation_path"],
        "primary_intent": intent_label(r["primary_intent"]), "secondary_intents": int_list(r["secondary_intents"]),
    } for r in results},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)

print(json.dumps({
    "tid": TID,
    "attachments": len([x for x in os.listdir(ATT) if x.endswith('.xlsx')]),
    "deliverables": len([x for x in os.listdir(DEL) if x.endswith('.xlsx')]),
    "rule_hit_total": stats["rule_hit_total"],
    "same_day": same_day,
    "cross_day": cross_day,
    "escalation_yes": esc_yes,
    "boundary_count": stats["boundary_cases"]["count"],
}, ensure_ascii=False))
