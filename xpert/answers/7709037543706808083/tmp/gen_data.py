#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037543706808083 直播场控运营工作流 > 配置直播商品链接（P1，meta_hit=true）
场景：棉朵BloomBaby抖音双12母婴囤货节，开播前商品链接批量配置——价格库存校验、
  合规标签、购物车排序、券标注、赠品承接与异常拦截。
输入：附件01直播场次与商品池、附件02直播链接配置规则、附件03库存可售快照、
  附件04直播券与赠品权益表、附件05合规资质与历史配置回执。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有统计数字由本脚本从商品池、库存、券表和资质表重算。
"""
import json
import os
import sys
from datetime import date
from math import floor

sys.dont_write_bytecode = True
ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl  # noqa: E402
from xlsx_common import autowidth, style_header, wrap_all  # noqa: E402

TID = "7709037543706808083"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

SESSION_ID = "LIVE-DY-20251212-01"
LIVE_DATE = date(2025, 12, 12)
SNAPSHOT_TIME = "2025-12-11 18:00 UTC+8"
SUBMIT_TIME = "2025-12-12 18:46 UTC+8"
DEADLINE = "2025-12-12 19:30 UTC+8"
RULE_VERSION = "LK-2025-12"
SAFETY_STOCK = 40
PRE_RATIO = 0.6


def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for note in notes:
            ws.cell(r, 1, note).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


def item(seq, sku, name, cat, typ, live, site, low30, plan, weight, slot, note, comp="none"):
    return dict(seq=seq, sku=sku, name=name, cat=cat, typ=typ, live=live, site=site,
                low30=low30, plan=plan, weight=weight, slot=slot, note=note, comp=comp)


# ============ 商品池（附件01源数据） ============
PRODUCTS = [
    item(1, "FW-80", "婴儿手口湿巾80抽×6包", "湿巾", "正装", 45.90, 49.90, 47.90, 500, 1.1, "20:00-20:05", "开场引流款"),
    item(2, "NB-DB01", "日用纸尿裤NB码68片", "纸尿裤", "正装", 89.00, 99.00, 92.00, 400, 1.4, "20:05-20:11", "纸尿裤主推款"),
    item(3, "SF-10", "婴幼儿营养米粉225g", "辅食", "正装", 39.90, 45.00, 41.90, 260, 0.3, "20:11-20:16", "辅食引流款"),
    item(4, "MF-01", "婴幼儿配方奶粉1段800g", "奶粉", "正装", 268.00, 288.00, 275.00, 120, 0.9, "20:16-20:23", "1段奶粉，合规强标注", comp="formula"),
    item(5, "BF-150", "防胀气奶瓶150ml", "喂养用品", "正装", 79.00, 89.00, 79.00, 180, 0.2, "20:23-20:28", "30日低价等值边界"),
    item(6, "GIFT-DIAPER", "纸尿裤试用装3片", "赠品", "赠品", 0.00, 0.00, 0.00, 300, 0.1, "20:28-20:30", "纸尿裤/拉拉裤赠品，不独立挂车"),
    item(7, "NB-DB02", "夜用纸尿裤L码54片", "纸尿裤", "正装", 109.00, 119.00, 112.00, 350, 1.5, "20:30-20:36", "库存部分满足"),
    item(8, "SF-20", "婴幼儿果泥90g×5袋", "辅食", "正装", 49.90, 55.00, 52.90, 240, 0.5, "20:36-20:41", "辅食连带款"),
    item(9, "FM-02", "蒸煮搅拌辅食机", "喂养电器", "正装", 529.00, 499.00, 489.00, 90, 2.2, "20:41-20:48", "价格违规设计款", comp="ccc"),
    item(10, "SC-250", "学饮吸管杯250ml", "喂养用品", "正装", 69.00, 79.00, 69.00, 170, 0.2, "20:48-20:53", "30日低价等值边界"),
    item(11, "BS-300", "婴儿洗发沐浴二合一300ml", "洗护用品", "正装", 69.00, 79.00, 72.00, 220, 0.4, "20:53-20:58", "儿童化妆品", comp="cosmetic"),
    item(12, "CM-50", "护臀膏50g", "洗护用品", "正装", 45.00, 52.00, 45.00, 300, 0.1, "20:58-21:02", "30日低价等值边界；儿童化妆品", comp="cosmetic"),
    item(13, "TP-02", "医用耳温枪", "医疗器械", "正装", 169.00, 189.00, 176.00, 90, 0.3, "21:02-21:07", "二类医疗器械", comp="medical"),
    item(14, "PT-03", "恒温调奶水壶1.2L", "喂养电器", "正装", 229.00, 259.00, 235.00, 100, 1.5, "21:07-21:13", "CCC电器", comp="ccc"),
    item(15, "GIFT-WASH", "洗护旅行装30ml×2", "赠品", "赠品", 0.00, 0.00, 0.00, 260, 0.1, "21:13-21:15", "满199元赠品，不独立挂车"),
    item(16, "TK-100", "早教积木100粒", "玩具", "正装", 129.00, 149.00, 134.00, 160, 1.8, "21:15-21:21", "CCC玩具，年龄警示", comp="ccc"),
    item(17, "SW-60", "感知抓握球套装", "玩具", "正装", 79.00, 89.00, 79.00, 150, 0.4, "21:21-21:26", "30日低价等值边界"),
    item(18, "NB-LL01", "拉拉裤XL码46片", "纸尿裤", "正装", 99.00, 109.00, 103.00, 300, 1.3, "21:26-21:32", "纸尿裤连带款"),
    item(19, "SW-01", "防惊跳睡袋", "婴童家纺", "正装", 159.00, 179.00, 169.00, 140, 0.6, "21:32-21:37", "库存快照缺失设计款"),
    item(20, "MF-02", "婴幼儿配方奶粉2段800g", "奶粉", "正装", 258.00, 278.00, 266.00, 150, 0.9, "21:37-21:44", "2段奶粉，合规强标注", comp="formula"),
    item(21, "CM-90", "护脊婴儿床垫", "婴童家纺", "正装", 699.00, 799.00, 719.00, 60, 3.2, "21:44-21:50", "大件，库存部分满足"),
    item(22, "BB-1000", "轻便折叠婴儿车", "出行装备", "正装", 1099.00, 1299.00, 1149.00, 50, 6.8, "21:50-21:58", "大件价保款，库存部分满足", comp="ccc"),
    item(23, "CS-200", "提篮式安全座椅", "出行装备", "正装", 1299.00, 1499.00, 1349.00, 45, 4.5, "21:58-22:05", "CCC证书过期设计款", comp="ccc"),
    item(24, "CB-D3", "跨境版维生素D3滴剂", "跨境营养", "正装", 99.00, 119.00, 105.00, 100, 0.1, "22:05-22:10", "跨境备案缺失设计款", comp="crossborder"),
]
PMAP = {p["sku"]: p for p in PRODUCTS}

# ============ 库存快照（附件03源数据） ============
# main=主仓可售, pre=前置仓可售, transit=在途(不计), frozen=冻结(不计)
INV = {
    "FW-80": (700, 200, 120, 10),
    "NB-DB01": (520, 150, 90, 8),
    "SF-10": (320, 80, 60, 5),
    "MF-01": (160, 50, 40, 0),
    "BF-150": (220, 100, 30, 6),
    "NB-DB02": (280, 81, 100, 12),
    "SF-20": (300, 60, 70, 5),
    "FM-02": (120, 40, 50, 0),
    "SC-250": (210, 80, 35, 7),
    "BS-300": (250, 90, 40, 4),
    "CM-50": (330, 120, 30, 6),
    "TP-02": (120, 31, 25, 2),
    "PT-03": (130, 50, 20, 3),
    "TK-100": (190, 50, 25, 4),
    "SW-60": (170, 41, 30, 3),
    "NB-LL01": (360, 91, 80, 10),
    "MF-02": (180, 41, 45, 2),
    "CM-90": (70, 31, 15, 1),
    "BB-1000": (58, 21, 10, 1),
    "CS-200": (90, 20, 15, 0),
    "CB-D3": (130, 20, 30, 0),
    # SW-01 故意无记录：LK-03 按可售0处理。
}

# ============ 合规资质（附件05源数据） ============
QUAL = {
    "MF-01": dict(kind="婴幼儿配方奶粉注册", cert="国食注字YP20250011", until="2027-03-31", status="有效", label="婴配粉注册号+母乳提示"),
    "MF-02": dict(kind="婴幼儿配方奶粉注册", cert="国食注字YP20250012", until="2027-03-31", status="有效", label="婴配粉注册号+母乳提示"),
    "BS-300": dict(kind="儿童化妆品备案", cert="浙G妆网备字2025003321", until="2027-06-30", status="有效", label="儿童化妆品小金盾"),
    "CM-50": dict(kind="儿童化妆品备案", cert="浙G妆网备字2025003322", until="2027-06-30", status="有效", label="儿童化妆品小金盾"),
    "TP-02": dict(kind="二类医疗器械注册", cert="浙械注准20252040412", until="2030-04-30", status="有效", label="二类医疗器械注册证+仅资质店铺"),
    "FM-02": dict(kind="CCC认证", cert="2025010703123456", until="2029-08-31", status="有效", label="CCC认证"),
    "PT-03": dict(kind="CCC认证", cert="2025010703456789", until="2029-08-31", status="有效", label="CCC认证"),
    "TK-100": dict(kind="CCC认证", cert="2025012204567890", until="2029-05-31", status="有效", label="CCC认证+年龄警示"),
    "BB-1000": dict(kind="CCC认证", cert="2025012205678901", until="2029-09-30", status="有效", label="CCC认证"),
    "CS-200": dict(kind="CCC认证", cert="2020012206789012", until="2025-11-30", status="已过期", label="CCC认证"),
    "CB-D3": dict(kind="跨境备案与中文标签", cert="缺失", until="—", status="缺失", label="跨境备案号+中文标签"),
}

# ============ 券与赠品（附件04源数据） ============
COUPON_EXCLUDE = {
    "MF-01": "1段奶粉价保款不参与平台直播券",
    "MF-02": "奶粉类目价保款不参与平台直播券",
    "TP-02": "医疗器械类目不参与平台直播券",
    "BB-1000": "大件价保款不参与平台直播券",
    "CS-200": "大件价保款不参与平台直播券",
    "CB-D3": "跨境保税商品不适用国内平台券",
}
GIFT_RULES = [
    ["GIFT-DIAPER", "纸尿裤试用装3片", "购买NB-DB01/NB-DB02/NB-LL01任一件赠1份", 300, "不独立挂车；权益写入对应纸尿裤链接"],
    ["GIFT-WASH", "洗护旅行装30ml×2", "全场单笔实付满199元赠1份", 260, "不独立挂车；权益写入场次级满赠"],
]


def inventory_calc(sku, plan):
    if sku not in INV:
        return dict(main=0, pre=0, pre_included=0, available=0, cap=0, missing=True, transit=0, frozen=0)
    main, pre, transit, frozen = INV[sku]
    pre_included = floor(pre * PRE_RATIO)
    available = main + pre_included
    cap = max(0, min(plan, available - SAFETY_STOCK))
    return dict(main=main, pre=pre, pre_included=pre_included, available=available,
                cap=cap, missing=False, transit=transit, frozen=frozen)


def price_ok(p):
    return p["live"] <= p["site"] and p["live"] <= p["low30"]


def comp_eval(p):
    if p["comp"] == "none":
        return True, "无特殊标注", "—"
    q = QUAL.get(p["sku"])
    if not q:
        return False, "合规资料缺失", "合规资料缺失"
    if q["status"] == "缺失":
        return False, q["label"] + "缺失", q["label"].replace("+", "与") + "缺失"
    if q["status"] == "已过期" or (q["until"] != "—" and date.fromisoformat(q["until"]) < LIVE_DATE):
        return False, q["label"] + "已过期", q["kind"] + "有效期至" + q["until"] + "，开播日已过期"
    return True, q["label"], q["cert"]


def limit_qty(p):
    if p["weight"] >= 3.0:
        return 1, "大件≥3kg限购1"
    if p["comp"] in ("formula", "medical", "crossborder"):
        return 2, "婴配粉/医疗器械/跨境敏感品限购2"
    if p["cat"] in ("纸尿裤", "湿巾", "辅食"):
        return 4, "消耗品限购4"
    return 3, "其他限购3"


def coupon_mark(p):
    reason = COUPON_EXCLUDE.get(p["sku"])
    if reason:
        return "不参与直播券（" + reason + "）", "排除", reason
    return "参与LIVE299-30直播券（满299减30，满足门槛可用；不叠加店铺券）", "参与", "—"


# ============ 逐条判定 ============
RESULT = []
for p in sorted(PRODUCTS, key=lambda x: x["seq"]):
    inv = inventory_calc(p["sku"], p["plan"]) if p["typ"] == "正装" else dict(main=0, pre=0, pre_included=0, available=0, cap=0, missing=False, transit=0, frozen=0)
    comp_ok, comp_label, comp_evidence = comp_eval(p)
    limit, limit_reason = limit_qty(p)
    coupon, coupon_type, coupon_reason = coupon_mark(p)
    decision = "挂车"
    block_type = ""
    action = "按讲解顺序挂车"
    rules = ["LK-01", "LK-02", "LK-03", "LK-04", "LK-05", "LK-06", "LK-07"]
    if p["typ"] == "赠品":
        decision = "不挂车"
        block_type = "赠品不占位"
        action = "转入赠品权益配置，不占购物车位"
        rules = ["LK-01", "LK-08"]
    elif not price_ok(p):
        decision = "不挂车"
        block_type = "价格违规"
        action = "退回运营改价并复核，本场不补位"
        rules = ["LK-02", "LK-09"]
    elif not comp_ok:
        decision = "不挂车"
        block_type = "合规拦截"
        action = "交法务/品控或跨境运营补证，未补证前禁止入池"
        rules = ["LK-04", "LK-09"]
    elif inv["cap"] <= 0:
        decision = "不挂车"
        block_type = "库存不足"
        action = "通知供应链补库存快照，本讲解位改推替代品"
        rules = ["LK-03", "LK-09"]
    RESULT.append(dict(p=p, inv=inv, comp_ok=comp_ok, comp_label=comp_label, comp_evidence=comp_evidence,
                       limit=limit if decision == "挂车" else "", limit_reason=limit_reason,
                       coupon=coupon if decision == "挂车" else "", coupon_type=coupon_type,
                       decision=decision, block_type=block_type, action=action, rules=rules,
                       pos=None))

pos = 0
for r in RESULT:
    if r["decision"] == "挂车":
        pos += 1
        r["pos"] = pos

linked = [r for r in RESULT if r["decision"] == "挂车"]
blocked = [r for r in RESULT if r["decision"] != "挂车"]
normal = [p for p in PRODUCTS if p["typ"] == "正装"]
gifts = [p for p in PRODUCTS if p["typ"] == "赠品"]
exceptions = [r for r in blocked if r["block_type"] != "赠品不占位"]
gift_blocks = [r for r in blocked if r["block_type"] == "赠品不占位"]
partial = [r for r in linked if r["inv"]["cap"] < r["p"]["plan"]]
full_linked = [r for r in linked if r["inv"]["cap"] == r["p"]["plan"]]
plan_linked = sum(r["p"]["plan"] for r in linked)
cap_linked = sum(r["inv"]["cap"] for r in linked)
gmv_cap = sum(r["p"]["live"] * r["inv"]["cap"] for r in linked)
price_equal = [r["p"]["sku"] for r in RESULT if r["p"]["typ"] == "正装" and r["p"]["live"] == r["p"]["low30"]]
price_failed = [p for p in normal if not price_ok(p)]
price_passed_count = len(normal) - len(price_failed)
price_violations = {p["sku"]: {"live": p["live"], "site": p["site"], "low30": p["low30"]} for p in price_failed}
missing_snapshot = [p["sku"] for p in normal if p["sku"] not in INV]
compliance_blocked = [r for r in blocked if r["block_type"] == "合规拦截"]
price_blocked = [r for r in blocked if r["block_type"] == "价格违规"]
inventory_blocked = [r for r in blocked if r["block_type"] == "库存不足"]
limit_counts = {}
for r in linked:
    limit_counts[r["limit"]] = limit_counts.get(r["limit"], 0) + 1
coupon_counts = {}
for r in linked:
    coupon_counts[r["coupon_type"]] = coupon_counts.get(r["coupon_type"], 0) + 1
comp_counts = {}
for r in linked:
    key = r["p"]["comp"]
    comp_counts[key] = comp_counts.get(key, 0) + 1
special_label_count = sum(v for k, v in comp_counts.items() if k != "none")
comp_group_text = "婴配粉{}/儿童化妆品{}/医疗器械{}/CCC类目{}".format(
    comp_counts.get("formula", 0), comp_counts.get("cosmetic", 0),
    comp_counts.get("medical", 0), comp_counts.get("ccc", 0))
compliance_block_text = "；".join("{}:{}".format(r["p"]["sku"], r["comp_evidence"]) for r in compliance_blocked)
excluded_linked = [r["p"]["sku"] for r in linked if r["coupon_type"] == "排除"]
skipped_explain_seq = [r["p"]["seq"] for r in blocked]

# ============ 附件01 直播场次与商品池 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet("场次信息")
rows = [
    ["场次ID", SESSION_ID],
    ["场次名称", "抖音双12母婴囤货节品牌自播专场"],
    ["平台", "抖音"],
    ["开播时间", "2025-12-12 20:00 UTC+8"],
    ["配置提交截止", DEADLINE],
    ["库存快照时间", SNAPSHOT_TIME],
    ["规则版本", RULE_VERSION],
    ["场控责任人", "棉朵BloomBaby直播运营中心场控组"],
]
sheet(ws, ["字段", "值"], rows, [18, 62], "附件01 直播场次信息", None)
ws = wb.create_sheet("商品池")
headers = ["讲解顺序", "SKU", "商品名称", "类目", "条目类型", "直播展示价(¥)", "站内日常价(¥)",
           "近30天最低成交价(¥)", "计划库存(件)", "单件重量(kg)", "脚本时段", "备注"]
rows = [[p["seq"], p["sku"], p["name"], p["cat"], p["typ"], p["live"], p["site"], p["low30"],
         p["plan"], p["weight"], p["slot"], p["note"]] for p in PRODUCTS]
sheet(ws, headers, rows, [9, 12, 25, 11, 9, 12, 12, 17, 12, 12, 14, 30],
      "附件01 商品池（24条=22个正装SKU+2个赠品条目）",
      ["直播展示价/站内日常价/近30天最低成交价为LK-02价格锚点判定输入；条目类型=赠品的行不独立挂车。"])
ws = wb.create_sheet("字段口径")
rows = [
    ["讲解顺序", "主播脚本中的原始讲解顺序；挂车后按LK-06压缩为连续购物车位序。"],
    ["计划库存", "本场计划上架库存；实际可挂库存须按附件03与LK-03重算。"],
    ["条目类型", "正装=可判定挂车；赠品=不独立挂车，转入附件04赠品权益。"],
    ["近30天最低成交价", "平台订单口径最低价；直播价等于该值视为通过。"],
]
sheet(ws, ["字段", "口径"], rows, [18, 100], "字段口径", None)
wb.save(os.path.join(ATT, "附件01_直播场次与商品池.xlsx"))

# ============ 附件02 直播链接配置规则 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet("LK规则")
headers = ["规则编号", "规则主题", "规则内容", "失败处置", "证据字段"]
rules_rows = [
    ["LK-01", "配置范围", "仅附件01商品池内条目类型=正装的SKU可挂车；商品池外SKU禁止配置；赠品条目不独立挂车。", "非正装或池外SKU不挂车", "附件01条目类型/SKU"],
    ["LK-02", "价格锚点", "直播展示价必须同时≤站内日常价且≤近30天最低成交价；等于阈值允许；任一不满足即价格违规。", "不挂车，退回运营改价复核", "附件01三列价格"],
    ["LK-03", "库存口径", "平台可售=主仓可售+floor(前置仓可售×60%)；在途/冻结不计；可挂库存=min(计划库存,max(0,平台可售-40))；快照无记录按0。", "可挂0不挂车；部分满足按上限上架", "附件03主仓/前置仓/在途/冻结/覆盖核对"],
    ["LK-04", "合规资质", "婴配粉、儿童化妆品、医疗器械、CCC类目、跨境商品须资质有效并打标；资质过期或材料缺失即拦截。", "不挂车，交法务/品控或跨境运营补证", "附件05证照/有效期/状态"],
    ["LK-05", "限购规则", "大件（单件重量≥3.0kg）限购1；婴配粉/医疗器械/跨境敏感品限购2；纸尿裤/湿巾/辅食限购4；其他限购3。", "按最高优先级分档重新标注", "附件01类目/重量；附件05资质类型"],
    ["LK-06", "购物车排序", "挂车SKU按讲解顺序升序压缩编购物车位序1~N；不挂车条目不占位、不留空；禁止按价格或库存重排。", "重新排序并复核连续性", "附件01讲解顺序；配置总表位序"],
    ["LK-07", "券标注", "按附件04逐SKU标注参与/不参与LIVE299-30直播券；参与文案为满299减30、满足门槛可用、不叠加店铺券；排除款须写原因。", "错误标注须退回修正", "附件04券适用表"],
    ["LK-08", "赠品规则", "赠品条目不独立挂车、不占购物车位；须转入关联SKU赠品权益或场次级满赠配置。", "赠品挂车即判配置错误", "附件04赠品权益表"],
    ["LK-09", "时限与异常", "配置须于19:30前提交；所有拦截须记录规则编号、证据字段、责任方、处理动作；提交后冻结商品池。", "异常未闭环不得提交开播检查", "配置表异常清单/提交时戳"],
]
sheet(ws, headers, rules_rows, [9, 12, 68, 30, 36], "附件02 直播链接配置规则（LK-2025-12版）",
      ["本表为配置判定唯一规则来源；各规则按编号引用，不得用经验口径替代。"])
ws = wb.create_sheet("参数表")
rows = [
    ["前置仓分配比例", "60%", "前置仓可售仅60%计入抖音场可售，向下取整"],
    ["安全库存", "40件", "平台可售扣除40件安全库存后才可作为可挂上限"],
    ["在途库存", "不计入", "在途未入库，不参与开播前可售"],
    ["冻结库存", "不计入", "冻结库存不可售"],
    ["快照缺失", "按0处理", "附件03无记录SKU不得估算"],
    ["提交截止", DEADLINE, "开播前30分钟"],
]
sheet(ws, ["参数", "取值", "说明"], rows, [18, 18, 66], "库存与时限参数", None)
ws = wb.create_sheet("责任路由")
rows = [
    ["价格违规", "直播运营", "改价后复审；本场不补位"],
    ["库存不足/快照缺失", "供应链计划", "补充快照或调整下一场次库存"],
    ["CCC/资质过期", "法务/品控", "更新证照并回传合规系统"],
    ["跨境备案缺失", "跨境运营", "补跨境备案号与中文标签"],
    ["赠品权益", "直播运营", "写入赠品权益，不占购物车位"],
]
sheet(ws, ["异常类型", "责任方", "处理动作"], rows, [22, 18, 58], "异常责任路由", None)
wb.save(os.path.join(ATT, "附件02_直播链接配置规则.xlsx"))

# ============ 附件03 库存可售快照 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet("库存快照")
headers = ["SKU", "商品名称", "主仓可售", "前置仓可售", "前置仓分配比例", "前置仓计入(floor)",
           "平台可售(口径)", "在途(不计)", "冻结(不计)", "快照时间", "备注"]
rows = []
for sku in sorted(INV, key=lambda s: PMAP[s]["seq"]):
    p = PMAP[sku]
    inv = inventory_calc(sku, p["plan"])
    rows.append([sku, p["name"], inv["main"], inv["pre"], "60%", inv["pre_included"], inv["available"],
                 inv["transit"], inv["frozen"], SNAPSHOT_TIME, "在途/冻结不参与LK-03"])
sheet(ws, headers, rows, [11, 25, 10, 11, 14, 15, 13, 10, 10, 20, 28],
      "附件03 库存可售快照（2025-12-11 18:00）",
      ["平台可售列仅为核对值；判定时必须使用主仓与前置仓原始值按LK-03重算。SW-01无快照记录。"])
ws = wb.create_sheet("覆盖核对")
rows = []
for p in normal:
    has = "有" if p["sku"] in INV else "无"
    rows.append([p["seq"], p["sku"], p["name"], has, "快照无记录按可售0" if has == "无" else "—"])
sheet(ws, ["讲解顺序", "SKU", "商品名称", "快照记录", "缺失处理"], rows, [10, 12, 25, 10, 26],
      "正装SKU快照覆盖核对", ["SW-01为本快照唯一缺失SKU；缺失不是零库存证明，但在LK-03下按0拦截。"])
wb.save(os.path.join(ATT, "附件03_库存可售快照.xlsx"))

# ============ 附件04 直播券与赠品权益表 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet("直播券规则")
rows = [
    ["LIVE299-30", "抖音平台直播券", "满299减30", "满足门槛可用；不叠加店铺券", "2025-12-12 20:00-23:59", "按SKU适用表标注"],
    ["STORE199-20", "店铺券", "满199减20", "不得与LIVE299-30叠加", "2025-12-12全天", "仅作排除说明"],
]
sheet(ws, ["券ID", "券类型", "门槛/面额", "叠加规则", "有效期", "备注"], rows,
      [14, 16, 14, 36, 26, 34], "附件04 直播券规则", None)
ws = wb.create_sheet("SKU券适用")
rows = []
for p in normal:
    reason = COUPON_EXCLUDE.get(p["sku"])
    rows.append([p["seq"], p["sku"], p["name"], "排除" if reason else "参与",
                 reason or "参与LIVE299-30，满足门槛可用", "不叠加店铺券"])
sheet(ws, ["讲解顺序", "SKU", "商品名称", "券适用", "适用/排除原因", "叠加口径"], rows,
      [10, 12, 25, 10, 42, 18], "SKU券适用表",
      ["排除原因是链接卡券标注依据；被排除SKU即使挂车也不得展示直播券标。"])
ws = wb.create_sheet("赠品权益")
sheet(ws, ["赠品SKU", "赠品名称", "权益规则", "赠品池数量", "配置要求"], GIFT_RULES,
      [15, 22, 48, 12, 42], "赠品权益配置表",
      ["赠品不独立挂车；权益写入关联正装链接或场次级满赠，赠品池数量仅用于权益库存预警。"])
wb.save(os.path.join(ATT, "附件04_直播券与赠品权益表.xlsx"))

# ============ 附件05 合规资质与历史配置回执 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet("合规资质")
rows = []
for sku, q in sorted(QUAL.items(), key=lambda kv: PMAP[kv[0]]["seq"]):
    p = PMAP[sku]
    rows.append([p["seq"], sku, p["name"], q["kind"], q["cert"], q["until"], q["status"], q["label"]])
sheet(ws, ["讲解顺序", "SKU", "商品名称", "资质类型", "证照/备案号", "有效期至", "状态", "要求标签"], rows,
      [10, 11, 25, 18, 22, 13, 10, 34], "附件05 合规资质清单",
      ["有效期以开播日2025-12-12判断；状态=缺失或有效期早于开播日均按LK-04拦截。"])
ws = wb.create_sheet("历史配置回执")
rows = [
    ["LIVE-DY-20251128-01", "2025-11-28 18:41", 20, 18, 2, "购物车位序连续；异常含责任方", "格式参考"],
    ["LIVE-DY-20251205-01", "2025-12-05 18:52", 19, 17, 2, "券排除款写明原因", "格式参考"],
    ["LIVE-DY-20251208-01", "2025-12-08 18:37", 21, 18, 3, "部分库存按上限上架", "格式参考"],
]
sheet(ws, ["场次ID", "提交时间", "商品池条数", "挂车数", "不挂车数", "回执要点", "用途"], rows,
      [22, 20, 12, 10, 10, 40, 12], "历史场次链接配置回执（格式参考）",
      ["历史回执只提供字段格式参考；本场所有判定以附件01~04和资质清单为准。"])
ws = wb.create_sheet("标注口径")
rows = [
    ["婴配粉", "展示注册号，并保留“母乳是婴儿最理想食品”提示；不得宣称替代母乳。"],
    ["儿童化妆品", "展示小金盾标识与备案编号；不得宣称治疗功效。"],
    ["医疗器械", "展示二类医疗器械注册证信息，仅限具备资质店铺销售。"],
    ["CCC类目", "展示CCC认证；玩具须同步年龄警示。"],
    ["跨境商品", "展示跨境备案号、保税仓发货与中文标签；材料缺失不得挂车。"],
]
sheet(ws, ["类目", "标注口径"], rows, [16, 100], "合规标注口径", None)
wb.save(os.path.join(ATT, "附件05_合规资质与历史配置回执.xlsx"))

# ============ 交付物：直播商品链接配置表 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet("配置总表")
headers = ["讲解顺序", "购物车位序", "SKU", "商品名称", "条目类型", "判定", "拦截类型", "直播展示价(¥)",
           "站内日常价(¥)", "近30天最低价(¥)", "计划库存", "平台可售", "安全库存", "可挂库存", "限购",
           "合规标签", "券标注", "规则依据", "处理动作"]
rows = []
for r in RESULT:
    p = r["p"]
    rows.append([p["seq"], r["pos"] or "—", p["sku"], p["name"], p["typ"], r["decision"], r["block_type"] or "—",
                 p["live"] if p["typ"] == "正装" else "—", p["site"] if p["typ"] == "正装" else "—",
                 p["low30"] if p["typ"] == "正装" else "—", p["plan"],
                 r["inv"]["available"] if p["typ"] == "正装" else "—", SAFETY_STOCK if p["typ"] == "正装" else "—",
                 r["inv"]["cap"] if p["typ"] == "正装" else "—", r["limit"] or "—", r["comp_label"],
                 r["coupon"] or "—", "+".join(r["rules"]), r["action"]])
sheet(ws, headers, rows, [9, 10, 12, 25, 9, 8, 12, 12, 12, 14, 10, 10, 10, 10, 7, 30, 48, 30, 40],
      "直播商品链接配置表·配置总表（24行）",
      ["库存列按LK-03重算；赠品条目不计算平台可售/可挂库存。"])

ws = wb.create_sheet("挂车明细")
headers = ["购物车位序", "讲解顺序", "SKU", "商品名称", "直播展示价(¥)", "可挂库存", "计划库存",
           "库存状态", "限购", "合规标签", "券标注"]
rows = []
for r in linked:
    p = r["p"]
    inv_state = "全量" if r["inv"]["cap"] == p["plan"] else "部分上架"
    rows.append([r["pos"], p["seq"], p["sku"], p["name"], p["live"], r["inv"]["cap"], p["plan"],
                 inv_state, r["limit"], r["comp_label"], r["coupon"]])
sheet(ws, headers, rows, [10, 10, 12, 25, 13, 10, 10, 10, 7, 30, 52],
      "挂车明细（18个SKU，位序1~18连续）",
      ["位序按讲解顺序压缩；部分上架SKU须在前台标记限量。"])

ws = wb.create_sheet("异常与赠品处理")
headers = ["讲解顺序", "SKU", "商品名称", "类型", "证据字段", "规则依据", "责任方", "处理动作"]
rows = []
for r in blocked:
    p = r["p"]
    if r["block_type"] == "价格违规":
        evidence = "直播价¥{:.2f}>站内¥{:.2f}且>30日低价¥{:.2f}".format(p["live"], p["site"], p["low30"])
        owner = "直播运营"
    elif r["block_type"] == "库存不足":
        evidence = "附件03无快照记录→平台可售0→可挂0"
        owner = "供应链计划"
    elif r["block_type"] == "合规拦截":
        evidence = r["comp_evidence"]
        owner = "跨境运营" if p["sku"] == "CB-D3" else "法务/品控"
    else:
        evidence = "条目类型=赠品"
        owner = "直播运营"
    rows.append([p["seq"], p["sku"], p["name"], r["block_type"], evidence, "+".join(r["rules"]), owner, r["action"]])
sheet(ws, headers, rows, [10, 13, 25, 13, 52, 16, 16, 46],
      "异常拦截与赠品处理（{}条）".format(len(blocked)),
      ["异常拦截{}条=价格{}/库存{}/合规{}；赠品不占位{}条不视作商品异常，但必须转入权益配置。".format(
          len(exceptions), len(price_blocked), len(inventory_blocked), len(compliance_blocked), len(gift_blocks))])

ws = wb.create_sheet("统计汇总")
rows = [
    ["总览", "商品池条数", len(PRODUCTS), "{}个正装SKU+{}个赠品条目".format(len(normal), len(gifts))],
    ["总览", "挂车SKU", len(linked), "正装链接率{}/{}={:.1f}%；全池挂车率{}/{}={:.1f}%".format(len(linked), len(normal), len(linked) / len(normal) * 100, len(linked), len(PRODUCTS), len(linked) / len(PRODUCTS) * 100)],
    ["总览", "不挂车条目", len(blocked), "异常拦截{}条+赠品不占位{}条".format(len(exceptions), len(gift_blocks))],
    ["库存", "挂车计划库存", plan_linked, "{}个挂车SKU计划合计".format(len(linked))],
    ["库存", "挂车可挂库存", cap_linked, "库存满足率{}/{}={:.1f}%".format(cap_linked, plan_linked, cap_linked / plan_linked * 100)],
    ["库存", "可挂库存货值上限", round(gmv_cap, 2), "按直播展示价×可挂库存计算，单位元"],
    ["库存", "部分上架SKU", len(partial), "；".join("{}={}/{}".format(r["p"]["sku"], r["inv"]["cap"], r["p"]["plan"]) for r in partial)],
    ["价格", "价格通过/违规", "{}/{}".format(price_passed_count, len(price_failed)), "{}个正装SKU中{}违规".format(len(normal), "/".join(price_violations))],
    ["价格", "等值边界通过", len(price_equal), "、".join(price_equal)],
    ["限购", "限购1/2/4/3分布", "{}/{}/{}/{}".format(limit_counts.get(1, 0), limit_counts.get(2, 0), limit_counts.get(4, 0), limit_counts.get(3, 0)), "大件/敏感品/消耗品/其他"],
    ["券标注", "参与/排除", "{}/{}".format(coupon_counts.get("参与", 0), coupon_counts.get("排除", 0)), "排除=" + "/".join(excluded_linked)],
    ["合规", "强制标签挂车SKU", special_label_count, comp_group_text],
    ["合规", "合规拦截", len(compliance_blocked), compliance_block_text],
    ["排序", "购物车位序", "1~{}连续".format(len(linked)), "跳过讲解序" + "/".join(str(x) for x in skipped_explain_seq)],
    ["提交", "配置提交时间", SUBMIT_TIME, "早于截止" + DEADLINE],
]
sheet(ws, ["维度", "指标", "数值", "口径/明细"], rows, [12, 22, 18, 70], "统计汇总", None)

ws = wb.create_sheet("口径说明")
rows = [
    ["配置范围", "仅附件01正装SKU可挂车；赠品条目不占购物车位，转入附件04权益配置。"],
    ["价格口径", "直播展示价必须同时≤站内日常价且≤近30天最低成交价；等于阈值允许。"],
    ["库存口径", "平台可售=主仓可售+floor(前置仓可售×60%)；在途/冻结不计；可挂库存=min(计划库存,max(0,平台可售-40))；快照无记录=0。"],
    ["限购口径", "大件≥3kg限购1；婴配粉/医疗器械/跨境敏感品限购2；纸尿裤/湿巾/辅食限购4；其他限购3。"],
    ["排序口径", "按讲解顺序升序压缩为位序1~18；不挂车条目不留空位。"],
    ["券口径", "按附件04 SKU券适用表标注；参与券文案为LIVE299-30满299减30、满足门槛可用、不叠加店铺券。"],
    ["合规口径", "资质以开播日2025-12-12判断；过期或缺失即拦截，不得以上播话术替代。"],
]
sheet(ws, ["条目", "说明"], rows, [16, 112], "口径说明", None)
wb.save(os.path.join(DEL, "直播商品链接配置表.xlsx"))

# ============ stats.json ============
stats = {
    "tid": TID,
    "scenario": "棉朵BloomBaby抖音双12母婴囤货节开播前链接配置：价格库存校验+合规标签+购物车排序+券标注+赠品承接+异常拦截",
    "session": {
        "session_id": SESSION_ID,
        "platform": "抖音",
        "live_time": "2025-12-12 20:00 UTC+8",
        "deadline": DEADLINE,
        "submit_time": SUBMIT_TIME,
        "snapshot_time": SNAPSHOT_TIME,
        "rule_version": RULE_VERSION,
    },
    "meta": {
        "meta_hit": True,
        "industry": "零售电商",
        "ability_options_source": "参考包7705056070724816655 ability文本5个条目，去除旧后缀[5/6]后pick全选合成[5/5]",
        "ability_pick": [0, 1, 2, 3, 4],
    },
    "counts": {
        "pool_rows": len(PRODUCTS),
        "normal_skus": len(normal),
        "gift_rows": len(gifts),
        "linked": len(linked),
        "blocked": len(blocked),
        "exception_blocked": len(exceptions),
        "gift_blocked": len(gift_blocks),
        "normal_link_rate": round(len(linked) / len(normal), 4),
        "pool_link_rate": round(len(linked) / len(PRODUCTS), 4),
    },
    "inventory": {
        "formula": "平台可售=主仓可售+floor(前置仓可售×60%)；可挂=min(计划,max(0,平台可售-40))；在途/冻结不计；缺失=0",
        "safety_stock": SAFETY_STOCK,
        "linked_plan_total": plan_linked,
        "linked_cap_total": cap_linked,
        "fill_rate": round(cap_linked / plan_linked, 4),
        "gmv_cap_yuan": round(gmv_cap, 2),
        "full_linked": len(full_linked),
        "partial_linked": {r["p"]["sku"]: {"plan": r["p"]["plan"], "available": r["inv"]["available"], "cap": r["inv"]["cap"]} for r in partial},
        "missing_snapshot": missing_snapshot,
    },
    "price": {
        "checked_normal_skus": len(normal),
        "passed": price_passed_count,
        "violated": len(price_failed),
        "violations": price_violations,
        "equal_boundary_passed": price_equal,
    },
    "limits": {
        "rule": "大件1/敏感品2/消耗品4/其他3",
        "distribution": {str(k): limit_counts[k] for k in sorted(limit_counts)},
        "limit1_skus": [r["p"]["sku"] for r in linked if r["limit"] == 1],
        "limit2_skus": [r["p"]["sku"] for r in linked if r["limit"] == 2],
    },
    "coupon": {
        "participate": coupon_counts.get("参与", 0),
        "excluded": coupon_counts.get("排除", 0),
        "excluded_skus": [r["p"]["sku"] for r in linked if r["coupon_type"] == "排除"],
    },
    "compliance": {
        "linked_special_label_count": special_label_count,
        "linked_comp_groups": comp_counts,
        "blocked": {r["p"]["sku"]: r["comp_evidence"] for r in compliance_blocked},
    },
    "ordering": {
        "positions": [[r["pos"], r["p"]["seq"], r["p"]["sku"]] for r in linked],
        "continuous": [r["pos"] for r in linked] == list(range(1, len(linked) + 1)),
        "skipped_explain_seq": skipped_explain_seq,
    },
    "exceptions": [{
        "seq": r["p"]["seq"], "sku": r["p"]["sku"], "type": r["block_type"],
        "rules": r["rules"], "action": r["action"]
    } for r in blocked],
    "linked_skus": [r["p"]["sku"] for r in linked],
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)

print("linked", len(linked), "blocked", len(blocked), "exceptions", len(exceptions), "gifts", len(gift_blocks))
print("inventory", cap_linked, "/", plan_linked, "=", round(cap_linked / plan_linked * 100, 1), "%", "gmv", round(gmv_cap, 2))
print("limits", dict(sorted(limit_counts.items())), "coupon", coupon_counts, "partial", [(r["p"]["sku"], r["inv"]["cap"]) for r in partial])
print("OK attachments=5 deliverable=1 stats written")
