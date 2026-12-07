#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037491399380790 交易反欺诈工作流 > 识别异常交易模式（P2，meta_hit=false）
场景：棉朵BloomBaby 双11期间规则+统计双轨异常交易模式识别——盗刷/羊毛党/刷单/账号接管/恶意退款
五类模式，各配识别规则+统计判据（频率/金额/设备/IP聚集）+证据链组装+置信度分级。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
"""
import json
import os
import random
import sys
from datetime import datetime, timedelta

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037491399380790"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

W_START = datetime(2025, 10, 25)
W_END = datetime(2025, 11, 12, 23, 59)
SNAP = datetime(2025, 11, 13, 10, 0)

# ============ 一、商品 / 渠道 / 支付 ============
# sku -> (品类, 名称, 单价CNY, 大件?)
SKUS = {
    "DB-NB02": ("纸尿裤", "棉朵纸尿裤NB码156片/箱", 289.0, 0),
    "DB-M76": ("纸尿裤", "棉朵纸尿裤M码76片/箱", 139.0, 0),
    "DB-LXXL44": ("纸尿裤", "棉朵拉拉裤XXXL44片", 199.0, 0),
    "NF-2S": ("奶粉", "棉朵婴儿奶粉2段900g罐", 369.0, 0),
    "NF-3S": ("奶粉", "棉朵婴儿奶粉3段900g罐", 399.0, 0),
    "NF-4S": ("奶粉", "棉朵儿童奶粉4段800g罐", 419.0, 0),
    "CS-MF": ("辅食", "棉朵婴儿米粉225g×6盒", 89.0, 0),
    "CS-GN": ("辅食", "棉朵胡萝卜果泥120g×12袋", 69.0, 0),
    "CS-YN": ("辅食", "棉朵婴幼儿营养面条", 59.0, 0),
    "CS-LZ": ("辅食", "棉朵婴儿鳕鱼肠", 45.0, 0),
    "XC-SF": ("洗护", "棉朵婴儿洗发沐浴二合一500ml", 79.0, 0),
    "XC-SM": ("洗护", "棉朵婴儿润肤乳300ml", 99.0, 0),
    "XC-MM": ("洗护", "棉朵婴儿面霜50g", 129.0, 0),
    "WJ-YL": ("玩具", "棉朵新生儿摇铃", 39.0, 0),
    "WJ-JM": ("玩具", "棉朵婴儿积木套装", 129.0, 0),
    "WJ-BC": ("玩具", "棉朵早教布书", 69.0, 0),
    "CX-CT": ("出行装备", "棉朵婴儿提篮", 399.0, 1),
    "CX-DM": ("出行装备", "棉朵妈咪包", 259.0, 0),
    "CX-YC": ("出行装备", "棉朵婴儿推车", 1299.0, 1),
    "CX-AQ": ("出行装备", "棉朵安全座椅0-4岁", 2199.0, 1),
}
CATEGORIES = ["纸尿裤", "奶粉", "辅食", "洗护", "玩具", "出行装备"]
CHANNELS_ONLINE = ["自营商城", "天猫旗舰店", "抖音店铺", "快手店铺", "跨境店铺"]
CHANNELS_ALL = CHANNELS_ONLINE + ["线下门店"]
CH_WEIGHTS = [("自营商城", 0.26), ("天猫旗舰店", 0.23), ("抖音店铺", 0.17),
               ("快手店铺", 0.10), ("跨境店铺", 0.06), ("线下门店", 0.18)]
PAY_METHODS = ["微信支付", "支付宝", "银行卡", "花呗/白条分期", "货到付款"]
COUPON_POOL = ["大促满减-199减50", "品类券-30", "品类券-50"]
COUPON_FACE = {"新人券-30": 30.0, "品类券-30": 30.0, "品类券-50": 50.0,
               "大促满减-199减50": 50.0, "大促满减-299减80": 80.0,
               "裂变红包-20": 20.0}

# ============ 二、账号画像 ============
ACCOUNTS = {}   # acc_id -> profile dict
ORDERS = []     # order dicts
PAY_TXNS = []   # payment txn dicts
COUPONS = []    # coupon usage rows
REFUNDS = []    # refund rows
LOGS = []       # login/device op logs
CARDS = {}      # card_fp -> profile

def D(s):
    return datetime.strptime(s, "%Y-%m-%d %H:%M")

def p2(x):
    return round(float(x) + 1e-9, 2)

def add_account(acc, reg, home_prov, home_dev, vip, hist_orders, hist_refunds,
                hist_max, svc, browse, addr, pay_pref, note=""):
    ACCOUNTS[acc] = dict(id=acc, reg=reg, home_prov=home_prov, home_dev=home_dev,
                         vip=vip, hist_orders=hist_orders, hist_refunds=hist_refunds,
                         hist_max=hist_max, svc=svc, browse=browse, addr=addr,
                         pay_pref=pay_pref, black="否", note=note)

def ship_fee(goods, items, ch):
    if ch == "线下门店":
        return 0.0
    fee = 15.0 if goods < 1000 else (30.0 if goods < 2500 else 45.0)
    if any(SKUS[s][3] for s, _ in items):
        fee += 15.0
    if ch == "跨境店铺":
        fee += 10.0
    return fee

def add_order(acc, dts, items, ch, recvprov, addr, dev, ip, ipprov, ipseg,
              pay="", card="", coupons=None, note="", status=None, cluster="",
              extra_txns=None, svc_cnt=None):
    a = ACCOUNTS[acc]
    dt = D(dts)
    goods = p2(sum(SKUS[s][2] * q for s, q in items))
    ship = ship_fee(goods, items, ch)
    cpn = coupons or []
    disc = p2(sum(COUPON_FACE[c] for c in cpn))
    paid = p2(max(goods + ship - disc, 1.0))
    if not pay:
        pay = a["pay_pref"] if ch != "线下门店" else rng.choice(["微信支付", "支付宝", "银行卡", "货到付款"])
    item_str = "、".join(f"{SKUS[s][1]}×{q}" for s, q in items)
    cats = {SKUS[s][0] for s, q in items}
    ono_idx = len(ORDERS) + 1
    ono = f"BB-{ono_idx:04d}"
    # 订单状态：退款单后续覆盖；默认按发货日推算
    ship_date = (dt.date() + timedelta(days=2 + (ono_idx % 3))).isoformat()
    if status is None:
        sd = dt.date() + timedelta(days=2 + (ono_idx % 3))
        if sd + timedelta(days=3) <= SNAP.date():
            status = "已完成"
        elif sd <= SNAP.date():
            status = "已发货"
        else:
            status = "已支付"
    o = dict(ono=ono, acc=acc, dt=dt, dts=dts, ch=ch, items=[list(x) for x in items],
             item_str=item_str, cats=cats, goods=goods, ship=p2(ship), disc=disc,
             paid=paid, pay=pay, card=card, dev=dev, ip=ip, ipseg=ipseg, ipprov=ipprov,
             recvprov=recvprov, addr=addr, status=status, note=note,
             coupon_n=len(cpn), coupon_desc="、".join(cpn), cluster=cluster,
             ship_date=ship_date, aftersale="", svc=svc_cnt if svc_cnt is not None else a["svc"])
    ORDERS.append(o)
    # 支付流水
    pay_time = (dt + timedelta(minutes=rng.randint(1, 25))).strftime("%Y-%m-%d %H:%M")
    pch = {"微信支付": "微信", "支付宝": "支付宝", "银行卡": "银行卡", "花呗/白条分期": "花呗/白条",
           "货到付款": "货到付款"}[pay]
    PAY_TXNS.append(dict(tid=f"PAY-{len(PAY_TXNS)+1:05d}", ono=ono, acc=acc, pch=pch,
                         card=card, amt=paid, ccy="CNY", time=pay_time, status="成功", note=""))
    if pay == "货到付款":
        PAY_TXNS[-1]["status"] = "待收款"
    for et in (extra_txns or []):
        PAY_TXNS.append(dict(tid=f"PAY-{len(PAY_TXNS)+1:05d}", ono=ono, acc=acc,
                             pch=pch, card=card, amt=et.get("amt", paid), ccy="CNY",
                             time=et.get("time", pay_time), status=et.get("status", "失败"),
                             note=et.get("note", "")))
    # 优惠券明细
    for c in cpn:
        COUPONS.append(dict(cid=f"CPN-{len(COUPONS)+1:05d}", ono=ono, acc=acc, cpn=c,
                            face=COUPON_FACE[c], time=o["dt"].strftime("%Y-%m-%d %H:%M"),
                            cond="满199可用" if "199" in c else ("满299可用" if "299" in c else "无门槛")))
    if card:
        CARDS.setdefault(card, dict(fp=card, bin_prov=kw_bin_prov(card), holder=kw_holder(card),
                                    first=o["dt"].strftime("%Y-%m-%d"), last=o["dt"].strftime("%Y-%m-%d"),
                                    accs=set(), onos=[]))
        CARDS[card]["accs"].add(acc)
        CARDS[card]["onos"].append(ono)
        CARDS[card]["last"] = o["dt"].strftime("%Y-%m-%d")
    return o

CARD_META = {}
def kw_bin_prov(card):
    return CARD_META.get(card, {}).get("bin_prov", "广东")
def kw_holder(card):
    return CARD_META.get(card, {}).get("holder", "持卡人*某")
def register_card(card, bin_prov, holder):
    CARD_META[card] = {"bin_prov": bin_prov, "holder": holder}

def add_refund(ono, acc, rtype, amt, rtime, rstatus, sign, reason, proof=""):
    REFUNDS.append(dict(rid=f"RF-{len(REFUNDS)+1:04d}", ono=ono, acc=acc, rtype=rtype,
                        amt=p2(amt), rtime=rtime, rstatus=rstatus, sign=sign,
                        reason=reason, proof=proof))
    for o in ORDERS:
        if o["ono"] == ono:
            o["aftersale"] = {"已退款": "已退款", "审核中": "退款中", "退货中": "退货退款中"}.get(rstatus, "退款中")
            if rstatus == "已退款":
                o["status"] = "已退款"
            break

# ============ 三、规则库 / 统计判据 / 置信度（附件02 同源） ============
RULE_DEFS = [
    # 盗刷
    ("R-QB-01", "盗刷", "规则", "同一支付卡指纹（脱敏卡号）关联的下单账号数 ≥3", "≥3个账号"),
    ("R-QB-02", "盗刷", "规则", "新注册账号（注册<30天）存在单笔实付≥2,000元且购买高客单品类（奶粉/出行装备大件）订单", "任一命中"),
    ("R-QB-03", "盗刷", "规则", "发卡行BIN归属省份与订单收货省份不一致，且簇内收货省份去重数 ≥3", "≥3个省"),
    ("R-QB-04", "盗刷", "规则", "支付流水存在验证失败/风控重试/拦截记录", "≥1笔"),
    # 羊毛党
    ("R-YM-01", "羊毛党", "规则", "簇内注册<14天账号占比 ≥70%", "≥70%"),
    ("R-YM-02", "羊毛党", "规则", "簇内使用≥2张优惠券的订单占比 ≥50%", "≥50%"),
    ("R-YM-03", "羊毛党", "规则", "簇内使用新人券订单占比 ≥50%，且相关账号注册<30天", "≥50%"),
    ("R-YM-04", "羊毛党", "规则", "簇内平均单笔优惠金额/商品金额 ≥25%", "≥25%"),
    ("R-YM-05", "羊毛党", "规则", "同一收货地址簇关联账号数 ≥5", "≥5个账号"),
    # 刷单
    ("R-SD-01", "刷单", "规则", "订单备注含好评返现类关键词（好评返现/五星好评/返现/好评返）的订单占比 ≥30%", "≥30%"),
    ("R-SD-02", "刷单", "规则", "同一收货地址簇72h内下单笔数 ≥15", "≥15笔"),
    ("R-SD-03", "刷单", "规则", "簇内Top3 SKU件数占比 ≥60%", "≥60%"),
    # 账号接管
    ("R-ZH-01", "账号接管", "规则", "登录IP省份与账号常用省份不一致，且设备指纹为窗口内首次出现的新设备", "同时成立"),
    ("R-ZH-02", "账号接管", "规则", "修改收货地址后24h内该账号下单金额合计 ≥1,500元", "≥1,500元"),
    ("R-ZH-03", "账号接管", "规则", "存在修改密码操作，且距首次异地登录 <24h", "任一成立"),
    ("R-ZH-04", "账号接管", "规则", "存在客服账号找回/冻结工单记录", "≥1条"),
    # 恶意退款
    ("R-TK-01", "恶意退款", "规则", "存在“未收到货”退款且对应订单物流签收状态=已签收", "≥1笔"),
    ("R-TK-02", "恶意退款", "规则", "账号90天内退款≥3次且退款率>40%", "同时成立"),
    ("R-TK-03", "恶意退款", "规则", "存在“仅退款”退款且商品已签收未退货", "≥1笔"),
    ("R-TK-04", "恶意退款", "规则", "退款后7天内再次下单且SKU同品类", "≥1次"),
    ("R-TK-05", "恶意退款", "规则", "同一收货地址簇≥3个账号存在“未收到货”+签收矛盾退款", "≥3个账号"),
]
STAT_DEFS = [
    ("S-QB-01", "盗刷", "频率", "同一支付卡指纹24h内成功支付峰值笔数", "≥3笔"),
    ("S-QB-02", "盗刷", "金额", "簇内实付金额>全渠道订单P95的订单占比", "≥30%"),
    ("S-QB-03", "盗刷", "设备", "簇内订单设备指纹去重数/订单数（设备聚集度）", "≤0.4"),
    ("S-YM-01", "羊毛党", "频率", "同一设备指纹24h内关联下单账号数峰值", "≥4个"),
    ("S-YM-02", "羊毛党", "IP", "同一IP地址段7天内关联下单账号数峰值", "≥8个"),
    ("S-YM-03", "羊毛党", "频率", "簇内发生退款账号占比", ">30%"),
    ("S-SD-01", "刷单", "频率", "簇内00:00-06:00时段下单占比", "≥70%"),
    ("S-SD-02", "刷单", "频率", "簇内账号注册日期跨度（天）", "≤7天且账号≥20"),
    ("S-SD-03", "刷单", "行为", "簇内客服咨询次数=0账号占比", "≥90%"),
    ("S-ZH-01", "账号接管", "金额", "接管后首笔订单金额/账号历史最高单笔金额", ">1.2倍"),
    ("S-ZH-02", "账号接管", "IP", "接管窗口内登录IP省份去重数", "≥2个省"),
    ("S-ZH-03", "账号接管", "设备", "新设备指纹首次出现日期与接管日相差天数", "≤2天"),
    ("S-TK-01", "恶意退款", "频率", "簇内“未收到货”退款占全部退款比例", "≥50%"),
    ("S-TK-02", "恶意退款", "频率", "簇内Top1退款理由占比", "≥70%"),
    ("S-TK-03", "恶意退款", "频率", "签收矛盾退款金额/退款总金额", "≥60%"),
]
GRADE_RULES = [
    ("高置信", "模式专属规则命中≥3条 且 统计判据命中≥2条 且 证据链类别≥4类 且 含≥1项硬证据（支付工具异常/退款签收矛盾/账号找回工单/券叠加超规则）", "直接移交人工复核处置队列"),
    ("中置信", "规则命中≥2条 且 统计判据命中≥1条 且 证据链类别≥3类；或满足高置信分值但仅间接证据（行为模式类，置信度上限中）", "列入优先复核名单，补充证据后定级"),
    ("低置信", "仅统计判据命中或规则命中<2条或证据链<3类", "纳入观察名单，滚动监测不处置"),
]

rng = random.Random(7709037491)

# 欺诈簇专用IP段预留，防止正常账号ipseg与欺诈簇冲突
_FRAUD_IPSEGS = {"183.6.44", "120.24.77", "120.24.18", "183.47.52",
                 "222.85.31", "120.40.66", "27.18.95", "121.204.55",
                 "221.15.9", "111.45.3", "43.88.2", "202.97.6", "183.136.4",
                 "112.24.8", "101.88.6", "61.135.2", "183.3.44", "119.6.77",
                 "97.12.5", "183.9.61", "14.17.88", "119.4.19", "58.20.9",
                 "114.88.3", "119.45.6", "58.16.20"}

# ============ 四、欺诈簇C1：盗刷（6账号18单） ============
register_card("CARD-4402-8891", "广东", "陈*强")
register_card("CARD-4402-7734", "广东", "刘*波")
# C1账号画像：新注册<30天、零历史、共享设备
C1_ACCOUNTS = [
    ("F01", "2025-10-26", "DEV-C1-01"), ("F02", "2025-10-27", "DEV-C1-01"),
    ("F03", "2025-10-28", "DEV-C1-01"), ("F04", "2025-10-30", "DEV-C1-02"),
    ("F05", "2025-11-01", "DEV-C1-02"), ("F06", "2025-11-02", "DEV-C1-02"),
]
for acc, reg, dev in C1_ACCOUNTS:
    add_account(acc, reg, "广东", dev, 0, rng.randint(0, 2), 0, 0.0, 0, rng.randint(0, 5),
                f"ADDR-F-{acc[1:]}", "银行卡")
C1 = [
    # acc, dt, items, ch, recvprov, addr, dev, ipseg, card, extra
    ("F01", "2025-10-29 15:22", [("NF-3S", 2), ("DB-NB02", 2)], "自营商城", "四川", "ADDR-F-101", "DEV-C1-01", "183.6.44", "CARD-4402-8891", {}),
    ("F01", "2025-11-01 02:14", [("CX-AQ", 1), ("NF-3S", 1)], "天猫旗舰店", "重庆", "ADDR-F-102", "DEV-C1-01", "183.6.44", "CARD-4402-8891", {"note": "夜间下单"}),
    ("F01", "2025-11-03 23:47", [("NF-4S", 1), ("CS-MF", 2)], "抖音店铺", "云南", "ADDR-F-103", "DEV-C1-01", "183.6.44", "CARD-4402-8891", {}),
    ("F02", "2025-10-30 09:05", [("DB-NB02", 3)], "快手店铺", "贵州", "ADDR-F-104", "DEV-C1-01", "183.6.44", "CARD-4402-8891", {}),
    ("F02", "2025-11-01 03:36", [("CX-YC", 1), ("DB-M76", 2)], "天猫旗舰店", "四川", "ADDR-F-105", "DEV-C1-01", "183.6.44", "CARD-4402-8891", {}),
    ("F02", "2025-11-04 01:19", [("NF-3S", 1), ("XC-SF", 1), ("XC-SM", 1)], "自营商城", "广西", "ADDR-F-106", "DEV-C1-01", "183.6.44", "CARD-4402-8891", {}),
    ("F03", "2025-10-31 14:52", [("NF-2S", 2), ("DB-NB02", 1)], "跨境店铺", "湖北", "ADDR-F-107", "DEV-C1-01", "183.6.44", "CARD-4402-8891", {}),
    ("F03", "2025-11-01 05:12", [("CX-CT", 2), ("WJ-JM", 1)], "抖音店铺", "重庆", "ADDR-F-108", "DEV-C1-01", "183.6.44", "CARD-4402-8891", {}),
    ("F03", "2025-11-05 22:11", [("NF-3S", 1), ("CS-GN", 3)], "天猫旗舰店", "云南", "ADDR-F-109", "DEV-C1-01", "183.6.44", "CARD-4402-8891", {}),
    ("F04", "2025-11-01 16:40", [("NF-3S", 2), ("DB-LXXL44", 1)], "自营商城", "贵州", "ADDR-F-110", "DEV-C1-02", "120.24.77", "CARD-4402-7734", {}),
    ("F04", "2025-11-03 02:55", [("CX-AQ", 1)], "快手店铺", "四川", "ADDR-F-111", "DEV-C1-02", "120.24.77", "CARD-4402-7734", {"extra_txns": [{"status": "失败", "note": "3DS验证失败-第1次重试", "time": "2025-11-03 02:41"}, {"status": "失败", "note": "3DS验证失败-第2次重试", "time": "2025-11-03 02:52"}]}),
    ("F04", "2025-11-06 05:12", [("NF-4S", 1), ("XC-MM", 1)], "抖音店铺", "广西", "ADDR-F-112", "DEV-C1-02", "120.24.77", "CARD-4402-7734", {}),
    ("F05", "2025-11-02 11:26", [("DB-NB02", 2), ("CS-MF", 1)], "天猫旗舰店", "湖北", "ADDR-F-113", "DEV-C1-02", "120.24.77", "CARD-4402-7734", {}),
    ("F05", "2025-11-04 03:44", [("NF-3S", 1), ("WJ-JM", 1)], "抖音店铺", "重庆", "ADDR-F-114", "DEV-C1-02", "120.24.77", "CARD-4402-7734", {}),
    ("F05", "2025-11-07 01:58", [("CX-DM", 1), ("CX-CT", 1)], "自营商城", "云南", "ADDR-F-115", "DEV-C1-02", "120.24.77", "CARD-4402-7734", {}),
    ("F06", "2025-11-02 21:14", [("NF-2S", 1), ("DB-M76", 2)], "快手店铺", "贵州", "ADDR-F-116", "DEV-C1-02", "120.24.77", "CARD-4402-7734", {}),
    ("F06", "2025-11-05 04:37", [("CX-AQ", 1), ("NF-4S", 1)], "天猫旗舰店", "四川", "ADDR-F-117", "DEV-C1-02", "120.24.77", "CARD-4402-7734", {"extra_txns": [{"status": "失败", "note": "3DS验证失败-风控拦截", "time": "2025-11-05 04:22"}]}),
    ("F06", "2025-11-08 23:53", [("CS-LZ", 4), ("WJ-YL", 2)], "抖音店铺", "广西", "ADDR-F-118", "DEV-C1-02", "120.24.77", "CARD-4402-7734", {}),
]
for i, (acc, dts, items, ch, rp, addr, dev, ipseg, card, kw) in enumerate(C1):
    ip = f"{ipseg}.{30 + i % 200}"
    add_order(acc, dts, items, ch, rp, addr, dev, ip, "广东", ipseg,
              pay="银行卡", card=card, note=kw.get("note", ""), cluster="C1-盗刷",
              extra_txns=kw.get("extra_txns"))

# ============ 五、欺诈簇C2：羊毛党（23账号31单） ============
PROMO_SKUS = ["CS-MF", "CS-GN", "CS-YN", "CS-LZ", "XC-SF", "XC-SM", "WJ-JM", "DB-M76", "NF-2S"]
PROMO_DEV = ["DEV-P-01", "DEV-P-02", "DEV-P-03", "DEV-P-04"]
PROMO_IPS = ["120.24.18", "183.47.52"]
PROMO_ADDR = ["ADDR-P-01", "ADDR-P-02"]
PROMO_REG = ["2025-11-05", "2025-11-05", "2025-11-06", "2025-11-06", "2025-11-07",
             "2025-11-07", "2025-11-08", "2025-11-08", "2025-11-09", "2025-11-09",
             "2025-11-05", "2025-11-06", "2025-11-07", "2025-11-08", "2025-11-09",
             "2025-11-06", "2025-11-07", "2025-11-08", "2025-11-09", "2025-11-05",
             "2025-11-06", "2025-11-07", "2025-11-08"]
P_ACCOUNTS = [f"P{i:02d}" for i in range(1, 24)]
for i, acc in enumerate(P_ACCOUNTS):
    add_account(acc, PROMO_REG[i], "广东", PROMO_DEV[i % 4], 0, 0, 0, 0.0, 0,
                rng.randint(0, 8), PROMO_ADDR[0] if i < 18 else PROMO_ADDR[1],
                rng.choice(["微信支付", "支付宝"]), "批量注册疑似羊毛党")
    n_ord = 2 if i < 8 else 1
    for j in range(n_ord):
        # 商品金额目标 300~460
        while True:
            s1 = rng.choice(PROMO_SKUS)
            s2 = rng.choice(PROMO_SKUS)
            if s1 == s2:
                s2 = rng.choice(PROMO_SKUS)
            q1 = rng.randint(2, 4)
            q2 = rng.randint(1, 3)
            goods_try = p2(SKUS[s1][2] * q1 + SKUS[s2][2] * q2)
            if 300 <= goods_try <= 460:
                break
        items = [(s1, q1), (s2, q2)]
        # 优惠券叠加：新人券+大促券(+品类券)
        if goods_try >= 299:
            cpn = ["新人券-30", "大促满减-299减80", "品类券-50"]
        else:
            cpn = ["新人券-30", "大促满减-199减50"]
        day = rng.choice(["11-10", "11-10", "11-11", "11-11", "11-12", "11-09"])
        hh = rng.randint(9, 22)
        mm = rng.randint(10, 59)
        dts = f"2025-{day} {hh:02d}:{mm:02d}"
        dev = PROMO_DEV[i % 4]
        ipseg = PROMO_IPS[i % 2]
        addr = PROMO_ADDR[0] if i < 18 else PROMO_ADDR[1]
        ch = rng.choice(CHANNELS_ONLINE[:4])
        add_order(acc, dts, items, ch, "广东", addr, dev,
                  f"{ipseg}.{40 + i % 150}", "广东", ipseg,
                  pay=rng.choice(["微信支付", "支付宝"]), coupons=cpn,
                  note="", cluster="C2-羊毛党")
# 羊毛党退款：8笔（拍错/未发货/质量退货），不触碰恶意退款口径
PROMO_REFUND = [("P03", 0, "拍错重拍", "未发货", "2025-11-11 14:20", "已退款"),
                ("P07", 0, "未发货取消", "未发货", "2025-11-11 16:05", "已退款"),
                ("P12", 0, "质量问题退货", "运输中", "2025-11-12 09:40", "退货中"),
                ("P15", 0, "拍错重拍", "未发货", "2025-11-12 11:15", "已退款"),
                ("P18", 0, "未发货取消", "未发货", "2025-11-12 15:30", "已退款"),
                ("P20", 0, "质量问题退货", "运输中", "2025-11-13 09:30", "退货中"),
                ("P22", 0, "拍错重拍", "未发货", "2025-11-13 09:35", "已退款"),
                ("P23", 0, "未发货取消", "未发货", "2025-11-13 09:55", "已退款")]
_promo_acc_orders = {}
for o in ORDERS:
    if o["cluster"] == "C2-羊毛党":
        _promo_acc_orders.setdefault(o["acc"], []).append(o)
for acc, idx, rtype, sign, rt, rs in PROMO_REFUND:
    o = _promo_acc_orders[acc][idx]
    add_refund(o["ono"], acc, rtype, o["paid"], rt, rs, sign,
               "羊毛党套券后退款" if "质量" not in rtype else "质量问题退货", "")

# ============ 六、欺诈簇C3：刷单（34账号44单） ============
BRUSH_POOL = [("CS-MF", 3), ("CS-GN", 3), ("CS-YN", 3), ("CS-LZ", 2),
              ("XC-SF", 1), ("WJ-YL", 1), ("WJ-BC", 1), ("NF-2S", 1), ("DB-M76", 1)]
BRUSH_NOTES = ["好评返现返20", "五星好评返15元", "好评返现金5元", "收货后返现10元",
               "五星好评返20", "好评返红包"]
BRUSH_DEV = ["DEV-S-01", "DEV-S-02", "DEV-S-03", "DEV-S-04", "DEV-S-05", "DEV-S-06"]
BRUSH_IPS = ["222.85.31", "120.40.66", "27.18.95"]
S_ACCOUNTS = [f"S{i:02d}" for i in range(1, 35)]
for i, acc in enumerate(S_ACCOUNTS):
    prov_s = "河南" if i < 20 else ("安徽" if i < 28 else "湖北")
    addr_s = "ADDR-S-01" if i < 28 else "ADDR-S-02"
    add_account(acc, f"2025-11-{2 + i % 5:02d}", prov_s, BRUSH_DEV[i % 6], 0, 0, 0, 0.0,
                0, rng.randint(0, 3), addr_s, rng.choice(["微信支付", "支付宝"]),
                "批量注册疑似刷单")
    n_ord = 2 if i < 10 else 1
    for j in range(n_ord):
        # Top3 SKU 加权：CS-MF/CS-GN/CS-YN 占比≥60%
        pick = rng.choices([s for s, _ in BRUSH_POOL], weights=[w for _, w in BRUSH_POOL], k=2)
        if pick[0] == pick[1]:
            pick[1] = rng.choice([s for s in PROMO_SKUS if s != pick[0]])
        q1 = rng.randint(1, 4)
        q2 = rng.randint(1, 3)
        items = [(pick[0], q1), (pick[1], q2)]
        day = rng.choice(["11-08", "11-09", "11-10", "11-10", "11-11", "11-11"])
        if rng.random() < 0.72:
            hh = rng.randint(2, 5)
        else:
            hh = rng.randint(10, 22)
        mm = rng.randint(0, 59)
        dts = f"2025-{day} {hh:02d}:{mm:02d}"
        dev = BRUSH_DEV[i % 6]
        ipseg = BRUSH_IPS[0] if i < 20 else (BRUSH_IPS[1] if i < 28 else BRUSH_IPS[2])
        addr = addr_s
        ch = rng.choice(CHANNELS_ONLINE[:4])
        note = rng.choice(BRUSH_NOTES) if rng.random() < 0.64 else ""
        add_order(acc, dts, items, ch, prov_s,
                  addr, dev, f"{ipseg}.{50 + i % 150}",
                  prov_s, ipseg,
                  pay=rng.choice(["微信支付", "支付宝"]), note=note, cluster="C3-刷单")

# ============ 七、欺诈簇C4：账号接管（5账号8单） ============
ATO_SPECS = [
    # acc, home_prov, home_dev, home_addr, hijack_prov, hijack_ipseg, new_dev, new_addr, recvprov
    ("A01", "江苏", "DEV-A-01", "ADDR-A-01", "西藏", "221.15.9", "DEV-Z-01", "ADDR-Z-01", "四川"),
    ("A02", "浙江", "DEV-A-02", "ADDR-A-02", "海南", "111.45.3", "DEV-Z-02", "ADDR-Z-02", "广东"),
    ("A03", "北京", "DEV-A-03", "ADDR-A-03", "新疆", "43.88.2", "DEV-Z-03", "ADDR-Z-03", "辽宁"),
    ("A04", "广东", "DEV-A-04", "ADDR-A-04", "黑龙江", "202.97.6", "DEV-Z-04", "ADDR-Z-04", "河南"),
    ("A05", "四川", "DEV-A-05", "ADDR-A-05", "云南", "183.136.4", "DEV-Z-05", "ADDR-Z-05", "江苏"),
]
ATO_ORDERS = [
    ("A01", "2025-11-07 04:05", [("CX-AQ", 1), ("NF-3S", 1)], "天猫旗舰店", "支付宝"),
    ("A01", "2025-11-07 23:58", [("NF-4S", 1), ("CS-MF", 2)], "抖音店铺", "支付宝"),
    ("A02", "2025-11-08 02:33", [("NF-3S", 2), ("DB-NB02", 3)], "天猫旗舰店", "支付宝"),
    ("A03", "2025-11-09 15:20", [("CX-YC", 1), ("WJ-JM", 1)], "自营商城", "花呗/白条分期"),
    ("A03", "2025-11-10 01:12", [("DB-NB02", 3), ("CS-GN", 2)], "快手店铺", "花呗/白条分期"),
    ("A04", "2025-11-10 22:47", [("CX-YC", 1), ("NF-4S", 1)], "抖音店铺", "支付宝"),
    ("A05", "2025-11-11 10:14", [("CX-AQ", 1)], "自营商城", "支付宝"),
    ("A05", "2025-11-11 22:40", [("NF-3S", 1), ("WJ-BC", 1)], "快手店铺", "支付宝"),
]
ATO_LOGIN_SEQ = {
    "A01": [("2025-11-05 19:20", "登录", "江苏", "112.24.8", "DEV-A-01"),
            ("2025-11-07 03:12", "登录", "西藏", "221.15.9", "DEV-Z-01"),
            ("2025-11-07 03:20", "修改密码", "西藏", "221.15.9", "DEV-Z-01"),
            ("2025-11-07 03:44", "修改收货地址", "西藏", "221.15.9", "DEV-Z-01"),
            ("2025-11-07 15:40", "登录", "青海", "97.12.5", "DEV-Z-01"),
            ("2025-11-07 09:30", "账号找回工单", "江苏", "112.24.8", "DEV-A-01")],
    "A02": [("2025-11-06 20:15", "登录", "浙江", "101.88.6", "DEV-A-02"),
            ("2025-11-08 01:47", "登录", "海南", "111.45.3", "DEV-Z-02"),
            ("2025-11-08 01:55", "修改密码", "海南", "111.45.3", "DEV-Z-02"),
            ("2025-11-08 02:10", "修改收货地址", "海南", "111.45.3", "DEV-Z-02"),
            ("2025-11-08 14:22", "登录", "云南", "183.9.61", "DEV-Z-02"),
            ("2025-11-09 10:15", "账号找回工单", "浙江", "101.88.6", "DEV-A-02")],
    "A03": [("2025-11-08 21:40", "登录", "北京", "61.135.2", "DEV-A-03"),
            ("2025-11-09 14:50", "登录", "新疆", "43.88.2", "DEV-Z-03"),
            ("2025-11-09 14:58", "修改密码", "新疆", "43.88.2", "DEV-Z-03"),
            ("2025-11-09 15:02", "修改收货地址", "新疆", "43.88.2", "DEV-Z-03"),
            ("2025-11-09 23:05", "登录", "广东", "14.17.88", "DEV-Z-03"),
            ("2025-11-10 08:40", "账号找回工单", "北京", "61.135.2", "DEV-A-03")],
    "A04": [("2025-11-09 18:05", "登录", "广东", "183.3.44", "DEV-A-04"),
            ("2025-11-10 22:14", "登录", "黑龙江", "202.97.6", "DEV-Z-04"),
            ("2025-11-10 22:22", "修改密码", "黑龙江", "202.97.6", "DEV-Z-04"),
            ("2025-11-10 22:31", "修改收货地址", "黑龙江", "202.97.6", "DEV-Z-04"),
            ("2025-11-11 06:33", "登录", "四川", "119.4.19", "DEV-Z-04"),
            ("2025-11-11 09:05", "账号找回工单", "广东", "183.3.44", "DEV-A-04")],
    "A05": [("2025-11-10 20:30", "登录", "四川", "119.6.77", "DEV-A-05"),
            ("2025-11-11 09:58", "登录", "云南", "183.136.4", "DEV-Z-05"),
            ("2025-11-11 10:05", "修改密码", "云南", "183.136.4", "DEV-Z-05"),
            ("2025-11-11 10:12", "修改收货地址", "云南", "183.136.4", "DEV-Z-05"),
            ("2025-11-11 20:15", "登录", "贵州", "58.20.9", "DEV-Z-05"),
            ("2025-11-12 08:20", "账号找回工单", "四川", "119.6.77", "DEV-A-05")],
}
ATO_META = {a[0]: a for a in ATO_SPECS}
ATO_HIST = {"A01": ("2023-05-20", "江苏", "DEV-A-01", "ADDR-A-01", 4, 26, 1, 1800.0, 6, 140),
            "A02": ("2024-01-10", "浙江", "DEV-A-02", "ADDR-A-02", 3, 22, 0, 1100.0, 5, 160),
            "A03": ("2023-11-05", "北京", "DEV-A-03", "ADDR-A-03", 3, 30, 2, 1100.0, 7, 200),
            "A04": ("2024-04-18", "广东", "DEV-A-04", "ADDR-A-04", 4, 34, 1, 1400.0, 8, 180),
            "A05": ("2023-08-30", "四川", "DEV-A-05", "ADDR-A-05", 3, 28, 0, 1700.0, 5, 150)}
for acc, h in ATO_HIST.items():
    add_account(acc, h[0], h[1], h[2], h[4], h[5], h[6], h[7], h[8], h[9], h[3], "微信支付",
                "高复购老账号")
for acc, dts, items, ch, pay in ATO_ORDERS:
    m = ATO_META[acc]
    add_order(acc, dts, items, ch, m[8], m[7], m[6],
              f"{m[5]}.{60 + len(ORDERS) % 140}", m[4], m[5],
              pay=pay, note="", cluster="C4-账号接管")

# ============ 八、欺诈簇C5：恶意退款（8账号19单13退） ============
IPSEG_OF = {"R01": "114.88.3", "R02": "119.45.6", "R03": "58.16.20",
            "R04": "121.204.55", "R05": "121.204.55", "R06": "121.204.55",
            "R07": "121.204.55", "R08": "121.204.55"}
REFUND_ACCOUNTS = [
    # acc, reg, prov, dev, addr, vip, hist_orders, hist_refunds, hist_max, svc, browse
    ("R01", "2024-03-12", "江苏", "DEV-R-101", "ADDR-R-101", 2, 4, 1, 1200.0, 3, 90),
    ("R02", "2024-08-20", "浙江", "DEV-R-102", "ADDR-R-102", 1, 6, 0, 900.0, 2, 60),
    ("R03", "2025-06-15", "四川", "DEV-R-103", "ADDR-R-103", 0, 3, 1, 700.0, 1, 30),
    ("R04", "2024-11-02", "江苏", "DEV-R-01", "ADDR-R-01", 1, 4, 0, 800.0, 2, 50),
    ("R05", "2025-01-18", "江苏", "DEV-R-01", "ADDR-R-01", 0, 2, 1, 600.0, 1, 20),
    ("R06", "2024-06-30", "江苏", "DEV-R-01", "ADDR-R-01", 2, 7, 2, 1500.0, 4, 110),
    ("R07", "2025-03-08", "江苏", "DEV-R-02", "ADDR-R-01", 0, 1, 0, 500.0, 0, 10),
    ("R08", "2024-09-25", "江苏", "DEV-R-02", "ADDR-R-01", 1, 5, 1, 1100.0, 2, 70),
]
REFUND_ORDERS = [
    # acc, dts, items, ch, recvprov(=home), pay
    ("R01", "2025-11-04 10:20", [("NF-3S", 1), ("DB-NB02", 1)], "自营商城", "微信支付"),
    ("R01", "2025-11-06 15:44", [("CX-DM", 1), ("CS-MF", 1)], "天猫旗舰店", "支付宝"),
    ("R01", "2025-11-08 20:15", [("WJ-JM", 1), ("CS-GN", 2)], "抖音店铺", "微信支付"),
    ("R01", "2025-11-11 09:30", [("DB-M76", 2), ("NF-2S", 1)], "快手店铺", "支付宝"),
    ("R01", "2025-11-11 18:05", [("NF-3S", 1)], "快手店铺", "微信支付"),
    ("R02", "2025-11-05 11:12", [("NF-2S", 2)], "自营商城", "支付宝"),
    ("R02", "2025-11-07 16:30", [("XC-SF", 1), ("XC-SM", 1)], "天猫旗舰店", "微信支付"),
    ("R02", "2025-11-09 13:47", [("CS-MF", 2)], "抖音店铺", "支付宝"),
    ("R02", "2025-11-11 10:22", [("WJ-BC", 1), ("CS-LZ", 2)], "快手店铺", "微信支付"),
    ("R03", "2025-11-06 09:55", [("DB-NB02", 2), ("CS-GN", 2)], "自营商城", "微信支付"),
    ("R03", "2025-11-08 14:18", [("WJ-JM", 1), ("WJ-BC", 1)], "天猫旗舰店", "支付宝"),
    ("R03", "2025-11-10 20:40", [("CS-MF", 1), ("CS-LZ", 2)], "抖音店铺", "微信支付"),
    ("R04", "2025-11-06 12:33", [("NF-3S", 1)], "自营商城", "微信支付"),
    ("R05", "2025-11-07 15:26", [("DB-LXXL44", 2)], "天猫旗舰店", "支付宝"),
    ("R05", "2025-11-10 11:09", [("CS-MF", 2)], "抖音店铺", "微信支付"),
    ("R06", "2025-11-08 18:51", [("NF-4S", 1), ("WJ-YL", 1)], "自营商城", "支付宝"),
    ("R07", "2025-11-09 09:17", [("XC-MM", 1), ("XC-SF", 1)], "快手店铺", "微信支付"),
    ("R08", "2025-11-10 16:42", [("DB-M76", 3)], "天猫旗舰店", "支付宝"),
    ("R08", "2025-11-11 12:05", [("CS-GN", 3)], "抖音店铺", "微信支付"),
]
for i, (acc, reg, prov, dev, addr, vip, ho, hr, hm, svc, br) in enumerate(REFUND_ACCOUNTS):
    add_account(acc, reg, prov, dev, vip, ho, hr, hm, svc, br, addr, "微信支付")
for acc, dts, items, ch, pay in REFUND_ORDERS:
    a = ACCOUNTS[acc]
    seg = IPSEG_OF.get(acc, "114.88.3")
    add_order(acc, dts, items, ch, a["home_prov"], a["addr"], a["home_dev"],
              f"{seg}.{60 + len(ORDERS) % 140}", a["home_prov"], seg, pay=pay,
              cluster="C5-恶意退款")

# 恶意退款单：按账号内订单序号精确指定（序号=该账号REFUND_ORDERS中的出现顺序）
RF = {
    ("R01", 0): ("未收到货", "2025-11-10 15:30", "已退款", "已签收", "未收到货，申请全额退款", "仅提供物流单号，无签收照片"),
    ("R01", 1): ("未收到货", "2025-11-11 10:20", "已退款", "已签收", "未收到货，申请全额退款", "无"),
    ("R01", 3): ("未收到货", "2025-11-12 09:45", "已退款", "已签收", "显示已签收但本人未收到", "与签收记录矛盾"),
    ("R02", 0): ("仅退款-质量问题", "2025-11-12 08:15", "已退款", "已签收", "商品有质量问题，仅退款不退货", "未提供商品照片"),
    ("R02", 1): ("未收到货", "2025-11-13 09:30", "审核中", "已签收", "未收到货", "无"),
    ("R03", 0): ("未收到货", "2025-11-12 14:00", "已退款", "已签收", "未收到货", "签收人非本人"),
    ("R03", 1): ("退货退款-质量问题", "2025-11-13 09:50", "退货中", "已签收", "质量问题退货退款", "退货物流在途"),
    ("R04", 0): ("未收到货", "2025-11-12 16:40", "已退款", "已签收", "未收到货", "无"),
    ("R05", 0): ("未收到货", "2025-11-13 09:00", "已退款", "已签收", "未收到货", "与签收记录矛盾"),
    ("R05", 1): ("仅退款-拍错", "2025-11-13 09:30", "已退款", "未发货", "拍错重拍仅退款", "未发货取消"),
    ("R06", 0): ("退货退款-质量问题", "2025-11-13 09:20", "退货中", "已签收", "质量问题退货退款", "退货物流在途"),
    ("R07", 0): ("未收到货", "2025-11-13 09:50", "已退款", "已签收", "未收到货", "无"),
    ("R08", 0): ("未收到货", "2025-11-13 09:55", "已退款", "已签收", "未收到货", "与签收记录矛盾"),
}
_seq = {}
_acc_orders = {}
for o in ORDERS:
    if o["cluster"] == "C5-恶意退款":
        _acc_orders.setdefault(o["acc"], []).append(o)
for acc in ["R01", "R02", "R03", "R04", "R05", "R06", "R07", "R08"]:
    for idx, o in enumerate(_acc_orders.get(acc, [])):
        if (acc, idx) in RF:
            t, rt, rs, sg, rsn, pf = RF[(acc, idx)]
            add_refund(o["ono"], acc, t, o["paid"], rt, rs, sg, rsn, pf)

# ============ 九、正常账号与背景订单 ============
PROV_IP = {"江苏": "112.90", "浙江": "183.6", "广东": "120.24", "山东": "182.37",
           "河南": "171.44", "四川": "119.6", "湖北": "58.48", "湖南": "36.110",
           "河北": "61.48", "安徽": "218.23", "福建": "27.154", "陕西": "60.12",
           "辽宁": "59.46", "江西": "58.20", "山西": "211.90", "广西": "116.252",
           "云南": "183.136", "贵州": "58.16", "黑龙江": "202.97", "吉林": "123.138",
           "海南": "111.45", "天津": "117.40", "北京": "61.135", "上海": "116.228",
           "重庆": "183.68", "内蒙古": "101.42", "甘肃": "124.88", "新疆": "43.88",
           "西藏": "221.15", "青海": "125.88", "宁夏": "111.128"}
PROV_W = [("江苏", 10), ("浙江", 10), ("广东", 10), ("山东", 8), ("河南", 7), ("四川", 7),
          ("湖北", 6), ("湖南", 6), ("河北", 6), ("安徽", 5), ("福建", 5), ("陕西", 4),
          ("辽宁", 4), ("江西", 4), ("山西", 3), ("广西", 3), ("云南", 3), ("贵州", 3),
          ("黑龙江", 2), ("吉林", 2), ("海南", 2), ("天津", 2), ("北京", 4), ("上海", 4),
          ("重庆", 4), ("内蒙古", 1), ("甘肃", 1), ("新疆", 1), ("西藏", 1), ("青海", 1), ("宁夏", 1)]
PROVS = [p for p, _ in PROV_W]
PROV_WT = [w for _, w in PROV_W]
NORM_CATS = ["纸尿裤", "奶粉", "辅食", "洗护", "玩具", "出行装备"]
CAT_PREF = [("纸尿裤", 32), ("奶粉", 30), ("辅食", 13), ("洗护", 11), ("玩具", 8), ("出行装备", 6)]
SKUS_BY_CAT = {}
for s, (c, _, _, _) in SKUS.items():
    SKUS_BY_CAT.setdefault(c, []).append(s)

def norm_ipseg(prov, uniq):
    pref = PROV_IP.get(prov, "101.200")
    return f"{pref}.{uniq % 250 + 3}.{uniq // 250 + 3}"

_ipseg_used = set(_FRAUD_IPSEGS)  # 欺诈簇IP段预留，防止正常账号冲突
def fresh_ipseg(prov):
    while True:
        cand = norm_ipseg(prov, len(_ipseg_used) + rng.randint(0, 400))
        if cand not in _ipseg_used:
            _ipseg_used.add(cand)
            return cand

# 边界判例账号（显式）：VIP大额囤货/家庭共用/跨境转运/新客单券
BOUNDARY_DEFS = [
    ("N0101", "2023-08-15", "江苏", "DEV-N-0101", 5, 80, 1, 3800.0, 9, 260, "ADDR-N-0101", "微信支付", "孕产妇高复购家庭"),
    ("N0102", "2024-02-20", "浙江", "DEV-N-0102", 5, 96, 2, 5200.0, 10, 320, "ADDR-N-0102", "支付宝", "高净值会员"),
    ("N0103", "2024-11-11", "广东", "DEV-N-FAM1", 2, 30, 0, 1600.0, 4, 120, "ADDR-N-FAM1", "微信支付", "家庭共用设备-母亲"),
    ("N0104", "2024-12-03", "广东", "DEV-N-FAM1", 1, 18, 0, 1100.0, 2, 80, "ADDR-N-FAM1", "微信支付", "家庭共用设备-父亲"),
    ("N0105", "2025-09-20", "福建", "DEV-N-0105", 3, 40, 1, 2400.0, 5, 150, "ADDR-TRN-01", "支付宝", "跨境转运地址常客"),
    ("N0106", "2025-11-08", "山东", "DEV-N-0106", 0, 0, 0, 0.0, 0, 5, "ADDR-N-0106", "微信支付", "新注册用户"),
]
for b in BOUNDARY_DEFS:
    add_account(*b)

N_NORM = 102  # N0001..N0102（N0101/N0102已在边界定义；编号避开）
norm_ids = []
for i in range(1, N_NORM + 1):
    acc = f"N{i:04d}"
    if acc in ACCOUNTS:
        continue
    norm_ids.append(acc)
# 边界账号 N0101/N0102 已存在；把 N0101/N0102 从生成池中排除并补足数量
extra_pool = [f"N{i:04d}" for i in range(103, 130)]
norm_ids += extra_pool
norm_ids = [a for a in norm_ids if a not in ACCOUNTS]

for acc in norm_ids:
    prov = rng.choices(PROVS, weights=PROV_WT)[0]
    vip = rng.choices([0, 1, 2, 3, 4, 5], weights=[30, 25, 20, 15, 8, 2])[0]
    # 注册日期：85% 老号，15% 新号(<60天)
    if rng.random() < 0.15:
        reg = f"2025-{rng.randint(9, 11):02d}-{rng.randint(1, 28):02d}"
    else:
        reg = f"{rng.randint(2023, 2025)}-{rng.randint(1, 12):02d}-{rng.randint(1, 28):02d}"
    dev = f"DEV-N-{acc[1:]}"
    addr = f"ADDR-N-{acc[1:]}"
    hist_orders = int(3 + vip * 4 + rng.random() * 30)
    hist_refunds = rng.choices([0, 1, 2], weights=[70, 25, 5])[0]
    hist_max = round(400 + vip * 320 + rng.random() * 900, 1)
    svc = int(rng.random() * (2 + vip * 2))
    browse = int(20 + vip * 30 + rng.random() * 200)
    add_account(acc, reg, prov, dev, vip, hist_orders, hist_refunds, hist_max,
                svc, browse, addr, rng.choices(["微信支付", "支付宝", "银行卡"], weights=[55, 30, 15])[0])

# 正常订单生成
NORM_ORDERS_TARGET = 268
norm_accs = list(norm_ids)
made = 0
attempts = 0
while made < NORM_ORDERS_TARGET and attempts < 4000:
    attempts += 1
    acc = rng.choice(norm_accs)
    a = ACCOUNTS[acc]
    # 活跃度：非活跃账号少量订单
    if rng.random() < 0.18:
        continue
    # 日期：峰值期权重
    day = rng.choices(
        [f"10-{d:02d}" for d in range(25, 32)] + [f"11-{d:02d}" for d in range(1, 13)],
        weights=[2, 2, 2, 3, 3, 4, 5] + [5, 6, 7, 8, 10, 12, 14, 16, 18, 20, 22, 26])[0]
    if rng.random() < 0.72:
        hh = rng.randint(8, 23)
    else:
        hh = rng.randint(0, 7)
    dts = f"2025-{day} {hh:02d}:{rng.randint(0, 59):02d}"
    dt = D(dts)
    if dt < W_START or dt > W_END:
        continue
    # 品类偏好
    cat = rng.choices(NORM_CATS, weights=[w for _, w in CAT_PREF])[0]
    pool = SKUS_BY_CAT[cat]
    n_items = rng.choices([1, 2, 3], weights=[45, 40, 15])[0]
    items = []
    for _ in range(n_items):
        s = rng.choice(pool)
        if cat in ("奶粉", "出行装备"):
            q = rng.choice([1, 1, 2])
        elif cat == "纸尿裤":
            q = rng.choice([1, 2, 2, 3])
        else:
            q = rng.randint(1, 4)
        if items and items[-1][0] == s:
            items[-1][1] += q
        else:
            items.append([s, q])
    ch = rng.choices(CHANNELS_ALL, weights=[w * 100 for _, w in CH_WEIGHTS])[0]
    online = ch in CHANNELS_ONLINE
    # 收货省份：92% 常用省，其余邻近省
    recvprov = a["home_prov"] if rng.random() < 0.92 else rng.choice([p for p in PROVS if p != a["home_prov"]])
    # 地址簇：家庭共用账号用共用簇
    addr = a["addr"]
    if acc == "N0103" or acc == "N0104":
        addr = "ADDR-N-FAM1"
    if acc == "N0105":
        addr = "ADDR-TRN-01"
    # 设备/IP
    if online:
        dev = a["home_dev"]
        ipseg = fresh_ipseg(a["home_prov"])
        # 存账号ipseg供后续订单复用：写回profile扩展字段
        if "ipseg" not in a:
            a["ipseg"] = ipseg
        else:
            ipseg = a["ipseg"]
        ip = f"{ipseg}.{rng.randint(2, 250)}"
        ipprov = a["home_prov"]
    else:
        dev, ip, ipseg, ipprov = "", "", "", ""
        recvprov = rng.choice(["江苏", "浙江", "广东", "山东", "四川", "湖北"])
    # 优惠券：在线12%单券，线下5%
    cpn = []
    if online and rng.random() < 0.12:
        goods_est = sum(SKUS[s][2] * q for s, q in items)
        cpn = [rng.choice([c for c in COUPON_POOL if ("199" not in c or goods_est >= 199) and ("50" not in c or goods_est >= 300)])]
    elif not online and rng.random() < 0.05:
        cpn = ["品类券-30"]
    # 支付方式
    if ch == "线下门店":
        pay = rng.choices(["微信支付", "支付宝", "银行卡", "货到付款"], weights=[40, 30, 20, 10])[0]
    else:
        pay = a["pay_pref"] if rng.random() < 0.8 else rng.choice(["微信支付", "支付宝", "银行卡", "花呗/白条分期"])
    card = ""
    if pay == "银行卡" and online:
        card = f"CARD-N-{acc}"
        register_card(card, a["home_prov"], f"{a['id'][-2:]}*用户")
    note = ""
    if rng.random() < 0.04:
        note = rng.choice(["双11囤货", "门店自提", "直播间下单", "赠品已补发", "定期购第二单"])
    add_order(acc, dts, [tuple(x) for x in items], ch, recvprov, addr, dev, ip, ipprov,
              ipseg, pay=pay, card=card, coupons=cpn, note=note, cluster="正常")
    made += 1

# 边界判例订单（显式）
BOUNDARY_ORDERS = [
    ("N0101", "2025-11-10 20:14", [("DB-NB02", 4), ("NF-3S", 2), ("NF-2S", 1)], "天猫旗舰店", "江苏", "ADDR-N-0101", ["大促满减-199减50"]),
    ("N0102", "2025-11-11 13:40", [("CX-AQ", 1), ("NF-3S", 2)], "自营商城", "浙江", "ADDR-N-0102", []),
    ("N0103", "2025-11-09 15:22", [("DB-NB02", 2), ("CS-MF", 2)], "自营商城", "广东", "ADDR-N-FAM1", []),
    ("N0104", "2025-11-10 10:05", [("DB-M76", 3), ("CS-GN", 2)], "天猫旗舰店", "广东", "ADDR-N-FAM1", []),
    ("N0104", "2025-11-11 19:48", [("NF-2S", 1)], "抖音店铺", "广东", "ADDR-N-FAM1", []),
    ("N0105", "2025-11-11 21:15", [("NF-3S", 3), ("CX-DM", 1)], "跨境店铺", "福建", "ADDR-TRN-01", ["品类券-50"]),
    ("N0106", "2025-11-11 12:30", [("CS-MF", 2), ("WJ-YL", 1)], "抖音店铺", "山东", "ADDR-N-0106", ["新人券-30"]),
]
for acc, dts, items, ch, rp, addr, cpn in BOUNDARY_ORDERS:
    a = ACCOUNTS[acc]
    if ch in CHANNELS_ONLINE:
        ipseg = a.get("ipseg") or fresh_ipseg(a["home_prov"])
        a["ipseg"] = ipseg
        add_order(acc, dts, items, ch, rp, addr, a["home_dev"],
                  f"{ipseg}.{80 + len(ORDERS) % 120}", a["home_prov"], ipseg,
                  pay=a["pay_pref"], coupons=cpn, note="", cluster="边界-正常")
    else:
        add_order(acc, dts, items, ch, rp, addr, "", "", "", "", pay=a["pay_pref"], coupons=cpn, cluster="边界-正常")

# 正常退款（8笔：质量退货/拍错/运费险/真实未收到货）
_norm_paid = [o for o in ORDERS if o["cluster"] == "正常" and o["status"] in ("已完成", "已发货", "已支付")]
rng.shuffle(_norm_paid)
NORMAL_REFUNDS = [
    ("退货退款-质量问题", "2025-11-11 10:00", "退货中", "已签收", "商品破损退货退款", "退货物流在途"),
    ("拍错重拍", "2025-11-11 15:30", "已退款", "未发货", "拍错重拍", "未发货取消"),
    ("运费险理赔", "2025-11-12 09:20", "已退款", "已签收", "物流破损运费险理赔", "理赔凭证齐全"),
    ("退货退款-不想要", "2025-11-12 14:00", "退货中", "已签收", "七天无理由退货", "退货物流在途"),
    ("未收到货", "2025-11-12 16:45", "审核中", "运输中", "物流显示运输中未收到", "物流轨迹正常"),
    ("退货退款-质量问题", "2025-11-13 08:30", "退货中", "已签收", "辅食封口问题退货", "退货物流在途"),
    ("拍错重拍", "2025-11-13 11:10", "已退款", "未发货", "拍错重拍", "未发货取消"),
    ("运费险理赔", "2025-11-13 13:40", "已退款", "已签收", "部分破损运费险理赔", "理赔凭证齐全"),
]
for o, (t, rt, rs, sg, rsn, pf) in zip(_norm_paid[:8], NORMAL_REFUNDS):
    add_refund(o["ono"], o["acc"], t, o["paid"] * 0.9 if "运费险" in t else o["paid"], rt, rs, sg, rsn, pf)

# ============ 十、登录与设备日志 ============
def add_log(acc, dts, op, prov, ipseg, dev, result="成功"):
    LOGS.append(dict(lid=f"LG-{len(LOGS)+1:05d}", acc=acc, dt=D(dts), dts=dts, op=op,
                     prov=prov, ipseg=ipseg, dev=dev, result=result))

# ATO 专项日志
for acc, seq in ATO_LOGIN_SEQ.items():
    m = ATO_META[acc]
    for dts, op, prov, ipseg, dev in seq:
        add_log(acc, dts, op, prov, ipseg, dev,
                "已冻结" if "找回" in op else "成功")
# 其余账号：按订单时间生成登录日志（每账号每天最多1条）
_log_seen = {}
for o in sorted(ORDERS, key=lambda x: x["dt"]):
    acc = o["acc"]
    if acc in ATO_META:
        continue
    day = o["dt"].strftime("%Y-%m-%d")
    if (acc, day) in _log_seen:
        continue
    _log_seen[(acc, day)] = 1
    if not o["dev"]:
        continue
    add_log(acc, o["dt"].strftime("%Y-%m-%d %H:%M"), "登录", o["ipprov"], o["ipseg"], o["dev"])
# C5 团伙账号补充常规登录
for acc in ["R04", "R05", "R06", "R07", "R08"]:
    a = ACCOUNTS[acc]
    add_log(acc, "2025-11-05 20:10", "登录", "江苏", "121.204.55", a["home_dev"])

# ============ 十一、聚合画像表 ============
def build_aggregations():
    dev_map = {}
    ipseg_map = {}
    addr_map = {}
    for o in ORDERS:
        if not o["dev"]:
            continue
        d = dev_map.setdefault(o["dev"], dict(first=o["dt"], last=o["dt"], accs=set(), onos=0, provs=set()))
        d["first"] = min(d["first"], o["dt"]); d["last"] = max(d["last"], o["dt"])
        d["accs"].add(o["acc"]); d["onos"] += 1
        if o["ipprov"]:
            d["provs"].add(o["ipprov"])
    for a in ACCOUNTS.values():
        if a["home_dev"]:
            d = dev_map.setdefault(a["home_dev"], dict(first=D(a["reg"] + " 00:00"), last=D(a["reg"] + " 00:00"), accs=set(), onos=0, provs=set()))
            d["accs"].add(a["id"])
            d["provs"].add(a["home_prov"])
    for o in ORDERS:
        if o["ipseg"]:
            s = ipseg_map.setdefault(o["ipseg"], dict(prov=o["ipprov"], accs=set(), onos=0))
            s["accs"].add(o["acc"]); s["onos"] += 1
    for o in ORDERS:
        if o["addr"]:
            s = addr_map.setdefault(o["addr"], dict(prov=o["recvprov"], accs=set(), onos=0))
            s["accs"].add(o["acc"]); s["onos"] += 1
    for a in ACCOUNTS.values():
        addr_map.setdefault(a["addr"], dict(prov=a["home_prov"], accs=set(), onos=0))["accs"].add(a["id"])
    return dev_map, ipseg_map, addr_map

DEV_MAP, IPSEG_MAP, ADDR_MAP = build_aggregations()

# ============ 十二、识别引擎 ============
def orders_of(accs, online_only=False):
    return [o for o in ORDERS if o["acc"] in accs and (not online_only or o["ch"] in CHANNELS_ONLINE)]

def refunds_of(accs):
    return [r for r in REFUNDS if r["acc"] in accs]

def logs_of(accs):
    return [l for l in LOGS if l["acc"] in accs]

def union_find(items_attrs):
    parent = {}
    def find(x):
        parent.setdefault(x, x)
        while parent[x] != x:
            parent[x] = parent[parent[x]]
            x = parent[x]
        return x
    def union(a, b):
        ra, rb = find(a), find(b)
        if ra != rb:
            parent[ra] = rb
    owner = {}
    for key, attrs in items_attrs:
        for at in sorted(attrs):
            if at in owner:
                union(key, owner[at])
            else:
                owner[at] = key
    comps = {}
    for key, _ in items_attrs:
        comps.setdefault(find(key), set()).add(key)
    return list(comps.values())

def acc_attrs(acc, online_only=True):
    attrs = set()
    for o in orders_of({acc}, online_only=online_only):
        if o["dev"]:
            attrs.add(("dev", o["dev"]))
        if o["addr"]:
            attrs.add(("addr", o["addr"]))
        if o["ipseg"]:
            attrs.add(("ip", o["ipseg"]))
    return attrs

ALL_PAID = sorted([o["paid"] for o in ORDERS], reverse=True)
P95_IDX = max(0, int(len(ALL_PAID) * 0.05) - 1)  # 降序列表中P95≈前5%分界
P95_AMT = ALL_PAID[P95_IDX]

def slide_max_count(times, window_h, key_fn):
    """times: sorted list of (dt, key). 返回任一 window 内不同 key 的最大数量"""
    best = 0
    n = len(times)
    for i in range(n):
        t0 = times[i][0]
        keys = set()
        j = i
        while j < n and (times[j][0] - t0).total_seconds() <= window_h * 3600:
            keys.add(times[j][1])
            j += 1
        best = max(best, len(keys))
    return best

def slide_max_accounts(times, window_days):
    """times: sorted list of (dt, acc). 返回任一 window_days 内不同账号最大数量"""
    best = 0
    n = len(times)
    for i in range(n):
        t0 = times[i][0]
        accs = set()
        j = i
        while j < n and (times[j][0] - t0).total_seconds() <= window_days * 86400:
            accs.add(times[j][1])
            j += 1
        best = max(best, len(accs))
    return best

def age_days(acc, dt):
    reg = D(ACCOUNTS[acc]["reg"] + " 00:00")
    return (dt - reg).days

DETECTIONS = []

def mk_detection(pattern, accs, orders, refunds, logs, rule_hits, stat_hits, evidence, note=""):
    amt = p2(sum(o["paid"] for o in orders))
    det = dict(id=f"DET-{len(DETECTIONS)+1:02d}", pattern=pattern, accs=sorted(accs),
               orders=orders, refunds=refunds, logs=logs,
               rule_hits=rule_hits, stat_hits=stat_hits, evidence=evidence,
               amount=amt, note=note)
    DETECTIONS.append(det)
    return det

def grade_det(det):
    R, S, E = len(det["rule_hits"]), len(det["stat_hits"]), len(det["evidence"])
    hard = any(ev.get("hard") for ev in det["evidence"])
    if R >= 3 and S >= 2 and E >= 4 and hard:
        return "高"
    if (R >= 2 and S >= 1 and E >= 3) or (R >= 3 and S >= 1 and E >= 3):
        return "中"
    return "低"

# ===== 盗刷检测：按卡指纹分组 =====
card_groups = {}
for o in ORDERS:
    if o["card"] and o["ch"] in CHANNELS_ONLINE:
        card_groups.setdefault(o["card"], []).append(o)
for card, os_ in card_groups.items():
    accs = {o["acc"] for o in os_}
    if len(accs) < 3:
        continue
    meta = CARD_META.get(card, {})
    bin_prov = meta.get("bin_prov", "广东")
    rules, stats = [], []
    # R-QB-01
    if len(accs) >= 3:
        rules.append("R-QB-01")
    # R-QB-02 新号<30天 单笔>=2000 高客单
    hi_cat = {"奶粉", "出行装备"}
    if any(age_days(o["acc"], o["dt"]) < 30 and o["paid"] >= 2000 and o["cats"] & hi_cat for o in os_):
        rules.append("R-QB-02")
    # R-QB-03 BIN省≠收货省 且收货省≥3
    recv_provs = {o["recvprov"] for o in os_}
    if any(o["recvprov"] != bin_prov for o in os_) and len(recv_provs) >= 3:
        rules.append("R-QB-03")
    # R-QB-04 验证失败/风控记录
    failed = [t for t in PAY_TXNS if t["ono"] in {o["ono"] for o in os_} and t["status"] == "失败"]
    if failed:
        rules.append("R-QB-04")
    # S-QB-01 同卡24h峰值
    tt = sorted([(o["dt"], o["ono"]) for o in os_])
    pk = slide_max_count(tt, 24, lambda x: x)
    if pk >= 3:
        stats.append("S-QB-01")
    # S-QB-02 金额>P95占比
    over = sum(1 for o in os_ if o["paid"] > P95_AMT) / len(os_)
    if over >= 0.30:
        stats.append("S-QB-02")
    # S-QB-03 设备聚集度
    devs = {o["dev"] for o in os_ if o["dev"]}
    if os_ and len(devs) / len(os_) <= 0.4:
        stats.append("S-QB-03")
    evidence = [
        {"name": "支付卡指纹多账号关联记录", "hard": True, "detail": f"卡{card[-4:]}关联{len(accs)}个账号、{len(os_)}笔订单"},
        {"name": "支付验证失败/风控重试流水", "hard": True, "detail": f"{len(failed)}笔失败/重试记录" if failed else "无"},
        {"name": "收货省份与发卡行省份不一致明细", "hard": False, "detail": f"发卡行{bin_prov}，收货省份{sorted(recv_provs)}"},
        {"name": "新注册账号清单（注册<30天）", "hard": False, "detail": f"{sum(1 for a in accs if age_days(a, min(o['dt'] for o in os_ if o['acc']==a))<30)}/{len(accs)}个账号"},
        {"name": "登录设备与IP聚集日志", "hard": False, "detail": f"设备{sorted(devs)}，IP段{sorted({o['ipseg'] for o in os_ if o['ipseg']})}"},
    ]
    mk_detection("盗刷", accs, os_, [], logs_of(accs), rules, stats, evidence,
                 note=f"卡指纹{card}（BIN{bin_prov}）")

# ===== 羊毛党检测：全量在线账号 union-find + 券门槛 =====
attr_items = [(acc, acc_attrs(acc, online_only=True)) for acc in ACCOUNTS if acc_attrs(acc, online_only=True)]
for comp in union_find(attr_items):
    if len(comp) < 4:
        continue
    os_ = orders_of(comp, online_only=True)
    if len(os_) < 6:
        continue
    multi_cpn = sum(1 for o in os_ if o["coupon_n"] >= 2) / len(os_)
    if multi_cpn < 0.5:
        continue  # 羊毛党识别以优惠券滥用为前提
    accs = comp
    rules, stats = [], []
    # 注册<14天占比（按账号最早订单时点）
    new14 = 0
    new30 = 0
    for a in accs:
        aos = orders_of({a}, True)
        if aos and age_days(a, min(o["dt"] for o in aos)) < 14:
            new14 += 1
        if aos and age_days(a, min(o["dt"] for o in aos)) < 30:
            new30 += 1
    if new14 / len(accs) >= 0.70:
        rules.append("R-YM-01")
    if multi_cpn >= 0.5:
        rules.append("R-YM-02")
    xin = sum(1 for o in os_ if "新人券" in o["coupon_desc"]) / len(os_)
    if xin >= 0.5 and new30 / len(accs) >= 0.7:
        rules.append("R-YM-03")
    avg_disc = sum(o["disc"] / o["goods"] for o in os_ if o["goods"] > 0) / len(os_)
    if avg_disc >= 0.25:
        rules.append("R-YM-04")
    addr_cnt = {}
    for o in os_:
        addr_cnt[o["addr"]] = addr_cnt.get(o["addr"], set()) | {o["acc"]}
    if max((len(v) for v in addr_cnt.values()), default=0) >= 5:
        rules.append("R-YM-05")
    # S-YM-01 同设备24h关联账号峰值
    dev_times = {}
    for o in os_:
        if o["dev"]:
            dev_times.setdefault(o["dev"], []).append((o["dt"], o["acc"]))
    pk_dev = 0
    for d, tl in dev_times.items():
        tl.sort()
        pk_dev = max(pk_dev, slide_max_accounts(tl, 1))
    if pk_dev >= 4:
        stats.append("S-YM-01")
    # S-YM-02 同IP段7天关联账号峰值
    ip_times = {}
    for o in os_:
        if o["ipseg"]:
            ip_times.setdefault(o["ipseg"], []).append((o["dt"], o["acc"]))
    pk_ip = 0
    for s, tl in ip_times.items():
        tl.sort()
        pk_ip = max(pk_ip, slide_max_accounts(tl, 7))
    if pk_ip >= 8:
        stats.append("S-YM-02")
    # S-YM-03 退款账号占比
    ref_accs = {r["acc"] for r in refunds_of(accs)}
    if ref_accs and len(ref_accs) / len(accs) > 0.30:
        stats.append("S-YM-03")
    evidence = [
        {"name": "共享设备指纹关联账号清单", "hard": False, "detail": f"{len(dev_times)}个设备关联{len(accs)}账号"},
        {"name": "共享IP段关联账号清单", "hard": False, "detail": f"{len(ip_times)}个IP段"},
        {"name": "共享收货地址簇清单", "hard": False, "detail": f"{len(addr_cnt)}个地址簇，最大簇{max((len(v) for v in addr_cnt.values()), default=0)}账号"},
        {"name": "优惠券叠加使用明细（≥2券订单）", "hard": True, "detail": f"{sum(1 for o in os_ if o['coupon_n']>=2)}/{len(os_)}笔订单叠加≥2券"},
        {"name": "批量注册时间分布与退款记录", "hard": False, "detail": f"注册{min(ACCOUNTS[a]['reg'] for a in accs)}~{max(ACCOUNTS[a]['reg'] for a in accs)}；退款账号{len(ref_accs)}个"},
    ]
    mk_detection("羊毛党", accs, os_, refunds_of(accs), logs_of(accs), rules, stats, evidence,
                 note=f"多券订单占比{multi_cpn*100:.0f}%")

# ===== 刷单检测：按收货地址簇分组（仅在线单） =====
addr_groups = {}
for o in ORDERS:
    if o["ch"] in CHANNELS_ONLINE and o["addr"]:
        addr_groups.setdefault(o["addr"], []).append(o)
for addr, os_ in addr_groups.items():
    accs = {o["acc"] for o in os_}
    if len(accs) < 8 or len(os_) < 15:
        continue
    rules, stats = [], []
    note_orders = [o for o in os_ if any(k in o["note"] for k in ["好评返现", "五星好评", "返现", "好评返"])]
    if len(note_orders) / len(os_) >= 0.30:
        rules.append("R-SD-01")
    # 72h窗口下单笔数
    tt = sorted(o["dt"] for o in os_)
    mx72 = 0
    for i, t0 in enumerate(tt):
        c = sum(1 for t in tt if 0 <= (t - t0).total_seconds() <= 72 * 3600)
        mx72 = max(mx72, c)
    if mx72 >= 15:
        rules.append("R-SD-02")
    # Top3 SKU件数占比
    from collections import Counter
    sku_cnt = Counter()
    for o in os_:
        for s, q in o["items"]:
            sku_cnt[s] += q
    total_q = sum(sku_cnt.values())
    top3 = sum(q for _, q in sku_cnt.most_common(3)) / total_q if total_q else 0
    if top3 >= 0.60:
        rules.append("R-SD-03")
    night = sum(1 for o in os_ if 0 <= o["dt"].hour < 6) / len(os_)
    if night >= 0.70:
        stats.append("S-SD-01")
    regs = [D(ACCOUNTS[a]["reg"] + " 00:00") for a in accs]
    span = (max(regs) - min(regs)).days
    if span <= 7 and len(accs) >= 20:
        stats.append("S-SD-02")
    zero_svc = sum(1 for a in accs if ACCOUNTS[a]["svc"] == 0) / len(accs)
    if zero_svc >= 0.90:
        stats.append("S-SD-03")
    evidence = [
        {"name": "订单备注返现关键词订单列表", "hard": False, "detail": f"{len(note_orders)}/{len(os_)}笔含返现类备注"},
        {"name": "凌晨时段下单时间分布", "hard": False, "detail": f"00-06点占比{night*100:.1f}%"},
        {"name": "收货地址簇聚集记录", "hard": False, "detail": f"地址簇{addr}关联{len(accs)}账号"},
        {"name": "账号注册时间聚集与零咨询画像", "hard": False, "detail": f"注册跨度{span}天，零咨询占比{zero_svc*100:.0f}%"},
    ]
    mk_detection("刷单", accs, os_, [], logs_of(accs), rules, stats, evidence,
                 note=f"地址簇{addr}，72h峰值{mx72}笔")

# ===== 账号接管检测：逐账号 =====
for acc in ACCOUNTS:
    alogs = [l for l in LOGS if l["acc"] == acc]
    a = ACCOUNTS[acc]
    hijack_logs = [l for l in alogs if l["prov"] != a["home_prov"] or (l["dev"] and l["dev"] != a["home_dev"] and l["dev"].startswith("DEV-Z"))]
    if not hijack_logs:
        continue
    hijack_dt = min(l["dt"] for l in hijack_logs)
    aos = [o for o in orders_of({acc}) if o["dt"] >= hijack_dt - timedelta(hours=6)]
    if not aos:
        continue
    rules, stats = [], []
    # R-ZH-01 异地IP+新设备
    new_devs = {l["dev"] for l in hijack_logs if l["dev"]}
    if any(l["prov"] != a["home_prov"] for l in hijack_logs) and any(d != a["home_dev"] for d in new_devs):
        rules.append("R-ZH-01")
    # R-ZH-02 改址后24h下单金额
    addr_chg = [l for l in alogs if l["op"] == "修改收货地址"]
    if addr_chg:
        t0 = min(l["dt"] for l in addr_chg)
        amt24 = sum(o["paid"] for o in aos if t0 - timedelta(hours=2) <= o["dt"] <= t0 + timedelta(hours=26))
        if amt24 >= 1500:
            rules.append("R-ZH-02")
    # R-ZH-03 改密<24h
    pwd = [l for l in alogs if l["op"] == "修改密码"]
    first_remote = min((l["dt"] for l in hijack_logs), default=None)
    if pwd and first_remote and any(0 <= (p["dt"] - first_remote).total_seconds() <= 24 * 3600 for p in pwd):
        rules.append("R-ZH-03")
    # R-ZH-04 找回/冻结工单
    if any("找回" in l["op"] or "冻结" in l["op"] for l in alogs):
        rules.append("R-ZH-04")
    # S-ZH-01 金额偏离
    first_amt = max(o["paid"] for o in aos)
    if a["hist_max"] > 0 and first_amt > a["hist_max"] * 1.2:
        stats.append("S-ZH-01")
    # S-ZH-02 异地IP省份数
    provs = {l["prov"] for l in hijack_logs if l["prov"] != a["home_prov"]}
    if len(provs) >= 2:
        stats.append("S-ZH-02")
    # S-ZH-03 新设备首现
    new_dev_first = min((l["dt"] for l in alogs if l["dev"] != a["home_dev"]), default=None)
    if new_dev_first and abs((new_dev_first - hijack_dt).days) <= 2:
        stats.append("S-ZH-03")
    evidence = [
        {"name": "异地登录IP记录（省份突变）", "hard": True, "detail": f"常用{a['home_prov']}→{sorted(provs)}"},
        {"name": "新设备指纹首次出现记录", "hard": True, "detail": f"新设备{sorted(d for d in new_devs if d != a['home_dev'])}首现{new_dev_first.strftime('%Y-%m-%d') if new_dev_first else '-'}"},
        {"name": "修改密码/收货地址操作日志", "hard": True, "detail": f"改密{len(pwd)}次、改址{len(addr_chg)}次"},
        {"name": "客服账号找回/冻结工单", "hard": True, "detail": "存在找回/冻结工单" if rules and "R-ZH-04" in rules else "无"},
        {"name": "接管后订单与历史消费基线对比", "hard": False, "detail": f"首笔{first_amt}元 vs 历史最高{a['hist_max']}元"},
    ]
    mk_detection("账号接管", {acc}, aos, [], hijack_logs, rules, stats, evidence,
                 note=f"{a['home_prov']}→{sorted(provs)}异地登录")

# ===== 恶意退款检测：union-find（地址+设备）覆盖有退款账号 =====
ref_accs = sorted({r["acc"] for r in REFUNDS})
rf_items = []
for acc in ref_accs:
    attrs = set()
    for o in orders_of({acc}):
        if o["addr"]:
            attrs.add(("addr", o["addr"]))
        if o["dev"]:
            attrs.add(("dev", o["dev"]))
    a = ACCOUNTS[acc]
    attrs.add(("addr", a["addr"]))
    if a["home_dev"]:
        attrs.add(("dev", a["home_dev"]))
    rf_items.append((acc, attrs))
rf_comps = union_find(rf_items)
for comp in rf_comps:
    if len(comp) > 12:
        continue  # 防止正常退款账号大规模误并（正常账号彼此无共享属性）
    os_ = orders_of(comp)
    rs_ = refunds_of(comp)
    if not rs_:
        continue
    rules, stats = [], []
    # R-TK-01 未收到货+已签收
    tk01 = [r for r in rs_ if "未收到货" in r["rtype"] and r["sign"] == "已签收"]
    if tk01:
        rules.append("R-TK-01")
    # R-TK-02 账号级90天退款≥3且率>40% —— 簇内任一账号命中即记
    hit02 = False
    for a in comp:
        a_hist_orders = ACCOUNTS[a]["hist_orders"] + len(orders_of({a}))
        a_ref = ACCOUNTS[a]["hist_refunds"] + len(refunds_of({a}))
        if a_ref >= 3 and a_hist_orders > 0 and a_ref / a_hist_orders > 0.40:
            hit02 = True
    if hit02:
        rules.append("R-TK-02")
    # R-TK-03 仅退款+已签收未退货
    tk03 = [r for r in rs_ if "仅退款" in r["rtype"] and r["sign"] == "已签收" and "未发货" not in r["sign"]]
    if tk03:
        rules.append("R-TK-03")
    # R-TK-04 退款后7天内同品类复购
    hit04 = False
    for r in rs_:
        ro = next((o for o in os_ if o["ono"] == r["ono"]), None)
        if not ro:
            continue
        rt = D(r["rtime"] + " 00:00") if len(r["rtime"]) == 10 else D(r["rtime"])
        for o2 in orders_of({r["acc"]}):
            if o2["dt"] > rt and (o2["dt"] - rt).days <= 7 and o2["cats"] & ro["cats"]:
                hit04 = True
    if hit04:
        rules.append("R-TK-04")
    # R-TK-05 同地址簇≥3账号未收到货+签收矛盾
    addr_accs = {}
    for r in tk01:
        ao = next((o for o in os_ if o["ono"] == r["ono"]), None)
        if ao:
            addr_accs.setdefault(ao["addr"], set()).add(r["acc"])
    if any(len(v) >= 3 for v in addr_accs.values()):
        rules.append("R-TK-05")
    # S-TK-01 未收到货占比
    wwd = [r for r in rs_ if "未收到货" in r["rtype"]]
    if rs_ and len(wwd) / len(rs_) >= 0.5:
        stats.append("S-TK-01")
    # S-TK-02 Top1理由占比
    from collections import Counter
    reason_cnt = Counter(r["rtype"] for r in rs_)
    if rs_ and reason_cnt.most_common(1)[0][1] / len(rs_) >= 0.7:
        stats.append("S-TK-02")
    # S-TK-03 签收矛盾金额占比（未收到货已签收 或 仅退款已签收未退货）
    contra = [r for r in rs_ if ("未收到货" in r["rtype"] and r["sign"] == "已签收") or
              ("仅退款" in r["rtype"] and r["sign"] == "已签收" and "未发货" not in r["sign"])]
    if rs_ and sum(r["amt"] for r in contra) / sum(r["amt"] for r in rs_) >= 0.6:
        stats.append("S-TK-03")
    if not rules and not stats:
        continue
    evidence = [
        {"name": "“未收到货”退款申请列表", "hard": True, "detail": f"{len(wwd)}笔未收到货退款" if wwd else "无"},
        {"name": "物流签收状态矛盾记录", "hard": True, "detail": f"签收=已签收但申请未收到货/仅退款{len(contra)}笔"},
        {"name": "退款频次与退款率统计（90天）", "hard": False, "detail": f"簇内退款{len(rs_)}笔，账号数{len(comp)}"},
        {"name": "退款理由聚类分布", "hard": False, "detail": str(dict(reason_cnt))},
        {"name": "退款后重复下单记录", "hard": False, "detail": "存在" if hit04 else "无"},
    ]
    mk_detection("恶意退款", comp, os_, rs_, logs_of(comp), rules, stats, evidence,
                 note=f"退款{len(rs_)}笔/{len(comp)}账号")

# ===== 置信度分级 =====
for det in DETECTIONS:
    det["confidence"] = grade_det(det)
# 命中数<3的簇不进入识别报告（仅单点信号，归观察名单）
DETECTIONS[:] = [d for d in DETECTIONS
                 if len(d["rule_hits"]) + len(d["stat_hits"]) >= 3]

# ===== 单点信号观察名单 =====
WATCH = []
detected_accs = set()
for det in DETECTIONS:
    detected_accs.update(det["accs"])
for o in ORDERS:
    if o["acc"] in detected_accs:
        continue
    if o["paid"] > P95_AMT:
        WATCH.append(dict(kind="金额离群", acc=o["acc"], ono=o["ono"],
                          detail=f"单笔实付{o['paid']}元>全渠道P95({P95_AMT}元)，但账号历史/设备/IP/地址链一致",
                          verdict="观察"))
dev_acc = {}
for o in ORDERS:
    if o["dev"] and o["ch"] in CHANNELS_ONLINE:
        dev_acc.setdefault(o["dev"], set()).add(o["acc"])
seen_dev = set()
for d, accs in dev_acc.items():
    if 2 <= len(accs) <= 3 and d not in seen_dev:
        inter = accs - detected_accs
        if len(inter) >= 2:
            WATCH.append(dict(kind="设备共用未达阈", acc="/".join(sorted(inter)),
                              detail=f"设备{d}关联{len(accs)}个账号（家庭共用），未达聚集阈值≥4",
                              verdict="观察"))
            seen_dev.add(d)

# ============ 十三、附件01 交易订单与支付明细 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单明细"
rows = [[o["ono"], o["dts"], o["acc"], o["ch"], o["item_str"], o["goods"], o["ship"],
         o["disc"], o["paid"], o["pay"], o["card"] or "-", o["dev"] or "-",
         o["ip"] or "-", o["ipprov"] or "-", o["recvprov"], o["addr"],
         o["status"], o["note"] or "-", o["aftersale"] or "-"] for o in sorted(ORDERS, key=lambda x: x["dt"])]
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n_ in notes:
            ws.cell(r, 1, n_).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

write_sheet(ws, "棉朵BloomBaby双11窗口交易订单明细（2025-10-25~11-12）",
    ["订单号", "下单时间", "账号ID", "渠道", "商品明细", "商品金额", "运费", "优惠券抵扣", "实付金额",
     "支付方式", "支付卡指纹(脱敏)", "设备指纹", "登录IP", "IP归属省份", "收货省份", "收货地址簇",
     "订单状态", "订单备注", "售后状态"], rows,
    [10, 17, 10, 11, 46, 10, 8, 11, 10, 13, 18, 13, 16, 11, 10, 14, 10, 16, 12],
    notes=["窗口=双11大促期（2025-10-25~11-12）；实付=商品金额+运费-优惠券抵扣；收货地址簇为收货地址脱敏聚类ID。"])
ws = wb.create_sheet("支付流水")
rows = [[t["tid"], t["ono"], t["acc"], t["pch"], t["card"] or "-", t["amt"], t["ccy"], t["time"], t["status"], t["note"] or "-"] for t in PAY_TXNS]
write_sheet(ws, "支付流水（成功/失败/重试全量）",
    ["流水号", "订单号", "账号ID", "支付渠道", "卡指纹(脱敏)", "金额", "币种", "流水时间", "状态", "备注"], rows,
    [11, 10, 10, 12, 18, 10, 7, 17, 8, 30])
ws = wb.create_sheet("优惠券使用明细")
rows = [[c["cid"], c["ono"], c["acc"], c["cpn"], c["face"], c["time"], c["cond"]] for c in COUPONS]
write_sheet(ws, "优惠券使用明细",
    ["券记录ID", "订单号", "账号ID", "券类型", "券面额", "使用时间", "使用门槛"], rows,
    [11, 10, 10, 20, 9, 17, 14])
ws = wb.create_sheet("退款售后记录")
rows = [[r["rid"], r["ono"], r["acc"], r["rtype"], r["amt"], r["rtime"], r["rstatus"], r["sign"], r["reason"], r["proof"] or "-"] for r in REFUNDS]
write_sheet(ws, "退款与售后记录（含物流签收状态）",
    ["退款单号", "订单号", "账号ID", "退款类型", "退款金额", "申请时间", "退款状态", "物流签收状态", "理由说明", "凭证说明"], rows,
    [10, 10, 10, 20, 10, 17, 9, 12, 30, 30])
wb.save(os.path.join(ATT, "附件01_交易订单与支付明细.xlsx"))

# ============ 十四、附件02 异常识别规则库 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "模式规则清单"
rows = [[r[0], r[1], r[2], r[3], r[4]] for r in RULE_DEFS]
write_sheet(ws, "五类异常交易模式识别规则库（规则轨）",
    ["规则编号", "模式", "轨道", "识别条件", "阈值/口径"], rows,
    [11, 10, 8, 90, 16],
    notes=["规则轨=基于业务事实的确定性判定条件；统计轨见「统计判据参数」表。"])
ws = wb.create_sheet("统计判据参数")
rows = [[s[0], s[1], s[2], s[3], s[4]] for s in STAT_DEFS]
write_sheet(ws, "统计判据库（统计轨：频率/金额/设备/IP聚集）",
    ["判据编号", "模式", "维度", "统计口径", "阈值"], rows,
    [11, 10, 8, 70, 18],
    notes=["统计判据均在交易明细上重算：频率=时间窗内笔数/账号数；金额=实付分位与偏离；设备/IP=指纹与地址段聚集度。"])
ws = wb.create_sheet("置信度分级规则")
rows = [[g[0], g[1], g[2]] for g in GRADE_RULES]
write_sheet(ws, "识别置信度分级规则", ["置信度", "分级条件", "处置口径"], rows, [10, 110, 40])
wb.save(os.path.join(ATT, "附件02_异常识别规则库.xlsx"))

# ============ 十五、附件03 账号与设备画像台账 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "账号画像"
rows = []
for a in sorted(ACCOUNTS.values(), key=lambda x: x["id"]):
    ao = orders_of({a["id"]})
    rows.append([a["id"], a["reg"], a["home_prov"], a["home_dev"], a["vip"],
                 a["hist_orders"], a["hist_refunds"], a["hist_max"], a["svc"], a["browse"],
                 a["addr"], a["pay_pref"], len(ao), a["black"], a["note"] or "-"])
write_sheet(ws, "账号画像台账（含历史行为基线）",
    ["账号ID", "注册日期", "常用登录省份", "常用设备指纹", "VIP等级", "历史90天订单数", "历史90天退款数",
     "历史最高单笔金额", "近90天客服咨询次数", "近30天浏览深度", "历史收货地址簇", "常用支付方式",
     "窗口内订单数", "黑名单标记", "备注"], rows,
    [10, 12, 11, 14, 9, 14, 13, 15, 17, 15, 14, 12, 12, 10, 24])
ws = wb.create_sheet("设备指纹台账")
rows = []
for d, m in sorted(DEV_MAP.items()):
    rows.append([d, m["first"].strftime("%Y-%m-%d %H:%M"), m["last"].strftime("%Y-%m-%d %H:%M"),
                 len(m["accs"]), m["onos"], "、".join(sorted(m["provs"])) or "-"])
write_sheet(ws, "设备指纹聚集台账（窗口内观测）",
    ["设备指纹", "首次出现", "最近出现", "关联账号数", "关联订单数", "涉及IP省份"], rows,
    [14, 18, 18, 11, 11, 20])
ws = wb.create_sheet("IP地址段台账")
rows = []
for s, m in sorted(IPSEG_MAP.items()):
    rows.append([s, m["prov"], len(m["accs"]), m["onos"]])
write_sheet(ws, "IP地址段（/24）聚集台账",
    ["IP段(/24)", "归属省份", "关联账号数", "关联订单数"], rows, [14, 11, 11, 11])
ws = wb.create_sheet("收货地址簇台账")
ADDR_TYPE = {"ADDR-TRN-01": "跨境转运仓", "ADDR-S-01": "园区代收点", "ADDR-S-02": "园区代收点",
             "ADDR-S-03": "园区代收点", "ADDR-P-01": "住宅-集中", "ADDR-P-02": "住宅-集中",
             "ADDR-R-01": "住宅-集中"}
rows = []
for ad, m in sorted(ADDR_MAP.items()):
    rows.append([ad, m["prov"], ADDR_TYPE.get(ad, "住宅"), len(m["accs"]), m["onos"]])
write_sheet(ws, "收货地址簇聚集台账",
    ["地址簇ID", "归属省份", "地址类型", "关联账号数", "关联订单数"], rows, [14, 10, 14, 11, 11])
ws = wb.create_sheet("支付工具台账")
rows = []
for c, m in sorted(CARDS.items()):
    meta = CARD_META.get(c, {})
    rows.append([c, meta.get("bin_prov", "-"), meta.get("holder", "-"),
                 len(m["accs"]), len(m["onos"]), m["first"], m["last"]])
write_sheet(ws, "支付卡指纹（脱敏）聚集台账",
    ["卡指纹(脱敏)", "发卡行BIN省份", "持卡人(脱敏)", "关联账号数", "关联订单数", "首次使用", "最近使用"], rows,
    [18, 14, 14, 11, 11, 12, 12])
ws = wb.create_sheet("登录与设备日志")
rows = [[l["lid"], l["acc"], l["dts"], l["op"], l["prov"], l["ipseg"], l["dev"], l["result"]] for l in sorted(LOGS, key=lambda x: x["dt"])]
write_sheet(ws, "登录与设备操作日志（窗口内）",
    ["日志ID", "账号ID", "时间", "操作类型", "IP归属省份", "IP段", "设备指纹", "结果"], rows,
    [10, 10, 17, 14, 11, 14, 14, 8])
wb.save(os.path.join(ATT, "附件03_账号与设备画像台账.xlsx"))

# ============ 十六、附件04 历史欺诈案例与白名单口径 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "历史欺诈案例"
rows = [
    ["H-01", "2025-08 羊毛党团伙案", "23个账号共用5个设备指纹与2个IP段，同一收货地址簇集中下单，全部叠加新人券+大促券，批量注册于5天内", "已处置：冻结账号、追回优惠、列入设备/IP黑名单"],
    ["H-02", "2025-09 盗刷案", "2张广东BIN银行卡关联6个新注册账号，24小时内18笔高客单订单，收货省份跨6省，含3DS验证失败重试", "已处置：拦截在途订单、挂失卡片、关联设备封禁"],
    ["H-03", "2025-07 刷单案", "34个新注册账号在产业园代收点集中收货，凌晨时段下单占比73%，订单备注含返现承诺，SKU集中度68%", "已处置：订单标记虚假交易、扣除平台激励、追偿物流费"],
    ["H-04", "2025-10 账号接管案", "5个老账号异地登录后立即改密改址并下单高值商品，客服找回后冻结，损失约2.3万元", "已处置：冻结订单、赔付用户、加强异地登录二次验证"],
    ["H-05", "2025-06 恶意退款案", "8个账号高频申请“未收到货”退款但物流显示已签收，团伙共用地址簇，退款理由高度雷同", "已处置：拒绝退款、限制售后权限、证据移交平台"],
]
write_sheet(ws, "历史已处置欺诈案例（模式参考，不含本窗口账号）",
    ["案例编号", "案例", "特征摘要", "处置结果"], rows, [10, 22, 80, 50])
ws = wb.create_sheet("白名单口径")
rows = [
    ["W-01", "高复购家庭大促囤货", "孕产妇/新生儿家庭双11集中囤纸尿裤奶粉，单笔可达数千元；账号注册>1年、设备/IP/地址稳定、无券叠加异常", "不判欺诈；金额离群仅作观察"],
    ["W-02", "VIP会员高客单", "VIP5会员一次性购买安全座椅+推车等高值正品，历史消费基线高", "不判欺诈；金额偏离在历史区间内"],
    ["W-03", "家庭共用设备/地址", "夫妻双方各一账号共用设备与收货地址，关联账号≤3个", "不判聚集欺诈；未达设备≥4/地址≥5阈值"],
    ["W-04", "跨境转运地址", "海外客户使用转运仓地址下单，地址簇类型=转运仓，渠道=跨境店铺", "不判欺诈；转运地址属正常履约形态"],
    ["W-05", "新客首单单券", "新注册用户首单仅使用1张新人券/品类券，金额正常", "不判羊毛党；未达≥2券叠加与聚集阈值"],
    ["W-06", "直播/门店引流订单", "直播间与门店自提订单备注含引流标识，渠道与履约一致", "不判刷单；有对应营销活动佐证"],
    ["W-07", "真实物流异常退款", "“未收到货”退款但物流轨迹为运输中/派送中，非签收矛盾", "不判恶意退款；属正常售后争议"],
    ["W-08", "退货退款-质量问题", "已签收商品因质量问题退货退款，退货物流在途", "不判恶意退款；属正常售后"],
]
write_sheet(ws, "不误判白名单口径（边界判例依据）",
    ["编号", "场景", "口径说明", "判定"], rows, [8, 26, 90, 24])
ws = wb.create_sheet("正常群体统计基线")
# 以未命中欺诈簇的订单计算基线
normal_orders = [o for o in ORDERS if o["cluster"] == "正常"]
ch_stat = {}
for o in normal_orders:
    s = ch_stat.setdefault(o["ch"], [0, 0.0, 0])
    s[0] += 1; s[1] += o["paid"]
    if o["aftersale"]:
        s[2] += 1
rows = []
for ch in CHANNELS_ALL:
    if ch in ch_stat:
        n, amt, rf = ch_stat[ch]
        rows.append([ch, n, p2(amt / n), f"{rf / n * 100:.1f}%"])
tot_n = len(normal_orders)
tot_amt = sum(o["paid"] for o in normal_orders)
paid_sorted = sorted(o["paid"] for o in normal_orders)
rows.append(["合计", tot_n, p2(tot_amt / tot_n), "-"])
write_sheet(ws, "正常群体交易基线（剔除已命中欺诈簇订单）",
    ["渠道", "订单数", "客单价(元)", "售后率"], rows, [12, 10, 14, 10],
    notes=[f"全渠道订单实付P95={P95_AMT}元；日均订单约{tot_n/19:.1f}单；峰值日11-11约{sum(1 for o in normal_orders if o['dt'].strftime('%m-%d')=='11-11')}单。"])
wb.save(os.path.join(ATT, "附件04_历史欺诈案例与白名单口径.xlsx"))

# ============ 十七、附件05 业务约束与产能口径 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "交易量级与产能"
N_ORD = len(ORDERS)
N_ACC = len(ACCOUNTS)
daily = {}
for o in ORDERS:
    d = o["dt"].strftime("%m-%d")
    daily[d] = daily.get(d, 0) + 1
peak_day = max(daily.items(), key=lambda x: x[1])
rows = [
    ["监控窗口", "2025-10-25~11-12（19天，双11大促期）", f"订单{N_ORD}笔、账号{N_ACC}个"],
    ["日均订单量", f"{N_ORD/19:.1f}笔/日", f"峰值日{peak_day[0]}={peak_day[1]}笔"],
    ["风险运营产能", "8人×人工复核50单/人/日=400单/日", "远高于识别簇规模，无需抽样"],
    ["高风险处置时限", "高置信≤2小时、中置信≤24小时、低置信观察≥72小时", "处置动作不在本任务范围"],
    ["复核产能约束", "单日新增识别簇≤20个可全量复核", f"本次识别{len(DETECTIONS)}个检测簇"],
]
write_sheet(ws, "双11期间交易量级与复核产能约束", ["项目", "口径", "实测/说明"], rows, [18, 60, 40])
ws = wb.create_sheet("证据链与时效要求")
rows = [
    ["E-01", "高置信证据链", "≥4类证据且含≥1项硬证据（支付工具异常/退款签收矛盾/账号找回工单/券叠加超规则）"],
    ["E-02", "中置信证据链", "≥3类证据，允许行为模式类间接证据"],
    ["E-03", "低置信证据链", "证据链<3类或仅统计命中，进观察名单"],
    ["E-04", "证据可追溯", "每条证据须可回溯至订单号/流水号/日志ID/退款单号"],
    ["E-05", "识别时效", "T+1日完成全量识别；T+2日前输出识别报告"],
    ["E-06", "多模式归并", "同一账号簇可命中多模式时按最高置信度归并处置，报告中并列呈现"],
]
write_sheet(ws, "证据链完整性与时效要求", ["编号", "要求", "口径"], rows, [8, 24, 100])
ws = wb.create_sheet("识别执行口径")
rows = [
    ["O-01", "双轨识别", "规则轨（确定性业务条件）+统计轨（频率/金额/设备/IP聚集）双轨并行，任一轨命中进入候选"],
    ["O-02", "候选聚类", "盗刷按支付卡指纹聚类；羊毛党/刷单按设备+地址簇+IP段连通聚类（并以≥2券订单占比≥50%为羊毛党前提）；账号接管按账号逐案；恶意退款按地址簇+设备连通聚类"],
    ["O-03", "统计基线", "金额离群以全渠道订单实付P95为界；频率窗口24h（支付/设备）与7天（IP段）；金额偏离以账号历史最高单笔×1.2为界"],
    ["O-04", "线下豁免", "线下门店订单不参与在线设备/IP/地址聚集判据"],
    ["O-05", "观察名单", "未达中置信但存在单点异常信号的账号/订单列入观察，不处置"],
]
write_sheet(ws, "识别执行口径", ["编号", "口径", "说明"], rows, [8, 16, 110])
wb.save(os.path.join(ATT, "附件05_业务约束与产能口径.xlsx"))

# ============ 十八、交付物：识别报告 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "识别概览"
conf_cnt = {}
for d in DETECTIONS:
    conf_cnt[d["confidence"]] = conf_cnt.get(d["confidence"], 0) + 1
pat_stat = {}
for d in DETECTIONS:
    p = pat_stat.setdefault(d["pattern"], {"n": 0, "orders": 0, "amt": 0.0, "accs": set()})
    p["n"] += 1; p["orders"] += len(d["orders"]); p["amt"] += d["amount"]; p["accs"].update(d["accs"])
rows = [
    ["监控窗口", "2025-10-25~2025-11-12（双11大促期）", "快照时点2025-11-13"],
    ["订单总量", f"{len(ORDERS)}笔", f"账号{len(ACCOUNTS)}个，实付合计{p2(sum(o['paid'] for o in ORDERS)):,.0f}元"],
    ["识别检测簇", f"{len(DETECTIONS)}个", f"高置信{conf_cnt.get('高',0)}/中置信{conf_cnt.get('中',0)}/低置信{conf_cnt.get('低',0)}"],
    ["命中模式", "盗刷/羊毛党/刷单/账号接管/恶意退款 五类", "规则+统计双轨"],
    ["观察名单", f"{len(WATCH)}项", "金额离群/设备共用未达阈等单点信号"],
    ["总体结论", "双11窗口识别出5类异常交易模式共%d个检测簇，涉订单%d笔、金额%.0f元；高置信%d簇建议直接复核处置，中置信%d簇补充证据定级" % (
        len(DETECTIONS), sum(len(d["orders"]) for d in DETECTIONS), sum(d["amount"] for d in DETECTIONS),
        conf_cnt.get("高", 0), conf_cnt.get("中", 0)), "证据链见「证据链组装」表"],
]
write_sheet(ws, "棉朵BloomBaby双11异常交易模式识别报告——识别概览",
    ["项目", "结果", "口径/说明"], rows, [16, 70, 50])
ws = wb.create_sheet("五类模式命中汇总")
rows = []
for pat in ["盗刷", "羊毛党", "刷单", "账号接管", "恶意退款"]:
    ds = [d for d in DETECTIONS if d["pattern"] == pat]
    if not ds:
        continue
    rows.append([pat, len(ds), sum(len(d["orders"]) for d in ds),
                 len(set(a for d in ds for a in d["accs"])),
                 p2(sum(d["amount"] for d in ds)),
                 sum(1 for d in ds if d["confidence"] == "高"),
                 sum(1 for d in ds if d["confidence"] == "中"),
                 sum(1 for d in ds if d["confidence"] == "低"),
                 "、".join(sorted({r for d in ds for r in d["rule_hits"]})),
                 "、".join(sorted({s for d in ds for s in d["stat_hits"]}))])
write_sheet(ws, "五类模式命中汇总",
    ["模式", "检测簇数", "涉及订单数", "涉及账号数", "涉及金额(元)", "高置信", "中置信", "低置信", "命中规则", "命中统计判据"], rows,
    [10, 10, 10, 10, 14, 9, 9, 9, 40, 40])
ws = wb.create_sheet("命中簇明细")
_CONF_RANK = {"高": 0, "中": 1, "低": 2}
_sorted_dets = sorted(DETECTIONS, key=lambda d: (_CONF_RANK[d["confidence"]], d["pattern"], d["id"]))
rows = []
for d in _sorted_dets:
    rows.append([d["id"], d["pattern"], d["confidence"], len(d["accs"]), len(d["orders"]), d["amount"],
                 "、".join(d["accs"][:8]) + ("…" if len(d["accs"]) > 8 else ""),
                 "、".join(d["rule_hits"]), "、".join(d["stat_hits"]), d["note"]])
write_sheet(ws, "命中簇明细（按置信度排序）",
    ["检测编号", "模式", "置信度", "账号数", "订单数", "金额(元)", "关联账号", "命中规则", "命中统计判据", "备注"], rows,
    [9, 10, 9, 8, 8, 12, 30, 30, 30, 30])
ws = wb.create_sheet("证据链组装")
rows = []
for d in DETECTIONS:
    for ev in d["evidence"]:
        rows.append([d["id"], d["pattern"], d["confidence"], ev["name"],
                     "硬证据" if ev["hard"] else "间接证据", ev["detail"]])
write_sheet(ws, "证据链组装（每簇证据项）",
    ["检测编号", "模式", "置信度", "证据项", "证据类型", "证据内容"], rows,
    [9, 10, 9, 40, 10, 70])
ws = wb.create_sheet("统计判据执行记录")
rows = []
# 逐簇记录统计判据的计算值
for d in DETECTIONS:
    pat = d["pattern"]
    os_ = d["orders"]
    for sid, sp, dim, metric, thr in STAT_DEFS:
        if sp != pat:
            continue
        val = "-"
        hit = sid in d["stat_hits"]
        if sid == "S-QB-01":
            tt = sorted([(o["dt"], o["ono"]) for o in os_])
            val = slide_max_count(tt, 24, lambda x: x)
        elif sid == "S-QB-02":
            val = f"{sum(1 for o in os_ if o['paid']>P95_AMT)}/{len(os_)}={sum(1 for o in os_ if o['paid']>P95_AMT)/len(os_)*100:.0f}%"
        elif sid == "S-QB-03":
            val = f"{len({o['dev'] for o in os_ if o['dev']})}/{len(os_)}={len({o['dev'] for o in os_ if o['dev']})/len(os_):.2f}"
        elif sid == "S-YM-01":
            dev_times = {}
            for o in os_:
                if o["dev"]:
                    dev_times.setdefault(o["dev"], []).append((o["dt"], o["acc"]))
            val = max((slide_max_accounts(sorted(tl), 1) for tl in dev_times.values()), default=0)
        elif sid == "S-YM-02":
            ip_times = {}
            for o in os_:
                if o["ipseg"]:
                    ip_times.setdefault(o["ipseg"], []).append((o["dt"], o["acc"]))
            val = max((slide_max_accounts(sorted(tl), 7) for tl in ip_times.values()), default=0)
        elif sid == "S-YM-03":
            ra = {r["acc"] for r in d["refunds"]}
            val = f"{len(ra)}/{len(d['accs'])}={len(ra)/len(d['accs'])*100:.0f}%" if d["accs"] else "-"
        elif sid == "S-SD-01":
            val = f"{sum(1 for o in os_ if 0<=o['dt'].hour<6)}/{len(os_)}={sum(1 for o in os_ if 0<=o['dt'].hour<6)/len(os_)*100:.1f}%"
        elif sid == "S-SD-02":
            regs = [D(ACCOUNTS[a]["reg"] + " 00:00") for a in d["accs"]]
            val = f"{(max(regs)-min(regs)).days}天/{len(d['accs'])}账号"
        elif sid == "S-SD-03":
            val = f"{sum(1 for a in d['accs'] if ACCOUNTS[a]['svc']==0)}/{len(d['accs'])}={sum(1 for a in d['accs'] if ACCOUNTS[a]['svc']==0)/len(d['accs'])*100:.0f}%"
        elif sid == "S-ZH-01":
            hm = max((ACCOUNTS[a]["hist_max"] for a in d["accs"]), default=0)
            fa = max((o["paid"] for o in os_), default=0)
            val = f"{fa}/{hm}={fa/hm:.2f}倍" if hm else "-"
        elif sid == "S-ZH-02":
            val = len({l["prov"] for l in d["logs"] if l["prov"] != ACCOUNTS[d["accs"][0]]["home_prov"]}) if d["accs"] else "-"
        elif sid == "S-ZH-03":
            val = "窗口内首现" if d["stat_hits"] else "-"
        elif sid == "S-TK-01":
            rs_ = d["refunds"]
            val = f"{sum(1 for r in rs_ if '未收到货' in r['rtype'])}/{len(rs_)}={sum(1 for r in rs_ if '未收到货' in r['rtype'])/len(rs_)*100:.0f}%" if rs_ else "-"
        elif sid == "S-TK-02":
            from collections import Counter
            rc = Counter(r["rtype"] for r in d["refunds"])
            val = f"{rc.most_common(1)[0][1]}/{len(d['refunds'])}={rc.most_common(1)[0][1]/len(d['refunds'])*100:.0f}%" if d["refunds"] else "-"
        elif sid == "S-TK-03":
            rs_ = d["refunds"]
            contra = [r for r in rs_ if ("未收到货" in r["rtype"] and r["sign"] == "已签收") or ("仅退款" in r["rtype"] and r["sign"] == "已签收" and "未发货" not in r["sign"])]
            val = f"{p2(sum(r['amt'] for r in contra))}/{p2(sum(r['amt'] for r in rs_))}={sum(r['amt'] for r in contra)/sum(r['amt'] for r in rs_)*100:.0f}%" if rs_ else "-"
        rows.append([d["id"], pat, sid, dim, metric, thr, val, "命中" if hit else "未命中"])
write_sheet(ws, "统计判据执行记录（逐簇计算值 vs 阈值）",
    ["检测编号", "模式", "判据", "维度", "统计口径", "阈值", "计算值", "结果"], rows,
    [9, 10, 9, 8, 50, 16, 24, 8])
ws = wb.create_sheet("边界判例与观察名单")
def _paid_of(acc):
    return p2(sum(o["paid"] for o in orders_of({acc})))
rows = [
    ["B-01", "N0101 孕产妇家庭囤货", "11-10单笔实付%.0f元（纸尿裤4箱+奶粉3罐），注册>1年、设备/IP/地址稳定、仅1张大促券" % _paid_of("N0101"), "金额离群→观察，不判欺诈"],
    ["B-02", "N0102 VIP会员高客单", "11-11购买安全座椅+奶粉实付%.0f元，VIP5历史96单、客单基线高" % _paid_of("N0102"), "金额偏离在历史区间→不判欺诈"],
    ["B-03", "N0103/N0104 家庭共用", "夫妻两账号共用设备DEV-N-FAM1与地址簇ADDR-N-FAM1，各1-2单", "设备关联2账号<4、地址2账号<5→不判聚集欺诈"],
    ["B-04", "N0105 跨境转运", "跨境店铺订单收货地址=转运仓ADDR-TRN-01，属正常履约形态", "白名单W-04→不判欺诈"],
    ["B-05", "N0106 新客首单单券", "11-08注册新客首单仅用1张新人券30元，金额%.0f元正常" % _paid_of("N0106"), "未达≥2券叠加与聚集阈值→不判羊毛党"],
]
for w in WATCH:
    rows.append(["W-%02d" % (len(rows)), w["kind"], w["detail"], w["verdict"]])
write_sheet(ws, "边界判例与观察名单（口径把控）",
    ["编号", "对象", "说明", "结论"], rows, [8, 24, 90, 30])
ws = wb.create_sheet("复算索引")
rows = [
    ["订单总量", "attachments01订单明细行数", len(ORDERS)],
    ["账号总数", "attachments03账号画像行数", len(ACCOUNTS)],
    ["实付合计", "Σ订单实付金额", p2(sum(o["paid"] for o in ORDERS))],
    ["实付P95", "全渠道订单实付第95百分位", P95_AMT],
    ["检测簇数", "五类模式union-find/规则评估结果", len(DETECTIONS)],
    ["高/中/低置信", "规则≥3+统计≥2+证据≥4+硬证据→高；规则≥2+统计≥1+证据≥3→中；其余→低", f"高{conf_cnt.get('高',0)}/中{conf_cnt.get('中',0)}/低{conf_cnt.get('低',0)}"],
    ["盗刷簇订单数", "CARD-4402-8891/7734关联订单", sum(len(d["orders"]) for d in DETECTIONS if d["pattern"] == "盗刷")],
    ["羊毛党簇订单数", "券叠加聚集簇订单", sum(len(d["orders"]) for d in DETECTIONS if d["pattern"] == "羊毛党")],
    ["刷单簇订单数", "ADDR-S-*聚集簇订单", sum(len(d["orders"]) for d in DETECTIONS if d["pattern"] == "刷单")],
    ["接管订单数", "ATO账号接管窗口订单", sum(len(d["orders"]) for d in DETECTIONS if d["pattern"] == "账号接管")],
    ["退款记录数", "attachments01退款售后记录行数", len(REFUNDS)],
]
write_sheet(ws, "关键数字复算索引", ["数字", "公式/来源", "结果"], rows, [18, 70, 20])
wb.save(os.path.join(DEL, "棉朵BloomBaby双11异常交易模式识别报告.xlsx"))

# ============ 十九、stats.json ============
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby 双11异常交易模式识别：盗刷/羊毛党/刷单/账号接管/恶意退款五类模式，规则+统计双轨，证据链+置信度分级",
    "window": {"start": "2025-10-25", "end": "2025-11-12", "snapshot": "2025-11-13 10:00", "days": 19},
    "totals": {
        "accounts": len(ACCOUNTS), "orders": len(ORDERS),
        "paid_sum": p2(sum(o["paid"] for o in ORDERS)),
        "paid_p95": P95_AMT, "refunds": len(REFUNDS), "pay_txns": len(PAY_TXNS),
        "peak_day": peak_day,
    },
    "detections": [{
        "id": d["id"], "pattern": d["pattern"], "confidence": d["confidence"],
        "accounts": d["accs"], "n_orders": len(d["orders"]), "amount": d["amount"],
        "rule_hits": d["rule_hits"], "stat_hits": d["stat_hits"],
        "evidence": [{"name": e["name"], "hard": e["hard"], "detail": e["detail"]} for e in d["evidence"]],
        "note": d["note"],
    } for d in DETECTIONS],
    "confidence_counts": conf_cnt,
    "pattern_summary": {p: {"detections": pat_stat[p]["n"], "orders": pat_stat[p]["orders"],
                            "accounts": len(pat_stat[p]["accs"]), "amount": p2(pat_stat[p]["amt"])}
                        for p in pat_stat},
    "watchlist": WATCH,
    "rules": {"rule_defs": RULE_DEFS, "stat_defs": STAT_DEFS, "grade_rules": GRADE_RULES},
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: accounts={len(ACCOUNTS)} orders={len(ORDERS)} paid={p2(sum(o['paid'] for o in ORDERS)):,.0f} "
      f"p95={P95_AMT} refunds={len(REFUNDS)} txns={len(PAY_TXNS)} logs={len(LOGS)}")
print(f"detections={len(DETECTIONS)} conf={conf_cnt} watch={len(WATCH)}")
for d in DETECTIONS:
    print(f"  {d['id']} {d['pattern']} {d['confidence']} acc={len(d['accs'])} ord={len(d['orders'])} "
          f"amt={d['amount']:,.0f} R={d['rule_hits']} S={d['stat_hits']} E={len(d['evidence'])}")
for p in pat_stat:
    print(f"  pattern {p}: {pat_stat[p]}")
