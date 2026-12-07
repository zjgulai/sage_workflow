#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务7709037425338978084：客户报手机号/昵称查单，多订单歧义消歧与客户标识交叉验证。"""
import json
import os
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from datetime import datetime, timedelta

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

TID = "7709037425338978084"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)
BATCH_DATE = "2026-11-27"

# ---------- 基础主数据 ----------
# sku, 商品名, 类目, 规格, 单价, 别名（|分隔；含泛词与精确规格词）
SKUS = [
    ("DB-NB", "棉朵日用纸尿裤NB码", "纸尿裤", "NB码", 109.0, "纸尿裤|尿不湿|NB码纸尿裤|NB纸尿裤|新生儿纸尿裤"),
    ("DB-S", "棉朵日用纸尿裤S码", "纸尿裤", "S码", 109.0, "纸尿裤|尿不湿|S码纸尿裤|S纸尿裤"),
    ("DB-M", "棉朵日用纸尿裤M码", "纸尿裤", "M码", 109.0, "纸尿裤|尿不湿|M码纸尿裤|M纸尿裤"),
    ("DB-L", "棉朵日用纸尿裤L码", "纸尿裤", "L码", 119.0, "纸尿裤|尿不湿|L码纸尿裤|纸尿裤L码|L纸尿裤|L码尿不湿"),
    ("DB-XL", "棉朵日用纸尿裤XL码", "纸尿裤", "XL码", 129.0, "纸尿裤|尿不湿|XL码纸尿裤|纸尿裤XL码|XL纸尿裤|XL码尿不湿"),
    ("PL-L", "棉朵拉拉裤L码", "拉拉裤", "L码", 129.0, "拉拉裤|L码拉拉裤|拉拉裤L码"),
    ("PL-XL", "棉朵拉拉裤XL码", "拉拉裤", "XL码", 139.0, "拉拉裤|XL码拉拉裤|拉拉裤XL码"),
    ("IF-1", "棉朵婴儿配方奶粉1段", "奶粉", "1段", 309.0, "奶粉|婴儿奶粉|1段奶粉|一段奶粉|配方奶粉1段"),
    ("IF-2", "棉朵较大婴儿配方奶粉2段", "奶粉", "2段", 319.0, "奶粉|婴儿奶粉|2段奶粉|二段奶粉|配方奶粉2段"),
    ("IF-3", "棉朵幼儿配方奶粉3段", "奶粉", "3段", 298.0, "奶粉|幼儿奶粉|3段奶粉|三段奶粉|配方奶粉3段"),
    ("IF-4", "棉朵儿童配方奶粉4段", "奶粉", "4段", 288.0, "奶粉|儿童奶粉|4段奶粉|四段奶粉|配方奶粉4段"),
    ("GF-3", "棉朵跨境羊奶粉3段", "跨境奶粉", "3段", 398.0, "羊奶粉|跨境羊奶粉|3段羊奶粉|三段羊奶粉"),
    ("FD-AP", "棉朵苹果泥", "辅食", "苹果味90g", 16.9, "果泥|苹果泥|苹果果泥|苹果味果泥"),
    ("FD-BN", "棉朵香蕉泥", "辅食", "香蕉味90g", 16.9, "果泥|香蕉泥|香蕉果泥|香蕉味果泥"),
    ("FD-RICE", "棉朵原味米粉", "辅食", "原味225g", 59.0, "米粉|原味米粉|婴儿米粉"),
    ("FW-80", "棉朵婴儿湿巾80抽", "消耗品", "80抽", 11.5, "湿巾|婴儿湿巾|80抽湿巾"),
    ("BS-300", "棉朵二类婴儿洗发沐浴二合一", "洗护", "300ml", 79.0, "洗发沐浴|洗护|沐浴露|洗发沐浴二合一"),
    ("CM-50", "棉朵婴儿护臀膏", "洗护", "50ml", 69.0, "护臀膏|屁屁膏|护臀霜"),
    ("FC-30", "棉朵婴儿保湿面霜", "洗护", "30g", 129.0, "面霜|婴儿面霜|保湿面霜"),
    ("BF-150", "棉朵防胀气奶瓶150ml", "喂养", "150ml", 89.0, "奶瓶|防胀气奶瓶|150ml奶瓶"),
    ("TK-100", "棉朵早教积木100pcs", "玩具", "100pcs", 129.0, "积木|早教积木|100粒积木"),
    ("TR-60", "棉朵摇铃牙胶套装", "玩具", "6件套", 49.0, "摇铃|牙胶|摇铃牙胶套装"),
    ("BB-1000", "棉朵轻便婴儿车", "出行", "折叠款", 699.0, "婴儿车|推车|轻便婴儿车|折叠婴儿车"),
    ("CS-200", "棉朵提篮式安全座椅", "出行", "0-15个月", 1299.0, "安全座椅|提篮式安全座椅|汽车安全座椅"),
]
SKU = {x[0]: {"name": x[1], "cat": x[2], "spec": x[3], "price": x[4], "aliases": x[5].split("|")} for x in SKUS}

# customer_id, 手机号, VIP等级, 昵称（|）, 收货人/别名（|）
CUSTOMERS = [
    ("C001", "13800138001", 3, "悦悦妈|小悦", "林悦"),
    ("C002", "13900139002", 1, "晨晨妈", "陈晨"),
    ("C003", "13700137003", 2, "一鸣妈妈", "赵一鸣"),
    ("C004", "13600136004", 1, "小雨滴", "周雨"),
    ("C005", "13500135005", 2, "珊珊妈", "王珊"),
    ("C006", "13400134006", 1, "敏敏", "刘敏"),
    ("C007", "13300133007", 0, "倩倩", "孙倩"),
    ("C008", "13200132008", 1, "迪迪", "吴迪"),
    ("C009", "13100131009", 2, "好好妈妈", "郑好"),
    ("C010", "13000130010", 1, "丽丽", "马丽"),
    ("C011", "13811111111", 1, "朵朵妈", "张宁"),
    ("C012", "13822222222", 2, "朵朵妈", "李娜"),
    ("C013", "13833333333", 0, "静静", "何静"),
    ("C014", "13844444444", 1, "欣欣妈", "唐欣"),
    ("C015", "13855555555", 1, "洁洁", "冯洁"),
    ("C016", "13866666666", 0, "琳琳", "朱琳"),
    ("C017", "13877777777", 2, "翔爸", "高翔|高翔爸爸"),
    ("C018", "13888888888", 1, "丹丹", "罗丹"),
    ("C019", "13899999999", 2, "诺诺", "许诺"),
    ("C020", "13777777777", 0, "佳佳", "沈佳"),
]
CUST = {}
for cid, phone, vip, nicks, recips in CUSTOMERS:
    CUST[cid] = {"phone": phone, "vip": vip, "nicknames": nicks.split("|"), "recipients": recips.split("|")}

# key, customer, date, serial, status, platform, lines, recipient, order_type
ORDER_DEFS = [
    ("O01", "C001", "2026-11-26", 1001, "待发货", "天猫", "DB-Lx2", "林悦", "国内"),
    ("O02", "C001", "2026-11-20", 1001, "已发货", "京东", "IF-2x1", "林悦", "国内"),
    ("O03", "C001", "2026-11-12", 1001, "已签收", "小程序", "BS-300x1", "林悦", "国内"),
    ("O04", "C002", "2026-11-25", 1001, "已发货", "天猫", "DB-Lx2", "陈晨", "国内"),
    ("O05", "C002", "2026-11-23", 1001, "待发货", "抖音", "DB-XLx2", "陈晨", "国内"),
    ("O06", "C002", "2026-11-03", 1001, "已签收", "小程序", "FW-80x6", "陈晨", "国内"),
    ("O07", "C003", "2026-11-24", 1001, "已发货", "京东", "IF-3x2", "赵一鸣", "国内"),
    ("O08", "C003", "2026-11-10", 1001, "已签收", "京东", "IF-3x2", "赵一鸣", "国内"),
    ("O09", "C003", "2026-10-29", 1001, "已签收", "天猫", "TK-100x1", "赵一鸣", "国内"),
    ("O10", "C004", "2026-11-26", 1002, "待发货", "小程序", "FD-APx4", "周雨", "国内"),
    ("O11", "C004", "2026-11-18", 1001, "已签收", "天猫", "TR-60x1", "周雨", "国内"),
    ("O12", "C005", "2026-11-22", 1001, "已发货", "京东", "BB-1000x1", "王珊", "国内"),
    ("O13", "C005", "2026-11-21", 1001, "已签收", "天猫", "DB-Mx1", "王珊", "国内"),
    ("O14", "C006", "2026-11-26", 1003, "待发货", "抖音", "IF-1x1", "刘敏", "国内"),
    ("O15", "C006", "2026-11-19", 1001, "已发货", "小程序", "FW-80x3+CM-50x1", "刘敏", "国内"),
    ("O16", "C007", "2026-11-25", 1002, "已发货", "天猫", "FC-30x1", "孙倩", "国内"),
    ("O17", "C007", "2026-11-02", 1001, "已签收", "京东", "FD-BNx3", "孙倩", "国内"),
    ("O18", "C008", "2026-11-24", 1002, "待发货", "抖音", "DB-Lx1", "吴迪", "国内"),
    ("O19", "C008", "2026-11-15", 1001, "已发货", "天猫", "DB-Lx1", "吴迪", "国内"),
    ("O20", "C008", "2026-11-01", 1001, "已签收", "小程序", "DB-Mx1", "吴迪", "国内"),
    ("O21", "C009", "2026-11-23", 1001, "清关中", "跨境小程序", "GF-3x1", "郑好", "跨境"),
    ("O22", "C009", "2026-11-21", 1002, "已发货", "京东", "CS-200x1", "郑好", "国内"),
    ("O23", "C010", "2026-11-26", 1004, "待发货", "天猫", "DB-XLx1", "马丽", "国内"),
    ("O24", "C010", "2026-11-24", 1003, "已发货", "抖音", "BF-150x2+FW-80x1", "马丽", "国内"),
    ("O25", "C011", "2026-11-25", 1003, "已发货", "京东", "DB-Lx1", "张宁", "国内"),
    ("O26", "C011", "2026-11-16", 1001, "已签收", "天猫", "IF-2x1", "张宁", "国内"),
    ("O27", "C012", "2026-11-26", 1005, "待发货", "小程序", "FD-APx2+FD-BNx2", "李娜", "国内"),
    ("O28", "C012", "2026-11-18", 1002, "已发货", "京东", "DB-XLx1", "李娜", "国内"),
    ("O29", "C013", "2026-11-22", 1002, "已发货", "天猫", "PL-Lx1", "何静", "国内"),
    ("O30", "C014", "2026-11-26", 1006, "待发货", "抖音", "IF-4x1", "唐欣", "国内"),
    ("O31", "C014", "2026-11-13", 1001, "退款中", "京东", "TK-100x1", "唐欣", "国内"),
    ("O32", "C015", "2026-11-24", 1004, "已发货", "天猫", "FD-RICEx2", "冯洁", "国内"),
    ("O33", "C015", "2026-11-10", 1002, "已签收", "小程序", "IF-1x1", "冯洁", "国内"),
    ("O34", "C016", "2026-11-23", 1002, "待付款", "京东", "FC-30x1", "朱琳", "国内"),
    ("O35", "C016", "2026-11-11", 1001, "交易关闭", "天猫", "FW-80x2", "朱琳", "国内"),
    ("O36", "C017", "2026-11-21", 1003, "已发货", "京东", "BB-1000x1", "高翔", "国内"),
    ("O37", "C017", "2026-11-03", 1002, "已签收", "天猫", "DB-XLx1", "高翔", "国内"),
    ("O38", "C018", "2026-11-26", 1007, "待发货", "抖音", "PL-XLx1", "罗丹", "国内"),
    ("O39", "C018", "2026-11-20", 1002, "已发货", "小程序", "FD-BNx2", "罗丹", "国内"),
    ("O40", "C019", "2026-11-25", 1004, "部分退款", "天猫", "IF-3x1", "许诺", "国内"),
    ("O41", "C019", "2026-11-05", 1001, "已签收", "京东", "FD-RICEx1", "许诺", "国内"),
    ("O42", "C020", "2026-11-24", 1005, "已发货", "天猫", "BS-300x1+FC-30x1", "沈佳", "国内"),
    ("O43", "C020", "2026-11-20", 1003, "待发货", "小程序", "DB-Sx1", "沈佳", "国内"),
]

def make_oid(day, seq):
    return "2026" + day[5:7] + day[8:10] + f"{seq:06d}"

def parse_lines(text):
    out = []
    for part in text.split("+"):
        sku, qty = part.split("x")
        price = SKU[sku]["price"]
        out.append({"sku_id": sku, "qty": int(qty), "unit_price": price, "line_amount": round(price * int(qty), 2)})
    return out

ORDERS = []
for key, cid, day, seq, status, platform, lines_text, recipient, otype in ORDER_DEFS:
    lines = parse_lines(lines_text)
    amount = round(sum(x["line_amount"] for x in lines), 2)
    ORDERS.append({
        "order_key": key, "order_no": make_oid(day, int(key[1:])), "customer_id": cid, "created_date": day,
        "created_at": day + " " + f"{9 + seq % 9:02d}:{seq % 60:02d}:00", "status": status,
        "platform": platform, "lines": lines, "recipient": recipient, "receiver_phone": CUST[cid]["phone"],
        "amount": amount, "order_type": otype, "warehouse": "杭州保税仓" if otype == "跨境" else "杭州中心仓",
    })
ORDER_BY_KEY = {o["order_key"]: o for o in ORDERS}
ORDER_BY_NO = {o["order_no"]: o for o in ORDERS}
ORDERS_BY_CUST = defaultdict(list)
for o in ORDERS:
    ORDERS_BY_CUST[o["customer_id"]].append(o)
for rows in ORDERS_BY_CUST.values():
    rows.sort(key=lambda x: (x["created_date"], x["order_no"]), reverse=True)

STATUS_WORDING = {
    "待付款": "订单待付款：尚未完成支付，请在支付有效期内完成付款。",
    "待发货": "订单已付款待发货：仓库正在备货，暂未有物流揽收记录。",
    "已发货": "订单已发货：物流已揽收或运输中，以最新物流节点为准。",
    "已签收": "订单已签收：物流显示签收，如有异议需核验签收凭证。",
    "交易关闭": "交易关闭：订单未完成或已取消，不产生履约。",
    "退款中": "退款处理中：售后审核或退款流程未完成，以售后单节点为准。",
    "部分退款": "部分退款完成：订单部分商品或金额已退款，其余履约状态以订单详情为准。",
    "清关中": "跨境清关中：包裹处于海关查验或清关环节，时效受口岸作业影响。",
}

# ---------- 归一化与索引 ----------
def nfkc(s):
    return unicodedata.normalize("NFKC", s or "").strip()

def norm_token(s):
    return re.sub(r"[\s\-_/·,，。:：;；()（）\[\]{}]+", "", nfkc(s)).lower()

def norm_order_steps(raw):
    step1 = nfkc(raw).upper()
    step2 = re.sub(r"[^0-9A-Z]", "", step1)
    step3 = step2.replace("O", "0")
    return step1, step2, step3

def norm_phone(raw):
    digits = re.sub(r"\D", "", nfkc(raw))
    if len(digits) == 13 and digits.startswith("86"):
        digits = digits[2:]
    return digits

def fullwidth_digits(s):
    return "".join(chr(ord(c) + 0xFEE0) if c.isdigit() else c for c in s)

def spaced_order(s):
    return " ".join(s[i:i + 4] for i in range(0, len(s), 4))

def confuse_o(s):
    return s.replace("0", "O")

def wrong_last_digit(s):
    return s[:-1] + str((int(s[-1]) + 1) % 10)

def mask_phone(p):
    return p[:3] + "****" + p[-4:] if len(p) == 11 else p

PHONE_IDX = defaultdict(list)
PHONE4_IDX = defaultdict(list)
NICK_IDX = defaultdict(list)
RECIP_IDX = defaultdict(list)
for cid, c in CUST.items():
    PHONE_IDX[c["phone"]].append(cid)
    PHONE4_IDX[c["phone"][-4:]].append(cid)
    for n in c["nicknames"]:
        NICK_IDX[norm_token(n)].append(cid)
    for r in c["recipients"]:
        RECIP_IDX[norm_token(r)].append(cid)

def hit(idx, key):
    return sorted(idx.get(key, []))

def sku_match(keyword):
    q = norm_token(keyword)
    scored = []
    for sku, meta in SKU.items():
        best = 0
        best_alias = ""
        for alias in meta["aliases"]:
            a = norm_token(alias)
            score = 0
            if q and q == a:
                score = 100 + len(a)
            elif q and a and a in q:
                score = 60 + len(a)
            elif q and a and q in a:
                score = 30 + len(q)
            if score > best:
                best, best_alias = score, alias
        if best:
            scored.append((sku, best, best_alias))
    if not scored:
        return [], ""
    top = max(x[1] for x in scored)
    winners = [x for x in scored if x[1] == top]
    return sorted(x[0] for x in winners), "/".join(sorted(x[2] for x in winners))

# ---------- 咨询批次 ----------
def cp(cid):
    return CUST[cid]["phone"]

def cn(cid):
    return CUST[cid]["nicknames"][0]

def cr(cid):
    return CUST[cid]["recipients"][0]

fw_o07 = fullwidth_digits(ORDER_BY_KEY["O07"]["order_no"])
sp_o11 = spaced_order(ORDER_BY_KEY["O11"]["order_no"])
oo_o18 = confuse_o(ORDER_BY_KEY["O18"]["order_no"])
bad_o23 = wrong_last_digit(ORDER_BY_KEY["O23"]["order_no"])
QSRC = [
    ("Q01", "天猫", "我手机号13800138001，昵称悦悦妈，帮我查L码纸尿裤订单。", cp("C001"), cn("C001"), "", "", "L码纸尿裤"),
    ("Q02", "京东", "手机13800138001，收货人林悦，查一下2段奶粉有没有发货。", cp("C001"), "", cr("C001"), "", "2段奶粉"),
    ("Q03", "抖音", "我是晨晨妈，手机13900139002，查纸尿裤订单。", cp("C002"), cn("C002"), "", "", "纸尿裤"),
    ("Q04", "天猫", "晨晨妈，手机13900139002，只看XL码纸尿裤。", cp("C002"), cn("C002"), "", "", "XL码纸尿裤"),
    ("Q05", "京东", "手机13700137003，收货人赵一鸣，三段奶粉到哪了？", cp("C003"), "", cr("C003"), "", "三段奶粉"),
    ("Q06", "小程序", f"手机13700137003，一鸣妈妈，订单号{fw_o07}请查状态。", cp("C003"), cn("C003"), "", fw_o07, ""),
    ("Q07", "天猫", "周雨手机13600136004，小雨滴，苹果泥订单帮我看下。", cp("C004"), cn("C004"), "", "", "苹果泥"),
    ("Q08", "京东", f"手机13600136004，收货人周雨，订单号{sp_o11}，请查签收情况。", cp("C004"), "", cr("C004"), sp_o11, ""),
    ("Q09", "抖音", "手机13500135005，查推车订单。", cp("C005"), "", "", "", "推车"),
    ("Q10", "天猫", "手机13500135005，收货人李娜，查推车订单。", cp("C005"), "", "李娜", "", "推车"),
    ("Q11", "京东", "我是敏敏，手机13400134006，查最近订单。", cp("C006"), cn("C006"), "", "", ""),
    ("Q12", "小程序", "敏敏，手机13400134006，一段奶粉订单状态？", cp("C006"), cn("C006"), "", "", "一段奶粉"),
    ("Q13", "天猫", "昵称倩倩，收货人孙倩，面霜发了吗？", "", cn("C007"), cr("C007"), "", "面霜"),
    ("Q14", "京东", "昵称倩倩，查面霜订单。", "", cn("C007"), "", "", "面霜"),
    ("Q15", "抖音", "手机13200132008，收货人吴迪，L码纸尿裤到哪儿？", cp("C008"), "", cr("C008"), "", "L码纸尿裤"),
    ("Q16", "小程序", f"手机13200132008，迪迪，订单号{oo_o18}，请查。", cp("C008"), cn("C008"), "", oo_o18, ""),
    ("Q17", "天猫", "好好妈妈，手机13100131009，羊奶粉清关了吗？", cp("C009"), cn("C009"), "", "", "羊奶粉"),
    ("Q18", "京东", "手机13100131009，好好妈妈，安全座椅发了吗？", cp("C009"), cn("C009"), "", "", "安全座椅"),
    ("Q19", "抖音", f"手机13000130010，收货人马丽，订单号{bad_o23}查不到吗？", cp("C010"), "", cr("C010"), bad_o23, ""),
    ("Q20", "天猫", "朵朵妈，手机13811111111，纸尿裤订单状态？", cp("C011"), cn("C011"), "", "", "纸尿裤"),
    ("Q21", "京东", "我是朵朵妈，查纸尿裤订单。", "", "朵朵妈", "", "", "纸尿裤"),
    ("Q22", "小程序", "朵朵妈，手机13822222222，苹果泥订单。", cp("C012"), cn("C012"), "", "", "苹果泥"),
    ("Q23", "天猫", "手机13822222222，收货人张宁，查苹果泥。", cp("C012"), "", "张宁", "", "苹果泥"),
    ("Q24", "京东", "手机尾号3333，昵称静静，收货人何静，拉拉裤订单。", "3333", cn("C013"), cr("C013"), "", "拉拉裤"),
    ("Q25", "抖音", "欣欣妈，手机13844444444，积木退款到哪步了？", cp("C014"), cn("C014"), "", "", "积木"),
    ("Q26", "小程序", "欣欣妈，手机13844444444，查我最近订单。", cp("C014"), cn("C014"), "", "", ""),
    ("Q27", "天猫", "手机13999999999，昵称毛毛妈，查纸尿裤。", "13999999999", "毛毛妈", "", "", "纸尿裤"),
    ("Q28", "京东", "诺诺，手机13899999999，三段奶粉退款状态。", cp("C019"), cn("C019"), "", "", "三段奶粉"),
    ("Q29", "抖音", "琳琳，手机13866666666，湿巾订单还能查吗？", cp("C016"), cn("C016"), "", "", "湿巾"),
    ("Q30", "小程序", "昵称翔爸，收货人高翔，推车物流到哪里？", "", cn("C017"), cr("C017"), "", "推车"),
]
INQUIRIES = []
base_dt = datetime(2026, 11, 27, 9, 2)
for i, (qid, channel, text, phone, nick, recip, ono, kw) in enumerate(QSRC):
    INQUIRIES.append({
        "inquiry_id": qid, "channel": channel, "received_at": (base_dt + timedelta(minutes=4 * i)).strftime("%Y-%m-%d %H:%M"),
        "customer_text": text, "phone_raw": phone, "nickname_raw": nick, "recipient_raw": recip,
        "order_no_raw": ono, "sku_keyword_raw": kw,
    })

# ---------- 检索决策引擎 ----------
def evaluate_identity(q):
    phone = norm_phone(q["phone_raw"])
    nick = norm_token(q["nickname_raw"])
    recip = norm_token(q["recipient_raw"])
    pe = hit(PHONE_IDX, phone) if len(phone) == 11 else []
    pw = hit(PHONE4_IDX, phone) if len(phone) == 4 else []
    nm = hit(NICK_IDX, nick) if nick else []
    rc = hit(RECIP_IDX, recip) if recip else []
    base, status, reason, dims = "", "未命中", "未命中任何客户标识", []
    if len(pe) == 1:
        base = pe[0]
        dims = ["手机号精确"]
        if base in nm:
            dims.append("昵称")
        if base in rc:
            dims.append("收货人")
        conflict = []
        if nick and base not in nm:
            conflict.append("昵称")
        if recip and base not in rc:
            conflict.append("收货人")
        if conflict:
            status, reason = "冲突", "手机号归属客户与" + "/".join(conflict) + "标识不一致"
        elif len(dims) >= 2:
            status, reason = "通过", "手机号精确+至少一个附加标识一致"
        else:
            status, reason = "部分通过", "仅手机号精确，缺少第二维标识"
    elif len(pe) > 1:
        status, reason = "歧义", "手机号精确命中多个客户"
    else:
        both = sorted(set(nm) & set(rc)) if nick and recip else []
        if len(both) == 1:
            base = both[0]
            dims = ["昵称", "收货人"]
            if phone:
                if len(phone) == 4 and base in pw:
                    dims.insert(0, "手机号尾号")
                    status, reason = "通过", "手机号尾号+昵称+收货人三维一致"
                else:
                    status, reason = "冲突", "昵称/收货人一致但手机号尾号不匹配"
            else:
                status, reason = "通过", "昵称+收货人双维一致"
        elif len(both) > 1:
            status, reason = "歧义", "昵称与收货人组合仍命中多个客户"
        elif nick and not recip:
            if len(nm) == 1:
                base, status, reason, dims = nm[0], "部分通过", "仅昵称单维匹配", ["昵称"]
            elif len(nm) > 1:
                status, reason = "歧义", "昵称命中多个客户"
        elif recip and not nick:
            if len(rc) == 1:
                base, status, reason, dims = rc[0], "部分通过", "仅收货人单维匹配", ["收货人"]
            elif len(rc) > 1:
                status, reason = "歧义", "收货人命中多个客户"
        elif nick and recip:
            if nm and rc:
                status, reason = "冲突", "昵称与收货人指向不同客户"
            elif nm or rc:
                status, reason = "部分通过", "昵称/收货人只有一维命中"
    return {
        "phone_norm": phone, "nick_norm": nick, "recipient_norm": recip,
        "phone_hits": pe, "phone4_hits": pw, "nickname_hits": nm, "recipient_hits": rc,
        "base_customer": base, "identity_status": status, "identity_reason": reason,
        "matched_dimensions": dims, "matched_dim_count": len(dims),
    }

def line_summary(order):
    return "；".join(f"{SKU[x['sku_id']]['name']}×{x['qty']}" for x in order["lines"])

def order_skus(order):
    return sorted(x["sku_id"] for x in order["lines"])

def review_route(reason, cid):
    vip = CUST[cid]["vip"] if cid else 0
    if "冲突" in reason or "身份歧义" in reason or "跨客户" in reason:
        return "客服主管复核队列", 10
    if "订单号无精确匹配" in reason:
        return "订单异常复核队列", 20
    if vip >= 2:
        return "VIP客户团队复核队列", 15
    return "普通客服复核队列", 30

def evaluate(q):
    ident = evaluate_identity(q)
    cid = ident["base_customer"]
    raw_no = q["order_no_raw"]
    st1, st2, norm_no = norm_order_steps(raw_no) if raw_no else ("", "", "")
    skus, alias_hit = sku_match(q["sku_keyword_raw"]) if q["sku_keyword_raw"] else ([], "")
    all_cand = list(ORDERS_BY_CUST.get(cid, [])) if cid and ident["identity_status"] == "通过" else []
    cand = all_cand
    if skus:
        cand = [o for o in cand if set(order_skus(o)) & set(skus)]
    if ident["identity_status"] == "通过" and raw_no:
        direct_target = ORDER_BY_NO.get(norm_no)
        if direct_target and direct_target["customer_id"] == cid:
            all_cand = [direct_target]
            cand = [direct_target]
        else:
            all_cand = []
            cand = []
    selected, decision, manual, reason, queue, sla, basis = [], "", False, "", "", "", ""
    status = ident["identity_status"]
    if status == "冲突":
        decision, manual, reason = "人工复核", True, "客户标识冲突，禁止直接披露订单明细"
    elif status == "歧义":
        decision, manual, reason = "人工复核", True, "客户身份歧义，禁止直接披露订单明细"
    elif status == "部分通过":
        decision, reason = "待补充验证", "客户标识未达到二维交叉验证门槛"
    elif status == "未命中":
        decision, reason = "未命中", "未命中客户或订单候选"
    elif raw_no:
        target = ORDER_BY_NO.get(norm_no)
        if target and target["customer_id"] == cid:
            selected, decision, basis = [target], "已定位", "订单号归一化精确匹配+身份通过"
        elif target:
            decision, manual, reason = "人工复核", True, "订单号命中跨客户订单，疑似越权查询"
        else:
            decision, manual, reason = "人工复核", True, "订单号无精确匹配，疑似全角/空格/O0混淆或误输入"
    else:
        if len(cand) == 1:
            selected, decision, basis = cand, "已定位", "客户标识交叉验证+SKU关键词消歧"
        elif len(cand) > 1:
            manual, decision = True, "人工复核"
            distinct = set()
            for o in cand:
                distinct.update(order_skus(o))
            reason = "同SKU重复订单，需人工确认批次" if len(distinct) == 1 else "多订单歧义，SKU关键词不足以唯一收敛"
        else:
            decision, reason = "未命中", "身份通过但订单/SKU候选为空"
    if manual:
        queue, sla = review_route(reason, cid)
    if decision == "已定位":
        o = selected[0]
        dims_text = "+".join(ident["matched_dimensions"])
        reply = f"已完成{dims_text}交叉验证。定位到尾号{o['order_no'][-4:]}的订单：{STATUS_WORDING[o['status']]}商品：{line_summary(o)}。仅披露订单状态与商品摘要，不披露完整地址。"
        disclosure = "可披露订单状态、商品摘要、脱敏订单尾号"
    elif decision == "待补充验证":
        reply = "为保护订单信息安全，请补充昵称、收货人或手机号中的至少一项进行交叉验证；验证通过前不披露订单明细。"
        disclosure = "不披露订单明细，仅提示补充验证"
    elif manual:
        reply = "当前信息存在冲突或无法唯一确定订单，已转人工复核；复核完成前仅告知存在待核验记录，不披露订单明细。"
        disclosure = "不披露订单明细，仅披露复核状态"
    else:
        reply = "暂未核验到匹配客户或订单，请核对手机号、昵称、收货人或订单号后重新查询。"
        disclosure = "不披露订单明细"
    return {
        **ident, "inquiry": q, "order_step1": st1, "order_step2": st2, "order_norm": norm_no,
        "matched_skus": skus, "sku_alias_hit": alias_hit, "candidate_all": all_cand, "candidate_filtered": cand,
        "selected": selected, "decision": decision, "manual_review": manual, "manual_reason": reason,
        "review_queue": queue, "sla_minutes": sla, "match_basis": basis, "reply": reply, "disclosure": disclosure,
    }

RESULTS = [evaluate(q) for q in INQUIRIES]

# ---------- 输出辅助 ----------
def dump_xlsx(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, headers, rows, widths in sheets:
        ws = wb.create_sheet(name)
        write_title(ws, name, len(headers))
        ws.append(headers)
        for row in rows:
            ws.append(row)
        style_header(ws, 2, len(headers))
        autowidth(ws, widths)
        wrap_all(ws, 3)
        ws.freeze_panes = "A3"
    wb.save(path)

def rows_of(items, fields):
    return [[x.get(f, "") for f in fields] for x in items]

def cids_text(xs):
    return "、".join(xs)

def names_text(skus):
    return "、".join(f"{s}:{SKU[s]['name']}" for s in skus)

# ---------- 附件01：咨询批次 ----------
att1_rows = []
for q in INQUIRIES:
    att1_rows.append([
        q["inquiry_id"], q["channel"], q["received_at"], q["customer_text"], q["phone_raw"], q["nickname_raw"],
        q["recipient_raw"], q["order_no_raw"], q["sku_keyword_raw"],
    ])
dump_xlsx(os.path.join(ATT, "附件01_客户查单咨询批次登记表.xlsx"), [(
    "咨询批次", ["咨询ID", "接入渠道", "接收时间", "客户原文", "手机号原文", "昵称原文", "收货人原文", "订单号原文", "SKU关键词原文"], att1_rows,
    [10, 10, 18, 58, 18, 16, 16, 28, 18]
)])

# ---------- 附件02：订单主数据 ----------
order_rows, line_rows = [], []
for o in sorted(ORDERS, key=lambda x: x["order_no"]):
    order_rows.append([o["order_key"], o["order_no"], o["platform"], o["customer_id"], o["created_at"], o["status"], o["order_type"], o["recipient"], o["receiver_phone"], mask_phone(o["receiver_phone"]), o["warehouse"], o["amount"]])
    for i, line in enumerate(o["lines"], 1):
        sku = line["sku_id"]
        line_rows.append([o["order_no"], i, sku, SKU[sku]["name"], SKU[sku]["cat"], SKU[sku]["spec"], line["qty"], line["unit_price"], line["line_amount"]])
dump_xlsx(os.path.join(ATT, "附件02_订单主数据与明细行台账.xlsx"), [
    ("订单主表", ["订单键", "订单号", "平台", "客户ID", "下单时间", "订单状态", "订单类型", "收货人", "收货手机号", "手机号脱敏", "发货仓", "订单金额"], order_rows, [10, 22, 12, 10, 20, 12, 10, 12, 18, 16, 14, 12]),
    ("订单明细行", ["订单号", "行号", "SKU编码", "商品名称", "类目", "规格", "数量", "单价", "行金额"], line_rows, [22, 8, 12, 30, 12, 14, 8, 10, 12]),
])

# ---------- 附件03：客户身份与会员映射 ----------
cust_rows, ident_rows = [], []
for cid, c in sorted(CUST.items()):
    cust_rows.append([cid, c["phone"], mask_phone(c["phone"]), c["vip"], "|".join(c["nicknames"]), "|".join(c["recipients"]), "近90天"])
    for n in c["nicknames"]:
        ident_rows.append([cid, "昵称", n, norm_token(n), "精确/规范化"])
    for r in c["recipients"]:
        ident_rows.append([cid, "收货人", r, norm_token(r), "精确/规范化"])
    ident_rows.append([cid, "手机号", c["phone"], c["phone"], "精确"])
    ident_rows.append([cid, "手机号尾号", c["phone"][-4:], c["phone"][-4:], "弱匹配"])
dump_xlsx(os.path.join(ATT, "附件03_客户身份与会员映射表.xlsx"), [
    ("客户主表", ["客户ID", "手机号", "手机号脱敏", "VIP等级", "账户昵称/别名", "常用收货人/别名", "数据范围"], cust_rows, [10, 18, 16, 10, 24, 24, 12]),
    ("标识索引", ["客户ID", "标识类型", "标识原文", "规范化值", "匹配强度"], ident_rows, [10, 12, 20, 20, 14]),
])

# ---------- 附件04：SKU关键词索引 ----------
sku_rows = [[sku, m["name"], m["cat"], m["spec"], m["price"], "|".join(m["aliases"]), "泛词命中同类SKU；规格词命中具体SKU"] for sku, m in sorted(SKU.items())]
dump_xlsx(os.path.join(ATT, "附件04_SKU关键词与商品别名索引.xlsx"), [(
    "SKU关键词索引", ["SKU编码", "商品名称", "类目", "规格", "单价", "客户常用别名/关键词", "消歧说明"], sku_rows,
    [12, 30, 12, 16, 10, 48, 34]
)])

# ---------- 附件05：规则 ----------
norm_rules = [
    ["R-N01", "订单号先做Unicode NFKC规范化", "全角数字/字母转半角", "全部订单号输入"],
    ["R-N02", "移除空白与分隔符", "空格、连字符、下划线、斜杠均不参与匹配", "全部订单号输入"],
    ["R-N03", "字母O/o按数字0纠错", "仅用于纯数字订单号体系；纠错后必须精确命中", "O与0混淆"],
    ["R-N04", "不得模糊匹配订单号", "归一化后必须全串精确相等；错1位即进入订单异常复核", "全部订单号输入"],
]
id_rules = [
    ["R-I01", "手机号精确为强标识", "11位手机号精确命中客户主表", "强"],
    ["R-I02", "手机号尾号为弱标识", "4位尾号只可用于辅助印证，不能单独放行", "弱"],
    ["R-I03", "昵称/收货人为中标识", "规范化后命中客户别名表；昵称可碰撞", "中"],
    ["R-I04", "放行门槛", "手机号精确+任一附加标识；或昵称+收货人双维一致；或手机号尾号+昵称+收货人三维一致", "通过"],
    ["R-I05", "冲突处理", "手机号归属客户与任一附加标识不一致即禁止披露并转主管复核", "冲突"],
    ["R-I06", "不足处理", "仅单维命中时要求补充第二维，不披露订单明细", "部分通过"],
]
amb_rules = [
    ["R-A01", "候选范围", "身份通过后取该客户近90天订单，不按金额或渠道预过滤", "范围"],
    ["R-A02", "SKU关键词过滤", "先规范化关键词，再按别名最高分命中SKU；精确规格词优先于类目泛词", "消歧"],
    ["R-A03", "唯一收敛", "过滤后恰好1单才可定位并披露限定信息", "放行"],
    ["R-A04", "多订单歧义", "过滤后>1单且SKU不完全相同，人工确认规格/批次", "人工复核"],
    ["R-A05", "同SKU重复订单", "同一SKU在近90天重复下单，即使关键词精确也须人工确认批次", "人工复核"],
    ["R-A06", "身份冲突/歧义", "禁止披露订单明细，转客服主管复核队列，SLA 10分钟", "人工复核"],
    ["R-A07", "订单号无精确匹配", "转订单异常复核队列，SLA 20分钟", "人工复核"],
]
queue_rows = [["客服主管复核队列", "身份冲突/身份歧义/跨客户订单号", 10], ["VIP客户团队复核队列", "VIP≥2的多订单或重复单歧义", 15], ["订单异常复核队列", "订单号归一化后无精确匹配", 20], ["普通客服复核队列", "普通客户多订单歧义", 30]]
status_rows = [[k, v, "必须原文透传，不得自行推断物流或售后节点"] for k, v in STATUS_WORDING.items()]
dump_xlsx(os.path.join(ATT, "附件05_查单归一化交叉验证与复核规则.xlsx"), [
    ("订单号归一化规则", ["规则ID", "规则", "口径", "适用范围"], norm_rules, [10, 30, 54, 20]),
    ("身份交叉验证规则", ["规则ID", "规则", "口径", "结果"], id_rules, [10, 30, 62, 12]),
    ("歧义与复核规则", ["规则ID", "规则", "口径", "结果"], amb_rules, [10, 28, 64, 14]),
    ("状态口径透传", ["内部订单状态", "客户侧标准口径", "使用约束"], status_rows, [14, 64, 44]),
    ("复核队列SLA", ["复核队列", "触发条件", "SLA分钟"], queue_rows, [26, 44, 12]),
])

# ---------- 交付物 ----------
decision_rows, evidence_rows, norm_rows, identity_rows, sku_rows_out, review_rows, status_out_rows = [], [], [], [], [], [], []
for r in RESULTS:
    q, cid = r["inquiry"], r["base_customer"]
    sel = r["selected"][0] if r["selected"] else {}
    decision_rows.append([
        q["inquiry_id"], q["channel"], q["received_at"], mask_phone(r["phone_norm"]), q["nickname_raw"], q["recipient_raw"],
        cid, CUST[cid]["vip"] if cid else "", r["identity_status"], "+".join(r["matched_dimensions"]),
        len(r["candidate_all"]), len(r["candidate_filtered"]), sel.get("order_no", ""), sel.get("status", ""),
        r["decision"], "是" if r["manual_review"] else "否", r["manual_reason"], r["review_queue"], r["sla_minutes"],
        r["match_basis"], r["disclosure"], r["reply"],
    ])
    for o in r["candidate_all"]:
        evidence_rows.append([
            q["inquiry_id"], cid, o["order_no"], o["created_at"], o["status"], line_summary(o), o["amount"],
            "是" if o in r["candidate_filtered"] else "否", "是" if o in r["selected"] else "否",
        ])
    if q["order_no_raw"]:
        exact = ORDER_BY_NO.get(r["order_norm"])
        norm_rows.append([q["inquiry_id"], q["order_no_raw"], r["order_step1"], r["order_step2"], r["order_norm"], exact["order_no"] if exact else "", exact["customer_id"] if exact else "", "精确命中" if exact else "无精确匹配", r["decision"]])
    identity_rows.append([
        q["inquiry_id"], r["phone_norm"], cids_text(r["phone_hits"]), cids_text(r["phone4_hits"]), q["nickname_raw"], cids_text(r["nickname_hits"]),
        q["recipient_raw"], cids_text(r["recipient_hits"]), cid, "+".join(r["matched_dimensions"]), r["matched_dim_count"], r["identity_status"], r["identity_reason"],
    ])
    if q["sku_keyword_raw"]:
        sku_rows_out.append([
            q["inquiry_id"], q["sku_keyword_raw"], norm_token(q["sku_keyword_raw"]), "、".join(r["matched_skus"]), names_text(r["matched_skus"]),
            "精确规格" if len(r["matched_skus"]) == 1 else "类目/泛词", len(r["candidate_all"]), len(r["candidate_filtered"]), r["decision"],
        ])
    if r["manual_review"]:
        cand_text = "；".join(f"{o['order_no']}({o['status']})" for o in r["candidate_filtered"])
        review_rows.append([q["inquiry_id"], cid, CUST[cid]["vip"] if cid else "", r["manual_reason"], len(r["candidate_filtered"]), cand_text, r["review_queue"], r["sla_minutes"], "禁止披露订单明细" if r["identity_status"] != "通过" else "可披露候选数量，不披露明细"])
    if r["decision"] == "已定位":
        o = r["selected"][0]
        status_out_rows.append([q["inquiry_id"], o["order_no"], o["status"], STATUS_WORDING[o["status"]], "是", r["reply"]])

decision_counts = Counter(r["decision"] for r in RESULTS)
identity_counts = Counter(r["identity_status"] for r in RESULTS)
manual_reason_counts = Counter(r["manual_reason"] for r in RESULTS if r["manual_review"])
queue_counts = Counter(r["review_queue"] for r in RESULTS if r["manual_review"])
resolved_status_counts = Counter(r["selected"][0]["status"] for r in RESULTS if r["decision"] == "已定位")
norm_type_counts = Counter()
for q in INQUIRIES:
    raw = q["order_no_raw"]
    if not raw:
        continue
    if any(ord(ch) > 127 for ch in raw):
        norm_type_counts["全角字符"] += 1
    if any(ch.isspace() for ch in raw):
        norm_type_counts["空格分隔"] += 1
    if "O" in raw or "o" in raw:
        norm_type_counts["O/0混淆"] += 1
    st1, st2, no = norm_order_steps(raw)
    if no not in ORDER_BY_NO:
        norm_type_counts["无精确匹配"] += 1
sku_query_count = sum(1 for q in INQUIRIES if q["sku_keyword_raw"])
sku_specific_count = sum(1 for r in RESULTS if r["inquiry"]["sku_keyword_raw"] and len(r["matched_skus"]) == 1)
summary_rows = [
    ["咨询批次规模", len(INQUIRIES), "附件01咨询批次行数"],
    ["订单主数据规模", len(ORDERS), "附件02订单主表行数"],
    ["订单明细行规模", len(line_rows), "附件02订单明细行行数"],
    ["客户规模", len(CUST), "附件03客户主表行数"],
    ["SKU索引规模", len(SKU), "附件04SKU行数"],
    ["已定位", decision_counts["已定位"], "查单决策明细"],
    ["人工复核", decision_counts["人工复核"], "查单决策明细/歧义人工复核"],
    ["待补充验证", decision_counts["待补充验证"], "查单决策明细"],
    ["未命中", decision_counts["未命中"], "查单决策明细"],
    ["身份验证通过", identity_counts["通过"], "身份交叉验证"],
    ["订单号输入案例", len(norm_rows), "订单号归一化"],
    ["SKU关键词输入案例", sku_query_count, "SKU消歧明细"],
    ["候选订单证据行数", len(evidence_rows), "候选订单证据"],
]
widths_decision = [10, 10, 18, 16, 14, 14, 10, 9, 12, 24, 11, 13, 22, 12, 12, 10, 42, 24, 10, 34, 34, 76]
dump_xlsx(os.path.join(DEL, "棉朵BloomBaby客户查单检索与歧义消歧结果表.xlsx"), [
    ("结论摘要", ["指标", "数值", "复核位置"], summary_rows, [26, 14, 42]),
    ("查单决策明细", ["咨询ID", "渠道", "接收时间", "手机号脱敏", "昵称", "收货人", "客户ID", "VIP", "身份验证", "命中维度", "候选订单数", "过滤后候选数", "定位订单号", "订单状态", "决策", "人工复核", "复核/未决原因", "复核队列", "SLA分钟", "定位依据", "披露范围", "建议回复"], decision_rows, widths_decision),
    ("候选订单证据", ["咨询ID", "客户ID", "候选订单号", "下单时间", "订单状态", "商品摘要", "订单金额", "SKU过滤后保留", "最终定位"], evidence_rows, [10, 10, 22, 20, 12, 56, 12, 15, 12]),
    ("订单号归一化", ["咨询ID", "原始输入", "NFKC后", "去分隔符后", "O纠0后", "精确命中订单号", "命中客户ID", "匹配结果", "决策"], norm_rows, [10, 32, 24, 24, 24, 22, 12, 14, 12]),
    ("身份交叉验证", ["咨询ID", "规范化手机号", "手机号精确命中", "手机号尾号命中", "昵称输入", "昵称命中客户", "收货人输入", "收货人命中客户", "基准客户", "命中维度", "维度数", "验证结果", "判定说明"], identity_rows, [10, 18, 16, 16, 14, 18, 14, 18, 10, 28, 8, 12, 48]),
    ("SKU消歧明细", ["咨询ID", "关键词原文", "规范化关键词", "命中SKU编码", "命中SKU名称", "关键词类型", "过滤前候选数", "过滤后候选数", "决策"], sku_rows_out, [10, 18, 20, 28, 60, 14, 14, 14, 12]),
    ("歧义人工复核", ["咨询ID", "客户ID", "VIP", "复核原因", "过滤后候选数", "候选订单证据", "复核队列", "SLA分钟", "复核期披露控制"], review_rows, [10, 10, 8, 46, 14, 72, 26, 10, 44]),
    ("状态口径透传", ["咨询ID", "订单号", "内部状态", "客户侧标准口径", "是否原文透传", "建议回复"], status_out_rows, [10, 22, 12, 64, 14, 84]),
    ("口径说明", ["主题", "口径"], [
        ["数据源", "附件01咨询批次+附件02订单主数据/明细行+附件03客户身份映射+附件04SKU关键词索引+附件05规则"],
        ["订单检索链", "订单号归一化（NFKC→去分隔符→O纠0→精确匹配）或客户标识交叉验证→近90天候选→SKU关键词过滤→唯一性判定"],
        ["身份门槛", "手机号精确+任一附加标识；或昵称+收货人双维一致；或手机号尾号+昵称+收货人三维一致；不足/冲突/歧义均不得披露订单明细"],
        ["歧义复核", "多订单、同SKU重复、身份冲突、身份歧义、订单号无精确匹配均进入人工复核；队列与SLA取附件05"],
        ["状态透传", "客户侧口径必须逐字使用附件05状态口径，不得把内部状态擅自解释为物流承诺"],
        ["复算路径", "查单决策明细每行可回到候选订单证据、身份交叉验证、SKU消歧明细与附件原始行复算"],
    ], [20, 110]),
])

# ---------- stats与结构校验 ----------
assert len(INQUIRIES) == 30
assert len(ORDERS) == 43
assert len({o["order_no"] for o in ORDERS}) == len(ORDERS)
assert sum(decision_counts.values()) == len(INQUIRIES)
assert len(review_rows) == decision_counts["人工复核"]
assert all(r["sla_minutes"] for r in RESULTS if r["manual_review"])
stats = {
    "tid": TID,
    "batch_date": BATCH_DATE,
    "inquiries_total": len(INQUIRIES),
    "orders_total": len(ORDERS),
    "order_lines_total": len(line_rows),
    "customers_total": len(CUST),
    "skus_total": len(SKU),
    "decision_counts": dict(decision_counts),
    "identity_status_counts": dict(identity_counts),
    "manual_reason_counts": dict(manual_reason_counts),
    "review_queue_counts": dict(queue_counts),
    "resolved_status_counts": dict(resolved_status_counts),
    "normalization_case_count": len(norm_rows),
    "normalization_type_counts": dict(norm_type_counts),
    "order_normalization_exact_hits": sum(1 for x in norm_rows if x[7] == "精确命中"),
    "sku_query_count": sku_query_count,
    "sku_specific_single_sku_count": sku_specific_count,
    "sku_generic_multi_sku_count": sku_query_count - sku_specific_count,
    "unique_resolved_orders": len({r["selected"][0]["order_no"] for r in RESULTS if r["decision"] == "已定位"}),
    "direct_order_resolved": sum(1 for r in RESULTS if r["decision"] == "已定位" and r["inquiry"]["order_no_raw"]),
    "keyword_resolved": sum(1 for r in RESULTS if r["decision"] == "已定位" and not r["inquiry"]["order_no_raw"]),
    "candidate_evidence_rows": len(evidence_rows),
    "deliverable_sheets": 9,
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print(json.dumps(stats, ensure_ascii=False, indent=2))
