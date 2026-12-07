#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037425340190500 交易反欺诈工作流 > 提取交易风险特征（P1，meta_hit=true）
场景：棉朵BloomBaby 常规期全量交易特征工程——2026-03-16（周一）常规交易日
日快照批次（快照时点2026-03-17 00:00），六类特征（金额偏离/频率/名单/地理/支付/历史行为）
F1~F10 逐笔判定 + 评分分级 + RF-11/RF-12 强制规则优先 + 边界口径 + 处置队列输出。
与同 s3 姊妹题 T2（7709037476782165796，双11大促专项）差异：本题为常规期全量口径，
使用常规期类目基线与常规期名单版本，不做大促金额正常化/预售定金/直播引流特征。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json，全部数字由本脚本重算。
单位：金额=人民币元(CNY)，保留2位小数。
"""
import json
import os
import sys
from datetime import datetime

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037425340190500"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
BATCH_DATE = "2026-03-16"          # 常规交易日（周一，非大促）
SNAP_TS = "2026-03-17 00:00"       # 日快照时点
WEEK_NOTE = "常规期全量（非大促、非节前冲量）"


def r2(x):
    return round(x + 1e-9, 2)


# ============ 一、SKU 与类目常规期基线 ============
SKUS = {
    "DP-NB": ("纸尿裤·NB段newborn", "纸尿裤", 58.0),
    "DP-ML": ("纸尿裤·M/L段主力", "纸尿裤", 68.0),
    "DP-PT": ("纸尿裤·拉拉裤", "纸尿裤", 88.0),
    "MF-1S": ("奶粉·1段(0-6月)", "奶粉", 258.0),
    "MF-2S": ("奶粉·2段(6-12月)", "奶粉", 268.0),
    "MF-3O": ("奶粉·3段有机", "奶粉", 328.0),
    "FC-RC": ("辅食·米粉/果泥", "辅食", 39.0),
    "FC-AP": ("辅食·吸吸乐", "辅食", 45.0),
    "FC-SN": ("辅食·婴儿零食", "辅食", 52.0),
    "BT-SH": ("洗护·婴儿洗发沐浴", "洗护", 35.0),
    "BT-CR": ("洗护·护臀霜/面霜", "洗护", 39.0),
    "BT-BB": ("洗护·泡泡浴", "洗护", 46.0),
    "TY-SQ": ("玩具·挤压玩具", "玩具", 49.0),
    "TY-BS": ("玩具·早教布书", "玩具", 56.0),
    "TY-BL": ("玩具·积木套装", "玩具", 69.0),
    "TR-BC": ("出行·婴儿背带", "出行装备", 129.0),
    "TR-SP": ("出行·婴儿防晒衣", "出行装备", 89.0),
    "TR-SE": ("出行·安全座椅", "出行装备", 899.0),
    "TR-ST": ("出行·婴儿车", "出行装备", 1299.0),
}
CAT_MEDIAN = {"纸尿裤": 68.00, "奶粉": 268.00, "辅食": 45.00,
              "洗护": 39.00, "玩具": 56.00, "出行装备": 129.00}
CATEGORIES = list(CAT_MEDIAN.keys())

COUPON = {"SAVE10": 0.10, "BB15": 0.15, "VIP20": 0.20, "FREESHIP": None}
FREE_SHIP_AMT = 99.00
SHIP_FEE = 12.00

# ============ 二、渠道与支付 ============
CHANNELS = {
    "TM": ("天猫旗舰店", "TM"),
    "DY": ("抖音小店", "DY"),
    "KS": ("快手小店", "KS"),
    "OFF": ("线下门店", "OFF"),
    "SZ": ("自营小程序", "SZ"),
    "KB": ("跨境店", "KB"),
}
CH_KEYS = list(CHANNELS.keys())
PAY_OPTIONS = {
    "TM": ["微信支付", "支付宝", "银行卡", "货到付款"],
    "DY": ["抖音支付", "微信支付", "支付宝", "银行卡"],
    "KS": ["快手支付", "微信支付", "支付宝"],
    "OFF": ["微信支付", "支付宝", "货到付款"],
    "SZ": ["微信支付", "支付宝", "银行卡", "先用后付"],
    "KB": ["跨境支付", "支付宝", "微信支付", "银行卡"],
}
PAY_DEFAULT = {"TM": "微信支付", "DY": "抖音支付", "KS": "快手支付",
               "OFF": "微信支付", "SZ": "微信支付", "KB": "跨境支付"}
CARD_PAYS = {"银行卡", "跨境支付"}
BIN_NORMAL = ["622202", "622700", "621700", "621483", "622555", "458621", "486097"]

# ============ 三、名单库（附件04） ============
PHONE_BLACK = ["13907318821", "13755120994", "18602237745", "15026558813",
               "18971234056", "13522886671", "15657023389", "13776301925"]
IP_BLACK = ["45.155.204.12", "103.75.190.28", "91.240.118.77", "198.98.51.203",
            "102.220.45.191", "185.220.101.44", "141.98.11.230", "193.142.146.88"]
DEV_BLACK = ["DV-BL-9001", "DV-BL-9002", "DV-BL-9003", "DV-BL-9004",
             "DV-BL-9005", "DV-BL-9006"]
BIN_SUSPECT = ["628310", "625988", "621628", "622575", "625966"]       # 可疑BIN段(F5名单)
BIN_PREPAID = ["622588", "621626", "625996", "458675", "486671"]       # 预付卡/虚拟卡BIN段(F8支付)
RISK_REGIONS = [  # 高风险收货区域（省·市，省名与常用收货省同口径短名），F7判定
    ("广西", "东兴市"), ("广西", "凭祥市"),
    ("云南", "瑞丽市"), ("云南", "河口瑶族自治县"),
    ("内蒙古", "二连浩特市"), ("新疆", "霍尔果斯市"),
    ("辽宁", "丹东市"),
]
RISK_REGION_SET = {f"{p}·{c}" for p, c in RISK_REGIONS}

# ============ 四、规则（附件03） ============
FEATURES = [  # (code, 名称, 所属类别, 公式/判定条件, 权重)
    ("F1", "金额偏离·单笔超类目基线", "金额偏离",
     "订单商品实付金额 > 3×主类目常规期中位数（纸尿裤204.00/奶粉804.00/辅食135.00/洗护117.00/玩具168.00/出行装备387.00）", 20),
    ("F2", "金额偏离·买家当日集中采购", "金额偏离",
     "买家当日（批次窗口内）累计商品实付金额 > ¥2,000.00", 15),
    ("F3", "频率·高频下单", "频率",
     "买家近24h订单数 ≥5", 25),
    ("F4", "频率·深夜集中下单", "频率",
     "本单下单时间∈[00:00,06:00) 且 买家近24h凌晨单数（00:00~06:00）≥3", 10),
    ("F5", "名单·黑名单/可疑名单命中", "名单",
     "收货手机号∈手机黑名单 或 登录IP∈IP黑名单 或 设备指纹∈设备黑名单 或 卡BIN前6位∈可疑BIN段", 30),
    ("F6", "地理·异地收货", "地理",
     "收货省≠买家常用收货省 且 商品实付金额 > ¥300.00", 10),
    ("F7", "地理·高风险收货区域", "地理",
     "收货省/市∈高风险收货区域名单 且 商品实付金额 > ¥200.00", 15),
    ("F8", "支付·可疑支付凭证", "支付",
     "支付方式=货到付款 或 卡BIN前6位∈预付卡/虚拟卡BIN段 或 支付账号类型=一次性虚拟账户", 15),
    ("F9", "历史·拒付或高退款", "历史行为",
     "买家近90天拒付≥1笔 或 近90天退款率 >20.0%", 20),
    ("F10", "历史·新客大额", "历史行为",
     "买家注册天数 <7 且 商品实付金额 > ¥300.00", 15),
]
W_ = {f[0]: f[4] for f in FEATURES}
SCORE_CAP = 100
LV_BLOCK, LV_REVIEW = 70, 40
NIGHT_HOURS = set(range(0, 6))  # 深夜/凌晨时段 00:00~05:59

# ============ 五、买家池 ============
BUYERS = {}
_seq_buyer = [0]


def add_buyer(prov, city, reg, o30, ref90, cb, vip="普通", risk="正常", note=""):
    _seq_buyer[0] += 1
    key = f"K{_seq_buyer[0]:03d}"
    idx = _seq_buyer[0]
    BUYERS[key] = dict(
        key=key, buyer_id=f"BB-C-{30000 + idx:05d}",
        prov=prov, city=city, usual_prov=prov, usual_city=city,
        reg=reg, o30=o30, ref90=ref90, cb=cb, vip=vip, risk=risk, note=note,
        phone=f"139{(idx * 7919 + 12345) % 100000000:08d}"[:11],
        dev=f"DV-{30000 + idx:05d}", ip=f"112.{30 + idx % 200}.{10 + (idx * 3) % 250}.{(idx * 37) % 250 + 1}")
    return key


# --- B 系列：常规正常买家池（仅背景单使用，构造案例不用） ---
_normal = [
    ("江苏", "南京", 486, 74, 3.2, 0, "金卡", "正常", "老客复购"),
    ("浙江", "杭州", 512, 68, 2.8, 0, "金卡", "正常", "母婴KOL粉丝"),
    ("广东", "深圳", 320, 55, 4.1, 0, "银卡", "正常", ""),
    ("山东", "青岛", 745, 41, 1.5, 0, "普通", "正常", ""),
    ("四川", "成都", 233, 38, 5.0, 0, "银卡", "正常", ""),
    ("河南", "郑州", 690, 29, 6.2, 0, "普通", "正常", ""),
    ("湖北", "武汉", 411, 33, 2.2, 0, "银卡", "正常", ""),
    ("湖南", "长沙", 578, 26, 3.7, 0, "普通", "正常", ""),
    ("福建", "福州", 350, 31, 4.5, 0, "银卡", "正常", ""),
    ("安徽", "合肥", 620, 22, 1.8, 0, "普通", "正常", ""),
    ("河北", "石家庄", 455, 18, 7.4, 0, "普通", "正常", ""),
    ("辽宁", "沈阳", 380, 15, 2.9, 0, "普通", "正常", ""),
    ("陕西", "西安", 290, 12, 5.5, 0, "普通", "正常", ""),
    ("江西", "南昌", 510, 9, 3.1, 0, "普通", "正常", ""),
    ("重庆", "重庆", 198, 21, 4.0, 0, "银卡", "正常", ""),
    ("天津", "天津", 640, 14, 1.2, 0, "普通", "正常", ""),
    ("北京", "北京", 720, 27, 2.5, 0, "金卡", "正常", "企业采购转零售"),
    ("江苏", "苏州", 430, 19, 6.8, 0, "普通", "正常", ""),
    ("浙江", "宁波", 365, 16, 2.4, 0, "普通", "正常", ""),
    ("广东", "广州", 540, 24, 3.9, 0, "银卡", "正常", ""),
    ("山东", "济南", 610, 11, 5.1, 0, "普通", "正常", ""),
    ("四川", "绵阳", 275, 8, 4.4, 0, "普通", "正常", ""),
    ("河南", "洛阳", 820, 7, 2.0, 0, "普通", "正常", ""),
    ("湖北", "宜昌", 340, 10, 8.6, 0, "普通", "关注", "偶发地址变更"),
    ("湖南", "株洲", 460, 6, 3.3, 0, "普通", "正常", ""),
    ("福建", "厦门", 390, 13, 1.9, 0, "普通", "正常", ""),
    ("安徽", "芜湖", 560, 5, 4.8, 0, "普通", "正常", ""),
    ("河北", "唐山", 480, 4, 6.1, 0, "普通", "正常", ""),
    ("辽宁", "大连", 620, 6, 2.7, 0, "普通", "正常", ""),
    ("陕西", "咸阳", 410, 3, 5.9, 0, "普通", "正常", ""),
    ("江西", "赣州", 530, 2, 3.6, 0, "普通", "正常", ""),
    ("贵州", "贵阳", 240, 5, 7.2, 0, "普通", "关注", "偏远地区转运"),
    ("云南", "昆明", 350, 4, 4.6, 0, "普通", "正常", ""),
    ("广西", "南宁", 420, 8, 2.6, 0, "普通", "正常", ""),
    ("山西", "太原", 590, 3, 5.3, 0, "普通", "正常", ""),
    ("吉林", "长春", 470, 2, 3.8, 0, "普通", "正常", ""),
    ("黑龙江", "哈尔滨", 360, 4, 6.5, 0, "普通", "正常", ""),
    ("甘肃", "兰州", 520, 2, 4.2, 0, "普通", "正常", ""),
    ("青海", "西宁", 610, 1, 7.8, 0, "普通", "关注", "低频老客"),
    ("宁夏", "银川", 430, 2, 2.1, 0, "普通", "正常", ""),
    ("海南", "海口", 380, 3, 3.4, 0, "普通", "正常", ""),
    ("新疆", "乌鲁木齐", 300, 2, 8.9, 0, "普通", "关注", "跨区配送时效长"),
    ("内蒙古", "呼和浩特", 440, 3, 4.7, 0, "普通", "正常", ""),
    ("西藏", "拉萨", 260, 1, 9.2, 0, "普通", "关注", "极低频"),
    ("上海", "上海", 680, 35, 1.4, 0, "金卡", "正常", "高频白领妈妈"),
    ("江苏", "无锡", 490, 17, 2.3, 0, "银卡", "正常", ""),
    ("浙江", "温州", 570, 12, 4.4, 0, "普通", "正常", ""),
    ("广东", "东莞", 330, 20, 3.0, 0, "银卡", "正常", ""),
    ("山东", "烟台", 720, 7, 5.6, 0, "普通", "正常", ""),
    ("四川", "德阳", 410, 4, 2.8, 0, "普通", "正常", ""),
    ("河南", "新乡", 500, 5, 6.4, 0, "普通", "正常", ""),
]
for t in _normal:
    add_buyer(*t)
BG_BUYERS = list(BUYERS.keys())  # B 系列全部键（K001..K046）

# ============ 六、订单生成 ============
ORDERS = []
_seq = [0]


def add_order(hhmm, ch, bk, items, coupon=None, pay=None, ship=None, dev=None,
              ip=None, phone=None, bin6=None, acct=None, note=""):
    _seq[0] += 1
    ch_name, ch_code = CHANNELS[ch]
    b = BUYERS[bk]
    goods = r2(sum(SKUS[s][2] * q for s, q in items))
    disc = r2(goods * COUPON[coupon]) if coupon in ("SAVE10", "BB15", "VIP20") else 0.0
    gpaid = r2(goods - disc)
    ship_fee = 0.0 if (coupon == "FREESHIP" or gpaid >= FREE_SHIP_AMT) else SHIP_FEE
    total = r2(gpaid + ship_fee)
    cat_amt = {}
    for s, q in items:
        cat = SKUS[s][1]
        cat_amt[cat] = cat_amt.get(cat, 0.0) + SKUS[s][2] * q
    main_cat = max(cat_amt.items(), key=lambda kv: kv[1])[0]
    item_str = "、".join(f"{SKUS[s][0]}×{q}" for s, q in items)
    p = pay or PAY_DEFAULT[ch]
    prov, city = ship if ship else (b["usual_prov"], b["usual_city"])
    hh, mm = hhmm.split(":")
    ORDERS.append(dict(
        seq=_seq[0], order_no=f"{ch_code}-{BATCH_DATE.replace('-', '')}-{_seq[0]:03d}",
        ch=ch, ch_name=ch_name, time=f"{BATCH_DATE} {int(hh):02d}:{int(mm):02d}",
        hour=int(hh), minute=int(mm), buyer_key=bk, buyer_id=b["buyer_id"],
        items=[tuple(x) for x in items], item_str=item_str, main_cat=main_cat,
        goods=goods, discount=disc, goods_paid=gpaid, ship_fee=ship_fee, total=total,
        coupon=coupon or "", prov=prov, city=city,
        phone=phone or b["phone"],
        pay=p, bin6=bin6 if bin6 is not None else (BIN_NORMAL[(_seq[0] * 7 + len(p)) % len(BIN_NORMAL)] if p in CARD_PAYS else "—"),
        acct=acct or "正常账户",
        dev=dev or b["dev"], ip=ip or b["ip"], note=note))
    return ORDERS[-1]


# ============ 七、背景正常交易（~80笔，种子随机但参数受控） ============
import random
rng = random.Random(20260316)

CAT_ITEMS = {
    "纸尿裤": ["DP-NB", "DP-ML", "DP-PT"],
    "奶粉": ["MF-1S", "MF-2S"],
    "辅食": ["FC-RC", "FC-AP", "FC-SN"],
    "洗护": ["BT-SH", "BT-CR", "BT-BB"],
    "玩具": ["TY-SQ", "TY-BS"],
    "出行装备": ["TR-BC", "TR-SP"],
}
buyer_cnt = {b: 0 for b in BG_BUYERS}
pay_rot = {k: 0 for k in CH_KEYS}
N_BG = 80

for _ in range(N_BG):
    ch = rng.choice(CH_KEYS)
    cand = [b for b in BG_BUYERS if buyer_cnt[b] < 4]
    bk = rng.choice(cand)
    buyer_cnt[bk] += 1
    cat = rng.choice(CATEGORIES)
    skus = CAT_ITEMS[cat]
    n_items = rng.choices([1, 2, 3], weights=[55, 32, 13])[0]
    items = []
    for _s in range(n_items):
        s = rng.choice(skus)
        q = rng.choices([1, 2, 3], weights=[70, 22, 8])[0]
        found = False
        for it in items:
            if it[0] == s:
                it[1] += q
                found = True
                break
        if not found:
            items.append([s, q])
    items = [tuple(x) for x in items]
    goods = sum(SKUS[s][2] * q for s, q in items)
    if goods > CAT_MEDIAN[cat] * 3 * 0.9:   # 背景单避开F1
        items = [(skus[0], 1)]
    hh = rng.randint(8, 22)
    mm = rng.randint(0, 59)
    coupon = rng.choices([None, "SAVE10", "BB15", "VIP20"], weights=[62, 14, 14, 10])[0]
    pays = [p for p in PAY_OPTIONS[ch] if p != "货到付款"]
    p = pays[pay_rot[ch] % len(pays)]
    pay_rot[ch] += 1
    add_order(f"{hh:02d}:{mm:02d}", ch, bk, items, coupon=coupon, pay=p)

# ============ 八、构造案例 ============
CRAFT = []


def craft(tag, hhmm, ch, bk, items, **kw):
    kw["note"] = tag
    o = add_order(hhmm, ch, bk, items, **kw)
    o["craft_tag"] = tag
    CRAFT.append(tag)
    return o


def Kb(prov="江苏", city="南京", reg=300, o30=10, ref90=3.0, cb=0, note=""):
    """创建专用构造买家（干净画像），返回key。"""
    return add_buyer(prov, city, reg, o30, ref90, cb, "普通", "正常", note)


# ---------- F1 金额偏离 ----------
craft("F1_奶粉大额", "10:24", "TM", Kb(), [("MF-2S", 3), ("MF-1S", 1)])          # 1062>804
craft("F1_纸尿裤囤货", "11:05", "DY", Kb(), [("DP-NB", 6)])                    # 348>204
craft("F1_安全座椅", "14:32", "SZ", Kb(), [("TR-SE", 1)])                       # 899>387
craft("F1_婴儿车", "16:48", "KB", Kb(), [("TR-ST", 1)])                        # 1299>387
craft("F1边界_恰3倍中位数", "09:15", "TM", Kb(), [("DP-ML", 3)])               # 204恰=不触发
craft("F1边界_奶粉恰3倍", "13:40", "DY", Kb(), [("MF-2S", 3)])                 # 804恰=不触发

# ---------- F2 买家当日累计>2000 ----------
k_d2k = Kb("江苏", "苏州", 400, 60, 3.0, 0, "当日集中采购买家")
craft("F2_当日集中1", "10:02", "TM", k_d2k, [("MF-3O", 2), ("TR-BC", 2)])      # 914
craft("F2_当日集中2", "15:26", "SZ", k_d2k, [("MF-2S", 3), ("TR-SP", 3), ("DP-ML", 2)])  # 1207 合计2121
craft("F2_当日集中3", "20:10", "DY", k_d2k, [("FC-AP", 2)])                    # 90 合计2211 仍>2000
# 边界：恰=2000
craft("F2边界_恰2000", "11:18", "DY", Kb("浙江", "宁波", 500, 40, 2.0, 0, "恰2000边界"),
      [("MF-2S", 4), ("MF-3O", 2), ("DP-ML", 4)])                                # 2000恰=不触发
# 干净F2：4笔恰=3×中位数合计2130>2000，单笔均不触发F1
k_d2kc = Kb("山东", "青岛", 350, 50, 2.5, 0, "当日集中采购对照")
for i, (hh, ch, items) in enumerate([
    ("09:05", "TM", [("MF-2S", 3)]), ("11:30", "DY", [("TR-BC", 3)]),
    ("14:15", "SZ", [("MF-2S", 3)]), ("17:40", "KS", [("FC-AP", 3)])]):        # 804+387+804+135=2130
    craft(f"F2干净第{i+1}笔", hh, ch, k_d2kc, items)

# ---------- F3 高频下单（近24h≥5） ----------
k_hf5 = Kb("江苏", "南京", 320, 60, 4.0, 0, "近24h恰5笔")
for i, (hh, ch, items) in enumerate([
    ("08:12", "TM", [("FC-AP", 2)]), ("10:35", "DY", [("BT-CR", 1)]),
    ("12:48", "SZ", [("TY-BS", 1)]), ("15:20", "KS", [("DP-ML", 1)]),
    ("19:44", "TM", [("MF-1S", 1)])]):
    craft(f"F3_HF5第{i+1}笔", hh, ch, k_hf5, items)
k_hf6 = Kb("浙江", "杭州", 410, 88, 5.5, 0, "近24h6笔")
for i, (hh, ch, items) in enumerate([
    ("09:05", "DY", [("FC-RC", 2)]), ("11:22", "TM", [("BT-SH", 1)]),
    ("13:36", "SZ", [("TY-SQ", 1)]), ("16:50", "KB", [("TR-SP", 1)]),
    ("20:15", "DY", [("DP-NB", 2)]), ("21:38", "KS", [("FC-SN", 1)])]):
    craft(f"F3_HF6第{i+1}笔", hh, ch, k_hf6, items)
k_hf4 = Kb("广东", "深圳", 280, 45, 3.0, 0, "近24h恰4笔边界")
for i, (hh, ch, items) in enumerate([
    ("09:30", "TM", [("FC-AP", 1)]), ("12:15", "DY", [("BT-CR", 1)]),
    ("15:42", "SZ", [("TY-BS", 1)]), ("18:05", "TM", [("DP-ML", 1)])]):
    craft(f"F3_HF4第{i+1}笔", hh, ch, k_hf4, items)
k_hf3 = Kb("四川", "成都", 150, 30, 6.0, 0, "近24h3笔")
for i, (hh, ch, items) in enumerate([
    ("10:10", "SZ", [("FC-RC", 1)]), ("14:25", "DY", [("BT-SH", 1)]),
    ("17:50", "TM", [("TY-SQ", 1)])]):
    craft(f"F3_HF3第{i+1}笔", hh, ch, k_hf3, items)

# ---------- F4 深夜集中（凌晨单≥3 且本单在00-06点） ----------
k_hf5n = Kb("山东", "青岛", 190, 52, 4.2, 0, "近24h5笔含凌晨3笔")
for i, (hh, ch, items) in enumerate([
    ("00:35", "DY", [("FC-AP", 1)]), ("02:18", "TM", [("BT-CR", 1)]),
    ("05:52", "SZ", [("TY-BS", 1)]), ("09:40", "KS", [("DP-ML", 1)]),
    ("20:22", "DY", [("FC-SN", 1)])]):
    craft(f"F4_HF5N第{i+1}笔", hh, ch, k_hf5n, items)
k_nt3 = Kb("江苏", "南京", 280, 35, 4.0, 0, "凌晨恰3笔")
craft("F4_NT3凌晨1", "01:12", "TM", k_nt3, [("FC-AP", 1)])
craft("F4_NT3凌晨2", "03:40", "DY", k_nt3, [("BT-CR", 1)])
craft("F4_NT3凌晨3", "05:58", "SZ", k_nt3, [("TY-BS", 1)], phone=PHONE_BLACK[3])  # +F5 → F4+F5=40人工边界
craft("F4_NT3白天", "10:30", "TM", k_nt3, [("DP-ML", 1)])
k_nt2 = Kb("浙江", "杭州", 320, 28, 2.0, 0, "凌晨恰2笔边界")
craft("F4_NT2凌晨1", "00:45", "DY", k_nt2, [("FC-RC", 1)])
craft("F4_NT2凌晨2", "04:20", "SZ", k_nt2, [("BT-SH", 1)])
craft("F4_NT2白天", "11:00", "TM", k_nt2, [("FC-AP", 1)])
k_nt4 = Kb("广东", "广州", 260, 22, 3.0, 0, "凌晨4笔")
for i, (hh, ch, items) in enumerate([
    ("00:20", "DY", [("FC-SN", 1)]), ("01:30", "TM", [("BT-BB", 1)]),
    ("03:15", "SZ", [("TY-SQ", 1)]), ("05:40", "KS", [("DP-NB", 1)]),
    ("12:00", "DY", [("FC-AP", 1)])]):
    craft(f"F4_NT4第{i+1}笔", hh, ch, k_nt4, items)
k_ntb = Kb("江苏", "南京", 240, 26, 3.0, 0, "时段边界买家")
craft("F4时段_0559", "05:59", "TM", k_ntb, [("FC-AP", 1)])   # 在时段内→F4
craft("F4时段_0600", "06:00", "DY", k_ntb, [("BT-CR", 1)])   # 不在时段→无F4
craft("F4时段_凌晨3", "02:30", "SZ", k_ntb, [("TY-BS", 1)])  # 凑足凌晨3笔
craft("F4时段_凌晨4", "03:00", "TM", k_ntb, [("FC-RC", 1)])  # 凑足凌晨4笔

# ---------- F5 名单命中 ----------
craft("F5_手机黑名单", "10:15", "TM", Kb(), [("DP-ML", 1)], phone=PHONE_BLACK[0])
craft("F5_IP黑名单", "11:30", "DY", Kb(), [("FC-AP", 2)], ip=IP_BLACK[0])
craft("F5_设备黑名单", "14:05", "SZ", Kb(), [("TY-BS", 1)], dev=DEV_BLACK[0])
craft("F5_BIN可疑段", "16:20", "TM", Kb(), [("MF-1S", 1)], pay="银行卡", bin6=BIN_SUSPECT[0])
craft("F5对照_干净", "09:50", "DY", Kb(), [("BT-CR", 1)])

# ---------- F6 地理·异地收货 ----------
craft("F6_异地收货", "10:40", "TM", Kb(), [("MF-2S", 1), ("FC-AP", 2)], ship=("广东", "广州"))   # 358
craft("F6_异地收货2", "13:15", "DY", Kb("浙江", "杭州", 380, 28, 4.0, 0), [("DP-PT", 2), ("MF-1S", 1)], ship=("四川", "成都"))  # 434
craft("F6边界_恰300", "15:30", "SZ", Kb("广东", "深圳", 290, 22, 2.5, 0), [("DP-PT", 2), ("DP-ML", 1), ("TY-BS", 1)], ship=("湖北", "武汉"))  # 300恰
craft("F6_异地309", "17:45", "TM", Kb("山东", "青岛", 510, 19, 6.0, 0), [("DP-PT", 3), ("FC-AP", 1)], ship=("湖南", "长沙"))  # 309

# ---------- F7 地理·高风险区域 ----------
craft("F7_高风险区瑞丽", "11:00", "DY", Kb(), [("MF-2S", 1)], ship=("云南", "瑞丽市"))        # 268
craft("F7_高风险区东兴", "14:20", "TM", Kb(), [("TR-SP", 3)], ship=("广西", "东兴市"))  # 267
craft("F7边界_恰200", "16:35", "SZ", Kb(), [("DP-PT", 1), ("TY-BS", 2)], ship=("云南", "瑞丽市"))  # 200恰
craft("F7_高风险区二连浩特", "19:10", "KB", Kb(), [("TR-BC", 2)], ship=("内蒙古", "二连浩特市"))  # 258

# ---------- F8 支付·可疑支付凭证 ----------
craft("F8_COD货到付款", "10:50", "OFF", Kb(), [("DP-ML", 2)], pay="货到付款")
craft("F8_预付卡BIN", "13:25", "TM", Kb(), [("FC-AP", 3)], pay="银行卡", bin6=BIN_PREPAID[0])
craft("F8_一次性虚拟账户", "15:55", "SZ", Kb(), [("BT-CR", 1)], pay="微信支付", acct="一次性虚拟账户")
craft("F8对照_正常支付", "09:35", "DY", Kb(), [("TY-BS", 1)], pay="抖音支付")

# ---------- F9 历史·拒付或高退款 ----------
k_rf1 = Kb("湖北", "武汉", 800, 66, 22.0, 1, "拒付1笔")
craft("F9_拒付1笔", "10:05", "TM", k_rf1, [("DP-ML", 1)])
k_rf2 = Kb("湖南", "长沙", 640, 58, 20.1, 0, "退款率20.1%")
craft("F9_退款率20.1", "12:30", "DY", k_rf2, [("FC-AP", 1)])
k_rf3 = Kb("福建", "福州", 520, 50, 20.0, 0, "退款率恰20.0%边界")
craft("F9边界_恰20%", "14:45", "SZ", k_rf3, [("BT-CR", 1)])
k_rf4 = Kb("安徽", "合肥", 700, 44, 25.0, 1, "拒付+高退款")
craft("F9_拒付+高退款", "16:15", "TM", k_rf4, [("MF-1S", 1)])
k_rf5 = Kb("河北", "石家庄", 480, 39, 5.0, 0, "历史干净对照")
craft("F9对照_干净", "09:20", "DY", k_rf5, [("TY-BS", 1)])

# ---------- F10 历史·新客大额 ----------
k_nc6 = Kb("广东", "广州", 6, 1, 0.0, 0, "注册6天")
craft("F10_新客大额", "11:40", "TM", k_nc6, [("MF-1S", 1), ("DP-PT", 1)])   # 346>300
craft("F10_新客320", "17:25", "TM", k_nc6, [("DP-PT", 3), ("FC-AP", 1)])  # 309>300
k_nc7 = Kb("江苏", "南京", 7, 1, 0.0, 0, "注册恰7天边界")
craft("F10边界_注册恰7天", "13:55", "DY", k_nc7, [("MF-2S", 1), ("FC-AP", 2)])  # 358
k_nc6s = Kb("浙江", "杭州", 5, 1, 0.0, 0, "注册5天金额恰300边界")
craft("F10边界_金额恰300", "15:10", "SZ", k_nc6s, [("DP-PT", 2), ("DP-ML", 1), ("TY-BS", 1)])  # 300恰

# ---------- 评分组合：拦截（score≥70 或 RF-12） ----------
# SC1 F5+F9+F1=70 拦截（恰70边界）：cb买家+手机黑名单+安全座椅
k_sc1 = Kb("江苏", "南京", 500, 40, 24.0, 1, "拒付+黑名单组合")
craft("S拦截_F5F9F1_70", "10:20", "TM", k_sc1, [("TR-SE", 1)], phone=PHONE_BLACK[1])
# SC2 F5+F9+F7+F8=80 拦截+RF12：cb买家+IP黑名单+COD+高风险区>200（usual=云南省同省不触发F6）
k_sc2 = Kb("云南", "昆明", 600, 55, 22.0, 1, "拒付+名单+支付组合")
craft("S拦截_F5F9F7F8_80_RF12", "11:35", "OFF", k_sc2, [("MF-1S", 1)], ip=IP_BLACK[1],
      pay="货到付款", ship=("云南", "瑞丽市"))   # 258>200 F7; 省同→无F6; 奶粉258<804无F1
# SC3 F5+F9+F1+F8=85 拦截+RF12：cb买家+设备黑名单+婴儿车+COD
k_sc3 = Kb("浙江", "杭州", 450, 48, 21.0, 0, "高退款+名单组合")
craft("S拦截_F5F9F1F8_85_RF12", "13:50", "OFF", k_sc3, [("TR-ST", 1)], dev=DEV_BLACK[1],
      pay="货到付款")
# SC4 F3+F9+F1+F6=75 拦截：freq5买家+cb+异地奶粉大额
k_sc4 = Kb("江苏", "南京", 380, 70, 23.0, 1, "高频+拒付组合")
for i, (hh, ch, items) in enumerate([
    ("08:30", "TM", [("FC-AP", 1)]), ("10:15", "DY", [("BT-CR", 1)]),
    ("12:40", "SZ", [("TY-BS", 1)]), ("15:05", "KS", [("DP-ML", 1)]),
    ("18:20", "TM", [("MF-2S", 3), ("MF-1S", 1)])]):   # 第5笔1062>804 F1 + 异地? usual江苏 ship默认江苏→无F6
    craft(f"S拦截_F3F9F1_75第{i+1}笔", hh, ch, k_sc4, items, ship=("广东", "广州") if i == 4 else None)
# SC5 F1+F2+F3+F9+F10=95 拦截：终极组合买家（reg6+cb1+freq5+day2k+夜单）
k_sc5 = Kb("广东", "深圳", 5, 3, 30.0, 1, "新客+拒付+高频+集中")
for i, (hh, ch, items, kw) in enumerate([
    ("09:10", "TM", [("FC-AP", 2)], {}),
    ("11:25", "DY", [("BT-CR", 1)], {}),
    ("13:40", "SZ", [("TY-BS", 1)], {}),
    ("16:55", "KS", [("DP-ML", 1)], {}),
    ("20:30", "TM", [("MF-2S", 4), ("MF-3O", 2), ("TR-BC", 2)], {"ship": ("广东", "广州")})]):  # 1986 当日合计2239>2000→F2
    craft(f"S拦截_95第{i+1}笔", hh, ch, k_sc5, items, **kw)
# SC6 F5+F3+F8=70 拦截+RF12：freq5买家+IP黑名单+COD
k_sc6 = Kb("山东", "青岛", 350, 60, 4.0, 0, "高频+名单+支付")
for i, (hh, ch, items, kw) in enumerate([
    ("08:50", "TM", [("FC-AP", 1)], {}), ("10:30", "DY", [("BT-CR", 1)], {}),
    ("12:55", "SZ", [("TY-BS", 1)], {}), ("15:20", "KS", [("DP-ML", 1)], {}),
    ("19:05", "OFF", [("MF-1S", 1), ("FC-AP", 1)], {"ip": IP_BLACK[2], "pay": "货到付款"})]):  # 303>300 F6? usual山东 ship默认山东→无F6
    craft(f"S拦截_F5F3F8_70_RF12第{i+1}笔", hh, ch, k_sc6, items, **kw)
# SC7 F5+F9+F2+F10=80 拦截：reg6+cb+day2k+黑名单
k_sc7 = Kb("江苏", "南京", 6, 2, 28.0, 1, "新客+拒付+集中+名单")
craft("S拦截_F5F9F2F10_80a", "10:05", "TM", k_sc7, [("MF-2S", 1), ("TR-BC", 2)], phone=PHONE_BLACK[4])  # 526 无F1
craft("S拦截_F5F9F2F10_80b", "15:30", "SZ", k_sc7, [("MF-3O", 2), ("TR-BC", 2)])  # 914 合计1976<2000? 需>2000
# 修正：加第三笔使累计>2000
craft("S拦截_F5F9F2F10_80c", "20:15", "DY", k_sc7, [("MF-2S", 2), ("FC-AP", 3)])  # 671 合计2111>2000
# SC8 F3+F9+F1+F8=80 拦截：freq5+cb+COD+奶粉大额
k_sc8 = Kb("浙江", "杭州", 420, 65, 24.0, 1, "高频+拒付+支付")
for i, (hh, ch, items, kw) in enumerate([
    ("09:20", "TM", [("FC-AP", 1)], {}), ("11:45", "DY", [("BT-CR", 1)], {}),
    ("14:10", "SZ", [("TY-BS", 1)], {}), ("16:35", "KS", [("DP-ML", 1)], {}),
    ("19:50", "OFF", [("MF-2S", 3), ("MF-1S", 1)], {"pay": "货到付款"})]):  # 1062 F1+COD F8
    craft(f"S拦截_F3F9F1F8_80第{i+1}笔", hh, ch, k_sc8, items, **kw)

# ---------- 评分组合：人工审核（40≤score<70 或 RF-11升级） ----------
# M1 F5 alone=30 → RF-11人工
craft("M人工_F5_30", "09:45", "DY", Kb(), [("FC-AP", 2)], ip=IP_BLACK[3])
# M2 F9 alone=20 → RF-11人工
k_m2 = Kb("湖南", "长沙", 550, 42, 21.5, 0, "退款率21.5%")
craft("M人工_F9_20", "10:30", "TM", k_m2, [("BT-CR", 1)])
# M3 F9+F6=30 → RF-11人工
k_m3 = Kb("江苏", "南京", 480, 38, 22.0, 0, "高退款+异地")
craft("M人工_F9F6_30", "12:15", "SZ", k_m3, [("DP-PT", 2), ("FC-AP", 1)], ship=("四川", "成都"))  # 309>300
# M4 F5+F4=40 → 恰40人工（已在NT3凌晨3挂phone-black）
# M5 F5+F10=45 → 人工：nc6买家+手机黑名单+393
craft("M人工_F5F10_45", "18:40", "DY", k_nc6, [("MF-1S", 1), ("FC-AP", 2)], phone=PHONE_BLACK[5])  # 348>300
# M6 F3+F9+F6=55 → 人工：freq5+cb+异地
k_m6 = Kb("浙江", "杭州", 360, 58, 23.0, 1, "高频+拒付+异地")
for i, (hh, ch, items, kw) in enumerate([
    ("08:40", "TM", [("FC-AP", 1)], {}), ("10:55", "DY", [("BT-CR", 1)], {}),
    ("13:20", "SZ", [("TY-BS", 1)], {}), ("15:45", "KS", [("DP-ML", 1)], {}),
    ("18:10", "TM", [("MF-1S", 1), ("FC-AP", 1)], {"ship": ("湖北", "武汉")})]):  # 303>300 F6
    craft(f"M人工_F3F9F6_55第{i+1}笔", hh, ch, k_m6, items, **kw)
# M7 F5+F1=50 → 人工：黑名单+安全座椅
craft("M人工_F5F1_50", "11:55", "DY", Kb(), [("TR-SE", 1)], dev=DEV_BLACK[3])
# M8 F3+F9+F10=60 → 人工：reg6+cb+freq5+>300
k_m8 = Kb("广东", "广州", 6, 4, 26.0, 1, "新客+拒付+高频")
for i, (hh, ch, items, kw) in enumerate([
    ("09:00", "TM", [("FC-AP", 1)], {}), ("11:15", "DY", [("BT-CR", 1)], {}),
    ("13:30", "SZ", [("TY-BS", 1)], {}), ("15:50", "KS", [("DP-ML", 1)], {}),
    ("18:25", "TM", [("MF-1S", 1), ("FC-AP", 2)], {})]):  # 348>300 F10
    craft(f"M人工_F3F9F10_60第{i+1}笔", hh, ch, k_m8, items, **kw)
# M9 F5+F2+F7=60 → 人工：day2k+黑名单+高风险
k_m9 = Kb("云南", "昆明", 400, 55, 3.0, 0, "集中+名单+高风险")
craft("M人工_F5F2F7_60a", "10:05", "TM", k_m9, [("MF-2S", 1), ("TR-BC", 2)], phone=PHONE_BLACK[6], ship=("云南", "瑞丽市"))  # 526 无F1
craft("M人工_F5F2F7_60b", "15:30", "SZ", k_m9, [("MF-3O", 2), ("TR-BC", 2)])  # 914 合计1440
craft("M人工_F5F2F7_60c", "20:15", "DY", k_m9, [("MF-2S", 2), ("FC-AP", 3)])  # 671 合计2111>2000
# M10 F1+F9+F8=55 → 人工：cb+婴儿车+COD
k_m10 = Kb("江苏", "南京", 600, 50, 23.0, 1, "拒付+大额+支付")
craft("M人工_F1F9F8_55", "10:45", "OFF", k_m10, [("TR-ST", 1)], pay="货到付款")
# M11 F3+F1+F6=55 → 人工：freq5+奶粉大额+异地
k_m11 = Kb("江苏", "南京", 300, 55, 4.0, 0, "高频+异地大额")
for i, (hh, ch, items, kw) in enumerate([
    ("08:20", "TM", [("FC-AP", 1)], {}), ("10:40", "DY", [("BT-CR", 1)], {}),
    ("13:05", "SZ", [("TY-BS", 1)], {}), ("15:30", "KS", [("DP-ML", 1)], {}),
    ("18:55", "TM", [("MF-2S", 3), ("MF-1S", 1)], {"ship": ("广东", "广州")})]):  # 1062 F1+异地F6
    craft(f"M人工_F3F1F6_55第{i+1}笔", hh, ch, k_m11, items, **kw)
# M12 F9+F10+F7+F8=65 → 人工：reg6+refund+高风险+COD
k_m12 = Kb("云南", "昆明", 6, 2, 24.0, 0, "新客+高退款+高风险")
craft("M人工_F9F10F7F8_65", "16:45", "OFF", k_m12, [("MF-1S", 1), ("FC-AP", 2)], pay="货到付款", ship=("云南", "瑞丽市"))  # 348 奶粉<804无F1→65
# M13 F5+F4+F10=55 → 人工：reg6+凌晨+黑名单+>300
k_m13 = Kb("江苏", "南京", 5, 2, 0.0, 0, "新客+凌晨+名单")
craft("M人工_F5F4F10_55a", "02:10", "DY", k_m13, [("FC-AP", 1)], phone=PHONE_BLACK[7])
craft("M人工_F5F4F10_55b", "04:30", "SZ", k_m13, [("BT-CR", 1)])
craft("M人工_F5F4F10_55c", "01:50", "TM", k_m13, [("MF-1S", 1), ("FC-AP", 2)], phone=PHONE_BLACK[7])  # 348 F10+F5
# M14 F2+F3+F6=50 → 人工：day2k+freq5+异地
k_m14 = Kb("江苏", "苏州", 380, 65, 4.0, 0, "集中+高频+异地")
for i, (hh, ch, items, kw) in enumerate([
    ("09:00", "TM", [("FC-AP", 1)], {}), ("10:30", "DY", [("BT-CR", 1)], {}),
    ("12:00", "SZ", [("TY-BS", 1)], {}), ("14:30", "KS", [("DP-ML", 1)], {}),
    ("16:55", "TM", [("MF-2S", 3), ("MF-1S", 1)], {"ship": ("广东", "广州")}),   # 1062 F1 too!
    ("19:20", "DY", [("TR-BC", 2), ("FC-AP", 2)], {})]):                           # 258+90=348
    craft(f"M人工_F2F3F6_50第{i+1}笔", hh, ch, k_m14, items, **kw)
# M15 F1+F8+F7=50 → 人工：婴儿车+COD+高风险
k_m15 = Kb("云南", "昆明", 350, 30, 3.0, 0, "大额+支付+高风险")
craft("M人工_F1F8F7_50", "15:50", "OFF", k_m15, [("TR-ST", 1)], pay="货到付款", ship=("云南", "瑞丽市"))
# M16 F6+F7+F8+F10=55 → 人工：reg6+异地高风险+虚拟账户
k_m16 = Kb("江苏", "南京", 6, 2, 0.0, 0, "新客+异地高风险+支付")
craft("M人工_F6F7F8F10_55", "18:20", "SZ", k_m16, [("MF-1S", 1), ("FC-AP", 2)], pay="微信支付", acct="一次性虚拟账户", ship=("广西", "东兴市"))  # 348

# ---------- 评分组合：放行（score<40 且无RF-11） ----------
craft("P放行_F1_20", "10:10", "DY", Kb(), [("TR-SE", 1)])                        # 899>387 → F1
# P放行_F6_10
craft("P放行_F6_10", "11:25", "TM", Kb(), [("MF-1S", 1), ("FC-AP", 1)], ship=("江西", "南昌"))  # 303>300 异地, 奶粉<804无F1
# P放行_F7_15
craft("P放行_F7_15", "13:40", "DY", Kb(), [("MF-2S", 1)], ship=("辽宁", "丹东市"))  # 268>200 高风险
# P放行_F8_15
craft("P放行_F8_15", "15:55", "TM", Kb(), [("FC-SN", 1)], pay="银行卡", bin6=BIN_PREPAID[4])
# P放行_F10_15：nc6小额但>300 → 用393? 已用于M5。用nc6第三笔
k_nc6b = Kb("福建", "福州", 4, 1, 0.0, 0, "注册4天对照")
craft("P放行_F10_15", "09:15", "TM", k_nc6b, [("MF-1S", 1), ("FC-AP", 1)])  # 303>300 → F10 alone
# P放行_F1F6_30：奶粉大额+异地
craft("P放行_F1F6_30", "16:55", "DY", Kb(), [("MF-2S", 3), ("MF-1S", 1)], ship=("贵州", "贵阳"))  # 1062
# P放行_F6F7_25：异地+高风险区>300（TR-BC×3=387 恰=387不触发F1）
craft("P放行_F6F7_25", "18:10", "TM", Kb("山东", "青岛", 400, 30, 3.0, 0), [("TR-BC", 3)], ship=("新疆", "霍尔果斯市"))  # 387
# P放行_F8F10_30：nc6b+COD+>300
craft("P放行_F8F10_30", "20:25", "OFF", k_nc6b, [("MF-1S", 1), ("FC-AP", 2)], pay="货到付款")  # 348
# P放行_F4F10_25：nc6凌晨单+>300 → 需凌晨时段但night_orders<3? nc6只有3-4笔白天单→night=0→F4不触发
# 改：用k_m13凌晨买家? 已有F5。新建凌晨新客买家
k_p4 = Kb("江苏", "南京", 5, 2, 0.0, 0, "新客+凌晨")
craft("P放行_F4F10a", "01:20", "DY", k_p4, [("FC-AP", 1)])
craft("P放行_F4F10b", "03:45", "SZ", k_p4, [("BT-CR", 1)])
craft("P放行_F4F10c", "05:30", "TM", k_p4, [("MF-1S", 1), ("FC-AP", 1)])  # 303>300 F10+F4? night=3→F4需本单凌晨→03:45/05:30/01:20都是凌晨→night_orders=3→F4触发
# P放行_F7F8_30：高风险+COD+>200≤300（奶粉258）
craft("P放行_F7F8_30", "22:15", "TM", Kb(), [("MF-1S", 1)], pay="货到付款", ship=("云南", "瑞丽市"))  # 258
# P放行_F2F6_25：day2k+异地>300
craft("P放行_F2F6_25", "10:55", "DY", k_d2k, [("MF-1S", 1), ("FC-AP", 2)], ship=("河南", "郑州"))  # 348

# ============ 九、特征计算 ============
buyer_day_sum = {}
for o in ORDERS:
    buyer_day_sum[o["buyer_key"]] = buyer_day_sum.get(o["buyer_key"], 0.0) + o["goods_paid"]

buyer_orders_24h = {}
buyer_night_24h = {}
for o in ORDERS:
    buyer_orders_24h[o["buyer_key"]] = buyer_orders_24h.get(o["buyer_key"], 0) + 1
    if o["hour"] in NIGHT_HOURS:
        buyer_night_24h[o["buyer_key"]] = buyer_night_24h.get(o["buyer_key"], 0) + 1

for bk, b in BUYERS.items():
    b["orders_24h"] = buyer_orders_24h.get(bk, 0)
    b["night_orders_24h"] = buyer_night_24h.get(bk, 0)


def features_of(o):
    b = BUYERS[o["buyer_key"]]
    f = {}
    f["F1"] = o["goods_paid"] > CAT_MEDIAN[o["main_cat"]] * 3
    f["F2"] = buyer_day_sum[o["buyer_key"]] > 2000.00
    f["F3"] = b["orders_24h"] >= 5
    f["F4"] = (o["hour"] in NIGHT_HOURS) and (b["night_orders_24h"] >= 3)
    f["F5"] = (o["phone"] in PHONE_BLACK or o["ip"] in IP_BLACK or
               o["dev"] in DEV_BLACK or
               (o["bin6"] != "—" and o["bin6"] in BIN_SUSPECT))
    f["F6"] = (o["prov"] != b["usual_prov"]) and (o["goods_paid"] > 300.00)
    f["F7"] = (f"{o['prov']}·{o['city']}" in RISK_REGION_SET) and (o["goods_paid"] > 200.00)
    f["F8"] = (o["pay"] == "货到付款" or o["acct"] == "一次性虚拟账户" or
               (o["bin6"] != "—" and o["bin6"] in BIN_PREPAID))
    f["F9"] = (b["cb"] >= 1) or (b["ref90"] > 20.0)
    f["F10"] = (b["reg"] < 7) and (o["goods_paid"] > 300.00)
    return f


def score_of(f):
    return min(sum(W_[k] for k, v in f.items() if v), SCORE_CAP)


def action_of(f, score):
    if score >= LV_BLOCK:
        return "自动拦截"
    if score >= LV_REVIEW or f["F5"] or f["F9"]:
        return "人工审核"
    return "放行"


for o in ORDERS:
    o["features"] = features_of(o)
    o["score"] = score_of(o["features"])
    o["action"] = action_of(o["features"], o["score"])
    o["forced"] = []
    if o["features"]["F5"] and o["features"]["F8"]:
        o["forced"].append("RF-12")
    if o["features"]["F5"] or o["features"]["F9"]:
        o["forced"].append("RF-11")

ORDERS.sort(key=lambda x: x["seq"])
N = len(ORDERS)
tot_goods = r2(sum(o["goods_paid"] for o in ORDERS))
tot_amt = r2(sum(o["total"] for o in ORDERS))
tot_goods_raw = sum(o["goods_paid"] for o in ORDERS)
tot_amt_raw = sum(o["total"] for o in ORDERS)

by_action = {}
for o in ORDERS:
    by_action.setdefault(o["action"], []).append(o)
act_stat = {a: (len(v), r2(sum(o["total"] for o in v))) for a, v in by_action.items()}

feat_stat = {}
for code, name, cat, formula, w in FEATURES:
    hit = [o for o in ORDERS if o["features"][code]]
    feat_stat[code] = dict(name=name, cat=cat, n=len(hit),
                           amt=r2(sum(o["total"] for o in hit)),
                           goods=r2(sum(o["goods_paid"] for o in hit)),
                           buyers=len({o["buyer_key"] for o in hit}))

# ============ 十、写 xlsx ============
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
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
    return hr


# 附件01 交易流水
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "交易流水"
hdr1 = ["订单号", "渠道", "下单时间", "买家ID", "商品明细", "主类目",
        "商品金额(元)", "优惠金额(元)", "商品实付金额(元)", "运费(元)", "订单总额(元)",
        "收货省", "收货市", "收货手机号", "支付方式", "支付卡BIN前6位",
        "支付账号类型", "设备指纹", "登录IP", "订单状态"]
rows1 = [[o["order_no"], o["ch_name"], o["time"], o["buyer_id"], o["item_str"], o["main_cat"],
          o["goods"], o["discount"], o["goods_paid"], o["ship_fee"], o["total"],
          o["prov"], o["city"], o["phone"], o["pay"], o["bin6"], o["acct"],
          o["dev"], o["ip"], "已支付"] for o in ORDERS]
write_sheet(ws, f"{BRAND} 交易流水明细（批次日{BATCH_DATE}，日快照{SNAP_TS}，{WEEK_NOTE}）",
            hdr1, rows1, [16, 10, 15, 12, 30, 9, 11, 11, 13, 9, 11, 10, 12, 13, 10, 12, 12, 14, 15, 9],
            notes=[f"口径：①本表为{BATCH_DATE}全天全渠道成交交易{N}笔；②商品实付金额=商品金额−优惠金额（不含运费）；"
                   f"订单总额=商品实付+运费（满{FREE_SHIP_AMT:.0f}元包邮否则{SHIP_FEE:.0f}元）；"
                   "③特征判定所需买家画像见附件02、规则见附件03、名单见附件04、常规期基线见附件05，"
                   "所有特征/评分/分级须由本表+附件02~05自行计算，不得虚构。"])
wb.save(os.path.join(ATT, "附件01_交易流水明细.xlsx"))

# 附件02 买家历史行为库
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "买家行为库"
hdr2 = ["买家ID", "常用收货省", "常用收货市", "注册天数", "近30天订单数",
        "近24h订单数", "近24h凌晨单数(00-06点)", "近90天退款率(%)", "近90天拒付笔数",
        "会员等级", "风险标记", "备注"]
rows2 = [[b["buyer_id"], b["usual_prov"], b["usual_city"], b["reg"], b["o30"],
          b["orders_24h"], b["night_orders_24h"], b["ref90"], b["cb"],
          b["vip"], b["risk"], b["note"]] for b in sorted(BUYERS.values(), key=lambda x: x["buyer_id"])]
write_sheet(ws, f"买家历史行为库（{len(BUYERS)}个买家，统计截至快照{SNAP_TS}）",
            hdr2, rows2, [12, 10, 12, 10, 12, 12, 18, 14, 14, 10, 10, 22],
            notes=["口径：①注册天数=注册日至2026-03-17；②近24h订单数/凌晨单数=2026-03-16批次日全天计数"
                   "（快照时点前24小时即批次窗口）；③近90天退款率=近90天退款订单÷该买家近90天订单总数×100%；"
                   "④近90天拒付笔数=近90天拒付成功笔数；⑤常用收货省/市=近90天收货地址众数。"])
wb.save(os.path.join(ATT, "附件02_买家历史行为库.xlsx"))

# 附件03 风险特征与评分规则
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "风险特征规则"
hdr3 = ["feature_code", "特征名称", "所属类别", "计算公式/判定条件", "权重分", "说明"]
rows3 = [[c, n, cat, formula, w, "命中即计入风险评分"] for c, n, cat, formula, w in FEATURES]
rows3 += [
    ["RF-11", "强制人工审核", "强制规则",
     "F5名单命中 或 F9历史拒付/高退款 任一命中 → 最低进入人工审核（即使评分<40）", "—",
     "优先级高于评分分级LV-01~03"],
    ["RF-12", "强制自动拦截", "强制规则",
     "F5名单命中 且 F8可疑支付凭证 同时命中 → 直接自动拦截（覆盖评分分级）", "—",
     "优先级最高，名单+支付双重命中从严"],
    ["LV-01", "自动拦截", "分级规则", "风险评分 ≥70", "—", "拦截交易并通知风控/客服"],
    ["LV-02", "人工审核", "分级规则", "40≤评分<70，或RF-11/RF-12触发", "—", "转人工审核队列"],
    ["LV-03", "放行", "分级规则", "评分<40且RF-11/RF-12均未触发", "—", "正常履约"],
]
write_sheet(ws, "交易风险特征与评分规则（F1~F10/RF-11/RF-12/LV-01~03）",
            hdr3, rows3, [12, 22, 10, 60, 8, 26],
            notes=[f"口径：①风险评分=Σ命中特征权重，封顶{SCORE_CAP}分；②权重合计{sum(W_.values())}分；"
                   "③判定边界按公式原文开闭区间（>、≥、<、≤以公式为准，恰=阈值不触发>与<项）；"
                   "④深夜/凌晨时段=00:00~05:59；⑤近24h=2026-03-16批次日全天（快照前24小时）。"])
ws2 = wb.create_sheet("类目金额基线")
rows3b = [[c, CAT_MEDIAN[c], r2(CAT_MEDIAN[c] * 3), f">{r2(CAT_MEDIAN[c]*3):.2f}"] for c in CATEGORIES]
write_sheet(ws2, "类目常规期金额基线（F1判定基准，常规期30天口径）",
            ["主类目", "类目中位数(元)", "F1触发阈值(3×中位数)", "F1判定"], rows3b, [12, 14, 20, 14],
            notes=["口径：类目中位数=常规期（2026-02-14~03-16）该类目成交订单商品实付金额中位数；"
                   "主类目=订单商品金额最高SKU所属类目；F1判定商品实付金额（优惠后，不含运费）。"])
ws3 = wb.create_sheet("金额阈值速查")
rows3c = [
    ["F1", "商品实付 vs 3×类目中位数", ">阈值", "恰=阈值不触发"],
    ["F2", "买家当日累计商品实付", "> ¥2,000.00", "恰2000不触发"],
    ["F3", "买家近24h订单数", "≥5", "恰4不触发/恰5触发"],
    ["F4", "近24h凌晨单数", "≥3", "恰2不触发/恰3触发"],
    ["F6", "异地收货商品实付", "> ¥300.00", "恰300不触发"],
    ["F7", "高风险区商品实付", "> ¥200.00", "恰200不触发"],
    ["F8", "支付方式=货到付款", "命中即触发", "—"],
    ["F9", "近90天退款率", ">20.0%", "恰20.0%不触发"],
    ["F9", "近90天拒付笔数", "≥1", "1笔即触发"],
    ["F10", "注册天数", "<7", "恰7天不触发"],
    ["F10", "新客商品实付", "> ¥300.00", "恰300不触发"],
    ["评分", "自动拦截", "≥70", "恰70触发"],
    ["评分", "人工审核", "≥40", "恰40触发"],
]
write_sheet(ws3, "金额与计数阈值速查（边界口径）",
            ["特征", "判定项", "阈值/条件", "边界说明"], rows3c, [8, 24, 16, 26])
wb.save(os.path.join(ATT, "附件03_交易风险特征与评分规则.xlsx"))

# 附件04 黑名单与可疑名单库
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "收货手机号黑名单"
write_sheet(ws, "收货手机号黑名单（常规期名单版本V2026-03-R1）",
            ["list_type", "value", "source", "added_date", "note"],
            [["手机号黑名单", p, "风控运营", "2026-03-01", "近30天欺诈关联手机号"] for p in PHONE_BLACK],
            [12, 14, 12, 12, 24])
ws2 = wb.create_sheet("IP黑名单")
write_sheet(ws2, "登录IP黑名单",
            ["list_type", "value", "source", "added_date", "note"],
            [["IP黑名单", ip, "设备指纹引擎", "2026-02-28", "近30天欺诈关联IP"] for ip in IP_BLACK],
            [10, 16, 14, 12, 22])
ws3 = wb.create_sheet("设备黑名单")
write_sheet(ws3, "设备指纹黑名单",
            ["list_type", "value", "source", "added_date", "note"],
            [["设备黑名单", d, "设备指纹引擎", "2026-02-26", "近30天欺诈关联设备"] for d in DEV_BLACK],
            [10, 16, 14, 12, 22])
ws4 = wb.create_sheet("卡BIN名单")
write_sheet(ws4, "卡BIN名单（前6位匹配）",
            ["list_type", "bin_prefix", "scheme", "risk_note"],
            [["可疑BIN段(F5)", p, "多品牌", "近30天拒付率>15%"] for p in BIN_SUSPECT] +
            [["预付卡/虚拟卡BIN段(F8)", p, "多品牌", "预付卡/虚拟卡高发段"] for p in BIN_PREPAID],
            [22, 12, 10, 24])
ws5 = wb.create_sheet("高风险收货区域")
write_sheet(ws5, "高风险收货区域名单（省·市）",
            ["risk_region", "province", "city", "risk_level", "note"],
            [[f"{p}·{c}", p, c, "高", "边境/涉诈高发区域，近90天欺诈率高于基线3倍"] for p, c in RISK_REGIONS],
            [20, 14, 16, 8, 34])
wb.save(os.path.join(ATT, "附件04_黑名单与可疑名单库.xlsx"))

# 附件05 常规期基线与名单版本台账
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "类目常规期基线"
rows5 = [[c, CAT_MEDIAN[c], f"{CAT_MEDIAN[c]:.2f}", "常规期30天(2026-02-14~03-16)"] for c in CATEGORIES]
write_sheet(ws, "类目常规期金额基线（F1/F2判定基准）",
            ["主类目", "类目中位数(元)", "F1阈值=3×中位数", "基线窗口"], rows5, [12, 16, 18, 30],
            notes=["口径：常规期=非大促、非节前冲量的正常交易日基线；类目中位数为近30天该类目成交订单商品实付金额中位数；"
                   "大促期（双11/618/年货节）另有峰值名单与金额正常化口径，本批次不适用。"])
ws2 = wb.create_sheet("名单版本台账")
write_sheet(ws2, "名单版本与生效台账",
            ["名单类别", "版本", "生效日期", "更新频率", "备注"],
            [["手机黑名单", "V2026-03-R1", "2026-03-01", "每日", "常规期版本"],
             ["IP黑名单", "V2026-03-R1", "2026-02-28", "每日", "常规期版本"],
             ["设备黑名单", "V2026-03-R1", "2026-02-26", "每日", "常规期版本"],
             ["卡BIN名单", "V2026-03-R1", "2026-03-01", "每周", "常规期版本"],
             ["高风险收货区域", "V2026-03-R1", "2026-03-01", "每月", "常规期版本"],
             ["大促专项名单", "V2026-11-P1", "2026-11-01", "大促期", "双11大促专项，本批次不适用"]],
            [14, 14, 12, 10, 26])
ws3 = wb.create_sheet("快照口径说明")
write_sheet(ws3, "批次快照口径说明",
            ["项目", "口径", "说明"],
            [["批次窗口", BATCH_DATE + " 00:00~23:59", "常规交易日全天全渠道成交交易"],
             ["快照时点", SNAP_TS, "T+1日初全量快照"],
             ["近24h口径", "2026-03-16 00:00~24:00", "快照前24小时=批次窗口"],
             ["近30天/近90天", "截至2026-03-17", "买家历史行为统计窗口"],
             ["常规期声明", WEEK_NOTE, "非大促、无金额正常化、无预售定金/直播引流特征"],
             ["名单版本", "V2026-03-R1（常规期）", "大促专项名单V2026-11-P1本批次不适用"]],
            [14, 30, 40])
wb.save(os.path.join(ATT, "附件05_常规期基线与名单版本台账.xlsx"))

# ============ 十一、写 deliverable ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "风险特征明细"
hdrD = ["订单号", "渠道", "下单时间", "买家ID", "主类目", "商品实付金额(元)",
        "F1金额偏离", "F2当日集中", "F3高频下单", "F4深夜集中", "F5名单命中",
        "F6异地收货", "F7高风险区", "F8可疑支付", "F9历史拒付", "F10新客大额",
        "风险评分", "强制规则", "分级处置", "命中特征"]
FORDER = ["F1", "F2", "F3", "F4", "F5", "F6", "F7", "F8", "F9", "F10"]
sorted_orders = sorted(ORDERS, key=lambda x: ({"自动拦截": 0, "人工审核": 1, "放行": 2}[x["action"]], -x["score"], x["seq"]))
rowsD = []
for o in sorted_orders:
    f = o["features"]
    hits = "+".join(k for k in FORDER if f[k]) or "无"
    rowsD.append([o["order_no"], o["ch_name"], o["time"], o["buyer_id"], o["main_cat"], o["goods_paid"]] +
                 ["是" if f[k] else "否" for k in FORDER] +
                 [o["score"], "+".join(o["forced"]) or "无", o["action"], hits])
hrD = write_sheet(ws, f"交易风险特征提取明细（{BATCH_DATE}批次，{N}笔）",
                  hdrD, rowsD, [16, 10, 15, 12, 9, 13] + [9] * 10 + [9, 10, 10, 16],
                  notes=[f"口径：特征F1~F10按附件03公式由附件01流水+附件02买家库+附件04名单判定；"
                         f"评分=Σ命中特征权重封顶{SCORE_CAP}；分级：≥{LV_BLOCK}自动拦截/{LV_REVIEW}~{LV_BLOCK-1}人工/<{LV_REVIEW}放行；"
                         "RF-11(F5或F9命中→最低人工)、RF-12(F5+F8→强制拦截)优先于评分分级。"])
for i, o in enumerate(sorted_orders):
    if o["action"] == "自动拦截":
        for c in range(1, len(hdrD) + 1):
            ws.cell(hrD + i, c).fill = openpyxl.styles.PatternFill("solid", fgColor="FCE4D6")

ws2 = wb.create_sheet("特征命中统计")
hdrS = ["feature_code", "特征名称", "所属类别", "权重", "命中笔数", "命中交易总额(元)",
        "命中商品实付(元)", "涉及买家数", "命中率", "金额占比"]
rowsS = []
for code, name, cat, formula, w in FEATURES:
    st = feat_stat[code]
    rowsS.append([code, name, cat, w, st["n"], st["amt"], st["goods"], st["buyers"],
                  f"{st['n']/N*100:.1f}%（分母=全部{N}笔）",
                  f"{st['amt']/tot_amt*100:.1f}%（分母=全部订单总额{tot_amt:.2f}元）"])
write_sheet(ws2, "特征命中统计（命中率/金额占比分母均为全部交易）",
            hdrS, rowsS, [10, 22, 10, 8, 9, 14, 15, 11, 24, 30])

ws3 = wb.create_sheet("分级处置汇总")
hdrA = ["处置动作", "交易笔数", "交易总额(元)", "占全部笔数", "占全部金额", "处置规则"]
rule_map = {"自动拦截": "LV-01 评分≥70 或 RF-12强制",
            "人工审核": "LV-02 40≤评分<70 或 RF-11升级",
            "放行": "LV-03 评分<40且RF-11/RF-12未触发"}
rowsA = [[a, act_stat[a][0], act_stat[a][1],
          f"{act_stat[a][0]/N*100:.1f}%（分母={N}笔）",
          f"{act_stat[a][1]/tot_amt*100:.1f}%（分母={tot_amt:.2f}元）",
          rule_map[a]] for a in ["自动拦截", "人工审核", "放行"] if a in act_stat]
write_sheet(ws3, "分级处置汇总",
            hdrA, rowsA, [10, 9, 13, 16, 18, 34])

ws4 = wb.create_sheet("处置队列")
hdrQ = ["处置队列", "订单号", "买家ID", "商品实付(元)", "风险评分", "命中特征", "强制规则", "处置动作", "处置时限"]
queue_rows = []
for o in sorted_orders:
    if o["action"] == "放行":
        continue
    f = o["features"]
    hits = "+".join(k for k in FORDER if f[k]) or "无"
    queue = "拦截队列" if o["action"] == "自动拦截" else "人工审核队列"
    sla = "即时拦截" if o["action"] == "自动拦截" else "48h内人工复核"
    queue_rows.append([queue, o["order_no"], o["buyer_id"], o["goods_paid"], o["score"], hits,
                       "+".join(o["forced"]) or "无", o["action"], sla])
write_sheet(ws4, "处置队列（拦截+人工审核，按风险评分降序）",
            hdrQ, queue_rows, [10, 16, 12, 13, 9, 18, 10, 10, 14],
            notes=["口径：处置队列=自动拦截+人工审核交易；放行交易不进入队列；"
                   "人工审核队列含RF-11强制升级与评分40~69分交易；拦截队列含评分≥70与RF-12强制拦截。"])

ws5 = wb.create_sheet("口径说明与复算索引")
rows5d = [
    ["批次窗口", BATCH_DATE + " 00:00~23:59", "常规交易日全天全渠道成交交易"],
    ["快照时点", SNAP_TS, "T+1日初全量快照"],
    ["特征判定", "F1~F10按附件03公式", "由附件01流水+附件02买家库+附件04名单计算"],
    ["评分", "Σ命中特征权重封顶100", f"权重合计{sum(W_.values())}，封顶{SCORE_CAP}"],
    ["分级", "≥70拦截/40~69人工/<40放行", "LV-01~03，RF-11/RF-12优先"],
    ["强制规则", "RF-11(F5或F9→最低人工)/RF-12(F5+F8→拦截)", "优先级高于评分分级"],
    ["金额口径", "商品实付=商品金额−优惠（不含运费）", "F1/F2/F6/F7/F10金额判定均用商品实付"],
    ["近24h口径", "2026-03-16批次日全天", "快照前24小时=批次窗口"],
    ["名单版本", "V2026-03-R1（常规期）", "大促专项名单本批次不适用"],
    ["复算索引", "明细/统计/处置三表可独立复算", "全部数字由附件01~05推导"],
]
write_sheet(ws5, "口径说明与复算索引",
            ["项目", "口径", "说明"], rows5d, [14, 34, 50])
wb.save(os.path.join(DEL, "交易风险特征提取报告.xlsx"))

# ============ 十二、stats.json ============
stats = {
    "tid": TID,
    "scene": "棉朵BloomBaby常规期全量交易特征工程：2026-03-16常规交易日快照批次，F1~F10六类特征判定+评分分级+RF强制规则+处置队列",
    "brand": BRAND,
    "batch_date": BATCH_DATE,
    "snapshot_ts": SNAP_TS,
    "window_note": WEEK_NOTE,
    "n_orders": N,
    "n_buyers": len(BUYERS),
    "n_bg_orders": N_BG,
    "n_craft_orders": len(CRAFT),
    "total_goods_paid": tot_goods,
    "total_order_amount": tot_amt,
    "channel_counts": {CHANNELS[k][0]: sum(1 for o in ORDERS if o["ch"] == k) for k in CH_KEYS},
    "cat_counts": {c: sum(1 for o in ORDERS if o["main_cat"] == c) for c in CATEGORIES},
    "feature_weights": {c: w for c, n, cat, f, w in FEATURES},
    "feature_hit_counts": {c: feat_stat[c]["n"] for c in feat_stat},
    "feature_hit_amounts": {c: feat_stat[c]["amt"] for c in feat_stat},
    "feature_hit_goods": {c: feat_stat[c]["goods"] for c in feat_stat},
    "feature_hit_buyers": {c: feat_stat[c]["buyers"] for c in feat_stat},
    "action_counts": {a: act_stat[a][0] for a in act_stat},
    "action_amounts": {a: act_stat[a][1] for a in act_stat},
    "action_rate_count": {a: round(act_stat[a][0] / N * 100, 1) for a in act_stat},
    "action_rate_amount": {a: round(act_stat[a][1] / tot_amt * 100, 1) for a in act_stat},
    "rf11_total": sum(1 for o in ORDERS if "RF-11" in o["forced"]),
    "rf11_upgrades": sum(1 for o in ORDERS if "RF-11" in o["forced"] and o["score"] < LV_REVIEW),
    "rf12_forced": sum(1 for o in ORDERS if "RF-12" in o["forced"]),
    "boundary_cases": {
        "F1_恰3倍中位数": [o["order_no"] for o in ORDERS if o.get("craft_tag", "").startswith("F1边界")],
        "F2_恰2000": [o["order_no"] for o in ORDERS if o.get("craft_tag", "").startswith("F2边界")],
        "F3_恰4/恰5": {"HF4_orders": sum(1 for o in ORDERS if o.get("craft_tag", "").startswith("F3_HF4")),
                     "HF5_orders": sum(1 for o in ORDERS if o.get("craft_tag", "").startswith("F3_HF5")),
                     "HF4_f3_hit": sum(1 for o in ORDERS if o.get("craft_tag", "").startswith("F3_HF4") and o["features"]["F3"]),
                     "HF5_f3_hit": sum(1 for o in ORDERS if o.get("craft_tag", "").startswith("F3_HF5") and o["features"]["F3"])},
        "F6_恰300": [o["order_no"] for o in ORDERS if o.get("craft_tag", "").startswith("F6边界")],
        "F7_恰200": [o["order_no"] for o in ORDERS if o.get("craft_tag", "").startswith("F7边界")],
        "F9_恰20%": [o["order_no"] for o in ORDERS if o.get("craft_tag", "").startswith("F9边界")],
        "F10_注册恰7天": [o["order_no"] for o in ORDERS if o.get("craft_tag", "").startswith("F10边界_注册")],
        "F10_金额恰300": [o["order_no"] for o in ORDERS if o.get("craft_tag", "").startswith("F10边界_金额")],
        "F4_时段0559_0600": [o["order_no"] for o in ORDERS if o.get("craft_tag", "").startswith("F4时段")],
        "score_恰40": [o["order_no"] for o in ORDERS if o["score"] == 40],
        "score_恰70": [o["order_no"] for o in ORDERS if o["score"] == 70],
    },
    "category_median": CAT_MEDIAN,
    "lists": {
        "phone_black": len(PHONE_BLACK), "ip_black": len(IP_BLACK),
        "dev_black": len(DEV_BLACK), "bin_suspect": len(BIN_SUSPECT),
        "bin_prepaid": len(BIN_PREPAID), "risk_regions": len(RISK_REGIONS),
    },
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as fp:
    json.dump(stats, fp, ensure_ascii=False, indent=1)

# ============ 十三、打印摘要 ============
print(f"{TID}: orders={N} buyers={len(BUYERS)} bg={N_BG} craft={len(CRAFT)} goods_paid={tot_goods:.2f} total={tot_amt:.2f}")
print("channel:", stats["channel_counts"])
print("cat:", stats["cat_counts"])
print("feature hits:", {c: feat_stat[c]["n"] for c in feat_stat})
print("feature amounts:", {c: feat_stat[c]["amt"] for c in feat_stat})
print("feature buyers:", {c: feat_stat[c]["buyers"] for c in feat_stat})
print("actions:", {a: (act_stat[a][0], act_stat[a][1]) for a in act_stat})
print("RF11:", stats["rf11_total"], "upgrades:", stats["rf11_upgrades"], "RF12:", stats["rf12_forced"])
print("boundary:", json.dumps(stats["boundary_cases"], ensure_ascii=False))
print("--- top orders ---")
for o in sorted_orders[:20]:
    f = o["features"]
    hits = "+".join(k for k in FORDER if f[k])
    print(f"  {o['order_no']} {o['action']} score={o['score']} hits={hits} amt={o['goods_paid']} buyer={o['buyer_key']} tag={o.get('craft_tag','')[:30]}")
