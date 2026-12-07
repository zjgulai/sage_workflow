#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037476783361828 筛选活动报名商品（棉朵BloomBaby 天猫双12母婴专场：72候选SKU×渠道单元多级规则筛选）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037476783361828"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ACTIVITY = "天猫双12 母婴专场"
DEADLINE = date(2026, 11, 27)          # 报名截止/筛选基准日
ACT_START, ACT_END = date(2026, 12, 10), date(2026, 12, 13)  # 活动期（20:00~次日00:00口径见附件）
COVER_DAYS = 7                          # 库存覆盖考核天数（活动期+履约缓冲）
# 递补优先级分参数：销量得分+毛利得分+库存得分（满分线/权重见总览参数区）
SALES_CAP, MARGIN_CAP, COV_CAP = 2000.0, 0.40, 14.0
SALES_W, MARGIN_W, COV_W = 50.0, 30.0, 20.0
CHANNELS = ["天猫旗舰店", "天猫超市", "天猫直播间"]
LIVE_CH = "天猫直播间"
CAT_ORDER = ["奶粉", "纸尿裤", "湿巾", "洗护", "辅食", "喂养器具"]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

# 类目参数：(类目, 代码, 入选配额, 活动毛利底线, 近90天退货率上限, 近90天品质投诉上限,
#           日常价区间, 近30天销量区间)
CATS = [
 ("奶粉",   "NP", 12, 0.18, 0.08, 4, 288.0, 468.0,  180, 1500),
 ("纸尿裤", "DC", 14, 0.15, 0.06, 4,  58.0, 188.0,  380, 3200),
 ("湿巾",   "WJ", 10, 0.20, 0.09, 5,  36.0, 128.0,  300, 2600),
 ("洗护",   "XH", 12, 0.22, 0.10, 5,  58.0, 198.0,  200, 1800),
 ("辅食",   "FB", 10, 0.25, 0.12, 6,  28.0,  92.0,  220, 2100),
 ("喂养器具","QJ",  9, 0.20, 0.07, 4,  38.0, 208.0,   140, 1300),
]
CAT = {c[0]: dict(zip(["name","code","quota","margin_floor","return_cap","complaint_cap",
                      "price_lo","price_hi","sales_lo","sales_hi"], c)) for c in CATS}

NAMES = {
"奶粉": ["棉朵BloomBaby 旗舰幼儿配方奶粉3段 900g罐装","棉朵BloomBaby 婴幼儿配方奶粉2段 800g听装",
 "棉朵BloomBaby 有机婴儿配方奶粉1段 750g","棉朵BloomBaby 幼儿配方奶粉3段 1200g大罐",
 "棉朵BloomBaby 孕产妇配方粉 400g盒装","棉朵BloomBaby 4-8岁儿童配方奶粉 900g",
 "棉朵BloomBaby 羊奶粉3段 800g","棉朵BloomBaby 无乳糖配方粉 900g",
 "棉朵BloomBaby 高钙配方奶粉3段 900g","棉朵BloomBaby 益生菌配方奶粉2段 750g",
 "棉朵BloomBaby 液态配方奶 200ml×12瓶","棉朵BloomBaby DHA藻油配方奶粉 900g"],
"纸尿裤": ["棉朵BloomBaby 云柔纸尿裤 NB码 40片","棉朵BloomBaby 云柔纸尿裤 M码 76片",
 "棉朵BloomBaby 云柔纸尿裤 L码 68片","棉朵BloomBaby 云柔纸尿裤 XL码 62片",
 "棉朵BloomBaby 云柔纸尿裤 XXL码 58片","棉朵BloomBaby 夜用纸尿裤 XL码 44片",
 "棉朵BloomBaby 裤型纸尿裤 L码 48片","棉朵BloomBaby 透气纸尿裤 M码 80片",
 "棉朵BloomBaby 超薄纸尿裤 XL码 66片","棉朵BloomBaby 学步裤 XL码 38片",
 "棉朵BloomBaby 加大码纸尿裤 XXL码 52片","棉朵BloomBaby 敏感肌纸尿裤 L码 64片"],
"湿巾": ["棉朵BloomBaby 纯棉婴儿湿巾 80抽×6包","棉朵BloomBaby 特厚婴儿湿巾 100抽×4包",
 "棉朵BloomBaby 便携婴儿湿巾 30抽×10包","棉朵BloomBaby 加厚干巾湿巾 120抽×3包",
 "棉朵BloomBaby 婴儿手口湿巾 60抽×5包","棉朵BloomBaby 特厚绒毛巾湿巾 90抽×4包",
 "棉朵BloomBaby 除菌婴儿湿巾 50抽×8包","棉朵BloomBaby 水润洁面巾 70抽×4包",
 "棉朵BloomBaby 新生儿湿巾 40抽×6包","棉朵BloomBaby 旅行装湿巾 25抽×12包",
 "棉朵BloomBaby 母婴通用湿巾 200抽大包","棉朵BloomBaby 护臀湿巾 80抽×4包"],
"洗护": ["棉朵BloomBaby 婴儿洗发沐浴二合一 400ml","棉朵BloomBaby 温和婴儿洗发水 500ml",
 "棉朵BloomBaby 婴儿保湿润肤乳 300ml","棉朵BloomBaby 婴儿润肤霜 50g罐装",
 "棉朵BloomBaby 婴儿痱子粉 100g盒装","棉朵BloomBaby 婴儿面霜 60g",
 "棉朵BloomBaby 山茶花婴儿洗发水 300ml","棉朵BloomBaby 牛奶婴儿沐浴露 500ml",
 "棉朵BloomBaby 婴儿防晒霜 60ml","棉朵BloomBaby 婴儿润肤露 200ml",
 "棉朵BloomBaby 奶瓶清洁剂 250ml","棉朵BloomBaby 婴儿洗发露 350ml"],
"辅食": ["棉朵BloomBaby 婴儿米粉 3段 300g盒","棉朵BloomBaby 混合蔬菜泥 100g×5袋",
 "棉朵BloomBaby 胡萝卜泥 120g×4袋","棉朵BloomBaby 苹果泥 100g×5袋",
 "棉朵BloomBaby 香蕉泥 90g×6袋","棉朵BloomBaby 肉沫粥 200g×3盒",
 "棉朵BloomBaby 鳕鱼泥 100g×4袋","棉朵BloomBaby 南瓜泥 110g×4袋",
 "棉朵BloomBaby 土豆泥 100g×5袋","棉朵BloomBaby 蓝莓果泥 80g×5袋",
 "棉朵BloomBaby 溶豆 30g×4盒","棉朵BloomBaby 婴儿米糊 250g×2盒"],
"喂养器具": ["棉朵BloomBaby PPSU奶瓶 240ml宽口","棉朵BloomBaby 防胀气奶瓶 300ml",
 "棉朵BloomBaby 硅胶奶嘴 0-6月S码","棉朵BloomBaby 宽口奶瓶 150ml",
 "棉朵BloomBaby 吸管杯 240ml防漏","棉朵BloomBaby 辅食碗 300ml吸盘",
 "棉朵BloomBaby 硅胶围兜 2只装","棉朵BloomBaby 餐盘叉勺套装 5件",
 "棉朵BloomBaby 奶瓶消毒器 折叠款","棉朵BloomBaby 恒温暖奶器 600ml",
 "棉朵BloomBaby 辅食研磨碗 手动","棉朵BloomBaby 学饮杯 200ml双把手"],
}
SPECS = {
"奶粉": ["900g/罐","800g/听","750g/罐","1200g/罐","400g/盒","900g/罐","800g/罐","900g/罐","900g/罐","750g/罐","200ml×12瓶","900g/罐"],
"纸尿裤": ["40片/包","76片/包","68片/包","62片/包","58片/包","44片/包","48片/包","80片/包","66片/包","38片/包","52片/包","64片/包"],
"湿巾": ["80抽×6","100抽×4","30抽×10","120抽×3","60抽×5","90抽×4","50抽×8","70抽×4","40抽×6","25抽×12","200抽","80抽×4"],
"洗护": ["400ml","500ml","300ml","50g","100g","60g","300ml","500ml","60ml","200ml","250ml","350ml"],
"辅食": ["300g/盒","100g×5","120g×4","100g×5","90g×6","200g×3","100g×4","110g×4","100g×5","80g×5","30g×4","250g×2"],
"喂养器具": ["240ml","300ml","0-6月S码","150ml","240ml","300ml","2只装","5件套","折叠款","600ml","手动款","200ml"],
}
# 渠道在售计划：按SKU全局序号%5取模
PLAN = {0:["天猫旗舰店"],1:["天猫旗舰店","天猫超市"],2:["天猫旗舰店","天猫超市",LIVE_CH],
        3:["天猫旗舰店",LIVE_CH],4:["天猫超市"]}
# 特殊SKU覆盖（其余字段仍走生成规则）
QUAL_BAD = {"NP-03":"旗舰店授权过期","DC-05":"类目资质未覆盖","WJ-08":"平台扣分待整改",
            "FB-02":"旗舰店授权过期","QJ-11":"类目资质未覆盖"}
LIVE_BAD = {"DC-02","WJ-04","XH-02","FB-05","QJ-03","NP-08"}   # 直播间未报备（仅当在售含直播间时生效）
DISABLED = {"NP-10":"清仓临期品","DC-03":"买赠搭赠品","WJ-05":"定制订单款",
            "XH-12":"平台抽检不合格临时禁售","FB-09":"临期食品禁售"}
# 单元级覆盖：(sku_id,渠道) -> dict
# price_mode: "nodiscount"=活动价=日常价; "belowfloor"=活动价=平台最低价-1.00
PRICE_BAD = [("NP-02","天猫超市","nodiscount"),("DC-04","天猫旗舰店","nodiscount"),
             ("FB-04","天猫超市","nodiscount"),
             ("NP-05","天猫超市","belowfloor"),("WJ-04","天猫超市","belowfloor"),
             ("XH-03","天猫直播间","belowfloor"),("FB-06","天猫直播间","belowfloor"),
             ("QJ-02","天猫超市","belowfloor"),("DC-09","天猫旗舰店","belowfloor"),
             ("WJ-11","天猫超市","belowfloor")]
STOCK_BAD = [("NP-08","天猫旗舰店"),("DC-02","天猫旗舰店"),("WJ-07","天猫旗舰店"),
             ("XH-05","天猫旗舰店"),("FB-11","天猫旗舰店"),("QJ-08","天猫旗舰店")]
MARGIN_BAD = [("NP-11","天猫旗舰店"),("DC-08","天猫超市"),("WJ-09","天猫旗舰店"),
              ("XH-07","天猫旗舰店"),("FB-03","天猫旗舰店"),("QJ-10","天猫超市"),
              ("WJ-12","天猫旗舰店"),("FB-02","天猫超市")]

# ---------- SKU 与单元生成 ----------
SKUS, UNITS = [], []
for ci, cname in enumerate(CAT_ORDER):
    p = CAT[cname]
    for i in range(12):
        sid = f"{p['code']}-{i+1:02d}"
        gidx = ci * 12 + i
        plan = PLAN[gidx % 5]
        price = round(p["price_lo"] + ((i * 47 + ci * 13) % 100) / 100 * (p["price_hi"] - p["price_lo"]), 2)
        ratio = 0.52 + ((i * 31 + ci * 7) % 15) / 100          # 成本/日常价 0.52~0.66
        cost = round(price * ratio, 2)
        sales30 = p["sales_lo"] + ((i * 53 + ci * 11) % (p["sales_hi"] - p["sales_lo"]))
        margin30 = round(0.16 + ((i * 37 + ci * 5) % 27) / 100, 4)
        return_rate = round(0.01 + ((i * 19 + ci * 3) % 55) / 1000, 4)   # 1.0%~6.5%
        complaint = (i * 5 + ci * 2) % 6                        # 0~5 件
        qual = QUAL_BAD.get(sid, "资质有效")
        dis = "是" if sid in DISABLED else "否"
        dreason = DISABLED.get(sid, "")
        live = ("未报备" if sid in LIVE_BAD else "已报备") if LIVE_CH in plan else "不适用"
        skus = dict(id=sid, name=NAMES[cname][i], cat=cname, spec=SPECS[cname][i],
                    plan=plan, daily=price, cost=cost, sales30=sales30, margin30=margin30,
                    return_rate=return_rate, complaint=complaint, qual=qual,
                    disabled=dis, dreason=dreason, live=live, gidx=gidx)
        SKUS.append(skus)
        for ch in plan:
            ui = len(UNITS)
            af = 0.84 + ((ui * 37) % 11) / 100                  # 活动价/日常价 0.84~0.94
            act = round(price * af, 2)
            fl = 0.76 + ((ui * 29) % 8) / 100                   # 平台最低价/日常价 0.76~0.83
            floor = round(price * fl, 2)
            daily_avg = sales30 / 30.0
            cov_t = 6.0 + ((ui * 19) % 23)                      # 目标覆盖 6~28 天
            stock = int(round(daily_avg * cov_t))
            UNITS.append(dict(key=f"{sid}|{ch}", sku=sid, cat=cname, ch=ch, act=act,
                              floor=floor, stock=stock, uidx=ui))
assert len(SKUS) == 72 and len(UNITS) == 129, (len(SKUS), len(UNITS))
SMAP = {s["id"]: s for s in SKUS}
assert len(LIVE_BAD & {s["id"] for s in SKUS if LIVE_CH in s["plan"]}) >= 5

# ---------- 单元级覆盖 ----------
price_map = {(s, c): m for s, c, m in PRICE_BAD}
stock_set = {(s, c) for s, c in STOCK_BAD}
margin_set = {(s, c) for s, c in MARGIN_BAD}
for u in UNITS:
    s = SMAP[u["sku"]]
    mode = price_map.get((u["sku"], u["ch"]))
    if mode == "nodiscount":
        u["act"] = s["daily"]
    elif mode == "belowfloor":
        u["act"] = round(u["floor"] - 1.00, 2)
    if (u["sku"], u["ch"]) in stock_set:
        u["stock"] = int(round((s["sales30"] / 30.0) * 4.2))
    if (u["sku"], u["ch"]) in margin_set:
        u["act"] = round(s["cost"] * 1.10, 2)
        u["floor"] = round(s["daily"] * 0.60, 2)
for spec in PRICE_BAD + [(s, c) for s, c in STOCK_BAD] + [(s, c) for s, c in MARGIN_BAD]:
    assert any(u["sku"] == spec[0] and u["ch"] == spec[1] for u in UNITS), spec
# 覆盖单元不得同时出现在两个价格/库存/毛利覆盖中（margin与price可同单元但此处保持互斥便于判读）
seen = Counter()
for u in UNITS:
    for grp, coll in (("price", price_map), ("stock", {(s, c): 1 for s, c in STOCK_BAD}), ("margin", {(s, c): 1 for s, c in MARGIN_BAD})):
        if (u["sku"], u["ch"]) in coll: seen[(u["sku"], u["ch"])] += 1
dups = [k for k, v in seen.items() if v > 1]
print("override_dups:", dups)

# ---------- 边界修复：覆盖天数距7天阈值≥0.5天，避免临界判定 ----------
for u in UNITS:
    s = SMAP[u["sku"]]
    da = s["sales30"] / 30.0
    cov0 = u["stock"] / da
    if 6.5 < cov0 < 7.5:
        u["stock"] = int(round(da * (6.5 if cov0 < 7 else 7.5)))

# ---------- 规则判定（Python镜像，与交付物公式同口径） ----------
def eval_unit(u):
    s, cp = SMAP[u["sku"]], CAT[u["cat"]]
    daily_avg = s["sales30"] / 30.0
    cover = u["stock"] / daily_avg if daily_avg > 0 else 0.0
    margin = (u["act"] - s["cost"]) / u["act"] if u["act"] > 0 else 0.0
    r1 = "命中" if (s["qual"] == "资质有效" and (u["ch"] != LIVE_CH or s["live"] == "已报备")) else "未命中"
    r2 = "命中" if s["disabled"] == "否" else "未命中"
    r3 = "命中" if (u["act"] < s["daily"] and u["act"] >= u["floor"]) else "未命中"
    r4 = "命中" if cover >= COVER_DAYS else "未命中"
    r5 = "命中" if margin >= cp["margin_floor"] else "未命中"
    r6 = "命中" if (s["return_rate"] <= cp["return_cap"] and s["complaint"] <= cp["complaint_cap"]) else "未命中"
    base = (min(s["sales30"] / SALES_CAP, 1) * SALES_W
            + min(margin / MARGIN_CAP, 1) * MARGIN_W
            + min(cover / COV_CAP, 1) * COV_W)
    score = xl_round(base, 4)                      # 展示用递补分（4位小数）
    # 排序键=得分×1e7取整×1000+(999-单元序号)：整数值全局唯一，同分时单元序号小者优先
    skey = xl_round(base * 10000000, 0) * 1000 + (999 - u["uidx"])
    sales_est = xl_round(u["act"] * daily_avg * min(cover, COVER_DAYS), 2)
    return dict(cover=cover, margin=margin, base=base, score=score, skey=skey,
                r=[r1, r2, r3, r4, r5, r6],
                sales_est=sales_est, eligible=all(x == "命中" for x in [r1, r2, r3, r4, r5, r6]))
for u in UNITS:
    u.update(eval_unit(u))

# 类目内名次：仅对资格通过（R1-R6全命中）单元按递补排序键降序排名
for cat in CAT_ORDER:
    elig = [u for u in UNITS if u["cat"] == cat and u["eligible"]]
    ranked = sorted(elig, key=lambda x: -x["skey"])
    for rank, u in enumerate(ranked, 1):
        u["rank"] = rank
    keys = [u["skey"] for u in elig]
    assert len(set(keys)) == len(keys), (cat, "key tie among eligible")
    for u in UNITS:
        if u["cat"] == cat and not u["eligible"]:
            u["rank"] = 0
# ---------- 最终判定（与交付物公式同口径） ----------
def judge_unit(u):
    r = u["r"]
    if any(x == "未命中" for x in r[:5]):
        return "拒绝"
    if r[5] == "未命中":
        return "备选"
    return "入选" if u["rank"] <= CAT[u["cat"]]["quota"] else "备选"
def miss_text(u):
    s = SMAP[u["sku"]]
    parts = []
    if u["r"][0] == "未命中":
        parts.append("R1-资质异常；" if s["qual"] != "资质有效" else "R1-直播未报备；")
    if u["r"][1] == "未命中": parts.append("R2-禁用商品；")
    if u["r"][2] == "未命中":
        parts.append("R3-未低于日常价；" if u["act"] >= s["daily"] else "R3-低于平台最低价；")
    if u["r"][3] == "未命中": parts.append("R4-库存覆盖不足；")
    if u["r"][4] == "未命中": parts.append("R5-毛利低于底线；")
    if u["r"][5] == "未命中": parts.append("R6-质量风险超限；")
    if u["judge"] == "备选" and u["r"][5] == "命中": parts.append("R7-类目配额溢出；")
    return "".join(parts)
def note_text(u):
    if u["judge"] == "拒绝": return "命中硬门槛失败规则，拒绝报名"
    if u["judge"] == "备选":
        return "质量风险超限，列入备选池" if u["r"][5] == "未命中" else "类目配额溢出，列入备选池"
    return "全部规则命中且类目配额内，入选"
for u in UNITS:
    u["judge"] = judge_unit(u)
    u["miss"] = miss_text(u)
    u["note"] = note_text(u)

# ---------- 汇总与断言 ----------
CNT_JUDGE = Counter(u["judge"] for u in UNITS)
CNT_R = [Counter(u["r"][k] for u in UNITS)["未命中"] for k in range(6)]
BACKUPS = [u for u in UNITS if u["judge"] == "备选"]
# 备选池：类目内按递补排序键降序编类目内序号；全局按递补排序键降序编池序
for cat in CAT_ORDER:
    grp = sorted([u for u in BACKUPS if u["cat"] == cat], key=lambda x: -x["skey"])
    for no, u in enumerate(grp, 1): u["bnum"] = no
    ks = [u["skey"] for u in grp]
    assert len(set(ks)) == len(ks), (cat, "backup key tie")
GRANK = sorted(BACKUPS, key=lambda x: -x["skey"])
for no, u in enumerate(GRANK, 1): u["gnum"] = no
assert len({u["skey"] for u in BACKUPS}) == len(BACKUPS), "global backup key tie"
# 计数闭合
assert sum(CNT_JUDGE.values()) == len(UNITS)
for cat in CAT_ORDER:
    sub = [u for u in UNITS if u["cat"] == cat]
    cj = Counter(u["judge"] for u in sub)
    assert sum(cj.values()) == len(sub)
    assert cj["入选"] <= CAT[cat]["quota"], (cat, cj)
# 边界安全：判定量距阈值足够远
for u in UNITS:
    s = SMAP[u["sku"]]
    assert abs(u["cover"] - COVER_DAYS) > 0.05, (u["key"], u["cover"])
    assert abs(u["margin"] - CAT[u["cat"]]["margin_floor"]) > 0.002, (u["key"], u["margin"])
    assert abs(u["act"] - u["floor"]) > 0.005 or u["r"][2] == "未命中", u["key"]
    if u["act"] == s["daily"]:
        assert u["r"][2] == "未命中", u["key"]
print("units=", len(UNITS), "skus=", len(SKUS))
print("judge:", dict(CNT_JUDGE), "rule_miss:", CNT_R)
for cat in CAT_ORDER:
    sub = [u for u in UNITS if u["cat"] == cat]
    cj = Counter(u["judge"] for u in sub)
    elig = sum(1 for u in sub if u["eligible"])
    qov = sum(1 for u in sub if u["judge"] == "备选" and u["r"][5] == "命中")
    print(f"  {cat}: units={len(sub)} 资格通过={elig} 入选={cj['入选']} 备选={cj['备选']} 拒绝={cj['拒绝']} 配额={CAT[cat]['quota']} 配额溢出={qov}")

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG, DAY2 = '0.00', '0.000000%', '#,##0', '0.000000', '0.0'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if _crit_match(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(_crit_match(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if _crit_match(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(_crit_match(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
def _crit_match(value,criteria):
    if isinstance(criteria,str):
        for op in (">=","<=","<>",">","<","="):
            if criteria.startswith(op):
                try: num=float(criteria[len(op):])
                except ValueError: return False
                try: v=float(value)
                except (TypeError,ValueError): return False
                return {">":v>num,">=":v>=num,"<":v<num,"<=":v<=num,"<>":v!=num,"=":v==num}[op]
    return value == criteria
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def xindex(table,row_num,col_num=1):
    row=int(row_num); col=int(col_num) if col_num is not None else 1
    return table.rows[row-1][col-1]
def xmatch(lookup,table,match_type=0):
    vals=flatten(table)
    if int(match_type)==0:
        for i,v in enumerate(vals):
            if v == lookup: return i+1
        raise ValueError(f"MATCH missing: {lookup!r}")
    raise ValueError("MATCH only supports exact match")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),
         'INDEX':xindex,'MATCH':xmatch,
         'CONCATENATE':lambda *args: ''.join(excel_text(v) for v in args)}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
RULES = [
 ["R1","平台资格核验","商品资质状态=资质有效；若渠道含天猫直播间，则直播报备状态须=已报备","任一不满足即未命中","未命中→拒绝"],
 ["R2","禁用商品核验","禁用状态=否","禁用状态=是即未命中","未命中→拒绝"],
 ["R3","价格门槛核验","活动价<日常价 且 活动价≥平台最低价","未低于日常价或低于平台最低价即未命中","未命中→拒绝"],
 ["R4","库存覆盖核验","库存覆盖天数=库存量÷(近30天销量÷30) ≥7天","覆盖天数<7即未命中","未命中→拒绝"],
 ["R5","毛利底线核验","活动毛利率=(活动价-单位成本)÷活动价 ≥类目毛利底线","低于类目底线即未命中","未命中→拒绝"],
 ["R6","质量风险核验","近90天退货率≤类目上限 且 近90天品质投诉数≤类目上限","任一超限即未命中","未命中→备选（不拒绝）"],
 ["R7","类目配额核验","类目内按递补排序键降序取名次，名次≤类目入选配额","名次>配额即未命中","未命中→备选（配额溢出）"],
]
PRIORITY = [
 ["第一优先","R1~R5为硬门槛：任一未命中→该单元判定=拒绝，不进入名次与配额比较"],
 ["第二优先","R6质量风险为软门槛：R1~R5全命中但R6未命中→判定=备选，进入备选池但不占配额"],
 ["第三优先","R7类目配额：R1~R6全命中单元按类目内递补排序键降序排名，名次≤配额→入选，>配额→备选"],
 ["判定互斥","入选/备选/拒绝三类互斥，每单元唯一判定；备选含两类来源：质量风险备选与配额溢出备选"],
 ["备选池递补","备选池按递补排序键全局降序编号；任一入选单元退出时，按池序自上而下递补"],
]
SCORE_PARAMS = [
 ["递补得分","=ROUND(销量得分+毛利得分+覆盖得分,4)","销量得分=MIN(近30天销量/2000,1)×50；毛利得分=MIN(活动毛利率/0.40,1)×30；覆盖得分=MIN(库存覆盖天数/14,1)×20"],
 ["递补排序键","=ROUND(递补得分未舍入基数×10000000,0)×1000+(1000-单元序号)","整数排序键保证全局唯一；同分时单元序号小者优先"],
 ["类目内名次","=1+COUNTIFS(同类目且资格通过且排序键更大)","仅对R1~R6全命中单元排名；未通过单元名次=0"],
 ["备选类目序号","类目内备选按排序键降序编号","仅备选单元编号；非备选=0"],
 ["备选池序号","全局备选按排序键降序编号","仅备选单元编号；非备选=0"],
]

# 附件01：报名任务书与筛选规则矩阵
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"报名任务书",f"{ENTITY} · {ACTIVITY}报名商品筛选任务书",["项目","内容"],[
 ["筛选主体",f"{COMPANY}（品牌：{ENTITY}）天猫渠道运营组"],["筛选对象",f"{ACTIVITY}候选商品：6个类目共72个SKU，按SKU×在售渠道拆分为单元判定"],
 ["渠道范围","天猫旗舰店、天猫超市、天猫直播间（以各SKU在售渠道计划为准）"],["筛选基准日",DEADLINE.isoformat()],
 ["活动期",f"{ACT_START.isoformat()}至{ACT_END.isoformat()}（双12大促口径）"],["判定单元","SKU×渠道单元：同一SKU在不同渠道分别判定"],
 ["输出","筛选结果报告.xlsx：逐单元判定、类目配额执行、备选池递补顺序与逐条规则命中明细"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"筛选规则矩阵",f"{ENTITY} · 多级筛选规则矩阵（R1~R7）",["规则","规则名称","判定条件","未命中情形","判定去向"],RULES,
 [8,20,72,36,30])
sheet_table(wb,"判定优先级",f"{ENTITY} · 判定优先级与口径",["层级","规则","说明"],PRIORITY,[16,30,110])
wb.save(os.path.join(ATT,"附件01_报名任务书与筛选规则矩阵.xlsx"))

# 附件02：SKU基础信息与经营指标
wb=openpyxl.Workbook(); wb.remove(wb.active)
sku_rows=[[s["id"],s["name"],s["cat"],s["spec"],"、".join(s["plan"]),s["daily"],s["cost"],
           s["sales30"],s["margin30"],s["return_rate"],s["complaint"],s["qual"],s["disabled"],s["dreason"],s["live"]]
          for s in SKUS]
sheet_table(wb,"SKU明细",f"{ENTITY} · 候选SKU基础信息与经营指标（72个）",
 ["SKU编号","商品名称","类目","规格","在售渠道","日常价","单位成本","近30天销量","近30天毛利率","近90天退货率","近90天品质投诉数","资质状态","禁用状态","禁用原因","直播报备"],
 sku_rows,[12,52,10,12,30,10,10,12,12,12,14,12,10,24,10],
 {6:NUM2,7:NUM2,8:INT,9:PCT6,10:PCT6,11:INT},
 ["日常价/单位成本单位元；近30天销量为件数；退货率保留6位小数；直播报备仅对在售渠道含天猫直播间的SKU有效，其余为不适用。"])
sheet_table(wb,"字段口径",f"{ENTITY} · SKU字段口径",["字段","口径","说明"],[
 ["日常价","SKU在售渠道统一日常售价","各渠道活动价以日常价为基准折让"],["单位成本","采购+履约单位成本","活动毛利率分子分母均按活动价口径"],
 ["近30天销量","近30天各渠道合计销量","日均销量=近30天销量÷30"],["近30天毛利率","(日常价-单位成本)÷日常价","仅作参考，不直接参与判定"],
 ["近90天退货率","退货件数÷成交件数","与类目退货率上限比较"],["近90天品质投诉数","平台品质投诉累计件数","与类目投诉上限比较"],
 ["资质状态","平台报名资质核验结果","资质有效方可报名"],["禁用状态","平台禁用/临时下架标记","禁用商品不得报名"],
 ["直播报备","天猫直播间活动报备状态","仅直播间渠道单元核验"]],[16,44,72])
wb.save(os.path.join(ATT,"附件02_SKU基础信息与经营指标.xlsx"))

# 附件03：渠道库存与活动价格台账
unit_rows=[[u["key"],u["sku"],u["cat"],u["ch"],SMAP[u["sku"]]["daily"],u["act"],u["floor"],u["stock"]] for u in UNITS]
sheet_table(wb,"单元明细",f"{ENTITY} · SKU×渠道单元价格与库存台账（{len(UNITS)}个单元）",
 ["单元键","SKU编号","类目","渠道","日常价","活动价","平台最低价","库存量"],
 unit_rows,[18,12,10,14,10,10,12,10],{5:NUM2,6:NUM2,7:NUM2,8:INT},
 ["单元键=SKU编号|渠道；同一SKU按在售渠道拆分为多个判定单元；日常价与SKU主数据一致。"])
adj_rows=[]
for sku,ch,mode in PRICE_BAD:
    adj_rows.append([f"{sku}|{ch}","价格","活动价=日常价（无折扣）" if mode=="nodiscount" else "活动价=平台最低价-1.00（破价）","平台价格门槛核验"])
for sku,ch in STOCK_BAD: adj_rows.append([f"{sku}|{ch}","库存","库存量下调至约4.2天覆盖","库存覆盖核验"])
for sku,ch in MARGIN_BAD: adj_rows.append([f"{sku}|{ch}","毛利","活动价下调至成本×1.10","毛利底线核验"])
sheet_table(wb,"单元调整标记",f"{ENTITY} · 渠道单元价格/库存/毛利调整标记",["单元键","调整类型","调整内容","核验环节"],
 adj_rows,[18,10,44,18],None,
 ["标记行表示该单元的价格/库存/毛利已按特殊口径录入，其余单元按生成规则取值。"])
wb.save(os.path.join(ATT,"附件03_渠道库存与活动价格台账.xlsx"))

# 附件04：类目参数与配额规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
cat_rows=[[c["name"],c["quota"],c["margin_floor"],c["return_cap"],c["complaint_cap"]] for c in CAT.values()]
sheet_table(wb,"类目参数",f"{ENTITY} · 六类目配额与门槛参数",["类目","入选配额","活动毛利底线","近90天退货率上限","近90天品质投诉上限"],
 cat_rows,[14,12,16,20,20],{2:PCT6,3:PCT6,4:INT},
 ["入选配额为该类目入选单元数上限；毛利底线为活动毛利率下限；退货率/投诉为质量风险上限。"])
sheet_table(wb,"备选池规则",f"{ENTITY} · 备选池与递补规则",["项目","规则","说明"],[
 ["备选来源一","R6质量风险未命中（R1~R5全命中）","质量风险超限商品不拒绝但暂缓入选"],
 ["备选来源二","R1~R6全命中但类目内名次>配额","配额溢出商品进入备选池等待递补"],
 ["池内排序","全局按递补排序键降序","递补排序键=ROUND(未舍入得分×10000000,0)×1000+(1000-单元序号)"],
 ["类目内排序","类目内按递补排序键降序编类目内序号","同分时单元序号小者优先"],
 ["递补触发","任一入选单元退出（资质失效/禁用/缺货等）","按备选池序号自上而下递补，补足类目配额"],
 ["递补上限","备选池容量=备选单元数","池内不足时按实际可用数递补并上报缺口"],
 ["统计口径","入选/备选/拒绝互斥且唯一","单元总数=入选+备选+拒绝；配额内入选≤配额"]],
 [18,40,72])
sheet_table(wb,"递补评分参数",f"{ENTITY} · 递补优先级评分参数",["得分项","计算公式","满分线/权重"],[
 ["销量得分","MIN(近30天销量÷2000,1)×50","近30天销量2000件为满分线，权重50"],
 ["毛利得分","MIN(活动毛利率÷0.40,1)×30","活动毛利率40%为满分线，权重30"],
 ["覆盖得分","MIN(库存覆盖天数÷14,1)×20","库存覆盖14天为满分线，权重20"],
 ["递补得分","三项得分之和，ROUND至4位小数","范围0~100，用于排序与展示"],
 ["排序键","ROUND(未舍入得分×10000000,0)×1000+(1000-单元序号)","整数键全局唯一，同分序号小者优先"]],
 [14,52,52])
wb.save(os.path.join(ATT,"附件04_类目参数与配额规则.xlsx"))

# 附件05：平台资格、禁用与例外清单
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"资质例外",f"{ENTITY} · 平台资质异常清单",["SKU编号","资质状态","异常说明","影响范围"],
 [[sid,SMAP[sid]["qual"],QUAL_BAD.get(sid,""),"、".join(SMAP[sid]["plan"])] for sid in QUAL_BAD],
 [12,14,36,30],None,
 ["资质状态≠资质有效的SKU，其全部渠道单元R1未命中。"])
sheet_table(wb,"直播报备例外",f"{ENTITY} · 直播间报备异常清单",["SKU编号","在售渠道","报备状态","说明"],
 [[sid,"、".join(SMAP[sid]["plan"]),SMAP[sid]["live"],"直播间渠道未完成活动报备" if SMAP[sid]["live"]=="未报备" else ""] for sid in sorted(LIVE_BAD)],
 [12,30,12,50],None,
 ["仅在售渠道含天猫直播间且报备状态=未报备的SKU，其直播间单元R1未命中。"])
sheet_table(wb,"禁用清单",f"{ENTITY} · 平台禁用商品清单",["SKU编号","类目","禁用原因","影响范围"],
 [[sid,SMAP[sid]["cat"],DISABLED[sid],"、".join(SMAP[sid]["plan"])] for sid in sorted(DISABLED)],
 [12,10,30,30],None,
 ["禁用状态=是的SKU，其全部渠道单元R2未命中。"])
wb.save(os.path.join(ATT,"附件05_平台资格禁用与例外清单.xlsx"))
print("attachments saved")

# ---------- deliverable ----------
DTL = "'单元判定明细'"; OVR = "'筛选结论总览'"; MTX = "'规则矩阵'"
N_UNITS = len(UNITS)                       # 129
U_LAST = 3 + N_UNITS                      # 明细数据末行=132
CATQ_RANGE = f"{MTX}!$A$14:$E$19"         # 规则矩阵内类目参数表（数据行14-19）
QUOTA_RNG = f"{DTL}!$AE$4:$AE${U_LAST}"
JUDGE_RNG = f"{DTL}!$AE$4:$AE${U_LAST}"
SKEY_RNG = f"{DTL}!$AC$4:$AC${U_LAST}"
ELIG_RNG = f"{DTL}!$AA$4:$AA${U_LAST}"
CAT_RNG = f"{DTL}!$E$4:$E${U_LAST}"
BNUM_RNG = f"{DTL}!$AF$4:$AF${U_LAST}"
GNUM_RNG = f"{DTL}!$AG$4:$AG${U_LAST}"
RNG = lambda col: f"{DTL}!${col}$4:${col}${U_LAST}"
TOTAL_EST = xl_round(sum(u["sales_est"] for u in UNITS), 2)
TOTAL_ELIG = sum(1 for u in UNITS if u["eligible"])
TOTAL_QUOTA = sum(c["quota"] for c in CAT.values())

wb=openpyxl.Workbook(); ws=wb.active; ws.title="筛选结论总览"
ws.cell(1,1,f"{ENTITY} · {ACTIVITY}报名商品筛选报告").font=TF; ws.merge_cells("A1:C1")
params=[
 (3,"活动名称",ACTIVITY,None),(4,"报名截止日",DEADLINE,"yyyy-mm-dd"),
 (5,"活动期",f"{ACT_START.isoformat()}至{ACT_END.isoformat()}",None),
 (6,"库存覆盖考核天数",COVER_DAYS,INT),
 (7,"递补得分-销量满分线",SALES_CAP,INT),(8,"递补得分-销量权重",SALES_W,INT),
 (9,"递补得分-毛利满分线",MARGIN_CAP,PCT6),(10,"递补得分-毛利权重",MARGIN_W,INT),
 (11,"递补得分-覆盖满分线",COV_CAP,INT),(12,"递补得分-覆盖权重",COV_W,INT),
 (13,"判定单元口径","SKU×在售渠道单元，同一SKU多渠道分别判定",None),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,16,j,h,bold=True,fill=HDR)
overview=[
 ["候选SKU数",(f"=COUNTA('SKU主数据'!$A$4:$A$75)",len(SKUS)),"6类目×12个候选SKU"],
 ["判定单元总数",(f"=COUNTA({DTL}!$A$4:$A${U_LAST})",N_UNITS),"SKU×在售渠道拆分"],
 ["入选单元数",(f'=COUNTIF({JUDGE_RNG},"入选")',CNT_JUDGE["入选"]),"全部规则命中且类目配额内"],
 ["备选单元数",(f'=COUNTIF({JUDGE_RNG},"备选")',CNT_JUDGE["备选"]),"质量风险或配额溢出"],
 ["拒绝单元数",(f'=COUNTIF({JUDGE_RNG},"拒绝")',CNT_JUDGE["拒绝"]),"命中R1~R5任一硬门槛"],
 ["判定合计",("=SUM(B19:B21)",N_UNITS),"入选+备选+拒绝=单元总数"],
 ["资格通过单元数",(f'=COUNTIF({ELIG_RNG},"是")',TOTAL_ELIG),"R1~R6全部命中"],
 ["R1平台资格未命中",(f'=COUNTIF({RNG("U")},"未命中")',CNT_R[0]),"资质异常或直播未报备"],
 ["R2禁用商品未命中",(f'=COUNTIF({RNG("V")},"未命中")',CNT_R[1]),"平台禁用商品"],
 ["R3价格门槛未命中",(f'=COUNTIF({RNG("W")},"未命中")',CNT_R[2]),"未低于日常价或破平台最低价"],
 ["R4库存覆盖未命中",(f'=COUNTIF({RNG("X")},"未命中")',CNT_R[3]),"覆盖天数<7天"],
 ["R5毛利底线未命中",(f'=COUNTIF({RNG("Y")},"未命中")',CNT_R[4]),"活动毛利率低于类目底线"],
 ["R6质量风险未命中",(f'=COUNTIF({RNG("Z")},"未命中")',CNT_R[5]),"退货率或投诉超类目上限"],
 ["规则未命中合计",("=SUM(B24:B29)",sum(CNT_R)),"各规则未命中单元数之和（可重叠）"],
 ["备选池最大序号",(f"=MAX({GNUM_RNG})",len(BACKUPS)),"全局递补排序"],
 ["类目内名次有效单元",(f'=COUNTIF({RNG("AD")},">0")',TOTAL_ELIG),"R1~R6全命中单元"],
 ["入选配额总量",("=SUM('类目配额与备选池'!$D$4:$D$9)",TOTAL_QUOTA),"六类目配额合计"],
 ["预计活动销售额合计",(f"=SUM({DTL}!$AJ$4:$AJ${U_LAST})",TOTAL_EST),"入选口径预估，单位元"],
]
for i,row in enumerate(overview,17):
    for j,v in enumerate(row,1):
        fmt = NUM2 if (j==2 and i==34) else (INT if j==2 and i not in (34,) else None)
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[26,20,56]); wrap_all(ws,1)

# 单元判定明细（129行：静态输入+派生公式）
ws=wb.create_sheet("单元判定明细")
dh=["单元键","单元序号","SKU编号","商品名","类目","渠道","日常价","活动价","平台最低价","库存量","近30天销量","日均销量","库存覆盖天数","单位成本","活动毛利率","退货率","质量投诉数","资质状态","禁用状态","直播报备",
    "R1平台资格","R2禁用商品","R3价格门槛","R4库存覆盖","R5毛利底线","R6质量风险","资格通过","递补得分","递补排序键","类目内名次","最终判定","备选类目序号","备选池序号","未命中规则","判定备注","预计活动销售额"]
ws.cell(1,1,f"{ENTITY} · SKU×渠道单元多级规则判定明细（{N_UNITS}个单元）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
P=f"{OVR}!$B$"   # 总览参数列B
for i,u in enumerate(UNITS):
    r=4+i; s=SMAP[u["sku"]]
    vals=[u["key"],u["uidx"]+1,u["sku"],s["name"],u["cat"],u["ch"],
          s["daily"],u["act"],u["floor"],u["stock"],s["sales30"],
          (f"=K{r}/30",s["sales30"]/30.0),
          (f'=IF(K{r}=0,0,J{r}/L{r})',u["cover"]),
          s["cost"],
          (f'=IF(H{r}=0,0,(H{r}-N{r})/H{r})',u["margin"]),
          s["return_rate"],s["complaint"],s["qual"],s["disabled"],s["live"],
          (f'=IF(AND(R{r}="资质有效",OR(F{r}<>"天猫直播间",T{r}="已报备")),"命中","未命中")',u["r"][0]),
          (f'=IF(S{r}="否","命中","未命中")',u["r"][1]),
          (f'=IF(AND(H{r}<G{r},H{r}>=I{r}),"命中","未命中")',u["r"][2]),
          (f'=IF(M{r}>={P}6,"命中","未命中")',u["r"][3]),
          (f'=IF(O{r}>=VLOOKUP(E{r},{CATQ_RANGE},3,FALSE),"命中","未命中")',u["r"][4]),
          (f'=IF(AND(P{r}<=VLOOKUP(E{r},{CATQ_RANGE},4,FALSE),Q{r}<=VLOOKUP(E{r},{CATQ_RANGE},5,FALSE)),"命中","未命中")',u["r"][5]),
          (f'=IF(COUNTIF(U{r}:Z{r},"未命中")=0,"是","否")',"是" if u["eligible"] else "否"),
          (f'=ROUND(MIN(K{r}/{P}7,1)*{P}8+MIN(O{r}/{P}9,1)*{P}10+MIN(M{r}/{P}11,1)*{P}12,4)',u["score"]),
          (f'=ROUND((MIN(K{r}/{P}7,1)*{P}8+MIN(O{r}/{P}9,1)*{P}10+MIN(M{r}/{P}11,1)*{P}12)*10000000,0)*1000+(1000-B{r})',u["skey"]),
          (f'=IF(AA{r}="否",0,1+COUNTIFS(E$4:E${U_LAST},E{r},AA$4:AA${U_LAST},"是",AC$4:AC${U_LAST},CONCATENATE(">",AC{r})))',u["rank"]),
          (f'=IF(COUNTIF(U{r}:Y{r},"未命中")>0,"拒绝",IF(Z{r}="未命中","备选",IF(AD{r}<=VLOOKUP(E{r},{CATQ_RANGE},2,FALSE),"入选","备选")))',u["judge"]),
          (f'=IF(AE{r}<>"备选",0,1+COUNTIFS(E$4:E${U_LAST},E{r},AE$4:AE${U_LAST},"备选",AC$4:AC${U_LAST},CONCATENATE(">",AC{r})))',u.get("bnum",0)),
          (f'=IF(AE{r}<>"备选",0,1+COUNTIFS(AE$4:AE${U_LAST},"备选",AC$4:AC${U_LAST},CONCATENATE(">",AC{r})))',u.get("gnum",0)),
          u["miss"],u["note"],
          (f'=ROUND(H{r}*(K{r}/30)*MIN(M{r},{P}6),2)',u["sales_est"])]
    colfmt={7:NUM2,8:NUM2,9:NUM2,10:INT,11:INT,12:NUM2,13:'0.00',14:NUM2,15:PCT6,16:PCT6,17:INT,
            28:'0.0000',29:INTG,30:INT,32:INT,33:INT,36:NUM2}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=colfmt.get(j))
put(ws,U_LAST+2,1,"说明：R1~R5为硬门槛（任一未命中→拒绝）；R6质量风险未命中→备选；R1~R6全命中按类目内递补排序键排名，名次≤配额→入选、>配额→备选。备选池序号为全局递补顺序。",)
ws.merge_cells(start_row=U_LAST+2,start_column=1,end_row=U_LAST+2,end_column=12)
autowidth(ws,[20,9,11,40,10,13,9,9,11,9,11,10,11,9,10,9,10,10,10,10,11,11,11,11,11,11,9,9,13,10,9,10,10,26,30,13])
wrap_all(ws,1); ws.freeze_panes="D4"
print("deliverable sheets 1-2 written")

# 类目配额与备选池
ws=wb.create_sheet("类目配额与备选池")
ws.cell(1,1,f"{ENTITY} · 类目配额执行与备选池递补顺序").font=TF; ws.merge_cells("A1:H1")
qh=["类目","候选单元数","资格通过数","入选配额","入选数","配额结余","备选数","拒绝数"]
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
cat_agg={}
for i,cat in enumerate(CAT_ORDER):
    r=4+i; sub=[u for u in UNITS if u["cat"]==cat]
    cj=Counter(u["judge"] for u in sub); el=sum(1 for u in sub if u["eligible"])
    cat_agg[cat]=dict(units=len(sub),elig=el,quota=CAT[cat]["quota"],
                      sel=cj["入选"],bak=cj["备选"],rej=cj["拒绝"])
    vals=[cat,
      (f"=COUNTIF({CAT_RNG},A{r})",len(sub)),
      (f'=COUNTIFS({CAT_RNG},A{r},{ELIG_RNG},"是")',el),
      (f"=VLOOKUP(A{r},{CATQ_RANGE},2,FALSE)",CAT[cat]["quota"]),
      (f'=COUNTIFS({CAT_RNG},A{r},{JUDGE_RNG},"入选")',cj["入选"]),
      (f"=D{r}-E{r}",CAT[cat]["quota"]-cj["入选"]),
      (f'=COUNTIFS({CAT_RNG},A{r},{JUDGE_RNG},"备选")',cj["备选"]),
      (f'=COUNTIFS({CAT_RNG},A{r},{JUDGE_RNG},"拒绝")',cj["拒绝"])]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=INT if j in (2,3,4,5,6,7,8) else None)
tr=10
put(ws,tr,1,"合计",bold=True)
tot=[("=SUM(B4:B9)",N_UNITS),("=SUM(C4:C9)",TOTAL_ELIG),("=SUM(D4:D9)",TOTAL_QUOTA),
     ("=SUM(E4:E9)",CNT_JUDGE["入选"]),("=D10-E10",TOTAL_QUOTA-CNT_JUDGE["入选"]),
     ("=SUM(G4:G9)",CNT_JUDGE["备选"]),("=SUM(H4:H9)",CNT_JUDGE["拒绝"])]
for j,(f,ev) in enumerate(tot,2): put(ws,tr,j,(f,ev),fmt=INT,bold=True)
put(ws,12,1,"备选池递补顺序（全局按递补排序键降序；池序号=递补优先级）",bold=True)
bh=["池序号","单元键","类目","渠道","SKU编号","商品名","递补得分","类目内序号","未命中规则","递补依据"]
for j,h in enumerate(bh,1): put(ws,13,j,h,bold=True,fill=HDR)
ws.row_dimensions[13].height=30
V=f"{DTL}!$A$4:$AJ${U_LAST}"
for k,u in enumerate(GRANK,1):
    r=13+k
    vals=[k,
      (f"=INDEX({DTL}!$A$4:$A${U_LAST},MATCH($A{r},{GNUM_RNG},0))",u["key"]),
      (f"=VLOOKUP($B{r},{V},5,FALSE)",u["cat"]),
      (f"=VLOOKUP($B{r},{V},6,FALSE)",u["ch"]),
      (f"=VLOOKUP($B{r},{V},3,FALSE)",u["sku"]),
      (f"=VLOOKUP($B{r},{V},4,FALSE)",SMAP[u["sku"]]["name"]),
      (f"=VLOOKUP($B{r},{V},28,FALSE)",u["score"]),
      (f"=VLOOKUP($B{r},{V},32,FALSE)",u["bnum"]),
      (f"=VLOOKUP($B{r},{V},34,FALSE)",u["miss"]),
      "质量风险超限，按全局递补排序等待递补" if u["r"][5]=="未命中" else "类目配额溢出，按全局递补排序等待递补"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt='0.0000' if j==7 else INT if j in (1,8) else None)
put(ws,13+len(GRANK)+1,1,"递补规则：任一入选单元退出时，按池序号自上而下递补并补足类目配额；备选池不足时按实际可用数递补并上报缺口。")
ws.merge_cells(start_row=13+len(GRANK)+1,start_column=1,end_row=13+len(GRANK)+1,end_column=8)
autowidth(ws,[14,20,10,13,11,14,10,10,30,44]); wrap_all(ws,1); ws.freeze_panes="A4"
print("quota+backup sheet written")

# SKU主数据（报告内镜像，静态值）
ws=wb.create_sheet("SKU主数据")
sh=["SKU编号","商品名","类目","规格","在售渠道","日常价","单位成本","近30天销量","近30天毛利率","退货率","品质投诉数","资质状态","禁用状态","禁用原因","直播报备"]
ws.cell(1,1,f"{ENTITY} · 候选SKU主数据（{len(SKUS)}个）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(sh))
for j,h in enumerate(sh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,s in enumerate(SKUS):
    r=4+i
    vals=[s["id"],s["name"],s["cat"],s["spec"],"、".join(s["plan"]),s["daily"],s["cost"],
          s["sales30"],s["margin30"],s["return_rate"],s["complaint"],s["qual"],s["disabled"],s["dreason"],s["live"]]
    fmts={6:NUM2,7:NUM2,8:INT,9:PCT6,10:PCT6,11:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[12,50,10,12,30,10,10,11,12,10,11,12,10,24,10]); wrap_all(ws,1); ws.freeze_panes="A4"
print("sku sheet written")

# 规则矩阵（含VLOOKUP类目参数表）
ws=wb.create_sheet("规则矩阵")
ws.cell(1,1,f"{ENTITY} · 多级筛选规则矩阵与类目参数").font=TF; ws.merge_cells("A1:E1")
rh=["规则","规则名称","判定条件","未命中情形","判定去向"]
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,row in enumerate(RULES):
    for j,v in enumerate(row,1): put(ws,4+i,j,v)
put(ws,12,1,"类目参数（判定公式唯一事实源）",bold=True); ws.merge_cells("A12:E12")
ch=["类目","入选配额","活动毛利底线","近90天退货率上限","近90天品质投诉上限"]
for j,h in enumerate(ch,1): put(ws,13,j,h,bold=True,fill=HDR)
ws.row_dimensions[13].height=30
for i,cat in enumerate(CAT_ORDER):
    c=CAT[cat]; r=14+i
    vals=[cat,c["quota"],c["margin_floor"],c["return_cap"],c["complaint_cap"]]
    fmts={3:PCT6,4:PCT6,5:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
notes=["判定优先级：R1~R5硬门槛任一未命中→拒绝；R6质量风险未命中→备选；R1~R6全命中按类目内递补排序键排名，名次≤配额→入选、>配额→备选。",
 "备选池：质量风险备选与配额溢出备选合并排序，按递补排序键全局降序编号，入选单元退出时自上而下递补。",
 "递补得分=MIN(近30天销量/2000,1)×50+MIN(活动毛利率/0.40,1)×30+MIN(库存覆盖天数/14,1)×20，ROUND至4位；排序键=ROUND(未舍入得分×1e7,0)×1000+(1000-单元序号)。",
 "库存覆盖天数=库存量÷(近30天销量÷30)；活动毛利率=(活动价-单位成本)÷活动价；预计活动销售额=活动价×日均销量×MIN(覆盖天数,7)。"]
for k,n in enumerate(notes,22):
    ws.cell(k,1,n).font=NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=5)
autowidth(ws,[10,22,60,34,26]); wrap_all(ws,1); ws.freeze_panes="A4"
print("matrix sheet written")

# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与核验说明").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["核验项","公式结果","期望值","差异","结果","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
Q="'类目配额与备选池'"
checks=[
 ("判定单元总数",(f"=COUNTA({DTL}!$A$4:$A${U_LAST})",N_UNITS),N_UNITS,INT,"SKU×在售渠道单元"),
 ("候选SKU总数",("=COUNTA('SKU主数据'!$A$4:$A$75)",len(SKUS)),len(SKUS),INT,"72个候选SKU"),
 ("入选单元数",(f'=COUNTIF({JUDGE_RNG},"入选")',CNT_JUDGE["入选"]),CNT_JUDGE["入选"],INT,"全部规则命中且配额内"),
 ("备选单元数",(f'=COUNTIF({JUDGE_RNG},"备选")',CNT_JUDGE["备选"]),CNT_JUDGE["备选"],INT,"质量风险或配额溢出"),
 ("拒绝单元数",(f'=COUNTIF({JUDGE_RNG},"拒绝")',CNT_JUDGE["拒绝"]),CNT_JUDGE["拒绝"],INT,"命中R1~R5硬门槛"),
 ("判定分布合计",("=B6+B7+B8",N_UNITS),N_UNITS,INT,"入选+备选+拒绝=单元总数"),
 ("资格通过单元数",(f'=COUNTIF({ELIG_RNG},"是")',TOTAL_ELIG),TOTAL_ELIG,INT,"R1~R6全命中"),
 ("R1平台资格未命中",(f'=COUNTIF({RNG("U")},"未命中")',CNT_R[0]),CNT_R[0],INT,"资质/直播报备"),
 ("R2禁用商品未命中",(f'=COUNTIF({RNG("V")},"未命中")',CNT_R[1]),CNT_R[1],INT,"平台禁用"),
 ("R3价格门槛未命中",(f'=COUNTIF({RNG("W")},"未命中")',CNT_R[2]),CNT_R[2],INT,"日常价/最低价"),
 ("R4库存覆盖未命中",(f'=COUNTIF({RNG("X")},"未命中")',CNT_R[3]),CNT_R[3],INT,"覆盖<7天"),
 ("R5毛利底线未命中",(f'=COUNTIF({RNG("Y")},"未命中")',CNT_R[4]),CNT_R[4],INT,"毛利率<类目底线"),
 ("R6质量风险未命中",(f'=COUNTIF({RNG("Z")},"未命中")',CNT_R[5]),CNT_R[5],INT,"退货/投诉超限"),
 ("规则未命中合计",("=SUM(B11:B16)",sum(CNT_R)),sum(CNT_R),INT,"可重叠计数"),
 ("备选池规模",(f'=COUNTIF({JUDGE_RNG},"备选")',CNT_JUDGE["备选"]),CNT_JUDGE["备选"],INT,"全局递补池"),
 ("备选池最大序号",(f"=MAX({GNUM_RNG})",len(BACKUPS)),len(BACKUPS),INT,"池序号1..N连续"),
 ("名次有效单元",(f'=COUNTIF({RNG("AD")},">0")',TOTAL_ELIG),TOTAL_ELIG,INT,"R1~R6全命中"),
 ("类目单元数合计",(f"=SUM({Q}!$B$4:$B$9)",N_UNITS),N_UNITS,INT,"六类目闭合"),
 ("类目入选合计",(f"=SUM({Q}!$E$4:$E$9)",CNT_JUDGE["入选"]),CNT_JUDGE["入选"],INT,"配额表入选合计"),
 ("类目配额合计",(f"=SUM({Q}!$D$4:$D$9)",TOTAL_QUOTA),TOTAL_QUOTA,INT,"配额总量"),
 ("预计活动销售额合计",(f"=SUM({DTL}!$AJ$4:$AJ${U_LAST})",TOTAL_EST),TOTAL_EST,NUM2,"入选口径预估"),
]
for i,(name,(fml,exp),raw,fmt,note) in enumerate(checks,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp),fmt=fmt); put(ws,i,3,raw,fmt=fmt)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)" if fmt==NUM2 else f"=B{i}-C{i}",0.0),fmt=NUM2)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")' if fmt==NUM2 else f'=IF(D{i}=0,"通过","失败")',"通过"))
    put(ws,i,6,note)
autowidth(ws,[22,16,14,10,8,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# 筛选说明
ws=wb.create_sheet("筛选说明")
ws.cell(1,1,f"{ENTITY} · 筛选口径与说明").font=TF; ws.merge_cells("A1:C1")
notes=[
 "判定单元：SKU×在售渠道单元。同一SKU在天猫旗舰店/天猫超市/天猫直播间分别判定，渠道范围以SKU在售渠道计划为准。",
 "规则优先级：R1平台资格、R2禁用商品、R3价格门槛、R4库存覆盖、R5毛利底线为硬门槛，任一未命中→拒绝；R6质量风险为软门槛，未命中→备选；R7类目配额仅对R1~R6全命中单元生效。",
 "类目内名次：仅对资格通过单元按递补排序键降序排名；名次≤类目入选配额→入选，>配额→备选（配额溢出）。",
 "备选池：质量风险备选与配额溢出备选合并，按递补排序键全局降序编号；入选单元退出时按池序自上而下递补。",
 "递补得分=MIN(近30天销量/2000,1)×50+MIN(活动毛利率/0.40,1)×30+MIN(库存覆盖天数/14,1)×20；排序键保证同分时单元序号小者优先。",
 "库存覆盖天数=库存量÷(近30天销量÷30)，考核线7天；活动毛利率=(活动价-单位成本)÷活动价，类目底线见规则矩阵。",
 "预计活动销售额=活动价×日均销量×MIN(库存覆盖天数,7)，为入选口径预估值，不构成经营承诺。",
 "统计口径：入选/备选/拒绝互斥且唯一；单元总数=入选+备选+拒绝；类目入选数≤类目配额；各规则未命中数可重叠。",
 f"本报告基准日{DEADLINE.isoformat()}，活动期{ACT_START.isoformat()}至{ACT_END.isoformat()}；筛选结果供报名提报与备选池管理使用。",
]
for k,n in enumerate(notes,3):
    ws.cell(k,1,n).font=NF if k>3 else Font(bold=True,size=11)
    ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
autowidth(ws,[16,60,30,20,20,30]); wrap_all(ws,1)

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"天猫双12母婴专场报名商品筛选报告.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"activity":ACTIVITY,
 "screening_date":DEADLINE.isoformat(),"act_start":ACT_START.isoformat(),"act_end":ACT_END.isoformat(),
 "cover_days":COVER_DAYS,"skus":len(SKUS),"units":N_UNITS,
 "judge":{k:CNT_JUDGE[k] for k in ["入选","备选","拒绝"]},
 "rule_miss":CNT_R,
 "eligible_units":TOTAL_ELIG,"total_quota":TOTAL_QUOTA,
 "per_cat":[{"cat":cat,"units":cat_agg[cat]["units"],"eligible":cat_agg[cat]["elig"],
   "quota":cat_agg[cat]["quota"],"入选":cat_agg[cat]["sel"],"备选":cat_agg[cat]["bak"],
   "拒绝":cat_agg[cat]["rej"],"quota_left":cat_agg[cat]["quota"]-cat_agg[cat]["sel"],
   "quota_overflow":sum(1 for u in UNITS if u["cat"]==cat and u["judge"]=="备选" and u["r"][5]=="命中")}
   for cat in CAT_ORDER],
 "backup_pool":[{"gnum":u["gnum"],"bnum":u["bnum"],"key":u["key"],"cat":u["cat"],"ch":u["ch"],
   "sku":u["sku"],"score":u["score"],"skey":u["skey"],"miss":u["miss"],
   "reason":"质量风险超限" if u["r"][5]=="未命中" else "类目配额溢出"} for u in GRANK],
 "total_est_sales":TOTAL_EST,
 "score_params":{"sales_cap":SALES_CAP,"sales_w":SALES_W,"margin_cap":MARGIN_CAP,"margin_w":MARGIN_W,
   "cov_cap":COV_CAP,"cov_w":COV_W},
 "attachments":["附件01_报名任务书与筛选规则矩阵.xlsx","附件02_SKU基础信息与经营指标.xlsx",
   "附件03_渠道库存与活动价格台账.xlsx","附件04_类目参数与配额规则.xlsx","附件05_平台资格禁用与例外清单.xlsx"],
 "deliverable":"天猫双12母婴专场报名商品筛选报告.xlsx",
 "formula_semantics_max_error":err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")
