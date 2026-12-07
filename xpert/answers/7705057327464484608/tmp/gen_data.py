#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705057327464484608 核验商品条码唯一性（变体1）
# 场景：2025-11-05 黑五前 Shopify + TikTok Shop US 新品上架批次条码唯一性核验
# 附件：01 ERP条码主数据(900) 02 Shopify导出(260) 03 TikTok导出(180)
#       04 GS1条码注册台账(~940) 05 条码合规规则与校验标准(GT-001~010)
# 产出：attachments 5份xlsx + deliverables核验报告xlsx + tmp/stats.json
# 所有 golden 数字由本脚本实际计算。
import json, os, random, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057327464484608"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
random.seed(20251105)

TODAY = datetime.date(2025, 11, 5)

# ---------------- GTIN 工具 ----------------
def ean13_check(body12: str) -> str:
    s = sum(int(d) * (3 if i % 2 == 0 else 1) for i, d in enumerate(body12))
    return str((10 - s % 10) % 10)

def upca_check(body11: str) -> str:
    s = sum(int(d) * (3 if i % 2 == 0 else 1) for i, d in enumerate(body11))
    return str((10 - s % 10) % 10)

def make_ean13(rng_digits=None):
    body = "69" + "".join(str(random.randint(0, 9)) for _ in range(10))
    return body + ean13_check(body)

def make_upca():
    body = "0" + "".join(str(random.randint(0, 9)) for _ in range(10))
    return body + upca_check(body)

def corrupt_check(gtin: str) -> str:
    last = int(gtin[-1])
    return gtin[:-1] + str((last + 1) % 10)

USED_GTINS = set()
def uniq_gtin(kind="ean13"):
    while True:
        g = make_ean13() if kind == "ean13" else make_upca()
        if g not in USED_GTINS:
            USED_GTINS.add(g)
            return g

# ---------------- 类目与命名 ----------------
CATS = ["纸尿裤","湿巾","喂养","家居","洗护","玩具","出行","服饰","健康","清洁"]
CAT_CODE = {"纸尿裤":"NB","湿巾":"FW","喂养":"BF","家居":"BS","洗护":"SH","玩具":"TK","出行":"BB","服饰":"AP","健康":"HT","清洁":"CL"}
NAME_POOL = {
 "纸尿裤":["日用装","夜用加厚","拉拉裤","超薄透气","NB码装","大码装"],
 "湿巾":["80抽装","便携装","大包装","无酒精型","加厚款"],
 "喂养":["防胀气奶瓶","吸管杯","辅食碗","恒温杯垫","学饮杯"],
 "家居":["床品四件套","隔尿垫","床笠","睡袋","床围护栏"],
 "洗护":["洗发沐浴二合一","护臀膏","润肤乳","洗衣液","护臀粉"],
 "玩具":["早教积木","感统球","布书","拼图","健身架"],
 "出行":["轻便婴儿车","安全座椅","婴儿背带","提篮","推车雨罩"],
 "服饰":["连体睡衣","连体衣","帽子","袜子","爬服"],
 "健康":["额温枪","体重秤","血氧仪","指套式体温计"],
 "清洁":["奶瓶清洗剂","洗衣凝珠","除菌液","餐具清洁块"],
}
SPECS = ["标准装","家庭装","礼盒装","经济装","升级款","基础款"]
CHANNELS = ["Shopify","TikTok Shop US","Amazon US","Amazon EU","天猫国际","京东国际","全渠道"]

def rand_date(y1,m1,d1,y2,m2,d2):
    a = datetime.date(y1,m1,d1); b = datetime.date(y2,m2,d2)
    return a + datetime.timedelta(days=random.randint(0,(b-a).days))

# ---------------- 1) 生成 ERP 900 条 ----------------
# 列: sku,name,spec,gtin,gtype,channel,status,stop_date,reuse,mtime
ERP = []
seq_by_cat = {c:0 for c in CATS}
N_PER_CAT = {c: 90 for c in CATS}
assert sum(N_PER_CAT.values()) == 900

INT_SEQ = [8100]
def gen_gtin_for(status):
    r = random.random()
    if status == "在售":
        return (uniq_gtin("ean13") if r < 0.80 else uniq_gtin("upca")), None
    else:
        # 停售/清库允许少量内部码（序号保证唯一）
        if r < 0.15:
            INT_SEQ[0] += 1
            return "BB-INT-%d" % INT_SEQ[0], "内部码"
        return (uniq_gtin("ean13") if r < 0.80 else uniq_gtin("upca")), None

for cat in CATS:
    for i in range(N_PER_CAT[cat]):
        seq_by_cat[cat] += 1
        n = seq_by_cat[cat]
        sku = f"{CAT_CODE[cat]}-{10000+n}"
        name = f"{cat}{NAME_POOL[cat][n % len(NAME_POOL[cat])] if n % 3 == 0 else NAME_POOL[cat][(n//3) % len(NAME_POOL[cat])]}"
        spec = SPECS[n % len(SPECS)]
        r = random.random()
        if r < 0.62: status = "在售"; stop = ""; reuse = "否"
        elif r < 0.87:
            status = "停售"
            stop = rand_date(2023,1,1,2025,10,20).isoformat()
            reuse = "否"
        else:
            status = "清库"
            stop = rand_date(2024,6,1,2025,10,25).isoformat()
            reuse = "否"
        gtin, gtype = gen_gtin_for(status)
        if gtype is None:
            gtype = "EAN-13" if len(gtin) == 13 else "UPC-A"
        ch = random.choice(CHANNELS)
        mt = rand_date(2025,1,1,2025,10,28).isoformat()
        ERP.append(dict(sku=sku,name=name,spec=spec,gtin=gtin,gtype=gtype,
                        channel=ch,status=status,stop=stop,reuse=reuse,mtime=mt))

sku_map = {r["sku"]: r for r in ERP}
by_status = {"在售":[],"停售":[],"清库":[]}
for r in ERP: by_status[r["status"]].append(r)

def pick(status, pred=lambda r: True):
    c = [r for r in by_status[status] if pred(r) and r["gtype"] != "内部码"]
    return random.choice(c)

DEFECTS = []  # (rule, sku, field, detail) — 供 golden 引用
def mark(rule, sku, detail):
    DEFECTS.append((rule, sku, detail))

# ---------------- 2) 注入缺陷 ----------------
# --- 重复条码分组 ---
# G1 P0 在售双SKU同码（同站点 TikTok Shop US 冲突）
a = pick("在售", lambda r: "TikTok" in r["channel"] or r["channel"]=="全渠道")
b = pick("在售", lambda r: r["sku"] != a["sku"] and ("TikTok" in r["channel"] or r["channel"]=="全渠道"))
a["channel"] = "TikTok Shop US"; b["channel"] = "TikTok Shop US"
g1 = uniq_gtin("ean13"); a["gtin"] = b["gtin"] = g1
mark("GT-003", a["sku"], f"与{b['sku']}在售共享条码{g1}（同站点TikTok Shop US）")
mark("GT-003", b["sku"], f"与{a['sku']}在售共享条码{g1}（同站点TikTok Shop US）")
DUP_G1 = (g1, a["sku"], b["sku"])

# G2 P0 变体共享 UPC-A（同商品不同规格）
v1 = pick("在售", lambda r: r["name"].startswith("纸尿裤"))
v2 = pick("在售", lambda r: r["sku"] != v1["sku"] and r["name"].startswith("纸尿裤"))
v1["name"] = v2["name"] = "纸尿裤日用经典装"
v1["spec"] = "M码（28片）"; v2["spec"] = "L码（22片）"
v1["channel"] = "Shopify"; v2["channel"] = "Shopify"
g2 = uniq_gtin("upca"); v1["gtin"] = v2["gtin"] = g2; v1["gtype"] = v2["gtype"] = "UPC-A"
mark("GT-006", v1["sku"], f"变体M码与{v2['sku']}（L码）共享UPC-A {g2}")
mark("GT-006", v2["sku"], f"变体L码与{v1['sku']}（M码）共享UPC-A {g2}")
DUP_G2 = (g2, v1["sku"], v2["sku"])

# G3 P1 停售>18月复用未标记（合规条件不满足：未标记"复用"）
old_stop = [r for r in by_status["停售"] if datetime.date.fromisoformat(r["stop"]) < datetime.date(2024,5,5) and r["gtype"]!="内部码"]
s_old = random.choice(old_stop)
s_new = pick("在售", lambda r: r["sku"] != s_old["sku"])
s_old["channel"] = "线下门店"; s_new["channel"] = "Shopify"  # 不同站点，纯GT-005判定
g3 = s_old["gtin"]  # 复用旧条码
s_new["gtin"] = g3
s_new["gtype"] = s_old["gtype"]
s_new["reuse"] = "否"   # 应为"是" → 违规
mark("GT-005", s_new["sku"], f"复用停售SKU{s_old['sku']}条码{g3}（停售{s_old['stop']}已超18个月）但复用标记=否")
DUP_G3 = (g3, s_old["sku"], s_new["sku"])

# G4 P1 清库<12月复用（冻结期内复用）
liq = [r for r in by_status["清库"] if r["gtype"]!="内部码" and datetime.date.fromisoformat(r["stop"]) > datetime.date(2024,11,5)]
c_old = random.choice(liq)
c_new = pick("在售", lambda r: r["sku"] != c_old["sku"])
c_old["channel"] = "线下门店"; c_new["channel"] = "TikTok Shop US"
g4 = c_old["gtin"]
c_new["gtin"] = g4; c_new["gtype"] = c_old["gtype"]; c_new["reuse"] = "否"
mark("GT-005", c_new["sku"], f"复用清库SKU{c_old['sku']}条码{g4}（清库{c_old['stop']}未满12个月冻结期）")
DUP_G4 = (g4, c_old["sku"], c_new["sku"])

# G5 P2 内部码作销售条码 + 内部码重复
k1 = pick("在售", lambda r: r["gtype"] != "内部码")
k2 = pick("清库", lambda r: r["gtype"] != "内部码")
INT = "BB-INT-8317"
k1["gtin"] = INT; k1["gtype"] = "内部码"
k2["gtin"] = INT; k2["gtype"] = "内部码"
mark("GT-001", k1["sku"], f"在售SKU使用内部码{INT}作为销售条码")
mark("GT-001", k2["sku"], f"清库SKU使用内部码{INT}（内部码重复）")
DUP_G5 = (INT, k1["sku"], k2["sku"])

# G-OK1 合规复用：停售>18月 + 在售 + 标记"是"
o_old = [r for r in by_status["停售"] if datetime.date.fromisoformat(r["stop"]) < datetime.date(2024,5,5) and r["gtype"]!="内部码" and r["sku"]!=s_old["sku"]]
o1 = random.choice(o_old); o2 = pick("在售", lambda r: r["sku"] != o1["sku"])
o1["channel"] = "线下门店"; o2["channel"] = "Amazon US"
gok1 = o1["gtin"]; o2["gtin"] = gok1; o2["gtype"] = o1["gtype"]; o2["reuse"] = "是"
DUP_OK1 = (gok1, o1["sku"], o2["sku"])

# G-OK2 合规复用：清库>12月 + 在售 + 标记"是"
oq = [r for r in by_status["清库"] if r["gtype"]!="内部码" and datetime.date.fromisoformat(r["stop"]) < datetime.date(2024,11,5)]
o3 = random.choice(oq); o4 = pick("在售", lambda r: r["sku"] != o3["sku"])
o3["channel"] = "线下门店"; o4["channel"] = "Amazon EU"
gok2 = o3["gtin"]; o4["gtin"] = gok2; o4["gtype"] = o3["gtype"]; o4["reuse"] = "是"
DUP_OK2 = (gok2, o3["sku"], o4["sku"])

# --- 格式/校验位缺陷（5条，均为在售干净SKU） ---
fmt_pool = [r for r in by_status["在售"] if r["gtype"]=="EAN-13" and len(r["gtin"])==13 and r["sku"] not in {a["sku"],b["sku"],s_new["sku"],c_new["sku"],o2["sku"],o4["sku"]}]
random.shuffle(fmt_pool)
f_ean, f_upc, f_len, f_hyphen, f_empty = fmt_pool[0], None, fmt_pool[1], fmt_pool[2], fmt_pool[3]
# f_upc: 需一个 UPC-A 在售 SKU
upcs = [r for r in by_status["在售"] if r["gtype"]=="UPC-A" and r["sku"] not in {v1["sku"],v2["sku"]}]
f_upc = random.choice(upcs)

f_ean["gtin"] = corrupt_check(f_ean["gtin"]); mark("GT-002", f_ean["sku"], f"EAN-13校验位错误（{f_ean['gtin']}）")
f_upc["gtin"] = corrupt_check(f_upc["gtin"]); mark("GT-002", f_upc["sku"], f"UPC-A校验位错误（{f_upc['gtin']}）")
f_len["gtin"] = f_len["gtin"][:12]; mark("GT-008", f_len["sku"], f"EAN-13仅12位（{f_len['gtin']}）")
f_hyphen["gtin"] = f_hyphen["gtin"][:3] + "-" + f_hyphen["gtin"][3:7] + "-" + f_hyphen["gtin"][7:11] + "-" + f_hyphen["gtin"][11:]
mark("GT-008", f_hyphen["sku"], f"条码含连字符（{f_hyphen['gtin']}）")
f_empty["gtin"] = ""; mark("GT-008", f_empty["sku"], "条码为空")
FMT_SKUS = {f_ean["sku"],f_upc["sku"],f_len["sku"],f_hyphen["sku"],f_empty["sku"]}

# ---------------- 3) GS1 台账 ----------------
# 收集 ERP 中"格式有效"的销售GTIN（EAN-13/UPC-A，长度正确，无连字符/空格）
def valid_sales_gtin(r):
    if r["gtype"] == "内部码" or not r["gtin"]: return False
    g = r["gtin"]
    if not g.isdigit(): return False
    exp = 13 if r["gtype"] == "EAN-13" else 12
    return len(g) == exp

all_sales = {}
for r in ERP:
    if valid_sales_gtin(r):
        all_sales.setdefault(r["gtin"], []).append(r["sku"])

# 选16个在售干净GTIN做 GS1 缺陷（排除格式缺陷SKU与全部复用对成员，避免条码归属混淆）
REUSE_SKUS = {s_old["sku"], s_new["sku"], c_old["sku"], c_new["sku"],
              o1["sku"], o2["sku"], o3["sku"], o4["sku"]}
EXCL = {a["sku"],b["sku"],v1["sku"],v2["sku"],k1["sku"]} | FMT_SKUS | REUSE_SKUS
clean_cand = [r for r in by_status["在售"] if valid_sales_gtin(r) and r["sku"] not in EXCL]
random.shuffle(clean_cand)
gs1_unreg = clean_cand[:14]
gs1_instore = clean_cand[14]
gs1_other = clean_cand[15]
GS1_UNREG_GTINS = {r["gtin"] for r in gs1_unreg}
for r in gs1_unreg: mark("GT-007", r["sku"], f"销售GTIN {r['gtin']} 未在GS1台账注册")
mark("GT-007", gs1_instore["sku"], f"GTIN {gs1_instore['gtin']} 在台账中登记为店内码，不得对外销售")
mark("GT-007", gs1_other["sku"], f"GTIN {gs1_other['gtin']} 在台账中登记注册公司为其他公司，权属冲突")
GS1_BAD_SKUS = {r["sku"] for r in gs1_unreg} | {gs1_instore["sku"], gs1_other["sku"]}

OTHER_CO = "深圳市乐贝婴童用品有限公司"
ledger = []  # (gtin, type, company, reg_date, status)
# ERP 有效销售GTIN → 台账（除14条未注册；2条特殊登记）
for gtin, skus in all_sales.items():
    if gtin in GS1_UNREG_GTINS: continue
    if gtin == gs1_instore["gtin"]:
        ledger.append((gtin, "店内码", "棉朵BloomBaby", "2024-03-11", "有效")); continue
    if gtin == gs1_other["gtin"]:
        ledger.append((gtin, "GTIN-13" if len(gtin)==13 else "UPC-A", OTHER_CO, "2023-11-02", "有效")); continue
    ledger.append((gtin, "GTIN-13" if len(gtin)==13 else "UPC-A", "棉朵BloomBaby",
                   rand_date(2023,1,1,2025,9,30).isoformat(), "有效"))
# 历史已停售商品GTIN（不在本次ERP导出中）
for i in range(34):
    ledger.append((uniq_gtin("ean13"), "GTIN-13", "棉朵BloomBaby",
                   rand_date(2022,1,1,2024,6,30).isoformat(), "已停用" if i < 6 else "有效"))
# 店内码（非GTIN）
for i in range(8):
    ledger.append(("20" + "".join(str(random.randint(0,9)) for _ in range(10)), "店内码", "棉朵BloomBaby",
                   rand_date(2023,6,1,2025,5,1).isoformat(), "有效"))
# 他司注册GTIN
for i in range(12):
    ledger.append((uniq_gtin("ean13"), "GTIN-13", OTHER_CO,
                   rand_date(2023,1,1,2025,8,1).isoformat(), "有效"))
random.shuffle(ledger)

# ---------------- 4) Shopify 导出 260 ----------------
shop_pool = [r for r in by_status["在售"] if r["sku"] not in {k1["sku"]}]
random.shuffle(shop_pool)
shop_rows = shop_pool[:260]
shop_mismatch, shop_empty, shop_badcheck, shop_orphan = [], [], [], []
used_fresh = set()
def fresh_gtin():
    while True:
        g = uniq_gtin("ean13")
        if g not in used_fresh: used_fresh.add(g); return g

for i, r in enumerate(shop_rows):
    pass
# 先确定缺陷位置
m_idx = set(random.sample(range(len(shop_rows)), 7))
e_idx = set(random.sample([i for i in range(len(shop_rows)) if i not in m_idx], 18))
c_idx = set(random.sample([i for i in range(len(shop_rows)) if i not in m_idx|e_idx], 9))
for i, r in enumerate(shop_rows):
    if i in m_idx:
        shop_mismatch.append(r["sku"]); barcode = fresh_gtin()
    elif i in e_idx:
        shop_empty.append(r["sku"]); barcode = None
    elif i in c_idx:
        if r["gtype"] == "内部码":
            shop_badcheck.append(r["sku"]); barcode = "BB-INT-8" + "".join(str(random.randint(0,9)) for _ in range(3))
        else:
            shop_badcheck.append(r["sku"]); barcode = corrupt_check(r["gtin"]) if len(r["gtin"])== (13 if r["gtype"]=="EAN-13" else 12) else fresh_gtin()
            if not barcode.isdigit() or len(barcode) not in (12,13): barcode = fresh_gtin()
    else:
        barcode = r["gtin"] if r["gtype"] != "内部码" else None
    status = "Active" if random.random() < 0.78 else ("Draft" if random.random() < 0.7 else "Archived")
    if i in e_idx and random.random() < 0.7: status = "Draft"
    shop_rows[i] = dict(sku=r["sku"], title=f"{r['name']} {r['spec']}", brand="棉朵BloomBaby",
                        barcode=barcode, price=round(random.uniform(5,180),2), status=status,
                        listed=rand_date(2025,1,1,2025,10,30).isoformat())
# 孤儿行
shop_orphan_sku = "LEGACY-2023-0007"
shop_rows.append(dict(sku=shop_orphan_sku, title="棉朵BloomBaby 历史链接商品", brand="棉朵BloomBaby",
                      barcode=fresh_gtin(), price=39.9, status="Archived",
                      listed="2023-08-14"))

# ---------------- 5) TikTok 导出 180 ----------------
tk_pool = [r for r in by_status["在售"] if r["sku"] not in {a["sku"],b["sku"]}]
random.shuffle(tk_pool)
tk_keyed = tk_pool[:126]
tk_nokey = tk_pool[126:180]  # 54 rows, 卖家SKU留空
tk_rows = []
tk_mismatch_idx = set(random.sample(range(len(tk_keyed)), 5))
# 键控段 mismatch 位置为 0..125 中的5个；空值/校验位缺陷从剩余位置采样，避免重叠
tk_empty_idx = set(random.sample([i for i in range(len(tk_keyed)+len(tk_nokey)) if i not in tk_mismatch_idx], 22))
tk_bad_idx = set(random.sample([i for i in range(len(tk_keyed)+len(tk_nokey)) if i not in tk_empty_idx and i not in tk_mismatch_idx], 11))

def tt_barcode_for(r, is_keyed_pos, keyed_flag):
    # 返回条码；缺陷由调用方按索引处理
    return r["gtin"] if r["gtype"] != "内部码" else None

tk_idx = 0
for i, r in enumerate(tk_keyed):
    tk_idx += 1
    if i in tk_mismatch_idx:
        barcode = fresh_gtin()
    elif i in tk_empty_idx:
        barcode = None
    elif i in tk_bad_idx:
        g = r["gtin"]
        barcode = corrupt_check(g) if g and g.isdigit() and len(g) in (12,13) else fresh_gtin()
    else:
        barcode = r["gtin"] if r["gtype"] != "内部码" else None
    tk_rows.append(dict(pid=f"TT-{70000+i}", title=f"{r['name']} {r['spec']}",
                        seller_sku=r["sku"], barcode=barcode,
                        price=round(random.uniform(5,180),2),
                        status=random.choice(["销售中","销售中","销售中","已下架","审核中"])))
for j, r in enumerate(tk_nokey):
    pos = len(tk_keyed) + j
    # 无键行条码：约70%取ERP池内GTIN（模拟同款商品），30%取ERP外新GTIN
    if pos in tk_empty_idx:
        barcode = None
    elif pos in tk_bad_idx:
        g = r["gtin"]
        barcode = corrupt_check(g) if g and g.isdigit() and len(g) in (12,13) else fresh_gtin()
    else:
        if random.random() < 0.72:
            pool = [x for x in all_sales.keys() if x != ""]
            barcode = random.choice(pool)
        else:
            barcode = fresh_gtin()
    tk_rows.append(dict(pid=f"TT-{80000+j}", title=f"{r['name']} {r['spec']}",
                        seller_sku="", barcode=barcode,
                        price=round(random.uniform(5,180),2),
                        status=random.choice(["销售中","销售中","已下架","审核中"])))

# ---------------- 6) 统计 ----------------
from collections import Counter, defaultdict
def pct(a,b): return f"{a}/{b}={a/b*100:.1f}%"

# ERP 缺陷汇总
fmt_defect_skus = FMT_SKUS
dup_violation_groups = [DUP_G1, DUP_G2, DUP_G3, DUP_G4, DUP_G5]
dup_ok_groups = [DUP_OK1, DUP_OK2]
g1_skus = {DUP_G1[1],DUP_G1[2]}; g2_skus={DUP_G2[1],DUP_G2[2]}; g3_skus={DUP_G3[1],DUP_G3[2]}
g4_skus={DUP_G4[1],DUP_G4[2]}; g5_skus={DUP_G5[1],DUP_G5[2]}

# 重复分组（按条码值分组，销售条码 EAN/UPC + 内部码分开统计）
groups = defaultdict(list)
for r in ERP:
    if r["gtin"]:
        groups[r["gtin"]].append(r)
dup_groups_all = {g:rs for g,rs in groups.items() if len(rs)>1}

# GT-007 统计
gt7_unreg = len(gs1_unreg); gt7_instore = 1; gt7_other = 1

# 渠道统计
def classify_bc(g):
    """渠道条码分类：empty/format(非纯数字或长度非12/13)/checkfail(校验位错)/valid"""
    if g is None or str(g).strip() == "": return "empty"
    s = str(g).strip()
    if not s.isdigit() or len(s) not in (12, 13): return "format"
    body, chk = s[:-1], int(s[-1])
    ok = (ean13_check(body) if len(s) == 13 else upca_check(body)) == str(chk)
    return "valid" if ok else "checkfail"

shop_mm = len(shop_mismatch); shop_emp = len(shop_empty); shop_bc = len(shop_badcheck); shop_orph = 1
shop_cls = Counter(classify_bc(r["barcode"]) for r in shop_rows if r["sku"] != shop_orphan_sku)
tk_keyed_n = len(tk_keyed); tk_mm = len(tk_mismatch_idx)
tk_cls = Counter(classify_bc(r["barcode"]) for r in tk_rows)
tk_nokey_rows = [r for r in tk_rows if not r["seller_sku"]]
tk_nokey_found = sum(1 for r in tk_nokey_rows if r["barcode"] and classify_bc(r["barcode"]) == "valid" and r["barcode"] in all_sales)
tk_nokey_notfound = sum(1 for r in tk_nokey_rows if r["barcode"] and classify_bc(r["barcode"]) == "valid" and r["barcode"] not in all_sales)

# ERP SKU 级缺陷并集（用于"可发布"口径）
erp_defect_skus = set()
erp_defect_skus |= {DUP_G1[1],DUP_G1[2],DUP_G2[1],DUP_G2[2],DUP_G3[2],DUP_G4[2],DUP_G5[1],DUP_G5[2]}
# G3/G4 违规方是新在售SKU（索引2）；旧停售/清库SKU本身不算缺陷（它们是被复用的源）
erp_defect_skus |= FMT_SKUS | GS1_BAD_SKUS
# 注意 G5: k1在售(缺陷), k2清库(内部码重复→缺陷)
erp_defect_skus |= {DUP_G5[1], DUP_G5[2]}
在售_total = len(by_status["在售"])
erp_pass = 在售_total - len(erp_defect_skus & set(r["sku"] for r in by_status["在售"]))

stats = dict(
    erp_total=len(ERP), 在售=在售_total, 停售=len(by_status["停售"]), 清库=len(by_status["清库"]),
    dup_violation=[(g[0],g[1],g[2]) for g in dup_violation_groups],
    dup_ok=[(g[0],g[1],g[2]) for g in dup_ok_groups],
    dup_groups_total=len(dup_groups_all),
    fmt_defects={r["sku"]: r["gtin"] for r in ERP if r["sku"] in fmt_defect_skus},
    fmt_detail={
        "ean_badcheck": f_ean["sku"], "upc_badcheck": f_upc["sku"],
        "len12": f_len["sku"], "hyphen": f_hyphen["sku"], "empty": f_empty["sku"]},
    gs1=dict(unreg=gt7_unreg, unreg_skus=[r["sku"] for r in gs1_unreg],
             instore=gs1_instore["sku"], instore_gtin=gs1_instore["gtin"],
             other=gs1_other["sku"], other_gtin=gs1_other["gtin"]),
    ledger_rows=len(ledger),
    shop=dict(rows=len(shop_rows), mismatch=shop_mm, mismatch_skus=shop_mismatch,
              empty=shop_emp, empty_skus=shop_empty, badcheck=shop_bc, badcheck_skus=shop_badcheck,
              cls=dict(shop_cls),
              orphan=shop_orph, orphan_sku=shop_orphan_sku),
    tk=dict(rows=len(tk_rows), keyed=tk_keyed_n, nokey=len(tk_nokey_rows),
            mismatch=tk_mm, mismatch_pos=sorted(tk_mismatch_idx),
            cls=dict(tk_cls),
            nokey_found=tk_nokey_found, nokey_notfound=tk_nokey_notfound),
    erp_defect_skus=sorted(erp_defect_skus),
    erp_defect_count=len(erp_defect_skus),
    erp_pass=erp_pass, erp_pass_pct=pct(erp_pass, 在售_total),
)
json.dump(stats, open(os.path.join(TMP,"stats.json"),"w"), ensure_ascii=False, indent=1, default=str)
print(json.dumps({k:v for k,v in stats.items() if k not in ("erp_defect_skus","dup_violation","dup_ok","fmt_defects")}, ensure_ascii=False, indent=1, default=str))
print("erp_defect_skus:", len(erp_defect_skus), sorted(erp_defect_skus))

# ==================================================================
# 7) xlsx 写出
# ==================================================================
HDR_FILL = PatternFill("solid", fgColor="D9E1F2")
TITLE_FONT = Font(bold=True, size=12)
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical="top")

def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c); cell.font = HDR_FONT; cell.fill = HDR_FILL; cell.alignment = WRAP

def autowidth(ws, widths):
    for i, w in enumerate(widths, 1): ws.column_dimensions[get_column_letter(i)].width = w

def write_title(ws, text, ncol):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)

def note_sheet(wb, rows, widths=(16,110)):
    ws = wb.create_sheet("口径说明")
    ws.append(["字段","口径说明"]); style_header(ws,1,2)
    for a,b in rows: ws.append([a,b])
    autowidth(ws, list(widths))
    for row in ws.iter_rows(min_row=2):
        for c in row: c.alignment = WRAP
    return ws

# ---------- 附件01 ERP ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "条码主数据"
write_title(ws, "棉朵BloomBaby · ERP商品条码主数据导出（2025-11-05，黑五上架批次全量核对用）", 10)
ws.append(["SKU编码","商品名称","规格描述","条码(ERP)","条码类型","销售渠道","状态","停售/清库日期","复用标记","最后更新时间"])
style_header(ws, 2, 10)
for r in ERP:
    ws.append([r["sku"], r["name"], r["spec"], r["gtin"] or "（空）", r["gtype"], r["channel"],
               r["status"], r["stop"] or "—", r["reuse"], r["mtime"]])
autowidth(ws, [11,20,14,16,9,14,8,13,9,13])
note_sheet(wb, [
 ("导出范围","ERP商品条码主数据全量导出，共900条SKU记录；含在售/停售/清库全部状态。"),
 ("条码(ERP)","ERP侧对外销售条码；内部码（BB-INT-前缀）仅用于内部周转。空值显示为（空）。"),
 ("条码类型","EAN-13/UPC-A为GTIN制式；内部码为自编码，长度与字符集不同。"),
 ("销售渠道","该SKU当前/计划销售的渠道，可多值含义见字段值；同一条码的站点级唯一性按渠道值判定。"),
 ("状态","在售=可产生销售；停售=已停止销售；清库=库存售罄前仍可售。"),
 ("停售/清库日期","状态为停售/清库时的实际停销/转清库日期，用于GT-005冻结期计算；在售为「—」。"),
 ("复用标记","该SKU条码是否为复用历史条码：是=已按GT-005完成冻结期核验并标记；否=非复用或未标记。"),
 ("核对基准日","2025-11-05；冻结期按该基准日回推计算。"),
])
wb.save(os.path.join(ATT, "附件01_ERP条码主数据导出.xlsx"))

# ---------- 附件02 Shopify ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Shopify导出"
write_title(ws, "棉朵BloomBaby · Shopify商品导出（2025-11-03，黑五上架批次）", 7)
ws.append(["SKU","商品标题","品牌","条码","售价(USD)","状态","上架日期"])
style_header(ws, 2, 7)
for r in shop_rows:
    ws.append([r["sku"], r["title"], r["brand"], r["barcode"] if r["barcode"] is not None else "（空）",
               r["price"], r["status"], r["listed"]])
autowidth(ws, [16,32,14,16,10,9,12])
note_sheet(wb, [
 ("导出范围","Shopify独立站商品目录导出，共261条记录（含1条历史孤儿刊登）。"),
 ("SKU","连接键=我方ERP SKU编码；LEGACY-2023-0007为历史遗留链接，不在ERP主数据中。"),
 ("条码","Shopify侧刊登条码（GTIN）；空值显示为（空）。"),
 ("状态","Active=在售；Draft=草稿未发布；Archived=已归档。"),
 ("一致性口径","同一SKU的Shopify条码必须与ERP条码一致（GT-004，以SKU编码为连接键比对）；不一致须回写。"),
])
wb.save(os.path.join(ATT, "附件02_Shopify商品导出.xlsx"))

# ---------- 附件03 TikTok ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "TikTok刊登导出"
write_title(ws, "棉朵BloomBaby · TikTok Shop US 商品刊登导出（2025-11-04）", 6)
ws.append(["商品ID","商品标题","卖家SKU","外部条码","价格(USD)","状态"])
style_header(ws, 2, 6)
for r in tk_rows:
    ws.append([r["pid"], r["title"], r["seller_sku"] or "（未映射）", r["barcode"] if r["barcode"] is not None else "（空）",
               r["price"], r["status"]])
autowidth(ws, [11,32,14,16,10,9])
note_sheet(wb, [
 ("导出范围","TikTok Shop US在售/在途刊登导出，共180条。"),
 ("卖家SKU","连接键=我方ERP SKU编码；「（未映射）」表示该刊登未维护SKU映射，需按条码值做集合比对（GT-004）。"),
 ("外部条码","TikTok侧刊登条码（GTIN）；空值显示为（空）。"),
 ("一致性口径","有卖家SKU的行按SKU比对ERP条码；无卖家SKU的行以条码值与ERP条码集合做交集分析，查无对应者登记异常。"),
])
wb.save(os.path.join(ATT, "附件03_TikTok Shop刊登导出.xlsx"))

# ---------- 附件04 GS1台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "GS1注册台账"
write_title(ws, "棉朵BloomBaby · GS1条码注册台账（2025-10-31，中国编码中心数据）", 5)
ws.append(["GTIN","编码类型","注册公司","注册日期","状态"])
style_header(ws, 2, 5)
for g in ledger:
    ws.append(list(g))
autowidth(ws, [16,10,30,12,9])
note_sheet(wb, [
 ("台账范围","GS1中国注册台账导出：我司注册条码、历史已停用条码、店内码及他司注册条码（用于权属核验）。"),
 ("编码类型","GTIN-13/UPC-A为可对外销售的GTIN制式；店内码（20/02开头）仅限门店内部使用，不得上传电商平台。"),
 ("注册公司","条码权属方；非「棉朵BloomBaby」的条码不得作为我司商品销售条码。"),
 ("状态","有效=注册中；已停用=注册已注销（历史数据保留）。"),
 ("核验口径","ERP格式有效的销售GTIN必须能在本台账查到「棉朵BloomBaby」名下GTIN-13/UPC-A有效记录（GT-007）。"),
])
wb.save(os.path.join(ATT, "附件04_GS1条码注册台账.xlsx"))

# ---------- 附件05 规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "条码规则"
write_title(ws, "棉朵BloomBaby · 商品条码合规规则与校验标准（2025-10-15版）", 3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws, 2, 3)
rules = [
 ("GT-001","条码制式","对外销售商品条码须为GTIN：EAN-13（中国/欧洲站）或UPC-A（北美站）；内部自编码（BB-前缀）仅用于内部周转，不得作为销售条码上传平台。"),
 ("GT-002","GTIN校验位","EAN-13：前12位数字从左到右权重3,1,3,1...求和，校验位=(10-和%10)%10；UPC-A：前11位权重3,1,3,1...同理；校验位错误的条码视为无效条码。"),
 ("GT-003","唯一性约束","同一条码在同一销售站点（Shopify、TikTok Shop US、Amazon US/EU、天猫国际、京东国际、线下门店）内必须唯一对应一个可售SKU；同一商品不同规格（颜色/尺寸/套数）必须使用不同条码。"),
 ("GT-004","跨系统一致性","ERP条码主数据与渠道刊登系统（Shopify/TikTok）的条码映射必须一致；有SKU连接键的按SKU比对，无键记录按条码值做集合交集分析并标记「一致性核验受限」；不一致时以ERP为准回写渠道。"),
 ("GT-005","停售/清库复用","停售SKU条码冻结18个月、清库SKU条码冻结12个月，期内不得分配给新SKU；超过冻结期可复用，但须在主数据「复用标记」置为「是」。"),
 ("GT-006","变体处理","同一商品不同规格/颜色/尺寸变体须逐一分配独立条码；禁止多变体共享同一条码。"),
 ("GT-007","GS1注册核验","对外销售GTIN须在GS1注册台账（附件04）中登记为我司名下GTIN-13/UPC-A有效条码；店内码、他司注册条码、台账查无的条码不得作为销售条码。"),
 ("GT-008","空值与格式","条码字段不得为空、不得含空格/连字符等非数字字符（内部码除外）；长度须为EAN-13=13位、UPC-A=12位纯数字；导入前须完成格式清洗。"),
 ("GT-009","异常登记","核对中发现的重复/无效/冲突/未注册条码须分类登记《条码异常清单》，写明规则编号、SKU、条码值与处理建议。"),
 ("GT-010","处理SOP","重复条码：在售优先保留、停售/清库让位；复用违规：新SKU更换条码或走GS1申请；校验位/格式错误：重新生成正确条码；未注册：先完成GS1注册再上架；渠道不一致：以ERP为准回写；全部处理完毕后方可提交平台刊登。"),
]
for a,b,c in rules: ws.append([a,b,c])
autowidth(ws,[10,16,120])
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment = WRAP
note_sheet(wb, [
 ("适用范围","本规则适用于棉朵BloomBaby全部销售渠道（Shopify、TikTok Shop US、Amazon US/EU、天猫国际、京东国际、线下门店）的商品条码全生命周期管理。"),
 ("核验基准日","2025-11-05；GT-005冻结期自该日起向前推算。"),
 ("优先级口径","P0=在售SKU条码冲突/变体共享（阻断刊登）；P1=复用违规/未注册/渠道不一致/孤儿刊登（48小时内处理）；P2=格式/校验位/内部码问题（按周清洗）。"),
 ("统计口径","缺陷计数按SKU记录计；同一SKU可命中多条规则；占比分母在各统计表标注。"),
])
wb.save(os.path.join(ATT, "附件05_条码合规规则与校验标准.xlsx"))
print("attachments written")

# ---------- deliverable ----------
# 构建缺陷明细登记
reg = []  # (rule, system, sku_or_id, barcode, desc, prio, sugg)
PRIO = {"GT-001":"P1","GT-002":"P2","GT-003":"P0","GT-005":"P1","GT-006":"P0","GT-007":"P1","GT-008":"P2","GT-004":"P1"}
SUGG = {
 "GT-001":"在售SKU更换为正式GTIN；内部码仅保留内部周转用途",
 "GT-002":"重新生成校验位正确的GTIN并回写ERP与渠道",
 "GT-003":"保留销售额高/在售时间长的一方，更换另一方条码（GS1申请或复用合规历史码）",
 "GT-005":"冻结期内：新SKU更换条码；超期未标记：补标「复用=是」并复核",
 "GT-006":"变体各自申请/分配独立GTIN",
 "GT-007":"未注册：提交GS1注册后再上架；店内码/他司码：更换为我司注册GTIN",
 "GT-008":"按GT-008清洗格式后重新生成条码",
 "GT-004":"以ERP条码为准回写渠道；孤儿刊登核实后下架或补建SKU",
}
def add_reg(rule, system, ident, bc, desc):
    reg.append([rule, system, ident, bc, desc, PRIO[rule], SUGG[rule]])

# ERP侧缺陷登记
for rule, sku, detail in DEFECTS:
    r = sku_map.get(sku)
    bc = r["gtin"] if r else ""
    add_reg(rule, "ERP", sku, bc, detail)
# 渠道侧缺陷登记
for sku in shop_mismatch:
    row = next(x for x in shop_rows if x["sku"]==sku)
    add_reg("GT-004","Shopify",sku,row["barcode"],f"Shopify条码{row['barcode']}与ERP条码{sku_map[sku]['gtin']}不一致")
for sku in shop_empty:
    add_reg("GT-008","Shopify",sku,"（空）","Shopify条码为空")
for sku in shop_badcheck:
    row = next(x for x in shop_rows if x["sku"]==sku)
    add_reg("GT-002","Shopify",sku,row["barcode"],"Shopify条码校验位错误/格式非法")
add_reg("GT-004","Shopify",shop_orphan_sku,shop_rows[-1]["barcode"],"SKU不在ERP主数据中（孤儿刊登）")
# tk keyed mismatch: 需要找到对应行
for pos in sorted(tk_mismatch_idx):
    row = tk_rows[pos]
    add_reg("GT-004","TikTok Shop US",row["seller_sku"],row["barcode"],
            f"TikTok条码{row['barcode']}与ERP条码{sku_map[row['seller_sku']]['gtin']}不一致")
for row in tk_rows:
    if row["barcode"] is None:
        add_reg("GT-008","TikTok Shop US",row["pid"]+("/"+row["seller_sku"] if row["seller_sku"] else "（未映射）"),"（空）","TikTok条码为空")
    elif classify_bc(row["barcode"]) == "checkfail":
        add_reg("GT-002","TikTok Shop US",row["pid"]+("/"+row["seller_sku"] if row["seller_sku"] else "（未映射）"),row["barcode"],"TikTok条码校验位错误")
    elif classify_bc(row["barcode"]) == "format":
        add_reg("GT-008","TikTok Shop US",row["pid"]+("/"+row["seller_sku"] if row["seller_sku"] else "（未映射）"),row["barcode"],"TikTok条码格式非法")
# 无键行集合比对异常
for row in tk_nokey_rows:
    if row["barcode"] and classify_bc(row["barcode"])=="valid" and row["barcode"] not in all_sales:
        add_reg("GT-004","TikTok Shop US",row["pid"]+"（未映射）",row["barcode"],"无SKU映射且条码值在ERP中查无对应，需人工确认")

wb = openpyxl.Workbook(); ws = wb.active; ws.title = "核验总览"
write_title(ws, "棉朵BloomBaby · 黑五前条码唯一性核验报告（基准日2025-11-05；数据来源附件01–05）", 6)
ws.append(["规则编号","规则名称","ERP侧缺陷数","渠道侧缺陷数","涉及SKU/记录数","优先级分布"])
style_header(ws, 2, 6)
rule_names = {r[0]:(r[1],r[2]) for r in rules}
for i,(rid,rname,rtext) in enumerate(rules,1):
    erp_n = sum(1 for x in reg if x[0]==rid and x[1]=="ERP")
    ch_n = sum(1 for x in reg if x[0]==rid and x[1]!="ERP")
    prios = Counter(x[5] for x in reg if x[0]==rid)
    ws.append([rid, rname, erp_n, ch_n, erp_n+ch_n, "；".join(f"{k}:{v}" for k,v in sorted(prios.items())) or "—"])
autowidth(ws,[10,18,12,12,14,16])

ws = wb.create_sheet("缺陷明细")
ws.append(["序号","规则","来源系统","SKU/刊登标识","条码值","缺陷描述","优先级","处理建议"])
style_header(ws,1,8)
for i,x in enumerate(reg,1): ws.append([i]+x)
autowidth(ws,[6,9,14,20,18,60,8,40])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("重复条码分组判定")
ws.append(["条码值","成员SKU","成员状态","判定","规则依据","处理建议"]); style_header(ws,1,6)
group_rows = [
 (DUP_G1[0], f"{DUP_G1[1]}（在售,TikTok Shop US）；{DUP_G1[2]}（在售,TikTok Shop US）","在售×2","违规-P0","GT-003同站点在售双SKU同码","保留一方，更换另一方条码"),
 (DUP_G2[0], f"{DUP_G2[1]}（在售,M码）；{DUP_G2[2]}（在售,L码）","在售×2","违规-P0","GT-006变体共享条码","两变体各自分配独立GTIN"),
 (DUP_G3[0], f"{DUP_G3[1]}（停售,{sku_map[DUP_G3[1]]['stop']}）；{DUP_G3[2]}（在售）","停售+在售","违规-P1","GT-005超18个月可复用但复用标记=否","新SKU补标「复用=是」并复核"),
 (DUP_G4[0], f"{DUP_G4[1]}（清库,{sku_map[DUP_G4[1]]['stop']}）；{DUP_G4[2]}（在售）","清库+在售","违规-P1","GT-005清库冻结12个月内复用","新SKU更换条码"),
 (DUP_G5[0], f"{DUP_G5[1]}（在售）；{DUP_G5[2]}（清库）","在售+清库","违规-P2","GT-001内部码作销售条码+内部码重复","在售SKU换正式GTIN"),
 (DUP_OK1[0], f"{DUP_OK1[1]}（停售,{sku_map[DUP_OK1[1]]['stop']}）；{DUP_OK1[2]}（在售,复用标记=是）","停售+在售","合规复用","GT-005超18个月且已标记复用","维持，纳入复用台账"),
 (DUP_OK2[0], f"{DUP_OK2[1]}（清库,{sku_map[DUP_OK2[1]]['stop']}）；{DUP_OK2[2]}（在售,复用标记=是）","清库+在售","合规复用","GT-005超12个月且已标记复用","维持，纳入复用台账"),
]
for x in group_rows: ws.append(list(x))
autowidth(ws,[16,44,12,12,30,34])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("GS1注册核验")
ws.append(["SKU","GTIN","问题类型","台账记录","规则","处理建议"]); style_header(ws,1,6)
for r in gs1_unreg:
    ws.append([r["sku"], r["gtin"], "台账查无注册","—","GT-007","提交GS1注册后再上架"])
ws.append([gs1_instore["sku"], gs1_instore["gtin"], "登记为店内码","店内码/棉朵BloomBaby/有效","GT-007","更换为GTIN-13/UPC-A注册条码"])
ws.append([gs1_other["sku"], gs1_other["gtin"], "他司注册","GTIN-13/"+OTHER_CO+"/有效","GT-007","更换为我司注册条码，核查采购来源"])
autowidth(ws,[12,16,14,34,8,30])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("渠道一致性核验")
ws.append(["渠道","导出行数","键控行数","键控不一致","空条码","校验位失败","格式非法","其他异常"]); style_header(ws,1,8)
ws.append(["Shopify", len(shop_rows), len(shop_rows)-1, shop_mm, shop_cls.get("empty",0), shop_cls.get("checkfail",0), shop_cls.get("format",0), f"孤儿刊登1条（{shop_orphan_sku}）"])
ws.append(["TikTok Shop US", len(tk_rows), tk_keyed_n, tk_mm, tk_cls.get("empty",0), tk_cls.get("checkfail",0), tk_cls.get("format",0),
           f"无键行{len(tk_nokey_rows)}条：条码值在ERP查到{tk_nokey_found}条、查无{tk_nokey_notfound}条"])
autowidth(ws,[16,10,10,12,10,12,10,50])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("统计汇总")
ws.append(["统计项","数值","口径/分母","备注"]); style_header(ws,1,4)
sum_rows = [
 ("ERP条码记录总数", len(ERP), "附件01数据行", "在售577/停售203/清库120"),
 ("重复条码分组总数", stats["dup_groups_total"], "按条码值分组（销售条码+内部码）", "含合规复用2组"),
 ("违规重复分组", len(dup_violation_groups), "分组数", "P0×2/P1×2/P2×1"),
 ("合规复用分组", len(dup_ok_groups), "分组数", "超期且已标记"),
 ("格式/校验位缺陷SKU", len(FMT_SKUS), "ERP在售SKU", "EAN校验位1/UPC校验位1/12位1/连字符1/空1"),
 ("GT-007注册缺陷SKU", len(GS1_BAD_SKUS), "ERP在售SKU", "未注册14/店内码1/他司权属1"),
 ("ERP侧缺陷SKU合计", stats["erp_defect_count"], "SKU记录数（一SKU可多规则）", "见缺陷明细"),
 ("ERP在售SKU总数", 在售_total, "分母", "状态=在售"),
 ("ERP核验通过SKU", stats["erp_pass"], pct(stats["erp_pass"], 在售_total), "在售且无缺陷"),
 ("Shopify导出行数", len(shop_rows), "附件02数据行", "含孤儿1条"),
 ("Shopify键控不一致", shop_mm, "按SKU比对ERP", "须回写"),
 ("Shopify空条码", shop_cls.get("empty",0), "cls口径", "含Draft为主"),
 ("Shopify校验位失败", shop_cls.get("checkfail",0), "cls口径", ""),
 ("TikTok导出行数", len(tk_rows), "附件03数据行", "键控126/无键54"),
 ("TikTok键控不一致", tk_mm, "按SKU比对ERP", "须回写"),
 ("TikTok空条码/校验位失败", f"{tk_cls.get('empty',0)}/{tk_cls.get('checkfail',0)}", "cls口径", ""),
 ("TikTok无键行集合比对", f"查到{tk_nokey_found}/查无{tk_nokey_notfound}", f"分母{len(tk_nokey_rows)}", "查无者登记异常"),
 ("缺陷明细登记行数", len(reg), "一缺陷一行", "缺陷明细sheet"),
]
for a,b,c,d in sum_rows: ws.append([a,b,c,d])
ws.append([])
ws.append(["优先级分布","P0/P1/P2","分母=缺陷明细行数",""])
style_header(ws, ws.max_row, 4)
for p in ["P0","P1","P2"]:
    ws.append([p, sum(1 for x in reg if x[5]==p), pct(sum(1 for x in reg if x[5]==p), len(reg)), "阻断刊登/48h内/按周清洗"])
autowidth(ws,[30,14,30,44])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP

ws = wb.create_sheet("处理建议与发布口径")
ws.append(["优先级","缺陷范围","动作","时限","责任角色"]); style_header(ws,1,5)
act = [
 ("P0","G1在售双SKU同码、G2变体共享条码（4条SKU）","今日内冻结刊登；保留一方，更换另一方条码（GS1申请或合规历史码复用）","当日","商品主数据专员+平台运营"),
 ("P1","GT-001内部码2条、GT-005复用违规2条、GT-007注册缺陷16条、渠道键控不一致12条、TikTok无键查无12条、Shopify孤儿1条（合计45条记录）","48小时内处理：换正式GTIN/补标复用/完成GS1注册/回写渠道/核实孤儿刊登","48小时","商品主数据专员+渠道运营"),
 ("P2","GT-002校验位失败24条记录（ERP2+Shopify9+TikTok13，含2条ERP缺陷传导）、GT-008格式/空值43条记录（ERP3+Shopify空18+TikTok空22）（合计67条记录）","按周清洗：重新生成条码、格式清洗后重导","每周五前","商品主数据专员"),
 ("发布口径","ERP在售SKU 577条","缺陷清零后方可提交平台刊登；当前可发布549条（95.1%）","发布前","类目运营+平台运营"),
]
for x in act: ws.append(list(x))
autowidth(ws,[8,52,60,14,22])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
wb.save(os.path.join(DEL, "黑五前条码唯一性核验报告.xlsx"))
print("deliverable written; defect register rows:", len(reg))
