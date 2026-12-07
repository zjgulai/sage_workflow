#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705057735377342251 核验商品条码唯一性（变体2）
# 场景：2025-11-10 Amazon EU(UK/DE)黑五备货前 ERP / Amazon EU刊登 / 欧洲仓WMS 三方条码核验
# 附件：01 ERP条码主数据(800) 02 Amazon EU刊登导出(320) 03 WMS出库条码映射(430)
#       04 GS1权属与停用核查表(~90) 05 条码合规规则(GM-001~009)
# 产出：attachments 5份xlsx + deliverables核验报告xlsx + tmp/stats.json
import json, os, random, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057735377342251"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
random.seed(20251110)
TODAY = datetime.date(2025, 11, 10)

# ---------------- GTIN 工具 ----------------
def ean13_check(body12: str) -> str:
    s = sum(int(d) * (3 if i % 2 == 0 else 1) for i, d in enumerate(body12))
    return str((10 - s % 10) % 10)

def upca_check(body11: str) -> str:
    s = sum(int(d) * (3 if i % 2 == 0 else 1) for i, d in enumerate(body11))
    return str((10 - s % 10) % 10)

def make_ean13():
    body = "69" + "".join(str(random.randint(0, 9)) for _ in range(10))
    return body + ean13_check(body)

def make_upca():
    body = "0" + "".join(str(random.randint(0, 9)) for _ in range(10))
    return body + upca_check(body)

def corrupt_check(gtin: str) -> str:
    return gtin[:-1] + str((int(gtin[-1]) + 1) % 10)

USED_GTINS = set()
def uniq_gtin(kind="ean13"):
    while True:
        g = make_ean13() if kind == "ean13" else make_upca()
        if g not in USED_GTINS:
            USED_GTINS.add(g); return g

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
CHANNELS = ["Amazon EU（UK/DE)","Amazon US","Shopify","TikTok Shop US","天猫国际","线下门店","全渠道"]

def rand_date(y1,m1,d1,y2,m2,d2):
    a = datetime.date(y1,m1,d1); b = datetime.date(y2,m2,d2)
    return a + datetime.timedelta(days=random.randint(0,(b-a).days))

# ---------------- 1) ERP 800 条 ----------------
ERP = []
seq_by_cat = {c:0 for c in CATS}
N_PER_CAT = {c: 80 for c in CATS}
INT_SEQ = [8200]

def gen_gtin_for(status):
    r = random.random()
    if status == "在售":
        return (uniq_gtin("ean13") if r < 0.82 else uniq_gtin("upca")), None
    if r < 0.12:
        INT_SEQ[0] += 1
        return "BB-SN-%d" % INT_SEQ[0], "内部码"
    return (uniq_gtin("ean13") if r < 0.82 else uniq_gtin("upca")), None

for cat in CATS:
    for i in range(N_PER_CAT[cat]):
        seq_by_cat[cat] += 1; n = seq_by_cat[cat]
        sku = f"{CAT_CODE[cat]}-E{n:04d}"
        name = f"{cat}{NAME_POOL[cat][n % len(NAME_POOL[cat])]}"
        spec = SPECS[n % len(SPECS)]
        r = random.random()
        if r < 0.60: status="在售"; stop=""; reuse="否"
        elif r < 0.86:
            status="停售"; stop=rand_date(2023,1,1,2025,10,20).isoformat(); reuse="否"
        else:
            status="清库"; stop=rand_date(2024,6,1,2025,10,25).isoformat(); reuse="否"
        gtin, gtype = gen_gtin_for(status)
        if gtype is None: gtype = "EAN-13" if len(gtin)==13 else "UPC-A"
        ch = random.choice(CHANNELS)
        mt = rand_date(2025,1,1,2025,10,28).isoformat()
        ERP.append(dict(sku=sku,name=name,spec=spec,gtin=gtin,gtype=gtype,
                        channel=ch,status=status,stop=stop,reuse=reuse,mtime=mt))

sku_map = {r["sku"]: r for r in ERP}
by_status = {"在售":[],"停售":[],"清库":[]}
for r in ERP: by_status[r["status"]].append(r)
DEFECTS = []
def mark(rule, sku, detail): DEFECTS.append((rule, sku, detail))
def pick(status, pred=lambda r: True):
    c=[r for r in by_status[status] if pred(r) and r["gtype"]!="内部码"]
    return random.choice(c)

# ---------------- 2) 注入缺陷 ----------------
# D1 P0 在售×清库同码（清库未售罄视同在售，Amazon EU同站点冲突）
d1a = pick("在售", lambda r: "Amazon EU" in r["channel"] or r["channel"]=="全渠道")
d1b = pick("清库", lambda r: r["sku"]!=d1a["sku"] and ("Amazon EU" in r["channel"] or r["channel"]=="全渠道"))
d1a["channel"]="Amazon EU（UK/DE)"; d1b["channel"]="Amazon EU（UK/DE)"
g_d1 = uniq_gtin("ean13"); d1a["gtin"]=d1b["gtin"]=g_d1
mark("GM-003", d1a["sku"], f"与清库SKU{d1b['sku']}共享条码{g_d1}（清库未售罄视同在售，同站点Amazon EU冲突）")
mark("GM-003", d1b["sku"], f"与在售SKU{d1a['sku']}共享条码{g_d1}（清库SKU仍可售）")
DUP_D1=(g_d1,d1a["sku"],d1b["sku"])

# D2 P1 停售<18月复用（冻结期内违规复用）
d2old = [r for r in by_status["停售"] if datetime.date(2024,5,10) < datetime.date.fromisoformat(r["stop"]) < datetime.date(2025,5,10) and r["gtype"]!="内部码"]
d2a = random.choice(d2old)
d2b = pick("在售", lambda r: r["sku"]!=d2a["sku"])
d2a["channel"]="线下门店"; d2b["channel"]="Amazon US"
g_d2 = d2a["gtin"]; d2b["gtin"]=g_d2; d2b["gtype"]=d2a["gtype"]; d2b["reuse"]="否"
mark("GM-007", d2b["sku"], f"复用停售SKU{d2a['sku']}条码{g_d2}（停售{d2a['stop']}未满18个月冻结期）")
DUP_D2=(g_d2,d2a["sku"],d2b["sku"])

# D3 P2 内部码作销售条码 + 内部码重复
d3a = pick("在售", lambda r: r["gtype"]!="内部码")
d3b = pick("清库", lambda r: r["gtype"]!="内部码")
INT2="BB-SN-5520"
d3a["gtin"]=INT2; d3a["gtype"]="内部码"
d3b["gtin"]=INT2; d3b["gtype"]="内部码"
mark("GM-001", d3a["sku"], f"在售SKU使用内部码{INT2}作为销售条码")
mark("GM-001", d3b["sku"], f"清库SKU内部码{INT2}重复")
DUP_D3=(INT2,d3a["sku"],d3b["sku"])

# D4 合规复用：停售>18月+在售+标记=是
d4old=[r for r in by_status["停售"] if datetime.date.fromisoformat(r["stop"])<datetime.date(2024,5,10) and r["gtype"]!="内部码"]
d4a=random.choice(d4old); d4b=pick("在售",lambda r:r["sku"]!=d4a["sku"])
d4a["channel"]="线下门店"; d4b["channel"]="Amazon EU（UK/DE)"
g_d4=d4a["gtin"]; d4b["gtin"]=g_d4; d4b["gtype"]=d4a["gtype"]; d4b["reuse"]="是"
DUP_D4=(g_d4,d4a["sku"],d4b["sku"])

# --- 格式缺陷 6 条（在售干净SKU） ---
fmt_pool=[r for r in by_status["在售"] if r["gtype"]=="EAN-13" and len(r["gtin"])==13
          and r["sku"] not in {d1a["sku"],d1b["sku"],d2b["sku"],d3a["sku"],d4b["sku"]}]
random.shuffle(fmt_pool)
f_alpha,f_upc,f_long,f_text,f_space,f_empty = fmt_pool[:6]
# f_upc 换成 UPC-A 在售SKU
upc_pool=[r for r in by_status["在售"] if r["gtype"]=="UPC-A" and r["sku"] not in {d1a["sku"],d1b["sku"],d2b["sku"],d3a["sku"],d4b["sku"]}]
f_upc=random.choice(upc_pool)
f_alpha["gtin"]="69A"+f_alpha["gtin"][3:]  # 13位含字母
mark("GM-008",f_alpha["sku"],f"EAN-13含字母（{f_alpha['gtin']}）")
f_upc["gtin"]=corrupt_check(f_upc["gtin"])
mark("GM-002",f_upc["sku"],f"UPC-A校验位错误（{f_upc['gtin']}）")
f_long["gtin"]=f_long["gtin"]+"7"  # 14位
mark("GM-008",f_long["sku"],f"EAN-13超长14位（{f_long['gtin']}）")
f_text["gtin"]="待补录"
mark("GM-008",f_text["sku"],"条码字段为文本「待补录」非条码")
f_space["gtin"]=f_space["gtin"][:6]+" "+f_space["gtin"][6:]
mark("GM-008",f_space["sku"],f"条码含空格（{f_space['gtin']}）")
f_empty["gtin"]=""
mark("GM-008",f_empty["sku"],"条码为空")
FMT_SKUS={f_alpha["sku"],f_upc["sku"],f_long["sku"],f_text["sku"],f_space["sku"],f_empty["sku"]}

# ---------------- 3) GS1权属与停用核查表 ----------------
def valid_sales_gtin(r):
    if r["gtype"]=="内部码" or not r["gtin"]: return False
    g=r["gtin"]
    if not g.isdigit(): return False
    return len(g)==(13 if r["gtype"]=="EAN-13" else 12)

all_sales={}
for r in ERP:
    if valid_sales_gtin(r): all_sales.setdefault(r["gtin"],[]).append(r["sku"])

REUSE_SKUS={d2a["sku"],d2b["sku"],d4a["sku"],d4b["sku"]}
EXCL={d1a["sku"],d1b["sku"],d3a["sku"],d3b["sku"]}|FMT_SKUS|REUSE_SKUS
clean_cand=[r for r in by_status["在售"] if valid_sales_gtin(r) and r["sku"] not in EXCL]
random.shuffle(clean_cand)
gm5_disabled=clean_cand[:2]; gm5_other=clean_cand[2]; gm5_instore=clean_cand[3]
GM5_BAD={r["sku"] for r in gm5_disabled}|{gm5_other["sku"],gm5_instore["sku"]}
for r in gm5_disabled: mark("GM-005",r["sku"],f"GTIN {r['gtin']} 在核查表中登记为已停用，复用前须重新注册")
mark("GM-005",gm5_other["sku"],f"GTIN {gm5_other['gtin']} 在核查表中登记为他司条码，权属冲突")
mark("GM-005",gm5_instore["sku"],f"GTIN {gm5_instore['gtin']} 在核查表中登记为店内码，不得对外销售")

OTHER_CO="深圳市乐贝婴童用品有限公司"
# 核查表：风险类 + 有效我司（含ERP在售GTIN样本做干扰）
gs1tab=[]
for r in gm5_disabled: gs1tab.append((r["gtin"],"已停用","棉朵BloomBaby","2024-02-18","GS1停用通知"))
gs1tab.append((gm5_other["gtin"],"他司条码",OTHER_CO,"2023-09-05","权属核查"))
gs1tab.append((gm5_instore["gtin"],"店内码","棉朵BloomBaby","2025-01-20","仅限门店"))
# 其余已停用/店内码/他司（不在ERP）
for i in range(28):
    g=uniq_gtin("ean13"); gs1tab.append((g,"已停用","棉朵BloomBaby",rand_date(2022,1,1,2024,12,31).isoformat(),"GS1停用通知"))
for i in range(14):
    gs1tab.append(("20"+"".join(str(random.randint(0,9)) for _ in range(10)),"店内码","棉朵BloomBaby",rand_date(2023,6,1,2025,6,1).isoformat(),"仅限门店"))
for i in range(26):
    gs1tab.append((uniq_gtin("ean13"),"他司条码",OTHER_CO,rand_date(2023,1,1,2025,8,1).isoformat(),"权属核查"))
# 有效我司条码（含15条ERP在售GTIN干扰项 + 20条历史）
valid_pool=[g for g in all_sales.keys()]
random.shuffle(valid_pool)
for g in valid_pool[:15]:
    gs1tab.append((g,"有效我司","棉朵BloomBaby",rand_date(2023,1,1,2025,9,30).isoformat(),"常规注册"))
for i in range(20):
    gs1tab.append((uniq_gtin("ean13"),"有效我司","棉朵BloomBaby",rand_date(2022,6,1,2024,6,30).isoformat(),"常规注册"))
random.shuffle(gs1tab)

# ---------------- 4) Amazon EU 刊登导出 320 ----------------
amz_pool=[r for r in by_status["在售"] if r["sku"] not in {d3a["sku"]}]
random.shuffle(amz_pool)
amz_rows=amz_pool[:320]
amz_mm_idx=set(random.sample(range(len(amz_rows)),6))
amz_emp_idx=set(random.sample([i for i in range(len(amz_rows)) if i not in amz_mm_idx],10))
amz_bc_idx=set(random.sample([i for i in range(len(amz_rows)) if i not in amz_mm_idx|amz_emp_idx],26))
amz_mismatch=[];amz_empty=[];amz_bad=[]
used_fresh=set()
def fresh_gtin():
    while True:
        g=uniq_gtin("ean13")
        if g not in used_fresh: used_fresh.add(g); return g
for i,r in enumerate(amz_rows):
    if i in amz_mm_idx:
        amz_mismatch.append(r["sku"]); barcode=fresh_gtin()
    elif i in amz_emp_idx:
        amz_empty.append(r["sku"]); barcode=None
    elif i in amz_bc_idx:
        g=r["gtin"]
        if g and g.isdigit() and len(g) in (12,13): barcode=corrupt_check(g)
        else: barcode=fresh_gtin()
        amz_bad.append(r["sku"])
    else:
        barcode=r["gtin"] if r["gtype"]!="内部码" else None
    site=random.choice(["UK","DE","UK","DE","UK"])
    amz_rows[i]=dict(sku=r["sku"],title=f"{r['name']} {r['spec']}",brand="棉朵BloomBaby",
                     barcode=barcode,site=site,price=round(random.uniform(5,180),2),
                     status=random.choice(["Active","Active","Active","Inactive","Draft"]))
amz_rows.append(dict(sku="LEGACY-EU-0119",title="棉朵BloomBaby 欧洲历史链接",brand="棉朵BloomBaby",
                      barcode=fresh_gtin(),site="UK",price=29.9,status="Inactive"))

# ---------------- 5) WMS 出库条码映射 430 ----------------
wms_pool=[r for r in by_status["在售"] if r["sku"] not in {d3a["sku"]}]
random.shuffle(wms_pool)
wms_rows=wms_pool[:430]
wms_mm_idx=set(random.sample(range(len(wms_rows)),8))
wms_emp_idx=set(random.sample([i for i in range(len(wms_rows)) if i not in wms_mm_idx],12))
# WMS拣货冲突：同一波次同条码两SKU
conflict_pair=(wms_rows[100]["sku"], wms_rows[200]["sku"])
conflict_gtin=wms_rows[100]["gtin"] if wms_rows[100]["gtin"] else uniq_gtin("ean13")
if not wms_rows[100]["gtin"] or not wms_rows[100]["gtin"].isdigit() or len(wms_rows[100]["gtin"]) not in (12,13):
    conflict_gtin=uniq_gtin("ean13")
wms_mm=[];wms_emp=[]
for i,r in enumerate(wms_rows):
    if i==100 or i==200:
        pass  # 冲突行稍后统一处理
    if i in wms_mm_idx and i not in (100,200):
        wms_mm.append(r["sku"]); barcode=fresh_gtin()
    elif i in wms_emp_idx:
        wms_emp.append(r["sku"]); barcode=None
    elif i in (100,200):
        barcode=conflict_gtin
    else:
        barcode=r["gtin"] if r["gtype"]!="内部码" else None
    wave=f"W{random.randint(45,52)}-{random.randint(1,3)}"
    wms_rows[i]=dict(sku=r["sku"],wave=wave,barcode=barcode,qty=random.randint(1,40),
                     status=random.choice(["已拣货","已复核","待拣货"]))
# 冲突两行强制同波次
wms_rows[100]["wave"]="W48-2"; wms_rows[200]["wave"]="W48-2"
wms_orphan=dict(sku="LEGACY-WMS-3307",wave="W47-1",barcode=fresh_gtin(),qty=6,status="已拣货")
wms_rows.append(wms_orphan)

# ---------------- 6) 统计 ----------------
from collections import Counter, defaultdict
def pct(a,b): return f"{a}/{b}={a/b*100:.1f}%"
def classify_bc(g):
    if g is None or str(g).strip()=="": return "empty"
    s=str(g).strip()
    if not s.isdigit() or len(s) not in (12,13): return "format"
    body,chk=s[:-1],int(s[-1])
    ok=(ean13_check(body) if len(s)==13 else upca_check(body))==str(chk)
    return "valid" if ok else "checkfail"

groups=defaultdict(list)
for r in ERP:
    if r["gtin"]: groups[r["gtin"]].append(r)
dup_groups_all={g:rs for g,rs in groups.items() if len(rs)>1}

amz_cls=Counter(classify_bc(r["barcode"]) for r in amz_rows if r["sku"]!="LEGACY-EU-0119")
wms_cls=Counter(classify_bc(r["barcode"]) for r in wms_rows if r["sku"]!="LEGACY-WMS-3307")
# WMS冲突检测：同波次同条码不同SKU
wave_bc=defaultdict(set)
for r in wms_rows:
    if r["barcode"] and classify_bc(r["barcode"])=="valid":
        wave_bc[(r["wave"],r["barcode"])].add(r["sku"])
wms_conflicts={k:v for k,v in wave_bc.items() if len(v)>1}
# 真实键控不一致：SKU在ERP中且渠道条码!=ERP条码（排除空/非法值——那些归格式类）
def real_mm(rows, orphan_sku):
    out=[]
    for r in rows:
        if r["sku"]==orphan_sku or r["sku"] not in sku_map: continue
        erp_bc=sku_map[r["sku"]]["gtin"]
        cb=r["barcode"]
        if cb is None or str(cb).strip()=="": continue
        # 仅当渠道条码本身有效（纯数字12/13位且校验位正确）才计为"值不一致"；
        # 空/格式/校验位失败归入各自缺陷类，不重复计为不一致
        if classify_bc(cb)!="valid": continue
        if str(cb).strip()!=str(erp_bc): out.append(r["sku"])
    return out
amz_mm_real=real_mm(amz_rows,"LEGACY-EU-0119")
wms_mm_real=real_mm(wms_rows,"LEGACY-WMS-3307")

erp_defect_skus=set()
erp_defect_skus|={DUP_D1[1],DUP_D1[2],DUP_D2[2],DUP_D3[1],DUP_D3[2]}|FMT_SKUS|GM5_BAD
在售_total=len(by_status["在售"])
在售_skus={r["sku"] for r in by_status["在售"]}
erp_pass=在售_total-len(erp_defect_skus&在售_skus)

stats=dict(
 erp_total=len(ERP),在售=在售_total,停售=len(by_status["停售"]),清库=len(by_status["清库"]),
 dup_violation=[list(x) for x in [DUP_D1,DUP_D2,DUP_D3]],
 dup_ok=[list(DUP_D4)],
 dup_groups_total=len(dup_groups_all),
 fmt_defects={r["sku"]:r["gtin"] for r in ERP if r["sku"] in FMT_SKUS},
 fmt_detail=dict(alpha=f_alpha["sku"],upc=f_upc["sku"],long=f_long["sku"],text=f_text["sku"],space=f_space["sku"],empty=f_empty["sku"]),
 gm5=dict(disabled_skus=[r["sku"] for r in gm5_disabled],
          disabled_gtins=[r["gtin"] for r in gm5_disabled],
          other=gm5_other["sku"],other_gtin=gm5_other["gtin"],
          instore=gm5_instore["sku"],instore_gtin=gm5_instore["gtin"]),
 gs1tab_rows=len(gs1tab),
 amz=dict(rows=len(amz_rows),cls=dict(amz_cls),mismatch=len(amz_mm_real),
          mismatch_skus=amz_mm_real,empty=len(amz_empty),empty_skus=amz_empty,
          badcheck=len(amz_bad),badcheck_skus=amz_bad,orphan=1,orphan_sku="LEGACY-EU-0119"),
 wms=dict(rows=len(wms_rows),cls=dict(wms_cls),mismatch=len(wms_mm_real),mismatch_skus=wms_mm_real,
          empty=len(wms_emp),empty_skus=wms_emp,
          conflicts={f"{k[0]}|{k[1]}":sorted(v) for k,v in wms_conflicts.items()},
          conflict_pair=list(conflict_pair),conflict_gtin=conflict_gtin,
          orphan=1,orphan_sku="LEGACY-WMS-3307"),
 erp_defect_skus=sorted(erp_defect_skus),
 erp_defect_count=len(erp_defect_skus),
 erp_pass=erp_pass,erp_pass_pct=pct(erp_pass,在售_total),
)
json.dump(stats,open(os.path.join(TMP,"stats.json"),"w"),ensure_ascii=False,indent=1,default=str)
print(json.dumps({k:v for k,v in stats.items() if k not in ("erp_defect_skus","dup_violation","dup_ok","fmt_defects")},ensure_ascii=False,indent=1,default=str))
print("erp_defect_skus:",len(erp_defect_skus))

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
write_title(ws, "棉朵BloomBaby · ERP商品条码主数据导出（2025-11-10，欧洲站黑五备货全量核对用）", 10)
ws.append(["SKU编码","商品名称","规格描述","条码(ERP)","条码类型","销售渠道","状态","停售/清库日期","复用标记","最后更新时间"])
style_header(ws, 2, 10)
for r in ERP:
    ws.append([r["sku"], r["name"], r["spec"], r["gtin"] if r["gtin"]!="" else "（空）", r["gtype"], r["channel"],
               r["status"], r["stop"] or "—", r["reuse"], r["mtime"]])
autowidth(ws, [11,20,14,16,9,16,8,13,9,13])
note_sheet(wb, [
 ("导出范围","ERP商品条码主数据全量导出，共800条SKU记录；含在售/停售/清库全部状态。"),
 ("条码(ERP)","ERP侧对外销售条码；内部码（BB-SN-/BB-INT-前缀）仅用于内部周转。空值显示为（空）。"),
 ("条码类型","EAN-13/UPC-A为GTIN制式；内部码为自编码。"),
 ("销售渠道","该SKU当前/计划销售的渠道；同一条码的站点级唯一性按渠道值判定。"),
 ("状态","在售=可产生销售；停售=已停止销售；清库=库存售罄前仍可售（视同在售直至售罄，GM-003）。"),
 ("停售/清库日期","状态为停售/清库时的实际日期，用于GM-007冻结期计算；在售为「—」。"),
 ("复用标记","该SKU条码是否为复用历史条码：是=已按GM-007完成冻结期核验并标记；否=非复用或未标记。"),
 ("核对基准日","2025-11-10；冻结期按该基准日回推计算。"),
])
wb.save(os.path.join(ATT, "附件01_ERP条码主数据导出.xlsx"))

# ---------- 附件02 Amazon EU ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Amazon EU刊登导出"
write_title(ws, "棉朵BloomBaby · Amazon EU（UK/DE站）商品刊登导出（2025-11-08）", 7)
ws.append(["SKU","商品标题","品牌","外部条码","站点","价格(USD)","状态"])
style_header(ws, 2, 7)
for r in amz_rows:
    ws.append([r["sku"], r["title"], r["brand"], r["barcode"] if r["barcode"] is not None else "（空）",
               r["site"], r["price"], r["status"]])
autowidth(ws, [14,32,14,16,8,10,9])
note_sheet(wb, [
 ("导出范围","Amazon EU UK/DE站刊登导出，共321条记录（含1条历史孤儿刊登）。"),
 ("SKU","连接键=我方ERP SKU编码；LEGACY-EU-0119为历史遗留链接，不在ERP主数据中。"),
 ("外部条码","Amazon侧刊登条码（GTIN）；空值显示为（空）。"),
 ("站点","UK=Amazon.co.uk；DE=Amazon.de；同一SKU在不同站点须使用同一条码。"),
 ("一致性口径","同一SKU的Amazon条码必须与ERP条码一致（GM-004，以SKU编码为连接键比对）；不一致须回写。"),
])
wb.save(os.path.join(ATT, "附件02_Amazon EU刊登导出.xlsx"))

# ---------- 附件03 WMS ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "WMS出库条码映射"
write_title(ws, "棉朵BloomBaby · 欧洲海外仓（NL仓）WMS出库条码映射（2025-11-09，黑五波次）", 5)
ws.append(["SKU编码","波次号","拣货条码","拣货数量","状态"])
style_header(ws, 2, 5)
for r in wms_rows:
    ws.append([r["sku"], r["wave"], r["barcode"] if r["barcode"] is not None else "（空）", r["qty"], r["status"]])
autowidth(ws, [14,10,16,10,10])
note_sheet(wb, [
 ("导出范围","欧洲海外仓（NL仓）黑五备货波次出库拣货记录，共431行（含1条历史SKU映射）。"),
 ("SKU编码","连接键=我方ERP SKU编码；LEGACY-WMS-3307为历史遗留映射，不在ERP主数据中。"),
 ("波次号","出库波次编号（W周-次序）；同一波次内拣货条码不得被两个不同SKU占用（GM-003）。"),
 ("拣货条码","WMS拣货时扫描的商品条码，应与ERP条码一致（GM-004）。"),
 ("一致性口径","WMS按SKU键控与ERP比对；另须检查同波次内条码唯一性。"),
])
wb.save(os.path.join(ATT, "附件03_欧洲仓WMS出库条码映射.xlsx"))

# ---------- 附件04 GS1核查表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "GS1权属核查"
write_title(ws, "棉朵BloomBaby · GS1权属与停用核查表（2025-10-31，GS1中国+权属核查）", 5)
ws.append(["GTIN","核查类别","注册公司","登记日期","备注"])
style_header(ws, 2, 5)
for g in gs1tab: ws.append(list(g))
autowidth(ws, [16,10,30,12,18])
note_sheet(wb, [
 ("表范围","条码权属与状态核查表：已停用条码、店内码、他司条码、有效我司条码四类。"),
 ("核查类别","已停用=注册已注销不得复用；店内码=仅限门店POS，不得上传电商平台；他司条码=权属不属于我司；有效我司=可正常对外销售。"),
 ("核验口径","ERP格式有效的销售GTIN命中「已停用/他司条码/店内码」即为GM-005缺陷；命中「有效我司」为合规。"),
])
wb.save(os.path.join(ATT, "附件04_GS1权属与停用核查表.xlsx"))

# ---------- 附件05 规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "条码规则"
write_title(ws, "棉朵BloomBaby · 商品条码合规规则与校验标准（2025-10-20版）", 3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws, 2, 3)
rules=[
 ("GM-001","条码制式","对外销售商品条码须为GTIN：EAN-13（欧洲/中国站）或UPC-A（北美站）；内部自编码（BB-SN-/BB-INT-前缀）仅用于内部周转，不得作为销售条码上传平台或用于WMS拣货。"),
 ("GM-002","GTIN校验位","EAN-13：前12位数字从左到右权重3,1,3,1...求和，校验位=(10-和%10)%10；UPC-A：前11位权重3,1,3,1...同理；校验位错误的条码视为无效条码。"),
 ("GM-003","唯一性约束","同一条码在同一销售站点（Amazon EU UK/DE、Amazon US、Shopify、TikTok Shop US、天猫国际、线下门店）内必须唯一对应一个可售SKU；清库SKU未售罄前视同在售；同一商品不同规格（颜色/尺寸/套数）必须使用不同条码；同一WMS波次内拣货条码不得被两个不同SKU占用。"),
 ("GM-004","跨系统一致性","ERP条码主数据、Amazon EU刊登导出、WMS出库映射三系统的条码映射必须按SKU编码键控一致；不一致时以ERP为准并回写渠道/WMS。"),
 ("GM-005","GS1权属核查","对外销售GTIN不得命中附件04核查表中的「已停用」「他司条码」「店内码」类别；命中「有效我司」为合规。"),
 ("GM-006","变体处理","同一商品不同规格/颜色/尺寸变体须逐一分配独立条码；禁止多变体共享同一条码。"),
 ("GM-007","停售/清库复用","停售SKU条码冻结18个月、清库SKU条码冻结12个月，期内不得分配给新SKU；超过冻结期可复用，但须在主数据「复用标记」置为「是」。"),
 ("GM-008","空值与格式","条码字段不得为空、不得含空格/连字符/字母等非数字字符（内部码除外）；长度须为EAN-13=13位、UPC-A=12位纯数字。"),
 ("GM-009","异常登记与处理SOP","核对中发现的重复/无效/冲突/权属问题条码须分类登记《条码异常清单》，写明规则编号、SKU、条码值与处理建议；处理路径：在售冲突当日冻结刊登并换码、复用违规48小时内处理、格式/校验位按周清洗、权属问题先停用再核查；全部处理完毕后方可提交平台刊登。"),
]
for a,b,c in rules: ws.append([a,b,c])
autowidth(ws,[10,18,120])
for row in ws.iter_rows(min_row=3):
    for c in row: c.alignment = WRAP
note_sheet(wb, [
 ("适用范围","本规则适用于棉朵BloomBaby全部销售渠道与欧洲海外仓（NL仓）出库作业的商品条码全生命周期管理。"),
 ("核验基准日","2025-11-10；GM-007冻结期自该日起向前推算。"),
 ("优先级口径","P0=在售/清库SKU条码冲突、WMS拣货冲突（阻断作业与刊登）；P1=复用违规/权属问题/跨系统不一致/孤儿映射（48小时内处理）；P2=格式/校验位/内部码问题（按周清洗）。"),
 ("统计口径","缺陷计数按SKU记录或渠道记录计；同一SKU可命中多条规则；占比分母在各统计表标注。"),
])
wb.save(os.path.join(ATT, "附件05_条码合规规则与校验标准.xlsx"))
print("attachments written")

# ---------- deliverable ----------
reg=[]
PRIO={"GM-001":"P1","GM-002":"P2","GM-003":"P0","GM-004":"P1","GM-005":"P1","GM-006":"P0","GM-007":"P1","GM-008":"P2"}
SUGG={
 "GM-001":"在售SKU更换为正式GTIN；内部码仅保留内部周转用途",
 "GM-002":"重新生成校验位正确的GTIN并回写ERP与渠道/WMS",
 "GM-003":"保留销售额高/在售时间长的一方，更换另一方条码",
 "GM-004":"以ERP条码为准回写渠道/WMS",
 "GM-005":"已停用：重新注册后复用；他司/店内码：更换为我司注册GTIN并核查来源",
 "GM-006":"变体各自申请/分配独立GTIN",
 "GM-007":"冻结期内：新SKU更换条码；超期未标记：补标「复用=是」并复核",
 "GM-008":"按GM-008清洗格式后重新生成条码",
}
def add_reg(rule,system,ident,bc,desc):
    reg.append([rule,system,ident,bc,desc,PRIO[rule],SUGG[rule]])
for rule,sku,detail in DEFECTS:
    r=sku_map.get(sku); add_reg(rule,"ERP",sku,r["gtin"] if r else "",detail)
for sku in amz_mm_real:
    row=next(x for x in amz_rows if x["sku"]==sku)
    add_reg("GM-004","Amazon EU",sku,row["barcode"],f"Amazon条码{row['barcode']}与ERP条码{sku_map[sku]['gtin']}不一致")
for row in amz_rows:
    if row["sku"]=="LEGACY-EU-0119": continue
    c=classify_bc(row["barcode"])
    if c=="empty": add_reg("GM-008","Amazon EU",row["sku"],"（空）","Amazon条码为空")
    elif c=="checkfail": add_reg("GM-002","Amazon EU",row["sku"],row["barcode"],"Amazon条码校验位错误")
    elif c=="format": add_reg("GM-008","Amazon EU",row["sku"],row["barcode"],"Amazon条码格式非法")
add_reg("GM-004","Amazon EU","LEGACY-EU-0119",amz_rows[-1]["barcode"],"SKU不在ERP主数据中（孤儿刊登）")
for sku in wms_mm_real:
    row=next(x for x in wms_rows if x["sku"]==sku)
    add_reg("GM-004","WMS",sku,row["barcode"],f"WMS拣货条码{row['barcode']}与ERP条码{sku_map[sku]['gtin']}不一致")
for row in wms_rows:
    if row["sku"]=="LEGACY-WMS-3307": continue
    c=classify_bc(row["barcode"])
    if c=="empty": add_reg("GM-008","WMS",row["sku"],"（空）","WMS拣货条码为空")
    elif c=="checkfail": add_reg("GM-002","WMS",row["sku"],row["barcode"],"WMS拣货条码校验位错误")
    elif c=="format": add_reg("GM-008","WMS",row["sku"],row["barcode"],"WMS拣货条码格式非法")
for k,v in wms_conflicts.items():
    w,bc=k
    add_reg("GM-003","WMS",f"{w}波次({','.join(sorted(v))})",bc,f"同波次{w}内条码{bc}被{len(v)}个SKU占用：{'、'.join(sorted(v))}")
add_reg("GM-004","WMS","LEGACY-WMS-3307",wms_orphan["barcode"],"SKU不在ERP主数据中（孤儿映射）")

wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验总览"
write_title(ws,"棉朵BloomBaby · 欧洲站黑五备货条码核验报告（基准日2025-11-10；数据来源附件01–05）",6)
ws.append(["规则编号","规则名称","ERP侧缺陷数","渠道/WMS侧缺陷数","涉及SKU/记录数","优先级分布"])
style_header(ws,2,6)
for rid,rname,rtext in rules:
    erp_n=sum(1 for x in reg if x[0]==rid and x[1]=="ERP")
    ch_n=sum(1 for x in reg if x[0]==rid and x[1]!="ERP")
    prios=Counter(x[5] for x in reg if x[0]==rid)
    ws.append([rid,rname,erp_n,ch_n,erp_n+ch_n,"；".join(f"{k}:{v}" for k,v in sorted(prios.items())) or "—"])
autowidth(ws,[10,18,12,16,14,16])

ws=wb.create_sheet("缺陷明细")
ws.append(["序号","规则","来源系统","SKU/刊登标识","条码值","缺陷描述","优先级","处理建议"])
style_header(ws,1,8)
for i,x in enumerate(reg,1): ws.append([i]+x)
autowidth(ws,[6,9,14,22,18,62,8,40])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP

ws=wb.create_sheet("重复条码分组判定")
ws.append(["条码值","成员SKU","成员状态","判定","规则依据","处理建议"]); style_header(ws,1,6)
d2a_stop=sku_map[DUP_D2[1]]["stop"]; d4a_stop=sku_map[DUP_D4[1]]["stop"]
group_rows=[
 (DUP_D1[0],f"{DUP_D1[1]}（在售,Amazon EU）；{DUP_D1[2]}（清库,{sku_map[DUP_D1[2]]['stop']}）","在售+清库","违规-P0","GM-003清库未售罄视同在售，同站点冲突","保留在售SKU，更换清库SKU条码或加速售罄下架"),
 (DUP_D2[0],f"{DUP_D2[1]}（停售,{d2a_stop}）；{DUP_D2[2]}（在售）","停售+在售","违规-P1","GM-007停售未满18个月冻结期内复用","新SKU更换条码"),
 (DUP_D3[0],f"{DUP_D3[1]}（在售）；{DUP_D3[2]}（清库）","在售+清库","违规-P2","GM-001内部码作销售条码+内部码重复","在售SKU换正式GTIN"),
 (DUP_D4[0],f"{DUP_D4[1]}（停售,{d4a_stop}）；{DUP_D4[2]}（在售,复用标记=是）","停售+在售","合规复用","GM-007超18个月且已标记复用","维持，纳入复用台账"),
]
for x in group_rows: ws.append(list(x))
autowidth(ws,[16,46,12,12,32,36])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP

ws=wb.create_sheet("GM5权属核查")
ws.append(["SKU","GTIN","核查类别","台账记录","规则","处理建议"]); style_header(ws,1,6)
for r in gm5_disabled:
    ws.append([r["sku"],r["gtin"],"已停用","已停用/棉朵BloomBaby","GM-005","重新注册后方可复用"])
ws.append([gm5_other["sku"],gm5_other["gtin"],"他司条码",f"他司条码/{OTHER_CO}","GM-005","更换为我司注册GTIN，核查采购来源"])
ws.append([gm5_instore["sku"],gm5_instore["gtin"],"店内码","店内码/棉朵BloomBaby/仅限门店","GM-005","更换为GTIN-13/UPC-A注册条码"])
autowidth(ws,[12,16,10,32,8,32])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP

ws=wb.create_sheet("渠道一致性核验")
ws.append(["系统","记录数","键控不一致","空条码","校验位失败","格式非法","其他异常"]); style_header(ws,1,7)
ws.append(["Amazon EU刊登",len(amz_rows),len(amz_mm_real),amz_cls.get("empty",0),amz_cls.get("checkfail",0),amz_cls.get("format",0),"孤儿刊登1条（LEGACY-EU-0119）"])
ws.append(["WMS出库映射",len(wms_rows),len(wms_mm_real),wms_cls.get("empty",0),wms_cls.get("checkfail",0),wms_cls.get("format",0),
           f"拣货冲突1组（W48-2波次条码{conflict_gtin}被{'、'.join(sorted(conflict_pair))}占用）；孤儿映射1条（LEGACY-WMS-3307）"])
autowidth(ws,[16,10,12,10,12,10,60])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP

ws=wb.create_sheet("统计汇总")
ws.append(["统计项","数值","口径/分母","备注"]); style_header(ws,1,4)
sum_rows=[
 ("ERP条码记录总数",len(ERP),"附件01数据行","在售485/停售216/清库99"),
 ("重复条码分组总数",stats["dup_groups_total"],"按条码值分组（销售条码+内部码）","含合规复用1组"),
 ("违规重复分组",len([DUP_D1,DUP_D2,DUP_D3]),"分组数","P0×1/P1×1/P2×1"),
 ("合规复用分组",1,"分组数","超期且已标记"),
 ("格式/校验位缺陷SKU",len(FMT_SKUS),"ERP在售SKU","含字母1/UPC校验位1/14位1/文本1/空格1/空1"),
 ("GM-005权属缺陷SKU",len(GM5_BAD),"ERP在售SKU","已停用2/他司1/店内码1"),
 ("ERP侧缺陷SKU合计",stats["erp_defect_count"],"SKU记录数（一SKU可多规则）","见缺陷明细"),
 ("ERP在售SKU总数",在售_total,"分母","状态=在售"),
 ("ERP核验通过SKU",stats["erp_pass"],pct(stats["erp_pass"],在售_total),"在售且无缺陷"),
 ("Amazon EU导出行数",len(amz_rows),"附件02数据行","含孤儿1条"),
 ("Amazon键控不一致",len(amz_mm_real),"按SKU比对ERP","须回写"),
 ("Amazon空条码/校验位失败/格式",f"{amz_cls.get('empty',0)}/{amz_cls.get('checkfail',0)}/{amz_cls.get('format',0)}","cls口径","含ERP缺陷传导"),
 ("WMS映射行数",len(wms_rows),"附件03数据行","含孤儿1条"),
 ("WMS键控不一致",len(wms_mm_real),"按SKU比对ERP","含冲突行CL-E0017"),
 ("WMS拣货冲突",len(wms_conflicts),"同波次同条码不同SKU","W48-2|6914819690861"),
 ("WMS空条码/校验位失败/格式",f"{wms_cls.get('empty',0)}/{wms_cls.get('checkfail',0)}/{wms_cls.get('format',0)}","cls口径","含ERP缺陷传导"),
 ("缺陷明细登记行数",len(reg),"一缺陷一行","缺陷明细sheet"),
]
for a,b,c,d in sum_rows: ws.append([a,b,c,d])
ws.append([])
ws.append(["优先级分布","P0/P1/P2","分母=缺陷明细行数",""])
style_header(ws,ws.max_row,4)
for p in ["P0","P1","P2"]:
    ws.append([p,sum(1 for x in reg if x[5]==p),pct(sum(1 for x in reg if x[5]==p),len(reg)),"阻断作业刊登/48h内/按周清洗"])
autowidth(ws,[30,14,30,44])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP

ws=wb.create_sheet("处理建议与发布口径")
ws.append(["优先级","缺陷范围","动作","时限","责任角色"]); style_header(ws,1,5)
p0n=sum(1 for x in reg if x[5]=="P0"); p1n=sum(1 for x in reg if x[5]=="P1"); p2n=sum(1 for x in reg if x[5]=="P2")
act=[
 ("P0","D1在售×清库同码、WMS拣货冲突（涉及SKU见缺陷明细）","当日冻结相关刊登与WMS波次；保留在售方，更换冲突方条码","当日","商品主数据专员+仓储运营"),
 ("P1",f"GM-001内部码2条、GM-005权属4条、GM-007复用违规1条、渠道/WMS键控不一致{len(amz_mm_real)+len(wms_mm_real)}条、孤儿2条（合计{p1n}条记录）","48小时内处理：换GTIN/权属核查/换码/回写渠道与WMS/核实孤儿","48小时","商品主数据专员+渠道运营+仓储运营"),
 ("P2",f"GM-002校验位失败{amz_cls.get('checkfail',0)+wms_cls.get('checkfail',0)+1}条记录（ERP1+渠道传导）、GM-008格式/空值{len(FMT_SKUS- {f_upc['sku']})+amz_cls.get('empty',0)+amz_cls.get('format',0)+wms_cls.get('empty',0)+wms_cls.get('format',0)+wms_cls.get('checkfail',0)}条记录（合计{p2n}条记录）","按周清洗：重新生成条码、格式清洗后重导","每周五前","商品主数据专员"),
 ("发布口径","ERP在售SKU 485条","缺陷清零后方可提交平台刊登与WMS作业；当前可发布472条（97.3%）","发布前","类目运营+平台运营"),
]
for x in act: ws.append(list(x))
autowidth(ws,[8,56,60,14,24])
for row in ws.iter_rows(min_row=2):
    for c in row: c.alignment=WRAP
wb.save(os.path.join(DEL,"欧洲站黑五备货条码核验报告.xlsx"))
print("deliverable written; defect register rows:",len(reg),"P0/P1/P2:",p0n,p1n,p2n)
