# -*- coding: utf-8 -*-
"""题 7705056819790941992 · 库存健康与清理工作流/识别商品临期风险
生成 5 份附件 xlsx + 派生数据 tmp/expiry_derived.json
场景：2025-11-01 质量与库存团队识别有保质期SKU的临期/过期风险批次。
口径：附件为「批次未售在库明细」——每行=一个生产批次当前未售出的
四仓在库+在途；SKU分仓合计与 _shared 库存快照一致（脚本断言）。
保质期：洗护/湿巾24个月，纸尿裤36个月；到期日=生产日期+保质期月数。
"""
import json, os, calendar
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705056819790941992"
OUT = f"{BASE}/attachments"
TMP = f"{BASE}/tmp"
os.makedirs(OUT, exist_ok=True)

bold = Font(bold=True)
hdr_fill = PatternFill("solid", fgColor="D9E1F2")
warn_fill = PatternFill("solid", fgColor="FCE4D6")

def style_header(ws, row=1):
    for c in ws[row]:
        c.font = bold
        c.fill = hdr_fill

BASE_DATE = date(2025, 11, 1)

def add_months(d, m):
    y = d.year + (d.month - 1 + m) // 12
    mo = (d.month - 1 + m) % 12 + 1
    day = min(d.day, calendar.monthrange(y, mo)[1])
    return date(y, mo, day)

# ============================================================
# SKU主数据：保质期/周均销量/分仓库存目标（与 _shared 库存快照一致）
#   sku: (名称, 保质期月数, 周均销量件, 杭州, FBA美西, FBA欧洲, 墨西哥, 在途)
# ============================================================
SKU_META = {
    "BS-300": ("二类婴儿洗发沐浴250ml", 24, 391, 739, 142, 233, 149, 157),
    "CM-50":  ("护臀膏50ml",            24, 136, 661, 515, 155, 148, 295),
    "FW-80":  ("婴儿湿巾80抽",          24,  75, 738, 511, 166, 137,   4),
    "NB-DB01":("纸尿裤日用NB",          36, 101, 883, 365, 315,  80,  97),
    "NB-DB02":("纸尿裤夜用NB+",         36, 221, 560, 345, 274,   5,  46),
    "NB-Pull":("拉拉裤NB",              36, 273, 270, 391,  44,  12, 144),
}

# ============================================================
# 批次未售在库明细
# 每SKU列表: (批次后缀, 生产日期, 保质期月数, {hz,us,eu,mx,tr} 或 "AUTO")
# AUTO = 最后一个批次，自动补齐至分仓目标（含全部在途）
# ============================================================
BATCHES = {
"BS-300": [
    ("2303", "2023-03-10", 24, {"hz":30, "us":0,  "eu":0,  "mx":8,  "tr":0}),
    ("2306", "2023-06-15", 24, {"hz":50, "us":5,  "eu":3,  "mx":10, "tr":0}),
    ("2309", "2023-09-08", 24, {"hz":90, "us":12, "eu":8,  "mx":15, "tr":0}),
    ("2311", "2023-11-20", 24, {"hz":130,"us":20, "eu":12, "mx":20, "tr":0}),
    ("2402", "2024-02-12", 24, {"hz":160,"us":25, "eu":18, "mx":28, "tr":0}),
    ("2405", "2024-05-18", 24, {"hz":140,"us":30, "eu":40, "mx":28, "tr":0}),
    ("2408", "2024-08-10", 24, {"hz":110,"us":20, "eu":60, "mx":20, "tr":0}),
    ("2411", "2024-11-15", 24, "AUTO"),
],
"CM-50": [
    ("2304", "2023-04-05", 24, {"hz":40, "us":10, "eu":5,  "mx":8,  "tr":0}),
    ("2308", "2023-08-20", 24, {"hz":70, "us":20, "eu":8,  "mx":12, "tr":0}),
    ("2310", "2023-10-12", 24, {"hz":90, "us":30, "eu":10, "mx":15, "tr":0}),
    ("2312", "2023-12-15", 24, {"hz":110,"us":45, "eu":15, "mx":20, "tr":0}),
    ("2403", "2024-03-08", 24, {"hz":130,"us":60, "eu":20, "mx":25, "tr":0}),
    ("2406", "2024-06-22", 24, {"hz":120,"us":80, "eu":25, "mx":22, "tr":0}),
    ("2409", "2024-09-14", 24, {"hz":101,"us":120,"eu":30, "mx":20, "tr":0}),
    ("2412", "2024-12-10", 24, "AUTO"),
],
"FW-80": [
    ("2305", "2023-05-20", 24, {"hz":60, "us":15, "eu":10, "mx":12, "tr":0}),
    ("2309", "2023-09-25", 24, {"hz":85, "us":30, "eu":15, "mx":18, "tr":0}),
    ("2311", "2023-11-08", 24, {"hz":120,"us":45, "eu":20, "mx":22, "tr":0}),
    ("2402", "2024-02-18", 24, {"hz":140,"us":70, "eu":25, "mx":25, "tr":0}),
    ("2406", "2024-06-10", 24, {"hz":160,"us":100,"eu":30, "mx":28, "tr":0}),
    ("2410", "2024-10-22", 24, {"hz":173,"us":140,"eu":40, "mx":27, "tr":0}),
    ("2502", "2025-02-14", 24, "AUTO"),
],
"NB-DB01": [
    ("2306", "2023-06-10", 36, {"hz":80,  "us":20, "eu":15, "mx":10, "tr":0}),
    ("2310", "2023-10-20", 36, {"hz":110, "us":35, "eu":25, "mx":12, "tr":0}),
    ("2402", "2024-02-15", 36, {"hz":140, "us":50, "eu":35, "mx":15, "tr":0}),
    ("2406", "2024-06-18", 36, {"hz":160, "us":70, "eu":45, "mx":13, "tr":0}),
    ("2410", "2024-10-10", 36, {"hz":200, "us":90, "eu":80, "mx":15, "tr":0}),
    ("2503", "2025-03-12", 36, "AUTO"),
],
"NB-DB02": [
    ("2308", "2023-08-05", 36, {"hz":60,  "us":25, "eu":20, "mx":1,  "tr":0}),
    ("2312", "2023-12-10", 36, {"hz":90,  "us":40, "eu":30, "mx":1,  "tr":0}),
    ("2404", "2024-04-15", 36, {"hz":110, "us":55, "eu":40, "mx":1,  "tr":0}),
    ("2408", "2024-08-20", 36, {"hz":130, "us":70, "eu":55, "mx":1,  "tr":0}),
    ("2412", "2024-12-05", 36, {"hz":170, "us":90, "eu":80, "mx":1,  "tr":0}),
    ("2505", "2025-05-10", 36, "AUTO"),
],
"NB-Pull": [
    ("2307", "2023-07-18", 36, {"hz":30,  "us":40, "eu":8,  "mx":2,  "tr":0}),
    ("2311", "2023-11-22", 36, {"hz":45,  "us":60, "eu":12, "mx":2,  "tr":0}),
    ("2403", "2024-03-10", 36, {"hz":55,  "us":85, "eu":14, "mx":2,  "tr":0}),
    ("2407", "2024-07-15", 36, {"hz":70,  "us":100,"eu":10, "mx":2,  "tr":0}),
    ("2411", "2024-11-08", 36, {"hz":70,  "us":80, "eu":0,  "mx":4,  "tr":0}),
    ("2504", "2025-04-12", 36, "AUTO"),
],
}

# ============================================================
# 展开批次并补齐 AUTO
# ============================================================
rows = []  # dict per batch
for sku, blist in BATCHES.items():
    name, shelf, weekly, t_hz, t_us, t_eu, t_mx, t_tr = SKU_META[sku]
    target = {"hz": t_hz, "us": t_us, "eu": t_eu, "mx": t_mx, "tr": t_tr}
    # AUTO = 最后一个批次，自动补齐至分仓目标（含全部在途）
    used_nonauto = {"hz":0,"us":0,"eu":0,"mx":0,"tr":0}
    for suffix, pdate, sm, alloc in blist:
        if alloc == "AUTO": continue
        for k in used_nonauto: used_nonauto[k] += alloc[k]
    for suffix, pdate, sm, alloc in blist:
        if alloc == "AUTO":
            alloc = {k: target[k]-used_nonauto[k] for k in target}
            assert all(v >= 0 for v in alloc.values()), (sku, suffix, alloc)
        prod = date.fromisoformat(pdate)
        expiry = add_months(prod, sm)
        days_to = (expiry - BASE_DATE).days
        stock_total = alloc["hz"]+alloc["us"]+alloc["eu"]+alloc["mx"]
        unsold = stock_total + alloc["tr"]
        # 可售天数 = 在库量(不含在途) / 周均 × 7
        cover_days = round(stock_total/weekly*7, 1) if weekly>0 else None
        rows.append({
            "sku": sku, "name": name, "batch": f"{sku}-{suffix}", "prod": pdate,
            "shelf": sm, "expiry": expiry.isoformat(), "days_to": days_to,
            "hz": alloc["hz"], "us": alloc["us"], "eu": alloc["eu"], "mx": alloc["mx"],
            "tr": alloc["tr"], "stock_total": stock_total, "unsold": unsold,
            "weekly": weekly, "cover_days": cover_days,
        })
    # SKU合计校验
    s = {k: sum(r[k] for r in rows if r["sku"]==sku) for k in ["hz","us","eu","mx","tr"]}
    assert s == target, (sku, s, target)

# ============================================================
# 风险分级（LX-03 + LX-04周转标记）
# ============================================================
def risk_of(days_to, cover_days):
    if days_to < 0:
        return "过期", "立即下架+报废评估"
    if days_to <= 90:
        base = "高危临期"
    elif days_to <= 180:
        base = "临期"
    elif days_to <= 365:
        base = "关注"
    else:
        return "正常", "正常运营"
    # 周转判定：可售天数 > 距到期天数 → 到期前无法售完
    flag = ""
    if cover_days is not None and cover_days > days_to:
        flag = "到期前无法售完"
    return base + ("·" + flag if flag else ""), {"高危临期":"优先清理","临期":"监控+促销加速","关注":"正常运营+监控"}[base.split("·")[0]]

for r in rows:
    r["risk"], r["action"] = risk_of(r["days_to"], r["cover_days"])

# 汇总
def tier_key(risk):
    for t in ["过期", "高危临期", "临期", "关注", "正常"]:
        if risk.startswith(t): return t
    return "?"

summary = {}
for r in rows:
    t = tier_key(r["risk"])
    summary.setdefault(t, {"batches":0, "unsold":0})
    summary[t]["batches"] += 1
    summary[t]["unsold"] += r["unsold"]
print("="*70)
for sku in BATCHES:
    print(f"--- {sku} {SKU_META[sku][0]} 保质期{SKU_META[sku][1]}月 周均{SKU_META[sku][2]}/周 ---")
    for r in [x for x in rows if x["sku"]==sku]:
        print(f"  {r['batch']:14s} 产{r['prod']} 到期{r['expiry']} 距{r['days_to']:>5}天 在库{r['stock_total']:>5} 在途{r['tr']:>4} 可售{r['cover_days'] if r['cover_days'] is None else str(r['cover_days'])+'天':>8} | {r['risk']}")
print("="*70)
print("风险层级汇总(批次数/未售量):")
for t in ["过期","高危临期","临期","关注","正常"]:
    if t in summary: print(f"  {t}: {summary[t]}")
json.dump({"rows": rows, "summary": summary}, open(f"{TMP}/expiry_derived.json","w"), ensure_ascii=False, indent=1)
print("saved", f"{TMP}/expiry_derived.json")
