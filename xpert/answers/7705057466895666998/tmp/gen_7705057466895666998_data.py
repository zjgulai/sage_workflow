# -*- coding: utf-8 -*-
"""题 7705057466895666998 · 商品安全事件与召回工作流/识别受影响商品批次
生成 6 份附件 xlsx + 派生数据 tmp/recall_derived.json
场景：BS-300 二类婴儿洗发沐浴 MIT 超标，供应商产线 P2 防腐剂配比泵
2025-09-05~09-24 计量漂移，需按缺陷窗口识别受影响批次并界定召回范围。
所有批次分配数字手工给定并断言 合计=生产量，保证可复算。
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705057466895666998"
OUT = f"{BASE}/attachments"
TMP = "/Users/pray/project/xpert/answers/7705057466895666998/tmp"
os.makedirs(OUT, exist_ok=True)

bold = Font(bold=True)
hdr_fill = PatternFill("solid", fgColor="D9E1F2")
warn_fill = PatternFill("solid", fgColor="FCE4D6")

def style_header(ws, row=1):
    for c in ws[row]:
        c.font = bold
        c.fill = hdr_fill

# ============================================================
# 批次主数据：10 个内部批次
# key: 内部批次号
#  supplier: 供应商批次号, prod_start/prod_end: 生产日期区间,
#  qty: 生产(=入库)数量, in_date: 入库日期, grade: 预期分级(A/B/C)
#  alloc: [杭州在库, FBA美西在库, FBA欧洲在库, 墨西哥仓在库, 在途, US已售, EU已售, Shopify已售, TikTok已售, ML已售]
# ============================================================
BATCHES = [
    # 内部批次        供应商批次    生产起      生产止      数量   入库日      分级
    ("RK-20250822-01", "P-2508-18", "2025-08-18", "2025-08-20", 1300, "2025-08-22", "C",
     [15, 55, 40, 0, 0, 540, 310, 140, 120, 80]),
    ("RK-20250901-01", "P-2508-28", "2025-08-28", "2025-08-30", 1400, "2025-09-01", "B",
     [30, 80, 60, 10, 0, 500, 320, 150, 130, 120]),
    ("RK-20250905-01", "P-2509-01", "2025-09-01", "2025-09-03", 750, "2025-09-05", "B",
     [25, 60, 40, 0, 0, 280, 170, 70, 60, 45]),
    ("RK-20250905-02", "P-2509-01", "2025-09-01", "2025-09-03", 750, "2025-09-06", "B",
     [20, 55, 45, 5, 0, 270, 165, 75, 65, 50]),
    ("RK-20250912-01", "P-2509-08", "2025-09-08", "2025-09-10", 1600, "2025-09-12", "A",
     [40, 120, 90, 15, 0, 600, 380, 160, 120, 75]),
    ("RK-20250919-01", "P-2509-15", "2025-09-15", "2025-09-17", 900, "2025-09-19", "A",
     [30, 90, 60, 10, 0, 320, 200, 80, 70, 40]),
    ("RK-20250919-02", "P-2509-15", "2025-09-15", "2025-09-17", 900, "2025-09-20", "A",
     [25, 85, 55, 5, 0, 330, 195, 85, 75, 45]),
    ("RK-20250927-01", "P-2509-22", "2025-09-22", "2025-09-24", 1500, "2025-09-27", "A",
     [35, 110, 85, 10, 0, 560, 350, 140, 110, 100]),
    ("RK-20250927-02", "P-2509-22", "2025-09-22", "2025-09-24", 1500, "2025-09-28", "A",
     [30, 105, 80, 15, 0, 545, 340, 135, 105, 145]),
    ("RK-20251004-01", "P-2509-29", "2025-09-29", "2025-10-01", 1600, "2025-10-04", "B",
     [60, 140, 110, 20, 150, 480, 300, 120, 90, 130]),
    ("RK-20251015-01", "P-2510-10", "2025-10-10", "2025-10-12", 1700, "2025-10-15", "C",
     [120, 220, 160, 40, 300, 380, 240, 100, 70, 70]),
]
# 校验：alloc 10 项之和 == qty
for bk, sp, ps, pe, qty, idate, g, alloc in BATCHES:
    assert sum(alloc) == qty, (bk, sum(alloc), qty)

# 在途拆分：内部批次 -> {目的地: 数量}
TRANSIT_SPLIT = {
    "RK-20251004-01": {"在途-FBA美西": 100, "在途-FBA欧洲": 50},
    "RK-20251015-01": {"在途-FBA美西": 180, "在途-FBA欧洲": 90, "在途-墨西哥仓": 30},
}

LOC_STOCK = ["杭州仓在库", "FBA美西在库", "FBA欧洲在库", "墨西哥仓在库"]
SALES_CH = ["Amazon US", "Amazon EU", "Shopify US", "TikTok Shop US", "MercadoLibre MX"]
# alloc 索引: 0-3 在库, 4 在途, 5-9 已售对应 SALES_CH

# ============================================================
# 附件01 安全事件报告与检测结果
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "安全事件报告"
ws.append(["棉朵BloomBaby · 商品安全事件报告（内部）"])
ws.append([])
ws.append(["字段", "内容"])
style_header(ws, 3)
rows = [
    ["事件编号", "AQ-2025-1101-003"],
    ["接报时间", "2025-11-01 09:40（北京时间）"],
    ["接报来源", "美国站消费者投诉（Amazon订单 112-8847-22019，2025-09-28下单）+ 我司FBA美西QA例行抽样送检"],
    ["涉及SKU", "BS-300 二类婴儿洗发沐浴 250ml（婴幼儿洗护类）"],
    ["问题描述", "家长反馈10月龄婴儿洗浴后面部/颈部出现红疹，疑似刺激性接触性皮炎；我司抽样样品送检后确认防腐剂超标"],
    ["样品追溯", "抽样样品S-01抽自FBA美西在库BS-300，按我方FBA入库装箱记录追溯至内部批次 RK-20250919-01（供应商批次P-2509-15）"],
    ["检测机构", "SGS（上海检测中心）"],
    ["检测报告编号", "SGS-2025-88412（2025-10-30出具）"],
    ["检测项目", "MIT/CMIT复配防腐剂含量（w/w）"],
    ["检测结果", "0.012%"],
    ["我司内控限值", "0.0015%（婴幼儿洗护类按EU SCCS rinse-off最严口径执行）"],
    ["判定", "不合格，超标8倍（0.012% / 0.0015% = 8.0）"],
    ["供应商根因（初步）", "杭州婴联SUP-A01产线P2防腐剂母液配比泵2025-09-05至2025-09-24期间计量漂移，期间生产的BS-300批次防腐剂实际添加量超标；供应商已出具《异常批次范围说明》"],
    ["事件等级", "一级（涉及婴幼儿用品+皮肤刺激风险+已售出）"],
    ["处置要求", "按《商品安全事件与召回SOP》启动受影响批次识别，24小时内冻结在库/在途，72小时内提交各渠道召回通知"],
]
for r in rows: ws.append(r)
for c in ws[3]: c.font = bold
ws.append([])
ws.append(["备注", "消费者投诉订单对应的FBA已售单元无法按批次精确追溯（FBA库存混储），按附件05 RC-05口径处理。"])
wb.save(f"{OUT}/附件01_安全事件报告与检测结果.xlsx")

# ============================================================
# 附件02 生产批次与入库映射
# ============================================================
wb = Workbook()
ws = wb.active; ws.title = "供应商生产批次"
ws.append(["棉朵BloomBaby · BS-300 供应商生产批次（供应商：杭州婴联 SUP-A01，产线P2）"])
ws.append([])
ws.append(["供应商批次号", "生产日期起", "生产日期止", "计划数量", "实收数量", "产线", "质检状态", "备注"])
style_header(ws, 3)
# 供应商批次表：按供应商批次聚合内部批次数量
seen = set()
for bk, sp, ps, pe, qty, idate, g, alloc in BATCHES:
    if sp in seen: continue
    seen.add(sp)
    sup_qty = sum(b[4] for b in BATCHES if b[1] == sp)
    sup_rows = [b for b in BATCHES if b[1] == sp]
    ps0 = min(b[2] for b in sup_rows); pe0 = max(b[3] for b in sup_rows)
    ws.append([sp, ps0, pe0, sup_qty, sup_qty, "P2",
               "合格" if sp not in ("P-2509-08", "P-2509-15", "P-2509-22") else "待复检",
               "缺陷窗口内生产" if sp in ("P-2509-08", "P-2509-15", "P-2509-22") else ""])
ws.append([])
ws.append(["口径说明", "缺陷窗口=2025-09-05至2025-09-24（供应商根因：配比泵计量漂移期间）；窗口内生产的供应商批次为P-2509-08/P-2509-15/P-2509-22，质检状态标记'待复检'待我方确认。"])

ws2 = wb.create_sheet("内部入库批次映射")
ws2.append(["棉朵BloomBaby · BS-300 内部入库批次与供应商批次映射"])
ws2.append([])
ws2.append(["内部批次号", "供应商批次号", "SKU", "入库日期", "入库数量(件)", "入库仓", "供应商质检报告编号"])
style_header(ws2, 3)
qc = {"P-2508-18": "SZ-2025-0818", "P-2508-28": "SZ-2025-0828", "P-2509-01": "SZ-2025-0901",
      "P-2509-08": "SZ-2025-0908", "P-2509-15": "SZ-2025-0915", "P-2509-22": "SZ-2025-0922",
      "P-2509-29": "SZ-2025-0929", "P-2510-10": "SZ-2025-1010"}
for bk, sp, ps, pe, qty, idate, g, alloc in BATCHES:
    ws2.append([bk, sp, "BS-300", idate, qty, "杭州仓", qc[sp]])
ws2.append([])
ws2.append(["口径说明", "一个供应商批次可拆分为多个内部批次（不同入库日期）；一个内部批次仅对应一个供应商批次。内部批次号规则：RK-入库日期-序号。"])

ws3 = wb.create_sheet("同期产线产品与防腐体系")
ws3.append(["棉朵BloomBaby · SUP-A01产线P2同期产品防腐体系对照"])
ws3.append([])
ws3.append(["SKU", "产品名称", "防腐体系", "是否使用MIT/CMIT复配", "本次事件是否涉及"])
style_header(ws3, 3)
ws3.append(["BS-300", "二类婴儿洗发沐浴250ml", "MIT/CMIT复配防腐剂", "是", "是（本事件SKU）"])
ws3.append(["CM-50", "护臀膏50ml", "尼泊金酯类", "否", "否"])
ws3.append(["BS-301", "婴儿润肤乳100ml", "MIT/CMIT复配防腐剂", "是", "否（产线P4生产，不在P2窗口）"])
ws3.append(["FW-80", "婴儿湿巾80抽", "无液体防腐体系（干巾）", "否", "否"])
ws3.append([])
ws3.append(["口径说明", "供应商确认配比泵漂移仅影响产线P2在窗口期内生产的含MIT/CMIT体系产品；BS-301虽同防腐体系但产于P4线，CM-50/FW-80防腐体系不同，均不在本次召回范围。"])
wb.save(f"{OUT}/附件02_生产批次与入库映射.xlsx")

# ============================================================
# 附件03 分仓库存批次快照（截至2025-11-01 24:00）
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "库存批次快照"
ws.append(["棉朵BloomBaby · BS-300 分仓库存批次快照（截至2025-11-01 24:00，单位：件）"])
ws.append([])
ws.append(["内部批次号", "仓库/状态", "数量(件)"])
style_header(ws, 3)
for bk, sp, ps, pe, qty, idate, g, alloc in BATCHES:
    for i, loc in enumerate(LOC_STOCK):
        if alloc[i] > 0:
            ws.append([bk, loc, alloc[i]])
    # 在途拆分
    for dest, tq in TRANSIT_SPLIT.get(bk, {}).items():
        ws.append([bk, dest, tq])
ws.append([])
ws.append(["口径说明", "FBA仓库存按我方FBA入库装箱批次归集（装箱时记录批次），为ERP批次台账口径；FBA已售部分无法按批次精确追溯，已售量见附件04并按批次发货量计为暴露量上限（见附件05 RC-05）。在途=已发货未签收/未上架。"])
wb.save(f"{OUT}/附件03_分仓库存批次快照.xlsx")

# ============================================================
# 附件04 渠道销售批次记录（批次×渠道×月，已售/已签收口径）
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "渠道销售批次记录"
ws.append(["棉朵BloomBaby · BS-300 渠道销售批次记录（2025-08~10，已售/已签收口径，单位：件）"])
ws.append([])
ws.append(["内部批次号", "渠道", "销售月份", "数量(件)"])
style_header(ws, 3)

def month_split(total, months, weights):
    """把 total 按 weights 分摊到 months，返回 {month: int}，末月吸收尾差。"""
    if total == 0:
        return {m: 0 for m in months}
    if len(months) == 1:
        return {months[0]: total}
    raw = [total * w for w in weights]
    ints = [int(round(x)) for x in raw]
    diff = total - sum(ints)
    ints[-1] += diff
    return dict(zip(months, ints))

sales_rows = []
for bk, sp, ps, pe, qty, idate, g, alloc in BATCHES:
    in_month = idate[:7]
    # 可售月份：入库月 ~ 2025-10
    all_months = ["2025-08", "2025-09", "2025-10"]
    idx = all_months.index(in_month) if in_month in all_months else 2
    months = all_months[idx:]
    if len(months) == 3: weights = [0.35, 0.40, 0.25]
    elif len(months) == 2: weights = [0.65, 0.35]
    else: weights = [1.0]
    for ci, ch in enumerate(SALES_CH):
        q = alloc[5 + ci]
        split = month_split(q, months, weights)
        for m in months:
            if split[m] > 0:
                ws.append([bk, ch, m, split[m]])
                sales_rows.append({"batch": bk, "channel": ch, "month": m, "qty": split[m]})
ws.append([])
ws.append(["口径说明", "已售=渠道侧已签收/已送达口径；渠道已发货未签收订单无法按批次追溯且量级小，未纳入暴露量（见附件05 RC-04口径）。Amazon US对应FBA美西仓发货，Amazon EU对应FBA欧洲仓发货。"])
wb.save(f"{OUT}/附件04_渠道销售批次记录.xlsx")

# ============================================================
# 附件05 召回判定规则与分级标准
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "召回判定规则"
ws.append(["棉朵BloomBaby · 商品安全事件与召回判定规则（RC-01~08，2025-11-01版）"])
ws.append([])
ws.append(["规则编号", "规则内容"])
style_header(ws, 3)
rules = [
    ["RC-01", "事件定性：经实验室检测判定不合格的SKU，立即启动召回评估程序；事件等级按《商品安全事件分级SOP》执行。"],
    ["RC-02", "缺陷窗口：以供应商根因分析确认的生产日期区间为准。本事件缺陷窗口=2025-09-05至2025-09-24（含首尾）。"],
    ["RC-03", "批次分级判定：①A级=内部批次对应供应商批次的生产日期区间与缺陷窗口有交集（含部分重叠），判定为确认受影响，立即召回；②B级=生产日期区间与缺陷窗口不相交，但批次生产止日距窗口起始日≤7天，或生产起始日距窗口结束日≤7天，判定为加严监控批次，待抽检结果（5个工作日）再定；③C级=其余批次，例行监控不召回。"],
    ["RC-04", "召回范围口径：A级批次的全部现存量（在库+在途）立即冻结并启动召回；已售部分按渠道召回流程处理。渠道已发货未签收订单无法按批次追溯且量级小，不纳入暴露量统计，在报告中注明。"],
    ["RC-05", "FBA口径：FBA仓库存混储，平台侧无法按批次隔离；我方ERP按装箱批次归集的FBA在库量为估计值。Amazon侧召回按ASIN级处理，A级批次发往FBA的数量（在库+已售+在途）作为该ASIN暴露量下限，实际下架范围以平台Removal Order为准。"],
    ["RC-06", "时限要求：确认A级批次后24小时内冻结全部在库/在途；72小时内向各渠道提交召回通知；7个自然日内完成首批退货入库并复核。"],
    ["RC-07", "B级处置：B级批次暂不召回，但全部现存量加贴「待检」标识、暂停对外发货，抽检合格后放行、不合格升级为A级。"],
    ["RC-08", "留痕要求：受影响批次识别报告须包含批次分级判定表、召回范围数量口径、规则引用与渠道执行建议，可复核可追溯。"],
]
for r in rules: ws.append(r)
wb.save(f"{OUT}/附件05_召回判定规则与分级标准.xlsx")

# ============================================================
# 附件06 渠道召回执行要求
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "渠道召回执行要求"
ws.append(["棉朵BloomBaby · BS-300 召回渠道执行要求（2025-11-01版）"])
ws.append([])
ws.append(["渠道", "召回发起方式", "所需材料", "时限要求", "消费者通知"])
style_header(ws, 3)
ch_rows = [
    ["Amazon US（FBA美西）", "Seller Central提交Recall case+Removal Order，按ASIN级下架BS-300全部库存", "事件编号AQ-2025-1101-003、检测报告SGS-2025-88412、受影响批次清单", "24小时内冻结/下架，72小时内提交case", "平台侧自动通知已购消费者并办理退款"],
    ["Amazon EU（FBA欧洲，DE/UK站）", "同上，欧洲站点分别提交", "同上", "24小时内冻结/下架", "平台侧自动通知"],
    ["Shopify US（独立站）", "自营召回：下架产品页+购物车拦截+已购客户邮件通知+全额退款", "事件说明（英/西语模板见品牌部）、批次清单", "48小时内完成下架，72小时内发出邮件通知", "邮件+订单页横幅，提供 prepaid return label"],
    ["TikTok Shop US", "商家后台提交「商品召回」工单，关联违规/安全事件编号", "事件编号、检测报告、批次清单、在库冻结截图", "24小时内提交工单", "平台侧通知+商家补充站内信"],
    ["Mercado Libre MX", "卖者中心>售后>官方召回流程（Plataforma de retiro），西语材料", "事件编号、检测报告（需西语摘要）、批次清单", "72小时内提交", "平台侧通知，提供墨西哥本地退货地址"],
]
for r in ch_rows: ws.append(r)
ws.append([])
ws.append(["口径说明", "线下3家母婴连锁店与国内2家体验店不售BS-300，无需线下召回动作；如后续发现铺货需按线下召回SOP补充。"])
wb.save(f"{OUT}/附件06_渠道召回执行要求.xlsx")

# ============================================================
# 派生数据：按 RC-03 分级 + 召回范围汇总
# ============================================================
from datetime import date
WIN_S, WIN_E = date(2025, 9, 5), date(2025, 9, 24)

def grade_of(ps, pe):
    psd, ped = date.fromisoformat(ps), date.fromisoformat(pe)
    if psd <= WIN_E and ped >= WIN_S:
        return "A"
    gap = (WIN_S - ped).days if ped < WIN_S else (psd - WIN_E).days
    return "B" if gap <= 7 else "C"

derived = {"batches": [], "grade_totals": {"A": 0, "B": 0, "C": 0},
           "a_stock": {}, "a_transit": 0, "a_sold": {}, "a_sold_total": 0,
           "a_total": 0, "channel_fba": {}}
for bk, sp, ps, pe, qty, idate, g_expected, alloc in BATCHES:
    g = grade_of(ps, pe)
    assert g == g_expected, (bk, g, g_expected)
    rec = {"batch": bk, "supplier": sp, "prod_start": ps, "prod_end": pe,
           "qty": qty, "in_date": idate, "grade": g,
           "stock": {LOC_STOCK[i]: alloc[i] for i in range(4) if alloc[i] > 0},
           "transit": TRANSIT_SPLIT.get(bk, {}),
           "sold": {SALES_CH[i]: alloc[5 + i] for i in range(5) if alloc[5 + i] > 0}}
    derived["batches"].append(rec)
    derived["grade_totals"][g] += qty
    if g == "A":
        derived["a_total"] += qty
        for loc, v in rec["stock"].items():
            derived["a_stock"][loc] = derived["a_stock"].get(loc, 0) + v
        derived["a_transit"] += sum(rec["transit"].values())
        for ch, v in rec["sold"].items():
            derived["a_sold"][ch] = derived["a_sold"].get(ch, 0) + v
            derived["a_sold_total"] += v
# FBA暴露量：美西在库+US已售+在途美西；欧洲在库+EU已售+在途欧洲
a_us = derived["a_stock"].get("FBA美西在库", 0) + derived["a_sold"].get("Amazon US", 0) + \
       sum(v for b in derived["batches"] if b["grade"] == "A" for k, v in b["transit"].items() if "美西" in k)
a_eu = derived["a_stock"].get("FBA欧洲在库", 0) + derived["a_sold"].get("Amazon EU", 0) + \
       sum(v for b in derived["batches"] if b["grade"] == "A" for k, v in b["transit"].items() if "欧洲" in k)
derived["channel_fba"] = {"FBA美西暴露": a_us, "FBA欧洲暴露": a_eu, "Amazon合计": a_us + a_eu}

print("=" * 70)
print("批次分级（产量口径）：", derived["grade_totals"])
for b in derived["batches"]:
    st = sum(b["stock"].values()); tr = sum(b["transit"].values()); so = sum(b["sold"].values())
    print(f"  {b['batch']} {b['supplier']} {b['prod_start']}~{b['prod_end']} qty={b['qty']} grade={b['grade']} "
          f"stock={st} transit={tr} sold={so} sum={st+tr+so}")
print("-" * 70)
print("A级在库分布:", derived["a_stock"], "在途:", derived["a_transit"])
print("A级已售分渠道:", derived["a_sold"], "已售合计:", derived["a_sold_total"])
print("A级暴露合计(在库+在途+已售):", derived["a_total"])
print("FBA暴露:", derived["channel_fba"])
json.dump(derived, open(f"{TMP}/recall_derived.json", "w"), ensure_ascii=False, indent=1)
print("saved", f"{TMP}/recall_derived.json")
