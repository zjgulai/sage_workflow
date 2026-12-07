# -*- coding: utf-8 -*-
"""题 7705057634844118847 · deliverable《商品下架与召回范围界定表》xlsx
数据源：tmp/delist_derived.json（与附件同源，保证数字一致）
"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705057634844118847"
d = json.load(open(f"{BASE}/tmp/delist_derived.json"))

bold = Font(bold=True)
hdr_fill = PatternFill("solid", fgColor="D9E1F2")
a_fill = PatternFill("solid", fgColor="FCE4D6")
y_fill = PatternFill("solid", fgColor="FFF2CC")

wb = Workbook()

# ============ Sheet1 事件与判定基线 ============
ws = wb.active; ws.title = "事件与判定基线"
ws.append(["棉朵BloomBaby · 商品下架与召回范围界定表"])
ws.append(["报告日期", "2025-11-01", "专项编号", "Q4-DL-2025-1101", "数据基准", "截至2025-11-01 24:00"])
ws.append([])
ws.append(["项目", "内容"])
for c in ws[4]: c.font = bold; c.fill = hdr_fill
info = [
    ["召回线事件", "R-2025-1101-01：CS-200安全座椅安全带织带批次W-1022/W-1025缝线强度不合格（抽检320N/335N < 内控400N），一级安全事件"],
    ["下架线事件", "D-2025-1101-02：Amazon EU GPSR RP信息缺失+Amazon US CPC缺失/临期合规核查，大促前无法补齐的渠道listing主动下架"],
    ["判定规则", "RC-01~10：召回=受影响批次全部现存量+已售；下架=SKU×渠道listing+对应仓在库冻结+在途拦截，不追溯已售；临期资质仅黄牌预警"],
    ["BOM排除", "W-10xx系列织带仅CS-200使用；MB-300/BB-1000/BB-1100/HT-01物料不同，不涉及召回（附件02 BOM核查）"],
    ["FBA口径", "FBA混储无法按批次隔离，召回/下架均按ASIN级处理；已售量按批次发货量估计（RC-06）"],
]
for r in info: ws.append(r)
ws.append([])
ws.append(["范围汇总", "对象数", "涉及数量(件)"])
for c in ws[ws.max_row]: c.font = bold; c.fill = hdr_fill
ws.append(["召回-受影响批次", len(d["affected_batches"]), d["a_qty"]])
ws.append(["召回-暴露合计(在库+在途+已售)", "", d["a_exposure"]])
ws.append(["主动下架-SKU×渠道组合", len(d["delist"]), "见下架明细"])
ws.append(["黄牌预警-SKU×渠道组合", len(d["watch"]), "见预警明细"])

# ============ Sheet2 召回范围明细 ============
ws2 = wb.create_sheet("召回范围明细")
ws2.append(["CS-200受影响批次召回范围（织带批次W-1022/W-1025，截至2025-11-01，单位：件）"])
ws2.append([])
hdr = ["内部批次号", "生产日期", "领用织带批次", "生产数量", "杭州仓在库", "FBA美西在库", "FBA欧洲在库",
       "墨西哥仓在库", "在途", "Amazon US已售", "Amazon EU已售", "Shopify已售", "TikTok已售", "ML已售",
       "已售合计", "暴露合计(在库+在途+已售)"]
ws2.append(hdr)
for c in ws2[3]: c.font = bold; c.fill = hdr_fill
stock_keys = ["杭州仓在库", "FBA美西在库", "FBA欧洲在库", "墨西哥仓在库"]
sold_keys = ["Amazon US", "Amazon EU", "Shopify US", "TikTok Shop US", "MercadoLibre MX"]
for b in d["batches"]:
    if b["grade"] != "受影响": continue
    st = [b["stock"].get(k, 0) for k in stock_keys]
    tr = b["transit"]
    so = [b["sold"].get(k, 0) for k in sold_keys]
    sold_total = sum(so); stock_total = sum(st)
    ws2.append([b["batch"], b["prod"], b["webbing"], b["qty"]] + st + [tr] + so +
               [sold_total, stock_total + tr + sold_total])
    for cell in ws2[ws2.max_row]: cell.fill = a_fill
ws2.append([])
ws2.append(["受影响合计", "", "", d["a_qty"],
            d["a_stock"].get("杭州仓在库",0), d["a_stock"].get("FBA美西在库",0),
            d["a_stock"].get("FBA欧洲在库",0), d["a_stock"].get("墨西哥仓在库",0),
            d["a_transit"]]
            + [d["a_sold"].get(k,0) for k in sold_keys] + [d["a_sold_total"], d["a_exposure"]])
for c in ws2[ws2.max_row]: c.font = bold; c.fill = hdr_fill
ws2.append([])
ws2.append(["口径说明", "暴露合计=在库+在途+已售；已售为渠道已签收口径按批次发货量归集（FBA混储为估计值，RC-06）；在途188件到仓后一律隔离不得上架（RC-02/附件06）。"])

# ============ Sheet3 主动下架范围 ============
ws3 = wb.create_sheet("主动下架范围")
ws3.append(["合规下架范围：SKU×渠道组合（资质缺失，不追溯已售，截至2025-11-01）"])
ws3.append([])
hdr3 = ["SKU编码", "商品名称", "下架渠道", "下架原因", "资质状态", "冻结在库(件)", "冻结仓口径", "在途处理", "时限"]
ws3.append(hdr3)
for c in ws3[3]: c.font = bold; c.fill = hdr_fill
wh_map = {"Amazon US": "FBA美西在库", "Amazon EU": "FBA欧洲在库",
          "Shopify US": "杭州仓在库", "TikTok Shop US": "杭州仓在库", "MercadoLibre MX": "墨西哥仓在库"}
deadline_map = {"Amazon US": "2025-11-07前", "Amazon EU": "2025-11-07前",
                "Shopify US": "48h内", "TikTok Shop US": "48h内", "MercadoLibre MX": "72h内"}
for r in d["delist"]:
    ws3.append([r["sku"], r["name"], r["channel"], r["reason"], r["status"],
                r["freeze_stock"], wh_map[r["channel"]], r["transit_note"], deadline_map[r["channel"]]])
    for cell in ws3[ws3.max_row]: cell.fill = a_fill
ws3.append([])
ws3.append(["口径说明", "①下架=listing移除+对应仓在库冻结+在途拦截，不追溯已售（RC-03）；②TK-Xmas现货0、圣诞备货150件在途（11-12到仓），Amazon US/EU下架后在途件到仓隔离不上架；③SW-60/CM-Winter/TK-Xmas同时命中US+EU两渠道；BB-Rain仅EU缺RP。"])

# ============ Sheet4 黄牌预警与不受影响对照 ============
ws4 = wb.create_sheet("黄牌预警与不受影响对照")
ws4.append(["资质临期黄牌预警（不下架，30天内完成续期）"])
ws4.append([])
ws4.append(["SKU编码", "商品名称", "渠道", "预警原因", "到期日", "要求动作"])
for c in ws4[3]: c.font = bold; c.fill = hdr_fill
import re
for r in d["watch"]:
    m = re.search(r"(\d{4}-\d{2}-\d{2})", r["reason"])
    ws4.append([r["sku"], r["name"], r["channel"], r["reason"], m.group(1) if m else "",
                "责任人30天内完成续期并回传证书编号（RC-09）"])
    for cell in ws4[ws4.max_row]: cell.fill = y_fill
ws4.append([])
ws4.append(["BOM排除对照（不受召回影响的SKU）"])
ws4.append([])
ws4.append(["SKU", "商品名称", "排除依据"])
for c in ws4[ws4.max_row]: c.font = bold; c.fill = hdr_fill
for r in [("MB-300", "新生儿提篮", "提篮提手为EVA包覆海绵结构，无织带部件"),
          ("BB-1000", "轻便婴儿车", "手柄/靠背用W-20xx系列涤纶织带，不同供应商规格"),
          ("BB-1100", "双人折叠婴儿车", "同上，W-20xx系列"),
          ("HT-01", "婴儿背带", "背带织带为W-30xx系列（SUP-P-出行直供）")]:
    ws4.append(list(r))

wb.save(f"{BASE}/deliverables/商品下架与召回范围界定表.xlsx")
print("saved deliverable")
print("召回暴露:", d["a_exposure"], "| 下架组合:", len(d["delist"]), "| 黄牌:", len(d["watch"]))
