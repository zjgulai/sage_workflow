# -*- coding: utf-8 -*-
"""题 7705057466895666998 · deliverable《BS-300受影响批次识别与召回范围报告》xlsx
数据源：tmp/recall_derived.json（与附件同源，保证数字一致）
"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705057466895666998"
d = json.load(open(f"{BASE}/tmp/recall_derived.json"))

bold = Font(bold=True)
hdr_fill = PatternFill("solid", fgColor="D9E1F2")
a_fill = PatternFill("solid", fgColor="FCE4D6")
b_fill = PatternFill("solid", fgColor="FFF2CC")

wb = Workbook()

# ============ Sheet1 事件概述与判定依据 ============
ws = wb.active; ws.title = "事件概述与判定依据"
ws.append(["棉朵BloomBaby · BS-300受影响批次识别与召回范围报告"])
ws.append(["报告日期", "2025-11-01", "事件编号", "AQ-2025-1101-003", "数据基准", "截至2025-11-01 24:00"])
ws.append([])
ws.append(["项目", "内容"])
for c in ws[4]: c.font = bold; c.fill = hdr_fill
info = [
    ["涉及SKU", "BS-300 二类婴儿洗发沐浴 250ml"],
    ["事件定性", "SGS检测报告SGS-2025-88412：MIT/CMIT复配防腐剂0.012%，超我司内控限值0.0015%共8倍，判定不合格"],
    ["缺陷窗口", "2025-09-05至2025-09-24（含首尾），供应商SUP-A01产线P2防腐剂配比泵计量漂移期间（RC-02）"],
    ["分级规则", "RC-03：生产日期区间与缺陷窗口有交集=A级立即召回；间隔≤7天=B级加严监控；其余=C级例行监控"],
    ["范围口径", "RC-04：A级批次全部现存量（在库+在途）冻结召回，已售按渠道流程处理；RC-05：FBA按ASIN级处理"],
]
for r in info: ws.append(r)
ws.append([])
ws.append(["批次分级汇总（按生产量口径）", "批次数", "涉及数量(件)"])
for c in ws[ws.max_row]: c.font = bold; c.fill = hdr_fill
gt = d["grade_totals"]
cnt = {"A": 0, "B": 0, "C": 0}
for b in d["batches"]: cnt[b["grade"]] += 1
for g, name in [("A", "A级-确认受影响（立即召回）"), ("B", "B级-加严监控（暂不召回）"), ("C", "C级-例行监控")]:
    ws.append([name, cnt[g], gt[g]])
ws.append(["合计", sum(cnt.values()), sum(gt.values())])

# ============ Sheet2 批次分级判定表 ============
ws2 = wb.create_sheet("批次分级判定表")
ws2.append(["内部批次号", "供应商批次号", "生产日期起", "生产日期止", "入库日期", "数量(件)", "分级", "判定依据"])
for c in ws2[1]: c.font = bold; c.fill = hdr_fill
for b in d["batches"]:
    if b["grade"] == "A":
        basis = "生产区间与缺陷窗口(09-05~09-24)有交集，RC-03①"
    elif b["grade"] == "B":
        gap = "生产止日距窗口起始≤7天" if b["prod_end"] < "2025-09-05" else "生产起始日距窗口结束≤7天"
        basis = f"不相交但{gap}，RC-03②"
    else:
        basis = "距缺陷窗口>7天，RC-03③"
    ws2.append([b["batch"], b["supplier"], b["prod_start"], b["prod_end"], b["in_date"],
                b["qty"], b["grade"], basis])
    if b["grade"] == "A":
        for cell in ws2[ws2.max_row]:
            cell.fill = a_fill

# ============ Sheet3 A级批次召回范围 ============
ws3 = wb.create_sheet("A级批次召回范围")
ws3.append(["A级受影响批次明细与召回范围（截至2025-11-01，单位：件）"])
ws3.append([])
hdr = ["内部批次号", "供应商批次号", "生产日期", "数量", "杭州仓在库", "FBA美西在库", "FBA欧洲在库", "墨西哥仓在库",
       "在途", "Amazon US已售", "Amazon EU已售", "Shopify已售", "TikTok已售", "ML已售", "已售合计", "暴露合计(在库+在途+已售)"]
ws3.append(hdr)
for c in ws3[3]: c.font = bold; c.fill = hdr_fill
stock_keys = ["杭州仓在库", "FBA美西在库", "FBA欧洲在库", "墨西哥仓在库"]
sold_keys = ["Amazon US", "Amazon EU", "Shopify US", "TikTok Shop US", "MercadoLibre MX"]
for b in d["batches"]:
    if b["grade"] != "A": continue
    st = [b["stock"].get(k, 0) for k in stock_keys]
    tr = sum(b["transit"].values())
    so = [b["sold"].get(k, 0) for k in sold_keys]
    sold_total = sum(so); stock_total = sum(st)
    ws3.append([b["batch"], b["supplier"], f"{b['prod_start']}~{b['prod_end']}", b["qty"]] + st + [tr] + so +
               [sold_total, stock_total + tr + sold_total])
    for cell in ws3[ws3.max_row]: cell.fill = a_fill
# A级合计行
ws3.append([])
ws3.append(["A级合计", "", "", d["a_total"]]
           + [d["a_stock"].get(k, 0) for k in stock_keys] + [d["a_transit"]]
           + [d["a_sold"].get(k, 0) for k in sold_keys] + [d["a_sold_total"], d["a_total"]])
for c in ws3[ws3.max_row]: c.font = bold; c.fill = hdr_fill
ws3.append([])
ws3.append(["口径说明", "暴露合计=在库+在途+已售；已售为渠道已签收口径（附件04），FBA已售为按批次发货量推算的估计值（RC-05）；渠道已发货未签收订单未纳入（RC-04）。"])

# ============ Sheet4 渠道召回执行建议 ============
ws4 = wb.create_sheet("渠道召回执行建议")
ws4.append(["渠道", "A级暴露量(件)", "执行动作", "时限"])
for c in ws4[1]: c.font = bold; c.fill = hdr_fill
fba_us = d["channel_fba"]["FBA美西暴露"]; fba_eu = d["channel_fba"]["FBA欧洲暴露"]
ch_plan = [
    ["Amazon US（FBA美西）", fba_us, "按ASIN级提交Recall case+Removal Order下架BS-300全部库存（FBA混储无法按批次隔离，RC-05）；提供事件编号+检测报告+批次清单", "24h内冻结下架，72h内提交case"],
    ["Amazon EU（FBA欧洲 DE/UK）", fba_eu, "同上，欧洲站点分别提交Removal Order", "24h内冻结下架"],
    ["杭州仓在库", d["a_stock"].get("杭州仓在库", 0), "物理冻结+贴「召回」标识，移至隔离区，禁止对外发货", "24h内完成"],
    ["墨西哥海外仓在库", d["a_stock"].get("墨西哥仓在库", 0), "冻结+隔离，ML渠道召回同步执行", "24h内完成"],
    ["Shopify US已售", d["a_sold"].get("Shopify US", 0), "下架产品页+购物车拦截+已购客户邮件通知+全额退款+prepaid return label", "48h内下架，72h内邮件通知"],
    ["TikTok Shop US已售", d["a_sold"].get("TikTok Shop US", 0), "商家后台提交商品召回工单+站内信通知", "24h内提交工单"],
    ["Mercado Libre MX已售", d["a_sold"].get("MercadoLibre MX", 0), "卖者中心官方召回流程（Plataforma de retiro），西语材料", "72h内提交"],
]
for r in ch_plan: ws4.append(r)
ws4.append([])
ws4.append(["B级批次处置", "", "B级4批次共4,500件（在库760+在途150+已售3,590）：现存量加贴「待检」标识、暂停对外发货，在途件到仓后一并隔离；5个工作日内完成抽检，合格放行、不合格升级A级（RC-07）", "抽检5个工作日"])
ws4.append(["C级批次", "", "C级2批次共3,000件不召回，纳入季度抽检例行监控（RC-03③/RC-07）", "例行"])
ws4.append([])
ws4.append(["后续动作", "", "①24h内完成全部在库/在途冻结（RC-06）；②72h内各渠道召回通知全部提交；③7个自然日内完成首批退货入库并复核；④B级抽检结果5个工作日内出具", ""])

wb.save(f"{BASE}/deliverables/BS-300受影响批次识别与召回范围报告.xlsx")
print("saved deliverable")
print("A级在库:", d["a_stock"], "在途:", d["a_transit"], "已售:", d["a_sold"])
