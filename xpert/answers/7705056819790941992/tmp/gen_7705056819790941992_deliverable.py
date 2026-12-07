# -*- coding: utf-8 -*-
"""题 7705056819790941992 · deliverable《临期风险识别与清理建议表》xlsx
数据源：tmp/expiry_derived.json
"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE = "/Users/pray/project/xpert/answers/7705056819790941992"
d = json.load(open(f"{BASE}/tmp/expiry_derived.json"))
rows = d["rows"]

bold = Font(bold=True)
hdr_fill = PatternFill("solid", fgColor="D9E1F2")
exp_fill = PatternFill("solid", fgColor="F8CBAD")   # 过期
hi_fill = PatternFill("solid", fgColor="FCE4D6")    # 高危
mid_fill = PatternFill("solid", fgColor="FFF2CC")   # 临期

def tier_of(r):
    dd = r["days_to"]
    if dd < 0: return "过期"
    if dd <= 90: return "高危临期"
    if dd <= 180: return "临期"
    if dd <= 365: return "关注"
    return "正常"

def expiry_remaining(r):
    """预计到期剩余量 = 在库量 - 距到期天数/7×周均；下限0。仅非过期批次有意义。"""
    if r["days_to"] < 0: return r["stock_total"]
    rem = r["stock_total"] - r["days_to"]/7*r["weekly"]
    return max(0, round(rem,1))

wb = Workbook()

# ============ Sheet1 风险总览 ============
ws = wb.active; ws.title = "风险总览"
ws.append(["棉朵BloomBaby · 有保质期商品临期风险识别与清理建议表"])
ws.append(["报告日期", "2025-11-01", "数据基准", "截至2025-11-01 24:00", "规则依据", "LX-01~08（附件01）"])
ws.append([])
ws.append(["风险层级", "判定口径(距到期天数)", "批次数", "未售量(件)", "占未售总量比", "处置方向"])
for c in ws[4]: c.font = bold; c.fill = hdr_fill
tot_unsold = sum(r["unsold"] for r in rows)
tier_meta = [
    ("过期", "<0天", "禁止销售，立即下架+报废/退货评估", exp_fill),
    ("高危临期", "≤90天", "暂停常规销售转清理通道（折扣/调拨）", hi_fill),
    ("临期", "90~180天", "可正常销售+周监控+促销加速", mid_fill),
    ("关注", "180~365天", "正常运营+季度复核", None),
    ("正常", ">365天", "正常运营", None),
]
for t, crit, act, f in tier_meta:
    sub = [r for r in rows if tier_of(r) == t]
    uns = sum(r["unsold"] for r in sub)
    ws.append([t, crit, len(sub), uns, f"{uns/tot_unsold*100:.1f}%", act])
    if f:
        for c in ws[ws.max_row]: c.fill = f
ws.append(["合计", "—", len(rows), tot_unsold, "100.0%", "—"])
for c in ws[ws.max_row]: c.font = bold
ws.append([])
ws.append(["关键结论", "①8个过期批次共794件未售量必须立即处置，其中BS-300/CM-50/FW-80三个24个月保质期SKU占全部过期量；②36个月保质期纸尿裤SKU无过期批次，最早批次为关注级；③FW-80-2311批次7天后到期、207件在库按周均75件/周需19.3天售完，预计到期剩余约132件，为最紧急清理对象。"])

# ============ Sheet2 批次风险明细 ============
ws2 = wb.create_sheet("批次风险明细")
ws2.append(["全部41个批次的风险分级与周转测算（截至2025-11-01）"])
ws2.append([])
hdr = ["批次号", "SKU", "商品名称", "生产日期", "保质期(月)", "到期日期", "距到期(天)",
       "杭州仓", "FBA美西", "FBA欧洲", "墨西哥仓", "在途", "未售合计",
       "周均销量", "可售天数", "预计到期剩余(件)", "风险层级", "处置建议"]
ws2.append(hdr)
for c in ws2[3]: c.font = bold; c.fill = hdr_fill
action_map = {"过期":"立即下架+报废/退货评估","高危临期":"暂停常规销售转清理通道","临期":"正常销售+周监控+促销",
              "关注":"正常运营+季度复核","正常":"正常运营"}
for r in sorted(rows, key=lambda x: (tier_of(x) != "过期", x["days_to"], x["sku"])):
    t = tier_of(r)
    cover = f"{r['cover_days']}天" if r["cover_days"] is not None else "—"
    er = expiry_remaining(r)
    ws2.append([r["batch"], r["sku"], r["name"], r["prod"], r["shelf"], r["expiry"], r["days_to"],
                r["hz"], r["us"], r["eu"], r["mx"], r["tr"], r["unsold"],
                r["weekly"], cover, er, t, action_map[t]])
    f = {"过期":exp_fill,"高危临期":hi_fill,"临期":mid_fill}.get(t)
    if f:
        for c in ws2[ws2.max_row]: c.fill = f
ws2.append([])
ws2.append(["口径说明", "可售天数=四仓在库÷周均销量×7（不含在途）；预计到期剩余=在库量-距到期天数÷7×周均销量（下限0，过期批次=全部未售量）；距到期天数以2025-11-01为基准。"])

# ============ Sheet3 过期批次处置清单 ============
ws3 = wb.create_sheet("过期批次处置清单")
ws3.append(["过期批次处置清单（距到期<0，禁止销售）"])
ws3.append([])
hdr3 = ["批次号", "SKU", "商品名称", "生产日期", "到期日期", "过期天数", "杭州仓", "FBA美西", "FBA欧洲", "墨西哥仓", "未售合计", "处置动作", "责任时限"]
ws3.append(hdr3)
for c in ws3[3]: c.font = bold; c.fill = hdr_fill
for r in sorted([x for x in rows if tier_of(x)=="过期"], key=lambda x: x["days_to"]):
    ws3.append([r["batch"], r["sku"], r["name"], r["prod"], r["expiry"], -r["days_to"],
                r["hz"], r["us"], r["eu"], r["mx"], r["stock_total"],
                "全渠道下架+效期隔离区隔离+报废评审", "24h内下架，5个工作日报废评审"])
    for c in ws3[ws3.max_row]: c.fill = exp_fill
ws3.append([])
tot_exp = sum(r["stock_total"] for r in rows if tier_of(r)=="过期")
ws3.append(["过期未售合计", "", "", "", "", "", "", "", "", "", tot_exp, "", ""])
for c in ws3[ws3.max_row]: c.font = bold
ws3.append([])
ws3.append(["口径说明", "过期=到期日早于2025-11-01；处置含四仓在库与在途（在途批次验收时按到期日拦截）；FBA侧过期库存由平台Removal移除，我方按ASIN级同步下架并跟踪移除费（LX-05/附件04）。"])

# ============ Sheet4 高危与临期清理建议 ============
ws4 = wb.create_sheet("高危与临期清理建议")
ws4.append(["高危临期与临期批次清理建议"])
ws4.append([])
ws4.append(["批次号", "SKU", "商品名称", "到期日期", "距到期(天)", "未售合计", "可售天数", "预计到期剩余", "风险层级", "清理建议"])
for c in ws4[3]: c.font = bold; c.fill = hdr_fill
for r in sorted([x for x in rows if tier_of(x) in ("高危临期","临期")], key=lambda x: x["days_to"]):
    t = tier_of(r)
    er = expiry_remaining(r)
    sug = ("立即暂停常规销售：转折扣清仓（独立站/TikTok清仓链接）+墨西哥仓/杭州仓长库龄优先调拨ML；FBA侧按ASIN级促销加速；到期前无法售完部分按报废评估预提" if t=="高危临期"
           else "可正常销售但列入周监控清单：满减/套装促销加速周转；FEFO拣货优先出库；下季度复核")
    ws4.append([r["batch"], r["sku"], r["name"], r["expiry"], r["days_to"], r["stock_total"],
                f"{r['cover_days']}天", er, t, sug])
    for c in ws4[ws4.max_row]: c.fill = hi_fill if t=="高危临期" else mid_fill
ws4.append([])
ws4.append(["口径说明", "预计到期剩余=按当前周均销量测算到期日仍剩余的未售量，为清理目标量的参考上限；高危临期批次到期前无法售完部分按LX-07报废评估预提。"])

wb.save(f"{BASE}/deliverables/临期风险识别与清理建议表.xlsx")
print("saved deliverable")
print("过期:", tot_exp, "| 高危:", sum(r['unsold'] for r in rows if tier_of(r)=='高危临期'),
      "| 临期:", sum(r['unsold'] for r in rows if tier_of(r)=='临期'))
