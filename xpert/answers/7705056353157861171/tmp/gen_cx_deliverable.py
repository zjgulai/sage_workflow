# -*- coding: utf-8 -*-
"""生成 deliverables/Q3客户体验指标仪表盘与口径说明.xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

D = json.load(open("/Users/pray/project/xpert/answers/7705056353157861171/tmp/cx-derived.json"))
OUT = "/Users/pray/project/xpert/answers/7705056353157861171/deliverables/Q3客户体验指标仪表盘与口径说明.xlsx"

HDR_FILL = PatternFill("solid", fgColor="305496")
HDR_FONT = Font(bold=True, color="FFFFFF", size=11)
TITLE_FONT = Font(bold=True, size=14)
SUB_FONT = Font(bold=True, size=11)
THIN = Border(*[Side(style="thin", color="B0B0B0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)

T = D["tickets"]; N = D["nps"]; C = D["csat"]; F = D["fulfillment"]; R = D["returns"]

# 基准值（与附件06指标基准表一致）
BASE = {
    "有效工单量": (6860, 4920, "单"), "FRT均值": (4.82, 6.95, "小时"), "FRT中位数": (3.95, 5.20, "小时"),
    "首次响应达标率": (94.2, 82.6, "%"), "解决时长均值": (16.40, 27.80, "小时"),
    "解决时长中位数": (14.20, 23.50, "小时"), "工单解决率": (90.1, 85.4, "%"),
    "NPS": (45, 32, "分"), "客服CSAT(工单回访)": (4.21, 3.94, "分/5"),
    "妥投回访满意度": (4.33, 4.08, "分/5"), "准时妥投率": (91.6, 84.9, "%"),
    "妥投异常率": (1.8, 3.1, "%"), "退货率": (4.3, 6.4, "%"), "换货率": (1.2, 2.1, "%"),
    "退款金额": (968000, 742000, "CNY元"),
}

def mom(cur, prev):
    if prev in (None, 0): return "—"
    return f"{(cur - prev) / prev * 100:+.1f}%"

wb = Workbook()

# ============ Sheet1 指标总览 ============
ws = wb.active; ws.title = "指标总览"
ws.append(["棉朵BloomBaby · Q3客户体验指标仪表盘与口径说明（2025-07-01至09-30，UTC）"])
ws["A1"].font = TITLE_FONT
ws.append(["指标", "2025Q3本期值", "单位", "2025Q2", "2024Q3", "环比(Q2)", "同比(Q3-2024)", "口径/备注"])
for c in ws[2]: c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN

rows = [
 ["有效工单量", T["valid_n"], "单", 6860, 4920, "+5.2%", "+46.7%", "剔除测试单110、垃圾邮件71；时间戳异常42单仍计入总量"],
 ["FRT均值", T["frt_mean"], "小时", 4.82, 6.95, "+14.9%", "-20.3%", "首次人工响应-创建；n=6,910"],
 ["FRT中位数", T["frt_median"], "小时", 3.95, 5.20, "+14.4%", "-13.1%", "同上"],
 ["首次响应达标率", T["sla_rate"], "%", 94.2, 82.6, "-1.1pct", "+10.5pct", "FRT≤渠道SLA；天猫/京东最低84.0%"],
 ["解决时长均值", T["res_mean"], "小时", 16.40, 27.80, "+4.5%", "-38.4%", "仅状态=已解决；n=6,423"],
 ["解决时长中位数", T["res_median"], "小时", 14.20, 23.50, "+6.8%", "-35.6%", "同上"],
 ["工单解决率", T["resolve_rate"], "%", 90.1, 85.4, "-1.1pct", "+3.6pct", "已解决/有效工单"],
 ["NPS", N["2025Q3"]["nps"], "分", 45, 32, "-4分", "+9分", "n=755；Promoters60.1%-Detractors19.6%"],
 ["客服CSAT(工单回访)", C["工单结案回访"]["mean"], "分/5", 4.21, 3.94, "-3.0%", "+3.7%", "n=1,320；满意率(≥4分)78.0%"],
 ["妥投回访满意度", C["妥投回访"]["mean"], "分/5", 4.33, 4.08, "-4.0%", "+1.9%", "n=652；满意率80.5%"],
 ["准时妥投率", F["ontime_rate"], "%", 91.6, 84.9, "-2.2pct", "+4.5pct", "按时妥投/已妥投26,781单"],
 ["妥投异常率", F["abnormal_rate"], "%", 1.8, 3.1, "+0.7pct", "-0.6pct", "签收异常677单"],
 ["退货率", R["return_rate"], "%", 4.3, 6.4, "+0.6pct", "-1.5pct", "退货退款订单1,472/总订单30,000"],
 ["换货率", R["exchange_rate"], "%", 1.2, 2.1, "+0.2pct", "-0.7pct", "换货订单420单"],
 ["退款金额", R["refund_cny"], "CNY元", 968000, 742000, "+10.0%", "+43.5%", "已完成退款折CNY；含仅退款"],
]
for r in rows:
    ws.append(r)
for row in ws.iter_rows(min_row=3, max_row=3 + len(rows)):
    for c in row: c.border = THIN; c.alignment = WRAP
for col, w in zip("ABCDEFGH", [18, 12, 9, 10, 10, 11, 13, 52]):
    ws.column_dimensions[col].width = w

# ============ Sheet2 分渠道明细 ============
ws2 = wb.create_sheet("分渠道明细")
ws2.append(["分渠道指标明细（2025Q3）"])
ws2["A1"].font = SUB_FONT
ws2.append(["渠道", "有效工单", "FRT均值(h)", "FRT中位(h)", "首响SLA(h)", "达标率%", "解决时长均值(h)", "解决率%",
            "订单量", "准时妥投率%", "妥投异常单", "退货率%"])
for c in ws2[2]: c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
CH_ORDER = ["Amazon-US", "Amazon-EU", "独立站Shopify", "TikTok-Shop", "MercadoLibre", "天猫国际/京东"]
for ch in CH_ORDER:
    t = T["by_channel"][ch]; f = F["by_channel"][ch]; r = R["by_channel"].get(ch, {})
    ws2.append([ch, t["n_valid"], t["frt_mean"], t["frt_median"], t["sla_h"], t["sla_rate"],
                t["res_mean"], t["resolve_rate"], f["orders"], f["ontime_rate"], f["abnormal"],
                r.get("return_rate")])
ws2.append(["合计/整体", T["valid_n"], T["frt_mean"], T["frt_median"], "—", T["sla_rate"],
            T["res_mean"], T["resolve_rate"], F["total_orders"], F["ontime_rate"], F["abnormal_n"], R["return_rate"]])
for row in ws2.iter_rows(min_row=3, max_row=3 + len(CH_ORDER) + 1):
    for c in row: c.border = THIN
for col, w in zip("ABCDEFGHIJKL", [15, 9, 11, 11, 10, 9, 14, 9, 9, 13, 11, 9]):
    ws2.column_dimensions[col].width = w

# ============ Sheet3 分品类明细 ============
ws3 = wb.create_sheet("分品类明细")
ws3.append(["分品类订单与退货明细（2025Q3）"])
ws3["A1"].font = SUB_FONT
ws3.append(["品类", "订单量", "已妥投", "准时妥投率%", "退货订单数", "退货率%", "备注"])
for c in ws3[2]: c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
for cat in ["尿裤湿巾", "喂养瓶具", "床品家居", "洗护个护", "早教玩具", "大件出行"]:
    f = F["by_category"][cat]; r = R["by_category"][cat]
    note = "大件高货值高退货" if cat == "大件出行" else ("耗材复购低退货" if cat == "尿裤湿巾" else "")
    ws3.append([cat, f["orders"], f["delivered"], f["ontime_rate"], r["return_orders"], r["return_rate"], note])
for row in ws3.iter_rows(min_row=3, max_row=8):
    for c in row: c.border = THIN
for col, w in zip("ABCDEFG", [12, 9, 9, 13, 11, 9, 20]):
    ws3.column_dimensions[col].width = w

# ============ Sheet4 周度与月度趋势 ============
ws4 = wb.create_sheet("周度与月度趋势")
ws4.append(["周度趋势（W1=07-01~07-07 … W13=09-23~09-30）"])
ws4["A1"].font = SUB_FONT
ws4.append(["周次", "有效工单", "FRT均值(h)", "达标率%", "订单量", "已妥投", "准时妥投率%"])
for c in ws4[2]: c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER; c.border = THIN
tk_w = {r["week"]: r for r in T["weekly"]}
fu_w = {r["week"]: r for r in F["weekly"]}
for w in range(1, 14):
    wk = f"W{w}"; t = tk_w.get(wk, {}); f = fu_w.get(wk, {})
    ws4.append([wk, t.get("n_valid", ""), t.get("frt_mean", ""), t.get("sla_rate", ""),
                f.get("orders", ""), f.get("delivered", ""), f.get("ontime_rate", "")])
for row in ws4.iter_rows(min_row=3, max_row=15):
    for c in row: c.border = THIN
ws4.append([])
ws4.append(["月度趋势"])
ws4.cell(row=ws4.max_row, column=1).font = SUB_FONT
ws4.append(["月份", "有效工单", "FRT均值(h)", "达标率%", "解决率%", "订单量", "准时妥投率%", "NPS"])
for c in ws4[ws4.max_row]: c.font = HDR_FONT; c.fill = HDR_FILL; c.alignment = CENTER
nps_m = N["2025Q3"]["by_month"]
for mo in ["2025-07", "2025-08", "2025-09"]:
    t = T["by_month"][mo]; f = F["by_month"][mo]; n = nps_m.get(mo, {})
    ws4.append([mo, t["n_valid"], t["frt_mean"], t["sla_rate"], t["resolve_rate"],
                f["orders"], f["ontime_rate"], n.get("nps", "")])
for col, w in zip("ABCDEFGH", [8, 10, 12, 9, 9, 9, 13, 8]):
    ws4.column_dimensions[col].width = w

# ============ Sheet5 口径说明 ============
ws5 = wb.create_sheet("口径说明")
ws5.append(["口径处理与数据质量说明"])
ws5["A1"].font = SUB_FONT
notes = [
 "1. 统计窗口：2025-07-01至09-30（UTC自然日，含首尾）；周度自07-01起7天一桶（W13=09-23~09-30含8天）。",
 "2. 工单：附件01共7,400条，剔除测试单110条、垃圾邮件71条后有效工单7,219条；时间戳倒置42条不计入FRT/解决时长统计但计入工单总量。",
 "3. 时间戳：MercadoLibre渠道工单时间戳为墨西哥城时间(UTC-6)，已统一+6h换算UTC后分桶；FRT/解决时长为差值不受影响。",
 "4. FRT=首次人工响应时间-创建时间；渠道上报FRT字段单位混用（分钟/小时，约126条单位噪声）仅供参考，未采用。",
 "5. 解决时长仅统计状态='已解决'工单；'已关闭'=超时未解决自动关闭，不计入解决时长与解决率。",
 "6. NPS：有效样本755条（剔除无效评分10条、重复提交7条）；Promoters(9-10)=454、Passive(7-8)=153、Detractors(0-6)=148，NPS=60.1%-19.6%=41（四舍五入）。",
 "7. CSAT：分'工单结案回访'(n=1,320,均值4.085)与'妥投回访'(n=652,均值4.156)两个口径，不混合；同一关联单号仅保留最新评价。",
 "8. 准时妥投率：分母=状态'已妥投'订单26,781单；MELI渠道时效以'天'记录已×24换算小时比较；'签收异常'677单不计入分母，单列妥投异常率2.47%。",
 "9. 退货率：Q3申请的'退货退款'类型且状态≠'已拒绝'的去重订单1,472单/总订单30,000=4.91%；剔除107条Q4初申请记录；'换货'420单单列换货率1.40%；'仅退款'181单不计入退货率。",
 "10. 退款金额：状态='已完成'实际退款金额按币种×汇率（USD7.10/EUR7.80/GBP9.20/MXN0.41）折CNY合计1,064,622元；'审核中'与'已拒绝'不计入。",
 "11. 历史基准：Q2-2025与Q3-2024指标见附件06'指标基准'表，已按同口径预计算；NPS历史值可由附件02对应sheet复算（Q2=45、Q3-2024=32）。",
 "12. 局限：退货率按申请日期口径，当月退货存在妥投后滞后，9月退货尚未完全回流；NPS/CSAT为样本调查，样本量见各指标备注。",
]
for n in notes:
    ws5.append([n])
for row in ws5.iter_rows(min_row=2):
    for c in row: c.alignment = WRAP
ws5.column_dimensions["A"].width = 140

wb.save(OUT)
print("saved:", OUT)
