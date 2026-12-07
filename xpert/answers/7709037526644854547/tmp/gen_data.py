#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037526644854547 关务与贸易合规工作流 > 计算跨境申报价值
场景：棉朵BloomBaby 2025-11 黑五/圣诞备货，杭州总部→德国全资子公司（棉朵EU GmbH）
  关联调拨 FCL 40HQ 海运（宁波→汉堡，CIF Hamburg，Incoterms 2020），
  报关单预留 EX20251118-021，发票 BB-INV-2025-1118（关联形式发票），EUR 计价。
  批次 18 行 = 关联调拨计费行13 + 免费样品行2 + 满赠赠品行2 + 进境修理复出行1。
与参考题(7705057187990949666 双11 FBA US 补货)/T9(成交价格法+运保费+折扣)差异：
  买卖双方=全资母子公司（特殊经济关系），成交价格法须先过关联价格测试；
  样品/赠品/返修复出无成交价格，分别走同型号FOB估价/计算价格/原进境申报价值；
  协助费=买方（德国子公司）免费提供模具的加计项；币制=EUR/CNY=7.80。
核定口径（附件04 V-01~V-10 权威）：
  V-04 关联价格测试 |调拨价-第三方无关联成交价|/第三方价 ≤±5% → 接受调拨价，
      超差行改用相同货物成交价格（第三方价）；本批 BB-1000 -9.23%、CS-200 +6.90%
      两行改按第三方价核定，TK-100 -5.00% 恰在边界判定为通过。
  V-03 运保费按各行核定CIF货值占核定CIF总额(计费行)比例分摊；
      保费按发票CIF实付（21,790.00×0.3%=65.37）。
  V-05 协助费本批次=9,600/4=2,400.00，按计费行采购成本占比分摊。
  V-06 样品按同型号核定FOB单价估价；V-07 赠品同型号FOB或计算价格(成本×1.25)；
  V-08 返修复出=原进境申报货物价值(14.20×60=852.00)。非货值行不参与分摊。
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, sys
from decimal import Decimal, ROUND_HALF_UP

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)
_BASE = os.path.dirname(os.path.dirname(_PKG))
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

D = lambda x: Decimal(str(x))
Q = Decimal("0.01")
def r2(x): return D(x).quantize(Q, rounding=ROUND_HALF_UP)

# ============================================================
# 参数（附件04 权威）
# ============================================================
FREIGHT = D("2850.00")     # 40HQ 宁波→汉堡 海运运费 EUR（凭证 FW-NGB-2511-230）
INS_RATE = D("0.003")      # 保险费率 0.3%×发票CIF货值（保单 POL-2025-91730）
ASSIST_TOTAL = D("9600.00")  # 买方免费提供模具协助费总额 EUR
ASSIST_BATCHES = 4
ASSIST_BATCH = ASSIST_TOTAL / ASSIST_BATCHES   # 本批次 2,400.00
COST_MARKUP = D("1.25")    # 计算价格=采购成本×1.25（成本+合理利润，V-07）
FX = D("7.80")             # EUR/CNY 中间价（2025-10 均值）
TEST_LIMIT = D("0.05")     # 关联价格测试阈值 ±5%（V-04）
REPAIR_UNIT = D("14.20")   # 返修复出原进境申报货物价值 EUR/件

# ============================================================
# 发货明细 18 行
# tuple: sku, name, hs8, qty, cost, cat, tp_cif(调拨单价), indie_cif(第三方价)
# cat: 调拨=计费行(价格测试) / 样品 / 赠品 / 返修
# 非调拨行 tp_cif/indie_cif 仅作展示位（PP-30 无同型号、PT-03 按原值）
# ============================================================
LINES = [
 ("NB-DB01","纸尿裤日用NB",        "9619.00.11",600, "3.20","调拨","4.85","4.90"),
 ("NB-DB02","纸尿裤夜用NB+",       "9619.00.11",480, "3.80","调拨","5.65","5.60"),
 ("FW-80",  "婴儿湿巾80抽",        "3401.19.90",800, "1.10","调拨","1.75","1.80"),
 ("BF-150", "防胀气奶瓶150ml",     "3924.10.00",360, "2.40","调拨","3.60","3.60"),
 ("BF-250", "防胀气奶瓶250ml",     "3924.10.00",300, "2.80","调拨","4.30","4.20"),
 ("SC-250", "吸管杯250ml",         "3924.10.00",240, "3.20","调拨","4.70","4.80"),
 ("BS-4P",  "婴儿床品四件套",      "6302.21.90",150,"11.00","调拨","16.00","16.50"),
 ("CM-90",  "护脊婴儿床垫90×190",  "9404.21.90", 24,"38.00","调拨","55.00","57.00"),
 ("MP-60",  "隔尿垫防水床笠",      "6307.90.90",300, "2.80","调拨","4.10","4.20"),
 ("BS-300", "婴儿洗发沐浴露300ml", "3401.30.00",360, "2.20","调拨","3.20","3.30"),
 ("TK-100", "早教积木100pcs",      "9503.00.40",200, "6.50","调拨","9.31","9.80"),
 ("BB-1000","轻便婴儿车",          "8715.00.00", 12,"86.00","调拨","118.00","130.00"),
 ("CS-200", "提篮式安全座椅",      "9401.80.90", 18,"58.00","调拨","93.00","87.00"),
 # 非货值行
 ("BF-150", "防胀气奶瓶150ml(样品)","3924.10.00", 20, "2.40","样品", None,  None),
 ("TK-100", "早教积木100pcs(样品)", "9503.00.40", 15, "6.50","样品", None,  None),
 ("FW-80",  "婴儿湿巾80抽(赠品)",   "3401.19.90",400, "1.10","赠品", None,  None),
 ("PP-30",  "护臀膏体验装30ml(赠品)","3304.99.00",500, "0.90","赠品", None,  None),
 ("PT-03",  "恒温水壶1.5L(返修复出)","8516.79.90",60,"8.40","返修", None,  None),
]

# ============================================================
# 核定引擎（V-01~V-10）
# ============================================================
def compute():
    rows = []
    bill = [l for l in LINES if l[5] == "调拨"]
    # ---- Step1 关联价格测试 + 核定CIF单价 ----
    inv_cif = D(0); decl_cif = D(0); cost_total = D(0)
    for sku, name, hs8, qty, cost, cat, tp, indie in bill:
        tp_d, in_d, qty_d, cost_d = D(tp), D(indie), D(qty), D(cost)
        diff = (tp_d - in_d) / in_d
        passed = abs(diff) <= TEST_LIMIT
        unit = tp_d if passed else in_d        # 核定CIF单价
        cif_val = r2(unit * qty_d)
        inv_cif += r2(tp_d * qty_d)            # 发票CIF（按调拨价）
        decl_cif += cif_val
        cost_total += r2(cost_d * qty_d)
        rows.append(dict(sku=sku, name=name, hs8=hs8, qty=qty, cost=D(cost), cat=cat,
                         tp=tp_d, indie=in_d, diff=diff, passed=passed,
                         unit=unit, cif_val=cif_val, cost_val=r2(cost_d * qty_d),
                         method="成交价格法(调拨价)" if passed else "相同货物成交价格(第三方价)",
                         rules="V-02/V-04"))
    ins = r2(inv_cif * INS_RATE)               # 保费按发票CIF实付
    fd = FREIGHT + ins
    fob_th = decl_cif - fd                     # FOB小计理论值
    k = fob_th / decl_cif                      # FOB系数
    # ---- Step2 行级运保费分摊 + FOB申报价 + 协助费 ----
    for r in rows:
        r["f_share"] = r2(FREIGHT * r["cif_val"] / decl_cif)
        r["i_share"] = r2(ins * r["cif_val"] / decl_cif)
        r["fob_val"] = r2(r["cif_val"] - r["f_share"] - r["i_share"])
        r["assist"] = r2(ASSIST_BATCH * r["cost_val"] / cost_total)
        r["decl_usd"] = r2(r["fob_val"] + r["assist"])
    fob_map = {r["sku"]: r["fob_val"] / D(r["qty"]) for r in rows}   # 同型号FOB单价
    # ---- Step3 非货值行核定 ----
    for sku, name, hs8, qty, cost, cat, tp, indie in LINES:
        if cat == "调拨":
            continue
        qty_d = D(qty)
        if cat in ("样品", "赠品") and sku in fob_map:
            val = r2(fob_map[sku] * qty_d)
            method = "同型号核定FOB单价估价"; rules = "V-06" if cat == "样品" else "V-07"
        elif cat == "赠品":                    # PP-30 无同型号 → 计算价格
            val = r2(D(cost) * COST_MARKUP * qty_d)
            method = "计算价格(成本×1.25)"; rules = "V-07"
        else:                                  # 返修复出 → 原进境申报货物价值
            val = r2(REPAIR_UNIT * qty_d)
            method = "原进境申报货物价值"; rules = "V-08"
        rows.append(dict(sku=sku, name=name, hs8=hs8, qty=qty, cost=D(cost), cat=cat,
                         tp=None, indie=None, diff=None, passed=None,
                         unit=None, cif_val=None, cost_val=r2(D(cost) * qty_d),
                         f_share=D(0), i_share=D(0), fob_val=val, assist=D(0),
                         decl_usd=val, method=method, rules=rules))
    # ---- Step4 汇总 ----
    bill_rows = [r for r in rows if r["cat"] == "调拨"]
    fob_sum = sum(r["fob_val"] for r in bill_rows)          # 行级FOB合计
    assist_sum = sum(r["assist"] for r in bill_rows)
    decl_bill = sum(r["decl_usd"] for r in bill_rows)
    decl_smp = sum(r["decl_usd"] for r in rows if r["cat"] == "样品")
    decl_gwp = sum(r["decl_usd"] for r in rows if r["cat"] == "赠品")
    decl_rp = sum(r["decl_usd"] for r in rows if r["cat"] == "返修")
    decl_total = decl_bill + decl_smp + decl_gwp + decl_rp
    return dict(rows=rows, inv_cif=inv_cif, decl_cif=decl_cif, cost_total=cost_total,
                ins=ins, freight=FREIGHT, fd=fd, fob_th=fob_th, k=k,
                fob_sum=fob_sum, tail_fob=fob_sum - fob_th,
                assist_sum=assist_sum, tail_assist=assist_sum - ASSIST_BATCH,
                decl_bill=decl_bill, decl_smp=decl_smp, decl_gwp=decl_gwp,
                decl_rp=decl_rp, decl_total=decl_total, decl_cny=r2(decl_total * FX),
                qty_bill=sum(r["qty"] for r in bill_rows),
                qty_smp=sum(r["qty"] for r in rows if r["cat"] == "样品"),
                qty_gwp=sum(r["qty"] for r in rows if r["cat"] == "赠品"),
                qty_rp=sum(r["qty"] for r in rows if r["cat"] == "返修"),
                fx=FX)

R = compute()
# stats.json（数字自洽证据）
stats = {
 "inv_cif_eur": str(R["inv_cif"]), "decl_cif_eur": str(R["decl_cif"]),
 "price_test": {r["sku"]: {"diff_pct": str((r["diff"] * 100).quantize(D("0.01"))),
                           "passed": r["passed"], "unit": str(r["unit"])}
                for r in R["rows"] if r["cat"] == "调拨"},
 "freight": str(R["freight"]), "ins": str(R["ins"]), "fd": str(R["fd"]),
 "fob_th": str(R["fob_th"]), "fob_sum": str(R["fob_sum"]),
 "tail_fob": str(R["tail_fob"]), "k": str(R["k"].quantize(D("0.000001"))),
 "cost_total": str(R["cost_total"]), "assist_batch": str(ASSIST_BATCH),
 "assist_sum": str(R["assist_sum"]), "tail_assist": str(R["tail_assist"]),
 "decl_bill": str(R["decl_bill"]), "decl_smp": str(R["decl_smp"]),
 "decl_gwp": str(R["decl_gwp"]), "decl_rp": str(R["decl_rp"]),
 "decl_total_eur": str(R["decl_total"]), "decl_total_cny": str(R["decl_cny"]),
 "qty": {"bill": R["qty_bill"], "smp": R["qty_smp"], "gwp": R["qty_gwp"],
         "rp": R["qty_rp"], "total": R["qty_bill"] + R["qty_smp"] + R["qty_gwp"] + R["qty_rp"]},
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
for kk, vv in stats.items():
    if kk != "price_test":
        print(kk, "=", vv)
print("price_test:")
for kk, vv in stats["price_test"].items():
    print("  ", kk, vv)

E = lambda x: float(D(x))   # 写 xlsx 用

# ============================================================
# 附件01 关联调拨发货清单
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "发货明细"
write_title(ws, "棉朵BloomBaby · 关联调拨出口发货清单（报关单预留 EX20251118-021，2025-11 黑五/圣诞备货 FCL 40HQ，宁波→汉堡，卖方=棉朵(杭州)→买方=棉朵EU GmbH 全资子公司）", 12)
ws.append([])
hdr = ["行号", "SKU编码", "商品名称", "HS编码(8位)", "数量(件)", "采购成本(EUR/件)",
       "货物类别", "调拨单价CIF(EUR)", "无关联第三方成交价CIF(EUR)", "发票CIF货值(EUR)", "备注"]
ws.append(hdr); style_header(ws, 3, len(hdr))
for i, r in enumerate(R["rows"], 1):
    inv_line = r2(r["tp"] * D(r["qty"])) if r["cat"] == "调拨" else None
    note = {"调拨": "关联调拨计费行，待价格测试(V-04)",
            "样品": "KOL测评寄样，免收费(V-06)",
            "赠品": "黑五满赠GWP，无对价(V-07)",
            "返修": "进境修理物品复运出境，监管方式1300(V-08)"}[r["cat"]]
    ws.append([i, r["sku"], r["name"], r["hs8"], r["qty"], E(r["cost"]), r["cat"],
               E(r["tp"]) if r["tp"] else "—",
               E(r["indie"]) if r["indie"] else "—",
               E(inv_line) if inv_line else "—", note])
ws.append([])
ws.append(["合计", "—", "—", "—", sum(r["qty"] for r in R["rows"]), "—",
           "调拨13/样品2/赠品2/返修1", "—", "—", E(R["inv_cif"]),
           "发票CIF合计仅含调拨计费行(按调拨价)；非货值行不产生应收"])
autowidth(ws, [6, 10, 22, 13, 9, 14, 9, 14, 20, 14, 44])
wrap_all(ws)
ws2 = wb.create_sheet("货柜与运输信息")
ws2.append(["项目", "内容", "说明"]); style_header(ws2, 1, 3)
for r in [
 ["运输方式", "海运FCL 40HQ整柜", "宁波港→汉堡港，1×40HQ，约58.2 CBM"],
 ["贸易术语", "CIF Hamburg（Incoterms 2020）", "运费与保险费由卖方承担、计入发票价；出口申报价值按FOB口径核定须扣除(V-01/V-02)"],
 ["买卖双方关系", "同一集团全资母子公司", "卖方棉朵(杭州)供应链有限公司100%控股买方棉朵EU GmbH——特殊经济关系，成交价格法须先通过V-04价格测试"],
 ["收货与用途", "德国不莱梅保税仓+Amazon FBA DE", "黑五(2025-11-28)/圣诞备货；样品寄KOL测评；赠品用于满赠活动；返修行系进境修理复出"],
 ["报关口岸", "宁波海关", "一般贸易出口(返修行监管方式1300 修理物品复出)"],
 ["申报币制", "EUR（报关单同步列CNY）", "EUR/CNY中间价7.80（2025-10均值，附件04参数表）"],
 ["发票号", "BB-INV-2025-1118", "关联形式发票，详见附件02"],
 ["关联单证", "进境修理报关单 IMP2025-0914-033", "PT-03返修行原进境申报价值依据（附件05）"],
]:
    ws2.append(r)
autowidth(ws2, [16, 36, 60]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件01_关联调拨发货清单.xlsx"))

# ============================================================
# 附件02 商业发票与关联价格测试数据
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "商业发票要素"
write_title(ws, "COMMERCIAL INVOICE / 商业发票（关联形式发票）", 3)
ws.append([])
for r in [
 ["发票号 Invoice No.", "BB-INV-2025-1118"],
 ["发票日期 Date", "2025-11-14"],
 ["卖方 Seller", "棉朵BloomBaby（杭州）供应链有限公司 / BloomBaby Supply Chain (Hangzhou) Co., Ltd."],
 ["买方 Buyer", "棉朵EU GmbH（BloomBaby EU GmbH, Hamburg）——卖方全资子公司，特殊经济关系"],
 ["贸易术语 Terms", "CIF Hamburg（Incoterms 2020）"],
 ["原产国 Country of Origin", "中国 China"],
 ["币制 Currency", "EUR"],
 ["结算条件 Payment", "集团内部调拨往来（月结净额清算），无对外收付"],
 ["发票性质", "关联形式发票：调拨单价为集团转让定价口径，须经V-04价格测试后方可作为成交价格"],
]:
    ws.append(r)
ws.append([])
ws.append(["发票CIF货值合计(EUR)", E(R["inv_cif"]), "13个调拨计费行按调拨单价合计；样品/赠品/返修行无对价不计入"])
autowidth(ws, [30, 62, 56]); wrap_all(ws)
ws2 = wb.create_sheet("关联价格测试对照")
ws2.append(["SKU编码", "商品名称", "数量", "调拨单价CIF(EUR)", "第三方成交价CIF(EUR)",
            "差异率", "测试结论(V-04 ±5%)", "核定CIF单价(EUR)", "定价依据"])
style_header(ws2, 1, 9)
for r in R["rows"]:
    if r["cat"] != "调拨":
        continue
    ws2.append([r["sku"], r["name"], r["qty"], E(r["tp"]), E(r["indie"]),
                str((r["diff"] * 100).quantize(D("0.01"))) + "%",
                "通过" if r["passed"] else "不通过",
                E(r["unit"]), r["method"]])
ws2.append([])
ws2.append(["基准说明", "第三方成交价=同期(2025-10~11)售予无关联英国经销商BabyWorld UK Ltd的同型号CIF Hamburg口径成交价（订单BW-2510-118/BW-2511-042），为V-04测试基准与V-04改价依据；差异率=(调拨价-第三方价)/第三方价。"])
autowidth(ws2, [10, 22, 8, 15, 18, 9, 14, 14, 30]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件02_商业发票与关联价格测试数据.xlsx"))

# ============================================================
# 附件03 运保费与协助费凭证
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "运保费凭证"
write_title(ws, "棉朵BloomBaby · 国际运费/保险费/协助费凭证（报关单预留 EX20251118-021）", 4)
ws.append([])
ws.append(["凭证类型", "单号", "金额(EUR)", "计费口径与说明"]); style_header(ws, 3, 4)
ws.append(["国际海运运费", "FW-NGB-2511-230", E(FREIGHT),
           "1×40HQ整柜 宁波→汉堡，CIF术语下运费由卖方承担计入发票价；核定申报价值时须扣除(V-02)"])
ws.append(["海运保险费", "POL-2025-91730", E(R["ins"]),
           f"按发票CIF货值0.3%计收：{R['inv_cif']:.2f}×0.3%={R['ins']:.2f} EUR；一切险(ICC-A)"])
ws.append(["买方免费提供模具协助费", "AST-DE-2025-009", E(ASSIST_BATCH),
           "买方棉朵EU GmbH免费向卖方提供纸尿裤/奶瓶专用模具，协助费总额EUR9,600.00按4批次均摊，本批次计EUR2,400.00(V-05)，按计费行采购成本占比分摊"])
ws.append([])
ws.append(["运保费合计", "—", E(R["fd"]), "运费2,850.00+保费65.37，按各行核定CIF货值占核定CIF总额比例分摊(V-03)；非货值行不参与"])
ws.append(["口径说明", "①保费按发票CIF(21,790.00)实付计收，分摊基数=核定CIF总额(21,826.00，价格测试改价后)；②协助费为法定加计项，漏计构成申报不实；③样品/赠品/返修行不参与运保费与协助费分摊。"])
autowidth(ws, [22, 18, 12, 84]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件03_运保费与协助费凭证.xlsx"))

# ============================================================
# 附件04 申报价值计算规则与参数
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "申报价值规则"
write_title(ws, "棉朵BloomBaby · 关联调拨出口申报价值计算规则与参数（V-01~V-10，2025-11版）", 2)
ws.append([])
ws.append(["规则编号", "规则内容"]); style_header(ws, 3, 2)
for r in [
 ["V-01", "申报价值口径：出口报关申报价值按FOB口径核定（不含国际运费与保险费）。"],
 ["V-02", "术语调整：贸易术语为CIF/CFR的，申报价值=核定CIF货值-国际运费分摊-保险费分摊；FOB术语直接采用。"],
 ["V-03", "运保费分摊：国际运费与保险费合计按各计费行核定CIF货值占核定CIF总额（仅调拨计费行）的比例分摊；样品/赠品/返修行不参与分摊。"],
 ["V-04", "关联价格测试：买卖双方存在特殊经济关系（全资母子公司）的，成交价格法适用前提是价格未受关系影响——|调拨单价-同期无关联第三方成交价|/第三方价≤±5%判定为通过，接受调拨价；超差行成交价格法不适用，改按相同货物成交价格（第三方成交价，同CIF口径）核定。"],
 ["V-05", "协助费用：买方免费/减价提供的模具、研发、技术支持等协助费用为法定加计项，计入申报价值；分期分摊的按本批次分摊额计入，按计费行采购成本（成本单价×数量）占比分摊至各计费行；非货值行不参与。"],
 ["V-06", "样品估价：免费样品无成交价格，按同型号调拨计费行核定FOB单价×样品数量估价计入申报价值；数量计入件数但不产生应收款，不参与运保费与协助费分摊。"],
 ["V-07", "赠品估价：满赠活动赠品无对价——有同型号计费行的按同型号核定FOB单价估价；无同型号的按计算价格=采购成本×(1+25%)核定FOB等值；不参与运保费与协助费分摊。"],
 ["V-08", "返修复出口：进境修理物品复运出境（监管方式1300），申报价值=原进境报关单申报货物价值（FOB等值）；境内修理费与料件费已由境内结算、复出申报不重复加计；不参与运保费与协助费分摊。"],
 ["V-09", "币制换算：申报币制EUR；报关单需同时填报人民币金额时按中国人民银行中间价EUR/CNY=7.80（2025-10均值）换算。"],
 ["V-10", "舍入与留痕：EUR金额行级保留2位（分摊四舍五入到分）；行级分摊尾差计入汇总表「舍入尾差」行、不调整单行；核定表逐行列示核定单价来源（调拨价/第三方价/估价/原值）与规则编号，可由发票、凭证、参数表独立复算。"],
]:
    ws.append(r)
autowidth(ws, [12, 120]); wrap_all(ws)
ws2 = wb.create_sheet("参数表")
ws2.append(["参数", "取值", "依据/说明"]); style_header(ws2, 1, 3)
for r in [
 ["汇率 EUR/CNY", "7.80", "中国人民银行中间价，2025-10均值（BRAND_BIBLE汇率锚点）"],
 ["保险费率", "0.3%×发票CIF货值", "保单POL-2025-91730计收口径；发票CIF=21,790.00，保费=65.37"],
 ["国际运费", "EUR 2,850.00", "40HQ宁波→汉堡，凭证FW-NGB-2511-230"],
 ["协助费总额", "EUR 9,600.00", "买方免费提供模具，服务期内4批次均摊"],
 ["本批次协助费分摊", "EUR 2,400.00", "9,600÷4，V-05"],
 ["协助费分摊基数", "计费行采购成本合计 EUR 14,666.00", "成本单价×数量，仅调拨计费行"],
 ["运保费分摊基数", "核定CIF货值合计 EUR 21,826.00", "价格测试改价后，仅调拨计费行"],
 ["计算价格加成率", "25%", "V-07 无同型号赠品PP-30：0.90×1.25=1.125→行值562.50"],
 ["返修原进境申报价值", "EUR 14.20/件×60=852.00", "进境修理报关单IMP2025-0914-033（附件05）"],
 ["本批次发票号", "BB-INV-2025-1118", "附件02"],
 ["报关单预留号", "EX20251118-021", "宁波海关一般贸易出口+修理物品复出"],
]:
    ws2.append(r)
autowidth(ws2, [24, 30, 62]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件04_申报价值计算规则与参数.xlsx"))

# ============================================================
# 附件05 非货值货物估价依据
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "估价依据清单"
write_title(ws, "棉朵BloomBaby · 非货值货物估价依据（样品/赠品/返修复出）", 6)
ws.append([])
ws.append(["类别", "SKU编码", "数量", "用途/事由", "估价口径", "依据单证"]); style_header(ws, 3, 6)
ws.append(["样品", "BF-150", 20, "德国KOL测评寄样（BabyGearLab/Windeln.de），免收费", "同型号调拨计费行核定FOB单价×20（V-06）", "寄样审批SAM-2025-118"])
ws.append(["样品", "TK-100", 15, "德国KOL测评寄样，免收费", "同型号调拨计费行核定FOB单价×15（V-06）", "寄样审批SAM-2025-118"])
ws.append(["赠品", "FW-80", 400, "黑五满赠活动GWP（单笔满€79赠湿巾80抽）", "同型号核定FOB单价×400（V-07）", "黑五GWP活动方案MKT-BF-2025-11"])
ws.append(["赠品", "PP-30", 500, "黑五满赠活动GWP（纸尿裤加赠护臀膏体验装），无同型号计费行", "计算价格=采购成本0.90×(1+25%)=1.125/件×500=562.50（V-07）", "成本核算单CST-PP30-2025-10"])
ws.append(["返修", "PT-03", 60, "进境修理物品复运出境：2025-09批次恒温水壶温控故障召回，境内修复后复出", "原进境报关单申报货物价值14.20/件×60=852.00（V-08）", "进境修理报关单IMP2025-0914-033/保证金台账"])
autowidth(ws, [8, 10, 8, 52, 52, 40]); wrap_all(ws)
ws2 = wb.create_sheet("返修复出原值单证")
ws2.append(["项目", "内容", "说明"]); style_header(ws2, 1, 3)
for r in [
 ["原进境报关单号", "IMP2025-0914-033", "2025-09-14宁波进境，监管方式1300进境修理物品"],
 ["原申报货物价值", "EUR 14.20/件×60=852.00", "进境时按货物价值申报并缴纳保证金；复出销保"],
 ["修理结算", "境内修理费EUR 1,180.00+料件费EUR 264.00", "由卖方境内结算，复出申报不重复加计（V-08）"],
 ["复出监管方式", "1300 修理物品复出", "同一批次原物复出，无贸易对价"],
]:
    ws2.append(r)
autowidth(ws2, [20, 40, 60]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件05_非货值货物估价依据.xlsx"))

# ============================================================
# deliverable 关联调拨出口申报价值核定表
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "申报价值核定明细"
write_title(ws, "棉朵BloomBaby · 关联调拨出口申报价值核定表（报关单EX20251118-021 / 发票BB-INV-2025-1118）", 17)
ws.append(["核定基准日", "2025-11-18", "规则依据", "V-01~V-10（附件04）", "汇率", "EUR/CNY=7.80"])
ws.append([])
hdr = ["行号", "SKU编码", "商品名称", "HS编码", "数量", "货物类别",
       "调拨单价CIF(EUR)", "第三方成交价CIF(EUR)", "差异率", "价格测试",
       "核定CIF单价(EUR)", "核定CIF货值(EUR)", "运费分摊(EUR)", "保险分摊(EUR)",
       "FOB申报价(EUR)", "协助费分摊(EUR)", "申报价值(EUR)", "申报价值(CNY)", "规则引用"]
ws.append(hdr); style_header(ws, 4, len(hdr))
for i, r in enumerate(R["rows"], 1):
    ws.append([i, r["sku"], r["name"], r["hs8"], r["qty"], r["cat"],
               E(r["tp"]) if r["tp"] else "—",
               E(r["indie"]) if r["indie"] else "—",
               (str((r["diff"] * 100).quantize(D("0.01"))) + "%") if r["diff"] is not None else "—",
               ("通过" if r["passed"] else "不通过") if r["passed"] is not None else "—",
               E(r["unit"]) if r["unit"] else "—",
               E(r["cif_val"]) if r["cif_val"] else "—",
               E(r["f_share"]), E(r["i_share"]), E(r["fob_val"]), E(r["assist"]),
               E(r["decl_usd"]), E(r2(r["decl_usd"] * FX)), r["rules"] + "/" + r["method"]])
ws.append([])
bill_rows = [r for r in R["rows"] if r["cat"] == "调拨"]
ws.append(["调拨计费行小计", "—", "—", "—", R["qty_bill"], "调拨", "—", "—", "—", "—", "—",
           E(R["decl_cif"]), E(sum(r["f_share"] for r in bill_rows)),
           E(sum(r["i_share"] for r in bill_rows)), E(R["fob_sum"]),
           E(R["assist_sum"]), E(R["decl_bill"]), E(r2(R["decl_bill"] * FX)), "—"])
for label, cat, qtyk, declk in [("样品估值小计", "样品", "qty_smp", "decl_smp"),
                                 ("赠品估值小计", "赠品", "qty_gwp", "decl_gwp"),
                                 ("返修复出小计", "返修", "qty_rp", "decl_rp")]:
    ws.append([label, "—", "—", "—", R[qtyk], cat, "—", "—", "—", "—", "—", "—",
               "0.00", "0.00", "—", "0.00", E(R[declk]), E(r2(R[declk] * FX)), "—"])
ws.append(["申报价值合计", "—", "—", "—",
           R["qty_bill"] + R["qty_smp"] + R["qty_gwp"] + R["qty_rp"],
           "—", "—", "—", "—", "—", "—", "—", "—", "—", "—", "—",
           E(R["decl_total"]), E(R["decl_cny"]), "—"])
autowidth(ws, [6, 10, 22, 13, 8, 8, 13, 15, 9, 9, 13, 14, 12, 12, 13, 13, 13, 14, 40])
wrap_all(ws)
ws2 = wb.create_sheet("汇总核对")
ws2.append(["项目", "金额(EUR)", "计算口径", "备注"]); style_header(ws2, 1, 4)
for r in [
 ["发票CIF货值合计(调拨价)", R["inv_cif"], "Σ调拨行数量×调拨单价", "13个计费行，BB-INV-2025-1118"],
 ["核定CIF货值合计(改价后)", R["decl_cif"], "Σ调拨行数量×核定CIF单价", "BB-1000/CS-200改按第三方价，差额+36.00"],
 ["国际运费", R["freight"], "40HQ凭证FW-NGB-2511-230", "按核定CIF货值占比分摊(V-03)"],
 ["海运保险费", R["ins"], "发票CIF×0.3%，保单POL-2025-91730", "实付口径21,790.00×0.3%"],
 ["运保费合计", R["fd"], "2,850.00+65.37", "—"],
 ["FOB申报价值小计(理论)", r2(R["fob_th"]), "21,826.00-2,915.37", "未舍入"],
 ["FOB申报价值小计(行级合计)", r2(R["fob_sum"]), "Σ各行FOB申报价", f"舍入尾差{R['tail_fob']:+.2f} EUR(V-10)"],
 ["协助费用(本批次)", ASSIST_BATCH, "9,600÷4，按计费行采购成本14,666.00占比分摊", f"行级合计{R['assist_sum']:.2f}，尾差{R['tail_assist']:+.2f}"],
 ["调拨计费行申报价值", r2(R["decl_bill"]), "FOB行级合计+协助费", "—"],
 ["样品申报估值", r2(R["decl_smp"]), "BF-150×20+TK-100×15按同型号FOB单价", "V-06"],
 ["赠品申报估值", r2(R["decl_gwp"]), "FW-80×400同型号FOB+PP-30×500计算价格562.50", "V-07"],
 ["返修复出申报价值", r2(R["decl_rp"]), "原进境申报14.20×60", "V-08"],
 ["申报价值合计(EUR)", r2(R["decl_total"]), "调拨+样品+赠品+返修", "—"],
 ["申报价值合计(CNY)", R["decl_cny"], "EUR合计×7.80", "报关单人民币列"],
 ["调拨计费行件数", R["qty_bill"], "—", "非货值行995件另计(样35+赠900+修60)"],
]:
    ws2.append(r)
autowidth(ws2, [28, 16, 48, 36]); wrap_all(ws2)
ws3 = wb.create_sheet("规则与口径说明")
ws3.append(["本表按附件04规则V-01~V-10核定；关键口径：①成交价格法须先过关联价格测试(±5%)，BB-1000(-9.23%)/CS-200(+6.90%)改按相同货物成交价格，TK-100(-5.00%)边界通过；②CIF→FOB扣运保费，分摊基数=核定CIF总额21,826.00、保费按发票CIF实付65.37；③协助费2,400.00按采购成本占比分摊；④样品/赠品/返修无成交价格分别按同型号FOB/计算价格/原进境价值核定且不参与分摊；⑤CNY=EUR×7.80；⑥行级舍入至分，尾差单列不调整单行。"])
autowidth(ws3, [140]); wrap_all(ws3)
wb.save(os.path.join(DEL, "关联调拨出口申报价值核定表.xlsx"))
print("saved attachments x5 + deliverable")
