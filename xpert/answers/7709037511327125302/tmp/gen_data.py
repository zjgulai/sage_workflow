#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037511327125302 关务与贸易合规工作流/计算跨境申报价值
场景：棉朵BloomBaby 2025-11 双11→黑五前置备货美线空运一票
（上海浦东机场 PVG→芝加哥 ORD，CIP Chicago 术语，紧急补货空运）。

附件01 出口发货清单（15计费行+2样品行+1赠品行，牌价/数量/成本/毛重/体积）
附件02 商业发票要素（牌价合计→双11整单折扣→CIP净额；Q3返利说明）
附件03 国际运费与保险费凭证（AWB计费重×协议运价；保费=发票净额×0.22%）
附件04 申报价值计算规则与参数（V-01~V-10、汇率7.10、协助费9,600）
附件05 折扣返利与协助费用凭证（折扣审批、Q3返利结算、协助费凭证）
deliverables/出口申报价值核定表_美线空运.xlsx（明细+汇总核对+口径说明）
tmp/stats.json（关键数字自洽证据）

口径（附件04规则）：
申报价值(FOB)=行成交货值(牌价-折扣分摊)-空运费分摊(按计费重)-保费分摊(按成交货值)+协助费分摊(按采购成本)；
免费行按同型号FOB单价估价，不参与分摊；Q3事后返利不扣减；USD/CNY=7.10。
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))   # answers/<tid>
OUT = f"{BASE}/attachments"
DEL = f"{BASE}/deliverables"
TMP = f"{BASE}/tmp"
os.makedirs(OUT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

bold = Font(bold=True)
hdr_fill = PatternFill("solid", fgColor="D9E1F2")
wrap = Alignment(wrap_text=True, vertical="top")

def style_header(ws, row=1):
    for c in ws[row]:
        c.font = bold; c.fill = hdr_fill; c.alignment = wrap

def finish(ws, widths=None):
    for row in ws.iter_rows():
        for c in row:
            c.alignment = wrap
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

# ============================================================
# 发货明细（计费行15 + 免费行3：样品×2、赠品×1）
# (sku, name, hs8, qty, cost, gw_kg, vol_m3, list_unit, free)
# ============================================================
LINES = [
    ("SW-01",     "防惊跳睡袋",        "9404.30.00", 240, 6.80, 0.55, 0.004, 10.50, None),
    ("CM-Winter", "加厚连体睡衣NB",     "6111.20.00", 260, 7.20, 0.42, 0.003, 11.20, None),
    ("PT-03",     "恒温水壶1.5L",      "8516.79.90",  80, 8.40, 1.35, 0.012, 13.00, None),
    ("NP-01",     "婴儿床围护栏",       "6307.90.90",  60, 9.80, 1.80, 0.015, 15.20, None),
    ("MB-300",    "新生儿提篮",        "9401.80.90",  20, 22.00, 3.20, 0.060, 34.50, None),
    ("HT-01",     "婴儿背带",          "6307.90.90",  90, 9.50, 0.90, 0.008, 14.80, None),
    ("CM-90",     "护脊婴儿床垫90×190", "9404.21.90",   6, 38.00, 8.50, 0.035, 59.00, None),
    ("TK-100",    "早教积木100pcs",    "9503.00.40", 150, 6.50, 1.20, 0.010, 10.20, None),
    ("FW-80",     "婴儿湿巾80抽",      "3401.19.90", 600, 1.10, 0.55, 0.002, 1.80,  None),
    ("NB-DB02",   "纸尿裤夜用NB+",     "9619.00.11", 480, 3.80, 0.09, 0.005, 5.90,  None),
    ("CM-50",     "护臀膏50ml",        "3304.99.00", 500, 1.60, 0.07, 0.001, 2.50,  None),
    ("BS-300",    "二类婴儿洗发沐浴",   "3401.30.00", 360, 2.20, 0.35, 0.002, 3.40,  None),
    ("BS-4P",     "婴儿床品四件套",     "6302.21.90",  80, 11.00, 1.60, 0.020, 17.20, None),
    ("SC-250",    "吸管杯250ml",       "3924.10.00", 240, 3.20, 0.25, 0.002, 4.95,  None),
    ("BF-250",    "防胀气奶瓶250ml",    "3924.10.00", 300, 2.80, 0.20, 0.001, 4.35,  None),
    # 免费行：样品（新色/展会）与黑五满赠赠品，按同型号FOB单价估价
    ("SW-01",     "防惊跳睡袋",        "9404.30.00",   8, 6.80, 0.55, 0.004, 10.50, "样品"),
    ("TK-100",    "早教积木100pcs",    "9503.00.40",   6, 6.50, 1.20, 0.010, 10.20, "样品"),
    ("FW-80",     "婴儿湿巾80抽",      "3401.19.90",  60, 1.10, 0.55, 0.002, 1.80,  "赠品"),
]

DISCOUNT = 861.50        # 双11大促整单折扣 USD（发票独立行扣减，约牌价4%）
RATE_KG = 2.20           # 协议运价 USD/kg（计费重）
INS_RATE = 0.0022        # 保险费率 0.22%×发票净额
ASSIST = 9650.00         # 协助费用 USD（买方免费提供包装版辊/标签设计，本批全额计入）
REBATE = 2350.00         # Q3采购返利 USD（事后返利，单独结算，不得扣减申报价值）
FX = 7.10                # USD/CNY
VW_RATE = 167            # 体积重换算 1m³=167kg（IATA 1:6000）

# ============================================================
# 计算申报价值（V-01~V-10）
# ============================================================
def compute():
    billable = [l for l in LINES if l[8] is None]
    free = [l for l in LINES if l[8] is not None]

    list_total = round(sum(l[3]*l[7] for l in billable), 2)          # 牌价合计 L
    net_inv = round(list_total - DISCOUNT, 2)                        # 发票净额 N（CIP）
    ins = round(net_inv * INS_RATE, 2)                               # 保费 I

    # 行计费重：qty × max(单件毛重, 单件体积×167)
    cw = {id(l): round(l[3] * max(l[5], round(l[6]*VW_RATE, 3)), 2) for l in billable}
    W = round(sum(cw.values()), 2)                                   # 总计费重
    freight = round(W * RATE_KG, 2)                                  # 空运费 F=W×2.20

    cost_total = round(sum(l[3]*l[4] for l in billable), 2)          # 采购成本合计 C

    rows = []
    for l in LINES:
        sku, name, hs8, qty, cost, gw, vol, list_unit, freeflag = l
        list_val = round(qty*list_unit, 2)
        vw = round(vol*VW_RATE, 3)
        cw_unit = max(gw, vw)
        if freeflag is None:
            d_share = round(DISCOUNT * list_val/list_total, 2)       # 折扣分摊（按牌价占比）
            t_val = round(list_val - d_share, 2)                     # 行成交货值
            f_share = round(freight * cw[id(l)]/W, 2)                # 运费分摊（按计费重占比）
            i_share = round(ins * t_val/net_inv, 2)                  # 保费分摊（按成交货值占比）
            fob_val = round(t_val - f_share - i_share, 2)            # FOB申报价
            assist = round(ASSIST * (qty*cost)/cost_total, 2)        # 协助费分摊（按采购成本占比）
            decl_usd = round(fob_val + assist, 2)
            note = "计费商品"
        else:
            base = next(r for r in rows if r["sku"] == sku and r["free"] is None)
            fob_unit = base["fob_val"]/base["qty"]
            d_share = f_share = i_share = assist = 0.0
            t_val = 0.0
            fob_val = round(fob_unit*qty, 2)
            decl_usd = fob_val
            note = f"{freeflag}(免收费)；按同型号FOB申报单价估价"
        rows.append(dict(sku=sku, name=name, hs8=hs8, qty=qty, cost=cost,
                         gw=gw, vol=vol, vw=vw, cw_unit=cw_unit,
                         cw=round(qty*cw_unit, 2),
                         list_unit=list_unit, list_val=list_val, free=freeflag,
                         d_share=d_share, t_val=t_val,
                         f_share=f_share, i_share=i_share, fob_val=fob_val,
                         cost_val=round(qty*cost, 2), assist=assist,
                         decl_usd=decl_usd, note=note))
    bill = [r for r in rows if r["free"] is None]
    freerows = [r for r in rows if r["free"] is not None]

    d_sum = round(sum(r["d_share"] for r in bill), 2)
    t_sum = round(sum(r["t_val"] for r in bill), 2)
    f_sum = round(sum(r["f_share"] for r in bill), 2)
    i_sum = round(sum(r["i_share"] for r in bill), 2)
    fob_sum = round(sum(r["fob_val"] for r in bill), 2)
    fob_th = round(net_inv - freight - ins, 2)                       # 理论FOB小计
    assist_sum = round(sum(r["assist"] for r in bill), 2)
    decl_bill = round(sum(r["decl_usd"] for r in bill), 2)
    decl_smp = round(sum(r["decl_usd"] for r in freerows), 2)
    decl_total = round(decl_bill + decl_smp, 2)
    decl_cny = round(decl_total * FX, 2)
    return dict(rows=rows, list_total=list_total, discount=DISCOUNT,
                net_inv=net_inv, ins=ins, freight=freight, W=W,
                cost_total=cost_total, assist_total=ASSIST, rebate=REBATE,
                d_sum=d_sum, t_sum=t_sum, f_sum=f_sum, i_sum=i_sum,
                fob_sum=fob_sum, fob_th=fob_th, assist_sum=assist_sum,
                decl_bill=decl_bill, decl_free=decl_smp,
                decl_total=decl_total, decl_cny=decl_cny, fx=FX,
                d_diff=round(DISCOUNT-d_sum, 4), t_diff=round(net_inv-t_sum, 4),
                f_diff=round(freight-f_sum, 4), i_diff=round(ins-i_sum, 4),
                fob_diff=round(fob_sum-fob_th, 4),
                a_diff=round(ASSIST-assist_sum, 4))

D = compute()
json.dump(D, open(f"{TMP}/stats.json", "w"), ensure_ascii=False, indent=1, default=str)

bill = [r for r in D["rows"] if r["free"] is None]
freerows = [r for r in D["rows"] if r["free"] is not None]

print("L(牌价合计)", D["list_total"], "D(折扣)", D["discount"], "N(净额)", D["net_inv"])
print("W(计费重)", D["W"], "F(运费)", D["freight"], "I(保费)", D["ins"])
print("d_sum", D["d_sum"], "t_sum", D["t_sum"], "f_sum", D["f_sum"], "i_sum", D["i_sum"])
print("fob_th", D["fob_th"], "fob_sum", D["fob_sum"], "diff", D["fob_diff"])
print("C(成本)", D["cost_total"], "A", D["assist_total"], "a_sum", D["assist_sum"])
print("decl_bill", D["decl_bill"], "decl_free", D["decl_free"],
      "decl_total", D["decl_total"], "cny", D["decl_cny"])
print("qty bill/free/total", sum(r["qty"] for r in bill),
      sum(r["qty"] for r in freerows), sum(r["qty"] for r in D["rows"]))
for r in D["rows"]:
    print(f"{r['sku']:10s} {(r['free'] or '计')[:2]} qty{r['qty']:>4} "
          f"lv{r['list_val']:>8} d{r['d_share']:>6} t{r['t_val']:>8} cw{r['cw']:>8} "
          f"f{r['f_share']:>7} i{r['i_share']:>6} fob{r['fob_val']:>8} "
          f"a{r['assist']:>7} decl{r['decl_usd']:>9}")

# ============================================================
# 附件01 出口发货清单
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "发货明细"
ws["A1"] = ("棉朵BloomBaby · 出口发货清单（报关单号预留：EX20251108-021，"
            "2025-11双11→黑五前置备货美线空运，上海浦东PVG→芝加哥ORD，CIP Chicago）")
ws.merge_cells("A1:N1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 24
ws.append([])
hdr = ["行号", "SKU编码", "商品名称", "HS编码(8位)", "数量(件)", "采购成本(USD/件)",
       "单件毛重(kg)", "单件体积(m³)", "单件体积重(kg)", "行计费重(kg)", "牌价单价(USD)",
       "牌价货值(USD)", "计费标记", "备注"]
ws.append(hdr); style_header(ws, 3)
for i, r in enumerate(D["rows"], 1):
    ws.append([i, r["sku"], r["name"], r["hs8"], r["qty"], r["cost"], r["gw"], r["vol"],
               r["vw"], r["cw"], r["list_unit"], r["list_val"],
               "计费" if r["free"] is None else f"{r['free']}(免收费)", r["note"]])
ws.append([])
ws.append(["合计", "—", "—", "—", sum(r["qty"] for r in D["rows"]), "—", "—", "—", "—",
           D["W"], "—", D["list_total"], f"计费{len(bill)}行/免费{len(freerows)}行",
           "计费行牌价货值/计费重合计；免费行不产生应收且不计入AWB计费重"])
finish(ws, [6, 11, 18, 13, 9, 14, 12, 12, 13, 12, 12, 13, 14, 42])

ws2 = wb.create_sheet("货件与运输信息")
ws2.append(["项目", "内容", "说明"])
style_header(ws2, 1)
for r in [
    ["运输方式", "航空运输（客机腹舱+货机混载）", "上海浦东PVG→芝加哥ORD，黑五前置紧急补货"],
    ["贸易术语", "CIP Chicago（Incoterms 2020）", "运费与保险费由卖方承担，已计入发票单价口径"],
    ["目的地", "Amazon FBA US（ORD/MDW2仓）", "入仓单号FBA18Q7T2K9X（示例）"],
    ["报关口岸", "上海浦东机场海关", "一般贸易出口，空运口岸"],
    ["申报币制", "USD（申报单同步列CNY）", "USD/CNY中间价7.10（2025-10均值，附件04参数表）"],
    ["发票号", "BB-INV-2025-1106", "详见附件02，含双11整单折扣行"],
    ["计费重说明", "行计费重=数量×max(单件毛重,单件体积×167kg/m³)",
     "承运人AWB按计费商品行计费重计费；免费行（样品/赠品）随票样品箱同行，不计入AWB计费重，不参与分摊"],
    ["包装", "112个纸箱+1个样品/赠品箱", "总毛重约1,486kg，总计费重见明细列与AWB"],
]:
    ws2.append(r)
finish(ws2, [16, 44, 52])
wb.save(f"{OUT}/附件01_出口发货清单.xlsx")

# ============================================================
# 附件02 商业发票要素
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "商业发票"
ws["A1"] = "COMMERCIAL INVOICE / 商业发票"
ws.merge_cells("A1:D1"); ws["A1"].font = Font(bold=True, size=12)
ws.append([])
inv = [
    ["发票号 Invoice No.", "BB-INV-2025-1106"],
    ["发票日期 Date", "2025-11-06"],
    ["卖方 Seller", "棉朵BloomBaby（杭州）供应链有限公司 / BloomBaby (Hangzhou) Supply Chain Co., Ltd."],
    ["买方 Buyer", "棉朵BloomBaby US LLC（Amazon FBA入仓收货人）"],
    ["贸易术语 Terms", "CIP Chicago（Incoterms 2020）"],
    ["原产国 Country of Origin", "中国 China"],
    ["币制 Currency", "USD"],
    ["付款条件 Payment", "T/T 30%预付70%见航空运单副本"],
]
for r in inv: ws.append(r)
ws.append([])
ws.append(["计费商品牌价货值合计(USD)", D["list_total"], "15个计费行，牌价口径（双11大促前价）"])
ws.append(["双11大促整单折扣(USD)", -D["discount"],
           "发票独立折扣行：整单让渡USD861.50（约合牌价4%），审批凭证见附件05；按V-03/V-06准予扣减并须分摊至行级"])
ws.append(["发票净额 CIP Chicago(USD)", D["net_inv"], "牌价合计-整单折扣；免费行（样品/赠品）不计入应收"])
ws.append(["免费行说明", "样品SW-01×8、TK-100×6，赠品FW-80×60，随票免费，不产生应收，按V-07估价申报", "详见附件01计费标记"])
ws.append(["协助费用说明", "买方免费提供包装版辊/吊牌标签设计费USD9,650.00，本批一次计入申报价值", "凭证见附件05，分摊规则V-05"])
ws.append(["返利说明", "Q3采购返利USD2,350.00已于2025-10单独结算入账，与本票货物无关", "按V-06事后返利不得扣减本票申报价值"])
finish(ws, [36, 62, 56])
wb.save(f"{OUT}/附件02_商业发票要素.xlsx")

# ============================================================
# 附件03 国际运费与保险费凭证
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "运费保险凭证"
ws["A1"] = "棉朵BloomBaby · 国际运费与保险费凭证（报关单号预留：EX20251108-021）"
ws.merge_cells("A1:D1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 24
ws.append([])
ws.append(["凭证类型", "单号/保单号", "金额(USD)", "计费口径与说明"])
style_header(ws, 3)
ws.append(["国际航空运费", "AWB 999-5842 7716", D["freight"],
           f"PVG→ORD，计费商品行计费重{D['W']:,.2f}kg×协议运价USD2.20/kg={D['freight']:,.2f}；"
           "计费重=Σ各计费行数量×max(单件毛重,单件体积×167kg/m³)；免费行随票样品箱同行不计入AWB计费重；CIP下运费由卖方承担"])
ws.append(["航空货运保险费", "POL-2025-91107", D["ins"],
           f"按发票净额0.22%计收：{D['net_inv']:,.2f}×0.22%={D['ins']:.2f} USD；承保险别：航空运输一切险(AIR ALL RISKS)"])
ws.append([])
ws.append(["合计", "—", round(D["freight"]+D["ins"], 2),
           "运费+保险费合计，按V-04分别以计费重占比/成交货值占比分摊至各计费商品行"])
ws.append([])
ws.append(["口径说明",
           "①CIP术语下运费与保险费已含在发票净额口径内，核定FOB申报价值时须扣除（V-02）；"
           "②空运费按各行计费重占总计费重比例分摊（泡货按体积重），保险费按各行成交货值占发票净额比例分摊（V-04）；"
           "③免费行不参与分摊，按同型号FOB单价估价（V-07）。"])
finish(ws, [16, 20, 12, 90])
wb.save(f"{OUT}/附件03_国际运费与保险费凭证.xlsx")

# ============================================================
# 附件04 申报价值计算规则与参数
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "申报价值规则"
ws["A1"] = "棉朵BloomBaby · 出口申报价值计算规则与参数（V-01~V-10，2025-11空运版）"
ws.merge_cells("A1:B1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 24
ws.append([])
ws.append(["规则编号", "规则内容"])
style_header(ws, 3)
rules = [
    ["V-01", "申报价值口径：出口报关申报价值=完税价格，按FOB口径核定（不含国际运费与保险费），以成交价格法为基础。"],
    ["V-02", "术语调整：贸易术语为CIP/CIF/CFR的，申报价值=发票成交货值-国际运费分摊-保险费分摊；术语为FOB/FCA的直接采用发票价。"],
    ["V-03", "折扣分摊：发票列示整单折扣的，成交价格=牌价货值-折扣分摊；折扣按各行牌价货值占牌价总额的比例分摊至行级，行成交货值=牌价货值-折扣分摊。"],
    ["V-04", "运保费分摊：国际运费按各计费行计费重（数量×max(单件毛重,单件体积×167kg/m³)）占总计费重比例分摊；保险费按各行成交货值占发票净额比例分摊；免费行不参与分摊。"],
    ["V-05", "协助费用：买方免费或减价提供的包装版辊、模具、标签设计等协助费用计入申报价值；一次计入的按本批全额，在计费商品行间按各行采购成本（成本单价×数量）占比分摊；免费行不参与。"],
    ["V-06", "折扣与返利：发票明示的成交折扣准予扣减（按V-03分摊至行级）；事后返利、年度/季度采购返利、业绩返点与本次交易无关，不得扣减本票申报价值。"],
    ["V-07", "免费行估价：随附免费样品、赠品、促销品按同型号计费商品的FOB申报单价估价计入申报价值；数量计入件数但不产生应收款，不参与折扣、运保费与协助费分摊。"],
    ["V-08", "币制换算：申报单币制为USD；报关单需同时填报人民币金额时按中国人民银行中间价USD/CNY=7.10（2025-10均值）换算，见参数表。"],
    ["V-09", "舍入规则：USD金额保留2位小数（分摊结果四舍五入到分）；行级分摊舍入产生的尾差计入汇总表「舍入尾差」行，不调整单行金额；CNY=USD申报价值×7.10保留2位。"],
    ["V-10", "留痕要求：申报价值核定表须列示每行牌价货值、折扣分摊、成交货值、运费分摊、保险分摊、FOB申报价、协助费分摊、申报价值USD与CNY，可由发票、运保费凭证、协助费凭证独立复算。"],
]
for r in rules: ws.append(r)
ws.append([])
ws2 = wb.create_sheet("参数表")
ws2.append(["参数", "取值", "依据/说明"])
style_header(ws2, 1)
for r in [
    ["汇率 USD/CNY", "7.10", "中国人民银行中间价，2025-10均值（BRAND_BIBLE汇率锚点）"],
    ["体积重换算率", "1m³=167kg", "IATA 1:6000，承运人AWB计费口径（附件03）"],
    ["协议运价", "USD 2.20/kg（计费重）", "2025-11黑五舱位协议价，AWB 999-5842 7716"],
    ["保险费率", "0.22%×发票净额", "保单POL-2025-91107计收口径"],
    ["双11整单折扣", "USD 861.50", "发票独立折扣行，审批单DM-2025-1106见附件05"],
    ["协助费总额（本批）", "USD 9,650.00", "包装版辊+吊牌标签设计费，本批一次计入，V-05"],
    ["协助费分摊基数", f"计费行采购成本合计 USD {D['cost_total']:,.2f}", "成本单价×数量，免费行不参与"],
    ["运费分摊基数", f"总计费重 {D['W']:,.2f} kg", "仅计费商品行，免费行不参与"],
    ["保费分摊基数", f"发票净额 USD {D['net_inv']:,.2f}", "仅计费商品行成交货值，免费行不参与"],
    ["Q3采购返利", "USD 2,350.00", "2025-10已结算，与本票无关，不扣减（V-06）"],
    ["本批次发票号", "BB-INV-2025-1106", "附件02"],
    ["报关单预留号", "EX20251108-021", "上海浦东机场海关一般贸易出口"],
]:
    ws2.append(r)
finish(ws2, [22, 30, 64])
finish(ws, [12, 120])
wb.save(f"{OUT}/附件04_申报价值计算规则与参数.xlsx")

# ============================================================
# 附件05 折扣返利与协助费用凭证
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "凭证登记"
ws["A1"] = "棉朵BloomBaby · 折扣返利与协助费用凭证（关联发票BB-INV-2025-1106）"
ws.merge_cells("A1:E1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 24
ws.append([])
ws.append(["凭证编号", "类型", "金额(USD)", "结算/归属期间", "申报价值处理口径"])
style_header(ws, 3)
for r in [
    ["DM-2025-1106", "双11大促整单折扣审批单", -D["discount"], "本票BB-INV-2025-1106",
     "发票明示成交折扣，准予扣减并按V-03按牌价货值占比分摊至行级"],
    ["RB-2025-Q3-012", "Q3采购返利结算单", -REBATE, "2025-Q3（2025-10已单独结算入账）",
     "事后采购返利，与本次交易无关；按V-06不得扣减本票申报价值"],
    ["AS-2025-0918", "协助费用凭证（包装版辊+吊牌标签设计）", ASSIST, "2025-09服务交付，本票货物专用",
     "买方免费提供的协助费用，按V-05全额计入并随计费行采购成本占比分摊"],
]:
    ws.append(r)
ws.append([])
ws.append(["说明", "折扣DM-2025-1106与返利RB-2025-Q3-012均为买方侧价格调整凭证：前者在本票发票内明示，后者为历史期间返利。两者税务/海关处理不同，详见附件04 V-06。"])
finish(ws, [16, 34, 12, 34, 62])
wb.save(f"{OUT}/附件05_折扣返利与协助费用凭证.xlsx")

# ============================================================
# deliverable 申报价值核定表
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "申报价值核定明细"
ws["A1"] = "棉朵BloomBaby · 出口申报价值核定表（报关单EX20251108-021 / 发票BB-INV-2025-1106 / 美线空运PVG→ORD）"
ws.merge_cells("A1:Q1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height = 24
ws.append(["报告日期", "2025-11-07", "规则依据", "V-01~V-10（附件04）", "汇率", "USD/CNY=7.10"])
ws.append([])
hdr = ["行号", "SKU编码", "商品名称", "HS编码", "数量", "计费标记", "牌价单价",
       "牌价货值(USD)", "折扣分摊(USD)", "成交货值(USD)", "计费重(kg)",
       "运费分摊(USD)", "保险分摊(USD)", "FOB申报价(USD)", "协助费分摊(USD)",
       "申报价值(USD)", "申报价值(CNY)"]
ws.append(hdr); style_header(ws, 4)
for i, r in enumerate(D["rows"], 1):
    ws.append([i, r["sku"], r["name"], r["hs8"], r["qty"],
               "计费" if r["free"] is None else r["free"],
               r["list_unit"] if r["free"] is None else "—",
               r["list_val"] if r["free"] is None else "—",
               r["d_share"] if r["free"] is None else "—",
               r["t_val"] if r["free"] is None else "—",
               r["cw"] if r["free"] is None else "—",
               r["f_share"], r["i_share"], r["fob_val"], r["assist"],
               r["decl_usd"], round(r["decl_usd"]*FX, 2)])
ws.append([])
ws.append(["汇总", "—", "—", "—", "—", "—", "—", D["list_total"], D["d_sum"],
           D["t_sum"], D["W"], D["f_sum"], D["i_sum"], D["fob_th"], D["assist_sum"],
           D["decl_bill"], round(D["decl_bill"]*FX, 2)])
ws.append(["免费行估值", "—", "—", "—", "—", "—", "—", "—", "—", "—", "—",
           "0.00", "0.00", "—", "0.00", D["decl_free"], round(D["decl_free"]*FX, 2)])
ws.append(["申报价值合计", "—", "—", "—", "—", "—", "—", "—", "—", "—", "—",
           "—", "—", "—", "—", D["decl_total"], D["decl_cny"]])
ws.append([])
ws.append(["口径说明",
           f"①申报价值=FOB申报价+协助费分摊（计费行）；免费行仅FOB估值；"
           f"②行成交货值=牌价货值-折扣分摊（{D['discount']:.2f}按牌价占比分摊）；"
           f"③运费{D['freight']:.2f}按行计费重/{D['W']:,.2f}kg占比分摊，保费{D['ins']:.2f}按行成交货值/{D['net_inv']:,.2f}占比分摊；"
           f"④协助费{D['assist_total']:.2f}按行采购成本/{D['cost_total']:,.2f}占比分摊；⑤CNY=USD×7.10；"
           "⑥行级分摊四舍五入至分，行级合计与理论值差异为舍入尾差（见汇总核对表）。"])
finish(ws, [6, 11, 18, 13, 8, 10, 11, 13, 12, 13, 11, 12, 12, 13, 13, 13, 13])

ws2 = wb.create_sheet("汇总核对")
ws2.append(["项目", "数值", "计算口径", "备注"])
style_header(ws2, 1)
for r in [
    ["计费行牌价货值合计(USD)", D["list_total"], "Σ计费行数量×牌价单价", "15个计费商品行"],
    ["双11整单折扣(USD)", -D["discount"], "发票独立折扣行", f"行级分摊合计{D['d_sum']}，尾差{D['d_diff']:+.2f}"],
    ["发票净额CIP(USD)", D["net_inv"], f"{D['list_total']:,.2f}-{D['discount']:,.2f}", f"行级成交货值合计{D['t_sum']}，尾差{D['t_diff']:+.2f}"],
    ["国际空运费(USD)", D["freight"], f"AWB 999-5842 7716：{D['W']:,.2f}kg×2.20", "按计费重占比分摊"],
    ["航空保险费(USD)", D["ins"], f"{D['net_inv']:,.2f}×0.22%，保单POL-2025-91107", "按成交货值占比分摊"],
    ["运保费合计(USD)", round(D["freight"]+D["ins"], 2), f"{D['freight']:,.2f}+{D['ins']:,.2f}", "—"],
    ["FOB申报价值小计(理论)", D["fob_th"], f"{D['net_inv']:,.2f}-{D['freight']:,.2f}-{D['ins']:,.2f}", "未舍入"],
    ["FOB申报价值小计(行级)", D["fob_sum"], "Σ各行FOB申报价", f"舍入尾差{D['fob_diff']:+.2f} USD"],
    ["协助费用(USD)", D["assist_total"], "9,650.00按采购成本占比分摊", f"行级合计{D['assist_sum']}，尾差{D['a_diff']:+.2f}"],
    ["计费商品申报价值(USD)", D["decl_bill"], "FOB小计+协助费", "—"],
    ["免费行申报估值(USD)", D["decl_free"], "SW-01×8+TK-100×6+FW-80×60按同型号FOB单价", "不参与折扣/运保费/协助费分摊"],
    ["Q3采购返利(USD)", -D["rebate"], "RB-2025-Q3-012已单独结算", "与本票无关，不扣减（V-06）"],
    ["申报价值合计(USD)", D["decl_total"], "计费+免费行", "—"],
    ["申报价值合计(CNY)", D["decl_cny"], "USD合计×7.10", "报关单人民币列"],
    ["计费商品件数", sum(r["qty"] for r in bill), "—", f"免费行{sum(r['qty'] for r in freerows)}件另计"],
    ["免费行件数", sum(r["qty"] for r in freerows), "—", "样品14件+赠品60件"],
    ["总件数", sum(r["qty"] for r in D["rows"]), "—", f"{sum(r['qty'] for r in bill):,}+{sum(r['qty'] for r in freerows)}"],
]:
    ws2.append(r)
finish(ws2, [30, 16, 50, 40])

ws3 = wb.create_sheet("规则与口径说明")
ws3.append(["本表按附件04规则V-01~V-10核定；关键口径：FOB成交价格口径、整单折扣行级分摊、运费按计费重/保费按成交货值双基数分摊、协助费按采购成本占比、免费行按同型号FOB估价、Q3返利不扣减、USD/CNY=7.10、行级舍入至分尾差单列。"])
finish(ws3, [120])
wb.save(f"{DEL}/出口申报价值核定表_美线空运.xlsx")
print("saved 5 attachments + deliverable + stats.json")
