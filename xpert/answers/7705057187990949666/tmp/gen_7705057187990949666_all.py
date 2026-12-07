# -*- coding: utf-8 -*-
"""题 7705057187990949666 关务与贸易合规/计算跨境申报价值
生成 4 份附件 xlsx + deliverable xlsx + tmp/declared_value_derived.json
场景：棉朵BloomBaby 2025-11 双11 FBA US 补货拼箱LCL海运（杭州→洛杉矶），
贸易术语CIF Los Angeles，需按V-01~V-10规则核定出口报关申报价值（FOB口径）。
口径：申报价值 = CIF货值 - 运费分摊 - 保险分摊 + 协助费用分摊；
样品行按同型号FOB单价估价，不参与运保费/协助费分摊；USD/CNY=7.10。
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057187990949666"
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
# 发货明细（计费行16 + 样品行2）
# 字段: sku, name, hs8, qty, cost, vol, cif_unit, sample_flag
# ============================================================
LINES = [
    ("NB-DB01","纸尿裤日用NB","9619.00.11",480,3.20,0.004,4.85,False),
    ("NB-DB02","纸尿裤夜用NB+","9619.00.11",360,3.80,0.005,5.65,False),
    ("FW-80","婴儿湿巾80抽","3401.19.90",600,1.10,0.002,1.75,False),
    ("BF-150","防胀气奶瓶150ml","3924.10.00",300,2.40,0.001,3.60,False),
    ("BF-250","防胀气奶瓶250ml","3924.10.00",240,2.80,0.001,4.20,False),
    ("SC-250","吸管杯250ml","3924.10.00",200,3.20,0.002,4.80,False),
    ("BS-4P","婴儿床品四件套","6302.21.90",120,11.00,0.020,16.50,False),
    ("CM-90","护脊婴儿床垫90×190","9404.21.90",15,38.00,0.250,57.00,False),
    ("MP-60","隔尿垫防水床笠","6307.90.90",240,2.80,0.006,4.20,False),
    ("BS-300","二类婴儿洗发沐浴","3401.30.00",300,2.20,0.002,3.30,False),
    ("CM-50","护臀膏50ml","3304.99.00",400,1.60,0.001,2.40,False),
    ("TK-100","早教积木100pcs","9503.00.40",150,6.50,0.010,9.80,False),
    ("HT-01","婴儿背带","6307.90.90",90,9.50,0.008,14.25,False),
    ("PT-03","恒温水壶1.5L","8516.79.90",100,8.40,0.010,12.60,False),
    ("BB-1000","轻便婴儿车","8715.00.00",10,86.00,0.420,129.00,False),
    ("CS-200","提篮式安全座椅","9401.80.90",15,58.00,0.280,87.00,False),
    # 样品行：同型号FOB估价，不计费
    ("BF-150","防胀气奶瓶150ml","3924.10.00",10,2.40,0.001,3.60,True),
    ("TK-100","早教积木100pcs","9503.00.40",5,6.50,0.010,9.80,True),
]

FREIGHT = 1240.00      # 国际运费 USD（LCL拼箱）
INS_RATE = 0.003       # 保险费率 0.3%×CIF
ASSIST_TOTAL = 18000.00  # 模具协助费总额
ASSIST_SHARE = 1/3     # 本批次分摊比例
ASSIST_BATCH = round(ASSIST_TOTAL * ASSIST_SHARE, 2)  # 6000.00
FX = 7.10              # USD/CNY

# ============================================================
# 计算申报价值（V-01~V-10）
# ============================================================
def compute():
    billable = [l for l in LINES if not l[7]]
    samples  = [l for l in LINES if l[7]]
    total_cif = round(sum(l[3]*l[6] for l in billable), 2)
    ins = round(total_cif * INS_RATE, 2)
    fd = round(FREIGHT + ins, 2)
    net = round(total_cif - fd, 2)              # FOB小计（未舍入行级）
    k = net / total_cif                          # FOB系数
    cost_total = round(sum(l[3]*l[4] for l in billable), 2)
    rows = []
    for l in LINES:
        sku,name,hs8,qty,cost,vol,cif_unit,smp = l
        cif_val = round(qty*cif_unit, 2)
        if not smp:
            f_share = round(FREIGHT * cif_val/total_cif, 2)
            i_share = round(ins * cif_val/total_cif, 2)
            # FOB申报价：CIF - 运费分摊 - 保险分摊（行级保留2位）
            fob_val = round(cif_val - f_share - i_share, 2)
            assist = round(ASSIST_BATCH * (qty*cost)/cost_total, 2)
            decl_usd = round(fob_val + assist, 2)
            note = "计费商品"
        else:
            # 样品：按同型号FOB单价估价 = 该SKU计费行FOB单价 × 样品数量
            base = next(r for r in rows if r["sku"]==sku and not r["sample"])
            fob_unit = base["fob_val"]/base["qty"]   # 计费行FOB单价（行级均值）
            fob_val = round(fob_unit*qty, 2)
            f_share = i_share = assist = 0.0
            decl_usd = fob_val
            note = "样品(免收费)；按同型号FOB单价估价"
        rows.append(dict(sku=sku,name=name,hs8=hs8,qty=qty,cost=cost,vol=vol,
                         cif_unit=cif_unit,cif_val=cif_val,sample=smp,
                         f_share=f_share,i_share=i_share,fob_val=fob_val,
                         cost_val=round(qty*cost,2),assist=assist,
                         decl_usd=decl_usd,note=note))
    # 汇总
    bill = [r for r in rows if not r["sample"]]
    smp  = [r for r in rows if r["sample"]]
    fob_sum  = round(sum(r["fob_val"] for r in bill), 2)
    fob_th   = round(net, 2)                        # 理论FOB小计
    assist_sum = round(sum(r["assist"] for r in bill), 2)
    decl_bill = round(sum(r["decl_usd"] for r in bill), 2)
    decl_smp  = round(sum(r["decl_usd"] for r in smp), 2)
    decl_total = round(decl_bill + decl_smp, 2)
    decl_cny  = round(decl_total * FX, 2)
    return dict(rows=rows,total_cif=total_cif,ins=ins,freight=FREIGHT,fd=fd,
                net=net,k=k,cost_total=cost_total,assist_batch=ASSIST_BATCH,
                fob_sum=fob_sum,fob_th=fob_th,assist_sum=assist_sum,
                decl_bill=decl_bill,decl_smp=decl_smp,decl_total=decl_total,
                decl_cny=decl_cny,fx=FX)

D = compute()
json.dump(D, open(f"{TMP}/declared_value_derived.json","w"), ensure_ascii=False, indent=1, default=str)

print("total_cif", D["total_cif"], "ins", D["ins"], "fd", D["fd"], "net", D["net"], "k", round(D["k"],6))
print("fob_sum(行级)", D["fob_sum"], "fob_th", D["fob_th"], "diff", round(D["fob_sum"]-D["fob_th"],4))
print("assist_sum", D["assist_sum"], "decl_bill", D["decl_bill"], "decl_smp", D["decl_smp"], "decl_total", D["decl_total"], "cny", D["decl_cny"])
for r in D["rows"]:
    print(f"{r['sku']:9s} {'S' if r['sample'] else ' '} qty{r['qty']:>4} cif{r['cif_val']:>9} fsh{r['f_share']:>7} ish{r['i_share']:>6} fob{r['fob_val']:>9} ast{r['assist']:>7} decl{r['decl_usd']:>9}")

# ============================================================
# 附件01 出口发货清单
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "发货明细"
ws["A1"] = "棉朵BloomBaby · 出口发货清单（报关单号预留：EX20251103-007，2025-11双11 FBA US补货LCL拼箱，杭州→洛杉矶）"
ws.merge_cells("A1:K1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height=24
ws.append([])
hdr = ["行号","SKU编码","商品名称","HS编码(8位)","数量(件)","采购成本(USD/件)","单件体积(m³)","计费标记","CIF单价(USD)","CIF货值(USD)","备注"]
ws.append(hdr); style_header(ws, 3)
for i, r in enumerate(D["rows"], 1):
    ws.append([i, r["sku"], r["name"], r["hs8"], r["qty"], r["cost"], r["vol"],
               "计费" if not r["sample"] else "样品(免收费)", r["cif_unit"], r["cif_val"], r["note"]])
ws.append([])
bill = [r for r in D["rows"] if not r["sample"]]
smp  = [r for r in D["rows"] if r["sample"]]
ws.append(["合计","—","—","—",sum(r["qty"] for r in D["rows"]),"—","—",
           f"计费{len(bill)}行/样品{len(smp)}行","—",D["total_cif"],
           f"计费商品CIF总额；样品不计入发票应收"])
finish(ws, [6,10,18,13,9,14,11,13,12,13,40])
ws2 = wb.create_sheet("货柜与运输信息")
ws2.append(["项目","内容","说明"])
style_header(ws2, 1)
for r in [
    ["运输方式","海运LCL拼箱","杭州港→洛杉矶港，拼箱约26.1 CBM"],
    ["贸易术语","CIF Los Angeles","运费与保险费由卖方承担（CIF下计入发票价）"],
    ["目的地","Amazon FBA US（LAX仓）","入仓单号FBA15K2X9P4M（示例）"],
    ["报关口岸","杭州海关","一般贸易出口"],
    ["申报币制","USD（申报单同步列CNY）","USD/CNY中间价7.10（2025-10均值，附件04参数表）"],
    ["发票号","BB-INV-2025-1103","详见附件02"],
    ["装箱","18个纸箱+1个样品箱","总毛重约412kg，净重约386kg（以装箱单为准）"],
]:
    ws2.append(r)
finish(ws2, [16,34,40])
wb.save(f"{OUT}/附件01_出口发货清单.xlsx")

# ============================================================
# 附件02 商业发票要素
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "商业发票"
ws["A1"] = "COMMERCIAL INVOICE / 商业发票"
ws.merge_cells("A1:D1"); ws["A1"].font = Font(bold=True, size=12)
ws.append([])
inv = [
    ["发票号 Invoice No.", "BB-INV-2025-1103"],
    ["发票日期 Date", "2025-10-28"],
    ["卖方 Seller", "棉朵BloomBaby（杭州）供应链有限公司 / Dooya BloomBaby Supply Chain (Hangzhou) Co., Ltd."],
    ["买方 Buyer", "棉朵BloomBaby US LLC（Amazon FBA入仓收货人）"],
    ["贸易术语 Terms", "CIF Los Angeles（ Incoterms 2020 ）"],
    ["原产国 Country of Origin", "中国 China"],
    ["币制 Currency", "USD"],
    ["付款条件 Payment", "T/T 30%预付70%见提单副本"],
]
for r in inv: ws.append(r)
ws.append([])
ws.append(["计费商品CIF货值合计(USD)", D["total_cif"], "样品行不计入应收（见发货清单样品标记）"])
ws.append(["数量折扣说明","发票单价已为折后成交价：纸尿裤/湿巾类目Q4促销折扣2%已在单价内体现","V-06：折扣已在发票体现，无需另行调整"])
ws.append(["协助费用说明","模具协助费总额USD18,000.00，本批次按1/3分摊USD6,000.00计入申报价值","凭证见附件04，分摊规则V-04"])
finish(ws, [34,60,50])
wb.save(f"{OUT}/附件02_商业发票要素.xlsx")

# ============================================================
# 附件03 国际运费与保险费凭证
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "运费保险凭证"
ws["A1"] = "棉朵BloomBaby · 国际运费与保险费凭证（报关单号预留：EX20251103-007）"
ws.merge_cells("A1:D1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height=24
ws.append([])
ws.append(["凭证类型","单号/保单号","金额(USD)","计费口径与说明"])
style_header(ws, 3)
ws.append(["国际海运运费","FW-HA-2511-118","1,240.00",
           "LCL拼箱 杭州→洛杉矶，实装约26.1 CBM，约USD47.5/CBM；CIF术语下运费由卖方承担，计入发票CIF价"])
ws.append(["海运保险费","POL-2025-88341","62.58",
           f"按发票CIF货值0.3%计收：20,860.50×0.3%={62.58:.2f} USD；承保险别：一切险(ICC-A)"])
ws.append([])
ws.append(["合计","—",D["fd"],"运费+保险费合计USD1,302.58，按V-03以发票CIF货值为基数分摊至各计费商品行"])
ws.append([])
ws.append(["口径说明","①CIF术语下运费与保险费已含在发票单价内，申报价值核定时须扣除（V-02）；②运费保险合计按各计费行CIF货值占发票CIF总额比例分摊（V-03）；③样品行不参与分摊，按同型号FOB单价估价（V-05）。"])
finish(ws, [16,18,12,80])
wb.save(f"{OUT}/附件03_国际运费与保险费凭证.xlsx")

# ============================================================
# 附件04 申报价值计算规则与参数
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "申报价值规则"
ws["A1"] = "棉朵BloomBaby · 出口申报价值计算规则与参数（V-01~V-10，2025-11版）"
ws.merge_cells("A1:B1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height=24
ws.append([])
ws.append(["规则编号","规则内容"])
style_header(ws, 3)
rules = [
    ["V-01","申报价值口径：出口报关申报价值=完税价格，按FOB口径核定（不含国际运费与保险费）。"],
    ["V-02","术语调整：贸易术语为CIF/CFR的，申报价值=发票CIF货值-国际运费分摊-保险费分摊；术语为FOB的直接采用发票价。"],
    ["V-03","运保费分摊：国际运费与保险费合计按各计费商品行CIF货值占发票CIF总额的比例分摊；样品行不参与分摊。"],
    ["V-04","协助费用：协助费用（模具、研发、技术支持等）计入申报价值；分期分摊的按本批次分摊额（本批次=总额×分摊比例）计入；在计费商品行间按各行采购成本（成本单价×数量）占比分摊，样品行不参与。"],
    ["V-05","样品估价：随附免费样品按同型号计费商品的FOB申报单价估价计入申报价值；样品数量计入件数但不产生应收款，不参与运保费与协助费分摊。"],
    ["V-06","折扣处理：数量折扣、现金折扣须在发票价格中扣除；发票价已为折后成交价的视为已满足，无需另行调整；折扣未在发票体现的须加回计入申报价值。"],
    ["V-07","币制换算：申报单币制为USD；报关单需同时填报人民币金额时按中国人民银行中间价USD/CNY=7.10（2025-10均值）换算，见参数表。"],
    ["V-08","舍入规则：USD金额保留2位小数（分摊结果四舍五入到分）；行级分摊舍入产生的尾差计入汇总表「舍入尾差」行，不调整单行金额；CNY=USD申报价值×7.10保留2位。"],
    ["V-09","申报价值下限：申报价值不得低于实际成交价格口径；本批次无最低限价商品（母婴用品），但协助费用不得遗漏。"],
    ["V-10","留痕要求：申报价值核定表须列示每行CIF货值、运费分摊、保险分摊、FOB申报价、协助费分摊、申报价值USD与CNY，可由发票、运保费凭证、协助费凭证独立复算。"],
]
for r in rules: ws.append(r)
ws.append([])
ws2 = wb.create_sheet("参数表")
ws2.append(["参数","取值","依据/说明"])
style_header(ws2, 1)
for r in [
    ["汇率 USD/CNY","7.10","中国人民银行中间价，2025-10均值（BRAND_BIBLE汇率锚点）"],
    ["保险费率","0.3%×CIF货值","保单POL-2025-88341计收口径"],
    ["协助费总额","USD 18,000.00","模具开发费，服务期内3批次均摊"],
    ["本批次协助费分摊","USD 6,000.00","18,000×1/3，V-04"],
    ["协助费分摊基数","计费行采购成本合计 USD 13,858.00","成本单价×数量，样品行不参与"],
    ["运费分摊基数","发票CIF货值合计 USD 20,860.50","仅计费商品行，样品行不参与"],
    ["本批次发票号","BB-INV-2025-1103","附件02"],
    ["报关单预留号","EX20251103-007","杭州海关一般贸易出口"],
]:
    ws2.append(r)
finish(ws2, [22,26,60])
finish(ws, [12,120])
wb.save(f"{OUT}/附件04_申报价值计算规则与参数.xlsx")

# ============================================================
# deliverable 申报价值核定表
# ============================================================
wb = Workbook(); ws = wb.active; ws.title = "申报价值核定明细"
ws["A1"] = "棉朵BloomBaby · 出口申报价值核定表（报关单EX20251103-007 / 发票BB-INV-2025-1103）"
ws.merge_cells("A1:N1"); ws["A1"].font = Font(bold=True, size=12); ws.row_dimensions[1].height=24
ws.append(["报告日期","2025-11-01","规则依据","V-01~V-10（附件04）","汇率","USD/CNY=7.10"])
ws.append([])
hdr = ["行号","SKU编码","商品名称","HS编码","数量","计费标记","CIF单价","CIF货值(USD)",
       "运费分摊(USD)","保险分摊(USD)","FOB申报价(USD)","协助费分摊(USD)",
       "申报价值(USD)","申报价值(CNY)"]
ws.append(hdr); style_header(ws, 4)
for i, r in enumerate(D["rows"], 1):
    cny = round(r["decl_usd"]*FX, 2) if r["sample"] else round(r["decl_usd"]*FX, 2)
    ws.append([i, r["sku"], r["name"], r["hs8"], r["qty"],
               "计费" if not r["sample"] else "样品",
               r["cif_unit"], r["cif_val"], r["f_share"], r["i_share"],
               r["fob_val"], r["assist"], r["decl_usd"], cny])
ws.append([])
ws.append(["汇总","—","—","—","—","—","—",D["total_cif"],round(sum(r["f_share"] for r in bill),2),
           round(sum(r["i_share"] for r in bill),2),D["fob_th"],D["assist_sum"],
           D["decl_bill"],round(D["decl_bill"]*FX,2)])
ws.append(["样品估值","—","—","—","—","—","—","0.00","0.00","0.00","—","0.00",
           D["decl_smp"],round(D["decl_smp"]*FX,2)])
ws.append(["申报价值合计","—","—","—","—","—","—","—","—","—","—","—",
           D["decl_total"],D["decl_cny"]])
ws.append([])
ws.append(["口径说明",
 "①申报价值=FOB申报价+协助费分摊（计费行）；样品行仅FOB估值；②FOB申报价=CIF货值-运费分摊-保险分摊；"
 "③运费USD1,240.00+保险USD62.58=USD1,302.58按发票CIF货值占比分摊；④协助费USD6,000.00=总额18,000×1/3，"
 "按计费行采购成本占比分摊；⑤CNY=USD×7.10；⑥行级分摊四舍五入至分，汇总FOB小计与理论值差异为舍入尾差（见下表）。"])
finish(ws, [6,10,18,13,9,10,11,13,12,12,13,13,13,13])

ws2 = wb.create_sheet("汇总核对")
ws2.append(["项目","金额(USD)","计算口径","备注"])
style_header(ws2, 1)
for r in [
    ["发票CIF货值合计", D["total_cif"], "Σ计费行数量×CIF单价", "16个计费商品行"],
    ["国际运费", D["freight"], "LCL拼箱运费凭证FW-HA-2511-118", "按CIF货值占比分摊"],
    ["海运保险费", D["ins"], "CIF×0.3%，保单POL-2025-88341", "按CIF货值占比分摊"],
    ["运保费合计", D["fd"], "1,240.00+62.58", "—"],
    ["FOB申报价值小计(理论)", D["fob_th"], "20,860.50-1,302.58", "未舍入"],
    ["FOB申报价值小计(行级合计)", D["fob_sum"], "Σ各行FOB申报价", f"舍入尾差 {round(D['fob_sum']-D['fob_th'],2):+.2f} USD"],
    ["协助费用(本批次)", D["assist_batch"], "18,000×1/3，按采购成本占比分摊", "计费行合计6,000.00"],
    ["计费商品申报价值", D["decl_bill"], "FOB小计+协助费", "—"],
    ["样品申报估值", D["decl_smp"], "BF-150×10+TK-100×5按同型号FOB单价", "不参与运保费/协助费分摊"],
    ["申报价值合计(USD)", D["decl_total"], "计费+样品", "—"],
    ["申报价值合计(CNY)", D["decl_cny"], "USD合计×7.10", "报关单人民币列"],
    ["计费商品件数", sum(r["qty"] for r in bill), "—", "样品15件另计"],
    ["样品件数", sum(r["qty"] for r in smp), "—", "BF-150×10、TK-100×5"],
]:
    ws2.append(r)
finish(ws2, [26,16,44,30])

ws3 = wb.create_sheet("规则与口径说明")
ws3.append(["本表按附件04规则V-01~V-10核定；关键口径：CIF→FOB扣运保费、协助费计入、样品按同型号FOB估价、USD/CNY=7.10、行级舍入至分、尾差单列。"])
finish(ws3, [120])
wb.save(f"{DEL}/出口申报价值核定表.xlsx")
print("saved attachments+deliverable")
