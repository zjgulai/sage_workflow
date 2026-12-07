#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""构建《双11促销机制设计方案与明细表》——全公式联动、口径可复算"""
import importlib.util, os
spec = importlib.util.spec_from_file_location("model", "/Users/pray/project/xpert/answers/7709037526645149459/work/model.py")
mm = importlib.util.module_from_spec(spec); spec.loader.exec_module(mm)

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.properties import CalcProperties

OUT = "/Users/pray/project/xpert/双11促销机制设计方案与明细表.xlsx"
order, pool = mm.order, mm.pool

# ---------- 样式 ----------
FONT = "微软雅黑"
F_TITLE = Font(name=FONT, size=14, bold=True, color="FFFFFF")
F_HDR   = Font(name=FONT, size=10, bold=True, color="FFFFFF")
F_SUB   = Font(name=FONT, size=10, bold=True, color="1F3864")
F_BLACK = Font(name=FONT, size=10, color="000000")
F_BLUE  = Font(name=FONT, size=10, color="0000FF")          # 输入
F_GREEN = Font(name=FONT, size=10, color="008000")          # 跨表引用
F_AUX   = Font(name=FONT, size=10, color="808080", italic=True)
F_BOLD  = Font(name=FONT, size=10, bold=True, color="000000")
F_WHITE_BOLD = Font(name=FONT, size=10, bold=True, color="FFFFFF")
BG_TITLE = "006185"; BG_HDR = "049FD7"; BG_LIGHT = "D9F3FD"; BG_NOTE = "EAF4FB"; BG_WARN = "FFF2CC"; BG_BAD = "F8CBAD"
FILL_TITLE = PatternFill("solid", fgColor=BG_TITLE)
FILL_HDR   = PatternFill("solid", fgColor=BG_HDR)
FILL_LIGHT = PatternFill("solid", fgColor=BG_LIGHT)
FILL_NOTE  = PatternFill("solid", fgColor=BG_NOTE)
FILL_WARN  = PatternFill("solid", fgColor=BG_WARN)
FILL_BAD   = PatternFill("solid", fgColor=BG_BAD)
thin = Side(style="thin", color="B8C7D9")
BD = Border(left=thin, right=thin, top=thin, bottom=thin)
BD_TOP = Border(top=Side(style="thin", color="7F8FA6"))
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT   = Alignment(horizontal="left", vertical="center", wrap_text=True)
RIGHT  = Alignment(horizontal="right", vertical="center", wrap_text=True)

USD2 = '$#,##0.00;($#,##0.00);"-"'; USD4 = '$#,##0.0000'
PCT1 = "0.0%"; PCT2 = "0.00%"; QTY = "#,##0.0;(#,##0.0);\"-\""; INT = "#,##0;(#,##0);\"-\""

wb = Workbook()
wb.calculation = CalcProperties(fullCalcOnLoad=True)

def title_bar(ws, text, ncol):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(1, 1, text); c.font = F_TITLE; c.fill = FILL_TITLE; c.alignment = LEFT
    for j in range(1, ncol+1):
        ws.cell(1, j).fill = FILL_TITLE
    ws.row_dimensions[1].height = 26

def hdr_row(ws, row, headers, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row, j, h); c.font = F_HDR; c.fill = FILL_HDR; c.alignment = CENTER; c.border = BD
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.row_dimensions[row].height = 34

def style_data(ws, r, ncol, fill=None):
    for j in range(1, ncol+1):
        c = ws.cell(r, j); c.border = BD; c.alignment = CENTER
        if fill: c.fill = fill
        if c.font is None or c.font.name != FONT:
            if not c.font.color or c.font.color.rgb not in ("FF0000FF","FF008000"):
                c.font = F_BLACK

def section(ws, row, text, ncol, fill=BG_LIGHT):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    c = ws.cell(row, 1, text); c.font = F_SUB; c.fill = PatternFill("solid", fgColor=fill); c.alignment = LEFT
    for j in range(1, ncol+1): ws.cell(row, j).fill = PatternFill("solid", fgColor=fill)

SN_DATA="源数据"; SN_PARM="规则参数"; SN_01="1_准入PR01"; SN_02="2_定价毛利PR02-04"; SN_03="3_合规审批PR05-08"; SN_09="4_增量目标PR09"
R0, R1 = 4, 19  # 16个SKU数据行

# ============================================================
# Sheet: 规则参数
# ============================================================
wp = wb.active; wp.title = SN_PARM; wp.sheet_view.showGridLines = False
title_bar(wp, "规则参数与假设区（蓝色=可修改输入；公式经此联动，来源：附件03 PROMO-RULE / 附件05 数据字典）", 5)
for j,w in enumerate([22,14,14,14,46],1): wp.column_dimensions[get_column_letter(j)].width=w
def pval(row, label, val, note, fmt=PCT1, blue=True):
    wp.cell(row,1,label).font=F_BLACK; wp.cell(row,1).alignment=LEFT
    c=wp.cell(row,2,val); c.font=F_BLUE if blue else F_BLACK; c.number_format=fmt; c.alignment=CENTER; c.border=BD
    n=wp.cell(row,3,note); n.font=F_AUX; n.alignment=LEFT
    wp.merge_cells(start_row=row,start_column=3,end_row=row,end_column=5)
pval(3,"促销正式期天数（天）",14,"2025-11-08~11-21；预热期不覆盖（附件01）",INT)
pval(4,"库存覆盖倍数（周均×）",2,"PR-01②：可售库存≥周均×2，覆盖14天",INT)
pval(5,"aged清仓阈值（库龄占比）",0.40,"PR-01①：≥40%转清仓，不进大促")
pval(6,"库存压力阈值（库龄占比）",0.30,"PR-02：≥30%直降上限上浮5pp且走高阶审批")
pval(7,"划线价系数",1.05,"PR-06：近30天最低价×1.05",'0.00')
pval(8,"TikTok总佣金率",0.23,"PR-08：平台8%+达人15%，全量归因保守口径")
pval(9,"Shopify支付处理费率",0.03,"附件04；独立站同价，测算主口径仍为Amazon")

section(wp,11,"PR-02 直降率分档（按当前售价，USD）",5)
for j,h in enumerate(["价格带","售价下限≥","售价上限<","直降档底","常规档顶 / 压力上浮上限"],1):
    c=wp.cell(12,j,h); c.font=F_HDR; c.fill=FILL_HDR; c.alignment=CENTER; c.border=BD
bands=[("大件",100,"",0.08,0.12,0.17),("中件",30,100,0.10,0.15,0.20),("轻小件",0,30,0.15,0.20,0.25)]
for i,(b,lo,hi,dl,dh,dp) in enumerate(bands):
    r=13+i
    wp.cell(r,1,b).font=F_BLACK
    for col,v in [(2,lo),(3,hi),(4,dl),(5,f"{dh:.0%} / {dp:.0%}")]:
        c=wp.cell(r,col,v); c.font=F_BLUE if col!=5 else F_BLACK; c.alignment=CENTER; c.border=BD
        if col in (2,3): c.number_format=USD2
        if col==4: c.number_format=PCT1
wp.cell(13,5).value=0.12; wp.cell(13,5).number_format=PCT1; wp.cell(13,5).font=F_BLUE
wp.cell(14,5).value=0.15; wp.cell(14,5).number_format=PCT1; wp.cell(14,5).font=F_BLUE
wp.cell(15,5).value=0.20; wp.cell(15,5).number_format=PCT1; wp.cell(15,5).font=F_BLUE
# 压力上限放到F列
wp.cell(12,6,"压力上浮上限").font=F_HDR; wp.cell(12,6).fill=FILL_HDR; wp.cell(12,6).alignment=CENTER; wp.cell(12,6).border=BD
wp.column_dimensions["F"].width=14
for i,dp in enumerate([0.17,0.20,0.25]):
    c=wp.cell(13+i,6,dp); c.font=F_BLUE; c.number_format=PCT1; c.alignment=CENTER; c.border=BD

section(wp,17,"PR-03 品类净毛利率底线（Amazon US口径）",5)
wp.cell(18,1,"品类").font=F_HDR; wp.cell(18,1).fill=FILL_HDR; wp.cell(18,1).border=BD; wp.cell(18,1).alignment=CENTER
wp.cell(18,2,"净毛利率底线").font=F_HDR; wp.cell(18,2).fill=FILL_HDR; wp.cell(18,2).border=BD; wp.cell(18,2).alignment=CENTER
floors=[("出行",.18),("消耗品",.22),("喂养",.18),("家居",.15),("玩具",.18),("洗护",.18)]
for i,(cat,v) in enumerate(floors):
    r=19+i; wp.cell(r,1,cat).font=F_BLACK; wp.cell(r,1).border=BD; wp.cell(r,1).alignment=CENTER
    c=wp.cell(r,2,v); c.font=F_BLUE; c.number_format=PCT1; c.border=BD; c.alignment=CENTER
FLOOR_RANGE=f"'{SN_PARM}'!$A$19:$B$24"

section(wp,26,"PR-07 审批分档阈值（直降率）",5)
pval(27,"阈值①：≤此值→品类经理",0.12,"")
pval(28,"阈值②：≤此值→商品总监",0.18,"超过阈值②或库存压力上浮→定价总监+商品总监会签")

section(wp,30,"档期三项目标（附件01）",5)
wp.cell(31,1,"目标项").font=F_HDR; wp.cell(31,1).fill=FILL_HDR; wp.cell(31,1).border=BD; wp.cell(31,1).alignment=CENTER
wp.cell(31,2,"目标值").font=F_HDR; wp.cell(31,2).fill=FILL_HDR; wp.cell(31,2).border=BD; wp.cell(31,2).alignment=CENTER
tg=[("目标① 促销GMV(USD)",95000,USD2),("目标② 增量销量(件)",1300,INT),("目标③ 增量净毛利(USD)",14000,USD2)]
for i,(t,v,fmt) in enumerate(tg):
    r=32+i; wp.cell(r,1,t).font=F_BLACK; wp.cell(r,1).border=BD
    c=wp.cell(r,2,v); c.font=F_BLUE; c.number_format=fmt; c.border=BD; c.alignment=CENTER

section(wp,36,"专员初始直降率决策（PR-02档内指定，蓝色输入；竞品依据见附件04）",5)
dec=[("大件（≥$100）",0.10,"竞品大件直降8%~12%中位；锚点BB-1000核验促销价$179.10=10%"),
     ("常规中件（$30~$100）",0.15,"取常规档顶15%"),
     ("库存压力中件",0.17,"CM-90库龄31%≥30%，上浮档内取17%；锚点$82.17；走高阶会签"),
     ("轻小件（<$30）",0.18,"竞品16%~20%区间取18%，守PR-03毛利底线；锚点BF-150=$7.30"),
     ("流量款（轻小档顶）",0.20,"仅指定湿巾FW-80取档顶20%；PR-04触档底15%仍不达标→剔除")]
for i,(t,v,note) in enumerate(dec):
    r=37+i; wp.cell(r,1,t).font=F_BLACK; wp.cell(r,1).alignment=LEFT
    c=wp.cell(r,2,v); c.font=F_BLUE; c.number_format=PCT1; c.alignment=CENTER; c.border=BD
    n=wp.cell(r,3,note); n.font=F_AUX; n.alignment=LEFT
    wp.merge_cells(start_row=r,start_column=3,end_row=r,end_column=6)

# ============================================================
# Sheet: 源数据
# ============================================================
wd = wb.create_sheet(SN_DATA); wd.sheet_view.showGridLines=False
src_headers=["SKU编码","商品名称","品类","生命周期","价格带","达人候选","当前售价(USD)","采购成本(USD)","履约成本(USD)",
             "Amazon佣金率","会员折扣率","近30天最低成交价(USD)","可售库存(件)","周均销量(件/周)","库龄>180天占比",
             "近28天日均销量(件)","去年双11提升倍数","库存/周期备注"]
title_bar(wd,"源数据（蓝色=附件01候选SKU池+附件02成本价格快照，2025-10-31；原值录入，未作改动）",len(src_headers))
hdr_row(wd,3,src_headers,[12,16,8,9,8,8,11,11,11,9,9,13,10,11,12,12,12,30])
keys=["sku","name","cat","life","band","kol","price","cost","fulfill","comm","member","low30","stock","wk","aged","daily","mult","note"]
for i,sku in enumerate(order):
    r=R0+i; d=pool[sku]
    for j,k in enumerate(keys,1):
        if k=="sku": v=sku
        elif k=="kol": v="Y" if d[k] else "N"
        else: v=d[k]
        c=wd.cell(r,j,v); c.font=F_BLUE; c.border=BD; c.alignment=CENTER if j!=18 else LEFT
        if j in (7,8,9,12): c.number_format=USD2
        if j in (10,11,15): c.number_format=PCT1
        if j in (13,14): c.number_format=INT
        if j in (16,): c.number_format='0.0'
        if j==17: c.number_format='0.0'
wd.freeze_panes="C4"

def ref(col, r):  # 跨表引用源数据
    return f"'{SN_DATA}'!${col}${r}"

def q(addr):  # 参数表绝对引用
    return f"'{SN_PARM}'!{addr}"

# ============================================================
# Sheet: 1_准入PR01
# ============================================================
w1 = wb.create_sheet(SN_01); w1.sheet_view.showGridLines=False
h1=["SKU编码","商品名称","品类","库龄>180天占比","①库龄判定\n(<40%)","可售库存(件)","周均销量(件/周)",
    "覆盖门槛\n=周均×2","②库存判定","近30天最低成交价","③成交记录判定","准入结论","剔除原因（PR-01）"]
title_bar(w1,"PR-01 促销商品准入筛选（三项须同时满足；任一不满足不进入定价环节）",len(h1))
hdr_row(w1,3,h1,[12,15,8,12,11,10,10,10,10,13,11,9,40])
for i,sku in enumerate(order):
    r=R0+i
    w1.cell(r,1,f"={ref('A',r)}").font=F_GREEN
    w1.cell(r,2,f"={ref('B',r)}").font=F_GREEN
    w1.cell(r,3,f"={ref('C',r)}").font=F_GREEN
    c=w1.cell(r,4,f"={ref('O',r)}"); c.font=F_GREEN; c.number_format=PCT1
    w1.cell(r,5,f'=IF(D{r}>={q("$B$5")},"不通过","通过")')
    c=w1.cell(r,6,f"={ref('M',r)}"); c.font=F_GREEN; c.number_format=INT
    c=w1.cell(r,7,f"={ref('N',r)}"); c.font=F_GREEN; c.number_format=INT
    w1.cell(r,8,f"=G{r}*'规则参数'!$B$4").number_format=INT
    w1.cell(r,9,f'=IF(F{r}>=H{r},"通过","不通过")')
    c=w1.cell(r,10,f"={ref('L',r)}"); c.font=F_GREEN; c.number_format=USD2
    w1.cell(r,11,f'=IF(ISNUMBER(J{r}),"通过","不通过")')
    w1.cell(r,12,f'=IF(AND(E{r}="通过",I{r}="通过",K{r}="通过"),"准入","剔除")')
    reason=(f'=IF(L{r}="准入","—",TRIM('
            f'IF(E{r}="不通过","库龄>180天占比"&TEXT(D{r},"0%")&"≥40%，aged inventory转清仓渠道(PR-01①)；","")&'
            f'IF(I{r}="不通过","可售库存"&F{r}&"件<周均"&G{r}&"×2="&H{r}&"件，不足以覆盖14天档期(PR-01②)；","")&'
            f'IF(K{r}="不通过","近30天无成交记录/最低价缺失(PR-01③)；","")))')
    w1.cell(r,13,reason).alignment=LEFT
    for j in range(1,14):
        cell=w1.cell(r,j); cell.border=BD
        if j not in (2,13): cell.alignment=CENTER
        if cell.font.name!=FONT: cell.font=F_BLACK
    if not mm.run(mm.policyA)[sku]["pr01_pass"]:
        for j in range(1,14): w1.cell(r,j).fill=FILL_BAD
    w1.row_dimensions[r].height=30
w1.freeze_panes="D4"

def q(addr):  # 参数表绝对引用
    return f"'{SN_PARM}'!{addr}"

# ============================================================
# Sheet: 2_定价毛利 PR02-04
# ============================================================
w2=wb.create_sheet(SN_02); w2.sheet_view.showGridLines=False
h2=["SKU编码","商品名称","品类","价格带","库龄占比","库存压力","直降档底","适用档顶","初始直降率\n(专员指定)",
    "品类净毛利\n底线","临界促销价①","执行直降率\n(PR-04)","促销价②","平台佣金额","履约成本","采购成本",
    "单件净利额③","净毛利率④","底线判定","档底促销价","档底净毛利率","状态","PR-04降档/剔除说明"]
title_bar(w2,"PR-02/PR-03/PR-04 直降率定档、毛利测算与降档剔除（Amazon US口径，USD）",len(h2))
hdr_row(w2,3,h2,[12,15,8,8,9,9,9,9,11,10,11,11,10,10,9,9,11,10,10,10,11,12,42])
init_map={"BB-1000":.10,"CS-200":.10,"MB-300":.10,"NB-DB01":.18,"NB-DB02":.18,"NB-Pull":.18,"FW-80":.20,
          "BF-150":.18,"BF-250":.18,"FM-02":None,"BS-4P":.15,"CM-90":.17,"TK-100":.18,"SW-60":.18,"SW-01":None,"CM-50":.18}
admitted={s:mm.run(mm.policyA)[s]["pr01_pass"] for s in order}
for i,sku in enumerate(order):
    r=R0+i; d=pool[sku]
    w2.cell(r,1,f"={ref('A',r)}").font=F_GREEN
    w2.cell(r,2,f"={ref('B',r)}").font=F_GREEN
    w2.cell(r,3,f"={ref('C',r)}").font=F_GREEN
    w2.cell(r,4,f"={ref('E',r)}").font=F_GREEN
    c=w2.cell(r,5,f"={ref('O',r)}"); c.font=F_GREEN; c.number_format=PCT1
    w2.cell(r,6,f'=IF(E{r}>={q("$B$6")},"是","否")')
    P=ref('G',r); G=ref('J',r); Fc=ref('I',r); Cc=ref('H',r)
    # 档底/档顶
    w2.cell(r,7,f'=IF({P}>={q("$B$13")},{q("$D$13")},IF({P}>={q("$B$14")},{q("$D$14")},{q("$D$15")}))').number_format=PCT1
    w2.cell(r,8,(f'=IF({P}>={q("$B$13")},{q("$E$13")},IF({P}>={q("$B$14")},'
                 f'IF(F{r}="是",{q("$F$14")},{q("$E$14")}),IF(F{r}="是",{q("$F$15")},{q("$E$15")})))')).number_format=PCT1
    ic=w2.cell(r,9, init_map[sku] if init_map[sku] is not None else "—")
    if init_map[sku] is not None: ic.font=F_BLUE; ic.number_format=PCT1
    w2.cell(r,10,f'=IF(\'{SN_01}\'!$L{r}="准入",VLOOKUP(C{r},{FLOOR_RANGE},2,FALSE),"—")').number_format=PCT1
    w2.cell(r,11,f'=IF(\'{SN_01}\'!$L{r}="准入",({Cc}+{Fc})/(1-{G}-J{r}),"—")').number_format=USD2
    mr=r+20  # 矩阵行
    w2.cell(r,12,f'=IF(\'{SN_01}\'!$L{r}<>"准入","—",IF(COUNT(Y{mr}:AQ{mr})=0,"—",MAX(Y{mr}:AQ{mr})))').number_format=PCT1
    w2.cell(r,13,f'=IF(ISNUMBER(L{r}),ROUND({P}*(1-L{r}),2),"—")').number_format=USD2
    w2.cell(r,14,f'=IF(ISNUMBER(M{r}),M{r}*{G},"—")').number_format=USD2
    c=w2.cell(r,15,f"={Fc}"); c.font=F_GREEN; c.number_format=USD2
    c=w2.cell(r,16,f"={Cc}"); c.font=F_GREEN; c.number_format=USD2
    w2.cell(r,17,f'=IF(ISNUMBER(M{r}),M{r}-N{r}-O{r}-P{r},"—")').number_format=USD2
    w2.cell(r,18,f'=IF(ISNUMBER(M{r}),Q{r}/M{r},"—")').number_format=PCT2
    w2.cell(r,19,f'=IF(ISNUMBER(R{r}),IF(R{r}>=J{r},"满足","低于"),"—")')
    w2.cell(r,20,f'=IF(\'{SN_01}\'!$L{r}="准入",ROUND({P}*(1-G{r}),2),"—")').number_format=USD2
    w2.cell(r,21,f'=IF(ISNUMBER(T{r}),(T{r}*(1-{G})-{Fc}-{Cc})/T{r},"—")').number_format=PCT2
    w2.cell(r,22,f'=IF(\'{SN_01}\'!$L{r}<>"准入","PR-01剔除",IF(L{r}="—","PR-04剔除","入选"))')
    note=(f'=IF(V{r}="PR-01剔除","PR-01已剔除，不进入价格配置",'
          f'IF(V{r}="PR-04剔除","档底"&TEXT(G{r},"0%")&"净毛利率"&TEXT(U{r},"0.00%")&"仍<品类底线"&TEXT(J{r},"0%")&"，触档底不达标→剔除(PR-04)",'
          f'IF(L{r}=I{r},"初始"&TEXT(I{r},"0%")&"测算即满足底线（净毛利率"&TEXT(R{r},"0.00%")&"）",'
          f'"按PR-04自初始"&TEXT(I{r},"0%")&"每1pp降档至"&TEXT(L{r},"0%")&"，净毛利率"&TEXT(R{r},"0.00%")&"≥底线"&TEXT(J{r},"0%"))))')
    w2.cell(r,23,note).alignment=LEFT
    for j in range(1,24):
        cell=w2.cell(r,j); cell.border=BD
        if j not in (2,23): cell.alignment=CENTER
        if cell.font.name!=FONT: cell.font=F_BLACK
    st=mm.run(mm.policyA)[sku]["status"]
    if st!="入选":
        for j in range(1,24): w2.cell(r,j).fill=FILL_BAD if st=="PR-04剔除" else FILL_WARN
    w2.row_dimensions[r].height=32

# 逐1pp审计矩阵
section(w2,22,"PR-04 逐1个百分点降档测算矩阵（格内数字=该直降率下满足档内/初始/毛利约束时的可行直降率；空白=不可行；执行直降率取本行最大值）",43)
w2.cell(23,1,"候选直降率→").font=F_BOLD; w2.cell(23,1).alignment=CENTER; w2.cell(23,1).border=BD
rates=[0.08+k*0.01 for k in range(18)]
for k,drate in enumerate(rates):
    col=25+k; Ltr=get_column_letter(col)
    c=w2.cell(23,col,drate); c.number_format=PCT1; c.font=F_HDR; c.fill=FILL_HDR; c.alignment=CENTER; c.border=BD
    w2.column_dimensions[Ltr].width=7
for i,sku in enumerate(order):
    r=R0+i; mr=r+20
    w2.cell(mr,1,f"={ref('A',mr-20)}").font=F_GREEN; w2.cell(mr,1).border=BD; w2.cell(mr,1).alignment=CENTER
    for k,drate in enumerate(rates):
        col=25+k; Ltr=get_column_letter(col)
        f=(f'=IF(\'{SN_01}\'!$L{r}="准入",IF(AND({Ltr}$23>=$G{r},{Ltr}$23<=$I{r},'
           f'ROUND({ref("G",r)}*(1-{Ltr}$23),2)>=$K{r}),{Ltr}$23,""),"")')
        c=w2.cell(mr,col,f); c.number_format=PCT1; c.border=BD; c.alignment=CENTER; c.font=F_BLACK
w2.freeze_panes="D4"

print("builder part2 ok")

# ============================================================
# Sheet: 3_合规审批 PR05/06/07/08
# ============================================================
w3=wb.create_sheet(SN_03); w3.sheet_view.showGridLines=False
h3=["SKU编码","商品名称","品类","达人候选","当前售价","近30天最低价","最低价×1.05","划线价\n(PR-06)","划线价状态",
    "促销价","价规校验\n(促销价<划线价)","到手价\n(PR-05)","会员价\n=售价×0.95","会员价叠加判定","店铺券","Amazon平台券","Shopify独立站",
    "TikTok候选","TT总佣金率","TT促销净额\n=促销价×77%","TT单件净利","TT净毛利率","TT品类底线","达人渠道结论(PR-08)",
    "审批层级(PR-07)","竞品同款\n最低价","竞品价×1.05","竞品价盘判定"]
title_bar(w3,"PR-05叠加互斥 / PR-06划线价合规 / PR-07审批分档 / PR-08达人渠道核验 / 竞品价盘核验",len(h3))
hdr_row(w3,3,h3,[12,14,8,8,9,11,11,9,10,9,13,9,10,20,20,16,18,8,9,12,10,10,9,26,24,9,10,20])
comp={"BB-1000":189.00,"CM-90":89.00,"NB-DB01":9.49,"BF-150":8.19}
for i,sku in enumerate(order):
    r=R0+i
    w3.cell(r,1,f"={ref('A',r)}").font=F_GREEN
    w3.cell(r,2,f"={ref('B',r)}").font=F_GREEN
    w3.cell(r,3,f"={ref('C',r)}").font=F_GREEN
    w3.cell(r,4,f"={ref('F',r)}").font=F_GREEN
    c=w3.cell(r,5,f"={ref('G',r)}"); c.font=F_GREEN; c.number_format=USD2
    c=w3.cell(r,6,f"={ref('L',r)}"); c.font=F_GREEN; c.number_format=USD2
    w3.cell(r,7,f"=ROUND(F{r}*{q('$B$7')},2)").number_format=USD2
    w3.cell(r,8,f'=IF(G{r}>E{r},E{r},MAX(E{r},G{r}))').number_format=USD2
    w3.cell(r,9,f'=IF(G{r}>E{r},"划线价受限","正常")')
    w3.cell(r,10,f"=IF(ISNUMBER('{SN_02}'!M{r}),'{SN_02}'!M{r},\"—\")").number_format=USD2
    w3.cell(r,11,f'=IF(ISNUMBER(J{r}),IF(J{r}<H{r},"通过","违规：促销价须严格低于划线价"),"已剔除不配置")')
    w3.cell(r,12,f'=IF(ISNUMBER(J{r}),J{r},"—")').number_format=USD2
    w3.cell(r,13,f"=ROUND(E{r}*{ref('K',r)},2)").number_format=USD2
    w3.cell(r,14,f'=IF(ISNUMBER(J{r}),IF(J{r}<M{r},"不叠加：促销价更低，取低原则","复核取低"),"—")')
    w3.cell(r,15,'不适用：满$99减$15仅限非促销SKU')
    w3.cell(r,16,'不配置（防双重让利）')
    w3.cell(r,17,'同价同规则；3%支付费不改变Amazon测算口径')
    w3.cell(r,18,f"=D{r}")
    w3.cell(r,19,f'=IF(AND(D{r}="Y",ISNUMBER(J{r})),{q("$B$8")},"—")').number_format=PCT1
    w3.cell(r,20,f'=IF(ISNUMBER(S{r}),J{r}*(1-S{r}),"—")').number_format=USD2
    w3.cell(r,21,f'=IF(ISNUMBER(S{r}),T{r}-{ref("I",r)}-{ref("H",r)},"—")').number_format=USD2
    w3.cell(r,22,f'=IF(ISNUMBER(S{r}),U{r}/J{r},"—")').number_format=PCT2
    w3.cell(r,23,f'=IF(ISNUMBER(S{r}),VLOOKUP(C{r},{FLOOR_RANGE},2,FALSE),"—")').number_format=PCT1
    w3.cell(r,24,f'=IF(D{r}<>"Y","非达人候选",IF(V{r}>=W{r},"通过：保留TikTok达人机制","不达标：退出达人机制，TT维持原价；Amazon/独立站促销不受影响"))')
    appr=(f'=IF(\'{SN_02}\'!V{r}<>"入选","剔除报备：报商品中心负责人",'
          f'IF(\'{SN_02}\'!F{r}="是","定价总监审批+商品总监会签（库存压力上浮）",'
          f'IF(\'{SN_02}\'!L{r}<={q("$B$27")},"品类经理审批",'
          f'IF(\'{SN_02}\'!L{r}<={q("$B$28")},"商品总监审批","定价总监审批+商品总监会签"))))')
    w3.cell(r,25,appr)
    if sku in comp:
        c=w3.cell(r,26,comp[sku]); c.font=F_BLUE; c.number_format=USD2
    else:
        w3.cell(r,26,"—")
    w3.cell(r,27,f'=IF(ISNUMBER(Z{r}),ROUND(Z{r}*1.05,2),"—")').number_format=USD2
    w3.cell(r,28,f'=IF(ISNUMBER(Z{r}),IF(J{r}<=AA{r},"通过：促销价≤竞品最低价×1.05","超价盘"),"无同款对标数据")')
    for j in range(1,29):
        cell=w3.cell(r,j); cell.border=BD
        cell.alignment=LEFT if j in (14,15,16,17,24,25,28) else CENTER
        if cell.font.name!=FONT: cell.font=F_BLACK
    rec=mm.run(mm.policyA)[sku]
    if rec["status"]!="入选":
        for j in range(1,29): w3.cell(r,j).fill=FILL_WARN
    elif rec.get("strike_restricted"):
        w3.cell(r,9).fill=FILL_WARN
    if rec["status"]=="入选" and rec["kol"] and not rec["tt_pass"]:
        w3.cell(r,24).fill=FILL_BAD
    w3.row_dimensions[r].height=40
w3.freeze_panes="D4"

# ============================================================
# Sheet: 4_增量目标 PR09
# ============================================================
w9=wb.create_sheet(SN_09); w9.sheet_view.showGridLines=False
h9=["SKU编码","商品名称","状态","近28天日均销量","基准销量\n=日均×14","提升倍数","预测销量\n=基准×倍数",
    "增量销量\n=预测−基准","促销价","单件净利额","促销GMV\n=促销价×预测","增量净毛利\n=增量×单件净利","让利额\n=(售价−促销价)×预测"]
title_bar(w9,"PR-09 增量销量/增量净毛利预测与档期三项目标对照（Amazon US口径，USD；达人渠道增量单独观察不计入）",len(h9))
hdr_row(w9,3,h9,[12,15,10,11,10,9,10,10,9,11,12,13,13])
for i,sku in enumerate(order):
    r=R0+i
    sel=f'\'{SN_02}\'!V{r}="入选"'
    w9.cell(r,1,f"={ref('A',r)}").font=F_GREEN
    w9.cell(r,2,f"={ref('B',r)}").font=F_GREEN
    w9.cell(r,3,f"='{SN_02}'!V{r}")
    c=w9.cell(r,4,f"={ref('P',r)}"); c.font=F_GREEN; c.number_format='0.0'
    w9.cell(r,5,f'=IF({sel},D{r}*{q("$B$3")},"—")').number_format=QTY
    c=w9.cell(r,6,f"={ref('Q',r)}"); c.font=F_GREEN; c.number_format='0.0'
    w9.cell(r,7,f'=IF({sel},E{r}*F{r},"—")').number_format=QTY
    w9.cell(r,8,f'=IF({sel},G{r}-E{r},"—")').number_format=QTY
    w9.cell(r,9,f"=IF({sel},'{SN_02}'!M{r},\"—\")").number_format=USD2
    w9.cell(r,10,f"=IF({sel},'{SN_02}'!Q{r},\"—\")").number_format=USD2
    w9.cell(r,11,f'=IF({sel},I{r}*G{r},"—")').number_format=USD2
    w9.cell(r,12,f'=IF({sel},H{r}*J{r},"—")').number_format=USD2
    w9.cell(r,13,f'=IF({sel},({ref("G",r)}-I{r})*G{r},"—")').number_format=USD2
    for j in range(1,14):
        cell=w9.cell(r,j); cell.border=BD
        if j!=2: cell.alignment=CENTER
        if cell.font.name!=FONT: cell.font=F_BLACK
    if not admitted[sku] or mm.run(mm.policyA)[sku]["status"]=="PR-04剔除":
        for j in range(1,14): w9.cell(r,j).fill=FILL_WARN
TR=21
w9.cell(TR,2,"13个入选SKU合计").font=F_BOLD
for col in (5,7,8,11,12,13):
    Ltr=get_column_letter(col)
    fmt=QTY if col in (5,7,8) else USD2
    c=w9.cell(TR,col,f'=SUMIF($C$4:$C$19,"入选",{Ltr}$4:{Ltr}$19)'); c.number_format=fmt; c.font=F_BOLD; c.border=BD_TOP
for j in range(1,14): w9.cell(TR,j).border=BD_TOP

section(w9,23,"档期目标对照（目标值链接规则参数表，实测链接上表合计）",13)
th=["指标","目标值(附件01)","方案实测","差额(实测−目标)","达成率","结论"]
for j,x in enumerate(th,1):
    c=w9.cell(24,j,x); c.font=F_HDR; c.fill=FILL_HDR; c.alignment=CENTER; c.border=BD
trows=[("目标① 促销GMV(USD)",f"={q('$B$32')}","=K21",USD2),
       ("目标② 增量销量(件)",f"={q('$B$33')}","=H21",QTY),
       ("目标③ 增量净毛利(USD)",f"={q('$B$34')}","=L21",USD2)]
for i,(name,tf,af,fmt) in enumerate(trows):
    r=25+i
    w9.cell(r,1,name).alignment=LEFT
    c=w9.cell(r,2,tf); c.font=F_GREEN; c.number_format=fmt
    c=w9.cell(r,3,af); c.number_format=fmt; c.font=F_BOLD
    w9.cell(r,4,f"=C{r}-B{r}").number_format=fmt
    w9.cell(r,5,f"=C{r}/B{r}").number_format=PCT1
    w9.cell(r,6,f'=IF(C{r}>=B{r},"达标","未达标")')
    for j in range(1,7):
        cell=w9.cell(r,j); cell.border=BD
        if j not in (1,): cell.alignment=CENTER
        if cell.font.name!=FONT: cell.font=F_BLACK
w9.cell(28,1,"让利总额（预算约束，非硬性目标）").alignment=LEFT
w9.cell(28,3,"=M21").number_format=USD2
w9.cell(28,4,'附件01预算备注"实测约$14,475"为轻小件统一点档顶20%草案口径；本方案按附件04核验价与PR-04守底线执行，复算让利见方案说明七').font=F_AUX
w9.merge_cells("D28:M28"); w9.cell(28,4).alignment=LEFT
for j in (1,2,3): w9.cell(28,j).border=BD
w9.freeze_panes="D4"

print("builder part3 ok")

# ============================================================
# Sheet: 方案说明（封面）
# ============================================================
wc=wb.create_sheet("方案说明"); wc.sheet_view.showGridLines=False
for j,w in enumerate([26,20,20,20,16,40],1): wc.column_dimensions[get_column_letter(j)].width=w
title_bar(wc,"棉朵BloomBaby · 2025双11大促促销机制设计方案与明细表（报审版）",6)
row=3
def kv(k,v,fmt=None,green=False,bold=False):
    global row
    a=wc.cell(row,1,k); a.font=F_BOLD; a.alignment=LEFT; a.fill=FILL_NOTE
    wc.merge_cells(start_row=row,start_column=2,end_row=row,end_column=6)
    b=wc.cell(row,2,v); b.alignment=LEFT
    b.font=F_GREEN if green else (F_BOLD if bold else F_BLACK)
    if fmt: b.number_format=fmt
    for j in range(1,7): wc.cell(row,j).border=BD
    row+=1
def sec(t):
    global row
    wc.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6)
    c=wc.cell(row,1,t); c.font=F_WHITE_BOLD; c.fill=FILL_HDR; c.alignment=LEFT
    for j in range(1,7): wc.cell(row,j).fill=FILL_HDR
    row+=1
def para(t):
    global row
    wc.merge_cells(start_row=row,start_column=1,end_row=row,end_column=6)
    c=wc.cell(row,1,t); c.font=F_BLACK; c.alignment=LEFT
    wc.row_dimensions[row].height=max(16,16*(1+len(t)//52))
    row+=1

sec("一、项目基本信息")
kv("促销档期","2025-11-08 ~ 2025-11-21，共14天（预热期10-20起，本方案仅覆盖正式期）")
kv("适用渠道","Amazon US（自营+VC统一价，测算主口径）+ Shopify独立站（同价）+ TikTok Shop US（达人机制单独核算）")
kv("数据快照","库存2025-10-31分仓可售；价格2025-10-31在售价；销量=近28天(10-04~10-31)日均；金额币种USD")
kv("候选范围","16个候选SKU，覆盖出行/消耗品/喂养/家居/玩具/洗护6品类（附件01）")

sec("二、方案结论仪表盘（数值由明细表公式联动）")
kv("准入与入选",f"=COUNTIF('{SN_02}'!V4:V19,\"入选\")&\"个入选 / \"&COUNTIF('{SN_01}'!L4:L19,\"剔除\")+COUNTIF('{SN_02}'!V4:V19,\"PR-04剔除\")&\"个剔除（共16个候选）\"",green=True)
kv("目标① 促销GMV",f"='{SN_09}'!C25",USD2,green=True); kv("GMV达标判定",f"='{SN_09}'!F25",green=True)
kv("目标② 增量销量(件)",f"='{SN_09}'!C26",QTY,green=True); kv("增量销量判定",f"='{SN_09}'!F26",green=True)
kv("目标③ 增量净毛利",f"='{SN_09}'!C27",USD2,green=True); kv("增量净毛利判定",f"='{SN_09}'!F27",green=True)
kv("方案让利总额",f"='{SN_09}'!C28",USD2,green=True)
kv("审批分布","品类经理3个（大件）；商品总监9个；定价总监+商品总监会签1个（CM-90库存压力上浮）；剔除3个报备商品中心负责人")

sec("三、促销机制要点（PR-01~PR-09）")
para("1) 准入PR-01：库龄>180天占比<40%、可售库存≥周均×2、近30天有成交，三项同时满足；FM-02库存不足、SW-01 aged占比52%被剔除。")
para("2) 定档PR-02：大件8%~12%取10%；中件10%~15%（库存压力CM-90上浮至17%，上限20%）；轻小件15%~20%取18%，流量款湿巾FW-80取档顶20%。")
para("3) 毛利PR-03/04：净毛利率=(促销价×(1−佣金率)−履约−采购)/促销价，按品类底线15%~22%校验；NB-DB01由18%逐档降至17%达标，FW-80触档底15%仍为−1.53%剔除。")
para("4) 叠加PR-05：促销SKU到手价=促销价，不叠加会员价/店铺券/Amazon券；满$99减$15仅非促销SKU；独立站同规则；TikTok无店铺券。")
para("5) 划线价PR-06：划线价=max(当前售价，近30天最低价×1.05)，受限就高取当前售价并标注；TK-100、CM-50两项划线价受限，全部促销价严格低于划线价。")
para("6) 达人PR-08：8个达人候选按23%总佣金（平台8%+达人15%）复核，BB-1000、BF-150、BF-250不达标退出达人机制（TT维持原价，不影响Amazon/独立站）。")
para("7) 增量PR-09：基准=日均×14，预测=基准×去年提升倍数，增量=预测−基准，增量净毛利=增量×Amazon单件净利；达人渠道增量不计入目标。")

sec("四、剔除SKU及原因（3个，不进入价格配置）")
para("· FM-02 辅食料理机：PR-01② 可售库存20件 < 周均18×2=36件，无法覆盖14天档期。")
para("· SW-01 防惊跳睡袋：PR-01① 库龄>180天占比52%≥40%，列为aged inventory转清仓渠道（兼季节性SKU）。")
para("· FW-80 婴儿湿巾80抽：PR-04 档底直降15%时净毛利率−1.53%，仍低于消耗品底线22%，触档底不达标剔除。")

sec("五、达人渠道（TikTok Shop）核验结论")
para("保留达人机制5个：CS-200、MB-300、BS-4P、CM-90、TK-100（23%佣金下净毛利率≥品类底线）。")
para("退出达人机制3个：BB-1000(16.70%<18%)、BF-150(16.73%<18%)、BF-250(16.66%<18%)；Amazon/独立站促销照常，TikTok维持原价。")

sec("六、划线价合规受限项（PR-06）")
para("· TK-100 早教积木：近30天最低价23.80×1.05=24.99 > 当前售价24.90，划线价就高受限取24.90并标注。")
para("· CM-50 护臀膏：7.60×1.05=7.98 > 当前售价7.90，划线价受限取7.90并标注。其余11个入选SKU划线价=当前售价，均正常。")

sec("七、复算口径、预算差异与风险提示")
para("1) 全表可复算：『源数据』蓝色格逐字录自附件01/02，『规则参数』蓝色格录自附件03/05阈值；所有促销价、毛利率、销量、GMV与增量均为引用上述输入的Excel公式，修改输入即自动联动。")
para("2) 四锚点校验：附件04竞品价盘核验表给出的我方促销价 BB-1000=$179.10、CM-90=$82.17、NB-DB01=$8.22、BF-150=$7.30 与本方案测算结果逐一相等，且均≤竞品同款最低价×1.05。")
para("3) 让利差异：附件01预算备注称让利『实测约$14,475』，该数对应轻小件统一按档顶20%的草案口径（整数销量下约$14,475）；本方案依附件04核验价及PR-04毛利纪律，轻小件执行17%~18%，复算让利$14,088.41，较预算备注少$386.59（−2.7%），让利受毛利底线约束、不单独设上限，三项目标仍全部达标。")
para("4) 库存提示：13个入选SKU可售库存均≥各自预测销量，档期供货可覆盖；预测严格按PR-09公式机械测算，未人为调整。")
para("5) 缺口声明：本方案全部数值均可追溯至5份附件，无虚构销量、成本或成交记录；附件未提供的竞品同款价盘仅4个SKU，其余标注『无同款对标数据』。")

sec("八、颜色约定与数据来源")
kv("颜色约定","蓝色字体=附件录入的输入/假设；黑色=本表公式；绿色=跨工作表引用；红底=剔除/不达标，浅黄=受限/报备提示")
kv("数据来源","附件01目标与SKU池、附件02成本毛利价格、附件03 PROMO-RULE(PR-01~PR-10)、附件04竞品与渠道基准、附件05口径字典；口径冲突以附件05为准(PR-10)")

wb.move_sheet(wc, offset=-(len(wb.sheetnames)-1))
wb.active=0
wb.save(OUT)
if os.path.exists(OUT.replace(".xlsx",".part1.xlsx")): os.remove(OUT.replace(".xlsx",".part1.xlsx"))
print("saved:", OUT)
print("sheets:", wb.sheetnames)



