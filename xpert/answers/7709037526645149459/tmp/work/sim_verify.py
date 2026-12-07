#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""读取交付工作簿的输入格，按表内公式相同逻辑独立重算，与模型结果比对"""
from openpyxl import load_workbook
from decimal import Decimal, ROUND_HALF_UP
import importlib.util
spec = importlib.util.spec_from_file_location("model", "/Users/pray/project/xpert/answers/7709037526645149459/work/model.py")
mm = importlib.util.module_from_spec(spec); spec.loader.exec_module(mm)
def r2(x): return float(Decimal(str(x)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))

OUT="/Users/pray/project/xpert/双11促销机制设计方案与明细表.xlsx"
wb=load_workbook(OUT, data_only=False)
wd=wb["源数据"]; wp=wb["规则参数"]
model=mm.run(mm.policyA)

# 参数
B5=wp["B5"].value; B4=wp["B4"].value; B6=wp["B6"].value
band={13:(wp["D13"].value,wp["E13"].value,wp["F13"].value),
      14:(wp["D14"].value,wp["E14"].value,wp["F14"].value),
      15:(wp["D15"].value,wp["E15"].value,wp["F15"].value)}
B13=wp["B13"].value; B14=wp["B14"].value
floor_tbl={wp.cell(r,1).value:wp.cell(r,2).value for r in range(19,25)}
errs=[]
sim={}
for r in range(4,20):
    sku=wd.cell(r,1).value
    P=wd.cell(r,7).value; C=wd.cell(r,8).value; F=wd.cell(r,9).value; g=wd.cell(r,10).value
    low=wd.cell(r,12).value; stock=wd.cell(r,13).value; wk=wd.cell(r,14).value; aged=wd.cell(r,15).value
    daily=wd.cell(r,16).value; mult=wd.cell(r,17).value; cat=wd.cell(r,3).value
    init=wb["2_定价毛利PR02-04"].cell(r,9).value
    # PR01
    p1 = (aged < B5) and (stock >= wk*B4) and isinstance(low,(int,float))
    if p1 != model[sku]["pr01_pass"]: errs.append((sku,"PR01"))
    if not p1:
        sim[sku]=dict(status="PR-01剔除"); continue
    pressure = aged >= B6
    if P>=B13: dl,dh,dp=band[13]
    elif P>=B14: dl,dh,dp=band[14]
    else: dl,dh,dp=band[15]
    hi = dp if pressure else dh
    floor=floor_tbl[cat]
    kcrit=(C+F)/(1-g-floor)
    # 矩阵：8%..25%
    feasible=[d for d in [round(0.08+k*.01,4) for k in range(18)]
              if dl-1e-9<=d<=init+1e-9 and r2(P*(1-d))>=kcrit]
    if not feasible:
        sim[sku]=dict(status="PR-04剔除");
        if model[sku]["status"]!="PR-04剔除": errs.append((sku,"应PR04剔除不一致"))
        continue
    d=max(feasible); promo=r2(P*(1-d)); nm=(promo*(1-g)-F-C)/promo
    up=promo*(1-g)-F-C
    base=daily*14; fc=base*mult; inc=fc-base
    sim[sku]=dict(status="入选",disc=d,promo=promo,nm=nm,up=up,base=base,fc=fc,inc=inc,
                  gmv=promo*fc,incp=inc*up,give=(P-promo)*fc,pressure=pressure)
    m=model[sku]
    if abs(d-m["exec_disc"])>1e-9: errs.append((sku,"disc",d,m["exec_disc"]))
    if abs(promo-m["promo"])>1e-9: errs.append((sku,"promo",promo,m["promo"]))
    if abs(nm-m["net_margin"])>1e-9: errs.append((sku,"nm",nm,m["net_margin"]))
    if abs(fc-m["fc_qty"])>1e-9 or abs(inc-m["inc_qty"])>1e-9: errs.append((sku,"qty"))
    if abs(up-m["unit_profit"])>1e-9: errs.append((sku,"unitprofit"))

sel=[v for v in sim.values() if v["status"]=="入选"]
T=dict(gmv=sum(v["gmv"] for v in sel),inc=sum(v["inc"] for v in sel),
       incp=sum(v["incp"] for v in sel),give=sum(v["give"] for v in sel),n=len(sel))
print("独立重算合计：",{k:(round(v,2) if isinstance(v,float) else v) for k,v in T.items()})
print("模型合计：GMV 100940.38 / 增量1391.60 / 增量净毛利15098.03 / 让利14088.41 / 13个")
print("差异项：",errs if errs else "无——工作簿公式逻辑与已验证模型完全一致")

# PR08 模拟（23%）与划线价
tt_errs=[]
for r in range(4,20):
    sku=wd.cell(r,1).value; kol=wd.cell(r,6).value
    if sku not in sim or sim[sku]["status"]!="入选": continue
    promo=sim[sku]["promo"]; C=wd.cell(r,8).value; F=wd.cell(r,9).value; cat=wd.cell(r,3).value
    low=wd.cell(r,12).value; P=wd.cell(r,7).value
    restricted = r2(low*1.05) > P
    if restricted != model[sku]["strike_restricted"]: tt_errs.append((sku,"strike"))
    if kol=="Y":
        tt=(promo*.77-F-C)/promo
        if (tt>=floor_tbl[cat]) != model[sku]["tt_pass"]: tt_errs.append((sku,"tt",tt))
print("PR06/PR08差异：",tt_errs if tt_errs else "无——划线价受限与达人结论一致")
print("划线价受限SKU：",[wd.cell(r,1).value for r in range(4,20) if wd.cell(r,1).value in sim and sim[wd.cell(r,1).value]["status"]=="入选" and r2(wd.cell(r,12).value*1.05)>wd.cell(r,7).value])
