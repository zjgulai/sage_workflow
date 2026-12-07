#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037479512543018 本地化商品规格单位：棉朵BloomBaby 2027Q1美国站新品规格首次本地化。

24个SKU（奶瓶/辅食/洗护/餐具）× Amazon US / 品牌独立站(Shopify US) 两市场：
ml→fl oz、g→oz、cm→in、kg→lb 换算，按市场精度规则舍入，输出
SKU×市场×字段换算表、精度差异清单、不可自动换算与人工处理清单。
与 T3（7709037491399937846 既有导出比对修正）场景区隔：本题为新品首次建规格。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime
from decimal import Decimal, ROUND_HALF_UP
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037479512543018"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
QUARTER = "2027Q1"
AMZ, DTC = "Amazon US", "品牌独立站（Shopify US）"
MARKETS = [AMZ, DTC]
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def dec_round(x, nd):
    return D(x).quantize(Decimal(1).scaleb(-nd), rounding=ROUND_HALF_UP)
def fnum(x):
    return float(dec_round(x, 10))

# ---------- 换算常数（精确定义，分子分母见附件01） ----------
DIV_ML_FLOZ = "29.5735295625"     # 1 US fl oz = 29.5735295625 ml
DIV_G_OZ = "28.349523125"         # 1 oz = 28.349523125 g
DIV_CM_IN = "2.54"                # 1 in = 2.54 cm
DIV_KG_LB = "0.45359237"          # 1 lb = 0.45359237 kg

# ---------- 市场×字段精度规则（小数位，ROUND_HALF_UP） ----------
PREC = {
    AMZ:  {"capacity_floz": 1, "net_weight_oz": 1, "dim_l_in": 1, "dim_w_in": 1,
           "dim_h_in": 1, "pkg_weight_lb": 2, "unit_count": 0},
    DTC:  {"capacity_floz": 2, "net_weight_oz": 2, "dim_l_in": 2, "dim_w_in": 2,
           "dim_h_in": 2, "pkg_weight_lb": 2, "unit_count": 0},
}
UNIT_TXT = {"capacity_floz": "fl oz", "net_weight_oz": "oz", "dim_l_in": "in",
            "dim_w_in": "in", "dim_h_in": "in", "pkg_weight_lb": "lb",
            "unit_count": "count"}
SRC_UNIT = {"volume_ml": "ml", "net_weight_g": "g", "dim_l_cm": "cm",
            "dim_w_cm": "cm", "dim_h_cm": "cm", "gross_kg": "kg",
            "pack_count": "件", "age_zh": "中文年龄段"}
# 字段顺序=明细行序；(字段代码, 字段名称, 源字段key, 换算方式)
FIELDS = [
    ("capacity_floz",  "规格容量",     "volume_ml",   "ml→fl oz"),
    ("net_weight_oz",  "商品净重",     "net_weight_g", "g→oz"),
    ("dim_l_in",       "包装尺寸-长",   "dim_l_cm",    "cm→in"),
    ("dim_w_in",       "包装尺寸-宽",   "dim_w_cm",    "cm→in"),
    ("dim_h_in",       "包装尺寸-高",   "dim_h_cm",    "cm→in"),
    ("pkg_weight_lb",  "包装毛重",     "gross_kg",    "kg→lb"),
    ("unit_count",     "包装件数",     "pack_count",  "直接沿用"),
    ("age_band",       "适用年龄",     "age_zh",      "枚举/文本映射"),
    ("req_check",      "类目必填项",   "docs",        "资料覆盖核对"),
]
FIELD_NAME = {f[0]: f[1] for f in FIELDS}
CONV_DIV = {"capacity_floz": DIV_ML_FLOZ, "net_weight_oz": DIV_G_OZ,
            "dim_l_in": DIV_CM_IN, "dim_w_in": DIV_CM_IN, "dim_h_in": DIV_CM_IN,
            "pkg_weight_lb": DIV_KG_LB, "unit_count": "1"}
# 规格底稿源块列号（A=1..K=11）：sku,name,cat,vol_ml,net_g,pack,age,l,w,h,gross
SRC_COL = {"volume_ml": 4, "net_weight_g": 5, "pack_count": 6, "age_zh": 7,
           "dim_l_cm": 8, "dim_w_cm": 9, "dim_h_cm": 10, "gross_kg": 11}

# ---------- 适用年龄映射（源中文年龄段 → Amazon枚举 / DTC展示文本） ----------
AMZ_AGE_ENUM = {"0-3月龄": "0-3 Months", "6-12月龄": "6-12 Months",
                "3岁以上": "3 Years & Up", "全年龄": "All Ages"}
DTC_AGE_TXT = {"0-3月龄": "0-3 months", "0-6月龄": "0-6 months", "6-12月龄": "6-12 months",
               "6月龄以上": "6+ months", "8月龄以上": "8+ months", "12月龄以上": "12+ months",
               "4月龄以上": "4+ months", "9-12月龄": "9-12 months", "9月龄以上": "9+ months",
               "1岁以上": "1+ years",
               "3岁以上": "3+ years", "全年龄": "All ages", "0-12月龄": "0-12 months",
               "6-24月龄": "6-24 months", "0-3岁": "0-3 years"}
ALL_AGES = sorted(set(AMZ_AGE_ENUM) | set(DTC_AGE_TXT))

# ---------- 类目必填属性（市场×类目 → 必填资料项） ----------
REQ_ATTRS = {
    (AMZ, "奶瓶"): ["材质", "BPA Free声明", "适用年龄", "容量规格", "清洗方式"],
    (AMZ, "辅食"): ["配料表", "过敏原声明", "净含量", "适用年龄", "储存方式"],
    (AMZ, "洗护"): ["成分", "适用年龄", "用量说明", "保质期", "净含量"],
    (AMZ, "餐具"): ["材质", "适用年龄", "清洗方式", "件数规格", "BPA Free声明"],
    (DTC, "奶瓶"): ["材质", "适用年龄", "容量规格"],
    (DTC, "辅食"): ["配料表", "净含量", "适用年龄"],
    (DTC, "洗护"): ["成分", "适用年龄", "净含量"],
    (DTC, "餐具"): ["材质", "适用年龄", "件数规格", "尺寸规格"],
}
CATS = ["奶瓶", "辅食", "洗护", "餐具"]

# ---------- 24个SKU源规格 ----------
# (sku, 品名, 类目, volume_ml, net_weight_g, pack_count, 适用年龄,
#  包装长cm, 宽cm, 高cm, 包装毛重kg, 资料缺口set)
SKUS = [
 ("BB-BF150",  "新生儿奶瓶150ml PPSU",        "奶瓶", 150,  58, 1, "0-3月龄",   15,   5,   5,   0.22, set()),
 ("BB-BF180",  "标准奶瓶180ml PPSU",          "奶瓶", 180,  74, 1, "0-6月龄",   16, 4.5, 4.5,   0.26, set()),
 ("BB-BF240",  "宽口奶瓶240ml PPSU",          "奶瓶", 240,  98, 1, "0-6月龄",   19,   5,   5,    0.3, set()),
 ("BB-BF300",  "大容量奶瓶300ml PPSU",        "奶瓶", 300, 125, 1, "6月龄以上", 21, 5.5, 5.5,   0.36, set()),
 ("BB-BF90",   "旅行奶瓶90ml PPSU",           "奶瓶",  90,  42, 1, "6-24月龄",  12, 3.8, 3.8,   0.16, set()),
 ("BB-BF360",  "超大容量奶瓶360ml PPSU",      "奶瓶", 360, 152, 1, "6-12月龄",  23,   6,   6,   0.44, {"清洗方式"}),
 ("BB-FB-RICE","婴儿高铁米粉300g",            "辅食", None, 300, 1, "6月龄以上",10.5,10.5,  19,   0.52, {"过敏原声明"}),
 ("BB-FB-OAT", "婴儿燕麦米粉400g",            "辅食", None, 400, 1, "8月龄以上",  11,  11,  20,    0.6, set()),
 ("BB-FB-APPLE","苹果泥吸吸袋6×90g",         "辅食", None,  90, 6, "6-12月龄",  24,  16, 4.5,   0.66, set()),
 ("BB-FB-CARROT","胡萝卜泥吸吸袋6×100g",      "辅食", None, 100, 6, "9-12月龄",  24,  16, 4.5,    0.7, set()),
 ("BB-FB-MEAL","牛肉蔬菜辅食餐4×110g",        "辅食", None, 110, 4, "1岁以上",   22,  15,   5,   0.58, {"储存方式"}),
 ("BB-FB-PLUM","西梅泥吸吸袋6×90g",          "辅食", None,  90, 6, "6-12月龄",  24,  16, 4.5,   0.64, set()),
 ("BB-WC-SHAM","婴儿洗发水300ml",             "洗护", 300, None,1, "0-6月龄",    8,   8,  22,    0.4, set()),
 ("BB-WC-BODY","婴儿沐浴露500ml",             "洗护", 500, None,1, "0-6月龄",    9,   9,  25,   0.56, set()),
 ("BB-WC-LOTION","婴儿润肤乳200ml",           "洗护", 200, None,1, "6月龄以上",  7,   7,  18,    0.3, {"用量说明"}),
 ("BB-WC-CREAM","婴儿护臀膏膏体50ml",         "洗护",  50, None,1, "0-3月龄",    4,   4,  10,   0.12, set()),
 ("BB-WC-BATH","婴儿泡泡浴液250ml",           "洗护", 250, None,1, "6-12月龄",   8,   8,  20,   0.34, {"保质期"}),
 ("BB-WC-FOAM","二合一洗发沐浴300ml",         "洗护", 300, None,1, "0-3岁",      9,   9,  23,   0.42, {"成分"}),
 ("BB-TB-CUP250","学饮杯250ml PPSU",          "餐具", 250, 118,1, "6月龄以上",   9,   9,  21,    0.3, set()),
 ("BB-TB-BOWL","硅胶辅食碗300ml",             "餐具", 300,  85,1, "6-12月龄",  15,  15,   6,   0.18, set()),
 ("BB-TB-SPOON","婴儿学吃餐勺2支装",          "餐具", None,  22,2, "4月龄以上",  12,   6,   2,   0.05, set()),
 ("BB-TB-BIB",  "防水围兜2件套",              "餐具", None,  65,2, "0-6月龄",   25,  20,   3,   0.12, {"BPA Free声明"}),
 ("BB-TB-PLATE","分格儿童餐盘",               "餐具", None,  95,1, "9月龄以上",  22,  22, 3.5,   0.22, {"尺寸规格"}),
 ("BB-TB-MAT",  "儿童硅胶餐垫",               "餐具", None, 140,1, "12月龄以上", 45,  30, 0.6,   None, set()),
]
assert len(SKUS) == 24
assert Counter(s[2] for s in SKUS) == {"奶瓶": 6, "辅食": 6, "洗护": 6, "餐具": 6}

# ---------- SKU对象与派生映射 ----------
def sku_obj(row):
    (sku, name, cat, vol, net, pack, age, dl, dw, dh, gross, gaps) = row
    req_amz = [a for a in REQ_ATTRS[(AMZ, cat)] if a in gaps]
    req_dtc = [a for a in REQ_ATTRS[(DTC, cat)] if a in gaps]
    return dict(sku=sku, name=name, cat=cat, vol_ml=vol, net_g=net, pack=pack,
                age=age, dims=(dl, dw, dh), gross=gross, gaps=gaps,
                age_amz=AMZ_AGE_ENUM.get(age, "需人工确认"),
                age_amz_ok=age in AMZ_AGE_ENUM,
                age_dtc=DTC_AGE_TXT[age],
                miss_amz="、".join(req_amz) if req_amz else "通过",
                miss_dtc="、".join(req_dtc) if req_dtc else "通过",
                req_amz=req_amz, req_dtc=req_dtc)
SKUO = [sku_obj(r) for r in SKUS]
assert all(s["age"] in DTC_AGE_TXT for s in SKUO)
AGE_CLEAN = sum(1 for s in SKUO if s["age_amz_ok"])
print("sku=24 age_amz_clean=", AGE_CLEAN, "age_amz_manual=", 24 - AGE_CLEAN)

# ---------- 明细行计算（24×2×9=432） ----------
# status: 已换算 / 不适用 / 不可自动换算 / 核对通过 / 核对缺项
DETAIL = []          # 每行 dict：全部实算值（供断言/统计/公式期望）
POS = {}             # (sku, field_code, market) -> 明细行序号(1-based数据行)
for s in SKUO:
    for mkt in MARKETS:
        for code, fname, skey, how in FIELDS:
            dp = PREC[mkt].get(code, 0)
            rec = dict(sku=s["sku"], name=s["name"], cat=s["cat"], market=mkt,
                       code=code, fname=fname, skey=skey, how=how, dp=dp,
                       src_val=None, src_unit="", factor=None, exact=None,
                       disp=None, disp_txt=None, status="", note="")
            if code == "capacity_floz":
                if s["vol_ml"] is None:
                    rec.update(status="不适用", note="该类目/子类不要求容量字段且源无ml规格")
                else:
                    rec.update(src_val=s["vol_ml"], src_unit="ml", factor=DIV_ML_FLOZ,
                               exact=D(s["vol_ml"]) / D(DIV_ML_FLOZ),
                               disp=dec_round(D(s["vol_ml"]) / D(DIV_ML_FLOZ), dp),
                               status="已换算")
            elif code == "net_weight_oz":
                if s["net_g"] is None:
                    rec.update(status="不可自动换算", src_unit="g",
                               note="洗护液体SKU未录入克重净重，需补录后方可换算")
                else:
                    rec.update(src_val=s["net_g"], src_unit="g", factor=DIV_G_OZ,
                               exact=D(s["net_g"]) / D(DIV_G_OZ),
                               disp=dec_round(D(s["net_g"]) / D(DIV_G_OZ), dp),
                               status="已换算")
            elif code in ("dim_l_in", "dim_w_in", "dim_h_in"):
                idx = {"dim_l_in": 0, "dim_w_in": 1, "dim_h_in": 2}[code]
                v = s["dims"][idx]
                rec.update(src_val=v, src_unit="cm", factor=DIV_CM_IN,
                           exact=D(v) / D(DIV_CM_IN),
                           disp=dec_round(D(v) / D(DIV_CM_IN), dp), status="已换算")
            elif code == "pkg_weight_lb":
                if s["gross"] is None:
                    rec.update(status="不可自动换算", src_unit="kg",
                               note="包装毛重未称重录入，需补录后方可换算")
                else:
                    rec.update(src_val=s["gross"], src_unit="kg", factor=DIV_KG_LB,
                               exact=D(s["gross"]) / D(DIV_KG_LB),
                               disp=dec_round(D(s["gross"]) / D(DIV_KG_LB), dp),
                               status="已换算")
            elif code == "unit_count":
                rec.update(src_val=s["pack"], src_unit="件", factor="1",
                           exact=D(s["pack"]), disp=dec_round(D(s["pack"]), 0),
                           status="已换算", note="件数为整数直接沿用")
            elif code == "age_band":
                rec.update(src_val=s["age"], src_unit="中文年龄段")
                if mkt == AMZ:
                    if s["age_amz_ok"]:
                        rec.update(disp=s["age_amz"], status="已换算",
                                   note="源区间与平台枚举带完全一致")
                    else:
                        rec.update(disp="需人工确认", status="不可自动换算",
                                   note="源年龄段跨多个平台枚举带或为开放区间，无唯一映射")
                else:
                    rec.update(disp=s["age_dtc"], status="已换算",
                               note="独立站自由文本本地化映射")
            elif code == "req_check":
                miss = s["miss_amz"] if mkt == AMZ else s["miss_dtc"]
                gaps = s["req_amz"] if mkt == AMZ else s["req_dtc"]
                if gaps:
                    rec.update(disp="缺项", status="核对缺项",
                               note="缺失资料项：" + "、".join(gaps))
                else:
                    rec.update(disp="通过", status="核对通过", note="必填资料项齐全")
            DETAIL.append(rec)
# 行位登记（数据行从第4行起，行号=索引+4）
for i, rec in enumerate(DETAIL):
    POS[(rec["sku"], rec["code"], rec["market"])] = i + 4
assert len(DETAIL) == 432

# ---------- 精度差异：两市场显示值不一致的数值字段 ----------
PREC_FIELDS = ["capacity_floz", "net_weight_oz", "dim_l_in", "dim_w_in", "dim_h_in"]
PREC_DIFF = []
for s in SKUO:
    for code in PREC_FIELDS:
        a = next(r for r in DETAIL if r["sku"] == s["sku"] and r["code"] == code and r["market"] == AMZ)
        t = next(r for r in DETAIL if r["sku"] == s["sku"] and r["code"] == code and r["market"] == DTC)
        if a["status"] == "已换算" and t["status"] == "已换算":
            diff = t["disp"] - a["disp"]
            if abs(diff) > D("0.0000000001"):
                PREC_DIFF.append(dict(sku=s["sku"], name=s["name"], code=code,
                                      fname=FIELD_NAME[code], src_val=a["src_val"],
                                      src_unit=a["src_unit"], amz=a["disp"], dtc=t["disp"],
                                      diff=diff, amz_row=POS[(s["sku"], code, AMZ)],
                                      dtc_row=POS[(s["sku"], code, DTC)]))
# ---------- 人工处理清单：不可自动换算 + 核对缺项 ----------
MANUAL = []
for rec in DETAIL:
    if rec["status"] == "不可自动换算":
        if rec["code"] == "age_band":
            cat = "枚举映射不唯一"
            act = "由跨境运营按类目主档人工确认Amazon月龄枚举带，或拆分刊登变体"
            pri = "P1"
        else:
            cat = "源数据缺失"
            act = "补录商品净重/包装毛重源数据后重跑换算，未补录前不得上架"
            pri = "P0"
        MANUAL.append(dict(sku=rec["sku"], name=rec["name"], market=rec["market"],
                           code=rec["code"], fname=rec["fname"], cat=cat,
                           evidence=rec["src_val"] if rec["src_val"] is not None else "—",
                           src_unit=rec["src_unit"], act=act, pri=pri))
    elif rec["status"] == "核对缺项":
        MANUAL.append(dict(sku=rec["sku"], name=rec["name"], market=rec["market"],
                           code=rec["code"], fname=rec["fname"], cat="必填项资料缺口",
                           evidence=rec["note"].replace("缺失资料项：", ""),
                           src_unit="—", act="补齐对应资质/成分/说明文件后复核必填项", pri="P1"))
MANUAL.sort(key=lambda r: (r["pri"], r["sku"], r["market"], r["code"]))

# ---------- 汇总断言 ----------
CNT_STATUS = Counter(r["status"] for r in DETAIL)
assert len(DETAIL) == 432 == 24 * 2 * 9
assert sum(CNT_STATUS.values()) == 432
CONV_N = CNT_STATUS["已换算"]; NA_N = CNT_STATUS["不适用"]; NC_N = CNT_STATUS["不可自动换算"]
RP_N = CNT_STATUS["核对通过"]; RF_N = CNT_STATUS["核对缺项"]
assert CONV_N + NA_N + NC_N + RP_N + RF_N == 432
# 每市场行数=216
for mkt in MARKETS:
    assert sum(1 for r in DETAIL if r["market"] == mkt) == 216
# 换算正确性抽查（独立 Decimal 复算）
def chk(sku, code, mkt):
    r = next(x for x in DETAIL if x["sku"] == sku and x["code"] == code and x["market"] == mkt)
    assert r["status"] == "已换算", (sku, code, mkt, r["status"])
    return r
# 240ml→fl oz: 240/29.5735295625=8.11536.. → amz 8.1 / dtc 8.45? 验证
r = chk("BB-BF240", "capacity_floz", AMZ);   assert r["disp"] == dec_round(D(240)/D(DIV_ML_FLOZ),1) == D("8.1")
r = chk("BB-BF240", "capacity_floz", DTC);   assert r["disp"] == dec_round(D(240)/D(DIV_ML_FLOZ),2) == D("8.12")
r = chk("BB-FB-APPLE","net_weight_oz", AMZ); assert r["disp"] == dec_round(D(90)/D(DIV_G_OZ),1)
r = chk("BB-TB-MAT",  "dim_l_in", AMZ);      assert r["src_val"] == 45 and r["disp"] == dec_round(D(45)/D(DIV_CM_IN),1)
# 不可自动换算计数核对
assert NC_N == sum(1 for r in DETAIL if r["status"] == "不可自动换算")
assert len(MANUAL) == NC_N + RF_N
assert len(PREC_DIFF) > 0
print("detail=432 conv=", CONV_N, "na=", NA_N, "nonconv=", NC_N,
      "req_pass=", RP_N, "req_fail=", RF_N)
print("precision_diff_rows=", len(PREC_DIFF), "manual_rows=", len(MANUAL))
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, NUM3, INT, TXT = '0.00', '0.000', '#,##0', '@'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error
# ---------- attachments ----------
# 附件01：新品上架任务书与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"任务书",f"{ENTITY} · {QUARTER}美国站新品规格本地化任务书",["项目","内容"],[
 ["项目名称",f"{ENTITY} {QUARTER}美国站新品规格首次本地化"],
 ["品牌主体",f"{COMPANY}（品牌：{ENTITY}）"],
 ["上架市场","Amazon US（美国亚马逊）与品牌独立站（Shopify US，美元结算）"],
 ["新品范围","奶瓶/辅食/洗护/餐具4类共24个SKU，首次上架，无既有本地化规格可沿用"],
 ["源规格口径","中国ERP源规格：容量ml、净重g、包装尺寸cm、包装毛重kg、包装件数、适用年龄（中文年龄段）"],
 ["换算方向","ml→fl oz、g→oz、cm→in、kg→lb；件数与适用年龄为枚举/文本映射，非算术换算"],
 ["舍入规则","全部数值换算采用ROUND_HALF_UP按目标市场精度位数舍入；保留全精度值与舍入值两层供复核"],
 ["交付物","新品规格本地化换算表.xlsx（SKU×市场×字段换算表+精度差异+人工处理清单）"],
 ["边界说明","本题为新品首次建规格，不做既有导出比对修正；既有listing导出纠错属另一任务范围"],
 ["统计闭合口径","24SKU×2市场×9字段=432行明细；各状态计数合计=432；精度差异与人工处理清单计数与明细状态一一对应；勾稽差必须为0"]],
 [30,110])
sheet_table(wb,"换算常数与舍入",f"{ENTITY} · 公制-英制换算常数与舍入规则",["换算项","换算公式（源值÷除数）","除数定义","舍入方式","精度按市场"],[
 ["容量 ml→fl oz","fl oz = ml ÷ 29.5735295625","1 US fl oz = 29.5735295625 ml（美制液量盎司）","ROUND_HALF_UP","Amazon 1位 / 独立站 2位"],
 ["净重 g→oz","oz = g ÷ 28.349523125","1 oz = 28.349523125 g（常衡盎司）","ROUND_HALF_UP","Amazon 1位 / 独立站 2位"],
 ["尺寸 cm→in","in = cm ÷ 2.54","1 in = 2.54 cm（精确）","ROUND_HALF_UP","Amazon 1位 / 独立站 2位"],
 ["毛重 kg→lb","lb = kg ÷ 0.45359237","1 lb = 0.45359237 kg（精确）","ROUND_HALF_UP","两市场均2位"],
 ["包装件数","直接沿用整数","—","整数","两市场均整数"],
 ["适用年龄","枚举/文本映射，非算术换算","见附件04映射表","—","—"]],
 [22,40,52,16,34])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合与勾稽要求",["核验项","口径","闭合要求"],[
 ["明细总行数","24SKU×2市场×9字段","=432行，逐市场216行"],
 ["状态互斥","已换算/不适用/不可自动换算/核对通过/核对缺项五态互斥","五态合计=432"],
 ["换算正确性","显示值=ROUND(源值÷除数,市场精度)","抽查行与独立复算差=0"],
 ["精度差异","两市场同字段显示值不一致的数值字段","清单行数=明细中差异格数，一一对应"],
 ["人工处理","不可自动换算格+核对缺项格","清单行数=两类格数之和"],
 ["单位展示","fl oz（容量）与oz（重量）不混用；公制单位不出现在美国市场字段","逐行核对"],
 ["勾稽","所有分项合计=总计，差异=0","金额/计数勾稽差=0"]],
 [20,64,52])
wb.save(os.path.join(ATT,"附件01_新品上架任务书与口径.xlsx"))

# 附件02：SKU源规格主数据
wb=openpyxl.Workbook(); wb.remove(wb.active)
src_rows=[[s["sku"],s["name"],s["cat"],
           s["vol_ml"] if s["vol_ml"] is not None else "—",
           s["net_g"] if s["net_g"] is not None else "—",
           s["pack"],s["age"],s["dims"][0],s["dims"][1],s["dims"][2],
           s["gross"] if s["gross"] is not None else "—"] for s in SKUO]
sheet_table(wb,"SKU源规格",f"{ENTITY} · 24个新品SKU中国源规格主数据（{QUARTER}美国站）",
 ["SKU编码","品名","类目","规格容量ml","商品净重g","包装件数","适用年龄","包装长cm","包装宽cm","包装高cm","包装毛重kg"],
 src_rows,[13,26,8,12,12,10,12,10,10,10,12],{4:'0',5:'0',8:'0.0',9:'0.0',10:'0.0',11:'0.00'},
 ["规格容量ml：奶瓶/洗护液体/杯碗型餐具填写，无容量规格填—；商品净重g：单件净重（每个最小售卖单位），洗护液体未录入克重填—；包装件数：零售包装内件数；包装尺寸cm：零售包装长×宽×高；包装毛重kg：整包毛重，未称重填—。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 源规格字段口径",["字段","口径","单位","说明"],[
 ["规格容量ml","商品标称容量/净含量体积","ml","奶瓶、洗护液体、杯/碗型餐具适用；辅食与非杯碗餐具无此规格"],
 ["商品净重g","单件商品净重（不含运输包装）","g","辅食为单袋/单罐净含量；洗护液体按ml管理未录克重"],
 ["包装件数","零售包装内含最小售卖单位数","件","整数，如吸吸袋6×90g记6、餐勺2支装记2"],
 ["适用年龄","中国ERP中文年龄段","文本","如0-3月龄、6月龄以上、1岁以上、0-3岁、全年龄"],
 ["包装尺寸cm","零售包装外箱/吊卡包装长×宽×高","cm","三边独立记录，cm→in逐边换算"],
 ["包装毛重kg","整包（含内含物与包装）毛重","kg","用于运费与刊登package weight；未称重SKU标—"]],
 [16,44,10,72])
wb.save(os.path.join(ATT,"附件02_SKU源规格主数据.xlsx"))

# 附件03：市场字段模板
wb=openpyxl.Workbook(); wb.remove(wb.active)
field_rows=[]
for mkt in MARKETS:
    for code,fname,skey,how in FIELDS:
        req = "必填" if code != "capacity_floz" else "按类目/子类"
        if code == "capacity_floz": note="奶瓶/洗护/杯碗型餐具必填；辅食与勺/围兜/盘/垫不适用"
        elif code == "net_weight_oz": note="全类目必填；洗护液体源缺克重需补录"
        elif code == "unit_count": note="全类目必填，整数件数"
        elif code == "age_band": note = "Amazon按枚举带映射；独立站自由文本；源区间与枚举不一致需人工确认" if mkt==AMZ else "独立站展示文本，中文年龄段→英文展示"
        elif code == "req_check": note="按附件04类目必填项逐项核对资料覆盖"
        else: note="全类目必填，包装三边尺寸"
        field_rows.append([mkt,code,fname,skey,UNIT_TXT.get(code,"—"),how,PREC[mkt].get(code,"—"),req,note])
sheet_table(wb,"市场字段模板",f"{ENTITY} · Amazon US与品牌独立站规格字段模板",["市场","字段代码","字段名称","源字段","目标单位","换算方式","精度位数","是否必填","适用说明"],
 field_rows,[16,16,14,16,10,14,10,10,64],{7:'0'},
 ["精度位数为该市场对应该字段的目标小数位（ROUND_HALF_UP）；容量单位fl oz与重量单位oz不可混用；尺寸in、毛重lb为美国市场惯例单位。"])
sheet_table(wb,"类目适用矩阵",f"{ENTITY} · 类目×字段适用矩阵",["类目","容量capacity","净重net_weight","尺寸dims","毛重pkg_weight","件数unit_count","年龄age_band","必填项req_check"],
 [["奶瓶","必填","必填","必填","必填","必填","必填","必填"],
  ["辅食","不适用(固体按重量)","必填","必填","必填","必填","必填","必填"],
  ["洗护","必填(液体ml)","必填","必填","必填","必填","必填","必填"],
  ["餐具-杯/碗","必填","必填","必填","必填","必填","必填","必填"],
  ["餐具-勺/围兜/盘/垫","不适用","必填","必填","必填","必填","必填","必填"]],
 [16,22,16,10,14,12,12,14],
 notes=["容量字段：辅食为固体按净重计量、非杯碗餐具无容量规格，标不适用；洗护液体以ml为规格容量。"])
wb.save(os.path.join(ATT,"附件03_市场字段模板.xlsx"))

# 附件04：类目必填项与适用年龄映射
wb=openpyxl.Workbook(); wb.remove(wb.active)
req_rows=[[mkt,cat,"、".join(REQ_ATTRS[(mkt,cat)])] for mkt in MARKETS for cat in CATS]
sheet_table(wb,"类目必填项",f"{ENTITY} · 市场×类目必填资料项",["市场","类目","必填资料项"],req_rows,[16,10,80],
 notes=["必填资料项为刊登上架前必须具备的商品资料；SKU资料覆盖见本附件末表，缺项须在交付物中逐项标注。"])
age_rows=[]
for age in ALL_AGES:
    amz = AMZ_AGE_ENUM.get(age)
    age_rows.append([age, amz if amz else "需人工确认",
                     "唯一映射" if amz else "跨枚举带/开放区间，无唯一映射",
                     DTC_AGE_TXT[age]])
sheet_table(wb,"适用年龄映射",f"{ENTITY} · 适用年龄源值→市场映射表",["源年龄段","Amazon枚举","映射状态","独立站展示文本"],age_rows,
 [14,16,40,16],
 notes=["Amazon枚举带：0-3 Months/3-6 Months/6-12 Months/1-2 Years/2-3 Years/3 Years & Up/All Ages；源区间与枚举带完全一致才可自动映射，否则列入人工处理。"])
cov_rows=[]
for s in SKUO:
    for mkt in MARKETS:
        req = REQ_ATTRS[(mkt, s["cat"])]
        has = [a for a in req if a not in s["gaps"]]
        cov_rows.append([s["sku"],s["name"],mkt,s["cat"],"、".join(has) if has else "无"])
sheet_table(wb,"SKU资料覆盖",f"{ENTITY} · 24SKU×2市场必填资料覆盖（已具备项）",
 ["SKU编码","品名","市场","类目","已具备必填资料项"],cov_rows,[13,26,16,8,80],
 notes=["已具备必填资料项=该市场类目必填项中SKU已具备资料的子集；必填项−已具备项=缺项，交付物逐项核对。"])
wb.save(os.path.join(ATT,"附件04_类目必填项与适用年龄映射.xlsx"))

# 附件05：精度舍入与单位展示规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
prec_rows=[]
for mkt in MARKETS:
    for code,fname,skey,how in FIELDS:
        if code in ("age_band","req_check"): continue
        prec_rows.append([mkt,code,fname,PREC[mkt].get(code,0),"ROUND_HALF_UP",
                          UNIT_TXT.get(code,"—"),"fl oz" if code=="capacity_floz" else ("oz" if code=="net_weight_oz" else ("in" if code.startswith("dim") else "lb"))])
sheet_table(wb,"精度规则",f"{ENTITY} · 市场×字段精度与舍入规则",["市场","字段代码","字段名称","小数位","舍入方式","目标单位","单位类别"],
 prec_rows,[16,16,14,10,16,10,10],
 notes=["小数位=目标显示值保留小数位数；单位类别区分容量fl oz与重量oz，二者不可混用；毛重lb两市场同为2位。"])
sheet_table(wb,"单位展示规范",f"{ENTITY} · 美国市场单位展示规范",["项目","规范","禁止"],[
 ["容量单位","一律fl oz（fluid ounce），如8.5 fl oz","不得写oz、floz、液量盎司等变体"],
 ["重量单位","商品净重用oz（avoirdupois ounce），毛重用lb","oz与fl oz不得混用；不得把ml/g残留在美国字段"],
 ["尺寸单位","长宽高各自in，两位/一位小数按市场精度","不得残留cm"],
 ["毛重单位","lb，两位小数","不得残留kg"],
 ["件数单位","count/整数件数","不得写pcs/个等中文单位"],
 ["年龄单位","月龄换算为months、岁换算为years或按枚举","不得残留月龄/岁中文单位"],
 ["显示格式","数值+空格+单位，如8.45 fl oz、0.66 lb","不得千分位、不得科学计数法"]],
 [14,64,44])
sheet_table(wb,"校验规则",f"{ENTITY} · 上架前规格校验规则",["校验项","规则","判定"],[
 ["公制残留","美国市场字段值与单位中不得出现ml/g/cm/kg","出现即判失败"],
 ["单位混用","容量字段单位必须fl oz、重量字段必须oz/lb","oz与fl oz混用即判失败"],
 ["精度符合","显示值小数位=该市场规则位数","超位或不足位即判失败"],
 ["舍入方式","所有舍入ROUND_HALF_UP","四舍五入以外方式即判失败"],
 ["必填完整","类目必填项逐项有值或标注缺项","必填缺项未标注即判失败"],
 ["枚举唯一","适用年龄映射必须唯一","跨枚举带未标人工确认即判失败"],
 ["勾稽闭合","明细状态合计=总行数、差异清单一一对应","不闭合即判失败"]],
 [14,64,44])
wb.save(os.path.join(ATT,"附件05_精度舍入与单位展示规则.xlsx"))
print("attachments saved")
# ---------- deliverable ----------
DET_SHEET = "字段换算明细"
SRC_SNAP = "'规格底稿'!$A$17:$K$40"     # 源规格快照24行
MAP_SNAP = "'规格底稿'!$A$45:$E$68"     # 映射快照24行
SKOM = {s["sku"]: s for s in SKUO}
NUM_CODES = {"capacity_floz","net_weight_oz","dim_l_in","dim_w_in","dim_h_in","pkg_weight_lb","unit_count"}

def disp_text(disp):
    f = float(disp)
    return str(int(f)) if f.is_integer() else str(f)

def det_row_vals(rec, r):
    """返回明细行17个单元格值（公式tuple或字面量），列A..Q。
    A键 B SKU C品名 D市场 E字段代码 F字段名 G源值 H源单位 I换算系数 J全精度
    K精度 L舍入 M显示值 N目标单位 O单位展示 P状态 Q差异说明"""
    sku, mkt, code = rec["sku"], rec["market"], rec["code"]
    s = SKOM[sku]
    vals = [None]*17
    vals[0] = (f'=B{r}&"|"&D{r}&"|"&E{r}', f'{sku}|{mkt}|{code}')
    vals[1] = sku
    vals[2] = (f"=VLOOKUP($B{r},{SRC_SNAP},2,FALSE)", rec["name"])
    vals[3] = mkt
    vals[4] = code
    vals[5] = rec["fname"]
    vals[15] = rec["status"]
    vals[16] = rec["note"] or ""
    if rec["status"] == "已换算" and code in NUM_CODES:
        col = SRC_COL[rec["skey"]]
        vals[6] = (f"=VLOOKUP($B{r},{SRC_SNAP},{col},FALSE)", float(rec["src_val"]))
        vals[7] = rec["src_unit"]
        vals[8] = f"÷{CONV_DIV[code]}" if code != "unit_count" else "—"
        if code == "unit_count":
            vals[9] = (f"=G{r}", float(rec["exact"]))
        else:
            vals[9] = (f"=G{r}/{CONV_DIV[code]}", float(rec["exact"]))
        vals[10] = rec["dp"]
        vals[11] = "ROUND_HALF_UP"
        vals[12] = (f"=ROUND(J{r},K{r})", float(rec["disp"]))
        vals[13] = UNIT_TXT[code]
        vals[14] = (f'=M{r}&" "&N{r}', f'{disp_text(rec["disp"])} {UNIT_TXT[code]}')
    elif rec["status"] == "不适用":
        vals[6] = "不适用"; vals[9] = "不适用"; vals[12] = "不适用"; vals[14] = "不适用"
        vals[7] = "—"; vals[8] = "—"; vals[10] = "—"; vals[11] = "—"; vals[13] = "—"
    elif rec["status"] == "不可自动换算":
        if code == "age_band":
            vals[6] = (f"=VLOOKUP($B{r},{SRC_SNAP},7,FALSE)", rec["src_val"])
            vals[7] = "中文年龄段"
            mc = 2 if mkt == AMZ else 3
            vals[12] = (f"=VLOOKUP($B{r},{MAP_SNAP},{mc},FALSE)", rec["disp"])
            vals[13] = "枚举" if mkt == AMZ else "文本"
            vals[14] = (f"=M{r}", rec["disp"])
        else:
            vals[6] = "未录入"; vals[7] = rec["src_unit"]
            vals[12] = "—"; vals[13] = UNIT_TXT.get(code, "—"); vals[14] = "—"
        vals[8] = "—"; vals[9] = "—"; vals[10] = "—"; vals[11] = "—"
    elif code == "age_band":
        vals[6] = (f"=VLOOKUP($B{r},{SRC_SNAP},7,FALSE)", rec["src_val"])
        vals[7] = "中文年龄段"
        mc = 2 if mkt == AMZ else 3
        vals[12] = (f"=VLOOKUP($B{r},{MAP_SNAP},{mc},FALSE)", rec["disp"])
        vals[13] = "枚举" if mkt == AMZ else "文本"
        vals[14] = (f"=M{r}", rec["disp"])
        vals[8] = "—"; vals[9] = "—"; vals[10] = "—"; vals[11] = "—"
    elif code == "req_check":
        mc = 4 if mkt == AMZ else 5
        vals[12] = (f'=IF(VLOOKUP($B{r},{MAP_SNAP},{mc},FALSE)="通过","通过","缺项")', rec["disp"])
        miss_raw = s["miss_amz"] if mkt == AMZ else s["miss_dtc"]
        vals[14] = (f"=VLOOKUP($B{r},{MAP_SNAP},{mc},FALSE)", miss_raw)
        vals[13] = "核对"
        vals[6] = "—"; vals[7] = "—"; vals[8] = "—"; vals[9] = "—"; vals[10] = "—"; vals[11] = "—"
    return vals

wb=openpyxl.Workbook(); wb.remove(wb.active)

# ===== 换算总览 =====
ws=wb.create_sheet("换算总览")
ws.cell(1,1,f"{ENTITY} · {QUARTER}美国站新品规格本地化换算表").font=TF; ws.merge_cells("A1:D1")
ws.cell(3,1,"市场：Amazon US / 品牌独立站（Shopify US）；源规格：ml/g/cm/kg；换算：ml→fl oz、g→oz、cm→in、kg→lb；舍入：ROUND_HALF_UP按市场精度").font=NF
ws.merge_cells("A3:D3")
for j,h in enumerate(["参数","取值","参数","取值"],1): pass
put(ws,5,1,"上架季度",bold=True); put(ws,5,2,QUARTER)
put(ws,6,1,"新品SKU数",bold=True); put(ws,6,2,("=COUNTA('规格底稿'!A17:A40)",24))
put(ws,7,1,"上架市场数",bold=True); put(ws,7,2,2)
put(ws,8,1,"字段类型数",bold=True); put(ws,8,2,9)
put(ws,9,1,"明细总行数",bold=True); put(ws,9,2,("=COUNTA('字段换算明细'!A4:A435)",432))
conv_rows=[("容量 ml→fl oz",DIV_ML_FLOZ,"ROUND_HALF_UP","1位 / 2位"),
           ("净重 g→oz",DIV_G_OZ,"ROUND_HALF_UP","1位 / 2位"),
           ("尺寸 cm→in",DIV_CM_IN,"ROUND_HALF_UP","1位 / 2位"),
           ("毛重 kg→lb",DIV_KG_LB,"ROUND_HALF_UP","2位 / 2位")]
for i,(a,b,c,d) in enumerate(conv_rows):
    put(ws,11+i,1,a); put(ws,11+i,2,b); put(ws,11+i,3,c); put(ws,11+i,4,d)
put(ws,16,1,"结果摘要",bold=True); ws.merge_cells("A16:D16")
sum_refs=[("已换算",5),("不适用",6),("不可自动换算",7),("核对通过",8),("核对缺项",9)]
sum_exp={"已换算":CONV_N,"不适用":NA_N,"不可自动换算":NC_N,"核对通过":RP_N,"核对缺项":RF_N}
for i,(nm,sr) in enumerate(sum_refs):
    put(ws,17+i,1,nm); put(ws,17+i,2,(f"='统计与核验'!B{sr}",sum_exp[nm]))
put(ws,22,1,"精度差异清单行数",bold=True); put(ws,22,2,("='统计与核验'!B12",len(PREC_DIFF)))
put(ws,23,1,"人工处理清单行数",bold=True); put(ws,23,2,("='统计与核验'!B13",len(MANUAL)))
put(ws,25,1,"说明：明细行=SKU×市场×字段；状态五态互斥；精度差异=两市场同字段显示值不一致的数值字段；人工处理=不可自动换算+核对缺项。",bold=False).font=NF
ws.merge_cells("A25:D25")
autowidth(ws,[22,16,16,16,30,30,30,30]); wrap_all(ws,1)

# ===== 规格底稿 =====
ws=wb.create_sheet("规格底稿")
ws.cell(1,1,f"{ENTITY} · 源规格与映射底稿快照（公式唯一数据源）").font=TF; ws.merge_cells("A1:E1")
ws.cell(3,1,"源规格快照取自附件02；映射快照取自附件04类目必填项与适用年龄映射；miss列=必填项−已具备项，无缺项记“通过”。").font=NF
ws.merge_cells("A3:E3")
src_head=["SKU编码","品名","类目","规格容量ml","商品净重g","包装件数","适用年龄","包装长cm","包装宽cm","包装高cm","包装毛重kg"]
for j,h in enumerate(src_head,1): put(ws,16,j,h,bold=True,fill=HDR)
ws.row_dimensions[16].height=30
def wv(v):
    return "—" if v is None else v
for i,s in enumerate(SKUO):
    r=17+i
    row=[s["sku"],s["name"],s["cat"],wv(s["vol_ml"]),wv(s["net_g"]),s["pack"],s["age"],
         s["dims"][0],s["dims"][1],s["dims"][2],wv(s["gross"])]
    fmts={4:'0',5:'0',8:'0.0',9:'0.0',10:'0.0',11:'0.00'}
    for j,v in enumerate(row,1): put(ws,r,j,v,fmt=fmts.get(j))
put(ws,42,1,"映射快照（适用年龄→市场枚举/文本；必填项缺项）",bold=True); ws.merge_cells("A42:E42")
map_head=["SKU编码","Amazon年龄枚举","独立站年龄文本","Amazon缺项","独立站缺项"]
for j,h in enumerate(map_head,1): put(ws,44,j,h,bold=True,fill=HDR)
ws.row_dimensions[44].height=30
for i,s in enumerate(SKUO):
    r=45+i
    for j,v in enumerate([s["sku"],s["age_amz"],s["age_dtc"],s["miss_amz"],s["miss_dtc"]],1):
        put(ws,r,j,v)
autowidth(ws,[13,26,8,12,12,10,12,10,10,10,12,14,14,20,20]); wrap_all(ws,1); ws.freeze_panes="A17"

# ===== 字段换算明细 =====
ws=wb.create_sheet(DET_SHEET)
ws.cell(1,1,f"{ENTITY} · SKU×市场×字段换算明细（{len(DETAIL)}行=24SKU×2市场×9字段）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=17)
ws.cell(2,1,"键=SKU|市场|字段代码；源值/全精度/显示值经规格底稿VLOOKUP复算；状态五态互斥。").font=NF
ws.merge_cells("A2:Q2")
det_head=["键","SKU编码","品名","市场","字段代码","字段名称","源值","源单位","换算系数","全精度值","目标精度","舍入方式","市场显示值","目标单位","单位展示","状态","差异说明"]
for j,h in enumerate(det_head,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,rec in enumerate(DETAIL):
    r=4+i
    vals=det_row_vals(rec,r)
    fmts={10:'0.000000',11:'0'}
    for j,v in enumerate(vals,1):
        put(ws,r,j,v,fmt=fmts.get(j))
autowidth(ws,[26,12,24,16,14,12,10,8,12,14,8,14,14,10,18,12,52]); wrap_all(ws,1); ws.freeze_panes="A4"
print("detail sheet rows:",len(DETAIL))
# ===== 精度差异清单 =====
CODE_SKEY = {f[0]: f[2] for f in FIELDS}
ws=wb.create_sheet("精度差异清单")
ws.cell(1,1,f"{ENTITY} · 两市场同字段显示值不一致的数值字段（{len(PREC_DIFF)}行）").font=TF
ws.merge_cells("A1:K1")
ws.cell(2,1,"判定口径：Amazon与独立站对同一源值按各自精度规则舍入后显示值不同即列入；差异=独立站显示值−Amazon显示值。").font=NF
ws.merge_cells("A2:K2")
pd_head=["SKU编码","品名","字段代码","字段名称","源值","源单位","Amazon显示值","独立站显示值","市场差异","判定","说明"]
for j,h in enumerate(pd_head,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,d in enumerate(PREC_DIFF):
    r=4+i
    col=SRC_COL[CODE_SKEY[d["code"]]]
    vals=[d["sku"],
          (f"=VLOOKUP($A{r},'规格底稿'!$A$17:$K$40,2,FALSE)",d["name"]),
          d["code"],d["fname"],
          (f"=VLOOKUP($A{r},'规格底稿'!$A$17:$K$40,{col},FALSE)",float(d["src_val"])),
          d["src_unit"],
          (f"='字段换算明细'!M{d['amz_row']}",float(d["amz"])),
          (f"='字段换算明细'!M{d['dtc_row']}",float(d["dtc"])),
          (f"=H{r}-G{r}",float(d["diff"])),
          (f'=IF(ABS(I{r})<0.0000001,"一致","差异")',"差异"),
          "两市场精度规则不同（Amazon 1位 / 独立站 2位），属预期差异需按市场分别展示"]
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=NUM2 if j in (7,8,9) else None)
autowidth(ws,[13,24,14,12,10,8,14,14,12,8,56]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 人工处理清单 =====
ws=wb.create_sheet("人工处理清单")
ws.cell(1,1,f"{ENTITY} · 不可自动换算与核对缺项人工处理清单（{len(MANUAL)}行）").font=TF
ws.merge_cells("A1:J1")
ws.cell(2,1,"范围=明细中状态为「不可自动换算」或「核对缺项」的全部行；优先级P0=源数据缺失阻断上架，P1=枚举映射/资料缺口需人工确认。").font=NF
ws.merge_cells("A2:J2")
mn_head=["序号","SKU编码","品名","市场","字段代码","字段名称","原因分类","证据/缺项","处置建议","优先级"]
for j,h in enumerate(mn_head,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,m in enumerate(MANUAL):
    r=4+i
    for j,v in enumerate([i+1,m["sku"],m["name"],m["market"],m["code"],m["fname"],
                           m["cat"],m["evidence"],m["act"],m["pri"]],1):
        put(ws,r,j,v)
autowidth(ws,[6,13,24,16,14,12,16,30,56,8]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 市场字段规则 =====
ws=wb.create_sheet("市场字段规则")
ws.cell(1,1,f"{ENTITY} · 市场×字段本地化规则速查").font=TF
ws.merge_cells("A1:H1")
ws.cell(2,1,"精度=目标显示值小数位（ROUND_HALF_UP）；age_band与req_check为枚举/文本映射与资料核对，不参与数值舍入。").font=NF
ws.merge_cells("A2:H2")
mr_head=["市场","字段代码","字段名称","源单位","目标单位","精度位数","舍入方式","单位展示"]
for j,h in enumerate(mr_head,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
i=4
for mkt in MARKETS:
    for code,fname,skey,how in FIELDS:
        if code in ("age_band","req_check"): continue
        put(ws,i,1,mkt); put(ws,i,2,code); put(ws,i,3,fname)
        put(ws,i,4,SRC_UNIT.get(skey,"—")); put(ws,i,5,UNIT_TXT.get(code,"—"))
        put(ws,i,6,PREC[mkt].get(code,0),fmt='0'); put(ws,i,7,"ROUND_HALF_UP")
        put(ws,i,8,f"数值+空格+{UNIT_TXT.get(code,'—')}")
        i+=1
for mkt in MARKETS:
    put(ws,i,1,mkt); put(ws,i,2,"age_band"); put(ws,i,3,"适用年龄")
    put(ws,i,4,"中文年龄段"); put(ws,i,5,"枚举" if mkt==AMZ else "自由文本")
    put(ws,i,6,"—"); put(ws,i,7,"枚举/文本映射"); put(ws,i,8,"映射见规格底稿")
    i+=1
    put(ws,i,1,mkt); put(ws,i,2,"req_check"); put(ws,i,3,"类目必填项")
    put(ws,i,4,"—"); put(ws,i,5,"通过/缺项"); put(ws,i,6,"—")
    put(ws,i,7,"资料覆盖核对"); put(ws,i,8,"缺项列示资料项")
    i+=1
autowidth(ws,[16,14,12,12,14,10,16,26]); wrap_all(ws,1); ws.freeze_panes="A4"

# ===== 统计与核验 =====
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与勾稽核验").font=TF
ws.merge_cells("A1:D1")
ws.cell(2,1,"所有分项合计必须等于总计，勾稽差必须为0；明细状态五态互斥。").font=NF
ws.merge_cells("A2:D2")
for j,h in enumerate(["核验项","公式结果","期望值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
stat_rows=[
 ("明细总行数(24SKU×2市场×9字段)",f"=COUNTA('字段换算明细'!A4:A435)",432,"24×2×9"),
 ("已换算",f'=COUNTIF(\'字段换算明细\'!P4:P435,"已换算")',CONV_N,"数值换算+枚举/文本成功映射"),
 ("不适用",f'=COUNTIF(\'字段换算明细\'!P4:P435,"不适用")',NA_N,"类目不要求且源无规格"),
 ("不可自动换算",f'=COUNTIF(\'字段换算明细\'!P4:P435,"不可自动换算")',NC_N,"源缺失或枚举不唯一"),
 ("核对通过",f'=COUNTIF(\'字段换算明细\'!P4:P435,"核对通过")',RP_N,"必填资料项齐全"),
 ("核对缺项",f'=COUNTIF(\'字段换算明细\'!P4:P435,"核对缺项")',RF_N,"必填资料项缺失"),
 ("状态合计", "=SUM(B5:B9)",432,"五态互斥合计"),
 ("状态勾稽差","=B10-432",0,"必须=0"),
 ("精度差异清单行数",f"=COUNTA('精度差异清单'!A4:A{3+len(PREC_DIFF)})",len(PREC_DIFF),"两市场显示值不一致的数值字段格数"),
 ("人工处理清单行数",f"=COUNTA('人工处理清单'!A4:A{3+len(MANUAL)})",len(MANUAL),"不可自动换算+核对缺项"),
 ("人工处理勾稽差","=B13-(B7+B9)",0,"人工清单=两类状态格数之和，必须=0"),
]
for i,(name,fml,exp,note) in enumerate(stat_rows,4):
    put(ws,i,1,name); put(ws,i,2,(fml,exp)); put(ws,i,3,exp); put(ws,i,4,note)
# 抽查复算块
ws.cell(16,1,"抽查复算（明细显示值 vs 独立公式重算，差异必须=0）").font=TF
ws.merge_cells("A16:D16")
for j,h in enumerate(["抽查项","明细显示值","独立复算值","差异"],1): put(ws,17,j,h,bold=True,fill=HDR)
SKIDX={s["sku"]:i for i,s in enumerate(SKUO)}
SPOTS=[("BB-BF240","capacity_floz",AMZ,"奶瓶容量ml→fl oz"),
       ("BB-FB-APPLE","net_weight_oz",AMZ,"辅食净重g→oz"),
       ("BB-TB-MAT","dim_l_in",AMZ,"餐垫长cm→in"),
       ("BB-BF240","pkg_weight_lb",DTC,"奶瓶毛重kg→lb(独立站)"),
       ("BB-FB-APPLE","unit_count",AMZ,"辅食件数直接沿用"),
       ("BB-BF150","age_band",AMZ,"奶瓶适用年龄枚举映射")]
for i,(sku,code,mkt,desc) in enumerate(SPOTS):
    r=18+i
    rec=next(x for x in DETAIL if x["sku"]==sku and x["code"]==code and x["market"]==mkt)
    row=POS[(sku,code,mkt)]
    put(ws,r,1,f"{desc}｜{sku}｜{mkt}")
    put(ws,r,2,(f"='字段换算明细'!M{row}",rec["disp"] if isinstance(rec["disp"],str) else float(rec["disp"])))
    if code in NUM_CODES:
        colL=get_column_letter(SRC_COL[rec["skey"]]); srcrow=SKIDX[sku]+17
        div="1" if code=="unit_count" else CONV_DIV[code]
        put(ws,r,3,(f"=ROUND('规格底稿'!{colL}{srcrow}/{div},{rec['dp']})",float(rec["disp"])))
        put(ws,r,4,(f"=B{r}-C{r}",0))
    else:
        put(ws,r,3,(f'=VLOOKUP("{sku}",\'规格底稿\'!$A$45:$E$68,2,FALSE)',rec["disp"]))
        put(ws,r,4,(f'=IF(B{r}=C{r},0,1)',0))
autowidth(ws,[40,14,14,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

err=validate_formula_semantics(wb)
print("formula_semantics_max_error=",err)
out=os.path.join(DEL,"新品规格本地化换算表.xlsx")
save_cached(wb,out)
print("saved",out)

# ---------- stats.json ----------
stats={
 "tid":TID,"entity":ENTITY,"company":COMPANY,"quarter":QUARTER,
 "markets":MARKETS,"sku_count":len(SKUO),"field_types":len(FIELDS),
 "detail_rows":len(DETAIL),
 "rows_per_market":{mkt:sum(1 for r in DETAIL if r["market"]==mkt) for mkt in MARKETS},
 "status_counts":{k:CNT_STATUS[k] for k in ["已换算","不适用","不可自动换算","核对通过","核对缺项"]},
 "precision_diff_rows":len(PREC_DIFF),"manual_rows":len(MANUAL),
 "manual_breakdown":{"source_missing":sum(1 for m in MANUAL if m["cat"]=="源数据缺失"),
                    "enum_ambiguous":sum(1 for m in MANUAL if m["cat"]=="枚举映射不唯一"),
                    "req_gap":sum(1 for m in MANUAL if m["cat"]=="必填项资料缺口")},
 "age_amz_clean":AGE_CLEAN,"age_amz_manual":24-AGE_CLEAN,
 "attachments":["附件01_新品上架任务书与口径.xlsx","附件02_SKU源规格主数据.xlsx",
   "附件03_市场字段模板.xlsx","附件04_类目必填项与适用年龄映射.xlsx","附件05_精度舍入与单位展示规则.xlsx"],
 "deliverable":"新品规格本地化换算表.xlsx",
 "formula_semantics_max_error":err,
 "spot_checks":[{"sku":s,"code":c,"market":m,"desc":d} for s,c,m,d in SPOTS],
}
# 统计闭合断言
assert stats["detail_rows"]==432==24*2*9
assert sum(stats["status_counts"].values())==432
assert stats["manual_rows"]==NC_N+RF_N
assert stats["precision_diff_rows"]==len(PREC_DIFF)>0
assert all(v==216 for v in stats["rows_per_market"].values())
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)
print("stats.json written")
