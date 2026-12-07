#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037509497425700 商品上架发布工作流 > 配置商品渠道属性（P1 meta_hit，组二变体B verbatim）
场景：棉朵BloomBaby「2026冬季备货批次 BS-2026WD」12个SKU×5渠道（天猫/京东/抖音/拼多多/Amazon US）
  季节性备货上架属性核验——商品批次确认、渠道属性配置核验、类目映射判定、渠道定价与MAP底价校验、
  合规要求核对（认证/视频/图片）、缺陷清单与修正值、上架就绪判定与批次管控。
  核验基准日2026-12-10，统一上架日2026-12-15（上架窗口12-14~12-18）。
与同波T1区隔：T1做多渠道属性配置生成，本题做核验/就绪判定（提交值vs主数据/规则比对+缺陷分级+批次门禁）。
产出：attachments 5份xlsx + deliverables 1份xlsx（真实公式+OOXML缓存）+ tmp/{spec.json,stats.json}
所有 golden/stats 数字由本脚本实际计算，保证可复算。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, datetime, timedelta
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

TID = "7709037509497425700"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
INDUSTRY, S2, S3 = "零售电商", "商品上架发布工作流", "配置商品渠道属性"
TODAY = date.today().isoformat()
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def f2(x): return float(money(x))
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------- 全局常量 ----------
BATCH = "BS-2026WD"
BATCH_WRONG = "BS-2026WA"          # BY-1006 批次号缺陷提交值（秋季批次）
BASE_DATE = date(2026, 12, 10)     # 核验基准日
LAUNCH_DATE = date(2026, 12, 15)   # 统一上架日
WINDOW_START, WINDOW_END = date(2026, 12, 14), date(2026, 12, 18)
FX = 7.10                          # USD/CNY 汇率（跨境刊登价换算）
SEV = {"致命": 3, "严重": 2, "一般": 1}

# ---------- 渠道定义 ----------
# code, name, 视频下限秒, 视频必填(1/0), 主图下限, 价格币种
CHANNELS = [
    ("CH-TM",  "天猫旗舰店",        15, 0, 5, "CNY"),
    ("CH-JD",  "京东自营旗舰店",     10, 0, 3, "CNY"),
    ("CH-DY",  "抖音商城",          10, 1, 3, "CNY"),
    ("CH-PDD", "拼多多",             5, 0, 2, "CNY"),
    ("CH-CB",  "Amazon US（跨境）", 20, 0, 5, "USD"),
]
CH_MAP = {c[0]: c for c in CHANNELS}
CH_NAME = {c[0]: c[1] for c in CHANNELS}
CH_ORDER = [c[0] for c in CHANNELS]

# ---------- 一级类目 × 渠道 类目前缀（应映射类目=前缀+分隔符+叶子类目） ----------
CATS = ["个护清洁", "尿裤纸品", "婴儿服饰", "健康护理", "喂养器具", "安抚玩具", "出行寝具", "护理工具", "寝具家居"]
CAT_PREFIX = {
 "CH-TM": {"个护清洁":"母婴>婴童洗护>婴童护肤洗浴","尿裤纸品":"母婴>婴童用品>纸尿裤/学步裤",
   "婴儿服饰":"母婴>婴童服饰>婴儿服装","健康护理":"母婴>婴童健康>婴童保健护理",
   "喂养器具":"母婴>喂养用品>喂养器具/辅食工具","安抚玩具":"母婴>婴童玩具>安抚/布书玩具",
   "出行寝具":"母婴>婴童出行>推车/床品配件","护理工具":"母婴>婴童洗护>婴童护理用品",
   "寝具家居":"母婴>婴童寝居>婴儿床品/被褥"},
 "CH-JD": {"个护清洁":"母婴玩具>婴童洗护>婴童护肤洗浴","尿裤纸品":"母婴玩具>婴童用品>纸尿裤",
   "婴儿服饰":"母婴玩具>婴童服饰>婴儿服装","健康护理":"母婴玩具>婴童健康>婴童保健",
   "喂养器具":"母婴玩具>喂养用品>喂养器具","安抚玩具":"母婴玩具>婴童玩具>安抚玩具",
   "出行寝具":"母婴玩具>婴童出行>推车配件","护理工具":"母婴玩具>婴童洗护>婴童护理",
   "寝具家居":"母婴玩具>婴童寝居>婴儿床品"},
 "CH-DY": {"个护清洁":"母婴宠物>婴童洗护>婴童护肤","尿裤纸品":"母婴宠物>婴童用品>纸尿裤",
   "婴儿服饰":"母婴宠物>婴童服饰>婴儿服装","健康护理":"母婴宠物>婴童健康>婴童保健",
   "喂养器具":"母婴宠物>喂养用品>喂养器具","安抚玩具":"母婴宠物>婴童玩具>安抚玩具",
   "出行寝具":"母婴宠物>婴童出行>推车配件","护理工具":"母婴宠物>婴童护理>婴童工具",
   "寝具家居":"母婴宠物>婴童寝居>婴儿床品"},
 "CH-PDD":{"个护清洁":"母婴用品>婴童洗护>婴童护肤","尿裤纸品":"母婴用品>婴童用品>纸尿裤",
   "婴儿服饰":"母婴用品>婴童服饰>婴儿服装","健康护理":"母婴用品>婴童健康>婴童保健",
   "喂养器具":"母婴用品>喂养用品>喂养器具","安抚玩具":"母婴用品>婴童玩具>安抚玩具",
   "出行寝具":"母婴用品>婴童出行>推车配件","护理工具":"母婴用品>婴童护理>婴童工具",
   "寝具家居":"母婴用品>婴童寝居>婴儿床品"},
 "CH-CB": {"个护清洁":"Baby > Bath & Skin Care","尿裤纸品":"Baby > Diapering",
   "婴儿服饰":"Baby > Clothing & Accessories","健康护理":"Baby > Health & Safety",
   "喂养器具":"Baby > Feeding","安抚玩具":"Baby > Toys & Activity",
   "出行寝具":"Baby > Sleep","护理工具":"Baby > Grooming",
   "寝具家居":"Baby > Bedding & Nursery"},
}

# ---------- SKU 主数据（12个，字段见下） ----------
# sku,name,cat1,leaf_cn,leaf_en,mat,mat_en,age,age_en,spec,pack,ingredient,
# cost,srp,map_,qty,season,cert,maintag,tags,batch
SKU = [
 ("BY-1001","婴儿保湿润肤乳200ml","个护清洁","婴儿润肤乳","Baby Lotion",
  "乳木果油+神经酰胺","Shea butter + ceramide","0-36月","0-36 months",
  "200ml/瓶","12瓶/箱","保湿修护",18.50,89.00,69.00,3000,"冬季保湿",
  "CERT-QC-2026-0118","保湿","保湿|修护",BATCH),
 ("BY-1002","婴幼儿加厚隔尿裤M码44片","尿裤纸品","婴儿纸尿裤","Diapers",
  "高分子吸收树脂+无纺布面层","SAP + non-woven topsheet","6-36月","6-36 months",
  "M码/44片装","6包/箱","加厚吸收",22.80,129.00,99.00,5000,"冬季加厚",
  "CERT-QC-2026-0121","加厚","加厚|吸水",BATCH),
 ("BY-1003","婴儿防风保暖连体衣加绒","婴儿服饰","婴儿保暖服","Baby Padded Romper",
  "外层防风尼龙+内里摇粒绒","Windproof nylon + fleece","3-24月","3-24 months",
  "80码/加绒款","10件/箱","防风保暖",45.00,199.00,159.00,1500,"冬季保暖",
  "CERT-QC-2026-0130","防风","防风|加绒",BATCH),
 ("BY-1004","婴儿暖宫贴10片装","健康护理","婴儿暖宫贴","Baby Warm Patch",
  "艾草+铁粉自发热","Mugwort + iron powder","12月+","12 months+",
  "10片/盒","24盒/箱","温敷暖宫",8.60,49.00,39.00,4000,"冬季暖宫",
  "CERT-QC-2026-0133","温敷","温敷|艾草",BATCH),
 ("BY-1005","婴儿保温学饮杯300ml","喂养器具","保温学饮杯","Insulated Sippy Cup",
  "316不锈钢内胆+PP杯盖吸管","316 stainless steel + PP","6月+","6 months+",
  "300ml","8个/箱","保温防呛",36.00,159.00,129.00,2500,"冬季保温",
  "CERT-QC-2026-0140","保温","保温|防漏",BATCH),
 ("BY-1006","婴幼儿洗护二合一沐浴露500ml","个护清洁","婴儿沐浴露","Baby Wash",
  "植物源表活复配无泪配方","Plant-based mild surfactants","0-3岁","0-3 years",
  "500ml/瓶","12瓶/箱","温和清洁",21.00,99.00,79.00,3500,"冬季洗护",
  "CERT-QC-2026-0145","温和","温和|无泪",BATCH_WRONG),   # 批次号缺陷（SKU级）
 ("BY-1007","婴儿安抚巾玩偶（小熊）","安抚玩具","婴儿安抚玩具","Soothing Plush Toy",
  "聚酯纤维+棉面料","Polyester fiber + cotton","0-24月","0-24 months",
  "30cm/只","12只/箱","安抚陪伴",28.00,139.00,109.00,2000,"冬季安抚",
  "CERT-QC-2026-0152","安抚","安抚|柔软",BATCH),
 ("BY-1008","婴儿辅食保温分格盒","喂养器具","辅食分格盒","Baby Food Container",
  "食品级PP","Food-grade PP","6月+","6 months+",
  "4格/500ml","10套/箱","分格保温",12.50,59.00,45.00,6000,"冬季辅食",
  "CERT-QC-2026-0158","分格","分格|保温",BATCH),
 ("BY-1009","婴儿车防风睡袋","出行寝具","婴儿车睡袋","Stroller Sleep Sack",
  "防风尼龙外层+抓绒内里","Windproof nylon + fleece lining","0-24月","0-24 months",
  "80-95cm通用","6条/箱","防风保暖",58.00,269.00,219.00,1200,"冬季出行",
  "CERT-QC-2026-0166","防风","防风|抓绒",BATCH),
 ("BY-1010","婴幼儿物理防晒霜SPF30","健康护理","婴儿防晒霜","Baby Sunscreen",
  "二氧化钛物理防晒","Titanium dioxide physical","6月+","6 months+",
  "50ml/支","12支/箱","物理防晒",15.00,79.00,62.00,4500,"室内紫外线防护",
  "CERT-QC-2026-0171","物理防晒","物理防晒|低敏",BATCH),   # 证书过期（SKU级）
 ("BY-1011","婴儿指甲剪套装","护理工具","婴儿护理工具","Baby Grooming Tools",
  "不锈钢剪刀+ABS收纳盒","Stainless steel + ABS","0-36月","0-36 months",
  "5件套","24套/箱","安全修剪",9.80,45.00,35.00,5000,"基础护理",
  "CERT-QC-2026-0178","安全","安全|收纳",BATCH),
 ("BY-1012","婴儿摇篮床中床睡窝","寝具家居","婴儿床中床","Co-sleeper Nest",
  "棉外套+聚氨酯海绵垫芯","Cotton cover + PU foam","0-12月","0-12 months",
  "90×55cm","4个/箱","透气安睡",88.00,399.00,329.00,800,"冬季睡眠",
  "CERT-QC-2026-0185","透气","透气|可拆洗",BATCH),
]
SKU_MAP = {s[0]: s for s in SKU}
ORIGIN_CN, ORIGIN_EN = "中国上海", "China"

# ---------- 渠道属性要求（位置→(属性名, 核验方式, 主数据列号)） ----------
# 核验方式: eq=与主数据字段相等; tags=卖点标签域成员
ATTR_SPEC = {
 "CH-TM":  [("材质","eq",6),("适用月龄","eq",8),("规格型号","eq",10),("成分/功效","eq",12)],
 "CH-JD":  [("材质","eq",6),("适用月龄","eq",8),("包装规格","eq",11),("产地","eq",23)],
 "CH-DY":  [("材质","eq",6),("适用月龄","eq",8),("卖点标签","tags",None),("规格型号","eq",10)],
 "CH-PDD": [("材质","eq",6),("适用月龄","eq",8),("规格型号","eq",10),(None,None,None)],
 "CH-CB":  [("材质EN","eq",7),("适用月龄EN","eq",9),("产地EN","eq",24),(None,None,None)],
}
# 主数据列号（底稿A:X=1..24）：F材质6 G材质EN7 H月龄8 I月龄EN9 J规格10 K包装11 L成分12 N SRP14 O MAP15 T证书20 W产地23 X产地EN24

# ---------- 认证台账（12张，BY-1010证书2026-11-30到期<上架日2026-12-15） ----------
CERTS = [
 ("CERT-QC-2026-0118","BY-1001","婴儿护肤品质检报告","2027-06-30"),
 ("CERT-QC-2026-0121","BY-1002","婴幼儿纺织品安全检测GB 31701","2027-06-30"),
 ("CERT-QC-2026-0130","BY-1003","婴儿服饰质检+GB 31701检测","2027-03-31"),
 ("CERT-QC-2026-0133","BY-1004","自发热暖贴质检报告","2027-03-31"),
 ("CERT-QC-2026-0140","BY-1005","食品接触材料GB 4806检测","2027-09-30"),
 ("CERT-QC-2026-0145","BY-1006","婴童洗护品质检报告","2027-06-30"),
 ("CERT-QC-2026-0152","BY-1007","婴儿玩具GB 6675安全检测","2027-03-31"),
 ("CERT-QC-2026-0158","BY-1008","食品接触材料GB 4806检测","2027-09-30"),
 ("CERT-QC-2026-0166","BY-1009","婴儿车配件质检+GB 31701","2027-03-31"),
 ("CERT-QC-2026-0171","BY-1010","防晒霜质检+防晒功效检测","2026-11-30"),  # 过期
 ("CERT-QC-2026-0178","BY-1011","婴儿护理工具质检报告","2027-06-30"),
 ("CERT-QC-2026-0185","BY-1012","婴儿寝具质检+GB 31701检测","2027-03-31"),
]
CERT_MAP = {c[0]: c for c in CERTS}
CERT_BY_SKU = {c[1]: c for c in CERTS}

# ---------- 应映射类目（SKU×渠道，60行） ----------
def expected_category(sku_row, ch):
    s = SKU_MAP[sku_row[0]]
    sep = " > " if ch == "CH-CB" else ">"
    leaf = s[4] if ch == "CH-CB" else s[3]
    return CAT_PREFIX[ch][s[2]] + sep + leaf

MAPPINGS = []   # (key, sku, ch, expected)
for s in SKU:
    for ch in CH_ORDER:
        MAPPINGS.append((f"{s[0]}|{ch}", s[0], ch, expected_category(s, ch)))
MAP_LOOKUP = {(m[1], m[2]): m[3] for m in MAPPINGS}

# ---------- 底稿/工作表统一的 24 列主数据行（A:X） ----------
def master_row(s):
    return [s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8], s[9], s[10], s[11],
            f2(s[12]), f2(s[13]), f2(s[14]), s[15], s[16], s[20], LAUNCH_DATE, s[17],
            s[18], s[19], ORIGIN_CN, ORIGIN_EN]
# 列号(1基)：1SKU 2名称 3一级类目 4叶子CN 5叶子EN 6材质 7材质EN 8月龄 9月龄EN 10规格 11包装
#           12成分 13成本 14SRP 15MAP 16数量 17季节 18批次号 19上架日 20证书 21主推卖点
#           22允许卖点 23产地 24产地EN

# ---------- 渠道属性提交值（默认正确值；缺陷经 DEFECTS 覆盖） ----------
def default_attrs(s, ch):
    """返回该SKU在该渠道的4个属性提交值（未要求位='—'）。"""
    mr = master_row(s)
    vals = []
    for name, kind, col in ATTR_SPEC[ch]:
        if name is None:
            vals.append("—")
        elif kind == "eq":
            vals.append(mr[col - 1])
        elif kind == "tags":
            vals.append(s[18])  # 主推卖点
    return vals

def default_price(s, ch):
    srp = f2(s[13])
    if ch == "CH-CB":
        return float(Decimal(str(srp / FX)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    if ch == "CH-DY":
        return f2(D(str(srp)) * D("0.95"))
    if ch == "CH-PDD":
        return f2(D(str(srp)) * D("0.90"))
    return srp  # TM/JD = SRP

def default_media(s, ch):
    """(主图数, 视频时长秒)"""
    c = CH_MAP[ch]
    img = {"CH-TM":5,"CH-JD":3,"CH-DY":3,"CH-PDD":2,"CH-CB":5}[ch]
    vid = 0
    if ch == "CH-DY": vid = 15
    if ch == "CH-CB": vid = 30
    return img, vid

# ---------- 缺陷注入表 ----------
# (sku_idx, ch_idx, field, submitted)  field: cat|a1|a2|a3|a4|price|img|vid|cert
# sku_idx/ch_idx 为 SKU/CH_ORDER 下标；缺陷值为"提交值"
DEFECTS = [
 # ---- 致命：类目映射/价格违规/MAP/认证 ----
 (0,0,"cat","母婴>婴童洗护>婴童洗浴>婴儿沐浴露"),      # BY-1001×TM 类目错挂沐浴露路径
 (0,3,"price",95.00),                               # BY-1001×PDD 价95>SRP89
 (1,1,"price",94.00),                               # BY-1002×JD 价94<MAP99
 (3,3,"cert","CERT-QC-2026-0121"),                  # BY-1004×PDD 认证编号错（BY-1002的证）
 (4,4,"price",15.00),                               # BY-1005×CB $15.00<MAP$18.17（致命）
 (5,3,"price",75.00),                               # BY-1006×PDD 价75<MAP79
 (9,3,"price",58.00),                               # BY-1010×PDD 价58<MAP62
 # ---- 严重：属性不符/缺失、视频、主图、价>SRP ----
 (2,2,"a2","0-3岁"),                                # BY-1003×DY 月龄非法值
 (2,3,"a2",""),                                     # BY-1003×PDD 月龄缺失
 (3,2,"a2","3-24月"),                               # BY-1004×DY 月龄不符（应12月+）
 (4,0,"a3","280ml"),                                # BY-1005×TM 规格不符（应300ml）
 (5,0,"vid",8),                                     # BY-1006×TM 视频8s<15s（选填但不足）
 (6,4,"img",4),                                     # BY-1007×CB 主图4<5
 (8,0,"a1","涤纶"),                                  # BY-1009×TM 材质不符
 (8,1,"a3","8条/箱"),                                # BY-1009×JD 包装不符（应6条/箱）
 (1,2,"vid",0),                                     # BY-1002×DY 视频0<10s必填
 # ---- 一般：卖点标签非法 ----
 (6,2,"a3","益智"),                                  # BY-1007×DY 卖点非法
 (11,2,"a3","防水"),                                 # BY-1012×DY 卖点非法
]
DEFECT_MAP = {(d[0], d[1]): (d[2], d[3]) for d in DEFECTS}

# ---------- 生成 60 个配置单元 ----------
CELLS = []   # dict per cell
for si, s in enumerate(SKU):
    for ci, ch in enumerate(CH_ORDER):
        key = f"{s[0]}|{ch}"
        sub_cat = MAP_LOOKUP[(s[0], ch)]
        attrs = default_attrs(s, ch)
        price = default_price(s, ch)
        img, vid = default_media(s, ch)
        cert = s[17]
        df = DEFECT_MAP.get((si, ci))
        if df:
            fld, val = df
            if fld == "cat": sub_cat = val
            elif fld in ("a1","a2","a3","a4"):
                attrs[{"a1":0,"a2":1,"a3":2,"a4":3}[fld]] = val
            elif fld == "price": price = val
            elif fld == "img": img = val
            elif fld == "vid": vid = val
            elif fld == "cert": cert = val
        CELLS.append(dict(key=key, sku=s[0], ch=ch, si=si, ci=ci,
                          sub_cat=sub_cat, exp_cat=MAP_LOOKUP[(s[0], ch)],
                          attrs=list(attrs), price=price, ccy=CH_MAP[ch][5],
                          img=img, vid=vid, cert=cert, status="已提交"))
assert len(CELLS) == 60

# ---------- Python 侧独立复算（供断言/golden/stats，公式须复现同结果） ----------
def cell_checks(c):
    """返回该单元的缺陷列表 [(维度,类型,严重级,提交值,修正值)]，Python独立判定。"""
    s = SKU_MAP[c["sku"]]; out = []
    ch = c["ch"]; mr = master_row(s)
    # 类目
    if c["sub_cat"] != c["exp_cat"]:
        out.append(("类目映射","类目映射错误","致命",c["sub_cat"],c["exp_cat"]))
    # 属性
    for j,(name,kind,col) in enumerate(ATTR_SPEC[ch]):
        sub = c["attrs"][j]
        if name is None: continue
        if kind == "eq":
            exp = mr[col-1]
            if sub != exp:
                out.append(("渠道属性",f"{name}{'缺失' if sub=='' else '不符'}","严重",
                            sub if sub!="" else "（空）",exp))
        elif kind == "tags":
            if sub not in s[19].split("|"):
                out.append(("渠道属性","卖点标签非法","一般",sub,"∈{"+s[19].replace("|","/")+"}"))
    # 价格：MAP≤刊登价≤SRP（USD=ROUND(人民币价/FX,2)）
    if c["ccy"] == "USD":
        lo = float(Decimal(str(s[14]/FX)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
        hi = float(Decimal(str(s[13]/FX)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    else:
        lo, hi = f2(s[14]), f2(s[13])
    if c["price"] < lo - 1e-9:
        out.append(("渠道定价","刊登价低于MAP底价","致命",f"{c['price']:.2f}",f"≥{lo:.2f}"))
    elif c["price"] > hi + 1e-9:
        out.append(("渠道定价","刊登价超出建议零售价","严重",f"{c['price']:.2f}",f"≤{hi:.2f}"))
    # 合规-图片
    img_min = {"CH-TM":5,"CH-JD":3,"CH-DY":3,"CH-PDD":2,"CH-CB":5}[ch]
    if c["img"] < img_min:
        out.append(("合规要求","主图数量不足","严重",f"{c['img']}张",f"≥{img_min}张"))
    # 合规-视频
    vmin, vreq = CH_MAP[ch][2], CH_MAP[ch][3]
    if vreq == 1:
        if c["vid"] < vmin:
            out.append(("合规要求","视频时长不足（必填）","严重",f"{c['vid']}s",f"≥{vmin}s"))
    else:
        if 0 < c["vid"] < vmin:
            out.append(("合规要求","视频时长不足","严重",f"{c['vid']}s",f"0或≥{vmin}s"))
    # 合规-认证
    if c["cert"] != s[17]:
        out.append(("合规要求","认证编号不符","致命",c["cert"],s[17]))
    return out

for c in CELLS:
    c["defects"] = cell_checks(c)
    sev_rank = max([SEV[d[2]] for d in c["defects"]], default=0)
    c["max_sev"] = sev_rank
    if sev_rank == 0: c["verdict"] = "就绪"
    elif sev_rank == 3: c["verdict"] = "阻断"
    elif sev_rank == 2: c["verdict"] = "严重待整改"
    else: c["verdict"] = "轻微待整改"

# ---------- SKU 级批次确认缺陷（独立判定） ----------
def sku_batch_defects(s):
    out = []
    if s[20] != BATCH:
        out.append(("批次确认","批次号错误","致命",s[20],BATCH))
    # 计划日/数量均合规（数据保证）
    cert = CERT_BY_SKU[s[0]]
    if dt(cert[3]) < LAUNCH_DATE:
        out.append(("批次确认","必备证书已过期","致命",cert[0]+" 有效期至"+cert[3],"证书续期后上架"))
    return out

for s in SKU:
    pass
SKU_BDEF = {s[0]: sku_batch_defects(s) for s in SKU}

for c in CELLS:
    s = SKU_MAP[c["sku"]]
    total_def = len(c["defects"]) + len(SKU_BDEF[c["sku"]])
    fatal = any(d[2]=="致命" for d in c["defects"]) or any(d[2]=="致命" for d in SKU_BDEF[c["sku"]])
    if fatal: c["sku_verdict"] = "阻断"
    elif total_def == 0: c["sku_verdict"] = "就绪"
    else: c["sku_verdict"] = "待整改"

# ---------- 汇总与断言 ----------
VERDICT_CNT = Counter(c["verdict"] for c in CELLS)
SEV_CNT = Counter(d[2] for c in CELLS for d in c["defects"])
SKU_VERDICT = {}
for s in SKU:
    cells = [c for c in CELLS if c["sku"] == s[0]]
    bd = SKU_BDEF[s[0]]
    fatal = any(c["max_sev"] == 3 for c in cells) or any(d[2]=="致命" for d in bd)
    nd = sum(len(c["defects"]) for c in cells) + len(bd)
    SKU_VERDICT[s[0]] = "阻断" if fatal else ("就绪" if nd == 0 else "待整改")
SKU_VERDICT_CNT = Counter(SKU_VERDICT.values())
CH_VERDICT = {ch: Counter(c["verdict"] for c in CELLS if c["ch"] == ch) for ch in CH_ORDER}
DIM_CNT = Counter(d[0] for c in CELLS for d in c["defects"]) 
BATCH_DIM_CNT = Counter(d[0] for s in SKU for d in SKU_BDEF[s[0]])
TOTAL_DEFECTS = sum(len(c["defects"]) for c in CELLS) + sum(len(v) for v in SKU_BDEF.values())
FATAL_TOTAL = SEV_CNT["致命"] + sum(1 for s in SKU for d in SKU_BDEF[s[0]] if d[2]=="致命")

assert len(CELLS) == 60 and len(SKU) == 12
assert TOTAL_DEFECTS == 20, TOTAL_DEFECTS
assert (SEV_CNT["致命"], SEV_CNT["严重"], SEV_CNT["一般"]) == (6, 10, 2), SEV_CNT
assert sum(VERDICT_CNT.values()) == 60
assert SKU_VERDICT_CNT["就绪"] == 2 and SKU_VERDICT_CNT["待整改"] == 4 and SKU_VERDICT_CNT["阻断"] == 6
assert VERDICT_CNT["阻断"] == 6 and VERDICT_CNT["严重待整改"] == 10 and VERDICT_CNT["轻微待整改"] == 2 and VERDICT_CNT["就绪"] == 42
# 无缺陷注入的单元必须零缺陷（闭合校验）
for c in CELLS:
    if (c["si"], c["ci"]) not in DEFECT_MAP:
        assert c["defects"] == [], (c["key"], c["defects"])
    else:
        assert len(c["defects"]) == 1, (c["key"], c["defects"])  # 每个缺陷单元恰好1个缺陷
assert FATAL_TOTAL == 8  # 6单元致命 + 2 SKU级致命
print("cells=60 defects=", TOTAL_DEFECTS, "sev=", dict(SEV_CNT), "sku=", dict(SKU_VERDICT_CNT))
print("verdict=", dict(VERDICT_CNT))
for ch in CH_ORDER: print(" ", ch, dict(CH_VERDICT[ch]))

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
WARN = PatternFill("solid", fgColor="FCE4D6")
CACHE, EXPECT = {}, {}
NUM2, PCT6 = '0.00', '0.000000%'
INT = '#,##0'
DATEFMT = 'yyyy-mm-dd'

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def kv_sheet(wb,name,title,pairs,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=2)
    for i,(k,v) in enumerate(pairs):
        put(ws,3+i*2,1,k,bold=True)
        put(ws,3+i*2,2,v)
        ws.merge_cells(start_row=3+i*2,start_column=2,end_row=3+i*2,end_column=6)
    if notes:
        for k,n in enumerate(notes,3+len(pairs)*2):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=6)
    wrap_all(ws,1)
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
        tolerance=max(1e-7,abs(float(expected))*1e-11)
        if diff > tolerance: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ============================================================
# 附件01 季节性备货批次与SKU主数据（输入：批次+SKU字段+口径）
# ============================================================
wb = openpyxl.Workbook(); wb.remove(wb.active)
kv_sheet(wb,"批次总览","棉朵BloomBaby · 2026冬季备货批次核验任务书",[
 ["委托主体", f"{COMPANY}（品牌：{ENTITY}）"],
 ["核验批次", f"{BATCH}（2026冬季备货批次，覆盖婴童洗护/纸尿裤/服饰/喂养/寝具等9个一级类目）"],
 ["SKU规模", "12个SKU"],
 ["渠道规模", "5个渠道：天猫旗舰店、京东自营旗舰店、抖音商城、拼多多、Amazon US（跨境）"],
 ["核验基准日", BASE_DATE.isoformat()],
 ["统一上架日", LAUNCH_DATE.isoformat()],
 ["上架窗口", f"{WINDOW_START.isoformat()} ~ {WINDOW_END.isoformat()}"],
 ["季节属性", "冬季保暖/洗护/睡眠场景备货"],
 ["仓库", "上海青浦仓"],
 ["执行岗位", "商品数据专员 / 商品运营专员"],
 ["交付物", "上架属性核验工作簿（批次确认+渠道配置核验+缺陷清单+就绪判定+批次管控）"],
],["说明：本批次SKU主数据为核验基准数据；批次号、上架计划日、备货数量、必备证书编号均随SKU主数据提交，"
   "其中批次归属与证书有效性须在批次确认环节单独核验。"])

master_headers = ["SKU编码","商品名称","一级类目","叶子类目CN","叶子类目EN","材质","材质EN","适用月龄","适用月龄EN",
 "规格型号","包装规格","成分/功效","成本价","建议零售价","MAP底价","备货数量","季节属性","批次号","上架计划日",
 "必备证书编号","主推卖点","允许卖点标签","产地","产地EN"]
master_rows = [master_row(s) for s in SKU]
sheet_table(wb,"SKU主数据","SKU主数据（核验基准，24字段）",master_headers,master_rows,
 widths={1:10,2:26,3:10,4:14,5:20,6:20,7:24,8:10,9:14,10:14,11:12,12:14,13:9,14:11,15:10,16:10,17:12,18:14,19:12,20:20,21:10,22:14,23:10,24:10},
 fmts={13:NUM2,14:NUM2,15:NUM2,16:INT,19:DATEFMT},
 notes=["价格单位：人民币元；MAP底价=渠道最低允许售价，刊登价须满足 MAP底价 ≤ 刊登价 ≤ 建议零售价。",
        "允许卖点标签：多个标签以|分隔，渠道卖点属性值须落在该标签域内；跨境渠道属性用英文值。",
        "必备证书编号对应附件04认证台账；证书有效期须覆盖统一上架日。"])
kv_sheet(wb,"口径说明","字段口径说明",[
 ["SKU编码","BY-1001~BY-1012，本批次12个SKU唯一标识"],
 ["一级类目","9个一级类目：个护清洁/尿裤纸品/婴儿服饰/健康护理/喂养器具/安抚玩具/出行寝具/护理工具/寝具家居"],
 ["叶子类目CN/EN","渠道映射的叶子类目（中文渠道用CN，Amazon US用EN）"],
 ["适用月龄/月龄EN","属性核验基准值；跨境渠道用英文月龄表达"],
 ["MAP底价","Minimum Advertised Price，各渠道刊登价下限（跨境按USD=ROUND(人民币价/7.10,2)换算）"],
 ["备货数量","本批次计划备货量（件），须>0"],
 ["批次号","SKU归属备货批次；本批次统一为BS-2026WD"],
 ["上架计划日","SKU计划上架日；本批次统一为2026-12-15"],
 ["必备证书编号","上架合规所需质检/安全检测证书编号，见附件04认证台账"],
 ["允许卖点标签","渠道内容营销属性的合法取值域"],
])
save_cached(wb, os.path.join(ATT,"附件01_季节性备货批次与SKU主数据.xlsx"))

# ============================================================
# 附件02 渠道类目映射与属性要求（输入：应映射类目+属性规则+卖点域）
# ============================================================
wb = openpyxl.Workbook(); wb.remove(wb.active)
map_headers = ["配置键","SKU编码","渠道编码","渠道名称","应映射类目"]
map_rows = [[k,su,ch,CH_NAME[ch],MAP_LOOKUP[(su,ch)]] for k,su,ch,_ in MAPPINGS]
sheet_table(wb,"类目映射","SKU×渠道 应映射类目（60个配置单元）",map_headers,map_rows,
 widths={1:16,2:10,3:9,4:20,5:52},
 notes=["应映射类目=渠道类目前缀+叶子类目；中文渠道用>分隔，Amazon US用 > 分隔且叶子类目取英文。",
        "提交类目与本表不一致即判定类目映射缺陷。"])
attr_headers = ["渠道编码","渠道名称","属性1","属性2","属性3","属性4","属性核验口径"]
attr_names = {
 "CH-TM":["材质","适用月龄","规格型号","成分/功效"],
 "CH-JD":["材质","适用月龄","包装规格","产地"],
 "CH-DY":["材质","适用月龄","卖点标签","规格型号"],
 "CH-PDD":["材质","适用月龄","规格型号","—"],
 "CH-CB":["材质EN","适用月龄EN","产地EN","—"],
}
attr_rows = [[ch,CH_NAME[ch]]+attr_names[ch]+["属性值须与SKU主数据对应字段一致；卖点标签须在允许卖点域内；跨境属性用英文值"] for ch in CH_ORDER]
sheet_table(wb,"渠道属性要求","各渠道属性位要求",attr_headers,attr_rows,
 widths={1:9,2:20,3:12,4:12,5:12,6:12,7:60},
 notes=["属性位按渠道固定：未列属性位（—）不做核验；属性值与SKU主数据不一致判定属性缺陷。",
        "卖点标签核验：提交值须属于该SKU「允许卖点标签」集合（附件01 SKU主数据第22列）。"])
tag_rows = []
for s in SKU:
    for t in s[19].split("|"):
        tag_rows.append([s[0], s[1], s[18], t])
sheet_table(wb,"卖点标签域","SKU允许卖点标签域（24条）",["SKU编码","商品名称","主推卖点","允许卖点标签"],tag_rows,
 widths={1:10,2:26,3:10,4:14},
 notes=["每个SKU的允许卖点标签集合；渠道卖点属性提交值必须命中本域。"])
kv_sheet(wb,"口径说明","核验口径说明",[
 ["配置键","SKU编码|渠道编码，60个单元唯一标识"],
 ["应映射类目","按SKU一级类目×渠道前缀规则映射的标准类目路径"],
 ["属性核验","eq类=与SKU主数据字段全等；tags类=卖点标签域成员判定"],
 ["跨境口径","Amazon US类目/属性/价格均使用英文与USD；USD价=ROUND(人民币价/7.10,2)"],
])
save_cached(wb, os.path.join(ATT,"附件02_渠道类目映射与属性要求.xlsx"))

# ============================================================
# 附件03 渠道属性配置提交台账（输入：60单元提交值，含缺陷）
# ============================================================
wb = openpyxl.Workbook(); wb.remove(wb.active)
sub_headers = ["配置键","SKU编码","渠道编码","提交类目","属性1","属性2","属性3","属性4",
 "刊登价","币种","主图数量","视频时长秒","认证编号","提交状态","提交人","提交时间"]
sub_rows = []
for i,c in enumerate(CELLS):
    sub_rows.append([c["key"],c["sku"],c["ch"],c["sub_cat"]]+list(c["attrs"])+
        [c["price"],c["ccy"],c["img"],c["vid"],c["cert"],c["status"],
         "渠道运营组-李蔚",f"2026-12-10 {9+i//12:02d}:{(i*7)%60:02d}"])
sheet_table(wb,"配置提交明细","渠道属性配置提交台账（60个配置单元）",sub_headers,sub_rows,
 widths={1:16,2:10,3:9,4:40,5:18,6:14,7:14,8:14,9:10,10:6,11:9,12:11,13:20,14:9,15:14,16:18},
 fmts={9:NUM2,11:INT,12:INT},
 notes=["本台账为渠道运营组2026-12-10一次性批量提交的刊登属性数据，尚未经核验。",
        "刊登价单位随币种列；USD为Amazon US跨境刊登价。"])
kv_sheet(wb,"提交批次说明","提交批次说明",[
 ["提交批次号","SUB-20261210-01"],
 ["提交人","渠道运营组-李蔚（商品运营专员）"],
 ["提交时间","2026-12-10 09:00 ~ 20:00"],
 ["覆盖范围","BS-2026WD批次全部12个SKU × 5个渠道 = 60个配置单元"],
 ["数据来源","商品数据组SKU主数据+渠道类目映射表人工填报"],
 ["核验要求","核验基准日2026-12-10；上架日前完成全部缺陷清零或标记阻断"],
],["本台账仅为提交数据，不代表核验结论。"])
save_cached(wb, os.path.join(ATT,"附件03_渠道属性配置提交台账.xlsx"))

# ============================================================
# 附件04 渠道定价MAP与合规要求矩阵（输入：价格规则+合规矩阵+认证台账）
# ============================================================
wb = openpyxl.Workbook(); wb.remove(wb.active)
kv_sheet(wb,"定价规则","渠道刊登价规则",[
 ["MAP底价口径","Minimum Advertised Price：各渠道刊登价不得低于该SKU的MAP底价"],
 ["价格上限","刊登价不得高于SKU建议零售价（SRP）"],
 ["币种规则","天猫/京东/抖音/拼多多刊登价为CNY；Amazon US为USD"],
 ["USD换算","USD刊登价 = ROUND(对应人民币价格 / 7.10, 2)；MAP/SRP上下限同规则换算"],
 ["汇率","1 USD = 7.10 CNY（核验基准日牌价）"],
 ["缺陷判定","低于MAP底价=致命缺陷；高于SRP=严重缺陷"],
])
comp_headers = ["渠道编码","渠道名称","主图下限(张)","视频时长下限(秒)","视频必填","认证要求","其他合规要求"]
comp_rows = [
 ["CH-TM","天猫旗舰店",5,15,"选填（若提供须≥15s）","必备证书编号一致","类目须挂载店铺叶子类目"],
 ["CH-JD","京东自营旗舰店",3,10,"选填（若提供须≥10s）","必备证书编号一致","自营质检标签须上传"],
 ["CH-DY","抖音商城",3,10,"必填（≥10s）","必备证书编号一致","短视频须含商品口播"],
 ["CH-PDD","拼多多",2,5,"选填（若提供须≥5s）","必备证书编号一致","无"],
 ["CH-CB","Amazon US（跨境）",5,20,"选填（若提供须≥20s）","必备证书编号一致","英文属性+合规声明"],
]
sheet_table(wb,"渠道合规要求","渠道合规要求矩阵",comp_headers,comp_rows,
 widths={1:9,2:20,3:13,4:16,5:24,6:20,7:30})
cert_headers = ["证书编号","SKU编码","检测项目","有效期至","状态说明"]
cert_rows = [[c[0],c[1],c[2],dt(c[3]),"核验基准日有效" if dt(c[3])>=BASE_DATE else "已过期"] for c in CERTS]
sheet_table(wb,"认证台账","SKU必备认证台账（12张）",cert_headers,cert_rows,
 widths={1:20,2:10,3:30,4:12,5:14},fmts={4:DATEFMT})
kv_sheet(wb,"口径说明","合规口径说明",[
 ["主图下限","渠道要求的首图/主图最少张数；不足判定合规缺陷（严重）"],
 ["视频规则","必填渠道缺失或不足=严重缺陷；选填渠道提供但不足下限=严重缺陷，未提供=通过"],
 ["认证编号","刊登认证编号须与SKU主数据必备证书编号一致；编号不符=致命缺陷"],
 ["证书有效期","证书有效期须覆盖统一上架日2026-12-15；过期=批次确认致命缺陷"],
])
save_cached(wb, os.path.join(ATT,"附件04_渠道定价MAP与合规要求矩阵.xlsx"))

# ============================================================
# 附件05 核验口径与缺陷分级规则（输入：判定规则+分级+就绪+管控）
# ============================================================
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"核验口径","六项核验口径",["核验项","判定规则","缺陷级别","修正要求"],[
 ["商品批次确认","批次号=BS-2026WD；上架计划日=2026-12-15；备货数量>0；证书有效期≥上架日","批次号错误/证书过期=致命；计划日/数量异常=严重","更正批次归属或续期证书后复核"],
 ["渠道属性配置核验","渠道要求属性位与SKU主数据对应字段全等；卖点标签∈允许卖点域","属性不符/缺失=严重；卖点标签非法=一般","按主数据修正属性值或替换合法卖点标签"],
 ["类目映射判定","提交类目=附件02应映射类目（前缀+叶子类目）","不一致=致命","按映射表更正类目路径"],
 ["渠道定价与MAP校验","MAP底价≤刊登价≤SRP；USD按7.10换算","低于MAP=致命；高于SRP=严重","按MAP~SRP区间重设刊登价"],
 ["渠道合规要求核对","主图≥渠道下限；视频按必填/选填规则；认证编号一致","图片/视频不足=严重；认证编号不符=致命","补齐主图/视频素材或更正认证编号"],
 ["缺陷清单与修正值","逐单元列示缺陷类型/严重级/提交值/修正值","—","修正值须可直接回填提交台账"],
 ["上架就绪判定","单元级/渠道级/SKU级/批次级四级判定+批次管控","—","见就绪判定规则与批次管控规则"],
],widths={1:18,2:60,3:26,4:34})
sheet_table(wb,"缺陷分级","缺陷分级标准",["缺陷类型","判定条件","严重级","处置时限"],[
 ["类目映射错误","提交类目≠应映射类目","致命","上架日前必须清零"],
 ["刊登价低于MAP底价","刊登价<MAP底价（含USD换算）","致命","上架日前必须清零"],
 ["认证编号不符","刊登认证编号≠SKU必备证书编号","致命","上架日前必须清零"],
 ["批次号错误","SKU批次号≠BS-2026WD","致命","上架日前必须清零"],
 ["证书过期","必备证书有效期<统一上架日","致命","上架日前必须清零"],
 ["刊登价高于SRP","刊登价>建议零售价","严重","上架日前整改"],
 ["属性不符/缺失","渠道属性≠主数据或必填属性为空","严重","上架日前整改"],
 ["主图数量不足","主图数<渠道下限","严重","上架日前整改"],
 ["视频时长不足","必填视频缺失/不足，或选填视频低于下限","严重","上架日前整改"],
 ["卖点标签非法","卖点属性∉允许卖点标签域","一般","上架日前整改"],
],widths={1:20,2:44,3:10,4:22})
sheet_table(wb,"就绪判定规则","上架就绪判定规则",["层级","判定规则","结论取值"],[
 ["配置单元","该单元9项核验全部通过→就绪；仅一般缺陷→轻微待整改；存在严重缺陷→严重待整改；存在致命缺陷→阻断","就绪/轻微待整改/严重待整改/阻断"],
 ["SKU级","任一单元阻断或SKU批次确认存在致命缺陷→阻断；无任何缺陷→就绪；其余→待整改","就绪/待整改/阻断"],
 ["渠道级","该渠道任一单元阻断→整改后复核；无阻断但有严重/一般缺陷→可上架-有整改项；全通过→可上架","可上架/可上架-有整改项/整改后复核"],
 ["批次级","致命缺陷未清零→整改后复核上架；全部清零→按计划上架","按计划上架/整改后复核上架"],
],widths={1:12,2:80,3:30})
sheet_table(wb,"批次管控规则","批次管控规则",["管控项","规则","说明"],[
 ["上架门禁","致命缺陷（类目/低价/MAP/认证/批次/证书）未清零的SKU及其全部渠道单元不得上架","致命缺陷=硬门禁"],
 ["整改窗口","基准日2026-12-10至上架日2026-12-15，共5天","严重/一般缺陷须在窗口内整改并复核"],
 ["复核要求","阻断单元修正后须重新提交并通过全部9项核验方可转为可上架","复核留痕"],
 ["先行上架","就绪+轻微待整改单元可先行上架（轻微缺陷限期修正）","先行上架单元数以核验结果为准"],
 ["报表口径","缺陷数按核验项逐项计数；一个单元可含多个缺陷","统计闭合"],
],widths={1:14,2:60,3:36})
kv_sheet(wb,"统计口径","统计口径说明",[
 ["配置单元数","SKU数×渠道数=12×5=60"],
 ["缺陷计数","每个未通过的核验项计1个缺陷；SKU批次确认缺陷单独计数"],
 ["严重级分布","致命/严重/一般三级；单元判定取该单元最高缺陷级"],
 ["就绪判定","单元级四档、SKU级三档、渠道级三档、批次级两档"],
 ["闭合校验","各层级计数之和须等于总数，差异=0"],
])
save_cached(wb, os.path.join(ATT,"附件05_核验口径与缺陷分级规则.xlsx"))
print("attachments done")

# ============================================================
# 交付物：上架属性核验工作簿（真实公式+OOXML缓存）
# ============================================================
MASTER = "'复算底稿'!$A$13:$X$24"
TAGS   = "'复算底稿'!$A$28:$B$51"
MAPS   = "'复算底稿'!$A$55:$D$114"
ASPEC  = "'复算底稿'!$A$118:$F$122"
COMPL  = "'复算底稿'!$A$126:$E$130"
CERTS_ = "'复算底稿'!$A$134:$D$145"
FXREF  = "'复算底稿'!$B$7"
BATCHREF = "'复算底稿'!$B$6"
DAYREF   = "'复算底稿'!$B$5"
NUKE = "渠道配置核验"; BATCHS = "SKU批次确认"; SKUSUM = "SKU就绪汇总"
DEFSL = "缺陷清单与修正值"

def fput(ws,r,c,formula,expected,fmt=None):
    return put(ws,r,c,(formula,expected),fmt=fmt)

def check_map(c):
    """Python复算单元各核验列结果，与Excel公式一一对应。"""
    s = SKU_MAP[c["sku"]]; mr = master_row(s); ch = c["ch"]; res = {}
    res["Q"] = "通过" if c["sub_cat"] == c["exp_cat"] else "不符"
    for j,(name,kind,col) in enumerate(ATTR_SPEC[ch]):
        k = "RSTU"[j]
        if name is None: res[k] = "不适用"; continue
        sub = c["attrs"][j]
        if kind == "eq": res[k] = "通过" if sub == mr[col-1] else "缺陷"
        else: res[k] = "通过" if sub in s[19].split("|") else "缺陷"
    if c["ccy"] == "USD":
        lo = float(Decimal(str(s[14]/FX)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
        hi = float(Decimal(str(s[13]/FX)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    else:
        lo, hi = f2(s[14]), f2(s[13])
    res["V"], res["W"] = lo, hi
    res["X"] = "通过" if lo - 1e-9 <= c["price"] <= hi + 1e-9 else "违规"
    img_min = {"CH-TM":5,"CH-JD":3,"CH-DY":3,"CH-PDD":2,"CH-CB":5}[ch]
    res["Y"] = img_min
    res["Z"] = "通过" if c["img"] >= img_min else "缺陷"
    vmin, vreq = CH_MAP[ch][2], CH_MAP[ch][3]
    res["AA"], res["AB"] = vmin, vreq
    res["AC"] = "通过" if (c["vid"] >= vmin if vreq == 1 else (c["vid"] == 0 or c["vid"] >= vmin)) else "缺陷"
    res["AD"] = "通过" if c["cert"] == s[17] else "不符"
    keys = ["Q","R","S","T","U","X","Z","AC","AD"]
    res["AE"] = sum(1 for k in keys if res[k] not in ("通过","不适用"))
    fatal = res["Q"] == "不符" or res["AD"] == "不符" or c["price"] < lo - 1e-9
    if ch == "CH-DY":
        major = ["R","S","U","Z","AC"]; minor = "T"
    else:
        major = ["R","S","T","U","Z","AC"]; minor = None
    if fatal: res["AF"] = "致命"
    elif any(res[k] == "缺陷" for k in major) or res["X"] == "违规": res["AF"] = "严重"
    elif minor and res[minor] == "缺陷": res["AF"] = "一般"
    else: res["AF"] = "无"
    res["AG"] = "就绪" if res["AE"] == 0 else ("阻断" if res["AF"] == "致命" else ("严重待整改" if res["AF"] == "严重" else "轻微待整改"))
    return res

def attr_check_formula(ch, j, r):
    """属性j核验公式；返回 (公式, 期望)。"""
    name, kind, col = ATTR_SPEC[ch][j]
    sub = "HIJK"[j]; ck = "RSTU"[j]
    if name is None: return None, "不适用"
    if kind == "eq":
        return (f'=IF({sub}{r}=VLOOKUP($B{r},{MASTER},{col},FALSE),"通过","缺陷")', None)
    return (f'=IF(COUNTIFS({TAGS.split("!")[0]}!$A$28:$A$51,$B{r},{TAGS.split("!")[0]}!$B$28:$B$51,{sub}{r})>0,"通过","缺陷")', None)

wb = openpyxl.Workbook(); wb.remove(wb.active)

# ---------- Sheet1 上架就绪总览 ----------
ws = wb.create_sheet("上架就绪总览")
ws.cell(1,1,f"{ENTITY} · {BATCH} 上架属性核验总览").font = TF
ws.merge_cells("A1:F1")
pairs = [
 ("委托主体", f"{COMPANY}（品牌：{ENTITY}）"),
 ("核验批次", f"{BATCH}（2026冬季备货批次）"),
 ("核验基准日", BASE_DATE.isoformat()),
 ("统一上架日", LAUNCH_DATE.isoformat()),
 ("上架窗口", f"{WINDOW_START.isoformat()} ~ {WINDOW_END.isoformat()}"),
]
for i,(k,v) in enumerate(pairs):
    put(ws,3+i,1,k,bold=True); put(ws,3+i,2,v); ws.merge_cells(start_row=3+i,start_column=2,end_row=3+i,end_column=6)
hdr = ["指标","数值","口径"]
for j,h in enumerate(hdr,1): put(ws,10,j,h,bold=True,fill=HDR)
ov = [
 ("SKU数",12,"SKU批次确认表行数"),
 ("渠道数",5,"天猫/京东/抖音/拼多多/Amazon US"),
 ("配置单元总数",("=COUNTA('渠道配置核验'!$A$4:$A$63)",60),"SKU×渠道=60"),
 ("缺陷总数",("=COUNTA('缺陷清单与修正值'!$A$4:$A$23)",20),"缺陷清单行数（含SKU级）"),
 ("致命缺陷数",("=COUNTIF('缺陷清单与修正值'!$F$4:$F$23,\"致命\")",8),"硬门禁缺陷"),
 ("严重缺陷数",("=COUNTIF('缺陷清单与修正值'!$F$4:$F$23,\"严重\")",10),"上架日前整改"),
 ("一般缺陷数",("=COUNTIF('缺陷清单与修正值'!$F$4:$F$23,\"一般\")",2),"上架日前整改"),
 ("就绪单元数",("=COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"就绪\")",42),"9项核验全通过"),
 ("轻微待整改单元",("=COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"轻微待整改\")",2),"仅一般缺陷"),
 ("严重待整改单元",("=COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"严重待整改\")",10),"存在严重缺陷"),
 ("阻断单元数",("=COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"阻断\")",6),"存在致命缺陷"),
 ("就绪SKU数",("=COUNTIF('SKU就绪汇总'!$L$4:$L$15,\"就绪\")",2),"无任何缺陷"),
 ("待整改SKU数",("=COUNTIF('SKU就绪汇总'!$L$4:$L$15,\"待整改\")",4),"有缺陷无致命"),
 ("阻断SKU数",("=COUNTIF('SKU就绪汇总'!$L$4:$L$15,\"阻断\")",6),"存在致命缺陷"),
 ("批次管控结论",("=IF(COUNTIF('缺陷清单与修正值'!$F$4:$F$23,\"致命\")=0,\"按计划上架\",\"整改后复核上架\")","整改后复核上架"),"致命缺陷未清零"),
]
for i,(k,v,note) in enumerate(ov):
    r = 11+i
    put(ws,r,1,k,bold=True)
    if isinstance(v,tuple): fput(ws,r,2,v[0],v[1],INT if isinstance(v[1],int) else None)
    else: put(ws,r,2,v)
    put(ws,r,3,note)
ws.column_dimensions["A"].width = 18; ws.column_dimensions["B"].width = 16; ws.column_dimensions["C"].width = 40
wrap_all(ws,1)

# ---------- Sheet2 SKU批次确认 ----------
ws = sheet_table(wb,BATCHS,f"{BATCH} · SKU批次确认（12个SKU）",
 ["SKU编码","商品名称","一级类目","批次号","上架计划日","备货数量","必备证书编号","证书有效期至",
  "批次核验","计划日核验","数量核验","证书核验","批次缺陷数","批次致命数","批次状态"],
 [],widths={1:10,2:26,3:10,4:12,5:12,6:10,7:20,8:12,9:10,10:10,11:10,12:10,13:11,14:11,15:10},
 fmts={5:DATEFMT,6:INT,8:DATEFMT})
# sheet_table with empty rows then manual fill below (need formulas)
for i,s in enumerate(SKU):
    r = 4+i; mr = master_row(s)
    put(ws,r,1,s[0]); put(ws,r,2,s[1]); put(ws,r,3,s[2])
    put(ws,r,4,mr[17])                      # 批次号（BY-1006缺陷值BS-2026WA）
    put(ws,r,5,LAUNCH_DATE,DATEFMT)
    put(ws,r,6,s[15],INT)
    put(ws,r,7,s[17])                       # 证书编号
    cert = CERT_BY_SKU[s[0]]
    fput(ws,r,8,f"=VLOOKUP(G{r},{CERTS_},4,FALSE)",float(to_excel(dt(cert[3]))),DATEFMT)
    fput(ws,r,9,f"=IF(D{r}={BATCHREF},\"通过\",\"不符\")","通过" if s[20]==BATCH else "不符")
    fput(ws,r,10,f"=IF(E{r}={DAYREF},\"通过\",\"不符\")","通过")
    fput(ws,r,11,f"=IF(F{r}>0,\"通过\",\"缺陷\")","通过")
    fput(ws,r,12,f"=IF(H{r}>={DAYREF},\"通过\",\"过期\")","通过" if dt(cert[3])>=LAUNCH_DATE else "过期")
    fput(ws,r,13,f"=((I{r}<>\"通过\"))+((J{r}<>\"通过\"))+((K{r}<>\"通过\"))+((L{r}<>\"通过\"))",
         len(SKU_BDEF[s[0]]),INT)
    fput(ws,r,14,f"=IF(I{r}=\"不符\",1,0)+IF(L{r}=\"过期\",1,0)",
         sum(1 for d in SKU_BDEF[s[0]] if d[2]=="致命"),INT)
    st = "通过" if len(SKU_BDEF[s[0]])==0 else "不通过"
    fput(ws,r,15,f"=IF(M{r}=0,\"通过\",\"不通过\")",st)
ws.cell(17,1,"说明：批次号须=BS-2026WD；上架计划日=2026-12-15；备货数量>0；证书有效期须≥上架日。批次缺陷计入SKU就绪判定。").font=NF
ws.merge_cells("A17:O17")

# ---------- Sheet3 渠道配置核验（60单元×33列） ----------
nuke_headers = ["配置键","SKU编码","渠道编码","渠道名称","SKU一级类目","提交类目","应映射类目",
 "属性1提交","属性2提交","属性3提交","属性4提交","刊登价","币种","主图数量","视频时长秒","认证编号",
 "类目核验","属性1核验","属性2核验","属性3核验","属性4核验","价格下限","价格上限","价格核验",
 "主图下限","主图核验","视频下限","视频必填","视频核验","认证核验","缺陷数","最高缺陷级","就绪判定"]
ws = sheet_table(wb,NUKE,f"{BATCH} · 渠道属性配置核验（60个配置单元）",nuke_headers,[],
 widths={1:16,2:10,3:9,4:18,5:10,6:38,7:38,8:16,9:14,10:14,11:14,12:10,13:6,14:9,15:11,16:20,
         17:9,18:9,19:9,20:9,21:9,22:10,23:10,24:9,25:9,26:9,27:9,28:9,29:9,30:9,31:8,32:11,33:12},
 fmts={5:DATEFMT})
for k,c in enumerate(CELLS):
    r = 4+k; s = SKU_MAP[c["sku"]]; ch = c["ch"]; cm = check_map(c); spec = ATTR_SPEC[ch]
    put(ws,r,1,c["key"]); put(ws,r,2,c["sku"]); put(ws,r,3,c["ch"])
    fput(ws,r,4,f"=VLOOKUP($C{r},{ASPEC},2,FALSE)",CH_NAME[ch])
    put(ws,r,5,s[2])
    put(ws,r,6,c["sub_cat"])
    fput(ws,r,7,f"=VLOOKUP($A{r},{MAPS},4,FALSE)",c["exp_cat"])
    for j in range(4):
        put(ws,r,8+j,c["attrs"][j])
    put(ws,r,12,c["price"],NUM2); put(ws,r,13,c["ccy"]); put(ws,r,14,c["img"],INT)
    put(ws,r,15,c["vid"],INT); put(ws,r,16,c["cert"])
    fput(ws,r,17,f"=IF(F{r}=G{r},\"通过\",\"不符\")",cm["Q"])
    for j in range(4):
        ck = "RSTU"[j]
        fml, _ = attr_check_formula(ch,j,r)
        if fml is None: put(ws,r,18+j,"不适用")
        else:
            # 期望值从check_map取
            fput(ws,r,18+j,fml,cm[ck])
    fput(ws,r,22,f"=IF(M{r}=\"USD\",ROUND(VLOOKUP($B{r},{MASTER},15,FALSE)/{FXREF},2),VLOOKUP($B{r},{MASTER},15,FALSE))",cm["V"],NUM2)
    fput(ws,r,23,f"=IF(M{r}=\"USD\",ROUND(VLOOKUP($B{r},{MASTER},14,FALSE)/{FXREF},2),VLOOKUP($B{r},{MASTER},14,FALSE))",cm["W"],NUM2)
    fput(ws,r,24,f"=IF(AND(L{r}>=V{r},L{r}<=W{r}),\"通过\",\"违规\")",cm["X"])
    fput(ws,r,25,f"=VLOOKUP($C{r},{COMPL},3,FALSE)",cm["Y"],INT)
    fput(ws,r,26,f"=IF(N{r}>=Y{r},\"通过\",\"缺陷\")",cm["Z"])
    fput(ws,r,27,f"=VLOOKUP($C{r},{COMPL},4,FALSE)",cm["AA"],INT)
    fput(ws,r,28,f"=VLOOKUP($C{r},{COMPL},5,FALSE)",cm["AB"],INT)
    fput(ws,r,29,f"=IF(AB{r}=1,IF(O{r}>=AA{r},\"通过\",\"缺陷\"),IF(OR(O{r}=0,O{r}>=AA{r}),\"通过\",\"缺陷\"))",cm["AC"])
    fput(ws,r,30,f"=IF(P{r}=VLOOKUP($B{r},{MASTER},20,FALSE),\"通过\",\"不符\")",cm["AD"])
    cnt_formula = (f"=((Q{r}<>\"通过\")*(Q{r}<>\"不适用\"))+((R{r}<>\"通过\")*(R{r}<>\"不适用\"))"
                   f"+((S{r}<>\"通过\")*(S{r}<>\"不适用\"))+((T{r}<>\"通过\")*(T{r}<>\"不适用\"))"
                   f"+((U{r}<>\"通过\")*(U{r}<>\"不适用\"))+((X{r}<>\"通过\")*(X{r}<>\"不适用\"))"
                   f"+((Z{r}<>\"通过\")*(Z{r}<>\"不适用\"))+((AC{r}<>\"通过\")*(AC{r}<>\"不适用\"))"
                   f"+((AD{r}<>\"通过\")*(AD{r}<>\"不适用\"))")
    fput(ws,r,31,cnt_formula,cm["AE"],INT)
    if ch == "CH-DY":
        af = (f"=IF(OR(Q{r}=\"不符\",AD{r}=\"不符\",L{r}<V{r}),\"致命\","
              f"IF(OR(R{r}=\"缺陷\",S{r}=\"缺陷\",U{r}=\"缺陷\",Z{r}=\"缺陷\",AC{r}=\"缺陷\",X{r}=\"违规\"),\"严重\","
              f"IF(T{r}=\"缺陷\",\"一般\",\"无\")))")
    else:
        af = (f"=IF(OR(Q{r}=\"不符\",AD{r}=\"不符\",L{r}<V{r}),\"致命\","
              f"IF(OR(R{r}=\"缺陷\",S{r}=\"缺陷\",T{r}=\"缺陷\",U{r}=\"缺陷\",Z{r}=\"缺陷\",AC{r}=\"缺陷\",X{r}=\"违规\"),\"严重\",\"无\"))")
    fput(ws,r,32,af,cm["AF"])
    fput(ws,r,33,f"=IF(AE{r}=0,\"就绪\",IF(AF{r}=\"致命\",\"阻断\",IF(AF{r}=\"严重\",\"严重待整改\",\"轻微待整改\")))",cm["AG"])
ws.cell(65,1,"核验口径：类目=附件02应映射类目；属性=与SKU主数据一致（卖点∈允许卖点域）；价格=MAP≤刊登价≤SRP（USD按7.10换算）；"
              "主图/视频按渠道合规矩阵；认证编号=SKU必备证书。缺陷数按未通过核验项计；最高缺陷级取致命>严重>一般；就绪判定见附件05。").font=NF
ws.merge_cells("A65:AG65")

# ---------- Sheet4 缺陷清单与修正值 ----------
BASIS = {
 ("类目映射","类目映射错误"):"提交类目与附件02应映射类目不一致",
 ("渠道定价","刊登价低于MAP底价"):"刊登价低于该SKU的MAP底价（附件04定价规则）",
 ("渠道定价","刊登价超出建议零售价"):"刊登价高于该SKU建议零售价",
 ("合规要求","主图数量不足"):"主图数量低于渠道合规矩阵下限",
 ("合规要求","视频时长不足"):"选填视频提供但低于渠道时长下限",
 ("合规要求","视频时长不足（必填）"):"必填视频缺失或低于渠道时长下限",
 ("合规要求","认证编号不符"):"刊登认证编号与SKU必备证书编号不一致",
 ("批次确认","批次号错误"):"SKU批次号与本批次BS-2026WD不一致",
 ("批次确认","必备证书已过期"):"必备证书有效期未覆盖统一上架日2026-12-15",
}
for _fn in ["材质","适用月龄","规格型号","包装规格","成分/功效","材质EN","适用月龄EN","产地","产地EN"]:
    for _suf in ["不符","缺失"]:
        BASIS[("渠道属性",f"{_fn}{_suf}")] = f"属性值与SKU主数据{_fn}字段{'不一致' if _suf=='不符' else '缺失'}"
BASIS[("渠道属性","卖点标签非法")] = "卖点属性值不在SKU允许卖点标签域内"
DEFROWS = []   # (sku,ch_or_None,dim,type,sev,sub,fix,basis,is_sku_level)
for s in SKU:
    for c in [x for x in CELLS if x["sku"]==s[0]]:
        for d in c["defects"]:
            fix = d[4]
            if d[1] == "卖点标签非法":
                fix = f"改为允许卖点域内标签（如主推卖点「{s[18]}」）"
            DEFROWS.append((s[0],c["ch"],d[0],d[1],d[2],d[3],fix,BASIS[(d[0],d[1])],False))
    for d in SKU_BDEF[s[0]]:
        DEFROWS.append((s[0],"—",d[0],d[1],d[2],d[3],d[4],BASIS[(d[0],d[1])],True))
assert len(DEFROWS) == 20
ws = sheet_table(wb,DEFSL,f"{BATCH} · 缺陷清单与修正值（{len(DEFROWS)}项）",
 ["缺陷ID","SKU编码","渠道编码","缺陷维度","缺陷类型","严重级","提交值","应为值/修正值","判定依据","复核单元缺陷数"],
 [[f"D{i+1:02d}"]+list(r[0:2])+list(r[2:8])+[""] for i,r in enumerate(DEFROWS)],
 widths={1:8,2:10,3:9,4:12,5:20,6:8,7:34,8:34,9:44,10:14})
# 上面rows把J列留空占位，逐行写公式/修正
for i,r in enumerate(DEFROWS):
    row = 4+i
    # 列顺序: A ID B SKU C 渠道 D 维度 E 类型 F 严重级 G 提交值 H 修正值 I 依据 J 复核
    # sheet_table已写入 A..I（J为空串），现在覆盖J为公式
    key = r[0]+"|"+r[1] if not r[8] else r[0]+"|BATCH"
    ws.cell(row,10).value = None
    if r[8]:
        put(ws,row,10,"SKU级",None)
    else:
        fput(ws,row,10,f'=IFERROR(VLOOKUP("{key}",\'{NUKE}\'!$A$4:$AE$63,31,FALSE),"SKU级")',1,INT)
ws.cell(26,1,"修正值可直接回填附件03提交台账；致命缺陷未清零前对应SKU及渠道单元不得上架。").font=NF
ws.merge_cells("A26:J26")

# ---------- Sheet5 SKU就绪汇总 ----------
ws = sheet_table(wb,SKUSUM,f"{BATCH} · SKU就绪汇总（12个SKU）",
 ["SKU编码","商品名称","一级类目","就绪渠道数","轻微待整改数","严重待整改数","阻断渠道数",
  "批次缺陷数","批次致命数","渠道缺陷合计","SKU缺陷总数","SKU就绪判定","主要缺陷摘要"],[],
 widths={1:10,2:26,3:10,4:11,5:13,6:13,7:11,8:11,9:11,10:12,11:11,12:12,13:44},
 fmts={4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:INT})
sku_sum_rows = []
for i,s in enumerate(SKU):
    r = 4+i
    cells_s = [c for c in CELLS if c["sku"]==s[0]]
    vc = Counter(c["verdict"] for c in cells_s)
    chan_defs = sum(len(c["defects"]) for c in cells_s)
    bdefs = SKU_BDEF[s[0]]
    fput(ws,r,4,f"=COUNTIFS('{NUKE}'!$B$4:$B$63,$A{r},'{NUKE}'!$AG$4:$AG$63,\"就绪\")",vc.get("就绪",0),INT)
    fput(ws,r,5,f"=COUNTIFS('{NUKE}'!$B$4:$B$63,$A{r},'{NUKE}'!$AG$4:$AG$63,\"轻微待整改\")",vc.get("轻微待整改",0),INT)
    fput(ws,r,6,f"=COUNTIFS('{NUKE}'!$B$4:$B$63,$A{r},'{NUKE}'!$AG$4:$AG$63,\"严重待整改\")",vc.get("严重待整改",0),INT)
    fput(ws,r,7,f"=COUNTIFS('{NUKE}'!$B$4:$B$63,$A{r},'{NUKE}'!$AG$4:$AG$63,\"阻断\")",vc.get("阻断",0),INT)
    fput(ws,r,8,f"=VLOOKUP($A{r},'{BATCHS}'!$A$4:$O$15,13,FALSE)",len(bdefs),INT)
    fput(ws,r,9,f"=VLOOKUP($A{r},'{BATCHS}'!$A$4:$O$15,14,FALSE)",sum(1 for d in bdefs if d[2]=="致命"),INT)
    fput(ws,r,10,f"=SUMIFS('{NUKE}'!$AE$4:$AE$63,'{NUKE}'!$B$4:$B$63,$A{r})",chan_defs,INT)
    fput(ws,r,11,f"=J{r}+H{r}",chan_defs+len(bdefs),INT)
    verdict = SKU_VERDICT[s[0]]
    fput(ws,r,12,f"=IF(OR(G{r}>0,I{r}>0),\"阻断\",IF(K{r}=0,\"就绪\",\"待整改\"))",verdict)
    # 主要缺陷摘要
    parts = []
    for d in [d for c in cells_s for d in c["defects"]] + bdefs:
        parts.append(d[1])
    summ = "；".join(dict.fromkeys(parts)) if parts else "无缺陷"
    put(ws,r,13,summ)
    put(ws,r,1,s[0]); put(ws,r,2,s[1]); put(ws,r,3,s[2])
ws.cell(17,1,"SKU就绪判定：任一渠道单元阻断或批次确认存在致命缺陷→阻断；无任何缺陷→就绪；其余→待整改。").font=NF
ws.merge_cells("A17:M17")

# ---------- Sheet6 批次管控判定 ----------
ws = wb.create_sheet("批次管控判定")
ws.cell(1,1,f"{BATCH} · 渠道与批次上架管控判定").font = TF
ws.merge_cells("A1:I1")
for j,h in enumerate(["渠道编码","渠道名称","配置单元数","就绪","轻微待整改","严重待整改","阻断","可上架率","渠道判定"],1):
    put(ws,3,j,h,bold=True,fill=HDR)
r = 4
for ch in CH_ORDER:
    cv = CH_VERDICT[ch]
    put(ws,r,1,ch); put(ws,r,2,CH_NAME[ch])
    fput(ws,r,3,f"=COUNTIF('{NUKE}'!$C$4:$C$63,A{r})",12,INT)
    fput(ws,r,4,f"=COUNTIFS('{NUKE}'!$C$4:$C$63,A{r},'{NUKE}'!$AG$4:$AG$63,\"就绪\")",cv.get("就绪",0),INT)
    fput(ws,r,5,f"=COUNTIFS('{NUKE}'!$C$4:$C$63,A{r},'{NUKE}'!$AG$4:$AG$63,\"轻微待整改\")",cv.get("轻微待整改",0),INT)
    fput(ws,r,6,f"=COUNTIFS('{NUKE}'!$C$4:$C$63,A{r},'{NUKE}'!$AG$4:$AG$63,\"严重待整改\")",cv.get("严重待整改",0),INT)
    fput(ws,r,7,f"=COUNTIFS('{NUKE}'!$C$4:$C$63,A{r},'{NUKE}'!$AG$4:$AG$63,\"阻断\")",cv.get("阻断",0),INT)
    rate = (cv.get("就绪",0)+cv.get("轻微待整改",0))/12
    fput(ws,r,8,f"=(D{r}+E{r})/C{r}",rate,PCT6)
    g,f = cv.get("阻断",0), cv.get("严重待整改",0)+cv.get("轻微待整改",0)
    verdict = "整改后复核" if g>0 else ("可上架-有整改项" if f>0 else "可上架")
    fput(ws,r,9,f"=IF(G{r}>0,\"整改后复核\",IF(F{r}+E{r}>0,\"可上架-有整改项\",\"可上架\"))",verdict)
    r += 1
r += 1
put(ws,r,1,"SKU判定分布",bold=True); r += 1
for j,h in enumerate(["SKU就绪判定","SKU数","占比"],1): put(ws,r,j,h,bold=True,fill=HDR)
r += 1
for lab in ["就绪","待整改","阻断"]:
    put(ws,r,1,lab)
    fput(ws,r,2,f"=COUNTIF('{SKUSUM}'!$L$4:$L$15,A{r})",SKU_VERDICT_CNT.get(lab,0),INT)
    fput(ws,r,3,f"=B{r}/COUNTA('{SKUSUM}'!$A$4:$A$15)",SKU_VERDICT_CNT.get(lab,0)/12,PCT6)
    r += 1
r += 1
put(ws,r,1,"批次管控结论",bold=True); r += 1
concl = [
 ("致命缺陷单元数",("=COUNTIF('渠道配置核验'!$AF$4:$AF$63,\"致命\")",6),"存在致命缺陷的配置单元"),
 ("致命缺陷总数（含SKU级）",("=COUNTIF('缺陷清单与修正值'!$F$4:$F$23,\"致命\")",8),"含批次确认级致命缺陷"),
 ("可先行上架单元数",("=COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"就绪\")+COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"轻微待整改\")",44),"就绪+轻微待整改"),
 ("SKU可上架数",("=COUNTIF('SKU就绪汇总'!$L$4:$L$15,\"就绪\")",2),"SKU级就绪"),
 ("整改窗口天数",("='复算底稿'!$B$5-'复算底稿'!$B$4",5),"基准日→上架日"),
 ("批次管控结论",("=IF(COUNTIF('缺陷清单与修正值'!$F$4:$F$23,\"致命\")=0,\"按计划上架\",\"整改后复核上架\")","整改后复核上架"),"致命缺陷未清零"),
]
for k,(label,fml,note) in enumerate(concl):
    put(ws,r,1,label,bold=True)
    fput(ws,r,2,fml[0],fml[1],INT if isinstance(fml[1],int) else None)
    put(ws,r,3,note); r += 1
advices = [
 "管控建议1：6个阻断单元（致命缺陷）对应SKU须在上架日前完成类目/价格/MAP/认证修正并重新提交核验，未清零不得上架。",
 "管控建议2：10个严重待整改单元按缺陷清单修正值整改，修正后复核通过即可上架。",
 "管控建议3：2个轻微待整改单元（抖音卖点标签）可先行上架，限期替换为允许卖点域内标签。",
 "管控建议4：BY-1010必备证书2026-11-30到期，须完成证书续期并更新认证台账后方可上架。",
 "管控建议5：BY-1006批次号误挂BS-2026WA，须更正为BS-2026WD并同步仓储批次台账。",
]
for i,a in enumerate(advices):
    ws.cell(r+i,1,a).font = NF
    ws.merge_cells(start_row=r+i,start_column=1,end_row=r+i,end_column=9)
ws.column_dimensions["A"].width=22; ws.column_dimensions["B"].width=20
ws.column_dimensions["C"].width=12; ws.column_dimensions["D"].width=10; ws.column_dimensions["E"].width=12
ws.column_dimensions["F"].width=12; ws.column_dimensions["G"].width=10; ws.column_dimensions["H"].width=12; ws.column_dimensions["I"].width=16
wrap_all(ws,1)

# ---------- Sheet7 统计与核验 ----------
ws = sheet_table(wb,"统计与核验","统计闭合与勾稽核验",["核验项","公式值","期望值","差异","结果","说明"],[],
 widths={1:34,2:12,3:12,4:10,5:10,6:40})
vchecks = [
 ("SKU数（批次确认表）","=COUNTA('SKU批次确认'!$A$4:$A$15)",12),
 ("渠道数（属性要求表）","=COUNTA('复算底稿'!$A$118:$A$122)",5),
 ("配置单元数（核验表）","=COUNTA('渠道配置核验'!$A$4:$A$63)",60),
 ("类目映射行数（底稿）","=COUNTA('复算底稿'!$A$55:$A$114)",60),
 ("卖点标签域行数（底稿）","=COUNTA('复算底稿'!$A$28:$A$51)",24),
 ("认证台账行数（底稿）","=COUNTA('复算底稿'!$A$134:$A$145)",12),
 ("缺陷清单行数","=COUNTA('缺陷清单与修正值'!$A$4:$A$23)",20),
 ("单元就绪判定合计","=COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"就绪\")+COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"轻微待整改\")+COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"严重待整改\")+COUNTIF('渠道配置核验'!$AG$4:$AG$63,\"阻断\")",60),
 ("SKU就绪判定合计","=COUNTIF('SKU就绪汇总'!$L$4:$L$15,\"就绪\")+COUNTIF('SKU就绪汇总'!$L$4:$L$15,\"待整改\")+COUNTIF('SKU就绪汇总'!$L$4:$L$15,\"阻断\")",12),
 ("致命+严重+一般缺陷合计","=COUNTIF('缺陷清单与修正值'!$F$4:$F$23,\"致命\")+COUNTIF('缺陷清单与修正值'!$F$4:$F$23,\"严重\")+COUNTIF('缺陷清单与修正值'!$F$4:$F$23,\"一般\")",20),
 ("SKU级缺陷合计","=COUNTA('SKU批次确认'!$M$4:$M$15)-SUM('SKU批次确认'!$M$4:$M$15)+SUMPRODUCT('SKU批次确认'!$M$4:$M$15)",2),
]
# 第11项改用直接求和更稳：批次缺陷总数=SUM(M列)=2
vchecks[-1] = ("SKU批次确认缺陷合计","=SUM('SKU批次确认'!$M$4:$M$15)",2)
notes_map = {0:"SKU批次确认表数据行",1:"渠道属性要求表渠道行",2:"渠道配置核验表单元行",
 3:"类目映射表配置行",4:"卖点标签域行",5:"认证台账证书行",6:"缺陷清单条目",
 7:"四档单元判定之和=配置单元总数",8:"三档SKU判定之和=SKU总数",9:"三级缺陷分级之和=缺陷总数",10:"批次确认缺陷=批次号+证书过期"}
for i,(name,fml,exp) in enumerate(vchecks):
    r = 4+i
    put(ws,r,1,name,bold=True)
    fput(ws,r,2,fml,exp,INT)
    put(ws,r,3,exp,INT)
    fput(ws,r,4,f"=B{r}-C{r}",0,'0.00')
    fput(ws,r,5,f"=IF(D{r}=0,\"一致\",\"不一致\")","一致")
    put(ws,r,6,notes_map[i])
ws.cell(16,1,"全部核验项公式值与期望值差异=0，统计闭合。金额/数量均以实际计算为准。").font=NF
ws.merge_cells("A16:F16")

# ---------- Sheet8 复算底稿（参数+主数据+规则域，全部公式的取数底稿） ----------
ws = wb.create_sheet("复算底稿")
ws.cell(1,1,"复算底稿 · 全部公式取数来源（参数/主数据/规则域）").font = TF
ws.merge_cells("A1:X1")
# 参数区 r4-r8
put(ws,4,1,"核验基准日",bold=True); put(ws,4,2,BASE_DATE,DATEFMT)
put(ws,5,1,"统一上架日",bold=True); put(ws,5,2,LAUNCH_DATE,DATEFMT)
put(ws,6,1,"批次号",bold=True); put(ws,6,2,BATCH)
put(ws,7,1,"USD/CNY汇率",bold=True); put(ws,7,2,float(FX),'0.00')
put(ws,8,1,"价格口径",bold=True); put(ws,8,2,"MAP底价≤刊登价≤SRP；USD=ROUND(人民币价/7.10,2)")
ws.merge_cells("B8:X8")

def block(title, headers, rows, start, widths=None, fmts=None):
    """在start行写标题，start+2写表头，start+3起写数据；返回数据首行。"""
    ws.cell(start,1,title).font = TF
    ws.merge_cells(start_row=start,start_column=1,end_row=start,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,start+2,j,h,bold=True,fill=HDR)
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            put(ws,start+3+i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    wrap_all(ws,start+2)
    return start+3

# SKU主数据 r12表头 r13-24数据（MASTER=$A$13:$X$24）
block("SKU主数据（核验基准）",master_headers,master_rows,10,
 widths={1:10,2:26,3:10,4:14,5:20,6:20,7:24,8:10,9:14,10:14,11:12,12:14,13:9,14:11,15:10,16:10,17:12,18:14,19:12,20:20,21:10,22:14,23:10,24:10},
 fmts={13:NUM2,14:NUM2,15:NUM2,16:INT,19:DATEFMT})
# 卖点标签域 r27表头 r28-51（TAGS=$A$28:$B$51）
tag_rows2 = []
for s in SKU:
    for t in s[19].split("|"):
        tag_rows2.append([s[0],t])
block("SKU允许卖点标签域",["SKU编码","允许卖点标签"],tag_rows2,25,widths={1:10,2:16})
# 类目映射 r54表头 r55-114（MAPS=$A$55:$D$114）
block("SKU×渠道 应映射类目",["配置键","SKU编码","渠道编码","应映射类目"],
      [[k,su,ch,cat] for k,su,ch,cat in MAPPINGS],52,widths={1:16,2:10,3:9,4:52})
# 渠道属性要求 r117表头 r118-122（ASPEC=$A$118:$F$122）
block("渠道属性位要求",["渠道编码","渠道名称","属性1","属性2","属性3","属性4"],
      [[ch,CH_NAME[ch]]+attr_names[ch] for ch in CH_ORDER],115,widths={1:9,2:20,3:12,4:12,5:12,6:12})
# 渠道合规要求 r125表头 r126-130（COMPL=$A$126:$E$130）
comp_min = {"CH-TM":(5,15,0),"CH-JD":(3,10,0),"CH-DY":(3,10,1),"CH-PDD":(2,5,0),"CH-CB":(5,20,0)}
block("渠道合规要求矩阵",["渠道编码","渠道名称","主图下限","视频下限秒","视频必填"],
      [[ch,CH_NAME[ch],comp_min[ch][0],comp_min[ch][1],comp_min[ch][2]] for ch in CH_ORDER],123,
      widths={1:9,2:20,3:11,4:12,5:10},fmts={3:INT,4:INT,5:INT})
# 认证台账 r133表头 r134-145（CERTS=$A$134:$D$145）
block("SKU必备认证台账",["证书编号","SKU编码","检测项目","有效期至"],
      [[c[0],c[1],c[2],dt(c[3])] for c in CERTS],131,
      widths={1:20,2:10,3:34,4:12},fmts={4:DATEFMT})
ws.freeze_panes = "A4"

# ---------- 公式语义校验 + 保存 ----------
max_err = validate_formula_semantics(wb)
print("formula max_err:", max_err)
save_cached(wb, os.path.join(DEL,"上架属性核验工作簿.xlsx"))
print("deliverable saved")

# ============================================================
# spec.json / TASK.md / docs / stats.json / 品牌扫描
# ============================================================
ATTACH_NAMES = [
 "附件01_季节性备货批次与SKU主数据.xlsx",
 "附件02_渠道类目映射与属性要求.xlsx",
 "附件03_渠道属性配置提交台账.xlsx",
 "附件04_渠道定价MAP与合规要求矩阵.xlsx",
 "附件05_核验口径与缺陷分级规则.xlsx",
]
DELIV_NAME = "上架属性核验工作簿.xlsx"

SKILL_DESC = "商品上架发布工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品批次确认、渠道属性配置、合规核验、刊登提交与就绪判定的全流程质量门禁。"
ROLES_TXT = "商品数据专员、商品运营专员、类目运营、渠道运营专员、上架审核专员"
ABILITY_TXT = "商品渠道属性配置核验 ||| 渠道类目映射判定 ||| 渠道定价与MAP底价校验 ||| 渠道合规要求核对（认证/视频/图片） ||| 缺陷清单与修正值输出 ||| 上架就绪判定与批次管控 [5/6]"
QUALIFICATION = ("8年母婴零售商品上架与渠道运营经验，主导棉朵BloomBaby多渠道（天猫/京东/抖音/拼多多/Amazon）"
 "商品属性配置、类目映射、MAP底价与合规核验工作；熟悉GB 31701/GB 6675/GB 4806等母婴类目检测要求、"
 "渠道类目树差异映射、跨境刊登英文属性与USD换算、缺陷分级与上架门禁闭环。")

PROMPT = ("你是棉朵BloomBaby商品数据团队的商品数据专员，品牌主体为棉朵（上海）母婴科技有限公司。"
 "2026冬季备货批次BS-2026WD共12个SKU，须在统一上架日2026-12-15前完成5个渠道"
 "（天猫旗舰店、京东自营旗舰店、抖音商城、拼多多、Amazon US跨境）的刊登属性核验。"
 "渠道运营组已于2026-12-10一次性提交60个SKU×渠道配置单元的提交类目、渠道属性、刊登价、"
 "主图数量、视频时长与认证编号（附件03），数据未经核验；SKU主数据与批次字段见附件01，"
 "渠道类目映射与属性要求见附件02，定价MAP规则与渠道合规矩阵见附件04，核验口径与缺陷分级规则见附件05。\n\n"
 "请输出《上架属性核验工作簿》，须包含：①SKU批次确认（批次号/上架计划日/备货数量/必备证书有效性）；"
 "②60个配置单元逐项核验（类目映射判定、渠道属性一致性、刊登价MAP~SRP校验、主图/视频/认证合规）；"
 "③缺陷清单与修正值（按致命/严重/一般分级，逐项列示提交值与应为值/修正值）；"
 "④SKU级、渠道级、批次级上架就绪判定；⑤批次管控结论与整改建议。"
 "所有判定须由附件数据复算得出，缺陷分级与就绪档位严格按附件05规则执行，统计计数须闭合。")

STEPS = [
 "确认核验范围：12个SKU×5个渠道=60个配置单元，核验基准日2026-12-10、统一上架日2026-12-15、上架窗口12-14~12-18。",
 "商品批次确认：逐SKU核验批次号=BS-2026WD、上架计划日=2026-12-15、备货数量>0、必备证书有效期覆盖上架日，识别批次号错误与证书过期。",
 "渠道类目映射判定：逐单元比对提交类目与附件02应映射类目（渠道前缀+叶子类目，跨境用英文路径）。",
 "渠道属性配置核验：按各渠道属性位要求比对SKU主数据对应字段，抖音卖点属性须落在允许卖点标签域内。",
 "渠道定价与MAP底价校验：刊登价须满足MAP底价≤价≤SRP；Amazon US按USD=ROUND(人民币价/7.10,2)换算后比对。",
 "渠道合规要求核对：主图数量≥渠道下限、视频按必填/选填规则核验、认证编号与SKU必备证书一致。",
 "缺陷清单与修正值输出：按致命/严重/一般分级，逐项列示维度、类型、提交值与应为值/修正值。",
 "上架就绪判定与批次管控：单元级四档、SKU级三档、渠道级三档、批次级两档判定，输出整改窗口与管控建议。",
]

GOLDEN = ("核验完成。60个配置单元中：就绪42个、轻微待整改2个、严重待整改10个、阻断6个；"
 "SKU级：就绪2个（BY-1008、BY-1011）、待整改4个（BY-1003/BY-1007/BY-1009/BY-1012）、阻断6个"
 "（BY-1001/BY-1002/BY-1004/BY-1005/BY-1006/BY-1010）。共20项缺陷：致命8项（类目映射1、"
 "刊登价低于MAP底价4、认证编号不符1、批次号错误1、证书过期1）、严重10项、一般2项。\n\n"
 "关键缺陷：BY-1001×天猫提交类目错挂婴儿沐浴露路径；BY-1001×拼多多刊登价95.00元高于SRP 89.00元；"
 "BY-1002×京东94.00元低于MAP底价99.00元；BY-1002×抖音必填视频缺失；BY-1003×抖音/拼多多适用月龄属性不符/缺失；"
 "BY-1004×拼多多认证编号误用BY-1002证书、×抖音月龄不符；BY-1005×天猫规格型号不符、×Amazon US刊登价$15.00低于MAP$18.17；"
 "BY-1006批次号误挂BS-2026WA且×天猫视频8s不足、×拼多多75.00元低于MAP 79.00元；"
 "BY-1007×抖音卖点标签非法、×Amazon US主图4张不足；BY-1009×天猫材质不符、×京东包装规格不符；"
 "BY-1010×拼多多58.00元低于MAP 62.00元且必备证书2026-11-30已过期；BY-1012×抖音卖点标签非法。\n\n"
 "批次管控结论：致命缺陷未清零，判定为整改后复核上架；可先行上架单元44个（就绪42+轻微待整改2）；"
 "天猫/京东/拼多多/Amazon US四渠道存在阻断单元须整改后复核，抖音无阻断但有3个严重待整改与2个轻微待整改。")

RUBRICS = [
 ["商品批次确认正确性","识别BY-1006批次号误挂BS-2026WA、BY-1010必备证书2026-11-30过期；批次缺陷合计2项、批次致命数2","批次号/计划日/数量/证书有效性四项核验齐全，SKU级缺陷正确归集到批次确认维度","依据来源：附件01 SKU主数据批次字段、附件04认证台账有效期、附件05批次确认口径","批次缺陷=2、批次致命=2；差异容差0","允许把证书过期同时计入认证核验与批次确认，但SKU级判定须含致命","漏检批次号错误或证书过期，或把SKU级缺陷并入渠道单元统计"],
 ["渠道属性配置核验正确性","60单元按各渠道属性位要求与SKU主数据比对，识别8处属性缺陷（6严重+2一般卖点标签）","属性位映射正确（天猫材质/月龄/规格/成分、京东材质/月龄/包装/产地、抖音材质/月龄/卖点/规格、拼多多三属性、Amazon US英文三属性），空值按缺失判缺陷","依据来源：附件01主数据字段、附件02渠道属性要求、附件02卖点标签域","属性缺陷=8（严重6+一般2）；容差0","卖点标签非法统一判一般级；属性值全等判定不允许模糊匹配","把卖点非法误判为严重，或漏检BY-1003×拼多多空值属性"],
 ["类目映射判定正确性","识别BY-1001×天猫提交类目错挂「母婴>婴童洗护>婴童洗浴>婴儿沐浴露」，应为润肤乳路径","逐单元比对提交类目与附件02应映射类目，60单元中仅1处不符","依据来源：附件02类目映射表、附件03提交台账","类目缺陷=1；容差0","允许按类目前缀+叶子类目任一等价表述判定，但须指出具体错挂路径","漏检类目错挂，或误把其他单元类目判为缺陷"],
 ["渠道定价与MAP底价校验正确性","识别5处价格违规：4处刊登价低于MAP底价（致命）+1处高于SRP（严重）；Amazon US按USD=ROUND(人民币价/7.10,2)换算","价格区间判定方向正确（下限MAP致命、上限SRP严重），USD换算精确到分","依据来源：附件01 MAP底价/SRP、附件04定价规则与汇率","价格缺陷=5；USD换算容差±0.01","允许价格缺陷按渠道分组列示，但须覆盖全部5处","MAP/SRP判定方向写反，或USD未换算直接比人民币价"],
 ["渠道合规要求核对正确性","识别主图不足1处（BY-1007×Amazon US 4张<5张）、视频不足2处（BY-1002×抖音必填缺失、BY-1006×天猫8s<15s选填下限）、认证编号不符1处（BY-1004×拼多多）","主图/视频/认证三类合规逐渠道按矩阵核验，选填视频未提供不判缺陷","依据来源：附件04渠道合规要求矩阵、附件04认证台账","合规缺陷=4（图片1+视频2+认证1）；容差0","视频必填/选填口径按渠道矩阵执行；认证编号不符判致命","把选填视频0秒误判为缺陷，或漏检认证编号张冠李戴"],
 ["缺陷清单与修正值完整性","输出20项缺陷（致命8/严重10/一般2），逐项含维度、类型、严重级、提交值、应为值/修正值、判定依据","缺陷总数与分级计数闭合，每项缺陷可回溯到具体SKU×渠道单元或SKU级批次确认","依据来源：附件05缺陷分级规则、附件03提交台账","缺陷总数=20；致命8/严重10/一般2；容差0","允许缺陷清单按维度或严重级排序，但计数必须一致","缺陷数≠20，或修正值与主数据/映射表不一致"],
 ["上架就绪判定正确性","单元级：就绪42/轻微待整改2/严重待整改10/阻断6；SKU级：就绪2/待整改4/阻断6","四级判定档位正确：单元取最高缺陷级、SKU含批次确认致命即阻断、渠道按阻断单元数判定","依据来源：附件05就绪判定规则","60单元四档分布42/2/10/6；12 SKU三档分布2/4/6；容差0","允许就绪判定表以透视或分组形式呈现，但各档计数须一致","单元判定档位错误，或SKU级未计入批次确认致命缺陷"],
 ["批次管控结论正确性","批次结论=整改后复核上架（致命缺陷未清零）；可先行上架单元44个；SKU可上架数2个","批次门禁逻辑正确：致命缺陷>0即阻断批次上架；先行上架=就绪+轻微待整改单元","依据来源：附件05批次管控规则","先行上架单元=44；SKU可上架=2；批次结论唯一","允许给出分渠道整改优先级，但批次结论必须为整改后复核上架","误判为按计划上架，或先行上架单元数计算错误"],
 ["统计闭合与勾稽","各层级计数闭合：60单元=四档之和、12 SKU=三档之和、20缺陷=三级分级之和、渠道单元各12","所有汇总数字可由明细复算，差异=0","依据来源：附件05统计口径","闭合差异=0；容差0","允许增加透视表或数据透视视图辅助核对","出现计数不闭合或汇总与明细不一致"],
 ["核验洞察与整改建议（加分项）","给出分级整改优先级（致命清零→严重整改→一般修正）、5天整改窗口安排、证书续期与批次更正等专项建议","建议与缺陷分级和批次管控规则一致，具备可执行的责任人与时限","依据来源：附件05批次管控规则、缺陷清单","建议覆盖致命/严重/一般三档处置；窗口期=5天","允许建议形式多样（清单/甘特/分工表），但须与判定结果一致","建议与判定结果矛盾，或无视致命缺陷门禁"],
]
assert len(RUBRICS) == 10 and all(len(r)==7 for r in RUBRICS)

spec = {
 "tid": TID, "s2": S2, "s3": S3, "industry": INDUSTRY, "meta_hit": True,
 "skill_desc": SKILL_DESC, "roles": ROLES_TXT, "ability": ABILITY_TXT,
 "qualification": QUALIFICATION,
 "prompt": PROMPT,
 "attach_list": "；".join(ATTACH_NAMES),
 "long_attach1": "五份附件分别承载核验所需的全部输入与规则：附件01为SKU主数据与批次字段（核验基准）、附件02为渠道类目映射与属性要求（应然值）、附件03为渠道提交台账（被核验对象）、附件04为定价MAP规则与渠道合规矩阵、附件05为核验口径与缺陷分级规则；缺任一份均无法完成逐单元核验与分级判定。",
 "steps": STEPS,
 "golden": GOLDEN,
 "deliverable": DELIV_NAME,
 "long_attach2": "理想回复附件为上架属性核验工作簿，内含SKU批次确认、60单元逐项核验、缺陷清单与修正值、四级就绪判定与批次管控结论，全部判定由真实公式复算并与附件05规则一一对应，可独立验证缺陷分级与统计闭合。",
 "rubrics": RUBRICS,
 "online": False, "difficulty": "high",
 "position": "商品数据专员",
}
spec_path = os.path.join(HERE,"spec.json")
json.dump(spec, open(spec_path,"w"), ensure_ascii=False, indent=1)
print("spec.json written")

# ---------- TASK.md ----------
TASK_MD = f"""---
title: 配置商品渠道属性（上架属性核验）题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置商品渠道属性 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 商品上架发布工作流 |
| 三级Skill | 配置商品渠道属性 |
| 对应岗位 | {ROLES_TXT} |
| 状态 | 待领取 |
| 能力选择 | 商品渠道属性配置核验 \\|\\|\\| 渠道类目映射判定 \\|\\|\\| 渠道定价与MAP底价校验 \\|\\|\\| 渠道合规要求核对（认证/视频/图片） \\|\\|\\| 缺陷清单与修正值输出 \\|\\|\\| 上架就绪判定与批次管控 [5/6] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby「2026冬季备货批次BS-2026WD」12个SKU×5渠道（天猫旗舰店/京东自营旗舰店/抖音商城/拼多多/Amazon US跨境）=60个配置单元的季节性备货上架属性核验。核验基准日2026-12-10、统一上架日2026-12-15（窗口12-14~12-18）。渠道运营组已批量提交类目/属性/刊登价/主图/视频/认证编号但未经核验；任务链路为商品批次确认→渠道属性配置核验→类目映射判定→渠道定价与MAP底价校验→合规要求核对（认证/视频/图片）→缺陷清单与修正值→上架就绪判定与批次管控。

## 与同波其他题区隔

- 本题是**核验/就绪判定**向P1题（组二变体B verbatim，ability原文含 ` [5/6]` 异常后缀照抄）；同波T1（7709037487877001023）为**多渠道属性配置生成**向，二者同三级Skill但任务动作相反：T1从主数据生成各渠道属性，T2对已提交的渠道属性做核验、缺陷分级与上架门禁判定。
- 核心证据是60个SKU×渠道配置单元、9项逐单元核验（类目/4属性位/价格上下限/主图/视频/认证）、SKU级批次确认（批次号/计划日/数量/证书有效期）、四级就绪判定与批次管控门禁。
- 缺陷注入覆盖全部六项能力：类目错挂1处、属性不符/缺失6处+卖点非法2处、价格违规5处（4低于MAP致命+1超SRP严重）、合规缺陷4处（主图1/视频2/认证1）、SKU级批次确认缺陷2处（批次号/证书过期）。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用权威 brief 的 P1 组二变体B契约；ability原文6项但带 ` [5/6]` 后缀，按异常形态**只写 ability 字段、不写 ability_options/ability_pick**，answer.json 能力串逐字含 `[5/6]` 且全文件恰出现1次。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 核对。

## 关键数字（stats.json实算）

- 单元判定：60单元=就绪42+轻微待整改2+严重待整改10+阻断6；SKU判定：12个=就绪2+待整改4+阻断6。
- 缺陷总数20=致命8（6单元+2 SKU级）+严重10+一般2；维度分布：类目映射1、渠道属性8、渠道定价5、合规要求4、批次确认2。
- 渠道分布：天猫阻断1/严重3/就绪8；京东阻断1/严重1/就绪10；抖音严重3/一般2/就绪7；拼多多阻断3/严重2/就绪7；Amazon US严重1/阻断1/就绪10。
- 批次管控：致命缺陷未清零→整改后复核上架；可先行上架单元44（就绪42+轻微2）；SKU可上架2；整改窗口5天（2026-12-10~12-15）。
- 公式：{len(EXPECT)}个；OOXML缓存回读误差0；公式语义独立复算最大误差见stats.json。

## 产物清单

- attachments/：{ "、".join(ATTACH_NAMES) }
- deliverables/：{DELIV_NAME}
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
open(os.path.join(PKG,"TASK.md"),"w").write(TASK_MD)

DOCS = f"""---
title: 配置商品渠道属性（上架属性核验）题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 配置商品渠道属性（上架属性核验）

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 商品上架发布工作流 |
| 三级Skill | 配置商品渠道属性 |
| 场景 | 季节性备货上架属性核验：12SKU×5渠道60配置单元的批次确认、属性核验、类目映射、MAP定价、合规核对、缺陷分级与四级就绪判定 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力（verbatim，含 [5/6] 后缀）：商品渠道属性配置核验、渠道类目映射判定、渠道定价与MAP底价校验、渠道合规要求核对（认证/视频/图片）、缺陷清单与修正值输出、上架就绪判定与批次管控。
- ability 变体B：不写 ability_options/ability_pick，answer.json 能力串逐字含 ` [5/6]`。
- difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 核验对象：渠道运营组2026-12-10提交的60个SKU×渠道配置单元（天猫/京东/抖音/拼多多/Amazon US）。
- SKU批次确认：批次号=BS-2026WD、上架计划日=2026-12-15、备货数量>0、必备证书有效期≥上架日。
- 渠道属性核验：各渠道固定属性位（天猫4/京东4/抖音4含卖点/拼多多3/Amazon US英文3），与SKU主数据全等；卖点∈允许卖点标签域。
- 类目映射：提交类目=渠道前缀+叶子类目（中文渠道>分隔，Amazon US " > "分隔+英文叶子）。
- 定价：MAP底价≤刊登价≤SRP；USD=ROUND(人民币价/7.10,2)；低于MAP=致命、高于SRP=严重。
- 合规：主图≥渠道下限；视频必填/选填分渠道；认证编号=SKU必备证书。
- 缺陷分级：致命（类目/低于MAP/认证不符/批次号/证书过期）、严重（超SRP/属性不符/图片/视频）、一般（卖点标签非法）。
- 就绪判定：单元四档（就绪/轻微/严重/阻断）、SKU三档（就绪/待整改/阻断）、渠道三档、批次两档（按计划上架/整改后复核上架）。

## 与同波题目的实质区隔

本题是「配置商品渠道属性」P1题（组二变体B），任务动作为**核验与就绪判定**；同波T1（7709037487877001023）同三级Skill但为**多渠道属性配置生成**（从主数据产出各渠道属性）。本题输入侧含已提交的渠道属性台账（含缺陷），输出侧为缺陷清单+四级就绪判定+批次管控门禁；T1无提交台账、无缺陷分级。

## 关键数字（stats.json实算）

- 单元判定60=就绪42+轻微待整改2+严重待整改10+阻断6；SKU判定12=就绪2+待整改4+阻断6。
- 缺陷20=致命8+严重10+一般2；维度：类目映射1/渠道属性8/渠道定价5/合规要求4/批次确认2。
- 渠道：天猫阻断1严重3就绪8；京东阻断1严重1就绪10；抖音严重3一般2就绪7；拼多多阻断3严重2就绪7；Amazon US严重1阻断1就绪10。
- 批次管控：整改后复核上架；先行上架44单元；SKU可上架2；整改窗口5天。
- 公式：{len(EXPECT)}个；OOXML缓存回读误差0；公式语义独立复算最大误差见stats.json。

## 产物清单

- attachments/：{ "、".join(ATTACH_NAMES) }
- deliverables/：{DELIV_NAME}
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
os.makedirs(os.path.join(ROOT,"docs","tasks"),exist_ok=True)
open(os.path.join(ROOT,"docs","tasks",f"{TID}.md"),"w").write(DOCS)
print("TASK.md + docs written")

# ---------- stats.json ----------
stats = {
 "tid": TID, "generated_date": TODAY,
 "batch": BATCH, "base_date": BASE_DATE.isoformat(), "launch_date": LAUNCH_DATE.isoformat(),
 "window": [WINDOW_START.isoformat(), WINDOW_END.isoformat()],
 "sku_count": len(SKU), "channel_count": len(CH_ORDER), "cell_count": len(CELLS),
 "cell_verdict": dict(VERDICT_CNT), "sku_verdict": dict(SKU_VERDICT_CNT),
 "channel_verdict": {ch: dict(CH_VERDICT[ch]) for ch in CH_ORDER},
 "defect_total": TOTAL_DEFECTS,
 "defect_severity_cell": dict(SEV_CNT),
 "defect_severity_total": {"致命": FATAL_TOTAL, "严重": SEV_CNT["严重"], "一般": SEV_CNT["一般"]},
 "defect_dimension_cell": dict(DIM_CNT), "defect_dimension_sku": dict(BATCH_DIM_CNT),
 "batch_defects": {s[0]: len(SKU_BDEF[s[0]]) for s in SKU if SKU_BDEF[s[0]]},
 "ready_cells": VERDICT_CNT.get("就绪",0)+VERDICT_CNT.get("轻微待整改",0),
 "sku_ready": SKU_VERDICT_CNT.get("就绪",0),
 "batch_verdict": "整改后复核上架",
 "formula_count": len(EXPECT),
 "cache_count": len(EXPECT),
 "formula_max_err": max_err,
 "attachments": ATTACH_NAMES, "deliverable": DELIV_NAME,
}
json.dump(stats, open(os.path.join(HERE,"stats.json"),"w"), ensure_ascii=False, indent=1)
print("stats.json written; formulas:", len(EXPECT))

# ---------- 品牌红线扫描 ----------
BANNED = ["朵芽","Dooya","dooya","乐购优品"]
hits = []
def scan_text(label, text):
    for b in BANNED:
        if b in text: hits.append((label,b))
import glob as _g
for p in _g.glob(os.path.join(ATT,"*.xlsx"))+_g.glob(os.path.join(DEL,"*.xlsx")):
    with zipfile.ZipFile(p) as z:
        for n in z.namelist():
            if n.endswith(".xml") or n.endswith(".rels"):
                try: scan_text(os.path.basename(p)+":"+n, z.read(n).decode("utf-8","ignore"))
                except Exception: pass
for p in [spec_path, os.path.join(PKG,"TASK.md"), os.path.join(ROOT,"docs","tasks",f"{TID}.md")]:
    scan_text(os.path.basename(p), open(p).read())
assert not hits, hits
print("brand scan clean")
print("ALL DONE")
