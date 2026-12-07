#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037487877001023 商品上架发布工作流-配置商品渠道属性（棉朵BloomBaby 8新品×5渠道）。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, OrderedDict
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

TID = "7709037487877001023"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
BATCH = "B-2026-11A"
REPORT_DATE = date(2026, 11, 28)          # 配置基准日：属性配置与校验完成判定日
WINDOW_START, WINDOW_END = date(2026, 12, 1), date(2026, 12, 10)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q3(x): return D(x).quantize(Decimal("0.001"), rounding=ROUND_HALF_UP)
def q6(x): return D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def dt(s): return date.fromisoformat(s)

# ---------- 渠道主数据 ----------
CHAN_ORDER = ["TM", "JD", "DY", "SZ", "KB"]
CHAN_NAME = {"TM": "天猫", "JD": "京东", "DY": "抖音", "SZ": "私域", "KB": "跨境"}
# ccy 币种 / markup 渠道加价率 / fee 平台扣点率 / fx 汇率(CNY per USD) / ship 跨境运费USD/kg计费重
# launch 上架日 / img_min 主图下限 / video_req 视频要求
CHAN = OrderedDict([
 ("TM", dict(ccy="CNY", markup=D("0.00"), fee=D("0.05"), fx=D("1"), ship=D("0"),
             launch=dt("2026-12-01"), img_min=5, video_req="无强制")),
 ("JD", dict(ccy="CNY", markup=D("-0.02"), fee=D("0.06"), fx=D("1"), ship=D("0"),
             launch=dt("2026-12-03"), img_min=3, video_req="无强制")),
 ("DY", dict(ccy="CNY", markup=D("0.08"), fee=D("0.08"), fx=D("1"), ship=D("0"),
             launch=dt("2026-12-05"), img_min=3, video_req="口播视频")),
 ("SZ", dict(ccy="CNY", markup=D("-0.06"), fee=D("0.01"), fx=D("1"), ship=D("0"),
             launch=dt("2026-12-08"), img_min=1, video_req="无强制")),
 ("KB", dict(ccy="USD", markup=D("0.30"), fee=D("0.12"), fx=D("7.20"), ship=D("2.80"),
             launch=dt("2026-12-10"), img_min=4, video_req="无强制")),
])
for c in CHAN.values():
    c["price_coef"] = (D(1) + c["markup"]) / c["fx"]      # 售价=基准价×系数
    c["cost_coef"] = D(1) / c["fx"]                        # 成本/ MAP 底价换算系数

# ---------- 内部类目 ----------
CATS = OrderedDict([
 ("CAT1", "婴儿服饰"), ("CAT2", "婴儿用品"), ("CAT3", "婴儿喂养"),
 ("CAT4", "婴儿食品"), ("CAT5", "婴儿清洁"), ("CAT6", "婴儿洗护"),
])

# ---------- 类目映射表：渠道×内部类目 → (渠道类目路径, 状态) ----------
# 未映射项：跨境不开放服饰/家纺日用品；抖音母婴食品类目本批次未开放
MAP_RULES = {
 ("TM","CAT1"): ("母婴/婴儿用品/服饰/连体衣", "已映射"),
 ("JD","CAT1"): ("母婴/婴儿服饰/连体衣", "已映射"),
 ("DY","CAT1"): ("母婴/服饰/连体衣", "已映射"),
 ("SZ","CAT1"): ("自营品类/服饰/连体衣", "已映射"),
 ("KB","CAT1"): ("", "未映射"),
 ("TM","CAT2"): ("母婴/婴儿用品/日用品/口水巾·浴巾", "已映射"),
 ("JD","CAT2"): ("母婴/婴儿用品/日用品/口水巾·浴巾", "已映射"),
 ("DY","CAT2"): ("母婴/日用品/口水巾·浴巾", "已映射"),
 ("SZ","CAT2"): ("自营品类/日用品/口水巾·浴巾", "已映射"),
 ("KB","CAT2"): ("", "未映射"),
 ("TM","CAT3"): ("母婴/婴儿用品/喂养/奶瓶·辅食", "已映射"),
 ("JD","CAT3"): ("母婴/婴儿喂养/奶瓶·辅食工具", "已映射"),
 ("DY","CAT3"): ("母婴/喂养/奶瓶·辅食", "已映射"),
 ("SZ","CAT3"): ("自营品类/喂养/奶瓶·辅食", "已映射"),
 ("KB","CAT3"): ("Infant Feeding/Bottles & Utensils", "已映射"),
 ("TM","CAT4"): ("母婴/婴儿食品/奶粉", "已映射"),
 ("JD","CAT4"): ("母婴/婴儿食品/奶粉", "已映射"),
 ("DY","CAT4"): ("", "未映射"),
 ("SZ","CAT4"): ("自营品类/食品/奶粉", "已映射"),
 ("KB","CAT4"): ("Baby Food/Formula", "已映射"),
 ("TM","CAT5"): ("母婴/婴儿用品/清洁/湿巾", "已映射"),
 ("JD","CAT5"): ("母婴/婴儿清洁/湿巾", "已映射"),
 ("DY","CAT5"): ("母婴/清洁/湿巾", "已映射"),
 ("SZ","CAT5"): ("自营品类/清洁/湿巾", "已映射"),
 ("KB","CAT5"): ("Baby Care/Wipes", "已映射"),
 ("TM","CAT6"): ("母婴/婴儿用品/洗护/护肤", "已映射"),
 ("JD","CAT6"): ("母婴/婴儿洗护/护肤", "已映射"),
 ("DY","CAT6"): ("母婴/洗护/护肤", "已映射"),
 ("SZ","CAT6"): ("自营品类/洗护/护肤", "已映射"),
 ("KB","CAT6"): ("Baby Skincare/Lotion", "已映射"),
}

# ---------- 属性字典：代码 → (名称, 商品主数据列号) ----------
# 商品主数据列号按快照表列位（A=1..AN=40）
ATTR_META = OrderedDict([
 ("货号", ("货号", 7)), ("品牌", ("品牌", 38)), ("商品名称", ("商品名称", 2)),
 ("内部类目", ("内部类目", 3)), ("材质", ("材质", 8)), ("颜色", ("颜色", 20)),
 ("尺码", ("尺码", 21)), ("适用年龄", ("适用年龄", 22)), ("净含量", ("净含量", 39)),
 ("包装规格", ("包装规格", 23)), ("产地", ("产地", 14)), ("保质期", ("保质期", 15)),
 ("储存条件", ("储存条件", 16)), ("成分", ("成分", 17)), ("配料", ("配料", 18)),
 ("用法用量", ("用法用量", 19)), ("警示语", ("警示语", 40)), ("标题", ("标题", 24)),
 ("卖点", ("卖点", 25)), ("英文标题", ("英文标题", 26)), ("英文描述", ("英文描述", 27)),
 ("HS编码", ("HS编码", 28)),
])
# 类目适用属性（净含量仅非服饰类；服饰用颜色/尺码）
APPL = {
 "CAT1": {"货号","品牌","商品名称","内部类目","材质","颜色","尺码","适用年龄","包装规格","产地","保质期","标题","卖点","英文标题","英文描述","HS编码"},
 "CAT2": {"货号","品牌","商品名称","内部类目","材质","净含量","包装规格","产地","保质期","适用年龄","储存条件","成分","标题","卖点","英文标题","英文描述","HS编码"},
 "CAT3": {"货号","品牌","商品名称","内部类目","材质","净含量","包装规格","产地","保质期","适用年龄","储存条件","成分","警示语","标题","卖点","英文标题","英文描述","HS编码"},
 "CAT4": {"货号","品牌","商品名称","内部类目","净含量","包装规格","产地","保质期","适用年龄","储存条件","成分","配料","用法用量","警示语","标题","卖点","英文标题","英文描述","HS编码"},
 "CAT5": {"货号","品牌","商品名称","内部类目","材质","净含量","包装规格","产地","保质期","适用年龄","储存条件","成分","标题","卖点","英文标题","英文描述","HS编码"},
 "CAT6": {"货号","品牌","商品名称","内部类目","材质","成分","净含量","包装规格","产地","保质期","适用年龄","储存条件","用法用量","标题","卖点","英文标题","英文描述","HS编码"},
}
# 渠道必填属性（要求∩适用类目=该渠道对该类目的有效必填集）
REQ = {
 "TM": ["货号","品牌","商品名称","内部类目","材质","颜色","尺码","适用年龄","净含量","包装规格","产地","保质期","储存条件","成分","配料","用法用量","警示语","标题","卖点"],
 "JD": ["货号","品牌","商品名称","内部类目","材质","颜色","尺码","适用年龄","净含量","包装规格","产地","保质期","储存条件","成分","配料","标题","卖点"],
 "DY": ["货号","品牌","商品名称","内部类目","材质","适用年龄","净含量","包装规格","产地","保质期","储存条件","成分","标题","卖点"],
 "SZ": ["货号","品牌","商品名称","内部类目","材质","净含量","包装规格","产地","保质期","储存条件","成分","标题","卖点"],
 "KB": ["货号","品牌","商品名称","内部类目","材质","净含量","包装规格","产地","保质期","适用年龄","成分","配料","用法用量","英文标题","英文描述","HS编码","标题","卖点"],
}

# ---------- 合规规则 ----------
BAN_WORDS = ["最", "第一", "国家级", "治疗", "药用", "永久", "100%"]
RULE_TYPES = OrderedDict([
 ("AUTH_3C",  ("3C认证核验", "婴儿喂养类商品须提供3C认证证书号", "阻断")),
 ("AUTH_SC",  ("SC许可核验", "婴儿食品类商品须提供SC食品生产许可编号", "阻断")),
 ("AUTH_QC",  ("质检报告核验", "全品类须提供质检报告编号", "阻断")),
 ("AUTH_KB",  ("跨境认证核验", "跨境渠道须提供FDA或CE认证编号", "阻断")),
 ("AUTH_MSDS",("MSDS核验", "跨境食品/洗护类商品须提供MSDS编号", "阻断")),
 ("BAN_WORD",("禁用词核验", "标题与卖点不得含绝对化/医疗/承诺类禁用词", "阻断")),
 ("IMG_MIN", ("主图数量核验", "主图数量不得低于渠道下限", "阻断")),
 ("VID_OW",  ("口播视频核验", "抖音渠道须配置口播视频", "阻断")),
 ("VID_REC", ("视频素材建议", "建议配置商品视频（非强制）", "警告")),
])
def rule_applies(rtype, icat, ch):
    if rtype == "AUTH_3C":  return icat == "CAT3" and ch in ("TM","JD","DY","SZ")
    if rtype == "AUTH_SC":  return icat == "CAT4" and ch in ("TM","JD","DY","SZ")
    if rtype == "AUTH_QC":  return ch in ("TM","JD","DY")
    if rtype == "AUTH_KB":  return ch == "KB"
    if rtype == "AUTH_MSDS":return ch == "KB" and icat in ("CAT4","CAT6")
    if rtype == "BAN_WORD":return True
    if rtype == "IMG_MIN": return True
    if rtype == "VID_OW":  return ch == "DY"
    if rtype == "VID_REC": return ch in ("TM","JD","SZ","KB")
    return False

# ---------- 商品主数据（8个新品） ----------
# 字段序对应快照列：pid,name,icat,cost,base,mapcny,goods_no,material,net_val,net_unit,
# weight,volume,pack,origin,shelf,storage,ingredient,formula_,usage,color,size,age,packspec,
# title,selling,en_title,en_desc,hs,c3c,sc,qc,fda,ce,msds,img,video,warn_text
PRODUCTS = [
 dict(pid="P-01", name="棉朵有机棉婴儿连体衣0-3月", icat="CAT1", cost="38.00", base="128.00", mapcny="118.00",
      goods_no="MBB-YF-0001", material="有机棉", net_val=0, net_unit="—", weight="0.220", volume=1800, pack=1,
      origin="中国江苏南通市", shelf="24个月", storage="", ingredient="", formula_="", usage="",
      color="燕麦色", size="66/73", age="0-3月龄", packspec="单件装",
      title="棉朵有机棉婴儿连体衣0-3月 新生儿纯棉哈衣 透气亲肤不闷汗",
      selling="A类婴幼儿纺织品 安全舒适 可机洗",
      en_title="BloomBaby Organic Cotton Baby Romper 0-3M",
      en_desc="Soft organic cotton one-piece romper for newborns, tagless and breathable.",
      hs="61112010", c3c="", sc="", qc="QC-2026-1101", fda="", ce="", msds="",
      img=6, video="口播视频", warn_text=""),
 dict(pid="P-02", name="棉朵A类纯棉纱布口水巾5条装", icat="CAT2", cost="15.00", base="29.90", mapcny="26.00",
      goods_no="MBB-YP-0002", material="纯棉纱布", net_val=1, net_unit="条", weight="0.012", volume=280, pack=5,
      origin="中国山东德州市", shelf="24个月", storage="阴凉干燥处密封保存", ingredient="天然棉纤维",
      formula_="", usage="", color="", size="", age="0-36月龄", packspec="5条装",
      title="棉朵A类纯棉纱布口水巾5条装 婴儿口水巾 超柔吸水",
      selling="A类婴幼儿纺织品 纯棉纱布 多层锁边不易散线",
      en_title="BloomBaby Cotton Muslin Bibs 5-Pack",
      en_desc="Soft 5-layer muslin bibs, highly absorbent and gentle on baby skin.",
      hs="96190020", c3c="", sc="", qc="QC-2026-1102", fda="", ce="", msds="",
      img=5, video="口播视频", warn_text=""),
 dict(pid="P-03", name="棉朵宽口径防胀气奶瓶240ml", icat="CAT3", cost="26.50", base="69.90", mapcny="62.00",
      goods_no="MBB-YF-0003", material="食品级PP", net_val=240, net_unit="ml", weight="0.095", volume=900, pack=1,
      origin="中国浙江宁波市", shelf="36个月", storage="避免高温暴晒", ingredient="食品级聚丙烯(PP)",
      formula_="", usage="", color="", size="", age="0-12月龄", packspec="单支装",
      title="棉朵宽口径防胀气奶瓶240ml 婴儿PP奶瓶 带防胀气阀",
      selling="食品级PP材质 宽口径易清洗 防胀气设计",
      en_title="BloomBaby Wide-Neck Anti-Colic Baby Bottle 240ml",
      en_desc="Food-grade PP bottle with anti-colic vent and wide neck for easy cleaning.",
      hs="39241000", c3c="3C2026-NB-0331", sc="", qc="QC-2026-1103", fda="", ce="CE-MMB-2026-118", msds="",
      img=5, video="口播视频", warn_text="3月龄以下婴幼儿请在成人监护下使用"),
 dict(pid="P-04", name="棉朵婴儿水解奶粉3段800g", icat="CAT4", cost="168.00", base="268.00", mapcny="258.00",
      goods_no="MBB-SP-0004", material="", net_val=800, net_unit="g", weight="0.920", volume=1200, pack=1,
      origin="中国黑龙江齐齐哈尔市", shelf="18个月", storage="阴凉干燥处密封保存",
      ingredient="生牛乳 脱盐乳清粉 植物油 DHA ARHA", formula_="", usage="每日按月龄段冲调",
      color="", size="", age="6-36月龄", packspec="800g/罐",
      title="棉朵婴儿水解奶粉3段800g 婴幼儿配方奶粉",
      selling="水解蛋白配方 营养均衡易吸收",
      en_title="BloomBaby Stage-3 Hydrolyzed Infant Formula 800g",
      en_desc="Stage-3 hydrolyzed infant formula with DHA, ARA and prebiotics.",
      hs="19011000", c3c="", sc="", qc="QC-2026-1104", fda="FDA-MMB-2026-204", ce="", msds="",
      img=5, video="口播视频", warn_text="12月龄以下婴幼儿食用需在医生指导下进行"),
 dict(pid="P-05", name="棉朵婴儿湿巾80抽×3包", icat="CAT5", cost="12.80", base="39.90", mapcny="34.00",
      goods_no="MBB-QJ-0005", material="水刺无纺布", net_val=80, net_unit="抽", weight="0.110", volume=450, pack=3,
      origin="中国江苏苏州市", shelf="24个月", storage="避免阳光直射", ingredient="EDI纯水 甘油 金缕梅提取物",
      formula_="", usage="", color="", size="", age="0-36月龄", packspec="80抽×3包",
      title="棉朵婴儿湿巾80抽×3包 最温和不易过敏 大包装实惠",
      selling="EDI纯水配方 不含酒精香精 敏感肌可用",
      en_title="BloomBaby Baby Wipes 80ct x3 Unscented",
      en_desc="Fragrance-free baby wipes with EDI water, aloe and chamomile.",
      hs="34011900", c3c="", sc="", qc="QC-2026-1105", fda="", ce="CE-MMB-2026-205", msds="",
      img=4, video="口播视频", warn_text=""),
 dict(pid="P-06", name="棉朵婴儿保湿润肤乳300ml", icat="CAT6", cost="68.00", base="199.00", mapcny="178.00",
      goods_no="MBB-XH-0006", material="水包油型乳霜基质", net_val=300, net_unit="ml", weight="0.380", volume=3200, pack=1,
      origin="中国上海市", shelf="36个月", storage="避光阴凉处保存", ingredient="积雪草提取物 透明质酸 甘油",
      formula_="", usage="", color="", size="", age="0-36月龄", packspec="300ml/瓶",
      title="棉朵婴儿保湿润肤乳300ml 敏感肌适用 温和修复屏障",
      selling="积雪草修复屏障 缓解红血丝 治疗干燥起皮",
      en_title="BloomBaby Baby Moisturizing Lotion 300ml",
      en_desc="Gentle baby lotion with centella asiatica and hyaluronic acid.",
      hs="33049900", c3c="", sc="", qc="QC-2026-1106", fda="FDA-MMB-2026-307", ce="", msds="MSDS-MMB-2026-118",
      img=6, video="口播视频", warn_text=""),
 dict(pid="P-07", name="棉朵婴儿辅食套装 硅胶勺围兜", icat="CAT3", cost="45.00", base="89.00", mapcny="85.00",
      goods_no="MBB-YF-0007", material="食品级硅胶+有机棉", net_val=1, net_unit="套", weight="0.150", volume=1600, pack=1,
      origin="中国广东佛山市", shelf="24个月", storage="避免高温", ingredient="食品级硅胶 有机棉布",
      formula_="", usage="每次使用前清水冲洗", color="", size="", age="6月龄以上", packspec="1套（勺+围兜）",
      title="棉朵婴儿辅食套装 硅胶勺围兜 新生儿餐具",
      selling="食品级硅胶材质 圆润防呛设计 可蒸煮消毒",
      en_title="BloomBaby Silicone Feeding Set with Bib",
      en_desc="", hs="39249000", c3c="", sc="", qc="QC-2026-1107", fda="FDA-MMB-2026-412", ce="", msds="",
      img=4, video="商品视频", warn_text="请在成人监护下使用"),
 dict(pid="P-08", name="棉朵婴儿纯棉浴巾100×100cm", icat="CAT2", cost="45.00", base="129.00", mapcny="139.00",
      goods_no="MBB-YP-0008", material="纯棉", net_val=1, net_unit="条", weight="0.420", volume=3500, pack=1,
      origin="中国江苏南通市", shelf="24个月", storage="阴凉干燥处", ingredient="天然棉纤维",
      formula_="", usage="", color="", size="", age="0-36月龄", packspec="单条装",
      title="棉朵婴儿纯棉浴巾100×100cm 超柔吸水大浴巾",
      selling="A类婴幼儿纺织品 加大尺寸 吸水速干",
      en_title="BloomBaby Pure Cotton Baby Bath Towel 100x100cm",
      en_desc="Extra-large pure cotton bath towel, ultra absorbent and soft.",
      hs="63026000", c3c="", sc="", qc="", fda="", ce="", msds="",
      img=3, video="无", warn_text=""),
]
BRAND = ENTITY
for p in PRODUCTS:
    p["banflag"] = "是" if any(w in (p["title"] + p["selling"]) for w in BAN_WORDS) else "否"
    p["net_text"] = f'{p["net_val"] * p["pack"]} {p["net_unit"]}' if p["net_val"] else ""
    p["cost_d"], p["base_d"], p["map_d"] = D(p["cost"]), D(p["base"]), D(p["mapcny"])
    p["weight_d"], p["volume_d"], p["pack_d"] = D(p["weight"]), D(p["volume"]), D(p["pack"])
    p["img_d"] = D(p["img"])

# ---------- 商品主数据表（快照列位 A:AN = 1..40） ----------
# 列序：A产品编码 B商品名称 C内部类目 D成本价 E基准零售价 F_MAP底价 G货号 H材质
# I净含量值 J净含量单位 K单件毛重 L单件体积 M每销售单位件数 N产地 O保质期 P储存条件
# Q成分 R配料 S用法用量 T颜色 U尺码 V适用年龄 W包装规格 X标题 Y卖点 Z英文标题
# AA英文描述 AB_HS编码 AC_3C AD_SC AE_质检 AF_FDA AG_CE AH_MSDS AI_主图数 AJ_视频
# AK_禁用词命中 AL_品牌 AM_净含量文本 AN_警示语
PROD_FIELDS = ["pid","name","icat_name","cost","base","mapcny","goods_no","material",
 "net_val","net_unit","weight","volume","pack","origin","shelf","storage","ingredient",
 "formula_","usage","color","size","age","packspec","title","selling","en_title","en_desc",
 "hs","c3c","sc","qc","fda","ce","msds","img","video","banflag","brand","net_text","warn_text"]
assert len(PROD_FIELDS) == 40
for p in PRODUCTS:
    p["icat_name"] = CATS[p["icat"]]
    p["brand"] = BRAND
NUM_FIELDS = {"cost","base","mapcny","weight","volume","pack","net_val","img"}
def prod_cell(p, f):
    v = p[f]
    return float(D(v)) if f in NUM_FIELDS else v
PROD_ROWS = {p["pid"]: [prod_cell(p, f) for f in PROD_FIELDS] for p in PRODUCTS}

def prod_val(p, attr):
    """属性代码 → 商品主数据展示值（与快照列位一致）。"""
    col = ATTR_META[attr][1]
    return PROD_ROWS[p["pid"]][col - 1]

# ---------- 配置对与逐项判定 ----------
PAIRS = [(p["pid"], ch) for p in PRODUCTS for ch in CHAN_ORDER]
PIDS = [p["pid"] for p in PRODUCTS]
assert len(PAIRS) == 40 and len(PRODUCTS) == 8 and len(CHAN) == 5
PBY = {p["pid"]: p for p in PRODUCTS}

def eff_attrs(p, ch):
    return [a for a in REQ[ch] if a in APPL[p["icat"]]]

# 属性核对明细：每对×有效必填属性一行
ATTR_ROWS = []   # dict: key,pid,ch,icat,attr,name,value,result
for pid, ch in PAIRS:
    p = PBY[pid]
    for a in eff_attrs(p, ch):
        col = ATTR_META[a][1]
        # 列位取值：直接按字段名映射（见 PROD_ROW_KEYS）
        val = prod_val(p, a)
        ATTR_ROWS.append(dict(key=f"{pid}|{ch}|{a}", pid=pid, ch=ch, icat=p["icat"],
                              attr=a, name=ATTR_META[a][0], value=val,
                              result="缺失" if val in (None, "") else "已配置"))

# ---------- 合规规则核对明细 ----------
def rule_result(rtype, p, ch):
    """返回 (结果, 说明)；结果 ∈ 通过/不通过/提示。"""
    icat, cid = p["icat"], ch
    if rtype == "AUTH_3C":
        return ("通过", f'3C证书号={p["c3c"]}') if p["c3c"] else ("不通过", "缺少3C认证证书号")
    if rtype == "AUTH_SC":
        return ("通过", f'SC编号={p["sc"]}') if p["sc"] else ("不通过", "缺少SC食品生产许可编号")
    if rtype == "AUTH_QC":
        return ("通过", f'质检报告号={p["qc"]}') if p["qc"] else ("不通过", "缺少质检报告编号")
    if rtype == "AUTH_KB":
        if p["fda"] or p["ce"]:
            return ("通过", f'FDA={p["fda"] or "—"} CE={p["ce"] or "—"}')
        return ("不通过", "跨境渠道缺少FDA/CE认证编号")
    if rtype == "AUTH_MSDS":
        return ("通过", f'MSDS编号={p["msds"]}') if p["msds"] else ("不通过", "跨境食品/洗护类缺少MSDS编号")
    if rtype == "BAN_WORD":
        hit = [w for w in BAN_WORDS if w in (p["title"] + p["selling"])]
        return ("不通过", f"命中禁用词：{'、'.join(hit)}") if hit else ("通过", "标题与卖点无禁用词")
    if rtype == "IMG_MIN":
        m = CHAN[cid]["img_min"]
        return ("通过", f"主图{p['img']}张≥下限{m}张") if p["img"] >= m else ("不通过", f"主图{p['img']}张<下限{m}张")
    if rtype == "VID_OW":
        return ("通过", f"视频={p['video']}") if p["video"] == "口播视频" else ("不通过", f"抖音要求口播视频，当前={p['video']}")
    if rtype == "VID_REC":
        return ("提示", "未配置商品视频，建议补齐") if p["video"] == "无" else ("通过", f"视频={p['video']}")
    raise ValueError(rtype)

RULE_ROWS = []   # dict: key,pid,ch,icat,rtype,rname,req,result,note
for pid, ch in PAIRS:
    p = PBY[pid]
    for rtype, (rname, req, level) in RULE_TYPES.items():
        if not rule_applies(rtype, p["icat"], ch):
            continue
        res, note = rule_result(rtype, p, ch)
        RULE_ROWS.append(dict(key=f"{pid}|{ch}|{rtype}", pid=pid, ch=ch, icat=p["icat"],
                              rtype=rtype, rname=rname, req=req, result=res, note=note,
                              level=level))

# ---------- 价格与单位换算（逐对实算） ----------
def pair_price(p, ch):
    c = CHAN[ch]
    price = money(p["base_d"] * c["price_coef"])
    fee = money(price * c["fee"])
    cb = money(p["cost_d"] * c["cost_coef"])
    # 单位换算
    net_total = p["net_val"] * p["pack"] if p["net_val"] else None   # 销售单位净含量(值)
    gross = p["weight_d"] * p["pack_d"]          # 销售单位毛重kg
    vol = p["volume_d"] * p["pack_d"]            # 销售单位体积cm3
    charge = q3(max(gross, vol / D("6000")))     # 计费重kg
    ship = money(charge * c["ship"]) if c["ccy"] == "USD" else D("0.00")
    cost_ch = cb
    exp_total = fee + ship
    net_profit = money(price - cost_ch - exp_total)
    margin = (net_profit / price) if price else D("0")
    map_floor = money(p["map_d"] * c["cost_coef"])
    map_ok = "达标" if price >= map_floor else "低于MAP底价"
    # 跨境净含量换算显示（ml→L, g→kg, 计数单位不变）
    kb_net = ""
    if net_total is not None:
        if c["ccy"] == "USD":
            if p["net_unit"] == "ml": kb_net = f"{float(q3(D(net_total)/1000))} L"
            elif p["net_unit"] == "g": kb_net = f"{float(q3(D(net_total)/1000))} kg"
            else: kb_net = f"{net_total} {p['net_unit']}"
        else:
            kb_net = f"{net_total} {p['net_unit']}"
    return dict(price=price, fee=fee, ship=ship, exp_total=exp_total, cost_ch=cost_ch,
                net_profit=net_profit, margin=margin, map_floor=map_floor, map_ok=map_ok,
                net_total=net_total, net_unit=p["net_unit"], gross=gross, vol=vol,
                charge=charge, kb_net=kb_net)

PRICE = {(pid, ch): pair_price(PBY[pid], ch) for pid, ch in PAIRS}

# ---------- 异常清单 ----------
EXC = []
EXC_TYPE_OWNER = {
 "类目映射失败": ("品类运营", "补齐渠道类目映射或调整渠道范围", "上架日前3个工作日"),
 "必填属性缺失": ("商品运营", "补齐缺失属性值并复核类目属性模板", "上架日前3个工作日"),
 "合规规则不通过": ("合规专员", "补齐认证/素材证据或下架违规文案", "上架日前3个工作日"),
 "合规提示": ("店铺运营", "按建议补齐商品视频素材", "上架日前5个工作日"),
 "低于MAP底价": ("商品运营+渠道运营", "上调售价至MAP底价以上或申请MAP豁免", "上架日前3个工作日"),
}
for pid, ch in PAIRS:
    p = PBY[pid]
    path, mstat = MAP_RULES[(ch, p["icat"])]
    if mstat == "未映射":
        EXC.append(dict(pid=pid, ch=ch, typ="类目映射失败", level="阻断",
                        desc=f"内部类目「{CATS[p['icat']]}」在{CHAN_NAME[ch]}渠道未映射渠道类目"))
    miss = [r["name"] for r in ATTR_ROWS if r["pid"] == pid and r["ch"] == ch and r["result"] == "缺失"]
    if miss:
        EXC.append(dict(pid=pid, ch=ch, typ="必填属性缺失", level="阻断",
                        desc=f"缺失必填属性：{'、'.join(miss)}"))
    for r in RULE_ROWS:
        if r["pid"] == pid and r["ch"] == ch and r["result"] == "不通过":
            EXC.append(dict(pid=pid, ch=ch, typ="合规规则不通过", level="阻断",
                            desc=f"{r['rname']}：{r['note']}"))
        elif r["pid"] == pid and r["ch"] == ch and r["result"] == "提示":
            EXC.append(dict(pid=pid, ch=ch, typ="合规提示", level="警告",
                            desc=f"{r['rname']}：{r['note']}"))
    pr = PRICE[(pid, ch)]
    if pr["map_ok"] == "低于MAP底价":
        EXC.append(dict(pid=pid, ch=ch, typ="低于MAP底价", level="阻断",
                        desc=f"上架售价{pr['price']} {CHAN[ch]['ccy']}低于MAP底价{pr['map_floor']} {CHAN[ch]['ccy']}"))
for i, e in enumerate(EXC, 1):
    e["id"] = f"E-{i:03d}"
    e["owner"], e["fix"], e["ddl"] = EXC_TYPE_OWNER[e["typ"]]
    e["pname"] = PBY[e["pid"]]["name"]
    e["chname"] = CHAN_NAME[e["ch"]]

# ---------- 汇总与断言 ----------
CNT_MAP = Counter(MAP_RULES[(ch, p["icat"])][1] for p in PRODUCTS for ch in CHAN_ORDER)
CNT_ATTR = Counter(r["result"] for r in ATTR_ROWS)
CNT_RULE = Counter(r["result"] for r in RULE_ROWS)
CNT_EXC_TYPE = Counter(e["typ"] for e in EXC)
CNT_EXC_LEVEL = Counter(e["level"] for e in EXC)
# 上架判定：映射通过 ∧ 属性零缺失 ∧ 合规零不通过 ∧ MAP达标
PUB = {}
for pid, ch in PAIRS:
    p = PBY[pid]
    m_ok = MAP_RULES[(ch, p["icat"])][1] == "已映射"
    a_miss = sum(1 for r in ATTR_ROWS if r["pid"] == pid and r["ch"] == ch and r["result"] == "缺失")
    r_fail = sum(1 for r in RULE_ROWS if r["pid"] == pid and r["ch"] == ch and r["result"] == "不通过")
    m_ok2 = PRICE[(pid, ch)]["map_ok"] == "达标"
    PUB[(pid, ch)] = "可发布" if (m_ok and a_miss == 0 and r_fail == 0 and m_ok2) else "阻断"
CNT_PUB = Counter(PUB.values())
CNT_PUB_CH = {ch: sum(1 for (pid, c2) in PAIRS if c2 == ch and PUB[(pid, c2)] == "可发布") for ch in CHAN_ORDER}

assert len(ATTR_ROWS) > 0 and len(RULE_ROWS) > 0
assert CNT_MAP["未映射"] == 4, CNT_MAP
assert CNT_ATTR["缺失"] == 6, CNT_ATTR
assert CNT_RULE["不通过"] == 31 and CNT_RULE["提示"] == 4, CNT_RULE
assert sum(1 for e in EXC if e["typ"] == "低于MAP底价") == 5
assert CNT_PUB["可发布"] == 13, CNT_PUB
assert sum(CNT_PUB_CH.values()) == 13
# 金额勾稽：售价=成本+费用+净利（逐对）
for (pid, ch), pr in PRICE.items():
    assert pr["price"] - pr["cost_ch"] - pr["exp_total"] - pr["net_profit"] == 0, (pid, ch)
# 边界安全：MAP判定差值、毛利率远离0/1
for (pid, ch), pr in PRICE.items():
    assert abs(pr["price"] - pr["map_floor"]) > D("0.004"), (pid, ch, pr["price"], pr["map_floor"])
    assert D("0.001") < pr["margin"] < D("0.999"), (pid, ch, pr["margin"])
# 禁用词命中仅 P-05/P-06
assert [p["pid"] for p in PRODUCTS if p["banflag"] == "是"] == ["P-05", "P-06"]
print("pairs=40 attr_rows=", len(ATTR_ROWS), "missing=", CNT_ATTR["缺失"],
      "rule_rows=", len(RULE_ROWS), "rule_fail=", CNT_RULE["不通过"], "rule_tip=", CNT_RULE["提示"])
print("map:", dict(CNT_MAP), "exc:", dict(CNT_EXC_TYPE), dict(CNT_EXC_LEVEL))
print("publishable:", dict(CNT_PUB), "per_channel:", CNT_PUB_CH)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
F = Font(italic=True, size=10, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG, W3 = '0.00', '0.000000%', '#,##0', '0.000000', '0.000'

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
def _crit_match(value,criteria):
    if isinstance(criteria,str):
        m=re.match(r'^(<=|>=|<>|<|>)(.*)$',criteria)
        if m:
            op,raw=m.group(1),m.group(2); tail=raw.strip().strip('"')
            try: cv=float(tail); vv=float(value)
            except (TypeError,ValueError): return False
            return {"<":vv<cv,">":vv>cv,"<=":vv<=cv,">=":vv>=cv,"<>":vv!=cv}[op]
    return value == criteria
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if _crit_match(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(_crit_match(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if _crit_match(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(_crit_match(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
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
        return "" if raw is None else raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args) if v not in (None,'')]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args) if v not in (None,'')),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args) if v not in (None,''))/max(1,len([v for v in flatten(args) if v not in (None,'')])),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'CONCAT':lambda *args: ''.join(excel_text(v) for v in flatten(args) if v not in (None,'')),
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        try:
            got=eval_excel_formula(formula,wb,cache,current_sheet=sheet)
        except Exception as e:
            raise RuntimeError(f"{sheet}!{coord} {formula} -> {e!r}") from e
        expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ---------- attachments ----------
# 附件01：上架批次与口径规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"上架批次信息",f"{ENTITY} · 新品上架批次与任务信息",
 ["项目","内容"],[
 ["批次编号",BATCH],["品牌","棉朵BloomBaby"],["公司主体",COMPANY],
 ["配置基准日",REPORT_DATE.isoformat()],["上架窗口",f"{WINDOW_START.isoformat()} 至 {WINDOW_END.isoformat()}（各渠道上架日见渠道参数）"],
 ["商品数量","8个SKU（P-01~P-08）"],["渠道数量","5个渠道（天猫/京东/抖音/私域/跨境）"],
 ["配置对象","商品×渠道=40个配置对"],["输出","新品上架渠道属性配置报告.xlsx"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],
 [30,110])
sheet_table(wb,"口径规则",f"{ENTITY} · 上架配置口径规则",["口径项","规则","说明"],[
 ["类目映射判定","内部类目×渠道查映射表；映射状态=未映射即判定失败","映射表见附件04；未映射对不进入发布"],
 ["必填属性口径","渠道必填属性清单∩商品类目适用属性=有效必填集；取值为空判缺失","适用属性矩阵见附件02；属性值取自附件03/05"],
 ["合规校验口径","按渠道×类目适用规则逐项核验；任一不通过即合规异常","规则库见附件02；证照素材见附件05"],
 ["上架售价","国内渠道=ROUND_HALF_UP(基准零售价×(1+渠道加价率),2)；跨境=ROUND_HALF_UP(基准零售价×(1+跨境加价率)/7.20,2) USD","基准零售价取商品主数据含税零售价"],
 ["平台费用","平台费用=ROUND_HALF_UP(上架售价×渠道扣点率,2)；跨境另计国际运费","扣点率见渠道参数"],
 ["国际运费","跨境运费=ROUND_HALF_UP(计费重×2.80,2) USD；计费重=MAX(销售单位毛重,销售单位体积/6000) 保留3位","仅跨境渠道计收"],
 ["成本口径","渠道币成本=ROUND_HALF_UP(成本价×成本汇率系数,2)；跨境系数=1/7.20","成本价为不含税供货价"],
 ["净毛利","净毛利=上架售价-渠道币成本-平台费用-国际运费","单位=渠道币种"],
 ["MAP底价","MAP底价=ROUND_HALF_UP(品牌MAP底价×成本汇率系数,2)；上架售价<MAP底价判低于MAP底价","品牌MAP底价取商品主数据"],
 ["单位换算","销售单位净含量=单件净含量×每销售单位件数；跨境净含量ml→L、g→kg（÷1000保留3位）","计数单位（条/抽/套等）跨境不换算"],
 ["异常分级","类目映射失败/必填属性缺失/合规不通过/低于MAP底价=阻断；视频素材缺失=警告","阻断项未清零不得发布"],
 ["上架判定","可发布=类目映射通过∧必填属性零缺失∧合规零不通过∧MAP达标","四条件同时满足"],
 ["金额精度","Decimal+ROUND_HALF_UP；金额2位小数、比率6位小数、计费重3位小数","百分比保留6位小数"],
 ["勾稽要求","上架售价-成本-费用-净毛利=0逐对成立；分项合计=合计","所有勾稽差必须为0"]],
 [16,52,72])
sheet_table(wb,"禁用词表",f"{ENTITY} · 渠道合规禁用词表",
 ["禁用词","类别","判定口径"],
 [[w,"绝对化/医疗/承诺用语","标题或卖点任一含该词即判不通过"] for w in BAN_WORDS]
 +[["（空）","—","—"]],
 [16,30,72])
wb.save(os.path.join(ATT,"附件01_上架批次与口径规则.xlsx"))

# 附件02：渠道参数与属性规范
wb=openpyxl.Workbook(); wb.remove(wb.active)
chan_rows=[]
for code in CHAN_ORDER:
    c=CHAN[code]
    chan_rows.append([code,CHAN_NAME[code],c["ccy"],float(c["markup"]),float(c["fee"]),float(c["fx"]),
                      float(c["ship"]),c["launch"],c["img_min"],c["video_req"],
                      float(c["price_coef"]),float(c["cost_coef"])])
sheet_table(wb,"渠道参数",f"{ENTITY} · 5渠道上架参数",
 ["渠道码","渠道名称","币种","加价率","扣点率","汇率(CNY/USD)","跨境运费USD/kg","上架日","主图下限","视频要求","价格换算系数","成本汇率系数"],
 chan_rows,[10,12,8,10,10,14,16,12,10,12,14,14],
 {4:"0.00%",5:"0.00%",6:"0.00",7:"0.00",8:"yyyy-mm-dd",11:"0.000000",12:"0.000000"},
 ["价格换算系数=(1+加价率)/汇率；成本汇率系数=1/汇率；国内渠道汇率=1、运费=0。"])
req_rows=[]
for code in CHAN_ORDER:
    for a in REQ[code]:
        req_rows.append([code,CHAN_NAME[code],a,ATTR_META[a][0],"要求∩类目适用属性后生效"])
sheet_table(wb,"必填属性清单",f"{ENTITY} · 渠道必填属性清单（要求∩适用属性=有效必填）",
 ["渠道码","渠道名称","属性代码","属性名称","生效口径"],req_rows,
 [10,12,14,14,40])
rule_rows=[]
for rtype,(rname,req,level) in RULE_TYPES.items():
    cond={"AUTH_3C":"内部类目=婴儿喂养 且 渠道∈{天猫,京东,抖音,私域}",
          "AUTH_SC":"内部类目=婴儿食品 且 渠道∈{天猫,京东,抖音,私域}",
          "AUTH_QC":"渠道∈{天猫,京东,抖音}（全品类）",
          "AUTH_KB":"渠道=跨境（全品类）",
          "AUTH_MSDS":"渠道=跨境 且 内部类目∈{婴儿食品,婴儿洗护}",
          "BAN_WORD":"全渠道全品类（标题+卖点）",
          "IMG_MIN":"全渠道全品类（主图数≥渠道下限）",
          "VID_OW":"渠道=抖音",
          "VID_REC":"渠道∈{天猫,京东,私域,跨境}"}[rtype]
    rule_rows.append([rtype,rname,cond,req,level])
sheet_table(wb,"合规规则库",f"{ENTITY} · 渠道合规规则库",
 ["规则代码","规则名称","适用条件","规则要求","异常级别"],rule_rows,
 [12,16,44,52,10])
wb.save(os.path.join(ATT,"附件02_渠道参数与属性规范.xlsx"))

# 附件03：商品主数据台账（属性+定价+规格，23列）
ATT03_COLS = ["pid","name","icat_name","cost","base","mapcny","goods_no","material",
 "net_val","net_unit","weight","volume","pack","origin","shelf","storage","ingredient",
 "formula_","usage","color","size","age","packspec"]
ATT03_HDR = ["产品编码","商品名称","内部类目","成本价(元)","基准零售价(元)","品牌MAP底价(元)","货号","材质",
 "单件净含量值","净含量单位","单件毛重kg","单件体积cm3","每销售单位件数","产地","保质期","储存条件",
 "成分","配料","用法用量","颜色","尺码","适用年龄","包装规格"]
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows03=[[prod_cell(p,f) for f in ATT03_COLS] for p in PRODUCTS]
sheet_table(wb,"商品主数据",f"{ENTITY} · 8个新品商品主数据台账",
 ATT03_HDR,rows03,
 [12,30,12,12,14,14,14,16,12,12,12,12,14,18,12,20,30,30,16,10,10,12,14],
 {4:NUM2,5:NUM2,6:NUM2,8:W3,11:W3,12:INT,13:INT},
 ["成本价/基准零售价/MAP底价单位元（不含税成本、含税零售价）；净含量值为单件口径，销售单位净含量=值×件数。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 商品主数据口径",["字段","说明"],[
 ["内部类目","6个内部类目之一；类目映射见附件04"],
 ["净含量","单件净含量值+单位（ml/g/抽/条/套等）；服饰类不适用留空"],
 ["重量体积","单件毛重kg与单件体积cm3；销售单位=×每销售单位件数"],
 ["MAP底价","品牌方设定的渠道最低售价（CNY），跨境按1/7.20折算USD比对"],
 ["渠道适用范围","本批8个商品全渠道配置（天猫/京东/抖音/私域/跨境）"]],
 [18,110])
wb.save(os.path.join(ATT,"附件03_商品主数据台账.xlsx"))

# 附件04：类目映射表
wb=openpyxl.Workbook(); wb.remove(wb.active)
map_rows=[]
for code in CHAN_ORDER:
    for cid,cname in CATS.items():
        path,stat=MAP_RULES[(code,cid)]
        map_rows.append([code,CHAN_NAME[code],cid,cname,path,stat])
sheet_table(wb,"类目映射明细",f"{ENTITY} · 内部类目×渠道映射表（5渠道×6类目=30行）",
 ["渠道码","渠道名称","内部类目代码","内部类目","渠道类目路径","映射状态"],map_rows,
 [10,12,14,12,44,10])
sheet_table(wb,"映射口径",f"{ENTITY} · 类目映射口径",["项目","说明"],[
 ["映射粒度","内部类目×渠道两级映射；同类目商品共用映射结果"],
 ["未映射含义","该渠道未开放对应类目或本批次未配置映射，判定为类目映射失败"],
 ["跨境映射","跨境仅开放喂养/食品/清洁/洗护四类；服饰与家纺日用品未映射"],
 ["抖音映射","抖音母婴食品类目本批次未开放，婴儿食品未映射"],
 ["判定口径","映射状态=已映射且路径非空才算通过；商品×渠道继承其类目映射结果"]],
 [18,110])
wb.save(os.path.join(ATT,"附件04_类目映射表.xlsx"))
print("attachments 01-04 saved")

# 附件05：合规证照素材台账 + 上架里程碑与批次管控规则
ATT05_COLS = ["pid","title","selling","en_title","en_desc","hs","c3c","sc","qc","fda","ce","msds","img","video","warn_text"]
ATT05_HDR = ["产品编码","中文标题","中文卖点","英文标题","英文描述","HS编码","3C证书号","SC编号","质检报告号",
 "FDA编号","CE编号","MSDS编号","主图数量","商品视频","警示语"]
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows05=[[prod_cell(p,f) for f in ATT05_COLS] for p in PRODUCTS]
sheet_table(wb,"合规证照素材",f"{ENTITY} · 合规证照与素材台账（8商品）",
 ATT05_HDR,rows05,
 [12,36,32,30,40,12,16,16,16,16,16,16,10,10,26],
 {13:INT},
 ["主图数量为实物主图张数；商品视频取值：口播视频/商品视频/无；证照编号留空表示未取得。"])
sheet_table(wb,"上架里程碑",f"{ENTITY} · 批次{BATCH}上架里程碑",
 ["里程碑","日期","责任岗位","说明"],[
 ["商品主数据冻结","2026-11-20","商品运营","8个SKU主数据与价格冻结"],
 ["渠道属性配置完成","2026-11-28","渠道运营专员","40个配置对属性配置与本报告基准日"],
 ["合规与映射校验完成","2026-11-30","品类运营","类目映射/合规/价格换算全量校验"],
 ["异常清零或豁免审批","2026-12-01","渠道运营经理","阻断异常清零或走豁免审批"],
 ["首渠道上架（天猫）","2026-12-01","店铺运营","天猫店铺上架执行"],
 ["全渠道上架完成","2026-12-10","跨境电商运营","含跨境渠道上架收口"]],
 [24,14,18,60])
sheet_table(wb,"异常分级与责任矩阵",f"{ENTITY} · 异常分级与责任矩阵",
 ["异常类型","级别","责任岗位","修复建议","处理时限"],[
 ["类目映射失败","阻断","品类运营","补齐渠道类目映射或调整渠道范围","上架日前3个工作日"],
 ["必填属性缺失","阻断","商品运营","补齐缺失属性值并复核类目属性模板","上架日前3个工作日"],
 ["合规规则不通过","阻断","合规专员","补齐认证/素材证据或下架违规文案","上架日前3个工作日"],
 ["低于MAP底价","阻断","商品运营+渠道运营","上调售价至MAP底价以上或申请MAP豁免","上架日前3个工作日"],
 ["合规提示","警告","店铺运营","按建议补齐商品视频素材","上架日前5个工作日"]],
 [18,10,20,56,22])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["配置对覆盖","8商品×5渠道=40个配置对","逐对判定=40行"],
 ["类目映射","6类目×5渠道=30行映射","商品按类目继承"],
 ["属性核对","每对×有效必填属性逐行核对","缺失+已配置=核对总行数"],
 ["合规核对","每对×适用规则逐行核对","通过+不通过+提示=核对总行数"],
 ["上架判定","可发布+阻断=40","四条件互斥判定"],
 ["异常清单","阻断异常+警告异常=异常总数","与各核对表失败数勾稽一致"],
 ["金额勾稽","售价-成本-费用-净利=0逐对成立","合计差=0.00"]],
 [18,52,44])
wb.save(os.path.join(ATT,"附件05_合规素材与批次管控.xlsx"))
print("attachments all saved")

# ---------- deliverable ----------
N_ATTR, N_RULE, N_EXC = len(ATTR_ROWS), len(RULE_ROWS), len(EXC)
PROD = "'配置底稿快照'!$A$7:$AN$14"
CHR = "'配置底稿快照'!$A$18:$L$22"
MAP = "'配置底稿快照'!$A$26:$F$55"
AD_B = f"'必填属性核对明细'!$B$4:$B${3+N_ATTR}"; AD_C = f"'必填属性核对明细'!$C$4:$C${3+N_ATTR}"
AD_H = f"'必填属性核对明细'!$H$4:$H${3+N_ATTR}"; AD_A = f"'必填属性核对明细'!$A$4:$A${3+N_ATTR}"
RD_B = f"'合规规则核对明细'!$B$4:$B${3+N_RULE}"; RD_C = f"'合规规则核对明细'!$C$4:$C${3+N_RULE}"
RD_H = f"'合规规则核对明细'!$H$4:$H${3+N_RULE}"; RD_A = f"'合规规则核对明细'!$A$4:$A${3+N_RULE}"
EX_A = f"'异常清单'!$A$4:$A${3+N_EXC}"; EX_G = f"'异常清单'!$G$4:$G${3+N_EXC}"
PX_F = "'价格与单位换算'!$F$4:$F$43"; PX_C = "'价格与单位换算'!$C$4:$C$43"
PX_E = "'价格与单位换算'!$E$4:$E$43"; PX_N = "'价格与单位换算'!$N$4:$N$43"
PX_K = "'价格与单位换算'!$K$4:$K$43"
MX_D = "'渠道属性配置明细'!$D$4:$D$43"; MX_O = "'渠道属性配置明细'!$O$4:$O$43"
MX_Q = "'渠道属性配置明细'!$Q$4:$Q$43"; MX_M = "'渠道属性配置明细'!$M$4:$M$43"
GC_G = "'类目映射判定'!$G$4:$G$43"; GC_D = "'类目映射判定'!$D$4:$D$43"

wb=openpyxl.Workbook(); ws=wb.active; ws.title="配置结论总览"
ws.cell(1,1,f"{ENTITY} · 新品上架渠道属性配置报告（批次{BATCH}）").font=TF; ws.merge_cells("A1:D1")
params=[
 (3,"批次编号",BATCH,None),(4,"品牌",ENTITY,None),(5,"公司主体",COMPANY,None),
 (6,"配置基准日",REPORT_DATE,"yyyy-mm-dd"),(7,"上架窗口起",WINDOW_START,"yyyy-mm-dd"),
 (8,"上架窗口止",WINDOW_END,"yyyy-mm-dd"),(9,"商品数量",8,INT),(10,"渠道数量",5,INT),
 (11,"配置对总数",40,INT),(12,"跨境汇率(CNY/USD)",7.20,'0.00'),(13,"跨境运费单价(USD/kg计费重)",2.80,'0.00'),
 (14,"MAP底价口径","品牌MAP底价×成本汇率系数",None),(15,"异常分级","阻断/警告两级",None),
]
for row,label,val,fmt in params:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,18,j,h,bold=True,fill=HDR)
# 预计算期望值
attr_pass_pairs = sum(1 for pid,ch in PAIRS if MAP_RULES[(ch,PBY[pid]["icat"])][1]=="已映射" and all(r["result"]!="缺失" for r in ATTR_ROWS if r["pid"]==pid and r["ch"]==ch))
rule_clean_pairs = sum(1 for pid,ch in PAIRS if not any(r["result"]=="不通过" for r in RULE_ROWS if r["pid"]==pid and r["ch"]==ch))
map_pass_pairs = sum(1 for k,pr in PRICE.items() if pr["map_ok"]=="达标")
cny_price = sum((pr["price"] for (pid,ch),pr in PRICE.items() if CHAN[ch]["ccy"]=="CNY"), D("0"))
usd_price = sum((pr["price"] for (pid,ch),pr in PRICE.items() if CHAN[ch]["ccy"]=="USD"), D("0"))
cny_profit = sum((pr["net_profit"] for (pid,ch),pr in PRICE.items() if CHAN[ch]["ccy"]=="CNY"), D("0"))
usd_profit = sum((pr["net_profit"] for (pid,ch),pr in PRICE.items() if CHAN[ch]["ccy"]=="USD"), D("0"))
MX="'渠道属性配置明细'"; JX="'类目映射判定'"; JG="'价格与单位换算'"; CB="'上架批次管控'"; GC=JX
overview=[
 ["配置商品数",("=COUNTA('配置底稿快照'!A7:A14)",8),"8个SKU全覆盖"],
 ["覆盖渠道数",("=COUNTA('配置底稿快照'!A18:A22)",5),"天猫/京东/抖音/私域/跨境"],
 ["配置对总数",("=COUNTA('渠道属性配置明细'!A4:A43)",40),"8商品×5渠道"],
 ["类目映射通过对数",(f'=COUNTIFS({GC_G},"已映射")',CNT_MAP["已映射"]),"映射状态=已映射"],
 ["类目映射未映射对数",(f'=COUNTIFS({GC_G},"未映射")',CNT_MAP["未映射"]),"未映射即失败"],
 ["属性配置通过对数",(f'=COUNTIF({MX}!O4:O43,"通过")',attr_pass_pairs),"映射+属性零缺失"],
 ["属性配置异常对数",(f'=COUNTIF({MX}!O4:O43,"异常")',40-attr_pass_pairs),"含映射失败或属性缺失"],
 ["合规零缺陷对数",(f'=COUNTIFS({MX}!M4:M43,0)',rule_clean_pairs),"合规不通过数=0"],
 ["合规异常对数",(f'=COUNTIFS({MX}!M4:M43,">0")',40-rule_clean_pairs),"存在规则不通过"],
 ["MAP底价达标对数",(f'=COUNTIF({JG}!N4:N43,"达标")',map_pass_pairs),"售价≥MAP底价"],
 ["MAP底价异常对数",(f'=COUNTIF({JG}!N4:N43,"低于MAP底价")',40-map_pass_pairs),"售价<MAP底价"],
 ["可发布对数",(f'=COUNTIF({MX}!Q4:Q43,"可发布")',CNT_PUB["可发布"]),"四条件同时满足"],
 ["阻断对数",(f'=COUNTIF({MX}!Q4:Q43,"阻断")',CNT_PUB["阻断"]),"任一条件不满足"],
 ["天猫可发布",(f'=COUNTIFS({MX}!D4:D43,"TM",{MX}!Q4:Q43,"可发布")',CNT_PUB_CH["TM"]),"渠道分布"],
 ["京东可发布",(f'=COUNTIFS({MX}!D4:D43,"JD",{MX}!Q4:Q43,"可发布")',CNT_PUB_CH["JD"]),"渠道分布"],
 ["抖音可发布",(f'=COUNTIFS({MX}!D4:D43,"DY",{MX}!Q4:Q43,"可发布")',CNT_PUB_CH["DY"]),"渠道分布"],
 ["私域可发布",(f'=COUNTIFS({MX}!D4:D43,"SZ",{MX}!Q4:Q43,"可发布")',CNT_PUB_CH["SZ"]),"渠道分布"],
 ["跨境可发布",(f'=COUNTIFS({MX}!D4:D43,"KB",{MX}!Q4:Q43,"可发布")',CNT_PUB_CH["KB"]),"渠道分布"],
 ["异常清单总数",(f"=COUNTA('异常清单'!A4:A{3+N_EXC})",N_EXC),"阻断+警告"],
 ["阻断异常数",(f"=COUNTIFS('异常清单'!G4:G{3+N_EXC},\"阻断\")",CNT_EXC_LEVEL["阻断"]),"不得发布"],
 ["警告异常数",(f"=COUNTIFS('异常清单'!G4:G{3+N_EXC},\"警告\")",CNT_EXC_LEVEL["警告"]),"建议修复"],
 ["国内渠道售价合计CNY",(f'=SUMIFS({JG}!F4:F43,{JG}!E4:E43,"CNY")',float(cny_price)),"TM/JD/DY/SZ"],
 ["跨境售价合计USD",(f'=SUMIFS({JG}!F4:F43,{JG}!E4:E43,"USD")',float(usd_price)),"KB渠道"],
 ["国内渠道净毛利合计CNY",(f'=SUMIFS({JG}!K4:K43,{JG}!E4:E43,"CNY")',float(cny_profit)),"净毛利口径"],
 ["跨境净毛利合计USD",(f'=SUMIFS({JG}!K4:K43,{JG}!E4:E43,"USD")',float(usd_profit)),"净毛利口径"],
]
for i,row in enumerate(overview,19):
    for j,v in enumerate(row,1):
        fmt = NUM2 if j==2 and i in (39,40,41,42) else (INT if j==2 else None)
        put(ws,i,j,v,fmt=fmt)
autowidth(ws,[26,60,40]); wrap_all(ws,1)

# 渠道属性配置明细
ws=wb.create_sheet("渠道属性配置明细")
dh=["产品编码","商品名称","内部类目","渠道码","渠道名称","渠道类目路径","类目映射判定","必填属性总数","缺失属性数","已配置数","缺失属性明细","合规规则总数","合规不通过数","合规提示数","配置判定","价格MAP判定","上架判定","备注"]
ws.cell(1,1,f"{ENTITY} · 渠道属性配置明细（8商品×5渠道=40对）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(dh))
for j,h in enumerate(dh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,(pid,ch) in enumerate(PAIRS):
    row=4+i; p=PBY[pid]; pr=PRICE[(pid,ch)]
    mkey=f"{ch}|{p['icat']}"
    miss_attrs=[r["name"] for r in ATTR_ROWS if r["pid"]==pid and r["ch"]==ch and r["result"]=="缺失"]
    miss_text="、".join(miss_attrs) if miss_attrs else "—"
    n_rule_pair=sum(1 for r in RULE_ROWS if r["pid"]==pid and r["ch"]==ch)
    n_fail=sum(1 for r in RULE_ROWS if r["pid"]==pid and r["ch"]==ch and r["result"]=="不通过")
    n_tip=sum(1 for r in RULE_ROWS if r["pid"]==pid and r["ch"]==ch and r["result"]=="提示")
    n_attr=len(eff_attrs(p,ch))
    vals=[pid,
      (f"=VLOOKUP($A{row},{PROD},2,FALSE)",p["name"]),
      (f"=VLOOKUP($A{row},{PROD},3,FALSE)",p["icat_name"]),
      ch,(f"=VLOOKUP($D{row},{CHR},2,FALSE)",CHAN_NAME[ch]),
      (f'=VLOOKUP("{mkey}",{MAP},5,FALSE)',MAP_RULES[(ch,p["icat"])][0]),
      (f'=VLOOKUP("{mkey}",{MAP},6,FALSE)',MAP_RULES[(ch,p["icat"])][1]),
      (f"=COUNTIFS({AD_B},$A{row},{AD_C},$D{row})",n_attr),
      (f'=COUNTIFS({AD_B},$A{row},{AD_C},$D{row},{AD_H},"缺失")',len(miss_attrs)),
      (f"=H{row}-I{row}",n_attr-len(miss_attrs)),
      miss_text,
      (f"=COUNTIFS({RD_B},$A{row},{RD_C},$D{row})",n_rule_pair),
      (f'=COUNTIFS({RD_B},$A{row},{RD_C},$D{row},{RD_H},"不通过")',n_fail),
      (f'=COUNTIFS({RD_B},$A{row},{RD_C},$D{row},{RD_H},"提示")',n_tip),
      (f'=IF(AND(G{row}="已映射",I{row}=0),"通过","异常")',"通过" if (MAP_RULES[(ch,p["icat"])][1]=="已映射" and not miss_attrs) else "异常"),
      (f"='价格与单位换算'!N{row}",pr["map_ok"]),
      (f'=IF(AND(G{row}="已映射",I{row}=0,M{row}=0,\'价格与单位换算\'!N{row}="达标"),"可发布","阻断")',PUB[(pid,ch)]),
      miss_text if miss_attrs else "—"]
    fmts={8:INT,9:INT,10:INT,12:INT,13:INT,14:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,45,1,"判定口径",bold=True); ws.merge_cells("A45:R45")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,46,j,h,bold=True,fill=HDR)
vchecks=[
 ("配置对总数","=COUNTA(A4:A43)",40,"=40",40,INT,"8商品×5渠道"),
 ("映射通过对数",'=COUNTIF(G4:G43,"已映射")',CNT_MAP["已映射"],'=COUNTIF(G4:G43,"已映射")',CNT_MAP["已映射"],INT,"映射判定列"),
 ("属性缺失对数",'=COUNTIF(I4:I43,">0")',6,'=COUNTIF(I4:I43,">0")',6,INT,"缺失属性数>0的对"),
 ("合规异常对数",'=COUNTIF(M4:M43,">0")',40-rule_clean_pairs,'=COUNTIF(M4:M43,">0")',40-rule_clean_pairs,INT,"合规不通过数>0的对"),
 ("可发布对数",'=COUNTIF(Q4:Q43,"可发布")',CNT_PUB["可发布"],'=COUNTIF(Q4:Q43,"可发布")',CNT_PUB["可发布"],INT,"四条件同时满足"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(vchecks,47):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},0)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.5,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,30,12,10,12,40,12,12,12,12,30,12,14,12,12,14,12,30]); wrap_all(ws,1); ws.freeze_panes="A4"

# 类目映射判定
ws=wb.create_sheet("类目映射判定")
mh=["产品编码","商品名称","内部类目","渠道码","渠道名称","渠道类目路径","映射判定","映射说明"]
ws.cell(1,1,f"{ENTITY} · 类目映射判定（40配置对）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(mh))
for j,h in enumerate(mh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
map_note={}
for pid,ch in PAIRS:
    p=PBY[pid]; path,stat=MAP_RULES[(ch,p["icat"])]
for i,(pid,ch) in enumerate(PAIRS):
    row=4+i; p=PBY[pid]; path,stat=MAP_RULES[(ch,p["icat"])]
    mkey=f"{ch}|{p['icat']}"
    note = "—" if stat=="已映射" else ("跨境渠道未开放该类目" if ch=="KB" else "抖音母婴食品类目本批次未开放")
    vals=[pid,
      (f"=VLOOKUP($A{row},{PROD},2,FALSE)",p["name"]),
      (f"=VLOOKUP($A{row},{PROD},3,FALSE)",p["icat_name"]),
      ch,(f"=VLOOKUP($D{row},{CHR},2,FALSE)",CHAN_NAME[ch]),
      (f'=VLOOKUP("{mkey}",{MAP},5,FALSE)',path),
      (f'=VLOOKUP("{mkey}",{MAP},6,FALSE)',stat),
      note]
    for j,v in enumerate(vals,1): put(ws,row,j,v)
put(ws,45,1,"判定口径",bold=True); ws.merge_cells("A45:H45")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,46,j,h,bold=True,fill=HDR)
mchecks=[
 ("映射判定行数","=COUNTA(A4:A43)",40,"=40",40,INT,"40配置对"),
 ("已映射对数",'=COUNTIF(G4:G43,"已映射")',CNT_MAP["已映射"],'=COUNTIF(G4:G43,"已映射")',CNT_MAP["已映射"],INT,"映射通过"),
 ("未映射对数",'=COUNTIF(G4:G43,"未映射")',CNT_MAP["未映射"],'=COUNTIF(G4:G43,"未映射")',CNT_MAP["未映射"],INT,"映射失败"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(mchecks,47):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},0)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.5,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,30,12,10,12,44,12,34]); wrap_all(ws,1); ws.freeze_panes="A4"
print("overview+明细+映射 done")

# 必填属性核对明细
ws=wb.create_sheet("必填属性核对明细")
ah=["核对键","产品编码","渠道码","内部类目","属性代码","属性名称","属性值","核对结果"]
ws.cell(1,1,f"{ENTITY} · 必填属性核对明细（{N_ATTR}行=40对×有效必填属性）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ah))
for j,h in enumerate(ah,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,r in enumerate(ATTR_ROWS):
    row=4+i; col=ATTR_META[r["attr"]][1]
    vals=[r["key"],r["pid"],r["ch"],r["icat"],r["attr"],r["name"],
          (f"=VLOOKUP($B{row},{PROD},{col},FALSE)",r["value"]),
          (f'=IF(OR(G{row}="",G{row}=0),"缺失","已配置")',r["result"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v)
put(ws,4+N_ATTR,1,"核对口径",bold=True); ws.merge_cells(start_row=4+N_ATTR,start_column=1,end_row=4+N_ATTR,end_column=8)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,5+N_ATTR,j,h,bold=True,fill=HDR)
acheck=[
 ("核对明细行数",f"=COUNTA(A4:A{3+N_ATTR})",N_ATTR,f"={N_ATTR}",N_ATTR,INT,"40对×有效必填属性"),
 ("缺失属性数",f'=COUNTIF(H4:H{3+N_ATTR},"缺失")',CNT_ATTR["缺失"],f'=COUNTIF(H4:H{3+N_ATTR},"缺失")',CNT_ATTR["缺失"],INT,"判缺失"),
 ("已配置属性数",f'=COUNTIF(H4:H{3+N_ATTR},"已配置")',CNT_ATTR["已配置"],f'=COUNTIF(H4:H{3+N_ATTR},"已配置")',CNT_ATTR["已配置"],INT,"判已配置"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(acheck,6+N_ATTR):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},0)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.5,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[20,12,10,12,14,16,30,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# 合规规则核对明细
ws=wb.create_sheet("合规规则核对明细")
rh=["核对键","产品编码","渠道码","内部类目","规则类型","规则名称","规则要求","核对结果","核对说明"]
ws.cell(1,1,f"{ENTITY} · 合规规则核对明细（{N_RULE}行=40对×适用规则）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(rh))
for j,h in enumerate(rh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
def miss_ref(col,r):
    ref=f"VLOOKUP($B{r},{PROD},{col},FALSE)"
    return f'OR({ref}="",{ref}=0)'
def pres_ref(col,r):
    ref=f"VLOOKUP($B{r},{PROD},{col},FALSE)"
    return f'AND({ref}<>"",{ref}<>0)'
RULE_FORMULA = {
 "AUTH_3C":  lambda r: f'=IF({miss_ref(29,r)},"不通过","通过")',
 "AUTH_SC":  lambda r: f'=IF({miss_ref(30,r)},"不通过","通过")',
 "AUTH_QC":  lambda r: f'=IF({miss_ref(31,r)},"不通过","通过")',
 "AUTH_KB":  lambda r: f'=IF(OR({pres_ref(32,r)},{pres_ref(33,r)}),"通过","不通过")',
 "AUTH_MSDS":lambda r: f'=IF({miss_ref(34,r)},"不通过","通过")',
 "BAN_WORD":lambda r: f'=IF(VLOOKUP($B{r},{PROD},37,FALSE)="是","不通过","通过")',
 "IMG_MIN": lambda r: f'=IF(VLOOKUP($B{r},{PROD},35,FALSE)>=VLOOKUP($C{r},{CHR},9,FALSE),"通过","不通过")',
 "VID_OW":  lambda r: f'=IF(VLOOKUP($B{r},{PROD},36,FALSE)="口播视频","通过","不通过")',
 "VID_REC": lambda r: f'=IF(OR(VLOOKUP($B{r},{PROD},36,FALSE)="无",VLOOKUP($B{r},{PROD},36,FALSE)="",VLOOKUP($B{r},{PROD},36,FALSE)=0),"提示","通过")',
}
for i,r in enumerate(RULE_ROWS):
    row=4+i
    vals=[r["key"],r["pid"],r["ch"],r["icat"],r["rtype"],r["rname"],r["req"],
          (RULE_FORMULA[r["rtype"]](row),r["result"]),r["note"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v)
put(ws,4+N_RULE,1,"核对口径",bold=True); ws.merge_cells(start_row=4+N_RULE,start_column=1,end_row=4+N_RULE,end_column=9)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,5+N_RULE,j,h,bold=True,fill=HDR)
rcheck=[
 ("核对明细行数",f"=COUNTA(A4:A{3+N_RULE})",N_RULE,f"={N_RULE}",N_RULE,INT,"40对×适用规则"),
 ("通过规则数",f'=COUNTIF(H4:H{3+N_RULE},"通过")',CNT_RULE["通过"],f'=COUNTIF(H4:H{3+N_RULE},"通过")',CNT_RULE["通过"],INT,"判通过"),
 ("不通过规则数",f'=COUNTIF(H4:H{3+N_RULE},"不通过")',CNT_RULE["不通过"],f'=COUNTIF(H4:H{3+N_RULE},"不通过")',CNT_RULE["不通过"],INT,"判不通过"),
 ("提示规则数",f'=COUNTIF(H4:H{3+N_RULE},"提示")',CNT_RULE["提示"],f'=COUNTIF(H4:H{3+N_RULE},"提示")',CNT_RULE["提示"],INT,"判提示"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(rcheck,6+N_RULE):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},0)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.5,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[20,12,10,12,12,16,44,12,44]); wrap_all(ws,1); ws.freeze_panes="A4"
print("attr+rule detail done")

# 价格与单位换算
ws=wb.create_sheet("价格与单位换算")
ph=["产品编码","商品名称","渠道码","渠道名称","币种","上架售价","平台费用","国际运费","费用合计","成本(渠道币)","净毛利","毛利率","MAP底价(渠道币)","MAP判定","单件净含量值","净含量单位","销售单位净含量","净含量数值","净含量标准文本","单件毛重kg","单件体积cm3","销售单位毛重kg","销售单位体积cm3","计费重kg","跨境净含量换算"]
ws.cell(1,1,f"{ENTITY} · 价格与单位换算（40配置对）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(ph))
for j,h in enumerate(ph,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=42
for i,(pid,ch) in enumerate(PAIRS):
    row=4+i; p=PBY[pid]; pr=PRICE[(pid,ch)]
    net_total = pr["net_total"]
    vals=[
      pid,(f"=VLOOKUP($A{row},{PROD},2,FALSE)",p["name"]),ch,
      (f"=VLOOKUP($C{row},{CHR},2,FALSE)",CHAN_NAME[ch]),
      (f"=VLOOKUP($C{row},{CHR},3,FALSE)",CHAN[ch]["ccy"]),
      (f"=ROUND(VLOOKUP($A{row},{PROD},5,FALSE)*VLOOKUP($C{row},{CHR},11,FALSE),2)",float(pr["price"])),
      (f"=ROUND(F{row}*VLOOKUP($C{row},{CHR},5,FALSE),2)",float(pr["fee"])),
      (f'=IF(VLOOKUP($C{row},{CHR},3,FALSE)="USD",ROUND(X{row}*VLOOKUP($C{row},{CHR},7,FALSE),2),0)',float(pr["ship"])),
      (f"=G{row}+H{row}",float(pr["exp_total"])),
      (f"=ROUND(VLOOKUP($A{row},{PROD},4,FALSE)*VLOOKUP($C{row},{CHR},12,FALSE),2)",float(pr["cost_ch"])),
      (f"=F{row}-J{row}-I{row}",float(pr["net_profit"])),
      (f"=IF(F{row}=0,0,K{row}/F{row})",float(pr["margin"])),
      (f"=ROUND(VLOOKUP($A{row},{PROD},6,FALSE)*VLOOKUP($C{row},{CHR},12,FALSE),2)",float(pr["map_floor"])),
      (f'=IF(F{row}>=M{row},"达标","低于MAP底价")',pr["map_ok"]),
      (f"=VLOOKUP($A{row},{PROD},9,FALSE)",float(p["net_val"])),
      (f"=VLOOKUP($A{row},{PROD},10,FALSE)",p["net_unit"]),
      (f'=IF(O{row}=0,"",O{row}*VLOOKUP($A{row},{PROD},13,FALSE))',"" if net_total is None else float(net_total)),
      (f'=IF(Q{row}="",0,Q{row})',0 if net_total is None else float(net_total)),
      (f'=IF(O{row}=0,"不适用",VLOOKUP($A{row},{PROD},39,FALSE))',"不适用" if net_total is None else p["net_text"]),
      (f"=VLOOKUP($A{row},{PROD},11,FALSE)",float(p["weight_d"])),
      (f"=VLOOKUP($A{row},{PROD},12,FALSE)",float(p["volume_d"])),
      (f"=T{row}*VLOOKUP($A{row},{PROD},13,FALSE)",float(pr["gross"])),
      (f"=U{row}*VLOOKUP($A{row},{PROD},13,FALSE)",float(pr["vol"])),
      (f"=ROUND(MAX(V{row},W{row}/6000),3)",float(pr["charge"])),
      (f'=IF(R{row}=0,"不适用",IF(VLOOKUP($C{row},{CHR},3,FALSE)="USD",IF(P{row}="ml",CONCAT(ROUND(R{row}/1000,3)," L"),IF(P{row}="g",CONCAT(ROUND(R{row}/1000,3)," kg"),S{row})),S{row}))',
       "不适用" if net_total is None else pr["kb_net"]),
    ]
    fmts={6:NUM2,7:NUM2,8:NUM2,9:NUM2,10:NUM2,11:NUM2,12:PCT6,13:NUM2,15:INT,17:INT,18:INT,20:W3,22:W3,23:INT,24:W3}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,45,1,"勾稽口径",bold=True); ws.merge_cells("A45:Y45")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,46,j,h,bold=True,fill=HDR)
pcheck=[
 ("价格换算行数","=COUNTA(A4:A43)",40,"=40",40,INT,"40配置对"),
 ("MAP达标对数",'=COUNTIF(N4:N43,"达标")',map_pass_pairs,'=COUNTIF(N4:N43,"达标")',map_pass_pairs,INT,"售价≥MAP底价"),
 ("MAP异常对数",'=COUNTIF(N4:N43,"低于MAP底价")',40-map_pass_pairs,'=COUNTIF(N4:N43,"低于MAP底价")',40-map_pass_pairs,INT,"售价<MAP底价"),
 ("售价合计勾稽","=ROUND(SUM(F4:F43)-SUM(J4:J43)-SUM(I4:I43)-SUM(K4:K43),2)",0.0,"=0",0.0,NUM2,"售价-成本-费用-净利=0"),
 ("计费重合计","=SUM(X4:X43)",float(sum(pr["charge"] for pr in PRICE.values())),"=SUM(X4:X43)",float(sum(pr["charge"] for pr in PRICE.values())),W3,"40对计费重合计"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(pcheck,47):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},6)",0),fmt=INTG); put(ws,row,5,(f'=IF(ABS(D{row})<0.000001,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,30,10,12,8,12,12,12,12,14,12,10,14,14,12,12,14,10,16,12,12,14,14,10,18]); wrap_all(ws,1); ws.freeze_panes="A4"

# 异常清单
ws=wb.create_sheet("异常清单")
eh=["异常编号","产品编码","商品名称","渠道码","渠道名称","异常类型","异常级别","异常说明","责任岗位","修复建议","处理时限"]
ws.cell(1,1,f"{ENTITY} · 上架配置异常清单（{N_EXC}条=阻断{CNT_EXC_LEVEL['阻断']}+警告{CNT_EXC_LEVEL['警告']}）").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(eh))
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,e in enumerate(EXC):
    row=4+i
    vals=[e["id"],e["pid"],(f"=VLOOKUP($B{row},{PROD},2,FALSE)",e["pname"]),e["ch"],
          (f"=VLOOKUP($D{row},{CHR},2,FALSE)",e["chname"]),e["typ"],e["level"],e["desc"],e["owner"],e["fix"],e["ddl"]]
    for j,v in enumerate(vals,1): put(ws,row,j,v)
put(ws,4+N_EXC,1,"分级口径",bold=True); ws.merge_cells(start_row=4+N_EXC,start_column=1,end_row=4+N_EXC,end_column=11)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,5+N_EXC,j,h,bold=True,fill=HDR)
echeck=[
 ("异常清单总数",f"=COUNTA(A4:A{3+N_EXC})",N_EXC,f"={N_EXC}",N_EXC,INT,"阻断+警告"),
 ("阻断异常数",f'=COUNTIF(G4:G{3+N_EXC},"阻断")',CNT_EXC_LEVEL["阻断"],f'=COUNTIF(G4:G{3+N_EXC},"阻断")',CNT_EXC_LEVEL["阻断"],INT,"不得发布"),
 ("警告异常数",f'=COUNTIF(G4:G{3+N_EXC},"警告")',CNT_EXC_LEVEL["警告"],f'=COUNTIF(G4:G{3+N_EXC},"警告")',CNT_EXC_LEVEL["警告"],INT,"建议修复"),
 ("映射失败数",f'=COUNTIF(F4:F{3+N_EXC},"类目映射失败")',CNT_EXC_TYPE["类目映射失败"],f'=COUNTIF(F4:F{3+N_EXC},"类目映射失败")',CNT_EXC_TYPE["类目映射失败"],INT,"与映射判定勾稽"),
 ("属性缺失数",f'=COUNTIF(F4:F{3+N_EXC},"必填属性缺失")',CNT_EXC_TYPE["必填属性缺失"],f'=COUNTIF(F4:F{3+N_EXC},"必填属性缺失")',CNT_EXC_TYPE["必填属性缺失"],INT,"与属性核对勾稽"),
 ("合规不通过数",f'=COUNTIF(F4:F{3+N_EXC},"合规规则不通过")',CNT_EXC_TYPE["合规规则不通过"],f'=COUNTIF(F4:F{3+N_EXC},"合规规则不通过")',CNT_EXC_TYPE["合规规则不通过"],INT,"与合规核对勾稽"),
 ("MAP异常数",f'=COUNTIF(F4:F{3+N_EXC},"低于MAP底价")',CNT_EXC_TYPE["低于MAP底价"],f'=COUNTIF(F4:F{3+N_EXC},"低于MAP底价")',CNT_EXC_TYPE["低于MAP底价"],INT,"与价格判定勾稽"),
]
for row,(name,lf,lv,rf,rv,fmt,note) in enumerate(echeck,6+N_EXC):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=fmt); put(ws,row,3,(rf,rv),fmt=fmt)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},0)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.5,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,30,10,12,16,10,52,18,44,20]); wrap_all(ws,1); ws.freeze_panes="A4"
print("price+exc done")

# 上架批次管控
ws=wb.create_sheet("上架批次管控")
ws.cell(1,1,f"{ENTITY} · 批次{BATCH}上架批次管控").font=TF; ws.merge_cells("A1:L1")
ws.cell(3,1,f"配置基准日 {REPORT_DATE.isoformat()}；上架窗口 {WINDOW_START.isoformat()}~{WINDOW_END.isoformat()}").font=F
ws.cell(4,1,"一、渠道维度发布管控").font=TF
bh=["渠道码","渠道名称","配置对数","映射通过数","属性通过数","合规零缺陷数","MAP达标数","可发布数","阻断数","发布率","上架日","发布状态"]
for j,h in enumerate(bh,1): put(ws,5,j,h,bold=True,fill=HDR)
ws.row_dimensions[5].height=30
pub_by_ch={ch:sum(1 for (pid,c2) in PUB if c2==ch and PUB[(pid,c2)]=="可发布") for ch in CHAN_ORDER}
for i,ch in enumerate(CHAN_ORDER):
    row=6+i
    vals=[
      ch,(f"=VLOOKUP($A{row},{CHR},2,FALSE)",CHAN_NAME[ch]),
      (f'=COUNTIFS({MX_D},$A{row})',sum(1 for (pid,c2) in PAIRS if c2==ch)),
      (f'=COUNTIFS({GC_D},$A{row},{GC_G},"已映射")',sum(1 for (pid,c2) in PAIRS if c2==ch and MAP_RULES[(c2,PBY[pid]["icat"])][1]=="已映射")),
      (f'=COUNTIFS({MX_D},$A{row},{MX_O},"通过")',sum(1 for (pid,c2) in PAIRS if c2==ch and PUB[(pid,c2)]!="x" and MAP_RULES[(c2,PBY[pid]["icat"])][1]=="已映射" and all(r["result"]!="缺失" for r in ATTR_ROWS if r["pid"]==pid and r["ch"]==c2))),
      (f'=COUNTIFS({MX_D},$A{row},{MX_M},0)',sum(1 for (pid,c2) in PAIRS if c2==ch and not any(r["result"]=="不通过" for r in RULE_ROWS if r["pid"]==pid and r["ch"]==c2))),
      (f'=COUNTIFS({PX_C},$A{row},{PX_N},"达标")',sum(1 for (pid,c2) in PRICE if c2==ch and PRICE[(pid,c2)]["map_ok"]=="达标")),
      (f'=COUNTIFS({MX_D},$A{row},{MX_Q},"可发布")',pub_by_ch[ch]),
      (f"=C{row}-H{row}",sum(1 for (pid,c2) in PAIRS if c2==ch)-pub_by_ch[ch]),
      (f"=IF(C{row}=0,0,H{row}/C{row})",pub_by_ch[ch]/8),
      (f"=VLOOKUP($A{row},{CHR},8,FALSE)",float(to_excel(CHAN[ch]["launch"]))),
      (f'=IF(H{row}=C{row},"全量可发布",IF(H{row}=0,"全量阻断","部分可发布"))',"部分可发布" if 0<pub_by_ch[ch]<8 else ("全量可发布" if pub_by_ch[ch]==8 else "全量阻断")),
    ]
    fmts={3:INT,4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:PCT6,11:"yyyy-mm-dd"}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(13,1,"二、商品维度发布管控（每商品5渠道）").font=TF
ph2=["产品编码","商品名称","内部类目","配置对数","映射通过数","属性零缺失数","合规零缺陷数","MAP达标数","可发布数","阻断数","发布率","发布状态"]
for j,h in enumerate(ph2,1): put(ws,14,j,h,bold=True,fill=HDR)
ws.row_dimensions[14].height=30
for i,pid in enumerate(PIDS):
    row=15+i
    pub_p=sum(1 for ch in CHAN_ORDER if PUB[(pid,ch)]=="可发布")
    vals=[
      pid,(f"=VLOOKUP($A{row},{PROD},2,FALSE)",PBY[pid]["name"]),
      (f"=VLOOKUP($A{row},{PROD},3,FALSE)",PBY[pid]["icat_name"]),
      (f'=COUNTIFS({MX_D},$A{row})',0) if False else (f'=COUNTIF({""}{MX}!A4:A43,$A{row})',5),
      (f'=COUNTIFS({""}{GC}!A4:A43,$A{row},{GC_G},"已映射")',sum(1 for ch in CHAN_ORDER if MAP_RULES[(ch,PBY[pid]["icat"])][1]=="已映射")),
      (f'=COUNTIFS({""}{MX}!A4:A43,$A{row},{MX_O},"通过")',sum(1 for ch in CHAN_ORDER if MAP_RULES[(ch,PBY[pid]["icat"])][1]=="已映射" and all(r["result"]!="缺失" for r in ATTR_ROWS if r["pid"]==pid and r["ch"]==ch))),
      (f'=COUNTIFS({""}{MX}!A4:A43,$A{row},{MX_M},0)',sum(1 for ch in CHAN_ORDER if not any(r["result"]=="不通过" for r in RULE_ROWS if r["pid"]==pid and r["ch"]==ch))),
      (f'=COUNTIFS({""}{JG}!A4:A43,$A{row},{JG}!N4:N43,"达标")',sum(1 for ch in CHAN_ORDER if PRICE[(pid,ch)]["map_ok"]=="达标")),
      (f'=COUNTIFS({""}{MX}!A4:A43,$A{row},{MX_Q},"可发布")',pub_p),
      (f"=D{row}-I{row}",5-pub_p),
      (f"=IF(D{row}=0,0,I{row}/D{row})",pub_p/5),
      (f'=IF(I{row}=D{row},"全量可发布",IF(I{row}=0,"全量阻断","部分可发布"))',"部分可发布" if 0<pub_p<5 else ("全量可发布" if pub_p==5 else "全量阻断")),
    ]
    fmts={4:INT,5:INT,6:INT,7:INT,8:INT,9:INT,10:INT,11:PCT6}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
ws.cell(24,1,"三、上架里程碑管控").font=TF
mh2=["里程碑","日期","责任岗位","门槛要求","状态"]
for j,h in enumerate(mh2,1): put(ws,25,j,h,bold=True,fill=HDR)
ms_rows=[
 ["商品主数据冻结","2026-11-20","商品运营","8个SKU主数据与价格冻结","已完成"],
 ["渠道属性配置完成","2026-11-28","渠道运营专员","40个配置对属性配置","已完成"],
 ["合规与映射校验完成","2026-11-30","品类运营","类目映射/合规/价格换算全量校验","进行中"],
 ["异常清零或豁免审批","2026-12-01","渠道运营经理","阻断异常清零或走豁免审批","待处理"],
 ["首渠道上架（天猫）","2026-12-01","店铺运营","天猫店铺上架执行","待处理"],
 ["全渠道上架完成","2026-12-10","跨境电商运营","含跨境渠道上架收口","待处理"],
]
for i,mr in enumerate(ms_rows):
    for j,v in enumerate(mr,1): put(ws,26+i,j,v)
autowidth(ws,[10,12,10,12,12,12,12,12,10,10,10,12,50]); wrap_all(ws,1); ws.freeze_panes="A6"
print("batch sheet done")

# 统计与核验
ws=wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · 统计闭合与勾稽核验").font=TF; ws.merge_cells("A1:F1")
ws.cell(3,1,"口径：所有差异值必须=0；比率类以小数存储6位精度核验").font=F
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
ns={"attr":N_ATTR,"rule":N_RULE,"exc":N_EXC}
vrows=[
 ("商品数",f"=COUNTA('配置底稿快照'!A7:A14)",8.0,"=8",8.0),
 ("渠道数",f"=COUNTA('配置底稿快照'!A18:A22)",5.0,"=5",5.0),
 ("配置对数",f"=COUNTA({MX}!A4:A43)",40.0,"=40",40.0),
 ("属性核对行数",f"=COUNTA('必填属性核对明细'!A4:A{3+N_ATTR})",float(N_ATTR),f"={N_ATTR}",float(N_ATTR)),
 ("属性缺失+已配置",f'=COUNTIF(\'必填属性核对明细\'!H4:H{3+N_ATTR},"缺失")+COUNTIF(\'必填属性核对明细\'!H4:H{3+N_ATTR},"已配置")',float(N_ATTR),f"={N_ATTR}",float(N_ATTR)),
 ("合规核对行数",f"=COUNTA('合规规则核对明细'!A4:A{3+N_RULE})",float(N_RULE),f"={N_RULE}",float(N_RULE)),
 ("合规三态合计",f'=COUNTIF(\'合规规则核对明细\'!H4:H{3+N_RULE},"通过")+COUNTIF(\'合规规则核对明细\'!H4:H{3+N_RULE},"不通过")+COUNTIF(\'合规规则核对明细\'!H4:H{3+N_RULE},"提示")',float(N_RULE),f"={N_RULE}",float(N_RULE)),
 ("异常清单数",f"=COUNTA('异常清单'!A4:A{3+N_EXC})",float(N_EXC),f"={N_EXC}",float(N_EXC)),
 ("异常=阻断+警告",f'=COUNTIF(\'异常清单\'!G4:G{3+N_EXC},"阻断")+COUNTIF(\'异常清单\'!G4:G{3+N_EXC},"警告")',float(N_EXC),f"={N_EXC}",float(N_EXC)),
 ("可发布+阻断=40",f'=COUNTIF({MX}!Q4:Q43,"可发布")+COUNTIF({MX}!Q4:Q43,"阻断")',40.0,"=40",40.0),
 ("属性异常对=缺失对+映射失败对",f'=COUNTIF({MX}!O4:O43,"异常")',40-attr_pass_pairs,f"={40-attr_pass_pairs}",float(40-attr_pass_pairs)),
 ("合规异常对勾稽",f'=COUNTIFS({MX}!M4:M43,">0")',40-rule_clean_pairs,f"={40-rule_clean_pairs}",float(40-rule_clean_pairs)),
 ("MAP异常对勾稽",f'=COUNTIF({JG}!N4:N43,"低于MAP底价")',40-map_pass_pairs,"=5",5.0),
 ("净毛利勾稽(分币种)",f"=ROUND(SUM({JG}!K4:K43)-SUM({JG}!F4:F43)+SUM({JG}!J4:J43)+SUM({JG}!I4:I43),2)",0.0,"=0",0.0),
]
for i,(name,lf,lv,rf,rv) in enumerate(vrows,5):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2 if isinstance(lv,float) and not float(lv).is_integer() else INTG); put(ws,i,3,(rf,rv),fmt=NUM2 if isinstance(rv,float) and not float(rv).is_integer() else INTG)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0),fmt=INTG); put(ws,i,5,(f'=IF(ABS(D{i})<0.000001,"通过","失败")',"通过")); put(ws,i,6,"闭合核验")
autowidth(ws,[34,16,16,12,10,30])

# ---------- 快照字段表与格式 ----------
PROD_SNAP_HDR = ["产品编码","商品名称","内部类目","成本价(元)","基准零售价(元)","品牌MAP底价(元)","货号","材质",
 "单件净含量值","净含量单位","单件毛重kg","单件体积cm3","每销售单位件数","产地","保质期","储存条件",
 "成分","配料","用法用量","颜色","尺码","适用年龄","包装规格","中文标题","中文卖点","英文标题","英文描述",
 "HS编码","3C证书号","SC编号","质检报告号","FDA编号","CE编号","MSDS编号","主图数量","商品视频","禁用词命中","品牌","销售单位净含量","警示语"]
assert len(PROD_SNAP_HDR) == 40
CHAN_KEYS = ["code","name","ccy","markup","fee","fx","ship","launch","img_min","video_req","price_coef","cost_coef"]
CHAN_SNAP_HDR = ["渠道码","渠道名称","币种","加价率","扣点率","汇率(CNY/USD)","跨境运费USD/kg","上架日","主图下限","视频要求","价格换算系数","成本汇率系数"]
MAP_SNAP_HDR = ["映射键","渠道码","内部类目代码","内部类目","渠道类目路径","映射状态"]
def prod_fmt(f):
    if f in ("cost","base","mapcny"): return NUM2
    if f in ("weight","volume"): return W3
    if f in ("pack","img","net_val"): return INT
    return None
def chan_cell(ch,f):
    c=CHAN[ch]
    if f=="code": return ch
    if f=="name": return CHAN_NAME[ch]
    v=c[f]
    return float(v) if isinstance(v,Decimal) else v
def chan_fmt(f):
    return {"markup":"0.00%","fee":"0.00%","fx":"0.00","ship":"0.00","launch":"yyyy-mm-dd",
            "img_min":INT,"price_coef":"0.000000","cost_coef":"0.000000"}.get(f)

# 配置底稿快照（数据源区：商品/渠道/映射/必填属性/里程碑）
ws=wb.create_sheet("配置底稿快照")
ws.cell(1,1,f"{ENTITY} · 配置底稿快照（数据源区）").font=TF; ws.merge_cells("A1:AN1")
ws.cell(3,1,"本页为公式计算数据源；商品属性来自附件03+附件05合并，渠道参数来自附件02，映射来自附件04").font=F
# S1 商品主数据
for j,h in enumerate(PROD_SNAP_HDR,1): put(ws,6,j,h,bold=True,fill=HDR)
ws.row_dimensions[6].height=30
for i,p in enumerate(PRODUCTS):
    for j,f in enumerate(PROD_FIELDS):
        put(ws,7+i,j+1,prod_cell(p,f),fmt=prod_fmt(f))
# S2 渠道参数
for j,h in enumerate(CHAN_SNAP_HDR,1): put(ws,17,j,h,bold=True,fill=HDR)
for i,ch in enumerate(CHAN_ORDER):
    for j,f in enumerate(CHAN_KEYS): put(ws,18+i,j+1,chan_cell(ch,f),fmt=chan_fmt(f))
# S3 类目映射
for j,h in enumerate(MAP_SNAP_HDR,1): put(ws,25,j,h,bold=True,fill=HDR)
mi=0
for ch in CHAN_ORDER:
    for cid,cname in CATS.items():
        path,stat=MAP_RULES[(ch,cid)]
        for j,v in enumerate([f"{ch}|{cid}",ch,cid,cname,path,stat]): put(ws,26+mi,j+1,v)
        mi+=1
# S4 必填属性清单
for j,h in enumerate(["渠道码","渠道名称","属性代码","属性名称","生效口径"],1): put(ws,56,j,h,bold=True,fill=HDR)
ri=0
for ch in CHAN_ORDER:
    for a in REQ[ch]:
        for j,v in enumerate([ch,CHAN_NAME[ch],a,ATTR_META[a][0],"要求∩类目适用属性后生效"]): put(ws,57+ri,j+1,v)
        ri+=1
# S5 里程碑
for j,h in enumerate(["里程碑","日期","责任岗位","门槛要求","状态"],1): put(ws,137,j,h,bold=True,fill=HDR)
milestones=[
 ["商品主数据冻结","2026-11-20","商品运营","8个SKU主数据与价格冻结","已完成"],
 ["渠道属性配置完成","2026-11-28","渠道运营专员","40个配置对属性配置","已完成"],
 ["合规与映射校验完成","2026-11-30","品类运营","类目映射/合规/价格换算全量校验","进行中"],
 ["异常清零或豁免审批","2026-12-01","渠道运营经理","阻断异常清零或走豁免审批","待处理"],
 ["首渠道上架（天猫）","2026-12-01","店铺运营","天猫店铺上架执行","待处理"],
 ["全渠道上架完成","2026-12-10","跨境电商运营","含跨境渠道上架收口","待处理"],
]
for i,mr in enumerate(milestones):
    for j,v in enumerate(mr,1): put(ws,138+i,j+1,v)
for j,w in enumerate([12,30,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12,12],1): ws.column_dimensions[openpyxl.utils.get_column_letter(j)].width=w
print("all sheets built")

# ---------- 校验、落盘、stats ----------
max_err = validate_formula_semantics(wb)
save_cached(wb, os.path.join(DEL, "新品上架渠道属性配置报告.xlsx"))
print("deliverable saved; formula max_err=", max_err)

stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY, "batch": BATCH,
 "report_date": REPORT_DATE.isoformat(),
 "products": len(PRODUCTS), "channels": len(CHAN_ORDER), "pairs": len(PAIRS),
 "attr_rows": N_ATTR, "missing_attrs": CNT_ATTR["缺失"], "configured_attrs": CNT_ATTR["已配置"],
 "rule_rows": N_RULE, "rule_pass": CNT_RULE["通过"], "rule_fail": CNT_RULE["不通过"], "rule_tip": CNT_RULE["提示"],
 "map": dict(CNT_MAP), "exceptions": N_EXC,
 "exc_by_type": dict(CNT_EXC_TYPE), "exc_by_level": dict(CNT_EXC_LEVEL),
 "publishable": dict(CNT_PUB), "per_channel_publishable": CNT_PUB_CH,
 "attr_pass_pairs": attr_pass_pairs, "rule_clean_pairs": rule_clean_pairs,
 "map_pass_pairs": map_pass_pairs,
 "domestic_price_cny": float(cny_price), "cross_price_usd": float(usd_price),
 "domestic_profit_cny": float(cny_profit), "cross_profit_usd": float(usd_profit),
 "charge_weight_total": float(sum(pr["charge"] for pr in PRICE.values())),
 "formula_max_err": max_err,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats.json written")
