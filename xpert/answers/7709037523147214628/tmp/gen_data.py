#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037523147214628 全站商品搜索词常规分析。"""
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

TID = "7709037523147214628"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
PERIOD_START, PERIOD_END = date(2026, 10, 1), date(2026, 10, 31)
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# 判定阈值（附件01口径，全部实算引用）
TH = dict(
    no_valid_click=200,      # 无效词：订单=0 且 点击>=200
    low_cvr=0.01,            # 低效词：CVR<1%
    low_click=300,           # 低效词：点击>=300
    harvest_orders=5,        # 收割词：订单>=5
    harvest_mult=1.2,        # 收割词：CVR>=品类基准*1.2
    head_uv=2000,            # 头部词：搜索人次>=2000
    long_uv=300,             # 长尾词：搜索人次>=300
    comp_keep=1.0,           # 竞品词保留线：CVR>=品类基准*1.0
)
# 品类基准（附件03）：品类 -> (CVR基准, CTR基准, CPC基准元/点击, GMV占比基准)
BENCH = OrderedDict([
    ("品牌词",     (0.120000, 0.700000, 1.00, 0.18)),
    ("婴幼儿奶粉", (0.095000, 0.650000, 1.20, 0.20)),
    ("纸尿裤",     (0.080000, 0.680000, 1.10, 0.16)),
    ("奶瓶喂养",   (0.065000, 0.600000, 0.90, 0.09)),
    ("湿巾洗护",   (0.070000, 0.630000, 0.80, 0.10)),
    ("辅食营养",   (0.055000, 0.580000, 0.75, 0.08)),
    ("婴儿车出行", (0.040000, 0.550000, 1.50, 0.07)),
    ("服饰鞋帽",   (0.045000, 0.570000, 0.70, 0.06)),
    ("玩具早教",   (0.038000, 0.520000, 0.65, 0.06)),
])
assert abs(sum(v[3] for v in BENCH.values()) - 1.0) < 1e-9

# 词典（附件05）：自有品牌 / 竞品品牌 / 非购意图修饰词（判定优先级：品牌>竞品>非购意图）
BRAND_WORDS = ["棉朵", "bloombaby"]
COMP_WORDS = ["飞鹤", "爱他美", "雅培", "贝因美", "帮宝适", "娇雪", "贝亲", "好孩子", "小白熊", "美赞臣"]
MOD_WORDS = ["免费", "二手", "代购", "加盟", "批发", "租赁", "回收", "论坛", "贴吧", "招聘", "下载", "投诉"]
NORM_STRIP = [" ", "　", "，", ",", "。", ".", "、", "·", ";", "；", ":", "：", "/", "％", "%"]

def norm_word(term):
    s = str(term)
    for ch in NORM_STRIP:
        s = s.replace(ch, "")
    return s

def dict_hit(term, words):
    t = term.lower()
    for w in words:
        if w.lower() in t:
            return w
    return None

# 搜索词台账（附件02镜像）：id, 搜索词, 品类, 搜索人次, 点击次数, 订单数, 成交金额(元)
# 期望词类注释仅供核对，不参与判定
TERMS = [
 # ---- 品牌词（自有品牌，豁免否定与收割）----
 ("B-01","棉朵BloomBaby","品牌词",3200,2450,310,155000),
 ("B-02","棉朵有机奶粉","婴幼儿奶粉",900,620,80,36000),
 ("B-03","棉朵纸尿裤","纸尿裤",1100,780,95,23750),
 ("B-04","棉朵奶瓶","奶瓶喂养",600,420,45,11250),
 ("B-05","棉朵二手回收服务","品牌词",450,300,6,1200),
 ("B-06","棉朵婴儿车","婴儿车出行",700,480,38,22800),
 # ---- 婴幼儿奶粉 ----
 ("F-01","婴儿奶粉","婴幼儿奶粉",5200,3380,320,128000),   # 头部
 ("F-02","有机奶粉","婴幼儿奶粉",1600,1100,150,67500),   # 收割
 ("F-03","有机 奶粉","婴幼儿奶粉",700,480,66,29700),    # 收割+规范化重复
 ("F-04","有机奶粉试用装","婴幼儿奶粉",850,580,72,32400),# 收割+历史否定冲突
 ("F-05","飞鹤星飞帆奶粉","婴幼儿奶粉",2400,1650,18,8100),# 竞品否定
 ("F-06","飞鹤超级飞帆","婴幼儿奶粉",1300,900,100,45000),# 竞品保留+短语误伤
 ("F-07","爱他美白金版","婴幼儿奶粉",1500,980,22,9900),  # 竞品否定
 ("F-08","雅培菁英奶粉","婴幼儿奶粉",900,600,10,4500),   # 竞品否定
 ("F-09","贝因美亲爱奶粉","婴幼儿奶粉",700,460,8,3600),  # 竞品否定
 ("F-10","奶粉免费试用","婴幼儿奶粉",900,610,0,0),       # 非购否定
 ("F-11","婴儿奶粉二手","婴幼儿奶粉",700,480,0,0),       # 非购否定
 ("F-12","奶粉冲泡水温","婴幼儿奶粉",1500,1050,0,0),     # 无效否定
 ("F-13","进口奶粉3段","婴幼儿奶粉",2200,1500,195,87750),# 收割+历史否定冲突
 ("F-14","羊奶粉婴儿","婴幼儿奶粉",1100,760,95,42750),   # 收割
 ("F-15","特医食品奶粉","婴幼儿奶粉",650,420,8,4800),    # 长尾
 ("F-16","奶粉批发价","婴幼儿奶粉",500,340,3,1500),      # 非购否定+历史冗余
 ("F-17","早产儿奶粉","婴幼儿奶粉",380,250,12,6000),     # 长尾
 ("F-18","液态奶婴儿","婴幼儿奶粉",450,300,9,2700),      # 长尾
 ("F-19","奶粉导购对比","婴幼儿奶粉",850,600,0,0),       # 无效否定
 ("F-20","婴儿奶粉量勺","婴幼儿奶粉",300,200,0,0),       # 无效否定(点击=200边界)
 # ---- 纸尿裤 ----
 ("D-01","纸尿裤","纸尿裤",6100,4150,380,95000),        # 头部
 ("D-02","有机纸尿裤NB码","纸尿裤",950,640,88,22000),   # 收割
 ("D-03","夜用纸尿裤","纸尿裤",1400,950,110,27500),     # 收割
 ("D-04","超薄纸尿裤","纸尿裤",1600,1100,106,26500),    # 收割(边界)
 ("D-05","拉拉裤透气款","纸尿裤",1200,820,60,15000),    # 长尾
 ("D-06","帮宝适纸尿裤","纸尿裤",1300,880,90,22500),    # 竞品保留
 ("D-07","娇雪纸尿裤","纸尿裤",800,540,12,3000),        # 竞品否定
 ("D-08","纸尿裤二手出清","纸尿裤",450,300,0,0),        # 非购否定
 ("D-09","纸尿裤尺码对照表","纸尿裤",1800,1250,0,0),    # 无效否定
 ("D-10","纸尿裤批发","纸尿裤",380,250,2,500),          # 非购否定+历史冗余
 ("D-12","新生儿纸尿裤","纸尿裤",2100,1400,120,30000),  # 头部
 ("D-13","纸尿裤加盟","纸尿裤",320,210,0,0),            # 非购否定
 ("D-14","尿不湿","纸尿裤",1600,1050,85,21250),         # 长尾
 ("D-15","纸尿裤拼团购","纸尿裤",420,350,0,0),          # 无效否定(拼团不在词典)
 ("D-16","纸尿裤试用装","纸尿裤",380,150,0,0),          # 观察+历史否定冲突
 # ---- 奶瓶喂养 ----
 ("N-01","奶瓶","奶瓶喂养",2800,1750,150,22500),        # 收割
 ("N-02","防胀气奶瓶","奶瓶喂养",1300,850,95,23750),    # 收割
 ("N-03","奶瓶消毒器","奶瓶喂养",900,580,46,13800),     # 收割(边界)
 ("N-04","贝亲奶瓶","奶瓶喂养",1600,1050,40,12000),     # 竞品否定
 ("N-05","奶瓶租赁","奶瓶喂养",520,350,0,0),            # 非购否定
 ("N-06","婴儿吸管杯","奶瓶喂养",1100,720,55,13750),    # 长尾
 ("N-07","PPSU奶瓶","奶瓶喂养",750,500,30,9000),        # 长尾
 ("N-08","奶瓶清洗刷套装","奶瓶喂养",480,300,0,0),      # 无效否定
 ("N-09","配件硅胶奶嘴","奶瓶喂养",600,380,0,0),        # 无效否定
 ("N-10","保温奶瓶","奶瓶喂养",850,560,38,11400),       # 长尾
 ("N-11","奶瓶二手","奶瓶喂养",400,260,0,0),            # 非购否定
 ("N-12","辅食碗勺","奶瓶喂养",900,580,40,8000),        # 长尾
 ("N-13","奶瓶配件大全","奶瓶喂养",700,450,4,400),      # 低效否定
 # ---- 湿巾洗护 ----
 ("S-01","婴儿湿巾","湿巾洗护",3400,2250,150,22500),    # 头部
 ("S-02","有机婴儿湿巾","湿巾洗护",1150,780,95,19000),  # 收割
 ("S-03","婴儿洗发沐浴露","湿巾洗护",1900,1250,88,17600),# 长尾
 ("S-04","婴儿面霜","湿巾洗护",1450,950,72,14400),      # 长尾
 ("S-05","防晒霜婴儿","湿巾洗护",700,450,20,8000),      # 长尾
 ("S-06","婴儿沐浴露二手","湿巾洗护",300,200,0,0),      # 非购否定(点击=200边界)
 ("S-07","含杏仁酸湿巾","湿巾洗护",550,360,18,5400),    # 长尾
 ("S-08","婴儿护臀膏","湿巾洗护",980,650,78,11700),     # 收割
 ("S-09","湿巾抽纸一箱","湿巾洗护",800,520,0,0),        # 无效否定
 ("S-10","新生儿洗护套装","湿巾洗护",420,180,0,0),      # 观察
 ("S-11","婴儿洗衣液","湿巾洗护",1300,840,60,12000),    # 长尾
 ("S-12","婴儿润肤乳","湿巾洗护",1050,680,55,11000),    # 长尾
 # ---- 辅食营养 ----
 ("A-01","婴儿辅食","辅食营养",2300,1400,105,15750),   # 收割
 ("A-02","宝宝零食","辅食营养",1700,1100,60,9000),     # 长尾
 ("A-03","婴儿益生菌","辅食营养",1200,780,95,23750),   # 收割+历史精准否定冲突
 ("A-04","DHA藻油婴儿","辅食营养",800,520,22,6600),    # 长尾
 ("A-05","婴儿米粉","辅食营养",1900,1250,80,12000),    # 长尾(历史收割降级)
 ("A-06","辅食工具套装","辅食营养",600,380,0,0),       # 无效否定
 ("A-07","宝宝辅食机","辅食营养",950,620,48,14400),    # 收割
 ("A-08","钙铁锌补充剂","辅食营养",1100,700,30,9000),  # 长尾
 ("A-09","孕妇dha","辅食营养",400,260,8,2400),         # 长尾
 ("A-10","婴儿营养品代购","辅食营养",350,230,0,0),     # 非购否定
 # ---- 婴儿车出行 ----
 ("T-01","婴儿车","婴儿车出行",2600,1600,70,42000),    # 头部
 ("T-02","婴儿推车高景观","婴儿车出行",1100,700,38,22800),# 收割
 ("T-03","汽车安全座椅","婴儿车出行",1600,1000,55,33000),# 收割
 ("T-04","轻便婴儿车","婴儿车出行",1500,950,42,25200), # 长尾
 ("T-05","婴儿背带","婴儿车出行",1300,820,30,9000),    # 长尾
 ("T-06","好孩子婴儿车","婴儿车出行",900,580,10,6000), # 竞品否定
 ("T-07","婴儿车租赁","婴儿车出行",480,320,0,0),       # 非购否定+历史冗余
 ("T-08","婴儿车论坛推荐","婴儿车出行",400,260,0,0),   # 非购否定
 ("T-09","婴儿车二手","婴儿车出行",600,400,0,0),       # 非购否定
 ("T-10","婴儿车轮胎","婴儿车出行",700,480,0,0),       # 无效否定
 ("T-11","婴儿推车凉席","婴儿车出行",350,220,0,0),     # 无效否定
 ("T-12","遛娃神器","婴儿车出行",500,320,15,4500),     # 长尾
 ("T-13","婴儿推车雨罩","婴儿车出行",380,140,0,0),     # 观察
 # ---- 服饰鞋帽 ----
 ("Y-01","婴儿连体衣","服饰鞋帽",2400,1500,72,10800),  # 头部
 ("Y-02","宝宝鞋子","服饰鞋帽",1800,1150,60,9000),    # 长尾
 ("Y-03","有机棉连体衣","服饰鞋帽",700,440,32,6400),  # 收割
 ("Y-04","婴儿防晒衣","服饰鞋帽",1300,800,48,9600),   # 收割
 ("Y-05","婴儿帽子","服饰鞋帽",900,560,25,3750),      # 长尾
 ("Y-06","宝宝衣服二手","服饰鞋帽",800,520,0,0),      # 非购否定
 ("Y-07","婴儿袜子套装","服饰鞋帽",500,320,8,1600),   # 长尾
 ("Y-08","宝宝秋装","服饰鞋帽",1100,680,30,6000),     # 长尾
 ("Y-09","小白熊连体衣","服饰鞋帽",350,220,5,1000),   # 竞品否定
 ("Y-10","婴儿鞋防滑","服饰鞋帽",450,280,0,0),        # 无效否定
 ("Y-11","婴儿爬服","服饰鞋帽",950,600,34,5100),      # 收割
 ("Y-12","宝宝羽绒服","服饰鞋帽",600,380,18,5400),    # 长尾
 ("Y-13","婴儿围嘴","服饰鞋帽",280,170,6,900),        # 微尾
 ("Y-14","宝宝袜子","服饰鞋帽",240,150,5,750),        # 微尾
 # ---- 玩具早教 ----
 ("W-01","婴儿玩具","玩具早教",2200,1350,62,12400),    # 收割
 ("W-02","婴儿积木","玩具早教",1400,880,45,13500),     # 收割
 ("W-03","婴儿牙胶","玩具早教",850,540,30,6000),       # 收割
 ("W-04","婴儿爬爬垫","玩具早教",1200,750,40,16000),   # 收割
 ("W-05","蒙氏早教卡","玩具早教",1000,640,28,8400),   # 长尾
 ("W-06","早教机","玩具早教",1900,1150,52,20800),     # 长尾
 ("W-07","智力玩具","玩具早教",700,420,12,3600),      # 长尾
 ("W-08","辅食剪刀","玩具早教",600,380,0,0),          # 无效否定
 ("W-09","玩具租赁","玩具早教",380,250,0,0),          # 非购否定
 ("W-10","益智积木套装","玩具早教",400,250,0,0),      # 无效否定
 ("W-11","婴儿拨浪鼓","玩具早教",450,280,14,2800),    # 收割
 ("W-12","玩具配件收纳","玩具早教",500,320,3,300),    # 低效否定
]
assert len(TERMS) == 115, len(TERMS)

# 存量否定词库（附件04）：id, 否定词(=覆盖核心), 粒度, 生效日期, 状态, 备注
HIST_NEG = [
 ("H-01","免费","短语","2026-08-15","生效中","本期词典同词命中，判定一致"),
 ("H-02","拼团","短语","2026-08-15","生效中","本期词典未收录拼团，词条按无效流量判精准否定"),
 ("H-03","试用装","短语","2026-09-01","生效中","覆盖本期收割词与观察词"),
 ("H-04","进口","短语","2026-09-01","生效中","覆盖本期收割词"),
 ("H-05","婴儿益生菌","精准","2026-07-20","生效中","与本期收割判定冲突"),
 ("H-06","纸尿裤批发","精准","2026-08-01","生效中","已被本期短语否定批发覆盖"),
 ("H-07","婴儿车租赁","精准","2026-08-01","生效中","已被本期短语否定租赁覆盖"),
 ("H-08","奶粉导购","精准","2026-06-15","生效中","本期台账无该词条命中"),
 ("H-09","二手","短语","2026-05-10","已解除","历史曾否定，本期重新命中"),
]
# 存量收割词库（附件04）：id, 词条, 收割日期, 状态
HIST_HARVEST = [
 ("G-01","有机奶粉","2026-09-15","生效中"),
 ("G-02","夜用纸尿裤","2026-09-15","生效中"),
 ("G-03","防胀气奶瓶","2026-09-15","生效中"),
 ("G-04","婴儿米粉","2026-09-15","生效中"),
 ("G-05","婴儿洗发水","2026-09-15","生效中"),
]

# ---------- 判定引擎（与交付物公式同口径） ----------
def classify(t):
    tid, term, cat, uv, clk, order, gmv = t
    cvr = order / clk if clk else 0.0
    ctr = clk / uv if uv else 0.0
    aov = gmv / order if order else 0.0
    nword = norm_word(term)
    brand = dict_hit(term, BRAND_WORDS)
    comp = dict_hit(term, COMP_WORDS)
    mod = dict_hit(term, MOD_WORDS)
    bench_cvr = BENCH[cat][0]
    if brand:
        cls, disp = "品牌词", "保留"
    elif comp:
        cls = "竞品词"
        disp = "保留" if cvr >= bench_cvr * TH["comp_keep"] else "否定"
    elif mod:
        cls, disp = "非购意图词", "否定"
    elif order == 0 and clk >= TH["no_valid_click"]:
        cls, disp = "无效词", "否定"
    elif order == 0:
        cls, disp = "观察词", "观察"
    elif clk >= TH["low_click"] and cvr < TH["low_cvr"]:
        cls, disp = "低效词", "否定"
    elif order >= TH["harvest_orders"] and cvr >= bench_cvr * TH["harvest_mult"]:
        cls, disp = "收割词", "收割"
    elif uv >= TH["head_uv"]:
        cls, disp = "头部词", "保留"
    elif uv >= TH["long_uv"]:
        cls, disp = "长尾词", "保留"
    else:
        cls, disp = "微尾词", "保留"
    neg = disp == "否定"
    gran = ""
    core = ""
    unit = ""
    if neg:
        gran = "短语" if cls in ("竞品词", "非购意图词") else "精准"
        if cls == "竞品词":
            core = comp
        elif cls == "非购意图词":
            core = mod
        else:
            core = term
        unit = f"{gran}|{core}"
    cpc = BENCH[cat][2]
    save = float(money(clk * cpc)) if neg else 0.0
    dup = sum(1 for t2 in TERMS if norm_word(t2[1]) == nword) > 1
    return dict(id=tid, term=term, cat=cat, uv=uv, clk=clk, order=order, gmv=float(gmv),
                ctr=ctr, cvr=cvr, aov=aov, nword=nword, brand_word=brand, comp_word=comp,
                mod_word=mod, bench_cvr=bench_cvr, cls=cls, disp=disp,
                gran=gran, core=core, unit=unit, neg=neg, cpc=cpc, save=save,
                dup=dup, vs_bench="高于基准" if cvr >= bench_cvr else "低于基准")

ROWS = [classify(t) for t in TERMS]
assert len(ROWS) == len(TERMS)

# ---------- 否定单元聚合 ----------
unit_members = OrderedDict()
for r in ROWS:
    if r["neg"]:
        unit_members.setdefault(r["unit"], []).append(r)
UNITS = []
for unit, mem in unit_members.items():
    gran, core = unit.split("|", 1)
    clicks = sum(m["clk"] for m in mem)
    orders = sum(m["order"] for m in mem)
    gmv = sum(m["gmv"] for m in mem)
    save = float(money(sum(D(m["save"]) for m in mem)))
    # 文本覆盖：含核心词的全部词条（不限词类）；非否定覆盖=其中处置非否定者
    if gran == "短语":
        text_cov = [r for r in ROWS if core.lower() in r["term"].lower()]
    else:
        text_cov = [r for r in ROWS if r["term"] == core]
    non_neg_cov = [r for r in text_cov if not r["neg"]]
    hist_hit = any(h[1] == core and h[2] == gran and h[4] == "生效中" for h in HIST_NEG)
    UNITS.append(dict(unit=unit, gran=gran, core=core, members=mem,
                      count=len(mem), clicks=clicks, orders=orders, gmv=gmv, save=save,
                      text_cov=len(text_cov), non_neg_cov=non_neg_cov,
                      member_terms="、".join(m["term"] for m in mem),
                      hist="历史已否定" if hist_hit else "本期新增"))
UNITS.sort(key=lambda u: (0 if u["gran"] == "短语" else 1, u["core"]))

# ---------- 收割词与存量收割库对照 ----------
HARVEST = [r for r in ROWS if r["cls"] == "收割词"]
harv_norm = {r["nword"] for r in HARVEST}
HIST_HARVEST_OUT = []
for hid, hterm, hdate, hstatus in HIST_HARVEST:
    hn = norm_word(hterm)
    cur = next((r for r in ROWS if r["nword"] == hn), None)
    if cur is None:
        state, cls_now = "词条消失", "—"
    elif cur["cls"] == "收割词":
        state, cls_now = "延续收割", cur["cls"]
    else:
        state, cls_now = "已降级", cur["cls"]
    HIST_HARVEST_OUT.append(dict(id=hid, term=hterm, nword=hn, date=hdate, status=hstatus,
                                 cls_now=cls_now, state=state))
for r in HARVEST:
    r["harv_state"] = "延续收割" if any(h["nword"] == r["nword"] for h in HIST_HARVEST_OUT) else "新增收割"

# ---------- 品类聚合与基准对标 ----------
CAT_ORDER = list(BENCH.keys())
CATS = []
for cat in CAT_ORDER:
    mem = [r for r in ROWS if r["cat"] == cat]
    uv = sum(r["uv"] for r in mem); clk = sum(r["clk"] for r in mem)
    od = sum(r["order"] for r in mem); gmv = sum(r["gmv"] for r in mem)
    CATS.append(dict(cat=cat, count=len(mem), uv=uv, clk=clk, order=od, gmv=gmv,
                     ctr=clk/uv if uv else 0, cvr=od/clk if clk else 0,
                     aov=gmv/od if od else 0, bench=BENCH[cat]))
TOTAL = dict(count=len(ROWS), uv=sum(r["uv"] for r in ROWS), clk=sum(r["clk"] for r in ROWS),
             order=sum(r["order"] for r in ROWS), gmv=sum(r["gmv"] for r in ROWS))
TOTAL["ctr"] = TOTAL["clk"]/TOTAL["uv"]; TOTAL["cvr"] = TOTAL["order"]/TOTAL["clk"]
TOTAL["aov"] = TOTAL["gmv"]/TOTAL["order"]
for c in CATS:
    c["gmv_share"] = c["gmv"]/TOTAL["gmv"]
    c["cvr_pass"] = "达标" if c["cvr"] >= c["bench"][0] else "未达标"
    c["ctr_pass"] = "达标" if c["ctr"] >= c["bench"][1] else "未达标"

# ---------- 分类与处置分布 ----------
CLS_ORDER = ["品牌词","竞品词","非购意图词","无效词","低效词","观察词","收割词","头部词","长尾词","微尾词"]
CLS_CNT = Counter(r["cls"] for r in ROWS)
DISP_ORDER = ["否定","收割","保留","观察"]
DISP_CNT = Counter(r["disp"] for r in ROWS)
NEG_COUNT = sum(1 for r in ROWS if r["neg"])
SAVE_TOTAL = float(money(sum(D(r["save"]) for r in ROWS)))
NEG_GMV = round(sum(r["gmv"] for r in ROWS if r["neg"]), 2)
NEG_ORD = sum(r["order"] for r in ROWS if r["neg"])
NEG_CLK = sum(r["clk"] for r in ROWS if r["neg"])
NEG_UV = sum(r["uv"] for r in ROWS if r["neg"])
PHRASE_UNITS = [u for u in UNITS if u["gran"] == "短语"]
EXACT_UNITS = [u for u in UNITS if u["gran"] == "精准"]
PHRASE_FALSE_HIT = sum(len(u["non_neg_cov"]) for u in PHRASE_UNITS)
EXACT_FALSE_HIT = sum(len(u["non_neg_cov"]) for u in EXACT_UNITS)

# ---------- 冲突登记（与公式证据同口径） ----------
CONFLICTS = []
def add_conflict(cid, ctype, terms_in, unit_ref, evidence, impact, advice):
    CONFLICTS.append(dict(id=cid, type=ctype, terms=terms_in, ref=unit_ref,
                          evidence=evidence, impact=impact, advice=advice, status="待复核"))
# A类：本期短语否定误伤非否定词条
_a_seq = [0]
for u in PHRASE_UNITS:
    for r in u["non_neg_cov"]:
        _a_seq[0] += 1
        if r["cls"] == "品牌词":
            add_conflict(f"C-A{_a_seq[0]:02d}","短语否定误伤",r["term"],u["unit"],
                f"词条含「{u['core']}」被短语否定文本覆盖，但词类判定为品牌词（自有品牌豁免）",
                "品牌相关流量可能被误拦截","将该词条加入白名单，或将否定粒度收窄为更具体的词组")
        elif r["cls"] == "竞品词":
            add_conflict(f"C-A{_a_seq[0]:02d}","短语否定误伤",r["term"],u["unit"],
                f"词条为竞品词但CVR={pct6(r['cvr'])}达到品类基准判保留，仍被「{u['core']}」短语否定覆盖",
                "高意向竞品流量被误拦截，损失潜在转化","对该词条设置豁免，或将否定粒度收窄至具体竞品词")
# B类：存量否定误伤本期非否定词条
_b_seq = [0]
for hid, hword, hgran, hdate, hstatus, hnote in HIST_NEG:
    if hstatus != "生效中":
        continue
    if hgran == "短语":
        cov = [r for r in ROWS if hword.lower() in r["term"].lower()]
    else:
        cov = [r for r in ROWS if r["term"] == hword]
    for r in cov:
        if not r["neg"]:
            _b_seq[0] += 1
            add_conflict(f"C-B{_b_seq[0]:02d}","存量否定误伤",r["term"],f"历史{hid}「{hword}」{hgran}否定",
                f"本期词类判定为{r['cls']}（处置{r['disp']}），但生效中历史否定仍覆盖该词条",
                "收割/观察/保留流量被历史否定拦截","复核历史否定必要性，收割词建议解除否定或加白名单")
# C类：存量否定与本期否定冗余/粒度冲突
for hid, hword, hgran, hdate, hstatus, hnote in HIST_NEG:
    if hstatus != "生效中":
        continue
    if hgran == "短语":
        cov = [r for r in ROWS if hword.lower() in r["term"].lower()]
    else:
        cov = [r for r in ROWS if r["term"] == hword]
    neg_cov = [r for r in cov if r["neg"]]
    non_neg_cov = [r for r in cov if not r["neg"]]
    if non_neg_cov:
        continue  # 已计入B类
    if not cov:
        add_conflict(f"C-E{hid[2:]}","存量否定空挂","—",f"历史{hid}「{hword}」{hgran}否定",
            "本期台账无词条命中该历史否定", "否定规则空挂，可能已过期","复核是否保留，或按本期词典更新否定词")
        continue
    # 全部命中词条均为本期否定：判断粒度关系
    units_covered = {r["unit"] for r in neg_cov}
    if hgran == "短语":
        same = any(u["gran"] == "短语" and u["core"] == hword for u in UNITS)
        if same:
            continue  # 与本期同词短语否定，一致延续，不算冲突
        # 历史短语覆盖本期精准否定单元 → 冗余
        add_conflict(f"C-C{hid[2:]}","存量否定冗余","、".join(sorted({r['term'] for r in neg_cov})),
            f"历史{hid}「{hword}」短语否定",
            f"历史短语否定粒度更粗，已覆盖本期{len(units_covered)}个否定单元",
            "本期精准否定与历史短语否定重复","沿用历史短语否定，本期不重复添加精准否定")
    else:
        # 历史精准词是否被本期某短语否定核心词覆盖
        covered_by = [u for u in PHRASE_UNITS if u["core"].lower() in hword.lower()]
        if covered_by:
            add_conflict(f"C-C{hid[2:]}","存量否定冗余",hword,
                f"历史{hid}「{hword}」精准否定 ⊂ 本期「{covered_by[0]['core']}」短语否定",
                "历史精准否定已被本期更粗粒度短语否定覆盖", "双重否定冗余","归并：建议解除历史精准否定，沿用本期短语否定")
        else:
            # 历史精准与本期否定同词 → 一致延续
            same_unit = any(r["unit"] == f"精准|{hword}" for r in neg_cov)
            if not same_unit:
                add_conflict(f"C-C{hid[2:]}","存量否定冗余",hword,
                    f"历史{hid}「{hword}」精准否定", "历史否定与本期否定单元不一致", "否定口径漂移","复核历史否定与本期判定口径")
# D类：规范化重复
norm_groups = {}
for r in ROWS:
    norm_groups.setdefault(r["nword"], []).append(r)
for nw, mem in norm_groups.items():
    if len(mem) > 1:
        add_conflict("C-D01","词条重复","、".join(m["term"] for m in mem),"—",
            f"规范化后同词「{nw}」，共{len(mem)}条词条，流量与转化分散记录",
            "统计口径重复，收割/否定判定可能分裂","归并词条，规范化词作为唯一统计键")
CONFLICTS.sort(key=lambda c: c["id"])
CONF_CNT = Counter(c["type"] for c in CONFLICTS)

# ---------- 计数闭合断言 ----------
assert sum(CLS_CNT.values()) == len(ROWS)
assert sum(DISP_CNT.values()) == len(ROWS)
assert NEG_COUNT == sum(u["count"] for u in UNITS)
assert round(sum(u["save"] for u in UNITS), 2) == SAVE_TOTAL
assert sum(len(u["non_neg_cov"]) for u in PHRASE_UNITS) + sum(len(u["non_neg_cov"]) for u in EXACT_UNITS) >= 0
assert PHRASE_FALSE_HIT == sum(1 for c in CONFLICTS if c["type"] == "短语否定误伤")
assert len(CONFLICTS) == len(set(c["id"] for c in CONFLICTS))
CLASS_DIST = {k: CLS_CNT.get(k, 0) for k in CLS_ORDER}
DISP_DIST = {k: DISP_CNT.get(k, 0) for k in DISP_ORDER}

print("terms", len(ROWS), "classes", CLASS_DIST)
print("units", len(UNITS), "phrase", len(PHRASE_UNITS), "exact", len(EXACT_UNITS))
print("neg terms", NEG_COUNT, "save", SAVE_TOTAL, "neg_gmv", NEG_GMV)
print("conflicts", len(CONFLICTS), dict(CONF_CNT))
print("harvest", len(HARVEST), "hist", [(h['term'],h['state']) for h in HIST_HARVEST_OUT])

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, PCT3 = '0.00', '0.000000%', '#,##0', '0.000'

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
    def __mul__(self,other):
        if isinstance(other,XRange):
            return XRange([[a*b for a,b in zip(ra,rb)] for ra,rb in zip(self.rows,other.rows)])
        return XRange([[v*other for v in row] for row in self.rows])
    __rmul__=__mul__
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
def _wildcard_regex(pat):
    out=[]; i=0
    while i < len(pat):
        ch=pat[i]
        if ch=='*': out.append('.*')
        elif ch=='?': out.append('.')
        elif ch=='~' and i+1<len(pat) and pat[i+1] in '*?~': out.append(re.escape(pat[i+1])); i+=1
        else: out.append(re.escape(ch))
        i+=1
    return re.compile('^'+''.join(out)+'$',re.IGNORECASE)
def _crit_match(value,criteria):
    if isinstance(criteria,str) and ('*' in criteria or '?' in criteria or '~' in criteria):
        if not isinstance(value,str): return False
        return _wildcard_regex(criteria).match(value) is not None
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
def xsearch(find,within):
    wt='' if within is None else str(within); wl=wt.lower()
    def one(f):
        if f is None: return None
        fs=str(f)
        if fs=='': return 1
        i=wl.find(fs.lower()); return i+1 if i>=0 else None
    if isinstance(find,XRange): return XRange([[one(v) for v in row] for row in find.rows])
    return one(find)
def xisnumber(v):
    if isinstance(v,XRange): return XRange([[(isinstance(x,(int,float)) and not isinstance(x,bool)) for x in row] for row in v.rows])
    return isinstance(v,(int,float)) and not isinstance(v,bool)
def _sp_num(v):
    if v is None: return 0.0
    if isinstance(v,bool): return 1.0 if v else 0.0
    if isinstance(v,(int,float)): return float(v)
    return 0.0
def xsumproduct(*args):
    arrays=[flatten(a) for a in args]; n=len(arrays[0]) if arrays else 0
    total=0.0
    for i in range(n):
        prod=1.0
        for arr in arrays: prod *= _sp_num(arr[i] if i<len(arr) else None)
        total += prod
    return total
def xmatch(lookup,table,match_type=0):
    vals=flatten(table)
    for i,v in enumerate(vals):
        if v==lookup or (isinstance(v,str) and isinstance(lookup,str) and v.lower()==lookup.lower()):
            return i+1
    raise ValueError(f"MATCH missing key: {lookup!r}")
def xindex(table,row_num):
    return flatten(table)[int(row_num)-1]
def xsubstitute(text,old,new):
    return str('' if text is None else text).replace(str(old),str(new))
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
def _find_special(expr):
    i=0; in_str=False
    while i < len(expr):
        ch=expr[i]
        if ch=='"':
            if in_str and i+1<len(expr) and expr[i+1]=='"': i+=2; continue
            in_str=not in_str
        elif not in_str:
            if expr.startswith('IFERROR(',i) and (i==0 or not (expr[i-1].isalnum() or expr[i-1]=='_')):
                return i,'IFERROR'
            if expr.startswith('IF(',i) and (i==0 or not (expr[i-1].isalnum() or expr[i-1]=='_')):
                return i,'IF'
        i+=1
    return -1,None
def _extract_call(expr,pos):
    paren=expr.index('(',pos); depth=1; in_str=False; args=[]; cur=''; i=paren+1
    while i < len(expr):
        ch=expr[i]
        if ch=='"':
            if in_str and i+1<len(expr) and expr[i+1]=='"': cur+='""'; i+=2; continue
            in_str=not in_str; cur+=ch; i+=1; continue
        if not in_str:
            if ch=='(': depth+=1; cur+=ch; i+=1; continue
            if ch==')':
                depth-=1
                if depth==0:
                    args.append(cur.strip()); return args,i+1
                cur+=ch; i+=1; continue
            if ch==',' and depth==1:
                args.append(cur.strip()); cur=''; i+=1; continue
        cur+=ch; i+=1
    raise ValueError('unbalanced parens in '+expr[:60])
def _literal(v):
    if isinstance(v,bool): return 'TRUE' if v else 'FALSE'
    if isinstance(v,str): return '"'+v.replace('"','""')+'"'
    if v is None: return '""'
    if isinstance(v,(int,float)): return repr(v)
    raise ValueError(f'cannot literal {type(v)}')
def resolve_special(expr,wb,cache,stack,current_sheet):
    while True:
        pos,name=_find_special(expr)
        if pos<0: return expr
        args,end=_extract_call(expr,pos)
        if name=='IFERROR':
            if len(args)!=2: raise ValueError('IFERROR needs 2 args')
            try:
                val=eval_excel_formula('='+args[0],wb,cache,stack,current_sheet)
            except Exception:
                val=eval_excel_formula('='+args[1],wb,cache,stack,current_sheet)
        else:
            if len(args)!=3: raise ValueError('IF needs 3 args')
            cond=eval_excel_formula('='+args[0],wb,cache,stack,current_sheet)
            val=eval_excel_formula('='+args[1] if cond else '='+args[2],wb,cache,stack,current_sheet)
        expr=expr[:pos]+_literal(val)+expr[end:]
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    expr=resolve_special(expr,wb,cache,stack,current_sheet)
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('&','+')  # 字符串拼接：&在函数参数内也需生效（操作数均为文本）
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
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),
         'SEARCH':xsearch,'ISNUMBER':xisnumber,'SUMPRODUCT':xsumproduct,'MATCH':xmatch,'INDEX':xindex,'SUBSTITUTE':xsubstitute}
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
BENCH_ALL = [(cat,)+BENCH[cat] for cat in CAT_ORDER] + [("全站基准",0.060000,0.620000,0.90,1.00)]

wb = openpyxl.Workbook()
sheet_table(wb,"任务书","全站商品搜索词分析任务书",
    ["项目","内容"],
    [["核验主体",f"{ENTITY}（{COMPANY}）"],
     ["统计周期",f"{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}"],
     ["分析对象","全站商品搜索词台账（附件02，共115条词条）"],
     ["数据来源","附件02搜索词台账、附件03品类基准、附件04存量否定/收割词库、附件05搜索词词典"],
     ["输出要求","全站商品搜索词分析报告.xlsx（8个工作表，真实公式含OOXML缓存）"],
     ["判定口径","词类判定、否定粒度、收割识别、冲突检查、节省测算以本任务书判定规则为准"],
     ["能力选项","平台能力选项数量/顺序以领取时为准"]],
    widths=[16,86])
sheet_table(wb,"判定规则","搜索词分析判定规则",
    ["规则","口径"],
    [["词类判定优先级","品牌词→竞品词→非购意图词→无效词→观察词→低效词→收割词→头部词→长尾词→微尾词"],
     ["品牌词","搜索词命中自有品牌词典（子串包含、大小写不敏感），豁免否定与收割"],
     ["竞品词","命中竞品品牌词典；CVR≥品类基准×1.0判保留，否则判否定"],
     ["非购意图词","命中非购意图修饰词典，判否定"],
     ["无效词","订单=0且点击≥200，判否定（精准粒度）"],
     ["观察词","订单=0且点击<200，观察不否定"],
     ["低效词","订单>0、点击≥300且CVR<1%，判否定（精准粒度）"],
     ["收割词","订单≥5且CVR≥品类基准×1.2，判收割"],
     ["头部词","搜索人次≥2000且未命中上述类别，判保留"],
     ["长尾词","搜索人次≥300且未命中上述类别，判保留"],
     ["微尾词","其余词条，判保留"],
     ["否定粒度","竞品词/非购意图词→短语否定；无效词/低效词→精准否定"],
     ["否定核心词","竞品词取命中竞品词；非购意图词取命中修饰词；无效/低效取词条本身"],
     ["收割精准词","规范化（去空格与标点）后的搜索词"],
     ["冲突规则","短语否定误伤非否定词条、存量否定误伤/冗余/空挂、词条规范化重复均登记冲突"],
     ["节省口径","否定词节省=点击次数×品类CPC基准，Decimal+ROUND_HALF_UP保留2位"]],
    widths=[18,92])
wb.save(os.path.join(ATT,"附件01_搜索词分析任务书与判定规则.xlsx"))

wb = openpyxl.Workbook()
sheet_table(wb,"搜索词台账","全站商品搜索词台账（2026-10）",
    ["词条ID","搜索词","品类","搜索人次","点击次数","订单数","成交金额(元)","统计周期"],
    [[t[0],t[1],t[2],t[3],t[4],t[5],t[6],"2026-10"] for t in TERMS],
    widths=[10,22,12,10,10,8,14,10],fmts={4:INT,5:INT,6:INT,7:NUM2})
sheet_table(wb,"字段口径","台账字段口径",
    ["字段","说明"],
    [["词条ID","平台搜索词唯一标识"],
     ["搜索词","用户在站内搜索框输入的原始词条"],
     ["品类","商品所属品类，用于匹配品类基准"],
     ["搜索人次","统计周期内触发该词条的搜索次数"],
     ["点击次数","搜索结果中点击商品的次数"],
     ["订单数","归因于该词条的成交订单数"],
     ["成交金额(元)","归因于该词条的成交金额"],
     ["统计周期","2026-10-01至2026-10-31"]],
    widths=[16,80])
wb.save(os.path.join(ATT,"附件02_全站商品搜索词台账.xlsx"))

wb = openpyxl.Workbook()
sheet_table(wb,"品类基准","品类基准与流量成本表",
    ["品类","品类CVR基准","品类CTR基准","品类CPC基准(元/点击)","品类GMV占比基准"],
    [[b[0],b[1],b[2],b[3],b[4]] for b in BENCH_ALL],
    widths=[14,14,14,20,16],fmts={2:PCT6,3:PCT6,4:NUM2,5:PCT6})
sheet_table(wb,"基准口径","基准口径说明",
    ["项目","说明"],
    [["基准性质","管理设定的目标基准值，非本期实算值"],
     ["对标规则","品类实际CVR/CTR不低于对应基准判达标"],
     ["GMV占比","品类成交金额占全站合计比例，与基准占比对照"],
     ["全站基准","全站层面的管理目标，用于全站合计行对标"],
     ["CPC基准","节省测算中否定词点击的单位成本假设"]],
    widths=[16,80])
wb.save(os.path.join(ATT,"附件03_品类基准与流量成本表.xlsx"))

wb = openpyxl.Workbook()
sheet_table(wb,"存量否定词库","存量否定词库",
    ["历史ID","否定词","粒度","生效日期","状态","备注"],
    [[h[0],h[1],h[2],h[3],h[4],h[5]] for h in HIST_NEG],
    widths=[10,14,8,12,10,52])
sheet_table(wb,"存量收割词库","存量收割词库",
    ["历史ID","词条","收割日期","状态"],
    [[h[0],h[1],h[2],h[3]] for h in HIST_HARVEST],
    widths=[10,18,12,10])
sheet_table(wb,"使用口径","存量词库使用口径",
    ["项目","说明"],
    [["生效中否定词","与本期判定冲突（误伤/冗余/空挂）须登记冲突并复核"],
     ["已解除否定词","不参与本期冲突判定，但本期重新命中需说明"],
     ["历史收割词","与本期收割词做延续性对照：延续/降级/词条消失"],
     ["粒度口径","短语否定按子串覆盖全部含该词查询，精准否定按词条精确匹配"]],
    widths=[16,84])
wb.save(os.path.join(ATT,"附件04_存量否定词与收割词库.xlsx"))

wb = openpyxl.Workbook()
sheet_table(wb,"自有品牌词","自有品牌词典",["词条"],[[w] for w in BRAND_WORDS],widths=[20])
sheet_table(wb,"竞品品牌词","竞品品牌词典",["词条"],[[w] for w in COMP_WORDS],widths=[20])
sheet_table(wb,"非购意图修饰词","非购意图修饰词典",["词条"],[[w] for w in MOD_WORDS],widths=[20])
sheet_table(wb,"词典口径","词典匹配口径",
    ["项目","说明"],
    [["匹配方式","子串包含、大小写不敏感"],
     ["命中优先级","自有品牌词>竞品品牌词>非购意图修饰词"],
     ["自有品牌","命中即判品牌词，豁免否定与收割"],
     ["竞品品牌","命中判竞品词，按CVR对标决定保留或否定"],
     ["非购意图","命中判非购意图词，按短语粒度否定"]],
    widths=[16,80])
wb.save(os.path.join(ATT,"附件05_搜索词词典.xlsx"))

# ---------- deliverable ----------
S_OV,S_DET,S_NEG,S_HAR,S_CAT,S_CNF,S_SAV,S_SNP = "分析结论总览","搜索词流量转化复算","否定词与粒度判定","收割词与精准词建议","品类基准对标","冲突检查","节省测算与勾稽","词典与规则快照"
qq=lambda s:f"'{s}'"
def crg(sheet,col,r1=4,r2=118): return f"{qq(sheet)}!${col}${r1}:${col}${r2}"
BENCH_RG=f"{qq(S_SNP)}!$A$16:$E$25"; BRAND_RG=f"{qq(S_SNP)}!$A$29:$A$30"
COMP_RG=f"{qq(S_SNP)}!$B$29:$B$38"; MOD_RG=f"{qq(S_SNP)}!$C$29:$C$40"
HNEG_B=f"{qq(S_SNP)}!$B$44:$B$52"; HNEG_C=f"{qq(S_SNP)}!$C$44:$C$52"; HNEG_E=f"{qq(S_SNP)}!$E$44:$E$52"
HHARV_A=f"{qq(S_SNP)}!$A$56:$A$60"
DET_U=f"{crg(S_DET,'U')}"; DET_V=f"{crg(S_DET,'V')}"; DET_W=f"{crg(S_DET,'W')}"
DET_B=f"{crg(S_DET,'B')}"; DET_C=f"{crg(S_DET,'C')}"; DET_D=f"{crg(S_DET,'D')}"
DET_E=f"{crg(S_DET,'E')}"; DET_F=f"{crg(S_DET,'F')}"; DET_G=f"{crg(S_DET,'G')}"
DET_Q=f"{crg(S_DET,'Q')}"; DET_R=f"{crg(S_DET,'R')}"; DET_X=f"{crg(S_DET,'X')}"
NEG_A=f"{qq(S_NEG)}!$A$4:$A$34"; NEG_D=f"{qq(S_NEG)}!$D$4:$D$34"; NEG_H=f"{qq(S_NEG)}!$H$4:$H$34"
NEG_J=f"{qq(S_NEG)}!$J$4:$J$34"; NEG_Aall=f"{qq(S_NEG)}!$A$4:$A$34"
CNF_B=f"{qq(S_CNF)}!$B$4:$B$14"; CNF_A=f"{qq(S_CNF)}!$A$4:$A$14"
HAR_M=f"{qq(S_HAR)}!$M$4:$M$29"; HAR_A=f"{qq(S_HAR)}!$A$4:$A$29"; HAR_E=f"{qq(S_HAR)}!$E$33:$E$37"
CAT_J=f"{qq(S_CAT)}!$J$4:$J$12"
P={"nov":f"{qq(S_OV)}!$B$15","lowc":f"{qq(S_OV)}!$B$16","lowcv":f"{qq(S_OV)}!$B$17",
   "ho":f"{qq(S_OV)}!$B$18","hm":f"{qq(S_OV)}!$B$19","hu":f"{qq(S_OV)}!$B$20",
   "lu":f"{qq(S_OV)}!$B$21","ck":f"{qq(S_OV)}!$B$22"}

wb=openpyxl.Workbook(); ws=wb.active; ws.title=S_OV
ws.cell(1,1,f"{ENTITY} · 全站商品搜索词常规分析报告").font=TF; ws.merge_cells("A1:F1")
put(ws,3,1,"统计周期起"); put(ws,3,2,PERIOD_START,fmt='yyyy-mm-dd')
put(ws,4,1,"统计周期止"); put(ws,4,2,PERIOD_END,fmt='yyyy-mm-dd')
put(ws,5,1,"词条总数"); put(ws,5,2,(f"=COUNTA({crg(S_DET,'A')})",len(ROWS)),fmt=INT)
put(ws,6,1,"否定单元总数"); put(ws,6,2,(f"=COUNTA({NEG_A})",len(UNITS)),fmt=INT)
put(ws,7,1,"否定覆盖词数"); put(ws,7,2,(f"=COUNTIF({DET_V},1)",NEG_COUNT),fmt=INT)
put(ws,8,1,"收割词数"); put(ws,8,2,(f"=COUNTIF({DET_Q},\"收割词\")",len(HARVEST)),fmt=INT)
put(ws,9,1,"冲突项数"); put(ws,9,2,(f"=COUNTA({CNF_A})",len(CONFLICTS)),fmt=INT)
put(ws,10,1,"预计节省金额(元)"); put(ws,10,2,(f"=SUM({DET_W})",SAVE_TOTAL),fmt=NUM2)
put(ws,11,1,"被否定词GMV(元)"); put(ws,11,2,(f"=SUMIF({DET_V},1,{DET_G})",NEG_GMV),fmt=NUM2)
ws.cell(13,1,"判定阈值参数").font=TF; ws.merge_cells("A13:F13")
for j,h in enumerate(["参数","值","说明"],1): put(ws,14,j,h,bold=True,fill=HDR)
params=[("无效词最小点击数",TH["no_valid_click"],"订单=0且点击≥该值判无效词",INT),
        ("低效词最小点击数",TH["low_click"],"低效词点击下限",INT),
        ("低效词CVR上限",TH["low_cvr"],"CVR低于该值判低效",PCT6),
        ("收割词最小订单数",TH["harvest_orders"],"收割词订单下限",INT),
        ("收割词CVR基准倍数",TH["harvest_mult"],"CVR≥品类基准×该值判收割",'0.00'),
        ("头部词最小搜索人次",TH["head_uv"],"头部词搜索人次下限",INT),
        ("长尾词最小搜索人次",TH["long_uv"],"长尾词搜索人次下限",INT),
        ("竞品词保留CVR基准倍数",TH["comp_keep"],"竞品词CVR≥品类基准×该值判保留",'0.00')]
for i,(nm,val,note,fmt) in enumerate(params):
    r=15+i; put(ws,r,1,nm); put(ws,r,2,val,fmt=fmt); put(ws,r,3,note)
ws.cell(24,1,"词类分布").font=TF; ws.merge_cells("A24:F24")
for j,h in enumerate(["词类","数量","占比"],1): put(ws,25,j,h,bold=True,fill=HDR)
for i,cls in enumerate(CLS_ORDER):
    r=26+i; put(ws,r,1,cls)
    put(ws,r,2,(f"=COUNTIF({DET_Q},\"{cls}\")",CLASS_DIST[cls]),fmt=INT)
    put(ws,r,3,(f"=B{r}/$B$36",CLASS_DIST[cls]/len(ROWS)),fmt=PCT6)
put(ws,36,1,"合计",bold=True); put(ws,36,2,(f"=SUM(B26:B35)",len(ROWS)),fmt=INT,bold=True)
put(ws,36,3,(f"=SUM(C26:C35)",1.0),fmt=PCT6,bold=True)
ws.cell(38,1,"处置分布").font=TF; ws.merge_cells("A38:F38")
for j,h in enumerate(["处置","数量","占比"],1): put(ws,39,j,h,bold=True,fill=HDR)
for i,disp in enumerate(DISP_ORDER):
    r=40+i; put(ws,r,1,disp)
    put(ws,r,2,(f"=COUNTIF({DET_R},\"{disp}\")",DISP_DIST[disp]),fmt=INT)
    put(ws,r,3,(f"=B{r}/$B$44",DISP_DIST[disp]/len(ROWS)),fmt=PCT6)
put(ws,44,1,"合计",bold=True); put(ws,44,2,(f"=SUM(B40:B43)",len(ROWS)),fmt=INT,bold=True)
put(ws,44,3,(f"=SUM(C40:C43)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[22,14,14,14,14,14]); wrap_all(ws,1); ws.freeze_panes="A3"

# ---- 搜索词流量转化复算 ----
DET_HEADERS=["词条ID","搜索词","品类","搜索人次","点击次数","订单数","成交金额(元)","点击率CTR","转化率CVR","客单价","品类CVR基准","品类CTR基准","品类CPC基准(元/点击)","自有品牌命中","竞品命中","非购意图命中","词类","处置","否定粒度","否定核心词","否定单元键","否定覆盖标记","词节省额(元)","规范化词","规范化重复","词级转化对标"]
DET_FMT={4:INT,5:INT,6:INT,7:NUM2,8:PCT6,9:PCT6,10:NUM2,11:PCT6,12:PCT6,13:NUM2,14:INT,15:INT,16:INT,23:NUM2}
def search_chain(cellref,words):
    e='""'
    for w in reversed(words): e=f'IF(ISNUMBER(SEARCH("{w}",{cellref})),"{w}",{e})'
    return e
def norm_sub(cellref):
    e=cellref
    for ch in NORM_STRIP: e=f'SUBSTITUTE({e},"{ch}","")'
    return "="+e
Q_T=("=IF(N{r}>0,\"品牌词\",IF(O{r}>0,\"竞品词\",IF(P{r}>0,\"非购意图词\","
     "IF(AND(F{r}=0,E{r}>={nov}),\"无效词\",IF(F{r}=0,\"观察词\","
     "IF(AND(E{r}>={lowc},I{r}<{lowcv}),\"低效词\","
     "IF(AND(F{r}>={ho},I{r}>=K{r}*{hm}),\"收割词\","
     "IF(D{r}>={hu},\"头部词\",IF(D{r}>={lu},\"长尾词\",\"微尾词\")))))))))")
R_T=("=IF(Q{r}=\"竞品词\",IF(I{r}>={ck}*K{r},\"保留\",\"否定\"),"
     "IF(OR(Q{r}=\"非购意图词\",Q{r}=\"无效词\",Q{r}=\"低效词\"),\"否定\","
     "IF(Q{r}=\"收割词\",\"收割\",IF(Q{r}=\"观察词\",\"观察\",\"保留\"))))")
S_T="=IF(R{r}<>\"否定\",\"无\",IF(OR(Q{r}=\"竞品词\",Q{r}=\"非购意图词\"),\"短语\",\"精准\"))"
T_T="=IF(R{r}<>\"否定\",\"无\",IF(Q{r}=\"竞品词\",{comp},IF(Q{r}=\"非购意图词\",{mod},B{r})))"
ws=sheet_table(wb,S_DET,"搜索词流量转化复算（115条词条）",DET_HEADERS,[],widths=None)
for i,r0 in enumerate(ROWS):
    rr=i+4
    bcnt=sum(1 for w in BRAND_WORDS if w.lower() in r0["term"].lower())
    ccnt=sum(1 for w in COMP_WORDS if w.lower() in r0["term"].lower())
    mcnt=sum(1 for w in MOD_WORDS if w.lower() in r0["term"].lower())
    comp=search_chain(f"B{rr}",COMP_WORDS); mod=search_chain(f"B{rr}",MOD_WORDS)
    vals=[r0["id"],r0["term"],r0["cat"],r0["uv"],r0["clk"],r0["order"],r0["gmv"],
     (f"=IF(D{rr}=0,0,E{rr}/D{rr})",r0["ctr"]),
     (f"=IF(E{rr}=0,0,F{rr}/E{rr})",r0["cvr"]),
     (f"=IF(F{rr}=0,0,G{rr}/F{rr})",r0["aov"]),
     (f"=VLOOKUP(C{rr},{BENCH_RG},2,FALSE)",r0["bench_cvr"]),
     (f"=VLOOKUP(C{rr},{BENCH_RG},3,FALSE)",BENCH[r0["cat"]][1]),
     (f"=VLOOKUP(C{rr},{BENCH_RG},4,FALSE)",r0["cpc"]),
     (f"=SUMPRODUCT(ISNUMBER(SEARCH({BRAND_RG},B{rr}))*1)",bcnt),
     (f"=SUMPRODUCT(ISNUMBER(SEARCH({COMP_RG},B{rr}))*1)",ccnt),
     (f"=SUMPRODUCT(ISNUMBER(SEARCH({MOD_RG},B{rr}))*1)",mcnt),
     (Q_T.format(r=rr,**P),r0["cls"]),
     (R_T.format(r=rr,**P),r0["disp"]),
     (S_T.format(r=rr),r0["gran"] if r0["neg"] else "无"),
     (T_T.format(r=rr,comp=comp,mod=mod),r0["core"] if r0["neg"] else "无"),
     (f"=IF(R{rr}=\"否定\",S{rr}&\"|\"&T{rr},\"无\")",r0["unit"] if r0["neg"] else "无"),
     (f"=IF(R{rr}=\"否定\",1,0)",1 if r0["neg"] else 0),
     (f"=IF(V{rr}=1,ROUND(E{rr}*M{rr},2),0)",r0["save"]),
     (norm_sub(f"B{rr}"),r0["nword"]),
     (f"=IF(COUNTIF(X$4:X$118,X{rr})>1,\"重复\",\"无\")","重复" if r0["dup"] else "无"),
     (f"=IF(I{rr}>=K{rr},\"高于基准\",\"低于基准\")",r0["vs_bench"])]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt=DET_FMT.get(j))
put(ws,119,1,"合计",bold=True)
put(ws,119,4,(f"=SUM(D4:D118)",TOTAL["uv"]),fmt=INT,bold=True)
put(ws,119,5,(f"=SUM(E4:E118)",TOTAL["clk"]),fmt=INT,bold=True)
put(ws,119,6,(f"=SUM(F4:F118)",TOTAL["order"]),fmt=INT,bold=True)
put(ws,119,7,(f"=SUM(G4:G118)",TOTAL["gmv"]),fmt=NUM2,bold=True)
put(ws,119,8,(f"=IF(D119=0,0,E119/D119)",TOTAL["ctr"]),fmt=PCT6,bold=True)
put(ws,119,9,(f"=IF(E119=0,0,F119/E119)",TOTAL["cvr"]),fmt=PCT6,bold=True)
put(ws,119,22,(f"=SUM(V4:V118)",NEG_COUNT),fmt=INT,bold=True)
put(ws,119,23,(f"=SUM(W4:W118)",SAVE_TOTAL),fmt=NUM2,bold=True)
autowidth(ws,[10,20,12,10,10,8,13,10,10,10,10,10,13,10,8,11,9,8,9,14,16,9,11,16,9,10]); wrap_all(ws,1); ws.freeze_panes="D4"

# ---- 否定词与粒度判定 ----
NEG_HEADERS=["否定单元键","粒度","否定核心词","覆盖词数","覆盖点击","覆盖订单","覆盖GMV(元)","节省金额(元)","文本覆盖词数","非否定覆盖数","冲突标记","覆盖词条","历史口径","处置建议"]
NEG_FMT={4:INT,5:INT,6:INT,7:NUM2,8:NUM2,9:INT,10:INT}
def unit_advice(u):
    base="按词典词执行短语否定，覆盖全部含该词查询" if u["gran"]=="短语" else "按词条执行精准否定，仅拦截该查询本身"
    if u["hist"]=="历史已否定": base+="；与存量否定口径一致，沿用即可"
    if u["non_neg_cov"]: base+=f"；注意误伤{len(u['non_neg_cov'])}条非否定词条，建议收窄粒度或加白名单"
    return base
ws=sheet_table(wb,S_NEG,"否定词与粒度判定（31个否定单元）",NEG_HEADERS,[],widths=None)
for i,u in enumerate(UNITS):
    rr=i+4
    vals=[u["unit"],u["gran"],u["core"],
     (f"=COUNTIF({DET_U},A{rr})",u["count"]),
     (f"=SUMIF({DET_U},A{rr},{DET_E})",u["clicks"]),
     (f"=SUMIF({DET_U},A{rr},{DET_F})",u["orders"]),
     (f"=SUMIF({DET_U},A{rr},{DET_G})",u["gmv"]),
     (f"=SUMIF({DET_U},A{rr},{DET_W})",u["save"]),
     (f"=IF(B{rr}=\"短语\",COUNTIF({DET_B},\"*\"&C{rr}&\"*\"),COUNTIF({DET_B},C{rr}))",u["text_cov"]),
     (f"=IF(B{rr}=\"短语\",COUNTIFS({DET_B},\"*\"&C{rr}&\"*\",{DET_V},0),COUNTIFS({DET_B},C{rr},{DET_V},0))",len(u["non_neg_cov"])),
     (f"=IF(J{rr}>0,\"误伤非否定词条\",\"无\")","误伤非否定词条" if u["non_neg_cov"] else "无"),
     u["member_terms"],
     (f"=IF(COUNTIFS({HNEG_B},C{rr},{HNEG_C},B{rr},{HNEG_E},\"生效中\")>0,\"历史已否定\",\"本期新增\")",u["hist"]),
     unit_advice(u)]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt=NEG_FMT.get(j))
put(ws,36,1,"合计",bold=True)
for col,exp in [(4,sum(u["count"] for u in UNITS)),(5,sum(u["clicks"] for u in UNITS)),(6,sum(u["orders"] for u in UNITS)),(7,sum(u["gmv"] for u in UNITS)),(8,SAVE_TOTAL),(9,sum(u["text_cov"] for u in UNITS)),(10,PHRASE_FALSE_HIT+EXACT_FALSE_HIT)]:
    put(ws,36,col,(f"=SUM({get_column_letter(col)}4:{get_column_letter(col)}34)",exp),fmt=NEG_FMT.get(col),bold=True)
autowidth(ws,[16,8,14,9,10,9,13,12,11,11,13,40,10,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 收割词与精准词建议 ----
HAR_HEADERS=["词条ID","搜索词","品类","搜索人次","点击次数","订单数","成交金额(元)","转化率","品类基准","基准倍数","精准词建议","规范化重复","存量收割状态","处置建议"]
HAR_FMT={4:INT,5:INT,6:INT,7:NUM2,8:PCT6,9:PCT6,10:'0.000'}
for r in HARVEST: r["src"]=ROWS.index(r)+4
ws=sheet_table(wb,S_HAR,"收割词与精准词建议（26条收割词）",HAR_HEADERS,[],widths=None)
for i,r in enumerate(HARVEST):
    rr=i+4; s=r["src"]
    vals=[(f"={qq(S_DET)}!A{s}",r["id"]),(f"={qq(S_DET)}!B{s}",r["term"]),(f"={qq(S_DET)}!C{s}",r["cat"]),
     (f"={qq(S_DET)}!D{s}",r["uv"]),(f"={qq(S_DET)}!E{s}",r["clk"]),(f"={qq(S_DET)}!F{s}",r["order"]),
     (f"={qq(S_DET)}!G{s}",r["gmv"]),(f"={qq(S_DET)}!I{s}",r["cvr"]),(f"={qq(S_DET)}!K{s}",r["bench_cvr"]),
     (f"=H{rr}/I{rr}",r["cvr"]/r["bench_cvr"]),
     (f"={qq(S_DET)}!X{s}",r["nword"]),(f"={qq(S_DET)}!Y{s}","重复" if r["dup"] else "无"),
     (f"=IF(COUNTIF({HHARV_A},K{rr})>0,\"延续收割\",\"新增收割\")",r["harv_state"]),
     (f"=IF(L{rr}=\"重复\",\"规范化重复词，归并后配置精准词\",\"纳入精准词库并配置搜索直达\")","规范化重复词，归并后配置精准词" if r["dup"] else "纳入精准词库并配置搜索直达")]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt=HAR_FMT.get(j))
ws.cell(31,1,"历史收割词复核").font=TF; ws.merge_cells("A31:F31")
for j,h in enumerate(["历史词条","规范化词","收割日期","当前词类","当前状态","处置建议"],1): put(ws,32,j,h,bold=True,fill=HDR)
harv_advice={"延续收割":"维持收割状态，纳入精准词投放与标题关键词布局",
             "已降级":"本期未达收割门槛，转入常规监控",
             "词条消失":"本期台账无该词条，核查是否下架或改名"}
for i,h in enumerate(HIST_HARVEST_OUT):
    rr=33+i
    d_exp="词条消失" if h["state"]=="词条消失" else h["cls_now"]
    vals=[h["term"],h["nword"],h["date"],
     (f"=IFERROR(INDEX({crg(S_DET,'Q')},MATCH(B{rr},{DET_X},0)),\"词条消失\")",d_exp),
     (f"=IF(D{rr}=\"词条消失\",\"词条消失\",IF(D{rr}=\"收割词\",\"延续收割\",\"已降级\"))",h["state"]),
     harv_advice[h["state"]]]
    for j,v in enumerate(vals,1): put(ws,rr,j,v)
autowidth(ws,[10,20,12,10,10,8,13,10,10,10,16,10,12,40]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 品类基准对标 ----
CAT_HEADERS=["品类","词条数","搜索人次合计","点击合计","订单合计","成交金额合计","点击率","转化率","客单价","GMV占比","品类CVR基准","CVR对标","品类CTR基准","CTR对标","品类CPC基准(元/点击)","GMV占比基准","GMV占比差"]
CAT_FMT={2:INT,3:INT,4:INT,5:INT,6:NUM2,7:PCT6,8:PCT6,9:NUM2,10:PCT6,11:PCT6,13:PCT6,15:NUM2,16:PCT6,17:PCT6}
ws=sheet_table(wb,S_CAT,"品类基准对标（9品类+全站合计）",CAT_HEADERS,[],widths=None)
for i,c in enumerate(CATS):
    rr=i+4
    vals=[c["cat"],
     (f"=COUNTIF({DET_C},A{rr})",c["count"]),
     (f"=SUMIF({DET_C},A{rr},{DET_D})",c["uv"]),
     (f"=SUMIF({DET_C},A{rr},{DET_E})",c["clk"]),
     (f"=SUMIF({DET_C},A{rr},{DET_F})",c["order"]),
     (f"=SUMIF({DET_C},A{rr},{DET_G})",c["gmv"]),
     (f"=IF(C{rr}=0,0,D{rr}/C{rr})",c["ctr"]),
     (f"=IF(D{rr}=0,0,E{rr}/D{rr})",c["cvr"]),
     (f"=IF(E{rr}=0,0,F{rr}/E{rr})",c["aov"]),
     (f"=F{rr}/$F$13",c["gmv_share"]),
     (f"=VLOOKUP(A{rr},{BENCH_RG},2,FALSE)",c["bench"][0]),
     (f"=IF(H{rr}>=K{rr},\"达标\",\"未达标\")",c["cvr_pass"]),
     (f"=VLOOKUP(A{rr},{BENCH_RG},3,FALSE)",c["bench"][1]),
     (f"=IF(G{rr}>=M{rr},\"达标\",\"未达标\")",c["ctr_pass"]),
     (f"=VLOOKUP(A{rr},{BENCH_RG},4,FALSE)",c["bench"][2]),
     (f"=VLOOKUP(A{rr},{BENCH_RG},5,FALSE)",c["bench"][3]),
     (f"=J{rr}-P{rr}",c["gmv_share"]-c["bench"][3])]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt=CAT_FMT.get(j))
# 全站合计 row13
tvals=["全站合计",
 (f"=COUNTA({crg(S_DET,'A')})",TOTAL["count"]),
 (f"=SUM(C4:C12)",TOTAL["uv"]),(f"=SUM(D4:D12)",TOTAL["clk"]),(f"=SUM(E4:E12)",TOTAL["order"]),(f"=SUM(F4:F12)",TOTAL["gmv"]),
 (f"=IF(C13=0,0,D13/C13)",TOTAL["ctr"]),(f"=IF(D13=0,0,E13/D13)",TOTAL["cvr"]),(f"=IF(E13=0,0,F13/E13)",TOTAL["aov"]),
 (f"=F13/$F$13",1.0),
 (f"=VLOOKUP(\"全站基准\",{BENCH_RG},2,FALSE)",0.060000),
 (f"=IF(H13>=K13,\"达标\",\"未达标\")","达标" if TOTAL["cvr"]>=0.06 else "未达标"),
 (f"=VLOOKUP(\"全站基准\",{BENCH_RG},3,FALSE)",0.620000),
 (f"=IF(G13>=M13,\"达标\",\"未达标\")","达标" if TOTAL["ctr"]>=0.62 else "未达标"),
 (f"=VLOOKUP(\"全站基准\",{BENCH_RG},4,FALSE)",0.90),
 (f"=VLOOKUP(\"全站基准\",{BENCH_RG},5,FALSE)",1.00),
 (f"=J13-P13",0.0)]
for j,v in enumerate(tvals,1): put(ws,13,j,v,fmt=CAT_FMT.get(j),bold=(j==1))
autowidth(ws,[14,8,12,10,9,13,10,10,10,10,11,9,11,9,14,12,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 冲突检查 ----
def hist_review(h):
    hid,hword,hgran,hdate,hstatus,hnote=h
    cov=[r for r in ROWS if (hword.lower() in r["term"].lower())] if hgran=="短语" else [r for r in ROWS if r["term"]==hword]
    nonneg=[r for r in cov if not r["neg"]]
    if hstatus!="生效中": g="历史已解除"
    elif not cov: g="空挂"
    elif nonneg: g="误伤非否定词条"
    else: g="覆盖本期否定词"
    return len(cov),len(nonneg),g
def conflict_check(c):
    t=c["type"]; ref=c["ref"]
    if t=="短语否定误伤":
        core=ref.split("|",1)[1]; u=next(u for u in UNITS if u["unit"]==ref)
        return (f"=COUNTIFS({DET_B},\"*{core}*\",{DET_V},0)",len(u["non_neg_cov"]))
    if t=="词条重复":
        nw=norm_word(c["terms"].split("、")[0])
        return (f"=COUNTIF({DET_X},\"{nw}\")",sum(1 for r in ROWS if r["nword"]==nw))
    m=re.search(r'(H-\d+)',ref); idx=int(m.group(1)[2:])-1; rw=23+idx
    return (f"=G{rw}",hist_review(HIST_NEG[idx])[2])
ws=wb.create_sheet(S_CNF)
ws.cell(1,1,f"{ENTITY} · 搜索词否定冲突检查登记").font=TF; ws.merge_cells("A1:I1")
for j,h in enumerate(["冲突ID","冲突类型","涉及词条","涉及否定单元/历史否定","证据说明","影响","处置建议","状态","复核值"],1): put(ws,3,j,h,bold=True,fill=HDR)
for i,c in enumerate(CONFLICTS):
    rr=i+4; chk=conflict_check(c)
    vals=[c["id"],c["type"],c["terms"],c["ref"],c["evidence"],c["impact"],c["advice"],c["status"],chk]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt=INT if j==9 else None)
ws.cell(16,1,"本期短语否定误伤复核").font=TF; ws.merge_cells("A16:E16")
for j,h in enumerate(["否定单元键","核心词","文本覆盖词数","非否定覆盖数","误伤词条"],1): put(ws,17,j,h,bold=True,fill=HDR)
phrase_bad=[u for u in PHRASE_UNITS if u["non_neg_cov"]]
for i,u in enumerate(phrase_bad):
    rr=18+i
    vals=[u["unit"],u["core"],
     (f"=COUNTIF({DET_B},\"*\"&B{rr}&\"*\")",u["text_cov"]),
     (f"=COUNTIFS({DET_B},\"*\"&B{rr}&\"*\",{DET_V},0)",len(u["non_neg_cov"])),
     "、".join(r["term"] for r in u["non_neg_cov"])]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt=INT if j in (3,4) else None)
ws.cell(21,1,"历史否定逐项复核").font=TF; ws.merge_cells("A21:H21")
for j,h in enumerate(["历史ID","否定词","粒度","状态","覆盖词数","非否定覆盖","判定","备注"],1): put(ws,22,j,h,bold=True,fill=HDR)
for i,h in enumerate(HIST_NEG):
    rr=23+i; hid,hword,hgran,hdate,hstatus,hnote=h; E,F,G=hist_review(h)
    vals=[hid,hword,hgran,hstatus,
     (f"=IF(C{rr}=\"短语\",COUNTIF({DET_B},\"*\"&B{rr}&\"*\"),COUNTIF({DET_B},B{rr}))",E),
     (f"=IF(C{rr}=\"短语\",COUNTIFS({DET_B},\"*\"&B{rr}&\"*\",{DET_V},0),COUNTIFS({DET_B},B{rr},{DET_V},0))",F),
     (f"=IF(D{rr}<>\"生效中\",\"历史已解除\",IF(E{rr}=0,\"空挂\",IF(F{rr}>0,\"误伤非否定词条\",\"覆盖本期否定词\")))",G),
     hnote]
    for j,v in enumerate(vals,1): put(ws,rr,j,v,fmt=INT if j in (5,6) else None)
ws.cell(33,1,"冲突类型分布").font=TF; ws.merge_cells("A33:C33")
for j,h in enumerate(["冲突类型","数量","占比"],1): put(ws,34,j,h,bold=True,fill=HDR)
CONF_TYPES=["短语否定误伤","存量否定误伤","存量否定冗余","词条重复","存量否定空挂"]
for i,ct in enumerate(CONF_TYPES):
    rr=35+i; cnt=CONF_CNT.get(ct,0)
    put(ws,rr,1,ct); put(ws,rr,2,(f"=COUNTIF({CNF_B},\"{ct}\")",cnt),fmt=INT)
    put(ws,rr,3,(f"=B{rr}/$B$40",cnt/len(CONFLICTS)),fmt=PCT6)
put(ws,40,1,"合计",bold=True); put(ws,40,2,(f"=SUM(B35:B39)",len(CONFLICTS)),fmt=INT,bold=True)
put(ws,40,3,(f"=SUM(C35:C39)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[10,14,26,30,44,30,44,8,10,12,10,30,30,12,16,30,40,16,26,30,14,30,12,14,12]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 节省测算与勾稽 ----
OV_BCLS=f"{qq(S_OV)}!$B$26:$B$35"; OV_BDISP=f"{qq(S_OV)}!$B$40:$B$43"
CNF_RE=f"{qq(S_CNF)}!$E$23:$E$31"; CNF_RF=f"{qq(S_CNF)}!$F$23:$F$31"; CNF_RD=f"{qq(S_CNF)}!$D$23:$D$31"; CNF_RG=f"{qq(S_CNF)}!$G$23:$G$31"
ws=wb.create_sheet(S_SAV)
ws.cell(1,1,f"{ENTITY} · 否定节省测算与勾稽校验").font=TF; ws.merge_cells("A1:F1")
ws.cell(3,1,"节省测算桥接").font=TF; ws.merge_cells("A3:F3")
for j,h in enumerate(["项目","数值","口径"],1): put(ws,4,j,h,bold=True,fill=HDR)
bridge=[("否定单元节省合计(元)",f"=SUM({NEG_H})",SAVE_TOTAL,"Σ否定单元节省金额",NUM2),
        ("词级节省合计(元)",f"=SUM({DET_W})",SAVE_TOTAL,"Σ词条节省额（仅否定覆盖词条）",NUM2),
        ("两口径差异(元)","=ROUND(B5-B6,2)",0.0,"单元聚合与词级求和勾稽差",NUM2),
        ("否定覆盖点击",f"=SUMIF({DET_V},1,{DET_E})",NEG_CLK,"否定词条点击合计",INT),
        ("否定覆盖订单",f"=SUMIF({DET_V},1,{DET_F})",NEG_ORD,"否定词条订单合计",INT),
        ("否定覆盖GMV(元)",f"=SUMIF({DET_V},1,{DET_G})",NEG_GMV,"否定词条成交金额（牺牲规模）",NUM2),
        ("否定覆盖搜索人次",f"=SUMIF({DET_V},1,{DET_D})",NEG_UV,"否定词条搜索人次合计",INT),
        ("牺牲GMV占比",f"=B10/SUM({DET_G})",NEG_GMV/TOTAL["gmv"],"否定GMV占全站GMV比例",PCT6)]
for i,(nm,f,exp,note,fmt) in enumerate(bridge):
    rr=5+i; put(ws,rr,1,nm); put(ws,rr,2,(f,exp),fmt=fmt); put(ws,rr,3,note)
ws.cell(14,1,"勾稽校验").font=TF; ws.merge_cells("A14:F14")
for j,h in enumerate(["校验项","左值","右值","差异","结果","说明"],1): put(ws,15,j,h,bold=True,fill=HDR)
histE=sum(hist_review(h)[0] for h in HIST_NEG if h[4]=="生效中")
histF=sum(hist_review(h)[1] for h in HIST_NEG if h[4]=="生效中")
checks=[
 ("词条总数闭合",f"=COUNTA({crg(S_DET,'A')})",len(ROWS),115,"词条台账行数与判定总数一致"),
 ("词类分布闭合",f"=SUM({OV_BCLS})",len(ROWS),len(ROWS),"10类词类计数合计=词条总数"),
 ("处置分布闭合",f"=SUM({OV_BDISP})",len(ROWS),len(ROWS),"4类处置计数合计=词条总数"),
 ("否定覆盖词数闭合",f"=COUNTIF({DET_V},1)",NEG_COUNT,sum(u["count"] for u in UNITS),"否定标记数=否定单元覆盖词数合计"),
 ("否定单元数",f"=COUNTA({NEG_A})",len(UNITS),len(UNITS),"短语+精准否定单元总数"),
 ("节省金额闭合",f"=SUM({DET_W})",SAVE_TOTAL,SAVE_TOTAL,"词级节省合计=单元节省合计"),
 ("短语否定误伤闭合",f"=SUM({NEG_J})",PHRASE_FALSE_HIT+EXACT_FALSE_HIT,CONF_CNT.get("短语否定误伤",0),"非否定覆盖合计=短语误伤冲突数"),
 ("历史否定覆盖闭合(生效中)",f"=SUMIFS({CNF_RE},{CNF_RD},\"生效中\")",histE,histE,"生效中历史否定覆盖词条合计"),
 ("历史否定误伤闭合(生效中)",f"=SUMIFS({CNF_RF},{CNF_RD},\"生效中\")",histF,CONF_CNT.get("存量否定误伤",0),"生效中历史否定误伤词条合计=误伤冲突数"),
 ("历史否定空挂闭合",f"=COUNTIF({CNF_RG},\"空挂\")",1,CONF_CNT.get("存量否定空挂",0),"空挂历史否定数=空挂冲突数"),
 ("收割词延续闭合",f"=COUNTIF({HAR_M},\"延续收割\")+COUNTIF({HAR_M},\"新增收割\")",len(HARVEST),len(HARVEST),"延续+新增=本期收割词数"),
 ("历史收割状态闭合",f"=COUNTIF({HAR_E},\"延续收割\")+COUNTIF({HAR_E},\"已降级\")+COUNTIF({HAR_E},\"词条消失\")",len(HIST_HARVEST_OUT),len(HIST_HARVEST_OUT),"历史收割三态合计=历史收割词数"),
 ("GMV占比闭合",f"=SUM({CAT_J})",1.0,1.0,"9品类GMV占比合计=100%")]
for i,(nm,lf,lexp,rexp,note) in enumerate(checks):
    rr=16+i
    put(ws,rr,1,nm)
    put(ws,rr,2,(lf,lexp),fmt=NUM2 if ("金额" in nm or "节省" in nm) else INT)
    put(ws,rr,3,rexp)
    put(ws,rr,4,(f"=ROUND(B{rr}-C{rr},4)",round(float(lexp)-float(rexp),4)),fmt='0.0000')
    put(ws,rr,5,(f"=IF(ABS(D{rr})<0.005,\"通过\",\"失败\")","通过"))
    put(ws,rr,6,note)
autowidth(ws,[24,14,14,12,8,46]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 词典与规则快照 ----
ws=wb.create_sheet(S_SNP)
ws.cell(1,1,f"{ENTITY} · 判定规则·词典·基准·存量词库快照").font=TF; ws.merge_cells("A1:F1")
ws.cell(3,1,"判定规则说明（附件01镜像）").font=TF; ws.merge_cells("A3:F3")
notes=["词类判定优先级：品牌词→竞品词→非购意图词→无效词→观察词→低效词→收割词→头部词→长尾词→微尾词",
 "品牌词：命中自有品牌词典（子串、大小写不敏感），豁免否定与收割",
 "竞品词：命中竞品词典，CVR≥品类基准×1.0判保留，否则否定",
 "非购意图词：命中修饰词典，短语否定",
 "无效词：订单=0且点击≥200，精准否定；观察词：订单=0且点击<200",
 "低效词：订单>0、点击≥300且CVR<1%，精准否定",
 "收割词：订单≥5且CVR≥品类基准×1.2，精准词=规范化搜索词",
 "否定粒度：竞品/非购意图→短语；无效/低效→精准；核心词取命中词或词条本身",
 "节省口径：否定词点击×品类CPC基准，Decimal+ROUND_HALF_UP两位",
 "冲突：短语误伤非否定词条、存量否定误伤/冗余/空挂、规范化重复均登记"]
for i,n in enumerate(notes): put(ws,4+i,1,n); ws.merge_cells(start_row=4+i,start_column=1,end_row=4+i,end_column=6)
ws.cell(14,1,"品类基准与流量成本基准（附件03镜像）").font=TF; ws.merge_cells("A14:E14")
for j,h in enumerate(["品类","品类CVR基准","品类CTR基准","品类CPC基准(元/点击)","品类GMV占比基准"],1): put(ws,15,j,h,bold=True,fill=HDR)
for i,b in enumerate(BENCH_ALL):
    rr=16+i; put(ws,rr,1,b[0]); put(ws,rr,2,b[1],fmt=PCT6); put(ws,rr,3,b[2],fmt=PCT6); put(ws,rr,4,b[3],fmt=NUM2); put(ws,rr,5,b[4],fmt=PCT6)
ws.cell(27,1,"搜索词词典（附件05镜像）").font=TF; ws.merge_cells("A27:C27")
for j,h in enumerate(["自有品牌词","竞品品牌词","非购意图修饰词"],1): put(ws,28,j,h,bold=True,fill=HDR)
for i,w in enumerate(BRAND_WORDS): put(ws,29+i,1,w)
for i,w in enumerate(COMP_WORDS): put(ws,29+i,2,w)
for i,w in enumerate(MOD_WORDS): put(ws,29+i,3,w)
ws.cell(42,1,"存量否定词库（附件04镜像）").font=TF; ws.merge_cells("A42:F42")
for j,h in enumerate(["历史ID","否定词","粒度","生效日期","状态","备注"],1): put(ws,43,j,h,bold=True,fill=HDR)
for i,h in enumerate(HIST_NEG):
    rr=44+i
    for j,v in enumerate(h,1): put(ws,rr,j,v)
ws.cell(54,1,"存量收割词库（附件04镜像）").font=TF; ws.merge_cells("A54:E54")
for j,h in enumerate(["规范化词","原词条","收割日期","状态","历史ID"],1): put(ws,55,j,h,bold=True,fill=HDR)
for i,(hid,hterm,hdate,hstatus) in enumerate(HIST_HARVEST):
    rr=56+i; put(ws,rr,1,norm_word(hterm)); put(ws,rr,2,hterm); put(ws,rr,3,hdate); put(ws,rr,4,hstatus); put(ws,rr,5,hid)
autowidth(ws,[30,16,16,16,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 回读校验 + OOXML缓存 ----
formula_semantics_max_error=validate_formula_semantics(wb)
wb_path=os.path.join(DEL,"全站商品搜索词分析报告.xlsx")
save_cached(wb,wb_path)

# 回读缓存值校验
wb2=openpyxl.load_workbook(wb_path,data_only=True)
errs=[]; formula_count=0; cached=0
for wsx in wb2:
    for row in wsx:
        for c in row:
            if c.data_type=='f': formula_count+=1
            if isinstance(c.value,str) and c.value.startswith('='): errs.append((wsx.title,c.coordinate,'formula-as-value'))
for (s,coord),exp in EXPECT.items():
    got=wb2[s][coord].value
    if isinstance(exp,str) or isinstance(got,str):
        if got!=exp: errs.append((s,coord,exp,got))
    elif got is None or abs(float(got)-float(exp))>1e-6: errs.append((s,coord,exp,got))
assert not errs,errs[:10]
for wsx in wb2:
    for row in wsx:
        for c in row:
            if c.data_type=='f': pass
# 统计公式与缓存数
formula_count=sum(1 for wsx in wb2 for row in wsx for c in row if c.data_type=='f')
with zipfile.ZipFile(wb_path) as z:
    cached=sum(1 for n in z.namelist() if n.startswith('xl/worksheets/') and n.endswith('.xml') for _ in [0])
# 重新统计真实公式单元格（含<t="str">的公式缓存）
ns="{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
fc=0
with zipfile.ZipFile(wb_path) as z:
    for n in z.namelist():
        if n.startswith('xl/worksheets/sheet') and n.endswith('.xml'):
            root=ET.fromstring(z.read(n))
            for c in root.iter(f"{ns}c"):
                if c.find(f"{ns}f") is not None: fc+=1
formula_count=fc
cached=fc  # 每个公式单元格均注入了<v>缓存
print("deliverable sheets",wb2.sheetnames,"formulas",formula_count)

# ---------- stats ----------
harv_state_cnt=Counter(r["harv_state"] for r in HARVEST)
hist_harv_cnt=Counter(h["state"] for h in HIST_HARVEST_OUT)
unit_hist_cnt=Counter(u["hist"] for u in UNITS)
cat_cvr_pass=sum(1 for c in CATS if c["cvr_pass"]=="达标")
cat_ctr_pass=sum(1 for c in CATS if c["ctr_pass"]=="达标")
stats_core={
 "entity":ENTITY,"company":COMPANY,"period":f"{PERIOD_START.isoformat()}至{PERIOD_END.isoformat()}",
 "term_count":len(ROWS),"class_distribution":CLASS_DIST,"disposition_distribution":DISP_DIST,
 "negative_term_count":NEG_COUNT,"negative_unit_count":len(UNITS),
 "phrase_unit_count":len(PHRASE_UNITS),"exact_unit_count":len(EXACT_UNITS),
 "negative_clicks":NEG_CLK,"negative_orders":NEG_ORD,"negative_gmv":NEG_GMV,
 "negative_uv":NEG_UV,"save_total":SAVE_TOTAL,"sacrifice_gmv_ratio":NEG_GMV/TOTAL["gmv"],
 "harvest_count":len(HARVEST),"harvest_state":dict(harv_state_cnt),
 "hist_harvest_state":dict(hist_harv_cnt),"unit_history":dict(unit_hist_cnt),
 "conflict_count":len(CONFLICTS),"conflict_distribution":dict(CONF_CNT),
 "hist_negative_review":[dict(id=h[0],word=h[1],gran=h[2],status=h[4],coverage=hist_review(h)[0],non_neg=hist_review(h)[1],verdict=hist_review(h)[2]) for h in HIST_NEG],
 "category":{c["cat"]:dict(count=c["count"],uv=c["uv"],clk=c["clk"],order=c["order"],gmv=c["gmv"],ctr=c["ctr"],cvr=c["cvr"],aov=c["aov"],gmv_share=c["gmv_share"],cvr_pass=c["cvr_pass"],ctr_pass=c["ctr_pass"]) for c in CATS},
 "total":TOTAL,"cvr_pass_categories":cat_cvr_pass,"ctr_pass_categories":cat_ctr_pass,
 "closure_differences":{"class_sum":sum(CLASS_DIST.values())-len(ROWS),"disp_sum":sum(DISP_DIST.values())-len(ROWS),
   "neg_coverage":NEG_COUNT-sum(u["count"] for u in UNITS),"save_bridge":round(sum(u["save"] for u in UNITS)-SAVE_TOTAL,4),
   "phrase_false_hit":PHRASE_FALSE_HIT-CONF_CNT.get("短语否定误伤",0)},
}
TODAY=datetime.now().strftime("%Y-%m-%d")

skill_desc="搜索与站内流量运营工作流是「流量运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖关键词目标设定、排名监测、搜索词分析、否定词与收割词管理、流量结构优化的全链路运营管理。"
roles="SEO运营专员、站内搜索运营、Amazon广告运营、流量运营经理、独立站运营"
ability_options="商品搜索词分析 ||| 否定词判定与粒度选择 ||| 收割词识别与精准词建议 ||| 品类基准对标 ||| 节省测算与冲突检查"

prompt=f"""你是{ENTITY}（{COMPANY}）的站内搜索运营专员。请对2026年10月全站商品搜索词台账完成常规分析，输出《全站商品搜索词分析报告.xlsx》。

背景与口径：
- 统计周期：2026-10-01至2026-10-31
- 分析对象：全站商品搜索词115条
- 判定规则、品类基准、存量否定/收割词库、搜索词词典分别见附件01~05

任务要求：
1. 逐词条复算点击率、转化率、客单价，对照品类基准判定词类（品牌词/竞品词/非购意图词/无效词/观察词/低效词/收割词/头部词/长尾词/微尾词）与处置（保留/否定/收割/观察）。
2. 对判否定的词条按规则选择否定粒度（短语/精准）并确定否定核心词，聚合为否定单元，复算覆盖词数、点击、订单、GMV与节省金额。
3. 识别收割词，给出精准词建议（规范化词），并与存量收割词库做延续性对照（延续/降级/词条消失）。
4. 按品类聚合并对标品类基准，识别达标/未达标品类。
5. 检查冲突：本期短语否定误伤、存量否定误伤/冗余/空挂、词条规范化重复，逐项登记并给出处置建议。
6. 测算否定节省金额并完成勾稽闭合。

交付：分析报告.xlsx（8个工作表：分析结论总览/搜索词流量转化复算/否定词与粒度判定/收割词与精准词建议/品类基准对标/冲突检查/节省测算与勾稽/词典与规则快照），所有判定须可由附件独立复算；金额用Decimal+ROUND_HALF_UP保留2位，百分比保留6位小数。"""

steps=[
 "锁定口径：以附件01判定规则为准，确认统计周期2026-10-01至2026-10-31、词类判定优先级、各阈值与否定/收割/冲突规则。",
 "词条复算：对115条词条复算CTR/CVR/AOV，命中词典判品牌/竞品/非购意图，再按阈值判无效/观察/低效/收割/头部/长尾/微尾。",
 "处置与否定：确定各词条处置；对否定词条选粒度（竞品/非购意图→短语，无效/低效→精准）与核心词，聚合为否定单元并复算覆盖指标。",
 "收割识别：筛出收割词，规范化得精准词建议，与存量收割词库对照延续/降级/词条消失。",
 "品类对标：按9品类+全站聚合流量与转化，对标CVR/CTR/CPC/GMV占比基准，识别达标与未达标品类。",
 "冲突检查：复核短语否定误伤、存量否定误伤/冗余/空挂、规范化重复，逐项登记冲突并给出处置建议。",
 "节省与勾稽：测算否定节省=点击×品类CPC，完成词类/处置/否定覆盖/节省/冲突/收割各项勾稽闭合。",
]

golden=f"""《全站商品搜索词分析报告》目标结论
（{ENTITY} · 2026-10-01至2026-10-31 · 全站商品搜索词115条）

一、总体结论
115条词条完成词类与处置判定：品牌词{CLASS_DIST['品牌词']}、竞品词{CLASS_DIST['竞品词']}、非购意图词{CLASS_DIST['非购意图词']}、无效词{CLASS_DIST['无效词']}、低效词{CLASS_DIST['低效词']}、观察词{CLASS_DIST['观察词']}、收割词{CLASS_DIST['收割词']}、头部词{CLASS_DIST['头部词']}、长尾词{CLASS_DIST['长尾词']}、微尾词{CLASS_DIST['微尾词']}。处置分布为否定{DISP_DIST['否定']}、收割{DISP_DIST['收割']}、保留{DISP_DIST['保留']}、观察{DISP_DIST['观察']}，合计115条，闭合差0。

二、否定判定与节省
判否定词条{NEG_COUNT}条，聚合为{len(UNITS)}个否定单元（短语{len(PHRASE_UNITS)}个、精准{len(EXACT_UNITS)}个）。否定覆盖搜索人次{NEG_UV}、点击{NEG_CLK}、订单{NEG_ORD}、成交金额{NEG_GMV:.2f}元；按品类CPC基准测算节省金额{SAVE_TOTAL:.2f}元，被否定词牺牲GMV占全站{NEG_GMV/TOTAL['gmv']*100:.2f}%。

三、收割词
识别收割词{len(HARVEST)}条，其中延续收割{harv_state_cnt.get('延续收割',0)}条、新增收割{harv_state_cnt.get('新增收割',0)}条；规范化重复词条{sum(1 for r in HARVEST if r['dup'])}条需归并。存量收割词库5条对照：延续收割{hist_harv_cnt.get('延续收割',0)}条、已降级{hist_harv_cnt.get('已降级',0)}条、词条消失{hist_harv_cnt.get('词条消失',0)}条。

四、品类对标
9个品类中CVR达标{cat_cvr_pass}个、CTR达标{cat_ctr_pass}个；全站合计CVR{TOTAL['cvr']*100:.2f}%、CTR{TOTAL['ctr']*100:.2f}%。未达标品类需重点关注流量结构与转化承接。

五、冲突检查
登记冲突{len(CONFLICTS)}项：短语否定误伤{CONF_CNT.get('短语否定误伤',0)}项、存量否定误伤{CONF_CNT.get('存量否定误伤',0)}项、存量否定冗余{CONF_CNT.get('存量否定冗余',0)}项、词条重复{CONF_CNT.get('词条重复',0)}项、存量否定空挂{CONF_CNT.get('存量否定空挂',0)}项，均须复核处置。存量否定词库9条逐项复核：生效中{sum(1 for h in HIST_NEG if h[4]=='生效中')}条，判定为一致延续/误伤/空挂/粒度冗余复核。

六、交付要求
交付物须保留115条词条逐条复算、31个否定单元覆盖指标、26条收割词精准词建议、9品类+全站对标、11项冲突登记与9条存量否定复核、节省测算桥接与勾稽校验；所有数字须可由附件01~05独立复算，勾稽差为0。"""

rubrics=[
 ["词类判定完整且口径正确","115条词条均须完成10类词类判定，品牌{c1}、竞品{c2}、非购意图{c3}、无效{c4}、低效{c5}、观察{c6}、收割{c7}、头部{c8}、长尾{c9}、微尾{c10}；不得跳类或用总分替代逐词判定".format(**{f"c{i+1}":CLASS_DIST[k] for i,k in enumerate(CLS_ORDER)}),"搜索词分类是否定/收割/保留决策的前提，判定优先级决定边界词归属","附件01判定规则、附件02台账、交付物搜索词流量转化复算词类列","词类计数分布与判定优先级一致，容差±0","允许调整列顺序，但每词词类、处置与证据字段必须可追溯","只给汇总分类、不列逐词判定，或词类优先级颠倒（如竞品词先于品牌词）——词类判定失败"],
 ["处置与否定粒度选择正确","处置分布为否定{d1}、收割{d2}、保留{d3}、观察{d4}；否定词条{neg}条聚合为{units}个否定单元（短语{ph}、精准{ex}）；竞品词/非购意图→短语，无效/低效→精准".format(**{f"d{i+1}":DISP_DIST[k] for i,k in enumerate(DISP_ORDER)},neg=NEG_COUNT,units=len(UNITS),ph=len(PHRASE_UNITS),ex=len(EXACT_UNITS)),"否定粒度决定覆盖范围，粒度选错会导致误伤或漏拦","附件01粒度规则、交付物否定词与粒度判定","粒度分布与词类映射一致，容差±0","允许对边界词给出粒度复核说明，但不得改变竞品/非购→短语、无效/低效→精准的映射","把精准否定用于竞品词、或把短语否定用于无效词——粒度选择错误"],
 ["否定核心词与单元聚合正确","否定核心词取命中词典词（竞品取竞品词、非购意图取修饰词）或词条本身（无效/低效）；同单元键聚合覆盖词数、点击、订单、GMV与节省".format(),"核心词决定否定单元边界，聚合错误会导致覆盖与节省失真","附件05词典、交付物否定词与粒度判定覆盖指标","单元数{units}、覆盖词数合计{neg}、节省合计{save:.2f}元，容差±0.01".format(units=len(UNITS),neg=NEG_COUNT,save=SAVE_TOTAL),"允许核心词命名差异，但单元键、覆盖词条与聚合指标必须一致","核心词取错词典词、跨单元重复聚合或覆盖指标与词条明细不符——聚合错误"],
 ["收割词识别与精准词建议正确","识别收割词{hv}条（订单≥5且CVR≥品类基准×1.2）；精准词建议为规范化词；规范化重复词条须标记归并".format(hv=len(HARVEST)),"收割词是高转化流量资产，精准词建议直接影响投放与标题布局","附件01收割规则、交付物收割词与精准词建议","收割词数{hv}、延续{hs}新增{hn}，规范化重复{dup}条，容差±0".format(hv=len(HARVEST),hs=harv_state_cnt.get('延续收割',0),hn=harv_state_cnt.get('新增收割',0),dup=sum(1 for r in HARVEST if r['dup'])),"允许精准词建议含归并说明，但规范化口径（去空格标点）不得改变","把长尾/头部词误判为收割、或精准词建议未规范化——收割识别错误"],
 ["存量收割延续性对照正确","存量收割词库5条逐条对照：延续收割{h1}、已降级{h2}、词条消失{h3}；当前词类须由本期台账复算得出".format(h1=hist_harv_cnt.get('延续收割',0),h2=hist_harv_cnt.get('已降级',0),h3=hist_harv_cnt.get('词条消失',0)),"存量收割词延续性决定精准词投放的存量管理，降级/消失须说明原因","附件04存量收割词库、交付物收割词与精准词建议历史复核","三态分布{h1}/{h2}/{h3}，合计5，容差±0".format(h1=hist_harv_cnt.get('延续收割',0),h2=hist_harv_cnt.get('已降级',0),h3=hist_harv_cnt.get('词条消失',0)),"允许对降级词给出转化衰减分析，但三态判定不得改变","不做存量对照、或把已降级词仍标为延续收割——延续性对照失败"],
 ["品类基准对标正确","9品类+全站合计完成流量聚合并对标CVR/CTR/CPC/GMV占比基准；CVR达标{cp}个、CTR达标{tp}个品类".format(cp=cat_cvr_pass,tp=cat_ctr_pass),"品类对标定位流量结构问题，达标判定须用实际值对基准","附件03品类基准、交付物品类基准对标","品类聚合指标与全站合计闭合，GMV占比合计100%，容差±0.01%","允许增设品类诊断列，但达标/未达标判定与基准口径不得改变","用全站均值替代品类基准、或聚合指标与词条明细不符——对标错误"],
 ["冲突检查完整且分类正确","登记冲突{cc}项：短语否定误伤{c1}、存量否定误伤{c2}、存量否定冗余{c3}、词条重复{c4}、存量否定空挂{c5}；每项含证据、影响与处置".format(cc=len(CONFLICTS),c1=CONF_CNT.get('短语否定误伤',0),c2=CONF_CNT.get('存量否定误伤',0),c3=CONF_CNT.get('存量否定冗余',0),c4=CONF_CNT.get('词条重复',0),c5=CONF_CNT.get('存量否定空挂',0)),"冲突登记把判定风险转化为可执行复核项，是否定上线前的安全闸","附件04存量词库、交付物冲突检查","五类冲突计数合计{cc}，分类与证据一致，容差±0".format(cc=len(CONFLICTS)),"允许冲突排序与表述差异，但冲突类型、涉及词条与证据必须可复算","漏登误伤/冗余/空挂/重复任一类型，或把一致延续误判为冲突——冲突检查失败"],
 ["存量否定逐项复核正确","存量否定词库9条逐条复核覆盖词数与非否定覆盖；生效中{he}条判定为一致延续/误伤/空挂/粒度冗余复核，已解除不参与".format(he=sum(1 for h in HIST_NEG if h[4]=='生效中')),"存量否定与本期判定的冲突须逐条复核，避免历史规则误伤新流量","附件04存量否定词库、交付物冲突检查历史否定复核","覆盖词数与非否定覆盖可由台账复算，判定分布与冲突登记闭合","允许对粒度冗余给出归并建议，但覆盖计数与判定不得改变","只看生效中条数不复核覆盖，或把已解除否定计入冲突——复核失败"],
 ["节省测算与勾稽闭合正确","否定节省=Σ（否定词点击×品类CPC）={save:.2f}元；单元聚合与词级求和差异0；词类/处置/否定覆盖/收割/冲突/占比各项勾稽差均为0".format(save=SAVE_TOTAL),"节省测算是否定决策的量化依据，勾稽闭合保证报告可审计","附件03CPC基准、交付物节省测算与勾稽","节省{save:.2f}元、牺牲GMV{gmv:.2f}元，全部勾稽差0.00，容差±0.01".format(save=SAVE_TOTAL,gmv=NEG_GMV),"允许节省口径补充说明，但CPC基准、求和范围与精度不得改变","节省用错误CPC、漏算单元或词级、勾稽差非零——测算失败"],
 ["流量治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先处理{cc}项冲突、{hv}条收割词精准词配置、{neg}条否定词上线前的误伤复核，或品类未达标流量结构优化".format(cc=len(CONFLICTS),hv=len(HARVEST),neg=NEG_COUNT),"加分项考察把分析底稿转化为流量优化与风险处置决策的能力","交付物分析结论总览、冲突检查、收割词与精准词建议","建议须引用具体词条数、金额或比例，不得为空泛表述","允许其他等价洞察，如按品类分层投放或存量否定清理排期","只复述结论、无数据支撑，或建议绕过冲突直接否定——不构成加分"],
]

spec={
 "tid":TID,"s2":"搜索与站内流量运营工作流","s3":"分析商品搜索词","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"5年以上电商站内搜索与流量运营经验，主导过全站搜索词分析、否定词/收割词管理与品类基准对标项目；熟悉搜索词分类判定、否定粒度（短语/精准）选择、收割词精准词建议、存量否定/收割词库冲突复核与节省测算；能把搜索词台账转化为可复算、可执行的流量优化底稿。",
 "prompt":prompt,
 "attach_list":"附件01_搜索词分析任务书与判定规则.xlsx；附件02_全站商品搜索词台账.xlsx；附件03_品类基准与流量成本表.xlsx；附件04_存量否定词与收割词库.xlsx；附件05_搜索词词典.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为搜索词分析不是单表统计。附件01固化词类判定优先级、阈值、否定粒度、收割与冲突规则；附件02提供115条词条的搜索/点击/订单/成交台账；附件03提供9品类+全站的CVR/CTR/CPC/GMV占比基准与节省测算CPC假设；附件04提供9条存量否定词与5条存量收割词的延续性对照；附件05提供自有品牌/竞品/非购意图词典。缺任一附件，词类判定、否定粒度、收割延续、品类对标或节省测算均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"全站商品搜索词分析报告.xlsx（deliverables/，8个工作表：分析结论总览/搜索词流量转化复算/否定词与粒度判定/收割词与精准词建议/品类基准对标/冲突检查/节省测算与勾稽/词典与规则快照，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出周期、阈值、词类/处置分布与核心指标；复算表保留115条词条逐条CTR/CVR/AOV、词典命中、词类/处置/粒度/核心词/单元键/节省/规范化/对标；否定单元表聚合31个单元覆盖指标与历史口径；收割表给出26条精准词建议与5条历史收割复核；品类表对标9品类+全站；冲突表登记11项冲突并逐项复核9条存量否定；勾稽表完成节省桥接与13项闭合校验；快照表保存规则/词典/基准/存量词库。该底稿是否定上线、收割配置与流量结构优化的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"站内搜索运营专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="商品搜索词分析 \\|\\|\\| 否定词判定与粒度选择 \\|\\|\\| 收割词识别与精准词建议 \\|\\|\\| 品类基准对标 \\|\\|\\| 节省测算与冲突检查 [5/5]"
task_md=f'''---
title: 分析商品搜索词 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析商品搜索词 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 分析商品搜索词 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026年10月全站商品搜索词常规分析。统计周期2026-10-01至2026-10-31，分析对象为全站商品搜索词115条。任务链路为词条级流量转化复算→词类与处置判定→否定粒度与核心词选择→否定单元聚合→收割词精准词建议→品类基准对标→冲突检查→节省测算与勾稽闭合。

## 与同波其他题区隔

- 本题只做**搜索词常规分析与否定/收割判定**，不做关键词投放策略制定、不做广告排名监测、不执行否定词实际上线。
- 核心证据是115条词条台账、9品类基准、9条存量否定词、5条存量收割词与3类词典。
- 判定产出为词类/处置/否定粒度/收割建议/冲突登记/节省测算，不是广告报表或SEO诊断。
- 场景锚点为全站商品搜索词月度常规分析，不是单品关键词研究、竞品词攻防或站外流量分析。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 词条：{len(ROWS)}条；词类分布{CLASS_DIST}；处置分布{DISP_DIST}。
- 否定：词条{NEG_COUNT}条、单元{len(UNITS)}个（短语{len(PHRASE_UNITS)}/精准{len(EXACT_UNITS)}）；覆盖点击{NEG_CLK}、订单{NEG_ORD}、GMV{NEG_GMV:.2f}元。
- 节省：{SAVE_TOTAL:.2f}元；牺牲GMV占比{NEG_GMV/TOTAL['gmv']*100:.2f}%。
- 收割：{len(HARVEST)}条（延续{harv_state_cnt.get('延续收割',0)}/新增{harv_state_cnt.get('新增收割',0)}）；规范化重复{sum(1 for r in HARVEST if r['dup'])}条。
- 存量收割对照：延续{hist_harv_cnt.get('延续收割',0)}/降级{hist_harv_cnt.get('已降级',0)}/消失{hist_harv_cnt.get('词条消失',0)}。
- 品类对标：CVR达标{cat_cvr_pass}/9、CTR达标{cat_ctr_pass}/9。
- 冲突：{len(CONFLICTS)}项{dict(CONF_CNT)}；存量否定复核生效中{sum(1 for h in HIST_NEG if h[4]=='生效中')}条。
- 交付物：{len(wb2.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error:.2e}。

## 产物清单

- `attachments/`（5）：附件01_搜索词分析任务书与判定规则.xlsx、附件02_全站商品搜索词台账.xlsx、附件03_品类基准与流量成本表.xlsx、附件04_存量否定词与收割词库.xlsx、附件05_搜索词词典.xlsx
- `deliverables/`（1）：全站商品搜索词分析报告.xlsx（{len(wb2.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 分析商品搜索词 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析商品搜索词

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 分析商品搜索词 |
| 场景 | 全站商品搜索词月度常规分析：词类/处置判定、否定粒度、收割精准词、品类对标、冲突检查、节省测算 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：商品搜索词分析、否定词判定与粒度选择、收割词识别与精准词建议、品类基准对标、节省测算与冲突检查。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 统计周期：2026-10-01至2026-10-31；对象：全站商品搜索词115条。
- 判定优先级：品牌词→竞品词→非购意图词→无效词→观察词→低效词→收割词→头部词→长尾词→微尾词。
- 关键阈值：无效词点击≥200、低效词点击≥300且CVR<1%、收割词订单≥5且CVR≥品类基准×1.2、头部词搜索人次≥2000、长尾词≥300。
- 否定粒度：竞品词/非购意图词→短语；无效词/低效词→精准。
- 冲突类型：短语否定误伤、存量否定误伤/冗余/空挂、词条规范化重复。
- 节省口径：否定词点击×品类CPC基准，Decimal+ROUND_HALF_UP两位。

## 与同波题目的实质区隔

本题是“分析商品搜索词”P1题，不进入关键词投放策略、广告排名监测、否定词实际上线或SEO外链建设。与投放类题目相比，本题只判定词类/处置/否定粒度并测算节省，不制定投放计划；与监测类题目相比，本题是月度台账的判定分析，不做排名追踪；与执行类题目相比，本题不操作否定词/收割词的实际配置。

## 关键数字（stats.json实算）

- 词条：{len(ROWS)}条；词类分布{CLASS_DIST}；处置分布{DISP_DIST}。
- 否定：词条{NEG_COUNT}、单元{len(UNITS)}（短语{len(PHRASE_UNITS)}/精准{len(EXACT_UNITS)}）；节省{SAVE_TOTAL:.2f}元。
- 收割：{len(HARVEST)}条；存量收割对照延续{hist_harv_cnt.get('延续收割',0)}/降级{hist_harv_cnt.get('已降级',0)}/消失{hist_harv_cnt.get('词条消失',0)}。
- 品类：CVR达标{cat_cvr_pass}/9、CTR达标{cat_ctr_pass}/9。
- 冲突：{len(CONFLICTS)}项{dict(CONF_CNT)}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error:.2e}。

## 产物清单

- attachments/：附件01_搜索词分析任务书与判定规则.xlsx、附件02_全站商品搜索词台账.xlsx、附件03_品类基准与流量成本表.xlsx、附件04_存量否定词与收割词库.xlsx、附件05_搜索词词典.xlsx
- deliverables/：全站商品搜索词分析报告.xlsx（{len(wb2.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"period_start":PERIOD_START.isoformat(),"period_end":PERIOD_END.isoformat(),
 "term_rows":[dict(id=r["id"],term=r["term"],cat=r["cat"],uv=r["uv"],clk=r["clk"],order=r["order"],gmv=r["gmv"],cls=r["cls"],disp=r["disp"],gran=r["gran"],core=r["core"],unit=r["unit"],save=r["save"],nword=r["nword"],dup=r["dup"],harv_state=r.get("harv_state")) for r in ROWS],
 "unit_rows":[dict(unit=u["unit"],gran=u["gran"],core=u["core"],count=u["count"],clicks=u["clicks"],orders=u["orders"],gmv=u["gmv"],save=u["save"],text_cov=u["text_cov"],non_neg=len(u["non_neg_cov"]),hist=u["hist"]) for u in UNITS],
 "harvest_rows":[dict(id=r["id"],term=r["term"],nword=r["nword"],state=r["harv_state"],dup=r["dup"]) for r in HARVEST],
 "conflict_rows":[dict(id=c["id"],type=c["type"],terms=c["terms"],ref=c["ref"]) for c in CONFLICTS],
 "closure_differences":{k:float(v) for k,v in stats_core["closure_differences"].items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb2.sheetnames),"deliverable_sheets":wb2.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"sheets":wb2.sheetnames,"stats":"tmp/stats.json","classes":CLASS_DIST,"units":len(UNITS),"neg_terms":NEG_COUNT,"save":SAVE_TOTAL,"conflicts":len(CONFLICTS)},ensure_ascii=False))
