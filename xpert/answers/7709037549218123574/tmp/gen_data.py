#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037549218123574 分析商品搜索词-变体B：广告搜索词报告专项分析。

场景：棉朵BloomBaby Amazon US 站 Sponsored Products 2026-08 搜索词报告。
链路：结构化解析 → 词类别多级判定（词典优先级链）→ CTR/CPC/CVR/ACOS 重算 →
分类处置 + 否定词层级管理 → 新增关键词候选识别与去重 → 统计闭合。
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

TID = "7709037549218123574"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
SITE, AD_TYPE, CCY = "Amazon US", "Sponsored Products", "USD"
RSTART, REND = date(2026, 8, 1), date(2026, 8, 31)
REVIEW_DUE = date(2026, 9, 5)
ACOS_LIMIT = Decimal("0.25")      # 高效词/候选 ACOS 上限 25%
NEG_ACOS = Decimal("0.40")        # 高ACOS否定线 40%
NEG_SPEND = Decimal("10.00")      # 高ACOS否定最低花费
ZERO_CLICK_MIN = 20               # 零转化否定最低点击
CAND_CLICK_MIN = 10               # 候选最低点击
CAND_SPEND_MIN = Decimal("5.00")  # 候选最低花费
CAND_ORDER_MIN = 2                # 候选最低订单
BRAND_ACOS = Decimal("0.45")      # 品牌词优化出价线 45%
COMP_ACOS = Decimal("0.30")       # 竞品截流 ACOS 上限 30%
COMP_CLICK_MIN = 15               # 竞品低效否定最低点击
EXACT_CVR = Decimal("0.12")       # 建议exact匹配的订单/点击线 12%
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"

# ============ 词典（判定优先级：无效 > 品牌 > 竞品 > 品类 > 未命中兜底） ============
# 列：词典词, 词典组, 大类, 子类, 商品族, 处置倾向, 否定层级建议, 否定匹配建议, 备注
DICT = [
 # ---- 无效词典（优先级最高：求助/价格/二手意图一律否定） ----
 ("repair","无效词","无效词","求助信息词","—","否定","广告活动级","phrase","售后维修咨询非购买意图"),
 ("manual","无效词","无效词","求助信息词","—","否定","广告活动级","phrase","说明书查询非购买意图"),
 ("warranty","无效词","无效词","求助信息词","—","否定","广告活动级","phrase","保修咨询非购买意图"),
 ("recall","无效词","无效词","求助信息词","—","否定","广告活动级","phrase","召回信息查询"),
 ("how to","无效词","无效词","求助信息词","—","否定","广告活动级","phrase","教程类信息需求"),
 ("wholesale","无效词","无效词","价格导向词","—","否定","广告活动级","phrase","批发采购非零售"),
 ("cheap","无效词","无效词","价格导向词","—","否定","广告活动级","phrase","低价导向流量"),
 ("used","无效词","无效词","非目标市场词","—","否定","广告活动级","phrase","二手/翻新需求"),
 ("refurbished","无效词","无效词","非目标市场词","—","否定","广告活动级","phrase","翻新机需求"),
 # ---- 自有品牌词典 ----
 ("bloom baby","自有品牌词","自有品牌词","品牌词","自有品牌","保留投放","—","—","品牌核心词根"),
 ("bloombaby","自有品牌词","自有品牌词","品牌词","自有品牌","保留投放","—","—","品牌连写变体"),
 ("棉朵","自有品牌词","自有品牌词","品牌词","自有品牌","保留投放","—","—","中文品牌名"),
 # ---- 竞品词典 ----
 ("similac","竞品词","竞品词","头部竞品词","竞品品牌","效率达标保留否则否定","—","—","雅培婴配粉品牌"),
 ("enfamil","竞品词","竞品词","头部竞品词","竞品品牌","效率达标保留否则否定","—","—","美赞臣婴配粉品牌"),
 ("gerber","竞品词","竞品词","头部竞品词","竞品品牌","效率达标保留否则否定","—","—","嘉宝食品品牌"),
 ("earth's best","竞品词","竞品词","头部竞品词","竞品品牌","效率达标保留否则否定","—","—","Earth's Best有机食品"),
 ("dr. brown","竞品词","竞品词","头部竞品词","竞品品牌","效率达标保留否则否定","—","—","Dr. Brown's奶瓶品牌"),
 ("philips avent","竞品词","竞品词","头部竞品词","竞品品牌","效率达标保留否则否定","—","—","飞利浦新安怡喂养品牌"),
 ("tommee tippee","竞品词","竞品词","头部竞品词","竞品品牌","效率达标保留否则否定","—","—","汤米 tippee喂养品牌"),
 ("huggies","竞品词","竞品词","头部竞品词","竞品品牌","效率达标保留否则否定","—","—","好奇纸尿裤品牌"),
 ("pampers","竞品词","竞品词","头部竞品词","竞品品牌","效率达标保留否则否定","—","—","帮宝适纸尿裤品牌"),
 ("munchkin","竞品词","竞品词","利基竞品词","竞品品牌","效率达标保留否则否定","—","—","munchkin喂养配件品牌"),
 ("nuby","竞品词","竞品词","利基竞品词","竞品品牌","效率达标保留否则否定","—","—","nuby喂养品牌"),
 ("mamaearth","竞品词","竞品词","利基竞品词","竞品品牌","效率达标保留否则否定","—","—","mamaearth洗护品牌"),
 ("up & up","竞品词","竞品词","利基竞品词","竞品品牌","效率达标保留否则否定","—","—","Target自有品牌"),
 ("kirkland","竞品词","竞品词","利基竞品词","竞品品牌","效率达标保留否则否定","—","—","Costco自有品牌"),
 ("lego","竞品词","竞品词","利基竞品词","竞品品牌","效率达标保留否则否定","—","—","乐高积木品牌"),
 # ---- 品类词典（顺序敏感：具体/长词在前，覆盖词根在后；非目标配件先于目标词根） ----
 # 辅食机族（先于 baby food 非目标）
 ("baby food maker","品类词","品类词","目标品类词","辅食机族","按效率判定","—","—","辅食料理机搜索"),
 ("food maker","品类词","品类词","目标品类词","辅食机族","按效率判定","—","—","食品加工机"),
 ("puree maker","品类词","品类词","目标品类词","辅食机族","按效率判定","—","—","辅食料理机别称"),
 # 非目标品类（棉朵不经营类目）
 ("baby food","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","辅食食品本身非棉朵品类"),
 ("baby formula","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","婴配粉棉朵不经营"),
 ("formula","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","配方奶粉泛词"),
 ("baby monitor","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","婴儿监视器棉朵不经营"),
 ("baby bathtub","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","婴儿浴盆棉朵不经营"),
 ("high chair","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","餐椅棉朵不经营"),
 ("baby swing","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","婴儿摇椅棉朵不经营"),
 ("pacifier","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","奶嘴棉朵不经营"),
 ("teether","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","牙胶棉朵不经营"),
 ("toddler bike","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","儿童自行车棉朵不经营"),
 ("diaper bag","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","尿布包配件棉朵不经营"),
 ("car seat cover","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","座椅套配件棉朵不经营"),
 ("changing table","品类词","品类词","非目标品类词","非目标品类","否定","广告活动级","phrase","护理台家具棉朵不经营"),
 # 水具族（kettle 先于 formula，防 formula kettle 误判）
 ("baby kettle","品类词","品类词","目标品类词","水具族","按效率判定","—","—","恒温水壶搜索"),
 ("water kettle","品类词","品类词","目标品类词","水具族","按效率判定","—","—","水壶搜索"),
 ("kettle","品类词","品类词","目标品类词","水具族","按效率判定","—","—","水壶泛词"),
 # 护臀膏族（先于 diaper 词根）
 ("diaper cream","品类词","品类词","目标品类词","护臀膏族","按效率判定","—","—","护臀霜搜索"),
 ("diaper rash","品类词","品类词","目标品类词","护臀膏族","按效率判定","—","—","红屁股护理"),
 # 奶瓶族
 ("baby bottle","品类词","品类词","目标品类词","奶瓶族","按效率判定","—","—","奶瓶核心词"),
 ("infant bottle","品类词","品类词","目标品类词","奶瓶族","按效率判定","—","—","奶瓶婴儿变体"),
 ("anti colic","品类词","品类词","目标品类词","奶瓶族","按效率判定","—","—","防胀气属性词"),
 # 婴儿车族
 ("stroller","品类词","品类词","目标品类词","婴儿车族","按效率判定","—","—","婴儿车泛词"),
 ("pram","品类词","品类词","目标品类词","婴儿车族","按效率判定","—","—","英式婴儿车"),
 # 安全座椅族
 ("car seat","品类词","品类词","目标品类词","安全座椅族","按效率判定","—","—","安全座椅泛词"),
 # 提篮族
 ("bassinet","品类词","品类词","目标品类词","提篮族","按效率判定","—","—","新生儿提篮"),
 # 纸尿裤族
 ("diaper","品类词","品类词","目标品类词","纸尿裤族","按效率判定","—","—","纸尿裤泛词"),
 ("pull ups","品类词","品类词","目标品类词","纸尿裤族","按效率判定","—","—","拉拉裤"),
 ("pullups","品类词","品类词","目标品类词","纸尿裤族","按效率判定","—","—","拉拉裤连写"),
 # 湿巾族
 ("baby wipes","品类词","品类词","目标品类词","湿巾族","按效率判定","—","—","婴儿湿巾"),
 ("infant wipes","品类词","品类词","目标品类词","湿巾族","按效率判定","—","—","湿巾婴儿变体"),
 ("hypoallergenic wipes","品类词","品类词","目标品类词","湿巾族","按效率判定","—","—","低敏湿巾"),
 # 吸管杯族
 ("sippy cup","品类词","品类词","目标品类词","吸管杯族","按效率判定","—","—","吸管杯泛词"),
 ("trainer cup","品类词","品类词","目标品类词","吸管杯族","按效率判定","—","—","学饮杯别称"),
 ("straw cup","品类词","品类词","目标品类词","吸管杯族","按效率判定","—","—","吸管杯变体"),
 ("toddler cup","品类词","品类词","目标品类词","吸管杯族","按效率判定","—","—","幼儿水杯"),
 ("spill proof cup","品类词","品类词","目标品类词","吸管杯族","按效率判定","—","—","防漏杯"),
 # 床品家纺族
 ("crib bedding","品类词","品类词","目标品类词","床品族","按效率判定","—","—","婴儿床品"),
 ("crib sheet","品类词","品类词","目标品类词","床品族","按效率判定","—","—","婴儿床单"),
 ("baby bedding","品类词","品类词","目标品类词","床品族","按效率判定","—","—","婴儿床品泛词"),
 ("sheet set","品类词","品类词","目标品类词","床品族","按效率判定","—","—","床品套装"),
 # 护脊床垫族
 ("crib mattress","品类词","品类词","目标品类词","护脊床垫族","按效率判定","—","—","婴儿床垫"),
 ("baby mattress","品类词","品类词","目标品类词","护脊床垫族","按效率判定","—","—","床垫泛词"),
 # 隔尿垫族
 ("changing pad","品类词","品类词","目标品类词","隔尿垫族","按效率判定","—","—","隔尿垫/床笠"),
 ("crib protector","品类词","品类词","目标品类词","隔尿垫族","按效率判定","—","—","防水床笠"),
 # 洗护族
 ("baby shampoo","品类词","品类词","目标品类词","洗护族","按效率判定","—","—","婴儿洗发"),
 ("baby wash","品类词","品类词","目标品类词","洗护族","按效率判定","—","—","婴儿沐浴"),
 ("baby lotion","品类词","品类词","目标品类词","洗护族","按效率判定","—","—","婴儿乳液"),
 ("baby oil","品类词","品类词","目标品类词","洗护族","按效率判定","—","—","婴儿油"),
 ("baby powder","品类词","品类词","目标品类词","洗护族","按效率判定","—","—","婴儿爽身粉"),
 ("tear free","品类词","品类词","目标品类词","洗护族","按效率判定","—","—","不刺激洗护"),
 # 护臀膏族（zinc oxide 等属性根）
 ("zinc oxide","品类词","品类词","目标品类词","护臀膏族","按效率判定","—","—","氧化锌护臀膏"),
 ("rash cream","品类词","品类词","目标品类词","护臀膏族","按效率判定","—","—","红屁股膏"),
 ("butt cream","品类词","品类词","目标品类词","护臀膏族","按效率判定","—","—","护臀膏别称"),
 # 玩具族
 ("baby blocks","品类词","品类词","目标品类词","益智玩具族","按效率判定","—","—","早教积木"),
 ("building blocks","品类词","品类词","目标品类词","益智玩具族","按效率判定","—","—","拼搭积木"),
 ("stacking blocks","品类词","品类词","目标品类词","益智玩具族","按效率判定","—","—","堆叠积木"),
 ("sensory balls","品类词","品类词","目标品类词","感统玩具族","按效率判定","—","—","感统球"),
 ("ball pit balls","品类词","品类词","目标品类词","感统玩具族","按效率判定","—","—","海洋球"),
 ("tummy time","品类词","品类词","目标品类词","感统玩具族","按效率判定","—","—","俯卧训练"),
 ("sensory toys","品类词","品类词","目标品类词","感统玩具族","按效率判定","—","—","感统玩具泛词"),
 ("baby gym","品类词","品类词","目标品类词","感统玩具族","按效率判定","—","—","健身架/游戏垫"),
 ("activity gym","品类词","品类词","目标品类词","感统玩具族","按效率判定","—","—","活动 gym 别称"),
 # 睡袋族
 ("sleep sack","品类词","品类词","目标品类词","睡袋族","按效率判定","—","—","防惊跳睡袋"),
 ("swaddle","品类词","品类词","目标品类词","睡袋族","按效率判定","—","—","襁褓/睡袋"),
 ("wearable blanket","品类词","品类词","目标品类词","睡袋族","按效率判定","—","—","可穿戴毯"),
 ("sleep bag","品类词","品类词","目标品类词","睡袋族","按效率判定","—","—","婴儿睡袋"),
 # 服饰族
 ("onesie","品类词","品类词","目标品类词","服饰族","按效率判定","—","—","连体衣"),
 ("bodysuit","品类词","品类词","目标品类词","服饰族","按效率判定","—","—","包屁衣"),
 ("footie","品类词","品类词","目标品类词","服饰族","按效率判定","—","—","爬服"),
 ("pajama","品类词","品类词","目标品类词","服饰族","按效率判定","—","—","睡衣"),
 ("baby clothes","品类词","品类词","目标品类词","服饰族","按效率判定","—","—","婴儿服饰泛词"),
 # 背带族
 ("baby carrier","品类词","品类词","目标品类词","背带族","按效率判定","—","—","婴儿背带"),
 ("infant carrier","品类词","品类词","目标品类词","背带族","按效率判定","—","—","背带变体"),
 ("baby wrap","品类词","品类词","目标品类词","背带族","按效率判定","—","—","婴儿背巾"),
 ("baby sling","品类词","品类词","目标品类词","背带族","按效率判定","—","—","吊带背带"),
 # 床围护栏族
 ("crib bumper","品类词","品类词","目标品类词","床围护栏族","按效率判定","—","—","床围"),
 ("crib liner","品类词","品类词","目标品类词","床围护栏族","按效率判定","—","—","床栏网罩"),
 ("mesh crib liner","品类词","品类词","目标品类词","床围护栏族","按效率判定","—","—","网眼床栏"),
 # 健康监测族
 ("baby thermometer","品类词","品类词","目标品类词","健康监测族","按效率判定","—","—","婴儿体温计"),
 ("ear thermometer","品类词","品类词","目标品类词","健康监测族","按效率判定","—","—","耳温枪"),
 ("forehead thermometer","品类词","品类词","目标品类词","健康监测族","按效率判定","—","—","额温枪"),
 # 兜底哨兵（词典末行，未命中时 VLOOKUP 落点）
 ("（未命中）","兜底","未识别长尾","待人工复核","—","人工复核","暂不否定","—","词典未覆盖词条"),
]
DICT_GROUPS = ["无效词","自有品牌词","竞品词","品类词"]
DICT_BY_GROUP = {g:[d for d in DICT if d[1]==g and d[0]!="（未命中）"] for g in DICT_GROUPS}
assert sum(len(v) for v in DICT_BY_GROUP.values())+1 == len(DICT)
# Excel 嵌套 IF 上限 64：品类组 84 条拆为上下两段，保持词典序优先级不变
CAT_ALL = DICT_BY_GROUP["品类词"]
CAT_A, CAT_B = CAT_ALL[:len(CAT_ALL)//2], CAT_ALL[len(CAT_ALL)//2:]
assert len(CAT_A) < 63 and len(CAT_B) < 63

# ============ 现有关键词库（候选去重依据） ============
# 列：广告活动, 广告组, 关键词, 匹配类型, 状态, 备注
CAMPAIGNS = {
 "SP-BRAND-品牌词": ["AG-broad","AG-phrase","AG-exact"],
 "SP-CAT-品类词": ["AG-broad","AG-phrase","AG-exact"],
 "SP-COMP-竞品词": ["AG-broad","AG-phrase","AG-exact"],
 "SP-DISC-自动发现": ["AG-auto"],
}
KEYWORDS = [
 ("SP-BRAND-品牌词","AG-exact","bloom baby","exact","投放中","品牌核心词"),
 ("SP-BRAND-品牌词","AG-exact","bloombaby","exact","投放中","品牌连写"),
 ("SP-BRAND-品牌词","AG-phrase","bloom baby stroller","phrase","投放中","品牌+品类"),
 ("SP-BRAND-品牌词","AG-phrase","bloom baby diapers","phrase","投放中","品牌+品类"),
 ("SP-BRAND-品牌词","AG-phrase","bloom baby bottle","phrase","投放中","品牌+品类"),
 ("SP-BRAND-品牌词","AG-exact","bloom baby official","exact","投放中","品牌官网词"),
 ("SP-BRAND-品牌词","AG-phrase","bloom baby wipes","phrase","投放中","品牌+品类"),
 ("SP-BRAND-品牌词","AG-phrase","bloombaby car seat","phrase","投放中","品牌+品类"),
 ("SP-CAT-品类词","AG-exact","baby bottle","exact","投放中","奶瓶核心词"),
 ("SP-CAT-品类词","AG-exact","stroller","exact","投放中","婴儿车泛词"),
 ("SP-CAT-品类词","AG-phrase","travel stroller","phrase","投放中","旅行婴儿车"),
 ("SP-CAT-品类词","AG-exact","car seat","exact","投放中","安全座椅泛词"),
 ("SP-CAT-品类词","AG-exact","bassinet","exact","投放中","提篮泛词"),
 ("SP-CAT-品类词","AG-exact","diaper","exact","投放中","纸尿裤泛词"),
 ("SP-CAT-品类词","AG-exact","pull ups","exact","投放中","拉拉裤"),
 ("SP-CAT-品类词","AG-exact","baby wipes","exact","投放中","湿巾泛词"),
 ("SP-CAT-品类词","AG-exact","sippy cup spill proof","exact","投放中","防漏吸管杯"),
 ("SP-CAT-品类词","AG-exact","sippy cup","exact","投放中","吸管杯泛词"),
 ("SP-CAT-品类词","AG-exact","crib mattress","exact","投放中","婴儿床垫"),
 ("SP-CAT-品类词","AG-exact","crib bedding","exact","投放中","床品"),
 ("SP-CAT-品类词","AG-exact","sleep sack","exact","投放中","睡袋"),
 ("SP-CAT-品类词","AG-exact","onesie","exact","投放中","连体衣"),
 ("SP-CAT-品类词","AG-exact","baby carrier","exact","投放中","背带"),
 ("SP-CAT-品类词","AG-exact","crib bumper","exact","投放中","床围"),
 ("SP-CAT-品类词","AG-exact","baby thermometer","exact","投放中","体温计"),
 ("SP-CAT-品类词","AG-exact","baby kettle","exact","投放中","恒温水壶"),
 ("SP-CAT-品类词","AG-broad","baby bottle bpa free","broad","投放中","长尾奶瓶词"),
 ("SP-CAT-品类词","AG-broad","hypoallergenic wipes","broad","投放中","低敏湿巾"),
 ("SP-CAT-品类词","AG-exact","glass baby bottle","exact","投放中","玻璃奶瓶"),
 ("SP-CAT-品类词","AG-phrase","straw sippy cup","phrase","投放中","吸管杯变体"),
 ("SP-CAT-品类词","AG-phrase","crib sheet set","phrase","投放中","床品变体"),
 ("SP-CAT-品类词","AG-phrase","baby wash sensitive","phrase","投放中","敏感肌洗护"),
 ("SP-CAT-品类词","AG-phrase","building blocks set","phrase","投放中","积木套装"),
 ("SP-CAT-品类词","AG-phrase","toddler straw cup","phrase","投放中","幼儿吸管杯"),
 ("SP-COMP-竞品词","AG-exact","similac","exact","投放中","竞品截流测试"),
 ("SP-COMP-竞品词","AG-exact","enfamil","exact","投放中","竞品截流测试"),
 ("SP-COMP-竞品词","AG-phrase","dr. brown","phrase","投放中","竞品奶瓶"),
 ("SP-COMP-竞品词","AG-phrase","huggies","phrase","投放中","竞品纸尿裤"),
 ("SP-COMP-竞品词","AG-exact","pampers","exact","投放中","竞品纸尿裤"),
 ("SP-DISC-自动发现","AG-auto","close match","auto","投放中","自动广告"),
]
assert len(KEYWORDS) == 40

# ============ 否定词台账（去重依据） ============
# 列：否定词, 否定层级, 否定匹配类型, 所属活动, 添加日期, 原因, 状态
# 添加日期均在报告期（2026-08）结束后、复核日（2026-09-05）前：
# 报告期内否定词尚未生效，故低效词仍产生消耗；台账为复核日前已落地动作。
NEGATIVES = [
 ("baby swing","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-01"),"非目标品类：摇椅棉朵不经营","生效中"),
 ("high chair","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-01"),"非目标品类：餐椅棉朵不经营","生效中"),
 ("baby monitor","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-01"),"非目标品类：监视器棉朵不经营","生效中"),
 ("pacifier","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-01"),"非目标品类：奶嘴棉朵不经营","生效中"),
 ("baby formula","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-02"),"非目标品类：婴配粉棉朵不经营","生效中"),
 ("toddler bike","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-02"),"非目标品类：儿童车棉朵不经营","生效中"),
 ("cheap","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-02"),"价格导向低质流量","生效中"),
 ("used","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-02"),"二手需求非目标","生效中"),
 ("repair","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-03"),"售后维修咨询","生效中"),
 ("manual","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-03"),"说明书查询","生效中"),
 ("wholesale","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-03"),"批发采购非零售","生效中"),
 ("warranty","广告活动级","phrase","SP-CAT-品类词",dt("2026-09-03"),"保修咨询","生效中"),
 ("stroller with bassinet","广告组级","exact","SP-CAT-品类词/AG-broad",dt("2026-09-04"),"高点击零转化词","生效中"),
 ("diapers size 4","广告组级","exact","SP-CAT-品类词/AG-broad",dt("2026-09-04"),"规格错配低效词","生效中"),
 ("baby bottle recall","广告组级","exact","SP-CAT-品类词/AG-exact",dt("2026-09-04"),"召回信息查询","生效中"),
]
assert len(NEGATIVES) == 15

# ============ 搜索词报告明细（56条） ============
# 列：ID, 搜索词, 归因活动, 命中关键词, 匹配类型, 曝光, 点击, 花费, 订单, 销售额
TERMS = [
 # ---- 自有品牌词（SP-BRAND） ----
 ("ST-001","bloom baby stroller","SP-BRAND-品牌词","bloom baby stroller","phrase",5200,210,168.00,26,1040.00),
 ("ST-002","bloombaby diapers","SP-BRAND-品牌词","bloom baby diapers","phrase",3800,95,88.50,9,351.00),
 ("ST-003","bloom baby bottle","SP-BRAND-品牌词","bloom baby bottle","phrase",2900,140,182.00,12,336.00),
 ("ST-004","bloom baby official","SP-BRAND-品牌词","bloom baby official","exact",1500,60,24.00,15,585.00),
 ("ST-005","bloom baby wipes","SP-BRAND-品牌词","bloom baby wipes","phrase",2100,88,61.60,11,429.00),
 ("ST-006","bloombaby car seat","SP-BRAND-品牌词","bloom baby car seat","phrase",1600,72,97.20,6,174.00),
 # ---- 竞品词（SP-COMP） ----
 ("ST-007","similac formula","SP-COMP-竞品词","similac","exact",4500,180,126.00,0,0.00),
 ("ST-008","enfamil neuropro","SP-COMP-竞品词","enfamil","exact",3200,120,96.00,4,160.00),
 ("ST-009","gerber baby food","SP-COMP-竞品词","gerber","broad",2800,95,71.25,0,0.00),
 ("ST-010","dr. brown bottles","SP-COMP-竞品词","dr. brown","phrase",1900,76,45.60,5,225.00),
 ("ST-011","philips avent bottle","SP-COMP-竞品词","philips avent","phrase",1500,48,33.60,2,89.80),
 ("ST-012","tommee tippee cup","SP-COMP-竞品词","tommee tippee","phrase",1100,30,21.00,1,44.90),
 ("ST-013","huggies diapers","SP-COMP-竞品词","huggies","phrase",3600,150,120.00,3,116.70),
 ("ST-014","pampers swaddlers","SP-COMP-竞品词","pampers","exact",2400,88,61.60,2,79.80),
 ("ST-015","munchkin cup","SP-COMP-竞品词","munchkin","broad",800,22,13.20,2,59.80),
 ("ST-016","nuby bottles","SP-COMP-竞品词","nuby","broad",700,18,10.80,0,0.00),
 ("ST-017","mamaearth shampoo","SP-COMP-竞品词","mamaearth","broad",900,25,15.00,1,35.60),
 ("ST-018","up & up diapers","SP-COMP-竞品词","up & up","broad",1300,12,8.40,1,39.90),
 ("ST-019","kirkland diapers","SP-COMP-竞品词","kirkland","broad",1100,14,9.80,0,0.00),
 # ---- 品类词·目标品类（SP-CAT） ----
 ("ST-020","baby bottle bpa free","SP-CAT-品类词","baby bottle","broad",4800,96,72.00,6,299.40),
 ("ST-021","anti colic baby bottle","SP-CAT-品类词","anti colic baby bottle","exact",2600,55,41.25,4,195.60),
 ("ST-022","Travel  Stroller Lightweight","SP-CAT-品类词","travel stroller","broad",5200,130,90.00,5,245.00),
 ("ST-023","double stroller wagon","SP-CAT-品类词","stroller","broad",3100,85,68.00,2,118.00),
 ("ST-024","infant car seat","SP-CAT-品类词","infant car seat","exact",4200,88,66.00,5,290.00),
 ("ST-025","newborn bassinet","SP-CAT-品类词","newborn bassinet","exact",1900,48,36.00,3,147.00),
 ("ST-026","diapers size 1","SP-CAT-品类词","diaper","broad",6800,210,168.00,0,0.00),
 ("ST-027","pull ups size 3","SP-CAT-品类词","pull ups","phrase",2700,66,49.50,2,89.80),
 ("ST-028","diapers sensitive skin","SP-CAT-品类词","diaper","broad",3300,105,84.00,3,134.70),
 ("ST-029","Sensitive Baby Wipes","SP-CAT-品类词","baby wipes","broad",4100,88,61.60,5,219.50),
 ("ST-030","hypoallergenic wipes","SP-CAT-品类词","hypoallergenic wipes","broad",1500,34,23.80,2,119.80),
 ("ST-031","sippy cup spill proof","SP-CAT-品类词","sippy cup spill proof","exact",2400,58,40.60,4,179.60),
 ("ST-032","baby food maker","SP-CAT-品类词","baby food maker","exact",2000,42,29.40,3,176.70),
 ("ST-033","crib mattress","SP-CAT-品类词","crib mattress","exact",2900,72,50.40,0,0.00),
 ("ST-034","Crib  Bedding Set","SP-CAT-品类词","crib bedding","phrase",1800,40,28.00,2,79.80),
 ("ST-035","diaper cream zinc oxide","SP-CAT-品类词","diaper cream zinc oxide","exact",2200,50,35.00,4,215.60),
 ("ST-036","sensory balls","SP-CAT-品类词","sensory balls","exact",1400,32,22.40,3,119.70),
 ("ST-037","sleep sack wearable","SP-CAT-品类词","sleep sack","phrase",1600,36,25.20,2,89.80),
 ("ST-038","onesie footie set","SP-CAT-品类词","onesie","broad",1900,44,30.80,2,79.80),
 ("ST-039","baby carrier ergonomic","SP-CAT-品类词","baby carrier","broad",2300,52,36.40,0,0.00),
 ("ST-040","crib bumper mesh","SP-CAT-品类词","crib bumper","phrase",1100,24,16.80,1,44.90),
 ("ST-041","baby thermometer forehead","SP-CAT-品类词","baby thermometer","phrase",900,20,14.00,3,120.00),
 ("ST-042","baby kettle","SP-CAT-品类词","baby kettle","exact",800,18,12.60,1,49.90),
 # ---- 品类词·非目标品类（SP-CAT） ----
 ("ST-043","baby swing","SP-CAT-品类词","stroller","broad",2600,80,56.00,0,0.00),
 ("ST-044","high chair","SP-CAT-品类词","high chair","broad",3100,95,66.50,2,99.80),
 ("ST-045","baby monitor","SP-CAT-品类词","baby monitor","broad",2200,60,42.00,3,119.70),
 ("ST-046","baby bathtub","SP-CAT-品类词","baby bathtub","broad",1500,45,31.50,1,44.90),
 ("ST-047","diaper bag","SP-CAT-品类词","diaper","broad",2800,70,49.00,2,89.80),
 ("ST-048","pacifier","SP-CAT-品类词","pacifier","broad",1900,55,38.50,0,0.00),
 ("ST-049","baby formula","SP-CAT-品类词","baby formula","broad",3400,120,84.00,5,249.50),
 ("ST-050","toddler bike","SP-CAT-品类词","toddler bike","broad",1700,50,35.00,1,59.90),
 # ---- 无效词（求助/价格/二手意图） ----
 ("ST-051","baby bottle repair","SP-CAT-品类词","baby bottle","broad",1200,32,22.40,0,0.00),
 ("ST-052","stroller manual","SP-CAT-品类词","stroller","phrase",900,26,18.20,0,0.00),
 ("ST-053","car seat warranty","SP-CAT-品类词","car seat","phrase",800,22,15.40,0,0.00),
 ("ST-054","diapers wholesale","SP-CAT-品类词","diaper","broad",1100,38,26.60,0,0.00),
 ("ST-055","baby wipes cheap","SP-CAT-品类词","baby wipes","broad",1400,48,33.60,0,0.00),
 ("ST-056","bassinet used","SP-CAT-品类词","bassinet","phrase",700,20,14.00,0,0.00),
 # ---- 未识别长尾（词典未覆盖，人工复核） ----
 ("ST-057","bloom buby bottle","SP-DISC-自动发现","close match","auto",600,14,8.40,0,0.00),
 ("ST-058","newborn essentials gift set","SP-DISC-自动发现","close match","auto",1500,30,21.00,1,55.00),
]
assert len(TERMS) == 58, len(TERMS)

# ============ 判定逻辑（Python 侧镜像公式语义） ============
def norm_term(t): return " ".join(t.split()).lower()

def dict_hit(norm):
    """返回 (词典词, 词典组)；优先级 无效>品牌>竞品>品类；组内取词典序首位。"""
    for g in ("无效词","自有品牌词","竞品词","品类词"):
        for d in DICT_BY_GROUP[g]:
            if d[0] in norm:
                return d[0], g
    return "（未命中）", None

def classify(term):
    """term 为 TERMS 元组：0=ID 1=搜索词 2=活动 3=命中词 4=匹配 5..9=指标"""
    norm = norm_term(term[1])
    hit, grp = dict_hit(norm)
    d = next((x for x in DICT if x[0] == hit), None)
    if d is None:
        return dict(norm=norm, hit="（未命中）", group=None, l1="未识别长尾", l2="待人工复核",
                    family="—", disp="人工复核", neg_word="—", neg_level="—", neg_match="—",
                    cand="—", sug="—", kw_hit=0, neg_hit=0)
    l1, l2, fam = d[2], d[3], d[4]
    # 品牌+品类子类覆盖：品牌词且同时命中任一品类词典词
    if l1 == "自有品牌词" and any(e[0] in norm for e in DICT_BY_GROUP["品类词"]):
        l2 = "品牌+品类词"
    imp, clk, spd, odr, sal = term[5], term[6], term[7], term[8], term[9]
    spd, sal = money(spd), money(sal)
    # 处置规则树（与交付物公式逐分支一致）
    if l1 == "无效词":
        disp = "否定-无效词"
    elif l1 == "未识别长尾":
        disp = "人工复核"
    elif l1 == "品类词" and fam == "非目标品类":
        disp = "否定-非目标品类"
    elif l1 == "品类词" and clk >= ZERO_CLICK_MIN and odr == 0:
        disp = "否定-零转化"
    elif l1 == "品类词" and spd >= NEG_SPEND and spd > NEG_ACOS * sal:
        disp = "否定-高ACOS"
    elif l1 == "品类词" and odr >= CAND_ORDER_MIN and spd <= ACOS_LIMIT * sal:
        disp = "保留-高效词"
    elif l1 == "品类词":
        disp = "观察"
    elif l1 == "自有品牌词":
        disp = "优化-品牌出价" if spd > BRAND_ACOS * sal else "保留-品牌词"
    elif l1 == "竞品词":
        if odr >= 1 and spd <= COMP_ACOS * sal:
            disp = "保留-竞品截流"
        elif clk >= COMP_CLICK_MIN:
            disp = "否定-竞品低效"
        else:
            disp = "观察"
    else:
        disp = "—"
    # 否定词文本/层级/匹配
    if disp in ("否定-无效词", "否定-非目标品类"):
        neg_word, neg_level, neg_match = hit, "广告活动级", "phrase"
    elif disp in ("否定-零转化", "否定-高ACOS", "否定-竞品低效"):
        neg_word, neg_level, neg_match = norm, "广告组级", "exact"
    else:
        neg_word, neg_level, neg_match = "—", "—", "—"
    kw_hit = sum(1 for k in KEYWORDS if k[2].lower() == norm)
    neg_ledger_hit = sum(1 for n in NEGATIVES if n[0].lower() == norm)
    cand = "新增候选" if (l1 == "品类词" and fam != "非目标品类" and odr >= CAND_ORDER_MIN
                          and clk >= CAND_CLICK_MIN and spd >= CAND_SPEND_MIN
                          and spd <= ACOS_LIMIT * sal and kw_hit == 0 and neg_ledger_hit == 0) else "—"
    sug = ""
    if cand == "新增候选":
        sug = "exact" if D(odr) / D(max(clk, 1)) >= EXACT_CVR else "phrase"
    elif cand == "—":
        sug = "—"
    return dict(norm=norm, hit=hit, group=grp, l1=l1, l2=l2, family=fam, disp=disp,
                neg_word=neg_word, neg_level=neg_level, neg_match=neg_match,
                cand=cand, sug=sug if sug else "—", kw_hit=kw_hit, neg_hit=neg_ledger_hit)

ROWS = []
for t in TERMS:
    c = classify(t)
    c.update(id=t[0], term=t[1], campaign=t[2], kw=t[3], match=t[4],
             imp=t[5], clk=t[6], spd=money(t[7]), odr=t[8], sal=money(t[9]))
    c["ctr"] = D(c["clk"]) / D(c["imp"])
    c["cpc"] = (c["spd"] / D(c["clk"])).quantize(Decimal("0.0001"), rounding=ROUND_HALF_UP) if c["clk"] else None
    c["cvr"] = D(c["odr"]) / D(c["clk"]) if c["clk"] else None
    c["acos"] = (c["spd"] / c["sal"]) if c["sal"] else None
    ROWS.append(c)

CNT_L1 = Counter(r["l1"] for r in ROWS)
CNT_L2 = Counter(r["l2"] for r in ROWS)
CNT_DISP = Counter(r["disp"] for r in ROWS)
CNT_FAM = Counter(r["family"] for r in ROWS)
NEG_ROWS = [r for r in ROWS if r["disp"].startswith("否定")]
CAND_ROWS = [r for r in ROWS if r["cand"] == "新增候选"]
assert len(ROWS) == 58 and len(NEG_ROWS) + sum(1 for r in ROWS if not r["disp"].startswith("否定")) == len(ROWS)
assert sum(CNT_L1.values()) == 58 and sum(CNT_DISP.values()) == 58
# 计数闭合断言（实算后钉死）
assert CNT_L1 == {"自有品牌词":6,"竞品词":13,"品类词":31,"无效词":6,"未识别长尾":2}
assert CNT_L2 == {"品牌+品类词":5,"品牌词":1,"头部竞品词":8,"利基竞品词":5,"目标品类词":23,
                  "非目标品类词":8,"求助信息词":3,"价格导向词":2,"非目标市场词":1,"待人工复核":2}
assert CNT_DISP == {"保留-品牌词":4,"优化-品牌出价":2,"否定-竞品低效":9,"保留-竞品截流":3,"观察":8,
                    "保留-高效词":10,"否定-高ACOS":3,"否定-零转化":3,"否定-非目标品类":8,
                    "否定-无效词":6,"人工复核":2}
assert len(NEG_ROWS) == 29 and len(CAND_ROWS) == 7
# 商品族闭合：自有品牌6+竞品品牌13+非目标品类8+—8(无效6+未命中2)=35，其余23个目标品类词
assert sum(CNT_FAM.values()) == 58
# 词典词唯一性（VLOOKUP 键）
_dict_words = [d[0] for d in DICT]
assert len(set(_dict_words)) == len(_dict_words)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, CPCF = '0.00', '0.000000%', '#,##0', '0.0000'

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
_XL_RX = {}
def xl_match(value,pattern):
    """Excel COUNTIF 语义：不区分大小写；* 任意串、? 单字符、~ 转义；前缀 <> 取反。"""
    s = "" if value is None else str(value)
    p = str(pattern); negate=False
    if p.startswith("<>"): negate=True; p=p[2:]
    elif p.startswith("="): p=p[1:]
    rx=_XL_RX.get(p)
    if rx is None:
        out=[];i=0
        while i<len(p):
            ch=p[i]
            if ch=='~' and i+1<len(p) and p[i+1] in '*?~': out.append(re.escape(p[i+1])); i+=2; continue
            if ch=='*': out.append('.*')
            elif ch=='?': out.append('.')
            else: out.append(re.escape(ch))
            i+=1
        rx=re.compile('^'+''.join(out)+'$',re.IGNORECASE); _XL_RX[p]=rx
    ok = rx.match(s) is not None
    return (not ok) if negate else ok
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if xl_match(value,criteria))
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(xl_match(values[i],criterion) for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if xl_match(value,criteria)),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(xl_match(values[i],criterion) for values,criterion in zip(ranges,criteria))),0)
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
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value)),
         'LOWER':lambda value: str(value).lower(),'TRIM':lambda value: str(value).strip(),
         'SUBSTITUTE':lambda s,o,n: str(s).replace(str(o),str(n)),
         'ISNUMBER':lambda value: isinstance(value,(int,float)) and not isinstance(value,bool),
         'SEARCH':lambda find,text:(lambda i: i+1 if i>=0 else None)(str(text).lower().find(str(find).lower()))}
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

# ---------- aggregate metrics (实算) ----------
TOT_IMP = sum(r["imp"] for r in ROWS)
TOT_CLK = sum(r["clk"] for r in ROWS)
TOT_SPD = money(sum((r["spd"] for r in ROWS), Decimal("0.00")))
TOT_ODR = sum(r["odr"] for r in ROWS)
TOT_SAL = money(sum((r["sal"] for r in ROWS), Decimal("0.00")))
W_ACOS = (TOT_SPD / TOT_SAL) if TOT_SAL else None
CPC_VALUES = [float(r["cpc"]) for r in ROWS if r["cpc"] is not None]
CPC_MEAN = sum(CPC_VALUES)/len(CPC_VALUES)
CPC_STDEV = (sum((x-CPC_MEAN)**2 for x in CPC_VALUES)/(len(CPC_VALUES)-1))**0.5
assert TOT_IMP > 0 and TOT_CLK > 0 and TOT_ODR > 0 and TOT_SAL > 0
assert len(ROWS) == 58

# ---------- attachments ----------
# 附件01 任务书与判定规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"任务书",f"{ENTITY} · 商品搜索词报告专项分析任务书",["项目","内容"],[
 ["分析主体",f"{COMPANY}（平台品牌：{ENTITY}）"],["广告类型",f"{AD_TYPE} · {SITE}站"],
 ["报告期间","2026-08-01至2026-08-31"],["复核截止","2026-09-05"],["币种","USD"],
 ["分析对象","本期搜索词报告全部{n}个搜索词（结构化解析后逐词判定）".format(n=len(ROWS))],
 ["判定词典","附件03词类别判定词典（{n}条，含优先级与子串匹配口径）".format(n=len(DICT))],
 ["现有资产","附件04现有关键词库{n}条、否定词台账{m}条（去重依据）".format(n=len(KEYWORDS),m=len(NEGATIVES))],
 ["交付物","商品搜索词专项分析报告.xlsx（8个工作表）"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,96])
sheet_table(wb,"判定规则",f"{ENTITY} · 词类别判定与处置规则",["规则","口径","参数/阈值"],[
 ["词典优先级","无效词→自有品牌词→竞品词→品类词；组内取词典序首个子串命中；均未命中→未识别长尾","顺序敏感"],
 ["匹配方式","归一化词包含词典词即命中（不区分大小写）；归一化=小写+压缩连续空格+去首尾空格","子串包含"],
 ["品牌+品类","自有品牌词且同时命中任一品类词典词→L2=品牌+品类词","叠加判定"],
 ["处置-无效词","词典组=无效词→否定-无效词；否定词=词典词，广告活动级phrase","求助/价格/二手意图"],
 ["处置-非目标品类","品类词且商品族=非目标品类→否定-非目标品类；否定词=词典词，广告活动级phrase","棉朵不经营类目"],
 ["处置-零转化","品类词且点击≥{z}且订单=0→否定-零转化；否定词=搜索词，广告组级exact".format(z=ZERO_CLICK_MIN),"零转化"],
 ["处置-高ACOS","品类词且花费≥{s}且花费>{a}×销售额→否定-高ACOS；广告组级exact".format(s=NEG_SPEND,a=NEG_ACOS),"高ACOS"],
 ["处置-高效词","品类词且订单≥{o}且花费≤{a}×销售额→保留-高效词".format(o=CAND_ORDER_MIN,a=ACOS_LIMIT),"效率达标"],
 ["处置-观察","品类词未达保留/否定门槛→观察","中间态"],
 ["处置-品牌词","自有品牌词：花费>{b}×销售额→优化-品牌出价，否则保留-品牌词".format(b=BRAND_ACOS),"品牌效率"],
 ["处置-竞品词","竞品词：订单≥1且花费≤{c}×销售额→保留-竞品截流；点击≥{m}→否定-竞品低效；否则观察".format(c=COMP_ACOS,m=COMP_CLICK_MIN),"截流效率"],
 ["处置-未命中","词典未覆盖→人工复核，暂不否定","兜底"],
 ["新增候选","品类词(非非目标)且订单≥{o}、点击≥{c}、花费≥{s}、花费≤{a}×销售额、且不在关键词库与否定台账→新增候选；订单/点击≥{e}建议exact否则phrase".format(o=CAND_ORDER_MIN,c=CAND_CLICK_MIN,s=CAND_SPEND_MIN,a=ACOS_LIMIT,e=EXACT_CVR),"收割词"],
 ["否定层级","求助/价格/非目标品类意图→广告活动级phrase(词典词)；零转化/高ACOS/竞品低效→广告组级exact(搜索词)","粒度管理"],
 ["指标口径","CTR=点击/曝光；CPC=花费/点击(4位)；CVR=订单/点击；ACOS=花费/销售额；销售额=0时ACOS记—；比率分母下限1防除零","重算"]
],[16,88,44])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合与精度口径",["项目","口径","闭合要求"],[
 ["计数闭合","L1/L2/处置/商品族分布合计=搜索词总数；词典命中+未命中=总数","差=0"],
 ["否定闭合","否定判定数=否定词处置表行数；已在台账+建议新增=否定判定数","差=0"],
 ["候选闭合","新增候选数=候选表行数；exact+phrase=候选数","差=0"],
 ["指标合计","明细表曝光/点击/花费/订单/销售额合计=口径说明快照合计","差=0"],
 ["金额精度","USD金额Decimal+ROUND_HALF_UP保留2位","0.01"],
 ["比率精度","CTR/CVR/ACOS百分比6位小数；CPC保留4位小数","0.000000%/0.0000"],
 ["除零守卫","比率分母用MAX(分母,1)；销售额=0时ACOS记—","防除零"]
],[20,72,44],None,
 [f"搜索词总数{len(ROWS)}；词典{len(DICT)}条；关键词{len(KEYWORDS)}条；否定台账{len(NEGATIVES)}条。"])
wb.save(os.path.join(ATT,"附件01_搜索词报告任务书与判定规则.xlsx"))

# 附件02 搜索词报告明细（原始数据，不含判定结果）
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"搜索词报告",f"{ENTITY} · {AD_TYPE}搜索词报告明细（{RSTART.isoformat()}~{REND.isoformat()}）",
 ["词ID","搜索词","归因广告活动","命中关键词","匹配类型","曝光","点击","花费（USD)","订单","销售额（USD)"],
 [[t[0],t[1],t[2],t[3],t[4],t[5],t[6],float(money(t[7])),t[8],float(money(t[9]))] for t in TERMS],
 [10,34,18,26,10,10,10,12,8,14],{6:INT,7:INT,8:NUM2,9:INT,10:NUM2},
 ["原始报告导出；搜索词为平台回传原文（含大小写/空格差异），判定时需先归一化。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 报告字段口径",["字段","说明"],[
 ["词ID","报告内搜索词唯一标识ST-001~ST-058"],["搜索词","用户实际搜索词（广告归因）"],
 ["归因广告活动","该次点击归因的Sponsored Products广告活动"],["命中关键词","触发展示的投放关键词"],
 ["匹配类型","exact/phrase/broad/auto"],["曝光/点击/花费/订单/销售额","本期累计指标；金额USD"]],[16,100])
wb.save(os.path.join(ATT,"附件02_广告搜索词报告明细.xlsx"))

# 附件03 词类别判定词典
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"词典",f"{ENTITY} · 词类别判定词典（{len(DICT)}条）",
 ["词典词","词典组","大类","子类","商品族","处置倾向","否定层级建议","否定匹配建议","备注"],
 [list(d) for d in DICT],[30,12,14,16,14,16,14,14,60],None,
 ["判定优先级：无效词→自有品牌词→竞品词→品类词；组内按本表行序取首个子串命中。末行（未命中）为兜底哨兵。"])
sheet_table(wb,"词典说明",f"{ENTITY} · 词典组与判定说明",["词典组","说明","条目数"],[
 ["无效词","求助信息/价格导向/非目标市场意图，优先级最高，一律活动级phrase否定",len(DICT_BY_GROUP["无效词"])],
 ["自有品牌词","bloom baby/bloombaby/棉朵品牌词根，保留投放并按效率优化出价",len(DICT_BY_GROUP["自有品牌词"])],
 ["竞品词","头部/利基竞品品牌，截流效率达标保留否则否定",len(DICT_BY_GROUP["竞品词"])],
 ["品类词","目标品类词与非目标品类词；非目标品类=棉朵不经营类目一律否定",len(DICT_BY_GROUP["品类词"])],
 ["兜底","词典未覆盖的长尾词，转人工复核",1]],[18,88,10])
wb.save(os.path.join(ATT,"附件03_词类别判定词典.xlsx"))

# 附件04 现有关键词与否定词台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"广告活动结构",f"{ENTITY} · SP广告活动与广告组结构",["广告活动","广告组","匹配覆盖","说明"],
 [[c,g,"/".join(["broad","phrase","exact"] if "auto" not in g else ["auto"]),
   {"SP-BRAND-品牌词":"品牌词投放","SP-CAT-品类词":"品类词投放","SP-COMP-竞品词":"竞品截流","SP-DISC-自动发现":"自动广告发现"}[c]]
  for c,gs in CAMPAIGNS.items() for g in gs],[24,14,22,40])
sheet_table(wb,"现有关键词库",f"{ENTITY} · 现有投放关键词库（{len(KEYWORDS)}条）",
 ["广告活动","广告组","关键词","匹配类型","状态","备注"],
 [list(k) for k in KEYWORDS],[20,14,30,12,10,30],None,
 ["新增候选须与本库及否定台账双重去重；匹配类型exact/phrase/broad/auto。"])
sheet_table(wb,"否定词台账",f"{ENTITY} · 生效中否定词台账（{len(NEGATIVES)}条）",
 ["否定词","否定层级","否定匹配类型","所属活动","添加日期","原因","状态"],
 [[n[0],n[1],n[2],n[3],n[4].isoformat(),n[5],n[6]] for n in NEGATIVES],
 [30,14,14,26,14,44,10],{5:"yyyy-mm-dd"},
 ["否定词均在报告期结束后、复核日前添加；报告期内低效词仍产生消耗，台账为已落地动作。"])
wb.save(os.path.join(ATT,"附件04_现有关键词与否定词台账.xlsx"))

# 附件05 指标口径与复核清单
FAMILIES = []
_seen=set()
for d in DICT:
    fam=d[4]
    if fam not in _seen and fam not in ("—",):
        _seen.add(fam); FAMILIES.append((fam,d[1],d[3]))
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"指标口径",f"{ENTITY} · 效率指标重算口径",["指标","公式","精度","说明"],[
 ["CTR","点击/曝光","0.000000%","流量点击率"],["CPC","花费/点击","0.0000","单次点击成本USD"],
 ["CVR","订单/点击","0.000000%","点击转化率"],["ACOS","花费/销售额","0.000000%","广告花费销售比；销售额=0记—"],
 ["加权ACOS","总花费/总销售额","0.000000%","全店口径"],["除零守卫","比率分母MAX(分母,1)","—","防除零"]],[16,26,14,60])
sheet_table(wb,"商品族清单",f"{ENTITY} · 商品族与经营属性（{len(FAMILIES)}族）",
 ["商品族","来源词典组","子类","经营属性"],
 [[f,g,s,"非目标品类（不否决投放外流量但建议活动级否定）" if g=="品类词" and s=="非目标品类词" else ("目标品类" if g=="品类词" else "品牌/竞品")] for f,g,s in FAMILIES],
 [16,14,16,56])
sheet_table(wb,"复核清单",f"{ENTITY} · 分析复核清单",["序号","复核项","要求"],[
 [1,"词典匹配","58词逐一经词典优先级链判定，命中+未命中=58"],[2,"指标重算","CTR/CPC/CVR/ACOS独立复算，勾稽差=0"],
 [3,"处置判定","11类处置互斥，合计=58"],[4,"否定词","29条否定建议与现有台账去重，已在+新增=29"],
 [5,"新增候选","7条候选与关键词库/否定台账双重去重"],[6,"统计闭合","所有分布与合计勾稽差=0，百分比6位"],
 [7,"精度","金额Decimal+ROUND_HALF_UP 2位；比率6位；CPC 4位"],[8,"交付","8表工作簿，真实公式+OOXML缓存零误差"]],[8,18,96])
wb.save(os.path.join(ATT,"附件05_指标口径与复核清单.xlsx"))
print("attachments done:", os.listdir(ATT))

# ---------- dictionary-hit formula helpers ----------
DICT_ROW = {d[0]: 4+i for i,d in enumerate(DICT)}
GROUP_WORDS = {
 "无效": [d[0] for d in DICT_BY_GROUP["无效词"]],
 "品牌": [d[0] for d in DICT_BY_GROUP["自有品牌词"]],
 "竞品": [d[0] for d in DICT_BY_GROUP["竞品词"]],
 "品类A": [d[0] for d in CAT_A],
 "品类B": [d[0] for d in CAT_B],
}
def first_hit(norm, words):
    for w in words:
        if w in norm: return w
    return "—"
def hit_chain(ref, group):
    """词典子串命中链：组内按词典序取首个命中，未命中返回 —。"""
    expr = '"—"'
    for w in reversed(GROUP_WORDS[group]):
        drow = DICT_ROW[w]
        expr = (f'IF(ISNUMBER(SEARCH(\'词典\'!$A${drow},{ref})),\'词典\'!$A${drow},{expr})')
    return "="+expr
def xr(v,n):
    return float(Decimal(str(v)).quantize(Decimal(1).scaleb(-n),rounding=ROUND_HALF_UP))

DISP_WHY = {
 "否定-无效词":"词典命中无效词根（求助/价格/二手意图），判定非购买流量，按规则活动级phrase否定",
 "否定-非目标品类":"词典命中非目标品类（棉朵不经营类目），按规则活动级phrase否定",
 "否定-零转化":f"目标品类词但点击≥{ZERO_CLICK_MIN}且订单=0，按规则广告组级exact否定",
 "否定-高ACOS":f"目标品类词且花费≥{NEG_SPEND}、ACOS超{float(NEG_ACOS)*100:.0f}%，按规则广告组级exact否定",
 "保留-高效词":f"目标品类词且订单≥{CAND_ORDER_MIN}、ACOS≤{float(ACOS_LIMIT)*100:.0f}%，效率达标保留",
 "观察":"目标品类词未达保留/否定任一门槛，列入观察池",
 "优化-品牌出价":f"品牌词且花费>{float(BRAND_ACOS)*100:.0f}%销售额，建议下调出价优化ACOS",
 "保留-品牌词":f"品牌词且花费≤{float(BRAND_ACOS)*100:.0f}%销售额，品牌流量保留",
 "保留-竞品截流":f"竞品词且订单≥1、花费≤{float(COMP_ACOS)*100:.0f}%销售额，截流效率达标保留",
 "否定-竞品低效":f"竞品词且点击≥{COMP_CLICK_MIN}但未达截流效率，按规则广告组级exact否定",
 "人工复核":"词典未覆盖的长尾词，转人工复核后再定",
}
def make_reason(c):
    base=f"词典「{c['hit']}」→{c['l1']}/{c['l2']}/{c['family']}"
    why=DISP_WHY.get(c["disp"],"")
    extra=""
    if c["cand"]=="新增候选":
        extra=(f"；满足新增候选（订单{c['odr']}≥{CAND_ORDER_MIN}、点击{c['clk']}≥{CAND_CLICK_MIN}、"
               f"花费{float(c['spd']):.2f}、ACOS≤{float(ACOS_LIMIT)*100:.0f}%、库内无重复），建议{c['sug']}匹配")
    elif c["kw_hit"]:
        extra=f"；关键词库已有同词（命中{c['kw_hit']}条），不重复新增"
    return base+"；"+why+extra

def disp_formula(r):
    return (f'=IF(W{r}="无效词","否定-无效词",'
            f'IF(W{r}="未识别长尾","人工复核",'
            f'IF(AND(W{r}="品类词",Y{r}="非目标品类"),"否定-非目标品类",'
            f'IF(AND(W{r}="品类词",H{r}>=20,J{r}=0),"否定-零转化",'
            f'IF(AND(W{r}="品类词",I{r}>=10,I{r}>0.4*K{r}),"否定-高ACOS",'
            f'IF(AND(W{r}="品类词",J{r}>=2,I{r}<=0.25*K{r}),"保留-高效词",'
            f'IF(W{r}="品类词","观察",'
            f'IF(W{r}="自有品牌词",IF(I{r}>0.45*K{r},"优化-品牌出价","保留-品牌词"),'
            f'IF(W{r}="竞品词",IF(AND(J{r}>=1,I{r}<=0.3*K{r}),"保留-竞品截流",IF(H{r}>=15,"否定-竞品低效","观察")),"—")))))))))')
def negw_formula(r):
    return (f'=IF(OR(Z{r}="否定-无效词",Z{r}="否定-非目标品类"),U{r},'
            f'IF(OR(Z{r}="否定-零转化",Z{r}="否定-高ACOS",Z{r}="否定-竞品低效"),C{r},"—"))')
def negl_formula(r):
    return f'=IF(AA{r}="—","—",IF(OR(Z{r}="否定-无效词",Z{r}="否定-非目标品类"),"广告活动级","广告组级"))'
def negm_formula(r):
    return f'=IF(AA{r}="—","—",IF(OR(Z{r}="否定-无效词",Z{r}="否定-非目标品类"),"phrase","exact"))'
def cand_formula(r):
    return (f'=IF(AND(W{r}="品类词",Y{r}<>"非目标品类",J{r}>=2,H{r}>=10,I{r}>=5,I{r}<=0.25*K{r},'
            f'AD{r}=0,AE{r}=0),"新增候选","—")')
def sug_formula(r):
    return f'=IF(AF{r}<>"新增候选","—",IF(J{r}/MAX(H{r},1)>=0.12,"exact","phrase"))'

def detail_vals(i):
    t=TERMS[i]; c=ROWS[i]; r=4+i; norm=c["norm"]
    ctr_exp=c["clk"]/c["imp"]
    cpc_exp=xr(float(c["spd"])/c["clk"],4)
    cvr_exp=c["odr"]/c["clk"]
    acos_exp=(float(c["spd"])/float(c["sal"])) if c["sal"]>0 else "—"
    u_f=(f'=IF(P{r}<>"—",P{r},IF(Q{r}<>"—",Q{r},IF(R{r}<>"—",R{r},'
         f'IF(S{r}<>"—",S{r},IF(T{r}<>"—",T{r},"（未命中）")))))')
    group_exp=c["group"] if c["group"] else "兜底"
    x_f=(f'=IF(AND(W{r}="自有品牌词",OR(S{r}<>"—",T{r}<>"—")),"品牌+品类词",'
         f'VLOOKUP(U{r},\'词典\'!$A$4:$I$115,4,FALSE))')
    return [
     c["id"],c["term"],
     (f'=LOWER(TRIM(SUBSTITUTE(SUBSTITUTE(B{r},"  "," "),"  "," ")))',norm),
     c["campaign"],c["kw"],c["match"],
     c["imp"],c["clk"],float(c["spd"]),c["odr"],float(c["sal"]),
     (f"=H{r}/MAX(G{r},1)",ctr_exp),
     (f"=ROUND(I{r}/MAX(H{r},1),4)",cpc_exp),
     (f"=J{r}/MAX(H{r},1)",cvr_exp),
     (f'=IF(K{r}>0,I{r}/MAX(K{r},1),"—")',acos_exp),
     (hit_chain(f"C{r}","无效"),first_hit(norm,GROUP_WORDS["无效"])),
     (hit_chain(f"C{r}","品牌"),first_hit(norm,GROUP_WORDS["品牌"])),
     (hit_chain(f"C{r}","竞品"),first_hit(norm,GROUP_WORDS["竞品"])),
     (hit_chain(f"C{r}","品类A"),first_hit(norm,GROUP_WORDS["品类A"])),
     (hit_chain(f"C{r}","品类B"),first_hit(norm,GROUP_WORDS["品类B"])),
     (u_f,c["hit"]),
     (f"=VLOOKUP(U{r},'词典'!$A$4:$I$115,2,FALSE)",group_exp),
     (f"=VLOOKUP(U{r},'词典'!$A$4:$I$115,3,FALSE)",c["l1"]),
     (x_f,c["l2"]),
     (f"=VLOOKUP(U{r},'词典'!$A$4:$I$115,5,FALSE)",c["family"]),
     (disp_formula(r),c["disp"]),
     (negw_formula(r),c["neg_word"]),
     (negl_formula(r),c["neg_level"]),
     (negm_formula(r),c["neg_match"]),
     (f"=COUNTIF('资产台账'!$C$4:$C$43,C{r})",c["kw_hit"]),
     (f"=COUNTIF('资产台账'!$A$47:$A$61,C{r})",c["neg_hit"]),
     (cand_formula(r),c["cand"]),
     (sug_formula(r),c["sug"]),
     make_reason(c),
    ]

DET_HEADERS=["ID","搜索词","归一化词","归因广告活动","命中关键词","匹配类型","曝光","点击","花费(USD)","订单","销售额(USD)","CTR","CPC(USD)","CVR","ACOS","命中-无效词","命中-品牌词","命中-竞品词","命中-品类A","命中-品类B","词典词","词典组","L1词类别","L2子类别","商品族","处置","否定词文本","否定层级","否定匹配类型","关键词库命中","否定台账命中","新增候选","建议匹配","判定说明"]
DET_FMTS={7:INT,8:INT,9:NUM2,10:INT,11:NUM2,12:PCT6,13:CPCF,14:PCT6,15:PCT6,30:INT,31:INT}
DET_WIDTHS=[9,26,24,18,24,10,9,8,11,8,12,10,10,10,10,14,12,14,12,12,20,10,12,14,12,14,22,12,12,12,12,11,11,60]

# ---------- deliverable ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)

# 词典（公式引用源）
sheet_table(wb,"词典",f"{ENTITY} · 词类别判定词典（{len(DICT)}条·只读引用）",
 ["词典词","词典组","大类","子类","商品族","处置倾向","否定层级建议","否定匹配建议","备注"],
 [list(d) for d in DICT],[30,12,14,16,14,16,14,14,60],None,
 ["判定优先级：无效词→自有品牌词→竞品词→品类词；组内按本表行序取首个子串命中；末行（未命中）为兜底哨兵。"])

# 资产台账（关键词库+否定词，COUNTIF去重依据）
ws=wb.create_sheet("资产台账")
ws.cell(1,1,f"{ENTITY} · 现有关键词库与否定词台账（去重依据·只读快照）").font=TF
ws.merge_cells("A1:G1")
for j,h in enumerate(["广告活动","广告组","关键词","匹配类型","状态","备注"],1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,k in enumerate(KEYWORDS):
    for j,v in enumerate(k,1): put(ws,4+i,j,v)
ws.cell(45,1,"否定词台账（生效中）").font=TF; ws.merge_cells("A45:G45")
for j,h in enumerate(["否定词","否定层级","否定匹配类型","所属活动","添加日期","原因","状态"],1): put(ws,46,j,h,bold=True,fill=HDR)
ws.row_dimensions[46].height=30
for i,n in enumerate(NEGATIVES):
    vals=[n[0],n[1],n[2],n[3],n[4],n[5],n[6]]
    for j,v in enumerate(vals,1): put(ws,47+i,j,v,fmt="yyyy-mm-dd" if j==5 else None)
autowidth(ws,[24,14,30,12,10,44,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# 搜索词明细（主表，全部公式）
ws=wb.create_sheet("搜索词明细")
ws.cell(1,1,f"{ENTITY} · 商品搜索词专项分析明细（{len(ROWS)}词·公式重算）").font=TF
ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(DET_HEADERS))
for j,h in enumerate(DET_HEADERS,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=34
for i in range(len(ROWS)):
    vals=detail_vals(i)
    for j,v in enumerate(vals,1): put(ws,4+i,j,v,fmt=DET_FMTS.get(j))
autowidth(ws,DET_WIDTHS); wrap_all(ws,1); ws.freeze_panes="A4"

NEG_ROWS=[r for r in ROWS if r["neg_word"]!="—"]
CAND_ROWS=[r for r in ROWS if r["cand"]=="新增候选"]
NEG_WORDS_EXISTING={n[0].lower() for n in NEGATIVES}
assert len(NEG_ROWS)==29 and len(CAND_ROWS)==7,(len(NEG_ROWS),len(CAND_ROWS))
L1_ORDER=["自有品牌词","竞品词","品类词","无效词","未识别长尾"]
L2_ORDER=["品牌+品类词","品牌词","头部竞品词","利基竞品词","目标品类词","非目标品类词","求助信息词","价格导向词","非目标市场词","待人工复核"]
DISP_ORDER=["保留-高效词","保留-品牌词","保留-竞品截流","优化-品牌出价","观察","否定-非目标品类","否定-无效词","否定-竞品低效","否定-高ACOS","否定-零转化","人工复核"]

def neg_reason(c):
    if c["disp"]=="否定-无效词": return f"词典「{c['hit']}」判定无效意图（求助/价格/二手）"
    if c["disp"]=="否定-非目标品类": return f"词典「{c['hit']}」判定非目标品类（棉朵不经营）"
    if c["disp"]=="否定-零转化": return f"目标品类词点击{c['clk']}≥{ZERO_CLICK_MIN}且订单=0"
    if c["disp"]=="否定-高ACOS": return f"花费{float(c['spd']):.2f}≥{NEG_SPEND}且ACOS={float(c['acos'] or 0):.2%}>{float(NEG_ACOS):.0%}"
    if c["disp"]=="否定-竞品低效": return f"竞品词点击{c['clk']}≥{COMP_CLICK_MIN}未达截流效率"
    return ""
def cand_reason(c):
    return (f"订单{c['odr']}≥{CAND_ORDER_MIN}、点击{c['clk']}≥{CAND_CLICK_MIN}、花费{float(c['spd']):.2f}≥{CAND_SPEND_MIN}、"
            f"ACOS={float(c['acos'] or 0):.2%}≤{float(ACOS_LIMIT):.0%}，且不在关键词库/否定台账")

# 分析结论总览
ws=wb.create_sheet("分析结论总览")
ws.cell(1,1,f"{ENTITY} · 商品搜索词专项分析结论总览").font=TF; ws.merge_cells("A1:D1")
put(ws,3,1,"流量与转化总览",bold=True); ws.merge_cells("A3:D3")
for j,h in enumerate(["指标","数值","口径","说明"],1): put(ws,4,j,h,bold=True,fill=HDR)
ov=[
 ("搜索词总数",("=COUNTA('搜索词明细'!$A$4:$A$61)",len(ROWS)),INT,"报告期内全部搜索词"),
 ("总曝光",("=SUM('搜索词明细'!$G$4:$G$61)",TOT_IMP),INT,"点击前流量规模"),
 ("总点击",("=SUM('搜索词明细'!$H$4:$H$61)",TOT_CLK),INT,"广告点击"),
 ("总花费(USD)",("=SUM('搜索词明细'!$I$4:$I$61)",float(TOT_SPD)),NUM2,"广告消耗"),
 ("总订单",("=SUM('搜索词明细'!$J$4:$J$61)",TOT_ODR),INT,"归因订单"),
 ("总销售额(USD)",("=SUM('搜索词明细'!$K$4:$K$61)",float(TOT_SAL)),NUM2,"归因销售额"),
 ("整体CTR",("=SUM('搜索词明细'!$H$4:$H$61)/SUM('搜索词明细'!$G$4:$G$61)",TOT_CLK/TOT_IMP),PCT6,"总点击/总曝光"),
 ("整体CVR",("=SUM('搜索词明细'!$J$4:$J$61)/SUM('搜索词明细'!$H$4:$H$61)",TOT_ODR/TOT_CLK),PCT6,"总订单/总点击"),
 ("整体CPC(USD)",("=SUM('搜索词明细'!$I$4:$I$61)/SUM('搜索词明细'!$H$4:$H$61)",float(TOT_SPD)/TOT_CLK),CPCF,"总花费/总点击"),
 ("加权ACOS",("=SUM('搜索词明细'!$I$4:$I$61)/SUM('搜索词明细'!$K$4:$K$61)",float(W_ACOS)),PCT6,"总花费/总销售额"),
]
for i,(a,b,c_,d) in enumerate(ov):
    put(ws,5+i,1,a); put(ws,5+i,2,b,fmt=c_); put(ws,5+i,4,d)
put(ws,16,1,"词类别分布（L1）",bold=True); ws.merge_cells("A16:D16")
for j,h in enumerate(["词类别","搜索词数","占比","说明"],1): put(ws,17,j,h,bold=True,fill=HDR)
l1map={"自有品牌词":"bloom baby/棉朵品牌词","竞品词":"头部与利基竞品品牌","品类词":"目标与非目标品类词","无效词":"求助/价格/二手意图","未识别长尾":"词典未覆盖"}
for i,k in enumerate(L1_ORDER):
    n=sum(1 for r in ROWS if r["l1"]==k)
    put(ws,18+i,1,k); put(ws,18+i,2,(f'=COUNTIF(\'搜索词明细\'!$W$4:$W$61,"{k}")',n),fmt=INT)
    put(ws,18+i,3,(f'=B{18+i}/COUNTA(\'搜索词明细\'!$A$4:$A$61)',n/len(ROWS)),fmt=PCT6); put(ws,18+i,4,l1map[k])
put(ws,24,1,"处置分布",bold=True); ws.merge_cells("A24:D24")
for j,h in enumerate(["处置","搜索词数","占比","说明"],1): put(ws,25,j,h,bold=True,fill=HDR)
dispmap={"保留-高效词":"目标品类高效词","保留-品牌词":"品牌词效率达标","保留-竞品截流":"竞品截流达标","优化-品牌出价":"品牌词ACOS偏高","观察":"品类词中间态","否定-非目标品类":"非目标品类","否定-无效词":"无效意图","否定-竞品低效":"竞品词低效","否定-高ACOS":"品类词高ACOS","否定-零转化":"品类词零转化","人工复核":"词典未命中"}
for i,k in enumerate(DISP_ORDER):
    n=sum(1 for r in ROWS if r["disp"]==k)
    put(ws,26+i,1,k); put(ws,26+i,2,(f'=COUNTIF(\'搜索词明细\'!$Z$4:$Z$61,"{k}")',n),fmt=INT)
    put(ws,26+i,3,(f'=B{26+i}/COUNTA(\'搜索词明细\'!$A$4:$A$61)',n/len(ROWS)),fmt=PCT6); put(ws,26+i,4,dispmap[k])
put(ws,38,1,"否定与新增",bold=True); ws.merge_cells("A38:D38")
for j,h in enumerate(["项目","数量","口径","说明"],1): put(ws,39,j,h,bold=True,fill=HDR)
neg_exist=sum(1 for r in NEG_ROWS if r["neg_word"].lower() in NEG_WORDS_EXISTING)
neg_new=len(NEG_ROWS)-neg_exist
cand_exact=sum(1 for r in CAND_ROWS if r["sug"]=="exact"); cand_phrase=len(CAND_ROWS)-cand_exact
for i,(a,b,c_,d) in enumerate([
 ("否定判定搜索词",("=COUNTIF('搜索词明细'!$Z$4:$Z$61,\"否定-*\")",sum(1 for r in ROWS if r["disp"].startswith("否定-"))),INT,"明细处置=否定-*"),
 ("否定词建议-已在台账",("=COUNTIF('否定词处置'!$I$4:$I$32,\"已在否定台账\")",neg_exist),INT,"与现有否定词台账重复"),
 ("否定词建议-新增",("=COUNTIF('否定词处置'!$I$4:$I$32,\"建议新增\")",neg_new),INT,"需落地的新否定词"),
 ("新增关键词候选",("=COUNTA('新增关键词候选'!$A$4:$A$10)",len(CAND_ROWS)),INT,"通过双重去重"),
 ("候选-exact",("=COUNTIF('新增关键词候选'!$K$4:$K$10,\"exact\")",cand_exact),INT,"CVR≥12%"),
 ("候选-phrase",("=COUNTIF('新增关键词候选'!$K$4:$K$10,\"phrase\")",cand_phrase),INT,"CVR<12%"),
]):
    put(ws,40+i,1,a); put(ws,40+i,2,b,fmt=c_); put(ws,40+i,4,d)
put(ws,47,1,"关键阈值参数",bold=True); ws.merge_cells("A47:D47")
for j,h in enumerate(["参数","取值","口径","说明"],1): put(ws,48,j,h,bold=True,fill=HDR)
for i,(a,b,c_,d) in enumerate([
 ("ACOS上限",("=0.25",0.25),PCT6,"保留-高效词判定线"),
 ("高ACOS否定线",("=0.40",0.40),PCT6,"品类词否定线（花费≥20且ACOS>40%）"),
 ("零转化点击线",ZERO_CLICK_MIN,INT,"品类词零转化否定线"),
 ("候选订单下限",CAND_ORDER_MIN,INT,"新增候选订单门槛"),
 ("候选点击下限",CAND_CLICK_MIN,INT,"新增候选点击门槛"),
 ("候选花费下限",("="+str(CAND_SPEND_MIN),CAND_SPEND_MIN),NUM2,"新增候选花费门槛USD"),
 ("竞品截流ACOS",("="+str(COMP_ACOS),float(COMP_ACOS)),PCT6,"竞品词保留线"),
 ("品牌ACOS",("="+str(BRAND_ACOS),float(BRAND_ACOS)),PCT6,"品牌词优化线"),
]):
    put(ws,49+i,1,a); put(ws,49+i,2,b,fmt=c_); put(ws,49+i,4,d)
autowidth(ws,[22,16,12,64]); wrap_all(ws,1)

# 否定词处置
ws=wb.create_sheet("否定词处置")
ws.cell(1,1,f"{ENTITY} · 否定词处置与台账去重（{len(NEG_ROWS)}条）").font=TF; ws.merge_cells("A1:J1")
for j,h in enumerate(["否定词文本","否定层级","否定匹配类型","来源词ID","来源搜索词","归因活动","处置","触发原因","台账状态","建议动作"],1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,c in enumerate(NEG_ROWS):
    row=4+i
    ledger=("已在否定台账" if c["neg_word"].lower() in NEG_WORDS_EXISTING else "建议新增")
    action=("已在否定台账（生效中），复核覆盖范围即可" if ledger=="已在否定台账"
            else ("新增至所属广告活动，phrase否定" if c["neg_level"]=="广告活动级" else "新增至对应广告组，exact否定"))
    vals=[c["neg_word"],c["neg_level"],c["neg_match"],c["id"],c["norm"],c["campaign"],c["disp"],neg_reason(c),
          (f'=IF(COUNTIF(\'资产台账\'!$A$47:$A$61,A{row})>0,"已在否定台账","建议新增")',ledger),action]
    for j,v in enumerate(vals,1): put(ws,row,j,v)
put(ws,34,1,"台账状态汇总",bold=True); ws.merge_cells("A34:J34")
for j,h in enumerate(["台账状态","否定词数","占比"],1): put(ws,35,j,h,bold=True,fill=HDR)
for i,st in enumerate(["已在否定台账","建议新增"]):
    n=sum(1 for c in NEG_ROWS if (c["neg_word"].lower() in NEG_WORDS_EXISTING)==(st=="已在否定台账"))
    put(ws,36+i,1,st); put(ws,36+i,2,(f'=COUNTIF($I$4:$I$32,A{36+i})',n),fmt=INT)
    put(ws,36+i,3,(f'=B{36+i}/COUNTA($A$4:$A$32)',n/len(NEG_ROWS)),fmt=PCT6)
put(ws,39,1,"层级分布",bold=True); ws.merge_cells("A39:J39")
for j,h in enumerate(["否定层级","否定词数","占比"],1): put(ws,40,j,h,bold=True,fill=HDR)
for i,lv in enumerate(["广告活动级","广告组级"]):
    n=sum(1 for c in NEG_ROWS if c["neg_level"]==lv)
    put(ws,41+i,1,lv); put(ws,41+i,2,(f'=COUNTIF($B$4:$B$32,A{41+i})',n),fmt=INT)
    put(ws,41+i,3,(f'=B{41+i}/COUNTA($A$4:$A$32)',n/len(NEG_ROWS)),fmt=PCT6)
autowidth(ws,[24,12,12,10,30,20,16,44,14,40]); wrap_all(ws,1); ws.freeze_panes="A4"
print("neg sheet done")

# 新增关键词候选
ws=wb.create_sheet("新增关键词候选")
ws.cell(1,1,f"{ENTITY} · 新增关键词候选（{len(CAND_ROWS)}条·双重去重通过）").font=TF; ws.merge_cells("A1:O1")
for j,h in enumerate(["搜索词ID","搜索词","归一化词","词典词","商品族","点击","订单","CVR","花费(USD)","ACOS","建议匹配类型","关键词库命中","否定台账命中","去重结论","投放建议"],1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=30
for i,c in enumerate(CAND_ROWS):
    row=4+i
    sug=c["sug"]
    vals=[
     c["id"],c["term"],
     (f"=VLOOKUP(A{row},'搜索词明细'!$A$4:$AH$61,3,FALSE)",c["norm"]),
     (f"=VLOOKUP(A{row},'搜索词明细'!$A$4:$AH$61,21,FALSE)",c["hit"]),
     (f"=VLOOKUP(A{row},'搜索词明细'!$A$4:$AH$61,25,FALSE)",c["family"]),
     (f"=VLOOKUP(A{row},'搜索词明细'!$A$4:$AH$61,8,FALSE)",c["clk"]),
     (f"=VLOOKUP(A{row},'搜索词明细'!$A$4:$AH$61,10,FALSE)",c["odr"]),
     (f"=VLOOKUP(A{row},'搜索词明细'!$A$4:$AH$61,14,FALSE)",c["odr"]/c["clk"]),
     (f"=VLOOKUP(A{row},'搜索词明细'!$A$4:$AH$61,9,FALSE)",float(c["spd"])),
     (f"=VLOOKUP(A{row},'搜索词明细'!$A$4:$AH$61,15,FALSE)",(float(c["spd"])/float(c["sal"])) if c["sal"]>0 else "—"),
     (f"=VLOOKUP(A{row},'搜索词明细'!$A$4:$AH$61,33,FALSE)",sug),
     (f"=COUNTIF('资产台账'!$C$4:$C$43,C{row})",c["kw_hit"]),
     (f"=COUNTIF('资产台账'!$A$47:$A$61,C{row})",c["neg_hit"]),
     (f'=IF(AND(L{row}=0,M{row}=0),"通过-可新增","冲突-需复核")',"通过-可新增"),
     f"新增至SP-CAT-品类词/AG-{'exact' if sug=='exact' else 'phrase'}，{sug}匹配"]
    fmts={6:INT,7:INT,8:PCT6,9:NUM2,10:PCT6,12:INT,13:INT}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
    # overwrite col O text per-row reason into a note? keep literal
put(ws,12,1,"候选说明",bold=True); ws.merge_cells("A12:O12")
for i,c in enumerate(CAND_ROWS):
    put(ws,13+i,1,f"{c['id']}：{cand_reason(c)}")
    ws.merge_cells(start_row=13+i,start_column=1,end_row=13+i,end_column=15)
autowidth(ws,[10,30,26,18,14,8,8,10,12,10,12,12,12,14,40]); wrap_all(ws,1); ws.freeze_panes="A4"
print("cand sheet done")

# 统计与勾稽
ws=wb.create_sheet("统计与勾稽")
ws.cell(1,1,f"{ENTITY} · 统计分布与勾稽校验").font=TF; ws.merge_cells("A1:D1")
DET="'搜索词明细'"
def dist_table(start,section,headers,items,col_letter,total_row,note_col=None):
    put(ws,start,1,section,bold=True); ws.merge_cells(start_row=start,start_column=1,end_row=start,end_column=4)
    for j,h in enumerate(headers,1): put(ws,start+1,j,h,bold=True,fill=HDR)
    ws.row_dimensions[start+1].height=28
    for i,(name,formula_key) in enumerate(items):
        row=start+2+i; n=sum(1 for r in ROWS if r[formula_key]==name)
        put(ws,row,1,name); put(ws,row,2,(f"=COUNTIF({DET}!${col_letter}$4:${col_letter}$61,\"{name}\")",n),fmt=INT)
        put(ws,row,3,(f"=B{row}/COUNTA({DET}!$A$4:$A$61)",n/len(ROWS)),fmt=PCT6)
        if note_col: put(ws,row,4,note_col(name))
    put(ws,total_row,1,"合计",bold=True); put(ws,total_row,2,(f"=SUM(B{start+2}:B{total_row-1})",len(ROWS)),fmt=INT,bold=True)
    put(ws,total_row,3,(f"=SUM(C{start+2}:C{total_row-1})",1.0),fmt=PCT6,bold=True)
    return total_row
# L1 分布
dist_table(3,"一、词类别分布（L1）",["词类别","搜索词数","占比","说明"],[(k,"l1") for k in L1_ORDER],"W",10,
           lambda k:{"自有品牌词":"bloom baby/棉朵品牌词","竞品词":"头部与利基竞品","品类词":"目标+非目标品类","无效词":"求助/价格/二手","未识别长尾":"词典未命中"}[k])
# L2 分布
dist_table(12,"二、子类别分布（L2）",["子类别","搜索词数","占比","说明"],[(k,"l2") for k in L2_ORDER],"X",24,
           lambda k:{"品牌+品类词":"品牌词叠加品类","品牌词":"纯品牌词","头部竞品词":"知名竞品","利基竞品词":"长尾竞品","目标品类词":"棉朵经营类目","非目标品类词":"棉朵不经营类目","求助信息词":"使用/维修咨询","价格导向词":"低价导向","非目标市场词":"非目标站点","待人工复核":"词典未命中"}[k])
# 处置分布（含花费列）
put(ws,26,1,"三、处置分布",bold=True); ws.merge_cells("A26:D26")
for j,h in enumerate(["处置","搜索词数","占比","花费合计(USD)"],1): put(ws,27,j,h,bold=True,fill=HDR)
ws.row_dimensions[27].height=28
for i,k in enumerate(DISP_ORDER):
    row=28+i; n=sum(1 for r in ROWS if r["disp"]==k); spend=sum((r["spd"] for r in ROWS if r["disp"]==k),Decimal("0"))
    put(ws,row,1,k); put(ws,row,2,(f'=COUNTIF({DET}!$Z$4:$Z$61,"{k}")',n),fmt=INT)
    put(ws,row,3,(f"=B{row}/COUNTA({DET}!$A$4:$A$61)",n/len(ROWS)),fmt=PCT6)
    put(ws,row,4,(f'=SUMIF({DET}!$Z$4:$Z$61,"{k}",{DET}!$I$4:$I$61)',float(spend)),fmt=NUM2)
put(ws,39,1,"合计",bold=True); put(ws,39,2,("=SUM(B28:B38)",len(ROWS)),fmt=INT,bold=True)
put(ws,39,3,("=SUM(C28:C38)",1.0),fmt=PCT6,bold=True); put(ws,39,4,(f"=SUM(D28:D38)",float(TOT_SPD)),fmt=NUM2,bold=True)
# 勾稽校验
put(ws,41,1,"四、勾稽校验",bold=True); ws.merge_cells("A41:F41")
for j,h in enumerate(["校验项","左值","右值","差异","结果","说明"],1): put(ws,42,j,h,bold=True,fill=HDR)
N58=len(ROWS)
checks=[
 ("L1分布合计=搜索词总数","=SUM(B5:B9)",N58,f"=COUNTA({DET}!$A$4:$A$61)",N58,"词类别互斥且全覆盖"),
 ("L2分布合计=搜索词总数","=SUM(B14:B23)",N58,f"=COUNTA({DET}!$A$4:$A$61)",N58,"子类别互斥且全覆盖"),
 ("处置分布合计=搜索词总数","=SUM(B28:B38)",N58,f"=COUNTA({DET}!$A$4:$A$61)",N58,"处置互斥且全覆盖"),
 ("否定词处置行数=明细否定数","=COUNTA('否定词处置'!$A$4:$A$32)",len(NEG_ROWS),f'=COUNTIF({DET}!$Z$4:$Z$61,"否定-*")',len(NEG_ROWS),"否定判定与处置表一一对应"),
 ("新增候选行数=明细候选数","=COUNTA('新增关键词候选'!$A$4:$A$10)",len(CAND_ROWS),f'=COUNTIF({DET}!$AF$4:$AF$61,"新增候选")',len(CAND_ROWS),"候选表与明细一致"),
 ("否定台账关系合计=否定数","=SUM('否定词处置'!$B$36:$B$37)",len(NEG_ROWS),"=COUNTA('否定词处置'!$A$4:$A$32)",len(NEG_ROWS),"已在+新增=否定判定"),
 ("曝光合计勾稽","=SUM('搜索词明细'!$G$4:$G$61)",TOT_IMP,"=SUM('口径说明'!$F$4:$F$61)",TOT_IMP,"明细=源数据快照"),
 ("点击合计勾稽","=SUM('搜索词明细'!$H$4:$H$61)",TOT_CLK,"=SUM('口径说明'!$G$4:$G$61)",TOT_CLK,"明细=源数据快照"),
 ("花费合计勾稽","=SUM('搜索词明细'!$I$4:$I$61)",float(TOT_SPD),"=SUM('口径说明'!$H$4:$H$61)",float(TOT_SPD),"明细=源数据快照"),
 ("订单合计勾稽","=SUM('搜索词明细'!$J$4:$J$61)",TOT_ODR,"=SUM('口径说明'!$I$4:$I$61)",TOT_ODR,"明细=源数据快照"),
 ("销售额合计勾稽","=SUM('搜索词明细'!$K$4:$K$61)",float(TOT_SAL),"=SUM('口径说明'!$J$4:$J$61)",float(TOT_SAL),"明细=源数据快照"),
]
for i,(name,lf,lv,rf,rv,note) in enumerate(checks,43):
    put(ws,i,1,name); put(ws,i,2,(lf,lv),fmt=NUM2); put(ws,i,3,(rf,rv),fmt=NUM2)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},2)",0),fmt=NUM2)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.005,"通过","失败")',"通过")); put(ws,i,6,note)
# 指标离散度
put(ws,55,1,"五、指标离散度",bold=True); ws.merge_cells("A55:D55")
for j,h in enumerate(["指标","样本标准差","说明"],1): put(ws,56,j,h,bold=True,fill=HDR)
put(ws,57,1,"CPC(USD)"); put(ws,57,2,(f"=_xlfn.STDEV.S({DET}!$M$4:$M$61)",CPC_STDEV),fmt=CPCF)
put(ws,57,3,"58个搜索词CPC样本标准差（STDEV.S）")
autowidth(ws,[22,16,14,60]); wrap_all(ws,1)
print("stats sheet done")

# 口径说明（源数据快照在前供勾稽，口径在后）
ws=wb.create_sheet("口径说明")
ws.cell(1,1,f"{ENTITY} · 判定口径、阈值与源数据快照").font=TF; ws.merge_cells("A1:J1")
snap_h=["ID","搜索词","归因广告活动","命中关键词","匹配类型","曝光","点击","花费(USD)","订单","销售额(USD)"]
for j,h in enumerate(snap_h,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height=28
for i,t in enumerate(TERMS):
    row=4+i
    vals=[t[0],t[1],t[2],t[3],t[4],t[5],t[6],float(money(t[7])),t[8],float(money(t[9]))]
    fmts={6:INT,7:INT,8:NUM2,9:INT,10:NUM2}
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=fmts.get(j))
put(ws,63,1,"判定口径与阈值",bold=True); ws.merge_cells("A63:J63")
for j,h in enumerate(["口径项","说明"],1): put(ws,64,j,h,bold=True,fill=HDR)
notes=[
 ("词典优先级","无效词→自有品牌词→竞品词→品类词；组内按词典行序取首个子串命中；均未命中→未识别长尾"),
 ("归一化","搜索词先归一化（小写+压缩连续空格+去首尾空格）再做子串匹配"),
 ("品牌+品类","自有品牌词且同时命中任一品类词典词→L2=品牌+品类词"),
 ("处置-无效词","词典组=无效词→否定-无效词；否定词=词典词，广告活动级phrase"),
 ("处置-非目标品类","品类词且商品族=非目标品类→否定-非目标品类；否定词=词典词，广告活动级phrase"),
 ("处置-零转化",f"品类词且点击≥{ZERO_CLICK_MIN}且订单=0→否定-零转化；否定词=搜索词，广告组级exact"),
 ("处置-高ACOS",f"品类词且花费≥{NEG_SPEND}且花费>{float(NEG_ACOS):.0%}×销售额→否定-高ACOS；广告组级exact"),
 ("处置-高效词",f"品类词且订单≥{CAND_ORDER_MIN}且花费≤{float(ACOS_LIMIT):.0%}×销售额→保留-高效词"),
 ("处置-观察","品类词未达保留/否定门槛→观察"),
 ("处置-品牌词",f"自有品牌词：花费>{float(BRAND_ACOS):.0%}×销售额→优化-品牌出价，否则保留-品牌词"),
 ("处置-竞品词",f"竞品词：订单≥1且花费≤{float(COMP_ACOS):.0%}×销售额→保留-竞品截流；点击≥{COMP_CLICK_MIN}→否定-竞品低效；否则观察"),
 ("处置-未命中","词典未覆盖→人工复核，暂不否定"),
 ("新增候选",f"品类词(非非目标)且订单≥{CAND_ORDER_MIN}、点击≥{CAND_CLICK_MIN}、花费≥{CAND_SPEND_MIN}、花费≤{float(ACOS_LIMIT):.0%}×销售额、且不在关键词库与否定台账→新增候选；订单/点击≥{float(EXACT_CVR):.0%}建议exact否则phrase"),
 ("指标口径","CTR=点击/曝光；CPC=花费/点击(4位)；CVR=订单/点击；ACOS=花费/销售额；销售额=0时ACOS记—；比率分母MAX(分母,1)"),
 ("金额精度","USD金额Decimal+ROUND_HALF_UP保留2位；比率百分比6位小数；CPC保留4位小数"),
 ("统计闭合","L1/L2/处置/商品族分布合计=搜索词总数；否定=否定词处置表行数；候选=候选表行数；指标合计=本表快照合计"),
 ("平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"),
]
for i,(a,b) in enumerate(notes,65): put(ws,i,1,a); put(ws,i,2,b)
autowidth(ws,[16,34,20,22,12,10,10,14,10,14,60]); wrap_all(ws,1); ws.freeze_panes="A4"
print("caliber sheet done")

# 交付物工作表顺序：总览→明细→分析表→勾稽→口径→引用源
SHEET_ORDER=["分析结论总览","搜索词明细","否定词处置","新增关键词候选","统计与勾稽","口径说明","词典","资产台账"]
wb._sheets=[wb[n] for n in SHEET_ORDER]
assert wb.sheetnames==SHEET_ORDER

# ---------- save, inject OOXML cache, validate ----------
DELIV="商品搜索词专项分析报告.xlsx"; dpath=os.path.join(DEL,DELIV)
formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,dpath)
wv=openpyxl.load_workbook(dpath,data_only=True); wf=openpyxl.load_workbook(dpath,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas==formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    ok=(got==exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp))<1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# XML cache presence for every formula cell
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(dpath) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached+=1
assert cached==formula_count,(cached,formula_count)
print(f"deliverable validated: formulas={formula_count} semantics_max_err={formula_semantics_max_error:.3e} cached={cached}")

# ---------- stats, closure, spec, docs, brand scan ----------
ids_text={s:"、".join(r["id"] for r in ROWS if r["disp"]==s) for s in DISP_ORDER}
cand_ids=[r["id"] for r in CAND_ROWS]
neg_ids=[r["id"] for r in NEG_ROWS]
neg_exist=sum(1 for r in NEG_ROWS if r["neg_word"].lower() in NEG_WORDS_EXISTING)
neg_new=len(NEG_ROWS)-neg_exist
cand_exact=sum(1 for r in CAND_ROWS if r["sug"]=="exact"); cand_phrase=len(CAND_ROWS)-cand_exact
TOT_NEG_SPEND=money(sum((r["spd"] for r in NEG_ROWS),Decimal("0")))
TOT_CAND_SPEND=money(sum((r["spd"] for r in CAND_ROWS),Decimal("0")))
TODAY=date.today().isoformat()

stats_core={
 "term_total":len(ROWS),"dictionary_entries":len(DICT),
 "l1_counts":{k:CNT_L1.get(k,0) for k in L1_ORDER},"l2_counts":{k:CNT_L2.get(k,0) for k in L2_ORDER},
 "disp_counts":{k:CNT_DISP.get(k,0) for k in DISP_ORDER},"family_counts":dict(CNT_FAM),
 "negative_term_count":len(NEG_ROWS),"negative_ledger_existing":neg_exist,"negative_ledger_new":neg_new,
 "negative_ids":neg_ids,"negative_total_spend":float(TOT_NEG_SPEND),
 "candidate_count":len(CAND_ROWS),"candidate_exact":cand_exact,"candidate_phrase":cand_phrase,
 "candidate_ids":cand_ids,"candidate_total_spend":float(TOT_CAND_SPEND),
 "impressions_total":TOT_IMP,"clicks_total":TOT_CLK,"spend_total":float(TOT_SPD),
 "orders_total":TOT_ODR,"sales_total":float(TOT_SAL),"weighted_acos":float(W_ACOS),
 "ctr_overall":float(TOT_CLK)/TOT_IMP,"cvr_overall":float(TOT_ODR)/TOT_CLK,"cpc_overall":float(TOT_SPD)/TOT_CLK,
 "cpc_mean":CPC_MEAN,"cpc_stdev":CPC_STDEV,
 "unmatched_terms":[r["id"] for r in ROWS if r["hit"]=="（未命中）"],
}
CLOSURE_DIFFS={
 "l1_sum":sum(CNT_L1.values())-len(ROWS),
 "l2_sum":sum(CNT_L2.values())-len(ROWS),
 "disp_sum":sum(CNT_DISP.values())-len(ROWS),
 "family_sum":sum(CNT_FAM.values())-len(ROWS),
 "negative_split":neg_exist+neg_new-len(NEG_ROWS),
 "candidate_split":cand_exact+cand_phrase-len(CAND_ROWS),
 "dict_hit_plus_miss":(sum(CNT_L1[k] for k in ("自有品牌词","竞品词","品类词","无效词"))+CNT_L1.get("未识别长尾",0))-len(ROWS),
}
assert all(v==0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS
assert len(ROWS)==58 and len(NEG_ROWS)==29 and len(CAND_ROWS)==7

skill_desc="搜索与站内流量运营工作流是「站内流量与广告增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖广告搜索词报告的分类、效率归因、否定词管理与关键词新增的全链路质量门禁。"
roles="广告投放专员、Amazon运营专员、站内搜索运营、付费广告经理、搜索词分析师、增长运营专员"
ability_options="搜索词报告结构化解析 ||| 词类别多级判定与词典匹配 ||| CTR/CPC/CVR/ACOS效率指标重算 ||| 分类处置与否定词层级管理 ||| 新增关键词候选识别与去重"

prompt=f"""你是{ENTITY}平台付费广告运营。{SITE}站{AD_TYPE}广告2026-08搜索词报告已导出，共58个搜索词。请输出《商品搜索词专项分析报告.xlsx》，供否定词落地、关键词新增与下月投放结构调整使用。

现提供：附件01搜索词报告任务书与判定规则；附件02广告搜索词报告明细（58词原始指标）；附件03词类别判定词典（112条，含优先级与否定层级建议）；附件04现有关键词库（40条）与否定词台账（15条）；附件05指标口径与复核清单。

请完成：①结构化解析全部58个搜索词并归一化；②按词典优先级链（无效词→自有品牌词→竞品词→品类词，组内取首个子串命中）判定词类别，品牌词叠加品类命中时标记品牌+品类；③独立重算CTR/CPC/CVR/ACOS（除零用MAX(分母,1)，销售额=0时ACOS记—）；④按规则树处置：无效词/非目标品类活动级phrase否定、零转化与高ACOS广告组级exact否定、品牌词按ACOS分流、高效词保留、竞品词按截流效率分流、未命中转人工复核；⑤否定词与现有台账去重（已在/建议新增）；⑥识别新增关键词候选并与关键词库、否定台账双重去重，按CVR给exact/phrase建议；⑦完成词类别、子类别、处置、商品族分布与曝光/点击/花费/订单/销售额合计勾稽。

注意：本题只做搜索词报告专项分析，不含站内自然搜索词、竞品排名或大促专项。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数，CPC保留4位小数；58词判定、29条否定建议、7条候选与全部分布合计必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《商品搜索词专项分析报告》目标结论
（{ENTITY} · {SITE}站{AD_TYPE} · 报告期2026-08-01~2026-08-31）

一、流量与转化总览
58个搜索词合计曝光{TOT_IMP:,}、点击{TOT_CLK:,}、花费{float(TOT_SPD):,.2f}{CCY}、订单{TOT_ODR:,}、销售额{float(TOT_SAL):,.2f}{CCY}；整体CTR={float(TOT_CLK)/TOT_IMP:.6%}、CVR={float(TOT_ODR)/TOT_CLK:.6%}、CPC={float(TOT_SPD)/TOT_CLK:.4f}{CCY}、加权ACOS={float(W_ACOS):.6%}。

二、词类别判定
词典命中56词、未命中2词（转人工复核）。L1分布：品类词{CNT_L1['品类词']}、竞品词{CNT_L1['竞品词']}、自有品牌词{CNT_L1['自有品牌词']}、无效词{CNT_L1['无效词']}、未识别长尾{CNT_L1['未识别长尾']}。L2子类含目标品类词{CNT_L2['目标品类词']}、非目标品类词{CNT_L2['非目标品类词']}、头部竞品词{CNT_L2['头部竞品词']}、利基竞品词{CNT_L2['利基竞品词']}、求助信息词{CNT_L2['求助信息词']}、品牌+品类词{CNT_L2['品牌+品类词']}等，合计58。

三、处置结论
保留类17词（保留-高效词{CNT_DISP['保留-高效词']}、保留-品牌词{CNT_DISP['保留-品牌词']}、保留-竞品截流{CNT_DISP['保留-竞品截流']}）、优化-品牌出价{CNT_DISP['优化-品牌出价']}、观察{CNT_DISP['观察']}、人工复核{CNT_DISP['人工复核']}；否定类29词（否定-非目标品类{CNT_DISP['否定-非目标品类']}、否定-无效词{CNT_DISP['否定-无效词']}、否定-竞品低效{CNT_DISP['否定-竞品低效']}、否定-高ACOS{CNT_DISP['否定-高ACOS']}、否定-零转化{CNT_DISP['否定-零转化']}）。

四、否定词管理
29条否定建议中{neg_exist}条已在否定词台账（生效中）、{neg_new}条建议新增；活动级phrase否定覆盖无效词与非目标品类词典词，广告组级exact否定覆盖零转化/高ACOS/竞品低效搜索词。

五、新增关键词候选
{len(CAND_ROWS)}条候选通过关键词库与否定台账双重去重：{"、".join(cand_ids)}；其中{cand_exact}条建议exact匹配（订单/点击≥12%）、{cand_phrase}条建议phrase匹配。

六、交付要求
交付物须含8张工作表：分析结论总览、搜索词明细（58词×34列含公式）、词典、资产台账、否定词处置、新增关键词候选、统计与勾稽、口径说明。校验表须闭合58词、L1/L2/处置/商品族分布、29条否定、7条候选与曝光/点击/花费/订单/销售额合计，所有勾稽差为0。"""

steps=[
 "锁定口径：以附件01判定规则为准，词典优先级无效>品牌>竞品>品类；指标公式CTR=点击/曝光、CPC=花费/点击、CVR=订单/点击、ACOS=花费/销售额，除零用MAX(分母,1)。",
 "结构化解析：将附件02的58个搜索词逐一归一化（小写+压缩空格），保留原文与归因活动/命中关键词/匹配类型。",
 "词典匹配：按优先级链对每词做子串命中，组内取词典序首位；品牌词叠加品类命中标记品牌+品类；均未命中归入未识别长尾。",
 "指标重算：对58词独立重算CTR/CPC/CVR/ACOS，金额Decimal+ROUND_HALF_UP两位、比率6位、CPC4位；销售额=0记—。",
 "处置判定：按规则树分派11类处置，注意品类词内先判非目标品类再判零转化/高ACOS/高效/观察，品牌词按45%ACOS分流，竞品词按30%ACOS截流与15点击低效分流。",
 "否定词管理：无效词/非目标品类取词典词做活动级phrase否定，零转化/高ACOS/竞品低效取搜索词做广告组级exact否定；与附件04否定台账逐条去重标注已在/建议新增。",
 "新增候选：筛选品类词(非非目标)且订单≥2、点击≥10、花费≥5、ACOS≤25%、库内无重复者，与关键词库和否定台账双重COUNTIF去重，按订单/点击≥12%建议exact否则phrase。",
 "编制报告与闭合：输出8表工作簿，复核58词、词典命中+未命中、L1/L2/处置/商品族分布、29条否定、7条候选及曝光/点击/花费/订单/销售额合计勾稽差均为0。",
]

rubrics=[
 ["搜索词报告结构化解析完整","58个搜索词全部解析并保留ID/原文/归因活动/命中关键词/匹配类型/五项指标；不得抽样或漏词","搜索词报告是分析底座，结构化决定后续判定可追溯","附件02报告明细、交付物搜索词明细/口径说明","58词齐全，合计曝光{0}、点击{1}、订单{2}，容差±0".format(TOT_IMP,TOT_CLK,TOT_ODR),"允许调整列顺序与增加辅助列，但ID与原始指标必须逐词对应","只给汇总不列明细、漏词或指标张冠李戴——解析失败"],
 ["词典优先级链与多级判定正确","按无效>品牌>竞品>品类顺序、组内取词典序首个子串命中；品牌词叠加品类命中标品牌+品类；词典命中56+未命中2=58","词典优先级决定同一搜索词的唯一归类，顺序错误会误判词类别","附件03词典、交付物搜索词明细命中列","命中56、未命中2；L1合计58，容差±0","允许增加子串命中辅助列，但优先级顺序与首位命中不得改变","颠倒优先级、取最后命中而非首位、或把未命中强行归类——判定错误"],
 ["效率指标重算口径正确","CTR=点击/曝光、CPC=花费/点击(4位)、CVR=订单/点击、ACOS=花费/销售额；除零用MAX(分母,1)，销售额=0时ACOS记—","指标口径是效率归因基础，分母守卫与ACOS缺失处理影响全部下游判定","附件05指标口径、交付物搜索词明细指标列","加权ACOS={0:.6%}；金额2位、比率6位、CPC4位，容差±0.000001".format(float(W_ACOS)),"允许以小数或百分比展示，但公式口径与精度不得改变","用点击代替曝光算CTR、ACOS分母用订单、或销售额=0报错——口径错误"],
 ["分类处置规则树分支正确","11类处置互斥：无效/非目标品类→活动级否定、零转化(点击≥20订单0)/高ACOS(花费≥10且>40%销售额)→组级exact否定、高效(订单≥2且ACOS≤25%)→保留、品牌按45%、竞品按30%截流与15点击、未命中→人工复核","处置规则把词类别转化为可执行动作，分支顺序决定边界词归属","附件01判定规则、交付物搜索词明细处置列","处置分布：保留-高效词{0[保留-高效词]}、保留-品牌词{0[保留-品牌词]}、保留-竞品截流{0[保留-竞品截流]}、优化-品牌出价{0[优化-品牌出价]}、观察{0[观察]}、否定类合计{1}；合计58，容差±0".format(CNT_DISP,sum(v for k,v in CNT_DISP.items() if k.startswith('否定-'))),"允许合并展示保留类，但各分支门槛与否定层级不得改变","品类词先判高ACOS后判零转化、品牌词用错ACOS线、或未命中直接否定——规则树错误"],
 ["否定词层级与去重管理正确","无效词/非目标品类取词典词做活动级phrase否定；零转化/高ACOS/竞品低效取搜索词做广告组级exact否定；29条建议与台账去重，已在{0}条、新增{1}条".format(neg_exist,neg_new),"否定粒度决定覆盖范围，去重避免重复否定与漏否定","附件04否定台账、交付物否定词处置","29条=已在{0}+新增{1}；层级活动级/组级分布正确，容差±0".format(neg_exist,neg_new),"允许调整建议动作措辞，但否定词文本、层级、匹配类型与台账状态必须正确","否定词取错（词典词vs搜索词）、层级/匹配颠倒、或不与现有台账去重——否定管理失败"],
 ["新增关键词候选识别与双重去重","品类词(非非目标)且订单≥2、点击≥10、花费≥5、ACOS≤25%、不在关键词库与否定台账→{0}条候选；按订单/点击≥12%分exact/phrase".format(len(CAND_ROWS)),"收割词把高效搜索词沉淀为投放资产，双重去重防止与既有投放/否定冲突","附件04关键词库/否定台账、交付物新增关键词候选","候选{0}条（exact{1}/phrase{2}）：{3}；容差±0".format(len(CAND_ROWS),cand_exact,cand_phrase,"、".join(cand_ids)),"允许调整投放建议措辞，但候选门槛与去重结论必须正确","漏掉达标词、把已在库词当新增、或exact/phrase建议颠倒——候选识别失败"],
 ["统计分布与勾稽闭合","L1/L2/处置/商品族分布合计=58；词典命中+未命中=58；否定=否定词处置表行数；候选=候选表行数；曝光/点击/花费/订单/销售额合计=源数据快照","闭合校验是报告可信度的硬门禁，任何分布或合计差非零即不合格","附件05复核清单、交付物统计与勾稽","全部勾稽差=0；分布合计58、否定29、候选7，容差±0","允许增加更多校验项，但不得改变分母、互斥分类或精度","分布重叠/遗漏、勾稽差非零、或用四舍五入掩盖差异——统计失败"],
 ["金额与比率精度规范","金额Decimal+ROUND_HALF_UP两位小数；CTR/CVR/ACOS百分比6位小数；CPC4位小数；除零用MAX(分母,1)","精度规范保证跨表、跨人复算结果一致","附件01/05口径、交付物全部数值列","加权ACOS={0:.6%}、CPC均值{1:.4f}，容差±0.000001".format(float(W_ACOS),CPC_MEAN),"允许科学计数或文本说明，但数值精度与舍入方式不得改变","用银行家舍入、保留过少位数、或除零报#DIV/0——精度错误"],
 ["交付物结构与可复算性","8表工作簿：总览/明细/词典/资产台账/否定词处置/新增候选/统计勾稽/口径说明；关键判定为真实公式且可由附件独立复算","结构完整且公式可复算是审计级交付底线","交付物商品搜索词专项分析报告.xlsx","8表齐全、58词明细、29否定、7候选、勾稽差0","允许调整表内行列顺序，但8类信息与公式证据链必须保留","只有结论没有明细/公式、表数不足、或关键数字无法回溯到附件——交付失败"],
 ["搜索词运营洞察与优化建议（加分项）","基于实算结果提出至少1条治理建议，如否定{0}条低效/无效词释放预算、将{1}条候选加入SP-CAT投放、或对{2}个观察词设复核阈值".format(neg_new,len(CAND_ROWS),CNT_DISP['观察']),"加分项考察把分析底稿转化为投放决策与下月排期的能力","交付物分析结论总览、否定词处置、新增关键词候选","建议须引用具体词数、金额或比例，不得为空泛表述","允许其他等价洞察，如按ACOS分层调整出价或建立词典回补机制","只复述结论无数据支撑，或建议绕过否定规则直接放量——不构成加分"],
]

spec={
 "tid":TID,"s2":"搜索与站内流量运营工作流","s3":"分析商品搜索词","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4],
 "qualification":"5年以上Amazon付费广告运营经验，主导过Sponsored Products搜索词报告专项分析；熟悉词类别多级判定、CTR/CPC/CVR/ACOS重算、否定词活动级/广告组级粒度管理、收割词识别与关键词库去重；能够把搜索词台账转化为可审计、可复算、可执行的广告搜索词分析报告。",
 "prompt":prompt,
 "attach_list":"附件01_搜索词报告任务书与判定规则.xlsx；附件02_广告搜索词报告明细.xlsx；附件03_词类别判定词典.xlsx；附件04_现有关键词与否定词台账.xlsx；附件05_指标口径与复核清单.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为搜索词专项分析不是单表指标罗列。附件01固化词典优先级、处置规则树、否定层级与统计闭合口径；附件02提供58个搜索词的原始曝光/点击/花费/订单/销售额；附件03提供112条词典（词典词/组/大类/子类/商品族/处置倾向/否定层级建议）；附件04提供40条现有关键词与15条生效否定词台账作为去重依据；附件05提供指标公式、商品族清单与复核清单。缺任一附件，词类别判定、否定去重、候选识别或勾稽闭合均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"商品搜索词专项分析报告.xlsx（deliverables/，8个工作表：分析结论总览/搜索词明细/词典/资产台账/否定词处置/新增关键词候选/统计与勾稽/口径说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出流量转化、词类/处置分布、否定与新增关键数字；搜索词明细保留58词×34列（归一化、词典命中链、VLOOKUP词典、处置规则树、否定层级、去重COUNTIF、候选判定）；词典与资产台账为公式引用源；否定词处置列29条建议及台账状态；新增候选列7条及双重去重；统计与勾稽闭合全部分布与指标合计；口径说明保存源数据快照。该底稿是否定词落地、关键词新增与下月投放调整的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"付费广告运营"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)

ability_text="搜索词报告结构化解析 \\|\\|\\| 词类别多级判定与词典匹配 \\|\\|\\| CTR/CPC/CVR/ACOS效率指标重算 \\|\\|\\| 分类处置与否定词层级管理 \\|\\|\\| 新增关键词候选识别与去重 [5/5]"
task_md=f'''---
title: 分析商品搜索词-变体B 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析商品搜索词-变体B · 题目卡片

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

棉朵BloomBaby Amazon US站 Sponsored Products 2026-08 广告搜索词报告专项。报告期2026-08-01至2026-08-31，共58个搜索词。任务链路为结构化解析→词典优先级链词类别判定→CTR/CPC/CVR/ACOS重算→分类处置与否定词层级管理→新增关键词候选识别与双重去重→统计闭合。

## 与同波其他题区隔

- 本题是**广告搜索词报告专项**，只覆盖 Sponsored Products 付费搜索词，不含站内自然搜索词（与 T1/T2 站内搜索词场景区隔）。
- 核心证据是112条判定词典、58词原始指标、40条关键词库、15条否定台账。
- 处置结论为11类互斥分支；否定分活动级phrase与广告组级exact两层；候选分exact/phrase两档。
- 场景锚点为广告搜索词报告专项分析，不是大促搜索词、站内搜索词常规分析或关键词排名监控。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀（builder 合成）。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 搜索词：{len(ROWS)}词；词典命中{sum(CNT_L1[k] for k in ("自有品牌词","竞品词","品类词","无效词"))}、未命中{CNT_L1['未识别长尾']}。
- L1：品类词{CNT_L1['品类词']}、竞品词{CNT_L1['竞品词']}、自有品牌词{CNT_L1['自有品牌词']}、无效词{CNT_L1['无效词']}、未识别长尾{CNT_L1['未识别长尾']}。
- 处置：保留类{CNT_DISP['保留-高效词']+CNT_DISP['保留-品牌词']+CNT_DISP['保留-竞品截流']}、优化-品牌出价{CNT_DISP['优化-品牌出价']}、观察{CNT_DISP['观察']}、人工复核{CNT_DISP['人工复核']}、否定类{sum(CNT_DISP[k] for k in CNT_DISP if k.startswith('否定-'))}。
- 否定：{len(NEG_ROWS)}条=已在台账{neg_exist}+建议新增{neg_new}；花费合计{float(TOT_NEG_SPEND):.2f}{CCY}。
- 候选：{len(CAND_ROWS)}条（exact{cand_exact}/phrase{cand_phrase}）：{("、".join(cand_ids))}；花费合计{float(TOT_CAND_SPEND):.2f}{CCY}。
- 指标：曝光{TOT_IMP:,}、点击{TOT_CLK:,}、花费{float(TOT_SPD):,.2f}、订单{TOT_ODR:,}、销售额{float(TOT_SAL):,.2f}；加权ACOS={float(W_ACOS):.6%}。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_搜索词报告任务书与判定规则.xlsx、附件02_广告搜索词报告明细.xlsx、附件03_词类别判定词典.xlsx、附件04_现有关键词与否定词台账.xlsx、附件05_指标口径与复核清单.xlsx
- `deliverables/`（1）：商品搜索词专项分析报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 分析商品搜索词-变体B 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 分析商品搜索词-变体B

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 搜索与站内流量运营工作流 |
| 三级Skill | 分析商品搜索词 |
| 场景 | 广告搜索词报告专项：58词词典判定、指标重算、11类处置、否定层级、新增候选与勾稽闭合 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：搜索词报告结构化解析、词类别多级判定与词典匹配、CTR/CPC/CVR/ACOS效率指标重算、分类处置与否定词层级管理、新增关键词候选识别与去重。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 报告期：2026-08-01至2026-08-31；复核截止2026-09-05；平台Amazon US站Sponsored Products。
- 对象：58个搜索词、112条判定词典、40条关键词库、15条否定台账。
- 判定优先级：无效词→自有品牌词→竞品词→品类词；组内取词典序首个子串命中。
- 处置优先级：无效/非目标品类否定→零转化/高ACOS否定→高效保留→观察→品牌/竞品分流→人工复核。
- 否定层级：活动级phrase（词典词）覆盖无效/非目标品类；广告组级exact（搜索词）覆盖零转化/高ACOS/竞品低效。
- 指标口径：CTR=点击/曝光；CPC=花费/点击(4位)；CVR=订单/点击；ACOS=花费/销售额；除零MAX(分母,1)；销售额=0记—。

## 与同波题目的实质区隔

本题是「分析商品搜索词-变体B」P1题，覆盖广告搜索词报告专项，不进入站内自然搜索词常规分析（T1）、大促搜索词专项（T2）或关键词排名监控（T3）。与站内搜索词场景相比，本题以Sponsored Products付费搜索词报告为输入、以否定词层级与新增候选为输出；与排名监控相比，本题不做关键词排名追踪，只做搜索词流量效率归因与否定/收割管理。

## 关键数字（stats.json实算）

- 词典：命中{sum(CNT_L1[k] for k in ("自有品牌词","竞品词","品类词","无效词"))}、未命中{CNT_L1['未识别长尾']}；L1合计{sum(CNT_L1.values())}。
- 处置：保留{CNT_DISP['保留-高效词']+CNT_DISP['保留-品牌词']+CNT_DISP['保留-竞品截流']}、优化{CNT_DISP['优化-品牌出价']}、观察{CNT_DISP['观察']}、人工复核{CNT_DISP['人工复核']}、否定{sum(v for k,v in CNT_DISP.items() if k.startswith('否定-'))}；合计{sum(CNT_DISP.values())}，闭合差{CLOSURE_DIFFS['disp_sum']}。
- 否定：{len(NEG_ROWS)}条=已在{neg_exist}+新增{neg_new}；花费{float(TOT_NEG_SPEND):.2f}{CCY}。
- 候选：{len(CAND_ROWS)}条={"、".join(cand_ids)}；exact{cand_exact}/phrase{cand_phrase}；花费{float(TOT_CAND_SPEND):.2f}{CCY}。
- 指标：曝光{TOT_IMP:,}、点击{TOT_CLK:,}、花费{float(TOT_SPD):,.2f}、订单{TOT_ODR:,}、销售额{float(TOT_SAL):,.2f}；加权ACOS={float(W_ACOS):.6%}；CPC均值{CPC_MEAN:.4f}、标准差{CPC_STDEV:.4f}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_搜索词报告任务书与判定规则.xlsx、附件02_广告搜索词报告明细.xlsx、附件03_词类别判定词典.xlsx、附件04_现有关键词与否定词台账.xlsx、附件05_指标口径与复核清单.xlsx
- deliverables/：商品搜索词专项分析报告.xlsx（{len(wb.sheetnames)}表）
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
 "tid":TID,"generated_date":TODAY,"report_start":RSTART.isoformat(),"report_end":REND.isoformat(),"review_due":REVIEW_DUE.isoformat(),
 "acos_limit":float(ACOS_LIMIT),"neg_acos":float(NEG_ACOS),"neg_spend":float(NEG_SPEND),"zero_click_min":ZERO_CLICK_MIN,
 "cand_click_min":CAND_CLICK_MIN,"cand_spend_min":float(CAND_SPEND_MIN),"cand_order_min":CAND_ORDER_MIN,
 "brand_acos":float(BRAND_ACOS),"comp_acos":float(COMP_ACOS),"comp_click_min":COMP_CLICK_MIN,"exact_cvr":float(EXACT_CVR),
 "term_summary":{r["id"]:dict(term=r["term"],norm=r["norm"],hit=r["hit"],l1=r["l1"],l2=r["l2"],family=r["family"],disp=r["disp"],neg_word=r["neg_word"],neg_level=r["neg_level"],neg_match=r["neg_match"],cand=r["cand"],sug=r["sug"],kw_hit=r["kw_hit"],neg_hit=r["neg_hit"],impressions=r["imp"],clicks=r["clk"],spend=float(r["spd"]),orders=r["odr"],sales=float(r["sal"])) for r in ROWS},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"cpc_precision":4,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","l1":stats["l1_counts"],"disp":stats["disp_counts"],"neg":len(NEG_ROWS),"cand":len(CAND_ROWS),"weighted_acos":stats["weighted_acos"]},ensure_ascii=False))
