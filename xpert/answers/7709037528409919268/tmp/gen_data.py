#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037528409919268 商品主数据维护工作流 > 关联商品类目体系（P1，meta_hit=true）
场景：棉朵BloomBaby跨境批次 XB-20260318，同一批商品在 Amazon US / Amazon EU / TikTok Shop US
三站点类目树差异适配。主线不是新渠道入驻批量映射，而是同一主档商品在既有三站点之间的
一对一、一对多、多对一映射口径适配、错误行隔离与回滚闭环。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。所有关键数字均由明细重算。
"""
import json
import os
import re
import sys
from collections import Counter, defaultdict

import openpyxl
from openpyxl.styles import Font

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037528409919268"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

US = "Amazon US"
EU = "Amazon EU"
TT = "TikTok Shop US"
SITES = [US, EU, TT]
BATCH = "XB-20260318"
VERSION = "CATMAP-2026.03"
EFFECTIVE = "2026-03-01~2026-12-31"

# ---------------------------------------------------------------------------
# 1) 三站点类目树。叶子显式定义；父级由路径自动补齐。停用节点保留 replaced_by。
# ---------------------------------------------------------------------------
LEAF_DEFS = [
    (US, "US-DIAP-DAY", "Baby Products>Diapering>Diapers>Disposable Diapers", "active", "", "日用纸尿裤"),
    (US, "US-DIAP-TRAIN", "Baby Products>Diapering>Diapers>Training Pants", "active", "", "拉拉裤"),
    (US, "US-FORMULA", "Baby Products>Feeding>Baby Formula>Infant Formula", "active", "", "婴幼儿配方奶粉"),
    (US, "US-BOTTLE-STD", "Baby Products>Feeding>Baby Bottles>Standard Bottles", "active", "", "标准奶瓶"),
    (US, "US-BOTTLE-AC", "Baby Products>Feeding>Baby Bottles>Anti-Colic Bottles", "active", "", "防胀气奶瓶"),
    (US, "US-NIPPLE", "Baby Products>Feeding>Bottle Nipples", "active", "", "奶嘴"),
    (US, "US-SIPPY", "Baby Products>Feeding>Sippy Cups", "active", "", "吸管杯"),
    (US, "US-WASH-2IN1", "Baby Products>Bath & Skincare>Baby Wash>2-in-1 Wash & Shampoo", "active", "", "洗发沐浴二合一"),
    (US, "US-BODY-WASH", "Baby Products>Bath & Skincare>Baby Wash>Baby Body Wash", "active", "", "沐浴露"),
    (US, "US-DIAPER-CREAM", "Baby Products>Bath & Skincare>Diaper Creams", "active", "", "护臀膏"),
    (US, "US-CLOTH-BOOK", "Baby Products>Toys>Baby Books>Cloth Books", "active", "", "布书"),
    (US, "US-BATH-BOOK", "Baby Products>Toys>Baby Books>Bath Books", "active", "", "洗澡书，近义干扰项"),
    (US, "US-EARLY-LEARN", "Baby Products>Toys>Educational Toys>Early Learning Devices", "active", "", "早教机"),
    (US, "US-EARLY-LEARN-OLD", "Baby Products>Toys>Educational Toys>Electronic Learning Toys", "deprecated", "US-EARLY-LEARN", "2026-02-15停用"),
    (US, "US-RAIN-COVER", "Baby Products>Gear>Stroller Accessories>Rain Covers", "active", "", "婴儿车雨罩"),
    (US, "US-MOSQ-NET", "Baby Products>Gear>Stroller Accessories>Mosquito Nets", "active", "", "防蚊网"),
    (US, "US-SLEEP-FOOTED", "Baby Products>Clothing>Sleepwear>Footed Sleepers", "active", "", "连体睡衣"),
    (US, "US-SLEEP-SWADDLE", "Baby Products>Clothing>Sleepwear>Swaddle Sleepers", "active", "", "防惊跳襁褓"),
    (US, "US-SLEEP-FOOTED-OLD", "Baby Products>Clothing>Sleepwear>Footed Pajamas", "deprecated", "US-SLEEP-FOOTED", "2026-02-20停用"),
    (EU, "EU-DIAP-DAY", "Baby Products>Diapering>Nappies>Day Nappies", "active", "", "日用纸尿裤"),
    (EU, "EU-DIAP-TRAIN", "Baby Products>Diapering>Nappies>Training Pants", "active", "", "拉拉裤"),
    (EU, "EU-FORMULA", "Baby Products>Feeding>Infant Formula", "active", "", "婴幼儿配方奶粉"),
    (EU, "EU-BOTTLE", "Baby Products>Feeding>Baby Bottles", "active", "", "奶瓶合并叶子"),
    (EU, "EU-NIPPLE", "Baby Products>Feeding>Bottle Teats", "active", "", "奶嘴"),
    (EU, "EU-SIPPY", "Baby Products>Feeding>Toddler Cups", "active", "", "学饮杯"),
    (EU, "EU-WASH-2IN1", "Baby Products>Bathing>Wash & Shampoo", "active", "", "洗发沐浴二合一"),
    (EU, "EU-BODY-WASH", "Baby Products>Bathing>Body Wash", "active", "", "沐浴露"),
    (EU, "EU-DIAPER-CREAM", "Baby Products>Bathing>Nappy Creams", "active", "", "护臀膏"),
    (EU, "EU-CLOTH-BOOK", "Baby Products>Toys>Baby Books>Cloth Books", "active", "", "布书"),
    (EU, "EU-EARLY-LEARN", "Baby Products>Toys>Educational Toys>Early Learning Devices", "active", "", "早教机"),
    (EU, "EU-EARLY-LEARN-OLD", "Baby Products>Toys>Educational Toys>Electronic Learning Toys", "deprecated", "EU-EARLY-LEARN", "2026-02-15停用"),
    (EU, "EU-RAIN-COVER", "Baby Products>Travel>Stroller Accessories>Rain Covers", "active", "", "婴儿车雨罩"),
    (EU, "EU-MOSQ-NET", "Baby Products>Travel>Stroller Accessories>Insect Nets", "active", "", "防蚊网"),
    (EU, "EU-SLEEPWEAR", "Baby Products>Clothing>Baby Sleepwear", "active", "", "婴儿睡衣合并叶子"),
    (TT, "TT-DIAPERS", "Baby & Maternity>Diapering>Diapers", "active", "", "日用纸尿裤+拉拉裤合并"),
    (TT, "TT-BOTTLES-ACC", "Baby & Maternity>Feeding>Bottles & Accessories", "active", "", "奶瓶+奶嘴合并"),
    (TT, "TT-SIPPY", "Baby & Maternity>Feeding>Cups", "active", "", "学饮杯"),
    (TT, "TT-WASH", "Baby & Maternity>Bath & Skincare>Baby Wash", "active", "", "洗沐合并"),
    (TT, "TT-DIAPER-CREAM", "Baby & Maternity>Bath & Skincare>Diaper Cream", "active", "", "护臀膏"),
    (TT, "TT-BABY-BOOKS", "Baby & Maternity>Toys>Baby Books", "active", "", "布书"),
    (TT, "TT-EDUCATIONAL-TOYS", "Baby & Maternity>Toys>Educational Toys", "active", "", "早教机"),
    (TT, "TT-STROLLER-ACC", "Baby & Maternity>Gear>Stroller Accessories", "active", "", "雨罩+防蚊网合并"),
    (TT, "TT-SLEEPWEAR", "Baby & Maternity>Clothing>Baby Sleepwear", "active", "", "睡衣合并"),
    (TT, "TT-TRAINING-PANTS-LEGACY", "Baby & Maternity>Diapering>Training Pants", "active", "", "遗留细颗粒节点，非获批映射"),
    (TT, "TT-MOSQ-NET-DETAIL", "Baby & Maternity>Gear>Stroller Mosquito Nets", "active", "", "遗留细颗粒节点，非获批映射"),
]

def build_tree():
    nodes = {}
    seq = Counter()
    for site, node_id, path, status, repl, note in LEAF_DEFS:
        parts = path.split(">")
        for i in range(1, len(parts)):
            parent_path = ">".join(parts[:i])
            key = (site, parent_path)
            if key not in nodes:
                seq[site] += 1
                site_prefix = {US: "US", EU: "EU", TT: "TT"}[site]
                nodes[key] = {
                    "site": site, "node_id": f"{site_prefix}-P{seq[site]:03d}",
                    "path": parent_path, "parent_path": ">".join(parts[:i-1]), "depth": i,
                    "is_leaf": False, "status": "active", "replaced_by": "", "note": "自动补齐父级",
                }
        nodes[(site, path)] = {
            "site": site, "node_id": node_id, "path": path,
            "parent_path": ">".join(parts[:-1]), "depth": len(parts),
            "is_leaf": True, "status": status, "replaced_by": repl, "note": note,
        }
    # 若显式叶子又是另一叶子的父级，则取消叶子标记。本题数据刻意避免该冲突。
    leaf_paths = {(site, path) for site, _, path, *_ in LEAF_DEFS}
    for (site, path), n in nodes.items():
        if n["is_leaf"] and any(p != path and p.startswith(path + ">") for s, p in leaf_paths if s == site):
            n["is_leaf"] = False
    return nodes

TREE = build_tree()
BY_ID = {n["node_id"]: n for n in TREE.values()}
BY_PATH = {(s, p): n for (s, p), n in TREE.items()}

# ---------------------------------------------------------------------------
# 2) 主类目叶子与三站点映射规则。cond 表示一对多条件分支。
# ---------------------------------------------------------------------------
def r1(target, note=""):
    return {"type": "一对一", "support": True, "target": target, "note": note}

def rm(target, merge_note):
    return {"type": "多对一", "support": True, "target": target, "note": merge_note}

def rc(attr, branches, note=""):
    return {"type": "一对多", "support": True, "cond_attr": attr, "branches": branches, "note": note}

def unsupported(reason):
    return {"type": "不支持", "support": False, "target": None, "note": reason}

L_DIAP_DAY = "消耗品>纸尿裤>日用纸尿裤"
L_TRAIN = "消耗品>纸尿裤>拉拉裤"
L_FORMULA = "喂养>婴幼儿配方奶粉"
L_BOTTLE = "喂养>奶瓶"
L_NIPPLE = "喂养>奶嘴"
L_SIPPY = "喂养>吸管杯"
L_WASH2 = "洗护>洗发沐浴二合一"
L_BODYWASH = "洗护>沐浴露"
L_CREAM = "洗护>护臀膏"
L_CLOTH = "玩具>布书"
L_EARLY = "玩具>早教机"
L_RAIN = "出行>婴儿车配件>婴儿车雨罩"
L_MOSQ = "出行>婴儿车配件>防蚊网"
L_SLEEP = "服饰>连体睡衣"

MASTER = {
    L_DIAP_DAY: {"group": "diaper", "rules": {US: r1("US-DIAP-DAY"), EU: r1("EU-DIAP-DAY"), TT: rm("TT-DIAPERS", "与拉拉裤合并")}},
    L_TRAIN: {"group": "diaper", "rules": {US: r1("US-DIAP-TRAIN"), EU: r1("EU-DIAP-TRAIN"), TT: rm("TT-DIAPERS", "与日用纸尿裤合并")}},
    L_FORMULA: {"group": "formula", "rules": {US: r1("US-FORMULA"), EU: r1("EU-FORMULA"), TT: unsupported("TikTok Shop US婴幼儿配方奶粉类目未开放，不得虚构节点")}},
    L_BOTTLE: {"group": "bottle", "rules": {
        US: rc("是否防胀气", {"Y": "US-BOTTLE-AC", "N": "US-BOTTLE-STD"}, "Amazon US按是否防胀气拆分"),
        EU: r1("EU-BOTTLE", "Amazon EU奶瓶合并"), TT: rm("TT-BOTTLES-ACC", "与奶嘴合并")}},
    L_NIPPLE: {"group": "nipple", "rules": {US: r1("US-NIPPLE"), EU: r1("EU-NIPPLE"), TT: rm("TT-BOTTLES-ACC", "与奶瓶合并")}},
    L_SIPPY: {"group": "sippy", "rules": {US: r1("US-SIPPY"), EU: r1("EU-SIPPY"), TT: r1("TT-SIPPY")}},
    L_WASH2: {"group": "wash", "rules": {US: r1("US-WASH-2IN1"), EU: r1("EU-WASH-2IN1"), TT: rm("TT-WASH", "与沐浴露合并")}},
    L_BODYWASH: {"group": "wash", "rules": {US: r1("US-BODY-WASH"), EU: r1("EU-BODY-WASH"), TT: rm("TT-WASH", "与洗发沐浴二合一合并")}},
    L_CREAM: {"group": "diaper_cream", "rules": {US: r1("US-DIAPER-CREAM"), EU: r1("EU-DIAPER-CREAM"), TT: r1("TT-DIAPER-CREAM")}},
    L_CLOTH: {"group": "cloth_book", "rules": {US: r1("US-CLOTH-BOOK"), EU: r1("EU-CLOTH-BOOK"), TT: r1("TT-BABY-BOOKS")}},
    L_EARLY: {"group": "early_learning", "rules": {US: r1("US-EARLY-LEARN"), EU: r1("EU-EARLY-LEARN"), TT: r1("TT-EDUCATIONAL-TOYS")}},
    L_RAIN: {"group": "rain_cover", "rules": {US: r1("US-RAIN-COVER"), EU: r1("EU-RAIN-COVER"), TT: rm("TT-STROLLER-ACC", "与防蚊网合并")}},
    L_MOSQ: {"group": "mosquito_net", "rules": {US: r1("US-MOSQ-NET"), EU: r1("EU-MOSQ-NET"), TT: rm("TT-STROLLER-ACC", "与婴儿车雨罩合并")}},
    L_SLEEP: {"group": "sleepsuit", "rules": {
        US: rc("产品形态", {"连体睡衣": "US-SLEEP-FOOTED", "防惊跳襁褓": "US-SLEEP-SWADDLE"}, "Amazon US按产品形态拆分"),
        EU: r1("EU-SLEEPWEAR", "Amazon EU睡衣合并"), TT: r1("TT-SLEEPWEAR", "TikTok睡衣合并")}},
}

# ---------------------------------------------------------------------------
# 3) SKU 主档。36个SKU、18个三站点、18个双站点，共90行批次挂载。
# ---------------------------------------------------------------------------
def diaper_attrs(month, size, weight, pieces, material="无香型"):
    d = {"适用月龄": month, "尺码": size, "单件净重": weight, "材质": material}
    if pieces is not None:
        d["包装片数"] = pieces
    return d

def sku_row(sku, name, leaf, attrs, targets):
    return {"sku": sku, "name": name, "leaf": leaf, "group": MASTER[leaf]["group"], "attrs": attrs, "targets": targets}

SKUS = [
    sku_row("NB-DAY-01", "柔薄日用纸尿裤NB装", L_DIAP_DAY, diaper_attrs("NB", "NB", "82g", None), [US, EU, TT]),
    sku_row("NB-DAY-02", "柔薄日用纸尿裤S装", L_DIAP_DAY, diaper_attrs("新生儿", "S", "91g", "52片"), [US, EU, TT]),
    sku_row("NB-DAY-03", "柔薄日用纸尿裤M装", L_DIAP_DAY, diaper_attrs("M", "M", "96g", "44片"), [US, TT]),
    sku_row("NB-TRAIN-01", "学步拉拉裤L装", L_TRAIN, diaper_attrs("L", "L", "105g", "36片"), [US, EU, TT]),
    sku_row("NB-TRAIN-02", "学步拉拉裤XL装", L_TRAIN, diaper_attrs("XL", "XL", "118g", "30片"), [EU, TT]),
    sku_row("FM-01", "婴幼儿配方奶粉1段", L_FORMULA, {"段位": "1段", "净含量": "800g", "适用月龄": "0-6月", "是否跨境保税": "Y", "母乳替代提示": "Y"}, [US, EU, TT]),
    sku_row("FM-02", "婴幼儿配方奶粉2段", L_FORMULA, {"段位": "2段", "净含量": "820g", "适用月龄": "6-12月", "是否跨境保税": "Y", "母乳替代提示": "N"}, [US, EU, TT]),
    sku_row("FM-03", "婴幼儿配方奶粉3段", L_FORMULA, {"段位": "3段", "净含量": "780g", "适用月龄": "12-36月", "是否跨境保税": "Y", "母乳替代提示": "N"}, [US, EU, TT]),
    sku_row("BF-AC-01", "PPSU防胀气奶瓶250ml", L_BOTTLE, {"容量": "250ml", "材质": "PPSU", "是否防胀气": "Y"}, [US, EU, TT]),
    sku_row("BF-STD-01", "PP标准奶瓶180ml", L_BOTTLE, {"容量": "180ml", "材质": "PP", "奶嘴流速": "慢流", "是否防胀气": "N"}, [US, EU]),
    sku_row("BF-AC-02", "玻璃防胀气奶瓶150ml", L_BOTTLE, {"容量": "150ml", "材质": "玻璃", "奶嘴流速": "慢流", "是否防胀气": "Y"}, [EU, TT]),
    sku_row("NP-01", "硅胶奶嘴0-3月两只装", L_NIPPLE, {"适用月龄": "0-3月", "流速": "慢流", "材质": "硅胶", "口径": "18mm"}, [US, EU, TT]),
    sku_row("NP-02", "硅胶奶嘴3-6月两只装", L_NIPPLE, {"适用月龄": "3-6月", "流速": "中流", "材质": "硅胶", "口径": "18mm"}, [US, TT]),
    sku_row("SC-01", "PPSU吸管杯260ml", L_SIPPY, {"容量": "260ml", "材质": "PPSU", "吸管材质": "硅胶", "适用月龄": "1岁+"}, [US, EU, TT]),
    sku_row("SC-02", "PP吸管杯200ml", L_SIPPY, {"容量": "200ml", "材质": "PP", "吸管材质": "PP", "适用月龄": "6月+"}, [US, EU]),
    sku_row("SC-03", "保温吸管杯300ml", L_SIPPY, {"容量": "300ml", "材质": "不锈钢", "吸管材质": "硅胶", "适用月龄": "2岁+"}, [EU, TT]),
    sku_row("WW-01", "氨基酸洗发沐浴二合一300ml", L_WASH2, {"容量": "300ml", "成分类型": "氨基酸", "适用月龄": "0月+"}, [US, EU, TT]),
    sku_row("WW-02", "无添加洗发沐浴二合一500ml", L_WASH2, {"容量": "500ml", "成分类型": "无添加", "适用月龄": "3月+", "是否含酒精": "N"}, [US, EU]),
    sku_row("BW-01", "低敏婴儿沐浴露300ml", L_BODYWASH, {"容量": "300ml", "成分类型": "低敏", "适用月龄": "0月+", "是否含酒精": "N"}, [US, EU]),
    sku_row("BW-02", "草本婴儿沐浴露500ml", L_BODYWASH, {"容量": "500ml", "成分类型": "草本", "适用月龄": "6月+", "是否含酒精": "N"}, [US, TT]),
    sku_row("DC-01", "氧化锌护臀膏50ml", L_CREAM, {"容量": "50ml", "含氧化锌": "Y", "适用月龄": "0月+"}, [US, EU, TT]),
    sku_row("DC-02", "日常护臀膏80ml", L_CREAM, {"容量": "80ml", "含氧化锌": "N", "适用月龄": "3月+"}, [US, EU]),
    sku_row("DC-03", "便携护臀膏30ml", L_CREAM, {"容量": "30ml", "含氧化锌": "Y", "适用月龄": "0月+"}, [EU, TT]),
    sku_row("CB-01", "森林动物布书", L_CLOTH, {"页数": "8页", "材质": "布书", "适用月龄": "0月+", "是否CPSIA认证": "Y", "是否CE认证": "Y"}, [US, EU, TT]),
    sku_row("CB-02", "海洋动物布书", L_CLOTH, {"页数": "10页", "材质": "布书", "适用月龄": "3月+", "是否CPSIA认证": "Y", "是否CE认证": "Y"}, [US, TT]),
    sku_row("CB-03", "数字启蒙布书", L_CLOTH, {"页数": "12", "材质": "布书", "适用月龄": "6月+", "是否CPSIA认证": "Y", "是否CE认证": "Y"}, [EU, TT]),
    sku_row("ET-01", "双语早教学习机", L_EARLY, {"功能": "点读", "屏幕尺寸": "5.5inch", "适用年龄": "1岁+", "是否含小零件": "N", "是否含电池": "Y", "电池类型": "充电锂电", "是否CPSIA认证": "Y", "是否CE认证": "Y"}, [US, EU, TT]),
    sku_row("ET-02", "点读早教故事机", L_EARLY, {"功能": "点读+跟读", "适用年龄": "6月+", "是否含小零件": "N", "是否含电池": "Y", "电池类型": "AA", "是否CPSIA认证": "Y", "是否CE认证": "Y"}, [US, EU, TT]),
    sku_row("ET-03", "便携早教卡片机", L_EARLY, {"功能": "点读", "屏幕尺寸": "4.0inch", "适用年龄": "3岁+", "是否含小零件": "N", "是否含电池": "Y", "电池类型": "AAA", "是否CPSIA认证": "Y", "是否CE认证": "Y"}, [US, EU]),
    sku_row("RC-01", "通用婴儿车雨罩", L_RAIN, {"适配车型": "通用", "材质": "TPU"}, [US, EU, TT]),
    sku_row("RC-02", "BB-1000专用雨罩", L_RAIN, {"适配车型": "BB-1000", "材质": "牛津布", "防水等级": "3000mm"}, [EU, TT]),
    sku_row("MN-01", "通用婴儿车防蚊网", L_MOSQ, {"适配车型": "通用", "网眼密度": "120目", "材质": "涤纶"}, [US, EU, TT]),
    sku_row("MN-02", "BB-1100专用防蚊网", L_MOSQ, {"适配车型": "BB-1100", "网眼密度": "100目", "材质": "尼龙"}, [US, EU]),
    sku_row("SL-FOOT-01", "纯棉连体睡衣66码", L_SLEEP, {"尺码": "S", "材质": "纯棉", "适用月龄": "3月+", "产品形态": "连体睡衣"}, [US, EU, TT]),
    sku_row("SL-FOOT-02", "竹纤维连体睡衣73码", L_SLEEP, {"尺码": "M", "材质": "竹纤维", "适用月龄": "6月+", "产品形态": "连体睡衣"}, [US, EU, TT]),
    sku_row("SL-SWAD-01", "新生儿防惊跳襁褓睡袋", L_SLEEP, {"尺码": "NB", "材质": "纯棉", "适用月龄": "0月+", "产品形态": "防惊跳襁褓", "束缚方式": "魔术贴"}, [US, EU]),
]

# ---------------------------------------------------------------------------
# 4) 当前批次挂载导出。先按规则生成正确挂载，再注入18行确定性缺陷。
# ---------------------------------------------------------------------------
def rule_for(leaf, site):
    return MASTER[leaf]["rules"][site]

def expected_node(sku, site):
    rule = rule_for(sku["leaf"], site)
    if not rule["support"]:
        return None
    if rule["type"] == "一对多":
        key = sku["attrs"].get(rule["cond_attr"], "")
        return rule["branches"].get(key)
    return rule["target"]

DEFECT_PATHS = {
    ("FM-01", TT): "Baby & Maternity>Feeding>Baby Formula",
    ("FM-02", TT): "Baby & Maternity>Feeding>Baby Formula",
    ("FM-03", TT): "Baby & Maternity>Feeding>Baby Formula",
    ("ET-01", EU): BY_ID["EU-EARLY-LEARN-OLD"]["path"],
    ("SL-FOOT-01", US): BY_ID["US-SLEEP-FOOTED-OLD"]["path"],
    ("NB-DAY-03", US): "Baby Products>Diapering>Diapers",
    ("BF-AC-02", EU): "Baby Products>Feeding",
    ("RC-02", TT): "Baby & Maternity>Gear",
    ("BF-AC-01", US): BY_ID["US-BOTTLE-STD"]["path"],
    ("BF-STD-01", US): BY_ID["US-BOTTLE-AC"]["path"],
    ("SL-FOOT-02", US): BY_ID["US-SLEEP-SWADDLE"]["path"],
    ("SL-SWAD-01", US): BY_ID["US-SLEEP-FOOTED"]["path"],
    ("NB-TRAIN-01", TT): BY_ID["TT-TRAINING-PANTS-LEGACY"]["path"],
    ("MN-01", TT): BY_ID["TT-MOSQ-NET-DETAIL"]["path"],
    ("NB-DAY-02", EU): BY_ID["EU-DIAP-TRAIN"]["path"],
    ("SC-01", US): BY_ID["US-BOTTLE-STD"]["path"],
    ("CB-02", TT): BY_ID["TT-EDUCATIONAL-TOYS"]["path"],
    ("BW-01", EU): BY_ID["EU-WASH-2IN1"]["path"],
}
assert len(DEFECT_PATHS) == 18

STAGING = []
row_no = 0
for sku in SKUS:
    for site in sku["targets"]:
        row_no += 1
        exp_id = expected_node(sku, site)
        correct_path = BY_ID[exp_id]["path"] if exp_id else ""
        cur_path = DEFECT_PATHS.get((sku["sku"], site), correct_path)
        node = BY_PATH.get((site, cur_path))
        STAGING.append({
            "row_no": row_no, "sku": sku["sku"], "site": site, "current_node_id": node["node_id"] if node else "",
            "current_path": cur_path, "expected_node_id": exp_id or "", "expected_path": correct_path,
            "action": "upsert", "source": "跨境类目同步批次导出", "batch": BATCH,
        })
assert len(STAGING) == 90

# ---------------------------------------------------------------------------
# 5) 属性模板。req: 必填/选填；cond 条件必填。单位校验可用正则复算。
# ---------------------------------------------------------------------------
def a(name, req, kind, allowed, note=""):
    return {"attr": name, "req": req, "kind": kind, "allowed": allowed, "note": note}

ATTRS = {
    "diaper": [a("适用月龄", "必填", "enum", "NB/S/M/L/XL"), a("尺码", "必填", "enum", "NB/NB+/S/M/L/XL"), a("单件净重", "必填", "unit", "g"), a("包装片数", "必填", "unit", "片"), a("材质", "必填", "enum", "无香型/淡香型/草本型")],
    "formula": [a("段位", "必填", "enum", "1段/2段/3段"), a("净含量", "必填", "unit", "g"), a("适用月龄", "必填", "enum", "0-6月/6-12月/12-36月"), a("是否跨境保税", "必填", "enum", "Y/N")],
    "bottle": [a("容量", "必填", "enum", "150ml/180ml/250ml/300ml"), a("材质", "必填", "enum", "PPSU/PP/玻璃/硅胶"), a("奶嘴流速", "必填", "enum", "慢流/中流/快流"), a("是否防胀气", "必填", "enum", "Y/N")],
    "nipple": [a("适用月龄", "必填", "enum", "0-3月/3-6月/6月+"), a("流速", "必填", "enum", "慢流/中流/快流"), a("材质", "必填", "enum", "硅胶/乳胶"), a("口径", "必填", "unit", "mm")],
    "sippy": [a("容量", "必填", "enum", "150ml/200ml/250ml/300ml"), a("材质", "必填", "enum", "PP/PPSU/不锈钢/硅胶"), a("吸管材质", "必填", "enum", "PP/硅胶/不锈钢"), a("适用月龄", "必填", "enum", "6月+/1岁+/2岁+")],
    "wash": [a("容量", "必填", "unit", "ml"), a("成分类型", "必填", "enum", "无硅油/氨基酸/草本/无添加/低敏"), a("适用月龄", "必填", "enum", "0月+/3月+/6月+"), a("是否含酒精", "必填", "enum", "Y/N")],
    "diaper_cream": [a("容量", "必填", "unit", "ml"), a("含氧化锌", "必填", "enum", "Y/N"), a("适用月龄", "必填", "enum", "0月+/3月+/6月+")],
    "cloth_book": [a("页数", "必填", "unit", "页"), a("材质", "必填", "enum", "布书/纸板书/洞洞书"), a("适用月龄", "必填", "enum", "0月+/3月+/6月+")],
    "early_learning": [a("功能", "必填", "enum", "点读/跟读/点读+跟读/双语"), a("屏幕尺寸", "必填", "unit", "inch"), a("适用年龄", "必填", "enum", "6月+/1岁+/3岁+"), a("是否含小零件", "必填", "enum", "Y/N"), a("是否含电池", "必填", "enum", "Y/N")],
    "rain_cover": [a("适配车型", "必填", "enum", "BB-1000/BB-1100/通用"), a("材质", "必填", "enum", "涤纶/牛津布/TPU"), a("防水等级", "必填", "unit", "mm")],
    "mosquito_net": [a("适配车型", "必填", "enum", "BB-1000/BB-1100/通用"), a("网眼密度", "必填", "unit", "目"), a("材质", "必填", "enum", "涤纶/尼龙")],
    "sleepsuit": [a("尺码", "必填", "enum", "NB/S/M/L/XL"), a("材质", "必填", "enum", "纯棉/竹纤维/莫代尔"), a("适用月龄", "必填", "enum", "0月+/3月+/6月+"), a("产品形态", "必填", "enum", "连体睡衣/防惊跳襁褓")],
}
SITE_EXTRA = {
    ("cloth_book", US): [a("是否CPSIA认证", "必填", "enum", "Y/N", "美国儿童产品证书字段")],
    ("early_learning", US): [a("是否CPSIA认证", "必填", "enum", "Y/N", "美国儿童产品证书字段")],
    ("cloth_book", EU): [a("是否CE认证", "必填", "enum", "Y/N", "欧盟玩具合规字段")],
    ("early_learning", EU): [a("是否CE认证", "必填", "enum", "Y/N", "欧盟玩具合规字段")],
    ("sleepsuit", EU): [a("阻燃等级", "选填", "enum", "无/低/中", "站点差异化选填")],
}
COND_ATTRS = [
    {"group": "formula", "when_attr": "段位", "when_value": "1段", "attr": "母乳替代提示", "kind": "enum", "allowed": "Y/N"},
    {"group": "early_learning", "when_attr": "是否含电池", "when_value": "Y", "attr": "电池类型", "kind": "enum", "allowed": "AAA/AA/充电锂电/无"},
    {"group": "sleepsuit", "when_attr": "产品形态", "when_value": "防惊跳襁褓", "attr": "束缚方式", "kind": "enum", "allowed": "魔术贴/拉链/按扣"},
]

def valid_value(kind, allowed, value):
    if value is None or value == "":
        return False
    if kind == "enum":
        return value in allowed.split("/")
    if kind == "unit":
        return bool(re.match(rf"^\d+(\.\d+)?{re.escape(allowed)}$", str(value)))
    return True

def validate_attrs(sku, site):
    issues = []
    specs = list(ATTRS[sku["group"]]) + list(SITE_EXTRA.get((sku["group"], site), []))
    for spec in specs:
        if spec["req"] != "必填":
            continue
        v = sku["attrs"].get(spec["attr"], "")
        if v == "":
            issues.append({"code": "A1", "type": "必填属性缺失", "attr": spec["attr"], "value": "", "expected": spec["allowed"]})
        elif not valid_value(spec["kind"], spec["allowed"], v):
            issues.append({"code": "A2", "type": "属性值不规范", "attr": spec["attr"], "value": v, "expected": spec["allowed"]})
    for c in COND_ATTRS:
        if c["group"] == sku["group"] and sku["attrs"].get(c["when_attr"]) == c["when_value"]:
            v = sku["attrs"].get(c["attr"], "")
            if v == "":
                issues.append({"code": "A1", "type": "条件必填属性缺失", "attr": c["attr"], "value": "", "expected": c["allowed"]})
            elif not valid_value(c["kind"], c["allowed"], v):
                issues.append({"code": "A2", "type": "条件必填属性值不规范", "attr": c["attr"], "value": v, "expected": c["allowed"]})
    return issues

# ---------------------------------------------------------------------------
# 6) 映射缺陷识别。主缺陷只取一个，优先级与附件05错误码一致。
# ---------------------------------------------------------------------------
ERRDEF = {
    "C1": ("非叶子节点挂载", "P0", "隔离后修正到叶子"),
    "C2": ("停用节点挂载", "P0", "隔离后改挂 replaced_by 节点"),
    "C3": ("近义叶子错挂", "P1", "隔离后按获批映射修正"),
    "C4": ("一对多条件分支错误", "P1", "按条件属性重新分支"),
    "C5": ("多对一合并误拆", "P1", "回到合并叶子，不保留遗留细颗粒节点"),
    "C6": ("目标站点不支持", "P0", "取消该站点行，不得虚构类目"),
}
LEGACY_OVERSPLIT = {"TT-TRAINING-PANTS-LEGACY", "TT-MOSQ-NET-DETAIL"}

def detect_mapping(row, sku):
    rule = rule_for(sku["leaf"], row["site"])
    if not rule["support"]:
        return "C6"
    node = BY_PATH.get((row["site"], row["current_path"]))
    if node is None:
        return "C3"
    if node["status"] != "active":
        return "C2"
    if not node["is_leaf"]:
        return "C1"
    exp = row["expected_node_id"]
    cur = node["node_id"]
    if cur == exp:
        return ""
    if rule["type"] == "一对多" and cur in set(rule["branches"].values()):
        return "C4"
    if rule["type"] == "多对一" and cur in LEGACY_OVERSPLIT:
        return "C5"
    return "C3"

SKU_BY_ID = {s["sku"]: s for s in SKUS}
for row in STAGING:
    sku = SKU_BY_ID[row["sku"]]
    row["map_code"] = detect_mapping(row, sku)
    row["map_type"] = ERRDEF[row["map_code"]][0] if row["map_code"] else "通过"
    row["attr_issues"] = validate_attrs(sku, row["site"])
    row["attr_codes"] = sorted({i["code"] for i in row["attr_issues"]})
    rule = rule_for(sku["leaf"], row["site"])
    row["cardinality"] = rule["type"]
    if row["map_code"] == "C6":
        row["cat_action"] = "取消站点行"
    elif row["map_code"]:
        row["cat_action"] = "修正后重提"
    else:
        row["cat_action"] = "保留原挂载"
    if any(i["code"] == "A1" for i in row["attr_issues"]):
        row["attr_action"] = "补齐必填/条件必填"
    elif row["attr_issues"]:
        row["attr_action"] = "修正属性值"
    else:
        row["attr_action"] = "通过"
    row["publish_decision"] = "可发布" if not row["map_code"] and not row["attr_issues"] else "隔离"
    row["rollback_path"] = row["current_path"] if row["map_code"] and row["map_code"] != "C6" else ""

# ---------------------------------------------------------------------------
# 7) 统计汇总。所有数字从 STAGING / SKU / 映射规则明细重算。
# ---------------------------------------------------------------------------
def pct(x, total):
    return f"{x}/{total}={x/total*100:.1f}%"

map_rows = [r for r in STAGING if r["map_code"]]
attr_rows = [r for r in STAGING if r["attr_issues"]]
bad_rows = [r for r in STAGING if r["publish_decision"] == "隔离"]
clean_rows = [r for r in STAGING if r["publish_decision"] == "可发布"]
map_skus = sorted({r["sku"] for r in map_rows})
attr_skus = sorted({r["sku"] for r in attr_rows})
bad_skus = sorted({r["sku"] for r in bad_rows})
clean_skus = sorted(set(SKU_BY_ID) - set(bad_skus))
missing_skus = sorted({r["sku"] for r in attr_rows if any(i["code"] == "A1" for i in r["attr_issues"])})
invalid_skus = sorted({r["sku"] for r in attr_rows if any(i["code"] == "A2" for i in r["attr_issues"])})
corrected_rows = [r for r in map_rows if r["map_code"] != "C6"]
cancel_rows = [r for r in map_rows if r["map_code"] == "C6"]
err_counter = Counter(r["map_code"] for r in map_rows)
attr_row_counter = Counter()
for r in attr_rows:
    for c in r["attr_codes"]:
        attr_row_counter[c] += 1

map_cells = [(leaf, site) for leaf in MASTER for site in SITES]
card_counter = Counter(MASTER[leaf]["rules"][site]["type"] for leaf, site in map_cells)
rule_row_count = sum(len(rule["branches"]) if rule["type"] == "一对多" else 1 for leaf in MASTER for rule in MASTER[leaf]["rules"].values())

# GTIN：697 + 厂商4位 + 商品5位组成前12位，第13位按EAN-13权重1/3计算。
def ean13(base12):
    assert len(base12) == 12 and base12.isdigit()
    total = sum(int(ch) * (1 if i % 2 == 0 else 3) for i, ch in enumerate(base12))
    return base12 + str((10 - total % 10) % 10)

def ean13_valid(code):
    return len(code) == 13 and ean13(code[:12]) == code

for i, sku in enumerate(SKUS, 1):
    sku["gtin"] = ean13(f"6974010{i:05d}")
    sku["gtin_valid"] = ean13_valid(sku["gtin"])
gtin_valid_count = sum(1 for s in SKUS if s["gtin_valid"])

stats = {
    "tid": TID, "batch": BATCH, "mapping_version": VERSION,
    "sku_count": len(SKUS), "site_count": len(SITES), "staging_rows": len(STAGING),
    "target_all3_skus": sum(1 for s in SKUS if len(s["targets"]) == 3),
    "target_2site_skus": sum(1 for s in SKUS if len(s["targets"]) == 2),
    "rule_rows": rule_row_count, "mapping_cells": len(map_cells),
    "one_to_one_cells": card_counter["一对一"], "one_to_many_cells": card_counter["一对多"],
    "many_to_one_cells": card_counter["多对一"], "unsupported_cells": card_counter["不支持"],
    "mapping_defect_rows": len(map_rows), "mapping_defect_rows_pct": pct(len(map_rows), len(STAGING)),
    "mapping_defect_skus": len(map_skus), "mapping_defect_skus_pct": pct(len(map_skus), len(SKUS)),
    "correct_mapping_rows": len(STAGING) - len(map_rows), "correct_mapping_rows_pct": pct(len(STAGING) - len(map_rows), len(STAGING)),
    "defect_counts": {c: err_counter.get(c, 0) for c in ["C1", "C2", "C3", "C4", "C5", "C6"]},
    "attribute_defect_rows": len(attr_rows), "attribute_defect_rows_pct": pct(len(attr_rows), len(STAGING)),
    "attribute_defect_skus": len(attr_skus), "attribute_defect_skus_pct": pct(len(attr_skus), len(SKUS)),
    "missing_required_skus": len(missing_skus), "invalid_value_skus": len(invalid_skus),
    "a1_rows": attr_row_counter["A1"], "a2_rows": attr_row_counter["A2"],
    "isolated_rows": len(bad_rows), "isolated_rows_pct": pct(len(bad_rows), len(STAGING)),
    "publishable_rows": len(clean_rows), "publishable_rows_pct": pct(len(clean_rows), len(STAGING)),
    "any_defect_skus": len(bad_skus), "any_defect_skus_pct": pct(len(bad_skus), len(SKUS)),
    "clean_skus": len(clean_skus), "clean_skus_pct": pct(len(clean_skus), len(SKUS)),
    "category_correction_rows": len(corrected_rows), "cancel_site_rows": len(cancel_rows), "rollback_rows": len(corrected_rows),
    "gtin_valid_count": gtin_valid_count,
    "defect_sku_examples": {
        "C1": sorted(r["sku"] for r in map_rows if r["map_code"] == "C1"),
        "C2": sorted(r["sku"] for r in map_rows if r["map_code"] == "C2"),
        "C3": sorted(r["sku"] for r in map_rows if r["map_code"] == "C3"),
        "C4": sorted(r["sku"] for r in map_rows if r["map_code"] == "C4"),
        "C5": sorted(r["sku"] for r in map_rows if r["map_code"] == "C5"),
        "C6": sorted(r["sku"] for r in map_rows if r["map_code"] == "C6"),
    },
    "missing_required_sku_list": missing_skus,
    "invalid_value_sku_list": invalid_skus,
}

# 结构性自洽断言，防止数据表被改坏后仍产出。
assert stats["target_all3_skus"] * 3 + stats["target_2site_skus"] * 2 == stats["staging_rows"]
assert sum(stats["defect_counts"].values()) == stats["mapping_defect_rows"]
assert stats["category_correction_rows"] + stats["cancel_site_rows"] == stats["mapping_defect_rows"]
assert stats["publishable_rows"] + stats["isolated_rows"] == stats["staging_rows"]
assert stats["one_to_one_cells"] + stats["one_to_many_cells"] + stats["many_to_one_cells"] + stats["unsupported_cells"] == stats["mapping_cells"]
assert gtin_valid_count == len(SKUS)

# ---------------------------------------------------------------------------
# 8) 写附件与交付物。
# ---------------------------------------------------------------------------
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = Font(italic=True, size=9, color="555555")
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

def save_wb(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, payload in sheets:
        ws = wb.create_sheet(name[:31])
        write_sheet(ws, *payload)
    wb.save(path)
    print(path)

# 附件01：SKU主档 + 批次挂载导出 + GTIN校验。
attr_cols = sorted({k for s in SKUS for k in s["attrs"]})
main_headers = ["SKU", "商品名称", "品牌", "主类目叶子", "商品组", "GTIN", "目标站点数", "目标站点"] + attr_cols
main_rows = [[s["sku"], s["name"], "棉朵BloomBaby", s["leaf"], s["group"], s["gtin"], len(s["targets"]), "；".join(s["targets"])] + [s["attrs"].get(c, "") for c in attr_cols] for s in SKUS]
stage_headers = ["行号", "批次", "SKU", "站点", "当前节点ID", "当前类目路径", "批次动作", "来源"]
stage_rows = [[r["row_no"], r["batch"], r["sku"], r["site"], r["current_node_id"], r["current_path"], r["action"], r["source"]] for r in STAGING]
gtin_rows = []
for s in SKUS:
    base12 = s["gtin"][:12]
    weighted = sum(int(ch) * (1 if i % 2 == 0 else 3) for i, ch in enumerate(base12))
    gtin_rows.append([s["sku"], base12, weighted, s["gtin"][-1], "通过" if s["gtin_valid"] else "失败"])
save_wb(os.path.join(ATT, "附件01_跨境主档商品清单.xlsx"), [
    ("SKU主档", ("跨境主档商品清单（36个SKU；空单元格表示该属性不适用或未采集）", main_headers, main_rows, [14, 24, 16, 30, 16, 16, 12, 36] + [14] * len(attr_cols))),
    ("批次挂载导出", (f"{BATCH}批次挂载导出（90行=18个三站点SKU×3+18个双站点SKU×2）", stage_headers, stage_rows, [8, 14, 14, 16, 18, 70, 12, 24])),
    ("GTIN校验", ("EAN-13校验位复算：前12位从左到右权重1/3交替，校验位=(10-加权和 mod 10) mod 10", ["SKU", "前12位", "加权和", "校验位", "结果"], gtin_rows, [14, 18, 12, 10, 10])),
])

# 附件02：三站点类目树。
tree_rows = []
for n in sorted(TREE.values(), key=lambda x: (SITES.index(x["site"]), x["path"])):
    tree_rows.append([n["site"], n["node_id"], n["path"], n["parent_path"], n["depth"], "Y" if n["is_leaf"] else "N", n["status"], n["replaced_by"], n["note"]])
leaf_rows = [[n["site"], n["node_id"], n["path"], n["depth"], n["note"]] for n in sorted(TREE.values(), key=lambda x: (SITES.index(x["site"]), x["path"])) if n["is_leaf"] and n["status"] == "active"]
diff_rows = []
for site in SITES:
    ns = [n for n in TREE.values() if n["site"] == site]
    diff_rows.append([site, len(ns), sum(1 for n in ns if n["is_leaf"]), sum(1 for n in ns if n["status"] == "deprecated"), {
        US: "奶瓶与睡衣按条件拆成细叶子；存在US专有一步到位叶子",
        EU: "奶瓶、睡衣等使用合并叶子；部分英文路径与US不一致",
        TT: "类目颗粒最粗，纸尿裤/喂哺配件/洗沐/婴儿车配件大量合并；奶粉未开放",
    }[site]])
save_wb(os.path.join(ATT, "附件02_三站点类目树与节点状态.xlsx"), [
    ("类目节点", ("三站点类目树节点全集；is_leaf=N不得作为刊登挂载节点", ["站点", "节点ID", "类目路径", "父级路径", "层级", "是否叶子", "状态", "替代节点", "备注"], tree_rows, [16, 18, 72, 60, 8, 10, 12, 16, 34])),
    ("活跃叶子索引", ("仅active且is_leaf=Y的节点可作为获批挂载终点", ["站点", "节点ID", "类目路径", "层级", "备注"], leaf_rows, [16, 18, 76, 8, 40])),
    ("站点差异摘要", ("三站点类目树颗粒度差异是差异适配的核心输入", ["站点", "节点数", "叶子数", "停用节点数", "结构差异说明"], diff_rows, [16, 10, 10, 12, 80])),
])

# 附件03：映射规则。
rule_rows = []
seq = 0
for leaf in MASTER:
    for site in SITES:
        rule = MASTER[leaf]["rules"][site]
        branches = rule.get("branches") or {"": rule.get("target")}
        for cond, target in branches.items():
            seq += 1
            tid = target or ""
            rule_rows.append([f"XM-{seq:03d}", leaf, MASTER[leaf]["group"], site, rule["type"], "Y" if rule["support"] else "N", rule.get("cond_attr", ""), cond, tid, BY_ID[tid]["path"] if tid else "", VERSION, EFFECTIVE, "类目运营专员→商品主数据专员→跨境平台运营", rule["note"]])
type_rows = [
    ["一对一", stats["one_to_one_cells"], "一个主类目叶子在目标站点只有一个获批叶子节点"],
    ["一对多", stats["one_to_many_cells"], "一个主类目叶子按条件属性拆到多个站点叶子；本题Amazon US奶瓶与睡衣"],
    ["多对一", stats["many_to_one_cells"], "多个主类目叶子合并到同一个站点叶子；本题TikTok粗颗粒合并"],
    ["不支持", stats["unsupported_cells"], "目标站点无获批叶子，必须取消站点行，不得虚构节点"],
]
save_wb(os.path.join(ATT, "附件03_主类目到站点映射规则.xlsx"), [
    ("映射规则", (f"获批映射版本{VERSION}；规则行{rule_row_count}行，条件分支逐行列示", ["规则ID", "主类目叶子", "商品组", "站点", "映射类型", "支持站点", "条件属性", "条件值", "目标节点ID", "目标类目路径", "版本", "生效窗口", "审批链", "备注"], rule_rows, [10, 34, 16, 16, 12, 10, 14, 14, 18, 72, 16, 22, 38, 42])),
    ("规则类型说明", ("映射类型按主类目×站点单元统计；一对多条件分支在映射规则表逐行展开", ["映射类型", "主类目×站点单元数", "判定口径"], type_rows, [14, 18, 90])),
    ("版本审批", ("类目映射版本留痕；版本外映射不得进入批次执行", ["版本", "生效窗口", "审批链", "批次", "状态"], [[VERSION, EFFECTIVE, "类目运营专员→商品主数据专员→跨境平台运营", BATCH, "已批准"]], [16, 22, 44, 16, 12])),
])

# 附件04：属性模板。
tpl_rows = []
for group, specs in ATTRS.items():
    leaves = [leaf for leaf, d in MASTER.items() if d["group"] == group]
    for site in SITES:
        for spec in specs + SITE_EXTRA.get((group, site), []):
            tpl_rows.append(["；".join(leaves), group, site, spec["attr"], spec["req"], "", spec["kind"], spec["allowed"], spec["note"]])
for c in COND_ATTRS:
    leaves = [leaf for leaf, d in MASTER.items() if d["group"] == c["group"]]
    for site in SITES:
        tpl_rows.append(["；".join(leaves), c["group"], site, c["attr"], "条件必填", f"当{c['when_attr']}={c['when_value']}", c["kind"], c["allowed"], "条件触发后必须采集"])
rules_rows = [
    ["enum", "值必须精确等于允许枚举之一；组合枚举只在模板显式允许时使用", "慢流/中流/快流"],
    ["unit", "必须为数值+规定单位，不得缺单位或改用中文单位", "5.5inch合法；5.5英寸不合法"],
    ["必填", "空值即A1，行级隔离", "包装片数为空"],
    ["选填", "不阻断发布；若填写仍需符合枚举/单位", "阻燃等级"],
    ["条件必填", "条件触发后按必填处理", "是否含电池=Y时电池类型必填"],
]
save_wb(os.path.join(ATT, "附件04_类目差异属性模板.xlsx"), [
    ("属性模板", ("模板按主类目商品组×站点列示；必填/选填/条件必填三类口径完整保留", ["适用主类目", "商品组", "站点", "属性", "要求类型", "触发条件", "值类型", "允许值/单位", "备注"], tpl_rows, [48, 16, 16, 18, 12, 24, 10, 36, 34])),
    ("属性规范总则", ("属性核验只依据本附件，不凭常识补值", ["值类型/要求", "校验口径", "示例"], rules_rows, [18, 76, 48])),
])

# 附件05：适配规则、批次控制与回滚模板。
xcat_rows = [
    ["XCAT-001", "主档叶子唯一", "每个SKU只保留一个主类目叶子；跨站适配不得改主档叶子", "P0"],
    ["XCAT-002", "节点存在且active", "目标节点必须存在于附件02且status=active", "P0"],
    ["XCAT-003", "必须挂叶子", "is_leaf=N节点不得作为刊登挂载终点", "P0"],
    ["XCAT-004", "一对一精确映射", "一对一规则只允许获批目标节点", "P1"],
    ["XCAT-005", "一对多条件拆分", "按条件属性选择分支；条件缺失或分支错用均隔离", "P1"],
    ["XCAT-006", "多对一合并", "多对一规则必须挂合并叶子，不得回退遗留细颗粒节点", "P1"],
    ["XCAT-007", "站点支持性", "目标站点不支持时取消站点行，不得虚构节点", "P0"],
    ["XCAT-008", "属性模板联动", "必填与条件必填缺失为A1；枚举/单位不规范为A2", "P0/P1"],
    ["XCAT-009", "错误行隔离", "任一类目或属性缺陷行不得进入执行批次，先入隔离队列", "P0"],
    ["XCAT-010", "回滚闭环", "每个修正后重提行必须保留原路径、回滚路径、责任人和生效窗口", "P0"],
    ["XCAT-011", "GTIN校验", "EAN-13校验位不通过的行不得进入跨境批次", "P0"],
]
err_rows = []
for code in ["C1", "C2", "C3", "C4", "C5", "C6"]:
    name, pri, action = ERRDEF[code]
    err_rows.append([code, name, pri, stats["defect_counts"][code], action, "；".join(stats["defect_sku_examples"][code])])
err_rows += [
    ["A1", "必填/条件必填属性缺失", "P0", stats["a1_rows"], "补齐属性后重提", "；".join(missing_skus)],
    ["A2", "属性值不规范", "P1", stats["a2_rows"], "修正枚举/单位后重提", "；".join(invalid_skus)],
]
batch_rows = [
    ["批次ID", BATCH], ["批次日期", "2026-03-18"], ["映射版本", VERSION], ["输入行数", stats["staging_rows"]],
    ["生效时间窗", "2026-03-20 10:00~12:00 CST"], ["审批链", "类目运营专员→商品主数据专员→跨境平台运营"],
    ["隔离队列", "Q-XB-20260318"], ["回滚窗口", "生效后24小时内可回滚"], ["回滚责任", "商品主数据专员"],
]
rollback_rows = [["回滚行ID", "SKU", "站点", "执行后路径", "回滚路径", "回滚令牌", "责任人", "生效窗口"]]
for i, r in enumerate(corrected_rows, 1):
    rollback_rows.append([f"RB-{i:03d}", r["sku"], r["site"], r["expected_path"], r["current_path"], f"RBK-{BATCH}-{i:03d}", "商品主数据专员", "2026-03-20 10:00~2026-03-21 10:00"])
save_wb(os.path.join(ATT, "附件05_差异适配规则与SOP.xlsx"), [
    ("适配规则", ("跨境多站点差异适配规则XCAT-001~011", ["规则ID", "规则名", "判定口径", "优先级"], xcat_rows, [12, 20, 92, 12])),
    ("错误码与处置", ("错误行计数由附件01批次挂载导出与附件02~04联算得到", ["错误码", "错误类型", "优先级", "行数", "处置", "涉及SKU"], err_rows, [10, 28, 10, 10, 52, 70])),
    ("批次控制", ("批次执行、审批、隔离和回滚控制参数", ["控制项", "值"], batch_rows, [20, 80])),
    ("回滚模板", (f"修正后重提行{len(corrected_rows)}行；每行保留执行后路径与原路径", rollback_rows[0], rollback_rows[1:], [12, 14, 16, 72, 72, 22, 18, 34])),
])

# 交付物。
summary_rows = [
    ["SKU总数", stats["sku_count"], "附件01 SKU主档"],
    ["批次挂载行", stats["staging_rows"], "18个三站点SKU×3+18个双站点SKU×2=90"],
    ["映射规则行", stats["rule_rows"], f"一对一{stats['one_to_one_cells']}单元+一对多4分支行+多对一{stats['many_to_one_cells']}单元+不支持{stats['unsupported_cells']}单元"],
    ["类目缺陷行", stats["mapping_defect_rows"], stats["mapping_defect_rows_pct"]],
    ["类目缺陷SKU", stats["mapping_defect_skus"], stats["mapping_defect_skus_pct"]],
    ["属性缺陷行", stats["attribute_defect_rows"], stats["attribute_defect_rows_pct"]],
    ["属性缺陷SKU", stats["attribute_defect_skus"], stats["attribute_defect_skus_pct"]],
    ["隔离行", stats["isolated_rows"], stats["isolated_rows_pct"]],
    ["可发布行", stats["publishable_rows"], stats["publishable_rows_pct"]],
    ["任一缺陷SKU", stats["any_defect_skus"], stats["any_defect_skus_pct"]],
    ["干净SKU", stats["clean_skus"], stats["clean_skus_pct"]],
    ["修正后重提行", stats["category_correction_rows"], "均生成回滚令牌"],
    ["取消站点行", stats["cancel_site_rows"], "TikTok Shop US奶粉未开放"],
    ["GTIN通过", stats["gtin_valid_count"], f"{stats['gtin_valid_count']}/{stats['sku_count']}"],
]
matrix_rows = []
for r in STAGING:
    sku = SKU_BY_ID[r["sku"]]
    matrix_rows.append([r["row_no"], r["sku"], sku["name"], r["site"], sku["leaf"], r["cardinality"], r["current_path"], r["expected_path"] or "不支持", r["map_code"] or "OK", r["map_type"], "；".join(f"{i['code']}:{i['attr']}" for i in r["attr_issues"]) or "通过", r["cat_action"], r["attr_action"], r["publish_decision"], r["rollback_path"]])
sku_detail_rows = []
for sku in SKUS:
    rows = [r for r in STAGING if r["sku"] == sku["sku"]]
    sku_detail_rows.append([sku["sku"], sku["name"], sku["leaf"], "；".join(sku["targets"]), len(rows), "；".join(sorted({r["map_code"] for r in rows if r["map_code"]})) or "通过", "；".join(sorted({i["code"] for r in rows for i in r["attr_issues"]})) or "通过", sum(1 for r in rows if r["publish_decision"] == "隔离"), sum(1 for r in rows if r["publish_decision"] == "可发布"), "隔离" if any(r["publish_decision"] == "隔离" for r in rows) else "可发布"])
defect_stat_rows = []
for code in ["C1", "C2", "C3", "C4", "C5", "C6"]:
    defect_stat_rows.append([code, ERRDEF[code][0], stats["defect_counts"][code], pct(stats["defect_counts"][code], stats["staging_rows"]), len(stats["defect_sku_examples"][code]), "；".join(stats["defect_sku_examples"][code])])
defect_stat_rows += [
    ["A1", "必填/条件必填属性缺失", stats["a1_rows"], pct(stats["a1_rows"], stats["staging_rows"]), len(missing_skus), "；".join(missing_skus)],
    ["A2", "属性值不规范", stats["a2_rows"], pct(stats["a2_rows"], stats["staging_rows"]), len(invalid_skus), "；".join(invalid_skus)],
]
attr_fix_rows = []
for r in attr_rows:
    sku = SKU_BY_ID[r["sku"]]
    for issue in r["attr_issues"]:
        attr_fix_rows.append([r["row_no"], r["sku"], sku["name"], r["site"], issue["code"], issue["type"], issue["attr"], issue["value"] or "(空)", issue["expected"], r["attr_action"]])
iso_rows = []
for i, r in enumerate(bad_rows, 1):
    iso_rows.append([f"Q-{i:03d}", r["row_no"], r["sku"], r["site"], r["map_code"] or "-", "；".join(sorted({x["code"] for x in r["attr_issues"]})) or "-", r["cat_action"], r["attr_action"], r["rollback_path"] or "-", f"RBK-{BATCH}-{corrected_rows.index(r)+1:03d}" if r in corrected_rows else "不适用"])
recalc_rows = [
    ["R-01", "批次挂载行", f"{stats['target_all3_skus']}×3+{stats['target_2site_skus']}×2", stats["staging_rows"]],
    ["R-02", "类目缺陷行", "C1+C2+C3+C4+C5+C6", stats["mapping_defect_rows"]],
    ["R-03", "正确映射行", "批次挂载行-类目缺陷行", stats["correct_mapping_rows"]],
    ["R-04", "属性缺陷行", "A1行数+A2行数（同一行可同时有两类时需按行去重；本题无此类重叠）", stats["attribute_defect_rows"]],
    ["R-05", "隔离行", "类目缺陷行∪属性缺陷行", stats["isolated_rows"]],
    ["R-06", "可发布行", "批次挂载行-隔离行", stats["publishable_rows"]],
    ["R-07", "修正与取消闭环", "修正后重提行+取消站点行=类目缺陷行", f"{stats['category_correction_rows']}+{stats['cancel_site_rows']}={stats['mapping_defect_rows']}"],
    ["R-08", "映射规则行", "一对一单元+一对多分支行+多对一单元+不支持单元", stats["rule_rows"]],
]
save_wb(os.path.join(DEL, "棉朵BloomBaby跨境三站点类目差异适配决策表.xlsx"), [
    ("结论摘要", ("跨境三站点类目差异适配结论；所有指标可回表复算", ["指标", "数值", "口径/来源"], summary_rows, [24, 20, 86])),
    ("SKU适配明细", ("36个SKU逐行结论；任一站点或属性缺陷即整SKU隔离复盘", ["SKU", "商品名称", "主类目叶子", "目标站点", "站点行数", "类目缺陷码", "属性缺陷码", "隔离行数", "可发布行数", "SKU判定"], sku_detail_rows, [14, 26, 34, 42, 10, 24, 18, 10, 12, 12])),
    ("站点挂载矩阵", ("90行SKU×站点明细；当前路径、应配路径、缺陷、处置与回滚一一对应", ["行号", "SKU", "商品名称", "站点", "主类目叶子", "映射类型", "当前类目路径", "应配类目路径", "类目错误码", "类目错误类型", "属性问题", "类目处置", "属性处置", "发布判定", "回滚路径"], matrix_rows, [8, 14, 24, 16, 32, 12, 68, 68, 12, 24, 34, 16, 18, 12, 68])),
    ("缺陷统计", ("计数分母均为90个批次挂载行；SKU数按36个SKU去重", ["错误码", "错误类型", "行数", "行占比", "SKU数", "涉及SKU"], defect_stat_rows, [10, 28, 10, 16, 10, 76])),
    ("属性补齐清单", ("A1先补齐、A2修正枚举/单位；条件必填按触发条件核验", ["行号", "SKU", "商品名称", "站点", "错误码", "错误类型", "属性", "当前值", "允许值/单位", "处置"], attr_fix_rows, [8, 14, 24, 16, 10, 24, 18, 18, 34, 22])),
    ("隔离与回滚", ("任一缺陷行先入隔离队列Q-XB-20260318；类目修正行保留原路径作回滚路径", ["隔离ID", "行号", "SKU", "站点", "类目错误码", "属性错误码", "类目处置", "属性处置", "回滚路径", "回滚令牌"], iso_rows, [12, 8, 14, 16, 12, 14, 16, 18, 68, 24])),
    ("规则命中复算", ("关键算式索引；数字均由附件明细联算，不接受口头汇总", ["索引", "指标", "算式", "结果"], recalc_rows, [10, 24, 76, 20])),
])

with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print(json.dumps(stats, ensure_ascii=False, indent=2))
