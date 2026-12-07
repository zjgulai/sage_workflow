#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""豆包模拟作答阶段1：解析附件、逐SKU判定、缺陷计算、产出交付物。"""
import openpyxl, re, json, os
from collections import OrderedDict

BASE = "/Users/pray/project/xpert/answers/7705056991936384802"
ATT = os.path.join(BASE, "attachments")
OUT = os.path.join(BASE, "simulation")
TMP = os.path.join(BASE, "tmp")

# ---------- 解析附件02 ----------
wb2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_平台类目树与映射.xlsx"), data_only=True)
ws = wb2["本地类目树"]
local_nodes = {}   # path -> (level, is_leaf)
for r in ws.iter_rows(min_row=3, values_only=True):
    if not r[0]: continue
    local_nodes[r[0].strip()] = (r[1], str(r[2]).strip() == "是")
local_leaves = {p for p, (lv, leaf) in local_nodes.items() if leaf}

ws = wb2["平台类目树"]
plat_nodes = {}    # (site_group, path) -> is_leaf
plat_site_paths = {}
for r in ws.iter_rows(min_row=3, values_only=True):
    if not r[0]: continue
    site, path, leaf = r[0].strip(), r[1].strip(), str(r[2]).strip() == "是"
    plat_nodes[(site, path)] = leaf
    plat_site_paths.setdefault(site, set()).add(path)

ws = wb2["类目映射表"]
mapping = OrderedDict()  # local_leaf -> dict
for r in ws.iter_rows(min_row=3, values_only=True):
    if not r[0] or str(r[0]).startswith("本地类目叶子"): continue
    leaf = r[0].strip()
    mapping[leaf] = {
        "Amazon US": (r[1] or "").strip(),
        "Amazon EU": (r[2] or "").strip(),
        "TikTok Shop US": (r[3] or "").strip(),
        "Mercado Libre": (r[4] or "").strip(),
        "Shopify": (r[5] or "").strip(),
        "支持站点": (r[6] or "").strip(),
    }

# 平台节点 -> 本地叶子 反查（用于跨站一致性）
node2leaf = {}
for leaf, m in mapping.items():
    for site in ["Amazon US", "Amazon EU", "TikTok Shop US", "Mercado Libre"]:
        node = m[site]
        if node and not node.startswith("—"):
            node2leaf[(site, node)] = leaf
    # Shopify 节点=本地路径
    if m["Shopify"] and not m["Shopify"].startswith("—"):
        node2leaf[("Shopify", m["Shopify"])] = leaf

# ---------- 解析附件03 ----------
wb3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_类目属性要求表.xlsx"), data_only=True)
ws = wb3["属性要求"]
attr_spec = {}  # leaf -> dict(group, required[list], spec_text)
for r in ws.iter_rows(min_row=3, values_only=True):
    if not r[0] or str(r[0]).startswith("本地类目叶子"): continue
    leaf = r[0].strip()
    req = [a.strip() for a in str(r[2]).split("；") if a.strip()]
    attr_spec[leaf] = {"group": (r[1] or "").strip(), "required": req, "spec": (r[3] or "").strip()}

# ---------- 解析附件01 ----------
wb1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_待归类商品清单.xlsx"), data_only=True)
ws = wb1["待归类商品清单"]
skus = []
for r in ws.iter_rows(min_row=3, values_only=True):
    if not r[0] or not str(r[0]).strip().isdigit(): continue
    idx = int(str(r[0]).strip())
    attrs = OrderedDict()
    for kv in str(r[4] or "").split("；"):
        kv = kv.strip()
        if "=" in kv:
            k, v = kv.split("=", 1)
            attrs[k.strip()] = v.strip()
    mounted = []
    for part in str(r[6] or "").split("；"):
        part = part.strip()
        if not part or part == "—": continue
        if ":" in part:
            s, n = part.split(":", 1)
            mounted.append((s.strip(), n.strip()))
    sites = [s.strip() for s in str(r[8] or "").split("；") if s.strip()]
    skus.append({
        "idx": idx, "code": r[1].strip(), "name": r[2].strip(), "品类": (r[3] or "").strip(),
        "attrs": attrs, "erp": (r[5] or "").strip(), "mounted": mounted,
        "sites": sites, "status": (r[8+1] or "").strip() if False else (r[8] or "").strip(),
        "note": (r[9] or "").strip(),
    })
# 修正：列8=上架状态? 实际表头: 序号1 商品编码2 商品名称3 商品品类4 关键属性5 当前ERP类目6 已挂平台类目7 目标站点8 上架状态9 备注
# iter 从0开始: r[0]=序号 r[1]=编码 r[2]=名称 r[3]=品类 r[4]=属性 r[5]=ERP r[6]=已挂 r[7]=目标站点 r[8]=上架状态 r[9]=备注
skus = []
for r in ws.iter_rows(min_row=3, values_only=True):
    if not r[0] or not str(r[0]).strip().isdigit(): continue
    attrs = OrderedDict()
    for kv in str(r[4] or "").split("；"):
        kv = kv.strip()
        if "=" in kv:
            k, v = kv.split("=", 1)
            attrs[k.strip()] = v.strip()
    mounted = []
    for part in str(r[6] or "").split("；"):
        part = part.strip()
        if not part or part == "—": continue
        if ":" in part:
            s, n = part.split(":", 1)
            mounted.append((s.strip(), n.strip()))
    sites = [s.strip() for s in str(r[7] or "").split("；") if s.strip()]
    skus.append({
        "idx": int(str(r[0]).strip()), "code": r[1].strip(), "name": r[2].strip(), "品类": (r[3] or "").strip(),
        "attrs": attrs, "erp": (r[5] or "").strip(), "mounted": mounted,
        "sites": sites, "status": (r[8] or "").strip(), "note": (r[9] or "").strip(),
    })
assert len(skus) == 63, len(skus)

# ---------- 逐SKU正确本地叶子判定（按CM-001/002/003+消歧表+属性） ----------
CORRECT = {
 "NB-DB01":"消耗品>纸尿裤>日用纸尿裤","NB-DB02":"消耗品>纸尿裤>夜用纸尿裤","NB-Pull":"消耗品>纸尿裤>拉拉裤",
 "NB-M":"消耗品>纸尿裤>日用纸尿裤","NB-L":"消耗品>纸尿裤>日用纸尿裤","NB-XL":"消耗品>纸尿裤>日用纸尿裤",
 "FW-80":"消耗品>湿巾>婴儿湿巾","FW-100":"消耗品>湿巾>婴儿湿巾","FW-200":"消耗品>湿巾>婴儿湿巾","FW-POP":"消耗品>湿巾>婴儿湿巾",
 "WC-200":"消耗品>洗衣液>婴儿洗衣液",
 "BF-150":"喂养>奶瓶","BF-250":"喂养>奶瓶","BF-300":"喂养>奶瓶","BF-350":"喂养>奶瓶","BF-Glass":"喂养>奶瓶",
 "BF-Nipple":"喂养>奶嘴","FM-02":"喂养>辅食电器","SC-250":"喂养>吸管杯","SC-150":"喂养>吸管杯",
 "PT-03":"喂养>恒温水壶",
 "BS-4P":"家居>床品>床品套装","BS-3P":"家居>床品>床品套装","MP-60":"家居>床品>床笠","MP-90":"家居>床品>床笠",
 "CM-90":"家居>床垫>婴儿床垫","NP-01":"家居>安全护栏>床围护栏","SW-01":"家居>睡袋>防惊跳睡袋",
 "Crib-01":"家居>婴儿床","Bassinet-01":"出行>提篮>新生儿提篮",
 "BS-300":"洗护>洗护>洗发沐浴二合一","SH-200":"洗护>洗护>洗发水","SH-250":"洗护>洗护>洗发水",
 "BW-150":"洗护>洗护>沐浴露","BW-250":"洗护>洗护>沐浴露","CM-50":"洗护>护肤>护臀膏","LM-80":"洗护>护肤>润肤乳","PW-60":"洗护>护肤>护臀粉",
 "TK-100":"玩具>益智玩具>积木","TK-200":"玩具>益智玩具>积木","TK-Xmas":"玩具>益智玩具>积木",
 "PU-01":"玩具>益智玩具>布书","RP-02":"玩具>益智玩具>早教机","SW-60":"玩具>感统玩具>感统球","GM-03":"玩具>感统玩具>健身架","PZ-01":"玩具>益智玩具>拼图",
 "BB-1000":"出行>婴儿车>轻便婴儿车","BB-Pro":"出行>婴儿车>轻便婴儿车","BB-1100":"出行>婴儿车>双人婴儿车",
 "CS-200":"出行>安全座椅>提篮式安全座椅","MB-300":"出行>提篮>新生儿提篮","HT-01":"出行>背带>婴儿背带",
 "BB-Rain":"出行>婴儿车配件>婴儿车雨罩","BB-Mosq":"出行>婴儿车配件>防蚊网","CS-Base":"出行>安全座椅配件>安全座椅底座","Org-01":"出行>婴儿车配件>收纳篮",
 "TP-03":"健康>监测>额温枪","ST-02":"健康>监测>体重秤","OG-01":"健康>监测>血氧仪",
 "CM-Winter":"服饰>连体睡衣","PY-01":"服饰>连体衣","Hat-01":"服饰>帽子","SO-01":"服饰>袜子",
}
assert set(CORRECT) == {s["code"] for s in skus}
for leaf in set(CORRECT.values()):
    assert leaf in local_leaves, leaf
    assert leaf in mapping, leaf
    assert leaf in attr_spec, leaf

# ---------- 属性校验器 ----------
def E(*vals): return ("enum", set(vals))
def R(pat): return ("re", re.compile(pat))
def DIM(): return ("re", re.compile(r"^\d+(\.\d+)?(×\d+(\.\d+)?){0,2}cm$"))
def PLUS(*vals): return ("plus", set(vals))

ATTR_RULES = {
 # diaper
 "消耗品>纸尿裤>日用纸尿裤": {"适用月龄":E("NB","S","M","L","XL"),"尺码":E("NB","NB+","S","M","L","XL"),"单件净重":R(r"^\d+(\.\d+)?g$"),"包装片数":R(r"^\d+片$"),"材质":E("无香型","淡香型","草本型")},
 "消耗品>纸尿裤>夜用纸尿裤": {"适用月龄":E("NB","S","M","L","XL"),"尺码":E("NB","NB+","S","M","L","XL"),"单件净重":R(r"^\d+(\.\d+)?g$"),"包装片数":R(r"^\d+片$"),"材质":E("无香型","淡香型","草本型")},
 "消耗品>纸尿裤>拉拉裤": {"适用月龄":E("NB","S","M","L","XL"),"尺码":E("NB","NB+","S","M","L","XL"),"单件净重":R(r"^\d+(\.\d+)?g$"),"包装片数":R(r"^\d+片$"),"材质":E("无香型","淡香型","草本型")},
 # wipe
 "消耗品>湿巾>婴儿湿巾": {"适用月龄":E("新生儿","婴儿","幼儿"),"抽数":R(r"^\d+抽$"),"材质":E("棉柔","无纺布","植萃棉"),"是否含酒精":E("Y","N")},
 # laundry
 "消耗品>洗衣液>婴儿洗衣液": {"容量":R(r"^\d+(\.\d+)?ml$"),"类型":E("洗衣凝珠","洗衣液","洗衣皂"),"是否婴幼儿专用":E("Y","N")},
 # bottle
 "喂养>奶瓶": {"容量":E("150ml","180ml","250ml","300ml","350ml"),"材质":E("PPSU","PP","玻璃","硅胶"),"奶嘴流速":E("慢流","中流","快流"),"是否防胀气":E("Y","N")},
 # nipple
 "喂养>奶嘴": {"适用月龄":E("0-3月","3-6月","6月+"),"流速":E("慢流","中流","快流"),"材质":E("硅胶","乳胶"),"口径":R(r"^\d+(\.\d+)?mm$")},
 # sippy
 "喂养>吸管杯": {"容量":E("150ml","200ml","250ml","300ml"),"材质":E("PP","PPSU","不锈钢","硅胶"),"吸管材质":E("PP","硅胶","不锈钢"),"适用月龄":E("6月+","1岁+","2岁+")},
 # foodmaker
 "喂养>辅食电器": {"功率":R(r"^\d+(\.\d+)?W$"),"容量":R(r"^\d+(\.\d+)?ml$"),"材质":E("PP","PPSU","不锈钢"),"适用月龄":E("4月+","6月+","8月+")},
 # kettle
 "喂养>恒温水壶": {"容量":R(r"^\d+(\.\d+)?L$"),"功率":R(r"^\d+(\.\d+)?W$"),"保温时长":R(r"^\d+(\.\d+)?h$"),"材质":E("PP","不锈钢","玻璃")},
 # bedding_set
 "家居>床品>床品套装": {"尺寸":E("120×150cm","140×200cm","150×200cm","其它定制"),"件数":R(r"^\d+件$"),"材质":E("纯棉","混纺","竹纤维","莫代尔"),"适用床型":E("婴儿床","儿童床","成人床通用")},
 # mattress_pad
 "家居>床品>床笠": {"尺寸":DIM(),"材质":E("纯棉","混纺","竹纤维"),"是否防水":E("Y","N")},
 # crib_mattress
 "家居>床垫>婴儿床垫": {"尺寸":DIM(),"材质":E("椰棕","乳胶","记忆棉","弹簧","椰棕+乳胶"),"厚度":R(r"^\d+(\.\d+)?cm$"),"硬度":E("软","适中","硬")},
 # crib
 "家居>婴儿床": {"尺寸":DIM(),"材质":E("原木","松木","环保板材"),"是否可折叠":E("Y","N"),"承重":R(r"^\d+(\.\d+)?kg$")},
 # sleep_sack
 "家居>睡袋>防惊跳睡袋": {"尺码":E("NB","S","M","L","XL"),"TOG值":R(r"^\d+(\.\d+)?tog$"),"材质":E("纯棉","竹纤维","抓绒")},
 # bedrail
 "家居>安全护栏>床围护栏": {"长度":R(r"^\d+(\.\d+)?cm$"),"材质":E("棉","网布","海绵包边"),"适用床围长度":R(r"^\d+(\.\d+)?cm$")},
 # wash x3
 "洗护>洗护>洗发水": {"容量":R(r"^\d+(\.\d+)?ml$"),"成分类型":E("无硅油","氨基酸","草本","无添加"),"适用月龄":E("0月+","3月+","6月+"),"是否含酒精":E("Y","N")},
 "洗护>洗护>沐浴露": {"容量":R(r"^\d+(\.\d+)?ml$"),"成分类型":E("无硅油","氨基酸","草本","无添加"),"适用月龄":E("0月+","3月+","6月+"),"是否含酒精":E("Y","N")},
 "洗护>洗护>洗发沐浴二合一": {"容量":R(r"^\d+(\.\d+)?ml$"),"成分类型":E("无硅油","氨基酸","草本","无添加"),"适用月龄":E("0月+","3月+","6月+"),"是否含酒精":E("Y","N")},
 # diapercream
 "洗护>护肤>护臀膏": {"容量":R(r"^\d+(\.\d+)?ml$"),"含氧化锌":E("Y","N"),"适用月龄":E("0月+","3月+","6月+")},
 # lotion
 "洗护>护肤>润肤乳": {"容量":R(r"^\d+(\.\d+)?ml$"),"成分":E("无香","低敏","草本"),"适用月龄":E("0月+","3月+","6月+")},
 # powder
 "洗护>护肤>护臀粉": {"容量":R(r"^\d+(\.\d+)?g$"),"成分":E("玉米淀粉","天然矿物"),"是否扑粉型":E("Y","N")},
 # blocks
 "玩具>益智玩具>积木": {"件数":R(r"^\d+pcs$"),"材质":E("木质","ABS","硅胶"),"适用年龄":E("6月+","1岁+","3岁+","6岁+"),"是否含小零件":E("Y","N")},
 # clothbook
 "玩具>益智玩具>布书": {"页数":R(r"^\d+页$"),"材质":E("布书","纸板书","洞洞书"),"适用月龄":E("0月+","3月+","6月+")},
 # edutoy
 "玩具>益智玩具>早教机": {"功能":PLUS("点读","跟读","点阵","双语"),"屏幕尺寸":R(r"^\d+(\.\d+)?inch$"),"适用年龄":E("6月+","1岁+","3岁+")},
 # puzzle
 "玩具>益智玩具>拼图": {"件数":R(r"^\d+pcs$"),"材质":E("木质","纸质","布质"),"适用年龄":E("1岁+","3岁+","6岁+")},
 # ball
 "玩具>感统玩具>感统球": {"直径":R(r"^\d+(\.\d+)?cm$"),"材质":E("PVC","TPE","TPR"),"是否防爆":E("Y","N")},
 # gym
 "玩具>感统玩具>健身架": {"适用月龄":E("0月+","3月+","6月+"),"材质":E("PP","不锈钢","木质"),"是否可折叠":E("Y","N")},
 # stroller x2
 "出行>婴儿车>轻便婴儿车": {"折叠尺寸":DIM(),"承重":R(r"^\d+(\.\d+)?kg$"),"轮径":R(r"^\d+(\.\d+)?inch$"),"是否可坐躺":E("Y","N")},
 "出行>婴儿车>双人婴儿车": {"折叠尺寸":DIM(),"承重":R(r"^\d+(\.\d+)?kg$"),"轮径":R(r"^\d+(\.\d+)?inch$"),"是否可坐躺":E("Y","N")},
 # carseat
 "出行>安全座椅>提篮式安全座椅": {"重量":R(r"^\d+(\.\d+)?kg$"),"身高范围":E("45-75cm","50-87cm","60-105cm"),"是否ISOFIX":E("Y","N"),"认证":E("ECE R44/04","ECE R129","i-Size")},
 # carrycot
 "出行>提篮>新生儿提篮": {"重量":R(r"^\d+(\.\d+)?kg$"),"适用月龄":E("0-6月","0-9月","0-12月"),"约束方式":E("手提背带","汽车安全带","ISOFIX底座连接")},
 # carrier
 "出行>背带>婴儿背带": {"承重":R(r"^\d+(\.\d+)?kg$"),"适用月龄":E("0月+","3月+","6月+"),"携带方式":PLUS("前抱","后抱","腰凳","四季通用")},
 # raincover
 "出行>婴儿车配件>婴儿车雨罩": {"适配车型":E("BB-1000","BB-1100","通用"),"材质":E("涤纶","牛津布","TPU"),"防水等级":R(r"^\d+(\.\d+)?mm$")},
 # mosquitonet
 "出行>婴儿车配件>防蚊网": {"适配车型":E("BB-1000","BB-1100","通用"),"网眼密度":R(r"^\d+(\.\d+)?目$"),"材质":E("涤纶","尼龙")},
 # basket
 "出行>婴儿车配件>收纳篮": {"适配车型":E("BB-1000","BB-1100","通用"),"容量":R(r"^\d+(\.\d+)?L$"),"材质":E("涤纶","帆布")},
 # carseatbase
 "出行>安全座椅配件>安全座椅底座": {"适配座椅":E("CS-200","通用"),"固定方式":E("ISOFIX","LATCH")},
 # thermometer
 "健康>监测>额温枪": {"测温精度":R(r"^[±+\-]?\d+(\.\d+)?°?C$"),"是否医用认证":E("Y","N"),"适用月龄":E("0月+","3月+","6月+","全年龄")},
 # scale
 "健康>监测>体重秤": {"量程":R(r"^\d+(\.\d+)?kg$"),"精度":R(r"^\d+(\.\d+)?g$"),"是否医用认证":E("Y","N")},
 # oximeter
 "健康>监测>血氧仪": {"测量参数":E("血氧+脉率","血氧+脉率+灌注指数"),"适用月龄":E("0月+","1岁+","全年龄"),"是否医用认证":E("Y","N")},
 # sleepsuit x2
 "服饰>连体睡衣": {"尺码":E("NB","S","M","L","XL","XXL"),"材质":E("纯棉","竹纤维","莫代尔","加厚保暖棉"),"适用月龄":E("0月+","3月+","6月+"),"产品形态":E("连体睡衣","连体衣","分体套装")},
 "服饰>连体衣": {"尺码":E("NB","S","M","L","XL","XXL"),"材质":E("纯棉","竹纤维","莫代尔","加厚保暖棉"),"适用月龄":E("0月+","3月+","6月+"),"产品形态":E("连体睡衣","连体衣","分体套装")},
 # hat
 "服饰>帽子": {"尺码":E("NB","S","M","L"),"材质":E("纯棉","防晒布"),"UPF等级":E("UPF30+","UPF50+","无")},
 # socks
 "服饰>袜子": {"尺码":E("NB","S","M","L"),"材质":E("纯棉","竹纤维"),"双数":R(r"^\d+双$")},
}

def check_attr(leaf, name, value):
    """返回 None=合规, 或问题描述"""
    rules = ATTR_RULES.get(leaf, {})
    if name not in rules:
        return None  # 非必填属性不校验（清单属性可多于必填）
    kind, spec = rules[name]
    if kind == "enum":
        return None if value in spec else f"枚举值「{value}」不在允许集{sorted(spec)}内"
    if kind == "re":
        return None if spec.match(value) else f"数值/格式「{value}」不符合规范（需数值+规定单位）"
    if kind == "plus":
        parts = value.split("+")
        if len(parts) > 3: return f"组合值「{value}」超过3项上限"
        bad = [p for p in parts if p not in spec]
        return None if not bad else f"组合值「{value}」含不允许项{bad}"
    return None

# ---------- 逐SKU判定 ----------
SITE_ORDER = ["Amazon US", "Amazon EU", "TikTok Shop US", "Mercado Libre", "Shopify"]
results = []
for s in skus:
    code, leaf = s["code"], CORRECT[s["code"]]
    defects = []  # (类型, 优先级, 说明)
    # --- ERP类目检查 ---
    erp = s["erp"]
    if erp == "待归类":
        erp_state = "待归类（本次归属）"
    elif erp in local_leaves:
        if erp == leaf:
            erp_state = "正确叶子"
        else:
            erp_state = "误分"
            defects.append(("误分", "P1", f"ERP类目「{erp}」与正确叶子「{leaf}」不一致"))
    else:
        erp_state = "层级错误"
        defects.append(("层级错误", "P1", f"ERP类目「{erp}」非叶子节点或路径不存在"))
    # --- 平台挂载检查 ---
    mounted_leaves = {}
    for site, node in s["mounted"]:
        grp = "Amazon US / Amazon EU（共用）" if site in ("Amazon US", "Amazon EU") else site
        exists = (grp, node) in plat_nodes
        is_leaf = plat_nodes.get((grp, node), False)
        exp = mapping[leaf][site] if site in mapping[leaf] else ""
        if not exists:
            defects.append(("挂载错误", "P0", f"{site}挂载节点「{node}」在平台类目树中不存在"))
        elif not is_leaf:
            defects.append(("层级错误", "P1", f"{site}挂载节点「{node}」为非叶子节点"))
        elif exp and not exp.startswith("—") and node != exp:
            got_leaf = node2leaf.get((site, node), "?")
            defects.append(("挂载错误", "P0", f"{site}挂载节点「{node}」应为「{exp}」（回指本地叶子「{got_leaf}」）"))
            mounted_leaves[site] = got_leaf
        else:
            mounted_leaves[site] = leaf
    # --- 跨站一致性 ---
    uniq = set(mounted_leaves.values())
    if len(uniq) > 1:
        defects.append(("跨站不一致", "P0", f"已挂站点映射回指不同本地叶子：{mounted_leaves}"))
    # --- 目标站点支持性 ---
    support = set(x.strip() for x in mapping[leaf]["支持站点"].split("；") if x.strip())
    unsupported = [st for st in s["sites"] if st not in support]
    for st in unsupported:
        defects.append(("站点不支持", "P1", f"目标站点「{st}」不在本地叶子「{leaf}」支持站点{sorted(support)}内（映射节点为{mapping[leaf][st] or '—（未开通）'}）"))
    # --- 属性完备性+规范 ---
    spec = attr_spec[leaf]
    missing, nonstd = [], []
    for a in spec["required"]:
        if a not in s["attrs"]:
            missing.append(a)
        else:
            prob = check_attr(leaf, a, s["attrs"][a])
            if prob: nonstd.append(f"{a}={s['attrs'][a]}（{prob}）")
    if missing:
        defects.append(("属性缺失", "P0", f"必填属性缺失：{'、'.join(missing)}（叶子「{leaf}」要求：{'；'.join(spec['required'])}）"))
    if nonstd:
        defects.append(("属性值不规范", "P1", "；".join(nonstd)))
    # --- 建议节点 ---
    sug = {}
    for st in s["sites"]:
        if st in support:
            node = mapping[leaf]["Shopify"] if st == "Shopify" else mapping[leaf][st]
            sug[st] = node if node and not node.startswith("—") else "—（映射未提供）"
        else:
            sug[st] = "—（站点不支持，需调整目标站点或走开通流程）"
    # 非目标站点也给出可映射节点（若支持）
    for st in support - set(s["sites"]):
        node = mapping[leaf]["Shopify"] if st == "Shopify" else mapping[leaf][st]
        sug[st] = ("（非目标）" + (node if node and not node.startswith("—") else "—"))
    p0 = any(d[1] == "P0" for d in defects)
    p1 = any(d[1] == "P1" for d in defects)
    results.append({
        "sku": s, "leaf": leaf, "erp_state": erp_state, "defects": defects,
        "suggest": sug, "missing": missing, "nonstd": nonstd,
        "priority": "P0" if p0 else ("P1" if p1 else "—"),
        "clean": not defects,
    })

# ---------- 汇总 ----------
from collections import Counter
type_cnt = Counter(); type_sku = {}
for r in results:
    for d in r["defects"]:
        type_cnt[d[0]] += 1
        type_sku.setdefault(d[0], set()).add(r["sku"]["code"])
clean_skus = [r["sku"]["code"] for r in results if r["clean"]]
p0_skus = [r["sku"]["code"] for r in results if r["priority"] == "P0"]
p1_skus = [r["sku"]["code"] for r in results if r["priority"] == "P1"]

print(f"总SKU: {len(results)}")
print(f"干净SKU: {len(clean_skus)}")
print(f"P0 SKU: {len(p0_skus)} -> {p0_skus}")
print(f"P1 SKU: {len(p1_skus)} -> {p1_skus}")
for t, c in type_cnt.most_common():
    print(f"缺陷类型 {t}: {c}条 / 涉及{len(type_sku[t])}个SKU")

with open(os.path.join(TMP, "sim_analysis.json"), "w") as f:
    json.dump({
        "results": [{
            "idx": r["sku"]["idx"], "code": r["sku"]["code"], "name": r["sku"]["name"],
            "leaf": r["leaf"], "erp": r["sku"]["erp"], "erp_state": r["erp_state"],
            "sites": r["sku"]["sites"], "status": r["sku"]["status"],
            "suggest": r["suggest"], "defects": r["defects"],
            "priority": r["priority"], "clean": r["clean"],
            "missing": r["missing"], "nonstd": r["nonstd"],
            "mounted": r["sku"]["mounted"], "attrs": dict(r["sku"]["attrs"]),
        } for r in results],
        "type_cnt": dict(type_cnt), "type_sku": {k: sorted(v) for k, v in type_sku.items()},
        "clean": clean_skus, "p0": p0_skus, "p1": p1_skus,
    }, f, ensure_ascii=False, indent=1)
print("saved", os.path.join(TMP, "sim_analysis.json"))
