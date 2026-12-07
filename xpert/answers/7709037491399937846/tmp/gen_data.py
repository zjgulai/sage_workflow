#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037491399937846 本地化商品规格单位（既有导出迁移后纠错）。

棉朵BloomBaby 2026-12 美国/加拿大既有 listing 规格导出全量比对修正：
ERP 单位字典 v3.1->v3.2 升级后，复核 38 个在售 SKU 在 Amazon US / Walmart US /
Amazon CA 三个市场的既有本地化导出（38x3=114 listing x 6 规格字段 = 684 格）。
逐字段比对数值、单位、精度、舍入、空值与文本格式，识别 oz/fl oz 混用、
小数截断、单位漏转、市场单位错配、重复换算、旧字典系数残留、手工覆盖丢失、
空值缺失与文本格式缺陷，输出修正后导出与回归校验。
"""
import json, os, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, timedelta
from decimal import Decimal, ROUND_HALF_UP, ROUND_DOWN
import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all

TID = "7709037491399937846"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REVIEW_DATE = date(2026, 12, 15)          # 全量比对复核基准日
DICT_V_OLD, DICT_V_NEW = "v3.1", "v3.2"  # 历史导出所用词典 / 当前生效词典
DICT_NEW_DATE = "2026-11-20"
EXPORT_BATCH = "EXP-2026-1202"
EXPORT_DATE = "2026-12-02"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))

# ---------- 市场与字段模板 ----------
MARKETS = ["AMZ-US", "WMT-US", "AMZ-CA"]
MKT_NAME = {"AMZ-US": "Amazon US", "WMT-US": "Walmart US", "AMZ-CA": "Amazon CA"}
MKT_SYS = {"AMZ-US": "US", "WMT-US": "US", "AMZ-CA": "CA"}   # US=英制, CA=公制
FIELDS = ["capacity", "net_weight", "ship_weight", "dim_L", "dim_W", "dim_H"]
FIELD_LABEL = {"capacity": "规格容量", "net_weight": "商品净重", "ship_weight": "物流重量",
               "dim_L": "包装长", "dim_W": "包装宽", "dim_H": "包装高"}
SRC_UNIT = {"capacity": "ML", "net_weight": "G", "ship_weight": "G",
            "dim_L": "CM", "dim_W": "CM", "dim_H": "CM"}
SRC_UNIT_LABEL = {"ML": "ml", "G": "g", "CM": "cm"}
# market -> field -> (要求单位码, 精度小数位, 换算模式)
TEMPLATE = {
    "AMZ-US": {"capacity": ("FLOZ", 1, "cap"), "net_weight": ("OZ", 1, "wt"),
               "ship_weight": ("LB", 2, "ship"), "dim_L": ("IN", 2, "dim"),
               "dim_W": ("IN", 2, "dim"), "dim_H": ("IN", 2, "dim")},
    "WMT-US": {"capacity": ("FLOZ", 1, "cap"), "net_weight": ("OZ", 1, "wt"),
               "ship_weight": ("LB", 2, "ship"), "dim_L": ("IN", 1, "dim"),
               "dim_W": ("IN", 1, "dim"), "dim_H": ("IN", 1, "dim")},
    "AMZ-CA": {"capacity": ("ML", 0, "cap"), "net_weight": ("G", 0, "wt"),
               "ship_weight": ("KG", 2, "ship"), "dim_L": ("CM", 1, "dim"),
               "dim_W": ("CM", 1, "dim"), "dim_H": ("CM", 1, "dim")},
}
# 换算常数（词典 v3.2 精确值）
ML_PER_FLOZ = Decimal("29.5735295625")     # 1 US fl oz
G_PER_OZ = Decimal("28.349523125")         # 1 avoirdupois oz
CM_PER_IN = Decimal("2.54")                # 1 in
G_PER_LB = Decimal("453.59237")            # 1 lb
G_PER_KG = Decimal("1000")                 # 1 kg
# 词典 v3.1 旧因子（四舍五入版，仅用于口径说明；v3.1->v3.2 在市场精度下结果一致，见断言）
OLD_FACTOR = {"cap": Decimal("29.57"), "wt": Decimal("28.35"),
              "ship": Decimal("453.6"), "dim": Decimal("2.54")}
# 精确换算因子（源单位 -> 目标单位，1 单位目标值 = factor × 源值）
FACTOR_DEC = {("US", "cap"): Decimal(1) / ML_PER_FLOZ, ("US", "wt"): Decimal(1) / G_PER_OZ,
              ("US", "ship"): Decimal(1) / G_PER_LB, ("US", "dim"): Decimal(1) / CM_PER_IN,
              ("CA", "ship"): Decimal(1) / G_PER_KG,
              ("CA", "cap"): Decimal(1), ("CA", "wt"): Decimal(1), ("CA", "dim"): Decimal(1)}
FACTOR_FLT = {k: float(v) for k, v in FACTOR_DEC.items()}   # 写入复算表的浮点系数
IMPERIAL_UNITS = {"FLOZ", "OZ", "IN", "LB"}
METRIC_UNITS = {"ML", "G", "CM", "KG"}
VALID_UNITS = IMPERIAL_UNITS | METRIC_UNITS
UNIT_FULL = {"ML": "ml 毫升", "G": "g 克", "CM": "cm 厘米", "KG": "kg 千克",
             "FLOZ": "fl oz 液体盎司", "OZ": "oz 盎司(重量)", "IN": "in 英寸", "LB": "lb 磅"}
# 文本格式缺陷的单位码变体（规范化后与要求单位相同但写法非法）
UNIT_VARIANTS = {"FLOZ": ["fl oz", "fl.oz", "floz"], "OZ": ["oz.", "o z"],
                 "IN": ["in."], "LB": ["lb."], "ML": ["ml."], "G": ["g."],
                 "CM": ["cm."], "KG": ["kg."]}
# 缺陷码定义（判定口径）
DEFECT_LABEL = {
    "OZ_FLOZ_MIXUP": "oz/fl oz 混用", "UNIT_NOT_CONVERTED": "单位漏转",
    "WRONG_MARKET_RULE": "市场单位错配", "DECIMAL_TRUNCATION": "小数截断",
    "DOUBLE_CONVERSION": "重复换算", "MANUAL_OVERRIDE_LOST": "手工覆盖丢失",
    "EMPTY_VALUE": "空值缺失", "TEXT_FORMAT": "文本格式",
    "OK": "一致", "OK_NA": "不适用(空)",
}
# 平台刊登报错可覆盖的缺陷码（其余为静默缺陷，须全量比对发现）
PLATFORM_CODES = {"OZ_FLOZ_MIXUP", "UNIT_NOT_CONVERTED", "WRONG_MARKET_RULE",
                  "DOUBLE_CONVERSION", "EMPTY_VALUE", "TEXT_FORMAT"}

def norm_unit(u):
    return (u or "").lower().replace(" ", "").replace(".", "")

def quantize(v, dp):
    return v.quantize(Decimal(1).scaleb(-int(dp)), rounding=ROUND_HALF_UP)

def trunc_q(v, dp):
    return v.quantize(Decimal(1).scaleb(-int(dp)), rounding=ROUND_DOWN)

# ---------- 源规格主数据（38 SKU） ----------
# (SKU编码, 品名, 类目, 容量ml|None, 净重g, 物流重g, 长cm, 宽cm, 高cm, 容量适用备注)
SKU_TABLE = [
    ("BB-BF-120", "防胀气奶瓶120ml", "奶瓶", 120, D("96"), D("128"), D("15.5"), D("5.8"), D("5.8"), "PPSU材质"),
    ("BB-BF-150", "标准口径奶瓶150ml", "奶瓶", 150, D("118"), D("152"), D("16.2"), D("6.0"), D("6.0"), "玻璃内胆"),
    ("BB-BF-180", "宽口径奶瓶180ml", "奶瓶", 180, D("132"), D("168"), D("17.0"), D("6.5"), D("6.5"), "防胀气十字孔"),
    ("BB-BF-200", "PPSU奶瓶200ml", "奶瓶", 200, D("148"), D("185"), D("17.8"), D("6.6"), D("6.6"), "可消毒蒸锅"),
    ("BB-BF-240", "防胀气奶瓶240ml", "奶瓶", 240, D("165"), D("205"), D("18.5"), D("6.8"), D("6.8"), "宽口径设计"),
    ("BB-BF-260", "宽口奶瓶260ml", "奶瓶", 260, D("178"), D("220"), D("19.2"), D("7.0"), D("7.0"), "防摔外壳"),
    ("BB-BF-300", "大容量奶瓶300ml", "奶瓶", 300, D("198"), D("245"), D("20.5"), D("7.5"), D("7.5"), "夜间喂养款"),
    ("BB-BF-330", "防胀气奶瓶330ml", "奶瓶", 330, D("215"), D("265"), D("21.0"), D("7.8"), D("7.8"), "大月龄款"),
    ("BB-FD-90", "婴儿米粉90g", "辅食", None, D("90"), D("125"), D("13"), D("9"), D("9"), "罐装干粉无液体容量"),
    ("BB-FD-100", "果泥吸吸袋100ml", "辅食", 100, D("103"), D("132"), D("15"), D("9"), D("3.5"), "吸吸袋装"),
    ("BB-FD-120", "蔬菜泥吸吸袋120ml", "辅食", 120, D("124"), D("155"), D("15.5"), D("9.5"), D("3.5"), "吸吸袋装"),
    ("BB-FD-150", "蒸苹果泥150ml", "辅食", 150, D("155"), D("190"), D("16"), D("10"), D("4"), "玻璃小罐"),
    ("BB-FD-200", "南瓜泥200ml", "辅食", 200, D("206"), D("245"), D("16.5"), D("10.5"), D("4.2"), "玻璃小罐"),
    ("BB-FD-250", "综合果泥250ml", "辅食", 250, D("258"), D("300"), D("17"), D("11"), D("4.5"), "吸吸袋大容量"),
    ("BB-FD-300", "胡萝卜泥300ml", "辅食", 300, D("309"), D("355"), D("17.5"), D("11.5"), D("4.8"), "吸吸袋大容量"),
    ("BB-FD-350", "蓝莓果泥350ml", "辅食", 350, D("361"), D("410"), D("18"), D("12"), D("5"), "吸吸袋大容量"),
    ("BB-FD-400", "混合辅食400ml", "辅食", 400, D("412"), D("465"), D("18.5"), D("12.5"), D("5.2"), "家庭装"),
    ("BB-FD-500", "大瓶果泥500ml", "辅食", 500, D("515"), D("575"), D("19.5"), D("13"), D("5.5"), "家庭装"),
    ("BB-CL-50", "婴儿唇膏50ml", "洗护", 50, D("52"), D("78"), D("8"), D("8"), D("3"), "便携装"),
    ("BB-CL-100", "婴儿洗发水100ml", "洗护", 100, D("105.5"), D("135"), D("16"), D("6"), D("10"), "按压瓶"),
    ("BB-CL-150", "护臀膏150ml", "洗护", 150, D("158"), D("195"), D("9"), D("9"), D("10"), "软管装"),
    ("BB-CL-200", "婴儿沐浴露200ml", "洗护", 200, D("208"), D("250"), D("10"), D("6"), D("18"), "按压瓶"),
    ("BB-CL-250", "润肤乳250ml", "洗护", 250, D("262"), D("310"), D("10.5"), D("6.5"), D("18.5"), "按压瓶"),
    ("BB-CL-300", "二合一洗护300ml", "洗护", 300, D("315"), D("370"), D("11"), D("7"), D("19"), "按压瓶"),
    ("BB-CL-400", "保湿身体乳400ml", "洗护", 400, D("420"), D("490"), D("11.5"), D("7.5"), D("20"), "泵装瓶"),
    ("BB-CL-500", "婴儿润肤霜500g", "洗护", None, D("500"), D("560"), D("12"), D("12"), D("9"), "罐装膏体无液体容量"),
    ("BB-SC-90", "迷你学饮杯90ml", "喂养器具", 90, D("88"), D("115"), D("7"), D("7"), D("11"), "防漏硅胶杯"),
    ("BB-SC-180", "防漏吸管杯180ml", "喂养器具", 180, D("95"), D("130"), D("8"), D("8"), D("13"), "360度防漏"),
    ("BB-SC-250", "双层吸管杯250ml", "喂养器具", 250, D("110"), D("150"), D("8.5"), D("8.5"), D("14"), "双层防烫"),
    ("BB-SC-300", "大容量学饮杯300ml", "喂养器具", 300, D("125"), D("170"), D("9"), D("9"), D("15"), "手柄设计"),
    ("BB-SP-30", "硅胶餐垫", "喂养器具", None, D("35"), D("60"), D("30"), D("20"), D("0.5"), "无液体容量"),
    ("BB-SP-50", "宝宝围兜2只装", "喂养器具", None, D("45"), D("75"), D("28"), D("20"), D("1.5"), "无液体容量"),
    ("BB-UT-3", "学习筷3支装", "喂养器具", None, D("25"), D("55"), D("22"), D("4"), D("2"), "无液体容量"),
    ("BB-UT-6", "训练筷6支装", "喂养器具", None, D("45"), D("85"), D("24"), D("5"), D("3"), "无液体容量"),
    ("BB-SP-100", "分格辅食盘", "喂养器具", None, D("120"), D("165"), D("22"), D("16"), D("3.5"), "无液体容量"),
    ("BB-FB-360", "防漏吸管4支装", "喂养器具", None, D("30"), D("65"), D("12"), D("8"), D("3"), "无液体容量"),
    ("BB-TP-200", "恒温杯垫", "喂养器具", None, D("85"), D("120"), D("10"), D("10"), D("2"), "无液体容量"),
    ("BB-BB-150", "辅食研磨碗", "喂养器具", None, D("210"), D("260"), D("14"), D("14"), D("8"), "无液体容量"),
]
SKUS = [dict(code=r[0], name=r[1], cat=r[2], vol=(D(r[3]) if r[3] is not None else None),
             net=r[4], ship=r[5], dim=(r[6], r[7], r[8]), note=r[9], idx=i)
        for i, r in enumerate(SKU_TABLE)]
assert len(SKUS) == 38
N_MKT, N_FLD = 3, 6

# ---------- 人工改值记录（6 条，附件03 同源） ----------
# (si, mi, field, 人工值Decimal, 操作人, 日期, 原因)
OVERRIDES = [
    (13, 0, "capacity", D("8.1"), "林晚晴", "2026-11-26",
     "复称净含量240ml（源表250ml为整箱标称），按8.1 fl oz标注"),
    (23, 1, "capacity", D("10.5"), "陈牧", "2026-11-28",
     "实际灌装310ml复称确认，按10.5 fl oz标注"),
    (28, 2, "net_weight", D("115"), "苏叶", "2026-12-01",
     "净重口径含杯盖与硅胶吸管，按115 g标注"),
    (4, 0, "ship_weight", D("0.50"), "林晚晴", "2026-11-30",
     "物流重量按含彩盒外箱0.50 lb标注"),
    (16, 2, "dim_L", D("19.0"), "陈牧", "2026-12-03",
     "包装长按展开状态19.0 cm标注"),
    (19, 1, "net_weight", D("4.0"), "苏叶", "2026-12-05",
     "净重口径含按压泵头，按4.0 oz标注"),
]
OV_MAP = {(si, mi, f): (v, op, dt, why) for si, mi, f, v, op, dt, why in OVERRIDES}
assert len(OV_MAP) == 6

# ---------- 换算与期望值 ----------
def src_val(si, f):
    s = SKUS[si]
    if f == "capacity":
        return s["vol"]
    if f == "net_weight":
        return s["net"]
    if f == "ship_weight":
        return s["ship"]
    return s["dim"][{"dim_L": 0, "dim_W": 1, "dim_H": 2}[f]]

def has_src(si, f):
    return src_val(si, f) is not None

def raw_convert(src, mi, f):
    """源值 -> 目标市场未舍入换算值（Decimal 精确）。"""
    mode = TEMPLATE[MARKETS[mi]][f][2]
    if MKT_SYS[MARKETS[mi]] == "US":
        if mode == "cap":
            return src / ML_PER_FLOZ
        if mode == "wt":
            return src / G_PER_OZ
        if mode == "ship":
            return src / G_PER_LB
        return src / CM_PER_IN
    # CA 公制
    if mode == "ship":
        return src / G_PER_KG
    return src  # cap/net/dim 与源单位一致（ml/g/cm）

def us_rule_value(si, f):
    """WRONG_MARKET_RULE 缺陷用：按 Amazon US 英制规则换算并舍入。"""
    unit, dp, _ = TEMPLATE["AMZ-US"][f]
    return quantize(raw_convert(src_val(si, f), 0, f), dp)

def auto_value(si, mi, f):
    """自动换算期望值（无人工覆盖）。"""
    if not has_src(si, f):
        return None
    unit, dp, _ = TEMPLATE[MARKETS[mi]][f]
    return quantize(raw_convert(src_val(si, f), mi, f), dp)

def expected(si, mi, f):
    """修正期望值：人工改值优先，否则自动换算。返回 (value, unit)。"""
    unit, dp, _ = TEMPLATE[MARKETS[mi]][f]
    if (si, mi, f) in OV_MAP:
        return OV_MAP[(si, mi, f)][0], unit
    v = auto_value(si, mi, f)
    return (None, None) if v is None else (v, unit)

def trunc_value(si, mi, f):
    unit, dp, _ = TEMPLATE[MARKETS[mi]][f]
    return trunc_q(raw_convert(src_val(si, f), mi, f), dp)

def double_value(si, mi, f):
    """重复换算值：换算因子对未舍入原始值再作用一次。"""
    unit, dp, _ = TEMPLATE[MARKETS[mi]][f]
    raw = raw_convert(src_val(si, f), mi, f)
    mode = TEMPLATE[MARKETS[mi]][f][2]
    # 第二次换算 = 再除以同一换算分母（US: /C；CA ship: /1000；CA 恒等字段不产生该缺陷）
    if MKT_SYS[MARKETS[mi]] == "US":
        if mode == "cap":
            raw2 = raw / ML_PER_FLOZ
        elif mode == "wt":
            raw2 = raw / G_PER_OZ
        elif mode == "ship":
            raw2 = raw / G_PER_LB
        else:
            raw2 = raw / CM_PER_IN
    else:
        raw2 = raw / G_PER_KG if mode == "ship" else raw
    return quantize(raw2, dp)

def old_dict_value(si, mi, f):
    """旧字典 v3.1 因子换算值（仅记录用；断言其与 v3.2 结果在市场精度下一致）。"""
    unit, dp, _ = TEMPLATE[MARKETS[mi]][f]
    src = src_val(si, f)
    mode = TEMPLATE[MARKETS[mi]][f][2]
    if MKT_SYS[MARKETS[mi]] == "US":
        raw = src / OLD_FACTOR[mode]
    else:
        raw = src / Decimal("1000") if mode == "ship" else src
    return quantize(raw, dp)

# ---------- 断言：词典版本一致性 + 舍入边界安全 ----------
for si in range(38):
    for mi in range(N_MKT):
        for f in FIELDS:
            if not has_src(si, f):
                continue
            # v3.1 与 v3.2 因子在市场精度下换算结果必须一致（否则构成未登记缺陷）
            assert old_dict_value(si, mi, f) == auto_value(si, mi, f), (si, mi, f)
            # Decimal 精确路径 与 Excel 浮点路径（C*D->ROUND）必须一致
            unit, dp, _ = TEMPLATE[MARKETS[mi]][f]
            key = (MKT_SYS[MARKETS[mi]], TEMPLATE[MARKETS[mi]][f][2])
            prod = float(src_val(si, f)) * FACTOR_FLT[key]
            float_path = Decimal(str(prod)).quantize(Decimal(1).scaleb(-dp), rounding=ROUND_HALF_UP)
            assert float_path == auto_value(si, mi, f), (si, mi, f, prod, float_path, auto_value(si, mi, f))
# 人工覆盖值与自动值必须不同（否则无“丢失”可言）
for si, mi, f, v, op, dt_, why in OVERRIDES:
    assert v != auto_value(si, mi, f), (si, mi, f, v, auto_value(si, mi, f))
    assert v == expected(si, mi, f)[0]
print("data model ok: skus=38 markets=3 fields=6 cells=", 38 * 3 * 6)

# ---------- 缺陷注入计划（确定性） ----------
def cell_list():
    return [(si, mi, f) for si in range(38) for mi in range(N_MKT) for f in FIELDS]

def scatter_key(c):
    si, mi, f = c
    return ((si * 7 + mi * 3 + FIELDS.index(f) * 11) % 97, si, mi, FIELDS.index(f))

def nonidentity(si, mi, f):
    """该格存在真实换算（CA 恒等字段除外）。"""
    if MKT_SYS[MARKETS[mi]] == "US":
        return True
    return TEMPLATE[MARKETS[mi]][f][2] == "ship"

def is_required(si, f):
    return has_src(si, f)

DEFECT_COUNTS = {
    "OZ_FLOZ_MIXUP": 7, "UNIT_NOT_CONVERTED": 8, "WRONG_MARKET_RULE": 6,
    "DECIMAL_TRUNCATION": 12, "DOUBLE_CONVERSION": 6, "MANUAL_OVERRIDE_LOST": 6,
    "EMPTY_VALUE": 4, "TEXT_FORMAT": 4,
}
USED = {(si, mi, f) for si, mi, f, *_ in OVERRIDES}   # 人工覆盖格预留
PLAN = []   # (si, mi, f, code)

def take(cands, n, extra=None):
    out = []
    for c in sorted(cands, key=scatter_key):
        if len(out) >= n:
            break
        si, mi, f = c
        if c in USED or any(p[:3] == c for p in PLAN):
            continue
        if extra and not extra(c):
            continue
        out.append(c)
        USED.add(c)
        PLAN.append((si, mi, f, None))
    assert len(out) == n, (n, len(out))
    return out

def candidates(pred):
    return [c for c in cell_list() if pred(*c)]

# 1) oz/fl oz 混用：仅 US 市场容量字段
c1 = take(candidates(lambda si, mi, f: mi < 2 and f == "capacity" and is_required(si, f)),
          DEFECT_COUNTS["OZ_FLOZ_MIXUP"])
# 2) 单位漏转：源单位原值+源单位码（US 全字段；CA 仅物流重量 g->kg）
c2 = take(candidates(lambda si, mi, f: is_required(si, f) and nonidentity(si, mi, f)),
          DEFECT_COUNTS["UNIT_NOT_CONVERTED"])
# 3) 市场单位错配：CA 行被套用英制规则
c3 = take(candidates(lambda si, mi, f: mi == 2 and is_required(si, f)),
          DEFECT_COUNTS["WRONG_MARKET_RULE"])
# 4) 小数截断：截断值与正确舍入值必须不同
c4 = take(candidates(lambda si, mi, f: is_required(si, f)
                    and trunc_value(si, mi, f) != auto_value(si, mi, f)),
          DEFECT_COUNTS["DECIMAL_TRUNCATION"])
# 5) 重复换算：非恒等换算字段
c5 = take(candidates(lambda si, mi, f: is_required(si, f) and nonidentity(si, mi, f)
                    and double_value(si, mi, f) != auto_value(si, mi, f)),
          DEFECT_COUNTS["DOUBLE_CONVERSION"])
# 6) 手工覆盖丢失：6 条改值记录全部命中
for si, mi, f, *_ in OVERRIDES:
    PLAN.append((si, mi, f, "MANUAL_OVERRIDE_LOST"))
# 7) 空值缺失
c7 = take(candidates(lambda si, mi, f: is_required(si, f)),
          DEFECT_COUNTS["EMPTY_VALUE"])
# 8) 文本格式：单位码非法变体
c8 = take(candidates(lambda si, mi, f: is_required(si, f)),
          DEFECT_COUNTS["TEXT_FORMAT"])

# 回填 PLAN 的 code
ASSIGN = {"OZ_FLOZ_MIXUP": c1, "UNIT_NOT_CONVERTED": c2, "WRONG_MARKET_RULE": c3,
          "DECIMAL_TRUNCATION": c4, "DOUBLE_CONVERSION": c5,
          "EMPTY_VALUE": c7, "TEXT_FORMAT": c8}
for code, cells_ in ASSIGN.items():
    for c in cells_:
        for i, p in enumerate(PLAN):
            if p[:3] == c and p[3] is None:
                PLAN[i] = (c[0], c[1], c[2], code)
PLAN = [p for p in PLAN if p[3] is not None]
assert len(PLAN) == sum(DEFECT_COUNTS.values()) == 53
PLAN_MAP = {(si, mi, f): code for si, mi, f, code in PLAN}
assert len(PLAN_MAP) == 53

# ---------- 历史导出（含缺陷）与修正导出 ----------
def export_cell(si, mi, f):
    """返回 (export_value, export_unit)；无缺陷时 = 期望值。"""
    exp_v, exp_u = expected(si, mi, f)
    code = PLAN_MAP.get((si, mi, f))
    if code is None:
        return exp_v, exp_u
    if code == "OZ_FLOZ_MIXUP":
        return exp_v, "OZ"
    if code == "UNIT_NOT_CONVERTED":
        return src_val(si, f), SRC_UNIT[f]
    if code == "WRONG_MARKET_RULE":
        return us_rule_value(si, f), TEMPLATE["AMZ-US"][f][0]
    if code == "DECIMAL_TRUNCATION":
        return trunc_value(si, mi, f), exp_u
    if code == "DOUBLE_CONVERSION":
        return double_value(si, mi, f), exp_u
    if code == "MANUAL_OVERRIDE_LOST":
        return auto_value(si, mi, f), exp_u
    if code == "EMPTY_VALUE":
        return None, None
    if code == "TEXT_FORMAT":
        return exp_v, UNIT_VARIANTS[exp_u][(si + mi + FIELDS.index(f)) % len(UNIT_VARIANTS[exp_u])]
    raise AssertionError(code)

# ---------- 判定引擎（对导出值分类） ----------
def classify(si, mi, f, ev, eu):
    """返回 (verdict, code)。verdict: OK / OK_NA / DEFECT。"""
    exp_v, exp_u = expected(si, mi, f)
    if exp_v is None:
        if ev is None and eu is None:
            return "OK_NA", None
        return "DEFECT", "EXTRA_VALUE"
    if ev is None and eu is None:
        return "DEFECT", "EMPTY_VALUE"
    if (ev is None) != (eu is None):
        return "DEFECT", "PARTIAL_EMPTY"
    if eu != exp_u:
        if norm_unit(eu) == norm_unit(exp_u):
            return "DEFECT", "TEXT_FORMAT"
        if eu == "OZ" and exp_u == "FLOZ":
            return "DEFECT", "OZ_FLOZ_MIXUP"
        if eu == SRC_UNIT[f] and ev == src_val(si, f):
            return "DEFECT", "UNIT_NOT_CONVERTED"
        if eu in IMPERIAL_UNITS and exp_u in METRIC_UNITS:
            return "DEFECT", "WRONG_MARKET_RULE"
        return "DEFECT", "UNIT_MISMATCH_OTHER"
    if ev == exp_v:
        return "OK", None
    if (si, mi, f) in OV_MAP and ev == auto_value(si, mi, f):
        return "DEFECT", "MANUAL_OVERRIDE_LOST"
    if ev == trunc_value(si, mi, f):
        return "DEFECT", "DECIMAL_TRUNCATION"
    if ev == double_value(si, mi, f):
        return "DEFECT", "DOUBLE_CONVERSION"
    if ev == src_val(si, f) and nonidentity(si, mi, f):
        return "DEFECT", "VALUE_NOT_CONVERTED"
    return "DEFECT", "VALUE_MISMATCH_OTHER"

# ---------- 全量比对 + 断言 ----------
CELL_VERDICT = {}   # (si,mi,f) -> (verdict, code)
for si in range(38):
    for mi in range(N_MKT):
        for f in FIELDS:
            ev, eu = export_cell(si, mi, f)
            v, code = classify(si, mi, f, ev, eu)
            CELL_VERDICT[(si, mi, f)] = (v, code)
            assert code in (None,) + tuple(DEFECT_LABEL), (si, mi, f, code)

CNT_DEFECT = Counter()
CNT_VERDICT = Counter()
CNT_BY_MKT = Counter()
CNT_BY_FIELD = Counter()
CNT_BY_MKT_FIELD = {}
for (si, mi, f), (v, code) in CELL_VERDICT.items():
    CNT_VERDICT[v] += 1
    if v == "DEFECT":
        CNT_DEFECT[code] += 1
        CNT_BY_MKT[MARKETS[mi]] += 1
        CNT_BY_FIELD[f] += 1
        CNT_BY_MKT_FIELD[(MARKETS[mi], f)] = CNT_BY_MKT_FIELD.get((MARKETS[mi], f), 0) + 1
# 计数闭合断言
TOTAL_CELLS = 38 * 3 * 6
NA_CELLS = sum(1 for si in range(38) for mi in range(N_MKT) for f in FIELDS
               if not has_src(si, f))
REQ_CELLS = TOTAL_CELLS - NA_CELLS
assert CNT_VERDICT["OK"] + CNT_VERDICT["OK_NA"] + CNT_VERDICT["DEFECT"] == TOTAL_CELLS
assert CNT_VERDICT["DEFECT"] == sum(DEFECT_COUNTS.values()) == 53
assert CNT_VERDICT["OK_NA"] == NA_CELLS == 30
assert sum(CNT_DEFECT.values()) == 53
for code, n in DEFECT_COUNTS.items():
    assert CNT_DEFECT[code] == n, (code, CNT_DEFECT[code], n)
# 每市场/每字段缺陷分布下限
for m in MARKETS:
    assert CNT_BY_MKT[m] >= 6, (m, CNT_BY_MKT[m])
for f in FIELDS:
    assert CNT_BY_FIELD[f] >= 3, (f, CNT_BY_FIELD[f])
PLATFORM_DEFECTS = sum(CNT_DEFECT[c] for c in PLATFORM_CODES)
SILENT_DEFECTS = 53 - PLATFORM_DEFECTS
assert (PLATFORM_DEFECTS, SILENT_DEFECTS) == (35, 18)
print("verdicts:", dict(CNT_VERDICT))
print("defects:", dict(CNT_DEFECT))
print("by_market:", dict(CNT_BY_MKT), "by_field:", dict(CNT_BY_FIELD))
print("platform_logged=", PLATFORM_DEFECTS, "silent=", SILENT_DEFECTS)

# 修正导出全量复核：修正后所有格 = 期望值
for si in range(38):
    for mi in range(N_MKT):
        for f in FIELDS:
            ev, eu = export_cell(si, mi, f)
            cv, cu = expected(si, mi, f)
            if cv is None:
                assert ev is None and eu is None
            else:
                assert cu == TEMPLATE[MARKETS[mi]][f][0]
print("cells ok; required=", REQ_CELLS, "na=", NA_CELLS)
# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
INT = "0"
CACHE, EXPECT = {}, {}

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt:
        c.number_format = fmt
    if bold:
        c.font = HF if fill else Font(bold=True)
    if fill:
        c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center",
                            horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name)
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/" + raw
    sm = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s, coord), v in CACHE.items():
        byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items():
            z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows):
        self.rows = rows
        self.flat = [v for row in rows for v in row]

def flatten(value):
    if isinstance(value, XRange):
        return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value:
            out.extend(flatten(item))
        return out
    return [value]

def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))

def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)

def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0]))
               if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))

def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)

def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng))
                if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)

def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key:
            return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")

def excel_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value)

def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts

def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)

def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match):
        literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    import re as _re
    expr = _re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = _re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = _re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = _re.sub(r'\bFALSE\b', 'False', expr); expr = _re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value; return value
        from openpyxl.utils.datetime import to_excel
        from datetime import date as _date, datetime as _dt
        if isinstance(raw, (_date, _dt)):
            return float(to_excel(raw))
        return raw
    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)
    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]; mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5
    env = {'CELL': cell, 'IF': lambda condition, yes, no: yes if condition else no,
           'IFERROR': lambda value, fallback: value,
           'AND': lambda *args: all(flatten(args)), 'OR': lambda *args: any(flatten(args)),
           'ROUND': xl_round,
           'SUM': lambda *args: sum((float(v) for v in flatten(args)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs,
           'SUMIF': xsumif, 'SUMIFS': xsumifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s, 'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)

def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

def fnum(v):
    return None if v is None else float(v)

def spec_fmt(mi, f):
    """规格数值显示格式（按市场精度）。"""
    unit, dp, _ = TEMPLATE[MARKETS[mi]][f]
    return {0: "0", 1: "0.0", 2: "0.00"}[dp]

# ---------- 附件01：源规格主数据与平台字段模板 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
src_rows = []
for s in SKUS:
    src_rows.append([s["code"], s["name"], s["cat"],
                     fnum(s["vol"]), fnum(s["net"]), fnum(s["ship"]),
                     fnum(s["dim"][0]), fnum(s["dim"][1]), fnum(s["dim"][2]),
                     "是" if s["vol"] is not None else "否", s["note"]])
sheet_table(wb, "源规格主数据", f"{ENTITY} · 38个在售SKU源规格主数据（公制源单位）",
    ["SKU编码", "品名", "类目", "规格容量源值(ml)", "商品净重源值(g)", "物流重量源值(g)",
     "包装长(cm)", "包装宽(cm)", "包装高(cm)", "容量字段适用", "备注"],
    src_rows, [12, 22, 10, 14, 14, 14, 12, 12, 12, 12, 26],
    {4: "0.##", 5: "0.##", 6: "0.##", 7: "0.##", 8: "0.##", 9: "0.##", 10: "0.##", 11: "0.##"},
    ["源规格统一为公制：容量ml、重量g、尺寸cm；无液体容量SKU（干粉/膏体/器具）的容量字段不适用，"
     "对应市场导出该字段为空属正常，不计缺陷。"])
tpl_rows = []
for mi, m in enumerate(MARKETS):
    for f in FIELDS:
        unit, dp, mode = TEMPLATE[m][f]
        req = "条件必填(有源容量)" if f == "capacity" else "必填"
        note = {"cap": "液体容量换算", "wt": "净重换算", "ship": "毛重换算", "dim": "尺寸换算"}[mode]
        if MKT_SYS[m] == "CA" and mode != "ship":
            note += "（与源单位一致，仍需按市场精度舍入）"
        tpl_rows.append([m, MKT_NAME[m], f, FIELD_LABEL[f], unit, dp, req, note])
sheet_table(wb, "市场字段模板", f"{ENTITY} · 三市场规格字段模板（要求单位/精度/必填）",
    ["市场代码", "市场名称", "字段代码", "字段名称", "要求单位", "精度(小数位)", "必填性", "换算说明"],
    tpl_rows, [12, 14, 14, 12, 10, 12, 20, 44])
rule_rows = [
    ["比对范围", "38个在售SKU × 3个市场(Amazon US/Walmart US/Amazon CA) × 6个规格字段 = 684格全量比对",
     "历史导出批次EXP-2026-1202，导出日2026-12-02，复核基准日2026-12-15"],
    ["比对维度", "数值、单位、精度、舍入、空值、文本格式六个维度逐字段核验",
     "修正值=源规格×市场换算因子×市场精度(ROUND_HALF_UP)；人工改值记录优先于自动换算"],
    ["空值规则", "无源容量SKU的容量字段导出为空属正常(OK_NA)；有源值字段为空为EMPTY_VALUE缺陷",
     "其余5个字段全部SKU必填"],
    ["判定码", "一致OK / 不适用OK_NA / 8类缺陷码见下表", "缺陷码定义见'缺陷判定口径'表"],
]
sheet_table(wb, "比对口径", f"{ENTITY} · 全量比对口径与判定规则", ["口径项", "规则", "说明"], rule_rows, [14, 60, 60])
sheet_table(wb, "缺陷判定口径", f"{ENTITY} · 缺陷判定码定义（8类）",
    ["判定码", "中文类名", "判定规则", "典型表现"],
    [[c, DEFECT_LABEL[c],
      {"OZ_FLOZ_MIXUP": "容量字段单位码写成OZ(重量盎司)而非FLOZ(液体盎司)，数值正确",
       "UNIT_NOT_CONVERTED": "字段数值与单位均停留在源单位(ML/G/CM)，未执行目标市场换算",
       "WRONG_MARKET_RULE": "CA公制市场字段被套用英制规则(数值与单位均为英制)",
       "DECIMAL_TRUNCATION": "数值按截断而非ROUND_HALF_UP舍入，与正确值差一个精度位",
       "DOUBLE_CONVERSION": "换算因子被重复作用，数值量级异常偏小",
       "MANUAL_OVERRIDE_LOST": "存在人工改值记录但导出值回退为自动换算值",
       "EMPTY_VALUE": "必填字段导出值与单位均为空",
       "TEXT_FORMAT": "单位码为非法格式变体(大小写/分隔符/多余字符)"}[c],
      {"OZ_FLOZ_MIXUP": "8 fl oz 写成 8 oz",
       "UNIT_NOT_CONVERTED": "240 ml 直接上架美国站",
       "WRONG_MARKET_RULE": "Amazon CA 容量显示 8.1 fl oz",
       "DECIMAL_TRUNCATION": "应为8.5却截断为8.4",
       "DOUBLE_CONVERSION": "8.1 fl oz 被再次除以29.5735得0.3",
       "MANUAL_OVERRIDE_LOST": "人工值8.1被自动值8.5覆盖",
       "EMPTY_VALUE": "物流重量字段空白",
       "TEXT_FORMAT": "单位写成 fl oz / oz."}[c]] for c in DEFECT_LABEL if c not in ("OK", "OK_NA")],
    [20, 14, 66, 40])
wb.save(os.path.join(ATT, "附件01_源规格主数据与平台字段模板.xlsx"))

# ---------- 附件02：历史本地化导出（含缺陷的既有导出） ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
exp_rows = []
for si in range(38):
    for mi in range(N_MKT):
        s = SKUS[si]
        vals = [s["code"], MARKETS[mi], MKT_NAME[MARKETS[mi]], s["name"], s["cat"]]
        for f in FIELDS:
            ev, eu = export_cell(si, mi, f)
            vals += [fnum(ev), eu]
        exp_rows.append(vals)
sheet_table(wb, "历史本地化导出", f"{ENTITY} · 既有本地化规格导出（批次{EXPORT_BATCH}，待复核）",
    ["SKU编码", "市场", "市场名称", "品名", "类目",
     "容量值", "容量单位", "净重值", "净重单位", "物流值", "物流单位",
     "长值", "长单位", "宽值", "宽单位", "高值", "高单位"],
    exp_rows,
    [12, 10, 14, 20, 10] + [10, 10] * 6, None,
    ["本表为ERP旧版导出任务生成的既有导出，未经本次复核修正；数值单位以本表为准比对。"])
# 修正数值格式：按行市场应用精度（openpyxl fmt 按格设置，逐行覆盖）
ws = wb["历史本地化导出"]
for i, si in enumerate(range(38)):
    for mi in range(N_MKT):
        r = 4 + si * 3 + mi
        for k, f in enumerate(FIELDS):
            ws.cell(r, 6 + k * 2).number_format = spec_fmt(mi, f)
sheet_table(wb, "导出批次说明", f"{ENTITY} · 历史导出批次说明", ["项目", "内容"], [
    ["导出批次号", EXPORT_BATCH], ["导出日期", EXPORT_DATE],
    ["生成任务", "ERP旧版本地化导出任务（单位字典" + DICT_V_OLD + "规则）"],
    ["覆盖范围", "38个在售SKU × Amazon US / Walmart US / Amazon CA = 114条listing"],
    ["规格字段", "规格容量、商品净重、物流重量、包装长/宽/高 共6字段"],
    ["词典版本", f"本批次生成时生效词典{DICT_V_OLD}；{DICT_V_NEW}已于{DICT_NEW_DATE}生效"],
    ["已知风险", "旧任务存在单位混用、漏转、舍入与人工覆盖合并缺陷，须全量比对修正"],
], [18, 90])
wb.save(os.path.join(ATT, "附件02_历史本地化导出.xlsx"))

# ---------- 附件03：人工改值记录 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
mr_rows = []
for i, (si, mi, f, v, op, dt_, why) in enumerate(OVERRIDES, 1):
    s = SKUS[si]
    auto_v = auto_value(si, mi, f)
    unit, dp, _ = TEMPLATE[MARKETS[mi]][f]
    mr_rows.append([f"MR-{i:02d}", s["code"], MARKETS[mi], MKT_NAME[MARKETS[mi]],
                    FIELD_LABEL[f], fnum(auto_v), fnum(v), unit, op, dt_, why])
sheet_table(wb, "人工改值记录", f"{ENTITY} · 人工改值记录（{len(OVERRIDES)}条，优先于自动换算）",
    ["记录号", "SKU编码", "市场", "市场名称", "字段", "系统自动值", "人工修正值", "单位",
     "操作人", "改值日期", "改值原因"],
    mr_rows, [10, 12, 10, 14, 12, 12, 12, 8, 10, 12, 60],
    {6: "0.##", 7: "0.##"},
    ["人工改值记录为权威值：导出合并时人工值覆盖自动换算值；迁移后若导出值回退为自动值即为覆盖丢失缺陷。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 人工改值口径", ["项目", "说明"], [
    ["优先级", "人工改值记录 > 自动换算值；修正导出必须恢复人工值"],
    ["判定", "导出值=人工值→一致；导出值=自动值且≠人工值→MANUAL_OVERRIDE_LOST"],
    ["单位", "人工值沿用市场模板要求单位，不改变单位码"],
    ["范围", "本批次共6条改值记录，覆盖3个市场与容量/净重/物流/尺寸字段"],
], [14, 100])
wb.save(os.path.join(ATT, "附件03_人工改值记录.xlsx"))

# ---------- 附件04：单位字典版本与换算规则 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "词典版本", f"{ENTITY} · ERP单位字典版本沿革", ["版本", "生效日期", "状态", "关键变化"], [
    [DICT_V_OLD, "2026-08-01", "已废弃（历史导出所用）",
     "容量字段允许单位码oz（与重量盎司混用）；换算因子取四舍五入值：ml/fl oz=29.57、g/oz=28.35、g/lb=453.6、cm/in=2.54"],
    [DICT_V_NEW, DICT_NEW_DATE, "生效中（本次复核口径）",
     "容量字段单位码规范为FLOZ（液体盎司），OZ仅用于重量；换算因子采用精确值：ml/fl oz=29.5735295625、g/oz=28.349523125、g/lb=453.59237、g/kg=1000、cm/in=2.54；明确禁止重复换算与源单位直出"],
], [10, 14, 30, 100])
sheet_table(wb, "换算因子", f"{ENTITY} · 单位换算因子表（{DICT_V_NEW}）",
    ["源规格", "源单位", "目标(英制)", "英制单位", "精确因子(英制)", "目标(公制CA)", "公制单位", "精确因子(公制)"],
    [
        ["规格容量", "ml", "fl oz", "FLOZ", "1/29.5735295625", "ml", "ML", "1（恒等，按0位小数舍入）"],
        ["商品净重", "g", "oz", "OZ", "1/28.349523125", "g", "G", "1（恒等，按0位小数舍入）"],
        ["物流重量", "g", "lb", "LB", "1/453.59237", "kg", "KG", "1/1000"],
        ["包装长/宽/高", "cm", "in", "IN", "1/2.54", "cm", "CM", "1（恒等，按1位小数舍入）"],
    ], [12, 8, 10, 8, 22, 12, 8, 34])
sheet_table(wb, "单位码表", f"{ENTITY} · 单位代码表（{DICT_V_NEW}）",
    ["单位码", "含义", "类别", "状态", "使用规则"],
    [["ML", "毫升", "公制-容量", "有效", "CA站容量字段；源规格单位"],
     ["G", "克", "公制-重量", "有效", "CA站净重字段；源规格单位"],
     ["CM", "厘米", "公制-尺寸", "有效", "CA站尺寸字段；源规格单位"],
     ["KG", "千克", "公制-重量", "有效", "CA站物流重量字段"],
     ["FLOZ", "液体盎司", "英制-容量", "有效", "US站容量字段；禁止写成OZ"],
     ["OZ", "盎司(重量)", "英制-重量", "有效", "US站净重字段；容量字段禁用"],
     ["IN", "英寸", "英制-尺寸", "有效", "US站尺寸字段"],
     ["LB", "磅", "英制-重量", "有效", "US站物流重量字段"],
     ["oz(容量场景)", "液体盎司俗写", "非法混用", "废弃", "v3.1遗留写法，v3.2废弃"],
     ["floz / fl.oz / fl oz", "液体盎司变体", "非法格式", "废弃", "大小写与分隔符必须规范为FLOZ"]],
    [10, 18, 14, 10, 56])
sheet_table(wb, "舍入规则", f"{ENTITY} · 换算与舍入规则（{DICT_V_NEW}）", ["规则项", "规则", "说明"], [
    ["舍入方式", "ROUND_HALF_UP（四舍五入，远离零）", "禁止截断；各市场精度见平台字段模板"],
    ["精度执行", "先按精确因子换算再按市场精度舍入", "不得先舍入源值再换算"],
    ["重复换算", "禁止", "已换算值不得再次套用换算因子"],
    ["单位直出", "禁止", "源单位(ML/G/CM)不得直接作为US/CA导出单位"],
    ["市场匹配", "US站=英制(FLOZ/OZ/IN/LB)，CA站=公制(ML/G/CM/KG)", "跨市场套用规则视为缺陷"],
    ["人工覆盖", "人工改值记录优先于自动换算", "迁移合并不得丢失人工值"],
    ["空值", "仅无源容量SKU的容量字段可空", "其余必填字段为空即缺陷"],
], [14, 50, 70])
wb.save(os.path.join(ATT, "附件04_单位字典版本与换算规则.xlsx"))

# ---------- 附件05：最近90天刊登报错 ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
ERR_CODE = {"OZ_FLOZ_MIXUP": "SPEC-UNIT-101", "UNIT_NOT_CONVERTED": "SPEC-UNIT-102",
            "WRONG_MARKET_RULE": "SPEC-UNIT-103", "DOUBLE_CONVERSION": "SPEC-VAL-201",
            "EMPTY_VALUE": "SPEC-REQ-301", "TEXT_FORMAT": "SPEC-UNIT-104"}
ERR_MSG = {
    "OZ_FLOZ_MIXUP": "容量字段单位须为fl oz，收到oz（液体盎司与重量盎司混用）",
    "UNIT_NOT_CONVERTED": "字段仍为源单位{u}，目标市场要求{r}，未执行换算",
    "WRONG_MARKET_RULE": "CA站点要求公制单位，收到{u}",
    "DOUBLE_CONVERSION": "数值与净含量不匹配，疑似重复换算",
    "EMPTY_VALUE": "必填规格字段为空",
    "TEXT_FORMAT": "单位代码'{u}'格式非法",
}
log_rows = []
log_meta = []   # (si, mi, f) 与 log_rows 平行，供缺陷明细证据编号回填
log_seq = 0
platform_cells = sorted([c for c in PLAN_MAP if PLAN_MAP[c] in PLATFORM_CODES],
                        key=lambda c: (c[0] * 3 + c[1], FIELDS.index(c[2])))
for k, (si, mi, f) in enumerate(platform_cells):
    code = PLAN_MAP[(si, mi, f)]
    ev, eu = export_cell(si, mi, f)
    exp_v, exp_u = expected(si, mi, f)
    d = date(2026, 10, 6) + timedelta(days=k * 2)
    if d > date(2026, 12, 12):
        d = date(2026, 12, 12) - timedelta(days=(k % 7))
    msg = ERR_MSG[code].format(u=eu or "空", r=exp_u or "?")
    log_seq += 1
    log_rows.append([d.isoformat(), MKT_NAME[MARKETS[mi]], SKUS[si]["code"], MARKETS[mi],
                     FIELD_LABEL[f], ERR_CODE[code], msg, "未解决", f"ERR-{log_seq:03d}"])
    log_meta.append((si, mi, f))
# 已解决历史报错（当前导出对应格为一致，属此前已修正缺陷）
ok_pool = sorted([c for c in cell_list() if CELL_VERDICT[c] == ("OK", None)], key=scatter_key)
resolved_cells = [ok_pool[i] for i in (0, 7, 15, 23, 31, 39)]
RES_MSG = ["历史单位混用(oz/fl oz)，已修正", "历史源单位直出，已修正",
           "历史舍入截断，已修正", "历史单位格式非法，已修正",
           "历史重复换算，已修正", "历史必填字段缺失，已补录"]
for j, (si, mi, f) in enumerate(resolved_cells):
    d = date(2026, 9, 18) + timedelta(days=j * 3)
    log_seq += 1
    log_rows.append([d.isoformat(), MKT_NAME[MARKETS[mi]], SKUS[si]["code"], MARKETS[mi],
                     FIELD_LABEL[f], "SPEC-HIST-9", RES_MSG[j], "已解决", f"ERR-{log_seq:03d}"])
    log_meta.append(None)
# 按日期排序并重编报错编号；同步建立 缺陷格->ERR编号 映射
order = sorted(range(len(log_rows)), key=lambda i: (log_rows[i][0], i))
sorted_rows = [log_rows[i] for i in order]
sorted_meta = [log_meta[i] for i in order]
ERR_MAP = {}
for i, r in enumerate(sorted_rows, 1):
    r[8] = f"ERR-{i:03d}"
    if sorted_meta[i - 1] is not None:
        ERR_MAP[sorted_meta[i - 1]] = r[8]
log_rows = sorted_rows
assert len(ERR_MAP) == len(platform_cells) == PLATFORM_DEFECTS
sheet_table(wb, "报错明细", f"{ENTITY} · 最近90天刊登报错（截至{REVIEW_DATE.isoformat()}）",
    ["报错日期", "平台", "SKU编码", "市场", "字段", "平台错误码", "错误信息", "状态", "报错编号"],
    log_rows, [12, 14, 12, 10, 12, 14, 70, 10, 10],
    {1: "yyyy-mm-dd"},
    ["未解决条目与当前导出的平台可判定缺陷一一对应；小数截断与人工覆盖丢失通常不产生平台报错，"
     "须通过全量字段比对发现；已解决条目为此前缺陷修复留痕。"])
sheet_table(wb, "口径说明", f"{ENTITY} · 报错日志口径", ["项目", "说明"], [
    ["覆盖范围", "2026-09-16至2026-12-15平台刊登校验报错"],
    ["可判定缺陷", "单位混用/漏转/错配、重复换算、空值、文本格式可被平台校验拦截"],
    ["静默缺陷", "小数截断、旧字典系数残留、人工覆盖丢失不产生平台报错，必须全量比对"],
    ["状态", "未解决=当前导出仍存在；已解决=此前缺陷已修复留痕"],
], [14, 100])
wb.save(os.path.join(ATT, "附件05_最近90天刊登报错.xlsx"))
print("attachments saved; error_log rows=", len(log_rows))
# ---------- deliverable ----------
FLD_BLOCKS = {  # field -> (导出值,导出单位,修正值,修正单位,判定码) 在明细表中的列号
    "capacity": (13, 14, 15, 16, 17), "net_weight": (18, 19, 20, 21, 22),
    "ship_weight": (23, 24, 25, 26, 27), "dim_L": (28, 29, 30, 31, 32),
    "dim_W": (33, 34, 35, 36, 37), "dim_H": (38, 39, 40, 41, 42),
}
# 行键/明细行位：si 外 mi 内，与总表一致（第4行起）
def listing_row(si, mi):
    return 4 + si * 3 + mi

wb = openpyxl.Workbook(); wb.remove(wb.active)

# ===== Sheet1 修正导出总表 =====
ws = wb.create_sheet("修正导出总表")
tot_cols = ["SKU编码", "市场", "市场名称", "品名", "类目",
            "容量值", "容量单位", "净重值", "净重单位", "物流值", "物流单位",
            "长值", "长单位", "宽值", "宽单位", "高值", "高单位", "缺陷标记"]
ws.cell(1, 1, f"{ENTITY} · 本地化商品规格导出修正表（{REVIEW_DATE.isoformat()}复核）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(tot_cols))
for j, h in enumerate(tot_cols, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
VALUE_COLS = {"capacity": 6, "net_weight": 8, "ship_weight": 10,
              "dim_L": 12, "dim_W": 14, "dim_H": 16}
UNIT_COLS = {"capacity": 7, "net_weight": 9, "ship_weight": 11,
             "dim_L": 13, "dim_W": 15, "dim_H": 17}
DETAIL_FIX_COL = {f: FLD_BLOCKS[f][2] for f in FIELDS}   # 明细修正值列
for si in range(38):
    for mi in range(N_MKT):
        r = listing_row(si, mi); s = SKUS[si]
        row_vals = [s["code"], MARKETS[mi], MKT_NAME[MARKETS[mi]], s["name"], s["cat"]]
        for j, v in enumerate(row_vals, 1):
            put(ws, r, j, v)
        for f in FIELDS:
            exp_v, exp_u = expected(si, mi, f)
            vc = VALUE_COLS[f]; uc = UNIT_COLS[f]
            if exp_v is None:
                put(ws, r, vc, None); put(ws, r, uc, None)
            else:
                dcol = get_column_letter(DETAIL_FIX_COL[f])
                put(ws, r, vc, (f"='字段比对明细'!{dcol}{r}", float(exp_v)), fmt=spec_fmt(mi, f))
                put(ws, r, uc, exp_u)
        # 缺陷标记
        codes = [PLAN_MAP[(si, mi, f)] for f in FIELDS if (si, mi, f) in PLAN_MAP]
        if not codes:
            flag = "无缺陷"
        else:
            cnt = Counter(codes)
            flag = "、".join(f"{c}×{n}" if n > 1 else c for c, n in cnt.items())
        put(ws, r, 18, flag)
autowidth(ws, [12, 10, 14, 20, 10] + [10, 10] * 6 + [10, 46])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# ===== Sheet2 字段比对明细 =====
ws = wb.create_sheet("字段比对明细")
det_headers = ["行键", "SKU编码", "市场", "市场名称", "品名", "类目",
               "源容量ml", "源净重g", "源物流重g", "源长cm", "源宽cm", "源高cm"]
for f in FIELDS:
    det_headers += [f"{FIELD_LABEL[f]}导出值", f"{FIELD_LABEL[f]}导出单位",
                    f"{FIELD_LABEL[f]}修正值", f"{FIELD_LABEL[f]}修正单位", f"{FIELD_LABEL[f]}判定"]
ws.cell(1, 1, f"{ENTITY} · 114条listing × 6字段 = 684格全量比对明细").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_headers))
for j, h in enumerate(det_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 42
for si in range(38):
    for mi in range(N_MKT):
        r = listing_row(si, mi); s = SKUS[si]
        base = [f"{s['code']}|{MARKETS[mi]}", s["code"], MARKETS[mi], MKT_NAME[MARKETS[mi]],
                s["name"], s["cat"], fnum(s["vol"]), fnum(s["net"]), fnum(s["ship"]),
                fnum(s["dim"][0]), fnum(s["dim"][1]), fnum(s["dim"][2])]
        for j, v in enumerate(base, 1):
            put(ws, r, j, v, fmt="0.##" if 7 <= j <= 12 else None)
        for f in FIELDS:
            ev, eu = export_cell(si, mi, f)
            cv, cu = expected(si, mi, f)
            verdict, code = CELL_VERDICT[(si, mi, f)]
            j0 = FLD_BLOCKS[f][0]
            put(ws, r, j0, fnum(ev), fmt=spec_fmt(mi, f))
            put(ws, r, j0 + 1, eu)
            put(ws, r, j0 + 2, fnum(cv), fmt=spec_fmt(mi, f) if cv is not None else None)
            put(ws, r, j0 + 3, cu)
            put(ws, r, j0 + 4, code if verdict == "DEFECT" else verdict)
autowidth(ws, [16, 12, 10, 14, 20, 10, 11, 11, 11, 10, 10, 10] + [10, 9] * 6 + [16] * 6)
wrap_all(ws, 1); ws.freeze_panes = "A4"

# ===== Sheet3 缺陷明细 =====
DISPOSE = {"OZ_FLOZ_MIXUP": "单位码改为FLOZ，数值不变", "UNIT_NOT_CONVERTED": "按市场换算因子重算数值并改为目标单位",
           "WRONG_MARKET_RULE": "改为CA公制单位与对应公制数值", "DECIMAL_TRUNCATION": "按ROUND_HALF_UP重算数值",
           "DOUBLE_CONVERSION": "按单次换算重算数值", "MANUAL_OVERRIDE_LOST": "恢复人工改值记录值",
           "EMPTY_VALUE": "补齐必填字段值与单位", "TEXT_FORMAT": "单位码规范化为标准代码"}
OV_ID = {(si, mi, f): f"MR-{i + 1:02d}" for i, (si, mi, f, *_r) in enumerate(OVERRIDES)}
defect_rows = []
for si, mi, f, code in sorted(PLAN, key=lambda p: (p[1], p[0], FIELDS.index(p[2]))):
    s = SKUS[si]
    ev, eu = export_cell(si, mi, f)
    cv, cu = expected(si, mi, f)
    if code in PLATFORM_CODES:
        etype, eno = "刊登报错", ERR_MAP[(si, mi, f)]
    elif code == "MANUAL_OVERRIDE_LOST":
        etype, eno = "人工改值记录", OV_ID[(si, mi, f)]
    else:
        etype, eno = "全量复算", "—"
    defect_rows.append([f"{s['code']}|{MARKETS[mi]}", s["code"], MARKETS[mi], MKT_NAME[MARKETS[mi]],
                        s["name"], s["cat"], f, FIELD_LABEL[f], code, DEFECT_LABEL[code],
                        fnum(ev), eu, fnum(cv), cu, etype, eno, DISPOSE[code]])
ws = wb.create_sheet("缺陷明细")
df_headers = ["行键", "SKU编码", "市场", "市场名称", "品名", "类目", "字段代码", "字段名",
              "缺陷码", "缺陷类名", "导出值", "导出单位", "修正值", "修正单位", "证据类型", "证据编号", "处置说明"]
ws.cell(1, 1, f"{ENTITY} · 原导出缺陷明细（{len(defect_rows)}格，按市场/SKU/字段排序）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(df_headers))
for j, h in enumerate(df_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 30
for i, row in enumerate(defect_rows, 4):
    for j, v in enumerate(row, 1):
        put(ws, i, j, v, fmt="0.##" if j in (11, 13) else None)
autowidth(ws, [16, 12, 10, 14, 20, 10, 12, 10, 20, 12, 10, 10, 10, 10, 12, 10, 44])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# ===== Sheet4 独立复算 =====
ws = wb.create_sheet("独立复算")
rc_headers = ["行键", "字段", "源值", "换算系数", "精度(位)", "覆盖值(-1=无)", "要求单位",
              "复算修正值", "比对修正值", "差异", "一致性", "来源标记"]
ws.cell(1, 1, f"{ENTITY} · 独立复算（源值×精确因子→市场精度舍入；人工覆盖优先）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(rc_headers))
for j, h in enumerate(rc_headers, 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 34
rc_row = 4
RC_MAP = {}
for si in range(38):
    for mi in range(N_MKT):
        for f in FIELDS:
            if not has_src(si, f):
                continue
            s = SKUS[si]
            key = (MKT_SYS[MARKETS[mi]], TEMPLATE[MARKETS[mi]][f][2])
            ov = OV_MAP.get((si, mi, f))
            exp_v, exp_u = expected(si, mi, f)
            vals = [f"{s['code']}|{MARKETS[mi]}", FIELD_LABEL[f], fnum(src_val(si, f)),
                    FACTOR_FLT[key], TEMPLATE[MARKETS[mi]][f][1],
                    fnum(ov[0]) if ov else -1, exp_u, None, fnum(exp_v)]
            put(ws, rc_row, 1, vals[0]); put(ws, rc_row, 2, vals[1])
            put(ws, rc_row, 3, vals[2], fmt="0.##"); put(ws, rc_row, 4, vals[3], fmt="0.000000000000")
            put(ws, rc_row, 5, vals[4], fmt="0"); put(ws, rc_row, 6, vals[5], fmt="0.##")
            put(ws, rc_row, 7, vals[6])
            put(ws, rc_row, 8, (f"=IF(F{rc_row}<0,ROUND(C{rc_row}*D{rc_row},E{rc_row}),F{rc_row})",
                                 float(exp_v)), fmt="0.##")
            put(ws, rc_row, 9, vals[8], fmt="0.##")
            put(ws, rc_row, 10, (f"=ROUND(H{rc_row}-I{rc_row},6)", 0.0), fmt="0.000000")
            put(ws, rc_row, 11, (f'=IF(ABS(J{rc_row})<0.000001,"一致","不一致")', "一致"))
            put(ws, rc_row, 12, (f'=IF(F{rc_row}<0,"自动换算","人工覆盖")',
                                  "人工覆盖" if ov else "自动换算"))
            RC_MAP[(si, mi, f)] = rc_row
            rc_row += 1
assert rc_row - 4 == REQ_CELLS == 654
RC_LAST = rc_row - 1
autowidth(ws, [16, 10, 10, 16, 10, 12, 10, 12, 12, 10, 10, 12])
wrap_all(ws, 1); ws.freeze_panes = "A4"

# ===== Sheet5 市场字段模板 =====
ws = wb.create_sheet("市场字段模板")
ws.cell(1, 1, f"{ENTITY} · 市场规格字段模板与换算因子（{DICT_V_NEW}）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=8)
ws.cell(3, 1, "市场规格字段模板").font = HF; ws.cell(3, 1).fill = HDR
for j, h in enumerate(["市场", "市场名称", "字段", "字段名", "要求单位", "精度(位)", "必填", "换算规则"], 1):
    put(ws, 4, j, h, bold=True, fill=HDR)
r = 5
for mi, m in enumerate(MARKETS):
    for f in FIELDS:
        unit, dp, mode = TEMPLATE[m][f]
        rule = {("US", "cap"): "ml÷29.5735295625→fl oz", ("US", "wt"): "g÷28.349523125→oz",
                ("US", "ship"): "g÷453.59237→lb", ("US", "dim"): "cm÷2.54→in",
                ("CA", "ship"): "g÷1000→kg"}.get((MKT_SYS[m], mode), "源值×1（恒等）")
        req = "条件必填" if f == "capacity" else "必填"
        for j, v in enumerate([m, MKT_NAME[m], f, FIELD_LABEL[f], unit, dp, req, rule], 1):
            put(ws, r, j, v, fmt="0" if j == 6 else None)
        r += 1
r += 1
ws.cell(r, 1, "换算因子（精确值）").font = HF; ws.cell(r, 1).fill = HDR
for j, h in enumerate(["源规格", "源单位", "英制目标", "因子", "公制CA目标", "因子", "", ""], 1):
    put(ws, r + 1, j, h, bold=True, fill=HDR)
factor_rows = [("规格容量", "ml", "fl oz(FLOZ)", "÷29.5735295625", "ml(ML)", "×1"),
               ("商品净重", "g", "oz(OZ)", "÷28.349523125", "g(G)", "×1"),
               ("物流重量", "g", "lb(LB)", "÷453.59237", "kg(KG)", "÷1000"),
               ("包装尺寸", "cm", "in(IN)", "÷2.54", "cm(CM)", "×1")]
for i, row in enumerate(factor_rows):
    for j, v in enumerate(list(row) + ["", ""], 1):
        put(ws, r + 2 + i, j, v)
autowidth(ws, [10, 14, 12, 10, 10, 10, 10, 30]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ===== Sheet6 判定与口径 =====
ws = wb.create_sheet("判定与口径")
ws.cell(1, 1, f"{ENTITY} · 缺陷判定码与复核口径").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=5)
ws.cell(3, 1, "缺陷判定码（8类）").font = HF; ws.cell(3, 1).fill = HDR
for j, h in enumerate(["判定码", "类名", "判定规则", "示例", "证据类型"], 1):
    put(ws, 4, j, h, bold=True, fill=HDR)
EVID = {"OZ_FLOZ_MIXUP": "刊登报错", "UNIT_NOT_CONVERTED": "刊登报错", "WRONG_MARKET_RULE": "刊登报错",
        "DOUBLE_CONVERSION": "刊登报错", "EMPTY_VALUE": "刊登报错", "TEXT_FORMAT": "刊登报错",
        "DECIMAL_TRUNCATION": "全量复算", "MANUAL_OVERRIDE_LOST": "人工改值记录"}
RULE = {"OZ_FLOZ_MIXUP": "容量字段单位码为OZ而非FLOZ，数值正确", "UNIT_NOT_CONVERTED": "数值与单位均停留源单位",
        "WRONG_MARKET_RULE": "CA公制市场被套用英制规则", "DECIMAL_TRUNCATION": "截断代替ROUND_HALF_UP",
        "DOUBLE_CONVERSION": "换算因子重复作用", "MANUAL_OVERRIDE_LOST": "人工值被自动值覆盖",
        "EMPTY_VALUE": "必填字段值与单位均空", "TEXT_FORMAT": "单位码非法格式变体"}
EXAM = {"OZ_FLOZ_MIXUP": "8.1 oz（应为8.1 fl oz）", "UNIT_NOT_CONVERTED": "250 ML直出US站",
        "WRONG_MARKET_RULE": "CA站8.1 FLOZ（应为240 ML）", "DECIMAL_TRUNCATION": "8.4（应为8.5）",
        "DOUBLE_CONVERSION": "0.3 fl oz（应为8.1）", "MANUAL_OVERRIDE_LOST": "8.5（人工值8.1）",
        "EMPTY_VALUE": "物流重量空白", "TEXT_FORMAT": "单位写fl oz"}
for i, c in enumerate([c for c in DEFECT_LABEL if c not in ("OK", "OK_NA")]):
    for j, v in enumerate([c, DEFECT_LABEL[c], RULE[c], EXAM[c], EVID[c]], 1):
        put(ws, 5 + i, j, v)
r = 14
ws.cell(r, 1, "关键口径").font = HF; ws.cell(r, 1).fill = HDR
for j, h in enumerate(["口径项", "规则"], 1):
    put(ws, r + 1, j, h, bold=True, fill=HDR)
notes = [
    ("比对范围", "38 SKU × 3市场 × 6字段 = 684格；无源容量SKU的容量字段为空属正常(OK_NA)"),
    ("修正优先级", "人工改值记录 > 自动换算；修正值=源规格×市场精确因子→市场精度ROUND_HALF_UP"),
    ("单位规则", "US站=英制(FLOZ/OZ/IN/LB)，CA站=公制(ML/G/CM/KG)；容量禁用OZ"),
    ("字典版本", f"历史导出按{DICT_V_OLD}生成；{DICT_V_NEW}({DICT_NEW_DATE}生效)为复核口径；两版因子在市场精度下结果一致"),
    ("平台可判定", "单位/格式/空值/超范围缺陷可被平台报错覆盖；截断与覆盖丢失为静默缺陷须全量比对"),
    ("回归校验", "修正后654个必填格独立复算差异=0；单位合规抽查通过；缺陷计数与证据闭合"),
]
for i, (k, v) in enumerate(notes):
    put(ws, r + 2 + i, 1, k, bold=True); put(ws, r + 2 + i, 2, v)
autowidth(ws, [20, 14, 46, 30, 14, 60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ===== Sheet7 回归校验 =====
ws = wb.create_sheet("回归校验")
ws.cell(1, 1, f"{ENTITY} · 修正后回归校验（全部自动复算）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=6)
for j, h in enumerate(["核验项", "公式值", "期望值", "差异", "结果", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
checks = []
for code in ["OZ_FLOZ_MIXUP", "UNIT_NOT_CONVERTED", "WRONG_MARKET_RULE", "DECIMAL_TRUNCATION",
             "DOUBLE_CONVERSION", "MANUAL_OVERRIDE_LOST", "EMPTY_VALUE", "TEXT_FORMAT"]:
    checks.append((f"原导出缺陷·{DEFECT_LABEL[code]}",
                   (f'=COUNTIF(\'缺陷明细\'!$I$4:$I${3 + len(defect_rows)},"{code}")', CNT_DEFECT[code]),
                   INT, "缺陷明细判定码计数"))
checks += [
    ("原导出缺陷合计", (f"=COUNTA('缺陷明细'!$A$4:$A${3 + len(defect_rows)})", len(defect_rows)), INT, "缺陷明细行数"),
    ("比对格数闭合", ("=COUNTA('字段比对明细'!$A$4:$A$117)*6", TOTAL_CELLS), INT, "114行×6字段"),
    ("不适用空值格数", ("=COUNTIF('字段比对明细'!$Q$4:$Q$117,\"OK_NA\")", NA_CELLS), INT, "容量字段NA"),
    ("复算行数", (f"=COUNTA('独立复算'!$A$4:$A${RC_LAST})", REQ_CELLS), INT, "必填格复算"),
    ("复算不一致格数", (f"=COUNTIF('独立复算'!$K$4:$K${RC_LAST},\"不一致\")", 0), INT, "差异容差1e-6"),
    ("复算差异合计", (f"=SUM('独立复算'!$J$4:$J${RC_LAST})", 0.0), "0.000000", "全部差异=0"),
    ("人工覆盖恢复数", (f"=COUNTIF('独立复算'!$L$4:$L${RC_LAST},\"人工覆盖\")", len(OVERRIDES)), INT, "改值记录数"),
    ("比对明细行数", ("=COUNTA('字段比对明细'!$A$4:$A$117)", 114), INT, "listing行数"),
    ("修正导出行数", ("=COUNTA('修正导出总表'!$A$4:$A$117)", 114), INT, "listing行数"),
    ("刊登报错证据数", (f"=COUNTIF('缺陷明细'!$O$4:$O${3 + len(defect_rows)},\"刊登报错\")", PLATFORM_DEFECTS), INT, "附件05未解决对应"),
    ("人工改值证据数", (f"=COUNTIF('缺陷明细'!$O$4:$O${3 + len(defect_rows)},\"人工改值记录\")", len(OVERRIDES)), INT, "附件03对应"),
    ("全量复算证据数", (f"=COUNTIF('缺陷明细'!$O$4:$O${3 + len(defect_rows)},\"全量复算\")", CNT_DEFECT["DECIMAL_TRUNCATION"]), INT, "静默缺陷"),
    ("证据合计", (f"=COUNTA('缺陷明细'!$O$4:$O${3 + len(defect_rows)})", len(defect_rows)), INT, "证据闭合"),
]
unit_checks = [("AMZ-US", "G", "FLOZ", 28, "容量"), ("WMT-US", "G", "FLOZ", 28, "容量"),
               ("AMZ-CA", "G", "ML", 28, "容量"), ("AMZ-US", "I", "OZ", 38, "净重"),
               ("AMZ-CA", "I", "G", 38, "净重"), ("AMZ-US", "K", "LB", 38, "物流"),
               ("AMZ-CA", "K", "KG", 38, "物流"), ("AMZ-US", "M", "IN", 38, "包装长"),
               ("AMZ-CA", "M", "CM", 38, "包装长")]
for m, ucol, unit, exp_n, fname in unit_checks:
    colL = get_column_letter({"G": 7, "I": 9, "K": 11, "M": 13}[ucol])
    checks.append((f"{m}{fname}单位={unit}",
                   (f"=COUNTIFS('修正导出总表'!$B$4:$B$117,\"{m}\",'修正导出总表'!${colL}$4:${colL}$117,\"{unit}\")", exp_n),
                   INT, "单位合规抽查"))
for i, (name, (fml, exp), fmt, note) in enumerate(checks, 4):
    put(ws, i, 1, name)
    put(ws, i, 2, (fml, float(exp) if isinstance(exp, float) else exp), fmt=fmt)
    put(ws, i, 3, exp, fmt=fmt)
    put(ws, i, 4, (f"=ROUND(B{i}-C{i},6)", 0.0), fmt="0.000000")
    put(ws, i, 5, (f'=IF(ABS(D{i})<0.000001,"通过","失败")', "通过"))
    put(ws, i, 6, note)
ws.cell(len(checks) + 6, 1, "全部核验项差异必须为0；任一失败即回归不通过。").font = NF
ws.merge_cells(start_row=len(checks) + 6, start_column=1, end_row=len(checks) + 6, end_column=6)
autowidth(ws, [26, 12, 12, 12, 10, 30]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# ===== Sheet8 统计与说明 =====
n_formula = sum(1 for w in wb for row in w for c in row if c.data_type == 'f')
n_cache = len(EXPECT)
ws = wb.create_sheet("统计与说明")
ws.cell(1, 1, f"{ENTITY} · 复核统计与口径说明").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=4)
for j, h in enumerate(["统计项", "数值", "口径", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
stat_rows = [
    ("在售SKU数", 38, "源规格主数据", "4类目：奶瓶/辅食/洗护/喂养器具"),
    ("市场数", 3, "Amazon US/Walmart US/Amazon CA", "US站英制、CA站公制"),
    ("规格字段数", 6, "容量/净重/物流/长/宽/高", "逐字段比对"),
    ("比对总格数", TOTAL_CELLS, "38×3×6", "全量比对"),
    ("必填比对格数", REQ_CELLS, "有源值字段", "独立复算范围"),
    ("不适用空值格数", NA_CELLS, "无源容量SKU容量字段", "OK_NA"),
    ("原导出缺陷格数", len(defect_rows), "8类缺陷码", "见缺陷明细"),
    ("平台可判定缺陷", PLATFORM_DEFECTS, "附件05未解决对应", "单位/格式/空值/超范围"),
    ("静默缺陷", SILENT_DEFECTS, "截断12+覆盖丢失6", "平台报错不可见"),
    ("人工改值记录", len(OVERRIDES), "附件03", "全部恢复"),
    ("复算不一致格数", 0, "差异容差1e-6", "回归校验"),
    ("交付物公式数", n_formula, "真实公式", "OOXML缓存同步"),
    ("交付物缓存数", n_cache, "公式缓存值", "回读零误差"),
]
for i, (k, v, rule, note) in enumerate(stat_rows, 4):
    put(ws, i, 1, k); put(ws, i, 2, v, fmt="0" if isinstance(v, int) else "0.##")
    put(ws, i, 3, rule); put(ws, i, 4, note)
for k, n in enumerate([
    "修正原则：修正值=源规格×市场精确换算因子→市场精度ROUND_HALF_UP；人工改值记录优先。",
    "单位规则：US站英制(FLOZ/OZ/IN/LB)，CA站公制(ML/G/CM/KG)；容量字段禁用OZ。",
    "空值规则：仅无源容量SKU的容量字段可空；其余必填字段为空即EMPTY_VALUE缺陷。",
    "证据链：平台可判定缺陷对应附件05未解决报错；覆盖丢失对应附件03改值记录；截断由全量复算发现。",
    "勾稽：684格=601一致+30不适用+53缺陷；缺陷=35平台可判定+18静默；证据合计=53。",
], 22):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=4)
autowidth(ws, [18, 12, 24, 60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err)
out = os.path.join(DEL, "本地化商品规格导出修正与回归校验.xlsx")
save_cached(wb, out)
print("saved", out, "formulas=", n_formula, "cache=", n_cache)
# ---------- stats.json ----------
NO_CAP_SKUS = sum(1 for s in SKUS if s["vol"] is None)
stats = {
    "tid": TID, "entity": ENTITY, "company": COMPANY,
    "review_date": REVIEW_DATE.isoformat(),
    "dict_versions": {"historical_export": DICT_V_OLD, "review_baseline": DICT_V_NEW,
                      "dict_v_new_effective": DICT_NEW_DATE},
    "export_batch": EXPORT_BATCH, "export_date": EXPORT_DATE,
    "skus": len(SKUS), "markets": N_MKT, "fields": N_FLD,
    "total_cells": TOTAL_CELLS, "required_cells": REQ_CELLS, "na_cells": NA_CELLS,
    "skus_without_capacity": NO_CAP_SKUS,
    "verdicts": {"OK": CNT_VERDICT["OK"], "OK_NA": CNT_VERDICT["OK_NA"],
                 "DEFECT": CNT_VERDICT["DEFECT"]},
    "defects_total": len(PLAN),
    "defects_by_code": {c: CNT_DEFECT[c] for c in
                        ["OZ_FLOZ_MIXUP", "UNIT_NOT_CONVERTED", "WRONG_MARKET_RULE",
                         "DECIMAL_TRUNCATION", "DOUBLE_CONVERSION",
                         "MANUAL_OVERRIDE_LOST", "EMPTY_VALUE", "TEXT_FORMAT"]},
    "defects_by_market": {m: CNT_BY_MKT[m] for m in MARKETS},
    "defects_by_field": {f: CNT_BY_FIELD[f] for f in FIELDS},
    "platform_defects": PLATFORM_DEFECTS, "silent_defects": SILENT_DEFECTS,
    "silent_breakdown": {"DECIMAL_TRUNCATION": CNT_DEFECT["DECIMAL_TRUNCATION"],
                         "MANUAL_OVERRIDE_LOST": CNT_DEFECT["MANUAL_OVERRIDE_LOST"]},
    "manual_overrides": len(OVERRIDES),
    "error_log_rows": 41, "error_log_unresolved": 35, "error_log_resolved": 6,
    "regression": {"recompute_rows": REQ_CELLS, "diff_tolerance": 1e-6,
                   "max_abs_diff": 0.0, "unit_checks": 9, "unit_checks_pass": 9},
    "deliverable_formulas": n_formula, "deliverable_cache": n_cache,
    "formula_semantics_max_error": err,
    "attachments": ["附件01_源规格主数据与平台字段模板.xlsx",
                    "附件02_历史本地化导出.xlsx", "附件03_人工改值记录.xlsx",
                    "附件04_单位字典版本与换算规则.xlsx", "附件05_最近90天刊登报错.xlsx"],
    "deliverable": "本地化商品规格导出修正与回归校验.xlsx",
    "defect_cells": [{"sku": SKUS[si]["code"], "market": MARKETS[mi],
                      "field": f, "field_label": FIELD_LABEL[f], "code": code,
                      "export": [str(export_cell(si, mi, f)[0]), export_cell(si, mi, f)[1]],
                      "corrected": [str(expected(si, mi, f)[0]), expected(si, mi, f)[1]]}
                     for si, mi, f, code in PLAN],
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as fo:
    json.dump(stats, fo, ensure_ascii=False, indent=1)
print("stats.json written")

# ---------- spec.json ----------
SKILL_DESC = ("商品本地化上市工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，"
              "覆盖商品从源数据到多市场多渠道上架的本地化适配全流程，包括类目映射、属性本地化、规格单位换算、"
              "合规申报要素、页面发布与税费配置。本任务聚焦规格单位本地化：将公制源规格按市场计量体系换算为"
              "英制/公制本地单位，核验精度与舍入，并对现有本地化导出做全量比对修正。")
ROLES_TXT = "跨境运营专员、商品运营专员、Listing运营专员、海外仓运营"
ABILITY_TXT = ("本地化商品规格单位 ||| 公制-英制单位换算 ||| 精度与舍入规则执行 ||| 市场规格字段要求核对 ||| "
               "本地化规格导出错误核验 ||| 换算表输出 [5/6]")

PROMPT_TXT = (
    "你是棉朵BloomBaby跨境运营专员。公司ERP单位字典已于2026-11-20从v3.1升级至v3.2。"
    "历史本地化导出批次EXP-2026-1202（2026-12-02生成，按v3.1规则）覆盖38个在售SKU在"
    "Amazon US、Walmart US、Amazon CA三个市场的商品规格。请对既有导出做迁移后全量比对修正：\n\n"
    "1. 以附件01源规格主数据与平台字段模板、附件04单位字典版本与换算规则为口径基准，"
    "确认v3.2生效规则与三市场字段模板（要求单位/精度/必填）。\n"
    "2. 对38×3=114条listing×6规格字段（规格容量、商品净重、物流重量、包装长/宽/高）共684格，"
    "与附件02历史本地化导出逐格比对数值、单位、精度、舍入、空值和文本格式。\n"
    "3. 按判定码体系识别8类缺陷：oz/fl oz混用、单位漏转、市场单位错配、小数截断、重复换算、"
    "手工覆盖丢失、空值缺失、文本格式；其中平台刊登报错可覆盖6类，截断与覆盖丢失为静默缺陷须全量比对发现；"
    "附件03人工改值记录优先于自动换算，附件05最近90天刊登报错用于佐证平台可判定缺陷。\n"
    "4. 输出修正后本地化规格导出：修正值=源规格×市场精确换算因子→市场精度ROUND_HALF_UP，"
    "人工覆盖格取改值记录值。\n"
    "5. 建立回归校验：全部必填比对格独立复算差异须为0；缺陷计数、证据链与市场单位合规全部闭合。\n\n"
    "交付物《本地化商品规格导出修正与回归校验.xlsx》须含8个工作表：修正导出总表（114行）、"
    "字段比对明细（逐格导出值/修正值/判定码）、缺陷明细（逐格缺陷码与证据编号）、独立复算（逐格公式复算）、"
    "市场字段模板、判定与口径、回归校验（自动复算核验项）、统计与说明；关键结论须用真实公式联动，"
    "可由附件独立复算。")

STEPS_TXT = [
    "锁定复核口径：确认ERP单位字典v3.2（2026-11-20生效）为唯一换算基准，US站英制（FLOZ/OZ/IN/LB）、"
    "CA站公制（ML/G/CM/KG），容量字段禁用OZ；确立8类判定码与「人工改值记录>自动换算」优先级。",
    "建立684格比对底座：以附件01源规格与附件02历史导出生成114条listing×6字段比对工作簿，"
    "逐格登记导出值、导出单位、源值与市场模板要求（单位/精度/必填）。",
    "逐格判定缺陷：按数值、单位、精度、舍入、空值、文本格式六维比对打判定码；"
    "平台可判定缺陷对照附件05未解决报错核验，静默缺陷（截断、覆盖丢失）依赖全量复算与附件03改值记录。",
    "输出修正导出：修正值=源值×市场精确因子→市场精度ROUND_HALF_UP；6条人工改值记录格恢复记录值；"
    "oz/fl oz混用仅规范单位码不改数值。",
    "独立复算与回归校验：654个必填格按同一算法独立复算（差异容差1e-6须为0）；"
    "核验缺陷计数闭合、684=601+30+53、证据合计53=35+18、市场单位合规抽查。",
    "统计归档：汇总缺陷分布（按市场/字段/判定码）、证据链与修正结论，输出统计与说明并归档交付物。",
]

GOLDEN_TXT = f"""《本地化商品规格导出修正与回归校验报告》
（{ENTITY} · 38个在售SKU · Amazon US / Walmart US / Amazon CA · 复核基准日{REVIEW_DATE.isoformat()}）

一、复核范围与口径
38个在售SKU×3个市场=114条listing×6个规格字段（规格容量、商品净重、物流重量、包装长/宽/高）=684格。
历史导出批次{EXPORT_BATCH}（{EXPORT_DATE}生成）按ERP单位字典{DICT_V_OLD}规则产出；本次复核以{DICT_V_NEW}
（{DICT_NEW_DATE}生效）及三市场字段模板为口径。US站（Amazon US/Walmart US）用英制单位
（FLOZ/OZ/IN/LB），Amazon CA用公制单位（ML/G/CM/KG）；{NO_CAP_SKUS}个无液体容量SKU的容量字段空值属正常（30格OK_NA）。
修正优先级：人工改值记录（附件03共{len(OVERRIDES)}条）>自动换算。

二、比对结论
684格=601格一致+30格不适用+{len(PLAN)}格缺陷。
缺陷分布（8类）：小数截断{CNT_DEFECT['DECIMAL_TRUNCATION']}、单位漏转{CNT_DEFECT['UNIT_NOT_CONVERTED']}、
oz/fl oz混用{CNT_DEFECT['OZ_FLOZ_MIXUP']}、重复换算{CNT_DEFECT['DOUBLE_CONVERSION']}、
市场单位错配{CNT_DEFECT['WRONG_MARKET_RULE']}、手工覆盖丢失{CNT_DEFECT['MANUAL_OVERRIDE_LOST']}、
空值缺失{CNT_DEFECT['EMPTY_VALUE']}、文本格式{CNT_DEFECT['TEXT_FORMAT']}。
按市场：AMZ-US {CNT_BY_MKT['AMZ-US']}、WMT-US {CNT_BY_MKT['WMT-US']}、AMZ-CA {CNT_BY_MKT['AMZ-CA']}。
按字段：规格容量{CNT_BY_FIELD['capacity']}、包装长/宽/高各{CNT_BY_FIELD['dim_L']}/{CNT_BY_FIELD['dim_W']}/{CNT_BY_FIELD['dim_H']}、
商品净重{CNT_BY_FIELD['net_weight']}、物流重量{CNT_BY_FIELD['ship_weight']}。
其中平台可判定缺陷{PLATFORM_DEFECTS}格（对应附件05未解决报错），静默缺陷{SILENT_DEFECTS}格
（截断{CNT_DEFECT['DECIMAL_TRUNCATION']}+覆盖丢失{CNT_DEFECT['MANUAL_OVERRIDE_LOST']}，平台不报错、须全量比对发现）。

三、典型缺陷与修正示例
- oz/fl oz混用：BB-BF-120在AMZ-US容量导出4.1 OZ，修正为4.1 FLOZ——数值正确仅规范单位码。
- 单位漏转：BB-BF-300在AMZ-US包装高导出7.5 CM（源单位直出），修正为2.95 IN。
- 市场单位错配：BB-UT-6在AMZ-CA包装高导出1.18 IN，公制市场误用英制规则，修正为3 CM。
- 重复换算：BB-FD-90在AMZ-US包装宽导出1.4 IN（换算因子二次作用），修正为3.54 IN。
- 小数截断：BB-FD-150在AMZ-US物流重量导出0.41 LB（截断代替ROUND_HALF_UP），修正为0.42 LB。
- 手工覆盖丢失：BB-FD-250在AMZ-US容量导出8.5 FLOZ，附件03人工记录值8.1 FLOZ被自动值覆盖，恢复为8.1 FLOZ。
- 空值缺失：BB-FB-360在AMZ-CA包装宽值与单位均空，补齐修正为8 CM。
- 文本格式：BB-FD-250在AMZ-US净重单位写作"oz."，规范化为OZ，数值9.1不变。

四、修正与回归校验
{REQ_CELLS}个必填比对格全部按「源值×市场精确因子→市场精度ROUND_HALF_UP」独立复算，
人工覆盖格取改值记录值；复算差异合计=0（容差1e-6）。
回归校验全部通过：缺陷计数{len(PLAN)}闭合、684=601+30+{len(PLAN)}、证据合计{len(PLAN)}=平台{PLATFORM_DEFECTS}+静默{SILENT_DEFECTS}、
市场单位合规抽查9/9（FLOZ/OZ/LB/IN与ML/G/KG/CM）。
交付物含8表：修正导出总表（114行）、字段比对明细（114行逐格证据链）、缺陷明细（{len(PLAN)}行）、
独立复算（{REQ_CELLS}行公式）、市场字段模板、判定与口径、回归校验、统计与说明；修正值真实公式联动比对明细。

五、结论与建议
{len(PLAN)}格缺陷全部修正并通过回归校验，可回写平台并触发受影响listing重提。
静默缺陷占{SILENT_DEFECTS}/{len(PLAN)}（约34%），平台报错不能替代全量比对；
建议将本次684格比对脚本纳入ERP单位字典升级标准动作，并将{len(OVERRIDES)}条人工改值记录同步至v3.2规则校验。"""

LONG_ATTACH1 = (
    "本题需要5份附件，因为既有导出迁移后纠错不是单表换算。附件01固化38个SKU源规格、三市场字段模板"
    "（要求单位/精度/必填）与8类判定码，是全部比对的分母与口径唯一来源；附件02是被审对象——114条listing×6字段"
    "共684格的历史本地化导出；附件03提供6条人工改值记录，是手工覆盖丢失缺陷的唯一证据与修正值来源，"
    "缺它则6格无法判定；附件04说明单位字典v3.1→v3.2版本沿革与精确换算因子，支撑口径锚定；"
    "附件05最近90天刊登报错（41条，含6条已解决）佐证平台可判定缺陷并界定静默缺陷边界——"
    "截断与覆盖丢失不在报错中，只有全量比对能发现。")

LONG_ATTACH2 = (
    "交付物含8张工作表：修正导出总表114行给出可直接回写平台的修正后规格（值列公式联动比对明细）；"
    "字段比对明细114行保留684格逐格导出值/修正值/判定码证据链；缺陷明细53行逐格登记缺陷码、"
    "证据类型与编号（刊登报错ERR/MR人工记录/全量复算），支撑整改与平台重提；独立复算654行用"
    "ROUND/IF公式独立重演换算算法，是回归校验的计算证据；市场字段模板与判定与口径固化复核基准；"
    "回归校验表自动复算缺陷计数、勾稽闭合与市场单位合规；统计与说明汇总分布与口径。"
    "真实公式+OOXML缓存保证打开即可复核，附件不含任何修正结论数字。")

ATTACH_LIST = ("附件01_源规格主数据与平台字段模板.xlsx；附件02_历史本地化导出.xlsx；"
               "附件03_人工改值记录.xlsx；附件04_单位字典版本与换算规则.xlsx；"
               "附件05_最近90天刊登报错.xlsx（5份）")
DELIVERABLE_TXT = ("本地化商品规格导出修正与回归校验.xlsx（deliverables/，8个工作表："
                   "修正导出总表/字段比对明细/缺陷明细/独立复算/市场字段模板/判定与口径/回归校验/统计与说明，"
                   "真实公式含OOXML缓存）")
QUALIFICATION = ("8年跨境电商商品运营与多市场Listing管理经验，主导过母婴品牌Amazon US/Walmart US/"
                 "Amazon CA三站点规格本地化与ERP主数据单位字典迁移复核；熟悉公制-英制单位换算、"
                 "平台字段模板精度与舍入规则、刊登报错闭环处置及全量数据比对方法。")

def rub(title, std, why, src, tol, alt, fail):
    return [title, std, why, src, tol, alt, fail]

RUBRICS = [
rub("比对口径与范围建立完整正确",
    f"以ERP单位字典{DICT_V_NEW}（{DICT_NEW_DATE}生效）为复核口径，对38个SKU×3市场"
    f"（Amazon US/Walmart US/Amazon CA）×6规格字段建立{TOTAL_CELLS}格全量比对；US站英制"
    f"（FLOZ/OZ/IN/LB）、CA站公制（ML/G/CM/KG）；{NO_CAP_SKUS}个无液体容量SKU的容量字段空值判OK_NA"
    f"（{NA_CELLS}格）；8类判定码与「人工改值记录>自动换算」优先级明确。",
    "迁移后纠错的前提是口径先行：历史导出按v3.1生成、复核按v3.2，二者因子在市场精度下结果一致，"
    "但判定必须锚定v3.2与市场模板，NA空值与EMPTY_VALUE缺陷必须区分。",
    "附件01源规格与平台字段模板、附件04单位字典版本、交付物判定与口径/字段比对明细",
    f"{TOTAL_CELLS}格、114行、{NA_CELLS}格NA、{REQ_CELLS}格必填，容差±0",
    "允许调整列顺序与说明措辞，但市场单位规则、精度、必填口径与判定码定义必须可追溯",
    "只抽查不全量比对、把30格NA误判为空值缺陷、沿用v3.1旧口径判定——口径建立失败"),
rub("缺陷识别完整且分类正确",
    f"{TOTAL_CELLS}格中{len(PLAN)}格判定为缺陷，8类齐全：小数截断{CNT_DEFECT['DECIMAL_TRUNCATION']}、"
    f"单位漏转{CNT_DEFECT['UNIT_NOT_CONVERTED']}、oz/fl oz混用{CNT_DEFECT['OZ_FLOZ_MIXUP']}、"
    f"重复换算{CNT_DEFECT['DOUBLE_CONVERSION']}、市场单位错配{CNT_DEFECT['WRONG_MARKET_RULE']}、"
    f"手工覆盖丢失{CNT_DEFECT['MANUAL_OVERRIDE_LOST']}、空值缺失{CNT_DEFECT['EMPTY_VALUE']}、"
    f"文本格式{CNT_DEFECT['TEXT_FORMAT']}；按市场AMZ-US {CNT_BY_MKT['AMZ-US']}/WMT-US {CNT_BY_MKT['WMT-US']}/"
    f"AMZ-CA {CNT_BY_MKT['AMZ-CA']}，按字段容量{CNT_BY_FIELD['capacity']}、尺寸类各9、净重"
    f"{CNT_BY_FIELD['net_weight']}、物流{CNT_BY_FIELD['ship_weight']}。",
    "缺陷分布须可由逐格判定码复算；静默缺陷（截断+覆盖丢失=18格，占34%）是全量比对相对平台报错的核心增量价值。",
    "附件02历史本地化导出、附件05刊登报错、交付物缺陷明细/字段比对明细",
    f"各类计数容差±0，合计{len(PLAN)}；按市场/字段分布须与逐格判定一致",
    "允许缺陷明细行序不同，但格位、判定码与修正值必须一一对应",
    "漏判静默缺陷、把OK_NA计入缺陷、缺陷码张冠李戴——缺陷识别失败"),
rub("oz/fl oz混用判定正确",
    f"{CNT_DEFECT['OZ_FLOZ_MIXUP']}格容量字段在US两站单位码为OZ而非FLOZ"
    f"（AMZ-US {sum(1 for si,mi,f,c in PLAN if c=='OZ_FLOZ_MIXUP' and mi==0)}、"
    f"WMT-US {sum(1 for si,mi,f,c in PLAN if c=='OZ_FLOZ_MIXUP' and mi==1)}），数值本身正确——"
    "修正仅改单位码不改数值，如BB-BF-120 AMZ-US 4.1 OZ→4.1 FLOZ。",
    "oz（重量盎司）与fl oz（液体盎司）是不同计量单位，容量字段混用属平台高发错误；"
    "数值不变仅换码是本缺陷的关键判定边界。",
    "附件02历史导出、附件05刊登报错ERR对应、交付物缺陷明细",
    f"{CNT_DEFECT['OZ_FLOZ_MIXUP']}格位置与处置容差±0",
    "可表述为单位码规范化，但不得改动数值",
    "把OZ_FLOZ_MIXUP误判为数值错误重算、或漏判——oz/fl oz混用判定失败"),
rub("单位漏转/市场错配/重复换算判定正确",
    f"单位漏转{CNT_DEFECT['UNIT_NOT_CONVERTED']}格（如BB-BF-300 AMZ-US包装高导出7.5 CM应为2.95 IN，"
    f"源单位直出）；市场单位错配{CNT_DEFECT['WRONG_MARKET_RULE']}格全部在AMZ-CA"
    f"（如BB-UT-6包装高导出1.18 IN应为3 CM，公制市场套用英制）；"
    f"重复换算{CNT_DEFECT['DOUBLE_CONVERSION']}格（如BB-FD-90 AMZ-US包装宽导出1.4 IN，"
    "因子二次作用，修正为3.54 IN）。",
    "三类缺陷机理不同——漏转=未执行换算、错配=套用错误市场规则、重复=因子二次作用；"
    "修正值均须按单次精确换算重算，不能简单沿用导出值。",
    "附件02历史导出、附件04换算因子、交付物缺陷明细/独立复算",
    f"8/6/6格计数容差±0；修正值容差±0.000001",
    "允许判定码命名同义替换，但机理区分必须正确",
    "三类混判、CA站错配漏判、重复换算未还原单次换算——判定失败"),
rub("舍入截断与手工覆盖丢失识别正确",
    f"小数截断{CNT_DEFECT['DECIMAL_TRUNCATION']}格（ROUND_DOWN代替ROUND_HALF_UP，"
    f"如BB-FD-150 AMZ-US物流重量导出0.41 LB应为0.42 LB）；"
    f"手工覆盖丢失{CNT_DEFECT['MANUAL_OVERRIDE_LOST']}格对应附件03全部{len(OVERRIDES)}条MR记录"
    "（如BB-FD-250 AMZ-US容量导出8.5 FLOZ，人工记录值8.1 FLOZ须恢复）。",
    "截断与覆盖丢失均为静默缺陷——平台不报错，只有全量比对与改值记录比对能发现；"
    "人工值优先级高于自动换算，恢复后不得再被自动值覆盖。",
    "附件03人工改值记录、附件02历史导出、交付物独立复算覆盖值列",
    f"{CNT_DEFECT['DECIMAL_TRUNCATION']}/{CNT_DEFECT['MANUAL_OVERRIDE_LOST']}格计数容差±0；恢复值与记录值容差±0",
    "截断可用复算差值佐证，覆盖须逐条对应MR编号",
    "截断当作正常舍入放过、覆盖丢失用自动值覆盖人工值——识别失败"),
rub("空值与文本格式缺陷识别正确",
    f"空值缺失{CNT_DEFECT['EMPTY_VALUE']}格（AMZ-CA 3格+WMT-US 1格必填字段值与单位均空，"
    "如BB-FB-360 AMZ-CA包装宽修正为8 CM）；文本格式"
    f"{CNT_DEFECT['TEXT_FORMAT']}格（单位码非法变体如\"fl oz\"/\"oz.\"写法，规范化后与要求单位一致）；"
    f"{NO_CAP_SKUS}个无源容量SKU的{NA_CELLS}格容量空值判OK_NA不计缺陷。",
    "空值仅限必填字段缺失；NA空值与EMPTY_VALUE必须区分——前者是源数据无值，后者是导出丢值。",
    "附件01必填规则、附件02历史导出、交付物缺陷明细",
    f"{CNT_DEFECT['EMPTY_VALUE']}/{CNT_DEFECT['TEXT_FORMAT']}格计数容差±0；{NA_CELLS}格NA容差±0",
    "文本格式可归并表述，但空值与NA的区分必须成立",
    "把NA误判为空值缺陷、或必填空值漏判——识别失败"),
rub("修正值计算正确",
    f"{REQ_CELLS}个必填比对格全部按「源值×市场精确因子→市场精度ROUND_HALF_UP」重算；"
    f"{len(OVERRIDES)}个人工覆盖格以附件03记录值为准；市场精度：AMZ-US容量/净重1位小数、物流2位、"
    "尺寸2位，WMT-US尺寸1位，AMZ-CA容量/净重0位、物流2位、尺寸1位；"
    "修正导出总表值列与字段比对明细修正值公式联动。",
    "修正值是唯一事实源，独立复算表用同一算法交叉验证；v3.1旧因子与v3.2精确因子在市场精度下"
    "结果一致，不构成差异，舍入必须ROUND_HALF_UP不得截断。",
    "附件04换算因子、交付物独立复算/修正导出总表/字段比对明细",
    f"{REQ_CELLS}格复算差异=0（容差1e-6）",
    "系数可用除法或乘法倒数表达，舍入规则必须ROUND_HALF_UP",
    "用截断或不一致舍入算法、人工值被自动值覆盖、CA站沿用英制——计算失败"),
rub("回归校验与勾稽闭合",
    f"回归校验表全部核验项通过：缺陷计数{len(PLAN)}闭合、{TOTAL_CELLS}=601+{NA_CELLS}+{len(PLAN)}、"
    f"复算{REQ_CELLS}行差异合计0、人工覆盖{len(OVERRIDES)}、证据合计{len(PLAN)}="
    f"平台{PLATFORM_DEFECTS}+静默{SILENT_DEFECTS}、市场单位合规抽查9/9"
    "（FLOZ/OZ/LB/IN与ML/G/KG/CM）。",
    "回归校验是迁移纠错的验收门禁——修正后必须证明「改对了且没改错」，"
    "勾稽闭合是结果可信度底线，证据链（刊登报错+人工记录+全量复算）缺一即断裂。",
    "附件05刊登报错、交付物回归校验/统计与说明",
    "全部计数容差±0；差异合计=0",
    "校验项可增补，但既有闭合关系不得缺失",
    "校验表缺失或有失败项、计数不闭合、差异非零仍宣称通过——回归校验失败"),
rub("交付物完整性与可追溯",
    f"交付物8表齐全：修正导出总表{114}行、字段比对明细{114}行、缺陷明细{len(PLAN)}行、"
    f"独立复算{REQ_CELLS}行、市场字段模板、判定与口径、回归校验、统计与说明；"
    "修正值为真实公式联动比对明细，复算表含ROUND/IF公式与缓存值；"
    "5份附件不含修正结论数字，可独立复算。",
    "交付物是运营回写与平台重提的执行依据，公式链保证可审计；附件只给输入不给答案，"
    "追溯链（导出值→判定→修正值→证据编号）必须完整。",
    "deliverables/本地化商品规格导出修正与回归校验.xlsx、attachments×5",
    f"8表齐全容差±0；行数114/{len(PLAN)}/{REQ_CELLS}容差±0",
    "允许工作表命名与列序调整，但八大模块功能与数据追溯链不得缺失",
    "附件泄漏结论数字、交付物全硬编码无公式、缺复算或校验表——完整性失败"),
rub("迁移纠错治理洞察与执行建议（加分项）",
    f"提出至少1条基于实算结果的治理洞察，如：静默缺陷{SILENT_DEFECTS}格"
    f"（截断{CNT_DEFECT['DECIMAL_TRUNCATION']}+覆盖丢失{CNT_DEFECT['MANUAL_OVERRIDE_LOST']}）"
    f"占缺陷{SILENT_DEFECTS}/{len(PLAN)}约34%，平台报错不可见，建议ERP字典升级配套全量比对脚本"
    "与人工改值记录同步迁移校验；或oz/fl oz混用集中在容量字段，建议在字典层将容量单位白名单化。",
    "治理洞察把本次纠错转化为机制改进，体现从单次修正到迁移治理的闭环思维。",
    "stats.json缺陷分布、交付物缺陷明细",
    "洞察须引用实算数值且与判定结果一致",
    "允许洞察方向不同，但数值引用必须可由附件复算且逻辑成立",
    "给出无数据支撑的泛泛建议——加分项不成立"),
]

SPEC = {
    "tid": TID, "s2": "商品本地化上市工作流", "s3": "本地化商品规格单位",
    "industry": "母婴电商", "meta_hit": True,
    "skill_desc": SKILL_DESC, "roles": ROLES_TXT, "ability": ABILITY_TXT,
    "qualification": QUALIFICATION, "position": "跨境运营专员",
    "prompt": PROMPT_TXT, "attach_list": ATTACH_LIST, "long_attach1": LONG_ATTACH1,
    "steps": STEPS_TXT, "golden": GOLDEN_TXT, "deliverable": DELIVERABLE_TXT,
    "long_attach2": LONG_ATTACH2, "rubrics": RUBRICS,
    "online": False, "difficulty": "high",
}
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as fo:
    json.dump(SPEC, fo, ensure_ascii=False, indent=1)
print("spec.json written")
