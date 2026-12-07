#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 存量商品属性补全治理 任务数据生成器
任务：7709037506008289060 商品主数据维护工作流 > 采集商品基础属性（wave16 T5）
场景：存量在售 SKU 属性补全。按类目差异化模板识别有效采集范围，按缺失率分层治理，
      并将合规红线属性置于普通缺失项之前补齐。补齐批次执行错误行隔离与回滚闭环。
生成：
  attachments/附件01_存量SKU属性快照.xlsx
  attachments/附件02_属性字典与合规红线清单.xlsx
  attachments/附件03_类目属性模板与必填矩阵.xlsx
  attachments/附件04_缺失率分层治理规则.xlsx
  attachments/附件05_补齐批次与证据台账.xlsx
  deliverables/存量商品属性缺失分层治理与补齐优先级清单.xlsx
  tmp/stats.json
口径摘要：
  基准日 2025-11-17。缺失=必填或条件必填属性为空，或值为 TBD/待补/未知/- /—/无。
  选填属性不计入缺失率。SKU缺失率=缺失有效属性数/应采集有效属性数。
  分层：完整=0；低缺失=0<r<=10%；中缺失=10%<r<30%；高缺失=r>=30%。
  红线缺失项进入 R0 红线加急批（2 个工作日），其余缺失项按 SKU 缺失率层级进入
  B1 高缺失批（5 个工作日）/B2 中缺失批（10 个工作日）/B3 低缺失批（15 个工作日）。
"""
import json
import os
import sys
from collections import Counter, defaultdict
from datetime import date, timedelta

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)
_BASE = os.path.dirname(os.path.dirname(_PKG))
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))

import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

BASE_DATE = date(2025, 11, 17)  # 周一
INVALID_TOKENS = {"", "TBD", "待补", "未知", "-", "—", "无"}


def add_workdays_inclusive(start, n):
    """自 start 起第 n 个工作日，start 为工作日时计入。"""
    d = start
    c = 0
    while True:
        if d.weekday() < 5:
            c += 1
            if c == n:
                return d
        d += timedelta(days=1)


DEADLINES = {
    "R0红线加急": add_workdays_inclusive(BASE_DATE, 2),
    "B1高缺失批": add_workdays_inclusive(BASE_DATE, 5),
    "B2中缺失批": add_workdays_inclusive(BASE_DATE, 10),
    "B3低缺失批": add_workdays_inclusive(BASE_DATE, 15),
}

# ============ 属性字典 ============
# key, 编码, 属性名, 类型/格式, 单位/枚举, 清洗口径, 证据要求
ATTRS = [
    ("material", "A01", "材质/成分", "长文本", "食品/洗护须列全成分；其他类目列主要材质", "去空格，统一中文材质名；禁止使用“优质材料”等泛化词", "供应商规格书；食品/洗护须配方表或备案凭证"),
    ("age", "A02", "适用月龄", "枚举", "0-3月/0-6月/3-12月/6-12月/6-36月/0-36月/12-36月/3-12岁/4-12岁", "统一为“月/岁”区间，不写“新生儿”“宝宝适用”等口语", "供应商规格书或产品外包装"),
    ("spec", "A03", "规格参数", "文本", "片数/容量/尺码/粒数/型号等", "统一“数值+单位”或标准尺码；多规格用“x”连接", "供应商规格书"),
    ("weight", "A04", "单件净重", "数值", "g", "统一克，整数；kg/L 须换算", "供应商规格书或称重记录"),
    ("package", "A05", "包装尺寸", "格式", "长x宽x高mm", "统一毫米，格式如 220x140x90mm", "包装工程图或供应商规格书"),
    ("origin", "A06", "产地", "文本", "国家/地区或中国城市", "统一中文地名；进口商品写原产国", "采购合同或原产地证明"),
    ("carton", "A07", "箱规", "格式", "N件/箱、N包/箱、N瓶/箱", "统一“数量+销售单位/箱”", "采购合同或装箱单"),
    ("shelf", "A08", "保质期", "数值", "月", "统一月，整数；天/年须换算", "供应商规格书或检测报告"),
    ("cert", "A09", "认证/检测报告", "文本", "证书或报告编号", "须含证书/报告编号；只写“有”“合格”无效", "第三方检测报告、3C证书、注册备案凭证"),
    ("std", "A10", "安全执行标准", "文本", "GB/GB/T/EN/ASTM 等标准号", "须含标准号与年代号（适用时）", "第三方检测报告或产品执行标准文本"),
    ("bpa", "A11", "是否BPA-free", "枚举", "Y/N", "仅允许 Y/N；喂养食品接触类目必填", "食品接触材料检测报告"),
    ("small", "A12", "是否含小零件", "枚举", "Y/N", "仅允许 Y/N；玩具类目必填", "检测报告或供应商结构说明"),
    ("battery", "A13", "电池类型", "枚举", "AA/AAA/纽扣CR2032/锂电充电/干电池AAx2/干电池AAAx2", "带电商品必填；不得写“电池款”", "产品规格书、UN38.3或运输鉴定资料（适用时）"),
    ("warn", "A14", "警示语", "长文本", "完整中文警示语", "须与包装/说明书一致；不得写“注意安全”", "包装稿、说明书或法规标签稿"),
    ("care", "A15", "洗护/保养说明", "长文本", "选填", "统一中文说明；选填空值不计缺失", "产品说明书或供应商规格书"),
]
ATTR = {a[0]: {"code": a[1], "name": a[2], "type": a[3], "unit": a[4], "clean": a[5], "evidence": a[6]} for a in ATTRS}

REDLINE_REASONS = {
    "cert": "证书/报告缺失会影响上架、门店销售与监管抽查响应",
    "std": "执行标准缺失会导致标签合规与质量责任边界不清",
    "material": "食品/洗护类材质或成分属于消费者知情权与过敏原风险信息",
    "bpa": "食品接触喂养用品 BPA 信息缺失触碰母婴食品安全红线",
    "small": "玩具小零件信息缺失会造成误用窒息风险",
    "battery": "带电商品电池类型缺失影响运输安全与用电安全提示",
    "warn": "警示语缺失会造成年龄误用、窒息、烫伤等安全风险",
}

# ============ 类目模板 ============
# 值：(要求, 关键性)。要求：必填/条件必填/选填/不适用；关键性：红线/重要/运营/选填。
def tpl(reqs):
    base = {k: ("不适用", "选填") for k, *_ in ATTRS}
    base.update(reqs)
    return base


TEMPLATES = {
    "消耗品": tpl({
        "material": ("必填", "重要"), "age": ("必填", "重要"), "spec": ("必填", "重要"),
        "weight": ("必填", "运营"), "package": ("必填", "运营"), "origin": ("必填", "重要"),
        "carton": ("必填", "运营"), "shelf": ("必填", "运营"), "cert": ("必填", "红线"),
        "std": ("必填", "红线"),
    }),
    "喂养用品": tpl({
        "material": ("必填", "重要"), "age": ("必填", "重要"), "spec": ("必填", "重要"),
        "weight": ("必填", "运营"), "package": ("必填", "运营"), "origin": ("必填", "重要"),
        "carton": ("必填", "运营"), "cert": ("必填", "红线"), "std": ("必填", "红线"),
        "bpa": ("必填", "红线"), "warn": ("必填", "红线"), "care": ("选填", "选填"),
    }),
    "婴童食品": tpl({
        "material": ("必填", "红线"), "age": ("必填", "重要"), "spec": ("必填", "重要"),
        "weight": ("必填", "运营"), "package": ("必填", "运营"), "origin": ("必填", "重要"),
        "carton": ("必填", "运营"), "shelf": ("必填", "运营"), "cert": ("必填", "红线"),
        "std": ("必填", "红线"), "warn": ("必填", "红线"),
    }),
    "洗护用品": tpl({
        "material": ("必填", "红线"), "age": ("必填", "重要"), "spec": ("必填", "重要"),
        "weight": ("必填", "运营"), "package": ("必填", "运营"), "origin": ("必填", "重要"),
        "carton": ("必填", "运营"), "shelf": ("必填", "运营"), "cert": ("必填", "红线"),
        "std": ("必填", "红线"), "warn": ("必填", "红线"), "care": ("选填", "选填"),
    }),
    "玩具": tpl({
        "material": ("必填", "重要"), "age": ("必填", "重要"), "spec": ("必填", "重要"),
        "weight": ("必填", "运营"), "package": ("必填", "运营"), "origin": ("必填", "重要"),
        "carton": ("必填", "运营"), "cert": ("必填", "红线"), "std": ("必填", "红线"),
        "small": ("必填", "红线"), "warn": ("必填", "红线"), "battery": ("条件必填", "红线"),
        "care": ("选填", "选填"),
    }),
    "服饰": tpl({
        "material": ("必填", "重要"), "age": ("必填", "重要"), "spec": ("必填", "重要"),
        "weight": ("必填", "运营"), "package": ("必填", "运营"), "origin": ("必填", "重要"),
        "carton": ("必填", "运营"), "cert": ("必填", "红线"), "std": ("必填", "红线"),
        "care": ("选填", "选填"),
    }),
    "出行装备": tpl({
        "material": ("必填", "重要"), "age": ("必填", "重要"), "spec": ("必填", "重要"),
        "weight": ("必填", "运营"), "package": ("必填", "运营"), "origin": ("必填", "重要"),
        "carton": ("必填", "运营"), "cert": ("必填", "红线"), "std": ("必填", "红线"),
        "warn": ("必填", "红线"), "care": ("选填", "选填"),
    }),
    "健康护理": tpl({
        "material": ("必填", "重要"), "age": ("必填", "重要"), "spec": ("必填", "重要"),
        "weight": ("必填", "运营"), "package": ("必填", "运营"), "origin": ("必填", "重要"),
        "carton": ("必填", "运营"), "cert": ("必填", "红线"), "std": ("必填", "红线"),
        "warn": ("必填", "红线"), "battery": ("条件必填", "红线"), "care": ("选填", "选填"),
    }),
    "家居寝居": tpl({
        "material": ("必填", "重要"), "age": ("必填", "重要"), "spec": ("必填", "重要"),
        "weight": ("必填", "运营"), "package": ("必填", "运营"), "origin": ("必填", "重要"),
        "carton": ("必填", "运营"), "cert": ("必填", "红线"), "std": ("必填", "红线"),
        "warn": ("条件必填", "红线"), "care": ("选填", "选填"),
    }),
}

CONDITION_RULES = [
    ("COND-01", "battery", "玩具/健康护理", "是否带电=是", "电池类型由条件必填转为有效采集项，且按红线属性治理"),
    ("COND-02", "warn", "家居寝居", "是否床护栏=是", "床护栏涉及夹伤/跌落风险，警示语由条件必填转为有效采集项"),
    ("COND-03", "care", "喂养/洗护/玩具/服饰/出行/健康/家居", "无", "洗护/保养说明为选填；空值不计入缺失率"),
]


def product(sku, name, cat, subcat, channel, supplier, electric, bedrail, values):
    p = {
        "sku": sku, "name": name, "cat": cat, "subcat": subcat, "channel": channel,
        "supplier": supplier, "electric": electric, "bedrail": bedrail,
    }
    p.update(values)
    return p


# ============ 30 个存量在售 SKU 基线 ============
PRODUCTS = [
    product("NB-D01", "棉柔新生儿纸尿裤NB66", "消耗品", "纸尿裤", "天猫/抖音/线下门店", "棉柔供应链", "否", "否", {
        "material": "无纺布/高分子吸收树脂/绒毛浆", "age": "0-3月", "spec": "NB66片", "weight": 1680,
        "package": "260x150x110mm", "origin": "中国杭州", "carton": "8包/箱", "shelf": 36,
        "cert": "质检报告QD2025-118", "std": "GB/T 28004.1-2021", "care": ""}),
    product("NB-D02", "棉柔纸尿裤S58", "消耗品", "纸尿裤", "天猫/京东", "棉柔供应链", "否", "否", {
        "material": "无纺布/高分子吸收树脂/绒毛浆", "age": "0-6月", "spec": "S58片", "weight": 1550,
        "package": "255x145x105mm", "origin": "中国杭州", "carton": "8包/箱", "shelf": 36,
        "cert": "质检报告QD2025-119", "std": "GB/T 28004.1-2021", "care": ""}),
    product("NB-D03", "云感拉拉裤L44", "消耗品", "拉拉裤", "天猫/孩子王门店", "棉柔供应链", "否", "否", {
        "material": "无纺布/高分子吸收树脂/弹性腰围", "age": "6-12月", "spec": "L44片", "weight": 1720,
        "package": "270x160x120mm", "origin": "中国杭州", "carton": "6包/箱", "shelf": 36,
        "cert": "质检报告QD2025-120", "std": "GB/T 28004.1-2021", "care": ""}),
    product("NB-D04", "安睡夜用拉拉裤XL36", "消耗品", "拉拉裤", "天猫/抖音", "棉柔供应链", "否", "否", {
        "material": "无纺布/高分子吸收树脂/弹性腰围", "age": "12-36月", "spec": "XL36片", "weight": 1810,
        "package": "275x165x125mm", "origin": "中国杭州", "carton": "6包/箱", "shelf": 36,
        "cert": "质检报告QD2025-121", "std": "GB/T 28004.1-2021", "care": ""}),

    product("FE-B01", "PPSU宽口径奶瓶240ml", "喂养用品", "奶瓶", "天猫/京东/线下门店", "安喂科技", "否", "否", {
        "material": "PPSU瓶身/硅胶奶嘴/PP手柄", "age": "0-6月", "spec": "240ml", "weight": 145,
        "package": "75x75x185mm", "origin": "中国宁波", "carton": "48个/箱", "cert": "检测报告FC2025-231",
        "std": "GB 4806.7-2023", "bpa": "Y", "warn": "使用前请检查奶嘴是否破损，成人看护下使用", "care": "煮沸消毒不超过3分钟"}),
    product("FE-B02", "玻璃奶瓶160ml", "喂养用品", "奶瓶", "天猫/线下门店", "安喂科技", "否", "否", {
        "material": "高硼硅玻璃/硅胶奶嘴", "age": "0-6月", "spec": "160ml", "weight": 210,
        "package": "70x70x165mm", "origin": "中国宁波", "carton": "48个/箱", "cert": "检测报告FC2025-232",
        "std": "GB 4806.5-2016", "bpa": "Y", "warn": "玻璃制品请轻拿轻放，破损后停止使用", "care": "可高温消毒"}),
    product("FE-C03", "防漏学饮杯300ml", "喂养用品", "学饮杯", "天猫/抖音", "安喂科技", "否", "否", {
        "material": "Tritan杯身/硅胶吸嘴", "age": "6-36月", "spec": "300ml", "weight": 180,
        "package": "90x90x175mm", "origin": "中国宁波", "carton": "36个/箱", "cert": "检测报告FC2025-233",
        "std": "GB 4806.7-2023", "bpa": "Y", "warn": "请勿盛装超过50℃饮品，吸嘴破损须更换", "care": "拆解后清洗"}),
    product("FE-S04", "硅胶围兜2件装", "喂养用品", "围兜", "天猫/孩子王门店", "安喂科技", "否", "否", {
        "material": "硅胶", "age": "6-36月", "spec": "2件装", "weight": 160,
        "package": "210x180x35mm", "origin": "中国宁波", "carton": "60盒/箱", "cert": "检测报告FC2025-234",
        "std": "GB 4806.11-2023", "bpa": "Y", "warn": "使用时须成人看护，避免缠绕颈部", "care": "清水冲洗后晾干"}),

    product("FO-S01", "婴幼儿米饼原味50g", "婴童食品", "米饼", "天猫/线下门店", "童膳食品", "否", "否", {
        "material": "大米、玉米淀粉、钙、维生素B1", "age": "6-36月", "spec": "50g", "weight": 50,
        "package": "160x90x45mm", "origin": "中国青岛", "carton": "40盒/箱", "shelf": 12,
        "cert": "检测报告FD2025-301", "std": "GB 10769-2010", "warn": "请在成人看护下食用，食用时保持坐姿", "care": ""}),
    product("FO-S02", "果蔬泡芙香蕉味42g", "婴童食品", "泡芙", "天猫/抖音", "童膳食品", "否", "否", {
        "material": "大米粉、香蕉粉、葵花籽油、钙", "age": "6-36月", "spec": "42g", "weight": 42,
        "package": "150x85x40mm", "origin": "中国青岛", "carton": "40盒/箱", "shelf": 12,
        "cert": "检测报告FD2025-302", "std": "GB 10769-2010", "warn": "请在成人看护下食用，开袋后密封保存", "care": ""}),
    product("FO-C03", "高铁婴幼儿米粉225g", "婴童食品", "米粉", "天猫/京东/线下门店", "童膳食品", "否", "否", {
        "material": "大米、铁、锌、维生素A/D/B1", "age": "6-36月", "spec": "225g", "weight": 225,
        "package": "180x120x60mm", "origin": "中国青岛", "carton": "24罐/箱", "shelf": 18,
        "cert": "检测报告FD2025-303", "std": "GB 10769-2010", "warn": "冲调后请试温，剩余奶糊勿再次喂食", "care": ""}),
    product("FO-P04", "混合果泥100g四连包", "婴童食品", "果泥", "天猫/线下门店", "童膳食品", "否", "否", {
        "material": "苹果、香蕉、梨、浓缩柠檬汁", "age": "6-36月", "spec": "100gx4袋", "weight": 400,
        "package": "170x100x80mm", "origin": "中国烟台", "carton": "20组/箱", "shelf": 12,
        "cert": "检测报告FD2025-304", "std": "GB 10770-2010", "warn": "开袋后即食，勿直接加热吸嘴袋", "care": ""}),

    product("SK-L01", "婴儿润肤乳200ml", "洗护用品", "润肤乳", "天猫/线下门店", "倍护日化", "否", "否", {
        "material": "水、甘油、角鲨烷、神经酰胺NP、生育酚", "age": "0-36月", "spec": "200ml", "weight": 235,
        "package": "55x55x160mm", "origin": "中国苏州", "carton": "48瓶/箱", "shelf": 36,
        "cert": "备案凭证苏G妆网备字202500118", "std": "化妆品安全技术规范(2015年版)", "warn": "如出现不适请停止使用，避免接触眼睛", "care": "置于婴幼儿接触不到处"}),
    product("SK-S02", "婴儿洗发沐浴露300ml", "洗护用品", "洗发沐浴", "天猫/抖音", "倍护日化", "否", "否", {
        "material": "水、椰油酰胺丙基甜菜碱、甘油、泛醇", "age": "0-36月", "spec": "300ml", "weight": 345,
        "package": "65x65x175mm", "origin": "中国苏州", "carton": "36瓶/箱", "shelf": 36,
        "cert": "备案凭证苏G妆网备字202500119", "std": "化妆品安全技术规范(2015年版)", "warn": "避免接触眼睛，如不慎入眼立即冲洗", "care": "置于阴凉处"}),
    product("SK-C03", "婴儿护臀膏50g", "洗护用品", "护臀膏", "天猫/线下门店", "倍护日化", "否", "否", {
        "material": "氧化锌、凡士林、羊毛脂、维生素E", "age": "0-36月", "spec": "50g", "weight": 68,
        "package": "45x45x95mm", "origin": "中国苏州", "carton": "72支/箱", "shelf": 36,
        "cert": "备案凭证苏G妆网备字202500120", "std": "化妆品安全技术规范(2015年版)", "warn": "仅供外用，皮肤破损处慎用", "care": "盖紧后常温保存"}),
    product("SK-D04", "婴童洗衣液1L", "洗护用品", "洗衣液", "天猫/京东", "倍护日化", "否", "否", {
        "material": "水、表面活性剂、酶制剂、防腐剂", "age": "0-36月", "spec": "1L", "weight": 1080,
        "package": "90x70x230mm", "origin": "中国苏州", "carton": "12瓶/箱", "shelf": 36,
        "cert": "检测报告SC2025-410", "std": "QB/T 1224-2012", "warn": "不可饮用，请置于婴幼儿接触不到处", "care": "避免阳光直射"}),

    product("TY-P01", "布艺安抚巾小兔款", "玩具", "安抚玩具", "天猫/线下门店", "启玩玩具", "否", "否", {
        "material": "棉/聚酯纤维", "age": "0-36月", "spec": "28x28cm", "weight": 65,
        "package": "180x160x30mm", "origin": "中国东莞", "carton": "80个/箱", "cert": "检测报告TY2025-501",
        "std": "GB 6675.1-2014", "small": "N", "warn": "请在成人看护下使用，远离火源", "care": "30℃以下轻柔机洗"}),
    product("TY-B02", "婴幼儿布书套装", "玩具", "布书", "天猫/抖音", "启玩玩具", "否", "否", {
        "material": "聚酯纤维/PEVA响纸", "age": "0-36月", "spec": "4册装", "weight": 220,
        "package": "190x150x55mm", "origin": "中国东莞", "carton": "48套/箱", "cert": "检测报告TY2025-502",
        "std": "GB 6675.1-2014", "small": "N", "warn": "包装塑料袋请及时丢弃，避免儿童误套头部", "care": "手洗后阴干"}),
    product("TY-E03", "电动音乐安抚海马", "玩具", "电动安抚玩具", "天猫/京东/线下门店", "启玩玩具", "是", "否", {
        "material": "毛绒面料/ABS电子仓", "age": "0-36月", "spec": "音乐灯光款", "weight": 310,
        "package": "210x130x90mm", "origin": "中国东莞", "carton": "36个/箱", "cert": "检测报告TY2025-503",
        "std": "GB 6675.1-2014", "small": "N", "battery": "干电池AAx2", "warn": "电池须由成人安装，长时间不用请取出电池", "care": "表面擦拭，电子仓不可水洗"}),
    product("TY-L04", "大颗粒积木60粒", "玩具", "积木", "天猫/线下门店", "启玩玩具", "否", "否", {
        "material": "ABS", "age": "12-36月", "spec": "60粒", "weight": 850,
        "package": "280x200x90mm", "origin": "中国东莞", "carton": "24盒/箱", "cert": "检测报告TY2025-504",
        "std": "GB 6675.1-2014", "small": "N", "warn": "请在成人看护下使用，勿放入口中", "care": "湿布擦拭"}),

    product("AP-O01", "纯棉婴儿连体衣59码", "服饰", "连体衣", "天猫/线下门店", "云裳服饰", "否", "否", {
        "material": "100%棉", "age": "0-3月", "spec": "59码", "weight": 130,
        "package": "220x180x25mm", "origin": "中国佛山", "carton": "80件/箱", "cert": "检测报告AP2025-601",
        "std": "GB 31701-2015", "care": "30℃以下轻柔机洗"}),
    product("AP-S02", "恒温婴儿睡袋80cm", "服饰", "睡袋", "天猫/京东", "云裳服饰", "否", "否", {
        "material": "棉/聚酯纤维填充", "age": "6-36月", "spec": "80cm", "weight": 420,
        "package": "300x240x60mm", "origin": "中国佛山", "carton": "30件/箱", "cert": "检测报告AP2025-602",
        "std": "GB 31701-2015", "care": "不可漂白，低温熨烫"}),
    product("AP-K03", "婴儿棉袜3双装", "服饰", "袜子", "天猫/线下门店", "云裳服饰", "否", "否", {
        "material": "棉/锦纶/氨纶", "age": "0-36月", "spec": "3双装", "weight": 60,
        "package": "150x120x25mm", "origin": "中国佛山", "carton": "100盒/箱", "cert": "检测报告AP2025-603",
        "std": "GB 31701-2015", "care": "手洗或轻柔机洗"}),

    product("TR-T01", "轻便折叠婴儿推车", "出行装备", "婴儿推车", "天猫/京东/线下门店", "途安出行", "否", "否", {
        "material": "铝合金车架/600D牛津布/PP", "age": "0-36月", "spec": "可折叠5.8kg", "weight": 5800,
        "package": "520x260x650mm", "origin": "中国昆山", "carton": "1台/箱", "cert": "检测报告TR2025-701",
        "std": "GB 14748-2006", "warn": "使用时请系好安全带，成人离开前务必锁定刹车", "care": "定期检查螺丝与刹车"}),
    product("TR-C02", "透气婴儿背带", "出行装备", "婴儿背带", "天猫/抖音", "途安出行", "否", "否", {
        "material": "聚酯纤维网布/PP卡扣", "age": "3-12月", "spec": "承重15kg", "weight": 620,
        "package": "250x180x80mm", "origin": "中国昆山", "carton": "20个/箱", "cert": "检测报告TR2025-702",
        "std": "GB/T 35270-2017", "warn": "请确认卡扣完全扣合，婴儿面部保持露出", "care": "中性洗涤剂手洗"}),
    product("TR-S03", "儿童安全座椅增高垫", "出行装备", "安全座椅", "天猫/线下门店", "途安出行", "否", "否", {
        "material": "EPP/PP/聚酯纤维面料", "age": "4-12岁", "spec": "ISOFIX接口款", "weight": 4200,
        "package": "450x420x260mm", "origin": "中国昆山", "carton": "1台/箱", "cert": "3C证书2025011207008899",
        "std": "GB 27887-2011", "warn": "必须使用车辆三点式安全带固定，勿安装于带安全气囊前排", "care": "布套可拆洗"}),

    product("HE-T01", "红外耳温枪", "健康护理", "体温计", "天猫/京东/线下门店", "康测医疗", "是", "否", {
        "material": "ABS外壳/硅胶探头套", "age": "0-36月", "spec": "耳温额温双模式", "weight": 95,
        "package": "130x70x45mm", "origin": "中国深圳", "carton": "60台/箱", "cert": "注册证粤械注准20242070123",
        "std": "GB 9706.1-2020", "warn": "测量结果仅供参考，持续发热请及时就医", "battery": "干电池AAAx2", "care": "探头用酒精棉擦拭"}),
    product("HE-A02", "婴儿手动吸鼻器", "健康护理", "鼻腔护理", "天猫/线下门店", "康测医疗", "否", "否", {
        "material": "硅胶/PP", "age": "0-36月", "spec": "手动泵式", "weight": 55,
        "package": "120x60x40mm", "origin": "中国深圳", "carton": "80个/箱", "cert": "检测报告HE2025-801",
        "std": "GB/T 14233.1-2022", "warn": "使用时力度须轻柔，部件清洗后彻底晾干", "care": "拆洗后阴干"}),

    product("HO-B01", "婴儿床品套件纯棉款", "家居寝居", "床品套件", "天猫/线下门店", "安居寝居", "否", "否", {
        "material": "100%棉", "age": "0-36月", "spec": "床单120x65cm+被套110x140cm", "weight": 780,
        "package": "320x260x70mm", "origin": "中国南通", "carton": "20套/箱", "cert": "检测报告HO2025-901",
        "std": "GB 31701-2015", "care": "30℃以下轻柔机洗"}),
    product("HO-R02", "婴儿床护栏可升降款", "家居寝居", "床护栏", "天猫/京东/线下门店", "安居寝居", "否", "是", {
        "material": "碳素钢/牛津布/PP连接件", "age": "0-36月", "spec": "150cm单面装", "weight": 2600,
        "package": "820x120x450mm", "origin": "中国南通", "carton": "2件/箱", "cert": "检测报告HO2025-902",
        "std": "GB/T 3328-2016", "warn": "安装后须确认锁定，儿童攀爬时须成人看护", "care": "定期检查连接件"}),
]

# 缺失设计。None=空白；字符串占位值按 GM-02 计缺失。
MISSING_RAW = {
    ("NB-D01", "cert"): None, ("NB-D01", "spec"): None,
    ("NB-D02", "carton"): "TBD",
    ("NB-D03", "material"): None, ("NB-D03", "age"): None, ("NB-D03", "cert"): None, ("NB-D03", "carton"): None,
    ("FE-B01", "bpa"): None,
    ("FE-B02", "cert"): None, ("FE-B02", "std"): None,
    ("FE-C03", "material"): None, ("FE-C03", "spec"): None, ("FE-C03", "weight"): None, ("FE-C03", "bpa"): None,
    ("FE-S04", "warn"): None,
    ("FO-S02", "material"): None, ("FO-S02", "shelf"): None,
    ("FO-C03", "cert"): None, ("FO-C03", "std"): None, ("FO-C03", "warn"): None,
    ("FO-P04", "origin"): "未知", ("FO-P04", "carton"): None, ("FO-P04", "spec"): None,
    ("SK-L01", "std"): None,
    ("SK-S02", "material"): None, ("SK-S02", "cert"): None, ("SK-S02", "warn"): None, ("SK-S02", "age"): None,
    ("SK-C03", "shelf"): None,
    ("TY-P01", "age"): None, ("TY-P01", "small"): None,
    ("TY-B02", "cert"): None,
    ("TY-E03", "battery"): None, ("TY-E03", "cert"): None, ("TY-E03", "std"): None, ("TY-E03", "warn"): None, ("TY-E03", "spec"): None,
    ("AP-O01", "material"): None,
    ("AP-S02", "cert"): None, ("AP-S02", "std"): None,
    ("TR-T01", "warn"): None,
    ("TR-C02", "origin"): None, ("TR-C02", "weight"): "-",
    ("TR-S03", "cert"): None, ("TR-S03", "std"): None, ("TR-S03", "warn"): None, ("TR-S03", "age"): None,
    ("HE-T01", "battery"): None, ("HE-T01", "cert"): None,
    ("HO-B01", "package"): "待补",
    ("HO-R02", "warn"): None, ("HO-R02", "cert"): None, ("HO-R02", "carton"): None,
}

# 补齐批次：valid=True 的记录进入暂存区通过；valid=False 的记录进入错误隔离区。
VALID_KEYS = [
    ("NB-D01", "cert"),
    ("NB-D03", "age"), ("NB-D03", "carton"),
    ("FE-B01", "bpa"),
    ("FE-B02", "cert"), ("FE-B02", "std"),
    ("FE-C03", "spec"),
    ("FE-S04", "warn"),
    ("FO-S02", "material"),
    ("FO-C03", "std"),
    ("FO-P04", "origin"),
    ("SK-L01", "std"),
    ("SK-S02", "warn"),
    ("TY-P01", "age"),
    ("TY-B02", "cert"),
    ("TY-E03", "warn"),
    ("AP-O01", "material"),
    ("AP-S02", "cert"), ("AP-S02", "std"),
    ("TR-T01", "warn"),
    ("TR-C02", "origin"),
    ("TR-S03", "std"), ("TR-S03", "warn"),
    ("HE-T01", "battery"), ("HE-T01", "cert"),
    ("HO-R02", "warn"), ("HO-R02", "carton"),
]

ERROR_ROWS = {
    ("NB-D03", "cert"): {"code": "E02", "reason": "检测报告已过有效期", "valid_to": "2025-10-31", "write": "否"},
    ("FE-C03", "material"): {"code": "E05", "reason": "供应商填报玻璃与学饮杯规格书Tritan杯身冲突", "valid_to": "2027-06-30", "write": "是", "wrong": "玻璃"},
    ("FE-C03", "bpa"): {"code": "E01", "reason": "BPA-free缺食品接触材料检测报告证据", "valid_to": "", "write": "否"},
    ("FO-C03", "cert"): {"code": "E02", "reason": "检测报告已过有效期", "valid_to": "2025-09-30", "write": "否"},
    ("SK-S02", "material"): {"code": "E03", "reason": "成分表未列全成分且含非法占位符", "valid_to": "2027-03-31", "write": "否", "wrong": "水/甘油/香精??"},
    ("SK-S02", "cert"): {"code": "E01", "reason": "备案凭证编号缺失", "valid_to": "", "write": "否"},
    ("TY-E03", "battery"): {"code": "E04", "reason": "电池类型不在枚举域", "valid_to": "2027-01-31", "write": "是", "wrong": "9V方块电池"},
    ("TR-S03", "cert"): {"code": "E05", "reason": "证书型号CR-9与商品TR-S03不一致", "valid_to": "2028-04-30", "write": "是", "wrong": "3C证书2024011207006611"},
    ("HO-R02", "cert"): {"code": "E02", "reason": "检测报告已过有效期", "valid_to": "2025-10-15", "write": "否"},
}

ERROR_CODE_ROWS = [
    ("E01", "证据缺失", "必填证据类型或证据编号为空", "预写入门禁拦截，错误行隔离，不写入生产"),
    ("E02", "证据过期", "证据有效期早于基准日2025-11-17", "预写入门禁拦截，错误行隔离，不写入生产"),
    ("E03", "格式非法", "值不满足属性字典格式或含非法占位符", "预写入门禁拦截，错误行隔离，不写入生产"),
    ("E04", "枚举非法", "值不在附件02枚举域", "若格式预检漏放并已写入，须生成回滚单"),
    ("E05", "跨字段冲突", "补录值与SKU型号/规格/证书对象不一致", "若已写入，须生成回滚单并恢复缺失前原值"),
]

# ============ 计算基线 ============
BASELINE_VALUES = {}
SNAPSHOT_PRODUCTS = []
for p in PRODUCTS:
    q = dict(p)
    for k, *_ in ATTRS:
        BASELINE_VALUES[(p["sku"], k)] = p.get(k, "")
        if (p["sku"], k) in MISSING_RAW:
            q[k] = MISSING_RAW[(p["sku"], k)]
    SNAPSHOT_PRODUCTS.append(q)


def is_missing_value(v):
    if v is None:
        return True
    if isinstance(v, str) and v.strip() in INVALID_TOKENS:
        return True
    return False


def missing_reason(v):
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return "空白"
    return "无效占位值"


def condition_active(p, key):
    if key == "battery":
        return p["electric"] == "是"
    if key == "warn" and p["cat"] == "家居寝居":
        return p["bedrail"] == "是"
    return False


def effective_attrs_for(p):
    out = []
    for key, *_ in ATTRS:
        req, crit = TEMPLATES[p["cat"]][key]
        if req == "必填" or (req == "条件必填" and condition_active(p, key)):
            out.append((key, crit))
    return out


def tier_of(missing_count, effective_count):
    if missing_count == 0:
        return "完整"
    if missing_count * 10 <= effective_count:
        return "低缺失"
    if missing_count * 10 < effective_count * 3:
        return "中缺失"
    return "高缺失"


def batch_for(item_criticality, tier):
    if item_criticality == "红线":
        return "R0红线加急"
    return {"高缺失": "B1高缺失批", "中缺失": "B2中缺失批", "低缺失": "B3低缺失批", "完整": "—"}[tier]


# 快照计算
sku_rows = []
missing_items = []
for p in SNAPSHOT_PRODUCTS:
    eff = effective_attrs_for(p)
    eff_n = len(eff)
    miss = []
    red_n = 0
    for key, crit in eff:
        val = p.get(key, "")
        if is_missing_value(val):
            miss.append((key, crit, val))
            if crit == "红线":
                red_n += 1
    m_n = len(miss)
    tier = tier_of(m_n, eff_n)
    sku_rows.append({
        "product": p, "effective_count": eff_n, "missing_count": m_n,
        "missing_rate": m_n / eff_n if eff_n else 0, "tier": tier, "redline_missing_count": red_n,
    })
    for key, crit, val in miss:
        batch = batch_for(crit, tier)
        missing_items.append({
            "sku": p["sku"], "name": p["name"], "cat": p["cat"], "subcat": p["subcat"],
            "supplier": p["supplier"], "attr_key": key, "attr_code": ATTR[key]["code"],
            "attr_name": ATTR[key]["name"], "raw": val, "missing_reason": missing_reason(val),
            "criticality": crit, "effective_count": eff_n, "missing_count": m_n,
            "missing_rate": m_n / eff_n, "tier": tier, "batch": batch,
            "deadline": DEADLINES[batch], "evidence": ATTR[key]["evidence"],
        })

# 补齐批次状态
completion_map = {}
for key in VALID_KEYS:
    completion_map[key] = {"status": "暂存通过", "code": "", "reason": "", "write": "暂存区", "rollback": "不适用"}
for key, err in ERROR_ROWS.items():
    completion_map[key] = {"status": "错误隔离", "code": err["code"], "reason": err["reason"], "write": err["write"], "rollback": "不适用"}

for item in missing_items:
    key = (item["sku"], item["attr_key"])
    c = completion_map.get(key)
    if c is None:
        item["completion_status"] = "未发起"
        item["error_code"] = ""
        item["error_reason"] = ""
        item["next_action"] = "按批次发起采集并补齐证据"
    elif c["status"] == "暂存通过":
        item["completion_status"] = "暂存通过"
        item["error_code"] = ""
        item["error_reason"] = ""
        item["next_action"] = "复核证据后发布到生产主数据"
    else:
        item["completion_status"] = "错误隔离"
        item["error_code"] = c["code"]
        item["error_reason"] = c["reason"]
        item["next_action"] = "退回供应商整改后重新入批"

# 统计
n_sku = len(PRODUCTS)
effective_total = sum(r["effective_count"] for r in sku_rows)
missing_total = len(missing_items)
redline_missing = [x for x in missing_items if x["criticality"] == "红线"]
nonredline_missing = [x for x in missing_items if x["criticality"] != "红线"]
redline_skus = sorted({x["sku"] for x in redline_missing})
tier_counts = Counter(r["tier"] for r in sku_rows)
placeholder_count = sum(1 for x in missing_items if x["missing_reason"] == "无效占位值")
blank_count = missing_total - placeholder_count
completion_valid_count = len(VALID_KEYS)
completion_error_count = len(ERROR_ROWS)
completion_rows = completion_valid_count + completion_error_count
not_started_count = missing_total - completion_rows
rollback_needed = sum(1 for e in ERROR_ROWS.values() if e.get("write") == "是")
rollback_done = rollback_needed

# 类目统计
cat_stats = defaultdict(lambda: {"sku": 0, "effective": 0, "missing": 0, "redline": 0})
for r in sku_rows:
    cat = r["product"]["cat"]
    cat_stats[cat]["sku"] += 1
    cat_stats[cat]["effective"] += r["effective_count"]
    cat_stats[cat]["missing"] += r["missing_count"]
for x in redline_missing:
    cat_stats[x["cat"]]["redline"] += 1

# ============ 通用写表 ============
def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r_idx, row in enumerate(rows, 3):
        for c_idx, v in enumerate(row, 1):
            ws.cell(row=r_idx, column=c_idx, value=v)
    autowidth(ws, widths)
    ws.freeze_panes = "A3"
    ws.auto_filter.ref = f"A2:{openpyxl.utils.get_column_letter(len(headers))}{len(rows)+2}"
    wrap_all(ws, 3)


def save_wb(wb, path):
    wb.save(path)
    print("written", path)


def iso(d):
    return d.isoformat() if isinstance(d, date) else d


# ============ 附件01：存量SKU属性快照 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU属性快照"
headers = ["商品编码", "商品名称", "一级类目", "二级类目", "在售状态", "销售渠道", "供应商", "是否带电", "是否床护栏"]
headers += [f"{a[1]} {a[2]}" for a in ATTRS]
headers += ["快照日期"]
rows = []
for p in SNAPSHOT_PRODUCTS:
    row = [p["sku"], p["name"], p["cat"], p["subcat"], "在售", p["channel"], p["supplier"], p["electric"], p["bedrail"]]
    row += [p.get(k, "") for k, *_ in ATTRS]
    row.append(BASE_DATE.isoformat())
    rows.append(row)
fill_sheet(ws, "附件01｜棉朵BloomBaby存量SKU属性快照（基准日2025-11-17）", headers, rows,
           [13, 24, 11, 12, 9, 22, 13, 9, 10] + [24, 12, 18, 11, 18, 13, 12, 10, 22, 24, 13, 13, 16, 36, 24, 12])
ws2 = wb.create_sheet("快照口径")
fill_sheet(ws2, "快照口径说明", ["项目", "口径"], [
    ("数据来源", "ERP商品主数据生产库只读快照；快照日期2025-11-17 06:00"),
    ("空白含义", "生产库字段为空；空白是缺失认定对象"),
    ("占位值", "TBD/待补/未知/-/—/无 均视为无效占位值；按缺失处理"),
    ("选填字段", "A15洗护/保养说明为选填，空白不计入缺失率"),
    ("在售范围", "仅覆盖在售SKU；停售与新品建档SKU不在本批次治理范围"),
], [18, 100])
save_wb(wb, os.path.join(ATT, "附件01_存量SKU属性快照.xlsx"))

# ============ 附件02：属性字典与合规红线清单 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "属性字典"
rows = []
for key, code, name, typ, unit, clean, evidence in ATTRS:
    rows.append((code, name, typ, unit, clean, "TBD/待补/未知/-/—/无", evidence))
fill_sheet(ws, "附件02｜商品属性字典与取值规范", ["属性编码", "属性名", "类型/格式", "单位/枚举", "清洗口径", "无效占位值", "证据要求"], rows,
           [10, 16, 12, 34, 46, 22, 38])
ws2 = wb.create_sheet("合规红线清单")
red_rows = []
for key, *_ in ATTRS:
    if key in ("cert", "std", "material", "bpa", "small", "battery", "warn"):
        cats = []
        for cat, template in TEMPLATES.items():
            req, crit = template[key]
            if crit == "红线" and req in ("必填", "条件必填"):
                cats.append(f"{cat}({req})")
        red_rows.append((ATTR[key]["code"], ATTR[key]["name"], "；".join(cats), REDLINE_REASONS[key], ATTR[key]["evidence"]))
fill_sheet(ws2, "合规红线属性清单", ["属性编码", "属性名", "红线适用类目", "红线理由", "最低证据要求"], red_rows,
           [10, 16, 42, 58, 42])
ws3 = wb.create_sheet("证据类型")
fill_sheet(ws3, "证据类型与接受标准", ["证据类型", "适用属性", "接受标准", "有效期判定"], [
    ("第三方检测报告", "认证/检测报告、安全执行标准、材质/成分", "报告编号、样品型号、测试项目、签发日期齐全", "有效期须不早于2025-11-17"),
    ("3C证书/注册备案凭证", "认证/检测报告", "证书编号可在监管平台核验，型号覆盖SKU", "证书状态有效"),
    ("食品接触材料检测报告", "是否BPA-free、喂养类材质", "覆盖食品接触材质与BPA项目", "有效期须不早于2025-11-17"),
    ("供应商规格书", "规格/重量/尺寸/箱规/产地/电池类型/警示语", "供应商盖章或系统留痕版本", "版本日期须不晚于当前规格变更"),
    ("包装稿/说明书", "警示语、洗护/保养说明", "与最终销售包装版本一致", "版本未过期"),
], [24, 38, 54, 30])
save_wb(wb, os.path.join(ATT, "附件02_属性字典与合规红线清单.xlsx"))

# ============ 附件03：类目属性模板与必填矩阵 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "类目必填矩阵"
headers = ["一级类目"] + [f"{a[1]} {a[2]}" for a in ATTRS]
rows = []
for cat in TEMPLATES:
    row = [cat]
    for key, *_ in ATTRS:
        req, crit = TEMPLATES[cat][key]
        if req == "必填":
            row.append(f"必填-{crit}")
        elif req == "条件必填":
            row.append(f"条件必填-{crit}")
        elif req == "选填":
            row.append("选填")
        else:
            row.append("不适用")
    rows.append(row)
fill_sheet(ws, "附件03｜类目差异属性模板（必填/条件必填/选填/不适用）", headers, rows,
           [13] + [16] * len(ATTRS))
ws2 = wb.create_sheet("条件必填规则")
fill_sheet(ws2, "条件必填规则", ["规则编号", "属性", "适用类目", "触发条件", "生效口径"], CONDITION_RULES,
           [10, 18, 28, 24, 58])
ws3 = wb.create_sheet("模板口径")
fill_sheet(ws3, "模板口径说明", ["项目", "说明"], [
    ("有效采集项", "必填项与已触发条件必填项。缺失率分母只统计有效采集项"),
    ("选填项", "选填项可为空，不计入缺失率；若填报仍须符合字典格式"),
    ("不适用项", "类目不适用项不得强行采集，不计入缺失率"),
    ("关键性", "红线/重要/运营用于治理排序；红线缺失不受缺失率大小影响，优先进入R0"),
], [18, 100])
save_wb(wb, os.path.join(ATT, "附件03_类目属性模板与必填矩阵.xlsx"))

# ============ 附件04：缺失率分层治理规则 ============
RULES = [
    ("GM-01", "有效采集范围", "按附件03确定SKU所属一级类目的必填项；条件必填项只在触发条件成立时纳入。选填与不适用项均不计入缺失率分母。"),
    ("GM-02", "缺失认定", "有效采集项为空，或值为TBD/待补/未知/-/—/无，均认定为缺失。缺失原因分为空白与无效占位值。"),
    ("GM-03", "缺失率计算", "SKU缺失率=缺失有效属性数/应采集有效属性数。类目与总体缺失率按同一分子分母汇总，不使用SKU算术平均。"),
    ("GM-04", "缺失率分层", "完整=0；低缺失=0<缺失率≤10%；中缺失=10%<缺失率<30%；高缺失=缺失率≥30%。边界值按闭区间落入低缺失或高缺失。"),
    ("GM-05", "红线优先", "任一有效采集的红线属性缺失即进入R0红线加急批，补齐时限2个工作日；该SKU的非红线缺失项仍按SKU缺失率层级进入B1/B2/B3批次。"),
    ("GM-06", "分层SLA", "B1高缺失批5个工作日、B2中缺失批10个工作日、B3低缺失批15个工作日。时限自基准日2025-11-17起算且含基准日，只计周一至周五。"),
    ("GM-07", "补齐验收", "补录值必须符合附件02类型、枚举、格式与证据要求。通过行进入暂存区，复核证据后发布；未通过行不得写入生产主数据。"),
    ("GM-08", "错误隔离与回滚", "批次执行错误行隔离。若错误行已写入生产，必须生成回滚单，恢复写入前原值并核对原值哈希；回滚状态=完成才算闭环。"),
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "治理规则"
fill_sheet(ws, "附件04｜存量属性缺失率分层治理规则", ["规则编号", "规则名称", "规则内容"], RULES, [10, 18, 110])
ws2 = wb.create_sheet("SLA日历")
sla_rows = [
    ("R0红线加急", "任一红线有效属性缺失", 2, DEADLINES["R0红线加急"].isoformat(), "商品主数据专员牵头，合规当日复核"),
    ("B1高缺失批", "SKU缺失率≥30%的非红线缺失项", 5, DEADLINES["B1高缺失批"].isoformat(), "类目运营批量补资料"),
    ("B2中缺失批", "10%<SKU缺失率<30%的非红线缺失项", 10, DEADLINES["B2中缺失批"].isoformat(), "供应商按周补齐"),
    ("B3低缺失批", "0<SKU缺失率≤10%的非红线缺失项", 15, DEADLINES["B3低缺失批"].isoformat(), "例行治理队列"),
]
fill_sheet(ws2, "治理批次与SLA日历", ["治理批次", "适用范围", "SLA工作日", "截止日", "责任分工"], sla_rows, [18, 52, 12, 14, 42])
ws3 = wb.create_sheet("批处理门禁")
fill_sheet(ws3, "批量补齐写入门禁", ["门禁", "通过条件", "失败处置"], [
    ("G1格式门禁", "类型、枚举、正则格式全部通过", "失败行进入错误隔离区"),
    ("G2证据门禁", "证据类型、编号、有效期、SKU型号覆盖全部通过", "失败行进入错误隔离区；已写入行触发回滚"),
    ("G3发布门禁", "暂存区记录经主数据专员复核", "未复核不得发布"),
    ("G4回滚门禁", "回滚单号存在、状态完成、原值哈希一致", "未闭环批次不得结案"),
], [18, 58, 58])
save_wb(wb, os.path.join(ATT, "附件04_缺失率分层治理规则.xlsx"))

# ============ 附件05：补齐批次与证据台账 ============
def evidence_type_for(attr_key, crit):
    if attr_key == "cert":
        return "第三方检测报告/3C证书/注册备案凭证"
    if attr_key == "std":
        return "第三方检测报告"
    if attr_key == "bpa":
        return "食品接触材料检测报告"
    if crit == "红线":
        return "法规标签/检测报告"
    return "供应商规格书"


completion_rows_out = []
rollback_rows = []
line_no = 1
for key in VALID_KEYS + list(ERROR_ROWS.keys()):
    sku, attr_key = key
    p = next(x for x in PRODUCTS if x["sku"] == sku)
    err = ERROR_ROWS.get(key)
    is_error = err is not None
    supplied = err.get("wrong", BASELINE_VALUES[key]) if is_error else BASELINE_VALUES[key]
    code = err["code"] if is_error else ""
    reason = err["reason"] if is_error else ""
    valid_to = err["valid_to"] if is_error else "2027-12-31"
    if attr_key in ("spec", "weight", "package", "carton", "origin", "age", "warn", "care"):
        valid_to = valid_to if is_error else "2027-06-30"
    evidence_type = evidence_type_for(attr_key, TEMPLATES[p["cat"]][attr_key][1])
    evidence_id = "" if code == "E01" else f"EV-{sku.replace('-', '')}-{ATTR[attr_key]['code']}-2025"
    result = "错误隔离" if is_error else "暂存通过"
    write_state = "已写入后回滚" if is_error and err.get("write") == "是" else ("未写入生产" if is_error else "暂存区待发布")
    rollback_no = ""
    rollback_status = "不适用"
    close_result = "无需回滚" if not is_error else "隔离闭环"
    if is_error and err.get("write") == "是":
        rollback_no = f"RBK-20251117-{len(rollback_rows)+1:02d}"
        rollback_status = "完成"
        close_result = "回滚闭环"
        rollback_rows.append((rollback_no, sku, ATTR[attr_key]["code"] + " " + ATTR[attr_key]["name"], code, "恢复原缺失前空白", "完成", "原值哈希一致"))
    completion_rows_out.append((
        "IMP-20251117-A", f"L{line_no:03d}", sku, p["name"], ATTR[attr_key]["code"], ATTR[attr_key]["name"],
        supplied, evidence_type, evidence_id, valid_to, p["supplier"], result, code, reason,
        write_state, rollback_no, rollback_status, close_result
    ))
    line_no += 1

wb = openpyxl.Workbook()
ws = wb.active
ws.title = "补齐批次明细"
fill_sheet(ws, "附件05｜补齐批次IMP-20251117-A与证据台账", ["批次号", "行号", "商品编码", "商品名称", "属性编码", "属性名", "补录值", "证据类型", "证据编号", "证据有效期", "供应商", "校验结果", "错误代码", "错误原因", "写入门禁状态", "回滚单号", "回滚状态", "闭环结论"], completion_rows_out,
           [18, 8, 12, 24, 9, 15, 34, 30, 28, 14, 13, 12, 10, 44, 15, 18, 12, 14])
ws2 = wb.create_sheet("错误代码表")
fill_sheet(ws2, "错误代码与处置要求", ["错误代码", "错误名称", "判定口径", "处置要求"], ERROR_CODE_ROWS, [10, 16, 52, 60])
ws3 = wb.create_sheet("回滚闭环")
fill_sheet(ws3, "已写入错误行回滚闭环台账", ["回滚单号", "商品编码", "属性", "错误代码", "回滚动作", "回滚状态", "哈希核对"], rollback_rows,
           [18, 12, 20, 10, 32, 12, 18])
ws4 = wb.create_sheet("批次摘要")
fill_sheet(ws4, "批次摘要", ["指标", "数值", "口径"], [
    ("补齐批次行数", completion_rows, "暂存通过+错误隔离"),
    ("暂存通过", completion_valid_count, "通过G1/G2门禁，待发布"),
    ("错误隔离", completion_error_count, "未通过门禁，隔离待整改"),
    ("已写入后回滚", rollback_needed, "错误行已写入生产，需要回滚"),
    ("回滚完成", rollback_done, "回滚状态完成且原值哈希一致"),
], [24, 14, 68])
save_wb(wb, os.path.join(ATT, "附件05_补齐批次与证据台账.xlsx"))

# ============ 交付物 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "SKU分层总览"
rows = []
for r in sku_rows:
    p = r["product"]
    tier = r["tier"]
    batch = "—" if tier == "完整" else {"高缺失": "B1高缺失批", "中缺失": "B2中缺失批", "低缺失": "B3低缺失批"}[tier]
    normal_deadline = "—" if tier == "完整" else DEADLINES[batch].isoformat()
    red_deadline = DEADLINES["R0红线加急"].isoformat() if r["redline_missing_count"] else "—"
    rows.append((p["sku"], p["name"], p["cat"], p["subcat"], p["supplier"], r["effective_count"], r["missing_count"],
                 f"{r['missing_rate']*100:.1f}%", tier, r["redline_missing_count"],
                 "是" if r["redline_missing_count"] else "否", red_deadline, batch, normal_deadline))
fill_sheet(ws, "存量SKU属性缺失率分层总览", ["商品编码", "商品名称", "一级类目", "二级类目", "供应商", "应采集数", "缺失数", "缺失率", "缺失率层级", "红线缺失数", "红线加急", "红线截止日", "普通治理批次", "普通截止日"], rows,
           [12, 25, 11, 14, 13, 10, 9, 10, 11, 11, 10, 14, 14, 14])

ws2 = wb.create_sheet("缺失属性明细")
detail_rows = []
for x in missing_items:
    detail_rows.append((x["sku"], x["name"], x["cat"], x["attr_code"], x["attr_name"], "" if x["raw"] is None else x["raw"],
                        x["missing_reason"], x["criticality"], x["tier"], x["batch"], x["deadline"].isoformat(),
                        x["completion_status"], x["error_code"], x["error_reason"], x["next_action"], x["evidence"]))
fill_sheet(ws2, "缺失属性明细与整改动作", ["商品编码", "商品名称", "一级类目", "属性编码", "属性名", "当前值", "缺失原因", "关键性", "SKU层级", "治理批次", "截止日", "补齐状态", "错误代码", "错误原因", "下一动作", "证据要求"], detail_rows,
           [12, 25, 11, 9, 15, 24, 12, 10, 11, 13, 14, 12, 10, 40, 36, 38])

ws3 = wb.create_sheet("红线优先清单")
red_rows_out = []
for x in redline_missing:
    red_rows_out.append((x["sku"], x["name"], x["cat"], x["attr_code"], x["attr_name"], x["missing_reason"], x["tier"],
                         x["deadline"].isoformat(), x["completion_status"], x["error_code"], x["next_action"], x["evidence"]))
fill_sheet(ws3, "合规红线属性优先补齐清单", ["商品编码", "商品名称", "一级类目", "属性编码", "属性名", "缺失原因", "SKU层级", "红线截止日", "补齐状态", "错误代码", "下一动作", "最低证据要求"], red_rows_out,
           [12, 25, 11, 9, 15, 12, 11, 14, 12, 10, 38, 42])

ws4 = wb.create_sheet("补齐批次核验")
fill_sheet(ws4, "补齐批次核验、错误隔离与回滚闭环", ["批次号", "行号", "商品编码", "商品名称", "属性编码", "属性名", "补录值", "证据类型", "证据编号", "证据有效期", "供应商", "校验结果", "错误代码", "错误原因", "写入门禁状态", "回滚单号", "回滚状态", "闭环结论"], completion_rows_out,
           [18, 8, 12, 24, 9, 15, 34, 30, 28, 14, 13, 12, 10, 44, 15, 18, 12, 14])

ws5 = wb.create_sheet("统计汇总")
cat_rows = []
for cat in TEMPLATES:
    st = cat_stats[cat]
    rate = st["missing"] / st["effective"] if st["effective"] else 0
    cat_rows.append((cat, st["sku"], st["effective"], st["missing"], f"{rate*100:.1f}%", st["redline"]))
summary_rows = [
    ("治理范围", "在售SKU", n_sku, "个", "附件01快照"),
    ("治理范围", "应采集有效属性", effective_total, "项次", "必填+已触发条件必填；选填不计"),
    ("缺失认定", "缺失属性", missing_total, "项次", pct(missing_total, effective_total)),
    ("缺失认定", "空白/无效占位值", f"{blank_count}/{placeholder_count}", "项次", "空白计数/无效占位值计数"),
    ("缺失率分层", "完整SKU", tier_counts.get("完整", 0), "个", pct(tier_counts.get("完整", 0), n_sku)),
    ("缺失率分层", "低缺失SKU", tier_counts.get("低缺失", 0), "个", pct(tier_counts.get("低缺失", 0), n_sku)),
    ("缺失率分层", "中缺失SKU", tier_counts.get("中缺失", 0), "个", pct(tier_counts.get("中缺失", 0), n_sku)),
    ("缺失率分层", "高缺失SKU", tier_counts.get("高缺失", 0), "个", pct(tier_counts.get("高缺失", 0), n_sku)),
    ("红线优先", "红线缺失属性", len(redline_missing), "项次", pct(len(redline_missing), missing_total)),
    ("红线优先", "涉及红线缺失SKU", len(redline_skus), "个", pct(len(redline_skus), n_sku)),
    ("补齐批次", "补齐批次行数", completion_rows, "行", "暂存通过+错误隔离"),
    ("补齐批次", "暂存通过", completion_valid_count, "行", pct(completion_valid_count, completion_rows)),
    ("补齐批次", "错误隔离", completion_error_count, "行", pct(completion_error_count, completion_rows)),
    ("补齐批次", "未发起补齐", not_started_count, "项次", pct(not_started_count, missing_total)),
    ("回滚闭环", "需回滚/已完成", f"{rollback_needed}/{rollback_done}", "行", "错误行已写入生产的回滚闭环"),
    ("SLA", "R0红线截止日", DEADLINES["R0红线加急"].isoformat(), "日期", "2个工作日，含基准日"),
    ("SLA", "B1高缺失截止日", DEADLINES["B1高缺失批"].isoformat(), "日期", "5个工作日，含基准日"),
    ("SLA", "B2中缺失截止日", DEADLINES["B2中缺失批"].isoformat(), "日期", "10个工作日，含基准日"),
    ("SLA", "B3低缺失截止日", DEADLINES["B3低缺失批"].isoformat(), "日期", "15个工作日，含基准日"),
]
fill_sheet(ws5, "统计汇总", ["主题", "指标", "数值", "单位", "口径/分母"], summary_rows, [16, 24, 18, 10, 58])
ws6 = wb.create_sheet("类目统计")
fill_sheet(ws6, "类目缺失率统计", ["一级类目", "SKU数", "应采集有效属性", "缺失属性", "类目缺失率", "红线缺失"], cat_rows,
           [14, 10, 16, 12, 12, 12])
save_wb(wb, os.path.join(DEL, "存量商品属性缺失分层治理与补齐优先级清单.xlsx"))

# ============ stats.json ============
stats = {
    "baseline_date": BASE_DATE.isoformat(),
    "sku_total": n_sku,
    "effective_attr_total": effective_total,
    "missing_items": missing_total,
    "overall_missing_rate": pct(missing_total, effective_total),
    "overall_missing_rate_pct": round(missing_total / effective_total * 100, 1),
    "blank_missing": blank_count,
    "placeholder_missing": placeholder_count,
    "redline_missing_items": len(redline_missing),
    "nonredline_missing_items": len(nonredline_missing),
    "redline_missing_share": pct(len(redline_missing), missing_total),
    "redline_sku_count": len(redline_skus),
    "redline_sku_share": pct(len(redline_skus), n_sku),
    "tier_counts": {k: tier_counts.get(k, 0) for k in ["完整", "低缺失", "中缺失", "高缺失"]},
    "tier_shares": {k: pct(tier_counts.get(k, 0), n_sku) for k in ["完整", "低缺失", "中缺失", "高缺失"]},
    "completion_rows": completion_rows,
    "completion_valid": completion_valid_count,
    "completion_error": completion_error_count,
    "completion_valid_share": pct(completion_valid_count, completion_rows),
    "completion_error_share": pct(completion_error_count, completion_rows),
    "not_started": not_started_count,
    "not_started_share": pct(not_started_count, missing_total),
    "rollback_needed": rollback_needed,
    "rollback_done": rollback_done,
    "rollback_closure": f"{rollback_done}/{rollback_needed}",
    "deadlines": {k: v.isoformat() for k, v in DEADLINES.items()},
    "category_stats": {
        cat: {
            "sku": cat_stats[cat]["sku"],
            "effective": cat_stats[cat]["effective"],
            "missing": cat_stats[cat]["missing"],
            "missing_rate": f"{(cat_stats[cat]['missing'] / cat_stats[cat]['effective'] * 100 if cat_stats[cat]['effective'] else 0):.1f}%",
            "redline_missing": cat_stats[cat]["redline"],
        }
        for cat in TEMPLATES
    },
    "redline_skus": redline_skus,
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=2)
print("written", os.path.join(TMP, "stats.json"))
print(json.dumps({k: stats[k] for k in ["sku_total", "effective_attr_total", "missing_items", "overall_missing_rate", "redline_missing_items", "redline_sku_count", "tier_counts", "completion_rows", "completion_valid", "completion_error", "not_started", "rollback_closure"]}, ensure_ascii=False, indent=2))
