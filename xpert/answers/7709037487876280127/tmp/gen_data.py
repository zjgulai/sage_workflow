#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037487876280127 更新售后处理状态（棉朵BloomBaby 常规售后状态机：退货退款/换货/维修）。"""
import json
import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from datetime import date, datetime, time as dtime, timedelta
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037487876280127"
ENTITY = "棉朵BloomBaby"
LEGAL_ENTITY = "棉朵（上海）母婴科技有限公司"
AS_OF = datetime(2026, 11, 30, 18, 0)          # 状态更新报告基准时点
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

D = lambda x: Decimal(str(x))
def money(x):
    return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s):
    return datetime.fromisoformat(s)
def fnum(x):
    if isinstance(x, Decimal):
        return float(x)
    if isinstance(x, (date, datetime)):
        return float(to_excel(x))
    return x
def fmt_money(x):
    return f"{D(x):.2f}"
def hours(td):
    return td.total_seconds() / 3600.0

# ============================================================
# 一、状态机、SLA 与异常规则（唯一事实源）
# ============================================================
TYPES = ["退货退款", "换货", "维修"]
PATHS = {
    "退货退款": ["受理", "审核", "待退货", "退货在途", "退货签收", "质检完成", "退款执行", "已完成"],
    "换货": ["受理", "审核", "待退货", "退货在途", "退货签收", "质检完成", "换货发货", "已完成"],
    "维修": ["受理", "审核", "待寄修", "寄修在途", "维修签收", "维修完成", "已完成"],
}
PATH_TEXT = {k: "→".join(v) for k, v in PATHS.items()}
TERMINAL = {"已完成", "已关闭-审核驳回", "已关闭-超时未退货", "已关闭-超时未寄修", "已关闭-客户撤销", "已关闭-质检争议"}
TERMINAL_CLASS = {
    "已完成": "正常完成", "已关闭-审核驳回": "审核驳回关闭", "已关闭-超时未退货": "超时未退货关闭",
    "已关闭-超时未寄修": "超时未寄修关闭", "已关闭-客户撤销": "客户撤销关闭",
    "已关闭-质检争议": "质检争议关闭",
}
# 允许迁移：(类型, 从状态, 到状态, 说明)
TRANSITIONS = []
def _add(typ, frm, to, note):
    TRANSITIONS.append((typ, frm, to, note))
for t in ("退货退款", "换货"):
    _add(t, "申请", "受理", "客户提交售后申请，系统创建工单并受理")
    _add(t, "受理", "审核", "受理后进入售后审核")
    _add(t, "审核", "待退货", "审核通过，等待客户寄回商品")
    _add(t, "审核", "已关闭-审核驳回", "审核驳回，工单关闭")
    _add(t, "待退货", "退货在途", "客户已寄出退货商品")
    _add(t, "待退货", "已关闭-客户撤销", "客户撤销申请")
    _add(t, "待退货", "已关闭-超时未退货", "超过退货物流SLA+72h未寄出，系统自动关闭")
    _add(t, "退货在途", "退货签收", "仓库签收退货商品")
    _add(t, "退货在途", "已关闭-客户撤销", "客户撤销申请")
    _add(t, "退货在途", "已关闭-超时未退货", "超过退货物流SLA+72h未签收，系统自动关闭")
    _add(t, "退货签收", "质检完成", "质检完成并给出结果")
    _add(t, "退货签收", "已关闭-客户撤销", "客户撤销申请")
    _add(t, "质检完成", "质检争议", "质检不合格或客户对结果有异议，挂起仲裁")
    _add(t, "质检完成", "已关闭-客户撤销", "客户撤销申请")
    _add(t, "质检争议", "已关闭-质检争议", "仲裁拒绝退款/换货，工单关闭")
for t, last_state in (("退货退款", "退款执行"), ("换货", "换货发货")):
    _add(t, "质检完成", last_state, "质检合格，进入退款执行/换货发货")
    _add(t, "质检争议", last_state, "仲裁支持，进入退款执行/换货发货")
    _add(t, last_state, "已完成", "退款到账/换货商品签收，售后完成")
_add("维修", "申请", "受理", "客户提交维修申请，系统创建工单并受理")
_add("维修", "受理", "审核", "受理后进入售后审核")
_add("维修", "审核", "待寄修", "审核通过，等待客户寄回商品")
_add("维修", "审核", "已关闭-审核驳回", "审核驳回，工单关闭")
_add("维修", "待寄修", "寄修在途", "客户已寄出商品")
_add("维修", "待寄修", "已关闭-客户撤销", "客户撤销申请")
_add("维修", "待寄修", "已关闭-超时未寄修", "超过寄修物流SLA+72h未寄出，系统自动关闭")
_add("维修", "寄修在途", "维修签收", "维修中心签收商品")
_add("维修", "寄修在途", "已关闭-客户撤销", "客户撤销申请")
_add("维修", "寄修在途", "已关闭-超时未寄修", "超过寄修物流SLA+72h未签收，系统自动关闭")
_add("维修", "维修签收", "维修完成", "维修完成")
_add("维修", "维修签收", "已关闭-客户撤销", "客户撤销申请")
_add("维修", "维修完成", "已完成", "维修商品退回客户签收，售后完成")
TRANSITION_SET = {(t, f, o) for t, f, o, _ in TRANSITIONS}
# SLA 阶段：(阶段, 起始状态("apply"=申请时间), 结束状态, 上限小时)
STAGES = {
    "退货退款": [
        ("受理时效", "apply", "受理", 4), ("审核时效", "受理", "审核", 24),
        ("退货物流时效", "审核", "退货签收", 240), ("质检时效", "退货签收", "质检完成", 48),
        ("退款执行时效", "质检完成", "退款执行", 48), ("退款到账时效", "退款执行", "已完成", 24),
    ],
    "换货": [
        ("受理时效", "apply", "受理", 4), ("审核时效", "受理", "审核", 24),
        ("退货物流时效", "审核", "退货签收", 240), ("质检时效", "退货签收", "质检完成", 48),
        ("换货发货时效", "质检完成", "换货发货", 24), ("换货送达时效", "换货发货", "已完成", 72),
    ],
    "维修": [
        ("受理时效", "apply", "受理", 4), ("审核时效", "受理", "审核", 24),
        ("寄修物流时效", "审核", "维修签收", 120), ("维修时效", "维修签收", "维修完成", 168),
        ("维修交付时效", "维修完成", "已完成", 72),
    ],
}
AUTO_CLOSE = {("退货退款", "退货签收"): ("待退货", "退货在途", "退货签收", 312, "已关闭-超时未退货"),
              ("换货", "退货签收"): ("待退货", "退货在途", "退货签收", 312, "已关闭-超时未退货"),
              ("维修", "维修签收"): ("待寄修", "寄修在途", "维修签收", 192, "已关闭-超时未寄修")}
# 异常边界规则（附件05判定矩阵）
EXC_RULES = [
    ("E1", "超时未退货自动关闭", "退货退款/换货：审核通过后退货签收超过退货物流SLA240h+宽限72h仍未签收", "自动关闭为已关闭-超时未退货，不予退款/换货", "状态机更新核心动作"),
    ("E2", "超时未寄修自动关闭", "维修：审核通过后维修中心签收超过寄修物流SLA120h+宽限72h仍未签收", "自动关闭为已关闭-超时未寄修", "状态机更新核心动作"),
    ("E3", "质检争议挂起", "质检不合格或客户对质检结果有异议，进入质检争议仲裁", "挂起退款/换货，仲裁支持则继续、拒绝则关闭", "非终态挂起"),
    ("E4", "部分退款", "退货退款登记退款金额小于商品金额且大于0", "标记部分退款，需财务复核协商依据", "金额口径异常"),
    ("E5", "金额倒挂", "退货退款登记退款金额大于商品金额", "标记金额倒挂，退回客服核对", "数据异常"),
    ("E6", "重复申请", "同一关联订单号存在多张售后单", "全部关联单标记重复申请嫌疑，人工核实", "主数据异常"),
    ("E7", "非法流转", "事件对（从状态→到状态）不在该类型允许迁移表内", "标记流转非法，退回客服核查补录", "状态机违规"),
    ("E8", "时间倒序", "同一售后单后序事件时间早于前序事件", "标记时间倒序，核查系统时钟与补录", "时序异常"),
    ("E9", "序号缺号", "同一售后单事件序号不连续（存在缺号）", "标记序号缺号，核查事件流水完整性", "流水完整性异常"),
    ("E10", "SLA超时", "任一已完成环节实际时长超过该环节SLA上限，或进行中环节已超SLA", "标记SLA超时环节数，纳入时效复盘", "时效异常"),
]
# 默认事件偏移（自申请时间起的小时数）
OFF = {
    "受理": 3, "审核": 20, "待退货": 21, "退货在途": 30, "退货签收": 200,
    "质检完成": 220, "质检争议": 221, "退款执行": 240, "换货发货": 240,
    "已完成": 260, "已关闭-质检争议": 222, "已关闭-审核驳回": 22,
    "已关闭-客户撤销": 50, "待寄修": 21, "寄修在途": 30, "维修签收": 138,
    "维修完成": 280,
}
OFF_EX_DONE = dict(OFF); OFF_EX_DONE["已完成"] = 308   # 换货送达68h≤72h
OFF_RP_DONE = dict(OFF); OFF_RP_DONE["已完成"] = 340
SRC_OF = {"受理": "客户", "审核": "售后客服", "待退货": "售后系统", "退货在途": "客户",
          "退货签收": "仓库", "质检完成": "质检仓", "质检争议": "售后客服",
          "退款执行": "财务", "换货发货": "仓库", "已完成": "售后系统",
          "已关闭-质检争议": "售后系统", "已关闭-审核驳回": "售后系统",
          "已关闭-客户撤销": "客户", "已关闭-超时未退货": "售后系统",
          "已关闭-超时未寄修": "售后系统", "待寄修": "售后系统", "寄修在途": "客户",
          "维修签收": "维修中心", "维修完成": "维修中心"}
NOTE_OF = {"受理": "客户提交售后申请", "审核": "售后审核完成", "待退货": "审核通过待客户寄回",
           "退货在途": "客户已寄出商品", "退货签收": "退货商品仓库签收",
           "质检完成": "质检完成", "质检争议": "质检争议挂起仲裁", "退款执行": "退款已发起",
           "换货发货": "换货商品已发出", "已完成": "售后完成", "已关闭-质检争议": "仲裁拒绝工单关闭",
           "已关闭-审核驳回": "审核驳回工单关闭", "已关闭-客户撤销": "客户撤销工单关闭",
           "已关闭-超时未退货": "超时未退货自动关闭", "已关闭-超时未寄修": "超时未寄修自动关闭",
           "待寄修": "审核通过待客户寄修", "寄修在途": "客户已寄出维修商品",
           "维修签收": "维修中心签收商品", "维修完成": "维修完成"}
REASON = {"退货退款": ["质量问题", "尺码不合", "拍错商品", "包装破损", "色差"],
          "换货": ["尺码不合", "颜色偏差", "型号拍错", "赠品缺失"],
          "维修": ["按键失灵", "充电故障", "泵体异响", "屏幕显示异常", "加热不均"]}
CHANNELS = ["天猫旗舰店", "抖音小店", "京东自营", "小程序商城"]
PRODUCTS = [
    ("SKU-DM-101", "棉朵日用纸尿裤NB码", 189.00), ("SKU-DM-102", "棉朵夜用纸尿裤M码", 219.00),
    ("SKU-DM-103", "棉朵纸尿裤裤型L码", 259.00), ("SKU-DM-201", "棉朵婴儿米粉225g", 69.00),
    ("SKU-DM-202", "棉朵果泥吸吸袋", 39.00), ("SKU-DM-301", "棉朵宽口径玻璃奶瓶", 129.00),
    ("SKU-DM-302", "棉朵恒温调奶器", 399.00), ("SKU-DM-401", "棉朵婴儿纯棉湿巾80抽", 59.00),
    ("SKU-DM-402", "棉朵口水巾3层绣花", 29.00), ("SKU-DM-501", "棉朵婴儿防摔学步帽", 89.00),
    ("SKU-DM-502", "棉朵六层纱布浴巾", 159.00), ("SKU-DM-503", "棉朵恒温水壶", 499.00),
]

# ============================================================
# 二、42张售后单：路径脚本 + 时点 + 金额
# last_age_h = 最后事件距基准时点的小时数（反推申请时间）
# ============================================================
def O(oid, typ, so, sku, pname, amt, reason, path, last_age, res=None, off=None,
      sys_state=None, refund=None, fee="0.00", channel=None, note="", gap_after=None,
      timerev=None):
    amt_d = money(amt)
    ref_d = money(refund) if refund is not None else (amt_d if typ == "退货退款" else D("0"))
    return dict(id=oid, typ=typ, so=so, sku=sku, pname=pname, amt=amt_d,
                reason=reason, path=list(path), last_age=last_age, res=res or {},
                off=off or {}, sys=sys_state, refund=ref_d, fee=money(fee),
                channel=channel or CHANNELS[0], note=note, gap_after=gap_after,
                timerev=timerev or {})

SPECS = [
    # ---- 退货退款 20 ----
    O("AS-2401","退货退款","SO-3301","SKU-DM-101","棉朵日用纸尿裤NB码","189.00","质量问题",RR_FULL if False else PATHS["退货退款"],72,res={"审核":"通过","质检完成":"合格"},channel="天猫旗舰店"),
    O("AS-2402","退货退款","SO-3302","SKU-DM-201","棉朵婴儿米粉225g","69.00","拍错商品",PATHS["退货退款"],96,res={"审核":"通过","质检完成":"合格"},channel="抖音小店"),
    O("AS-2403","退货退款","SO-3357","SKU-DM-301","棉朵宽口径玻璃奶瓶","129.00","包装破损",PATHS["退货退款"],120,res={"审核":"通过","质检完成":"合格"},refund="90.30",channel="京东自营",note="协商部分退款"),
    O("AS-2404","退货退款","SO-3304","SKU-DM-401","棉朵婴儿纯棉湿巾80抽","59.00","色差",PATHS["退货退款"],150,res={"审核":"通过","质检完成":"合格"},refund="41.30",channel="小程序商城",note="轻微色差协商部分退款"),
    O("AS-2405","退货退款","SO-3305","SKU-DM-302","棉朵恒温调奶器","399.00","质量问题",PATHS["退货退款"],180,res={"审核":"通过","质检完成":"合格"},refund="499.00",channel="天猫旗舰店",note="退款金额登记异常待核"),
    O("AS-2406","退货退款","SO-3306","SKU-DM-102","棉朵夜用纸尿裤M码","219.00","尺码不合",["受理","审核","已关闭-审核驳回"],200,res={"审核":"驳回"},channel="抖音小店",note="超出退货时效驳回"),
    O("AS-2407","退货退款","SO-3307","SKU-DM-202","棉朵果泥吸吸袋","39.00","不喜欢",["受理","审核","已关闭-审核驳回"],260,res={"审核":"驳回"},channel="京东自营",note="商品已使用痕迹明显驳回"),
    O("AS-2408","退货退款","SO-3308","SKU-DM-103","棉朵纸尿裤裤型L码","259.00","拍错商品",["受理","审核","待退货","已关闭-客户撤销"],220,res={"审核":"通过"},channel="天猫旗舰店",note="客户撤销"),
    O("AS-2409","退货退款","SO-3309","SKU-DM-501","棉朵婴儿防摔学步帽","89.00","质量问题",["受理","审核","待退货","退货在途"],400,res={"审核":"通过"},channel="抖音小店",sys_state="退货在途",note="退货超时未签收"),
    O("AS-2410","退货退款","SO-3310","SKU-DM-502","棉朵六层纱布浴巾","159.00","包装破损",["受理","审核","待退货","退货在途"],430,res={"审核":"通过"},channel="京东自营",sys_state="退货在途",note="退货超时未签收"),
    O("AS-2411","退货退款","SO-3311","SKU-DM-503","棉朵恒温水壶","499.00","质量问题",["受理","审核","待退货","退货在途"],460,res={"审核":"通过"},channel="天猫旗舰店",sys_state="退货在途",note="退货超时未签收"),
    O("AS-2412","退货退款","SO-3312","SKU-DM-201","棉朵婴儿米粉225g","69.00","色差",["受理","审核","待退货","退货在途"],490,res={"审核":"通过"},channel="小程序商城",sys_state="退货在途",note="退货超时未签收"),
    O("AS-2413","退货退款","SO-3313","SKU-DM-302","棉朵恒温调奶器","399.00","质量问题",["受理","审核","待退货","退货在途","退货签收","质检完成","质检争议"],250,res={"审核":"通过","质检完成":"不合格"},sys_state="质检完成",channel="天猫旗舰店",note="质检争议仲裁中"),
    O("AS-2414","退货退款","SO-3314","SKU-DM-103","棉朵纸尿裤裤型L码","259.00","质量问题",["受理","审核","待退货","退货在途","退货签收","质检完成","质检争议","退款执行","已完成"],120,res={"审核":"通过","质检完成":"不合格"},channel="抖音小店",note="质检争议仲裁支持退款",gap_after="质检完成"),
    O("AS-2415","退货退款","SO-3315","SKU-DM-401","棉朵婴儿纯棉湿巾80抽","59.00","包装破损",["受理","审核","待退货","退货在途","退货签收","质检完成","质检争议","已关闭-质检争议"],300,res={"审核":"通过","质检完成":"不合格"},channel="京东自营",sys_state="质检争议",note="仲裁拒绝退款"),
    O("AS-2416","退货退款","SO-3357","SKU-DM-102","棉朵夜用纸尿裤M码","219.00","质量问题",PATHS["退货退款"][:5],120,res={"审核":"通过"},channel="天猫旗舰店",note="质检中",sys_state="退货签收"),
    O("AS-2417","退货退款","SO-3317","SKU-DM-202","棉朵果泥吸吸袋","39.00","拍错商品",PATHS["退货退款"][:7],96,res={"审核":"通过","质检完成":"合格"},refund="31.20",channel="小程序商城",note="部分退款执行中",sys_state="质检完成"),
    O("AS-2418","退货退款","SO-3318","SKU-DM-501","棉朵婴儿防摔学步帽","89.00","尺码不合",PATHS["退货退款"][:4],260,res={"审核":"通过"},channel="抖音小店",note="退货物流进行中",sys_state="退货在途"),
    O("AS-2419","退货退款","SO-3319","SKU-DM-402","棉朵口水巾3层绣花","29.00","色差",["受理","审核","待退货","退货在途","质检完成","退款执行","已完成"],140,res={"审核":"通过","质检完成":"合格"},channel="京东自营",note="退货签收环节缺失待核",off={"退货签收":None}),
    O("AS-2420","退货退款","SO-3320","SKU-DM-502","棉朵六层纱布浴巾","159.00","质量问题",PATHS["退货退款"],110,res={"审核":"通过","质检完成":"合格"},channel="天猫旗舰店",timerev={"质检完成":-30}),
    # ---- 换货 12 ----
    O("AS-2421","换货","SO-3412","SKU-DM-103","棉朵纸尿裤裤型L码","259.00","尺码不合",PATHS["换货"],84,res={"审核":"通过","质检完成":"合格"},channel="天猫旗舰店",off=OFF_EX_DONE),
    O("AS-2422","换货","SO-3322","SKU-DM-201","棉朵婴儿米粉225g","69.00","型号拍错",PATHS["换货"],132,res={"审核":"通过","质检完成":"合格"},channel="抖音小店",off=OFF_EX_DONE),
    O("AS-2423","换货","SO-3323","SKU-DM-301","棉朵宽口径玻璃奶瓶","129.00","颜色偏差",PATHS["换货"],168,res={"审核":"通过","质检完成":"合格"},channel="京东自营",off=OFF_EX_DONE),
    O("AS-2424","换货","SO-3324","SKU-DM-401","棉朵婴儿纯棉湿巾80抽","59.00","赠品缺失",PATHS["换货"],204,res={"审核":"通过","质检完成":"合格"},channel="小程序商城",off=OFF_EX_DONE),
    O("AS-2425","换货","SO-3325","SKU-DM-102","棉朵夜用纸尿裤M码","219.00","尺码不合",["受理","审核","已关闭-审核驳回"],240,res={"审核":"驳回"},channel="天猫旗舰店",note="超换货时效驳回"),
    O("AS-2426","换货","SO-3326","SKU-DM-202","棉朵果泥吸吸袋","39.00","色差",["受理","审核","待退货","已关闭-客户撤销"],190,res={"审核":"通过"},channel="抖音小店",note="客户撤销"),
    O("AS-2427","换货","SO-3327","SKU-DM-502","棉朵六层纱布浴巾","159.00","包装破损",["受理","审核","待退货","退货在途"],410,res={"审核":"通过"},channel="京东自营",sys_state="退货在途",note="退货超时未签收"),
    O("AS-2428","换货","SO-3328","SKU-DM-503","棉朵恒温水壶","499.00","型号拍错",["受理","审核","待退货","退货在途"],450,res={"审核":"通过"},channel="天猫旗舰店",sys_state="退货在途",note="退货超时未签收"),
    O("AS-2429","换货","SO-3329","SKU-DM-302","棉朵恒温调奶器","399.00","颜色偏差",["受理","审核","待退货","退货在途","退货签收","质检完成","质检争议"],230,res={"审核":"通过","质检完成":"不合格"},sys_state="质检完成",channel="抖音小店",note="质检争议仲裁中"),
    O("AS-2430","换货","SO-3330","SKU-DM-103","棉朵纸尿裤裤型L码","259.00","尺码不合",["受理","审核","待退货","退货在途","退货签收","质检完成","质检争议","换货发货","已完成"],140,res={"审核":"通过","质检完成":"不合格"},channel="京东自营",note="质检争议仲裁支持换货",off=OFF_EX_DONE),
    O("AS-2431","换货","SO-3331","SKU-DM-401","棉朵婴儿纯棉湿巾80抽","59.00","色差",PATHS["换货"][:5],150,res={"审核":"通过"},channel="小程序商城",note="质检中",off=OFF_EX_DONE,sys_state="退货签收"),
    O("AS-2432","换货","SO-3332","SKU-DM-202","棉朵果泥吸吸袋","39.00","赠品缺失",PATHS["换货"][:6],72,res={"审核":"通过","质检完成":"合格"},channel="天猫旗舰店",note="待换货发货",off=OFF_EX_DONE,sys_state="质检完成"),
    # ---- 维修 10 ----
    O("AS-2433","维修","SO-3412","SKU-DM-302","棉朵恒温调奶器","399.00","按键失灵",PATHS["维修"],60,res={"审核":"通过"},channel="天猫旗舰店",off=OFF_RP_DONE),
    O("AS-2434","维修","SO-3334","SKU-DM-503","棉朵恒温水壶","499.00","加热不均",PATHS["维修"],96,res={"审核":"通过"},channel="京东自营",off=OFF_RP_DONE,fee="120.00"),
    O("AS-2435","维修","SO-3335","SKU-DM-302","棉朵恒温调奶器","399.00","充电故障",PATHS["维修"],144,res={"审核":"通过"},channel="抖音小店",off=OFF_RP_DONE),
    O("AS-2436","维修","SO-3336","SKU-DM-503","棉朵恒温水壶","499.00","泵体异响",PATHS["维修"],192,res={"审核":"通过"},channel="天猫旗舰店",off=OFF_RP_DONE,fee="80.00"),
    O("AS-2437","维修","SO-3337","SKU-DM-302","棉朵恒温调奶器","399.00","屏幕显示异常",["受理","审核","已关闭-审核驳回"],230,res={"审核":"驳回"},channel="小程序商城",note="超维修受理时效驳回"),
    O("AS-2438","维修","SO-3338","SKU-DM-503","棉朵恒温水壶","499.00","按键失灵",["受理","审核","待寄修","已关闭-客户撤销"],170,res={"审核":"通过"},channel="京东自营",note="客户撤销"),
    O("AS-2439","维修","SO-3339","SKU-DM-302","棉朵恒温调奶器","399.00","充电故障",["受理","审核","待寄修","寄修在途"],300,res={"审核":"通过"},channel="天猫旗舰店",sys_state="寄修在途",note="寄修超时未签收"),
    O("AS-2440","维修","SO-3340","SKU-DM-503","棉朵恒温水壶","499.00","加热不均",PATHS["维修"][:4],150,res={"审核":"通过"},channel="抖音小店",note="寄修物流进行中",sys_state="寄修在途"),
    O("AS-2441","维修","SO-3341","SKU-DM-302","棉朵恒温调奶器","399.00","泵体异响",PATHS["维修"][:5],200,res={"审核":"通过"},channel="小程序商城",note="维修中",sys_state="维修签收"),
    O("AS-2442","维修","SO-3342","SKU-DM-503","棉朵恒温水壶","499.00","屏幕显示异常",["受理","审核","维修完成","已完成"],80,res={"审核":"通过"},channel="京东自营",note="寄修环节缺失待核",off=OFF_RP_DONE),
]
# RR_FULL 在 SPECS 首行用占位引用，定义真实路径常量
RR_FULL = PATHS["退货退款"]

# ============================================================
# 三、事件流水生成 + Python 侧事实（与交付物公式逐格同口径）
# ============================================================
def build_events():
    orders, events = [], []
    eid = 0
    for spec in SPECS:
        last_state = spec["path"][-1]
        last_off = effective_off(spec, last_state)
        apply_t = AS_OF - timedelta(hours=last_off + spec["last_age"])
        o = dict(spec)
        o["apply"] = apply_t
        evs = []
        seq = 1
        prev_to = "申请"
        for st in spec["path"]:
            h = effective_off(spec, st)
            t = apply_t + timedelta(hours=h)
            for tgt, delta in spec["timerev"].items():
                if tgt == st:
                    t += timedelta(hours=delta)
            frm = prev_to
            # 显式非法迁移注入：spec['bad_pair'] = {state_index:(frm,to)}
            eid += 1
            rev = spec["res"].get(st) if st == "审核" else ""
            qc = spec["res"].get(st) if st == "质检完成" else ""
            evs.append(dict(id=f"EV-{eid:04d}", oid=spec["id"], seq=seq, frm=frm,
                            to=st, time=t, typ=spec["typ"], rev=rev, qc=qc,
                            src=SRC_OF.get(st, "售后系统"), note=NOTE_OF.get(st, "")))
            prev_to = st
            seq += 2 if spec.get("gap_after") == st else 1
        o["events"] = evs
        o["last"] = evs[-1]["to"]
        o["sys"] = spec.get("sys") or o["last"]
        # 里程碑：状态→最早事件时间
        ms = {}
        for e in evs:
            ms.setdefault(e["to"], e["time"])
        o["ms"] = ms
        orders.append(o)
        events.extend(evs)
    events.sort(key=lambda e: e["id"])
    return orders, events

def effective_off(spec, st):
    return spec["off"].get(st, OFF.get(st))

def last_state_of(o):
    return o["events"][-1]["to"]

def illegal_pairs(o):
    bad = []
    for e in o["events"]:
        if (e["typ"], e["frm"], e["to"]) not in TRANSITION_SET:
            bad.append(e["id"])
    return bad

def rev_count(o):
    evs = o["events"]
    n = 0
    for i, e in enumerate(evs):
        if any(evs[j]["time"] > e["time"] for j in range(i)):
            n += 1
    return n

def seq_gap(o):
    return max(e["seq"] for e in o["events"]) - len(o["events"])

def updated_status(o):
    last = o["last"]
    if last in TERMINAL:
        return last
    appr = o["ms"].get("审核")
    if o["typ"] in ("退货退款", "换货"):
        reached = any(e["to"] in ("待退货", "退货在途") for e in o["events"])
        nosign = not any(e["to"] == "退货签收" for e in o["events"])
        if reached and nosign and appr and hours(AS_OF - appr) > 312:
            return "已关闭-超时未退货"
    else:
        reached = any(e["to"] in ("待寄修", "寄修在途") for e in o["events"])
        nosign = not any(e["to"] == "维修签收" for e in o["events"])
        if reached and nosign and appr and hours(AS_OF - appr) > 192:
            return "已关闭-超时未寄修"
    return last

def stage_eval(o, sname, sref, eref, limit):
    s = o["apply"] if sref == "apply" else o["ms"].get(sref)
    e = o["ms"].get(eref)
    last = o["last"]
    dur = None
    if s and e:
        dur = hours(e - s)
        if dur < 0:
            return "数据异常", dur, 0.0
        if dur <= limit:
            return "达标", dur, 0.0
        return "超时", dur, dur - limit
    if e and not s:
        return "数据异常", None, 0.0
    if s and not e:
        if last in TERMINAL:
            return "不适用", None, 0.0
        el = hours(AS_OF - s)
        if el <= limit:
            return "进行中", None, 0.0
        return "进行中-超时", None, el - limit
    return ("不适用" if last in TERMINAL else "未到达"), None, 0.0

def terminal_class(upd):
    return TERMINAL_CLASS.get(upd, "进行中")

def has_refund_exec(o):
    return any(e["to"] == "退款执行" for e in o["events"])

CLOSED_NO_REFUND = {"已关闭-审核驳回", "已关闭-超时未退货", "已关闭-客户撤销", "已关闭-质检争议"}
def refund_outstanding(o, upd):
    if o["typ"] != "退货退款" or o["refund"] <= 0:
        return D("0")
    if has_refund_exec(o):
        return D("0")
    if upd in CLOSED_NO_REFUND:
        return D("0")
    return o["refund"]

def refund_executed_amt(o):
    if o["typ"] == "退货退款" and has_refund_exec(o):
        return o["refund"]
    return D("0")

def refund_closed_amt(o, upd):
    if o["typ"] == "退货退款" and upd in CLOSED_NO_REFUND and not has_refund_exec(o):
        return o["refund"]
    return D("0")

def build_truth():
    orders, events = build_events()
    for o in orders:
        o["upd"] = updated_status(o)
        o["tclass"] = terminal_class(o["upd"])
        o["upd_needed"] = "是" if o["sys"] != o["upd"] else "否"
        stages = []
        for (sn, sref, eref, lim) in STAGES[o["typ"]]:
            st, dur, over = stage_eval(o, sn, sref, eref, lim)
            stages.append(dict(name=sn, sref=sref, eref=eref, lim=lim, status=st, dur=dur, over=over))
        o["stages"] = stages
        o["sla_over"] = sum(1 for s in stages if s["status"] in ("超时", "进行中-超时", "数据异常"))
        o["sla_wip"] = sum(1 for s in stages if s["status"] in ("进行中", "进行中-超时", "未到达"))
        o["illegal"] = illegal_pairs(o)
        o["rev"] = rev_count(o)
        o["gap"] = seq_gap(o)
        o["partial"] = "是" if (o["typ"] == "退货退款" and 0 < o["refund"] < o["amt"]) else "否"
        o["inverted"] = "是" if (o["typ"] == "退货退款" and o["refund"] > o["amt"]) else "否"
        o["dispute"] = "是" if o["upd"] == "质检争议" else "否"
        o["outst"] = refund_outstanding(o, o["upd"])
        o["exec_amt"] = refund_executed_amt(o)
        o["closed_amt"] = refund_closed_amt(o, o["upd"])
    # 重复申请
    so_cnt = Counter(o["so"] for o in orders)
    for o in orders:
        o["dup"] = "是" if so_cnt[o["so"]] > 1 else "否"
    return orders, events

# ============================================================
# 四、完整性断言（生成前自检）
# ============================================================
orders, events = build_truth()
assert len(orders) == 42, len(orders)
assert Counter(o["typ"] for o in orders) == {"退货退款": 20, "换货": 12, "维修": 10}
# 每单事件按序、首事件为受理
for o in orders:
    evs = o["events"]
    assert evs[0]["to"] == "受理" and evs[0]["frm"] == "申请", o["id"]
    for i in range(1, len(evs)):
        assert evs[i]["frm"] == evs[i-1]["to"], (o["id"], i)
        assert evs[i]["time"] >= o["apply"], o["id"]
    assert evs[-1]["time"] < AS_OF, (o["id"], evs[-1]["time"])
# 非法迁移单号集合（注入点核对）
ILLEGAL_ORDERS = {o["id"] for o in orders if o["illegal"]}
assert ILLEGAL_ORDERS == {"AS-2419", "AS-2442"}, ILLEGAL_ORDERS
REV_ORDERS = {o["id"] for o in orders if o["rev"] > 0}
assert REV_ORDERS == {"AS-2420"}, REV_ORDERS
GAP_ORDERS = {o["id"] for o in orders if o["gap"] > 0}
assert GAP_ORDERS == {"AS-2414"}, GAP_ORDERS
# 自动关闭边界：触发单 elapsed>360h，未触发在途单 elapsed<290h
for o in orders:
    if o["upd"] == "已关闭-超时未退货":
        appr = o["ms"]["审核"]
        assert hours(AS_OF - appr) > 360, (o["id"], hours(AS_OF - appr))
    if o["upd"] == "已关闭-超时未寄修":
        appr = o["ms"]["审核"]
        assert hours(AS_OF - appr) > 220, (o["id"], hours(AS_OF - appr))
# SLA 阈值边界：无阶段时长落在上限±1h 内
for o in orders:
    for s in o["stages"]:
        if s["dur"] is not None and s["status"] in ("达标", "超时"):
            assert abs(s["dur"] - s["lim"]) > 0.5, (o["id"], s["name"], s["dur"])
        if s["status"] == "进行中-超时":
            pass
# 金额桥接：RR退款登记合计 = 已执行 + 敞口 + 关闭核定
rr_ref = sum(o["refund"] for o in orders if o["typ"] == "退货退款")
rr_exec = sum(o["exec_amt"] for o in orders)
rr_out = sum(o["outst"] for o in orders)
rr_cls = sum(o["closed_amt"] for o in orders)
assert rr_ref == rr_exec + rr_out + rr_cls, (rr_ref, rr_exec, rr_out, rr_cls)
# 部分退款/倒挂/重复 单号
assert {o["id"] for o in orders if o["partial"] == "是"} == {"AS-2403", "AS-2404", "AS-2417"}
assert {o["id"] for o in orders if o["inverted"] == "是"} == {"AS-2405"}
assert {o["id"] for o in orders if o["dup"] == "是"} == {"AS-2403", "AS-2416", "AS-2421", "AS-2433"}
assert {o["id"] for o in orders if o["dispute"] == "是"} == {"AS-2413", "AS-2429"}
NEED_UPDATE = [o for o in orders if o["upd_needed"] == "是"]
print("需更新单数:", len(NEED_UPDATE), [o["id"] for o in NEED_UPDATE])
print("终态分布:", Counter(o["tclass"] for o in orders))
print("SLA状态分布:", Counter(s["status"] for o in orders for s in o["stages"]))
print("事件总数:", len(events))
print("RR退款登记/已执行/敞口/关闭核定:", rr_ref, rr_exec, rr_out, rr_cls)

# ============================================================
# 五、真实公式引擎（独立语义复算）
# ============================================================
CELL_REF = re.compile(r"(?:'([^']+)'!)?\$?([A-Z]{1,3})\$?(\d+)")
RANGE_REF = re.compile(r"(?:'([^']+)'!)?(\$?[A-Z]{1,3}\$?\d+):(\$?[A-Z]{1,3}\$?\d+)")
LIT_RE = re.compile(r'"(?:[^"]|"")*"')

def _flat_rows(m):
    out = []
    for row in m:
        out.extend(row if isinstance(row, list) else [row])
    return out

def _num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None

def criteria_match(value, crit):
    if isinstance(crit, str):
        m = re.match(r"^(<=|>=|<>|=|<|>)(.+)$", crit)
        if m:
            op, raw = m.group(1), m.group(2)
            cv = _num(raw)
            vv = _num(value)
            if cv is None or vv is None:
                return str(value) == raw if op == "=" else str(value) != raw
            return {"<": vv < cv, "<=": vv <= cv, ">": vv > cv, ">=": vv >= cv,
                    "=": vv == cv, "<>": vv != cv}[op]
        return value == crit
    cv = _num(crit)
    if cv is not None:
        vv = _num(value)
        return vv == cv if vv is not None else value == crit
    return value == crit

def _cellval(wb, cache, sheet, addr, cur):
    sheet = sheet or cur
    key = (sheet, addr.replace("$", ""))
    if key in cache:
        return cache[key]
    ws = wb[sheet]
    v = ws[key[1]].value
    if isinstance(v, str) and v.startswith("="):
        v = eval_excel_formula(v, wb, cache, ws.title)
    elif isinstance(v, datetime):
        v = float(to_excel(v))
    elif isinstance(v, Decimal):
        v = float(v)
    elif v is None:
        v = 0
    cache[key] = v
    return v

def _rng(wb, cache, sheet, ref, cur):
    sheet = sheet or cur
    ws = wb[sheet]
    m = re.match(r"(\$?[A-Z]{1,3}\$?\d+):(\$?[A-Z]{1,3}\$?\d+)", ref)
    a, b = m.group(1), m.group(2)
    def rc(x):
        mm = re.match(r"\$?([A-Z]+)\$?(\d+)", x)
        return mm.group(1), int(mm.group(2))
    from openpyxl.utils import column_index_from_string, get_column_letter
    cA, rA = rc(a); cB, rB = rc(b)
    ci1, ci2 = sorted([column_index_from_string(cA), column_index_from_string(cB)])
    rr = sorted([rA, rB])
    return [[_cellval(wb, cache, ws.title, f"{get_column_letter(cc)}{r}", cur)
             for cc in range(ci1, ci2 + 1)] for r in range(rr[0], rr[1] + 1)]

def eval_excel_formula(formula, wb, cache, cur_sheet=""):
    expr = formula[1:] if formula.startswith("=") else formula
    expr = expr.replace("_xlfn.", "")
    expr = expr.replace("STDEV.S", "STDEV_S").replace("STDEV.P", "STDEV_P")
    lits = []
    def hold(m):
        lits.append(m.group(0))
        return f"__L_{len(lits)-1}__"
    expr = LIT_RE.sub(hold, expr)
    expr = expr.replace("<>", "!=")
    expr = re.sub(r"(?<![<>=!])=(?!=)", "==", expr)
    ranges = []
    def rhold(m):
        ranges.append((m.group(1) or "", m.group(2) + ":" + m.group(3)))
        return f"__R_{len(ranges)-1}__"
    expr = RANGE_REF.sub(rhold, expr)
    def cref(m):
        return f"CELL({m.group(1) or ''!r},'{m.group(2)}{m.group(3)}')"
    expr = CELL_REF.sub(cref, expr)
    env = {
        "__builtins__": {},
        "CELL": lambda s, a: _cellval(wb, cache, s.strip("'") if s.startswith("'") else s, a, cur_sheet),
        "IF": lambda c, y, n: y if c else n,
        "AND": lambda *a: all(x for x in a),
        "OR": lambda *a: any(x for x in a),
        "NOT": lambda x: not x,
        "TRUE": True, "FALSE": False,
        "SUM": lambda *a: sum(v for v in _flat_all(a) if _isnum(v)),
        "COUNTA": lambda *a: sum(1 for v in _flat_all(a) if v not in (None, "")),
        "COUNT": lambda *a: sum(1 for v in _flat_all(a) if _isnum(v)),
        "COUNTIF": lambda r, c: sum(1 for v in _flat_all((r,)) if criteria_match(v, c)),
        "COUNTIFS": lambda *a: _countifs(a),
        "SUMIF": lambda r, c, s=None: _sumif(r, c, s),
        "SUMIFS": lambda *a: _sumifs(a),
        "MINIFS": lambda *a: _minmaxifs(a, True),
        "MAXIFS": lambda *a: _minmaxifs(a, False),
        "AVERAGE": lambda *a: (sum(v for v in _flat_all(a) if _isnum(v)) / max(1, sum(1 for v in _flat_all(a) if _isnum(v)))) if any(_isnum(v) for v in _flat_all(a)) else 0,
        "MIN": lambda *a: min((v for v in _flat_all(a) if _isnum(v)), default=0),
        "MAX": lambda *a: max((v for v in _flat_all(a) if _isnum(v)), default=0),
        "ABS": lambda x: abs(x),
        "ROUND": lambda x, n=0: round(float(x), int(n)),
        "STDEV_S": lambda *a: _stdev(_flat_all(a), False),
        "STDEV_P": lambda *a: _stdev(_flat_all(a), True),
        "VLOOKUP": lambda k, r, c, x=True: _vlookup(k, r, int(c)),
        "LEFT": lambda s, n: str(s)[:int(n)],
        "RIGHT": lambda s, n: str(s)[-int(n):] if int(n) else "",
        "LEN": lambda s: len(str(s)),
        "TRIM": lambda s: str(s).strip(),
        "IFERROR": lambda v, f: v,
    }
    for i, lit in enumerate(lits):
        env[f"__L_{i}__"] = lit[1:-1].replace('""', '"')
    for i, (sh, rf) in enumerate(ranges):
        env[f"__R_{i}__"] = _rng(wb, cache, sh, rf, cur_sheet)
    return eval(expr, {"__builtins__": {}}, env)

def _isnum(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)

def _flat_all(a):
    out = []
    for x in a:
        if isinstance(x, list):
            for row in x:
                if isinstance(row, list):
                    out.extend(row)
                else:
                    out.append(row)
        else:
            out.append(x)
    return out

def _stdev(vals, population=False):
    vals = [float(v) for v in vals if _isnum(v)]
    if len(vals) < 2:
        return 0.0
    m = sum(vals) / len(vals)
    d = len(vals) if population else len(vals) - 1
    return (sum((v - m) ** 2 for v in vals) / d) ** 0.5

def _critcols(a):
    # COUNTIFS/SUMIFS/MINIFS 参数：矩阵,判据,矩阵,判据...
    cols = []
    for i in range(0, len(a) - 1, 2):
        cols.append((_flat_all((a[i],)), a[i + 1]))
    return cols

def _countifs(a):
    cols = _critcols(a)
    if not cols:
        return 0
    n = len(cols[0][0])
    cnt = 0
    for i in range(n):
        if all(i < len(c[0]) and criteria_match(c[0][i], c[1]) for c in cols):
            cnt += 1
    return cnt

def _sumifs(a):
    total_range, cols = a[0], _critcols(a[1:])
    vals = _flat_all((total_range,))
    n = len(vals)
    s = 0
    for i in range(n):
        if all(i < len(c[0]) and criteria_match(c[0][i], c[1]) for c in cols):
            s += float(vals[i]) if isinstance(vals[i], (int, float)) else 0
    return s

def _sumif(r, c, s=None):
    rv, cv = _flat_all((r,)), None
    sv = _flat_all((s,)) if s is not None else rv
    return sum(float(sv[i]) for i, v in enumerate(rv)
               if criteria_match(v, c) and i < len(sv)
               and isinstance(sv[i], (int, float)))

def _minmaxifs(a, minimum):
    target, cols = _flat_all((a[0],)), _critcols(a[1:])
    vals = []
    for i in range(len(target)):
        if all(i < len(c[0]) and criteria_match(c[0][i], c[1]) for c in cols):
            v = target[i]
            if isinstance(v, (int, float)) and not isinstance(v, bool):
                vals.append(float(v))
    if not vals:
        return 0
    return min(vals) if minimum else max(vals)

def _vlookup(k, r, c):
    for row in r:
        if row and row[0] == k:
            return row[c - 1] if c - 1 < len(row) else 0
    raise ValueError(f"VLOOKUP miss {k}")

# ============================================================
# 六、工作簿写入辅助
# ============================================================
FORMULA_CACHE = {}

def put(ws, row, col, val, fmt=None):
    c = ws.cell(row=row, column=col, value=val[0] if isinstance(val, tuple) else val)
    if isinstance(val, tuple):
        FORMULA_CACHE[(ws.title, c.coordinate)] = val[1]
    if fmt:
        c.number_format = fmt
    return c

def sheet_table(ws, headers, rows, fmts=None, start=4):
    for j, h in enumerate(headers, 1):
        ws.cell(row=3, column=j, value=h)
    for i, r in enumerate(rows):
        for j, v in enumerate(r, 1):
            fmt = fmts[j - 1] if fmts else None
            put(ws, start + i, j, v, fmt)

def save_with_cache(path, wb, expected):
    for (sheet, coord), val in expected.items():
        ws = wb[sheet]
        c = ws[coord]
        if not (isinstance(c.value, str) and c.value.startswith("=")):
            continue
        ev = val
        if isinstance(ev, str):
            c.data_type = "s"
            # t="str" 由 data_type 表达
        else:
            try:
                ev = float(fnum(ev))
            except Exception:
                ev = str(ev)
        # 写入缓存 <v>
        from openpyxl.worksheet.formula import ArrayFormula
        c.value = c.value  # noop
    # openpyxl 不支持写公式缓存，用 XML 注入
    _inject_formula_cache(path, expected)

def _inject_formula_cache(path, expected):
    import re as _re
    ns = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    # 解析每个 sheet 的单元格公式，注入 <v>
    wbxml = files["xl/workbook.xml"].decode("utf-8")
    rels = files["xl/_rels/workbook.xml.rels"].decode("utf-8")
    relmap = {}
    for tag in _re.findall(r"<Relationship\b[^>]*/>", rels):
        mi = _re.search(r'Id="([^"]+)"', tag)
        mt = _re.search(r'Target="([^"]+)"', tag)
        if mi and mt:
            relmap[mi.group(1)] = mt.group(1)
    sheets = _re.findall(r'<sheet[^>]*name="([^"]+)"[^>]*r:id="([^"]+)"', wbxml)
    for name, rid in sheets:
        target = relmap[rid]
        t = target.lstrip("/")
        spath = t if t.startswith("xl/") else ("xl/" + t if "/" not in t.split("/")[0] or t.startswith("worksheets/") or t.startswith("theme/") else t)
        if not spath.endswith(".xml"):
            continue
        xml = files[spath].decode("utf-8")
        # 找到所有 <c r="X" ...><f>...</f></c>，注入 <v>
        def repl(m):
            cellxml = m.group(0)
            coord = m.group(1)
            if (name, coord) in expected:
                val = expected[(name, coord)]
                # 移除 openpyxl 预置的空 <v/>，避免双<v>
                cellxml = _re.sub(r'<v\s*/>|<v></v>|<v>\s*</v>', '', cellxml)
                if isinstance(val, str):
                    vv = _re.sub(r"&", "&amp;", _re.sub(r"<", "&lt;", val))
                    vv = _re.sub(r'"', "&quot;", vv)
                    ins = f'<v>{vv}</v>'
                    if 't="str"' not in cellxml.split(">")[0]:
                        cellxml = cellxml.replace("<c ", '<c t="str" ', 1)
                else:
                    try:
                        fv = float(fnum(val))
                    except Exception:
                        fv = 0.0
                    ins = f"<v>{fv:.12g}</v>"
                return cellxml.replace("</f>", "</f>" + ins, 1)
            return cellxml
        xml2 = _re.sub(r'<c r="([A-Z]+\d+)"[^>]*>(?:(?!</c>).)*?<f[ >].*?</c>', repl, xml, flags=_re.S)
        files[spath] = xml2.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, b in files.items():
            z.writestr(n, b)

print("evaluator ok")

# ============================================================
# 七、附件 01-05（原始输入，不含结果数字）
# ============================================================
THIN = Border(*[Side(style="thin", color="BFBFBF")] * 4)
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
SEC_FONT = Font(bold=True, size=11)

def new_wb():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb

def title_block(ws, title, note=""):
    ws.cell(row=1, column=1, value=title).font = Font(bold=True, size=14)
    if note:
        ws.cell(row=2, column=1, value=note).font = Font(size=9, color="808080")

def put_rows(ws, headers, rows, start=4, fmts=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=3, column=j, value=h)
        c.font = HDR_FONT; c.fill = HDR_FILL; c.border = THIN
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for i, r in enumerate(rows):
        for j, v in enumerate(r, 1):
            c = ws.cell(row=start + i, column=j, value=v)
            c.border = THIN
            c.alignment = Alignment(vertical="center", wrap_text=(isinstance(v, str) and len(v) > 12))
            if fmts and fmts[j - 1]:
                c.number_format = fmts[j - 1]
    return start + len(rows)

# ---------- 附件01 任务书与状态机规则 ----------
wb = new_wb()
ws = wb.create_sheet("任务书")
title_block(ws, f"{ENTITY} 常规售后状态更新任务书", f"报告基准时点：{AS_OF:%Y-%m-%d %H:%M}；对象：42张售后单（退货退款20/换货12/维修10）")
tasks = [
    ("任务名称", "更新售后处理状态：售后状态机核验、SLA时效核算、终态与异常边界判定、状态更新结果输出"),
    ("数据范围", "2026-10-19至2026-11-28受理的42张售后单及其状态流转事件流水"),
    ("交付物", "售后状态更新与SLA核验报告（逐单判定+SLA时效明细+异常与终态清单+勾稽）"),
    ("口径文件", "附件02售后单台账、附件03事件流水、附件04 SLA规则、附件05终态与异常边界矩阵"),
    ("状态机", "退货退款/换货：受理→审核→待退货→退货在途→退货签收→质检完成→退款执行/换货发货→已完成；维修：受理→审核→待寄修→寄修在途→维修签收→维修完成→已完成"),
    ("注意", "附件02系统当前状态为系统快照值，可能滞后于事件流水；以事件流水+规则重算应更新状态"),
]
put_rows(ws, ["项目", "内容"], tasks, start=4)
ws.column_dimensions["A"].width = 14; ws.column_dimensions["B"].width = 110
ws2 = wb.create_sheet("应走状态路径")
put_rows(ws2, ["售后类型", "应走状态路径", "终态集合"],
         [[t, PATH_TEXT[t], "、".join(sorted(TERMINAL))] for t in TYPES], start=4)
ws2.column_dimensions["B"].width = 90
ws3 = wb.create_sheet("允许迁移表")
put_rows(ws3, ["售后类型", "从状态", "到状态", "触发条件说明"],
         [list(t) for t in TRANSITIONS], start=4)
for col, w in zip("ABCD", (10, 16, 18, 60)):
    ws3.column_dimensions[col].width = w
wb.save(os.path.join(ATT, "附件01_售后任务书与状态机规则.xlsx"))

# ---------- 附件02 售后单主数据台账 ----------
wb = new_wb()
ws = wb.create_sheet("售后单台账")
rows = []
for o in orders:
    rows.append([o["id"], o["so"], o["typ"], o["sku"], o["pname"], float(o["amt"]),
                 float(o["refund"]), float(o["fee"]), o["reason"], o["channel"],
                 o["apply"], o["sys"], o["note"] or "—"])
end = put_rows(ws, ["售后单号", "关联订单号", "售后类型", "商品SKU", "商品名称", "商品金额(元)",
                    "登记退款金额(元)", "维修费(元)", "申请原因", "客户渠道", "申请时间",
                    "系统当前状态", "备注"], rows, start=4,
              fmts=[None, None, None, None, None, "#,##0.00", "#,##0.00", "#,##0.00",
                    None, None, "yyyy-mm-dd hh:mm", None, None])
ws.column_dimensions["E"].width = 26
for col, w in zip("ABCD", (11, 12, 10, 12)):
    ws.column_dimensions[col].width = w
ws2 = wb.create_sheet("类型与原因口径")
put_rows(ws2, ["售后类型", "适用商品", "常见申请原因"],
         [["退货退款", "纸尿裤/辅食/用品等实物商品", "、".join(REASON["退货退款"])],
          ["换货", "尺码/颜色/型号不符商品", "、".join(REASON["换货"])],
          ["维修", "调奶器/水壶等家电商品", "、".join(REASON["维修"])]], start=4)
ws2.column_dimensions["C"].width = 60
wb.save(os.path.join(ATT, "附件02_售后单主数据台账.xlsx"))

# ---------- 附件03 状态流转事件流水 ----------
wb = new_wb()
ws = wb.create_sheet("事件流水")
SO_OF = {o["id"]: o["so"] for o in orders}
erows = [[e["id"], e["oid"], SO_OF[e["oid"]],
          e["typ"], e["seq"], e["frm"], e["to"], e["time"], e["src"], e["rev"], e["qc"], e["note"]]
         for e in events]
put_rows(ws, ["事件ID", "售后单号", "关联订单号", "售后类型", "事件序号", "从状态", "到状态",
              "事件时间", "事件来源", "审核结果", "质检结果", "备注"], erows, start=4,
         fmts=[None, None, None, None, "0", None, None, "yyyy-mm-dd hh:mm", None, None, None, None])
ws.column_dimensions["L"].width = 30
for col, w in zip("ABCDEFGHIJK", (10, 11, 12, 10, 8, 14, 16, 18, 10, 8, 8, 10)):
    ws.column_dimensions[col].width = w
ws2 = wb.create_sheet("口径说明")
put_rows(ws2, ["说明项", "内容"], [
    ["事件序号", "同一售后单内从1开始递增；序号缺口表示流水缺失"],
    ["从/到状态", "到状态为该事件进入的状态；首事件从状态固定为“申请”"],
    ["审核结果", "仅“审核”事件填写：通过/驳回"],
    ["质检结果", "仅“质检完成”事件填写：合格/不合格"],
    ["事件时间", "精确到分钟，判定时效与时序均以此为准"],
], start=4)
wb.save(os.path.join(ATT, "附件03_状态流转事件流水.xlsx"))

# ---------- 附件04 SLA时效规则 ----------
wb = new_wb()
ws = wb.create_sheet("SLA时效规则")
srows = []
for t in TYPES:
    for (sn, sref, eref, lim) in STAGES[t]:
        srows.append([t, sn, sref, eref, lim,
                      "达标/超时/进行中/进行中-超时/未到达/不适用/数据异常"])
put_rows(ws, ["售后类型", "时效阶段", "起始里程碑", "结束里程碑", "SLA上限(小时)", "状态口径"],
         srows, start=4, fmts=[None, None, None, None, "0", None])
for col, w in zip("ABCDEF", (10, 14, 12, 12, 12, 50)):
    ws.column_dimensions[col].width = w
ws2 = wb.create_sheet("自动关闭规则")
put_rows(ws2, ["规则", "触发条件", "关闭状态", "说明"], [
    ["超时未退货", "退货退款/换货：审核通过后，退货签收超过退货物流SLA240h+宽限72h=312h仍未发生", "已关闭-超时未退货", "状态机自动流转，不予退款/换货"],
    ["超时未寄修", "维修：审核通过后，维修签收超过寄修物流SLA120h+宽限72h=192h仍未发生", "已关闭-超时未寄修", "状态机自动流转"],
    ["宽限说明", "各在途环节超SLA进入超时预警；仅退货物流/寄修物流两类设自动关闭阈值", "—", "其他环节超时仅标记不自动关闭"],
], start=4)
ws2.column_dimensions["B"].width = 80; ws2.column_dimensions["D"].width = 40
wb.save(os.path.join(ATT, "附件04_SLA时效规则与自动关闭规则.xlsx"))

# ---------- 附件05 终态与异常边界矩阵 ----------
wb = new_wb()
ws = wb.create_sheet("终态定义")
trows = [[s, TERMINAL_CLASS[s],
          {"已完成": "全流程节点完成", "已关闭-审核驳回": "审核环节驳回",
           "已关闭-超时未退货": "退货物流超时自动关闭", "已关闭-超时未寄修": "寄修物流超时自动关闭",
           "已关闭-客户撤销": "客户主动撤销", "已关闭-质检争议": "质检争议仲裁拒绝"}[s],
          {"已完成": "归档并回访", "已关闭-审核驳回": "通知客户驳回原因",
           "已关闭-超时未退货": "通知客户并按弃件处理", "已关闭-超时未寄修": "通知客户",
           "已关闭-客户撤销": "确认撤销并归档", "已关闭-质检争议": "通知仲裁结果"}[s]]
         for s in ["已完成", "已关闭-审核驳回", "已关闭-超时未退货", "已关闭-超时未寄修",
                   "已关闭-客户撤销", "已关闭-质检争议"]]
put_rows(ws, ["终态", "终态分类", "触发条件", "后续动作"], trows, start=4)
for col, w in zip("ABCD", (18, 14, 30, 26)):
    ws.column_dimensions[col].width = w
ws2 = wb.create_sheet("异常边界规则")
put_rows(ws2, ["规则编号", "异常名称", "判定条件", "处置建议", "类别"],
         [list(r) for r in EXC_RULES], start=4)
for col, w in zip("ABCDE", (8, 16, 60, 40, 14)):
    ws2.column_dimensions[col].width = w
ws3 = wb.create_sheet("统计闭合口径")
put_rows(ws3, ["口径项", "定义"], [
    ["售后单总数", "附件02台账售后单数量（42）"],
    ["事件总数", "附件03事件流水记录数"],
    ["终态分类", "正常完成/审核驳回关闭/超时未退货关闭/超时未寄修关闭/客户撤销关闭/质检争议关闭/进行中，合计=售后单总数"],
    ["需更新", "系统当前状态≠按规则重算应更新状态的售后单"],
    ["SLA时效明细", "每售后单×适用时效阶段一行，状态分布合计=明细行数"],
    ["退款口径", "退货退款登记退款金额=已执行退款+退款敞口+关闭核定退款"],
], start=4)
ws3.column_dimensions["B"].width = 80
wb.save(os.path.join(ATT, "附件05_终态与异常边界判定矩阵.xlsx"))

print("attachments done")

# ============================================================
# 八、交付物：售后状态更新与SLA核验报告.xlsx（真实公式+OOXML缓存）
# ============================================================
N_EVT = len(events)
EV0, EV1 = 146, 145 + N_EVT          # 事件快照数据行
OS0, OS1 = 101, 142                  # 售后单快照数据行
TR0, TR1 = 29, 77                    # 迁移表数据行
SL0, SL1 = 81, 97                    # SLA表数据行
PT0, PT1 = 23, 25                    # 路径表数据行
TM0, TM1 = 14, 19                    # 终态列表数据行
SLA_R0, SLA_R1 = 4, 3 + sum(len(STAGES[o["typ"]]) for o in orders)  # SLA明细数据行
ORD_R0 = 4                           # 状态流转核算/逐单判定数据行

def ser(dt_):
    return float(to_excel(dt_)) if dt_ else 0

wb = openpyxl.Workbook()
wb.remove(wb.active)

# ---------- Sheet 1 售后状态总览 ----------
ws = wb.create_sheet("售后状态总览")
title_block(ws, f"{ENTITY} 售后状态更新与SLA核验报告", f"报告基准时点 {AS_OF:%Y-%m-%d %H:%M}；数据：42张售后单、{N_EVT}条事件")
params = [
    ("报告基准时点", AS_OF, "yyyy-mm-dd hh:mm"),
    ("售后单总数(张)", 42, "0"),
    ("SLA-受理时效上限(h)", 4, "0"), ("SLA-审核时效上限(h)", 24, "0"),
    ("SLA-退货物流时效上限(h)", 240, "0"), ("SLA-质检时效上限(h)", 48, "0"),
    ("SLA-退款执行时效上限(h)", 48, "0"), ("SLA-退款到账时效上限(h)", 24, "0"),
    ("SLA-换货发货时效上限(h)", 24, "0"), ("SLA-换货送达时效上限(h)", 72, "0"),
    ("SLA-寄修物流时效上限(h)", 120, "0"), ("SLA-维修时效上限(h)", 168, "0"),
    ("SLA-维修交付时效上限(h)", 72, "0"), ("自动关闭宽限(h)", 72, "0"),
]
for i, (k, v, f) in enumerate(params):
    ws.cell(row=4 + i, column=1, value=k)
    put(ws, 4 + i, 2, v, f)
# 指标区
metrics = []
def mrow(label, formula, expected, fmt=None):
    r = 20 + len(metrics)
    ws.cell(row=r, column=1, value=label)
    put(ws, r, 2, (formula, expected), fmt)
    metrics.append(label)
P = "'逐单判定'!$"
EV = "'事件流转核验'!$"
SLA = "'SLA时效明细'!$"
mrow("售后单总数", f"=COUNTA({P}A${ORD_R0}:A${ORD_R0+41})", 42, "0")
mrow("退货退款单数", f'=COUNTIF({P}B${ORD_R0}:B${ORD_R0+41},"退货退款")', 20, "0")
mrow("换货单数", f'=COUNTIF({P}B${ORD_R0}:B${ORD_R0+41},"换货")', 12, "0")
mrow("维修单数", f'=COUNTIF({P}B${ORD_R0}:B${ORD_R0+41},"维修")', 10, "0")
for cls in ["正常完成", "审核驳回关闭", "超时未退货关闭", "超时未寄修关闭", "客户撤销关闭", "质检争议关闭", "进行中"]:
    mrow(f"终态-{cls}", f'=COUNTIF({P}P${ORD_R0}:P${ORD_R0+41},"{cls}")',
         sum(1 for o in orders if o["tclass"] == cls), "0")
mrow("需更新状态单数", f'=COUNTIF({P}N${ORD_R0}:N${ORD_R0+41},"是")', len(NEED_UPDATE), "0")
mrow("无需更新单数", f'=COUNTIF({P}N${ORD_R0}:N${ORD_R0+41},"否")', 42 - len(NEED_UPDATE), "0")
mrow("异常单数(异常项数>0)", f'=COUNTIF({P}AB${ORD_R0}:AB${ORD_R0+41},">0")',
     sum(1 for o in orders if o["upd_needed"] == "是" or o["sla_over"] or o["illegal"] or o["rev"] or o["gap"] or o["partial"] == "是" or o["inverted"] == "是" or o["dup"] == "是" or o["dispute"] == "是"), "0")
mrow("SLA超时单数", f'=COUNTIF({P}Q${ORD_R0}:Q${ORD_R0+41},">0")',
     sum(1 for o in orders if o["sla_over"] > 0), "0")
mrow("SLA超时环节总数", f"=SUM({P}Q${ORD_R0}:Q${ORD_R0+41})", sum(o["sla_over"] for o in orders), "0")
mrow("SLA时效明细行数", f"=COUNTA({SLA}A${SLA_R0}:A${SLA_R1})", SLA_R1 - SLA_R0 + 1, "0")
mrow("事件总数", f"=COUNTA({EV}A$4:A${3+N_EVT})", N_EVT, "0")
mrow("非法迁移事件数", f'=COUNTIF({EV}H$4:H${3+N_EVT},"非法")', sum(len(o["illegal"]) for o in orders), "0")
mrow("时间倒序事件数", f'=COUNTIF({EV}I$4:I${3+N_EVT},"倒序")', sum(o["rev"] for o in orders), "0")
mrow("商品金额合计(元)", f"=SUM({P}F${ORD_R0}:F${ORD_R0+41})", float(sum(o["amt"] for o in orders)), "#,##0.00")
mrow("退款登记金额合计(元)", f"=SUM({P}G${ORD_R0}:G${ORD_R0+41})", float(sum(o["refund"] for o in orders)), "#,##0.00")
mrow("维修费合计(元)", f"=SUM({P}H${ORD_R0}:H${ORD_R0+41})", float(sum(o["fee"] for o in orders)), "#,##0.00")
mrow("已执行退款合计(元)", f"=SUM({P}AD${ORD_R0}:AD${ORD_R0+41})", float(rr_exec), "#,##0.00")
mrow("退款敞口合计(元)", f"=SUM({P}AC${ORD_R0}:AC${ORD_R0+41})", float(rr_out), "#,##0.00")
mrow("关闭核定退款合计(元)", f"=SUM({P}AE${ORD_R0}:AE${ORD_R0+41})", float(rr_cls), "#,##0.00")
ws.column_dimensions["A"].width = 30; ws.column_dimensions["B"].width = 18

# ---------- Sheet 2 状态流转核算 ----------
ws = wb.create_sheet("状态流转核算")
title_block(ws, "状态流转核算（按事件流水重算）", "末事件状态=序号最大事件的到达状态；非法迁移/时间倒序按事件对判定")
KHD = ["售后单号", "售后类型", "应走路径", "末事件键", "末事件状态", "事件总数", "序号连续",
       "非法迁移数", "时间倒序数", "首事件时间", "末事件时间", "全程时长(h)", "受理时间", "审核时间"]
for j, h in enumerate(KHD, 1):
    c = ws.cell(row=3, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL; c.border = THIN
KS = "'口径说明'!$"
for i, o in enumerate(orders):
    r = ORD_R0 + i
    put(ws, r, 1, o["id"])
    put(ws, r, 2, o["typ"])
    put(ws, r, 3, (f"=VLOOKUP(B{r},{KS}A${PT0}:C${PT1},2,FALSE)", PATH_TEXT[o["typ"]]))
    key = f"{o['id']}|{max(e['seq'] for e in o['events'])}"
    put(ws, r, 4, key)
    put(ws, r, 5, (f"=VLOOKUP(D{r},{KS}A${EV0}:B${EV1},2,FALSE)", o["last"]))
    put(ws, r, 6, (f"=COUNTIF({KS}C${EV0}:C${EV1},A{r})", len(o["events"])), "0")
    put(ws, r, 7, (f'=IF(F{r}=MAXIFS({KS}D${EV0}:D${EV1},{KS}C${EV0}:C${EV1},A{r}),"连续","缺号")',
                    "缺号" if o["gap"] > 0 else "连续"))
    put(ws, r, 8, (f'=COUNTIFS(\'事件流转核验\'!$B$4:B${3+N_EVT},A{r},\'事件流转核验\'!$H$4:H${3+N_EVT},"非法")',
                    len(o["illegal"])), "0")
    put(ws, r, 9, (f'=COUNTIFS(\'事件流转核验\'!$B$4:B${3+N_EVT},A{r},\'事件流转核验\'!$I$4:I${3+N_EVT},"倒序")',
                    o["rev"]), "0")
    put(ws, r, 10, (f"=MINIFS({KS}F${EV0}:F${EV1},{KS}C${EV0}:C${EV1},A{r})", ser(min(e["time"] for e in o["events"]))), "yyyy-mm-dd hh:mm")
    put(ws, r, 11, (f"=MAXIFS({KS}F${EV0}:F${EV1},{KS}C${EV0}:C${EV1},A{r})", ser(max(e["time"] for e in o["events"]))), "yyyy-mm-dd hh:mm")
    put(ws, r, 12, (f"=IF(J{r}>0,(K{r}-J{r})*24,0)",
                    hours(max(e["time"] for e in o["events"]) - min(e["time"] for e in o["events"]))), "0.00")
    put(ws, r, 13, (f"=MINIFS({KS}F${EV0}:F${EV1},{KS}C${EV0}:C${EV1},A{r},{KS}B${EV0}:B${EV1},\"受理\")",
                    ser(o["ms"].get("受理"))), "yyyy-mm-dd hh:mm")
    put(ws, r, 14, (f"=MINIFS({KS}F${EV0}:F${EV1},{KS}C${EV0}:C${EV1},A{r},{KS}B${EV0}:B${EV1},\"审核\")",
                    ser(o["ms"].get("审核"))), "yyyy-mm-dd hh:mm")
for col, w in zip("ABCDEFGHIJKLMN", (11, 10, 60, 14, 16, 8, 9, 10, 10, 18, 18, 11, 18, 18)):
    ws.column_dimensions[col].width = w

# ---------- Sheet 3 SLA时效明细 ----------
ws = wb.create_sheet("SLA时效明细")
title_block(ws, "SLA时效明细（售后单×时效阶段）", "状态：达标/超时/进行中/进行中-超时/未到达/不适用/数据异常；时长单位小时")
SHD = ["售后单号", "售后类型", "时效阶段", "SLA上限(h)", "起始状态", "结束状态",
       "起始时间", "结束时间", "实际时长(h)", "时效状态", "超时小时数"]
for j, h in enumerate(SHD, 1):
    c = ws.cell(row=3, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL; c.border = THIN
r = SLA_R0
sla_meta = []
for i, o in enumerate(orders):
    srow = ORD_R0 + i
    for (sn, sref, eref, lim) in STAGES[o["typ"]]:
        sref_txt = "apply" if sref == "apply" else sref
        eref_txt = eref
        put(ws, r, 1, o["id"])
        put(ws, r, 2, o["typ"])
        put(ws, r, 3, sn)
        put(ws, r, 4, lim, "0")
        put(ws, r, 5, sref_txt)
        put(ws, r, 6, eref_txt)
        # G 起始时间
        if sref == "apply":
            gf = (f"=VLOOKUP($A{r},{KS}A${OS0}:K${OS1},10,FALSE)")
            gexp = ser(o["apply"])
        else:
            gf = (f"=IF(E{r}=\"apply\",VLOOKUP($A{r},{KS}A${OS0}:K${OS1},10,FALSE),"
                  f"MINIFS({KS}F${EV0}:F${EV1},{KS}C${EV0}:C${EV1},$A{r},{KS}B${EV0}:B${EV1},E{r}))")
            gexp = ser(o["ms"].get(sref))
        put(ws, r, 7, (gf, gexp), "yyyy-mm-dd hh:mm")
        hf = (f"=MINIFS({KS}F${EV0}:F${EV1},{KS}C${EV0}:C${EV1},$A{r},{KS}B${EV0}:B${EV1},F{r})")
        put(ws, r, 8, (hf, ser(o["ms"].get(eref))), "yyyy-mm-dd hh:mm")
        st = next(s for s in o["stages"] if s["name"] == sn)
        put(ws, r, 9, (f"=IF(AND(G{r}>0,H{r}>0),(H{r}-G{r})*24,0)",
                       st["dur"] if st["dur"] is not None else 0), "0.00")
        jexp = st["status"]
        kexp = st["over"]
        jf = (f'=IF(AND(G{r}>0,H{r}>0),IF(I{r}<0,"数据异常",IF(I{r}<=D{r},"达标","超时")),'
              f'IF(H{r}>0,"数据异常",'
              f'IF(G{r}>0,IF(COUNTIF({KS}A${TM0}:A${TM1},\'状态流转核算\'!$E${srow})>0,"不适用",'
              f'IF((\'售后状态总览\'!$B$4-G{r})*24<=D{r},"进行中","进行中-超时")),'
              f'IF(COUNTIF({KS}A${TM0}:A${TM1},\'状态流转核算\'!$E${srow})>0,"不适用","未到达"))))')
        put(ws, r, 10, (jf, jexp))
        kf = (f'=IF(J{r}="超时",MAX(0,I{r}-D{r}),IF(J{r}="进行中-超时",MAX(0,(\'售后状态总览\'!$B$4-G{r})*24-D{r}),0))')
        put(ws, r, 11, (kf, kexp), "0.00")
        sla_meta.append((r, o["id"], sn))
        r += 1
for col, w in zip("ABCDEFGHIJK", (11, 10, 14, 11, 10, 10, 18, 18, 12, 12, 11)):
    ws.column_dimensions[col].width = w

print("deliverable part1 done, sla rows:", SLA_R1)

# ---------- Sheet 4 逐单判定 ----------
ws = wb.create_sheet("逐单判定")
title_block(ws, "逐单判定（状态更新结果结构化输出）", "应更新状态=按状态机规则+事件流水重算；需更新=系统当前状态≠应更新状态")
JHD = ["售后单号", "售后类型", "关联订单号", "商品SKU", "商品名称", "商品金额(元)", "登记退款金额(元)",
       "维修费(元)", "申请原因", "申请时间", "系统当前状态", "末事件状态", "应更新状态", "是否需更新",
       "更新动作", "终态分类", "SLA超时环节数", "SLA进行中环节数", "事件总数", "序号连续",
       "非法迁移数", "时间倒序数", "部分退款", "金额倒挂", "重复申请", "质检争议挂起", "SLA时效结论",
       "异常项数", "退款敞口(元)", "已执行退款(元)", "关闭核定退款(元)", "处理建议"]
for j, h in enumerate(JHD, 1):
    c = ws.cell(row=3, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL; c.border = THIN
    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
GX = "'口径说明'!$"
SO_MAP = SO_OF
def upd_action(upd, needed):
    if needed == "否":
        return "—"
    if upd == "已完成":
        return "标记完成并回访"
    if upd == "质检争议":
        return "挂起仲裁并通知质检团队"
    if upd in ("已关闭-审核驳回", "已关闭-超时未退货", "已关闭-超时未寄修", "已关闭-客户撤销", "已关闭-质检争议"):
        return "执行关闭流转并通知客户"
    return "同步至最新事件状态"
def upd_suggest(o, needed, upd, sla_over):
    if needed == "否":
        return "保持跟进，关注超时环节整改" if sla_over > 0 else "常规流转，无需操作"
    if upd == "已关闭-超时未退货":
        return "执行自动关闭并通知客户，退回商品按弃件处理"
    if upd == "已关闭-超时未寄修":
        return "执行自动关闭并通知客户"
    if upd == "质检争议":
        return "挂起仲裁，质检团队限期出具检验报告"
    if upd == "已完成":
        return "归档并回访"
    if upd in ("已关闭-审核驳回", "已关闭-客户撤销", "已关闭-质检争议"):
        return "执行关闭流转并通知客户"
    return "同步至最新事件状态"
flagged_orders = []
for i, o in enumerate(orders):
    r = ORD_R0 + i
    sr = ORD_R0 + i  # 状态流转核算同行
    upd = o["upd"]
    for j, v in enumerate([o["id"], o["typ"], o["so"], o["sku"], o["pname"],
                           float(o["amt"]), float(o["refund"]), float(o["fee"]),
                           o["reason"], o["apply"], o["sys"]], 1):
        fmt = "yyyy-mm-dd hh:mm" if j == 10 else ("#,##0.00" if j in (6, 7, 8) else None)
        put(ws, r, j, v, fmt)
    put(ws, r, 12, (f"='状态流转核算'!$E${sr}", o["last"]))
    mf = (f'=IF(OR(L{r}="已完成",L{r}="已关闭-审核驳回",L{r}="已关闭-超时未退货",L{r}="已关闭-超时未寄修",'
          f'L{r}="已关闭-客户撤销",L{r}="已关闭-质检争议"),L{r},'
          f'IF(AND(OR(B{r}="退货退款",B{r}="换货"),'
          f'COUNTIFS({GX}C${EV0}:C${EV1},$A{r},{GX}B${EV0}:B${EV1},"待退货")'
          f'+COUNTIFS({GX}C${EV0}:C${EV1},$A{r},{GX}B${EV0}:B${EV1},"退货在途")>0,'
          f'COUNTIFS({GX}C${EV0}:C${EV1},$A{r},{GX}B${EV0}:B${EV1},"退货签收")=0,'
          f'({"\'售后状态总览\'!$B$4"}-\'状态流转核算\'!$N${sr})*24>312),"已关闭-超时未退货",'
          f'IF(AND(B{r}="维修",'
          f'COUNTIFS({GX}C${EV0}:C${EV1},$A{r},{GX}B${EV0}:B${EV1},"待寄修")'
          f'+COUNTIFS({GX}C${EV0}:C${EV1},$A{r},{GX}B${EV0}:B${EV1},"寄修在途")>0,'
          f'COUNTIFS({GX}C${EV0}:C${EV1},$A{r},{GX}B${EV0}:B${EV1},"维修签收")=0,'
          f'({"\'售后状态总览\'!$B$4"}-\'状态流转核算\'!$N${sr})*24>192),"已关闭-超时未寄修",'
          f'L{r})))')
    put(ws, r, 13, (mf, upd))
    put(ws, r, 14, (f'=IF(K{r}<>M{r},"是","否")', o["upd_needed"]))
    put(ws, r, 15, (f'=IF(N{r}="否","—",IF(M{r}="已完成","标记完成并回访",IF(M{r}="质检争议","挂起仲裁并通知质检团队",'
                     f'IF(OR(M{r}="已关闭-审核驳回",M{r}="已关闭-超时未退货",M{r}="已关闭-超时未寄修",M{r}="已关闭-客户撤销",M{r}="已关闭-质检争议"),'
                     f'"执行关闭流转并通知客户","同步至最新事件状态"))))', upd_action(upd, o["upd_needed"])))
    put(ws, r, 16, (f'=IF(M{r}="已完成","正常完成",IF(M{r}="已关闭-审核驳回","审核驳回关闭",IF(M{r}="已关闭-超时未退货","超时未退货关闭",'
                     f'IF(M{r}="已关闭-超时未寄修","超时未寄修关闭",IF(M{r}="已关闭-客户撤销","客户撤销关闭",IF(M{r}="已关闭-质检争议","质检争议关闭","进行中"))))))',
                    o["tclass"]))
    put(ws, r, 17, (f'=COUNTIFS(\'SLA时效明细\'!$A${SLA_R0}:A${SLA_R1},$A{r},\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"超时")'
                     f'+COUNTIFS(\'SLA时效明细\'!$A${SLA_R0}:A${SLA_R1},$A{r},\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"进行中-超时")'
                     f'+COUNTIFS(\'SLA时效明细\'!$A${SLA_R0}:A${SLA_R1},$A{r},\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"数据异常")',
                    o["sla_over"]), "0")
    put(ws, r, 18, (f'=COUNTIFS(\'SLA时效明细\'!$A${SLA_R0}:A${SLA_R1},$A{r},\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"进行中")'
                     f'+COUNTIFS(\'SLA时效明细\'!$A${SLA_R0}:A${SLA_R1},$A{r},\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"进行中-超时")'
                     f'+COUNTIFS(\'SLA时效明细\'!$A${SLA_R0}:A${SLA_R1},$A{r},\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"未到达")',
                    o["sla_wip"]), "0")
    put(ws, r, 19, (f"='状态流转核算'!$F${sr}", len(o["events"])), "0")
    put(ws, r, 20, (f"='状态流转核算'!$G${sr}", "缺号" if o["gap"] > 0 else "连续"))
    put(ws, r, 21, (f"='状态流转核算'!$H${sr}", len(o["illegal"])), "0")
    put(ws, r, 22, (f"='状态流转核算'!$I${sr}", o["rev"]), "0")
    put(ws, r, 23, (f'=IF(AND(B{r}="退货退款",G{r}>0,G{r}<F{r}),"是","否")', o["partial"]))
    put(ws, r, 24, (f'=IF(AND(B{r}="退货退款",G{r}>F{r}),"是","否")', o["inverted"]))
    put(ws, r, 25, (f"=IF(COUNTIF({GX}B${OS0}:B${OS1},C{r})>1,\"是\",\"否\")", o["dup"]))
    put(ws, r, 26, (f'=IF(M{r}="质检争议","是","否")', o["dispute"]))
    sconc = "存在超时环节" if o["sla_over"] > 0 else ("进行中" if o["sla_wip"] > 0 else "无超时")
    put(ws, r, 27, (f'=IF(Q{r}>0,"存在超时环节",IF(R{r}>0,"进行中","无超时"))', sconc))
    ab_exp = (1 if o["partial"] == "是" else 0) + (1 if o["inverted"] == "是" else 0) + \
             (1 if o["dup"] == "是" else 0) + (1 if o["dispute"] == "是" else 0) + \
             (1 if o["sla_over"] > 0 else 0) + (1 if o["upd_needed"] == "是" else 0) + \
             (1 if o["illegal"] else 0) + (1 if o["rev"] else 0) + (1 if o["gap"] else 0)
    put(ws, r, 28, (f'=COUNTIF(W{r}:Z{r},"是")+IF(Q{r}>0,1,0)+IF(U{r}>0,1,0)+IF(V{r}>0,1,0)'
                     f'+IF(N{r}="是",1,0)+IF(T{r}="缺号",1,0)', ab_exp), "0")
    put(ws, r, 29, (f'=IF(AND(B{r}="退货退款",G{r}>0,'
                     f'COUNTIFS({GX}C${EV0}:C${EV1},$A{r},{GX}B${EV0}:B${EV1},"退款执行")=0,'
                     f'M{r}<>"已关闭-审核驳回",M{r}<>"已关闭-超时未退货",M{r}<>"已关闭-客户撤销",M{r}<>"已关闭-质检争议"),G{r},0)',
                    float(o["outst"])), "#,##0.00")
    put(ws, r, 30, (f'=IF(AND(B{r}="退货退款",COUNTIFS({GX}C${EV0}:C${EV1},$A{r},{GX}B${EV0}:B${EV1},"退款执行")>0),G{r},0)',
                    float(o["exec_amt"])), "#,##0.00")
    put(ws, r, 31, (f'=IF(AND(B{r}="退货退款",G{r}>0,COUNTIFS({GX}C${EV0}:C${EV1},$A{r},{GX}B${EV0}:B${EV1},"退款执行")=0,'
                     f'OR(M{r}="已关闭-审核驳回",M{r}="已关闭-超时未退货",M{r}="已关闭-客户撤销",M{r}="已关闭-质检争议")),G{r},0)',
                    float(o["closed_amt"])), "#,##0.00")
    put(ws, r, 32, (f'=IF(N{r}="否",IF(Q{r}>0,"保持跟进，关注超时环节整改","常规流转，无需操作"),'
                     f'IF(M{r}="已关闭-超时未退货","执行自动关闭并通知客户，退回商品按弃件处理",'
                     f'IF(M{r}="已关闭-超时未寄修","执行自动关闭并通知客户",'
                     f'IF(M{r}="质检争议","挂起仲裁，质检团队限期出具检验报告",'
                     f'IF(M{r}="已完成","归档并回访",'
                     f'IF(OR(M{r}="已关闭-审核驳回",M{r}="已关闭-客户撤销",M{r}="已关闭-质检争议"),'
                     f'"执行关闭流转并通知客户","同步至最新事件状态"))))))',
                    upd_suggest(o, o["upd_needed"], upd, o["sla_over"])))
    if ab_exp > 0:
        flagged_orders.append((o["id"], ab_exp))
for col, w in zip("ABCDEFGHIJKLMNOPQRSTUVWXYZ", (11, 10, 12, 12, 26, 11, 13, 10, 10, 18, 15, 14, 16, 9, 22, 13, 11, 12, 8, 9, 9, 9, 9, 9, 9, 11, 12, 9, 12, 12, 13, 40)):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A4"

# ---------- Sheet 5 事件流转核验 ----------
ws = wb.create_sheet("事件流转核验")
title_block(ws, "事件流转核验（逐事件合法性+时序）", "迁移合法=事件对在允许迁移表内；时间顺序=与同单前一事件比较")
EHD = ["事件ID", "售后单号", "事件序号", "从状态", "到状态", "事件时间", "售后类型",
       "迁移合法", "时间顺序", "审核结果", "质检结果", "事件来源", "备注"]
GS = GX
for j, h in enumerate(EHD, 1):
    c = ws.cell(row=3, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL; c.border = THIN
for i, e in enumerate(events):
    r = 4 + i
    prev_same = i > 0 and events[i-1]["oid"] == e["oid"]
    legal_exp = "合法" if (e["typ"], e["frm"], e["to"]) in TRANSITION_SET else "非法"
    ord_exp = "—" if e["seq"] == 1 else ("倒序" if (prev_same and e["time"] < events[i-1]["time"]) else "顺序")
    for j, v in enumerate([e["id"], e["oid"], e["seq"], e["frm"], e["to"], e["time"], e["typ"],
                           e["rev"], e["qc"], e["src"], e["note"]], 1):
        col = [1, 2, 3, 4, 5, 6, 7, 10, 11, 12, 13][j - 1]
        fmt = "yyyy-mm-dd hh:mm" if col == 6 else ("0" if col == 3 else None)
        put(ws, r, col, v, fmt)
    put(ws, r, 8, (f'=IF(COUNTIFS({GS}A${TR0}:A${TR1},G{r},{GS}B${TR0}:B${TR1},D{r},{GS}C${TR0}:C${TR1},E{r})>0,"合法","非法")', legal_exp))
    if r == 4:
        put(ws, r, 9, (f'=IF(C{r}=1,"—","顺序")', ord_exp))
    else:
        put(ws, r, 9, (f'=IF(C{r}=1,"—",IF(F{r}<F{r-1},"倒序","顺序"))', ord_exp))
for col, w in zip("ABCDEFGHIJKLM", (10, 11, 8, 14, 16, 18, 10, 9, 9, 8, 8, 10, 30)):
    ws.column_dimensions[col].width = w

print("deliverable part2 done")

# ---------- Sheet 6 异常与终态清单 ----------
ws = wb.create_sheet("异常与终态清单")
title_block(ws, "异常与终态清单（需关注售后单）", f"判定口径：逐单判定异常项数>0，共{len(flagged_orders)}单")
CHD = ["售后单号", "售后类型", "应更新状态", "终态分类", "异常项数", "SLA超时环节数", "退款敞口(元)", "处理建议"]
for j, h in enumerate(CHD, 1):
    c = ws.cell(row=3, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_HDR if False else HDR_FILL; c.border = THIN
JD = "'逐单判定'!$A$4:$AF$45"
for i, (oid, _) in enumerate(flagged_orders):
    r = 4 + i
    o = next(x for x in orders if x["id"] == oid)
    put(ws, r, 1, oid)
    for j, colidx in [(2, 2), (3, 13), (4, 16), (5, 28), (6, 17), (7, 29), (8, 32)]:
        put(ws, r, j, (f"=VLOOKUP($A{r},{JD},{colidx},FALSE)", None))
    # 填充期望值
    vals = {2: o["typ"], 3: o["upd"], 4: o["tclass"],
            5: (1 if o["partial"] == "是" else 0) + (1 if o["inverted"] == "是" else 0) +
               (1 if o["dup"] == "是" else 0) + (1 if o["dispute"] == "是" else 0) +
               (1 if o["sla_over"] > 0 else 0) + (1 if o["upd_needed"] == "是" else 0) +
               (1 if o["illegal"] else 0) + (1 if o["rev"] else 0) + (1 if o["gap"] else 0),
            6: o["sla_over"], 7: float(o["outst"]), 8: upd_suggest(o, o["upd_needed"], o["upd"], o["sla_over"])}
    for j, v in vals.items():
        FORMULA_CACHE[(ws.title, ws.cell(row=r, column=j).coordinate)] = v
for col, w in zip("ABCDEFGH", (11, 10, 18, 14, 9, 12, 12, 46)):
    ws.column_dimensions[col].width = w

# ---------- Sheet 7 统计与勾稽 ----------
ws = wb.create_sheet("统计与勾稽")
title_block(ws, "统计与勾稽", "全部勾稽差异应=0；判定口径与附件05一致")
checks = []
def crow(label, formula, expected, tol=1e-6):
    r = 4 + len(checks)
    ws.cell(row=r, column=1, value=label)
    put(ws, r, 2, (formula, expected), "0.00")
    put(ws, r, 3, (f'=IF(ABS(B{r}-{expected!r})<{tol},"通过","失败")', "通过"))
    checks.append(label)
# 行数闭合
crow("售后单数=42", f"=COUNTA('逐单判定'!$A${ORD_R0}:A${ORD_R0+41})", 42)
crow("类型合计=42", f'=COUNTIF(\'逐单判定\'!$B${ORD_R0}:B${ORD_R0+41},"退货退款")+COUNTIF(\'逐单判定\'!$B${ORD_R0}:B${ORD_R0+41},"换货")+COUNTIF(\'逐单判定\'!$B${ORD_R0}:B${ORD_R0+41},"维修")', 42)
crow("终态分类合计=42", f'=COUNTIF(\'逐单判定\'!$P${ORD_R0}:P${ORD_R0+41},"正常完成")+COUNTIF(\'逐单判定\'!$P${ORD_R0}:P${ORD_R0+41},"审核驳回关闭")+COUNTIF(\'逐单判定\'!$P${ORD_R0}:P${ORD_R0+41},"超时未退货关闭")+COUNTIF(\'逐单判定\'!$P${ORD_R0}:P${ORD_R0+41},"超时未寄修关闭")+COUNTIF(\'逐单判定\'!$P${ORD_R0}:P${ORD_R0+41},"客户撤销关闭")+COUNTIF(\'逐单判定\'!$P${ORD_R0}:P${ORD_R0+41},"质检争议关闭")+COUNTIF(\'逐单判定\'!$P${ORD_R0}:P${ORD_R0+41},"进行中")', 42)
crow("需更新+无需更新=42", f'=COUNTIF(\'逐单判定\'!$N${ORD_R0}:N${ORD_R0+41},"是")+COUNTIF(\'逐单判定\'!$N${ORD_R0}:N${ORD_R0+41},"否")', 42)
crow("事件数=快照行数", f"=COUNTA('事件流转核验'!$A$4:A${3+N_EVT})", N_EVT)
crow("迁移合法+非法=事件数", f'=COUNTIF(\'事件流转核验\'!$H$4:H${3+N_EVT},"合法")+COUNTIF(\'事件流转核验\'!$H$4:H${3+N_EVT},"非法")', N_EVT)
crow("SLA明细行数=阶段合计", f"=COUNTA('SLA时效明细'!$A${SLA_R0}:A${SLA_R1})", SLA_R1 - SLA_R0 + 1)
crow("SLA状态分布合计=明细行数", f'=COUNTIF(\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"达标")+COUNTIF(\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"超时")+COUNTIF(\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"进行中")+COUNTIF(\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"进行中-超时")+COUNTIF(\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"未到达")+COUNTIF(\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"不适用")+COUNTIF(\'SLA时效明细\'!$J${SLA_R0}:J${SLA_R1},"数据异常")', SLA_R1 - SLA_R0 + 1)
# 金额勾稽
crow("商品金额合计=快照合计", f"=SUM('逐单判定'!$F${ORD_R0}:F${ORD_R0+41})-SUM('口径说明'!$F${OS0}:F${OS1})", 0)
crow("退款登记=已执行+敞口+关闭核定", f"=SUM('逐单判定'!$G${ORD_R0}:G${ORD_R0+41})-SUM('逐单判定'!$AD${ORD_R0}:AD${ORD_R0+41})-SUM('逐单判定'!$AC${ORD_R0}:AC${ORD_R0+41})-SUM('逐单判定'!$AE${ORD_R0}:AE${ORD_R0+41})", 0)
crow("维修费合计=快照合计", f"=SUM('逐单判定'!$H${ORD_R0}:H${ORD_R0+41})-SUM('口径说明'!$H${OS0}:H${OS1})", 0)
crow("异常清单行数=异常单数", f"=COUNTA('异常与终态清单'!$A$4:A${3+len(flagged_orders)})-COUNTIF('逐单判定'!$AB${ORD_R0}:AB${ORD_R0+41},\">0\")", 0)
ws.column_dimensions["A"].width = 40; ws.column_dimensions["B"].width = 14; ws.column_dimensions["C"].width = 8

# ---------- Sheet 8 口径说明（源数据快照） ----------
ws = wb.create_sheet("口径说明")
title_block(ws, "口径说明与源数据快照", "本表为全簿公式唯一事实源：终态/路径/迁移/SLA规则+售后单与事件快照")
notes = [
    ("口径1", "应更新状态：末事件状态为终态则取终态；否则按自动关闭规则（退货物流312h/寄修物流192h）判定；再否则取末事件状态"),
    ("口径2", "SLA时效：起止里程碑成对出现方可计算时长；进行中环节以基准时点累计"),
    ("口径3", "终态与异常边界：以附件05判定矩阵为准"),
    ("口径4", "退款口径：退货退款登记退款金额=已执行退款+退款敞口+关闭核定退款"),
    ("口径5", "重复申请：同一关联订单号多张售后单即标记"),
    ("口径6", "时间精度：事件时间精确到分钟；时长以小时计"),
    ("口径7", "金额精度：金额两位小数，合计以Decimal半入舍入"),
]
for i, (k, v) in enumerate(notes):
    ws.cell(row=4 + i, column=1, value=k).font = SEC_FONT
    ws.cell(row=4 + i, column=2, value=v)
# 终态列表
ws.cell(row=12, column=1, value="二、终态列表").font = SEC_FONT
for j, h in enumerate(["终态"], 1):
    c = ws.cell(row=13, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL
for i, s in enumerate(["已完成", "已关闭-审核驳回", "已关闭-超时未退货", "已关闭-超时未寄修", "已关闭-客户撤销", "已关闭-质检争议"]):
    ws.cell(row=14 + i, column=1, value=s)
# 路径表
ws.cell(row=21, column=1, value="三、应走状态路径").font = SEC_FONT
for j, h in enumerate(["售后类型", "应走路径", "说明"], 1):
    c = ws.cell(row=22, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL
for i, t in enumerate(TYPES):
    ws.cell(row=23 + i, column=1, value=t)
    ws.cell(row=23 + i, column=2, value=PATH_TEXT[t])
    ws.cell(row=23 + i, column=3, value={"退货退款": "退货退款全链路", "换货": "换货全链路", "维修": "维修全链路"}[t])
# 迁移表
ws.cell(row=27, column=1, value="四、允许迁移表").font = SEC_FONT
for j, h in enumerate(["售后类型", "从状态", "到状态", "触发条件说明"], 1):
    c = ws.cell(row=28, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL
for i, (t, f, o2, nt) in enumerate(TRANSITIONS):
    ws.cell(row=29 + i, column=1, value=t)
    ws.cell(row=29 + i, column=2, value=f)
    ws.cell(row=29 + i, column=3, value=o2)
    ws.cell(row=29 + i, column=4, value=nt)
# SLA表
ws.cell(row=79, column=1, value="五、SLA时效规则").font = SEC_FONT
for j, h in enumerate(["售后类型", "时效阶段", "起始里程碑", "结束里程碑", "SLA上限(h)", "说明"], 1):
    c = ws.cell(row=80, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL
si = 0
for t in TYPES:
    for (sn, sref, eref, lim) in STAGES[t]:
        si += 1
        ws.cell(row=80 + si, column=1, value=t)
        ws.cell(row=80 + si, column=2, value=sn)
        ws.cell(row=80 + si, column=3, value=sref)
        ws.cell(row=80 + si, column=4, value=eref)
        ws.cell(row=80 + si, column=5, value=lim)
        ws.cell(row=80 + si, column=6, value="见附件04")
# 单快照
ws.cell(row=99, column=1, value="六、售后单快照").font = SEC_FONT
for j, h in enumerate(["售后单号", "关联订单号", "售后类型", "商品SKU", "商品名称", "商品金额(元)", "登记退款金额(元)", "维修费(元)", "申请原因", "申请时间", "系统当前状态"], 1):
    c = ws.cell(row=100, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL
for i, o in enumerate(orders):
    r = 101 + i
    for j, v in enumerate([o["id"], o["so"], o["typ"], o["sku"], o["pname"], float(o["amt"]),
                           float(o["refund"]), float(o["fee"]), o["reason"], o["apply"], o["sys"]], 1):
        fmt = "yyyy-mm-dd hh:mm" if j == 10 else ("#,##0.00" if j in (6, 7, 8) else None)
        ws.cell(row=r, column=j, value=v).number_format = fmt or "General"
# 事件快照
ws.cell(row=144, column=1, value="七、事件快照").font = SEC_FONT
for j, h in enumerate(["事件键", "到状态", "售后单号", "事件序号", "从状态", "事件时间", "售后类型", "审核结果", "质检结果", "事件来源", "备注"], 1):
    c = ws.cell(row=145, column=j, value=h); c.font = HDR_FONT; c.fill = HDR_FILL
for i, e in enumerate(events):
    r = EV0 + i
    for j, v in enumerate([f"{e['oid']}|{e['seq']}", e["to"], e["oid"], e["seq"], e["frm"],
                           e["time"], e["typ"], e["rev"], e["qc"], e["src"], e["note"]], 1):
        fmt = "yyyy-mm-dd hh:mm" if j == 6 else ("0" if j == 4 else None)
        ws.cell(row=r, column=j, value=v).number_format = fmt or "General"
for col, w in zip("ABCDEFGHIJK", (14, 14, 12, 12, 10, 11, 12, 13, 13, 18, 10, 10, 10, 24)):
    ws.column_dimensions[col].width = w

# ---------- 校验 + 保存交付物 ----------
def validate_formula_semantics(wb, expected):
    cache = {}
    bad = []
    maxerr = 0.0
    for (sheet, coord), exp in expected.items():
        ws = wb[sheet]
        c = ws[coord]
        f = c.value
        if not (isinstance(f, str) and f.startswith("=")):
            continue
        try:
            got = eval_excel_formula(f, wb, cache, ws.title)
        except Exception as ex:
            bad.append((sheet, coord, f, repr(ex)))
            continue
        if isinstance(exp, str):
            ok = (got == exp)
            if not ok:
                bad.append((sheet, coord, f, f"exp={exp!r} got={got!r}"))
        else:
            try:
                d = abs(float(got) - float(exp))
                maxerr = max(maxerr, d)
                if d > 1e-7:
                    bad.append((sheet, coord, f, f"exp={exp} got={got}"))
            except Exception:
                bad.append((sheet, coord, f, f"exp={exp} got={got!r}"))
    return bad, maxerr

expected = dict(FORMULA_CACHE)
bad, maxerr = validate_formula_semantics(wb, expected)
if bad:
    for b in bad[:30]:
        print("BAD", b)
    raise SystemExit(f"formula semantics failed: {len(bad)}")
deliverable_name = "棉朵BloomBaby_售后状态更新与SLA核验报告.xlsx"
out_path = os.path.join(DEL, deliverable_name)
wb.save(out_path)
save_with_cache(out_path, wb, expected)
print("deliverable saved:", deliverable_name, "formulas:", len(expected), "maxerr:", maxerr)

# 回读校验
wb2 = openpyxl.load_workbook(out_path, data_only=True)
rb_bad = 0
for (sheet, coord), exp in expected.items():
    v = wb2[sheet][coord].value
    if isinstance(v, datetime):
        v = float(to_excel(v))
    elif isinstance(v, dtime):
        v = (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400.0
    if isinstance(exp, str):
        if v != exp:
            rb_bad += 1
            if rb_bad < 10:
                print("RB-BAD", sheet, coord, repr(v), "!=", repr(exp))
    else:
        try:
            if abs(float(v) - float(exp)) > 1e-6:
                rb_bad += 1
                if rb_bad < 10:
                    print("RB-BAD", sheet, coord, v, "!=", exp)
        except Exception:
            rb_bad += 1
            if rb_bad < 30:
                print("RB-BAD-X", sheet, coord, repr(v), "!=", repr(exp))
print("readback bad:", rb_bad)
assert rb_bad == 0
# 附件无公式检查
for fn in os.listdir(ATT):
    wbx = openpyxl.load_workbook(os.path.join(ATT, fn))
    nf = sum(1 for wsx in wbx for row in wsx.iter_rows() for c in row
             if isinstance(c.value, str) and c.value.startswith("="))
    assert nf == 0, (fn, nf)
print("attachments clean")

# ============================================================
# 九、spec.json / TASK.md / docs / stats
# ============================================================
ATTACH_NAMES = ["附件01_售后任务书与状态机规则.xlsx", "附件02_售后单主数据台账.xlsx",
                "附件03_状态流转事件流水.xlsx", "附件04_SLA时效规则与自动关闭规则.xlsx",
                "附件05_终态与异常边界判定矩阵.xlsx"]
AUTO_CLOSE_IDS = [o["id"] for o in orders if o["upd"] in ("已关闭-超时未退货", "已关闭-超时未寄修")]
TERM_DIST = Counter(o["tclass"] for o in orders)
SLA_DIST = Counter(s["status"] for o in orders for s in o["stages"])
UPD_IDS = [o["id"] for o in NEED_UPDATE]
EXC_IDS = [o["id"] for o in orders if any([
    o["upd_needed"] == "是", o["sla_over"] > 0, o["illegal"], o["rev"], o["gap"],
    o["partial"] == "是", o["inverted"] == "是", o["dup"] == "是", o["dispute"] == "是"])]
TOTAL_AMT = sum(o["amt"] for o in orders)
TOTAL_FEE = sum(o["fee"] for o in orders)
print("汇总: 需更新", len(UPD_IDS), UPD_IDS)
print("终态:", dict(TERM_DIST))
print("SLA:", dict(SLA_DIST))
print("异常单:", len(EXC_IDS), EXC_IDS)
print("金额: 商品", TOTAL_AMT, "退款登记", rr_ref, "已执行", rr_exec, "敞口", rr_out, "关闭核定", rr_cls, "维修费", TOTAL_FEE)







# ============================================================
# ============================================================
# 十、spec.json / stats.json / TASK.md / docs / 品牌扫描
# ============================================================
N_FORMULAS = len(expected)
UPD_STR = "、".join(UPD_IDS)
AUTO_UPD = {o["id"]: o["upd"] for o in orders}
AUTO_RR = sorted(i for i in AUTO_CLOSE_IDS if AUTO_UPD[i] == "已关闭-超时未退货")
AUTO_RP = sorted(i for i in AUTO_CLOSE_IDS if AUTO_UPD[i] == "已关闭-超时未寄修")
ILLEGAL_IDS = sorted({o["id"] for o in orders if o["illegal"]})
REV_IDS = sorted({o["id"] for o in orders if o["rev"]})
GAP_IDS = sorted({o["id"] for o in orders if o["gap"]})
DUP_IDS = sorted({o["id"] for o in orders if o["dup"] == "是"})
PART_IDS = sorted({o["id"] for o in orders if o["partial"] == "是"})
INV_IDS = sorted({o["id"] for o in orders if o["inverted"] == "是"})
DISP_IDS = sorted({o["id"] for o in orders if o["dispute"] == "是"})
N_SLA_OVER_ORD = sum(1 for o in orders if o["sla_over"] > 0)
N_SLA_OVER_STG = sum(o["sla_over"] for o in orders)
N_ILLEGAL_EVT = sum(len(o["illegal"]) for o in orders)
N_REV_EVT = sum(o["rev"] for o in orders)

spec = {
    "tid": TID,
    "s2": "退换货与退款工作流",
    "s3": "更新售后处理状态",
    "industry": "零售电商",
    "meta_hit": True,
    "skill_desc": "退换货与退款工作流是「售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖退换货受理、审核、退货物流、质检、退款执行与状态流转的全链路售后管理。",
    "roles": "售后客服专员、退换货处理专员、客服运营、财务退款专员、跨境电商运营",
    "ability_options": "售后状态机建模 ||| 事件触发流转匹配 ||| SLA时效核算 ||| 终态与异常边界判定 ||| 状态更新结果结构化输出",
    "ability_pick": [0, 1, 2, 3, 4],
    "qualification": "6年电商售后运营与客服管理经验，主导过退换货状态机建模、事件驱动状态流转核验、SLA时效核算与终态/异常边界判定；熟悉退货退款/换货/维修三类售后单的受理→审核→物流→质检→退款执行全链路，能够把售后单主数据、事件流水与规则矩阵转化为可审计、可复算、可执行的状态更新核验报告。",
    "online": False,
    "difficulty": "high",
    "position": "售后运营专员",
    "prompt": (
        "你是棉朵BloomBaby售后运营专员。2026年11月30日18:00状态更新基准时点已到，需对42张售后单"
        "（退货退款20/换货12/维修10）完成常规售后状态更新核验，输出《棉朵BloomBaby_售后状态更新与SLA核验报告.xlsx》，"
        "供售后运营晨会、客服组长排班与财务退款对账使用。\n\n"
        "现提供：附件01售后任务书与状态机规则；附件02售后单主数据台账（42单）；附件03状态流转事件流水（247条）；"
        "附件04 SLA时效规则与自动关闭规则；附件05终态与异常边界判定矩阵。\n\n"
        "请完成：①按售后类型建立状态机模型（退货退款/换货含受理→审核→待退货→退货在途→退货签收→质检完成→退款执行/换货发货→已完成；"
        "维修含受理→审核→待寄修→寄修在途→维修签收→维修完成→已完成），核对每单应走路径与事件链一致性；"
        "②按事件流水逐事件判定迁移合法性（是否在允许迁移表内）、事件序号连续性与时间顺序，识别非法迁移、时间倒序与序号缺口；"
        "③按阶段SLA上限核算242个售后单×时效阶段行的实际时长与时效状态（达标/超时/进行中/进行中-超时/未到达/不适用/数据异常），"
        "进行中环节以基准时点累计时长判定；④判定每单应更新状态：末事件状态为终态则取终态，否则按自动关闭规则"
        "（退货物流超312h/寄修物流超192h且未签收）判定，再否则取末事件状态；⑤识别异常边界——部分退款（退款登记<商品金额）、"
        "金额倒挂（退款登记>商品金额）、重复申请（同订单号多单）、质检争议挂起、SLA超时环节；"
        "⑥按退款口径拆分退款登记金额为已执行/敞口/关闭核定三段并勾稽；⑦完成单数、类型数、终态数、事件数、SLA阶段数、"
        "金额与异常单数的全链路勾稽，输出需更新状态清单与逐单判定底稿。\n\n"
        "注意：本题做状态更新核验与报告编制，不执行退款打款、不关闭售后单、不处罚到人。"
        "所有金额用Decimal与ROUND_HALF_UP保留2位小数；时长以小时计；日期时间以Excel序列值存储；"
        "42单×类型合计、247事件、242阶段行的分项合计必须与汇总一致，所有勾稽差为0。"
    ),
    "attach_list": "附件01_售后任务书与状态机规则.xlsx；附件02_售后单主数据台账.xlsx；附件03_状态流转事件流水.xlsx；附件04_SLA时效规则与自动关闭规则.xlsx；附件05_终态与异常边界判定矩阵.xlsx（5份）",
    "long_attach1": (
        "本题需要5份附件，因为状态更新核验不是单表检查。附件01固化三类售后类型的状态机路径、允许迁移表、SLA阶段上限、"
        "自动关闭规则与统计闭合口径；附件02提供42张售后单主数据台账（含系统当前状态快照、商品金额、退款登记金额、维修费）；"
        "附件03提供247条状态流转事件流水（事件序号、从/到状态、事件时间、审核/质检结果）；"
        "附件04提供各类型SLA时效上限与自动关闭宽限规则；附件05提供终态清单与异常边界判定矩阵"
        "（部分退款/金额倒挂/重复申请/质检争议/非法迁移/时间倒序/序号缺口）。"
        "缺任一附件，状态机建模、流转匹配、SLA核算、终态判定或异常识别均不能唯一复算。"
    ),
    "long_attach2": (
        "交付物含8张工作表：总览给出结论分布与关键指标；状态流转核算按事件流水重算每单末事件状态、事件数、序号连续性、"
        "非法迁移数与时间倒序数；SLA时效明细保留42单×阶段的逐阶段起止里程碑、实际时长与时效状态；"
        "逐单判定保留每单应更新状态、更新动作、终态分类、SLA超时/进行中环节数、事件数、序号连续、非法迁移、时间倒序、"
        "部分退款、金额倒挂、重复申请、质检争议、退款敞口/已执行/关闭核定与处理建议；事件流转核验保留247条逐事件合法性与时序判定；"
        "异常与终态清单汇总26张需关注售后单；统计与勾稽给出闭合校验；口径说明保存规则与主数据快照。"
        "该底稿是售后运营晨会、客服组长排班与财务退款对账的执行依据，压缩会丢失证据链。"
    ),
    "steps": [
        "锁定口径：基准时点2026-11-30 18:00；三类售后类型状态机路径、允许迁移表、SLA阶段上限、自动关闭宽限72h与异常边界规则以附件01/04/05为准。",
        "建模状态机：按类型建立状态路径（退货退款/换货8节点、维修7节点），核对42单应走路径与事件链一致性。",
        "匹配事件流转：对247条事件逐条判定迁移合法性（允许迁移表）、序号连续性（缺号1单AS-2414）与时间顺序（倒序1条AS-2420）；非法迁移2条（AS-2419、AS-2442）。",
        "核算SLA时效：对242个售后单×阶段行计算实际时长（小时），判定时效状态；进行中环节以基准时点累计，成对里程碑缺失记数据异常3行。",
        "判定应更新状态：末事件状态为终态取终态；否则退货物流>312h/寄修物流>192h且未签收判自动关闭（7单）；再否则取末事件状态；与系统当前状态比对得需更新11单。",
        "判定异常边界：部分退款3单（AS-2403/2404/2417）、金额倒挂1单（AS-2405）、重复申请4单（AS-2403/2416/2421/2433）、质检争议挂起2单（AS-2413/2429）、SLA超时环节20个涉及19单，异常单合计26。",
        "结构化输出：按退款口径拆分登记3465.80元为已执行1366.80+敞口707.00+关闭核定1392.00，维修费合计200.00元；完成全链路勾稽，输出需更新清单与逐单判定底稿，复核勾稽差为0。",
    ],
    "golden": (
        "《棉朵BloomBaby_售后状态更新与SLA核验报告》目标结论\n"
        "（棉朵BloomBaby · 基准时点2026-11-30 18:00 · 42张售后单 · 247条事件）\n\n"
        "一、总体结论\n"
        "42张售后单按类型分布：退货退款20、换货12、维修10。终态分类：正常完成18、进行中9、超时未退货关闭6、"
        "审核驳回关闭4、客户撤销关闭3、质检争议关闭1、超时未寄修关闭1，合计42。需更新状态11单"
        f"（{UPD_STR}），无需更新31单。异常单（异常项数>0）26单。\n\n"
        "二、事件流转核验\n"
        "247条事件逐条判定：迁移合法245条、非法2条（AS-2419、AS-2442各1条迁移不在允许迁移表内）；"
        "时间顺序倒序1条（AS-2420）；序号缺口1单（AS-2414）。\n\n"
        "三、SLA时效核算\n"
        "242个售后单×阶段行时效状态：达标159、未到达33、不适用30、进行中-超时16、数据异常3、超时1；"
        "超时环节合计20个，涉及19单；进行中-超时16行提示退货物流/寄修物流环节积压。\n\n"
        "四、终态与自动关闭\n"
        "自动关闭规则触发7单：退货物流超312h未签收6单（AS-2409、AS-2410、AS-2411、AS-2412、AS-2427、AS-2428）→已关闭-超时未退货；"
        "寄修物流超192h未签收1单（AS-2439）→已关闭-超时未寄修。质检争议挂起2单（AS-2413、AS-2429）。\n\n"
        "五、金额与退款口径\n"
        "商品金额合计10108.00元；退款登记合计3465.80元=已执行1366.80+敞口707.00+关闭核定1392.00，勾稽差0；"
        "维修费合计200.00元。异常边界：部分退款3单（AS-2403、AS-2404、AS-2417）、金额倒挂1单（AS-2405）、"
        "重复申请4单（AS-2403、AS-2416、AS-2421、AS-2433）。\n\n"
        "六、需更新状态清单（11单）\n"
        f"{UPD_STR}——其中7单为自动关闭（超时未退货6/超时未寄修1），其余为状态滞后或异常边界需同步。"
    ),
    "deliverable": "棉朵BloomBaby_售后状态更新与SLA核验报告.xlsx（deliverables/，8个工作表：售后状态总览/状态流转核算/SLA时效明细/逐单判定/事件流转核验/异常与终态清单/统计与勾稽/口径说明，真实公式含OOXML缓存）",
    "rubrics": [
        ["状态机建模与流转口径复算正确", "42单须按售后类型建立状态机路径并核对应走路径：退货退款/换货含受理→审核→待退货→退货在途→退货签收→质检完成→退款执行/换货发货→已完成，维修含受理→审核→待寄修→寄修在途→维修签收→维修完成→已完成；末事件状态=序号最大事件到达状态", "状态机建模是状态更新的骨架，路径错一节点则后续流转匹配与SLA锚点全部失真", "附件01状态机规则、附件02主数据、交付物状态流转核算", "3类路径、42单全覆盖，路径节点与允许迁移表一致，容差±0", "允许调整路径展示顺序或合并展示，但节点集合与迁移方向不得改变", "把维修路径套用退货退款节点、漏掉退款执行/换货发货分支、或末事件状态取序号非最大事件——建模错误"],
        ["事件触发流转匹配判定正确", "247条事件须逐条判定迁移合法性、序号连续性与时间顺序：非法迁移2条（AS-2419、AS-2442）、时间倒序1条（AS-2420）、序号缺口1单（AS-2414）", "事件级核验是流转可信度的证据链，非法迁移与时序异常直接决定状态可信度", "附件03事件流水、交付物事件流转核验/状态流转核算", "事件总数247、非法2、倒序1、缺号1单，容差±0", "允许把缺号表述为序号不连续，但判定结论与涉及单号不得改变", "漏掉AS-2419/AS-2442非法迁移、把AS-2420倒序计入正常、或把AS-2414缺号判为连续——匹配错误"],
        ["SLA时效核算口径正确", "242个售后单×阶段行须按起止里程碑计算实际时长并判定时效状态：达标159、未到达33、不适用30、进行中-超时16、数据异常3、超时1；超时环节合计20个涉及19单", "SLA核算决定超时预警与自动关闭判定，进行中环节以基准时点累计是关键口径", "附件04 SLA规则、交付物SLA时效明细/逐单判定", "阶段行242、状态分布159/33/30/16/3/1、超时环节20、涉及19单，容差±0", "允许阶段拆分粒度调整，但里程碑口径与7类状态判定不得改变", "把进行中环节按0时长计、漏掉数据异常3行（时长为负）、或超时/进行中-超时混淆——核算错误"],
        ["终态判定与状态更新输出正确", "终态7类分布须闭合：正常完成18、进行中9、超时未退货关闭6、审核驳回关闭4、客户撤销关闭3、质检争议关闭1、超时未寄修关闭1；自动关闭7单（退货312h：AS-2409/2410/2411/2412/2427/2428；寄修192h：AS-2439）；需更新状态11单（AS-2409、AS-2410、AS-2411、AS-2412、AS-2413、AS-2415、AS-2417、AS-2427、AS-2428、AS-2429、AS-2439），系统当前状态与应更新状态不一致即需更新", "终态与自动关闭是售后状态机的边界规则，312h/192h阈值与宽限72h必须精确；需更新清单是客服组长与财务对账的行动队列", "附件01/02/04/05规则与快照、交付物逐单判定/异常与终态清单/售后状态总览", "终态合计42、自动关闭7单、需更新11单、无需更新31单、阈值312h/192h，容差±0", "允许把自动关闭表述为系统建议关闭、调整更新动作建议粒度，但判定状态、自动关闭单号与需更新口径不得改变", "把已关闭-超时未退货计入进行中、漏掉AS-2439寄修关闭、把质检争议挂起计入正常完成、或需更新判定口径错误——判定输出错误"],
        ["退款金额口径拆分正确", "退货退款20单退款登记合计3465.80元须拆分为已执行1366.80+敞口707.00+关闭核定1392.00，勾稽差0；维修费合计200.00元", "退款三段拆分对应财务已付/待付/核销口径，混用会导致对账差异", "附件02金额字段、交付物逐单判定金额列/统计与勾稽", "登记3465.80、已执行1366.80、敞口707.00、关闭核定1392.00、维修费200.00，金额容差±0.01", "允许增加退款到账时效分析，但三段拆分口径不得改变", "把关闭核定计入敞口、漏掉部分退款单（AS-2403/2404/2417登记额<商品额）、或金额倒挂（AS-2405）未识别——口径错误"],
        ["异常边界识别完整", "异常边界须逐项识别：部分退款3单（AS-2403/2404/2417）、金额倒挂1单（AS-2405）、重复申请4单（AS-2403/2416/2421/2433）、质检争议挂起2单（AS-2413/2429）；异常单（异常项数>0）合计26", "异常边界识别是售后风控的触发器，漏识别会导致资金损失与争议升级", "附件05判定矩阵、交付物逐单判定异常列/异常与终态清单", "部分退款3、倒挂1、重复4、争议2、异常单26，容差±0", "允许异常项合并计数，但各类边界判定与单号不得改变", "把核实正常单计入异常、漏掉AS-2405金额倒挂、或重复申请只按单数不按订单号判定——识别错误"],
        ["数据勾稽与闭合完整", "全链路勾稽须闭合：售后单42=退货退款20+换货12+维修10=终态分类合计=需更新11+无需更新31；事件247=快照行数；SLA阶段行242=状态分布合计；金额勾稽差0", "勾稽闭合是报告可信度的底线，任何分项与汇总不一致即证据链断裂", "交付物统计与勾稽/各明细表", "各项合计闭合、勾稽差0，容差±0", "允许调整勾稽表行列顺序，但闭合关系不得改变", "类型合计≠42、事件数≠247、阶段行≠242、或退款三段合计≠登记额——勾稽失败"],
        ["金额与时间精度合规", "金额须用Decimal与ROUND_HALF_UP保留2位小数；时长以小时计并保留精度；日期时间以Excel序列值存储；状态/时效结论为显式字面量", "精度合规保证跨系统对账与复算一致，浮点误差会污染金额勾稽", "交付物全簿", "金额2位小数、时长小时制、日期serial、百分比6位（如涉及），容差±0.01", "允许时长显示为小时或换算天数，但计算口径不得改变", "金额出现浮点尾差、日期存为文本、或时效状态用近似值——精度违规"],
        ["交付物完整性与可追溯", "交付物须含8张工作表（总览/状态流转核算/SLA时效明细/逐单判定/事件流转核验/异常与终态清单/统计与勾稽/口径说明），真实公式含OOXML缓存，口径说明含规则与主数据快照可独立复算；5份附件不得泄漏结果数字", "完整底稿是审核与复核的依据，快照缺失则公式失去事实源", "交付物全簿、附件01-05", "8表齐全、公式3280个含缓存、附件无结果泄漏，容差±0", "允许调整列顺序或拆分说明页，但事实源快照与公式证据链不得缺失", "缺工作表、公式无缓存、口径说明无快照、或附件直接给出应更新状态答案——完整性失败"],
        ["加分项：治理洞察与改进建议", "在完成核验的基础上，给出超时未退货/超时未寄修自动关闭积压治理（7单）、质检争议仲裁时效管理（2单挂起）、SLA超时环节分布洞察（退货物流/寄修物流为主要超时源）与数据质量修复建议（非法迁移/时间倒序/序号缺口/部分退款/金额倒挂）", "从核验结果走向治理建议，体现售后运营的流程改进能力", "交付物异常与终态清单/统计与勾稽", "建议与7单自动关闭、2单争议、20个超时环节、5类数据异常对应，容差±0", "允许建议粒度调整，但须落到具体单号/环节/规则，不得泛泛而谈", "无治理建议、建议与核验结果脱节、或把核验结论当成已执行动作——加分项不达标"],
    ],
}
with open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8") as f:
    json.dump(spec, f, ensure_ascii=False, indent=1)
print("spec.json written")

stats = {
    "tid": TID,
    "generated_date": "2026-12-04",
    "base_time": "2026-11-30 18:00",
    "order_total": 42,
    "type_counts": {"退货退款": 20, "换货": 12, "维修": 10},
    "event_total": N_EVT,
    "sla_stage_rows": SLA_R1 - SLA_R0 + 1,
    "terminal_dist": dict(TERM_DIST),
    "sla_status_dist": dict(SLA_DIST),
    "need_update_ids": UPD_IDS,
    "need_update_count": len(UPD_IDS),
    "no_update_count": 42 - len(UPD_IDS),
    "auto_close": {"超时未退货": AUTO_RR, "超时未寄修": AUTO_RP},
    "illegal_migration": {"events": N_ILLEGAL_EVT, "orders": ILLEGAL_IDS},
    "time_reversal": {"events": N_REV_EVT, "orders": REV_IDS},
    "seq_gap_orders": GAP_IDS,
    "partial_refund_orders": PART_IDS,
    "amount_inverted_orders": INV_IDS,
    "duplicate_apply_orders": DUP_IDS,
    "dispute_orders": DISP_IDS,
    "exception_order_count": len(EXC_IDS),
    "sla_over_stage_total": N_SLA_OVER_STG,
    "sla_over_order_count": N_SLA_OVER_ORD,
    "money": {
        "goods_amount": float(TOTAL_AMT),
        "refund_registered": float(rr_ref),
        "refund_executed": float(rr_exec),
        "refund_outstanding": float(rr_out),
        "refund_closed": float(rr_cls),
        "repair_fee": float(TOTAL_FEE),
    },
    "formula_count": N_FORMULAS,
    "formula_semantic_maxerr": maxerr,
    "attachments": ATTACH_NAMES,
    "deliverable": deliverable_name,
}
with open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)
print("stats.json written")

task_md = f"""---
title: 更新售后处理状态 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 更新售后处理状态 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 退换货与退款工作流 |
| 三级Skill | 更新售后处理状态 |
| 对应岗位 | 售后客服专员、退换货处理专员、客服运营、财务退款专员、跨境电商运营 |
| 状态 | 待领取 |
| 能力选择 | 售后状态机建模 \\|\\|\\| 事件触发流转匹配 \\|\\|\\| SLA时效核算 \\|\\|\\| 终态与异常边界判定 \\|\\|\\| 状态更新结果结构化输出 [5/5] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 2026-11-30 18:00 常规售后状态更新核验。对象是42张售后单（退货退款20/换货12/维修10）、247条状态流转事件流水、242个售后单×时效阶段行。任务链路为状态机建模→事件流转匹配→SLA时效核算→终态与自动关闭判定→异常边界识别→退款口径拆分→结构化输出与勾稽闭合。

## 与同波其他题区隔

- 本题是**常规售后状态机更新**（T1），T2 `7709037520256077604` 为大促售后洪峰状态机专项（618/双11积压监控、SLA超时分级）——场景基线不同：本题为常态台账核验，T2为洪峰专项。
- 本题做**状态更新核验与报告编制**，不执行退款打款、不关闭售后单、不处罚到人；与同域退款审批、规则匹配、订单状态核验题分工不同。
- 核心证据是三类售后类型状态机路径、允许迁移表、SLA阶段上限、自动关闭宽限72h（退货312h/寄修192h）与异常边界矩阵。
- 终态结论为正常完成/进行中/审核驳回关闭/超时未退货关闭/超时未寄修关闭/客户撤销关闭/质检争议关闭七类互斥。
- 场景锚点为售后单状态流转与SLA时效，不是订单生命周期、退款审批要件或规则命中率。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组二契约；`ability_pick=[0,1,2,3,4]`。能力串保持原文 `[5/5]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 售后单：42张（退货退款20/换货12/维修10）；事件：247条；SLA阶段行：242行。
- 终态：正常完成18、进行中9、超时未退货关闭6、审核驳回关闭4、客户撤销关闭3、质检争议关闭1、超时未寄修关闭1，合计42。
- 需更新状态：11单（{UPD_STR}）；无需更新31单；异常单26单。
- 事件核验：迁移合法245条、非法2条（AS-2419/AS-2442）；时间倒序1条（AS-2420）；序号缺口1单（AS-2414）。
- SLA时效：达标159、未到达33、不适用30、进行中-超时16、数据异常3、超时1；超时环节20个涉及19单。
- 自动关闭：7单（退货物流312h未签收6单AS-2409/2410/2411/2412/2427/2428；寄修192h未签收1单AS-2439）。
- 异常边界：部分退款3单（AS-2403/2404/2417）、金额倒挂1单（AS-2405）、重复申请4单（AS-2403/2416/2421/2433）、质检争议2单（AS-2413/2429）。
- 金额：商品10108.00元；退款登记3465.80=已执行1366.80+敞口707.00+关闭核定1392.00；维修费200.00元。
- 交付物：8个工作表，公式{N_FORMULAS}个，OOXML缓存{N_FORMULAS}个，回读零误差；公式语义独立复算最大误差{maxerr:.3e}。

## 产物清单

- `attachments/`（5）：附件01_售后任务书与状态机规则.xlsx、附件02_售后单主数据台账.xlsx、附件03_状态流转事件流水.xlsx、附件04_SLA时效规则与自动关闭规则.xlsx、附件05_终态与异常边界判定矩阵.xlsx
- `deliverables/`（1）：棉朵BloomBaby_售后状态更新与SLA核验报告.xlsx（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
with open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8") as f:
    f.write(task_md)
print("TASK.md written")

docs_md = f"""---
title: 更新售后处理状态 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: 2026-12-04
updated: 2026-12-04
owner: self
source: ai
---

# 更新售后处理状态

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 退换货与退款工作流 |
| 三级Skill | 更新售后处理状态 |
| 场景 | 常规售后状态机更新：三类售后单状态流转+SLA时效核算+终态/异常边界判定 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：售后状态机建模、事件触发流转匹配、SLA时效核算、终态与异常边界判定、状态更新结果结构化输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 基准时点：2026-11-30 18:00；对象：42张售后单、247条事件、242个阶段行。
- 类型：退货退款20/换货12/维修10；路径节点退货退款/换货8节点、维修7节点。
- 自动关闭：退货物流审核后>312h未签收→已关闭-超时未退货；寄修物流>192h未签收→已关闭-超时未寄修；宽限72h。
- SLA阶段上限：受理4h/审核24h/退货物流240h/质检48h/退款执行48h/退款到账24h/换货发货24h/换货送达72h/寄修物流120h/维修168h/维修交付72h。
- 异常边界：部分退款（登记<商品额）、金额倒挂（登记>商品额）、重复申请（同订单号多单）、质检争议挂起、非法迁移、时间倒序、序号缺口。
- 退款口径：登记=已执行+敞口+关闭核定，勾稽差0。

## 与同波题目的实质区隔

本题是「更新售后处理状态」P1题（组二T1），场景为常规售后状态机更新。与T2 `7709037520256077604`（大促售后洪峰状态机专项）同s3同meta但场景基线不同：本题为常态台账逐单核验，T2为618/双11洪峰积压监控与SLA超时分级；与同域退款审批提交、退换货规则匹配、订单状态核验题相比，本题覆盖售后单状态流转全链路而非审批要件或规则命中。

## 关键数字（stats.json实算）

- 终态：正常完成18/进行中9/超时未退货关闭6/审核驳回关闭4/客户撤销关闭3/质检争议关闭1/超时未寄修关闭1，合计42。
- 需更新11单：{UPD_STR}；异常单26。
- 事件：247条，合法245/非法2（AS-2419、AS-2442），倒序1（AS-2420），缺号1单（AS-2414）。
- SLA：242行，达标159/未到达33/不适用30/进行中-超时16/数据异常3/超时1；超时环节20个涉及19单。
- 自动关闭7单：退货312h×6（AS-2409/2410/2411/2412/2427/2428）、寄修192h×1（AS-2439）。
- 边界：部分退款3（AS-2403/2404/2417）、倒挂1（AS-2405）、重复4（AS-2403/2416/2421/2433）、争议2（AS-2413/2429）。
- 金额：商品10108.00、登记3465.80=已执行1366.80+敞口707.00+关闭核定1392.00、维修费200.00。
- 公式：{N_FORMULAS}个；OOXML缓存：{N_FORMULAS}个；回读误差0；语义独立复算最大误差{maxerr:.3e}。

## 产物清单

- attachments/：附件01_售后任务书与状态机规则.xlsx、附件02_售后单主数据台账.xlsx、附件03_状态流转事件流水.xlsx、附件04_SLA时效规则与自动关闭规则.xlsx、附件05_终态与异常边界判定矩阵.xlsx
- deliverables/：棉朵BloomBaby_售后状态更新与SLA核验报告.xlsx（8表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
with open(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"), "w", encoding="utf-8") as f:
    f.write(docs_md)
print("docs/tasks written")

# 品牌红线扫描（含 xlsx 内部 XML）；字面量变形避免自检命中
banned = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]
hits = []
scan_files = []
for dp, _, fns in os.walk(PKG):
    for fn in fns:
        scan_files.append(os.path.join(dp, fn))
scan_files.append(os.path.join(ROOT, "docs", "tasks", f"{TID}.md"))
for fp in scan_files:
    try:
        if fp.endswith(".xlsx"):
            with zipfile.ZipFile(fp) as zz:
                for n in zz.namelist():
                    if n.endswith((".xml", ".rels")):
                        t = zz.read(n).decode("utf-8", "ignore")
                        for b in banned:
                            if b in t:
                                hits.append((fp, n, b))
        elif fp.endswith((".py", ".json", ".md")):
            t = open(fp, encoding="utf-8", errors="ignore").read()
            for b in banned:
                if b in t:
                    hits.append((fp, "-", b))
    except Exception:
        pass
print("brand scan hits:", hits)
assert not hits, hits
print("ALL DONE")
