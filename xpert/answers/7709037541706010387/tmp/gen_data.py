#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037541706010387 商家风险治理工作流 > 核验商家违规证据（P1，meta_hit=true）
场景：棉朵BloomBaby平台治理中心「守护母婴安全」重大违规立案专项。
      2026-01-06~2026-01-23 受理20件售假/资质造假重大违规立案，按同类案件合并规则形成16个案件组；
      按重大案件高标准核验主体同一性、客体/批次同一性、权威鉴定或核验、抽样保管链、金额 reconciled、
      主观故意六要素；输出证据链完整性分布、刑事移送边界判定、申诉期核对与清退程序联动。
      与参考包「09-20~10-31常规立案批次核验」实质区隔：本题为专项重大案件，
      强调司法鉴定/送检报告/权利人鉴定等高阶证据、移送公安边界和清退联动。
产出：attachments/ 5份xlsx + deliverables/ 1份7-Sheet含真实Excel公式与OOXML缓存值的xlsx + tmp/stats.json
"""
import json
import os
import sys
import zipfile
import datetime as dt
import xml.etree.ElementTree as ET
from collections import defaultdict, Counter, OrderedDict

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

TID = "7709037541706010387"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"
TASK_NO = "MJEVD-2026-01"
REVIEW_DATE = dt.date(2026, 2, 5)
APPEAL_WORKDAYS = 5
TRANSFER_THRESHOLD = 50000
CONSULT_LOW = 30000

# ============================================================
# 一、原始立案、案件组与商家主数据（全部自下而上）
# ============================================================
def D(s):
    return dt.date.fromisoformat(s)


def member(case_no, open_date, trigger, source, amount):
    return dict(case_id=f"MJ-202601-{case_no:03d}", open_date=D(open_date),
                trigger=trigger, source=source, amount=amount)


GROUPS = [
    dict(gid="G01", merchant_code="M101", merchant_name="杭州贝安贸易有限公司", store="贝安母婴专营店",
         violation="售假", subtype="假冒注册商标婴儿纸尿裤", category="婴儿纸尿裤", target_object="贝舒乐超薄纸尿裤NB/S",
         forged_gov=False, deposit=120000, prior12m=2, organized=2,
         notice_date=D("2026-01-22"), appeal_date=D("2026-01-27"),
         merge_rule="同一商家+同一权利批号+30日内同类售假",
         members=[member(1, "2026-01-06", "权利人批量投诉", "权利人R-01", 88200),
                  member(2, "2026-01-09", "消费者假货集中投诉", "客服工单", 54600),
                  member(3, "2026-01-13", "平台神秘购买复检", "平台抽检", 43600)]),
    dict(gid="G04", merchant_code="M102", merchant_name="宁波初禾母婴用品有限公司", store="初禾奶粉严选店",
         violation="售假", subtype="假冒注册商标婴幼儿配方奶粉", category="婴幼儿配方奶粉", target_object="纽贝滋婴幼儿配方奶粉1段",
         forged_gov=False, deposit=150000, prior12m=1, organized=1,
         notice_date=D("2026-01-21"), appeal_date=None,
         merge_rule="单案独立成组",
         members=[member(4, "2026-01-07", "市场监管协查线索", "监管协查", 92600)]),
    dict(gid="G05", merchant_code="M103", merchant_name="温州幼乐商贸有限公司", store="幼乐玩具专营店",
         violation="售假", subtype="假冒注册商标益智积木", category="婴幼儿玩具", target_object="启思大颗粒积木Q600",
         forged_gov=False, deposit=60000, prior12m=0, organized=0,
         notice_date=D("2026-01-23"), appeal_date=None,
         merge_rule="单案独立成组",
         members=[member(5, "2026-01-08", "消费者假货投诉", "客服工单", 28900)]),
    dict(gid="G06", merchant_code="M104", merchant_name="苏州康贝供应链有限公司", store="康贝营养专营店",
         violation="售假", subtype="假冒注册商标婴幼儿益生菌", category="婴幼儿营养补充剂", target_object="益幼康益生菌滴剂",
         forged_gov=False, deposit=100000, prior12m=1, organized=2,
         notice_date=D("2026-01-22"), appeal_date=D("2026-01-26"),
         merge_rule="单案独立成组",
         members=[member(6, "2026-01-09", "权利人鉴定申请", "权利人R-06", 76300)]),
    dict(gid="G07", merchant_code="M105", merchant_name="青岛亲贝电子商务有限公司", store="亲贝奶粉专营店",
         violation="资质造假", subtype="伪造食品经营许可证", category="婴幼儿配方奶粉", target_object="食品经营许可证JY2370202****",
         forged_gov=True, deposit=150000, prior12m=1, organized=1,
         notice_date=D("2026-01-24"), appeal_date=D("2026-01-29"),
         merge_rule="同一商家+同一伪造证号+跨类目重复提交",
         members=[member(7, "2026-01-10", "类目准入复核", "资质审核", 71300),
                  member(8, "2026-01-14", "监管数据比对异常", "监管协查", 57400)]),
    dict(gid="G09", merchant_code="M106", merchant_name="广州幼臻食品有限公司", store="幼臻进口食品店",
         violation="资质造假", subtype="伪造品牌授权链路与进货凭证", category="婴幼儿辅食", target_object="品牌授权书及进货发票链路",
         forged_gov=False, deposit=80000, prior12m=0, organized=0,
         notice_date=D("2026-01-27"), appeal_date=None,
         merge_rule="单案独立成组",
         members=[member(9, "2026-01-12", "品牌方授权链异议", "权利人R-09", 42100)]),
    dict(gid="G10", merchant_code="M107", merchant_name="成都贝栎商贸有限公司", store="贝栎洗护专营店",
         violation="售假", subtype="假冒注册商标婴童护肤霜", category="婴童洗护", target_object="柔蓓婴童舒润霜50g",
         forged_gov=False, deposit=90000, prior12m=1, organized=1,
         notice_date=D("2026-01-28"), appeal_date=D("2026-02-02"),
         merge_rule="单案独立成组",
         members=[member(10, "2026-01-13", "权利人鉴定申请", "权利人R-10", 49800)]),
    dict(gid="G11", merchant_code="M108", merchant_name="南京安哺母婴用品有限公司", store="安哺奶粉直营店",
         violation="售假", subtype="假冒注册商标婴幼儿配方奶粉", category="婴幼儿配方奶粉", target_object="贝睿婴幼儿配方奶粉2段",
         forged_gov=False, deposit=150000, prior12m=1, organized=1,
         notice_date=D("2026-01-27"), appeal_date=None,
         merge_rule="单案独立成组",
         members=[member(11, "2026-01-14", "监管协查线索", "监管协查", 118500)]),
    dict(gid="G12", merchant_code="M109", merchant_name="合肥优童年商贸有限公司", store="优童年玩具店",
         violation="资质造假", subtype="伪造第三方检测报告", category="婴幼儿玩具", target_object="CNAS外观及小零件检测报告",
         forged_gov=False, deposit=70000, prior12m=0, organized=0,
         notice_date=D("2026-01-29"), appeal_date=None,
         merge_rule="单案独立成组",
         members=[member(12, "2026-01-15", "资质年检抽检", "资质审核", 36400)]),
    dict(gid="G13", merchant_code="M110", merchant_name="武汉棉初电子商务有限公司", store="棉初喂养用品店",
         violation="售假", subtype="假冒注册商标婴幼儿奶瓶", category="喂养用品", target_object="咕啵PPSU奶瓶240ml",
         forged_gov=False, deposit=60000, prior12m=0, organized=0,
         notice_date=D("2026-01-30"), appeal_date=None,
         merge_rule="单案独立成组",
         members=[member(13, "2026-01-16", "消费者假货投诉", "客服工单", 22700)]),
    dict(gid="G14", merchant_code="M111", merchant_name="厦门宝护生物科技有限公司", store="宝护奶粉专营店",
         violation="售假", subtype="假冒注册商标婴幼儿配方奶粉", category="婴幼儿配方奶粉", target_object="贝睿婴幼儿配方奶粉3段",
         forged_gov=False, deposit=180000, prior12m=2, organized=2,
         notice_date=D("2026-01-23"), appeal_date=D("2026-01-28"),
         merge_rule="同一商家+同一假冒批号+消费者投诉与神秘购买同源",
         members=[member(14, "2026-01-16", "消费者假货集中投诉", "客服工单", 96800),
                  member(15, "2026-01-19", "平台神秘购买复检", "平台抽检", 58100)]),
    dict(gid="G16", merchant_code="M112", merchant_name="长沙稚安贸易有限公司", store="稚安纸尿裤专营店",
         violation="售假", subtype="疑似假冒注册商标婴儿纸尿裤", category="婴儿纸尿裤", target_object="贝舒乐夜用纸尿裤L码",
         forged_gov=False, deposit=100000, prior12m=0, organized=0,
         notice_date=D("2026-01-30"), appeal_date=None,
         merge_rule="单案独立成组",
         members=[member(16, "2026-01-17", "消费者假货投诉", "客服工单", 31500)]),
    dict(gid="G17", merchant_code="M113", merchant_name="郑州贝润商贸有限公司", store="贝润洗护专营店",
         violation="资质造假", subtype="疑似伪造化妆品备案凭证", category="婴童洗护", target_object="婴童护肤霜备案凭证",
         forged_gov=True, deposit=90000, prior12m=1, organized=0,
         notice_date=D("2026-01-29"), appeal_date=None,
         merge_rule="单案独立成组",
         members=[member(17, "2026-01-19", "资质年检抽检", "资质审核", 57200)]),
    dict(gid="G18", merchant_code="M114", merchant_name="重庆幼禾电子商务有限公司", store="幼禾营养专营店",
         violation="售假", subtype="假冒注册商标婴幼儿维生素滴剂", category="婴幼儿营养补充剂", target_object="益幼康维生素D滴剂",
         forged_gov=False, deposit=80000, prior12m=1, organized=1,
         notice_date=D("2026-02-02"), appeal_date=None,
         merge_rule="单案独立成组",
         members=[member(18, "2026-01-20", "权利人鉴定申请", "权利人R-18", 31200)]),
    dict(gid="G19", merchant_code="M115", merchant_name="西安蓓康母婴用品有限公司", store="蓓康玩具专营店",
         violation="售假", subtype="假冒注册商标安抚玩具", category="婴幼儿玩具", target_object="启思安抚玩偶A8",
         forged_gov=False, deposit=70000, prior12m=0, organized=1,
         notice_date=D("2026-01-28"), appeal_date=D("2026-02-02"),
         merge_rule="单案独立成组",
         members=[member(19, "2026-01-21", "平台专项巡检", "平台抽检", 64800)]),
    dict(gid="G20", merchant_code="M116", merchant_name="福州安稚供应链有限公司", store="安稚辅食专营店",
         violation="资质造假", subtype="伪造食品生产许可证编号", category="婴幼儿辅食", target_object="食品生产许可证SC1063501****",
         forged_gov=True, deposit=160000, prior12m=1, organized=1,
         notice_date=D("2026-01-26"), appeal_date=D("2026-01-30"),
         merge_rule="单案独立成组",
         members=[member(20, "2026-01-22", "监管数据比对异常", "监管协查", 83500)]),
]
G_BY_ID = {g["gid"]: g for g in GROUPS}
CASES = []
for g in GROUPS:
    for m in g["members"]:
        row = dict(m)
        row.update(gid=g["gid"], merchant_code=g["merchant_code"], merchant_name=g["merchant_name"],
                   store=g["store"], violation=g["violation"], subtype=g["subtype"],
                   category=g["category"], target_object=g["target_object"])
        CASES.append(row)
assert len(CASES) == 20
assert len(GROUPS) == 16

# ============================================================
# 二、涉案交易明细：有效成交金额按订单行实算，取消/未发货不计入刑事边界金额
# ============================================================
def split_amount(total, n):
    frac_map = {
        3: [0.45, 0.30],
        4: [0.34, 0.27, 0.22],
        5: [0.28, 0.24, 0.20, 0.16],
    }
    fracs = frac_map[n]
    vals = [int(round(total * f / 100.0)) * 100 for f in fracs]
    vals.append(total - sum(vals))
    assert all(v > 0 for v in vals), (total, vals)
    assert sum(vals) == total
    return vals


ORDER_ROWS = []
for ci, c in enumerate(CASES, 1):
    n = 3 + (ci % 3)  # 3~5笔有效成交订单
    parts = split_amount(c["amount"], n)
    open_d = c["open_date"]
    for j, amt in enumerate(parts, 1):
        qty = 20
        unit = amt // qty
        assert unit * qty == amt
        ORDER_ROWS.append(OrderedDict([
            ("订单号", f"O{c['case_id'][-3:]}-{j:02d}"),
            ("案件编号", c["case_id"]), ("案件组", c["gid"]),
            ("商家编码", c["merchant_code"]), ("商家名称", c["merchant_name"]),
            ("下单日期", (open_d - dt.timedelta(days=9 + j)).isoformat()),
            ("类目", c["category"]), ("涉案对象", c["target_object"]),
            ("SKU", f"SKU-{c['merchant_code']}-{j:02d}"),
            ("数量", qty), ("单价（元）", unit), ("支付金额（元）", amt),
            ("订单状态", "已完成"), ("计入有效销售金额", amt),
            ("售后退款金额", 800 if (ci + j) % 4 == 0 else 0),
            ("批次/凭证号", f"BT-{c['gid']}-{((ci + j) % 4) + 1}"),
        ]))
    if ci in (5, 12, 17):
        cancel_amt = 12000 + ci * 100
        ORDER_ROWS.append(OrderedDict([
            ("订单号", f"O{c['case_id'][-3:]}-CX"), ("案件编号", c["case_id"]), ("案件组", c["gid"]),
            ("商家编码", c["merchant_code"]), ("商家名称", c["merchant_name"]),
            ("下单日期", (open_d - dt.timedelta(days=6)).isoformat()),
            ("类目", c["category"]), ("涉案对象", c["target_object"]),
            ("SKU", f"SKU-{c['merchant_code']}-CX"), ("数量", 20), ("单价（元）", cancel_amt // 20),
            ("支付金额（元）", cancel_amt), ("订单状态", "已取消未发货"), ("计入有效销售金额", 0),
            ("售后退款金额", 0), ("批次/凭证号", f"BT-{c['gid']}-CANCEL"),
        ]))

case_amount = defaultdict(int)
case_refund = defaultdict(int)
case_order_cnt = defaultdict(int)
case_cancel_cnt = defaultdict(int)
for r in ORDER_ROWS:
    case_amount[r["案件编号"]] += r["计入有效销售金额"]
    case_refund[r["案件编号"]] += r["售后退款金额"]
    if r["订单状态"] == "已完成":
        case_order_cnt[r["案件编号"]] += 1
    else:
        case_cancel_cnt[r["案件编号"]] += 1
for c in CASES:
    assert case_amount[c["case_id"]] == c["amount"], (c["case_id"], case_amount[c["case_id"]], c["amount"])

group_amount = defaultdict(int)
group_refund = defaultdict(int)
group_order_cnt = defaultdict(int)
for c in CASES:
    group_amount[c["gid"]] += case_amount[c["case_id"]]
    group_refund[c["gid"]] += case_refund[c["case_id"]]
    group_order_cnt[c["gid"]] += case_order_cnt[c["case_id"]]

# ============================================================
# 三、证据材料台账与六要素完整性实算
# ============================================================
ELEM_WEIGHT = OrderedDict([
    ("A主体同一性", 15),
    ("B客体与交易同一性", 20),
    ("C权威鉴定或核验", 25),
    ("D抽样与保管链", 15),
    ("E涉案金额对账", 15),
    ("F主观故意或加重情节", 10),
])
STATUS_FACTOR = {"有效": 1.0, "瑕疵": 0.55, "无效": 0.0, "矛盾": 0.0, "缺失": 0.0}
VALID_DAYS = {
    "司法鉴定意见": 45, "CMA/CNAS送检报告": 30, "权利人鉴定": 20,
    "行政核验回函": 30, "检测机构核验回函": 30, "权利人授权链核验": 20,
    "主体身份核验": 60, "结算账户穿透": 60, "神秘购买订单": 30, "商品批次比对": 30,
    "抽样封存记录": 30, "仓储扣押清单": 30, "电子数据哈希取证": 60,
    "交易流水导出": 60, "支付通道对账": 60, "历史违规记录": 90,
    "规避排查行为": 30, "商家供述": 15,
}


def ev(elem, etype, status, authority, offset, note):
    return dict(elem=elem, etype=etype, status=status, authority=authority, offset=offset, note=note)

# authority：C要素按鉴定/核验权威等级加权；非C要素固定1.0。
GROUP_EVIDENCE = {
"G01": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "店铺实名、营业执照、结算主体三者一致"),
    ev("A主体同一性", "结算账户穿透", "有效", 1.0, 1, "收款账户与店铺实际控制人为同一主体"),
    ev("B客体与交易同一性", "神秘购买订单", "有效", 1.0, 1, "神秘购买SKU、批号与投诉商品一致"),
    ev("C权威鉴定或核验", "司法鉴定意见", "有效", 1.0, 8, "司法鉴定机构认定送检样品为假冒注册商标商品"),
    ev("D抽样与保管链", "抽样封存记录", "有效", 1.0, 1, "双人抽样、封签编号、影像留存完整"),
    ev("D抽样与保管链", "仓储扣押清单", "有效", 1.0, 3, "仓内库存扣押数量与批次清单一致"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "平台交易流水按订单号可回溯源单"),
    ev("E涉案金额对账", "支付通道对账", "有效", 1.0, 2, "支付通道清算金额与平台流水一致"),
    ev("F主观故意或加重情节", "历史违规记录", "有效", 1.0, 0, "12个月内两次假货预警后仍销售"),
    ev("F主观故意或加重情节", "规避排查行为", "有效", 1.0, 4, "更换SKU编码继续销售同一批次")],
"G04": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "入驻主体与结算主体一致"),
    ev("B客体与交易同一性", "商品批次比对", "有效", 1.0, 1, "监管协查批次与在售SKU批次一致"),
    ev("C权威鉴定或核验", "CMA/CNAS送检报告", "有效", 0.95, 7, "送检样品关键理化指标与正品不一致"),
    ev("C权威鉴定或核验", "权利人鉴定", "有效", 0.9, 5, "权利人出具假冒鉴定结论"),
    ev("D抽样与保管链", "抽样封存记录", "有效", 1.0, 1, "抽样影像、封签、物流交接单完整"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "涉案SKU交易流水完整"),
    ev("E涉案金额对账", "支付通道对账", "有效", 1.0, 2, "支付流水回账一致"),
    ev("F主观故意或加重情节", "规避排查行为", "有效", 1.0, 4, "投诉后修改商品标题规避品牌词")],
"G05": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体信息一致"),
    ev("B客体与交易同一性", "神秘购买订单", "有效", 1.0, 1, "购买样品与投诉SKU一致"),
    ev("C权威鉴定或核验", "权利人鉴定", "无效", 0.9, -18, "权利人初鉴超期且未署名，不能作为有效鉴定"),
    ev("D抽样与保管链", "抽样封存记录", "瑕疵", 1.0, -12, "封签照片缺一角，样品交接时间存在4小时空白"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "交易流水完整")],
"G06": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "商品批次比对", "有效", 1.0, 1, "批号与权利人投诉批次一致"),
    ev("C权威鉴定或核验", "司法鉴定意见", "有效", 1.0, 9, "司法鉴定认定假冒"),
    ev("D抽样与保管链", "仓储扣押清单", "有效", 1.0, 3, "扣押链路完整"),
    ev("E涉案金额对账", "支付通道对账", "有效", 1.0, 2, "支付清算一致"),
    ev("F主观故意或加重情节", "历史违规记录", "有效", 1.0, 0, "曾因同类商品被限流"),
    ev("F主观故意或加重情节", "规避排查行为", "有效", 1.0, 5, "多仓分散发货规避拦截")],
"G07": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "申请主体与经营主体一致"),
    ev("B客体与交易同一性", "商品批次比对", "有效", 1.0, 1, "两次类目申请均指向同一证号和同一经营类目"),
    ev("C权威鉴定或核验", "行政核验回函", "有效", 1.0, 6, "发证机关回函确认许可证编号及印章系伪造"),
    ev("D抽样与保管链", "电子数据哈希取证", "有效", 1.0, 1, "资质上传文件哈希、时间戳、操作日志完整"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "凭伪造资质经营期间成交金额完整"),
    ev("F主观故意或加重情节", "历史违规记录", "有效", 1.0, 0, "曾因资质材料不一致被驳回"),
    ev("F主观故意或加重情节", "商家供述", "有效", 1.0, 5, "商家承认通过中介购买假证")],
"G09": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "商品批次比对", "有效", 1.0, 1, "授权链对应SKU一致"),
    ev("C权威鉴定或核验", "权利人授权链核验", "有效", 0.9, 4, "权利人确认授权书编号不存在"),
    ev("D抽样与保管链", "电子数据哈希取证", "瑕疵", 1.0, -15, "上传文件哈希完整但首次取证时间晚于争议发生日"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "经营期间成交金额完整")],
"G10": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "神秘购买订单", "有效", 1.0, 1, "样品批次与投诉批次一致"),
    ev("C权威鉴定或核验", "权利人鉴定", "有效", 0.9, 5, "权利人鉴定为假冒"),
    ev("D抽样与保管链", "抽样封存记录", "有效", 1.0, 1, "抽样封存链完整"),
    ev("E涉案金额对账", "支付通道对账", "有效", 1.0, 2, "支付清算一致"),
    ev("F主观故意或加重情节", "历史违规记录", "有效", 1.0, 0, "12个月内一次同类预警"),
    ev("F主观故意或加重情节", "规避排查行为", "有效", 1.0, 4, "拆分店铺链接继续销售")],
"G11": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "商品批次比对", "有效", 1.0, 1, "批次一致"),
    ev("C权威鉴定或核验", "司法鉴定意见", "有效", 1.0, 7, "司法鉴定认定假冒"),
    ev("D抽样与保管链", "仓储扣押清单", "缺失", 1.0, 5, "监管移送样品缺少入仓交接单，保管链断裂"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "交易流水完整"),
    ev("F主观故意或加重情节", "规避排查行为", "有效", 1.0, 4, "夜间集中改价并更换详情页")],
"G12": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "商品批次比对", "有效", 1.0, 1, "报告编号与上架批次一致"),
    ev("C权威鉴定或核验", "检测机构核验回函", "瑕疵", 0.95, 6, "检测机构确认报告编号不存在但回函为扫描件，原件待补"),
    ev("D抽样与保管链", "电子数据哈希取证", "有效", 1.0, 1, "资质上传文件哈希完整"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "经营期间成交金额完整"),
    ev("F主观故意或加重情节", "商家供述", "有效", 1.0, 5, "商家承认报告由运营中介提供")],
"G13": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "神秘购买订单", "有效", 1.0, 1, "样品与订单一致"),
    ev("C权威鉴定或核验", "CMA/CNAS送检报告", "有效", 0.95, 6, "材质检测不符合正品配方特征"),
    ev("D抽样与保管链", "抽样封存记录", "瑕疵", 1.0, 2, "封签编号完整但影像时间戳缺失"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "交易流水完整")],
"G14": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("A主体同一性", "结算账户穿透", "有效", 1.0, 1, "实际受益账户一致"),
    ev("B客体与交易同一性", "商品批次比对", "有效", 1.0, 1, "投诉与神秘购买批号一致"),
    ev("C权威鉴定或核验", "司法鉴定意见", "有效", 1.0, 8, "司法鉴定认定假冒"),
    ev("D抽样与保管链", "抽样封存记录", "有效", 1.0, 1, "抽样封存完整"),
    ev("D抽样与保管链", "仓储扣押清单", "有效", 1.0, 3, "扣押批次与鉴定样品一致"),
    ev("E涉案金额对账", "支付通道对账", "有效", 1.0, 2, "支付清算一致"),
    ev("F主观故意或加重情节", "历史违规记录", "有效", 1.0, 0, "12个月内两次同类违规"),
    ev("F主观故意或加重情节", "规避排查行为", "有效", 1.0, 4, "多仓发货且删除品牌词")],
"G16": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "神秘购买订单", "有效", 1.0, 1, "样品与订单一致"),
    ev("C权威鉴定或核验", "权利人鉴定", "矛盾", 0.9, 4, "权利人初鉴认为假冒，但说明仅为外观初筛"),
    ev("C权威鉴定或核验", "司法鉴定意见", "矛盾", 1.0, 9, "司法复鉴认定送检样品为正品批次，核心结论冲突"),
    ev("D抽样与保管链", "抽样封存记录", "有效", 1.0, 1, "封存链完整"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "交易流水完整")],
"G17": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "商品批次比对", "有效", 1.0, 1, "备案号与上架SKU一致"),
    ev("C权威鉴定或核验", "行政核验回函", "缺失", 1.0, 6, "监管核验回函尚未取得，无法确认备案凭证真伪"),
    ev("D抽样与保管链", "电子数据哈希取证", "瑕疵", 1.0, 2, "文件哈希完整但上传人日志缺失"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "经营期间成交金额完整")],
"G18": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "神秘购买订单", "有效", 1.0, 1, "样品批次一致"),
    ev("C权威鉴定或核验", "权利人鉴定", "有效", 0.9, 5, "权利人鉴定为假冒"),
    ev("D抽样与保管链", "抽样封存记录", "有效", 1.0, 1, "抽样封存完整"),
    ev("E涉案金额对账", "支付通道对账", "有效", 1.0, 2, "支付清算一致"),
    ev("F主观故意或加重情节", "历史违规记录", "有效", 1.0, 0, "曾因同类商品被下架"),
    ev("F主观故意或加重情节", "规避排查行为", "有效", 1.0, 4, "更换链接规避复核")],
"G19": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "神秘购买订单", "有效", 1.0, 1, "样品与订单一致"),
    ev("C权威鉴定或核验", "权利人鉴定", "有效", 0.9, 4, "权利人鉴定为假冒"),
    ev("D抽样与保管链", "抽样封存记录", "瑕疵", 1.0, -18, "样品为消费者转寄，仓储交接链存在时间空白"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "交易流水完整")],
"G20": [
    ev("A主体同一性", "主体身份核验", "有效", 1.0, 0, "主体一致"),
    ev("B客体与交易同一性", "商品批次比对", "有效", 1.0, 1, "许可证号、生产地址与上架辅食一致"),
    ev("C权威鉴定或核验", "行政核验回函", "有效", 1.0, 5, "发证机关确认生产许可证编号伪造"),
    ev("D抽样与保管链", "电子数据哈希取证", "有效", 1.0, 1, "上传文件哈希、审核日志、版本快照完整"),
    ev("E涉案金额对账", "交易流水导出", "有效", 1.0, 2, "凭伪造资质经营期间成交金额完整"),
    ev("F主观故意或加重情节", "商家供述", "有效", 1.0, 4, "商家承认伪造编号以通过类目审核")],
}

EVIDENCE_ROWS = []
for g in GROUPS:
    principal = g["members"][0]
    for i, item in enumerate(GROUP_EVIDENCE[g["gid"]], 1):
        cdate = principal["open_date"] + dt.timedelta(days=item["offset"])
        valid_days = VALID_DAYS[item["etype"]]
        age = (REVIEW_DATE - cdate).days
        timely = age <= valid_days
        base_factor = STATUS_FACTOR[item["status"]]
        time_factor = 1.0 if timely else 0.5
        credit = ELEM_WEIGHT[item["elem"]] * base_factor * item["authority"] * time_factor
        EVIDENCE_ROWS.append(OrderedDict([
            ("证据编号", f"EV-{g['gid']}-{i:02d}"), ("案件组", g["gid"]),
            ("案件编号", principal["case_id"]), ("证据要素", item["elem"]),
            ("证据类型", item["etype"]), ("证据状态", item["status"]),
            ("权威系数", item["authority"]), ("取得日期", cdate.isoformat()),
            ("时效天数", valid_days), ("距核验日天数", age),
            ("时效判定", "有效" if timely else "超期减半"),
            ("要素得分", round(credit, 4)), ("内容摘要", item["note"]),
        ]))

# 案件组六要素得分与完整性等级
GROUP_METRICS = {}
for g in GROUPS:
    gid = g["gid"]
    rows = [r for r in EVIDENCE_ROWS if r["案件组"] == gid]
    elem_scores = {el: 0.0 for el in ELEM_WEIGHT}
    contradiction = False
    for r in rows:
        elem_scores[r["证据要素"]] = max(elem_scores[r["证据要素"]], r["要素得分"])
        if r["证据状态"] == "矛盾":
            contradiction = True
    score = round(sum(elem_scores.values()), 1)
    a = elem_scores["A主体同一性"]
    b = elem_scores["B客体与交易同一性"]
    c = elem_scores["C权威鉴定或核验"]
    d = elem_scores["D抽样与保管链"]
    e = elem_scores["E涉案金额对账"]
    if contradiction:
        level = "不成立"
    elif (c == 0 or d == 0) and score >= 50:
        level = "重大缺陷"
    elif score >= 85 and a >= 12 and c >= 18 and d >= 12:
        level = "完整"
    elif score >= 70 and a >= 9 and b >= 12 and e >= 9:
        level = "基本完整"
    elif score >= 50:
        level = "重大缺陷"
    else:
        level = "不成立"
    gaps = []
    if contradiction:
        gaps.append("核心证据矛盾")
    if c == 0:
        gaps.append("缺权威鉴定/核验")
    elif c < 18:
        gaps.append("权威鉴定强度不足")
    if d == 0:
        gaps.append("缺抽样/保管链")
    elif d < 12:
        gaps.append("保管链瑕疵")
    if e < 9:
        gaps.append("金额对账不足")
    GROUP_METRICS[gid] = dict(elem_scores=elem_scores, score=score, level=level,
                              contradiction=contradiction, gap="；".join(gaps) if gaps else "无关键缺口")

level_counts = Counter(m["level"] for m in GROUP_METRICS.values())
assert sum(level_counts.values()) == 16
amount_by_level = Counter()
for _g in GROUPS:
    amount_by_level[GROUP_METRICS[_g["gid"]]["level"]] += group_amount[_g["gid"]]
assert sum(amount_by_level.values()) == sum(group_amount.values())

# ============================================================
# 四、合并、申诉期、刑事移送边界与清退联动
# ============================================================
def add_workdays(d, n):
    cur = d
    left = n
    while left:
        cur += dt.timedelta(days=1)
        if cur.weekday() < 5:
            left -= 1
    return cur


for g in GROUPS:
    members = g["members"]
    g["member_count"] = len(members)
    g["merged_in_count"] = len(members) - 1
    g["principal_case"] = members[0]["case_id"]
    g["member_case_ids"] = "、".join(m["case_id"] for m in members)
    g["amount"] = group_amount[g["gid"]]
    g["refund"] = group_refund[g["gid"]]
    g["order_count"] = group_order_cnt[g["gid"]]
    g["evidence"] = GROUP_METRICS[g["gid"]]
    g["appeal_deadline"] = add_workdays(g["notice_date"], APPEAL_WORKDAYS)
    if g["appeal_date"]:
        g["appeal_status"] = "已申诉待复核"
    elif g["appeal_deadline"] < REVIEW_DATE:
        g["appeal_status"] = "申诉期已届满未申诉"
    else:
        g["appeal_status"] = "申诉期未届满"

assert sum(g["member_count"] for g in GROUPS) == len(CASES)
assert sum(g["merged_in_count"] for g in GROUPS) == len(CASES) - len(GROUPS)


def aggravation_score(g):
    return g["prior12m"] + g["organized"]


def transfer_screen(g):
    if g["evidence"]["level"] == "不成立":
        return []
    reasons = []
    amount = g["amount"]
    if g["violation"] == "售假" and amount >= TRANSFER_THRESHOLD:
        reasons.append("售假有效销售金额≥5万元")
    if g["violation"] == "售假" and CONSULT_LOW <= amount < TRANSFER_THRESHOLD and aggravation_score(g) >= 2:
        reasons.append("售假金额3-5万元且有重复/组织化情节")
    if g["forged_gov"]:
        reasons.append("涉嫌伪造国家机关或监管许可证件")
    if g["evidence"]["level"] != "完整" and amount >= TRANSFER_THRESHOLD:
        reasons.append("高金额案件但关键证据链未达移送标准")
    return sorted(set(reasons))


def transfer_decision(g):
    reasons = transfer_screen(g)
    if not reasons:
        return "不移送", reasons, "未进入刑事移送边界矩阵；按平台规则或补证程序处理"
    if g["evidence"]["level"] != "完整":
        return "暂缓移送（补证）", reasons, "金额或情节已达筛查线，但鉴定/保管链/核验存在关键缺口，直接移送退回风险高"
    if g["forged_gov"]:
        return "建议移送公安", reasons, "伪造监管许可证件且主体、文件哈希、行政核验与经营金额链完整"
    if g["violation"] == "售假" and g["amount"] >= TRANSFER_THRESHOLD:
        return "建议移送公安", reasons, "售假金额达到5万元筛查线且六要素证据链完整"
    if g["violation"] == "售假" and CONSULT_LOW <= g["amount"] < TRANSFER_THRESHOLD and aggravation_score(g) >= 2:
        return "移送咨询/补证后复核", reasons, "金额低于5万元但存在重复或组织化情节，需补充异地销售/存货金额后复核"
    return "不移送", reasons, "虽进入矩阵但未达到内部移送标准"


for g in GROUPS:
    decision, reasons, basis = transfer_decision(g)
    g["transfer_reasons"] = reasons
    g["transfer_decision"] = decision
    g["transfer_basis"] = basis
    if g["evidence"]["level"] == "完整":
        g["clearance_action"] = "立即清退并冻结保证金"
        g["freeze_amount"] = g["deposit"]
        g["inventory_action"] = "涉案库存全量扣押并禁止转移"
    elif g["evidence"]["level"] == "基本完整":
        g["clearance_action"] = "临时限制经营+7日补证复核"
        g["freeze_amount"] = 0
        g["inventory_action"] = "涉案SKU下架并限制发货"
    elif g["evidence"]["level"] == "重大缺陷":
        g["clearance_action"] = "临时下架涉案品+补证观察"
        g["freeze_amount"] = 0
        g["inventory_action"] = "涉案SKU下架，库存盘点待证"
    else:
        g["clearance_action"] = "撤销立案并解除临时限制"
        g["freeze_amount"] = 0
        g["inventory_action"] = "解除误判SKU限制"

transfer_rows = [g for g in GROUPS if g["transfer_reasons"]]
transfer_counts = Counter(g["transfer_decision"] for g in transfer_rows)
assert sum(transfer_counts.values()) == len(transfer_rows)
appeal_counts = Counter(g["appeal_status"] for g in GROUPS)
assert sum(appeal_counts.values()) == 16
clearance_counts = Counter(g["clearance_action"] for g in GROUPS)
assert sum(clearance_counts.values()) == 16
violation_group_counts = Counter(g["violation"] for g in GROUPS)
violation_case_counts = Counter(c["violation"] for c in CASES)
assert sum(violation_group_counts.values()) == 16
assert sum(violation_case_counts.values()) == 20

print("=== 核心量化 ===")
print("原始立案", len(CASES), "案件组", len(GROUPS), "合并入他案", sum(g["merged_in_count"] for g in GROUPS))
print("证据链分布", dict(level_counts))
print("移送边界", len(transfer_rows), dict(transfer_counts))
print("申诉", dict(appeal_counts), "清退", dict(clearance_counts))
print("有效销售金额合计", sum(g["amount"] for g in GROUPS), "冻结保证金", sum(g["freeze_amount"] for g in GROUPS))

# ============================================================
# 五、xlsx写入与OOXML公式缓存工具
# ============================================================
THIN = Border(left=Side(style="thin", color="D9D9D9"), right=Side(style="thin", color="D9D9D9"),
              top=Side(style="thin", color="D9D9D9"), bottom=Side(style="thin", color="D9D9D9"))
FORMULA_CACHE = {}
FORMULA_LOG = []


def put_cell(ws, row, col, val, fmt=None, bold=False):
    cell = ws.cell(row=row, column=col)
    if isinstance(val, tuple) and len(val) == 2 and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        coord = f"{get_column_letter(col)}{row}"
        FORMULA_CACHE[(ws.title, coord)] = val[1]
        FORMULA_LOG.append((ws.title, coord, val[1]))
    else:
        cell.value = val
    cell.border = THIN
    cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="right" if fmt else "left")
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = Font(bold=True)
    return cell


def write_table(ws, title, headers, rows, widths, notes=None, fmts=None, start_row=1):
    write_title(ws, title, len(headers))
    hr = start_row + 2
    for c, h in enumerate(headers, 1):
        put_cell(ws, hr, c, h, bold=True)
    style_header(ws, hr, len(headers))
    data_start = hr + 1
    for ri, row in enumerate(rows):
        rr = data_start + ri
        for ci, v in enumerate(row, 1):
            fmt = fmts.get(ci) if fmts else None
            put_cell(ws, rr, ci, v, fmt=fmt)
    data_end = data_start + len(rows) - 1 if rows else hr
    if widths:
        autowidth(ws, widths)
    if notes:
        nr = data_end + 2
        for n in notes:
            ws.cell(row=nr, column=1, value=n).font = Font(italic=True, size=9, color="595959")
            ws.merge_cells(start_row=nr, start_column=1, end_row=nr, end_column=len(headers))
            nr += 1
    wrap_all(ws, hr)
    return data_start, data_end


def save_with_cache(wb, path):
    wb.save(path)
    if not FORMULA_CACHE:
        return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("", ns)
    with zipfile.ZipFile(path, "r") as zin:
        files = {n: zin.read(n) for n in zin.namelist()}
    wb_root = ET.fromstring(files["xl/workbook.xml"])
    rels_root = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib["Target"].lstrip("/")
        rid_to_target[rel.attrib["Id"]] = tgt if tgt.startswith("xl/") else "xl/" + tgt
    sheet_to_xml = {}
    for s_el in wb_root.iter(f"{{{ns}}}sheet"):
        sheet_to_xml[s_el.attrib["name"]] = rid_to_target[s_el.attrib[f"{{{rns}}}id"]]
    by_xml = defaultdict(dict)
    for (sname, coord), cval in FORMULA_CACHE.items():
        by_xml[sheet_to_xml[sname]][coord] = cval
    for xml_path, cmap in by_xml.items():
        root = ET.fromstring(files[xml_path])
        for c_el in root.iter(f"{{{ns}}}c"):
            ref = c_el.attrib.get("r")
            if ref in cmap:
                val = cmap[ref]
                if isinstance(val, str):
                    c_el.attrib["t"] = "str"
                else:
                    c_el.attrib.pop("t", None)
                v_el = c_el.find(f"{{{ns}}}v")
                if v_el is None:
                    v_el = ET.SubElement(c_el, f"{{{ns}}}v")
                v_el.text = str(val)
        files[xml_path] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for n, c in files.items():
            zout.writestr(n, c)

    # 回读验证：data_only=True 读取的缓存值必须与注入值一致。
    wbv = openpyxl.load_workbook(path, data_only=True)
    mismatches = []
    for sname, coord, expected in FORMULA_LOG:
        got = wbv[sname][coord].value
        if isinstance(expected, (int, float)) and isinstance(got, (int, float)):
            if abs(float(got) - float(expected)) > 1e-6:
                mismatches.append((sname, coord, expected, got))
        elif got != expected:
            mismatches.append((sname, coord, expected, got))
    assert not mismatches, mismatches[:10]
    FORMULA_CACHE.clear()
    FORMULA_LOG.clear()


def save_plain(wb, fname):
    path = os.path.join(ATT, fname)
    wb.save(path)
    print("att done:", fname)

INT = '#,##0'
PCT = '0.0%'
NUM1 = '0.0'

# ============================================================
# 六、附件01 重大违规立案案件台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "原始立案台账"
case_headers = ["案件编号", "案件组", "商家编码", "商家名称", "店铺", "违规类型", "违规子类", "类目", "涉案对象",
                "触发方式", "线索来源", "立案日期", "有效销售金额（元）"]
case_rows = [[c["case_id"], c["gid"], c["merchant_code"], c["merchant_name"], c["store"], c["violation"], c["subtype"],
              c["category"], c["target_object"], c["trigger"], c["source"], c["open_date"].isoformat(), c["amount"]]
             for c in CASES]
write_table(ws, f"{BRAND} · 附件01 重大违规原始立案台账（20件 · {TASK_NO}）", case_headers, case_rows,
            [15, 8, 10, 24, 18, 10, 26, 16, 28, 20, 14, 12, 16],
            notes=["口径：有效销售金额=已完成订单支付金额，取消/未发货订单不计入；同一案件组内多件原始立案金额不重复，订单集合互斥。"],
            fmts={13: INT})
ws = wb.create_sheet("案件组总览")
group_headers = ["案件组", "主案件", "成员案件数", "并入案件数", "成员案件", "商家", "违规类型", "违规子类",
                 "有效销售金额（元）", "证据链得分", "证据链等级", "刑事移送判定", "清退联动"]
group_rows = [[g["gid"], g["principal_case"], g["member_count"], g["merged_in_count"], g["member_case_ids"],
               g["merchant_name"], g["violation"], g["subtype"], g["amount"], g["evidence"]["score"],
               g["evidence"]["level"], g["transfer_decision"], g["clearance_action"]] for g in GROUPS]
write_table(ws, f"{BRAND} · 附件01 案件组总览（16组 · 合并后口径）", group_headers, group_rows,
            [8, 15, 11, 11, 34, 24, 10, 26, 16, 12, 12, 18, 24],
            notes=["合并规则：同一商家、同一违规类型、同一批次或同一伪造证号、30日内重复立案的成员案件并入主案件。"],
            fmts={9: INT, 10: NUM1})
save_plain(wb, "附件01_重大违规立案案件台账.xlsx")

# ============================================================
# 七、附件02 证据材料与鉴定台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "证据材料明细"
ev_headers = ["证据编号", "案件组", "案件编号", "证据要素", "证据类型", "证据状态", "权威系数", "取得日期",
              "时效天数", "距核验日天数", "时效判定", "要素得分", "内容摘要"]
ev_rows = [[r[k] for k in ev_headers] for r in EVIDENCE_ROWS]
write_table(ws, f"{BRAND} · 附件02 证据材料与鉴定台账（{len(EVIDENCE_ROWS)}项 · 核验日{REVIEW_DATE.isoformat()}）",
            ev_headers, ev_rows, [13, 8, 15, 18, 18, 10, 10, 12, 10, 13, 12, 10, 62],
            notes=["要素得分=要素权重×证据状态系数×权威系数×时效系数；超期证据减半且不得单独支撑刑事移送。"],
            fmts={7: '0.00', 12: '0.0###'})
ws = wb.create_sheet("六要素汇总")
sum_headers = ["案件组", "A主体同一性", "B客体与交易同一性", "C权威鉴定或核验", "D抽样与保管链", "E涉案金额对账",
               "F主观故意或加重情节", "完整性得分", "证据链等级", "关键缺口"]
sum_rows = []
for g in GROUPS:
    es = g["evidence"]["elem_scores"]
    sum_rows.append([g["gid"], round(es["A主体同一性"], 2), round(es["B客体与交易同一性"], 2),
                     round(es["C权威鉴定或核验"], 2), round(es["D抽样与保管链"], 2),
                     round(es["E涉案金额对账"], 2), round(es["F主观故意或加重情节"], 2),
                     g["evidence"]["score"], g["evidence"]["level"], g["evidence"]["gap"]])
write_table(ws, f"{BRAND} · 附件02 六要素证据链汇总（16组）", sum_headers, sum_rows,
            [8, 14, 18, 18, 15, 15, 20, 12, 12, 42],
            notes=["等级规则：完整≥85且A/C/D关键要素达标；基本完整≥70但关键要素存在可补瑕疵；C或D为零即重大缺陷；核心矛盾即不成立。"],
            fmts={2: NUM1, 3: NUM1, 4: NUM1, 5: NUM1, 6: NUM1, 7: NUM1, 8: NUM1})
save_plain(wb, "附件02_证据材料与鉴定台账.xlsx")

# ============================================================
# 八、附件03 证据核验规则与刑事移送边界
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "核验规则"
rule_headers = ["规则编号", "规则名称", "判定口径", "重大案件加严要求", "后果"]
rule_rows = [
    ["EVD-01", "六要素证据链", "A主体同一性15+B客体交易20+C权威鉴定25+D保管链15+E金额对账15+F主观故意10，总分100", "重大售假/资质造假不得以平台截图单独定案；C/D为关键要素", "形成完整性得分与等级"],
    ["EVD-02", "完整性分级", "完整≥85且A/C/D达标；基本完整≥70；重大缺陷50-69或关键要素缺失；核心矛盾不成立", "立即清退/移送公安原则上只以完整链为依据", "决定处置强度"],
    ["EVD-03", "违规类型证据匹配", "售假须有权利人鉴定、司法鉴定或CMA/CNAS送检报告之一；资质造假须有发证机关/检测机构/权利人核验", "婴幼儿食品、奶粉、洗护等高风险类目优先司法鉴定或行政核验", "证据类型不匹配不得作重大违规结论"],
    ["EVD-04", "证据时效", "司法鉴定45日、送检/行政核验30日、权利人鉴定20日、交易/支付60日、抽样保管30日", "超期证据减半且不得单独支撑移送", "超期项列入补证清单"],
    ["EVD-05", "同类案件合并", "同一商家+同一违规类型+同一批次/证号+30日内重复立案并入主案件", "订单集合必须互斥，金额合并不重复计算", "形成案件组口径"],
    ["EVD-06", "申诉期核对", "重大处罚预告知后5个工作日为申诉期；核验基准日2026-02-05", "申诉期未届满不得执行最终清退，可采取临时限制", "决定程序是否可终结"],
    ["EVD-07", "刑事移送筛查", "售假金额≥5万元；或3-5万元且有重复/组织化情节；或伪造监管许可证件；高金额但证据缺口列入边界复核", "移送不是平台处罚升级，必须满足证据链完整并具备侦查价值", "输出建议移送/咨询复核/暂缓补证"],
    ["EVD-08", "清退联动", "完整链→立即清退并冻结保证金；基本完整→临时限制经营+7日补证；重大缺陷→临时下架+补证观察；不成立→撤销立案", "最终清退还须申诉期届满或申诉复核维持", "联动店铺、库存、保证金和消费者赔付"],
    ["EVD-09", "金额口径", "刑事边界金额=已完成订单支付金额，取消/未发货不计入；售后退款不冲减已完成侵权销售", "合并案件订单集合互斥，禁止重复累计", "统一移送与平台处罚金额口径"],
]
write_table(ws, f"{BRAND} · 附件03 重大违规证据核验规则EVD-01~09", rule_headers, rule_rows,
            [10, 18, 72, 58, 30], notes=["本规则为平台内部核验与移送协作口径，不替代司法机关定罪判断。"])
ws = wb.create_sheet("刑事移送边界矩阵")
boundary_headers = ["情形", "金额/情节门槛", "证据链要求", "判定", "程序动作"]
boundary_rows = [
    ["售假高金额", "有效销售金额≥50,000元", "证据链完整且C/D关键要素达标", "建议移送公安", "同步固定交易、物流、库存、鉴定与主体材料"],
    ["售假临界金额", "30,000-49,999元且重复/组织化情节≥2项", "证据链完整", "移送咨询/补证后复核", "补充异地销售、存货货值、上下游组织证据"],
    ["伪造监管许可证件", "不以经营金额为必要条件", "行政核验+文件哈希+主体同一性完整", "建议移送公安", "移送伪造证件线索并同步平台清退"],
    ["高金额但证据缺口", "有效销售金额≥50,000元", "C或D关键要素缺失/无效", "暂缓移送（补证）", "先补司法鉴定、行政核验或保管链，避免退查"],
    ["证据矛盾或不成立", "不适用", "核心鉴定结论冲突或复鉴为正品", "不移送", "撤销立案并解除临时限制"],
]
write_table(ws, f"{BRAND} · 附件03 刑事移送边界矩阵", boundary_headers, boundary_rows,
            [22, 30, 52, 22, 56])
ws = wb.create_sheet("时效与合并口径")
time_rows = [[k, v, "超期减半；关键证据超期须补证", "从取得日至2026-02-05核验日计算"] for k, v in VALID_DAYS.items()]
write_table(ws, f"{BRAND} · 附件03 证据时效与合并口径", ["证据类型", "有效天数", "超期处理", "口径"], time_rows,
            [24, 12, 38, 40])
save_plain(wb, "附件03_证据核验规则与刑事移送边界.xlsx")

# ============================================================
# 九、附件04 涉案交易金额明细
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单明细"
order_headers = list(ORDER_ROWS[0].keys())
order_rows = [[r[k] for k in order_headers] for r in ORDER_ROWS]
write_table(ws, f"{BRAND} · 附件04 涉案交易金额明细（{len(ORDER_ROWS)}行 · 取消单不计入）",
            order_headers, order_rows, [13, 15, 8, 10, 24, 12, 16, 28, 16, 9, 12, 14, 13, 15, 13, 18],
            notes=["有效销售金额只汇总订单状态=已完成行的计入有效销售金额；取消/未发货行保留用于排除审计。"],
            fmts={10: INT, 11: INT, 12: INT, 14: INT, 15: INT})
ws = wb.create_sheet("案件组金额汇总")
amt_headers = ["案件组", "成员案件数", "有效成交订单数", "有效销售金额（元）", "售后退款金额（元）", "金额口径说明"]
amt_rows = [[g["gid"], g["member_count"], g["order_count"], g["amount"], g["refund"],
             "售后退款不冲减已完成侵权销售；取消/未发货不计入"] for g in GROUPS]
write_table(ws, f"{BRAND} · 附件04 案件组金额汇总（16组）", amt_headers, amt_rows,
            [8, 12, 14, 17, 17, 58], fmts={4: INT, 5: INT})
save_plain(wb, "附件04_涉案交易金额明细.xlsx")

# ============================================================
# 十、附件05 申诉与清退联动台账
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "申诉期核对"
app_headers = ["案件组", "商家编码", "商家名称", "预告知日期", "申诉截止日", "申诉提交日", "申诉状态", "程序处理"]
app_rows = []
for g in GROUPS:
    if g["appeal_status"] == "已申诉待复核":
        action = "暂缓最终清退，复核申诉材料"
    elif g["appeal_status"] == "申诉期已届满未申诉":
        action = "可进入最终处置审批"
    else:
        action = "仅执行临时限制，不得最终清退"
    app_rows.append([g["gid"], g["merchant_code"], g["merchant_name"], g["notice_date"].isoformat(),
                     g["appeal_deadline"].isoformat(), g["appeal_date"].isoformat() if g["appeal_date"] else "—",
                     g["appeal_status"], action])
write_table(ws, f"{BRAND} · 附件05 申诉期核对台账（核验日{REVIEW_DATE.isoformat()}）", app_headers, app_rows,
            [8, 10, 24, 13, 13, 13, 20, 38],
            notes=["申诉期=预告知后5个工作日；申诉期未届满只可采取临时限制，不得执行不可逆最终清退。"])
ws = wb.create_sheet("清退联动台账")
clr_headers = ["案件组", "商家编码", "商家名称", "保证金（元）", "12个月同类违规次数", "组织化指标数", "证据链等级",
               "清退联动动作", "冻结保证金（元）", "库存动作", "售后退款金额（元）"]
clr_rows = [[g["gid"], g["merchant_code"], g["merchant_name"], g["deposit"], g["prior12m"], g["organized"],
             g["evidence"]["level"], g["clearance_action"], g["freeze_amount"], g["inventory_action"], g["refund"]]
            for g in GROUPS]
write_table(ws, f"{BRAND} · 附件05 商家风险与清退联动台账（16组）", clr_headers, clr_rows,
            [8, 10, 24, 14, 18, 14, 12, 26, 16, 34, 17],
            notes=["冻结保证金只在证据链完整且平台拟清退时执行；申诉复核期间可维持冻结但不得划转。"],
            fmts={4: INT, 9: INT, 11: INT})
ws = wb.create_sheet("清退程序节点")
proc_headers = ["节点", "动作", "责任角色", "时限", "门禁"]
proc_rows = [
    ["P1", "重大违规预告知与临时限制", "平台治理经理", "核验结论出具当日", "告知内容须列明证据链等级与申诉路径"],
    ["P2", "申诉窗口", "合规专员", "5个工作日", "申诉期未届满不得最终清退"],
    ["P3", "申诉复核", "复核专家组", "申诉提交后7个工作日", "复核人员不得参与原核验"],
    ["P4", "清退审批", "平台治理委员会", "申诉期届满或复核维持后2个工作日", "证据链必须为完整"],
    ["P5", "保证金冻结与消费者赔付", "风控结算专员", "清退审批当日", "冻结≠划转；赔付方案另行审批"],
    ["P6", "公安移送材料封存", "合规专员", "移送判定后3个工作日", "移送材料须保留原始哈希与保管链"],
]
write_table(ws, f"{BRAND} · 附件05 清退程序节点", proc_headers, proc_rows, [8, 28, 18, 28, 56])
save_plain(wb, "附件05_申诉与清退联动台账.xlsx")

# ============================================================
# 十一、交付物：7-Sheet重大违规证据链核验与刑事移送边界判定报告
# ============================================================
wb = openpyxl.Workbook()

# Sheet2先生成数据定义，但工作簿顺序按报告逻辑创建。
ws1 = wb.active
ws1.title = "核验结论总表"
ws2 = wb.create_sheet("证据链完整性核验")
ws3 = wb.create_sheet("违规类型证据匹配")
ws4 = wb.create_sheet("时效与申诉期核对")
ws5 = wb.create_sheet("同类案件合并")
ws6 = wb.create_sheet("刑事移送边界判定")
ws7 = wb.create_sheet("清退联动与处置建议")

# ---- Sheet2 证据链完整性核验（公式行）----
s2_headers = ["案件组", "成员案件数", "商家编码", "违规类型", "有效销售金额（元）",
              "A主体", "B客体", "C权威", "D保管链", "E金额", "F故意", "完整性得分", "证据链等级", "关键缺口"]
s2_rows = []
for g in GROUPS:
    es = g["evidence"]["elem_scores"]
    vals = [round(es["A主体同一性"], 2), round(es["B客体与交易同一性"], 2), round(es["C权威鉴定或核验"], 2),
            round(es["D抽样与保管链"], 2), round(es["E涉案金额对账"], 2), round(es["F主观故意或加重情节"], 2)]
    row_index = 4 + len(s2_rows)
    score_formula = (f"=ROUND(SUM(F{row_index}:K{row_index}),1)", g["evidence"]["score"])
    # N列先写关键缺口；核心矛盾时文本必须为“核心证据矛盾”开头，公式据此前置判不成立。
    level_formula = (
        f'=IF(LEFT(N{row_index},6)="核心证据矛盾", "不成立",'
        f'IF(OR(H{row_index}=0,I{row_index}=0),IF(L{row_index}>=50,"重大缺陷","不成立"),'
        f'IF(AND(L{row_index}>=85,F{row_index}>=12,H{row_index}>=18,I{row_index}>=12),"完整",'
        f'IF(AND(L{row_index}>=70,F{row_index}>=9,G{row_index}>=12,J{row_index}>=9),"基本完整",'
        f'IF(L{row_index}>=50,"重大缺陷","不成立")))))',
        g["evidence"]["level"])
    s2_rows.append([g["gid"], g["member_count"], g["merchant_code"], g["violation"], g["amount"],
                    *vals, score_formula, level_formula, g["evidence"]["gap"]])
write_table(ws2, f"{BRAND} · 重大违规案件组六要素证据链核验（16组）", s2_headers, s2_rows,
            [8, 11, 10, 10, 17, 9, 9, 9, 10, 9, 9, 12, 12, 40],
            notes=["完整性得分=六要素得分求和；C或D为零时即使总分达到85也不得判完整。公式单元格已注入OOXML缓存值。"],
            fmts={5: INT, 6: NUM1, 7: NUM1, 8: NUM1, 9: NUM1, 10: NUM1, 11: NUM1, 12: NUM1})

# ---- Sheet5 同类案件合并 ----
s5_headers = ["案件组", "成员案件数", "并入案件数", "成员案件", "合并规则", "合并后金额（元）", "合并判定"]
s5_rows = []
for i, g in enumerate(GROUPS):
    rr = 4 + i
    s5_rows.append([g["gid"], g["member_count"], g["merged_in_count"], g["member_case_ids"], g["merge_rule"],
                    g["amount"], "并入主案件" if g["merged_in_count"] else "独立成组"])
write_table(ws5, f"{BRAND} · 同类案件合并核验（20件原始立案→16组）", s5_headers, s5_rows,
            [8, 12, 12, 38, 46, 16, 14],
            notes=["合并只改变案件管理口径，不改变订单底层明细；成员案件订单集合互斥。"],
            fmts={6: INT})
# 合计行公式
sum_row = 4 + len(s5_rows) + 3
put_cell(ws5, sum_row, 1, "合计", bold=True)
put_cell(ws5, sum_row, 2, (f"=SUM(B4:B{3+len(s5_rows)})", len(CASES)), fmt=INT, bold=True)
put_cell(ws5, sum_row, 3, (f"=SUM(C4:C{3+len(s5_rows)})", len(CASES) - len(GROUPS)), fmt=INT, bold=True)
put_cell(ws5, sum_row, 6, (f"=SUM(F4:F{3+len(s5_rows)})", sum(g["amount"] for g in GROUPS)), fmt=INT, bold=True)

# ---- Sheet6 刑事移送边界判定 ----
s6_headers = ["案件组", "商家", "违规类型", "有效销售金额（元）", "证据链等级", "金额带", "加重情节数",
              "伪造监管证件", "筛查原因", "移送判定", "边界理由", "下一步"]
s6_rows = []
for i, g in enumerate(transfer_rows):
    rr = 4 + i
    amount_band = "≥5万" if g["amount"] >= TRANSFER_THRESHOLD else ("3-5万" if g["amount"] >= CONSULT_LOW else "<3万")
    band_formula = (f'=IF(D{rr}>=50000,"≥5万",IF(D{rr}>=30000,"3-5万","<3万"))', amount_band)
    next_action = {
        "建议移送公安": "3个工作日内封存移送包并提交法务复核",
        "移送咨询/补证后复核": "补充异地销售/存货货值/组织化证据后与公安经侦预沟通",
        "暂缓移送（补证）": "补司法鉴定、行政核验或保管链后再评估",
    }[g["transfer_decision"]]
    s6_rows.append([g["gid"], g["merchant_name"], g["violation"], g["amount"], g["evidence"]["level"], band_formula,
                    aggravation_score(g), "是" if g["forged_gov"] else "否", "；".join(g["transfer_reasons"]),
                    g["transfer_decision"], g["transfer_basis"], next_action])
write_table(ws6, f"{BRAND} · 刑事移送边界判定矩阵（{len(transfer_rows)}个边界判例）", s6_headers, s6_rows,
            [8, 24, 10, 17, 12, 10, 12, 14, 48, 20, 56, 42],
            notes=["平台移送判定是线索移送协作口径，不等同于刑事立案或定罪；证据链不完整的高金额案件先补证。"],
            fmts={4: INT})
# 统计公式
tr_start = 4
tr_end = 3 + len(s6_rows)
stat_row = tr_end + 4
put_cell(ws6, stat_row, 1, "判定分布", bold=True)
put_cell(ws6, stat_row, 2, (f'=COUNTIF(J{tr_start}:J{tr_end},"建议移送公安")', transfer_counts.get("建议移送公安", 0)), fmt=INT, bold=True)
put_cell(ws6, stat_row, 3, (f'=COUNTIF(J{tr_start}:J{tr_end},"移送咨询/补证后复核")', transfer_counts.get("移送咨询/补证后复核", 0)), fmt=INT, bold=True)
put_cell(ws6, stat_row, 4, (f'=COUNTIF(J{tr_start}:J{tr_end},"暂缓移送（补证）")', transfer_counts.get("暂缓移送（补证）", 0)), fmt=INT, bold=True)

# ---- Sheet7 清退联动与处置建议 ----
s7_headers = ["案件组", "商家", "证据链等级", "清退联动动作", "保证金（元）", "冻结保证金（元）",
              "库存动作", "售后退款金额（元）", "申诉状态", "执行门禁", "责任角色"]
s7_rows = []
for i, g in enumerate(GROUPS):
    rr = 4 + i
    freeze_formula = (f'=IF(D{rr}="立即清退并冻结保证金",E{rr},0)', g["freeze_amount"])
    gate = "证据链完整+申诉期届满/复核维持后执行最终清退" if g["evidence"]["level"] == "完整" else "不得最终清退，仅临时限制或补证"
    owner = "平台治理经理+合规专员" if g["evidence"]["level"] == "完整" else "风控运营+证据补证专员"
    s7_rows.append([g["gid"], g["merchant_name"], g["evidence"]["level"], g["clearance_action"], g["deposit"],
                    freeze_formula, g["inventory_action"], g["refund"], g["appeal_status"], gate, owner])
write_table(ws7, f"{BRAND} · 清退程序联动与处置建议（16组）", s7_headers, s7_rows,
            [8, 24, 12, 28, 14, 16, 34, 17, 20, 48, 24],
            notes=["冻结保证金是保全措施，不等于扣划；申诉复核期间可维持冻结但不得划转。"],
            fmts={5: INT, 6: INT, 8: INT})
clr_end = 3 + len(s7_rows)
clr_sum = clr_end + 4
put_cell(ws7, clr_sum, 1, "合计", bold=True)
put_cell(ws7, clr_sum, 6, (f"=SUM(F4:F{clr_end})", sum(g["freeze_amount"] for g in GROUPS)), fmt=INT, bold=True)
put_cell(ws7, clr_sum, 8, (f"=SUM(H4:H{clr_end})", sum(g["refund"] for g in GROUPS)), fmt=INT, bold=True)

# ---- Sheet3 违规类型证据匹配 ----
def best_c_type(g):
    rows = [r for r in EVIDENCE_ROWS if r["案件组"] == g["gid"] and r["证据要素"] == "C权威鉴定或核验" and r["要素得分"] > 0]
    if not rows:
        return "无有效权威证据"
    best = max(rows, key=lambda r: r["要素得分"])
    return best["证据类型"]


s3_headers = ["案件组", "违规类型", "违规子类", "必备权威证据", "实际最佳权威证据", "类型匹配判定", "专业说明"]
s3_rows = []
for i, g in enumerate(GROUPS):
    rr = 4 + i
    required = "司法鉴定/CMA送检/权利人鉴定至少其一" if g["violation"] == "售假" else "行政/检测机构/权利人核验至少其一"
    actual = best_c_type(g)
    match = "满足" if actual != "无有效权威证据" else "不满足"
    match_formula = (f'=IF(E{rr}="无有效权威证据","不满足","满足")', match)
    note = "高风险类目优先司法或行政核验" if g["category"] in ("婴幼儿配方奶粉", "婴幼儿辅食") else "权利人鉴定可支撑平台处置，移送需补强"
    s3_rows.append([g["gid"], g["violation"], g["subtype"], required, actual, match_formula, note])
write_table(ws3, f"{BRAND} · 违规类型与证据匹配核验（16组）", s3_headers, s3_rows,
            [8, 10, 28, 34, 22, 14, 52],
            notes=["售假与资质造假的权威证据类型不得混用；权利人鉴定可支撑平台处置，但高金额移送优先司法/行政核验。"])

# ---- Sheet4 时效与申诉期核对 ----
timely_counts = Counter(r["时效判定"] for r in EVIDENCE_ROWS)
s4_headers = ["核对域", "口径", "总项数", "合规/在期内", "异常/超期/待处理", "分布或明细", "结论"]
s4_rows = [
    ["证据时效", "按EVD-04证据类型有效天数核对", len(EVIDENCE_ROWS), timely_counts.get("有效", 0), timely_counts.get("超期减半", 0),
     f"超期{timely_counts.get('超期减半', 0)}项，主要为保管链或电子取证时间缺口", "超期证据减半并列入补证"],
    ["申诉期", "预告知后5个工作日，核验日2026-02-05", len(GROUPS),
     appeal_counts.get("申诉期未届满", 0) + appeal_counts.get("已申诉待复核", 0), appeal_counts.get("申诉期已届满未申诉", 0),
     f"已申诉{appeal_counts.get('已申诉待复核', 0)}组；未届满{appeal_counts.get('申诉期未届满', 0)}组；届满未申诉{appeal_counts.get('申诉期已届满未申诉', 0)}组",
     "未届满/已申诉不得最终清退"],
    ["案件合并", "20件原始立案按同一商家/类型/批次/证号合并", len(CASES), len(GROUPS), len(CASES) - len(GROUPS),
     "3个合并组，4件并入主案件", "合并后16组且订单金额不重复"],
]
write_table(ws4, f"{BRAND} · 证据时效、申诉期与合并程序核对", s4_headers, s4_rows,
            [14, 42, 10, 14, 18, 66, 42],
            notes=["本表为程序合规核对；证据时效详细逐项结果见附件02，申诉截止日逐项结果见附件05。"])
# 申诉状态计数公式（引用Sheet7第I列）
ap_row = 10
put_cell(ws4, ap_row, 1, "申诉状态闭合校验", bold=True)
put_cell(ws4, ap_row, 2, (f'=COUNTIF(清退联动与处置建议!I4:I19,"已申诉待复核")', appeal_counts.get("已申诉待复核", 0)), fmt=INT)
put_cell(ws4, ap_row, 3, (f'=COUNTIF(清退联动与处置建议!I4:I19,"申诉期未届满")', appeal_counts.get("申诉期未届满", 0)), fmt=INT)
put_cell(ws4, ap_row, 4, (f'=COUNTIF(清退联动与处置建议!I4:I19,"申诉期已届满未申诉")', appeal_counts.get("申诉期已届满未申诉", 0)), fmt=INT)
put_cell(ws4, ap_row, 5, (f"=SUM(B{ap_row}:D{ap_row})", len(GROUPS)), fmt=INT)

# ---- Sheet1 核验结论总表（跨表公式）----
complete_n = level_counts.get("完整", 0)
basic_n = level_counts.get("基本完整", 0)
major_n = level_counts.get("重大缺陷", 0)
fail_n = level_counts.get("不成立", 0)
summary_rows = [
    ["核验基准日", REVIEW_DATE.isoformat(), "专项触发：守护母婴安全重大违规专项、监管协查、权利人批量鉴定与平台神秘购买"],
    ["原始立案数", ("=SUM(同类案件合并!B4:B19)", len(CASES)), "2026-01-06~2026-01-23受理的售假/资质造假重大违规立案"],
    ["合并案件数", ("=SUM(同类案件合并!C4:C19)", len(CASES) - len(GROUPS)), "并入主案件的原始立案数；另有3个合并组"],
    ["合并后案件组数", ("=COUNTA(同类案件合并!A4:A19)", len(GROUPS)), "核验、金额、移送与清退均按案件组口径"],
    ["证据链完整", ('=COUNTIF(证据链完整性核验!M4:M19,"完整")', complete_n), "可支撑立即清退；其中达到刑事筛查线者进入移送矩阵"],
    ["证据链基本完整", ('=COUNTIF(证据链完整性核验!M4:M19,"基本完整")', basic_n), "可临时限制经营，7日补证后复核"],
    ["证据链重大缺陷", ('=COUNTIF(证据链完整性核验!M4:M19,"重大缺陷")', major_n), "不得直接清退或移送，先补关键证据"],
    ["证据不成立", ('=COUNTIF(证据链完整性核验!M4:M19,"不成立")', fail_n), "撤销立案并解除临时限制"],
    ["移送边界判例数", ("=COUNTA(刑事移送边界判定!A4:A14)", len(transfer_rows)), "达到金额/情节/证件/高金额缺口任一筛查条件的案件组"],
    ["建议移送公安", ('=COUNTIF(刑事移送边界判定!J4:J14,"建议移送公安")', transfer_counts.get("建议移送公安", 0)), "证据链完整且售假金额≥5万元或伪造监管许可证件"],
    ["移送咨询/补证后复核", ('=COUNTIF(刑事移送边界判定!J4:J14,"移送咨询/补证后复核")', transfer_counts.get("移送咨询/补证后复核", 0)), "金额3-5万元且重复/组织化情节达到2项"],
    ["暂缓移送（补证）", ('=COUNTIF(刑事移送边界判定!J4:J14,"暂缓移送（补证）")', transfer_counts.get("暂缓移送（补证）", 0)), "金额高但鉴定/保管链/核验存在关键缺口"],
    ["立即清退并冻结保证金", ('=COUNTIF(清退联动与处置建议!D4:D19,"立即清退并冻结保证金")', clearance_counts.get("立即清退并冻结保证金", 0)), "还须申诉期届满或申诉复核维持后执行最终清退"],
    ["冻结保证金合计（元）", ("=SUM(清退联动与处置建议!F4:F19)", sum(g["freeze_amount"] for g in GROUPS)), "冻结为保全措施，不等于扣划"],
    ["完整链对应涉案金额（元）", ('=SUMIF(证据链完整性核验!M4:M19,"完整",证据链完整性核验!E4:E19)', amount_by_level.get("完整", 0)), "仅完整证据链案件组对应的已完成订单金额，可支撑立即清退"],
    ["涉案有效交易金额合计（元）", ("=SUM(同类案件合并!F4:F19)", sum(g["amount"] for g in GROUPS)), "审查口径：已完成订单金额，取消/未发货不计入；含后续判不成立案件"],
]
write_table(ws1, f"{BRAND} · 重大违规立案证据链核验与刑事移送边界判定报告（{TASK_NO}）",
            ["指标", "结果", "口径/解释"], summary_rows, [28, 24, 92],
            notes=["结论：重大案件核验采用高于常规批次的标准。完整链才支撑立即清退与刑事移送；高金额但证据链缺口案件不得为追求处置强度直接移送。"],
            fmts={})

# 交付物保存与公式缓存验证
deliverable_name = "重大违规立案证据链核验与刑事移送边界判定报告.xlsx"
save_with_cache(wb, os.path.join(DEL, deliverable_name))
print("deliverable done:", deliverable_name)

# ============================================================
# 十二、stats.json与计数闭合断言
# ============================================================
etype_counts = Counter(r["证据类型"] for r in EVIDENCE_ROWS)
assert sum(etype_counts.values()) == len(EVIDENCE_ROWS)
elem_count_check = Counter(r["证据要素"] for r in EVIDENCE_ROWS)
assert sum(elem_count_check.values()) == len(EVIDENCE_ROWS)
status_counts = Counter(r["证据状态"] for r in EVIDENCE_ROWS)
assert sum(status_counts.values()) == len(EVIDENCE_ROWS)
assert sum(timely_counts.values()) == len(EVIDENCE_ROWS)
assert sum(g["amount"] for g in GROUPS) == sum(c["amount"] for c in CASES)
assert sum(g["order_count"] for g in GROUPS) == sum(1 for r in ORDER_ROWS if r["订单状态"] == "已完成")
assert len(CASES) - len(GROUPS) == sum(g["merged_in_count"] for g in GROUPS)
assert sum(level_counts.values()) == len(GROUPS)
assert sum(transfer_counts.values()) == len(transfer_rows)
assert sum(appeal_counts.values()) == len(GROUPS)
assert sum(clearance_counts.values()) == len(GROUPS)

stats = dict(
    task_no=TASK_NO,
    review_date=REVIEW_DATE.isoformat(),
    scope=dict(original_cases=len(CASES), case_groups=len(GROUPS),
               merged_cases=len(CASES) - len(GROUPS), merge_groups=sum(1 for g in GROUPS if g["merged_in_count"] > 0),
               violation_case_counts=dict(violation_case_counts), violation_group_counts=dict(violation_group_counts)),
    amounts=dict(total_effective_sales=sum(g["amount"] for g in GROUPS),
                 amount_by_evidence_level={k: int(v) for k, v in amount_by_level.items()},
                 total_after_sale_refund=sum(g["refund"] for g in GROUPS),
                 frozen_deposit=sum(g["freeze_amount"] for g in GROUPS),
                 completed_orders=sum(g["order_count"] for g in GROUPS),
                 cancelled_excluded=sum(1 for r in ORDER_ROWS if r["订单状态"] != "已完成"),
                 by_group={g["gid"]: dict(amount=g["amount"], refund=g["refund"], orders=g["order_count"],
                                          deposit=g["deposit"], freeze=g["freeze_amount"]) for g in GROUPS}),
    evidence=dict(rows=len(EVIDENCE_ROWS), level_counts=dict(level_counts),
                  group_scores={g["gid"]: dict(score=g["evidence"]["score"], level=g["evidence"]["level"],
                                               gap=g["evidence"]["gap"],
                                               elements={k: round(v, 4) for k, v in g["evidence"]["elem_scores"].items()})
                                for g in GROUPS},
                  type_counts=dict(etype_counts), status_counts=dict(status_counts),
                  timely_counts=dict(timely_counts),
                  authoritative_counts={
                      "司法鉴定意见": sum(1 for r in EVIDENCE_ROWS if r["证据类型"] == "司法鉴定意见" and r["证据状态"] == "有效"),
                      "CMA/CNAS送检报告": sum(1 for r in EVIDENCE_ROWS if r["证据类型"] == "CMA/CNAS送检报告" and r["证据状态"] == "有效"),
                      "权利人鉴定": sum(1 for r in EVIDENCE_ROWS if r["证据类型"] == "权利人鉴定" and r["证据状态"] == "有效"),
                      "行政核验回函": sum(1 for r in EVIDENCE_ROWS if r["证据类型"] == "行政核验回函" and r["证据状态"] == "有效"),
                  },
                  authoritative_timely_counts={
                      "司法鉴定意见": sum(1 for r in EVIDENCE_ROWS if r["证据类型"] == "司法鉴定意见" and r["证据状态"] == "有效" and r["时效判定"] == "有效"),
                      "CMA/CNAS送检报告": sum(1 for r in EVIDENCE_ROWS if r["证据类型"] == "CMA/CNAS送检报告" and r["证据状态"] == "有效" and r["时效判定"] == "有效"),
                      "权利人鉴定": sum(1 for r in EVIDENCE_ROWS if r["证据类型"] == "权利人鉴定" and r["证据状态"] == "有效" and r["时效判定"] == "有效"),
                      "行政核验回函": sum(1 for r in EVIDENCE_ROWS if r["证据类型"] == "行政核验回函" and r["证据状态"] == "有效" and r["时效判定"] == "有效"),
                  }),
    transfer=dict(boundary_cases=len(transfer_rows), decision_counts=dict(transfer_counts),
                  rows=[dict(gid=g["gid"], merchant=g["merchant_name"], violation=g["violation"],
                             amount=g["amount"], level=g["evidence"]["level"], decision=g["transfer_decision"],
                             reasons=g["transfer_reasons"], aggravation=aggravation_score(g), forged_gov=g["forged_gov"])
                        for g in transfer_rows]),
    merge=dict(original_cases=len(CASES), groups=len(GROUPS), merged_cases=len(CASES) - len(GROUPS),
               groups_with_merge=[dict(gid=g["gid"], members=g["member_case_ids"], merged_in=g["merged_in_count"],
                                       rule=g["merge_rule"]) for g in GROUPS if g["merged_in_count"] > 0]),
    appeal=dict(counts=dict(appeal_counts), deadline_rule=f"预告知后{APPEAL_WORKDAYS}个工作日",
                rows=[dict(gid=g["gid"], notice=g["notice_date"].isoformat(), deadline=g["appeal_deadline"].isoformat(),
                           appeal=g["appeal_date"].isoformat() if g["appeal_date"] else None, status=g["appeal_status"])
                      for g in GROUPS]),
    clearance=dict(counts=dict(clearance_counts), frozen_deposit=sum(g["freeze_amount"] for g in GROUPS),
                   rows=[dict(gid=g["gid"], level=g["evidence"]["level"], action=g["clearance_action"],
                              freeze=g["freeze_amount"], inventory=g["inventory_action"]) for g in GROUPS]),
    closure=dict(case_count_closure=len(CASES) == sum(g["member_count"] for g in GROUPS),
                 merge_closure=len(CASES) - len(GROUPS) == sum(g["merged_in_count"] for g in GROUPS),
                 amount_closure=sum(g["amount"] for g in GROUPS) == sum(c["amount"] for c in CASES),
                 amount_level_closure=sum(amount_by_level.values()) == sum(g["amount"] for g in GROUPS),
                 evidence_level_closure=sum(level_counts.values()) == len(GROUPS),
                 transfer_closure=sum(transfer_counts.values()) == len(transfer_rows),
                 appeal_closure=sum(appeal_counts.values()) == len(GROUPS),
                 clearance_closure=sum(clearance_counts.values()) == len(GROUPS)),
    files=dict(attachments=sorted(os.listdir(ATT)), deliverables=sorted(os.listdir(DEL))),
)
assert all(stats["closure"].values())
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")

# ============================================================
# 十三、禁用品牌扫描（扫描生成物内部XML；禁用词字面量在源码中变形防自我命中）
# ============================================================
def scan_generated_files():
    banned = ["朵" + "芽", "Doo" + "ya", "乐购" + "优品"]
    hits = []
    for base in (ATT, DEL):
        for fn in sorted(os.listdir(base)):
            path = os.path.join(base, fn)
            if fn.endswith(".xlsx"):
                with zipfile.ZipFile(path, "r") as zf:
                    for name in zf.namelist():
                        if name.endswith((".xml", ".rels")):
                            txt = zf.read(name).decode("utf-8", errors="ignore")
                            for b in banned:
                                if b in txt:
                                    hits.append((path, name, b))
            else:
                txt = open(path, "rb").read().decode("utf-8", errors="ignore")
                for b in banned:
                    if b in txt:
                        hits.append((path, "", b))
    assert not hits, hits[:5]


scan_generated_files()
print("brand scan clean")
print("files:", sorted(os.listdir(ATT)), "|", sorted(os.listdir(DEL)))
