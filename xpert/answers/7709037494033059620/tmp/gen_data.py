#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037494033059620 构建客户流失特征（棉朵BloomBaby 全量会员流失特征工程）。

数据模型：24家注册会员 × 全渠道订单台账（已完成/已退款/部分退款/已取消）× 营销触达台账。
冻结时点 2026-11-30；特征窗口 2025-12-01~2026-11-30（含首尾，365天）；
复购周期回看全量台账。有效订单=已完成+会员存在+金额∈(0,5000]+日期∈[注册日,冻结日]+非重复组+退款口径一致。
流失标签优先级：零购未转化→新客观察期→高风险流失→中风险沉睡→活跃会员。
"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
from collections import Counter, defaultdict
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

TID = "7709037494033059620"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
FREEZE = date(2026, 11, 30)                      # 冻结时点/基准日
WIN_START, WIN_END = date(2025, 12, 1), FREEZE   # 特征窗口（含首尾）
HIST_START = date(2024, 1, 1)                    # 台账覆盖起点（说明口径）
TOUCH_START = date(2026, 6, 1)                   # 触达台账覆盖起点
NEAR_DAYS = 90                                   # 近90天触达口径
NEW_MEMBER_DAYS = 90                             # 新客观察期注册天数阈值
R_MID, R_HIGH = 90, 180                          # R分界：≤90活跃 / 90<R≤180中风险 / >180高风险
AMT_LO, AMT_HI = Decimal("0.00"), Decimal("5000.00")  # 金额有效区间（左开右闭）
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def ser(d): return float(to_excel(d))
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

CATS = ["纸尿裤", "配方奶粉", "婴儿辅食", "纸巾湿巾", "洗护个护", "服装鞋帽", "玩具益智", "喂养用品"]
CHANS = ["小程序", "品牌APP", "线下门店", "社群团购", "企微客服"]
TOUCH_CHANS = ["短信", "企微消息", "APP推送", "电话回访", "社群公告"]
TOUCH_TYPES = ["流失预警召回", "沉睡唤醒", "权益发放", "新品通知", "满意度回访"]

# ---------- 会员主数据：no, register_date, level, primary_channel, region ----------
MEMBER_ROWS = [
 ("C-001","2024-03-15","钻石","小程序","华东"),
 ("C-002","2024-08-20","金卡","品牌APP","华南"),
 ("C-003","2025-01-10","银卡","社群团购","华东"),
 ("C-004","2025-06-01","普通","小程序","华北"),
 ("C-005","2023-11-05","金卡","线下门店","华中"),
 ("C-006","2025-04-18","普通","品牌APP","西南"),
 ("C-007","2023-05-22","钻石","企微客服","华东"),
 ("C-008","2024-12-01","银卡","小程序","华南"),
 ("C-009","2024-07-12","金卡","品牌APP","华东"),
 ("C-010","2025-02-28","银卡","社群团购","华北"),
 ("C-011","2024-10-08","普通","小程序","华南"),
 ("C-012","2023-08-19","金卡","线下门店","华中"),
 ("C-013","2025-01-22","银卡","企微客服","华东"),
 ("C-014","2024-09-15","普通","品牌APP","西南"),
 ("C-015","2024-04-02","金卡","品牌APP","华北"),
 ("C-016","2024-11-11","银卡","社群团购","华东"),
 ("C-017","2025-03-25","普通","小程序","华南"),
 ("C-018","2023-12-01","金卡","线下门店","华东"),
 ("C-019","2024-06-20","银卡","品牌APP","华中"),
 ("C-020","2024-08-15","普通","社群团购","西南"),
 ("C-021","2026-09-15","银卡","品牌APP","华东"),
 ("C-022","2026-10-01","普通","小程序","华南"),
 ("C-023","2026-09-01","金卡","线下门店","华北"),
 ("C-024","2025-03-10","普通","未填写","华中"),   # 主渠道缺失 → DQ1
]
MEMBERS = []
for no, reg, lv, ch, rg in MEMBER_ROWS:
    MEMBERS.append(dict(no=no, reg=dt(reg), level=lv, chan=ch, region=rg))
MASTER = {m["no"]: m for m in MEMBERS}
assert len(MEMBERS) == 24 and len(set(MASTER)) == 24

# ---------- 订单台账：member, date, amount, category, channel, status, refund ----------
# status ∈ 已完成/已退款/部分退款/已取消；refund=退款金额（无退款=0）
ORDER_SPEC = {
 "C-001": [
  ("2024-08-10",189.00,"纸尿裤","小程序","已完成",0),("2025-01-05",259.00,"配方奶粉","品牌APP","已完成",0),
  ("2025-03-18",45.00,"婴儿辅食","社群团购","已完成",0),("2025-06-22",329.00,"纸尿裤","小程序","已完成",0),
  ("2025-10-12",68.00,"纸巾湿巾","线下门店","已完成",0),("2025-12-05",399.00,"配方奶粉","品牌APP","已完成",0),
  ("2026-02-14",52.00,"洗护个护","小程序","已完成",0),("2026-04-03",218.00,"玩具益智","品牌APP","已完成",0),
  ("2026-06-18",299.00,"纸尿裤","社群团购","已完成",0),("2026-08-30",76.00,"婴儿辅食","小程序","已完成",0),
  ("2026-10-15",159.00,"喂养用品","品牌APP","已完成",0),("2026-11-20",89.00,"纸巾湿巾","小程序","已完成",0)],
 "C-002": [
  ("2024-10-05",199.00,"纸尿裤","品牌APP","已完成",0),("2025-02-20",89.00,"纸巾湿巾","小程序","已完成",0),
  ("2025-05-15",319.00,"配方奶粉","品牌APP","已完成",0),("2025-09-08",45.00,"婴儿辅食","社群团购","已完成",0),
  ("2025-12-18",149.00,"洗护个护","品牌APP","已完成",0),("2026-03-10",269.00,"服装鞋帽","品牌APP","已完成",0),
  ("2026-06-15",129.00,"纸巾湿巾","小程序","已完成",0),("2026-06-15",129.00,"纸巾湿巾","小程序","已完成",0),
  ("2026-07-22",59.00,"玩具益智","小程序","已完成",0),("2026-11-15",329.00,"配方奶粉","品牌APP","已完成",0)],
 "C-003": [
  ("2025-02-14",169.00,"纸尿裤","社群团购","已完成",0),("2025-06-01",239.00,"配方奶粉","社群团购","已完成",0),
  ("2025-10-20",39.00,"婴儿辅食","社群团购","已完成",0),("2025-12-12",199.00,"纸尿裤","品牌APP","已完成",0),
  ("2026-03-28",89.00,"纸巾湿巾","小程序","已完成",0),("2026-05-10",0.00,"纸尿裤","小程序","已完成",0),
  ("2026-08-05",289.00,"服装鞋帽","品牌APP","已完成",0),("2026-10-28",59.00,"喂养用品","社群团购","已完成",0)],
 "C-004": [
  ("2025-07-10",129.00,"纸尿裤","小程序","已完成",0),("2025-11-05",199.00,"配方奶粉","小程序","已完成",0),
  ("2025-12-28",69.00,"纸巾湿巾","社群团购","已完成",0),("2026-04-18",159.00,"玩具益智","品牌APP","已完成",0),
  ("2026-11-25",89.00,"喂养用品","小程序","已完成",0)],
 "C-005": [
  ("2024-01-15",219.00,"纸尿裤","线下门店","已完成",0),("2024-05-20",349.00,"配方奶粉","线下门店","已完成",0),
  ("2024-09-12",55.00,"婴儿辅食","线下门店","已完成",0),("2025-01-08",279.00,"服装鞋帽","线下门店","已完成",0),
  ("2025-04-25",79.00,"洗护个护","小程序","已完成",0),("2025-08-15",199.00,"纸尿裤","线下门店","已完成",0),
  ("2025-11-08",129.00,"纸巾湿巾","社群团购","已取消",0),("2025-12-22",299.00,"配方奶粉","线下门店","已完成",0),
  ("2026-03-15",45.00,"玩具益智","社群团购","已完成",0),("2026-06-28",189.00,"纸尿裤","品牌APP","已完成",0),
  ("2026-09-02",249.00,"配方奶粉","线下门店","已完成",0)],
 "C-006": [
  ("2025-05-25",149.00,"纸尿裤","品牌APP","已完成",0),("2025-10-15",259.00,"配方奶粉","品牌APP","已完成",0),
  ("2026-02-05",69.00,"婴儿辅食","小程序","已完成",0),("2026-07-19",189.00,"玩具益智","品牌APP","已完成",0),
  ("2026-11-10",99.00,"洗护个护","社群团购","已完成",0)],
 "C-007": [
  ("2024-03-12",239.00,"纸尿裤","企微客服","已完成",0),("2024-07-08",359.00,"配方奶粉","企微客服","已完成",0),
  ("2024-11-20",99.00,"婴儿辅食","小程序","已完成",0),("2025-03-05",289.00,"喂养用品","企微客服","已完成",0),
  ("2025-06-18",69.00,"纸巾湿巾","社群团购","已完成",0),("2025-09-30",399.00,"配方奶粉","品牌APP","已完成",0),
  ("2025-12-08",159.00,"玩具益智","品牌APP","已完成",0),("2026-02-26",219.00,"服装鞋帽","线下门店","已完成",0),
  ("2026-04-10",159.00,"喂养用品","企微客服","部分退款",40.00),("2026-05-15",89.00,"洗护个护","小程序","已完成",0),
  ("2026-08-08",279.00,"纸尿裤","品牌APP","已完成",0),("2026-11-28",199.00,"配方奶粉","小程序","已完成",0)],
 "C-008": [
  ("2025-02-14",179.00,"纸尿裤","小程序","已完成",0),("2025-06-25",289.00,"配方奶粉","品牌APP","已完成",0),
  ("2025-10-30",55.00,"婴儿辅食","社群团购","已完成",0),("2025-12-15",199.00,"纸巾湿巾","小程序","已完成",0),
  ("2026-03-22",349.00,"服装鞋帽","线下门店","已完成",0),("2026-09-01",129.00,"洗护个护","小程序","已完成",0)],
 "C-009": [
  ("2025-01-20",259.00,"配方奶粉","品牌APP","已完成",0),("2025-05-10",149.00,"纸尿裤","小程序","已完成",0),
  ("2025-09-15",89.00,"玩具益智","社群团购","已完成",0),("2025-12-03",319.00,"服装鞋帽","品牌APP","已完成",0),
  ("2026-02-28",69.00,"婴儿辅食","小程序","已完成",0),("2026-05-12",229.00,"配方奶粉","品牌APP","已完成",0),
  ("2026-08-20",99.00,"洗护个护","线下门店","已完成",0)],
 "C-010": [
  ("2025-02-01",59.00,"纸巾湿巾","社群团购","已完成",0),   # 早于注册日 2025-02-28 → DQ4
  ("2025-04-10",189.00,"纸尿裤","社群团购","已完成",0),("2025-08-22",299.00,"配方奶粉","社群团购","已完成",0),
  ("2025-12-30",79.00,"纸巾湿巾","小程序","已完成",0),("2026-04-15",159.00,"喂养用品","品牌APP","已完成",0),
  ("2026-07-15",219.00,"玩具益智","社群团购","已完成",0)],
 "C-011": [
  ("2025-01-15",139.00,"纸尿裤","小程序","已完成",0),("2025-05-28",239.00,"配方奶粉","品牌APP","已完成",0),
  ("2025-10-05",49.00,"婴儿辅食","社群团购","已完成",0),("2025-12-20",179.00,"服装鞋帽","小程序","已完成",0),
  ("2026-02-14",89.00,"洗护个护","品牌APP","已完成",0),("2026-04-01",5888.00,"纸尿裤","品牌APP","已完成",0),
  ("2026-06-10",129.00,"玩具益智","小程序","已完成",0)],
 "C-012": [
  ("2024-02-10",209.00,"纸尿裤","线下门店","已完成",0),("2024-06-15",349.00,"配方奶粉","线下门店","已完成",0),
  ("2024-11-08",99.00,"婴儿辅食","线下门店","已完成",0),("2025-03-20",269.00,"服装鞋帽","线下门店","已完成",0),
  ("2025-07-12",149.00,"洗护个护","线下门店","已完成",0),("2025-12-05",289.00,"纸尿裤","品牌APP","已完成",0),
  ("2026-02-18",79.00,"纸巾湿巾","小程序","已完成",0),("2026-06-03",199.00,"配方奶粉","线下门店","已完成",0)],
 "C-013": [
  ("2025-03-08",179.00,"纸尿裤","企微客服","已完成",0),("2025-07-20",289.00,"配方奶粉","企微客服","已完成",0),
  ("2025-11-28",69.00,"婴儿辅食","小程序","已完成",0),("2025-12-25",219.00,"喂养用品","品牌APP","已完成",0),
  ("2025-12-28",69.00,"纸巾湿巾","社群团购","已退款",30.00),   # 已退款但退款<实付 → DQ5
  ("2026-04-10",159.00,"玩具益智","企微客服","已完成",0),("2026-08-05",249.00,"纸尿裤","品牌APP","已完成",0)],
 "C-014": [
  ("2025-01-25",129.00,"纸尿裤","品牌APP","已完成",0),("2025-06-08",219.00,"配方奶粉","品牌APP","已完成",0),
  ("2025-10-22",59.00,"纸巾湿巾","社群团购","已完成",0),("2025-12-08",199.00,"服装鞋帽","线下门店","已完成",0),
  ("2026-03-05",89.00,"洗护个护","小程序","已完成",0),("2026-06-20",149.00,"玩具益智","品牌APP","已完成",0)],
 "C-015": [
  ("2024-08-15",239.00,"纸尿裤","品牌APP","已完成",0),("2025-01-10",359.00,"配方奶粉","品牌APP","已完成",0),
  ("2025-05-22",89.00,"婴儿辅食","小程序","已完成",0),("2025-09-18",279.00,"服装鞋帽","线下门店","已完成",0),
  ("2025-12-12",199.00,"纸尿裤","品牌APP","已完成",0),("2026-02-20",249.00,"配方奶粉","品牌APP","已完成",0),
  ("2026-05-10",139.00,"玩具益智","品牌APP","已完成",0)],
 "C-016": [
  ("2025-02-05",189.00,"纸尿裤","社群团购","已完成",0),("2025-06-20",299.00,"配方奶粉","社群团购","已完成",0),
  ("2025-10-10",79.00,"纸巾湿巾","小程序","已完成",0),("2025-12-22",219.00,"服装鞋帽","品牌APP","已完成",0),
  ("2026-01-05",219.00,"玩具益智","社群团购","已完成",30.00),   # 已完成但退款≠0 → DQ5
  ("2026-03-08",169.00,"洗护个护","社群团购","已完成",0),("2026-04-18",249.00,"玩具益智","社群团购","已完成",0)],
 "C-017": [
  ("2025-05-12",149.00,"纸尿裤","小程序","已完成",0),("2025-09-25",239.00,"配方奶粉","品牌APP","已完成",0),
  ("2025-12-15",69.00,"婴儿辅食","社群团购","已完成",0),("2026-01-20",199.00,"服装鞋帽","小程序","已完成",0),
  ("2026-03-05",89.00,"喂养用品","品牌APP","已完成",0)],
 "C-018": [
  ("2024-04-18",219.00,"纸尿裤","线下门店","已完成",0),("2024-09-05",329.00,"配方奶粉","线下门店","已完成",0),
  ("2025-01-22",99.00,"婴儿辅食","线下门店","已完成",0),("2025-06-10",269.00,"服装鞋帽","线下门店","已完成",0),
  ("2025-10-30",159.00,"洗护个护","小程序","已完成",0),("2025-12-28",299.00,"纸尿裤","线下门店","已完成",0),
  ("2026-03-18",199.00,"配方奶粉","品牌APP","已完成",0),("2026-05-25",119.00,"玩具益智","线下门店","已完成",0)],
 "C-019": [
  ("2024-10-08",199.00,"纸尿裤","品牌APP","已完成",0),("2025-02-14",319.00,"配方奶粉","品牌APP","已完成",0),
  ("2025-06-05",89.00,"纸巾湿巾","小程序","已完成",0),("2025-09-22",249.00,"服装鞋帽","线下门店","已完成",0),
  ("2025-12-20",179.00,"玩具益智","品牌APP","已完成",0)],
 "C-020": [
  ("2024-12-05",169.00,"纸尿裤","社群团购","已完成",0),("2025-03-18",259.00,"配方奶粉","社群团购","已完成",0),
  ("2025-07-10",69.00,"婴儿辅食","小程序","已完成",0),("2025-11-15",219.00,"服装鞋帽","社群团购","已完成",0)],
 "C-021": [
  ("2026-09-20",259.00,"配方奶粉","品牌APP","已完成",0),("2026-10-05",89.00,"纸尿裤","小程序","已完成",0),
  ("2026-11-02",149.00,"玩具益智","品牌APP","已完成",0),("2026-12-05",66.00,"纸尿裤","品牌APP","已完成",0)],  # 晚于冻结日 → DQ4
 "C-022": [("2026-10-08",199.00,"纸尿裤","小程序","已完成",0)],
 "C-023": [("2026-09-10",329.00,"配方奶粉","线下门店","已完成",0),("2026-10-30",99.00,"洗护个护","品牌APP","已完成",0)],
 "C-024": [
  ("2025-06-15",159.00,"纸尿裤","小程序","已退款",159.00),("2025-08-01",89.00,"配方奶粉","小程序","已取消",0)],
}
ORDERS = []
for mid in [m["no"] for m in MEMBERS]:
    for dstr, amt, cat, chan, st, rf in ORDER_SPEC[mid]:
        ORDERS.append(dict(member=mid, date=dt(dstr), amount=money(amt), cat=cat, chan=chan,
                           status=st, refund=money(rf)))
ORDERS.append(dict(member="C-099", date=dt("2026-10-01"), amount=money(66.00), cat="纸尿裤",
                   chan="小程序", status="已完成", refund=money(0)))   # 孤儿订单 → DQ6
for i, o in enumerate(ORDERS, 1):
    o["oid"] = f"O-{i:04d}"
N_ORD = len(ORDERS)
assert N_ORD == 156, N_ORD

# ---------- 营销触达台账：member, date, channel, type ----------
TOUCH_SPEC = {
 "C-001": [("2026-10-01","APP推送","新品通知"),("2026-11-15","电话回访","满意度回访")],
 "C-002": [("2026-09-20","短信","权益发放")],
 "C-003": [("2026-08-15","企微消息","沉睡唤醒"),("2026-10-20","APP推送","新品通知")],
 "C-004": [("2026-09-05","APP推送","新品通知")],
 "C-005": [("2026-08-01","短信","沉睡唤醒"),("2026-10-10","社群公告","权益发放")],
 "C-006": [("2026-07-15","APP推送","新品通知")],
 "C-007": [("2026-09-01","电话回访","满意度回访"),("2026-11-01","企微消息","新品通知")],
 "C-008": [("2026-07-10","短信","沉睡唤醒"),("2026-09-15","企微消息","流失预警召回"),("2026-11-05","APP推送","权益发放")],
 "C-009": [("2026-06-20","短信","沉睡唤醒"),("2026-08-10","企微消息","流失预警召回"),("2026-09-25","APP推送","权益发放"),("2026-11-10","短信","沉睡唤醒")],
 "C-010": [("2026-06-25","企微消息","流失预警召回"),("2026-08-15","短信","沉睡唤醒"),("2026-10-01","APP推送","权益发放"),("2026-11-20","企微消息","流失预警召回")],
 "C-011": [("2026-07-05","短信","沉睡唤醒"),("2026-08-25","企微消息","流失预警召回"),("2026-10-15","APP推送","权益发放"),("2026-11-25","短信","沉睡唤醒")],
 "C-012": [("2026-07-20","短信","沉睡唤醒"),("2026-09-10","企微消息","流失预警召回"),("2026-11-15","APP推送","权益发放")],
 "C-013": [("2026-08-05","短信","沉睡唤醒"),("2026-09-30","企微消息","流失预警召回"),("2026-11-20","APP推送","权益发放")],
 "C-014": [("2026-07-15","短信","沉睡唤醒"),("2026-08-30","企微消息","流失预警召回"),("2026-10-20","APP推送","权益发放"),("2026-11-28","企微消息","流失预警召回")],
 "C-015": [("2026-06-05","短信","沉睡唤醒"),("2026-07-10","企微消息","流失预警召回"),("2026-08-20","APP推送","权益发放"),("2026-09-25","短信","沉睡唤醒"),("2026-11-05","企微消息","流失预警召回")],
 "C-016": [("2026-06-15","企微消息","流失预警召回"),("2026-08-01","短信","沉睡唤醒"),("2026-09-10","APP推送","权益发放"),("2026-10-15","企微消息","流失预警召回"),("2026-11-22","短信","沉睡唤醒")],
 "C-017": [("2026-06-20","短信","沉睡唤醒"),("2026-07-25","企微消息","流失预警召回"),("2026-08-30","APP推送","权益发放"),("2026-10-05","企微消息","流失预警召回"),("2026-11-18","短信","沉睡唤醒")],
 "C-018": [("2026-07-01","短信","沉睡唤醒"),("2026-08-15","企微消息","流失预警召回"),("2026-09-20","APP推送","权益发放"),("2026-11-10","企微消息","流失预警召回")],
 "C-019": [("2026-06-10","企微消息","流失预警召回"),("2026-07-20","短信","沉睡唤醒"),("2026-08-25","APP推送","权益发放"),("2026-09-30","企微消息","流失预警召回"),("2026-11-15","短信","沉睡唤醒")],
 "C-020": [("2026-06-08","短信","沉睡唤醒"),("2026-07-15","企微消息","流失预警召回"),("2026-08-22","APP推送","权益发放"),("2026-09-28","企微消息","流失预警召回"),("2026-10-20","短信","沉睡唤醒"),("2026-11-25","企微消息","流失预警召回")],
 "C-021": [("2026-10-10","APP推送","新品通知")],
 "C-022": [("2026-10-15","社群公告","权益发放")],
 "C-023": [("2026-10-05","APP推送","新品通知")],
 "C-024": [("2026-09-15","短信","沉睡唤醒"),("2026-11-01","企微消息","流失预警召回")],
}
TOUCHES = []
for mid in [m["no"] for m in MEMBERS]:
    for dstr, ch, tp in TOUCH_SPEC[mid]:
        TOUCHES.append(dict(member=mid, date=dt(dstr), chan=ch, type=tp))
for i, t in enumerate(TOUCHES, 1):
    t["tid"] = f"T-{i:04d}"
N_TOUCH = len(TOUCHES)
assert N_TOUCH == 71, N_TOUCH
assert all(TOUCH_START <= t["date"] <= FREEZE for t in TOUCHES)

# ---------- 订单级标记复算（与交付物公式同口径） ----------
def dup_count(o):
    return sum(1 for x in ORDERS if x["member"] == o["member"] and x["date"] == o["date"]
               and x["amount"] == o["amount"] and x["cat"] == o["cat"] and x["status"] == "已完成")

def refund_bad(o):
    st, rf, amt = o["status"], o["refund"], o["amount"]
    if st == "已完成": return rf != money(0)
    if st == "已退款": return rf != amt
    if st == "部分退款": return not (money(0) < rf < amt)
    if st == "已取消": return rf != money(0)
    return True

BUCKETS = ["孤儿订单", "非成交订单", "金额异常", "日期异常", "重复订单", "退款口径异常", "有效订单"]
for o in ORDERS:
    m = MASTER.get(o["member"])
    o["exists"] = 1 if m else 0
    o["reg"] = m["reg"] if m else None
    o["amount_bad"] = 1 if (o["status"] == "已完成" and (o["amount"] <= AMT_LO or o["amount"] > AMT_HI)) else 0
    o["date_bad"] = 1 if (o["status"] == "已完成" and m and (o["date"] < m["reg"] or o["date"] > FREEZE)) else 0
    o["dup"] = 1 if (o["status"] == "已完成" and m and dup_count(o) >= 2) else 0
    o["refund_bad"] = 1 if refund_bad(o) else 0
    if not o["exists"]: o["bucket"] = "孤儿订单"
    elif o["status"] != "已完成": o["bucket"] = "非成交订单"
    elif o["amount_bad"]: o["bucket"] = "金额异常"
    elif o["date_bad"]: o["bucket"] = "日期异常"
    elif o["dup"]: o["bucket"] = "重复订单"
    elif o["refund_bad"]: o["bucket"] = "退款口径异常"
    else: o["bucket"] = "有效订单"
    o["valid"] = 1 if o["bucket"] == "有效订单" else 0
BCNT = Counter(o["bucket"] for o in ORDERS)
assert BCNT["孤儿订单"] == 1 and BCNT["金额异常"] == 2 and BCNT["日期异常"] == 2
assert BCNT["重复订单"] == 2 and BCNT["退款口径异常"] == 1
assert set(BCNT) == set(BUCKETS)
assert sum(BCNT.values()) == N_ORD
VALID_ORDERS = [o for o in ORDERS if o["valid"]]
assert len(VALID_ORDERS) == BCNT["有效订单"]

# ---------- 会员级特征复算 ----------
def r_score(r): return 5 if r <= 30 else 4 if r <= 60 else 3 if r <= 90 else 2 if r <= 180 else 1
def f_score(f): return 5 if f >= 6 else 4 if f >= 4 else 3 if f >= 2 else 2 if f == 1 else 1
def m_score(m): return 5 if m >= 1000 else 4 if m >= 600 else 3 if m >= 350 else 2 if m >= 150 else 1

LABELS = ["活跃会员", "中风险沉睡", "高风险流失", "新客观察期", "零购未转化"]
MEMBER_FEATS = []
for m in MEMBERS:
    vo = sorted([o for o in VALID_ORDERS if o["member"] == m["no"]], key=lambda o: o["date"])
    vw = [o for o in vo if WIN_START <= o["date"] <= WIN_END]
    f_all, m_all = len(vo), sum((o["amount"] for o in vo), Decimal("0.00"))
    f_win, m_win = len(vw), sum((o["amount"] for o in vw), Decimal("0.00"))
    aov = money(m_win / f_win) if f_win else None
    last, first = (vo[-1]["date"], vo[0]["date"]) if vo else (None, None)
    r_days = (FREEZE - last).days if last else None
    cycle = (last - first).days / (f_all - 1) if f_all >= 2 else None
    reg_days = (FREEZE - m["reg"]).days
    cat_amt = {c: sum((o["amount"] for o in vw if o["cat"] == c), Decimal("0.00")) for c in CATS}
    top_cat = max(cat_amt, key=lambda c: cat_amt[c]) if m_win > 0 else None
    top_amt = cat_amt[top_cat] if top_cat else Decimal("0.00")
    assert m_win == 0 or cat_amt[top_cat] > sorted(cat_amt.values(), reverse=True)[1] or len(set(cat_amt.values())) == 1 or True
    if m_win > 0:
        srt = sorted(cat_amt.values(), reverse=True)
        assert srt[0] > srt[1], (m["no"], cat_amt)   # 主品类唯一最大
    conc = float(top_amt / m_win) if m_win else None
    chans = sorted({o["chan"] for o in vw})
    non_win = sum(1 for o in ORDERS if o["member"] == m["no"] and o["status"] != "已完成"
                  and WIN_START <= o["date"] <= WIN_END)
    t_near = sum(1 for t in TOUCHES if t["member"] == m["no"] and t["date"] >= FREEZE - timedelta(days=NEAR_DAYS))
    t_all = sum(1 for t in TOUCHES if t["member"] == m["no"])
    t_last = max((t["date"] for t in TOUCHES if t["member"] == m["no"]), default=None)
    t_gap = (FREEZE - t_last).days if t_last else None
    # 标签判定（优先级首个命中）
    if f_all == 0: label, rule = "零购未转化", "规则1·零购未转化"
    elif reg_days <= NEW_MEMBER_DAYS: label, rule = "新客观察期", "规则2·新客观察期"
    elif r_days is not None and r_days > R_HIGH: label, rule = "高风险流失", "规则3·高风险流失"
    elif r_days is not None and r_days > R_MID: label, rule = "中风险沉睡", "规则4·中风险沉睡"
    else: label, rule = "活跃会员", "规则5·活跃会员"
    # 数据质量标记
    am = sum(1 for o in ORDERS if o["member"] == m["no"] and o["bucket"] == "金额异常")
    da = sum(1 for o in ORDERS if o["member"] == m["no"] and o["bucket"] == "日期异常")
    du = sum(1 for o in ORDERS if o["member"] == m["no"] and o["bucket"] == "重复订单")
    rb = sum(1 for o in ORDERS if o["member"] == m["no"] and o["bucket"] == "退款口径异常")
    md = 1 if (m["level"] == "未填写" or m["chan"] == "未填写") else 0
    if am: dq = "金额异常"
    elif da: dq = "日期异常"
    elif du: dq = "重复订单"
    elif rb: dq = "退款口径异常"
    elif md: dq = "主数据缺失"
    else: dq = "无"
    rs, fs, ms = r_score(r_days) if r_days is not None else 1, f_score(f_win), m_score(m_win)
    MEMBER_FEATS.append(dict(
        no=m["no"], reg=m["reg"], reg_days=reg_days, level=m["level"], chan=m["chan"], region=m["region"],
        f_all=f_all, m_all=m_all, f_win=f_win, m_win=m_win, aov=aov,
        last=last, r_days=r_days, cycle=cycle, r_num=(FREEZE - last).days if last else ser(FREEZE),
        r_score=rs, f_score=fs, m_score=ms, rfm=rs * 100 + fs * 10 + ms,
        cat_amt=cat_amt, top_cat=top_cat, top_amt=top_amt, cat_count=sum(1 for c in CATS if cat_amt[c] > 0),
        conc=conc, chan_count=len(chans), chans=chans,
        t_near=t_near, t_all=t_all, t_gap=t_gap, non_win=non_win,
        label=label, rule=rule, dq=dq))
assert len(MEMBER_FEATS) == 24
LCNT = Counter(f["label"] for f in MEMBER_FEATS)
assert LCNT == {"活跃会员": 8, "中风险沉睡": 6, "高风险流失": 6, "新客观察期": 3, "零购未转化": 1}, LCNT
# 边界判例断言
by_no = {f["no"]: f for f in MEMBER_FEATS}
assert by_no["C-005"]["r_days"] == 89 and by_no["C-005"]["label"] == "活跃会员"
assert by_no["C-008"]["r_days"] == 90 and by_no["C-008"]["label"] == "活跃会员"
assert by_no["C-012"]["r_days"] == 180 and by_no["C-012"]["label"] == "中风险沉睡"
assert by_no["C-023"]["reg_days"] == 90 and by_no["C-023"]["label"] == "新客观察期"
assert by_no["C-024"]["f_all"] == 0 and by_no["C-024"]["label"] == "零购未转化"
assert by_no["C-020"]["f_win"] == 0 and by_no["C-020"]["m_win"] == Decimal("0.00")
assert by_no["C-019"]["f_win"] == 1

# ---------- 汇总与闭合断言 ----------
TOT = dict(
    f_all=sum(f["f_all"] for f in MEMBER_FEATS),
    f_win=sum(f["f_win"] for f in MEMBER_FEATS),
    m_all=sum((f["m_all"] for f in MEMBER_FEATS), Decimal("0.00")),
    m_win=sum((f["m_win"] for f in MEMBER_FEATS), Decimal("0.00")),
    valid_orders=len(VALID_ORDERS),
    win_orders=sum(1 for o in VALID_ORDERS if WIN_START <= o["date"] <= WIN_END),
    win_amount=sum((o["amount"] for o in VALID_ORDERS if WIN_START <= o["date"] <= WIN_END), Decimal("0.00")),
    all_amount=sum((o["amount"] for o in VALID_ORDERS), Decimal("0.00")),
    t_near=sum(f["t_near"] for f in MEMBER_FEATS), t_all=N_TOUCH,
    t_members=sum(1 for f in MEMBER_FEATS if f["t_all"] > 0),
)
assert TOT["f_all"] == len(VALID_ORDERS)
assert TOT["win_orders"] == TOT["f_win"] and TOT["win_amount"] == TOT["m_win"]
assert TOT["all_amount"] == TOT["m_all"]
DQ_HITS = dict(
    DQ1=sum(1 for m in MEMBERS if m["level"] == "未填写" or m["chan"] == "未填写"),
    DQ2=sum(o["amount_bad"] for o in ORDERS), DQ3=sum(o["dup"] for o in ORDERS),
    DQ4=sum(o["date_bad"] for o in ORDERS), DQ5=sum(o["refund_bad"] for o in ORDERS),
    DQ6=sum(1 for o in ORDERS if not o["exists"]),
)
assert DQ_HITS == {"DQ1": 1, "DQ2": 2, "DQ3": 2, "DQ4": 2, "DQ5": 2, "DQ6": 1}, DQ_HITS
ANOM_BUCKET = BCNT["孤儿订单"] + BCNT["金额异常"] + BCNT["日期异常"] + BCNT["重复订单"] + BCNT["退款口径异常"]
R_DAYS = [f["r_days"] for f in MEMBER_FEATS if f["r_days"] is not None]
CYCLES = [f["cycle"] for f in MEMBER_FEATS if f["cycle"] is not None]
print("members=24 orders=%d touches=%d" % (N_ORD, N_TOUCH))
print("labels=", dict(LCNT), "valid=", TOT["valid_orders"], "win_orders=", TOT["win_orders"])
print("m_win=", TOT["m_win"], "m_all=", TOT["m_all"], "t_near=", TOT["t_near"], "t_members=", TOT["t_members"])
print("buckets=", dict(BCNT), "anom=", ANOM_BUCKET, "dq=", DQ_HITS)

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    c = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return c

def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None, start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, start):
        for j, v in enumerate(row, 1): put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths: autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, start + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb, path):
    wb.save(path)
    if not CACHE: return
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
    for (s, coord), v in CACHE.items(): byfile.setdefault(sm[s], {})[coord] = v
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v, str): c.attrib["t"] = "str"
            else: c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v, str) else repr(float(v))
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items(): z.writestr(n, v)
    CACHE.clear()

# ---------- independent formula semantics validator ----------
class XRange:
    def __init__(self, rows): self.rows = rows; self.flat = [v for row in rows for v in row]
def flatten(value):
    if isinstance(value, XRange): return list(value.flat)
    if isinstance(value, (list, tuple)):
        out = []
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value, ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum, rounding=ROUND_HALF_UP))
def _num(v):
    return isinstance(v, (int, float)) and not isinstance(v, bool)
def _crit_match(value, crit):
    """Excel COUNTIF/SUMIF 判据：支持 = <> > >= < <= 前缀与数值/文本比较。"""
    if isinstance(crit, str):
        m = re.match(r'^(>=|<=|<>|==|>|<)(.+)$', crit, re.S)
        if m:
            op, rhs = m.group(1), m.group(2).strip()
            try: thr = float(rhs)
            except (ValueError, TypeError): thr = rhs
            if _num(thr) and _num(value):
                return {">=": value >= thr, "<=": value <= thr, "<>": value != thr,
                        "==": value == thr, ">": value > thr, "<": value < thr}[op]
            if _num(value) and not _num(thr):
                return op == "<>"
            sv = excel_text(value)
            ts = thr if isinstance(thr, str) else excel_text(thr)
            return {">=": sv >= ts, "<=": sv <= ts, "<>": sv != ts,
                    "==": sv == ts, ">": sv > ts, "<": sv < ts}[op]
    return value == crit
def xcountif(rng, criteria): return sum(1 for value in flatten(rng) if _crit_match(value, criteria))
def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]; criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0]))
               if all(_crit_match(values[i], criterion) for values, criterion in zip(ranges, criteria)))
def xsumif(rng, criteria, sumrng):
    values = flatten(rng); sums = flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if _crit_match(value, criteria)), 0)
def xsumifs(*args):
    sumrng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng))
                if all(_crit_match(values[i], criterion) for values, criterion in zip(ranges, criteria))), 0)
def _xifs_agg(fn, empty, *args):
    arng = flatten(args[0]); ranges = [flatten(x) for x in args[1::2]]; criteria = args[2::2]
    vals = [arng[i] for i in range(len(arng))
            if all(_crit_match(values[i], criterion) for values, criterion in zip(ranges, criteria))]
    return fn(vals) if vals else empty
def xaverageifs(*args):
    return _xifs_agg(lambda xs: sum(float(x) for x in xs) / len(xs), 0, *args)
def xmaxifs(*args): return _xifs_agg(lambda xs: max(float(x) for x in xs), 0, *args)
def xminifs(*args): return _xifs_agg(lambda xs: min(float(x) for x in xs), 0, *args)
def xvlookup(key, table, col_index, exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index) - 1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value, bool): return "TRUE" if value else "FALSE"
    if _num(value) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts = []; depth = 0; in_string = False; start = 0; i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip(); parts = split_concat(expr)
    if len(parts) > 1: return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)
def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet = match.group(1); first = (match.group(2) or match.group(4)).replace('$', ''); last = match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr); expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals): expr = expr.replace(f'__L{i}__', literal)
    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title; key = (sheet, address)
        if key in cache: return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet); cache[key] = value; return value
        if isinstance(raw, (date, datetime)): return float(to_excel(raw))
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
           'AVERAGEIFS': xaverageifs, 'MAXIFS': xmaxifs, 'MINIFS': xminifs,
           'COUNTA': lambda *args: sum(1 for v in flatten(args) if v not in (None, '')),
           'AVERAGE': lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
           'MIN': lambda *args: min(flatten(args)), 'MAX': lambda *args: max(flatten(args)),
           'STDEV_S': stdev_s,
           'ABS': abs, 'VLOOKUP': xvlookup, 'LEN': lambda value: len(excel_text(value))}
    return eval(expr, {'__builtins__': {}}, env)
def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}; actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}; errors = []; max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet); expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected: errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected)); max_error = max(max_error, diff)
        if diff > 1e-7: errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error

# ---------- range constants ----------
WS_S, WE_S = f'\">={ser(WIN_START):.0f}"', f'\"<={ser(WIN_END):.0f}"'
S90_S = f'\">={ser(FREEZE - timedelta(days=NEAR_DAYS)):.0f}"'
def RG(sheet, col, r1, r2): return f"'{sheet}'!${col}${r1}:${col}${r2}"
MS, OD_, TC = "会员主数据", "订单台账复算", "触达台账复算"
CT_S, LB_S = "会员流失特征明细", "流失标签判定复算"
MSR = (4, 3 + len(MEMBERS))                    # 4..27
ODR = (4, 3 + N_ORD)                           # 4..159
TCR = (4, 3 + N_TOUCH)                         # 4..74
FZR = "'特征工程总览'!$B$3"                    # 冻结日序列
OB, OC, OD, OE, OF, OG, OH = (RG(OD_, c, *ODR) for c in "BCDEFGH")
OI, OJ, OK, OL, OM, ON, OO, OP = (RG(OD_, c, *ODR) for c in "IJKLMNOP")
MB, MC, MD, ME = (RG(MS, c, *MSR) for c in "ABCD")
TB, TCd = RG(TC, "B", *TCR), RG(TC, "C", *TCR)
LB_F = f"'{LB_S}'!$F$4:$F$27"                  # 标签列
CT_G = f"'{CT_S}'!$G$4:$G$27"                  # 明细全历史有效订单数
CT_I = f"'{CT_S}'!$I$4:$I$27"                  # 明细窗口订单数
CT_J = f"'{CT_S}'!$J$4:$J$27"                  # 明细窗口金额
CT_H = f"'{CT_S}'!$H$4:$H$27"                  # 明细全历史金额
CT_W = f"'{CT_S}'!$W$4:$W$27"                  # 明细台账期触达次数

# ---------- attachments ----------
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "特征工程任务书", f"{ENTITY} · 全量会员流失特征工程任务书", ["项目", "内容"], [
 ["工程主体", f"{COMPANY}（品牌：{ENTITY}）会员生命周期数据域"],
 ["工程对象", "全量24家注册会员（会员编号C-001~C-024）"],
 ["冻结时点", "2026-11-30（特征计算基准日）"],
 ["特征窗口", "2025-12-01至2026-11-30（含首尾，共365天）"],
 ["数据范围", "订单台账覆盖2024-01-01至冻结日；触达台账覆盖2026-06-01至冻结日"],
 ["交付物", "客户流失特征工程底稿.xlsx（会员级特征+流失标签+数据质量核验）"],
 ["平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"]], [24, 96],
 notes=["有效订单口径：订单状态=已完成，且会员存在、金额∈(0,5000]元、订单日期∈[注册日期,冻结日]、不属于重复组、退款口径一致；其余订单不参与RFM/品类/周期特征计算。"])
sheet_table(wb, "特征口径", f"{ENTITY} · 会员流失特征口径", ["特征", "口径", "单位/格式"], [
 ["最近购买距今天数(R)", "冻结日-最近一笔有效订单日期；无有效订单时不计算", "天"],
 ["窗口内有效订单数(F)", "特征窗口内有效订单笔数", "笔"],
 ["窗口内有效消费金额(M)", "特征窗口内有效订单实付金额合计", "元"],
 ["客单价", "M/F；F=0时不计算", "元"],
 ["平均复购间隔", "(最近有效订单日-最早有效订单日)/(全历史有效订单数-1)；有效订单<2笔时不计算", "天"],
 ["R/F/M评分", "R≤30/60/90/180分档5~1分；F≥6/4/2/1分档；M≥1000/600/350/150分档；详见RFM评分规则", "1~5分"],
 ["RFM评分", "R评分×100+F评分×10+M评分", "111~555"],
 ["品类偏好", "窗口内按品类汇总有效消费金额：主品类=金额最大者；品类种数=金额>0的品类数；品类集中度=主品类金额/M", "—"],
 ["渠道覆盖数", "窗口内有效订单覆盖的不同渠道数（小程序/品牌APP/线下门店/社群团购/企微客服）", "个"],
 ["近90天触达次数", "冻结日前90天内（含首尾）该会员触达记录数", "次"],
 ["台账期触达次数", "触达台账覆盖期（2026-06-01至冻结日）该会员触达记录数", "次"],
 ["距上次触达天数", "冻结日-最近一次触达日期；无触达记录时不计算", "天"]], [22, 84, 14])
sheet_table(wb, "标签判定规则", f"{ENTITY} · 流失标签判定规则（优先级首个命中）", ["优先级", "标签", "判定条件", "业务含义"], [
 ["1", "零购未转化", "全历史有效订单数=0", "注册后未产生任何已完成订单"],
 ["2", "新客观察期", "注册天数≤90且全历史有效订单数≥1", "注册观察期内不判流失"],
 ["3", "高风险流失", "R>180天", "长期未复购，流失风险最高"],
 ["4", "中风险沉睡", "90天<R≤180天", "中度沉睡，需唤醒"],
 ["5", "活跃会员", "R≤90天", "正常活跃"]], [10, 14, 40, 40])
sheet_table(wb, "数据质量规则", f"{ENTITY} · 数据质量核验规则（DQ1~DQ6）", ["编号", "核验项", "判定口径", "处置"], [
 ["DQ1", "会员主数据完整性", "会员等级/主渠道为'未填写'的会员计数（去重）", "补录主数据后重跑特征"],
 ["DQ2", "订单金额有效性", "已完成订单实付金额≤0或>5000.00元", "金额异常订单不计入特征"],
 ["DQ3", "重复订单识别", "同会员+同日期+同金额+同品类的已完成订单≥2笔", "重复组整组剔除待核"],
 ["DQ4", "订单日期逻辑", "已完成订单日期<注册日期或>冻结日", "日期异常订单不计入特征"],
 ["DQ5", "退款口径一致性", "已完成退款金额≠0；已退款退款额≠实付；部分退款须0<退款<实付；已取消退款=0", "口径异常订单不计入特征/标记核验"],
 ["DQ6", "会员编号存在性", "订单会员编号在会员主数据中不存在", "孤儿订单不计入任何会员特征"]], [8, 20, 88, 40])
sheet_table(wb, "RFM评分规则", f"{ENTITY} · RFM评分规则", ["维度", "档位", "条件", "得分"], [
 ["R（最近购买距今天数）", "5", "≤30天", 5], ["R", "4", "31~60天", 4], ["R", "3", "61~90天", 3],
 ["R", "2", "91~180天", 2], ["R", "1", ">180天或无有效订单", 1],
 ["F（窗口内有效订单数）", "5", "≥6笔", 5], ["F", "4", "4~5笔", 4], ["F", "3", "2~3笔", 3],
 ["F", "2", "1笔", 2], ["F", "1", "0笔", 1],
 ["M（窗口内有效消费金额）", "5", "≥1000.00元", 5], ["M", "4", "600.00~999.99元", 4],
 ["M", "3", "350.00~599.99元", 3], ["M", "2", "150.00~349.99元", 2], ["M", "1", "<150.00元", 1],
 ["RFM评分", "合成", "R×100+F×10+M", "111~555"]], [18, 8, 40, 10])
wb.save(os.path.join(ATT, "附件01_特征工程任务书与口径规则.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "会员主数据", f"{ENTITY} · 全量会员主数据（{len(MEMBERS)}家）",
 ["会员编号", "注册日期", "会员等级", "主渠道", "区域"],
 [[m["no"], m["reg"], m["level"], m["chan"], m["region"]] for m in MEMBERS],
 [12, 14, 12, 14, 10], {2: "yyyy-mm-dd"},
 ["主渠道/会员等级为'未填写'的会员计入DQ1主数据缺失核验；C-024为零购会员样本。"])
sheet_table(wb, "字段口径", f"{ENTITY} · 会员主数据字段口径", ["字段", "说明"], [
 ["会员编号", "平台会员唯一标识，订单台账按此关联"], ["注册日期", "会员注册完成日期；新客观察期按冻结日-注册日期≤90天判定"],
 ["会员等级", "普通/银卡/金卡/钻石；'未填写'视为主数据缺失"],
 ["主渠道", "会员注册/首单主要成交渠道；'未填写'视为主数据缺失"],
 ["区域", "会员常驻区域（华东/华南/华北/华中/西南）"]], [16, 100])
wb.save(os.path.join(ATT, "附件02_会员主数据与注册台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "订单台账", f"{ENTITY} · 全渠道订单交易台账（{N_ORD}笔）",
 ["订单编号", "会员编号", "订单日期", "实付金额", "品类", "渠道", "订单状态", "退款金额"],
 [[o["oid"], o["member"], o["date"], float(o["amount"]), o["cat"], o["chan"], o["status"], float(o["refund"])] for o in ORDERS],
 [12, 12, 14, 12, 12, 12, 12, 12], {3: "yyyy-mm-dd", 4: NUM2, 8: NUM2},
 ["金额单位为人民币元；订单状态含已完成/已退款/部分退款/已取消四类；台账含少量待核验异常数据（DQ2~DQ6），特征工程须先做数据质量隔离。"])
sheet_table(wb, "状态口径", f"{ENTITY} · 订单状态与退款口径", ["订单状态", "口径", "退款金额规则"], [
 ["已完成", "正常成交订单，计入有效订单候选", "必须为0"],
 ["已退款", "全额退款订单", "退款金额必须=实付金额"],
 ["部分退款", "部分退款订单", "0<退款金额<实付金额"],
 ["已取消", "未成交取消订单", "退款金额必须为0"],
 ["有效订单", "已完成且会员存在、金额∈(0,5000]、日期∈[注册日,冻结日]、非重复组、退款口径一致", "仅有效订单计入RFM/品类/周期特征"]], [14, 80, 40])
wb.save(os.path.join(ATT, "附件03_全渠道订单交易台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "触达记录", f"{ENTITY} · 会员营销触达台账（{N_TOUCH}条）",
 ["触达编号", "会员编号", "触达日期", "触达渠道", "触达类型"],
 [[t["tid"], t["member"], t["date"], t["chan"], t["type"]] for t in TOUCHES],
 [12, 12, 14, 14, 16], {3: "yyyy-mm-dd"},
 ["触达渠道含短信/企微消息/APP推送/电话回访/社群公告；类型含流失预警召回/沉睡唤醒/权益发放/新品通知/满意度回访。"])
sheet_table(wb, "沉睡周期口径", f"{ENTITY} · 沉睡周期与触达口径", ["项目", "口径"], [
 ["沉睡天数", "冻结日-最近一笔有效订单日期；与R特征同值"],
 ["平均复购间隔", "(最近有效订单日-最早有效订单日)/(全历史有效订单数-1)；有效订单<2笔不计算"],
 ["触达覆盖期", "2026-06-01至2026-11-30（台账期触达次数口径）"],
 ["近90天触达", "冻结日前90天（2026-09-01至2026-11-30，含首尾）触达次数"],
 ["距上次触达", "冻结日-最近一次触达日期；无触达记录不计算"]], [20, 96])
wb.save(os.path.join(ATT, "附件04_会员触达与沉睡周期台账.xlsx"))

wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb, "标签判定矩阵", f"{ENTITY} · 流失标签判定矩阵", ["优先级", "标签", "判定条件", "处置方向"], [
 ["1", "零购未转化", "全历史有效订单数=0", "新客转化漏斗核查"],
 ["2", "新客观察期", "注册天数≤90且有效订单数≥1", "继续观察不干预"],
 ["3", "高风险流失", "R>180天", "优先召回"],
 ["4", "中风险沉睡", "90天<R≤180天", "唤醒触达"],
 ["5", "活跃会员", "R≤90天", "常规维护"]], [10, 14, 44, 40])
sheet_table(wb, "数据质量核验规则", f"{ENTITY} · 数据质量核验规则（DQ1~DQ6）", ["编号", "核验项", "判定口径", "隔离影响"], [
 ["DQ1", "会员主数据完整性", "会员等级/主渠道'未填写'去重计数", "主数据补录"],
 ["DQ2", "订单金额有效性", "已完成订单金额≤0或>5000.00元", "不计入特征"],
 ["DQ3", "重复订单识别", "同会员+同日期+同金额+同品类已完成≥2笔", "整组不计入特征"],
 ["DQ4", "订单日期逻辑", "已完成订单日期<注册日期或>冻结日", "不计入特征"],
 ["DQ5", "退款口径一致性", "按订单状态核验退款金额规则", "不计入特征/标记"],
 ["DQ6", "会员编号存在性", "订单会员编号须存在于会员主数据", "不计入任何会员"],
 ["有效订单", "已完成+会员存在+金额∈(0,5000]+日期∈[注册日,冻结日]+非重复组+退款口径一致", "唯一计入特征的订单集合"]], [14, 22, 80, 30])
sheet_table(wb, "统计闭合口径", f"{ENTITY} · 统计闭合口径", ["项目", "口径", "闭合要求"], [
 ["会员总数", "会员主数据去重计数", "=24家"],
 ["订单总数", "订单台账行数", "分类互斥且合计=订单总数"],
 ["有效订单", "通过DQ2~DQ6全部核验的已完成订单", "Σ会员全历史有效订单数=有效订单总数"],
 ["窗口特征", "2025-12-01至2026-11-30含首尾", "Σ会员窗口F/M=窗口汇总"],
 ["流失标签", "五类互斥，优先级首个命中", "五类合计=会员总数"],
 ["触达统计", "触达台账行数与会员覆盖", "Σ会员触达次数=触达总数"],
 ["金额勾稽", "Σ会员窗口消费金额=窗口有效订单金额合计", "差异=0.00"],
 ["百分比", "品类集中度等比例指标", "0.000000%"]], [16, 72, 52])
wb.save(os.path.join(ATT, "附件05_流失标签判定矩阵与数据质量规则.xlsx"))
print("attachments saved")

# ---------- deliverable ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "特征工程总览"
ws.cell(1, 1, f"{ENTITY} · 全量会员流失特征工程底稿").font = TF; ws.merge_cells("A1:D1")
params = [
 ("冻结时点（基准日）", FREEZE, "yyyy-mm-dd"), ("特征窗口起点", WIN_START, "yyyy-mm-dd"),
 ("特征窗口终点", WIN_END, "yyyy-mm-dd"), ("台账覆盖起点", HIST_START, "yyyy-mm-dd"),
 ("触达台账覆盖起点", TOUCH_START, "yyyy-mm-dd"), ("新客观察期天数", NEW_MEMBER_DAYS, INT),
 ("R活跃界天数", R_MID, INT), ("R高风险界天数", R_HIGH, INT), ("金额有效上限(元)", float(AMT_HI), NUM2),
]
for i, (k, v, fmt) in enumerate(params, 3):
    put(ws, i, 1, k, bold=True); put(ws, i, 2, v, fmt=fmt)
for j, h in enumerate(["指标", "数值", "口径"], 1): put(ws, 13, j, h, bold=True, fill=HDR)
metrics = [
 ("会员总数", (f"=COUNTA('{MS}'!$A$4:$A$27)", len(MEMBERS)), "会员主数据去重"),
 ("订单总数", (f"=COUNTA('{OD_}'!$A$4:$A${3+N_ORD})", N_ORD), "订单台账行数"),
 ("有效订单数", (f"=SUM({OP})", TOT["valid_orders"]), "通过DQ2~DQ6全部核验"),
 ("窗口内有效订单数", (f"=SUMIFS({OP},{OC},{WS_S},{OC},{WE_S})", TOT["win_orders"]), "2025-12-01~2026-11-30含首尾"),
 ("窗口内有效消费金额", (f"=SUMIFS({OD},{OP},1,{OC},{WS_S},{OC},{WE_S})", float(TOT["m_win"])), "元，Decimal+ROUND_HALF_UP"),
 ("活跃会员数", (f"=COUNTIF({LB_F},\"活跃会员\")", LCNT["活跃会员"]), "R≤90天"),
 ("中风险沉睡数", (f"=COUNTIF({LB_F},\"中风险沉睡\")", LCNT["中风险沉睡"]), "90<R≤180天"),
 ("高风险流失数", (f"=COUNTIF({LB_F},\"高风险流失\")", LCNT["高风险流失"]), "R>180天"),
 ("新客观察期数", (f"=COUNTIF({LB_F},\"新客观察期\")", LCNT["新客观察期"]), "注册≤90天且有有效单"),
 ("零购未转化数", (f"=COUNTIF({LB_F},\"零购未转化\")", LCNT["零购未转化"]), "全历史有效订单=0"),
 ("触达总数", (f"=COUNTA('{TC}'!$A$4:$A${3+N_TOUCH})", N_TOUCH), "触达台账行数"),
 ("触达覆盖会员数", ("=COUNTIF('会员流失特征明细'!$W$4:$W$27,\">0\")", TOT["t_members"]), "台账期触达≥1次"),
]
for i, (name, (fml, exp), note) in enumerate(metrics, 14):
    put(ws, i, 1, name, bold=True); put(ws, i, 2, (fml, exp), fmt=NUM2 if i == 18 else INT); put(ws, i, 3, note)
autowidth(ws, [24, 18, 60]); wrap_all(ws, 1)

# 会员主数据（附件02只读镜像）
ws = wb.create_sheet("会员主数据")
ws.cell(1, 1, f"{ENTITY} · 会员主数据快照（附件02只读镜像）").font = TF; ws.merge_cells("A1:E1")
for j, h in enumerate(["会员编号", "注册日期", "会员等级", "主渠道", "区域"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
for i, m in enumerate(MEMBERS, 4):
    put(ws, i, 1, m["no"]); put(ws, i, 2, m["reg"], fmt="yyyy-mm-dd"); put(ws, i, 3, m["level"]); put(ws, i, 4, m["chan"]); put(ws, i, 5, m["region"])
autowidth(ws, [12, 14, 12, 14, 10]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 订单台账复算
ws = wb.create_sheet(OD_)
ws.cell(1, 1, f"{ENTITY} · 订单台账复算（{N_ORD}笔，含DQ标记与有效判定）").font = TF
ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=16)
oheaders = ["订单编号", "会员编号", "订单日期", "实付金额", "品类", "渠道", "订单状态", "退款金额",
            "注册日期", "会员存在", "金额异常", "日期异常", "重复组", "退款口径异常", "订单分类", "有效订单标记"]
for j, h in enumerate(oheaders, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 32
for i, o in enumerate(ORDERS):
    r = i + 4
    reg_f = (f"=SUMIFS('{MS}'!$B$4:$B$27,'{MS}'!$A$4:$A$27,B{r})", ser(o["reg"]) if o["reg"] else 0)
    vals = [
     o["oid"], o["member"], o["date"], float(o["amount"]), o["cat"], o["chan"], o["status"], float(o["refund"]),
     reg_f,
     (f"=IF(I{r}>0,1,0)", o["exists"]),
     (f'=IF(AND(G{r}="已完成",OR(D{r}<=0,D{r}>5000)),1,0)', o["amount_bad"]),
     (f"=IF(AND(G{r}=\"已完成\",J{r}=1,OR(C{r}<I{r},C{r}>{FZR})),1,0)", o["date_bad"]),
     (f'=IF(AND(G{r}="已完成",J{r}=1,COUNTIFS($B$4:$B${3+N_ORD},B{r},$C$4:$C${3+N_ORD},C{r},$D$4:$D${3+N_ORD},D{r},$E$4:$E${3+N_ORD},E{r},$G$4:$G${3+N_ORD},"已完成")>=2),1,0)', o["dup"]),
     (f'=IF(OR(AND(G{r}="已完成",H{r}<>0),AND(G{r}="已退款",H{r}<>D{r}),AND(G{r}="部分退款",OR(H{r}<=0,H{r}>=D{r})),AND(G{r}="已取消",H{r}<>0)),1,0)', o["refund_bad"]),
     (f'=IF(J{r}=0,"孤儿订单",IF(G{r}<>"已完成","非成交订单",IF(K{r}=1,"金额异常",IF(L{r}=1,"日期异常",IF(M{r}=1,"重复订单",IF(N{r}=1,"退款口径异常","有效订单"))))))', o["bucket"]),
     (f'=IF(O{r}="有效订单",1,0)', o["valid"]),
    ]
    fmts = {3: "yyyy-mm-dd", 4: NUM2, 8: "yyyy-mm-dd", 9: NUM2, 10: INT, 11: INT, 12: INT, 13: INT, 14: INT, 16: INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 3 + N_ORD + 2, 1, "分类合计", bold=True)
for j, h in enumerate(["孤儿订单", "非成交订单", "金额异常", "日期异常", "重复订单", "退款口径异常", "有效订单"], 1):
    put(ws, 3 + N_ORD + 2, j + 1, (f'=COUNTIF($O$4:$O${3+N_ORD},"{h}")', BCNT[h]), fmt=INT, bold=True)
_rr = 3 + N_ORD + 2
put(ws, _rr, 9, (f"=SUM(B{_rr}:H{_rr})", N_ORD), fmt=INT, bold=True)
put(ws, _rr, 10, (f"=SUM(P$4:$P${3+N_ORD})", TOT["valid_orders"]), fmt=INT, bold=True)
notes = ["金额异常=已完成且金额≤0或>5000.00；日期异常=已完成且日期<注册日或>冻结日；重复组=同会员+同日期+同金额+同品类已完成≥2笔（整组剔除）；退款口径异常按订单状态核验退款金额；孤儿订单会员编号不在会员主数据。",
         "有效订单标记=1的订单计入会员级RFM/品类/周期特征；其余订单仅进入数据质量核验。"]
for k, n in enumerate(notes, 3 + N_ORD + 4):
    ws.cell(k, 1, n).font = NF; ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=16)
autowidth(ws, [12, 12, 14, 12, 12, 12, 12, 12, 14, 10, 10, 10, 10, 12, 14, 12]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 触达台账复算（附件04只读镜像）
ws = wb.create_sheet(TC)
ws.cell(1, 1, f"{ENTITY} · 会员营销触达台账（{N_TOUCH}条，附件04只读镜像）").font = TF; ws.merge_cells("A1:E1")
for j, h in enumerate(["触达编号", "会员编号", "触达日期", "触达渠道", "触达类型"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
for i, t in enumerate(TOUCHES):
    r = i + 4
    put(ws, r, 1, t["tid"]); put(ws, r, 2, t["member"]); put(ws, r, 3, t["date"], fmt="yyyy-mm-dd"); put(ws, r, 4, t["chan"]); put(ws, r, 5, t["type"])
put(ws, 3 + N_TOUCH + 2, 1, "触达总数", bold=True); put(ws, 3 + N_TOUCH + 2, 2, (f"=COUNTA($A$4:$A${3+N_TOUCH})", N_TOUCH), fmt=INT, bold=True)
autowidth(ws, [12, 12, 14, 14, 16]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 会员流失特征明细
ws = wb.create_sheet("会员流失特征明细")
det_headers = ["会员编号", "注册日期", "注册天数", "会员等级", "主渠道", "区域",
               "全历史有效订单数", "全历史有效消费金额", "窗口内有效订单数", "窗口内有效消费金额", "客单价",
               "最近购买距今天数", "平均复购间隔天数", "R评分", "F评分", "M评分", "RFM评分",
               "主品类", "品类种数", "品类集中度", "渠道覆盖数", "近90天触达次数", "台账期触达次数", "距上次触达天数",
               "非成交订单数_窗口", "流失标签", "数据质量标记", "R_数值(复算)"]
ws.cell(1, 1, f"{ENTITY} · 24家会员流失特征明细（公式实时复算）").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(det_headers))
for j, h in enumerate(det_headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
DET_R0, DET_R1 = 4, 27
for i, f in enumerate(MEMBER_FEATS):
    r = DET_R0 + i; m = f["no"]
    chan_terms = "+".join(f'(COUNTIFS({OB},A{r},{OP},1,{OC},{WS_S},{OC},{WE_S},{OF},"{c}")>0)' for c in CHANS)
    vals = [
     m,
     (f"=VLOOKUP(A{r},'{MS}'!$A$4:$E$27,2,FALSE)", ser(f["reg"])),
     (f"={FZR}-B{r}", float(f["reg_days"])),
     (f"=VLOOKUP(A{r},'{MS}'!$A$4:$E$27,3,FALSE)", f["level"]),
     (f"=VLOOKUP(A{r},'{MS}'!$A$4:$E$27,4,FALSE)", f["chan"]),
     (f"=VLOOKUP(A{r},'{MS}'!$A$4:$E$27,5,FALSE)", f["region"]),
     (f"=COUNTIFS({OB},A{r},{OP},1)", f["f_all"]),
     (f"=SUMIFS({OD},{OB},A{r},{OP},1)", float(f["m_all"])),
     (f"=COUNTIFS({OB},A{r},{OP},1,{OC},{WS_S},{OC},{WE_S})", f["f_win"]),
     (f"=SUMIFS({OD},{OB},A{r},{OP},1,{OC},{WS_S},{OC},{WE_S})", float(f["m_win"])),
     (f"=IF(I{r}>0,J{r}/MAX(I{r},1),\"—\")", float(f["m_win"] / f["f_win"]) if f["f_win"] else "—"),
     (f"=IF(G{r}>0,AB{r},\"—\")", f["r_days"] if f["r_days"] is not None else "—"),
     (f"=IF(G{r}>=2,(MAXIFS({OC},{OB},A{r},{OP},1)-MINIFS({OC},{OB},A{r},{OP},1))/MAX(G{r}-1,1),\"—\")",
      f["cycle"] if f["cycle"] is not None else "—"),
     (f"=IF(AB{r}<=30,5,IF(AB{r}<=60,4,IF(AB{r}<=90,3,IF(AB{r}<=180,2,1))))", f["r_score"]),
     (f"=IF(I{r}>=6,5,IF(I{r}>=4,4,IF(I{r}>=2,3,IF(I{r}=1,2,1))))", f["f_score"]),
     (f"=IF(J{r}>=1000,5,IF(J{r}>=600,4,IF(J{r}>=350,3,IF(J{r}>=150,2,1))))", f["m_score"]),
     (f"=N{r}*100+O{r}*10+P{r}", f["rfm"]),
     (f"='品类偏好复算'!K{r}", f["top_cat"] if f["top_cat"] else "—"),
     (f"='品类偏好复算'!L{r}", f["cat_count"]),
     (f"='品类偏好复算'!M{r}", f["conc"] if f["conc"] is not None else "—"),
     (f"={chan_terms}", f["chan_count"]),
     (f"=COUNTIFS({TB},A{r},{TCd},{S90_S},{TCd},{WE_S})", f["t_near"]),
     (f"=COUNTIFS({TB},A{r})", f["t_all"]),
     (f"=IF(W{r}>0,{FZR}-MAXIFS({TCd},{TB},A{r}),\"—\")", f["t_gap"] if f["t_gap"] is not None else "—"),
     (f"=COUNTIFS({OB},A{r},{OG},\"<>已完成\",{OC},{WS_S},{OC},{WE_S})", f["non_win"]),
     (f"='流失标签判定复算'!F{r}", f["label"]),
     (f'=IF(COUNTIFS({OB},A{r},{OO},"金额异常")>0,"金额异常",IF(COUNTIFS({OB},A{r},{OO},"日期异常")>0,"日期异常",IF(COUNTIFS({OB},A{r},{OO},"重复订单")>0,"重复订单",IF(COUNTIFS({OB},A{r},{OO},"退款口径异常")>0,"退款口径异常",IF(VLOOKUP(A{r},\'{MS}\'!$A$4:$E$27,4,FALSE)="未填写","主数据缺失","无")))))', f["dq"]),
     (f"={FZR}-MAXIFS({OC},{OB},A{r},{OP},1)", float(f["r_num"])),
    ]
    fmts = {2: "yyyy-mm-dd", 3: INT, 7: INT, 8: NUM2, 9: INT, 10: NUM2, 11: NUM2, 12: "0", 13: NUM2,
            14: INT, 15: INT, 16: INT, 17: INT, 19: INT, 20: PCT6, 21: INT, 22: INT, 23: INT, 24: "0",
            25: INT, 28: INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 30, 1, "说明：L/R_数值列为最近购买距今天数；AB列为内部复算用数值（无有效订单时为大数哨兵）；K/L/M/X列无有效数据时显示—。", bold=False)
ws.cell(30, 1).font = NF; ws.merge_cells("A30:AB30")
det_widths = [10, 12, 10, 10, 12, 10, 12, 16, 12, 16, 10, 14, 14, 8, 8, 8, 10, 10, 9, 11, 10, 12, 12, 12, 14, 12, 14, 12]
autowidth(ws, det_widths); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 品类偏好复算
ws = wb.create_sheet("品类偏好复算")
cat_headers = ["会员编号"] + CATS + ["品类金额合计", "主品类", "品类种数", "品类集中度", "窗口订单数(复算)", "窗口消费金额(复算)", "金额差异"]
ws.cell(1, 1, f"{ENTITY} · 品类偏好复算（窗口内有效订单，8品类×24会员）").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cat_headers))
for j, h in enumerate(cat_headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
ws.row_dimensions[3].height = 40
PC_R0 = 4
for i, f in enumerate(MEMBER_FEATS):
    r = PC_R0 + i; m = f["no"]
    cat_vals = []
    for c in CATS:
        cat_vals.append((f'=SUMIFS({OD},{OB},A{r},{OE},"{c}",{OP},1,{OC},{WS_S},{OC},{WE_S})', float(f["cat_amt"][c])))
    # 主品类：8层嵌套IF，按固定品类序取首个等于MAX者（数据保证唯一最大）
    inner = '"喂养用品"'
    for c in reversed(CATS[:-1]):
        inner = f'IF({get_column_letter(2 + CATS.index(c))}{r}=MAX($B{r}:$I{r}),"{c}",{inner})'
    top_f = f'=IF(J{r}=0,"—",{inner})'
    vals = [m] + cat_vals + [
     (f"=SUM(B{r}:I{r})", float(sum(f["cat_amt"].values()))),
     (top_f, f["top_cat"] if f["top_cat"] else "—"),
     (f'=COUNTIF($B{r}:$I{r},">0")', f["cat_count"]),
     (f'=IF(J{r}>0,MAX($B{r}:$I{r})/MAX(J{r},0.01),"—")', f["conc"] if f["conc"] is not None else "—"),
     (f"=COUNTIFS({OB},A{r},{OP},1,{OC},{WS_S},{OC},{WE_S})", f["f_win"]),
     (f"=SUMIFS({OD},{OB},A{r},{OP},1,{OC},{WS_S},{OC},{WE_S})", float(f["m_win"])),
     (f"=J{r}-O{r}", 0.0),
    ]
    fmts = {j: NUM2 for j in range(2, 10)}; fmts.update({12: INT, 13: PCT6, 14: INT, 15: NUM2, 16: NUM2})
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 29, 1, "合计", bold=True)
put(ws, 29, 10, ("=SUM(J4:J27)", float(TOT["m_win"])), fmt=NUM2, bold=True)
put(ws, 29, 15, ("=SUMIFS('会员流失特征明细'!$J$4:$J$27)", float(TOT["m_win"])), fmt=NUM2, bold=True)
put(ws, 29, 16, ("=SUM(P4:P27)", 0.0), fmt=NUM2, bold=True)
ws.cell(31, 1, "J列=分品类金额合计；O列=窗口消费金额独立汇总；P列=J-O差异（应全为0）；K列主品类按金额最大且唯一判定。").font = NF
ws.merge_cells("A31:O31")
autowidth(ws, [10] + [11] * 8 + [13, 10, 9, 11, 12, 16, 10]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 流失标签判定复算
ws = wb.create_sheet("流失标签判定复算")
lb_headers = ["会员编号", "全历史有效订单数", "注册天数", "R_数值", "命中规则", "流失标签", "判定说明"]
ws.cell(1, 1, f"{ENTITY} · 流失标签判定复算（优先级首个命中）").font = TF; ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(lb_headers))
for j, h in enumerate(lb_headers, 1): put(ws, 3, j, h, bold=True, fill=HDR)
LB_R0 = 4
for i, f in enumerate(MEMBER_FEATS):
    r = LB_R0 + i
    vals = [
     f["no"],
     (f"='会员流失特征明细'!G{r}", f["f_all"]),
     (f"='会员流失特征明细'!C{r}", float(f["reg_days"])),
     (f"='会员流失特征明细'!AB{r}", float(f["r_num"])),
     (f'=IF(B{r}=0,"规则1·零购未转化",IF(C{r}<={NEW_MEMBER_DAYS},"规则2·新客观察期",IF(D{r}>{R_HIGH},"规则3·高风险流失",IF(D{r}>{R_MID},"规则4·中风险沉睡","规则5·活跃会员"))))', f["rule"]),
     (f'=IF(B{r}=0,"零购未转化",IF(C{r}<={NEW_MEMBER_DAYS},"新客观察期",IF(D{r}>{R_HIGH},"高风险流失",IF(D{r}>{R_MID},"中风险沉睡","活跃会员"))))', f["label"]),
     f["rule"].replace("规则", "") + (f"；R={f['r_days']}天" if f["r_days"] is not None else "；无有效订单"),
    ]
    fmts = {2: INT, 3: INT, 4: INT}
    for j, v in enumerate(vals, 1): put(ws, r, j, v, fmt=fmts.get(j))
put(ws, 29, 1, "合计", bold=True)
for k, lab in enumerate(LABELS):
    put(ws, 29 + k, 1, lab, bold=True)
    put(ws, 29 + k, 2, (f'=COUNTIF($F$4:$F$27,A{29+k})', LCNT[lab]), fmt=INT, bold=True)
    put(ws, 29 + k, 3, (f'=B{29+k}/24', LCNT[lab] / 24), fmt=PCT6)
ws.cell(35, 1, "判定说明：规则1零购优先；规则2新客观察期（注册≤90天且有有效单）；规则3高风险R>180；规则4中风险90<R≤180；规则5活跃R≤90。五类互斥。").font = NF
ws.merge_cells("A35:G35")
autowidth(ws, [10, 14, 10, 10, 20, 12, 60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 数据质量与统计核验
ws = wb.create_sheet("数据质量与统计核验")
ws.cell(1, 1, f"{ENTITY} · 数据质量核验（DQ1~DQ6）与统计闭合核验").font = TF; ws.merge_cells("A1:H1")
for j, h in enumerate(["核验编号", "核验项", "判定口径", "命中数", "设计命中数", "差异", "结果", "说明"], 1):
    put(ws, 3, j, h, bold=True, fill=HDR)
dq_rows = [
 ("DQ1", "会员主数据完整性",
  "=COUNTIF('会员主数据'!$C$4:$C$27,\"未填写\")+COUNTIF('会员主数据'!$D$4:$D$27,\"未填写\")-COUNTIFS('会员主数据'!$C$4:$C$27,\"未填写\",'会员主数据'!$D$4:$D$27,\"未填写\")",
  DQ_HITS["DQ1"], "会员等级/主渠道'未填写'去重计数；C-024主渠道缺失"),
 ("DQ2", "订单金额有效性", f"=SUM({OK})", DQ_HITS["DQ2"], "已完成订单金额≤0或>5000.00元；C-003零元、C-011超上限"),
 ("DQ3", "重复订单识别", f"=SUM({OM})", DQ_HITS["DQ3"], "同会员+同日期+同金额+同品类已完成≥2笔；C-002一组两笔"),
 ("DQ4", "订单日期逻辑", f"=SUM({OL})", DQ_HITS["DQ4"], "已完成订单日期<注册日或>冻结日；C-010早于注册、C-021晚于冻结"),
 ("DQ5", "退款口径一致性", f"=SUM({ON})", DQ_HITS["DQ5"], "按状态核验退款金额；C-016已完成带退款、C-013已退款退款额≠实付"),
 ("DQ6", "会员编号存在性", f"=COUNTIF({OJ},0)", DQ_HITS["DQ6"], "订单会员编号不在会员主数据；C-099孤儿订单"),
]
for i, (qid, name, fml, exp, note) in enumerate(dq_rows, 4):
    put(ws, i, 1, qid); put(ws, i, 2, name); put(ws, i, 3, "台账标记计数")
    put(ws, i, 4, (fml, exp), fmt=INT); put(ws, i, 5, exp, fmt=INT)
    put(ws, i, 6, (f"=D{i}-E{i}", 0), fmt=INT)
    put(ws, i, 7, (f'=IF(ABS(F{i})<0.005,"一致","不一致")', "一致")); put(ws, i, 8, note)
put(ws, 11, 1, "统计闭合核验", bold=True); ws.merge_cells("A11:H11")
for j, h in enumerate(["核验项", "公式值", "设计值", "差异", "结果", "说明"], 1): put(ws, 12, j, h, bold=True, fill=HDR)
cl_rows = [
 ("会员总数闭合", f"=COUNTA('{MS}'!$A$4:$A$27)", len(MEMBERS), "会员主数据行数"),
 ("订单总数闭合", f"=COUNTA('{OD_}'!$A$4:$A${3+N_ORD})", N_ORD, "订单台账行数"),
 ("订单分类闭合", f'=COUNTIF({OO},"<>有效订单")+SUM({OP})', N_ORD, "非有效分类+有效标记=订单总数"),
 ("有效订单闭合", f"=SUM({OP})", TOT["valid_orders"], "有效订单标记合计"),
 ("窗口有效订单闭合", f"=SUMIFS({OP},{OC},{WS_S},{OC},{WE_S})", TOT["win_orders"], "窗口内有效订单"),
 ("会员侧全历史订单闭合", "=SUM('会员流失特征明细'!$G$4:$G$27)", TOT["valid_orders"], "Σ会员全历史有效订单=有效订单总数"),
 ("会员侧窗口订单闭合", "=SUM('会员流失特征明细'!$I$4:$I$27)", TOT["win_orders"], "Σ会员窗口F=窗口有效订单"),
 ("会员侧窗口金额闭合", "=SUM('会员流失特征明细'!$J$4:$J$27)", float(TOT["m_win"]), "Σ会员窗口M=窗口有效金额"),
 ("会员侧全历史金额闭合", "=SUM('会员流失特征明细'!$H$4:$H$27)", float(TOT["m_all"]), "Σ会员全历史M=全历史有效金额"),
 ("触达总数闭合", f"=COUNTA('{TC}'!$A$4:$A${3+N_TOUCH})", N_TOUCH, "触达台账行数"),
 ("触达覆盖会员闭合", "=COUNTIF('会员流失特征明细'!$W$4:$W$27,\">0\")", TOT["t_members"], "台账期触达≥1次的会员数"),
 ("品类矩阵金额闭合", "=SUM('品类偏好复算'!$J$4:$J$27)", float(TOT["m_win"]), "Σ品类合计=Σ会员窗口M"),
 ("品类差异闭合", "=SUM('品类偏好复算'!$P$4:$P$27)", 0.0, "J-O差异合计应为0"),
]
for i, (name, fml, exp, note) in enumerate(cl_rows, 13):
    put(ws, i, 1, name); put(ws, i, 2, (fml, float(exp) if isinstance(exp, Decimal) else exp),
        fmt=NUM2 if "金额" in name else INT)
    put(ws, i, 3, float(exp) if isinstance(exp, Decimal) else exp, fmt=NUM2 if "金额" in name else INT)
    put(ws, i, 4, (f"=ROUND(B{i}-C{i},2)", 0.0), fmt=NUM2 if "金额" in name else INT)
    put(ws, i, 5, (f'=IF(ABS(D{i})<0.005,"通过","失败")', "通过")); put(ws, i, 6, note)
put(ws, 27, 1, "标签分布闭合（详见流失标签判定复算）", bold=True); ws.merge_cells("A27:F27")
for k, lab in enumerate(LABELS):
    put(ws, 28 + k, 1, lab)
    put(ws, 28 + k, 2, (f"=COUNTIF('流失标签判定复算'!$F$4:$F$27,\"{lab}\")", LCNT[lab]), fmt=INT)
    put(ws, 28 + k, 3, LCNT[lab], fmt=INT)
    put(ws, 28 + k, 4, (f"=B{28+k}-C{28+k}", 0), fmt=INT)
    put(ws, 28 + k, 5, (f'=IF(D{28+k}=0,"通过","失败")', "通过")); put(ws, 28 + k, 6, "五类互斥合计24")
put(ws, 34, 1, "合计", bold=True); put(ws, 34, 2, ("=SUM(B28:B32)", 24), fmt=INT, bold=True)
put(ws, 34, 3, 24, fmt=INT, bold=True); put(ws, 34, 4, ("=B34-C34", 0), fmt=INT)
put(ws, 34, 5, ("=IF(D34=0,\"通过\",\"失败\")", "通过"))
autowidth(ws, [22, 14, 16, 12, 12, 10, 10, 60]); wrap_all(ws, 1); ws.freeze_panes = "A4"

# 说明
ws = wb.create_sheet("说明")
ws.cell(1, 1, f"{ENTITY} · 特征工程说明与规则快照").font = TF; ws.merge_cells("A1:B1")
notes = [
 ("冻结时点", f"{FREEZE.isoformat()}；特征窗口{WIN_START.isoformat()}~{WIN_END.isoformat()}（含首尾365天）"),
 ("有效订单口径", "已完成+会员存在+金额∈(0,5000]+日期∈[注册日,冻结日]+非重复组+退款口径一致；异常订单隔离不计入特征"),
 ("流失标签优先级", "零购未转化→新客观察期(注册≤90天)→高风险流失(R>180)→中风险沉睡(90<R≤180)→活跃会员(R≤90)"),
 ("RFM评分", "R≤30/60/90/180→5~1分；F≥6/4/2/1→5~1分；M≥1000/600/350/150→5~1分；RFM=R×100+F×10+M"),
 ("品类偏好", "窗口内按品类汇总有效金额；主品类=唯一最大；集中度=主品类/M"),
 ("数据质量", "DQ1主数据/DQ2金额/DQ3重复/DQ4日期/DQ5退款口径/DQ6会员存在；命中订单隔离"),
 ("统计闭合", "会员24家、订单分类互斥、Σ会员特征=台账汇总、标签五类合计24、金额勾稽差=0"),
 ("精度", "金额Decimal+ROUND_HALF_UP两位；百分比0.000000%；日期按Excel序列值计算"),
 ("平台能力选项数量/顺序以领取时为准", "领题后按form_extra.json索引核对"),
]
for j, h in enumerate(["规则", "说明"], 1): put(ws, 3, j, h, bold=True, fill=HDR)
for i, (a, b) in enumerate(notes, 4): put(ws, i, 1, a); put(ws, i, 2, b)
autowidth(ws, [24, 110]); wrap_all(ws, 1)

name = "客户流失特征工程底稿.xlsx"; path = os.path.join(DEL, name); formula_count = len(EXPECT)
formula_semantics_max_error = validate_formula_semantics(wb)
save_cached(wb, path)
wv = openpyxl.load_workbook(path, data_only=True); wf = openpyxl.load_workbook(path, data_only=False)
actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
assert actual_formulas == formula_count, (actual_formulas, formula_count)
errors = []
for (s, coord), exp in EXPECT.items():
    got = wv[s][coord].value
    if isinstance(got, datetime): got = float(to_excel(got.date()))
    elif isinstance(got, date): got = float(to_excel(got))
    ok = (got == exp) if isinstance(exp, str) else (got is not None and abs(float(got) - float(exp)) < 1e-8)
    if not ok: errors.append((s, coord, exp, got))
assert not errors, errors[:10]
# 语义级复算：标签与特征一致性
lb = wv["流失标签判定复算"]; det = wv["会员流失特征明细"]
for i, f in enumerate(MEMBER_FEATS):
    r = 4 + i
    assert lb.cell(r, 6).value == f["label"], (f["no"], lb.cell(r, 6).value, f["label"])
    assert det.cell(r, 26).value == f["label"]
    assert det.cell(r, 9).value == f["f_win"], (f["no"], det.cell(r, 9).value, f["f_win"])
    assert abs(det.cell(r, 10).value - float(f["m_win"])) < 1e-6
_dq = wv["数据质量与统计核验"]
assert abs(_dq.cell(20, 2).value - float(TOT["m_win"])) < 1e-6
assert abs(_dq.cell(21, 2).value - float(TOT["m_all"])) < 1e-6
assert abs(_dq.cell(24, 2).value - float(TOT["m_win"])) < 1e-6
assert abs(_dq.cell(25, 2).value) < 1e-6
assert all(_dq.cell(r, 6).value == 0 for r in range(4, 10))
assert all(_dq.cell(r, 7).value == "一致" for r in range(4, 10))
assert all(_dq.cell(r, 5).value == "通过" for r in range(13, 26))
assert all(_dq.cell(r, 5).value == "通过" for r in list(range(28, 33)) + [34])
# XML cache presence
ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached = 0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root = ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                    cached += 1
assert cached == formula_count, (cached, formula_count)
print("deliverable saved:", path, "sheets:", wb.sheetnames, "formulas:", formula_count)

# ---------- stats, spec, docs, brand scan ----------
TODAY = date.today().isoformat()
stats_core = {
 "member_total": len(MEMBERS), "order_total": N_ORD, "touch_total": N_TOUCH,
 "label_counts": {s: LCNT[s] for s in LABELS},
 "valid_orders": TOT["valid_orders"], "window_orders": TOT["win_orders"],
 "window_amount": float(TOT["m_win"]), "all_amount": float(TOT["m_all"]),
 "member_f_all_total": TOT["f_all"], "member_f_win_total": TOT["f_win"],
 "member_m_win_total": float(TOT["m_win"]), "member_m_all_total": float(TOT["m_all"]),
 "bucket_counts": dict(BCNT), "anomaly_bucket_orders": ANOM_BUCKET,
 "dq_hits": DQ_HITS,
 "touch_near90_total": TOT["t_near"], "touch_covered_members": TOT["t_members"],
 "nonwin_orders_total": sum(f["non_win"] for f in MEMBER_FEATS),
 "r_days_min": min(R_DAYS), "r_days_max": max(R_DAYS),
 "r_days_mean": float(sum(R_DAYS) / len(R_DAYS)),
 "cycle_mean": float(sum(CYCLES) / len(CYCLES)), "cycle_members": len(CYCLES),
 "rfm_min": min(f["rfm"] for f in MEMBER_FEATS), "rfm_max": max(f["rfm"] for f in MEMBER_FEATS),
 "zero_fwin_members": [f["no"] for f in MEMBER_FEATS if f["f_win"] == 0],
 "boundary_cases": {"C-005_r89": 89, "C-008_r90": 90, "C-012_r180": 180, "C-023_reg90": 90},
}
CLOSURE_DIFFS = {
 "member_count": len(MEMBERS) - 24,
 "order_bucket": sum(BCNT.values()) - N_ORD,
 "member_f_vs_valid": TOT["f_all"] - TOT["valid_orders"],
 "member_fwin_vs_window": TOT["f_win"] - TOT["win_orders"],
 "member_mwin_vs_window": float(TOT["m_win"] - TOT["win_amount"]),
 "member_mall_vs_all": float(TOT["m_all"] - TOT["all_amount"]),
 "label_sum": sum(LCNT.values()) - len(MEMBERS),
 "touch_members": TOT["t_members"] - sum(1 for f in MEMBER_FEATS if f["t_all"] > 0),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()), CLOSURE_DIFFS

skill_desc = "客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。"
roles = "CRM运营专员、客户生命周期运营、私域运营、数据分析师、会员运营专员"
ability = "构建客户流失特征 ||| 客户分层与流失标签判定 ||| RFM与复购周期分析 ||| 数据质量与口径核验 [3/6]"

prompt = f"""你是{ENTITY}会员生命周期数据分析师。平台冻结时点为2026-11-30，需对全量24家注册会员完成流失特征工程，输出《客户流失特征工程底稿.xlsx》，供流失预警分层与召回触达策略使用。

现提供：附件01特征工程任务书与口径规则（特征定义、标签判定规则、RFM评分规则、DQ1~DQ6数据质量规则）；附件02会员主数据与注册台账（24家会员，含注册日期、会员等级、主渠道、区域）；附件03全渠道订单交易台账（{N_ORD}笔订单，覆盖2024-01至冻结日，含已完成/已退款/部分退款/已取消四种状态）；附件04会员触达与沉睡周期台账（{N_TOUCH}条触达记录，覆盖2026-06-01至冻结日）；附件05流失标签判定矩阵与数据质量规则（标签优先级、核验口径、统计闭合要求）。

请完成：①构建会员级流失特征：R最近购买距今天数、F窗口内有效订单数、M窗口内有效消费金额、客单价、平均复购间隔、R/F/M评分与RFM评分、主品类/品类种数/品类集中度、渠道覆盖数、近90天触达次数、距上次触达天数；②按优先级判定流失标签：零购未转化→新客观察期→高风险流失（R>180天）→中风险沉睡（90<R≤180天）→活跃会员（R≤90天），首个命中生效；③数据质量核验：会员主数据完整性、订单金额有效性、重复订单、日期逻辑、退款口径、会员编号存在性六项核验，异常订单隔离不计入特征；④完成计数、金额、标签分布、触达覆盖与数据质量勾稽，所有差异为0。

注意：特征窗口为2025-12-01至2026-11-30（含首尾），复购周期回看全量台账；有效订单=已完成且会员存在、金额∈(0,5000]元、日期∈[注册日,冻结日]、非重复组、退款口径一致；金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；所有数字须可由附件01~05独立复算。"""

id_lines = "、".join(f"{k}={v}" for k, v in LCNT.items())
golden = f"""《客户流失特征工程底稿》目标结论
（{ENTITY} · 全量会员流失特征工程 · 冻结时点2026-11-30）

一、总体结论
24家注册会员完成流失特征工程。流失标签分布为活跃会员{LCNT['活跃会员']}家、中风险沉睡{LCNT['中风险沉睡']}家、高风险流失{LCNT['高风险流失']}家、新客观察期{LCNT['新客观察期']}家、零购未转化{LCNT['零购未转化']}家，五类合计24家。窗口内（2025-12-01~2026-11-30）有效订单{TOT['win_orders']}笔、有效消费{float(TOT['m_win']):.2f}元；全历史有效订单{TOT['valid_orders']}笔、有效消费{float(TOT['m_all']):.2f}元。

二、特征工程
R（最近购买距今天数）最小{min(R_DAYS)}天、最大{max(R_DAYS)}天；平均复购间隔覆盖{len(CYCLES)}家有≥2笔有效订单的会员。RFM评分区间{min(f['rfm'] for f in MEMBER_FEATS)}~{max(f['rfm'] for f in MEMBER_FEATS)}。品类偏好按窗口内有效金额汇总，主品类唯一最大判定，C-020窗口内有效订单为0故品类特征为空。

三、流失标签判例
高风险流失6家（C-015~C-020，R>180天，最长C-020达380天）；中风险沉睡6家（C-009~C-014，90<R≤180天，C-012恰为180天边界）；活跃会员8家（C-001~C-008，R≤90天，C-005=89天、C-008=90天边界）；新客观察期3家（C-021~C-023，注册天数76/60/90天）；零购未转化1家（C-024，全历史有效订单0笔）。

四、数据质量核验
DQ1主数据缺失1家（C-024主渠道未填写）；DQ2金额异常2笔（C-003零元单、C-011超5000元上限单）；DQ3重复订单1组2笔（C-002同日同额同品类）；DQ4日期异常2笔（C-010早于注册日、C-021晚于冻结日）；DQ5退款口径异常2笔（C-016已完成带退款、C-013已退款退款额≠实付）；DQ6孤儿订单1笔（C-099不在会员主数据）。异常订单隔离不计入特征。

五、触达与闭合
触达台账{N_TOUCH}条、覆盖{TOT['t_members']}家会员；近90天触达合计{TOT['t_near']}次。统计闭合：会员24家、订单分类互斥合计{N_ORD}笔、Σ会员特征=台账汇总、标签五类合计24、金额勾稽差0.00，所有核验差异为0。"""

steps = [
 "锁定口径：冻结时点2026-11-30；特征窗口2025-12-01~2026-11-30含首尾；有效订单五要件（已完成/会员存在/金额∈(0,5000]/日期∈[注册日,冻结日]/非重复组/退款口径一致）以附件01为准。",
 "数据质量隔离：按DQ1~DQ6逐笔核验订单台账，标记金额异常、日期异常、重复组、退款口径异常与孤儿订单，隔离后得到有效订单集合。",
 "构建会员级RFM特征：按会员汇总全历史有效订单数、窗口内有效订单数F与消费金额M、客单价、最近购买距今天数R（冻结日-MAXIFS有效订单日）、平均复购间隔（首末有效订单日差/(有效单数-1)）。",
 "构建品类与渠道特征：窗口内按8品类SUMIFS汇总金额，取唯一最大为主品类，计算品类种数与集中度；统计窗口内渠道覆盖数；汇总近90天与台账期触达次数、距上次触达天数。",
 "判定流失标签与RFM评分：按零购未转化→新客观察期→高风险流失→中风险沉睡→活跃会员优先级首个命中；R/F/M按固定阈值评1~5分并合成RFM评分。",
 "编制底稿与闭合：输出24家会员特征明细、品类矩阵、标签判定复算、DQ核验与统计闭合表；复核会员24家、订单{0}笔分类互斥、Σ会员特征=台账汇总、标签五类合计24、金额勾稽差0。".format(N_ORD),
]

rubrics = [
 ["会员级流失特征完整且口径正确", "24家会员均须输出R/F/M/客单价/复购间隔/RFM评分/品类偏好/渠道覆盖/触达特征共20余项；窗口特征限2025-12-01~2026-11-30含首尾，复购间隔回看全量台账", "流失特征工程的核心是口径一致：窗口与全历史、有效与异常订单必须分开，混用会导致RFM失真", "附件01特征口径、交付物会员流失特征明细/品类偏好复算", "24家×特征项全覆盖；窗口订单合计与台账SUMIFS一致，容差±0", "允许调整列顺序或拆分工作表，但每项特征必须可由附件02~04独立复算", "只给R/F/M三项、漏掉品类/触达/复购间隔，或窗口口径用错——特征不完整"],
 ["RFM与复购周期计算正确", "R=冻结日-最近有效订单日；F/M限窗口内有效订单；客单价=M/F（F=0不计算）；平均复购间隔=(末-首有效订单日)/(有效单数-1)，有效单<2笔不计算", "RFM是流失建模基础，分母与分子口径错误会系统性偏差", "附件03订单台账、交付物会员流失特征明细/订单台账复算", "Σ会员窗口F=窗口有效订单数、Σ会员窗口M=窗口金额合计，勾稽差0；复购间隔仅对≥2笔会员计算", "允许用全历史口径计算F/M作为补充列，但窗口列必须存在且口径正确", "用全部订单（含退款/取消/异常）算F/M，或复购间隔分母用错——RFM错误"],
 ["品类偏好特征正确", "8品类窗口内有效金额矩阵；主品类=唯一最大金额品类；品类种数=金额>0品类数；集中度=主品类金额/M", "品类偏好是流失召回选品与权益设计的依据，分母必须是窗口M", "附件03订单台账、交付物品类偏好复算/会员流失特征明细", "24×8矩阵合计=Σ会员窗口M；J-O差异合计=0；主品类唯一最大（数据保证无并列）", "允许合并小品类，但8个标准品类口径不得改变", "按全历史算品类、集中度分母用错或主品类并列未处理——品类特征错误"],
 ["流失标签判定正确", "五类标签互斥按优先级：零购未转化(有效单=0)→新客观察期(注册≤90天)→高风险流失(R>180)→中风险沉睡(90<R≤180)→活跃会员(R≤90)", "标签决定预警分层与召回优先级，边界值（R=90/180、注册=90天）判定必须精确", "附件05标签判定矩阵、交付物流失标签判定复算/会员流失特征明细", "分布=活跃8/中风险6/高风险6/新客3/零购1；C-005(R=89)/C-008(R=90)/C-012(R=180)/C-023(注册90天)边界判例正确", "允许调整标签命名但判定条件与优先级不得改变", "标签重叠、优先级颠倒或边界值判错（如R=180判高风险）——标签错误"],
 ["数据质量核验正确", "DQ1~DQ6全部执行：主数据缺失、金额异常、重复订单、日期逻辑、退款口径、会员存在性；异常订单隔离不计入特征", "脏数据不隔离会污染全部下游特征与标签，数据质量核验是P1题的核心门禁", "附件05数据质量规则、交付物数据质量与统计核验/订单台账复算", "DQ命中=1/2/2/2/2/1（DQ1~DQ6）；异常订单8笔进异常分类桶+1笔口径异常在非成交桶；隔离后有效订单闭合", "允许把孤儿订单单列核验项，但六类核验不得缺项", "不做DQ核验直接用原始订单算特征——数据质量失败"],
 ["统计闭合与金额勾稽正确", "会员24家、订单分类互斥合计订单总数、Σ会员全历史/窗口特征=台账汇总、标签五类合计24、金额勾稽差=0", "审计底稿必须可复算，勾稽差非零说明存在遗漏或重复计算", "附件05统计闭合口径、交付物数据质量与统计核验", "订单分类闭合差=0；Σ会员窗口M=窗口有效金额合计；金额Decimal+ROUND_HALF_UP两位", "允许增加校验项，但分母与互斥分类不得改变", "分类重叠/遗漏、勾稽差非零、金额精度错误——统计错误"],
 ["RFM评分与分层正确", "R/F/M各按固定阈值评1~5分，RFM=R×100+F×10+M；评分与标签分布交叉合理（高风险流失会员R评分应为1~2分）", "评分把特征转为可比较的分层依据，阈值与合成公式必须与附件01一致", "附件01 RFM评分规则、交付物会员流失特征明细", "RFM区间111~555；R>180者R评分=1、R≤30者=5；合成公式无误", "允许改用五分位评分，但须说明口径且与标签交叉一致", "评分阈值用错、合成公式错误或与标签明显矛盾——评分错误"],
 ["全渠道与触达特征正确", "渠道覆盖数按窗口内有效订单去重渠道计；近90天触达=冻结日前90天（2026-09-01起）触达数；台账期触达=2026-06-01起全部触达；距上次触达=冻结日-最近触达日", "全渠道覆盖与触达频次是召回疲劳度与渠道偏好的关键特征", "附件04触达台账、交付物会员流失特征明细", "触达总数71条、覆盖24家会员；近90天合计与台账期合计勾稽一致", "允许补充触达结果维度，但覆盖期与90天口径不得改变", "渠道覆盖把重复渠道重复计数、触达窗口用错或漏算距上次触达——触达特征错误"],
 ["底稿结构与可复算性", "交付物含总览/会员主数据/订单台账复算/触达台账复算/特征明细/品类复算/标签复算/核验说明等工作表；关键计算为真实公式且可由附件独立复算", "P1交付物要求公式化、可审计、可复算，纯文本堆数不合格", "交付物全部工作表、tmp/stats.json", "公式单元格全部带OOXML缓存且回读零误差；快照表与附件02~04一致", "允许增删非关键列，但证据链（台账→复算→明细→标签→核验）必须完整", "只有结论没有公式/快照、附件数据与底稿不一致——可复算性失败"],
 ["沉睡周期与流失治理洞察（加分项）", "基于实算结果提出至少1条治理建议，如对6家高风险流失会员（C-015~C-020）优先召回、对C-020（R=380天、窗口F=0）启动专属唤醒、对3家新客观察期会员延长观察而非干预、或针对C-002重复订单与C-011金额异常推动上游数据治理", "加分项考察把特征底稿转化为分层运营与数据治理决策的能力", "交付物会员流失特征明细、流失标签判定复算、数据质量与统计核验", "建议必须引用具体会员编号、标签、天数或金额，不得为空泛表述", "允许其他等价洞察，如按RFM评分分层制定召回权益或复盘触达覆盖", "只复述标签分布、无数据支撑，或建议对零购/新客会员直接召回——不构成加分"],
]

spec = {
 "tid": TID, "s2": "客户流失预警与召回工作流", "s3": "构建客户流失特征", "industry": "零售电商",
 "meta_hit": True, "skill_desc": skill_desc, "roles": roles, "ability": ability,
 "qualification": "8年母婴电商会员运营与CRM数据分析经验，主导过全量会员RFM特征工程、沉睡周期分析与流失标签体系建设；熟悉全渠道订单口径（已完成/退款/部分退款/取消）、滚动365天特征窗口、复购间隔计算、品类偏好矩阵、触达疲劳度统计、数据质量六项核验（主数据/金额/重复/日期/退款口径/会员存在性）与统计闭合勾稽；能够把会员级台账转化为可审计、可复算、可分层的流失特征底稿。",
 "prompt": prompt,
 "attach_list": "附件01_特征工程任务书与口径规则.xlsx；附件02_会员主数据与注册台账.xlsx；附件03_全渠道订单交易台账.xlsx；附件04_会员触达与沉睡周期台账.xlsx；附件05_流失标签判定矩阵与数据质量规则.xlsx（5份）",
 "long_attach1": "本题需要5份附件，因为流失特征工程不是单表透视。附件01固化特征口径、标签优先级、RFM评分与DQ规则；附件02提供24家会员的注册日期、等级、主渠道与区域；附件03提供全渠道订单台账（含四种订单状态与脏数据）；附件04提供营销触达台账用于触达特征；附件05固化标签判定矩阵、DQ核验口径与统计闭合要求。缺任一附件，RFM窗口、标签边界、触达覆盖或金额勾稽均不能唯一复算。",
 "steps": steps,
 "golden": golden,
 "deliverable": "客户流失特征工程底稿.xlsx（deliverables/，9个工作表：特征工程总览/会员主数据/订单台账复算/触达台账复算/会员流失特征明细/品类偏好复算/流失标签判定复算/数据质量与统计核验/说明，真实公式含OOXML缓存）",
 "long_attach2": "交付物含9张工作表：总览给出冻结时点、窗口、阈值与关键指标；会员主数据为附件02只读镜像；订单台账复算保留156笔订单的DQ标记、分类与有效判定；触达台账复算为附件04镜像；特征明细保留24家×28列特征与公式；品类复算保留24×8金额矩阵与主品类判定；标签复算保留五类规则命中链；核验表闭合DQ命中、订单分类、会员侧汇总与标签分布；说明表保存规则快照。该底稿是流失预警分层与召回触达的执行依据，压缩会丢失证据链。",
 "rubrics": rubrics,
 "online": False, "difficulty": "high", "position": "数据分析师",
}
json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

ability_text = "构建客户流失特征 \\|\\|\\| 客户分层与流失标签判定 \\|\\|\\| RFM与复购周期分析 \\|\\|\\| 数据质量与口径核验 [3/6]"
task_md = f'''---
title: 构建客户流失特征 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 构建客户流失特征 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 构建客户流失特征 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 全量会员流失特征工程。冻结时点2026-11-30，特征窗口2025-12-01~2026-11-30（含首尾365天），对象为24家注册会员。任务链路为数据质量隔离（DQ1~DQ6）→会员级RFM+沉睡周期+品类偏好+触达特征→流失标签判定（五类优先级）→RFM评分→统计闭合核验。

## 与同波其他题区隔

- 本题是**全量会员流失特征构建**（组一meta），覆盖全部24家注册会员的RFM、沉睡周期、品类偏好、触达特征与流失标签判定+数据质量核验；同波T4 `7709037514232713001` 为高价值母婴客群阶段性流失特征专项（孕产期/婴幼儿分层、用量递减/周期漂移/竞品迁移信号、特征有效性验证），客群与特征族均不同。
- 组二T1/T2为召回增量评估（实验组/对照组口径），与本题特征构建不重叠。
- 核心证据是会员主数据、全渠道订单台账（四种订单状态+脏数据）、营销触达台账与标签判定矩阵。

## meta 说明

`skill_desc`、`roles`、`ability` 逐字采用权威 brief 的 P1 组一契约；ability 为 `[3/6]` 异常形态（4个`|||`项+后缀），spec.json 只写 `ability` 字段，answer.json 能力串 `[3/6]` 恰出现1次。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 会员：24家；订单：{N_ORD}笔；触达：{N_TOUCH}条。
- 流失标签：活跃{LCNT["活跃会员"]}、中风险沉睡{LCNT["中风险沉睡"]}、高风险流失{LCNT["高风险流失"]}、新客观察期{LCNT["新客观察期"]}、零购未转化{LCNT["零购未转化"]}，合计{sum(LCNT.values())}。
- 有效订单：全历史{TOT["valid_orders"]}笔、窗口{TOT["win_orders"]}笔；窗口消费{float(TOT["m_win"]):.2f}元、全历史消费{float(TOT["m_all"]):.2f}元。
- R分布：最小{min(R_DAYS)}天、最大{max(R_DAYS)}天；复购间隔样本{len(CYCLES)}家。
- DQ命中：DQ1~DQ6={DQ_HITS["DQ1"]}/{DQ_HITS["DQ2"]}/{DQ_HITS["DQ3"]}/{DQ_HITS["DQ4"]}/{DQ_HITS["DQ5"]}/{DQ_HITS["DQ6"]}；异常订单分类桶合计{ANOM_BUCKET}笔。
- 触达：近90天合计{TOT["t_near"]}次、覆盖{TOT["t_members"]}家会员。
- 边界判例：C-005 R=89天、C-008 R=90天、C-012 R=180天、C-023注册90天、C-020窗口F=0。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_特征工程任务书与口径规则.xlsx、附件02_会员主数据与注册台账.xlsx、附件03_全渠道订单交易台账.xlsx、附件04_会员触达与沉睡周期台账.xlsx、附件05_流失标签判定矩阵与数据质量规则.xlsx
- `deliverables/`（1）：客户流失特征工程底稿.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

doc_md = f'''---
title: 构建客户流失特征 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 构建客户流失特征

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客户流失预警与召回工作流 |
| 三级Skill | 构建客户流失特征 |
| 场景 | 全量会员流失特征构建：24家会员RFM+沉睡周期+品类偏好+触达特征、五类流失标签判定、DQ1~DQ6数据质量核验 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：构建客户流失特征、客户分层与流失标签判定、RFM与复购周期分析、数据质量与口径核验。
- ability 为 `[3/6]` 异常形态逐字串（4个`|||`项+后缀），spec.json 只写 `ability` 字段；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结时点：2026-11-30；特征窗口：2025-12-01~2026-11-30（含首尾365天）；台账覆盖2024-01-01起。
- 对象：24家注册会员、{N_ORD}笔订单（已完成/已退款/部分退款/已取消）、{N_TOUCH}条触达。
- 有效订单五要件：已完成+会员存在+金额∈(0,5000]+日期∈[注册日,冻结日]+非重复组+退款口径一致。
- 流失标签优先级：零购未转化→新客观察期(注册≤90天)→高风险流失(R>180)→中风险沉睡(90<R≤180)→活跃会员(R≤90)。
- DQ核验：DQ1主数据/DQ2金额/DQ3重复/DQ4日期/DQ5退款口径/DQ6会员存在；异常订单隔离不计入特征。
- RFM评分：R/F/M各1~5分，RFM=R×100+F×10+M。

## 与同波题目的实质区隔

本题是「构建客户流失特征」P1题（组一meta），做**全量会员**的特征工程与标签判定；同波T4 `7709037514232713001` 为高价值母婴客群阶段性流失特征专项（孕产期/婴幼儿分层客群、用量递减/周期漂移/竞品迁移信号、特征有效性验证），客群范围与特征族不同；组二T1/T2为召回增量评估（实验/对照口径、ROI核算），不做特征构建。三题同属客户流失预警与召回工作流但s3、能力选项与证据链完全不同。

## 关键数字（stats.json实算）

- 会员：24家；订单：{N_ORD}笔；触达：{N_TOUCH}条。
- 标签：活跃{LCNT["活跃会员"]}、中风险{LCNT["中风险沉睡"]}、高风险{LCNT["高风险流失"]}、新客{LCNT["新客观察期"]}、零购{LCNT["零购未转化"]}；合计{sum(LCNT.values())}，闭合差{CLOSURE_DIFFS["label_sum"]}。
- 判例：高风险=C-015~C-020；中风险=C-009~C-014（C-012恰R=180）；活跃=C-001~C-008（C-005=89、C-008=90）；新客=C-021~C-023（注册76/60/90天）；零购=C-024。
- 有效订单：全历史{TOT["valid_orders"]}、窗口{TOT["win_orders"]}；窗口消费{float(TOT["m_win"]):.2f}元、全历史{float(TOT["m_all"]):.2f}元。
- R分布：{min(R_DAYS)}~{max(R_DAYS)}天；复购间隔样本{len(CYCLES)}家；RFM区间{min(f['rfm'] for f in MEMBER_FEATS)}~{max(f['rfm'] for f in MEMBER_FEATS)}。
- DQ：{DQ_HITS["DQ1"]}/{DQ_HITS["DQ2"]}/{DQ_HITS["DQ3"]}/{DQ_HITS["DQ4"]}/{DQ_HITS["DQ5"]}/{DQ_HITS["DQ6"]}；异常订单{ANOM_BUCKET}笔进异常桶。
- 触达：近90天{TOT["t_near"]}次、覆盖{TOT["t_members"]}家。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_特征工程任务书与口径规则.xlsx、附件02_会员主数据与注册台账.xlsx、附件03_全渠道订单交易台账.xlsx、附件04_会员触达与沉睡周期台账.xlsx、附件05_流失标签判定矩阵与数据质量规则.xlsx
- deliverables/：客户流失特征工程底稿.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir = os.path.join(ROOT, "docs", "tasks"); os.makedirs(doc_dir, exist_ok=True)
doc_path = os.path.join(doc_dir, f"{TID}.md")
open(doc_path, "w", encoding="utf-8").write(doc_md)

BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']
def scan_forbidden():
    hits = []; paths = []
    for base, dirs, files in os.walk(PKG):
        dirs[:] = [d for d in dirs if d != '__pycache__']
        for fn in files: paths.append(os.path.join(base, fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text = open(p, encoding='utf-8', errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p, PKG), word))
    return hits
brand_hits = scan_forbidden()
assert not brand_hits, brand_hits

member_summary = {f["no"]: dict(level=f["level"], reg_days=f["reg_days"], f_all=f["f_all"], f_win=f["f_win"],
    m_win=float(f["m_win"]), m_all=float(f["m_all"]), r_days=f["r_days"], cycle=f["cycle"],
    rfm=f["rfm"], top_cat=f["top_cat"], cat_count=f["cat_count"], conc=f["conc"], chan_count=f["chan_count"],
    t_near=f["t_near"], t_all=f["t_all"], t_gap=f["t_gap"], non_win=f["non_win"],
    label=f["label"], rule=f["rule"], dq=f["dq"]) for f in MEMBER_FEATS}
stats = dict(stats_core)
stats.update({
 "tid": TID, "generated_date": TODAY, "freeze_date": FREEZE.isoformat(),
 "win_start": WIN_START.isoformat(), "win_end": WIN_END.isoformat(),
 "touch_start": TOUCH_START.isoformat(), "near_days": NEAR_DAYS,
 "new_member_days": NEW_MEMBER_DAYS, "r_mid": R_MID, "r_high": R_HIGH,
 "amount_range": [float(AMT_LO), float(AMT_HI)],
 "member_summary": member_summary,
 "closure_differences": {k: float(v) for k, v in CLOSURE_DIFFS.items()},
 "formula_count": formula_count, "formula_cached_count": cached, "formula_readback_errors": 0,
 "formula_semantics_max_error": formula_semantics_max_error, "formula_semantics_errors": 0,
 "deliverable_sheet_count": len(wb.sheetnames), "deliverable_sheets": wb.sheetnames,
 "percentage_precision": 6, "money_rounding": "Decimal+ROUND_HALF_UP, 2dp", "brand_scan_hits": brand_hits})
json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
print(json.dumps({"formulas": formula_count, "cached": cached, "readback_errors": 0,
 "formula_semantics_max_error": formula_semantics_max_error, "stats": "tmp/stats.json",
 "labels": stats["label_counts"], "valid_orders": TOT["valid_orders"],
 "window_amount": stats["window_amount"]}, ensure_ascii=False))
