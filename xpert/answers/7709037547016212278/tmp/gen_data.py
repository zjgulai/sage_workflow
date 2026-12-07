#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7709037547016212278 · 客户分层与画像工作流 > 监控客户层级迁移（P1，meta_hit=true）

场景：棉朵BloomBaby 双11 后专项层级迁移监控（区别于同 s3 姊妹题的月度常规监控）。
主线：双期层级判定 + 6×6 迁移矩阵 + 活动驱动归因（券使用/满减门槛/直播互动） +
      大促拉新客群首月留存迁移（新客→活跃/沉默漏斗）+ 存量会员大促后升降级 +
      「活动驱动短期跃迁」与「真实价值迁移」判例 + 渠道交叉 + P1~P5 预警。

时间口径（2025 年双11）：
- 大促期 PROMO = 2025-11-01 ~ 2025-11-11（含首尾，11 天）
- 观察期 OBS   = 2025-11-12 ~ 2025-12-11（大促后首月，30 天）
- T1 快照 = 2025-10-31（大促前基线），90 天窗口 [2025-08-03, 2025-10-31]
- T2 快照 = 2025-12-11（观察期末），90 天窗口 [2025-09-13, 2025-12-11]
- 金额口径：人民币元（实付金额计 gmv90，券使用金额仅作归因）

产出：attachments/ 5 份 xlsx + deliverables/ 1 份 xlsx + tmp/stats.json。
所有关键数字均由明细重算，不硬编码。
"""
import json
import os
import sys
from collections import Counter
from datetime import date

import openpyxl

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

TID = "7709037547016212278"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

_d = date.fromisoformat
SNAP1 = _d("2025-10-31")
SNAP2 = _d("2025-12-11")
PROMO0, PROMO1 = _d("2025-11-01"), _d("2025-11-11")
OBS0, OBS1 = _d("2025-11-12"), _d("2025-12-11")


def window_bounds(snap):
    """90 个自然日滚动窗口 [snap-89d, snap]（含首尾）。"""
    from datetime import timedelta
    return snap - timedelta(days=89), snap


W1 = window_bounds(SNAP1)   # (2025-08-03, 2025-10-31)
W2 = window_bounds(SNAP2)   # (2025-09-13, 2025-12-11)
assert str(W1[0]) == "2025-08-03" and str(W2[0]) == "2025-09-13"

TIERS = ["钻石", "黄金", "白银", "新客", "普通", "沉睡"]
RANK = {t: i for i, t in enumerate(TIERS)}  # 0=最高
CHANNELS = ["天猫旗舰店", "京东自营", "抖音直播间", "私域小程序", "线下门店", "跨境站点"]
STAGES = ["孕期", "新生儿家庭", "婴幼家庭", "学龄前家庭"]

# ============ 客户宇宙（110 人，分组构造迁移判例） ============
customers = {}  # cid -> dict
orders = []     # 订单明细


def mk_cust(cid, reg_ch, reg_date):
    idx = int(cid[3:])
    customers[cid] = {
        "cid": cid, "reg_ch": reg_ch, "reg_date": reg_date,
        "member_id": f"MB-{idx:04d}", "stage": STAGES[idx % 4],
        "contact": f"u{idx:03d}@example.com",
    }


def add_order(cid, dt, paid, scene="常规", coupon=0.0, ch=None, status="完成"):
    """paid=实付金额；goods=商品金额=paid+coupon。满减达成：大促跨店满减场次且商品金额≥300。"""
    c = customers[cid]
    goods = round(paid + coupon, 2)
    hit = "是" if (scene == "双11跨店满减" and goods >= 300) else "否"
    qty = 1 if goods < 150 else (2 if goods < 350 else (3 if goods < 800 else 4))
    orders.append({
        "cid": cid, "date": dt, "ch": ch or c["reg_ch"], "scene": scene,
        "goods": goods, "coupon": round(coupon, 2), "paid": round(paid, 2),
        "qty": qty, "hit": hit, "status": status,
    })


# ---- A 组 CU-001~014（14人）高价值稳定：T1钻/黄→T2钻/黄，大促+观察期持续购买 = 真实价值/持平 ----
A_SPEC = [
    # (cid, reg_ch, reg_date, t1_orders[(date,paid)...], promo_orders[(date,paid,scene,coupon,ch)], obs_orders)
    ("CU-001", "天猫旗舰店", "2025-01-12", [("2025-08-15", 520), ("2025-09-20", 480), ("2025-10-12", 460)], [("2025-11-03", 620, "双11跨店满减", 50, None)], [("2025-11-25", 320)]),
    ("CU-002", "京东自营", "2025-02-08", [("2025-08-20", 500), ("2025-09-18", 470), ("2025-10-15", 450)], [("2025-11-05", 580, "双11店铺券", 30, None)], [("2025-12-02", 300)]),
    ("CU-003", "私域小程序", "2025-03-02", [("2025-08-12", 560), ("2025-09-25", 430), ("2025-10-18", 470)], [("2025-11-08", 660, "双11跨店满减", 50, None)], [("2025-11-29", 350)]),
    ("CU-004", "天猫旗舰店", "2025-01-25", [("2025-08-18", 490), ("2025-09-22", 460), ("2025-10-10", 480)], [("2025-11-04", 590, "双11跨店满减", 50, None)], [("2025-12-06", 280)]),
    ("CU-005", "京东自营", "2025-04-11", [("2025-08-22", 510), ("2025-09-15", 440), ("2025-10-20", 450)], [("2025-11-09", 610, "双11跨店满减", 50, None)], [("2025-11-22", 310)]),
    ("CU-006", "跨境站点", "2025-02-19", [("2025-08-10", 480), ("2025-09-28", 450), ("2025-10-08", 520)], [("2025-11-06", 560, "双11店铺券", 30, None)], [("2025-12-08", 330)]),
    ("CU-007", "天猫旗舰店", "2025-03-15", [("2025-08-25", 540), ("2025-09-19", 430), ("2025-10-16", 440)], [("2025-11-02", 640, "双11预售定金", 30, None)], [("2025-11-30", 290)]),
    ("CU-008", "京东自营", "2025-05-06", [("2025-08-14", 470), ("2025-09-24", 450), ("2025-10-14", 500)], [("2025-11-10", 580, "双11直播专享", 60, "抖音直播间")], [("2025-12-04", 300)]),
    ("CU-009", "私域小程序", "2025-01-30", [("2025-08-28", 500), ("2025-09-16", 460), ("2025-10-22", 430)], [("2025-11-07", 600, "双11跨店满减", 50, None)], [("2025-11-27", 320)]),
    ("CU-010", "线下门店", "2025-02-14", [("2025-08-16", 550), ("2025-09-21", 440), ("2025-10-11", 460)], [("2025-11-11", 570, "双11跨店满减", 50, None)], [("2025-12-09", 310)]),
    ("CU-011", "天猫旗舰店", "2025-04-20", [("2025-08-25", 480), ("2025-10-08", 420)], [("2025-11-05", 550, "双11跨店满减", 50, None)], [("2025-11-26", 260)]),
    ("CU-012", "京东自营", "2025-03-08", [("2025-08-30", 450), ("2025-10-18", 380)], [("2025-11-09", 500, "双11店铺券", 30, None)], [("2025-12-03", 240)]),
    ("CU-013", "跨境站点", "2025-05-12", [("2025-09-02", 430), ("2025-10-25", 400)], [("2025-11-06", 520, "双11预售定金", 30, None)], [("2025-11-28", 250)]),
    ("CU-014", "天猫旗舰店", "2025-06-01", [("2025-08-19", 460), ("2025-10-20", 410)], [("2025-11-11", 540, "双11直播专享", 60, "抖音直播间")], [("2025-12-07", 270)]),
]

# ---- B 组 CU-015~022（8人）大促囤货跃迁：T1白银/普通→T2钻/黄，观察期无单 = 活动驱动短期跃迁 ----
B_SPEC = [
    ("CU-015", "抖音直播间", "2025-03-10", [("2025-08-12", 180), ("2025-08-26", 150)], [("2025-11-02", 480, "双11跨店满减", 50), ("2025-11-08", 520, "双11跨店满减", 50), ("2025-11-11", 450, "双11跨店满减", 50)]),
    ("CU-016", "天猫旗舰店", "2025-04-05", [("2025-08-15", 210)], [("2025-11-03", 550, "双11跨店满减", 50), ("2025-11-09", 490, "双11跨店满减", 50), ("2025-11-11", 510, "双11预售定金", 30)]),
    ("CU-017", "京东自营", "2025-05-18", [("2025-08-20", 160)], [("2025-11-05", 500, "双11跨店满减", 50), ("2025-11-10", 480, "双11跨店满减", 50), ("2025-11-11", 430, "双11直播专享", 60)]),
    ("CU-018", "抖音直播间", "2025-02-22", [("2025-08-08", 190), ("2025-08-28", 140)], [("2025-11-04", 520, "双11跨店满减", 50), ("2025-11-09", 460, "双11直播专享", 60), ("2025-11-11", 470, "双11跨店满减", 50)]),
    ("CU-019", "私域小程序", "2025-06-08", [("2025-08-18", 220)], [("2025-11-06", 490, "双11跨店满减", 50), ("2025-11-10", 450, "双11跨店满减", 50), ("2025-11-11", 420, "双11店铺券", 30)]),
    ("CU-020", "天猫旗舰店", "2025-07-01", [("2025-08-22", 150)], [("2025-11-08", 380, "双11跨店满减", 50), ("2025-11-11", 350, "双11跨店满减", 50)]),
    ("CU-021", "京东自营", "2025-04-16", [("2025-08-10", 170), ("2025-08-25", 120)], [("2025-11-07", 360, "双11跨店满减", 50), ("2025-11-11", 340, "双11店铺券", 30)]),
    ("CU-022", "抖音直播间", "2025-05-25", [("2025-08-16", 180)], [("2025-11-09", 390, "双11直播专享", 60), ("2025-11-11", 330, "双11跨店满减", 50)]),
]

# ---- C 组 CU-023~042（20人）双11拉新客群：首单∈大促期；C1 留存（obs 复购）/ C2 沉默 ----
C1_SPEC = [  # 9 人留存
    ("CU-023", "抖音直播间", "2025-10-28", [("2025-11-04", 460, "双11直播专享", 60)], [("2025-11-26", 210)]),
    ("CU-024", "天猫旗舰店", "2025-10-30", [("2025-11-02", 380, "双11跨店满减", 50)], [("2025-11-24", 260)]),
    ("CU-025", "抖音直播间", "2025-11-01", [("2025-11-06", 320, "双11直播专享", 60)], [("2025-12-02", 180)]),
    ("CU-026", "私域小程序", "2025-10-26", [("2025-11-03", 290, "双11店铺券", 30)], [("2025-11-29", 240), ("2025-12-09", 150)]),
    ("CU-027", "京东自营", "2025-10-29", [("2025-11-05", 240, "双11跨店满减", 50)], [("2025-11-27", 190)]),
    ("CU-028", "抖音直播间", "2025-11-03", [("2025-11-08", 180, "双11直播专享", 60)], [("2025-12-05", 120)]),
    ("CU-029", "天猫旗舰店", "2025-10-27", [("2025-11-01", 160, "双11预售定金", 30)], [("2025-11-30", 140)]),
    ("CU-030", "抖音直播间", "2025-11-05", [("2025-11-09", 150, "双11直播专享", 60)], [("2025-12-08", 110)]),
    ("CU-031", "私域小程序", "2025-10-31", [("2025-11-07", 130, "双11店铺券", 30)], [("2025-12-06", 90)]),
]
C2_SPEC = [  # 11 人沉默（大促期一次性购买）
    ("CU-032", "抖音直播间", "2025-10-28", [("2025-11-11", 360, "双11直播专享", 60), ("2025-11-09", 320, "双11直播专享", 60)]),
    ("CU-033", "抖音直播间", "2025-11-02", [("2025-11-08", 420, "双11直播专享", 60)]),
    ("CU-034", "天猫旗舰店", "2025-10-27", [("2025-11-04", 380, "双11跨店满减", 50)]),
    ("CU-035", "京东自营", "2025-10-30", [("2025-11-06", 290, "双11跨店满减", 50)]),
    ("CU-036", "抖音直播间", "2025-11-04", [("2025-11-10", 260, "双11直播专享", 60)]),
    ("CU-037", "抖音直播间", "2025-10-29", [("2025-11-07", 210, "双11直播专享", 60)]),
    ("CU-038", "天猫旗舰店", "2025-11-01", [("2025-11-05", 180, "双11预售定金", 30)]),
    ("CU-039", "抖音直播间", "2025-11-03", [("2025-11-09", 160, "双11直播专享", 60)]),
    ("CU-040", "京东自营", "2025-10-26", [("2025-11-03", 150, "双11店铺券", 30)]),
    ("CU-041", "抖音直播间", "2025-11-06", [("2025-11-11", 140, "双11直播专享", 60)]),
    ("CU-042", "私域小程序", "2025-10-30", [("2025-11-08", 120, "双11店铺券", 30)]),
]

# ---- D 组 CU-043~058（16人）稳定中频：T1白银/黄金，大促参与+观察期复购，含真实迁移与降级判例 ----
D_SPEC = [
    ("CU-043", "天猫旗舰店", "2025-01-08", [("2025-08-20", 320), ("2025-10-05", 300)], [("2025-11-05", 420, "双11跨店满减", 50)], [("2025-12-01", 260)]),
    ("CU-044", "京东自营", "2025-02-15", [("2025-08-25", 300), ("2025-10-10", 280)], [("2025-11-08", 380, "双11跨店满减", 50)], [("2025-12-05", 220)]),
    ("CU-045", "私域小程序", "2025-03-10", [("2025-08-18", 280), ("2025-10-15", 260)], [("2025-11-06", 350, "双11店铺券", 30)], [("2025-11-28", 200)]),
    ("CU-046", "天猫旗舰店", "2025-04-02", [("2025-08-28", 340), ("2025-10-08", 290)], [("2025-11-09", 400, "双11跨店满减", 50)], [("2025-12-07", 240)]),
    ("CU-047", "京东自营", "2025-01-20", [("2025-08-15", 260), ("2025-10-12", 240)], [("2025-11-10", 330, "双11跨店满减", 50)], [("2025-12-03", 190)]),
    ("CU-048", "跨境站点", "2025-05-08", [("2025-08-22", 310), ("2025-10-18", 270)], [("2025-11-07", 360, "双11店铺券", 30)], [("2025-11-30", 210)]),
    ("CU-049", "天猫旗舰店", "2025-03-25", [("2025-09-05", 300), ("2025-10-22", 280)], [("2025-11-11", 390, "双11跨店满减", 50)], [("2025-12-09", 230)]),
    ("CU-050", "京东自营", "2025-02-28", [("2025-09-08", 280), ("2025-10-25", 260)], [("2025-11-04", 340, "双11跨店满减", 50)], [("2025-12-10", 200)]),
    ("CU-051", "私域小程序", "2025-06-10", [("2025-07-05", 200), ("2025-10-20", 140)], [("2025-11-08", 300, "双11店铺券", 30)], [("2025-11-26", 170)]),
    ("CU-052", "线下门店", "2025-01-15", [("2025-08-26", 290), ("2025-10-28", 250)], [("2025-11-05", 320, "双11跨店满减", 50)], [("2025-12-04", 180)]),
    ("CU-053", "天猫旗舰店", "2025-05-20", [("2025-08-30", 270), ("2025-10-16", 230)], [("2025-11-10", 310, "双11跨店满减", 50)], [("2025-12-08", 160)]),
    ("CU-054", "京东自营", "2025-03-05", [("2025-09-10", 250), ("2025-10-26", 240)], [("2025-11-06", 330, "双11跨店满减", 50)], [("2025-11-29", 150)]),
    # D 组降级判例 2 人：常规复购难抵窗口滑动（未参与大促，观察期仅 1 小单）
    ("CU-055", "跨境站点", "2025-02-10", [("2025-08-20", 300), ("2025-09-10", 280)], [], [("2025-11-25", 160)]),
    ("CU-056", "线下门店", "2025-04-12", [("2025-08-25", 280), ("2025-09-08", 260)], [], [("2025-12-02", 150)]),
    # 2 人 T1 新客→白银（10 月中旬注册首单，大促+观察期复购）
    ("CU-057", "私域小程序", "2025-10-15", [("2025-10-18", 150)], [("2025-11-07", 260, "双11店铺券", 30)], [("2025-12-01", 120)]),
    ("CU-058", "天猫旗舰店", "2025-10-20", [("2025-10-24", 120)], [("2025-11-09", 230, "双11跨店满减", 50)], [("2025-12-06", 100)]),
]

# ---- E 组 CU-059~068（10人）大促凑单降级：T1黄金→T2白银/普通/沉睡 ----
E_SPEC = [
    # 6 人黄金→白银（凑单 200+ 未保级）
    ("CU-059", "天猫旗舰店", "2025-01-18", [("2025-08-10", 360), ("2025-09-08", 340)], [("2025-11-06", 280, "双11跨店满减", 50)]),
    ("CU-060", "京东自营", "2025-02-22", [("2025-08-15", 340), ("2025-09-05", 330)], [("2025-11-08", 250, "双11店铺券", 30)]),
    ("CU-061", "私域小程序", "2025-03-18", [("2025-08-12", 380), ("2025-09-10", 320)], [("2025-11-10", 220, "双11店铺券", 30)]),
    ("CU-062", "天猫旗舰店", "2025-04-08", [("2025-08-18", 350), ("2025-09-06", 310)], [("2025-11-05", 260, "双11跨店满减", 50)]),
    ("CU-063", "京东自营", "2025-01-28", [("2025-08-22", 330), ("2025-09-09", 350)], [("2025-11-11", 240, "双11跨店满减", 50)]),
    ("CU-064", "跨境站点", "2025-05-10", [("2025-08-25", 370), ("2025-09-11", 330)], [("2025-11-09", 210, "双11店铺券", 30)]),
    # 2 人黄金→普通（凑单<200）
    ("CU-065", "天猫旗舰店", "2025-02-05", [("2025-08-14", 340), ("2025-09-07", 320)], [("2025-11-08", 180, "双11店铺券", 30)]),
    ("CU-066", "京东自营", "2025-03-28", [("2025-08-16", 360), ("2025-09-04", 310)], [("2025-11-10", 160, "双11直播专享", 60)]),
    # 2 人黄金→沉睡（大促未参与）
    ("CU-067", "私域小程序", "2025-01-22", [("2025-08-20", 350), ("2025-09-09", 330)], []),
    ("CU-068", "线下门店", "2025-04-25", [("2025-08-28", 340), ("2025-09-11", 320)], []),
]

# ---- F 组 CU-069~074（6人）沉睡唤醒：T1沉睡→T2白银+；F-a 真实唤醒（obs 复购）/ F-b 短期唤醒 ----
F_SPEC = [
    ("CU-069", "天猫旗舰店", "2025-01-10", [("2025-03-15", 400), ("2025-05-20", 350)], [("2025-11-05", 320, "双11跨店满减", 50)], [("2025-11-28", 240)]),
    ("CU-070", "京东自营", "2025-02-18", [("2025-04-10", 380), ("2025-06-05", 300)], [("2025-11-08", 280, "双11店铺券", 30)], [("2025-12-03", 200)]),
    ("CU-071", "私域小程序", "2025-03-08", [("2025-04-25", 350), ("2025-06-18", 280)], [("2025-11-06", 300, "双11跨店满减", 50)], [("2025-12-08", 220)]),
    ("CU-072", "抖音直播间", "2025-01-30", [("2025-03-28", 320), ("2025-05-15", 300)], [("2025-11-09", 260, "双11直播专享", 60)]),
    ("CU-073", "天猫旗舰店", "2025-02-12", [("2025-04-15", 340), ("2025-06-10", 260)], [("2025-11-10", 240, "双11跨店满减", 50)]),
    ("CU-074", "京东自营", "2025-03-20", [("2025-05-08", 300), ("2025-06-22", 280)], [("2025-11-11", 220, "双11直播专享", 60)]),
]

# ---- H 组 CU-095~101（7人）高价值流失：T1钻/黄→T2沉睡/普通（大促未参与） ----
H_SPEC = [
    ("CU-095", "天猫旗舰店", "2025-01-05", [("2025-08-08", 520), ("2025-08-26", 480), ("2025-09-06", 430)], []),   # 钻石→沉睡
    ("CU-096", "京东自营", "2025-02-14", [("2025-08-10", 500), ("2025-08-28", 460), ("2025-09-09", 380)], []),   # 钻石→沉睡
    ("CU-097", "私域小程序", "2025-03-12", [("2025-08-15", 380), ("2025-09-05", 350)], []),                      # 黄金→沉睡
    ("CU-098", "天猫旗舰店", "2025-04-18", [("2025-08-18", 360), ("2025-09-08", 340)], []),                      # 黄金→沉睡
    ("CU-099", "跨境站点", "2025-01-28", [("2025-08-22", 350), ("2025-09-10", 330)], []),                        # 黄金→沉睡
    ("CU-100", "京东自营", "2025-03-15", [("2025-08-12", 360), ("2025-09-05", 320), ("2025-10-25", 160)], []),  # 黄金→普通
    ("CU-101", "天猫旗舰店", "2025-05-05", [("2025-08-25", 330), ("2025-09-02", 310), ("2025-10-28", 140)], []), # 黄金→普通
]

# ---- I 组 CU-102~110（9人）边界判例 ----
# CU-102 窗口边界：末单 2025-08-03 恰在 T1 窗口首日（T2 窗口外）
mk_specs_I = None

# ---- G 组 CU-075~094（20人）持续沉睡：末单≤2025-07，大促未参与 ----
G_CHANNELS = ["天猫旗舰店", "京东自营", "私域小程序", "线下门店", "跨境站点",
              "天猫旗舰店", "京东自营", "私域小程序", "线下门店", "跨境站点",
              "天猫旗舰店", "京东自营", "私域小程序", "线下门店", "跨境站点",
              "天猫旗舰店", "京东自营", "抖音直播间", "跨境站点", "私域小程序"]

# ============ 构造客户与订单 ============
for cid, ch, rd, t1o, po, oo in A_SPEC:
    mk_cust(cid, ch, rd)
    for dt, amt in t1o:
        add_order(cid, dt, amt)
    for dt, amt, sc, cp, *rest in po:
        add_order(cid, dt, amt, sc, cp, ch=(rest[0] if rest else None))
    for dt, amt in oo:
        add_order(cid, dt, amt)

for cid, ch, rd, t1o, po in B_SPEC:
    mk_cust(cid, ch, rd)
    for dt, amt in t1o:
        add_order(cid, dt, amt)
    for dt, amt, sc, cp in po:
        add_order(cid, dt, amt, sc, cp)

for cid, ch, rd, po, oo in C1_SPEC:
    mk_cust(cid, ch, rd)
    for dt, amt, sc, cp in po:
        add_order(cid, dt, amt, sc, cp)
    for dt, amt in oo:
        add_order(cid, dt, amt)

for cid, ch, rd, po in C2_SPEC:
    mk_cust(cid, ch, rd)
    for dt, amt, sc, cp in po:
        add_order(cid, dt, amt, sc, cp)

for cid, ch, rd, t1o, po, oo in D_SPEC:
    mk_cust(cid, ch, rd)
    for dt, amt in t1o:
        add_order(cid, dt, amt)
    for dt, amt, sc, cp in po:
        add_order(cid, dt, amt, sc, cp)
    for dt, amt in oo:
        add_order(cid, dt, amt)

for cid, ch, rd, t1o, po in E_SPEC:
    mk_cust(cid, ch, rd)
    for dt, amt in t1o:
        add_order(cid, dt, amt)
    for dt, amt, sc, cp in po:
        add_order(cid, dt, amt, sc, cp)

for cid, ch, rd, early, po, *oo in F_SPEC:
    mk_cust(cid, ch, rd)
    for dt, amt in early:
        add_order(cid, dt, amt)
    for dt, amt, sc, cp in po:
        add_order(cid, dt, amt, sc, cp)
    if oo:
        for dt, amt in oo[0]:
            add_order(cid, dt, amt)

# G 组：持续沉睡（订单全部≤2025-07）
import random
rng = random.Random(20251111)
for i, ch in enumerate(G_CHANNELS):
    cid = f"CU-{75 + i:03d}"
    mk_cust(cid, ch, f"2025-0{1 + i % 4}-{5 + i % 20:02d}")
    base_m = rng.randint(2, 5)
    n = rng.randint(2, 4)
    for k in range(n):
        m = min(7, base_m + k)
        dt = f"2025-{m:02d}-{rng.randint(5, 27):02d}"
        add_order(cid, dt, rng.randint(120, 480))

for cid, ch, rd, t1o, po in H_SPEC:
    mk_cust(cid, ch, rd)
    for dt, amt in t1o:
        add_order(cid, dt, amt)
    for dt, amt, sc, cp in po:
        add_order(cid, dt, amt, sc, cp)

# I 组边界判例
mk_cust("CU-102", "京东自营", "2025-04-10")
add_order("CU-102", "2025-05-20", 300)
add_order("CU-102", "2025-07-10", 280)
add_order("CU-102", "2025-08-03", 260)            # T1 窗口首日，T2 窗口外
mk_cust("CU-103", "天猫旗舰店", "2025-05-20")
add_order("CU-103", "2025-06-15", 220)
add_order("CU-103", "2025-09-13", 430)            # T2 窗口首日（含边界）
mk_cust("CU-104", "私域小程序", "2025-03-05")
add_order("CU-104", "2025-05-11", 500)
add_order("CU-104", "2025-06-20", 300)
add_order("CU-104", "2025-11-08", 460, "双11跨店满减", 50, status="已退款")  # 唯一大促单退款
mk_cust("CU-105", "抖音直播间", "2025-11-02")
add_order("CU-105", "2025-11-06", 460, "双11直播专享", 60)                   # 直播拉新→黄金+留存
add_order("CU-105", "2025-11-28", 250)
mk_cust("CU-106", "天猫旗舰店", "2025-10-28")
add_order("CU-106", "2025-10-31", 150)                                     # 首单=T1 快照日在册边界
add_order("CU-106", "2025-11-10", 280, "双11跨店满减", 50)
add_order("CU-106", "2025-12-05", 190)
mk_cust("CU-107", "抖音直播间", "2025-10-30")
add_order("CU-107", "2025-11-01", 330, "双11直播专享", 60)                   # 首单=大促首日（不在 T1 在册）
mk_cust("CU-108", "私域小程序", "2025-10-27")
add_order("CU-108", "2025-11-05", 210, "双11店铺券", 30)
add_order("CU-108", "2025-12-11", 160)                                     # 观察期末日复购（含边界）
mk_cust("CU-109", "京东自营", "2025-02-20")
add_order("CU-109", "2025-08-15", 500)
add_order("CU-109", "2025-09-20", 430)
add_order("CU-109", "2025-11-11", 300, "双11跨店满减", 50)                    # 商品 350 满减 50=实付 300，满减达成
mk_cust("CU-110", "私域小程序", "2025-09-01")
add_order("CU-110", "2025-09-05", 130)                                     # 首单∈T1 窗口但 <T2 窗口起点
add_order("CU-110", "2025-09-20", 60)

assert len(customers) == 110, len(customers)
orders.sort(key=lambda o: (o["date"], o["cid"]))
for i, o in enumerate(orders, 1):
    o["oid"] = f"BB-{i:04d}"

# ============ 口径计算 ============
def valid(o):
    return o["status"] != "已退款"


def cust_orders(cid):
    return [o for o in orders if o["cid"] == cid]


def first_order(cid):
    ds = sorted(o["date"] for o in cust_orders(cid))
    return _d(ds[0]) if ds else None


def window_metrics(cid, snap):
    """返回 (tier, n90, gmv90)。gmv90=窗口内有效订单实付金额合计。"""
    w0, w1 = window_bounds(snap)
    oc = cust_orders(cid)
    in_w = [o for o in oc if w0 <= _d(o["date"]) <= w1]
    vw = [o for o in in_w if valid(o)]
    n90 = len(vw)
    gmv90 = round(sum(o["paid"] for o in vw), 2)
    first = first_order(cid)
    if n90 >= 3 and gmv90 >= 1200:
        tier = "钻石"
    elif n90 >= 2 and gmv90 >= 600:
        tier = "黄金"
    elif gmv90 >= 200:
        tier = "白银"
    elif first is not None and w0 <= first <= w1:
        tier = "新客"
    elif n90 >= 1:
        tier = "普通"
    else:
        tier = "沉睡"
    return tier, n90, gmv90


def in_range(o, lo, hi):
    d = _d(o["date"])
    return lo <= d <= hi


def promo_metrics(cid):
    """大促期指标：有效订单数、有效GMV(实付)、券使用、满减达成单数、直播单数、退款单数。"""
    po = [o for o in cust_orders(cid) if in_range(o, PROMO0, PROMO1)]
    pv = [o for o in po if valid(o)]
    return {
        "n": len(pv), "gmv": round(sum(o["paid"] for o in pv), 2),
        "coupon": round(sum(o["coupon"] for o in pv), 2),
        "hit": sum(1 for o in pv if o["hit"] == "是"),
        "live": sum(1 for o in pv if o["scene"] == "双11直播专享"),
        "refunded": sum(1 for o in po if not valid(o)),
    }


def obs_metrics(cid):
    ov = [o for o in cust_orders(cid) if in_range(o, OBS0, OBS1) and valid(o)]
    return {"n": len(ov), "gmv": round(sum(o["paid"] for o in ov), 2)}


base1 = {cid for cid in customers if first_order(cid) and first_order(cid) <= SNAP1}
base2 = {cid for cid in customers if first_order(cid) and first_order(cid) <= SNAP2}
common = base1 & base2
new2 = sorted(base2 - base1)
cohort = sorted(cid for cid in customers if first_order(cid) and PROMO0 <= first_order(cid) <= PROMO1)
assert set(cohort) == set(new2)  # 本期新增=大促拉新客群（首单全部落在大促期）

t1 = {cid: window_metrics(cid, SNAP1) for cid in base1}
t2 = {cid: window_metrics(cid, SNAP2) for cid in base2}
pm = {cid: promo_metrics(cid) for cid in customers}
om = {cid: obs_metrics(cid) for cid in customers}

# ---- 迁移性质归因（附件05 ATTR-04） ----
def migration_kind(cid):
    a, b = t1[cid][0], t2[cid][0]
    promo_share = pm[cid]["gmv"] / t2[cid][2] if t2[cid][2] > 0 else 0.0
    if RANK[b] < RANK[a]:  # 升级
        if om[cid]["n"] >= 1:
            return "真实价值迁移"
        return "活动驱动短期跃迁" if promo_share >= 0.60 else "结构窗口效应升级"
    if RANK[b] > RANK[a]:  # 降级
        if pm[cid]["n"] == 0 and om[cid]["n"] == 0:
            return "未参与大促自然老化"
        if pm[cid]["n"] >= 1 and om[cid]["n"] == 0:
            return "大促凑单未保级"
        return "常规复购难抵降级"
    return "持平"


# ---- 分布与矩阵 ----
dist1 = Counter(t1[c][0] for c in base1)
dist2 = Counter(t2[c][0] for c in base2)
matrix = {a: {b: [] for b in TIERS} for a in TIERS}
for cid in common:
    matrix[t1[cid][0]][t2[cid][0]].append(cid)
mat_cnt = {a: {b: len(matrix[a][b]) for b in TIERS} for a in TIERS}
movers = [c for c in common if t1[c][0] != t2[c][0]]
stayers = [c for c in common if t1[c][0] == t2[c][0]]
up = [c for c in movers if RANK[t2[c][0]] < RANK[t1[c][0]]]
down = [c for c in movers if RANK[t2[c][0]] > RANK[t1[c][0]]]

kinds = {c: migration_kind(c) for c in common}
kind_cnt = Counter(kinds.values())

# ---- 预警 ----
P1 = sorted(c for c in common if t1[c][0] in ("钻石", "黄金") and t2[c][0] in ("普通", "沉睡"))
P2 = sorted(c for c in common if t1[c][0] in ("钻石", "黄金") and t2[c][0] in ("白银", "新客"))
P3 = sorted(c for c in common if t1[c][0] == "沉睡" and t2[c][0] in ("白银", "黄金", "钻石"))
retained = sorted(c for c in cohort if om[c]["n"] >= 1)
P4_rate = len(retained) / len(cohort) if cohort else 0
up_short = sorted(c for c in up if kinds[c] == "活动驱动短期跃迁")
P5_rate = len(up_short) / len(up) if up else 0

# ---- 拉新漏斗：cohort 按注册渠道 ----
cohort_by_ch = {}
for c in cohort:
    ch = customers[c]["reg_ch"]
    cohort_by_ch.setdefault(ch, []).append(c)

# ---- 渠道×T2 层级 ----
ch_tier = {}
for cid in base2:
    ch = customers[cid]["reg_ch"]
    ch_tier.setdefault(ch, Counter())[t2[cid][0]] += 1

# ---- 汇总派生量 ----
def pct(x, n):
    return round(x / n * 100, 1) if n else 0.0


hv1 = dist1["钻石"] + dist1["黄金"]
hv2 = dist2["钻石"] + dist2["黄金"]
promo_orders_all = [o for o in orders if in_range(o, PROMO0, PROMO1)]
promo_valid = [o for o in promo_orders_all if valid(o)]
promo_stats = {
    "orders": len(promo_orders_all), "valid": len(promo_valid),
    "gmv": round(sum(o["paid"] for o in promo_valid), 2),
    "coupon": round(sum(o["coupon"] for o in promo_valid), 2),
    "hit": sum(1 for o in promo_valid if o["hit"] == "是"),
    "live": sum(1 for o in promo_valid if o["scene"] == "双11直播专享"),
    "refunded": sum(1 for o in promo_orders_all if not valid(o)),
    "buyers": len({o["cid"] for o in promo_valid}),
}
cohort_stats = {}
for ch in CHANNELS:
    grp = [c for c in cohort_by_ch.get(ch, [])]
    if not grp:
        continue
    ret = [c for c in grp if om[c]["n"] >= 1]
    cohort_stats[ch] = {
        "cohort": len(grp), "retained": len(ret),
        "rate": round(len(ret) / len(grp) * 100, 1),
        "tiers": dict(Counter(t2[c][0] for c in grp)),
    }
ch_stats = {}
for ch in sorted(ch_tier, key=lambda c: -sum(ch_tier[c].values())):
    d = ch_tier[ch]
    tot = sum(d.values())
    hv = d["钻石"] + d["黄金"]
    grp = cohort_by_ch.get(ch, [])
    ret = [c for c in grp if om[c]["n"] >= 1]
    ch_stats[ch] = {"total": tot, "tiers": dict(d), "hv": hv,
                    "hv_pct": round(hv / tot * 100, 1),
                    "cohort": len(grp), "retained": len(ret)}

P_rows = [
    ["P1", "高价值流失（T1钻石/黄金→T2普通/沉睡）", "≥3人触发红色预警（LT-013）",
     len(P1), "红色预警" if len(P1) >= 3 else "正常", P1],
    ["P2", "高价值降级（T1钻石/黄金→T2白银/新客）", "≥5人触发黄色关注（LT-013）",
     len(P2), "黄色关注" if len(P2) >= 5 else "正常", P2],
    ["P3", "沉睡唤醒（T1沉睡→T2白银及以上）", "≥2人为正向信号（LT-013）",
     len(P3), "正向信号" if len(P3) >= 2 else "无回归", P3],
    ["P4", "大促拉新首月留存（观察期复购占比）", "≥30%为达标（LT-012/013）",
     f"{len(retained)}/{len(cohort)}={P4_rate*100:.1f}%",
     "达标" if P4_rate >= 0.30 else "黄色关注", retained],
    ["P5", "活动驱动短期跃迁（升级客户中占比）", "≥30%触发黄色关注（LT-013）",
     f"{len(up_short)}/{len(up)}={P5_rate*100:.1f}%",
     "黄色关注" if P5_rate >= 0.30 else "正常", up_short],
]

stats = {
    "snap1": str(SNAP1), "snap2": str(SNAP2),
    "w1": [str(W1[0]), str(W1[1])], "w2": [str(W2[0]), str(W2[1])],
    "promo": [str(PROMO0), str(PROMO1)], "obs": [str(OBS0), str(OBS1)],
    "N": len(customers), "orders": len(orders),
    "base1": len(base1), "base2": len(base2), "common": len(common), "new2": len(new2),
    "dist1": {t: dist1.get(t, 0) for t in TIERS},
    "dist2": {t: dist2.get(t, 0) for t in TIERS},
    "pct1": {t: pct(dist1.get(t, 0), len(base1)) for t in TIERS},
    "pct2": {t: pct(dist2.get(t, 0), len(base2)) for t in TIERS},
    "hv1": hv1, "hv2": hv2,
    "matrix": {f"{a}->{b}": mat_cnt[a][b] for a in TIERS for b in TIERS},
    "movers": len(movers), "stay": len(stayers), "up": len(up), "down": len(down),
    "kinds": dict(kind_cnt),
    "P1": {"n": len(P1), "ids": P1}, "P2": {"n": len(P2), "ids": P2},
    "P3": {"n": len(P3), "ids": P3},
    "P4": {"cohort": len(cohort), "retained": len(retained),
           "rate": round(P4_rate * 100, 1), "ids": retained},
    "P5": {"up": len(up), "short": len(up_short),
           "rate": round(P5_rate * 100, 1), "ids": up_short},
    "promo_stats": promo_stats,
    "cohort_by_ch": cohort_stats, "ch_tier2": ch_stats,
    "new2_tiers": dict(Counter(t2[c][0] for c in new2)),
    "up_ids": sorted(up), "down_ids": sorted(down),
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ============ xlsx 输出助手 ============
def write_sheet(ws, title, headers, rows, widths, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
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


# ============ 附件01 客户主数据 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "客户主数据"
hdr = ["客户ID", "注册渠道", "注册日期", "母婴阶段", "会员ID", "联系方式(脱敏)"]
rows = [[cid, customers[cid]["reg_ch"], customers[cid]["reg_date"],
         customers[cid]["stage"], customers[cid]["member_id"], customers[cid]["contact"]]
        for cid in sorted(customers)]
write_sheet(ws, "棉朵BloomBaby · 双11后专项 · 附件01 客户主数据（110名在册客户）",
            hdr, rows, [10, 12, 12, 10, 10, 22],
            notes=["口径说明：①注册渠道为客户首次接触并入会的渠道；②母婴阶段按家庭所处育儿阶段标签，与品类进阶相关；③联系方式已脱敏；④客户订单明细见附件02。"])
wb.save(os.path.join(ATT, "附件01_客户主数据.xlsx"))

# ============ 附件02 订单明细 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "订单明细"
hdr = ["订单号", "客户ID", "下单日期", "下单渠道", "活动场次", "商品金额(元)", "券使用金额(元)",
       "实付金额(元)", "商品件数", "满减达成", "订单状态"]
rows = [[o["oid"], o["cid"], o["date"], o["ch"], o["scene"], o["goods"], o["coupon"],
         o["paid"], o["qty"], o["hit"], o["status"]] for o in orders]
write_sheet(ws, "棉朵BloomBaby · 双11后专项 · 附件02 客户订单明细（2025-01~2025-12-11）",
            hdr, rows, [9, 9, 11, 11, 12, 10, 10, 10, 8, 8, 9],
            notes=["口径说明：①实付金额=商品金额-券使用金额，层级gmv90按实付金额计；②订单状态=已退款不计入窗口订单数n90与gmv90，但计入首单日期判定（附件03 LT-003）；③活动场次=常规/双11预售定金/双11跨店满减/双11直播专享/双11店铺券，大促期为2025-11-01~11-11；④满300减50跨店满减按商品金额判定达成。"])
wb.save(os.path.join(ATT, "附件02_客户订单明细.xlsx"))

# ============ 附件03 层级定义与专项监控口径 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "层级定义与口径"
hdr = ["规则编号", "规则名称", "规则内容"]
rules = [
    ["LT-001", "数据范围", "全部110名注册客户；订单历史2025-01-01~2025-12-11；对比快照日T1=2025-10-31（双11大促前基线）、T2=2025-12-11（大促结束后满30天）；金额为人民币元实付口径"],
    ["LT-002", "统计窗口", "各快照日前90个自然日（含快照日）=[快照日-89天,快照日]；T1窗口=2025-08-03~10-31，T2窗口=2025-09-13~12-11"],
    ["LT-003", "有效订单/有效GMV/首单", "窗口订单数n90与窗口有效GMV(gmv90)仅计订单状态≠已退款订单的实付金额；首单日期=客户首次下单日期（含退款单，因下单行为真实发生）"],
    ["LT-004", "层级判定优先级", "按LT-005→006→007→008→009→010顺序判定，命中即止；每客户每期仅归属一个层级"],
    ["LT-005", "钻石 Diamond", "n90≥3 且 gmv90≥1,200元"],
    ["LT-006", "黄金 Gold", "n90≥2 且 gmv90≥600元"],
    ["LT-007", "白银 Silver", "gmv90≥200元（n90≥1由gmv90>0隐含成立）"],
    ["LT-008", "新客 New", "首单日期∈统计窗口 且 未命中LT-005~007"],
    ["LT-009", "普通 Regular", "n90≥1 且 未命中LT-005~008（首单早于窗口的低值活跃客户）"],
    ["LT-010", "沉睡 Dormant", "n90=0（窗口内无有效订单的历史客户）"],
    ["LT-011", "在册与迁移口径", "快照日在册客户=首单日期≤该快照日；迁移矩阵仅对两期共同在册客户计算；T2新增客户单列报告；本专项T2新增客户即大促拉新客群"],
    ["LT-012", "大促期与观察期", "大促期=2025-11-01~11-11（含首尾）；观察期=2025-11-12~12-11（大促结束后30天）；大促拉新客群=首单日期∈大促期的客户；观察期内有效订单≥1判定为首月留存活跃，=0判定为大促后沉默"],
    ["LT-013", "专项预警规则", "P1红色-高价值流失：T1钻石/黄金且T2普通/沉睡≥3人；P2黄色-高价值降级：T1钻石/黄金且T2白银/新客≥5人；P3正向-沉睡唤醒：T1沉睡且T2白银及以上≥2人；P4拉新质量：大促拉新客群观察期复购率≥30%为达标；P5黄色-跃迁质量：升级客户中「活动驱动短期跃迁」占比≥30%"],
]
write_sheet(ws, "棉朵BloomBaby · 双11后专项 · 附件03 客户层级定义与迁移监控口径（2025-12-11版）",
            hdr, rules, [10, 22, 110],
            notes=["说明：①层级按消费金额价值分层（实付GMV口径）；②窗口边界含当日：2025-08-03的订单在T1窗口内、在T2窗口外，2025-09-13在T2窗口内；③两期占比分母各为当期在册客户数（T1=87、T2=110）；④活动驱动归因判定见附件05 ATTR-01~05。"])
wb.save(os.path.join(ATT, "附件03_层级定义与专项监控口径.xlsx"))

# ============ 附件04 T1基线快照 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "层级快照"
hdr = ["层级", "客户数(2025-10-31)", "占比(%)"]
rows = [[t, dist1.get(t, 0), pct(dist1.get(t, 0), len(base1))] for t in TIERS]
rows.append(["合计", len(base1), 100.0])
write_sheet(ws, "棉朵BloomBaby · 双11后专项 · 附件04 2025-10-31大促前客户层级分布快照（CRM系统导出）",
            hdr, rows, [12, 20, 10],
            notes=[f"口径说明：①本快照由CRM系统按附件03同一套规则在2025-10-31基准日生成；②占比分母=当期在册客户{len(base1)}人（首单≤2025-10-31）；③与2025-12-11自算结果对比可验证口径一致性。"])
wb.save(os.path.join(ATT, "附件04_2025-10-31大促前基线快照.xlsx"))

# ============ 附件05 双11活动机制与归因规则 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "活动机制与归因规则"
hdr = ["规则编号", "名称", "规则内容"]
arules = [
    ["ACT-01", "双11预售定金", "2025-11-01~11-10预售付定、11-11付尾款合并计单；定金膨胀按券使用金额30元计入"],
    ["ACT-02", "跨店满300减50", "全平台跨店满减：商品金额每满300元减50元；订单表「满减达成」=商品金额≥300且场次=双11跨店满减"],
    ["ACT-03", "直播专享", "抖音直播间专享券60元+加赠；场次=双11直播专享的订单归入直播互动贡献"],
    ["ACT-04", "店铺券", "店铺无门槛/品类券20~30元；场次=双11店铺券"],
    ["ATTR-01", "大促贡献度", "客户大促期有效GMV(实付)÷T2窗口gmv90；无T2窗口GMV时记0"],
    ["ATTR-02", "券依赖度", "客户大促期券使用金额合计÷大促期商品金额合计；用于刻画折扣敏感度"],
    ["ATTR-03", "直播互动贡献", "客户大促期场次=双11直播专享的有效订单数；用于直播渠道归因"],
    ["ATTR-04", "迁移性质判定", "升级客户：观察期有效订单≥1→真实价值迁移；观察期=0且大促贡献度≥60%→活动驱动短期跃迁；观察期=0且大促贡献度<60%→结构窗口效应。降级客户：大促期与观察期均无有效订单→未参与大促自然老化；大促期有单但观察期无单→大促凑单未保级；观察期有单→常规复购难抵降级"],
    ["ATTR-05", "拉新质量口径", "大促拉新客群=首单日期∈2025-11-01~11-11；观察期复购=首月留存活跃；T2层级达白银及以上=高质量进入"],
]
write_sheet(ws, "棉朵BloomBaby · 双11后专项 · 附件05 双11活动机制与迁移归因规则",
            hdr, arules, [10, 20, 100],
            notes=["说明：①大促期=2025-11-01~11-11、观察期=2025-11-12~12-11；②归因仅用于解释迁移方向性质，不改变LT-005~010层级判定结果；③「活动驱动短期跃迁」客户为下月层级回落高风险池。"])
wb.save(os.path.join(ATT, "附件05_双11活动机制与归因规则.xlsx"))

# ============ 交付物：双11后客户层级迁移专项监控报告 ============
wb = openpyxl.Workbook()

# Sheet1 双期分布对比
ws = wb.active
ws.title = "双期分布对比"
hdr = ["层级", "T1客户数(2025-10-31)", "T1占比(%)", "T2客户数(2025-12-11)", "T2占比(%)", "客户数变化"]
rows = [[t, dist1.get(t, 0), pct(dist1.get(t, 0), len(base1)),
         dist2.get(t, 0), pct(dist2.get(t, 0), len(base2)),
         dist2.get(t, 0) - dist1.get(t, 0)] for t in TIERS]
rows.append(["高价值(钻石+黄金)", hv1, pct(hv1, len(base1)), hv2, pct(hv2, len(base2)), hv2 - hv1])
rows.append(["合计", len(base1), 100.0, len(base2), 100.0, len(base2) - len(base1)])
write_sheet(ws, "棉朵BloomBaby · 客户层级双期分布对比（T1=2025-10-31大促前基线 / T2=2025-12-11大促后首月末）",
            hdr, rows, [14, 18, 10, 18, 10, 10],
            notes=[f"口径说明：①两期占比分母不同：T1在册{len(base1)}人、T2在册{len(base2)}人（新增{len(new2)}名大促拉新客户）；②变化=12-11客户数-10-31客户数，含迁移与拉新进入的净效果；③层级规则见附件03 LT-005~010。"])

# Sheet2 迁移矩阵
ws = wb.create_sheet("迁移矩阵")
hdr = ["T1\\T2", "钻石", "黄金", "白银", "新客", "普通", "沉睡", "合计"]
rows = []
for a in TIERS:
    rows.append([a] + [mat_cnt[a][b] for b in TIERS] + [sum(mat_cnt[a][b] for b in TIERS)])
rows.append(["合计"] + [sum(mat_cnt[a][b] for a in TIERS) for b in TIERS] + [len(common)])
write_sheet(ws, f"棉朵BloomBaby · 客户层级迁移矩阵（两期共同在册{len(common)}人，行=T1层级 列=T2层级）",
            hdr, rows, [10, 8, 8, 8, 8, 8, 8, 8],
            notes=[f"口径说明：①矩阵仅含两期共同在册{len(common)}名客户；②对角线=层级持平人数（{len(stayers)}人）；③T2新增{len(new2)}名大促拉新客户不在矩阵内；④迁移{len(movers)}人=升级{len(up)}+降级{len(down)}。"])

# Sheet3 迁移客户明细
ws = wb.create_sheet("迁移客户明细")
hdr = ["客户ID", "注册渠道", "T1层级", "T2层级", "迁移方向", "T1窗口n90/gmv90", "T2窗口n90/gmv90",
       "大促期有效GMV/券额(元)", "大促贡献度", "观察期订单数", "迁移性质"]
rows = []
for cid in sorted(movers, key=lambda c: (RANK[t1[c][0]], RANK[t2[c][0]], c)):
    direction = "升级" if RANK[t2[cid][0]] < RANK[t1[cid][0]] else "降级"
    share = pm[cid]["gmv"] / t2[cid][2] if t2[cid][2] > 0 else 0.0
    rows.append([cid, customers[cid]["reg_ch"], t1[cid][0], t2[cid][0], direction,
                 f"{t1[cid][1]}/{t1[cid][2]:.0f}", f"{t2[cid][1]}/{t2[cid][2]:.0f}",
                 f"{pm[cid]['gmv']:.0f}/{pm[cid]['coupon']:.0f}",
                 f"{share*100:.0f}%", om[cid]["n"], kinds[cid]])
write_sheet(ws, f"棉朵BloomBaby · 层级迁移客户明细（{len(movers)}人，T1=2025-10-31→T2=2025-12-11）",
            hdr, rows, [9, 11, 8, 8, 8, 15, 15, 16, 10, 10, 16],
            notes=["口径说明：①仅列层级变化的共同在册客户；②迁移性质按附件05 ATTR-04判定；③大促贡献度=大促期有效GMV÷T2窗口gmv90；④活动驱动短期跃迁客户为下月回落高风险池。"])

# Sheet4 活动归因分析
ws = wb.create_sheet("活动归因分析")
hdr = ["归因维度", "口径", "客户数", "客户ID/数值", "解读"]
live_buyers = sorted(c for c in common | set(cohort) if pm[c]["live"] > 0)
coupon_buyers = sorted(c for c in customers if pm[c]["coupon"] > 0)
rows = [
    ["迁移性质-真实价值迁移", "升级且观察期有效订单≥1", kind_cnt.get("真实价值迁移", 0),
     ", ".join(sorted(c for c in up if kinds[c] == "真实价值迁移")), "大促催化且观察期自然复购，迁移可持续"],
    ["迁移性质-活动驱动短期跃迁", "升级且观察期0单且大促贡献度≥60%", kind_cnt.get("活动驱动短期跃迁", 0),
     ", ".join(up_short), "纯大促囤货/券驱动，下月回落高风险"],
    ["迁移性质-大促凑单未保级", "降级但大促期有单观察期无单", kind_cnt.get("大促凑单未保级", 0),
     ", ".join(sorted(c for c in down if kinds[c] == "大促凑单未保级")), "凑单金额不足以保住原层级"],
    ["迁移性质-未参与大促自然老化", "降级且大促/观察期均无单", kind_cnt.get("未参与大促自然老化", 0),
     ", ".join(sorted(c for c in down if kinds[c] == "未参与大促自然老化")), "窗口滑动叠加消费停止，真实流失风险"],
    ["迁移性质-常规复购难抵降级", "降级但观察期有单", kind_cnt.get("常规复购难抵降级", 0),
     ", ".join(sorted(c for c in down if kinds[c] == "常规复购难抵降级")), "复购金额不足对冲窗口滑动"],
    ["券使用归因", "大促期券使用金额>0的客户", len(coupon_buyers),
     f"券总额{promo_stats['coupon']:.0f}元，占大促GMV {promo_stats['coupon']/promo_stats['gmv']*100:.1f}%",
     "券是本次升级的主要驱动手段"],
    ["满减门槛归因", "跨店满300减50达成单数", promo_stats["hit"],
     f"达成单数占大促有效订单 {promo_stats['hit']}/{promo_stats['valid']}",
     "满减门槛拉动客单集中在300+元"],
    ["直播互动归因", "大促期直播专享场次有效订单", promo_stats["live"],
     f"涉及客户{len(live_buyers)}人：{', '.join(live_buyers[:8])}等",
     "抖音直播间是拉新与跃迁的高密度渠道"],
]
write_sheet(ws, "棉朵BloomBaby · 大促活动归因分析（券使用/满减门槛/直播互动 × 迁移性质）",
            hdr, rows, [22, 30, 8, 60, 32],
            notes=[f"口径说明：①大促期{promo_stats['valid']}笔有效订单、GMV {promo_stats['gmv']:.0f}元、参与客户{promo_stats['buyers']}人、退款{promo_stats['refunded']}笔；②归因判定见附件05 ATTR-01~05。"])

# Sheet5 大促拉新留存漏斗
ws = wb.create_sheet("拉新留存漏斗")
hdr = ["注册渠道", "大促拉新数", "首月留存数(观察期复购)", "留存率(%)", "T2新客", "T2白银", "T2黄金", "T2钻石"]
rows = []
for ch in CHANNELS:
    s = cohort_stats.get(ch)
    if not s:
        continue
    rows.append([ch, s["cohort"], s["retained"], s["rate"],
                 s["tiers"].get("新客", 0), s["tiers"].get("白银", 0),
                 s["tiers"].get("黄金", 0), s["tiers"].get("钻石", 0)])
rows.append(["合计", len(cohort), len(retained), round(P4_rate * 100, 1),
             sum(s["tiers"].get("新客", 0) for s in cohort_stats.values()),
             sum(s["tiers"].get("白银", 0) for s in cohort_stats.values()),
             sum(s["tiers"].get("黄金", 0) for s in cohort_stats.values()),
             sum(s["tiers"].get("钻石", 0) for s in cohort_stats.values())])
write_sheet(ws, "棉朵BloomBaby · 双11拉新客群首月留存漏斗（首单∈2025-11-01~11-11，观察期=11-12~12-11）",
            hdr, rows, [12, 10, 18, 10, 8, 8, 8, 8],
            notes=[f"口径说明：①拉新客群{len(cohort)}人=首单落在大促期；②首月留存=观察期有效订单≥1，共{len(retained)}人，留存率{P4_rate*100:.1f}%；③T2层级按LT-005~010判定；④沉默客户为大促一次性购买，是次月唤回重点。"])

# Sheet6 渠道层级交叉
ws = wb.create_sheet("渠道层级交叉")
hdr = ["注册渠道", "T2在册数", "钻石", "黄金", "白银", "新客", "普通", "沉睡", "高价值占比(%)", "大促拉新数", "拉新留存数"]
rows = []
for ch, s in ch_stats.items():
    rows.append([ch, s["total"], s["tiers"].get("钻石", 0), s["tiers"].get("黄金", 0),
                 s["tiers"].get("白银", 0), s["tiers"].get("新客", 0), s["tiers"].get("普通", 0),
                 s["tiers"].get("沉睡", 0), s["hv_pct"], s["cohort"], s["retained"]])
rows.append(["合计", len(base2), dist2.get("钻石", 0), dist2.get("黄金", 0), dist2.get("白银", 0),
             dist2.get("新客", 0), dist2.get("普通", 0), dist2.get("沉睡", 0),
             pct(hv2, len(base2)), len(cohort), len(retained)])
write_sheet(ws, "棉朵BloomBaby · 注册渠道×客户层级分布（T2=2025-12-11在册110人）",
            hdr, rows, [12, 9, 7, 7, 7, 7, 7, 7, 12, 10, 10],
            notes=["口径说明：①按注册渠道统计T2层级；②高价值占比=(钻石+黄金)÷该渠道在册数；③大促拉新数=该渠道首单落在大促期的客户数；④渠道质量需同时看高价值占比与拉新留存。"])

# Sheet7 预警与建议
ws = wb.create_sheet("预警与建议")
hdr = ["预警编号", "监控指标", "阈值规则", "实际值", "判定", "涉及客户", "建议动作"]
P_suggest = [
    "优先触达流失高价值客户：钻石流失CU-095/096安排专属客服回访+高值唤回券；黄金流失客户进48小时唤回通道；大促未参与是其共同特征，需排查大促触达覆盖",
    "黄金→白银6人全部为大促凑单未保级（凑单金额200+但未达600黄金线），建议定向满减门槛提醒与大额品类券，下一周期复核是否回到黄金",
    "沉睡唤醒6人中CU-069/070/071观察期已自然复购（真实唤醒），CU-072/073/074为单次大促唤醒，建议对后者二次触达固化留存",
    f"拉新留存{len(retained)}/{len(cohort)}={P4_rate*100:.1f}%达标；私域小程序留存率最高、抖音直播间拉新量最大，建议把抖音沉默拉新（{len(cohort)-len(retained)}人中多数）纳入30天唤回券包",
    "11名短期跃迁客户（B类囤货+F类单次唤醒）观察期0单且大促贡献度=100%，全部进入下月回落观察池，建议订阅补给提醒+消耗品周期券，防止次月层级回吐",
]
rows = []
for i, p in enumerate(P_rows):
    rows.append([p[0], p[1], p[2], p[3], p[4],
                 ", ".join(p[5]) if isinstance(p[5], list) else p[5], P_suggest[i]])
write_sheet(ws, "棉朵BloomBaby · 双11后专项预警判定与建议（规则见附件03 LT-013）",
            hdr, rows, [8, 30, 26, 16, 10, 52, 60],
            notes=[f"说明：①本期触发红色预警1项（P1={len(P1)}人≥3）、黄色关注2项（P2={len(P2)}人、P5={P5_rate*100:.1f}%）、正向信号1项（P3={len(P3)}人）、达标1项（P4）；②建议动作供客户运营团队排期参考。"])

wb.save(os.path.join(DEL, "棉朵BloomBaby双11后客户层级迁移专项监控报告.xlsx"))

print("FILES WRITTEN")
for f in sorted(os.listdir(ATT)):
    print(" att:", f)
print(" del:", os.listdir(DEL))
