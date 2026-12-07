#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467600654116 库存健康与清理工作流 > 监控库存清理进度（P1，meta_hit=true）
场景：棉朵BloomBaby 2026-11 临期与滞销库存清理进度监控——华东/华南/西南/华北4仓×
      天猫/京东/抖音/小程序/门店闪购5渠道，32个SKU、68个批次（辅食/婴幼儿洗护/孕妈营养品/
      纸尿裤），按周判定清理进度状态，分析计划vs实际偏差，识别进度停滞/渠道拒收/效期临界/
      报损超标/库存回流异常并应用升级规则，汇总清理完成率、剩余库存、预计回收金额、
      毛利损失和逾期批次，输出库存清理KPI监控报告。
产出：attachments/ 5 份 xlsx + deliverables/ 1 份含真实 Excel 公式与 OOXML 缓存值的 xlsx
      + tmp/spec.json + tmp/stats.json
全部数字实算，stats.json 计数闭合断言，金额勾稽差=0。
"""
import json
import os
import random
import re
import sys
import zipfile
import xml.etree.ElementTree as ET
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
from xlsx_common import autowidth, wrap_all  # noqa: E402

TID = "7709037467600654116"
ATT = os.path.join(PKG, "attachments")
DEL = os.path.join(PKG, "deliverables")
TMP = HERE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ENTITY = "棉朵BloomBaby"
COMPANY = "棉朵（上海）母婴科技有限公司"

# ---- 时间轴：2026-11 四个监控周（周一~周日）----
REPORT_DATE = date(2026, 11, 30)          # 监控报告基准日：四周窗口全部关闭
WEEKS = [
    ("W1", date(2026, 11, 2),  date(2026, 11, 8)),
    ("W2", date(2026, 11, 9),  date(2026, 11, 15)),
    ("W3", date(2026, 11, 16), date(2026, 11, 22)),
    ("W4", date(2026, 11, 23), date(2026, 11, 29)),
]
N_WEEKS = 4
# ---- 判定阈值（附件01/05 口径）----
DEV_UP = 0.15          # 周偏差率>+15% → 超前
DEV_FLAT = -0.15       # -15%<=dev<=+15% → 按计划
DEV_STALL = -0.50      # dev<-50% → 停滞；-50%<=dev<-15% → 滞后
C_DONE = 1.00          # 批次计划完成率>=100% → 已完成
C_PROGRESS = 0.80      # >=80% → 推进中
C_RISK = 0.50          # >=50% → 滞后风险；<50% → 停滞危急
EXPIRY_CRIT = 3.0      # 报告日剩余效期<=3.0月 → 效期临界
LOSS_RATE_MAX = 0.05   # 批次报损量/期初待清理量>5% → 报损超标
BACKFLOW_RATE_MAX = 0.20  # 批次回流量/max(实际销量,1)>20% → 库存回流异常
STALL_WEEKS_MIN = 2    # 停滞周数>=2 → 进度停滞异常
# 升级规则：L3=异常数>=3 或 (效期临界且停滞危急) 或 (进度停滞且渠道拒收)
#           L2=异常数=2；L1=异常数=1；L0=无异常

D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def q2(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def f2(x): return float(money(x))
def pct6(x): return float(D(x).quantize(Decimal("0.000001"), rounding=ROUND_HALF_UP))
def f6(x): return f"{float(x)*100:.6f}%"
def dt(s): return date.fromisoformat(s)

def add_months(d, m):
    y = d.year + (d.month - 1 + m) // 12
    mo = (d.month - 1 + m) % 12 + 1
    dim = [31, 29 if (y % 4 == 0 and (y % 100 != 0 or y % 400 == 0)) else 28,
           31, 30, 31, 30, 31, 31, 30, 31, 30, 31][mo - 1]
    return date(y, mo, min(d.day, dim))

def split_int(total, weights):
    """整数拆分：total 按 weights(和≈1) 分到 len(weights) 份，最大余数法，合计=total。"""
    n = len(weights)
    sw = sum(weights)
    raw = [total * w / sw for w in weights]
    base = [int(x) for x in raw]
    rem = total - sum(base)
    order = sorted(range(n), key=lambda i: raw[i] - base[i], reverse=True)
    for i in order[:rem]:
        base[i] += 1
    return base

# ============================================================
# 一、主数据：4仓 / 5渠道 / 4品类 / 32 SKU / 68 批次
# ============================================================
WAREHOUSES = [
    ("WH-E",  "华东仓（上海）"),
    ("WH-S",  "华南仓（广州）"),
    ("WH-SW", "西南仓（成都）"),
    ("WH-N",  "华北仓（北京）"),
]
WH_NAME = {w[0]: w[1] for w in WAREHOUSES}
CHANNELS = [
    ("TM", "天猫"),
    ("JD", "京东"),
    ("DY", "抖音"),
    ("XC", "小程序"),
    ("MD", "门店闪购"),
]
CH_NAME = {c[0]: c[1] for c in CHANNELS}
CATEGORIES = ["辅食", "婴幼儿洗护", "孕妈营养品", "纸尿裤"]
# SKU: (编码, 名称, 规格, 品类, 原售价, 单位成本)；所属仓按全局序号 %4 均布（每仓8个SKU、每品类每仓2个）
SKU_ROWS = [
    # ---- 辅食 ×8 ----
    ("F01", "婴幼儿米粉·原味0-6月", "350g罐", "辅食", 68.00, 32.00),
    ("F02", "婴幼儿混合谷物米粉", "350g罐", "辅食", 72.00, 34.00),
    ("F03", "婴幼儿西梅果泥", "100g×6袋", "辅食", 56.00, 26.00),
    ("F04", "婴幼儿胡萝卜蔬菜泥", "100g×6袋", "辅食", 52.00, 24.00),
    ("F05", "婴幼儿猪肉松", "40g×3袋", "辅食", 49.00, 22.00),
    ("F06", "婴幼儿益生元米粉", "300g罐", "辅食", 88.00, 42.00),
    ("F07", "宝宝鳕鱼肠·原味", "20g×5袋", "辅食", 45.00, 20.00),
    ("F08", "婴幼儿桂花藕粉", "200g盒", "辅食", 39.00, 18.00),
    # ---- 婴幼儿洗护 ×8 ----
    ("C01", "婴儿洗发沐浴二合一", "300ml", "婴幼儿洗护", 69.00, 30.00),
    ("C02", "婴儿保湿润肤乳", "200ml", "婴幼儿洗护", 79.00, 36.00),
    ("C03", "婴儿护臀膏", "60g", "婴幼儿洗护", 49.00, 22.00),
    ("C04", "婴幼儿纯水湿巾", "80抽×6包", "婴幼儿洗护", 59.00, 27.00),
    ("C05", "婴儿洗衣液", "1.5L", "婴幼儿洗护", 45.00, 20.00),
    ("C06", "婴儿防晒霜SPF30", "50ml", "婴幼儿洗护", 89.00, 40.00),
    ("C07", "孕产妇温和沐浴露", "500ml", "婴幼儿洗护", 55.00, 24.00),
    ("C08", "宝宝牙胶清洁器", "3支装", "婴幼儿洗护", 35.00, 15.00),
    # ---- 孕妈营养品 ×8 ----
    ("M01", "孕妇复合维生素", "60粒", "孕妈营养品", 129.00, 58.00),
    ("M02", "孕妇DHA藻油", "90粒", "孕妈营养品", 159.00, 72.00),
    ("M03", "孕妇铁剂", "100片", "孕妈营养品", 99.00, 44.00),
    ("M04", "孕妇益生菌粉", "30条", "孕妈营养品", 139.00, 62.00),
    ("M05", "孕妇钙维生素D", "120片", "孕妈营养品", 89.00, 40.00),
    ("M06", "哺乳期多种维生素", "60粒", "孕妈营养品", 119.00, 54.00),
    ("M07", "孕妇叶酸片", "90片", "孕妈营养品", 69.00, 30.00),
    ("M08", "孕产妇营养代餐包", "30袋", "孕妈营养品", 149.00, 68.00),
    # ---- 纸尿裤 ×8 ----
    ("D01", "棉朵纸尿裤·NB码", "76片", "纸尿裤", 109.00, 52.00),
    ("D02", "棉朵纸尿裤·S码", "88片", "纸尿裤", 119.00, 56.00),
    ("D03", "棉朵纸尿裤·M码", "76片", "纸尿裤", 129.00, 60.00),
    ("D04", "棉朵纸尿裤·L码", "44片", "纸尿裤", 139.00, 64.00),
    ("D05", "棉朵纸尿裤·XL码", "30片", "纸尿裤", 149.00, 68.00),
    ("D06", "棉朵夜用纸尿裤·M码", "40片", "纸尿裤", 99.00, 46.00),
    ("D07", "棉朵拉拉裤·M码", "38条", "纸尿裤", 159.00, 74.00),
    ("D08", "棉朵纸尿裤·NB加大包", "108片", "纸尿裤", 139.00, 66.00),
]
assert len(SKU_ROWS) == 32
SKUS = []
for i, (code, name, spec, cat, price, cost) in enumerate(SKU_ROWS):
    SKUS.append(dict(code=code, name=name, spec=spec, cat=cat,
                     price=D(price), cost=D(cost), wh=WAREHOUSES[i % 4][0], idx=i))
SKU_BY_CODE = {s["code"]: s for s in SKUS}
# 批次数分布：4×4 + 3×6 + 2×12 + 1×10 = 68（高动销SKU多批次）
BATCH_PER_SKU = [4] * 4 + [3] * 6 + [2] * 12 + [1] * 10
assert len(BATCH_PER_SKU) == 32 and sum(BATCH_PER_SKU) == 68
SHELF_OPTIONS = {"辅食": [12, 12, 18], "婴幼儿洗护": [18, 24, 24],
                 "孕妈营养品": [24, 24, 36], "纸尿裤": [18, 24, 24]}
Q0_RANGE = {"辅食": (150, 900), "婴幼儿洗护": (200, 1200),
            "孕妈营养品": (100, 700), "纸尿裤": (300, 2200)}
PLAN_WEIGHT_PATTERNS = [
    [0.20, 0.25, 0.25, 0.30], [0.30, 0.30, 0.20, 0.20], [0.25, 0.25, 0.25, 0.25],
    [0.15, 0.35, 0.30, 0.20], [0.35, 0.20, 0.25, 0.20], [0.20, 0.20, 0.35, 0.25],
]
SALES_SHARE_PATTERNS = [
    [0.20, 0.25, 0.25, 0.30], [0.30, 0.30, 0.20, 0.20], [0.25, 0.25, 0.25, 0.25],
    [0.15, 0.35, 0.30, 0.20], [0.35, 0.20, 0.25, 0.20], [0.20, 0.20, 0.35, 0.25],
    [0.30, 0.20, 0.30, 0.20], [0.20, 0.30, 0.25, 0.25],
]


def batch_base_attrs(rng, sku, bi, expiry_crit):
    """生成批次输入属性：生产日期/保质期/到期日/剩余效期/期初量/计划量/折扣/质检/截止周。"""
    cat = sku["cat"]
    if expiry_crit:
        # 效期临界批次：只取保质期<=18月的品类短保批次，到期日先定再倒推生产日期
        shelf = rng.choice([s for s in SHELF_OPTIONS[cat] if s <= 18])
        expiry = date(2026, 12, 25) + timedelta(days=rng.randint(0, 55))  # 剩余效期约0.8~2.6月
        prod = add_months(expiry, -shelf)
        remain_days = (expiry - REPORT_DATE).days
        remain_m = remain_days / 30.4375
        assert prod <= REPORT_DATE and 0.5 <= remain_m <= 2.9, (prod, expiry, remain_m)
    else:
        # 生产日期与保质期：到期日必须晚于报告日且剩余效期>3.4月
        for _ in range(300):
            prod = date(2024, 7, 1) + timedelta(days=rng.randint(0, 820))
            shelf = rng.choice(SHELF_OPTIONS[cat])
            expiry = add_months(prod, shelf)
            remain_m = (expiry - REPORT_DATE).days / 30.4375
            if remain_m > 3.4:
                break
        else:
            raise RuntimeError("expiry sampling failed")
        remain_m = round(remain_m, 2)
    lo, hi = Q0_RANGE[cat]
    q0 = rng.randint(lo, hi)
    qp = int(q0 * rng.uniform(0.62, 0.93))
    qp = max(80, min(q0 - 20, qp))
    discount = round(rng.uniform(0.30, 0.85), 2)
    clear_price = money(D(sku["price"]) * D(discount))
    qc = rng.choices(["合格", "待检", "部分报废"], weights=[0.70, 0.18, 0.12])[0]
    cutoff = rng.choices([2, 3, 4], weights=[0.32, 0.34, 0.34])[0]
    plan_w = list(rng.choice(PLAN_WEIGHT_PATTERNS))
    weekly_plan = split_int(qp, plan_w)
    assert sum(weekly_plan) == qp and min(weekly_plan) >= 1
    return dict(prod=prod, shelf=shelf, expiry=expiry, remain_m=round(remain_m, 2),
                q0=q0, qp=qp, keep=q0 - qp, discount=discount, clear_price=clear_price,
                qc=qc, cutoff=cutoff, weekly_plan=weekly_plan, plan_w=plan_w)


def eligible_channels(b):
    """渠道限制：效期/折扣/质检硬约束，返回可分配渠道代码列表。"""
    sku_price_ok = True
    out = []
    for code, _ in CHANNELS:
        if code == "DY" and b["remain_m"] <= 4.0:
            continue
        if code == "MD" and (b["remain_m"] <= 6.0 or b["qc"] == "部分报废"):
            continue
        if code == "XC" and b["qc"] == "待检":
            continue
        if code == "TM" and b["discount"] < 0.40:
            continue
        out.append(code)
    if not out:
        out = ["TM", "JD"]          # 兜底：至少保留两大渠道
    return out


def channel_limit_note(b, code):
    notes = []
    if code == "DY" and b["remain_m"] <= 6.0:
        notes.append("效期≤6月，抖音限量动销")
    if code == "MD" and b["remain_m"] <= 9.0:
        notes.append("效期≤9月，门店闪购优先清仓")
    if code == "TM" and b["discount"] < 0.50:
        notes.append("折扣<5折，注意平台价格管控")
    if code == "XC" and b["qc"] == "合格":
        notes.append("小程序老客定向清仓")
    if b["qc"] == "部分报废":
        notes.append("残损批次，渠道限量接收")
    return "；".join(notes) if notes else "无"


REJECT_REASONS = ["渠道拒收临期批次", "质检资料不全被退回", "售价低于渠道限价", "渠道库存容量不足顺延"]


def gen_channels(rng, b, sku_code, reject_flag):
    """批次×渠道分配：1~3个渠道，计划量拆分=计划清理量，拒收注入。"""
    elig = eligible_channels(b)
    n_ch = min(len(elig), rng.choices([1, 2, 3], weights=[0.12, 0.48, 0.40])[0])
    chosen = sorted(rng.sample(elig, n_ch))
    w = [rng.random() + 0.05 for _ in chosen]
    plan_parts = split_int(b["qp"], w)
    rows = []
    for code, p in zip(chosen, plan_parts):
        rows.append(dict(batch=sku_code, ch=code, ch_name=CH_NAME[code], plan=p,
                         reject=0, actual=0, discount=b["discount"],
                         note=channel_limit_note(b, code), reason=""))
    if reject_flag and rows:
        ri = rng.randrange(len(rows))
        r = rows[ri]
        r["reject"] = max(1, int(r["plan"] * rng.uniform(0.08, 0.22)))
        r["reject"] = min(r["reject"], r["plan"] - 1)
        r["reason"] = rng.choice(REJECT_REASONS)
    return rows


# ---- 异常批次指定集合（按批次全局序号确定性选取，允许交叉）----
# bi→品类：0-27辅食、28-45洗护、46-59营养品、60-67纸尿裤；效期临界仅取保质期<=18月品类
_EXPIRY_CAND = [i for i in range(68) if i < 46 or i >= 60]
EXPIRY_IDX = {_EXPIRY_CAND[int(k * len(_EXPIRY_CAND) / 14)] for k in range(14)}
STALL_IDX = set(range(7, 68, 6))                     # 11 个进度停滞
REJECT_IDX = set(range(3, 68, 7))                    # 10 个渠道拒收
LOSS_IDX = set(range(11, 68, 8))                     # 8 个报损超标
BACK_IDX = set(range(4, 68, 8))                      # 8 个库存回流异常
assert len(EXPIRY_IDX) == 14 and len(STALL_IDX) == 11 and len(REJECT_IDX) == 10
assert len(LOSS_IDX) == 8 and len(BACK_IDX) == 8
assert all(i < 46 or i >= 60 for i in EXPIRY_IDX)


def gen_weekly_actuals(rng, b, bi, sku, sales_shares, stall_weeks):
    """生成68批次×4周实际：销量/退货/调出/调入/报损，并回写渠道实际量。"""
    Q0, Qp = b["q0"], b["qp"]
    in_expiry, in_stall = bi in EXPIRY_IDX, bi in STALL_IDX
    in_loss, in_back = bi in LOSS_IDX, bi in BACK_IDX
    # 销售实现率 sigma=实际销量/计划清理量
    if in_stall:
        sigma = rng.uniform(0.15, 0.45)
    else:
        tier = rng.choices(["ontrack", "lag", "stalllow", "ahead"],
                           weights=[0.55, 0.25, 0.12, 0.08])[0]
        sigma = {"ontrack": rng.uniform(0.80, 1.05), "lag": rng.uniform(0.55, 0.80),
                 "stalllow": rng.uniform(0.25, 0.55), "ahead": rng.uniform(1.05, 1.22)}[tier]
    if bi in REJECT_IDX:
        sigma *= rng.uniform(0.80, 0.92)             # 拒收拖累动销
    s_total = max(0, int(round(Qp * sigma)))
    # 周销量拆分：停滞周份额=0，其余归一
    shares = list(sales_shares)
    if stall_weeks:
        for w in stall_weeks:
            shares[w] = 0.0
        nz = sum(shares)
        if nz <= 0:
            shares = [0.25, 0.25, 0.25, 0.25]
        else:
            shares = [x / nz for x in shares]
    weekly_sales = split_int(s_total, shares) if s_total > 0 else [0, 0, 0, 0]
    # 报损/调出/调入/退货总量
    if in_loss:
        loss_total = int(round(Q0 * rng.uniform(0.065, 0.13)))
    else:
        loss_total = int(round(Q0 * rng.uniform(0.003, 0.035)))
    out_total = int(round(Q0 * rng.uniform(0.01, 0.07))) if rng.random() < 0.45 else 0
    if in_back:
        ret_rate = rng.uniform(0.13, 0.18)
        in_rate = rng.uniform(0.11, 0.16)
    else:
        ret_rate = rng.uniform(0.02, 0.07)
        in_rate = rng.uniform(0.02, 0.08) if rng.random() < 0.18 else 0.0
    ret_total = int(round(s_total * ret_rate)) if s_total > 0 else 0
    in_total = int(round(s_total * in_rate)) if s_total > 0 and in_rate > 0 else 0
    # 各流量按周销量份额拆分（停滞周自动为0）
    def flow_split(total):
        if total <= 0:
            return [0, 0, 0, 0]
        return split_int(total, shares)
    wk = []
    for w in range(4):
        wk.append(dict(week=w + 1, plan=b["weekly_plan"][w], sales=weekly_sales[w],
                       ret=flow_split(ret_total)[w], out=flow_split(out_total)[w],
                       inn=flow_split(in_total)[w], loss=flow_split(loss_total)[w]))
    return wk, dict(sales=s_total, ret=ret_total, out=out_total, inn=in_total, loss=loss_total,
                    stall_weeks=stall_weeks)


def nudge_week(w):
    """把周偏差率推出判定边界±0.02：优先调销量，其次调调出量，保持数量非负。"""
    bounds = [DEV_UP, DEV_FLAT, DEV_STALL]
    if all(abs(w["dev"] - b) > 0.02 for b in bounds):
        return
    pw = w["plan"]
    aw = w["sales"] + w["out"] + w["loss"]
    cands = sorted({b + s * 0.04 for b in bounds for s in (-1, 1)}, key=lambda t: abs(t - w["dev"]))
    for td in cands:
        delta = int(round((td - w["dev"]) * pw))
        if delta == 0:
            continue
        for field in ("sales", "out"):
            if w[field] + delta < 0:
                continue
            w[field] += delta
            w["disp"] = w["sales"] + w["out"] + w["loss"]
            w["dev"] = (w["disp"] - pw) / pw
            if all(abs(w["dev"] - b) > 0.02 for b in bounds):
                return
            w[field] -= delta
            w["disp"] = w["sales"] + w["out"] + w["loss"]
            w["dev"] = (w["disp"] - pw) / pw


def recompute_totals(b):
    wk = b["weeks"]
    b["totals"] = dict(
        sales=sum(w["sales"] for w in wk), ret=sum(w["ret"] for w in wk),
        out=sum(w["out"] for w in wk), inn=sum(w["inn"] for w in wk),
        loss=sum(w["loss"] for w in wk), stall_weeks=b["totals"]["stall_weeks"])


def _w_refresh(w):
    w["disp"] = w["sales"] + w["out"] + w["loss"]
    w["dev"] = (w["disp"] - w["plan"]) / w["plan"] if w["plan"] else 0.0


def _w_margins_ok(w):
    return all(abs(w["dev"] - x) > 0.02 for x in (DEV_UP, DEV_FLAT, DEV_STALL))


def nudge_batch_planrate(b):
    """把批次计划完成率推出 {0.5,0.8,1.0}±0.025：微调某周销量/调出量，保持周边界与剩余量非负。"""
    RATES = (0.5, 0.8, 1.0)
    qp, q0 = b["base"]["qp"], b["base"]["q0"]
    wk = b["weeks"]

    def disp_back():
        return (sum(w["sales"] + w["out"] + w["loss"] for w in wk),
                sum(w["ret"] + w["inn"] for w in wk))

    for _ in range(40):
        disp, back = disp_back()
        pr = disp / qp
        if all(abs(pr - r) > 0.025 for r in RATES):
            return
        cands = sorted({r + s * 0.04 for r in RATES for s in (-1, 1)}, key=lambda t: abs(t - pr))
        done = False
        for td in cands:
            delta = int(round((td - pr) * qp))
            if delta == 0:
                continue
            for w in sorted(wk, key=lambda x: -x["plan"]):
                for f in ("sales", "out"):
                    if w[f] + delta < 0:
                        continue
                    old = w[f]
                    w[f] += delta
                    _w_refresh(w)
                    if _w_margins_ok(w) and (q0 - (disp + delta) + back >= 0 or back > 0):
                        done = True
                        break
                    w[f] = old
                    _w_refresh(w)
                if done:
                    break
            if done:
                break
        if not done:
            return


def build_dataset(seed):
    """一次完整数据集构建；返回 (batches, channel_rows, agg, violations)。"""
    rng = random.Random(seed)
    batches = []
    bi = 0
    for si, sku in enumerate(SKUS):
        for _ in range(BATCH_PER_SKU[si]):
            expiry_crit = bi in EXPIRY_IDX
            base = batch_base_attrs(rng, sku, bi, expiry_crit)
            stall_weeks = sorted(rng.sample([0, 1, 2, 3], 2)) if bi in STALL_IDX else []
            sales_shares = list(rng.choice(SALES_SHARE_PATTERNS))
            wk, totals = gen_weekly_actuals(rng, base, bi, sku, sales_shares, stall_weeks)
            for w in wk:
                w["disp"] = w["sales"] + w["out"] + w["loss"]
                w["back"] = w["ret"] + w["inn"]
                w["dev"] = (w["disp"] - w["plan"]) / w["plan"] if w["plan"] else 0.0
                w["status"] = ("超前" if w["dev"] > DEV_UP else
                               "按计划" if w["dev"] >= DEV_FLAT else
                               "滞后" if w["dev"] >= DEV_STALL else "停滞")
                nudge_week(w)
            chans = gen_channels(rng, base, sku["code"], bi in REJECT_IDX)
            b = dict(bi=bi, sku=sku, base=base, weeks=wk, chans=chans,
                     totals=totals, id=f"PC-{bi + 1:03d}")
            recompute_totals(b)
            nudge_batch_planrate(b)
            recompute_totals(b)
            batches.append(b)
            bi += 1
    # 渠道实际量：按 (计划-拒收) 权重把批次实际销量拆到渠道，合计=批次销量
    for b in batches:
        cap = [(c["plan"] - c["reject"]) for c in b["chans"]]
        tot = sum(cap)
        if tot <= 0:
            cap = [c["plan"] for c in b["chans"]]
            tot = sum(cap) or 1
        parts = split_int(b["totals"]["sales"], cap)
        for c, a in zip(b["chans"], parts):
            c["actual"] = a
    # 批次级派生指标
    for b in batches:
        base, t = b["base"], b["totals"]
        wk = b["weeks"]
        b["sales_total"] = sum(w["sales"] for w in wk)
        b["disp_total"] = sum(w["sales"] + w["out"] + w["loss"] for w in wk)
        b["back_total"] = sum(w["ret"] + w["inn"] for w in wk)
        b["remain"] = base["q0"] - b["disp_total"] + b["back_total"]
        b["plan_rate"] = b["disp_total"] / base["qp"]
        b["init_rate"] = b["disp_total"] / base["q0"]
        b["remain_rate"] = b["remain"] / base["q0"]
        b["dev_cum"] = (b["disp_total"] - base["qp"]) / base["qp"]
        b["loss_total"] = sum(w["loss"] for w in wk)
        b["out_total"] = sum(w["out"] for w in wk)
        b["in_total"] = sum(w["inn"] for w in wk)
        b["ret_total"] = sum(w["ret"] for w in wk)
        b["reject_total"] = sum(c["reject"] for c in b["chans"])
        b["recovery"] = money(D(b["sales_total"]) * base["clear_price"])
        b["gross_loss"] = money(D(b["sales_total"]) * (D(b["sku"]["price"]) - base["clear_price"])
                           + D(b["loss_total"] + b["out_total"]) * D(b["sku"]["cost"]))
        # 周状态
        for w in wk:
            aw = w["sales"] + w["out"] + w["loss"]
            w["disp"] = aw
            w["back"] = w["ret"] + w["inn"]
            w["dev"] = (aw - w["plan"]) / w["plan"] if w["plan"] else 0.0
            w["status"] = ("超前" if w["dev"] > DEV_UP else
                           "按计划" if w["dev"] >= DEV_FLAT else
                           "滞后" if w["dev"] >= DEV_STALL else "停滞")
        b["stall_weeks_n"] = sum(1 for w in wk if w["status"] == "停滞")
        # 截止时点处置量（周次<=截止周）
        # 逾期批次=报告日计划完成率未达推进中标准(<80%)的批次
        b["overdue"] = b["plan_rate"] < C_PROGRESS - 1e-9
        b["unfinished"] = b["plan_rate"] < C_DONE - 1e-9
        # 异常标记
        b["f_stall"] = b["stall_weeks_n"] >= STALL_WEEKS_MIN
        b["f_reject"] = b["reject_total"] > 0
        b["f_expiry"] = base["remain_m"] <= EXPIRY_CRIT
        b["f_loss"] = (b["loss_total"] / base["q0"]) > LOSS_RATE_MAX if base["q0"] else False
        b["f_back"] = (b["back_total"] / max(b["sales_total"], 1)) > BACKFLOW_RATE_MAX
        b["n_anom"] = sum([b["f_stall"], b["f_reject"], b["f_expiry"], b["f_loss"], b["f_back"]])
        # 批次状态与升级
        c = b["plan_rate"]
        b["bstatus"] = ("已完成" if c >= C_DONE else "推进中" if c >= C_PROGRESS
                        else "滞后风险" if c >= C_RISK else "停滞危急")
        if (b["n_anom"] >= 3 or (b["f_expiry"] and b["bstatus"] == "停滞危急")
                or (b["f_stall"] and b["f_reject"])):
            b["level"] = "L3紧急升级"
        elif b["n_anom"] == 2:
            b["level"] = "L2升级"
        elif b["n_anom"] == 1:
            b["level"] = "L1关注"
        else:
            b["level"] = "L0正常"
    return batches


# ============================================================
# 二、结构断言、边界安全校验与种子搜索
# ============================================================
def boundary_violations(batches):
    """硬性边界：所有判定量距阈值足够远，避免恰压线歧义。"""
    v = []
    for b in batches:
        bid = b["id"]
        for w in b["weeks"]:
            for bound in (DEV_UP, DEV_FLAT, DEV_STALL):
                if abs(w["dev"] - bound) <= 0.02:
                    v.append(f"{bid} W{w['week']} dev={w['dev']:.4f} 贴近{bound}")
        for bound in (C_DONE, C_PROGRESS, C_RISK):
            if abs(b["plan_rate"] - bound) <= 0.02:
                v.append(f"{bid} plan_rate={b['plan_rate']:.4f} 贴近{bound}")
        if abs(b["base"]["remain_m"] - EXPIRY_CRIT) <= 0.15:
            v.append(f"{bid} remain_m={b['base']['remain_m']} 贴近{EXPIRY_CRIT}")
        if b["base"]["remain_m"] <= 0.3:
            v.append(f"{bid} remain_m={b['base']['remain_m']} 过短")
        lr = b["loss_total"] / b["base"]["q0"]
        if abs(lr - LOSS_RATE_MAX) <= 0.005:
            v.append(f"{bid} loss_rate={lr:.4f} 贴近{LOSS_RATE_MAX}")
        br = b["back_total"] / max(b["sales_total"], 1)
        if abs(br - BACKFLOW_RATE_MAX) <= 0.02:
            v.append(f"{bid} back_rate={br:.4f} 贴近{BACKFLOW_RATE_MAX}")
    return v


def structural_asserts(batches):
    assert len(batches) == 68
    assert len(SKUS) == 32 and len(WAREHOUSES) == 4 and len(CHANNELS) == 5
    # 每 SKU 批次数闭合
    cnt = Counter(b["sku"]["code"] for b in batches)
    for i, sku in enumerate(SKUS):
        assert cnt[sku["code"]] == BATCH_PER_SKU[i], (sku["code"], cnt[sku["code"]])
    # 批次级闭合：周计划合计=计划清理量；周销量合计=渠道实际合计；渠道计划合计=计划清理量
    for b in batches:
        assert sum(w["plan"] for w in b["weeks"]) == b["base"]["qp"], b["id"]
        assert sum(w["sales"] for w in b["weeks"]) == b["sales_total"] == sum(c["actual"] for c in b["chans"]), b["id"]
        assert sum(c["plan"] for c in b["chans"]) == b["base"]["qp"], b["id"]
        assert all(c["actual"] <= max(c["plan"], 1) * 2 for c in b["chans"]), b["id"]
        assert b["remain"] >= 0 or b["back_total"] > 0, b["id"]
    # 金额勾稽：批次回收=销量×清理单价；渠道回收合计=批次回收（清理单价口径天然闭合）
    for b in batches:
        ch_rec = sum(money(D(c["actual"]) * b["base"]["clear_price"]) for c in b["chans"])
        assert ch_rec == b["recovery"], (b["id"], ch_rec, b["recovery"])
    # 异常计数：效期/拒收/报损/回流由构造保证精确；停滞允许低动销批次附带触发
    for i, b in enumerate(batches):
        assert b["f_expiry"] == (i in EXPIRY_IDX), (b["id"], "expiry")
        assert b["f_reject"] == (i in REJECT_IDX), (b["id"], "reject")
        assert b["f_loss"] == (i in LOSS_IDX), (b["id"], "loss", b["loss_total"] / b["base"]["q0"])
        assert b["f_back"] == (i in BACK_IDX), (b["id"], "back", b["back_total"] / max(b["sales_total"], 1))
        if i in STALL_IDX:
            assert b["f_stall"], (b["id"], "stall", b["stall_weeks_n"])


def soft_ranges_ok(batches):
    """软性分布区间：保证结果有层次且不退化。"""
    n = len(batches)
    over = sum(1 for b in batches if b["overdue"])
    if not (15 <= over <= 45):
        return False, f"overdue={over}"
    for key, lo, hi in [
        ("f_stall", 10, 24), ("f_reject", 8, 16), ("f_expiry", 10, 18),
        ("f_loss", 5, 12), ("f_back", 6, 14)]:
        c = sum(1 for b in batches if b[key])
        if not (lo <= c <= hi):
            return False, f"{key}={c}"
    lv = Counter(b["level"] for b in batches)
    for k in ("L0正常", "L1关注", "L2升级", "L3紧急升级"):
        if lv.get(k, 0) < 3:
            return False, f"level {k}={lv.get(k, 0)}"
    done = sum(1 for b in batches if b["bstatus"] == "已完成")
    if not (15 <= done <= 55):
        return False, f"done={done}"
    wk_stat = Counter(w["status"] for b in batches for w in b["weeks"])
    if min(wk_stat.values()) < 8:
        return False, f"week status degenerate {dict(wk_stat)}"
    bs_stat = Counter(b["bstatus"] for b in batches)
    if min(bs_stat.values()) < 3:
        return False, f"batch status degenerate {dict(bs_stat)}"
    rate = sum(b["disp_total"] for b in batches) / sum(b["base"]["qp"] for b in batches)
    if not (0.70 <= rate <= 0.93):
        return False, f"completion={rate:.4f}"
    return True, "ok"


BATCHES = None
for seed in range(1, 600):
    cand = build_dataset(seed)
    bv = boundary_violations(cand)
    if bv:
        continue
    try:
        structural_asserts(cand)
    except AssertionError as e:
        continue
    ok, why = soft_ranges_ok(cand)
    if ok:
        BATCHES = cand
        DATA_SEED = seed
        break
assert BATCHES is not None, "no seed passed validation"
print(f"dataset seed={DATA_SEED} batches={len(BATCHES)}")

# ---- 批次处置建议文本（按升级级别+批次状态+异常组合生成）----
FLAG_NAMES = [("f_stall", "进度停滞"), ("f_reject", "渠道拒收"), ("f_expiry", "效期临界"),
              ("f_loss", "报损超标"), ("f_back", "库存回流异常")]
LEVEL_OWNER = {"L3紧急升级": "供应链经理+品控专员", "L2升级": "仓储运营经理+渠道运营专员",
               "L1关注": "仓储运营专员", "L0正常": "库存计划专员"}
for b in BATCHES:
    flags = "、".join(name for k, name in FLAG_NAMES if b[k]) or "无"
    c_pct = b["plan_rate"] * 100
    remain = b["base"]["remain_m"]
    if b["level"] == "L3紧急升级":
        b["suggestion"] = (f"紧急升级：触发{flags}（剩余效期{remain:.2f}月，计划完成率{c_pct:.1f}%）；"
                           f"建议供应链经理24小时内召开清理专项会，优先处置效期临界与停滞批次，"
                           f"重分渠道并启动报损/调拨审批。")
        b["owner"], b["deadline"] = LEVEL_OWNER[b["level"]], "24小时内"
    elif b["level"] == "L2升级":
        b["suggestion"] = (f"升级：触发{flags}（计划完成率{c_pct:.1f}%）；建议仓储运营经理牵头"
                           f"渠道运营专员72小时内提交补救清理计划并复核渠道拒收原因。")
        b["owner"], b["deadline"] = LEVEL_OWNER[b["level"]], "72小时内"
    elif b["level"] == "L1关注":
        b["suggestion"] = (f"关注：触发{flags}（计划完成率{c_pct:.1f}%）；建议仓储运营专员跟踪"
                           f"下周进度，必要时调整折扣力度或渠道组合。")
        b["owner"], b["deadline"] = LEVEL_OWNER[b["level"]], "下个监控周（7天）"
    elif b["bstatus"] == "已完成":
        b["suggestion"] = "正常：清理计划按期完成，建议归档批次并纳入常规库存周转监控。"
        b["owner"], b["deadline"] = LEVEL_OWNER[b["level"]], "本周期内归档"
    elif b["bstatus"] == "推进中":
        b["suggestion"] = "正常推进：建议按计划执行，关注下周节点达成情况。"
        b["owner"], b["deadline"] = LEVEL_OWNER[b["level"]], "下个监控周复核"
    else:
        b["suggestion"] = (f"推进关注：计划完成率{c_pct:.1f}%偏低但未触发异常阈值，"
                           f"建议复核清理渠道组合与折扣力度，下周重点跟踪。")
        b["owner"], b["deadline"] = LEVEL_OWNER[b["level"]], "下个监控周复核"

# ---- 全局汇总 ----
N_BATCH = len(BATCHES)
N_CHAN_ROWS = sum(len(b["chans"]) for b in BATCHES)
WK_ROWS = [(b, w) for b in BATCHES for w in b["weeks"]]
assert len(WK_ROWS) == 68 * 4 == 272
CNT_WEEK_STATUS = Counter(w["status"] for _, w in WK_ROWS)
CNT_BSTATUS = Counter(b["bstatus"] for b in BATCHES)
CNT_LEVEL = Counter(b["level"] for b in BATCHES)
CNT_FLAG = {name: sum(1 for b in BATCHES if b[k]) for k, name in FLAG_NAMES}
ANOM_ROWS = [(b, name) for b in BATCHES for k, name in FLAG_NAMES if b[k]]
TOT = dict(
    qp=sum(b["base"]["qp"] for b in BATCHES),
    q0=sum(b["base"]["q0"] for b in BATCHES),
    keep=sum(b["base"]["keep"] for b in BATCHES),
    disp=sum(b["disp_total"] for b in BATCHES),
    back=sum(b["back_total"] for b in BATCHES),
    sales=sum(b["sales_total"] for b in BATCHES),
    loss=sum(b["loss_total"] for b in BATCHES),
    out=sum(b["out_total"] for b in BATCHES),
    inn=sum(b["in_total"] for b in BATCHES),
    ret=sum(b["ret_total"] for b in BATCHES),
    reject=sum(b["reject_total"] for b in BATCHES),
    remain=sum(b["remain"] for b in BATCHES),
    recovery=sum((b["recovery"] for b in BATCHES), D("0.00")),
    gross_loss=sum((b["gross_loss"] for b in BATCHES), D("0.00")),
    overdue=sum(1 for b in BATCHES if b["overdue"]),
    unfinished=sum(1 for b in BATCHES if b["unfinished"]),
    anom_batches=sum(1 for b in BATCHES if b["n_anom"] >= 1),
)
TOT["compl_rate"] = TOT["disp"] / TOT["qp"]
TOT["init_rate"] = TOT["disp"] / TOT["q0"]
TOT["remain_rate"] = TOT["remain"] / TOT["q0"]
# 金额勾稽断言：渠道回收合计=批次回收合计；处置=销量+报损+调出；剩余=期初-处置+回流
tot_ch_rec = sum((money(D(c["actual"]) * b["base"]["clear_price"]) for b in BATCHES for c in b["chans"]), D("0.00"))
assert tot_ch_rec == TOT["recovery"], (tot_ch_rec, TOT["recovery"])
for b in BATCHES:
    assert b["disp_total"] == b["sales_total"] + b["loss_total"] + b["out_total"]
    assert b["remain"] == b["base"]["q0"] - b["disp_total"] + b["back_total"]
print("batches=68 chan_rows=", N_CHAN_ROWS, "anom_rows=", len(ANOM_ROWS))
print("week_status:", dict(CNT_WEEK_STATUS))
print("bstatus:", dict(CNT_BSTATUS), "levels:", dict(CNT_LEVEL))
print("flags:", CNT_FLAG, "overdue=", TOT["overdue"], "unfinished=", TOT["unfinished"])
print("compl_rate=%.6f init_rate=%.6f remain=%.6f" % (TOT["compl_rate"], TOT["init_rate"], TOT["remain_rate"]))
print("recovery=", TOT["recovery"], "gross_loss=", TOT["gross_loss"])

# ============================================================
# 三、Excel 资产：5 附件 + 1 交付物（真实公式 + OOXML 缓存值）
# ============================================================
CACHE = {}    # (sheet, coord) -> 写入 OOXML <v> 的缓存值
EXPECT = {}   # (sheet, coord) -> 公式语义独立复算期望值
HDR = PatternFill("solid", fgColor="D9E1F2")
TTL = Font(bold=True, size=13)
BDY = Font(bold=True)


def put(ws, r, vals, fmts=None):
    for j, v in enumerate(vals, 1):
        c = ws.cell(row=r, column=j, value=v)
        if fmts and fmts[j - 1]:
            c.number_format = fmts[j - 1]
    return r + 1


def header(ws, r, vals, ncol=None):
    n = ncol or len(vals)
    for j in range(1, n + 1):
        c = ws.cell(row=r, column=j)
        c.font = BDY
        c.fill = HDR
        c.alignment = Alignment(wrap_text=True, vertical="center")
    return put(ws, r, vals)


def F(ws, coord, formula, expected, fmt=None):
    """写公式单元格并登记期望值/缓存值。"""
    c = ws[coord]
    c.value = formula
    if fmt:
        c.number_format = fmt
    EXPECT[(ws.title, coord)] = expected
    CACHE[(ws.title, coord)] = expected
    return c


def xr2(v):
    """与 xl_round(...,2) 同语义：float->str->Decimal HALF_UP。"""
    return float(Decimal(str(float(v))).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def pct_fmt(c):
    c.number_format = "0.00%"


def num_fmt(c):
    c.number_format = "#,##0"


def money_fmt(c):
    c.number_format = "#,##0.00"


# ---------- OOXML 公式缓存注入（与参考包同法）----------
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
            if isinstance(v, str):
                ve.text = v
            else:
                fv = float(v)
                ve.text = str(int(fv)) if fv.is_integer() else repr(fv)
        files[fn] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, v in files.items():
            z.writestr(n, v)
    CACHE.clear()


# ---------- 独立公式语义校验器（与参考包同法，判据仅支持显式字面量）----------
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


def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng))
                if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)


def excel_text(value):
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (int, float)) and float(value).is_integer():
        return str(int(value))
    return str(value)


def split_concat(expr):
    parts = []
    depth = 0
    in_string = False
    start = 0
    i = 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == '(':
                depth += 1
            elif ch == ')':
                depth -= 1
            elif ch == '&' and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts


def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return ''.join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)


def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []

    def hold(match):
        literals.append(match.group(0))
        return f'__L{len(literals) - 1}__'

    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace('_xlfn.STDEV.S', 'STDEV_S')
    pattern = (r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
               r"|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?")

    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace('$', '')
        last = match.group(3) or match.group(5)
        if last:
            return f'CELL({sheet!r},{first!r},{last.replace("$", "")!r})'
        return f'CELL({sheet!r},{first!r})'

    expr = re.sub(pattern, ref, expr)
    expr = expr.replace('<>', '!=')
    expr = re.sub(r'(?<![<>!])=(?!=)', '==', expr)
    expr = re.sub(r'\bFALSE\b', 'False', expr)
    expr = re.sub(r'\bTRUE\b', 'True', expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f'__L{i}__', literal)

    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in stack:
                raise ValueError('circular formula ' + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw

    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row]
                           for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet, address)

    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5

    env = {'CELL': cell, 'IF': lambda c, y, n: y if c else n,
           'IFERROR': lambda v, f: v,
           'AND': lambda *a: all(flatten(a)), 'OR': lambda *a: any(flatten(a)),
           'ROUND': xl_round, 'SUM': lambda *a: sum((float(v) for v in flatten(a)), 0.0),
           'COUNTIF': xcountif, 'COUNTIFS': xcountifs, 'SUMIF': lambda *a: 0,
           'SUMIFS': xsumifs,
           'COUNTA': lambda *a: sum(1 for v in flatten(a) if v not in (None, '')),
           'AVERAGE': lambda *a: sum(float(v) for v in flatten(a)) / len(flatten(a)),
           'MIN': lambda *a: min(flatten(a)), 'MAX': lambda *a: max(flatten(a)),
           'STDEV_S': stdev_s, 'ABS': abs, 'LEN': lambda v: len(excel_text(v))}
    return eval(expr, {'__builtins__': {}}, env)


def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws
                for c in row if c.data_type == 'f']
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (
        sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache = {}
    errors = []
    max_error = 0.0
    for sheet, coord, formula in formulas:
        got = eval_excel_formula(formula, wb, cache, current_sheet=sheet)
        expected = EXPECT[(sheet, coord)]
        if isinstance(got, str) or isinstance(expected, str):
            if got != expected:
                errors.append((sheet, coord, expected, got, formula))
            continue
        diff = abs(float(got) - float(expected))
        max_error = max(max_error, diff)
        if diff > 1e-7:
            errors.append((sheet, coord, expected, got, formula))
    assert not errors, errors[:10]
    return max_error


# ============================================================
# 附件01：监控任务书与判定口径
# ============================================================
wb = openpyxl.Workbook()
wb.remove(wb.active)
ws = wb.create_sheet("任务书")
ws["A1"] = f"{ENTITY} 2026-11 临期与滞销库存清理进度监控任务书"
ws["A1"].font = TTL
rows = [
    ("委托方", COMPANY),
    ("监控品牌", ENTITY),
    ("监控周期", "2026-11-02 至 2026-11-29（W1~W4 四个监控周），报告基准日 2026-11-30"),
    ("监控范围", "华东仓（上海）/华南仓（广州）/西南仓（成都）/华北仓（北京）4 仓；"
     "天猫/京东/抖音/小程序/门店闪购 5 渠道；辅食/婴幼儿洗护/孕妈营养品/纸尿裤 4 品类；"
     "32 个 SKU、68 个批次"),
    ("输入数据", "附件02 批次库存主数据、附件03 周度清理计划与实际、附件04 渠道清理执行明细、"
     "附件05 残损质检与异常线索台账"),
    ("交付要求", "输出《库存清理KPI监控报告》：按周判定清理进度状态，分析计划 vs 实际偏差，"
     "识别进度停滞/渠道拒收/效期临界/报损超标/库存回流异常并应用升级规则，"
     "汇总清理完成率、剩余库存、预计回收金额、毛利损失和逾期批次"),
    ("责任角色", "库存计划专员、仓储运营专员、品控专员、渠道运营专员、供应链经理"),
    ("判定口径", "统一按『判定口径』工作表阈值执行，所有比率保留 6 位小数复核"),
]
r = 3
for k, v in rows:
    ws.cell(row=r, column=1, value=k).font = BDY
    ws.cell(row=r, column=2, value=v).alignment = Alignment(wrap_text=True, vertical="top")
    r += 1
ws.column_dimensions["A"].width = 14
ws.column_dimensions["B"].width = 110

ws = wb.create_sheet("判定口径")
ws["A1"] = "清理进度判定口径与阈值（本任务唯一权威口径）"
ws["A1"].font = TTL
hdr = ["序号", "判定对象", "指标/参数", "阈值或规则", "判定结果", "说明"]
r = header(ws, 3, hdr, 6)
RULES = [
    ("周偏差率", "处置量=实际销量+调拨出库+报损出库；回流量=退货回仓+调拨入库；"
     "周偏差率=(处置量-周计划清理量)/周计划清理量", "", "", ""),
    ("周进度状态", "周偏差率 > +15%", "超前", "优于计划", ""),
    ("", "-15% <= 周偏差率 <= +15%", "按计划", "符合计划", ""),
    ("", "-50% <= 周偏差率 < -15%", "滞后", "落后计划", ""),
    ("", "周偏差率 < -50%", "停滞", "严重落后", ""),
    ("批次状态", "批次计划完成率=累计处置量/计划清理量 >= 100%", "已完成", "清理目标达成", ""),
    ("", ">= 80% 且 < 100%", "推进中", "正常推进", ""),
    ("", ">= 50% 且 < 80%", "滞后风险", "存在逾期风险", ""),
    ("", "< 50%", "停滞危急", "需紧急干预", ""),
    ("异常-进度停滞", "监控周期内停滞周数 >= 2", "是/否", "周偏差率<-50%的周数累计", ""),
    ("异常-渠道拒收", "批次渠道拒收量合计 > 0", "是/否", "见附件04渠道执行明细", ""),
    ("异常-效期临界", "报告日剩余效期 <= 3.0 月", "是/否", "剩余效期=（到期日-2026-11-30)/30.4375", ""),
    ("异常-报损超标", "批次报损量/期初待清理量 > 5%", "是/否", "严格大于5%", ""),
    ("异常-库存回流异常", "批次回流量/max(实际销量,1) > 20%", "是/否", "防除零", ""),
    ("升级规则", "异常数>=3，或(效期临界且批次状态=停滞危急)，或(进度停滞且渠道拒收)",
     "L3紧急升级", "供应链经理+品控专员 24小时内专项会", ""),
    ("", "异常数=2", "L2升级", "仓储运营经理+渠道运营专员 72小时补救", ""),
    ("", "异常数=1", "L1关注", "仓储运营专员跟踪", ""),
    ("", "异常数=0", "L0正常", "库存计划专员常规监控", ""),
    ("逾期批次", "批次计划完成率 < 80%（未达推进中标准）", "逾期/未逾期", "报告日口径", ""),
    ("渠道执行率", "渠道实际执行量/渠道计划清理量", "比率", "执行率>=95%达成，80%~95%基本达成，<80%未达成", ""),
]
i = 1
for item in RULES:
    name, formula_txt, result, note, _ = item
    r = put(ws, r, [i, name, formula_txt, result, note, ""])
    i += 1
for col, w in zip("ABCDEF", [6, 14, 52, 14, 34, 8]):
    ws.column_dimensions[col].width = w

ws = wb.create_sheet("数据字典")
ws["A1"] = "输入数据字段字典"
ws["A1"].font = TTL
r = header(ws, 3, ["字段", "含义", "口径/单位", "来源附件"], 4)
DICT = [
    ("批次号", "清理批次唯一编号 PC-001~PC-068", "文本", "附件02"),
    ("SKU编码/名称/规格", "商品标识", "文本", "附件02"),
    ("品类", "辅食/婴幼儿洗护/孕妈营养品/纸尿裤", "文本", "附件02"),
    ("所属仓", "华东/华南/西南/华北仓", "文本", "附件02"),
    ("生产日期/保质期/到期日", "批次生产与效期信息", "日期/月", "附件02"),
    ("剩余效期（月）", "（到期日-报告日）/30.4375", "月，保留2位", "附件02"),
    ("期初待清理量", "监控期初滞销/临期库存量", "件", "附件02"),
    ("计划清理量", "本周期计划清理数量", "件", "附件02"),
    ("计划保留量", "期初量-计划清理量", "件", "附件02"),
    ("清理折扣", "清理售价/原售价", "0~1", "附件02"),
    ("清理单价", "原售价×清理折扣（分位）", "元", "附件02"),
    ("残损质检状态", "合格/待检/部分报废", "文本", "附件02"),
    ("计划截止周", "批次计划清理节点周（W1~W4）", "周", "附件02"),
    ("周计划清理量", "各周分配计划量", "件", "附件03"),
    ("实际销量", "周实际清理销量", "件", "附件03"),
    ("退货回仓量", "售出后退货回仓数量", "件", "附件03"),
    ("调拨出库/入库量", "跨仓调拨数量", "件", "附件03"),
    ("报损出库量", "残损/破损报损数量", "件", "附件03"),
    ("渠道计划/拒收/实际", "渠道维度计划与执行", "件", "附件04"),
    ("质检/预警/反馈记录", "质检抽检、效期预警、渠道反馈", "文本", "附件05"),
]
for row_ in DICT:
    r = put(ws, r, list(row_))
for col, w in zip("ABCD", [22, 46, 14, 10]):
    ws.column_dimensions[col].width = w
path = os.path.join(ATT, "附件01_库存清理监控任务书与判定口径.xlsx")
wb.save(path)
print("att01", path)

# ============================================================
# 附件02：批次库存主数据（68行）
# ============================================================
wb = openpyxl.Workbook()
wb.remove(wb.active)
ws = wb.create_sheet("批次库存主数据")
ws["A1"] = f"{ENTITY} 批次库存主数据（监控期初快照，基准日 2026-11-30）"
ws["A1"].font = TTL
r = header(ws, 3, ["批次号", "SKU编码", "SKU名称", "规格", "品类", "所属仓",
                   "生产日期", "保质期(月)", "到期日期", "剩余效期(月)",
                   "期初待清理量", "计划清理量", "计划保留量", "清理折扣",
                   "清理单价(元)", "残损质检状态", "计划截止周"], 17)
for b in BATCHES:
    base, sku = b["base"], b["sku"]
    r = put(ws, r, [b["id"], sku["code"], sku["name"], sku["spec"], sku["cat"], WH_NAME[sku["wh"]],
                    base["prod"], base["shelf"], base["expiry"], base["remain_m"],
                    base["q0"], base["qp"], base["keep"], base["discount"],
                    f2(base["clear_price"]), base["qc"], f"W{base['cutoff']}"],
            fmts=[None, None, None, None, None, None, "yyyy-mm-dd", "0", "yyyy-mm-dd",
                  "0.00", "#,##0", "#,##0", "#,##0", "0.00", "#,##0.00", None, None])
for col, w in zip("ABCDEFGHIJKLMNOPQ", [9, 9, 26, 12, 11, 14, 11, 9, 11, 10, 12, 11, 11, 9, 11, 11, 9]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A4"
path = os.path.join(ATT, "附件02_批次库存主数据.xlsx")
wb.save(path)
print("att02", path)

# ============================================================
# 附件03：周度清理计划与实际（272行）
# ============================================================
wb = openpyxl.Workbook()
wb.remove(wb.active)
ws = wb.create_sheet("周度清理计划与实际")
ws["A1"] = f"{ENTITY} 周度清理计划与实际（W1~W4，件）"
ws["A1"].font = TTL
r = header(ws, 3, ["批次号", "周次", "周区间", "计划清理量", "实际销量",
                   "退货回仓量", "调拨出库量", "调拨入库量", "报损出库量"], 9)
for b in BATCHES:
    for w in b["weeks"]:
        wname, d1, d2 = WEEKS[w["week"] - 1]
        r = put(ws, r, [b["id"], wname, f"{d1.month:02d}/{d1.day:02d}-{d2.month:02d}/{d2.day:02d}",
                        w["plan"], w["sales"], w["ret"], w["out"], w["inn"], w["loss"]],
                fmts=[None] * 9)
        for col in "DEFGHI":
            ws[f"{col}{r - 1}"].number_format = "#,##0"
for col, w in zip("ABCDEFGHI", [9, 6, 16, 11, 10, 11, 11, 11, 10]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A4"
path = os.path.join(ATT, "附件03_周度清理计划与实际.xlsx")
wb.save(path)
print("att03", path)

# ============================================================
# 附件04：渠道清理执行明细
# ============================================================
wb = openpyxl.Workbook()
wb.remove(wb.active)
ws = wb.create_sheet("渠道清理执行明细")
ws["A1"] = f"{ENTITY} 渠道清理执行明细（批次×渠道，件）"
ws["A1"].font = TTL
r = header(ws, 3, ["批次号", "SKU编码", "渠道编码", "渠道名称", "计划清理量",
                   "渠道拒收量", "拒收原因", "渠道限制备注", "清理折扣"], 9)
for b in BATCHES:
    for c in b["chans"]:
        r = put(ws, r, [b["id"], b["sku"]["code"], c["ch"], c["ch_name"], c["plan"],
                        c["reject"], c["reason"], c["note"], c["discount"]],
                fmts=[None, None, None, None, "#,##0", "#,##0", None, None, "0.00"])
for col, w in zip("ABCDEFGHI", [9, 9, 9, 11, 11, 11, 22, 40, 9]):
    ws.column_dimensions[col].width = w
ws.freeze_panes = "A4"
path = os.path.join(ATT, "附件04_渠道清理执行明细.xlsx")
wb.save(path)
print("att04", path, "rows", N_CHAN_ROWS)

# ============================================================
# 附件05：残损质检与异常线索台账（输入侧线索，不含判定结论）
# ============================================================
wb = openpyxl.Workbook()
wb.remove(wb.active)
ws = wb.create_sheet("质检与异常线索台账")
ws["A1"] = f"{ENTITY} 残损质检记录与异常线索台账（2026-11）"
ws["A1"].font = TTL
r = header(ws, 3, ["记录编号", "记录类型", "批次号", "SKU编码", "关联仓",
                   "记录日期", "记录内容", "记录来源"], 8)
rec_no = 0
QC_ITEMS = ["外包装完整性", "密封与保质期标识", "残损比例抽检", "批次追溯信息",
            "临期标识规范", "渠道收货外观"]
QC_RESULT = {"合格": ["抽检合格，可正常动销", "抽检合格", "抽检合格，无异常"],
             "待检": ["抽检中，结果待复核", "质检资料待补充", "抽检排队中"],
             "部分报废": ["抽检发现残损比例偏高，建议限量渠道", "部分残损，按残损流程处置",
                          "抽检不合格项需复检"]}
for b in BATCHES:
    base, sku = b["base"], b["sku"]
    if base["qc"] == "合格" and b["bi"] % 3 != 0:
        continue
    for k in range(1 if base["qc"] != "合格" else 2):
        rec_no += 1
        item = QC_ITEMS[(b["bi"] + k) % len(QC_ITEMS)]
        res = QC_RESULT[base["qc"]][(b["bi"] + k) % len(QC_RESULT[base["qc"]])]
        d = date(2026, 11, 3 + (b["bi"] * 5 + k * 3) % 24)
        r = put(ws, r, [f"QC-{rec_no:03d}", "质检抽检", b["id"], sku["code"], WH_NAME[sku["wh"]],
                        d, f"{item}：{res}", "品控专员"], fmts=[None, None, None, None, None, "yyyy-mm-dd", None, None])
# 效期预警线索（输入侧系统预警，不下判定结论）
for b in BATCHES:
    if b["f_expiry"]:
        rec_no += 1
        d = date(2026, 11, 5 + (b["bi"] % 20))
        r = put(ws, r, [f"QC-{rec_no:03d}", "效期预警", b["id"], b["sku"]["code"],
                        WH_NAME[b["sku"]["wh"]], d,
                        f"效期预警系统提示：剩余效期{b['base']['remain_m']:.2f}月，建议优先清仓",
                        "效期预警系统"], fmts=[None, None, None, None, None, "yyyy-mm-dd", None, None])
# 渠道反馈线索
for b in BATCHES:
    if b["f_reject"]:
        rec_no += 1
        rr = next((c for c in b["chans"] if c["reject"] > 0), None)
        d = date(2026, 11, 8 + (b["bi"] % 18))
        r = put(ws, r, [f"QC-{rec_no:03d}", "渠道反馈", b["id"], b["sku"]["code"],
                        WH_NAME[b["sku"]["wh"]], d,
                        f"{rr['ch_name']}反馈：{rr['reason']}，请核查批次资料与定价",
                        "渠道运营专员"], fmts=[None, None, None, None, None, "yyyy-mm-dd", None, None])
# 历史清理备注（通用）
HIST = [
    ("上轮清理复盘", "", "", "", date(2026, 10, 28),
     "2026-10 临期清理复盘：折扣力度低于5折的批次动销明显更快，建议本轮沿用", "库存计划专员"),
    ("渠道容量", "", "", "", date(2026, 11, 3),
     "抖音/门店闪购对效期≤6月批次限量接收，分配前需核对剩余效期", "渠道运营专员"),
    ("残损流程", "", "", "", date(2026, 11, 6),
     "部分报废批次须品控复检后方可进入清理渠道，禁止直接报损", "品控专员"),
    ("库存口径", "", "", "", date(2026, 11, 10),
     "清理进度口径：处置量=实际销量+调拨出库+报损出库；回流量=退货回仓+调拨入库", "仓储运营专员"),
]
for h in HIST:
    rec_no += 1
    r = put(ws, r, [f"QC-{rec_no:03d}", *h], fmts=[None, None, None, None, None, "yyyy-mm-dd", None, None])
for col, w in zip("ABCDEFGH", [10, 11, 9, 9, 13, 11, 60, 12]):
    ws.column_dimensions[col].width = w
path = os.path.join(ATT, "附件05_残损质检与异常线索台账.xlsx")
wb.save(path)
print("att05", path, "records", rec_no)

# ============================================================
# 交付物：库存清理KPI监控报告.xlsx（真实公式 + OOXML 缓存值）
# ============================================================
S_WK, S_PC, S_CH, S_KP = "周度进度", "批次汇总", "渠道执行", "KPI汇总"
wb = openpyxl.Workbook()
wb.remove(wb.active)

# ---- 说明 ----
ws = wb.create_sheet("说明")
ws["A1"] = f"{ENTITY} 2026-11 临期与滞销库存清理进度监控报告"
ws["A1"].font = TTL
meta_rows = [
    ("报告基准日", "2026-11-30（W1~W4 四个监控周全部关闭）"),
    ("监控范围", "4 仓 × 5 渠道 × 32 SKU × 68 批次（辅食/婴幼儿洗护/孕妈营养品/纸尿裤）"),
    ("数据来源", "附件02 批次库存主数据；附件03 周度清理计划与实际；附件04 渠道清理执行明细；附件05 质检与异常线索台账"),
    ("判定口径", "详见附件01『判定口径』：周偏差率±15%/-50% 分档；批次完成率 100%/80%/50% 分档；"
     "效期临界<=3.0月；报损率>5%；回流率>20%；停滞周>=2；异常数驱动 L0~L3 升级"),
    ("口径公式", "处置量=实际销量+调拨出库+报损出库；回流量=退货回仓+调拨入库；"
     "剩余库存=期初待清理量-处置量+回流量；计划完成率=处置量/计划清理量"),
    ("金额口径", "预计回收金额=实际销量×清理单价；毛利损失=(原售价-清理单价)×实际销量+(报损+调拨出库)×单位成本"),
    ("说明", "本报告全部判定指标以公式实时复算，可直接核对『周度进度』『批次汇总』『渠道执行』『KPI汇总』四表"),
]
r = 3
for k, v in meta_rows:
    ws.cell(row=r, column=1, value=k).font = BDY
    ws.cell(row=r, column=2, value=v).alignment = Alignment(wrap_text=True, vertical="top")
    r += 1
ws.column_dimensions["A"].width = 14
ws.column_dimensions["B"].width = 120

# ---- 周度进度（272行，公式：处置量/回流量/偏差率/进度状态）----
ws = wb.create_sheet(S_WK)
ws["A1"] = f"{ENTITY} 周度清理进度明细（W1~W4）"
ws["A1"].font = TTL
WK_HDR = ["批次号", "周次", "周区间", "计划清理量", "实际销量", "退货回仓量",
          "调拨出库量", "调拨入库量", "报损出库量", "处置量", "回流量", "偏差率", "进度状态"]
r = header(ws, 3, WK_HDR, 13)
WK_R0 = r
for b in BATCHES:
    for w in b["weeks"]:
        wname, d1, d2 = WEEKS[w["week"] - 1]
        r = put(ws, r, [b["id"], wname, f"{d1.month:02d}/{d1.day:02d}-{d2.month:02d}/{d2.day:02d}",
                        w["plan"], w["sales"], w["ret"], w["out"], w["inn"], w["loss"],
                        None, None, None, None],
                fmts=[None, None, None, "#,##0", "#,##0", "#,##0", "#,##0", "#,##0", "#,##0",
                      "#,##0", "#,##0", "0.00%", None])
        row = r - 1
        for col in "DEFGHIJK":
            ws[f"{col}{row}"].number_format = "#,##0"
        ws[f"L{row}"].number_format = "0.00%"
        F(ws, f"J{row}", f"=E{row}+G{row}+I{row}", w["sales"] + w["out"] + w["loss"])
        F(ws, f"K{row}", f"=F{row}+H{row}", w["ret"] + w["inn"])
        F(ws, f"L{row}", f"=(J{row}-D{row})/D{row}", w["dev"])
        F(ws, f"M{row}",
          f'=IF(L{row}>0.15,"超前",IF(L{row}>=-0.15,"按计划",IF(L{row}>=-0.5,"滞后","停滞")))',
          w["status"])
WK_R1 = r - 1
for col, w_ in zip("ABCDEFGHIJKLM", [9, 6, 16, 11, 10, 11, 11, 11, 10, 10, 10, 9, 9]):
    ws.column_dimensions[col].width = w_
ws.freeze_panes = "A4"
assert WK_R1 - WK_R0 + 1 == 272

# ---- 渠道执行（约340行，公式：执行率/达成判定）----
ws = wb.create_sheet(S_CH)
ws["A1"] = f"{ENTITY} 渠道清理执行明细（批次×渠道）"
ws["A1"].font = TTL
CH_HDR = ["批次号", "SKU编码", "渠道编码", "渠道名称", "计划清理量", "渠道拒收量",
          "拒收原因", "渠道限制备注", "清理折扣", "实际执行量", "执行率", "达成判定"]
r = header(ws, 3, CH_HDR, 12)
CH_R0 = r
for b in BATCHES:
    for c in b["chans"]:
        r = put(ws, r, [b["id"], b["sku"]["code"], c["ch"], c["ch_name"], c["plan"],
                        c["reject"], c["reason"], c["note"], c["discount"],
                        c["actual"], None, None],
                fmts=[None, None, None, None, "#,##0", "#,##0", None, None, "0.00",
                      "#,##0", "0.00%", None])
        row = r - 1
        rate = c["actual"] / c["plan"] if c["plan"] else 0.0
        verdict = "达成" if rate >= 0.95 else ("基本达成" if rate >= 0.8 else "未达成")
        F(ws, f"K{row}", f"=J{row}/E{row}", rate, fmt="0.00%")
        F(ws, f"L{row}", f'=IF(K{row}>=0.95,"达成",IF(K{row}>=0.8,"基本达成","未达成"))', verdict)
CH_R1 = r - 1
for col, w_ in zip("ABCDEFGHIJKL", [9, 9, 9, 11, 11, 11, 22, 40, 9, 11, 9, 10]):
    ws.column_dimensions[col].width = w_
ws.freeze_panes = "A4"

# ---- 批次汇总（68行，判定层全公式）----
ws = wb.create_sheet(S_PC)
ws["A1"] = f"{ENTITY} 批次清理汇总与升级判定（68批次）"
ws["A1"].font = TTL
PC_HDR = ["批次号", "SKU编码", "SKU名称", "品类", "所属仓", "期初待清理量", "计划清理量",
          "实际销量", "调拨出量", "报损量", "退货回仓量", "调拨入库量", "回流量", "处置量",
          "剩余库存", "剩余效期(月)", "清理折扣", "清理单价(元)", "原售价(元)", "单位成本(元)",
          "预计回收金额(元)", "毛利损失(元)", "计划完成率", "批次状态", "停滞周数",
          "渠道拒收量", "效期临界标记", "报损超标标记", "回流异常标记", "渠道拒收标记",
          "进度停滞标记", "异常数", "升级级别", "逾期标记", "含异常标记", "处置建议"]
r = header(ws, 3, PC_HDR, 36)
PC_R0 = r
u_exp, v_exp = [], []
for b in BATCHES:
    base, sku, t = b["base"], b["sku"], b["totals"]
    wk = b["weeks"]
    sales_t = sum(w["sales"] for w in wk)
    out_t = sum(w["out"] for w in wk)
    loss_t = sum(w["loss"] for w in wk)
    ret_t = sum(w["ret"] for w in wk)
    inn_t = sum(w["inn"] for w in wk)
    disp_t = sales_t + out_t + loss_t
    back_t = ret_t + inn_t
    remain_q = base["q0"] - disp_t + back_t
    plan_rate = disp_t / base["qp"]
    clear_f = f2(base["clear_price"])
    price_f = f2(sku["price"])
    cost_f = f2(sku["cost"])
    u_val = xr2(sales_t * clear_f)
    v_val = xr2(((price_f - clear_f) * sales_t) + ((loss_t + out_t) * cost_f))
    u_exp.append(u_val)
    v_exp.append(v_val)
    r = put(ws, r, [b["id"], sku["code"], sku["name"], sku["cat"], WH_NAME[sku["wh"]],
                    base["q0"], base["qp"], sales_t, out_t, loss_t, ret_t, inn_t,
                    None, None, None, base["remain_m"], base["discount"], clear_f,
                    price_f, cost_f, None, None, None, None, None,
                    None, None, None, None, None, None, None,
                    None, None, None, b["suggestion"]])
    row = r - 1
    F(ws, f"M{row}", f"=K{row}+L{row}", back_t)
    F(ws, f"N{row}", f"=H{row}+I{row}+J{row}", disp_t)
    F(ws, f"O{row}", f"=F{row}-N{row}+M{row}", remain_q)
    F(ws, f"U{row}", f"=ROUND(H{row}*R{row},2)", u_val, fmt="#,##0.00")
    F(ws, f"V{row}", f"=ROUND((S{row}-R{row})*H{row}+(J{row}+I{row})*T{row},2)", v_val, fmt="#,##0.00")
    F(ws, f"W{row}", f"=N{row}/G{row}", plan_rate, fmt="0.00%")
    F(ws, f"X{row}",
      f'=IF(W{row}>=1,"已完成",IF(W{row}>=0.8,"推进中",IF(W{row}>=0.5,"滞后风险","停滞危急")))',
      b["bstatus"])
    F(ws, f"Y{row}",
      f"=COUNTIFS('{S_WK}'!$A${WK_R0}:$A${WK_R1},A{row},'{S_WK}'!$M${WK_R0}:$M${WK_R1},\"停滞\")",
      b["stall_weeks_n"])
    F(ws, f"Z{row}",
      f"=SUMIFS('{S_CH}'!$F${CH_R0}:$F${CH_R1},'{S_CH}'!$A${CH_R0}:$A${CH_R1},A{row})",
      b["reject_total"])
    F(ws, f"AA{row}", f"=IF(P{row}<=3,1,0)", int(b["f_expiry"]))
    F(ws, f"AB{row}", f"=IF(J{row}/F{row}>0.05,1,0)", int(b["f_loss"]))
    F(ws, f"AC{row}", f"=IF(M{row}/MAX(H{row},1)>0.2,1,0)", int(b["f_back"]))
    F(ws, f"AD{row}", f"=IF(Z{row}>0,1,0)", int(b["f_reject"]))
    F(ws, f"AE{row}", f"=IF(Y{row}>=2,1,0)", int(b["f_stall"]))
    F(ws, f"AF{row}", f"=SUM(AA{row}:AE{row})", b["n_anom"])
    F(ws, f"AG{row}",
      f'=IF(OR(AF{row}>=3,AND(AA{row}=1,X{row}="停滞危急"),AND(AE{row}=1,AD{row}=1)),'
      f'"L3紧急升级",IF(AF{row}=2,"L2升级",IF(AF{row}=1,"L1关注","L0正常")))',
      b["level"])
    F(ws, f"AH{row}", f"=IF(W{row}<0.8,1,0)", int(b["overdue"]))
    F(ws, f"AI{row}", f"=IF(AF{row}>0,1,0)", 1 if b["n_anom"] >= 1 else 0)
PC_R1 = r - 1
PC_FMT = {"F": "#,##0", "G": "#,##0", "H": "#,##0", "I": "#,##0", "J": "#,##0",
          "K": "#,##0", "L": "#,##0", "M": "#,##0", "N": "#,##0", "O": "#,##0",
          "P": "0.00", "Q": "0.00", "R": "#,##0.00", "S": "#,##0.00", "T": "#,##0.00",
          "Y": "0", "Z": "#,##0", "AA": "0", "AB": "0", "AC": "0", "AD": "0",
          "AE": "0", "AF": "0", "AH": "0", "AI": "0"}
for rr in range(PC_R0, PC_R1 + 1):
    for col, fmt in PC_FMT.items():
        ws[f"{col}{rr}"].number_format = fmt
WIDTHS_PC = [9, 9, 24, 11, 13, 11, 11, 10, 10, 9, 10, 10, 10, 10, 11, 11, 9, 12, 11, 10,
             14, 14, 10, 10, 8, 10, 9, 9, 9, 9, 9, 7, 11, 9, 9, 56]
for i, w_ in enumerate(WIDTHS_PC, 1):
    ws.column_dimensions[get_column_letter(i)].width = w_
ws.freeze_panes = "G4"
assert PC_R1 - PC_R0 + 1 == 68

# ---- KPI汇总 ----
ws = wb.create_sheet(S_KP)
ws["A1"] = f"{ENTITY} 库存清理 KPI 汇总（报告基准日 2026-11-30）"
ws["A1"].font = TTL
r = header(ws, 3, ["KPI指标", "数值", "口径/说明"], 3)
KP = [
    ("清理完成率", f"=SUM('{S_PC}'!$N${PC_R0}:$N${PC_R1})/SUM('{S_PC}'!$G${PC_R0}:$G${PC_R1})",
     TOT["compl_rate"], "0.00%", "处置量合计/计划清理量合计"),
    ("期初待清理总量(件)", f"=SUM('{S_PC}'!$F${PC_R0}:$F${PC_R1})", TOT["q0"], "#,##0", "68批次期初合计"),
    ("计划清理总量(件)", f"=SUM('{S_PC}'!$G${PC_R0}:$G${PC_R1})", TOT["qp"], "#,##0", ""),
    ("实际销量总量(件)", f"=SUM('{S_PC}'!$H${PC_R0}:$H${PC_R1})", TOT["sales"], "#,##0", ""),
    ("处置总量(件)", f"=SUM('{S_PC}'!$N${PC_R0}:$N${PC_R1})", TOT["disp"], "#,##0", "销量+调出+报损"),
    ("回流总量(件)", f"=SUM('{S_PC}'!$M${PC_R0}:$M${PC_R1})", TOT["back"], "#,##0", "退货+调入"),
    ("剩余库存总量(件)", f"=SUM('{S_PC}'!$O${PC_R0}:$O${PC_R1})", TOT["remain"], "#,##0", "期初-处置+回流"),
    ("剩余库存占期初比", f"=SUM('{S_PC}'!$O${PC_R0}:$O${PC_R1})/SUM('{S_PC}'!$F${PC_R0}:$F${PC_R1})",
     TOT["remain_rate"], "0.00%", ""),
    ("批次总数", f"=COUNTA('{S_PC}'!$A${PC_R0}:$A${PC_R1})", 68, "0", ""),
    ("已完成批次数", f"=COUNTIF('{S_PC}'!$X${PC_R0}:$X${PC_R1},\"已完成\")",
     CNT_BSTATUS.get("已完成", 0), "0", "完成率>=100%"),
    ("推进中批次数", f"=COUNTIF('{S_PC}'!$X${PC_R0}:$X${PC_R1},\"推进中\")",
     CNT_BSTATUS.get("推进中", 0), "0", "80%<=完成率<100%"),
    ("滞后风险批次数", f"=COUNTIF('{S_PC}'!$X${PC_R0}:$X${PC_R1},\"滞后风险\")",
     CNT_BSTATUS.get("滞后风险", 0), "0", "50%<=完成率<80%"),
    ("停滞危急批次数", f"=COUNTIF('{S_PC}'!$X${PC_R0}:$X${PC_R1},\"停滞危急\")",
     CNT_BSTATUS.get("停滞危急", 0), "0", "完成率<50%"),
    ("逾期批次数(完成率<80%)", f"=SUM('{S_PC}'!$AH${PC_R0}:$AH${PC_R1})",
     TOT["overdue"], "0", "未达推进中标准"),
    ("含异常批次数", f"=SUM('{S_PC}'!$AI${PC_R0}:$AI${PC_R1})",
     TOT["anom_batches"], "0", "异常数>=1"),
    ("异常标记总次数", f"=SUM('{S_PC}'!$AF${PC_R0}:$AF${PC_R1})",
     sum(b["n_anom"] for b in BATCHES), "0", "五类异常合计"),
    ("L0正常批次数", f"=COUNTIF('{S_PC}'!$AG${PC_R0}:$AG${PC_R1},\"L0正常\")",
     CNT_LEVEL.get("L0正常", 0), "0", ""),
    ("L1关注批次数", f"=COUNTIF('{S_PC}'!$AG${PC_R0}:$AG${PC_R1},\"L1关注\")",
     CNT_LEVEL.get("L1关注", 0), "0", ""),
    ("L2升级批次数", f"=COUNTIF('{S_PC}'!$AG${PC_R0}:$AG${PC_R1},\"L2升级\")",
     CNT_LEVEL.get("L2升级", 0), "0", ""),
    ("L3紧急升级批次数", f"=COUNTIF('{S_PC}'!$AG${PC_R0}:$AG${PC_R1},\"L3紧急升级\")",
     CNT_LEVEL.get("L3紧急升级", 0), "0", ""),
    ("预计回收金额合计(元)", f"=SUM('{S_PC}'!$U${PC_R0}:$U${PC_R1})",
     sum(u_exp), "#,##0.00", "实际销量×清理单价"),
    ("毛利损失合计(元)", f"=SUM('{S_PC}'!$V${PC_R0}:$V${PC_R1})",
     sum(v_exp), "#,##0.00", "(原售价-清理单价)×销量+(报损+调出)×成本"),
    ("报损总量(件)", f"=SUM('{S_PC}'!$J${PC_R0}:$J${PC_R1})", TOT["loss"], "#,##0", ""),
    ("调拨出库总量(件)", f"=SUM('{S_PC}'!$I${PC_R0}:$I${PC_R1})", TOT["out"], "#,##0", ""),
    ("调拨入库总量(件)", f"=SUM('{S_PC}'!$L${PC_R0}:$L${PC_R1})", TOT["inn"], "#,##0", ""),
    ("退货回仓总量(件)", f"=SUM('{S_PC}'!$K${PC_R0}:$K${PC_R1})", TOT["ret"], "#,##0", ""),
    ("渠道拒收总量(件)", f"=SUM('{S_PC}'!$Z${PC_R0}:$Z${PC_R1})", TOT["reject"], "#,##0", ""),
    ("渠道计划清理合计(件)", f"=SUM('{S_CH}'!$E${CH_R0}:$E${CH_R1})", TOT["qp"], "#,##0", ""),
    ("渠道实际执行合计(件)", f"=SUM('{S_CH}'!$J${CH_R0}:$J${CH_R1})", TOT["sales"], "#,##0", ""),
    ("渠道整体执行率", f"=SUM('{S_CH}'!$J${CH_R0}:$J${CH_R1})/SUM('{S_CH}'!$E${CH_R0}:$E${CH_R1})",
     TOT["sales"] / TOT["qp"], "0.00%", "渠道实际/渠道计划"),
    ("停滞周总数", f"=SUM('{S_PC}'!$Y${PC_R0}:$Y${PC_R1})",
     sum(b["stall_weeks_n"] for b in BATCHES), "0", "周偏差率<-50%的周数合计"),
    ("效期临界批次数", f"=SUM('{S_PC}'!$AA${PC_R0}:$AA${PC_R1})",
     sum(1 for b in BATCHES if b["f_expiry"]), "0", "剩余效期<=3.0月"),
    ("报损超标批次数", f"=SUM('{S_PC}'!$AB${PC_R0}:$AB${PC_R1})",
     sum(1 for b in BATCHES if b["f_loss"]), "0", "报损率>5%"),
    ("回流异常批次数", f"=SUM('{S_PC}'!$AC${PC_R0}:$AC${PC_R1})",
     sum(1 for b in BATCHES if b["f_back"]), "0", "回流率>20%"),
    ("渠道拒收批次数", f"=SUM('{S_PC}'!$AD${PC_R0}:$AD${PC_R1})",
     sum(1 for b in BATCHES if b["f_reject"]), "0", "存在渠道拒收"),
    ("进度停滞批次数", f"=SUM('{S_PC}'!$AE${PC_R0}:$AE${PC_R1})",
     sum(1 for b in BATCHES if b["f_stall"]), "0", "停滞周数>=2"),
    ("周度监控记录数", f"=COUNTA('{S_WK}'!$A${WK_R0}:$A${WK_R1})", 272, "0", "68批次×4周"),
    ("渠道执行记录数", f"=COUNTA('{S_CH}'!$A${CH_R0}:$A${CH_R1})", N_CHAN_ROWS, "0", "批次×渠道组合"),
]
for name, formula, expected, fmt, note in KP:
    r = put(ws, r, [name, None, note])
    F(ws, f"B{r - 1}", formula, expected, fmt=fmt)
    ws[f"B{r - 1}"].alignment = Alignment(horizontal="right")
for col, w_ in zip("ABC", [30, 16, 60]):
    ws.column_dimensions[col].width = w_
ws.freeze_panes = "A4"

# ---- 校验公式语义 + 写盘（注入缓存值）----
out_dlv = os.path.join(DEL, "库存清理KPI监控报告.xlsx")
err = validate_formula_semantics(wb)
print("formula_semantics_max_error=", err, "formula_cells=", len(EXPECT))
save_cached(wb, out_dlv)
print("deliverable", out_dlv)

# ============================================================
# spec.json / stats.json
# ============================================================
ATTACH_NAMES = [
    "附件01_库存清理监控任务书与判定口径.xlsx",
    "附件02_批次库存主数据.xlsx",
    "附件03_周度清理计划与实际.xlsx",
    "附件04_渠道清理执行明细.xlsx",
    "附件05_残损质检与异常线索台账.xlsx",
]
DLV_NAME = "库存清理KPI监控报告.xlsx"

PROMPT = (
    "你是棉朵BloomBaby（棉朵（上海）母婴科技有限公司）供应链条线的库存计划专员，"
    "现在需要对 2026-11 临期与滞销库存清理计划做进度监控。\n\n"
    "背景：公司对华东/华南/西南/华北 4 个仓、天猫/京东/抖音/小程序/门店闪购 5 个渠道的"
    "辅食、婴幼儿洗护、孕妈营养品、纸尿裤四大品类共 32 个 SKU、68 个批次执行清理计划，"
    "监控周期为 2026-11-02 至 2026-11-29 共四个监控周，报告基准日为 2026-11-30。\n\n"
    "请使用随附 5 份附件完成监控并输出《库存清理KPI监控报告》：\n"
    "1. 附件01 为任务书与判定口径，所有阈值与判定规则以该附件为准，不得自设口径；\n"
    "2. 附件02 为 68 个批次的期初库存、计划清理量、效期、折扣、质检状态等主数据；\n"
    "3. 附件03 为 68 批次×4 周的计划清理量与实际销量、退货回仓、调拨出入库、报损出库明细；\n"
    "4. 附件04 为批次×渠道的计划量、拒收量、拒收原因与渠道限制备注；\n"
    "5. 附件05 为残损质检抽检、效期预警与渠道反馈等线索台账。\n\n"
    "报告需覆盖：逐周清理进度状态判定（超前/按计划/滞后/停滞）、批次计划完成率与批次状态"
    "（已完成/推进中/滞后风险/停滞危急）、计划 vs 实际偏差分析、五类异常识别"
    "（进度停滞、渠道拒收、效期临界、报损超标、库存回流异常）与 L0~L3 升级规则应用、"
    "以及清理完成率、剩余库存、预计回收金额、毛利损失、逾期批次等 KPI 汇总，"
    "并给出逐批次处置建议。金额与比率须可复算，关键判定指标建议用公式实现。"
)

GOLDEN = (
    f"已完成 2026-11 清理进度监控，输出《{DLV_NAME}》。核心结论：\n"
    f"- 68 个批次计划清理总量 {TOT['qp']:,} 件，实际处置 {TOT['disp']:,} 件，"
    f"清理完成率 {TOT['compl_rate']*100:.2f}%；期初待清理 {TOT['q0']:,} 件，"
    f"剩余库存 {TOT['remain']:,} 件（占期初 {TOT['remain_rate']*100:.2f}%）。\n"
    f"- 批次状态分布：已完成 {CNT_BSTATUS.get('已完成',0)} 个、推进中 {CNT_BSTATUS.get('推进中',0)} 个、"
    f"滞后风险 {CNT_BSTATUS.get('滞后风险',0)} 个、停滞危急 {CNT_BSTATUS.get('停滞危急',0)} 个；"
    f"逾期批次（完成率<80%）{TOT['overdue']} 个。\n"
    f"- 异常识别：进度停滞 {CNT_FLAG['进度停滞']}、渠道拒收 {CNT_FLAG['渠道拒收']}、"
    f"效期临界 {CNT_FLAG['效期临界']}、报损超标 {CNT_FLAG['报损超标']}、"
    f"库存回流异常 {CNT_FLAG['库存回流异常']} 个批次触发对应标记；"
    f"升级分布 L3紧急升级 {CNT_LEVEL.get('L3紧急升级',0)}、L2升级 {CNT_LEVEL.get('L2升级',0)}、"
    f"L1关注 {CNT_LEVEL.get('L1关注',0)}、L0正常 {CNT_LEVEL.get('L0正常',0)}。\n"
    f"- KPI：预计回收金额 {float(TOT['recovery']):,.2f} 元，毛利损失 {float(TOT['gross_loss']):,.2f} 元，"
    f"报损 {TOT['loss']:,} 件、调拨出库 {TOT['out']:,} 件、渠道拒收 {TOT['reject']:,} 件。\n"
    "报告按『周度进度/批次汇总/渠道执行/KPI汇总』分表输出，判定指标以公式实时复算，"
    "并对 L2/L3 批次给出责任人与时限建议。"
)

STEPS = [
    "Step 1｜读取附件01判定口径，固化阈值：周偏差率±15%/-50%、批次完成率100%/80%/50%、效期临界3.0月、报损率5%、回流率20%、停滞周>=2、L0~L3升级规则",
    "Step 2｜以附件02为主数据，核对68批次的期初量、计划量、效期、折扣、质检状态与渠道限制，构建批次×周×渠道三层明细",
    "Step 3｜按附件03计算每批次每周处置量(销量+调出+报损)、回流量(退货+调入)、周偏差率与周进度状态，完成272条周度判定",
    "Step 4｜汇总批次维度：累计处置量、计划完成率、批次状态、剩余库存=期初-处置+回流、预计回收=销量×清理单价、毛利损失=(原售价-单价)×销量+(报损+调出)×成本",
    "Step 5｜按阈值识别五类异常并计数：停滞周>=2、渠道拒收>0、剩余效期<=3.0月、报损率>5%、回流率>20%(防除零用MAX(销量,1))",
    "Step 6｜应用升级规则：异常数>=3或(效期临界且停滞危急)或(进度停滞且渠道拒收)→L3；异常数=2→L2；=1→L1；否则L0，匹配责任人与时限",
    "Step 7｜按附件04核对渠道执行率与拒收原因，汇总渠道计划/实际/执行率与达成判定",
    "Step 8｜输出KPI汇总：完成率、剩余库存、预计回收、毛利损失、逾期批次、异常分布、升级分布，附逐批次处置建议，全部判定指标用公式可复算",
]

RUBRICS = [
    ["数据口径与输入解析",
     "正确读取5份附件并统一口径：处置量=销量+调拨出库+报损出库，回流量=退货回仓+调拨入库，剩余库存=期初-处置+回流",
     "口径必须与附件01判定口径一致；单位为件/元；报告基准日2026-11-30",
     "附件01判定口径表、附件02-05各明细表",
     "68批次、272周度行、约340渠道行的记录数闭合；任一口径错配即判失败",
     "允许将调拨入库并入口径说明中单列，但处置/回流两大集合不得混用",
     "把退货回仓计入处置量、或把调拨入库计入处置量，导致完成率系统性偏高"],
    ["周度进度状态判定",
     "272条周度记录全部判定：周偏差率=(处置量-周计划)/周计划，>+15%超前、[-15%,+15%]按计划、[-50%,-15%)滞后、<-50%停滞",
     "阈值边界含等号规则正确：+15%不超前、-15%仍按计划、-50%仍滞后",
     "附件01判定口径；周度进度表L/M列公式",
     "偏差率与状态一一对应；抽查任意周记录可复算一致",
     "允许用等价嵌套IF或查表实现，但边界归属不得改变",
     "把-15%判为滞后、或把-50%判为停滞，边界含等号错误"],
    ["批次状态与计划完成率",
     "68个批次逐一计算计划完成率=累计处置量/计划清理量，并按100%/80%/50%分为已完成/推进中/滞后风险/停滞危急",
     "完成率保留6位小数复核；批次状态与周状态联动一致",
     "批次汇总表N/G/W/X列",
     "四类批次状态计数与KPI汇总一致；完成率误差<=0.000001",
     "允许用SUMIFS跨周度表汇总或直接加总，结果须一致",
     "用期初量而非计划量做分母，或漏加报损/调出导致完成率偏低"],
    ["计划vs实际偏差分析",
     "输出偏差量化结果：完成率分布、超前/按计划/滞后/停滞周数分布、渠道执行率分布，并指出偏差最大的批次/渠道",
     "偏差分析须落到具体批次号与数值，而非泛泛而谈",
     "批次汇总W列、渠道执行K列、KPI汇总",
     "偏差率与状态计数可与周度/批次表交叉核对一致",
     "允许以完成率分档或标准差方式描述，但须含具体数值",
     "只给结论不给数值，或偏差方向判断错误(把滞后批次说成超前)"],
    ["五类异常识别",
     "正确识别并计数：进度停滞(停滞周>=2)、渠道拒收(拒收量>0)、效期临界(剩余效期<=3.0月)、报损超标(报损/期初>5%)、库存回流异常(回流/max(销量,1)>20%)",
     "五类异常阈值与附件01完全一致；回流率须防除零",
     "批次汇总AA-AE标记列、异常数AF列",
     "五类异常批次数合计=异常标记总次数；单类计数可复算",
     "允许把多类异常合并为'异常批次'总数，但五类标记须各自可判",
     "回流率不除以销量直接用回流量>20件判定，或漏掉MAX守卫导致除零"],
    ["升级规则应用",
     "按规则定级：异常数>=3、或(效期临界且停滞危急)、或(进度停滞且渠道拒收)→L3紧急升级；异常数=2→L2；=1→L1；否则L0",
     "L3三条件为或关系任一触发即升级；级别与异常数/批次状态勾稽一致",
     "批次汇总AG列升级级别、KPI汇总L0-L3分布",
     "L0-L3批次数合计=68；抽查L3批次满足至少一条升级条件",
     "允许级别命名加注释(如L3紧急升级-供应链经理)，语义不得变",
     "只按异常数>=2定L2而漏掉L3复合条件，或把L0批次误升L1"],
    ["KPI汇总准确性",
     "清理完成率、剩余库存、预计回收金额、毛利损失、逾期批次等核心KPI数值正确",
     "完成率=处置合计/计划合计；剩余=期初-处置+回流；回收=销量×清理单价；毛利损失=(原售价-单价)×销量+(报损+调出)×成本",
     "KPI汇总表B列、批次汇总U/V列",
     "完成率误差<=0.000001；金额误差<=0.01元；剩余库存与批次表合计一致",
     "允许金额保留2位小数四舍五入，但比率须6位小数精度",
     "回收金额用计划量而非实际销量乘单价，或毛利损失漏算报损/调出成本"],
    ["逾期批次与剩余库存",
     "逾期批次=报告日计划完成率<80%的批次，计数正确；剩余库存逐批次=期初-处置+回流且非负约束合理",
     "逾期口径与批次状态'滞后风险+停滞危急'计数一致(均为完成率<80%)",
     "批次汇总AH逾期标记、O剩余库存列、KPI汇总",
     "逾期批次数与滞后风险+停滞危急批次数相等；剩余库存合计勾稽",
     "允许把逾期定义为完成率<100%未完成，但须在报告中明确定义且前后一致",
     "逾期批次漏算回流量导致剩余库存为负却未解释，或口径前后不一致"],
    ["渠道执行与拒收分析",
     "按渠道维度汇总计划/拒收/实际执行量与执行率，识别拒收原因分布并与批次异常勾稽",
     "渠道计划合计=批次计划清理量合计；渠道实际合计=批次实际销量合计",
     "渠道执行表E/F/J/K列、批次汇总Z列",
     "渠道执行率=实际/计划可复算；拒收批次数与批次标记一致",
     "允许渠道维度合并展示，但批次×渠道明细不得缺失",
     "渠道实际量与批次销量合计对不上(拆分口径错误)，或拒收原因张冠李戴"],
    ["报告结构与处置建议(加分项)",
     "报告分表完整(周度/批次/渠道/KPI)，逐批次给出处置建议与责任人时限，L2/L3批次有具体行动项",
     "建议须与异常类型和升级级别对应(如效期临界→优先清仓/调拨，停滞→复核折扣渠道)",
     "交付物全簿与说明页",
     "68批次均有建议文本；L2/L3建议含责任人与时限",
     "允许建议粒度到SKU/品类聚合，但批次级建议为佳",
     "建议为套话(如'加强管理')无针对性，或L3批次无升级动作"],
]

spec = {
    "tid": TID,
    "s2": "库存健康与清理工作流",
    "s3": "监控库存清理进度",
    "industry": "零售电商",
    "meta_hit": True,
    "skill_desc": "库存健康与清理工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖库存健康度评估、临期/滞销风险识别、清理方案制定与进度监控的全链路质量门禁。",
    "roles": "库存计划专员、仓储运营专员、品控专员、渠道运营专员、供应链经理",
    "ability_options": "清理进度监控与状态判定 ||| 计划vs实际偏差分析 ||| 异常识别与升级规则应用 ||| 清理KPI汇总与报告输出",
    "ability_pick": [0, 1, 2, 3],
    "qualification": "数据科学家，8年零售电商供应链数据经验，主导过3个母婴/快消品牌的库存健康监控与清理项目，熟悉临期/滞销库存的周度进度判定、异常升级与KPI复盘体系。",
    "prompt": PROMPT,
    "attach_list": "；".join(ATTACH_NAMES),
    "long_attach1": "提示词附件为本任务全部输入数据：附件01判定口径与数据字典为规则依据，附件02-05为68批次×4周×5渠道的结构化明细，共约700行记录，缺一不可完成口径统一与全量判定。",
    "steps": STEPS,
    "golden": GOLDEN,
    "deliverable": DLV_NAME,
    "long_attach2": "理想回复附件为《库存清理KPI监控报告》工作簿：周度进度/批次汇总/渠道执行/KPI汇总四张明细表+说明页，全部判定指标以真实公式实现并附缓存值，可独立复算核对。",
    "rubrics": RUBRICS,
    "online": False,
    "difficulty": "medium",
    "position": "数据科学家",
}
spec_path = os.path.join(TMP, "spec.json")
json.dump(spec, open(spec_path, "w"), ensure_ascii=False, indent=1)
print("spec.json written")

stats = {
    "tid": TID,
    "data_seed": DATA_SEED,
    "batches": N_BATCH,
    "weekly_rows": len(WK_ROWS),
    "channel_rows": N_CHAN_ROWS,
    "anom_flag_rows": len(ANOM_ROWS),
    "week_status": dict(CNT_WEEK_STATUS),
    "batch_status": dict(CNT_BSTATUS),
    "levels": dict(CNT_LEVEL),
    "flags": CNT_FLAG,
    "overdue": TOT["overdue"],
    "unfinished": TOT["unfinished"],
    "anom_batches": TOT["anom_batches"],
    "compl_rate": TOT["compl_rate"],
    "init_rate": TOT["init_rate"],
    "remain_rate": TOT["remain_rate"],
    "totals": {k: (float(v) if isinstance(v, Decimal) else v) for k, v in TOT.items()},
    "attachments": ATTACH_NAMES,
    "deliverable": DLV_NAME,
    "formula_cells": len(EXPECT),
    "formula_semantics_max_error": err,
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("stats.json written")
print("DONE packages:", ATTACH_NAMES, "|", DLV_NAME)





