#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037531723665206 增长团队季度实验 backlog 优先级排序。"""
import json
import math
import os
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
from xlsx_common import autowidth, style_header, wrap_all, write_title  # noqa: E402

TID = "7709037531723665206"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)

PLAN_FREEZE = date(2026, 3, 20)
DATA_START = date(2026, 2, 16)
DATA_END = date(2026, 3, 15)
QUARTER_START = date(2026, 4, 1)
EXEC_START = date(2026, 4, 6)
QUARTER_END = date(2026, 6, 30)
BLACKOUT_START = date(2026, 6, 15)
BLACKOUT_END = date(2026, 6, 21)
ALPHA = 0.05
POWER = 0.80
Z_ALPHA = 1.959963984540054
Z_POWER = 0.841621233572914
MIN_DAYS = 14
MAX_DAYS = 28
WEEK_ROUND = 7
MAX_CONCURRENT = 3
READOUT_DAYS = 7
DATE_FMT = "yyyy-mm-dd"
INT = "#,##0"
NUM2 = "0.00"
NUM3 = "0.000"
NUM6 = "0.000000"
PCT6 = "0.000000%"


def pct6(x):
    return f"{(Decimal(str(x)) * Decimal('100')).quantize(Decimal('0.000001'), rounding=ROUND_HALF_UP)}%"


def ceil_week(days):
    return max(MIN_DAYS, math.ceil(days / WEEK_ROUND) * WEEK_ROUND)


# 候选实验池。baseline_rate、daily_users、traffic_alloc、mde_rel、ICE 三维与门禁证据均为输入。
CANDIDATES = [
    dict(id="E01", name="详情页首屏结构化重构", surface="商品详情页", mutex="FUNNEL", owner="增长产品经理",
         metric="详情页访客加购率", population="近28天商品详情页访客", baseline_rate=0.126, daily_users=9400,
         traffic_alloc=0.50, mde_rel=0.05, impact=8, confidence=8, ease=5, cost_days=12,
         intervention="对照为现有长图文首屏；实验组仅把首屏重组为“核心利益点—安全证据—评价摘要—加购条”四模块",
         mechanism="降低母婴用户检索安全、成分与口碑信息的成本，减少跳出并提升加购",
         evidence="EV-01/EV-03", guardrail="详情页停留时长下降>8%、客服咨询率上升>5%即复核"),
    dict(id="E02", name="优惠券面额阶梯方案", surface="优惠券中心", mutex="PROMO", owner="会员运营经理",
         metric="领券用户7日核销率", population="近28天优惠券中心访客", baseline_rate=0.184, daily_users=3600,
         traffic_alloc=0.35, mde_rel=0.07, impact=9, confidence=7, ease=4, cost_days=10,
         intervention="对照为固定满199减20；实验组仅改为按购物车金额展示159-15/259-30两档面额阶梯",
         mechanism="降低低客单用户的门槛损失感，同时保留高客单用户的补贴激励",
         evidence="EV-02/EV-05", guardrail="毛利率下降>0.8pp、券成本超预算>5%即暂停"),
    dict(id="E03", name="推送时机个性化", surface="CRM推送", mutex="CRM", owner="CRM运营专员",
         metric="推送24小时点击率", population="近28天可触达推送用户", baseline_rate=0.082, daily_users=8600,
         traffic_alloc=0.35, mde_rel=0.12, impact=8, confidence=6, ease=6, cost_days=6,
         intervention="对照为统一20:00推送；实验组仅按用户近30天活跃小时预测个体推送时段",
         mechanism="在用户更可能空闲的时段触达，降低打扰并提升点击概率",
         evidence="EV-03/EV-06", guardrail="退订率上升>0.3pp、消息投诉率上升>0.1pp即回滚"),
    dict(id="E04", name="会员日玩法任务化改版", surface="会员中心", mutex="PROMO", owner="会员运营经理",
         metric="会员日参与率", population="近28天会员中心访客", baseline_rate=0.217, daily_users=11800,
         traffic_alloc=0.40, mde_rel=0.08, impact=9, confidence=5, ease=5, cost_days=11,
         intervention="对照为固定积分兑换页；实验组仅改为三段任务进度与徽章激励",
         mechanism="用进度反馈和目标梯度提升会员日任务完成动机",
         evidence="EV-04/EV-05", guardrail="会员投诉率上升>0.2pp、积分成本超预算>3%即复核"),
    dict(id="E05", name="搜索结果月龄阶段加权", surface="站内搜索", mutex="SEARCH", owner="搜索产品经理",
         metric="搜索结果点击率", population="近28天站内搜索用户", baseline_rate=0.104, daily_users=15200,
         traffic_alloc=0.25, mde_rel=0.07, impact=7, confidence=7, ease=6, cost_days=8,
         intervention="对照为现有相关性排序；实验组仅在召回排序中加入宝宝月龄/阶段匹配权重",
         mechanism="提高奶粉、尿裤、辅食等强月龄商品的匹配度，减少无效浏览",
         evidence="EV-01/EV-07", guardrail="搜索无结果率上升>0.5pp、搜索退出率上升>3%即复核"),
    dict(id="E06", name="结算页信任保障模块", surface="结算页", mutex="CHECKOUT", owner="增长分析师",
         metric="结算页支付完成率", population="近28天进入结算页用户", baseline_rate=0.683, daily_users=4300,
         traffic_alloc=0.25, mde_rel=0.02, impact=7, confidence=6, ease=7, cost_days=7,
         intervention="对照为分散说明文案；实验组仅把正品保障、退换、发票三项合并为一个信任保障模块",
         mechanism="在支付前集中消除母婴正品与售后顾虑，降低结算犹豫",
         evidence="EV-02/EV-08", guardrail="支付错误率上升>0.2pp、结算页加载耗时上升>150ms即暂停"),
    dict(id="E07", name="购物车凑单推荐", surface="购物车", mutex="FUNNEL", owner="增长产品经理",
         metric="凑单推荐采纳率", population="近28天购物车访客", baseline_rate=0.162, daily_users=5200,
         traffic_alloc=0.40, mde_rel=0.10, impact=6, confidence=6, ease=8, cost_days=5,
         intervention="对照为通用热销推荐；实验组仅按距满减/免邮差额推荐低价补位商品",
         mechanism="把门槛差额转化为可立即完成的补位动作，降低凑单搜索成本",
         evidence="EV-01/EV-05", guardrail="购物车放弃率上升>2%、推荐商品退货率上升>1pp即复核"),
    dict(id="E08", name="直播开播提醒优化", surface="直播CRM", mutex="CRM", owner="私域运营专员",
         metric="开播提醒点击率", population="近28天订阅直播提醒用户", baseline_rate=0.071, daily_users=2500,
         traffic_alloc=0.35, mde_rel=0.15, impact=5, confidence=5, ease=9, cost_days=4,
         intervention="对照为开播当日统一文案；实验组仅在开播前30分钟发送含品类利益点的个性化提醒",
         mechanism="缩短提醒与开播的时间距离，并用品类利益点提升相关性",
         evidence="EV-06/EV-09", guardrail="取关率上升>0.4pp、直播退款率上升>1pp即复核"),
    dict(id="E09", name="包裹卡扫码入会", surface="包裹卡", mutex="OFFLINE", owner="会员运营经理",
         metric="包裹卡扫码入会率", population="近28天签收包裹用户", baseline_rate=0.038, daily_users=6400,
         traffic_alloc=0.30, mde_rel=0.20, impact=6, confidence=4, ease=7, cost_days=8,
         intervention="对照为品牌二维码卡；实验组仅改为“扫码领育儿月龄礼包”利益型包裹卡",
         mechanism="把线下包裹触点转化为明确的会员权益领取动作",
         evidence="EV-04/EV-09", guardrail="入会7日退会率上升>2pp、卡券投诉率上升>0.2pp即复核"),
    dict(id="E10", name="老客裂变激励阶梯", surface="私域裂变", mutex="CRM", owner="私域运营专员",
         metric="分享发起率", population="近28天活跃会员", baseline_rate=0.049, daily_users=4800,
         traffic_alloc=0.30, mde_rel=0.18, impact=5, confidence=5, ease=6, cost_days=6,
         intervention="对照为固定积分奖励；实验组仅改为邀请人数阶梯奖励海报",
         mechanism="用可见阶梯目标提高老客分享动机",
         evidence="EV-05/EV-06", guardrail="投诉率上升>0.3pp、异常邀请占比>5%即暂停"),
    dict(id="E11", name="订阅补货提醒", surface="CRM订阅", mutex="CRM", owner="CRM运营专员",
         metric="补货提醒激活率", population="近28天购买消耗品用户", baseline_rate=0.058, daily_users=2100,
         traffic_alloc=0.35, mde_rel=0.16, impact=7, confidence=5, ease=6, cost_days=7,
         intervention="对照为固定30天补货提醒；实验组仅按品类历史消耗周期预测提醒时间",
         mechanism="在更贴近耗尽时点触达，减少过早忽略和过晚流失",
         evidence="EV-03/EV-08", guardrail="退订率上升>0.3pp、提醒后7日退货率上升>1pp即复核"),
    dict(id="E12", name="新客母婴画像问卷", surface="新客引导", mutex="ONBOARD", owner="用户运营专员",
         metric="画像问卷完成率", population="近28天新注册且未完成画像用户", baseline_rate=0.336, daily_users=2900,
         traffic_alloc=0.45, mde_rel=0.07, impact=6, confidence=6, ease=5, cost_days=9,
         intervention="对照为单页长问卷；实验组仅改为“宝宝阶段—喂养方式—关注品类”三步渐进问卷",
         mechanism="降低首访填写负荷，并用进度反馈提高完成意愿",
         evidence="EV-07/EV-08", guardrail="新客次日留存下降>2%、问卷放弃率上升>3%即复核"),
]
assert len(CANDIDATES) == 12

GATES = [
    ("G1", "埋点与指标闭环", "主指标事件、 exposure、conversion、分流单元和剔除规则已联调并可归因"),
    ("G2", "变量单一与方案冻结", "实验组与对照组只有一个业务变量，文案/价格/版式/算法之外条件冻结"),
    ("G3", "流量互斥与日历干净", "不与同 mutex 组实验、大促会场或黑名单窗口重叠"),
    ("G4", "法务隐私与合规", "触达授权、个人信息使用、利益宣传和未成年人相关文案完成评审"),
    ("G5", "护栏与回滚方案", "护栏阈值、监控负责人、回滚开关与应急负责人已写入实验卡"),
]
GATE_STATUS = {c["id"]: {g[0]: "通过" for g in GATES} for c in CANDIDATES}
GATE_STATUS["E04"]["G3"] = "未通过"
GATE_STATUS["E09"]["G1"] = "未通过"
GATE_STATUS["E10"]["G4"] = "未通过"
GATE_EVIDENCE = {
    "E04": "G3证据：会员日玩法与618大促主会场共用PROMO流量位，日历负责人未签出干净窗口。",
    "E09": "G1证据：包裹卡scan→member_register归因事件未完成联调，缺少扫码来源参数。",
    "E10": "G4证据：裂变海报的通讯录授权与个人信息告知文案未完成隐私评审。",
}
for c in CANDIDATES:
    GATE_EVIDENCE.setdefault(c["id"], "五项门禁证据齐全；实验卡、埋点、互斥、合规与回滚记录均可追溯。")

EVIDENCE_ROWS = [
    ("EV-01", "2025Q4详情页与购物车可用性研究", "n=24；15名受访者先查安全/适龄信息，9名受访者因首屏信息散乱退出", "E01/E05/E07"),
    ("EV-02", "EXP-2025-117 结算信任文案实验", "信任信息集中展示带来支付完成率相对+1.8%，但样本只覆盖高客单用户", "E02/E06"),
    ("EV-03", "CRM触达时点回溯分析", "用户个体活跃小时与推送点击呈稳定差异；工作时间触达点击率低于均值31%", "E03/E11"),
    ("EV-04", "会员任务体系复盘", "任务进度可视化提升参与，但奖品复杂度上升会增加客服咨询", "E04/E09"),
    ("EV-05", "2026年2月券与凑单漏斗分析", "距门槛10~30元用户的凑单行为显著高于其他用户；低门槛券核销率更高", "E02/E04/E07/E10"),
    ("EV-06", "私域触达实验台账", "临近活动时间的提醒点击率高于提前一天提醒；高频触达退订风险上升", "E03/E08/E10"),
    ("EV-07", "搜索与画像数据审计", "月龄/阶段字段缺失率18%；已有画像用户搜索点击率高22%", "E05/E12"),
    ("EV-08", "结算与补货链路日志", "消耗品复购周期呈品类差异；结算页安全疑虑集中在新客首单", "E06/E11/E12"),
    ("EV-09", "直播与包裹触点盘点", "直播订阅用户品类偏好稳定；包裹卡现有扫码链路的来源参数缺失", "E08/E09"),
]

RULES = [
    ("R-01", "任务边界", "本题只完成季度候选实验 backlog 的结构化假设、ICE排序、MDE样本量、门禁判定和排期输出；不执行实验，不做结转显著性检验。"),
    ("R-02", "ICE评分", "ICE=Impact×Confidence×Ease，三维均为1~10输入；同分先比Confidence，再比两臂总样本量较小者，再比实施成本较低者，最后按实验ID升序。"),
    ("R-03", "主指标", "所有候选的主指标均为用户级比例指标；分子为达到目标行为的用户，分母为符合曝光条件的用户。"),
    ("R-04", "MDE口径", "MDE为相对提升率；target_rate=baseline_rate×(1+MDE)。MDE是设计灵敏度，不等于观察到的预期效应。"),
    ("R-05", "样本量公式", "双侧α=0.05、power=80%；n/臂=ceil(((z0.975×sqrt(2p̄(1-p̄))+z0.80×sqrt(p0(1-p0)+p1(1-p1)))/(p1-p0))²)，p̄=(p0+p1)/2。"),
    ("R-06", "流量换算", "候选实验内对照/实验各50%；有效日流量=合格日流量×分流比例；原始达标天数=两臂总样本÷有效日流量。"),
    ("R-07", "周期口径", "实验成熟期下限14天；原始天数向上取整到完整周；成熟期超过28天即样本量不足，降级为探索验证。"),
    ("R-08", "门禁优先级", "G1~G5任一未通过即门禁驳回；门禁结论优先于ICE和样本量，不得用高分覆盖不合规。"),
    ("R-09", "排期容量", f"季度最多{MAX_CONCURRENT}个正式验证并行；同mutex组不得重叠；{BLACKOUT_START.isoformat()}~{BLACKOUT_END.isoformat()}为618冻结窗；正式实验不得跨越季度末。按正式优先级顺序插入，每项取满足约束的最早可行开始日；低优先级可填入不阻塞高优先级实验的容量空档。"),
    ("R-10", "统计精度", "比例展示保留6位小数；样本量向上取整；日期按闭区间计算；所有计数和成本勾稽差必须为0。"),
]

ICE_ANCHORS = [
    ("Impact", "9~10：预计影响核心交易指标且覆盖高价值人群；7~8：影响关键漏斗或高流量触点；5~6：影响局部漏斗；3~4：影响小规模人群；1~2：弱影响"),
    ("Confidence", "9~10：同类因果证据多次显著且可迁移；7~8：一次显著实验+行为证据；5~6：观察性证据清楚；3~4：间接证据；1~2：仅凭观点"),
    ("Ease", "9~10：≤4人天且无跨团队依赖；7~8：≤7人天或单一团队可交付；5~6：约8~12人天或存在中等工程/算法依赖；3~4：约13~15人天或依赖较重；1~2：>15人天或依赖外部系统"),
    ("同分规则", "ICE相同先比Confidence；仍相同比两臂总样本量较小者；再相同比实施成本较低者；最后按实验ID升序"),
]

# ---------- 计算 ----------
def compute_candidates():
    for c in CANDIDATES:
        p0 = c["baseline_rate"]
        p1 = p0 * (1 + c["mde_rel"])
        delta = p1 - p0
        pbar = (p0 + p1) / 2
        numerator = Z_ALPHA * math.sqrt(2 * pbar * (1 - pbar)) + Z_POWER * math.sqrt(p0 * (1 - p0) + p1 * (1 - p1))
        n_float = (numerator / delta) ** 2
        n_arm = math.ceil(n_float)
        total = n_arm * 2
        effective_daily = c["daily_users"] * c["traffic_alloc"]
        raw_days = total / effective_daily
        mature_days = ceil_week(raw_days)
        c.update(target_rate=p1, absolute_delta=delta, pooled_rate=pbar, n_float=n_float,
                 n_per_arm=n_arm, total_sample=total, effective_daily=effective_daily,
                 raw_days=raw_days, mature_days=mature_days,
                 sample_status="达标" if mature_days <= MAX_DAYS else "不足",
                 required_alloc_for_28d=total / (c["daily_users"] * MAX_DAYS),
                 ice=c["impact"] * c["confidence"] * c["ease"])
        gate_pass = sum(1 for g, _n, _d in GATES if GATE_STATUS[c["id"]][g] == "通过")
        c["gate_pass_count"] = gate_pass
        c["gate_fail_count"] = len(GATES) - gate_pass
        c["gate_status"] = "通过" if gate_pass == len(GATES) else "驳回"
        c["failed_gates"] = [g for g, _n, _d in GATES if GATE_STATUS[c["id"]][g] != "通过"]
        if c["gate_status"] == "驳回":
            final = "门禁驳回"
        elif c["sample_status"] == "不足":
            final = "降级探索"
        else:
            final = "正式排期"
        c["final_status"] = final
        c["tie_key"] = c["ice"] * 100000000 + c["confidence"] * 1000000 + (100000 - c["total_sample"]) * 10 - c["cost_days"]


compute_candidates()
RANKED = sorted(CANDIDATES, key=lambda x: (-x["tie_key"], x["id"]))
for i, c in enumerate(RANKED, 1):
    c["ice_rank"] = i
FORMAL_ORDER = [c for c in RANKED if c["final_status"] == "正式排期"]
DOWNGRADED = [c for c in CANDIDATES if c["final_status"] == "降级探索"]
REJECTED = [c for c in CANDIDATES if c["final_status"] == "门禁驳回"]
assert [c["id"] for c in RANKED] == ["E01", "E05", "E06", "E07", "E03", "E02", "E04", "E08", "E11", "E12", "E09", "E10"]
assert [c["id"] for c in FORMAL_ORDER] == ["E01", "E05", "E07", "E03", "E02", "E08", "E12"]
assert [c["id"] for c in DOWNGRADED] == ["E06", "E11"]
assert [c["id"] for c in REJECTED] == ["E04", "E09", "E10"]
EXPECTED_NUMBERS = {
    "E01": (44482, 88964, 21), "E02": (14588, 29176, 28), "E03": (12866, 25732, 14),
    "E04": (9102, 18204, 14), "E05": (28450, 56900, 21), "E06": (18000, 36000, 35),
    "E07": (8443, 16886, 14), "E08": (9757, 19514, 28), "E09": (10885, 21770, 14),
    "E10": (10201, 20402, 21), "E11": (10702, 21404, 35), "E12": (6436, 12872, 14),
}
for c in CANDIDATES:
    assert (c["n_per_arm"], c["total_sample"], c["mature_days"]) == EXPECTED_NUMBERS[c["id"]]
    assert c["total_sample"] < 100000


def overlaps(a_start, a_end, b_start, b_end):
    return a_start <= b_end and b_start <= a_end


def build_schedule():
    scheduled = []

    def valid(start, duration, mutex):
        end = start + timedelta(days=duration - 1)
        if end > QUARTER_END:
            return False
        if overlaps(start, end, BLACKOUT_START, BLACKOUT_END):
            return False
        cur = start
        while cur <= end:
            concurrent = sum(1 for x in scheduled if x["start"] <= cur <= x["end"])
            if concurrent >= MAX_CONCURRENT:
                return False
            cur += timedelta(days=1)
        if any(x["mutex"] == mutex and overlaps(start, end, x["start"], x["end"]) for x in scheduled):
            return False
        return True

    for c in FORMAL_ORDER:
        start = EXEC_START
        while not valid(start, c["mature_days"], c["mutex"]):
            start += timedelta(days=1)
        end = start + timedelta(days=c["mature_days"] - 1)
        readout_end = end + timedelta(days=READOUT_DAYS)
        row = dict(id=c["id"], name=c["name"], mutex=c["mutex"], start=start, end=end,
                   duration=c["mature_days"], readout_end=readout_end, owner=c["owner"])
        c.update(schedule_start=start, schedule_end=end, readout_end=readout_end)
        scheduled.append(row)
    return scheduled


SCHEDULE = build_schedule()
EXPECTED_SCHEDULE = {
    "E01": ("2026-04-06", "2026-04-26"), "E05": ("2026-04-06", "2026-04-26"),
    "E07": ("2026-04-27", "2026-05-10"), "E03": ("2026-04-06", "2026-04-19"),
    "E02": ("2026-04-20", "2026-05-17"), "E08": ("2026-04-27", "2026-05-24"),
    "E12": ("2026-05-11", "2026-05-24"),
}
assert {x["id"]: (x["start"].isoformat(), x["end"].isoformat()) for x in SCHEDULE} == EXPECTED_SCHEDULE

STATUS_ORDER = ["正式排期", "降级探索", "门禁驳回"]
STATUS_COUNT = Counter(c["final_status"] for c in CANDIDATES)
GATE_EVAL_TOTAL = len(CANDIDATES) * len(GATES)
GATE_PASS_TOTAL = sum(c["gate_pass_count"] for c in CANDIDATES)
GATE_FAIL_TOTAL = sum(c["gate_fail_count"] for c in CANDIDATES)
GATE_LEVEL_PASS = {g: sum(1 for c in CANDIDATES if GATE_STATUS[c["id"]][g] == "通过") for g, _n, _d in GATES}
GATE_LEVEL_FAIL = {g: len(CANDIDATES) - GATE_LEVEL_PASS[g] for g, _n, _d in GATES}
SAMPLE_STATUS_COUNT = Counter(c["sample_status"] for c in CANDIDATES)
TOTAL_SAMPLE_ALL = sum(c["total_sample"] for c in CANDIDATES)
SAMPLE_BY_STATUS = {s: sum(c["total_sample"] for c in CANDIDATES if c["final_status"] == s) for s in STATUS_ORDER}
COST_BY_STATUS = {s: sum(c["cost_days"] for c in CANDIDATES if c["final_status"] == s) for s in STATUS_ORDER}
TOTAL_COST = sum(c["cost_days"] for c in CANDIDATES)
MAX_ACTIVE = 0
for i in range((max(x["end"] for x in SCHEDULE) - EXEC_START).days + 1):
    d = EXEC_START + timedelta(days=i)
    MAX_ACTIVE = max(MAX_ACTIVE, sum(1 for x in SCHEDULE if x["start"] <= d <= x["end"]))
assert (STATUS_COUNT["正式排期"], STATUS_COUNT["降级探索"], STATUS_COUNT["门禁驳回"]) == (7, 2, 3)
assert (GATE_EVAL_TOTAL, GATE_PASS_TOTAL, GATE_FAIL_TOTAL) == (60, 57, 3)
assert GATE_LEVEL_PASS == {"G1": 11, "G2": 12, "G3": 11, "G4": 11, "G5": 12}
assert SAMPLE_STATUS_COUNT == Counter({"达标": 10, "不足": 2})
assert (TOTAL_SAMPLE_ALL, SAMPLE_BY_STATUS["正式排期"], SAMPLE_BY_STATUS["降级探索"], SAMPLE_BY_STATUS["门禁驳回"]) == (367824, 250044, 57404, 60376)
assert (TOTAL_COST, COST_BY_STATUS["正式排期"], COST_BY_STATUS["降级探索"], COST_BY_STATUS["门禁驳回"]) == (93, 54, 14, 25)
assert MAX_ACTIVE == MAX_CONCURRENT

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}


def put(ws, row, col, val, fmt=None, bold=False, fill=None):
    cell = ws.cell(row, col)
    if isinstance(val, tuple) and isinstance(val[0], str) and val[0].startswith("="):
        cell.value = val[0]
        key = (ws.title, f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        cell.value = val
    if fmt:
        cell.number_format = fmt
    if bold:
        cell.font = HF if fill else Font(bold=True)
    if fill:
        cell.fill = fill
    cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="right" if fmt else "left")
    return cell


def sheet_table(wb, name, title, headers, rows, widths=None, fmts=None, notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet":
        ws.title = name
    ws.cell(1, 1, title).font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    ws.row_dimensions[3].height = 32
    for i, row in enumerate(rows, 4):
        for j, v in enumerate(row, 1):
            put(ws, i, j, v, fmt=(fmts or {}).get(j))
    if widths:
        autowidth(ws, widths)
    if notes:
        for k, n in enumerate(notes, 5 + len(rows)):
            ws.cell(k, 1, n).font = NF
            ws.merge_cells(start_row=k, start_column=1, end_row=k, end_column=len(headers))
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"
    return ws


def simple_table(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = "A3"


def save_plain(wb, path):
    wb.save(path)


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
    sheet_map = {e.attrib["name"]: targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (sheet, coord), value in CACHE.items():
        byfile.setdefault(sheet_map[sheet], {})[coord] = value
    for fn, vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals:
                continue
            value = vals[c.attrib["r"]]
            if isinstance(value, str):
                c.attrib["t"] = "str"
            else:
                c.attrib.pop("t", None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None:
                ve = ET.SubElement(c, f"{{{ns}}}v")
            ve.text = str(value) if isinstance(value, str) else repr(float(value))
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


def xceiling(value, significance=1):
    value, significance = float(value), float(significance)
    return math.ceil(value / significance) * significance


def xcountif(rng, criteria):
    return sum(1 for value in flatten(rng) if value == criteria)


def xcountifs(*args):
    ranges = [flatten(x) for x in args[0::2]]
    criteria = args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values, criterion in zip(ranges, criteria)))


def xsumif(rng, criteria, sumrng):
    values, sums = flatten(rng), flatten(sumrng)
    return sum((s for value, s in zip(values, sums) if value == criteria), 0)


def xsumifs(*args):
    sumrng = flatten(args[0])
    ranges = [flatten(x) for x in args[1::2]]
    criteria = args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values, criterion in zip(ranges, criteria))), 0)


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
    parts, depth, in_string, start, i = [], 0, False, 0, 0
    while i < len(expr):
        ch = expr[i]
        if ch == '"':
            if in_string and i + 1 < len(expr) and expr[i + 1] == '"':
                i += 2
                continue
            in_string = not in_string
        elif not in_string:
            if ch == "(":
                depth += 1
            elif ch == ")":
                depth -= 1
            elif ch == "&" and depth == 0:
                parts.append(expr[start:i])
                start = i + 1
        i += 1
    parts.append(expr[start:])
    return parts


def eval_excel_formula(formula, wb, cache, stack=(), current_sheet=None):
    expr = formula[1:].strip()
    parts = split_concat(expr)
    if len(parts) > 1:
        return "".join(excel_text(eval_excel_expr(part, wb, cache, stack, current_sheet)) for part in parts)
    return eval_excel_expr(expr, wb, cache, stack, current_sheet)


def eval_excel_expr(expr, wb, cache, stack=(), current_sheet=None):
    literals = []

    def hold(match):
        literals.append(match.group(0))
        return f"__L{len(literals) - 1}__"

    expr = re.sub(r'"(?:[^"]|"")*"', hold, expr)
    expr = expr.replace("_xlfn.STDEV.S", "STDEV_S")
    expr = expr.replace("^", "**")
    pattern = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"

    def ref(match):
        sheet = match.group(1)
        first = (match.group(2) or match.group(4)).replace("$", "")
        last = match.group(3) or match.group(5)
        if last:
            return f"CELL({sheet!r},{first!r},{last.replace('$', '')!r})"
        return f"CELL({sheet!r},{first!r})"

    expr = re.sub(pattern, ref, expr)
    expr = expr.replace("<>", "!=")
    expr = re.sub(r"(?<![<>!])=(?!=)", "==", expr)
    expr = re.sub(r"\bFALSE\b", "False", expr)
    expr = re.sub(r"\bTRUE\b", "True", expr)
    for i, literal in enumerate(literals):
        expr = expr.replace(f"__L{i}__", literal)

    def cell_value(sheet, address):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, address)
        if key in cache:
            return cache[key]
        raw = wb[sheet][address].value
        if isinstance(raw, str) and raw.startswith("="):
            if key in stack:
                raise ValueError("circular formula " + repr(key))
            value = eval_excel_formula(raw, wb, cache, stack + (key,), sheet)
            cache[key] = value
            return value
        if isinstance(raw, (date, datetime)):
            return float(to_excel(raw))
        return raw

    def cell(sheet, address, end=None):
        sheet = sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet, c.coordinate) for c in row] for row in wb[sheet][f"{address}:{end}"]])
        return cell_value(sheet, address)

    def stdev_s(*args):
        values = [float(v) for v in flatten(args)]
        mean = sum(values) / len(values)
        return (sum((v - mean) ** 2 for v in values) / (len(values) - 1)) ** 0.5

    env = {
        "CELL": cell,
        "IF": lambda condition, yes, no: yes if condition else no,
        "AND": lambda *args: all(flatten(args)), "OR": lambda *args: any(flatten(args)),
        "ROUND": xl_round, "CEILING": xceiling, "SQRT": math.sqrt, "POWER": math.pow,
        "SUM": lambda *args: sum((float(v) for v in flatten(args)), 0.0),
        "COUNTIF": xcountif, "COUNTIFS": xcountifs, "SUMIF": xsumif, "SUMIFS": xsumifs,
        "COUNTA": lambda *args: sum(1 for v in flatten(args) if v not in (None, "")),
        "AVERAGE": lambda *args: sum(float(v) for v in flatten(args)) / len(flatten(args)),
        "MIN": lambda *args: min(flatten(args)), "MAX": lambda *args: max(flatten(args)),
        "STDEV_S": stdev_s, "ABS": abs, "VLOOKUP": xvlookup, "LEN": lambda value: len(excel_text(value)),
    }
    return eval(expr, {"__builtins__": {}}, env)


def validate_formula_semantics(wb):
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if c.data_type == "f"]
    expected_keys = {(s, coord) for (s, coord) in EXPECT}
    actual_keys = {(s, coord) for s, coord, _ in formulas}
    assert actual_keys == expected_keys, (sorted(actual_keys - expected_keys)[:5], sorted(expected_keys - actual_keys)[:5])
    cache, errors, max_error = {}, [], 0.0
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


# ---------- attachments ----------
def build_attachments():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "治理规则"
    simple_table(ws, f"{ENTITY} · 附件01 季度实验backlog治理规则", ["规则编号", "规则名称", "判定口径"], RULES, [10, 18, 110])
    ws = wb.create_sheet("ICE评分锚点")
    simple_table(ws, "ICE三维评分锚点与同分规则", ["维度", "锚点"], ICE_ANCHORS, [16, 118])
    ws = wb.create_sheet("门禁矩阵")
    simple_table(ws, "实验门禁五项判定矩阵", ["门禁", "名称", "通过要求"], [list(x) for x in GATES], [10, 24, 100])
    ws = wb.create_sheet("排期规则")
    rows = [
        ("计划冻结日", PLAN_FREEZE.isoformat()), ("基线窗口", f"{DATA_START.isoformat()}~{DATA_END.isoformat()}"),
        ("执行季度", f"{QUARTER_START.isoformat()}~{QUARTER_END.isoformat()}"), ("首个周一", EXEC_START.isoformat()),
        ("最大并行", MAX_CONCURRENT), ("618冻结窗", f"{BLACKOUT_START.isoformat()}~{BLACKOUT_END.isoformat()}"),
        ("读数缓冲", f"实验结束后{READOUT_DAYS}天内完成读数复核"), ("互斥", "同mutex组不得并行；正式验证不得跨过季度末"),
    ]
    simple_table(ws, "季度排期容量与日历规则", ["项目", "输入"], rows, [24, 92])
    save_plain(wb, os.path.join(ATT, "附件01_实验治理规则与排期口径.xlsx"))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "候选实验池"
    headers = ["实验ID", "候选名称", "触点", "mutex组", "负责人", "主指标", "目标人群", "单变量干预", "机制解释", "证据引用", "Impact", "Confidence", "Ease", "实施成本人天"]
    rows = [[c["id"], c["name"], c["surface"], c["mutex"], c["owner"], c["metric"], c["population"], c["intervention"], c["mechanism"], c["evidence"], c["impact"], c["confidence"], c["ease"], c["cost_days"]] for c in CANDIDATES]
    simple_table(ws, f"{ENTITY} · 附件02 2026Q2候选实验池（12项输入）", headers, rows, [10, 24, 14, 12, 16, 22, 28, 62, 62, 18, 10, 12, 8, 14])
    ws = wb.create_sheet("假设素材")
    rows = [[c["id"], c["intervention"], c["mechanism"], c["guardrail"]] for c in CANDIDATES]
    simple_table(ws, "结构化假设素材：干预、机制与护栏", ["实验ID", "干预", "机制", "护栏"], rows, [10, 72, 72, 58])
    save_plain(wb, os.path.join(ATT, "附件02_季度候选实验池.xlsx"))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "流量与基线"
    rows = [[c["id"], c["surface"], c["metric"], c["baseline_rate"], c["daily_users"], c["traffic_alloc"], c["mde_rel"], f"{DATA_START.isoformat()}~{DATA_END.isoformat()}"] for c in CANDIDATES]
    simple_table(ws, f"{ENTITY} · 附件03 候选实验流量基线与MDE输入", ["实验ID", "触点", "主指标", "基线率", "合格日流量", "分流比例", "MDE相对提升", "基线窗口"], rows, [10, 16, 24, 12, 14, 12, 16, 28])
    for row in range(3, 15):
        ws.cell(row, 4).number_format = PCT6
        ws.cell(row, 6).number_format = PCT6
        ws.cell(row, 7).number_format = PCT6
    ws = wb.create_sheet("统计参数")
    rows = [
        ("α", ALPHA, "双侧检验"), ("power", POWER, "统计功效"), ("zα", Z_ALPHA, "双侧α/2临界值"), ("zβ", Z_POWER, "power临界值"),
        ("随机化单位", "user-level", "同一用户实验期内粘性分配"), ("组内比例", "对照50%/实验50%", "进入实验流量后等比例分流"),
        ("最低成熟期", MIN_DAYS, "天"), ("最长正式验证期", MAX_DAYS, "天"), ("整周取整", WEEK_ROUND, "天"),
    ]
    simple_table(ws, "样本量统计参数", ["参数", "数值", "说明"], rows, [20, 24, 70])
    ws = wb.create_sheet("分流约束")
    rows = [
        ("分流比例", "有效日流量=合格日流量×分流比例；比例由触点风险与流量owner共同核定"),
        ("剔除", "员工、QA、机器人、内部测试设备不得进入分母"),
        ("偏斜防控", "不得中途调整比例；发生SRM或埋点异常时冻结读数"),
        ("独立性", "同一mutex组用户旅程不得同时运行两个正式验证"),
    ]
    simple_table(ws, "分流与随机化约束", ["项目", "约束"], rows, [20, 110])
    save_plain(wb, os.path.join(ATT, "附件03_流量基线与样本量参数.xlsx"))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "门禁证据"
    headers = ["实验ID"] + [f"{g} {n}" for g, n, _d in GATES] + ["证据摘要"]
    rows = []
    for c in CANDIDATES:
        rows.append([c["id"]] + [GATE_STATUS[c["id"]][g] for g, _n, _d in GATES] + [GATE_EVIDENCE[c["id"]]])
    simple_table(ws, f"{ENTITY} · 附件04 实验门禁证据台账（输入）", headers, rows, [10, 18, 18, 18, 18, 18, 110])
    ws = wb.create_sheet("互斥与日历")
    rows = [
        ("FUNNEL", "商品详情页与购物车同处转化漏斗，存在干扰", "不得并行"),
        ("PROMO", "券/会员玩法共享促销流量位与预算", "不得并行；618会场优先"),
        ("CRM", "推送、直播提醒、裂变、补货共享触达频控", "不得并行"),
        ("SEARCH", "搜索排序实验独立", "可与非搜索实验并行"),
        ("CHECKOUT", "结算链路一次只允许一个正式验证", "不得并行"),
        ("ONBOARD", "新客引导独立", "可与非引导实验并行"),
        ("618冻结窗", f"{BLACKOUT_START.isoformat()}~{BLACKOUT_END.isoformat()}", "正式实验不得命中"),
    ]
    simple_table(ws, "mutex组、日历与互斥输入", ["组/事项", "说明", "约束"], rows, [18, 78, 44])
    ws = wb.create_sheet("门禁口径")
    simple_table(ws, "五项门禁通过要求", ["门禁", "名称", "通过要求"], [list(x) for x in GATES], [10, 24, 100])
    save_plain(wb, os.path.join(ATT, "附件04_门禁证据与互斥台账.xlsx"))

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "成本与资源"
    rows = [[c["id"], c["owner"], c["cost_days"], c["surface"], c["mutex"], c["guardrail"]] for c in CANDIDATES]
    simple_table(ws, f"{ENTITY} · 附件05 实施成本、负责人与护栏输入", ["实验ID", "负责人", "实施成本人天", "触点", "mutex组", "护栏"], rows, [10, 18, 14, 16, 12, 88])
    ws = wb.create_sheet("容量日历")
    rows = [
        ("分析容量", "实验评审与数据工程最多支持3个正式验证并行"),
        ("周节奏", "所有实验从周一开始，按完整周结束；读数缓冲7天"),
        ("618冻结", f"{BLACKOUT_START.isoformat()}~{BLACKOUT_END.isoformat()}不得运行正式验证"),
        ("季度边界", f"正式验证必须在{QUARTER_END.isoformat()}前结束"),
        ("6月预留", "6月上旬用于复盘、迭代与二季度决策，不新增首发验证"),
    ]
    simple_table(ws, "季度容量与日历输入", ["项目", "输入"], rows, [20, 110])
    ws = wb.create_sheet("证据台账")
    simple_table(ws, "历史证据与适用候选", ["证据ID", "来源", "关键发现", "适用候选"], EVIDENCE_ROWS, [10, 38, 88, 24])
    save_plain(wb, os.path.join(ATT, "附件05_实施成本与容量日历.xlsx"))


# ---------- deliverable ----------
def build_deliverable():
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "源数据快照"
    headers = ["实验ID", "候选名称", "触点", "mutex组", "主指标", "基线率", "合格日流量", "分流比例", "MDE相对提升", "Impact", "Confidence", "Ease", "成本人天", "负责人", "干预", "机制", "证据", "护栏"]
    ws.cell(1, 1, f"{ENTITY} · 源数据快照与参数（附件02~05只读镜像）").font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    for row, c in enumerate(CANDIDATES, 4):
        vals = [c["id"], c["name"], c["surface"], c["mutex"], c["metric"], c["baseline_rate"], c["daily_users"], c["traffic_alloc"], c["mde_rel"], c["impact"], c["confidence"], c["ease"], c["cost_days"], c["owner"], c["intervention"], c["mechanism"], c["evidence"], c["guardrail"]]
        fmts = {6: PCT6, 7: INT, 8: PCT6, 9: PCT6, 10: INT, 11: INT, 12: INT, 13: INT}
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=fmts.get(j))
    ws.cell(18, 1, "门禁输入快照").font = TF
    ws.merge_cells("A18:G18")
    gate_headers = ["实验ID"] + [g for g, _n, _d in GATES] + ["证据摘要"]
    for j, h in enumerate(gate_headers, 1):
        put(ws, 19, j, h, bold=True, fill=HDR)
    for row, c in enumerate(CANDIDATES, 20):
        vals = [c["id"]] + [GATE_STATUS[c["id"]][g] for g, _n, _d in GATES] + [GATE_EVIDENCE[c["id"]]]
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v)
    ws.cell(34, 1, "统计与排期参数").font = TF
    ws.merge_cells("A34:C34")
    for j, h in enumerate(["参数", "数值", "说明"], 1):
        put(ws, 35, j, h, bold=True, fill=HDR)
    params = [
        ("alpha", ALPHA, "双侧"), ("power", POWER, "功效"), ("z_alpha", Z_ALPHA, "正态临界值"), ("z_power", Z_POWER, "正态临界值"),
        ("min_days", MIN_DAYS, "最低成熟期"), ("max_days", MAX_DAYS, "正式验证上限"), ("week_round", WEEK_ROUND, "整周取整"),
        ("max_concurrent", MAX_CONCURRENT, "最大并行正式验证"), ("exec_start", EXEC_START, "首个周一"), ("blackout_start", BLACKOUT_START, "618冻结开始"),
        ("blackout_end", BLACKOUT_END, "618冻结结束"), ("quarter_end", QUARTER_END, "季度结束"), ("readout_days", READOUT_DAYS, "读数缓冲"),
    ]
    for row, (name, value, note) in enumerate(params, 36):
        put(ws, row, 1, name)
        fmt = DATE_FMT if isinstance(value, date) else INT if isinstance(value, int) else NUM6 if isinstance(value, float) else None
        put(ws, row, 2, value, fmt=fmt)
        put(ws, row, 3, note)
    autowidth(ws, [10, 24, 14, 12, 22, 12, 14, 12, 14, 10, 12, 8, 12, 16, 66, 66, 18, 58])
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"

    snap = "'源数据快照'!$A$4:$R$15"
    gate_snap = "'源数据快照'!$A$20:$G$31"

    # 样本量复算
    ws = wb.create_sheet("样本量复算")
    headers = ["实验ID", "基线率p0", "目标率p1", "绝对差", "p̄", "zα", "zβ", "分子项", "n/臂浮点", "n/臂", "两臂总样本", "合格日流量", "分流比例", "有效日流量", "原始天数", "成熟天数", "样本状态", "28天所需分流"]
    ws.cell(1, 1, f"{ENTITY} · MDE与样本量逐项复算").font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    for row, c in enumerate(CANDIDATES, 4):
        vals = [
            c["id"],
            (f"=VLOOKUP(A{row},{snap},6,FALSE)", c["baseline_rate"]),
            (f"=B{row}*(1+VLOOKUP(A{row},{snap},9,FALSE))", c["target_rate"]),
            (f"=C{row}-B{row}", c["absolute_delta"]),
            (f"=(B{row}+C{row})/2", c["pooled_rate"]),
            ("='源数据快照'!$B$38", Z_ALPHA),
            ("='源数据快照'!$B$39", Z_POWER),
            (f"=F{row}*SQRT(2*E{row}*(1-E{row}))+G{row}*SQRT(B{row}*(1-B{row})+C{row}*(1-C{row}))", (Z_ALPHA * math.sqrt(2 * c["pooled_rate"] * (1 - c["pooled_rate"])) + Z_POWER * math.sqrt(c["baseline_rate"] * (1 - c["baseline_rate"]) + c["target_rate"] * (1 - c["target_rate"])))),
            (f"=(H{row}/D{row})^2", c["n_float"]),
            (f"=CEILING(I{row},1)", c["n_per_arm"]),
            (f"=2*J{row}", c["total_sample"]),
            (f"=VLOOKUP(A{row},{snap},7,FALSE)", c["daily_users"]),
            (f"=VLOOKUP(A{row},{snap},8,FALSE)", c["traffic_alloc"]),
            (f"=L{row}*M{row}", c["effective_daily"]),
            (f"=K{row}/N{row}", c["raw_days"]),
            (f"=MAX('源数据快照'!$B$40,CEILING(O{row},'源数据快照'!$B$42))", c["mature_days"]),
            (f"=IF(P{row}<='源数据快照'!$B$41,\"达标\",\"不足\")", c["sample_status"]),
            (f"=K{row}/(L{row}*'源数据快照'!$B$41)", c["required_alloc_for_28d"]),
        ]
        fmts = {2: PCT6, 3: PCT6, 4: PCT6, 5: PCT6, 6: NUM6, 7: NUM6, 8: NUM6, 9: NUM3, 10: INT, 11: INT, 12: INT, 13: PCT6, 14: NUM2, 15: NUM6, 16: INT, 18: PCT6}
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=fmts.get(j))
    put(ws, 18, 1, "样本量闭合", bold=True)
    ws.merge_cells("A18:F18")
    for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
        put(ws, 19, j, h, bold=True, fill=HDR)
    sample_checks = [
        ("候选项数", "=COUNTA(A4:A15)", 12, "=12", 12, "候选池全覆盖"),
        ("样本达标数", '=COUNTIF(Q4:Q15,"达标")', 10, "=10", 10, "含门禁驳回项的统计可行性"),
        ("样本不足数", '=COUNTIF(Q4:Q15,"不足")', 2, "=2", 2, "E06/E11"),
        ("状态拆分", "=B20", 12, "=B21+B22", 12, "达标+不足=候选数"),
        ("两臂样本合计", "=SUM(K4:K15)", TOTAL_SAMPLE_ALL, f"={TOTAL_SAMPLE_ALL}", TOTAL_SAMPLE_ALL, "候选项口径合计，非去重人数"),
    ]
    for row, (name, lf, lv, rf, rv, note) in enumerate(sample_checks, 20):
        put(ws, row, 1, name)
        put(ws, row, 2, (lf, lv), fmt=INT)
        put(ws, row, 3, (rf, rv), fmt=INT)
        put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=INT)
        put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过"))
        put(ws, row, 6, note)
    autowidth(ws, [10, 12, 12, 12, 12, 12, 12, 14, 14, 12, 14, 14, 12, 14, 12, 12, 12, 16])
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"

    # 门禁合规判定
    ws = wb.create_sheet("门禁合规判定")
    headers = ["实验ID", "G1埋点", "G2单变量", "G3互斥日历", "G4合规", "G5护栏回滚", "通过项", "未通过项", "门禁结论", "首个未通过门禁", "证据摘要"]
    ws.cell(1, 1, f"{ENTITY} · 实验门禁合规逐项判定").font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    for row, c in enumerate(CANDIDATES, 4):
        vals = [c["id"]]
        for col, g in enumerate([g for g, _n, _d in GATES], 2):
            vals.append((f"=VLOOKUP(A{row},{gate_snap},{col},FALSE)", GATE_STATUS[c["id"]][g]))
        vals += [
            (f'=COUNTIF(B{row}:F{row},"通过")', c["gate_pass_count"]),
            (f"=5-G{row}", c["gate_fail_count"]),
            (f'=IF(G{row}=5,"通过","驳回")', c["gate_status"]),
            (f'=IF(B{row}="未通过","G1",IF(C{row}="未通过","G2",IF(D{row}="未通过","G3",IF(E{row}="未通过","G4",IF(F{row}="未通过","G5","无")))))', c["failed_gates"][0] if c["failed_gates"] else "无"),
            GATE_EVIDENCE[c["id"]],
        ]
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=INT if j in (7, 8) else None)
    put(ws, 18, 1, "门禁层级统计", bold=True)
    ws.merge_cells("A18:F18")
    for j, h in enumerate(["门禁", "名称", "通过数", "未通过数", "通过率", "未通过实验"], 1):
        put(ws, 19, j, h, bold=True, fill=HDR)
    col_by_gate = {"G1": "B", "G2": "C", "G3": "D", "G4": "E", "G5": "F"}
    fail_ids = {g: "、".join(c["id"] for c in CANDIDATES if GATE_STATUS[c["id"]][g] != "通过") or "无" for g, _n, _d in GATES}
    for row, (g, name, _desc) in enumerate(GATES, 20):
        col = col_by_gate[g]
        vals = [g, name, (f'=COUNTIF({col}4:{col}15,"通过")', GATE_LEVEL_PASS[g]), (f"=12-C{row}", GATE_LEVEL_FAIL[g]), (f"=C{row}/12", GATE_LEVEL_PASS[g] / 12), fail_ids[g]]
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=PCT6 if j == 5 else INT if j in (3, 4) else None)
    put(ws, 27, 1, "门禁闭合", bold=True)
    ws.merge_cells("A27:F27")
    for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "说明"], 1):
        put(ws, 28, j, h, bold=True, fill=HDR)
    gate_checks = [
        ("门禁判定项", "=12*5", GATE_EVAL_TOTAL, f"={GATE_EVAL_TOTAL}", GATE_EVAL_TOTAL, "12候选×5门禁"),
        ("通过判定", "=SUM(G4:G15)", GATE_PASS_TOTAL, f"={GATE_PASS_TOTAL}", GATE_PASS_TOTAL, "逐候选通过项合计"),
        ("未通过判定", "=SUM(H4:H15)", GATE_FAIL_TOTAL, f"={GATE_FAIL_TOTAL}", GATE_FAIL_TOTAL, "逐候选未通过项合计"),
        ("通过+未通过", "=B30+B31", GATE_EVAL_TOTAL, "=B29", GATE_EVAL_TOTAL, "判定闭合"),
        ("门禁驳回候选", '=COUNTIF(I4:I15,"驳回")', 3, "=3", 3, "E04/E09/E10"),
    ]
    for row, (name, lf, lv, rf, rv, note) in enumerate(gate_checks, 29):
        put(ws, row, 1, name)
        put(ws, row, 2, (lf, lv), fmt=INT)
        put(ws, row, 3, (rf, rv), fmt=INT)
        put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=INT)
        put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过"))
        put(ws, row, 6, note)
    autowidth(ws, [10, 12, 12, 14, 12, 14, 10, 10, 12, 16, 110])
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"

    # ICE评分排序
    ws = wb.create_sheet("ICE评分排序")
    headers = ["优先级", "实验ID", "候选名称", "Impact", "Confidence", "Ease", "ICE", "两臂总样本", "原始天数", "成本人天", "排序键", "同分标记", "门禁通过项", "样本状态", "最终状态", "排期资格"]
    ws.cell(1, 1, f"{ENTITY} · ICE评分、同分边界与优先级排序").font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    for row, c in enumerate(RANKED, 4):
        sample_lookup = f"'样本量复算'!$A$4:$R$15"
        vals = [
            c["ice_rank"], c["id"],
            (f"=VLOOKUP(B{row},{snap},2,FALSE)", c["name"]),
            (f"=VLOOKUP(B{row},{snap},10,FALSE)", c["impact"]),
            (f"=VLOOKUP(B{row},{snap},11,FALSE)", c["confidence"]),
            (f"=VLOOKUP(B{row},{snap},12,FALSE)", c["ease"]),
            (f"=D{row}*E{row}*F{row}", c["ice"]),
            (f"=VLOOKUP(B{row},{sample_lookup},11,FALSE)", c["total_sample"]),
            (f"=VLOOKUP(B{row},{sample_lookup},15,FALSE)", c["raw_days"]),
            (f"=VLOOKUP(B{row},{snap},13,FALSE)", c["cost_days"]),
            (f"=G{row}*100000000+E{row}*1000000+(100000-H{row})*10-J{row}", c["tie_key"]),
            (f"=IF(COUNTIF($G$4:$G$15,G{row})>1,\"同分边界\",\"无同分\")", "同分边界" if sum(1 for x in CANDIDATES if x["ice"] == c["ice"]) > 1 else "无同分"),
            (f"=VLOOKUP(B{row},'门禁合规判定'!$A$4:$K$15,7,FALSE)", c["gate_pass_count"]),
            (f"=VLOOKUP(B{row},{sample_lookup},17,FALSE)", c["sample_status"]),
            (f'=IF(M{row}<5,"门禁驳回",IF(N{row}="不足","降级探索","正式排期"))', c["final_status"]),
            (f'=IF(O{row}="正式排期","进入排期池","不进入")', "进入排期池" if c["final_status"] == "正式排期" else "不进入"),
        ]
        fmts = {1: INT, 4: INT, 5: INT, 6: INT, 7: INT, 8: INT, 9: NUM6, 10: INT, 11: INT, 13: INT}
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=fmts.get(j))
    put(ws, 18, 1, "同分判例复核", bold=True)
    ws.merge_cells("A18:H18")
    for j, h in enumerate(["判例", "左侧", "右侧", "共同ICE", "Confidence对比", "左侧样本", "右侧样本", "裁决"], 1):
        put(ws, 19, j, h, bold=True, fill=HDR)
    e03 = next(c for c in CANDIDATES if c["id"] == "E03")
    e04 = next(c for c in CANDIDATES if c["id"] == "E04")
    e05 = next(c for c in CANDIDATES if c["id"] == "E05")
    e06 = next(c for c in CANDIDATES if c["id"] == "E06")
    e07 = next(c for c in CANDIDATES if c["id"] == "E07")
    e08 = next(c for c in CANDIDATES if c["id"] == "E08")
    tie_rows = [
        ("ICE同分主判例", "E07购物车凑单推荐", "E03推送时机个性化", e07["ice"], e07["confidence"], e07["total_sample"], e03["total_sample"], "同分同Confidence；E07两臂总样本16,886小于E03的25,732，E07排前"),
        ("ICE同分附加判例", "E05搜索加权", "E06结算信任模块", e05["ice"], "7 vs 6", e05["total_sample"], e06["total_sample"], "Confidence 7>6，E05排前；E06随后因样本量不足降级"),
        ("ICE同分附加判例", "E04会员日玩法", "E08直播提醒优化", e04["ice"], e04["confidence"], e04["total_sample"], e08["total_sample"], "样本量E04较小故评分序靠前；但E04门禁驳回，不进入排期池"),
    ]
    for row, vals in enumerate(tie_rows, 20):
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=INT if j in (4, 5, 6, 7) else None)
    autowidth(ws, [9, 10, 24, 9, 12, 8, 8, 14, 12, 12, 16, 12, 12, 12, 12, 12])
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"

    # 状态与边界
    ws = wb.create_sheet("状态与边界")
    headers = ["实验ID", "候选名称", "ICE", "ICE优先级", "门禁通过项", "成熟天数", "样本状态", "最终状态", "处置动作", "边界类型", "边界说明"]
    ws.cell(1, 1, f"{ENTITY} · 最终状态、降级与驳回边界").font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    action = {
        "正式排期": "进入2026Q2正式验证排期，按完整周运行并在结束后7天内读数",
        "降级探索": "不进入确认性排期；转为小流量探索、延长观察或放宽MDE后再评审",
        "门禁驳回": "本季度驳回；先补齐门禁证据，不得以ICE高分覆盖不合规",
    }
    boundary_type = {}
    boundary_note = {}
    for c in CANDIDATES:
        if c["id"] in ("E03", "E07"):
            boundary_type[c["id"]] = "ICE同分"
            boundary_note[c["id"]] = "E07与E03均为ICE 288且Confidence均为6；按两臂总样本较小者优先，E07排前。"
        elif c["id"] in ("E04", "E09", "E10"):
            boundary_type[c["id"]] = "门禁不合规驳回"
            boundary_note[c["id"]] = GATE_EVIDENCE[c["id"]]
        elif c["id"] in ("E06", "E11"):
            boundary_type[c["id"]] = "样本量不足降级"
            boundary_note[c["id"]] = f"成熟期为{c['mature_days']}天，超过28天上限；只能降级探索或调整MDE/分流后复审。"
        else:
            boundary_type[c["id"]] = "常规"
            boundary_note[c["id"]] = "门禁通过且样本量达标，无特殊边界。"
    for row, c in enumerate(CANDIDATES, 4):
        vals = [
            c["id"],
            (f"=VLOOKUP(A{row},{snap},2,FALSE)", c["name"]),
            (f"=VLOOKUP(A{row},{snap},10,FALSE)*VLOOKUP(A{row},{snap},11,FALSE)*VLOOKUP(A{row},{snap},12,FALSE)", c["ice"]),
            c["ice_rank"],
            (f"=VLOOKUP(A{row},'门禁合规判定'!$A$4:$K$15,7,FALSE)", c["gate_pass_count"]),
            (f"=VLOOKUP(A{row},'样本量复算'!$A$4:$R$15,16,FALSE)", c["mature_days"]),
            (f"=VLOOKUP(A{row},'样本量复算'!$A$4:$R$15,17,FALSE)", c["sample_status"]),
            (f'=IF(E{row}<5,"门禁驳回",IF(G{row}="不足","降级探索","正式排期"))', c["final_status"]),
            action[c["final_status"]], boundary_type[c["id"]], boundary_note[c["id"]],
        ]
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=INT if j in (3, 4, 5, 6) else None)
    put(ws, 18, 1, "状态分布闭合", bold=True)
    ws.merge_cells("A18:F18")
    for j, h in enumerate(["最终状态", "数量", "占比", "实验ID", "两臂样本合计", "成本人天合计"], 1):
        put(ws, 19, j, h, bold=True, fill=HDR)
    ids_by_status = {s: "、".join(c["id"] for c in CANDIDATES if c["final_status"] == s) for s in STATUS_ORDER}
    for row, status in enumerate(STATUS_ORDER, 20):
        vals = [
            status,
            (f'=COUNTIF($H$4:$H$15,A{row})', STATUS_COUNT[status]),
            (f"=B{row}/12", STATUS_COUNT[status] / 12),
            ids_by_status[status],
            (f"=SUMIF($H$4:$H$15,A{row},'样本量复算'!$K$4:$K$15)", SAMPLE_BY_STATUS[status]),
            (f"=SUMIF($H$4:$H$15,A{row},'源数据快照'!$M$4:$M$15)", COST_BY_STATUS[status]),
        ]
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=PCT6 if j == 3 else INT if j in (2, 5, 6) else None)
    put(ws, 23, 1, "合计", bold=True)
    put(ws, 23, 2, ("=SUM(B20:B22)", 12), fmt=INT, bold=True)
    put(ws, 23, 3, ("=SUM(C20:C22)", 1.0), fmt=PCT6, bold=True)
    put(ws, 23, 5, ("=SUM(E20:E22)", TOTAL_SAMPLE_ALL), fmt=INT, bold=True)
    put(ws, 23, 6, ("=SUM(F20:F22)", TOTAL_COST), fmt=INT, bold=True)
    autowidth(ws, [10, 24, 8, 10, 12, 12, 12, 12, 64, 18, 88])
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"

    # 实验假设书
    ws = wb.create_sheet("实验假设书")
    headers = ["实验ID", "结构化实验假设", "自变量", "因变量/主指标", "基线率", "MDE相对提升", "MDE目标率", "证伪条件", "护栏"]
    ws.cell(1, 1, f"{ENTITY} · 12项候选实验假设结构化生成").font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    for row, c in enumerate(CANDIDATES, 4):
        hypothesis = f"若对{c['population']}实施“{c['intervention']}”这一单变量干预，则{c['metric']}由基线{pct6(c['baseline_rate'])}提升至不低于{pct6(c['target_rate'])}，因为{c['mechanism']}。"
        falsify = f"若实验组相对对照的真实提升为0或为负，或置信区间上界低于MDE相对提升{pct6(c['mde_rel'])}，则假设不支持；若任一护栏触发，结论不得放量。"
        vals = [
            c["id"], hypothesis, c["intervention"], c["metric"],
            (f"=VLOOKUP(A{row},'样本量复算'!$A$4:$R$15,2,FALSE)", c["baseline_rate"]),
            (f"=VLOOKUP(A{row},{snap},9,FALSE)", c["mde_rel"]),
            (f"=VLOOKUP(A{row},'样本量复算'!$A$4:$R$15,3,FALSE)", c["target_rate"]),
            falsify, c["guardrail"],
        ]
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=PCT6 if j in (5, 6, 7) else None)
    autowidth(ws, [10, 110, 68, 24, 12, 14, 12, 86, 62])
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"

    # 季度排期
    ws = wb.create_sheet("季度排期")
    headers = ["排期优先级", "实验ID", "候选名称", "mutex组", "成熟天数", "开始日", "结束日", "读数完成日", "命中618冻结", "超出季度", "负责人"]
    ws.cell(1, 1, f"{ENTITY} · 2026Q2正式实验排期输出").font = TF
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    for j, h in enumerate(headers, 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    schedule_by_id = {x["id"]: x for x in SCHEDULE}
    for row, c in enumerate(FORMAL_ORDER, 4):
        s = schedule_by_id[c["id"]]
        vals = [
            row - 3, c["id"],
            (f"=VLOOKUP(B{row},{snap},2,FALSE)", c["name"]),
            (f"=VLOOKUP(B{row},{snap},4,FALSE)", c["mutex"]),
            (f"=VLOOKUP(B{row},'样本量复算'!$A$4:$R$15,16,FALSE)", c["mature_days"]),
            s["start"],
            (f"=F{row}+E{row}-1", float(to_excel(s["end"]))),
            (f"=G{row}+'源数据快照'!$B$48", float(to_excel(s["readout_end"]))),
            (f"=IF(AND(F{row}<='源数据快照'!$B$46,G{row}>='源数据快照'!$B$45),1,0)", 0),
            (f"=IF(G{row}<='源数据快照'!$B$47,0,1)", 0),
            c["owner"],
        ]
        for j, v in enumerate(vals, 1):
            fmt = DATE_FMT if j in (6, 7, 8) else INT if j in (1, 5, 9, 10) else None
            put(ws, row, j, v, fmt=fmt)
    put(ws, 12, 1, "容量与互斥日复核", bold=True)
    ws.merge_cells("A12:L12")
    grid_headers = ["日期", "E01", "E05", "E07", "E03", "E02", "E08", "E12", "并行数", "FUNNEL冲突", "CRM冲突", "冻结窗违规"]
    for j, h in enumerate(grid_headers, 1):
        put(ws, 13, j, h, bold=True, fill=HDR)
    sched_cols = {"E01": 2, "E05": 3, "E07": 4, "E03": 5, "E02": 6, "E08": 7, "E12": 8}
    schedule_row = {c["id"]: idx for idx, c in enumerate(FORMAL_ORDER, 4)}
    grid_days = (date(2026, 5, 31) - EXEC_START).days + 1
    for offset in range(grid_days):
        day = EXEC_START + timedelta(days=offset)
        row = 14 + offset
        put(ws, row, 1, day, fmt=DATE_FMT)
        for c in FORMAL_ORDER:
            sr = schedule_row[c["id"]]
            active = 1 if c["schedule_start"] <= day <= c["schedule_end"] else 0
            formula = f"=IF(AND(A{row}>=$F${sr},A{row}<=$G${sr}),1,0)"
            put(ws, row, sched_cols[c["id"]], (formula, active), fmt=INT)
        active_total = sum(1 for c in FORMAL_ORDER if c["schedule_start"] <= day <= c["schedule_end"])
        funnel_conflict = 1 if all((next(c for c in FORMAL_ORDER if c["id"] == eid)["schedule_start"] <= day <= next(c for c in FORMAL_ORDER if c["id"] == eid)["schedule_end"]) for eid in ("E01", "E07")) else 0
        crm_conflict = 1 if all((next(c for c in FORMAL_ORDER if c["id"] == eid)["schedule_start"] <= day <= next(c for c in FORMAL_ORDER if c["id"] == eid)["schedule_end"]) for eid in ("E03", "E08")) else 0
        blackout_hit = 1 if BLACKOUT_START <= day <= BLACKOUT_END and active_total else 0
        put(ws, row, 9, (f"=SUM(B{row}:H{row})", active_total), fmt=INT)
        put(ws, row, 10, (f"=IF(AND(B{row}=1,D{row}=1),1,0)", funnel_conflict), fmt=INT)
        put(ws, row, 11, (f"=IF(AND(E{row}=1,G{row}=1),1,0)", crm_conflict), fmt=INT)
        put(ws, row, 12, (f"=IF(AND(A{row}>='源数据快照'!$B$45,A{row}<='源数据快照'!$B$46,I{row}>0),1,0)", blackout_hit), fmt=INT)
    summary_row = 14 + grid_days + 1
    put(ws, summary_row, 1, "期间校验", bold=True)
    put(ws, summary_row, 2, "最大并行", bold=True)
    put(ws, summary_row, 3, (f"=MAX(I14:I{13 + grid_days})", MAX_CONCURRENT), fmt=INT)
    put(ws, summary_row, 4, "FUNNEL冲突日", bold=True)
    put(ws, summary_row, 5, (f"=SUM(J14:J{13 + grid_days})", 0), fmt=INT)
    put(ws, summary_row, 6, "CRM冲突日", bold=True)
    put(ws, summary_row, 7, (f"=SUM(K14:K{13 + grid_days})", 0), fmt=INT)
    put(ws, summary_row, 8, "冻结窗违规日", bold=True)
    put(ws, summary_row, 9, (f"=SUM(L14:L{13 + grid_days})", 0), fmt=INT)
    autowidth(ws, [12, 10, 10, 10, 10, 10, 10, 10, 10, 14, 12, 14])
    ws.column_dimensions["C"].width = 24
    ws.column_dimensions["K"].width = 18
    wrap_all(ws, 1)
    ws.freeze_panes = "A4"

    # 结论总览
    ws = wb.create_sheet("结论总览", 0)
    ws.cell(1, 1, f"{ENTITY} · 2026Q2增长实验backlog优先级排序结论").font = TF
    ws.merge_cells("A1:F1")
    for row, label, val, fmt in [
        (3, "计划冻结日", PLAN_FREEZE, DATE_FMT), (4, "执行季度起点", QUARTER_START, DATE_FMT),
        (5, "执行季度终点", QUARTER_END, DATE_FMT), (6, "首个排期周一", EXEC_START, DATE_FMT),
        (7, "统计口径", "双侧α=0.05；power=80%；成熟期14~28天；完整周取整", None),
    ]:
        put(ws, row, 1, label, bold=True)
        put(ws, row, 2, val, fmt=fmt)
    for j, h in enumerate(["模块", "结果", "依据/说明"], 1):
        put(ws, 10, j, h, bold=True, fill=HDR)
    overview = [
        ("候选实验数", ("=COUNTA('状态与边界'!A4:A15)", 12), "季度候选池"),
        ("正式排期", ('=COUNTIF(\'状态与边界\'!$H$4:$H$15,"正式排期")', 7), "门禁通过且样本量达标"),
        ("降级探索", ('=COUNTIF(\'状态与边界\'!$H$4:$H$15,"降级探索")', 2), "样本量不足"),
        ("门禁驳回", ('=COUNTIF(\'状态与边界\'!$H$4:$H$15,"门禁驳回")', 3), "任一门禁未通过"),
        ("状态闭合", ("=B12+B13+B14", 12), "应等于候选实验数"),
        ("门禁判定项", ("='门禁合规判定'!B29", 60), "12×5"),
        ("门禁通过项", ("='门禁合规判定'!B30", 57), "G1/G3/G4各1个失败"),
        ("样本量达标", ('=COUNTIF(\'样本量复算\'!$Q$4:$Q$15,"达标")', 10), "含被门禁驳回候选"),
        ("两臂样本合计", ("=SUM('样本量复算'!K4:K15)", TOTAL_SAMPLE_ALL), "候选项口径合计，非去重"),
        ("正式排期样本合计", ('=SUMIF(\'状态与边界\'!$H$4:$H$15,"正式排期",\'样本量复算\'!$K$4:$K$15)', SAMPLE_BY_STATUS["正式排期"]), "7项正式验证"),
        ("实施成本合计", ("='状态与边界'!F23", TOTAL_COST), "人天；正式54+降级14+驳回25"),
        ("正式排期成本", ("='状态与边界'!F20", COST_BY_STATUS["正式排期"]), "人天"),
        ("最大并行", (f"='季度排期'!C{summary_row}", MAX_CONCURRENT), "容量上限3"),
        ("冻结窗违规日", (f"='季度排期'!I{summary_row}", 0), "618冻结窗"),
        ("最后实验结束", (f"=MAX('季度排期'!G4:G10)", float(to_excel(date(2026, 5, 24)))), "正式验证均在5月24日前结束"),
        ("最后读数完成", (f"=MAX('季度排期'!H4:H10)", float(to_excel(date(2026, 5, 31)))), "为6月复盘与618冻结预留窗口"),
    ]
    for i, row_vals in enumerate(overview, 11):
        for j, v in enumerate(row_vals, 1):
            fmt = DATE_FMT if i in (25, 26) and j == 2 else INT if j == 2 else None
            put(ws, i, j, v, fmt=fmt)
    put(ws, 29, 1, "正式排期顺序", bold=True)
    ws.merge_cells("A29:F29")
    for j, h in enumerate(["顺序", "实验ID", "候选名称", "ICE", "开始日", "结束日"], 1):
        put(ws, 30, j, h, bold=True, fill=HDR)
    for row, c in enumerate(FORMAL_ORDER, 31):
        s = schedule_by_id[c["id"]]
        vals = [row - 30, c["id"], c["name"], c["ice"], s["start"], s["end"]]
        for j, v in enumerate(vals, 1):
            put(ws, row, j, v, fmt=DATE_FMT if j in (5, 6) else INT if j in (1, 4) else None)
    autowidth(ws, [26, 34, 76, 12, 14, 14])
    wrap_all(ws, 1)

    # 勾稽与口径
    ws = wb.create_sheet("勾稽与口径")
    ws.cell(1, 1, f"{ENTITY} · 计数、样本量、成本与排期勾稽").font = TF
    ws.merge_cells("A1:G1")
    for j, h in enumerate(["校验项", "左侧值", "右侧值", "差异", "结果", "口径说明", "来源"], 1):
        put(ws, 3, j, h, bold=True, fill=HDR)
    closure_rows = [
        ("候选状态闭合", "=COUNTA('状态与边界'!A4:A15)", 12, "='状态与边界'!B23", 12, "正式+降级+驳回=候选数", "状态与边界"),
        ("门禁判定闭合", "='门禁合规判定'!B29", 60, "='门禁合规判定'!B32", 60, "通过+未通过=60项", "门禁合规判定"),
        ("样本量状态闭合", "=COUNTA('样本量复算'!A4:A15)", 12, "='样本量复算'!B23", 12, "达标+不足=候选数", "样本量复算"),
        ("两臂样本合计", "='状态与边界'!E23", TOTAL_SAMPLE_ALL, "='样本量复算'!B24", TOTAL_SAMPLE_ALL, "按状态合计=逐项合计", "样本量复算/状态与边界"),
        ("成本合计", "='状态与边界'!F23", TOTAL_COST, f"={TOTAL_COST}", TOTAL_COST, "正式54+降级14+驳回25=93人天", "状态与边界"),
        ("容量上限", f"='季度排期'!C{summary_row}", MAX_CONCURRENT, f"={MAX_CONCURRENT}", MAX_CONCURRENT, "最大并行不超过3", "季度排期"),
        ("mutex冲突", f"='季度排期'!E{summary_row}+'季度排期'!G{summary_row}", 0, "=0", 0, "FUNNEL与CRM冲突日均为0", "季度排期"),
        ("冻结窗违规", f"='季度排期'!I{summary_row}", 0, "=0", 0, "618冻结窗违规日为0", "季度排期"),
    ]
    for row, (name, lf, lv, rf, rv, note, source) in enumerate(closure_rows, 4):
        put(ws, row, 1, name)
        put(ws, row, 2, (lf, lv), fmt=INT)
        put(ws, row, 3, (rf, rv), fmt=INT)
        put(ws, row, 4, (f"=ROUND(B{row}-C{row},2)", 0), fmt=INT)
        put(ws, row, 5, (f'=IF(ABS(D{row})<0.005,"通过","失败")', "通过"))
        put(ws, row, 6, note)
        put(ws, row, 7, source)
    put(ws, 14, 1, "口径说明", bold=True)
    ws.merge_cells("A14:G14")
    notes = [
        ("场景边界", "本题是多实验backlog优先级排序；不是单一实验的深度因果估计量设计，也不是实验结束后的显著性检验。"),
        ("ICE", "同分先Confidence、再较小两臂总样本、再较低成本、最后ID升序；排序键仅为透明复算，不改变规则。"),
        ("MDE", "target_rate=baseline×(1+MDE)；样本量按双侧α=0.05、power=80%、两臂等比例计算。"),
        ("门禁", "任一G1~G5未通过即驳回；门禁优先于ICE与样本量。"),
        ("降级", "成熟天数超过28天即样本量不足；E06/E11不得作为确认性验证排期。"),
        ("日期", "开始/结束均按闭区间；日期公式缓存为Excel serial。"),
        ("精度", "比例显示0.000000%；计数差异必须为0。平台能力选项数量/顺序以领取时为准。"),
    ]
    for row, (name, note) in enumerate(notes, 15):
        put(ws, row, 1, name)
        put(ws, row, 2, note)
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=7)
    autowidth(ws, [24, 18, 18, 12, 12, 64, 28])
    wrap_all(ws, 1)

    formula_count = len(EXPECT)
    max_semantic_error = validate_formula_semantics(wb)
    path = os.path.join(DEL, "季度实验backlog优先级排序报告.xlsx")
    save_cached(wb, path)

    # Readback validation of cached values.
    wv = openpyxl.load_workbook(path, data_only=True)
    wf = openpyxl.load_workbook(path, data_only=False)
    actual_formulas = sum(1 for s in wf for row in s for c in row if c.data_type == "f")
    assert actual_formulas == formula_count, (actual_formulas, formula_count)
    errors = []
    for (sheet, coord), expected in EXPECT.items():
        got = wv[sheet][coord].value
        if isinstance(got, datetime):
            got = float(to_excel(got.date()))
        elif isinstance(got, date):
            got = float(to_excel(got))
        ok = (got == expected) if isinstance(expected, str) else (got is not None and abs(float(got) - float(expected)) < 1e-8)
        if not ok:
            errors.append((sheet, coord, expected, got))
    assert not errors, errors[:10]
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    cached = 0
    with zipfile.ZipFile(path) as z:
        for fn in z.namelist():
            if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
                root = ET.fromstring(z.read(fn))
                for c in root.iter(f"{{{ns}}}c"):
                    if c.find(f"{{{ns}}}f") is not None:
                        assert c.find(f"{{{ns}}}v") is not None, (fn, c.attrib)
                        cached += 1
    assert cached == formula_count, (cached, formula_count)
    return path, formula_count, cached, max_semantic_error, wb.sheetnames


# ---------- stats, spec, docs and brand scan ----------
def sample_size_for(p0, mde_rel):
    p1 = p0 * (1 + mde_rel)
    delta = p1 - p0
    pbar = (p0 + p1) / 2
    numerator = Z_ALPHA * math.sqrt(2 * pbar * (1 - pbar)) + Z_POWER * math.sqrt(p0 * (1 - p0) + p1 * (1 - p1))
    n_float = (numerator / delta) ** 2
    n_arm = math.ceil(n_float)
    return n_arm, n_arm * 2


def write_outputs(path, formula_count, cached_count, semantic_error, sheetnames):
    today = date.today().isoformat()
    ids_by_status = {s: "、".join(c["id"] for c in CANDIDATES if c["final_status"] == s) for s in STATUS_ORDER}
    ranked_text = " > ".join(f"{c['id']}({c['ice']})" for c in RANKED)
    formal_text = "、".join(c["id"] for c in FORMAL_ORDER)
    schedule_text = "；".join(f"{x['id']} {x['start'].isoformat()}~{x['end'].isoformat()}" for x in SCHEDULE)
    e03 = next(c for c in CANDIDATES if c["id"] == "E03")
    e06 = next(c for c in CANDIDATES if c["id"] == "E06")
    e07 = next(c for c in CANDIDATES if c["id"] == "E07")
    e11 = next(c for c in CANDIDATES if c["id"] == "E11")
    e06_relaxed_n, e06_relaxed_total = sample_size_for(e06["baseline_rate"], 0.025)
    e11_relaxed_n, e11_relaxed_total = sample_size_for(e11["baseline_rate"], 0.18)
    e06_relaxed_mature = ceil_week(e06_relaxed_total / e06["effective_daily"])
    e11_relaxed_mature = ceil_week(e11_relaxed_total / e11["effective_daily"])
    assert (e06_relaxed_n, e06_relaxed_total, e06_relaxed_mature) == (11484, 22968, 28)
    assert (e11_relaxed_n, e11_relaxed_total, e11_relaxed_mature) == (8529, 17058, 28)

    def overlap_day_count(a_start, a_end, b_start, b_end):
        start = max(a_start, b_start)
        end = min(a_end, b_end)
        return max((end - start).days + 1, 0) if start <= end else 0

    sched_by_id = {x["id"]: x for x in SCHEDULE}
    funnel_conflict_days = overlap_day_count(sched_by_id["E01"]["start"], sched_by_id["E01"]["end"], sched_by_id["E07"]["start"], sched_by_id["E07"]["end"])
    crm_conflict_days = overlap_day_count(sched_by_id["E03"]["start"], sched_by_id["E03"]["end"], sched_by_id["E08"]["start"], sched_by_id["E08"]["end"])
    mutex_conflict_days = funnel_conflict_days + crm_conflict_days
    blackout_violation_days = sum(overlap_day_count(x["start"], x["end"], BLACKOUT_START, BLACKOUT_END) for x in SCHEDULE)
    assert (funnel_conflict_days, crm_conflict_days, mutex_conflict_days, blackout_violation_days) == (0, 0, 0, 0)
    sensitivity = {
        "E06": {
            "current_mde_rel": e06["mde_rel"], "current_total_sample": e06["total_sample"], "current_mature_days": e06["mature_days"],
            "required_allocation_for_28d": e06["required_alloc_for_28d"], "required_allocation_pct6": pct6(e06["required_alloc_for_28d"]),
            "relaxed_mde_rel": 0.025, "relaxed_total_sample": e06_relaxed_total, "relaxed_mature_days": e06_relaxed_mature,
        },
        "E11": {
            "current_mde_rel": e11["mde_rel"], "current_total_sample": e11["total_sample"], "current_mature_days": e11["mature_days"],
            "required_allocation_for_28d": e11["required_alloc_for_28d"], "required_allocation_pct6": pct6(e11["required_alloc_for_28d"]),
            "relaxed_mde_rel": 0.18, "relaxed_total_sample": e11_relaxed_total, "relaxed_mature_days": e11_relaxed_mature,
        },
    }
    closure_diffs = {
        "status_count": sum(STATUS_COUNT.values()) - len(CANDIDATES),
        "gate_cells": GATE_PASS_TOTAL + GATE_FAIL_TOTAL - GATE_EVAL_TOTAL,
        "sample_status_count": sum(SAMPLE_STATUS_COUNT.values()) - len(CANDIDATES),
        "sample_by_status": sum(SAMPLE_BY_STATUS.values()) - TOTAL_SAMPLE_ALL,
        "cost_by_status": sum(COST_BY_STATUS.values()) - TOTAL_COST,
        "formal_schedule_count": len(SCHEDULE) - STATUS_COUNT["正式排期"],
        "capacity_excess": MAX_ACTIVE - MAX_CONCURRENT,
    }
    assert all(v == 0 for v in closure_diffs.values()), closure_diffs

    skill_desc = "业务实验与因果评估工作流是「数据与决策」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「业务决策需要因果证据」启动，编排实验假设定义、样本量与功效测算、指标显著性检验、因果解读与放量决策的原子Skill，交付可复算、可审计的实验评估结论。"
    roles = "数据分析师、实验平台运营、增长分析师、业务分析经理、数据科学家、实验经理"
    ability_options = "实验假设结构化生成 ||| ICE优先级评分 ||| MDE与样本量估算 ||| 实验门禁合规判定 ||| 实验假设书与排期输出"

    prompt = f"""你是{ENTITY}增长团队的数据分析师。2026Q2季度规划冻结日为2026-03-20，团队需要对12个候选增长实验组成的季度backlog进行优先级排序，输出《季度实验backlog优先级排序报告.xlsx》，供季度实验排期、资源协调和门禁补证使用。

现提供：附件01实验治理规则与排期口径；附件02季度候选实验池（12项，含详情页改版、优惠券面额、推送时机、会员日玩法等候选）；附件03流量基线与样本量参数；附件04门禁证据与互斥台账；附件05实施成本与容量日历。

请完成：①为每项候选生成结构化实验假设，明确目标人群、单变量干预、主指标、基线率、MDE目标率、机制解释、证伪条件与护栏；②按ICE=Impact×Confidence×Ease评分并排序，同分先比Confidence，再比两臂总样本量较小者，再比实施成本较低者，最后按实验ID升序；③按附件给定双侧α=0.05、power=80%的比例指标样本量公式，逐项计算MDE目标率、n/臂、两臂总样本、有效日流量、原始达标天数和成熟天数，成熟天数下限14天、向上取完整周、超过28天为样本量不足；④逐项判定G1埋点、G2单变量、G3互斥日历、G4法务隐私、G5护栏回滚五项门禁，任一未通过即门禁驳回；⑤把候选分为正式排期、降级探索、门禁驳回三类，样本量不足但门禁通过的候选只能降级探索；⑥在最多3个正式验证并行、同mutex组不重叠、2026-06-15~2026-06-21大促冻结窗不得命中的约束下输出季度排期、读数完成日和负责人；排期按正式优先级顺序插入，每项取最早可行开始日，低优先级可填入不阻塞高优先级实验的容量空档；⑦明确ICE同分、门禁不合规驳回、样本量不足降级三个边界判例，并完成候选数、门禁判定项、样本量、成本和排期容量勾稽。

注意：本题是多实验backlog优先级排序，不是单一实验的深度因果估计量设计，也不是实验结束后的显著性检验。比例保留6位小数，样本量向上取整，日期按闭区间计算；所有数字须可由附件01~05独立复算，计数勾稽差必须为0。"""

    golden = f"""《季度实验backlog优先级排序报告》目标结论
（{ENTITY} · 2026Q2增长实验backlog · 计划冻结日2026-03-20）

一、组合结论
12项候选实验全部完成结构化假设、ICE评分、MDE样本量估算和五项门禁判定。最终状态为正式排期7项、降级探索2项、门禁驳回3项，合计12项且闭合差为0。门禁判定共60项，通过57项、未通过3项；样本量口径达标10项、不足2项。

二、ICE排序与同分边界
全量ICE优先级为：{ranked_text}。正式排期顺序在剔除降级与驳回项后为：{formal_text}。关键同分判例是E07购物车凑单推荐与E03推送时机个性化：两项ICE均为288、Confidence均为6；按同分规则比较两臂总样本，E07为16,886，小于E03的25,732，因此E07排前。E05与E06同为294，但E05 Confidence为7高于E06的6；E04与E08同为225，E04样本量较小但随后因门禁驳回不得排期。

三、MDE与样本量复算
样本量公式采用双侧α=0.05、power=80%，p̄=(p0+p1)/2，n/臂向上取整，两臂总样本=2×n/臂。正式排期项的两臂样本与成熟天数为：E01 88,964/21天，E05 56,900/21天，E07 16,886/14天，E03 25,732/14天，E02 29,176/28天，E08 19,514/28天，E12 12,872/14天。正式排期样本合计250,044个候选项口径样本（非去重人数）。

四、门禁合规判定
G1埋点、G2单变量、G3互斥日历、G4法务隐私、G5护栏回滚的通过数分别为11/12/11/11/12。E04因G3未通过驳回：会员日玩法与大促主会场共用PROMO流量位且无干净窗口；E09因G1未通过驳回：包裹卡扫码入会归因事件未联调；E10因G4未通过驳回：裂变授权与隐私文案未完成评审。门禁结论优先于ICE，不得用高分覆盖不合规。

五、样本量不足降级
E06结算页信任保障模块ICE为294，但MDE 2.000000%对应两臂总样本36,000、原始达标33.488372天、成熟期35天，超过28天上限；E11订阅补货提醒两臂总样本21,404、原始达标29.121088天、成熟期35天，也超过上限。两项只能降级探索。复审路径可量化：E06若把MDE放宽至2.500000%，两臂样本降至22,968且28天可达，或把分流比例从25.000000%提高到至少29.900332%；E11若把MDE放宽至18.000000%，两臂样本降至17,058且28天可达，或把分流比例提高到至少36.401361%。

六、季度排期
正式排期在最多3个并行、同mutex不重叠、2026-06-15~2026-06-21冻结窗不得命中的约束下生成：{schedule_text}。读数完成日依次为2026-05-03（E01/E05）、2026-05-17（E07）、2026-04-26（E03）、2026-05-24（E02）、2026-05-31（E08/E12）。最大并行为3，FUNNEL冲突0天，CRM冲突0天，冻结窗违规0天；所有正式实验在2026-05-24前结束，为6月复盘与大促冻结预留窗口。

七、勾稽要求
交付物须保留12项候选的假设、ICE、样本量、门禁、状态、边界与排期证据。状态计数7+2+3=12；门禁57+3=60；样本量达标10+不足2=12；两臂样本总量367,824=正式250,044+降级57,404+驳回60,376；实施成本93人天=正式54+降级14+驳回25。所有勾稽差均为0，比例保留6位小数。"""

    steps = [
        "锁定治理口径：读取附件01的ICE同分规则、样本量公式、门禁优先级、14~28天成熟期、最多3并行、mutex和大促冻结窗约束，确认本题只做多实验backlog排序。",
        "结构化12项假设：逐项提取目标人群、单变量干预、主指标、基线率、MDE、机制、证伪条件和护栏，避免把多变量或业务愿望写成实验假设。",
        "计算ICE并排序：按Impact×Confidence×Ease逐项评分；对ICE同分先比Confidence，再比两臂总样本，再比成本，最后按ID升序，显式保留E07/E03同分判例。",
        "复算MDE样本量：由baseline×(1+MDE)得目标率，按p̄公式计算n/臂并向上取整，再用有效日流量换算原始天数，按下限14天和完整周规则得成熟天数。",
        "判定门禁与状态：逐候选核验G1~G5；任一未通过即门禁驳回。门禁通过但成熟天数>28天为降级探索，其余进入正式排期池，并完成7/2/3计数闭合。",
        "生成排期与勾稽：按正式优先级顺序插入排期，每项取满足最多3并行、同mutex互斥和冻结窗约束的最早可行开始日；低优先级可填入不阻塞高优先级的空档，再复核候选数、门禁60项、样本量、成本、容量、冲突和冻结窗差异均为0。",
    ]

    rubrics = [
        ["多实验backlog任务边界理解正确","必须覆盖12个候选实验的组合排序、门禁与排期；不得只设计单一实验，也不得输出实验结束后的显著性检验结论","本题价值在组合治理与资源排序，任务边界错误会导致交付物类型错误","提示词任务边界、附件01 R-01、交付物结论总览/勾稽与口径","候选数=12；正式/降级/驳回三类齐全；边界偏离即失败","允许增加组合治理说明，但不得把T1单实验因果估计量设计套用到本题","只挑一个高ICE实验写深度假设书、忽略其余11项——没有完成backlog排序"],
        ["实验假设结构化生成完整","12项均须包含目标人群、单变量干预、主指标、基线率、MDE目标率、机制、证伪条件与护栏；干预不得混入多变量","结构化假设是后续ICE、样本量与门禁判定的前提，缺失任一要素会导致不可证伪","附件02候选实验池、交付物实验假设书","12/12覆盖；E01基线12.600000%、目标13.230000%；E12基线33.600000%、目标35.952000%","允许改写句式，但必须保留if-then-because因果链与可证伪条件","只写‘优化详情页提升转化’、无人群/变量/指标/证伪条件——假设不可执行"],
        ["ICE评分与排序正确","逐项使用ICE=Impact×Confidence×Ease；全量顺序为E01(320)、E05(294)、E06(294)、E07(288)、E03(288)、E02(252)、E04(225)、E08(225)、E11(210)、E12(180)、E09(168)、E10(150)","ICE是季度资源排序主键，维度错用或漏算会直接改变排期","附件01 ICE规则、附件02三维输入、交付物ICE评分排序","ICE乘积与全量优先级容差±0；不得把成本当除数或改用ROI","允许并列展示成本/样本量解释，但不得改变既定排序规则","把Impact+Confidence+Ease相加、只按Impact排序或漏掉E06/E04的排序位置——评分错误"],
        ["ICE同分边界裁决正确","E07与E03必须识别为ICE同分288且Confidence同为6；再按两臂总样本16,886<25,732判定E07排前；同时说明E05/E06、E04/E08同分处理","同分规则是本题核心边界判例，能检验是否真正执行规则而非凭直觉排序","附件01 R-02、交付物ICE评分排序同分判例复核","E07优先级4、E03优先级5；样本量比较数字容差±0","允许用排序键或文字规则表达，但必须说清Confidence、样本量、成本的先后顺序","只看ICE同分就随机排序、按原始列表顺序排E03在前，或未说明裁决依据——边界失败"],
        ["MDE与样本量估算正确","目标率=baseline×(1+MDE)；使用双侧α=0.05、power=80%的p̄公式；n/臂向上取整，两臂总样本=2n；E01/E05/E07/E03/E02/E08/E12分别为88,964/56,900/16,886/25,732/29,176/19,514/12,872","样本量决定是否能做确认性验证，公式和取整错误会造成错误排期","附件01 R-05、附件03统计参数、交付物样本量复算","n/臂依次为44,482/28,450/8,443/12,866/14,588/9,757/6,436；容差±0","允许使用等价比例样本量公式，但必须在报告中写明并复算到相同或可解释差异","漏掉p̄、用单侧α、忘记乘2臂或不向上取整——样本量错误"],
        ["流量换算与成熟期判定正确","有效日流量=合格日流量×分流比例；原始天数=两臂总样本/有效日流量；下限14天并向上取完整周；>28天为不足。E06原始33.488372天、成熟35天；E11原始29.121088天、成熟35天","成熟期把统计需求转换成季度排期约束，整周和上限是能否正式排期的关键","附件01 R-06/R-07、附件03流量输入、交付物样本量复算","达标10项、不足2项；E06/E11成熟天数均为35，容差±0；天数按闭区间","允许列自然日和周数两种表达，但不得改变14天下限、7天取整和28天上限","直接用原始天数不取整、忽略最低14天、把35天硬塞进季度——周期判定错误"],
        ["实验门禁合规判定正确","12×5=60项门禁判定；通过57、未通过3；G1/G2/G3/G4/G5通过数为11/12/11/11/12；E04因G3、E09因G1、E10因G4驳回","门禁是合规底线，优先级高于ICE和样本量，不能用商业潜力覆盖","附件04门禁证据、交付物门禁合规判定","驳回候选恰为E04/E09/E10；门禁判定项与通过/未通过计数容差±0","允许补充门禁证据表，但不得把未通过写成风险备注后继续排期","漏判E04日历冲突、把E09埋点缺失当可上线风险、忽略E10隐私评审——门禁失败"],
        ["最终状态分类与计数闭合正确","正式排期7项、降级探索2项、门禁驳回3项；状态合计12；样本总量367,824=正式250,044+降级57,404+驳回60,376；成本93人天=54+14+25","状态分类把评分、样本量和门禁合成执行决策，闭合计数保证没有遗漏候选","交付物状态与边界、勾稽与口径","状态计数7/2/3，样本和成本拆分容差±0；勾稽差=0","允许增加候补或复评备注，但三类主状态必须互斥且完备","把降级项仍放入正式排期、把驳回项列为候补，或状态合计不等于12——分类失败"],
        ["季度排期输出正确","正式排期顺序为E01、E05、E07、E03、E02、E08、E12；日期分别为2026-04-06~04-26、2026-04-06~04-26、2026-04-27~05-10、2026-04-06~04-19、2026-04-20~05-17、2026-04-27~05-24、2026-05-11~05-24；读数缓冲7天","排期是backlog prioritization的最终执行产物，必须同时满足容量、mutex和日历约束","附件01/05日历规则、交付物季度排期","最大并行=3、FUNNEL冲突0天、CRM冲突0天、冻结窗违规0天；日期容差±0天","允许采用等价的资源约束排程表达，但必须说明为什么低优先级实验可穿插在容量空档","只给优先级列表不给日期、超过3个并行、FUNNEL或CRM重叠、命中2026-06-15~06-21冻结窗——排期失败"],
        ["组合治理洞察与复审路径（加分项）","提出至少1条基于实算结果的治理建议，例如E06放宽MDE至2.500000%后两臂样本22,968且28天可达，或分流升至29.900332%；E11放宽MDE至18.000000%后两臂样本17,058，或分流升至36.401361%；也可建议先补E09埋点/E10隐私评审","加分项考察把计算结果转化为下一季度实验治理动作的能力，而不是复述排序","交付物状态与边界、样本量复算、勾稽与口径","建议必须引用具体实验ID、样本量、天数或分流比例；阈值数字容差±0.000001个百分点","允许提出等价复审路径，如延长观察窗、改探索性研究或合并学习 agenda","只写‘建议后续优化’无数字，或建议绕过门禁直接上线——不构成加分"],
    ]

    spec = {
        "tid": TID, "s2": "业务实验与因果评估工作流", "s3": "定义业务实验假设", "industry": "零售电商", "meta_hit": True,
        "skill_desc": skill_desc, "roles": roles, "ability_options": ability_options, "ability_pick": [0, 1, 2, 3, 4],
        "qualification": "9年零售电商增长分析、实验平台治理与季度实验组合管理经验，主导过母婴消费品多实验backlog优先级排序、ICE评分校准、比例指标MDE与样本量估算、实验门禁合规评审、mutex/容量/大促冻结窗排期和复盘治理；能够把候选实验池转化为可复算、可审计、可执行的季度实验假设书与排期报告。",
        "prompt": prompt,
        "attach_list": "附件01_实验治理规则与排期口径.xlsx；附件02_季度候选实验池.xlsx；附件03_流量基线与样本量参数.xlsx；附件04_门禁证据与互斥台账.xlsx；附件05_实施成本与容量日历.xlsx（5份）",
        "long_attach1": "本题需要5份附件，因为季度实验backlog排序不是单一表格打分。附件01固化ICE、同分、样本量、门禁、成熟期和排期规则；附件02提供12个候选的人群、干预、机制、证据和ICE三维输入；附件03提供基线率、合格日流量、分流比例、MDE和统计参数；附件04提供五项门禁证据、mutex与大促日历；附件05提供成本、负责人、容量、护栏和历史证据。缺任一附件，ICE排序、样本量、门禁驳回、降级或排期均不能唯一复算。",
        "steps": steps,
        "golden": golden,
        "deliverable": "季度实验backlog优先级排序报告.xlsx（deliverables/，9个工作表：结论总览/源数据快照/样本量复算/门禁合规判定/ICE评分排序/状态与边界/实验假设书/季度排期/勾稽与口径，真实公式含OOXML缓存）",
        "long_attach2": "交付物含9张工作表：结论总览给出状态、样本量、成本和排期关键结果；源数据快照保存候选、门禁和参数镜像；样本量复算逐项保留目标率、p̄、n/臂、两臂样本、有效流量和成熟天数；门禁合规判定保留12×5证据；ICE评分排序保留排序键与同分判例；状态与边界给出正式/降级/驳回处置；实验假设书保留12份可证伪假设；季度排期逐日验证容量、mutex和冻结窗；勾稽与口径闭合所有计数。压缩会丢失审计链。",
        "rubrics": rubrics,
        "online": False, "difficulty": "high", "position": "数据分析师",
    }
    json.dump(spec, open(os.path.join(HERE, "spec.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=1)

    ability_text = "实验假设结构化生成 \\|\\|\\| ICE优先级评分 \\|\\|\\| MDE与样本量估算 \\|\\|\\| 实验门禁合规判定 \\|\\|\\| 实验假设书与排期输出 [5/5]"
    task_md = f'''---
title: 定义业务实验假设 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 定义业务实验假设 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 定义业务实验假设 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 增长团队对2026Q2的12个候选实验做季度backlog优先级排序。候选覆盖详情页改版、优惠券面额、推送时机、会员日玩法、搜索加权、结算信任、购物车凑单、直播提醒、包裹卡入会、裂变激励、订阅补货和新客画像问卷。任务链路为实验假设结构化生成→ICE优先级评分→MDE与样本量估算→实验门禁合规判定→实验假设书与排期输出。

## 与同波 T1 区隔

- 本题是**多实验 backlog 排期优先级**。
- T1 是**单实验深度假设设计**，重点是因果估计量、H1/H0、指标分层、实验周期与成熟期。
- 本题不执行实验，不做实验结束后的显著性检验，不把单一候选扩写成完整深度实验方案。
- 核心判例是 ICE 同分裁决、门禁不合规驳回、样本量不足降级。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一B契约；域名是「数据与决策」。`ability_options` 已剥掉旧格式后缀，`ability_pick=[0,1,2,3,4]`，构建器合成 `[5/5]`。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 候选：12项；最终状态：正式排期{STATUS_COUNT["正式排期"]}、降级探索{STATUS_COUNT["降级探索"]}、门禁驳回{STATUS_COUNT["门禁驳回"]}。
- 门禁：60项判定，通过{GATE_PASS_TOTAL}、未通过{GATE_FAIL_TOTAL}；驳回为E04/E09/E10。
- 样本量：达标{SAMPLE_STATUS_COUNT["达标"]}、不足{SAMPLE_STATUS_COUNT["不足"]}；E06/E11成熟期均为35天。
- ICE同分：E07与E03均为288且Confidence均为6；E07两臂总样本16,886小于E03的25,732，E07排前。
- 两臂样本合计{TOTAL_SAMPLE_ALL:,}；正式{SAMPLE_BY_STATUS["正式排期"]:,}、降级{SAMPLE_BY_STATUS["降级探索"]:,}、驳回{SAMPLE_BY_STATUS["门禁驳回"]:,}。
- 成本合计{TOTAL_COST}人天；正式{COST_BY_STATUS["正式排期"]}、降级{COST_BY_STATUS["降级探索"]}、驳回{COST_BY_STATUS["门禁驳回"]}。
- 排期：{schedule_text}；最大并行{MAX_ACTIVE}，mutex冲突{mutex_conflict_days}天，冻结窗违规{blackout_violation_days}天。
- 交付物：{len(sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached_count}个，回读零误差；公式语义独立复算最大误差{semantic_error}。

## 产物清单

- `attachments/`（5）：附件01_实验治理规则与排期口径.xlsx、附件02_季度候选实验池.xlsx、附件03_流量基线与样本量参数.xlsx、附件04_门禁证据与互斥台账.xlsx、附件05_实施成本与容量日历.xlsx
- `deliverables/`（1）：季度实验backlog优先级排序报告.xlsx（{len(sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
    open(os.path.join(PKG, "TASK.md"), "w", encoding="utf-8").write(task_md)

    doc_md = f'''---
title: 定义业务实验假设 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 定义业务实验假设

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 业务实验与因果评估工作流 |
| 三级Skill | 定义业务实验假设 |
| 场景 | 增长团队季度实验backlog优先级排序：ICE评分+实验门禁合规+假设书排期输出 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：实验假设结构化生成、ICE优先级评分、MDE与样本量估算、实验门禁合规判定、实验假设书与排期输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 计划冻结日：2026-03-20；执行季度：2026-04-01~2026-06-30；首个排期周一：2026-04-06。
- 候选池：12项增长实验，覆盖详情页、优惠券、推送、会员日、搜索、结算、购物车、直播、包裹卡、裂变、订阅补货和新客画像。
- 判定顺序：实验假设结构化→ICE排序→MDE样本量→五项门禁→正式/降级/驳回→季度排期。
- 排期约束：最多3个正式验证并行；同mutex组不得重叠；2026-06-15~2026-06-21大促冻结窗不得命中。
- 边界判例：E07/E03 ICE同分；E04/E09/E10门禁不合规驳回；E06/E11样本量不足降级。

## 与同波题目的实质区隔

本题是多实验backlog排期优先级题。T1是单实验深度假设设计，重点是单一研究的因果估计量、H1/H0可证伪性、指标分层、MDE、样本量和成熟期。本题不以单一实验为中心，而是比较12个候选的组合价值、统计可行性、合规状态和季度资源排期。实验结转统计分析题则发生在实验结束后，使用SRM、z/t检验和护栏判定上线；本题发生在实验开始前，不计算实验效应显著性。

## 关键数字（stats.json实算）

- 状态：正式排期{STATUS_COUNT["正式排期"]}、降级探索{STATUS_COUNT["降级探索"]}、门禁驳回{STATUS_COUNT["门禁驳回"]}；闭合差{closure_diffs["status_count"]}。
- 状态ID：正式={ids_by_status["正式排期"]}；降级={ids_by_status["降级探索"]}；驳回={ids_by_status["门禁驳回"]}。
- ICE全序：{ranked_text}。
- 门禁：{GATE_EVAL_TOTAL}项判定，通过{GATE_PASS_TOTAL}、未通过{GATE_FAIL_TOTAL}；G1/G2/G3/G4/G5通过数为{GATE_LEVEL_PASS["G1"]}/{GATE_LEVEL_PASS["G2"]}/{GATE_LEVEL_PASS["G3"]}/{GATE_LEVEL_PASS["G4"]}/{GATE_LEVEL_PASS["G5"]}。
- 样本量：达标{SAMPLE_STATUS_COUNT["达标"]}、不足{SAMPLE_STATUS_COUNT["不足"]}；总量{TOTAL_SAMPLE_ALL:,}=正式{SAMPLE_BY_STATUS["正式排期"]:,}+降级{SAMPLE_BY_STATUS["降级探索"]:,}+驳回{SAMPLE_BY_STATUS["门禁驳回"]:,}。
- E06：两臂样本{e06["total_sample"]:,}、原始{e06["raw_days"]:.6f}天、成熟{e06["mature_days"]}天；28天所需分流{sensitivity["E06"]["required_allocation_pct6"]}。
- E11：两臂样本{e11["total_sample"]:,}、原始{e11["raw_days"]:.6f}天、成熟{e11["mature_days"]}天；28天所需分流{sensitivity["E11"]["required_allocation_pct6"]}。
- 成本：{TOTAL_COST}人天=正式{COST_BY_STATUS["正式排期"]}+降级{COST_BY_STATUS["降级探索"]}+驳回{COST_BY_STATUS["门禁驳回"]}。
- 排期：{schedule_text}；最大并行{MAX_ACTIVE}，FUNNEL/CRM冲突{mutex_conflict_days}天，冻结窗违规{blackout_violation_days}天。
- 公式：{formula_count}个；OOXML缓存：{cached_count}个；缓存回读误差0；公式语义独立复算最大误差{semantic_error}。

## 产物清单

- attachments/：附件01_实验治理规则与排期口径.xlsx、附件02_季度候选实验池.xlsx、附件03_流量基线与样本量参数.xlsx、附件04_门禁证据与互斥台账.xlsx、附件05_实施成本与容量日历.xlsx
- deliverables/：季度实验backlog优先级排序报告.xlsx（{len(sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
    doc_dir = os.path.join(ROOT, "docs", "tasks")
    os.makedirs(doc_dir, exist_ok=True)
    doc_path = os.path.join(doc_dir, f"{TID}.md")
    open(doc_path, "w", encoding="utf-8").write(doc_md)

    banned = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']

    def scan_forbidden():
        hits, paths = [], []
        for base, dirs, files in os.walk(PKG):
            dirs[:] = [d for d in dirs if d != "__pycache__"]
            for fn in files:
                paths.append(os.path.join(base, fn))
        if os.path.exists(doc_path):
            paths.append(doc_path)
        for p in dict.fromkeys(paths):
            if p.endswith(".xlsx"):
                with zipfile.ZipFile(p) as z:
                    text = "\n".join(z.read(n).decode("utf-8", "ignore") for n in z.namelist() if n.endswith(".xml"))
            else:
                text = open(p, encoding="utf-8", errors="ignore").read()
            for word in banned:
                if word in text:
                    hits.append((os.path.relpath(p, PKG), word))
        return hits

    brand_hits = scan_forbidden()
    assert not brand_hits, brand_hits

    candidate_stats = {}
    for c in CANDIDATES:
        candidate_stats[c["id"]] = dict(
            name=c["name"], surface=c["surface"], mutex=c["mutex"], metric=c["metric"],
            baseline_rate=c["baseline_rate"], target_rate=c["target_rate"], absolute_delta=c["absolute_delta"],
            mde_rel=c["mde_rel"], daily_users=c["daily_users"], traffic_alloc=c["traffic_alloc"],
            effective_daily=c["effective_daily"], n_float=c["n_float"], n_per_arm=c["n_per_arm"],
            total_sample=c["total_sample"], raw_days=c["raw_days"], mature_days=c["mature_days"],
            sample_status=c["sample_status"], required_alloc_for_28d=c["required_alloc_for_28d"],
            impact=c["impact"], confidence=c["confidence"], ease=c["ease"], ice=c["ice"], ice_rank=c["ice_rank"], tie_key=c["tie_key"],
            gate_pass_count=c["gate_pass_count"], gate_fail_count=c["gate_fail_count"], failed_gates=c["failed_gates"],
            final_status=c["final_status"], cost_days=c["cost_days"],
        )
        if c["final_status"] == "正式排期":
            candidate_stats[c["id"]].update(schedule_start=c["schedule_start"].isoformat(), schedule_end=c["schedule_end"].isoformat(), readout_end=c["readout_end"].isoformat())

    stats = {
        "tid": TID, "generated_date": today, "scenario": "2026Q2增长团队多实验backlog优先级排序",
        "planning_freeze": PLAN_FREEZE.isoformat(), "baseline_window": f"{DATA_START.isoformat()}~{DATA_END.isoformat()}",
        "quarter": f"{QUARTER_START.isoformat()}~{QUARTER_END.isoformat()}", "exec_start": EXEC_START.isoformat(),
        "blackout_window": f"{BLACKOUT_START.isoformat()}~{BLACKOUT_END.isoformat()}",
        "alpha": ALPHA, "power": POWER, "z_alpha": Z_ALPHA, "z_power": Z_POWER,
        "min_days": MIN_DAYS, "max_days": MAX_DAYS, "week_round": WEEK_ROUND, "max_concurrent": MAX_CONCURRENT,
        "candidate_total": len(CANDIDATES), "status_counts": {s: STATUS_COUNT[s] for s in STATUS_ORDER}, "status_ids": {s: ids_by_status[s].split("、") for s in STATUS_ORDER},
        "gate_evaluation_total": GATE_EVAL_TOTAL, "gate_pass_total": GATE_PASS_TOTAL, "gate_fail_total": GATE_FAIL_TOTAL,
        "gate_level_pass": GATE_LEVEL_PASS, "gate_level_fail": GATE_LEVEL_FAIL,
        "sample_status_counts": dict(SAMPLE_STATUS_COUNT), "total_sample_all": TOTAL_SAMPLE_ALL, "sample_by_status": SAMPLE_BY_STATUS,
        "total_cost_days": TOTAL_COST, "cost_by_status": COST_BY_STATUS,
        "ranked_ids": [c["id"] for c in RANKED], "formal_order": [c["id"] for c in FORMAL_ORDER],
        "tie_cases": {
            "E07_vs_E03": {"ice": 288, "confidence": 6, "winner": "E07", "winner_total_sample": e07["total_sample"], "loser_total_sample": e03["total_sample"]},
            "E05_vs_E06": {"ice": 294, "winner": "E05", "reason": "Confidence 7>6"},
            "E04_vs_E08": {"ice": 225, "winner_by_score": "E04", "note": "E04门禁驳回，不进入排期池"},
        },
        "sensitivity": sensitivity,
        "schedule": [{k: (v.isoformat() if isinstance(v, date) else v) for k, v in x.items()} for x in SCHEDULE],
        "max_active_experiments": MAX_ACTIVE, "mutex_conflict_days": mutex_conflict_days, "blackout_violation_days": blackout_violation_days,
        "candidates": candidate_stats,
        "closure_differences": closure_diffs,
        "formula_count": formula_count, "formula_cached_count": cached_count, "formula_readback_errors": 0,
        "formula_semantics_max_error": semantic_error, "formula_semantics_errors": 0,
        "deliverable_sheet_count": len(sheetnames), "deliverable_sheets": sheetnames,
        "percentage_precision": 6, "brand_scan_hits": brand_hits,
    }
    json.dump(stats, open(os.path.join(HERE, "stats.json"), "w", encoding="utf-8"), ensure_ascii=False, indent=2)
    print(json.dumps({
        "formulas": formula_count, "cached": cached_count, "readback_errors": 0,
        "formula_semantics_errors": 0, "stats": "tmp/stats.json", "status_counts": stats["status_counts"],
        "gate_pass_total": GATE_PASS_TOTAL, "total_sample_all": TOTAL_SAMPLE_ALL,
        "formal_sample_total": SAMPLE_BY_STATUS["正式排期"], "total_cost_days": TOTAL_COST,
    }, ensure_ascii=False))


def main():
    build_attachments()
    path, formula_count, cached_count, semantic_error, sheetnames = build_deliverable()
    write_outputs(path, formula_count, cached_count, semantic_error, sheetnames)


if __name__ == "__main__":
    main()
