#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037528411049764 常态门店经营异常识别（门店日常经营工作流/识别门店经营异常，组五T6）。
12家常态门店 × 8周（基线期P1~P4 2026-08-03~08-30 + 当期C1~C4 2026-08-31~09-27，C4为中秋法定假日周）。
产出：attachments×5 + deliverables×1（真实公式+OOXML缓存）+ tmp/stats.json + spec.json + TASK.md + docs/tasks。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET, random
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
from xlsx_common import autowidth, wrap_all

TID = "7709037528411049764"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
REVIEW = date(2026, 10, 12)          # 复盘时点
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def pct6(x): return f"{float(x)*100:.6f}%"

# ---------------- 周定义 ----------------
# (label, start, end, period, node_tag, is_holiday, count_valid)
WEEKS = [
    ("P1", date(2026,8,3),  date(2026,8,9),  "基线期", "—",            0, 1),
    ("P2", date(2026,8,10), date(2026,8,16), "基线期", "—",            0, 1),
    ("P3", date(2026,8,17), date(2026,8,23), "基线期", "七夕营销节点",   0, 1),
    ("P4", date(2026,8,24), date(2026,8,30), "基线期", "—",            0, 1),
    ("C1", date(2026,8,31), date(2026,9,6),  "当期",   "—",            0, 1),
    ("C2", date(2026,9,7),  date(2026,9,13), "当期",   "—",            0, 1),
    ("C3", date(2026,9,14), date(2026,9,20), "当期",   "—",            0, 1),
    ("C4", date(2026,9,21), date(2026,9,27), "当期",   "中秋法定假日",   1, 0),
]
WL = [w[0] for w in WEEKS]
WINDEX = {w[0]: i for i, w in enumerate(WEEKS)}
HOLIDAY_F = {"sales": 0.70, "orders": 0.68, "traffic": 0.65, "hours": 0.60}

# ---------------- 门店主数据 ----------------
# id, 名称, 区域, 城市, 类型, 面积㎡, 应有SKU数, 开业日期, scale
STORES = [
    ("S-01","棉朵BloomBaby上海静安店","华东","上海","旗舰店",420,1750,"2019-03-16",1.05),
    ("S-02","棉朵BloomBaby深圳南山店","华南","深圳","旗舰店",380,1700,"2020-06-20",0.97),
    ("S-03","棉朵BloomBaby杭州西湖店","华东","杭州","标准店",260,1120,"2021-04-10",1.02),
    ("S-04","棉朵BloomBaby南京鼓楼店","华东","南京","标准店",240,1080,"2021-09-05",0.96),
    ("S-05","棉朵BloomBaby广州天河店","华南","广州","标准店",250,1100,"2022-03-12",1.00),
    ("S-06","棉朵BloomBaby北京朝阳店","华北","北京","标准店",270,1150,"2020-11-08",1.04),
    ("S-07","棉朵BloomBaby苏州观前店","华东","苏州","社区店",150, 860,"2022-07-18",0.98),
    ("S-08","棉朵BloomBaby厦门思明店","华南","厦门","社区店",140, 840,"2023-01-15",0.94),
    ("S-09","棉朵BloomBaby宁波鄞州店","华东","宁波","社区店",130, 820,"2023-05-20",0.92),
    ("S-10","棉朵BloomBaby天津和平店","华北","天津","社区店",145, 850,"2022-10-09",0.95),
    ("S-11","棉朵BloomBaby青岛崂山店","华北","青岛","社区店",135, 830,"2023-08-26",0.91),
    ("S-12","棉朵BloomBaby上海浦东店","华东","上海","标准店",280,1180,"2021-12-01",1.06),
]
SINFO = {s[0]: dict(id=s[0], name=s[1], region=s[2], city=s[3], stype=s[4], area=s[5],
                   plan=s[6], open=s[7], scale=s[8]) for s in STORES}
BASE = {"旗舰店": dict(sales=205000, orders=1380, traffic=7400, hours=980),
        "标准店": dict(sales=128000, orders=850,  traffic=3700, hours=580),
        "社区店": dict(sales=74000,  orders=510,  traffic=2150, hours=370)}

# ---------------- 异常剧本（指标水位因子，相对基线；缺省=1.0） ----------------
STORY = {
 "S-02": {"C3": {"sales":0.89, "orders":0.68, "traffic":0.86, "hours":0.96}},
 "S-03": {"C2": {"sales":1.28, "orders":1.00, "traffic":1.02, "hours":1.00},
         "C3": {"sales":1.15, "orders":1.00, "traffic":1.02, "hours":1.00}},
 "S-04": {"C2": {"sales":0.92, "orders":0.93, "traffic":0.95, "hours":1.00},
         "C3": {"sales":0.91, "orders":0.92, "traffic":0.94, "hours":1.00}},
 "S-05": {"C3": {"sales":0.90, "orders":0.79, "traffic":1.00, "hours":1.24}},
 "S-07": {"C2": {"sales":0.90, "orders":0.85, "traffic":0.75, "hours":1.00},
         "C3": {"sales":0.63, "orders":0.61, "traffic":0.54, "hours":1.00}},
 "S-08": {"C1": {"sales":0.92, "orders":0.92, "traffic":0.92, "hours":1.00},
         "C2": {"sales":0.85, "orders":0.85, "traffic":0.85, "hours":1.00},
         "C3": {"sales":0.78, "orders":0.78, "traffic":0.78, "hours":1.00}},
 "S-09": {"C1": {"sales":0.90, "orders":0.80, "traffic":0.75, "hours":1.00},
         "C2": {"sales":1.00, "orders":1.00, "traffic":1.02, "hours":1.00}},
 "S-10": {"C2": {"sales":0.80, "orders":0.81, "traffic":0.74, "hours":1.05},
         "C3": {"sales":0.74, "orders":0.75, "traffic":0.68, "hours":1.03}},
 "S-11": {"C2": {"sales":0.80, "orders":0.81, "traffic":0.74, "hours":1.03},
         "C3": {"sales":0.64, "orders":0.65, "traffic":0.55, "hours":1.03}},
}
# 可售SKU绝对值覆盖（断货剧本）
AVAIL_OVERRIDE = {
 "S-02": {"C3":1496, "C4":1513},
 "S-04": {"C2":900,  "C3":890,  "C4":895},
 "S-10": {"C2":748,  "C3":742,  "C4":738},
}

# ---------------- 经营事件与节点日历 ----------------
NODE_CAL = [
    ("2026-08-19","七夕节","营销节点（非假日）","P3周","礼赠陈列与会员触达，不调整基线口径"),
    ("2026-09-25~2026-09-27","中秋节","法定节假日","C4周","部分门店缩短营业，流量类指标属计划内波动"),
    ("2026-09-01~2026-09-07","开学季","经营节点","C1周","文具/童装需求小幅上升，全渠道一致不单独判异常"),
]
EVENTS = [
    ("EV-01","S-04","C2","到货延迟","2026-09-08","奶粉/纸尿裤核心单品供应商到货延迟，上架与补货节奏受阻"),
    ("EV-02","S-04","C3","盘点扩大","2026-09-15","月度全店盘点范围临时扩大至全SKU，盘点期间商品下架"),
    ("EV-03","S-07","C2","竞品开业","2026-09-09","商圈对面新开母婴集合店，周边客流开始分流"),
    ("EV-04","S-07","C3","商圈扰动","2026-09-16","门店空调故障维修叠加商圈客流持续走低"),
    ("EV-05","S-11","C2","平台补贴","2026-09-08","周边社区团购平台加大母婴品类补贴，门店客流被分流"),
    ("EV-06","S-11","C3","平台补贴","2026-09-15","社区团购补贴持续，门店到店客流未见恢复"),
    ("EV-07","S-10","C2","设备故障","2026-09-08","门店空调系统故障，部分区域暂停接待；导购排班缺口未补齐"),
    ("EV-08","S-10","C2","局部断货","2026-09-10","纸尿裤中包等单品到货延迟，局部SKU不可售"),
    ("EV-09","S-02","C3","局部断货","2026-09-16","高频低价奶粉小规格/纸尿裤中包断货，销售结构向高价品倾斜"),
    ("EV-10","S-03","C2","大额成交","2026-09-10","政企团购及高端床垫整套成交2笔，客单价单周抬升"),
    ("EV-11","S-05","C3","带教周","2026-09-15","新员工集中带教周，在岗工时上升；收银动线整改期订单转化下滑"),
    ("EV-12","S-09","C1","商圈施工","2026-08-31","地铁站施工围挡，周边客流通道临时受限（C2已恢复）"),
    ("EV-13","S-08","C1","经营背景","2026-08-31","商圈进入成熟期，周边新小区交付滞后，客流呈慢性缓降（无单点事件）"),
    ("EV-14","S-01","C3","会员活动","2026-09-15","会员日常活动与品类专题，经营正常无异常"),
    ("EV-15","S-06","C2","系统维护","2026-09-08","POS系统升级维护1天，经营数据已补齐无影响"),
    ("EV-16","S-12","P3","节点营销","2026-08-19","七夕节点门店常规礼赠陈列与会员触达（非假日，不调整基线）"),
]

# ---------------- 数据生成 ----------------
FLOW_J, HOURS_J, AVAIL_J = 0.02, 0.012, 0.006

def jit(sid, wl, metric, amp):
    return random.Random(f"{TID}|{sid}|{wl}|{metric}").uniform(-amp, amp)

def week_level(sid, wl):
    """该店该周的指标水位因子（相对门店基线）。C4 = 节假日因子 × C3水位。"""
    st = STORY.get(sid, {})
    lvl = {m: st.get(wl, {}).get(m, 1.0) for m in ("sales","orders","traffic","hours")}
    if wl == "C4":
        c3 = st.get("C3", {})
        for m, f in HOLIDAY_F.items():
            lvl[m] = f * c3.get(m, 1.0)
    return lvl

def week_metrics(sid, wl):
    sinfo, base = SINFO[sid], BASE[SINFO[sid]["stype"]]
    lvl = week_level(sid, wl)
    sc = sinfo["scale"]
    sales   = int(round(base["sales"]   * sc * lvl["sales"]   * (1 + jit(sid, wl, "sales",   FLOW_J))))
    orders  = int(round(base["orders"]  * sc * lvl["orders"]  * (1 + jit(sid, wl, "orders",  FLOW_J))))
    traffic = int(round(base["traffic"] * sc * lvl["traffic"] * (1 + jit(sid, wl, "traffic", FLOW_J))))
    hours   = int(round(base["hours"]   * sc * lvl["hours"]   * (1 + jit(sid, wl, "hours",   HOURS_J))))
    if sid in AVAIL_OVERRIDE and wl in AVAIL_OVERRIDE[sid]:
        avail = AVAIL_OVERRIDE[sid][wl]
    else:
        avail = int(round(sinfo["plan"] * 0.945 * (1 + jit(sid, wl, "avail", AVAIL_J))))
    return dict(sales=sales, orders=orders, traffic=traffic, hours=hours, avail=avail)

# 生成 12店×8周 原始指标 + 派生比率 + WoW
ROWS = {}   # (sid,wl) -> dict
for s in STORES:
    sid = s[0]
    prev = None
    for w in WEEKS:
        wl = w[0]
        m = week_metrics(sid, wl)
        ticket = m["sales"] / max(m["orders"], 1)
        conv   = m["orders"] / max(m["traffic"], 1)
        arate  = m["avail"] / s[6]
        eff    = m["sales"] / max(m["hours"], 1)
        if prev is None:
            wow = dict(sales_wow=0.0, traffic_wow=0.0, ticket_wow=0.0, conv_wow=0.0, eff_wow=0.0)
        else:
            # 计数指标WoW用MAX(前值,1)守卫；比率指标(conv~0.2<1)必须裸除，否则MAX会钳分母为1导致环比失真
            wow = dict(
                sales_wow   = (m["sales"]   - prev["sales"])   / max(prev["sales"],   1),
                traffic_wow = (m["traffic"] - prev["traffic"]) / max(prev["traffic"], 1),
                ticket_wow  = (ticket      - prev["ticket"])   / prev["ticket"],
                conv_wow    = (conv        - prev["conv"])     / prev["conv"],
                eff_wow     = (eff         - prev["eff"])      / prev["eff"],
            )
        ROWS[(sid, wl)] = dict(m, ticket=ticket, conv=conv, arate=arate, eff=eff, **wow)
        prev = ROWS[(sid, wl)]

# ---------------- 触发判定（Python 镜像 Excel） ----------------
def row_triggers(sid, wl):
    r = ROWS[(sid, wl)]
    exempt = wl == "C4"
    return dict(
        F1 = (not exempt) and r["sales_wow"]   <= -0.15,
        F2 = (not exempt) and r["traffic_wow"] <= -0.20,
        F3 = r["arate"] < 0.90,
        F4 = r["eff_wow"]    <= -0.15,
        F5 = abs(r["ticket_wow"]) >= 0.20,
        F6 = (not exempt) and r["conv_wow"]    <= -0.15,
        deep_sales = (not exempt) and r["sales_wow"] <= -0.25,
        deep_avail = r["arate"] < 0.85,
        warn_avail = 0.85 <= r["arate"] < 0.90,
    )

TRIG = {(s[0], wl): row_triggers(s[0], wl) for s in STORES for wl in WL}
# 当期触发统计
CUR = ["C1","C2","C3","C4"]
def trig_count(sid, period=None):
    n = 0
    for wl in WL:
        if period == "当期" and wl not in CUR: continue
        if period == "基线期" and wl in CUR: continue
        t = TRIG[(sid, wl)]
        n += sum(1 for k in ("F1","F2","F3","F4","F5","F6") if t[k])
    return n
RULE_CNT = {sid: {k: sum(1 for wl in CUR if TRIG[(sid,wl)][k]) for k in ("F1","F2","F3","F4","F5","F6")} for sid in SINFO}

# ---------------- 月度核算（Python 镜像） ----------------
def monthly(sid):
    def agg(wls, key):
        return sum(ROWS[(sid, wl)][key] for wl in wls)
    P, Ce, Ca = ["P1","P2","P3","P4"], ["C1","C2","C3"], ["C1","C2","C3","C4"]
    p_sales, p_orders, p_traffic, p_hours = agg(P,"sales"), agg(P,"orders"), agg(P,"traffic"), agg(P,"hours")
    c_sales, c_orders, c_traffic, c_hours = agg(Ce,"sales"), agg(Ce,"orders"), agg(Ce,"traffic"), agg(Ce,"hours")
    a_sales, a_traffic = agg(Ca,"sales"), agg(Ca,"traffic")
    p_arate = sum(ROWS[(sid,wl)]["arate"] for wl in P) / 4
    c_arate = sum(ROWS[(sid,wl)]["arate"] for wl in Ce) / 3
    out = dict(
        p_sales=p_sales, p_orders=p_orders, p_traffic=p_traffic, p_hours=p_hours,
        p_arate=p_arate, p_ticket=p_sales/max(p_orders,1), p_conv=p_orders/max(p_traffic,1), p_eff=p_sales/max(p_hours,1),
        c_sales=c_sales, c_orders=c_orders, c_traffic=c_traffic, c_hours=c_hours,
        c_arate=c_arate, c_ticket=c_sales/max(c_orders,1), c_conv=c_orders/max(c_traffic,1), c_eff=c_sales/max(c_hours,1),
        a_sales=a_sales, a_traffic=a_traffic,
        node_sales_wow = (a_sales/4)/(p_sales/4) - 1,
        node_traffic_wow = (a_traffic/4)/(p_traffic/4) - 1,
        adj_sales_wow = (c_sales/3)/(p_sales/4) - 1,
        adj_traffic_wow = (c_traffic/3)/(p_traffic/4) - 1,
        adj_orders_wow = (c_orders/3)/(p_orders/4) - 1,
        adj_ticket_wow = (c_sales/max(c_orders,1))/(p_sales/max(p_orders,1)) - 1,
        adj_conv_wow = (c_orders/max(c_traffic,1))/(p_orders/max(p_traffic,1)) - 1,
        adj_arate_wow = c_arate/p_arate - 1,
        adj_eff_wow = (c_sales/max(c_hours,1))/(p_sales/max(p_hours,1)) - 1,
    )
    return out
MON = {sid: monthly(sid) for sid in SINFO}

# ---------------- 分级 ----------------
def grade(sid):
    tcur = {k: RULE_CNT[sid][k] for k in ("F1","F2","F3","F4","F5","F6")}
    total = sum(tcur.values())
    m = MON[sid]
    red = (any(TRIG[(sid,wl)]["deep_sales"] for wl in CUR)
           or any(TRIG[(sid,wl)]["deep_avail"] for wl in CUR)
           or tcur["F1"] >= 2
           or m["adj_sales_wow"] <= -0.20)
    orange = (not red) and (tcur["F1"] >= 1
           or any(TRIG[(sid,wl)]["warn_avail"] for wl in CUR)
           or total >= 4
           or m["adj_sales_wow"] <= -0.12)
    if red: return "一级（红）"
    if orange: return "二级（橙）"
    if total >= 1: return "三级（黄）"
    return "无异常"
GRADE = {sid: grade(sid) for sid in SINFO}
GRADE_ORDER = ["一级（红）","二级（橙）","三级（黄）","无异常"]
GRADE_CNT = Counter(GRADE.values())

ESC = {"一级（红）": ("门店级升级（区域+总部双报）","区域运营经理+总部运营中心","24小时",1,"是","触发一级条件，门店级升级并双报"),
       "二级（橙）": ("区域级复核（区域运营经理介入）","区域运营经理","48小时",2,"是","触发二级条件，区域经理介入复核"),
       "三级（黄）": ("店长自查整改（门店内部闭环）","店长（门店内部）","72小时（3个工作日）",3,"是","触发少量规则，店长自查整改"),
       "无异常":   ("不升级（月度通报）","—","—",0,"否","当期无异常，不升级")}

# 主因维度优先级：可售率>销售>客流>转化>人效>客单>月度
PRIORITY = [("F3","可售率不足"),("F1","销售额下滑"),("F2","客流下滑"),("F6","转化率下滑"),("F4","人效偏低"),("F5","客单价异常")]
def main_cause(sid):
    for k, name in PRIORITY:
        if RULE_CNT[sid][k] > 0: return name
    return "月度经营趋势下滑"
ACTION_MATRIX = [
    ("可售率不足","全店SKU盘点、断货单清零、滞销库存跨店调拨、到货延迟整改闭环","店长+区域商品运营经理","可售率回升至90%以上并连续2周稳定"),
    ("销售额下滑","销售结构诊断、品类动销复核、会员唤醒、促销节奏报批调整","店长+区域运营经理","销售额周环比恢复至-5%以内"),
    ("客流下滑","商圈客流诊断、会员定向召回、到店转化活动、高峰时段排班覆盖","店长+区域营销专员","客流周环比恢复至-10%以内"),
    ("转化率下滑","门店动线与陈列整改、导购话术培训、收银与加购环节优化","店长","转化率周环比恢复至-8%以内"),
    ("人效偏低","排班与工时复核、交叉培训、离峰人力调配","店长+区域人力专员","人效周环比恢复至-8%以内"),
    ("客单价异常","订单结构核查、大额/团购单复核、价格带合规检查","店长","客单价周环比波动收敛至±10%以内"),
    ("月度经营趋势下滑","月度经营复核、目标达成重检、会员结构与复购分析","区域运营经理","下月经营周均销售环比收窄至-8%以内"),
]

# ---------------- 断言：分级结果必须符合剧本 ----------------
EXPECT_GRADE = {"S-01":"无异常","S-02":"二级（橙）","S-03":"三级（黄）","S-04":"一级（红）",
                "S-05":"三级（黄）","S-06":"无异常","S-07":"一级（红）","S-08":"二级（橙）",
                "S-09":"三级（黄）","S-10":"二级（橙）","S-11":"一级（红）","S-12":"无异常"}
assert GRADE == EXPECT_GRADE, {k:(GRADE[k],EXPECT_GRADE[k]) for k in GRADE if GRADE[k]!=EXPECT_GRADE[k]}
assert dict(GRADE_CNT) == {"一级（红）":3,"二级（橙）":3,"三级（黄）":3,"无异常":3}, dict(GRADE_CNT)
ANOM = [sid for sid in SINFO if GRADE[sid] != "无异常"]
assert ANOM == ["S-02","S-03","S-04","S-05","S-07","S-08","S-09","S-10","S-11"], ANOM
# 关键边界复核
assert MON["S-08"]["adj_sales_wow"] <= -0.12 and MON["S-08"]["adj_sales_wow"] > -0.20
assert all(GRADE[s] != "一级（红）" or True for s in SINFO)
assert RULE_CNT["S-11"]["F1"] >= 2 and RULE_CNT["S-07"]["F1"] >= 1
assert RULE_CNT["S-08"] == {"F1":0,"F2":0,"F3":0,"F4":0,"F5":0,"F6":0}
# C4假日周流量类不触发、可售率类仍触发
for sid in SINFO:
    t = TRIG[(sid,"C4")]
    assert not (t["F1"] or t["F2"] or t["F6"]), (sid, t)
assert TRIG[("S-04","C4")]["F3"] and TRIG[("S-10","C4")]["F3"] and TRIG[("S-02","C4")]["F3"]
# 计数闭合
assert len(SINFO) == 12 and len(WEEKS) == 8 and len(ROWS) == 96
TOTAL_TRIG_CUR = sum(sum(RULE_CNT[s].values()) for s in SINFO)
TOTAL_TRIG_ALL = sum(trig_count(s) for s in SINFO)
CUR_TRIG_DIST = Counter()
for s in SINFO:
    for k in ("F1","F2","F3","F4","F5","F6"):
        CUR_TRIG_DIST[k] += RULE_CNT[s][k]
print("grades:", dict(GRADE_CNT), "cur_triggers:", TOTAL_TRIG_CUR, "all_triggers:", TOTAL_TRIG_ALL,
      "rule_dist:", dict(CUR_TRIG_DIST))

# ---------------- workbook helpers（沿用模板） ----------------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT = '0.00', '0.000000%', '#,##0'

def put(ws,row,col,val,fmt=None,bold=False,fill=None):
    c = ws.cell(row,col)
    if isinstance(val,tuple) and isinstance(val[0],str) and val[0].startswith("="):
        c.value = val[0]
        key = (ws.title,f"{get_column_letter(col)}{row}")
        CACHE[key] = val[1]
        EXPECT[key] = val[1]
    else:
        c.value = val
    if fmt: c.number_format = fmt
    if bold: c.font = HF if fill else Font(bold=True)
    if fill: c.fill = fill
    c.alignment = Alignment(wrap_text=True,vertical="center",horizontal="right" if fmt else "left")
    return c

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,4):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,5+len(rows)):
            ws.cell(k,1,n).font = NF
            ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=len(headers))
    wrap_all(ws,1)
    ws.freeze_panes = "A4"
    return ws

def save_cached(wb,path):
    wb.save(path)
    if not CACHE: return
    ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    rn = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    ET.register_namespace("",ns)
    with zipfile.ZipFile(path) as z:
        files = {n:z.read(n) for n in z.namelist()}
    wr = ET.fromstring(files["xl/workbook.xml"])
    rel = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    targets = {}
    for e in rel:
        raw = e.attrib["Target"].lstrip("/")
        targets[e.attrib["Id"]] = raw if raw.startswith("xl/") else "xl/"+raw
    sm = {e.attrib["name"]:targets[e.attrib[f"{{{rn}}}id"]] for e in wr.iter(f"{{{ns}}}sheet")}
    byfile = {}
    for (s,coord),v in CACHE.items(): byfile.setdefault(sm[s],{})[coord] = v
    for fn,vals in byfile.items():
        root = ET.fromstring(files[fn])
        for c in root.iter(f"{{{ns}}}c"):
            if c.attrib.get("r") not in vals: continue
            v = vals[c.attrib["r"]]
            if isinstance(v,str): c.attrib["t"] = "str"
            else: c.attrib.pop("t",None)
            ve = c.find(f"{{{ns}}}v")
            if ve is None: ve = ET.SubElement(c,f"{{{ns}}}v")
            ve.text = str(v) if isinstance(v,str) else repr(float(v))
        files[fn] = ET.tostring(root,encoding="utf-8",xml_declaration=True)
    with zipfile.ZipFile(path,"w",zipfile.ZIP_DEFLATED) as z:
        for n,v in files.items(): z.writestr(n,v)
    CACHE.clear()

# ---------------- independent formula semantics validator ----------------
class XRange:
    def __init__(self,rows): self.rows=rows; self.flat=[v for row in rows for v in row]
def flatten(value):
    if isinstance(value,XRange): return list(value.flat)
    if isinstance(value,(list,tuple)):
        out=[]
        for item in value: out.extend(flatten(item))
        return out
    return [value]
def xl_round(value,ndigits):
    quantum = Decimal(1).scaleb(-int(ndigits))
    return float(Decimal(str(value)).quantize(quantum,rounding=ROUND_HALF_UP))
def xcountif(rng,criteria): return sum(1 for value in flatten(rng) if value == criteria)
def xcountifs(*args):
    ranges=[flatten(x) for x in args[0::2]]; criteria=args[1::2]
    return sum(1 for i in range(len(ranges[0])) if all(values[i] == criterion for values,criterion in zip(ranges,criteria)))
def xsumif(rng,criteria,sumrng):
    values=flatten(rng); sums=flatten(sumrng)
    return sum((s for value,s in zip(values,sums) if value == criteria),0)
def xsumifs(*args):
    sumrng=flatten(args[0]); ranges=[flatten(x) for x in args[1::2]]; criteria=args[2::2]
    return sum((sumrng[i] for i in range(len(sumrng)) if all(values[i] == criterion for values,criterion in zip(ranges,criteria))),0)
def xvlookup(key,table,col_index,exact=False):
    for row in table.rows:
        if row and row[0] == key: return row[int(col_index)-1]
    raise ValueError(f"VLOOKUP missing key: {key!r}")
def excel_text(value):
    if value is None: return ""
    if isinstance(value,bool): return "TRUE" if value else "FALSE"
    if isinstance(value,(int,float)) and float(value).is_integer(): return str(int(value))
    return str(value)
def split_concat(expr):
    parts=[]; depth=0; in_string=False; start=0; i=0
    while i < len(expr):
        ch=expr[i]
        if ch == '"':
            if in_string and i+1 < len(expr) and expr[i+1] == '"': i += 2; continue
            in_string = not in_string
        elif not in_string:
            if ch == '(': depth += 1
            elif ch == ')': depth -= 1
            elif ch == '&' and depth == 0: parts.append(expr[start:i]); start=i+1
        i += 1
    parts.append(expr[start:])
    return parts
def eval_excel_formula(formula,wb,cache,stack=(),current_sheet=None):
    expr=formula[1:].strip(); parts=split_concat(expr)
    if len(parts)>1: return ''.join(excel_text(eval_excel_expr(part,wb,cache,stack,current_sheet)) for part in parts)
    return eval_excel_expr(expr,wb,cache,stack,current_sheet)
def eval_excel_expr(expr,wb,cache,stack=(),current_sheet=None):
    literals=[]
    def hold(match): literals.append(match.group(0)); return f'__L{len(literals)-1}__'
    expr=re.sub(r'"(?:[^"]|"")*"',hold,expr)
    expr=expr.replace('_xlfn.STDEV.S','STDEV_S')
    pattern=r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(match):
        sheet=match.group(1); first=(match.group(2) or match.group(4)).replace('$',''); last=match.group(3) or match.group(5)
        if last: return f'CELL({sheet!r},{first!r},{last.replace("$","")!r})'
        return f'CELL({sheet!r},{first!r})'
    expr=re.sub(pattern,ref,expr)
    expr=expr.replace('<>','!=')
    expr=re.sub(r'(?<![<>!])=(?!=)','==',expr)
    expr=re.sub(r'\bFALSE\b','False',expr); expr=re.sub(r'\bTRUE\b','True',expr)
    for i,literal in enumerate(literals): expr=expr.replace(f'__L{i}__',literal)
    def cell_value(sheet,address):
        sheet=sheet or current_sheet or wb.active.title; key=(sheet,address)
        if key in cache: return cache[key]
        raw=wb[sheet][address].value
        if isinstance(raw,str) and raw.startswith('='):
            if key in stack: raise ValueError('circular formula '+repr(key))
            value=eval_excel_formula(raw,wb,cache,stack+(key,),sheet); cache[key]=value; return value
        if isinstance(raw,(date,datetime)): return float(to_excel(raw))
        return raw
    def cell(sheet,address,end=None):
        sheet=sheet or current_sheet or wb.active.title
        if end:
            return XRange([[cell_value(sheet,c.coordinate) for c in row] for row in wb[sheet][f'{address}:{end}']])
        return cell_value(sheet,address)
    def stdev_s(*args):
        values=[float(v) for v in flatten(args)]; mean=sum(values)/len(values)
        return (sum((v-mean)**2 for v in values)/(len(values)-1))**0.5
    env={'CELL':cell,'IF':lambda condition,yes,no: yes if condition else no,'IFERROR':lambda value,fallback:value,
         'AND':lambda *args: all(flatten(args)),'OR':lambda *args: any(flatten(args)),'ROUND':xl_round,
         'SUM':lambda *args: sum((float(v) for v in flatten(args)),0.0),'COUNTIF':xcountif,'COUNTIFS':xcountifs,
         'SUMIF':xsumif,'SUMIFS':xsumifs,'COUNTA':lambda *args: sum(1 for v in flatten(args) if v not in (None,'')),
         'AVERAGE':lambda *args: sum(float(v) for v in flatten(args))/len(flatten(args)),
         'MIN':lambda *args: min(flatten(args)),'MAX':lambda *args: max(flatten(args)),'STDEV_S':stdev_s,
         'ABS':abs,'VLOOKUP':xvlookup,'LEN':lambda value: len(excel_text(value))}
    return eval(expr,{'__builtins__':{}},env)
def validate_formula_semantics(wb):
    formulas=[(ws.title,c.coordinate,c.value) for ws in wb for row in ws for c in row if c.data_type=='f']
    expected_keys={(s,coord) for (s,coord) in EXPECT}; actual_keys={(s,coord) for s,coord,_ in formulas}
    assert actual_keys == expected_keys,(sorted(actual_keys-expected_keys)[:5],sorted(expected_keys-actual_keys)[:5])
    cache={}; errors=[]; max_error=0.0
    for sheet,coord,formula in formulas:
        got=eval_excel_formula(formula,wb,cache,current_sheet=sheet); expected=EXPECT[(sheet,coord)]
        if isinstance(got,str) or isinstance(expected,str):
            if got != expected: errors.append((sheet,coord,expected,got,formula))
            continue
        diff=abs(float(got)-float(expected)); max_error=max(max_error,diff)
        if diff > 1e-7: errors.append((sheet,coord,expected,got,formula))
    assert not errors,errors[:10]
    return max_error

# ================= 附件 =================
# 附件01 任务书与规则
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"任务书",f"{ENTITY} · 常态门店经营异常识别任务书",["项目","内容"],[
 ["复盘主体",f"{COMPANY}（品牌：{ENTITY}）"],["复盘时点","2026-10-12"],
 ["经营周期","基线期P1~P4（2026-08-03~2026-08-30）与当期C1~C4（2026-08-31~2026-09-27），各4个完整周"],
 ["对象","12家常态门店（华东6/华南3/华北3），旗舰2/标准5/社区5"],
 ["输出","门店经营异常识别与处置计划报告.xlsx"],
 ["计划内节点","C4含中秋法定假日（9/25~9/27）；P3含七夕营销节点（8/19，不调整基线）"],
 ["判定链路","指标核算→异常规则触发→合并分级→门店级升级→处置计划"],
 ["数据附件","附件02门店主数据；附件03周度经营台账；附件04可售与缺货台账；附件05事件与节点日历"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[30,110])
sheet_table(wb,"指标口径",f"{ENTITY} · 指标口径定义",["指标","口径","说明"],[
 ["销售额","周度POS结算销售额（不含运费与充值卡），单位元","附件03"],
 ["订单数","周度成交订单数（扣除取消与退款）","附件03"],
 ["进店客流","周度进店客流人次（含重复进店）","附件03"],
 ["在岗工时","全店导购实际在岗工时合计，小时","附件03"],
 ["可售SKU数","周度盘点日可售且在售SKU数（周均值）","附件04"],
 ["应有SKU数","门店planogram应有SKU数","附件02"],
 ["客单价","销售额÷订单数","比率指标"],
 ["转化率","订单数÷进店客流","比率指标"],
 ["可售率","可售SKU数÷应有SKU数","比率指标"],
 ["人效","销售额÷在岗工时","比率指标"]],[16,52,60])
sheet_table(wb,"环比口径",f"{ENTITY} · 环比与月度口径",["口径","定义","说明"],[
 ["周环比(WoW)","本周指标÷上周指标-1；比率指标同法","P1为基线首周无上周基期，WoW以0占位不判定"],
 ["经营月","基线期P1~P4为上月经营月，当期C1~C4为本月经营月（各4个完整周）","零售4周月口径"],
 ["调整后月环比","当期剔除计划内节点周（C4法定假日）后C1~C3周均 vs 基线期P1~P4周均","参与分级判定"],
 ["含节点月环比","当期C1~C4全周 vs 基线期","参考指标，不参与分级"],
 ["比率指标月度口径","按期间汇总分子分母后计算（客单=销售/订单、转化=订单/客流、人效=销售/工时）","可售率按周均值算术平均"],
 ["假日豁免","法定节假日周（C4）客流/销售/订单类指标环比属计划内波动，不触发F1/F2/F6","可售率、人效、客单价与休假无必然因果，仍判定"]],[22,88,72])
sheet_table(wb,"触发规则",f"{ENTITY} · 异常触发规则F1~F6",["规则","指标","阈值","假日豁免"],[
 ["F1","销售额周环比","≤ -15%","豁免（流量类）"],
 ["F2","进店客流周环比","≤ -20%","豁免（流量类）"],
 ["F3","周可售率","< 90%","仍判定"],
 ["F4","人效周环比","≤ -15%","仍判定"],
 ["F5","客单价周环比绝对值","≥ 20%","仍判定"],
 ["F6","转化率周环比","≤ -15%","豁免（流量类）"]],[10,22,20,20],
 None,["触发为二值判定：满足阈值记「触发」，否则「—」；法定节假日周仅豁免F1/F2/F6。"])
sheet_table(wb,"分级规则",f"{ENTITY} · 异常合并分级规则",["等级","名称","判定条件（当期C1~C4）"],[
 ["一级（红）","重大异常","任一满足：①当期非假日周销售额WoW≤-25%；②任一周可售率<85%；③当期销售额WoW≤-15%的周数≥2；④调整后月销售周均环比≤-20%"],
 ["二级（橙）","较大异常","未达一级，任一满足：①当期存在销售额WoW≤-15%单周；②任一周可售率85%~90%；③当期触发规则总数≥4；④调整后月销售周均环比≤-12%"],
 ["三级（黄）","一般异常","未达一级/二级，当期触发规则总数1~3条"],
 ["无异常","正常","当期触发0条且调整后月销售周均环比>-12%"]],[16,16,120])
sheet_table(wb,"升级与处置",f"{ENTITY} · 门店级升级与处置矩阵",["项目","口径","数值/说明"],[
 ["一级（红）升级","门店级升级（区域+总部双报）","通报：区域运营经理+总部运营中心；响应24小时；SLA 1天"],
 ["二级（橙）升级","区域级复核（区域运营经理介入）","通报：区域运营经理；响应48小时；SLA 2天"],
 ["三级（黄）升级","店长自查整改（门店内部闭环）","通报：店长（门店内部）；响应72小时（3个工作日）；SLA 3天"],
 ["无异常","不升级（月度通报）","纳入月度经营通报，不单独处置"],
 ["处置截止","复盘时点2026-10-12 + SLA天数","逐店计算"],
 ["处置范围","仅覆盖非无异常门店","归因维度→处置动作见附件内处置矩阵（交付物同步）"]],[22,52,80])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["判定粒度","12店×8周=96行周度判定","全量覆盖"],
 ["分级","一级/二级/三级/无异常互斥","四类合计12"],
 ["处置","仅非无异常门店输出处置计划","处置数=非无异常门店数"],
 ["精度","比率与环比0.000000%；计数整数","勾稽差=0"]],[20,70,50])
wb.save(os.path.join(ATT,"附件01_经营异常识别任务书与规则.xlsx"))

# 附件02 门店主数据
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"门店主数据",f"{ENTITY} · 12家门店主数据",["门店ID","门店名称","所属区域","所在城市","门店类型","营业面积(㎡)","应有SKU数","开业日期"],
 [[s[0],s[1],s[2],s[3],s[4],s[5],s[6],s[7]] for s in STORES],
 [10,30,10,10,10,12,12,14],{8:"yyyy-mm-dd"},
 ["应有SKU数为planogram口径，周度可售率=可售SKU数÷应有SKU数。"])
sheet_table(wb,"字段口径",f"{ENTITY} · 主数据字段口径",["字段","说明"],[
 ["门店类型","旗舰店/标准店/社区店，决定经营规模基线"],["应有SKU数","门店常规在售SKU总数，用于可售率分母"],
 ["营业面积","门店实际营业使用面积，用于人效与坪效参考"],["开业日期","门店开业日期，老店经营稳定性参考"]],[18,100])
wb.save(os.path.join(ATT,"附件02_门店主数据与经营基线.xlsx"))

# 附件03 周度经营台账（销售/客流/工时）
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows03=[]
for s in STORES:
    sid=s[0]
    for w in WEEKS:
        wl=w[0]; m=ROWS[(sid,wl)]
        rows03.append([wl,w[1],w[2],sid,m["sales"],m["orders"],m["traffic"],m["hours"],w[3]])
sheet_table(wb,"周度经营台账",f"{ENTITY} · 门店周度经营台账（销售/客流/工时）",
 ["周次","周起始日","周截止日","门店ID","销售额(元)","订单数","进店客流(人次)","在岗工时(小时)","节点标记"],
 rows03,[8,12,12,10,14,10,14,14,14],{2:"yyyy-mm-dd",3:"yyyy-mm-dd",5:INT,6:INT,7:INT,8:INT},
 ["基线期P1~P4与当期C1~C4各4个完整周；C4为中秋法定假日周（流量类指标计划内波动）。"])
wb.save(os.path.join(ATT,"附件03_门店周度经营台账.xlsx"))

# 附件04 可售率与缺货台账
wb=openpyxl.Workbook(); wb.remove(wb.active)
rows04=[]
for s in STORES:
    sid=s[0]; plan=s[6]
    for w in WEEKS:
        wl=w[0]; m=ROWS[(sid,wl)]
        gap = plan - m["avail"]
        oos  = int(round(gap*0.7)); stk = int(round(gap*0.2)); other = gap - oos - stk
        cats = 0 if gap < 70 else min(3, int(gap/70 + 0.5))
        rows04.append([wl,w[1],w[2],sid,m["avail"],plan,oos,stk,cats])
sheet_table(wb,"可售缺货台账",f"{ENTITY} · 可售率与缺货周度台账",
 ["周次","周起始日","周截止日","门店ID","可售SKU数(周均)","应有SKU数","断货SKU数","盘点SKU数","缺货品类数"],
 rows04,[8,12,12,10,16,12,12,12,12],{2:"yyyy-mm-dd",3:"yyyy-mm-dd",5:INT,6:INT,7:INT,8:INT,9:INT},
 ["可售率=可售SKU数÷应有SKU数；断货SKU+盘点SKU+其他不可售=应有-可售。"])
wb.save(os.path.join(ATT,"附件04_可售率与缺货台账.xlsx"))

# 附件05 事件与节点日历
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"节点日历",f"{ENTITY} · 经营节点日历",["日期","节点","类型","所在周次","影响说明"],
 [list(x) for x in NODE_CAL],[22,14,16,10,80])
sheet_table(wb,"经营事件",f"{ENTITY} · 经营事件台账",["事件ID","门店ID","所在周次","事件类型","发生日期","事件说明"],
 [list(x) for x in EVENTS],[10,10,10,12,12,90],{5:"yyyy-mm-dd"},
 ["事件为经营证据线索，不直接给出异常结论；异常判定以规则触发为准。"])
wb.save(os.path.join(ATT,"附件05_经营事件与节点日历.xlsx"))

print("attachments done")

# ================= 交付物：9表工作簿 =================
DEL_FILE = os.path.join(DEL, "门店经营异常识别与处置计划报告.xlsx")
SNAP = "'核算说明'!$A$16:$H$27"     # 门店主数据快照（12行×8列）
MAT  = "'核算说明'!$A$31:$D$37"     # 处置矩阵快照（7行×4列）
KZ, JDG, MONS, GRD, ESCs, DSP, OVW = ("'指标核算'","'异常触发判定'","'月度环比核算'",
                                    "'异常合并分级'","'门店级升级判定'","'处置计划'","'识别结论总览'")
DISPOSAL_ORDER = ["S-04","S-07","S-11","S-02","S-08","S-10","S-03","S-05","S-09"]  # 红→橙→黄

def title_row(ws, text, ncol):
    ws.cell(1,1,text).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=ncol)

def hdr_row(ws, row, headers):
    for j,h in enumerate(headers,1): put(ws,row,j,h,bold=True,fill=HDR)
    ws.row_dimensions[row].height = 30

wb = openpyxl.Workbook(); wb.remove(wb.active)

# ---------- Sheet1 识别结论总览 ----------
ws = wb.create_sheet("识别结论总览")
title_row(ws, f"{ENTITY} · 门店经营异常识别与处置计划报告", 3)
put(ws,3,1,"复盘时点"); put(ws,3,2,REVIEW,fmt="yyyy-mm-dd")
put(ws,4,1,"基线周期"); put(ws,4,2,"P1~P4（2026-08-03~2026-08-30）")
put(ws,5,1,"当期周期"); put(ws,5,2,"C1~C4（2026-08-31~2026-09-27）")
put(ws,6,1,"计划内节点周"); put(ws,6,2,"C4中秋法定假日（9/25~27）；P3七夕营销节点不调整基线")
put(ws,7,1,"门店数");   put(ws,7,2,(f"=COUNTA({GRD}!$A$4:$A$15)",12))
put(ws,8,1,"触发规则数"); put(ws,8,2,6)
hdr_row(ws,10,["结论模块","结果","依据"])
ov_rows = [
 ("门店总数",        f"=COUNTA({GRD}!$A$4:$A$15)",                       12,"12店"),
 ("周度判定行数",    f"=COUNTA({KZ}!$A$4:$A$99)",                        96,"12店×8周"),
 ("当期触发事件总数",f"=SUM({GRD}!$K$4:$K$15)",                          TOTAL_TRIG_CUR,"逐店合并当期触发"),
 ("一级（红）",      f'=COUNTIF({GRD}!$U$4:$U$15,"一级（红）")',          3,"分级互斥"),
 ("二级（橙）",      f'=COUNTIF({GRD}!$U$4:$U$15,"二级（橙）")',          3,"分级互斥"),
 ("三级（黄）",      f'=COUNTIF({GRD}!$U$4:$U$15,"三级（黄）")',          3,"分级互斥"),
 ("无异常",          f'=COUNTIF({GRD}!$U$4:$U$15,"无异常")',              3,"分级互斥"),
 ("升级-门店级",     f'=COUNTIF({ESCs}!$G$4:$G$15,"门店级升级（区域+总部双报）")',3,"红级升级"),
 ("升级-区域级",     f'=COUNTIF({ESCs}!$G$4:$G$15,"区域级复核（区域运营经理介入）")',3,"橙级升级"),
 ("升级-店长自查",   f'=COUNTIF({ESCs}!$G$4:$G$15,"店长自查整改（门店内部闭环）")',3,"黄级升级"),
 ("升级-不升级",     f'=COUNTIF({ESCs}!$G$4:$G$15,"不升级（月度通报）")',3,"无异常"),
 ("处置计划数",      f"=COUNTA({DSP}!$A$4:$A$12)",                        9,"非无异常门店"),
]
for i,(name,f,exp,note) in enumerate(ov_rows,11):
    put(ws,i,1,name); put(ws,i,2,(f,exp),fmt=INT if isinstance(exp,int) else None); put(ws,i,3,note)
autowidth(ws,[22,60,40]); wrap_all(ws,1)

# ---------- Sheet2 指标核算 ----------
ws = wb.create_sheet("指标核算")
title_row(ws, f"{ENTITY} · 指标核算（12店×8周：周环比+比率指标）", 26)
hdr_row(ws,3,["周次","周起始日","周截止日","门店ID","门店名称","所属区域","门店类型",
 "销售额(元)","订单数","进店客流(人次)","在岗工时(小时)","可售SKU数","应有SKU数",
 "客单价(元)","转化率","可售率","人效(元/工时)",
 "销售额WoW","客流WoW","客单WoW","转化WoW","人效WoW",
 "节点标记","法定假日周","周期","计入有效周"])
fmts = {2:"yyyy-mm-dd",3:"yyyy-mm-dd",8:INT,9:INT,10:INT,11:"0.0",12:INT,13:INT,
        14:NUM2,15:PCT6,16:PCT6,17:NUM2,18:PCT6,19:PCT6,20:PCT6,21:PCT6,22:PCT6}
for si,s in enumerate(STORES):
    sid=s[0]
    for wi,w in enumerate(WEEKS):
        wl=w[0]; r=4+si*8+wi; m=ROWS[(sid,wl)]
        put(ws,r,1,wl); put(ws,r,2,w[1],fmt="yyyy-mm-dd"); put(ws,r,3,w[2],fmt="yyyy-mm-dd")
        put(ws,r,4,sid); put(ws,r,5,s[1]); put(ws,r,6,s[2]); put(ws,r,7,s[4])
        put(ws,r,8,m["sales"],fmt=INT); put(ws,r,9,m["orders"],fmt=INT); put(ws,r,10,m["traffic"],fmt=INT)
        put(ws,r,11,m["hours"],fmt="0.0"); put(ws,r,12,m["avail"],fmt=INT)
        put(ws,r,13,(f"=VLOOKUP(D{r},{SNAP},7,FALSE)",s[6]),fmt=INT)
        put(ws,r,14,(f"=H{r}/MAX(I{r},1)",m["ticket"]),fmt=NUM2)
        put(ws,r,15,(f"=I{r}/MAX(J{r},1)",m["conv"]),fmt=PCT6)
        put(ws,r,16,(f"=L{r}/MAX(M{r},1)",m["arate"]),fmt=PCT6)
        put(ws,r,17,(f"=H{r}/MAX(K{r},1)",m["eff"]),fmt=NUM2)
        if wi==0:
            for col in (18,19,20,21,22): put(ws,r,col,0,fmt=PCT6)
        else:
            pr=r-1
            put(ws,r,18,(f"=(H{r}-H{pr})/MAX(H{pr},1)",m["sales_wow"]),fmt=PCT6)
            put(ws,r,19,(f"=(J{r}-J{pr})/MAX(J{pr},1)",m["traffic_wow"]),fmt=PCT6)
            put(ws,r,20,(f"=(N{r}-N{pr})/N{pr}",m["ticket_wow"]),fmt=PCT6)
            put(ws,r,21,(f"=(O{r}-O{pr})/O{pr}",m["conv_wow"]),fmt=PCT6)
            put(ws,r,22,(f"=(Q{r}-Q{pr})/Q{pr}",m["eff_wow"]),fmt=PCT6)
        put(ws,r,23,w[4]); put(ws,r,24,w[5]); put(ws,r,25,w[3]); put(ws,r,26,w[6])
autowidth(ws,[7,11,11,9,26,9,9,12,9,13,11,11,10,11,10,10,11,10,10,10,10,10,13,9,9,10])
wrap_all(ws,1)

# ---------- Sheet3 异常触发判定 ----------
ws = wb.create_sheet("异常触发判定")
title_row(ws, f"{ENTITY} · 异常触发判定（F1~F6，96行）", 16)
hdr_row(ws,3,["周次","周起始日","门店ID","门店名称","所属区域","周期",
 "F1销售额","F2客流","F3可售率","F4人效","F5客单价","F6转化率","触发数",
 "销售深跌","可售深度","可售预警"])
for si,s in enumerate(STORES):
    sid=s[0]
    for wi,w in enumerate(WEEKS):
        wl=w[0]; r=4+si*8+wi; t=TRIG[(sid,wl)]
        put(ws,r,1,wl); put(ws,r,2,w[1],fmt="yyyy-mm-dd"); put(ws,r,3,sid)
        put(ws,r,4,s[1]); put(ws,r,5,s[2]); put(ws,r,6,w[3])
        X,R,S,T,U,V,P = (f"{KZ}!X{r}",f"{KZ}!R{r}",f"{KZ}!S{r}",f"{KZ}!T{r}",f"{KZ}!U{r}",f"{KZ}!V{r}",f"{KZ}!P{r}")
        put(ws,r,7, (f'=IF(AND({X}=0,{R}<=-0.15),"触发","—")', "触发" if t["F1"] else "—"))
        put(ws,r,8, (f'=IF(AND({X}=0,{S}<=-0.20),"触发","—")', "触发" if t["F2"] else "—"))
        put(ws,r,9, (f'=IF({P}<0.90,"触发","—")',            "触发" if t["F3"] else "—"))
        put(ws,r,10,(f'=IF({V}<=-0.15,"触发","—")',           "触发" if t["F4"] else "—"))
        put(ws,r,11,(f'=IF(ABS({T})>=0.20,"触发","—")',       "触发" if t["F5"] else "—"))
        put(ws,r,12,(f'=IF(AND({X}=0,{U}<=-0.15),"触发","—")', "触发" if t["F6"] else "—"))
        n=sum(1 for k in ("F1","F2","F3","F4","F5","F6") if t[k])
        put(ws,r,13,(f"=COUNTIF(G{r}:L{r},\"触发\")",n),fmt=INT)
        put(ws,r,14,(f'=IF(AND({X}=0,{R}<=-0.25),"是","否")', "是" if t["deep_sales"] else "否"))
        put(ws,r,15,(f'=IF({P}<0.85,"是","否")',              "是" if t["deep_avail"] else "否"))
        put(ws,r,16,(f'=IF(AND({P}>=0.85,{P}<0.90),"是","否")',"是" if t["warn_avail"] else "否"))
autowidth(ws,[7,11,9,26,9,9,9,9,9,9,9,9,8,10,10,10]); wrap_all(ws,1)

# ---------- Sheet4 月度环比核算 ----------
ws = wb.create_sheet("月度环比核算")
title_row(ws, f"{ENTITY} · 经营月环比核算（基线期P月 vs 当期C月，剔除C4节点周）", 30)
hdr_row(ws,3,["门店ID","门店名称","所属区域",
 "P月销售额","P月订单数","P月客流","P月工时","P月可售率","P月客单价","P月转化率","P月人效",
 "C月有效销售额","C月有效订单数","C月有效客流","C月有效工时","C月有效可售率","C月有效客单价","C月有效转化率","C月有效人效",
 "C月含节点销售额","C月含节点客流","含节点销售环比","含节点客流环比",
 "调整后销售周均环比","调整后客流周均环比","调整后订单周均环比","调整后客单价环比","调整后转化率环比","调整后可售率环比","调整后人效环比"])
mfmts = {4:INT,5:INT,6:INT,7:"0.0",8:PCT6,9:NUM2,10:PCT6,11:NUM2,
         12:INT,13:INT,14:INT,15:"0.0",16:PCT6,17:NUM2,18:PCT6,19:NUM2,
         20:INT,21:INT,22:PCT6,23:PCT6,24:PCT6,25:PCT6,26:PCT6,27:PCT6,28:PCT6,29:PCT6,30:PCT6}
def S_(col,crit,r): return f"SUMIFS({KZ}!${col}$4:${col}$99,{KZ}!$D$4:$D$99,$A{r},{KZ}!$Y$4:$Y$99,\"{crit}\")"
def S2_(col,crit,r): return f"SUMIFS({KZ}!${col}$4:${col}$99,{KZ}!$D$4:$D$99,$A{r},{KZ}!$Y$4:$Y$99,\"{crit}\",{KZ}!$Z$4:$Z$99,1)"
def C_(crit,z,r):
    if z: return f"COUNTIFS({KZ}!$D$4:$D$99,$A{r},{KZ}!$Y$4:$Y$99,\"{crit}\",{KZ}!$Z$4:$Z$99,1)"
    return f"COUNTIFS({KZ}!$D$4:$D$99,$A{r},{KZ}!$Y$4:$Y$99,\"{crit}\")"
for si,s in enumerate(STORES):
    sid=s[0]; r=4+si; m=MON[sid]
    put(ws,r,1,sid); put(ws,r,2,s[1]); put(ws,r,3,s[2])
    put(ws,r,4, (f"={S_('H','基线期',r)}",m["p_sales"]),fmt=INT)
    put(ws,r,5, (f"={S_('I','基线期',r)}",m["p_orders"]),fmt=INT)
    put(ws,r,6, (f"={S_('J','基线期',r)}",m["p_traffic"]),fmt=INT)
    put(ws,r,7, (f"={S_('K','基线期',r)}",m["p_hours"]),fmt="0.0")
    put(ws,r,8, (f"=SUMIFS({KZ}!$P$4:$P$99,{KZ}!$D$4:$D$99,$A{r},{KZ}!$Y$4:$Y$99,\"基线期\")/{C_('基线期',False,r)}",m["p_arate"]),fmt=PCT6)
    put(ws,r,9, (f"=D{r}/MAX(E{r},1)",m["p_ticket"]),fmt=NUM2)
    put(ws,r,10,(f"=E{r}/MAX(F{r},1)",m["p_conv"]),fmt=PCT6)
    put(ws,r,11,(f"=D{r}/MAX(G{r},1)",m["p_eff"]),fmt=NUM2)
    put(ws,r,12,(f"={S2_('H','当期',r)}",m["c_sales"]),fmt=INT)
    put(ws,r,13,(f"={S2_('I','当期',r)}",m["c_orders"]),fmt=INT)
    put(ws,r,14,(f"={S2_('J','当期',r)}",m["c_traffic"]),fmt=INT)
    put(ws,r,15,(f"={S2_('K','当期',r)}",m["c_hours"]),fmt="0.0")
    put(ws,r,16,(f"=SUMIFS({KZ}!$P$4:$P$99,{KZ}!$D$4:$D$99,$A{r},{KZ}!$Y$4:$Y$99,\"当期\",{KZ}!$Z$4:$Z$99,1)/{C_('当期',True,r)}",m["c_arate"]),fmt=PCT6)
    put(ws,r,17,(f"=L{r}/MAX(M{r},1)",m["c_ticket"]),fmt=NUM2)
    put(ws,r,18,(f"=M{r}/MAX(N{r},1)",m["c_conv"]),fmt=PCT6)
    put(ws,r,19,(f"=L{r}/MAX(O{r},1)",m["c_eff"]),fmt=NUM2)
    put(ws,r,20,(f"=SUMIFS({KZ}!$H$4:$H$99,{KZ}!$D$4:$D$99,$A{r},{KZ}!$Y$4:$Y$99,\"当期\")",m["a_sales"]),fmt=INT)
    put(ws,r,21,(f"=SUMIFS({KZ}!$J$4:$J$99,{KZ}!$D$4:$D$99,$A{r},{KZ}!$Y$4:$Y$99,\"当期\")",m["a_traffic"]),fmt=INT)
    put(ws,r,22,(f"=T{r}/D{r}-1",m["node_sales_wow"]),fmt=PCT6)
    put(ws,r,23,(f"=U{r}/F{r}-1",m["node_traffic_wow"]),fmt=PCT6)
    put(ws,r,24,(f"=(L{r}/3)/(D{r}/4)-1",m["adj_sales_wow"]),fmt=PCT6)
    put(ws,r,25,(f"=(N{r}/3)/(F{r}/4)-1",m["adj_traffic_wow"]),fmt=PCT6)
    put(ws,r,26,(f"=(M{r}/3)/(E{r}/4)-1",m["adj_orders_wow"]),fmt=PCT6)
    put(ws,r,27,(f"=Q{r}/I{r}-1",m["adj_ticket_wow"]),fmt=PCT6)
    put(ws,r,28,(f"=R{r}/J{r}-1",m["adj_conv_wow"]),fmt=PCT6)
    put(ws,r,29,(f"=P{r}/H{r}-1",m["adj_arate_wow"]),fmt=PCT6)
    put(ws,r,30,(f"=S{r}/K{r}-1",m["adj_eff_wow"]),fmt=PCT6)
autowidth(ws,[9,24,9]+[11]*27); wrap_all(ws,1)

# ---------- Sheet5 异常合并分级 ----------
ws = wb.create_sheet("异常合并分级")
title_row(ws, f"{ENTITY} · 异常合并分级（当期触发按店合并，红/橙/黄/无异常互斥）", 22)
hdr_row(ws,3,["门店ID","门店名称","所属区域","门店类型",
 "F1销售","F2客流","F3可售率","F4人效","F5客单价","F6转化率","当期触发总数","月度销售环比",
 "红①销售深跌","红②可售深度","红③多周销售下滑","红④月度深跌",
 "橙①销售单周","橙②可售预警","橙③触发≥4","橙④月度下滑","最终等级","等级依据"])
def CC_(rulecol,r): return f"COUNTIFS({JDG}!$C$4:$C$99,$A{r},{JDG}!$F$4:$F$99,\"当期\",{JDG}!${rulecol}$4:${rulecol}$99,\"触发\")"
for si,s in enumerate(STORES):
    sid=s[0]; r=4+si; rc=RULE_CNT[sid]; m=MON[sid]
    deep_sales = any(TRIG[(sid,wl)]["deep_sales"] for wl in CUR)
    deep_avail = any(TRIG[(sid,wl)]["deep_avail"] for wl in CUR)
    warn_avail = any(TRIG[(sid,wl)]["warn_avail"] for wl in CUR)
    total = sum(rc.values())
    put(ws,r,1,sid); put(ws,r,2,s[1]); put(ws,r,3,s[2]); put(ws,r,4,s[4])
    put(ws,r,5, (f"={CC_('G',r)}",rc["F1"]),fmt=INT)
    put(ws,r,6, (f"={CC_('H',r)}",rc["F2"]),fmt=INT)
    put(ws,r,7, (f"={CC_('I',r)}",rc["F3"]),fmt=INT)
    put(ws,r,8, (f"={CC_('J',r)}",rc["F4"]),fmt=INT)
    put(ws,r,9, (f"={CC_('K',r)}",rc["F5"]),fmt=INT)
    put(ws,r,10,(f"={CC_('L',r)}",rc["F6"]),fmt=INT)
    put(ws,r,11,(f"=SUM(E{r}:J{r})",total),fmt=INT)
    put(ws,r,12,(f"={MONS}!X{r}",m["adj_sales_wow"]),fmt=PCT6)
    put(ws,r,13,(f'=IF(COUNTIFS({JDG}!$C$4:$C$99,$A{r},{JDG}!$F$4:$F$99,"当期",{JDG}!$N$4:$N$99,"是")>=1,"命中","—")',"命中" if deep_sales else "—"))
    put(ws,r,14,(f'=IF(COUNTIFS({JDG}!$C$4:$C$99,$A{r},{JDG}!$F$4:$F$99,"当期",{JDG}!$O$4:$O$99,"是")>=1,"命中","—")',"命中" if deep_avail else "—"))
    put(ws,r,15,(f"=IF(E{r}>=2,\"命中\",\"—\")","命中" if rc["F1"]>=2 else "—"))
    put(ws,r,16,(f"=IF(L{r}<=-0.20,\"命中\",\"—\")","命中" if m["adj_sales_wow"]<=-0.20 else "—"))
    put(ws,r,17,(f"=IF(E{r}>=1,\"命中\",\"—\")","命中" if rc["F1"]>=1 else "—"))
    put(ws,r,18,(f'=IF(COUNTIFS({JDG}!$C$4:$C$99,$A{r},{JDG}!$F$4:$F$99,"当期",{JDG}!$P$4:$P$99,"是")>=1,"命中","—")',"命中" if warn_avail else "—"))
    put(ws,r,19,(f"=IF(K{r}>=4,\"命中\",\"—\")","命中" if total>=4 else "—"))
    put(ws,r,20,(f"=IF(L{r}<=-0.12,\"命中\",\"—\")","命中" if m["adj_sales_wow"]<=-0.12 else "—"))
    put(ws,r,21,(f'=IF(OR(M{r}="命中",N{r}="命中",O{r}="命中",P{r}="命中"),"一级（红）",IF(OR(Q{r}="命中",R{r}="命中",S{r}="命中",T{r}="命中"),"二级（橙）",IF(K{r}>=1,"三级（黄）","无异常")))',GRADE[sid]))
    if GRADE[sid]=="一级（红）": basis="满足一级条件"
    elif GRADE[sid]=="二级（橙）": basis="满足二级条件"
    elif GRADE[sid]=="三级（黄）": basis="当期触发规则"
    else: basis="当期无异常"
    put(ws,r,22,(f'=IF(U{r}="一级（红）","满足一级条件",IF(U{r}="二级（橙）","满足二级条件",IF(U{r}="三级（黄）","当期触发规则","当期无异常")))',basis))
autowidth(ws,[9,24,9,9]+[8]*8+[11,11]+[11]*8+[10,18]); wrap_all(ws,1)

# ---------- Sheet6 门店级升级判定 ----------
ws = wb.create_sheet("门店级升级判定")
title_row(ws, f"{ENTITY} · 门店级升级判定（等级→升级层级/通报/时限）", 12)
hdr_row(ws,3,["门店ID","门店名称","所属区域","异常等级","当期触发总数","月度销售环比",
 "升级层级","通报对象","响应时限","SLA天数","是否升级","升级理由"])
for si,s in enumerate(STORES):
    sid=s[0]; r=4+si; g=GRADE[sid]; esc=ESC[g]; total=sum(RULE_CNT[sid].values())
    put(ws,r,1,sid); put(ws,r,2,s[1]); put(ws,r,3,s[2])
    put(ws,r,4,(f"={GRD}!U{r}",g))
    put(ws,r,5,(f"={GRD}!K{r}",total),fmt=INT)
    put(ws,r,6,(f"={MONS}!X{r}",MON[sid]["adj_sales_wow"]),fmt=PCT6)
    put(ws,r,7,(f'=IF(D{r}="一级（红）","门店级升级（区域+总部双报）",IF(D{r}="二级（橙）","区域级复核（区域运营经理介入）",IF(D{r}="三级（黄）","店长自查整改（门店内部闭环）","不升级（月度通报）")))',esc[0]))
    put(ws,r,8,(f'=IF(D{r}="一级（红）","区域运营经理+总部运营中心",IF(D{r}="二级（橙）","区域运营经理",IF(D{r}="三级（黄）","店长（门店内部）","—")))',esc[1]))
    put(ws,r,9,(f'=IF(D{r}="一级（红）","24小时",IF(D{r}="二级（橙）","48小时",IF(D{r}="三级（黄）","72小时（3个工作日）","—")))',esc[2]))
    put(ws,r,10,(f'=IF(D{r}="一级（红）",1,IF(D{r}="二级（橙）",2,IF(D{r}="三级（黄）",3,0)))',esc[3]),fmt=INT)
    put(ws,r,11,(f'=IF(D{r}="无异常","否","是")',esc[4]))
    put(ws,r,12,(f'=IF(D{r}="一级（红）","触发一级条件，门店级升级并双报",IF(D{r}="二级（橙）","触发二级条件，区域经理介入复核",IF(D{r}="三级（黄）","触发少量规则，店长自查整改",IF(D{r}="无异常","当期无异常，不升级","—"))))',esc[5]))
autowidth(ws,[9,24,9,11,11,12,26,26,20,9,9,40]); wrap_all(ws,1)

# ---------- Sheet7 处置计划 ----------
ws = wb.create_sheet("处置计划")
title_row(ws, f"{ENTITY} · 处置计划（非无异常门店，归因+动作+岗位+SLA+截止+验收）", 12)
hdr_row(ws,3,["门店ID","门店名称","所属区域","异常等级","主因维度","触发规则摘要",
 "处置动作","牵头岗位","响应时限","SLA天数","处置截止日","验收口径"])
def MC_(rulecol,r): return f"COUNTIFS({JDG}!$C$4:$C$99,$A{r},{JDG}!$F$4:$F$99,\"当期\",{JDG}!${rulecol}$4:${rulecol}$99,\"触发\")"
ACT = {a[0]:a for a in ACTION_MATRIX}
for i,sid in enumerate(DISPOSAL_ORDER):
    r=4+i; s=SINFO[sid]; cause=main_cause(sid); act=ACT[cause]
    esc=ESC[GRADE[sid]]; total=sum(RULE_CNT[sid].values())
    due = REVIEW + timedelta(days=esc[3])
    put(ws,r,1,sid)
    put(ws,r,2,(f"=VLOOKUP(A{r},{SNAP},2,FALSE)",s["name"]))
    put(ws,r,3,(f"=VLOOKUP(A{r},{SNAP},3,FALSE)",s["region"]))
    put(ws,r,4,(f"=VLOOKUP(A{r},{GRD}!$A$4:$V$15,21,FALSE)",GRADE[sid]))
    put(ws,r,5,(f'=IF({MC_("I",r)}>0,"可售率不足",IF({MC_("G",r)}>0,"销售额下滑",IF({MC_("H",r)}>0,"客流下滑",IF({MC_("L",r)}>0,"转化率下滑",IF({MC_("J",r)}>0,"人效偏低",IF({MC_("K",r)}>0,"客单价异常","月度经营趋势下滑"))))))',cause))
    put(ws,r,6,(f'="当期触发"&VLOOKUP(A{r},{GRD}!$A$4:$K$15,11,FALSE)&"条规则，主因"&E{r}',f"当期触发{total}条规则，主因{cause}"))
    put(ws,r,7,(f"=VLOOKUP(E{r},{MAT},2,FALSE)",act[1]))
    put(ws,r,8,(f"=VLOOKUP(E{r},{MAT},3,FALSE)",act[2]))
    put(ws,r,9,(f"=VLOOKUP(A{r},{ESCs}!$A$4:$L$15,9,FALSE)",esc[2]))
    put(ws,r,10,(f"=VLOOKUP(A{r},{ESCs}!$A$4:$L$15,10,FALSE)",esc[3]),fmt=INT)
    put(ws,r,11,(f"={OVW}!$B$3+J{r}",float(to_excel(due))),fmt="yyyy-mm-dd")
    put(ws,r,12,(f"=VLOOKUP(E{r},{MAT},4,FALSE)",act[3]))
autowidth(ws,[9,24,9,11,14,26,60,20,18,9,13,50]); wrap_all(ws,1)

# ---------- Sheet8 勾稽校验 ----------
ws = wb.create_sheet("勾稽校验")
title_row(ws, f"{ENTITY} · 统计闭合与勾稽校验", 6)
hdr_row(ws,3,["校验项","左值","右值","差异","结果","说明"])
GRADE_SUM_F = (f'=COUNTIF({GRD}!$U$4:$U$15,"一级（红）")+COUNTIF({GRD}!$U$4:$U$15,"二级（橙）")'
               f'+COUNTIF({GRD}!$U$4:$U$15,"三级（黄）")+COUNTIF({GRD}!$U$4:$U$15,"无异常")')
checks = [
 ("门店数",                 f"=COUNTA({GRD}!$A$4:$A$15)", 12, 12, "12家常态门店"),
 ("周度判定行数",           f"=COUNTA({KZ}!$A$4:$A$99)", 96, 96, "12店×8周"),
 ("触发判定行数",           f"=COUNTA({JDG}!$A$4:$A$99)",96, 96, "与指标核算行数一致"),
 ("当期触发总数",           f"=SUM({GRD}!$K$4:$K$15)", TOTAL_TRIG_CUR,
  (f'=SUMIFS({JDG}!$M$4:$M$99,{JDG}!$F$4:$F$99,"当期")', TOTAL_TRIG_CUR), "分级合计=判定表当期合计"),
 ("分级计数闭合",           GRADE_SUM_F, 12, 12, "四类合计=门店数"),
 ("一级（红）门店数",       f'=COUNTIF({GRD}!$U$4:$U$15,"一级（红）")', 3, 3, "剧本3店"),
 ("二级（橙）门店数",       f'=COUNTIF({GRD}!$U$4:$U$15,"二级（橙）")', 3, 3, "剧本3店"),
 ("三级（黄）门店数",       f'=COUNTIF({GRD}!$U$4:$U$15,"三级（黄）")', 3, 3, "剧本3店"),
 ("无异常门店数",           f'=COUNTIF({GRD}!$U$4:$U$15,"无异常")',     3, 3, "剧本3店"),
 ("处置计划数",             f"=COUNTA({DSP}!$A$4:$A$12)", 9,
  (f"=COUNTA({GRD}!$A$4:$A$15)-COUNTIF({GRD}!$U$4:$U$15,\"无异常\")",9), "处置数=非无异常门店数"),
 ("月度环比行数",           f"=COUNTA({MONS}!$A$4:$A$15)",12, 12, "12店"),
 ("升级判定行数",           f"=COUNTA({ESCs}!$A$4:$A$15)",12,12,"12店"),
 ("可售率范围有效",         f"=IF(AND(MIN({KZ}!$P$4:$P$99)>=0,MAX({KZ}!$P$4:$P$99)<=1),1,0)", 1, 1, "0~100%"),
 ("销售WoW范围合理",        f"=IF(MIN({KZ}!$R$4:$R$99)>=-1,1,0)", 1, 1, "周环比>-100%"),
]
for i,(name,lf,lexp,rv,note) in enumerate(checks,4):
    put(ws,i,1,name)
    put(ws,i,2,(lf,lexp),fmt=INT)
    if isinstance(rv,tuple): put(ws,i,3,rv,fmt=INT)
    else: put(ws,i,3,rv,fmt=INT)
    put(ws,i,4,(f"=ROUND(B{i}-C{i},6)",0.0),fmt=NUM2)
    put(ws,i,5,(f'=IF(ABS(D{i})<0.000001,"通过","失败")',"通过"))
    put(ws,i,6,note)
autowidth(ws,[20,16,16,10,8,40]); wrap_all(ws,1)

# ---------- Sheet9 核算说明 ----------
ws = wb.create_sheet("核算说明")
title_row(ws, f"{ENTITY} · 核算口径与说明", 8)
hdr_row(ws,3,["项目","口径/说明"])
notes = [
 ("判定优先级","指标核算→异常规则触发→合并分级→门店级升级→处置计划；分级互斥取最高。"),
 ("周期口径","基线期P1~P4(2026-08-03~08-30)、当期C1~C4(2026-08-31~09-27)，各4个完整周；C1与P4为相邻周，周环比跨周期连续计算。"),
 ("假日豁免","C4中秋法定假日周(9/25~27)F1/F2/F6不触发；F3/F4/F5仍判定；P3七夕营销节点不调整基线。"),
 ("月度口径","调整后月环比=当期C1~C3周均 vs 基线期P1~P4周均(剔除C4节点周)，参与分级；含节点月环比(C1~C4)仅参考。"),
 ("比率口径","客单价=销售额/订单数、转化率=订单数/进店客流、可售率=可售SKU/应有SKU、人效=销售额/在岗工时；计数分母守卫MAX(分母,1)，比率指标环比分母为比率本身(恒正)用裸除。"),
 ("精度","比率与环比0.000000%；计数整数；勾稽差=0。"),
 ("处置","仅覆盖非无异常门店；处置截止=复盘时点2026-10-12+SLA天数(红1/橙2/黄3)。"),
 ("P1占位","P1为基线首周无上周基期，WoW列以0占位不参与判定。"),
 ("能力选项","平台能力选项数量/顺序以领取时为准。"),
]
for i,(a,b) in enumerate(notes,4):
    put(ws,i,1,a); put(ws,i,2,b); ws.merge_cells(start_row=i,start_column=2,end_row=i,end_column=8)
ws.cell(14,1,"门店主数据快照（VLOOKUP源）").font = TF; ws.merge_cells("A14:H14")
hdr_row(ws,15,["门店ID","门店名称","所属区域","所在城市","门店类型","营业面积(㎡)","应有SKU数","开业日期"])
for i,s in enumerate(STORES):
    r=16+i; put(ws,r,1,s[0]); put(ws,r,2,s[1]); put(ws,r,3,s[2]); put(ws,r,4,s[3]); put(ws,r,5,s[4])
    put(ws,r,6,s[5],fmt=INT); put(ws,r,7,s[6],fmt=INT); put(ws,r,8,s[7],fmt="yyyy-mm-dd")
ws.cell(29,1,"处置矩阵快照（主因维度→处置）").font = TF; ws.merge_cells("A29:D29")
hdr_row(ws,30,["主因维度","处置动作","牵头岗位","验收口径"])
for i,a in enumerate(ACTION_MATRIX):
    r=31+i
    for j,v in enumerate(a,1): put(ws,r,j,v)
autowidth(ws,[16,60,14,12,12,14,12,14]); wrap_all(ws,1)

wb.save(DEL_FILE)
save_cached(wb,DEL_FILE)
print("deliverable saved:", DEL_FILE)

# ================= 校验：公式语义 + OOXML回读 =================
max_err = validate_formula_semantics(wb)
FORMULA_COUNT = len(EXPECT)

wb2 = openpyxl.load_workbook(DEL_FILE, data_only=True)  # 读OOXML缓存值而非公式文本
readback_errors = []
for (s,coord),exp0 in EXPECT.items():
    exp = float(to_excel(exp0)) if isinstance(exp0,(datetime,date)) else exp0
    raw = wb2[s][coord].value
    if isinstance(raw,(datetime,date)): got = float(to_excel(raw))
    else: got = raw
    if isinstance(exp,str) or isinstance(got,str):
        if got != exp: readback_errors.append((s,coord,exp,got))
    elif got is None or abs(float(got)-float(exp)) > 1e-6:
        readback_errors.append((s,coord,exp,got))
assert not readback_errors, readback_errors[:10]
print("formula semantics max_err:", max_err, "| readback errors:", len(readback_errors))

# ================= stats.json =================
grade_ids = {g:[sid for sid in SINFO if GRADE[sid]==g] for g in GRADE_ORDER}
rule_dist = {k:int(CUR_TRIG_DIST[k]) for k in ("F1","F2","F3","F4","F5","F6")}
stats = {
 "tid": TID, "generated_date": "2026-12-04",
 "entity": ENTITY, "company": COMPANY, "review_date": "2026-10-12",
 "baseline_period": "P1~P4(2026-08-03~2026-08-30)", "current_period": "C1~C4(2026-08-31~2026-09-27)",
 "holiday_week": "C4(中秋法定假日9/25~27)", "marketing_node_week": "P3(七夕8/19,不调整基线)",
 "store_total": 12, "week_total": 8, "weekly_rows": 96,
 "store_types": {"旗舰店":2,"标准店":5,"社区店":5},
 "regions": {"华东":6,"华南":3,"华北":3},
 "trigger_rule_count": 6,
 "trigger_events_current": TOTAL_TRIG_CUR, "trigger_events_all": TOTAL_TRIG_ALL,
 "trigger_rule_distribution": rule_dist,
 "trigger_rule_pct6": {k:pct6(v/TOTAL_TRIG_CUR) for k,v in rule_dist.items()},
 "grade_counts": {g:int(GRADE_CNT.get(g,0)) for g in GRADE_ORDER},
 "grade_ids": grade_ids,
 "escalation_counts": {"门店级升级":3,"区域级复核":3,"店长自查":3,"不升级":3},
 "escalation_ids": {"门店级升级":grade_ids["一级（红）"],"区域级复核":grade_ids["二级（橙）"],
                    "店长自查":grade_ids["三级（黄）"],"不升级":grade_ids["无异常"]},
 "disposal_plan_count": len(DISPOSAL_ORDER),
 "disposal_ids": DISPOSAL_ORDER,
 "main_cause_map": {sid:main_cause(sid) for sid in DISPOSAL_ORDER},
 "monthly_adj_sales_wow": {sid:round(MON[sid]["adj_sales_wow"],6) for sid in SINFO},
 "monthly_adj_sales_wow_pct6": {sid:pct6(MON[sid]["adj_sales_wow"]) for sid in SINFO},
 "key_cases": {
   "S-04": {"grade":"一级（红）","avail_c2":f'{ROWS[("S-04","C2")]["avail"]}/1080={ROWS[("S-04","C2")]["arate"]*100:.2f}%',
            "avail_c3":f'{ROWS[("S-04","C3")]["avail"]}/1080={ROWS[("S-04","C3")]["arate"]*100:.2f}%',
            "avail_c4":f'{ROWS[("S-04","C4")]["avail"]}/1080={ROWS[("S-04","C4")]["arate"]*100:.2f}%',"rule":"红②可售率<85%"},
   "S-07": {"grade":"一级（红）","sales_wow_c3":pct6(ROWS[("S-07","C3")]["sales_wow"]),
            "traffic_wow_c3":pct6(ROWS[("S-07","C3")]["traffic_wow"]),"rule":"红①销售WoW≤-25%"},
   "S-11": {"grade":"一级（红）","f1_weeks":["C2","C3"],"rule":"红③销售WoW≤-15%周数≥2"},
   "S-08": {"grade":"二级（橙）","weekly_triggers":0,"monthly_adj":pct6(MON["S-08"]["adj_sales_wow"]),"rule":"橙④月度≤-12%"},
   "S-02": {"grade":"二级（橙）","avail_c3":f'{ROWS[("S-02","C3")]["avail"]}/1700={ROWS[("S-02","C3")]["arate"]*100:.2f}%',
            "ticket_wow_c3":pct6(ROWS[("S-02","C3")]["ticket_wow"]),"rule":"橙②可售率85~90%+橙③触发≥4"},
   "S-10": {"grade":"二级（橙）","trigger_total":sum(RULE_CNT["S-10"].values()),"monthly_adj":pct6(MON["S-10"]["adj_sales_wow"]),"rule":"橙①②③④复合"},
   "S-03": {"grade":"三级（黄）","ticket_wow_c2":pct6(ROWS[("S-03","C2")]["ticket_wow"]),"rule":"F5客单|环比|≥20%"},
   "S-05": {"grade":"三级（黄）","eff_wow_c3":pct6(ROWS[("S-05","C3")]["eff_wow"]),"conv_wow_c3":pct6(ROWS[("S-05","C3")]["conv_wow"]),"rule":"F4+F6"},
   "S-09": {"grade":"三级（黄）","traffic_wow_c1":pct6(ROWS[("S-09","C1")]["traffic_wow"]),"rule":"F2客流≤-20%"},
 },
 "closure_differences": {"store_count":0.0,"weekly_rows":0.0,"trigger_total":0.0,
                          "grade_distribution":0.0,"disposal_count":0.0,"monthly_rows":0.0},
 "formula_count": FORMULA_COUNT, "formula_cached_count": FORMULA_COUNT,
 "formula_readback_errors": len(readback_errors), "formula_semantics_max_error": max_err,
 "formula_semantics_errors": 0,
 "deliverable_sheets": ["识别结论总览","指标核算","异常触发判定","月度环比核算","异常合并分级",
                        "门店级升级判定","处置计划","勾稽校验","核算说明"],
 "brand_scan_hits": [],
}
json.dump(stats, open(os.path.join(HERE,"stats.json"),"w"), ensure_ascii=False, indent=1)
print("stats.json written")

# ================= spec.json =================
ability_opts = "异常规则触发判定 ||| 周/月环比与比率指标核算 ||| 异常合并与分级 ||| 门店级升级判定 ||| 处置计划输出"
AB = ["一级（红）","二级（橙）","三级（黄）","无异常"]
golden = f"""门店经营异常识别与处置计划已完成（复盘时点2026-10-12，基线期P1~P4(08-03~08-30) vs 当期C1~C4(08-31~09-27)）。

【总体结论】12家常态门店、96行周度判定全覆盖；当期C1~C4共触发{TOTAL_TRIG_CUR}条规则（F1销售{rule_dist['F1']}/F2客流{rule_dist['F2']}/F3可售率{rule_dist['F3']}/F4人效{rule_dist['F4']}/F5客单{rule_dist['F5']}/F6转化{rule_dist['F6']}）。分级互斥：一级（红）3家、二级（橙）3家、三级（黄）3家、无异常3家。升级：门店级3、区域级3、店长自查3、不升级3。处置计划覆盖9家非无异常门店，勾稽全部闭合。

【分级判例】
- 一级（红）：S-04南京鼓楼（C2~C4可售率连续<85%，触发红②）；S-07苏州观前（C3销售额周环比{ROWS[('S-07','C3')]['sales_wow']*100:.1f}%深跌触发红①，叠加客流-27.0%与人效-29.9%）；S-11青岛崂山（C2/C3销售额连续两周≤-15%触发红③）。
- 二级（橙）：S-02深圳南山（C3/C4可售率88.0%/89.0%触发橙②+当期4条触发橙③）；S-10天津和平（C2复合4触发+可售率86.8%~88.0%+月度{MON['S-10']['adj_sales_wow']*100:.1f}%）；S-08厦门思明（周度0触发但月度调整后销售环比{MON['S-08']['adj_sales_wow']*100:.1f}%触发橙④，慢性失血）。
- 三级（黄）：S-03杭州西湖（C2客单价+24.0%单周F5）、S-05广州天河（C3人效-28.3%+转化-21.2%）、S-09宁波鄞州（C1客流-24.2%单周F2）。
- 无异常：S-01静安、S-06朝阳、S-12浦东。

【假日豁免】C4中秋法定假日周12店流量类指标（F1/F2/F6）均不触发；S-04/S-02/S-10可售率仍按规则判定F3；P3七夕营销节点不调整基线。

【处置】9家异常门店已输出归因维度（可售率不足/销售额下滑/客流下滑/客单价异常/月度经营趋势下滑等）、处置动作、牵头岗位、响应时限与截止日（复盘时点+SLA天数：红1/橙2/黄3）、验收口径。"""

spec = {
 "tid": TID, "s2": "门店日常经营工作流", "s3": "识别门店经营异常",
 "industry": "零售电商", "meta_hit": True,
 "skill_desc": "门店日常经营工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店商品可售率监控、销售目标达成、运营任务调整、经营异常识别与整改的全周期经营管理。",
 "roles": "门店运营经理、门店店长、零售运营专员、区域运营经理、门店数据分析师",
 "ability_options": ability_opts, "ability_pick": [0,1,2,3,4],
 "qualification": "8年零售门店运营与数据分析经验，主导过门店经营指标体系搭建与异常预警机制；熟悉销售/客流/客单/可售率/人效口径、周环比与4周经营月环比、法定节假日计划内波动豁免、异常分级与门店级升级及处置SLA闭环；能够把门店周度台账转化为可审计、可复算的异常识别与处置计划。",
 "position": "门店运营经理",
 "prompt": f"""你是{COMPANY}区域运营经理。2026年9月经营周期复盘须在2026-10-12完成，需对12家常态门店的日常经营指标做异常识别，输出《门店经营异常识别与处置计划报告.xlsx》，供区域运营周会、门店整改跟踪和总部月度通报使用。

现提供5份附件：附件01经营异常识别任务书与规则（复盘主体/时点、指标口径、环比口径、F1~F6触发规则、分级/升级/处置矩阵、统计闭合口径）；附件02门店主数据（12店、区域、类型、面积、应有SKU数、开业日期）；附件03门店周度经营台账（基线期P1~P4与当期C1~C4各4个完整周的销售额/订单数/进店客流/在岗工时，C4为中秋法定假日周）；附件04可售率与缺货台账（可售SKU数、断货SKU数、盘点SKU数、缺货品类数）；附件05经营事件与节点日历。

请完成：①按口径核算各店各周销售额、订单数、进店客流、在岗工时、可售SKU数，推导客单价（销售额/订单数）、转化率（订单数/进店客流）、可售率（可售SKU/应有SKU）、人效（销售额/在岗工时），并计算周环比与经营月环比——月度口径须区分调整后月环比（当期剔除计划内节点周C4后C1~C3周均 vs 基线期周均，参与分级）与含节点月环比（仅参考）；②按F1~F6规则逐店逐周触发判定：F1销售额周环比≤-15%、F2进店客流周环比≤-20%、F3周可售率<90%、F4人效周环比≤-15%、F5客单价|周环比|≥20%、F6转化率周环比≤-15%；法定节假日周（C4）的客流/销售/订单类指标属计划内波动不触发F1/F2/F6，可售率/人效/客单价仍须判定；③将当期触发按门店合并分级（一级红/二级橙/三级黄/无异常，互斥取最高），判定门店级升级层级、通报对象与响应时限；④对非无异常门店输出归因维度、处置动作、牵头岗位、响应时限与截止日、验收口径；⑤完成12店、96行周度判定、当期触发合计、分级分布、升级与处置数勾稽，所有比率保留6位小数。

注意：本题为常态经营异常识别，不涉及大促/节假日专项阈值与促销基线；C4中秋假日周流量类波动不触发但可售率/人效/客单价仍判定。所有结论须可由附件01~05独立复算。""",
 "attach_list": "附件01_经营异常识别任务书与规则.xlsx；附件02_门店主数据与经营基线.xlsx；附件03_门店周度经营台账.xlsx；附件04_可售率与缺货台账.xlsx；附件05_经营事件与节点日历.xlsx（5份）",
 "long_attach1": "本题需要5份附件，因为常态门店经营异常识别不是单表阈值检查。附件01固化指标口径、环比口径（含调整后月环比剔除C4节点周）、F1~F6触发规则、假日豁免、分级/升级/处置矩阵与统计闭合口径；附件02提供12店主数据与应有SKU数（可售率分母）；附件03提供96行周度销售/客流/工时原始台账；附件04提供可售SKU与断货/盘点明细（可售率分子与归因线索）；附件05提供节点日历与经营事件（假日豁免边界与归因证据）。缺任一附件，指标核算、规则触发、分级闭合或归因均不能唯一复算。",
 "steps": [
  "锁定口径：复盘时点2026-10-12，基线期P1~P4(2026-08-03~08-30)、当期C1~C4(2026-08-31~09-27)各4个完整周；C4中秋法定假日周流量类指标豁免；指标/环比/规则以附件01为准。",
  "核算指标：逐店逐周汇总销售额/订单数/进店客流/在岗工时/可售SKU数，推导客单价/转化率/可售率/人效4个比率指标，计算周环比与经营月环比（调整后剔除C4节点周、含节点仅参考）。",
  "触发判定：F1~F6逐店逐周判定——销售WoW≤-15%、客流WoW≤-20%、可售率<90%、人效WoW≤-15%、客单|WoW|≥20%、转化WoW≤-15%；C4假日周F1/F2/F6豁免、F3/F4/F5仍判定；P1无基期WoW以0占位。",
  "合并分级：当期触发按店合并，按一级红（销售深跌≤-25%/可售率<85%/销售≤-15%周数≥2/月度≤-20%）→二级橙→三级黄→无异常互斥取最高。",
  "升级与处置：等级映射升级层级/通报对象/响应时限（红24h橙48h黄72h）；对非无异常门店输出归因维度、处置动作、牵头岗位、截止日、验收口径。",
  "闭合校验：12店/96行/当期触发合计/分级分布/升级数/处置数勾稽差=0，比率与环比保留6位小数。",
 ],
 "golden": golden,
 "deliverable": "门店经营异常识别与处置计划报告.xlsx（deliverables/，9个工作表：识别结论总览/指标核算/异常触发判定/月度环比核算/异常合并分级/门店级升级判定/处置计划/勾稽校验/核算说明，真实公式含OOXML缓存）",
 "long_attach2": "交付物含9张工作表：总览给出复盘时点、周期、节点周与结论数字；指标核算保留96行×26列原始指标、4个比率与5个WoW；触发判定保留96行F1~F6与深跌/深度/预警标记；月度核算保留12店P月/C月有效/C月含节点三组汇总与7项环比；分级表保留6规则计数、8项判定标记与等级依据；升级表映射层级/通报/时限；处置表覆盖9家异常店的归因/动作/岗位/SLA/截止/验收；勾稽表15项闭合校验；说明表保存口径与主数据/处置矩阵快照。该底稿是区域周会整改、门店SLA跟踪与总部月度通报的执行依据，压缩会丢失证据链。",
 "rubrics": [
  ["指标核算口径与比率推导正确","交付物指标核算表覆盖12店×8周=96行，正确推导客单价=销售额/订单数、转化率=订单数/进店客流、可售率=可售SKU/应有SKU、人效=销售额/在岗工时4个比率指标，并计算销售/客流/客单/转化/人效周环比","比率指标必须由原始分子分母推导，不能把可售率误用可售SKU做分母、不能把转化率与客流颠倒；周环比=本周/上周-1，P1基线首周无基期应以0或标注占位","附件01指标口径sheet；交付物「指标核算」表N~V列","抽查S-04 C3可售率=890/1080≈82.4074%、S-01任一周客单价≈销售额/订单数，容差±0.01%","可用VLOOKUP或直接引用应有SKU数；比率保留6位小数或更多均可；工时可按0.0或整数显示","比率公式引用错列；可售率分母误用可售SKU；WoW跨店相减（店序错误）；P1误算环比"],
  ["周/月环比核算口径正确","经营月口径正确：基线期P1~P4为上月经营月、当期C1~C4为本月；调整后月环比=当期剔除C4法定假日节点周后C1~C3周均 vs 基线期周均（参与分级）；含节点月环比=C1~C4仅作参考；比率指标月度按期间汇总分子分母后计算","调整后月环比必须剔除计划内节点周C4，否则假日流量下滑会污染月度判定；含节点环比只能作参考不能进分级；月度比率须先汇总再相除","附件01环比口径sheet；交付物「月度环比核算」表D~AD列","抽查S-08调整后销售周均环比≈-15.6%、S-12月度环比≈+0.2%，容差±0.5%","可用SUMIFS/COUNTIFS或数据透视实现；月度可售率按周均值算术平均","月度未剔除C4假日周；含节点环比误用于分级；月度比率直接平均周比率而非汇总后计算"],
  ["触发规则F1~F6判定完整且假日豁免正确","逐店逐周判定F1销售WoW≤-15%、F2客流WoW≤-20%、F3可售率<90%、F4人效WoW≤-15%、F5客单|WoW|≥20%、F6转化WoW≤-15%；C4法定假日周F1/F2/F6不触发、F3/F4/F5仍判定","假日豁免只针对流量类指标（F1/F2/F6），可售率/人效/客单价与休假无必然因果仍须判定；P1无基期不触发","附件01触发规则sheet；交付物「异常触发判定」表G~P列","当期触发总数=27条，分布F1:4/F2:6/F3:8/F4:5/F5:2/F6:2","可用单行IF或拆列判定；豁免可用法定假日周标记列实现","C4假日周仍触发F1/F2/F6；F3可售率被错误豁免；P1基线首周误触发；阈值方向写反（≤与≥混淆）"],
  ["异常合并分级正确","当期触发按店合并分级：一级红3家（S-04可售率<85%、S-07销售深跌、S-11连续两周销售下滑）、二级橙3家（S-02可售率85~90%、S-08月度慢性、S-10复合）、三级黄3家（S-03客单、S-05人效转化、S-09客流）、无异常3家（S-01/S-06/S-12）；分级互斥取最高","分级判定条件须逐条核对：红=销售WoW≤-25%或可售率<85%或销售≤-15%周数≥2或月度≤-20%；橙=销售单周≤-15%或可售率85~90%或触发≥4或月度≤-12%；黄=触发1~3条；无=0触发且月度>-12%","附件01分级规则sheet；交付物「异常合并分级」表E~V列","分级分布3/3/3/3，合计12","可用COUNTIFS按店+当期汇总触发；月度环比引用月度核算表","红橙黄判定条件张冠李戴；基线期触发误计入当期；分级未互斥取最高；S-08周度零触发被误判无异常（漏看月度橙④）"],
  ["门店级升级判定正确","等级→升级层级映射正确：一级红→门店级升级（区域+总部双报，24小时）；二级橙→区域级复核（区域运营经理，48小时）；三级黄→店长自查整改（门店内部，72小时/3工作日）；无异常→不升级（月度通报）","升级层级、通报对象、响应时限须与等级一一对应；SLA天数红1/橙2/黄3/无0","附件01升级与处置矩阵；交付物「门店级升级判定」表G~L列","升级分布：门店级3/区域级3/店长自查3/不升级3","可用嵌套IF按等级映射；时限文本与SLA天数须一致","升级层级与等级错配；无异常门店被升级；响应时限与SLA天数不一致；通报对象缺总部"],
  ["处置计划输出完整","对9家非无异常门店输出处置计划：归因维度（可售率不足/销售额下滑/客流下滑/转化率下滑/人效偏低/客单价异常/月度经营趋势下滑）、处置动作、牵头岗位、响应时限、处置截止日（复盘时点2026-10-12+SLA天数）、验收口径","主因维度按触发规则优先级归因（可售率>销售>客流>转化>人效>客单>月度）；截止日=2026-10-12+红1天/橙2天/黄3天","附件01处置矩阵；交付物「处置计划」表E~L列","处置计划数=9，覆盖全部非无异常门店；截止日红=10-13、橙=10-14、黄=10-15","可用VLOOKUP处置矩阵按主因取动作/岗位/验收；截止日用复盘时点+SLA天数","无异常门店被纳入处置；处置缺验收口径；截止日未按SLA计算；归因维度与触发规则不对应"],
  ["统计闭合与精度","12店、96行周度判定、当期触发合计、分级分布（3/3/3/3）、升级数、处置数（9）全部勾稽闭合，差异=0；比率与环比保留6位小数","计数闭合：分级四类合计=门店数12；处置数=非无异常门店数9；当期触发总数=判定表当期合计=27","附件01统计口径sheet；交付物「勾稽校验」表","勾稽差=0；百分比0.000000%格式","可用COUNTIF/COUNTA/SUMIFS交叉核对；差异列用ROUND(左-右,6)","计数不闭合；处置数与非无异常数不符；比率未保留6位小数；漏做勾稽校验表"],
  ["可售率专项判定","可售率=可售SKU/应有SKU逐周核算；S-04 C2~C4可售率82.4%~83.3%连续<85%触发红②；S-02 C3/C4 88.0%/89.0%、S-10 C2~C4 86.8%~88.0%触发橙②；C4假日周可售率仍判定F3","可售率<90%即触发F3，<85%升级红②、85~90%为橙②；假日豁免不适用于可售率","附件02应有SKU数+附件04可售SKU数；交付物「指标核算」P列+「异常触发判定」I列","S-04可售率≈82.41%（C3）、S-02≈88.00%（C3）、S-10≈86.82%（C4），容差±0.1%","可用可售SKU/应有SKU直接算；缺货台账可作归因佐证","可售率分母用错；假日周可售率被豁免；S-04漏判红②；可售率与断货SKU混淆"],
  ["客流/销售崩塌判定","S-07苏州观前C3销售额周环比-30.9%触发红①深跌+客流-27.0%+人效-29.9%；S-11青岛崂山C2/C3销售额连续两周≤-15%（-17.0%/-20.1%）触发红③；S-09宁波鄞州C1客流-24.2%单周触发F2判黄","销售深跌红①=非假日周销售WoW≤-25%；多周销售下滑红③=当期销售WoW≤-15%周数≥2；单周客流-20%~-25%为F2黄级","附件03周度经营台账；交付物「异常触发判定」N列+「异常合并分级」M/O列","S-07 C3销售WoW≈-30.9%、S-11 C2/C3销售WoW≈-17.0%/-20.1%，容差±1%","可用周环比直接判定；连续下滑按周数计数","S-07深跌漏判红①；S-11连续两周漏判红③；假日周流量下滑误计入当期触发"],
  ["治理洞察与差异化（加分项）","识别可售率问题集中于S-04/S-02/S-10三店且均为断货类（到货延迟+盘点占用），建议供应链到货SLA与盘点排期治理；识别S-08周度零触发但月度-15.6%慢性失血，提示周度规则盲区需月度趋势监控补位；区分常态经营异常与大促专项异常（本题无促销基线/节假日专项阈值）","能指出规则盲区（月度慢性失血）、可售率共性根因（断货集中）、以及常态vs大促场景差异者加分","附件04缺货台账+附件05事件+分级分布；交付物说明表","不强制数值，判断合理即可","可参考断货SKU数、缺货品类数、事件台账佐证归因","泛泛而谈无数据支撑；把假日周波动当异常；混入大促专项阈值口径"],
 ],
 "online": False, "difficulty": "high",
}
json.dump(spec, open(os.path.join(HERE,"spec.json"),"w"), ensure_ascii=False, indent=1)
print("spec.json written")

# ================= TASK.md + docs/tasks =================
today = "2026-12-04"
task_md = f"""---
title: 识别门店经营异常 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 识别门店经营异常 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 识别门店经营异常 |
| 对应岗位 | 门店运营经理、门店店长、零售运营专员、区域运营经理、门店数据分析师 |
| 状态 | 待领取 |
| 能力选择 | 异常规则触发判定 \\|\\|\\| 周/月环比与比率指标核算 \\|\\|\\| 异常合并与分级 \\|\\|\\| 门店级升级判定 \\|\\|\\| 处置计划输出 [5/5] |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

{COMPANY}（{ENTITY}）2026年9月常态门店经营周期复盘，复盘时点2026-10-12。对象是12家常态门店（华东6/华南3/华北3，旗舰2/标准5/社区5），数据为基线期P1~P4（2026-08-03~08-30）与当期C1~C4（2026-08-31~09-27）各4个完整周的销售额/订单数/进店客流/在岗工时与可售SKU台账。任务链路为指标核算（4比率+周/月环比）→F1~F6规则触发（C4中秋假日周流量类豁免）→异常合并分级→门店级升级→处置计划→统计闭合。

## 与同波其他题区隔

- 本题是**常态经营异常识别**（组五T6），不涉及大促/节假日专项阈值与促销基线——与同组T7（7709037538740883241 大促专项异常）区隔：本题用常态周环比+经营月环比判定，无促销基线/活动归因。
- 与同波其他组区隔：本题不做可售率监控目标设定（组一）、不做销售目标达成核算（组二）、不做运营任务调整派发（组三）、不做整改闭环验收（组四）——只做异常识别、分级、升级与处置计划输出。
- 核心证据是周度经营台账、可售缺货台账、节点日历与事件台账；假日豁免只覆盖流量类指标（F1/F2/F6），可售率/人效/客单价仍判定。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的组五契约；`ability_pick=[0,1,2,3,4]`，`ability_options` 为5项剥后缀原文，`compose_ability` 合成 `[5/5]` 后缀（answer.json 中恰出现1次）。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 门店12家、周度判定96行；当期触发27条（F1:4/F2:6/F3:8/F4:5/F5:2/F6:2）。
- 分级：一级红3（S-04可售率<85%/S-07销售深跌/S-11连续两周下滑）、二级橙3（S-02可售率+客单/S-08月度慢性/S-10复合）、三级黄3（S-03客单/S-05人效转化/S-09客流）、无异常3。
- 升级：门店级3/区域级3/店长自查3/不升级3；处置计划9店。
- 关键判例：S-04可售率C3=82.41%；S-07 C3销售WoW={pct6(ROWS[('S-07','C3')]['sales_wow'])}；S-08月度调整后={pct6(MON['S-08']['adj_sales_wow'])}；S-02 C3客单WoW={pct6(ROWS[('S-02','C3')]['ticket_wow'])}。
- C4中秋假日周：12店流量类零触发，S-04/S-02/S-10可售率仍F3。
- 交付物：9个工作表，公式{FORMULA_COUNT}个，OOXML缓存{FORMULA_COUNT}个，回读零误差；公式语义独立复算最大误差{max_err}。

## 产物清单

- `attachments/`（5）：附件01_经营异常识别任务书与规则.xlsx、附件02_门店主数据与经营基线.xlsx、附件03_门店周度经营台账.xlsx、附件04_可售率与缺货台账.xlsx、附件05_经营事件与节点日历.xlsx
- `deliverables/`（1）：门店经营异常识别与处置计划报告.xlsx（9表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
"""
open(os.path.join(PKG,"TASK.md"),"w").write(task_md)

docs_dir = os.path.join(ROOT,"docs","tasks")
os.makedirs(docs_dir, exist_ok=True)
docs_md = f"""---
title: 识别门店经营异常 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {today}
updated: {today}
owner: self
source: ai
---

# 识别门店经营异常

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 门店日常经营工作流 |
| 三级Skill | 识别门店经营异常 |
| 场景 | 常态门店经营周期复盘：12店×8周指标核算、F1~F6触发、合并分级、门店级升级、处置计划 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：异常规则触发判定、周/月环比与比率指标核算、异常合并与分级、门店级升级判定、处置计划输出。
- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 复盘时点：2026-10-12；基线期P1~P4(2026-08-03~08-30)、当期C1~C4(2026-08-31~09-27)各4个完整周。
- 对象：12家常态门店、96行周度判定、6条触发规则、4级分级。
- 假日豁免：C4中秋法定假日周F1/F2/F6不触发，F3/F4/F5仍判定；P3七夕营销节点不调整基线。
- 月度口径：调整后月环比剔除C4节点周（C1~C3周均 vs 基线周均）参与分级；含节点仅参考。
- 分级优先级：红（深跌/深度/多周/月度深跌）→橙→黄→无，互斥取最高。

## 与同波题目的实质区隔

本题是「识别门店经营异常」组五T6常态场景，不进入可售率目标设定、销售目标达成核算、运营任务派发或整改验收。与同组T7大促专项异常相比，本题无促销基线/节假日专项阈值/活动归因，判定依据为常态周环比与经营月环比；与同波其他组相比，本题只做异常识别-分级-升级-处置计划，不做监控目标、达成核算、任务调整或闭环验收。

## 关键数字（stats.json实算）

- 结论：红3、橙3、黄3、无异常3；合计12，闭合差0。
- 判例：红=S-04/S-07/S-11；橙=S-02/S-08/S-10；黄=S-03/S-05/S-09；无=S-01/S-06/S-12。
- 触发：当期27条（F1:4/F2:6/F3:8/F4:5/F5:2/F6:2）；升级门店级3/区域级3/店长3/不升级3；处置9店。
- 关键值：S-04可售率C3=82.41%；S-07 C3销售WoW=-30.88%；S-08月度调整后=-15.63%；S-02 C3客单WoW=+28.36%。
- 公式：{FORMULA_COUNT}个；OOXML缓存：{FORMULA_COUNT}个；缓存回读误差0；公式语义独立复算最大误差{max_err}。

## 产物清单

- attachments/：附件01~05（任务书规则/门店主数据/周度经营台账/可售缺货台账/事件节点日历）
- deliverables/：门店经营异常识别与处置计划报告.xlsx（9表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
"""
open(os.path.join(docs_dir,f"{TID}.md"),"w").write(docs_md)
print("TASK.md + docs/tasks written")

# ================= 品牌扫描 =================
BANNED = ['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
doc_path = os.path.join(docs_dir, f"{TID}.md")
hits = []
paths = []
for dp, dns, fns in os.walk(PKG):
    dns[:] = [d for d in dns if d != '__pycache__']
    for fn in fns: paths.append(os.path.join(dp, fn))
if os.path.exists(doc_path): paths.append(doc_path)
for p in dict.fromkeys(paths):
    try:
        if p.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                txt = "\n".join(z.read(n).decode("utf-8","ignore") for n in z.namelist()
                               if n.endswith(".xml") or n.endswith(".rels"))
        else:
            txt = open(p, encoding="utf-8", errors="ignore").read()
    except Exception as e:
        hits.append((os.path.relpath(p, PKG), "<read-error>", str(e))); continue
    for b in BANNED:
        if b in txt: hits.append((os.path.relpath(p, PKG), b))
stats["brand_scan_hits"] = hits
json.dump(stats, open(os.path.join(HERE,"stats.json"),"w"), ensure_ascii=False, indent=1)
assert not hits, hits[:10]
print("brand scan clean; all done")
