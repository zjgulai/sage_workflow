#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037526643855123 黑五冻结期退换货政策错误紧急热修发布。"""
import json, os, re, sys, zipfile, xml.etree.ElementTree as ET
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

TID = "7709037526643855123"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
DETECTED_AT = datetime(2026, 11, 27, 9, 20)
DECISION_AT = datetime(2026, 11, 27, 10, 0)
FREEZE_START = datetime(2026, 11, 26, 0, 0)
FREEZE_END = datetime(2026, 11, 30, 23, 59)
EVIDENCE_START = datetime(2026, 11, 27, 0, 0)
TARGET_POLICY = "RP-2026-BF-v7"
ADMISSION_IMPACT_MIN = 5
APPROVAL_MAX_AGE_MIN = 60
CANARY_MAX = Decimal("0.05")
ROLLBACK_MAX_MIN = 15
MONITOR_MIN = 3
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dtm(s): return datetime.strptime(s, "%Y-%m-%d %H:%M")
def pct6(x): return f"{float(x)*100:.6f}%"
def xserial(x): return round(float(to_excel(x)),10)
def yn(x): return "是" if x else "否"

# 发布单元主数据。金额输入为订单数、平均订单金额、风险费率；金额结果一律由Decimal实算。
ENTRY_ROWS = [
 dict(id="K-01",title="帮助中心退换货政策主条目",tier="核心服务面",channel="帮助中心",lang_scope="中英西",customer=True,severity="S0",current="KB-RX-118-v6",target="KB-RX-118-v7-hotfix.1",orders=4200,avg="305.00",rate="0.075",approved_at="2026-11-27 09:32",business=True,risk=True,source=TARGET_POLICY,citations=3,fact_owner=True,canary="0.05",rto=10,metrics=4,oncall=True,req_lang=3,app_lang=3,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-02",title="在线客服退换货快捷回复",tier="核心服务面",channel="在线客服",lang_scope="中英西",customer=True,severity="S0",current="KB-RX-201-v6",target="KB-RX-201-v7-hotfix.1",orders=2100,avg="298.00",rate="0.075",approved_at="2026-11-27 09:35",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=9,metrics=4,oncall=True,req_lang=3,app_lang=3,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-03",title="聊天机器人退换货意图答案",tier="核心服务面",channel="聊天机器人",lang_scope="中英西",customer=True,severity="S0",current="KB-RX-305-v6",target="KB-RX-305-v7-hotfix.1",orders=980,avg="315.00",rate="0.075",approved_at="2026-11-27 09:36",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=8,metrics=4,oncall=True,req_lang=3,app_lang=3,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-04",title="电话客服退换货口径卡",tier="核心服务面",channel="电话客服",lang_scope="中英",customer=True,severity="S1",current="KB-RX-412-v6",target="KB-RX-412-v7-hotfix.1",orders=640,avg="282.00",rate="0.075",approved_at="2026-11-27 09:38",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=11,metrics=3,oncall=True,req_lang=2,app_lang=2,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-05",title="邮件工单退换货模板",tier="核心服务面",channel="邮件工单",lang_scope="中英",customer=True,severity="S1",current="KB-RX-518-v6",target="KB-RX-518-v7-hotfix.1",orders=420,avg="286.00",rate="0.075",approved_at="2026-11-27 09:39",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=2,app_lang=2,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-06",title="社媒私信退换货快捷回复",tier="扩散服务面",channel="社媒私信",lang_scope="中英西",customer=True,severity="S1",current="KB-RX-620-v6",target="KB-RX-620-v7-hotfix.1",orders=320,avg="274.00",rate="0.075",approved_at="2026-11-27 09:42",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=3,app_lang=3,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-07",title="售后工单换货说明",tier="扩散服务面",channel="售后工单",lang_scope="中英",customer=True,severity="S1",current="KB-RX-722-v6",target="KB-RX-722-v7-hotfix.1",orders=260,avg="270.00",rate="0.075",approved_at="2026-11-27 09:44",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=13,metrics=3,oncall=True,req_lang=2,app_lang=2,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-08",title="英文邮件退换货模板",tier="扩散服务面",channel="邮件工单",lang_scope="英文",customer=True,severity="S1",current="KB-RX-824-v6",target="KB-RX-824-v7-hotfix.1",orders=210,avg="268.00",rate="0.075",approved_at="2026-11-27 09:40",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=25,metrics=2,oncall=True,req_lang=1,app_lang=1,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=False,checksum=True),
 dict(id="K-09",title="西语帮助中心退换货FAQ",tier="扩散服务面",channel="帮助中心",lang_scope="西语",customer=True,severity="S1",current="KB-RX-926-v6",target="KB-RX-926-v7-hotfix.1",orders=180,avg="262.00",rate="0.075",approved_at="2026-11-27 09:41",business=True,risk=False,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=1,app_lang=1,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-10",title="黑五价保政策FAQ",tier="扩散服务面",channel="帮助中心",lang_scope="中英",customer=True,severity="S2",current="KB-PG-104-v3",target="KB-PG-104-v4",orders=120,avg="245.00",rate="0.05",approved_at="2026-11-27 09:45",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=2,app_lang=2,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-11",title="尺码换货FAQ",tier="扩散服务面",channel="帮助中心",lang_scope="中文",customer=True,severity="S2",current="KB-SZ-206-v3",target="KB-SZ-206-v4",orders=100,avg="248.00",rate="0.05",approved_at="2026-11-27 09:46",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=1,app_lang=1,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-12",title="退款到账时间FAQ",tier="扩散服务面",channel="帮助中心",lang_scope="中英西",customer=True,severity="S1",current="KB-RF-301-v6",target="KB-RF-301-v7-hotfix.1",orders=300,avg="286.00",rate="0.075",approved_at="2026-11-27 09:47",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=3,app_lang=3,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-13",title="物流延迟解释话术",tier="扩散服务面",channel="在线客服",lang_scope="中英西",customer=True,severity="S2",current="KB-LG-402-v3",target="KB-LG-402-v4",orders=90,avg="242.00",rate="0.05",approved_at="2026-11-27 09:48",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=3,app_lang=3,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-14",title="质量问题退换货指引",tier="扩散服务面",channel="售后工单",lang_scope="中英",customer=True,severity="S1",current="KB-QA-511-v6",target="KB-QA-511-v7-hotfix.1",orders=170,avg="292.00",rate="0.075",approved_at="2026-11-27 09:49",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=13,metrics=3,oncall=True,req_lang=2,app_lang=2,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-15",title="英文质量保证退换条目",tier="扩散服务面",channel="帮助中心",lang_scope="英文",customer=True,severity="S1",current="KB-QA-617-v5",target="KB-QA-617-v7-hotfix.1",orders=150,avg="278.00",rate="0.075",approved_at="2026-11-27 09:50",business=True,risk=True,source="RP-2026-BF-v5",citations=1,fact_owner=False,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=1,app_lang=1,terminology=False,human=False,change_ticket=True,diff=False,operator=False,approver=True,rollback_link=True,checksum=True),
 dict(id="K-16",title="西语保修政策条目",tier="扩散服务面",channel="帮助中心",lang_scope="西语",customer=True,severity="S1",current="KB-WT-709-v6",target="KB-WT-709-v7-hotfix.1",orders=130,avg="285.00",rate="0.075",approved_at="2026-11-27 09:51",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=1,app_lang=1,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-17",title="内部升级SOP",tier="内部支撑",channel="内部知识库",lang_scope="中文",customer=False,severity="S2",current="KB-IN-801-v3",target="KB-IN-801-v4",orders=60,avg="240.00",rate="0.05",approved_at="2026-11-27 09:52",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=1,app_lang=1,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-18",title="婴儿推车配件更换指引",tier="扩散服务面",channel="帮助中心",lang_scope="中文",customer=True,severity="S2",current="KB-PT-902-v3",target="KB-PT-902-v4",orders=75,avg="238.00",rate="0.05",approved_at="2026-11-27 09:53",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=1,app_lang=1,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-19",title="机器人高频退换意图答案",tier="核心服务面",channel="聊天机器人",lang_scope="中英西",customer=True,severity="S1",current="KB-RX-991-v6",target="KB-RX-991-v7-hotfix.1",orders=190,avg="270.00",rate="0.075",approved_at="2026-11-27 08:35",business=True,risk=True,source=TARGET_POLICY,citations=2,fact_owner=True,canary="0.05",rto=10,metrics=4,oncall=True,req_lang=3,app_lang=3,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
 dict(id="K-20",title="旧版退货政策条目",tier="核心服务面",channel="帮助中心",lang_scope="中英",customer=True,severity="S1",current="KB-RX-998-v4",target="KB-RX-998-v7-hotfix.1",orders=95,avg="265.00",rate="0.075",approved_at="2026-11-27 09:54",business=True,risk=True,source="RP-2026-BF-v4",citations=2,fact_owner=True,canary="0.05",rto=12,metrics=3,oncall=True,req_lang=2,app_lang=2,terminology=True,human=True,change_ticket=True,diff=True,operator=True,approver=True,rollback_link=True,checksum=True),
]

# 证据台账：evidence, entry, time, channel, type, weight, severity, status
EVIDENCE_ROWS = [
 ("E-001","K-01","2026-11-27 00:38","在线客服","政策错误",24,"S0","有效"),
 ("E-002","K-01","2026-11-27 01:10","电话客服","政策错误",18,"S0","有效"),
 ("E-003","K-01","2026-11-27 02:05","社媒私信","政策错误",15,"S0","有效"),
 ("E-004","K-02","2026-11-27 00:44","邮件工单","政策错误",16,"S0","有效"),
 ("E-005","K-02","2026-11-27 03:30","在线客服","政策错误",12,"S0","有效"),
 ("E-006","K-03","2026-11-27 01:18","聊天机器人","政策错误",14,"S0","有效"),
 ("E-007","K-03","2026-11-27 04:10","社媒私信","政策错误",10,"S0","有效"),
 ("E-008","K-04","2026-11-27 02:20","电话客服","引用错误",12,"S1","有效"),
 ("E-009","K-05","2026-11-27 02:35","邮件工单","引用错误",8,"S1","有效"),
 ("E-010","K-06","2026-11-27 03:00","社媒私信","引用错误",7,"S1","有效"),
 ("E-011","K-07","2026-11-27 03:15","售后工单","引用错误",7,"S1","有效"),
 ("E-012","K-08","2026-11-27 03:40","邮件工单","引用错误",6,"S1","有效"),
 ("E-013","K-09","2026-11-27 04:05","帮助中心","引用错误",6,"S1","有效"),
 ("E-014","K-10","2026-11-27 05:00","在线客服","咨询量增加",4,"S2","有效"),
 ("E-015","K-11","2026-11-27 05:20","在线客服","咨询量增加",3,"S2","有效"),
 ("E-016","K-12","2026-11-27 05:40","在线客服","政策关联误引",8,"S1","有效"),
 ("E-017","K-13","2026-11-27 06:10","电话客服","咨询量增加",3,"S2","有效"),
 ("E-018","K-14","2026-11-27 06:20","售后工单","政策关联误引",5,"S1","有效"),
 ("E-019","K-15","2026-11-27 06:40","邮件工单","政策关联误引",5,"S1","有效"),
 ("E-020","K-16","2026-11-27 07:00","在线客服","政策关联误引",5,"S1","有效"),
 ("E-021","K-17","2026-11-27 07:15","内部知识库","内部升级",2,"S2","有效"),
 ("E-022","K-18","2026-11-27 07:30","在线客服","咨询量增加",2,"S2","有效"),
 ("E-023","K-19","2026-11-27 08:00","聊天机器人","引用错误",9,"S1","有效"),
 ("E-024","K-20","2026-11-27 08:10","帮助中心","政策错误",10,"S1","有效"),
 ("E-025","K-01","2026-11-27 01:15","在线客服","政策错误",6,"S0","重复"),
 ("E-026","K-02","2026-11-26 23:40","邮件工单","政策错误",7,"S0","有效"),
 ("E-027","K-08","2026-11-27 04:00","邮件工单","引用错误",5,"S1","撤回"),
 ("E-028","K-14","2026-11-26 22:50","售后工单","政策关联误引",4,"S1","有效"),
 ("E-029","K-19","2026-11-27 08:15","聊天机器人","引用错误",4,"S1","重复"),
]

# 硬阻断事件：event, entry, type, status, start, evidence
BLOCKER_ROWS = [
 ("B-001","K-16","法务红线冲突","进行中","2026-11-27 09:05","西语保修表述与适用法律保留条款冲突，法务要求先阻断"),
 ("B-002","K-16","译文含义冲突","未解除","2026-11-27 09:12","西语译文将可退含义收窄为仅可换，语义冲突未解除"),
 ("B-003","K-20","回滚演练失败","进行中","2026-11-27 09:18","旧版条目快照缺失，预发布回滚演练未通过"),
 ("B-004","K-20","发布权限锁定","未解除","2026-11-27 09:24","发布权限仍被冻结期控制平面锁定，解锁证据未回传"),
]
BLOCKER_TYPES = ["法务红线冲突","回滚演练失败","译文含义冲突","发布权限锁定"]
GATES = [
 ("G1","紧急热修准入","用户可见、有效证据权重≥5且至少1条政策错误/引用错误/政策关联误引证据"),
 ("G2","冻结期例外合规","业务与风控合规双批准齐全，审批年龄≤60分钟"),
 ("G3","内容正确性溯源","政策源版本=RP-2026-BF-v7，引用≥2且事实负责人已确认"),
 ("G4","灰度发布与回滚预案","初始灰度≤5%、回滚RTO≤15分钟、监测指标≥3且值班owner就绪"),
 ("G5","多语言门槛","已审语言数覆盖需审语言数，术语一致且经人工复核"),
 ("G6","变更日志追溯","变更工单、diff、操作人、审批人、回滚链接和校验和六项齐全"),
]
RESULT_ORDER = ["立即热修发布","灰度观察发布","常规窗口转排期","门槛补正复审","发布阻断"]
RELEASE_ORDER = ["立即热修发布","灰度观察发布"]
ACTION = {
 "立即热修发布":"立即进入5%灰度；30分钟复核核心指标后升至25%，并保留一键回滚",
 "灰度观察发布":"跟随第二波25%灰度；60分钟观察无异常后进入全量候选",
 "常规窗口转排期":"冻结期不发布；转入黑五后常规版本窗口并保留证据链",
 "门槛补正复审":"45分钟内补齐未通过门槛证据；复审前不得发布",
 "发布阻断":"立即锁定发布权限，启动回滚演练复核与法务/译文阻断解除",
}
OWNER = {
 "立即热修发布":"客服知识运营专员",
 "灰度观察发布":"知识库管理员",
 "常规窗口转排期":"客服知识运营专员",
 "门槛补正复审":"客服质检专员",
 "发布阻断":"客服中心总监",
}
SLA_MIN = {"立即热修发布":30,"灰度观察发布":60,"门槛补正复审":45,"常规窗口转排期":480,"发布阻断":20}
PRIORITY = {"发布阻断":1,"立即热修发布":2,"门槛补正复审":3,"灰度观察发布":4,"常规窗口转排期":5}
ADMISSION_TYPES = {"政策错误","引用错误","政策关联误引"}

EVIDENCE = []
for case, eid, ts, channel, typ, weight, severity, status in EVIDENCE_ROWS:
    t0 = dtm(ts)
    in_window = EVIDENCE_START <= t0 <= DECISION_AT
    active = status == "有效" and in_window
    admission = 1 if active and typ in ADMISSION_TYPES else 0
    EVIDENCE.append(dict(case=case,entry=eid,time=t0,channel=channel,type=typ,weight=weight,
                         severity=severity,status=status,in_window=in_window,active=active,
                         active_weight=weight if active else 0,high_active=1 if active and severity in ("S0","S1") else 0,
                         s0_active=1 if active and severity == "S0" else 0,admission=admission,
                         exclude_reason="计入" if active else ("状态排除" if status != "有效" else "窗口外排除")))

def blocker_count(eid, typ):
    return sum(1 for b in BLOCKER_ROWS if b[1] == eid and b[2] == typ)

ENTRIES = {}
for raw in ENTRY_ROWS:
    e = dict(raw)
    eid = e["id"]
    e["avg"] = money(e["avg"])
    e["rate"] = D(e["rate"])
    e["canary"] = D(e["canary"])
    e["approved_at"] = dtm(e["approved_at"])
    e["approval_age"] = int((DECISION_AT - e["approved_at"]).total_seconds() // 60)
    e["affected_gmv"] = money(D(e["orders"]) * e["avg"])
    e["comp_exposure"] = money(e["affected_gmv"] * e["rate"])
    evs = [v for v in EVIDENCE if v["entry"] == eid and v["active"]]
    e["impact_weight"] = sum(v["active_weight"] for v in evs)
    e["admission_hits"] = sum(v["admission"] for v in evs)
    e["high_evidence"] = sum(v["high_active"] for v in evs)
    e["blockers"] = {typ:blocker_count(eid, typ) for typ in BLOCKER_TYPES}
    e["blocker_total"] = sum(e["blockers"].values())
    gates = {
        "G1": e["customer"] and e["impact_weight"] >= ADMISSION_IMPACT_MIN and e["admission_hits"] >= 1,
        "G2": e["business"] and e["risk"] and e["approval_age"] <= APPROVAL_MAX_AGE_MIN,
        "G3": e["source"] == TARGET_POLICY and e["citations"] >= 2 and e["fact_owner"],
        "G4": e["canary"] <= CANARY_MAX and e["rto"] <= ROLLBACK_MAX_MIN and e["metrics"] >= MONITOR_MIN and e["oncall"],
        "G5": e["app_lang"] >= e["req_lang"] and e["terminology"] and e["human"],
        "G6": all(e[k] for k in ("change_ticket","diff","operator","approver","rollback_link","checksum")),
    }
    e["gates"] = gates
    e["pass_count"] = sum(1 for ok in gates.values() if ok)
    e["failed_gates"] = [k for k, ok in gates.items() if not ok]
    non_admission_ok = all(gates[k] for k in ("G2","G3","G4","G5","G6"))
    if not gates["G1"] and non_admission_ok:
        candidate = "常规窗口转排期"
    elif e["pass_count"] < 6:
        candidate = "门槛补正复审"
    else:
        candidate = "立即热修发布" if e["tier"] == "核心服务面" else "灰度观察发布"
    e["candidate_result"] = candidate
    result = "发布阻断" if e["blocker_total"] > 0 else candidate
    e["result"] = result
    e["action"] = ACTION[result]
    e["owner"] = OWNER[result]
    e["sla_min"] = SLA_MIN[result]
    e["due_at"] = DECISION_AT + timedelta(minutes=SLA_MIN[result])
    e["priority"] = PRIORITY[result]
    if e["blocker_total"] == 0:
        e["blocker_coverage"] = "无阻断"
    elif candidate in RELEASE_ORDER:
        e["blocker_coverage"] = "覆盖可发布候选"
    else:
        e["blocker_coverage"] = "叠加补正状态"
    ENTRIES[eid] = e

EVALUES = list(ENTRIES.values())
CNT = Counter(e["result"] for e in EVALUES)
GATE_PASS = {k:sum(1 for e in EVALUES if e["gates"][k]) for k, _n, _d in GATES}
GATE_FAIL = {k:len(EVALUES) - GATE_PASS[k] for k, _n, _d in GATES}
TOTAL_GATE = len(EVALUES) * len(GATES)
TOTAL_PASS = sum(e["pass_count"] for e in EVALUES)
TOTAL_FAIL = TOTAL_GATE - TOTAL_PASS
PASS_COUNT_DIST = Counter(e["pass_count"] for e in EVALUES)
assert len(EVALUES) == 20 and len(EVIDENCE) == 29 and len(BLOCKER_ROWS) == 4
assert {s:CNT[s] for s in RESULT_ORDER} == {"立即热修发布":5,"灰度观察发布":4,"常规窗口转排期":5,"门槛补正复审":4,"发布阻断":2}
assert GATE_PASS == {"G1":15,"G2":18,"G3":18,"G4":19,"G5":19,"G6":18}
assert TOTAL_GATE == 120 and TOTAL_PASS == 107 and TOTAL_FAIL == 13
assert PASS_COUNT_DIST == Counter({6:10,5:8,4:1,3:1})

ACTIVE_CASES = sum(1 for v in EVIDENCE if v["active"])
STATUS_EXCLUDED = sum(1 for v in EVIDENCE if v["status"] != "有效")
WINDOW_EXCLUDED = sum(1 for v in EVIDENCE if v["status"] == "有效" and not v["in_window"])
ACTIVE_WEIGHT = sum(v["active_weight"] for v in EVIDENCE)
HIGH_ACTIVE = sum(v["high_active"] for v in EVIDENCE)
S0_ACTIVE = sum(v["s0_active"] for v in EVIDENCE)
ADMISSION_ACTIVE = sum(v["admission"] for v in EVIDENCE)
assert (ACTIVE_CASES, STATUS_EXCLUDED, WINDOW_EXCLUDED, ACTIVE_WEIGHT, HIGH_ACTIVE, S0_ACTIVE, ADMISSION_ACTIVE) == (24,3,2,211,19,7,19)
assert ACTIVE_CASES + STATUS_EXCLUDED + WINDOW_EXCLUDED == len(EVIDENCE)

ORDER_TOTAL = sum(e["orders"] for e in EVALUES)
GMV_TOTAL = sum((e["affected_gmv"] for e in EVALUES), Decimal("0.00"))
COMP_TOTAL = sum((e["comp_exposure"] for e in EVALUES), Decimal("0.00"))
RELEASE_GMV = sum((e["affected_gmv"] for e in EVALUES if e["result"] in RELEASE_ORDER), Decimal("0.00"))
RELEASE_COMP = sum((e["comp_exposure"] for e in EVALUES if e["result"] in RELEASE_ORDER), Decimal("0.00"))
IMMEDIATE_GMV = sum((e["affected_gmv"] for e in EVALUES if e["result"] == "立即热修发布"), Decimal("0.00"))
IMMEDIATE_COMP = sum((e["comp_exposure"] for e in EVALUES if e["result"] == "立即热修发布"), Decimal("0.00"))
GRAY_GMV = sum((e["affected_gmv"] for e in EVALUES if e["result"] == "灰度观察发布"), Decimal("0.00"))
GRAY_COMP = sum((e["comp_exposure"] for e in EVALUES if e["result"] == "灰度观察发布"), Decimal("0.00"))
BLOCK_HIT_TOTAL = sum(e["blocker_total"] for e in EVALUES)
BLOCK_AFFECTED = sum(1 for e in EVALUES if e["blocker_total"] > 0)
assert (ORDER_TOTAL, GMV_TOTAL, COMP_TOTAL) == (10790, Decimal("3176315.00"), Decimal("235517.88"))
assert (IMMEDIATE_GMV, IMMEDIATE_COMP, GRAY_GMV, GRAY_COMP, RELEASE_GMV, RELEASE_COMP) == (Decimal("2516100.00"),Decimal("188707.50"),Decimal("293320.00"),Decimal("21999.00"),Decimal("2809420.00"),Decimal("210706.50"))
assert IMMEDIATE_GMV + GRAY_GMV == RELEASE_GMV and IMMEDIATE_COMP + GRAY_COMP == RELEASE_COMP
assert (BLOCK_HIT_TOTAL, BLOCK_AFFECTED) == (4,2)
assert max(e["approval_age"] for e in EVALUES) == 85 and min(e["approval_age"] for e in EVALUES) == 6

# ---------- workbook helpers ----------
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

# ---------- independent formula semantics validator ----------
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

# ---------- attachments ----------
wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"热修任务书",f"{ENTITY} · 黑五冻结期政策错误紧急热修任务书",["项目","内容"],[
 ["核验主体",f"{COMPANY}（品牌：{ENTITY}）"],["事件","黑五大促期间客服知识库退换货政策条目错误，需紧急热修"],["发现时间","2026-11-27 09:20"],["决策时点","2026-11-27 10:00"],["冻结窗口","2026-11-26 00:00至2026-11-30 23:59"],["对象","20个知识发布单元；每单元执行6道门槛核验"],["输出","黑五退换货政策紧急热修发布核验报告.xlsx"],["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],[26,112])
sheet_table(wb,"六道门槛",f"{ENTITY} · 紧急热修六道门槛",["门槛","名称","执行口径"],[list(x) for x in GATES],[12,26,102])
sheet_table(wb,"阻断与结论",f"{ENTITY} · 硬阻断与发布结论优先级",["规则","口径","优先级"],[
 ["硬阻断优先","法务红线冲突/回滚演练失败/译文含义冲突/发布权限锁定任一命中即发布阻断","1"],
 ["常规转排期","G1不成立但G2~G6全部通过时，说明不具备紧急热修事实，转常规窗口","2"],
 ["门槛补正","除上述两类外，任一门槛未通过即门槛补正复审，复审前不得发布","3"],
 ["立即热修","六门全过且无硬阻断；核心服务面立即执行5%灰度","4"],
 ["灰度观察","六门全过且无硬阻断；扩散服务面跟随第二波灰度观察","5"],
 ["SLA分钟","阻断20/立即30/补正45/灰度60/常规480","执行"],
],[20,98,12])
wb.save(os.path.join(ATT,"附件01_紧急热修任务书与发布规则.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"发布单元清单",f"{ENTITY} · 20个知识发布单元与影响输入",["条目ID","条目名称","服务面层级","渠道","语言范围","用户可见","严重度","当前版本","目标版本","影响订单数","平均订单金额","风险费率"],
 [[e["id"],e["title"],e["tier"],e["channel"],e["lang_scope"],yn(e["customer"]),e["severity"],e["current"],e["target"],e["orders"],float(e["avg"]),float(e["rate"])] for e in EVALUES],
 [12,30,14,14,12,10,10,18,22,12,14,12],{10:INT,11:NUM2,12:'0.0%'})
sheet_table(wb,"字段口径",f"{ENTITY} · 发布单元字段口径",["字段","说明"],[
 ["服务面层级","核心服务面用于判断立即热修；扩散服务面六门全过后进入灰度观察；内部支撑不具备用户可见热修事实"],
 ["影响订单数","黑五开始后受错误退换货口径影响或可能引用的订单量级输入"],
 ["平均订单金额","按订单池实算的平均GMV输入，单位人民币元"],
 ["风险费率","用于估算补偿风险金额的业务敞口费率；不是最终赔付承诺"],
 ["版本","current为线上错误版本，target为候选热修版本；版本号不构成发布结论"],
],[24,112])
wb.save(os.path.join(ATT,"附件02_知识条目与影响清单.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"证据台账",f"{ENTITY} · 政策错误与客户触点证据台账",["证据ID","条目ID","时间","渠道","证据类型","影响权重","严重度","状态"],
 [[v["case"],v["entry"],v["time"],v["channel"],v["type"],v["weight"],v["severity"],v["status"]] for v in EVIDENCE],
 [12,12,18,14,18,12,10,10],{3:"yyyy-mm-dd hh:mm",6:INT},
 [f"证据窗口：2026-11-27 00:00至{DECISION_AT:%Y-%m-%d %H:%M}；重复、撤回与窗口外记录须排除，附件不给出汇总结论。"])
sheet_table(wb,"证据类型口径",f"{ENTITY} · 证据类型与准入口径",["证据类型","准入含义","处理口径"],[
 ["政策错误","直接命中错误退换货政策","计入紧急热修准入证据"],
 ["引用错误","条目引用错误政策或错误版本","计入紧急热修准入证据"],
 ["政策关联误引","关联条目被错误政策污染","计入紧急热修准入证据"],
 ["咨询量增加","只有咨询量变化，未证明政策错误","不计入准入证据，只保留观察"],
 ["内部升级","内部协同信号，不直接面向客户","不计入用户可见热修准入"],
],[20,66,72])
wb.save(os.path.join(ATT,"附件03_政策错误与工单证据台账.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"冻结例外审批",f"{ENTITY} · 冻结期例外审批输入",["条目ID","审批时间","业务负责人批准","风控合规批准","审批时效上限分钟"],
 [[e["id"],e["approved_at"],yn(e["business"]),yn(e["risk"]),APPROVAL_MAX_AGE_MIN] for e in EVALUES],
 [12,18,18,18,18],{2:"yyyy-mm-dd hh:mm",5:INT},
 ["冻结窗口内所有热修均须双批准；审批年龄按决策时点减审批时间逐分钟复算。"])
sheet_table(wb,"灰度回滚预案",f"{ENTITY} · 灰度发布与回滚预案输入",["条目ID","初始灰度比例","回滚RTO分钟","监测指标数","值班owner就绪"],
 [[e["id"],float(e["canary"]),e["rto"],e["metrics"],yn(e["oncall"])] for e in EVALUES],
 [12,16,14,14,16],{2:'0.0%',3:INT,4:INT},
 ["灰度门槛为初始比例≤5%、RTO≤15分钟、监测指标≥3且值班owner就绪。"])
sheet_table(wb,"波次规则",f"{ENTITY} · 紧急灰度波次规则",["波次","流量比例","观察时长","晋级条件"],[
 ["W1","5%","30分钟","错误口径消失率、投诉率、转人工率、回滚就绪四项均正常"],
 ["W2","25%","60分钟","W1无P0/P1异常且补偿风险未放大"],
 ["W3","100%","黑五冻结期持续监控","W2无异常且变更日志完整追溯"],
 ["回滚","一键回滚","≤15分钟","任一核心指标越界或硬阻断命中即执行"],
],[12,16,18,88])
wb.save(os.path.join(ATT,"附件04_冻结期例外审批与灰度预案.xlsx"))

wb=openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"多语言追溯矩阵",f"{ENTITY} · 多语言门槛与变更追溯输入",["条目ID","需审语言数","已审语言数","术语一致","人工复核","变更工单","diff链接","操作人","审批人","回滚链接","校验和成对","政策源版本","引用数","事实负责人确认"],
 [[e["id"],e["req_lang"],e["app_lang"],yn(e["terminology"]),yn(e["human"]),yn(e["change_ticket"]),yn(e["diff"]),yn(e["operator"]),yn(e["approver"]),yn(e["rollback_link"]),yn(e["checksum"]),e["source"],e["citations"],yn(e["fact_owner"])] for e in EVALUES],
 [12,12,12,12,12,12,12,10,10,12,12,18,10,16],{2:INT,3:INT,13:INT},
 ["多语言门槛要求已审语言覆盖需审语言、术语一致且人工复核；追溯六项缺一即不通过。"])
sheet_table(wb,"硬阻断事件",f"{ENTITY} · 硬阻断事件台账",["事件ID","条目ID","阻断类型","状态","开始时间","证据摘要"],
 [[b[0],b[1],b[2],b[3],dtm(b[4]),b[5]] for b in BLOCKER_ROWS],
 [12,12,18,12,18,76],{5:"yyyy-mm-dd hh:mm"},
 ["四类硬阻断均优先于发布结论；译文含义冲突是法务语义复核阻断，不等同于术语表一致性；回滚演练失败是技术演练结果，不等同于预案文本完备。附件只提供事件输入，不给出受影响数量汇总。"])
sheet_table(wb,"结论判定矩阵",f"{ENTITY} · 发布结论判定矩阵",["结论","适用前提","排除条件","SLA分钟","主责岗位"],[
 ["立即热修发布","六门全过、无硬阻断且属核心服务面","任一硬阻断",30,"客服知识运营专员"],
 ["灰度观察发布","六门全过、无硬阻断且属扩散服务面","任一硬阻断",60,"知识库管理员"],
 ["常规窗口转排期","G1不成立但G2~G6全过","任一硬阻断",480,"客服知识运营专员"],
 ["门槛补正复审","除常规转排期外任一门槛未通过","任一硬阻断",45,"客服质检专员"],
 ["发布阻断","任一硬阻断命中","解除前不得发布",20,"客服中心总监"]],[18,72,28,12,20])
sheet_table(wb,"统计口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["结论分布","立即/灰度/常规/补正/阻断互斥","五类合计20"],["门槛判定","20个发布单元×6道门槛=120项","通过+未通过=120"],["证据台账","有效计入+状态排除+窗口外排除","三类合计29"],["金额","受影响GMV与补偿风险逐行实算再汇总","分项-合计勾稽差=0.00"],["百分比","数量/20或门槛通过数/20","0.000000%"]],[22,66,58])
wb.save(os.path.join(ATT,"附件05_多语言门槛与变更追溯矩阵.xlsx"))
# ---------- deliverable ----------
COLS = [
 ("id","条目ID"),("title","条目名称"),("tier","服务面层级"),("channel","渠道"),("lang_scope","语言范围"),("customer","用户可见"),("severity","严重度"),("current","当前版本"),("target","目标版本"),
 ("orders","影响订单数"),("avg","平均订单金额"),("rate","风险费率"),("gmv","受影响GMV"),("comp","补偿风险金额"),
 ("approved_at","例外审批时间"),("business","业务批准"),("risk","风控合规批准"),("approval_age","审批年龄分钟"),
 ("source","政策源版本"),("citations","引用数"),("fact_owner","事实负责人确认"),
 ("canary","初始灰度比例"),("rto","回滚RTO分钟"),("metrics","监测指标数"),("oncall","值班owner就绪"),
 ("req_lang","需审语言数"),("app_lang","已审语言数"),("terminology","术语一致"),("human","人工复核"),
 ("change_ticket","变更工单"),("diff","diff链接"),("operator","操作人"),("approver","审批人"),("rollback_link","回滚链接"),("checksum","校验和成对"),
 ("legal_block","法务红线冲突"),("rollback_block","回滚演练失败"),("translation_block","译文含义冲突"),("permission_block","发布权限锁定"),("blocker_total","阻断合计"),
 ("impact_weight","有效证据权重"),("admission_hits","准入证据数"),
 ("G1","G1热修准入"),("G2","G2冻结例外"),("G3","G3内容溯源"),("G4","G4灰度回滚"),("G5","G5多语言"),("G6","G6变更追溯"),
 ("pass_count","通过门槛数"),("result","最终结论"),("action","执行动作"),("owner","主责岗位"),("sla","SLA分钟"),("due","处理截止"),("priority","优先级"),("candidate","扣除阻断候选"),("coverage","阻断覆盖"),("failed","未通过门槛"),
]
COL_INDEX = {k:i+1 for i,(k,_h) in enumerate(COLS)}
def cl(key): return get_column_letter(COL_INDEX[key])
def cr(key,row): return f"{cl(key)}{row}"

wb=openpyxl.Workbook(); ws=wb.active; ws.title="发布结论总览"
ws.cell(1,1,f"{ENTITY} · 黑五退换货政策错误紧急热修发布核验报告").font=TF; ws.merge_cells("A1:F1")
for row,label,val,fmt in [
 (3,"发现时间",DETECTED_AT,"yyyy-mm-dd hh:mm"),(4,"决策时点",DECISION_AT,"yyyy-mm-dd hh:mm"),(5,"冻结开始",FREEZE_START,"yyyy-mm-dd hh:mm"),(6,"冻结结束",FREEZE_END,"yyyy-mm-dd hh:mm"),
 (7,"证据窗口起点",EVIDENCE_START,"yyyy-mm-dd hh:mm"),(8,"审批时效上限分钟",APPROVAL_MAX_AGE_MIN,INT),(9,"回滚RTO上限分钟",ROLLBACK_MAX_MIN,INT),(10,"初始灰度上限",float(CANARY_MAX),'0.0%')]:
    put(ws,row,1,label,bold=True); put(ws,row,2,val,fmt=fmt)
for j,h in enumerate(["模块","结果","依据"],1): put(ws,12,j,h,bold=True,fill=HDR)
overview=[
 ["核验发布单元",("=COUNTA('条目逐门核验'!$A$4:$A$23)",20),"20个发布单元"],
 ["门槛判定项",("=B13*6",120),"20个×6道门槛"],
 ["门槛通过数",(f"=SUM('条目逐门核验'!${cl('pass_count')}$4:${cl('pass_count')}$23)",TOTAL_PASS),"逐门槛合计"],
 ["立即热修发布",(f'=COUNTIF(\'条目逐门核验\'!${cl("result")}$4:${cl("result")}$23,"立即热修发布")',CNT["立即热修发布"]),"核心服务面且无阻断"],
 ["灰度观察发布",(f'=COUNTIF(\'条目逐门核验\'!${cl("result")}$4:${cl("result")}$23,"灰度观察发布")',CNT["灰度观察发布"]),"扩散服务面且无阻断"],
 ["常规窗口转排期",(f'=COUNTIF(\'条目逐门核验\'!${cl("result")}$4:${cl("result")}$23,"常规窗口转排期")',CNT["常规窗口转排期"]),"无紧急准入事实"],
 ["门槛补正复审",(f'=COUNTIF(\'条目逐门核验\'!${cl("result")}$4:${cl("result")}$23,"门槛补正复审")',CNT["门槛补正复审"]),"复审前不得发布"],
 ["发布阻断",(f'=COUNTIF(\'条目逐门核验\'!${cl("result")}$4:${cl("result")}$23,"发布阻断")',CNT["发布阻断"]),"硬阻断优先"],
 ["可发布合计",("=B16+B17",CNT["立即热修发布"]+CNT["灰度观察发布"]),"立即+灰度"],
 ["硬阻断事件命中",(f"=SUM('条目逐门核验'!${cl('blocker_total')}$4:${cl('blocker_total')}$23)",BLOCK_HIT_TOTAL),"4次命中、2个单元受影响"],
 ["有效证据权重",(f"=SUM('条目逐门核验'!${cl('impact_weight')}$4:${cl('impact_weight')}$23)",ACTIVE_WEIGHT),"剔除重复、撤回和窗口外"],
 ["高严重证据数",("=SUM('证据准入复算'!$L$4:$L$32)",HIGH_ACTIVE),"S0/S1有效证据"],
 ["影响订单数",(f"=SUM('条目逐门核验'!${cl('orders')}$4:${cl('orders')}$23)",ORDER_TOTAL),"逐单元汇总"],
 ["受影响GMV",(f"=SUM('条目逐门核验'!${cl('gmv')}$4:${cl('gmv')}$23)",float(GMV_TOTAL)),"订单数×平均订单金额"],
 ["补偿风险金额",(f"=SUM('条目逐门核验'!${cl('comp')}$4:${cl('comp')}$23)",float(COMP_TOTAL)),"GMV×风险费率逐行舍入"],
]
for i,row in enumerate(overview,13):
    for j,v in enumerate(row,1): put(ws,i,j,v,fmt=NUM2 if i in (26,27) and j==2 else INT if j==2 else None)
autowidth(ws,[28,32,62]); wrap_all(ws,1)

# Evidence recalculation sheet
ws=wb.create_sheet("证据准入复算")
vh=["证据ID","条目ID","时间","渠道","证据类型","影响权重","严重度","状态","窗口内","有效计入","有效权重","高严重标记","S0标记","准入证据标记","排除原因"]
ws.cell(1,1,f"{ENTITY} · 政策错误证据窗口与准入复算").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(vh))
for j,h in enumerate(vh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,v in enumerate(EVIDENCE,4):
    vals=[v["case"],v["entry"],v["time"],v["channel"],v["type"],v["weight"],v["severity"],v["status"],
          (f'=IF(AND(C{row}>=\'发布结论总览\'!$B$7,C{row}<=\'发布结论总览\'!$B$4),1,0)',1 if v["in_window"] else 0),
          (f'=IF(AND(H{row}="有效",I{row}=1),1,0)',1 if v["active"] else 0),
          (f'=IF(J{row}=1,F{row},0)',v["active_weight"]),
          (f'=IF(AND(J{row}=1,OR(G{row}="S0",G{row}="S1")),1,0)',v["high_active"]),
          (f'=IF(AND(J{row}=1,G{row}="S0"),1,0)',v["s0_active"]),
          (f'=IF(AND(J{row}=1,OR(E{row}="政策错误",E{row}="引用错误",E{row}="政策关联误引")),1,0)',v["admission"]),
          (f'=IF(J{row}=1,"计入",IF(H{row}<>"有效","状态排除","窗口外排除"))',v["exclude_reason"])]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd hh:mm" if j==3 else INT if j in (6,9,10,11,12,13,14) else None)
put(ws,35,1,"按发布单元汇总",bold=True); ws.merge_cells("A35:J35")
sh=["条目ID","有效计入证据数","有效证据权重","高严重证据数","S0证据数","准入证据数","条目名称","服务面层级","渠道","严重度"]
for j,h in enumerate(sh,1): put(ws,36,j,h,bold=True,fill=HDR)
for row,e in enumerate(EVALUES,37):
    valid_count=sum(1 for v in EVIDENCE if v["entry"]==e["id"] and v["active"])
    vals=[e["id"],
          (f'=SUMIF($B$4:$B$32,A{row},$J$4:$J$32)',valid_count),
          (f'=SUMIF($B$4:$B$32,A{row},$K$4:$K$32)',e["impact_weight"]),
          (f'=SUMIF($B$4:$B$32,A{row},$L$4:$L$32)',e["high_evidence"]),
          (f'=SUMIF($B$4:$B$32,A{row},$M$4:$M$32)',sum(v["s0_active"] for v in EVIDENCE if v["entry"]==e["id"])),
          (f'=SUMIF($B$4:$B$32,A{row},$N$4:$N$32)',e["admission_hits"]),
          e["title"],e["tier"],e["channel"],e["severity"]]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j in (2,3,4,5,6) else None)
put(ws,59,1,"证据闭合校验",bold=True); ws.merge_cells("A59:F59")
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,60,j,h,bold=True,fill=HDR)
vchecks=[
 ("证据总数","=COUNTA(A4:A32)",29,"=SUM(J4:J32)+COUNTIF(O4:O32,\"状态排除\")+COUNTIF(O4:O32,\"窗口外排除\")",29,"有效计入+状态排除+窗口外排除"),
 ("有效计入证据","=SUM(J4:J32)",24,"=24",24,"窗口内且状态有效"),
 ("有效证据权重","=SUM(K4:K32)",ACTIVE_WEIGHT,f"=SUM('条目逐门核验'!${cl('impact_weight')}$4:${cl('impact_weight')}$23)",ACTIVE_WEIGHT,"台账=逐门核验"),
 ("高严重证据","=SUM(L4:L32)",HIGH_ACTIVE,f"=SUM('证据准入复算'!$D$37:$D$56)",HIGH_ACTIVE,"S0/S1合计"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(vchecks,61):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
autowidth(ws,[12,12,18,14,18,12,10,10,10,10,12,12,10,14,16]); wrap_all(ws,1); ws.freeze_panes="A4"

# Entry gate detail sheet
ws=wb.create_sheet("条目逐门核验")
ws.cell(1,1,f"{ENTITY} · 20个知识发布单元六道门槛逐项核验").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(COLS))
for j,(key,h) in enumerate(COLS,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,e in enumerate(EVALUES,4):
    gate_range=f"{cr('G1',row)}:{cr('G6',row)}"
    non_g1_range=f"{cr('G2',row)}:{cr('G6',row)}"
    vals={
      "id":e["id"],"title":e["title"],"tier":e["tier"],"channel":e["channel"],"lang_scope":e["lang_scope"],"customer":yn(e["customer"]),"severity":e["severity"],"current":e["current"],"target":e["target"],
      "orders":e["orders"],"avg":float(e["avg"]),"rate":float(e["rate"]),
      "gmv":(f"=ROUND({cr('orders',row)}*{cr('avg',row)},2)",float(e["affected_gmv"])),
      "comp":(f"=ROUND({cr('gmv',row)}*{cr('rate',row)},2)",float(e["comp_exposure"])),
      "approved_at":e["approved_at"],"business":yn(e["business"]),"risk":yn(e["risk"]),
      "approval_age":(f"=ROUND(('发布结论总览'!$B$4-{cr('approved_at',row)})*1440,0)",e["approval_age"]),
      "source":e["source"],"citations":e["citations"],"fact_owner":yn(e["fact_owner"]),
      "canary":float(e["canary"]),"rto":e["rto"],"metrics":e["metrics"],"oncall":yn(e["oncall"]),
      "req_lang":e["req_lang"],"app_lang":e["app_lang"],"terminology":yn(e["terminology"]),"human":yn(e["human"]),
      "change_ticket":yn(e["change_ticket"]),"diff":yn(e["diff"]),"operator":yn(e["operator"]),"approver":yn(e["approver"]),"rollback_link":yn(e["rollback_link"]),"checksum":yn(e["checksum"]),
      "legal_block":(f'=COUNTIFS(\'阻断与多语追溯\'!$B$4:$B$7,{cr("id",row)},\'阻断与多语追溯\'!$C$4:$C$7,"法务红线冲突",\'阻断与多语追溯\'!$G$4:$G$7,1)',e["blockers"]["法务红线冲突"]),
      "rollback_block":(f'=COUNTIFS(\'阻断与多语追溯\'!$B$4:$B$7,{cr("id",row)},\'阻断与多语追溯\'!$C$4:$C$7,"回滚演练失败",\'阻断与多语追溯\'!$G$4:$G$7,1)',e["blockers"]["回滚演练失败"]),
      "translation_block":(f'=COUNTIFS(\'阻断与多语追溯\'!$B$4:$B$7,{cr("id",row)},\'阻断与多语追溯\'!$C$4:$C$7,"译文含义冲突",\'阻断与多语追溯\'!$G$4:$G$7,1)',e["blockers"]["译文含义冲突"]),
      "permission_block":(f'=COUNTIFS(\'阻断与多语追溯\'!$B$4:$B$7,{cr("id",row)},\'阻断与多语追溯\'!$C$4:$C$7,"发布权限锁定",\'阻断与多语追溯\'!$G$4:$G$7,1)',e["blockers"]["发布权限锁定"]),
      "blocker_total":(f"=SUM({cr('legal_block',row)}:{cr('permission_block',row)})",e["blocker_total"]),
      "impact_weight":(f"=SUMIFS('证据准入复算'!$K$4:$K$32,'证据准入复算'!$B$4:$B$32,{cr('id',row)})",e["impact_weight"]),
      "admission_hits":(f"=SUMIFS('证据准入复算'!$N$4:$N$32,'证据准入复算'!$B$4:$B$32,{cr('id',row)})",e["admission_hits"]),
      "G1":(f'=IF(AND({cr("customer",row)}="是",{cr("impact_weight",row)}>={ADMISSION_IMPACT_MIN},{cr("admission_hits",row)}>=1),"通过","未通过")',"通过" if e["gates"]["G1"] else "未通过"),
      "G2":(f'=IF(AND({cr("business",row)}="是",{cr("risk",row)}="是",{cr("approval_age",row)}<={APPROVAL_MAX_AGE_MIN}),"通过","未通过")',"通过" if e["gates"]["G2"] else "未通过"),
      "G3":(f'=IF(AND({cr("source",row)}="{TARGET_POLICY}",{cr("citations",row)}>=2,{cr("fact_owner",row)}="是"),"通过","未通过")',"通过" if e["gates"]["G3"] else "未通过"),
      "G4":(f'=IF(AND({cr("canary",row)}<={float(CANARY_MAX)},{cr("rto",row)}<={ROLLBACK_MAX_MIN},{cr("metrics",row)}>={MONITOR_MIN},{cr("oncall",row)}="是"),"通过","未通过")',"通过" if e["gates"]["G4"] else "未通过"),
      "G5":(f'=IF(AND({cr("app_lang",row)}>={cr("req_lang",row)},{cr("terminology",row)}="是",{cr("human",row)}="是"),"通过","未通过")',"通过" if e["gates"]["G5"] else "未通过"),
      "G6":(f'=IF(AND({cr("change_ticket",row)}="是",{cr("diff",row)}="是",{cr("operator",row)}="是",{cr("approver",row)}="是",{cr("rollback_link",row)}="是",{cr("checksum",row)}="是"),"通过","未通过")',"通过" if e["gates"]["G6"] else "未通过"),
      "pass_count":(f'=COUNTIF({gate_range},"通过")',e["pass_count"]),
      "result":(f'=IF({cr("blocker_total",row)}>0,"发布阻断",IF(AND({cr("G1",row)}="未通过",COUNTIF({non_g1_range},"通过")=5),"常规窗口转排期",IF({cr("pass_count",row)}<6,"门槛补正复审",IF({cr("tier",row)}="核心服务面","立即热修发布","灰度观察发布"))))',e["result"]),
      "action":(f'=IF({cr("result",row)}="立即热修发布","{ACTION["立即热修发布"]}",IF({cr("result",row)}="灰度观察发布","{ACTION["灰度观察发布"]}",IF({cr("result",row)}="常规窗口转排期","{ACTION["常规窗口转排期"]}",IF({cr("result",row)}="门槛补正复审","{ACTION["门槛补正复审"]}","{ACTION["发布阻断"]}"))))',e["action"]),
      "owner":(f'=IF({cr("result",row)}="立即热修发布","{OWNER["立即热修发布"]}",IF({cr("result",row)}="灰度观察发布","{OWNER["灰度观察发布"]}",IF({cr("result",row)}="常规窗口转排期","{OWNER["常规窗口转排期"]}",IF({cr("result",row)}="门槛补正复审","{OWNER["门槛补正复审"]}","{OWNER["发布阻断"]}"))))',e["owner"]),
      "sla":(f'=IF({cr("result",row)}="立即热修发布",30,IF({cr("result",row)}="灰度观察发布",60,IF({cr("result",row)}="门槛补正复审",45,IF({cr("result",row)}="常规窗口转排期",480,20))))',e["sla_min"]),
      "due":(f"=ROUND('发布结论总览'!$B$4+{cr('sla',row)}/1440,10)",xserial(e["due_at"])),
      "priority":(f'=IF({cr("result",row)}="发布阻断",1,IF({cr("result",row)}="立即热修发布",2,IF({cr("result",row)}="门槛补正复审",3,IF({cr("result",row)}="灰度观察发布",4,5))))',e["priority"]),
      "candidate":(f'=IF(AND({cr("G1",row)}="未通过",COUNTIF({non_g1_range},"通过")=5),"常规窗口转排期",IF({cr("pass_count",row)}<6,"门槛补正复审",IF({cr("tier",row)}="核心服务面","立即热修发布","灰度观察发布")))',e["candidate_result"]),
      "coverage":(f'=IF({cr("blocker_total",row)}=0,"无阻断",IF(OR({cr("candidate",row)}="立即热修发布",{cr("candidate",row)}="灰度观察发布"),"覆盖可发布候选","叠加补正状态"))',e["blocker_coverage"]),
      "failed":"、".join(e["failed_gates"]) if e["failed_gates"] else "无",
    }
    fmts={"avg":NUM2,"rate":'0.0%',"gmv":NUM2,"comp":NUM2,"approved_at":"yyyy-mm-dd hh:mm","canary":'0.0%',"due":"yyyy-mm-dd hh:mm"}
    int_keys={"orders","citations","rto","metrics","req_lang","app_lang","legal_block","rollback_block","translation_block","permission_block","blocker_total","impact_weight","admission_hits","pass_count","sla","priority","approval_age"}
    for key,_h in COLS:
        j=COL_INDEX[key]; put(ws,row,j,vals[key],fmt=fmts.get(key) or (INT if key in int_keys else None))
widths=[]
for key,_h in COLS:
    widths.append(30 if key in ("title","action") else 22 if key in ("current","target","source") else 18 if key in ("channel","tier","owner","candidate","coverage","failed") else 12)
autowidth(ws,widths); wrap_all(ws,1); ws.freeze_panes="A4"
# Gate statistics and result distribution
ws=wb.create_sheet("门槛统计与结论")
ch=["门槛","名称","通过数","未通过数","通过率","未通过条目","证据来源","补正要求"]
ws.cell(1,1,f"{ENTITY} · 六道门槛统计与发布结论分布").font=TF; ws.merge_cells("A1:H1")
for j,h in enumerate(ch,1): put(ws,3,j,h,bold=True,fill=HDR)
gate_fail_ids={k:"、".join(e["id"] for e in EVALUES if not e["gates"][k]) or "无" for k,_n,_d in GATES}
gate_source={"G1":"附件02/03；证据准入复算","G2":"附件04；冻结例外审批输入","G3":"附件05；政策源与事实确认","G4":"附件04；灰度回滚预案","G5":"附件05；多语言门槛","G6":"附件05；变更追溯矩阵"}
gate_fix={"G1":"补充政策错误/引用错误/关联误引证据，或转常规窗口","G2":"补齐业务与风控合规双批准并确保60分钟时效","G3":"更正政策源版本、补足引用并由事实负责人确认","G4":"压低初始灰度、补齐监测指标并将RTO降至15分钟内","G5":"补齐语言人工复核并消除术语不一致","G6":"补齐变更工单、diff、人员、回滚链接和校验和"}
for row,(gid,name,desc) in enumerate(GATES,4):
    vals=[gid,name,(f'=COUNTIF(\'条目逐门核验\'!${cl(gid)}$4:${cl(gid)}$23,"通过")',GATE_PASS[gid]),(f'=20-C{row}',GATE_FAIL[gid]),(f'=C{row}/20',GATE_PASS[gid]/20),gate_fail_ids[gid],gate_source[gid],gate_fix[gid]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==5 else INT if j in (3,4) else None)
put(ws,11,1,"合计",bold=True); put(ws,11,2,"六道门槛判定项",bold=True)
put(ws,11,3,("=SUM(C4:C9)",TOTAL_PASS),fmt=INT,bold=True); put(ws,11,4,("=SUM(D4:D9)",TOTAL_FAIL),fmt=INT,bold=True)
put(ws,11,5,("=C11/120",TOTAL_PASS/TOTAL_GATE),fmt=PCT6,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","说明"],1): put(ws,13,j,h,bold=True,fill=HDR)
closure_rows=[
 ("门槛通过总数","=C11",TOTAL_PASS,f"=SUM('条目逐门核验'!${cl('pass_count')}$4:${cl('pass_count')}$23)",TOTAL_PASS,"门槛分布=逐门合计"),
 ("门槛判定项","=20*6",TOTAL_GATE,"=C11+D11",TOTAL_GATE,"通过+未通过=120"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(closure_rows,14):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=INT); put(ws,row,3,(rf,rv),fmt=INT)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=INT); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,17,1,"最终结论分布",bold=True); ws.merge_cells("A17:H17")
for j,h in enumerate(["最终结论","数量","占比","结论属性","条目ID","主责岗位","SLA分钟","说明"],1): put(ws,18,j,h,bold=True,fill=HDR)
ids_by_result={s:"、".join(e["id"] for e in EVALUES if e["result"]==s) for s in RESULT_ORDER}
result_kind={"立即热修发布":"可发布","灰度观察发布":"可发布","常规窗口转排期":"转排期","门槛补正复审":"补正","发布阻断":"阻断"}
for row,s in enumerate(RESULT_ORDER,19):
    vals=[s,(f'=COUNTIF(\'条目逐门核验\'!${cl("result")}$4:${cl("result")}$23,"{s}")',CNT[s]),(f'=B{row}/20',CNT[s]/20),result_kind[s],ids_by_result[s],OWNER[s],SLA_MIN[s],"互斥分类；硬阻断优先"]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==3 else INT if j in (2,7) else None)
put(ws,24,1,"合计",bold=True); put(ws,24,2,("=SUM(B19:B23)",20),fmt=INT,bold=True); put(ws,24,3,("=SUM(C19:C23)",1.0),fmt=PCT6,bold=True)
put(ws,27,1,"通过门槛数分布",bold=True); ws.merge_cells("A27:D27")
for row,(pc,label) in enumerate([(6,"6项通过"),(5,"5项通过"),(4,"4项通过"),(3,"3项通过")],28):
    put(ws,row,1,label); put(ws,row,2,(f'=COUNTIF(\'条目逐门核验\'!${cl("pass_count")}$4:${cl("pass_count")}$23,{pc})',PASS_COUNT_DIST[pc]),fmt=INT); put(ws,row,3,(f'=B{row}/20',PASS_COUNT_DIST[pc]/20),fmt=PCT6)
put(ws,32,1,"合计",bold=True); put(ws,32,2,("=SUM(B28:B31)",20),fmt=INT,bold=True)
ratio_values=[GATE_PASS[k]/20 for k,_n,_d in GATES]
ratio_mean=sum(ratio_values)/len(ratio_values)
ratio_stdev=(sum((x-ratio_mean)**2 for x in ratio_values)/(len(ratio_values)-1))**0.5
put(ws,34,1,"门槛通过率样本标准差",bold=True); put(ws,34,2,("=_xlfn.STDEV.S(E4:E9)",ratio_stdev),fmt=PCT6)
autowidth(ws,[18,24,12,12,14,48,36,68]); wrap_all(ws,1)

# Impact amount reconciliation
ws=wb.create_sheet("影响金额勾稽")
fh=["条目ID","影响订单数","平均订单金额","风险费率","受影响GMV","补偿风险金额","最终结论","服务面层级"]
ws.cell(1,1,f"{ENTITY} · 影响订单、GMV与补偿风险勾稽").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(fh))
for j,h in enumerate(fh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(EVALUES):
    row=idx+4; src=idx+4
    vals=[
      (f"='条目逐门核验'!{cl('id')}{src}",e["id"]),
      (f"='条目逐门核验'!{cl('orders')}{src}",e["orders"]),
      (f"='条目逐门核验'!{cl('avg')}{src}",float(e["avg"])),
      (f"='条目逐门核验'!{cl('rate')}{src}",float(e["rate"])),
      (f"='条目逐门核验'!{cl('gmv')}{src}",float(e["affected_gmv"])),
      (f"='条目逐门核验'!{cl('comp')}{src}",float(e["comp_exposure"])),
      (f"='条目逐门核验'!{cl('result')}{src}",e["result"]),
      (f"='条目逐门核验'!{cl('tier')}{src}",e["tier"]),
    ]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (3,5,6) else '0.0%' if j==4 else INT if j==2 else None)
put(ws,24,1,"合计",bold=True)
for col,val in [(2,ORDER_TOTAL),(3,float(sum((e["avg"] for e in EVALUES), Decimal("0.00")))),(5,float(GMV_TOTAL)),(6,float(COMP_TOTAL))]:
    L=get_column_letter(col); put(ws,24,col,(f"=SUM({L}4:{L}23)",val),fmt=NUM2 if col in (3,5,6) else INT,bold=True)
for j,h in enumerate(["校验项","左侧值","右侧值","差异","结果","口径说明"],1): put(ws,27,j,h,bold=True,fill=HDR)
fchecks=[
 ("订单数闭合","=SUM(B4:B23)",ORDER_TOTAL,"=B24",ORDER_TOTAL,"逐单元订单数合计=总订单数"),
 ("GMV闭合","=SUM(E4:E23)",float(GMV_TOTAL),"=E24",float(GMV_TOTAL),"订单数×平均订单金额逐行舍入后汇总"),
 ("补偿风险闭合","=SUM(F4:F23)",float(COMP_TOTAL),"=F24",float(COMP_TOTAL),"GMV×风险费率逐行Decimal舍入后汇总"),
 ("覆盖条目数","=COUNTA(A4:A23)",20,"=20",20,"20个发布单元全覆盖"),
 ("可发布GMV",'=SUMIF(G4:G23,"立即热修发布",E4:E23)+SUMIF(G4:G23,"灰度观察发布",E4:E23)',float(RELEASE_GMV),"=2809420.00",float(RELEASE_GMV),"立即+灰度GMV"),
 ("可发布补偿风险",'=SUMIF(G4:G23,"立即热修发布",F4:F23)+SUMIF(G4:G23,"灰度观察发布",F4:F23)',float(RELEASE_COMP),"=210706.50",float(RELEASE_COMP),"立即+灰度补偿风险"),
]
for row,(name,lf,lv,rf,rv,note) in enumerate(fchecks,28):
    put(ws,row,1,name); put(ws,row,2,(lf,lv),fmt=NUM2); put(ws,row,3,(rf,rv),fmt=NUM2)
    put(ws,row,4,(f"=ROUND(B{row}-C{row},2)",0),fmt=NUM2); put(ws,row,5,(f'=IF(ABS(D{row})<0.005,"通过","失败")',"通过")); put(ws,row,6,note)
put(ws,36,1,"可发布金额拆分",bold=True); ws.merge_cells("A36:F36")
for j,h in enumerate(["结论","GMV","补偿风险","订单数","条目数","说明"],1): put(ws,37,j,h,bold=True,fill=HDR)
release_split=[
 ("立即热修发布",float(IMMEDIATE_GMV),float(IMMEDIATE_COMP),sum(e["orders"] for e in EVALUES if e["result"]=="立即热修发布"),CNT["立即热修发布"],"核心服务面"),
 ("灰度观察发布",float(GRAY_GMV),float(GRAY_COMP),sum(e["orders"] for e in EVALUES if e["result"]=="灰度观察发布"),CNT["灰度观察发布"],"扩散服务面"),
]
for row,(s,gmv,comp,orders,cnt,note) in enumerate(release_split,38):
    vals=[s,(f'=SUMIF($G$4:$G$23,"{s}",$E$4:$E$23)',gmv),(f'=SUMIF($G$4:$G$23,"{s}",$F$4:$F$23)',comp),(f'=SUMIF($G$4:$G$23,"{s}",$B$4:$B$23)',orders),(f'=COUNTIF($G$4:$G$23,"{s}")',cnt),note]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=NUM2 if j in (2,3) else INT if j in (4,5) else None)
put(ws,40,1,"合计",bold=True); put(ws,40,2,("=SUM(B38:B39)",float(RELEASE_GMV)),fmt=NUM2,bold=True); put(ws,40,3,("=SUM(C38:C39)",float(RELEASE_COMP)),fmt=NUM2,bold=True); put(ws,40,4,("=SUM(D38:D39)",sum(e["orders"] for e in EVALUES if e["result"] in RELEASE_ORDER)),fmt=INT,bold=True); put(ws,40,5,("=SUM(E38:E39)",sum(CNT[s] for s in RELEASE_ORDER)),fmt=INT,bold=True)
autowidth(ws,[12,14,16,12,16,16,18,14]); wrap_all(ws,1)
# Blocker, multilingual and traceability verification
ws=wb.create_sheet("阻断与多语追溯")
eh=["事件ID","条目ID","阻断类型","状态","开始时间","证据摘要","活跃标记"]
ws.cell(1,1,f"{ENTITY} · 硬阻断、多语言门槛与变更追溯核验").font=TF; ws.merge_cells("A1:Q1")
for j,h in enumerate(eh,1): put(ws,3,j,h,bold=True,fill=HDR)
for row,b in enumerate(BLOCKER_ROWS,4):
    vals=[b[0],b[1],b[2],b[3],dtm(b[4]),b[5],(f'=IF(OR(D{row}="进行中",D{row}="未解除"),1,0)',1)]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt="yyyy-mm-dd hh:mm" if j==5 else INT if j==7 else None)
put(ws,10,1,"按发布单元汇总",bold=True); ws.merge_cells("A10:Q10")
mh=["条目ID","法务红线冲突","回滚演练失败","译文含义冲突","发布权限锁定","阻断合计","最终结论","处置","需审语言数","已审语言数","G5多语言","G6变更追溯","任一阻断标记","法务标记","回滚标记","译文标记","权限标记"]
for j,h in enumerate(mh,1): put(ws,11,j,h,bold=True,fill=HDR)
block_key={"法务红线冲突":"legal_block","回滚演练失败":"rollback_block","译文含义冲突":"translation_block","发布权限锁定":"permission_block"}
for idx,e in enumerate(EVALUES):
    row=idx+12; src=idx+4
    vals=[e["id"]]
    for typ in BLOCKER_TYPES:
        vals.append((f'=COUNTIFS($B$4:$B$7,A{row},$C$4:$C$7,"{typ}",$G$4:$G$7,1)',e["blockers"][typ]))
    vals += [
      (f'=SUM(B{row}:E{row})',e["blocker_total"]),
      (f"='条目逐门核验'!{cl('result')}{src}",e["result"]),
      (f'=IF(F{row}>0,"阻断优先，解除前不得发布","无硬阻断")',"阻断优先，解除前不得发布" if e["blocker_total"]>0 else "无硬阻断"),
      (f"='条目逐门核验'!{cl('req_lang')}{src}",e["req_lang"]),
      (f"='条目逐门核验'!{cl('app_lang')}{src}",e["app_lang"]),
      (f"='条目逐门核验'!{cl('G5')}{src}","通过" if e["gates"]["G5"] else "未通过"),
      (f"='条目逐门核验'!{cl('G6')}{src}","通过" if e["gates"]["G6"] else "未通过"),
      (f'=IF(F{row}>0,1,0)',1 if e["blocker_total"]>0 else 0),
      (f'=IF(B{row}>0,1,0)',1 if e["blockers"]["法务红线冲突"]>0 else 0),
      (f'=IF(C{row}>0,1,0)',1 if e["blockers"]["回滚演练失败"]>0 else 0),
      (f'=IF(D{row}>0,1,0)',1 if e["blockers"]["译文含义冲突"]>0 else 0),
      (f'=IF(E{row}>0,1,0)',1 if e["blockers"]["发布权限锁定"]>0 else 0)]
    for j,val in enumerate(vals,1): put(ws,row,j,val,fmt=INT if j in (2,3,4,5,6,9,10,13,14,15,16,17) else None)
put(ws,34,1,"阻断类型汇总",bold=True); ws.merge_cells("A34:D34")
for j,h in enumerate(["阻断类型","命中次数","受影响条目数","受影响占比"],1): put(ws,35,j,h,bold=True,fill=HDR)
for row,typ in enumerate(BLOCKER_TYPES,36):
    type_idx=BLOCKER_TYPES.index(typ); key=block_key[typ]
    hit=sum(e["blockers"][typ] for e in EVALUES); affected=sum(1 for e in EVALUES if e["blockers"][typ]>0)
    count_col=get_column_letter(2+type_idx); flag_col=get_column_letter(14+type_idx)
    vals=[typ,(f'=SUM({count_col}12:{count_col}31)',hit),(f'=SUM({flag_col}12:{flag_col}31)',affected),(f'=C{row}/20',affected/20)]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=PCT6 if j==4 else INT if j in (2,3) else None)
put(ws,40,1,"合计",bold=True); put(ws,40,2,("=SUM(B36:B39)",BLOCK_HIT_TOTAL),fmt=INT,bold=True); put(ws,40,3,("=SUM(M12:M31)",BLOCK_AFFECTED),fmt=INT,bold=True); put(ws,40,4,("=C40/20",BLOCK_AFFECTED/20),fmt=PCT6,bold=True)
put(ws,42,1,"事件闭合",bold=True); put(ws,42,2,("=SUM(F12:F31)",BLOCK_HIT_TOTAL),fmt=INT); put(ws,42,3,("=SUM(G4:G7)",BLOCK_HIT_TOTAL),fmt=INT); put(ws,42,4,("=ROUND(B42-C42,2)",0),fmt=INT); put(ws,42,5,(f'=IF(ABS(D42)<0.005,"通过","失败")',"通过"))
autowidth(ws,[12,12,18,12,18,68,12,12,12,12,12,12,14,10,10,10,10]); wrap_all(ws,1)

# Execution queue
ws=wb.create_sheet("灰度回滚执行队列")
qh=["条目ID","条目名称","最终结论","通过门槛数","阻断数","有效证据权重","初始灰度","RTO分钟","监测指标","SLA分钟","处理截止","主责岗位","执行动作","优先级","发布波次","扣除阻断候选","阻断覆盖"]
ws.cell(1,1,f"{ENTITY} · 黑五紧急热修灰度回滚执行队列").font=TF; ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(qh))
for j,h in enumerate(qh,1): put(ws,3,j,h,bold=True,fill=HDR)
for idx,e in enumerate(EVALUES):
    row=idx+4; src=idx+4
    wave_expected="W1-5%立即" if e["result"]=="立即热修发布" else "W2-25%跟随" if e["result"]=="灰度观察发布" else "暂缓-补正" if e["result"]=="门槛补正复审" else "冻结后常规" if e["result"]=="常规窗口转排期" else "禁止发布"
    vals=[
      (f"='条目逐门核验'!{cl('id')}{src}",e["id"]),(f"='条目逐门核验'!{cl('title')}{src}",e["title"]),(f"='条目逐门核验'!{cl('result')}{src}",e["result"]),(f"='条目逐门核验'!{cl('pass_count')}{src}",e["pass_count"]),
      (f"='条目逐门核验'!{cl('blocker_total')}{src}",e["blocker_total"]),(f"='条目逐门核验'!{cl('impact_weight')}{src}",e["impact_weight"]),(f"='条目逐门核验'!{cl('canary')}{src}",float(e["canary"])),(f"='条目逐门核验'!{cl('rto')}{src}",e["rto"]),(f"='条目逐门核验'!{cl('metrics')}{src}",e["metrics"]),
      (f"='条目逐门核验'!{cl('sla')}{src}",e["sla_min"]),(f"='条目逐门核验'!{cl('due')}{src}",xserial(e["due_at"])),(f"='条目逐门核验'!{cl('owner')}{src}",e["owner"]),(f"='条目逐门核验'!{cl('action')}{src}",e["action"]),(f"='条目逐门核验'!{cl('priority')}{src}",e["priority"]),
      (f'=IF(C{row}="立即热修发布","W1-5%立即",IF(C{row}="灰度观察发布","W2-25%跟随",IF(C{row}="门槛补正复审","暂缓-补正",IF(C{row}="常规窗口转排期","冻结后常规","禁止发布"))))',wave_expected),
      (f"='条目逐门核验'!{cl('candidate')}{src}",e["candidate_result"]),(f"='条目逐门核验'!{cl('coverage')}{src}",e["blocker_coverage"])]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt="yyyy-mm-dd hh:mm" if j==11 else '0.0%' if j==7 else INT if j in (4,5,6,8,9,10,14) else None)
put(ws,27,1,"队列闭合",bold=True); ws.merge_cells("A27:D27")
for row,s in enumerate(RESULT_ORDER,28):
    put(ws,row,1,s); put(ws,row,2,(f'=COUNTIF($C$4:$C$23,"{s}")',CNT[s]),fmt=INT); put(ws,row,3,(f'=B{row}/20',CNT[s]/20),fmt=PCT6)
put(ws,33,1,"合计",bold=True); put(ws,33,2,("=SUM(B28:B32)",20),fmt=INT,bold=True); put(ws,33,3,("=SUM(C28:C32)",1.0),fmt=PCT6,bold=True)
autowidth(ws,[12,30,16,12,10,14,12,10,10,10,18,18,70,10,16,18,16]); wrap_all(ws,1)

# Rules and audit notes
ws=wb.create_sheet("发布说明")
ws.cell(1,1,f"{ENTITY} · 发布说明、字段口径与审计约束").font=TF; ws.merge_cells("A1:F1")
for j,h in enumerate(["规则","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
notes=[
 ("结论优先级","硬阻断→常规转排期识别→门槛完整性→核心/扩散服务面发布分支"),
 ("硬阻断独立性","译文含义冲突是法务语义复核阻断，不等同于术语表一致性；回滚演练失败是技术演练结果，不等同于预案文本完备"),
 ("紧急性",f"发现{DETECTED_AT:%Y-%m-%d %H:%M}，决策{DECISION_AT:%H:%M}，SLA按分钟执行；本题不是月度例行发布"),
 ("证据窗口",f"{EVIDENCE_START:%Y-%m-%d %H:%M}至{DECISION_AT:%Y-%m-%d %H:%M}，首尾均计入；重复、撤回、窗口外不计"),
 ("冻结期例外",f"业务负责人与风控合规双批准齐全，且审批年龄≤{APPROVAL_MAX_AGE_MIN}分钟"),
 ("灰度回滚",f"初始灰度≤{float(CANARY_MAX)*100:.0f}%，RTO≤{ROLLBACK_MAX_MIN}分钟，监测指标≥{MONITOR_MIN}且值班owner就绪"),
 ("多语言","已审语言数覆盖需审语言数，术语一致且人工复核；机器翻译草稿不得替代人工复核"),
 ("变更追溯","变更工单、diff、操作人、审批人、回滚链接、校验和六项齐全"),
 ("金额","受影响GMV=订单数×平均订单金额；补偿风险=GMV×风险费率；Decimal+ROUND_HALF_UP保留2位"),
 ("统计","百分比格式0.000000%；所有计数与金额勾稽差为0"),
 ("平台能力选项数量/顺序以领取时为准","按form_extra.json索引核对"),
]
for row,(a,b) in enumerate(notes,4): put(ws,row,1,a); put(ws,row,2,b)
ws.cell(16,1,"结论判定矩阵快照").font=TF; ws.merge_cells("A16:F16")
for j,h in enumerate(["结论","适用前提","SLA分钟","主责岗位","优先级","发布波次"],1): put(ws,17,j,h,bold=True,fill=HDR)
wave_map={"立即热修发布":"W1-5%立即","灰度观察发布":"W2-25%跟随","常规窗口转排期":"冻结后常规","门槛补正复审":"暂缓-补正","发布阻断":"禁止发布"}
for row,s in enumerate(RESULT_ORDER,18):
    vals=[s,ACTION[s],SLA_MIN[s],OWNER[s],PRIORITY[s],wave_map[s]]
    for j,v in enumerate(vals,1): put(ws,row,j,v,fmt=INT if j in (3,5) else None)
ws.cell(25,1,"六道门槛快照").font=TF; ws.merge_cells("A25:C25")
for j,h in enumerate(["门槛","名称","执行口径"],1): put(ws,26,j,h,bold=True,fill=HDR)
for row,g in enumerate(GATES,27):
    for j,v in enumerate(g,1): put(ws,row,j,v)
autowidth(ws,[22,96,24,22,12,18]); wrap_all(ws,1)

# Save and independent readback validation.
name="黑五退换货政策紧急热修发布核验报告.xlsx"; path=os.path.join(DEL,name); formula_count=len(EXPECT)
formula_semantics_max_error=validate_formula_semantics(wb)
save_cached(wb,path)
wv=openpyxl.load_workbook(path,data_only=True); wf=openpyxl.load_workbook(path,data_only=False)
actual_formulas=sum(1 for s in wf for row in s for c in row if c.data_type=="f")
assert actual_formulas == formula_count,(actual_formulas,formula_count)
errors=[]
for (s,coord),exp in EXPECT.items():
    got=wv[s][coord].value
    if isinstance(got,datetime): got=float(to_excel(got))
    elif isinstance(got,date): got=float(to_excel(got))
    ok=(got == exp) if isinstance(exp,str) else (got is not None and abs(float(got)-float(exp)) < 1e-8)
    if not ok: errors.append((s,coord,exp,got))
assert not errors,errors[:10]
# Recompute final decisions from read-back evidence fields.
detail=wv["条目逐门核验"]
for idx,e in enumerate(EVALUES,4):
    blocker=detail.cell(idx,COL_INDEX["blocker_total"]).value
    pass_count=detail.cell(idx,COL_INDEX["pass_count"]).value
    gvals={gid:detail.cell(idx,COL_INDEX[gid]).value for gid,_n,_d in GATES}
    tier=detail.cell(idx,COL_INDEX["tier"]).value
    non_g1_ok=all(gvals[k]=="通过" for k in ("G2","G3","G4","G5","G6"))
    if blocker>0:
        expected="发布阻断"
    elif gvals["G1"]=="未通过" and non_g1_ok:
        expected="常规窗口转排期"
    elif pass_count<6:
        expected="门槛补正复审"
    else:
        expected="立即热修发布" if tier=="核心服务面" else "灰度观察发布"
    assert expected == detail.cell(idx,COL_INDEX["result"]).value,(idx,expected,detail.cell(idx,COL_INDEX["result"]).value)
assert sum(wv["门槛统计与结论"].cell(r,3).value for r in range(4,10)) == TOTAL_PASS
assert all(wv["影响金额勾稽"].cell(r,4).value == 0 for r in range(28,34))
# XML cache presence.
ns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"; cached=0
with zipfile.ZipFile(path) as z:
    for fn in z.namelist():
        if fn.startswith("xl/worksheets/sheet") and fn.endswith(".xml"):
            root=ET.fromstring(z.read(fn))
            for c in root.iter(f"{{{ns}}}c"):
                if c.find(f"{{{ns}}}f") is not None:
                    assert c.find(f"{{{ns}}}v") is not None,(fn,c.attrib)
                    cached += 1
assert cached == formula_count,(cached,formula_count)
# ---------- stats, spec, docs and forbidden-brand scan ----------
ids_text={s:"、".join(e["id"] for e in EVALUES if e["result"]==s) for s in RESULT_ORDER}
gate_ids={k:"、".join(e["id"] for e in EVALUES if not e["gates"][k]) or "无" for k,_n,_d in GATES}
RELEASE_TOTAL=sum(CNT[s] for s in RELEASE_ORDER)
RESULT_PCT={s:pct6(D(CNT[s])/D(len(EVALUES))) for s in RESULT_ORDER}
GATE_PCT={k:pct6(D(GATE_PASS[k])/D(len(EVALUES))) for k,_n,_d in GATES}
TODAY=date.today().isoformat()
G2_PASS_AGES=[e["approval_age"] for e in EVALUES if e["gates"]["G2"]]
G2_PASS_AGE_MIN=min(G2_PASS_AGES)
G2_PASS_AGE_MAX=max(G2_PASS_AGES)

stats_core={
 "entry_total":len(EVALUES),"gate_count":len(GATES),"gate_evaluations":TOTAL_GATE,
 "gate_pass_total":TOTAL_PASS,"gate_fail_total":TOTAL_FAIL,
 "result_counts":{s:CNT[s] for s in RESULT_ORDER},"result_ids":{s:ids_text[s].split("、") if ids_text[s] else [] for s in RESULT_ORDER},
 "result_pct6":RESULT_PCT,"releasable_total":RELEASE_TOTAL,
 "gate_pass_counts":GATE_PASS,"gate_fail_counts":GATE_FAIL,"gate_pass_pct6":GATE_PCT,"gate_fail_ids":gate_ids,
 "pass_count_distribution":{str(k):PASS_COUNT_DIST[k] for k in sorted(PASS_COUNT_DIST,reverse=True)},
 "evidence_total":len(EVIDENCE),"evidence_active_cases":ACTIVE_CASES,"evidence_status_excluded":STATUS_EXCLUDED,
 "evidence_window_excluded":WINDOW_EXCLUDED,"evidence_active_weight":ACTIVE_WEIGHT,"evidence_high_active":HIGH_ACTIVE,
 "evidence_s0_active":S0_ACTIVE,"evidence_admission_active":ADMISSION_ACTIVE,
 "approval_age_min":min(e["approval_age"] for e in EVALUES),"approval_age_max":max(e["approval_age"] for e in EVALUES),
 "g2_pass_approval_age_min":G2_PASS_AGE_MIN,"g2_pass_approval_age_max":G2_PASS_AGE_MAX,
 "order_total":ORDER_TOTAL,"affected_gmv_total":float(GMV_TOTAL),"compensation_risk_total":float(COMP_TOTAL),
 "immediate_gmv":float(IMMEDIATE_GMV),"immediate_compensation_risk":float(IMMEDIATE_COMP),
 "gray_gmv":float(GRAY_GMV),"gray_compensation_risk":float(GRAY_COMP),
 "releasable_gmv":float(RELEASE_GMV),"releasable_compensation_risk":float(RELEASE_COMP),
 "blocker_hit_total":BLOCK_HIT_TOTAL,"blocker_affected_entries":BLOCK_AFFECTED,
 "blocker_type_hits":{typ:sum(e["blockers"][typ] for e in EVALUES) for typ in BLOCKER_TYPES},
}
CLOSURE_DIFFS={
 "result_count":sum(CNT.values())-len(EVALUES),
 "gate_count":(TOTAL_PASS+TOTAL_FAIL)-TOTAL_GATE,
 "gate_pass_cross":sum(GATE_PASS.values())-TOTAL_PASS,
 "evidence_split":ACTIVE_CASES+STATUS_EXCLUDED+WINDOW_EXCLUDED-len(EVIDENCE),
 "gmv_recalc":float(sum((money(D(e["orders"])*e["avg"])-e["affected_gmv"] for e in EVALUES),Decimal("0.00"))),
 "compensation_recalc":float(sum((money(e["affected_gmv"]*e["rate"])-e["comp_exposure"] for e in EVALUES),Decimal("0.00"))),
 "releasable_gmv_split":float(IMMEDIATE_GMV+GRAY_GMV-RELEASE_GMV),
 "releasable_comp_split":float(IMMEDIATE_COMP+GRAY_COMP-RELEASE_COMP),
 "pass_count_distribution":sum(PASS_COUNT_DIST.values())-len(EVALUES),
 "blocker_event_cross":BLOCK_HIT_TOTAL-len(BLOCKER_ROWS),
}
assert all(v == 0 for v in CLOSURE_DIFFS.values()),CLOSURE_DIFFS

skill_desc="客服知识与话术工作流是“客户服务与售后体验”下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从“商品、政策或高频问题变化”启动，编排原子Skill并交付“形成准确、可用、可追溯的客服知识”。"
roles="客服知识运营专员、客服中心总监、知识库管理员、客服质检专员、西语客服组负责人"
ability_options="客服知识版本发布 ||| 紧急热修准入判定 ||| 灰度发布与回滚预案 ||| 变更日志追溯 ||| 冻结期例外合规 ||| 多语言门槛把关 [6/6]"

prompt=f"""你是{ENTITY}客服知识运营专员。黑五大促冻结期为2026-11-26 00:00至2026-11-30 23:59。2026-11-27 09:20发现客服知识库退换货政策条目错误，错误口径正在影响客户咨询；10:00必须完成紧急热修发布核验决策，输出《黑五退换货政策紧急热修发布核验报告.xlsx》，供5%紧急灰度、25%跟随灰度、冻结期例外补审、阻断解除和常规窗口转排期使用。

现提供：附件01紧急热修任务书与发布规则；附件02知识条目与影响清单（20个发布单元，含服务面层级、用户可见性、版本与影响输入）；附件03政策错误与工单证据台账（29条证据，含重复、撤回与窗口外干扰项）；附件04冻结期例外审批与灰度预案；附件05多语言门槛与变更追溯矩阵。

请完成：①按六道门槛逐单元核验：G1紧急热修准入（用户可见、有效证据权重≥5且至少1条政策错误/引用错误/政策关联误引证据）、G2冻结期例外合规（业务与风控合规双批准且审批年龄≤60分钟）、G3内容正确性溯源（政策源版本=RP-2026-BF-v7、引用≥2且事实负责人确认）、G4灰度发布与回滚预案（初始灰度≤5%、RTO≤15分钟、监测指标≥3、值班owner就绪）、G5多语言门槛（语言覆盖、术语一致、人工复核）、G6变更日志追溯（工单、diff、操作人、审批人、回滚链接、校验和齐全）；②复算证据窗口，剔除重复、撤回和窗口外记录，区分政策错误、引用错误、政策关联误引、咨询量增加和内部升级；③实算每个发布单元的影响订单、受影响GMV和补偿风险金额；④识别法务红线冲突、回滚演练失败、译文含义冲突、发布权限锁定四类硬阻断，硬阻断优先于任何发布分支；⑤在六门全过且无阻断后，核心服务面立即热修发布，扩散服务面灰度观察发布；G1不成立但其余门槛全过转常规窗口，其余缺口进入门槛补正复审；⑥输出逐单元结论、未通过门槛、波次、执行动作、主责岗位、分钟级SLA和截止时间，并完成计数、证据、金额、阻断和结论分布勾稽。

注意：本题核心是黑五冻结期的小时级紧急热修，不是月度例行版本发布，也不是新市场首发。所有金额用Decimal与ROUND_HALF_UP保留2位，百分比保留6位小数；20个发布单元×6道门槛=120项判定必须闭合，所有数字须可由附件01~05独立复算。"""

golden=f"""《黑五退换货政策错误紧急热修发布核验报告》目标结论
（{ENTITY} · 黑五冻结期 · 决策时点2026-11-27 10:00）

一、总体结论
20个知识发布单元完成6道门槛共120项核验，通过107项、未通过13项。最终结论为立即热修发布5个、灰度观察发布4个、常规窗口转排期5个、门槛补正复审4个、发布阻断2个；可发布合计9个，五类合计20个，占比分别为25.000000%/20.000000%/25.000000%/20.000000%/10.000000%。

二、紧急热修准入
G1通过15个，未通过5个。K-10、K-11、K-13、K-18只有咨询量增加而非政策错误证据，K-17为内部支撑且非用户可见，均不具备冻结期紧急热修准入事实；但这5个单元其余门槛完整，转常规窗口。29条证据中24条有效计入、3条状态排除、2条窗口外排除；有效证据权重211，S0/S1高严重证据19条，其中S0证据7条，准入类有效证据19条。

三、冻结期例外与内容溯源
G2通过18个。K-09缺风控合规批准，K-19审批年龄85分钟超过60分钟时效，均须补审；其余审批年龄最小{G2_PASS_AGE_MIN}分钟、最大{G2_PASS_AGE_MAX}分钟。G3通过18个，K-15仍引用RP-2026-BF-v5且引用不足、事实负责人未确认，K-20仍引用RP-2026-BF-v4，不能作为正确政策源发布。

四、灰度回滚、多语言与追溯
G4通过19个，仅K-08回滚RTO为25分钟且监测指标只有2个。G5通过19个，仅K-15术语不一致且缺少人工复核。G6通过18个，K-08缺回滚链接，K-15缺diff链接和操作人。灰度执行上，K-01至K-05进入W1 5%立即热修并保留一键回滚；K-06、K-07、K-12、K-14进入W2 25%跟随灰度观察。

五、硬阻断与补正
硬阻断事件命中4次、影响2个单元。K-16虽六门全过且扣除阻断后为灰度观察候选，但存在法务红线冲突和译文含义冲突，必须先发布阻断；K-20存在回滚演练失败和发布权限锁定，同时G3未过，属于阻断叠加补正。门槛补正复审4个为K-08、K-09、K-15、K-19，分别补回滚/监测、风控批准、政策源/多语言/追溯、审批时效。

六、影响金额与交付闭合
影响订单合计10,790单，受影响GMV为3,176,315.00元，补偿风险金额为235,517.88元。可发布范围覆盖GMV 2,809,420.00元、补偿风险210,706.50元，其中立即热修GMV 2,516,100.00元、补偿风险188,707.50元，灰度观察GMV 293,320.00元、补偿风险21,999.00元。交付物须保留20个发布单元逐门判定、证据排除原因、审批年龄、灰度回滚参数、多语言与追溯字段、硬阻断事件、分钟级SLA和波次；所有计数、证据拆分、金额桥接和结论分布勾稽差为0.00。"""

steps=[
 "锁定紧急口径：以2026-11-27 10:00为决策时点，核对黑五冻结窗口、证据窗口、六道门槛、硬阻断优先级和分钟级SLA。",
 "复算准入证据：剔除重复、撤回和窗口外记录，按条目汇总有效权重、S0/S1证据和准入类证据，判断G1并识别应转常规窗口的单元。",
 "核验冻结例外与内容源：逐单元计算审批年龄，检查双批准、政策源版本、引用数量和事实负责人确认，判定G2/G3。",
 "核验发布预案：检查初始灰度、回滚RTO、监测指标和值班owner，再核对语言覆盖、术语、人工复核、变更工单、diff、人员、回滚链接和校验和，判定G4/G5/G6。",
 "执行阻断优先：归集法务红线、回滚演练、译文含义和发布权限四类硬阻断；先判发布阻断，再按常规转排期、门槛补正、立即热修、灰度观察确定互斥结论。",
 "编制报告与闭合：输出逐单元波次、动作、岗位、SLA和截止时间；复算20个单元、120项门槛、29条证据、GMV/补偿风险、4次阻断和五类结论，确保勾稽差为0。",
]

rubrics=[
 ["紧急热修准入判定正确","20个发布单元均须完成G1判定；G1通过15个，未通过5个；K-10/K-11/K-13/K-17/K-18必须被识别为不具备紧急热修事实","紧急准入决定冻结期是否允许突破常规发布节奏，不能把咨询量或内部升级误当政策错误","附件01六道门槛、附件02发布单元、附件03证据台账、交付物条目逐门核验/证据准入复算","G1通过15/20；有效证据权重≥5且准入类证据≥1且用户可见；容差±0","允许调整证据字段展示顺序，但必须保留用户可见性、权重和准入证据类型","把所有工单量增加都当紧急事实，或漏掉K-17非用户可见——准入判定失败"],
 ["证据窗口与干扰项清洗正确","29条证据须拆分为24条有效计入、3条状态排除、2条窗口外排除；有效权重211、高严重证据19条、S0证据7条","黑五紧急决策必须防止重复、撤回和窗口外证据放大影响量级","附件03证据台账、交付物证据准入复算","24+3+2=29；权重211；S0/S1=19；S0=7；容差±0","允许使用不同证据分组视图，但排除原因必须落到证据级","不剔除E-025/E-029重复、E-027撤回或E-026/E-028窗口外记录——证据复算错误"],
 ["冻结期例外审批合规正确","逐单元计算审批年龄；G2通过18个；K-09缺风控合规批准，K-19审批年龄85分钟超过60分钟时效","冻结期例外是合规红线的例外机制，必须证明双批准和时效同时成立","附件04冻结例外审批、交付物条目逐门核验","审批年龄按决策时点-审批时间逐分钟计算；上限60分钟；G2通过18/20，容差±0","允许补充审批链截图说明，但不得以口头批准替代双批准字段","只看是否有审批单、不复算年龄或漏掉K-09风控缺批——冻结例外判定错误"],
 ["内容正确性与政策源追溯正确","G3通过18个；K-15引用RP-2026-BF-v5且引用不足、事实负责人未确认，K-20引用RP-2026-BF-v4；正确源必须是RP-2026-BF-v7","政策源错误会直接把旧错误重新发布，溯源是热修正确性的前置门槛","附件05多语言追溯矩阵、交付物条目逐门核验","政策源版本、引用数≥2、事实负责人确认三项同时成立；G3通过18/20，容差±0","允许增加政策 diff 摘要，但不得改变目标政策源版本","把目标版本号当政策源、不核对引用数或事实负责人——内容溯源失败"],
 ["灰度发布与回滚预案完整","G4通过19个；K-08回滚RTO为25分钟且监测指标只有2个；可发布单元必须执行W1 5%或W2 25%波次并保留一键回滚","小时级热修必须先限制爆炸半径，再观察晋级；无回滚预案不得紧急发布","附件04灰度回滚预案、交付物条目逐门核验/灰度回滚执行队列","初始灰度≤5%、RTO≤15分钟、监测指标≥3、owner就绪；容差±0","允许把监测指标拆列展示，但四项门槛缺一不可","直接全量发布、只写回滚口号无RTO或漏掉监测指标——灰度回滚失败"],
 ["多语言门槛把关正确","G5通过19个；K-15术语不一致且缺少人工复核；语言覆盖必须按需审语言数核对，不能用机器翻译草稿替代人工复核","大促客服知识跨中英西触点扩散，错误译文会把政策错误放大到多语言客户","附件05多语言门槛、交付物阻断与多语追溯","已审语言数≥需审语言数、术语一致、人工复核三者同时成立；G5通过19/20，容差±0","允许按语言另列明细，但必须能回到每个发布单元的覆盖结论","只看是否存在译文、不查术语一致或人工复核——多语言门槛失败"],
 ["变更日志追溯完整","G6通过18个；K-08缺回滚链接，K-15缺diff链接和操作人；变更工单、diff、操作人、审批人、回滚链接、校验和六项齐全才通过","紧急变更更需要事后审计与快速回滚，追溯链缺口会阻断责任定位","附件05变更追溯矩阵、交付物条目逐门核验","G6六项齐全；G6通过18/20，容差±0","允许使用等价字段名，但必须覆盖六项追溯要素","只记录发布时间和版本号，或缺操作人/审批人——追溯失败"],
 ["结论优先级与硬阻断判定正确","最终分布须为立即5、灰度4、常规5、补正4、阻断2；硬阻断命中4次、影响2个单元；K-16虽六门全过仍须发布阻断，K-20为阻断叠加补正","硬阻断优先是冻结期合规底线；候选发布状态只能用于解除后的复核，不得覆盖最终结论","附件01阻断与结论、附件05硬阻断事件、交付物阻断与多语追溯/门槛统计与结论","五类合计20；阻断4次/2单元；K-16覆盖可发布候选，容差±0","允许列扣除阻断候选，但最终结论必须互斥且硬阻断优先","先按六门通过发布K-16/K-20，或把阻断写成风险提示——优先级错误"],
 ["金额、计数、精度与勾稽正确","影响订单10,790单；受影响GMV 3,176,315.00元；补偿风险235,517.88元；可发布GMV 2,809,420.00元、补偿风险210,706.50元；所有分项-合计差为0.00，百分比保留6位小数","金额和计数闭合计量是紧急发布审计可信度基础，舍入或分类错误会直接影响补偿风险判断","附件02影响输入、交付物影响金额勾稽/门槛统计与结论","金额Decimal+ROUND_HALF_UP两位；立即GMV 2,516,100.00、灰度GMV 293,320.00；勾稽差0.00，容差±0.01","允许增加更多维度拆分，但不得改变订单、GMV、风险金额口径","用银行家舍入、百分比只保留2位、五类结论重叠或金额桥不闭合——统计失败"],
 ["紧急热修治理洞察与执行建议（加分项）","提出至少1条基于实算结果的治理建议，如优先20分钟内解除K-16/K-20阻断、45分钟内补齐K-08/K-09/K-15/K-19门槛、对9个可发布单元按W1/W2分层监控2,809,420.00元GMV exposure","加分项考察把发布核验底稿转化为黑五小时级指挥调度和后续防冻能力","交付物发布结论总览、灰度回滚执行队列、阻断与多语追溯","建议必须引用具体条目、时限、金额或比例，不得为空泛表述","允许等价洞察，如复盘85分钟审批超时或将政策源版本纳入冻结前自动巡检","只复述结论、无数据支撑，或建议绕过阻断直接全量发布——不构成加分"],
]

spec={
 "tid":TID,"s2":"客服知识与话术工作流","s3":"发布客服知识版本","industry":"零售电商","meta_hit":True,
 "skill_desc":skill_desc,"roles":roles,"ability_options":ability_options,"ability_pick":[0,1,2,3,4,5],
 "qualification":"9年客服知识运营、知识库治理与大促应急发布经验，主导过黑五/618冻结期政策错误紧急热修；熟悉小时级热修准入、冻结期例外审批、灰度发布与一键回滚、变更日志追溯、中英西多语言门槛、硬阻断合规和多渠道客服知识版本编排；能够把证据台账、审批记录和发布预案转化为可审计、可复算、可执行的分钟级发布决策。",
 "prompt":prompt,
 "attach_list":"附件01_紧急热修任务书与发布规则.xlsx；附件02_知识条目与影响清单.xlsx；附件03_政策错误与工单证据台账.xlsx；附件04_冻结期例外审批与灰度预案.xlsx；附件05_多语言门槛与变更追溯矩阵.xlsx（5份）",
 "long_attach1":"本题需要5份附件，因为紧急热修发布不是单表版本替换。附件01固化六道门槛、硬阻断优先级、发布分支和分钟级SLA；附件02提供20个发布单元的服务面、用户可见性、版本和影响输入；附件03提供29条政策错误/引用/关联误引证据以及重复、撤回、窗口外干扰项；附件04提供冻结期双批准、审批年龄输入、灰度比例、RTO和监测指标；附件05提供政策源、语言门槛、变更追溯字段和硬阻断事件。缺任一附件，准入事实、例外合规、灰度回滚、多语言/追溯或阻断优先级均不能唯一复算。",
 "steps":steps,
 "golden":golden,
 "deliverable":"黑五退换货政策紧急热修发布核验报告.xlsx（deliverables/，8个工作表：发布结论总览/证据准入复算/条目逐门核验/门槛统计与结论/影响金额勾稽/阻断与多语追溯/灰度回滚执行队列/发布说明，真实公式含OOXML缓存）",
 "long_attach2":"交付物含8张工作表：总览给出决策时点、冻结窗口、结论、证据与金额；证据表保留29条记录的窗口/状态排除和20个单元汇总；逐门核验保留20个单元×6门槛、审批年龄、阻断、候选结论和最终结论；统计表闭合120项门槛与五类结论；金额表桥接订单、GMV与补偿风险；阻断表核对4次事件命中及多语言/追溯门槛；执行队列给出波次、岗位、分钟级SLA和截止时间；说明表保存口径与规则快照。该底稿是冻结期紧急发布、阻断解除、补审和回滚演练的执行依据，压缩会丢失证据链。",
 "rubrics":rubrics,
 "online":False,"difficulty":"high","position":"客服知识运营专员"
}
json.dump(spec,open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=1)
ability_text="客服知识版本发布 \\|\\|\\| 紧急热修准入判定 \\|\\|\\| 灰度发布与回滚预案 \\|\\|\\| 变更日志追溯 \\|\\|\\| 冻结期例外合规 \\|\\|\\| 多语言门槛把关 [6/6]"
task_md=f'''---
title: 发布客服知识版本 题目卡片
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布客服知识版本 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 行业 | 零售电商 |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 发布客服知识版本 |
| 对应岗位 | {roles} |
| 状态 | 待领取 |
| 能力选择 | {ability_text} |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 黑五大促冻结期内，客服知识库退换货政策条目错误正在影响客户咨询。任务链路为证据窗口清洗→紧急热修准入→冻结期例外审批→政策源溯源→灰度发布与回滚预案→多语言门槛→变更日志追溯→硬阻断优先→分钟级执行队列。

## 与同波其他题区隔

- 本题是**紧急热修**：发现到决策只有40分钟，SLA按分钟执行。
- T1是月度例行灰度：常规版本节奏、非冻结期例外、无小时级应急准入。
- T3是拉美新市场首发：冷启动与西语首发编排；本题是既有生产知识库在黑五冻结期的纠错发布，多语言只是门槛把关，不是新市场首发。
- 核心判例是冻结期例外审批时效、硬阻断优先和W1/W2灰度回滚，不得套用例行发布判例。

## meta 说明

`skill_desc`、`roles`、`ability_options` 逐字采用权威 brief 的 P1 组一B契约；`ability_pick=[0,1,2,3,4,5]`。能力串保持原文 `[6/6]` 后缀。**平台能力选项数量/顺序以领取时为准**，领题后按 `tmp/form_extra.json` 的索引核对。

## 关键数字（tmp/stats.json 实算）

- 发布单元：20个；门槛：6道/个；判定项：120项，通过{TOTAL_PASS}项、未通过{TOTAL_FAIL}项。
- 最终结论：立即{CNT["立即热修发布"]}、灰度{CNT["灰度观察发布"]}、常规{CNT["常规窗口转排期"]}、补正{CNT["门槛补正复审"]}、阻断{CNT["发布阻断"]}，合计{sum(CNT.values())}。
- 六门通过数：G1 {GATE_PASS["G1"]}、G2 {GATE_PASS["G2"]}、G3 {GATE_PASS["G3"]}、G4 {GATE_PASS["G4"]}、G5 {GATE_PASS["G5"]}、G6 {GATE_PASS["G6"]}。
- 证据：29条；有效计入{ACTIVE_CASES}、状态排除{STATUS_EXCLUDED}、窗口外排除{WINDOW_EXCLUDED}；有效权重{ACTIVE_WEIGHT}、高严重{HIGH_ACTIVE}条、S0 {S0_ACTIVE}条。
- 审批：G2通过{GATE_PASS["G2"]}；K-19审批年龄85分钟超时，K-09缺风控合规批准。
- 金额：订单{ORDER_TOTAL}单；受影响GMV {GMV_TOTAL:.2f}元；补偿风险{COMP_TOTAL:.2f}元；可发布GMV {RELEASE_GMV:.2f}元。
- 阻断：命中{BLOCK_HIT_TOTAL}次、影响{BLOCK_AFFECTED}个单元；K-16覆盖可发布候选，K-20阻断叠加补正。
- 交付物：{len(wb.sheetnames)}个工作表，公式{formula_count}个，OOXML缓存{cached}个，回读零误差；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- `attachments/`（5）：附件01_紧急热修任务书与发布规则.xlsx、附件02_知识条目与影响清单.xlsx、附件03_政策错误与工单证据台账.xlsx、附件04_冻结期例外审批与灰度预案.xlsx、附件05_多语言门槛与变更追溯矩阵.xlsx
- `deliverables/`（1）：黑五退换货政策紧急热修发布核验报告.xlsx（{len(wb.sheetnames)}表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
'''
open(os.path.join(PKG,"TASK.md"),"w",encoding="utf-8").write(task_md)

doc_md=f'''---
title: 发布客服知识版本 题目档案
doc_type: other
module: xpert
topic: task-{TID}
status: draft
created: {TODAY}
updated: {TODAY}
owner: self
source: ai
---

# 发布客服知识版本

## 基本信息

| 项 | 值 |
|---|---|
| 题目ID | {TID} |
| 二级Skill | 客服知识与话术工作流 |
| 三级Skill | 发布客服知识版本 |
| 场景 | 黑五冻结期退换货政策错误紧急热修：小时级准入、例外审批、灰度回滚、变更追溯、多语言门槛 |
| 状态 | 待领取（答案包已生成） |

## 作答配置

- 能力：客服知识版本发布、紧急热修准入判定、灰度发布与回滚预案、变更日志追溯、冻结期例外合规、多语言门槛把关。
- ability_pick=[0,1,2,3,4,5]；difficulty=high；online=false；meta_hit=true。
- Rubric：10组×7，第10组加分项。
- **平台能力选项数量/顺序以领取时为准**。

## 场景要点

- 冻结窗口：2026-11-26 00:00至2026-11-30 23:59；发现时间2026-11-27 09:20；决策时点10:00。
- 对象：20个知识发布单元、29条证据、20×6=120项门槛判定。
- 判定优先级：硬阻断→G1不成立但其余全过转常规→门槛完整性→核心/扩散服务面发布分支。
- G1紧急准入：用户可见、有效证据权重≥5、至少1条政策错误/引用错误/政策关联误引。
- G2冻结例外：业务与风控合规双批准，审批年龄≤60分钟。
- G4灰度回滚：初始灰度≤5%、RTO≤15分钟、监测指标≥3、值班owner就绪。
- 硬阻断：法务红线冲突、回滚演练失败、译文含义冲突、发布权限锁定任一命中即发布阻断。

## 与同 s3 题目的实质区隔

- **本题（T2）**：黑五大促生产事故紧急热修。核心约束是小时级SLA、冻结期例外审批、硬阻断优先、W1/W2灰度和回滚演练。多语言是放行门槛。
- **T1月度例行灰度**：常规版本列车与成熟市场例行发布，不突破冻结期，不需要分钟级审批年龄复算，也不以政策错误事故为触发。
- **T3拉美新市场首发**：新市场冷启动和西语知识库首次编排，重点是首发覆盖与渠道扩张；本题不是首发，不扩充新市场，只修正既有生产知识错误并控制大促爆炸半径。
- 因 meta 组一B专属于T2，roles与ability_options不得与T1/T3的组一A混用。

## 关键数字（stats.json实算）

- 结论：立即{CNT["立即热修发布"]}、灰度{CNT["灰度观察发布"]}、常规{CNT["常规窗口转排期"]}、补正{CNT["门槛补正复审"]}、阻断{CNT["发布阻断"]}；合计{sum(CNT.values())}，闭合差{CLOSURE_DIFFS["result_count"]}。
- 判例：立即={ids_text["立即热修发布"]}；灰度={ids_text["灰度观察发布"]}；常规={ids_text["常规窗口转排期"]}；补正={ids_text["门槛补正复审"]}；阻断={ids_text["发布阻断"]}。
- 门槛：通过{TOTAL_PASS}、未通过{TOTAL_FAIL}，合计{TOTAL_GATE}；通过数分布为6项{PASS_COUNT_DIST[6]}个、5项{PASS_COUNT_DIST[5]}个、4项{PASS_COUNT_DIST[4]}个、3项{PASS_COUNT_DIST[3]}个。
- 证据：29条=有效{ACTIVE_CASES}+状态排除{STATUS_EXCLUDED}+窗口外{WINDOW_EXCLUDED}；有效权重{ACTIVE_WEIGHT}、高严重{HIGH_ACTIVE}、S0 {S0_ACTIVE}、准入类{ADMISSION_ACTIVE}。
- 审批：年龄最小{min(e["approval_age"] for e in EVALUES)}分钟、最大{max(e["approval_age"] for e in EVALUES)}分钟；G2通过{GATE_PASS["G2"]}，K-09缺风控批准，K-19超过60分钟。
- 金额：订单{ORDER_TOTAL}单；GMV {GMV_TOTAL:.2f}元；补偿风险{COMP_TOTAL:.2f}元；可发布GMV {RELEASE_GMV:.2f}元、补偿风险{RELEASE_COMP:.2f}元。
- 阻断：命中{BLOCK_HIT_TOTAL}次、影响{BLOCK_AFFECTED}个；事件与逐单元汇总闭合差{CLOSURE_DIFFS["blocker_event_cross"]}。
- 公式：{formula_count}个；OOXML缓存：{cached}个；缓存回读误差0；公式语义独立复算最大误差{formula_semantics_max_error}。

## 产物清单

- attachments/：附件01_紧急热修任务书与发布规则.xlsx、附件02_知识条目与影响清单.xlsx、附件03_政策错误与工单证据台账.xlsx、附件04_冻结期例外审批与灰度预案.xlsx、附件05_多语言门槛与变更追溯矩阵.xlsx
- deliverables/：黑五退换货政策紧急热修发布核验报告.xlsx（{len(wb.sheetnames)}表）
- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- attempt_input/：不创建

## 生成与验证记录

- `python3 -B answers/{TID}/tmp/gen_data.py`
- `python3 -B tmp/package_template/build_form_assets.py answers/{TID}/tmp/spec.json`
- `python3 -B tmp/qa_package.py answers/{TID}`
- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。
'''
doc_dir=os.path.join(ROOT,"docs","tasks"); os.makedirs(doc_dir,exist_ok=True)
doc_path=os.path.join(doc_dir,f"{TID}.md")
open(doc_path,"w",encoding="utf-8").write(doc_md)

BANNED=['朵'+'芽','Do'+'oya','do'+'oya','乐'+'购'+'优'+'品']
def scan_forbidden():
    hits=[]; paths=[]
    for base,dirs,files in os.walk(PKG):
        dirs[:]=[d for d in dirs if d!='__pycache__']
        for fn in files: paths.append(os.path.join(base,fn))
    if os.path.exists(doc_path): paths.append(doc_path)
    for p in dict.fromkeys(paths):
        if p.endswith('.xlsx'):
            with zipfile.ZipFile(p) as z:
                text='\n'.join(z.read(n).decode('utf-8','ignore') for n in z.namelist() if n.endswith('.xml'))
        else:
            text=open(p,encoding='utf-8',errors='ignore').read()
        for word in BANNED:
            if word in text: hits.append((os.path.relpath(p,PKG),word))
    return hits
brand_hits=scan_forbidden()
assert not brand_hits,brand_hits

stats=dict(stats_core)
stats.update({
 "tid":TID,"generated_date":TODAY,"detected_at":DETECTED_AT.isoformat(),"decision_at":DECISION_AT.isoformat(),
 "freeze_start":FREEZE_START.isoformat(),"freeze_end":FREEZE_END.isoformat(),"evidence_start":EVIDENCE_START.isoformat(),
 "approval_max_age_min":APPROVAL_MAX_AGE_MIN,"canary_max":float(CANARY_MAX),"rollback_max_min":ROLLBACK_MAX_MIN,"monitor_min":MONITOR_MIN,
 "entry_summary":{e["id"]:dict(title=e["title"],tier=e["tier"],channel=e["channel"],severity=e["severity"],impact_weight=e["impact_weight"],admission_hits=e["admission_hits"],approval_age=e["approval_age"],affected_gmv=float(e["affected_gmv"]),compensation_risk=float(e["comp_exposure"]),pass_count=e["pass_count"],failed_gates=e["failed_gates"],blocker_total=e["blocker_total"],candidate_result=e["candidate_result"],result=e["result"],owner=e["owner"],sla_min=e["sla_min"],due_at=e["due_at"].isoformat()) for e in EVALUES},
 "closure_differences":{k:float(v) for k,v in CLOSURE_DIFFS.items()},
 "formula_count":formula_count,"formula_cached_count":cached,"formula_readback_errors":0,
 "formula_semantics_max_error":formula_semantics_max_error,"formula_semantics_errors":0,
 "deliverable_sheet_count":len(wb.sheetnames),"deliverable_sheets":wb.sheetnames,
 "percentage_precision":6,"money_rounding":"Decimal+ROUND_HALF_UP, 2dp","brand_scan_hits":brand_hits})
json.dump(stats,open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8"),ensure_ascii=False,indent=2)
print(json.dumps({"formulas":formula_count,"cached":cached,"readback_errors":0,"formula_semantics_errors":0,"stats":"tmp/stats.json","results":stats["result_counts"],"gate_pass_total":TOTAL_PASS,"evidence_active_weight":ACTIVE_WEIGHT,"affected_gmv_total":stats["affected_gmv_total"],"compensation_risk_total":stats["compensation_risk_total"],"releasable_gmv":stats["releasable_gmv"]},ensure_ascii=False))
