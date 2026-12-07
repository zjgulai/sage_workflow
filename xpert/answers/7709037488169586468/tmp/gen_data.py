#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037488169586468 零售产品需求与发布工作流 > 跟踪产品开发状态
场景：棉朵BloomBaby 双11大促技术保障项目群（4条并行工作线：WS-01结算链路
稳定性 / WS-02库存同步中台 / WS-03推送中台 / WS-04客服工单系统升级），
W42周报状态跟踪 + RAG判级 + 风险升级。基准日 2025-10-17，大促日 2025-11-11。
与参考题（7705057240407822090 春季新品开发里程碑跟踪）差异：数字化产品
研发项目群 vs 实体新品管线；交付物加权完成度+RAG判级 vs 里程碑二元完成+
上市风险分档；多周快照趋势+风险登记册升级级别 vs 变更日志+供应商佐证。
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
规则口径（附件04权威）：
  TG-01 逾期=计划完成日<基准日 且 实际完成日为空 且 状态!=已完成；滞后=基准日-计划日
  TG-02 进度=Σ交付物权重×完成度%；权重 D1~D6=10/15/30/20/15/10；偏差=计划-实际(pp)
  TG-03 RAG：红=任一(阻塞交付物/最大滞后>10天/偏差>15pp/未关闭P0>=1)；
       黄=无红且任一(滞后1~10天/偏差5~15pp/未关闭P1>=2/需求验收率<80%)；绿=其余；红优先于黄
  TG-04 需求验收率=已验收需求数/本期计划需求数
  TG-05 风险分=概率×影响(高3/中2/低1)；>=6重大->L3技术委员会，4~5中等->L2项目群例会，
       <=3一般->L1项目内；已关闭不升级。项目级：RAG红->L2；连续两周红或未关闭P0->L3
  TG-06 附件02周报表为唯一权威；会议纪要不改变周报数值，冲突以周报为准并列差异核对
  TG-07 趋势=本周RAG vs W41快照；连续两周红->强制L3
  TG-08 交付口径=4工作线全覆盖、24条交付物明细、汇总计数与明细一致
"""
import json, os, sys
from collections import Counter
from datetime import date

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE

ASOF = date(2025, 10, 17)          # W42 周报基准日
DDAY = date(2025, 11, 11)          # 双11大促日
WEIGHT = {"D1": 10, "D2": 15, "D3": 30, "D4": 20, "D5": 15, "D6": 10}

def D(s):
    return date(*map(int, s.split("-"))) if s else None

# ============================================================
# 附件01 项目群台账与WBS计划
# (工作线, 项目名, 负责人, 目标就绪日)
# ============================================================
WORKSTREAMS = [
    ("WS-01", "结算链路稳定性保障", "程一帆", "2025-11-06"),
    ("WS-02", "库存同步中台", "柳青", "2025-11-04"),
    ("WS-03", "推送中台", "高鸣", "2025-11-05"),
    ("WS-04", "客服工单系统升级", "宋洁", "2025-11-03"),
]
WS_NAME = {w[0]: w[1] for w in WORKSTREAMS}

# (工作线, 交付物, 名称, 计划完成日, 计划完成度%, 实际完成度%, 实际完成日, 状态, 备注)
TASKS = [
    # WS-01 结算链路稳定性保障 —— 目标 RAG=绿（按计划）
    ("WS-01", "D1", "需求冻结与保障范围基线评审", "2025-09-12", 100, 100, "2025-09-12", "已完成", ""),
    ("WS-01", "D2", "技术方案评审（限流/降级预案）", "2025-09-26", 100, 100, "2025-09-28", "已完成", ""),
    ("WS-01", "D3", "核心开发（支付超时治理+自动对账）", "2025-10-10", 100, 100, "2025-10-12", "已完成", ""),
    ("WS-01", "D4", "联调测试（支付渠道+优惠叠加）", "2025-10-24", 40, 40, None, "进行中", ""),
    ("WS-01", "D5", "全链路压测（峰值8k TPS）", "2025-10-31", 0, 0, None, "未开始", ""),
    ("WS-01", "D6", "上线就绪评审（灰度方案签核）", "2025-11-06", 0, 0, None, "未开始", ""),
    # WS-02 库存同步中台 —— 目标 RAG=黄（D4逾期1天+偏差8pp）
    ("WS-02", "D1", "需求冻结", "2025-09-15", 100, 100, "2025-09-15", "已完成", ""),
    ("WS-02", "D2", "方案评审（WMS→OMS→前台同步拓扑）", "2025-09-30", 100, 100, "2025-10-02", "已完成", ""),
    ("WS-02", "D3", "核心开发（增量同步+幂等回放）", "2025-10-12", 100, 100, "2025-10-16", "已完成", "晚4天完成，不计逾期"),
    ("WS-02", "D4", "联调测试（WMS对接+三地一致性）", "2025-10-16", 100, 60, None, "进行中", "MT-01纪要声称已完成，与周报冲突（TG-06）"),
    ("WS-02", "D5", "大促峰值压测（库存洪峰）", "2025-10-28", 0, 0, None, "未开始", ""),
    ("WS-02", "D6", "上线就绪评审", "2025-11-04", 0, 0, None, "未开始", ""),
    # WS-03 推送中台 —— 目标 RAG=红（D3阻塞）
    ("WS-03", "D1", "需求冻结", "2025-09-10", 100, 100, "2025-09-10", "已完成", ""),
    ("WS-03", "D2", "方案评审（分群触达+频控策略）", "2025-09-25", 100, 100, "2025-09-26", "已完成", ""),
    ("WS-03", "D3", "核心开发（分群触达+落地页路由）", "2025-10-08", 100, 70, None, "阻塞", "推送SDK个保合规适配未完成（RK-03）"),
    ("WS-03", "D4", "联调测试", "2025-10-22", 0, 0, None, "未开始", "依赖D3解除阻塞"),
    ("WS-03", "D5", "频控演练+到达率压测", "2025-10-30", 0, 0, None, "未开始", ""),
    ("WS-03", "D6", "上线就绪评审", "2025-11-05", 0, 0, None, "未开始", ""),
    # WS-04 客服工单系统升级 —— 目标 RAG=红（滞后12天+P0未关闭）
    ("WS-04", "D1", "需求冻结", "2025-09-18", 100, 100, "2025-09-22", "已完成", ""),
    ("WS-04", "D2", "方案评审（NLP分流+SLA计时）", "2025-10-02", 100, 100, "2025-10-10", "已完成", ""),
    ("WS-04", "D3", "核心开发（智能分流+SLA计时）", "2025-10-05", 100, 80, None, "进行中", "NLP模型V2回归中"),
    ("WS-04", "D4", "联调测试（CRM+IM对接）", "2025-10-20", 40, 10, None, "进行中", "计划日未到，不计逾期"),
    ("WS-04", "D5", "工单洪峰演练", "2025-10-29", 0, 0, None, "未开始", ""),
    ("WS-04", "D6", "上线就绪评审", "2025-11-03", 0, 0, None, "未开始", ""),
]

# 附件02 sheet2 W41快照（W41基准日2025-10-10）
W41 = [
    ("WS-01", "绿", 55, 0, "按计划推进"),
    ("WS-02", "绿", 58, 0, "按计划推进"),
    ("WS-03", "黄", 40, 2, "D3逾期2天（计划10-08）"),
    ("WS-04", "红", 45, 5, "D3逾期5天+P0缺陷未关闭（DF-15，10-13已关闭）"),
]

# 附件02 sheet3 需求验收统计（本期计划需求/已验收）
REQS = {"WS-01": (18, 16), "WS-02": (22, 18), "WS-03": (15, 9), "WS-04": (20, 14)}

# ============================================================
# 附件03 缺陷与阻塞问题清单
# (编号, 工作线, 严重级别, 问题描述, 发现日, 关闭日, 状态)
# ============================================================
DEFECTS = [
    ("DF-01", "WS-01", "P2", "对账文件导出字段缺失（缺渠道手续费列）", "2025-10-12", None, "未关闭"),
    ("DF-02", "WS-01", "P2", "结算监控看板币种显示错误（USD/CNY混用）", "2025-10-15", None, "未关闭"),
    ("DF-03", "WS-01", "P2", "超时告警阈值文案错误", "2025-10-08", "2025-10-11", "已关闭"),
    ("DF-04", "WS-02", "P1", "库存快照字段映射错误（可售/锁定串列）", "2025-10-10", None, "未关闭"),
    ("DF-05", "WS-02", "P1", "增量同步延迟实测8min超过SLA 5min", "2025-10-14", None, "未关闭"),
    ("DF-06", "WS-02", "P2", "库存流水号重复日志刷屏", "2025-10-09", "2025-10-13", "已关闭"),
    ("DF-07", "WS-03", "P1", "分群标签同步失败（人群包无法落库）", "2025-10-06", None, "未关闭"),
    ("DF-08", "WS-03", "P1", "落地页路由白屏（安卓低版本）", "2025-10-11", None, "未关闭"),
    ("DF-09", "WS-03", "P1", "频控计数器漂移（跨日累计多计）", "2025-10-15", None, "未关闭"),
    ("DF-10", "WS-04", "P0", "工单创建接口超时 P95=3.2s>目标1s", "2025-10-15", None, "未关闭"),
    ("DF-11", "WS-04", "P1", "SLA计时器重复触发", "2025-10-09", None, "未关闭"),
    ("DF-12", "WS-04", "P1", "NLP分流准确率实测78%<目标85%", "2025-10-13", None, "未关闭"),
    ("DF-13", "WS-04", "P2", "工单导出CSV乱码", "2025-10-06", "2025-10-12", "已关闭"),
    ("DF-14", "WS-03", "P2", "推送到达率统计口径异常", "2025-10-05", "2025-10-09", "已关闭"),
    ("DF-15", "WS-04", "P0", "工单路由死锁导致创建失败", "2025-10-07", "2025-10-13", "已关闭"),
]

# ============================================================
# 附件04 RAG判级规则与风险升级机制
# ============================================================
RULES = [
    ("TG-01", "逾期判定",
     "逾期交付物=计划完成日<基准日(2025-10-17) 且 实际完成日为空 且 状态≠已完成；滞后天数=基准日-计划完成日（自然日）。已完成交付物无论是否晚于计划均不计逾期；状态=阻塞且计划日已过的交付物计入逾期。",
     "附件02计划完成日/实际完成日/状态列"),
    ("TG-02", "进度完成度计算",
     "交付物权重：D1需求冻结=10%、D2方案评审=15%、D3核心开发=30%、D4联调测试=20%、D5大促压测/演练=15%、D6上线就绪评审=10%。项目计划进度=Σ权重×计划完成度%（本周应达）；项目实际进度=Σ权重×实际完成度%（附件02实测列）。完成度偏差=计划进度-实际进度（百分点，pp）。",
     "附件01权重列+附件02完成度列"),
    ("TG-03", "RAG判级",
     "红=满足任一：①任一交付物状态=阻塞；②最大滞后天数>10天；③完成度偏差>15pp；④未关闭P0缺陷≥1。黄=不满足红且满足任一：①最大滞后1~10天；②完成度偏差5~15pp（含边界）；③未关闭P1缺陷≥2；④需求验收率<80%。绿=其余。红优先于黄，判据只需命中一条。",
     "TG-01/TG-02/TG-04+附件03缺陷"),
    ("TG-04", "需求验收率",
     "需求验收率=已验收需求数/本期计划需求数（附件02需求验收统计sheet）。验收率<80%计入TG-03黄判据④；验收率只作判据输入，不单独定档。",
     "附件02需求验收统计"),
    ("TG-05", "风险分级与升级",
     "风险分=概率×影响（高=3/中=2/低=1）：≥6=重大→升L3技术委员会；4~5=中等→升L2项目群例会；≤3=一般→L1项目内跟踪；已关闭风险不升级。项目级升级：RAG=红→升L2项目群例会；连续两周红或未关闭P0缺陷→升L3技术委员会。风险条目升级与项目级升级分别列示。",
     "附件05风险登记册+TG-03+TG-07"),
    ("TG-06", "数据源权威",
     "交付物状态、完成度、逾期判定均以附件02周报表为唯一权威；附件05会议纪要/邮件仅记录背景与决议，不改变周报数值。若纪要与周报冲突（如声称交付物已完成但周报未同步），以周报为准并在数据差异核对中列明。",
     "附件02 vs 附件05"),
    ("TG-07", "周趋势",
     "趋势=本周RAG vs 附件02 W41快照：恶化（绿→黄/绿→红/黄→红）/持平/改善（反向）。连续两周红=W41与W42均红，触发TG-05项目级L3强制升级。",
     "附件02 W41快照sheet"),
    ("TG-08", "交付口径",
     "报告须覆盖附件01全部4条工作线；交付物明细列示全部24条；汇总统计=RAG分布+逾期交付物总数+各级升级风险数+项目级升级数+需求验收率合计，计数须与明细一致。",
     "本规则"),
]

# ============================================================
# 附件05 风险登记册 + 会议纪要
# (编号, 工作线, 风险描述, 概率, 影响, 状态, 应对措施, 登记日)
# ============================================================
RISKS = [
    ("RK-01", "WS-01", "压测环境带宽不足，8k TPS峰值压测可能无法按期达标", "中", "中", "未关闭",
     "扩容申请已批，10-21前完成带宽扩容", "2025-10-09"),
    ("RK-02", "WS-01", "优惠叠加用例覆盖不足，联调可能漏测", "低", "中", "已关闭",
     "已补12条组合用例并于10-12回归通过", "2025-10-08"),
    ("RK-03", "WS-03", "推送SDK个保合规（授权弹窗）适配未完成，法务审查未通过", "高", "高", "未关闭",
     "已升级法务与个保合规组，预计10-24出整改结论（MT-02）", "2025-10-06"),
    ("RK-04", "WS-03", "分群人群包圈选准确率待验证，可能误触达", "中", "中", "未关闭",
     "10-21前完成人群包抽样校验", "2025-10-12"),
    ("RK-05", "WS-04", "NLP分流准确率不达标（实测78%<目标85%），大促误分流风险", "中", "高", "未关闭",
     "NLP模型V2已评审（MT-04），上线后回归验证", "2025-10-13"),
    ("RK-06", "WS-04", "工单创建接口P0缺陷未关闭，大促洪峰存在不可用风险", "高", "高", "未关闭",
     "已加索引+连接池扩容，10-20前复测", "2025-10-15"),
    ("RK-07", "WS-02", "WMS大促接口限流策略未确认，同步延迟可能放大", "中", "高", "未关闭",
     "已约WMS团队10-20联评限流阈值", "2025-10-14"),
    ("RK-08", "WS-02", "同步回放数据校验人力不足", "低", "高", "未关闭",
     "协调测试组借调1人，10-22到岗", "2025-10-15"),
    ("RK-09", "WS-04", "客服排班与工单峰值不匹配", "低", "低", "已关闭",
     "排班表10-10已调整覆盖峰值时段", "2025-10-09"),
]
SCORE = {"高": 3, "中": 2, "低": 1}

# 会议纪要（含MT-01与周报冲突陷阱）
MINUTES = [
    ("MT-01", "2025-10-15", "项目群例会", "WS-02负责人汇报：D4联调测试已完成并通过，项目进度正常。",
     "与附件02周报冲突：周报D4=进行中、实际完成度60%（TG-06差异核对）"),
    ("MT-02", "2025-10-14", "WS-03专项会", "推送SDK个保合规问题已升级法务与个保合规组，预计10-24前出整改结论；D3阻塞解除前暂停联调排期。",
     "与周报一致（D3=阻塞）"),
    ("MT-03", "2025-10-16", "大促保障指挥室", "红色工作线须48小时内提交追赶计划；连续两周红的工作线指挥室直管。",
     "决议，不涉数值"),
    ("MT-04", "2025-10-13", "WS-04评审会", "NLP分流模型V2切换方案评审通过，上线后回归验证分流准确率目标85%。",
     "与RK-05应对一致"),
    ("MT-05", "2025-10-10", "W41项目群例会", "WS-04 W41判红，要求限期整改并每日站会跟办。",
     "与W41快照一致"),
]

# ============================================================
# 判定计算
# ============================================================
task_rows = []          # 附件02明细行（含逾期天数）
ws_tasks = {w[0]: [] for w in WORKSTREAMS}
for wsid, did, name, plan_d, plan_pct, act_pct, act_d, status, note in TASKS:
    pd_, ad_ = D(plan_d), D(act_d)
    overdue = 0
    if status != "已完成" and ad_ is None and pd_ and pd_ < ASOF:
        overdue = (ASOF - pd_).days
    task_rows.append([wsid, did, name, WEIGHT[did], plan_d, plan_pct, act_pct,
                      act_d or "—", status, overdue, note])
    ws_tasks[wsid].append(dict(did=did, name=name, plan=pd_, actual=ad_,
                               plan_pct=plan_pct, act_pct=act_pct,
                               status=status, overdue=overdue, note=note))

def rag_rank(r):
    return {"绿": 0, "黄": 1, "红": 2}[r]

results = {}
for wsid, wname, owner, ready in WORKSTREAMS:
    ts = ws_tasks[wsid]
    plan_prog = sum(WEIGHT[t["did"]] * t["plan_pct"] for t in ts) / 100.0
    act_prog = sum(WEIGHT[t["did"]] * t["act_pct"] for t in ts) / 100.0
    dev = round(plan_prog - act_prog)
    ods = [(t["did"], t["overdue"]) for t in ts if t["overdue"] > 0]
    max_od = max((d for _, d in ods), default=0)
    blocked = [t["did"] for t in ts if t["status"] == "阻塞"]
    # 未关闭缺陷
    open_df = [d for d in DEFECTS if d[1] == wsid and d[6] == "未关闭"]
    p0 = sum(1 for d in open_df if d[2] == "P0")
    p1 = sum(1 for d in open_df if d[2] == "P1")
    p2 = sum(1 for d in open_df if d[2] == "P2")
    req_plan, req_done = REQS[wsid]
    req_rate = req_done / req_plan * 100
    # RAG（TG-03：红优先）
    red_hit = []
    if blocked:
        red_hit.append(f"交付物阻塞({','.join(blocked)})")
    if max_od > 10:
        red_hit.append(f"最大滞后{max_od}天>10")
    if dev > 15:
        red_hit.append(f"偏差{dev}pp>15")
    if p0 >= 1:
        red_hit.append(f"未关闭P0×{p0}")
    yel_hit = []
    if 1 <= max_od <= 10:
        yel_hit.append(f"最大滞后{max_od}天")
    if 5 <= dev <= 15:
        yel_hit.append(f"偏差{dev}pp")
    if p1 >= 2:
        yel_hit.append(f"未关闭P1×{p1}")
    if req_rate < 80:
        yel_hit.append(f"验收率{req_rate:.1f}%<80%")
    rag = "红" if red_hit else ("黄" if yel_hit else "绿")
    results[wsid] = dict(
        name=wname, owner=owner, ready=ready,
        plan_prog=plan_prog, act_prog=act_prog, dev=dev,
        overdue=ods, max_od=max_od, blocked=blocked,
        p0=p0, p1=p1, p2=p2, req_plan=req_plan, req_done=req_done,
        req_rate=req_rate, rag=rag, red_hit=red_hit, yel_hit=yel_hit,
        w41_rag=[w[1] for w in W41 if w[0] == wsid][0],
    )

# 趋势（TG-07）
for wsid, r in results.items():
    prev, cur = r["w41_rag"], r["rag"]
    if rag_rank(cur) > rag_rank(prev):
        r["trend"] = f"恶化（{prev}→{cur}）"
    elif rag_rank(cur) < rag_rank(prev):
        r["trend"] = f"改善（{prev}→{cur}）"
    else:
        r["trend"] = "持平" if cur != "红" else "连续两周红"
    # 项目级升级（TG-05）
    if cur == "红":
        r["esc"] = "L3（连续两周红+P0未关闭）" if (prev == "红" or r["p0"] >= 1) else "L2（RAG红）"
    else:
        r["esc"] = "不升级"

# 风险分级（TG-05）
risk_rows = []
for rid, wsid, desc, prob, impact, st, action, reg in RISKS:
    score = SCORE[prob] * SCORE[impact]
    level = "重大" if score >= 6 else ("中等" if score >= 4 else "一般")
    esc = ("已关闭不升级" if st == "已关闭"
           else "L3技术委员会" if score >= 6 else "L2项目群例会" if score >= 4 else "L1项目内")
    risk_rows.append([rid, wsid, desc, prob, impact, score, level, st, esc, action, reg])

rag_cnt = Counter(r["rag"] for r in results.values())
od_total = sum(len(r["overdue"]) for r in results.values())
l3 = [r[0] for r in risk_rows if r[8] == "L3技术委员会"]
l2 = [r[0] for r in risk_rows if r[8] == "L2项目群例会"]
l1 = [r[0] for r in risk_rows if r[8] == "L1项目内"]
req_plan_t = sum(v[0] for v in REQS.values())
req_done_t = sum(v[1] for v in REQS.values())
req_rate_t = req_done_t / req_plan_t * 100
open_p = {s: sum(1 for d in DEFECTS if d[2] == s and d[6] == "未关闭") for s in ("P0", "P1", "P2")}

# ---- 自洽断言 ----
assert dict(rag_cnt) == {"绿": 1, "黄": 1, "红": 2}, dict(rag_cnt)
assert [r["dev"] for r in results.values()] == [0, 8, 9, 12]
assert od_total == 3 and results["WS-02"]["max_od"] == 1 \
    and results["WS-03"]["max_od"] == 9 and results["WS-04"]["max_od"] == 12
assert len(l3) == 4 and len(l2) == 2 and len(l1) == 1
assert results["WS-04"]["esc"].startswith("L3") and results["WS-03"]["esc"].startswith("L2")
assert round(req_rate_t, 1) == 76.0
for wsid, r in results.items():
    print(wsid, r["rag"], f"plan={r['plan_prog']:.0f}% act={r['act_prog']:.0f}% dev={r['dev']}pp",
          "od=", r["overdue"], "trend=", r["trend"], "esc=", r["esc"],
          f"req={r['req_done']}/{r['req_plan']}={r['req_rate']:.1f}%",
          f"P0={r['p0']} P1={r['p1']} P2={r['p2']}")
print("risks L3:", l3, "L2:", l2, "L1:", l1)
print("overdue tasks:", od_total, "| open defects:", open_p)

# ============================================================
# stats.json
# ============================================================
stats = dict(
    asof="2025-10-17", dday="2025-11-11", dist_dday=(DDAY - ASOF).days,
    workstreams=4, tasks=24,
    progress={w: f"{r['plan_prog']:.0f}/{r['act_prog']:.0f}/{r['dev']}pp"
              for w, r in results.items()},
    overdue_tasks={f"{w}-{d}": f"{dd}天" for w, r in results.items() for d, dd in r["overdue"]},
    rag=dict(rag_cnt),
    trend={w: r["trend"] for w, r in results.items()},
    req_rate={w: f"{r['req_done']}/{r['req_plan']}={r['req_rate']:.1f}%" for w, r in results.items()},
    req_rate_total=f"{req_done_t}/{req_plan_t}={req_rate_t:.1f}%",
    open_defects=open_p,
    risk_score={"RK-01": 4, "RK-03": 9, "RK-04": 4, "RK-05": 6, "RK-06": 9,
                "RK-07": 6, "RK-08": 3, "RK-02": 2, "RK-09": 1},
    esc_risk_l3=l3, esc_risk_l2=l2, esc_risk_l1=l1,
    esc_proj={"WS-03": "L2", "WS-04": "L3"},
    conflicts=["MT-01 vs 附件02 WS-02 D4（周报为准）"],
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)

# ============================================================
# 写附件
# ============================================================
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

# ---- 附件01 项目群台账与WBS计划 ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "项目群台账"
write_title(ws, "棉朵BloomBaby · 附件01 双11大促技术保障项目群台账（W42版，基准日2025-10-17）", 7)
ws.append(["工作线编号", "项目名称", "负责域", "负责人", "目标就绪日", "距大促天数", "交付物数"])
style_header(ws, 2, 7)
domains = {"WS-01": "交易中心-结算", "WS-02": "供应链中心-库存", "WS-03": "增长中心-触达", "WS-04": "客服中心-工单"}
for wsid, wname, owner, ready in WORKSTREAMS:
    ws.append([wsid, wname, domains[wsid], owner, ready,
               (DDAY - ASOF).days, 6])
autowidth(ws, [10, 22, 18, 10, 12, 12, 9]); wrap_all(ws, 3)
ws2 = wb.create_sheet("WBS交付物计划")
write_title(ws2, "棉朵BloomBaby · 项目群WBS交付物计划（4工作线×6交付物，权重合计100%/线）", 8)
ws2.append(["工作线", "交付物", "交付物名称", "权重%", "计划完成日", "本周计划完成度%", "依赖", "优先级"])
style_header(ws2, 2, 8)
prio = {"D3": "P0关键", "D4": "P0关键", "D5": "P1", "D6": "P0关键", "D1": "P1", "D2": "P1"}
dep = {"D1": "—", "D2": "D1", "D3": "D2", "D4": "D3", "D5": "D4", "D6": "D5"}
for wsid, did, name, plan_d, plan_pct, _a, _d, _s, _n in TASKS:
    ws2.append([wsid, did, name, WEIGHT[did], plan_d, plan_pct, dep[did], prio[did]])
autowidth(ws2, [9, 8, 34, 8, 12, 15, 8, 9]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
    ("权重口径", "每条工作线6个交付物权重合计100%：D1=10/D2=15/D3=30/D4=20/D5=15/D6=10；项目进度=Σ权重×完成度%（TG-02）"),
    ("本周计划完成度", "W42（截至2025-10-17）按计划应达到的交付物完成度；计划完成日≤基准日的交付物计划完成度=100%"),
    ("基准日", "W42周报基准日2025-10-17（周五）；大促日2025-11-11，距基准日25天"),
    ("就绪日", "目标就绪日=该工作线上线就绪评审计划完成日（D6）"),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件01_双11项目群台账与WBS计划.xlsx")); print("att01")

# ---- 附件02 W42开发状态周报 ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "W42交付物明细"
write_title(ws, "棉朵BloomBaby · 附件02 W42开发状态周报·交付物明细（基准日2025-10-17，24条）", 10)
ws.append(["工作线", "交付物", "交付物名称", "权重%", "计划完成日", "计划完成度%",
           "实际完成度%", "实际完成日", "状态", "备注"])
style_header(ws, 2, 10)
for row in task_rows:
    ws.append([row[0], row[1], row[2], row[3], row[4], row[5], row[6], row[7], row[8], row[10]])
autowidth(ws, [9, 8, 34, 8, 12, 13, 13, 12, 9, 42]); wrap_all(ws, 3)
ws2 = wb.create_sheet("W41状态快照")
write_title(ws2, "W41周状态快照（基准日2025-10-10，趋势对比依据 TG-07）", 5)
ws2.append(["工作线", "W41 RAG", "W41实际进度%", "W41最大滞后天数", "W41备注"])
style_header(ws2, 2, 5)
for w in W41:
    ws2.append(list(w))
autowidth(ws2, [9, 10, 14, 16, 50]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("需求验收统计")
write_title(ws3, "需求验收统计（TG-04口径：已验收/本期计划）", 4)
ws3.append(["工作线", "本期计划需求数", "已验收需求数", "需求验收率"])
style_header(ws3, 2, 4)
for wsid, (p, d) in REQS.items():
    ws3.append([wsid, p, d, f"{d}/{p}={d/p*100:.1f}%"])
ws3.append(["项目群合计", req_plan_t, req_done_t, f"{req_done_t}/{req_plan_t}={req_rate_t:.1f}%"])
style_header(ws3, ws3.max_row, 4)
autowidth(ws3, [12, 14, 14, 20]); wrap_all(ws3, 3)
ws4 = wb.create_sheet("口径说明")
ws4.append(["说明项", "内容"]); style_header(ws4, 1, 2)
for a, b in [
    ("权威地位", "本表为交付物状态/完成度/逾期判定唯一权威数据源（TG-06）；会议纪要与其冲突时以本表为准"),
    ("状态枚举", "已完成/进行中/未开始/阻塞；实际完成日为空表示未完成；阻塞=外部依赖解除前无法推进"),
    ("完成度口径", "实际完成度%为交付物粒度实测值：已完成=100%、进行中=实测%、未开始/阻塞=记录当前实测值"),
    ("W41快照", "sheet2为上周判级结果快照，仅用于TG-07趋势对比，不作为本周判定输入"),
]: ws4.append([a, b])
autowidth(ws4, [16, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, "附件02_W42开发状态周报.xlsx")); print("att02")

# ---- 附件03 缺陷与阻塞问题清单 ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "缺陷清单"
write_title(ws, "棉朵BloomBaby · 附件03 缺陷与阻塞问题清单（截至2025-10-17，15条）", 7)
ws.append(["编号", "工作线", "严重级别", "问题描述", "发现日", "关闭日", "状态"])
style_header(ws, 2, 7)
for d in DEFECTS:
    ws.append(list(d[:5]) + [d[5] or "—", d[6]])
autowidth(ws, [8, 9, 9, 46, 11, 11, 9]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["说明项", "内容"]); style_header(ws2, 1, 2)
for a, b in [
    ("严重级别", "P0=阻断性缺陷（核心链路不可用风险）；P1=严重（影响主流程正确性）；P2=一般"),
    ("判级输入", "未关闭P0≥1为TG-03红判据④；未关闭P1≥2为黄判据③；已关闭缺陷不参与判级"),
    ("W41关联", "DF-15（P0，10-07发现）为WS-04 W41判红依据之一，10-13已关闭；本周DF-10（P0，10-15发现）接替构成红判据"),
    ("统计", f"未关闭合计：P0={open_p['P0']}、P1={open_p['P1']}、P2={open_p['P2']}，共{sum(open_p.values())}条"),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, "附件03_缺陷与阻塞问题清单.xlsx")); print("att03")

# ---- 附件04 RAG判级规则与风险升级机制 ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "判级与升级规则"
write_title(ws, "棉朵BloomBaby · 附件04 RAG判级规则与风险升级机制（TG-01~TG-08，项目群PMO 2025-10-17版）", 4)
ws.append(["规则编号", "规则名称", "规则内容", "判定依据"])
style_header(ws, 2, 4)
for r in RULES:
    ws.append(list(r))
autowidth(ws, [9, 18, 96, 30]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["说明项", "内容"]); style_header(ws2, 1, 2)
for a, b in [
    ("适用范围", "双11大促技术保障项目群 WS-01~WS-04；基准日2025-10-17（W42）"),
    ("判定顺序", "TG-01逾期→TG-02完成度→TG-04需求验收率→TG-03 RAG→TG-07趋势→TG-05升级→TG-06差异核对→TG-08汇总"),
    ("升级路径", "L1=项目内跟踪、L2=项目群例会通报、L3=技术委员会/大促保障指挥室直管；风险条目升级与项目级升级分别列示"),
    ("红档优先", "RAG判级取最重档位：命中任一红判据即判红，不再按黄判据降档"),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, "附件04_RAG判级规则与风险升级机制.xlsx")); print("att04")

# ---- 附件05 风险登记册与会议纪要 ----
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "风险登记册"
write_title(ws, "棉朵BloomBaby · 附件05 风险登记册（截至2025-10-17，9条）", 8)
ws.append(["编号", "工作线", "风险描述", "概率", "影响", "状态", "应对措施", "登记日"])
style_header(ws, 2, 8)
for r in RISKS:
    ws.append([r[0], r[1], r[2], r[3], r[4], r[5], r[6], r[7]])
autowidth(ws, [8, 9, 52, 7, 7, 9, 52, 11]); wrap_all(ws, 3)
ws2 = wb.create_sheet("会议纪要摘录")
write_title(ws2, "会议纪要摘录（2025-10-10~10-16，5条；仅记录背景与决议，不改变周报数值 TG-06）", 5)
ws2.append(["纪要编号", "日期", "会议", "内容摘录", "与周报核对"])
style_header(ws2, 2, 5)
for m in MINUTES:
    ws2.append(list(m))
autowidth(ws2, [9, 11, 16, 66, 44]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
    ("风险分", "风险分=概率×影响（高3/中2/低1），本表未预填分值，须按TG-05计算：≥6重大→L3、4~5中等→L2、≤3一般→L1"),
    ("状态口径", "未关闭=风险敞口存续须按级别升级；已关闭=处置完成不升级"),
    ("纪要边界", "MT-01声称WS-02 D4已完成与周报冲突，按TG-06以附件02周报为准；会议纪要仅为背景材料"),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件05_风险登记册与会议纪要.xlsx")); print("att05")

# ============================================================
# 交付物《双11大促技术保障项目群W42状态跟踪报告.xlsx》
# ============================================================
NEXT = {
    "WS-01": "按计划推进D4联调（本周40%），10-21前确认压测环境带宽扩容到位",
    "WS-02": "D4联调收尾并更正进度口径（TG-06）；10-20 WMS限流联评（RK-07）；D5压测按期启动",
    "WS-03": "盯办SDK合规10-24整改结论（RK-03/MT-02），阻塞解除前冻结D4排期；48h内提交追赶计划",
    "WS-04": "指挥室直管：D3追赶计划48h内提交；DF-10 P0接口超时10-20前复测关闭；NLP V2上线后回归",
}
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "项目群总览"
write_title(ws, "棉朵BloomBaby · 双11大促技术保障项目群W42状态跟踪报告 · 项目群总览（基准日2025-10-17，距大促25天）", 13)
ws.append(["工作线", "项目名称", "负责人", "计划进度%", "实际进度%", "完成度偏差pp",
           "逾期交付物", "最大滞后天数", "需求验收率", "未关闭缺陷", "RAG", "较W41趋势", "项目级升级"])
style_header(ws, 2, 13)
for wsid, wname, owner, ready in WORKSTREAMS:
    r = results[wsid]
    om = ",".join(f"{d}({dd}d)" for d, dd in r["overdue"]) or "—"
    df_txt = "/".join(f"{s}={r[s.lower()]}" for s in ("P0", "P1", "P2"))
    ws.append([wsid, wname, owner, f"{r['plan_prog']:.0f}%", f"{r['act_prog']:.0f}%",
               r["dev"], om, r["max_od"], f"{r['req_done']}/{r['req_plan']}={r['req_rate']:.1f}%",
               df_txt, r["rag"], r["trend"], r["esc"]])
autowidth(ws, [9, 20, 9, 10, 10, 12, 14, 12, 18, 16, 7, 16, 26]); wrap_all(ws, 3)

ws = wb.create_sheet("交付物明细")
write_title(ws, "交付物明细（24条=4工作线×6交付物，逾期天数按TG-01计算）", 11)
ws.append(["工作线", "交付物", "交付物名称", "权重%", "计划完成日", "计划完成度%",
           "实际完成度%", "实际完成日", "状态", "逾期天数", "备注"])
style_header(ws, 2, 11)
for row in task_rows:
    ws.append(row)
autowidth(ws, [9, 8, 34, 8, 12, 13, 13, 12, 9, 10, 42]); wrap_all(ws, 3)

ws = wb.create_sheet("风险与升级清单")
write_title(ws, "风险分级与升级清单（TG-05：风险分=概率×影响；≥6→L3、4~5→L2、≤3→L1）", 11)
ws.append(["编号", "工作线", "风险描述", "概率", "影响", "风险分", "等级", "状态", "升级级别", "应对措施", "登记日"])
style_header(ws, 2, 11)
for r in risk_rows:
    ws.append(r)
ws.append(["—", "WS-03", "项目级升级：W42 RAG=红（D3阻塞）", "—", "—", "—", "—", "未关闭", "L2项目群例会", "48h内提交追赶计划（MT-03）", "—"])
ws.append(["—", "WS-04", "项目级升级：连续两周红+未关闭P0（DF-10）", "—", "—", "—", "—", "未关闭", "L3技术委员会", "指挥室直管，每日跟办（MT-05）", "—"])
autowidth(ws, [8, 9, 50, 7, 7, 8, 8, 9, 15, 50, 11]); wrap_all(ws, 3)

ws = wb.create_sheet("数据差异核对")
write_title(ws, "会议纪要与周报表一致性核对（TG-06：周报表为唯一权威）", 7)
ws.append(["工作线", "差异项", "纪要表述", "周报表状态", "佐证", "核对结论", "处置要求"])
style_header(ws, 2, 7)
ws.append(["WS-02", "D4联调测试",
           "MT-01(2025-10-15)称“D4联调测试已完成并通过”",
           "D4=进行中、实际完成度60%、计划日2025-10-16已逾期1天",
           "附件02 W42明细WS-02 D4行",
           "以周报表为准：D4未完成，WS-02维持黄档",
           "要求WS-02更正例会口径并同步周报"])
autowidth(ws, [9, 14, 40, 44, 26, 40, 36]); wrap_all(ws, 3)

ws = wb.create_sheet("汇总统计")
write_title(ws, "汇总统计（TG-08：计数须与明细一致）", 3)
ws.append(["统计项", "数值", "口径"])
style_header(ws, 2, 3)
for a, b, c in [
    ("工作线总数", 4, "附件01全部工作线"),
    ("RAG-绿", rag_cnt.get("绿", 0), "TG-03"),
    ("RAG-黄", rag_cnt.get("黄", 0), "TG-03"),
    ("RAG-红", rag_cnt.get("红", 0), "TG-03"),
    ("逾期交付物总数", od_total, "计划日<2025-10-17且未完成（TG-01）"),
    ("未关闭缺陷P0/P1/P2", f"{open_p['P0']}/{open_p['P1']}/{open_p['P2']}", "附件03状态列"),
    ("需求验收率合计", f"{req_done_t}/{req_plan_t}={req_rate_t:.1f}%", "附件02需求验收统计"),
    ("L3升级风险", len(l3), "、".join(l3)),
    ("L2升级风险", len(l2), "、".join(l2)),
    ("L1跟踪风险", len(l1), "、".join(l1)),
    ("项目级L3升级", 1, "WS-04（连续两周红+P0未关闭）"),
    ("项目级L2升级", 1, "WS-03（RAG红）"),
    ("数据冲突", 1, "MT-01 vs 周报（TG-06）"),
]:
    ws.append([a, b, c])
autowidth(ws, [24, 26, 56]); wrap_all(ws, 3)

ws = wb.create_sheet("口径说明")
ws.append(["说明项", "内容"]); style_header(ws, 1, 2)
for a, b in [
    ("判定依据", "全部判定依据附件04 TG-01~TG-08；数据源附件01~05；基准日2025-10-17，大促日2025-11-11"),
    ("下周重点", "；".join(f"{k}:{v}" for k, v in NEXT.items())),
]: ws.append([a, b])
autowidth(ws, [16, 110]); wrap_all(ws, 2)

wb.save(os.path.join(DEL, "双11大促技术保障项目群W42状态跟踪报告.xlsx"))
print("deliverable done")
print("OK files:", len(os.listdir(ATT)), "att /", len(os.listdir(DEL)), "del")
