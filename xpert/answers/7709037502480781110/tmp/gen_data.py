#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037502480781110 跟踪违规整改状态（P1 meta_hit=true）
# 场景：棉朵BloomBaby母婴跨境平台 45 件违规整改通知（整改期30个自然日）常规期限状态机跟踪，
#   跟踪基准日2025-11-10。状态机全链：通知发出→整改提交→平台复查→通过关闭/驳回重改→逾期升级处置。
#   本题为常规期限状态机跟踪（与同波T4双11前集中整改冲刺的优先级排序/复检排期/资源约束差异化）。
# 覆盖：状态分布(分母45)+逾期天数分级(1-7/8-15/>15)+30日期限逐日倒排+复查通过率与驳回原因分类+
#   同类复发(TR-04)+积分冻结预警(TR-05)。全部数字由本脚本重算并断言，stats.json 留证。

import json
import os
import sys
from collections import Counter
from datetime import date, timedelta

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from merchant_pool import MERCHANTS, M, VT_NAMES, hist_count, hist_str  # noqa: E402
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037502480781110'
PLATFORM = '棉朵BloomBaby母婴跨境平台'
BASE = date(2025, 11, 10)          # 跟踪基准日
RECTIFY_DAYS = 30                  # TR-01 整改期30个自然日
REVIEW_WD = 5                      # TR-06 复查时限5个工作日
REJECT_WD = 5                      # TR-03 驳回后二次整改5个工作日
RULE_VER = 'TR-2025-11'
APPROVAL_VER = 'GV-2025-11'


def d(s):
    return date.fromisoformat(s) if s else None


def add_workdays(dt, n):
    """dt 之后第 n 个工作日（不含dt当天，周一~周五计）。"""
    cur, added = dt, 0
    while added < n:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            added += 1
    return cur


# ================= 45 件整改通知 =================
# (mid, vtype, issue, action, status, submit, review, reject_date, reject_reason)
# status: 已通过 / 待复查 / 驳回 / 逾期未提交 / 期限内未提交 / 逾期提交待复查
# review: 通过 / 待复查 / 驳回；reject_reason 仅驳回案件使用 BR-01~04
NOTICES = [
    # ---- 已通过复查 14 ----
    ("M-1001", "V-05", "2025-09-14", "下架详情页联系方式+清除导流文案", "已通过", "2025-09-28", "通过", None, None),
    ("M-1002", "V-01", "2025-09-17", "删除标题极限词+重新提交审核", "已通过", "2025-10-01", "通过", None, None),
    ("M-1003", "V-06", "2025-09-20", "更正材质描述+补充实物对比图", "已通过", "2025-10-05", "通过", None, None),
    ("M-1005", "V-01", "2025-09-24", "删除“进口同款”表述+修改标题", "已通过", "2025-10-09", "通过", None, None),
    ("M-1007", "V-01", "2025-09-28", "删除“最安全”用语+提交检测佐证", "已通过", "2025-10-12", "通过", None, None),
    ("M-1009", "V-04", "2025-10-01", "补齐材质必填属性+上传详情图", "已通过", "2025-10-15", "通过", None, None),
    ("M-1010", "V-06", "2025-10-02", "更正四季款描述+补充适用月龄", "已通过", "2025-10-16", "通过", None, None),
    ("M-1013", "V-02", "2025-09-18", "上传GB检测报告至资质库", "已通过", "2025-10-02", "通过", None, None),
    ("M-1016", "V-03", "2025-09-27", "下架侵权主图+更换自有图片", "已通过", "2025-10-11", "通过", None, None),
    ("M-1021", "V-06", "2025-09-18", "更正颜色描述+更新详情页", "已通过", "2025-10-02", "通过", None, None),
    ("M-1025", "V-01", "2025-09-21", "删除绝对化用语+重提审核", "已通过", "2025-10-05", "通过", None, None),
    ("M-1027", "V-02", "2025-09-25", "补充二类医疗器械备案或下架器械宣称", "已通过", "2025-10-09", "通过", None, None),
    ("M-1028", "V-06", "2025-10-01", "更正尺寸标注+更新规格参数", "已通过", "2025-10-15", "通过", None, None),
    ("M-1022", "V-01", "2025-09-26", "删除“最安全”表述+重提", "已通过", "2025-10-10", "通过", None, None),
    # ---- 待复查 5 ----
    ("M-1012", "V-01", "2025-10-05", "删除“精准±0.1℃”宣称", "待复查", "2025-11-03", "待复查", None, None),
    ("M-1015", "V-06", "2025-09-28", "更正颜色描述", "待复查", "2025-10-27", "待复查", None, None),
    ("M-1020", "V-04", "2025-10-08", "补齐必填属性+详情图", "待复查", "2025-11-06", "待复查", None, None),
    ("M-1024", "V-04", "2025-10-09", "补齐必传详情图", "待复查", "2025-11-07", "待复查", None, None),
    ("M-1018", "V-02", "2025-09-22", "补充食品经营许可", "待复查", "2025-10-20", "待复查", None, None),
    # ---- 驳回 5 ----
    ("M-1004", "V-04", "2025-09-22", "补齐材质属性", "驳回", "2025-10-08", "驳回", "2025-10-24", "BR-01"),
    ("M-1017", "V-05", "2025-09-30", "删除包裹卡引流内容", "驳回", "2025-10-14", "驳回", "2025-10-29", "BR-02"),
    ("M-1023", "V-01", "2025-10-05", "删除极限词", "驳回", "2025-10-28", "驳回", "2025-11-04", "BR-03"),
    ("M-1008", "V-04", "2025-09-30", "更换不达标图片", "驳回", "2025-10-12", "驳回", "2025-10-15", "BR-04"),
    ("M-1026", "V-06", "2025-10-02", "更正四季款描述", "驳回", "2025-10-20", "驳回", "2025-11-06", "BR-01"),
    # ---- 逾期未提交 14（od 1-7×8 / 8-15×4 / >15×2）----
    ("M-1014", "V-01", "2025-09-18", "删除医疗级宣称", "逾期未提交", None, None, None, None),   # od23 L3
    ("M-1006", "V-02", "2025-09-22", "上传GB检测报告", "逾期未提交", None, None, None, None),    # od19 L3
    ("M-1023", "V-04", "2025-09-28", "补齐必填属性", "逾期未提交", None, None, None, None),      # od13 L2
    ("M-1011", "V-01", "2025-09-30", "删除医用级表述", "逾期未提交", None, None, None, None),   # od11 L2
    ("M-1003", "V-01", "2025-10-01", "删除有机棉虚假宣称", "逾期未提交", None, None, None, None),# od10 L2
    ("M-1022", "V-06", "2025-10-03", "更正尺寸参数矛盾", "逾期未提交", None, None, None, None), # od8  L2
    ("M-1017", "V-06", "2025-10-04", "更正尺寸描述", "逾期未提交", None, None, None, None),      # od7  L1
    ("M-1008", "V-01", "2025-10-05", "删除100%防护用语", "逾期未提交", None, None, None, None), # od6  L1
    ("M-1020", "V-01", "2025-10-06", "删除IP联名宣称", "逾期未提交", None, None, None, None),   # od5  L1
    ("M-1024", "V-01", "2025-10-07", "删除绝对化用语", "逾期未提交", None, None, None, None),    # od4  L1
    ("M-1019", "V-06", "2025-10-08", "更正材质描述", "逾期未提交", None, None, None, None),      # od3  L1
    ("M-1001", "V-04", "2025-10-09", "补齐详情图", "逾期未提交", None, None, None, None),        # od2  L1
    ("M-1021", "V-01", "2025-10-10", "删除精准宣称", "逾期未提交", None, None, None, None),      # od1  L1
    ("M-1012", "V-04", "2025-10-05", "补齐类目属性", "逾期未提交", None, None, None, None),      # od6  L1
    # ---- 期限内未提交 6（剩余 0/2/4/5/7/9，临期≤7共5件）----
    ("M-1004", "V-01", "2025-10-11", "删除功效宣称", "期限内未提交", None, None, None, None),    # 剩0 今日到期
    ("M-1019", "V-01", "2025-10-13", "删除绝对化用语", "期限内未提交", None, None, None, None),  # 剩2
    ("M-1021", "V-04", "2025-10-15", "补齐必填属性", "期限内未提交", None, None, None, None),    # 剩4
    ("M-1025", "V-04", "2025-10-16", "补齐详情图", "期限内未提交", None, None, None, None),      # 剩5
    ("M-1002", "V-04", "2025-10-18", "补齐类目属性", "期限内未提交", None, None, None, None),    # 剩7 临期边界
    ("M-1013", "V-04", "2025-10-20", "补齐材质属性", "期限内未提交", None, None, None, None),   # 剩9
    # ---- 逾期提交待复查 1（补交逾期9日）----
    ("M-1026", "V-04", "2025-09-25", "补齐类目属性", "逾期提交待复查", "2025-11-03", "待复查", None, None),
]
assert len(NOTICES) == 45, len(NOTICES)

BR_NAMES = {
    "BR-01": "整改不完整（通知要求的整改动作未全部完成，违规内容仍部分存在）",
    "BR-02": "整改佐证不足（提交截图/链接无法证明整改结果或佐证已失效）",
    "BR-03": "整改方式不当（未按通知指定方式整改）",
    "BR-04": "重复提交未更新（二次提交内容与驳回前相同）",
}


def tier_of(od):
    """逾期天数分级：1-7→L1，8-15→L2，>15→L3。"""
    if od <= 7:
        return 'L1'
    if od <= 15:
        return 'L2'
    return 'L3'


def penalty_of(od):
    return 6 if od <= 7 else 10


def esc_text(kind, od):
    """逾期升级处置文案。"""
    t = tier_of(od)
    if t == 'L1':
        return '扣6分+催告（%s·L1）' % kind
    if t == 'L2':
        return '扣10分+L2店铺降权+3日补交令（%s·L2）' % kind
    return 'L3下架处置转%s审批+扣10分（%s·L3）' % (APPROVAL_VER, kind)


# ================= 派生计算 =================
derived = {"notices": [], "counts": {}, "overdue": [], "in_period": [],
           "rejects": [], "pending": [], "passed": [], "late_submit": [],
           "penalty_points": 0, "freeze_warn": [], "recurrence": [],
           "review_pass_rate": None, "review_overdue": []}

counts = Counter()
for i, (mid, vt, issue, action, status, submit, review, rej, reason) in enumerate(NOTICES, 1):
    nid = "TZ-2025-%04d" % i
    issue_d, ddl = d(issue), d(issue) + timedelta(days=RECTIFY_DAYS)
    rec = {"nid": nid, "mid": mid, "mname": M[mid][1], "vt": vt, "vtn": VT_NAMES[vt],
           "issue": issue, "ddl": ddl.isoformat(), "action": action, "status": status,
           "submit": submit, "review": review, "reject": rej, "reject_reason": reason,
           "overdue_days": 0, "remaining_days": None, "tier": None, "esc": "",
           "hist_same": hist_count(mid, vt), "recur": False,
           "merchant_tier": M[mid][3], "points": M[mid][5]}
    st = status
    # ---- 状态细分与逾期/倒排计算 ----
    if st == "已通过":
        rec["esc"] = "已结案"
        derived["passed"].append(rec)
    elif st == "待复查":
        due = add_workdays(d(submit), REVIEW_WD)
        rec["review_due"] = due.isoformat()
        if BASE > due:
            rec["esc"] = "复查超期督办（TR-06，应%s前出结论）" % due.isoformat()
            derived["review_overdue"].append(rec)
        elif BASE == due:
            rec["esc"] = "复查今日到期（TR-06）"
        else:
            rec["esc"] = "复查在期（TR-06）"
        derived["pending"].append(rec)
    elif st == "驳回":
        win_end = add_workdays(d(rej), REJECT_WD)
        rec["win_end"] = win_end.isoformat()
        rec["win_remain"] = (win_end - BASE).days
        if BASE > win_end:
            rec["overdue_days"] = (BASE - win_end).days
            rec["tier"] = tier_of(rec["overdue_days"])
            rec["esc"] = esc_text('TR-03驳回二次整改', rec["overdue_days"]) + '；驳回原因%s' % BR_NAMES[reason][:6]
            derived["penalty_points"] += penalty_of(rec["overdue_days"])
        else:
            rec["win_remain_label"] = "%d日" % rec["win_remain"]
            rec["esc"] = "二次整改窗口内（剩%s，截止%s）" % (rec["win_remain_label"], win_end.isoformat())
        derived["rejects"].append(rec)
    elif st == "逾期未提交":
        rec["overdue_days"] = (BASE - ddl).days
        assert rec["overdue_days"] > 0
        rec["tier"] = tier_of(rec["overdue_days"])
        rec["esc"] = esc_text('TR-02逾期未提交', rec["overdue_days"])
        derived["penalty_points"] += penalty_of(rec["overdue_days"])
        derived["overdue"].append(rec)
    elif st == "期限内未提交":
        rec["remaining_days"] = (ddl - BASE).days
        assert rec["remaining_days"] >= 0
        rec["esc"] = ("今日到期（最后1日）" if rec["remaining_days"] == 0
                      else ("临期预警（剩%d日≤7）" % rec["remaining_days"] if rec["remaining_days"] <= 7
                            else "期限内监测（剩%d日）" % rec["remaining_days"]))
        derived["in_period"].append(rec)
    elif st == "逾期提交待复查":
        rec["overdue_days"] = (d(submit) - ddl).days
        assert rec["overdue_days"] > 0
        rec["tier"] = tier_of(rec["overdue_days"])
        rec["esc"] = ("补交逾期%d日→扣%d分，照常复查；复查通过后逾期≥8日执行L2降权30天（TR-04）"
                      % (rec["overdue_days"], penalty_of(rec["overdue_days"])))
        derived["penalty_points"] += penalty_of(rec["overdue_days"])
        derived["overdue"].append(rec)
        derived["late_submit"].append(rec)
        derived["pending"].append(rec)
    counts[st] += 1
    # ---- 同类复发（TR-04）：近12个月同类≥2次含本案=历史同类≥1；未结案才计 ----
    if rec["hist_same"] >= 1 and st != "已通过":
        rec["recur"] = True
        derived["recurrence"].append(nid)
        if "同类复发升档" not in rec["esc"]:
            rec["esc"] += "；同类复发升档（TR-05）"
    derived["notices"].append(rec)

# ---- 逾期未提交里单独保留（overdue 已含逾期提交待复查，拆分口径）----
od_unsub = [n for n in derived["notices"] if n["status"] == "逾期未提交"]
# ---- 复查通过率（TR-08）：通过/(通过+驳回)，待复查不计入 ----
n_pass = sum(1 for n in derived["notices"] if n["review"] == "通过")
n_rej = sum(1 for n in derived["notices"] if n["review"] == "驳回")
assert n_pass == 14 and n_rej == 5
derived["review_pass_rate"] = round(n_pass / (n_pass + n_rej), 4)   # 14/19=0.7368
# ---- 复查时限超期（TR-06）：已下结论但超5个工作日 + 待复查已超期 ----
review_late_concluded = []
for n in derived["notices"]:
    if n["status"] in ("已通过", "驳回") and n["submit"] and n["review"]:
        # 复查结论日：已通过≈submit+3日；驳回=reject日
        concl = d(n["submit"]) + timedelta(days=3) if n["status"] == "已通过" else d(n["reject"])
        if concl > add_workdays(d(n["submit"]), REVIEW_WD):
            review_late_concluded.append(n["nid"])
derived["review_late_concluded"] = review_late_concluded
derived["review_overdue_pending"] = [n["nid"] for n in derived["review_overdue"]]
# ---- TR-05 冻结预警：积分≥40 且存在逾期案件 ----
for mid in sorted(set(n["mid"] for n in derived["notices"])):
    m = M[mid]
    has_od = any(n["mid"] == mid and n["overdue_days"] > 0 for n in derived["notices"])
    if m[5] >= 40 and has_od:
        derived["freeze_warn"].append({"mid": mid, "name": m[1], "points": m[5]})

derived["counts"] = dict(counts)
derived["total"] = len(NOTICES)

# ================= 汇总指标 =================
n_od_cases = [n for n in derived["notices"] if n["overdue_days"] > 0]
tier_cnt = Counter(n["tier"] for n in od_unsub)
rej_od = [n for n in derived["rejects"] if n["overdue_days"] > 0]
rej_in = [n for n in derived["rejects"] if n["overdue_days"] == 0]
br_cnt = Counter(n["reject_reason"] for n in derived["rejects"])
od_days_sum = sum(n["overdue_days"] for n in n_od_cases)
l3_cases = [n for n in n_od_cases if n["tier"] == "L3"]
l2_cases = [n for n in n_od_cases if n["tier"] == "L2"]
l1_cases = [n for n in n_od_cases if n["tier"] == "L1"]

# ================= 附件01 违规整改通知台账 =================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "整改通知台账"
write_title(ws, "%s · 违规整改通知台账（45件，跟踪基准日%s）" % (PLATFORM, BASE.isoformat()), 8)
ws.append([])
ws.append(["通知号", "商家ID", "商家名称", "违规类型", "通知日期", "整改期限", "要求整改动作", "当前状态"])
style_header(ws, 3, 8)
for i, (mid, vt, issue, action, status, submit, review, rej, reason) in enumerate(NOTICES, 1):
    nid = "TZ-2025-%04d" % i
    ddl = d(issue) + timedelta(days=RECTIFY_DAYS)
    ws.append([nid, mid, M[mid][1], "%s %s" % (vt, VT_NAMES[vt]), issue, ddl.isoformat(), action, status])
autowidth(ws, [12, 10, 18, 22, 12, 12, 40, 14])
wrap_all(ws, min_row=3)
ws.append([])
ws.append(["口径说明", "1) 整改期30个自然日，自通知送达次日起算（TR-01）；2) 「当前状态」为台账登记状态，逾期天数/分级/升级判定按附件04规则由跟踪人复核计算；3) 同一商家可有多张通知（不同违规类型或同类复发）。"])
wb.save(os.path.join(ATT, '附件01_违规整改通知台账.xlsx'))
print('write 附件01', os.path.getsize(os.path.join(ATT, '附件01_违规整改通知台账.xlsx')))

# ================= 附件02 商家整改提交记录 =================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "整改提交记录"
write_title(ws, "%s · 商家整改提交记录（截至%s，已提交25件）" % (PLATFORM, BASE.isoformat()), 7)
ws.append([])
ws.append(["通知号", "商家ID", "提交时间", "整改说明", "提交凭证", "是否逾期提交", "复查状态"])
style_header(ws, 3, 7)
n_submit_rows = 0
for i, (mid, vt, issue, action, status, submit, review, rej, reason) in enumerate(NOTICES, 1):
    if submit is None:
        continue
    n_submit_rows += 1
    nid = "TZ-2025-%04d" % i
    ddl = d(issue) + timedelta(days=RECTIFY_DAYS)
    late = "是" if d(submit) > ddl else "否"
    cred = {"已通过": "整改截图+修改后页面链接", "待复查": "整改截图+修改后页面链接",
            "驳回": "整改截图（复查未通过）", "逾期提交待复查": "整改截图+修改后页面链接"}[status]
    ws.append([nid, mid, submit, action + "（已执行）", cred, late, review])
autowidth(ws, [12, 10, 12, 40, 26, 12, 10])
wrap_all(ws, min_row=3)
ws.append([])
ws.append(["口径说明", "逾期提交=提交时间晚于整改期限（自期限次日起算）；平台复查时限为提交后5个工作日（TR-06），逾期未复查由审核组长督办。"])
wb.save(os.path.join(ATT, '附件02_商家整改提交记录.xlsx'))
print('write 附件02 rows=%d' % n_submit_rows, os.path.getsize(os.path.join(ATT, '附件02_商家整改提交记录.xlsx')))
assert n_submit_rows == 25

# ================= 附件03 平台复查与自动巡检记录 =================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "复查与巡检记录"
write_title(ws, "%s · 平台复查与自动巡检记录（截至%s）" % (PLATFORM, BASE.isoformat()), 7)
ws.append([])
ws.append(["通知号", "商家ID", "巡检日期", "巡检结果", "复查结论", "驳回原因", "说明"])
style_header(ws, 3, 7)
SCAN_NOTE = {
    "已通过": "复查通过，违规内容已清除，结案",
    "待复查": "已提交待复查，复查队列处理中",
    "驳回": "复查驳回：整改未达标，须5个工作日内二次整改",
    "逾期未提交": "逾期未提交，自动巡检仍检出违规内容",
    "期限内未提交": "整改期内，自动巡检持续监测",
    "逾期提交待复查": "逾期补交，转入复查队列",
}
for i, (mid, vt, issue, action, status, submit, review, rej, reason) in enumerate(NOTICES, 1):
    nid = "TZ-2025-%04d" % i
    ddl = d(issue) + timedelta(days=RECTIFY_DAYS)
    if status == "已通过":
        scan, concl = d(submit) + timedelta(days=3), "复查通过"
    elif status in ("待复查", "逾期提交待复查"):
        scan, concl = d(submit) + timedelta(days=2), "待复查"
    elif status == "驳回":
        scan, concl = d(rej), "复查驳回"
    elif status == "逾期未提交":
        scan, concl = ddl + timedelta(days=1), "逾期未整改"
    else:
        scan, concl = BASE - timedelta(days=1), "期限内监测中"
    ws.append([nid, mid, scan.isoformat(),
               "违规内容仍检出" if status in ("驳回", "逾期未提交") else ("已清除" if status == "已通过" else "整改提交待核"),
               concl, BR_NAMES.get(reason, "—") if reason else "—", SCAN_NOTE[status]])
autowidth(ws, [12, 10, 12, 16, 12, 52, 44])
wrap_all(ws, min_row=3)
ws.append([])
ws.append(["口径说明", "自动巡检每日对整改期内及逾期案件执行内容扫描；复查结论以人工复查为准；驳回原因按BR-01~04分类登记。"])
wb.save(os.path.join(ATT, '附件03_平台复查与自动巡检记录.xlsx'))
print('write 附件03', os.path.getsize(os.path.join(ATT, '附件03_平台复查与自动巡检记录.xlsx')))

# ================= 附件04 逾期与升级处置规则 =================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "逾期升级规则"
write_title(ws, "%s · 违规整改逾期与升级处置规则（%s版）" % (PLATFORM, RULE_VER), 2)
ws.append([])
ws.append(["规则编号", "规则内容"])
style_header(ws, 3, 2)
tr = [
    ["TR-01", "整改期：自通知送达次日起30个自然日；整改动作以通知书列明为准。"],
    ["TR-02", "逾期未提交分级：逾期即进入处置；逾期1~7日→扣6分+催告（L1）；逾期8~15日→扣10分+L2店铺降权+3日补交令；逾期>15日→L3下架处置转GV审批+扣10分。逾期天数自整改期限次日起算至跟踪基准日。"],
    ["TR-03", "复查驳回：商家须在驳回后5个工作日内二次整改并重新提交；窗口内未重新提交的，按二次整改窗口逾期天数适用TR-02同一分级（1~7日扣6分+催告/8~15日扣10分+L2/＞15日L3下架转审批）；窗口内已提交的转待复查。"],
    ["TR-04", "逾期提交：提交日晚于整改期限的，按补交逾期天数适用扣分档（1~7日扣6分/8~15日及以上扣10分），照常复查不直接升级；复查通过后补交逾期≥8日的执行L2店铺降权30天。"],
    ["TR-05", "同类复发：商家近12个月同类违规≥2次（含本案）→处置建议升档一级；与TR-02/TR-03升级叠加时取最高级别。"],
    ["TR-06", "复查时限：商家提交整改后5个工作日内出具复查结论；逾期未复查的由审核组长督办。"],
    ["TR-07", "冻结预警：商家当前违规积分≥40且存在逾期案件（逾期未提交/逾期提交/驳回逾期）→直接冻结预警，报合规总监确认。"],
    ["TR-08", "跟踪口径：状态分为已通过/待复查/驳回/逾期未提交/期限内未提交/逾期提交待复查六类；逾期天数自期限次日起算；期限内案件按整改期限逐日倒排剩余天数（剩余≤7日为临期）；复查通过率=复查通过/(复查通过+复查驳回)，待复查中不计入分母；所有百分比须标注分母（分母=45件通知）。"],
]
for r in tr:
    ws.append(r)
autowidth(ws, [10, 120])
wrap_all(ws, min_row=3)
ws2 = wb.create_sheet("驳回原因分类")
write_title(ws2, "复查驳回原因分类BR-01~04（附件03驳回案件逐案登记）", 2)
ws2.append([])
ws2.append(["分类编号", "驳回原因"])
style_header(ws2, 3, 2)
for k in ("BR-01", "BR-02", "BR-03", "BR-04"):
    ws2.append([k, BR_NAMES[k]])
autowidth(ws2, [10, 90])
wrap_all(ws2, min_row=3)
ws3 = wb.create_sheet("状态机")
write_title(ws3, "违规整改状态机全链（通知→提交→复查→关闭/驳回重改→逾期升级）", 3)
ws3.append([])
ws3.append(["环节", "触发条件", "流转去向"])
style_header(ws3, 3, 3)
sm = [
    ["通知发出", "巡检/举报/审核判定违规→生成整改通知（TZ编号，30日期限）", "进入整改期，台账登记"],
    ["整改提交", "商家按通知要求整改并提交凭证", "提交≤期限→待复查；提交>期限→逾期提交待复查（TR-04扣分）"],
    ["平台复查", "提交后5个工作日内人工复查（TR-06）", "通过→已通过结案；驳回→驳回重改"],
    ["驳回重改", "驳回后5个工作日内二次整改（TR-03）", "窗口内提交→待复查；窗口逾期→按TR-02分级升级"],
    ["逾期升级", "期限次日起未提交/窗口逾期/补交逾期", "L1扣6催告→L2扣10降权→L3下架转GV审批；复发升档、积分≥40冻结预警"],
    ["关闭结案", "复查通过", "违规内容清除，案件关闭；积分按GV规则核销"],
]
for r in sm:
    ws3.append(r)
autowidth(ws3, [12, 60, 50])
wrap_all(ws3, min_row=3)
wb.save(os.path.join(ATT, '附件04_逾期与升级处置规则.xlsx'))
print('write 附件04', os.path.getsize(os.path.join(ATT, '附件04_逾期与升级处置规则.xlsx')))

# ================= 附件05 商家分层与违规积分 =================
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "商家分层与积分"
write_title(ws, "%s · 商家分层与违规积分（截至%s）" % (PLATFORM, BASE.isoformat()), 7)
ws.append([])
ws.append(["商家ID", "商家名称", "主营类目", "层级", "当前违规积分", "近12个月历史违规次数", "历史违规明细"])
style_header(ws, 3, 7)
used = sorted(set(n[0] for n in NOTICES))
for mid in used:
    m = M[mid]
    ws.append([mid, m[1], m[2], m[3], m[5], len(m[7]), hist_str(mid)])
autowidth(ws, [10, 18, 12, 8, 12, 16, 80])
wrap_all(ws, min_row=3)
ws.append([])
ws.append(["口径说明", "层级与积分口径同内容治理模块；历史违规明细含日期/类型/历史处置，不含本台账45件在办案件；TR-05「同类≥2次含本案」=历史同类次数+1。"])
wb.save(os.path.join(ATT, '附件05_商家分层与违规积分.xlsx'))
print('write 附件05 merchants=%d' % len(used), os.path.getsize(os.path.join(ATT, '附件05_商家分层与违规积分.xlsx')))

# ================= deliverable 违规整改状态跟踪报告.xlsx =================
wb = openpyxl.Workbook()
# Sheet1 跟踪总览
ws = wb.active
ws.title = "跟踪总览"
ws.append(["%s · 违规整改状态跟踪报告" % PLATFORM])
ws.append(["跟踪基准日", BASE.isoformat(), "整改通知总数", 45, "规则依据", "%s / %s" % (RULE_VER, APPROVAL_VER)])
ws.append([])
ws.append(["一、状态分布（分母=45件整改通知）"])
ws.append(["状态", "件数", "占比"])
for c in ws[5]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
order = ["已通过", "待复查", "驳回", "逾期未提交", "期限内未提交", "逾期提交待复查"]
for k in order:
    n = counts.get(k, 0)
    ws.append([k, n, "%.1f%%" % (n / 45 * 100)])
ws.append([])
ws.append(["二、逾期分级与升级关键指标"])
ws.append(["指标", "数值", "口径"])
for c in ws[ws.max_row]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
metrics = [
    ["存在逾期记录案件", len(n_od_cases), "逾期天数>0：逾期未提交14+驳回逾期3+逾期提交1"],
    ["逾期未提交整改", len(od_unsub), "台账状态=逾期未提交，od区间1~23天合计%d天" % sum(n["overdue_days"] for n in od_unsub)],
    ["逾期分级 L1(1~7日)", tier_cnt.get("L1", 0), "逾期未提交档，扣6分+催告"],
    ["逾期分级 L2(8~15日)", tier_cnt.get("L2", 0), "逾期未提交档，扣10分+L2降权+3日补交令"],
    ["逾期分级 L3(>15日)", tier_cnt.get("L3", 0), "逾期未提交档，L3下架转GV审批+扣10分"],
    ["驳回案件", len(derived["rejects"]), "逾期%d件/窗口内%d件" % (len(rej_od), len(rej_in))],
    ["驳回逾期分级", "L3×%d/L2×%d/L1×%d" % (sum(1 for n in rej_od if n['tier']=='L3'), sum(1 for n in rej_od if n['tier']=='L2'), sum(1 for n in rej_od if n['tier']=='L1')), "按二次整改窗口逾期天数适用TR-02分级"],
    ["扣分合计", derived["penalty_points"], "逾期未提交+驳回逾期+逾期提交逐案分档计分"],
    ["复查通过率", "%.1f%%" % (derived["review_pass_rate"] * 100), "复查通过14/(通过14+驳回5)，待复查不计入（TR-08）"],
    ["复查时限超期", len(review_late_concluded) + len(derived["review_overdue"]), "已下结论超5个工作日%d件+待复查超期%d件" % (len(review_late_concluded), len(derived["review_overdue"]))],
    ["同类复发未结案", len(derived["recurrence"]), "近12个月同类违规≥2次含本案（TR-05）"],
    ["冻结预警商家", len(derived["freeze_warn"]), "当前积分≥40且存在逾期案件（TR-07）"],
]
for r in metrics:
    ws.append(r)
ws.append([])
ws.append(["三、冻结预警名单（TR-07，报合规总监确认）"])
ws.append(["商家ID", "商家名称", "当前违规积分"])
for c in ws[ws.max_row]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
for f in derived["freeze_warn"]:
    ws.append([f["mid"], f["name"], f["points"]])
autowidth(ws, [26, 12, 70])
wrap_all(ws)

# Sheet2 案件状态明细（45件全链）
ws2 = wb.create_sheet("案件状态明细")
ws2.append(["通知号", "商家ID", "商家名称", "违规类型", "通知日期", "整改期限", "提交时间", "复查结论", "驳回/窗口截止", "逾期天数", "剩余天数", "当前状态", "处置建议"])
for c in ws2[1]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
for n in derived["notices"]:
    ws2.append([n["nid"], n["mid"], n["mname"], n["vt"], n["issue"], n["ddl"],
                n["submit"] or "—", n["review"] or "—",
                (n.get("reject") or "—") + ("/" + n["win_end"] if n.get("win_end") else ""),
                n["overdue_days"] or "—", n["remaining_days"] if n["remaining_days"] is not None else (n.get("win_remain") if n.get("win_remain") is not None and n["overdue_days"] == 0 else "—"),
                n["status"], n["esc"]])
autowidth(ws2, [12, 9, 16, 8, 11, 11, 11, 10, 20, 9, 9, 14, 60])
wrap_all(ws2, min_row=2)

# Sheet3 逾期分级清单
ws3 = wb.create_sheet("逾期分级清单")
ws3.append(["通知号", "商家ID", "商家名称", "违规类型", "整改期限", "逾期天数", "分级", "扣分", "处置建议"])
for c in ws3[1]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
for n in sorted(n_od_cases, key=lambda x: -x["overdue_days"]):
    ws3.append([n["nid"], n["mid"], n["mname"], n["vt"], n["ddl"], n["overdue_days"],
                n["tier"], penalty_of(n["overdue_days"]), n["esc"]])
autowidth(ws3, [12, 9, 16, 8, 11, 9, 7, 7, 70])
wrap_all(ws3, min_row=2)

# Sheet4 期限倒排清单
ws4 = wb.create_sheet("期限倒排清单")
ws4.append(["通知号", "商家ID", "商家名称", "违规类型", "整改期限", "剩余天数", "倒排状态", "行动"])
for c in ws4[1]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
for n in sorted(derived["in_period"], key=lambda x: x["remaining_days"]):
    ws4.append([n["nid"], n["mid"], n["mname"], n["vt"], n["ddl"], n["remaining_days"],
                n["esc"], "每日自动巡检+临期前3日提醒商家" if n["remaining_days"] <= 7 else "期限内监测"])
autowidth(ws4, [12, 9, 16, 8, 11, 9, 20, 40])
wrap_all(ws4, min_row=2)

# Sheet5 驳回与复查
ws5 = wb.create_sheet("驳回与复查")
ws5.append(["一、驳回案件（5件）：二次整改窗口=驳回日+5个工作日"])
ws5.append(["通知号", "商家ID", "商家名称", "违规类型", "驳回日期", "窗口截止", "窗口逾期天数", "驳回原因", "处置"])
for c in ws5[2]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
for n in derived["rejects"]:
    ws5.append([n["nid"], n["mid"], n["mname"], n["vt"], n["reject"], n["win_end"],
                n["overdue_days"] if n["overdue_days"] > 0 else "窗口内剩%s日" % n["win_remain"],
                n["reject_reason"], n["esc"]])
ws5.append([])
ws5.append(["二、待复查案件（5件）：复查时限=提交日+5个工作日（TR-06）"])
ws5.append(["通知号", "商家ID", "商家名称", "违规类型", "提交时间", "复查截止", "复查状态", "处置"])
for c in ws5[ws5.max_row]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
pend_only = [n for n in derived["pending"] if n["status"] == "待复查"]
for n in pend_only:
    ws5.append([n["nid"], n["mid"], n["mname"], n["vt"], n["submit"], n["review_due"], n["esc"], "督办/正常排队"])
ws5.append([])
ws5.append(["三、复查质量指标"])
ws5.append(["指标", "数值", "口径"])
for c in ws5[ws5.max_row]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
ws5.append(["复查通过率", "%.1f%%（14/19）" % (derived["review_pass_rate"] * 100), "通过/(通过+驳回)，待复查不计入"])
ws5.append(["驳回原因分布", "；".join("%s×%d" % (k, br_cnt[k]) for k in ("BR-01", "BR-02", "BR-03", "BR-04")), "5件驳回逐案登记"])
ws5.append(["复查时限超期", "%d件" % (len(review_late_concluded) + len(derived["review_overdue"])), "已下结论超期%d件（%s）+待复查超期%d件（%s）" % (
    len(review_late_concluded), "、".join(review_late_concluded) if review_late_concluded else "无",
    len(derived["review_overdue"]), "、".join(n["nid"] for n in derived["review_overdue"]) if derived["review_overdue"] else "无")])
autowidth(ws5, [12, 9, 16, 8, 12, 12, 14, 60])
wrap_all(ws5)

# Sheet6 复发与冻结预警
ws6 = wb.create_sheet("复发与冻结预警")
ws6.append(["一、同类复发未结案（TR-05：近12个月同类≥2次含本案）", "件数", len(derived["recurrence"])])
ws6.append(["通知号", "商家ID", "商家名称", "违规类型", "当前状态", "历史同类次数", "逾期天数", "处置建议"])
for c in ws6[2]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
esc_map = {n["nid"]: n["esc"] for n in derived["notices"]}
for n in derived["notices"]:
    if n["nid"] in derived["recurrence"]:
        ws6.append([n["nid"], n["mid"], n["mname"], n["vt"], n["status"], n["hist_same"],
                    n["overdue_days"] or "—", esc_map.get(n["nid"], "")])
ws6.append([])
ws6.append(["二、冻结预警（TR-07：积分≥40且存在逾期案件）", "家数", len(derived["freeze_warn"])])
ws6.append(["商家ID", "商家名称", "当前违规积分", "逾期案件数", "报送"])
for c in ws6[ws6.max_row]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
for f in derived["freeze_warn"]:
    od_n = sum(1 for n in derived["notices"] if n["mid"] == f["mid"] and n["overdue_days"] > 0)
    ws6.append([f["mid"], f["name"], f["points"], "%d件" % od_n, "合规总监48小时内确认"])
autowidth(ws6, [12, 9, 16, 8, 14, 12, 9, 60])
wrap_all(ws6)

# Sheet7 行动建议
ws7 = wb.create_sheet("行动建议")
ws7.append(["类别", "数量", "行动建议", "责任人/时限"])
for c in ws7[1]:
    c.font = openpyxl.styles.Font(bold=True)
    c.fill = openpyxl.styles.PatternFill("solid", fgColor="D9E1F2")
l1_unsub = [n for n in od_unsub if n["tier"] == "L1"]
l2_unsub = [n for n in od_unsub if n["tier"] == "L2"]
l3_unsub = [n for n in od_unsub if n["tier"] == "L3"]
rej_od_l = {t: [n for n in rej_od if n["tier"] == t] for t in ("L1", "L2", "L3")}
actions = [
    ["L3下架转GV审批", "%d件（逾期未提交%d+驳回逾期%d）" % (len(l3_cases), len(l3_unsub), len(rej_od_l["L3"])),
     "按%s提交L3下架处置审批（含扣10分与下架执行）" % APPROVAL_VER, "治理运营专员，3个工作日内"],
    ["L2降权处置", "%d件立即执行（逾期未提交%d+驳回逾期%d）+逾期提交1件待复查通过后执行" % (len(l2_unsub) + len(rej_od_l["L2"]), len(l2_unsub), len(rej_od_l["L2"])),
     "扣10分+店铺降权30天+3日补交令；逾期提交案件复查通过后补执行降权", "系统自动+治理运营专员复核"],
    ["L1扣分催告", "%d件（逾期未提交%d+驳回逾期%d）" % (len(l1_unsub) + len(rej_od_l["L1"]), len(l1_unsub), len(rej_od_l["L1"])),
     "扣6分并发送催告通知，跟踪二次提交", "系统自动+专员复核，持续跟踪"],
    ["逾期提交复查", "1件（TZ-2025-0045补交逾期9日）",
     "扣10分照常复查；通过后执行L2降权30天", "审核组长，5个工作日内出复查结论"],
    ["驳回窗口内督办", "%d件（剩余1日/3日）" % len(rej_in),
     "二次整改窗口内每日提醒，到期未交按TR-03分级升级", "治理运营专员，每日"],
    ["复查队列督办", "%d件（超期%d+今日到期%d+在期%d）" % (len(pend_only), len(derived["review_overdue"]), sum(1 for n in pend_only if n["esc"].startswith("复查今日")), len(pend_only) - len(derived["review_overdue"]) - sum(1 for n in pend_only if n["esc"].startswith("复查今日"))),
     "复查超期案件优先出结论；今日到期案件当日处理", "审核组长督办"],
    ["期限内监测", "%d件（临期%d+今日到期%d+非临期%d）" % (len(derived["in_period"]), sum(1 for n in derived["in_period"] if 0 < n["remaining_days"] <= 7), sum(1 for n in derived["in_period"] if n["remaining_days"] == 0), sum(1 for n in derived["in_period"] if n["remaining_days"] > 7)),
     "每日自动巡检；临期案件前3日提醒商家；今日到期案件当日跟进", "系统自动+专员临期提醒"],
    ["同类复发升档", "%d件" % len(derived["recurrence"]),
     "未结案复发案件处置建议升档一级，优先复核", "治理运营专员，本周内"],
    ["冻结预警", "%d家" % len(derived["freeze_warn"]),
     "报合规总监确认后执行商家冻结预警", "合规总监，48小时内"],
]
for r in actions:
    ws7.append(r)
autowidth(ws7, [16, 40, 60, 30])
wrap_all(ws7)

# Sheet8 口径说明
ws8 = wb.create_sheet("口径说明")
bnd = [
    ("状态机全链", "通知发出→整改提交→平台复查→通过关闭/驳回重改(5个工作日窗口)→逾期升级处置(L1扣6/L2扣10降权/L3下架转GV)；本报告为常规期限状态机跟踪，非大促冲刺排期"),
    ("整改期限", "30个自然日，自通知送达次日起算（TR-01）；ddl=通知日期+30日；逾期天数自期限次日起算至2025-11-10"),
    ("逾期分级", "od 1~7日→L1扣6分+催告；od 8~15日→L2扣10分+店铺降权+3日补交令；od>15日→L3下架转GV-2025-11审批+扣10分；驳回案件按二次整改窗口逾期天数适用同一分级"),
    ("逾期提交", "补交逾期按天数档扣分（1~7日6分/≥8日10分）照常复查不直接升级；复查通过后补交逾期≥8日执行L2降权30天（TR-04）"),
    ("期限倒排", "期限内未提交案件按ddl-基准日逐日倒排剩余天数；剩余≤7日为临期预警；剩余0日=今日到期（M-1004案）"),
    ("复查口径", "复查时限=提交后5个工作日（TR-06）；复查通过率=通过/(通过+驳回)=14/19=73.7%，待复查中不计入分母；复查超期督办含已下结论超期与待复查超期"),
    ("驳回原因", "BR-01整改不完整/BR-02佐证不足/BR-03方式不当/BR-04重复提交未更新；5件驳回逐案登记（BR-01×2/BR-02×1/BR-03×1/BR-04×1）"),
    ("同类复发", "TR-05：近12个月同类违规≥2次含本案=历史同类次数+1；未结案复发%d件，处置建议升档一级" % len(derived["recurrence"])),
    ("冻结预警", "TR-07：当前违规积分≥40且存在逾期案件→M-1014童趣世界(40分)、M-1023小熊日记(45分)共2家，报合规总监确认"),
    ("边界判例", "①M-1004期限内案件今日到期（剩余0日）非逾期；②M-1026补交逾期9日属8~15档扣10分但不直接升级；③M-1008驳回窗口逾期19日达L3下架档；④M-1012/M-1020等商家多案件并行跟踪互不影响判定"),
]
for r in bnd:
    ws8.append(r)
autowidth(ws8, [14, 120])
wrap_all(ws8)
wb.save(os.path.join(DEL, '违规整改状态跟踪报告.xlsx'))
print('write deliverable', os.path.getsize(os.path.join(DEL, '违规整改状态跟踪报告.xlsx')))

# ================= validate =================
def validate():
    assert len(NOTICES) == 45
    assert dict(counts) == {"已通过": 14, "待复查": 5, "驳回": 5,
                            "逾期未提交": 14, "期限内未提交": 6, "逾期提交待复查": 1}, dict(counts)
    # 逾期未提交分级
    assert tier_cnt == {"L1": 8, "L2": 4, "L3": 2}, tier_cnt
    assert sorted(n["overdue_days"] for n in od_unsub) == sorted([23, 19, 13, 11, 10, 8, 7, 6, 5, 4, 3, 2, 1, 6])
    # 驳回：逾期3(L3/L2/L1)+在期2
    assert len(rej_od) == 3 and len(rej_in) == 2
    assert sorted(n["overdue_days"] for n in rej_od) == [5, 10, 19]
    # 期限内倒排
    assert sorted(n["remaining_days"] for n in derived["in_period"]) == [0, 2, 4, 5, 7, 9]
    # 逾期天数合计
    assert od_days_sum == 118 + 34 + 9, od_days_sum
    # 扣分合计：未提交8*6+4*10+2*10=108；驳回6+10+10=26；逾期提交10 → 144
    assert derived["penalty_points"] == 144, derived["penalty_points"]
    # 复查通过率
    assert derived["review_pass_rate"] == round(14 / 19, 4)
    # 冻结预警
    assert [f["mid"] for f in derived["freeze_warn"]] == ["M-1014", "M-1023"]
    # 逾期天数>0案件数=14+3+1=18
    assert len(n_od_cases) == 18
    # 提交记录25行
    assert sum(1 for n in NOTICES if n[5]) == 25
    # 临界判例
    m1004 = [n for n in derived["notices"] if n["nid"] == "TZ-2025-0039"][0]
    assert m1004["status"] == "期限内未提交" and m1004["remaining_days"] == 0
    m1026s = [n for n in derived["notices"] if n["nid"] == "TZ-2025-0045"][0]
    assert m1026s["status"] == "逾期提交待复查" and m1026s["overdue_days"] == 9
    print("validate OK: counts=%s od_tier=%s rej_od=%s penalty=%d pass_rate=%.4f recur=%d freeze=%s od_cases=%d" % (
        dict(counts), tier_cnt, sorted(n["overdue_days"] for n in rej_od),
        derived["penalty_points"], derived["review_pass_rate"],
        len(derived["recurrence"]), [f["mid"] for f in derived["freeze_warn"]], len(n_od_cases)))


# ================= stats.json =================
def write_stats():
    stats = {
        "tid": TID,
        "scenario": "棉朵BloomBaby母婴跨境平台45件违规整改通知30日期限常规状态机跟踪：通知→提交→复查→关闭/驳回重改→逾期升级全链+逐日倒排+逾期分级+复查通过率/驳回原因分类",
        "baseline": BASE.isoformat(),
        "rules": {"rectify_days": RECTIFY_DAYS, "review_wd": REVIEW_WD, "reject_wd": REJECT_WD,
                  "rule_ver": RULE_VER, "approval_ver": APPROVAL_VER},
        "meta": {
            "meta_hit": True,
            "ability_options_source": "参考包7705057207797092122 ability文本4个条目，去除旧后缀[4/6]后pick全选合成[4/4]",
            "ability_pick": [0, 1, 2, 3],
            "note": "平台能力选项数量/顺序以领取时为准",
        },
        "counts": dict(counts),
        "total": 45,
        "overdue": {
            "cases_with_od": len(n_od_cases),
            "unsubmitted": {"count": len(od_unsub), "od_min": min(n["overdue_days"] for n in od_unsub),
                            "od_max": max(n["overdue_days"] for n in od_unsub),
                            "od_sum": sum(n["overdue_days"] for n in od_unsub),
                            "tier": dict(tier_cnt)},
            "reject_overdue": {"count": len(rej_od), "ods": sorted(n["overdue_days"] for n in rej_od)},
            "late_submit": {"count": len(derived["late_submit"]),
                            "od": derived["late_submit"][0]["overdue_days"]},
            "od_days_total": od_days_sum,
        },
        "in_period": {
            "count": len(derived["in_period"]),
            "remaining": sorted(n["remaining_days"] for n in derived["in_period"]),
            "near_deadline_le7": sum(1 for n in derived["in_period"] if 0 < n["remaining_days"] <= 7),
            "due_today": sum(1 for n in derived["in_period"] if n["remaining_days"] == 0),
        },
        "rejects": {
            "count": len(derived["rejects"]),
            "overdue": len(rej_od), "in_window": len(rej_in),
            "reason_dist": dict(br_cnt),
            "detail": [{"nid": n["nid"], "mid": n["mid"], "reject": n["reject"],
                        "win_end": n["win_end"], "od": n["overdue_days"], "reason": n["reject_reason"]}
                       for n in derived["rejects"]],
        },
        "review": {
            "pass": n_pass, "reject": n_rej,
            "pass_rate": derived["review_pass_rate"],
            "pending": len(derived["pending"]),
            "overdue_pending": [n["nid"] for n in derived["review_overdue"]],
            "late_concluded": review_late_concluded,
            "late_total": len(review_late_concluded) + len(derived["review_overdue"]),
        },
        "penalty": {
            "total_points": derived["penalty_points"],
            "tier_dist_all_od": {"L1": len(l1_cases), "L2": len(l2_cases), "L3": len(l3_cases),
                                 "note": "全部18件逾期记录(未提交14+驳回3+逾期提交1)按od档位分布"},
            "unsubmitted_tier": dict(tier_cnt),
            "reject_od_tier": {"L1": sum(1 for n in rej_od if n['tier'] == 'L1'),
                               "L2": sum(1 for n in rej_od if n['tier'] == 'L2'),
                               "L3": sum(1 for n in rej_od if n['tier'] == 'L3')},
        },
        "recurrence": {"count": len(derived["recurrence"]), "nids": derived["recurrence"]},
        "freeze_warn": derived["freeze_warn"],
        "boundary_cases": [
            "M-1004(TZ-0039)期限内案件今日到期：ddl=2025-11-10=基准日，剩余0日非逾期",
            "M-1026(TZ-0045)补交逾期9日属8~15档扣10分，照常复查不直接升级，复查通过后执行L2降权30天",
            "M-1008(TZ-0023)驳回二次窗口逾期19日达L3下架档；M-1004(TZ-0020)驳回逾期10日L2；M-1017(TZ-0021)驳回逾期5日L1",
            "M-1014童趣世界(40分)/M-1023小熊日记(45分)积分≥40且有逾期案件→冻结预警2家",
            "复查时限超期%d件：已下结论超期%s+待复查超期%s" % (
                len(review_late_concluded) + len(derived["review_overdue"]),
                "/".join(review_late_concluded) or "无",
                "/".join(n["nid"] for n in derived["review_overdue"]) or "无"),
            "同一商家多案件并行：M-1021三案(已通过/逾期未提交/期限内)、M-1026两案(驳回/逾期提交)等互不影响判定",
        ],
        "equations": {
            "counts": "已通过14+待复查5+驳回5+逾期未提交14+期限内未提交6+逾期提交1=45",
            "od_tier": "逾期未提交od分布：L1(1~7)×8/L2(8~15)×4/L3(>15)×2，od合计%d天" % sum(n["overdue_days"] for n in od_unsub),
            "penalty": "扣分=%d未提交(8×6+4×10+2×10)+%d驳回逾期(6+10+10)+%d逾期提交=%d" % (
                len(od_unsub), len(rej_od), len(derived["late_submit"]), derived["penalty_points"]),
            "pass_rate": "复查通过率=14/(14+5)=%.1f%%" % (derived["review_pass_rate"] * 100),
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def main():
    validate()
    write_stats()
    print('done tid=%s counts=%s penalty=%d pass_rate=%.4f' % (
        TID, dict(counts), derived["penalty_points"], derived["review_pass_rate"]))


if __name__ == '__main__':
    main()
