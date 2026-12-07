#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037502480305974 客户生命周期运营工作流 > 优化客户触达频次（P2）
场景：棉朵BloomBaby客户运营中心，观测窗口 2025-11-03~2025-11-30
  （双11爆发期+黑五，28天=4周），治理基准日 2025-12-01，面向圣诞+年货节档期。
  大促期各渠道（短信/App Push/企微/邮件）各自频控、无合并口径，客户过载投诉上升；
  任务=合并频控核算 + 疲劳度评分分档 + 降频/静默/豁免清单 + 削减测算。
结构参照 7705057296229814016（设计客户触达旅程）。
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, sys, hashlib
ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037502480305974")
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

WINDOW = "2025-11-03~2025-11-30"
BASE_DATE = "2025-12-01"
WEEKS = 4

def h(cid, salt=""):
    return int(hashlib.md5(f"{cid}|{salt}".encode()).hexdigest()[:8], 16)

# ============ 规则参数 ============
# FC-02 合并触达量 T=Σ4渠道营销触达次（交易类不计）；大促期合并上限 T_CAP_PROMO
T_CAP_PROMO = 36        # 大促期 4周合并上限（周均9次）
T_CAP_NORMAL = 24       # 常规期 4周合并上限（周均6次，治理后口径）
# FS-01 疲劳分权重（侵入性）：SMS 6 / 企微 4 / Push 1.5 / EDM 1
W_SMS, W_WC, W_PUSH, W_EDM = 6, 4, 1.5, 1
DED_CLK, DED_BUY, DED_CAP = 2, 4, 40   # 响应抵扣：点击-2/购买-4，上限-40
NEG_UNSUB, NEG_BLOCK, NEG_COMPLAINT = 50, 30, 80
# 档位阈值 FS-T1~T4
T_WATCH, T_OVER, T_SEVERE = 45, 85, 130
# 降频后 4周渠道上限：降频A(过载) / 静默(严重过载)
CAP_A = {"sms": 4, "wc": 6, "push": 12, "edm": 6}
CAP_S = {"sms": 0, "wc": 3, "push": 6, "edm": 3}
# 渠道单触成本 USD（附件04）
COST = {"sms": 0.045, "push": 0.002, "wc": 0.003, "edm": 0.008}
EXEMPT_MAX_RATE = 0.08   # 豁免占比上限（有效客户）

# ============ 客户分群 ============
# (阶段, 人数, 等级分布[(等级,千分比)], sms,push,wc,edm(闭区间), 点击, 窗口购买, 最近购买天, 90天订单, gmv区间, 退订‰,屏蔽‰,投诉‰)
SEG = [
    ("S1新客未购",   600, [("普通会员", 1000)],
     (1, 4), (8, 16), (2, 6), (5, 9), (2, 8), (0, 0), None, (0, 0), (0, 0),      15, 40, 2),
    ("S2首购客户",   900, [("普通会员", 800), ("银卡", 200)],
     (3, 7), (12, 22), (4, 8), (7, 11), (3, 10), (0, 2), (5, 45), (1, 2), (68, 150),   25, 60, 3),
    ("S3复购客户",  1100, [("普通会员", 250), ("银卡", 600), ("金卡", 150)],
     (3, 6), (12, 20), (3, 7), (6, 10), (3, 9), (0, 2), (8, 50), (2, 4), (150, 400),   20, 50, 3),
    ("S4忠诚客户",   500, [("银卡", 150), ("金卡", 550), ("铂金", 300)],
     (2, 5), (10, 16), (2, 5), (5, 8), (6, 14), (1, 3), (3, 30), (4, 7), (400, 900),   10, 30, 2),
    ("S5沉睡客户",   300, [("普通会员", 300), ("银卡", 500), ("金卡", 200)],
     (4, 8), (16, 28), (4, 9), (8, 14), (0, 3), (0, 1), (60, 90), (1, 2), (60, 180),   60, 120, 10),
    ("S6流失预警",   200, [("普通会员", 700), ("银卡", 300)],
     (3, 6), (12, 24), (3, 7), (6, 12), (0, 2), (0, 0), (91, 150), (0, 1), (0, 120),   90, 150, 15),
]
TOT = sum(s[1] for s in SEG)   # 3600
N_TEST = 8                      # 内部测试账号（数据噪声，须剔除）

def pick_tier(cid, dist):
    r = h(cid, "tier") % 1000
    acc = 0
    for name, pm in dist:
        acc += pm
        if r < acc:
            return name
    return dist[-1][0]

def rng(cid, salt, lo_hi):
    lo, hi = lo_hi
    return lo + h(cid, salt) % (hi - lo + 1)

customers = []
seq = 0
for (seg, n, tiers, sms_r, push_r, wc_r, edm_r, clk_r, buy_r, last_r, ord_r, gmv_r,
     unsub_pm, block_pm, compl_pm) in SEG:
    for _ in range(n):
        seq += 1
        cid = f"C{seq:05d}"
        c = dict(cid=cid, seg=seg, tier=pick_tier(cid, tiers),
                 sms=rng(cid, "sms", sms_r), push=rng(cid, "push", push_r),
                 wc=rng(cid, "wc", wc_r), edm=rng(cid, "edm", edm_r),
                 trans=rng(cid, "tr", (0, 5)),
                 clk=rng(cid, "clk", clk_r), buy=rng(cid, "buy", buy_r),
                 ord90=rng(cid, "o90", ord_r), note="")
        if last_r is None:
            c["last"] = ""   # 无购买
        else:
            c["last"] = rng(cid, "last", last_r)
        g0, g1 = gmv_r
        c["gmv"] = round(g0 + (h(cid, "gmv") % 1000) / 1000 * (g1 - g0), 1) if g1 else 0.0
        # 负反馈（退订/Push屏蔽/投诉）
        c["unsub"] = ""
        if h(cid, "uns") % 1000 < unsub_pm:
            c["unsub"] = ["SMS", "邮件", "企微", "SMS+邮件"][h(cid, "unc") % 4]
        c["block"] = 1 if h(cid, "blk") % 1000 < block_pm else 0
        c["complaint"] = 1 if h(cid, "cmp") % 1000 < compl_pm else 0
        c["post_unsub"] = 0
        customers.append(c)

# ============ VIP子群：S3金卡中大促加码推送目标组（约12%） ============
# 高价值复购客户被大促推送重点覆盖（高触达→过载档），但窗口高响应+近30天购买+无负反馈，
# 构成白名单豁免的主要来源（FC-07业务理由：机械降频的GMV损失大于退订风险）。
for c in customers:
    if c["seg"] == "S3复购客户" and c["tier"] == "金卡" and h(c["cid"], "vip") % 100 < 12:
        c.update(sms=rng(c["cid"], "vsms", (6, 8)), push=rng(c["cid"], "vpush", (24, 30)),
                 wc=rng(c["cid"], "vwc", (7, 9)), edm=rng(c["cid"], "vedm", (10, 12)),
                 clk=rng(c["cid"], "vclk", (6, 10)), buy=rng(c["cid"], "vbuy", (1, 2)),
                 last=rng(c["cid"], "vlast", (5, 25)), ord90=rng(c["cid"], "vo90", (3, 5)),
                 unsub="", block=0, complaint=0,
                 note="大促加码推送目标组（金卡高响应复购客户）")

# ============ 噪声1：8个内部测试账号（混入台账，须剔除） ============
for i in range(1, N_TEST + 1):
    cid = f"TEST-{i:03d}"
    customers.append(dict(cid=cid, seg="S3复购客户", tier="普通会员",
                          sms=rng(cid, "sms", (6, 10)), push=rng(cid, "push", (20, 30)),
                          wc=rng(cid, "wc", (8, 12)), edm=rng(cid, "edm", (10, 14)),
                          trans=0, clk=0, buy=0, ord90=0, last="", gmv=0.0,
                          unsub="", block=0, complaint=0, post_unsub=0,
                          note="内部测试账号（压测通道回流数据，治理统计须剔除）"))

# ============ 噪声2：退订后仍被触达（数据异常类型A，20个客户） ============
unsubbed = [c for c in customers if c["unsub"] and not c["cid"].startswith("TEST")]
for c in unsubbed[:20]:
    c["post_unsub"] = 1 + h(c["cid"], "pu") % 5
    c["note"] = (c["note"] + "；" if c["note"] else "") + "退订后仍触达，通道退订同步延迟，列入数据异常"

# ============ 派生计算（FC-02 / FS-01 / FC-06 / FC-07） ============
def fatigue(c):
    base = W_SMS * c["sms"] + W_WC * c["wc"] + W_PUSH * c["push"] + W_EDM * c["edm"]
    ded = min(DED_CAP, DED_CLK * c["clk"] + DED_BUY * c["buy"])
    neg = (NEG_UNSUB if c["unsub"] else 0) + (NEG_BLOCK if c["block"] else 0) \
          + (NEG_COMPLAINT if c["complaint"] else 0)
    return round(base - ded + neg, 1)

def band(fs):
    if fs >= T_SEVERE: return "严重过载"
    if fs >= T_OVER:   return "过载"
    if fs >= T_WATCH:  return "预警"
    return "正常"

valid = [c for c in customers if not c["cid"].startswith("TEST")]
for c in customers:
    c["T"] = c["sms"] + c["push"] + c["wc"] + c["edm"]
    c["wk"] = round(c["T"] / WEEKS, 1)
    c["fs"] = fatigue(c)
    c["band"] = band(c["fs"])
    c["over_T"] = c["T"] > T_CAP_PROMO
    # 豁免白名单（FC-07）：仅过载档可申请；严重过载不可豁免
    c["exempt"] = (c["band"] == "过载" and c["tier"] in ("金卡", "铂金")
                   and c["last"] != "" and c["last"] <= 30 and c["clk"] >= 4
                   and not c["unsub"] and not c["block"] and not c["complaint"])
    # 治理动作（FC-06）
    if c["band"] == "严重过载":
        c["action"] = "静默7天+严控"
        c["cap"] = CAP_S
    elif c["band"] == "过载":
        if c["exempt"]:
            c["action"] = "豁免-白名单"
            c["cap"] = None
        else:
            c["action"] = "降频50%"
            c["cap"] = CAP_A
    elif c["over_T"]:
        c["action"] = "降频-Push减半"   # 硬超限：T>36但FS<85（高触达高响应）
        c["cap"] = None
    else:
        c["action"] = "维持"
        c["cap"] = None
    # 削减测算（仅降频A/静默）：逐渠道 max(0, 实际-新上限)
    if c["cap"]:
        c["cut"] = {k: max(0, c[k] - c["cap"][k]) for k in ("sms", "push", "wc", "edm")}
    elif c["action"] == "降频-Push减半":
        c["cut"] = {"sms": 0, "push": c["push"] - (c["push"] + 1) // 2, "wc": 0, "edm": 0}
    else:
        c["cut"] = {"sms": 0, "push": 0, "wc": 0, "edm": 0}
    c["cut_n"] = sum(c["cut"].values())
    c["save"] = round(sum(c["cut"][k] * COST[k] for k in COST), 2)

# ============ 汇总统计 ============
def cnt(pred, pool=valid):
    return sum(1 for c in pool if pred(c))

stats = {"tot_rows": len(customers), "test_accounts": N_TEST, "valid": len(valid),
         "window": WINDOW, "weeks": WEEKS}
stats["seg"] = {s: cnt(lambda c, s=s: c["seg"] == s) for s, *_ in SEG}
stats["tier"] = {t: cnt(lambda c, t=t: c["tier"] == t)
                 for t in ("普通会员", "银卡", "金卡", "铂金")}
stats["band"] = {b: cnt(lambda c, b=b: c["band"] == b)
                 for b in ("正常", "预警", "过载", "严重过载")}
stats["action"] = {a: cnt(lambda c, a=a: c["action"] == a)
                   for a in ("维持", "降频-Push减半", "降频50%", "静默7天+严控", "豁免-白名单")}
stats["exempt"] = cnt(lambda c: c["exempt"])
stats["over_T"] = cnt(lambda c: c["over_T"])
stats["unsub"] = cnt(lambda c: c["unsub"])
stats["block"] = cnt(lambda c: c["block"])
stats["complaint"] = cnt(lambda c: c["complaint"])
stats["post_unsub"] = cnt(lambda c: c["post_unsub"] > 0)
stats["touch_tot"] = {k: sum(c[k] for c in valid) for k in ("sms", "push", "wc", "edm", "trans")}
stats["T_sum"] = sum(c["T"] for c in valid)
stats["cut_n"] = sum(c["cut_n"] for c in valid)
stats["save"] = round(sum(c["save"] for c in valid), 2)
stats["cut_rate"] = round(stats["cut_n"] / stats["T_sum"] * 100, 1)
# 分档×阶段交叉
stats["band_seg"] = {b: {s: cnt(lambda c, b=b, s=s: c["band"] == b and c["seg"] == s)
                         for s, *_ in SEG} for b in ("正常", "预警", "过载", "严重过载")}
# 分档触达合计
stats["band_T"] = {b: sum(c["T"] for c in valid if c["band"] == b)
                   for b in ("正常", "预警", "过载", "严重过载")}
# 降频/静默档细分节约
stats["save_A"] = round(sum(c["save"] for c in valid if c["action"] == "降频50%"), 2)
stats["save_S"] = round(sum(c["save"] for c in valid if c["action"] == "静默7天+严控"), 2)
stats["save_B"] = round(sum(c["save"] for c in valid if c["action"] == "降频-Push减半"), 2)
stats["cut_A"] = sum(c["cut_n"] for c in valid if c["action"] == "降频50%")
stats["cut_S"] = sum(c["cut_n"] for c in valid if c["action"] == "静默7天+严控")
stats["cut_B"] = sum(c["cut_n"] for c in valid if c["action"] == "降频-Push减半")
# 均值
stats["fs_avg"] = round(sum(c["fs"] for c in valid) / len(valid), 1)
stats["fs_max"] = max(c["fs"] for c in valid)
stats["exempt_rate"] = round(stats["exempt"] / len(valid) * 100, 2)
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ================= 附件01 客户触达台账 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "客户触达台账"
write_title(ws, f"全渠道客户触达台账（观测窗口{WINDOW}，{WEEKS}周；治理基准日{BASE_DATE}；营销触达与交易类触达分列）", 18)
ws.append(["客户ID", "生命周期阶段", "会员等级", "近90天订单数", "最近购买距今天数", "近90天GMV(USD)",
           "SMS触达次", "Push触达次", "企微触达次", "邮件触达次", "交易类触达次(不计频控)",
           "窗口内购买次数", "窗口内点击/打开次数", "退订渠道", "退订后仍触达次", "Push屏蔽", "投诉标记", "备注"])
style_header(ws, 2, 18)
for c in customers:
    ws.append([c["cid"], c["seg"], c["tier"], c["ord90"], c["last"], c["gmv"],
               c["sms"], c["push"], c["wc"], c["edm"], c["trans"], c["buy"], c["clk"],
               c["unsub"], c["post_unsub"], c["block"], c["complaint"], c["note"]])
autowidth(ws, [10, 12, 10, 12, 15, 13, 10, 11, 11, 11, 18, 12, 16, 10, 13, 9, 9, 46])
wrap_all(ws)
wb.save(os.path.join(ATT, "附件01_客户触达台账.xlsx"))
print("att01")

# ================= 附件02 频控规则与合并口径 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "频控规则"
write_title(ws, "全渠道合并频控规则（FC-2025-V1，2025-11-28客户运营中心发布，2025-12-01生效）", 4)
ws.append(["规则", "内容", "", ""]); style_header(ws, 2, 4)
for r in [
    ("FC-01 适用范围", f"观测窗口{WINDOW}（28天={WEEKS}周，覆盖双11爆发期+黑五）内全渠道营销触达；客户池=独立站+App+企微私域去重后可触达客户；短信/App Push/企业微信/邮件四渠道合并管理", "", ""),
    ("FC-02 合并触达量", f"合并触达量T=SMS+Push+企微+邮件营销触达次合计（窗口28天）；大促期合并上限T≤{T_CAP_PROMO}次/{WEEKS}周（周均≤9）；常规期合并上限T≤{T_CAP_NORMAL}次/{WEEKS}周（周均≤6，治理后口径）", "", ""),
    ("FC-03 交易类豁免", "订单确认/支付成功/物流发货签收/售后进度等交易类触达不计入营销频控，台账单列'交易类触达次'字段，疲劳分与合并触达量均不得计入", "", ""),
    ("FC-04 单渠道硬上限", "常规期：SMS≤2次/周、企微≤3次/周、邮件≤3次/周、Push≤1次/日且促销类Push须走合并频控池；大促期单渠道不设独立上限，由合并上限T统一约束", "", ""),
    ("FC-05 静默时段", "每日22:00-08:00（客户本地时区）禁止全部营销触达；交易类触达不受限", "", ""),
    ("FC-06 治理动作", "按疲劳分档位执行：正常/预警=维持现行频控；正常/预警但T>36=降频-Push减半（促销Push停一半）；过载=降频50%（4周上限SMS 4/企微6/Push12/邮件6）；严重过载=静默7天全营销停发+后续3周严控（4周上限SMS 0/企微3/Push6/邮件3，仅保留交易类与企微1v1人工）", "", ""),
    ("FC-07 豁免白名单", "仅'过载'档可申请豁免：会员等级金卡/铂金 且 最近购买≤30天 且 窗口点击/打开≥4次 且 无退订/无Push屏蔽/无投诉；豁免后保持现频控；严重过载档一律不得豁免；豁免占比≤有效客户8%", "", ""),
    ("FC-08 判定顺序", "①剔除内部测试账号→②计算合并触达量T与周均→③按FS-01计算疲劳分→④定档（正常/预警/过载/严重过载）→⑤过载档过白名单条件判豁免→⑥按FC-06派生治理动作；先命中先判定", "", ""),
]:
    ws.append(list(r))
for rr in ws.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws, [18, 130]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件02_频控规则与合并口径.xlsx"))
print("att02")

# ================= 附件03 疲劳度评分模型 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "疲劳度评分模型"
write_title(ws, "客户触达疲劳度评分模型（FS-01，窗口28天口径）", 5)
ws.append(["要素", "参数", "分值", "说明", ""]); style_header(ws, 2, 5)
for r in [
    ("触达基分-SMS", "W_SMS", "6分/次", "短信侵入性最强（锁屏强提醒、不可折叠）", ""),
    ("触达基分-企微", "W_WC", "4分/次", "企微会话列表强提醒，含群公告与1v1群发", ""),
    ("触达基分-Push", "W_PUSH", "1.5分/次", "App Push可折叠可划走，侵入性中等", ""),
    ("触达基分-邮件", "W_EDM", "1分/次", "邮件侵入性最低，客户自主查阅", ""),
    ("响应抵扣-点击/打开", "DED_CLK", "-2分/次", "任一渠道点击或打开计1次响应；负反馈客户点击仍抵扣但负反馈分独立累计", ""),
    ("响应抵扣-窗口购买", "DED_BUY", "-4分/次", "窗口内每成交1单抵扣4分", ""),
    ("响应抵扣上限", "DED_CAP", "-40分", "响应抵扣合计不超过40分", ""),
    ("负反馈加分-退订", "NEG_UNSUB", "+50分", "窗口内任一渠道退订（SMS退订/邮件退订/企微退群）", ""),
    ("负反馈加分-Push屏蔽", "NEG_BLOCK", "+30分", "系统级关闭App Push权限", ""),
    ("负反馈加分-投诉", "NEG_COMPLAINT", "+80分", "客服工单标记'骚扰/投诉触达过多'", ""),
    ("疲劳分公式", "FS", "FS=6×SMS+4×企微+1.5×Push+1×邮件−min(40,2×点击+4×购买)+50×退订+30×屏蔽+80×投诉", "负反馈按标记计1次不重复累计；保留1位小数", ""),
]:
    ws.append(list(r))
for rr in ws.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws, [24, 12, 70, 50, 4]); wrap_all(ws)

ws2 = wb.create_sheet("档位阈值与示例")
write_title(ws2, "疲劳分档位阈值（FS-T1~T4）与计算示例", 4)
ws2.append(["档位", "阈值", "治理含义", "示例"]); style_header(ws2, 2, 4)
for r in [
    ("正常", "FS<45", "触达负担可承受，维持现行频控", "忠诚客户：SMS3+Push12+企微3+邮件6→基分18+18+18+6=60，点击10次+购买2单抵扣28→FS=32"),
    ("预警", "45≤FS<85", "接近过载边缘，监控并暂停新增营销序列", "首购客户：SMS5+Push17+企微6+邮件9→基分30+24+25.5+9=88.5，点击6次抵扣12→FS=76.5"),
    ("过载", "85≤FS<130", "触达明显过量，降频50%或白名单豁免", "沉睡客户：SMS6+Push22+企微7+邮件11→基分36+28+33+11=108，点击1次抵扣2→FS=106"),
    ("严重过载", "FS≥130", "强负反馈或极端过载，静默7天+严控", "流失预警客户：SMS5+Push20+企微5+邮件10→基分30+20+30+10=90，抵扣0+退订50→FS=140"),
]:
    ws2.append(list(r))
for rr in ws2.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws2, [10, 14, 40, 90]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件03_疲劳度评分模型.xlsx"))
print("att03")

# ================= 附件04 渠道成本与退订基线 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "渠道成本与基线"
write_title(ws, "触达渠道单触成本与退订基线（CC-FQ-2025）", 5)
ws.append(["渠道", "单触成本(USD)", "窗口期基线退订率", "渠道特性", "说明"]); style_header(ws, 2, 5)
for r in [
    ("SMS短信", "0.045", "0.9%/触达客户", "锁屏强提醒、硬成本最高", "按实际发送条数计费"),
    ("App Push", "0.002", "屏蔽率5.2%", "可折叠可划走，成本最低", "Push屏蔽为系统级行为，恢复难度高"),
    ("企业微信", "0.003", "退群率1.4%", "会话强提醒，含群与1v1", "退群=私域资产流失，须严控"),
    ("邮件EDM", "0.008", "退订率0.6%", "侵入性最低", "海外主力渠道"),
    ("削减测算口径", "—", "—", "削减触达数=Σmax(0,实际次数−治理后4周上限)，按渠道分别计算", "节约成本=Σ各渠道削减次数×单触成本"),
    ("合并触达基线", "—", "—", f"大促期全渠道合并触达上限{T_CAP_PROMO}次/4周、常规期{T_CAP_NORMAL}次/4周", "治理目标为常规期口径回落"),
]:
    ws.append(list(r))
for rr in ws.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws, [14, 14, 18, 52, 44]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件04_渠道成本与退订基线.xlsx"))
print("att04")

# ================= 附件05 治理目标与豁免规则 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "治理目标与口径"
write_title(ws, "触达频次治理目标与KPI口径（治理基准日2025-12-01，面向圣诞+年货节档期）", 3)
ws.append(["项目", "目标/口径", "说明"]); style_header(ws, 2, 3)
for r in [
    ("G-01 判定覆盖", "有效客户100%完成疲劳分定档", "有效客户=台账剔除内部测试账号"),
    ("G-02 治理覆盖", "过载+严重过载客户100%进入降频/静默/豁免清单", "漏管即投诉与退订敞口"),
    ("G-03 豁免占比", f"豁免白名单≤有效客户{int(EXEMPT_MAX_RATE*100)}%", "防止豁免滥用稀释治理效果"),
    ("G-04 触达削减", "治理削减触达次数≥窗口总营销触达10%", "削减=Σmax(0,实际−新上限)；豁免客户不削减"),
    ("G-05 数据质量", "测试账号剔除率100%；退订后仍触达客户100%列入数据异常清单", "退订同步延迟须修复"),
    ("豁免业务理由", "金卡/铂金+近30天复购+高响应客户贡献GMV密度高，机械降频的GMV损失大于退订风险", "仅适用过载档，严重过载为体验红线不可豁免"),
    ("台账口径声明", "每行=1客户窗口聚合；'退订后仍触达次'>0为数据异常（退订同步延迟）；TEST-*为内部测试账号（压测通道回流，全部统计剔除）", "最近购买距今天数空值=无购买记录"),
    ("生效节奏", "2025-12-01静默/降频生效，12-08首次复核，12-25圣诞档按新规运行，年货节（2026-01）沿用常规期口径", ""),
]:
    ws.append(list(r))
for rr in ws.iter_rows(min_row=2):
    for c in rr: c.alignment = openpyxl.styles.Alignment(wrap_text=True, vertical="top")
autowidth(ws, [18, 70, 50]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件05_治理目标与豁免规则.xlsx"))
print("att05")

# ================= Deliverable 治理清单 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "治理总览"
write_title(ws, f"全渠道触达频次治理总览（观测窗口{WINDOW}，治理基准日{BASE_DATE}）", 4)
ws.append(["指标", "数值", "口径", "备注"]); style_header(ws, 2, 4)
b = stats["band"]; a = stats["action"]
for r in [
    ("台账行数", f"{stats['tot_rows']:,}", "客户×1行窗口聚合", f"含内部测试账号{stats['test_accounts']}行"),
    ("有效客户", f"{stats['valid']:,}", "剔除TEST-*测试账号", "G-01判定覆盖100%"),
    ("疲劳分档位", f"正常{b['正常']} / 预警{b['预警']} / 过载{b['过载']} / 严重过载{b['严重过载']}", "FS-01公式+阈值45/85/130", f"过载+严重={b['过载'] + b['严重过载']}（占{pct(b['过载'] + b['严重过载'], stats['valid']).split('=')[1]}）"),
    ("合并频控硬超限", f"{stats['over_T']}客户 T>36", "FC-02大促期合并上限", "含正常/预警档硬超限→降频-Push减半"),
    ("治理动作", f"维持{a.get('维持', 0)} / 降频-Push减半{a.get('降频-Push减半', 0)} / 降频50%{a.get('降频50%', 0)} / 静默{a.get('静默7天+严控', 0)} / 豁免{a.get('豁免-白名单', 0)}", "FC-06动作表+FC-07白名单", "过载+严重100%进入清单（G-02）"),
    ("豁免白名单", f"{stats['exempt']}客户（占有效客户{stats['exempt_rate']}%）", "过载档+金卡/铂金+近30天购买+点击≥4+无负反馈", f"≤8%上限（G-03）"),
    ("负反馈", f"退订{stats['unsub']} / Push屏蔽{stats['block']} / 投诉{stats['complaint']}", "FS-01负反馈加分50/30/80", "退订客户绝大部分落入过载/严重过载档"),
    ("窗口营销触达总量", f"{stats['T_sum']:,}次", f"SMS {stats['touch_tot']['sms']:,} / Push {stats['touch_tot']['push']:,} / 企微 {stats['touch_tot']['wc']:,} / 邮件 {stats['touch_tot']['edm']:,}", f"另有交易类触达{stats['touch_tot']['trans']:,}次不计频控"),
    ("治理削减", f"{stats['cut_n']:,}次（削减率{stats['cut_rate']}%）", f"降频A削减{stats['cut_A']:,}+静默削减{stats['cut_S']:,}+Push减半削减{stats['cut_B']:,}", "≥15%目标（G-04）"),
    ("节约成本", f"${stats['save']:,.2f}", f"降频A ${stats['save_A']:,.2f}+静默 ${stats['save_S']:,.2f}+Push减半 ${stats['save_B']:,.2f}", "按附件04单触成本"),
    ("数据异常", f"退订后仍触达{stats['post_unsub']}客户", "G-05列入数据异常清单", "通道退订同步延迟，已转技术修复"),
]:
    ws.append(list(r))
autowidth(ws, [18, 62, 48, 44]); wrap_all(ws)

ws2 = wb.create_sheet("客户频控判定明细")
write_title(ws2, f"客户频控判定明细（{stats['valid']}有效客户；合并触达量/疲劳分/档位/动作为派生字段）", 20)
ws2.append(["客户ID", "生命周期阶段", "会员等级", "最近购买距今天数", "近90天GMV(USD)",
            "SMS", "Push", "企微", "邮件", "合并触达量T", "周均触达", "点击", "窗口购买",
            "退订", "屏蔽", "投诉", "疲劳分FS", "档位", "治理动作", "豁免"])
style_header(ws2, 2, 20)
for c in valid:
    ws2.append([c["cid"], c["seg"], c["tier"], c["last"], c["gmv"],
                c["sms"], c["push"], c["wc"], c["edm"], c["T"], c["wk"], c["clk"], c["buy"],
                c["unsub"], c["block"], c["complaint"], c["fs"], c["band"], c["action"],
                "豁免" if c["exempt"] else ""])
autowidth(ws2, [10, 12, 10, 15, 13, 7, 7, 7, 7, 11, 9, 7, 9, 10, 7, 7, 10, 10, 14, 8])
wrap_all(ws2)

ws3 = wb.create_sheet("档位×阶段汇总")
write_title(ws3, "疲劳分档位×生命周期阶段 交叉汇总", 10)
ws3.append(["档位", "阶段", "客户数", "SMS合计", "Push合计", "企微合计", "邮件合计", "合并触达T", "平均FS", "备注"])
style_header(ws3, 2, 10)
for bnd in ("正常", "预警", "过载", "严重过载"):
    for s, *_ in SEG:
        sub = [c for c in valid if c["band"] == bnd and c["seg"] == s]
        if not sub: continue
        ws3.append([bnd, s, len(sub), sum(c["sms"] for c in sub), sum(c["push"] for c in sub),
                    sum(c["wc"] for c in sub), sum(c["edm"] for c in sub), sum(c["T"] for c in sub),
                    round(sum(c["fs"] for c in sub) / len(sub), 1), ""])
    ws3.append([bnd, "小计", stats["band"][bnd], "", "", "", "", stats["band_T"][bnd], "",
                ""])
    for cc in ws3[ws3.max_row]: cc.font = openpyxl.styles.Font(bold=True)
ws3.append(["合计", "", stats["valid"], stats["touch_tot"]["sms"], stats["touch_tot"]["push"],
            stats["touch_tot"]["wc"], stats["touch_tot"]["edm"], stats["T_sum"], stats["fs_avg"], ""])
for cc in ws3[ws3.max_row]: cc.font = openpyxl.styles.Font(bold=True)
autowidth(ws3, [10, 12, 9, 10, 10, 10, 10, 12, 9, 20]); wrap_all(ws3)

ws4 = wb.create_sheet("降频与豁免清单")
write_title(ws4, "降频/静默/豁免清单（过载与严重过载全量列出；Push减半档列客户ID）", 12)
ws4.append(["清单", "客户ID", "阶段", "等级", "疲劳分", "SMS 现→新", "Push 现→新", "企微 现→新", "邮件 现→新", "削减次数", "节约成本USD", "备注"])
style_header(ws4, 2, 12)
order = {"静默7天+严控": 0, "降频50%": 1, "豁免-白名单": 2, "降频-Push减半": 3}
act_list = sorted([c for c in valid if c["action"] != "维持"],
                  key=lambda c: (order[c["action"]], -c["fs"]))
for c in act_list:
    if c["cap"]:
        nw = c["cap"]
        cells = [f"{c['sms']}→{nw['sms']}", f"{c['push']}→{nw['push']}",
                 f"{c['wc']}→{nw['wc']}", f"{c['edm']}→{nw['edm']}"]
    elif c["action"] == "降频-Push减半":
        np2 = (c["push"] + 1) // 2
        cells = [f"{c['sms']}→{c['sms']}", f"{c['push']}→{np2}",
                 f"{c['wc']}→{c['wc']}", f"{c['edm']}→{c['edm']}"]
    else:
        cells = [f"{c['sms']}→{c['sms']}", f"{c['push']}→{c['push']}",
                 f"{c['wc']}→{c['wc']}", f"{c['edm']}→{c['edm']}"]
    ws4.append([c["action"], c["cid"], c["seg"], c["tier"], c["fs"]] + cells +
               [c["cut_n"], c["save"], "白名单：金卡/铂金+近30天购买+点击≥4+无负反馈" if c["exempt"] else ""])
autowidth(ws4, [14, 10, 12, 10, 9, 11, 11, 11, 11, 10, 12, 44]); wrap_all(ws4)

ws5 = wb.create_sheet("数据异常与口径")
write_title(ws5, "数据异常清单与口径说明", 5)
ws5.append(["项目", "数量/口径", "说明", "", ""]); style_header(ws5, 2, 5)
ws5.append(["剔除-内部测试账号", N_TEST, "TEST-001~008压测通道回流数据，全部统计剔除", "", ""])
ws5.append(["数据异常-退订后仍触达", stats["post_unsub"], "通道退订同步延迟导致，负反馈分照计，清单列客户ID如下", "", ""])
for c in valid:
    if c["post_unsub"] > 0:
        ws5.append(["", c["cid"], f"退订渠道={c['unsub']}；退订后仍触达{c['post_unsub']}次；档位={c['band']}；动作={c['action']}", "", ""])
ws5.append([])
for a2, b2 in [
    ("合并触达量T", "SMS+Push+企微+邮件营销触达合计；交易类触达不计入（FC-03）"),
    ("疲劳分FS", "6×SMS+4×企微+1.5×Push+1×邮件−min(40,2×点击+4×购买)+50×退订+30×屏蔽+80×投诉（FS-01）"),
    ("档位阈值", "正常<45 / 预警45-84.9 / 过载85-129.9 / 严重过载≥130"),
    ("合并频控硬超限", f"T>{T_CAP_PROMO}（大促期口径）；治理后常规期口径T≤{T_CAP_NORMAL}"),
    ("豁免白名单", "仅过载档：金卡/铂金+最近购买≤30天+窗口点击≥4+无退订/屏蔽/投诉；严重过载不可豁免；占比≤8%"),
    ("削减测算", "削减=Σmax(0,实际−治理后4周上限)；降频A上限SMS4/企微6/Push12/邮件6；静默上限SMS0/企微3/Push6/邮件3；Push减半档上限=ceil(Push/2)"),
    ("节约成本", "Σ削减次数×单触成本（SMS0.045/Push0.002/企微0.003/邮件0.008 USD）"),
    ("观测窗口", f"{WINDOW}（28天={WEEKS}周）；治理基准日{BASE_DATE}"),
]:
    ws5.append([a2, b2, "", "", ""])
autowidth(ws5, [24, 80, 60, 6, 6]); wrap_all(ws5)
wb.save(os.path.join(DEL, "全渠道触达频次治理清单.xlsx"))
print("deliverable done")

json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1, default=str)
