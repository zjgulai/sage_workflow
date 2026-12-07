#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037461356498729 消费者与数据合规工作流 > 核验用户授权状态
场景：棉朵BloomBaby 2025-11-10 新版授权弹窗与隐私中心（consent v2）全量上线后，
  对 6 授权场景 × 3 端（App/微信小程序/H5商城）按每格8户=144条样本做授权状态抽检，
  比对 CMP 后台授权记录 vs 前端隐私中心展示状态（抽检基准日 2025-11-24）；
  并对 24 条撤回链路测试核验撤回端到端生效（SLA=24h 内同步且触点停止触达）。
与参考题(7705057576291553067 双11营销触达授权核验)/姊妹题差异：
  核验对象=授权弹窗改版后的前端↔后台一致性+撤回链路，而非营销触达名单放行；
  特有缺陷类=幻影授权/撤回未同步/v1迁移丢失/授权未展示/监护人同意缺失（AUTH-CHK-03~06）。
判定口径（附件04 AUTH-CHK-01~10 权威）：
  一致=后台已授权↔前端已授权(一致-有效) 或 后台未授权/已撤回↔前端未授权(一致-无授权)；
  缺陷优先级：监护人同意缺失>迁移丢失>幻影授权>撤回未同步>授权未展示；
  迁移丢失三条件：授权时间<2025-11-10 且 版本=v1 且 未迁移；
  撤回判定：触达>0→失效-仍触达(最高风险)；无同步记录→失效-未同步；同步>24h→失效-超时。
目标数字（stats.json 自洽）：144=128一致+16缺陷(撤未4/迁移4/幻影4/未展2/监护2)；
  撤回24=生效19+失效5(超时2/未同步1/仍触达2)。
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)
_BASE = os.path.dirname(os.path.dirname(_PKG))
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

V2_DATE = "2025-11-10"      # consent v2 全量上线日（AUTH-CHK-05 迁移分界）
AUDIT_DATE = "2025-11-24"   # 抽检基准日
SLA_H = 24

SCENARIOS = ["营销推送", "个性化推荐", "广告归因共享", "分析埋点", "精准定位", "儿童信息收集"]
EPS = ["App", "微信小程序", "H5商城"]

# 缺陷注入表：{(场景idx, 端idx): [缺陷类型,...]}，合计16
DEFECTS = {
    (0, 0): ["撤回未同步"], (0, 1): ["撤回未同步"], (0, 2): ["幻影授权"],
    (1, 0): ["幻影授权"], (1, 1): ["授权未展示"],
    (2, 0): ["迁移丢失"], (2, 2): ["迁移丢失"], (2, 1): ["撤回未同步"],
    (3, 0): ["迁移丢失"], (3, 1): ["迁移丢失"], (3, 2): ["幻影授权"],
    (4, 0): ["授权未展示"], (4, 2): ["撤回未同步"],
    (5, 0): ["监护人同意缺失", "幻影授权"], (5, 1): ["监护人同意缺失"],
}

RISK = {"监护人同意缺失": "高", "幻影授权": "高", "撤回未同步": "高",
        "迁移丢失": "中", "授权未展示": "低"}

# ============================================================
# 生成 144 条抽检记录（后台/前端/判定）
# ============================================================
records = []          # dict per sample
uid_n = 20000
slot = 0              # 非缺陷槽位全局计数：i%16==15→已撤回(8), i%4==2且i<112→未授权(28), 其余→已授权(92)
for si, sc in enumerate(SCENARIOS):
    for ei, ep in enumerate(EPS):
        defects = list(DEFECTS.get((si, ei), []))
        n_def = len(defects)
        slots = 8 - n_def
        # 本格非缺陷后台状态序列
        cell_states = []
        for _ in range(slots):
            if slot % 16 == 15:
                cell_states.append("已撤回")
            elif slot % 4 == 2 and slot < 112:
                cell_states.append("未授权")
            else:
                cell_states.append("已授权")
            slot += 1
        # 组装本格8条：先缺陷后正常
        cell = []
        for d in defects:
            uid_n += 1
            uid = f"U{uid_n}"
            if d == "撤回未同步":
                cell.append(dict(uid=uid, sc=sc, ep=ep, backend="已撤回", fe="已授权",
                                 ver="v2", mig="—", ctime="2025-11-12", wtime="2025-11-18",
                                 event="撤回", guard="—"))
            elif d == "迁移丢失":
                cell.append(dict(uid=uid, sc=sc, ep=ep, backend="未授权", fe="已授权",
                                 ver="v1", mig="未迁移", ctime="2025-08-12", wtime="",
                                 event="历史授权未迁移", guard="—"))
            elif d == "幻影授权":
                cell.append(dict(uid=uid, sc=sc, ep=ep, backend="未授权", fe="已授权",
                                 ver="v2", mig="—", ctime="", wtime="",
                                 event="无记录", guard="—"))
            elif d == "授权未展示":
                cell.append(dict(uid=uid, sc=sc, ep=ep, backend="已授权", fe="未授权",
                                 ver="v2", mig="—", ctime="2025-11-13", wtime="",
                                 event="授权", guard="Y" if sc == "儿童信息收集" else "—"))
            elif d == "监护人同意缺失":
                cell.append(dict(uid=uid, sc=sc, ep=ep, backend="已授权", fe="已授权",
                                 ver="v2", mig="—", ctime="2025-11-15", wtime="",
                                 event="授权", guard="N"))
            cell[-1]["defect_inject"] = d
        for st in cell_states:
            uid_n += 1
            uid = f"U{uid_n}"
            base = dict(uid=uid, sc=sc, ep=ep, backend=st, defect_inject=None)
            if st == "已授权":
                # 约1/5为 v1 已迁移老授权，其余 v2
                if slot % 5 == 0:
                    base.update(ver="v1", mig="已迁移", ctime="2025-09-26", event="授权")
                else:
                    base.update(ver="v2", mig="—", ctime="2025-11-11", event="授权")
                base.update(fe="已授权", wtime="",
                            guard="Y" if sc == "儿童信息收集" else "—")
            elif st == "已撤回":
                base.update(ver="v2", mig="—", ctime="2025-11-12", wtime="2025-11-19",
                            event="撤回", fe="未授权", guard="—")
            else:  # 未授权
                base.update(ver="v2", mig="—", ctime="", wtime="",
                            event="拒绝", fe="未授权", guard="—")
            cell.append(base)
        records.extend(cell)

# ============================================================
# 判定引擎（AUTH-CHK-02~06，优先级互斥）
# ============================================================
def judge(r):
    if r["sc"] == "儿童信息收集" and r["backend"] == "已授权" and r["guard"] != "Y":
        return "不一致", "监护人同意缺失"
    if r["fe"] == "已授权" and r["backend"] == "未授权":
        if r["ver"] == "v1" and r["ctime"] < V2_DATE and r["mig"] == "未迁移":
            return "不一致", "迁移丢失"
        return "不一致", "幻影授权"
    if r["fe"] == "已授权" and r["backend"] == "已撤回":
        return "不一致", "撤回未同步"
    if r["fe"] == "未授权" and r["backend"] == "已授权":
        return "不一致", "授权未展示"
    if r["backend"] == "已授权" and r["fe"] == "已授权":
        return "一致", "一致-有效授权"
    return "一致", "一致-无授权"

for i, r in enumerate(records, 1):
    r["sid"] = f"CMP-{i:03d}"
    r["shot"] = f"SHOT-{AUDIT_DATE.replace('-', '')}-{i:03d}"
    r["verdict"], r["cls"] = judge(r)
    r["risk"] = RISK.get(r["cls"], "—" if r["verdict"] == "一致" else "中")
    r["rule"] = ("AUTH-CHK-06" if r["cls"] == "监护人同意缺失" else
                 "AUTH-CHK-05" if r["cls"] == "迁移丢失" else
                 "AUTH-CHK-03" if r["cls"] == "幻影授权" else
                 "AUTH-CHK-04" if r["cls"] == "撤回未同步" else
                 "AUTH-CHK-04" if r["cls"] == "授权未展示" else "AUTH-CHK-02")
    r["basis"] = f"后台={r['backend']}/前端={r['fe']}"
    if r["cls"] == "迁移丢失":
        r["basis"] += f"；v1授权{r['ctime']}未迁移"
    elif r["cls"] == "监护人同意缺失":
        r["basis"] += f"；监护人同意标记={r['guard']}"

# ============================================================
# 统计
# ============================================================
consistent = [r for r in records if r["verdict"] == "一致"]
defects = [r for r in records if r["verdict"] == "不一致"]
cls_cnt = {}
for r in defects:
    cls_cnt[r["cls"]] = cls_cnt.get(r["cls"], 0) + 1
be_cnt = {}
for r in records:
    be_cnt[r["backend"]] = be_cnt.get(r["backend"], 0) + 1
sc_stats = {sc: [0, 0] for sc in SCENARIOS}   # [一致, 总数]
ep_stats = {ep: [0, 0] for ep in EPS}
for r in records:
    sc_stats[r["sc"]][1] += 1; ep_stats[r["ep"]][1] += 1
    if r["verdict"] == "一致":
        sc_stats[r["sc"]][0] += 1; ep_stats[r["ep"]][0] += 1
eff = sum(1 for r in consistent if r["cls"] == "一致-有效授权")
none_ok = len(consistent) - eff

# ============================================================
# 撤回链路测试 24 条
# ============================================================
wd_tests = []
for i in range(24):
    t = dict(tid=f"WD-{i+1:02d}", uid=f"W{31001+i}", sc=SCENARIOS[i % 6], ep=EPS[i % 3],
             req=f"2025-11-{10+i%12:02d} 10:{i%60:02d}")
    if i in (4, 20):                       # 撤回后仍触达 ×2（同步≤24h但触点执行层未拦截）
        t.update(sync_h=10 if i == 4 else 8, contacts=1 + (i == 20), touch="App推送" if i == 4 else "短信",
                 sync="2025-11-{} 16:00".format(10 + i % 12))
    elif i in (6, 18):                     # 同步超时 ×2（30h / 52h）
        t.update(sync_h=30 if i == 6 else 52, contacts=0, touch="—",
                 sync="2025-11-{} 22:00".format(11 + i % 12))
    elif i == 12:                          # 无同步记录 ×1
        t.update(sync_h=None, contacts=0, touch="—", sync="")
    else:
        t.update(sync_h=2 + (i * 7) % 18, contacts=0, touch="—",
                 sync="2025-11-{} 14:00".format(10 + i % 12))
    if t["contacts"] > 0:
        t["verdict"], t["risk"] = "失效-撤回后仍触达", "高"
    elif t["sync_h"] is None:
        t["verdict"], t["risk"] = "失效-未同步", "高"
    elif t["sync_h"] > SLA_H:
        t["verdict"], t["risk"] = "失效-同步超时", "中"
    else:
        t["verdict"], t["risk"] = "生效", "—"
    wd_tests.append(t)

wd_eff = sum(1 for t in wd_tests if t["verdict"] == "生效")
wd_fail = len(wd_tests) - wd_eff
wd_sub = {}
for t in wd_tests:
    if t["verdict"] != "生效":
        wd_sub[t["verdict"]] = wd_sub.get(t["verdict"], 0) + 1

assert len(records) == 144 and len(consistent) == 128 and len(defects) == 16
assert cls_cnt == {"撤回未同步": 4, "迁移丢失": 4, "幻影授权": 4,
                   "授权未展示": 2, "监护人同意缺失": 2}, cls_cnt
assert eff == 92 and none_ok == 36
assert be_cnt == {"已授权": 96, "未授权": 36, "已撤回": 12}, be_cnt
assert wd_eff == 19 and wd_fail == 5
assert wd_sub == {"失效-撤回后仍触达": 2, "失效-同步超时": 2, "失效-未同步": 1}, wd_sub

# ============================================================
# stats.json
# ============================================================
stats = {
 "audit_date": AUDIT_DATE, "v2_date": V2_DATE, "sla_h": SLA_H,
 "samples": 144, "consistent": len(consistent), "consistent_pct": f"{len(consistent)/144*100:.1f}%",
 "consistent_valid": eff, "consistent_none": none_ok,
 "defects": len(defects), "defect_pct": f"{len(defects)/144*100:.1f}%",
 "defect_by_class": cls_cnt,
 "backend_dist": be_cnt,
 "scenario": {sc: {"ok": v[0], "n": v[1], "pct": f"{v[0]/v[1]*100:.1f}%"} for sc, v in sc_stats.items()},
 "endpoint": {ep: {"ok": v[0], "n": v[1], "pct": f"{v[0]/v[1]*100:.1f}%"} for ep, v in ep_stats.items()},
 "withdrawal": {"tests": 24, "effective": wd_eff, "effective_pct": f"{wd_eff/24*100:.1f}%",
                "failed": wd_fail, "fail_by_type": wd_sub},
}
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ============================================================
# 附件01 授权状态抽检样本清单
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "抽检样本清单"
write_title(ws, "棉朵BloomBaby · 授权状态抽检样本清单（consent v2 改版后抽检，基准日 2025-11-24；144条=6场景×3端×8户）", 7)
ws.append([])
hdr = ["样本ID", "用户ID", "端", "授权场景", "场景说明", "抽检时间", "抽检状态"]
ws.append(hdr); style_header(ws, 3, len(hdr))
SC_DESC = {"营销推送": "App Push/短信/站内信营销触达授权",
           "个性化推荐": "基于行为画像的商品/内容推荐授权",
           "广告归因共享": "向第三方广告SDK共享归因数据授权",
           "分析埋点": "统计分析类埋点/Cookie追踪授权",
           "精准定位": "附近门店/区域化服务的精确定位授权",
           "儿童信息收集": "不满14周岁未成年人信息收集（须监护人单独同意）"}
for r in records:
    ws.append([r["sid"], r["uid"], r["ep"], r["sc"], SC_DESC[r["sc"]],
               f"{AUDIT_DATE} 10:00", "待核验"])
ws.append([])
ws.append(["合计", "—", "—", "—", "6场景×3端×8户", "—", 144])
autowidth(ws, [10, 10, 12, 14, 46, 16, 10]); wrap_all(ws)
ws2 = wb.create_sheet("抽检矩阵")
ws2.append(["授权场景", "App", "微信小程序", "H5商城", "小计"]); style_header(ws2, 1, 5)
for sc in SCENARIOS:
    ws2.append([sc, 8, 8, 8, 24])
ws2.append(["合计", 48, 48, 48, 144])
autowidth(ws2, [16, 10, 12, 10, 8]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件01_授权状态抽检样本清单.xlsx"))

# ============================================================
# 附件02 CMP授权后台记录导出
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "CMP后台记录"
write_title(ws, "棉朵BloomBaby · CMP授权后台记录导出（consent v2 后台 2025-11-24 快照；键=用户ID+授权场景）", 11)
ws.append([])
hdr = ["样本ID", "用户ID", "授权场景", "后台授权状态", "最近授权事件", "授权时间",
       "撤回时间", "弹窗版本", "v1迁移标记", "监护人同意标记", "事件ID"]
ws.append(hdr); style_header(ws, 3, len(hdr))
for i, r in enumerate(records, 1):
    ws.append([r["sid"], r["uid"], r["sc"], r["backend"], r["event"],
               r["ctime"] or "—", r["wtime"] or "—", r["ver"], r["mig"], r["guard"],
               f"EVT-{70000+i}"])
ws.append([])
ws.append(["口径说明", "后台授权状态∈{已授权,未授权,已撤回}；v1迁移标记仅对授权时间<2025-11-10（v2上线日）的v1记录有意义；监护人同意标记仅儿童信息收集场景必填（Y=已留痕监护人单独同意）。"])
autowidth(ws, [10, 10, 14, 12, 14, 12, 12, 9, 11, 14, 12]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件02_CMP授权后台记录导出.xlsx"))

# ============================================================
# 附件03 前端隐私中心状态抽检
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "前端抽检记录"
write_title(ws, "棉朵BloomBaby · 前端隐私中心授权状态抽检（2025-11-24 实测截图留档；键=用户ID+端+授权场景）", 7)
ws.append([])
hdr = ["样本ID", "用户ID", "端", "授权场景", "前端展示状态", "抽检时间", "截图编号"]
ws.append(hdr); style_header(ws, 3, len(hdr))
for r in records:
    ws.append([r["sid"], r["uid"], r["ep"], r["sc"], r["fe"],
               f"{AUDIT_DATE} 10:00", r["shot"]])
ws.append([])
ws.append(["口径说明", "前端展示状态=隐私中心对应场景开关实测显示∈{已授权,未授权}；与CMP后台记录逐条比对判定一致性（AUTH-CHK-02）。"])
autowidth(ws, [10, 10, 12, 14, 12, 16, 22]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件03_前端隐私中心状态抽检.xlsx"))

# ============================================================
# 附件04 授权状态核验规则
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "核验规则"
write_title(ws, "棉朵BloomBaby · 授权状态核验规则（AUTH-CHK-01~10，consent v2 改版抽检专用，2025-11版）", 2)
ws.append([])
ws.append(["规则编号", "规则内容"]); style_header(ws, 3, 2)
for r in [
 ["AUTH-CHK-01", "核验全集：以附件01抽检样本144条（6授权场景×3端×8户）为唯一全集逐条判定，覆盖率须=100%；分母=144（或每格8户）。"],
 ["AUTH-CHK-02", "一致性口径：后台授权状态=已授权且前端展示=已授权→「一致-有效授权」；后台=未授权或已撤回且前端=未授权→「一致-无授权」；其余组合→「不一致/缺陷」，并按AUTH-CHK-03~06归类、互斥不重复计数。"],
 ["AUTH-CHK-03", "幻影授权：前端展示=已授权但后台无任何有效授权记录（未授权，含无记录/拒绝）→判「幻影授权」，风险高，禁止据此触达；与迁移丢失的边界=不满足迁移丢失三条件的均归此类。"],
 ["AUTH-CHK-04", "状态不同步：后台=已撤回但前端=已授权→「撤回未同步」，风险高（撤回权未保障）；后台=已授权但前端=未授权→「授权未展示」，风险低（功能可用性受损、无越权触达）。"],
 ["AUTH-CHK-05", "迁移丢失（三条件齐备才判定）：授权时间<2025-11-10（v2上线日）且弹窗版本=v1且v1迁移标记=未迁移→判「迁移丢失」，风险中；v1已迁移记录按正常授权处理。"],
 ["AUTH-CHK-06", "未成年人特别保护：儿童信息收集场景后台=已授权但监护人同意标记≠Y→判「监护人同意缺失」，授权无效，风险高（PIPL第31条，不满14周岁须监护人单独同意）；非儿童场景不适用本条。缺陷归类优先级最高。"],
 ["AUTH-CHK-07", "撤回链路判定：撤回请求后24h内完成状态同步且撤回后各触点触达次数=0→「生效」；撤回后触达≥1→「失效-撤回后仍触达」（最高风险）；观测窗72h无同步完成记录→「失效-未同步」；同步完成但耗时>24h→「失效-同步超时」。"],
 ["AUTH-CHK-08", "分组统计：按授权场景与按端分别统计一致率，百分比须标分母（场景分母=24、端分母=48、总分母=144）。"],
 ["AUTH-CHK-09", "风险分级与整改：高=幻影授权/撤回未同步/监护人同意缺失/撤回后仍触达；中=迁移丢失/同步超时；低=授权未展示；按风险分级输出整改建议。"],
 ["AUTH-CHK-10", "留痕：每条判定须含后台状态/前端状态/缺陷分类/判定依据/规则引用，可由附件01–05独立复算，不得虚构授权状态。"],
]:
    ws.append(r)
autowidth(ws, [14, 120]); wrap_all(ws)
ws2 = wb.create_sheet("参数表")
ws2.append(["参数", "取值", "依据/说明"]); style_header(ws2, 1, 3)
for r in [
 ["consent v2 上线日", "2025-11-10", "新版授权弹窗与隐私中心全量上线；v1迁移分界日（AUTH-CHK-05）"],
 ["抽检基准日", "2025-11-24", "附件01样本与附件03前端抽检时间"],
 ["抽检矩阵", "6场景×3端×8户=144条", "附件01抽检矩阵"],
 ["撤回SLA", "24h", "AUTH-CHK-07 同步完成时限"],
 ["撤回观测窗", "72h", "超时无同步记录判失效-未同步"],
 ["未成年人红线", "不满14周岁须监护人单独同意", "PIPL第31条；儿童信息收集场景监护人同意标记=Y 为必要条件"],
 ["判定优先级", "监护人同意缺失>迁移丢失>幻影授权>撤回未同步>授权未展示", "缺陷归类互斥顺序（AUTH-CHK-02）"],
]:
    ws2.append(r)
autowidth(ws2, [22, 40, 70]); wrap_all(ws2)
wb.save(os.path.join(ATT, "附件04_授权状态核验规则.xlsx"))

# ============================================================
# 附件05 撤回链路测试记录
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "撤回链路测试"
write_title(ws, "棉朵BloomBaby · 撤回链路测试记录（24条，观测窗72h，SLA=同步≤24h且撤回后触达=0；2025-11-10~11-22）", 9)
ws.append([])
hdr = ["测试ID", "用户ID", "端", "授权场景", "撤回请求时间", "后台同步完成时间",
       "同步耗时(h)", "撤回后触达次数", "触点渠道"]
ws.append(hdr); style_header(ws, 3, len(hdr))
for t in wd_tests:
    ws.append([t["tid"], t["uid"], t["ep"], t["sc"], t["req"], t["sync"] or "—",
               t["sync_h"] if t["sync_h"] is not None else "—", t["contacts"], t["touch"]])
ws.append([])
ws.append(["口径说明", "撤回后触达=撤回请求时间之后各触点（App推送/短信/推荐调用）实际发生次数；判定按AUTH-CHK-07：触达≥1=失效-仍触达(最高风险)，无同步记录=失效-未同步，同步>24h=失效-超时，其余=生效。"])
autowidth(ws, [9, 10, 12, 14, 17, 17, 11, 13, 10]); wrap_all(ws)
wb.save(os.path.join(ATT, "附件05_撤回链路测试记录.xlsx"))

# ============================================================
# deliverable 授权弹窗改版后授权状态抽检核验报告
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "核验明细"
write_title(ws, "棉朵BloomBaby · 授权弹窗改版后授权状态抽检核验报告（抽检基准日2025-11-24；规则依据AUTH-CHK-01~10；分母=144）", 10)
ws.append(["v2上线日", V2_DATE, "撤回SLA", "24h", "观测窗", "72h", "抽检矩阵", "6场景×3端×8户", "", ""])
ws.append([])
hdr = ["样本ID", "用户ID", "端", "授权场景", "后台授权状态", "前端展示状态",
       "判定", "缺陷分类", "风险", "判定依据/规则引用"]
ws.append(hdr); style_header(ws, 4, len(hdr))
for r in records:
    ws.append([r["sid"], r["uid"], r["ep"], r["sc"], r["backend"], r["fe"],
               r["verdict"], r["cls"], r["risk"], f"{r['basis']}；{r['rule']}"])
ws.append([])
ws.append(["合计", "—", "—", "—", "已授权96/未授权36/已撤回12", "已授权108/未授权36",
           f"一致{len(consistent)}/不一致{len(defects)}",
           "撤未4/迁移4/幻影4/未展2/监护2", "高10/中4/低2+撤回链路另计", "—"])
autowidth(ws, [10, 10, 12, 14, 12, 12, 8, 14, 6, 44]); wrap_all(ws)

ws2 = wb.create_sheet("分组统计")
ws2.append(["维度", "分组", "一致条数", "总条数", "一致率"]); style_header(ws2, 1, 5)
for sc in SCENARIOS:
    ok, n = sc_stats[sc]
    ws2.append(["按场景", sc, ok, n, f"{ok}/{n}={ok/n*100:.1f}%"])
for ep in EPS:
    ok, n = ep_stats[ep]
    ws2.append(["按端", ep, ok, n, f"{ok}/{n}={ok/n*100:.1f}%"])
ws2.append(["总体", "全部样本", len(consistent), 144, pct(len(consistent), 144)])
ws2.append([])
ws2.append(["缺陷分类", "条数", "占比(分母144)", "风险", "整改优先级"])
style_header(ws2, ws2.max_row, 5)
for cls, cnt in [("撤回未同步", 4), ("迁移丢失", 4), ("幻影授权", 4),
                 ("授权未展示", 2), ("监护人同意缺失", 2)]:
    ws2.append([cls, cnt, f"{cnt}/144={cnt/144*100:.1f}%", RISK[cls], "P0" if RISK[cls] == "高" else ("P1" if RISK[cls] == "中" else "P2")])
ws2.append([])
ws2.append(["后台状态分布", "条数", "占比(分母144)", "", ""])
for k in ["已授权", "未授权", "已撤回"]:
    ws2.append([k, be_cnt[k], f"{be_cnt[k]}/144={be_cnt[k]/144*100:.1f}%", "", ""])
autowidth(ws2, [16, 14, 12, 10, 18]); wrap_all(ws2)

ws3 = wb.create_sheet("撤回链路核验")
ws3.append(["测试ID", "用户ID", "端", "授权场景", "撤回请求时间", "同步完成时间",
            "同步耗时(h)", "撤回后触达次数", "触点渠道", "判定", "风险", "规则引用"])
style_header(ws3, 1, 12)
for t in wd_tests:
    ws3.append([t["tid"], t["uid"], t["ep"], t["sc"], t["req"], t["sync"] or "—",
                t["sync_h"] if t["sync_h"] is not None else "—", t["contacts"], t["touch"],
                t["verdict"], t["risk"], "AUTH-CHK-07"])
ws3.append([])
ws3.append(["汇总", "—", "—", "—", "—", "—", "—", "—", "—",
            f"生效{wd_eff}/24={wd_eff/24*100:.1f}%；失效{wd_fail}/24={wd_fail/24*100:.1f}%（超时2/未同步1/仍触达2）", "—", "—"])
autowidth(ws3, [9, 10, 12, 14, 17, 17, 11, 13, 10, 16, 6, 12]); wrap_all(ws3)

ws4 = wb.create_sheet("缺陷与整改清单")
ws4.append(["编号", "缺陷类型", "条数", "风险", "涉及样本/测试", "整改建议", "规则引用"])
style_header(ws4, 1, 7)
groups = [
 ("D-01", "撤回未同步", 4, "高", lambda r: r["cls"] == "撤回未同步",
  "排查CMP→前端状态下发链路，撤回事件须实时下发并回执确认；修复前对相关用户暂停触达", "AUTH-CHK-04"),
 ("D-02", "迁移丢失", 4, "中", lambda r: r["cls"] == "迁移丢失",
  "对v1授权时间<2025-11-10且未迁移记录执行补迁移并回归；补迁完成前按无授权口径处理", "AUTH-CHK-05"),
 ("D-03", "幻影授权", 4, "高", lambda r: r["cls"] == "幻影授权",
  "核查前端本地缓存/旧版SDK未清理问题；无后台凭据的展示授权一律按未授权处理并阻断触达", "AUTH-CHK-03"),
 ("D-04", "授权未展示", 2, "低", lambda r: r["cls"] == "授权未展示",
  "修复前端展示层状态读取，已授权用户展示正确开关状态", "AUTH-CHK-04"),
 ("D-05", "监护人同意缺失", 2, "高", lambda r: r["cls"] == "监护人同意缺失",
  "儿童信息收集场景补齐监护人单独同意留痕，否则关停该场景处理并复核存量授权", "AUTH-CHK-06"),
 ("D-06", "撤回后仍触达", 2, "高", None,
  "排查CMP→推送/短信触点执行层拦截，撤回生效后触点须实时抑制；对WD-05/WD-21做根因分析", "AUTH-CHK-07"),
 ("D-07", "同步超时>24h", 2, "中", None,
  "扩容同步链路/排查排队积压，确保撤回SLA≤24h", "AUTH-CHK-07"),
 ("D-08", "无同步记录", 1, "高", None,
  "核查WD-13同步任务丢失原因，补同步并加监控告警", "AUTH-CHK-07"),
]
for gid, cls, cnt, risk, f, sug, rule in groups:
    if f is not None:
        objs = "、".join(r["sid"] for r in records if f(r))
    else:
        objs = {"撤回后仍触达": "WD-05、WD-21", "同步超时>24h": "WD-07、WD-19",
                "无同步记录": "WD-13"}[cls]
    ws4.append([gid, cls, cnt, risk, objs, sug, rule])
ws4.append([])
ws4.append(["口径说明", "缺陷归类互斥、按优先级判一次：监护人同意缺失>迁移丢失>幻影授权>撤回未同步>授权未展示；撤回链路按触达>未同步>超时>生效；所有判定可由附件01–05复算。"])
autowidth(ws4, [8, 16, 8, 6, 30, 66, 14]); wrap_all(ws4)
wb.save(os.path.join(DEL, "授权弹窗改版后授权状态抽检核验报告.xlsx"))

print("done:", len(records), "records;", len(wd_tests), "wd tests")
