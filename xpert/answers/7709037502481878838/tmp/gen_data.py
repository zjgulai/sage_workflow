#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵BloomBaby 双12推荐多样性策略调参 任务数据生成器
任务：7709037502481878838 推荐搜索算法运营工作流 > 配置推荐策略参数（wave07 T6）
场景：双11复盘发现推荐结果类目/品牌集中、同款连屏，双12预热期（基准日2025-12-05）
      对3个推荐场景（首页猜你喜欢/搜索结果页/商品详情页关联推荐）的多样性策略参数
      做参数网格离线评估：类目打散间隔/品牌打散间隔/相似抑制阈值/相似抑制力度/
      MMR权衡系数，按 DIV-03 准入门槛 + DIV-04 综合评分 + DIV-05 择优，
      按 DIV-06 审批标记，按 DIV-07 灰度上线，输出《双12推荐多样性策略参数配置表》。
与参考题差异：参考题为5场景×11参数按指令直接取值+权重归一化（双11）；
      本题为3场景×5多样性参数的候选网格评估+门槛+评分+择优（双12），
      核心计算为门槛三条件判定与综合评分排序，不做权重归一化。
生成：
  attachments/附件01_多样性策略现行参数表.xlsx（3场景×5参数+指标基线）
  attachments/附件02_网格评估规则与约束.xlsx（DIV-01~08+参数字典+指标口径）
  attachments/附件03_双12业务目标与评估指令.xlsx（G-01~06+D-01~05）
  attachments/附件04_候选参数网格离线评估明细.xlsx（3场景×(BASE+C1~C6)=21行）
  attachments/附件05_双11推荐多样性复盘事实表.xlsx（集中度/同屏拥挤/流量结构）
  deliverables/双12推荐多样性策略参数配置表.xlsx（5个工作表）
  tmp/stats.json
判定口径（附件02权威）：
  DIV-01 参数范围：cat_gap∈[1,6]、brand_gap∈[1,8]、sim_thr∈[0.70,0.95]、
        sim_decay∈[0.05,0.30]、mmr_lambda∈[0.50,0.90]
  DIV-03 准入门槛（候选 vs 现行BASE）：ILD提升≥0.02 且 pCTR降幅≤5% 且 pCVR降幅≤5%
  DIV-04 综合评分：score=40·ILD+25·类目覆盖率+20·(1−品牌HHI)+15·(pCVR/现行pCVR)，保留2位
  DIV-05 择优：通过门槛候选中score最高者当选；并列取ILD更高者
  DIV-06 审批：cat_gap/brand_gap/sim_thr/sim_decay相对变动>±30%须审批；
        mmr_lambda绝对变动>0.10须审批；变动=0标不变；其余常规调整
  DIV-07 上线：2025-12-08生效，灰度10%(12-08)→50%(12-09)→100%(12-10)；
        上线48h内pCTR或pCVR较现行降幅>8%回滚现行配置
本批结果：18候选中10通过/8淘汰；当选 首页C2(72.36)/搜索C6(74.51)/详情页C2(67.24)；
  需审批11项/常规4项；"score领先但门槛未过"标注候选5组：首页C3、搜索C3、
  详情页C3/C4/C6（详情页前三名全被门槛拦下，当选者为通过门槛最高分）。
"""
import json, os, sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

# ============ 参数定义（5项多样性参数） ============
PARAMS = [
    ("cat_gap",     "类目打散间隔",     "个", "[1,6]",      "同类目商品在结果列表中的最小间隔位次；值越大打散越强"),
    ("brand_gap",   "品牌打散间隔",     "个", "[1,8]",      "同品牌商品在结果列表中的最小间隔位次；值越大打散越强"),
    ("sim_thr",     "相似抑制阈值",     "—", "[0.70,0.95]", "商品相似度超过该阈值即被抑制出列；阈值越低抑制越强"),
    ("sim_decay",   "相似抑制力度",     "—", "[0.05,0.30]", "对超阈值商品的排序得分惩罚系数；值越大抑制越强"),
    ("mmr_lambda",  "相关-多样性权衡",  "—", "[0.50,0.90]", "MMR重排中相关性权重；越低多样性权重越高"),
]
PNAME = {k: n for k, n, u, r, d in PARAMS}

# ============ 场景基线（现行参数+指标基线） ============
# params: cat_gap, brand_gap, sim_thr, sim_decay, mmr_lambda
# metrics: ILD, 类目覆盖率%, 品牌HHI, pCTR%, pCVR%
SCEN = {
    "首页猜你喜欢": dict(
        base=[1, 1, 0.95, 0.05, 0.90],
        metrics=dict(ILD=0.48, cov=54.2, HHI=0.28, pCTR=5.2, pCVR=6.8)),
    "搜索结果页": dict(
        base=[2, 2, 0.92, 0.08, 0.85],
        metrics=dict(ILD=0.52, cov=61.3, HHI=0.24, pCTR=4.6, pCVR=5.9)),
    "商品详情页关联推荐": dict(
        base=[1, 1, 0.97, 0.04, 0.92],
        metrics=dict(ILD=0.41, cov=48.6, HHI=0.31, pCTR=3.8, pCVR=7.4)),
}
PKEYS = ["cat_gap", "brand_gap", "sim_thr", "sim_decay", "mmr_lambda"]

# ============ 候选网格（每场景C1~C6，离线回放2025-11-15~11-30） ============
# (cid, params[5], ILD, cov%, HHI, pCTR%, pCVR%, 备注)
GRID = {
    "首页猜你喜欢": [
        ("C1", [2, 2, 0.90, 0.10, 0.85], 0.55, 60.1, 0.25, 5.10, 6.70, "轻度均匀打散"),
        ("C2", [3, 3, 0.85, 0.15, 0.78], 0.63, 66.4, 0.20, 5.00, 6.60, "中度均衡打散"),
        ("C3", [4, 4, 0.80, 0.20, 0.72], 0.68, 71.2, 0.17, 4.80, 6.40, "强打散"),
        ("C4", [2, 5, 0.88, 0.12, 0.82], 0.60, 63.0, 0.19, 5.05, 6.65, "品牌侧重打散"),
        ("C5", [2, 2, 0.75, 0.25, 0.84], 0.64, 61.2, 0.24, 4.90, 6.55, "相似抑制侧重"),
        ("C6", [2, 2, 0.92, 0.08, 0.88], 0.49, 55.3, 0.27, 5.20, 6.80, "保守微调"),
    ],
    "搜索结果页": [
        ("C1", [3, 3, 0.88, 0.12, 0.80], 0.60, 66.2, 0.21, 4.50, 5.80, "轻度均匀打散"),
        ("C2", [3, 4, 0.85, 0.15, 0.78], 0.63, 69.3, 0.18, 4.40, 5.70, "中度均衡打散"),
        ("C3", [4, 5, 0.80, 0.20, 0.70], 0.67, 72.8, 0.15, 4.20, 5.50, "强打散"),
        ("C4", [2, 3, 0.90, 0.10, 0.84], 0.55, 63.1, 0.22, 4.55, 5.85, "保守微调"),
        ("C5", [3, 3, 0.78, 0.22, 0.76], 0.61, 65.4, 0.20, 4.35, 5.65, "相似抑制侧重"),
        ("C6", [4, 4, 0.84, 0.18, 0.74], 0.65, 70.5, 0.17, 4.38, 5.62, "中强均衡打散"),
    ],
    "商品详情页关联推荐": [
        ("C1", [2, 2, 0.92, 0.08, 0.86], 0.50, 55.2, 0.27, 3.70, 7.30, "轻度均匀打散"),
        ("C2", [2, 3, 0.88, 0.12, 0.84], 0.56, 59.4, 0.23, 3.65, 7.20, "中度均衡打散"),
        ("C3", [3, 3, 0.85, 0.15, 0.78], 0.61, 63.2, 0.20, 3.55, 7.10, "强打散"),
        ("C4", [3, 4, 0.86, 0.16, 0.80], 0.59, 62.5, 0.21, 3.58, 7.10, "品牌侧重打散"),
        ("C5", [2, 2, 0.90, 0.10, 0.88], 0.47, 52.8, 0.28, 3.75, 7.35, "保守微调"),
        ("C6", [4, 5, 0.82, 0.20, 0.72], 0.66, 68.3, 0.16, 3.40, 6.90, "最强打散"),
    ],
}

# ============ 评估计算 ============
def gate_check(scene, cand):
    """DIV-03 准入门槛：ILD提升≥0.02 ∩ pCTR降幅≤5% ∩ pCVR降幅≤5%"""
    m = SCEN[scene]["metrics"]
    ild_gain = cand[2] - m["ILD"]
    ctr_drop = (m["pCTR"] - cand[5]) / m["pCTR"] * 100
    cvr_drop = (m["pCVR"] - cand[6]) / m["pCVR"] * 100
    fails = []
    if ild_gain < 0.02:
        fails.append(f"ILD提升{ild_gain:.2f}<0.02")
    if ctr_drop > 5:
        fails.append(f"pCTR降幅{ctr_drop:.2f}%>5%")
    if cvr_drop > 5:
        fails.append(f"pCVR降幅{cvr_drop:.2f}%>5%")
    return dict(ild_gain=round(ild_gain, 2), ctr_drop=round(ctr_drop, 2),
                cvr_drop=round(cvr_drop, 2), passed=not fails, fails=fails)


def score(scene, cand):
    """DIV-04 综合评分：40·ILD+25·cov+20·(1−HHI)+15·pCVR/现行pCVR，保留2位"""
    m = SCEN[scene]["metrics"]
    s = 40 * cand[2] + 25 * cand[3] / 100 + 20 * (1 - cand[4]) + 15 * cand[6] / m["pCVR"]
    return round(s, 2)


def approval(param, old, new):
    """DIV-06 审批标记"""
    if new == old:
        return "不变"
    if param == "mmr_lambda":
        return "需审批" if abs(new - old) > 0.10 else "常规调整"
    pct = abs(new - old) / old * 100
    return "需审批" if pct > 30 else "常规调整"


def in_range(param, v):
    """DIV-01 范围校验"""
    rng = {"cat_gap": (1, 6), "brand_gap": (1, 8), "sim_thr": (0.70, 0.95),
           "sim_decay": (0.05, 0.30), "mmr_lambda": (0.50, 0.90)}
    lo, hi = rng[param]
    return lo <= v <= hi


eval_rows = []     # 全部候选评估行
winners = {}       # scene -> cand tuple
for scene in SCEN:
    cands = GRID[scene]
    scored = []
    for c in cands:
        g = gate_check(scene, c)
        sc = score(scene, c)
        eval_rows.append(dict(scene=scene, cid=c[0], params=c[1],
                              ILD=c[2], cov=c[3], HHI=c[4], pCTR=c[5], pCVR=c[6],
                              note=c[7], gate=g, score=sc))
        if g["passed"]:
            scored.append((sc, c[2], c))
    scored.sort(key=lambda x: (-x[0], -x[1]))
    winners[scene] = scored[0][2]

# 当选配置审批汇总
approval_rows = []
for scene in SCEN:
    base = dict(zip(PKEYS, SCEN[scene]["base"]))
    new = dict(zip(PKEYS, winners[scene][1]))
    for k in PKEYS:
        approval_rows.append(dict(scene=scene, param=k, old=base[k], new=new[k],
                                  mark=approval(k, base[k], new[k]),
                                  in_range=in_range(k, new[k])))

n_pass = sum(1 for r in eval_rows if r["gate"]["passed"])
n_fail = sum(1 for r in eval_rows if not r["gate"]["passed"])
n_need = sum(1 for r in approval_rows if r["mark"] == "需审批")
n_norm = sum(1 for r in approval_rows if r["mark"] == "常规调整")
n_same = sum(1 for r in approval_rows if r["mark"] == "不变")
# score领先但门槛未过
flagged = []
for scene in SCEN:
    wsc = score(scene, winners[scene])
    for r in eval_rows:
        if r["scene"] == scene and not r["gate"]["passed"] and r["score"] > wsc:
            flagged.append((scene, r["cid"], r["score"]))

for scene in SCEN:
    w = winners[scene]
    print(scene, "当选", w[0], w[1], "score", score(scene, w))
print("通过%d 淘汰%d 审批%d 常规%d 不变%d" % (n_pass, n_fail, n_need, n_norm, n_same))
print("score领先但门槛未过:", flagged)
assert n_pass == 10 and n_fail == 8
assert n_need == 11 and n_norm == 4 and n_same == 0
assert winners["首页猜你喜欢"][0] == "C2"
assert winners["搜索结果页"][0] == "C6"
assert winners["商品详情页关联推荐"][0] == "C2"
assert len(flagged) == 5
assert [f[1] for f in flagged] == ["C3", "C3", "C3", "C4", "C6"]
assert all(r["in_range"] for r in approval_rows)

# ============ xlsx 助手 ============
def sheet(wb, name, title, headers, rows, widths, notes=None, first=False):
    ws = wb.active if first else wb.create_sheet()
    ws.title = name
    ncol = len(headers)
    write_title(ws, title, ncol)
    r = 2
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color="555555")
            r += 1
    for j, h in enumerate(headers, 1):
        ws.cell(r, j, h)
    style_header(ws, r, ncol)
    r += 1
    for row in rows:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(4, 1)
    return ws

# ---------- 附件01 现行参数表 ----------
wb = openpyxl.Workbook()
rows = []
for s in SCEN:
    m = SCEN[s]["metrics"]
    rows.append([s] + SCEN[s]["base"] +
                [m["ILD"], m["cov"], m["HHI"], m["pCTR"], m["pCVR"]])
sheet(wb, "现行参数与指标基线",
      "棉朵BloomBaby · 附件01 多样性策略现行参数表（2025-12-05基线，双11期间生效版本v2.4）",
      ["场景", "cat_gap类目打散间隔", "brand_gap品牌打散间隔", "sim_thr相似抑制阈值",
       "sim_decay相似抑制力度", "mmr_lambda相关-多样性权衡",
       "ILD多样性得分", "类目覆盖率%", "品牌HHI", "pCTR%", "pCVR%"],
      rows, [20, 14, 14, 13, 13, 15, 11, 11, 9, 8, 8],
      notes=["口径说明：①3个推荐场景：首页猜你喜欢/搜索结果页/商品详情页关联推荐；②指标基线为离线回放2025-11-15~11-30双11流量所得；③参数定义与范围见附件02 DIV-01与参数字典；④相似抑制阈值越低抑制越强、mmr_lambda越低多样性权重越高。"],
      first=True)
sheet(wb, "参数字典",
      "棉朵BloomBaby · 多样性策略参数字典",
      ["参数名", "中文名", "单位", "取值范围(DIV-01)", "说明"],
      [[k, n, u, r, d] for k, n, u, r, d in PARAMS],
      [14, 16, 6, 16, 60],
      notes=["口径说明：cat_gap/brand_gap为位次间隔（整数）；sim_thr/sim_decay/mmr_lambda为系数。"])
wb.save(os.path.join(ATT, "附件01_多样性策略现行参数表.xlsx"))

# ---------- 附件02 规则 ----------
RULES = [
    ("DIV-01", "参数范围",
     "cat_gap∈[1,6]整数；brand_gap∈[1,8]整数；sim_thr∈[0.70,0.95]；sim_decay∈[0.05,0.30]；mmr_lambda∈[0.50,0.90]；越界配置不得下发",
     "逐项校验", "全部候选与当选配置"),
    ("DIV-02", "网格评估口径",
     "每场景候选集=现行BASE+C1~C6共7组；评估指标=ILD多样性得分/类目覆盖率%/品牌HHI/pCTR%/pCVR%；评估窗口=离线回放2025-11-15~11-30双11流量；pCTR/pCVR为回放预估值",
     "以附件04网格明细为准", "3场景"),
    ("DIV-03", "准入门槛",
     "候选相对现行BASE须同时满足：①ILD提升≥0.02（绝对值）；②pCTR降幅≤5%（(BASE−候选)/BASE）；③pCVR降幅≤5%；任一不满足即淘汰并标注原因",
     "逐候选三条件判定", "C1~C6（BASE不参与门槛判定）"),
    ("DIV-04", "综合评分公式",
     "score=40×ILD+25×类目覆盖率+20×(1−品牌HHI)+15×(pCVR/现行pCVR)；类目覆盖率按小数代入（如66.4%→0.664）；结果保留2位小数",
     "通过门槛候选按分排序；淘汰候选仍计算score用于标注", "全部候选"),
    ("DIV-05", "择优规则",
     "通过DIV-03门槛的候选中score最高者为推荐配置；score并列时取ILD更高者；若淘汰候选score高于当选者，须在报告中标注「score领先但门槛未过」",
     "逐场景执行", "3场景"),
    ("DIV-06", "审批规则",
     "cat_gap/brand_gap/sim_thr/sim_decay相对现行值变动幅度>±30%须标注「需审批」；mmr_lambda绝对变动>0.10须审批；变动=0标注「不变」；其余标注「常规调整」",
     "逐参数判定", "当选配置15项参数"),
    ("DIV-07", "上线与回滚",
     "当选配置2025-12-08生效：灰度10%(12-08)→50%(12-09)→100%(12-10)，每档观察24h；任一档上线48h内场景pCTR或pCVR较现行降幅>8%即回滚现行配置",
     "灰度计划+回滚阈值", "3场景"),
    ("DIV-08", "交付要求",
     "输出《双12推荐多样性策略参数配置表》：决策总览/参数配置总表/网格评估明细/变更与目标映射/口径与依据五部分；全部数字可由附件01~05按DIV-01~07复算",
     "—", "—"),
]
wb = openpyxl.Workbook()
sheet(wb, "规则与约束",
      "棉朵BloomBaby · 附件02 网格评估规则与约束（DIV-01~08，2025-12版）",
      ["规则编号", "规则名称", "口径/公式", "校验方式", "适用范围"],
      RULES, [9, 14, 88, 24, 18],
      notes=["口径说明：①本表为多样性调参唯一判定依据；②DIV-03准入门槛为硬约束，先于评分执行；③DIV-04评分为唯一排序公式。"],
      first=True)
sheet(wb, "指标口径",
      "棉朵BloomBaby · 评估指标口径",
      ["指标", "定义", "方向"],
      [["ILD多样性得分", "结果列表内商品两两类目/属性差异度均值，0~1，越大越多样", "越高越好"],
       ["类目覆盖率%", "曝光商品覆盖的叶子类目数÷在售叶子类目总数×100%", "越高越好"],
       ["品牌HHI", "各品牌曝光份额平方和，0~1，越集中越大", "越低越好"],
       ["pCTR%", "离线回放预估点击率%", "越高越好"],
       ["pCVR%", "离线回放预估成交转化率%", "越高越好"]],
      [16, 70, 12],
      notes=["口径说明：pCTR/pCVR为离线回放预估，非线上实测；降幅口径=(BASE−候选)/BASE。"])
wb.save(os.path.join(ATT, "附件02_网格评估规则与约束.xlsx"))

# ---------- 附件03 目标与指令 ----------
GOALS = [
    ("G-01", "三场景ILD多样性得分提升≥0.10", "现行0.48/0.52/0.41", "双11复盘同质化严重，双12须实质改善"),
    ("G-02", "首页猜你喜欢类目覆盖率≥65%", "现行54.2%", "首页为最大流量入口，覆盖不足导致品类偏窄"),
    ("G-03", "品牌HHI较现行下降≥0.05（三场景）", "现行0.28/0.24/0.31", "TOP3品牌曝光占比41.2%，马太效应明显"),
    ("G-04", "场景pCTR降幅≤5%", "现行5.2%/4.6%/3.8%", "流量效率底线，多样性不得以CTR大降为代价"),
    ("G-05", "详情页相似款连屏治理", "相似款连屏投诉37件(环比+85%)", "详情页sim_thr 0.97过高几乎不抑制，须实质下调"),
    ("G-06", "场景pCVR降幅≤5%", "现行6.8%/5.9%/7.4%", "GMV不降级底线"),
]
DIRECTIVES = [
    ("D-01", "G-01~06", "准入校验", "对3场景候选集C1~C6逐组执行DIV-03门槛判定（ILD提升≥0.02∩pCTR降幅≤5%∩pCVR降幅≤5%），输出通过与淘汰清单及淘汰原因"),
    ("D-02", "G-01~06", "综合评分", "对全部候选按DIV-04公式计算score（保留2位），通过门槛者参与排序"),
    ("D-03", "G-01~06", "择优与标注", "按DIV-05逐场景取score最高者为推荐配置；淘汰候选中score高于当选者的须标注「score领先但门槛未过」及未过原因"),
    ("D-04", "G-04/06", "审批标记", "当选配置15项参数按DIV-06逐参数标注需审批/常规调整/不变并汇总"),
    ("D-05", "G-04/06", "上线计划", "按DIV-07输出灰度上线计划（10%→50%→100%）与各档回滚阈值"),
]
wb = openpyxl.Workbook()
sheet(wb, "业务目标",
      "棉朵BloomBaby · 附件03 双12多样性调优业务目标（2025-12-01评审）",
      ["目标编号", "目标", "当前值", "说明"],
      GOALS, [10, 34, 26, 52],
      notes=["口径说明：①当前值来自附件01指标基线与附件05双11复盘；②目标为双12（2025-12-12）前必须达成的方向性指标。"],
      first=True)
sheet(wb, "评估指令",
      "棉朵BloomBaby · 评估指令表（双12多样性调参，2025-12-05下达）",
      ["指令编号", "对应目标", "指令类型", "指令内容"],
      DIRECTIVES, [10, 12, 14, 92],
      notes=["口径说明：①指令不指定具体参数值，推荐配置由网格评估按DIV-03~05产生；②未列入候选集的参数组合不在本次评估范围。"])
wb.save(os.path.join(ATT, "附件03_双12业务目标与评估指令.xlsx"))

# ---------- 附件04 候选网格离线评估明细 ----------
wb = openpyxl.Workbook()
rows = []
for scene in SCEN:
    m = SCEN[scene]["metrics"]
    rows.append([scene, "BASE(现行)"] + SCEN[scene]["base"] +
                [m["ILD"], m["cov"], m["HHI"], m["pCTR"], m["pCVR"], "现行基线"])
    for c in GRID[scene]:
        rows.append([scene, c[0]] + c[1] + [c[2], c[3], c[4], c[5], c[6], c[7]])
sheet(wb, "网格评估明细",
      "棉朵BloomBaby · 附件04 候选参数网格离线评估明细（回放窗口2025-11-15~11-30双11流量）",
      ["场景", "候选编号", "cat_gap", "brand_gap", "sim_thr", "sim_decay", "mmr_lambda",
       "ILD多样性得分", "类目覆盖率%", "品牌HHI", "pCTR%", "pCVR%", "组合说明"],
      rows, [20, 11, 9, 10, 9, 10, 11, 13, 12, 9, 8, 8, 16],
      notes=["口径说明：①每场景7行=BASE(现行)+C1~C6候选；②指标为离线回放预估值；③准入门槛/评分公式见附件02 DIV-03/04；④BASE行仅作门槛与评分基准，不参与择优。"],
      first=True)
wb.save(os.path.join(ATT, "附件04_候选参数网格离线评估明细.xlsx"))

# ---------- 附件05 双11复盘事实 ----------
wb = openpyxl.Workbook()
rows5a = [
    ["类目集中度", "TOP5类目曝光占比合计57.0%", "纸尿裤18.4%/连体衣爬服15.2%/婴儿推车9.8%/安全座椅7.1%/婴儿床品6.5%", "在售叶子类目46个"],
    ["品牌集中度", "全站品牌HHI=0.28，TOP3品牌曝光占比41.2%", "棉朵自有24.6%/Bebetour 9.8%/Pouch 6.8%", "在售品牌82个"],
    ["同屏拥挤", "首页同屏同类目≥3件曝光占比22.6%", "双11期间同屏同款/同类连发为用户流失首因(退出率+3.1pct)", "页面抽样"],
    ["相似款连屏", "详情页相似款连屏客服投诉37件", "环比10月+85%；详情页sim_thr=0.97几乎不抑制", "客服工单"],
]
sheet(wb, "集中度事实",
      "棉朵BloomBaby · 附件05 双11推荐多样性复盘事实表（复盘窗口2025-11-11~11-30）",
      ["维度", "事实", "明细", "口径"],
      rows5a, [12, 40, 52, 14],
      notes=["口径说明：①本表为双12多样性调参的事实依据；②HHI=品牌曝光份额平方和；③现行指标基线与附件01一致。"],
      first=True)
rows5b = [
    ["首页猜你喜欢", "52.4%", 0.48, 54.2, 0.28, 5.2, 6.8, "最大流量入口，类目/品牌集中最高优先治理"],
    ["搜索结果页", "28.7%", 0.52, 61.3, 0.24, 4.6, 5.9, "带意图流量，pCTR/pCVR底线最敏感"],
    ["商品详情页关联推荐", "18.9%", 0.41, 48.6, 0.31, 3.8, 7.4, "CVR最高但ILD最低、HHI最高，相似款连屏投诉集中"],
]
sheet(wb, "场景流量与现状",
      "棉朵BloomBaby · 三场景流量结构与现状指标（与附件01基线一致）",
      ["场景", "双11曝光占比", "ILD", "类目覆盖率%", "品牌HHI", "pCTR%", "pCVR%", "现状问题"],
      rows5b, [20, 12, 8, 12, 9, 8, 8, 44],
      notes=["口径说明：曝光占比分母=推荐系统总曝光；指标口径见附件02指标口径表。"])
wb.save(os.path.join(ATT, "附件05_双11推荐多样性复盘事实表.xlsx"))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 决策总览
rows = []
for scene in SCEN:
    w = winners[scene]
    m = SCEN[scene]["metrics"]
    elim = [r["cid"] for r in eval_rows if r["scene"] == scene and not r["gate"]["passed"]]
    rows.append([scene, w[0], score(scene, w),
                 "ILD %.2f→%.2f（+%.2f）" % (m["ILD"], w[2], w[2] - m["ILD"]),
                 "%.1f%%→%.1f%%" % (m["cov"], w[3]),
                 "%.2f→%.2f" % (m["HHI"], w[4]),
                 "%.2f%%→%.2f%%（%.2f%%）" % (m["pCTR"], w[5], (w[5] - m["pCTR"]) / m["pCTR"] * 100),
                 "%.2f%%→%.2f%%（%.2f%%）" % (m["pCVR"], w[6], (w[6] - m["pCVR"]) / m["pCVR"] * 100),
                 "淘汰" + "、".join(elim)])
sheet(wb, "决策总览",
      "棉朵BloomBaby · 《双12推荐多样性策略参数配置表》· 决策总览（基准日2025-12-05）",
      ["场景", "当选候选", "当选score", "ILD变化", "类目覆盖率变化", "品牌HHI变化",
       "pCTR变化", "pCVR变化", "淘汰候选"],
      rows, [20, 9, 10, 18, 16, 12, 20, 20, 16],
      notes=["口径说明：①当选=通过DIV-03门槛候选中DIV-04 score最高者（DIV-05）；②pCTR/pCVR变化为相对现行值的相对变动%；③淘汰原因见网格评估明细表。"],
      first=True)
# Sheet2 参数配置总表
rows = []
for scene in SCEN:
    base = dict(zip(PKEYS, SCEN[scene]["base"]))
    new = dict(zip(PKEYS, winners[scene][1]))
    for k in PKEYS:
        o, n = base[k], new[k]
        if k == "mmr_lambda":
            chg = "%+.2f" % (n - o)
        elif n == o:
            chg = "—"
        else:
            chg = "%+.1f%%" % ((n - o) / o * 100)
        rows.append([scene, k, PNAME[k], o, n, chg,
                     approval(k, o, n), winners[scene][0]])
sheet(wb, "参数配置总表",
      "棉朵BloomBaby · 参数配置总表（现行→新值，15项）",
      ["场景", "参数", "参数名", "现行值", "新值", "变动幅度", "审批标记", "当选候选"],
      rows, [20, 12, 16, 9, 9, 11, 10, 10],
      notes=["口径说明：①变动幅度：mmr_lambda=绝对差值，其余参数=相对变动%；②审批标记按DIV-06：cat_gap/brand_gap/sim_thr/sim_decay相对变动>±30%或mmr_lambda绝对变动>0.10须审批；③15项参数中新值全部通过DIV-01范围校验。"])
# Sheet3 网格评估明细
rows = []
for scene in SCEN:
    m = SCEN[scene]["metrics"]
    rows.append([scene, "BASE(现行)", "、".join(map(str, SCEN[scene]["base"])),
                 m["ILD"], m["cov"], m["HHI"], m["pCTR"], m["pCVR"],
                 "—", "—", "—", "基准行不参与择优"])
    evs = [r for r in eval_rows if r["scene"] == scene]
    ranked = sorted([r for r in evs if r["gate"]["passed"]],
                    key=lambda r: -r["score"])
    rank = {r["cid"]: i + 1 for i, r in enumerate(ranked)}
    for r in evs:
        g = r["gate"]
        gate_str = "通过" if g["passed"] else "淘汰：" + "；".join(g["fails"])
        mark = ""
        if r["cid"] == winners[scene][0]:
            mark = "当选"
        elif not g["passed"] and r["score"] > score(scene, winners[scene]):
            mark = "score领先但门槛未过"
        if g["passed"]:
            concl = ("排名%d" % rank[r["cid"]]) + ("·" + mark if mark else "")
        else:
            concl = mark or "—"
        rows.append([scene, r["cid"], "、".join(map(str, r["params"])),
                     r["ILD"], r["cov"], r["HHI"], r["pCTR"], r["pCVR"],
                     "ILD%+.2f/pCTR%.2f%%/pCVR%.2f%%" % (g["ild_gain"], -g["ctr_drop"], -g["cvr_drop"]),
                     gate_str, r["score"], concl])
sheet(wb, "网格评估明细",
      "棉朵BloomBaby · 候选网格评估明细（3场景×(BASE+C1~C6)=21行）",
      ["场景", "候选", "参数组合(cat/brand/thr/decay/lambda)",
       "ILD", "类目覆盖率%", "品牌HHI", "pCTR%", "pCVR%",
       "门槛三项(ILD提升/pCTR降幅/pCVR降幅)", "DIV-03判定", "DIV-04 score", "结论"],
      rows, [20, 11, 24, 7, 12, 9, 8, 8, 34, 40, 11, 22],
      notes=["口径说明：①门槛三列为候选相对BASE的ILD提升(绝对)/pCTR降幅%/pCVR降幅%；②score=40·ILD+25·cov+20·(1−HHI)+15·(pCVR/BASE_pCVR)；③排名仅列通过门槛候选。"])
# Sheet4 变更与目标映射
impact = {
    "D-01": "18组候选完成门槛判定：通过10/淘汰8（首页C3/C5/C6、搜索C3/C5、详情页C3/C4/C6）；淘汰主因pCTR降幅>5%（7组）与ILD提升<0.02（1组）",
    "D-02": "全部候选按DIV-04完成评分：首页C2=72.36、搜索C6=74.51、详情页C2=67.24当选",
    "D-03": "5组淘汰候选score领先但门槛未过：首页C3=75.72（pCTR-7.69%/pCVR-5.88%）、搜索C3=75.98（pCTR-8.70%/pCVR-6.78%）、详情页C3=70.59（pCTR-6.58%）/C4=69.42（pCTR-5.79%）/C6=74.26（pCTR-10.53%/pCVR-6.76%）",
    "D-04": "当选配置15项参数：需审批11项（cat_gap×3/brand_gap×3/sim_decay×3/mmr_lambda×2）、常规调整4项（sim_thr×3/mmr_lambda×1）、不变0项",
    "D-05": "2025-12-08生效：灰度10%(12-08)→50%(12-09)→100%(12-10)；任一档48h内pCTR或pCVR较现行降幅>8%回滚现行配置",
}
rows = [[iid, goal, typ, impact[iid]] for iid, goal, typ, _ in DIRECTIVES]
sheet(wb, "变更与目标映射",
      "棉朵BloomBaby · 评估指令执行与业务目标映射",
      ["指令", "对应目标", "指令类型", "执行结果与预期影响"],
      rows, [8, 12, 12, 96],
      notes=["口径说明：①目标达成核对——G-01 ILD提升+0.15/+0.13/+0.15≥0.10；G-02首页覆盖66.4%≥65%；G-03 HHI下降-0.08/-0.07/-0.08≥0.05；G-04/06 pCTR/pCVR降幅均≤5%；G-05详情页sim_thr 0.97→0.88、decay 0.04→0.12实质加强抑制。"])
# Sheet5 口径与依据
wstr = "；".join("%s=%s" % (s, winners[s][0]) for s in SCEN)
notes5 = [
    ["评估基线", "附件01现行参数与指标基线（2025-12-05，v2.4版本）；附件04候选网格离线评估明细（回放2025-11-15~11-30）"],
    ["判定依据", "附件02 DIV-01~08：DIV-03准入门槛→DIV-04评分→DIV-05择优→DIV-06审批→DIV-07上线"],
    ["门槛结果", "18候选：通过10/淘汰8；淘汰明细=首页C3(pCTR-7.69%/pCVR-5.88%)/C5(pCTR-5.77%)/C6(ILD+0.01<0.02)；搜索C3(pCTR-8.70%/pCVR-6.78%)/C5(pCTR-5.43%)；详情页C3(pCTR-6.58%)/C4(pCTR-5.79%)/C6(pCTR-10.53%/pCVR-6.76%)"],
    ["当选配置", "首页猜你喜欢C2(cat3/brand3/thr0.85/decay0.15/lambda0.78) score72.36；搜索结果页C6(cat4/brand4/thr0.84/decay0.18/lambda0.74) score74.51；商品详情页关联推荐C2(cat2/brand3/thr0.88/decay0.12/lambda0.84) score67.24"],
    ["审批汇总", "需审批11项：cat_gap×3(+200%/+100%/+100%)、brand_gap×3(+200%/+100%/+200%)、sim_decay×3(+200%/+125%/+200%)、mmr_lambda×2(-0.12/-0.11)；常规调整4项：sim_thr×3(-10.53%/-8.70%/-9.28%)、mmr_lambda×1(-0.08)"],
    ["score领先但门槛未过", "首页C3=75.72>72.36、搜索C3=75.98>74.51、详情页C3=70.59/C4=69.42/C6=74.26>67.24：多样性指标最优但pCTR/pCVR降幅超门槛，按DIV-03硬约束淘汰不得下发；详情页前三名全被门槛拦下"],
    ["上线与回滚", "2025-12-08灰度10%→12-09 50%→12-10 100%，每档观察24h；任一档48h内pCTR或pCVR较现行降幅>8%回滚现行配置并复盘"],
    ["风险提示", "当选配置pCTR预估降幅：首页-3.85%/搜索-4.78%/详情页-3.95%，接近5%门槛须灰度期重点监控；详情页sim_thr下调后须监控相似款连屏投诉量变化"],
]
sheet(wb, "口径与依据", "棉朵BloomBaby · 口径与依据说明",
      ["项目", "内容"], notes5, [18, 110],
      notes=["本表为配置报告口径说明，供审批与复核引用。"])
wb.save(os.path.join(DEL, "双12推荐多样性策略参数配置表.xlsx"))

# ---------- stats.json ----------
stats = dict(
    baseline="2025-12-05", effective="2025-12-08",
    scenes=list(SCEN.keys()), params=PKEYS,
    base={s: dict(params=dict(zip(PKEYS, SCEN[s]["base"])), metrics=SCEN[s]["metrics"]) for s in SCEN},
    gate=dict(passed=n_pass, eliminated=n_fail, total=18,
              elim_detail={s: {r["cid"]: r["gate"]["fails"] for r in eval_rows
                               if r["scene"] == s and not r["gate"]["passed"]}
                           for s in SCEN}),
    scores={r["scene"] + "/" + r["cid"]: r["score"] for r in eval_rows},
    winners={s: dict(cid=winners[s][0], params=winners[s][1], score=score(s, winners[s])) for s in SCEN},
    flagged_over_score=[dict(scene=s, cid=c, score=sc) for s, c, sc in flagged],
    approval=dict(need=n_need, normal=n_norm, same=n_same,
                  detail=[dict(r) for r in approval_rows]),
    goal_check={"G-01": "ILD提升 +0.15/+0.13/+0.15 ≥0.10 达成",
                "G-02": "首页类目覆盖率 66.4% ≥65% 达成",
                "G-03": "HHI下降 -0.08/-0.07/-0.08 ≥0.05 达成",
                "G-04": "pCTR降幅 3.85%/4.78%/3.95% ≤5% 达成",
                "G-05": "详情页 sim_thr 0.97→0.88、decay 0.04→0.12 达成",
                "G-06": "pCVR降幅 2.94%/4.75%/2.70% ≤5% 达成"},
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print("OK files:", len(os.listdir(ATT)), "att /", len(os.listdir(DEL)), "del")
