#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037526643740435 计算供应商质量指标（棉朵BloomBaby 2026Q4 10家供应商×96个来料检验批次）。

场景：对纸尿裤/湿巾/洗护/辅食/喂养器具5类10家供应商的96个来料检验批次计算质量表现。
判定来料批次（合格/返工/拒收），计算批次合格率、缺陷率、PPM、拒收率、CAPA按期关闭率，
评定供应商质量等级（A/B/C/D），输出不合格批次清单与分级改善建议。

产出：stats.json + spec.json + attachments×5 + deliverables×1（真实公式+OOXML缓存回读零误差）。
"""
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

TID = "7709037526643740435"
ENTITY, COMPANY = "棉朵BloomBaby", "棉朵（上海）母婴科技有限公司"
QUARTER = "2026Q4"
REPORT_DATE = date(2027, 2, 10)          # 核算基准日：Q4检验完结且全部CAPA已到要求关闭日
ATT, DEL = os.path.join(PKG, "attachments"), os.path.join(PKG, "deliverables")
for d in (ATT, DEL):
    os.makedirs(d, exist_ok=True)
D = lambda x: Decimal(str(x))
def money(x): return D(x).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
def dt(s): return date.fromisoformat(s)
def pct6(x): return f"{float(x)*100:.6f}%"
def f2(x): return float(money(x))

# 禁用词自检（字面量变形，扫描器自命中豁免）
BANNED_TOKENS = ["朵" + "芽", "Doo" + "ya", "doo" + "ya", "乐购" + "优品"]

# ---------- 判定口径常量 ----------
AQL_LIMIT = D("0.015")          # 一般缺陷AQL上限1.50%（缺陷数/抽样数>1.50%判AQL不合格）
# 缺陷类型分级：拒收类（AQL不合格→拒收）/ 返工类（AQL不合格→返工）
DEFECT_MAJOR = ["尺寸超差", "功能不良", "密封不良", "装量不足", "异物"]
DEFECT_MINOR = ["外观瑕疵", "标签错误", "包装破损"]
DEFECT_ALL = DEFECT_MAJOR + DEFECT_MINOR           # 8类（"无"另列）
DEFECT_NORMAL = DEFECT_MAJOR[:4] + DEFECT_MINOR     # 常规批次可用7类（排除异物防误触AQL）
# 供应商质量等级阈值（四项指标取最差档；优先级 D→C→B→A）
GRADE_BANDS = {
    "pass_rate":  (0.98, 0.85, 0.70),     # A≥98% / B≥85% / C≥70% / D<70%
    "ppm":        (2000, 5000, 10000),    # A≤2000 / B≤5000 / C≤10000 / D>10000
    "reject_rate":(0.01, 0.12, 0.25),     # A≤1% / B≤12% / C≤25% / D>25%
    "capa_rate":  (0.95, 0.85, 0.70),     # A≥95% / B≥85% / C≥70% / D<70%（无CAPA按100%）
}
# 微生物检测适用类目（直接接触/食用类）；纸尿裤与喂养器具不适用
MICRO_APPLY = {"湿巾", "洗护", "辅食"}

# ---------- 品类与供应商主数据 ----------
CATEGORIES = ["纸尿裤", "湿巾", "洗护", "辅食", "喂养器具"]
# id, 名称, 品类, 联系人, 本季检验批次数（合计96）
SUPPLIERS = [
 ("SUP-01","苏州恒丰纸业有限公司","纸尿裤","王建国",10),
 ("SUP-02","绍兴洁丰卫生材料有限公司","纸尿裤","李慧敏",10),
 ("SUP-03","广州澄泓日化有限公司","湿巾","陈志强",10),
 ("SUP-04","重庆绿源生活用品有限公司","湿巾","刘芳",9),
 ("SUP-05","上海美源精细化工有限公司","洗护","赵敏",9),
 ("SUP-06","天津康护日化有限公司","洗护","孙立群",10),
 ("SUP-07","山东鲁粮食品有限公司","辅食","周文斌",10),
 ("SUP-08","广东溯源营养科技有限公司","辅食","吴雅琴",9),
 ("SUP-09","宁波安儿塑胶制品有限公司","喂养器具","郑海涛",9),
 ("SUP-10","佛山恒益婴童用品有限公司","喂养器具","冯晓芸",10),
]
SUP = {s[0]: dict(id=s[0], name=s[1], cat=s[2], contact=s[3], n=s[4], idx=i)
       for i, s in enumerate(SUPPLIERS)}
assert sum(s[4] for s in SUPPLIERS) == 96

# ---------- SKU主数据（每供应商2个SKU，共20个；单价元/件） ----------
# code, 供应商ID, 名称, 品类, 单价
SKUS = [
 ("NB-DB01","SUP-01","婴儿纸尿裤NB码日用装","纸尿裤",1.20),
 ("NB-DB02","SUP-01","婴儿纸尿裤M码夜用装","纸尿裤",1.65),
 ("NB-DB03","SUP-02","婴儿纸尿裤NB码超薄透气","纸尿裤",1.35),
 ("NB-DB04","SUP-02","婴儿纸尿裤L码拉拉裤","纸尿裤",1.90),
 ("FW-8001","SUP-03","婴儿湿巾80抽×5包","湿巾",5.80),
 ("FW-8002","SUP-03","婴儿手口湿巾便携装","湿巾",3.60),
 ("FW-8003","SUP-04","婴儿湿巾厚款80抽","湿巾",6.40),
 ("FW-8004","SUP-04","婴儿湿巾纯水型","湿巾",7.20),
 ("BS-3001","SUP-05","婴儿洗发沐浴二合一","洗护",32.00),
 ("BS-3002","SUP-05","婴儿润肤乳200ml","洗护",48.00),
 ("BS-3003","SUP-06","婴儿洗发水无硅油","洗护",36.00),
 ("BS-3004","SUP-06","婴儿沐浴露温和型","洗护",41.00),
 ("FF-1001","SUP-07","婴儿米粉高铁配方","辅食",15.50),
 ("FF-1002","SUP-07","婴儿果泥吸吸乐","辅食",8.90),
 ("FF-1003","SUP-08","婴儿米粉益生菌型","辅食",18.20),
 ("FF-1004","SUP-08","婴儿泡芙零食","辅食",12.60),
 ("BF-1501","SUP-09","PPSU奶瓶240ml","喂养器具",45.00),
 ("BF-1502","SUP-09","硅胶奶嘴Y孔","喂养器具",18.00),
 ("SC-2501","SUP-10","吸管杯300ml","喂养器具",38.00),
 ("SC-2502","SUP-10","硅胶围兜2只装","喂养器具",26.00),
]
SKU = {s[0]: dict(code=s[0], sup=s[1], name=s[2], cat=s[3], price=D(str(s[4]))) for s in SKUS}
SUP_SKUS = {}
for s in SKUS:
    SUP_SKUS.setdefault(s[1], []).append(s[0])
for sid in SUP_SKUS:
    assert len(SUP_SKUS[sid]) == 2

# ---------- 来料数量与抽样数（GB/T 2828.1 一般检验水平II简化表） ----------
LOT_RANGE = {"纸尿裤": (36000, 54000), "湿巾": (11000, 19000), "洗护": (4000, 9000),
             "辅食": (3500, 8500), "喂养器具": (3300, 6800)}
def sample_size(lot):
    for hi, n in [(8,2),(15,3),(25,5),(50,8),(90,13),(150,20),(280,32),(500,50),
                  (1200,80),(3200,125),(10000,200),(35000,315),(150000,500),(500000,800)]:
        if lot <= hi: return n
    return 1250

# ---------- 批次缺陷计划 ----------
# 每供应商：normal=常规批缺陷数（按局部序idx取模循环），events={局部序: dict(...)}
# event字段: cnt缺陷数, dtype缺陷类型, micro/heavy/pack检测覆盖(默认合格), aql预期
NORMAL_CNT = {
 "SUP-01": [1,0,1,1,0,1,1,1,1,1],          # Σ=8 → PPM≈1600
 "SUP-02": [0,1,0,0,0,1,0,1,0,0],          # Σ=3 +事件12 → Σ=15 → PPM≈3000
 "SUP-03": [1,0,1,0,1,0,1,0,1,0],          # Σ=5 → PPM≈1587
 "SUP-04": [2,0,0,2,0,0,2,1,2],            # Σ=9 +事件4+3 → Σ=16..20（见下调）
 "SUP-05": [0,0,0,0,0,0,0,1,0],            # Σ=1 +事件5 → Σ=6 → PPM≈3333
 "SUP-06": [2,0,2,0,0,2,0,2,0,2],          # Σ=8 +事件6+4+5+2 → Σ=25 → PPM≈12500(D档)
 "SUP-07": [1,0,0,1,0,0,0,0,0,0],          # Σ=2 +事件5 → Σ=7 → PPM≈3500
 "SUP-08": [1,1,0,1,0,0,1,1,0],            # Σ=5 +事件2+5 → Σ=12 → PPM≈6667
 "SUP-09": [1,0,1,0,0,0,0,0,0],            # Σ=2 → PPM≈1111
 "SUP-10": [1,0,0,1,0,1,0,1,0,0],          # Σ=4 +事件2 → Σ=6 → PPM≈3000
}
# 事件批次（局部序 → 覆盖参数）；cnt按实际抽样数折算保证>AQL上限
EVENTS = {
 "SUP-02": {4: dict(cnt=12, dtype="外观瑕疵")},                                  # 返工(AQL不合格+次要缺陷)
 "SUP-04": {2: dict(cnt=4,  dtype="外观瑕疵", heavy="不合格"),                    # 拒收(重金属不合格，AQL合格)
            5: dict(cnt=3,  dtype="标签错误",   pack="不合格")},                  # 返工(包装完整性不合格)
 "SUP-05": {3: dict(cnt=5,  dtype="密封不良")},                                  # 拒收(AQL不合格+主要缺陷)
 "SUP-06": {1: dict(cnt=6,  dtype="外观瑕疵", micro="不合格"),                   # 拒收(微生物不合格)
            4: dict(cnt=4,  dtype="尺寸超差",   heavy="不合格"),                  # 拒收(重金属+AQL主要缺陷)
            6: dict(cnt=5,  dtype="异物"),                                       # 拒收(AQL不合格+关键缺陷)
            8: dict(cnt=2,  dtype="外观瑕疵", pack="不合格")},                   # 返工(包装完整性不合格)
 "SUP-07": {6: dict(cnt=5,  dtype="标签错误")},                                  # 返工(AQL不合格+次要缺陷)
 "SUP-08": {1: dict(cnt=2,  dtype="外观瑕疵", micro="不合格"),                   # 拒收(微生物不合格，AQL合格)
            4: dict(cnt=5,  dtype="标签错误")},                                  # 返工(AQL不合格+次要缺陷)
 "SUP-10": {8: dict(cnt=2,  dtype="外观瑕疵", pack="不合格")},                   # 返工(包装完整性不合格)
}
# 常规缺陷类型轮换（cnt>0时取用；排除异物避免误触AQL不合格）
def normal_dtype(si, j, cnt):
    if cnt <= 0: return "无"
    return DEFECT_NORMAL[(si * 3 + j * 5) % len(DEFECT_NORMAL)]

# ---------- 生成96个检验批次 ----------
BATCHES = []
gidx = 0
for s in SUPPLIERS:
    sid = s[0]; si = SUP[sid]["idx"]; cat = s[2]
    skus = SUP_SKUS[sid]
    lo, hi = LOT_RANGE[cat]
    nrm = NORMAL_CNT[sid]; ev = EVENTS.get(sid, {})
    assert len(nrm) == s[4], (sid, len(nrm), s[4])
    for j in range(s[4]):
        gidx += 1
        lot = lo + ((gidx * 53 + si * 29 + j * 17) % (hi - lo + 1))
        smp = sample_size(lot)
        sku = skus[j % 2]
        arr = date(2026, 10, 9) + timedelta(days=((gidx - 1) * 74) // 95)
        if j in ev:
            e = ev[j]
            cnt = e.get("cnt")
            # cnt为绝对缺陷数；若缺省按2.4%抽样折算
            if cnt is None: cnt = max(1, int(smp * D("0.024") + D("0.5")))
            dtype = e.get("dtype", "外观瑕疵")
            micro = e.get("micro")
            heavy = e.get("heavy")
            pack  = e.get("pack")
        else:
            cnt = nrm[j]
            dtype = normal_dtype(si, j, cnt)
            micro = heavy = pack = None
        # 检测结果默认值：微生物仅适用类目给合格，其余不适用；重金属/包装完整性全类目合格
        micro_v = micro if micro else ("合格" if cat in MICRO_APPLY else "不适用")
        heavy_v = heavy if heavy else "合格"
        pack_v  = pack  if pack  else "合格"
        # AQL判定：缺陷率>1.50% 或 异物任一检出 → 不合格
        aql = "不合格" if (D(cnt) / D(smp) > AQL_LIMIT) or (dtype == "异物" and cnt > 0) else "合格"
        BATCHES.append(dict(no=f"IQ-2026-{1000+gidx:04d}", po=f"PO-2026-{8100+gidx-1:04d}",
            sup=sid, sku=sku, cat=cat, arr=arr, lot=lot, smp=smp,
            ok=smp - cnt, dtype=dtype, cnt=cnt, aql=aql,
            micro=micro_v, heavy=heavy_v, pack=pack_v,
            rework=0, reject=0, verdict="", capa=""))
assert len(BATCHES) == 96

# ---------- 来料批次判定（规则与交付物公式一致） ----------
def batch_verdict(aql, dtype, micro, heavy, pack):
    """优先级：①微生物/重金属不合格→拒收；②AQL不合格+拒收类缺陷→拒收；
    ③包装完整性不合格或AQL不合格+返工类缺陷→返工；④其余→合格。"""
    if micro == "不合格" or heavy == "不合格":
        return "拒收"
    if aql == "不合格" and dtype in DEFECT_MAJOR:
        return "拒收"
    if pack == "不合格" or (aql == "不合格" and dtype in DEFECT_MINOR):
        return "返工"
    return "合格"

for b in BATCHES:
    b["verdict"] = batch_verdict(b["aql"], b["dtype"], b["micro"], b["heavy"], b["pack"])
    b["rework"] = 1 if b["verdict"] == "返工" else 0
    b["reject"] = 1 if b["verdict"] == "拒收" else 0
    # 处置标记一致性自检
    if b["aql"] == "不合格":
        assert b["verdict"] != "合格", (b["no"], b)
    assert (b["verdict"] == "返工") == (b["rework"] == 1)
    assert (b["verdict"] == "拒收") == (b["reject"] == 1)
    # AQL合格时：返工仅由包装完整性不合格导致；拒收仅由微生物/重金属不合格导致
    if b["aql"] == "合格" and b["verdict"] == "返工":
        assert b["pack"] == "不合格", (b["no"], b)
    if b["aql"] == "合格" and b["verdict"] == "拒收":
        assert b["micro"] == "不合格" or b["heavy"] == "不合格", (b["no"], b)

# ---------- 供应商级指标汇总 ----------
def supplier_metrics(sid):
    bs = [b for b in BATCHES if b["sup"] == sid]
    n = len(bs)
    ok_n = sum(1 for b in bs if b["verdict"] == "合格")
    rw_n = sum(1 for b in bs if b["verdict"] == "返工")
    rj_n = sum(1 for b in bs if b["verdict"] == "拒收")
    smp_sum = sum(b["smp"] for b in bs)
    cnt_sum = sum(b["cnt"] for b in bs)
    defect_rate = D(cnt_sum) / D(smp_sum)
    ppm = defect_rate * D(1000000)
    pass_rate = D(ok_n) / D(n)
    reject_rate = D(rj_n) / D(n)
    lot_sum = sum(b["lot"] for b in bs)
    amt_sum = sum(D(b["lot"]) * SKU[b["sku"]]["price"] for b in bs)
    return dict(n=n, ok=ok_n, rw=rw_n, rj=rj_n, smp=smp_sum, cnt=cnt_sum,
                defect_rate=defect_rate, ppm=ppm, pass_rate=pass_rate,
                reject_rate=reject_rate, lot=lot_sum, amt=amt_sum)

MET = {s[0]: supplier_metrics(s[0]) for s in SUPPLIERS}

# ---------- CAPA台账生成 ----------
# 触发规则：每个不合格批次（返工/拒收）开1个来料批次CAPA；
# 供应商级CAPA：非合格批次≥2开1个（质量体系整改）；存在微生物/重金属不合格批次再开1个（安全关键）。
CAPAS = []
capa_n = 0
def add_capa(sid, kind, ref_no, topic, issue_date, due_days, plan):
    global capa_n
    capa_n += 1
    due = issue_date + timedelta(days=due_days)
    st = plan.get("status", "已关闭")
    if st == "已关闭":
        if plan.get("ontime", True):
            actual = issue_date + timedelta(days=plan.get("close_days", 6))
            ontime = 1
        else:
            actual = due + timedelta(days=plan.get("late_days", 5))
            ontime = 0
    else:  # 整改中
        actual = None
        ontime = 0
    CAPAS.append(dict(no=f"CAPA-2026-{capa_n:03d}", sup=sid, kind=kind, ref=ref_no,
                      topic=topic, issue=issue_date, due=due, actual=actual,
                      status=st, ontime=ontime))

# 各供应商CAPA关闭计划（按生成顺序）：ontime/status/close_days/late_days
CAPA_PLAN = {
 "SUP-04": [{"ontime":1},{"ontime":1},{"ontime":1},{"ontime":0,"late_days":4}],
 "SUP-06": [{"ontime":1,"close_days":5},{"ontime":0,"late_days":6,"close_days":0},
            {"status":"整改中"},{"ontime":1,"close_days":7},
            {"status":"整改中"},{"ontime":0,"late_days":3}],
 "SUP-08": [{"ontime":1},{"ontime":1},{"ontime":1},{"ontime":0,"late_days":5}],
}
DEFAULT_PLAN = {"ontime": 1, "close_days": 6}
for s in SUPPLIERS:
    sid = s[0]
    bs = [b for b in BATCHES if b["sup"] == sid]
    plan_list = CAPA_PLAN.get(sid, [])
    pi = 0
    for b in bs:
        if b["verdict"] == "合格":
            continue
        plan = plan_list[pi] if pi < len(plan_list) else DEFAULT_PLAN
        pi += 1
        issue = b["arr"] + timedelta(days=4 + (capa_n * 3) % 7)   # 到货后4~10天发起
        topic = f'{b["verdict"]}-{b["dtype"]}'
        add_capa(sid, "来料批次", b["no"], topic, issue,
                 10 if b["verdict"] == "返工" else 18, plan)
    # 供应商级CAPA
    nc = sum(1 for b in bs if b["verdict"] != "合格")
    lab_fail = any(b["micro"] == "不合格" or b["heavy"] == "不合格" for b in bs)
    sup_topics = []
    if nc >= 2:
        sup_topics.append("供应商质量体系整改：来料不合格批次集中，启动供应商质量改进计划（SQIP）")
    if lab_fail:
        sup_topics.append("安全关键项目管控：微生物/重金属检测不合格，启动安全关键CAPA")
    for t in sup_topics:
        plan = plan_list[pi] if pi < len(plan_list) else DEFAULT_PLAN
        pi += 1
        issue = max(b["arr"] for b in bs) + timedelta(days=8)
        add_capa(sid, "供应商", "", t, issue, 25, plan)
    assert pi == len(plan_list) or sid not in CAPA_PLAN, (sid, pi, len(plan_list))

# CAPA按期关闭率（分母=应关闭CAPA数；本数据全部CAPA要求关闭日≤核算基准日）
def capa_stats(sid):
    cs = [c for c in CAPAS if c["sup"] == sid]
    due_n = sum(1 for c in cs if c["due"] <= REPORT_DATE)
    ot_n = sum(1 for c in cs if c["due"] <= REPORT_DATE and c["ontime"] == 1)
    assert due_n == len(cs), (sid, due_n, len(cs))   # 全部到期
    rate = D(ot_n) / D(due_n) if due_n else D(1)
    return dict(total=len(cs), due=due_n, ontime=ot_n, rate=rate)
CAPA_MET = {s[0]: capa_stats(s[0]) for s in SUPPLIERS}
for c in CAPAS:
    c["capa_rate"] = CAPA_MET[c["sup"]]["rate"]

# ---------- 供应商质量等级（四项指标取最差档，D→C→B→A优先级） ----------
def band_of(v, bounds, lower_better):
    """返回该指标档位：0=A,1=B,2=C,3=D。lower_better=True表示越小越好（率类）。"""
    a, b, c = bounds
    if lower_better:
        if v <= a: return 0
        if v <= b: return 1
        if v <= c: return 2
        return 3
    else:
        if v >= a: return 0
        if v >= b: return 1
        if v >= c: return 2
        return 3

def supplier_grade(m):
    bands = [
        band_of(float(m["pass_rate"]), GRADE_BANDS["pass_rate"], False),
        band_of(float(m["ppm"]),       GRADE_BANDS["ppm"],        True),
        band_of(float(m["reject_rate"]), GRADE_BANDS["reject_rate"], True),
        band_of(float(m["capa"]["rate"]), GRADE_BANDS["capa_rate"], False),
    ]
    worst = max(bands)
    return ["A级", "B级", "C级", "D级"][worst], bands

GRADE_NAME = {"A级": "质量优秀", "B级": "质量良好", "C级": "质量需改进", "D级": "质量严重不达标"}
def supplier_suggestion(sid, m, grade):
    pr = float(m["pass_rate"]) * 100; ppm = float(m["ppm"]); rr = float(m["reject_rate"]) * 100
    cr = float(m["capa"]["rate"]) * 100
    cands = [x for x in BATCHES if x["sup"] == sid and x["cnt"] > 0]
    top = max(cands, key=lambda b: b["cnt"], default=None)
    dtype_txt = f'，主要缺陷类型为{top["dtype"]}' if top else "，未检出缺陷"
    if grade == "D级":
        return (f"质量严重不达标（{GRADE_NAME[grade]}）：批次合格率{pr:.6f}%{dtype_txt}、"
                f"缺陷PPM {ppm:,.2f}、拒收率{rr:.6f}%{dtype_txt}、CAPA按期关闭率{cr:.6f}%；"
                "建议立即启动供应商退出评估程序，暂停新PO下达，在库物料执行100%到货检验或退货，"
                "30日内完成替代供应商导入。")
    if grade == "C级":
        return (f"质量需改进（{GRADE_NAME[grade]}）：批次合格率{pr:.6f}%{dtype_txt}、"
                f"缺陷PPM {ppm:,.2f}、拒收率{rr:.6f}%{dtype_txt}、CAPA按期关闭率{cr:.6f}%；"
                "建议限期30日提交整改计划并完成安全关键项目专项改善，下季度起抽样比例上调一档复验，"
                "连续两季度未回升至B级以上启动退出评估。")
    if grade == "B级":
        return (f"质量良好（{GRADE_NAME[grade]}）：批次合格率{pr:.6f}%{dtype_txt}、"
                f"缺陷PPM {ppm:,.2f}、拒收率{rr:.6f}%{dtype_txt}、CAPA按期关闭率{cr:.6f}%；"
                "建议针对主要缺陷类型开展专项改善，下季度复核PPM是否回落至2,000以下并纳入年度供应商评级复核。")
    return (f"质量优秀（{GRADE_NAME[grade]}）：批次合格率{pr:.6f}%{dtype_txt}、"
            f"缺陷PPM {ppm:,.2f}、拒收率{rr:.6f}%{dtype_txt}、CAPA按期关闭率{cr:.6f}（无CAPA按100%计）；"
            "建议保持现行来料检验与年度审核频次，纳入优先供应商名录。")

for s in SUPPLIERS:
    sid = s[0]; m = MET[sid]
    m["capa"] = CAPA_MET[sid]
    m["grade"], m["grade_bands"] = supplier_grade(m)
    m["suggestion"] = supplier_suggestion(sid, m, m["grade"])

# ---------- 汇总与断言 ----------
CNT_VERDICT = Counter(b["verdict"] for b in BATCHES)
CNT_GRADE = Counter(MET[s[0]]["grade"] for s in SUPPLIERS)
N_NONCONF = sum(1 for b in BATCHES if b["verdict"] != "合格")
GRAND = dict(
    batches=len(BATCHES), smp=sum(b["smp"] for b in BATCHES),
    cnt=sum(b["cnt"] for b in BATCHES), lot=sum(b["lot"] for b in BATCHES),
    amt=sum(D(b["lot"]) * SKU[b["sku"]]["price"] for b in BATCHES),
)
GRAND["defect_rate"] = D(GRAND["cnt"]) / D(GRAND["smp"])
GRAND["ppm"] = GRAND["defect_rate"] * D(1000000)
GRAND["pass_rate"] = D(CNT_VERDICT["合格"]) / D(96)
GRAND["reject_rate"] = D(CNT_VERDICT["拒收"]) / D(96)
GRAND["rework_rate"] = D(CNT_VERDICT["返工"]) / D(96)
GRAND["capa_total"] = len(CAPAS)
GRAND["capa_ontime"] = sum(c["ontime"] for c in CAPAS)
GRAND["capa_rate"] = D(GRAND["capa_ontime"]) / D(GRAND["capa_total"])

assert len(BATCHES) == 96 and len(SUPPLIERS) == 10
assert CNT_VERDICT["合格"] + CNT_VERDICT["返工"] + CNT_VERDICT["拒收"] == 96
assert N_NONCONF == len([c for c in CAPAS if c["kind"] == "来料批次"])
# 计数闭合：供应商批次数合计=96；供应商缺陷/抽样/金额合计=全局
assert sum(m["n"] for m in MET.values()) == 96
for key, gkey in [("smp","smp"),("cnt","cnt"),("lot","lot"),("amt","amt")]:
    assert sum(m[key] for m in MET.values()) == GRAND[gkey], (key,)
# 金额勾稽差=0（批次到货金额=供应商汇总=全局）
amt_batch = sum(D(b["lot"]) * SKU[b["sku"]]["price"] for b in BATCHES)
amt_sup = sum(MET[s[0]]["amt"] for s in SUPPLIERS)
assert amt_batch == amt_sup == GRAND["amt"]
# CAPA闭合：各供应商CAPA数合计=台账总数；按期+未按期=总数
assert sum(m["capa"]["total"] for m in MET.values()) == len(CAPAS)
assert sum(c["ontime"] for c in CAPAS) + sum(1 for c in CAPAS if not c["ontime"]) == len(CAPAS)
# 等级分布闭合=10
assert sum(CNT_GRADE.values()) == 10
# PPM/比率边界安全：距阈值最小余量断言
for s in SUPPLIERS:
    sid = s[0]; m = MET[sid]
    vals = [(float(m["pass_rate"]), GRADE_BANDS["pass_rate"], "pass"),
            (float(m["ppm"]), GRADE_BANDS["ppm"], "ppm"),
            (float(m["reject_rate"]), GRADE_BANDS["reject_rate"], "rej"),
            (float(m["capa"]["rate"]), GRADE_BANDS["capa_rate"], "capa")]
    for v, bd, tag in vals:
        for b in bd:
            margin = abs(v - b)
            assert margin > (50 if tag == "ppm" else 0.004), (sid, tag, v, b)
print("batches=96 suppliers=10 verdicts:", dict(CNT_VERDICT),
      "grades:", dict(CNT_GRADE), "nonconf:", N_NONCONF, "capas:", len(CAPAS))
print("grand: smp=", GRAND["smp"], "cnt=", GRAND["cnt"],
      "defect_rate=", float(GRAND["defect_rate"]), "ppm=", float(GRAND["ppm"]),
      "pass_rate=", float(GRAND["pass_rate"]), "reject_rate=", float(GRAND["reject_rate"]),
      "amt=", float(GRAND["amt"]), "capa_rate=", float(GRAND["capa_rate"]))
for s in SUPPLIERS:
    sid = s[0]; m = MET[sid]
    print(f'  {sid} {s[1][:10]} n={m["n"]} ok={m["ok"]} rw={m["rw"]} rj={m["rj"]} '
          f'ppm={float(m["ppm"]):.0f} pass={float(m["pass_rate"]):.4f} '
          f'rjrate={float(m["reject_rate"]):.4f} capa={m["capa"]["ontime"]}/{m["capa"]["total"]} '
          f'-> {m["grade"]}')

# ---------- workbook helpers ----------
HDR = PatternFill("solid", fgColor="1F4E78")
HF = Font(color="FFFFFF", bold=True, size=10)
TF = Font(bold=True, size=12, color="1F4E78")
NF = Font(italic=True, size=9, color="595959")
CACHE, EXPECT = {}, {}
NUM2, PCT6, INT, INTG = '0.00', '0.000000%', '#,##0', '0.000000'
PPM2 = '#,##0.00'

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

def sheet_table(wb,name,title,headers,rows,widths=None,fmts=None,notes=None,start=4):
    ws = wb.create_sheet(name) if wb.sheetnames != ["Sheet"] or wb.active is None or wb.active.title != "Sheet" else wb.active
    if ws.title == "Sheet": ws.title = name
    ws.cell(1,1,title).font = TF
    ws.merge_cells(start_row=1,start_column=1,end_row=1,end_column=len(headers))
    for j,h in enumerate(headers,1): put(ws,3,j,h,bold=True,fill=HDR)
    ws.row_dimensions[3].height = 32
    for i,row in enumerate(rows,start):
        for j,v in enumerate(row,1): put(ws,i,j,v,fmt=(fmts or {}).get(j))
    if widths: autowidth(ws,widths)
    if notes:
        for k,n in enumerate(notes,start+len(rows)):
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

# ============ 附件01：质量核算任务书与口径规则 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"核算任务书",f"{ENTITY} · 供应商质量指标核算任务书",["项目","内容"],[
 ["核算主体",f"{COMPANY}（品牌：{ENTITY}）供应链中心质量管理"],
 ["核算对象","10家纸尿裤/湿巾/洗护/辅食/喂养器具供应商2026Q4来料检验批次（共96批）"],
 ["核算性质","来料检验批次判定→质量指标计算→供应商质量等级评定→不合格批次清单与分级改善建议"],
 ["核算期间",f"{QUARTER}（2026-10-01至2026-12-31）"],["核算基准日",REPORT_DATE.isoformat()],
 ["输入材料","检验批号、PO、SKU、到货/抽样/合格数量、缺陷类型与缺陷数、AQL判定、微生物/重金属/包装完整性检测结果、返工批次、拒收批次、CAPA关闭证据"],
 ["输出物","供应商质量指标核算报告.xlsx（deliverables/）"],
 ["平台能力选项数量/顺序以领取时为准","领题后按form_extra.json索引核对"]],
 [30,110])
sheet_table(wb,"指标口径",f"{ENTITY} · 质量指标核算口径",["指标","口径定义","单位/精度"],[
 ["批次合格率","合格批次数÷检验批次总数","比率，保留6位小数"],
 ["缺陷率","Σ缺陷数÷Σ抽样数量","比率，保留6位小数"],
 ["PPM","缺陷率×1,000,000（按抽样口径缺陷率折算每百万件缺陷数）","数值，保留2位小数"],
 ["拒收率","拒收批次数÷检验批次总数","比率，保留6位小数"],
 ["CAPA按期关闭率","按期关闭CAPA数÷应关闭CAPA数；应关闭=要求关闭日≤核算基准日的CAPA；无CAPA供应商按100%","比率，保留6位小数"],
 ["到货金额","Σ（到货数量×SKU单价），单价取附件02","金额，保留2位小数"],
 ["批次判定","合格/返工/拒收三态互斥，按AQL与检测结果判定规则得出","—"],
 ["金额与精度","金额Decimal+ROUND_HALF_UP保留2位；比率保留6位小数","勾稽差必须为0"]],
 [18,72,40])
sheet_table(wb,"AQL判定口径",f"{ENTITY} · AQL判定口径（GB/T 2828.1简化口径）",["项目","规则","说明"],[
 ["抽样方案","按GB/T 2828.1一般检验水平II确定抽样数量","抽样数随到货批量分档，见附件03批次台账"],
 ["一般缺陷AQL上限","缺陷数÷抽样数量>1.50%判AQL不合格","临界值含等号不判不合格"],
 ["关键缺陷","缺陷类型=异物且缺陷数>0，任一检出即AQL不合格","关键缺陷不允许返工"],
 ["AQL判定取值","合格/不合格","为批次判定的输入之一，独立于实验室检测"],
 ["复核要求","AQL判定须可由缺陷数、抽样数、缺陷类型复算","交付物设AQL复核列，全部须一致"]],
 [18,60,60])
sheet_table(wb,"批次判定规则",f"{ENTITY} · 来料批次判定规则（优先级从高到低）",["判定","适用条件","处置含义"],[
 ["拒收","微生物检测=不合格 或 重金属检测=不合格","安全关键项目不合格，批次拒收不得返工"],
 ["拒收","AQL判定=不合格 且 缺陷类型∈{尺寸超差,功能不良,密封不良,装量不足,异物}","主要/关键缺陷超AQL，批次拒收"],
 ["返工","包装完整性检测=不合格","可重新包装后放行"],
 ["返工","AQL判定=不合格 且 缺陷类型∈{外观瑕疵,标签错误,包装破损}","次要缺陷超AQL，返工后放行"],
 ["合格","不满足以上任一条件","批次合格入库"]],
 [10,80,50])
sheet_table(wb,"缺陷类型分级",f"{ENTITY} · 缺陷类型与检测项目口径",["项目","取值","判定影响"],[
 ["缺陷类型","尺寸超差/功能不良/密封不良/装量不足/异物（拒收类）；外观瑕疵/标签错误/包装破损（返工类）；无","AQL不合格时按类分流拒收/返工"],
 ["微生物检测","合格/不合格/不适用","不合格→拒收；纸尿裤、喂养器具类目不适用"],
 ["重金属检测","合格/不合格","不合格→拒收；全类目适用"],
 ["包装完整性检测","合格/不合格","不合格→返工；全类目适用"],
 ["返工批次标记","0/1","处置记录：返工=1、拒收=1、合格=0；须与判定一致"],
 ["拒收批次标记","0/1","同上"]],
 [18,60,60])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["批次覆盖","10家供应商×Q4来料检验批次=96批","逐项判定=96行"],
 ["判定闭合","合格+返工+拒收=96","三态互斥合计=96"],
 ["供应商闭合","10家供应商全覆盖","批次数、缺陷数、抽样数、金额合计与全局一致"],
 ["CAPA闭合","来料批次CAPA=不合格批次数；供应商级CAPA按规则追加","台账CAPA总数=各供应商CAPA数合计"],
 ["勾稽","批次到货金额合计=供应商汇总=全局合计","金额勾稽差=0"],
 ["等级闭合","A/B/C/D四级互斥","合计=10家供应商"]],
 [18,56,44])
wb.save(os.path.join(ATT,"附件01_质量核算任务书与口径规则.xlsx"))

# ============ 附件02：供应商与SKU主数据 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"供应商主数据",f"{ENTITY} · 10家供应商主数据（{QUARTER}）",
 ["供应商ID","供应商名称","品类","联系人","合作起始年","准入状态"],
 [[s[0],s[1],s[2],s[3],2019+(i%5),"合格在册"] for i,s in enumerate(SUPPLIERS)],
 [12,30,12,12,14,12], notes=["品类覆盖纸尿裤/湿巾/洗护/辅食/喂养器具5类；合作起始年为首次供货年份，非本题计算口径。"])
sheet_table(wb,"SKU价格表",f"{ENTITY} · 20个SKU主数据与单价（到货金额分母）",
 ["SKU代码","SKU名称","品类","供应商ID","规格","单价(元/件)"],
 [[k,v["name"],v["cat"],v["sup"],
   {"纸尿裤":"整件","湿巾":"整包","洗护":"整瓶","辅食":"整盒","喂养器具":"整件"}[v["cat"]],
   f2(v["price"])] for k,v in SKU.items()],
 [12,30,12,12,10,14],{6:NUM2},
 ["单价为{QUARTER}采购合同价（元/件）；到货金额=到货数量×单价。"])
wb.save(os.path.join(ATT,"附件02_供应商与SKU主数据.xlsx"))

# ============ 附件03：来料检验批次台账 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
batch_rows=[]
for b in BATCHES:
    batch_rows.append([b["no"],b["po"],b["sup"],b["sku"],b["cat"],b["arr"],b["lot"],b["smp"],b["ok"],
                       b["dtype"],b["cnt"],b["aql"],b["micro"],b["heavy"],b["pack"],b["rework"],b["reject"]])
sheet_table(wb,"批次明细",f"{ENTITY} · {QUARTER}来料检验批次台账（96批）",
 ["检验批号","PO","供应商ID","SKU","品类","到货日期","到货数量","抽样数量","合格数","缺陷类型","缺陷数","AQL判定","微生物检测","重金属检测","包装完整性检测","返工批次","拒收批次"],
 batch_rows,[14,14,10,10,10,12,12,10,10,12,9,9,11,11,13,10,10],
 {6:"yyyy-mm-dd",7:INT,8:INT,9:INT,11:INT,16:INT,17:INT},
 ["合格数=抽样数量-缺陷数；AQL判定按附件01口径（缺陷率>1.50%或异物检出→不合格）；返工/拒收批次为处置记录标记。"])
sheet_table(wb,"口径说明",f"{ENTITY} · 批次台账口径",["字段","口径"],[
 ["检验批号","IQ-2026-XXXX，Q4来料检验批次唯一编号"],
 ["抽样数量","按GB/T 2828.1一般检验水平II随到货批量分档确定"],
 ["合格数","抽样中合格单位数=抽样数量-缺陷数"],
 ["缺陷类型","检验发现的缺陷类别；无缺陷批次记为'无'"],
 ["AQL判定","合格/不合格；判定口径见附件01"],
 ["微生物检测","合格/不合格/不适用；纸尿裤、喂养器具类目不适用"],
 ["重金属检测","合格/不合格；全类目适用"],
 ["包装完整性检测","合格/不合格；全类目适用"],
 ["返工批次/拒收批次","处置记录标记：返工=可返工后放行，拒收=拒收不得返工；合格批次两标记均为0"]],
 [18,100])
wb.save(os.path.join(ATT,"附件03_来料检验批次台账.xlsx"))

# ============ 附件04：CAPA台账 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
capa_rows=[]
for c in CAPAS:
    capa_rows.append([c["no"],c["sup"],c["kind"],c["ref"],c["topic"],c["issue"],c["due"],
                      c["actual"].isoformat() if c["actual"] else "",c["status"],c["ontime"]])
sheet_table(wb,"CAPA明细",f"{ENTITY} · {QUARTER}供应商CAPA台账（{len(CAPAS)}项）",
 ["CAPA编号","供应商ID","关联类型","关联检验批号","整改事项","发起日期","要求关闭日期","实际关闭日期","状态","按期标记"],
 capa_rows,[14,10,10,14,52,12,12,12,10,10],
 {6:"yyyy-mm-dd",7:"yyyy-mm-dd",8:"yyyy-mm-dd",10:INT},
 ["关联类型=来料批次的CAPA对应附件03不合格批次；关联类型=供应商的为供应商级整改CAPA。按期标记=1表示实际关闭日≤要求关闭日。"])
sheet_table(wb,"CAPA口径",f"{ENTITY} · CAPA管理口径",["项目","口径"],[
 ["CAPA触发","每个返工/拒收批次开1个来料批次CAPA；非合格批次≥2追加供应商质量体系整改CAPA；存在微生物/重金属不合格追加安全关键CAPA"],
 ["要求关闭日","来料批次CAPA：返工批次发起后10日、拒收批次发起后18日；供应商级CAPA发起后25日"],
 ["按期关闭","状态=已关闭且实际关闭日≤要求关闭日；逾期关闭与整改中均计为未按期"],
 ["按期关闭率","按期关闭CAPA数÷应关闭CAPA数；应关闭=要求关闭日≤核算基准日（本季全部到期）；无CAPA供应商按100%"],
 ["关闭证据","CAPA关闭须附检验复测报告与根因分析；整改中CAPA持续跟踪至下季度"]],
 [18,100])
wb.save(os.path.join(ATT,"附件04_CAPA台账.xlsx"))

# ============ 附件05：质量等级与改善规则矩阵 ============
wb = openpyxl.Workbook(); wb.remove(wb.active)
sheet_table(wb,"等级判定矩阵",f"{ENTITY} · 供应商质量等级判定矩阵（四项指标取最差档）",
 ["指标","A级(优秀)","B级(良好)","C级(需改进)","D级(严重不达标)"],
 [["批次合格率","≥98%","≥85%且<98%","≥70%且<85%","<70%"],
  ["缺陷PPM","≤2,000",">2,000且≤5,000",">5,000且≤10,000",">10,000"],
  ["拒收率","≤1%",">1%且≤12%",">12%且≤25%",">25%"],
  ["CAPA按期关闭率","≥95%","≥85%且<95%","≥70%且<85%","<70%"]],
 [16,22,22,22,22],
 notes=["质量等级=四项指标档位中的最差档；无CAPA供应商CAPA按期关闭率按100%计。"])
sheet_table(wb,"改善建议规则",f"{ENTITY} · 分级改善建议规则",["等级","建议方向","责任岗位","时限"],[
 ["A级","保持现行来料检验与年度审核频次，纳入优先供应商名录","供应链经理","年度复核"],
 ["B级","针对主要缺陷类型专项改善，复核PPM是否回落至2,000以下","供应商质量工程师","下季度复核"],
 ["C级","限期整改：提交整改计划、安全关键项目专项改善、抽样比例上调一档复验","供应商质量工程师+采购经理","30日整改/次季复验"],
 ["D级","启动供应商退出评估：暂停新PO、在库物料100%检验或退货、30日导入替代供应商","采购经理+质量总监","30日评估"]],
 [10,72,26,18])
sheet_table(wb,"不合格批次清单口径",f"{ENTITY} · 不合格批次清单输出口径",["项目","口径"],[
 ["清单范围","批次判定=返工或拒收的全部批次","逐批列示检验批号、PO、供应商、SKU、缺陷信息、判定、CAPA与整改建议"],
 ["整改建议分级","拒收+安全关键（微生物/重金属不合格）→一级：暂停该品类供货、15日根因分析；拒收+AQL主要缺陷→二级：整改后PQ检验合格方可恢复；返工→三级：返工方案+防再发措施"],
 ["CAPA关联","清单逐批关联CAPA编号与关闭状态","CAPA状态取自附件04台账"]],
 [18,90])
sheet_table(wb,"统计闭合口径",f"{ENTITY} · 统计闭合口径",["项目","口径","闭合要求"],[
 ["批次判定","96批=合格+返工+拒收","三态合计=96"],
 ["供应商指标","10家供应商指标行全覆盖","批次数合计=96，缺陷/抽样/金额合计与全局一致"],
 ["等级分布","A/B/C/D互斥","合计=10"],
 ["不合格清单","清单行数=返工批次数+拒收批次数","逐批可追溯"],
 ["CAPA","台账CAPA总数=来料批次CAPA+供应商级CAPA","各供应商CAPA数合计=台账总数"],
 ["勾稽","所有分项合计=合计，金额勾稽差=0","全链路闭合"]],
 [18,52,44])
wb.save(os.path.join(ATT,"附件05_质量等级与改善规则矩阵.xlsx"))
print("attachments saved")

# ============ deliverable：供应商质量指标核算报告 ============
NONCONF = [(i, b) for i, b in enumerate(BATCHES) if b["verdict"] != "合格"]
BATCH_CAPAS = [c for c in CAPAS if c["kind"] == "来料批次"]
assert len(NONCONF) == len(BATCH_CAPAS) == 12
DET = "'批次判定明细'"; SUPS = "'供应商质量指标'"; WD = "'计算底稿'"; CL = "'不合格批次清单'"

# ---- 计算底稿（公式唯一数据源：供应商表/SKU价格/批次CAPA对照/CAPA台账）----
wb = openpyxl.Workbook(); wb.remove(wb.active)
ws = wb.create_sheet("计算底稿")
ws.cell(1,1,f"{ENTITY} · {QUARTER}供应商质量指标核算计算底稿").font = TF
ws.merge_cells("A1:J1")
# 布局：说明行3、表头行4、数据5-14（供应商）；说明16、表头17、数据18-37（SKU）；
# 说明39、表头40、数据41-52（批次CAPA对照）；说明54、表头55、数据56-73（CAPA台账）
ws.cell(3,1,"供应商主数据（VLOOKUP名称唯一来源，数据区A5:B14）").font = HF
for j,h in enumerate(["供应商ID","供应商名称","品类","联系人"],1): put(ws,4,j,h,bold=True,fill=HDR)
for i,s in enumerate(SUPPLIERS):
    r = 5 + i
    for j,v in enumerate([s[0],s[1],s[2],s[3]],1): put(ws,r,j,v)
# 上述布局会使VLOOKUP范围变为A5:B14——统一用数据区A5:B14
ws.cell(16,1,"SKU价格表（VLOOKUP单价唯一来源，数据区A18:E37）").font = HF
for j,h in enumerate(["SKU代码","SKU名称","品类","供应商ID","单价(元/件)"],1): put(ws,17,j,h,bold=True,fill=HDR)
for i,s in enumerate(SKUS):
    r = 18 + i
    for j,v in enumerate([s[0],SKU[s[0]]["name"],SKU[s[0]]["cat"],SKU[s[0]]["sup"],f2(SKU[s[0]]["price"])],1):
        put(ws,r,j,v,fmt=NUM2 if j==5 else None)
ws.cell(39,1,"批次-CAPA对照（不合格批次→CAPA编号，数据区A41:B52）").font = HF
for j,h in enumerate(["检验批号","CAPA编号"],1): put(ws,40,j,h,bold=True,fill=HDR)
for i,c in enumerate(BATCH_CAPAS):
    r = 41 + i
    put(ws,r,1,c["ref"]); put(ws,r,2,c["no"])
ws.cell(54,1,"CAPA台账（供应商CAPA聚合唯一来源，数据区A56:J73）").font = HF
for j,h in enumerate(["CAPA编号","供应商ID","关联类型","关联检验批号","整改事项","发起日期","要求关闭日期","实际关闭日期","状态","按期标记"],1):
    put(ws,55,j,h,bold=True,fill=HDR)
for i,c in enumerate(CAPAS):
    r = 56 + i
    vals=[c["no"],c["sup"],c["kind"],c["ref"],c["topic"],c["issue"],c["due"],
          c["actual"],c["status"],c["ontime"]]
    fmts={6:"yyyy-mm-dd",7:"yyyy-mm-dd",8:"yyyy-mm-dd",10:INT}
    for j,v in enumerate(vals,1): put(ws,r,j,v,fmt=fmts.get(j))
notes=["口径：供应商主数据A5:B14为名称VLOOKUP唯一来源；SKU价格A18:E37为单价VLOOKUP唯一来源；",
 "批次-CAPA对照A41:B52仅含不合格批次；CAPA台账A56:J73为CAPA聚合唯一来源。",
 "判定口径、AQL口径、等级阈值见附件01/附件05；本表为复算公式唯一数据源。"]
for k,n in enumerate(notes,75):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=10)
autowidth(ws,[14,30,12,12,52,12,12,12,10,10]); wrap_all(ws,1); ws.freeze_panes="A4"

BCAP = {c["ref"]: c for c in BATCH_CAPAS}

# ---- 批次判定明细（96行，A..X）----
ws = wb.create_sheet("批次判定明细")
ws.cell(1,1,f"{ENTITY} · {QUARTER}来料检验批次判定明细（96批）").font = TF
ws.merge_cells("A1:X1")
DET_HEADERS = ["检验批号","PO","供应商ID","供应商名称","SKU","品类","到货日期","到货数量","抽样数量","合格数",
               "缺陷类型","缺陷数","缺陷率","AQL判定","微生物检测","重金属检测","包装完整性检测",
               "返工批次","拒收批次","批次判定","到货金额","CAPA编号","处置核对","复核核对"]
for j,h in enumerate(DET_HEADERS,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height = 34
VERDICT_F = ('=IF(OR(O{r}="不合格",P{r}="不合格"),"拒收",'
            'IF(AND(N{r}="不合格",OR(K{r}="尺寸超差",K{r}="功能不良",K{r}="密封不良",K{r}="装量不足",K{r}="异物")),"拒收",'
            'IF(OR(Q{r}="不合格",AND(N{r}="不合格",OR(K{r}="外观瑕疵",K{r}="标签错误",K{r}="包装破损"))),"返工","合格")))')
CHECK_F = ('=IF(AND(T{r}="合格",R{r}=0,S{r}=0),"一致",'
           'IF(AND(T{r}="返工",R{r}=1,S{r}=0),"一致",'
           'IF(AND(T{r}="拒收",S{r}=1,R{r}=0),"一致","不一致")))')
RECHECK_F = ('=IF(AND(J{r}+L{r}=I{r},'
             'IF(OR(AND(I{r}>0,L{r}/I{r}>0.015),AND(K{r}="异物",L{r}>0)),"不合格","合格")=N{r}),'
             '"一致","不一致")')
for i,b in enumerate(BATCHES):
    r = 4 + i
    put(ws,r,1,b["no"]); put(ws,r,2,b["po"]); put(ws,r,3,b["sup"])
    put(ws,r,4,(f"=VLOOKUP(C{r},{WD}!$A$5:$B$14,2,FALSE)", SUP[b["sup"]]["name"]))
    put(ws,r,5,b["sku"]); put(ws,r,6,b["cat"]); put(ws,r,7,b["arr"],fmt="yyyy-mm-dd")
    put(ws,r,8,b["lot"],fmt=INT); put(ws,r,9,b["smp"],fmt=INT); put(ws,r,10,b["ok"],fmt=INT)
    put(ws,r,11,b["dtype"]); put(ws,r,12,b["cnt"],fmt=INT)
    put(ws,r,13,(f"=IF(I{r}=0,0,L{r}/MAX(I{r},1))", float(D(b["cnt"])/D(b["smp"]))),fmt=PCT6)
    put(ws,r,14,b["aql"]); put(ws,r,15,b["micro"]); put(ws,r,16,b["heavy"]); put(ws,r,17,b["pack"])
    put(ws,r,18,b["rework"],fmt=INT); put(ws,r,19,b["reject"],fmt=INT)
    put(ws,r,20,(VERDICT_F.format(r=r), b["verdict"]))
    put(ws,r,21,(f"=H{r}*VLOOKUP(E{r},{WD}!$A$18:$E$37,5,FALSE)",
                  float(D(b["lot"])*SKU[b["sku"]]["price"])),fmt=NUM2)
    if b["verdict"] != "合格":
        put(ws,r,22,(f"=VLOOKUP(A{r},{WD}!$A$41:$B$52,2,FALSE)", BCAP[b["no"]]["no"]))
    else:
        put(ws,r,22,None)
    put(ws,r,23,(CHECK_F.format(r=r),"一致"))
    put(ws,r,24,(RECHECK_F.format(r=r),"一致"))
det_notes=["判定规则（优先级从高到低）：①微生物/重金属检测不合格→拒收；②AQL不合格且缺陷类型属拒收类→拒收；",
 "③包装完整性不合格或AQL不合格且缺陷类型属返工类→返工；④其余→合格。缺陷率=缺陷数÷抽样数量；",
 "AQL判定=缺陷率>1.50%或异物任一检出→不合格（附件01口径）；到货金额=到货数量×SKU单价（计算底稿VLOOKUP）。",
 "处置核对=判定与返工/拒收标记一致性；复核核对=合格数+缺陷数=抽样数且AQL判定可复算一致。"]
for k,n in enumerate(det_notes,101):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=24)
autowidth(ws,[14,14,10,26,10,10,12,11,10,9,11,8,10,9,11,11,14,9,9,9,13,14,9,9])
wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 供应商质量指标（10行，A..T）----
ws = wb.create_sheet("供应商质量指标")
ws.cell(1,1,f"{ENTITY} · {QUARTER}供应商质量指标（10家）").font = TF
ws.merge_cells("A1:T1")
SUP_HEADERS = ["供应商ID","供应商名称","品类","检验批次数","合格批次数","返工批次数","拒收批次数",
               "批次合格率","缺陷数合计","抽样数合计","缺陷率","缺陷PPM","到货数量合计","到货金额合计",
               "拒收率","CAPA应关闭数","CAPA按期关闭数","CAPA按期关闭率","质量等级","分级改善建议"]
for j,h in enumerate(SUP_HEADERS,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height = 34
GRADE_F = ('=IF(OR(H{r}<0.70,L{r}>10000,O{r}>0.25,R{r}<0.70),"D级",'
           'IF(OR(H{r}<0.85,L{r}>5000,O{r}>0.12,R{r}<0.85),"C级",'
           'IF(OR(H{r}<0.98,L{r}>2000,O{r}>0.01,R{r}<0.95),"B级","A级")))')
for i,s in enumerate(SUPPLIERS):
    sid = s[0]; m = MET[sid]; r = 4 + i
    put(ws,r,1,sid)
    put(ws,r,2,(f"=VLOOKUP(A{r},{WD}!$A$5:$B$14,2,FALSE)", SUP[sid]["name"]))
    put(ws,r,3,s[2])
    put(ws,r,4,(f"=COUNTIFS({DET}!$C$4:$C$99,$A{r})", m["n"]),fmt=INT)
    put(ws,r,5,(f"=COUNTIFS({DET}!$C$4:$C$99,$A{r},{DET}!$T$4:$T$99,\"合格\")", m["ok"]),fmt=INT)
    put(ws,r,6,(f"=COUNTIFS({DET}!$C$4:$C$99,$A{r},{DET}!$T$4:$T$99,\"返工\")", m["rw"]),fmt=INT)
    put(ws,r,7,(f"=COUNTIFS({DET}!$C$4:$C$99,$A{r},{DET}!$T$4:$T$99,\"拒收\")", m["rj"]),fmt=INT)
    put(ws,r,8,(f"=IF(D{r}=0,0,E{r}/MAX(D{r},1))", float(m["pass_rate"])),fmt=PCT6)
    put(ws,r,9,(f"=SUMIFS({DET}!$L$4:$L$99,{DET}!$C$4:$C$99,$A{r})", m["cnt"]),fmt=INT)
    put(ws,r,10,(f"=SUMIFS({DET}!$I$4:$I$99,{DET}!$C$4:$C$99,$A{r})", m["smp"]),fmt=INT)
    put(ws,r,11,(f"=IF(J{r}=0,0,I{r}/MAX(J{r},1))", float(m["defect_rate"])),fmt=PCT6)
    put(ws,r,12,(f"=K{r}*1000000", float(m["ppm"])),fmt=PPM2)
    put(ws,r,13,(f"=SUMIFS({DET}!$H$4:$H$99,{DET}!$C$4:$C$99,$A{r})", m["lot"]),fmt=INT)
    put(ws,r,14,(f"=SUMIFS({DET}!$U$4:$U$99,{DET}!$C$4:$C$99,$A{r})", f2(m["amt"])),fmt=NUM2)
    put(ws,r,15,(f"=IF(D{r}=0,0,G{r}/MAX(D{r},1))", float(m["reject_rate"])),fmt=PCT6)
    put(ws,r,16,(f"=COUNTIFS({WD}!$B$56:$B$73,$A{r})", m["capa"]["total"]),fmt=INT)
    put(ws,r,17,(f"=SUMIFS({WD}!$J$56:$J$73,{WD}!$B$56:$B$73,$A{r})", m["capa"]["ontime"]),fmt=INT)
    put(ws,r,18,(f"=IF(P{r}=0,1,Q{r}/MAX(P{r},1))", float(m["capa"]["rate"])),fmt=PCT6)
    put(ws,r,19,(GRADE_F.format(r=r), m["grade"]))
    put(ws,r,20,m["suggestion"])
sup_notes=["口径：批次合格率=合格批次÷检验批次数；缺陷率=Σ缺陷数÷Σ抽样数量；PPM=缺陷率×1,000,000；",
 "拒收率=拒收批次数÷检验批次数；CAPA应关闭数=台账中该供应商CAPA总数（本季全部要求关闭日≤核算基准日）；",
 "CAPA按期关闭率=按期关闭数÷应关闭数，无CAPA供应商按100%计；质量等级=四项指标档位取最差档（附件05矩阵）。"]
for k,n in enumerate(sup_notes,14):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=20)
autowidth(ws,[10,26,10,10,10,10,10,11,10,10,10,12,12,14,10,12,12,12,10,80])
wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 不合格批次清单（12行，A..M）----
def batch_advice(b):
    c = BCAP[b["no"]]
    base = (f'{b["no"]}｜{SUP[b["sup"]]["name"]}｜{b["sku"]}｜缺陷类型{b["dtype"]}、缺陷数{b["cnt"]}件/'
            f'抽样{smp_fmt(b["smp"])}件｜AQL判定{b["aql"]}｜批次判定{b["verdict"]}｜CAPA {c["no"]}（{c["status"]}）')
    if b["verdict"] == "返工":
        return base + "。三级整改：按返工方案处理并留存返工记录，提交防再发措施，下批次加严抽样复核。"
    if b["micro"] == "不合格" or b["heavy"] == "不合格":
        return base + "。一级整改：立即暂停该品类新批次放行，15日内提交根因分析与验证报告，安全关键项目复验合格后方可恢复供货。"
    return base + "。二级整改：批次拒收处理完毕，供应商提交整改计划，整改后经PQ检验合格方可恢复供货。"
def smp_fmt(x): return f"{x:,}"
ws = wb.create_sheet("不合格批次清单")
ws.cell(1,1,f"{ENTITY} · {QUARTER}不合格批次清单（返工+拒收共{len(NONCONF)}批）").font = TF
ws.merge_cells("A1:M1")
CL_HEADERS = ["检验批号","PO","供应商名称","SKU","品类","到货日期","缺陷类型","缺陷数","AQL判定","批次判定","CAPA编号","CAPA状态","整改建议"]
for j,h in enumerate(CL_HEADERS,1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height = 34
for k,(idx,b) in enumerate(NONCONF):
    r = 4 + k; dr = 4 + idx; c = BCAP[b["no"]]
    put(ws,r,1,(f"={DET}!A{dr}", b["no"]))
    put(ws,r,2,(f"={DET}!B{dr}", b["po"]))
    put(ws,r,3,(f"={DET}!D{dr}", SUP[b["sup"]]["name"]))
    put(ws,r,4,(f"={DET}!E{dr}", b["sku"]))
    put(ws,r,5,(f"={DET}!F{dr}", b["cat"]))
    put(ws,r,6,(f"={DET}!G{dr}", float(to_excel(b["arr"]))),fmt="yyyy-mm-dd")
    put(ws,r,7,(f"={DET}!K{dr}", b["dtype"]))
    put(ws,r,8,(f"={DET}!L{dr}", b["cnt"]),fmt=INT)
    put(ws,r,9,(f"={DET}!N{dr}", b["aql"]))
    put(ws,r,10,(f"={DET}!T{dr}", b["verdict"]))
    put(ws,r,11,(f"={DET}!V{dr}", c["no"]))
    put(ws,r,12,(f"=VLOOKUP(K{r},{WD}!$A$56:$J$73,9,FALSE)", c["status"]))
    put(ws,r,13,batch_advice(b))
cl_notes=["清单范围=批次判定为返工或拒收的全部批次（与批次判定明细一一对应）；CAPA状态取自计算底稿CAPA台账；",
 "整改建议分级：拒收+安全关键（微生物/重金属不合格）→一级；拒收+AQL主要缺陷→二级；返工→三级（附件05规则）。"]
for k,n in enumerate(cl_notes,17):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=13)
autowidth(ws,[14,14,26,10,10,12,11,8,9,9,14,10,90])
wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 核算结论总览 ----
ws = wb.create_sheet("核算结论总览")
ws.cell(1,1,f"{ENTITY} · {QUARTER}供应商质量指标核算结论总览").font = TF
ws.merge_cells("A1:C1")
ws.cell(3,1,"核算参数").font = HF
for j,h in enumerate(["参数","取值","说明"],1): put(ws,3,j,h,bold=True,fill=HDR)
ov_params = [
 ["核算基准日","2027-02-10","Q4检验完结且全部CAPA已到要求关闭日"],
 ["核算期间",f"{QUARTER}（2026-10-01至2026-12-31）","来料检验批次归属季度"],
 ["AQL一般缺陷上限","1.50%","缺陷数÷抽样数量>1.50%判AQL不合格；异物任一检出即不合格"],
 ["抽样依据","GB/T 2828.1一般检验水平II","抽样数随到货批量分档（200/315/500）"],
 ["到货金额口径","Σ到货数量×SKU单价","单价取计算底稿SKU价格表（附件02合同价）"],
 ["质量等级判定","四项指标取最差档","批次合格率/缺陷PPM/拒收率/CAPA按期关闭率（附件05矩阵）"],
]
for i,row in enumerate(ov_params):
    for j,v in enumerate(row,1): put(ws,4+i,j,v)
ws.cell(11,1,"核心指标").font = HF
for j,h in enumerate(["指标","数值","口径"],1): put(ws,11,j,h,bold=True,fill=HDR)
r = 12
def ometric(label, formula, expected, note, fmt=None):
    global r
    put(ws,r,1,label); put(ws,r,2,(formula,expected),fmt=fmt); put(ws,r,3,note); r += 1
ometric("供应商数", f"=COUNTA({SUPS}!$A$4:$A$13)", 10, "10家纸尿裤/湿巾/洗护/辅食/喂养器具供应商", INT)
row_total = r; ometric("检验批次总数", f"=COUNTA({DET}!$A$4:$A$99)", 96, "Q4来料检验批次", INT)
row_ok = r;    ometric("合格批次", f"=COUNTIF({DET}!$T$4:$T$99,\"合格\")", 84, "批次判定=合格", INT)
row_rw = r;    ometric("返工批次", f"=COUNTIF({DET}!$T$4:$T$99,\"返工\")", 6, "批次判定=返工", INT)
row_rj = r;    ometric("拒收批次", f"=COUNTIF({DET}!$T$4:$T$99,\"拒收\")", 6, "批次判定=拒收", INT)
ometric("不合格批次合计", f"=B{row_rw}+B{row_rj}", 12, "返工+拒收", INT)
row_pr = r;    ometric("批次合格率", f"=B{row_ok}/B{row_total}", float(GRAND["pass_rate"]), "合格批次÷检验批次总数", PCT6)
row_cnt = r;   ometric("缺陷数合计", f"=SUM({DET}!$L$4:$L$99)", GRAND["cnt"], "Σ缺陷数", INT)
row_smp = r;   ometric("抽样数合计", f"=SUM({DET}!$I$4:$I$99)", GRAND["smp"], "Σ抽样数量", INT)
row_dr = r;    ometric("整体缺陷率", f"=B{row_cnt}/B{row_smp}", float(GRAND["defect_rate"]), "Σ缺陷数÷Σ抽样数量", PCT6)
row_ppm = r;   ometric("整体缺陷PPM", f"=B{row_dr}*1000000", float(GRAND["ppm"]), "缺陷率×1,000,000", PPM2)
row_rr = r;    ometric("整体拒收率", f"=B{row_rj}/B{row_total}", float(GRAND["reject_rate"]), "拒收批次÷检验批次总数", PCT6)
row_lot = r;   ometric("到货数量合计", f"=SUM({DET}!$H$4:$H$99)", GRAND["lot"], "Σ到货数量", INT)
row_amt = r;   ometric("到货金额合计", f"=SUM({DET}!$U$4:$U$99)", f2(GRAND["amt"]), "Σ到货数量×SKU单价", NUM2)
row_ct = r;    ometric("CAPA总数", f"=COUNTA({WD}!$A$56:$A$73)", GRAND["capa_total"], "来料批次+供应商级CAPA", INT)
row_co = r;    ometric("CAPA按期关闭数", f"=SUM({WD}!$J$56:$J$73)", GRAND["capa_ontime"], "状态=已关闭且实际关闭日≤要求关闭日", INT)
row_cr = r;    ometric("CAPA按期关闭率", f"=B{row_co}/B{row_ct}", float(GRAND["capa_rate"]), "按期关闭数÷应关闭数", PCT6)
grade_rows = {}
for g in ["A级","B级","C级","D级"]:
    grade_rows[g] = r
    ometric(f"{g}供应商数", f"=COUNTIF({SUPS}!$S$4:$S$13,\"{g}\")", CNT_GRADE.get(g,0), f"质量等级={g}", INT)
row_gs = r; ometric("等级分布合计", f"=B{grade_rows['A级']}+B{grade_rows['B级']}+B{grade_rows['C级']}+B{grade_rows['D级']}", 10, "A/B/C/D互斥合计", INT)
row_cl = r;  ometric("不合格批次清单行数", f"=COUNTA({CL}!$A$4:$A$15)", len(NONCONF), "返工+拒收批次逐批列示", INT)
row_wc = r;  ometric("处置核对一致批次", f"=COUNTIF({DET}!$W$4:$W$99,\"一致\")", 96, "判定与处置标记一致", INT)
row_xc = r;  ometric("复核核对一致批次", f"=COUNTIF({DET}!$X$4:$X$99,\"一致\")", 96, "合格数勾稽+AQL可复算", INT)
concl = (f"核算结论：{QUARTER}共{GRAND['batches']}批来料检验，合格{CNT_VERDICT['合格']}批"
         f"（批次合格率{pct6(GRAND['pass_rate'])}）、返工{CNT_VERDICT['返工']}批、拒收{CNT_VERDICT['拒收']}批；"
         f"整体缺陷率{pct6(GRAND['defect_rate'])}、缺陷PPM {float(GRAND['ppm']):,.2f}、拒收率{pct6(GRAND['reject_rate'])}；"
         f"到货金额合计¥{float(GRAND['amt']):,.2f}；CAPA按期关闭率{pct6(GRAND['capa_rate'])}；"
         f"供应商质量等级分布：A级{CNT_GRADE.get('A级',0)}家、B级{CNT_GRADE.get('B级',0)}家、"
         f"C级{CNT_GRADE.get('C级',0)}家、D级{CNT_GRADE.get('D级',0)}家。分级改善建议见「供应商质量指标」表。")
ws.cell(r+1,1,concl).font = NF
ws.merge_cells(start_row=r+1,start_column=1,end_row=r+1,end_column=3)
autowidth(ws,[24,44,60]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- 统计与核验 ----
ws = wb.create_sheet("统计与核验")
ws.cell(1,1,f"{ENTITY} · {QUARTER}统计闭合与勾稽核验").font = TF
ws.merge_cells("A1:E1")
for j,h in enumerate(["核验项目","左值（公式）","右值","差异","结论"],1): put(ws,3,j,h,bold=True,fill=HDR)
ws.row_dimensions[3].height = 30
chk = 4
def check(label, lf, lexp, right, fmt=None, money_chk=False):
    global chk
    put(ws,chk,1,label)
    put(ws,chk,2,(lf,lexp),fmt=fmt)
    if isinstance(right, tuple):
        put(ws,chk,3,(right[0],right[1]),fmt=fmt)
    else:
        put(ws,chk,3,right,fmt=fmt)
    dform = f"=ROUND(B{chk}-C{chk},2)" if money_chk else f"=B{chk}-C{chk}"
    put(ws,chk,4,(dform,0),fmt=NUM2 if money_chk else INT)
    put(ws,chk,5,(f'=IF(ABS(D{chk})<0.005,"通过","不通过")',"通过"))
    chk += 1
check("批次总数闭合", f"=COUNTA({DET}!$A$4:$A$99)", 96, 96)
check("判定三态合计", f"=COUNTIF({DET}!$T$4:$T$99,\"合格\")+COUNTIF({DET}!$T$4:$T$99,\"返工\")+COUNTIF({DET}!$T$4:$T$99,\"拒收\")", 96, 96)
check("供应商批次数合计", f"=SUM({SUPS}!$D$4:$D$13)", 96, 96)
check("缺陷数合计一致", f"=SUM({DET}!$L$4:$L$99)", GRAND["cnt"], (f"=SUM({SUPS}!$I$4:$I$13)", GRAND["cnt"]))
check("抽样数合计一致", f"=SUM({DET}!$I$4:$I$99)", GRAND["smp"], (f"=SUM({SUPS}!$J$4:$J$13)", GRAND["smp"]))
check("到货金额合计一致", f"=SUM({DET}!$U$4:$U$99)", f2(GRAND["amt"]), (f"=SUM({SUPS}!$N$4:$N$13)", f2(GRAND["amt"])), NUM2, True)
check("等级分布合计", f"=COUNTIF({SUPS}!$S$4:$S$13,\"A级\")+COUNTIF({SUPS}!$S$4:$S$13,\"B级\")+COUNTIF({SUPS}!$S$4:$S$13,\"C级\")+COUNTIF({SUPS}!$S$4:$S$13,\"D级\")", 10, 10)
check("CAPA总数一致", f"=COUNTA({WD}!$A$56:$A$73)", GRAND["capa_total"], (f"=SUM({SUPS}!$P$4:$P$13)", GRAND["capa_total"]))
check("CAPA按期合计一致", f"=SUM({WD}!$J$56:$J$73)", GRAND["capa_ontime"], (f"=SUM({SUPS}!$Q$4:$Q$13)", GRAND["capa_ontime"]))
check("不合格清单行数", f"=COUNTA({CL}!$A$4:$A$15)", len(NONCONF),
      (f"=COUNTIF({DET}!$T$4:$T$99,\"返工\")+COUNTIF({DET}!$T$4:$T$99,\"拒收\")", len(NONCONF)))
check("处置核对全一致", f"=COUNTIF({DET}!$W$4:$W$99,\"一致\")", 96, 96)
check("复核核对全一致", f"=COUNTIF({DET}!$X$4:$X$99,\"一致\")", 96, 96)
chk_notes=["差异=左值-右值；金额差异按分位四舍五入至分；全部核验项结论应为「通过」，差异=0。",
 "勾稽链：批次明细→供应商指标→不合格清单→CAPA台账，全链路合计一致。"]
for k,n in enumerate(chk_notes,chk+1):
    ws.cell(k,1,n).font = NF; ws.merge_cells(start_row=k,start_column=1,end_row=k,end_column=5)
autowidth(ws,[26,60,60,12,10]); wrap_all(ws,1); ws.freeze_panes="A4"

# ---- sheet顺序：计算底稿放最后 ----
order = ["核算结论总览","批次判定明细","供应商质量指标","不合格批次清单","统计与核验","计算底稿"]
wb._sheets = [wb[n] for n in order]
err = validate_formula_semantics(wb)
del_path = os.path.join(DEL, "供应商质量指标核算报告.xlsx")
save_cached(wb, del_path)
print("deliverable saved:", del_path, "| formula cells:", len(EXPECT), "| max_err:", err)

# ============ spec.json / stats.json / 禁词扫描 ============
SKILL_DESC = ("供应商绩效与退出工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，"
 "覆盖供应商绩效指标核算、风险识别、考核评级、整改与退出决策的全周期管理。")
ROLES_TXT = "质量工程师、供应商质量工程师、供应链经理、采购专员、供应商管理专员"
ABILITY_TXT = ("来料检验批次判定 ||| 质量指标计算（合格率/缺陷率/PPM/CAPA） ||| "
 "供应商质量等级评定 ||| 不合格批次清单输出 ||| 分级改善建议 [4/6]")
PROMPT = (
 "你是棉朵BloomBaby质量与供应链条线的供应商质量工程师。棉朵（上海）母婴科技有限公司2026年Q4对10家纸尿裤、"
 "湿巾、洗护、辅食、喂养器具供应商的96个来料检验批次开展质量指标核算，输出《供应商质量指标核算报告.xlsx》，"
 "供季度供应商质量评审、等级评定与整改/退出决策使用。\n\n"
 "现提供5份附件：\n"
 "- 附件01《质量核算任务书与口径规则》：核算主体、核算期间、批次合格率/缺陷率/PPM/拒收率/CAPA按期关闭率/"
 "到货金额口径、AQL判定口径、批次判定规则、统计闭合口径；\n"
 "- 附件02《供应商与SKU主数据》：10家供应商ID/名称/品类/联系人与20个SKU名称/规格/单价；\n"
 "- 附件03《Q4来料检验批次台账》：96批的检验批号、PO、SKU、品类、到货日期、到货/抽样/合格数量、缺陷类型"
 "与缺陷数、AQL判定、微生物/重金属/包装完整性检测结果、返工批次与拒收批次标记；\n"
 "- 附件04《CAPA台账》：18项CAPA的编号、供应商、关联类型（来料批次/供应商）、关联检验批号、整改事项、"
 "发起/要求关闭/实际关闭日期、状态与按期标记；\n"
 "- 附件05《质量等级与改善规则矩阵》：供应商质量等级A/B/C/D判定矩阵（四项指标阈值）、分级改善建议规则、"
 "不合格批次清单口径与统计闭合口径。\n\n"
 "请按附件01口径判定每个来料批次（合格/返工/拒收），按供应商汇总批次合格率、缺陷率、PPM、拒收率、"
 "CAPA按期关闭率与到货金额，按附件05矩阵评定10家供应商质量等级，输出不合格批次清单与分级改善建议，"
 "形成可复算、可审计的核算报告。")
STEPS = [
 "口径与判定：按附件01判定规则对96批逐批判定——微生物/重金属检测不合格→拒收；AQL不合格且缺陷类型属拒收类"
 "（尺寸超差/功能不良/密封不良/装量不足/异物）→拒收；包装完整性不合格或AQL不合格且缺陷类型属返工类"
 "（外观瑕疵/标签错误/包装破损）→返工；其余→合格，校验合格84+返工6+拒收6=96。",
 "批次复算：在批次判定明细逐行实算缺陷率（缺陷数÷抽样数量）、到货金额（到货数量×SKU单价VLOOKUP）、"
 "CAPA编号映射，以及处置核对与AQL复核核对。",
 "指标核算：按供应商汇总检验批次数、合格/返工/拒收批次数、Σ缺陷数、Σ抽样数量、Σ到货数量与Σ到货金额，"
 "计算批次合格率、缺陷率、PPM、拒收率、CAPA应关闭数、按期关闭数与按期关闭率。",
 "等级评定：按附件05矩阵对10家供应商以批次合格率、缺陷PPM、拒收率、CAPA按期关闭率四项指标取最差档，"
 "评A/B/C/D级。",
 "清单输出：生成不合格批次清单12批（返工6+拒收6），逐批关联CAPA编号与状态并按安全关键/AQL主要缺陷/返工"
 "分级给出整改建议；供应商质量指标表输出10条分级改善建议。",
 "核验闭合：统计与核验页校验批次总数96、判定三态合计、供应商批次/缺陷/抽样/金额合计、等级合计10、"
 "清单行数12、CAPA合计18与勾稽差=0。",
]
GOLDEN = (
 "已完成棉朵BloomBaby 2026 Q4供应商质量指标核算，输出《供应商质量指标核算报告.xlsx》（6个工作表）。\n\n"
 "批次判定：96个来料检验批次中合格84批（批次合格率87.500000%）、返工6批、拒收6批，"
 "不合格批次12批全部关联CAPA。\n\n"
 "核心指标：整体缺陷率0.376118%（缺陷103件/抽样27,385件）、缺陷PPM 3,761.18、拒收率6.250000%、"
 "到货金额合计¥12,368,277.75；CAPA共18项、按期关闭12项、按期关闭率66.666667%。\n\n"
 "供应商质量等级：A级3家（SUP-01苏州恒丰纸业、SUP-03广州澄泓日化、SUP-09宁波安儿塑胶）、"
 "B级4家（SUP-02绍兴洁丰、SUP-05上海美源、SUP-07山东鲁粮、SUP-10佛山恒益）、"
 "C级2家（SUP-04重庆绿源、SUP-08广东溯源）、D级1家（SUP-06天津康护）。\n\n"
 "重点提示：SUP-06天津康护日化批次合格率仅60.000000%、拒收率30.000000%、缺陷PPM 13,500.00、"
 "CAPA按期关闭率33.333333%，建议立即启动供应商退出评估、暂停新PO并对在库物料执行100%检验或退货；"
 "SUP-04重庆绿源与SUP-08广东溯源为C级需限期整改并上调抽样复验；不合格批次清单12批已逐批给出"
 "一级（安全关键）/二级（拒收）/三级（返工）整改建议。")
LONG1 = (
 "本题需要5份附件，因为供应商质量指标核算不是单表对比。附件01固化核算主体、核算期间、批次合格率/"
 "缺陷率/PPM/拒收率/CAPA按期关闭率/到货金额口径、AQL判定口径、批次判定规则与统计闭合口径，是全部指标"
 "与判定的唯一规则源；附件02提供10家供应商主数据与20个SKU单价，是供应商维度聚合与到货金额分母的基准；"
 "附件03提供96个来料检验批次的检验批号、PO、SKU、数量、缺陷、AQL判定与三项检测结果、返工/拒收标记，"
 "是逐批复算的唯一事实来源；附件04提供18项CAPA的关联类型、关联检验批号、日期与状态，是CAPA按期关闭率"
 "与不合格批次清单关联的唯一来源；附件05提供质量等级A/B/C/D判定矩阵、分级改善建议规则与清单口径，是"
 "等级评定与整改建议的判定依据。缺任一附件，批次判定、指标核算、等级评定、清单输出或整改建议均不能"
 "唯一复算。")
LONG2 = (
 "交付物含6张工作表：核算结论总览给出核算参数、全部汇总指标与核算结论；批次判定明细保留96批的输入字段"
 "与缺陷率、批次判定、到货金额、CAPA编号、处置核对、复核核对等计算列，是全部指标的唯一计算底稿；"
 "供应商质量指标按10家供应商汇总批次数、合格/返工/拒收数、缺陷率、PPM、金额、CAPA与等级判定及分级"
 "改善建议；不合格批次清单输出12批不合格批次的判定、CAPA关联与分级整改建议；统计与核验说明校验批次"
 "总数、判定合计、供应商汇总、等级合计、清单行数、CAPA合计与金额勾稽差=0；计算底稿保存供应商主数据、"
 "SKU价格、批次-CAPA对照与CAPA台账四类公式唯一数据源。该底稿是季度供应商质量评审与整改/退出决策的执行"
 "依据，压缩会丢失证据链。")
QUALIFICATION = (
 "8年母婴零售供应商质量管理与来料检验经验，主导过季度供应商质量指标核算与等级评定闭环；熟悉来料检验"
 "批次判定（AQL抽样判定、微生物/重金属/包装完整性检测分流、返工/拒收处置）、批次合格率/缺陷率/PPM/"
 "拒收率核算、CAPA按期关闭率统计、供应商质量等级A/B/C/D评定与不合格批次清单输出；能够把检验批次台账、"
 "CAPA台账、SKU价格与规则矩阵转化为可审计、可复算的供应商质量指标核算报告。")
RUBRICS = [
 ["批次判定规则与三态分流","96批逐批判定合格/返工/拒收，合格84、返工6、拒收6，合计=96","判定按优先级：微生物/重金属不合格→拒收；AQL不合格且缺陷属拒收类（尺寸超差/功能不良/密封不良/装量不足/异物）→拒收；包装完整性不合格或AQL不合格且缺陷属返工类（外观瑕疵/标签错误/包装破损）→返工；其余→合格","附件01批次判定规则、附件03批次台账、批次判定明细批次判定列","合格84/返工6/拒收6，容差0；三态合计=96","判定顺序可调整实现但结果必须一致；AQL判定须可由缺陷数/抽样数/缺陷类型复算","把微生物/重金属不合格批次判为返工或合格、AQL口径用错阈值、三态合计不闭合"],
 ["批次判定明细公式完整性","96行含缺陷率、批次判定、到货金额、CAPA编号、处置核对、复核核对等计算列且为真实公式","每批须能独立复算缺陷率与判定；到货金额=到货数量×SKU单价（VLOOKUP）；处置核对=判定与返工/拒收标记一致；复核核对=合格数+缺陷数=抽样数且AQL可复算","批次判定明细工作表、计算底稿","96行全覆盖；处置核对/复核核对全部=一致","列名与顺序可不同，计算逻辑与勾稽关系必须等价","台账缺计算列、用硬编码替代公式、判定公式与附件01规则不一致"],
 ["质量指标计算正确性","批次合格率=87.500000%、整体缺陷率=0.376118%、缺陷PPM=3,761.18、拒收率=6.250000%、到货金额合计=¥12,368,277.75","批次合格率=合格批次÷96；缺陷率=Σ缺陷数103÷Σ抽样数27,385；PPM=缺陷率×1,000,000；拒收率=拒收批次÷96；金额=Σ到货数量×SKU单价","核算结论总览、供应商质量指标、批次判定明细","合格率87.5%、缺陷率0.376118%、PPM 3761.18、拒收率6.25%、金额12,368,277.75，容差±0.05pp/±0.01ppm/±0.01元","比率保留6位小数、金额保留2位；分母口径界定一致则数值吻合","分母误用批次数替代抽样数算缺陷率、PPM未乘1,000,000、金额漏乘单价或用错SKU价格"],
 ["CAPA按期关闭率核算","CAPA总数18项、按期关闭12项、按期关闭率=66.666667%；无CAPA供应商按100%计","应关闭=要求关闭日≤核算基准日2027-02-10的CAPA（本季全部到期）；按期=状态已关闭且实际关闭日≤要求关闭日；逾期关闭与整改中均计未按期","附件04 CAPA台账、计算底稿CAPA台账、供应商质量指标CAPA列","CAPA 18/按期12/率66.666667%，容差±0.05pp","应关闭口径可按到期日过滤实现；无CAPA按100%为约定口径","把整改中CAPA计为按期、分母漏计逾期CAPA、无CAPA供应商误算0%"],
 ["供应商质量等级评定","按附件05矩阵四项指标取最差档：A级3家（SUP-01/SUP-03/SUP-09）、B级4家（SUP-02/SUP-05/SUP-07/SUP-10）、C级2家（SUP-04/SUP-08）、D级1家（SUP-06）","等级=批次合格率、缺陷PPM、拒收率、CAPA按期关闭率四项档位中的最差档；须引用规则矩阵阈值而非自定标准","供应商质量指标等级列、附件05等级判定矩阵","等级分布A3/B4/C2/D1；单家判定准确","边界实现可不同（嵌套IF/查表），判定结果须一致；临界值含等号归优档","自定义阈值、漏判CAPA维度、等级与指标不匹配（如SUP-06高缺陷被评B级）"],
 ["不合格批次清单输出","输出不合格批次清单12批（返工6+拒收6），含检验批号、PO、供应商、SKU、品类、日期、缺陷信息、判定、CAPA编号/状态与整改建议","清单仅含批次判定=返工或拒收的批次；逐批关联CAPA编号与状态；整改建议按一级（拒收+安全关键）/二级（拒收+AQL主要缺陷）/三级（返工）分级","不合格批次清单工作表、附件04 CAPA台账","清单12行，与返工+拒收批次一一对应","字段可增删但须覆盖追溯与整改所需信息","清单数量与汇总不符、混入合格批次、CAPA关联错误或缺状态"],
 ["分级改善建议质量","10家供应商分级改善建议与等级匹配：D级（SUP-06）建议退出评估+暂停新PO+100%检验；C级（SUP-04/SUP-08）限期整改+安全关键专项+抽样上调；B级专项改善；A级保持并纳入优先名录","建议须引用各供应商实际指标短板（如SUP-06拒收率30%、PPM 13,500、CAPA按期33.33%）并给出处置方向与时限","供应商质量指标分级改善建议列、附件05改善建议规则","10条建议齐全且等级-方向匹配","措辞可不同，触发判定与处置方向须符合规则矩阵","建议与等级不匹配（D级未给退出建议）、空泛套话无指标引用、时限缺失"],
 ["AQL判定与检测结果分流复核","AQL判定可由缺陷数÷抽样数>1.50%或异物检出复算一致；微生物/重金属不合格→拒收、包装完整性不合格→返工的分流正确","复核核对列全部=一致；检测结果（合格/不合格/不适用）按类目正确适用（纸尿裤/喂养器具微生物不适用）","批次判定明细复核核对列、附件01 AQL与判定规则","复核核对96批全部一致","AQL临界含等号不判不合格；不适用检测不参与判定","只看AQL不看实验室检测、微生物不适用类目误判不合格、复核核对大量不一致"],
 ["供应商级指标勾稽","供应商质量指标表10行：批次数合计=96、缺陷数/抽样数/到货数量/金额合计与批次明细全局一致、等级合计=10","各供应商行须可加总至全局；CAPA应关闭数合计=台账18、按期合计=12","供应商质量指标、统计与核验、批次判定明细","批次数合计96、金额合计12,368,277.75、勾稽差=0","汇总顺序可不同，合计关系必须成立","供应商行缺项、合计与明细不符、CAPA按供应商聚合错误"],
 ["统计核验与公式可复算性","统计与核验页12项核验全部=通过、差异=0；全部关键结论为真实公式且带OOXML缓存值可离线复算","每批缺陷率/判定/金额可独立复算；分项合计=合计；等级A+B+C+D=10；清单行数=返工+拒收=12","统计与核验工作表、全部公式单元格","勾稽差=0；关键汇总数与明细一致","核验项可增补，闭合关系必须成立","结论为静态数字不可复算、勾稽差非0、公式无缓存值无法离线显示结果"],
]
ATTACH_LIST = "；".join(f"附件0{i}_{n}.xlsx" for i,n in enumerate(
 ["质量核算任务书与口径规则","供应商与SKU主数据","来料检验批次台账",
  "CAPA台账","质量等级与改善规则矩阵"],1))
DELIVERABLE = "供应商质量指标核算报告.xlsx"
spec = {
 "tid": TID, "s2": "供应商绩效与退出工作流", "s3": "计算供应商质量指标",
 "industry": "零售电商", "meta_hit": True,
 "skill_desc": SKILL_DESC, "roles": ROLES_TXT, "ability": ABILITY_TXT,
 "ability_options": "", "ability_pick": [],
 "qualification": QUALIFICATION, "prompt": PROMPT,
 "attach_list": ATTACH_LIST, "long_attach1": LONG1, "long_attach2": LONG2,
 "steps": STEPS, "golden": GOLDEN, "deliverable": DELIVERABLE,
 "rubrics": RUBRICS, "online": False, "difficulty": "high", "position": "供应商质量工程师",
 "nickname": "Pray", "feishu": "13680382537",
}
with open(os.path.join(HERE,"spec.json"),"w",encoding="utf-8") as fo:
    json.dump(spec,fo,ensure_ascii=False,indent=1)

# stats.json
stats = {
 "tid": TID, "entity": ENTITY, "company": COMPANY, "quarter": QUARTER,
 "report_date": REPORT_DATE.isoformat(),
 "batches": GRAND["batches"], "suppliers": len(SUPPLIERS),
 "verdicts": dict(CNT_VERDICT), "nonconf_batches": N_NONCONF, "capas": GRAND["capa_total"],
 "grades": dict(CNT_GRADE),
 "grand_smp": GRAND["smp"], "grand_cnt": GRAND["cnt"], "grand_lot": GRAND["lot"],
 "grand_amt": float(GRAND["amt"]),
 "defect_rate": float(GRAND["defect_rate"]), "ppm": float(GRAND["ppm"]),
 "pass_rate": float(GRAND["pass_rate"]), "reject_rate": float(GRAND["reject_rate"]),
 "rework_rate": float(GRAND["rework_rate"]),
 "capa_ontime": GRAND["capa_ontime"], "capa_rate": float(GRAND["capa_rate"]),
 "per_supplier": [{"id": s[0], "name": SUP[s[0]]["name"], "cat": SUP[s[0]]["cat"],
   "batches": MET[s[0]]["n"], "ok": MET[s[0]]["ok"], "rework": MET[s[0]]["rw"],
   "reject": MET[s[0]]["rj"], "smp": MET[s[0]]["smp"], "cnt": MET[s[0]]["cnt"],
   "lot": MET[s[0]]["lot"], "amt": float(MET[s[0]]["amt"]),
   "pass_rate": float(MET[s[0]]["pass_rate"]),
   "defect_rate": float(MET[s[0]]["defect_rate"]), "ppm": float(MET[s[0]]["ppm"]),
   "reject_rate": float(MET[s[0]]["reject_rate"]),
   "capa_total": MET[s[0]]["capa"]["total"], "capa_ontime": MET[s[0]]["capa"]["ontime"],
   "capa_rate": float(MET[s[0]]["capa"]["rate"]), "grade": MET[s[0]]["grade"]}
  for s in SUPPLIERS],
 "nonconf_detail": [{"no": b["no"], "sup": b["sup"], "sku": b["sku"], "verdict": b["verdict"],
   "dtype": b["dtype"], "cnt": b["cnt"], "smp": b["smp"],
   "capa": BCAP[b["no"]]["no"], "capa_status": BCAP[b["no"]]["status"],
   "advice_level": ("三级" if b["verdict"] == "返工" else
     ("一级" if (b["micro"] == "不合格" or b["heavy"] == "不合格") else "二级"))}
  for _, b in NONCONF],
 "thresholds": {"aql_limit": float(AQL_LIMIT),
   "grade_bands": {k: list(v) for k, v in GRADE_BANDS.items()}},
 "attachments": sorted(os.listdir(ATT)), "deliverable": DELIVERABLE,
 "formula_semantics_max_error": err,
}
with open(os.path.join(HERE,"stats.json"),"w",encoding="utf-8") as fo:
    json.dump(stats,fo,ensure_ascii=False,indent=1)

# ---- 断言与禁词扫描 ----
assert len(os.listdir(ATT)) == 5 and all(f.endswith(".xlsx") for f in os.listdir(ATT))
assert len([f for f in os.listdir(DEL) if f.endswith(".xlsx")]) == 1
assert spec["ability"].count("[4/6]") == 1
assert spec["ability"] == ABILITY_TXT
assert len(RUBRICS) == 10 and all(len(r) == 7 for r in RUBRICS)

def scan_file(path):
    hits = []
    if path.endswith(".xlsx"):
        with zipfile.ZipFile(path) as z:
            for n in z.namelist():
                if n.endswith(".xml") or n.endswith(".rels"):
                    try: txt = z.read(n).decode("utf-8", "ignore")
                    except Exception: continue
                    for tok in BANNED_TOKENS:
                        if tok in txt: hits.append((os.path.basename(path), n, tok))
    else:
        txt = open(path, encoding="utf-8", errors="ignore").read()
        for tok in BANNED_TOKENS:
            if tok in txt: hits.append((os.path.basename(path), "-", tok))
    return hits

all_hits = []
for f in os.listdir(ATT): all_hits += scan_file(os.path.join(ATT, f))
for f in os.listdir(DEL): all_hits += scan_file(os.path.join(DEL, f))
all_hits += scan_file(os.path.join(HERE, "spec.json"))
all_hits += scan_file(os.path.join(HERE, "stats.json"))
assert not all_hits, f"banned tokens found: {all_hits[:10]}"
print("ALL OK: batches=96 verdicts=", dict(CNT_VERDICT), "grades=", dict(CNT_GRADE),
      "capas=", len(CAPAS), "banned_scan=clean")
