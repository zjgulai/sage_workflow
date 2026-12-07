#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037528410394404 内容选题与排期工作流 > 筛选内容选题方向（P1，meta_hit=true）
场景：棉朵BloomBaby双11大促内容方向筛选。四渠道（小红书/抖音/视频号/公众号）36条候选选题，
五内容方向（科普教育/带货种草/促销预热/直播切片/节后复购），五道门禁（合规红线/渠道形式适配/
人群适配/大促时效窗口/排期可行）+ 四维评分分档 + 内容方向占比约束调和。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有关键数字由本脚本从生成的明细重算写入 stats.json，不硬编码。
"""
import json
import os
import sys
from collections import Counter, defaultdict

sys.dont_write_bytecode = True
import openpyxl  # noqa: E402

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
from xlsx_common import style_header, autowidth, wrap_all, write_title  # noqa: E402

TID = "7709037528410394404"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

BRAND = "棉朵BloomBaby"
BASE_DATE = "2025-10-12"          # 筛选基准日（双11大促启动前）
AUDIT_DAYS = 5                    # 平台审核期（天）

# ---------------- 常量 ----------------
DIRECTIONS = {
    "KE": "科普教育", "DH": "带货种草", "YQ": "促销预热", "ZB": "直播切片", "FH": "节后复购",
}
# GT-04 方向×允许上线窗口（含首尾，YYYY-MM-DD）
DIR_WINDOW = {
    "KE": ("2025-10-12", "2025-12-15"),   # 常青科普，基准日起全程
    "YQ": ("2025-10-20", "2025-11-07"),   # 仅预热期
    "DH": ("2025-11-08", "2025-11-30"),   # 爆发期+返场期
    "ZB": ("2025-11-08", "2025-11-30"),   # 爆发期+返场期（须在直播后切片）
    "FH": ("2025-11-16", "2025-12-15"),   # 返场期后半+复购延伸期
}
# 大促日历阶段（S3 时效契合分用）
PHASES = [
    ("P0", "大促前蓄水期", "2025-10-12", "2025-10-19"),
    ("P1", "预热期", "2025-10-20", "2025-11-07"),
    ("P2", "爆发期", "2025-11-08", "2025-11-13"),
    ("P3", "返场期", "2025-11-14", "2025-11-30"),
    ("P4", "复购延伸期", "2025-12-01", "2025-12-15"),
]
# SC-008 时效契合分：方向×阶段
S3_TABLE = {
    "KE": {"P0": 4, "P1": 4, "P2": 5, "P3": 4, "P4": 3},
    "YQ": {"P1": 5},
    "DH": {"P2": 5, "P3": 4},
    "ZB": {"P2": 5, "P3": 4},
    "FH": {"P3": 4, "P4": 5},
}
CHANNELS = {
    "XHS": "小红书", "DY": "抖音", "SPH": "视频号", "GZH": "公众号",
}
ALLOWED_FORMS = {
    "XHS": {"图文笔记", "短视频脚本", "合集笔记", "直播预热图文"},
    "DY": {"短视频脚本", "直播切片脚本", "直播预热视频", "达人合作brief"},
    "SPH": {"短视频脚本", "直播切片", "图文动态", "直播预热视频"},
    "GZH": {"图文推送", "H5活动页", "菜单栏专题", "模板消息推送"},
}
# QR 占比带（min,max），作用于主选名单
QUOTA = {
    "KE": (0.40, 0.70), "DH": (0.0, 0.30), "YQ": (0.10, 0.25),
    "ZB": (0.10, 0.20), "FH": (0.05, 0.15),
}
QUOTA_ORDER = ["DH", "YQ", "ZB", "KE", "FH"]   # 调和固定方向序
# 产能上限：渠道×阶段 可发布条数（附件05）
CAPACITY = {
    "XHS": {"P0": 2, "P1": 2, "P2": 3, "P3": 3, "P4": 2},
    "DY":  {"P0": 2, "P1": 3, "P2": 6, "P3": 4, "P4": 2},
    "SPH": {"P0": 1, "P1": 2, "P2": 3, "P3": 3, "P4": 2},
    "GZH": {"P0": 1, "P1": 2, "P2": 3, "P3": 3, "P4": 4},
}

# ---------------- 候选选题池（36条） ----------------
# (选题ID, 名称, 渠道, 内容形式, 内容方向, 品类, 目标人群, 提案部门, 上线日期, 制作周期天,
#  成本元, 热度指数, 竞品量, 关键卖点与宣称)
TOPICS = [
    # ---- XHS 小红书 ----
    ("T-01", "纸尿裤尺码怎么看？按体重对照表", "XHS", "图文笔记", "KE", "纸尿裤", "0-3岁宝宝家长", "品牌内容部", "2025-10-22", 5, 600, 750, 380, "按体重/月龄选码对照表，避免买大买小"),
    ("T-02", "配方奶粉段数怎么选？新手爸妈避坑指南", "XHS", "图文笔记", "KE", "奶粉", "孕产妇/新生儿家庭", "品牌内容部", "2025-10-25", 6, 800, 640, 290, "一段二段三段适用月龄与喂养量说明"),
    ("T-03", "洗护成分党：氨基酸vs皂基怎么选", "XHS", "图文笔记", "KE", "洗护", "0-3岁宝宝家长", "社媒运营组", "2025-11-05", 5, 700, 540, 160, "表活体系对比与适用肤质说明"),
    ("T-04", "双11囤货清单：纸尿裤组合装怎么选", "XHS", "合集笔记", "DH", "纸尿裤", "0-3岁宝宝家长", "品牌内容部", "2025-11-10", 7, 1200, 850, 420, "日用+夜用+拉拉裤组合装，附购物链接"),
    ("T-05", "纸尿裤能治疗红屁屁，敏感肌专用", "XHS", "图文笔记", "DH", "纸尿裤", "0-3岁宝宝家长", "社媒运营组", "2025-11-10", 5, 500, 880, 150, "宣称纸尿裤可治疗红屁屁、修护湿疹肌"),
    ("T-06", "双11预热种草：婴儿车好物提前看", "XHS", "图文笔记", "DH", "出行装备", "新手爸妈", "品牌内容部", "2025-10-26", 6, 1000, 610, 190, "一键折叠婴儿车提前种草"),
    ("T-07", "双11会员日福利提前剧透", "XHS", "直播预热图文", "YQ", "全品类", "宝妈人群", "会员运营组", "2025-11-01", 3, 300, 640, 90, "会员日满减券11-08开抢"),
    ("T-08", "双11预售开启倒计时海报", "XHS", "图文笔记", "YQ", "全品类", "宝妈人群", "社媒运营组", "2025-10-27", 3, 280, 680, 95, "预售时间与权益剧透"),
    ("T-09", "双11返场预告：错过的宝宝囤这里", "XHS", "图文笔记", "FH", "全品类", "已购宝妈", "会员运营组", "2025-11-18", 4, 350, 480, 120, "返场满减与赠品延续提醒"),
    # ---- DY 抖音 ----
    ("T-10", "宝宝红屁股怎么办？3个日常护理要点", "DY", "短视频脚本", "KE", "洗护", "0-3岁宝宝家长", "品牌内容部", "2025-11-04", 5, 600, 640, 160, "日常护理方法科普，不含功效宣称"),
    ("T-11", "辅食添加第一口怎么选", "DY", "短视频脚本", "KE", "辅食", "大学生/独居成人", "社媒运营组", "2025-11-07", 5, 550, 580, 120, "辅食添加顺序与食材搭配"),
    ("T-12", "纸尿裤吸水挑战赛：12小时实测", "DY", "短视频脚本", "DH", "纸尿裤", "0-3岁宝宝家长", "直播运营组", "2025-11-10", 6, 1500, 890, 350, "吸水量实测对比"),
    ("T-13", "双11囤货攻略图文版", "DY", "图文笔记", "DH", "全品类", "宝妈人群", "社媒运营组", "2025-11-10", 4, 300, 700, 200, "囤货清单图文"),
    ("T-14", "今晚8点直播间开抢倒计时", "DY", "直播预热视频", "YQ", "全品类", "宝妈人群", "直播运营组", "2025-11-05", 3, 350, 790, 130, "直播开抢时间与福利预告"),
    ("T-15", "双11直播高光切片：纸尿裤专场TOP3", "DY", "直播切片脚本", "ZB", "纸尿裤", "宝妈人群", "直播运营组", "2025-11-12", 2, 200, 860, 280, "直播爆款瞬间二次传播"),
    ("T-16", "奶粉专场切片：配方党必看3分钟", "DY", "直播切片脚本", "ZB", "奶粉", "宝妈人群", "直播运营组", "2025-11-11", 2, 250, 620, 130, "直播讲解高光片段"),
    ("T-17", "返场直播切片：库存清完提醒", "DY", "直播切片脚本", "ZB", "全品类", "未购买宝妈", "直播运营组", "2025-11-20", 2, 200, 390, 60, "返场预告与库存提醒"),
    ("T-18", "双11复购召回：纸尿裤库存不足提醒", "DY", "短视频脚本", "FH", "纸尿裤", "已购宝妈", "会员运营组", "2025-11-24", 3, 300, 360, 70, "按消耗周期复购提醒"),
    # ---- SPH 视频号 ----
    ("T-19", "孕晚期待产包检查清单", "SPH", "短视频脚本", "KE", "待产包", "孕产妇", "品牌内容部", "2025-10-30", 7, 700, 450, 110, "待产入院物品分阶段清单"),
    ("T-20", "宝宝秋冬干燥护理：加湿器使用红线", "SPH", "图文动态", "KE", "洗护", "0-3岁宝宝家长", "品牌内容部", "2025-11-08", 5, 650, 380, 120, "湿度标准与使用安全须知"),
    ("T-21", "双11奶粉囤货攻略：按月龄算用量", "SPH", "短视频脚本", "DH", "奶粉", "6-36月龄宝宝家长", "会员运营组", "2025-11-10", 6, 1300, 610, 190, "按月龄喂养量测算囤货量"),
    ("T-22", "视频号预热种草：安全座椅提前看", "SPH", "短视频脚本", "DH", "出行装备", "新手爸妈", "品牌内容部", "2025-10-27", 6, 1100, 560, 170, "ISOFIX安全座椅提前种草"),
    ("T-23", "双11会员权益一图看懂", "SPH", "图文动态", "YQ", "全品类", "会员宝妈", "会员运营组", "2025-11-02", 3, 300, 520, 80, "会员专属券与提前购权益"),
    ("T-24", "双11首播切片：纸尿裤福利专场", "SPH", "直播切片", "ZB", "纸尿裤", "宝妈人群", "直播运营组", "2025-11-09", 2, 250, 740, 300, "首播福利发放高光片段"),
    ("T-25", "视频号直播回放剪辑：奶粉专场", "SPH", "直播回放剪辑", "ZB", "奶粉", "宝妈人群", "直播运营组", "2025-11-13", 3, 300, 480, 110, "直播回放二次剪辑分发"),
    ("T-26", "双11买完别忘：纸尿裤库存提醒", "SPH", "图文动态", "FH", "纸尿裤", "已购宝妈", "会员运营组", "2025-11-22", 4, 320, 410, 55, "按尺码库存提醒补货"),
    ("T-27", "职场白领的便携辅食杯开箱", "SPH", "短视频脚本", "KE", "辅食", "职场白领（无孩）", "社媒运营组", "2025-11-06", 4, 400, 310, 75, "便携辅食杯通勤场景开箱"),
    # ---- GZH 公众号 ----
    ("T-28", "双11前必读：纸尿裤尺码换算全攻略", "GZH", "图文推送", "KE", "纸尿裤", "0-3岁宝宝家长", "品牌内容部", "2025-10-29", 5, 1500, 620, 240, "按体重/月龄换算码数表"),
    ("T-29", "育儿百科专题：奶粉段数/辅食/洗护", "GZH", "菜单栏专题", "KE", "全品类", "宝妈人群", "品牌内容部", "2025-11-04", 10, 1200, 470, 130, "菜单栏常青专题页"),
    ("T-30", "婴儿车选购避坑指南", "GZH", "图文推送", "KE", "出行装备", "新手爸妈", "品牌内容部", "2025-10-22", 15, 1400, 430, 280, "一键折叠/双人推车场景对比"),
    ("T-31", "双11好物清单：0-3岁宝宝囤货指南", "GZH", "图文推送", "DH", "全品类", "宝妈人群", "品牌内容部", "2025-11-09", 7, 1800, 840, 410, "分品类囤货清单与组合装推荐"),
    ("T-32", "全网销量第一的纸尿裤，囤货必入", "GZH", "图文推送", "DH", "纸尿裤", "宝妈人群", "社媒运营组", "2025-11-11", 5, 1400, 920, 520, "宣称全网销量第一、遥遥领先"),
    ("T-33", "双11会员日H5：签到领券玩法", "GZH", "H5活动页", "YQ", "全品类", "会员宝妈", "会员运营组", "2025-11-01", 6, 5200, 240, 1150, "签到+抽奖H5互动玩法"),
    ("T-34", "双11预售规则一图看懂", "GZH", "图文推送", "YQ", "全品类", "宝妈人群", "会员运营组", "2025-11-10", 4, 500, 660, 120, "预售定金/尾款规则可视化"),
    ("T-35", "双11复购提醒：别家囤货装没有我们划算", "GZH", "模板消息推送", "FH", "纸尿裤", "已购宝妈", "会员运营组", "2025-11-24", 4, 900, 360, 70, "宣称复购价比别家囤货装更划算"),
    ("T-36", "双11复购召回：错过的家长看这里", "GZH", "图文推送", "FH", "全品类", "已购宝妈", "会员运营组", "2025-11-12", 4, 550, 430, 260, "未购买家长二次触达"),
]

# ---------------- 规则词表 ----------------
MEDICAL_WORDS = ("治疗", "治愈", "消炎", "杀菌", "医用", "药用", "修复湿疹", "湿疹肌",
                  "皮肤科", "儿科医生", "医生推荐", "专家认证", "药监局")
ABS_WORDS = ("全网最低", "最低价", "销量第一", "全网第一", "第一品牌", "#1", "100%",
             "遥遥领先", "史上最低", "最好用", "最强", "无敌")
RIVAL_WORDS = ("别家", "智商税", "吊打", "完胜", "垃圾")
AUDIENCE_OK = ("宝宝", "婴儿", "幼儿", "儿童", "娃", "宝妈", "妈妈", "爸妈", "孕",
               "准妈妈", "产妇", "新生儿", "家长", "育儿", "亲子", "学龄前",
               "月龄", "待产", "多胞胎", "母婴", "父母")

GATE_REASON = {
    "GT-01": "合规红线：选题名称或卖点含医疗功效宣称/绝对化用语/竞品贬损/无依据背书，违反SC-001",
    "GT-02": "渠道与形式适配：内容形式不在该渠道允许清单内，违反SC-002",
    "GT-03": "人群适配：目标人群非母婴相关人群，违反SC-003",
    "GT-04": "大促时效窗口：建议上线日期不在该内容方向允许窗口内，违反SC-004",
    "GT-05": "排期可行：上线日期早于基准日或制作周期+审核期超过可用天数，违反SC-005",
}


def parse_d(s):
    y, m, dd = map(int, s.split("-"))
    import datetime
    return datetime.date(y, m, dd)


def phase_of(pub):
    for code, name, s, e in PHASES:
        if s <= pub <= e:
            return code, name
    return "P9", "大促周期外"


def heat_score(v):
    return 5 if v >= 800 else 4 if v >= 500 else 3 if v >= 300 else 2 if v >= 100 else 1


def comp_score(v):
    return 5 if v <= 50 else 4 if v <= 200 else 3 if v <= 500 else 2 if v <= 1000 else 1


def cost_score(v):
    return 5 if v <= 800 else 4 if v <= 2000 else 3 if v <= 5000 else 2 if v <= 10000 else 1


def gates(t):
    tid, name, ch, form, direc, cat, aud, dept, pub, days, cost, heat, comp, claim = t
    g = []
    text = name + claim
    if any(w in text for w in MEDICAL_WORDS):
        g.append("GT-01")
    if any(w in text for w in ABS_WORDS):
        g.append("GT-01")
    if any(w in text for w in RIVAL_WORDS):
        g.append("GT-01")
    if ch not in ALLOWED_FORMS or form not in ALLOWED_FORMS[ch]:
        g.append("GT-02")
    if not any(k in aud for k in AUDIENCE_OK):
        g.append("GT-03")
    ws, we = DIR_WINDOW[direc]
    if not (ws <= pub <= we):
        g.append("GT-04")
    avail = (parse_d(pub) - parse_d(BASE_DATE)).days
    if avail < 0 or avail < days + AUDIT_DAYS:
        g.append("GT-05")
    return g


def score_topic(t):
    tid, name, ch, form, direc, cat, aud, dept, pub, days, cost, heat, comp, claim = t
    ph, _ = phase_of(pub)
    s1, s2 = heat_score(heat), comp_score(comp)
    s3 = S3_TABLE.get(direc, {}).get(ph, 1)
    s4 = cost_score(cost)
    score = round(0.30 * s1 + 0.25 * s2 + 0.25 * s3 + 0.20 * s4, 2)
    band = "主选" if score >= 4.00 else "备选" if score >= 3.00 else "暂缓"
    return s1, s2, s3, s4, score, band, ph


# ---------------- 管线 ----------------
results = []
for t in TOPICS:
    tid, name, ch, form, direc, cat, aud, dept, pub, days, cost, heat, comp, claim = t
    g = gates(t)
    rec = dict(zip(["tid", "name", "ch", "form", "direc", "cat", "aud", "dept",
                    "pub", "days", "cost", "heat", "comp", "claim"], t))
    rec["gates"] = g
    if g:
        rec.update(verdict="否决", reason="；".join(GATE_REASON[x].split("：")[1] for x in g),
                   s1=None, s2=None, s3=None, s4=None, score=None, band=None, phase=None)
    else:
        s1, s2, s3, s4, score, band, ph = score_topic(t)
        rec.update(verdict=None, reason="", s1=s1, s2=s2, s3=s3, s4=s4,
                   score=score, band=band, phase=ph)
    results.append(rec)

pre_cnt = Counter(r["band"] for r in results if r["band"])
pre_cnt["否决"] = sum(1 for r in results if r["verdict"] == "否决")

# ---- 占比调和（QR-03）：作用于主选名单，备选↔主选交换 ----
def share(cnt_map, n, d):
    return cnt_map.get(d, 0) / n if n else 0.0


recon_log = []
for _round in range(60):
    mains = [r for r in results if r["band"] == "主选"]
    n = len(mains)
    cnt_map = Counter(r["direc"] for r in mains)
    viol = None
    for d in QUOTA_ORDER:
        lo, hi = QUOTA[d]
        sh = share(cnt_map, n, d)
        if sh < lo - 1e-9 or sh > hi + 1e-9:
            viol = (d, "over" if sh > hi else "under", sh)
            break
    if viol is None:
        break
    d, kind, sh = viol
    lo, hi = QUOTA[d]
    if kind == "over":
        # 降档：该方向主选中得分最低者（同分选题ID升序）→ 备选
        cands = sorted([r for r in mains if r["direc"] == d],
                       key=lambda r: (r["score"], r["tid"]))
        if not cands:
            break
        r = cands[0]
        r["band"] = "备选"
        r["recon"] = f"占比调和第{_round+1}轮：{DIRECTIONS[d]}占比{sh*100:.1f}%超上限{hi*100:.0f}%，降档为备选"
        recon_log.append((r["tid"], "主选→备选", d, _round + 1))
    else:
        # 升档：该方向备选中得分最高者（同分选题ID升序）→ 主选
        cands = sorted([r for r in results if r["band"] == "备选" and r["direc"] == d],
                       key=lambda r: (-r["score"], r["tid"]))
        if not cands:
            r = dict(tid="__NONE__", direc=d)
            recon_log.append(("__NONE__", "升档失败-备选耗尽", d, _round + 1))
            break
        r = cands[0]
        r["band"] = "主选"
        r["recon"] = f"占比调和第{_round+1}轮：{DIRECTIONS[d]}占比{sh*100:.1f}%不足下限{lo*100:.0f}%，升档为主选"
        recon_log.append((r["tid"], "备选→主选", d, _round + 1))
else:
    raise SystemExit("占比调和未收敛")

# 终态校验
mains = [r for r in results if r["band"] == "主选"]
n_main = len(mains)
cnt_map = Counter(r["direc"] for r in mains)
final_viol = []
for d in QUOTA_ORDER:
    lo, hi = QUOTA[d]
    sh = share(cnt_map, n_main, d)
    if sh < lo - 1e-9 or sh > hi + 1e-9:
        final_viol.append((d, sh, lo, hi))
assert not final_viol, f"占比调和后仍违规: {final_viol}"
assert all("__NONE__" not in str(x[0]) for x in recon_log), "存在升档失败"

post_cnt = Counter(r["band"] for r in results if r["band"])
post_cnt["否决"] = sum(1 for r in results if r["verdict"] == "否决")

# ---- 产能核验（主选名单 × 渠道×阶段） ----
demand = Counter((r["ch"], r["phase"]) for r in mains)
cap_rows = []
over_cells = []
for ch in ["XHS", "DY", "SPH", "GZH"]:
    for pcode, pname, _, _ in PHASES:
        cap = CAPACITY[ch][pcode]
        dem = demand.get((ch, pcode), 0)
        flag = "超限" if dem > cap else ("紧张" if dem == cap and dem > 0 else "")
        if flag == "超限":
            over_cells.append((ch, pcode, dem, cap))
        cap_rows.append([CHANNELS[ch], pname, cap, dem, flag or "—"])
# 超限单元格内得分最低的主选标记为产能顺延候选
for ch, pcode, dem, cap in over_cells:
    cell = [r for r in mains if r["ch"] == ch and r["phase"] == pcode]
    if cell:
        low = min(cell, key=lambda r: (r["score"], r["tid"]))
        low["cap_note"] = f"{CHANNELS[ch]}{[p[1] for p in PHASES if p[0]==pcode][0]}产能超限（{dem}>{cap}），建议排期会顺延或减项"

# ---------------- 打印摘要 ----------------
gate_cnt = Counter(g for r in results for g in r["gates"])
print("topics:", len(results))
print("gates:", dict(gate_cnt))
print("pre bands:", dict(pre_cnt))
print("post bands:", dict(post_cnt))
print("recon moves:", len(recon_log))
for m in recon_log:
    print("  ", m)
print("final main direction:", dict(cnt_map), "N=", n_main,
      {d: f"{cnt_map.get(d,0)}/{n_main}={share(cnt_map,n_main,d)*100:.1f}%" for d in QUOTA_ORDER})
for r in results:
    if r["verdict"] == "否决":
        print(f"  VETO {r['tid']} {r['name'][:20]:22} {r['gates']}")
    elif r["score"] is not None:
        tag = " *调和*" if "recon" in r else ""
        print(f"  {r['tid']} {r['ch']:3} {DIRECTIONS[r['direc']]:4} {r['pub']} S={r['s1']}{r['s2']}{r['s3']}{r['s4']} "
              f"{r['score']:.2f} {r['band']}{tag}")
print("over-cap cells:", over_cells)

# ============================================================
# 写附件
# ============================================================
def write_table(wb, sheet_name, title, headers, rows_data, widths, notes=None):
    if len(wb.worksheets) == 1 and wb.active.title == "Sheet" and wb.active.max_row == 1:
        ws = wb.active
        ws.title = sheet_name
    else:
        ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    r = 2
    if notes:
        for n in notes:
            ws.cell(r, 1, n)
            r += 1
        r += 1
    for c, h in enumerate(headers, 1):
        ws.cell(r, c, h)
    style_header(ws, r, len(headers))
    r += 1
    for row in rows_data:
        for c, v in enumerate(row, 1):
            ws.cell(r, c, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, 2)
    ws.freeze_panes = "A4"
    return ws


def new_wb():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    return wb


# 附件01 候选选题池
wb = new_wb()
rows = [[t[0], t[1], CHANNELS[t[2]], t[3], DIRECTIONS[t[4]], t[5], t[6], t[7], t[8],
         t[9], t[10], t[11], t[12], t[13]] for t in TOPICS]
write_table(wb, "候选选题池",
            f"{BRAND} · 内容选题与排期工作流 · 附件01 双11候选选题池（筛选基准日{BASE_DATE}，共{len(TOPICS)}条）",
            ["选题ID", "选题名称", "渠道", "内容形式", "内容方向", "关联品类", "目标人群", "提案部门",
             "建议上线日期", "制作周期(天)", "预估制作成本(元)", "近30天搜索热度指数", "竞品同类内容量(近30天)", "关键卖点与宣称"],
            rows, [8, 32, 9, 12, 10, 10, 16, 12, 12, 11, 13, 15, 17, 38],
            notes=["口径说明：①本表为品牌内容部/社媒运营组/直播运营组/会员运营组2025-10-08~10-10提交的全部候选选题，未经筛选；"
                   "②渠道：XHS=小红书、DY=抖音、SPH=视频号、GZH=公众号；③内容方向五选一：科普教育/带货种草/促销预热/直播切片/节后复购；"
                   "④搜索热度指数为近30天该选题关键词在对应平台的搜索/提及热度（0-1000）；⑤竞品同类内容量为近30天同类选题在该渠道的内容发布条数；"
                   "⑥建议上线日期为提案方计划发布日期；⑦关键卖点与宣称为提案原文，可能含需按规则核查的表述。"])
wb.save(os.path.join(ATT, "附件01_双11候选选题池.xlsx"))

# 附件02 筛选规则与评分标准
wb = new_wb()
rules = [
    ("SC-001", "合规红线否决（GT-01）",
     "选题名称或关键卖点含以下任一内容即一票否决，不进入评分：①医疗功效宣称（治疗/治愈/消炎/杀菌/医用/药用、修复湿疹、湿疹肌、皮肤科/儿科医生、医生推荐、专家认证等疾病场景或背书宣称）；"
     "②绝对化用语（全网最低、最低价、销量第一、全网第一、第一品牌、#1、100%、遥遥领先、史上最低、最好用、最强、无敌等）；"
     "③竞品贬损（点名或暗示竞品更差，如别家/智商税/吊打/完胜/垃圾等表述）；④无依据背书（医生推荐/专家认证等无证据表述）。"),
    ("SC-002", "渠道形式适配否决（GT-02）",
     "渠道须在允许清单内（XHS/DY/SPH/GZH），且内容形式须与渠道匹配——XHS允许图文笔记/短视频脚本/合集笔记/直播预热图文；"
     "DY允许短视频脚本/直播切片脚本/直播预热视频/达人合作brief；SPH允许短视频脚本/直播切片/图文动态/直播预热视频；"
     "GZH允许图文推送/H5活动页/菜单栏专题/模板消息推送。形式不在该渠道白名单内即否决（渠道白名单详见附件03）。"),
    ("SC-003", "人群适配否决（GT-03）",
     "目标人群须为母婴相关人群：含宝宝/婴儿/幼儿/儿童/娃/宝妈/妈妈/爸妈/孕/准妈妈/产妇/新生儿/家长/育儿/亲子/学龄前/月龄/待产/多胞胎/母婴/父母等关键词之一；"
     "大学生/独居成人/职场白领（无孩）/养宠人群/银发族等非母婴人群一律否决。"),
    ("SC-004", "大促时效窗口否决（GT-04）",
     "建议上线日期须落在该内容方向允许窗口内（窗口定义见附件04，含首尾）：科普教育=2025-10-12~12-15；"
     "促销预热=2025-10-20~11-07（仅预热期）；带货种草=2025-11-08~11-30（爆发期+返场期）；"
     "直播切片=2025-11-08~11-30（爆发期+返场期，须在对应直播之后）；节后复购=2025-11-16~12-15（返场期后半+复购延伸期）。"
     "方向与窗口不匹配即否决。"),
    ("SC-005", "排期可行否决（GT-05）",
     "①建议上线日期不得早于筛选基准日2025-10-12；②制作周期（天）+平台审核期5天不得超过（建议上线日期-基准日）的自然日数，"
     "即上线前须留足制作与审核时间；不满足即否决。"),
    ("SC-006", "热度分（S1，权重0.30）",
     "按搜索热度指数（近30天）：≥800得5分；500-799得4分；300-499得3分；100-299得2分；<100得1分。"),
    ("SC-007", "竞争分（S2，权重0.25）",
     "按竞品同类内容量（近30天条数，越少越好）：≤50得5分；51-200得4分；201-500得3分；501-1000得2分；>1000得1分。"),
    ("SC-008", "时效契合分（S3，权重0.25）",
     "按内容方向×上线日期所处大促阶段计分（阶段定义见附件04）：科普教育=蓄水期4/预热期4/爆发期5/返场期4/复购延伸期3/周期外1；"
     "促销预热=预热期5（仅预热期可过GT-04）；带货种草=爆发期5/返场期4；直播切片=爆发期5/返场期4；节后复购=返场期4/复购延伸期5。"),
    ("SC-009", "成本分（S4，权重0.20）",
     "按预估制作成本（元）：≤800得5分；801-2000得4分；2001-5000得3分；5001-10000得2分；>10000得1分。"),
    ("SC-010", "综合得分与分档",
     "综合得分=0.30×S1+0.25×S2+0.25×S3+0.20×S4，保留2位小数；分档：≥4.00为主选（进入排期池）；3.00-3.99为备选（占比调和补位池）；<3.00为暂缓（不进入本轮排期）。否决选题不参与评分。"),
    ("SC-011", "内容方向占比约束与调和（QR-01~05）",
     "①占比基数=主选名单（占比调和前），占比=该方向主选数÷主选总数，判定用未舍入值、展示保留1位小数；"
     "②占比带：科普教育40%~70%、带货种草≤30%、促销预热10%~25%、直播切片10%~20%、节后复购5%~15%；"
     "③调和顺序：按固定方向序（带货种草→促销预热→直播切片→科普教育→节后复购）每轮处理首个违规方向——"
     "占比超上限时将该方向主选中综合得分最低者降档为备选；占比不足下限时将该方向备选中综合得分最高者升档为主选；"
     "同分按选题ID升序，最多50轮，全部达标即止；④暂缓与否决不参与调和，备选耗尽仍不足下限时报告如实标注缺口；"
     "⑤调和只改分档标签不改评分，调和动作须在报告中逐条列示。"),
    ("SC-012", "产能核验口径",
     "对调和后主选名单按「渠道×大促阶段」核算产能占用：产能上限见附件05；占用=该单元格主选数，"
     "占用>上限为产能超限（须排期会顺延或减项），占用=上限为产能紧张，占用<上限为正常；超限单元格内得分最低的主选标记为产能顺延候选。"),
    ("SC-013", "交付要求",
     "输出《棉朵BloomBaby双11内容方向筛选报告》含六部分：筛选结论总览、逐题筛选明细、否决清单、占比与产能核验、"
     "最终入选名单、口径与规则说明；每条选题须给出门禁结果、四维得分、综合得分、分档结论与调和动作。"),
]
write_table(wb, "筛选规则与评分标准",
            f"{BRAND} · 内容选题与排期工作流 · 附件02 选题筛选规则与评分标准（SC-001~013，2025-10-10版）",
            ["规则编号", "规则名称", "规则内容"],
            rules, [10, 22, 118],
            notes=["说明：以上SC-001~013为本次选题筛选的唯一判定依据；筛选基准日2025-10-12；筛选对象=附件01全部36条候选选题。"])
wb.save(os.path.join(ATT, "附件02_选题筛选规则与评分标准.xlsx"))

# 附件03 渠道内容规范
wb = new_wb()
ch_rules = [
    ("XHS", "小红书", "图文笔记；短视频脚本；合集笔记；直播预热图文", "中文", "0-6岁婴幼儿家庭主力种草阵地", "种草/清单/测评类内容主阵地，笔记可挂商品链接"),
    ("DY", "抖音", "短视频脚本；直播切片脚本；直播预热视频；达人合作brief", "中文", "0-6岁婴幼儿家庭", "直播切片与达人合作为特色形式，不支持图文笔记"),
    ("SPH", "视频号", "短视频脚本；直播切片；图文动态；直播预热视频", "中文", "微信生态母婴人群", "与公众号联动，直播切片须在对应直播之后制作"),
    ("GZH", "公众号", "图文推送；H5活动页；菜单栏专题；模板消息推送", "中文", "已关注会员与宝妈人群", "承接深度内容与会员召回，不支持短视频/切片形式"),
]
write_table(wb, "渠道内容规范",
            f"{BRAND} · 内容选题与排期工作流 · 附件03 渠道内容规范（2025-10版）",
            ["渠道代码", "渠道名称", "允许内容形式", "内容语言要求", "受众市场", "备注"],
            ch_rules, [10, 12, 46, 10, 24, 44],
            notes=["说明：本表为各渠道内容形式的允许清单，与附件02 SC-002配合使用；渠道规则更新时以平台最新政策与品牌内容规范为准。"])
wb.save(os.path.join(ATT, "附件03_渠道内容规范.xlsx"))

# 附件04 双11大促内容日历与时效窗口
wb = new_wb()
cal = [
    ("大促前蓄水期", "2025-10-12~10-19", "常青科普与长线内容储备", "筛选基准日10-12起可排期；预热内容不早于10-20"),
    ("预热期", "2025-10-20~11-07", "促销预热、清单种草、直播预告", "促销预热方向仅此窗口；预热内容须在11-07前完成铺量"),
    ("爆发期", "2025-11-08~11-13", "带货种草、直播切片、实时直播", "双11当日11-11为峰值；带货/切片方向主窗口"),
    ("返场期", "2025-11-14~11-30", "返场带货、切片二次分发、节后复购启动", "节后复购方向自11-16起可发"),
    ("复购延伸期", "2025-12-01~12-15", "双12/年货节过渡、囤货补货、会员复购", "科普与复购方向可延续；12-16起进入大促周期外"),
]
write_table(wb, "大促内容日历",
            f"{BRAND} · 内容选题与排期工作流 · 附件04 双11大促内容日历（2025-10版）",
            ["日历阶段", "日期范围", "内容重点", "排期约束"],
            cal, [14, 24, 40, 48],
            notes=["说明：①阶段划分为2025双11大促口径；②各内容方向允许上线窗口见下表（GT-04判定依据，含首尾）；③制作周期+平台审核期5天的可行性判定见SC-005。"])
ws2 = wb.create_sheet("方向时效窗口")
win_rows = []
for d in ["KE", "YQ", "DH", "ZB", "FH"]:
    ws_, we_ = DIR_WINDOW[d]
    win_rows.append([DIRECTIONS[d], f"{ws_}~{we_}",
                     {"KE": "蓄水/预热/爆发/返场/复购延伸全期", "YQ": "仅预热期",
                      "DH": "爆发期+返场期", "ZB": "爆发期+返场期（须在直播后）",
                      "FH": "返场期后半+复购延伸期"}[d]])
write_table(wb, "方向时效窗口",
            f"{BRAND} · 各内容方向允许上线窗口（GT-04判定依据）",
            ["内容方向", "允许上线窗口", "窗口说明"], win_rows, [12, 26, 44])
wb.save(os.path.join(ATT, "附件04_双11大促内容日历与时效窗口.xlsx"))

# 附件05 内容方向占比约束与产能参考
wb = new_wb()
quota_rows = []
for d in ["KE", "DH", "YQ", "ZB", "FH"]:
    lo, hi = QUOTA[d]
    quota_rows.append([DIRECTIONS[d], f"{lo*100:.0f}%~{hi*100:.0f}%" if lo > 0 else f"≤{hi*100:.0f}%",
                       "信任资产保底，防止大促内容过度商业化" if d == "KE" else
                       ("防止内容过度商业化触发平台限流" if d == "DH" else
                        ("大促蓄水核心，须在预热期完成铺量" if d == "YQ" else
                         ("直播高光二次分发，承接爆发期流量" if d == "ZB" else
                          "双11后复购召回与库存补货")))])
write_table(wb, "方向占比约束",
            f"{BRAND} · 内容选题与排期工作流 · 附件05 内容方向占比约束（作用于主选名单）",
            ["内容方向", "占比带", "运营策略说明"], quota_rows, [12, 14, 60],
            notes=["口径：占比=该方向主选数÷主选总数；判定用未舍入值、展示保留1位小数；"
                   "调和规则见附件02 SC-011（QR-01~05）。"])
ws2 = wb.create_sheet("渠道产能参考")
cap_rows = []
for ch in ["XHS", "DY", "SPH", "GZH"]:
    for pcode, pname, _, _ in PHASES:
        cap_rows.append([CHANNELS[ch], pname, CAPACITY[ch][pcode]])
write_table(wb, "渠道产能参考",
            f"{BRAND} · 渠道×大促阶段产能上限（条/阶段）",
            ["渠道", "大促阶段", "产能上限(条)"], cap_rows, [10, 16, 14],
            notes=["说明：产能上限为该渠道在对应大促阶段可排期的内容条数上限（含复用与二次分发）；"
                   "占用=调和后主选名单在该单元格的条数，占用>上限为产能超限，须排期会顺延或减项（SC-012）。"])
wb.save(os.path.join(ATT, "附件05_内容方向占比约束与产能参考.xlsx"))

# ---------------- deliverable ----------------
from openpyxl.styles import Alignment
WRAP = Alignment(wrap_text=True, vertical="top")

wb = new_wb()
# Sheet1 筛选结论总览
ws = wb.create_sheet("筛选结论总览")
rows = [
    [f"{BRAND} · 双11内容方向筛选报告（筛选基准日{BASE_DATE}）"],
    [],
    ["筛选对象", f"附件01候选选题池{len(results)}条（XHS/DY/SPH/GZH四渠道）"],
    ["判定规则", "附件02 SC-001~013；渠道规范附件03；大促日历附件04；占比约束与产能附件05"],
    [],
    ["结论分档", "数量", "占比（分母=36条选题）", "占比调和"],
    ["否决", post_cnt["否决"], f"{post_cnt['否决']}/{len(results)}={post_cnt['否决']/len(results)*100:.1f}%", "—"],
    ["主选（进入排期池）", post_cnt["主选"], f"{post_cnt['主选']}/{len(results)}={post_cnt['主选']/len(results)*100:.1f}%", "调和后"],
    ["备选（占比调和补位池）", post_cnt["备选"], f"{post_cnt['备选']}/{len(results)}={post_cnt['备选']/len(results)*100:.1f}%", "调和后"],
    ["暂缓（不进入本轮排期）", post_cnt["暂缓"], f"{post_cnt['暂缓']}/{len(results)}={post_cnt['暂缓']/len(results)*100:.1f}%", "—"],
    [],
    ["否决规则分布", "命中选题数"],
]
for g in ["GT-01", "GT-02", "GT-03", "GT-04", "GT-05"]:
    rows.append([GATE_REASON[g].split("：")[0] + f"（{g}）", gate_cnt.get(g, 0)])
rows.append(["合计", sum(gate_cnt.values())])
rows.append([])
# 调和前主选 = 综合得分≥4.00者（与 recon 字符串无关，直接由分档阈值重算）
pre_mains = [r for r in results if r["score"] is not None and r["score"] >= 4.00]
pre_n = len(pre_mains)
pre_cnt_map = Counter(r["direc"] for r in pre_mains)
rows.append([f"调和前主选方向分布（N={pre_n}）", "占比"])
for d in QUOTA_ORDER:
    lo, hi = QUOTA[d]
    sh = share(pre_cnt_map, pre_n, d)
    ok = "达标" if lo - 1e-9 <= sh <= hi + 1e-9 else "违规"
    rows.append([f"{DIRECTIONS[d]}", f"{pre_cnt_map.get(d,0)}/{pre_n}={sh*100:.1f}%（带{lo*100:.0f}%~{hi*100:.0f}%）{ok}"])
rows.append([])
rows.append([f"调和后主选方向分布（N={n_main}）", "占比"])
for d in QUOTA_ORDER:
    lo, hi = QUOTA[d]
    sh = share(cnt_map, n_main, d)
    rows.append([f"{DIRECTIONS[d]}", f"{cnt_map.get(d,0)}/{n_main}={sh*100:.1f}%（带{lo*100:.0f}%~{hi*100:.0f}%）达标"])
rows.append([])
rows.append(["分渠道结论（调和后主选）", "否决", "主选", "备选", "暂缓"])
for ch in ["XHS", "DY", "SPH", "GZH"]:
    rows.append([CHANNELS[ch],
                 sum(1 for r in results if r["ch"] == ch and r["verdict"] == "否决"),
                 sum(1 for r in results if r["ch"] == ch and r["band"] == "主选"),
                 sum(1 for r in results if r["ch"] == ch and r["band"] == "备选"),
                 sum(1 for r in results if r["ch"] == ch and r["band"] == "暂缓")])
rows.append(["合计", post_cnt["否决"], post_cnt["主选"], post_cnt["备选"], post_cnt["暂缓"]])
for row in rows:
    ws.append(row)
ws.column_dimensions["A"].width = 34
ws.column_dimensions["B"].width = 18
ws.column_dimensions["C"].width = 34
ws.column_dimensions["D"].width = 14
for row in ws.iter_rows():
    for c in row:
        c.alignment = WRAP

# Sheet2 逐题筛选明细
hdr2 = ["选题ID", "选题名称", "渠道", "内容形式", "内容方向", "建议上线日期", "门禁结果",
        "热度分S1", "竞争分S2", "时效分S3", "成本分S4", "综合得分", "调和前分档", "调和后分档", "调和动作/产能提示"]
data2 = []
for r in results:
    if r["verdict"] == "否决":
        data2.append([r["tid"], r["name"], CHANNELS[r["ch"]], r["form"], DIRECTIONS[r["direc"]], r["pub"],
                      "否决（" + "、".join(r["gates"]) + "）", "—", "—", "—", "—", "—", "—", "否决", r["reason"]])
    else:
        pre_band = "主选" if r["score"] >= 4.00 else "备选" if r["score"] >= 3.00 else "暂缓"
        note = r.get("recon", "") + ("；" + r["cap_note"] if r.get("cap_note") else "")
        data2.append([r["tid"], r["name"], CHANNELS[r["ch"]], r["form"], DIRECTIONS[r["direc"]], r["pub"],
                      "通过", r["s1"], r["s2"], r["s3"], r["s4"], f"{r['score']:.2f}",
                      pre_band, r["band"], note or "—"])
write_table(wb, "逐题筛选明细",
            f"{BRAND} · 逐题筛选明细（{len(results)}条，基准日{BASE_DATE}）",
            hdr2, data2, [8, 30, 9, 12, 10, 12, 14, 8, 8, 8, 8, 10, 10, 10, 52],
            notes=["口径说明：①否决选题不评分，门禁结果列给出命中规则编号；②通过门禁选题按SC-006~009计S1~S4，"
                   "综合得分=0.30×S1+0.25×S2+0.25×S3+0.20×S4（保留2位小数）；③调和前分档按SC-010阈值，"
                   "调和后分档为占比调和（SC-011）结果；④调和动作列记录升降档依据，产能提示列记录SC-012核验结果。"])

# Sheet3 否决清单
ACT = {"GT-01": "删除违规宣称表述后可重新提案", "GT-02": "更换为该渠道允许的内容形式后可重新提案",
       "GT-03": "调整目标人群至母婴人群后可重新提案", "GT-04": "调整建议上线日期至该方向允许窗口内后可重新提案",
       "GT-05": "调整上线日期或压缩制作周期后可重新提案"}
data3 = []
for r in results:
    if r["verdict"] == "否决":
        data3.append([r["tid"], r["name"], CHANNELS[r["ch"]], DIRECTIONS[r["direc"]], r["pub"],
                      "、".join(r["gates"]), r["reason"], "；".join(ACT[g] for g in r["gates"])])
write_table(wb, "否决清单",
            f"{BRAND} · 否决清单（{post_cnt['否决']}条，基准日{BASE_DATE}）",
            ["选题ID", "选题名称", "渠道", "内容方向", "建议上线日期", "命中规则", "否决原因", "处置建议"],
            data3, [8, 30, 9, 10, 12, 12, 56, 52],
            notes=["说明：否决选题不进入评分环节；命中多条规则的选题按全部命中规则列示；整改后须重新提交筛选。"])

# Sheet4 占比与产能核验（行结构混合，分段手写保证表头位置正确）
ws4 = wb.create_sheet("占比与产能核验")
_r = [1]
def put4(row):
    for c, v in enumerate(row, 1):
        ws4.cell(_r[0], c, v)
    _r[0] += 1

put4([f"{BRAND} · 占比与产能核验（基准日{BASE_DATE}）"])
put4([])
put4(["一、内容方向占比核验（基数=主选名单）"])
_h = ["阶段", "方向", "调和前数量", "调和前占比", "调和后数量", "调和后占比", "占比带", "核验结果"]
for c, h in enumerate(_h, 1):
    ws4.cell(_r[0], c, h)
style_header(ws4, _r[0], 8)
_r[0] += 1
post_dir_cnt = Counter(r["direc"] for r in mains)
for d in QUOTA_ORDER:
    lo, hi = QUOTA[d]
    pre_sh = share(pre_cnt_map, pre_n, d)
    post_sh = share(post_dir_cnt, n_main, d)
    pre_ok = "达标" if lo - 1e-9 <= pre_sh <= hi + 1e-9 else "违规"
    put4(["调和前→调和后", DIRECTIONS[d], pre_cnt_map.get(d, 0), f"{pre_sh*100:.1f}%",
          post_dir_cnt.get(d, 0), f"{post_sh*100:.1f}%",
          (f"{lo*100:.0f}%~{hi*100:.0f}%" if lo > 0 else f"≤{hi*100:.0f}%"),
          f"{pre_ok}→达标"])
put4([])
put4(["二、渠道×大促阶段产能核验（基数=调和后主选名单）"])
_h2 = ["渠道", "大促阶段", "产能上限(条)", "主选占用(条)", "占用率", "核验结果"]
for c, h in enumerate(_h2, 1):
    ws4.cell(_r[0], c, h)
style_header(ws4, _r[0], 6)
_r[0] += 1
for ch in ["XHS", "DY", "SPH", "GZH"]:
    for pcode, pname, _, _ in PHASES:
        cap = CAPACITY[ch][pcode]
        dem = demand.get((ch, pcode), 0)
        rate = f"{dem}/{cap}={dem/cap*100:.0f}%" if cap else "—"
        flag = "产能超限" if dem > cap else ("产能紧张" if dem == cap and dem > 0 else "正常")
        put4([CHANNELS[ch], pname, cap, dem, rate, flag])
put4([])
put4([f"三、占比调和动作明细（共{len(recon_log)}步）"])
_h3 = ["序号", "选题ID", "调和动作", "涉及方向", "轮次"]
for c, h in enumerate(_h3, 1):
    ws4.cell(_r[0], c, h)
style_header(ws4, _r[0], 5)
_r[0] += 1
for i, (tid_, act, d_, rd) in enumerate(recon_log, 1):
    put4([i, tid_, act, DIRECTIONS[d_], f"第{rd}轮"])
autowidth(ws4, [24, 12, 12, 12, 12, 12, 14, 40])
for row in ws4.iter_rows():
    for c in row:
        c.alignment = WRAP

# Sheet5 最终入选名单
hdr5 = ["选题ID", "选题名称", "渠道", "内容形式", "内容方向", "关联品类", "建议上线日期",
        "综合得分", "调和前分档", "调和后分档", "排期建议"]
data5 = []
for r in sorted([x for x in results if x["score"] is not None and x["band"] in ("主选", "备选")],
                key=lambda x: (-x["score"], x["tid"])):
    pre_band = "主选" if r["score"] >= 4.00 else "备选" if r["score"] >= 3.00 else "暂缓"
    sug = ("优先排期" + ("（占比调和升档）" if "升档" in r.get("recon", "") else ""))
    data5.append([r["tid"], r["name"], CHANNELS[r["ch"]], r["form"], DIRECTIONS[r["direc"]], r["cat"],
                  r["pub"], f"{r['score']:.2f}", pre_band, r["band"], sug])
write_table(wb, "最终入选名单",
            f"{BRAND} · 最终入选名单（主选{post_cnt['主选']}条，按综合得分降序）",
            hdr5, data5, [8, 30, 9, 12, 10, 10, 12, 10, 10, 10, 20],
            notes=["说明：入选名单=调和后主选；占比调和升档的选题以「占比调和升档」标注；"
                   "最终排期由内容排期会另行确认（产能核验见占比与产能核验表）。"])

# Sheet6 口径与规则说明
rows6 = [
    ["筛选基准日", BASE_DATE],
    ["筛选对象", f"附件01全部{len(results)}条候选选题（XHS 9条、DY 9条、SPH 9条、GZH 9条）"],
    ["判定规则", "附件02 SC-001~013；渠道规范附件03；大促日历附件04；占比约束与产能附件05"],
    ["门禁顺序", "先执行GT-01~GT-05门禁（SC-001~005），任一命中即否决；通过门禁后按SC-006~010评分分档；再按SC-011占比约束调和"],
    ["评分公式", "综合得分=0.30×热度分+0.25×竞争分+0.25×时效契合分+0.20×成本分，保留2位小数"],
    ["分档阈值", "主选≥4.00；备选3.00-3.99；暂缓<3.00"],
    ["热度分口径", "搜索热度指数（近30天，0-1000）：≥800→5；500-799→4；300-499→3；100-299→2；<100→1"],
    ["竞争分口径", "竞品同类内容量（近30天条数）：≤50→5；51-200→4；201-500→3；501-1000→2；>1000→1（越少越好）"],
    ["时效分口径", "方向×阶段：科普=蓄水4/预热4/爆发5/返场4/复购延伸3；预热=预热期5；带货=爆发5/返场4；切片=爆发5/返场4；复购=返场4/复购延伸5"],
    ["成本分口径", "预估制作成本（元）：≤800→5；801-2000→4；2001-5000→3；5001-10000→2；>10000→1"],
    ["占比约束口径", "基数=主选名单；带：科普40%~70%、带货≤30%、预热10%~25%、切片10%~20%、复购5%~15%；判定用未舍入值"],
    ["调和规则", "固定方向序DH→YQ→ZB→KE→FH，每轮处理首个违规方向；超上限降档最低分主选→备选，不足下限升档最高分备选→主选；同分按选题ID升序"],
    ["产能核验口径", "渠道×阶段产能上限见附件05；占用=调和后主选数；超限须排期会顺延或减项"],
    ["复算方式", "全部判定与得分可由附件01选题池+附件02规则+附件03渠道规范+附件04日历+附件05占比约束独立复算"],
]
write_table(wb, "口径与规则说明", f"{BRAND} · 口径与规则说明",
            ["项目", "内容"], rows6, [16, 118])
wb.save(os.path.join(DEL, f"{BRAND}双11内容方向筛选报告.xlsx"))

# ============================================================
# stats.json
# ============================================================
def band_pre(r):
    if r["score"] is None:
        return None
    return "主选" if r["score"] >= 4.00 else "备选" if r["score"] >= 3.00 else "暂缓"


stats = {
    "tid": TID, "brand": BRAND, "base_date": BASE_DATE, "audit_days": AUDIT_DAYS,
    "n_topics": len(results),
    "channels": {k: sum(1 for t in TOPICS if t[2] == k) for k in CHANNELS},
    "directions_pool": dict(Counter(t[4] for t in TOPICS)),
    "gate_hits": dict(gate_cnt),
    "vetoed": [r["tid"] for r in results if r["verdict"] == "否决"],
    "pre_bands": {k: pre_cnt.get(k, 0) for k in ["主选", "备选", "暂缓", "否决"]},
    "post_bands": {k: post_cnt.get(k, 0) for k in ["主选", "备选", "暂缓", "否决"]},
    "recon": {
        "n_moves": len(recon_log),
        "log": [{"tid": a, "action": b, "direction": DIRECTIONS[c], "round": d}
                for a, b, c, d in recon_log],
        "pre_main_n": pre_n,
        "post_main_n": n_main,
        "pre_dir": {DIRECTIONS[d]: {"count": pre_cnt_map.get(d, 0),
                                   "share_pct": round(share(pre_cnt_map, pre_n, d) * 100, 1)} for d in QUOTA_ORDER},
        "post_dir": {DIRECTIONS[d]: {"count": cnt_map.get(d, 0),
                                    "share_pct": round(share(cnt_map, n_main, d) * 100, 1),
                                    "band": f"{QUOTA[d][0]*100:.0f}%~{QUOTA[d][1]*100:.0f}%"} for d in QUOTA_ORDER},
    },
    "per_topic": [{
        "tid": r["tid"], "name": r["name"], "ch": r["ch"], "form": r["form"],
        "direc": r["direc"], "pub": r["pub"], "phase": r.get("phase"),
        "gates": r["gates"], "s1": r["s1"], "s2": r["s2"], "s3": r["s3"], "s4": r["s4"],
        "score": r["score"], "band_pre": band_pre(r), "band_post": r["band"],
        "recon": r.get("recon"), "cap_note": r.get("cap_note"),
    } for r in results],
    "capacity": {
        "demand": {f"{ch}|{pc}": demand.get((ch, pc), 0) for ch in CHANNELS for pc, _, _, _ in PHASES},
        "over_cells": [{"channel": CHANNELS[c], "phase": [p[1] for p in PHASES if p[0] == pc][0],
                        "demand": dm, "cap": cp} for c, pc, dm, cp in over_cells],
        "table": cap_rows,
    },
    "boundary_cases": [
        {"case": "GT-05边界恰好可行", "topic": "T-01", "pub": "2025-10-22", "days": 5,
         "avail": 10, "need": 10, "result": "10≥10可行（恰好）"},
        {"case": "GT-04方向窗口边界", "topic": "T-36", "pub": "2025-11-12", "direction": "FH",
         "window": "2025-11-16~12-15", "result": "早于窗口起点4天，GT-04否决"},
        {"case": "GT-01绝对化宣称", "topic": "T-32", "claim": "宣称全网销量第一、遥遥领先",
         "result": "命中GT-01否决"},
        {"case": "GT-04预热方向晚于窗口", "topic": "T-34", "pub": "2025-11-10", "direction": "YQ",
         "window": "2025-10-20~11-07", "result": "晚于窗口止点3天，GT-04否决"},
        {"case": "评分边界", "topic": "T-33", "score": 2.50,
         "result": "<3.00暂缓（H5开发成本高+同质化竞争激烈）"},
    ],
    "main_list": [r["tid"] for r in sorted(mains, key=lambda x: (-x["score"], x["tid"]))],
    "backup_list": [r["tid"] for r in results if r["band"] == "备选"],
    "shelved_list": [r["tid"] for r in results if r["band"] == "暂缓"],
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print(f"{TID}: topics={len(results)} vetoed={post_cnt['否决']} main={post_cnt['主选']} "
      f"backup={post_cnt['备选']} shelved={post_cnt['暂缓']} recon_moves={len(recon_log)}")
