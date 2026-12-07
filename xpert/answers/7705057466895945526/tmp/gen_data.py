#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""题 7705057466895945526 · 商家分层经营工作流/诊断商家增长瓶颈（朵芽平台侧）
基准日2025-11-01；诊断窗口=近30天2025-10-02~10-31。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由 wave59_common.compute_all() 确定性计算，可由附件复算。
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import wave59_common as W
from xlsx_common import style_header, autowidth, write_title, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705057466895945526"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = W.compute_all()
MS = sorted(D.values(), key=lambda x: x["mid"])

# ============================================================
# 附件01 商家主数据与分层规则
# ============================================================
wb = openpyxl.Workbook() if False else None
import openpyxl
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "商家主数据"
write_title(ws, "朵芽母婴跨境平台 Dooya · 商家主数据（基准日2025-11-01）", 9)
ws.append(["商家ID", "商家名称", "主营类目", "入驻日期", "当前违规积分", "近90天L2处罚次数", "近30天GMV(USD)", "违规摘要", "数据口径"])
style_header(ws, 2, 9)
for d in MS:
    ws.append([d["mid"], d["name"], d["category"], d["join"], d["points"], d["l2_90d"],
               f"{d['gmv']:,}", d["note"], "GMV=2025-10-02~10-31全店成交（USD）；积分为当前累计值"])
autowidth(ws, [10, 20, 14, 12, 12, 16, 16, 60, 40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("分层规则")
write_title(ws2, "商家分层规则 LT-01~04（2025-10-20版，月度重算）", 4)
ws2.append(["规则编号", "规则名称", "判定条件", "说明"])
style_header(ws2, 2, 4)
for r in [
    ("LT-01", "新店", "入驻日期距基准日不足90天，或近30天GMV<20,000 USD", "满足任一即为新店；新店不再按GMV分层"),
    ("LT-02", "头部", "非新店 且 近30天GMV>=200,000 USD", "头部商家享保GMV与专属服务"),
    ("LT-03", "成长", "非新店 且 20,000<=近30天GMV<200,000 USD", "成长商家为平台扶持主力"),
    ("LT-04", "重算周期", "层级每月1日按上月数据重算，档案保留近3期", "本次基准日2025-11-01，判定用近30天数据"),
]:
    ws2.append(list(r))
autowidth(ws2, [10, 10, 70, 50]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
    ("商家池范围", "平台入驻母婴/亲子/家居类目商家28家（自营+第三方混合池的抽样管理池）"),
    ("违规积分", "当前累计违规积分；>=30进入冻结观察，20~29为合规预警区间（不判瓶颈）"),
    ("L2处罚", "L2=下架+扣分级处罚；近90天=2025-08-03~2025-11-01（含）"),
    ("L1警告", "L1=警告级，不计入L2统计，不直接触发合规瓶颈"),
    ("币种", "全部金额USD；GMV为全店口径（含广告归因与自然流量）"),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件01_商家主数据与分层规则.xlsx")); print("att01")

# ============================================================
# 附件02 商家经营指标台账（近30天）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "指标台账"
write_title(ws, "朵芽母婴跨境平台 Dooya · 商家经营指标台账（2025-10-02~10-31，28家）", 21)
hdr = ["商家ID", "商家名称", "主营类目", "近30天GMV(USD)", "订单数", "曝光PV", "点击PV",
       "AOV(USD)", "CTR", "CVR", "新客订单占比", "复购率", "退货率", "履约准时率",
       "平均发货时长(h)", "在售SKU数", "缺货天数", "广告花费(USD)", "广告归因GMV(USD)",
       "广告ROAS", "好评率"]
ws.append(hdr); style_header(ws, 2, len(hdr))
for d in MS:
    ws.append([d["mid"], d["name"], d["category"], f"{d['gmv']:,}", f"{d['orders']:,}",
               f"{d['impressions']:,}", f"{d['clicks']:,}",
               round(d["aov"], 1), f"{d['ctr']*100:.2f}%", f"{d['cvr']*100:.2f}%",
               f"{d['new_ratio']*100:.1f}%", f"{d['rep_rate']*100:.1f}%", f"{d['return_rate']*100:.1f}%",
               f"{d['ontime_rate']*100:.1f}%", d["handle_h"], d["skus"], d["stockout"],
               f"{d['ad_spend']:,}", f"{d['ad_gmv']:,}", f"{d['ad_roas']:.2f}", f"{d['review']:.1f}"])
autowidth(ws, [9, 18, 7, 13, 9, 13, 11, 10, 8, 8, 12, 9, 9, 11, 14, 10, 9, 13, 15, 9, 8])
wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["指标", "计算口径", "单位/说明"]); style_header(ws2, 1, 3)
for r in [
    ("GMV", "Σ日成交金额", "USD，全店口径"),
    ("订单数", "Σ成交订单", "单"),
    ("曝光PV/点击PV", "商品卡+广告位合计曝光/点击", "PV；CTR=点击/曝光"),
    ("AOV", "GMV/订单数", "USD"),
    ("CVR", "订单数/点击PV", "点击→下单转化率"),
    ("新客订单占比", "新客订单/订单数", "新客=近12个月无成交买家首单"),
    ("复购率", "复购订单/订单数", "复购订单=老买家再次成交订单"),
    ("退货率", "退货订单/订单数", "已确认退货口径"),
    ("履约准时率", "准时履约订单/订单数", "准时=SLA时效内妥投（大件48h/小件72h）"),
    ("平均发货时长", "Σ发货时长/发货单数", "小时，自商家接单至发货"),
    ("缺货天数", "近30天内至少1个主推SKU缺货的天数", "天，0~30"),
    ("广告花费/广告归因GMV", "平台广告产品消耗与归因成交", "USD；广告ROAS=归因GMV/花费"),
    ("好评率", "近30天评价中4星及以上占比", "%（按评价条数加权）"),
    ("层级", "按附件01 LT-01~04规则由GMV与入驻日期判定", "头部/成长/新店"),
]:
    ws2.append(list(r))
autowidth(ws2, [18, 60, 40]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, "附件02_商家经营指标台账.xlsx")); print("att02")

# ============================================================
# 附件03 类目经营基准
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "类目经营基准"
write_title(ws, "朵芽母婴跨境平台 Dooya · 类目经营基准（2025Q3平台大盘中位数，8基准组）", 9)
ws.append(["基准组", "覆盖类目", "CVR基准", "CVR瓶颈线(×0.8)", "AOV基准(USD)", "AOV瓶颈线(×0.85)", "复购率基准", "复购瓶颈线(×0.8)", "在售SKU下限"])
style_header(ws, 2, 9)
GNAME = {"耗材复购": "纸尿裤/湿巾/日用品/洗护/家居清洁", "高客单储备": "奶粉/辅食",
         "喂养": "奶瓶/辅食工具/吸管杯/水具", "家居寝具": "床品/床垫/睡袋/护栏",
         "玩具早教": "益智/感统/早教玩具", "孕产服饰": "孕产/服饰/寝具",
         "健康监测": "体温计/监测类", "综合": "综合母婴多类目"}
for g, b in W.GROUP_BENCH.items():
    ws.append([g, GNAME[g], f"{b['cvr']*100:.1f}%", f"{b['cvr']*0.8*100:.2f}%",
               f"{b['aov']:.0f}", f"{b['aov']*0.85:.1f}", f"{b['rep']:.2f}", f"{b['rep']*0.8:.3f}", b["sku_min"]])
ws.append([])
ws.append(["通用阈值", "履约准时率下限", "平均发货时长上限", "退货率上限", "缺货天数上限", "缺货天数口径", "备注", "", ""])
style_header(ws, ws.max_row, 9)
ws.append(["通用", "96%", "48小时", "10%", "5天/30天", "近30天内≥1主推SKU缺货的天数", "履约/退货/缺货阈值对全部基准组一致", "", ""])
autowidth(ws, [12, 26, 10, 14, 14, 10, 12, 12, 12]); wrap_all(ws, 3)
ws2 = wb.create_sheet("流量与履约通用基准")
ws2.append(["项目", "基准/阈值", "适用规则", "说明"]); style_header(ws2, 1, 4)
for r in [
    ("履约准时率下限", "96%", "BT-02", "低于96%判履约瓶颈"),
    ("平均发货时长上限", "48小时", "BT-02", "超过48h判履约瓶颈"),
    ("退货率上限", "10%", "BT-02", "超过10%判履约/售后瓶颈"),
    ("缺货天数上限", "5天/30天", "BT-03", "缺货>=5天判供给瓶颈"),
    ("层级曝光中位数", "按附件02曝光PV在各层级内取中位数", "BT-04", "头部/成长/新店分组；偶数个取中间两值平均；流量瓶颈=曝光<中位数×0.6"),
    ("违规积分", "合规瓶颈线=30；预警区间=20~29", "BT-01", "积分>=30或近90天L2处罚>=1次判合规瓶颈"),
]:
    ws2.append(list(r))
autowidth(ws2, [18, 50, 8, 60]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
    ("基准来源", "2025Q3平台大盘分品类中位数，按8个基准组聚合；瓶颈线=基准×规则系数（CVR×0.8/AOV×0.85/复购×0.8）"),
    ("基准组映射", "商家主营类目→基准组：纸尿裤/湿巾/日用品/洗护/家居清洁→耗材复购；奶粉/辅食→高客单储备；喂养/辅食喂养（含辅食/喂养复合类目）→喂养；家居/床品→家居寝具；玩具/早教玩具→玩具早教；孕产/服饰/寝具→孕产服饰；健康监测→健康监测；综合母婴/综合→综合"),
    ("中位数口径", "层级曝光中位数由附件02台账曝光PV列在同层级内计算，不在本表给出"),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件03_类目经营基准.xlsx")); print("att03")

# ============================================================
# 附件04 瓶颈诊断规则与干预建议
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "诊断规则"
write_title(ws, "商家增长瓶颈诊断规则 BT-01~07（2025-10-20版，按优先级判定）", 5)
ws.append(["优先级", "规则编号", "瓶颈类型", "判定条件（命中任一即触发）", "对应基准/阈值"])
style_header(ws, 2, 5)
BTROWS = [
    (1, "BT-01", "合规处罚瓶颈", "当前违规积分>=30，或近90天（2025-08-03起）发生L2及以上处罚", "积分/处罚记录见附件01"),
    (2, "BT-02", "履约服务瓶颈", "履约准时率<96%，或平均发货时长>48小时，或退货率>10%", "附件03通用基准"),
    (3, "BT-03", "货品供给瓶颈", "在售SKU数<类目基准下限，或近30天缺货天数>=5天", "附件03各组sku_min/缺货上限"),
    (4, "BT-04", "流量获取瓶颈", "曝光PV<同层级商家曝光中位数×0.6", "中位数由附件02曝光列按层级计算"),
    (5, "BT-05", "转化效率瓶颈", "CVR<类目基准×0.8", "附件03各组CVR基准"),
    (6, "BT-06", "价格力瓶颈", "AOV<类目基准×0.85", "附件03各组AOV基准"),
    (7, "BT-07", "复购留存瓶颈", "复购率<类目基准×0.8", "附件03各组复购率基准"),
]
for r in BTROWS:
    ws.append(list(r))
ws.append(["—", "—", "经营健康", "BT-01~07均未命中", "—"])
autowidth(ws, [8, 10, 16, 80, 40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("诊断口径与干预建议")
ws2.append(["规则编号", "瓶颈类型", "标准诊断口径", "成长任务/干预建议"]); style_header(ws2, 1, 4)
for bt, name in W.BT_NAME.items():
    if bt == "健康":
        continue
    ws2.append([bt, name, "按优先级顺序判定；主瓶颈=最先命中规则；可同时触发多条，须全部列出", W.BT_ADVICE[bt]])
ws2.append(["—", "经营健康", "BT-01~07均未命中", W.BT_ADVICE["健康"]])
ws2.append([])
ws2.append(["合规观察", "违规积分20~29且未触发BT-01", "列入合规观察名单，不判瓶颈但须纳入月度复查", "积分>=30或新增L2处罚即升级为BT-01"])
autowidth(ws2, [10, 16, 50, 80]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("分层策略")
ws3.append(["层级", "定义", "双11扶持策略（摘要）"]); style_header(ws3, 1, 3)
for r in [
    ("头部", "非新店且近30天GMV>=200,000 USD", "保GMV优先：流量倾斜+大促坑位+专属客户成功；合规问题一票否决"),
    ("成长", "非新店且20,000<=GMV<200,000 USD", "扶持主力：瓶颈诊断后定向赋能（流量/转化/复购/供给）；大促备货与广告共担"),
    ("新店", "入驻<90天或GMV<20,000 USD", "冷启动扶持：新店流量包+类目对标指导+合规前置审核；GMV破20,000转成长"),
]:
    ws3.append(list(r))
autowidth(ws3, [8, 46, 90]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件04_瓶颈诊断规则与干预建议.xlsx")); print("att04")

# ============================================================
# 附件05 双11商家扶持政策
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "双11扶持政策"
write_title(ws, "朵芽母婴跨境平台 Dooya · 双11商家扶持政策（2025-11-01发布）", 5)
ws.append(["政策项", "头部商家", "成长商家", "新店商家", "适用条件/说明"])
style_header(ws, 2, 5)
for r in [
    ("大促坑位", "首页焦点+类目榜TOP3保底", "类目榜冲刺位+搜索加权", "新店冷启流量包（曝光+30%）", "须层级判定通过且无BT-01"),
    ("广告共担", "广告费返5%（封顶2万）", "广告费返8%（封顶1.5万）", "广告费返10%（封顶8千）", "按层级与达标情况核销"),
    ("佣金优惠", "活动期佣金-1pct", "活动期佣金-2pct", "活动期佣金-3pct", "双11窗口2025-11-08~11-21"),
    ("合规门槛", "积分<20且近90天无L2", "积分<25", "积分<15", "任一不满足当期扶持资格暂停"),
    ("库存要求", "主推SKU可售>=21天", "主推SKU可售>=14天", "主推SKU可售>=7天", "缺货SKU不计入坑位"),
    ("服务等级", "专属客户成功经理", "分层客服群+周报", "新手任务清单+答疑", "按层级配置"),
]:
    ws.append(list(r))
autowidth(ws, [14, 30, 30, 30, 46]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["说明项", "内容"]); style_header(ws2, 1, 2)
for a, b in [
    ("政策窗口", "双11档期2025-11-08~11-21；黑五档期2025-11-28~12-02另行通知"),
    ("资格判定", "扶持资格以附件04诊断结果为准：BT-01商家当期扶持资格暂停，BT-02~07按干预任务验收后恢复"),
    ("数据基准", "层级与指标以2025-11-01分层判定为准，政策执行期内不调层"),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, "附件05_双11商家扶持政策.xlsx")); print("att05")

# ============================================================
# deliverable 《Q4商家增长瓶颈诊断报告.xlsx》
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "分层诊断总表"
write_title(ws, "朵芽母婴跨境平台 Dooya · Q4商家增长瓶颈诊断报告（基准日2025-11-01，诊断窗口2025-10-02~10-31）", 15)
ws.append(["商家ID", "商家名称", "主营类目", "层级", "近30天GMV(USD)", "订单数", "AOV", "CVR", "复购率",
           "曝光PV", "主要瓶颈", "全部触发瓶颈", "诊断依据（关键指标vs阈值）", "成长任务建议", "合规观察"])
style_header(ws, 2, 15)
for d in MS:
    basis = []
    if "BT-01" in d["flags"]:
        basis.append(f"积分{d['points']}≥30" if d["points"] >= 30 else f"近90天L2×{d['l2_90d']}")
    if "BT-02" in d["flags"]:
        if d["ontime_rate"] < 0.96: basis.append(f"准时率{d['ontime_rate']*100:.1f}%<96%")
        if d["handle_h"] > 48: basis.append(f"发货{d['handle_h']}h>48h")
        if d["return_rate"] > 0.10: basis.append(f"退货率{d['return_rate']*100:.1f}%>10%")
    if "BT-03" in d["flags"]:
        if d["skus"] < d["bench"]["sku_min"]: basis.append(f"SKU{d['skus']}<{d['bench']['sku_min']}")
        if d["stockout"] >= 5: basis.append(f"缺货{d['stockout']}天≥5")
    if "BT-04" in d["flags"]:
        basis.append(f"曝光{d['impressions']:,}<{d['tier_impr_median']*0.6:,.0f}(中位{d['tier_impr_median']:,.0f}×0.6)")
    if "BT-05" in d["flags"]:
        basis.append(f"CVR{d['cvr']*100:.2f}%<{d['bench']['cvr']*0.8*100:.2f}%")
    if "BT-06" in d["flags"]:
        basis.append(f"AOV{d['aov']:.1f}<{d['bench']['aov']*0.85:.1f}")
    if "BT-07" in d["flags"]:
        basis.append(f"复购率{d['rep_rate']*100:.1f}%<{d['bench']['rep']*0.8*100:.1f}%")
    if not basis:
        basis = ["BT-01~07均未命中"]
    adv = W.BT_ADVICE[d["primary"]] if d["primary"] != "健康" else W.BT_ADVICE["健康"]
    flags_str = "、".join(d["flags"]) if d["flags"] else "—"
    warn = "是" if d["warn_compliance"] else "否"
    ws.append([d["mid"], d["name"], d["category"], d["tier"], f"{d['gmv']:,}", f"{d['orders']:,}",
               f"{d['aov']:.1f}", f"{d['cvr']*100:.2f}%", f"{d['rep_rate']*100:.1f}%",
               f"{d['impressions']:,}", W.BT_NAME[d["primary"]], flags_str, "；".join(basis), adv, warn])
autowidth(ws, [9, 17, 12, 6, 12, 9, 8, 8, 9, 12, 14, 18, 52, 60, 9])
wrap_all(ws, 3)

ws2 = wb.create_sheet("瓶颈分布统计")
write_title(ws2, "瓶颈分布统计（按主瓶颈/层级/基准组）", 8)
ws2.append(["统计维度", "类别", "商家数", "占比", "GMV合计(USD)", "GMV占比", "主要商家", "说明"])
style_header(ws2, 2, 8)
tot_n = len(MS); tot_g = sum(d["gmv"] for d in MS)
from collections import Counter, defaultdict
prim = Counter(d["primary"] for d in MS)
for bt in ["BT-01","BT-02","BT-03","BT-04","BT-05","BT-06","BT-07","健康"]:
    members = [d for d in MS if d["primary"] == bt]
    g = sum(d["gmv"] for d in members)
    ws2.append(["主瓶颈", W.BT_NAME[bt], len(members), f"{len(members)/tot_n*100:.1f}%",
                f"{g:,}", f"{g/tot_g*100:.1f}%", "、".join(d["mid"] for d in members), "按优先级判定"])
for t in ["头部", "成长", "新店"]:
    members = [d for d in MS if d["tier"] == t]
    g = sum(d["gmv"] for d in members)
    bt_dist = Counter(d["primary"] for d in members)
    ws2.append(["层级", t, len(members), f"{len(members)/tot_n*100:.1f}%",
                f"{g:,}", f"{g/tot_g*100:.1f}%",
                "、".join(f"{W.BT_NAME[k]}×{v}" for k, v in bt_dist.most_common()), "层级×主瓶颈分布"])
for grp in W.GROUP_BENCH:
    members = [d for d in MS if d["group"] == grp]
    if not members: continue
    g = sum(d["gmv"] for d in members)
    bt_dist = Counter(d["primary"] for d in members)
    ws2.append(["基准组", grp, len(members), f"{len(members)/tot_n*100:.1f}%",
                f"{g:,}", f"{g/tot_g*100:.1f}%",
                "、".join(f"{W.BT_NAME[k]}×{v}" for k, v in bt_dist.most_common()), GNAME[grp]])
autowidth(ws2, [10, 14, 8, 8, 14, 9, 60, 30]); wrap_all(ws2, 3)

ws3 = wb.create_sheet("分层策略与扶持建议")
write_title(ws3, "分层策略与双11扶持衔接建议", 6)
ws3.append(["层级", "商家数", "GMV合计(USD)", "GMV占比", "主要瓶颈分布", "扶持策略建议"])
style_header(ws3, 2, 6)
for t in ["头部", "成长", "新店"]:
    members = [d for d in MS if d["tier"] == t]
    g = sum(d["gmv"] for d in members)
    bt_dist = Counter(d["primary"] for d in members)
    dist_str = "、".join(f"{W.BT_NAME[k]}×{v}" for k, v in bt_dist.most_common())
    if t == "头部":
        advice = "保GMV优先；M-1001合规整改完成前暂停新增坑位；其余头部商家健康，维持流量倾斜"
    elif t == "成长":
        advice = "瓶颈定向赋能：BT-02履约3家优先发货时效治理，BT-03供给3家补SKU/回补库存，BT-04流量3家做流量结构优化，BT-07复购3家启用召回"
    else:
        advice = "冷启动+合规前置：BT-01新店7家中5家须先完成整改恢复扶持资格；BT-04/05/06/07按任务清单验收"
    ws3.append([t, len(members), f"{g:,}", f"{g/tot_g*100:.1f}%", dist_str, advice])
autowidth(ws3, [8, 8, 14, 9, 60, 80]); wrap_all(ws3, 3)
ws3.append([])
ws3.append(["瓶颈类型", "涉及商家数", "标准干预任务（双11窗口内验收）"]); style_header(ws3, ws3.max_row, 3)
for bt in ["BT-01","BT-02","BT-03","BT-04","BT-05","BT-06","BT-07"]:
    members = [d for d in MS if d["primary"] == bt]
    ws3.append([W.BT_NAME[bt], len(members), W.BT_ADVICE[bt]])
autowidth(ws3, [16, 12, 90]); wrap_all(ws3, ws3.max_row)

ws4 = wb.create_sheet("口径说明")
ws4.append(["说明项", "内容"]); style_header(ws4, 1, 2)
for a, b in [
    ("诊断窗口", "2025-10-02~10-31近30天；基准日2025-11-01"),
    ("数据来源", "附件01~05；指标台账=附件02，基准=附件03，规则=附件04"),
    ("主瓶颈判定", "按BT-01~07优先级顺序，最先命中者为主瓶颈；全部命中项列入'全部触发瓶颈'"),
    ("曝光中位数", "同层级曝光中位数由附件02曝光PV列计算（头部8,911,080/成长1,407,571/新店612,655）"),
    ("合规观察", "违规积分20~29且未触发BT-01的商家列入观察：" + "、".join(d["mid"] for d in MS if d["warn_compliance"])),
    ("扶持衔接", "BT-01商家当期双11扶持资格暂停（附件05合规门槛）；其余按干预任务验收恢复"),
]:
    ws4.append([a, b])
autowidth(ws4, [14, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(DEL, "Q4商家增长瓶颈诊断报告.xlsx")); print("deliverable done")

# derived.json 供 spec 生成
derived = {
    "asof": "2025-11-01", "window": "2025-10-02~10-31",
    "tier_median": {t: D[[k for k,v in D.items() if v['tier']==t][0]]["tier_impr_median"] for t in ["头部","成长","新店"]},
    "tier_dist": {t: sum(1 for d in MS if d["tier"]==t) for t in ["头部","成长","新店"]},
    "primary_dist": {k: sum(1 for d in MS if d["primary"]==k) for k in ["BT-01","BT-02","BT-03","BT-04","BT-05","BT-06","BT-07","健康"]},
    "gmv_total": tot_g,
    "warn": [d["mid"] for d in MS if d["warn_compliance"]],
    "merchants": [{k: d[k] for k in ["mid","name","category","group","tier","gmv","orders","aov","cvr","rep_rate","impressions","tier_impr_median","flags","primary","warn_compliance","points","l2_90d","handle_h","stockout","skus","return_rate","ontime_rate","new_ratio","ad_roas","ad_ratio","review"]} for d in MS],
}
json.dump(derived, open(os.path.join(TMP, "derived.json"), "w"), ensure_ascii=False, indent=1, default=str)
print("derived.json written")
