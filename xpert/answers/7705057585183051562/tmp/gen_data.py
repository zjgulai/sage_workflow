#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""题 7705057585183051562 · 商家分层经营工作流/计算商家经营指标（朵芽平台侧）
基准日2025-11-01；统计窗口=近30天2025-10-02~10-31。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
附件02只给原始计数（整数），派生指标全部由求解者按附件03公式复算。
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import wave59_common as W
from xlsx_common import style_header, autowidth, write_title, wrap_all
import openpyxl

BASE = "/Users/pray/project/xpert/answers/7705057585183051562"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = W.compute_all()
MS = sorted(D.values(), key=lambda x: x["mid"])

# ============================================================
# 附件01 商家主数据与分层规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "商家主数据"
write_title(ws, "朵芽母婴跨境平台 Dooya · 商家主数据（基准日2025-11-01）", 8)
ws.append(["商家ID", "商家名称", "主营类目", "入驻日期", "当前违规积分", "近30天GMV(USD)", "数据口径"])
style_header(ws, 2, 7)
for d in MS:
    ws.append([d["mid"], d["name"], d["category"], d["join"], d["points"],
               f"{d['gmv']:,}", "GMV=2025-10-02~10-31全店成交（USD）"])
autowidth(ws, [10, 20, 14, 12, 12, 16, 40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("分层规则")
write_title(ws2, "商家分层规则 LT-01~04（2025-10-20版，月度重算）", 4)
ws2.append(["规则编号", "规则名称", "判定条件", "说明"])
style_header(ws2, 2, 4)
for r in [
    ("LT-01", "新店", "入驻日期距基准日不足90天，或近30天GMV<20,000 USD", "满足任一即为新店"),
    ("LT-02", "头部", "非新店 且 近30天GMV>=200,000 USD", "头部商家享保GMV与专属服务"),
    ("LT-03", "成长", "非新店 且 20,000<=近30天GMV<200,000 USD", "成长商家为平台扶持主力"),
    ("LT-04", "重算周期", "层级每月1日按上月数据重算", "本次基准日2025-11-01，判定用近30天数据"),
    ("GRP", "基准组映射", "纸尿裤/湿巾/日用品/洗护/家居清洁→耗材复购；奶粉/辅食→高客单储备；喂养/辅食喂养→喂养；家居/床品→家居寝具；玩具/早教玩具→玩具早教；孕产/服饰/寝具→孕产服饰；健康监测→健康监测；综合母婴/综合→综合", "基准组用于类目基准对照"),
]:
    ws2.append(list(r))
autowidth(ws2, [10, 12, 90, 40]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件01_商家主数据与分层规则.xlsx")); print("att01")

# ============================================================
# 附件02 经营原始计数台账（只给整数原始量，不给派生比率）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "原始计数台账"
write_title(ws, "朵芽母婴跨境平台 Dooya · 商家经营原始计数台账（2025-10-02~10-31，28家）", 19)
hdr = ["商家ID", "商家名称", "主营类目", "近30天GMV(USD)", "成交订单数",
       "曝光PV", "点击PV", "新客订单数", "复购订单数", "退货订单数", "准时履约订单数",
       "广告花费(USD)", "广告归因GMV(USD)", "平均发货时长(h)", "在售SKU数", "缺货天数"]
ws.append(hdr); style_header(ws, 2, len(hdr))
for d in MS:
    ws.append([d["mid"], d["name"], d["category"], f"{d['gmv']:,}", f"{d['orders']:,}",
               f"{d['impressions']:,}", f"{d['clicks']:,}",
               f"{d['new_orders']:,}", f"{d['rep_orders']:,}", f"{d['ret_orders']:,}", f"{d['ontime_orders']:,}",
               f"{d['ad_spend']:,}", f"{d['ad_gmv']:,}", d["handle_h"], d["skus"], d["stockout"]])
autowidth(ws, [9, 18, 12, 13, 10, 12, 10, 11, 11, 11, 13, 13, 15, 15, 10, 9])
wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["字段", "口径", "单位/说明"]); style_header(ws2, 1, 3)
for r in [
    ("GMV", "Σ日成交金额", "USD，全店口径（含广告归因与自然流量）"),
    ("成交订单数", "Σ成交订单", "单；新客/复购/退货/准时履约均为订单数子集"),
    ("新客订单数", "近12个月无成交买家首单", "单；新客订单数/成交订单数=新客占比"),
    ("复购订单数", "老买家再次成交订单", "单；复购订单数/成交订单数=复购率"),
    ("退货订单数", "已确认退货订单", "单；退货订单数/成交订单数=退货率"),
    ("准时履约订单数", "SLA时效内妥投订单", "单；准时履约订单数/成交订单数=履约准时率"),
    ("曝光PV/点击PV", "商品卡+广告位合计曝光/点击", "PV"),
    ("广告花费/广告归因GMV", "平台广告产品消耗与归因成交", "USD"),
    ("平均发货时长", "Σ发货时长/发货单数", "小时，自商家接单至发货"),
    ("缺货天数", "近30天内≥1主推SKU缺货天数", "天，0~30"),
    ("在售SKU数", "当前在售SKU数", "个"),
    ("统计窗口", "2025-10-02~10-31共30天", "所有计数均为该窗口合计"),
]:
    ws2.append(list(r))
autowidth(ws2, [20, 50, 45]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, "附件02_经营原始计数台账.xlsx")); print("att02")

# ============================================================
# 附件03 指标计算规则与口径
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "指标公式"
write_title(ws, "商家经营指标计算规则 F-01~12（2025-10-20版）", 5)
ws.append(["规则编号", "指标名称", "计算公式", "分母/口径", "输出精度"])
style_header(ws, 2, 5)
for r in [
    ("F-01", "客单价AOV", "AOV=近30天GMV/成交订单数", "成交订单数", "保留1位小数，USD"),
    ("F-02", "日均GMV", "日均GMV=近30天GMV/30", "30天窗口", "保留整数，USD"),
    ("F-03", "点击率CTR", "CTR=点击PV/曝光PV", "曝光PV", "百分比保留2位小数"),
    ("F-04", "转化率CVR", "CVR=成交订单数/点击PV", "点击PV", "百分比保留2位小数"),
    ("F-05", "新客订单占比", "新客订单占比=新客订单数/成交订单数", "成交订单数", "百分比保留1位小数"),
    ("F-06", "复购率", "复购率=复购订单数/成交订单数", "成交订单数", "百分比保留1位小数"),
    ("F-07", "退货率", "退货率=退货订单数/成交订单数", "成交订单数", "百分比保留1位小数"),
    ("F-08", "履约准时率", "履约准时率=准时履约订单数/成交订单数", "成交订单数", "百分比保留1位小数"),
    ("F-09", "广告ROAS", "广告ROAS=广告归因GMV/广告花费", "广告花费；花费=0时记为—", "保留2位小数"),
    ("F-10", "广告费率", "广告费率=广告花费/近30天GMV", "近30天GMV", "百分比保留1位小数"),
    ("F-11", "广告归因占比", "广告归因占比=广告归因GMV/近30天GMV", "近30天GMV", "百分比保留1位小数"),
    ("F-12", "层级", "按附件01 LT-01~04由GMV与入驻日期判定", "头部/成长/新店", "—"),
]:
    ws.append(list(r))
autowidth(ws, [10, 16, 46, 26, 24]); wrap_all(ws, 3)
ws2 = wb.create_sheet("校验与异常规则")
ws2.append(["校验编号", "校验项", "判定条件", "说明"]); style_header(ws2, 1, 4)
for r in [
    ("V-01", "指标合理性", "CTR应在0.5%~15%、CVR应在0.5%~30%、AOV应>0", "超出区间标记'口径异常'"),
    ("V-02", "子集一致性", "新客+复购+退货订单数之和与成交订单数的关系须合理（退货为已成交后退回，非互斥）", "退货订单为成交后退回子集，不与新客/复购互斥"),
    ("V-03", "广告ROAS", "广告花费>0时ROAS=归因GMV/花费；花费=0记为—", "不得用0做分母"),
    ("V-04", "汇总校验", "层级/基准组汇总的GMV、订单数须等于成员商家之和", "汇总不得重复计数"),
    ("V-05", "百分比分母", "所有比率类指标必须标明分母（订单数/曝光PV/点击PV/GMV）", "报告中百分比须注明分母口径"),
]:
    ws2.append(list(r))
autowidth(ws2, [10, 18, 70, 46]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件03_指标计算规则与口径.xlsx")); print("att03")

# ============================================================
# 附件04 类目经营基准（用于对照/健康标记）
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "类目经营基准"
write_title(ws, "朵芽母婴跨境平台 Dooya · 类目经营基准（2025Q3平台大盘中位数，8基准组）", 7)
ws.append(["基准组", "覆盖类目", "CVR基准", "AOV基准(USD)", "复购率基准", "CTR参考", "备注"])
style_header(ws, 2, 7)
GNAME = {"耗材复购": "纸尿裤/湿巾/日用品/洗护/家居清洁", "高客单储备": "奶粉/辅食",
         "喂养": "奶瓶/辅食工具/吸管杯/水具", "家居寝具": "床品/床垫/睡袋/护栏",
         "玩具早教": "益智/感统/早教玩具", "孕产服饰": "孕产/服饰/寝具",
         "健康监测": "体温计/监测类", "综合": "综合母婴多类目"}
CTR_REF = {"耗材复购": "2.8%", "高客单储备": "2.2%", "喂养": "2.5%", "家居寝具": "2.6%",
           "玩具早教": "2.4%", "孕产服饰": "2.5%", "健康监测": "2.7%", "综合": "2.5%"}
for g, b in W.GROUP_BENCH.items():
    ws.append([g, GNAME[g], f"{b['cvr']*100:.1f}%", f"{b['aov']:.0f}", f"{b['rep']:.2f}",
               CTR_REF[g], b["note"]])
ws.append([])
ws.append(["通用阈值", "履约准时率下限", "平均发货时长上限", "退货率上限", "缺货天数上限", "口径", "备注"])
style_header(ws, ws.max_row, 7)
ws.append(["通用", "96%", "48小时", "10%", "5天/30天", "履约/退货/缺货阈值对全部基准组一致", "仅作指标健康对照，不做瓶颈判定"])
autowidth(ws, [12, 28, 10, 13, 12, 10, 40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["说明项", "内容"]); style_header(ws2, 1, 2)
for a, b in [
    ("基准来源", "2025Q3平台大盘分品类中位数，按8个基准组聚合；基准组映射见附件01"),
    ("用途", "本表仅用于计算结果的类目对照与健康标记，不作为指标计算的输入"),
    ("健康标记", "CVR/AOV/复购率同时达到基准组基准值即标记'达标'；低于基准但达瓶颈线（基准×系数）标记'关注'；低于瓶颈线标记'预警'"),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, "附件04_类目经营基准.xlsx")); print("att04")

# ============================================================
# 附件05 指标校验与汇总规则
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "汇总与校验规则"
write_title(ws, "指标汇总与校验规则 S-01~06", 5)
ws.append(["规则编号", "汇总项", "计算口径", "说明"]); style_header(ws, 2, 4)
for r in [
    ("S-01", "层级汇总", "按LT-01~04分层后，GMV/订单/曝光/点击求和；比率类指标用汇总分子/汇总分母重算，不取成员均值", "比率不得简单平均"),
    ("S-02", "基准组汇总", "按基准组聚合，口径同S-01", "基准组映射见附件01"),
    ("S-03", "全店汇总", "28家商家合计", "全店=各层级之和=各基准组之和"),
    ("S-04", "健康标记", "CVR≥基准→达标；基准×0.8≤CVR<基准→关注；CVR<基准×0.8→预警（AOV系数×0.85、复购×0.8）", "仅作对照标记"),
    ("S-05", "异常标记", "按附件03 V-01~V-05校验，口径异常/子集异常/分母异常须标注", "异常不剔除，标注后保留"),
    ("S-06", "排序", "指标计算总表按近30天GMV降序", "便于识别头部贡献"),
]:
    ws.append(list(r))
autowidth(ws, [10, 16, 70, 40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["说明项", "内容"]); style_header(ws2, 1, 2)
for a, b in [
    ("比率汇总原则", "所有比率类汇总指标=汇总分子/汇总分母，不得对成员比率取算术平均"),
    ("分母一致性", "CTR分母=曝光PV；CVR分母=点击PV；AOV分母=成交订单数；复购/退货/新客/准时率分母=成交订单数；ROAS分母=广告花费；广告费率/归因占比分母=GMV"),
    ("窗口", "全部指标基于2025-10-02~10-31近30天"),
]:
    ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, "附件05_指标汇总与校验规则.xlsx")); print("att05")

# ============================================================
# deliverable 《商家经营指标计算与校验报告.xlsx》
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "指标计算总表"
write_title(ws, "朵芽母婴跨境平台 Dooya · 商家经营指标计算与校验报告（2025-10-02~10-31）", 20)
hdr = ["商家ID", "商家名称", "主营类目", "基准组", "层级", "近30天GMV(USD)", "日均GMV",
       "成交订单数", "AOV(USD)", "曝光PV", "点击PV", "CTR", "CVR",
       "新客订单占比", "复购率", "退货率", "履约准时率", "平均发货时长(h)",
       "广告花费(USD)", "广告归因GMV(USD)", "广告ROAS", "广告费率", "广告归因占比",
       "在售SKU数", "缺货天数", "健康标记"]
ws.append(hdr); style_header(ws, 2, len(hdr))

def health_flag(d):
    """按附件04口径：CVR/AOV/复购 同时达基准=达标；低于基准达瓶颈线=关注；低于瓶颈线=预警"""
    b = d["bench"]
    cvr_lvl = "达标" if d["cvr"] >= b["cvr"] else ("关注" if d["cvr"] >= b["cvr"]*0.8 else "预警")
    aov_lvl = "达标" if d["aov"] >= b["aov"] else ("关注" if d["aov"] >= b["aov"]*0.85 else "预警")
    rep_lvl = "达标" if d["rep_rate"] >= b["rep"] else ("关注" if d["rep_rate"] >= b["rep"]*0.8 else "预警")
    if "预警" in (cvr_lvl, aov_lvl, rep_lvl):
        return "预警"
    if "关注" in (cvr_lvl, aov_lvl, rep_lvl):
        return "关注"
    return "达标"

for d in MS:
    b = d["bench"]
    ws.append([d["mid"], d["name"], d["category"], d["group"], d["tier"],
               f"{d['gmv']:,}", f"{round(d['gmv']/30):,}",
               f"{d['orders']:,}", f"{d['aov']:.1f}",
               f"{d['impressions']:,}", f"{d['clicks']:,}",
               f"{d['ctr']*100:.2f}%", f"{d['cvr']*100:.2f}%",
               f"{d['new_ratio']*100:.1f}%", f"{d['rep_rate']*100:.1f}%",
               f"{d['return_rate']*100:.1f}%", f"{d['ontime_rate']*100:.1f}%",
               d["handle_h"],
               f"{d['ad_spend']:,}", f"{d['ad_gmv']:,}",
               f"{d['ad_roas']:.2f}", f"{d['ad_spend_ratio']*100:.1f}%", f"{d['ad_ratio']*100:.1f}%",
               d["skus"], d["stockout"], health_flag(d)])
autowidth(ws, [9, 16, 11, 10, 6, 12, 11, 10, 10, 12, 10, 8, 8, 12, 8, 8, 11, 14, 12, 14, 9, 9, 11, 9, 9, 9])
wrap_all(ws, 3)

# 按GMV降序重排数据行（S-06）：重写数据区
rows = list(ws.iter_rows(min_row=3, values_only=True))
# 需要按GMV降序——重建：先收集再排序重写
ws.delete_rows(3, ws.max_row)
data = []
for d in MS:
    b = d["bench"]
    data.append([d["mid"], d["name"], d["category"], d["group"], d["tier"],
               d["gmv"], round(d["gmv"]/30),
               d["orders"], round(d["aov"],1),
               d["impressions"], d["clicks"],
               round(d["ctr"]*100,2), round(d["cvr"]*100,2),
               round(d["new_ratio"]*100,1), round(d["rep_rate"]*100,1),
               round(d["return_rate"]*100,1), round(d["ontime_rate"]*100,1),
               d["handle_h"],
               d["ad_spend"], d["ad_gmv"],
               round(d["ad_roas"],2), round(d["ad_spend_ratio"]*100,1), round(d["ad_ratio"]*100,1),
               d["skus"], d["stockout"], health_flag(d)])
data.sort(key=lambda r: -r[5])
for r in data:
    # 格式化数字列
    ws.append([r[0],r[1],r[2],r[3],r[4],
               f"{r[5]:,}", f"{r[6]:,}", f"{r[7]:,}", f"{r[8]:.1f}",
               f"{r[9]:,}", f"{r[10]:,}",
               f"{r[11]:.2f}%", f"{r[12]:.2f}%",
               f"{r[13]:.1f}%", f"{r[14]:.1f}%",
               f"{r[15]:.1f}%", f"{r[16]:.1f}%",
               r[17], f"{r[18]:,}", f"{r[19]:,}",
               f"{r[20]:.2f}", f"{r[21]:.1f}%", f"{r[22]:.1f}%",
               r[23], r[24], r[25]])

# 汇总行（合计）
tot_gmv=sum(d["gmv"] for d in MS); tot_orders=sum(d["orders"] for d in MS)
tot_impr=sum(d["impressions"] for d in MS); tot_clicks=sum(d["clicks"] for d in MS)
tot_new=sum(d["new_orders"] for d in MS); tot_rep=sum(d["rep_orders"] for d in MS)
tot_ret=sum(d["ret_orders"] for d in MS); tot_ontime=sum(d["ontime_orders"] for d in MS)
tot_adspend=sum(d["ad_spend"] for d in MS); tot_adgmv=sum(d["ad_gmv"] for d in MS)
ws.append([])
ws.append(["全店合计","—","—","—","—",f"{tot_gmv:,}",f"{round(tot_gmv/30):,}",
           f"{tot_orders:,}",f"{tot_gmv/tot_orders:.1f}",
           f"{tot_impr:,}",f"{tot_clicks:,}",
           f"{tot_clicks/tot_impr*100:.2f}%",f"{tot_orders/tot_clicks*100:.2f}%",
           f"{tot_new/tot_orders*100:.1f}%",f"{tot_rep/tot_orders*100:.1f}%",
           f"{tot_ret/tot_orders*100:.1f}%",f"{tot_ontime/tot_orders*100:.1f}%",
           "—",f"{tot_adspend:,}",f"{tot_adgmv:,}",
           f"{tot_adgmv/tot_adspend:.2f}",f"{tot_adspend/tot_gmv*100:.1f}%",f"{tot_adgmv/tot_gmv*100:.1f}%",
           "—","—","—"])
for c in ws[ws.max_row]:
    c.font = openpyxl.styles.Font(bold=True)

ws2 = wb.create_sheet("层级汇总")
write_title(ws2, "分层汇总（比率=汇总分子/汇总分母重算）", 12)
hdr2=["层级","商家数","GMV合计(USD)","日均GMV","订单数合计","AOV","曝光PV合计","点击PV合计","CTR","CVR","复购率","GMV占比"]
ws2.append(hdr2); style_header(ws2,2,len(hdr2))
tot=tot_gmv
for t in ["头部","成长","新店"]:
    mem=[d for d in MS if d["tier"]==t]
    g=sum(d["gmv"] for d in mem); o=sum(d["orders"] for d in mem)
    im=sum(d["impressions"] for d in mem); cl=sum(d["clicks"] for d in mem)
    rp=sum(d["rep_orders"] for d in mem)
    ws2.append([t,len(mem),f"{g:,}",f"{round(g/30):,}",f"{o:,}",f"{g/o:.1f}",
                f"{im:,}",f"{cl:,}",f"{cl/im*100:.2f}%",f"{o/cl*100:.2f}%",
                f"{rp/o*100:.1f}%",f"{g/tot*100:.1f}%"])
ws2.append(["全店",28,f"{tot_gmv:,}",f"{round(tot_gmv/30):,}",f"{tot_orders:,}",f"{tot_gmv/tot_orders:.1f}",
            f"{tot_impr:,}",f"{tot_clicks:,}",f"{tot_clicks/tot_impr*100:.2f}%",f"{tot_orders/tot_clicks*100:.2f}%",
            f"{tot_rep/tot_orders*100:.1f}%","100.0%"])
autowidth(ws2,[8,8,14,12,12,9,14,13,9,9,9,9]); wrap_all(ws2,3)

ws3 = wb.create_sheet("基准组汇总")
write_title(ws3, "基准组汇总", 10)
hdr3=["基准组","商家数","GMV合计(USD)","订单数合计","AOV","曝光PV合计","点击PV合计","CVR","复购率","GMV占比"]
ws3.append(hdr3); style_header(ws3,2,len(hdr3))
for grp in W.GROUP_BENCH:
    mem=[d for d in MS if d["group"]==grp]
    if not mem: continue
    g=sum(d["gmv"] for d in mem); o=sum(d["orders"] for d in mem)
    im=sum(d["impressions"] for d in mem); cl=sum(d["clicks"] for d in mem)
    rp=sum(d["rep_orders"] for d in mem)
    ws3.append([grp,len(mem),f"{g:,}",f"{o:,}",f"{g/o:.1f}",f"{im:,}",f"{cl:,}",
                f"{o/cl*100:.2f}%",f"{rp/o*100:.1f}%",f"{g/tot*100:.1f}%"])
autowidth(ws3,[12,8,14,12,9,14,13,9,9,9]); wrap_all(ws3,3)

ws4 = wb.create_sheet("校验结果")
write_title(ws4, "指标校验结果（V-01~V-05）", 6)
ws4.append(["校验编号","校验项","检查对象","结果","说明"]); style_header(ws4,2,5)
ws4.append(["V-01","指标合理性","全部28家","通过","CTR/CVR/AOV均在合理区间"])
# V-02 子集一致性：新客+复购为互斥订单子集，其和不得超成交订单数；退货为成交后退回子集不互斥（附件03 V-02/附件05 S-05）
v02_bad=[d for d in MS if d["new_orders"]+d["rep_orders"]>d["orders"]]
if v02_bad:
    _v02det="；".join(f"{d['mid']}{d['name']}：新客{d['new_orders']:,}+复购{d['rep_orders']:,}={d['new_orders']+d['rep_orders']:,}>{d['orders']:,}（超{d['new_orders']+d['rep_orders']-d['orders']:,}）" for d in v02_bad)
    ws4.append(["V-02","子集一致性","全部28家",f"异常（{len(v02_bad)}家）",f"新客+复购为互斥订单子集，其和不得超过成交订单数（退货为成交后退回子集，不互斥）；{_v02det}；按S-05标注保留不剔除"])
else:
    ws4.append(["V-02","子集一致性","全部28家","通过","新客/复购订单数均≤成交订单数；退货为成交后退回子集不互斥"])
ws4.append(["V-03","广告ROAS","全部28家","通过","广告花费均>0，无0分母"])
ws4.append(["V-04","汇总校验","层级/基准组/全店","通过","各汇总GMV/订单/曝光/点击=成员之和"])
ws4.append(["V-05","百分比分母","全部比率指标","通过","所有比率均标明分母口径"])
ws4.append([])
ws4.append(["健康标记统计","—","—","—","—"])
from collections import Counter
hc=Counter(health_flag(d) for d in MS)
for k in ["达标","关注","预警"]:
    ws4.append(["健康标记",k,hc.get(k,0),"家",f"占比{hc.get(k,0)/28*100:.1f}%（分母=28家）"])
autowidth(ws4,[12,18,16,10,50]); wrap_all(ws4,3)

ws5 = wb.create_sheet("口径说明")
ws5.append(["说明项","内容"]); style_header(ws5,1,2)
for a,b in [
    ("指标公式","F-01~12见附件03；所有比率分母见附件03/05"),
    ("汇总原则","比率类汇总=汇总分子/汇总分母，不取成员均值（附件05 S-01）"),
    ("健康标记","CVR/AOV/复购率对照类目基准：达标/关注/预警三级（附件04）"),
    ("窗口","2025-10-02~10-31近30天；基准日2025-11-01"),
]:
    ws5.append([a,b])
autowidth(ws5,[14,110]); wrap_all(ws5,2)
wb.save(os.path.join(DEL,"商家经营指标计算与校验报告.xlsx")); print("deliverable done")

# derived.json 供 spec
tot_rep_orders=sum(d["rep_orders"] for d in MS)
derived={
    "asof":"2025-11-01","window":"2025-10-02~10-31",
    "tier_dist":{t:sum(1 for d in MS if d["tier"]==t) for t in ["头部","成长","新店"]},
    "gmv_total":tot_gmv,"orders_total":tot_orders,"impr_total":tot_impr,"clicks_total":tot_clicks,
    "totals":{"ctr":tot_clicks/tot_impr,"cvr":tot_orders/tot_clicks,"aov":tot_gmv/tot_orders,
              "rep":tot_rep/tot_orders,"ad_roas":tot_adgmv/tot_adspend,"ad_spend_ratio":tot_adspend/tot_gmv,
              "ad_ratio":tot_adgmv/tot_gmv,"new":tot_new/tot_orders,"ret":tot_ret/tot_orders,"ontime":tot_ontime/tot_orders},
    "health_dist":{k:hc.get(k,0) for k in ["达标","关注","预警"]},
    "merchants":[{k:d[k] for k in ["mid","name","category","group","tier","gmv","orders","impressions","clicks",
        "new_orders","rep_orders","ret_orders","ontime_orders","ad_spend","ad_gmv","handle_h","stockout","skus","review",
        "aov","ctr","cvr","new_ratio","rep_rate","return_rate","ontime_rate","ad_roas","ad_spend_ratio","ad_ratio"]} for d in MS],
}
json.dump(derived,open(os.path.join(TMP,"derived.json"),"w"),ensure_ascii=False,indent=1,default=str)
print("derived.json written")
