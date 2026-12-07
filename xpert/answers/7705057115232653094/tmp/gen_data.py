#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705057115232653094 定义品类角色定位：生成5份附件 + deliverable + stats.json
# 所有 golden 数字由本脚本实际计算，保证可由附件复算。
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705057115232653094"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
SHARED = "/Users/pray/project/xpert/answers/_shared/data/SKU总表.xlsx"

# ------------------------------------------------------------------
# 1) 品类经营指标（附件01口径，财务经营月报汇总，已含退款与平台费用）
#    gmv_wan=近12月GMV(万美元) margin=综合毛利率% yoy=GMV同比%
#    turnover=库存周转天数 aged180=库龄>180天占比%
# ------------------------------------------------------------------
CATS = [
    # name        gmv   margin  yoy   turnover  aged180
    ("消耗品", 420.0, 42.8, 12.0,  45,  9.0),
    ("喂养",   260.0, 48.2, 18.0,  60, 10.0),
    ("家居",   310.0, 48.3,  6.0,  75, 12.0),
    ("出行",   380.0, 49.5,  9.0,  95,  8.0),
    ("洗护",   190.0, 45.5,  4.0,  55, 15.0),
    ("玩具",   150.0, 43.8, -3.0,  90, 18.0),
    ("健康",    80.0, 51.2, 22.0,  50,  5.0),
    ("配件",    60.0, 48.5, -8.0, 100, 22.0),
    ("服饰",    90.0, 41.5, 30.0,  70, 14.0),
]

# ------------------------------------------------------------------
# 2) 市场格局（附件02口径，外部市场研究）
#    mkt=市场增速% share=我方市场份额% tam=TAM(亿美元) cr3=CR3集中度%
# ------------------------------------------------------------------
MKT = {
    "消耗品": dict(mkt=9.0,  share=6.2,  tam=68.0, cr3=41, comp="Pampers/HAK/Huggies", note="存量红海，价格战激烈，复购粘性强"),
    "喂养":   dict(mkt=14.0, share=4.1,  tam=45.0, cr3=38, comp="Philips Avent/Dr. Brown's/b.box", note="防胀气奶瓶赛道持续升级"),
    "家居":   dict(mkt=5.0,  share=3.4,  tam=52.0, cr3=35, comp="Dream On Me/DaVinci/Graco", note="床垫与床品需求稳定，换季波动"),
    "出行":   dict(mkt=7.0,  share=5.8,  tam=38.0, cr3=44, comp="UPPAbaby/Bugaboo/JOOLA", note="大件高客单，头程物流成本敏感"),
    "洗护":   dict(mkt=6.0,  share=7.5,  tam=30.0, cr3=33, comp="Johnson's/mustela/好孩子", note="二类械字号门槛高，功效宣称受限"),
    "玩具":   dict(mkt=11.0, share=2.8,  tam=120.0, cr3=29, comp="VTech/Fisher-Price/LEGO", note="品类高度分散，节庆驱动明显"),
    "健康":   dict(mkt=25.0, share=3.1,  tam=22.0, cr3=25, comp="Frida/Medisana/Omron(婴幼儿监测)", note="智能监测新兴赛道，认证要求高"),
    "配件":   dict(mkt=-2.0, share=8.5,  tam=9.0, cr3=52, comp="雨具/配件杂牌为主", note="雨罩等季节性配件需求萎缩"),
    "服饰":   dict(mkt=28.0, share=1.2,  tam=35.0, cr3=30, comp="Carter's/Pingino/PatPat", note="孕产+婴童服饰高速增长，我方刚起步"),
}

# ------------------------------------------------------------------
# 3) 角色判定规则（与附件04一致，脚本内同口径复算）
#    顺序：清仓->培育->流量->明星->利润->防御，首个命中即定角色
# ------------------------------------------------------------------
ROLE_ORDER = ["清仓品", "培育品", "流量品", "明星品", "利润品", "防御品"]
ROLE_WEIGHT = {"明星品": 1.3, "培育品": 1.2, "流量品": 0.9, "利润品": 1.0, "防御品": 0.8, "清仓品": 0.2}
TURNOVER_TARGET = {"明星品": 75, "利润品": 90, "流量品": 60, "培育品": 120, "防御品": 100, "清仓品": None}  # None=冻结补货
BUDGET_TOTAL = 6_000_000.0  # 2026全年品牌广告与内容投放预算 USD

def assign_role(gmv, margin, yoy, mkt, share, aged180):
    total = sum(c[1] for c in CATS)
    share_cat = gmv / total * 100
    if yoy < -5 and aged180 >= 15:
        return "清仓品", "CR-03"
    if mkt >= 20 and share <= 5:
        return "培育品", "CR-04"
    if margin <= 44 and share_cat >= 12:
        return "流量品", "CR-05"
    if yoy >= 15 and margin >= 48:
        return "明星品", "CR-06"
    if margin >= 48:
        return "利润品", "CR-07"
    return "防御品", "CR-08"

# ------------------------------------------------------------------
# 4) 读共享 SKU总表，聚合每类目 SKU 结构
# ------------------------------------------------------------------
wb = openpyxl.load_workbook(SHARED, data_only=True)
ws = wb["SKU总表"]
sku_rows = [r for r in ws.iter_rows(min_row=3, values_only=True) if r[0]]
cat_stat = {}   # cat -> dict(total, lifecycle counts, risk_high, risk_mid, names)
for r in sku_rows:
    code, name, c1, c2, life, cost, price, wt, vol, fba, gm, risk = r
    st = cat_stat.setdefault(c1, dict(total=0, 成长期=0, 成熟期=0, 季节性=0,
                                    risk_high=0, risk_mid=0, skus=[]))
    st["total"] += 1
    st[life] = st.get(life, 0) + 1
    if risk == "高": st["risk_high"] += 1
    elif risk == "中": st["risk_mid"] += 1
    st["skus"].append(code)

# ------------------------------------------------------------------
# 5) 计算全部派生指标
# ------------------------------------------------------------------
total_gmv = sum(c[1] for c in CATS)          # 万美元
results = []
for name, gmv, margin, yoy, turnover, aged180 in CATS:
    m = MKT[name]
    role, rule = assign_role(gmv, margin, yoy, m["mkt"], m["share"], aged180)
    share_cat = gmv / total_gmv * 100
    results.append(dict(name=name, gmv=gmv, margin=margin, yoy=yoy,
                        mkt=m["mkt"], share=m["share"], turnover=turnover,
                        aged180=aged180, share_cat=share_cat, role=role, rule=rule,
                        tam=m["tam"], cr3=m["cr3"], comp=m["comp"], note=m["note"],
                        st=cat_stat.get(name)))

# 预算分配：预算 = 总预算 × (GMV×权重)/Σ(GMV×权重)
weighted = {r["name"]: r["gmv"] * ROLE_WEIGHT[r["role"]] for r in results}
w_sum = sum(weighted.values())
for r in results:
    r["budget"] = BUDGET_TOTAL * weighted[r["name"]] / w_sum

# 角色汇总
role_agg = {}
for r in results:
    a = role_agg.setdefault(r["role"], dict(n=0, gmv=0.0))
    a["n"] += 1; a["gmv"] += r["gmv"]
for k, a in role_agg.items():
    a["gmv_share"] = a["gmv"] / total_gmv * 100

# 周转目标核验 + 库龄预警
def turnover_status(r):
    t = TURNOVER_TARGET[r["role"]]
    if t is None:
        return "冻结补货"
    return "达标" if r["turnover"] <= t else "黄灯预警"
for r in results:
    r["turnover_status"] = turnover_status(r)
    r["aged_flag"] = "库龄预警" if r["aged180"] >= 15 else "正常"

stats = dict(total_gmv=total_gmv, results=results, role_agg=role_agg,
             weighted=weighted, w_sum=w_sum, budget_total=BUDGET_TOTAL,
             cat_stat={k: dict(v) for k, v in cat_stat.items()})
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1, default=str)

# ------------------------------------------------------------------
# 6) 写附件
# ------------------------------------------------------------------
thin = Border(*[Side(style="thin")] * 4)
hfill = PatternFill("solid", fgColor="1F4E78")
hfont = Font(color="FFFFFF", bold=True, size=10)
wrap = Alignment(wrap_text=True, vertical="top")

def new_sheet(wb, title, headers, rows, widths=None, title_text=None):
    ws = wb.create_sheet(title) if wb.sheetnames != ["Sheet"] else wb.active
    ws.title = title
    r0 = 1
    if title_text:
        ws.append([title_text]); r0 = 2
        ws.append([]); r0 = 3
    ws.append(headers)
    for row in rows: ws.append(row)
    for c in ws[r0]:
        c.fill = hfill; c.font = hfont; c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = thin
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=r0 + 1):
        for c in row:
            c.alignment = wrap; c.border = thin
    return ws

# ---- 附件01 品类经营指标汇总 ----
wb1 = openpyxl.Workbook()
rows1 = [[r["name"], r["gmv"], f'{r["margin"]:.1f}%', f'{r["yoy"]:+.0f}%',
          r["turnover"], f'{r["aged180"]:.0f}%', r["st"]["total"] if r["st"] else 0]
         for r in results]
w_yoy = sum(r["gmv"] * r["yoy"] for r in results) / total_gmv
rows1.append(["合计", f'{total_gmv:.1f}', "—", f'加权{w_yoy:+.1f}%', "—", "—", sum(s["total"] for s in cat_stat.values())])
new_sheet(wb1, "品类经营指标", ["一级类目", "近12月GMV(万美元)", "综合毛利率", "GMV同比", "库存周转天数",
                               "库龄>180天占比", "在售SKU数"], rows1,
          [10, 16, 12, 10, 12, 14, 10],
          "棉朵BloomBaby · 品类经营指标汇总（2025-10-31，财务经营口径，已含退款与平台费用）")
wb1.save(os.path.join(ATT, "附件01_品类经营指标汇总.xlsx"))

# ---- 附件02 市场格局与竞争分析 ----
wb2 = openpyxl.Workbook()
rows2 = [[r["name"], f'{MKT[r["name"]]["mkt"]:+.0f}%', f'{MKT[r["name"]]["share"]:.1f}%',
          MKT[r["name"]]["tam"], f'{MKT[r["name"]]["cr3"]}%', MKT[r["name"]]["comp"], MKT[r["name"]]["note"]]
         for r in results]
new_sheet(wb2, "市场格局", ["一级类目", "类目市场增速", "我方市场份额", "类目TAM(亿美元)", "CR3集中度",
                            "主要竞品", "市场趋势备注"], rows2,
          [10, 12, 12, 14, 12, 40, 40],
          "棉朵BloomBaby · 市场格局与竞争分析（2025-10，第三方市场研究+内部调研口径）")
wb2.save(os.path.join(ATT, "附件02_市场格局与竞争分析.xlsx"))

# ---- 附件03 SKU结构明细 ----
wb3 = openpyxl.Workbook()
rows3 = []
for r in results:
    st = r["st"]
    if not st: continue
    rows3.append([r["name"], st["total"], st.get("成长期", 0), st.get("成熟期", 0), st.get("季节性", 0),
                  st["risk_high"], st["risk_mid"], "、".join(st["skus"])])
new_sheet(wb3, "SKU结构", ["一级类目", "在售SKU数", "成长期SKU", "成熟期SKU", "季节性SKU",
                           "库龄风险-高", "库龄风险-中", "SKU清单"], rows3,
          [10, 10, 12, 12, 12, 12, 12, 50],
          "棉朵BloomBaby · SKU结构明细（2025-10-31，与SKU主数据同口径）")
wb3.save(os.path.join(ATT, "附件03_SKU结构明细.xlsx"))

# ---- 附件04 角色定位规则 ----
wb4 = openpyxl.Workbook()
rows4 = [
    ["CR-01", "角色定义", "利润品=现金贡献主力；流量品=引流担当；明星品=高增长高毛利重点投入；培育品=市场高增但我方份额弱的战略投入；防御品=维持经营；清仓品=负增长高库龄去化对象"],
    ["CR-02", "判定顺序", "按CR-03→CR-08顺序逐条判定，首个命中即定角色，不再向下判定"],
    ["CR-03", "清仓品", "GMV同比<-5% 且 库龄>180天占比≥15%"],
    ["CR-04", "培育品", "类目市场增速≥20% 且 我方市场份额≤5%（市场增速与份额取附件02口径）"],
    ["CR-05", "流量品", "综合毛利率≤44% 且 该类目GMV占比≥12%（占比分母=9个一级类目GMV合计，取附件01口径）"],
    ["CR-06", "明星品", "GMV同比≥15% 且 综合毛利率≥48%"],
    ["CR-07", "利润品", "综合毛利率≥48%（未命中CR-03~CR-06）"],
    ["CR-08", "防御品", "未命中CR-03~CR-07的其余类目"],
    ["CR-09", "库龄风险预警", "库龄>180天占比≥15%的类目标记「库龄预警」，独立于角色判定"],
    ["CR-10", "周转目标", "明星品≤75天、利润品≤90天、流量品≤60天、培育品≤120天、防御品≤100天；清仓品冻结补货不评估周转"],
    ["CR-11", "广告预算分配", "类目预算=总预算×(类目GMV×角色权重)/Σ(类目GMV×角色权重)；角色权重：明星1.3/培育1.2/流量0.9/利润1.0/防御0.8/清仓0.2"],
    ["CR-12", "输出要求", "输出《品类角色定位与资源配置建议表》：角色判定明细（9类目逐行含命中规则）、角色分布统计（占比标分母）、资源配置测算、库龄与周转风险清单、处置建议"],
]
new_sheet(wb4, "角色定位规则", ["规则编号", "规则名称", "规则内容"], rows4, [10, 16, 110],
          "棉朵BloomBaby · 品类角色定位规则与资源配置标准（2026版）")
wb4.save(os.path.join(ATT, "附件04_品类角色定位规则与阈值.xlsx"))

# ---- 附件05 2026战略目标与资源约束 ----
wb5 = openpyxl.Workbook()
rows5 = [
    ["总预算项", "金额/数值", "口径说明"],
    ["2026全年品牌广告与内容投放预算", "USD 6,000,000", "含Amazon站内广告、TikTok投流、Google、独立站拉新、内容制作"],
    ["库存资金占用上限", "USD 4,200,000", "在库+在途库存成本合计上限，超限须商品中心审批"],
    ["新品类引入名额", "≤2个", "2026年内新进入一级类目不超过2个"],
    ["清仓品补货", "冻结", "清仓品类目暂停常规补货，仅允许清库渠道动销"],
    ["大促资源倾斜", "双11/黑五/圣诞", "明星品与利润品为大促主推，培育品以内容种草为主"],
    ["数据口径", "财务经营口径", "GMV/毛利率以附件01为准；市场增速与份额以附件02为准"],
]
new_sheet(wb5, "战略目标与约束", ["项目", "数值", "说明"], rows5[1:], [24, 22, 80],
          "棉朵BloomBaby · 2026年度品类战略目标与资源约束（2025-12-15商品中心定稿）")
wb5.save(os.path.join(ATT, "附件05_2026战略目标与资源约束.xlsx"))

# ---- deliverable ----
wd = openpyxl.Workbook()
# Sheet1 角色判定明细
rowsd = [[r["name"], f'{r["gmv"]:.0f}', f'{r["margin"]:.1f}%', f'{r["yoy"]:+.0f}%',
          f'{r["mkt"]:+.0f}%', f'{r["share"]:.1f}%', f'{r["share_cat"]:.1f}%',
          r["turnover"], f'{r["aged180"]:.0f}%', r["rule"], r["role"],
          r["turnover_status"], r["aged_flag"]]
         for r in results]
new_sheet(wd, "角色判定明细",
          ["一级类目", "近12月GMV(万美元)", "综合毛利率", "GMV同比", "市场增速", "我方份额",
           "GMV占比", "周转天数", "库龄>180天占比", "命中规则", "角色定位",
           "周转目标核验", "库龄预警"], rowsd,
          [10, 14, 10, 9, 9, 9, 9, 9, 13, 9, 10, 12, 10],
          "《2026品类角色定位与资源配置建议表》· 角色判定明细（基准日2025-10-31）")
# Sheet2 角色分布与预算
rowsd2 = []
for role in ROLE_ORDER:
    a = role_agg.get(role)
    if not a: continue
    budget_role = sum(r["budget"] for r in results if r["role"] == role)
    rowsd2.append([role, a["n"], "、".join(r["name"] for r in results if r["role"] == role),
                   f'{a["gmv"]:.0f}', f'{a["gmv_share"]:.1f}%', f'{budget_role:,.0f}',
                   f'{budget_role/BUDGET_TOTAL*100:.1f}%'])
rowsd2.append(["合计", len(results), "—", f'{total_gmv:.0f}', "100.0%", f'{sum(r["budget"] for r in results):,.0f}', "100.0%"])
new_sheet(wd, "角色分布与预算", ["角色", "类目数", "包含类目", "角色GMV(万美元)", "角色GMV占比",
                               "分配预算(USD)", "预算占比"], rowsd2,
          [10, 8, 30, 14, 11, 16, 10],
          "角色分布与广告预算分配（预算总额USD 6,000,000，分配公式见CR-11）")
# Sheet3 预算测算明细
rowsd3 = [[r["name"], r["role"], ROLE_WEIGHT[r["role"]], f'{r["gmv"]:.0f}',
           f'{weighted[r["name"]]:.1f}', f'{r["budget"]:.0f}'] for r in results]
new_sheet(wd, "预算测算明细", ["一级类目", "角色", "角色权重", "GMV(万美元)", "加权值(GMV×权重)",
                             "分配预算(USD)"], rowsd3, [10, 10, 10, 12, 16, 14],
          f"加权合计={w_sum:.1f}；预算=6,000,000×加权值/{w_sum:.1f}，四舍五入至美元")
# Sheet4 风险与建议
rowsd4 = [
    ["风险项", "涉及类目", "判定依据", "处置建议"],
    ["库龄预警", "洗护/玩具/配件", "库龄>180天占比分别为15%/18%/22%，均≥15%阈值(CR-09)", "洗护与玩具按防御品策略控制备货、加快动销；配件已判清仓品，转清库渠道"],
    ["周转黄灯", "出行", "周转95天>利润品目标90天(CR-10)", "大件头程与仓储成本高，建议谈判头程价或调整补货频次至月2次"],
    ["高库龄风险SKU", "家居/配件/服饰/玩具", "SKU主数据标记库龄风险=高：SW-01/BB-Rain/CM-Winter/TK-Xmas", "四个SKU按库龄治理SOP制定去化方案，优先配件与服饰季节性SKU"],
    ["清仓品冻结", "配件", "CR-03命中+市场增速-2%", "BB-Rain雨罩暂停常规补货，仅清库渠道动销；2026雨季前评估是否重启"],
    ["培育品投入", "健康/服饰", "市场增速25%/28%但份额仅3.1%/1.2%", "健康类目推进智能监测SKU（体温/血氧）申请类目资质；服饰类目建议引入1-2个孕产细分方向"],
    ["流量品效率", "消耗品", "毛利率42.8%但GMV占比21.6%", "纸尿裤/湿巾为全店第一大流量入口，维持价格竞争力，复购会员运营提LTV"],
]
new_sheet(wd, "风险与建议", ["风险/建议项", "涉及类目", "判定依据", "处置建议"], rowsd4,
          [14, 18, 46, 60], "风险与处置建议（基于CR-09~CR-12）")
wd.save(os.path.join(DEL, "2026品类角色定位与资源配置建议表.xlsx"))

# 打印关键数字供 spec 使用
print("total_gmv:", total_gmv)
for r in results:
    print(f'{r["name"]}: role={r["role"]} rule={r["rule"]} share_cat={r["share_cat"]:.2f}% '
          f'budget={r["budget"]:,.0f} turn={r["turnover"]}/{r["turnover_status"]} aged={r["aged180"]}/{r["aged_flag"]}')
print("role_agg:", {k: {"n": v["n"], "gmv": round(v["gmv"],1), "share": round(v["gmv_share"],2)} for k,v in role_agg.items()})
print("w_sum:", w_sum, "budget_total:", BUDGET_TOTAL)
print("cat_stat:", {k: {kk: vv for kk, vv in v.items() if kk != 'skus'} for k, v in cat_stat.items()})
print("saved attachments + deliverable")
