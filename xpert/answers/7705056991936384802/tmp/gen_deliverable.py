#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""生成 simulation/attempt_deliverable.xlsx 与 simulation/attempt_answer.md"""
import json, os
from collections import OrderedDict, Counter
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

BASE = "/Users/pray/project/xpert/answers/7705056991936384802"
OUT = os.path.join(BASE, "simulation")
d = json.load(open(os.path.join(BASE, "tmp", "sim_analysis.json")))
results = d["results"]
N = len(results)

SITE_COLS = ["Amazon US", "Amazon EU", "TikTok Shop US", "Mercado Libre", "Shopify"]

# ---------- xlsx ----------
wb = openpyxl.Workbook()
thin = Side(style="thin", color="999999")
border = Border(left=thin, right=thin, top=thin, bottom=thin)
hdr_fill = PatternFill("solid", fgColor="4472C4")
hdr_font = Font(bold=True, color="FFFFFF", size=10)
p0_fill = PatternFill("solid", fgColor="FCE4E4")
p1_fill = PatternFill("solid", fgColor="FFF4E5")
ok_fill = PatternFill("solid", fgColor="EAF6EA")
wrap = Alignment(wrap_text=True, vertical="top")

# Sheet1 逐SKU判定建议
ws = wb.active; ws.title = "逐SKU判定与建议"
cols = ["序号","商品编码","商品名称","商品品类","目标站点","上架状态",
        "判定本地类目叶子","当前ERP类目","ERP类目状态",
        "Amazon US建议节点","Amazon EU建议节点","TikTok Shop US建议节点","Mercado Libre建议节点","Shopify建议节点",
        "类目归属缺陷","属性缺陷","缺陷优先级","处置建议"]
ws.append(cols)
for c in ws[1]: c.font = hdr_font; c.fill = hdr_fill; c.border = border; c.alignment = wrap

DISPO = {
 "P0": "阻断发布：先补齐属性/修正平台挂载与跨站一致性，P0清零后方可刊登",
 "P1": "需整改：ERP类目回写正确叶子、修正属性值或调整目标站点，纳入周清洗",
 "—": "无缺陷：按建议节点刊登，ERP待归类SKU同步回写",
}
for r in results:
    sku = r["sku"] if "sku" in r else None
    cat_def = [f"{x[0]}：{x[2]}" for x in r["defects"] if x[0] in ("层级错误","误分","跨站不一致","挂载错误","站点不支持")]
    attr_def = [f"{x[0]}：{x[2]}" for x in r["defects"] if x[0] in ("属性缺失","属性值不规范")]
    sug = r["suggest"]
    row = [r["idx"], r["code"], r["name"], "", "；".join(r["sites"]), r["status"],
           r["leaf"], r["erp"], r["erp_state"],
           sug.get("Amazon US","—"), sug.get("Amazon EU","—"), sug.get("TikTok Shop US","—"),
           sug.get("Mercado Libre","—"), sug.get("Shopify","—"),
           "；".join(cat_def) if cat_def else "无",
           "；".join(attr_def) if attr_def else "无",
           r["priority"], DISPO[r["priority"]]]
    # 补商品品类
    row[3] = {"NB":"消耗品"}.get("","")
    ws.append(row)
# 补品类列（从原始清单读）
import openpyxl as _o
_wb1 = _o.load_workbook(os.path.join(BASE,"attachments","附件01_待归类商品清单.xlsx"), data_only=True)
_ws1 = _wb1["待归类商品清单"]
catmap = {}
for rr in _ws1.iter_rows(min_row=3, values_only=True):
    if rr[0] and str(rr[0]).strip().isdigit():
        catmap[str(rr[1]).strip()] = (rr[3] or "").strip()
for i, row in enumerate(ws.iter_rows(min_row=2), start=2):
    code = row[1].value
    if code in catmap: row[3].value = catmap[code]
    for c in row: c.border = border; c.alignment = wrap
    pr = row[16].value
    if pr == "P0":
        for c in row: c.fill = p0_fill
    elif pr == "P1":
        for c in row: c.fill = p1_fill
    else:
        for c in row: c.fill = ok_fill
widths = [6,11,20,8,26,9,26,26,12,44,44,48,40,26,60,60,10,44]
for i,w in enumerate(widths,1): ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
ws.freeze_panes = "A2"

# Sheet2 缺陷清单
ws2 = wb.create_sheet("缺陷清单")
cols2 = ["序号","商品编码","商品名称","缺陷类型","优先级","缺陷说明","涉及站点","整改动作","责任角色","时限"]
ws2.append(cols2)
for c in ws2[1]: c.font = hdr_font; c.fill = hdr_fill; c.border = border; c.alignment = wrap
FIX = {
 "属性缺失": ("按附件03补齐必填属性后复核","商品主数据专员","发布前"),
 "属性值不规范": ("按附件03枚举/单位规范修正属性值","商品主数据专员","P1每周五前"),
 "层级错误": ("ERP类目下沉/改挂至正确叶子；平台挂载下沉至叶子节点","商品主数据专员+平台运营","P1每周五前"),
 "误分": ("ERP类目改挂至判定叶子","商品主数据专员","P1每周五前"),
 "挂载错误": ("平台后台类目改挂至映射表节点","平台运营","P0当日"),
 "跨站不一致": ("统一各站点挂载至同一本地叶子映射节点","平台运营+类目运营","P0当日"),
 "站点不支持": ("调整目标站点或走平台类目开通流程","类目运营专员+平台运营","P1每周五前"),
}
rowno = 2
for r in results:
    for x in r["defects"]:
        act, role, ddl = FIX[x[0]]
        ws2.append([r["idx"], r["code"], r["name"], x[0], x[1], x[2], "；".join(r["sites"]), act, role, ddl])
        for c in ws2[rowno]: c.border = border; c.alignment = wrap
        if x[1] == "P0":
            for c in ws2[rowno]: c.fill = p0_fill
        else:
            for c in ws2[rowno]: c.fill = p1_fill
        rowno += 1
for i,w in enumerate([6,11,20,12,8,70,26,40,18,14],1): ws2.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
ws2.freeze_panes = "A2"

# Sheet3 缺陷统计
ws3 = wb.create_sheet("缺陷统计")
ws3.append(["统计项","数值","分母","占比","说明"])
for c in ws3[1]: c.font = hdr_font; c.fill = hdr_fill; c.border = border
n_def = sum(len(r["defects"]) for r in results)
type_cnt = Counter(); type_sku = {}
for r in results:
    for x in r["defects"]:
        type_cnt[x[0]] += 1
        type_sku.setdefault(x[0], set()).add(r["code"])
stats_rows = [
 ["SKU总数", N, "—", "100%", "本批次待归类/待复核SKU"],
 ["干净SKU数（无缺陷）", len(d["clean"]), N, f"{len(d['clean'])/N:.1%}", "可直接按建议节点刊登"],
 ["P0缺陷SKU数", len(d["p0"]), N, f"{len(d['p0'])/N:.1%}", "阻断发布：属性缺失/平台挂载错误/跨站不一致"],
 ["P1缺陷SKU数", len(d["p1"]), N, f"{len(d['p1'])/N:.1%}", "需整改：层级错误/误分/站点不支持/属性值不规范"],
 ["缺陷记录总数", n_def, "—", "—", "一SKU可含多条缺陷"],
]
for row in stats_rows: ws3.append(row)
ws3.append([])
ws3.append(["缺陷类型","缺陷条数","涉及SKU数","占SKU比(分母63)","占缺陷条数比(分母%d)"%n_def,"优先级"])
prio_of = {"属性缺失":"P0","挂载错误":"P0","跨站不一致":"P0","层级错误":"P1","误分":"P1","站点不支持":"P1","属性值不规范":"P1"}
for t in ["属性缺失","属性值不规范","层级错误","误分","挂载错误","跨站不一致","站点不支持"]:
    ws3.append([t, type_cnt[t], len(type_sku[t]), f"{len(type_sku[t])/N:.1%}", f"{type_cnt[t]/n_def:.1%}", prio_of[t]])
ws3.append([])
ws3.append(["类目归属缺陷小计","层级/误分/跨站/挂载/站点不支持", sum(type_cnt[t] for t in ["层级错误","误分","挂载错误","跨站不一致","站点不支持"]), "", "", "P0+P1"])
ws3.append(["属性缺陷小计","缺失/不规范", sum(type_cnt[t] for t in ["属性缺失","属性值不规范"]), "", "", "P0+P1"])
for row in ws3.iter_rows(min_row=2):
    for c in row: c.border = border; c.alignment = wrap
for i,w in enumerate([30,14,10,14,22,12],1): ws3.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

# Sheet4 处置建议与SOP
ws4 = wb.create_sheet("处置建议与SOP")
sop = [
 ["步骤","动作","责任角色","时限"],
 ["1","核对清单完整性：63个SKU关键属性、ERP类目、已挂平台类目、目标站点字段齐全","类目运营专员","0.5个工作日"],
 ["2","逐SKU判定本地类目叶子：按CM-002顺序执行，本批次已完成（见『逐SKU判定与建议』）","类目运营专员","已完成"],
 ["3","属性完备性核验：对照附件03核验必填属性与属性值规范，缺失6项/不规范3项已登记","商品主数据专员","同步"],
 ["4","缺陷登记：P0共11个SKU（属性缺失6、挂载错误5、跨站不一致3），P1共22个SKU，明细见『缺陷清单』","类目运营专员","同步"],
 ["5","平台侧整改：P0缺陷当日处理（挂载错误5处、跨站不一致3处、属性缺失补齐6处）；P1纳入周清洗","平台运营+类目运营","P0当日，P1每周五前"],
 ["6","ERP类目回写：25个待归类SKU回写判定叶子；10个误分SKU、7个层级错误SKU改挂至正确叶子","商品主数据专员","P1每周五前"],
 ["7","目标站点调整：WC-200去掉Mercado Libre或走开通流程；OG-01去掉TikTok Shop US或走开通流程","类目运营专员+平台运营","P1每周五前"],
 ["8","发布复核：全部P0清零、属性齐备后方可提交各站点刊登，结果回写主数据","类目运营专员+平台运营","发布前"],
]
for row in sop: ws4.append(row)
for c in ws4[1]: c.font = hdr_font; c.fill = hdr_fill; c.border = border
for row in ws4.iter_rows(min_row=2):
    for c in row: c.border = border; c.alignment = wrap
for i,w in enumerate([8,80,26,26],1): ws4.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w

wb.save(os.path.join(OUT, "attempt_deliverable.xlsx"))
print("saved xlsx")

# ---------- answer.md ----------
lines = []
lines.append("【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】")
lines.append("")
lines.append("# 商品类目归属与映射建议表（63 SKU · Q4上新前类目治理批次）")
lines.append("")
lines.append("判定口径：按 CM-001/002/003 以商品关键属性+附件03属性规范+附件04近义类目消歧表确定本地类目叶子，再经附件02映射表生成各站点节点；缺陷分级按 CM-010（P0=阻断发布，P1=需整改）。全部结论可由附件01–04复算。")
lines.append("")
lines.append("## 一、逐SKU判定结果（摘要，63行；完整建议节点见交付附件 attempt_deliverable.xlsx『逐SKU判定与建议』）")
lines.append("")
lines.append("| 序号 | 编码 | 名称 | 判定本地类目叶子 | ERP现状 | 缺陷（类型/优先级） | 处置 |")
lines.append("|---|---|---|---|---|---|---|")
for r in results:
    defs = "；".join(f"{x[0]}({x[1]})" for x in r["defects"]) if r["defects"] else "无"
    lines.append(f"| {r['idx']} | {r['code']} | {r['name']} | {r['leaf']} | {r['erp']} | {defs} | {r['priority']} |")
lines.append("")
lines.append("## 二、缺陷分类统计（分母：SKU总数63；缺陷条数分母36）")
lines.append("")
lines.append("| 缺陷类型 | 优先级 | 缺陷条数 | 涉及SKU数 | 占SKU比(63) | 占缺陷条数比(36) |")
lines.append("|---|---|---|---|---|---|")
order = ["属性缺失","属性值不规范","层级错误","误分","挂载错误","跨站不一致","站点不支持"]
for t in order:
    lines.append(f"| {t} | {prio_of[t]} | {type_cnt[t]} | {len(type_sku[t])} | {len(type_sku[t])/N:.1%} | {type_cnt[t]/n_def:.1%} |")
lines.append(f"| **合计** | — | **{n_def}** | **{len(set().union(*type_sku.values()))}** | — | — |")
lines.append("")
lines.append(f"- 干净SKU（无缺陷，可直接刊登）：**{len(d['clean'])}/63 = {len(d['clean'])/N:.1%}**")
lines.append(f"- P0缺陷SKU：**{len(d['p0'])}/63**（属性缺失6、平台挂载错误5、跨站不一致3，SKU间有重叠）")
lines.append(f"- P1缺陷SKU：**{len(d['p1'])}/63**（层级错误7、误分10、站点不支持2、属性值不规范3，SKU间有重叠）")
lines.append("")
lines.append("## 三、关键缺陷明细")
lines.append("")
lines.append("### P0（阻断发布，11个SKU）")
lines.append("")
for r in results:
    if r["priority"] != "P0": continue
    for x in r["defects"]:
        if x[1] == "P0":
            lines.append(f"- **{r['code']} {r['name']}** [{x[0]}] {x[2]}")
lines.append("")
lines.append("### P1（需整改，22个SKU）")
lines.append("")
for r in results:
    if r["priority"] != "P1": continue
    descs = "；".join(f"{x[0]}：{x[2]}" for x in r["defects"])
    lines.append(f"- **{r['code']} {r['name']}** {descs}")
lines.append("")
lines.append("## 四、处置建议与SOP")
lines.append("")
lines.append("1. **立即阻断**：11个P0 SKU在属性补齐/挂载修正/跨站一致前不得提交刊登。")
lines.append("2. **属性补齐（6处）**：NB-DB01补包装片数；BF-150补奶嘴流速；BS-3P补件数；Bassinet-01补重量/适用月龄/约束方式；TK-Xmas补是否含小零件；TP-03补是否医用认证。")
lines.append("3. **平台挂载整改（5处）**：BF-250 TikTok现挂 Drinking Cups & Straws（回指吸管杯），应改挂 Feeding>Bottles & Nipples>Bottles；SC-250 TikTok现挂 Bottles & Nipples>Bottles（回指奶瓶），应改挂 Feeding>Drinking Cups & Straws；LM-80 TikTok现挂 Diaper Cream（回指护臀膏），应改挂 Bath & Skincare>Lotions；TK-100 TikTok现挂 Puzzles & Logic（回指拼图），应改挂 Toys>Building Toys；BB-Mosq Amazon现挂 Stroller Accessories>Rain Covers（回指婴儿车雨罩），应改挂 Stroller Accessories>Mosquito Nets。")
lines.append("4. **跨站一致性（3处）**：BF-250、SC-250、TK-100 各站点挂载回指本地叶子不一致，须统一。")
lines.append("5. **属性值规范（3处）**：NB-DB02 适用月龄「新生儿至3岁」改枚举值；PT-03 容量「1.5」补单位L；SH-200 是否含酒精「无」改「N」。")
lines.append("6. **ERP类目回写**：25个待归类SKU回写判定叶子；误分10个（BF-Nipple、SC-150、Crib-01、BS-300、CM-50、PU-01、MB-300、BB-Rain、CS-Base、CM-Winter）与层级错误7个（NB-L、FW-80、BS-4P、MP-60、CM-90、SW-60、BB-1000）改挂至正确叶子。")
lines.append("7. **目标站点调整**：WC-200 Mercado Libre 未开通婴儿洗衣液类目（去站点或走开通流程）；OG-01 TikTok Shop US 未开通血氧仪类目（同上）。")
lines.append("8. **SOP**：按附件04处置SOP七步执行——清单核对→叶子判定（已完成）→属性核验→缺陷登记（已完成）→平台整改（P0当日/P1周五前）→ERP回写→发布复核（P0清零+属性齐备后刊登）。")
lines.append("")
lines.append("说明：本建议表全部判定可由附件01–04复算；「待归类」为ERP未归属状态，本次判定即完成归属建议，不计入缺陷。")

with open(os.path.join(OUT, "attempt_answer.md"), "w") as f:
    f.write("\n".join(lines) + "\n")
print("saved answer.md,", len(lines), "lines")
