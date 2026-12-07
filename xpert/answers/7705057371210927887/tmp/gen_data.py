#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057371210927887 商品生命周期管理工作流 > 设定商品阶段目标
27个SKU：阶段来自SKU总表生命周期字段；2025 GMV基数与草稿增速沿用品类目标底稿口径；
品类渠道结构沿用2025品类经营实际；全部钳制/调平/专项结果可由附件复算。
生成 attachments 4份 + deliverables 1份 + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705057371210927887"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")

# sku, cat, name, stage, gmv25(M USD), draft%(品类经理草稿), margin_target%, turns_days, age180%, q4pct, grade, asp(USD), window_months(季节性)
SKUS = [
 ("BB-1000","出行","轻便婴儿车","成长期",1.8,16,48,62,0.06,36,"维持观察",199,12),
 ("BB-1100","出行","双人折叠婴儿车","成长期",1.5,15,46,62,0.07,36,"维持观察",289,12),
 ("CS-200","出行","提篮式安全座椅","成长期",1.1,14,51,62,0.04,36,"维持观察",139,12),
 ("MB-300","出行","新生儿提篮","成长期",0.9,12,49,62,0.16,36,"维持观察",119,12),
 ("BF-150","喂养","防胀气奶瓶150ml","成长期",1.1,32,54,41,0.10,40,"重点投入",8.9,12),
 ("BF-250","喂养","防胀气奶瓶250ml","成长期",0.9,30,53,41,0.10,40,"重点投入",9.9,12),
 ("FM-02","喂养","辅食料理机","成长期",1.2,34,50,41,0.06,40,"重点投入",69,12),
 ("SC-250","喂养","吸管杯250ml","成长期",0.5,26,52,41,0.01,40,"重点投入",12.9,12),
 ("CM-90","家居","护脊婴儿床垫90×190","成长期",1.3,18,47,45,0.15,38,"选择性投入",99,12),
 ("NB-DB01","消耗品","纸尿裤日用NB","成熟期",3.9,36,52,38,0.09,44,"重点投入",9.9,12),
 ("NB-DB02","消耗品","纸尿裤夜用NB+","成熟期",3.2,34,51,38,0.17,44,"重点投入",11.9,12),
 ("NB-Pull","消耗品","拉拉裤NB","成熟期",1.5,30,50,38,0.15,44,"重点投入",12.9,12),
 ("FW-80","消耗品","婴儿湿巾80抽","成熟期",1.0,28,55,38,0.16,44,"重点投入",4.9,12),
 ("BS-4P","家居","婴儿床品4件套","成熟期",1.5,22,51,45,0.09,38,"选择性投入",39.9,12),
 ("MP-60","家居","隔尿床笠60×80","成熟期",0.7,20,53,45,0.07,38,"选择性投入",10.9,12),
 ("NP-01","家居","婴儿床围护栏","成熟期",0.8,19,48,45,0.10,38,"选择性投入",44.9,12),
 ("BS-300","洗护","二类婴儿洗发沐浴","成熟期",1.3,19,52,36,0.11,42,"选择性投入",8.9,12),
 ("CM-50","洗护","护臀膏50ml","成熟期",0.8,16,54,36,0.11,42,"选择性投入",7.9,12),
 ("TK-100","玩具","早教积木100pcs","成熟期",1.0,24,50,58,0.10,48,"选择性投入",24.9,12),
 ("SW-60","玩具","婴儿感统球60cm","成熟期",0.6,20,51,58,0.07,48,"选择性投入",19.9,12),
 ("HT-01","出行","婴儿背带","成熟期",1.1,13,49,62,0.04,36,"维持观察",34.9,12),
 ("TP-03","喂养","恒温水壶1.5L","成熟期",0.4,24,51,41,0.06,40,"重点投入",32.9,12),
 ("PT-02","健康","婴儿体温计额温枪","成熟期",0.72,18,52,33,0.05,35,"维持观察",29.9,12),
 ("SW-01","家居","防惊跳睡袋","季节性",0.5,16,50,45,0.16,52,"选择性投入",27.9,5),
 ("BB-Rain","配件","婴儿车雨罩","季节性",0.38,-14,52,71,0.01,40,"退出评估",14.9,6),
 ("CM-Winter","服饰","加厚连体睡衣NB","季节性",0.95,35,50,49,0.10,58,"选择性投入",22.9,4),
 ("TK-Xmas","玩具","圣诞主题积木","季节性",0.45,18,49,58,0.12,68,"选择性投入",34.9,3),
]
# 阶段×战略分级 增速带(%)：LC-002/003/004
BANDS = {
 ("成长期","重点投入"):(18,35),("成长期","选择性投入"):(10,25),("成长期","维持观察"):(5,18),("成长期","退出评估"):(-30,0),
 ("成熟期","重点投入"):(8,20),("成熟期","选择性投入"):(3,15),("成熟期","维持观察"):(0,10),("成熟期","退出评估"):(-20,0),
 ("季节性","重点投入"):(5,20),("季节性","选择性投入"):(0,18),("季节性","维持观察"):(-5,8),
}
# 品类战略增速带(%)：LC-007
CAT_CAP = {"重点投入":(15,30),"选择性投入":(8,22),"维持观察":(5,12),"退出评估":(-50,0)}
# 毛利率下限调整(pp)：LC-002/003/004
MARGIN_ADJ = {"成长期":-3,"成熟期":0,"季节性":-1,"退出评估":-5}
# 周转天数上限/广告占比上限
TURNS_CAP = {"成长期":75,"成熟期":60,"季节性":90,"退出评估":None}
AD_CAP = {"成长期":12,"成熟期":8,"季节性":10,"退出评估":0}
# 品类渠道结构(%)：2025品类经营实际 mix=[US,DE,UK,Shopify,TikTok,ML,其他]
CATS = {
 "消耗品":dict(grade="重点投入",q4=44,mix=[30,18,9,10,15,12,6],cagr=7.5),
 "喂养":dict(grade="重点投入",q4=40,mix=[32,16,8,12,14,10,8],cagr=9.5),
 "家居":dict(grade="选择性投入",q4=38,mix=[30,20,10,14,8,10,8],cagr=6.5),
 "出行":dict(grade="维持观察",q4=36,mix=[38,22,12,20,0,0,8],cagr=5.5),
 "洗护":dict(grade="选择性投入",q4=42,mix=[34,18,9,11,13,9,6],cagr=4.5),
 "玩具":dict(grade="选择性投入",q4=48,mix=[36,10,14,12,18,0,10],cagr=11.5),
 "健康":dict(grade="维持观察",q4=35,mix=[40,14,8,16,10,0,12],cagr=6.0),
 "服饰":dict(grade="选择性投入",q4=30,mix=[44,12,6,24,0,0,14],cagr=8.0),
 "配件":dict(grade="退出评估",q4=45,mix=[42,16,8,18,0,0,16],cagr=2.5),
}
CH_NAMES = ["Amazon US","Amazon DE","Amazon UK","Shopify独立站","TikTok Shop US","MercadoLibre MX","其他(天猫/京东/线下)"]
CH_COEF = [1.08,1.05,1.02,1.15,1.22,1.10,0.95]

# ================= 计算 =================
def clamp(g, lo, hi): return max(lo, min(hi, g))

rows = []
for sku, cat, name, stage, gmv, draft, mg, turns, age180, q4, grade, asp, win in SKUS:
    r = dict(sku=sku, cat=cat, name=name, stage=stage, gmv=gmv, draft=draft, mg=mg,
             turns=turns, age180=age180, q4=q4, grade=grade, asp=asp, win=win,
             band=None, g1=None, target1=None, scale=1.0, g_final=None, target=None,
             flag="", margin_floor=None, turns_t=None, ad_cap=None, inv_target=None, note="")
    if stage == "季节性" and grade == "退出评估":
        # LC-005 退出评估专项：目标=清库，隐含增速-30%
        r["flag"] = "清库目标"; r["g_final"] = -30.0; r["target"] = gmv * 0.70
        r["margin_floor"] = None; r["turns_t"] = None; r["ad_cap"] = 0
        r["inv_target"] = 0; r["note"] = "季节性+退出评估：2026目标=清库口径，去化率≥85%，2026-03-31前清完"
        r["g1"] = None; r["target1"] = r["target"]
    else:
        lo, hi = BANDS[(stage, grade)]
        # LC-006 季节性窗口≤4月→增速带上限-3pp
        if stage == "季节性" and win <= 4:
            hi = hi - 3
        r["band"] = (lo, hi)
        g1 = clamp(draft, lo, hi)
        r["g1"] = g1
        if g1 != draft: r["flag"] = "钳制"
        r["target1"] = gmv * (1 + g1 / 100)
        r["target"] = r["target1"]  # 品类调平前
        r["margin_floor"] = round(mg + MARGIN_ADJ.get(stage if stage != "季节性" else "季节性", 0) if stage != "退出评估" else mg - 5, 1)
        # 季节性用季节性adj -1；退出评估-5（仅BB-Rain走专项不走此分支）
        r["turns_t"] = TURNS_CAP.get(stage); r["ad_cap"] = AD_CAP.get(stage)
        # 库存目标件数=目标GMV(M)×1e6/ASP×周转天数/365
        r["inv_target"] = round(r["target"] * 1e6 / asp * (r["turns_t"] or 0) / 365)
        r["note"] = ""
    rows.append(r)

# 修正margin_floor逻辑：成长期-3/成熟期0/季节性-1
for r in rows:
    if r["flag"] == "清库目标": continue
    adj = {"成长期": -3, "成熟期": 0, "季节性": -1}.get(r["stage"], 0)
    r["margin_floor"] = round(r["mg"] + adj, 1)

# 品类聚合+调平（LC-007）
cats_calc = {}
for cat in CATS:
    base = sum(r["gmv"] for r in rows if r["cat"] == cat)
    tgt1 = sum(r["target1"] for r in rows if r["cat"] == cat)
    implied = tgt1 / base - 1
    lo, hi = CAT_CAP[CATS[cat]["grade"]]
    scale = 1.0; action = "通过"
    # LC-007 第三轮DOCUMENTED口径切换→备选解读：调平系数=允许增速÷实际隐含增速
    # 按增速率比值（系数作用于SKU钳制后增速率），非增长因子(1+g)比值；
    # 调平后品类隐含增速精确=允许值（品类结果与因子口径一致，SKU目标差≤0.5%）
    if implied * 100 > hi:
        scale = (hi / 100) / implied; action = f"上调平至{hi}%"
    elif implied * 100 < lo:
        scale = (lo / 100) / implied; action = f"下调平至{lo}%"
    # 品类终态目标=基数+系数×(调平前目标-基数) ≡ 基数×(1+允许增速)
    tgt_final = base + scale * (tgt1 - base) if scale != 1.0 else tgt1
    cats_calc[cat] = dict(base=base, tgt1=tgt1, implied=implied, scale=scale, action=action,
                          tgt_final=tgt_final, grade=CATS[cat]["grade"], q4=CATS[cat]["q4"], mix=CATS[cat]["mix"], cagr=CATS[cat]["cagr"])
for r in rows:
    r["scale"] = cats_calc[r["cat"]]["scale"]
    if r["scale"] != 1.0 and r["g1"] is not None:
        # 调平系数作用于增速率：新增长率=钳制后增速×系数，目标=基数×(1+新增长率)
        r["target"] = r["gmv"] * (1 + r["g1"] * r["scale"] / 100)
        r["flag"] = (r["flag"] + "+品类调平").strip("+") if r["flag"] else "品类调平"
        # 库存目标随目标联动重算
        if r["turns_t"]:
            r["inv_target"] = round(r["target"] * 1e6 / r["asp"] * r["turns_t"] / 365)
    else:
        r["target"] = r["target1"]
    # g_final = target/base-1
    r["g_final"] = round((r["target"] / r["gmv"] - 1) * 100, 2)
    r["q4_target"] = round(r["target"] * r["q4"] / 100, 4)

# 渠道归一化权重（品类级）
for cat, cc in cats_calc.items():
    eff = [m * k for m, k in zip(cc["mix"], CH_COEF)]
    s = sum(eff)
    cc["norm_w"] = [round(e / s, 4) for e in eff]
    cc["ch_gmv"] = [round(cc["tgt_final"] * w, 4) for w in cc["norm_w"]]

# ================= 输出 derived.json =================
derived = dict(skus=[{k: r[k] for k in ("sku","cat","stage","gmv","draft","g1","flag","scale","g_final","target","q4_target","margin_floor","turns_t","inv_target","note")} for r in rows],
               cats={c: {k: v for k, v in cc2.items() if k != "ch_gmv"} for c, cc2 in cats_calc.items()},
               ch_names=CH_NAMES, ch_coef=CH_COEF,
               totals=dict(gmv25=sum(r["gmv"] for r in rows), gmv26=sum(r["target"] for r in rows)))
json.dump(derived, open(os.path.join(TMP, "derived.json"), "w"), ensure_ascii=False, indent=1)
print(json.dumps(derived["totals"], ensure_ascii=False))
for cat, cc in cats_calc.items():
    print(f"{cat}: base={cc['base']} tgt1={cc['tgt1']:.3f} implied={cc['implied']*100:.2f}% scale={cc['scale']:.5f} -> {cc['action']} final={cc['tgt_final']:.3f} ({(cc['tgt_final']/cc['base']-1)*100:.2f}%)")
for r in rows:
    if r["flag"]:
        print("FLAG", r["sku"], r["cat"], r["stage"], r["grade"], "draft", r["draft"], "g1", r["g1"], "scale", round(r["scale"],4), "g_final", r["g_final"], "target", round(r["target"],4), r["flag"])

# ================= 附件01 SKU生命周期分布与经营基线 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "SKU经营基线"
write_title(ws, "棉朵BloomBaby · 27个SKU生命周期分布与2025经营基线（基准日2025-11-01）", 13)
ws.append(["SKU编码","一级类目","商品名称","生命周期阶段","2025 GMV(USD M)","品类战略分级","草稿增速%","毛利率目标%","2025实际毛利率%","库存周转天数","库龄>180天占比","Q4占比%","建议零售价(USD)"])
style_header(ws, 2, 13)
for r in rows:
    ws.append([r["sku"], r["cat"], r["name"], r["stage"], r["gmv"], r["grade"], r["draft"],
               r["mg"], round(r["mg"] - 2, 1), r["turns"], r["age180"], r["q4"], r["asp"]])
ws.append(["合计", "—", "27个SKU", "—", round(sum(r["gmv"] for r in rows), 2), "—", "—", "—", "—", "—", "—", "—", "—"])
style_header(ws, ws.max_row, 13)
autowidth(ws, [11,10,20,11,14,12,11,13,15,13,15,10,15]); wrap_all(ws, 3)
ws2 = wb.create_sheet("阶段汇总")
ws2.append(["生命周期阶段","SKU数","2025 GMV合计(USD M)","占比","代表SKU"]); style_header(ws2, 1, 5)
for st in ["成长期","成熟期","季节性"]:
    sub = [r for r in rows if r["stage"] == st]
    ws2.append([st, len(sub), round(sum(r["gmv"] for r in sub), 3), pct(round(sum(r["gmv"] for r in sub),3), sum(r["gmv"] for r in rows)), "、".join(r["sku"] for r in sub)])
ws2.append(["合计", 27, round(sum(r["gmv"] for r in rows), 2), "100%", "—"])
style_header(ws2, ws2.max_row, 5)
autowidth(ws2, [14,8,20,10,80]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("季节性窗口")
ws3.append(["SKU编码","商品名称","在售窗口","窗口月数","Q4占比%","备注"]); style_header(ws3, 1, 6)
for r in rows:
    if r["stage"] == "季节性":
        win_txt = {"TK-Xmas":"10-12月圣诞季+1月年货节","CM-Winter":"10月-次年1月冬季","SW-01":"10月-次年2月秋冬春初","BB-Rain":"3-8月雨具汛期"}[r["sku"]]
        ws3.append([r["sku"], r["name"], win_txt, r["win"], r["q4"], "季节性SKU目标按窗口权重分解"])
autowidth(ws3, [11,20,34,10,10,34]); wrap_all(ws3, 2)
ws4 = wb.create_sheet("口径说明")
ws4.append(["说明项","内容"]); style_header(ws4, 1, 2)
for a,b in [
 ("生命周期字段","生命周期阶段以SKU主数据（SKU总表2025-10-31快照）为唯一权威，不得自行改判"),
 ("2025 GMV","USD M口径，2025年度预估，与品类目标底稿一致；合计31.10"),
 ("毛利率","目标=SKU总表毛利率目标；2025实际=目标-2pp（渠道费与促销让利均值估计）"),
 ("周转天数/库龄","库存周转天数=品类2025均值；库龄>180天占比=库存快照2025-10-31（TK-Xmas为新品估计值12%）"),
 ("Q4占比","常规SKU=品类2025Q4占比；季节性SKU=自身季节窗口Q4权重（见季节性窗口表）；SKU经营基线'Q4占比%'列已按此口径逐SKU取值"),
 ("草稿增速","品类经理按SKU动销与大促计划申报的2026草稿增速，为目标设定输入，须经阶段规则钳制"),
]: ws4.append([a,b])
autowidth(ws4,[16,110]); wrap_all(ws4,2)
wb.save(os.path.join(ATT,"附件01_SKU生命周期分布与经营基线.xlsx")); print("att01")

# ================= 附件02 阶段目标规则与KPI参数 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "阶段目标规则"
write_title(ws, "棉朵BloomBaby · 商品阶段目标设定规则（LC-RULE，2025-10-20版）", 3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws, 2, 3)
rules = [
 ("LC-001","阶段定义","生命周期阶段以SKU主数据为唯一权威：成长期=上市<24个月且增速高于类目均值；成熟期=动销稳定、增速≈类目均值；季节性=需求集中于≤6个月窗口；衰退期=连续2季度负增长；退出评估=品类战略会决议。本批次在售SKU仅含成长期/成熟期/季节性三类"),
 ("LC-002","成长期目标模板","增速带按品类战略分级：重点投入+18%~+35%、选择性投入+10%~+25%、维持观察+5%~+18%、退出评估-30%~0%；毛利率下限=SKU毛利率目标-3pp（允许成长期让利投入）；库存周转天数≤75天；广告费占比≤12%GMV"),
 ("LC-003","成熟期目标模板","增速带：重点投入+8%~+20%、选择性投入+3%~+15%、维持观察0%~+10%、退出评估-20%~0%；毛利率下限=SKU毛利率目标（守住不退）；周转≤60天；广告占比≤8%GMV"),
 ("LC-004","季节性目标模板","增速带：重点投入+5%~+20%、选择性投入0%~+18%、维持观察-5%~+8%；毛利率下限=SKU毛利率目标-1pp；周转≤90天（含淡季）；广告占比≤10%GMV；Q4目标按SKU自身季节窗口权重（附件01季节性窗口表）"),
 ("LC-005","季节性+退出评估SKU","品类战略分级=退出评估的季节性SKU，其2026 GMV目标=2025基数×0.70（隐含增速-30%），考核口径为年内库存去化率≥85%且2026-03-31前清完；不考核毛利率下限与周转天数，广告占比目标=0"),
 ("LC-006","目标计算与钳制","SKU目标GMV=2025基数×(1+钳制后增速)；钳制=草稿增速约束至【阶段×品类战略分级】增速带；季节性SKU在售窗口≤4个月的，其增速带上限额外下调3pp；钳制须在目标表'调整标记'列注明"),
 ("LC-007","品类集团校验","品类2026目标合计增速须落在品类战略增速带内：重点投入+15%~+30%、选择性投入+8%~+22%、维持观察+5%~+12%、退出评估-50%~0%；超出时品类内全部SKU目标按2025基数占比等比调平（保留相对结构），调平系数=允许增速÷实际隐含增速，调平后SKU增速可低于阶段带下限，属规则允许并须在目标表标注"),
 ("LC-008","目标分解与留痕","渠道GMV=品类2026目标×渠道结构权重（mix%×渠道增长系数归一化，见附件03）；Q4目标=SKU目标×Q4占比；库存目标件数=目标GMV(USD M)×1e6÷建议零售价×周转天数目标÷365（简化测算口径）；广告目标=SKU目标×广告占比上限；所有钳制/调平/专项调整须在目标表'调整标记'列注明"),
]
for r in rules: ws.append(list(r))
autowidth(ws, [12, 20, 120]); wrap_all(ws, 3)
ws2 = wb.create_sheet("增速带参数")
ws2.append(["阶段","品类战略分级","增速带下限%","增速带上限%","毛利率下限调整","周转天数上限","广告占比上限%"]); style_header(ws2, 1, 7)
band_rows = [
 ("成长期","重点投入",18,35,-3,75,12),("成长期","选择性投入",10,25,-3,75,12),("成长期","维持观察",5,18,-3,75,12),("成长期","退出评估",-30,0,-5,None,0),
 ("成熟期","重点投入",8,20,0,60,8),("成熟期","选择性投入",3,15,0,60,8),("成熟期","维持观察",0,10,0,60,8),("成熟期","退出评估",-20,0,-5,None,0),
 ("季节性","重点投入",5,20,-1,90,10),("季节性","选择性投入",0,18,-1,90,10),("季节性","维持观察",-5,8,-1,90,10),("季节性","退出评估","专项","专项","专项","专项","专项"),
]
for r in band_rows: ws2.append(list(r))
ws2.append([])
ws2.append(["品类战略增速带","重点投入","+15","+30","—","—","—"])
ws2.append(["品类战略增速带","选择性投入","+8","+22","—","—","—"])
ws2.append(["品类战略增速带","维持观察","+5","+12","—","—","—"])
ws2.append(["品类战略增速带","退出评估","-50","0","—","—","—"])
for row in ws2.iter_rows(min_row=ws2.max_row-3, max_row=ws2.max_row): style_header(ws2, row[0].row, 7)
autowidth(ws2, [16,16,14,14,18,16,16]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT,"附件02_阶段目标规则与KPI参数.xlsx")); print("att02")

# ================= 附件03 2026市场与渠道假设 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "市场与渠道假设"
write_title(ws, "棉朵BloomBaby · 2026市场与渠道增长假设（2025-11-01版）", 6)
ws.append(["一级类目","2025 GMV(USD M)","市场CAGR 2026E%","我方2025增速%","渠道结构校正系数说明","备注"]); style_header(ws, 2, 6)
for cat in ["消耗品","喂养","家居","出行","洗护","玩具","健康","服饰","配件"]:
    cc = CATS[cat]
    ws.append([cat, round(sum(r["gmv"] for r in rows if r["cat"]==cat),2), cc["cagr"], "见附件01", "渠道权重=类目mix%×渠道增长系数，归一化后用于渠道GMV分解", "CAGR为第三方母婴跨境市场报告中位数"])
autowidth(ws, [12,16,18,14,60,40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("渠道增长系数")
ws2.append(["渠道","增长系数","说明"]); style_header(ws2, 1, 3)
for n, k in zip(CH_NAMES, CH_COEF):
    note = {"Amazon US":"北美基本盘，增速温和","Amazon DE":"欧洲放量站，增长高于均值","Amazon UK":"英国站恢复性增长","Shopify独立站":"私域复购驱动，增速较高","TikTok Shop US":"内容电商高增","MercadoLibre MX":"拉美新兴市场","其他(天猫/京东/线下)":"存量渠道微增"}[n]
    ws2.append([n, k, note])
autowidth(ws2, [26,12,50]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3, 1, 2)
for a,b in [
 ("市场CAGR","第三方母婴跨境市场报告2026E中位数，仅作目标合理性参考，不直接进入SKU目标公式"),
 ("渠道系数","反映各渠道2026预计增速相对系数；系数>1渠道获得更多目标权重，系数<1渠道权重下降"),
 ("归一化","渠道结构权重=类目mix%×增长系数后归一化（Σ=100%），保证品类目标总额不变、仅结构调整"),
 ("使用方式","品类2026目标GMV×归一化权重=该品类分渠道目标GMV；SKU层不再单独拆渠道"),
]: ws3.append([a,b])
autowidth(ws3,[16,110]); wrap_all(ws3,2)
# 品类渠道结构mix%（2025品类经营实际口径）——LC-008分渠道目标分解的mix权威来源
ws4 = wb.create_sheet("品类渠道结构mix")
ws4.append(["棉朵BloomBaby · 品类渠道结构mix%（2025品类经营实际口径，基准日2025-11-01）"])
ws4.append(["口径说明：mix%=该品类2025年GMV在各渠道的占比（Σ=100%）；渠道增长系数见「渠道增长系数」表；渠道结构权重=类目mix%×渠道增长系数归一化（Σ=100%），用于LC-008品类分渠道目标GMV分解。"])
ws4.append([])
ws4.append(["一级类目"] + CH_NAMES + ["合计"])
for cat in ["消耗品","喂养","家居","出行","洗护","玩具","健康","服饰","配件"]:
    ws4.append([cat] + CATS[cat]["mix"] + [sum(CATS[cat]["mix"])])
wb.save(os.path.join(ATT,"附件03_2026市场与渠道假设.xlsx")); print("att03")

# ================= 附件04 品类经理目标草稿与说明 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "目标草稿"
write_title(ws, "棉朵BloomBaby · SKU级2026目标草稿与品类经理说明（2025-10-28申报）", 5)
ws.append(["SKU编码","一级类目","生命周期","草稿增速%","品类经理说明"]); style_header(ws, 2, 5)
notes = {
 "BB-1000":"主推婴儿车，双11/黑五排期满负荷，按维持观察带中上申报",
 "BB-1100":"双人车溢价款，欧洲站放量，增速略低于BB-1000",
 "CS-200":"安全座椅刚通过ECE复审，召回整改完成恢复销售，谨慎申报",
 "MB-300":"新生儿提篮开学季联动，库龄偏高控制增速",
 "BF-150":"奶瓶复购王，私域+TikTok达人矩阵扩张，激进申报",
 "BF-250":"大容量款随BF-150套装带动，高申报",
 "FM-02":"辅食机开学季+Q4礼赠场景，备货积极",
 "SC-250":"吸管杯高复购，达人种草见效，申报偏高",
 "CM-90":"床垫大件，渠道费侵蚀毛利，申报克制",
 "NB-DB01":"纸尿裤日用走量款，大促备货激进，超阶段带上限",
 "NB-DB02":"夜用款毛利更优，同步激进申报",
 "NB-Pull":"拉拉裤增速略降，申报中高",
 "FW-80":"湿巾高频复购但客单低，申报中高",
 "BS-4P":"床品套装换季备货，申报偏高",
 "MP-60":"隔尿垫走量，申报中等",
 "NP-01":"床围护栏新品类渗透，申报中等",
 "BS-300":"洗护二类械字号，合规口径下稳健申报",
 "CM-50":"护臀膏高复购低客单，申报中等",
 "TK-100":"积木开学季+送礼双场景，申报偏高",
 "SW-60":"感统球细分赛道，申报中等",
 "HT-01":"背带存量竞争，申报克制",
 "TP-03":"水壶成熟期稳定盘，申报偏高需复核",
 "PT-02":"体温计健康类目渗透率低，申报中等",
 "SW-01":"睡袋秋冬季主推，窗口5个月，申报中高",
 "BB-Rain":"雨罩配件战略退出评估中，申报负增长清库口径",
 "CM-Winter":"冬装季节款，窗口4个月，申报偏高需复核",
 "TK-Xmas":"圣诞限定款窗口仅3个月，申报偏高需复核",
}
for r in rows:
    ws.append([r["sku"], r["cat"], r["stage"], r["draft"], notes.get(r["sku"],"")])
style_header(ws, ws.max_row, 5)
ws.append([])
ws.append(["申报说明","草稿增速为品类经理建议值，须经LC-006阶段钳制与LC-007品类校验后方可成为正式目标；超阶段带草稿（如NB-DB01 +36%超成熟期重点投入上限20%）将被钳制","","",""])
autowidth(ws,[11,10,11,11,80]); wrap_all(ws,2)
wb.save(os.path.join(ATT,"附件04_品类经理目标草稿与说明.xlsx")); print("att04")

# ================= deliverable《2026商品阶段目标设定表》 =================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "SKU阶段目标总表"
write_title(ws, "棉朵BloomBaby · 2026商品阶段目标设定表（基准日2025-11-01）", 12)
ws.append(["SKU编码","一级类目","商品名称","阶段","战略分级","2025基数(M)","草稿增速%","阶段带","钳制后增速%","调平系数","2026目标(M)","调整标记"]); style_header(ws, 2, 12)
for r in rows:
    band_txt = "专项" if r["flag"] == "清库目标" else f"{r['band'][0]}~{r['band'][1]}" if r["band"] else "—"
    g1_txt = "—" if r["g1"] is None else r["g1"]
    ws.append([r["sku"], r["cat"], r["name"], r["stage"], r["grade"], r["gmv"], r["draft"], band_txt, g1_txt,
               round(r["scale"], 4) if r["scale"] != 1 else 1, round(r["target"], 4), r["flag"] or "—"])
ws.append(["合计","—","27个SKU","—","—",round(sum(r["gmv"] for r in rows),2),"—","—","—","—",round(sum(r["target"] for r in rows),3),"—"])
style_header(ws, ws.max_row, 12)
autowidth(ws, [11,10,20,10,12,12,11,12,12,10,12,16]); wrap_all(ws, 3)
ws2 = wb.create_sheet("阶段KPI汇总")
ws2.append(["阶段","SKU数","2025基数(M)","2026目标(M)","加权增速%","毛利率下限(加权)","周转天数上限","广告占比上限%"]); style_header(ws2, 1, 8)
for st in ["成长期","成熟期","季节性","退出评估"]:
    sub = [r for r in rows if (r["stage"] == st) or (st == "退出评估" and r["flag"] == "清库目标")]
    if not sub: continue
    base = sum(r["gmv"] for r in sub); tgt = sum(r["target"] for r in sub)
    # 毛利率下限加权：清库目标SKU不考核→剔除
    mg_sub = [r for r in sub if r["margin_floor"] is not None]
    mg_w = sum(r["margin_floor"] * r["gmv"] for r in mg_sub) / sum(r["gmv"] for r in mg_sub) if mg_sub else None
    turns = "—" if st == "退出评估" else TURNS_CAP.get(st if st != "退出评估" else "季节性")
    ad = "0" if st == "退出评估" else AD_CAP.get(st)
    ws2.append([st, len(sub), round(base,3), round(tgt,3), round((tgt/base-1)*100,2),
                round(mg_w,1) if mg_w else "不考核", turns, ad])
style_header(ws2, ws2.max_row, 8)
autowidth(ws2, [12,8,14,14,12,18,14,16]); wrap_all(ws2, 2)
ws3 = wb.create_sheet("品类集团校验")
ws3.append(["一级类目","战略分级","2025基数(M)","草稿隐含目标(M)","草稿隐含增速%","调平系数","2026目标(M)","校验增速%","增速带","校验结果"]); style_header(ws3, 1, 10)
for cat in ["消耗品","喂养","家居","出行","洗护","玩具","健康","服饰","配件"]:
    cc = cats_calc[cat]
    lo, hi = CAT_CAP[cc["grade"]]
    ws3.append([cat, cc["grade"], round(cc["base"],3), round(cc["tgt1"],3), round(cc["implied"]*100,2),
                round(cc["scale"],4), round(cc["tgt_final"],3), round((cc["tgt_final"]/cc["base"]-1)*100,2),
                f"{lo}%~{hi}%", cc["action"]])
style_header(ws3, ws3.max_row, 10)
autowidth(ws3, [10,12,12,14,12,10,12,10,12,16]); wrap_all(ws3, 2)
ws4 = wb.create_sheet("渠道结构校正")
ws4.append(["一级类目","品类2026目标(M)"] + CH_NAMES + ["校正说明"]); style_header(ws4, 1, 10)
for cat in ["消耗品","喂养","家居","出行","洗护","玩具","健康","服饰","配件"]:
    cc = cats_calc[cat]
    ws4.append([cat, round(cc["tgt_final"],3)] + cc["ch_gmv"] + [f"系数{CH_COEF}归一化"])
ws4.append([])
ws4.append(["渠道增长系数", "—"] + CH_COEF + ["见附件03"])
style_header(ws4, ws4.max_row, 10)
autowidth(ws4, [10,14] + [13]*7 + [16]); wrap_all(ws4, 2)
ws5 = wb.create_sheet("季节性与退出SKU专项")
ws5.append(["SKU编码","商品名称","窗口月数","Q4占比%","草稿增速%","调整后增速%","2026目标(M)","Q4目标(M)","专项说明"]); style_header(ws5, 1, 9)
for r in rows:
    if r["stage"] == "季节性":
        ws5.append([r["sku"], r["name"], r["win"], r["q4"], r["draft"], r["g_final"], round(r["target"],4), round(r["q4_target"],4), r["note"] or r["flag"]])
autowidth(ws5, [11,20,10,10,11,12,12,12,60]); wrap_all(ws5, 2)
ws6 = wb.create_sheet("口径说明")
ws6.append(["说明项","内容"]); style_header(ws6, 1, 2)
for a,b in [
 ("目标公式","SKU 2026目标=2025基数×(1+钳制后增速×品类调平系数)；调平系数=允许增速÷实际隐含增速，作用于增速率（LC-007）；钳制=草稿增速约束至阶段×品类战略分级增速带（LC-006），季节性窗口≤4月上限-3pp"),
 ("调平","品类合计隐含增速超出品类战略增速带时，品类内SKU钳制后增速率按同一调平系数等比调平（LC-007，保留相对增速结构）；本次喂养、出行两品类触发调平"),
 ("专项","BB-Rain季节性+退出评估按LC-005清库口径：目标=基数×0.70，去化率≥85%，2026-03-31前清完"),
 ("渠道分解","渠道GMV=品类2026目标×(mix%×增长系数)归一化权重；SKU层不单独拆渠道"),
 ("Q4目标","SKU目标×Q4占比（常规=品类占比，季节性=自身窗口权重）"),
 ("库存目标","目标GMV×1e6÷建议零售价×周转天数÷365（简化测算口径，用于库存容量规划）"),
]: ws6.append([a,b])
autowidth(ws6,[16,110]); wrap_all(ws6,2)
wb.save(os.path.join(DEL,"2026商品阶段目标设定表.xlsx")); print("deliverable done")
