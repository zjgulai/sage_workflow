#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056979547115264 供应商绩效与退出工作流 > 识别供应商集中风险
场景：双11+黑五+圣诞大促前供应商集中度风险审查（基准日2025-11-01）。
数据源：tmp/wave23/wave23_master.json。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
from xlsx_common import style_header, autowidth, write_title, wrap_all
import openpyxl
from collections import defaultdict

BASE = "/Users/pray/project/xpert/answers/7705056979547115264"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

M = json.load(open("/Users/pray/project/xpert/tmp/wave23/wave23_master.json"))
SUP = {s['code']: s for s in M['suppliers']}
SKU = {s['code']: s for s in M['skus']}
POS = M['pos']; PROMO = M['promo']; CONC = M['agg']['concentration']; CAT = M['agg']['cat_spend']
MONTHS = ['2025-04','2025-05','2025-06','2025-07','2025-08','2025-09','2025-10']

# 月度×供应商采购金额
mon_sup = defaultdict(float)
for p in POS:
    mon_sup[(p['supplier'], p['order_date'][:7])] += p['amount']

# ============ 附件01 采购金额汇总 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "供应商月度采购"
write_title(ws, "供应商月度采购金额汇总（USD，按PO下单日期归集，2025-04~10）", 12)
ws.append([])
hdr = ["供应商编码","供应商名称","类型"] + MONTHS + ["7个月合计","占比(%)"]
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
total_all = CONC['total']
for s in M['suppliers']:
    code = s['code']
    vals = [round(mon_sup.get((code, m), 0), 2) for m in MONTHS]
    tot = round(sum(vals), 2)
    ws.append([code, s['name'], s['type']] + vals + [tot, round(tot/total_all*100, 2)])
ws.append(["合计","—","—"] + [round(sum(mon_sup.get((sc,m),0) for sc in [x['code'] for x in M['suppliers']]),2) for m in MONTHS]
          + [total_all, 100.0])
autowidth(ws, [11,28,8]+[11]*7+[12,9]); wrap_all(ws, 3)

ws2 = wb.create_sheet("类目×供应商金额")
write_title(ws2, "一级类目×供应商采购金额（USD，2025-04~10）", 13)
ws2.append([])
cats = sorted(CAT.keys())
hdr2 = ["一级类目","类目合计"] + [s['name'][:12] for s in M['suppliers']] + ["类目内Top1占比(%)","供应商数"]
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for c in cats:
    sv = CAT[c]
    row = [c, sv['total']]
    for s in M['suppliers']:
        row.append(sv.get(s['code'], 0) if sv.get(s['code'],0) else '')
    row += [CONC['cat'] and next(r['top_share'] for r in CONC['cat'] if r['cat']==c),
            next(r['n_sup'] for r in CONC['cat'] if r['cat']==c)]
    ws2.append(row)
autowidth(ws2, [16,12]+[12]*10+[14,10]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("口径说明")
write_title(ws3, "采购金额口径", 2)
ws3.append([]); ws3.append(["项目","口径"])
style_header(ws3, ws3.max_row, 2)
for k,v in [
 ("统计窗口","2025-04-01~2025-10-31，按PO下单日期归集（7个月）"),
 ("金额","PO行项目金额=订购量×合同单价USD（含直接采购SKU与间接采购包装/五金）"),
 ("直接/间接","直接=成品SKU采购；间接=包装彩盒/外箱/说明书与五金配件"),
 ("币种","全部USD计价，无汇率折算"),
 ("数据源","ERP采购订单2025-10月结账口径"),
]: ws3.append([k,v])
autowidth(ws3, [14,90]); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, "附件01_采购金额汇总.xlsx"))

# ============ 附件02 大促采购计划 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "大促采购计划"
write_title(ws, "2025-11~2026-01大促采购计划（双11+黑五+圣诞+年货节窗口）", 8)
ws.append([])
ws.append(["供应商编码","供应商名称","类型","近3月月均采购(USD)","大促系数","计划采购金额3个月(USD)","占计划总额(%)","备注"])
style_header(ws, ws.max_row, 8)
plan_total = sum(p['plan_amount_3m'] for p in PROMO)
for p in PROMO:
    s = SUP[p['supplier']]
    ws.append([p['supplier'], s['name'], s['type'], p['recent_monthly_avg'], p['promo_factor'],
               p['plan_amount_3m'], round(p['plan_amount_3m']/plan_total*100,2) if plan_total else 0, p['note']])
ws.append(["合计","—","—","","", round(plan_total,2), 100.0, ""])
autowidth(ws, [11,28,8,16,10,20,12,40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
write_title(ws2, "大促计划口径", 2)
ws2.append([]); ws2.append(["项目","口径"])
style_header(ws2, ws2.max_row, 2)
for k,v in [
 ("计划窗口","2025-11-01~2026-01-31（双11 11-08~21、黑五11-28~12-02、圣诞12-15~25、年货节2026-01-10~02-17前段）"),
 ("计划金额","=近3月（2025-08~10）月均采购金额×大促系数，单位USD"),
 ("大促系数","按品类季节性与历史大促备货比例核定（纸尿裤/大件婴儿车需求刚性高系数较高）"),
 ("冻结供应商","SUP-06苏州云舒母婴2025-09-15起冻结新单，计划量=0，缺口由替代供应商另案评估"),
 ("用途","集中度风险的前瞻性验证：计划期集中度若显著高于历史期，风险等级上调"),
]: ws2.append([k,v])
autowidth(ws2, [14,90]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件02_大促采购计划.xlsx"))

# ============ 附件03 SKU供应商映射与单一来源 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "SKU供应商映射"
write_title(ws, "SKU-供应商映射与单一来源清单（2025-11-01）", 9)
ws.append([])
ws.append(["SKU编码","商品名称","一级类目","主供供应商","主供名称","合格备选供应商","备选状态","单一来源标记","近7月采购金额(USD)"])
style_header(ws, ws.max_row, 9)
ALT = M['alt_map']; SKU_SUP = M['sku_sup']
for sku in M['skus']:
    code = sku['code']
    prim = next((k for k,v in SKU_SUP.items() if code in v), '—')
    alt = ALT.get(code, '—')
    amt = sum(p['amount'] for p in POS if p['item']==code)
    ws.append([code, sku['name'], sku['cat1'], prim, SUP[prim]['name'] if prim!='—' else '',
               alt, '已准入-试产中' if alt!='—' else '无合格备选',
               '否' if alt!='—' else '是', round(amt,2)])
autowidth(ws, [11,20,10,11,26,11,14,11,16]); wrap_all(ws, 3)
ws2 = wb.create_sheet("单一来源汇总")
write_title(ws2, "单一来源SKU汇总（无合格备选）", 5)
ws2.append([]); ws2.append(["指标","数值","口径",""])
style_header(ws2, ws2.max_row, 4)
single_amt = CONC['single_sku_amt']; total = CONC['total']
for k,v,c in [
 ("单一来源SKU数","25/27","占比93.5%"),
 ("单一来源采购金额", f"${single_amt:,.2f}", "占总采购额"),
 ("单一来源金额占比", f"{CONC['single_sku_share']}%", "分母=7个月总采购额"),
 ("有备选SKU","BS-4P、MP-60","备选=SUP-10温州童安家纺（已准入试产）"),
]: ws2.append([k,v,c,""])
autowidth(ws2, [22,30,30,4]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件03_SKU供应商映射与单一来源.xlsx"))

# ============ 附件04 集中风险识别规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "识别规则"
write_title(ws, "供应商集中风险识别规则 CR-2025-11（2025-11版）", 5)
ws.append([])
ws.append(["规则编号","规则内容","计算/判定条件","分级","权威参数"])
style_header(ws, ws.max_row, 5)
rules = [
 ("CR-01","公司维度集中度：HHI=Σ(供应商采购占比%)²；Top1/Top3/Top5集中度=前N家占比合计","占比=供应商采购金额/总采购金额","—","HHI/占比公式"),
 ("CR-02","HHI风险分级：<1,500低；1,500~2,500中；>2,500高","分母=统计期总采购额","高/中/低","阈值固定"),
 ("CR-03","Top1供应商占比分级：≤30%低；30~50%中；>50%高","同上","高/中/低","阈值固定"),
 ("CR-04","类目维度集中度：单一供应商类目采购占比>80%且该类目采购额占总额>10%→类目高风险；60~80%→中风险","类目=SKU一级类目","高/中/低","双条件同时满足"),
 ("CR-05","单一来源SKU：无合格备选供应商的SKU；其采购金额占比>50%→整体高风险","备选=已准入且通过质量审核","高/中/低","阈值固定"),
 ("CR-06","状态叠加风险：Top1或类目Top1供应商处于冻结/整改/黑名单状态→风险等级上调一级","状态见附件05","上调","—"),
 ("CR-07","前瞻验证：大促计划期（2025-11~2026-01）Top1占比较历史期上升>5pp→维持或上调风险","计划占比vs历史占比","—","—"),
 ("CR-08","风险清单输出：每项风险须给出风险对象、风险类型、量化依据、等级、应对建议","—","高/中/低","—"),
]
for r in rules: ws.append(list(r))
autowidth(ws, [10, 56, 40, 12, 18]); wrap_all(ws, 3)
wb.save(os.path.join(ATT, "附件04_集中风险识别规则.xlsx"))

# ============ 附件05 供应商基础信息 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "供应商基础信息"
write_title(ws, "供应商基础信息（2025-11-01）", 9)
ws.append([])
ws.append(["供应商编码","供应商名称","类型","类目范围","国家","评级","状态","账期(天)","风险备注"])
style_header(ws, ws.max_row, 9)
for s in M['suppliers']:
    ws.append([s['code'], s['name'], s['type'], s['scope'], s['country'], s['rating'], s['status'],
               45 if s['code'] in ('SUP-03','SUP-07') else 30, s['note']])
autowidth(ws, [11,28,8,34,8,8,26,10,44]); wrap_all(ws, 3)
ws2 = wb.create_sheet("状态说明")
write_title(ws2, "供应商状态口径", 2)
ws2.append([]); ws2.append(["状态","含义",""])
style_header(ws2, ws2.max_row, 3)
for r in [
 ("正常","可正常下单与付款"),
 ("冻结","2025-09-15起因质量整改冻结新单，存量PO照常履约（SUP-06）"),
 ("已准入-试产","SUP-10温州童安家纺2025-08准入，仅小批量试产"),
]: ws2.append(list(r))
autowidth(ws2, [16,70,4]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件05_供应商基础信息.xlsx"))

# ============ Deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "集中度指标"
write_title(ws, "公司维度集中度指标（2025-04~10，7个月）", 6)
ws.append([])
for k,v in [("总采购金额(USD)", f"{CONC['total']:,.2f}"), ("HHI", CONC['hhi']),
            ("Top1供应商", f"{CONC['top1']} {SUP[CONC['top1']]['name']}（{CONC['top1_share']}%）"),
            ("Top3集中度", f"{CONC['top3_share']}%"), ("Top5集中度", f"{CONC['top5_share']}%")]:
    ws.append([k, v])
ws.append([])
ws.append(["排名","供应商","采购金额(USD)","占比(%)","累计占比(%)",""])
style_header(ws, ws.max_row, 6)
cum = 0
for i,(s,sh) in enumerate(CONC['ranked'],1):
    amt = M['agg']['spend'][s]['amount']; cum += sh
    ws.append([i, f"{s} {SUP[s]['name']}", f"{amt:,.2f}", sh, round(cum,2), ""])
autowidth(ws, [6,34,16,10,12,4]); wrap_all(ws, 3)

ws2 = wb.create_sheet("类目集中度")
write_title(ws2, "类目维度集中度（CR-04）", 7)
ws2.append([]); ws2.append(["一级类目","类目采购额(USD)","占总额(%)","Top1供应商","Top1金额","Top1占比(%)","风险判定"])
style_header(ws2, ws2.max_row, 7)
for r in CONC['cat']:
    share_total = round(r['total']/CONC['total']*100,1)
    risk = '高' if (r['top_share']>80 and share_total>10) else ('中' if r['top_share']>60 else '低')
    ws2.append([r['cat'], f"{r['total']:,.2f}", share_total, f"{r['top_sup']} {SUP[r['top_sup']]['name']}",
                f"{r['top_amt']:,.2f}", r['top_share'], risk])
autowidth(ws2, [16,14,10,26,14,12,10]); wrap_all(ws2, 3)

ws3 = wb.create_sheet("单一来源清单")
write_title(ws3, "单一来源SKU清单（无合格备选）", 6)
ws3.append([]); ws3.append(["SKU编码","商品名称","一级类目","主供","近7月采购额(USD)","单一来源金额占比(%)"])
style_header(ws3, ws3.max_row, 6)
single = [x for x in CONC['single_sku']]
for x in sorted(single, key=lambda x:-x['amount']):
    ws3.append([x['sku'], SKU[x['sku']]['name'], SKU[x['sku']]['cat1'], x['supplier'], f"{x['amount']:,.2f}",
                round(x['amount']/CONC['total']*100,2)])
ws3.append(["合计","—","—","—", f"{CONC['single_sku_amt']:,.2f}", CONC['single_sku_share']])
autowidth(ws3, [11,20,10,10,16,16]); wrap_all(ws3, 3)

ws4 = wb.create_sheet("风险清单")
write_title(ws4, "集中风险清单与等级（CR-08）", 6)
ws4.append([]); ws4.append(["风险编号","风险对象","风险类型","量化依据","风险等级","应对建议"])
style_header(ws4, ws4.max_row, 6)
risks = [
 ("R-01","SUP-07安吉婴行出行","公司级采购集中","Top1占比55.7%>50%（CR-03高）；HHI 3,626.8>2,500（CR-02高）；Top3=85.1%","高","启动第二供应源开发：婴儿车/提篮/座椅类目Q1前完成2家备选供应商准入与小批量试产；大促期间对SUP-07下单采用80/20分单策略"),
 ("R-02","出行类目","类目级集中","SUP-07占出行类采购93.8%（$1,765,400/$1,881,775），类目占总额59.4%>10%（CR-04高）","高","出行大件（BB-1000/BB-1100/CS-200/MB-300）全部单一来源；建议将CS-200提篮式座椅列为首批分单品类，评估SUP-04/新增供应商承接能力"),
 ("R-03","SUP-06苏州云舒母婴","状态叠加+单一来源","洗护类目100%单一来源（$30,000），且供应商2025-09-15冻结新单（CR-06上调）；BS-300/CM-50无备选","高","立即启动洗护类替代供应商寻源（目标11月底前完成准入）；存量库存按双11+圣诞需求测算备货缓冲；冻结期内不新增采购敞口"),
 ("R-04","25个单一来源SKU","结构性集中","单一来源采购额$3,062,526占总采购96.7%>50%（CR-05高）","高","按GMV贡献排序建立单一来源SKU分级：出行大件/纸尿裤/喂养前三大类优先双源；家居类BS-4P/MP-60已有SUP-10备选可加快切换验证"),
 ("R-05","SUP-03中山妙眠家居","类目集中+履约","家居类Top1占比99.1%（$587,650/$593,102）；近7月交付OTP 82.9%（C级）","中","家居类已导入SUP-10试产，Q1将BS-4P/MP-60采购比例提升至30%；同步纳入交付整改计划"),
 ("R-06","大促计划期","前瞻集中度","计划期Top1（SUP-07）占比升至57.16%（$365,690/$639,815.05计划总额），较历史55.72%上升1.44pp且绝对敞口为近3月月均1.45倍；叠加CR-07方向性恶化（CR-07）","高","双11备货窗口对SUP-07订单前置30天下达并设安全库存缓冲；同步启动备选供应商打样，避免大促单点依赖"),
]
for r in risks: ws4.append(list(r))
autowidth(ws4, [9,22,14,52,8,60]); wrap_all(ws4, 3)
wb.save(os.path.join(DEL, "供应商集中风险识别报告.xlsx"))

# ============ derived.json ============
plan_total = sum(p['plan_amount_3m'] for p in PROMO)
derived = dict(
    total=CONC['total'], hhi=CONC['hhi'], top1=CONC['top1'], top1_share=CONC['top1_share'],
    top3_share=CONC['top3_share'], top5_share=CONC['top5_share'], ranked=CONC['ranked'],
    cat=CONC['cat'], single_count=len(CONC['single_sku']), single_amt=CONC['single_sku_amt'],
    single_share=CONC['single_sku_share'],
    promo_total=round(plan_total,2),
    promo_shares={p['supplier']: round(p['plan_amount_3m']/plan_total*100,2) for p in PROMO},
)
json.dump(derived, open(os.path.join(TMP,"derived.json"),"w"), ensure_ascii=False, indent=1)
print("HHI", CONC['hhi'], "top1", CONC['top1_share'], "top3", CONC['top3_share'], "single", CONC['single_sku_share'])
print("promo shares:", derived['promo_shares'])
print("done")
