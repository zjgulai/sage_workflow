#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057019531169576 供应商绩效与退出工作流 > 制定供应商整改计划
场景：2025Q4供应商绩效季评后整改计划制定（基准日2025-11-01）。
数据源：tmp/wave23/wave23_master.json（质量/交付/集中度/客诉/CAPA）。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
from xlsx_common import style_header, autowidth, write_title, wrap_all
import openpyxl

BASE = "/Users/pray/project/xpert/answers/7705057019531169576"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

M = json.load(open("/Users/pray/project/xpert/tmp/wave23/wave23_master.json"))
SUP = {s['code']: s for s in M['suppliers']}
SKU = {s['code']: s for s in M['skus']}
Q = M['agg']['quality']; DLV = M['agg']['delivery']; G = M['agg']['grades']
CONC = M['agg']['concentration']
DIRECT = ['SUP-01','SUP-02','SUP-03','SUP-04','SUP-05','SUP-06','SUP-07']
GRADE_CN = {'A':'优秀','B':'良好','C':'合格','D':'不合格'}

# ============ 附件01 供应商绩效证据汇总 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "绩效证据汇总"
write_title(ws, "供应商绩效证据汇总（2025Q3质量+交付考核窗口+集中度，基准日2025-11-01）", 16)
ws.append([])
ws.append(["供应商编码","供应商名称","质量等级","批次合格率(%)","检验缺陷率(%)","客诉PPM","CAPA按期率(%)",
           "交付等级","准时率-笔数(%)","订单满足率(%)","平均延迟(天)","采购占比(%)","状态","整改触发"])
style_header(ws, ws.max_row, 14)
spend = M['agg']['spend']; total_amt = CONC['total']
for s in DIRECT:
    q, d, g = Q[s], DLV[s], G[s]
    share = round(spend[s]['amount']/total_amt*100,2)
    trig = []
    if q and G[s]['quality'] in ('C','D'): trig.append(f"质量{G[s]['quality']}级")
    if s in DLV and G[s]['delivery'] in ('C','D'): trig.append(f"交付{G[s]['delivery']}级")
    if s == 'SUP-07': trig.append("Top1集中55.72%预防关注")
    if s == 'SUP-06': trig.append("冻结中")
    ws.append([s, SUP[s]['name'], G[s]['quality'], q['lot_pass_rate'], q['defect_rate'], q['ppm_cust'], q['capa_rate'],
               G[s]['delivery'], d['otp_cnt'], d['fill'], d['avg_late'], share, SUP[s]['status'],
               '；'.join(trig) if trig else '—'])
autowidth(ws, [11,26,8,12,12,10,12,8,14,14,12,10,22,40]); wrap_all(ws, 3)

ws2 = wb.create_sheet("失败证据明细")
write_title(ws2, "整改证据明细：不合格批次/迟到PO/CAPA逾期（SUP-03/05/06）", 10)
ws2.append([]); ws2.append(["供应商","证据类型","单据号","关联SKU","问题摘要","日期/期限","状态"])
style_header(ws2, ws2.max_row, 7)
for L in sorted(M['lots'], key=lambda x:x['inspect_date']):
    if L['supplier'] in ('SUP-03','SUP-05','SUP-06') and L['judge']=='不合格':
        ws2.append([L['supplier'],'不合格批次',L['lot_id'],L['sku'],
                    f"致命{L['crit']}/严重{L['major']}/轻微{L['minor']}（抽样{L['sample_size']}）",
                    L['inspect_date'],'不合格'])
for p in sorted(M['pos'], key=lambda x:x['po_id']):
    if p['supplier'] in ('SUP-03','SUP-05','SUP-06') and not p['on_time'] and p['promised'] <= '2025-10-31':
        ws2.append([p['supplier'],'迟到PO',p['po_id'],p['item'],
                    f"延期{p['late_days']}天（承诺{p['promised']}→实际{p['actual']}）",
                    p['actual'],'迟到'])
for c in M['capas']:
    if c['supplier'] in ('SUP-03','SUP-05','SUP-06') and (c['status']!='已关闭' or (c['close_date'] and c['due_date'] and c['close_date']>c['due_date'])):
        ws2.append([c['supplier'],'CAPA未按期',c['capa_id'],c['sku'],
                    f"{c['issue']}（来源{c['source']}/{c['ref']}）",
                    f"到期{c['due_date']} 关闭{c['close_date'] or '未关闭'}",c['status']])
autowidth(ws2, [10,12,14,10,56,26,10]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件01_供应商绩效证据汇总.xlsx"))

# ============ 附件02 整改与退出规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "整改规则"
write_title(ws, "供应商整改与退出规则 RM-2025-Q4（2025-11版）", 5)
ws.append([])
ws.append(["规则编号","规则内容","触发/判定条件","时限/门槛","权威参数"])
style_header(ws, ws.max_row, 5)
rules = [
 ("RM-01","整改触发：质量或交付任一维度C级→限期整改；任一维度D级→强制整改+退出评估并行；B级且Top1集中度>50%→预防性监控","以季评等级为准","—","等级见季评报告"),
 ("RM-02","整改启动时限：D级供应商自季评发布起5个工作日内启动；C级15个工作日内启动","季评发布=2025-11-07","D级≤11-14/C级≤11-28","—"),
 ("RM-03","8D报告要求：D级须提交质量+交付双根因8D；C级至少1份8D或等效改善计划","整改启动后30天内提交","D级8D≤12-15","—"),
 ("RM-04","CAPA清偿：供应商名下逾期未关闭CAPA须在整改期内全部关闭；新客诉CAPA按期开出率纳入验证","整改期=启动日起90天","逾期CAPA清零≤次年2月","—"),
 ("RM-05","验证门：V1=8D提交后10个工作日内现场/数据验证；V2=整改启动后30天复核；连续2次验证不通过→升级","每次验证出验证报告","V1/V2双门","—"),
 ("RM-06","升级与退出：整改期内再发生致命缺陷批次或OTP-Cnt<80%→直接启动退出程序；连续2个季度质量+交付均达B级以上→恢复正常考核","任一触发即升级","—","—"),
 ("RM-07","冻结供应商：冻结期内不新增PO；整改验收（V2通过+CAPA清零）后方可解冻，解冻需采购经理+质量经理双签","SUP-06适用","—","—"),
 ("RM-08","替代寻源：D级供应商对应类目须在整改期内（90天）完成至少1家替代供应商准入或明确维持单一来源的风险接受决议","SUP-05配件/服饰、SUP-06洗护、SUP-03家居","准入≤2026-02-05","—"),
]
for r in rules: ws.append(list(r))
autowidth(ws, [10, 60, 40, 24, 16]); wrap_all(ws, 3)
wb.save(os.path.join(ATT, "附件02_整改与退出规则.xlsx"))

# ============ 附件03 CAPA与客诉明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "CAPA明细"
write_title(ws, "整改相关供应商CAPA记录（2025Q3，基准日2025-11-01）", 10)
ws.append([])
ws.append(["CAPA编号","供应商编码","供应商名称","来源","关联单据","SKU","问题描述","开启日期","到期日期","关闭日期","状态","是否按期"])
style_header(ws, ws.max_row, 12)
for c in sorted(M['capas'], key=lambda x:x['capa_id']):
    if c['supplier'] in ('SUP-03','SUP-05','SUP-06'):
        ontime = '是' if (c['close_date'] and c['due_date'] and c['close_date']<=c['due_date']) else ('否' if c['close_date'] else '未关闭')
        ws.append([c['capa_id'], c['supplier'], SUP[c['supplier']]['name'], c['source'], c['ref'], c['sku'],
                   c['issue'], c['open_date'], c['due_date'], c['close_date'] or '—', c['status'], ontime])
autowidth(ws, [14,10,24,10,14,10,24,11,11,11,12,9]); wrap_all(ws, 3)
ws2 = wb.create_sheet("客诉明细")
write_title(ws2, "整改相关供应商质量客诉记录（2025Q3）", 9)
ws2.append([])
ws2.append(["客诉编号","日期","供应商编码","供应商名称","SKU","渠道","客诉类别","涉及数量","状态"])
style_header(ws2, ws2.max_row, 9)
for c in sorted(M['complaints'], key=lambda x:x['cid']):
    if c['supplier'] in ('SUP-03','SUP-05','SUP-06'):
        ws2.append([c['cid'], c['date'], c['supplier'], SUP[c['supplier']]['name'], c['sku'],
                   c['channel'], c['category'], c['qty'], c['status']])
autowidth(ws2, [14,11,10,24,10,14,16,10,10]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件03_CAPA与客诉明细.xlsx"))

# ============ 附件04 供应商状态与替代方案 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "供应商状态"
write_title(ws, "供应商状态与替代方案（2025-11-01）", 9)
ws.append([])
ws.append(["供应商编码","供应商名称","当前状态","涉及类目","涉及SKU","采购占比(%)","替代供应商","替代状态","备注"])
style_header(ws, ws.max_row, 9)
ALT = M['alt_map']; SKU_SUP = M['sku_sup']
for s in DIRECT:
    skus = [k for k,v in SKU_SUP.items() if s in v]
    share = round(spend[s]['amount']/total_amt*100,2)
    alts = sorted({ALT[k] for k in skus if k in ALT})
    ws.append([s, SUP[s]['name'], SUP[s]['status'], SUP[s]['scope'], '、'.join(skus[:6])+('…' if len(skus)>6 else ''),
               share, '、'.join(alts) if alts else '无合格备选',
               '已准入-试产' if alts else '—', SUP[s]['note']])
autowidth(ws, [11,26,16,18,40,10,16,14,36]); wrap_all(ws, 3)
ws2 = wb.create_sheet("退出决策参考")
write_title(ws2, "退出评估参考要素", 3)
ws2.append([]); ws2.append(["要素","说明",""])
style_header(ws2, ws2.max_row, 3)
for r in [
 ("退出触发","D级整改期内再发生致命缺陷批次/OTP-Cnt<80%（RM-06）；或整改期满验证仍不通过"),
 ("退出范围","仅终止该供应商新PO；存量PO照常履约至完结；已入库库存按正常流程消化"),
 ("替代衔接","退出类目须同步完成替代供应商准入（RM-08），避免类目断供"),
 ("决策权限","退出决议需采购经理+质量经理+供应链总监三方会签，报COO备案"),
]: ws2.append(list(r))
autowidth(ws2, [16,90,4]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件04_供应商状态与替代方案.xlsx"))

# ============ Deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "整改对象与根因"
write_title(ws, "供应商整改计划-整改对象与根因分析（基准日2025-11-01）", 8)
ws.append([])
ws2_ = ws
ws2_.append(["供应商","整改级别","触发证据","根因分析","整改目标",""])
style_header(ws2_, ws2_.max_row, 6)
objs = [
 ("SUP-05青岛海柔母婴","D级-强制整改+退出评估",
  "质量D（批次合格率58.3%/PPM1,919.7/CAPA按期0%）+交付D（OTP-Cnt75.0%/6笔迟到最大24天）+单一来源SKU（BB-Rain/CM-Winter/HT-01）",
  "不合格批次5批集中于BB-Rain婴儿车雨罩/HT-01婴儿背带/CM-Winter连体睡衣（LOT-2025-0001/0008/0017/0028/0039），其中LOT-2025-0017含致命缺陷；CM-Winter相关CAPA逾期未关闭（CAPA-2025-015/016/019），BB-Rain工艺验证CAPA逾期（018）；交付延期集中于配件/服饰小批量多频PO",
  "30天内8D双根因报告；CAPA清零；OTP-Cnt≥80%；替代寻源启动",""),
 ("SUP-06苏州云舒母婴","D级-维持冻结+退出评估",
  "质量D（批次66.7%/PPM2,223.5/致命缺陷3批/CAPA按期25%）+交付D（OTP-Cnt77.8%）+2025-09-15冻结新单+洗护类目唯一来源",
  "BS-300婴儿洗发沐浴与CM-50护臀膏频繁致命缺陷（LOT-2025-0012/0055/0069）；CAPA-2025-020逾期未关闭、021/022/023关闭超期（按期率仅25%）；存量PO仍有4笔迟到",
  "冻结期内存量PO履约审查；退出评估决议；洗护替代寻源90天",""),
 ("SUP-03中山妙眠家居","C级-限期整改",
  "质量C（批次89.5%/CAPA按期75%/致命缺陷LOT-2025-0061）+交付C（OTP-Cnt82.9%/7笔迟到最大19天）+家居类目占比99.1%",
  "MP-60床品套装致命缺陷批次1次+严重缺陷批次1次；CAPA-2025-010关闭超期2天；交付延期集中于大件家居PO（平均12.3天）",
  "60天内CAPA清零+OTP提升计划（目标≥90%）+致命缺陷零复发；家居双源推进",""),
 ("SUP-07安吉婴行出行","预防性监控（绩效A/B）",
  "公司Top1采购占比55.72%、出行类目占比93.8%、大促计划占比57.16%",
  "绩效本身优秀（质量A/交付B），风险来自结构性集中而非履约失效",
  "不纳入整改；纳入集中度监控清单，Q1启动第二供应源开发",""),
]
for o in objs: ws2_.append(list(o))
autowidth(ws2_, [26,18,60,60,44,4]); wrap_all(ws2_, 3)

ws = wb.create_sheet("整改措施明细")
write_title(ws, "整改措施明细（行动/责任人/期限/验证门）", 8)
ws.append([])
ws.append(["措施编号","供应商","整改领域","具体措施","责任人","角色","期限","验证方式"])
style_header(ws, ws.max_row, 8)
acts = [
 ("A-01","SUP-05","质量-8D","提交质量+交付双根因8D报告（致命缺陷根因+延期根因）","林芳","质量工程师","2025-11-15","8D评审会"),
 ("A-02","SUP-05","质量-CAPA","清偿4条逾期CAPA（CAPA-2025-015/016/018/019）全部关闭","王建国","供应商质量经理","2025-11-30","CAPA台账复核"),
 ("A-03","SUP-05","质量-检验","BB-Rain/CM-Winter/HT-01来料100%全检致命+严重项，连续30天","林芳","质量工程师","2025-12-15","检验记录抽查"),
 ("A-04","SUP-05","交付-改进","提交交付改进计划：延期根因分析+安全库存+物流方案","陈伟","供应链经理","2025-12-10","计划评审"),
 ("A-05","SUP-05","集中-替代","配件/服饰类目替代供应商寻源启动（目标90天准入）","孙倩","供应商开发专员","2026-02-05","准入审核"),
 ("A-06","SUP-06","退出-评估","维持冻结；存量PO履约月度审查；12-15前提交退出评估决议材料","赵磊","采购经理","2025-12-15","月度履约报告"),
 ("A-07","SUP-06","集中-替代","洗护类目（BS-300婴儿洗发沐浴/CM-50护臀膏）替代供应商寻源","孙倩","供应商开发专员","2026-02-05","准入审核"),
 ("A-08","SUP-06","库存-缓冲","按双11+圣诞需求测算洗护类安全库存，覆盖冻结期缺口","陈伟","供应链经理","2025-11-30","库存测算表"),
 ("A-09","SUP-03","质量-CAPA","CAPA-2025-010关闭超期整改+全部CAPA按期关闭","林芳","质量工程师","2025-11-30","CAPA台账复核"),
 ("A-10","SUP-03","质量-检验","MP-60致命缺陷批次（LOT-2025-0061）供应商审核+来料强化","林芳","质量工程师","2025-12-15","审核报告"),
 ("A-11","SUP-03","交付-改进","交付OTP提升计划：目标OTP-Cnt≥90%（当前82.9%），大件运输方案优化","陈伟","供应链经理","2025-12-05","月度OTP跟踪"),
 ("A-12","SUP-03","集中-双源","家居类BS-4P/MP-60切换SUP-10试产比例提升至30%","孙倩","供应商开发专员","2026-01-31","采购订单占比"),
 ("A-13","SUP-07","集中-监控","纳入集中度月度监控；Q1启动出行第二供应源开发（不整改）","孙倩","供应商开发专员","2026-03-31","备选供应商清单"),
]
for a in acts: ws.append(list(a))
autowidth(ws, [10,10,12,60,12,16,12,14]); wrap_all(ws, 3)

ws = wb.create_sheet("验证与升级机制")
write_title(ws, "验证门与升级路径（RM-05/RM-06/RM-07）", 6)
ws.append([]); ws.append(["供应商","V1验证","V2验证","升级触发条件","退出决议时点","解冻条件",""])
style_header(ws, ws.max_row, 7)
ver = [
 ("SUP-05","8D提交后10个工作日内（≤11-25）现场验证8D有效性","整改启动后30天复核（≤12-15）：CAPA清零+检验记录+交付计划","整改期内再发生致命缺陷批次或OTP-Cnt<80%→直接启动退出程序","评估会2026-01-15","—"),
 ("SUP-06","月度存量PO履约审查（每月5日前）","整改启动后30天复核存量消化与CAPA清偿","同上；冻结期满仍不达标→退出","评估会2025-12-15","V2通过+CAPA清零+采购经理/质量经理双签（RM-07）"),
 ("SUP-03","8D/改善计划提交后10个工作日内验证","整改启动后30天复核（≤12-15）","连续2次OTP<85%或致命缺陷复发→升级整改","—","—"),
 ("SUP-07","—","—","—","—","—"),
]
for v_ in ver: ws.append(list(v_))
autowidth(ws, [10,40,40,52,18,40,4]); wrap_all(ws, 3)

ws = wb.create_sheet("里程碑时间表")
write_title(ws, "整改里程碑时间表（2025-11~2026-02）", 5)
ws.append([]); ws.append(["日期","里程碑","关联供应商","责任方",""])
style_header(ws, ws.max_row, 5)
ms = [
 ("2025-11-07","季评报告发布，整改正式启动","全部","供应链中心"),
 ("2025-11-14","SUP-05整改启动（D级5个工作日内）","SUP-05","林芳/陈伟"),
 ("2025-11-15","SUP-05双根因8D报告提交","SUP-05","林芳"),
 ("2025-11-25","SUP-05 V1验证","SUP-05","质量工程师"),
 ("2025-11-28","SUP-03整改启动（C级15个工作日内）","SUP-03","林芳/陈伟"),
 ("2025-11-30","SUP-05 CAPA清零；SUP-03 CAPA按期关闭；洗护安全库存测算","SUP-05/03/06","林芳/陈伟"),
 ("2025-12-05","SUP-03 OTP提升计划提交","SUP-03","陈伟"),
 ("2025-12-10","SUP-05交付改进计划提交","SUP-05","陈伟"),
 ("2025-12-15","SUP-05 V2验证；SUP-06退出评估决议材料截止","SUP-05/06","赵磊"),
 ("2026-01-15","SUP-05退出评估会","SUP-05","采购经理+质量经理+供应链总监"),
 ("2026-01-31","SUP-03家居双源切换30%；替代供应商准入目标","SUP-03/05/06","孙倩"),
 ("2026-02-05","替代供应商准入最终节点（RM-08）","SUP-05/06/03","孙倩"),
]
for m_ in ms: ws.append(list(m_))
autowidth(ws, [12,60,18,26,4]); wrap_all(ws, 3)
wb.save(os.path.join(DEL, "供应商整改计划.xlsx"))

# ============ derived.json ============
json.dump(dict(targets=['SUP-03','SUP-05','SUP-06'], watch=['SUP-07'],
               capa_counts={s: len([c for c in M['capas'] if c['supplier']==s]) for s in ['SUP-03','SUP-05','SUP-06']},
               compl_counts={s: len([c for c in M['complaints'] if c['supplier']==s]) for s in ['SUP-03','SUP-05','SUP-06']}),
          open(os.path.join(TMP,"derived.json"),"w"), ensure_ascii=False, indent=1)
print("capas:", {s: len([c for c in M['capas'] if c['supplier']==s]) for s in ['SUP-03','SUP-05','SUP-06']})
print("complaints:", {s: len([c for c in M['complaints'] if c['supplier']==s]) for s in ['SUP-03','SUP-05','SUP-06']})
print("done")
