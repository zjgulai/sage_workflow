#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057031493783331 供应商绩效与退出工作流 > 计算供应商交付指标
场景：2025Q4供应商绩效季评-交付维度核算（基准日2025-11-01），7家直接采购供应商。
口径：承诺发货日≤2025-10-31的PO进入交付考核；其后为在途未到期PO单列。
数据源：tmp/wave23/wave23_master.json。产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
from xlsx_common import style_header, autowidth, write_title, wrap_all
import openpyxl
from collections import defaultdict

BASE = "/Users/pray/project/xpert/answers/7705057031493783331"
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

M = json.load(open("/Users/pray/project/xpert/tmp/wave23/wave23_master.json"))
SUP = {s['code']: s for s in M['suppliers']}
SKU = {s['code']: s for s in M['skus']}
POS = M['pos']
CUTOFF = '2025-10-31'
DIRECT = ['SUP-01','SUP-02','SUP-03','SUP-04','SUP-05','SUP-06','SUP-07']
GRADE_CN = {'A':'优秀','B':'良好','C':'合格','D':'不合格'}

def grade(v):
    if v['otp_cnt'] >= 95 and v['fill'] >= 98: return 'A'
    if v['otp_cnt'] >= 90 and v['fill'] >= 95: return 'B'
    if v['otp_cnt'] >= 80 and v['fill'] >= 90: return 'C'
    return 'D'

# ============ 分供应商交付指标（与master agg同口径，仅7家直接供应商） ============
D = {}
for s in DIRECT:
    P_all = [p for p in POS if p['supplier']==s]
    P = [p for p in P_all if p['promised'] <= CUTOFF]
    Pf = [p for p in P_all if p['promised'] > CUTOFF]
    n = len(P); ot = sum(1 for p in P if p['on_time'])
    ord_tot = sum(p['ordered'] for p in P); shp_tot = sum(p['shipped'] for p in P)
    ot_qty = sum(p['shipped'] for p in P if p['on_time'])
    late = [p['late_days'] for p in P if not p['on_time']]
    v = dict(pos=n, on_time=ot, late=n-ot, future_pos=len(Pf),
             otp_cnt=round(ot/n*100,1), otp_qty=round(ot_qty/shp_tot*100,1) if shp_tot else 0,
             ordered=ord_tot, shipped=shp_tot, fill=round(shp_tot/ord_tot*100,1),
             avg_late=round(sum(late)/len(late),1) if late else 0,
             max_late=max(late) if late else 0)
    v['grade'] = grade(v)
    D[s] = v

# ============ 附件01 采购订单发货台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "考核PO明细"
write_title(ws, "采购订单发货台账-交付考核PO（承诺发货日≤2025-10-31，7家直接供应商）", 15)
ws.append([])
ws.append(["PO号","供应商编码","供应商名称","行项目类型","SKU/物料编码","品名","一级类目","下单日期","承诺发货日","实际发货日","订购量","实发量","按时标记","延期天数","单价USD","金额USD"])
style_header(ws, ws.max_row, 16)
for p in sorted([p for p in POS if p['supplier'] in DIRECT and p['promised'] <= CUTOFF], key=lambda x:(x['order_date'],x['po_id'])):
    ws.append([p['po_id'], p['supplier'], SUP[p['supplier']]['name'], p['item_type'], p['item'], p['item_name'],
               p['category1'], p['order_date'], p['promised'], p['actual'], p['ordered'], p['shipped'],
               '按时' if p['on_time'] else '迟到', p['late_days'], p['unit_price'], p['amount']])
autowidth(ws, [13,10,24,10,12,18,14,11,12,12,9,9,8,8,9,10]); wrap_all(ws, 3)

ws2 = wb.create_sheet("在途未到期PO")
write_title(ws2, "在途未到期PO（承诺发货日>2025-10-31，不计入交付考核）", 13)
ws2.append([])
ws2.append(["PO号","供应商编码","供应商名称","SKU/物料编码","品名","下单日期","承诺发货日","订购量","单价USD","金额USD"])
style_header(ws2, ws2.max_row, 10)
for p in sorted([p for p in POS if p['supplier'] in DIRECT and p['promised'] > CUTOFF], key=lambda x:(x['order_date'],x['po_id'])):
    ws2.append([p['po_id'], p['supplier'], SUP[p['supplier']]['name'], p['item'], p['item_name'],
                p['order_date'], p['promised'], p['ordered'], p['unit_price'], p['amount']])
autowidth(ws2, [13,10,24,12,18,11,12,9,9,10]); wrap_all(ws2, 3)

ws3 = wb.create_sheet("口径说明")
write_title(ws3, "交付指标口径", 2)
ws3.append([]); ws3.append(["项目","口径"])
style_header(ws3, ws3.max_row, 2)
for k,v in [
 ("考核范围","7家直接采购供应商SUP-01~SUP-07；间接供应商SUP-08包装/SUP-09五金与试产SUP-10不在本考核范围"),
 ("考核窗口","PO下单日期2025-04-01~2025-10-31；承诺发货日≤2025-10-31的PO进入交付考核"),
 ("在途未到期","承诺发货日>2025-10-31的PO列入「在途未到期PO」表，不计入任何交付指标分母"),
 ("按时判定","实际发货日≤承诺发货日为按时（含提前发货）；迟到天数=实际-承诺（自然日）"),
 ("准时发货率(笔数)","=按时PO数/考核PO数×100%"),
 ("准时发货率(数量)","=按时PO实际发货量合计/考核PO实际发货量合计×100%（分母=实发量，非订购量）"),
 ("订单满足率","=考核PO实际发货量合计/考核PO订购量合计×100%"),
 ("币种","USD；数据源ERP采购订单2025-10月结账口径"),
]: ws3.append([k,v])
autowidth(ws3, [20,95]); wrap_all(ws3, 3)
wb.save(os.path.join(ATT, "附件01_采购订单发货台账.xlsx"))

# ============ 附件02 交付指标规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "交付规则"
write_title(ws, "供应商交付指标计算规则 DL-2025-Q4（2025-11版）", 5)
ws.append([])
ws.append(["规则编号","规则内容","计算/判定条件","分级","权威参数"])
style_header(ws, ws.max_row, 5)
rules = [
 ("DL-01","考核对象：承诺发货日≤2025-10-31的PO；在途未到期PO（承诺>2025-10-31）单列不计入","窗口=下单2025-04-01~10-31","—","截止日2025-10-31"),
 ("DL-02","准时发货率（笔数）OTP-Cnt=按时PO数/考核PO数×100%","按时=实际发货日≤承诺发货日","—","分母=考核PO数"),
 ("DL-03","准时发货率（数量）OTP-Qty=按时PO实发量合计/考核PO实发量合计×100%","分母=实际发货量合计（非订购量）","—","分母=shipped合计"),
 ("DL-04","订单满足率Fill=考核PO实发量合计/考核PO订购量合计×100%","反映部分发货/缺货程度","—","分母=ordered合计"),
 ("DL-05","平均延迟=迟到PO延期天数算术平均；最大延迟=迟到PO最大延期天数","仅对迟到PO统计；提前发货不计负延迟","—","自然日"),
 ("DL-06","交付等级：A=OTP-Cnt≥95且Fill≥98；B=OTP-Cnt≥90且Fill≥95；C=OTP-Cnt≥80且Fill≥90；其余D","双条件同时满足","A/B/C/D","阈值固定"),
 ("DL-07","延期天数=实际发货日-承诺发货日（自然日）；≤0记为按时","跨月按日历日计算","—","—"),
 ("DL-08","报告输出：指标汇总+迟到PO清单+评级建议；每个百分比须标注分子与分母","—","—","—"),
]
for r in rules: ws.append(list(r))
autowidth(ws, [10, 60, 40, 10, 20]); wrap_all(ws, 3)
wb.save(os.path.join(ATT, "附件02_供应商交付指标规则.xlsx"))

# ============ 附件03 供应商与SKU主数据 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "供应商主数据"
write_title(ws, "供应商主数据（2025-11-01）", 10)
ws.append([])
ws.append(["供应商编码","供应商名称","类型","类目范围","国家","账期(天)","标准交期(天)","评级","状态","备注"])
style_header(ws, ws.max_row, 10)
for s in M['suppliers']:
    ws.append([s['code'], s['name'], s['type'], s['scope'], s['country'],
               45 if s['code'] in ('SUP-03','SUP-07') else 30, s['lead_days'], s['rating'], s['status'], s['note']])
autowidth(ws, [11,28,8,30,8,10,14,8,24,40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("SKU主数据")
write_title(ws2, "SKU主数据（直接采购）", 8)
ws2.append([])
ws2.append(["SKU编码","商品名称","一级类目","二级类目","生命周期","零售价USD","单位","周均销量"])
style_header(ws2, ws2.max_row, 8)
for sku in M['skus']:
    ws2.append([sku['code'], sku['name'], sku['cat1'], sku['cat2'], sku['life'], sku['price'], sku['unit'], sku['weekly']])
autowidth(ws2, [11,20,10,12,10,10,8,10]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, "附件03_供应商与SKU主数据.xlsx"))

# ============ 附件04 供应商合同履约条款 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "合同履约条款"
write_title(ws, "供应商合同履约条款摘要（2025-11-01生效口径）", 6)
ws.append([])
ws.append(["供应商编码","供应商名称","约定交期(天)","延期罚则","缺货赔付","账期(天)","特别条款"])
style_header(ws, ws.max_row, 7)
penalty = {
 'SUP-01':'迟到>7天按PO金额0.5%/天赔付','SUP-02':'迟到>7天按PO金额0.5%/天赔付',
 'SUP-03':'迟到>5天按PO金额0.8%/天赔付；连续2次OTP<85%启动整改',
 'SUP-04':'迟到>7天按PO金额0.5%/天赔付','SUP-05':'迟到>5天按PO金额1.0%/天赔付；OTP<80%触发退出评估',
 'SUP-06':'冻结期内不新增PO；存量迟到按0.8%/天赔付','SUP-07':'迟到>5天按PO金额0.8%/天赔付；大促订单须提前30天下达'}
short = {'SUP-01':'纸尿裤/湿巾主供','SUP-02':'喂养/健康类目主供','SUP-03':'家居类目主供（含备选切换中）',
         'SUP-04':'玩具类目主供','SUP-05':'配件/服饰类目主供','SUP-06':'洗护类目主供（冻结中）','SUP-07':'出行类目主供'}
for s in DIRECT:
    sup = SUP[s]
    ws.append([s, sup['name'], sup['lead_days'], penalty[s], '按缺货量×单价10%赔付',
               45 if s in ('SUP-03','SUP-07') else 30, short[s]])
autowidth(ws, [11,28,12,44,20,10,30]); wrap_all(ws, 3)
wb.save(os.path.join(ATT, "附件04_供应商合同履约条款.xlsx"))

# ============ Deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "指标汇总"
write_title(ws, "供应商交付指标汇总（2025Q3-Q4考核窗口，基准日2025-11-01）", 12)
ws.append([])
ws.append(["供应商编码","供应商名称","考核PO数","在途PO数","按时PO数","迟到PO数",
           "准时发货率-笔数(%)","准时发货率-数量(%)","订单满足率(%)","平均延迟(天)","最大延迟(天)","交付等级"])
style_header(ws, ws.max_row, 12)
for s in DIRECT:
    v = D[s]
    ws.append([s, SUP[s]['name'], v['pos'], v['future_pos'], v['on_time'], v['late'],
               v['otp_cnt'], v['otp_qty'], v['fill'], v['avg_late'], v['max_late'], v['grade'] + ' ' + GRADE_CN[v['grade']]])
autowidth(ws, [11,28,10,10,10,10,16,16,14,12,12,12]); wrap_all(ws, 3)

ws2 = wb.create_sheet("迟到PO清单")
write_title(ws2, "迟到PO明细（考核窗口内，按延期天数降序）", 12)
ws2.append([])
ws2.append(["PO号","供应商","SKU","品名","承诺发货日","实际发货日","延期天数","订购量","实发量","按时标记","单价USD","金额USD"])
style_header(ws2, ws2.max_row, 12)
late_pos = [p for p in POS if p['supplier'] in DIRECT and p['promised'] <= CUTOFF and not p['on_time']]
for p in sorted(late_pos, key=lambda x:(-x['late_days'], x['po_id'])):
    ws2.append([p['po_id'], p['supplier'], p['item'], p['item_name'], p['promised'], p['actual'],
                p['late_days'], p['ordered'], p['shipped'], '迟到', p['unit_price'], p['amount']])
ws2.append(["合计","—","—","—","—","—", f"{len(late_pos)}笔", "","","","",""])
autowidth(ws2, [13,10,12,18,12,12,10,9,9,8,9,10]); wrap_all(ws2, 3)

ws3 = wb.create_sheet("月度趋势")
write_title(ws3, "分供应商月度准时发货率-笔数（按实际发货月归集）", 11)
ws3.append([])
months = ['2025-05','2025-06','2025-07','2025-08','2025-09','2025-10','2025-11','2025-12']
ws3.append(["供应商"] + months + ["考核合计"])
style_header(ws3, ws3.max_row, 10)
for s in DIRECT:
    P = [p for p in POS if p['supplier']==s and p['promised'] <= CUTOFF]
    row = [f"{s} {SUP[s]['name']}"]
    for m in months:
        Pm = [p for p in P if p['actual'].startswith(m)]
        row.append(round(sum(1 for p in Pm if p['on_time'])/len(Pm)*100,1) if Pm else '')
    row.append(D[s]['otp_cnt'])
    ws3.append(row)
autowidth(ws3, [30]+[10]*8+[10]); wrap_all(ws3, 3)

ws4 = wb.create_sheet("评级与建议")
write_title(ws4, "交付等级评定与建议（DL-06）", 6)
ws4.append([]); ws4.append(["供应商","交付等级","判定依据","主要问题","整改/建议",""])
style_header(ws4, ws4.max_row, 6)
issues = {
 'SUP-01':('OTP-Cnt95.8%≥95且Fill99.2%≥98','1笔迟到4天','维持A级，跟踪即可'),
 'SUP-02':('OTP-Cnt97.6%且Fill99.5%','1笔迟到9天','维持A级，跟踪即可'),
 'SUP-03':('OTP-Cnt82.9%在80~90区间，Fill99.3%','7笔迟到，平均延迟12.3天/最大19天','C级：纳入交付整改，要求提交OTP提升计划'),
 'SUP-04':('OTP-Cnt91.7%≥90且Fill99.3%≥95','2笔迟到9天','B级：保持，关注延期赔付条款执行'),
 'SUP-05':('OTP-Cnt75.0%<80','6笔迟到，平均15.2天/最大24天','D级：触发合同退出评估条款，启动整改或替代寻源'),
 'SUP-06':('OTP-Cnt77.8%<80','4笔迟到，平均8.0天/最大12天','D级：供应商已冻结新单，存量PO履约纳入退出评估'),
 'SUP-07':('OTP-Cnt91.3%≥90且Fill99.7%≥95','2笔迟到，平均13.0天/最大15天','B级：大促订单须提前30天下达（合同条款），监控大件交期'),
}
for s in DIRECT:
    v = D[s]
    ws4.append([f"{s} {SUP[s]['name']}", v['grade']+' '+GRADE_CN[v['grade']], issues[s][0], issues[s][1], issues[s][2], ""])
autowidth(ws4, [30,12,44,40,50,4]); wrap_all(ws4, 3)
wb.save(os.path.join(DEL, "供应商交付指标季评报告.xlsx"))

# ============ derived.json ============
json.dump(dict(cutoff=CUTOFF, direct=D,
               total_late=len(late_pos),
               late_by_sup={s: D[s]['late'] for s in DIRECT}),
          open(os.path.join(TMP,"derived.json"),"w"), ensure_ascii=False, indent=1)
print("delivery grades:", {s: D[s]['grade'] for s in DIRECT})
print("total late POs:", len(late_pos))
for s in DIRECT:
    v=D[s]; print(s, v['pos'], v['otp_cnt'], v['otp_qty'], v['fill'], v['avg_late'], v['max_late'], v['grade'])
