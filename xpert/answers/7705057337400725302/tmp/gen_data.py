#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057337400725302 · 供应商绩效与退出工作流/计算供应商交付指标
场景：棉朵BloomBaby 供应链中心 2025Q3 供应商交付绩效季度评估（统计窗2025-07-01~09-30，
基准日2025-11-01双11备货启动前）。对7家在产供应商按SD-01~08计算交付指标并评级。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算，可由附件复算。
"""
import json, os, sys
from datetime import date, timedelta
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
sys.path.insert(0, '/Users/pray/project/xpert/tmp/wave20')
import openpyxl
from xlsx_common import write_title, style_header, autowidth, wrap_all
from wave24_common import SUPPLIERS, SUP, SUP_SKU_MAP, SKU2SUP, name, unit

BASE = '/Users/pray/project/xpert/answers/7705057337400725302'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = lambda s: date.fromisoformat(s)
GRACE_DAYS = 3          # SD-02 承诺到货窗口=承诺日+3天（含）
Q3_START, Q3_END = D('2025-07-01'), D('2025-09-30')

# ============ 附件02 数据源：Q3采购订单与到货记录 ============
# (po行号, PO号, 供应商, SKU, 订购数量, 承诺到货日, 实际到货日|None, 实收数量, 拒收数量, 状态, 备注)
# 状态: 已完结 / 在途未完结；备注含豁免引用时见附件04
PO_LINES = [
 # ---- SUP-01 宁波禾享纸品（6行，目标A） ----
 ('PO-07-101','SUP-01','NB-DB01', 8000,'2025-07-15','2025-07-14',8000,0,'已完结','常规补货'),
 ('PO-07-102','SUP-01','NB-DB02', 6000,'2025-07-28','2025-07-30',6000,0,'已完结','常规补货'),
 ('PO-08-103','SUP-01','NB-Pull', 5000,'2025-08-10','2025-08-09',5000,0,'已完结','常规补货'),
 ('PO-08-104','SUP-01','FW-80',  12000,'2025-08-25','2025-08-26',12000,0,'已完结','夏季备货'),
 ('PO-09-105','SUP-01','NB-DB01', 8000,'2025-09-05','2025-09-08',8000,0,'已完结','常规补货'),
 ('PO-09-106','SUP-01','NB-Pull', 1500,'2025-09-20','2025-09-27',1500,0,'已完结','临时加单'),
 # ---- SUP-02 深圳康喂实业（6行，目标B） ----
 ('PO-07-201','SUP-02','BF-150', 3000,'2025-07-18','2025-07-17',3000,0,'已完结','常规补货'),
 ('PO-08-202','SUP-02','BF-250', 1200,'2025-08-01','2025-08-06',1200,0,'已完结','常规补货'),
 ('PO-08-203','SUP-02','FM-02',   800,'2025-08-15','2025-08-14',780,20,'已完结','辅食机备货，20台外观瑕疵拒收'),
 ('PO-08-204','SUP-02','SC-250', 4000,'2025-08-28','2025-08-29',4000,0,'已完结','常规补货'),
 ('PO-09-205','SUP-02','PT-03',  2000,'2025-09-10','2025-09-13',1980,20,'已完结','水壶换季备货，20台电源线不良拒收'),
 ('PO-09-206','SUP-02','TP-02',  1200,'2025-09-15','2025-09-16',1200,0,'已完结','体温计冬季备货'),
 # ---- SUP-03 中山妙眠家居（6行，目标B） ----
 ('PO-07-301','SUP-03','CM-90',  1200,'2025-07-20','2025-07-22',1200,0,'已完结','床垫常规补货'),
 ('PO-08-302','SUP-03','BS-4P',   800,'2025-08-05','2025-08-20',800,0,'已完结','床品套装促销备货'),
 ('PO-08-303','SUP-03','MP-60',  3000,'2025-08-18','2025-08-19',3000,0,'已完结','隔尿垫常规补货'),
 ('PO-09-304','SUP-03','NP-01',  1500,'2025-09-01','2025-09-02',1500,0,'已完结','护栏常规补货'),
 ('PO-09-305','SUP-03','SW-01',  2000,'2025-09-15','2025-09-16',2000,0,'已完结','睡袋换季备货'),
 ('PO-09-306','SUP-03','BS-4P',  1500,'2025-09-22','2025-09-24',1450,50,'已完结','床品套装，50套缝线不良拒收'),
 # ---- SUP-04 义乌童趣玩具（6行，目标C） ----
 ('PO-07-401','SUP-04','TK-100', 6000,'2025-07-12','2025-07-11',6000,0,'已完结','积木常规补货'),
 ('PO-08-402','SUP-04','TK-Xmas',3000,'2025-08-08','2025-08-09',3000,0,'已完结','圣诞季备货'),
 ('PO-08-403','SUP-04','SW-60',  4000,'2025-08-22','2025-08-25',4000,0,'已完结','感统球常规补货'),
 ('PO-09-404','SUP-04','TK-100', 4000,'2025-09-05','2025-09-20',3800,0,'已完结','积木双11预备，缺货200盒未交'),
 ('PO-09-405','SUP-04','SW-60',  4000,'2025-09-18','2025-09-19',4000,0,'已完结','感统球常规补货'),
 ('PO-09-406','SUP-04','TK-Xmas',2000,'2025-09-25','2025-09-26',2000,0,'已完结','圣诞季补货'),
 # ---- SUP-05 青岛海柔母婴（5行，目标A·含1豁免行） ----
 ('PO-07-501','SUP-05','CM-Winter',2500,'2025-07-25','2025-07-26',2500,0,'已完结','冬装首批'),
 ('PO-08-502','SUP-05','BB-Rain', 1200,'2025-08-12','2025-08-13',1200,0,'已完结','雨罩换季备货'),
 ('PO-08-503','SUP-05','HT-01',   1800,'2025-08-30','2025-09-10',1800,0,'已完结','背带常规补货（豁免见附件04-E02）'),
 ('PO-09-504','SUP-05','CM-Winter',2500,'2025-09-12','2025-09-13',2500,0,'已完结','冬装常规补货'),
 ('PO-09-505','SUP-05','HT-01',   1800,'2025-09-26','2025-09-27',1800,0,'已完结','背带常规补货'),
 # ---- SUP-06 苏州云舒母婴（4行·冻结中存量PO，目标A） ----
 ('PO-07-601','SUP-06','BS-300', 5000,'2025-07-10','2025-07-11',5000,0,'已完结','洗护常规补货（冻结前下单）'),
 ('PO-07-602','SUP-06','CM-50',  8000,'2025-07-24','2025-07-23',8000,0,'已完结','护臀膏常规补货（冻结前下单）'),
 ('PO-08-603','SUP-06','BS-300', 5000,'2025-08-15','2025-08-14',5000,0,'已完结','洗护存量PO履约'),
 ('PO-09-604','SUP-06','CM-50',  8000,'2025-09-05','2025-09-08',8000,0,'已完结','护臀膏存量PO履约'),
 # ---- SUP-07 安吉婴行出行（6行·1豁免1在途，目标D） ----
 ('PO-07-701','SUP-07','BB-1000', 400,'2025-07-05','2025-07-28',400,0,'已完结','婴儿车海运拼柜（豁免见附件04-E01）'),
 ('PO-08-702','SUP-07','MB-300',  800,'2025-08-01','2025-08-02',800,0,'已完结','提篮常规补货'),
 ('PO-08-703','SUP-07','CS-200',  600,'2025-08-20','2025-08-21',600,0,'已完结','安全座椅常规补货'),
 ('PO-09-704','SUP-07','BB-1000', 400,'2025-09-08','2025-09-09',400,0,'已完结','婴儿车常规补货'),
 ('PO-09-705','SUP-07','BB-1100', 800,'2025-09-15','2025-10-01',700,100,'已完结','双人车双11预备，16天延误+100台拒收'),
 ('PO-09-706','SUP-07','CS-200',  600,'2025-09-25',None,None,None,'在途未完结','安全座椅海运在途，预计10月中旬到港'),
]

# ============ 附件04 数据源：到货异常与豁免登记 ============
# (豁免编号, PO行号, 供应商, SKU, 延误天数, 原因, 报备日期, 登记状态)
EXEMPTIONS = [
 ('E-2025-01','PO-07-701','SUP-07','BB-1000',23,'台风"摩羯"外围影响宁波-上海沿海港口锚地与海运船期，集装箱滞留','2025-07-10','已批准'),
 ('E-2025-02','PO-08-503','SUP-05','HT-01',11,'承运商干线运输车辆事故致青岛-杭州干线中断11天，供应商已提前报备','2025-08-28','已批准'),
 ('E-2025-03','PO-09-404','SUP-04','TK-100',15,'义乌持续强降雨厂房停工+原材料延误；供应商事后补报，超出报备时限','2025-09-25','不予批准'),
]

# ============ 指标计算（SD-01~08） ============
def analyze():
    """返回 {supplier: metrics}；口径见附件03规则"""
    ex_by_po = {e[1]: e for e in EXEMPTIONS}
    approved_ex = {e[0]: e for e in EXEMPTIONS if e[7] == '已批准'}
    out = {}
    for sup in SUPPLIERS:
        sid = sup[0]
        lines = [l for l in PO_LINES if l[1] == sid]
        closed = [l for l in lines if l[8] == '已完结']
        intransit = [l for l in lines if l[8] == '在途未完结']
        # 豁免行：已批准豁免 → 不计入OTD分子分母与平均偏差；不予批准 → 按正常逾期计
        exempt_ids = {e[1] for e in EXEMPTIONS if e[7] == '已批准'}
        ot_rows = [l for l in closed if l[0] not in exempt_ids]
        ex_rows = [l for l in closed if l[0] in exempt_ids]
        # OTD行口径
        ontime_rows = 0
        for l in ot_rows:
            promised = D(l[4]); actual = D(l[5])
            if actual <= promised + timedelta(days=GRACE_DAYS):
                ontime_rows += 1
        # OTD量口径：按期行的订购数量 / 有效行订购数量
        ot_qty = sum(l[3] for l in ot_rows if D(l[5]) <= D(l[4]) + timedelta(days=GRACE_DAYS))
        eff_qty = sum(l[3] for l in ot_rows)
        # 平均到货偏差（有效行，提前为负）
        devs = [(D(l[5]) - D(l[4])).days for l in ot_rows]
        avg_dev = sum(devs) / len(devs) if devs else 0.0
        # 满足率/拒收率：全部已完结行（含豁免行）
        ordered = sum(l[3] for l in closed)
        recv = sum(l[6] for l in closed)
        rej = sum(l[7] for l in closed)
        arrived = recv + rej
        fill = recv / ordered if ordered else 0.0
        rej_rate = rej / arrived if arrived else 0.0
        otd_row = ontime_rows / len(ot_rows) if ot_rows else 0.0
        otd_qty_rate = ot_qty / eff_qty if eff_qty else 0.0
        # 评级 SD-06
        if otd_qty_rate >= 0.95 and fill >= 0.98 and rej_rate <= 0.01:
            grade = 'A'
        elif otd_qty_rate >= 0.90 and fill >= 0.95 and rej_rate <= 0.02:
            grade = 'B'
        elif otd_qty_rate >= 0.80 and fill >= 0.90 and rej_rate <= 0.03:
            grade = 'C'
        else:
            grade = 'D'
        out[sid] = dict(
            po_lines=len(lines), closed=len(closed), intransit=len(intransit),
            eff_rows=len(ot_rows), exempt_rows=len(ex_rows),
            ontime_rows=ontime_rows, ot_qty=ot_qty, eff_qty=eff_qty,
            otd_row=otd_row, otd_qty=otd_qty_rate, avg_dev=avg_dev,
            ordered=ordered, recv=recv, rej=rej, arrived=arrived,
            fill=fill, rej_rate=rej_rate, grade=grade,
        )
    return out

RESULTS = analyze()
for sid, m in RESULTS.items():
    print(sid, 'grade', m['grade'],
          f"OTD量={m['otd_qty']*100:.1f}%", f"OTD行={m['otd_row']*100:.1f}%",
          f"满足={m['fill']*100:.1f}%", f"拒收={m['rej_rate']*100:.2f}%",
          f"偏差={m['avg_dev']:.2f}d", 'closed', m['closed'], 'exempt', m['exempt_rows'], 'intransit', m['intransit'])

# ============ 附件01 供应商档案与SKU供货范围 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商档案'
write_title(ws, '棉朵BloomBaby · 供应链中心 · 附件01 供应商档案与SKU供货范围（2025-11-01快照）', 10)
ws.append([]); ws.append(['供应商编码','供应商名称','类目范围','结算币种','账期(天)','年度评级','状态','联系人','供货SKU数','供货SKU清单'])
style_header(ws, ws.max_row, 10)
for s in SUPPLIERS:
    sid = s[0]
    skus = SUP_SKU_MAP[sid]
    ws.append([sid, s[1], s[2], s[3], s[4], s[5], s[6], s[7], len(skus), '、'.join(skus)])
autowidth(ws, [10, 26, 30, 8, 10, 10, 8, 10, 10, 60])
wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['数据基准','供应商状态与SKU供货范围为2025-11-01快照；年度评级为2024年度供应商综合评审结果'],
 ['状态口径','「正常」=可正常下单；「冻结」=暂停新下单、存量PO照常履约（SUP-06自2025-09-15起冻结）'],
 ['供货范围','供货SKU清单为该供应商当前唯一供货SKU；本次绩效评估覆盖全部在产SKU对应PO'],
]:
    ws2.append(r)
autowidth(ws2, [14, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件01_供应商档案与SKU供货范围.xlsx'))

# ============ 附件02 Q3采购订单与到货记录 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'Q3到货记录'
write_title(ws, '棉朵BloomBaby · 附件02 2025Q3采购订单与到货记录（统计窗2025-07-01~09-30下单）', 12)
ws.append([]); ws.append(['采购订单号','供应商编码','供应商名称','SKU编码','商品名称','订购数量','销售单位',
                          '承诺到货日','实际到货日','实收数量','拒收数量','履约状态','备注'])
style_header(ws, ws.max_row, 13)
for l in PO_LINES:
    ws.append([l[0], l[1], SUP[l[1]][1], l[2], name(l[2]), l[3], unit(l[2]), l[4], l[5] or '未到货',
               l[6] if l[6] is not None else '—', l[7] if l[7] is not None else '—', l[8], l[9]])
autowidth(ws, [12, 10, 26, 10, 18, 10, 8, 12, 12, 10, 10, 12, 44])
wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
write_title(ws2, '口径说明', 2)
ws2.append(['项目','说明'])
style_header(ws2, 2, 2)
for r in [
 ['统计范围','2025-07-01~09-30期间下单的全部采购订单行（含Q3下单、Q4到货的完结行）'],
 ['履约状态','「已完结」=全部货物到仓验收完毕（含部分拒收）；「在途未完结」=截至2025-10-31仍未到货'],
 ['数量口径','订购数量=PO行订购量（销售单位）；实收数量=验收合格入库量；拒收数量=验收不合格退回量'],
 ['到货日期','实际到货日=仓库签收验收完成日；未到货行记"未到货"'],
 ['豁免标记','备注含"豁免见附件04"的行，其豁免审批结果以附件04登记状态为准'],
 ['数据截止','台账导出时间2025-10-31 18:00，之后到货变动不在本表'],
]:
    ws2.append(r)
autowidth(ws2, [14, 100]); wrap_all(ws2, 3)
wb.save(os.path.join(ATT, '附件02_Q3采购订单与到货记录.xlsx'))

# ============ 附件03 绩效考核办法与指标口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '考核办法SD规则'
write_title(ws, '棉朵BloomBaby · 供应链中心 · 附件03 供应商绩效考核办法与指标口径（2025Q3版）', 4)
ws.append([]); ws.append(['规则编号','规则名称','规则内容','权威参数/口径'])
style_header(ws, ws.max_row, 4)
rules = [
 ['SD-01','统计范围','纳入2025-07-01~09-30期间下单且截至2025-10-31已完结的采购订单行；「在途未完结」行不计入任何指标分子分母','窗口=Q3自然月；完结判定以附件02履约状态列为准'],
 ['SD-02','按期到货判定','实际到货日 ≤ 承诺到货日+3个自然日（含当日）视为按期；提前到货同样计按期；承诺到货窗口以合同约定为准','宽限期=3天；按期=是/否二值判定'],
 ['SD-03','交付指标定义','①按期交付率（行口径）=按期到货有效行数÷有效行数；②按期交付率（量口径）=按期行订购数量合计÷有效行订购数量合计；③平均到货偏差=Σ(实际到货日−承诺到货日)÷有效行数（提前为负、逾期为正）；④订单满足率=Σ实收数量÷Σ订购数量；⑤质量拒收率=Σ拒收数量÷Σ(实收+拒收)到货数量','分母口径见SD-05豁免规则；百分比保留1位小数'],
 ['SD-04','指标适用说明','行口径反映订单执行稳定性，量口径反映实物交付规模；评级判定以量口径为主、满足率与拒收率为辅；平均偏差仅作趋势参考不参与评级','评级主指标=按期交付率（量口径）'],
 ['SD-05','豁免规则','附件04中「已批准」的不可抗力/非供应商责任延误行：不计入按期交付率（行/量）分子分母、不计入平均到货偏差；仍计入订单满足率与质量拒收率。「不予批准」或未报备行按正常逾期计入','豁免生效条件=报备时限内提出且审批通过；报备时限=延误发生后5个工作日内'],
 ['SD-06','评级规则','A：量口径OTD≥95% 且 订单满足率≥98% 且 拒收率≤1%；B：OTD≥90% 且 满足率≥95% 且 拒收率≤2%；C：OTD≥80% 且 满足率≥90% 且 拒收率≤3%；D：未达C档（OTD<80% 或 满足率<90% 或 拒收率>3%）','阈值为含边界值；按序判定，先满足高档即止'],
 ['SD-07','特殊状态处理','冻结供应商（状态=冻结）仍按存量PO计算全部指标并评级，但评级标注"冻结-仅供参考"，不作为续约/新增采购依据；在途未完结行在备注列示不参与评级','SUP-06自2025-09-15冻结；评级仅反映Q3存量履约'],
 ['SD-08','输出要求','评分卡须含：供应商、有效行数、豁免行数、在途行数、按期行数、OTD行率、OTD量率、平均偏差、满足率、拒收率、评级、状态备注、整改建议；所有比率标注分子/分母','整改建议须引用SD编号或附件04豁免编号'],
]
for r in rules: ws.append(r)
autowidth(ws, [10, 20, 90, 50])
wrap_all(ws, 4)
ws2 = wb.create_sheet('评级矩阵速查')
write_title(ws2, 'SD-06评级矩阵速查', 5)
ws2.append([]); ws2.append(['评级','按期交付率(量)','订单满足率','质量拒收率','处置含义'])
style_header(ws2, ws2.max_row, 5)
for r in [
 ['A','≥95%','≥98%','≤1%','优选供应商，纳入年度框架协议候选'],
 ['B','≥90%','≥95%','≤2%','合格供应商，持续监控'],
 ['C','≥80%','≥90%','≤3%','限期整改，进入重点观察名单'],
 ['D','<80%或满足率<90%或拒收率>3%','—','—','启动退出评估/替代供应商导入'],
]:
    ws2.append(r)
autowidth(ws2, [8, 30, 14, 14, 40]); wrap_all(ws2, 4)
wb.save(os.path.join(ATT, '附件03_供应商绩效考核办法与指标口径.xlsx'))

# ============ 附件04 到货异常与豁免登记 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '豁免登记'
write_title(ws, '棉朵BloomBaby · 附件04 2025Q3到货异常与豁免登记表（供应链中心）', 9)
ws.append([]); ws.append(['豁免编号','PO行号','供应商编码','SKU编码','实际延误天数','异常原因','供应商报备日期','审批状态','审批意见'])
style_header(ws, ws.max_row, 9)
OPINION = {
 'E-2025-01': '不可抗力成立，报备及时，予以豁免；计入供应商履约信用观察但不计入OTD',
 'E-2025-02': '承运商责任已核实，供应商报备在5个工作日内，予以豁免',
 'E-2025-03': '供应商事后补报超出5个工作日报备时限，不符合SD-05豁免条件，不予豁免',
}
for e in EXEMPTIONS:
    ws.append([e[0], e[1], e[2], e[3], e[4], e[5], e[6], e[7], OPINION[e[0]]])
autowidth(ws, [12, 10, 10, 10, 12, 52, 14, 10, 52])
wrap_all(ws, 4)
ws2 = wb.create_sheet('报备时限规则')
write_title(ws2, '豁免报备时限规则（SD-05引用）', 3)
ws2.append([]); ws2.append(['情形','时限要求','判定'])
style_header(ws2, ws2.max_row, 3)
for r in [
 ['供应商责任延误','须在预计延误确认后5个工作日内书面报备','逾期补报不予豁免'],
 ['不可抗力延误','须在延误发生后5个工作日内报备并附证明','证明充分且及时→豁免'],
 ['客户原因延误','我方验厂/图纸确认延误由客户方出具说明','不计入供应商OTD'],
 ['已批准豁免行','不计入按期交付率分子分母与平均偏差','仍计入满足率/拒收率'],
]:
    ws2.append(r)
autowidth(ws2, [20, 44, 44]); wrap_all(ws2, 4)
wb.save(os.path.join(ATT, '附件04_到货异常与豁免登记表.xlsx'))

# ============ deliverable: 2025Q3供应商交付绩效评分卡 ============
GRADE_ACTION = {
 'A': '维持现有供货关系；纳入双11优先分配与年度框架协议候选',
 'B': '合格供应商；持续按月监控，Q4复查OTD量口径是否稳定≥90%',
 'C': '限期整改：要求30日内提交交付改进计划（产能/物流/排产），整改期暂停新增品类倾斜',
 'D': '启动退出评估：供应链中心牵头导入替代供应商，存量PO履约完结前不再下新单',
}
wb = openpyxl.Workbook()
# Sheet1 评分卡总表
ws = wb.active; ws.title = '绩效评分卡总表'
write_title(ws, '棉朵BloomBaby · 2025Q3供应商交付绩效评分卡（统计窗2025-07-01~09-30，基准日2025-11-01）', 15)
ws.append([]); ws.append(['供应商编码','供应商名称','PO行数','完结行数','在途行数','豁免行数','有效行数',
                          '按期行数','OTD行率','OTD量率','平均偏差(天)','订单满足率','质量拒收率','评级','状态/整改建议'])
style_header(ws, ws.max_row, 15)
for s in SUPPLIERS:
    sid = s[0]; m = RESULTS[sid]
    note = s[6]
    if sid == 'SUP-06':
        note = '冻结（2025-09-15起）·评级A仅供参考，不作续约依据；建议走退出流程'
    elif m['grade'] == 'D':
        note = 'D级·启动退出评估，导入替代供应商'
    elif m['grade'] == 'C':
        note = 'C级·限期整改，30日内提交交付改进计划'
    else:
        note = '正常·按月监控'
    ws.append([sid, s[1], m['po_lines'], m['closed'], m['intransit'], m['exempt_rows'], m['eff_rows'],
               m['ontime_rows'], f"{m['ontime_rows']}/{m['eff_rows']}={m['otd_row']*100:.1f}%",
               f"{m['ot_qty']}/{m['eff_qty']}={m['otd_qty']*100:.1f}%",
               f"{m['avg_dev']:.2f}", f"{m['recv']}/{m['ordered']}={m['fill']*100:.1f}%",
               f"{m['rej']}/{m['arrived']}={m['rej_rate']*100:.2f}%", m['grade'], note])
autowidth(ws, [10, 24, 8, 8, 8, 8, 8, 8, 12, 16, 12, 16, 14, 8, 46])
wrap_all(ws, 4)
# Sheet2 PO明细判定
ws2 = wb.create_sheet('PO明细判定')
write_title(ws2, '2025Q3采购订单行按期判定明细（有效行=已完结且未获批准豁免）', 11)
ws2.append([]); ws2.append(['PO行号','供应商编码','SKU编码','订购数量','承诺到货日','实际到货日','偏差(天)',
                           '按期判定','计入口径','实收','拒收','备注'])
style_header(ws2, ws2.max_row, 12)
exempt_ids = {e[1] for e in EXEMPTIONS if e[7] == '已批准'}
for l in PO_LINES:
    sid, sku, qty = l[1], l[2], l[3]
    if l[8] == '在途未完结':
        ws2.append([l[0], sid, sku, qty, l[4], '未到货', '—', '不适用', '不计入', '—', '—', l[9]])
        continue
    promised, actual = D(l[4]), D(l[5])
    dev = (actual - promised).days
    if l[0] in exempt_ids:
        verdict, scope = '豁免', '不计入OTD/偏差；计入满足率/拒收率'
    else:
        verdict = '按期' if actual <= promised + timedelta(days=GRACE_DAYS) else '逾期'
        scope = '计入全部指标'
    ws2.append([l[0], sid, sku, qty, l[4], l[5], dev, verdict, scope, l[6], l[7], l[9]])
autowidth(ws2, [10, 10, 10, 10, 12, 12, 9, 9, 26, 8, 8, 40])
wrap_all(ws2, 4)
# Sheet3 评级与整改建议
ws3 = wb.create_sheet('评级与整改建议')
write_title(ws3, '评级判定依据与整改/退出建议（引用SD-01~08）', 6)
ws3.append([]); ws3.append(['供应商编码','评级','判定依据（关键指标）','主要问题','整改/退出建议','规则引用'])
style_header(ws3, ws3.max_row, 6)
ISSUE = {
 'SUP-01': ('仅1行逾期（NB-Pull +7天），其余5行按期；量口径OTD 96.3%',
            '临时加单履约弹性一般，需关注',
            '维持A级；纳入双11优先分配与年度框架协议候选',
            'SD-06 A档；SD-02宽限期3天'),
 'SUP-02': ('2行逾期（BF-250 +5天）+2笔小额拒收（合计40件）；量口径OTD 90.2%',
            '小额拒收与排产弹性待改善',
            'B级合格；要求改善小额拒收率并提交排产优化说明',
            'SD-06 B档；SD-05无豁免行'),
 'SUP-03': ('BS-4P床品套装1行逾期+15天；量口径OTD 92.0%',
            '床品类目海运/陆运衔接时效待优化',
            'B级合格；优化拼柜排期，Q4复查OTD量口径',
            'SD-06 B档'),
 'SUP-04': ('TK-100积木1行逾期+15天且缺货200盒；豁免补报被驳回（E-2025-03）；量口径OTD 82.6%',
            '积木产线排产与原材料保障不足',
            'C级限期整改：30日内提交产能与原材料保障计划；缺货200盒启动违约评估',
            'SD-06 C档；SD-05豁免驳回'),
 'SUP-05': ('HT-01背带1行逾期+11天已获豁免（承运商事故E-2025-02）；其余全部按期；量口径OTD 100%',
            '交付层面无异常；年度评级C系商务/质量维度，与本次交付评分口径不同',
            '维持A级交付评价；年度评级差异在供应商年度评审中另行说明',
            'SD-06 A档；附件04-E02'),
 'SUP-06': ('Q3仅4行存量PO全部按期到货；量口径OTD 100%',
            '2025-09-15起因质量整改冻结新单，无Q3新增PO可评',
            '评级A仅反映存量履约；不作续约依据，走退出评估与替代供应商导入',
            'SD-07冻结处理；SD-06'),
 'SUP-07': ('BB-1100双人车逾期+16天且拒收100台；豁免1行（台风E-01）、在途1行；量口径OTD 69.2%',
            '海运拼柜模式时效不可控，拒收率3.33%超标',
            'D级启动退出评估：导入备选大件供应商；存量PO履约完结前不再下新单',
            'SD-06 D档；SD-05豁免边界'),
}
for s in SUPPLIERS:
    sid = s[0]; m = RESULTS[sid]
    ws3.append([sid, m['grade'], ISSUE[sid][0], ISSUE[sid][1], ISSUE[sid][2], ISSUE[sid][3]])
autowidth(ws3, [10, 8, 44, 40, 44, 30]); wrap_all(ws3, 4)
# Sheet4 规则与口径说明
ws4 = wb.create_sheet('规则与口径说明')
write_title(ws4, '核查规则与口径说明', 2)
ws4.append([]); ws4.append(['项目','说明'])
style_header(ws4, ws4.max_row, 2)
for r in [
 ['统计窗口','2025-07-01~09-30下单；完结判定截至2025-10-31（附件02台账导出时点）'],
 ['按期口径','实际到货日≤承诺到货日+3天（含）为按期；提前到货计按期（SD-02）'],
 ['豁免口径','仅「已批准」豁免行剔除OTD分子分母与平均偏差；仍计入满足率/拒收率（SD-05）'],
 ['在途口径','在途未完结行（SUP-07的PO-09-706）不参与任何指标（SD-01）'],
 ['评级口径','SD-06四档；冻结供应商评级标注"仅供参考"（SD-07）'],
 ['数据局限','①PO行为订单粒度，同一PO多SKU拆行；②满足率以验收实收为准，途中损耗未单独披露；③豁免判定以附件04审批状态为准'],
]:
    ws4.append(r)
autowidth(ws4, [14, 100]); wrap_all(ws4, 3)
wb.save(os.path.join(DEL, '2025Q3供应商交付绩效评分卡.xlsx'))

# ============ derived.json ============
derived = dict(
    po_lines=[dict(po=l[0], sup=l[1], sku=l[2], qty=l[3], promised=l[4],
                   actual=l[5], recv=l[6], rej=l[7], status=l[8], note=l[9]) for l in PO_LINES],
    exemptions=[dict(no=e[0], po=e[1], sup=e[2], sku=e[3], dev=e[4], reason=e[5],
                     report=e[6], status=e[7]) for e in EXEMPTIONS],
    grace_days=GRACE_DAYS,
    results=[{k: (round(v, 4) if isinstance(v, float) else v) for k, v in RESULTS[s[0]].items()} | {'sup': s[0], 'name': s[1]}
             for s in SUPPLIERS],
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
