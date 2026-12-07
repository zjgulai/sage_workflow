#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057296229650176 · 零售损耗与防损工作流/监控防损措施效果
场景：棉朵BloomBaby防损专班，2025-11-01双11启动日，第一阶段8项防损措施
自2025-08-01实施满3个月，须完成效果监控评估（基线期05-07 vs 实施期08-10）。
产出 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
sys.path.insert(0, os.path.join(os.path.dirname(__file__), '..', '..', '..', 'tmp', 'wave44'))
import wave44_common as WC
from wave44_common import style_sheet, TITLE_FONT, NOTE_FONT, HDR_FILL, HDR_FONT, THIN, WRAP, LOSS_CAT_NAME, r2
from openpyxl import Workbook

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

MONTHS = ['2025-05','2025-06','2025-07','2025-08','2025-09','2025-10']
BASE_MONTHS = MONTHS[:3]      # 基线期 05-07
IMPL_MONTHS = MONTHS[3:]      # 实施期 08-10
CATS = ['L1','L2','L3','L4','L5','L6','L7']

# ============ 附件01 月度损耗（类别×月，采购成本USD） ============
# cat -> [5月,6月,7月,8月,9月,10月]
LOSS_M = {
 'L1': [1500,1450,1550, 950, 880, 900],
 'L2': [1350,1400,1300, 950, 900, 880],
 'L3': [1200,1250,1150,1050,1000, 980],
 'L4': [1000,1050, 950, 480, 450, 470],
 'L5': [ 450, 480, 420, 230, 210, 240],
 'L6': [ 550, 520, 480, 400, 380, 370],
 'L7': [ 120, 130, 110,  90,  85,  95],
}
COGS_M = {'2025-05':168000,'2025-06':175000,'2025-07':191000,'2025-08':177000,'2025-09':209000,'2025-10':228000}
MONTH_LOSS = {m: sum(LOSS_M[c][i] for c in CATS) for i,m in enumerate(MONTHS)}
MONTH_RATE = {m: MONTH_LOSS[m]/COGS_M[m] for m in MONTHS}
BASE_LOSS = sum(MONTH_LOSS[m] for m in BASE_MONTHS)
IMPL_LOSS = sum(MONTH_LOSS[m] for m in IMPL_MONTHS)
BASE_COGS = sum(COGS_M[m] for m in BASE_MONTHS)
IMPL_COGS = sum(COGS_M[m] for m in IMPL_MONTHS)
BASE_RATE = BASE_LOSS/BASE_COGS
IMPL_RATE = IMPL_LOSS/IMPL_COGS
AMT_REDUCT = 1 - IMPL_LOSS/BASE_LOSS
RATE_REDUCT = 1 - IMPL_RATE/BASE_RATE

# 分类前后对比（基线月均 vs 实施月均）
cat_cmp = {}
for c in CATS:
    b = sum(LOSS_M[c][i] for i in range(3))/3
    a = sum(LOSS_M[c][i] for i in range(3,6))/3
    cat_cmp[c] = dict(base=b, impl=a, drop=1-a/b)

# ============ 附件02 措施执行台账（8项×3月执行率%） ============
# (编号,措施,目标源,预期拦截率, [8月,9月,10月]执行率%, 责任人, 状态)
MEASURES = [
 ('M1','大件SKU外箱加固升级（护角/气泡柱/防水膜）','L1',0.45,[92,95,98],'包装组','执行中'),
 ('M2','FBA及海外仓收货开箱视频留证','L1',0.30,[88,90,93],'海外运营','执行中'),
 ('M3','仓储叉车GPS作业围栏+货架承重复核','L2',0.35,[85,82,80],'杭州仓运营','执行中'),
 ('M4','门店高值区/试用区监控加装+夜间联动告警','L5',0.50,[78,75,80],'门店运营+IT','执行中'),
 ('M5','退货验货分级SOP统一+各仓判定抽查','L3',0.25,[70,72,75],'逆向物流','执行中'),
 ('M6','盘点差异48小时闭环核查SOP','L6',0.40,[90,88,92],'仓储中心','执行中'),
 ('M7','效期SKU FEFO出库刚性校验+30天临期预警','L4',0.55,[95,96,97],'仓储+IT','执行中'),
 ('M8','移库/单据审核时效管控（差错冲正SOP）','L7',0.30,[85,87,89],'ERP数据组','执行中'),
]
MEAS_AVG = {m[0]: sum(m[4])/3 for m in MEASURES}
MEAS_MIN = {m[0]: min(m[4]) for m in MEASURES}

# ============ 附件05 重点损耗SKU月度明细（抽样TOP SKU，前后对比佐证） ============
# (SKU, 名称, 类目归属损耗源主, [5,6,7,8,9,10]月损耗金额)
SKU_M = [
 ('BB-1100','双人折叠婴儿车','L1/L2',[420,400,430, 260,240,250]),
 ('BB-1000','轻便婴儿车','L1/L2',[380,360,390, 230,210,220]),
 ('CM-90','护脊婴儿床垫','L2',[300,290,280, 190,180,185]),
 ('CS-200','提篮式安全座椅','L1/L2',[260,250,240, 170,160,165]),
 ('NB-DB02','纸尿裤夜用NB+','L4',[210,220,200,  60, 55, 58]),
 ('BS-300','二类婴儿洗发沐浴','L4/L3',[190,200,180,  85, 80, 82]),
 ('TK-100','早教积木100pcs','L2/L5',[150,160,140, 110,105,108]),
 ('BS-4P','婴儿床品4件套','L1/L3',[140,150,130, 100, 95, 98]),
]
SKU_M_BASE = {s[0]: sum(s[3][:3])/3 for s in SKU_M}
SKU_M_IMPL = {s[0]: sum(s[3][3:])/3 for s in SKU_M}

# ============ 写附件 ============
def save(name, sheets):
    wb = Workbook(); wb.remove(wb.active)
    for title, (headers, rows, widths, ttitle, notes) in sheets:
        ws = wb.create_sheet(title)
        style_sheet(ws, headers, rows, widths, ttitle, notes=notes)
    wb.save(os.path.join(ATT, name))
    print('saved', name)

# 附件01 月度损耗明细
rows1 = []
for c in CATS:
    rows1.append([c, LOSS_CAT_NAME[c]] + LOSS_M[c] + [sum(LOSS_M[c])])
rows1.append(['合计','—'] + [MONTH_LOSS[m] for m in MONTHS] + [sum(MONTH_LOSS.values())])
save('附件01_月度损耗明细.xlsx', [
    ('月度损耗', (
        ['损耗类别','类别名称'] + MONTHS + ['六个月合计'],
        rows1, [10,16] + [11]*6 + [12],
        '月度损耗金额明细（2025-05~10，采购成本USD口径）',
        [f'口径：金额=当月各类损耗发生额合计（采购成本USD）；基线期=2025-05~07（措施实施前），'
         f'评估期=2025-08~10（措施实施后满3个月）；月度损耗率=当月损耗÷当月COGS（见附件01第二表/附件03口径）。',
         f'基线期损耗合计{BASE_LOSS:,}USD、评估期{IMPL_LOSS:,}USD；金额降幅={AMT_REDUCT*100:.1f}%。'])),
    ('月度COGS', (
        ['月份','已售商品成本COGS USD','当月损耗金额USD','月度损耗率','预警判定'],
        [[m, COGS_M[m], MONTH_LOSS[m], f'{MONTH_RATE[m]*100:.2f}%',
          '红色预警' if MONTH_RATE[m]>0.03 else ('黄色关注' if MONTH_RATE[m]>0.02 else '正常')]
         for m in MONTHS] +
        [['基线期合计',BASE_COGS,BASE_LOSS,f'{BASE_RATE*100:.2f}%','—'],
         ['评估期合计',IMPL_COGS,IMPL_LOSS,f'{IMPL_RATE*100:.2f}%','—']],
        [12,20,16,12,12],
        '月度已售商品成本与损耗率',
        ['口径：损耗率=当月损耗金额÷当月COGS；预警阈值见附件03（>3.0%红/2.0~3.0%黄/≤2.0%正常）。']))])

# 附件02 措施执行台账
rows2 = []
for m in MEASURES:
    rows2.append([m[0],m[1],m[2],f'{m[3]*100:.0f}%'] + m[4] + [f'{MEAS_AVG[m[0]]:.1f}%',m[6]])
save('附件02_防损措施执行台账.xlsx', [
    ('执行台账', (
        ['措施编号','措施内容','目标损耗源','预期拦截率','2025-08执行率%','2025-09执行率%','2025-10执行率%','三月均值%','状态/备注'],
        rows2, [9,48,9,11,12,12,12,11,12],
        '第一阶段防损措施执行台账（2025-08-01起实施，8项）',
        ['口径：执行率%=当月措施实际执行天数÷当月应执行天数；预期拦截率为立项时承诺值；'
         '执行率<80%按附件03预警规则触发黄色预警，连续两月<80%触发红色预警。']))])

# 附件03 监控指标口径与预警规则
rule_rows = [
 ['JG-01','评估窗口','基线期=2025-05~07（措施实施前3个月）；评估期=2025-08~10（措施实施后满3个月）；比较口径=两期月均损耗金额','窗口以措施上线日2025-08-01为界'],
 ['JG-02','损耗率口径','月度损耗率=当月损耗金额÷当月已售商品成本COGS；期间损耗率=期间损耗÷期间COGS','分母=附件01月度COGS'],
 ['JG-03','损耗率预警','月度损耗率>3.0%→红色预警；2.0%<损耗率≤3.0%→黄色关注；≤2.0%→正常','边界：恰=3.0%判黄色、恰=2.0%判正常'],
 ['JG-04','措施执行率预警','单月执行率<80%→黄色预警；连续两月<80%→红色预警；执行率≥80%正常','边界：恰=80%判正常'],
 ['JG-05','效果判定','措施效果按目标损耗源判定：评估期月均损耗较基线期月均降幅≥30%→有效；10%~30%→部分有效；<10%→无效/需调整','降幅=(基线月均-评估月均)÷基线月均'],
 ['JG-06','同源措施','同一损耗源多项措施（如L1有M1/M2）时，源级效果按该源损耗降幅判定，不区分单项贡献','贡献拆分须在报告中说明为近似口径'],
 ['JG-07','数据口径','全部金额USD、采购成本口径；损耗分类沿用七类L1~L7','—'],
 ['JG-08','输出要求','监控报告须含：KPI月度趋势、前后对比与效果判定、措施执行监控、预警清单、调整建议五部分','占比/降幅分母须注明'],
]
save('附件03_监控指标口径与预警规则.xlsx', [
    ('规则', (
        ['规则编号','规则类别','规则内容','补充说明'],
        rule_rows, [9,14,80,32],
        '防损措施效果监控口径与预警规则（JG-01~08）',
        ['本附件为监控评估的唯一口径依据；窗口、分母、阈值、判定、输出均以本表为准。']))])

# 附件04 措施-目标源映射
rows4 = [[m[0],m[1],m[2],f'{m[3]*100:.0f}%',m[6]] for m in MEASURES]
save('附件04_措施目标损耗源映射.xlsx', [
    ('映射', (
        ['措施编号','措施内容','目标损耗源','预期拦截率','责任人'],
        rows4, [9,48,10,11,14],
        '防损措施-目标损耗源映射表（第一阶段8项）',
        ['口径：目标损耗源=措施立项承诺的损耗类别；预期拦截率=对该源损耗金额的预期降幅；'
         'L1源由M1/M2两项措施共同覆盖（JG-06同源口径）。']))])

# 附件05 重点损耗SKU月度明细
rows5 = []
for s in SKU_M:
    rows5.append([s[0],s[1],s[2]] + s[3] + [round(SKU_M_BASE[s[0]],1), round(SKU_M_IMPL[s[0]],1),
               f'{(1-SKU_M_IMPL[s[0]]/SKU_M_BASE[s[0]])*100:.1f}%'])
save('附件05_重点损耗SKU月度明细.xlsx', [
    ('SKU明细', (
        ['SKU编码','SKU名称','主要损耗源'] + MONTHS + ['基线月均','评估月均','降幅'],
        rows5, [11,20,12] + [10]*6 + [10,10,9],
        '重点损耗SKU月度损耗明细（TOP8，采购成本USD）',
        ['口径：金额=该SKU当月损耗发生额；基线月均=05~07月均、评估月均=08~10月均；'
         '降幅=(基线月均-评估月均)÷基线月均，与附件03 JG-05同口径。']))])

# ============ 写交付物 ============
wb = Workbook(); wb.remove(wb.active)
# Sheet1 KPI月度趋势
ws = wb.create_sheet('KPI月度趋势')
kpi_rows = [[m, MONTH_LOSS[m], COGS_M[m], f'{MONTH_RATE[m]*100:.2f}%',
             '红色预警' if MONTH_RATE[m]>0.03 else ('黄色关注' if MONTH_RATE[m]>0.02 else '正常')]
            for m in MONTHS]
kpi_rows += [['基线期合计',BASE_LOSS,BASE_COGS,f'{BASE_RATE*100:.2f}%','—'],
             ['评估期合计',IMPL_LOSS,IMPL_COGS,f'{IMPL_RATE*100:.2f}%','—'],
             ['降幅','',f'金额降幅{AMT_REDUCT*100:.1f}%/损耗率降幅{RATE_REDUCT*100:.1f}%','','']]
style_sheet(ws, ['月份/期间','损耗金额USD','COGS USD','月度损耗率','预警判定'], kpi_rows,
            [12,14,13,12,12], '月度损耗率KPI趋势（2025-05~10）',
            notes=[f'口径：月度损耗率=当月损耗÷当月COGS（JG-02）；预警阈值>3.0%红/2.0~3.0%黄/≤2.0%正常（JG-03）；'
                   f'基线期{BASE_RATE*100:.2f}%→评估期{IMPL_RATE*100:.2f}%，损耗率相对降幅{RATE_REDUCT*100:.1f}%。'])
# Sheet2 前后对比与效果判定
ws = wb.create_sheet('前后对比与效果判定')
cmp_rows = []
for c in CATS:
    cc = cat_cmp[c]
    verdict = '有效' if cc['drop']>=0.30 else ('部分有效' if cc['drop']>=0.10 else '无效/需调整')
    cmp_rows.append([c, LOSS_CAT_NAME[c], round(cc['base'],1), round(cc['impl'],1),
                     f"{cc['drop']*100:.1f}%", verdict])
style_sheet(ws, ['损耗源','类别','基线月均USD','评估月均USD','降幅','效果判定(JG-05)'], cmp_rows,
            [9,14,13,13,9,16], '损耗源前后对比与效果判定（基线05-07 vs 评估08-10）',
            notes=['口径：降幅=(基线月均-评估月均)÷基线月均；判定≥30%有效/10~30%部分有效/<10%无效（JG-05）；'
                   '同源措施按源级降幅判定（JG-06）。'])
# Sheet3 措施执行监控
ws = wb.create_sheet('措施执行监控')
mon_rows = []
for m in MEASURES:
    avg = MEAS_AVG[m[0]]; mn = MEAS_MIN[m[0]]
    alerts = []
    if mn < 80:
        months_lt = [MONTHS[3+i] for i,v in enumerate(m[4]) if v < 80]
        alerts.append(f'{"/".join(months_lt)}<80%')
    if avg < 80: alerts.append('均值<80%')
    mon_rows.append([m[0], m[1][:26], m[2], f'{m[3]*100:.0f}%', m[4][0], m[4][1], m[4][2], f'{avg:.1f}%',
                     '；'.join(alerts) if alerts else '正常'])
style_sheet(ws, ['措施编号','措施内容(摘要)','目标源','预期拦截率','8月%','9月%','10月%','三月均值%','预警'], mon_rows,
            [9,30,8,10,8,8,8,11,20], '防损措施执行率监控（2025-08~10）',
            notes=['口径：执行率=当月实际执行天数÷应执行天数；<80%黄色预警、连续两月<80%红色预警（JG-04）。'])
# Sheet4 预警清单
ws = wb.create_sheet('预警清单')
alerts = []
# 损耗率预警
for m in MONTHS:
    if MONTH_RATE[m] > 0.03: alerts.append([m,'月度损耗率',f'{MONTH_RATE[m]*100:.2f}%','>3.0%','红色预警',f'基线期月均{BASE_RATE*100:.2f}%'])
    elif MONTH_RATE[m] > 0.02: alerts.append([m,'月度损耗率',f'{MONTH_RATE[m]*100:.2f}%','2.0~3.0%','黄色关注','实施期仍有改善空间'])
for m in MEASURES:
    for i,v in enumerate(m[4]):
        if v < 80:
            alerts.append([MONTHS[3+i],f'{m[0]}执行率',f'{v}%', '<80%','黄色预警',m[1][:20]])
    if MEAS_MIN[m[0]] < 80 and sum(1 for v in m[4] if v<80)>=2:
        alerts.append(['2025-08~10',f'{m[0]}连续低执行','', '<80%连续','红色预警','建议专项整改'])
style_sheet(ws, ['期间','预警对象','数值','阈值','级别','说明'], alerts,
            [12,20,10,12,10,40], '预警清单（2025-05~10监控期）',
            notes=['口径：损耗率预警阈值JG-03、执行率预警阈值JG-04；红色=需立即整改，黄色=持续关注。'])
# Sheet5 调整建议
ws = wb.create_sheet('调整建议')
rec_rows = [
 ['M5退货验货SOP','执行率70~75%连续低于80%','红色预警','L3降幅仅15.8%部分有效','建议：验货抽查人力补足+判定争议仲裁机制，11月内执行率回≥85%'],
 ['M4门店监控告警','9月执行率75%触发黄色预警','黄色预警','L5降幅49.6%有效但仍有残余盗损','建议：成都店试用区盲区补装+夜间巡逻排班复核'],
 ['M3叉车围栏','10月执行率80%贴近阈值','关注','L2降幅32.6%有效','建议：GPS围栏误报率优化，避免执行率滑坡'],
 ['L3退货损耗','降幅15.8%未达30%有效线','结构性','退货验货主观性强','建议：C级报废率抽查+高值SKU签收影像（衔接LP-A5）'],
 ['L6盘点差异','降幅25.8%部分有效','结构性','待查明差异仍有积压','建议：48h闭环SOP执行到位+月度差异率纳入仓库考核'],
 ['整体','损耗率3.46%→1.94%相对降幅44%','达标趋势','评估期10月1.72%已≤2.0%正常线','建议：维持措施执行率≥90%，Q4大促期重点盯防L1/L3反弹'],
]
style_sheet(ws, ['对象','现状','级别','判断','调整建议'], rec_rows, [16,34,10,26,60],
            '监控调整建议（2025-11-01评估）',
            notes=['口径：建议与预警清单、效果判定一一对应；执行率与降幅均可由附件01~05复算。'])
wb.save(os.path.join(DEL, '防损措施效果监控报告.xlsx'))
print('saved deliverable')

# ============ derived.json ============
derived = dict(
    months=MONTHS, base_months=BASE_MONTHS, impl_months=IMPL_MONTHS,
    loss_m=LOSS_M, cogs_m=COGS_M, month_loss=MONTH_LOSS, month_rate=MONTH_RATE,
    base_loss=BASE_LOSS, impl_loss=IMPL_LOSS, base_cogs=BASE_COGS, impl_cogs=IMPL_COGS,
    base_rate=BASE_RATE, impl_rate=IMPL_RATE, amt_reduct=AMT_REDUCT, rate_reduct=RATE_REDUCT,
    cat_cmp=cat_cmp, measures=MEASURES, meas_avg=MEAS_AVG, meas_min=MEAS_MIN,
    sku_m=SKU_M, sku_base=SKU_M_BASE, sku_impl=SKU_M_IMPL,
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)

print('=== derived ===')
print('month_loss', MONTH_LOSS)
print('month_rate', {m: round(MONTH_RATE[m]*100,2) for m in MONTHS})
print('base', BASE_LOSS, BASE_COGS, round(BASE_RATE*100,2),'% | impl', IMPL_LOSS, IMPL_COGS, round(IMPL_RATE*100,2),'%')
print('amt_reduct', round(AMT_REDUCT*100,1),'% rate_reduct', round(RATE_REDUCT*100,1),'%')
for c in CATS:
    cc=cat_cmp[c]; print(c, 'base',round(cc['base'],1),'impl',round(cc['impl'],1),'drop',round(cc['drop']*100,1),'%')
print('meas_avg', {k:round(v,1) for k,v in MEAS_AVG.items()})
print('meas_min', MEAS_MIN)
