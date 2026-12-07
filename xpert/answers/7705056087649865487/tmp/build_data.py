#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056087649865487 · 商品质量标准工作流/定义商品质量指标
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
阈值类数字由本脚本按QM-003口径实际计算，保证可复算。
世界观：棉朵BloomBaby，基准日2025-11-01，统计窗口2024-11~2025-10共12个月。
"""
import json, math, os, random
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

rng = random.Random(20251101)
MONTHS = ['2024-11','2024-12','2025-01','2025-02','2025-03','2025-04','2025-05','2025-06','2025-07','2025-08','2025-09','2025-10']
CATS = ['纸尿裤','奶瓶','床品','洗护','玩具']

# ============ 1. 品类×月质量数据生成 ============
# batch批次区间/fail率/sales件数区间/客诉率/质量退货率
P = {
 '纸尿裤': dict(batch=(26,34), fail=0.024, sales=(360000,420000), comp=0.0105, ret=0.028),
 '奶瓶':   dict(batch=(30,42), fail=0.045, sales=(88000,105000),  comp=0.0075, ret=0.019),
 '床品':   dict(batch=(14,20), fail=0.038, sales=(38000,47000),   comp=0.0062, ret=0.022),
 '洗护':   dict(batch=(22,30), fail=0.030, sales=(62000,75000),   comp=0.0085, ret=0.016),
 '玩具':   dict(batch=(16,24), fail=0.045, sales=(50000,62000),   comp=0.0095, ret=0.025),
}
# 异常事件（月索引从0=2024-11起）
EVENTS = {
 ('奶瓶',7):  dict(comp=2.2, note='6月漏液客诉事件：BF-150批次密封圈装配不良'),
 ('床品',4):  dict(fail=2.6,  note='3月甲醛超标事件：BS-4P面料供应商批次不合格'),
 ('玩具',9):  dict(comp=1.6, note='8月磕伤客诉上升：TK-100棱角打磨工序波动'),
 ('洗护',6):  dict(ret=1.8,  note='5月包装泄漏退货：CM-50软管批次密封不良'),
 ('纸尿裤',11):dict(comp=1.25,note='10月双11预热期客诉率小幅上升'),
}
rows_q = []
for c in CATS:
    p = P[c]
    for i,m in enumerate(MONTHS):
        b = rng.randint(*p['batch'])
        sales = rng.randint(*p['sales'])
        fr = p['fail']; cr = p['comp']; rr = p['ret']
        if (c,i) in EVENTS:
            e = EVENTS[(c,i)]
            if 'fail' in e: fr *= e['fail']
            if 'comp' in e: cr *= e['comp']
            if 'ret' in e: rr *= e['ret']
        # 季节性小幅波动 ±8%
        fr *= rng.uniform(0.9,1.1); cr *= rng.uniform(0.9,1.1); rr *= rng.uniform(0.9,1.1)
        fb = max(0,int(round(b*fr)))
        comp_n = max(0,int(round(sales*cr)))
        ret_n = max(0,int(round(sales*rr)))
        rows_q.append(dict(cat=c, month=m, batches=b, fail_batches=fb,
                           sales=sales, complaints=comp_n, ret_q=ret_n,
                           pass_rate=round((b-fb)/b,4), comp_rate=round(comp_n/sales,6), ret_rate=round(ret_n/sales,6),
                           note=EVENTS.get((c,i),{}).get('note','')))

# 派生统计（QM-003口径）
derived = {}
for c in CATS:
    rs = [r for r in rows_q if r['cat']==c]
    pass_rates = [r['pass_rate'] for r in rs]
    comp_rates = [r['comp_rate'] for r in rs]
    ret_rates = [r['ret_rate'] for r in rs]
    derived[c] = dict(
        pass_min=min(pass_rates), pass_min_month=[r['month'] for r in rs if r['pass_rate']==min(pass_rates)][0],
        pass_mean=round(sum(pass_rates)/12,4),
        comp_mean=round(sum(comp_rates)/12,6), comp_thr=round(sum(comp_rates)/12*1.5,6),
        ret_mean=round(sum(ret_rates)/12,6), ret_thr=round(sum(ret_rates)/12*1.5,6),
        pass_thr=max(min(pass_rates),0.90),
        comp_max=max(comp_rates), ret_max=max(ret_rates),
    )
print(json.dumps(derived, ensure_ascii=False, indent=1))
for c in CATS:
    r=derived[c]
    print(f"{c}: 合格率下限={r['pass_thr']:.2%}({r['pass_min_month']}最低{r['pass_min']:.2%}) 客诉率阈值={r['comp_thr']:.2%} 退货率阈值={r['ret_thr']:.2%}")

# ============ 2. 候选质量指标池（附件03） ============
# 字段: 编码,名称,维度,口径,方法,数据源,适用品类,可得性,阈值建议,备注
POOL = [
 # ---- 纸尿裤 ----
 ('QM-HG-01','法规检测合格率','法规符合性','OEKO-TEX Standard 100及CPSIA要求检测项目合格率','第三方检测报告逐批核对','检测机构报告+证书台账','纸尿裤','可得','=100%',''),
 ('QM-HG-02','pH值','理化','顶层pH值(GB/T 35532)','实验室滴定法','实验室检测记录','纸尿裤','可得','5.5-7.0',''),
 ('QM-HG-03','甲醛含量','理化','可迁移甲醛含量','GB/T 17592','实验室检测记录','纸尿裤','可得','≤20mg/kg',''),
 ('QM-HG-04','可分解致癌染料','理化','22种可分解致癌染料未检出','检测机构报告','检测机构报告','纸尿裤','可得','未检出',''),
 ('QM-HG-05','吸收性能','物理','吸收量≥标注值且回渗量≤1g','GB/T 28004.2','实验室检测记录','纸尿裤','可得','达标率=100%',''),
 ('QM-HG-06','吸湿率','理化','芯体吸湿倍率','自建方法(未验证)','无','纸尿裤','不可得','—','测量方法未建立,列入待数据源建设'),
 ('QM-HG-07','外观缺陷率','外观包装','AQL抽样外观疵点缺陷率','全检+抽检','来料检验记录','纸尿裤','可得','≤1.0%',''),
 ('QM-HG-08','质量客诉率','客户反馈','质量类客诉数÷销售件数×100%(全渠道+四渠道组)','客服工单+平台绩效','客服系统+平台后台','纸尿裤','可得','预警=近12月均值×1.5','QM-005双口径'),
 ('QM-HG-09','质量退货率','客户反馈','质量原因退货数÷销售件数×100%','退货原因标注','ERP退货单','纸尿裤','可得','预警=近12月均值×1.5',''),
 ('QM-HG-10','来料检验合格率','过程能力','合格批次÷检验批次×100%','AQL抽样判定','来料检验系统','纸尿裤','可得','下限=近12月最低月合格率(≥90%)',''),
 # ---- 奶瓶 ----
 ('QM-NB-01','食品接触合规率','法规符合性','FDA 21CFR 177/178+EU 1935/2004&EC10/2011检测合格率','第三方检测报告','检测机构报告+证书台账','奶瓶','可得','=100%',''),
 ('QM-NB-02','BPA与总迁移量','理化','BPA未检出;总迁移量≤10mg/dm²','第三方迁移试验','检测机构报告','奶瓶','可得','未检出/≤10mg/dm²',''),
 ('QM-NB-03','抗摔耐用性','物理','1.5m跌落+100次高温消毒后功能保持','实验室','实验室检测记录','奶瓶','可得','通过率=100%',''),
 ('QM-NB-04','刻度准确度','物理','刻度偏差','实验室称量法','实验室检测记录','奶瓶','可得','±5%',''),
 ('QM-NB-05','漏液率','外观包装','抽检漏液率','真空/挤压测试','出货抽检记录','奶瓶','可得','≤0.5%','2025-06漏液事件后收紧'),
 ('QM-NB-06','总迁移量模拟','理化','10%乙醇模拟液迁移量','迁移试验设备(未配齐)','无','奶瓶','不可得','—','设备未配齐,列入待数据源建设'),
 ('QM-NB-07','外观缺陷率','外观包装','AQL抽样外观疵点缺陷率','全检+抽检','来料检验记录','奶瓶','可得','≤1.0%',''),
 ('QM-NB-08','质量客诉率','客户反馈','质量类客诉数÷销售件数×100%(全渠道+四渠道组)','客服工单+平台绩效','客服系统+平台后台','奶瓶','可得','预警=近12月均值×1.5','漏液/刻度/异味'),
 ('QM-NB-09','质量退货率','客户反馈','质量原因退货数÷销售件数×100%','退货原因标注','ERP退货单','奶瓶','可得','预警=近12月均值×1.5',''),
 ('QM-NB-10','来料检验合格率','过程能力','合格批次÷检验批次×100%','AQL抽样判定','来料检验系统','奶瓶','可得','下限=近12月最低月合格率(≥90%)',''),
 # ---- 床品 ----
 ('QM-CP-01','纺织品法规符合率','法规符合性','OEKO-TEX+REACH SVHC+CPSIA tracking label符合率','证书与标签核对','证书台账+检测报告','床品','可得','=100%',''),
 ('QM-CP-02','甲醛含量','理化','可迁移甲醛含量','GB/T 17592','实验室检测记录','床品','可得','≤20mg/kg','婴幼儿纺织品限值'),
 ('QM-CP-03','色牢度','理化','干摩擦≥4级/耐汗渍水色牢度≥3-4级','GB/T 3922系列','实验室检测记录','床品','可得','≥4级/≥3-4级',''),
 ('QM-CP-04','尺寸与缝制','物理','尺寸偏差与缝制牢度','卷尺+拉力测试','实验室检测记录','床品','可得','尺寸±3%/缝制达标率100%',''),
 ('QM-CP-05','抗起球性能','物理','起球等级/马丁代尔次数','GB/T 4802.2','实验室检测记录','床品','可得','起球≥4级',''),
 ('QM-CP-06','VOCs含量','理化','挥发性有机物含量','无标准检测方法','无','床品','不可得','—','方法未建立,列入待数据源建设'),
 ('QM-CP-07','抗菌性能','理化','抑菌率宣称验证','宣称未做验证实验','无','床品','不可得','—','宣称与验证脱节,暂不入指标'),
 ('QM-CP-08','外观缺陷率','外观包装','AQL抽样外观疵点缺陷率','全检+抽检','来料检验记录','床品','可得','≤1.5%','大件床品缺陷容忍度'),
 ('QM-CP-09','质量客诉率','客户反馈','质量类客诉数÷销售件数×100%(全渠道+四渠道组)','客服工单+平台绩效','客服系统+平台后台','床品','可得','预警=近12月均值×1.5','起球/缩水/异味'),
 ('QM-CP-10','质量退货率','客户反馈','质量原因退货数÷销售件数×100%','退货原因标注','ERP退货单','床品','可得','预警=近12月均值×1.5',''),
 ('QM-CP-11','来料检验合格率','过程能力','合格批次÷检验批次×100%','AQL抽样判定','来料检验系统','床品','可得','下限=近12月最低月合格率(≥90%)',''),
 # ---- 洗护 ----
 ('QM-XH-01','备案与备案检测合格率','法规符合性','NMPA二类备案/化妆品备案+CPSR/EC1223符合率','备案核查+检测报告','备案系统+检测报告','洗护','可得','=100%',''),
 ('QM-XH-02','pH值','理化','pH值','实验室','实验室检测记录','洗护','可得','5.5-7.0',''),
 ('QM-XH-03','微生物限度','理化','细菌总数≤500CFU/g、霉菌酵母≤100CFU/g','GB/T 7917.2/3','实验室检测记录','洗护','部分可得','按药典限度','仅第三方抽检,无在线监测'),
 ('QM-XH-04','防腐体系合规','理化','防腐剂种类与浓度限值','配方审核+检测','配方档案+检测报告','洗护','可得','符合EC1223/中国规范',''),
 ('QM-XH-05','稳定性与分装精度','物理','加速稳定性合格+分装量偏差','稳定性试验+称量抽检','实验室+灌装记录','洗护','可得','稳定性合格/偏差±5%',''),
 ('QM-XH-06','泄漏率','外观包装','运输与货架泄漏率','出货抽检','物流破损记录','洗护','可得','≤0.3%','2025-05泄漏退货事件后纳入'),
 ('QM-XH-07','生物降解率','理化','配方生物降解宣称验证','无检测能力','无','洗护','不可得','—','宣称未验证,列入待数据源建设'),
 ('QM-XH-08','质量客诉率','客户反馈','质量类客诉数÷销售件数×100%(全渠道+四渠道组)','客服工单+平台绩效','客服系统+平台后台','洗护','可得','预警=近12月均值×1.5','刺激/过敏/泄漏'),
 ('QM-XH-09','质量退货率','客户反馈','质量原因退货数÷销售件数×100%','退货原因标注','ERP退货单','洗护','可得','预警=近12月均值×1.5',''),
 ('QM-XH-10','来料检验合格率','过程能力','合格批次÷检验批次×100%','AQL抽样判定','来料检验系统','洗护','可得','下限=近12月最低月合格率(≥90%)',''),
 ('QM-XH-11','灌装精度CPK','过程能力','灌装量过程能力指数','SPC控制图','MES灌装记录','洗护','部分可得','CPK≥1.33','MES仅覆盖杭州仓灌装线'),
 # ---- 玩具 ----
 ('QM-JU-01','玩具安全标准符合率','法规符合性','ASTM F963+EN71+GB6675+UKCA符合率+CPC','检测报告+标签核对','检测机构报告+证书台账','玩具','可得','=100%',''),
 ('QM-JU-02','材质安全','理化','重金属迁移/邻苯增塑剂/阻燃限值','第三方检测','检测机构报告','玩具','可得','符合限值',''),
 ('QM-JU-03','机械物理安全','物理','小零件/磁力/拉力扭力测试','实验室','实验室检测记录','玩具','可得','通过率=100%',''),
 ('QM-JU-04','跌落耐用性','物理','1.2m跌落后功能保持','实验室','实验室检测记录','玩具','可得','通过率=100%',''),
 ('QM-JU-05','警示标识完整率','外观包装','年龄警示/安全警示/追踪标签完整性','出货全检','出货检验记录','玩具','可得','=100%','CPSIA tracking'),
 ('QM-JU-06','外观缺陷率','外观包装','AQL抽样外观疵点缺陷率','全检+抽检','来料检验记录','玩具','可得','≤1.5%',''),
 ('QM-JU-07','静音分贝','物理','运行噪音分贝','无标准方法','无','玩具','不可得','—','无适用标准与方法,列入待数据源建设'),
 ('QM-JU-08','质量客诉率','客户反馈','质量类客诉数÷销售件数×100%(全渠道+四渠道组)','客服工单+平台绩效','客服系统+平台后台','玩具','可得','预警=近12月均值×1.5','磕伤/断裂/异味'),
 ('QM-JU-09','质量退货率','客户反馈','质量原因退货数÷销售件数×100%','退货原因标注','ERP退货单','玩具','可得','预警=近12月均值×1.5',''),
 ('QM-JU-10','来料检验合格率','过程能力','合格批次÷检验批次×100%','AQL抽样判定','来料检验系统','玩具','可得','下限=近12月最低月合格率(≥90%)',''),
 # ---- 非质量干扰项 ----
 ('QM-ZZ-01','包装回收率','可持续','包装材料回收比例','供应商台账','采购记录','全品类','可得','—','属可持续指标非质量指标,排除'),
 ('QM-ZZ-02','物流破损率','物流','运输破损件数÷发货件数','物流索赔记录','物流系统','全品类','可得','—','属物流指标非质量指标,排除'),
 ('QM-ZZ-03','供应商交付准时率','供应链','按期交货批次占比','采购订单系统','采购系统','全品类','可得','—','属供应链指标非质量指标,排除'),
 ('QM-ZZ-04','生产线稼动率','生产','设备运行时间占比','MES','MES','全品类','可得','—','属生产效率指标非质量指标,排除'),
]

# 入选判定：可得/部分可得且非ZZ=入选；不可得→待数据源建设；ZZ→排除非质量
SELECTED = [p for p in POOL if not p[0].startswith('QM-ZZ') and p[7] in ('可得','部分可得')]
PENDING = [p for p in POOL if p[7]=='不可得']
EXCLUDED = [p for p in POOL if p[0].startswith('QM-ZZ')]
print('pool:',len(POOL),'selected:',len(SELECTED),'pending:',len(PENDING),'excluded:',len(EXCLUDED))

# ============ 3. 指标总表行（deliverable用） ============
# 品类→SKU归属
CAT_SKU = {'纸尿裤':['NB-DB01','NB-DB02','NB-Pull'],'奶瓶':['BF-150','BF-250'],
           '床品':['BS-4P','MP-60'],'洗护':['BS-300','CM-50'],'玩具':['TK-100','SW-60','TK-Xmas']}
THR = {
 'calc_comp': lambda c: f"预警阈值={derived[c]['comp_mean']*100:.3f}%×1.5={derived[c]['comp_thr']*100:.2f}%(近12月均值{derived[c]['comp_mean']*100:.3f}%)",
 'calc_ret':  lambda c: f"预警阈值={derived[c]['ret_mean']*100:.3f}%×1.5={derived[c]['ret_thr']*100:.2f}%(近12月均值{derived[c]['ret_mean']*100:.3f}%)",
 'calc_pass': lambda c: f"下限={derived[c]['pass_thr']*100:.2f}%(近12月最低月合格率{derived[c]['pass_min']*100:.2f}%@{derived[c]['pass_min_month']},下限不得<90%)",
}
FREQ_OWNER = {'法规符合性':('每批次/每季度复审','品质工程师'),'理化':('每批次','实验室'),
              '物理':('每批次/每季度','实验室'),'外观包装':('每批次','来料检验员/品质工程师'),
              '客户反馈':('月度','客服运营经理/运营分析师'),'过程能力':('每批次/月度','品质工程师')}
METRIC_ROWS=[]
for p in SELECTED:
    code,name,dim,caliber,method,src,cat,avail,thr,note = p
    if '客诉率' in name: thr_txt=THR['calc_comp'](cat); thr_basis=f"QM-003③:近12月客诉率均值{derived[cat]['comp_mean']*100:.3f}%×1.5"
    elif '退货率' in name: thr_txt=THR['calc_ret'](cat); thr_basis=f"QM-003③:近12月退货率均值{derived[cat]['ret_mean']*100:.3f}%×1.5"
    elif '来料检验合格率' in name: thr_txt=THR['calc_pass'](cat); thr_basis=f"QM-003③:近12月最低月合格率{derived[cat]['pass_min']*100:.2f}%(@{derived[cat]['pass_min_month']})与90%取大"
    else: thr_txt=thr; thr_basis='法规限值/企业标准(QM-003①②)'
    freq,owner = FREQ_OWNER.get(dim,('每批次','品质工程师'))
    if dim=='客户反馈': owner='客服运营经理' if '客诉' in name else '运营分析师'
    METRIC_ROWS.append(dict(cat=cat,dim=dim,code=code,name=name,caliber=caliber,method=method,
        src=src,avail=avail,thr=thr_txt,basis=thr_basis,freq=freq,owner=owner,note=note,skus='、'.join(CAT_SKU[cat])))

# ============ 4. xlsx 生成 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = NOTE_FONT
            r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# ---------- 附件01 品类质量问题历史数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='质量月度数据'
hdr=['品类','月份','来料检验批次数','不合格批次数','来料合格率(%)','销售件数','质量客诉数','质量客诉率(%)','质量退货数','质量退货率(%)','备注']
data=[]
for r in rows_q:
    data.append([r['cat'],r['month'],r['batches'],r['fail_batches'],round(r['pass_rate']*100,2),
                 r['sales'],r['complaints'],round(r['comp_rate']*100,3),r['ret_q'],round(r['ret_rate']*100,3),r['note']])
style_sheet(ws,hdr,data,[9,10,14,13,12,12,12,12,12,12,40],
 '棉朵BloomBaby · 商品质量标准工作流 · 附件01 品类质量问题历史数据（2024-11~2025-10共12个月）',
 notes=['口径说明：①来料合格率=（检验批次数-不合格批次数）÷检验批次数×100%；②质量客诉率=质量类客诉数÷销售件数×100%；③质量退货率=质量原因退货数÷销售件数×100%；④质量类客诉/退货不含物流破损、错发漏发等非质量原因；⑤备注列标注当月发生的重大质量事件，供指标设定追溯。'])
wb.save(os.path.join(ATT,'附件01_品类质量问题历史数据.xlsx'))

# ---------- 附件02 法规与认证要求 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='法规认证矩阵'
hdr=['品类','适用市场','法规/标准要求','对应质量指标维度','备注']
regs=[
 ['纸尿裤','US','CPSIA儿童产品安全规范+CPC儿童产品证书;OEKO-TEX Standard 100','法规符合性','婴幼儿贴身用品重点项'],
 ['纸尿裤','EU','REACH/SVHC化学合规;OEKO-TEX;EN 1400无特定强制标准','法规符合性','经销商需提供DoC'],
 ['纸尿裤','UK','UKCA标志+ESP/GB国内标准过渡','法规符合性','脱欧后独立要求'],
 ['纸尿裤','MX','NOM-051标签规范;COFEPRIS卫生要求','法规符合性','西语标签合规'],
 ['奶瓶','US','FDA 21 CFR 177/178食品接触;CPSIA+CPC','法规符合性','食品接触材料重点'],
 ['奶瓶','EU','EU 1935/2004+EC 10/2011塑料食品接触','法规符合性','迁移量限值'],
 ['奶瓶','UK','UK食品接触材料法规( assimilated )','法规符合性',''],
 ['奶瓶','MX','NOM-251/1塑料食品接触','法规符合性',''],
 ['床品','US','CPSIA tracking label;ASTM flammability(16 CFR 1615/1616如适用)','法规符合性','婴幼儿纺织品甲醛限值'],
 ['床品','EU','REACH SVHC;OEKO-TEX;EN 14904婴幼儿纺织品','法规符合性','甲醛≤20mg/kg'],
 ['床品','UK','UKCA+GB国内标准','法规符合性',''],
 ['床品','MX','NOM-051标签规范','法规符合性',''],
 ['洗护','US','FDA化妆品/MoCRA备案;二类器械若宣称则另需510(k)','法规符合性','洗护类按化妆品管理'],
 ['洗护','EU','EC 1223/2009化妆品法规;CPSR安全评估','法规符合性','配方合规重点'],
 ['洗护','UK','UK化妆品法规 assimilated','法规符合性',''],
 ['洗护','MX','COFEPRIS化妆品卫生规范','法规符合性',''],
 ['玩具','US','ASTM F963-17;CPSIA+CPC;16 CFR追踪标签','法规符合性','玩具安全最严市场'],
 ['玩具','EU','EN 71系列;GPSR通用产品安全条例','法规符合性','磁力/小零件重点'],
 ['玩具','UK','EN 71+UKCA','法规符合性',''],
 ['玩具','MX','NOM-251玩具安全;COFEPRIS','法规符合性',''],
]
style_sheet(ws,hdr,regs,[9,8,58,12,32],
 '棉朵BloomBaby · 商品质量标准工作流 · 附件02 法规与认证要求矩阵（2025-10版）',
 notes=['口径说明：①本表为质量指标"法规符合性"维度的法规依据清单，指标阈值引用以本表+检测报告为准；②各市场要求以平台入驻与海关最新口径为准，法规更新时须同步修订指标定义表。'])
wb.save(os.path.join(ATT,'附件02_法规与认证要求矩阵.xlsx'))

# ---------- 附件03 候选质量指标池 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='候选指标池'
hdr=['指标编码','指标名称','维度','定义与口径','测量方法','数据源','适用品类','数据可得性','建议阈值/限值','备注']
data=[list(p) for p in POOL]
style_sheet(ws,hdr,data,[10,16,10,44,18,18,9,10,26,30],
 '棉朵BloomBaby · 商品质量标准工作流 · 附件03 候选质量指标池（'+str(len(POOL))+'项）',
 notes=['口径说明：①"数据可得性"分可得/部分可得/不可得三档，不可得指标按QM-004不得纳入本期定义表；②QM-ZZ前缀为跨品类候选，含非质量类干扰项；③入选指标须满足QM-001八要素与QM-002六维度覆盖；④建议阈值仅供参考，最终阈值按QM-003口径设定。'])
wb.save(os.path.join(ATT,'附件03_候选质量指标池.xlsx'))

# ---------- 附件04 定义规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title='定义规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['QM-001','定义要素','每项质量指标必须完整定义8要素：指标名称、定义与口径(分子/分母/时间窗)、测量方法、数据源、适用品类、阈值/限值、监控频率、责任岗位；缺任一要素不得发布'],
 ['QM-002','维度覆盖','每个品类的指标集必须覆盖6个维度：①法规与认证符合性 ②理化性能 ③物理性能/耐用性 ④外观与包装 ⑤客户质量反馈(质量客诉率/质量退货率) ⑥供应商过程能力；任一维度缺失须标注"待补充"并给出计划'],
 ['QM-003','阈值设定','优先级：①法规/标准强制限值取法规值；②企业标准限值取标准值；③无强制限值的过程指标——质量客诉率/质量退货率类预警阈值=该品类近12个月(2024-11~2025-10)月度均值×1.5；来料检验合格率下限=近12月月度合格率最低值与90%取大者；④目标值类指标取企业标准目标值'],
 ['QM-004','数据源约束','数据可得性="不可得"的候选指标不得纳入本期定义表，列入"待数据源建设"清单；"部分可得"指标可纳入但须在备注注明数据缺口'],
 ['QM-005','指标粒度','质量客诉率与质量退货率类指标须同时给出"全渠道合计"与分渠道口径，分渠道覆盖Amazon US、Amazon EU、独立站、TikTok Shop、Mercado Libre五组；百分比类指标必须标注分母'],
 ['QM-006','命名与口径','指标名称格式"[对象][特性]"；口径必须写明统计分子、分母与时间窗；同比/环比类须注明基期'],
 ['QM-007','审批与版本','指标定义表经品质中心经理审核、商品中心会签后发布，版本V1.0；发布后变更走ECN流程并保留版本记录'],
 ['QM-008','交付结构','输出《核心品类质量指标定义表》含四部分：指标总表、阈值与依据、数据源与责任矩阵、候选指标处置清单'],
]
style_sheet(ws,hdr,rules,[10,16,100],
 '棉朵BloomBaby · 商品质量标准工作流 · 附件04 质量指标定义规则（2025-10-31版）',
 notes=['说明：以上QM-001~008为本期指标定义的唯一判定依据；品类范围=纸尿裤/奶瓶/床品/洗护/玩具五大核心品类(对应SKU：纸尿裤NB-DB01/NB-DB02/NB-Pull、奶瓶BF-150/BF-250、床品BS-4P/MP-60、洗护BS-300/CM-50、玩具TK-100/SW-60/TK-Xmas)。'])
wb.save(os.path.join(ATT,'附件04_质量指标定义规则.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 指标总表
ws = wb.active; ws.title='指标总表'
hdr=['品类','维度','指标编码','指标名称','定义与口径','测量方法','数据源','阈值/限值','监控频率','责任岗位','数据可得性','适用SKU','备注']
data=[]
for m in METRIC_ROWS:
    data.append([m['cat'],m['dim'],m['code'],m['name'],m['caliber'],m['method'],m['src'],m['thr'],m['freq'],m['owner'],m['avail'],m['skus'],m['note']])
style_sheet(ws,hdr,data,[8,10,10,15,42,16,16,26,10,12,10,20,26],
 '棉朵BloomBaby · 核心品类质量指标定义表 V1.0（基准日2025-11-01）',
 notes=['口径说明：①每指标含QM-001全部8要素；②阈值计算口径见"阈值与依据"页；③客诉率/退货率按QM-005须含全渠道+五渠道组分口径，数据源覆盖客服系统与平台后台。'])
# Sheet2 阈值与依据
ws2 = wb.create_sheet('阈值与依据')
hdr2=['品类','指标','阈值/限值','设定依据类型','依据说明','数据窗口']
data=[]
for m in METRIC_ROWS:
    if '客诉率' in m['name']: bt='历史计算(QM-003③)'; basis=m['basis']
    elif '退货率' in m['name']: bt='历史计算(QM-003③)'; basis=m['basis']
    elif '来料检验合格率' in m['name']: bt='历史计算(QM-003③)'; basis=m['basis']
    elif '备案' in m['name'] or '法规' in m['dim'] or '法规' in m['name'] or '符合率' in m['name']: bt='法规限值(QM-003①)'; basis='附件02法规矩阵+检测报告'
    else: bt='企业标准/法规限值(QM-003①②)'; basis='企业标准或法规限值(附件03建议阈值)'
    data.append([m['cat'],m['name'],m['thr'],bt,basis,'2024-11~2025-10' if '计算' in bt else '现行标准'])
style_sheet(ws2,hdr2,data,[8,15,30,18,52,16],
 '棉朵BloomBaby · 指标阈值与设定依据',
 notes=['说明：历史计算类阈值均可由附件01近12月数据复算：客诉率/退货率预警=月度均值×1.5；来料合格率下限=近12月最低月合格率与90%取大。'])
# Sheet3 数据源与责任矩阵
ws3 = wb.create_sheet('数据源与责任矩阵')
hdr3=['数据源','覆盖指标数','主要责任岗位','数据频率','备注']
src_count={}
for m in METRIC_ROWS: src_count[m['src']]=src_count.get(m['src'],0)+1
src_owner={'检测机构报告+证书台账':'品质工程师','实验室检测记录':'实验室','检测机构报告':'品质工程师','来料检验记录':'来料检验员',
 '客服系统+平台后台':'客服运营经理','ERP退货单':'运营分析师','来料检验系统':'品质工程师','证书台账+检测报告':'品质工程师',
 '配方档案+检测报告':'品质工程师','实验室+灌装记录':'实验室','物流破损记录':'品质工程师','出货检验记录':'品质工程师',
 '出货抽检记录':'品质工程师','MES灌装记录':'生产管理','检测机构报告+证书台账':'品质工程师'}
data=[[s,c,src_owner.get(s,'品质工程师'),'每批次/月度',''] for s,c in sorted(src_count.items(),key=lambda x:-x[1])]
style_sheet(ws3,hdr3,data,[30,10,14,12,20],
 '棉朵BloomBaby · 数据源与责任矩阵',
 notes=['说明：每个数据源对应指标数=引用该数据源的指标条数；责任岗位按QM-001要素逐指标指定，矩阵为汇总视图。'])
# Sheet4 候选指标处置
ws4 = wb.create_sheet('候选指标处置')
hdr4=['指标编码','指标名称','适用品类','处置','处置原因','规则依据']
data=[]
for p in PENDING:
    data.append([p[0],p[1],p[6],'待数据源建设',p[9],'QM-004'])
for p in EXCLUDED:
    data.append([p[0],p[1],p[6],'排除(非质量指标)',p[9],'QM-002维度外'])
style_sheet(ws4,hdr4,data,[10,16,9,16,52,14],
 '棉朵BloomBaby · 候选指标处置清单（池'+str(len(POOL))+'项→入选'+str(len(SELECTED))+'项）',
 notes=['说明：不可得指标列入待数据源建设清单，待测量方法/设备/能力补齐后走ECN流程纳入；非质量类指标不属于质量指标范畴，永久排除。'])
# Sheet5 汇总
ws5 = wb.create_sheet('汇总')
ws5.cell(1,1,'棉朵BloomBaby · 核心品类质量指标定义 · 汇总（V1.0，基准日2025-11-01）').font=TITLE_FONT
cat_cnt={}
for m in METRIC_ROWS: cat_cnt[m['cat']]=cat_cnt.get(m['cat'],0)+1
dim_cnt={}
for m in METRIC_ROWS: dim_cnt[m['dim']]=dim_cnt.get(m['dim'],0)+1
srows=[['指标','数值','口径说明'],
 ['覆盖品类数','5','纸尿裤/奶瓶/床品/洗护/玩具'],
 ['入选指标总数',str(len(SELECTED)),'数据可得性=可得/部分可得且非干扰项'],
 ['待数据源建设',str(len(PENDING)),'QM-004:不可得指标'],
 ['排除(非质量)',str(len(EXCLUDED)),'QM-002维度外干扰项'],
]
for c in CATS:
    srows.append([f'{c}指标数',str(cat_cnt.get(c,0)),'含6维度全覆盖(QM-002)'])
for dm in ['法规符合性','理化','物理','外观包装','客户反馈','过程能力']:
    srows.append([f'{dm}维度指标数',str(dim_cnt.get(dm,0)),'跨品类合计'])
srows.append(['历史计算阈值数','15','5品类×(客诉率+退货率+来料合格率下限)'])
style_sheet(ws5,['指标','数值','口径说明'],srows[1:],[26,16,60],
 '棉朵BloomBaby · 指标定义汇总')
wb.save(os.path.join(DEL,'核心品类质量指标定义表.xlsx'))

# ---------- derived.json ----------
out = dict(derived=derived, selected=len(SELECTED), pending=len(PENDING), excluded=len(EXCLUDED),
           cat_cnt=cat_cnt, dim_cnt=dim_cnt, metric_rows=METRIC_ROWS,
           rows_q=rows_q, pool_size=len(POOL))
json.dump(out, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1, default=str)
print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
