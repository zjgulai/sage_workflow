#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056510754606898 · 供应商准入工作流/记录供应商准入结论
场景：棉朵BloomBaby 批次 ONB-2026-01 同批次15家已建档供应商（SUP-021~035）
完成资质/样品/商务/法务四环节审核，须将准入结论录入系统并更新台账。
基准日 2025-12-05。产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = '2025-12-05'
GRACE_DAYS = 30
VALID_MONTHS = 12

# ============ 15家建档供应商（承接任务1 SUP-021~035） ============
# code,name,cat,sku
S = [
 ('SUP-021','软糯卫生材料有限公司','纸尿裤/湿巾','NB-DB01,FW-80'),
 ('SUP-022','安诺护理用品有限公司','纸尿裤/湿巾','NB-DB02,NB-Pull'),
 ('SUP-023','柔棉时代纺织有限公司','床品/家居','BS-4P,MP-60'),
 ('SUP-024','初棉乳业有限公司','奶瓶/辅食器具','BF-150,SC-250'),
 ('SUP-025','喂呀实业有限公司','奶瓶/辅食器具','FM-02,PT-03'),
 ('SUP-026','安睡家纺有限公司','床品/家居','CM-90,SW-01'),
 ('SUP-027','润护宝日化有限公司','洗护','BS-300,CM-50'),
 ('SUP-028','轻步出行用品有限公司','出行配件','HT-01,BB-Rain'),
 ('SUP-029','初见婴童用品有限公司','床品/家居','BS-4P,MP-60'),
 ('SUP-030','健优纸品有限公司','纸尿裤/湿巾','FW-80,NB-DB01'),
 ('SUP-031','棉初实业有限公司','奶瓶/辅食器具','BF-250,SC-250'),
 ('SUP-032','乐沐家居用品有限公司','床品/家居','BS-4P,CM-90'),
 ('SUP-033','安睡伴婴童用品有限公司','出行配件','HT-01,BB-Rain'),
 ('SUP-034','小法师玩具有限公司','玩具','TK-100,TK-Xmas'),
 ('SUP-035','悦芽家纺有限公司','床品/家居','MP-60,SW-01'),
]

# ============ 四环节审核结论（附件02 数据源） ============
# code: dict(stage=(verdict, opinion))  verdict: pass/cond/fail/pending
STAGES = ['资质审核','样品审核','商务审核','法务审核']
V = {}
def sup(code, z=('pass',''), y=('pass',''), s_=('pass',''), f=('pass','')):
    V[code] = {'资质审核': z, '样品审核': y, '商务审核': s_, '法务审核': f}

# ---- A准入（四环节全过） ----
sup('SUP-021', z=('pass','资质齐全：营业执照/ISO9001/OEKO-TEX有效，经营范围覆盖纸尿裤'),
    y=('pass','样品通过：吸收性/回渗量/柔软度达标，包装完整'),
    s_=('pass','报价与账期符合标准：月结30天，MOQ 5万件'),
    f=('pass','合同条款无风险点，知识产权归属清晰'))
sup('SUP-027', z=('pass','二类备案齐全，生产许可有效，检测报告在有效期内'),
    y=('pass','样品通过：pH值/微生物限度/稳定性测试合格'),
    s_=('pass','报价竞争力强，月结30天可接受'),
    f=('pass','化妆品备案与标签合规，无广告法风险'))
sup('SUP-030', z=('pass','资质齐全，湿巾生产许可与检测报告有效'),
    y=('pass','样品通过：厚度/含水量/抗菌指标达标'),
    s_=('pass','大单价格优惠，月结30天'),
    f=('pass','合同条款标准，无争议点'))
sup('SUP-034', z=('pass','玩具生产资质齐全，EN71检测报告在有效期'),
    y=('pass','样品通过：机械物理/迁移元素/小零件测试合格'),
    s_=('pass','报价合理，月结30天，MOQ可谈'),
    f=('pass','外观专利已FTO检索无侵权风险'))
# ---- B有条件（无不通过/材料不齐，含有条件通过） ----
sup('SUP-022', z=('pass','资质齐全'),
    y=('cond','样品基本合格但外包装印刷色差超标，须整改后复检'),
    s_=('pass','报价与账期符合标准'),
    f=('pass','合同条款无风险点'))
sup('SUP-024', z=('pass','资质齐全'),
    y=('pass','样品通过'),
    s_=('cond','要求月结45天账期，高于我方30天标准'),
    f=('pass','合同条款无风险点'))
sup('SUP-026', z=('cond','ISO9001证书2026-08-31到期，须在首批交付前完成续证'),
    y=('pass','样品通过'),
    s_=('pass','报价与账期符合标准'),
    f=('pass','合同条款无风险点'))
sup('SUP-029', z=('pass','资质齐全'),
    y=('pass','样品通过'),
    s_=('pass','报价与账期符合标准'),
    f=('cond','合同须补充质量保证金条款（首年5%）后方可签署'))
sup('SUP-033', z=('pass','资质齐全'),
    y=('pass','样品通过'),
    s_=('cond','起订量5000件高于我方背带类目2000件标准'),
    f=('pass','合同条款无风险点'))
# ---- C淘汰（任一环节不通过） ----
sup('SUP-023', z=('fail','缺婴幼儿床品GB 31701 A类安全类别检测报告，无法证明婴幼儿接触安全'),
    y=('pass','样品物理指标合格'),
    s_=('pass','报价有竞争力'),
    f=('pass','合同条款无风险点'))
sup('SUP-025', z=('pass','资质齐全'),
    y=('fail','FM-02辅食机温控精度实测±5℃，超出我方±2℃标准'),
    s_=('pass','报价有竞争力'),
    f=('pass','合同条款无风险点'))
sup('SUP-028', z=('pass','资质齐全'),
    y=('pass','样品物理指标合格'),
    s_=('pass','报价与账期符合标准'),
    f=('fail','HT-01背带外观与我方在售款高度相似，供应商无法提供外观专利FTO检索意见，侵权风险不可接受'))
sup('SUP-035', z=('fail','MP-60隔尿垫防水膜迁移量检测报告缺失，仅有物理指标报告'),
    y=('pass','样品物理指标合格'),
    s_=('pass','报价有竞争力'),
    f=('pass','合同条款无风险点'))
# ---- D补充材料（无不通过，含材料不齐） ----
sup('SUP-031', z=('pending','食品接触部件检测报告在途，预计2025-12-20出具，尚无法判定'),
    y=('pass','样品通过'),
    s_=('pass','报价与账期符合标准'),
    f=('cond','主数据建档时标记与AP-2026-005疑似关联（同法定代表人），须补充股权与实控关系说明'))
sup('SUP-032', z=('pass','资质齐全'),
    y=('pending','样品寄送途中包装破损，需供应商重寄后复检，当前无法判定'),
    s_=('pass','报价与账期符合标准'),
    f=('pass','合同条款无风险点'))

# ============ 准入分级规则（附件03） ============
GRADE_RULES = [
 ('GR-01','分级优先级','任一环节"不通过"→C淘汰；无不通过但任一环节"材料不齐"→D补充材料；无不通过/材料不齐但任一环节"有条件通过"→B有条件；四环节全部"通过"→A准入','分级'),
 ('GR-02','有效期','A/B准入结论自录入之日起12个月有效，到期前90天启动复审','有效期'),
 ('GR-03','B类限制条款','BZ-01样品有条件→首单观察期90天且首批≤首批需求50%；BZ-02商务有条件→按供应商条件执行并书面确认；BZ-03资质有条件→限期30天补齐资质文件逾期降级C；BZ-04法务有条件→补充合同条款后方可下单','限制条款'),
 ('GR-04','D类处理','D类挂起30天（至2026-01-04）补齐材料，逾期未补按C淘汰处理','时限'),
 ('GR-05','C类处理','C类淘汰，冷却期12个月内不得以同一主体重复申请同品类','淘汰'),
 ('GR-06','疑似关联复核','建档时标记"疑似关联"的供应商，法务环节须出具实控关系说明后方可定级','复核'),
]
STAGE_VERDICTS = {'pass':'通过','cond':'有条件通过','fail':'不通过','pending':'材料不齐'}
BZ_MAP = {'样品审核':'BZ-01','商务审核':'BZ-02','资质审核':'BZ-03','法务审核':'BZ-04'}

def grade_of(code):
    vs = [V[code][st][0] for st in STAGES]
    if 'fail' in vs: return 'C'
    if 'pending' in vs: return 'D'
    if 'cond' in vs: return 'B'
    return 'A'

RESULTS = {}
for code, *_ in S:
    g = grade_of(code)
    conds = [st for st in STAGES if V[code][st][0] == 'cond']
    bz = [BZ_MAP[st] for st in conds]
    RESULTS[code] = dict(grade=g, conds=conds, bz=bz)

# GR-06 疑似关联复核（第三轮口径切换：备选解读=普适前置条件）
# 附件04疑似关联备注标记的供应商（SUP-024/SUP-031），法务环节须出具实控关系说明后方可定级；
# 二家法务意见均未出具该说明 → 视同材料不齐 → D补充材料（不通过→C 优先级仍最高）。
# SUP-031 已因资质 pending 为 D；SUP-024 原按 GR-01 判 B，按 GR-06 改判 D。
GR06_BLOCKED = {'SUP-024', 'SUP-031'}
GR06_PRIMARY_D = set()
for code in GR06_BLOCKED:
    if RESULTS[code]['grade'] != 'C':
        RESULTS[code]['grade'] = 'D'
        if code == 'SUP-024':
            GR06_PRIMARY_D.add(code)

from collections import Counter
gc = Counter(r['grade'] for r in RESULTS.values())
print('分级分布:', dict(gc))
for code, *_ in S:
    print(code, RESULTS[code]['grade'], 'conds=', RESULTS[code]['conds'], 'bz=', RESULTS[code]['bz'])
assert gc['A']==4 and gc['B']==4 and gc['C']==4 and gc['D']==3, gc

# 各环节统计
stage_cnt = {st: Counter(V[code][st][0] for code, *_ in S) for st in STAGES}
print('环节统计:', {k: dict(v) for k, v in stage_cnt.items()})

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

GRADE_CN = {'A':'A准入','B':'B有条件准入','C':'C淘汰','D':'D补充材料'}

# ---------- 附件01 准入结论录入规范 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '录入字段规范'
hdr = ['字段编号','字段名','格式要求','必填','说明']
data = [
 ['R-01','审批单号','APV-2026-XXX三位流水','是','按录入日期顺序分配，不可重复'],
 ['R-02','供应商编码','SUP-XXX须存在于主数据台账','是','与附件04台账核对'],
 ['R-03','公司全称','与主数据台账一致','是',''],
 ['R-04','准入等级','A准入/B有条件准入/C淘汰/D补充材料','是','按附件03 GR-01分级规则判定'],
 ['R-05','有效期至','录入日期+12个月（2026-12-05）','是','A/B类适用；C/D类填"—"'],
 ['R-06','限制条款','BZ-01~04代码，可多选','B类必填','按有条件通过的环节对应'],
 ['R-07','综合结论意见','≤200字，须引用不通过/有条件/材料不齐的环节意见','是',''],
 ['R-08','录入人','供应商开发专员姓名','是',''],
 ['R-09','录入日期','YYYY-MM-DD','是','本批次统一2025-12-05'],
 ['R-10','复核人','供应链经理姓名','是','C/D类另须品类负责人审批'],
]
style_sheet(ws, hdr, data, [10,16,40,6,44],
 '棉朵BloomBaby · 供应链中心 · 附件01 供应商准入结论录入规范（批次ONB-2026-01，基准日2025-12-05）',
 notes=['口径说明：①准入结论录入须在四环节审核全部完成后5个工作日内执行（附件05）；②C淘汰/D补充材料不设有效期；③限制条款仅B类填写，按触发的有条件环节对应BZ代码。'])
ws2 = wb.create_sheet('状态机')
hdr2 = ['当前状态','可流转至','触发条件','说明']
data2 = [
 ['审核中','准入(A)','四环节全部通过','自动判定'],
 ['审核中','有条件准入(B)','无不通过/材料不齐，有条件通过≥1环节','自动判定+限制条款'],
 ['审核中','淘汰(C)','任一环节不通过','品类负责人审批'],
 ['审核中','补充材料(D)','无不通过，任一环节材料不齐','挂起30天'],
 ['有条件准入(B)','淘汰(C)','限制条款逾期未完成（如BZ-03资质逾期）','降级处理'],
 ['补充材料(D)','淘汰(C)','30天（至2026-01-04）未补齐','自动降级'],
 ['补充材料(D)','审核中','材料补齐后重新送审','重新走四环节'],
]
style_sheet(ws2, hdr2, data2, [16,16,44,36], '棉朵BloomBaby · 供应商准入状态机')
wb.save(os.path.join(ATT, '附件01_准入结论录入规范.xlsx'))

# ---------- 附件02 供应商准入审核结论汇总 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审核结论汇总'
hdr = ['供应商编码','公司全称','主营类目','申请合作SKU','资质审核结论','资质审核意见',
       '样品审核结论','样品审核意见','商务审核结论','商务审核意见','法务审核结论','法务审核意见','审核完成日期']
data = []
for code, name, cat, sku in S:
    v = V[code]
    row = [code, name, cat, sku]
    for st in STAGES:
        verdict, opinion = v[st]
        row += [STAGE_VERDICTS[verdict], opinion]
    row.append('2025-12-04')
    data.append(row)
style_sheet(ws, hdr, data, [10,24,13,16,10,10,50,10,10,50,10,10,50,11],
 '棉朵BloomBaby · ONB-2026-01 · 附件02 供应商准入审核结论汇总（15家×四环节，审核完成2025-12-04）',
 notes=['口径说明：①四环节为资质审核/样品审核/商务审核/法务审核，结论四态：通过/有条件通过/不通过/材料不齐；②综合准入等级不在本表给出，由录入人按附件03 GR-01规则推导；③"材料不齐"指关键材料在途无法判定，非供应商拒绝配合；④审核意见为环节结论依据，录入综合意见时须引用。'])
wb.save(os.path.join(ATT, '附件02_供应商准入审核结论汇总.xlsx'))

# ---------- 附件03 供应商准入分级规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分级规则'
hdr = ['规则编号','规则名称','规则内容','类别']
data = [[a,b,c,d] for a,b,c,d in GRADE_RULES]
style_sheet(ws, hdr, data, [10,18,80,10],
 '棉朵BloomBaby · ONB-2026-01 · 附件03 供应商准入分级规则GR-01~06（基准日2025-12-05）',
 notes=['口径说明：①分级判定优先级：不通过>C淘汰 优先于 材料不齐>D 优先于 有条件通过>B 优先于 全通过>A；②B类限制条款BZ-01~04与触发环节一一对应；③D类补材料时限30天至2026-01-04，逾期按C淘汰；④C类冷却期12个月。'])
ws2 = wb.create_sheet('限制条款明细')
hdr2 = ['条款代码','触发环节','限制内容','执行方式']
data2 = [
 ['BZ-01','样品审核有条件通过','首单观察期90天，首批订单≤首批需求的50%','系统自动标记，首单审批拦截'],
 ['BZ-02','商务审核有条件通过','按供应商提出的账期/起订量等条件执行，书面确认后生效','采购经理审批'],
 ['BZ-03','资质审核有条件通过','限期30天补齐资质文件（如证书续期），逾期自动降级C','系统到期提醒'],
 ['BZ-04','法务审核有条件通过','补充合同条款（如质量保证金）后方可签署正式合同','法务复核'],
]
style_sheet(ws2, hdr2, data2, [10,20,56,30], '棉朵BloomBaby · B类准入限制条款BZ-01~04')
wb.save(os.path.join(ATT, '附件03_供应商准入分级规则.xlsx'))
# 附件04 供应商主数据台账（准入状态）
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '准入状态台账'
hdr = ['供应商编码','公司全称','主营类目','申请合作SKU','建档日期','建档批次','当前准入状态','状态说明']
data = []
for code, name, cat, sku in S:
    data.append([code, name, cat, sku, '2025-12-01', 'ONB-2026-01', '审核中', '四环节审核已完成，待录入准入结论'])
style_sheet(ws, hdr, data, [10,26,13,16,11,13,12,36],
 '棉朵BloomBaby · 附件04 供应商主数据台账-准入状态（SUP-021~035，2025-12-05快照）',
 notes=['口径说明：①本台账仅含ONB-2026-01批次建档的15家供应商（承接主数据创建结果）；②当前准入状态均为"审核中"，录入结论后更新为准入/有条件准入/淘汰/补充材料；③疑似关联标记供应商在备注中保留提示。'])
# Sheet2 疑似关联备注
ws2 = wb.create_sheet('疑似关联备注')
hdr2 = ['供应商编码','公司全称','关联标记','说明']
data2 = [
 ['SUP-024','初棉乳业有限公司','与SUP-031疑似关联','同法定代表人陈立群+同联系电话，信用代码不同（主数据建档CL-08/RK-03标记）'],
 ['SUP-031','棉初实业有限公司','与SUP-024疑似关联','同法定代表人陈立群+同联系电话，信用代码不同；法务环节已要求补充实控关系说明'],
]
style_sheet(ws2, hdr2, data2, [10,24,16,70], '棉朵BloomBaby · 疑似关联供应商备注')
wb.save(os.path.join(ATT, '附件04_供应商主数据台账（准入状态）.xlsx'))
# 附件05 审批流程与权限矩阵
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批流程'
hdr = ['流程节点','操作人','权限要求','时限','说明']
data = [
 ['四环节审核','资质/质检/采购/法务专员','各环节负责人','审核完成后5个工作日内','本批次审核完成日2025-12-04'],
 ['结论录入','供应商开发专员','主数据录入权限','审核完成后5个工作日内（至2025-12-11）','录入后自动推送复核'],
 ['复核','供应链经理','准入复核权限','录入后2个工作日内','复核通过后生效'],
 ['C/D类审批','品类负责人','淘汰/挂起审批权限','复核后1个工作日内','C/D类必须品类负责人签字'],
 ['D类补材料','供应商开发专员','跟踪权限','30天（至2026-01-04）','逾期未补自动降级C'],
 ['台账更新','主数据管理员','台账维护权限','结论生效当日','准入状态同步更新'],
]
style_sheet(ws, hdr, data, [18,20,24,34,44],
 '棉朵BloomBaby · ONB-2026-01 · 附件05 审批流程与权限矩阵',
 notes=['口径说明：①录入时限=审核完成日2025-12-04起5个工作日至2025-12-11；②D类补材料时限30天至2026-01-04；③B类限制条款由系统按BZ代码自动标记，首单/合同环节拦截执行。'])
wb.save(os.path.join(ATT, '附件05_审批流程与权限矩阵.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 准入结论登记表
ws = wb.active; ws.title = '准入结论登记表'
hdr = ['审批单号','供应商编码','公司全称','主营类目','准入等级','有效期至','限制条款','综合结论意见','录入人','录入日期','复核人','复核状态']
data = []
for idx, (code, name, cat, sku) in enumerate(S, 1):
    r = RESULTS[code]
    apv = f'APV-2026-{idx:03d}'
    valid = '2026-12-05' if r['grade'] in ('A','B') else '—'
    bz = '、'.join(r['bz']) if (r['grade'] == 'B' and r['bz']) else '—'
    # 综合意见
    parts = []
    fails = [st for st in STAGES if V[code][st][0]=='fail']
    pends = [st for st in STAGES if V[code][st][0]=='pending']
    conds = [st for st in STAGES if V[code][st][0]=='cond']
    if fails:
        parts.append(f"{fails[0]}不通过：{V[code][fails[0]][1]}")
    elif pends:
        parts.append(f"{pends[0]}材料不齐：{V[code][pends[0]][1]}")
    else:
        if code in GR06_PRIMARY_D:
            parts.append('法务环节未按GR-06出具实控关系说明（与SUP-031疑似关联，同法定代表人），材料不齐挂起补充')
        if conds:
            parts.append(f"{'、'.join(conds)}有条件通过：{'；'.join(V[code][st][1] for st in conds)}")
        elif not parts:
            parts.append('四环节全部通过，资质/样品/商务/法务均无风险点')
    opinion = '；'.join(parts)[:190]
    review = '待复核'
    data.append([apv, code, name, cat, GRADE_CN[r['grade']], valid, bz, opinion, '林晓彤', BASE_DATE, '周建国', review])
data.append(['合计','15家','—','—',f"A准入{gc['A']}家/B有条件{gc['B']}家/C淘汰{gc['C']}家/D补充材料{gc['D']}家",'—','—','—','—','—','—'])
style_sheet(ws, hdr, data, [13,10,24,13,14,11,14,70,9,11,9,9],
 '棉朵BloomBaby · ONB-2026-01 · 供应商准入结论登记表（15家，录入日2025-12-05）',
 notes=['口径说明：①准入等级按附件03 GR-01分级规则推导：不通过→C、材料不齐→D、有条件通过→B、全过→A；疑似关联供应商另按GR-06复核，法务未出具实控关系说明视同材料不齐→D；②有效期至=录入日+12个月（2026-12-05），C/D类不设有效期；③限制条款仅B类按触发环节填BZ代码；④审批单号APV-2026-001~015按录入顺序分配。'])
# Sheet2 准入状态台账更新
ws2 = wb.create_sheet('台账更新对照')
hdr2 = ['供应商编码','公司全称','当前状态','更新后状态','更新字段','更新值','生效日期']
data2 = []
for code, name, cat, sku in S:
    r = RESULTS[code]
    data2.append([code, name, '审核中', GRADE_CN[r['grade']], '准入状态/有效期至/限制条款',
                  f"{GRADE_CN[r['grade']]}；{('2026-12-05' if r['grade'] in ('A','B') else '—')}；{('、'.join(r['bz']) if r['bz'] else '—')}", BASE_DATE])
style_sheet(ws2, hdr2, data2, [10,26,10,16,26,50,11],
 '棉朵BloomBaby · 准入状态台账更新对照（15家状态流转）',
 notes=['说明：15家供应商准入状态由"审核中"更新为结论等级；C/D类另触发品类负责人审批流，D类进入30天补材料通道。'])
# Sheet3 分级统计与理由
ws3 = wb.create_sheet('分级统计与理由')
hdr3 = ['准入等级','家数','占比(分母15家)','供应商','判定依据']
data3 = []
grade_members = {g: [c for c,*_ in S if RESULTS[c]['grade']==g] for g in 'ABCD'}
for g in 'ABCD':
    members = grade_members[g]
    pct = f"{len(members)}/15={len(members)/15*100:.1f}%"
    if g=='A': basis='四环节全部通过'
    elif g=='B': basis='无不通过/材料不齐，含有条件通过环节（触发BZ条款）'
    elif g=='C': basis='任一环节不通过'
    else: basis='无不通过；任一环节材料不齐或GR-06实控关系说明缺失'
    names = '、'.join(members)
    data3.append([GRADE_CN[g], f'{len(members)}家', pct, names, basis])
data3 += [
 ['——各环节结论统计——','—','—','—','——'],
]
for st in STAGES:
    cnt = stage_cnt[st]
    data3.append([f'{st}结论分布', f"通过{cnt['pass']}家/有条件{cnt['cond']}家/不通过{cnt['fail']}家/材料不齐{cnt['pending']}家", '分母=15家', '—', '一家可多结论态不重复计数（每环节单结论）'])
data3 += [
 ['准入通过率(A+B)',f"{gc['A']+gc['B']}家",f"{gc['A']+gc['B']}/15={((gc['A']+gc['B'])/15*100):.1f}%",'—','可进入下单流程的供应商'],
 ['淘汰率(C)',f"{gc['C']}家",f"{gc['C']}/15={gc['C']/15*100:.1f}%",'—','含冷却期12个月'],
 ['挂起率(D)',f"{gc['D']}家",f"{gc['D']}/15={gc['D']/15*100:.1f}%",'—','30天补材料通道'],
]
style_sheet(ws3, hdr3, data3, [22,52,14,40,44],
 '棉朵BloomBaby · ONB-2026-01 · 准入分级统计与理由（分母=15家）',
 notes=['口径说明：①占比分母=15家建档供应商；②各环节结论按家计数，一家一环节仅一个结论态；③B类限制条款分布：BZ-01×1(SUP-022)、BZ-02×1(SUP-033)、BZ-03×1(SUP-026)、BZ-04×1(SUP-029)；SUP-024因GR-06说明缺失判D，其商务有条件触发的BZ-02不生效。'])
# Sheet4 C/D类明细
ws4 = wb.create_sheet('淘汰与挂起明细')
hdr4 = ['供应商编码','公司全称','准入等级','关键环节','环节结论','意见摘要','后续处理']
data4 = []
for code, name, cat, sku in S:
    r = RESULTS[code]
    if r['grade'] not in ('C','D'): continue
    if code in GR06_PRIMARY_D:
        data4.append([code, name, GRADE_CN[r['grade']], '法务审核', '材料不齐',
                      'GR-06疑似关联复核：与SUP-031同法定代表人，法务环节未出具实控关系说明，无法定级',
                      '挂起30天（至2026-01-04）补充实控关系说明，逾期降级C；品类负责人审批'])
        continue
    key_st = [st for st in STAGES if V[code][st][0] in ('fail','pending')][0]
    verdict = V[code][key_st]
    if r['grade']=='C':
        nxt = '淘汰，冷却期12个月不得重复申请同品类；品类负责人审批'
    else:
        nxt = '挂起30天（至2026-01-04）补材料，逾期降级C；品类负责人审批'
    data4.append([code, name, GRADE_CN[r['grade']], key_st, STAGE_VERDICTS[verdict[0]], verdict[1], nxt])
style_sheet(ws4, hdr4, data4, [10,26,12,10,12,60,44],
 '棉朵BloomBaby · C/D类供应商明细（4淘汰+3挂起）',
 notes=['说明：C类4家均因单一环节不通过淘汰；D类3家因材料不齐挂起（SUP-031资质报告在途、SUP-032样品破损重寄、SUP-024缺GR-06实控关系说明），补齐后重新送审。'])
wb.save(os.path.join(DEL, '供应商准入结论登记表.xlsx'))

# ---------- derived.json ----------
derived = dict(
    batch='ONB-2026-01', base_date=BASE_DATE, grace_days=GRACE_DAYS, valid_months=VALID_MONTHS,
    suppliers=[dict(code=c, name=n, cat=cat, sku=sku, grade=RESULTS[c]['grade'],
                    conds=RESULTS[c]['conds'], bz=RESULTS[c]['bz'],
                    stages={st: dict(verdict=V[c][st][0], verdict_cn=STAGE_VERDICTS[V[c][st][0]], opinion=V[c][st][1]) for st in STAGES})
               for c, n, cat, sku in S],
    grade_counts=dict(gc), stage_counts={k: dict(v) for k, v in stage_cnt.items()},
    bz_counts=dict(Counter(b for c,*_ in S for b in RESULTS[c]['bz'])),
    gr06_blocked=sorted(GR06_BLOCKED), gr06_primary_d=sorted(GR06_PRIMARY_D),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
