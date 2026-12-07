#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056312103898895 · 采购谈判与合同工作流/核验采购合同条款（B2）
场景：棉朵BloomBaby供应链中心，基准日2025-11-01。
2026年度续约与新增采购合同进入签署前核验环节：8份待签合同（CT-2026-01~08），
对照公司合同核验标准与CL-01~CL-10规则逐条核验，输出核验报告与签署建议。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_D = '2025-11-01'

# ============ 供应商档案（附件02） ============
# code, name, status, 资质, 历史纠纷, 备注
SUP = [
 ('SUP-01','康贝家居','合格','ISO9001/ISO14001/BSCI有效','0起','战略供应商，CM-90床垫独家'),
 ('SUP-02','绍兴恒达纺织','观察名单','ISO9001有效，OEKO-TEX已过期','2起','2024年预付款纠纷1起、账期异议1起'),
 ('SUP-03','佛山康贝家居','合格','ISO9001/BSCI有效','0起','康贝系子公司，童装/袜类'),
 ('SUP-04','泉州安瑞家居','合格','ISO9001有效','1起','2024年验收期争议（验收45天致库存积压）'),
 ('SUP-05','杭州绿源包装','合格','ISO9001/FSC有效','0起','彩盒/缓冲包装'),
 ('SUP-06','东莞精工电子','合格','ISO9001/UL有效','0起','加热器/电子件'),
 ('SUP-07','温州海川纺织','合格','ISO9001有效','0起','针织面料/成衣'),
 ('SUP-08','苏州锦程制品','黑名单','ISO9001已吊销','3起','2025-08检测报告造假列入黑名单，禁止新签'),
]
SUPD = {s[0]: s for s in SUP}

SKU_NAME = {
 'CM-90':'护脊婴儿床垫90×190','BS-4P':'婴儿床品4件套','MP-60':'隔尿床笠60×80',
 'NB-DB01':'纸尿裤日用NB','BB-1100':'双人折叠婴儿车','SC-250':'吸管杯250ml',
 'TK-100':'早教积木100pcs','BF-150':'防胀气奶瓶150ml',
}

# ============ 待核验合同（附件01） ============
# 字段：num,sup,sku,金额USD,签署日,预付%,OA天数,价格有效期月,调价上限%,调价通知天,
#       验收期天,默认验收,质保月,不良率考核(阈值%或None),逾期‰/天,上限%,质量违约%,
#       IP归属,保密年,排他月(0=无),排他对价,合规声明,争议解决,管辖,签署人,授权上限USD,生效条件,备注
CT = [
 ('CT-2026-01','SUP-01','CM-90',226000,'2025-11-05',0,60,12,5,30,
  15,'是',24,1.5,0.5,10,8,'我方所有',5,0,'—','有','杭州仲裁委员会仲裁','杭州',
  '采购总监',500000,'签署后5个工作日生效','2026框架续约，年量6,000件'),
 ('CT-2026-02','SUP-02','NB-DB01',86400,'2025-11-06',50,0,6,8,15,
  20,'是',12,None,0.3,5,3,'未约定',3,12,'年度返点2%','有','上海仲裁委员会仲裁','上海',
  '采购经理',100000,'签署即生效','面料年度框架，试用期观察名单供应商'),
 ('CT-2026-03','SUP-03','BB-1100',45000,'2025-11-07',20,45,12,5,30,
  10,'是',12,1.0,0.5,10,8,'我方所有',3,0,'—','有','杭州仲裁委员会仲裁','杭州',
  '采购经理',100000,'签署后3个工作日生效','双11婴儿车补货框架'),
 ('CT-2026-04','SUP-04','BS-4P',120000,'2025-11-08',0,60,12,5,30,
  45,'否',18,None,0.4,8,6,'共有',5,0,'—','有','厦门仲裁委员会仲裁','厦门',
  '采购总监',300000,'签署即生效','床品四件套圣诞季框架'),
 ('CT-2026-05','SUP-05','SC-250',28000,'2025-11-09',30,30,6,5,30,
  15,'是',12,1.0,0.5,10,8,'我方所有',3,0,'—','无','—','—',
  '采购专员',50000,'签署即生效','吸管杯包装耗材框架'),
 ('CT-2026-06','SUP-06','TK-100',158000,'2025-11-10',0,60,12,5,30,
  15,'是',24,1.5,0.5,10,8,'我方所有',5,24,'—','有','深圳仲裁委员会仲裁','深圳',
  '采购经理',100000,'签署后5个工作日生效','早教积木独家代理意向'),
 ('CT-2026-07','SUP-07','BF-150',92000,'2025-11-11',10,45,12,8,30,
  15,'是',12,1.0,0.5,10,8,'我方所有',3,0,'—','有','原告所在地法院管辖','温州',
  '采购经理',100000,'签署后3个工作日生效','奶瓶150ml年度框架'),
 ('CT-2026-08','SUP-08','MP-60',33500,'2025-11-12',20,30,12,5,30,
  15,'是',12,1.0,0.5,10,8,'我方所有',1,0,'—','有','苏州仲裁委员会仲裁','苏州',
  '采购专员',50000,'签署即生效','隔尿床笠补充框架（供应商已列黑名单）'),
]

# ============ 核验规则 CL-01~10（附件04） ============
RULES = [
 ['CL-01','必备条款完整性','付款与价格/交货与验收/质量保证/违约责任/知识产权/保密/争议解决/合规声明8项必备条款字段均不得为空；任一为空即判不通过','退回补正：补齐缺失条款'],
 ['CL-02','付款条款','预付比例≤30%；尾款账期≤OA60天；不得要求全款预付','退回补正：按公司标准账期条款重拟'],
 ['CL-03','价格条款','价格有效期≥6个月；调价上限≤5%；调价须提前≥30天书面通知','退回补正：调价上限压至5%以内并明确30天通知期'],
 ['CL-04','验收与质保','验收期≤30天或含默认验收条款；质保期≥12个月；不良率考核条款存在','退回补正：缩短验收期/增设默认验收/补充不良率考核'],
 ['CL-05','违约责任','逾期交付违约金≥0.5‰/天（上限≥5%货值）；质量违约金≥5%货值','退回补正：违约金比例与上限按标准条款补齐'],
 ['CL-06','知识产权与保密','IP归属须明确约定（我方所有/共有均可）；保密期≥3年','退回补正：补充IP归属条款或延长保密期'],
 ['CL-07','排他性条款','排他期≤12个月且须约定对价；无排他或合规排他即通过','退回补正：缩短排他期至12个月内并明确对价'],
 ['CL-08','合规与制裁','须含合规声明（反商业贿赂/反洗钱/数据安全承诺）','退回补正：增设合规声明条款'],
 ['CL-09','争议解决','争议解决条款须明确仲裁机构全称或法院全称；"协商解决""原告所在地法院"等模糊表述判不通过；条款为空由CL-01判定','退回补正：明确仲裁机构或我方所在地法院'],
 ['CL-10','签署权限与供应商状态','签署人授权金额上限≥合同金额；供应商状态≠黑名单','退回补正或升级审批：超权限须采购总监/总经理签批；黑名单供应商拒签'],
 ['OUT-1','核验范围','对附件01全部8份合同逐规则核验，输出逐合同×逐规则判定矩阵','—'],
 ['OUT-2','处置口径','任一CL规则不通过→该合同判"不通过"退回补正；全部通过→判"通过"可进入签署流程；供应商为黑名单者一律判"拒签"','—'],
]

# 必备条款字段级检查（CL-01）：附件03必备条款清单把8类条款映射到具体核验字段，
# 字段显示值为"—"/"无"/"未约定"/None 即视为缺失，任一为空即判不通过。
# 字段顺序：付款与价格(预付/尾款账期/价格有效期/调价上限/调价通知)、交货与验收(验收期/默认验收)、
# 质量保证(质保期/不良率考核阈值)、违约责任(逾期/上限/质量违约)、IP归属、保密期、
# 争议解决(方式/管辖地)、合规声明。
def _fv(c):
    return {
     '预付比例': '%s%%' % c[5],
     '尾款账期': ('OA%d天' % c[6]) if c[6] else '—',
     '价格有效期': '%s月' % c[7],
     '调价上限': '%s%%' % c[8],
     '调价通知天数': '%s天' % c[9],
     '验收期': '%s天' % c[10],
     '默认验收': c[11],
     '质保期': '%s月' % c[12],
     '不良率考核阈值': c[13] if c[13] is not None else '无',
     '逾期交付违约金': '%.1f‰/天' % c[14],
     '违约金上限': '%s%%' % c[15],
     '质量违约金': '%s%%' % c[16],
     'IP归属': c[17],
     '保密期': ('%s年' % c[18]) if c[18] else '—',
     '争议解决方式': c[22],
     '管辖地': c[23],
     '合规声明': c[21],
    }
REQ_FIELD_CHECK = [
 ('预付比例', lambda c: c[5] is not None),
 ('尾款账期', lambda c: bool(c[6])),
 ('价格有效期', lambda c: c[7] is not None),
 ('调价上限', lambda c: c[8] is not None),
 ('调价通知天数', lambda c: c[9] is not None),
 ('验收期', lambda c: c[10] is not None),
 ('默认验收', lambda c: c[11] not in (None, '')),
 ('质保期', lambda c: c[12] is not None),
 ('不良率考核阈值', lambda c: c[13] is not None),
 ('逾期交付违约金', lambda c: c[14] is not None),
 ('违约金上限', lambda c: c[15] is not None),
 ('质量违约金', lambda c: c[16] is not None),
 ('IP归属', lambda c: c[17] not in (None, '', '未约定')),
 ('保密期', lambda c: c[18] not in (None, '', 0, '—')),
 ('争议解决方式', lambda c: c[22] not in (None, '', '—')),
 ('管辖地', lambda c: c[23] not in (None, '', '—')),
 ('合规声明', lambda c: c[21] == '有'),
]

def eval_ct(c):
    """返回 fails: [(rule, clause, actual, expected, source)]"""
    num, sup, sku, amt, sdate, prepay, oa, pvalid, pcapp, pnote, acc_d, acc_def, warr, defect, od_p, od_cap, qual_pen, ip, conf, excl, excl_pay, comp, disp, jur, signer, auth, eff, memo = c
    s = SUPD[sup]
    fails = []
    # CL-01 必备条款完整性（字段级：附件03映射字段任一为空即判不通过）
    fv = _fv(c)
    missing = ['%s=%s' % (name, fv[name]) for name, chk in REQ_FIELD_CHECK if not chk(c)]
    if missing:
        fails.append(('CL-01', '必备条款', '、'.join(missing) + '等必备条款字段为空', '8项必备条款字段均不得为空', '附件03/04'))
    # CL-02 付款条款
    if prepay > 30 or (oa is not None and oa > 60):
        fails.append(('CL-02', '付款条款', '预付%d%%+OA%s天' % (prepay, oa if oa else '—'), '预付≤30%且账期≤OA60天', '附件04'))
    # CL-03 价格条款
    if pvalid < 6 or pcapp > 5 or pnote < 30:
        fails.append(('CL-03', '价格条款', '有效期%d月/调价上限%d%%/通知%d天' % (pvalid, pcapp, pnote), '有效期≥6月、调价≤5%、通知≥30天', '附件04'))
    # CL-04 验收与质保
    sub = []
    if acc_d > 30 and acc_def != '是':
        sub.append('验收期%d天且无默认验收条款' % acc_d)
    if warr < 12:
        sub.append('质保期%d个月<12个月' % warr)
    if defect is None:
        sub.append('无不良率考核条款')
    if sub:
        fails.append(('CL-04', '验收/质保', '；'.join(sub), '验收期≤30天或默认验收、质保≥12月、不良率考核存在', '附件04'))
    # CL-05 违约责任
    if od_p < 0.5 or od_cap < 5 or qual_pen < 5:
        fails.append(('CL-05', '违约责任', '逾期%.1f‰/天上限%d%%/质量违约%d%%' % (od_p, od_cap, qual_pen), '逾期≥0.5‰/天且上限≥5%、质量违约≥5%%', '附件04'))
    # CL-06 IP与保密
    sub = []
    if ip in (None, '', '未约定'):
        sub.append('IP归属未约定')
    if conf is not None and conf < 3:
        sub.append('保密期%d年<3年' % conf)
    if sub:
        fails.append(('CL-06', '知识产权/保密', '；'.join(sub), 'IP归属明确约定、保密期≥3年', '附件04'))
    # CL-07 排他性
    if excl > 12:
        fails.append(('CL-07', '排他条款', '排他期%d个月' % excl, '排他期≤12个月且须约定对价', '附件04'))
    elif excl > 0 and excl_pay in (None, '', '—'):
        fails.append(('CL-07', '排他条款', '排他期%d个月但无对价约定' % excl, '排他须约定对价', '附件04'))
    # CL-08 合规声明
    if comp != '有':
        fails.append(('CL-08', '合规声明', comp if comp else '缺失', '须含反商业贿赂/反洗钱/数据安全合规声明', '附件04'))
    # CL-09 争议解决（仅当条款非空时判定内容质量；为空由CL-01判定）
    if disp not in (None, '', '—'):
        vague = ('协商', '原告所在地', '被告所在地', '合同履行地')
        if any(v in disp for v in vague) or ('仲裁委员会' not in disp and '法院' not in disp and '仲裁' not in disp):
            fails.append(('CL-09', '争议解决', disp, '须明确仲裁机构全称或法院全称（如"杭州仲裁委员会仲裁"）', '附件04'))
    # CL-10 签署权限与供应商状态
    sub = []
    if amt > auth:
        sub.append('合同金额$%.0f>签署人授权上限$%.0f' % (amt, auth))
    if s[2] == '黑名单':
        sub.append('供应商%s为黑名单状态' % s[1])
    if sub:
        fails.append(('CL-10', '签署权限/供应商状态', '；'.join(sub), '授权上限≥合同金额且供应商状态≠黑名单', '附件02/04'))
    return fails

results = []
for c in CT:
    fails = eval_ct(c)
    # 黑名单供应商即使条款全过也判"拒签"
    if SUPD[c[1]][2] == '黑名单':
        verdict = '拒签'
    elif fails:
        verdict = '不通过'
    else:
        verdict = '通过'
    results.append(dict(ct=c, fails=fails, verdict=verdict))
    print(c[0], c[1], c[2], 'verdict=%s' % verdict, '| fails:', '; '.join('%s:%s' % (f[0], f[2]) for f in fails) or '无')

n_pass = sum(1 for r in results if r['verdict'] == '通过')
n_fail = sum(1 for r in results if r['verdict'] == '不通过')
n_rej = sum(1 for r in results if r['verdict'] == '拒签')
print('PASS %d / FAIL %d / REJECT %d' % (n_pass, n_fail, n_rej))
from collections import Counter
fc = Counter(f[0] for r in results for f in r['fails'])
print('FAIL_BY_RULE', dict(fc))
assert n_pass == 2 and n_fail == 5 and n_rej == 1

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
    ws.freeze_panes = ws.cell(4 if notes else 3, 1)

# ---------- 附件01 合同条款清单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合同条款清单'
hdr = ['合同编号','供应商编码','供应商名称','SKU','合同金额(USD)','币种','签署日期','预付比例(%)','尾款账期','价格有效期(月)','调价上限(%)','调价通知天数','验收期(天)','默认验收','质保期(月)','不良率考核阈值(%)','逾期交付违约金(‰/天)','违约金上限(%)','质量违约金(%)','IP归属','保密期','排他期(月)','排他对价','合规声明','争议解决方式','管辖地','签署人职务','授权金额上限(USD)','生效条件','备注']
data = []
for c in CT:
    num, sup, sku, amt, sdate, prepay, oa, pvalid, pcapp, pnote, acc_d, acc_def, warr, defect, od_p, od_cap, qual_pen, ip, conf, excl, excl_pay, comp, disp, jur, signer, auth, eff, memo = c
    data.append([num, sup, SUPD[sup][1], sku, amt, 'USD', sdate, prepay,
                 ('OA%d天' % oa) if oa else '—', pvalid, pcapp, pnote, acc_d, acc_def, warr,
                 defect if defect is not None else '无', od_p, od_cap, qual_pen, ip,
                 ('%s年' % conf) if conf else '—', excl if excl else '无', excl_pay, comp,
                 disp, jur, signer, auth, eff, memo])
style_sheet(ws, hdr, data, [12,11,16,9,13,6,11,11,11,12,11,12,10,9,9,14,16,11,12,11,8,10,10,16,26,9,10,14,16,30],
 '棉朵BloomBaby · 附件01 待核验采购合同条款清单（8份，CT-2026-01~08，基准日2025-11-01）',
 notes=['口径说明：①本批合同为2026年度续约/新增框架合同，处于签署前核验环节；②金额均为USD申报口径；③"尾款账期"为信用证/电汇账期描述，OA60天即验收合格后60天付款；④排他期=0表示无排他条款；⑤争议解决栏"—"表示该条款未填写。'])
wb.save(os.path.join(ATT, '附件01_待核验采购合同条款清单.xlsx'))

# ---------- 附件02 供应商档案 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '供应商档案'
hdr = ['供应商编码','供应商名称','供应商状态','资质证书','历史合同纠纷','备注']
data = [[s[0], s[1], s[2], s[3], s[4], s[5]] for s in SUP]
style_sheet(ws, hdr, data, [11,16,10,32,16,40],
 '棉朵BloomBaby · 附件02 供应商档案与资质状态（基准日2025-11-01）',
 notes=['口径说明：①供应商状态分为合格/观察名单/黑名单三级；②黑名单供应商禁止新签任何采购合同（CL-10）；③观察名单供应商可签但须附加风控措施；④历史合同纠纷含付款争议、验收争议、质量事故等。'])
wb.save(os.path.join(ATT, '附件02_供应商档案与资质状态.xlsx'))

# ---------- 附件03 公司合同核验标准 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '必备条款清单'
hdr = ['序号','必备条款','条款要素','核验字段（附件01列名）']
data = [
 [1,'付款与价格条款','预付比例、尾款账期、价格有效期、调价机制','预付比例/尾款账期/价格有效期/调价上限/调价通知天数'],
 [2,'交货与验收条款','交货期、验收期、验收标准、默认验收','验收期/默认验收'],
 [3,'质量保证条款','质保期、不良率考核阈值','质保期/不良率考核阈值'],
 [4,'违约责任条款','逾期交付违约金、质量违约金、上限','逾期交付违约金/违约金上限/质量违约金'],
 [5,'知识产权条款','IP归属（我方所有/共有/供应商所有须明确）','IP归属'],
 [6,'保密条款','保密范围与保密期限','保密期'],
 [7,'争议解决条款','仲裁机构全称或法院全称、管辖地','争议解决方式/管辖地'],
 [8,'合规声明条款','反商业贿赂/反洗钱/数据安全承诺','合规声明'],
]
style_sheet(ws, hdr, data, [6,20,52,40],
 '棉朵BloomBaby · 附件03 公司采购合同核验标准（2025-11-01版）· 必备条款清单',
 notes=['口径说明：①公司采购合同必须包含全部8项必备条款，缺失即判不通过（CL-01）；②"未约定""—""无"等空值视为条款缺失；③标准条款参考值详见"标准条款参考"工作表。'])
ws2 = wb.create_sheet('标准条款参考')
hdr2 = ['条款类别','标准值','说明']
data2 = [
 ['付款','预付≤30%；尾款≤OA60天','超60天须财务总监审批'],
 ['价格','有效期≥6个月；调价≤5%；提前30天书面通知','原材料大幅波动可另行评审'],
 ['验收','验收期≤30天；逾期未提出异议视为验收合格','默认验收条款为必备'],
 ['质保','质保期≥12个月；不良率考核阈值≤2%','婴童品建议质保18~24个月'],
 ['违约','逾期≥0.5‰/天上限≥5%；质量违约≥5%货值','连续逾期超30天可解约'],
 ['IP与保密','IP归属我方所有或共有；保密期≥3年','ODM/贴牌合同须明确我方品牌IP'],
 ['排他','排他期≤12个月且须约定对价','无对价排他条款一律判不通过'],
 ['合规','含反商业贿赂/反洗钱/数据安全声明','涉欧合同须含GDPR数据条款'],
 ['争议解决','杭州仲裁委员会仲裁或我方所在地法院','模糊表述（协商解决/原告所在地）判不通过'],
 ['签署权限','采购专员≤$50k/采购经理≤$100k/采购总监≤$300k/总经理>$300k','超权限须逐级升级签批'],
]
style_sheet(ws2, hdr2, data2, [14,52,50],
 '棉朵BloomBaby · 附件03 公司采购合同核验标准 · 标准条款参考值',
 notes=['口径说明：①本表为公司合同审查参考基准，CL-01~CL-10规则（附件04）为判定依据；②签署权限分级与金额匹配（CL-10）；③黑名单供应商禁止新签。'])
wb.save(os.path.join(ATT, '附件03_公司合同核验标准与必备条款.xlsx'))

# ---------- 附件04 核验规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号','核验项','判定条件','不通过处置']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10,18,80,40],
 '棉朵BloomBaby · 附件04 采购合同条款核验规则（CL-01~CL-10，2025-11-01版）',
 notes=['判定口径：①每条规则独立判定，一份合同可命中多条规则；②CL-09仅在争议解决条款非空时判定内容质量，为空由CL-01判定避免重复计数；③CL-10含供应商状态校验，黑名单供应商合同一律判"拒签"（即使条款全过）；④本批合同金额均为USD，签署权限按附件03分级。'])
wb.save(os.path.join(ATT, '附件04_合同条款核验规则.xlsx'))

# ---------- 附件05 历史合同与风险事件 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '历史风险事件'
hdr = ['供应商编码','供应商名称','事件日期','事件类型','事件描述','对本次合同的提示']
data = [
 ['SUP-02','绍兴恒达纺织','2024-03','付款纠纷','2024年框架合同要求50%预付，验收后账期异议，曾发生预付款资金占用争议','本次合同仍含50%预付+调价8%，历史风险重演概率高，建议退回重拟'],
 ['SUP-02','绍兴恒达纺织','2024-09','账期异议','质疑我方验收标准与账期条款不符','账期条款须按标准OA条款书面确认'],
 ['SUP-04','泉州安瑞家居','2024-11','验收争议','上一版合同验收期45天无默认验收条款，验收周期过长致库存积压','本次合同仍含45天验收期，历史问题未整改'],
 ['SUP-08','苏州锦程制品','2025-08','质量事故','第三方检测机构出具虚假检测报告，婴童品安全指标造假','已列入黑名单并吊销资质，禁止新签'],
 ['SUP-08','苏州锦程制品','2025-09','合同纠纷','因质量事故引发退货索赔纠纷，仲裁中','黑名单状态持续有效，任何新合同均应拒签'],
 ['SUP-01','康贝家居','2023-2025','—','连续三年框架合作，0起合同纠纷','战略供应商，条款谈判空间大'],
 ['SUP-06','东莞精工电子','2025-06','排他条款异议','曾试图在辅料合同中加入12个月排他条款','本次排他期24个月无对价，超标准上限'],
]
style_sheet(ws, hdr, data, [11,16,11,13,58,50],
 '棉朵BloomBaby · 附件05 历史合同与风险事件（截至2025-11-01）',
 notes=['口径说明：①本表为合同核验的辅助证据，历史风险提示不直接构成判定规则；②判定仍以附件04 CL-01~CL-10为准；③黑名单/观察名单状态以附件02为准。'])
ws2 = wb.create_sheet('历史合同对照')
hdr2 = ['供应商编码','供应商名称','上版合同号','上版合同到期日','本次合同编号','条款变化提示']
data2 = [
 ['SUP-01','康贝家居','CT-KB-2025-006','2026-06-30','CT-2026-01','同等条款续约，账期OA60天维持'],
 ['SUP-02','绍兴恒达纺织','CT-XD-2024-002','2025-12-31','CT-2026-02','预付比例维持50%未整改，调价上限由6%升至8%'],
 ['SUP-03','佛山康贝家居','—','—','CT-2026-03','新增合同，无历史对照'],
 ['SUP-04','泉州安瑞家居','CT-QR-2024-005','2026-03-31','CT-2026-04','验收期维持45天，2024年争议问题未整改'],
 ['SUP-05','杭州绿源包装','CT-LY-2025-001','2026-01-31','CT-2026-05','新增耗材框架合同'],
 ['SUP-06','东莞精工电子','—','—','CT-2026-06','新增代理意向合同，排他条款为新增风险点'],
 ['SUP-07','温州海川纺织','CT-WH-2024-003','2025-12-31','CT-2026-07','调价上限由5%升至8%，争议解决条款模糊化'],
 ['SUP-08','苏州锦程制品','—','—','CT-2026-08','黑名单供应商，历史合同已终止'],
]
style_sheet(ws2, hdr2, data2, [11,16,16,14,12,52],
 '棉朵BloomBaby · 附件05 历史合同对照（上版→本次）',
 notes=['口径说明：①"—"表示无上版框架合同或已终止；②条款变化提示为辅助分析，判定以附件04规则为准。'])
wb.save(os.path.join(ATT, '附件05_历史合同与风险事件.xlsx'))

# ---------- deliverable ----------
rule_ids = [r[0] for r in RULES if r[0].startswith('CL')]
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '核验总表'
hdr = ['合同编号','供应商','SKU','合同金额(USD)','签署日期','不通过规则数','违规条款','总判定','签署建议']
suggest_map = {'通过':'可签署','不通过':'退回补正后复审','拒签':'拒签（黑名单供应商）'}
data = []
for r in results:
    c = r['ct']
    rules_hit = sorted(set(f[0] for f in r['fails']))
    clauses = '、'.join(sorted(set(f[1] for f in r['fails']))) if r['fails'] else '—'
    data.append([c[0], SUPD[c[1]][1], c[2], c[3], c[4], len(r['fails']), clauses, r['verdict'], suggest_map[r['verdict']]])
style_sheet(ws, hdr, data, [12,16,9,13,11,12,30,9,20],
 '棉朵BloomBaby · 采购合同条款核验报告（基准日%s）· 核验总表' % BASE_D,
 notes=['口径说明：①总判定=不通过当且仅当命中至少一条CL规则；②供应商为黑名单者无论条款判定结果一律"拒签"；③签署建议：通过=可进入签署流程，不通过=退回供应商补正后复审，拒签=终止本次合同。'])
ws2 = wb.create_sheet('违规条款明细')
hdr2 = ['合同编号','供应商','SKU','规则编号','违规条款','合同申报值','标准要求','判定依据','处置建议']
fix_map = {
 'CL-01':'补齐缺失的必备条款',
 'CL-02':'预付≤30%、账期≤OA60天',
 'CL-03':'调价上限≤5%、通知≥30天、有效期≥6月',
 'CL-04':'验收期≤30天或默认验收、质保≥12月、不良率考核存在',
 'CL-05':'逾期≥0.5‰/天且上限≥5%、质量违约≥5%',
 'CL-06':'IP归属明确约定、保密期≥3年',
 'CL-07':'排他期≤12个月且约定对价',
 'CL-08':'增设合规声明条款',
 'CL-09':'明确仲裁机构全称或法院全称',
 'CL-10':'升级签批或更换供应商',
}
data2 = []
for r in results:
    c = r['ct']
    for f in r['fails']:
        data2.append([c[0], SUPD[c[1]][1], c[2], f[0], f[1], str(f[2]), f[3], f[4], fix_map.get(f[0], '按规则更正')])
style_sheet(ws2, hdr2, data2, [12,16,9,9,14,44,44,10,26],
 '棉朵BloomBaby · 合同条款核验违规明细（%d项）' % len(data2),
 notes=['口径说明：①一份合同可命中多条规则，逐条列示；②"合同申报值"列为附件01原文摘录；③"标准要求"列为附件04规则判定条件；④处置建议对应OUT-2口径。'])
ws3 = wb.create_sheet('签署建议汇总')
hdr3 = ['签署建议','合同编号','供应商','合同金额(USD)','理由']
sug_reason = {
 '通过':'全部CL-01~CL-10规则通过，条款符合公司标准，可进入签署流程',
 '不通过':'命中规则需退回补正，补正后重新核验方可签署',
 '拒签':'供应商为黑名单状态，禁止新签任何采购合同',
}
data3 = []
for r in results:
    c = r['ct']
    if r['verdict'] == '通过':
        reason = '全部规则通过'
    elif r['verdict'] == '拒签':
        reason = '黑名单供应商（%s）' % SUPD[c[1]][4]
    else:
        reason = '命中%s：%s' % ('、'.join(sorted(set(f[0] for f in r['fails']))), '、'.join(sorted(set(f[1] for f in r['fails']))))
    data3.append([suggest_map[r['verdict']], c[0], SUPD[c[1]][1], c[3], reason])
style_sheet(ws3, hdr3, data3, [16,12,16,13,70],
 '棉朵BloomBaby · 合同条款核验签署建议汇总（基准日%s）' % BASE_D,
 notes=['口径说明：①签署建议三档：可签署/退回补正后复审/拒签；②金额合计仅统计"可签署"档合同；③黑名单供应商合同金额不计入可签署规模。'])
# 统计行
tot_pass_amt = sum(r['ct'][3] for r in results if r['verdict'] == '通过')
tot_all_amt = sum(r['ct'][3] for r in results)
r_sum = len(data2)
ws3.cell(len(data3) + 5, 1, '统计：可签署%d份/$%s；退回补正%d份；拒签%d份；违规条款合计%d项；本批合同总金额$%s' % (
    n_pass, format(tot_pass_amt, ','), n_fail, n_rej, r_sum, format(tot_all_amt, ','))).font = Font(bold=True, size=10)
wb.save(os.path.join(DEL, '采购合同条款核验报告.xlsx'))

# ---------- derived.json ----------
def ser(r):
    c = r['ct']
    return dict(num=c[0], sup=c[1], sup_name=SUPD[c[1]][1], sup_status=SUPD[c[1]][2],
                sku=c[2], amt=c[3], sdate=c[4], prepay=c[5], oa=c[6], pvalid=c[7],
                pcapp=c[8], pnote=c[9], acc_d=c[10], acc_def=c[11], warr=c[12],
                defect=c[13], od_p=c[14], od_cap=c[15], qual_pen=c[16], ip=c[17],
                conf=c[18], excl=c[19], excl_pay=c[20], comp=c[21], disp=c[22], jur=c[23],
                signer=c[24], auth=c[25], eff=c[26], memo=c[27],
                verdict=r['verdict'], fails=[[f[0], f[1], str(f[2]), f[3], f[4]] for f in r['fails']])
json.dump(dict(base=BASE_D, contracts=[ser(r) for r in results],
               suppliers=[dict(code=s[0], name=s[1], status=s[2], cert=s[3], disputes=s[4], note=s[5]) for s in SUP],
               summary=dict(total=len(results), n_pass=n_pass, n_fail=n_fail, n_rej=n_rej,
                            fail_by_rule=dict(fc), fail_items=r_sum)),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
