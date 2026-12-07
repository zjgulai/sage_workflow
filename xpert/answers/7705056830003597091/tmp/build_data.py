#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056830003597091 · 销售订单与回款工作流/跟踪客户应收款项
场景：2025-11-01 财务共享中心，双11大促前完成B2B客户应收账款账龄与催收跟踪。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date, timedelta

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave17'))
import wave17_master as M

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = M.build(); CUST = D['cust']; INVOICES = D['invoices']
ASOF = date(2025, 11, 1)
BUCKETS = ['未到期', '逾期1-30天', '逾期31-60天', '逾期61-90天', '逾期>90天']

def outstanding(inv):
    return round(inv['amount'] - inv['paid'], 2)

def outstanding_usd(inv):
    return M.ccy_to_usd(outstanding(inv), inv['ccy'])

def bucket_of(inv):
    st = M.ar_status_at(inv, ASOF)
    if st == '已结清': return '已结清'
    if st == '争议冻结': return '争议冻结'
    return M.aging_bucket(inv, ASOF)

def days_overdue(inv):
    dd = (ASOF - date.fromisoformat(inv['due_date'])).days
    return dd if dd > 0 else 0

# ---------- 逐发票账龄底表 ----------
INV_ROWS = []
for inv in INVOICES:
    b = bucket_of(inv); st = M.ar_status_at(inv, ASOF)
    if st == '已结清': continue
    INV_ROWS.append(dict(inv=inv, bucket=b, outstanding=outstanding(inv),
                         outstanding_usd=outstanding_usd(inv),
                         days_over=days_overdue(inv), partial=(0 < inv['paid'] < inv['amount'])))

# ---------- 客户级汇总 ----------
CUST_SUM = []
for c in D['customers']:
    cid = c[0]
    rows = [r for r in INV_ROWS if r['inv']['cust_id'] == cid]
    if not rows: continue
    bsum = {b: 0.0 for b in BUCKETS + ['争议冻结']}
    n_over = 0; oldest = 0; over_usd = 0.0; dispute_usd = 0.0
    for r in rows:
        if r['bucket'] == '争议冻结':
            dispute_usd += r['outstanding_usd']; continue
        bsum[r['bucket']] += r['outstanding_usd']
        if r['days_over'] > 0:
            n_over += 1; over_usd += r['outstanding_usd']; oldest = max(oldest, r['days_over'])
    total_usd = sum(r['outstanding_usd'] for r in rows)
    CUST_SUM.append(dict(cust=c, rows=rows, bsum=bsum, n_over=n_over, oldest=oldest,
                         over_usd=over_usd, dispute_usd=dispute_usd, total_usd=total_usd))

# ---------- DSO ----------
W0 = ASOF - timedelta(days=89)   # 近90天窗口起点 2025-08-04
def is_credit_sale(inv):
    c = CUST[inv['cust_id']]
    return c[6] != 0 and W0 <= date.fromisoformat(inv['inv_date']) <= ASOF
credit_sales_90d = sum(M.ccy_to_usd(i['amount'], i['ccy']) for i in INVOICES if is_credit_sale(i))
total_ar_usd = sum(r['outstanding_usd'] for r in INV_ROWS)
dso = total_ar_usd / (credit_sales_90d / 90.0)

# ---------- 催收优先级评分 AR-06 ----------
def amt_band(u):
    if u < 10000: return 5
    if u < 50000: return 15
    if u < 200000: return 25
    return 35
def score_of(cs):
    if cs['n_over'] == 0: return None
    s1 = min(cs['oldest'] / 90.0, 1.0) * 30
    s2 = amt_band(cs['over_usd'])
    s3 = {'A': 15, 'B': 10, 'C': 5}[cs['cust'][5]]
    return int(s1 + s2 + s3 + 0.5)
def level_of(sc):
    if sc is None: return '—'
    if sc >= 60: return '高'
    if sc >= 40: return '中'
    return '低'
for cs in CUST_SUM:
    cs['score'] = score_of(cs); cs['level'] = level_of(cs['score'])

# ---------- xlsx 样式 ----------
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None, freeze=4):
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
    ws.freeze_panes = ws.cell(freeze, 1)

# ---------- 附件01 客户主数据与账期档案 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
hdr = ['客户编码','客户名称','国家','区域','币种','客户等级','账期','授信额度USD','价格表','客户状态','销售/客户经理','财务联系人']
contacts = {'C-NA01':'ap@sunnyNest.example','C-NA02':'finance@megatot.example','C-NA03':'billing@littlesprout.example',
            'C-NA04':'ap@totworld.example','C-NA05':'finance@brightbegin.example','C-EU01':'buchhaltung@babywelt.example',
            'C-EU02':'accounts@tinytots.example','C-EU03':'finance@miamia.example','C-EU04':'amministrazione@bambinocasa.example',
            'C-MX01':'pagos@pequemundo.example'}
data = [[c[0], c[1], c[2], c[3], c[4], c[5], M.terms_label(c), c[7], c[8], c[11], c[12], contacts[c[0]]] for c in D['customers']]
style_sheet(ws, hdr, data, [10,20,6,6,6,8,9,12,14,10,10,32],
 '棉朵BloomBaby · 附件01 B2B客户主数据与账期档案（2025-11-01）',
 notes=['口径说明：①账期=发票到期日−开票日（预付客户账期=开票前到账，不产生赊销应收）；②客户等级A/B/C用于催收优先级评分（AR-06）；③客户状态=信用冻结的客户应收仍计入账龄但催收动作升级财务经理审批；④币种为客户结算币种，应收分析统一折USD（口径见附件05）。'])
wb.save(os.path.join(ATT, '附件01_B2B客户主数据与账期档案.xlsx'))

# ---------- 附件02 应收账款台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '应收账款台账'
hdr = ['发票号','客户编码','关联SO','开票日期','账期','到期日','币种','发票金额','已回款金额','回款日期','账龄状态','争议标记','备注']
data = []
for inv in INVOICES:
    cust = CUST[inv['cust_id']]
    data.append([inv['inv_no'], inv['cust_id'], inv['so_ref'], inv['inv_date'], M.terms_label(cust),
                 inv['due_date'], inv['ccy'], inv['amount'], inv['paid'], inv['pay_date'] or '—',
                 inv['status'], inv['dispute'], inv['note'] or '—'])
style_sheet(ws, hdr, data, [13,10,13,11,9,11,6,12,12,11,14,8,30],
 f'棉朵BloomBaby · 附件02 应收账款台账（2025-06-01~2025-10-28开票，共{len(INVOICES)}张）',
 notes=['口径说明：①账龄状态为2025-11-01快照；②部分回款发票的未结清余额=发票金额−已回款；③争议标记=是的发票进入争议冻结流程，不参与催收评分（AR-03）；④预付客户发票开票前已结清，仅作销售记录留痕。'])
wb.save(os.path.join(ATT, '附件02_应收账款台账.xlsx'))

# ---------- 附件03 回款流水 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '回款流水'
hdr = ['回款编号','到账日期','客户编码','币种','回款金额','关联发票号','付款方式','备注']
data = []; n = 0
for inv in sorted([i for i in INVOICES if i['paid'] > 0], key=lambda x: x['pay_date'] or ''):
    n += 1
    method = '电汇' if inv['ccy'] in ('USD','EUR','GBP') else '电汇/SPEI'
    note = '预付到账' if CUST[inv['cust_id']][6] == 0 else ('部分回款' if inv['paid'] < inv['amount'] else '')
    data.append([f'PAY-2025-{n:04d}', inv['pay_date'], inv['cust_id'], inv['ccy'], inv['paid'],
                 inv['inv_no'], method, note or '—'])
style_sheet(ws, hdr, data, [13,11,10,6,12,13,12,12],
 f'棉朵BloomBaby · 附件03 回款流水（截至2025-11-01共{n}笔）',
 notes=['口径说明：①回款流水与附件02台账按关联发票号核对，预付客户回款日期早于开票日；②部分回款发票仅记录已到账部分，未到账余额仍挂账；③本表不含未匹配的银行流水异常项。'])
wb.save(os.path.join(ATT, '附件03_回款流水.xlsx'))

# ---------- 附件04 账龄与催收规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '账龄与催收规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['AR-01','账龄分桶','以发票到期日距基准日2025-11-01的天数分桶：未到期(到期日≥基准日)/逾期1-30天/31-60天/61-90天/>90天；已结清发票不计入应收','桶内金额=各发票未结清余额折USD合计'],
 ['AR-02','币种折算','统一折USD：EUR×7.80÷7.10、MXN×0.41÷7.10、GBP×1.27、USD×1；汇率锚点=2025-10均值','授信与汇总统一USD口径'],
 ['AR-03','争议冻结','争议标记=是且未结清的发票单列"争议冻结"，不计入账龄桶与催收评分金额；争议解决后按剩余账龄重新归类','Miamia EUR18,400大额票为典型'],
 ['AR-04','部分回款','未结清余额=发票金额−已回款金额；部分回款按未结清余额计入对应账龄桶，并标注"部分回款"','PequeMundo MXN发票已回款50%'],
 ['AR-05','DSO口径','DSO=期末应收未清余额USD合计(未到期+逾期各桶+部分回款+争议冻结)÷(近90天赊销额USD÷90)；近90天=2025-08-04~2025-11-01；赊销=非预付客户（Net30/45/60）在此期间开票的发票金额USD合计（不论是否已回款）','保留1位小数'],
 ['AR-06','催收优先级评分','仅对有逾期未清余额(不含争议冻结)的客户评分：评分=min(最老逾期天数÷90,1)×30 + 金额档分 + 等级分。金额档：逾期未清余额USD<1万→5、1~5万→15、5~20万→25、≥20万→35；等级分：A→15、B→10、C→5。≥60高(电话+书面催告,7日跟进)、40~59中(书面催告,14日跟进)、<40低(常规对账)；无逾期不评级','四舍五入取整'],
 ['AR-07','承诺回款跟踪','客户承诺回款日期在备注中标注的，纳入跟进清单并在承诺日后3个工作日复核；逾期未到账升级一档','PequeMundo承诺2025-11-15补齐'],
]
style_sheet(ws, hdr, rules, [10,16,95,40],
 '棉朵BloomBaby · 附件04 应收账款账龄与催收规则 AR-01~07',
 notes=['说明：①账龄分析对象=截至2025-11-01未结清发票；②争议冻结与部分回款按AR-03/04单列；③催收评分仅覆盖逾期应收，未到期应收正常跟进不评级。'])
ws2 = wb.create_sheet('账龄桶定义')
hdr2 = ['账龄桶','定义','适用']
data2 = [
 ['未到期','到期日≥2025-11-01','正常信用期内'],
 ['逾期1-30天','到期日后1~30天','电话/邮件提醒'],
 ['逾期31-60天','到期日后31~60天','书面催告'],
 ['逾期61-90天','到期日后61~90天','升级催收+暂停新单授信评估'],
 ['逾期>90天','到期日后>90天','坏账风险评估+法务评估'],
 ['争议冻结','争议标记=是且未结清','暂停催收，待争议解决'],
]
style_sheet(ws2, hdr2, data2, [14,40,40], '棉朵BloomBaby · 账龄桶定义与动作建议')
wb.save(os.path.join(ATT, '附件04_应收账款账龄与催收规则.xlsx'))

# ---------- 附件05 汇率与期间口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '汇率与期间口径'
hdr = ['项目','数值','口径']
data = [
 ['USD/CNY','7.10','2025-10均值'], ['EUR/CNY','7.80','2025-10均值'], ['MXN/CNY','0.41','2025-10均值'], ['GBP/USD','1.27','固定折算'],
 ['应收折USD','EUR×7.80÷7.10；MXN×0.41÷7.10；GBP×1.27；USD×1','AR-02'],
 ['分析基准日','2025-11-01','双11首日，月结前'],
 ['近90天窗口','2025-08-04~2025-11-01','DSO赊销口径（AR-05）'],
 ['预付客户','TotWorld Outlet(C-NA04)','账期=预付，不计入赊销与DSO分母'],
]
style_sheet(ws, hdr, data, [18,50,50], '棉朵BloomBaby · 附件05 汇率与期间口径')
wb.save(os.path.join(ATT, '附件05_汇率与期间口径.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '客户账龄汇总'
hdr = ['客户编码','客户名称','币种','等级','应收未清USD','未到期','逾期1-30天','逾期31-60天','逾期61-90天','逾期>90天','争议冻结USD','逾期笔数','最老逾期天数']
data = []
for cs in sorted(CUST_SUM, key=lambda x: -x['total_usd']):
    c = cs['cust']; b = cs['bsum']
    data.append([c[0], c[1], c[4], c[5], round(cs['total_usd'],2),
                 round(b.get('未到期',0),2), round(b.get('逾期1-30天',0),2), round(b.get('逾期31-60天',0),2),
                 round(b.get('逾期61-90天',0),2), round(b.get('逾期>90天',0),2), round(cs['dispute_usd'],2),
                 cs['n_over'], cs['oldest'] if cs['n_over'] else '—'])
tot = [sum(cs['bsum'].get(b,0) for cs in CUST_SUM) for b in BUCKETS]
data.append(['合计','—','—','—', round(total_ar_usd,2)] + [round(x,2) for x in tot] +
            [round(sum(cs['dispute_usd'] for cs in CUST_SUM),2),
             sum(cs['n_over'] for cs in CUST_SUM), '—'])
style_sheet(ws, hdr, data, [10,20,6,6,13,11,11,12,12,11,13,8,12],
 '棉朵BloomBaby · 客户应收账款账龄汇总（基准日2025-11-01，金额USD）',
 notes=['口径：应收未清=发票金额−已回款折USD；争议冻结单列不计入账龄桶；逾期笔数/最老逾期天数不含争议冻结发票；合计行占比见"DSO与汇总指标"页。'], freeze=4)

ws = wb.create_sheet('发票级账龄明细')
hdr = ['发票号','客户','关联SO','开票日期','到期日','币种','发票金额','已回款','未结清余额','余额USD','账龄桶','逾期天数','争议','备注']
data = []
for r in sorted(INV_ROWS, key=lambda x: (x['inv']['cust_id'], x['inv']['due_date'])):
    inv = r['inv']; c = CUST[inv['cust_id']]
    data.append([inv['inv_no'], c[1], inv['so_ref'], inv['inv_date'], inv['due_date'], inv['ccy'],
                 inv['amount'], inv['paid'], r['outstanding'], round(r['outstanding_usd'],2),
                 r['bucket'], r['days_over'] if r['days_over']>0 else '—', inv['dispute'],
                 ('部分回款；' if r['partial'] else '') + (inv['note'] or '—')])
style_sheet(ws, hdr, data, [13,18,13,11,11,6,11,10,11,11,12,9,6,34],
 '棉朵BloomBaby · 发票级账龄明细（未结清发票全量）', freeze=4)

ws = wb.create_sheet('催收优先级清单')
hdr = ['优先级','客户','逾期未清USD','最老逾期天数','评分构成','催收动作','跟进计划']
data = []
order = {'高':0,'中':1,'低':2}
for cs in sorted([x for x in CUST_SUM if x['score'] is not None], key=lambda x:(order[x['level']],-x['score'])):
    c = cs['cust']
    s1 = min(cs['oldest']/90.0,1.0)*30; s2 = amt_band(cs['over_usd']); s3 = {'A':15,'B':10,'C':5}[c[5]]
    act = {'高':'电话+书面催告，暂停新单授信评估','中':'书面催告+对账单','低':'常规月度对账提醒'}[cs['level']]
    fu = {'高':'7日跟进','中':'14日跟进','低':'下次月结跟进'}[cs['level']]
    data.append([cs['level'], f"{c[0]} {c[1]}", round(cs['over_usd'],2), cs['oldest'],
                 f"天数{s1:.1f}+金额{s2}+等级{s3}={cs['score']}", act, fu])
data.append(['—','无逾期客户（正常跟进）','—','—','—','常规账期管理','按账期节点对账'])
style_sheet(ws, hdr, data, [8,24,14,12,26,40,14],
 '棉朵BloomBaby · 催收优先级清单（AR-06评分）',
 notes=['说明：评分=天数分(≤30)+金额档分(≤35)+等级分(≤15)，争议冻结发票不计入评分金额；无逾期未清余额的客户不评级。'])

ws = wb.create_sheet('DSO与汇总指标')
bucket_tot = {b: sum(r['outstanding_usd'] for r in INV_ROWS if r['bucket']==b) for b in BUCKETS}
bucket_tot['争议冻结'] = sum(r['outstanding_usd'] for r in INV_ROWS if r['bucket']=='争议冻结')
bucket_n = {b: sum(1 for r in INV_ROWS if r['bucket']==b) for b in BUCKETS}
bucket_n['争议冻结'] = sum(1 for r in INV_ROWS if r['bucket']=='争议冻结')
rows = [
 ['指标','数值','口径/分母'],
 ['期末应收未清余额USD', round(total_ar_usd,2), '分母=未结清发票28张'],
 ['其中：未到期', round(bucket_tot['未到期'],2), f"{bucket_n['未到期']}张"],
 ['其中：逾期1-30天', round(bucket_tot['逾期1-30天'],2), f"{bucket_n['逾期1-30天']}张"],
 ['其中：逾期31-60天', round(bucket_tot['逾期31-60天'],2), f"{bucket_n['逾期31-60天']}张"],
 ['其中：逾期61-90天', round(bucket_tot['逾期61-90天'],2), f"{bucket_n['逾期61-90天']}张"],
 ['其中：逾期>90天', round(bucket_tot['逾期>90天'],2), f"{bucket_n['逾期>90天']}张"],
 ['其中：争议冻结', round(bucket_tot['争议冻结'],2), f"{bucket_n.get('争议冻结',0)}张"],
 ['逾期应收占比', f"{sum(bucket_tot[b] for b in BUCKETS[1:])/total_ar_usd*100:.1f}%", '分子=逾期各桶合计，分母=期末应收未清余额'],
 ['近90天赊销额USD', round(credit_sales_90d,2), '2025-08-04~11-01非预付客户开票金额'],
 ['DSO(天)', round(dso,1), '应收未清÷(近90天赊销÷90)，AR-05'],
 ['催收评级分布', '高%d/中%d/低%d/不评级%d' % (sum(1 for c in CUST_SUM if c['level']=='高'),sum(1 for c in CUST_SUM if c['level']=='中'),sum(1 for c in CUST_SUM if c['level']=='低'),sum(1 for c in CUST_SUM if c['score'] is None)), '分母=有未清应收客户9家'],
 ['承诺回款跟进', 'PequeMundo SA承诺2025-11-15补齐MXN未结清余额', 'AR-07，逾期未到账升级一档'],
]
style_sheet(ws, ['指标','数值','口径/分母'], rows, [26,44,60],
 '棉朵BloomBaby · DSO与汇总指标（基准日2025-11-01）')

ws = wb.create_sheet('口径说明')
notes = [
 '1. 分析基准日2025-11-01；应收对象=截至当日未结清发票（已结清38张不计入）。',
 '2. 账龄分桶按到期日距基准日天数（AR-01）；争议冻结单列不计入账龄桶与催收评分（AR-03）。',
 '3. 金额统一折USD：EUR×7.80÷7.10、MXN×0.41÷7.10、GBP×1.27（AR-02/附件05）。',
 '4. 部分回款按未结清余额计入对应账龄桶（AR-04）；PequeMundo MXN票已回款50%并承诺2025-11-15补齐。',
 '5. DSO=期末应收未清USD÷(近90天赊销USD÷90)；赊销=非预付客户2025-08-04~11-01开票金额（AR-05）。',
 '6. 催收评分=天数分+金额档分+等级分（AR-06），仅对逾期未清余额客户评分；无逾期不评级。',
 '7. Miamia Parent账户已冻结，其逾期>90天争议票建议法务评估坏账计提；TotWorld预付客户无赊销应收。',
]
for i, n in enumerate(notes, 1):
    ws.cell(i, 1, n).alignment = WRAP
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '客户应收账款账龄与催收跟踪表.xlsx'))

# ---------- derived.json ----------
json.dump(dict(
    cust_sum=[dict(cust=cs['cust'][0], cname=cs['cust'][1], ccy=cs['cust'][4], tier=cs['cust'][5],
                   total_usd=round(cs['total_usd'],2), over_usd=round(cs['over_usd'],2),
                   dispute_usd=round(cs['dispute_usd'],2), oldest=cs['oldest'], n_over=cs['n_over'],
                   score=cs['score'], level=cs['level'],
                   bsum={k: round(v,2) for k,v in cs['bsum'].items()}) for cs in CUST_SUM],
    inv_rows=[dict(inv_no=r['inv']['inv_no'], cust=r['inv']['cust_id'], bucket=r['bucket'],
                   outstanding=r['outstanding'], outstanding_usd=round(r['outstanding_usd'],2),
                   days_over=r['days_over'], partial=r['partial'], dispute=r['inv']['dispute'])
              for r in INV_ROWS],
    total_ar_usd=round(total_ar_usd,2), credit_sales_90d=round(credit_sales_90d,2), dso=round(dso,1),
    bucket_tot={k: round(v,2) for k,v in bucket_tot.items()}, bucket_n=bucket_n,
    n_open=len(INV_ROWS), n_paid=sum(1 for i in INVOICES if i['paid']>0)),
    open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('done. open invoices:', len(INV_ROWS), 'total AR USD:', round(total_ar_usd,2), 'DSO:', round(dso,1))
for cs in CUST_SUM:
    print(cs['cust'][0], cs['cust'][1], 'total', round(cs['total_usd']), 'over', round(cs['over_usd']),
          'oldest', cs['oldest'], 'score', cs['score'], cs['level'])
