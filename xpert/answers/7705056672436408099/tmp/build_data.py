#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056672436408099 · 销售订单与回款工作流/核验销售订单条件
场景：2025-10-31 海外运营中心收到24张B2B客户采购订单(PO)，双11备战圣诞季，
须按NV-01~08规则完成条件核验，产出《销售订单条件核验报告》。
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

D = M.build()
SKU, CUST = D['sku'], D['cust']
r2 = M.r2
ASOF = date(2025, 10, 31)          # PO批次核验基准日（双11前一日）
INVOICES = D['invoices']

# ---------- PO 批次定义 ----------
# mode: list=表价 / up8=表价×1.08 / down15=表价×0.85 / custom=(sku,qty,price)
L = lambda sku, qty, mode='list': (sku, qty, mode)
POS = [
 # NA01 SunnyNest USD/A/Net45 CPC齐全 —— 4张，末张触发累计授信
 dict(po='PO-2025-1001', cust='C-NA01', date='2025-10-20', inco='FOB Shanghai', terms='Net45',
      note='双11后首批圣诞备货', lines=[L('NB-DB01',2400),L('FW-80',960),L('BF-150',480),L('SC-250',480,'up8')]),
 dict(po='PO-2025-1002', cust='C-NA01', date='2025-10-21', inco='FOB Shanghai', terms='Net45',
      note='', lines=[L('BB-1000',12),L('CS-200',20),L('CM-90',16),L('NB-DB02',1200),L('MP-60',600)]),
 dict(po='PO-2025-1003', cust='C-NA01', date='2025-10-23', inco='CIF Los Angeles', terms='Net45',
      note='要求CIF条款', lines=[L('TK-100',240),L('SW-60',120),L('TP-02',240),L('BB-Rain',48,'down15')]),
 dict(po='PO-2025-1004', cust='C-NA02', date='2025-10-24', inco='FOB Shanghai', terms='Net30',
      note='', lines=[L('NB-DB01',4800),L('BF-250',960)]),
 dict(po='PO-2025-1005', cust='C-NA01', date='2025-10-28', inco='FOB Shanghai', terms='Net45',
      note='年末大单', lines=[L('NB-DB01',4800),L('BS-300',2400),L('CM-50',2400)]),
 dict(po='PO-2025-1006', cust='C-NA03', date='2025-10-23', inco='FOB Ningbo', terms='Net30',
      note='', lines=[L('CS-200',30),L('MB-300',40),L('HT-01',120)]),
 dict(po='PO-2025-1007', cust='C-NA04', date='2025-10-24', inco='FOB Shanghai', terms='Net30',
      note='新客户首单', lines=[L('NB-DB01',2400),L('TK-100',120)]),
 dict(po='PO-2025-1008', cust='C-EU01', date='2025-10-25', inco='FOB Shanghai', terms='Net60',
      note='', lines=[L('NB-DB01',1440),L('FW-80',720),L('MP-60',480),L('CM-90',8,'up8')]),
 dict(po='PO-2025-1009', cust='C-NA02', date='2025-10-27', inco='FOB Shanghai', terms='Net30',
      note='', lines=[L('CM-90',40),L('BS-4P',240)]),
 dict(po='PO-2025-1010', cust='C-EU02', date='2025-10-26', inco='FOB Ningbo', terms='Net45',
      note='', lines=[L('CM-90',12),L('BS-4P',96),L('MP-60',240),L('TK-100',96)]),
 dict(po='PO-2025-1011', cust='C-NA03', date='2025-10-28', inco='FOB Shanghai', terms='Net30',
      note='', lines=[L('NB-Pull',1440,'down15'),L('FW-80',1920),L('BS-300',960,'up8')]),
 dict(po='PO-2025-1012', cust='C-NA05', date='2025-10-30', inco='EXW Hangzhou', terms='Net30',
      note='', lines=[L('SW-60',240),L('TK-Xmas',120),L('CM-Winter',240)]),
 dict(po='PO-2025-1013', cust='C-NA03', date='2025-10-31', inco='FOB Shanghai', terms='Net30',
      note='', lines=[L('BF-250',480),L('SC-250',240),L('PT-03',120)]),
 dict(po='PO-2025-1014', cust='C-EU01', date='2025-10-30', inco='FOB Shanghai', terms='Net60',
      note='', lines=[L('BF-150',960),L('SC-250',480),L('BS-300',1440)]),
 dict(po='PO-2025-1015', cust='C-NA05', date='2025-10-31', inco='FOB Shanghai', terms='Net30',
      note='', lines=[L('CS-200',20),L('HT-01',96)]),
 dict(po='PO-2025-1016', cust='C-EU01', date='2025-10-31', inco='FOB Shanghai', terms='Net60',
      note='', lines=[L('TK-100',480),L('SW-60',240)]),
 dict(po='PO-2025-1017', cust='C-EU01', date='2025-10-31', inco='FOB Shanghai', terms='Net30',
      note='要求Net30账期', lines=[L('BS-4P',120)]),       # 档案Net60 → NV-03驳回（先过授信）
 dict(po='PO-2025-1018', cust='C-EU02', date='2025-10-31', inco='FOB Ningbo', terms='Net45',
      note='', lines=[L('NB-DB01',2880),L('NB-DB02',1440)]),
 dict(po='PO-2025-1019', cust='C-EU03', date='2025-10-27', inco='FOB Shanghai', terms='Net30',
      note='', lines=[L('BF-150',480),L('SC-250',240)]),
 dict(po='PO-2025-1020', cust='C-EU04', date='2025-10-30', inco='FOB Shanghai', terms='Net45',
      note='', lines=[L('FW-80',240),L('CM-50',240)]),
 dict(po='PO-2025-1021', cust='C-EU04', date='2025-10-31', inco='FOB Shanghai', terms='Net45',
      note='', lines=[L('MP-60',480),L('BS-300',960)]),
 dict(po='PO-2025-1022', cust='C-EU04', date='2025-10-31', inco='FOB Shanghai', terms='Net60',
      note='要求Net60账期', lines=[L('TK-100',120)]),        # 档案Net45 → NV-03驳回（若过授信）
 dict(po='PO-2025-1023', cust='C-MX01', date='2025-10-28', inco='FOB Shanghai', terms='Net30',
      note='', lines=[L('NB-DB01',2400),L('FW-80',1200),L('CM-Winter',240)]),
 dict(po='PO-2025-1024', cust='C-MX01', date='2025-10-31', inco='FOB Ningbo', terms='Net30',
      note='', lines=[L('BF-150',480),L('SC-250',240),L('SW-01',96),L('CM-90',32)]),
]
POS.sort(key=lambda p: (p['date'], p['po']))
for i, p in enumerate(POS, 1):
    p['seq'] = i

MODE = {'list': 1.00, 'up8': 1.08, 'down15': 0.85}
CUSTOM_PRICE = {}   # (po_idx,line_idx)->显式单价

def claimed_price(p, sku, mode):
    c = CUST[p['cust']]; ccy = c[4]
    lp = M.price_for(sku, ccy)
    if lp is None:
        lp = r2(M.SKU[sku][7] * 0.55)   # 停售SKU按建议零售价55%估算客户申报价
        lp = M.usd_to_ccy(lp, ccy) if ccy != 'USD' else lp
    if mode in MODE:
        return r2(lp * MODE[mode])
    return mode   # 显式价格

def line_amount_usd(p, sku, qty, price_ccy):
    c = CUST[p['cust']]; ccy = c[4]
    # 单价折USD：EUR×7.80÷7.10、MXN×0.41÷7.10、GBP×1.27、USD×1
    if ccy == 'USD': up = price_ccy
    elif ccy == 'EUR': up = price_ccy * M.FX['EUR_CNY'] / M.FX['USD_CNY']
    elif ccy == 'GBP': up = price_ccy * M.FX['GBP_USD']
    elif ccy == 'MXN': up = price_ccy * M.FX['MXN_CNY'] / M.FX['USD_CNY']
    return up * qty

# ---------- 核验引擎 ----------
OPEN_AR = M.open_ar_by_customer(INVOICES, ASOF)   # 2025-10-31应收未清USD
ALLOWED_INCO = {'FOB Shanghai', 'FOB Ningbo', 'EXW Hangzhou'}
UKCA_CATS = {'床垫', '床品', '睡袋', '安全护栏'}
EMBARGO = {'CU', 'IR', 'KP', 'SY'}

def sku_moq(cls, tier): return M.MOQ[cls][tier]

def verify():
    """按PO日期+单号顺序核验；授信与ATP均为累计口径。返回逐单/逐行结果。"""
    results = []
    credit_used = {cid: OPEN_AR.get(cid, 0.0) for cid in M.CUST}   # USD
    atp_left = dict(M.ATP)
    for p in POS:
        c = CUST[p['cust']]; ccy = c[4]; tier = c[5]
        # 先计算订单金额USD（全部行，申报价口径）——NV-02需要
        line_infos = []
        for li, (sku, qty, mode) in enumerate(p['lines']):
            price = claimed_price(p, sku, mode)
            amt_ccy = M.r2(price * qty)
            amt_usd = line_amount_usd(p, sku, qty, price)
            line_infos.append(dict(sku=sku, qty=qty, mode=mode, price=price,
                                   amt_ccy=amt_ccy, amt_usd=amt_usd))
        order_usd = round(sum(li['amt_usd'] for li in line_infos), 2)
        # ---- 头级核验 NV-01→NV-02→NV-03 ----
        hdr_fail = None
        if c[11] != '正常':
            hdr_fail = ('NV-01', f"客户状态={c[11]}，非正常状态不得接单")
        elif c[6] != 0:
            # NV-02 授信：应收未清+已批准占用+本单(全行申报价口径,保守) ≤ 额度
            headroom = c[7] - credit_used[p['cust']]
            if order_usd > headroom + 1e-9:
                hdr_fail = ('NV-02', f"授信超限：可用余额${headroom:,.2f} < 本单${order_usd:,.2f}")
        if hdr_fail is None:
            # NV-03 账期权限：预付客户必须预付100%；赊销客户账期=档案账期
            if c[6] == 0:
                if p['terms'] != '预付100%':
                    hdr_fail = ('NV-03', '预付客户订单必须100%预付')
            else:
                exp = f'Net{c[6]}'
                if p['terms'] != exp:
                    hdr_fail = ('NV-03', f"订单账期{p['terms']}与授信档案{exp}不符")
        rec = dict(po=p['po'], cust=p['cust'], cname=CUST[p['cust']][1], date=p['date'],
                   ccy=ccy, incoterm=p['inco'], terms=p['terms'], note=p['note'],
                   lines=line_infos, order_usd=order_usd, hdr_fail=hdr_fail,
                   line_results=[], verdict=None, approved_usd=0.0)
        if hdr_fail:
            rec['verdict'] = '驳回'
            rec['hdr_code'], rec['hdr_reason'] = hdr_fail
            results.append(rec); continue
        # ---- 行级核验 ----
        any_reject = any_cond = False
        approved_lines = []
        for li, info in enumerate(line_infos):
            sku = info['sku']; qty = info['qty']
            checks = {}
            s = SKU.get(sku)
            # NV-06 SKU有效性
            if s is None or s[11] is None:
                checks['NV-06'] = '驳回'
                checks['NV-06_r'] = 'SKU不在B2B供货目录或已停售'
            else:
                checks['NV-06'] = '通过'; checks['NV-06_r'] = ''
            # NV-04 MOQ+箱规
            if checks['NV-06'] == '通过':
                cls = M.sku_class(sku); moq = M.MOQ[cls][tier]
                ctn = s[12]
                probs = []
                if qty < moq: probs.append(f'数量{qty}<{MOQ_NAME[cls]}MOQ{moq}')
                if qty % ctn != 0: probs.append(f'数量{qty}非箱规{ctn}整数倍')
                checks['NV-04'] = '条件通过' if probs else '通过'
                checks['NV-04_r'] = '；'.join(probs) if probs else ''
            else:
                checks['NV-04'] = '不适用'; checks['NV-04_r'] = 'SKU无效'
            # NV-05 价格带
            if checks['NV-06'] == '通过':
                lp = M.price_for(sku, ccy)
                if lp is None: lp = info['price']
                ratio = info['price'] / lp if lp else 1.0
                if ratio < 0.90:
                    checks['NV-05'] = '驳回'; checks['NV-05_r'] = f'单价{info["price"]}低于表价{lp}×0.90（低于批发底价）'
                elif ratio <= 1.05:
                    checks['NV-05'] = '通过'; checks['NV-05_r'] = ''
                else:
                    checks['NV-05'] = '条件通过'; checks['NV-05_r'] = f'单价高于表价{lp}×1.05，需销售确认加价'
            else:
                checks['NV-05'] = '不适用'; checks['NV-05_r'] = 'SKU无效'
            # NV-07 ATP
            if checks['NV-06'] == '通过':
                avail_class = '可售' if M.atp_available(sku) > 0 else '零库存'
                left = atp_left.get(sku, 0)
                if checks['NV-06'] == '通过' and s[11] is not None:
                    if qty <= left:
                        checks['NV-07'] = '通过'; checks['NV-07_r'] = ''
                    else:
                        gap = qty - left
                        checks['NV-07'] = '条件通过'
                        checks['NV-07_r'] = f'ATP余量{left}<{qty}，缺口{gap}待补货分批'
                else:
                    checks['NV-07'] = '不适用'; checks['NV-07_r'] = ''
            else:
                checks['NV-07'] = '不适用'; checks['NV-07_r'] = 'SKU无效'
            # NV-08 合规单证（US CPC / UK UKCA / 贸易条款）
            comp = []
            if c[2] == 'US':
                if 'CPC备案中' in c[10] and SKU[sku][2] == '出行':
                    comp.append('CPC备案中，大件/出行类暂缓出货')
                elif '无CPC记录' in c[10] and SKU[sku][2] == '出行':
                    comp.append('无CPC记录')
            if c[2] == 'UK' and 'UKCA证书待补' in c[10] and SKU[sku][3] in UKCA_CATS:
                comp.append(f'UKCA待补，{SKU[sku][3]}类目暂停接单')
            if c[2] in EMBARGO:
                comp.append('禁运目的地')
            if comp:
                # UKCA待补 → 行驳回；CPC备案中 → 条件通过；禁运 → 驳回
                if any('UKCA' in x or '禁运' in x for x in comp):
                    checks['NV-08'] = '驳回'; checks['NV-08_r'] = '；'.join(comp)
                else:
                    checks['NV-08'] = '条件通过'; checks['NV-08_r'] = '；'.join(comp)
            else:
                checks['NV-08'] = '通过'; checks['NV-08_r'] = ''
            # 行级结论：任一驳回→驳回；否则任一条件→条件通过；否则通过（不适用不计）
            vals = [checks[k] for k in ('NV-04','NV-05','NV-06','NV-07','NV-08')
                    if checks[k] != '不适用']
            if '驳回' in vals: lv = '驳回'
            elif '条件通过' in vals: lv = '条件通过'
            else: lv = '通过'
            info['checks'] = checks; info['line_verdict'] = lv
            if lv == '驳回': any_reject = True
            elif lv == '条件通过': any_cond = True
            if lv != '驳回':
                approved_lines.append(info)
                # ATP占用：通过行占qty，条件通过行占min(qty,left)余量
                if checks['NV-07'] == '通过':
                    atp_left[sku] = atp_left.get(sku, 0) - qty
                elif checks['NV-07'] == '条件通过':
                    atp_left[sku] = 0
            rec['line_results'].append(info)
        # 订单级附加条件：Incoterm非常规
        order_cond = (p['inco'] not in ALLOWED_INCO)
        if any_reject and len(approved_lines) == 0:
            verdict = '驳回'
        elif any_reject:
            verdict = '条件性通过'
        elif any_cond or order_cond:
            verdict = '条件性通过'
        else:
            verdict = '通过'
        # 头级驳回但账期错误信息保留
        rec['verdict'] = verdict
        rec['approved_usd'] = round(sum(li['amt_usd'] for li in approved_lines), 2)
        rec['order_cond_inco'] = order_cond
        if verdict != '驳回':
            credit_used[p['cust']] += rec['approved_usd']
        results.append(rec)
    return results, OPEN_AR, credit_used, atp_left

MOQ_NAME = {'大件': '大件', '中件': '中件', '小件': '小件'}

results, open_ar, credit_used, atp_left = verify()
from collections import Counter
VDIST = Counter(r['verdict'] for r in results)
print('verdicts:', dict(VDIST))
for r in results:
    print(r['po'], r['cname'], r['verdict'], f"${r['order_usd']:,.0f}",
          'HDR:' + str(r.get('hdr_fail')) if r.get('hdr_fail') else '',
          'rej_lines=' + str(sum(1 for l in r['line_results'] if l.get('line_verdict')=='驳回')),
          'cond=' + str(sum(1 for l in r['line_results'] if l.get('line_verdict')=='条件通过')))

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

# ---------- 附件01 客户主数据与授信档案 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
hdr = ['客户编码','客户名称','国家','区域','币种','客户等级','账期','授信额度USD','价格表',
       '税号/VAT','合规档案','客户状态','销售负责人','应收未清USD(2025-10-31)','授信可用余额USD']
data = []
for c in D['customers']:
    cid = c[0]
    open_usd = round(open_ar.get(cid, 0.0), 2)
    avail = round(c[7] - open_usd, 2) if c[6] != 0 else '预付客户不适用'
    data.append([cid, c[1], c[2], c[3], c[4], c[5], M.terms_label(c), c[7], c[8],
                 c[9], c[10], c[11], c[12], open_usd, avail])
style_sheet(ws, hdr, data, [10,20,6,6,6,8,9,12,14,16,34,10,9,18,18],
 '棉朵BloomBaby · B2B批发客户主数据与授信档案（基准日2025-10-31）',
 notes=['口径说明：①授信额度为USD等值；②应收未清=截至2025-10-31全部未结清发票余额折USD（含逾期与争议冻结，口径见附件04 NV-02）；③授信可用余额=授信额度−应收未清，预付客户不适用授信；④客户状态=正常方可接单，信用冻结/审核中一律驳回；⑤价格表版本PL-2025Q4系列2025-10-01生效。'])
wb.save(os.path.join(ATT, '附件01_B2B客户主数据与授信档案.xlsx'))

# ---------- 附件02 待核验采购订单PO ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'PO订单头'
hdr = ['PO单号','客户编码','客户名称','下单日期','币种','Incoterm','订单账期','要求交期','PO备注','行数','订单金额(客户币种)']
data = []
for r in results:
    tot = M.r2(sum(li['amt_ccy'] for li in r['lines']))
    data.append([r['po'], r['cust'], r['cname'], r['date'], r['ccy'], r['incoterm'], r['terms'],
                 '2025-12-20', r['note'], len(r['lines']), tot])
style_sheet(ws, hdr, data, [13,10,18,11,6,14,9,11,14,6,16],
 '棉朵BloomBaby · 附件02 待核验采购订单PO（2025-10-20~10-31批次，共24张）',
 notes=['口径说明：①本批为双11期间客户备战圣诞季集中下单的B2B采购订单；②要求交期统一为2025-12-20（圣诞铺货）；③订单金额=Σ行数量×申请单价（客户币种）；④申请单价为客户在PO中声明的成交单价，核验时与价格表比对（NV-05）；⑤币种取客户档案币种。'])
ws2 = wb.create_sheet('PO订单明细')
hdr2 = ['PO单号','行号','SKU编码','商品名称','数量','单位','申请单价','币种','行金额','箱规(单位/箱)']
data2 = []
for r in results:
    for i, li in enumerate(r['lines'], 1):
        s = SKU.get(li['sku'])
        data2.append([r['po'], i, li['sku'], s[1] if s else '未知SKU', li['qty'],
                      s[4] if s else '?', li['price'], r['ccy'], li['amt_ccy'], s[12] if s else '-'])
style_sheet(ws2, hdr2, data2, [13,5,10,20,8,6,11,6,12,12],
 '棉朵BloomBaby · PO订单明细行')
wb.save(os.path.join(ATT, '附件02_待核验采购订单PO.xlsx'))

# ---------- 附件03 SKU供货目录与可售库存 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'B2B供货目录'
hdr = ['SKU编码','商品名称','一级类目','二级类目','销售单位','生命周期','B2B供货价USD','建议零售价USD',
       '每箱单位数','B2B供货状态','可售ATP(2025-10-31)']
data = []
for s in D['skus']:
    data.append([s[0], s[1], s[2], s[3], s[4], s[5], s[11] if s[11] is not None else '—', s[7],
                 s[12], '供货中' if s[11] is not None else '停售(2025-10-31起)', M.atp_available(s[0]) if s[11] is not None else 0])
style_sheet(ws, hdr, data, [10,20,9,10,7,9,12,13,11,20,16],
 '棉朵BloomBaby · 附件03 B2B供货目录与可售库存（2025-10-31快照）',
 notes=['口径说明：①B2B供货价为PL-2025Q4 USD基准批发价，区域币种价按附件05换算；②可售ATP=杭州仓+B2B专用库可售结存（已扣B2C渠道分配与在途冻结），BB-Rain停售不计ATP；③每箱单位数=最小出货箱规；④停售SKU任何订单行一律驳回（NV-06）。'])
ws2 = wb.create_sheet('MOQ起订量')
hdr2 = ['订单金额档','SKU档位','A级客户MOQ','B级客户MOQ','C级客户MOQ','判定口径']
data2 = []
for cls, desc in [('大件','B2B价≥$50：婴儿车/安全座椅/提篮/床垫等'),
                  ('中件','B2B价$15~$50：背带/护栏/辅食机/床品套/睡袋等'),
                  ('小件','B2B价<$15：纸尿裤/湿巾/奶瓶/护肤等')]:
    data2.append([desc, cls, M.MOQ[cls]['A'], M.MOQ[cls]['B'], M.MOQ[cls]['C'],
                  f'行数量须≥对应等级MOQ且为箱规整数倍（NV-04）'])
style_sheet(ws2, hdr2, data2, [40,8,12,12,12,50],
 '棉朵BloomBaby · MOQ起订量表（按SKU档位×客户等级）')
wb.save(os.path.join(ATT, '附件03_SKU供货目录与可售库存.xlsx'))

# ---------- 附件04 核验规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则'
hdr = ['规则编号','规则名称','核验口径','判定结果']
rules = [
 ['NV-01','客户状态准入','客户状态=正常方可接单；信用冻结/信用审核中/已终止一律驳回整单','驳回整单'],
 ['NV-02','授信额度','授信占用=期末应收未清USD+本批次已判定"通过/条件性通过"订单的未驳回行金额USD（按PO日期+单号顺序累计）+本单全部行金额USD（申报价口径，保守）；占用≤授信额度→通过，>额度→驳回整单。预付客户不适用授信，走NV-03预付条款','驳回整单'],
 ['NV-03','账期权限','订单账期必须=客户档案账期（Net30/45/60）；预付客户订单必须标注"预付100%"；不一致→驳回整单','驳回整单'],
 ['NV-04','起订量与箱规','每行数量≥该SKU档位×客户等级MOQ（见附件03），且数量为箱规整数倍；不满足→该行条件通过（注明并单/换算/拆零）','行级条件通过'],
 ['NV-05','价格授权','申请单价与价格表价（客户币种）比对：单价<表价×0.90→驳回该行（低于批发底价）；表价×0.90~×1.05→通过；>表价×1.05→条件通过（需销售确认加价）','行级判定'],
 ['NV-06','SKU有效性','SKU须在B2B供货目录且供货状态=供货中；停售/目录外→驳回该行','行级驳回'],
 ['NV-07','可售库存ATP','行数量≤ATP余量→通过并占用；>ATP余量→条件通过（先行ATP余量、缺口待补货分批），ATP余量清零','行级判定'],
 ['NV-08','合规单证与贸易条款','US客户：CPC备案中→出行类行条件通过、无CPC记录→出行类行驳回；UK客户：UKCA待补→床垫/床品/睡袋/安全护栏类行驳回；禁运目的地→驳回；Incoterm∉{FOB Shanghai,FOB Ningbo,EXW Hangzhou}→订单条件性通过','行级/订单级判定'],
]
style_sheet(ws, hdr, rules, [10,16,95,14],
 '棉朵BloomBaby · 附件04 销售订单条件核验规则 NV-01~08',
 notes=['说明：①核验顺序=先头级NV-01→NV-02→NV-03，头级驳回则整单驳回不再核行；②头级通过后逐行核NV-04~08；③行级有驳回且无可成交行→整单驳回，否则有驳回行→条件性通过（剔除驳回行）；④无驳回但有条件行或Incoterm异常→条件性通过；⑤全部通过→通过；⑥授信与ATP均按PO日期+单号顺序累计，先到先得。'])
ws2 = wb.create_sheet('订单结论判定')
hdr2 = ['情形','订单结论','说明']
data2 = [
 ['头级NV-01/02/03任一驳回','驳回','整单驳回，不核验明细行'],
 ['头级通过，全部行驳回','驳回','无可成交行'],
 ['头级通过，部分行驳回+有可成交行','条件性通过','剔除驳回行后成交'],
 ['无驳回行，有条件通过行或Incoterm异常','条件性通过','按条件落实后放行'],
 ['全部行通过且Incoterm合规','通过','可直接转订单确认'],
]
style_sheet(ws2, hdr2, data2, [40,12,50], '棉朵BloomBaby · 订单结论判定矩阵')
wb.save(os.path.join(ATT, '附件04_销售订单条件核验规则.xlsx'))

# ---------- 附件05 价格表与汇率 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '区域价格表'
hdr = ['价格表','适用区域','币种','取价规则','有效期']
data = [
 ['PL-2025Q4','美国/加拿大','USD','USD=B2B供货价（附件03）', '2025-10-01~2026-03-31'],
 ['PL-2025Q4-EU','欧盟+英国','EUR/GBP','EUR=USD×0.91；GBP=USD÷1.27（四舍五入2位）', '2025-10-01~2026-03-31'],
 ['PL-2025Q4-LATAM','墨西哥','MXN','MXN=USD×17.32（四舍五入2位）', '2025-10-01~2026-03-31'],
]
style_sheet(ws, hdr, data, [14,14,10,50,22],
 '棉朵BloomBaby · 附件05 区域价格表（PL-2025Q4系列）')
ws2 = wb.create_sheet('汇率与折算')
hdr2 = ['项目','数值','口径']
data2 = [
 ['USD/CNY','7.10','2025-10均值（BRAND_BIBLE汇率锚点）'],
 ['EUR/CNY','7.80','2025-10均值'],
 ['MXN/CNY','0.41','2025-10均值'],
 ['GBP/USD','1.27','固定折算口径'],
 ['应收折USD','EUR×7.80÷7.10；MXN×0.41÷7.10；GBP×1.27；USD×1','授信与汇总统一折USD'],
 ['价格表换算','EUR=USD×0.91；GBP=USD÷1.27；MXN=USD×17.32','保留2位小数四舍五入'],
]
style_sheet(ws2, hdr2, data2, [16,44,60], '棉朵BloomBaby · 汇率与金额折算口径')
wb.save(os.path.join(ATT, '附件05_区域价格表与汇率口径.xlsx'))

# ---------- deliverable 核验报告 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '核验总览'
rows_ov = [
 ['核验批次','PO-2025-1001~1024（24张，2025-10-20~10-31下单）'],
 ['核验基准日','2025-10-31（双11前一日）'],
 ['核验规则','NV-01~08（附件04）'],
 ['通过','%d张（%d/%d=%.1f%%）' % (VDIST.get('通过',0), VDIST.get('通过',0), len(results), VDIST.get('通过',0)/len(results)*100)],
 ['条件性通过','%d张（%d/%d=%.1f%%）' % (VDIST.get('条件性通过',0), VDIST.get('条件性通过',0), len(results), VDIST.get('条件性通过',0)/len(results)*100)],
 ['驳回','%d张（%d/%d=%.1f%%）' % (VDIST.get('驳回',0), VDIST.get('驳回',0), len(results), VDIST.get('驳回',0)/len(results)*100)],
 ['驳回原因分布',''],
]
for r in results:
    if r['verdict'] == '驳回' and r.get('hdr_fail'):
        rows_ov.append(['', f"{r['po']} {r['cname']}：{r['hdr_fail'][0]} {r['hdr_fail'][1]}"])
    elif r['verdict'] == '驳回':
        rej = [l for l in r['line_results'] if l.get('line_verdict') == '驳回']
        rows_ov.append(['', f"{r['po']} {r['cname']}：全部行驳回（{len(rej)}行）"])
style_sheet(ws, ['项目','内容'], rows_ov, [18, 90],
 '棉朵BloomBaby · 销售订单条件核验报告（2025-10-31批次）',
 notes=['说明：占比分母=本批24张PO；驳回明细见"例外与跟进清单"页。'])

ws = wb.create_sheet('逐单核验明细')
hdr = ['PO单号','客户','币种','下单日期','订单金额USD','账期','Incoterm','头级核验','行级驳回数','行级条件数','最终结论','处理建议']
data = []
for r in results:
    if r.get('hdr_fail'):
        hdr_res = f"{r['hdr_fail'][0]}驳回"
        advice = '按驳回原因退回客户重提'
    else:
        hdr_res = '通过'
        advice = {'通过':'可转订单确认','条件性通过':'落实条件后放行','驳回':'退回客户重提'}[r['verdict']]
    data.append([r['po'], r['cname'], r['ccy'], r['date'], round(r['order_usd'],2), r['terms'],
                 r['incoterm'], hdr_res,
                 sum(1 for l in r['line_results'] if l.get('line_verdict')=='驳回'),
                 sum(1 for l in r['line_results'] if l.get('line_verdict')=='条件通过'),
                 r['verdict'], advice])
style_sheet(ws, hdr, data, [13,18,6,11,13,8,14,16,10,10,10,20],
 '棉朵BloomBaby · 销售订单条件核验报告 · 逐单核验明细（24张）', freeze=4)

ws = wb.create_sheet('行级核验明细')
hdr = ['PO单号','行号','SKU','数量','申请单价','币种','NV-04 MOQ/箱规','NV-05价格','NV-06 SKU有效','NV-07 ATP','NV-08合规','行结论','核验备注']
data = []
for r in results:
    if r.get('hdr_fail'):
        for i, li in enumerate(r['lines'], 1):
            data.append([r['po'], i, li['sku'], li['qty'], li['price'], r['ccy'], '未核验', '未核验', '未核验', '未核验', '未核验',
                         '未核验', f"头级驳回：{r['hdr_fail'][0]} {r['hdr_fail'][1]}"])
        continue
    for i, li in enumerate(r['line_results'], 1):
        ch = li['checks']
        notes = '；'.join(filter(None, [ch['NV-04_r'], ch['NV-05_r'], ch['NV-06_r'], ch['NV-07_r'], ch['NV-08_r']]))
        data.append([r['po'], i, li['sku'], li['qty'], li['price'], r['ccy'],
                     ch['NV-04'], ch['NV-05'], ch['NV-06'], ch['NV-07'], ch['NV-08'],
                     li['line_verdict'], notes])
style_sheet(ws, hdr, data, [13,5,10,8,10,6,13,11,11,16,14,9,60],
 '棉朵BloomBaby · 行级核验明细（头级驳回单不展开行级）')

ws = wb.create_sheet('例外与跟进清单')
hdr = ['类型','PO单号','客户','事项','规则依据','建议动作']
data = []
for r in results:
    if r.get('hdr_fail'):
        data.append(['头级驳回', r['po'], r['cname'], f"{r['hdr_fail'][0]}：{r['hdr_fail'][1]}",
                     'NV-01/02/03', '退回客户，按授信/状态要求重提'])
        continue
    for li in r['line_results']:
        if li.get('line_verdict') == '驳回':
            ch = li['checks']
            why = '；'.join(filter(None,[ch['NV-05_r'],ch['NV-06_r'],ch['NV-07_r'],ch['NV-08_r']])) or '行级驳回'
            data.append(['行级驳回', r['po'], r['cname'], f"{li['sku']}×{li['qty']}：{why}",
                         'NV-05/06/07/08', '剔除该行或客户更换SKU/调整数量后重提'])
        elif li.get('line_verdict') == '条件通过':
            ch = li['checks']
            why = '；'.join(filter(None,[ch['NV-04_r'],ch['NV-05_r'],ch['NV-07_r'],ch['NV-08_r']]))
            data.append(['行级条件', r['po'], r['cname'], f"{li['sku']}×{li['qty']}：{why}",
                         'NV-04/05/07/08', '落实条件（并单/复核/补货/取证）后放行'])
    if r.get('order_cond_inco'):
        data.append(['订单条件', r['po'], r['cname'], f"Incoterm={r['incoterm']}非常规条款", 'NV-08',
                     '物流确认可承接后放行'])
style_sheet(ws, hdr, data, [10,13,18,70,14,40],
 '棉朵BloomBaby · 例外与跟进清单（全部非"通过"项）')

ws = wb.create_sheet('口径说明')
notes = [
 '1. 核验基准日2025-10-31；应收未清取自应收台账（截至当日未结清发票，含逾期与争议冻结）。',
 '2. 授信占用=应收未清+本批次已批准PO未驳回行金额+本单全部行金额（按PO日期+单号顺序累计，先到先得）；预付客户不适用授信。',
 '3. ATP=杭州仓+B2B专用库可售结存（2025-10-31），条件通过行按可满足数量占用余量；停售SKU可售ATP=0。',
 '4. 价格比对在客户币种下进行：EUR=USD×0.91、GBP=USD÷1.27、MXN=USD×17.32（保留2位小数四舍五入）。',
 '5. 订单结论：头级驳回→驳回；部分行驳回→条件性通过（剔除驳回行）；有条件行或Incoterm异常→条件性通过；全过→通过。',
 '6. 本报告全部结论可由附件01~05独立复算；驳回行不计入授信占用与ATP占用。',
]
for i, n in enumerate(notes, 1):
    ws.cell(i, 1, n).alignment = WRAP
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '销售订单条件核验报告.xlsx'))

# ---------- derived.json ----------
json.dump(dict(verdicts=dict(VDIST), results=[
    dict(po=r['po'], cust=r['cust'], cname=r['cname'], date=r['date'], ccy=r['ccy'],
         incoterm=r['incoterm'], terms=r['terms'], order_usd=r['order_usd'],
         approved_usd=r['approved_usd'], verdict=r['verdict'],
         hdr_fail=r.get('hdr_fail'), order_cond_inco=r.get('order_cond_inco', False),
         lines=[dict(sku=l['sku'], qty=l['qty'], price=l['price'], amt_ccy=l['amt_ccy'],
                     amt_usd=l['amt_usd'], verdict=l.get('line_verdict'),
                     checks={k: l['checks'][k] for k in ('NV-04','NV-05','NV-06','NV-07','NV-08')},
                     reasons={k: l['checks'].get(k+'_r','') for k in ('NV-04','NV-05','NV-06','NV-07','NV-08')})
                for l in r['line_results']])
    for r in results],
    open_ar={k: round(v,2) for k,v in OPEN_AR.items()},
    total=len(results)),
    open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('done. deliverable + derived.json written')
