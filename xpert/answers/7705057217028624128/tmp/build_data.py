#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057217028624128 · 销售订单与回款工作流/核验销售订单条件
场景：2025-11-03 双11期间，海外运营中心对ERP中19张"待发布B2B销售订单草稿"
做发布前条件核验（SO-V01~08），产出《销售订单发布核验报告》。
与任务1区别：核验对象=我方销售录入的ERP草稿SO（含手工改价标记），
授信口径含"已发布在途订单占用"，核验基准日2025-11-03。
生成 attachments(6份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, sys
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter
from datetime import date

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'wave17'))
import wave17_master as M

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

D = M.build(); SKU, CUST = D['sku'], D['cust']
r2 = M.r2
ASOF = date(2025, 11, 3)           # 发布核验基准日
REQ_DELIVERY = '2025-12-25'        # 双11后圣诞铺货要求交期
INVOICES = D['invoices']
OPEN_AR = M.open_ar_by_customer(INVOICES, ASOF)

# ---------- 在途订单占用（已发布未结算SO，USD） ----------
IN_TRANSIT = {
 'C-NA01': [('SO-2025-8801','2025-10-22',25000.00),('SO-2025-8802','2025-10-28',17000.00)],
 'C-NA02': [('SO-2025-8811','2025-10-25',55000.00)],
 'C-NA03': [('SO-2025-8821','2025-10-20',6000.00),('SO-2025-8822','2025-10-27',4000.00)],
 'C-NA05': [('SO-2025-8831','2025-10-24',9500.00)],
 'C-EU01': [('SO-2025-8841','2025-10-23',5000.00)],
 'C-EU02': [('SO-2025-8851','2025-10-21',4000.00)],
 'C-EU04': [('SO-2025-8861','2025-10-29',1500.00)],
 'C-MX01': [('SO-2025-8871','2025-10-26',7000.00),('SO-2025-8872','2025-10-30',5000.00)],
 'C-EU03': [('SO-2025-8881','2025-09-15',8000.00)],
}
IN_TRANSIT_USD = {k: round(sum(x[2] for x in v),2) for k,v in IN_TRANSIT.items()}

# ---------- 草稿SO定义 ----------
# lines: (sku, qty, mode)  mode: 'list'=ERP自动取价 / ('pct',r)=手工调整至表价×r / ('abs',p)=手工指定价
L = lambda sku, qty, mode='list': (sku, qty, mode)
DRAFTS_IN = [
 # ---- 2025-11-01 ----
 dict(dno='SO-DRAFT-202511-001', cust='C-NA01', date='2025-11-01', inco='FOB Shanghai', terms='Net45',
      rep='李维', note='双11后首批圣诞备货',
      lines=[L('NB-DB01',1920),L('FW-80',1440),L('BF-150',480),L('SC-250',480)]),
 dict(dno='SO-DRAFT-202511-002', cust='C-NA02', date='2025-11-01', inco='FOB Shanghai', terms='Net30',
      rep='李维', note='',
      lines=[L('CM-90',40),L('BS-4P',240)]),
 dict(dno='SO-DRAFT-202511-003', cust='C-NA03', date='2025-11-01', inco='FOB Ningbo', terms='Net30',
      rep='王倩', note='',
      lines=[L('CS-200',30),L('HT-01',240),L('NB-DB01',2016)]),
 dict(dno='SO-DRAFT-202511-004', cust='C-EU03', date='2025-11-01', inco='FOB Shanghai', terms='Net30',
      rep='陈静', note='客户要求恢复发货',
      lines=[L('BF-150',480),L('SC-250',240)]),
 # ---- 2025-11-02 ----
 dict(dno='SO-DRAFT-202511-005', cust='C-NA05', date='2025-11-02', inco='EXW Hangzhou', terms='Net30',
      rep='王倩', note='',
      lines=[L('SW-60',600),L('TK-Xmas',120),L('CM-Winter',96),L('ZZ-404',10,('abs',25.00))]),
 dict(dno='SO-DRAFT-202511-006', cust='C-EU01', date='2025-11-02', inco='FOB Shanghai', terms='Net60',
      rep='陈静', note='Q4欧洲仓补货',
      lines=[L('NB-DB01',1200),L('FW-80',720),L('MP-60',240)]),
 dict(dno='SO-DRAFT-202511-007', cust='C-EU02', date='2025-11-02', inco='FOB Ningbo', terms='Net45',
      rep='陈静', note='',
      lines=[L('BS-4P',96),L('MP-60',240),L('SW-01',120),L('TK-100',96)]),
 dict(dno='SO-DRAFT-202511-008', cust='C-NA03', date='2025-11-02', inco='CIF Los Angeles', terms='Net30',
      rep='王倩', note='客户坚持CIF条款',
      lines=[L('NB-Pull',480,('pct',0.85)),L('FW-80',480),L('BS-300',240,('pct',1.08)),L('NP-01',24)]),
 dict(dno='SO-DRAFT-202511-009', cust='C-MX01', date='2025-11-02', inco='FOB Shanghai', terms='Net30',
      rep='张磊', note='墨西哥年末备货',
      lines=[L('NB-DB01',576),L('PT-03',18),L('FM-02',24,('pct',0.92)),L('SW-60',240),L('CM-Winter',96)]),
 dict(dno='SO-DRAFT-202511-010', cust='C-EU04', date='2025-11-02', inco='FOB Shanghai', terms='Net45',
      rep='陈静', note='',
      lines=[L('FW-80',480),L('CM-50',960)]),
 dict(dno='SO-DRAFT-202511-011', cust='C-NA04', date='2025-11-02', inco='FOB Shanghai', terms='Net30',
      rep='王倩', note='新客户首单，账期待确认',
      lines=[L('NB-DB01',1200),L('TK-100',240)]),
 # ---- 2025-11-03 ----
 dict(dno='SO-DRAFT-202511-012', cust='C-EU01', date='2025-11-03', inco='FOB Shanghai', terms='Net60',
      rep='陈静', note='圣诞床品补货',
      lines=[L('BS-300',960),L('CM-90',40),L('TK-100',480)]),
 dict(dno='SO-DRAFT-202511-013', cust='C-EU04', date='2025-11-03', inco='FOB Shanghai', terms='Net45',
      rep='陈静', note='',
      lines=[L('FW-80',240),L('CM-50',240)]),
 dict(dno='SO-DRAFT-202511-014', cust='C-MX01', date='2025-11-03', inco='FOB Shanghai', terms='Net30',
      rep='张磊', note='',
      lines=[L('CM-90',40),L('MP-60',120,('pct',1.04))]),
 dict(dno='SO-DRAFT-202511-015', cust='C-MX01', date='2025-11-03', inco='FOB Ningbo', terms='Net30',
      rep='张磊', note='',
      lines=[L('CM-90',16),L('SW-01',60)]),
 dict(dno='SO-DRAFT-202511-016', cust='C-MX01', date='2025-11-03', inco='FOB Shanghai', terms='Net45',
      rep='张磊', note='客户要求Net45账期',
      lines=[L('BF-150',120),L('SC-250',120)]),
 dict(dno='SO-DRAFT-202511-017', cust='C-EU02', date='2025-11-03', inco='FOB Shanghai', terms='Net45',
      rep='陈静', note='',
      lines=[L('NP-01',48),L('HT-01',96,('pct',1.03)),L('NB-DB01',960),L('BB-Rain',48,('abs',11.00))]),
 dict(dno='SO-DRAFT-202511-018', cust='C-NA01', date='2025-11-03', inco='FOB Shanghai', terms='Net45',
      rep='李维', note='年末大单',
      lines=[L('NB-DB01',1200),L('BF-250',480),L('CM-90',20)]),
 dict(dno='SO-DRAFT-202511-019', cust='C-EU01', date='2025-11-03', inco='FOB Shanghai', terms='Net60',
      rep='陈静', note='',
      lines=[L('FW-80',480),L('MP-60',96)]),
]
DRAFTS_IN.sort(key=lambda p: (p['date'], p['dno']))
for i, p in enumerate(DRAFTS_IN, 1): p['seq'] = i

ALLOWED_INCO = {'FOB Shanghai', 'FOB Ningbo', 'EXW Hangzhou'}
UKCA_CATS = {'床垫', '床品', '睡袋', '安全护栏'}

def claimed_price(ccy, sku, mode):
    """返回(单价, 价格来源, 表价)"""
    lp = M.price_for(sku, ccy)
    if mode == 'list':
        if lp is None:
            # 目录外/停售SKU无表价：销售手工指定
            return None, '手工指定(无表价)', None
        return lp, 'ERP自动取价', lp
    if isinstance(mode, tuple) and mode[0] == 'pct':
        base = lp if lp is not None else r2(SKU[sku][7] * 0.55 * (M.FX['EUR_CNY']/M.FX['USD_CNY'] if ccy=='EUR' else M.FX['MXN_CNY']/M.FX['USD_CNY'] if ccy=='MXN' else M.FX['GBP_USD'] if ccy=='GBP' else 1.0))
        return r2(base * mode[1]), '销售手工调整', base
    if isinstance(mode, tuple) and mode[0] == 'abs':
        return mode[1], '销售手工调整', lp
    raise ValueError(mode)

def amt_usd_of(ccy, amt):
    return M.ccy_to_usd(amt, ccy)

def verify():
    results = []
    credit_used = {cid: OPEN_AR.get(cid, 0.0) + IN_TRANSIT_USD.get(cid, 0.0) for cid in M.CUST}
    atp_left = dict(M.ATP)
    for p in DRAFTS_IN:
        c = CUST[p['cust']]; ccy = c[4]; tier = c[5]
        lines = []
        for li, (sku, qty, mode) in enumerate(p['lines']):
            price, src, lp = claimed_price(ccy, sku, mode)
            if price is None:
                # 无表价SKU：用行金额占位0，仅标记；NV-06必驳回
                price = 0.0
            amt_ccy = r2(price * qty)
            amt_usd = round(amt_usd_of(ccy, amt_ccy), 2)
            lines.append(dict(sku=sku, qty=qty, mode=mode, price=price, src=src, list_price=lp,
                              amt_ccy=amt_ccy, amt_usd=amt_usd))
        order_usd = round(sum(li['amt_usd'] for li in lines), 2)
        order_ccy = r2(sum(li['amt_ccy'] for li in lines))
        # ---- 头级 SO-V01→02→03 ----
        hdr_fail = None
        if c[11] != '正常':
            hdr_fail = ('SO-V01', f"客户状态={c[11]}，非正常状态草稿不得发布")
        else:
            headroom = c[7] - credit_used[p['cust']]
            if order_usd > headroom + 1e-9:
                used = OPEN_AR.get(p['cust'],0)+IN_TRANSIT_USD.get(p['cust'],0)
                hdr_fail = ('SO-V02', f"授信超限：可用余额${headroom:,.2f}(额度${c[7]:,.0f}−应收未清${OPEN_AR.get(p['cust'],0):,.2f}−在途${IN_TRANSIT_USD.get(p['cust'],0):,.2f}) < 草稿${order_usd:,.2f}")
        if hdr_fail is None:
            if c[6] == 0:
                if p['terms'] != '预付100%':
                    hdr_fail = ('SO-V03', '预付客户订单必须100%预付')
            else:
                exp = f'Net{c[6]}'
                if p['terms'] != exp:
                    hdr_fail = ('SO-V03', f"草稿账期{p['terms']}与授信档案{exp}不符")
        rec = dict(dno=p['dno'], cust=p['cust'], cname=CUST[p['cust']][1], date=p['date'],
                   ccy=ccy, incoterm=p['inco'], terms=p['terms'], rep=p['rep'], note=p['note'],
                   lines=lines, order_ccy=order_ccy, order_usd=order_usd,
                   hdr_fail=hdr_fail, line_results=[], verdict=None, approved_usd=0.0)
        if hdr_fail:
            rec['verdict'] = '驳回'; rec['hdr_code'], rec['hdr_reason'] = hdr_fail
            results.append(rec); continue
        # ---- 行级 SO-V04~08 ----
        any_reject = any_cond = False; approved_lines = []
        for info in lines:
            sku = info['sku']; qty = info['qty']; checks = {}
            s = SKU.get(sku)
            # SO-V06 SKU有效性
            if s is None or s[11] is None:
                checks['SO-V06'] = '驳回'; checks['SO-V06_r'] = 'SKU不在B2B供货目录或已停售(2025-10-31起)'
            else:
                checks['SO-V06'] = '通过'; checks['SO-V06_r'] = ''
            # SO-V04 MOQ+箱规
            if checks['SO-V06'] == '通过':
                cls = M.sku_class(sku); moq = M.MOQ[cls][tier]; ctn = s[12]
                probs = []
                if qty < moq: probs.append(f'数量{qty}<该档MOQ{moq}')
                if qty % ctn != 0: probs.append(f'数量{qty}非箱规{ctn}整数倍')
                checks['SO-V04'] = '条件通过' if probs else '通过'
                checks['SO-V04_r'] = '；'.join(probs) if probs else ''
            else:
                checks['SO-V04'] = '不适用'; checks['SO-V04_r'] = 'SKU无效'
            # SO-V05 价格授权
            if checks['SO-V06'] == '通过':
                lp = M.price_for(sku, ccy)
                if lp is None: lp = info['list_price']
                ratio = info['price'] / lp if lp else 1.0
                if info['src'] == 'ERP自动取价':
                    checks['SO-V05'] = '通过'; checks['SO-V05_r'] = ''
                elif ratio < 0.90 or ratio > 1.15:
                    checks['SO-V05'] = '驳回'
                    checks['SO-V05_r'] = f'手工价{info["price"]}偏离表价{lp}={ratio:.2f}，超出授权带[0.90,1.15]'
                elif abs(ratio - 1) <= 0.05:
                    checks['SO-V05'] = '条件通过'
                    checks['SO-V05_r'] = f'手工价偏离表价{(ratio-1)*100:+.1f}%(≤5%)，需销售经理复核'
                else:
                    checks['SO-V05'] = '条件通过'
                    checks['SO-V05_r'] = f'手工价偏离表价{(ratio-1)*100:+.1f}%，需销售总监审批'
            else:
                checks['SO-V05'] = '不适用'; checks['SO-V05_r'] = 'SKU无效'
            # SO-V07 ATP
            if checks['SO-V06'] == '通过':
                left = atp_left.get(sku, 0)
                if qty <= left:
                    checks['SO-V07'] = '通过'; checks['SO-V07_r'] = ''
                else:
                    checks['SO-V07'] = '条件通过'
                    checks['SO-V07_r'] = f'ATP余量{left}<{qty}，缺口{qty-left}待补货分批'
            else:
                checks['SO-V07'] = '不适用'; checks['SO-V07_r'] = 'SKU无效'
            # SO-V08 合规单证（SKU无效行跳过，已由SO-V06驳回）
            comp = []
            if s is not None:
                if c[2] == 'US':
                    if 'CPC备案中' in c[10] and s[2] == '出行':
                        comp.append('CPC备案中，大件/出行类暂缓出货')
                    elif '无CPC记录' in c[10] and s[2] == '出行':
                        comp.append('无CPC记录')
                if c[2] == 'UK' and 'UKCA证书待补' in c[10] and s[3] in UKCA_CATS:
                    comp.append(f'UKCA待补，{s[3]}类目暂停接单')
            if comp:
                if any('UKCA' in x or '无CPC' in x for x in comp):
                    checks['SO-V08'] = '驳回'; checks['SO-V08_r'] = '；'.join(comp)
                else:
                    checks['SO-V08'] = '条件通过'; checks['SO-V08_r'] = '；'.join(comp)
            else:
                checks['SO-V08'] = '通过'; checks['SO-V08_r'] = ''
            vals = [checks[k] for k in ('SO-V04','SO-V05','SO-V06','SO-V07','SO-V08') if checks[k] != '不适用']
            if '驳回' in vals: lv = '驳回'
            elif '条件通过' in vals: lv = '条件通过'
            else: lv = '通过'
            info['checks'] = checks; info['line_verdict'] = lv
            if lv == '驳回': any_reject = True
            elif lv == '条件通过': any_cond = True
            if lv != '驳回': approved_lines.append(info)
        # ATP占用（仅非驳回行；条件通过行按余量占用至0）
        for info in approved_lines:
            sku = info['sku']; qty = info['qty']
            if info['checks']['SO-V07'] == '通过':
                atp_left[sku] = atp_left.get(sku, 0) - qty
            elif info['checks']['SO-V07'] == '条件通过':
                atp_left[sku] = 0
        order_cond = (p['inco'] not in ALLOWED_INCO)
        if any_reject and not approved_lines:
            verdict = '驳回'
        elif any_reject or any_cond or order_cond:
            verdict = '条件性通过'
        else:
            verdict = '通过'
        rec['verdict'] = verdict
        rec['approved_usd'] = round(sum(li['amt_usd'] for li in approved_lines), 2)
        rec['order_cond_inco'] = order_cond
        if verdict != '驳回':
            credit_used[p['cust']] += rec['approved_usd']
        results.append(rec)
    return results

results = verify()
from collections import Counter
VDIST = Counter(r['verdict'] for r in results)
print('verdicts:', dict(VDIST))
for r in results:
    print(r['dno'], r['cname'], r['verdict'], f"${r['order_usd']:,.2f}",
          'HDR:' + str(r.get('hdr_fail')) if r.get('hdr_fail') else '',
          'rej=' + str(sum(1 for l in r['lines'] if l.get('line_verdict')=='驳回')),
          'cond=' + str(sum(1 for l in r['lines'] if l.get('line_verdict')=='条件通过')))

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

# ---------- 附件01 待发布销售订单草稿（ERP导出） ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '草稿SO单头'
hdr = ['草稿单号','客户编码','客户名称','SO创建日期','币种','Incoterm','订单账期','要求交期','创建人','SO备注','行数','草稿金额(客户币种)','草稿金额USD']
data = [[r['dno'], r['cust'], r['cname'], r['date'], r['ccy'], r['incoterm'], r['terms'],
         REQ_DELIVERY, r['rep'], r['note'], len(r['lines']), r['order_ccy'], r['order_usd']] for r in results]
style_sheet(ws, hdr, data, [20,10,18,11,6,14,9,11,8,18,6,16,13],
 '棉朵BloomBaby · 附件01 ERP待发布销售订单草稿（2025-11-01~11-03，共19张）',
 notes=['口径说明：①本批为销售部已录入ERP、待运营发布的B2B销售订单草稿；②草稿金额=Σ行数量×草稿单价（客户币种）；③USD金额按附件06汇率折算供授信核验；④价格来源=ERP自动取价或销售手工调整，手工调整行须按SO-V05复核。'])
ws2 = wb.create_sheet('草稿SO明细')
hdr2 = ['草稿单号','行号','SKU编码','商品名称','数量','单位','草稿单价','价格表价','价格来源','币种','行金额','箱规(单位/箱)']
data2 = []
for r in results:
    for i, li in enumerate(r['lines'], 1):
        s = SKU.get(li['sku'])
        lp = li['list_price']
        data2.append([r['dno'], i, li['sku'], s[1] if s else '未知/停售SKU', li['qty'],
                      s[4] if s else '?', li['price'], lp if lp is not None else '—',
                      li['src'], r['ccy'], li['amt_ccy'], s[12] if s else '-'])
style_sheet(ws2, hdr2, data2, [20,5,10,20,8,6,11,11,14,6,12,12],
 '棉朵BloomBaby · 草稿SO明细行')
wb.save(os.path.join(ATT, '附件01_待发布销售订单草稿ERP导出.xlsx'))

# ---------- 附件02 客户主数据与授信档案 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户主数据'
hdr = ['客户编码','客户名称','国家','区域','币种','客户等级','账期','授信额度USD','价格表',
       '税号/VAT','合规档案','客户状态','销售负责人','应收未清USD(2025-11-03)','在途订单占用USD','授信可用余额USD']
data = []
for c in D['customers']:
    cid = c[0]
    open_usd = round(OPEN_AR.get(cid, 0.0), 2)
    transit = IN_TRANSIT_USD.get(cid, 0.0)
    avail = round(c[7] - open_usd - transit, 2) if c[6] != 0 else '预付客户不适用'
    data.append([cid, c[1], c[2], c[3], c[4], c[5], M.terms_label(c), c[7], c[8],
                 c[9], c[10], c[11], c[12], open_usd, transit, avail])
style_sheet(ws, hdr, data, [10,20,6,6,6,8,9,12,14,16,34,10,9,18,16,16],
 '棉朵BloomBaby · B2B客户主数据与授信档案（基准日2025-11-03）',
 notes=['口径说明：①应收未清=截至2025-11-03全部未结清发票余额折USD（含逾期/争议/部分回款）；②在途订单占用=已发布未结算销售订单金额USD（明细见附件03）；③授信可用余额=授信额度−应收未清−在途占用，预付客户不适用；④发布核验SO-V02按"应收未清+在途+本批已通过草稿+本草稿"累计判定。'])
wb.save(os.path.join(ATT, '附件02_B2B客户主数据与授信档案.xlsx'))

# ---------- 附件03 在途订单占用明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在途订单明细'
hdr = ['客户编码','客户名称','在途SO单号','发布/出库日期','订单金额USD','状态说明']
data = []
for cid, lst in IN_TRANSIT.items():
    for so, dt, amt in lst:
        data.append([cid, CUST[cid][1], so, dt, amt, '已发布未开票/在途结算，占用授信额度'])
style_sheet(ws, hdr, data, [10,20,14,13,14,40],
 '棉朵BloomBaby · 在途订单占用明细（截至2025-11-03）',
 notes=['口径说明：①在途订单=已发布销售订单中尚未完成结算（未全额回款对应发票）的订单金额USD等值；②发布核验时与应收未清一并占用授信额度（SO-V02）；③本批19张草稿不在此表内，按核验顺序另行累计。'])
wb.save(os.path.join(ATT, '附件03_在途订单占用明细.xlsx'))

# ---------- 附件04 SKU供货目录与可售库存 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'B2B供货目录'
hdr = ['SKU编码','商品名称','一级类目','二级类目','销售单位','生命周期','B2B供货价USD','建议零售价USD',
       '每箱单位数','B2B供货状态','可售ATP(2025-11-03)']
data = []
for s in D['skus']:
    data.append([s[0], s[1], s[2], s[3], s[4], s[5], s[11] if s[11] is not None else '—', s[7],
                 s[12], '供货中' if s[11] is not None else '停售(2025-10-31起)', M.atp_available(s[0]) if s[11] is not None else 0])
style_sheet(ws, hdr, data, [10,20,9,10,7,9,12,13,11,20,16],
 '棉朵BloomBaby · B2B供货目录与可售库存（2025-11-03快照）',
 notes=['口径说明：①B2B供货价为PL-2025Q4 USD基准批发价，区域币种价按附件06换算；②可售ATP=杭州仓+B2B专用库可售结存，发布核验按草稿日期+单号顺序累计占用；③BB-Rain 2025-10-31起B2B停售，任何草稿行一律驳回（SO-V06）。'])
ws2 = wb.create_sheet('MOQ起订量')
hdr2 = ['订单金额档','SKU档位','A级客户MOQ','B级客户MOQ','C级客户MOQ','判定口径']
data2 = []
for cls, desc in [('大件','B2B价≥$50：婴儿车/安全座椅/提篮/床垫等'),
                  ('中件','B2B价$15~$50：背带/护栏/辅食机/床品套/睡袋等'),
                  ('小件','B2B价<$15：纸尿裤/湿巾/奶瓶/护肤等')]:
    data2.append([desc, cls, M.MOQ[cls]['A'], M.MOQ[cls]['B'], M.MOQ[cls]['C'],
                  '行数量须≥对应等级MOQ且为箱规整数倍（SO-V04）'])
style_sheet(ws2, hdr2, data2, [40,8,12,12,12,50], '棉朵BloomBaby · MOQ起订量表')
wb.save(os.path.join(ATT, '附件04_SKU供货目录与可售库存.xlsx'))

# ---------- 附件05 区域价格表与汇率口径 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '价格表'
hdr = ['价格表编号','适用区域','币种','换算规则','有效期']
data = [[pl[0], pl[1], pl[2], pl[3], '2025-10-01~2026-03-31'] for pl in M.PRICE_LISTS]
data.append(['PL-2025Q4','B2B USD基准','USD','直接取SKU B2B供货价','2025-10-01~2026-03-31'])
style_sheet(ws, hdr, data, [14,16,10,60,22],
 '棉朵BloomBaby · 区域B2B价格表（PL-2025Q4系列）',
 notes=['口径说明：①EUR=USD×0.91、GBP=USD÷1.27、MXN=USD×17.32，四舍五入2位；②草稿单价与价格表价比对执行SO-V05。'])
ws2 = wb.create_sheet('汇率与USD折算')
hdr2 = ['币种对','汇率','USD折算公式','用途']
data2 = [['USD/CNY',7.10,'—','成本口径'],
         ['EUR/CNY',7.80,'EUR金额×7.80÷7.10=USD','应收/草稿金额折USD'],
         ['MXN/CNY',0.41,'MXN金额×0.41÷7.10=USD','应收/草稿金额折USD'],
         ['GBP/USD',1.27,'GBP金额×1.27=USD','应收/草稿金额折USD']]
style_sheet(ws2, hdr2, data2, [10,8,34,30], '棉朵BloomBaby · 汇率与USD折算口径')
wb.save(os.path.join(ATT, '附件05_区域价格表与汇率口径.xlsx'))

# ---------- 附件06 发布核验规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发布核验规则'
hdr = ['规则编号','规则名称','核验口径','判定结果']
rules = [
 ['SO-V01','客户状态准入','客户状态=正常方可发布；信用冻结/信用审核中/已终止一律驳回整单','驳回整单'],
 ['SO-V02','授信额度','授信占用=期末应收未清USD+在途订单占用USD（附件02/03）+本批次已判定"通过/条件性通过"草稿的未驳回行金额USD（按SO创建日期+单号顺序累计）+本草稿全部行金额USD（草稿单价口径，保守）；占用≤授信额度→通过，>额度→驳回整单。预付客户不适用授信走SO-V03','驳回整单'],
 ['SO-V03','账期权限','草稿账期必须=客户档案账期（Net30/45/60）；预付客户草稿必须标注"预付100%"；不一致→驳回整单','驳回整单'],
 ['SO-V04','起订量与箱规','每行数量≥该SKU档位×客户等级MOQ（附件04），且数量为箱规整数倍；不满足→该行条件通过（注明并单/换算/拆零）','行级条件通过'],
 ['SO-V05','价格授权','草稿单价与价格表价（客户币种）比对：ERP自动取价→通过；销售手工调整且单价∈[表价×0.90,表价×1.15]→条件通过（偏离≤5%销售经理复核、>5%销售总监审批）；单价<表价×0.90或>表价×1.15→驳回该行；停售/目录外SKU无表价→随SO-V06驳回','行级判定'],
 ['SO-V06','SKU有效性','SKU须在B2B供货目录且供货状态=供货中；停售/目录外→驳回该行','行级驳回'],
 ['SO-V07','可售库存ATP','行数量≤ATP余量→通过并占用；>ATP余量→条件通过（先行ATP余量、缺口待补货分批），ATP余量清零','行级判定'],
 ['SO-V08','合规单证与贸易条款','US客户：CPC备案中→出行类行条件通过、无CPC记录→出行类行驳回；UK客户：UKCA待补→床垫/床品/睡袋/安全护栏类行驳回；Incoterm∉{FOB Shanghai,FOB Ningbo,EXW Hangzhou}→订单条件性通过','行级/订单级判定'],
]
style_sheet(ws, hdr, rules, [10,16,95,14],
 '棉朵BloomBaby · 附件06 销售订单发布核验规则 SO-V01~08',
 notes=['说明：①核验顺序=先头级SO-V01→SO-V02→SO-V03，头级驳回则整单驳回不再核行；②头级通过后逐行核SO-V04~08；③行级有驳回且无可成交行→整单驳回，否则有驳回行→条件性通过（剔除驳回行后发布）；④无驳回但有条件行或Incoterm异常→条件性通过；⑤全部通过→通过；⑥授信与ATP均按SO创建日期+单号顺序累计，先到先得；⑦核验通过的草稿转正式订单并占用ATP，驳回草稿退回销售修改。'])
ws2 = wb.create_sheet('订单结论判定')
hdr2 = ['情形','订单结论','说明']
data2 = [
 ['头级SO-V01/02/03任一驳回','驳回','整单驳回退回销售，不核验明细行'],
 ['头级通过，全部行驳回','驳回','无可成交行'],
 ['头级通过，部分行驳回+有可成交行','条件性通过','剔除驳回行后附条件发布'],
 ['无驳回行，有条件通过行或Incoterm异常','条件性通过','按条件落实后发布'],
 ['全部行通过且Incoterm合规','通过','可直接发布为正式订单'],
]
style_sheet(ws2, hdr2, data2, [40,12,50], '棉朵BloomBaby · 订单结论判定矩阵')
wb.save(os.path.join(ATT, '附件06_销售订单发布核验规则.xlsx'))

# ---------- deliverable 发布核验报告 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '发布核验总览'
hdr = ['草稿单号','客户','币种','SO创建日期','Incoterm','账期','草稿金额USD','核验结论','头级失败','驳回行数','条件行数','可成交金额USD','退回/发布建议']
data = []
for r in results:
    rej = sum(1 for l in r['lines'] if l.get('line_verdict') == '驳回')
    cond = sum(1 for l in r['lines'] if l.get('line_verdict') == '条件通过')
    if r['verdict'] == '通过': sug = '直接发布为正式订单'
    elif r['verdict'] == '条件性通过': sug = '剔除驳回行/落实条件后发布'
    else: sug = '驳回退回销售修改'
    hf = f"{r.get('hdr_code','')} {r.get('hdr_reason','')}" if r.get('hdr_fail') else '—'
    data.append([r['dno'], r['cname'], r['ccy'], r['date'], r['incoterm'], r['terms'],
                 r['order_usd'], r['verdict'], hf, rej, cond, r['approved_usd'], sug])
style_sheet(ws, hdr, data, [20,18,6,12,14,9,14,10,50,8,8,14,26],
 '棉朵BloomBaby · 销售订单发布核验报告 · 发布核验总览（基准日2025-11-03）',
 notes=['口径：授信占用=应收未清+在途订单+本批已通过草稿未驳回行+本草稿全行金额；ATP按创建日期+单号顺序累计；结论分通过/条件性通过/驳回三档。'], freeze=4)

ws = wb.create_sheet('逐单核验明细')
hdr = ['草稿单号','客户','创建日期','币种','Incoterm','账期','行数','草稿金额币种','草稿金额USD','可成交金额USD','核验结论','头级失败原因']
data = []
for r in results:
    data.append([r['dno'], r['cname'], r['date'], r['ccy'], r['incoterm'], r['terms'], len(r['lines']),
                 r['order_ccy'], r['order_usd'], r['approved_usd'], r['verdict'],
                 r.get('hdr_reason','—') if r.get('hdr_fail') else '—'])
style_sheet(ws, hdr, data, [20,18,12,6,14,9,6,14,13,14,10,60], '棉朵BloomBaby · 逐单核验明细', freeze=4)

ws = wb.create_sheet('行级核验明细')
hdr = ['草稿单号','行号','SKU','商品名称','数量','草稿单价','价格表价','价格来源','行金额USD','SO-V04','SO-V05','SO-V06','SO-V07','SO-V08','行结论','核验说明']
data = []
for r in results:
    for i, li in enumerate(r['lines'], 1):
        s = SKU.get(li['sku'])
        ck = li.get('checks', {})
        notes = '；'.join(v for k, v in ck.items() if k.endswith('_r') and v)
        data.append([r['dno'], i, li['sku'], s[1] if s else '未知/停售SKU', li['qty'],
                     li['price'], li['list_price'] if li['list_price'] is not None else '—',
                     li['src'], li['amt_usd'],
                     ck.get('SO-V04','—'), ck.get('SO-V05','—'), ck.get('SO-V06','—'),
                     ck.get('SO-V07','—'), ck.get('SO-V08','—'),
                     li.get('line_verdict','—'), notes])
style_sheet(ws, hdr, data, [20,5,10,20,8,11,11,14,11,10,10,10,10,10,10,60],
 '棉朵BloomBaby · 行级核验明细（SO-V04~08逐项）', freeze=4)

ws = wb.create_sheet('例外与退回清单')
hdr = ['草稿单号','客户','类型','SKU/范围','事项','规则依据','建议动作']
data = []
for r in results:
    if r.get('hdr_fail'):
        data.append([r['dno'], r['cname'], '头级驳回', '整单', r['hdr_reason'], r.get('hdr_code'), '驳回退回销售；客户状态/授信/账期问题解决后方可重提'])
    for li in r['lines']:
        if li.get('line_verdict') == '驳回':
            ck = li['checks']
            reason = '；'.join(v for k,v in ck.items() if k.endswith('_r') and v and ('驳回' in ck.get(k[:-2],'') or True))
            # 取驳回项原因
            rr = []
            for k in ('SO-V04','SO-V05','SO-V06','SO-V07','SO-V08'):
                if ck.get(k) == '驳回': rr.append(ck.get(k+'_r',''))
            data.append([r['dno'], r['cname'], '行级驳回', li['sku'], '；'.join(rr), 'SO-V04~08', '剔除该行或更换SKU/价格后重提'])
        elif li.get('line_verdict') == '条件通过':
            rr = []
            for k in ('SO-V04','SO-V05','SO-V06','SO-V07','SO-V08'):
                if ck.get(k) == '条件通过': rr.append(ck.get(k+'_r',''))
            data.append([r['dno'], r['cname'], '行级条件', li['sku'], '；'.join(rr), 'SO-V04~08', '按条件落实（并单/换算/审批/补货）后发布'])
    if r.get('order_cond_inco'):
        data.append([r['dno'], r['cname'], '订单级条件', '—', f'Incoterm={r["incoterm"]}非常规条款', 'SO-V08', '与客户确认条款或改FOB Shanghai后发布'])
style_sheet(ws, hdr, data, [20,18,10,10,60,12,40], '棉朵BloomBaby · 例外与退回清单')

ws = wb.create_sheet('口径说明')
notes = [
 '1. 核验基准日2025-11-03；核验顺序=SO创建日期+草稿单号；头级SO-V01→V02→V03先行，驳回则不核行。',
 '2. 授信占用=期末应收未清USD+在途订单占用USD+本批已通过草稿未驳回行金额USD+本草稿全行金额USD（草稿单价口径，保守）。',
 '3. 价格授权：ERP自动取价=表价通过；手工调整偏离≤5%需销售经理复核、>5%需销售总监审批；<表价×0.90或>表价×1.15驳回。',
 '4. ATP按核验顺序累计占用：通过行占全量、条件通过行占至余量清零；驳回行与头级驳回单不占用。',
 '5. UKCA待补客户(TinyTots UK)的床垫/床品/睡袋/安全护栏类行一律驅回；CPC备案中客户的出行类行条件通过。',
 '6. 结论=通过/条件性通过/驳回；条件性通过须剔除驳回行并落实条件后方可发布；驳回退回销售修改。',
 '7. 全部数字可由附件01~06独立复算；本报告不替代正式订单确认流程。',
]
for i, n in enumerate(notes, 1):
    ws.cell(i, 1, n).alignment = WRAP
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '销售订单发布核验报告.xlsx'))

# ---------- derived.json ----------
json.dump(dict(results=[dict(dno=r['dno'], cust=r['cust'], cname=r['cname'], date=r['date'],
                             ccy=r['ccy'], incoterm=r['incoterm'], terms=r['terms'], rep=r['rep'],
                             lines=r['lines'], order_ccy=r['order_ccy'], order_usd=r['order_usd'],
                             approved_usd=r['approved_usd'], verdict=r['verdict'],
                             hdr_fail=r.get('hdr_fail'), hdr_code=r.get('hdr_code'), hdr_reason=r.get('hdr_reason'),
                             order_cond_inco=r.get('order_cond_inco', False))
                   for r in results],
               verdict_dist=dict(VDIST), open_ar={k: round(v,2) for k,v in OPEN_AR.items()},
               in_transit=IN_TRANSIT_USD),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('done. drafts:', len(results))
