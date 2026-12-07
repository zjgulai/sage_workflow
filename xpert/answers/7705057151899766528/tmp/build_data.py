#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057151899766528 · 销售订单与回款工作流/创建销售订单草稿
场景：2025-10-31 海外运营中心，3个客户RFQ询价单汇总，按SO-01~07规则生成草稿销售订单包。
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

D = M.build(); SKU, CUST = D['sku'], D['cust']
CREATE_DATE = date(2025, 10, 31)
VALID_UNTIL = '2025-11-14'   # 创建日+14天
TIER_F = M.TIER_FACTOR        # A0.95/B0.97/C1.00

# ---------- RFQ 定义 ----------
# lines: (sku, qty, expect_price_in_customer_ccy or None)
RFQS = [
 dict(rfq='RFQ-2025-301', cust='C-NA01', date='2025-10-30', contact='Mike Wong',
      req_delivery='2025-12-15', incoterm_req='FOB Shanghai', note='圣诞季补货，含圣诞主题玩具',
      lines=[('BB-1000',15,105.00),('CS-200',25,78.00),('NB-DB01',2400,5.60),('FW-80',960,2.80),
             ('BF-150',480,5.10),('SC-250',480,7.40),('TK-100',240,14.20),('CM-Winter',24,13.00)]),
 dict(rfq='RFQ-2025-302', cust='C-EU01', date='2025-10-31', contact='Anna Keller',
      req_delivery='2025-12-20', incoterm_req='FOB Shanghai', note='Q4欧洲仓补货',
      lines=[('NB-DB01',2880,5.20),('FW-80',1440,2.50),('MP-60',960,5.60),('BS-300',960,5.00),
             ('TK-100',480,13.00),('CM-90',16,52.00),('BS-4P',120,22.00)]),
 dict(rfq='RFQ-2025-303', cust='C-MX01', date='2025-10-31', contact='Carlos Ruiz',
      req_delivery='2025-12-10', incoterm_req='DDP Mexico City', note='墨西哥年末备货；含雨季配件需求',
      lines=[('BB-Rain',48,8.00),('ZZ-404',10,50.00),('NB-DB01',1200,95.00),('PT-03',18,320.00),
             ('FM-02',24,600.00),('SW-60',1000,180.00),('CM-Winter',240,220.00)]),
]
DRAFT_NOS = ['SO-DRAFT-202510-001','SO-DRAFT-202510-002','SO-DRAFT-202510-003']

def draft_price(sku, ccy, tier):
    return M.tier_price(sku, ccy, tier)

def line_amount_usd(ccy, amt):
    if ccy=='USD': return amt
    if ccy=='EUR': return amt*M.FX['EUR_CNY']/M.FX['USD_CNY']
    if ccy=='GBP': return amt*M.FX['GBP_USD']
    if ccy=='MXN': return amt*M.FX['MXN_CNY']/M.FX['USD_CNY']

# ---------- 草稿生成 ----------
DRAFTS = []
for i, q in enumerate(RFQS):
    c = CUST[q['cust']]; ccy = c[4]; tier = c[5]
    dno = DRAFT_NOS[i]
    lines_out = []; removed = []; flags = []
    for sku, qty, expect in q['lines']:
        s = SKU.get(sku)
        # SO-06 SKU有效性：目录外或停售→剔除
        if s is None or s[11] is None:
            removed.append(dict(sku=sku, qty=qty, expect=expect,
                                reason='SKU不在B2B供货目录' if s is None else 'SKU已停售(2025-10-31起)'))
            continue
        price = draft_price(sku, ccy, tier)
        amt = M.r2(price * qty)
        amt_usd = line_amount_usd(ccy, amt)
        # SO-04 MOQ/箱规
        cls = M.sku_class(sku); moq = M.MOQ[cls][tier]; ctn = s[12]
        chk = []
        if qty < moq: chk.append(f'低于起订量(MOQ{moq}{cls})，需并单或审批')
        if qty % ctn != 0: chk.append(f'数量非箱规{ctn}整数倍，需换算确认')
        # ATP参考
        atp = M.atp_available(sku)
        if qty > atp: chk.append(f'超可售库存ATP{atp}，缺口{qty-atp}需排产确认')
        elif atp - qty < atp*0.1 and atp>0: chk.append(f'消耗后ATP余量{atp-qty}偏低')
        # 期望价偏离
        if expect is not None and price:
            ratio = expect/price
            if ratio < 0.9: chk.append(f'客户期望价{expect}显著低于我方报价{price}(<0.9倍)，需销售确认')
            elif ratio > 1.1: chk.append(f'客户期望价{expect}高于我方报价{price}(>1.1倍)，需销售确认')
        for t in chk: flags.append(dict(po=dno, sku=sku, qty=qty, flag=t))
        lines_out.append(dict(sku=sku, qty=qty, price=price, amt=amt, amt_usd=round(amt_usd,2),
                              expect=expect, name=s[1], unit=s[4], cls=cls, moq=moq, ctn=ctn, atp=atp,
                              checks='；'.join(chk) if chk else '全部通过'))
    total_ccy = M.r2(sum(l['amt'] for l in lines_out))
    total_usd = round(sum(l['amt_usd'] for l in lines_out), 2)
    # Incoterm
    inco = q['incoterm_req']
    inco_flag = None
    if inco not in ('FOB Shanghai','FOB Ningbo','EXW Hangzhou'):
        inco_flag = f'Incoterm={inco}非常规条款，需物流确认可承接'
        flags.append(dict(po=dno, sku='—', qty='—', flag=inco_flag))
    DRAFTS.append(dict(dno=dno, rfq=q['rfq'], cust=q['cust'], cname=c[1], ccy=ccy,
                       tier=tier, terms=M.terms_label(c), date=q['date'],
                       req_delivery=q['req_delivery'], incoterm=inco, note=q['note'],
                       contact=q['contact'], lines=lines_out, removed=removed, flags=flags,
                       total_ccy=total_ccy, total_usd=total_usd, inco_flag=inco_flag))

for d_ in DRAFTS:
    print(d_['dno'], d_['cname'], d_['ccy'], 'lines', len(d_['lines']), 'removed', len(d_['removed']),
          'total', d_['total_ccy'], 'usd', d_['total_usd'], 'flags', len(d_['flags']))
    for f in d_['flags']: print('   FLAG:', f['sku'], f['flag'])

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

# ---------- 附件01 客户RFQ询价单 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'RFQ询价单头'
hdr = ['RFQ编号','客户编码','客户名称','询价日期','联系人','目标交期','Incoterm要求','RFQ备注']
data = [[q['rfq'], q['cust'], CUST[q['cust']][1], q['date'], q['contact'], q['req_delivery'],
         q['incoterm_req'], q['note']] for q in RFQS]
style_sheet(ws, hdr, data, [14,10,18,11,12,11,18,30],
 '棉朵BloomBaby · 附件01 客户RFQ询价单（2025-10-30~31收到，3家）',
 notes=['口径说明：①RFQ为客户邮件/门户询价汇总，目标交期为客户期望到货日；②Incoterm要求为客户提出条款，草稿按SO-05规则处理；③期望单价为客户期望成交价，仅作商务参考不进入定价（SO-02）。'])
ws2 = wb.create_sheet('RFQ询价明细')
hdr2 = ['RFQ编号','行号','SKU编码','商品名称','询价数量','期望单价','币种','备注']
data2 = []
for q in RFQS:
    ccy = CUST[q['cust']][4]
    for i,(sku,qty,expect) in enumerate(q['lines'],1):
        s = SKU.get(sku)
        data2.append([q['rfq'], i, sku, s[1] if s else '未知/停售SKU', qty,
                      expect if expect is not None else '—', ccy, ''])
style_sheet(ws2, hdr2, data2, [14,5,10,20,10,11,6,14], '棉朵BloomBaby · RFQ询价明细行')
wb.save(os.path.join(ATT, '附件01_客户RFQ询价单.xlsx'))

# ---------- 附件02 SKU供货目录与B2B价格表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'B2B供货目录'
hdr = ['SKU编码','商品名称','一级类目','二级类目','销售单位','生命周期','B2B供货价USD','每箱单位数','B2B供货状态','可售ATP(2025-10-31)']
data = [[s[0], s[1], s[2], s[3], s[4], s[5], s[11] if s[11] is not None else '—', s[12],
         '供货中' if s[11] is not None else '停售(2025-10-31起)', M.atp_available(s[0]) if s[11] is not None else 0] for s in D['skus']]
style_sheet(ws, hdr, data, [10,20,9,10,7,9,12,11,20,16],
 '棉朵BloomBaby · 附件02 B2B供货目录与可售库存（2025-10-31快照）',
 notes=['口径说明：①B2B供货价为PL-2025Q4 USD基准批发价，区域币种按附件05换算；②可售ATP=杭州仓+B2B专用库可售结存（草稿创建时点快照）；③停售SKU不得进入草稿（SO-06）。'])
ws2 = wb.create_sheet('等级折扣系数')
hdr2 = ['客户等级','价格系数','说明']
data2 = [['A','0.95','价格表价×0.95'],['B','0.97','价格表价×0.97'],['C','1.00','价格表价×1.00']]
style_sheet(ws2, hdr2, data2, [10,10,40], '棉朵BloomBaby · 客户等级价格系数（SO-02引用）')
wb.save(os.path.join(ATT, '附件02_SKU供货目录与B2B价格表.xlsx'))

# ---------- 附件03 客户主数据与商务条款 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '客户商务档案'
hdr = ['客户编码','客户名称','币种','客户等级','账期','价格表','默认Incoterm','授信额度USD','客户状态','销售负责人']
data = [[c[0], c[1], c[4], c[5], M.terms_label(c), c[8], 'FOB Shanghai', c[7], c[11], c[12]] for c in D['customers'] if c[0] in ('C-NA01','C-EU01','C-MX01')]
style_sheet(ws, hdr, data, [10,20,6,8,9,14,14,12,10,10],
 '棉朵BloomBaby · 附件03 客户商务档案（本批RFQ涉及3家）',
 notes=['口径说明：①币种/账期/价格表/Incoterm以客户档案为准；②草稿单价=价格表价（客户币种）×等级系数，四舍五入2位（SO-02/03）；③客户期望单价不进入定价，仅作核对参考。'])
wb.save(os.path.join(ATT, '附件03_客户主数据与商务条款.xlsx'))

# ---------- 附件04 可售库存ATP ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '可售库存ATP'
hdr = ['SKU编码','商品名称','可售ATP(2025-10-31)','口径说明']
data = [[s[0], s[1], M.atp_available(s[0]), '杭州仓+B2B专用库可售结存；草稿不锁库存，仅作参考标注' if s[11] is not None else '停售SKU可售=0'] for s in D['skus']]
style_sheet(ws, hdr, data, [10,20,16,60],
 '棉朵BloomBaby · 附件04 可售库存ATP（2025-10-31快照）',
 notes=['口径说明：①ATP为草稿创建时点快照，各草稿独立标注不跨草稿累计（草稿未锁库存）；②qty>ATP标注"超可售库存需排产确认"（SO-07）；③停售SKU可售ATP=0且不得入草稿。'])
wb.save(os.path.join(ATT, '附件04_可售库存ATP.xlsx'))

# ---------- 附件05 草稿创建规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '草稿创建规则'
hdr = ['规则编号','规则名称','口径','说明']
rules = [
 ['SO-01','草稿单号','格式SO-DRAFT-YYYYMM-XXX，按RFQ接收顺序编号；本批3张=SO-DRAFT-202510-001/002/003','草稿单号不占正式订单号段'],
 ['SO-02','单价取价','单价=价格表价（客户币种，附件02/05换算）×客户等级系数（A0.95/B0.97/C1.00），四舍五入2位小数；客户期望单价仅作核对参考不进入定价','取价顺序：专属协议价>价格表价，本批无专属协议价'],
 ['SO-03','币种与金额','币种=客户档案币种；行金额=数量×单价（客户币种）；订单金额=Σ行金额；USD参考金额=Σ行金额折USD（EUR×7.80÷7.10、MXN×0.41÷7.10、GBP×1.27）','授信参考用USD折算'],
 ['SO-04','MOQ与箱规校验','行数量<MOQ（SKU档位×客户等级）→标注"低于起订量需并单或审批"；数量非箱规整数倍→标注"需换算确认"；不剔除行','草稿可含条件行但须标注'],
 ['SO-05','账期与Incoterm','账期=客户档案账期；Incoterm默认FOB Shanghai，客户指定优先但仅限FOB Shanghai/FOB Ningbo/EXW Hangzhou/CIF可承接条款，其他条款标注"需物流确认"','DDP等需物流确认'],
 ['SO-06','SKU有效性','SKU须在B2B供货目录且供货状态=供货中；停售/目录外SKU从草稿剔除并在核对清单注明原因与建议','BB-Rain已停售'],
 ['SO-07','交期与库存提示','草稿有效期=创建日2025-10-31+14天=2025-11-14；ATP仅供参考不锁库存，qty>ATP标注"超可售库存需排产确认"；不对客户承诺具体交期，仅标注RFQ目标交期','草稿不产生库存占用'],
]
style_sheet(ws, hdr, rules, [10,16,95,40],
 '棉朵BloomBaby · 附件05 销售订单草稿创建规则 SO-01~07',
 notes=['说明：①草稿SO经销售经理审批后方可转正式订单；②条件标注行不阻止草稿生成，但须在审批备注中体现；③本批3张RFQ对应3张草稿。'])
wb.save(os.path.join(ATT, '附件05_销售订单草稿创建规则.xlsx'))

# ---------- deliverable 草稿包 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '草稿单总览'
hdr = ['草稿单号','来源RFQ','客户','币种','等级','账期','Incoterm','要求交期','草稿有效期至','行数','剔除行数','订单金额(币种)','USD参考金额','状态']
data = [[d_['dno'], d_['rfq'], d_['cname'], d_['ccy'], d_['tier'], d_['terms'], d_['incoterm'],
         d_['req_delivery'], VALID_UNTIL, len(d_['lines']), len(d_['removed']),
         d_['total_ccy'], d_['total_usd'], '草稿待审批'] for d_ in DRAFTS]
data.append(['合计','—','—','—','—','—','—','—','—', sum(len(d_['lines']) for d_ in DRAFTS),
             sum(len(d_['removed']) for d_ in DRAFTS), '—', round(sum(d_['total_usd'] for d_ in DRAFTS),2), '—'])
style_sheet(ws, hdr, data, [20,13,18,6,6,9,16,11,12,6,8,15,14,10],
 '棉朵BloomBaby · 销售订单草稿包 · 草稿单总览（创建日2025-10-31）',
 notes=['口径：单价=价格表价×等级系数（A0.95/B0.97/C1.00）；USD参考金额按附件05汇率折算；草稿有效期至2025-11-14，过期需重建。'], freeze=4)

ws = wb.create_sheet('草稿单明细')
hdr = ['草稿单号','行号','SKU','商品名称','数量','单位','单价(币种)','行金额(币种)','USD参考金额','MOQ','箱规','ATP','条件核对']
data = []
for d_ in DRAFTS:
    for i, l in enumerate(d_['lines'], 1):
        data.append([d_['dno'], i, l['sku'], l['name'], l['qty'], l['unit'], l['price'], l['amt'],
                     l['amt_usd'], l['moq'], l['ctn'], l['atp'], l['checks']])
style_sheet(ws, hdr, data, [20,5,10,20,8,6,11,13,12,7,7,8,60],
 '棉朵BloomBaby · 草稿单明细（含条件标注）', freeze=4)

ws = wb.create_sheet('剔除与条件清单')
hdr = ['草稿单号','类型','SKU','数量','事项','规则依据','建议动作']
data = []
for d_ in DRAFTS:
    for r in d_['removed']:
        data.append([d_['dno'], '剔除行', r['sku'], r['qty'], r['reason'], 'SO-06',
                     '客户更换供货中SKU或放弃该行后重提'])
    for f in d_['flags']:
        data.append([d_['dno'], '条件标注', f['sku'], f['qty'], f['flag'],
                     'SO-04/05/07', '审批时逐项确认后放行'])
style_sheet(ws, hdr, data, [20,8,10,8,60,12,40],
 '棉朵BloomBaby · 草稿剔除与条件清单')

ws = wb.create_sheet('口径说明')
notes = [
 '1. 草稿创建日2025-10-31，草稿有效期至2025-11-14（SO-07）；草稿不锁库存、不产生授信占用。',
 '2. 单价=价格表价（客户币种）×等级系数：A×0.95、B×0.97、C×1.00，四舍五入2位小数（SO-02）；区域币种换算EUR=USD×0.91、MXN=USD×17.32。',
 '3. 币种/账期/Incoterm以客户档案为准；客户期望单价仅作核对参考，显著偏离（<0.9或>1.1倍）标注需销售确认。',
 '4. 停售/目录外SKU从草稿剔除（SO-06）：BB-Rain×48（停售）、ZZ-404×10（不在供货目录）。',
 '5. MOQ/箱规/ATP/期望价偏离/Incoterm异常均为条件标注行，不阻止草稿生成，须在审批备注体现。',
 '6. USD参考金额=Σ行金额折USD（EUR×7.80÷7.10、MXN×0.41÷7.10）；ATP为2025-10-31快照，各草稿独立标注不累计。',
 '7. 全部草稿经销售经理审批后方可转正式订单；本包数字可由附件01~05独立复算。',
]
for i, n in enumerate(notes, 1):
    ws.cell(i, 1, n).alignment = WRAP
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '销售订单草稿包.xlsx'))

# ---------- derived.json ----------
json.dump(dict(drafts=[dict(dno=d_['dno'], rfq=d_['rfq'], cust=d_['cust'], cname=d_['cname'],
                            ccy=d_['ccy'], tier=d_['tier'], terms=d_['terms'], incoterm=d_['incoterm'],
                            req_delivery=d_['req_delivery'], lines=d_['lines'], removed=d_['removed'],
                            flags=d_['flags'], total_ccy=d_['total_ccy'], total_usd=d_['total_usd'])
                   for d_ in DRAFTS],
               total_lines=sum(len(d_['lines']) for d_ in DRAFTS),
               total_removed=sum(len(d_['removed']) for d_ in DRAFTS),
               total_flags=sum(len(d_['flags']) for d_ in DRAFTS)),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('done. drafts:', len(DRAFTS), 'lines:', sum(len(d_["lines"]) for d_ in DRAFTS))
