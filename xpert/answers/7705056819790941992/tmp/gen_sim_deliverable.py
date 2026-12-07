#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# T7 阶段1盲答交付物：《临期风险识别与清理建议表》xlsx
import json
from collections import Counter, defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = '/Users/pray/project/xpert/answers/7705056819790941992'
res = json.load(open('/tmp/t7_result.json'))

wb = Workbook()
hfill = PatternFill('solid', fgColor='D9E1F2')
expf = PatternFill('solid', fgColor='FFCDD2'); hi_f = PatternFill('solid', fgColor='FFE0B2')
mid_f = PatternFill('solid', fgColor='FFF9C4'); att_f = PatternFill('solid', fgColor='E1F5FE')
ok_f = PatternFill('solid', fgColor='E8F5E9')
thin = Border(*[Side(style='thin', color='BFBFBF')]*4)
LVF = {'过期':expf,'高危临期':hi_f,'临期':mid_f,'关注':att_f,'正常':ok_f}

def style(ws, widths, start=2):
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = hfill; c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='center')
    for row in ws.iter_rows(min_row=start):
        for c in row:
            c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='top')
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'

ORDER = {'过期':0,'高危临期':1,'临期':2,'关注':3,'正常':4}
res_sorted = sorted(res, key=lambda r:(ORDER[r['g']], r['sku'], r['bid']))

# Sheet1 批次分级明细（41批全量）
ws = wb.active; ws.title = '批次分级明细'
ws.append(['棉朵BloomBaby · 《临期风险识别与清理建议表》——41批次逐一分级（基准日2025-11-01，LX-03口径）'])
ws.append(['批次号','SKU编码','商品名称','生产日期','到期日期','距到期(天)','风险分级','杭州仓','FBA美西','FBA欧洲','墨西哥仓','在途','未售合计','四仓在库','SKU周均销量','可售天数','到期前无法售完','预计到期剩余量(件)'])
for r in res_sorted:
    ws.append([r['bid'],r['sku'],r['name'],r['prod'],r['exp'],r['days'],r['g'],
               int(r['hz']),int(r['fma']),int(r['fme']),int(r['mx']),int(r['tr']),int(r['unsold']),
               int(r['four']),r['vel'],r['sell_days'],'是' if r['cannot'] else '—',
               int(r['remain']) if r['days']>0 else '—'])
    for c in ws[ws.max_row]: c.fill = LVF[r['g']]
style(ws, [14,9,20,11,11,9,9,8,9,9,9,8,9,9,10,9,14,14], start=3)

# Sheet2 分级汇总
ws2 = wb.create_sheet('分级汇总')
ws2.append(['棉朵BloomBaby · 临期风险分级汇总（LX-03；分母=41个有保质期SKU批次）'])
ws2.append(['风险分级','判定口径(距到期天数)','批次数','未售量(件)','占批次比','渠道处置口径(LX-06)'])
cnt = Counter(r['g'] for r in res); qty = defaultdict(float)
for r in res: qty[r['g']] += r['unsold']
info = {'过期':'<0天：禁止销售立即下架，报废/退货评估','高危临期':'≤90天：暂停常规销售转清理通道',
        '临期':'90~180天：可正常销售须周监控','关注':'180~365天：正常运营',
        '正常':'>365天：正常运营'}
for g in ['过期','高危临期','临期','关注','正常']:
    ws2.append([g, info[g], cnt[g], int(qty[g]), f"{cnt[g]/41*100:.1f}%", info[g].split('：')[1]])
    for c in ws2[ws2.max_row]: c.fill = LVF[g]
ws2.append(['合计','—',41,int(sum(qty.values())),'100%','—'])
for c in ws2[ws2.max_row]: c.font = Font(bold=True)
ws2.append([])
ws2.append(['按SKU×分级交叉（未售量件）','','','','',''])
ws2.append(['SKU','过期','高危临期','临期','关注','正常','合计'])
for sku in ['BS-300','CM-50','FW-80','NB-DB01','NB-DB02','NB-Pull']:
    row = [sku]+[int(sum(r['unsold'] for r in res if r['sku']==sku and r['g']==g)) for g in ['过期','高危临期','临期','关注','正常']]
    row.append(int(sum(r['unsold'] for r in res if r['sku']==sku)))
    ws2.append(row)
style(ws2, [10,40,8,12,9,50], start=3)

# Sheet3 过期批次处置清单
ws3 = wb.create_sheet('过期批次处置清单')
ws3.append(['棉朵BloomBaby · 过期批次处置清单（8批/794件；LX-06立即下架+LX-07报废评估+WH-03隔离）'])
ws3.append(['批次号','SKU','商品名称','到期日期','距到期(天)','杭州仓','FBA美西','FBA欧洲','墨西哥仓','在途','未售合计','处置动作','时限'])
expired = [r for r in res_sorted if r['g']=='过期']
for r in expired:
    ws3.append([r['bid'],r['sku'],r['name'],r['exp'],r['days'],int(r['hz']),int(r['fma']),int(r['fme']),int(r['mx']),int(r['tr']),int(r['unsold']),
                '①全渠道立即下架停售（含在途拦截）；②杭州仓移入效期隔离区双人复核、禁止对外发货；③FBA侧平台自动移除并计移除费，我方同步下架ASIN对应批次；④墨西哥仓隔离走当地报废合规流程；⑤评估供应商退货可行性',
                '发现即下架（24h内）；月度报废评审；退货评估7个工作日'])
    for c in ws3[ws3.max_row]: c.fill = expf
ws3.append(['合计','','','', '', sum(int(r['hz']) for r in expired), sum(int(r['fma']) for r in expired), sum(int(r['fme']) for r in expired), sum(int(r['mx']) for r in expired), sum(int(r['tr']) for r in expired), int(sum(r['unsold'] for r in expired)),'','',''])
for c in ws3[ws3.max_row]: c.font = Font(bold=True)
style(ws3, [14,9,20,11,9,8,9,9,9,8,9,80,24], start=3)

# Sheet4 高危临期与临期清理建议
ws4 = wb.create_sheet('高危临期与临期清理建议')
ws4.append(['棉朵BloomBaby · 高危临期(3批/579件)+临期(3批/726件)清理建议（LX-04周转测算+LX-07清理通道）'])
ws4.append(['批次号','SKU','商品名称','风险分级','距到期(天)','未售合计','四仓在库','SKU周均销量','可售天数','可售天数vs距到期','到期前无法售完','预计到期剩余量','清理建议'])
SUG = {
 'BS-300-2311':'暂停常规销售转清理通道；优先渠道调拨消化（墨西哥仓/杭州仓长库龄优先）；距到期仅19天须加速',
 'CM-50-2312':'暂停常规销售转清理通道；折扣清仓或跨仓调拨；距到期44天可售完但仍须清理通道处置',
 'FW-80-2311':'暂停常规销售转清理通道；到期前无法售完（可售19.3天>距到期7天）预计剩余132件，须立即折扣清仓+渠道调拨双管齐下，残值风险最高',
 'BS-300-2402':'可正常销售+周监控；满减/套装促销加速周转；距到期103天余量充足',
 'CM-50-2403':'可正常销售+周监控；满减/套装促销；距到期127天',
 'FW-80-2402':'可正常销售+周监控；满减/套装促销；距到期109天',
}
for r in res_sorted:
    if r['g'] not in ('高危临期','临期'): continue
    cmp_ = '无法售完' if r['cannot'] else '可售完'
    ws4.append([r['bid'],r['sku'],r['name'],r['g'],r['days'],int(r['unsold']),int(r['four']),r['vel'],r['sell_days'],f"{r['sell_days']} vs {r['days']}",cmp_,int(r['remain']) if r['days']>0 else '—',SUG[r['bid']]])
    for c in ws4[ws4.max_row]: c.fill = LVF[r['g']]
style(ws4, [14,9,20,9,9,9,9,10,9,14,12,12,80], start=3)

# Sheet5 FBA混储口径与FEFO
ws5 = wb.create_sheet('FBA口径与FEFO说明')
ws5.append(['棉朵BloomBaby · FBA混储效期监控口径与FEFO拣货要求（LX-05+附件04 WH-01~04）'])
ws5.append(['主题','说明'])
rows5 = [
 ('FBA混储口径(LX-05)','FBA仓混储，平台按先进先出(FIFO)核销；批次在FBA侧归集为ERP装箱台账口径（WH-04装箱记录批次号）；FBA到期移除由平台执行，我方按ASIN级监控Seller Central Expiration报告+平台Removal通知，不以FBA侧批次粒度直接管控。'),
 ('FBA监控动作','Amazon US/EU双监控：平台Expiration报告+我方ERP批次台账；距到期≤90天商品设置促销加速；过期由平台自动移除并计移除费，我方同步下架ASIN对应批次；在途批次到仓前核对生产日期，到期日<到仓日+30天的批次拒收或折价。'),
 ('FEFO拣货(WH-01)','出库拣货一律按FEFO（First Expired First Out）：同SKU多批次在库时优先出库到期日最早批次——杭州仓/线下及自营仓（Shopify/TikTok/MercadoLibre）适用；FBA侧由平台FIFO核销，我方装箱时按批次归集保证ERP口径可追溯。'),
 ('入库验收(WH-02)','入库必扫生产日期批次标签；到期日距到仓日<180天的批次入库时WMS标记「临期」——本次BS-300-2411（379天）、CM-50-2412（404天）等新品批次距到期>180天正常入库，临期批次须标记管理。'),
 ('过期隔离(WH-03)','过期批次物理隔离至「效期隔离区」，双人复核后按月报废评审；禁止过期批次对外发货——本次8个过期批次794件全部适用。'),
 ('渠道差异化要求','Shopify临期批次挂「清仓」标签限时折扣；TikTok临期批次退出达人专场转自营清仓；MercadoLibre西语「pronto vencimiento」标签促销；杭州仓按FEFO拣货+月度报废评审。'),
 ('本次监控结论','41批次中14批进入处置视野（过期8+高危3+临期3）；纸尿裤系3个SKU全部批次距到期>180天（最早NB-Pull-2307为259天）属关注/正常，无清理压力；洗护/消耗品系（BS-300/CM-50/FW-80）为风险集中区，过期+高危+临期合计14批/2099件。'),
]
for r in rows5: ws5.append(list(r))
style(ws5, [22,120], start=3)

# Sheet6 口径说明
ws6 = wb.create_sheet('口径说明')
notes = [
 '1. 判定对象=各SKU批次未售在库（四仓在库+在途，LX-01）；已售批次按FIFO核销不纳入。',
 '2. 到期日=生产日期+保质期月数按月加算；距到期天数=到期日−2025-11-01，负数=已过期（LX-02）。本表「距到期(天)」直接采用附件02台账值并复核一致。',
 '3. 风险分级（LX-03）：过期<0天；高危临期≤90天；临期90~180天；关注180~365天；正常>365天。边界值：FW-80-2311距到期7天→高危临期；BS-300-2402距到期103天→临期；NB-Pull-2307距到期259天→关注。',
 '4. 周转测算（LX-04）：可售天数=批次四仓在库量（杭州+FBA美西+FBA欧洲+墨西哥，不含在途）÷SKU周均销量×7；可售天数>距到期天数→标记「到期前无法售完」；预计到期剩余量=四仓在库−距到期天数÷7×周均销量（下限0）。周均销量=近4周周均（附件03口径）。',
 '5. 唯一「到期前无法售完」批次=FW-80-2311：距到期7天、可售19.32天、预计到期剩余132件（四仓207−7÷7×75=132）。其余高危/临期批次可售天数均远小于距到期天数。',
 '6. 处置口径：过期→全渠道立即下架+在途拦截+效期隔离区+月度报废评审+供应商退货评估；高危临期→暂停常规销售转清理通道（折扣清仓/渠道调拨优先墨西哥仓/杭州仓长库龄）；临期→可正常销售周监控+满减/套装促销；关注→正常运营季度复核。',
 '7. 渠道要求（附件04）：Amazon临期≤90天促销加速+平台Removal移除过期；Shopify清仓标签；TikTok退出达人专场；MercadoLibre西语临期标签；在途到仓前核对生产日期，到期日<到仓日+30天拒收或折价。',
 '8. 历史参照（附件05）：2025年1-10月报废量级60-95件/月、调拨/折扣清仓并行，提示效期管理为持续性工作；本次过期794件集中于BS-300/CM-50/FW-80三款24个月保质期SKU的2023年批次。',
 '9. 全部数量可由附件01~05独立复算；未虚构批次或销量记录；SKU汇总表交叉验证与附件02「SKU汇总」页一致（8581件）。',
]
for i,t in enumerate(notes,1): ws6.cell(row=i,column=1,value=t)
ws6.column_dimensions['A'].width = 135
for row in ws6.iter_rows():
    for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')

wb.save(f'{BASE}/simulation/attempt_deliverable.xlsx')
print('saved')
