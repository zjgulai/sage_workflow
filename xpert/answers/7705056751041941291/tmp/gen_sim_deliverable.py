#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 阶段1盲答交付物：《支付状态核验表》xlsx（59单逐单核验+异常清单+统计+口径）
import openpyxl, json
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = '/Users/pray/project/xpert/answers/7705056751041941291'
OUT = f'{BASE}/simulation/attempt_deliverable.xlsx'
results = json.load(open(f'{BASE}/tmp/verify_results.json'))

# 订单主数据补充（下单时间/支付方式/发货状态/买家风险）
wb = openpyxl.load_workbook(f'{BASE}/attachments/附件01_待核验订单清单.xlsx', data_only=True)
ws = wb.active
meta = {}
for row in ws.iter_rows(min_row=4, values_only=True):
    if not row[0] or str(row[0])=='合计' or not str(row[0]).startswith(('AMZ','TT','ML','SF')): continue
    oid = row[0]
    meta[oid] = dict(site=row[2], ot=row[3], payway=row[5], gw=row[6], goods=row[7], freight=row[8],
                     tax=row[9], disc=row[10], paid=row[11], ccy=row[12], ship_st=row[14], ship_dt=row[15], brisk=row[18])

DISPOSE = {
 'PAY-01':'向支付网关调单补流水；确认是否绕过网关',
 'PAY-02':'以网关事实为准回写渠道状态；资金类矛盾升级财务',
 'PAY-03':'核对是否含税费/附加费/平台券抵扣',
 'PAY-04':'向网关核实结算币种配置',
 'PAY-05':'催办扣款/取消重下/评估库存释放',
 'PAY-06':'立即发起重复扣款退款，通知买家',
 'PAY-07':'冲正重复扣款，核查退款链路',
 'PAY-08':'回写渠道状态，通知结算组',
}
ABNORMAL_NOTE = {
 'AMZ-US-251028-001':'网关存在2笔成功capture（TXN-2025-90001重复扣款第二笔+TXN-2025-00041发货后扣款），触发PAY-06',
 'AMZ-US-251029-003':'auth成功（TXN-2025-00052,330.62USD）未capture，已发货2025-10-31，快照时capture缺失>24h，触发PAY-05',
 'AMZ-US-251029-004':'refund成功（TXN-2025-90002,244.81USD,10-30 15:40）早于capture成功（TXN-2025-00055,10-31 08:20），触发PAY-07',
 'AMZ-DE-251030-002':'capture被void（TXN-2025-00069，渠道侧重复授权冲突），按PAY-CH-01视为未扣款；渠道仍标已支付，触发PAY-02',
 'TT-US-251028-013':'escrow_hold为pending（TXN-2025-90004买家未完成支付），下单2025-10-28 15:47距快照>24h未自动取消，触发PAY-05',
 'TT-UK-251029-011':'存在部分退款成功流水（TXN-2025-90003,25.53GBP）但渠道状态仍为已付款，触发PAY-08',
 'TT-UK-251030-007':'escrow_hold金额68.74GBP vs 订单实付70.74GBP，差2.00>1.00（备注：平台券抵扣2.00未同步），触发PAY-03',
 'ML-MX-251029-013':'charge流水币种USD（TXN-2025-00102）≠订单币种MXN，触发PAY-04',
 'SF-US-251028-021':'附件02无任何流水记录，渠道标已支付，触发PAY-01+PAY-02',
 'SF-EU-251029-015':'capture金额103.36EUR vs 实付100.16EUR，差3.20>1.00（备注含未明附加费），触发PAY-03',
}

wb2 = openpyxl.Workbook()
hfill = PatternFill('solid', fgColor='D9E1F2')
p0fill = PatternFill('solid', fgColor='FCE4EC')
p1fill = PatternFill('solid', fgColor='FFF3E0')
p2fill = PatternFill('solid', fgColor='FFFDE7')
thin = Border(*[Side(style='thin', color='BFBFBF')]*4)
def style(ws, widths, start=2):
    for c in ws[1]:
        c.font = Font(bold=True); c.fill = hfill; c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='center')
    for row in ws.iter_rows(min_row=start):
        for c in row:
            c.border = thin; c.alignment = Alignment(wrap_text=True, vertical='top')
    for i,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.freeze_panes = 'A2'

# Sheet1 核验表
ws = wb2.active; ws.title = '支付状态核验表'
ws.append(['棉朵BloomBaby · 支付状态核验表（快照2025-11-03 10:00 UTC+8；下单窗口2025-10-28~11-02；共59单）'])
ws.append(['订单号','渠道','站点/国家','下单时间','渠道支付状态','支付方式','实付金额','币种','发货状态','网关推导状态','核验结论','命中规则','处置建议','备注'])
VERDICT_FILL = {'异常-P0':p0fill,'异常-P1':p1fill,'异常-P2':p2fill,'豁免-COD':PatternFill('solid',fgColor='E8F5E9')}
for r in sorted(results, key=lambda x: x['oid']):
    m = meta[r['oid']]
    disp = '；'.join(DISPOSE[x] for x in dict.fromkeys(r['rules'])) if r['rules'] else '—'
    remark = ABNORMAL_NOTE.get(r['oid'],'')
    if r['verdict']=='核验通过' and r['oid']=='AMZ-US-251029-002':
        remark = '渠道支付失败与网关两次auth failed一致；发货状态=已发货（2025-11-02）与支付失败并存，履约联动超出PAY-01~08核验范围，建议转风控/履约复核'
    row = [r['oid'], r['channel'], m['site'], m['ot'], r['cstatus'], m['payway'], m['paid'], r['ccy'],
           m['ship_st'], r['gw_status'], r['verdict'], '、'.join(dict.fromkeys(r['rules'])) if r['rules'] else '—', disp, remark]
    ws.append(row)
    if r['verdict'] in VERDICT_FILL:
        for c in ws[ws.max_row]: c.fill = VERDICT_FILL[r['verdict']]
style(ws, [18,15,10,17,11,11,10,7,9,12,10,14,44,60], start=3)

# Sheet2 异常订单清单
ws2 = wb2.create_sheet('异常订单清单')
ws2.append(['棉朵BloomBaby · 异常订单清单（10单：P0×4、P1×5、P2×1；另豁免-COD×1见核验表）'])
ws2.append(['订单号','渠道','核验结论','违规等级','命中规则','事实描述','处置建议','实付金额','币种'])
for r in sorted(results, key=lambda x: x['oid']):
    if r['verdict'].startswith('异常'):
        m = meta[r['oid']]
        worst = 'P0' if 'P0' in r['verdict'] else ('P1' if 'P1' in r['verdict'] else 'P2')
        ws2.append([r['oid'], r['channel'], r['verdict'], worst, '、'.join(dict.fromkeys(r['rules'])),
                    ABNORMAL_NOTE.get(r['oid'], r['note']), '；'.join(DISPOSE[x] for x in dict.fromkeys(r['rules'])), m['paid'], r['ccy']])
        fill = {'P0':p0fill,'P1':p1fill,'P2':p2fill}[worst]
        for c in ws2[ws2.max_row]: c.fill = fill
ws2.append([])
ws2.append(['豁免说明','ML-MX-251030-009 为MercadoLibre货到付款(COD)单，无网关流水属正常，按PAY-CH-03豁免PAY-01，核验结论=豁免-COD','—','—','—','—','—','1101.78','MXN'])
style(ws2, [18,15,10,9,14,80,50,10,7], start=3)

# Sheet3 统计汇总
ws3 = wb2.create_sheet('统计汇总')
ws3.append(['棉朵BloomBaby · 统计汇总（分母=待核验订单59单；快照2025-11-03 10:00）'])
ws3.append(['统计维度','分组','数量','占比','备注'])
from collections import Counter
tot = len(results)
# 核验结论
for k in ['核验通过','异常-P0','异常-P1','异常-P2','豁免-COD']:
    n = sum(1 for r in results if r['verdict']==k)
    ws3.append(['按核验结论', k, n, f'{n}/{tot}={n/tot*100:.2f}%', ''])
# 渠道支付状态
for k,v in Counter(r['cstatus'] for r in results).most_common():
    ws3.append(['按渠道支付状态', k, v, f'{v}/{tot}={v/tot*100:.2f}%', '渠道侧申报状态分布'])
# 命中规则
rh = Counter()
for r in results:
    for rule in set(r['rules']): rh[rule]+=1
for k in sorted(rh):
    ws3.append(['按命中规则', k, rh[k], f'{rh[k]}/{tot}={rh[k]/tot*100:.2f}%', DISPOSE[k]])
# 按渠道
for ch in sorted(set(r['channel'] for r in results)):
    sub=[r for r in results if r['channel']==ch]
    n_ab = sum(1 for r in sub if r['verdict'].startswith('异常'))
    ws3.append(['按渠道', ch, len(sub), f'{len(sub)}/{tot}={len(sub)/tot*100:.2f}%', f'异常{n_ab}单'])
ws3.append([])
ws3.append(['口径备注','异常订单10单命中规则合计11条（SF-US-251028-021同时命中PAY-01+PAY-02）','—','—','—'])
style(ws3, [14,16,8,16,60], start=3)

# Sheet4 口径说明
ws4 = wb2.create_sheet('口径说明')
notes = [
 '1. 核验范围：附件01全部59笔B2C订单（下单窗口2025-10-28~11-02），快照时点2025-11-03 10:00 UTC+8；支付网关流水91条覆盖57单（COD单豁免无流水属正常）。',
 '2. 网关推导状态按附件03状态映射：已支付/已付款=存在成功扣款/托管流水；支付处理中=授权成功未扣款且在窗口内；待付款=未完成支付或COD；支付失败=最新授权失败；已退款=退款成功≥实付；部分退款=0<退款<实付。TT渠道"已支付"口径映射为"已付款"。',
 '3. PAY-01口径说明：支付失败/待付款状态本身由网关failed/pending流水定义，存在支付类流水记录即证明经网关路由；PAY-01按"无任何支付类流水记录"判定（实捕案例：SF-US-251028-021零流水却标已支付）。',
 '4. 金额容差：成功扣款/托管金额=订单实付金额，容差±0.01原币；差异>1.00→P1，≤1.00→P2（PAY-03）。TT-UK-251030-007差2.00（平台券抵扣未同步）与SF-EU-251029-015差3.20（未明附加费）均>P1阈值。',
 '5. 时效基准：以快照2025-11-03 10:00计时；TT待付款>24h应自动取消（PAY-CH-02/PAY-05）；Stripe auth>7天、PayPal>29天、Amazon auth>30天未capture；Amazon已发货订单capture缺失>24h。近期下单（TT-US-251102-002约13h、AMZ-UK-251102-001约25h未达阈值）不判违规。',
 '6. COD豁免：ML-MX-251030-009为货到付款单，无网关流水属正常，按PAY-CH-03豁免PAY-01，结论=豁免-COD。',
 '7. 重复扣款判定口径：同一订单成功capture/escrow_hold/charge笔数>1（auth+capture为正常两段式不计）；退款-扣款冲突按时间序判定（退款成功早于扣款成功），先扣款后退款的正常售后不违规。',
 '8. 边界提示：AMZ-US-251029-002渠道"支付失败"与网关两次auth failed一致，核验通过；但其发货状态=已发货（2025-11-02）与支付失败并存，履约放行联动不在PAY-01~08范围，建议转风控复核。',
 '9. 全部结论可由附件01订单主数据+附件02流水91条+附件03渠道规则+附件04核验规则独立复算；未虚构流水或状态。',
]
for i,t in enumerate(notes,1): ws4.cell(row=i,column=1,value=t)
ws4.column_dimensions['A'].width = 130
for row in ws4.iter_rows():
    for c in row: c.alignment = Alignment(wrap_text=True, vertical='top')

wb2.save(OUT)
print('saved', OUT)
