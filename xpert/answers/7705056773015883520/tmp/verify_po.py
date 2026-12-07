#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# T8 阶段1盲答：12张PO按R1~R10/S1~S2核验
import openpyxl, json
from datetime import date, timedelta

BASE = '/Users/pray/project/xpert/answers/7705056773015883520'
ORDER_DATE = date(2025,11,3)
REQ_FIELDS = ['PO草稿号','供应商编码','供应商名称','SKU编码','SKU名称','数量','单位','单价(USD)','币种','金额(USD)','要求到货日','付款条款','贸易条款','采购用途','申请单号','申请部门','目的仓']

# 附件02框架合同
wb2 = openpyxl.load_workbook(f'{BASE}/attachments/附件02_供应商框架合同与协议价.xlsx', data_only=True)
ws = wb2['框架合同总览']; rows = list(ws.iter_rows(values_only=True))
hi = next(i for i,r in enumerate(rows) if r and r[0]=='供应商编码')
CONTRACT = {}
for r in rows[hi+1:]:
    if r and r[0]: CONTRACT[r[0]] = dict(name=r[1], scope=str(r[3]), pay=str(r[4]), trade=str(r[5]), prod=int(r[6]))
ws = wb2['协议价目表']; rows = list(ws.iter_rows(values_only=True))
hi = next(i for i,r in enumerate(rows) if r and r[0]=='供应商编码')
PRICE = {}
for r in rows[hi+1:]:
    if r and r[0] and r[2]: PRICE[(r[0],r[2])] = dict(price=float(r[4]), moq=int(r[6]))

# 附件03建议补货量
wb3 = openpyxl.load_workbook(f'{BASE}/attachments/附件03_库存与补货测算.xlsx', data_only=True)
ws = wb3['库存与补货测算']; rows = list(ws.iter_rows(values_only=True))
hi = next(i for i,r in enumerate(rows) if r and r[0]=='SKU编码')
RESTOCK = {}
for r in rows[hi+1:]:
    if r and r[0] and r[0]!='SKU编码': RESTOCK[r[0]] = float(r[7])

# 附件01 PO草稿
wb1 = openpyxl.load_workbook(f'{BASE}/attachments/附件01_采购订单草稿清单.xlsx', data_only=True)
ws = wb1['PO草稿清单']; rows = list(ws.iter_rows(values_only=True))
hi = next(i for i,r in enumerate(rows) if r and r[0]=='PO草稿号')
PO = []
hdr = rows[hi]
for r in rows[hi+1:]:
    if not r or not r[0]: continue
    PO.append(dict(zip(hdr, r)))

LOGI = {'FBA美西':17,'FBA欧洲':28,'墨西哥海外仓':32}

def parse_date(s):
    s=str(s).strip()
    for f in ('%Y-%m-%d','%Y/%m/%d'):
        try: return date(*[int(x) for x in s.replace('-','/').split('/')])
        except: pass
    return None

results=[]
for p in PO:
    pid=p['PO草稿号']; sup=p['供应商编码']; sku=p['SKU编码']; qty=float(p['数量']); price=float(p['单价(USD)']); amt=float(p['金额(USD)'])
    req=parse_date(p['要求到货日']); wh=p['目的仓']
    c=CONTRACT[sup]; pr=PRICE[(sup,sku)]
    fails=[]; holds=[]
    # R1 必填15项（实际17列含名称等，核心15项：PO号/供应商编码/SKU/数量/单位/单价/币种/金额/要求到货日/付款条款/贸易条款/采购用途/申请单号/申请部门/目的仓）
    core=['PO草稿号','供应商编码','SKU编码','数量','单位','单价(USD)','币种','金额(USD)','要求到货日','付款条款','贸易条款','采购用途','申请单号','申请部门','目的仓']
    missing=[k for k in core if p.get(k) in (None,'',' ')]
    if missing: fails.append(('R1','必填字段缺失:'+','.join(missing)))
    # R2 SKU范围
    if sku not in c['scope'].split('/'): fails.append(('R2',f'SKU {sku} 不在 {sup} 合同范围 {c["scope"]}'))
    # R3 MOQ
    if qty < pr['moq']: fails.append(('R3',f'数量{qty:.0f}<MOQ{pr["moq"]}'))
    # R4 协议价
    if price > pr['price'] + 0.001: fails.append(('R4',f'单价{price}>{pr["price"]}协议价，超{price-pr["price"]:.2f}'))
    # R5 需求量
    lim = RESTOCK[sku]*1.2
    if qty > lim + 0.001: holds.append(('R5',f'数量{qty:.0f}>建议补货{RESTOCK[sku]:.0f}×1.2={lim:.0f}，须需求中心书面确认'))
    # R6 付款条款
    if str(p['付款条款']).strip() != c['pay'].strip(): fails.append(('R6',f'付款条款不一致：PO="{p["付款条款"]}" vs 合同="{c["pay"]}"'))
    # R7 贸易条款
    if str(p['贸易条款']).strip() != c['trade'].strip(): fails.append(('R7',f'贸易条款不一致'))
    # R8 金额勾稽
    if abs(qty*price-amt) > 0.011: fails.append(('R8',f'金额{amt}≠{qty}×{price}={qty*price:.2f}'))
    # R9 ETA
    eta = ORDER_DATE + timedelta(days=c['prod']+LOGI[wh])
    feas = eta <= req
    if not feas: holds.append(('R9',f'最早ETA {eta} > 要求到货 {req}（生产{c["prod"]}天+物流{LOGI[wh]}天）'))
    # 判定
    if fails: verdict='退回补正'
    elif holds: verdict='暂缓'
    else: verdict='可提交'
    # R10 分级
    if amt < 30000: tier='T1'; chain='采购经理1级签批'; sla='2个工作日'
    elif amt < 150000: tier='T2'; chain='采购经理复核+采购总监'; sla='3个工作日'
    else: tier='T3'; chain='采购总监→财务总监→总经理'; sla='5个工作日'
    results.append(dict(pid=pid,sup=sup,supname=p['供应商名称'],sku=sku,qty=qty,price=price,amt=amt,req=str(req),wh=wh,
                        verdict=verdict,fails=fails,holds=holds,eta=str(eta),feas=feas,tier=tier,chain=chain,sla=sla,
                        prod=c['prod'],logi=LOGI[wh]))
    print(f"{pid} {sup}/{sku} {qty:.0f}@{price} amt={amt:.0f} req={req} wh={wh} ETA={eta} -> {verdict} {tier} fails={[f[0] for f in fails]} holds={[h[0] for h in holds]}")
    for f_ in fails: print('   FAIL',f_)
    for h in holds: print('   HOLD',h)

json.dump(results, open('/tmp/t8_result.json','w'), ensure_ascii=False, indent=1, default=str)
print('\n可提交:', [r['pid'] for r in results if r['verdict']=='可提交'])
print('暂缓:', [(r['pid'],[h[0] for h in r['holds']]) for r in results if r['verdict']=='暂缓'])
print('退回:', [(r['pid'],[f[0] for f in r['fails']]) for r in results if r['verdict']=='退回补正'])
