#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467470499620 执行商品渠道下架（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 批次召回级全渠道同步下架执行与核验。
# 执行令 DELIST-2026-0117（引审批 APP-2026-0031），T+0=2026-01-17 12:00；
# 12 SKU × 渠道矩阵（自营36链接+天猫14+京东12=62；门店POS 86家）；
# 库存锁定 5,480=3,200+980+815+485；一轮线上60/62、门店84/86，处置闭环后100%。
# 样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

def pc(a, b, d=1):
    return round(a / b * 100, d)

# ============ 1. 执行令与SKU范围（附件01数据源） ============
T0 = '2026-01-17 12:00'
EXEC_ID = 'DELIST-2026-0117'
APPROVAL_ID = 'APP-2026-0031'

# (sku, 品名, 圈定层级, 自营仓, 天猫协同仓, 京东仓配, 门店合计, 批次/说明)
SKUS = [
    ('DB02-NB', '棉柔纸尿裤NB码',   'L1 问题批次直接关联',       420, 130, 110, 40, '批次B20260102金属异物投诉'),
    ('DB02-S',  '棉柔纸尿裤S码',    'L1 问题批次直接关联',       380, 120, 100, 45, '批次B20260102'),
    ('DB02-M',  '棉柔纸尿裤M码',    'L1 问题批次直接关联',       360, 115,  95, 50, '批次B20260102'),
    ('DB02-L',  '棉柔纸尿裤L码',    'L2 同产线A2关联',           300,  90,  80, 35, '产线A2同批次延伸'),
    ('DB03-M',  '柔薄纸尿裤M码',    'L3 同原料供应商SUP-07关联', 280,  80,  70, 30, '无纺布供应商SUP-07'),
    ('DB03-L',  '柔薄纸尿裤L码',    'L3 同原料供应商SUP-07关联', 260,  75,  65, 25, '无纺布供应商SUP-07'),
    ('DB03-XL', '柔薄纸尿裤XL码',   'L3 同原料供应商SUP-07关联', 240,  70,  60, 20, '无纺布供应商SUP-07'),
    ('DB05-S',  '学步训练裤S码',    'L2 同产线A2相邻批次待复核', 230,  65,  55, 30, '产线A2批次B20251228待复核'),
    ('DB05-M',  '学步训练裤M码',    'L2 同产线A2相邻批次待复核', 210,  60,  50, 55, '产线A2批次B20251228待复核'),
    ('WP01-80', '婴儿手口湿巾80抽', 'L3 同原料供应商SUP-07关联', 250,  90,  70, 80, '水刺无纺布供应商SUP-07'),
    ('WP01-20', '婴儿手口湿巾20抽', 'L3 同原料供应商SUP-07关联', 180,  60,  45, 60, '水刺无纺布供应商SUP-07'),
    ('WS01-T',  '洗发沐浴二合一试用装', 'L2 同产线A2关联',        90,  25,  15, 15, '产线A2灌装'),
]
N_SKU = len(SKUS)                                          # 12
STOCK = {s[0]: dict(zip(['自营仓', '天猫协同仓', '京东仓配', '门店'], s[3:7])) for s in SKUS}
SKU_TOTAL = {s[0]: sum(s[3:7]) for s in SKUS}
WH_TOTAL = {w: sum(STOCK[k][w] for k in STOCK) for w in ['自营仓', '天猫协同仓', '京东仓配', '门店']}
STOCK_ALL = sum(WH_TOTAL.values())
assert (WH_TOTAL['自营仓'], WH_TOTAL['天猫协同仓'], WH_TOTAL['京东仓配'], WH_TOTAL['门店']) == (3200, 980, 815, 485)
assert STOCK_ALL == 5480

# ============ 2. 在售链接台账（附件02数据源） ============
FRONTS = ['官网', 'APP', '小程序']
FRONT_CODE = {'官网': 'WEB', 'APP': 'APP', '小程序': 'MP'}
COMBOS = [
    ('TM-COMBO-01', '纸尿裤NB+S组合装', ['DB02-NB', 'DB02-S'], '聚划算会场资源位缓存'),
    ('TM-COMBO-02', '纸尿裤M+湿巾80抽套装', ['DB02-M', 'WP01-80'], '常规搜索/详情'),
]
links = []                                                 # (渠道, 前端/入口, 链接ID, SKU覆盖, 类型, 一轮状态, 终态)
for s in SKUS:
    sku = s[0]
    for f in FRONTS:
        links.append(['自营商城', f, f'OW-{sku}-{FRONT_CODE[f]}', sku, '单品链接', '已下架', '已下架'])
for s in SKUS:
    sku = s[0]
    st = '残余-会场缓存' if sku == '__never__' else '已下架'
    links.append(['天猫旗舰', '天猫店', f'TM-{sku}', sku, '单品链接', st, '已下架'])
for cid, cname, covered, exp in COMBOS:
    one = '残余-会场缓存' if cid == 'TM-COMBO-01' else '已下架'
    links.append(['天猫旗舰', '天猫店', cid, '+'.join(covered), '组合装链接（CHK-04连带）', one, '已下架'])
for s in SKUS:
    sku = s[0]
    one = '残余-频道缓存' if sku == 'DB02-M' else '已下架'
    links.append(['京东旗舰', '京东店', f'JD-{sku}', sku, '单品链接', one, '已下架'])

CH_LINKS = {}
for r in links:
    CH_LINKS[r[0]] = CH_LINKS.get(r[0], 0) + 1
assert CH_LINKS == {'自营商城': 36, '天猫旗舰': 14, '京东旗舰': 12}
N_LINKS = len(links)                                       # 62
RESIDUAL = [r for r in links if r[5].startswith('残余')]
assert [r[2] for r in RESIDUAL] == ['TM-COMBO-01', 'JD-DB02-M']
ONLINE_PASS1 = N_LINKS - len(RESIDUAL)                     # 60
ONLINE_RATE1 = pc(ONLINE_PASS1, N_LINKS)                   # 96.8

# ============ 3. 门店清单（附件04数据源，确定性生成规则） ============
NOSTOCK = {3, 17, 29, 41, 55, 67, 79, 85}                  # 8家无货
def region(i):
    if i <= 30: return '华东'
    if i <= 52: return '华南'
    if i <= 70: return '华北'
    return '西南'
def stype(i):
    if i % 7 == 0: return '旗舰店'
    if i % 4 == 0: return '快闪店'
    return '标准店'
def pos_ver(i):
    if i == 31: return 'V2.3'
    if i % 9 == 0: return 'V3.0'
    return 'V3.2'
stores = []
for i in range(1, 87):
    sid = f'S-{i:03d}'
    has = i not in NOSTOCK
    raw = 5 + (i * 7) % 4 if has else 0                    # 5~8件波动
    stores.append(dict(id=sid, region=region(i), type=stype(i), pos=pos_ver(i),
                       has=has, stock=raw))
# 摊平修正使有货店库存合计=485（raw合计505，前20家有货店各-1）
diff = sum(s['stock'] for s in stores) - WH_TOTAL['门店']                        # 505-485=20
adj = 0
for s in stores:
    if diff > 0 and s['has'] and s['stock'] > 1:
        s['stock'] -= 1; diff -= 1; adj += 1
        if diff == 0: break
assert diff == 0 and adj == 20
assert sum(s['stock'] for s in stores) == WH_TOTAL['门店'] == 485
assert sum(1 for s in stores if s['has']) == 78 and len(stores) == 86
for s in stores:
    if s['id'] == 'S-031':
        s['sync'] = '未同步-版本过低'; s['fix'] = '次日09:20升级V3.0并手动导入拦截包'
    elif s['id'] == 'S-058':
        s['sync'] = '未同步-断网';     s['fix'] = '次日10:05网络恢复后手动同步'
    else:
        s['sync'] = '已同步';         s['fix'] = '—'
STORE_PASS1 = sum(1 for s in stores if s['sync'] == '已同步')   # 84
STORE_RATE1 = pc(STORE_PASS1, len(stores))                      # 97.7
assert STORE_PASS1 == 84
N_STOCK_STORES = sum(1 for s in stores if s['has'])             # 78

# ============ 4. 在途订单联动（附件01登记） ============
INFLIGHT = {'自营商城': 20, '天猫旗舰': 15, '京东旗舰': 12}
assert sum(INFLIGHT.values()) == 47
N_INFLIGHT = 47

print('SKU', N_SKU, '| 链接', N_LINKS, CH_LINKS, '| 一轮线上', ONLINE_PASS1, '=', ONLINE_RATE1, '%')
print('库存', STOCK_ALL, WH_TOTAL, '| 门店', len(stores), '有货', N_STOCK_STORES, '一轮', STORE_PASS1, '=', STORE_RATE1, '%')
print('在途', N_INFLIGHT, INFLIGHT)

# ============ 5. 附件01 下架执行令与SKU范围 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '执行令要素'
write_title(ws, '棉朵BloomBaby · 附件01 下架执行令与SKU范围 · 执行令要素', 4)
ws.append([])
hdr = ['要素', '内容', '口径/来源', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
el = [
 ['执行令编号', EXEC_ID, '质量委员会签发', '召回级下架执行依据'],
 ['引审批单', APPROVAL_ID, '下架审批流三级审批已批准', '监管责令召回级'],
 ['触发事由', '纸尿裤NB-DB02批次B20260102金属异物投诉', '客诉升级+送检确认', '升级全渠道召回级下架'],
 ['签发/生效时点', f'{T0}（T+0）', '系统时间戳', '全部SLA以此为基准'],
 ['执行责任', '渠道运营中心渠道下架执行经理', '执行令指派', '配合：平台对接组/门店运营组/仓储物流组'],
 ['下架范围', f'{N_SKU}个SKU（L1问题批次4款+L2同产线3款+L3同供应商5款）', '见「SKU范围」表', '组合装含下架SKU按CHK-04连带下架'],
 ['渠道矩阵', '自营商城（官网/APP/小程序）+天猫旗舰+京东旗舰+线下门店POS', '执行令附件', '共4类渠道6个执行面'],
 ['SLA标准', '线上T+2h执行、T+4h残余清零；门店T+24h拦截生效', '附件05 CHK规则', '核验判定见附件05'],
]
for r in el:
    ws.append(r)
autowidth(ws, [14, 56, 26, 34]); wrap_all(ws, ws.max_row - len(el) + 1)

ws2 = wb.create_sheet('SKU范围')
write_title(ws2, f'棉朵BloomBaby · 附件01 · 下架SKU范围（{N_SKU}个，按圈定层级分组）', 6)
ws2.append([])
hdr2 = ['SKU', '品名', '圈定层级', '批次/关联说明', '渠道覆盖', '备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for s in SKUS:
    ws2.append([s[0], s[1], s[2], s[7], '自营3前端+天猫+京东+门店POS',
                '在库合计%d件（附件03）' % SKU_TOTAL[s[0]]])
ws2.append(['合计', f'{N_SKU}个SKU', '—', '—', '—', f'在库合计{STOCK_ALL:,}件'])
autowidth(ws2, [10, 20, 30, 30, 30, 26]); wrap_all(ws2, ws2.max_row - N_SKU)

ws3 = wb.create_sheet('渠道SLA矩阵')
write_title(ws3, '棉朵BloomBaby · 附件01 · 渠道清单与SLA矩阵', 5)
ws3.append([])
hdr3 = ['渠道', '执行面', '对象', 'SLA', '核验方式']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
sla = [
 ['自营商城', '官网/APP/小程序', '单品链接36条', 'T+2h执行、T+4h残余清零', 'CHK-01~03页面核验+CHK-05库存锁定'],
 ['天猫旗舰', '天猫店', '单品12条+组合装2条=14条', 'T+2h执行、T+4h残余清零', '同左；会场资源位缓存按CHK-07扫描'],
 ['京东旗舰', '京东店', '单品链接12条', 'T+2h执行、T+4h残余清零', '同左；PLUS频道页缓存按CHK-07扫描'],
 ['线下门店', 'POS 86家', '12 SKU扫码拦截规则', 'T+24h拦截生效', 'CHK-06扫码拦截核验'],
]
for r in sla:
    ws3.append(r)
autowidth(ws3, [12, 20, 34, 26, 50]); wrap_all(ws3, ws3.max_row - len(sla) + 1)

ws4 = wb.create_sheet('在途联动')
write_title(ws4, '棉朵BloomBaby · 附件01 · 在途订单联动登记', 4)
ws4.append([])
hdr4 = ['渠道', '已付款未发货订单(单)', '处置', '责任']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for ch, n in INFLIGHT.items():
    ws4.append([ch, n, '拦截转退款（在途核验组执行）', '在途订单核验组'])
ws4.append(['合计', N_INFLIGHT, '本任务仅登记联动结果，不展开分流明细', '—'])
autowidth(ws4, [12, 22, 44, 20]); wrap_all(ws4, ws4.max_row - len(INFLIGHT))
wb.save(os.path.join(ATT, '附件01_下架执行令与SKU范围.xlsx')); print('att01 done')

# ============ 6. 附件02 渠道在售链接台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '链接明细'
write_title(ws, f'棉朵BloomBaby · 附件02 渠道在售链接台账 · 链接明细（{N_LINKS}条）', 7)
ws.append([])
hdr = ['渠道', '前端/入口', '链接ID', 'SKU覆盖', '类型', '下架前状态', '核验关注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
focus = {'TM-COMBO-01': '含DB02-NB/DB02-S，CHK-04连带；聚划算会场资源位有缓存入口',
         'TM-COMBO-02': '含DB02-M/WP01-80，CHK-04连带下架',
         'JD-DB02-M': '京东PLUS频道页有缓存镜像入口，CHK-07扫描关注'}
for r in links:
    ws.append([r[0], r[1], r[2], r[3], r[4], '在售', focus.get(r[2], '常规搜索/详情')])
autowidth(ws, [10, 12, 20, 22, 24, 12, 56]); wrap_all(ws, ws.max_row - len(links) + 1)

ws2 = wb.create_sheet('渠道汇总')
write_title(ws2, '棉朵BloomBaby · 附件02 · 渠道链接汇总', 4)
ws2.append([])
hdr2 = ['渠道', '链接数', '构成', '备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
sm = [
 ['自营商城', CH_LINKS['自营商城'], '12 SKU×3前端（官网/APP/小程序）', '自有系统一键下架'],
 ['天猫旗舰', CH_LINKS['天猫旗舰'], '12条单品+2条组合装', '组合装TM-COMBO-01/02按CHK-04连带'],
 ['京东旗舰', CH_LINKS['京东旗舰'], '12条单品链接', 'JD-DB02-M有PLUS频道缓存入口'],
 ['合计', N_LINKS, '线上在售链接', '门店POS拦截不计链接，见附件04'],
]
for r in sm:
    ws2.append(r)
autowidth(ws2, [12, 10, 44, 50]); wrap_all(ws2, ws2.max_row - len(sm) + 1)
wb.save(os.path.join(ATT, '附件02_渠道在售链接台账.xlsx')); print('att02 done')

# ============ 7. 附件03 库存与可售状态表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = 'SKU库存明细'
write_title(ws, '棉朵BloomBaby · 附件03 库存与可售状态表 · SKU×仓别在库明细（下架前快照）', 8)
ws.append([])
hdr = ['SKU', '品名', '自营仓(件)', '天猫协同仓(件)', '京东仓配(件)', '门店合计(件)', 'SKU合计(件)', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in SKUS:
    st = STOCK[s[0]]
    ws.append([s[0], s[1], st['自营仓'], st['天猫协同仓'], st['京东仓配'], st['门店'], SKU_TOTAL[s[0]], s[7]])
ws.append(['合计', f'{N_SKU}个SKU', WH_TOTAL['自营仓'], WH_TOTAL['天猫协同仓'], WH_TOTAL['京东仓配'],
           WH_TOTAL['门店'], STOCK_ALL, f'执行后全部冻结可售=0（CHK-05）'])
autowidth(ws, [10, 20, 12, 14, 12, 12, 12, 40]); wrap_all(ws, ws.max_row - N_SKU)

ws2 = wb.create_sheet('仓别汇总与锁定要求')
write_title(ws2, '棉朵BloomBaby · 附件03 · 仓别汇总与库存锁定要求', 5)
ws2.append([])
hdr2 = ['仓别', '在库(件)', '占比(%)', '锁定要求', '执行方式']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
wh_rows = [
 ['自营仓', WH_TOTAL['自营仓'], pc(WH_TOTAL['自营仓'], STOCK_ALL), '冻结可售=0', 'WMS批次锁定，覆盖官网/APP/小程序'],
 ['天猫协同仓', WH_TOTAL['天猫协同仓'], pc(WH_TOTAL['天猫协同仓'], STOCK_ALL), '冻结可售=0', '菜鸟协同仓库存冻结指令'],
 ['京东仓配', WH_TOTAL['京东仓配'], pc(WH_TOTAL['京东仓配'], STOCK_ALL), '冻结可售=0', '京东仓配冻结+前台不可售'],
 ['门店合计', WH_TOTAL['门店'], pc(WH_TOTAL['门店'], STOCK_ALL), '冻结可售=0+货架撤标', '78家有货店POS库存锁定+8家无货店仅拦截'],
 ['合计', STOCK_ALL, 100.0, 'CHK-05判定：全仓可售=0', '—'],
]
for r in wh_rows:
    ws2.append(r)
autowidth(ws2, [14, 10, 10, 24, 56]); wrap_all(ws2, ws2.max_row - len(wh_rows) + 1)
wb.save(os.path.join(ATT, '附件03_库存与可售状态表.xlsx')); print('att03 done')

# ============ 8. 附件04 门店POS清单与同步状态 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '门店清单'
write_title(ws, f'棉朵BloomBaby · 附件04 门店POS清单与同步状态 · 门店明细（{len(stores)}家）', 8)
ws.append([])
hdr = ['店号', '区域', '店型', 'POS版本', '有货标记', '在库件数(12SKU合计)', '拦截规则包同步状态', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in stores:
    note = ''
    if s['id'] == 'S-031':
        note = 'POS版本低于规则包要求V3.0，拦截包未接收'
    elif s['id'] == 'S-058':
        note = '门店前夜断网，离线未同步'
    elif not s['has']:
        note = '无库存仍下发拦截规则（防再进货销售）'
    ws.append([s['id'], s['region'], s['type'], s['pos'], '有货' if s['has'] else '无货',
               s['stock'], s['sync'], note])
autowidth(ws, [8, 8, 10, 10, 10, 18, 18, 48]); wrap_all(ws, ws.max_row - len(stores) + 1)

ws2 = wb.create_sheet('门店汇总')
write_title(ws2, '棉朵BloomBaby · 附件04 · 门店汇总（区域/店型/版本/有货）', 4)
ws2.append([])
hdr2 = ['维度', '分类', '家数', '备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
reg = {}
for s in stores:
    reg[s['region']] = reg.get(s['region'], 0) + 1
typ = {}
for s in stores:
    typ[s['type']] = typ.get(s['type'], 0) + 1
ver = {}
for s in stores:
    ver[s['pos']] = ver.get(s['pos'], 0) + 1
smy = ([['区域', k, v, ''] for k, v in reg.items()]
       + [['店型', k, v, ''] for k, v in typ.items()]
       + [['POS版本', k, v, '规则包要求≥V3.0' if k == 'V2.3' else ''] for k, v in sorted(ver.items())]
       + [['有货标记', '有货', N_STOCK_STORES, '门店在库合计%d件' % WH_TOTAL['门店']],
          ['有货标记', '无货', len(stores) - N_STOCK_STORES, '仍下发拦截规则防再进货'],
          ['合计', '—', len(stores), '']])
for r in smy:
    ws2.append(r)
autowidth(ws2, [10, 12, 8, 40]); wrap_all(ws2, ws2.max_row - len(smy) + 1)
wb.save(os.path.join(ATT, '附件04_门店POS清单与同步状态.xlsx')); print('att04 done')

# ============ 9. 附件05 下架核验规则与SLA标准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核验规则CHK'
write_title(ws, '棉朵BloomBaby · 附件05 下架核验规则与SLA标准（CHK-01~08）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '判定/输出']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['CHK-01', '搜索不可见', '各渠道前台按SKU号/品名/批次关键词搜索，不返回在售结果（含会场、频道、推荐位入口）', '每条链接逐项核验'],
 ['CHK-02', '详情页不可购', '商品详情页访问返回已下架/不可售，或直接404/跳转缺货页；加购按钮不可用', '每条链接逐项核验'],
 ['CHK-03', '购物车与收藏拦截', '下架前已加购/收藏的链接，结算时拦截并提示商品已下架', '抽查已加购测试账号'],
 ['CHK-04', '组合品连带', '含任一下架SKU的组合装/套装/赠品关联链接整链接下架（平台不支持组合内部分下架）', '组合装链接计入核验对象总数'],
 ['CHK-05', '库存锁定', '全部仓别（自营仓/平台协同仓/门店）下架SKU可售库存=0，在库转入冻结状态', '按SKU×仓别核验，合计5,480件'],
 ['CHK-06', 'POS扫码拦截', '门店POS扫下架SKU条码弹拦截提示、禁止结算；拦截规则包下发至全部86家门店（含无货店，防再进货销售）', '逐店核验规则包同步状态'],
 ['CHK-07', '残余曝光扫描与处置', '一轮核验后扫描会场资源位/频道页/推荐位缓存；发现的缓存类残余不判执行失败，记残余事件，T+4h内（≤16:00）清缓存并复核', '残余事件须记录链接ID/位置/处置时点'],
 ['CHK-08', '复核与报告', 'T+24h（次日12:00）二轮复核：CHK-01~07全项通过后签发《全渠道下架执行核验报告》；任一未过继续挂起', '复核全绿方可签发'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 20, 88, 40]); wrap_all(ws, ws.max_row - len(rules) + 1)

ws2 = wb.create_sheet('SLA与判定')
write_title(ws2, '棉朵BloomBaby · 附件05 · SLA标准与达标判定', 4)
ws2.append([])
hdr2 = ['SLA项', '目标', '豁免/处置规则', '判定标准']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
sla2 = [
 ['线上链接下架', 'T+2h（14:00）下架执行完成，目标达标率100%', '缓存类残余按CHK-07豁免至T+4h清零，记残余事件', '一轮达标率+残余T+4h内清零→判「达标（含残余处置）」'],
 ['门店POS拦截', 'T+24h（次日12:00）86家全部生效', '未生效门店处置后须复核通过', '复核86/86→判达标'],
 ['库存锁定', 'T+2h全仓可售=0', '无豁免', '5,480件全冻结→判达标'],
 ['在途联动', '与在途核验组联动登记', '分流处置由在途核验组执行', '登记47单联动结果即完成本任务义务'],
]
for r in sla2:
    ws2.append(r)
autowidth(ws2, [14, 40, 44, 48]); wrap_all(ws2, ws2.max_row - len(sla2) + 1)
wb.save(os.path.join(ATT, '附件05_下架核验规则与SLA标准.xlsx')); print('att05 done')

# ============ 10. deliverable《全渠道下架执行核验报告.xlsx》 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '执行总览'
write_title(ws, '棉朵BloomBaby · 全渠道下架执行核验报告 · 执行总览', 4)
ws.append([])
hdr = ['项目', '内容', '口径/来源', '结论']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ov = [
 ['执行令/审批', f'{EXEC_ID} / {APPROVAL_ID}', '附件01执行令要素', '监管责令召回级'],
 ['触发事由', '纸尿裤NB-DB02批次B20260102金属异物投诉', '附件01', '升级全渠道召回级下架'],
 ['下架范围', f'{N_SKU}个SKU（L1×4/L2×3/L3×5）', '附件01 SKU范围表', '组合装2条按CHK-04连带'],
 ['渠道矩阵', '自营3前端+天猫+京东+门店POS 86家', '附件01渠道SLA矩阵', '4类渠道6个执行面'],
 ['核验对象', f'线上链接{N_LINKS}条+门店POS {len(stores)}家+库存{STOCK_ALL:,}件', '附件02/03/04', '—'],
 ['总体结论', 'SLA三项全部达标；CHK-01~08复核全项通过', 'T+24h二轮复核', '次日12:30签发'],
]
for r in ov:
    ws.append(r)
autowidth(ws, [14, 52, 30, 34]); wrap_all(ws, ws.max_row - len(ov) + 1)

ws2 = wb.create_sheet('渠道核验明细')
write_title(ws2, '棉朵BloomBaby · 核验报告 · 渠道核验明细（线上62条逐条+门店86家汇总）', 7)
ws2.append([])
hdr2 = ['渠道', '前端/入口', '链接ID/对象', 'SKU覆盖', '一轮T+2h状态', '处置时点', '终态(T+24h)']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
fix_t = {'TM-COMBO-01': '14:35清会场缓存+强制下架', 'JD-DB02-M': '14:52清PLUS频道缓存+强制下架'}
for r in links:
    ws2.append([r[0], r[1], r[2], r[3], r[5], fix_t.get(r[2], '—'), r[6]])
# 门店汇总行
ws2.append(['线下门店', 'POS 86家', '拦截规则包', '12 SKU', f'生效{STORE_PASS1}/{len(stores)}={STORE_RATE1}%（S-031版本过低/S-058断网）',
            '09:20/10:05手动处置', f'{len(stores)}/{len(stores)}=100%'])
autowidth(ws2, [10, 12, 20, 22, 44, 26, 14]); wrap_all(ws2, ws2.max_row - len(links))

ws3 = wb.create_sheet('残余曝光与处置')
write_title(ws3, '棉朵BloomBaby · 核验报告 · 残余曝光与未生效处置闭环', 6)
ws3.append([])
hdr3 = ['事件', '位置/对象', '根因', '处置', '处置时点', '复核结果']
ws3.append(hdr3); style_header(ws3, ws3.max_row, len(hdr3))
res = [
 ['残余曝光-1', 'TM-COMBO-01（天猫组合装）', '聚划算会场资源位缓存，主链接下架后缓存入口仍可点击', '平台清会场缓存+强制下架', '14:35（≤T+4h 16:00）', '复核不可见/不可购'],
 ['残余曝光-2', 'JD-DB02-M（京东单品）', '京东PLUS频道页缓存镜像仍可访问', '平台清频道缓存+强制下架', '14:52（≤T+4h 16:00）', '复核不可见/不可购'],
 ['门店未生效-1', 'S-031（华南/标准店）', 'POS版本V2.3低于规则包要求V3.0，拦截包未接收', '升级POS至V3.0并手动导入拦截包', '次日09:20', '扫码拦截复核通过'],
 ['门店未生效-2', 'S-058（华北/标准店）', '门店前夜断网，离线未同步规则包', '网络恢复后手动同步拦截包', '次日10:05', '扫码拦截复核通过'],
]
for r in res:
    ws3.append(r)
autowidth(ws3, [14, 26, 48, 34, 20, 24]); wrap_all(ws3, ws3.max_row - len(res) + 1)

ws4 = wb.create_sheet('库存锁定核验')
write_title(ws4, '棉朵BloomBaby · 核验报告 · 库存锁定核验（CHK-05）', 7)
ws4.append([])
hdr4 = ['SKU', '品名', '自营仓冻结', '天猫协同仓冻结', '京东仓配冻结', '门店冻结', '可售(全仓)']
ws4.append(hdr4); style_header(ws4, ws4.max_row, len(hdr4))
for s in SKUS:
    st = STOCK[s[0]]
    ws4.append([s[0], s[1], st['自营仓'], st['天猫协同仓'], st['京东仓配'], st['门店'], 0])
ws4.append(['合计', f'{N_SKU}个SKU', WH_TOTAL['自营仓'], WH_TOTAL['天猫协同仓'], WH_TOTAL['京东仓配'],
            WH_TOTAL['门店'], 0])
autowidth(ws4, [10, 20, 12, 14, 12, 10, 12]); wrap_all(ws4, ws4.max_row - N_SKU)

ws5 = wb.create_sheet('SLA与复核结论')
write_title(ws5, '棉朵BloomBaby · 核验报告 · SLA判定与二轮复核结论', 5)
ws5.append([])
hdr5 = ['SLA项', '目标', '实际结果', '判定', '依据']
ws5.append(hdr5); style_header(ws5, ws5.max_row, len(hdr5))
concl = [
 ['线上链接下架', 'T+2h 100%（缓存残余豁免至T+4h）', f'一轮{ONLINE_PASS1}/{N_LINKS}={ONLINE_RATE1}%，残余2起14:52前清零', '达标（含残余处置）', 'CHK-01~03/CHK-07'],
 ['门店POS拦截', f'T+24h {len(stores)}家全部生效', f'一轮{STORE_PASS1}/{len(stores)}={STORE_RATE1}%，处置后复核{len(stores)}/{len(stores)}', '达标', 'CHK-06'],
 ['库存锁定', 'T+2h全仓可售=0', f'{STOCK_ALL:,}件全冻结', '达标', 'CHK-05'],
 ['组合品连带', '含下架SKU组合装整链接下架', 'TM-COMBO-01/02已下架', '达标', 'CHK-04'],
 ['在途联动', '已付款未发货订单联动登记', f'{N_INFLIGHT}单（自营20/天猫15/京东12）拦截转退款', '已登记', '附件01联动事项'],
 ['二轮复核', 'T+24h CHK-01~08全项通过', '次日12:00复核全绿', '通过', 'CHK-08'],
]
for r in concl:
    ws5.append(r)
ws5.append([])
ws5.append(['签发信息', f'报告签发：次日12:30，渠道下架执行经理→质量委员会；执行洞察：2起残余均为平台缓存位（会场资源位/频道镜像），建议清缓存列入下架预案默认动作；S-031暴露POS版本治理缺口（V3.0以下无法接收规则包），建议POS版本台账下限管控。', '', '', ''])
autowidth(ws5, [14, 38, 50, 16, 20]); wrap_all(ws5, ws5.max_row - len(concl) - 1)
wb.save(os.path.join(DEL, '全渠道下架执行核验报告.xlsx')); print('deliverable done')

# ============ 11. stats.json ============
stats = dict(
    exec_id=EXEC_ID, approval_id=APPROVAL_ID, t0=T0,
    n_sku=N_SKU,
    skus=[dict(sku=s[0], name=s[1], level=s[2], stock=dict(zip(['自营仓', '天猫协同仓', '京东仓配', '门店'], s[3:7])),
               total=SKU_TOTAL[s[0]], note=s[7]) for s in SKUS],
    wh_total=WH_TOTAL, stock_all=STOCK_ALL,
    n_links=N_LINKS, ch_links=CH_LINKS,
    combos=[dict(id=c[0], name=c[1], covered=c[2]) for c in COMBOS],
    residual=[dict(id=r[2], channel=r[0], kind=r[5]) for r in RESIDUAL],
    residual_fix={'TM-COMBO-01': '14:35清会场缓存+强制下架', 'JD-DB02-M': '14:52清PLUS频道缓存+强制下架'},
    online_pass1=ONLINE_PASS1, online_rate1_pct=ONLINE_RATE1,
    n_stores=len(stores), n_stock_stores=N_STOCK_STORES, n_nostock=len(stores) - N_STOCK_STORES,
    nostock_ids=sorted(f'S-{i:03d}' for i in NOSTOCK),
    store_pass1=STORE_PASS1, store_rate1_pct=STORE_RATE1,
    store_fail={s['id']: dict(sync=s['sync'], pos=s['pos'], fix=s['fix'], region=s['region'], type=s['type'])
                for s in stores if s['sync'] != '已同步'},
    store_stock_total=sum(s['stock'] for s in stores),
    inflight=INFLIGHT, n_inflight=N_INFLIGHT,
    sla=dict(online_exec='T+2h(14:00)', residual_clear='T+4h(16:00)', store='T+24h(次日12:00)'),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
