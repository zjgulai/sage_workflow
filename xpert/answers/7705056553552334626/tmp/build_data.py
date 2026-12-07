#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056553552334626 · 国际履约工作流/计算跨境履约时效（B2）
场景：棉朵BloomBaby海外运营中心，基准日2025-11-01。
双11(11-08~11-21,14天)+黑五(11-28~12-02,5天)共19天大促备货发货，
测算9个渠道×市场从下单到妥投端到端时效，识别SLA超时风险与在途缺口。
口径：端到端=拣货+头程+清关+末端；峰值调整=拣货×系数(平台仓1.3/第三方1.8)
+末端+1天+清关+1天(清关>0)；件/单=1.2；在途覆盖=(现货+在途)÷大促日均出库件数。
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

# ============ 大促日历与参数 ============
DAYS_D11, DAYS_BF, DAYS_PROMO = 14, 5, 19
UNIT_PER_ORDER = 1.2          # 件/单
PICK_COEF_PLATFORM, PICK_COEF_3RD = 1.3, 1.8   # 拣货峰值系数
LAST_MILE_ADD, CUSTOMS_ADD = 1.0, 1.0          # 末端+1天、清关+1天

# ============ 渠道×市场×模式×仓（9行） ============
# (渠道市场, 模式, 仓, 拣货, 头程, 清关, 末端, SLA天, 仓型系数用平台仓?)
ROUTES = [
 ('Amazon US','FBA平台履约','FBA美西',1.5,0,0,3,5,True),
 ('Amazon DE','FBA平台履约','FBA欧洲',1.5,0,0,3,5,True),
 ('Amazon UK','FBM自发货(欧洲仓)','FBA欧洲',1.0,10,3,4,7,False),
 ('独立站Shopify US','FBM自发货海运','杭州仓',1.0,18,3,5,14,False),
 ('独立站Shopify EU(法/意/荷)','FBM自发货海运','杭州仓',1.0,16,4,6,10,False),
 ('TikTok Shop US','FBM自发货空运','杭州仓',1.0,5,2,4,7,False),
 ('TikTok Shop UK','FBM自发货(欧洲仓)','FBA欧洲',1.0,10,3,4,10,False),
 ('Mercado Libre MX','FBT海外仓履约','墨西哥仓',1.0,0,0,3,3,True),
 ('独立站墨西哥西语站','FBM自发货海运直邮','杭州仓',1.0,12,5,4,21,False),
]
WAREHOUSE_CAP = {'FBA美西':3000,'FBA欧洲':1800,'墨西哥仓':600,'杭州仓':2200}  # 日拣货能力件数

# ============ 大促订单预测（双11日均/黑五日均 单量） ============
FORECAST = {
 'Amazon US':(1850,1200),'Amazon DE':(420,300),'Amazon UK':(180,120),
 '独立站Shopify US':(260,180),'独立站Shopify EU(法/意/荷)':(90,60),
 'TikTok Shop US':(380,250),'TikTok Shop UK':(150,100),
 'Mercado Libre MX':(540,380),'独立站墨西哥西语站':(45,30),
}
ROUTE_NAME = {r[0]:r[0] for r in ROUTES}

def orders_total(ch):
    d11,bf = FORECAST[ch]
    return d11*DAYS_D11 + bf*DAYS_BF          # 总单量(19天)
def units_total(ch):
    return orders_total(ch)*UNIT_PER_ORDER    # 总件数

# 仓→渠道映射（在途覆盖与拣货负荷用）
WH_CHANNELS = {
 'FBA美西':['Amazon US'],
 'FBA欧洲':['Amazon DE','Amazon UK','TikTok Shop UK'],
 '墨西哥仓':['Mercado Libre MX'],
 '杭州仓':['独立站Shopify US','独立站Shopify EU(法/意/荷)','TikTok Shop US','独立站墨西哥西语站'],
}
# 库存（2025-10-31快照）
STOCK = {'FBA美西':(8420,12000,'2025-11-15'),'FBA欧洲':(6180,8500,'2025-11-22'),
         '墨西哥仓':(3050,4200,'2025-11-10'),'杭州仓':(18600,0,'—')}

# ============ 时效计算 ============
def e2e_std(r):
    return r[3]+r[4]+r[5]+r[6]
def e2e_peak(r):
    coef = PICK_COEF_PLATFORM if r[8] else PICK_COEF_3RD
    pick = r[3]*coef
    leg = r[4] + (r[5]+CUSTOMS_ADD if r[5]>0 else 0) + (r[6]+LAST_MILE_ADD)
    return pick + leg

rows=[]
for r in ROUTES:
    name,mode,wh,pick,leg,customs,last,sla,isplat = r
    std=e2e_std(r); peak=e2e_peak(r)
    rows.append(dict(name=name,mode=mode,wh=wh,pick=pick,leg=leg,customs=customs,
                     last=last,sla=sla,std=round(std,2),peak=round(peak,2),
                     std_gap=round(std-sla,2),peak_gap=round(peak-sla,2),
                     std_ok=std<=sla,peak_ok=peak<=sla,isplat=isplat))

# ============ 拣货负荷（双11/黑五日均件数 vs 能力） ============
def wh_daily_units(wh, which):
    """which: 'd11' 双11日均 or 'bf' 黑五日均 → 件数/日"""
    tot=0
    for ch in WH_CHANNELS[wh]:
        d11,bf=FORECAST[ch]
        daily = d11 if which=='d11' else bf
        tot += daily*UNIT_PER_ORDER
    return tot
pick_rows=[]
for wh,chs in WH_CHANNELS.items():
    d11u=wh_daily_units(wh,'d11'); bfu=wh_daily_units(wh,'bf')
    cap=WAREHOUSE_CAP[wh]
    pick_rows.append(dict(wh=wh,chs='、'.join(chs),d11=d11u,bf=bfu,cap=cap,
                          d11_load=round(d11u/cap*100,1),bf_load=round(bfu/cap*100,1)))

# ============ 在途覆盖 ============
cover_rows=[]
for wh,(onhand,intransit,eta) in STOCK.items():
    # 大促总件数与日均出库
    tot_units=sum(units_total(ch) for ch in WH_CHANNELS[wh])
    daily_avg=tot_units/DAYS_PROMO
    avail=onhand+intransit
    cover_days=avail/daily_avg
    gap=DAYS_PROMO-cover_days
    cover_rows.append(dict(wh=wh,chs='、'.join(WH_CHANNELS[wh]),onhand=onhand,intransit=intransit,
                           eta=eta,tot_units=tot_units,daily=round(daily_avg,1),
                           avail=avail,cover=round(cover_days,2),gap=round(gap,2),
                           ok=cover_days>=DAYS_PROMO))

# 打印核对
print('=== 时效 ===')
for r in rows:
    print('%-22s std=%.1f peak=%.1f sla=%d %s/%s' % (r['name'],r['std'],r['peak'],r['sla'],
          'OK' if r['std_ok'] else 'X+%.1f'%r['std_gap'],'OK' if r['peak_ok'] else 'X+%.1f'%r['peak_gap']))
print('=== 拣货负荷 ===')
for p in pick_rows: print('%-8s d11=%.0f(%.0f%%) bf=%.0f(%.0f%%) cap=%d' % (p['wh'],p['d11'],p['d11_load'],p['bf'],p['bf_load'],p['cap']))
print('=== 在途覆盖 ===')
for c in cover_rows: print('%-8s avail=%d daily=%.0f cover=%.1fd gap=%.1fd %s' % (c['wh'],c['avail'],c['daily'],c['cover'],c['gap'],'OK' if c['ok'] else '缺口'))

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

# ---------- 附件01 履约时效分段参数表 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '时效分段参数'
hdr = ['渠道市场','履约模式','履约仓','拣货打包(天)','头程干线(天)','清关(天)','末端派送(天)','端到端合计(天)','SLA承诺(天)','仓型']
data=[]
for r in ROUTES:
    name,mode,wh,pick,leg,customs,last,sla,isplat=r
    data.append([name,mode,wh,'%.1f'%pick,'%.0f'%leg,'%.0f'%customs,'%.0f'%last,
                 '%.1f'%e2e_std(r),'%.0f'%sla,'平台仓(FBA/FBT)' if isplat else '第三方仓(FBM)'])
style_sheet(ws, hdr, data, [24,18,12,12,12,9,12,13,12,18],
 '棉朵BloomBaby · 附件01 跨境履约时效分段参数表（基准日2025-11-01）',
 notes=['口径说明：①端到端=拣货+头程+清关+末端派送；②平台仓(FBA/FBT)无头程/清关段（库存已在目的国仓）；③FBM自发货含全段；④SLA=渠道对买家承诺时效；⑤头程天数为标准海运/空运/陆运时效。'])
wb.save(os.path.join(ATT, '附件01_履约时效分段参数表.xlsx'))

# ---------- 附件02 在途库存与在途订单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在途与库存'
hdr = ['仓点','现货库存(件)','在途库存(件)','在途ETA','服务渠道','大促总需求(件)','大促日均出库(件/日)','覆盖评估口径']
data=[]
for wh,(onhand,intransit,eta) in STOCK.items():
    tot=sum(units_total(ch) for ch in WH_CHANNELS[wh])
    daily=tot/DAYS_PROMO
    data.append([wh,'{:,.0f}'.format(onhand),'{:,.0f}'.format(intransit),eta,
                 '、'.join(WH_CHANNELS[wh]),'{:,.0f}'.format(tot),'{:,.1f}'.format(daily),
                 '现货+在途÷日均出库=覆盖天数，<19天大促期即缺口'])
style_sheet(ws, hdr, data, [12,14,14,12,52,16,18,52],
 '棉朵BloomBaby · 附件02 分仓库存与在途（2025-10-31快照+在途单）',
 notes=['口径说明：①现货为2025-10-31快照件数；②在途为已发货未到仓件数及ETA；③大促总需求=服务渠道19天订单预测×1.2件/单；④日均出库=大促总需求÷19天；⑤杭州仓在途=0(现货自有)。'])
wb.save(os.path.join(ATT, '附件02_在途库存与在途订单.xlsx'))

# ---------- 附件03 大促订单预测 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '大促订单预测'
hdr = ['渠道市场','履约模式','双11日均单量(单/日)','黑五日均单量(单/日)','双11总单量(14天)','黑五总单量(5天)','大促总单量(19天)','大促总件数(×1.2)']
data=[]
for r in ROUTES:
    ch=r[0]; d11,bf=FORECAST[ch]
    data.append([ch,r[1],'{:,}'.format(d11),'{:,}'.format(bf),
                 '{:,}'.format(d11*DAYS_D11),'{:,}'.format(bf*DAYS_BF),
                 '{:,}'.format(orders_total(ch)),'{:,.0f}'.format(units_total(ch))])
data.append(['合计','—','—','—','—','—','{:,.0f}'.format(sum(orders_total(r[0]) for r in ROUTES)),
             '{:,.0f}'.format(sum(units_total(r[0]) for r in ROUTES))])
style_sheet(ws, hdr, data, [26,18,18,18,16,16,16,18],
 '棉朵BloomBaby · 附件03 双11+黑五订单预测（基准日2025-11-01）',
 notes=['口径说明：①双11=2025-11-08~11-21共14天，黑五=11-28~12-02共5天，合计19天；②日均单量为渠道预测；③总件数=总单量×1.2件/单(LT-04)；④预测含达人直播与短视频渠道大促放量系数。'])
wb.save(os.path.join(ATT, '附件03_大促订单预测.xlsx'))

# ---------- 附件04 时效计算规则与SLA ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '时效规则'
hdr = ['规则编号','规则名称','判定条件/公式','处置']
rules = [
 ['LT-01','核算范围','跨境电商履约渠道9个(附件01)；天猫国际/京东国际/国内体验店/线下门店不适用跨境履约时效','范围外不纳入'],
 ['LT-02','端到端时效','端到端时效(天)=拣货打包+头程干线+清关+末端派送；各段天数按附件01分段参数','标准情形直接求和'],
 ['LT-03','履约模式分段','平台仓(FBA/FBT)：头程=0、清关=0(库存已在目的国仓)；FBM自发货：全段计入','按模式取段'],
 ['LT-04','件/单换算','大促总件数=渠道总单量×1.2件/单；日均出库件数=大促总件数÷19天','统一1.2件/单'],
 ['LT-05','大促峰值调整','峰值端到端=拣货×系数+头程+(清关+1 if清关>0)+(末端+1)；拣货系数：平台仓1.3/第三方仓1.8','双11+黑五期间适用'],
 ['LT-06','SLA判定','端到端≤SLA承诺→达标；端到端>SLA→超时，超时天数=端到端−SLA','标准/峰值分别判定'],
 ['LT-07','在途覆盖','覆盖天数=(现货+在途)÷大促日均出库件数；覆盖天数<19天→存在大促缺口，缺口天数=19−覆盖天数','按仓点判定'],
 ['LT-08','拣货负荷','仓日拣货负荷率=峰值日均出库件数÷日拣货能力；>100%→拣货瓶颈风险','双11/黑五分别计算'],
 ['LT-09','交付要求','输出《跨境履约时效测算表》：时效测算总表(9渠道×标准/峰值/SLA判定)、峰值拣货负荷、在途覆盖测算、超时风险与建议四部分','—'],
]
style_sheet(ws, hdr, rules, [10,18,96,40],
 '棉朵BloomBaby · 附件04 时效计算规则与SLA（LT-01~09，2025-11-01版）',
 notes=['口径说明：①SLA承诺见本工作簿第二张表；②峰值系数按仓型区分(平台仓1.3/第三方1.8)；③清关+1天仅适用于清关段>0的跨境段；④在途覆盖以19天大促期为基准。'])
ws2 = wb.create_sheet('SLA承诺')
hdr2 = ['渠道市场','履约模式','SLA承诺(天)','承诺口径','备注']
sla_rows = [
 ['Amazon US','FBA','5','平台标准配送承诺','Prime 2天为付费加急另计'],
 ['Amazon DE','FBA','5','平台标准配送承诺','欧盟标准配送'],
 ['Amazon UK','FBM(欧洲仓)','7','卖家承诺时效','自德国仓发货含清关'],
 ['独立站Shopify US','FBM海运','14','店铺承诺时效','DTC标准承诺'],
 ['独立站Shopify EU','FBM海运','10','店铺承诺时效','欧盟跨境承诺'],
 ['TikTok Shop US','FBM空运','7','平台承诺时效','直播渠道承诺'],
 ['TikTok Shop UK','FBM(欧洲仓)','10','平台承诺时效','英国站承诺'],
 ['Mercado Libre MX','FBT海外仓','3','平台承诺时效','本地仓次日达'],
 ['独立站墨西哥','FBM海运直邮','21','店铺承诺时效','西语站承诺'],
]
style_sheet(ws2, hdr2, sla_rows, [26,16,14,18,36],
 '棉朵BloomBaby · 附件04 渠道SLA承诺表',
 notes=['口径说明：①SLA为渠道对买家承诺的端到端时效(下单→妥投)；②FBM渠道SLA由卖家履约能力决定；③平台仓渠道SLA含平台末端配送。'])
wb.save(os.path.join(ATT, '附件04_时效计算规则与SLA.xlsx'))

# ---------- 附件05 异常与边界情况 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '异常与边界'
hdr = ['编号','异常/边界事项','影响环节','量化影响','应对建议']
exc = [
 ['EX-01','EU线清关旺季抽查概率上升','清关段','清关时效可能+2天(在+1天峰值调整基础上)','预留清关缓冲，效期敏感SKU优先空运'],
 ['EX-02','墨西哥偏远地区末端派送延长','末端段','偏远邮编+3天','ML偏远订单提前告知时效或限制配送范围'],
 ['EX-03','纸尿裤/湿巾效期约束','全链路','海运27天+清关占用效期窗口，临期风险','海运SKU按效期倒排发货批次，效期<6月转空运'],
 ['EX-04','FBA欧洲仓发货至UK需清关','UK渠道','已在时效分段中计入清关3天','双11前确认欧洲仓UK发货库存深度'],
 ['EX-05','退货逆向物流时效','不适用','本次仅测算正向履约','逆向时效另案测算'],
 ['EX-06','天猫国际/京东国际/线下门店','不适用','境内履约不适用跨境时效口径','按LT-01排除'],
]
style_sheet(ws, hdr, exc, [8,36,14,52,44],
 '棉朵BloomBaby · 附件05 异常与边界情况清单（基准日2025-11-01）',
 notes=['口径说明：①EX-01~04为需在测算中考虑的真实边界；②EX-05/06为明确排除项；③效期约束对海运FBM渠道影响最大。'])
wb.save(os.path.join(ATT, '附件05_异常与边界情况清单.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 时效测算总表
ws = wb.active; ws.title = '时效测算总表'
hdr = ['渠道市场','履约模式','履约仓','拣货(天)','头程(天)','清关(天)','末端(天)','标准端到端(天)','峰值端到端(天)','SLA(天)','标准判定','峰值判定','超时天数(峰值)']
data=[]
for r in rows:
    data.append([r['name'],r['mode'],r['wh'],'%.1f'%r['pick'],'%.0f'%r['leg'],'%.0f'%r['customs'],'%.0f'%r['last'],
                 '%.1f'%r['std'],'%.1f'%r['peak'],'%.0f'%r['sla'],
                 '达标' if r['std_ok'] else '超时+%.1f天'%r['std_gap'],
                 '达标' if r['peak_ok'] else '超时+%.1f天'%r['peak_gap'],
                 '%.1f'%r['peak_gap'] if not r['peak_ok'] else '0'])
style_sheet(ws, hdr, data, [26,20,12,9,9,9,9,14,14,8,14,14,14],
 '棉朵BloomBaby · 《跨境履约时效测算表》· 渠道时效测算总表（基准日2025-11-01）',
 notes=['口径说明：①标准端到端=拣货+头程+清关+末端(LT-02)；②峰值端到端=拣货×系数(平台1.3/第三方1.8)+头程+(清关+1)+(末端+1)(LT-05)；③判定：端到端≤SLA达标，超出为超时；④峰值判定为双11+黑五期间口径。'])
# Sheet2 峰值拣货负荷
ws2 = wb.create_sheet('峰值拣货负荷')
hdr2 = ['履约仓','服务渠道','日拣货能力(件/日)','双11日均出库(件/日)','双11负荷率','黑五日均出库(件/日)','黑五负荷率','判定']
data2=[]
for p in pick_rows:
    data2.append([p['wh'],p['chs'],'{:,.0f}'.format(p['cap']),'{:,.0f}'.format(p['d11']),
                  '%.1f%%'%p['d11_load'],'{:,.0f}'.format(p['bf']),'%.1f%%'%p['bf_load'],
                  '超负荷' if p['d11_load']>100 else ('接近上限' if p['d11_load']>80 else '正常')])
style_sheet(ws2, hdr2, data2, [12,56,18,18,12,18,12,10],
 '棉朵BloomBaby · 峰值拣货负荷测算（LT-08）',
 notes=['口径说明：①日均出库件数=渠道日均单量×1.2件/单(LT-04)；②负荷率=日均出库÷日拣货能力；③墨西哥仓双11负荷108%>100%为拣货瓶颈，建议增派/外包或分流；④FBA仓能力为平台运营能力参考值。'])
# Sheet3 在途覆盖测算
ws3 = wb.create_sheet('在途覆盖测算')
hdr3 = ['履约仓','服务渠道','现货(件)','在途(件)','在途ETA','大促总需求(件)','日均出库(件/日)','可用合计(件)','覆盖天数','缺口天数','判定']
data3=[]
for c in cover_rows:
    data3.append([c['wh'],c['chs'],'{:,.0f}'.format(c['onhand']),'{:,.0f}'.format(c['intransit']),c['eta'],
                  '{:,.0f}'.format(c['tot_units']),'{:,.1f}'.format(c['daily']),
                  '{:,.0f}'.format(c['avail']),'%.1f'%c['cover'],'%.1f'%c['gap'],
                  '覆盖充足' if c['ok'] else '存在缺口'])
style_sheet(ws3, hdr3, data3, [12,50,12,12,12,16,16,14,10,10,10],
 '棉朵BloomBaby · 在途库存覆盖测算（LT-07）',
 notes=['口径说明：①覆盖天数=(现货+在途)÷大促日均出库件数；②缺口天数=19−覆盖天数；③在途ETA晚于双11开始日(11-08)的仓点存在上架空窗；④杭州仓现货18,600件覆盖21.9天>19天充足。'])
# Sheet4 超时风险与建议
ws4 = wb.create_sheet('超时风险与建议')
hdr4 = ['优先级','渠道市场','标准端到端','峰值端到端','SLA','峰值超时(天)','风险定性','建议动作']
sug = {
 'Amazon US':'FBA渠道峰值边际超时0.9天，建议确认FBA库存深度与配送时效承诺',
 'Amazon DE':'同Amazon US，关注欧洲仓库存与末端时效',
 'Amazon UK':'FBM欧洲仓发货18~20.8天远超7天SLA，建议改FBA UK或调整承诺时效',
 '独立站Shopify US':'海运27~29.8天远超14天SLA，建议热销SKU转空运/美西海外仓',
 '独立站Shopify EU(法/意/荷)':'海运27~29.8天远超10天SLA，建议EU热门SKU备货FBA欧洲或空运',
 'TikTok Shop US':'空运12~14.8天超7天SLA，建议直播款提前空运备货或延长承诺',
 'TikTok Shop UK':'欧洲仓发货18~20.8天超10天SLA，建议UK本地仓/改承诺',
 'Mercado Libre MX':'FBT 4~5.3天超3天SLA且仓负荷108%，建议增派拣货+库存前置',
 '独立站墨西哥西语站':'海运直邮22~24.8天超21天SLA，建议墨西哥仓前置或调整承诺',
}
data4=[]
prio_map={'Amazon US':'P1','Amazon DE':'P1','Amazon UK':'P0','独立站Shopify US':'P0',
          '独立站Shopify EU(法/意/荷)':'P0','TikTok Shop US':'P0','TikTok Shop UK':'P0',
          'Mercado Libre MX':'P0','独立站墨西哥西语站':'P1'}
for r in rows:
    data4.append([prio_map[r['name']],r['name'],'%.1f'%r['std'],'%.1f'%r['peak'],
                  '%.0f'%r['sla'],'%.1f'%r['peak_gap'] if not r['peak_ok'] else '0',
                  '峰值超时' if not r['peak_ok'] else '达标',sug[r['name']]])
style_sheet(ws4, hdr4, data4, [8,26,12,12,8,12,10,64],
 '棉朵BloomBaby · 超时风险与建议清单（基准日2025-11-01）',
 notes=['口径说明：①峰值超时=双11+黑五期间端到端>SLA；②P0=结构性超时(>5天)须模式调整；③P1=边际/局部超时须库存与时效优化；④标准情形达标渠道(Amazon US/DE)峰值仍超时，提示大促承诺需重检。'])
# Sheet5 测算汇总
ws5 = wb.create_sheet('测算汇总')
hdr5 = ['统计项','数值','口径说明']
tot_orders = sum(orders_total(r[0]) for r in ROUTES)
tot_units = sum(units_total(r[0]) for r in ROUTES)
n_std = sum(1 for r in rows if r['std_ok']); n_peak = sum(1 for r in rows if r['peak_ok'])
n_bottle = sum(1 for p in pick_rows if p['d11_load']>100)
n_gap = sum(1 for c in cover_rows if not c['ok'])
data5 = [
 ['测算渠道数','9','跨境电商渠道×市场(LT-01范围)'],
 ['大促总单量','{:,.0f}单'.format(tot_orders),'双11(14天)+黑五(5天)合计19天'],
 ['大促总件数','{:,.0f}件'.format(tot_units),'总单量×1.2件/单(LT-04)'],
 ['标准达标渠道','{}/9'.format(n_std),'端到端≤SLA(LT-06)'],
 ['峰值达标渠道','{}/9'.format(n_peak),'双11+黑五期间口径'],
 ['拣货瓶颈仓','{}个'.format(n_bottle),'双11负荷率>100%(LT-08)'],
 ['在途缺口仓','{}个'.format(n_gap),'覆盖天数<19天(LT-07)'],
 ['P0结构性超时','6项','峰值超时≥5天或平台仓负荷超限'],
 ['P1边际超时','3项','峰值超时<5天'],
]
style_sheet(ws5, hdr5, data5, [18,14,60],
 '棉朵BloomBaby · 《跨境履约时效测算表》· 测算汇总（基准日2025-11-01）',
 notes=['口径说明：①本表为全报告关键统计的汇总，可由前四表逐项复算；②大促总单量/件数由附件03订单预测×19天×1.2件/单得出。'])
wb.save(os.path.join(DEL, '跨境履约时效测算表.xlsx'))

# ---------- derived.json ----------
derived = dict(
 days=dict(d11=DAYS_D11,bf=DAYS_BF,promo=DAYS_PROMO), unit_per_order=UNIT_PER_ORDER,
 pick_coef=dict(platform=PICK_COEF_PLATFORM,third=PICK_COEF_3RD),
 last_add=LAST_MILE_ADD, customs_add=CUSTOMS_ADD,
 routes=[dict(name=r['name'],mode=r['mode'],wh=r['wh'],pick=r['pick'],leg=r['leg'],
              customs=r['customs'],last=r['last'],sla=r['sla'],std=r['std'],peak=r['peak'],
              std_gap=r['std_gap'],peak_gap=r['peak_gap'],std_ok=r['std_ok'],peak_ok=r['peak_ok'],
              isplat=r['isplat']) for r in rows],
 pick=pick_rows, cover=cover_rows,
 totals=dict(orders=sum(orders_total(r[0]) for r in ROUTES),
             units=sum(units_total(r[0]) for r in ROUTES)),
 n_std_ok=sum(1 for r in rows if r['std_ok']), n_peak_ok=sum(1 for r in rows if r['peak_ok']),
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('std_ok=%d peak_ok=%d totals orders=%.0f units=%.0f' % (derived['n_std_ok'],derived['n_peak_ok'],derived['totals']['orders'],derived['totals']['units']))
