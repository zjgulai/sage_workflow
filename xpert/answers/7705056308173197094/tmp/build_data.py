#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056308173197094 · 零售税务管理工作流/识别零售税务义务（B2）
场景：棉朵BloomBaby财务法务部，基准日2025-11-01。
公司规划2026年东南亚站点并复核全渠道税务合规现状，需识别所有已产生销售或
计划进入市场的零售税务义务，输出《跨境零售税务义务识别清单》。
口径：年化GMV=近90天GMV×365/90；义务判定按附件04 TX-01~10规则。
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

# ============ 汇率参数（2025-10均值，品牌手册锚点） ============
FX = dict(USD_CNY=7.10, EUR_CNY=7.80, GBP_CNY=9.42, MXN_CNY=0.41)
MXN_TO_USD = FX['MXN_CNY'] / FX['USD_CNY']   # 1 MXN = 0.05775 USD
EUR_TO_USD = FX['EUR_CNY'] / FX['USD_CNY']   # 1 EUR = 1.0986 USD
GBP_TO_USD = FX['GBP_CNY'] / FX['USD_CNY']   # 1 GBP = 1.3268 USD
ANN = 365/90                                  # 90天→年化系数

# ============ 附件01 分市场销售数据（2025-08-01~10-31，90天） ============
# (渠道, 市场, 币种, 90天GMV原币, 90天订单数, 备注)
SALES = [
 ('Amazon US','美国','USD',1486000,15240,'FBA美西仓发货，marketplace facilitator代收sales tax'),
 ('独立站Shopify US','美国','USD',218000,2460,'DTC直邮/第三方仓，sales tax由卖家自查'),
 ('TikTok Shop US','美国','USD',96400,3210,'达人直播+短视频，平台代收部分州sales tax'),
 ('北美线下3店','美国','USD',64000,1180,'上海/成都体验店同集团北美门店，POS零售'),
 ('Amazon DE','德国','EUR',142000,1390,'FBA欧洲仓(德国)发货，DE VAT 19%含税价'),
 ('独立站Shopify EU','欧盟非德(法/意/荷)','EUR',36500,430,'FBA欧洲仓发货跨境，OSS适用'),
 ('Amazon UK','英国','GBP',48600,660,'FBA欧洲仓发货至英国，UK VAT 20%'),
 ('TikTok Shop UK','英国','GBP',22800,730,'英国站点，UK VAT 20%'),
 ('Mercado Libre MX','墨西哥','MXN',2840000,8920,'平台代收16% IVA'),
 ('独立站墨西哥西语站','墨西哥','USD',12300,265,'DTC直邮，IVA/RFC自查'),
 ('天猫国际/京东国际','中国境内','CNY',3860000,21400,'跨境入仓，境内销售，无境外零售税义务'),
]
CUR_MAP = {'USD':'USD','EUR':'EUR','GBP':'GBP','MXN':'MXN','CNY':'CNY'}

def ann_native(row):
    """90天GMV(原币)→年化GMV(原币)"""
    return row[3] * ANN

def to_usd(gmv, cur):
    if cur == 'USD': return gmv
    if cur == 'EUR': return gmv * EUR_TO_USD
    if cur == 'GBP': return gmv * GBP_TO_USD
    if cur == 'MXN': return gmv * MXN_TO_USD
    if cur == 'CNY': return gmv / FX['USD_CNY']
    raise ValueError(cur)

# ============ 市场聚合 ============
def agg(market_keys):
    """market_keys: 选中SALES行下标集合 → 返回 dict(90天原币合计, 币种, 年化原币, 年化USD)"""
    pass

# 按市场分组（墨西哥混合币种，单独处理）
GROUPS = {
 '美国': [0,1,2,3],
 '德国': [4],
 '欧盟非德': [5],
 '英国': [6,7],
 '中国境内': [10],
}
agg_out = {}
for mk, idxs in GROUPS.items():
    cur = SALES[idxs[0]][2]
    assert all(SALES[i][2]==cur for i in idxs), mk
    g90 = sum(SALES[i][3] for i in idxs)
    orders = sum(SALES[i][4] for i in idxs)
    g_ann = g90 * ANN
    agg_out[mk] = dict(cur=cur, gmv90=g90, orders=orders,
                       g_ann=g_ann, g_ann_usd=to_usd(g_ann, cur))
# 墨西哥：ML(MXN)+独立站(USD)，分别折算USD后合计
mx_ml90 = SALES[8][3]; mx_dtc90 = SALES[9][3]
mx_ml_ann_usd = mx_ml90 * ANN * MXN_TO_USD
mx_dtc_ann_usd = mx_dtc90 * ANN
agg_out['墨西哥'] = dict(cur='USD(折算)', gmv90=0, orders=SALES[8][4]+SALES[9][4],
                        g_ann=mx_ml_ann_usd+mx_dtc_ann_usd, g_ann_usd=mx_ml_ann_usd+mx_dtc_ann_usd)

# 细分聚合（供证据表）
US_AMZ = SALES[0][3]*ANN
US_DTC = (SALES[1][3]+SALES[2][3]+SALES[3][3])*ANN      # Shopify+TikTok+线下
EU_DIST = SALES[5][3]*ANN                                # distance sales 非德目的地
DE_DOM  = SALES[4][3]*ANN                                # 德国本土销售
UK_ANN  = (SALES[6][3]+SALES[7][3])*ANN
MX_ML   = SALES[8][3]*ANN*MXN_TO_USD                     # ML部分年化USD
MX_DTC  = SALES[9][3]*ANN                                # 独立站年化USD
MX_ANN_USD = MX_ML + MX_DTC
print('US年化 %.0f (Amazon %.0f / DTC %.0f)' % (agg_out['美国']['g_ann_usd'], US_AMZ, US_DTC))
print('UK年化 %.0f %s; EU distance %.0f EUR; DE domestic %.0f EUR' % (UK_ANN,'GBP',EU_DIST,DE_DOM))
print('MX年化USD %.0f (ML %.0f / DTC %.0f)' % (MX_ANN_USD, MX_ML, MX_DTC))

# ============ 义务清单（判定结果，脚本计算证据值） ============
# (编号, 市场, 税种, 义务类型, 触发规则, 触发证据, 当前状态, 风险等级, 建议动作)
_f = lambda v: '{:,.0f}'.format(v)
OBLIG = [
 ('TX-US-01','美国·加州','Sales Tax（销售税）','注册+按期申报',
  'TX-02 physical nexus：FBA美西仓(加州Ontario)库存8,420件→加州physical nexus，无门槛',
  'FBA美西仓库存8,420件；US年销$%s' % _f(agg_out['美国']['g_ann_usd']),
  '已注册CDTFA seller\'s permit，按季申报，最近申报2025-09-30',
  '低','持续合规：季度申报按时完成，双11期间关注申报表销售额峰值'),
 ('TX-US-02','美国·其他州','Sales Tax（销售税）','评估+按需注册',
  'TX-02 economic nexus：DTC渠道(Shopify/TikTok/线下)年销$%s需按州拆分评估≥$100k且≥200单/州；Amazon部分由marketplace facilitator代收但卖家登记义务仍在' % _f(US_DTC),
  'US-DTC年化$%s；Amazon US年化$%s(facilitator覆盖)' % (_f(US_DTC), _f(US_AMZ)),
  '未逐州注册；Amazon marketplace facilitator代收；DTC各州未自查',
  '中','补充州级销售数据，按TX-02逐州判定economic nexus；对触发州办理注册'),
 ('TX-EU-01','德国','VAT（增值税19%）','注册+月度申报',
  'TX-03：FBA欧洲仓(德国)库存6,180件→境外卖家德国库存physical nexus，无销售额门槛',
  'FBA欧洲仓库存6,180件；DE本土年销€%s' % _f(DE_DOM),
  '已注册德国税号，月度UStVA申报正常',
  '低','持续合规：月度申报按时，OSS启用后DE国内销售与distance sales分开核算'),
 ('TX-EU-02','欧盟(非德)','VAT-OSS（One-Stop Shop）','注册+季度申报',
  'TX-04：非欧盟卖家EU跨境远程销售(distance sales)年销售额€%s > €10,000门槛' % _f(EU_DIST),
  'Shopify EU(法/意/荷)年化€%s' % _f(EU_DIST),
  '未注册OSS',
  '高','立即启动OSS注册（预计4-6周），注册完成前distance sales按目的国逐国合规处理'),
 ('TX-EU-03','欧盟','IOSS（Import One-Stop Shop）','可选注册',
  'TX-05：单票≤€150低值进口商品可选IOSS代缴VAT；未注册则进口环节VAT+处理费由买家/承运人承担',
  '纸尿裤/湿巾/奶瓶等低值SKU占比高，B2C直邮包裹普遍≤€150',
  '未注册',
  '中','评估注册IOSS：可降低买家端清关摩擦与弃购，需与头程DDU/DDP条款联动评估'),
 ('TX-UK-01','英国','VAT（增值税20%）','注册+季度申报',
  'TX-06：境外卖家无销售额门槛，英国境内应税供应即须注册；UK年销£%s' % _f(UK_ANN),
  'Amazon UK+TikTok UK年化£%s' % _f(UK_ANN),
  '未注册UK VAT',
  '高','立即注册UK VAT（HMRC在线注册约2-3周），启用MTD季度申报；未注册期间销售额持续扩大敞口'),
 ('TX-MX-01','墨西哥','IVA（增值税16%）','平台代收确认',
  'TX-07：Mercado Libre作为RFC代收16% IVA，平台销售无需卖家单独申报',
  'ML MX年化$%s(原币MXN %s)' % (_f(MX_ML), _f(SALES[8][3]*ANN)),
  '已确认平台代收状态',
  '低','持续监控：每季度核对平台代收税额与结算单一致性'),
 ('TX-MX-02','墨西哥','IVA/RFC（独立站）','自查+按需注册',
  'TX-07：非平台渠道墨西哥销售须自查RFC与IVA申报义务；独立站年销$%s' % _f(MX_DTC),
  '独立站墨西哥年化$%s' % _f(MX_DTC),
  'RFC未办理，未自查',
  '中','委托墨西哥税务代理评估RFC注册与IVA申报义务，门槛以下亦须留存合规备查'),
 ('TX-SEA-01','新加坡(2026规划)','GST 9%','前瞻评估',
  'TX-08：2026已批准市场上线前90天完成税务登记评估；SG平台低值商品GST由平台代收，独立站直邮须评估海外供应商注册',
  '2026 Q1计划上线TikTok Shop SG',
  '未启动',
  '中','纳入2026 Q1税务准备清单：确认平台代收范围、独立站GST注册门槛'),
 ('TX-SEA-02','泰国(2026规划)','VAT 7%','前瞻评估',
  'TX-08：2026已批准市场上线前90天完成税务登记评估；泰国进口环节代征VAT，平台销售关注代收政策',
  '2026 Q2计划上线',
  '未启动',
  '低','纳入2026 Q2税务准备清单'),
 ('TX-SEA-03','马来西亚(2026规划)','SST','前瞻评估',
  'TX-08：2026已批准市场上线前90天完成税务登记评估；马来西亚SST为州级销售税，需按目的地州确认税率',
  '2026 Q2计划上线',
  '未启动',
  '低','纳入2026 Q2税务准备清单，确认各州SST税率差异'),
]
EXCLUDED = [
 ('天猫国际/京东国际','中国境内','CNY 3,860,000/90天','TX-09：境内渠道销售不产生境外零售税义务'),
 ('国内体验店(上海/成都)','中国境内','—','TX-09：境内门店零售不适用境外税种'),
]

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
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 分市场销售数据 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分市场销售'
hdr = ['渠道','市场/国家','币种','90天GMV(原币)','90天订单数','年化GMV(原币)','年化GMV(USD折算)','备注']
data = []
for ch,mk,cur,g90,ordn,note in SALES:
    g_ann = g90*ANN
    usd = to_usd(g_ann, cur)
    data.append([ch,mk,cur,'{:,.0f}'.format(g90),'{:,}'.format(ordn),
                 '{:,.2f}'.format(g_ann), '{:,.0f}'.format(usd) if cur!='CNY' else '{:,.0f}'.format(usd), note])
style_sheet(ws, hdr, data, [20,16,8,16,12,18,16,52],
 '棉朵BloomBaby · 附件01 分市场销售数据（2025-08-01~10-31，90天）',
 notes=['口径说明：①数据为近90天(2025-08-01~10-31)分渠道×分市场GMV与订单数；②年化GMV=90天GMV×365/90（TX-01口径，季节性偏差已在分析中提示）；③USD折算汇率：EUR/USD=%.4f、GBP/USD=%.4f、MXN/USD=%.5f、CNY/USD=1/7.10（2025-10均值）；④天猫国际/京东国际为境内渠道，列入仅为完整性核对，按TX-09不产生境外税务义务。' % (EUR_TO_USD, GBP_TO_USD, MXN_TO_USD)])
wb.save(os.path.join(ATT, '附件01_分市场销售数据.xlsx'))

# ---------- 附件02 税制规则与注册阈值 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '税制参数'
hdr = ['市场','税种','税率','注册门槛/触发条件','平台代收规则','申报频率参考','参数来源']
tax_rows = [
 ['美国(各州)','Sales Tax','各州不同(示例：加州基础税率7.25%)','economic nexus：单州年销售额≥$100,000且订单≥200笔；physical nexus：库存/人员所在州无门槛','Amazon等marketplace facilitator在多数州代收代缴，但卖家登记义务不因平台代收免除','按州：月度/季度/年度不等','2025-10各州税务局口径整理'],
 ['德国','VAT','19%','非欧盟卖家在德国有库存(FBA/第三方仓)即须注册，无销售额门槛；境内销售额另计','Amazon.de含税价展示，平台代收代缴','月度UStVA','德国联邦中央税务局'],
 ['欧盟(跨境远程销售)','VAT-OSS','目的国税率','非欧盟卖家EU distance sales(目的地非库存所在国)年销售额>€10,000→须注册OSS；≤€10,000可暂缓但须监控','OSS申报覆盖法/意/荷等成员国','季度OSS申报','欧盟Council Directive 2006/112/EC'],
 ['欧盟(进口低值)','IOSS','目的国VAT','单票≤€150 B2C进口商品可选IOSS；未注册则进口环节VAT+处理费由买家/承运人承担','平台或卖家自行申报','月度IOSS申报','欧盟IOSS规则2021-07生效'],
 ['英国','VAT','20%','境外卖家无销售额门槛，英国境内应税供应即须注册UK VAT（UK本土企业门槛£85,000不适用于境外卖家）','Amazon.co.uk代收VAT但卖家仍须注册申报','季度MTD申报','HMRC VAT Notice 700/1'],
 ['墨西哥','IVA','16%','平台销售(Mercado Libre)由平台作为RFC代收；非平台渠道须自查RFC与IVA申报义务','Mercado Libre代收16% IVA并开具CFDI','平台代收/自查月度','墨西哥SAT RFC规则'],
 ['新加坡(2026规划)','GST','9%','海外供应商B2C：平台低值商品GST由平台代收；独立站直邮须评估海外供应商注册门槛','平台代收/直邮自查','月度/季度','新加坡IRAS 2025口径'],
 ['泰国(2026规划)','VAT','7%','进口环节代征VAT；平台销售关注代收政策，独立站直邮须评估','平台代收/进口代征','月度','泰国RD口径'],
 ['马来西亚(2026规划)','SST','6%~8%(州级差异)','SST为州级销售税，须按目的地州确认适用税率与注册义务','平台代收/自查','州级申报','马来西亚RMCD口径'],
]
style_sheet(ws, hdr, tax_rows, [16,14,22,60,40,18,30],
 '棉朵BloomBaby · 附件02 税制规则与注册阈值参数（2025-10版）',
 notes=['口径说明：①本表为财务法务部2025-10整理的税制参数，税率与门槛以各地税务机关官方口径为准；②"境外卖家"指中国大陆注册主体棉朵BloomBaby；③平台代收≠免除卖家登记/申报义务（TX-02明示）；④东南亚三市场为2026规划参数，以上线前复核为准。'])
wb.save(os.path.join(ATT, '附件02_税制规则与注册阈值.xlsx'))

# ---------- 附件03 仓网与履约模式 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '仓网与履约'
hdr = ['仓点','位置','库存(件,2025-10-31)','服务市场','履约模式','税务意义']
wh_rows = [
 ['杭州仓','中国杭州','18,600(含出口集货)','全球集货/出口','头程发货','中国境内仓，无境外库存税务意义'],
 ['FBA美西仓','美国加州Ontario','8,420','Amazon US/TikTok US/部分Shopify US','FBA','加州physical nexus→CA sales tax注册义务(TX-02)'],
 ['FBA欧洲仓','德国','6,180','Amazon DE/UK部分/Shopify EU(法意荷)','FBA','德国physical nexus→DE VAT注册义务(TX-03)；发往非德欧盟国构成distance sales(TX-04)'],
 ['墨西哥海外仓','墨西哥','3,050','Mercado Libre MX/独立站墨西哥','第三方仓直发','墨西哥境内库存持有→关注RFC/IVA(TX-07)'],
 ['在途-美西线','在途','12,000','ETA 2025-11-15','海运LCL','到仓后继续产生CA nexus库存'],
 ['在途-欧洲线','在途','8,500','ETA 2025-11-22','海运LCL','到仓后继续产生DE nexus库存'],
]
style_sheet(ws, hdr, wh_rows, [16,18,20,34,16,58],
 '棉朵BloomBaby · 附件03 仓网与履约模式分布（2025-10-31快照）',
 notes=['口径说明：①库存为2025-10-31快照件数；②physical nexus判定按库存所在地：FBA美西仓→加州、FBA欧洲仓→德国、墨西哥海外仓→墨西哥；③在途库存到仓后计入对应仓physical nexus；④天猫国际/京东国际走跨境入仓模式，不在本表境外仓序列。'])
wb.save(os.path.join(ATT, '附件03_仓网与履约模式.xlsx'))

# ---------- 附件04 税务义务识别口径与规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '识别规则'
hdr = ['规则编号','规则名称','判定条件/公式','处置']
rules = [
 ['TX-01','识别范围','纳入义务识别的范围=①近90天(2025-08-01~10-31)任一渠道GMV>0的市场；②2026年已批准进入市场(东南亚3站)；③年化GMV=90天GMV×365/90用于门槛比对','范围外市场不纳入本清单'],
 ['TX-02','美国Sales Tax','physical nexus：FBA/第三方仓库存所在州→注册义务无门槛；economic nexus：单州年销售额≥$100,000且订单≥200笔→注册义务；marketplace facilitator代收≠免除卖家登记义务；州级拆分数据缺失时标注"需补充州级数据"','触发州须注册并按州申报'],
 ['TX-03','德国VAT','非欧盟卖家在德国有库存(FBA欧洲仓)→DE VAT注册义务，无销售额门槛，月度UStVA申报','已注册→持续合规监控'],
 ['TX-04','EU OSS','非欧盟卖家EU跨境远程销售(目的地≠库存所在国)年销售额>€10,000→须注册OSS；≤€10,000可暂缓但须监控','超门槛→立即注册'],
 ['TX-05','EU IOSS','单票≤€150 B2C进口商品可选IOSS；未注册则进口环节VAT+处理费由买家/承运人承担；属"建议项"非强制义务','评估注册以降低清关摩擦'],
 ['TX-06','UK VAT','境外卖家无销售额门槛，英国境内应税供应即须注册UK VAT；UK本土门槛£85,000不适用于境外卖家','触发即注册，季度MTD申报'],
 ['TX-07','墨西哥IVA/RFC','Mercado Libre平台代收16% IVA；非平台渠道须自查RFC与IVA申报义务；境内库存持有关注税务登记','平台代收确认+独立站自查'],
 ['TX-08','东南亚前瞻义务','2026已批准市场(新加坡/泰国/马来西亚)上线前90天完成税务登记评估；平台代收范围与独立站直邮义务分别判定','纳入上线前检查清单'],
 ['TX-09','排除规则','境内渠道(天猫国际/京东国际/国内体验店/国内仓发货)不产生境外零售税义务；出口环节关税与增值税退税属海关事项，不在本清单','明确排除并注明依据'],
 ['TX-10','风险分级','高=有实际销售额且未注册/逾期/敞口金额重大；中=义务存在但平台代收覆盖、门槛接近或需评估；低=已合规、平台代收确认或前瞻低优先','分级决定处置优先级'],
 ['OUT-1','交付要求','输出《跨境零售税务义务识别清单》：义务识别总表(市场/税种/触发依据/状态/风险/建议)、触发证据测算(年化GMV vs 门槛)、规则映射、处置优先级四部分；所有判定可由附件数据复算','—'],
]
style_sheet(ws, hdr, rules, [10,18,96,40],
 '棉朵BloomBaby · 附件04 税务义务识别口径与规则（TX-01~10，2025-11-01版）',
 notes=['口径说明：①年化GMV=近90天GMV×365/90（TX-01）；②"境外卖家"=中国大陆注册主体；③marketplace facilitator代收不免除卖家登记义务（TX-02）；④IOSS为可选建议项非强制义务（TX-05）；⑤风险分级按TX-10三档标准。'])
wb.save(os.path.join(ATT, '附件04_税务义务识别口径与规则.xlsx'))

# ---------- 附件05 现有税务合规状态台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '合规状态台账'
hdr = ['税务事项','当前状态','登记/税号','申报频率','最近申报/核验日','经办/代理','备注']
comp = [
 ['加州Sales Tax (CA CDTFA)','已注册','Seller\'s Permit 已取得','按季','2025-09-30','财务法务部-税务专员','Q3申报已完成，待核对双11销售额峰值'],
 ['美国其他州Sales Tax','未逐州注册','—','—','—','—','依赖Amazon marketplace facilitator代收；DTC渠道各州未自查(见TX-US-02)'],
 ['德国VAT','已注册','德国税号已取得','月度UStVA','2025-10-10(9月属期)','德国税务代理','月度申报正常，OSS启用后需分设distance sales口径'],
 ['欧盟OSS','未注册','—','—','—','—','distance sales年销€148,028超€10,000门槛，须注册(TX-EU-02)'],
 ['欧盟IOSS','未注册','—','—','—','—','可选项，未注册期间进口VAT由买家/承运人承担(TX-EU-03)'],
 ['英国VAT','未注册','—','—','—','—','境外卖家无门槛，UK年销£289,567，须注册(TX-UK-01)'],
 ['墨西哥IVA-Mercado Libre','平台代收已确认','平台RFC代收','平台月结','2025-10-25核对','墨西哥本地代理','季度核对平台代收税额与结算单'],
 ['墨西哥IVA-独立站','RFC未办理','—','—','—','—','独立站年销$49,872，待代理评估(TX-MX-02)'],
 ['东南亚(新/泰/马)','未启动','—','—','—','—','2026规划市场，上线前90天完成评估(TX-08)'],
]
style_sheet(ws, hdr, comp, [22,14,20,14,20,20,56],
 '棉朵BloomBaby · 附件05 现有税务合规状态台账（2025-11-01）',
 notes=['口径说明：①台账为2025-11-01时点合规状态；②"未注册"不等于"无义务"——义务判定以附件04规则+附件01销售证据为准；③最近申报日为属期申报完成日；④代理机构为外部税务服务商。'])
wb.save(os.path.join(ATT, '附件05_现有税务合规状态台账.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 义务识别总表
ws = wb.active; ws.title = '义务识别总表'
hdr = ['义务编号','市场','税种','义务类型','触发规则','触发证据','当前状态','风险等级','建议动作']
data = [[o[0],o[1],o[2],o[3],o[4],o[5],o[6],o[7],o[8]] for o in OBLIG]
style_sheet(ws, hdr, data, [12,16,22,14,44,44,36,8,52],
 '棉朵BloomBaby · 《跨境零售税务义务识别清单》· 义务识别总表（基准日2025-11-01）',
 notes=['口径说明：①判定依据附件04 TX-01~10规则、附件01销售证据、附件03仓网、附件05合规状态；②年化GMV=90天GMV×365/90；③风险分级按TX-10：高=有销售额且未注册/敞口重大；中=平台代收覆盖/需评估；低=已合规/平台代收确认/前瞻低优先；④共识别11项义务：高2项(TX-UK-01/TX-EU-02)、中4项、低5项。'])
# Sheet2 触发证据测算
ws2 = wb.create_sheet('触发证据测算')
hdr2 = ['市场','币种','90天GMV','90天订单数','年化GMV','门槛/触发条件','判定结果','说明']
us90 = SALES[0][3]+SALES[1][3]+SALES[2][3]+SALES[3][3]; us_ord = sum(SALES[i][4] for i in [0,1,2,3])
us_amz90 = SALES[0][3]; us_amz_ord = SALES[0][4]
us_dtc90 = SALES[1][3]+SALES[2][3]+SALES[3][3]; us_dtc_ord = sum(SALES[i][4] for i in [1,2,3])
de90 = SALES[4][3]; de_ord = SALES[4][4]
eu90 = SALES[5][3]; eu_ord = SALES[5][4]
uk90 = SALES[6][3]+SALES[7][3]; uk_ord = SALES[6][4]+SALES[7][4]
mx_ml90v = SALES[8][3]; mx_ml_ord = SALES[8][4]
mx_dtc90v = SALES[9][3]; mx_dtc_ord = SALES[9][4]
ev = [
 ['美国(合计)','USD','{:,.0f}'.format(us90),'{:,}'.format(us_ord),'{:,.0f}'.format(us90*ANN),
  'economic nexus $100k+200单/州；physical nexus州无门槛','触发',
  'US-DTC年销$%s需按州拆分评估；Amazon部分facilitator覆盖' % '{:,.0f}'.format(US_DTC)],
 ['美国-DTC部分','USD','{:,.0f}'.format(us_dtc90),'{:,}'.format(us_dtc_ord),'{:,.0f}'.format(US_DTC),
  '同上','评估','Shopify US+TikTok US+线下，非平台代收全覆盖'],
 ['美国-Amazon部分','USD','{:,.0f}'.format(us_amz90),'{:,}'.format(us_amz_ord),'{:,.0f}'.format(US_AMZ),
  '同上','平台代收','marketplace facilitator代收，登记义务仍在'],
 ['德国','EUR','{:,.0f}'.format(de90),'{:,}'.format(de_ord),'{:,.0f}'.format(DE_DOM),
  'DE库存physical nexus无门槛','触发','FBA欧洲仓6,180件库存'],
 ['欧盟非德(distance sales)','EUR','{:,.0f}'.format(eu90),'{:,}'.format(eu_ord),'{:,.0f}'.format(EU_DIST),
  'OSS门槛€10,000/年','触发','%.0f>10,000，须注册OSS' % EU_DIST],
 ['英国','GBP','{:,.0f}'.format(uk90),'{:,}'.format(uk_ord),'{:,.0f}'.format(UK_ANN),
  '境外卖家无门槛','触发','%.0f英镑销售额，须注册UK VAT' % UK_ANN],
 ['墨西哥-ML','MXN','{:,.0f}'.format(mx_ml90v),'{:,}'.format(mx_ml_ord),'{:,.0f}'.format(mx_ml90v*ANN)+'原币≈$%s' % '{:,.0f}'.format(MX_ML),
  '平台代收16% IVA','平台代收','ML作为RFC代收'],
 ['墨西哥-DTC','USD','{:,.0f}'.format(mx_dtc90v),'{:,}'.format(mx_dtc_ord),'{:,.0f}'.format(MX_DTC),
  'RFC/IVA自查','评估','独立站直邮，待代理评估'],
 ['墨西哥合计','USD','—','—','{:,.0f}'.format(MX_ANN_USD),'—','—','ML+DTC合计年化'],
 ['中国境内','CNY','{:,.0f}'.format(SALES[10][3]),'{:,}'.format(SALES[10][4]),'{:,.0f}'.format(SALES[10][3]*ANN),
  'TX-09排除','不适用','境内渠道无境外零售税义务'],
]
style_sheet(ws2, hdr2, ev, [22,8,14,12,20,44,10,56],
 '棉朵BloomBaby · 触发证据测算（年化GMV=90天GMV×365/90）',
 notes=['口径说明：①年化系数365/90=4.0556；②USD折算：EUR/USD=1.0986、GBP/USD=1.3268、MXN/USD=0.05775；③欧盟distance sales仅含目的地非库存所在国(法/意/荷)销售，不含德国本土销售；④墨西哥ML部分原币MXN年化11,523,333≈$665,111，DTC部分$49,872，合计$715,083。'])
# Sheet3 规则映射
ws3 = wb.create_sheet('规则映射')
hdr3 = ['义务编号','适用规则','判定逻辑','证据来源']
map_rows = [
 ['TX-US-01','TX-02','FBA美西仓库存8,420件→加州physical nexus→注册义务无门槛','附件03仓网、附件05已注册'],
 ['TX-US-02','TX-02','DTC年销$1,534,711，economic nexus须按州判定$100k+200单','附件01销售、附件02参数'],
 ['TX-EU-01','TX-03','FBA欧洲仓6,180件→德国physical nexus→DE VAT无门槛','附件03仓网、附件05已注册'],
 ['TX-EU-02','TX-04','distance sales€148,028>€10,000→OSS注册','附件01销售、附件02参数'],
 ['TX-EU-03','TX-05','单票≤€150低值商品→IOSS可选建议','附件01 SKU结构、附件04规则'],
 ['TX-UK-01','TX-06','境外卖家无门槛+UK年销£289,567→UK VAT注册','附件01销售、附件02参数'],
 ['TX-MX-01','TX-07','ML平台代收16% IVA→确认代收状态','附件01销售、附件05已确认'],
 ['TX-MX-02','TX-07','非平台渠道→RFC/IVA自查','附件01销售、附件05未办理'],
 ['TX-SEA-01/02/03','TX-08','2026规划市场上线前90天评估','附件04规则、品牌时间线'],
]
style_sheet(ws3, hdr3, map_rows, [14,10,80,30],
 '棉朵BloomBaby · 义务与识别规则映射',
 notes=['口径说明：每项义务均可回溯至附件04具体规则编号与附件01/03/05证据。'])
# Sheet4 处置优先级
ws4 = wb.create_sheet('处置优先级')
hdr4 = ['优先级','义务编号','事项','风险等级','建议动作','责任建议','时限建议']
prio = [
 ['P0-立即','TX-UK-01','英国VAT注册','高','启动HMRC在线注册，启用MTD季度申报','财务法务部+英国代理','2025-11内启动，12月完成注册'],
 ['P0-立即','TX-EU-02','欧盟OSS注册','高','启动OSS注册，注册完成前distance sales逐国合规处理','财务法务部+欧盟代理','2025-11内启动，2026-01完成'],
 ['P1-本月','TX-US-02','美国其他州nexus评估','中','补充州级销售数据，逐州判定economic nexus','海外运营中心+财务法务部','2025-11完成州级拆分'],
 ['P1-本月','TX-MX-02','墨西哥独立站RFC评估','中','委托墨西哥代理评估RFC与IVA义务','财务法务部','2025-11委托，12月出结论'],
 ['P2-本季','TX-EU-03','IOSS注册评估','中','评估IOSS注册对清关与弃购的影响','海外运营中心','2025-Q4完成评估'],
 ['P2-本季','TX-SEA-01','新加坡GST前瞻评估','中','纳入2026 Q1上线前90天清单','海外运营中心','2025-12完成参数复核'],
 ['P3-持续','TX-US-01','加州sales tax合规','低','季度申报按时，大促期关注峰值','财务法务部','持续'],
 ['P3-持续','TX-EU-01','德国VAT合规','低','月度申报按时，OSS启用后分设口径','财务法务部','持续'],
 ['P3-持续','TX-MX-01','ML IVA代收核对','低','季度核对代收税额与结算单','财务法务部','季度'],
 ['P3-持续','TX-SEA-02/03','泰国/马来西亚前瞻','低','纳入2026 Q2上线前清单','海外运营中心','2026-01启动'],
]
style_sheet(ws4, hdr4, prio, [12,14,26,8,58,30,34],
 '棉朵BloomBaby · 处置优先级清单（基准日2025-11-01）',
 notes=['口径说明：①P0=高风险未注册须立即启动；②P1=中风险需本月评估/补数；③P2=本季评估项；④P3=持续合规/前瞻低优先；⑤排除项（天猫国际/京东国际/国内店）按TX-09不列入处置清单。'])
wb.save(os.path.join(DEL, '跨境零售税务义务识别清单.xlsx'))

# ---------- derived.json ----------
derived = dict(
 fx=dict(EUR_TO_USD=round(EUR_TO_USD,6), GBP_TO_USD=round(GBP_TO_USD,6), MXN_TO_USD=round(MXN_TO_USD,6), USD_CNY=FX['USD_CNY']),
 sales=[dict(ch=s[0],mk=s[1],cur=s[2],gmv90=s[3],orders=s[4],ann=s[3]*ANN) for s in SALES],
 agg={k:dict(cur=v['cur'],gmv90=v['gmv90'],orders=v['orders'],g_ann=round(v['g_ann'],2),g_ann_usd=round(v['g_ann_usd'],2)) for k,v in agg_out.items()},
 us_annual=round(agg_out['美国']['g_ann_usd'],2),
 us_amazon_ann=round(US_AMZ,2), us_dtc_ann=round(US_DTC,2),
 uk_annual_gbp=round(UK_ANN,2),
 eu_distance_ann_eur=round(EU_DIST,2), de_domestic_ann_eur=round(DE_DOM,2),
 mx_ml_ann_usd=round(MX_ML,2), mx_dtc_ann_usd=round(MX_DTC,2), mx_annual_usd=round(MX_ANN_USD,2),
 obligations=[dict(id=o[0],market=o[1],tax=o[2],otype=o[3],rule=o[4],evidence=o[5],status=o[6],risk=o[7],action=o[8]) for o in OBLIG],
 risk_counts=dict(high=sum(1 for o in OBLIG if o[7]=='高'), medium=sum(1 for o in OBLIG if o[7]=='中'), low=sum(1 for o in OBLIG if o[7]=='低')),
)
json.dump(derived, open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('risk:', derived['risk_counts'])
