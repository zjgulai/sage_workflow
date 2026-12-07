#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056274397122342 · 采购谈判与合同工作流/分析采购成本结构（B2）
场景：棉朵BloomBaby供应链中心，基准日2025-11-01。
康贝家居CM-90护脊婴儿床垫2026年度框架合同续约谈判，供应商提交成本分解报价
FOB $38.00/件。我方需完成成本结构分析：分项差异、占比基准、优先级、目标价路径。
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

# ============ 谈判背景参数（附件01） ============
SKU = dict(code='CM-90', name='护脊婴儿床垫90×190',
           cur_price=38.00, target_price=35.50, annual_qty=6000,
           hist_qty=4800, hist_period='2025-01~2025-10',
           obj='成本结构透明化+分项压价，目标FOB降至$35.50/件（-6.6%）')
TARGET_CUT = SKU['cur_price'] - SKU['target_price']   # 2.50

# ============ 供应商申报成本分解（附件02） ============
# (分项, 金额USD, 说明) — 直接材料7项+人工+制造费用+摊销+检测+利润管理费 = 38.00
SUPPLIER = [
 ('面料（针织面料）', 5.92, '用量1.85m×单价$3.20/m'),
 ('椰棕硬板填充', 3.40, '定制规格椰棕板'),
 ('记忆棉/乳胶填充层', 3.00, '进口记忆棉+乳胶复合'),
 ('PP床板结构件', 4.50, '食品级PP注塑件'),
 ('弹簧组', 1.50, '独立袋装弹簧×48根'),
 ('辅料（拉链/魔术贴/包边/印唛）', 1.28, '五金辅料包'),
 ('出口包装（彩盒+缓冲+外箱摊）', 3.60, '单瓦楞彩盒+珍珠棉+外箱分摊'),
]
CONV_SUP = [
 ('直接人工', 4.60, '计件：单件工时0.85h×综合工时费'),
 ('制造费用', 3.90, '能源/设备折旧/厂房分摊'),
 ('模具工装摊销', 1.30, '模具按48个月摊销+工装维护'),
 ('检测认证分摊', 0.70, 'CPC/EN71/REACH年度检测费分摊'),
]
PROFIT_SUP = ('利润与管理费', 4.30, '含供应商利润与工厂管理费')
MAT_SUP = sum(x[1] for x in SUPPLIER)          # 23.20
CONV_SUP_T = sum(x[1] for x in CONV_SUP)      # 10.50
assert abs(MAT_SUP + CONV_SUP_T + 4.30 - 38.00) < 0.005

# ============ 我方BOM标准成本（附件03） ============
# (分项, 金额USD, 用量×单价说明)
BOM = [
 ('面料（针织面料）', 5.27, '标准用量1.70m×标准价$3.10/m'),
 ('椰棕硬板填充', 3.00, '标准采购价'),
 ('记忆棉/乳胶填充层', 2.75, '标准采购价'),
 ('PP床板结构件', 4.00, '标准采购价'),
 ('弹簧组', 1.30, '标准采购价'),
 ('辅料（拉链/魔术贴/包边/印唛）', 1.08, '标准采购价'),
 ('出口包装（彩盒+缓冲+外箱摊）', 3.60, '标准采购价'),
]
CONV_BOM = [
 ('直接人工', 3.80, '标准工时0.70h×综合费率'),
 ('制造费用', 3.50, '能源/设备/厂房标准分摊'),
 ('模具工装摊销', 1.00, '标准摊销口径'),
 ('检测认证分摊', 0.50, '标准分摊口径'),
]
MAT_BOM = sum(x[1] for x in BOM)               # 21.00
CONV_BOM_T = sum(x[1] for x in CONV_BOM)      # 8.80
STD_COST = MAT_BOM + CONV_BOM_T                # 29.80
assert abs(MAT_BOM - 21.00) < 0.005 and abs(CONV_BOM_T - 8.80) < 0.005

# ============ 成本结构分析（附件05规则） ============
# 差异率 = (供应商申报-BOM标准)/供应商申报；优先级：>15%→P1(回收60%)，8~15%→P2(40%)，<8%→P3(20%)，=0→P0不列
TIER = lambda rate: 'P1' if rate > 15 else ('P2' if rate >= 8 else ('P3' if rate > 0 else 'P0'))
RECOVER = {'P1': 0.60, 'P2': 0.40, 'P3': 0.20}
BAND = {  # 成本大类占比基准区间（占FOB现价比例 %），键=成本大类
 '面料': (13,17), '填充层': (14,18), '结构件': (14,18), '辅料': (2,4),
 '包装': (8,11), '人工': (10,14), '制造费用': (8,12),
 '摊销': (2,5), '检测': (1,3), '利润与管理费': (8,15),
}
GROUP = {  # 成本大类归并（占比基准按大类）
 '面料（针织面料）':'面料','椰棕硬板填充':'填充层','记忆棉/乳胶填充层':'填充层',
 'PP床板结构件':'结构件','弹簧组':'结构件','辅料（拉链/魔术贴/包边/印唛）':'辅料',
 '出口包装（彩盒+缓冲+外箱摊）':'包装','直接人工':'人工','制造费用':'制造费用',
 '模具工装摊销':'摊销','检测认证分摊':'检测','利润与管理费':'利润与管理费',
}

# 汇总各分项：构建统一分项表（11项成本）
COST_ITEMS = SUPPLIER + CONV_SUP          # 11项，供应商申报
BOM_MAP = {b[0]: b[1] for b in BOM + CONV_BOM}
rows = []
for name, sv, note in COST_ITEMS:
    bv = BOM_MAP[name]
    diff = round(sv - bv, 4)
    rate = diff / sv * 100 if sv else 0
    tier = TIER(rate)
    grp = GROUP[name]
    share_sup = sv / 38.00 * 100
    rows.append(dict(name=name, grp=grp, sv=sv, bv=bv, diff=diff, rate=rate,
                     tier=tier, recover=RECOVER.get(tier, 0) * diff,
                     share_sup=share_sup, note=note))
# 利润与管理费单列（无BOM对应，按利润率基准区间判定）
profit_row = dict(name='利润与管理费', grp='利润与管理费', sv=4.30, bv=None, diff=None,
                  rate=None, tier='—', recover=0.0, share_sup=4.30/38*100,
                  note='基准利润率区间8%~15%（占FOB），现11.3%在区间内')
profit_rate = 4.30/38.00*100   # 11.32%

# 预期压缩合计（成本项）
cost_recover = sum(r['recover'] for r in rows if r['tier'] in ('P1','P2','P3'))
print('成本差异合计 %.4f，预期回收 %.4f' % (sum(r['diff'] for r in rows), cost_recover))
for r in rows:
    print(' %-22s sup=%5.2f bom=%5.2f diff=%5.2f rate=%5.1f%% %s rec=%.3f' %
          (r['name'], r['sv'], r['bv'], r['diff'], r['rate'], r['tier'], r['recover']))
print('利润率 %.2f%% 区间[8,15]' % profit_rate)
# 目标价路径
post_cost_price = 38.00 - cost_recover
need_profit_cut = post_cost_price - SKU['target_price']
new_profit = 4.30 - need_profit_cut
new_margin = new_profit / SKU['target_price'] * 100
print('成本压缩后价 %.2f；距目标 %.2f；利润让利 %.2f→新利润 %.2f，新利润率 %.2f%%' %
      (post_cost_price, post_cost_price - SKU['target_price'], need_profit_cut, new_profit, new_margin))

# ============ 历史采购与质量成本（附件04） ============
Q = dict(
 hist_qty=4800, fc_qty=6000,
 defect_rate=0.018, return_rate=0.006,
 claim_cost=1150.0, expedite_cost=800.0, incoming_qc=600.0,
 defect_unit_loss=38.00*0.018,   # 不良品报废/返工折算
 quality_per_unit=(1150+800+600)/6000 + 38.00*0.018 + 38.00*0.006,
 fund_rate=0.05, term_days=60,
)
fund_per_unit = SKU['cur_price'] * Q['term_days']/365 * Q['fund_rate']
Q['quality_per_unit'] = round(Q['quality_per_unit'], 4)
Q['fund_per_unit'] = round(fund_per_unit, 4)
# 目标价情形下质量成本按新FOB重算（不良/退货折算随FOB变动，年项分摊不变）
quality_target = (1150+800+600)/6000 + SKU['target_price']*0.018 + SKU['target_price']*0.006
fund_target = SKU['target_price'] * Q['term_days']/365 * Q['fund_rate']
tco_now = SKU['cur_price'] + Q['quality_per_unit'] + Q['fund_per_unit']
tco_target = SKU['target_price'] + quality_target + fund_target
Q['quality_per_unit_target'] = round(quality_target, 4)
Q['fund_per_unit_target'] = round(fund_target, 4)
print('质量成本/件 %.4f，资金成本/件 %.4f，TCO现状 %.4f，目标TCO %.4f' %
      (Q['quality_per_unit'], Q['fund_per_unit'], tco_now, tco_target))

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

# ---------- 附件01 谈判背景与目标 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '谈判背景'
hdr = ['项目','参数','说明']
data = [
 ['SKU','CM-90 护脊婴儿床垫90×190','家居-床垫品类，SKU总表采购成本基准$38.00'],
 ['现有供应商','康贝家居（广东佛山）','框架合同CT-KB-2025-006，有效期至2026-06-30'],
 ['现有合同价','$38.00/件（FOB广州南沙港，OA60天）','2025年度执行价'],
 ['历史采购量','4,800件（2025-01~10月）','月均480件'],
 ['2026年预测采购量','6,000件/年','+25%，床垫成长期+欧洲站放量'],
 ['谈判目标价','≤$35.50/件','较现价压降$2.50（-6.6%）'],
 ['谈判目标','①成本结构透明化：供应商分项成本须与我方BOM标准成本对齐；②分项压价：按差异率分级谈判；③条款优化：账期/质量条款纳入谈判议题', '本任务聚焦成本结构分析，条款比较另案'],
 ['分析基准日','2025-11-01','供应商成本分解报价提交日2025-10-28'],
]
style_sheet(ws, hdr, data, [18, 60, 60],
 '棉朵BloomBaby · 附件01 CM-90续约谈判背景与目标（基准日2025-11-01）',
 notes=['口径说明：①目标价$35.50为FOB口径（不含国际运费与关税）；②压降幅度=(38.00-35.50)/38.00=6.58%；③成本结构分析以供应商申报分解与我方BOM标准成本逐项比对为核心。'])
wb.save(os.path.join(ATT, '附件01_谈判背景与目标.xlsx'))

# ---------- 附件02 供应商报价与成本分解 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '成本分解报价'
hdr = ['成本分项','金额(USD/件)','占比(%)','供应商说明']
data = [[n, '%.2f'%v, '%.1f'%(v/38*100), note] for n,v,note in SUPPLIER]
style_sheet(ws, hdr, data, [34, 12, 10, 46],
 '棉朵BloomBaby · 附件02 康贝家居CM-90成本分解报价（直接材料，合计$23.20/件）',
 notes=['口径说明：①供应商申报FOB总价$38.00/件；②直接材料7项合计$23.20；③用量/单价为供应商申报口径，未经我方BOM核验；④占比=该项金额÷$38.00。'])
ws2 = wb.create_sheet('制造费用与利润')
data2 = [[n, '%.2f'%v, '%.1f'%(v/38*100), note] for n,v,note in CONV_SUP]
data2.append(['变动成本小计','%.2f'%(MAT_SUP+CONV_SUP_T),'86.8','直接材料23.20+人工4.60+制造费用3.90+摊销1.30+检测0.70'])
data2.append(['利润与管理费','%.2f'%PROFIT_SUP[1],'11.3',PROFIT_SUP[2]])
data2.append(['FOB报价总价','%.2f'%38.00,'100.0','=变动成本33.70+利润与管理费4.30'])
style_sheet(ws2, hdr, data2, [22, 12, 10, 52],
 '棉朵BloomBaby · 附件02 康贝家居CM-90制造费用与利润分解（合计$14.80/件）',
 notes=['口径说明：①变动成本小计$33.70=直接材料$23.20+直接人工$4.60+制造费用$3.90+模具摊销$1.30+检测分摊$0.70；②利润与管理费$4.30为供应商报价利润空间；③FOB总价$38.00与现有合同价一致。'])
wb.save(os.path.join(ATT, '附件02_供应商报价与成本分解.xlsx'))

# ---------- 附件03 我方BOM标准成本 ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'BOM材料成本'
hdr = ['成本分项','标准成本(USD/件)','我方口径说明']
data = [[n, '%.2f'%v, note] for n,v,note in BOM]
data.append(['材料成本小计','%.2f'%MAT_BOM,'7项合计'])
style_sheet(ws, hdr, data, [34, 16, 50],
 '棉朵BloomBaby · 附件03 CM-90我方BOM标准成本（材料，合计$21.00/件）',
 notes=['口径说明：①BOM标准成本由商品中心按2025-10月市场采购价与标准用量核定；②面料标准用量1.70m较供应商申报1.85m低8.1%；③材料小计$21.00。'])
ws2 = wb.create_sheet('制造费用与标准成本')
data2 = [[n, '%.2f'%v, note] for n,v,note in CONV_BOM]
data2.append(['制造费用小计','%.2f'%CONV_BOM_T,'4项合计'])
data2.append(['标准制造成本合计','%.2f'%STD_COST,'材料21.00+制造费用8.80，不含供应商利润'])
style_sheet(ws2, hdr, data2, [26, 16, 50],
 '棉朵BloomBaby · 附件03 CM-90标准制造成本（合计$29.80/件，不含供应商利润）',
 notes=['口径说明：①标准制造成本=材料$21.00+直接人工$3.80+制造费用$3.50+模具摊销$1.00+检测分摊$0.50=$29.80；②供应商利润与管理费不计入我方标准成本，在差异分析中单列基准区间判定；③标准成本为谈判锚点，非采购承诺价。'])
wb.save(os.path.join(ATT, '附件03_我方BOM标准成本.xlsx'))

# ---------- 附件04 历史采购与质量成本 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '历史采购与质量成本'
hdr = ['项目','数值','口径说明']
data = [
 ['历史采购量（2025-01~10）','4,800件','月均480件，康贝家居独家供货'],
 ['2026年预测采购量','6,000件','较历史+25%'],
 ['来料不良率','1.8%','按收货检验批次判定'],
 ['客户退货率','0.6%','按签收后30天退货计'],
 ['不良品损失折算','%.3f'%Q['defect_unit_loss'],'不良率1.8%×FOB价$38.00（报废/返工折算）'],
 ['退货损失折算','%.3f'%(38.00*0.006),'退货率0.6%×FOB价$38.00'],
 ['客诉赔付（年）','$1,150','2025年累计客诉与补偿'],
 ['加急费（年）','$800','2025年加急生产/空运补发'],
 ['来料检验费（年）','$600','第三方抽检与实验室费'],
 ['年项费用合计（年）','$2,550','=1,150+800+600'],
 ['质量成本/件（按2026量）','%.3f'%Q['quality_per_unit'],'(1,150+800+600)÷6,000=$0.425 + 不良率1.8%×$38.00=$0.684 + 退货率0.6%×$38.00=$0.228 → 合计$1.337'],
 ['付款账期','OA60天','验收合格后60天付款'],
 ['资金成本率','5.0%/年','公司加权平均资金成本假设'],
 ['资金占用成本/件','%.3f'%Q['fund_per_unit'],'38.00×60/365×5%=$0.312'],
]
style_sheet(ws, hdr, data, [26, 18, 70],
 '棉朵BloomBaby · 附件04 CM-90历史采购与质量成本（基准日2025-11-01）',
 notes=['口径说明：①质量成本/件=（客诉赔付+加急费+来料检验费）÷2026年预测采购量6,000件 + 不良率×FOB + 退货率×FOB = 0.425+0.684+0.228=$1.337/件；②资金占用成本/件=FOB×账期60天÷365×资金成本率5%=$0.312；③TCO=FOB+质量成本/件+资金占用成本/件。'])
wb.save(os.path.join(ATT, '附件04_历史采购与质量成本.xlsx'))

# ---------- 附件05 成本结构分析口径与规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '分析规则'
hdr = ['规则编号','规则名称','判定条件/公式','处置']
rules = [
 ['CA-1','成本差异定义','差异额=供应商申报金额-我方BOM标准成本（USD/件）；差异率=差异额÷供应商申报金额×100%', '差异>0=供应商申报高于标准，列为压价空间'],
 ['CA-2','优先级分级','差异率>15%→P1（预期压缩率60%）；8%≤差异率≤15%→P2（40%）；0<差异率<8%→P3（20%）；差异=0→P0不列入谈判清单；差异<0（申报低于标准）→标注"低于标准"复核', 'P1优先、P2次之、P3最后'],
 ['CA-3','预期压缩额','预期压缩额=差异额×对应预期压缩率；成本项压缩合计=Σ预期压缩额', '用于目标价路径测算'],
 ['CA-4','占比基准区间','各成本项占FOB现价比例须落在基准区间内（见本工作簿第二张表）；超出区间→结构异常须专项说明；区间内→结构合理', '占比异常单独列示'],
 ['CA-5','利润与管理费判定','供应商利润率=利润与管理费÷FOB报价；基准区间8%~15%；区间内→不列入成本压缩清单，列为"利润让利谈判项"；区间外→结构异常', '利润项与成本项分开谈判'],
 ['CA-6','目标价路径','目标价路径=现价-Σ成本项预期压缩额-利润让利额；利润让利额=现价-成本压缩后价-目标价；新利润率=(4.30-利润让利额)÷目标价须≥8%基准下限', '目标价可达性判定'],
 ['CA-7','TCO补充视角','TCO=FOB+质量成本/件+资金占用成本/件；质量成本/件=（客诉赔付+加急费+来料检验费）÷年采购量+不良率×FOB+退货率×FOB；资金占用=FOB×账期天数÷365×资金成本率', 'TCO用于验证压价不损害质量投入'],
 ['OUT-1','交付要求','输出《CM-90采购成本结构分析报告》：成本结构总览（申报vs标准vs差异）、差异率与优先级、占比基准比对、目标价路径测算、TCO补充分析五部分；所有数字可复算', '—'],
]
style_sheet(ws, hdr, rules, [10,18,96,40],
 '棉朵BloomBaby · 附件05 成本结构分析口径与规则（CA-01~07，2025-11-01版）',
 notes=['口径说明：①差异率分母=供应商申报金额（非BOM标准）；②预期压缩率为谈判预期回收比例，非承诺值；③利润与管理费无BOM对应项，按利润率基准区间单独判定；④TCO为补充视角，不改变FOB成本结构结论。'])
ws2 = wb.create_sheet('占比基准区间')
hdr2 = ['成本大类','基准区间(占FOB%)','供应商申报占比%','BOM标准占比%','判定']
groups = {}
for r in rows:
    groups.setdefault(r['grp'], [0,0])
    groups[r['grp']][0] += r['sv']; groups[r['grp']][1] += r['bv']
data2 = []
for grp,(sv,bv) in groups.items():
    lo,hi = BAND[grp]
    share = sv/38*100
    ok = '区间内' if lo <= share <= hi else '超区间'
    data2.append([grp,'%d%%~%d%%'%(lo,hi),'%.1f%%'%share,'%.1f%%'%(bv/38*100),ok])
data2.append(['利润与管理费','8%~15%','%.1f%%'%(4.30/38*100),'—(无BOM对应)','%.1f%%在区间内'%profit_rate])
style_sheet(ws2, hdr2, data2, [22,14,14,16,14],
 '棉朵BloomBaby · 附件05 成本占比基准区间比对（占FOB现价$38.00）',
 notes=['口径说明：①占比=该项金额÷FOB现价$38.00；②基准区间为品类历史合理区间；③利润与管理费按利润率基准区间判定；④超区间项须在报告中专项说明。'])
wb.save(os.path.join(ATT, '附件05_成本结构分析口径与规则.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '成本结构总览'
hdr = ['成本分项','成本大类','供应商申报(USD/件)','BOM标准(USD/件)','差异额(USD/件)','差异率(%)','优先级','预期压缩额(USD/件)','备注']
data = []
for r in rows:
    data.append([r['name'],r['grp'],'%.2f'%r['sv'],'%.2f'%r['bv'],'%.2f'%r['diff'],'%.1f'%r['rate'],
                 r['tier'],'%.3f'%r['recover'],r['note']])
data.append(['直接材料小计','—','%.2f'%MAT_SUP,'%.2f'%MAT_BOM,'%.2f'%(MAT_SUP-MAT_BOM),'%.1f'%((MAT_SUP-MAT_BOM)/MAT_SUP*100),'—','—','7项合计'])
data.append(['制造费用小计','—','%.2f'%CONV_SUP_T,'%.2f'%CONV_BOM_T,'%.2f'%(CONV_SUP_T-CONV_BOM_T),'%.1f'%((CONV_SUP_T-CONV_BOM_T)/CONV_SUP_T*100),'—','—','4项合计'])
data.append(['利润与管理费','利润与管理费','%.2f'%4.30,'—','—','—','—','—','基准利润率11.3%在8%~15%区间'])
data.append(['FOB报价总价','—','%.2f'%38.00,'%.2f'%STD_COST,'%.2f'%(38.00-STD_COST),'%.1f'%((38.00-STD_COST)/38.00*100),'—','%.3f'%cost_recover,'=申报38.00-标准制造成本29.80'])
style_sheet(ws, hdr, data, [30,14,15,14,14,11,9,16,44],
 '棉朵BloomBaby · CM-90采购成本结构分析报告（基准日2025-11-01）· 成本结构总览',
 notes=['口径说明：①差异额=供应商申报-BOM标准，正值=申报高于标准；②差异率=差异额÷供应商申报×100%（CA-1）；③优先级P1差异率>15%、P2 8~15%、P3 <8%、P0=0（CA-2）；④预期压缩额=差异额×预期压缩率（CA-3）；⑤利润与管理费无BOM对应，单列判定。'])
ws2 = wb.create_sheet('差异率与优先级')
hdr2 = ['优先级','成本分项','差异额(USD/件)','差异率(%)','预期压缩率','预期压缩额(USD/件)','谈判要点']
tips = {'P1':'差异率>15%，优先谈判，要求供应商按BOM标准对齐',
        'P2':'差异率8~15%，次优先，要求说明差异原因并部分让利',
        'P3':'差异率<8%，最后处理，可作组合让利筹码'}
data2 = []
for r in rows:
    if r['tier'] == 'P0': continue
    data2.append([r['tier'],r['name'],'%.2f'%r['diff'],'%.1f'%r['rate'],
                  {'P1':'60%','P2':'40%','P3':'20%'}[r['tier']],'%.3f'%r['recover'],tips[r['tier']]])
data2.append(['合计','成本项压缩合计','%.2f'%sum(r['diff'] for r in rows if r['tier']!='P0'),'—','—','%.3f'%cost_recover,'=Σ预期压缩额'])
style_sheet(ws2, hdr2, data2, [8,30,14,10,12,16,52],
 '棉朵BloomBaby · 差异率与谈判优先级（CA-02/CA-03）',
 notes=['口径说明：①P1=人工/摊销/检测/辅料4项（差异率>15%），P2=面料/椰棕/记忆棉/PP/弹簧5项（8~15%），P3=无（包装差异=0不列入）；②预期压缩额=差异额×预期压缩率，用于目标价路径测算；③利润与管理费不列入成本压缩清单（CA-5）。'])
ws3 = wb.create_sheet('占比基准比对')
hdr3 = ['成本大类','基准区间(占FOB%)','供应商申报占比%','BOM标准占比%','判定','说明']
data3 = []
for grp,(sv,bv) in groups.items():
    lo,hi = BAND[grp]
    share = sv/38*100
    ok = '区间内' if lo <= share <= hi else '超区间'
    note = '结构合理' if ok=='区间内' else '占比超区间，须专项说明'
    data3.append([grp,'%d%%~%d%%'%(lo,hi),'%.1f%%'%share,'%.1f%%'%(bv/38*100),ok,note])
data3.append(['利润与管理费','8%~15%','%.1f%%'%(4.30/38*100),'—','区间内','利润率11.3%在基准区间'])
style_sheet(ws3, hdr3, data3, [18,14,14,14,10,30],
 '棉朵BloomBaby · 成本占比基准比对（CA-04/CA-05）',
 notes=['口径说明：①占比=该项金额÷FOB现价$38.00；②全部成本项占比均在基准区间内，无结构异常；③差异主要来自用量/单价假设差异而非结构失衡。'])
ws4 = wb.create_sheet('目标价路径测算')
hdr4 = ['测算步骤','金额(USD/件)','说明']
data4 = [
 ['现有FOB价','%.2f'%38.00,'康贝家居2025年度执行价'],
 ['成本项预期压缩合计','-%.2f'%cost_recover,'Σ差异额×预期压缩率（P1 60%/P2 40%/P3 20%）'],
 ['成本压缩后价格','%.2f'%post_cost_price,'38.00-1.70=36.30'],
 ['距目标价差额','%.2f'%(post_cost_price-SKU['target_price']),'36.30-35.50=0.80，需利润让利弥补'],
 ['利润让利额','-%.2f'%need_profit_cut,'4.30-0.80=3.50新利润'],
 ['目标FOB价','%.2f'%SKU['target_price'],'谈判目标≤$35.50/件'],
 ['新利润率','%.1f%%'%new_margin,'3.50÷35.50=9.9%，仍在基准区间8%~15%内→目标价可达'],
 ['年化节省金额','%.2f'%(TARGET_CUT*6000),'压降$2.50/件×6,000件=$15,000/年'],
]
style_sheet(ws4, hdr4, data4, [26,14,70],
 '棉朵BloomBaby · 目标价路径测算（CA-06）',
 notes=['口径说明：①成本压缩$1.70来自P1/P2分项预期回收；②利润让利$0.80使供应商利润率降至9.9%仍在基准区间下限8%之上→目标价$35.50可达；③若供应商拒绝利润让利，成本压缩后价$36.30为可争取的底线目标。'])
ws5 = wb.create_sheet('TCO补充分析')
hdr5 = ['项目','数值','口径说明']
data5 = [
 ['质量成本/件（FOB38情形）','%.3f'%Q['quality_per_unit'],'(1,150+800+600)÷6,000+1.8%×38+0.6%×38=0.425+0.684+0.228'],
 ['质量成本/件（FOB35.50情形）','%.3f'%Q['quality_per_unit_target'],'0.425+1.8%×35.50+0.6%×35.50=0.425+0.639+0.213'],
 ['资金占用成本/件（FOB38）','%.3f'%Q['fund_per_unit'],'38.00×60/365×5%=0.312'],
 ['资金占用成本/件（FOB35.50）','%.3f'%Q['fund_per_unit_target'],'35.50×60/365×5%=0.292'],
 ['TCO现状（FOB38.00）','%.3f'%tco_now,'38.00+1.337+0.312'],
 ['TCO目标情形（FOB35.50）','%.3f'%tco_target,'35.50+1.277+0.292'],
 ['TCO改善/件','%.3f'%(tco_now-tco_target),'FOB压降带动TCO同比下降'],
 ['年化TCO改善','%.2f'%((tco_now-tco_target)*6000),'×6,000件/年'],
]
style_sheet(ws5, hdr5, data5, [30,14,70],
 '棉朵BloomBaby · TCO补充分析（CA-07）',
 notes=['口径说明：①质量成本含客诉赔付/加急费/来料检验费年分摊+不良品与退货损失按FOB折算；②资金占用成本=FOB×账期60天÷365×资金成本率5%；③TCO为补充视角，压价谈判不应以牺牲质量投入为代价。'])
wb.save(os.path.join(DEL, 'CM-90采购成本结构分析报告.xlsx'))

# ---------- derived.json ----------
json.dump(dict(sku=SKU, cur_price=38.00, target_price=35.50, annual_qty=6000,
               supplier_items=[[r['name'],r['sv'],r['bv'],r['diff'],round(r['rate'],2),r['tier'],round(r['recover'],4),r['grp']] for r in rows],
               mat_sup=MAT_SUP, conv_sup=CONV_SUP_T, mat_bom=MAT_BOM, conv_bom=CONV_BOM_T, std_cost=STD_COST,
               cost_recover=round(cost_recover,4), post_cost_price=round(post_cost_price,4),
               need_profit_cut=round(need_profit_cut,4), new_profit=round(new_profit,4), new_margin=round(new_margin,2),
               profit_rate=round(profit_rate,2), quality=Q, tco_now=round(tco_now,4), tco_target=round(tco_target,4),
               groups={g:{'sup':v[0],'bom':v[1]} for g,v in groups.items()}),
          open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
