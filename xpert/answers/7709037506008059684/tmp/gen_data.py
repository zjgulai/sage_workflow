#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037506008059684 评估目标市场竞争（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，东南亚市场进入团队对印尼婴童洗护市场做竞争对标（基准日2026-02-10）。
# 三维评估：成分/价格/渠道。规则体系CB-01~08：全集圈定→成分评分IS→价格归一IDR/100ml分带
# →渠道覆盖评分CS→质价比VE→综合竞争指数CCI→九宫格定位与空隙判定→棉朵切入建议。
# 与同s3姊妹题差异化：T7=沙特纸尿裤市场份额格局+价格带空隙（份额单维）；
# 本题=印尼婴童洗护头部品牌成分/价格/渠道三维对标+九宫格定位+HALAL/BPOM双证准入门槛+新进入者拟定价评估。
# 自包含：品牌台账/规则/成分/价格/渠道全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_DATE = dt.date(2026, 2, 10)     # 竞品快照采集基准日
BRAND = '棉朵BloomBaby'
RPT = '印尼婴童洗护市场竞争对标评估'
VE_ANCHOR = 5000                     # 质价比经济锚 IDR/100ml（CB-05）

# ============ 附件01 头部品牌台账（B-01~B-08） ============
# (code, 品牌, 国别, 母公司/背景, 定位, 在印SKU数, 主力SKU, 全渠道月销万件, 梯队)
BRANDS = [
 ('B-01', 'Zwitsal', '荷兰', '联合利华（印尼在地化生产）', '大众', 42, 'Baby Bath Natural 2in1 300ml', 210, 'T1'),
 ('B-02', 'Cussons Baby', '英国', 'PZ Cussons（印尼产）', '大众', 38, 'Baby 2in1 Shampoo & Bath 200ml', 165, 'T1'),
 ('B-03', "Johnson's Baby", '美国', 'Kenvue（原强生消费品）', '中端', 45, 'Top-to-Toe Bath 200ml', 95, 'T2'),
 ('B-04', 'Pigeon', '日本', '贝亲株式会社', '中端', 52, 'Baby Wash 2in1 200ml', 60, 'T2'),
 ('B-05', 'PureBB', '印尼', '本土母婴品牌', '经济', 18, 'PureBB Wash 2in1 200ml', 110, 'T2'),
 ('B-06', 'Sleek Baby', '印尼', 'Kino集团', '经济', 24, 'Sleek Baby 2in1 Bath 250ml', 85, 'T2'),
 ('B-07', 'Buds Organics', '马来西亚', '有机婴童护理品牌', '高端', 15, 'Cherished Organics Head-to-Toe 150ml', 12, 'T3'),
 ('B-08', 'Bambi', '印尼', 'Wings集团', '经济', 30, 'Bambi Baby 2in1 Bath 200ml', 45, 'T3'),
]
assert len(BRANDS) == 8
B_OF = {b[0]: b for b in BRANDS}
TIER = {c: [b[0] for b in BRANDS if b[8] == c] for c in ('T1', 'T2', 'T3')}
assert TIER == {'T1': ['B-01', 'B-02'], 'T2': ['B-03', 'B-04', 'B-05', 'B-06'], 'T3': ['B-07', 'B-08']}
SALES_TOTAL = sum(b[7] for b in BRANDS)
assert SALES_TOTAL == 782

# ============ 附件03 成分与宣称对标（CB-02：8项特征加权） ============
# 权重顺序：BPOM注册2 / HALAL认证3 / 低敏1 / 无paraben1 / 无SLS1 / 无酒精0.5 / 无矿油0.5 / 天然占比≥80% 1
FEATS = [('BPOM注册有效', 2.0), ('HALAL清真认证', 3.0), ('低敏测试宣称', 1.0), ('无paraben防腐剂', 1.0),
         ('无SLS/SLES表活', 1.0), ('无酒精', 0.5), ('无矿物油', 0.5), ('天然来源成分≥80%', 1.0)]
# 1=具备 0=不具备 P=认证申请中（CB-02不计分）
ING = {
 'B-01': [1, 1, 1, 0, 0, 1, 0, 0],
 'B-02': [1, 1, 1, 0, 0, 0, 0, 0],
 'B-03': [1, 1, 1, 1, 0, 1, 1, 0],
 'B-04': [1, 1, 1, 1, 1, 1, 1, 0],
 'B-05': [1, 1, 0, 0, 0, 0, 0, 0],
 'B-06': [1, 1, 1, 0, 0, 0, 0, 1],
 'B-07': [1, 1, 1, 1, 1, 1, 1, 1],
 'B-08': [1, 'P', 1, 0, 0, 0, 0, 0],
}
def iscore(code):
    return sum(w for v, (_, w) in zip(ING[code], FEATS) if v == 1)
IS = {c: iscore(c) for c in ING}
assert IS == {'B-01': 6.5, 'B-02': 6.0, 'B-03': 8.0, 'B-04': 9.0,
              'B-05': 5.0, 'B-06': 7.0, 'B-07': 10.0, 'B-08': 3.0}, IS
def ing_tier(v):
    return '高标' if v >= 8 else ('进阶' if v >= 6 else '基础')
ITIER = {c: ing_tier(IS[c]) for c in IS}
assert sorted(ITIER.values()) == ['基础', '基础', '进阶', '进阶', '进阶', '高标', '高标', '高标']

# ============ 附件04 价格带与规格对标（CB-03） ============
# (code, 主力SKU规格ml, 零售价IDR)
PRICE = {
 'B-01': (300, 19500), 'B-02': (200, 16000), 'B-03': (200, 24500), 'B-04': (200, 32000),
 'B-05': (200, 9800),  'B-06': (250, 13750), 'B-07': (150, 89000), 'B-08': (200, 11000),
}
UNIT = {c: p / m * 100 for c, (m, p) in PRICE.items()}
assert {c: round(u) for c, u in UNIT.items()} == {
 'B-01': 6500, 'B-02': 8000, 'B-03': 12250, 'B-04': 16000,
 'B-05': 4900, 'B-06': 5500, 'B-07': 59333, 'B-08': 5500}
def pband(u):
    return '经济带' if u <= 8000 else ('中端带' if u <= 15000 else '高端带')
BAND = {c: pband(UNIT[c]) for c in UNIT}
assert sorted(BAND.values()) == ['中端带', '经济带', '经济带', '经济带', '经济带', '经济带', '高端带', '高端带']

# ============ 附件05 渠道覆盖与电商表现（CB-04） ============
CHS = ['Indomaret系迷你超市', 'Alfamart系迷你超市', '大型商超', '传统渠道',
       'Shopee官方店', 'Tokopedia官方店', 'TikTok Shop', '母婴专营连锁']
# 1=近90天在售覆盖 0=未覆盖
COVER = {
 'B-01': [1, 1, 1, 1, 1, 1, 1, 1],
 'B-02': [1, 1, 1, 1, 1, 1, 0, 1],
 'B-03': [1, 1, 1, 0, 1, 1, 1, 1],
 'B-04': [0, 0, 1, 0, 1, 1, 0, 1],
 'B-05': [1, 1, 0, 1, 1, 1, 0, 0],
 'B-06': [1, 1, 0, 1, 1, 1, 0, 0],
 'B-07': [0, 0, 0, 0, 1, 1, 1, 0],
 'B-08': [1, 0, 0, 1, 0, 1, 0, 0],
}
CN = {c: sum(v) for c, v in COVER.items()}
assert CN == {'B-01': 8, 'B-02': 7, 'B-03': 7, 'B-04': 4,
              'B-05': 5, 'B-06': 5, 'B-07': 3, 'B-08': 3}, CN
CS = {c: CN[c] / 8 * 10 for c in CN}
CH_PEN = {CHS[i]: sum(v[i] for v in COVER.values()) for i in range(8)}
assert CH_PEN['TikTok Shop'] == 3 and CH_PEN['Shopee官方店'] == 7 and CH_PEN['Tokopedia官方店'] == 8
# (Shopee+Tokopedia月销万件, 官方店评分)
ECOM = {
 'B-01': (68, 4.9), 'B-02': (52, 4.8), 'B-03': (38, 4.9), 'B-04': (26, 4.9),
 'B-05': (34, 4.7), 'B-06': (29, 4.8), 'B-07': (8, 4.9), 'B-08': (11, 4.6),
}
E_SALES = sum(v[0] for v in ECOM.values())
assert E_SALES == 266
E_RATIO = E_SALES / SALES_TOTAL * 100
assert round(E_RATIO, 1) == 34.0

# ============ 质价比 VE（CB-05）与综合竞争指数 CCI（CB-06） ============
VE = {c: IS[c] * VE_ANCHOR / UNIT[c] for c in IS}
MAXVE = max(VE.values())
assert max(VE, key=VE.get) == 'B-06'
CCI = {c: IS[c] * 0.3 + CS[c] * 0.4 + (VE[c] / MAXVE) * 10 * 0.3 for c in IS}
RANK = sorted(CCI, key=lambda c: -CCI[c])
assert RANK == ['B-01', 'B-06', 'B-03', 'B-02', 'B-05', 'B-04', 'B-07', 'B-08'], RANK

# ============ 九宫格（CB-07）：价格带×成分档 ============
BANDS = ['经济带', '中端带', '高端带']
ITIERS = ['基础', '进阶', '高标']
GRID = {b: {t: [] for t in ITIERS} for b in BANDS}
for b in BRANDS:
    c = b[0]
    GRID[BAND[c]][ITIER[c]].append(c)
assert GRID['经济带']['基础'] == ['B-05', 'B-08']
assert GRID['经济带']['进阶'] == ['B-01', 'B-02', 'B-06']
assert GRID['中端带']['高标'] == ['B-03']
assert GRID['高端带']['高标'] == ['B-04', 'B-07']
assert sum(len(v) for row in GRID.values() for v in row.values()) == 8

# ============ 附件02 棉朵拟进入产品组合 ============
# (sku, 品名, 规格, 拟零售IDR, 归一单价, 波次)
IN_SKUS = [
 ('SKU-IN-01', '婴儿洗发沐浴露二合一300ml（对标主力SKU）', '300ml', 44400, 14800.0, '第一波'),
 ('SKU-IN-02', '婴儿润肤乳200ml', '200ml', 29600, 14800.0, '第一波组合铺货'),
 ('SKU-IN-03', '婴儿护臀膏100g', '100g', 14800, 14800.0, '第一波组合铺货'),
]
IN_UNIT = IN_SKUS[0][4]
assert pband(IN_UNIT) == '中端带'   # 14,800 ≤ 15,000
IN_IS_PENDING = 1.0 + 1.0 + 1.0 + 0.5 + 0.5 + 1.0   # 双证申请中：低敏+无paraben+无SLS+无酒精+无矿油+天然 = 5.0
IN_IS_CERT = 2.0 + 3.0 + 1.0 + 1.0 + 1.0 + 0.5 + 0.5 + 1.0  # 双证齐全 = 10.0
assert IN_IS_PENDING == 5.0 and IN_IS_CERT == 10.0
IN_VE = IN_IS_CERT * VE_ANCHOR / IN_UNIT
assert round(IN_VE, 2) == 3.38 and IN_VE > VE['B-03'] and IN_VE > VE['B-04']

print('IS', IS)
print('UNIT', {c: round(u) for c, u in UNIT.items()})
print('CS', {c: round(v, 2) for c, v in CS.items()})
print('VE', {c: round(v, 2) for c, v in VE.items()})
print('CCI rank', [(c, round(CCI[c], 2)) for c in RANK])
print('电商月销', E_SALES, '占比', round(E_RATIO, 1), '%')

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '头部品牌台账'
write_title(ws, f'{BRAND} · 附件01 印尼婴童洗护头部品牌台账（竞品快照采集基准日{BASE_DATE}）', 9)
ws.append([])
hdr = ['品牌编号', '品牌', '国别', '母公司/背景', '市场定位', '在印SKU数', '对标主力SKU（洗发沐浴二合一）', '全渠道月销（万件）', '销量梯队']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for b in BRANDS:
    ws.append(list(b))
autowidth(ws, [9, 16, 8, 26, 9, 9, 38, 14, 9]); wrap_all(ws, ws.max_row - len(BRANDS) + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('采集基准日', f'{BASE_DATE}（竞品快照采集日，台账字段反映该日市场在售状态）'),
 ('全集口径', '头部品牌=印尼婴童洗护市场全渠道月销Top8品牌B-01~B-08；对标品类=婴儿洗发沐浴露二合一主力SKU'),
 ('销量梯队', 'T1=全渠道月销≥150万件（B-01/02）；T2=60~150万件（B-03/04/05/06）；T3<60万件（B-07/08）'),
 ('台账统计', f'8品牌全渠道月销合计{SALES_TOTAL}万件；梯队构成T1×2+T2×4+T3×2=8闭合'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_印尼婴童洗护头部品牌台账.xlsx')); print('att01 done')

# ============ 附件02 ============
RULES = [
 ('CB-01', '评估口径', f'本评估为印尼婴童洗护市场竞争对标：竞品快照采集基准日{BASE_DATE}，全集=附件01头部品牌8个（B-01~B-08），三维=成分/价格/渠道；对标品类=婴儿洗发沐浴露二合一主力SKU；价格归一=零售价÷规格×100得IDR/100ml(g)', '跨规格统一按100ml归一后可比'),
 ('CB-02', '成分评分IS', 'IS=∑八项特征加权分：BPOM注册有效+2/HALAL清真认证+3/低敏测试宣称+1/无paraben+1/无SLS/SLES+1/无酒精+0.5/无矿物油+0.5/天然来源成分≥80%+1，满分10；认证申请中不计分；成分档：IS≥8高标/6≤IS<8进阶/IS<6基础', 'BPOM+HALAL为印尼上市硬门槛，申请中状态不赋分'),
 ('CB-03', '价格带判定', '归一单价IDR/100ml：≤8,000=经济带；8,000<单价≤15,000=中端带；>15,000=高端带', '边界值归下带（8,000归经济、15,000归中端）'),
 ('CB-04', '渠道覆盖评分CS', '八类渠道：Indomaret系/Alfamart系迷你超市、大型商超、传统渠道、Shopee官方店、Tokopedia官方店、TikTok Shop、母婴专营连锁；覆盖=近90天有官方店或稳定铺市在售；CS=覆盖数/8×10', '渠道渗透率=各渠道被覆盖品牌数/8'),
 ('CB-05', '质价比VE', f'VE=IS×{VE_ANCHOR}/归一单价（IDR/100ml），锚=经济带大众质价基准{VE_ANCHOR} IDR/100ml；VE越高=同等成分得分下单位价格越低', 'VE为无量纲指数，maxVE用于CCI归一'),
 ('CB-06', '综合竞争指数CCI', 'CCI=0.3×IS+0.4×CS+0.3×(VE/maxVE)×10；仅对8个在售品牌评定；新进入者渠道覆盖=0不评CCI，改用VE与格位对标', '权重反映进入方视角：渠道覆盖是最难复制维'),
 ('CB-07', '九宫格定位与空隙', '定位九宫格=价格带（经济/中端/高端）×成分档（基础/进阶/高标）9格计数；空隙=格内品牌数≤1或高标成分未被某价格带覆盖的格子', '计数须闭合=8'),
 ('CB-08', '报告字段与复核', '对标矩阵必含字段=品牌/成分分/成分档/归一单价/价格带/覆盖渠道数/渠道分/质价比/CCI/排名；复核链=市场分析师生成→品类经理初审→东南亚市场负责人终审→归档为进入立项输入', '准入门槛单列：BPOM注册+HALAL认证齐全前不得上市'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '对标评估规则'
write_title(ws, f'{BRAND} · 附件02 对标评估规则（CB-01~08，{RPT}）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 18, 100, 36]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws = wb.create_sheet('棉朵拟进入产品组合')
write_title(ws, f'{BRAND} 拟进入印尼市场产品组合（SKU-IN-01~03）与准入门槛', 7)
ws.append([])
hdr = ['SKU编号', '品名', '规格', '拟零售价IDR', '归一单价IDR/100ml(g)', '上架波次', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for s in IN_SKUS:
    note = '双证齐全后IS=10.0（申请中IS=5.0）；拟落位中端×高标格' if s[0] == 'SKU-IN-01' else '随主力SKU同波次组合铺货'
    ws.append([s[0], s[1], s[2], s[3], s[4], s[5], note])
autowidth(ws, [11, 40, 8, 13, 20, 16, 46]); wrap_all(ws, ws.max_row - len(IN_SKUS) + 1)
ws2 = wb.create_sheet('准入门槛')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('双证硬门槛', '印尼婴童洗护上市前置条件=BPOM化妆品注册（BPOM NA编号）+HALAL清真认证（BPJPH）；两证缺一不得上市销售'),
 ('棉朵当前状态', f'两证申请中：按CB-02认证申请中不计分→当前IS={IN_IS_PENDING}（低敏/无paraben/无SLS/无酒精/无矿油/天然≥80%六项特征）；双证齐全后IS={IN_IS_CERT}'),
 ('门槛对照', '附件03中B-08 HALAL认证申请中不计分→IS=3.0，为认证缺位拖累成分档的现存案例'),
 ('切入时点', '进入市场时点以双证齐备为前提；进入前完成成分分复核与定价复核'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_对标评估规则与棉朵产品组合.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '成分与宣称对标明细'
write_title(ws, f'{BRAND} · 附件03 成分与宣称对标明细（主力SKU，CB-02八项特征）', 12)
ws.append([])
hdr = ['品牌编号', '品牌', '主力SKU'] + [f[0] for f in FEATS] + ['成分分IS', '成分档']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in [b[0] for b in BRANDS]:
    ws.append([c, B_OF[c][1], B_OF[c][6]] + ING[c] + [IS[c], ITIER[c]])
ws.append(['棉朵SKU-IN-01', '棉朵BloomBaby', '婴儿洗发沐浴露二合一300ml（拟进入）',
           'P', 'P', 1, 1, 1, 1, 1, 1, IN_IS_PENDING, '申请中（双证齐全后10.0高标）'])
autowidth(ws, [11, 16, 34] + [13] * 8 + [10, 26]); wrap_all(ws, ws.max_row - len(BRANDS) - 1 + 1)
ws2 = wb.create_sheet('评分口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('特征取值', '1=具备该特征（以包装宣称+注册信息为准）；0=不具备；P=认证申请中（CB-02不计分）'),
 ('加权口径', 'BPOM注册+2/HALAL+3/低敏+1/无paraben+1/无SLS+1/无酒精+0.5/无矿油+0.5/天然占比≥80%+1，满分10'),
 ('复算结果', 'IS：B-01 6.5、B-02 6.0、B-03 8.0、B-04 9.0、B-05 5.0、B-06 7.0、B-07 10.0、B-08 3.0；分档=高标3（B-03/04/07）+进阶3（B-01/02/06）+基础2（B-05/08）'),
 ('申请中项', 'B-08 HALAL认证申请中→该项0分；棉朵SKU-IN-01 BPOM+HALAL均申请中→当前IS=5.0，双证齐全后IS=10.0'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_成分与宣称对标明细.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '价格带与规格对标'
write_title(ws, f'{BRAND} · 附件04 价格带与规格对标（主力SKU零售价→归一IDR/100ml，CB-03）', 7)
ws.append([])
hdr = ['品牌编号', '品牌', '主力SKU', '规格(ml)', '零售价IDR', '归一单价IDR/100ml', '价格带']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in [b[0] for b in BRANDS]:
    m, p = PRICE[c]
    ws.append([c, B_OF[c][1], B_OF[c][6], m, p, round(UNIT[c]), BAND[c]])
ws.append(['棉朵SKU-IN-01', '棉朵BloomBaby', '婴儿洗发沐浴露二合一300ml（拟进入）', 300, 44400, round(IN_UNIT), '中端带（拟）'])
autowidth(ws, [11, 16, 38, 9, 11, 17, 12]); wrap_all(ws, ws.max_row - len(BRANDS) - 1 + 1)
ws2 = wb.create_sheet('分带口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('归一公式', '归一单价IDR/100ml=零售价÷规格ml×100；跨规格可比前提'),
 ('分带边界', '经济带≤8,000；中端带8,000<x≤15,000；高端带>15,000；边界值归下带（B-02 8,000归经济；棉朵14,800归中端）'),
 ('复算结果', '归一单价：B-01 6,500/B-02 8,000/B-03 12,250/B-04 16,000/B-05 4,900/B-06 5,500/B-07 59,333/B-08 5,500；分带=经济5+中端1+高端2=8闭合'),
 ('零售口径', '零售价为基准日主流电商官方店与迷你超市货架价中位数（含税）'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_价格带与规格对标.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道覆盖矩阵'
write_title(ws, f'{BRAND} · 附件05 渠道覆盖矩阵（8类渠道×8品牌，CB-04）', 11)
ws.append([])
hdr = ['品牌编号', '品牌'] + CHS + ['覆盖数', '渠道分CS']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in [b[0] for b in BRANDS]:
    ws.append([c, B_OF[c][1]] + COVER[c] + [CN[c], round(CS[c], 2)])
ws.append(['渗透率', '被覆盖品牌数/8'] + [f'{CH_PEN[ch]}/8' for ch in CHS] + ['', ''])
autowidth(ws, [9, 16] + [17, 17, 10, 10, 12, 14, 11, 14] + [8, 10]); wrap_all(ws, 3)
ws = wb.create_sheet('电商表现')
write_title(ws, 'Shopee+Tokopedia官方店月销与评分（基准日快照）', 5)
ws.append([])
hdr = ['品牌编号', '品牌', '电商月销（万件）', '官方店评分', '全渠道月销占比']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in [b[0] for b in BRANDS]:
    s, r = ECOM[c]
    ws.append([c, B_OF[c][1], s, r, f'{s}/{B_OF[c][7]}={s / B_OF[c][7] * 100:.0f}%'])
ws.append(['合计', f'{E_SALES}万件', '', '', f'{E_SALES}/{SALES_TOTAL}={E_RATIO:.1f}%'])
autowidth(ws, [9, 16, 14, 11, 16]); wrap_all(ws, 3)
ws2 = wb.create_sheet('覆盖口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('覆盖定义', '覆盖=近90天该渠道有品牌官方店或稳定铺市在售记录；1=覆盖，0=未覆盖'),
 ('CS公式', '渠道分CS=覆盖数/8×10；覆盖数按8类渠道逐列计1加总'),
 ('复算结果', '覆盖数=B-01 8/B-02 7/B-03 7/B-04 4/B-05 5/B-06 5/B-07 3/B-08 3；CS=10.0/8.75/8.75/5.0/6.25/6.25/3.75/3.75'),
 ('渗透结构', f'Shopee 7/8、Tokopedia 8/8（基础渠道）；TikTok Shop仅3/8（B-01/03/07，空隙渠道）；母婴专营4/8；电商月销合计{E_SALES}万件/全渠道{SALES_TOTAL}万件={E_RATIO:.1f}%'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_渠道覆盖与电商表现.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估概况'
write_title(ws, f'{BRAND} · {RPT}报告（采集基准日{BASE_DATE} · 依据附件02 CB-01~08）', 2)
ws.append([])
for a, b in [
 ('评估口径', f'全集=附件01头部品牌8个（B-01~B-08），对标品类=婴儿洗发沐浴露二合一主力SKU，三维=成分/价格/渠道；价格归一IDR/100ml'),
 ('销量梯队', f'T1≥150万件2家（B-01 210万/B-02 165万）；T2 60~150万4家（B-03 95/B-04 60/B-05 110/B-06 85）；T3<60万2家（B-07 12/B-08 45）；合计{SALES_TOTAL}万件'),
 ('电商结构', f'Shopee+Tokopedia月销合计{E_SALES}万件，占全渠道{E_RATIO:.1f}%；TikTok Shop覆盖率仅3/8为空隙渠道'),
 ('成分分档', '高标IS≥8三家（B-03 8.0/B-04 9.0/B-07 10.0）；进阶3家（B-01 6.5/B-02 6.0/B-06 7.0）；基础2家（B-05 5.0/B-08 3.0，B-08 HALAL认证中不计分）'),
 ('价格带', '经济带5家（≤8,000）+中端带1家（B-03 12,250）+高端带2家（B-04 16,000/B-07 59,333）'),
 ('CCI排名', 'B-01 8.31>B-06 7.60>B-03 7.44>B-02 7.07>B-05 6.41>B-04 6.03>B-07 4.90>B-08 3.69（棉朵新进入者不评CCI）'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [14, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('三维对标矩阵')
hdr = ['排名', '品牌编号', '品牌', '成分分IS', '成分档', '归一单价IDR/100ml', '价格带', '覆盖渠道数', '渠道分CS', '质价比VE', 'CCI', '定位格']
ws.append(hdr); style_header(ws, 1, len(hdr))
for i, c in enumerate(RANK, 1):
    ws.append([i, c, B_OF[c][1], IS[c], ITIER[c], round(UNIT[c]), BAND[c],
               CN[c], round(CS[c], 2), round(VE[c], 2), round(CCI[c], 2),
               f'{BAND[c]}×{ITIER[c]}'])
autowidth(ws, [6, 9, 16, 9, 8, 17, 9, 11, 9, 9, 7, 14]); wrap_all(ws, 2)

ws = wb.create_sheet('定位九宫格与空隙')
hdr = ['价格带\\成分档', '基础 IS<6', '进阶 6≤IS<8', '高标 IS≥8', '行合计']
ws.append(hdr); style_header(ws, 1, len(hdr))
for b in BANDS:
    row = [b]
    for t in ITIERS:
        cell = GRID[b][t]
        row.append(f'{len(cell)}家（{"/".join(cell)}）' if cell else '0家（空隙）')
    row.append(sum(len(GRID[b][t]) for t in ITIERS))
    ws.append(row)
ws.append(['列合计'] + [sum(len(GRID[b][t]) for b in BANDS) for t in ITIERS] + [8])
ws.append([])
ws.append(['空隙判定', '①中端×高标仅B-03一家（IS=8.0为高标下沿）；②经济×高标0家——高标成分未被经济带覆盖；③高端×高标2家但VE均<3（B-07 0.84/B-04 2.81）高价弱渠道'])
autowidth(ws, [16, 22, 26, 26, 8]); wrap_all(ws, 2)

ws = wb.create_sheet('棉朵切入建议')
hdr = ['评估项', '结论与依据']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('切入定位', f'SKU-IN-01二合一300ml拟零售44,400 IDR→归一{round(IN_UNIT)}/100ml入中端带上沿；双证齐全后IS={IN_IS_CERT}入高标档→落位「中端×高标」格（格内仅B-03，进入后第2家）'),
 ('质价比对比', f'双证后VE={IN_VE:.2f}，优于B-03 {VE["B-03"]:.2f}与B-04 {VE["B-04"]:.2f}（高端带两家VE均<3）；定位=高标成分+中端上沿定价'),
 ('准入门槛', f'BPOM注册+HALAL认证为上市硬门槛；棉朵两证申请中，CB-02认证中不计分→当前IS={IN_IS_PENDING}，双证齐全后IS={IN_IS_CERT}跃迁；无证不得上市，进入时点以双证齐备为前提'),
 ('门槛对照', '附件03中B-08 HALAL认证申请中→IS=3.0落基础档，为认证缺位拖累的现存案例'),
 ('渠道进入顺序', f'第一波=Shopee官方店+TikTok Shop（TikTok覆盖率仅3/8={CH_PEN["TikTok Shop"] / 8 * 100:.1f}%为空隙渠道、Shopee 7/8为流量主渠道）；Tokopedia跟进（8/8基础渠道）；第二波=母婴专营4/8+迷你超市线下渗透；电商月销占比{E_RATIO:.1f}%支撑电商先行'),
 ('组合铺货', 'SKU-IN-02婴儿润肤乳200ml（29,600 IDR）+SKU-IN-03婴儿护臀膏100g（14,800 IDR）随主力SKU同波次上架'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 2)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项', '内容']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('规则引用', 'CB-01口径（基准日/全集8品牌/三维/IDR归一）；CB-02成分分IS与分档；CB-03价格带；CB-04渠道分CS；CB-05质价比VE；CB-06综合指数CCI；CB-07九宫格空隙；CB-08字段与复核'),
 ('闭合校验', '成分分档3+3+2=8；价格带5+1+2=8；九宫格2+3+0+0+0+1+0+0+2=8；销量梯队T1×2+T2×4+T3×2=8'),
 ('关键复算', f'IS逐项加权（附件03）；归一单价=零售价÷规格×100（附件04）；CS=覆盖数/8×10（附件05）；VE=IS×{VE_ANCHOR}/单价；CCI=0.3IS+0.4CS+0.3×VE/maxVE×10（maxVE=B-06 6.36）'),
 ('复核链', '市场分析师生成报告→品类经理初审→东南亚市场负责人终审→归档为印尼市场进入立项输入'),
 ('口径边界', '本报告为进入前静态快照对标（采集日2026-02-10），未含份额趋势与促销弹性；竞品宣称以包装与注册信息为准，棉朵拟定价与成分为内部立项口径'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '印尼婴童洗护市场竞争对标评估报告.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('base_date', str(BASE_DATE)), ('brand_n', len(BRANDS)),
 ('tiers', OrderedDict([(t, TIER[t]) for t in ('T1', 'T2', 'T3')])),
 ('sales_total_10k', SALES_TOTAL), ('ecom_sales_10k', E_SALES), ('ecom_ratio_pct', round(E_RATIO, 1)),
 ('IS', OrderedDict((c, IS[c]) for c in [b[0] for b in BRANDS])),
 ('ing_tier', OrderedDict([('高标', [c for c in ITIER if ITIER[c] == '高标']),
                           ('进阶', [c for c in ITIER if ITIER[c] == '进阶']),
                           ('基础', [c for c in ITIER if ITIER[c] == '基础'])])),
 ('unit_idr_per100ml', OrderedDict((c, round(UNIT[c])) for c in UNIT)),
 ('price_band', OrderedDict([(b, [c for c in BAND if BAND[c] == b]) for b in BANDS])),
 ('cover_n', OrderedDict((c, CN[c]) for c in CN)),
 ('CS', OrderedDict((c, round(CS[c], 2)) for c in CS)),
 ('channel_penetration', OrderedDict((ch, f'{CH_PEN[ch]}/8') for ch in CHS)),
 ('VE', OrderedDict((c, round(VE[c], 2)) for c in VE)), ('maxVE', round(MAXVE, 2)),
 ('CCI', OrderedDict((c, round(CCI[c], 2)) for c in RANK)),
 ('grid', OrderedDict((b, OrderedDict((t, GRID[b][t]) for t in ITIERS)) for b in BANDS)),
 ('gaps', ['中端×高标仅B-03一家', '经济×高标0家', '高端×高标2家但VE均<3']),
 ('bloom_in', OrderedDict([
    ('sku_in_01_unit', IN_UNIT), ('band', '中端带'),
    ('IS_pending', IN_IS_PENDING), ('IS_certified', IN_IS_CERT), ('VE_certified', round(IN_VE, 2)),
    ('cell', '中端×高标（进入后第2家，对照B-03）'),
    ('barrier', 'BPOM注册+HALAL认证双证硬门槛，无证不得上市')])),
 ('closure', '分档3+3+2=8；分带5+1+2=8；九宫格合计=8；梯队2+4+2=8'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
