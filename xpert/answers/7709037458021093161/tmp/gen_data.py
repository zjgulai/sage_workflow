#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037458021093161 分析区域供给缺口（P1 meta_hit=true）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby同城即时零售「棉朵闪购」上海站，12个配送网格×6大母婴品类的供给密度热力分析，
#       基准日2026-01-15（春节前年货节供给排查），网格×品类密度热力+缺口归因分级。
# 规则体系DG-01~10：DHI日均需求→品类供给等分口径→品类供需比→热力分级(红/橙/黄/绿)→
#       优先级分→归因(无覆盖/品类错配/单店独撑/密度不足)→管线缓解情景→招募画像。
# 与同s3参考包(7705056613133504299，5城20网格×双11总量供需比)差异化：
#       本题=单城12网格×6品类二维密度热力、品类错配归因、孕产出行品类结构性缺口主线。
# 自包含：全部数据内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys, math, datetime as dt
from collections import OrderedDict
import openpyxl
from openpyxl.styles import PatternFill

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BRAND = '棉朵BloomBaby'
BIZ = '棉朵闪购'
CITY = '上海'
ASOF = '2026-01-15'          # 分析基准日
WIN = '2025-12-16~2026-01-14'  # 需求口径=近30天日均
PIPE_DONE = '2026-01-26'     # 管线全部上线日（缓解情景时点）

# ============ 品类 ============
CATS = ['纸尿裤/拉拉裤', '奶粉/辅食', '喂养用品', '洗护护肤', '玩具/早教', '孕产/出行']
CK = ['DIAP', 'MILK', 'FEED', 'WASH', 'TOY', 'MOM']          # 内部键
CNAME = dict(zip(CK, CATS))

# ============ 12个配送网格（坐标=相对人民广场km偏移） ============
# code: (名称, 片区, x, y)
ZONES = OrderedDict([
 ('PD-01', ('陆家嘴·花木', '浦东', 9, 1)),
 ('PD-02', ('金桥·张江', '浦东', 14, 0)),
 ('PD-03', ('三林·前滩', '浦东', 7, -5)),
 ('PD-04', ('周浦·康桥', '浦东', 13, -9)),
 ('XC-01', ('徐家汇·漕河泾', '浦西核心', -4, -3)),
 ('XC-02', ('中山公园·长风', '浦西核心', -7, 0)),
 ('XC-03', ('五角场·新江湾', '浦西核心', 2, 7)),
 ('XC-04', ('大宁·彭浦', '浦西核心', -3, 4)),
 ('OW-01', ('虹桥·古北', '外围新城', -10, 1)),
 ('OW-02', ('七宝·莘庄', '外围新城', -13, -5)),
 ('OW-03', ('松江新城', '外围新城', -25, -12)),
 ('OW-04', ('嘉定新城', '外围新城', -15, 11)),
])
ZORDER = list(ZONES.keys())
SECTORS = ['浦东', '浦西核心', '外围新城']

def dist(a, b):
    xa, ya = ZONES[a][2], ZONES[a][3]
    xb, yb = ZONES[b][2], ZONES[b][3]
    return math.hypot(xa - xb, ya - yb)

# ============ 附件01 需求：网格×品类日均需求DHI（近30天日均，单/日） ============
DHI = {
 'PD-01': dict(DIAP=248, MILK=248, FEED=162, WASH=236, TOY=174, MOM=172),
 'PD-02': dict(DIAP=268, MILK=246, FEED=156, WASH=180, TOY=134, MOM=136),
 'PD-03': dict(DIAP=250, MILK=192, FEED=134, WASH=154, TOY=124, MOM=106),
 'PD-04': dict(DIAP=252, MILK=202, FEED=100, WASH=118, TOY=76,  MOM=92),
 'XC-01': dict(DIAP=288, MILK=316, FEED=202, WASH=260, TOY=202, MOM=172),
 'XC-02': dict(DIAP=278, MILK=256, FEED=162, WASH=186, TOY=140, MOM=138),
 'XC-03': dict(DIAP=238, MILK=216, FEED=162, WASH=184, TOY=152, MOM=128),
 'XC-04': dict(DIAP=258, MILK=202, FEED=110, WASH=138, TOY=102, MOM=110),
 'OW-01': dict(DIAP=180, MILK=200, FEED=130, WASH=190, TOY=160, MOM=140),
 'OW-02': dict(DIAP=264, MILK=226, FEED=122, WASH=142, TOY=94,  MOM=92),
 'OW-03': dict(DIAP=240, MILK=176, FEED=96,  WASH=112, TOY=64,  MOM=112),
 'OW-04': dict(DIAP=216, MILK=166, FEED=94,  WASH=100, TOY=64,  MOM=80),
}
ZDEM = {z: sum(DHI[z].values()) for z in ZORDER}
CDEM = {c: sum(DHI[z][c] for z in ZORDER) for c in CK}
TOT_DEM = sum(ZDEM.values())
assert TOT_DEM == 12220 and len(ZORDER) * len(CK) == 72
SDEM = {s: sum(ZDEM[z] for z in ZORDER if ZONES[z][1] == s) for s in SECTORS}
assert SDEM == {'浦东': 4160, '浦西核心': 4600, '外围新城': 3460}

# ============ 附件03 商家：30家在营 + 6家管线 ============
# (code, 名称, home网格, 半径km, 上线日期, 层级, 履约评分, {品类: 日履约能力})
M = OrderedDict([
 # ---- 浦东 9家 ----
 ('SH-PD01', ('贝可亲陆家嘴旗舰店', 'PD-01', 6, '2025-08-20', 'A', 4.8, dict(DIAP=260, MILK=240, FEED=90, WASH=150, MOM=60))),
 ('SH-PD02', ('爱婴室金桥店', 'PD-02', 7, '2025-09-02', 'A', 4.7, dict(DIAP=280, MILK=220, FEED=100, WASH=140, TOY=80))),
 ('SH-PD03', ('宝贝屋张江店', 'PD-02', 9, '2025-10-11', 'B', 4.6, dict(DIAP=240, MILK=200, WASH=120, TOY=90))),
 ('SH-PD04', ('婴知岛前滩店', 'PD-03', 7, '2025-11-18', 'B', 4.5, dict(DIAP=180, MILK=160, FEED=70, WASH=110, MOM=50))),
 ('SH-PD05', ('优贝特周浦仓', 'PD-04', 8, '2025-09-25', 'B', 4.4, dict(DIAP=200, MILK=150, FEED=60, WASH=80))),
 ('SH-PD07', ('米菲金桥母婴店', 'PD-02', 6, '2025-12-03', 'C', 4.3, dict(WASH=120, TOY=100, MOM=60))),
 ('SH-PD08', ('幼乐坊三林店', 'PD-03', 6, '2025-10-30', 'B', 4.5, dict(DIAP=150, MILK=120, FEED=60, TOY=55, MOM=55))),
 ('SH-PD09', ('小象康桥店', 'PD-04', 5, '2026-01-08', 'C', 4.2, dict(DIAP=140, MILK=100, FEED=40, WASH=60, MOM=30))),
 ('SH-PD10', ('宝宝树花木店', 'PD-01', 6, '2025-11-05', 'B', 4.6, dict(FEED=90, WASH=110, TOY=80, MOM=140))),
 # ---- 浦西核心 13家 ----
 ('SH-XC01', ('孩子王徐家汇旗舰店', 'XC-01', 5, '2025-08-12', 'A', 4.9, dict(DIAP=300, MILK=280, FEED=120, WASH=180, TOY=120, MOM=80))),
 ('SH-XC02', ('爱婴室漕河泾店', 'XC-01', 6, '2025-09-15', 'A', 4.7, dict(DIAP=260, MILK=240, FEED=100, WASH=160, TOY=100))),
 ('SH-XC03', ('贝婴美中山公园店', 'XC-02', 6, '2025-08-28', 'A', 4.6, dict(DIAP=240, MILK=220, FEED=100, WASH=140, TOY=90, MOM=60))),
 ('SH-XC04', ('母婴e家长风店', 'XC-02', 5, '2025-10-20', 'B', 4.5, dict(DIAP=200, MILK=180, WASH=100, TOY=70))),
 ('SH-XC05', ('红孩子五角场店', 'XC-03', 6, '2025-09-08', 'A', 4.7, dict(DIAP=240, MILK=200, FEED=110, WASH=150, TOY=110, MOM=70))),
 ('SH-XC06', ('亲亲宝贝新江湾店', 'XC-03', 6, '2025-11-12', 'B', 4.6, dict(DIAP=200, MILK=170, FEED=80, WASH=110, TOY=60))),
 ('SH-XC07', ('婴之乐大宁店', 'XC-04', 6, '2025-10-15', 'B', 4.5, dict(DIAP=220, MILK=180, FEED=90, WASH=120, TOY=60, MOM=55))),
 ('SH-XC08', ('贝贝熊彭浦店', 'XC-04', 5, '2025-12-19', 'C', 4.3, dict(DIAP=180, MILK=140, FEED=60, WASH=90))),
 ('SH-XC09', ('婴唯爱徐汇店', 'XC-01', 4, '2025-11-25', 'B', 4.4, dict(WASH=140, TOY=90, MOM=60))),
 ('SH-XC10', ('倍儿行万体馆店', 'XC-01', 5, '2025-12-08', 'C', 4.3, dict(FEED=110, TOY=100, MOM=70))),
 ('SH-XC11', ('宝大祥五角场店', 'XC-03', 5, '2025-09-30', 'B', 4.6, dict(DIAP=170, FEED=90, WASH=100, TOY=80))),
 ('SH-XC12', ('爱贝多大宁店', 'XC-04', 4, '2026-01-05', 'C', 4.2, dict(DIAP=150, MILK=120, FEED=70, WASH=80, TOY=50, MOM=60))),
 ('SH-XC13', ('萌趣新江湾店', 'XC-03', 5, '2025-12-22', 'C', 4.3, dict(TOY=90, MOM=50, WASH=70))),
 # ---- 外围新城 8家 ----
 ('SH-OW01', ('贝亲古北店', 'OW-01', 4, '2025-09-18', 'B', 4.6, dict(DIAP=160, MILK=180, FEED=80, WASH=140, TOY=90, MOM=140))),
 ('SH-OW02', ('优家宝贝虹桥仓', 'OW-01', 6, '2025-10-08', 'B', 4.5, dict(DIAP=180, MILK=160, WASH=110, TOY=70))),
 ('SH-OW03', ('爱婴岛七宝店', 'OW-02', 8, '2025-08-30', 'B', 4.5, dict(DIAP=200, MILK=170, FEED=80, WASH=100, MOM=60))),
 ('SH-OW04', ('婴贝儿莘庄店', 'OW-02', 6, '2025-11-20', 'C', 4.4, dict(DIAP=160, MILK=140, FEED=60, WASH=80))),
 ('SH-OW05', ('松江贝贝仓', 'OW-03', 7, '2025-12-15', 'C', 4.2, dict(DIAP=130, MILK=90, FEED=40, WASH=50))),
 ('SH-OW06', ('七宝萌宝店', 'OW-02', 4, '2025-12-28', 'C', 4.2, dict(DIAP=120, MILK=90, WASH=60, TOY=40))),
 ('SH-OW07', ('莘庄婴幼坊', 'OW-02', 5, '2026-01-02', 'C', 4.3, dict(FEED=70, WASH=70, TOY=50, MOM=70))),
 ('SH-OW08', ('九亭贝贝店', 'OW-02', 7, '2025-11-08', 'C', 4.4, dict(DIAP=130, MILK=100))),
])
assert len(M) == 30 and all(mm[3] <= ASOF for mm in M.values())
# ---- 管线6家（基准日后上线，不计入基准供给） ----
P = OrderedDict([
 ('PL-01', ('萌宝仓唐镇店', 'PD-02', 9, '2026-01-19', 'B', 4.5, dict(DIAP=220, MILK=180, WASH=100))),
 ('PL-02', ('松江云间仓', 'OW-03', 6, '2026-01-20', 'B', 4.4, dict(DIAP=180, MILK=140, FEED=70, WASH=80, MOM=60))),
 ('PL-03', ('嘉定荟品仓', 'OW-04', 6, '2026-01-20', 'B', 4.4, dict(DIAP=160, MILK=120, FEED=60, WASH=70, TOY=50))),
 ('PL-04', ('闵行七宝旗舰店', 'OW-02', 7, '2026-01-22', 'A', 4.7, dict(DIAP=200, MILK=160, FEED=80, WASH=100, TOY=60))),
 ('PL-05', ('古北臻品店', 'OW-01', 5, '2026-01-22', 'B', 4.6, dict(WASH=140, TOY=90, MOM=70))),
 ('PL-06', ('周浦优品仓', 'PD-04', 7, '2026-01-25', 'B', 4.5, dict(DIAP=180, MILK=140, FEED=70, WASH=80, MOM=50))),
])
assert len(P) == 6 and all(mm[3] > ASOF for mm in P.values())

def covered_zones(m):
    home, r = m[1], m[2]
    return [z for z in ZORDER if dist(home, z) <= r + 1e-9]

COV = {c: covered_zones(mm) for c, mm in M.items()}
COV_P = {c: covered_zones(mm) for c, mm in P.items()}

# ============ 引擎：cell供给=Σ 商家品类日能力/可履约网格数（DG-02等分） ============
def cell_supply(pool_cov, pool):
    sup = {z: {c: 0.0 for c in CK} for z in ZORDER}
    elig = {z: {c: [] for c in CK} for z in ZORDER}
    for mc, zs in pool_cov.items():
        mm = pool[mc]
        for z in zs:
            for c, cap in mm[6].items():
                sup[z][c] += cap / len(zs)
                if mc not in elig[z][c]:
                    elig[z][c].append(mc)
    return sup, elig

SUP, ELIG = cell_supply(COV, M)
SUP2, ELIG2 = cell_supply({**COV, **COV_P}, {**M, **P})

def tier_of(r):
    if r >= 1.2: return '绿·充足'
    if r >= 0.9: return '黄·紧张'
    if r >= 0.7: return '橙·缺口'
    return '红·严重缺口'

def cell_ratio(z, c, sup):
    d = DHI[z][c]
    return (sup[z][c] / d) if sup[z][c] > 0 else 0.0

def cause_of(z, c):
    grid_m = [mc for mc, zs in COV.items() if z in zs]
    n_elig = len(ELIG[z][c])
    if not grid_m:
        return '无覆盖'
    if n_elig == 0:
        return '品类错配'
    if n_elig == 1:
        return '单店独撑'
    return '密度不足'

CELL = {}
for z in ZORDER:
    for c in CK:
        r = cell_ratio(z, c, SUP)
        r2 = cell_ratio(z, c, SUP2)
        CELL[(z, c)] = dict(
            demand=DHI[z][c], supply=SUP[z][c], ratio=r, tier=tier_of(r),
            pri=DHI[z][c] * max(0.0, 1.2 - r) if r < 1.2 else 0.0,
            cause=cause_of(z, c), n_elig=len(ELIG[z][c]), n_grid=len([1 for zs in COV.values() if z in zs]),
            ratio2=r2, tier2=tier_of(r2), supply2=SUP2[z][c])

TIERN = {t: sum(1 for v in CELL.values() if v['tier'] == t) for t in ['红·严重缺口', '橙·缺口', '黄·紧张', '绿·充足']}
assert sum(TIERN.values()) == 72
GAP_CELLS = [(z, c) for (z, c), v in CELL.items() if v['ratio'] < 0.9]
CAUSEN = {t: sum(1 for (z, c) in GAP_CELLS if CELL[(z, c)]['cause'] == t)
          for t in ['无覆盖', '品类错配', '单店独撑', '密度不足']}
assert sum(CAUSEN.values()) == len(GAP_CELLS)
RELIEVED = [(z, c) for (z, c) in GAP_CELLS if CELL[(z, c)]['ratio2'] >= 0.9]
REMAIN = [(z, c) for (z, c) in GAP_CELLS if CELL[(z, c)]['ratio2'] < 0.9]

ZSUP = {z: sum(SUP[z].values()) for z in ZORDER}
CSUP = {c: sum(SUP[z][c] for z in ZORDER) for c in CK}
TOT_SUP = sum(ZSUP.values())
SSUP = {s: sum(ZSUP[z] for z in ZORDER if ZONES[z][1] == s) for s in SECTORS}
TOT_CAP = sum(sum(mm[6].values()) for mm in M.values())
assert abs(TOT_SUP - TOT_CAP) < 0.01   # 等分口径下供给总量=在营能力总和

# ============ 附件01 网格×品类需求热度明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '网格×品类需求热度'
write_title(ws, f'{BRAND}「{BIZ}」上海站 · 附件01 网格×品类需求热度明细（{WIN}近30天日均，72单元=12网格×6品类）', 7)
ws.append([])
hdr = ['网格编码', '网格名称', '片区', '品类', '品类需求占比', '日均需求DHI(单/日)', '网格合计占比']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for z in ZORDER:
    for c in CK:
        ws.append([z, ZONES[z][0], ZONES[z][1], CNAME[c],
                   f"{DHI[z][c]/ZDEM[z]*100:.1f}%", DHI[z][c],
                   f"{ZDEM[z]}/{TOT_DEM}={ZDEM[z]/TOT_DEM*100:.1f}%"])
autowidth(ws, [9, 16, 10, 14, 12, 15, 18]); wrap_all(ws, ws.max_row - 71)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('需求口径', f'DHI=需求热度指数=近30天（{WIN}）网格×品类日均订单量（单/日）；剔除停运日，含工作日/周末自然混合'),
 ('总量闭合', f'72单元日均需求合计{TOT_DEM:,}单/日；网格合计=Σ6品类；品类合计=Σ12网格'),
 ('品类口径', '6大品类=纸尿裤/拉拉裤、奶粉/辅食、喂养用品（奶瓶/餐具/水杯）、洗护护肤、玩具/早教、孕产/出行（含安全座椅/推车）'),
 ('用途', '春节前年货节（2026-02-06~02-12）供给保障与招商规划输入；网格坐标与商家半径见附件02/03'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_网格×品类需求热度明细.xlsx')); print('att01 done')

# ============ 附件02 网格坐标与商圈结构 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '网格坐标'
write_title(ws, f'{BRAND}「{BIZ}」上海站 · 附件02 网格坐标与商圈结构（12网格·3片区）', 8)
ws.append([])
ZPROF = {
 'PD-01': '白领高密度，写字楼+高端社区混合，玩具/孕产高客单', 'PD-02': '张江科技家庭，纸尿裤/奶粉刚需强',
 'PD-03': '前滩新兴住区，年轻家庭导入期', 'PD-04': '周浦康桥大型居住区，刚需高频',
 'XC-01': '徐家汇核心商圈，全品类密度最高', 'XC-02': '中山公园-长风成熟居住区',
 'XC-03': '五角场高校+新江湾中产社区', 'XC-04': '大宁-彭浦刚需密集',
 'OW-01': '虹桥古北国际社区，洗护/玩具/孕产占比高', 'OW-02': '七宝莘庄外环枢纽居住区',
 'OW-03': '松江新城，年轻家庭为主，孕产/出行占比高', 'OW-04': '嘉定新城，汽车产业家庭导入',
}
hdr = ['网格编码', '网格名称', '片区', '质心X(km)', '质心Y(km)', '网格日均需求合计', '需求份额', '客群画像']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for z in ZORDER:
    ws.append([z, ZONES[z][0], ZONES[z][1], ZONES[z][2], ZONES[z][3], ZDEM[z],
               f"{ZDEM[z]/TOT_DEM*100:.1f}%", ZPROF[z]])
autowidth(ws, [9, 16, 10, 10, 10, 15, 10, 44]); wrap_all(ws, ws.max_row - 11)
ws2 = wb.create_sheet('片区汇总')
ws2.append(['片区', '网格数', '日均需求合计', '需求份额', '片区特征']); style_header(ws2, 1, 5)
for s, note in [('浦东', '4网格沿黄浦江东岸展开，覆盖核心CBD至外围居住区'),
                ('浦西核心', '4网格为传统核心商圈，供给密度最高'),
                ('外围新城', '4网格为外环外新城/国际社区，供给体系尚在建设期')]:
    ws2.append([s, sum(1 for z in ZORDER if ZONES[z][1] == s), SDEM[s],
                f"{SDEM[s]/TOT_DEM*100:.1f}%", note])
autowidth(ws2, [10, 8, 14, 10, 60]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_网格坐标与商圈结构.xlsx')); print('att02 done')

# ============ 附件03 在营商家供给与招商管线 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在营商家供给'
write_title(ws, f'{BRAND}「{BIZ}」上海站 · 附件03 在营商家供给数据（基准日{ASOF}，共30家）', 15)
ws.append([])
hdr = ['商家编号', '商家名称', '所在网格', '片区', '签约配送半径(km)',
       '纸尿裤能力', '奶粉辅食能力', '喂养用品能力', '洗护护肤能力', '玩具早教能力', '孕产出行能力',
       '层级', '上线日期', '履约评分', '当前可履约网格']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mc, mm in M.items():
    ws.append([mc, mm[0], mm[1], ZONES[mm[1]][1], mm[2],
               mm[6].get('DIAP', ''), mm[6].get('MILK', ''), mm[6].get('FEED', ''),
               mm[6].get('WASH', ''), mm[6].get('TOY', ''), mm[6].get('MOM', ''),
               mm[4], mm[3], mm[5], '、'.join(COV[mc])])
autowidth(ws, [10, 20, 9, 9, 15] + [12] * 6 + [6, 12, 9, 26]); wrap_all(ws, ws.max_row - 29)
ws2 = wb.create_sheet('招商管线')
hdr2 = ['商家编号', '商家名称', '所在网格', '片区', '签约配送半径(km)',
        '纸尿裤能力', '奶粉辅食能力', '喂养用品能力', '洗护护肤能力', '玩具早教能力', '孕产出行能力',
        '预计上线日期', '可履约网格']
write_title(ws2, '已签约待上线商家管线（年货节窗口内上线，供缺口缓解情景参考）', 13)
ws2.append([]); ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for mc, mm in P.items():
    ws2.append([mc, mm[0], mm[1], ZONES[mm[1]][1], mm[2],
                mm[6].get('DIAP', ''), mm[6].get('MILK', ''), mm[6].get('FEED', ''),
                mm[6].get('WASH', ''), mm[6].get('TOY', ''), mm[6].get('MOM', ''),
                mm[3], '、'.join(COV_P[mc])])
autowidth(ws2, [10, 18, 9, 9, 15] + [12] * 6 + [14, 26]); wrap_all(ws2, 4)
ws3 = wb.create_sheet('供给口径')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('在营判定', f'上线日期≤{ASOF}为在营，共30家；管线6家不计入基准日供给，仅用于缓解情景（{PIPE_DONE}全部上线）'),
 ('品类能力', '品类能力=该商家对应品类日履约能力上限（单/日）；空白=该商家不在售该品类'),
 ('可履约网格', '网格质心距商家所在网格质心≤签约配送半径（同城即同站）；可履约网格数决定等分口径的分母'),
 ('等分口径', '网格×品类供给=Σ商家品类日能力÷该商家可履约网格数（DG-02）；商家能力在其全部可履约网格间均分（保守口径）'),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_在营商家供给与招商管线.xlsx')); print('att03 done')

# ============ 附件04 密度缺口评估规则 DG-01~10 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
write_title(ws, f'{BRAND}「{BIZ}」上海站 · 附件04 网格×品类供给密度缺口评估规则（DG-01~10，基准日{ASOF}）', 4)
ws.append([])
hdr = ['规则编号', '指标/规则', '计算口径', '阈值与动作']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
RULES = [
 ('DG-01', '网格×品类日均需求', '需求=附件01 DHI=近30天（2025-12-16~2026-01-14）网格×品类日均订单；合计12,220单/日', '需求口径=近30天日均，非单日峰值'),
 ('DG-02', '网格×品类可分配供给', 'Σ在营商家品类日能力÷该商家可履约网格数；可履约=同站+半径覆盖；品类须在售（空白=0）', '等分口径：商家能力在其可履约网格间均分'),
 ('DG-03', '品类供需比', '网格×品类可分配供给÷网格×品类日均需求', '核心指标，展示保留2位小数，判定用原始值'),
 ('DG-04', '热力分级', '按品类供需比分级', '≥1.2绿·充足；[0.9,1.2)黄·紧张；[0.7,0.9)橙·缺口；<0.7红·严重缺口；供给=0视为红'),
 ('DG-05', '缺口优先级分', '单元日均需求×max(0,1.2-供需比)；供需比≥1.2记0', '越大越优先招募/调运力'),
 ('DG-06', '网格/品类/片区汇总比', '汇总比=Σ单元可分配供给÷Σ单元日均需求（按网格、品类、片区三轴）', '汇总口径；均值掩盖单元级失衡须逐项看'),
 ('DG-07', '缺口归因', '无覆盖=网格内无任何商家；品类错配=网格有商家但无一家在售该品类；单店独撑=该单元合格商家=1且比<1；密度不足=合格商家≥2且比<0.9', '归因决定处置路径；合格商家=可履约该网格且在营'),
 ('DG-08', '处置映射', '红→定向招募/品类扩容谈判；橙→运力调配+备选激活；黄→监控+峰值预案；绿→常规', '招募画像见DG-10'),
 ('DG-09', '数据口径', '在营=上线≤2026-01-15（30家）；管线6家不计入基准供给；百分比标注分母；单元合计闭合=72', '管线仅用于2026-01-26缓解情景'),
 ('DG-10', '招募建议参数', '新商家或现有商家扩品类的品类日能力建议≥目标单元日均需求×1.3；半径覆盖目标网格质心±3km；类目须含缺口品类', '冗余系数1.3保证年货节缓冲'),
]
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 22, 62, 56]); wrap_all(ws, ws.max_row - 9)
wb.save(os.path.join(ATT, '附件04_网格密度缺口评估规则.xlsx')); print('att04 done')

# ============ 附件05 品类定义与运营背景 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '品类定义'
write_title(ws, f'{BRAND}「{BIZ}」上海站 · 附件05 品类定义与运营背景', 5)
ws.append([])
hdr = ['品类', '定义/SKU示例', '全城日均需求', '需求占比', '供给特征']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
CDESC = {
 'DIAP': '纸尿裤/拉拉裤全尺码；刚需高频，时效敏感',
 'MILK': '婴配奶粉/辅食/零食；刚需高频',
 'FEED': '奶瓶/奶嘴/餐具/水杯/吸奶器配件',
 'WASH': '洗发沐浴/润肤/护臀/洗衣液',
 'TOY': '安抚玩具/早教玩具/牙胶/布书',
 'MOM': '孕产用品/待产包/出行（安全座椅/推车/腰凳）',
}
for c in CK:
    ws.append([CNAME[c], CDESC[c], CDEM[c], f"{CDEM[c]/TOT_DEM*100:.1f}%",
               '全品类商普遍在售' if c in ('DIAP', 'MILK') else '专营/兼营混合'])
autowidth(ws, [14, 50, 14, 10, 22]); wrap_all(ws, ws.max_row - 5)
ws2 = wb.create_sheet('运营背景')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('业务', '棉朵闪购=棉朵BloomBaby同城即时零售业务，上海站12个配送网格'),
 ('服务承诺', '当日达：核心时段10:00-22:00，2小时送达'),
 ('分析基准日', f'{ASOF}（春节前年货节供给排查窗口）'),
 ('需求窗口', f'{WIN}近30天日均；年货节（2026-02-06~02-12）预期峰值≈日均2.6倍，红/橙单元须按峰值复核'),
 ('供给现状', f'在营商家30家（浦东9/浦西核心13/外围8）+签约管线6家（2026-01-19~01-25陆续上线）'),
 ('结构性背景', '孕产/出行与玩具/早教品类商家覆盖窄：多为兼营少量SKU；外围新城（松江/嘉定）商家密度低'),
]: ws2.append([a, b])
autowidth(ws2, [16, 100]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_品类定义与运营背景.xlsx')); print('att05 done')

# ============ 交付物 ============
RED = PatternFill('solid', fgColor='FFC7CE'); ORG = PatternFill('solid', fgColor='FFD9A0')
YEL = PatternFill('solid', fgColor='FFF2CC'); GRN = PatternFill('solid', fgColor='C6EFCE')
FILL = {'红·严重缺口': RED, '橙·缺口': ORG, '黄·紧张': YEL, '绿·充足': GRN}

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '缺口总览'
write_title(ws, f'{BRAND}「{BIZ}」上海站 · 网格×品类供给缺口热力分析报告（基准日{ASOF} · 依据DG-01~10）', 5)
ws.append([])
hdr = ['热力等级', '单元数', '占比', '网格×品类单元清单']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for t in ['红·严重缺口', '橙·缺口', '黄·紧张', '绿·充足']:
    cells = [f'{z}·{c}' for (z, c), v in CELL.items() if v['tier'] == t]
    ws.append([t, len(cells), f'{len(cells)}/72={len(cells)/72*100:.1f}%', '、'.join(cells)])
autowidth(ws, [12, 8, 12, 100]); wrap_all(ws, ws.max_row - 3)
for i, t in enumerate(['红·严重缺口', '橙·缺口', '黄·紧张', '绿·充足']):
    ws.cell(row=4 + i, column=1).fill = FILL[t]

ws = wb.create_sheet('热力矩阵')
write_title(ws, '12网格×6品类供需比热力矩阵（行=网格按片区，列=品类；单元格=供需比/等级）', 9)
ws.append([])
hdr = ['网格编码', '网格名称', '片区'] + CATS + ['网格合计供需比']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for z in ZORDER:
    row = [z, ZONES[z][0], ZONES[z][1]]
    for c in CK:
        v = CELL[(z, c)]
        row.append(f"{v['ratio']:.2f}·{v['tier'][0]}")
    row.append(f"{ZSUP[z]/ZDEM[z]:.2f}")
    ws.append(row)
    rr = ws.max_row
    for j, c in enumerate(CK):
        ws.cell(row=rr, column=4 + j).fill = FILL[CELL[(z, c)]['tier']]
autowidth(ws, [10, 16, 10] + [12] * 6 + [13]); wrap_all(ws, 3)

ws = wb.create_sheet('网格汇总')
hdr = ['网格编码', '网格名称', '片区', '日均需求合计', '可分配供给合计', '网格供需比', '红/橙单元数', '判定']
ws.append(hdr); style_header(ws, 1, len(hdr))
for z in ZORDER:
    n_bad = sum(1 for c in CK if CELL[(z, c)]['ratio'] < 0.9)
    r = ZSUP[z] / ZDEM[z]
    ws.append([z, ZONES[z][0], ZONES[z][1], ZDEM[z], round(ZSUP[z], 1), f'{r:.2f}', n_bad,
               '供给偏紧' if r < 1.0 else ('基本均衡' if r < 1.15 else '供给冗余')])
autowidth(ws, [10, 16, 10, 13, 15, 11, 12, 11]); wrap_all(ws, 2)

ws = wb.create_sheet('品类汇总')
hdr = ['品类', '全城日均需求', '全城可分配供给', '品类供需比', '红/橙单元数', '判定']
ws.append(hdr); style_header(ws, 1, len(hdr))
for c in CK:
    n_bad = sum(1 for z in ZORDER if CELL[(z, c)]['ratio'] < 0.9)
    r = CSUP[c] / CDEM[c]
    ws.append([CNAME[c], CDEM[c], round(CSUP[c], 1), f'{r:.2f}', n_bad,
               '结构性缺口' if r < 1.0 else ('基本均衡' if r < 1.3 else '供给冗余')])
autowidth(ws, [14, 14, 15, 11, 12, 12]); wrap_all(ws, 2)

ws = wb.create_sheet('缺口归因与招募建议')
hdr = ['优先级排名', '网格', '品类', '热力等级', '供需比', '日均需求', '可分配供给', '归因',
       '合格商家', '建议日能力', '处置建议', f'{PIPE_DONE}管线情景']
ws.append(hdr); style_header(ws, 1, len(hdr))
for i, (z, c) in enumerate(sorted(GAP_CELLS, key=lambda k: -CELL[k]['pri']), 1):
    v = CELL[(z, c)]
    need = round(DHI[z][c] * 1.3)
    ws.append([i, f"{z} {ZONES[z][0]}", CNAME[c], v['tier'], f"{v['ratio']:.2f}",
               DHI[z][c], round(v['supply'], 1), v['cause'],
               '、'.join(ELIG[z][c]) if ELIG[z][c] else '无', need,
               f"招募含{CNAME[c]}类目商家，日能力≥{need}单，覆盖{z}质心±3km",
               '缓解→' + f"{v['ratio2']:.2f}" if v['ratio2'] >= 0.9 else f"仍缺口→{v['ratio2']:.2f}"])
autowidth(ws, [9, 16, 12, 11, 8, 10, 12, 10, 22, 11, 46, 15]); wrap_all(ws, 2)

ws = wb.create_sheet('口径说明')
ws.append(['说明项', '内容']); style_header(ws, 1, 2)
for a, b in [
 ('报告口径', f'基准日{ASOF}；需求=近30天（{WIN}）日均DHI；供给=DG-02等分口径；供需比判定用原始值、展示2位小数'),
 ('总量', f'全城日均需求{TOT_DEM:,}单/日；可分配供给{TOT_SUP:,.0f}单/日；全城供需比{TOT_SUP/TOT_DEM:.2f}——总量冗余但结构错配'),
 ('分级', f"红·严重缺口{TIERN['红·严重缺口']}格/橙·缺口{TIERN['橙·缺口']}格/黄·紧张{TIERN['黄·紧张']}格/绿·充足{TIERN['绿·充足']}格；缺口合计{len(GAP_CELLS)}格"),
 ('归因', f"无覆盖{CAUSEN['无覆盖']}/品类错配{CAUSEN['品类错配']}/单店独撑{CAUSEN['单店独撑']}/密度不足{CAUSEN['密度不足']}（DG-07）"),
 ('管线情景', f'{PIPE_DONE}管线6家全量上线后：{len(RELIEVED)}格缓解（≥0.9），{len(REMAIN)}格仍缺口——剩余缺口集中于孕产/出行与玩具品类及嘉定新城，须定向招募'),
 ('品类主线', f"孕产/出行全城供需比{CSUP['MOM']/CDEM['MOM']:.2f}为六品类最低（8/12网格存在该品类缺口）；纸尿裤{CSUP['DIAP']/CDEM['DIAP']:.2f}最高"),
 ('复核', '报告全部数字可由附件01~05按DG-01~10独立复算；复核链=本地供给运营专员生成→履约运营经理初审→区域运营经理终审'),
]: ws.append([a, b])
autowidth(ws, [14, 118]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '上海网格品类供给缺口热力分析报告.xlsx')); print('deliverable done')

# ============ stats.json ============
gap_detail = OrderedDict()
for (z, c) in sorted(GAP_CELLS, key=lambda k: -CELL[k]['pri']):
    v = CELL[(z, c)]
    gap_detail[f'{z}·{c}'] = dict(ratio=round(v['ratio'], 4), tier=v['tier'], pri=round(v['pri'], 1),
                                  cause=v['cause'], ratio2=round(v['ratio2'], 4))
stats = OrderedDict([
 ('asof', ASOF), ('window', WIN), ('zones', len(ZORDER)), ('cats', len(CK)), ('cells', 72),
 ('demand_total', TOT_DEM), ('supply_total', round(TOT_SUP, 1)), ('city_ratio', round(TOT_SUP / TOT_DEM, 4)),
 ('tiers', TIERN), ('gap_cells', len(GAP_CELLS)),
 ('causes', CAUSEN), ('relieved', len(RELIEVED)), ('remain_after_pipe', len(REMAIN)),
 ('zone_demand', ZDEM), ('zone_supply', {z: round(ZSUP[z], 1) for z in ZORDER}),
 ('zone_ratio', {z: round(ZSUP[z] / ZDEM[z], 4) for z in ZORDER}),
 ('sector', {s: dict(demand=SDEM[s], supply=round(SSUP[s], 1), ratio=round(SSUP[s] / SDEM[s], 4)) for s in SECTORS}),
 ('cat_demand', CDEM), ('cat_supply', {c: round(CSUP[c], 1) for c in CK}),
 ('cat_ratio', {c: round(CSUP[c] / CDEM[c], 4) for c in CK}),
 ('gap_detail', gap_detail),
 ('merchants', dict(active=len(M), pipeline=len(P))),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('tiers:', TIERN)
print('causes:', CAUSEN, 'gap:', len(GAP_CELLS), 'relieved:', len(RELIEVED), 'remain:', len(REMAIN))
print('city ratio:', round(TOT_SUP / TOT_DEM, 4), 'supply', round(TOT_SUP, 1), 'demand', TOT_DEM)
print('cat_ratio:', {c: round(CSUP[c] / CDEM[c], 2) for c in CK})
print('zone_ratio:', {z: round(ZSUP[z] / ZDEM[z], 2) for z in ZORDER})
print('sector:', {s: round(SSUP[s] / SDEM[s], 2) for s in SECTORS})
print('stats.json done')
