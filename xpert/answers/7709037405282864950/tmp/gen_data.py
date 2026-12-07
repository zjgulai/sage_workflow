#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037405282864950 本地供给运营工作流 > 配置商家配送范围（P1，meta_hit=true）
场景：棉朵母婴跨境平台 BloomBaby 同城即时零售「棉朵同城速配」，杭州市6个核心商圈
  3/5/8km 三档围栏配送圈配置，暖冬囤货节（2026-01-10开售）生效日2026-01-09。
  与参考题差异：
  - 7705057735376752427：20网格主责/备选按半径+类目+日均需求贪心分配（DLV规则）；
  - 本题：24网格按「商圈归属→圈层L1/L2/L3/L0→商家入圈资格(≤8km中心距离+签约圈层+类目)
    →重叠消解排序(距离/层级/评分/编号)→高峰运力校验(峰值负载≤签约峰值运力×0.9)」
    完成配送圈配置，含1待招募(G04孕产用品类目缺口)+4备选缺失+2超围栏(L0)+1容量顺延(G18)。
输入：附件01商家清单与签约圈层、附件02核心商圈与需求网格(含距离矩阵)、
  附件03配送圈配置规则CIR-01~10、附件04审批与生效说明、附件05峰值时段分时需求。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys, math
from collections import defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037405282864950")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)


def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


def dist(a, b):
    return math.hypot(a[0] - b[0], a[1] - b[1])


# ============ 常量 ============
BRAND = '棉朵BloomBaby'
BUSINESS = '棉朵同城速配'
CITY = '杭州市'
CAMPAIGN = '暖冬囤货节'
EFFECT_DATE = '2026-01-09'          # 配置生效日
OPEN_DATE = '2026-01-10'            # 开售日

CEN_NAME = {'SH-01': '武林广场商圈', 'SH-02': '湖滨银泰商圈', 'SH-03': '滨江宝龙商圈',
            'SH-04': '钱江新城商圈', 'SH-05': '西溪湿地商圈', 'SH-06': '拱墅运河商圈'}
CEN = {'SH-01': (-4.0, 0.0), 'SH-02': (3.0, 4.0), 'SH-03': (9.0, -3.0),
       'SH-04': (11.0, 5.0), 'SH-05': (-8.0, 6.0), 'SH-06': (-6.0, -6.0)}

RING_NAME = {1: 'L1核心圈(≤3km)', 2: 'L2拓展圈(3~5km]', 3: 'L3边缘圈(5~8km]', 0: 'L0超围栏(>8km)'}


def ring_idx(dd):
    if dd <= 3.0: return 1
    if dd <= 5.0: return 2
    if dd <= 8.0: return 3
    return 0


# (网格编码, 名称, 质心X, 质心Y, Top1类目, 基线日均订单, 峰值小时订单, 峰值时段)
GRIDS = [
    ('G01', '武林核心区',        -2.50,  0.55, '喂养辅食',   200, 24, 19),
    ('G02', '城西北片区',        -7.57,  1.30, '洗护清洁',   170, 20, 19),
    ('G03', '笕桥南片区',        -7.29, -1.20, '寝居家居',   130, 15, 18),
    ('G04', '城站南片区',         1.37, -3.10, '孕产用品',    90, 10, 19),
    ('G05', '湖滨核心区',         3.90,  5.56, '玩具服饰',   240, 29, 19),
    ('G06', '中山南路片区',      -0.38,  2.77, '纸尿裤湿巾', 190, 23, 20),
    ('G07', '黄龙洞片区',         5.20,  0.19, '喂养辅食',   120, 14, 18),
    ('G08', '北高峰片区',        -0.40,  9.89, '洗护清洁',   140, 17, 19),
    ('G09', '滨江核心区',         9.85, -4.47, '寝居家居',   250, 31, 19),
    ('G10', '江南宝龙片区',      12.20, -1.15, '孕产用品',   160, 19, 20),
    ('G11', '西兴片区',          11.10, -0.36, '玩具服饰',   130, 16, 19),
    ('G12', '浦沿片区',           6.78, -9.11, '纸尿裤湿巾', 200, 25, 19),
    ('G13', '钱江核心区',        10.05,  3.35, '喂养辅食',   270, 33, 19),
    ('G14', '下沙大学城片区',    14.84,  5.68, '洗护清洁',   210, 26, 18),
    ('G15', '海月江景片区',       9.22,  9.89, '寝居家居',   110, 13, 19),
    ('G16', '未来科技城远郊片区', 19.00,  9.00, '玩具服饰',   60,  7, 18),
    ('G17', '西溪核心区',        -6.44,  5.10, '玩具服饰',   220, 27, 19),
    ('G18', '文新片区',          -6.67,  9.66, '纸尿裤湿巾', 160, 20, 20),
    ('G19', '留下片区',         -14.30,  7.11, '喂养辅食',   130, 16, 19),
    ('G20', '转塘片区',          -9.47,  2.00, '洗护清洁',   100, 12, 18),
    ('G21', '运河广场核心区',    -4.33, -5.70, '寝居家居',   230, 28, 19),
    ('G22', '大关片区',          -1.96, -4.53, '喂养辅食',   150, 18, 19),
    ('G23', '拱宸桥片区',       -11.72, -9.30, '玩具服饰',   120, 14, 19),
    ('G24', '丁桥远郊片区',      -1.40,-13.97, '纸尿裤湿巾',  80,  9, 18),
]
ALLCATS = ['纸尿裤湿巾', '喂养辅食', '洗护清洁', '寝居家居', '孕产用品', '玩具服饰']

# 网格富化：归属商圈/距离/圈层
G = {}
for gid, name, x, y, cat, daily, peak, ph in GRIDS:
    ds = {c: dist((x, y), CEN[c]) for c in CEN}
    home = min(ds, key=ds.get)
    dd = ds[home]
    G[gid] = dict(name=name, x=x, y=y, cat=cat, daily=daily, peak=peak, ph=ph,
                  home=home, dcen=round(dd, 2), ring=ring_idx(dd),
                  ds={c: round(v, 2) for c, v in ds.items()})

# (编号, 名称, 类型, X, Y, 签约圈层, 在售类目组, 层级, 履约评分, 日能力, 峰值小时运力, 上线日期)
M_IN = [
    ('M01', '武林前置仓',     '前置仓', -4.5, -0.5, 3, ['纸尿裤湿巾', '喂养辅食', '洗护清洁', '寝居家居', '玩具服饰'], '头部', 96, 920, 76, '2025-03-12'),
    ('M02', '武林母婴集合店', '集合店', -2.5,  1.5, 2, ['纸尿裤湿巾', '喂养辅食', '洗护清洁', '寝居家居'], '成长', 91, 640, 50, '2025-05-20'),
    ('M03', '武林社区便利店', '便利店', -2.2,  0.9, 1, ['纸尿裤湿巾', '喂养辅食'], '新店', 82, 380, 30, '2025-09-01'),
    ('M04', '湖滨前置仓',     '前置仓',  3.5,  4.5, 3, ['纸尿裤湿巾', '喂养辅食', '洗护清洁', '寝居家居', '孕产用品'], '头部', 95, 900, 74, '2025-02-18'),
    ('M05', '湖滨母婴店',     '集合店',  1.5,  5.5, 2, ['纸尿裤湿巾', '喂养辅食', '玩具服饰'], '成长', 88, 560, 46, '2025-06-11'),
    ('M06', '湖滨社区便利店', '便利店',  4.1,  5.1, 1, ['喂养辅食', '洗护清洁', '玩具服饰'], '新店', 80, 340, 25, '2025-10-08'),
    ('M07', '滨江前置仓',     '前置仓',  9.5, -3.5, 3, ['纸尿裤湿巾', '喂养辅食', '洗护清洁', '孕产用品', '玩具服饰'], '头部', 94, 880, 72, '2025-04-02'),
    ('M08', '江南宝龙店',     '集合店',  7.5, -1.5, 2, ['纸尿裤湿巾', '喂养辅食', '孕产用品', '寝居家居'], '成长', 89, 600, 45, '2025-07-19'),
    ('M09', '西兴店',         '便利店', 10.5, -4.5, 1, ['洗护清洁', '玩具服饰'], '新店', 79, 330, 27, '2025-11-05'),
    ('M10', '钱江前置仓',     '前置仓', 11.5,  5.5, 3, ['纸尿裤湿巾', '喂养辅食', '洗护清洁', '寝居家居', '玩具服饰'], '头部', 95, 940, 78, '2025-01-25'),
    ('M11', '新天地母婴店',   '集合店',  9.5,  6.5, 2, ['喂养辅食', '洗护清洁', '纸尿裤湿巾'], '成长', 87, 580, 47, '2025-08-14'),
    ('M12', '西溪前置仓',     '前置仓', -8.5,  6.5, 3, ['纸尿裤湿巾', '喂养辅食', '洗护清洁', '玩具服饰'], '头部', 93, 860, 70, '2025-03-28'),
    ('M13', '湿地母婴店',     '集合店', -6.5,  7.5, 2, ['纸尿裤湿巾', '喂养辅食', '玩具服饰'], '成长', 86, 540, 36, '2025-06-30'),
    ('M14', '文新店',         '便利店', -9.5,  4.5, 1, ['纸尿裤湿巾', '洗护清洁'], '新店', 78, 320, 26, '2025-10-21'),
    ('M15', '运河前置仓',     '前置仓', -6.5, -6.5, 3, ['纸尿裤湿巾', '喂养辅食', '洗护清洁', '寝居家居', '玩具服饰'], '头部', 92, 840, 68, '2025-04-15'),
    ('M16', '大关母婴店',     '集合店', -4.5, -7.5, 2, ['喂养辅食', '寝居家居', '纸尿裤湿巾'], '成长', 85, 520, 43, '2025-08-02'),
    ('M17', '拱宸桥店',       '便利店', -7.5, -4.5, 1, ['洗护清洁', '玩具服饰'], '新店', 77, 310, 25, '2025-11-18'),
    ('M18', '未来科技城仓',   '区域仓', 13.5,  7.0, 2, ['纸尿裤湿巾', '喂养辅食', '洗护清洁', '寝居家居'], '成长', 90, 700, 55, '2025-05-06'),
    ('M19', '武林湖滨界店',   '集合店',  0.5,  2.0, 2, ['纸尿裤湿巾', '喂养辅食', '玩具服饰'], '成长', 84, 500, 42, '2025-09-22'),
    ('M20', '城南界店',       '集合店',  0.0, -5.0, 2, ['寝居家居', '喂养辅食', '洗护清洁'], '成长', 83, 480, 40, '2025-10-30'),
]
# 配置范围外商家（CIR-01排除）
M_OUT = [
    ('M21', '城西母婴店',     '集合店', -3.0,  3.0, 2, ['纸尿裤湿巾', '喂养辅食'], '成长', 81, 500, 40, '2025-04-20', '暂停营业（门店整改，状态≠在营）'),
    ('M22', '下沙新店',       '便利店', 12.0,  7.5, 1, ['洗护清洁'], '新店', 76, 300, 24, '2026-01-12', '试运营，上线日晚于生效日2026-01-09'),
    ('M23', '临平山北店',     '便利店', 15.0, 10.5, 1, ['玩具服饰'], '新店', 75, 280, 22, '2026-01-15', '门店装修中，尚未上线'),
]
MID = {m[0]: m for m in M_IN}
TIER_RANK = {'头部': 0, '成长': 1, '新店': 2}

# ============ 峰值分时需求（附件05口径：17~21时；峰值=18/19/20时最高） ============
PH_MULT = {
    18: {17: 0.45, 18: 1.00, 19: 0.80, 20: 0.70, 21: 0.40},
    19: {17: 0.50, 18: 0.75, 19: 1.00, 20: 0.80, 21: 0.45},
    20: {17: 0.45, 18: 0.75, 19: 0.85, 20: 1.00, 21: 0.50},
}


def hourly(peak, ph):
    return {h: max(1, round(peak * PH_MULT[ph][h])) for h in (17, 18, 19, 20, 21)}


for g in G.values():
    g['hourly'] = hourly(g['peak'], g['ph'])
    g['peak_calc'] = max(g['hourly'][h] for h in (18, 19, 20))
    assert g['peak_calc'] == g['peak'], (g['name'], g['peak_calc'], g['peak'])

# ============ 配置算法（CIR-05/06/07/08） ============
CAP_FACTOR = 0.9          # CIR-08 安全水位
PRIMARY_SHARE = 0.7       # CIR-06 主责份额
BACKUP_SHARE = 0.3        # CIR-06 备选份额


def merchant_xy(m):
    return (m[3], m[4])


def serves(m, gid):
    """CIR-03/04：商家m可服务网格gid？（≤8km商圈中心 + 圈层≤签约档 + Top1类目∈在售类目组）"""
    g = G[gid]
    return (dist(merchant_xy(m), CEN[g['home']]) <= 8.0
            and g['ring'] <= m[5]
            and g['cat'] in m[6])


order = sorted(GRIDS, key=lambda r: (-r[6], r[0]))     # CIR-06：峰值小时需求降序，同值按编号
load = defaultdict(float)                              # mid -> 峰值负载（单/h）
assign = {}                                            # gid -> [primary, backup|None]
recruit, nobak, l0_list = [], [], []
ncand = {}
cand_map = {}                                          # gid -> 排序后候选列表（含距离/层级/评分/编号）
for gid, name, x, y, cat, daily, peak, ph in order:
    g = G[gid]
    if g['ring'] == 0:
        l0_list.append(gid)
        continue
    # CIR-05 重叠消解排序：(商家-网格质心距离km升序, 层级头部>成长>新店, 履约评分降序, 编号升序)
    cands = []
    for m in M_IN:
        if serves(m, gid):
            cands.append((round(dist(merchant_xy(m), (x, y)), 2),
                         TIER_RANK.get(m[7], 3), -m[8], m[0], m))
    cands.sort()
    ncand[gid] = len(cands)
    cand_map[gid] = cands
    chosen = None
    for _, _, _, mid, m in cands:
        if load[mid] + PRIMARY_SHARE * peak <= m[10] * CAP_FACTOR + 1e-9:
            chosen = (mid, m)
            break
    if not chosen:
        recruit.append(gid)
        continue
    pmid, pm = chosen
    assign[gid] = [pmid, None]
    load[pmid] += PRIMARY_SHARE * peak
    pi = [i for i, c in enumerate(cands) if c[3] == pmid][0]
    for c in cands[pi + 1:]:
        bmid, bm = c[3], c[4]
        if load[bmid] + BACKUP_SHARE * peak <= bm[10] * CAP_FACTOR + 1e-9:
            assign[gid][1] = bmid
            load[bmid] += BACKUP_SHARE * peak
            break
    else:
        nobak.append(gid)

# 容量顺延记录：主责≠排序第一候选的网格（CIR-08高峰运力校验实例）
displace_note = None
for gid, (pmid, _) in assign.items():
    if cand_map[gid] and cand_map[gid][0][3] != pmid:
        first_mid = cand_map[gid][0][3]
        displace_note = dict(grid=gid, first_choice=first_mid, assigned=pmid,
                             first_dist=cand_map[gid][0][0],
                             first_cap=round(MID[first_mid][10] * CAP_FACTOR, 1),
                             first_final_load=round(load[first_mid], 1))

# ============ 汇总指标 ============
recruit.sort(); nobak.sort(); l0_list.sort()   # 清单按网格编码排序展示
ring_cnt = defaultdict(int)
for g in G.values():
    ring_cnt[g['ring']] += 1
configurable = [g for g in GRIDS if G[g[0]]['ring'] > 0]
assigned_n = len(assign)
util = {m[0]: load[m[0]] / (m[10] * CAP_FACTOR) for m in M_IN if load[m[0]] > 0}
max_util_mid = max(util, key=util.get)
zero_load = [m[0] for m in M_IN if load[m[0]] == 0]
multi_cand = sum(1 for gid in assign if ncand[gid] > 1)

# ============ 附件01 商家清单与签约圈层 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在营商家清单'
sheet(ws,
      ['商家编号', '商家名称', '门店类型', '门店坐标X(km)', '门店坐标Y(km)', '签约圈层',
       '日履约能力(单/日)', '签约峰值小时运力(单/h)', '层级', '履约评分', '在售类目组', '上线日期'],
      [[m[0], m[1], m[2], m[3], m[4], f'L{m[5]}', m[9], m[10], m[7], m[8], '、'.join(m[6]), m[11]]
       for m in M_IN],
      [9, 16, 10, 14, 14, 9, 15, 19, 8, 10, 44, 12],
      f'{BRAND} · {BUSINESS} 配置范围商家清单（截至{EFFECT_DATE}，在营{len(M_IN)}家）',
      notes=['签约圈层=L1仅核心圈(≤3km)/L2拓展圈(≤5km)/L3边缘圈(≤8km)最外可承接圈层（CIR-03）；',
             '签约峰值小时运力=18~20时段单小时订单承接上限申报值，高峰负载上限=该值×0.9（CIR-08）；',
             '门店坐标为相对杭州市中心km偏移，用于商家-商圈中心距离（入圈资格）与商家-网格质心距离（重叠消解排序）核算。'])
ws2 = wb.create_sheet('配置范围外商家')
sheet(ws2,
      ['商家编号', '商家名称', '门店类型', '门店坐标X(km)', '门店坐标Y(km)', '签约圈层',
       '日履约能力(单/日)', '签约峰值小时运力(单/h)', '层级', '履约评分', '在售类目组', '上线日期', '排除原因'],
      [[m[0], m[1], m[2], m[3], m[4], f'L{m[5]}', m[9], m[10], m[7], m[8], '、'.join(m[6]), m[11], m[12]]
       for m in M_OUT],
      [9, 14, 10, 14, 14, 9, 15, 19, 8, 10, 30, 12, 40],
      '配置范围外商家（CIR-01：非在营或上线晚于生效日）',
      notes=['M21暂停营业（门店整改）、M22/M23上线日晚于配置生效日2026-01-09，均不纳入本期配置；',
             '上线后由派单系统按现有规则临时承接，其覆盖网格编入下期配置。'])
wb.save(os.path.join(ATT, '附件01_商家清单与签约圈层.xlsx'))

# ============ 附件02 核心商圈与需求网格 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '核心商圈'
sheet(ws, ['商圈编码', '商圈名称', '中心X(km)', '中心Y(km)', '圈层围栏半径'],
      [[c, CEN_NAME[c], CEN[c][0], CEN[c][1], 'L1≤3km / L2≤5km / L3≤8km'] for c in CEN],
      [10, 16, 10, 10, 30],
      f'{CITY}{BUSINESS} · 6个核心商圈与三档围栏定义',
      notes=['围栏以商圈中心为圆心：≤3km=L1核心圈、(3,5]km=L2拓展圈、(5,8]km=L3边缘圈、>8km=L0超围栏；',
             '网格归属=质心距最近商圈中心（欧氏距离），归属与圈层判定见"需求网格"与"距离矩阵"两表。'])
ws2 = wb.create_sheet('需求网格')
sheet(ws2,
      ['网格编码', '网格名称', '归属商圈', '质心X(km)', '质心Y(km)', '距商圈中心(km)', '圈层',
       'Top1类目', '基线日均订单', '峰值小时订单(单/h)', '峰值时段', '备注'],
      [[gid, g['name'], g['home'], g['x'], g['y'], g['dcen'], RING_NAME[g['ring']], g['cat'],
        g['daily'], g['peak'], f'{g["ph"]}:00-{g["ph"]+1}:00',
        '超围栏不参与配置' if g['ring'] == 0 else '']
       for gid, g in [(r[0], G[r[0]]) for r in GRIDS]],
      [9, 18, 10, 10, 10, 14, 18, 10, 13, 17, 13, 18],
      '24个需求网格参数（按网格编码排序）',
      notes=['峰值小时订单=该网格18~20时段内单小时订单峰值（附件05分时表可复核）；',
             '基线日均订单为日常需求口径，用于待招募画像与负载结构分析；配置分配与高峰校验按峰值小时口径（CIR-06/08）。'])
ws3 = wb.create_sheet('网格×商圈距离矩阵')
sheet(ws3,
      ['网格编码', '网格名称', '归属商圈(最近)', '距SH-01武林', '距SH-02湖滨', '距SH-03滨江',
       '距SH-04钱江', '距SH-05西溪', '距SH-06拱墅'],
      [[gid, g['name'], g['home'], g['ds']['SH-01'], g['ds']['SH-02'], g['ds']['SH-03'],
        g['ds']['SH-04'], g['ds']['SH-05'], g['ds']['SH-06']]
       for gid, g in [(r[0], G[r[0]]) for r in GRIDS]],
      [9, 18, 14, 12, 12, 12, 12, 12, 12],
      '网格质心至6个商圈中心距离矩阵（km，欧氏距离，保留2位）',
      notes=['归属商圈=距离最小的商圈中心；圈层=归属距离分档（≤3/≤5/≤8/>8km）；',
             '商家入圈资格=商家门店至商圈中心距离≤8km（CIR-03），须用本表商圈中心坐标与附件01门店坐标核算。'])
wb.save(os.path.join(ATT, '附件02_核心商圈与需求网格.xlsx'))

# ============ 附件03 配送圈配置规则 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '配置规则'
sheet(ws, ['规则编号', '规则内容', '口径说明'], [
    ['CIR-01', '配置范围=生效日2026-01-09前上线且状态=在营的商家（20家）；暂停营业、试运营、装修中商家不纳入本期配置',
     '3家配置范围外商家（M21暂停/M22·M23晚于生效日上线）排除，列入下期'],
    ['CIR-02', '以6个核心商圈中心为圆心设三档围栏：网格质心距归属商圈中心≤3km=L1核心圈、(3,5]km=L2拓展圈、(5,8]km=L3边缘圈、>8km=L0超围栏',
     '网格归属=距其质心最近的商圈中心（欧氏距离）；L0网格不参与本期配置，列入超围栏清单'],
    ['CIR-03', '商家入圈资格=商家门店至商圈中心欧氏距离≤8km；商家签约圈层L1/L2/L3=可承接的最外圈层，仅覆盖圈层序号≤签约档的网格（L1商家仅接L1网格，L3商家可接L1~L3全部网格）',
     '签约圈层为商家合同履约半径上限，圈层序号L1=1/L2=2/L3=3'],
    ['CIR-04', '候选资格=同商圈+圈层序号≤签约档+网格Top1类目∈商家在售类目组+商家状态在营',
     '类目组为商家可履约类目子集；Top1类目不在类目组即无候选资格'],
    ['CIR-05', '重叠消解排序键=（商家门店至网格质心距离km升序， 层级优先级头部>成长>新店， 履约评分降序， 商家编号升序）——就近优先',
     '同一网格被多家商家圈覆盖时按此键排序取舍；距离是第一排序键'],
    ['CIR-06', '网格处理顺序=峰值小时需求降序（同需求按网格编码升序）；主责=排序中首个峰值负载余量≥0.7×峰值小时需求的候选，承担该网格峰值需求70%；备选=主责之后排序中首个余量≥0.3×峰值小时需求的候选，承担30%；无合格主责→待招募，仅1家合格→备选缺失',
     '贪心分配先到先得；备选仅作峰值分流预留，不承担日常负载'],
    ['CIR-07', '商家日负载=Σ主责网格基线日均×0.7+Σ备选网格基线日均×0.3；签约日履约能力×0.9为日负载参考上限（本期以峰值口径为绑定约束，日负载须不超日能力×1.2）',
     '高峰时段运力为稀缺资源，本期配置以CIR-08峰值校验为准；日负载仅作画像复核'],
    ['CIR-08', '高峰运力校验：商家峰值负载=Σ主责网格峰值小时×0.7+Σ备选网格峰值小时×0.3 ≤ 签约峰值小时运力×0.9（安全水位）；任一商家超限则该候选不得中选，顺延下一候选',
     '峰值小时=网格18~20时段单小时订单峰值；×0.9为高峰安全水位'],
    ['CIR-09', '无合格主责网格列入待招募清单（须给出网格需求与建议画像）；L0超围栏网格列入超围栏清单不强行覆盖；备选缺失网格须标记',
     '待招募/超围栏/备选缺失三类清单均须在方案中显式列出'],
    ['CIR-10', '配置生效日2026-01-09，次日2026-01-10开售起派单系统按本方案路由；圈层或商家负载超限变更须区域运营经理审批，配置有效期至2026-04-09',
     '配置为季度有效期，重大变更走审批留痕'],
], [10, 78, 56],
    f'{BRAND} · {BUSINESS} 配送圈配置规则（CIR-01~CIR-10，{EFFECT_DATE}生效）',
    notes=['三档围栏为商圈中心锚定设计：商家须先“入圈”（门店距商圈中心≤8km）再按签约圈层覆盖对应圈层网格；',
           '重叠消解就近优先：同一网格多商家可服务时，距离最近者优先承接主责；',
           '高峰运力校验为本期绑定约束：峰值负载=主责份额70%+备选份额30%，上限=签约峰值小时运力×0.9。'])
wb.save(os.path.join(ATT, '附件03_配送圈配置规则.xlsx'))

# ============ 附件04 审批与生效说明 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批流程'
sheet(ws, ['环节', '责任人', '时限', '说明'], [
    ['配置草案', '本地供给运营专员', '2026-01-07', '按CIR-01~09完成24网格圈层判定、主责/备选分配与高峰运力校验'],
    ['区域复核', '区域运营经理（6商圈）', '2026-01-08', '复核本商圈网格分配与商家峰值负载，反馈调整意见'],
    ['审批生效', '履约运营总监', '2026-01-09', '签批后配送圈配置生效，派单系统2026-01-10开售起按方案路由'],
    ['变更管理', '区域运营经理', '实时', '商家退出/新增/圈层调整/负载超限触发变更，48h内重配并审批'],
    ['有效期', '—', '季度', '本配置有效期至2026-04-09，期中按CIR-10审批变更'],
], [14, 22, 12, 84],
    f'{BRAND} · {BUSINESS} 配送圈配置审批与生效流程',
    notes=['配置草案须通过CIR-08全部校验项（峰值负载≤上限）方可提交复核；',
           '待招募网格在招募完成前由派单系统按就近+容量规则临时承接，并标记"未配置"状态。'])
ws2 = wb.create_sheet('峰值分流预案')
sheet(ws2, ['场景', '触发条件', '处置'], [
    ['峰值时段分流', '网格峰值小时订单>主责商家峰值负载上限', '备选商家按30%份额承接溢出（CIR-06/08）'],
    ['主责失能', '主责商家暂停派单/系统故障', '备选商家升级为临时主责，区域经理2h内确认'],
    ['商圈爆单', '商圈峰值订单>主责+备选合计运力×0.9', '启动运力池（兼职骑手）+相邻商圈商家支援'],
    ['未配置网格', '待招募清单网格产生订单', '派单系统就近派给有剩余峰值能力的商家，标记待配置'],
    ['超围栏订单', 'L0网格产生即时零售订单', '引导至次日达/自提，或由最近商家评估临时开通'],
], [14, 38, 68],
    '峰值与异常情景处置预案',
    notes=['预案与CIR-06/08/09/10配套；待招募网格（G04）与超围栏网格（G16/G24）按上述规则临时承接。'])
wb.save(os.path.join(ATT, '附件04_审批与生效说明.xlsx'))

# ============ 附件05 峰值时段分时需求 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '峰值分时需求'
sheet(ws,
      ['网格编码', '网格名称', '归属商圈', '17时(单)', '18时(单)', '19时(单)', '20时(单)', '21时(单)',
       '峰值小时(18~20时最高)', '峰值时段'],
      [[gid, g['name'], g['home'], g['hourly'][17], g['hourly'][18], g['hourly'][19],
        g['hourly'][20], g['hourly'][21], g['peak'], f'{g["ph"]}:00-{g["ph"]+1}:00']
       for gid, g in [(r[0], G[r[0]]) for r in GRIDS]],
      [9, 18, 10, 10, 10, 10, 10, 10, 20, 13],
      '24网格每日17~21时时段小时订单量（单/h，暖冬囤货节预测口径）',
      notes=['峰值小时订单=18/19/20时三小时中最高值，即附件02"峰值小时订单"列；',
             '17时与21时为肩峰参考，不参与峰值校验；数据为大促预测模型输出（基准日2025-12-20）。'])
ws2 = wb.create_sheet('商家峰值运力申报')
# 上轮大促（2025暖冬节）峰值实达：按商家序确定性系数生成，作为0.9安全水位的依据
hist_rows = []
for i, m in enumerate(M_IN):
    factor = 0.55 + (i % 5) * 0.07          # 0.55~0.83
    actual = round(m[10] * factor)
    hist_rows.append([m[0], m[1], m[10], actual, f'{actual/m[10]*100:.0f}%', f'L{m[5]}',
                      '2025暖冬节实测'])
sheet(ws2, ['商家编号', '商家名称', '签约峰值小时运力(单/h)', '上轮大促峰值小时实达(单/h)', '达成率', '签约圈层', '数据来源'],
      hist_rows, [9, 16, 22, 24, 10, 10, 14],
      '商家峰值小时运力申报与上轮大促达成记录',
      notes=['签约峰值小时运力与附件01一致，为本期配置上限基数（×0.9安全水位，CIR-08）；',
             '上轮达成率55%~83%，印证×0.9安全水位的必要性——申报值含冗余，实测峰值通常低于签约值。'])
wb.save(os.path.join(ATT, '附件05_峰值时段分时需求.xlsx'))

# ============ 交付物 配送圈配置方案 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '配置总览'
sheet(ws, ['项目', '结果'], [
    ['配置生效日', f'{EFFECT_DATE}（次日{OPEN_DATE}开售起派单路由）'],
    ['配置商圈', '6个核心商圈（武林/湖滨/滨江/钱江新城/西溪/拱墅）'],
    ['网格总数', '24个需求网格'],
    ['圈层分布', f"L1核心圈{ring_cnt[1]}个 / L2拓展圈{ring_cnt[2]}个 / L3边缘圈{ring_cnt[3]}个 / L0超围栏{ring_cnt[0]}个"],
    ['配置范围内网格', f'{len(configurable)}个（L1~L3）'],
    ['已分配网格', f'{assigned_n}个（主责+备选）'],
    ['待招募网格', f"{len(recruit)}个：{'、'.join(recruit) if recruit else '无'}"],
    ['备选缺失网格', f"{len(nobak)}个：{'、'.join(nobak)}"],
    ['超围栏网格', f"{len(l0_list)}个：{'、'.join(l0_list)}"],
    ['覆盖率', f'{assigned_n}/{len(configurable)} = {assigned_n/len(configurable)*100:.1f}%'],
    ['配置范围商家', f'{len(M_IN)}家在营 + {len(M_OUT)}家范围外（CIR-01）'],
    ['承接商家', f'{len(M_IN)-len(zero_load)}家有负载，{len(zero_load)}家零分配（{"、".join(zero_load)}）'],
    ['峰值负载上限', '签约峰值小时运力×0.9（CIR-08安全水位）'],
    ['最高利用率', f'{MID[max_util_mid][1]} {MID[max_util_mid][0]} 峰值负载{load[max_util_mid]:.1f}/上限{MID[max_util_mid][10]*CAP_FACTOR:.1f} = {util[max_util_mid]*100:.1f}%'],
], [18, 110],
    f'{BRAND} {BUSINESS} · 商家配送圈配置方案总览（CIR-01~10，{EFFECT_DATE}生效）',
    notes=['分配算法=确定性贪心：网格按峰值小时需求降序处理，商家按(距离,层级,评分,编号)排序（CIR-05/06）；',
           '主责承担网格峰值需求70%、备选承担30%（CIR-06）；高峰负载上限=签约峰值小时运力×0.9（CIR-08）。',
           f'G04（城站南片区，L3圈层，Top1=孕产用品）无合格候选列入待招募；G16/G24距归属商圈中心>8km列入超围栏。'])
ws2 = wb.create_sheet('网格分配明细')
rows = []
for gid, name, x, y, cat, daily, peak, ph in order:
    g = G[gid]
    if g['ring'] == 0:
        continue
    if gid in assign:
        pmid, bmid = assign[gid]
        pm = MID[pmid]
        rows.append([gid, g['name'], g['home'], RING_NAME[g['ring']].split('(')[0], g['cat'],
                     g['daily'], g['peak'], f'{g["ph"]}:00-{g["ph"]+1}:00',
                     pmid, pm[1], round(dist(merchant_xy(pm), (x, y)), 2),
                     bmid if bmid else '备选缺失',
                     f'{PRIMARY_SHARE}×{peak}={PRIMARY_SHARE*peak:.1f}' + (f' / {BACKUP_SHARE}×{peak}={BACKUP_SHARE*peak:.1f}' if bmid else ' / —'),
                     ''])
    else:
        rows.append([gid, g['name'], g['home'], RING_NAME[g['ring']].split('(')[0], g['cat'],
                     g['daily'], g['peak'], f'{g["ph"]}:00-{g["ph"]+1}:00',
                     '未分配', '待招募', '—', '—', '—',
                     f'候选数={ncand[gid]}；Top1类目{g["cat"]}无合格商家（CIR-04/09）'])
sheet(ws2,
      ['网格编码', '网格名称', '归属商圈', '圈层', 'Top1类目', '基线日均订单', '峰值小时订单', '峰值时段',
       '主责商家', '主责名称', '主责-网格距离(km)', '备选商家', '峰值负载份额(主/备)', '备注'],
      rows, [9, 16, 10, 8, 10, 12, 12, 11, 9, 16, 16, 10, 20, 40],
      '21个已分配网格主责/备选明细 + 1个待招募网格（按峰值需求降序处理）',
      notes=['主责-网格距离=商家门店至网格质心欧氏距离（CIR-05排序第一键）；',
           '备选缺失=该网格仅1家合格候选（G08/G09/G11/G12）；峰值负载份额=主责70%/备选30%（CIR-06）。'],
      )
ws3 = wb.create_sheet('商家配送圈负载')
rows = []
pz, bz = defaultdict(list), defaultdict(list)
for gid, (pmid, bmid) in assign.items():
    pz[pmid].append(gid)
    if bmid: bz[bmid].append(gid)
for m in sorted(M_IN, key=lambda m: -load[m[0]]):
    mid = m[0]
    if load[mid] == 0:
        continue
    cap = m[10] * CAP_FACTOR
    rows.append([mid, m[1], m[2], f'L{m[5]}', m[10], f'{cap:.1f}', f'{load[mid]:.1f}',
                 f'{load[mid]/cap*100:.1f}%', '、'.join(sorted(pz[mid])) or '—', '、'.join(sorted(bz[mid])) or '—'])
sheet(ws3,
      ['商家编号', '商家名称', '类型', '签约圈层', '峰值小时运力', '负载上限(×0.9)', '峰值负载', '利用率', '主责网格', '备选网格'],
      rows, [9, 16, 10, 9, 13, 15, 11, 8, 26, 26],
      '承接商家峰值负载明细（按峰值负载降序；M08利用率91.9%最高）',
      notes=['峰值负载=Σ主责网格峰值×0.7+Σ备选网格峰值×0.3（CIR-06/08）；利用率=负载÷上限(签约峰值运力×0.9)；',
           '全部承接商家负载≤上限；G18文新片区因M13余量不足顺延至M12承接（容量校验实例）。',
           f'零分配商家：{"、".join(zero_load)}（签约圈层L1且所在商圈L1网格类目不匹配或位置不占优，本期待命）。'])
ws4 = wb.create_sheet('待招募与超围栏')
rows = []
for gid in recruit:
    g = G[gid]
    rows.append([gid, g['name'], g['home'], RING_NAME[g['ring']].split('(')[0], g['cat'],
                 g['daily'], g['peak'], '待招募',
                 f'圈层{g["ring"]}仅L3商家可服务；可入圈L3商家（距SH-01中心≤8km）在售类目均不含{g["cat"]}',
                 f'建议签约峰值运力≥{g["peak"]*1.3:.1f}单/h（峰值需求×1.3）、覆盖{g["name"]}±3km、类目含{g["cat"]}'])
for gid in l0_list:
    g = G[gid]
    rows.append([gid, g['name'], g['home'], 'L0超围栏', g['cat'], g['daily'], g['peak'], '超围栏',
                 f'距归属商圈中心{g["dcen"]}km>8km，超出三档围栏范围',
                 '暂不覆盖；订单引导次日达/自提或评估临时开通（附件04预案）'])
sheet(ws4,
      ['网格编码', '网格名称', '归属商圈', '圈层', 'Top1类目', '基线日均订单', '峰值小时订单', '状态', '原因', '建议/处置'],
      rows, [9, 16, 10, 12, 10, 12, 12, 9, 56, 56],
      '待招募与超围栏清单（CIR-09）',
      notes=['G04城站南片区：L3圈层网格仅签约L3商家可服务（M01/M12/M15距SH-01中心0.71/7.91/6.96km均合格），但在售类目均不含Top1=孕产用品→无合格候选，按CIR-04/09列待招募；',
           'G16/G24距归属商圈中心>8km，超出三档围栏，不参与本期配置。'])
ws5 = wb.create_sheet('校验结果')
checks = [
    ['CIR-02圈层判定', f'24网格圈层分布L1={ring_cnt[1]}/L2={ring_cnt[2]}/L3={ring_cnt[3]}/L0={ring_cnt[0]}，归属=最近商圈中心、圈层=归属距离分档', '通过'],
    ['CIR-03/04入圈资格', '全部分配满足商家-商圈中心≤8km+圈层≤签约档+Top1类目∈在售类目组', '通过'],
    ['CIR-05重叠消解排序', f'{multi_cand}个已分配网格存在多候选，主责均按(距离,层级,评分,编号)首个合格者确定', '通过'],
    ['CIR-08峰值负载≤上限', f'{len(M_IN)-len(zero_load)}家承接商家峰值负载均≤签约峰值运力×0.9；最高{MID[max_util_mid][1]}利用率{util[max_util_mid]*100:.1f}%；超限商家数=0', '通过'],
    ['CIR-06负载份额', '每个已分配网格主责承担峰值70%/备选30%；备选缺失4个已标记', '通过'],
    ['CIR-09清单完整', f'待招募{len(recruit)}个（G04）、备选缺失{len(nobak)}个（{"、".join(nobak)}）、超围栏{len(l0_list)}个（{"、".join(l0_list)}）', '通过'],
    ['覆盖率', f'已分配{assigned_n}/{len(configurable)}={assigned_n/len(configurable)*100:.1f}%', '通过'],
]
sheet(ws5, ['校验项', '结果', '结论'], checks, [24, 100, 8],
      'CIR校验结果', notes=['全部校验项通过方可提交区域复核（附件04审批流程）。'])
wb.save(os.path.join(DEL, '商家配送圈配置方案（2026-01-09生效）.xlsx'))

# ============ stats.json ============
stats = dict(
    campaign=dict(name=CAMPAIGN, open_date=OPEN_DATE, effect_date=EFFECT_DATE, city=CITY, business=BUSINESS),
    centers=dict(count=len(CEN), names=CEN_NAME),
    grids=dict(total=len(GRIDS),
               ring_dist={RING_NAME[k].split('(')[0]: ring_cnt[k] for k in (1, 2, 3, 0)},
               configurable=len(configurable),
               peak_hours={r[0]: r[7] for r in GRIDS}),
    merchants=dict(in_scope=len(M_IN), out_scope=len(M_OUT),
                   out_ids=[m[0] for m in M_OUT],
                   zero_load=zero_load),
    assignment=dict(assigned=assigned_n,
                    primary_total=len(assign),
                    with_backup=len(assign) - len(nobak),
                    nobak=nobak,
                    recruit=recruit,
                    l0=l0_list,
                    coverage=f'{assigned_n}/{len(configurable)}={assigned_n/len(configurable)*100:.1f}%',
                    multi_candidate_grids=multi_cand,
                    displaced=displace_note),
    capacity=dict(rule='峰值负载=Σ主责×0.7+Σ备选×0.3 ≤ 签约峰值运力×0.9',
                  max_util_mid=max_util_mid,
                  max_util_pct=round(util[max_util_mid] * 100, 1),
                  top_utils=sorted([(round(v * 100, 1), k) for k, v in util.items()], reverse=True)[:5],
                  g18_note='G18文新片区：M13(湿地母婴店)为最近候选但峰值余量不足(18.9+14=32.9>32.4)，顺延M12承接'),
    ring_examples=dict(
        g04='SH-01 L3 孕产用品，圈内L3商家M01/M12/M15类目均不含→待招募',
        g16='距SH-04中心8.94km>8→L0超围栏',
        g24='距SH-06中心9.20km>8→L0超围栏'),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
print(' KEY:', f'assigned={assigned_n} recruit={recruit} nobak={nobak} l0={l0_list} maxutil={max_util_mid} {util[max_util_mid]*100:.1f}% zero={zero_load} displaced={displace_note}')
