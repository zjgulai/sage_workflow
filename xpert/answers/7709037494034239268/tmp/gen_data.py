#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037494034239268 筛选本地目标商家（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby同城即时零售本地供给运营，2026-Q1杭州缺口定向招商（筛选基准日2026-01-20）。
# 定向依据：城市网格供给缺口热力（缺口率=max(0,1-现有商家×800/月需求单量)，缺口评分=0.5×需求指数+0.5×缺口率×100）。
# 规则体系SR-01~08：全集圈定→缺口热度判定（高≥70/中40~<70/低<40）→网格定向（高全入围/中须品类对口/低不入围）
# →硬门槛（资质/履约/线上化/保证金）→排除项（关联入驻/黑名单/竞对独家/明确拒绝）→白名单→四维邀约评分→A/B/C档。
# 与同s3姊妹题差异化：T8=母婴连锁+精品店双赛道优先级评分（业态定向）；本题=缺口热力定向
# （高热力网格圈定+品类对口+邀约优先级），业态仅作字段不作定向依据。
# 自包含：网格/商家池/规则/接触约束/品类缺口全部内联；
# 样式助手复用 tmp/package_template/xlsx_common.py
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

BASE_DATE = dt.date(2026, 1, 20)       # 筛选基准日
CAPACITY = 800                          # 单店月承载基准（单/店·月，SR-02）
GUARANTEE = '2万元'                     # 类目保证金（SR-04）
A_START, A_END = '2026-01-21', '2026-01-27'   # A档邀约窗口
B_DEADLINE = '2026-02-03'              # B档邀约截止
BRAND = '棉朵BloomBaby'
PERIOD = '2026年Q1杭州缺口定向招商'

# ============ 附件01 城市网格供给缺口热力台账（G-01~G-12） ============
# (网格, 商圈, 月需求单量, 现有入驻商家数, 需求指数)
GRIDS = [
 ('G-01', '黄龙-文一',   9000,  9, 85),
 ('G-02', '文教-文二文三', 12000, 4, 92),
 ('G-03', '九堡',       6000,  8, 55),
 ('G-04', '拱墅-祥符',   8500,  6, 70),
 ('G-05', '城西银泰',   11000, 4, 90),
 ('G-06', '三里亭-艮山',  5000,  7, 48),
 ('G-07', '大关-朝晖',   7800,  5, 62),
 ('G-08', '城北运河',   13500, 5, 95),
 ('G-09', '文晖',       7000,  5, 58),
 ('G-10', '彭埠-东站',   4500,  6, 42),
 ('G-11', '滨江-西兴',   9800,  3, 88),
 ('G-12', '三塘-申花',   8200,  6, 65),
]

def gap_rate(demand, n):
    return max(0.0, 1 - n * CAPACITY / demand)

def heat_score(idx, rate):
    return round(0.5 * idx + 0.5 * rate * 100, 1)

def heat_level(score):
    return '高' if score >= 70 else ('中' if score >= 40 else '低')

GRID_INFO = OrderedDict()
for g, area, dem, n, idx in GRIDS:
    r = gap_rate(dem, n); sc = heat_score(idx, r); lv = heat_level(sc)
    GRID_INFO[g] = dict(area=area, demand=dem, n=n, idx=idx, rate=r, score=sc, level=lv)

HIGH = [g for g, v in GRID_INFO.items() if v['level'] == '高']
MID = [g for g, v in GRID_INFO.items() if v['level'] == '中']
LOW = [g for g, v in GRID_INFO.items() if v['level'] == '低']
assert HIGH == ['G-02', 'G-05', 'G-08', 'G-11'], HIGH
assert MID == ['G-01', 'G-04', 'G-07', 'G-09', 'G-12'], MID
assert LOW == ['G-03', 'G-06', 'G-10'], LOW
assert abs(GRID_INFO['G-02']['score'] - 82.7) < 0.05 and abs(GRID_INFO['G-11']['score'] - 81.8) < 0.05

# ============ 附件05 网格品类需求缺口明细（品类对口判定依据） ============
# (网格, 品类, 品类月需求单量, 是否缺口品类)
CATS = ['纸尿裤纸品', '奶粉辅食', '洗护护肤', '喂养用品', '玩具早教', '婴童服饰', '出行寝居', '产后用品']
GRID_CAT = [
 ('G-01', '奶粉辅食', 2800, 'Y'), ('G-01', '玩具早教', 1500, 'Y'), ('G-01', '纸尿裤纸品', 2200, 'N'), ('G-01', '洗护护肤', 1800, 'N'),
 ('G-02', '纸尿裤纸品', 3200, 'Y'), ('G-02', '奶粉辅食', 2600, 'Y'), ('G-02', '洗护护肤', 1800, 'Y'), ('G-02', '玩具早教', 900, 'N'),
 ('G-03', '出行寝居', 800, 'Y'), ('G-03', '纸尿裤纸品', 1600, 'N'), ('G-03', '奶粉辅食', 1400, 'N'),
 ('G-04', '喂养用品', 1600, 'Y'), ('G-04', '洗护护肤', 1400, 'Y'), ('G-04', '纸尿裤纸品', 2000, 'N'), ('G-04', '婴童服饰', 1200, 'N'),
 ('G-05', '纸尿裤纸品', 2800, 'Y'), ('G-05', '喂养用品', 1700, 'Y'), ('G-05', '奶粉辅食', 1500, 'N'), ('G-05', '玩具早教', 800, 'N'),
 ('G-06', '玩具早教', 700, 'Y'), ('G-06', '纸尿裤纸品', 1500, 'N'), ('G-06', '洗护护肤', 900, 'N'),
 ('G-07', '婴童服饰', 1500, 'Y'), ('G-07', '奶粉辅食', 1400, 'Y'), ('G-07', '纸尿裤纸品', 1700, 'N'), ('G-07', '喂养用品', 800, 'N'),
 ('G-08', '纸尿裤纸品', 3400, 'Y'), ('G-08', '奶粉辅食', 2800, 'Y'), ('G-08', '出行寝居', 1400, 'Y'), ('G-08', '洗护护肤', 1300, 'N'),
 ('G-09', '玩具早教', 1200, 'Y'), ('G-09', '纸尿裤纸品', 1800, 'N'), ('G-09', '奶粉辅食', 1100, 'N'),
 ('G-10', '产后用品', 500, 'Y'), ('G-10', '纸尿裤纸品', 1200, 'N'), ('G-10', '喂养用品', 700, 'N'),
 ('G-11', '洗护护肤', 2100, 'Y'), ('G-11', '产后用品', 1200, 'Y'), ('G-11', '纸尿裤纸品', 1900, 'N'), ('G-11', '奶粉辅食', 1000, 'N'),
 ('G-12', '喂养用品', 1400, 'Y'), ('G-12', '纸尿裤纸品', 2100, 'N'), ('G-12', '婴童服饰', 900, 'N'),
]
GAP_CATS = {}
for g, c, d, y in GRID_CAT:
    if y == 'Y':
        GAP_CATS.setdefault(g, set()).add(c)
assert GAP_CATS['G-02'] == {'纸尿裤纸品', '奶粉辅食', '洗护护肤'}
assert GAP_CATS['G-11'] == {'洗护护肤', '产后用品'}

# ============ 附件02 目标商家候选池台账（M-01~M-24） ============
# (编号, 名称, 网格, 业态, 门店数, 月均GMV档万元, 主营品类list, 资质状态, 拣货min, 线上化, 保证金, 备注)
MERCHANTS = [
 ('M-01', '优蓓母婴连锁（文二路店）', 'G-02', '连锁12店', 12, 80, ['纸尿裤纸品', '奶粉辅食'], '齐全', 12, 'API可对接', '已承诺', '母婴连锁区域头部'),
 ('M-02', '芽芽精品母婴（城西银泰店）', 'G-05', '精品单店', 1, 45, ['喂养用品', '玩具早教'], '齐全', 20, '商家App', '已承诺', '实控人旗下「芽芽严选」已入驻平台'),
 ('M-03', '贝康母婴连锁（运河店）', 'G-08', '连锁8店', 8, 60, ['纸尿裤纸品'], '齐全', 25, 'API可对接', '已承诺', ''),
 ('M-04', '初乳母婴坊（德胜店）', 'G-01', '社区3店', 3, 35, ['奶粉辅食', '玩具早教'], '齐全', 18, '商家App', '已承诺', ''),
 ('M-05', '小象衣橱童装（朝晖店）', 'G-07', '连锁5店', 5, 28, ['婴童服饰'], '齐全', 10, 'API可对接', '已承诺', ''),
 ('M-06', '乳源奶粉专营（申花店）', 'G-12', '单店', 1, 22, ['奶粉辅食'], '齐全', 20, '商家App', '已承诺', ''),
 ('M-07', '康哺乐母婴（文三店）', 'G-02', '单店', 1, 30, ['奶粉辅食'], '食品经营许可2025-12-31过期，续证办理中', 15, '商家App', '已承诺', '资质补办中'),
 ('M-08', '沁柔母婴护理（滨江店）', 'G-11', '连锁4店', 4, 50, ['洗护护肤', '产后用品'], '齐全', 28, 'API可对接', '已承诺', ''),
 ('M-09', '哺儿宝喂养专卖（拱墅店）', 'G-04', '单店', 1, 18, ['喂养用品'], '齐全', 22, '商家App', '已承诺', '与竞对「闪购到家」独家协议至2026-09-30'),
 ('M-10', '乐婴坊（九堡店）', 'G-03', '连锁6店', 6, 40, ['纸尿裤纸品', '喂养用品'], '齐全', 16, 'API可对接', '已承诺', ''),
 ('M-11', '启思玩具屋（文一店）', 'G-01', '单店', 1, 15, ['玩具早教'], '齐全', 35, '商家App', '已承诺', '承诺接入平台拣货SOP改造'),
 ('M-12', '幼安母婴（大关店）', 'G-07', '单店', 1, 25, ['奶粉辅食', '婴童服饰'], '齐全', 20, '商家App', '拒缴，已申请分期（未批复）', '资金紧张'),
 ('M-13', '棉柔坊母婴（文二店）', 'G-02', '精品2店', 2, 38, ['纸尿裤纸品'], '齐全', 14, 'API可对接', '已承诺', ''),
 ('M-14', '星芽早教玩具（三里亭店）', 'G-06', '单店', 1, 12, ['玩具早教'], '齐全', 24, '商家App', '已承诺', ''),
 ('M-15', '蓓安心母婴（城西店）', 'G-05', '单店', 1, 20, ['纸尿裤纸品', '喂养用品'], '齐全', 45, '商家App', '已承诺', '拒绝履约改造'),
 ('M-16', '柔皙洗护馆（祥符店）', 'G-04', '精品单店', 1, 16, ['洗护护肤'], '齐全', 20, '商家App', '已承诺', ''),
 ('M-17', '贝衣坊童装（艮山店）', 'G-06', '连锁3店', 3, 20, ['婴童服饰'], '齐全', 18, 'API可对接', '已承诺', ''),
 ('M-18', '亲禾母婴（彭埠店）', 'G-10', '单店', 1, 14, ['奶粉辅食'], '齐全', 30, '商家App', '已承诺', ''),
 ('M-19', '嗨宝母婴（城北店）', 'G-08', '连锁4店', 4, 55, ['奶粉辅食', '出行寝居'], '齐全', 15, 'API可对接', '已承诺', '平台黑名单禁入期至2027-08-31'),
 ('M-20', '安兜母婴（文晖店）', 'G-09', '单店', 1, 18, ['纸尿裤纸品'], '齐全', 26, '商家App', '已承诺', ''),
 ('M-21', '宝岛妇婴（东站店）', 'G-10', '连锁5店', 5, 32, ['纸尿裤纸品', '婴童服饰'], '齐全', 20, 'API可对接', '已承诺', ''),
 ('M-22', '澄净母婴（西兴店）', 'G-11', '精品单店', 1, 26, ['洗护护肤'], '齐全', 18, '商家App', '已承诺', '2026-01-10拜访明确拒绝'),
 ('M-23', '乐途婴童出行（拱宸桥店）', 'G-04', '连锁3店', 3, 24, ['出行寝居', '产后用品'], '齐全', 22, 'API可对接', '已承诺', ''),
 ('M-24', '聪芽玩具（三塘店）', 'G-12', '单店', 1, 10, ['玩具早教'], '齐全', 28, '商家App', '已承诺', ''),
]
assert len(MERCHANTS) == 24
M_OF = {m[0]: m for m in MERCHANTS}

def match_n(m):
    return len(set(m[6]) & GAP_CATS.get(m[2], set()))

# ============ 附件04 商家接触与约束台账 ============
# (编号, 最近接触日, 意向, 约束类型, 约束明细, 证据)
CONTACT = [
 ('M-01', '2026-01-08', '有意向', '无', '', 'BD初访，对方询问扣点与流量扶持'),
 ('M-02', '2026-01-06', '有意向', '关联主体排重', '实控人旗下「芽芽严选」2025-09已入驻平台', '工商实控人比对+平台入驻主体库'),
 ('M-03', '2026-01-09', '观望', '无', '', '待看扣点政策再定'),
 ('M-04', '2026-01-07', '有意向', '无', '', '主理人确认可即时零售发货'),
 ('M-05', '—', '未接触', '无', '', '尚未拜访'),
 ('M-06', '—', '未接触', '无', '', ''),
 ('M-07', '2026-01-05', '有意向', '无', '', '配合资质补办'),
 ('M-08', '2026-01-09', '有意向', '无', '', '连锁总部已口头确认'),
 ('M-09', '2026-01-04', '有意向', '竞对独家协议', '与「闪购到家」独家协议至2026-09-30', '商家出示协议关键页'),
 ('M-10', '—', '未接触', '无', '', ''),
 ('M-11', '2026-01-08', '观望', '无', '', '对履约改造投入有顾虑'),
 ('M-12', '2026-01-06', '观望', '无', '', '申请保证金分期，待平台政策批复'),
 ('M-13', '2026-01-07', '有意向', '无', '', '两家店均可接入'),
 ('M-14', '—', '未接触', '无', '', ''),
 ('M-15', '2026-01-05', '观望', '无', '', '明确不改造拣货动线'),
 ('M-16', '—', '未接触', '无', '', '尚未拜访'),
 ('M-17', '—', '未接触', '无', '', ''),
 ('M-18', '—', '未接触', '无', '', ''),
 ('M-19', '2026-01-06', '有意向', '平台黑名单', '2025-08虚假交易违规，禁入期至2027-08-31', '平台风控黑名单库命中'),
 ('M-20', '—', '未接触', '无', '', ''),
 ('M-21', '—', '未接触', '无', '', ''),
 ('M-22', '2026-01-10', '明确拒绝', '明确拒绝', '拜访明确拒绝入驻，称暂不做即时零售', '拜访纪要2026-01-10'),
 ('M-23', '—', '未接触', '无', '', ''),
 ('M-24', '—', '未接触', '无', '', ''),
]
C_OF = {c[0]: c for c in CONTACT}
assert len(CONTACT) == 24

# ============ SR-03 网格定向 ============
directed, out_mid, out_low = [], [], []
for m in MERCHANTS:
    lv = GRID_INFO[m[2]]['level']
    if lv == '高':
        directed.append(m[0])
    elif lv == '中':
        (directed if match_n(m) >= 1 else out_mid).append(m[0])
    else:
        out_low.append(m[0])
assert len(directed) == 15 and len(out_mid) == 4 and len(out_low) == 5
assert sorted(out_mid) == ['M-06', 'M-20', 'M-23', 'M-24'], out_mid
assert sorted(out_low) == ['M-10', 'M-14', 'M-17', 'M-18', 'M-21'], out_low
not_in = out_mid + out_low

# ============ SR-04 硬门槛 ============
def gate_fail(m):
    if '过期' in m[7]:
        return '资质：食品经营许可2025-12-31过期（续证办理中，取得受理回执后复评）'
    if m[8] > 30 and '拒绝' not in m[11] and '承诺' not in m[11]:
        return '履约：拣货>30min且未承诺改造'
    if m[8] > 30 and '承诺' not in m[11]:
        return '履约：拣货45min>30min且拒绝履约改造（改造验收后复评）'
    if '拒缴' in m[10]:
        return '保证金：拒缴2万元类目保证金（分期申请未批复，批复后复评）'
    return None

gate_ok, gate_bad = [], OrderedDict()
for mid in directed:
    m = M_OF[mid]
    f = gate_fail(m)
    (gate_bad.__setitem__(mid, f) if f else gate_ok.append(mid))
assert sorted(gate_bad) == ['M-07', 'M-12', 'M-15'], list(gate_bad)
assert len(gate_ok) == 12

# ============ SR-05/06 排除项 ============
excl_hard, excl_review = OrderedDict(), OrderedDict()
for mid in gate_ok:
    c = C_OF[mid]
    ct = c[3]
    if ct == '关联主体排重':
        excl_hard[mid] = '关联主体排重：实控人旗下「芽芽严选」2025-09已入驻'
    elif ct == '平台黑名单':
        excl_hard[mid] = '平台黑名单：2025-08虚假交易违规，禁入期至2027-08-31'
    elif ct == '明确拒绝':
        excl_hard[mid] = '明确拒绝：2026-01-10拜访谢绝入驻'
    elif ct == '竞对独家协议':
        excl_review[mid] = '竞对独家协议至2026-09-30，2026-10-01起复评'
whitelist = [m for m in gate_ok if m not in excl_hard and m not in excl_review]
assert sorted(excl_hard) == ['M-02', 'M-19', 'M-22'], list(excl_hard)
assert list(excl_review) == ['M-09']
assert sorted(whitelist) == ['M-01', 'M-03', 'M-04', 'M-05', 'M-08', 'M-11', 'M-13', 'M-16'], whitelist

# ============ SR-07 邀约优先级评分 ============
def score_of(mid):
    m, c = M_OF[mid], C_OF[mid]
    s_heat = {'高': 40, '中': 20, '低': 0}[GRID_INFO[m[2]]['level']]
    n = match_n(m)
    s_cat = 30 if n >= 2 else (18 if n == 1 else 0)
    if m[8] <= 15:
        s_ful = 20
    elif m[8] <= 30:
        s_ful = 12
    else:
        s_ful = 6 if '承诺' in m[11] else 0
    s_int = {'有意向': 10, '观望': 5, '未接触': 3, '明确拒绝': 0}[c[2]]
    return s_heat, n, s_cat, s_ful, s_int, s_heat + s_cat + s_ful + s_int

def grade(s):
    return 'A' if s >= 80 else ('B' if s >= 60 else ('C' if s >= 40 else '暂缓'))

WL = OrderedDict()
for mid in whitelist:
    h, n, sc, sf, si, tot = score_of(mid)
    WL[mid] = dict(heat=h, match=n, s_cat=sc, s_ful=sf, s_int=si, total=tot, grade=grade(tot))
expect = {'M-01': 100, 'M-08': 92, 'M-13': 88, 'M-03': 75, 'M-04': 72, 'M-05': 61, 'M-16': 53, 'M-11': 49}
for k, v in expect.items():
    assert WL[k]['total'] == v, (k, WL[k]['total'])
wl_sorted = sorted(WL, key=lambda k: -WL[k]['total'])
GA = [k for k in wl_sorted if WL[k]['grade'] == 'A']
GB = [k for k in wl_sorted if WL[k]['grade'] == 'B']
GC = [k for k in wl_sorted if WL[k]['grade'] == 'C']
assert GA == ['M-01', 'M-08', 'M-13'] and GB == ['M-03', 'M-04', 'M-05'] and GC == ['M-16', 'M-11']

# 观察清单=门槛淘汰3家+可复评排除1家；复评触发条件
OBSERVE = OrderedDict([
 ('M-07', '食品经营许可补办取得受理回执后复评（预计2026-02中旬）'),
 ('M-12', '保证金分期政策批复后复评'),
 ('M-15', '履约改造验收（拣货≤30min承诺落地）后复评'),
 ('M-09', '竞对独家2026-09-30到期，2026-10-01起复评（可补G-05高热力网格空白）'),
])
# 覆盖
wl_grids = sorted(set(M_OF[m][2] for m in whitelist))
high_cov = [g for g in HIGH if g in wl_grids]
d_total = sum(v['demand'] for v in GRID_INFO.values())
d_high = sum(GRID_INFO[g]['demand'] for g in HIGH)
d_cov_high = sum(GRID_INFO[g]['demand'] for g in high_cov)
assert len(wl_grids) == 6 and high_cov == ['G-02', 'G-08', 'G-11']
assert d_high == 46300 and d_cov_high == 35300 and d_total == 102300
cov_pct = round(d_cov_high / d_high * 100, 1)
assert cov_pct == 76.2
closure = len(whitelist) + len(OBSERVE) + len(excl_hard) + len(not_in)
assert closure == 24, closure

print('高热力', HIGH, '中热力', MID, '低热力', LOW)
print('定向候选', len(directed), '不入围', len(not_in), '门槛淘汰', list(gate_bad))
print('硬性排除', list(excl_hard), '观察', list(OBSERVE), '白名单', wl_sorted)
print('A档', GA, 'B档', GB, 'C档', GC, '覆盖', len(wl_grids), '高热力', f'{len(high_cov)}/4={cov_pct}%')

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '网格缺口热力台账'
write_title(ws, f'{BRAND} · 附件01 城市网格供给缺口热力台账（杭州 · 基准日{BASE_DATE}）', 9)
ws.append([])
hdr = ['网格编号', '商圈', '月母婴即时零售需求单量', '现有入驻商家数', '供给能力（单/月）', '供给缺口率', '需求指数', '缺口评分', '热度等级']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for g, v in GRID_INFO.items():
    ws.append([g, v['area'], v['demand'], v['n'], v['n'] * CAPACITY,
               f"{v['rate']*100:.1f}%", v['idx'], v['score'], v['level']])
autowidth(ws, [9, 14, 20, 14, 15, 11, 10, 10, 10]); wrap_all(ws, ws.max_row - 12 + 1)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('筛选基准日', f'{BASE_DATE}（{PERIOD}，期次2026-Q1）'),
 ('缺口率口径', f'供给能力=现有入驻商家数×{CAPACITY}单/店·月（SR-02统一基准）；供给缺口率=max(0,1-供给能力/月需求单量)，供给饱和网格缺口率按0计'),
 ('缺口评分公式', '缺口评分=0.5×需求指数+0.5×缺口率×100（需求指数0~100来自平台需求预测模型，含人口/订单密度/品类结构）'),
 ('热度分档', '缺口评分≥70→高热力；40~<70→中热力；<40→低热力'),
 ('分档结果', f'高热力{len(HIGH)}格（{"/".join(HIGH)}）、中热力{len(MID)}格（{"/".join(MID)}）、低热力{len(LOW)}格（{"/".join(LOW)}）'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_城市网格供给缺口热力台账.xlsx')); print('att01 done')

# ============ 附件02 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '候选商家池台账'
write_title(ws, f'{BRAND} · 附件02 目标商家候选池台账（M-01~M-24 · 基准日{BASE_DATE}）', 12)
ws.append([])
hdr = ['商家编号', '商家名称', '所在网格', '网格热度', '业态', '门店数', '月均GMV档（万元）', '主营品类', '资质状态', '拣货时长（min）', '线上化能力', '保证金承诺']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for m in MERCHANTS:
    ws.append([m[0], m[1], m[2], GRID_INFO[m[2]]['level'], m[3], m[4], m[5],
               '+'.join(m[6]), m[7], m[8], m[9], m[10]])
autowidth(ws, [9, 26, 9, 9, 10, 8, 14, 22, 30, 12, 12, 22]); wrap_all(ws, ws.max_row - len(MERCHANTS) + 1)
ws2 = wb.create_sheet('字段口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('候选池口径', '2026-01 BD摸排+渠道推荐汇总的目标商家全集24家，覆盖全部12个网格；业态仅为台账字段，不作定向依据（缺口定向以网格热力为准，SR-03）'),
 ('资质状态口径', '齐全=营业执照有效且奶粉辅食类持食品经营许可；M-07食品经营许可2025-12-31过期，续证办理中'),
 ('履约口径', '拣货时长=门店接单至拣货完成均值（分钟）；>30min须承诺接入平台拣货SOP改造方可过门槛'),
 ('保证金口径', f'承诺缴纳类目保证金{GUARANTEE}；M-12拒缴并已申请分期（平台政策未批复）'),
]: ws2.append([a, b])
autowidth(ws2, [18, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_目标商家候选池台账.xlsx')); print('att02 done')

# ============ 附件03 ============
RULES = [
 ('SR-01', '清单口径', f'本清单为缺口定向招商白名单与邀约优先级清单：筛选基准日{BASE_DATE}，期次2026-Q1，城市=杭州，全集=附件02候选商家M-01~M-24共24家；定向依据=附件01网格供给缺口热力；本清单不覆盖按业态双赛道评分招商口径（另走业态评分清单）', '缺口热力定向，业态仅作字段'),
 ('SR-02', '缺口热度判定', f'供给能力=现有入驻商家数×{CAPACITY}单/店·月；缺口率=max(0,1-供给能力/月需求单量)；缺口评分=0.5×需求指数+0.5×缺口率×100；≥70高热力、40~<70中热力、<40低热力', '供给饱和网格缺口率按0计'),
 ('SR-03', '网格定向', '高热力网格内商家全部入定向候选；中热力网格内商家主营品类须命中本网格缺口品类≥1个（附件05）方入候选，否则不入围；低热力网格内商家一律不入围（即使品类对口）', '候选=高热力全量+中热力对口'),
 ('SR-04', '硬门槛核验', '四项门槛=资质（营业执照有效，经营奶粉辅食类持食品经营许可）/履约（拣货≤30min或承诺接入拣货SOP改造）/线上化（API对接或接受平台商家App）/保证金（承诺缴纳类目保证金2万元）；任一不过→淘汰，可整改项列观察清单', '门槛仅对定向候选核验'),
 ('SR-05', '排除项核验', '排除=关联主体排重（实控人主体已入驻）/平台黑名单禁入期内/竞对独家协议未到期/明确拒绝；前三类与明确拒绝→本期排除；可复评约束（独家到期）列观察清单并注明复评触发条件', '排除只对门槛通过商家核验'),
 ('SR-06', '白名单圈定', '白名单=定向候选∩硬门槛通过∩非排除；观察清单=可整改淘汰项+可复评排除项（均注明复评触发条件）；不入围=中热力不对口+低热力全量，下期随热力更新重评', '分类闭合=白名单+观察+硬性排除+不入围=24'),
 ('SR-07', '邀约优先级评分', '邀约得分=网格热力（高40/中20/低0）+品类对口（命中本网格缺口品类≥2个=30/1个=18/0个=0）+履约（拣货≤15min=20/16~30min=12/>30min承诺改造=6）+意向（有意向10/观望5/未接触3/拒绝0）；档位=≥80 A档/60~79 B档/40~59 C档/<40暂缓', '四维权重40/30/20/10'),
 ('SR-08', '清单字段与复核', f'白名单必含字段=商家编号/名称/所在网格/网格热度/业态/主营品类/对口品类数/硬门槛核验/邀约得分/邀约档位/邀约动作/责任人；邀约动作=A档本周（{A_START}~{A_END}）BD一对一上门+城市经理陪同签意向书、B档两周内（{B_DEADLINE}前）电话+资料包+到店洽谈、C档月度批量邀约（2月招商沙龙）；复核链=招商专员生成→供给运营负责人初审→城市经理终审→BD分派执行', '清单版本=2026-Q1期次'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '筛选规则'
write_title(ws, f'{BRAND} · 附件03 缺口定向筛选规则（SR-01~08 · {PERIOD}）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES:
    ws.append(list(r))
autowidth(ws, [9, 16, 100, 30]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('评分与档位速查')
ws2.append(['项目', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('评分四维', '网格热力40（高40/中20/低0）+品类对口30（≥2个=30/1个=18/0个=0）+履约20（≤15min=20/16~30=12/>30承诺改造=6）+意向10（有意向10/观望5/未接触3/拒绝0）'),
 ('档位阈值', 'A档≥80：本周一对一上门+城市经理陪同；B档60~79：两周内电话+到店洽谈；C档40~59：月度批量邀约（招商沙龙）；<40暂缓'),
 ('门槛速查', '资质/履约（≤30min或承诺改造）/线上化（API或商家App）/保证金2万元，任一不过淘汰'),
 ('排除速查', '关联主体已入驻/黑名单禁入期/竞对独家未到期/明确拒绝→本期排除'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_缺口定向筛选规则.xlsx')); print('att03 done')

# ============ 附件04 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '接触与约束台账'
write_title(ws, f'{BRAND} · 附件04 商家接触与约束台账（M-01~M-24 · 基准日{BASE_DATE}）', 6)
ws.append([])
hdr = ['商家编号', '最近接触日', '意向状态', '约束类型', '约束明细', '依据/证据']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for c in CONTACT:
    ws.append(list(c))
autowidth(ws, [9, 12, 10, 14, 44, 34]); wrap_all(ws, ws.max_row - len(CONTACT) + 1)
ws2 = wb.create_sheet('约束口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('意向口径', '有意向=明确表达入驻意愿；观望=有意向但待条件；未接触=尚未拜访；明确拒绝=拜访谢绝入驻（SR-07意向分10/5/3/0）'),
 ('约束类型', '关联主体排重（实控人主体已入驻，防重复覆盖）/平台黑名单（禁入期内不得入驻）/竞对独家协议（未到期不得邀约入驻，到期可复评）/明确拒绝（本期排除）'),
 ('本期约束命中', 'M-02关联排重（芽芽严选已入驻）、M-19黑名单至2027-08-31、M-09竞对独家至2026-09-30、M-22明确拒绝'),
 ('复评口径', '约束含时限者（竞对独家到期）列观察清单注明复评触发条件；黑名单禁入期与明确拒绝本期不复评'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_商家接触与约束台账.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '网格品类需求缺口明细'
write_title(ws, f'{BRAND} · 附件05 网格品类需求缺口明细（品类对口判定依据 · 基准日{BASE_DATE}）', 5)
ws.append([])
hdr = ['网格编号', '品类', '品类月需求单量', '是否缺口品类', '说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for g, c, d, y in GRID_CAT:
    ws.append([g, c, d, y, '现有供给未覆盖该品类需求（缺口品类）' if y == 'Y' else '现有供给可覆盖'])
autowidth(ws, [9, 14, 15, 12, 34]); wrap_all(ws, ws.max_row - len(GRID_CAT) + 1)
ws2 = wb.create_sheet('对口判定口径')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('对口判定', '商家对口品类数=主营品类（附件02）与本网格缺口品类集合交集计数；中热力网格商家交集≥1方入定向候选；评分档=≥2个计30分/1个计18分/0个计0分（SR-07）'),
 ('缺口品类集合', '; '.join(f'{g}={"+".join(sorted(v))}' for g, v in GAP_CATS.items())),
 ('边界提示', '低热力网格商家即使对口也不入围（SR-03）：M-14主营玩具早教对口G-06缺口品类，仍不入围'),
]: ws2.append([a, b])
autowidth(ws2, [16, 120]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_网格品类需求缺口明细.xlsx')); print('att05 done')

# ============ 交付物 ============
ACTION = {
 'A': f'本周{A_START}~{A_END} BD一对一上门+城市经理陪同，目标签入驻意向书',
 'B': f'两周内（{B_DEADLINE}前）电话邀约+资料包+到店洽谈',
 'C': '月度批量邀约（2月招商沙龙）'}
OWNER = {'M-01': 'BD-王磊', 'M-08': 'BD-王磊', 'M-13': 'BD-陈曦', 'M-03': 'BD-陈曦',
         'M-04': 'BD-周舟', 'M-05': 'BD-周舟', 'M-16': 'BD-赵倩', 'M-11': 'BD-赵倩'}

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清单概况'
write_title(ws, f'{BRAND} · {PERIOD}白名单与邀约优先级清单（筛选基准日{BASE_DATE} · 依据附件03 SR-01~08）', 2)
ws.append([])
for a, b in [
 ('筛选口径', '缺口定向招商：全集=附件02候选商家24家，定向依据=附件01网格供给缺口热力（缺口率=max(0,1-现有商家×800/月需求单量)，缺口评分=0.5×需求指数+0.5×缺口率×100）'),
 ('热力分布', f'高热力{len(HIGH)}格（{"/".join(HIGH)}）、中热力{len(MID)}格（{"/".join(MID)}）、低热力{len(LOW)}格（{"/".join(LOW)}）'),
 ('筛选漏斗', f'候选池24→定向候选{len(directed)}（高热力9家全入围+中热力对口6家）→硬门槛通过{len(gate_ok)}→剔除排除项后白名单{len(whitelist)}家'),
 ('白名单构成', f'A档{len(GA)}家+B档{len(GB)}家+C档{len(GC)}家={len(whitelist)}家，按邀约得分降序排列'),
 ('分类闭合', '白名单8+观察4+硬性排除3+不入围9=24（候选池全覆盖无遗漏无重复）'),
 ('网格覆盖', f'白名单覆盖{len(wl_grids)}个网格（{"/".join(wl_grids)}）；高热力网格覆盖{len(high_cov)}/4（需求单量口径{d_cov_high}/{d_high}={cov_pct}%；G-05暂无白名单商家，M-09独家到期复评可补位）'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [16, 120]); wrap_all(ws, 3)

ws = wb.create_sheet('邀约白名单')
hdr = ['商家编号', '商家名称', '所在网格', '网格热度', '业态', '主营品类', '对口品类数', '硬门槛核验', '邀约得分', '邀约档位', '邀约动作', '责任人']
ws.append(hdr); style_header(ws, 1, len(hdr))
for mid in wl_sorted:
    m = M_OF[mid]; w = WL[mid]
    ws.append([mid, m[1], m[2], GRID_INFO[m[2]]['level'], m[3], '+'.join(m[6]),
               w['match'], '通过（资质/履约/线上化/保证金四项）', w['total'], w['grade'],
               ACTION[w['grade']], OWNER[mid]])
ws.append(['合计', f'白名单{len(whitelist)}家=A档{len(GA)}+B档{len(GB)}+C档{len(GC)}；覆盖{len(wl_grids)}网格、高热力{len(high_cov)}/4', '', '', '', '', '', '', '', '', '', ''])
autowidth(ws, [9, 26, 9, 9, 10, 22, 11, 30, 10, 10, 42, 10]); wrap_all(ws, 2)

ws = wb.create_sheet('邀约优先级排序')
hdr = ['排序', '商家编号', '商家名称', '邀约得分', '档位', '得分构成（热力+对口+履约+意向）', '邀约动作与时限', '责任人']
ws.append(hdr); style_header(ws, 1, len(hdr))
for i, mid in enumerate(wl_sorted, 1):
    m = M_OF[mid]; w = WL[mid]
    ws.append([i, mid, m[1], w['total'], w['grade'],
               f"{w['heat']}+{w['s_cat']}+{w['s_ful']}+{w['s_int']}={w['total']}",
               ACTION[w['grade']], OWNER[mid]])
autowidth(ws, [7, 9, 26, 10, 8, 30, 46, 10]); wrap_all(ws, 2)

ws = wb.create_sheet('观察与排除说明')
hdr = ['类别', '商家编号', '商家名称', '所在网格', '事由/约束', '复评触发条件']
ws.append(hdr); style_header(ws, 1, len(hdr))
for mid, cond in OBSERVE.items():
    m = M_OF[mid]
    ws.append(['观察清单（可复评）', mid, m[1], m[2],
               gate_bad.get(mid) or excl_review.get(mid), cond])
for mid, why in excl_hard.items():
    m = M_OF[mid]
    ws.append(['硬性排除（本期不复评）', mid, m[1], m[2], why, '—'])
for mid in sorted(not_in):
    m = M_OF[mid]
    lv = GRID_INFO[m[2]]['level']
    ws.append(['不入围', mid, m[1], m[2],
               '中热力网格主营品类不对口本网格缺口品类' if lv == '中' else '低热力网格一律不入围（即使品类对口）',
               '下期随热力更新重评'])
autowidth(ws, [22, 9, 26, 9, 52, 40]); wrap_all(ws, 2)

ws = wb.create_sheet('口径与复核说明')
hdr = ['说明项', '内容']
ws.append(hdr); style_header(ws, 1, len(hdr))
for a, b in [
 ('口径复算', f'全集24家=白名单8+观察4+硬性排除3+不入围9；定向候选15=高热力9+中热力对口6；门槛通过12；漏斗24→15→12→8；全部可由附件01~05按SR-01~08复算'),
 ('评分口径', '邀约得分=热力40（高40/中20/低0）+对口30（≥2=30/1=18/0=0）+履约20（≤15min=20/16~30=12/>30承诺=6）+意向10（有意向10/观望5/未接触3/拒绝0）；档位≥80A/60~79B/40~59C/<40暂缓'),
 ('邀约动作', f'A档=本周{A_START}~{A_END}BD一对一上门+城市经理陪同签意向书；B档=两周内{B_DEADLINE}前电话+资料包+到店洽谈；C档=月度批量邀约（2月招商沙龙）'),
 ('复核链', '招商专员生成清单→供给运营负责人初审→城市经理终审→BD分派执行；复核记录随期次2026-Q1归档'),
 ('口径边界', '本清单以网格供给缺口热力为定向锚点，与「按母婴连锁/精品店双赛道评分」招商筛选口径不同；业态仅作白名单字段不作定向依据'),
]: ws.append([a, b])
autowidth(ws, [14, 120]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '2026年Q1缺口定向招商白名单与邀约优先级清单.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
 ('base_date', str(BASE_DATE)), ('period', PERIOD), ('capacity_per_store', CAPACITY),
 ('grids', OrderedDict([('total', 12), ('high', HIGH), ('mid', MID), ('low', LOW),
                        ('scores', {g: GRID_INFO[g]['score'] for g in GRID_INFO})])),
 ('merchants_n', len(MERCHANTS)),
 ('funnel', OrderedDict([('pool', 24), ('directed', len(directed)),
                         ('directed_high', 9), ('directed_mid_match', 6),
                         ('gate_ok', len(gate_ok)), ('whitelist', len(whitelist))])),
 ('gate_fail', gate_bad),
 ('exclusions', OrderedDict([('hard', excl_hard), ('review', excl_review)])),
 ('observe', OBSERVE),
 ('not_in', OrderedDict([('mid_unmatched', sorted(out_mid)), ('low', sorted(out_low)), ('total', len(not_in))])),
 ('whitelist', OrderedDict([('members', wl_sorted),
                            ('scores', {k: WL[k]['total'] for k in wl_sorted}),
                            ('score_parts', {k: [WL[k]['heat'], WL[k]['s_cat'], WL[k]['s_ful'], WL[k]['s_int']] for k in wl_sorted}),
                            ('grade_A', GA), ('grade_B', GB), ('grade_C', GC)])),
 ('coverage', OrderedDict([('wl_grids', wl_grids), ('grid_n', len(wl_grids)),
                           ('high_cov', f'{len(high_cov)}/4'),
                           ('high_demand_cov', f'{d_cov_high}/{d_high}={cov_pct}%'),
                           ('total_demand', d_total)])),
 ('action_windows', OrderedDict([('A', f'{A_START}~{A_END}'), ('B', B_DEADLINE), ('C', '2月招商沙龙')])),
 ('closure', '白名单8+观察4+硬性排除3+不入围9=24'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
