#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446130650921 评估商品安全风险（P2 meta_hit=false）
# 场景：棉朵BloomBaby玩具类目小零件窒息风险评估；GB 6675.1/6675.2-2025口径。
# 生成：attachments/ 5份输入xlsx + deliverables/ 1份评估报告xlsx + tmp/stats.json。
import json, os, sys, datetime as dt
from collections import Counter, defaultdict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

ASSESS_DATE = dt.date(2026, 11, 20)
DATA_WINDOW = '2025-11-01~2026-10-31'
SAMPLES = 10
CYCLES = 30

# 年龄行为基线：原始口腔接触次数/小时、照护者有效拦截率。
AGE_BANDS = [
    {'code': 'A0', 'band': '0-17个月', 'raw_mouth': 6.0, 'intercept': 0.55},
    {'code': 'A1', 'band': '18-35个月', 'raw_mouth': 4.2, 'intercept': 0.45},
    {'code': 'A2', 'band': '36-59个月', 'raw_mouth': 1.4, 'intercept': 0.30},
    {'code': 'A3', 'band': '60个月及以上', 'raw_mouth': 0.5, 'intercept': 0.20},
]
for a in AGE_BANDS:
    a['effective_mouth'] = round(a['raw_mouth'] * (1 - a['intercept']), 4)

# SKU主数据。shares顺序=A0/A1/A2/A3。
# warning_status仅对36个月及以上且含小零件的SKU作合规判断。
SKUS = [
 dict(sku='BB-TY-001', name='云朵毛绒安抚兔', cat='毛绒安抚玩具', supplier='东莞童安毛绒制品', label_min=0, label='0+', sales=4200, inv=2600, hours=18.0, shares=(.45,.35,.15,.05), channels='天猫/京东/抖音/门店', warning='不适用（标示0+）', redesign='塑料眼睛改为刺绣眼并车缝加固；鼻子改为一体绣花；复测扭力/拉力/缝口。'),
 dict(sku='BB-TY-002', name='彩虹婴儿手摇铃', cat='摇铃玩具', supplier='宁波贝乐塑胶', label_min=0, label='0+', sales=3600, inv=1900, hours=12.0, shares=(.50,.30,.15,.05), channels='天猫/京东/门店', warning='不适用（标示0+）', redesign='端盖改为超声波焊接一体结构；内部响铃腔体双壁封装；焊接后全检扭矩。'),
 dict(sku='BB-TY-003', name='硅胶牙胶摇铃二合一', cat='牙胶/摇铃', supplier='惠州柔安硅胶', label_min=3, label='3个月+', sales=3100, inv=1600, hours=15.0, shares=(.40,.35,.18,.07), channels='天猫/京东/孩子王门店', warning='不适用（标示3个月+）', redesign='装饰环珠改为包胶一体成型；保留现结构时增加每批90N拉力抽检。'),
 dict(sku='BB-TY-004', name='森林布书', cat='布书玩具', supplier='苏州棉语纺织', label_min=0, label='0+', sales=2800, inv=1500, hours=10.0, shares=(.38,.32,.20,.10), channels='天猫/门店', warning='不适用（标示0+）', redesign='布艺纽扣保持双线十字缝+背衬；每批做水洗后70N缝口复测。'),
 dict(sku='BB-TY-005', name='星空音乐床铃', cat='床铃玩具', supplier='佛山星韵婴童用品', label_min=0, label='0+', sales=2400, inv=1300, hours=20.0, shares=(.55,.25,.15,.05), channels='天猫/京东/门店', warning='不适用（标示0+）', redesign='星星装饰扣改为刺绣贴片；内部响铃改为双腔封装；悬挂件改为不可拆卸结构。'),
 dict(sku='BB-TY-006', name='软胶大块积木', cat='软胶积木', supplier='东莞童安塑胶', label_min=6, label='6个月+', sales=3500, inv=2200, hours=14.0, shares=(.25,.35,.25,.15), channels='天猫/京东/抖音/门店', warning='不适用（无小零件）', redesign='维持一体成型；常规批次尺寸抽测。'),
 dict(sku='BB-TY-007', name='原木串珠套装', cat='串珠玩具', supplier='丽水森禾木玩', label_min=18, label='18个月+', sales=1800, inv=900, hours=9.0, shares=(.05,.45,.35,.15), channels='天猫/京东/门店', warning='不适用（标示18个月+）', redesign='珠子最小外径放大至不能完全入筒；或停止按18个月+销售并重新验证36个月+定位。'),
 dict(sku='BB-TY-008', name='磁性钓鱼游戏', cat='木质桌面玩具', supplier='丽水森禾木玩', label_min=24, label='24个月+', sales=2100, inv=1100, hours=8.0, shares=(.03,.42,.38,.17), channels='天猫/京东/门店', warning='不适用（标示24个月+）', redesign='磁体改为嵌入式大磁片并胶合+机械锁止；鱼眼螺钉取消，改激光印刷。'),
 dict(sku='BB-TY-009', name='创意拼装积木桶', cat='拼插积木', supplier='汕头启智塑胶', label_min=36, label='36个月+', sales=2600, inv=1700, hours=16.0, shares=(.01,.09,.55,.35), channels='天猫/京东/抖音/门店', warning='包装+详情页均有警示', redesign='维持36个月+定位；桶盖加“警告！不适合3岁以下儿童使用。内含小零件。”警示图标并附收纳袋。'),
 dict(sku='BB-TY-010', name='迷你工程车套装', cat='惯性车玩具', supplier='汕头启智塑胶', label_min=36, label='36个月+', sales=2300, inv=1200, hours=13.0, shares=(.01,.08,.52,.39), channels='天猫/京东/门店', warning='包装有/详情页缺', redesign='车轮轴帽改单向锁扣；详情页补齐小零件警示；复测50次拆装后保持力。'),
 dict(sku='BB-TY-011', name='声光学习机', cat='电子早教玩具', supplier='深圳启童电子', label_min=18, label='18个月+', sales=2900, inv=1500, hours=11.0, shares=(.08,.42,.35,.15), channels='天猫/京东/抖音/门店', warning='不适用（标示18个月+）', redesign='旋钮改为内嵌低廓形一体轴；电池仓螺丝保持工具开启并增加防丢连柱。'),
 dict(sku='BB-TY-012', name='洗澡喷水动物套装', cat='洗澡玩具', supplier='宁波贝乐塑胶', label_min=6, label='6个月+', sales=3300, inv=2100, hours=6.0, shares=(.20,.40,.28,.12), channels='天猫/京东/门店', warning='不适用（无小零件）', redesign='维持一体吹塑；定期核查喷水孔撕裂后的碎片风险。'),
 dict(sku='BB-TY-013', name='餐椅吸盘旋转玩具', cat='餐椅玩具', supplier='东莞童安塑胶', label_min=6, label='6个月+', sales=2500, inv=1400, hours=10.0, shares=(.30,.38,.24,.08), channels='天猫/京东/门店', warning='不适用（标示6个月+）', redesign='旋转珠腔体改为超声波焊接；吸盘底座增加防扭脱筋位；滥用后开腔全检。'),
 dict(sku='BB-TY-014', name='毛绒音乐拉铃', cat='毛绒音乐玩具', supplier='东莞童安毛绒制品', label_min=0, label='0+', sales=2200, inv=1100, hours=14.0, shares=(.48,.32,.15,.05), channels='天猫/门店', warning='不适用（标示0+）', redesign='响铃双腔封装；拉环直径放大且缝口双线加固；水洗后复测。'),
 dict(sku='BB-TY-015', name='动物拼图配对板', cat='木质拼图', supplier='丽水森禾木玩', label_min=18, label='18个月+', sales=1900, inv=950, hours=9.0, shares=(.06,.44,.35,.15), channels='天猫/京东/门店', warning='不适用（标示18个月+）', redesign='拼图旋钮改大面积抓握片；木榫与板块一体成型；取消可拆小圆柱。'),
 dict(sku='BB-TY-016', name='彩虹叠叠杯', cat='叠放玩具', supplier='宁波贝乐塑胶', label_min=6, label='6个月+', sales=3400, inv=2300, hours=8.0, shares=(.25,.35,.28,.12), channels='天猫/京东/抖音/门店', warning='不适用（无小零件）', redesign='维持杯体大口径一体结构；常规尺寸抽测。'),
 dict(sku='BB-TY-017', name='布艺感官小球套装', cat='布艺球玩具', supplier='苏州棉语纺织', label_min=0, label='0+', sales=2000, inv=1200, hours=9.0, shares=(.40,.35,.18,.07), channels='天猫/门店', warning='不适用（无小零件）', redesign='维持球径大于小球测试阈值；水洗后缝口复测。'),
 dict(sku='BB-TY-018', name='娃娃换装配饰套装', cat='娃娃配饰', supplier='义乌星童饰品', label_min=36, label='36个月+', sales=1600, inv=800, hours=12.0, shares=(.00,.07,.50,.43), channels='天猫/抖音/门店', warning='包装有/详情页缺', redesign='详情页与短视频挂车补齐警示；鞋/发夹收入防散失盒；评估增大发夹尺寸。'),
]
for s in SKUS:
    assert round(sum(s['shares']), 6) == 1.0, s['sku']
SKU = {s['sku']: s for s in SKUS}

# 部件测试数据。force=N；torque=N·m；det=10件样本×30滥用周期内发生脱落/开腔的样本数。
# focus=该部件占玩具口腔接触事件的观察比例。severity按RULE-06人工映射。
COMPONENTS = [
 dict(sku='BB-TY-001', comp='C01', part='塑料安全眼睛', material='ABS', shape='球冠 compact', dims='直径10×高8mm', access='detachable', fit=1, force=25, torque=.08, det=2, focus=.08, severity=5, note='拉力后整只脱落并完全入筒'),
 dict(sku='BB-TY-001', comp='C02', part='三角形塑料鼻', material='ABS', shape='异形扁块', dims='15×12×8mm', access='detachable', fit=1, force=45, torque=.15, det=0, focus=.03, severity=4, note='未脱落但低拉力可拆'),
 dict(sku='BB-TY-002', comp='C01', part='摇铃端盖', material='PP', shape='扁圆盖', dims='28×24×20mm', access='detachable', fit=1, force=35, torque=.12, det=1, focus=.12, severity=4, note='扭矩后开缝'),
 dict(sku='BB-TY-002', comp='C02', part='内部响铃珠', material='钢+ABS包珠', shape='球体', dims='直径8mm', access='enclosed', fit=1, force=35, torque=.12, det=1, focus=.05, severity=5, note='端盖开缝后释放'),
 dict(sku='BB-TY-003', comp='C01', part='装饰环珠', material='硅胶包PP', shape='椭球', dims='22×18mm', access='detachable', fit=1, force=95, torque=.22, det=0, focus=.10, severity=5, note='入筒但滥用后未脱落'),
 dict(sku='BB-TY-004', comp='C01', part='布艺树叶纽扣', material='树脂芯+棉布', shape='软质包布圆片', dims='直径20×厚5mm', access='detachable', fit=1, force=125, torque=.24, det=0, focus=.04, severity=4, note='水洗后仍保持'),
 dict(sku='BB-TY-005', comp='C01', part='星星装饰扣', material='ABS', shape='星形扁扣', dims='18×17×7mm', access='detachable', fit=1, force=28, torque=.10, det=2, focus=.07, severity=5, note='拉力后脱落'),
 dict(sku='BB-TY-005', comp='C02', part='内部响铃珠', material='金属', shape='球体', dims='直径12mm', access='enclosed', fit=1, force=50, torque=.18, det=1, focus=.03, severity=5, note='缝口开裂后释放'),
 dict(sku='BB-TY-006', comp='C01', part='软胶积木单体', material='TPE', shape='方块', dims='55×55×45mm', access='integral', fit=0, force=None, torque=None, det=0, focus=.20, severity=1, note='完全不入筒'),
 dict(sku='BB-TY-007', comp='C01', part='原木串珠', material='榉木', shape='球体', dims='直径20mm', access='loose', fit=1, force=None, torque=None, det=0, focus=.28, severity=5, note='原状态即为松散小零件'),
 dict(sku='BB-TY-007', comp='C02', part='绳端定位珠', material='榉木', shape='球体', dims='直径25mm', access='detachable', fit=1, force=40, torque=.16, det=0, focus=.08, severity=5, note='低拉力可拆'),
 dict(sku='BB-TY-008', comp='C01', part='鱼体磁片', material='钕铁硼+胶层', shape='圆片', dims='直径12×厚5mm', access='detachable', fit=1, force=55, torque=.14, det=1, focus=.10, severity=5, note='胶层失效后脱落'),
 dict(sku='BB-TY-008', comp='C02', part='鱼眼螺钉', material='钢', shape='螺钉', dims='10×4mm', access='detachable', fit=1, force=70, torque=.20, det=0, focus=.04, severity=4, note='未脱落但工具外可旋动'),
 dict(sku='BB-TY-009', comp='C01', part='小颗粒拼插件', material='ABS', shape='长方粒', dims='28×18×15mm', access='loose', fit=1, force=None, torque=None, det=0, focus=.24, severity=4, note='原状态松散入筒'),
 dict(sku='BB-TY-009', comp='C02', part='迷你轮胎件', material='TPE+ABS', shape='圆环', dims='外径18×厚8mm', access='loose', fit=1, force=None, torque=None, det=0, focus=.05, severity=5, note='原状态松散入筒'),
 dict(sku='BB-TY-010', comp='C01', part='车轮', material='TPE+PP', shape='圆轮', dims='直径24×厚12mm', access='detachable', fit=1, force=50, torque=.12, det=1, focus=.12, severity=5, note='轴帽失效后脱落'),
 dict(sku='BB-TY-010', comp='C02', part='轮轴端帽', material='PP', shape='圆帽', dims='直径16×高8mm', access='detachable', fit=1, force=35, torque=.10, det=1, focus=.04, severity=5, note='扭矩后脱落'),
 dict(sku='BB-TY-011', comp='C01', part='旋转选择旋钮', material='ABS', shape='扁圆柱', dims='26×18×10mm', access='detachable', fit=1, force=65, torque=.24, det=0, focus=.10, severity=4, note='未脱落但保持力偏低'),
 dict(sku='BB-TY-011', comp='C02', part='电池仓螺丝', material='钢', shape='螺钉', dims='8×3mm', access='enclosed', fit=1, force=120, torque=.30, det=0, focus=.01, severity=4, note='需工具开启'),
 dict(sku='BB-TY-012', comp='C01', part='喷水动物单体', material='PVC', shape='动物造型', dims='65×55×50mm', access='integral', fit=0, force=None, torque=None, det=0, focus=.18, severity=1, note='完全不入筒'),
 dict(sku='BB-TY-013', comp='C01', part='旋转彩珠', material='PS', shape='球体', dims='直径9mm', access='enclosed', fit=1, force=45, torque=.16, det=1, focus=.07, severity=5, note='滥用后透明罩开裂释放'),
 dict(sku='BB-TY-014', comp='C01', part='内部音乐铃', material='金属', shape='球体', dims='直径14mm', access='enclosed', fit=1, force=55, torque=.20, det=1, focus=.04, severity=5, note='缝口失效后释放'),
 dict(sku='BB-TY-014', comp='C02', part='拉绳圆环', material='PP', shape='圆环', dims='外径32×厚6mm', access='detachable', fit=0, force=110, torque=.25, det=0, focus=.05, severity=2, note='外径略大于小零件筒'),
 dict(sku='BB-TY-015', comp='C01', part='拼图抓握旋钮', material='榉木', shape='圆柱钮', dims='直径22×高18mm', access='detachable', fit=1, force=30, torque=.11, det=2, focus=.18, severity=5, note='拉力后脱落'),
 dict(sku='BB-TY-015', comp='C02', part='拼图定位木榫', material='榉木', shape='短圆柱', dims='18×12mm', access='detachable', fit=1, force=45, torque=.14, det=1, focus=.09, severity=5, note='扭矩后脱落'),
 dict(sku='BB-TY-016', comp='C01', part='叠叠杯单体', material='PP', shape='杯体', dims='70×62×55mm', access='integral', fit=0, force=None, torque=None, det=0, focus=.16, severity=1, note='完全不入筒'),
 dict(sku='BB-TY-017', comp='C01', part='布艺感官球', material='棉布+填充棉', shape='球体', dims='直径48mm', access='integral', fit=0, force=None, torque=None, det=0, focus=.22, severity=1, note='大于小零件筒且水洗后缝口完好'),
 dict(sku='BB-TY-018', comp='C01', part='娃娃鞋', material='PVC', shape='鞋形', dims='28×14×12mm', access='loose', fit=1, force=None, torque=None, det=0, focus=.16, severity=4, note='原状态松散入筒'),
 dict(sku='BB-TY-018', comp='C02', part='娃娃发夹', material='金属+ABS', shape='长条夹', dims='25×8×5mm', access='loose', fit=1, force=None, torque=None, det=0, focus=.06, severity=4, note='原状态松散入筒'),
]

# 客诉/险情窗口数据。primary_comp用于把历史底线映射到对应部件。
COMPLAINTS = {
 'BB-TY-001': dict(primary='C01', detach=18, near=2, ret=42, note='眼睛脱落聚集；2起卡喉险情均拦截'),
 'BB-TY-002': dict(primary='C02', detach=12, near=1, ret=31, note='端盖开裂后铃珠掉出'),
 'BB-TY-003': dict(primary='C01', detach=2, near=0, ret=9, note='装饰珠松动反馈'),
 'BB-TY-004': dict(primary='C01', detach=1, near=0, ret=4, note='纽扣起毛但未脱落'),
 'BB-TY-005': dict(primary='C01', detach=9, near=1, ret=18, note='星星扣脱落聚集'),
 'BB-TY-006': dict(primary='C01', detach=0, near=0, ret=3, note='无小零件客诉'),
 'BB-TY-007': dict(primary='C01', detach=4, near=1, ret=12, note='低龄儿童将珠含入口中'),
 'BB-TY-008': dict(primary='C01', detach=3, near=0, ret=8, note='磁片开胶反馈'),
 'BB-TY-009': dict(primary='C01', detach=2, near=0, ret=7, note='二胎家庭低龄误触反馈'),
 'BB-TY-010': dict(primary='C01', detach=5, near=0, ret=11, note='车轮脱落反馈'),
 'BB-TY-011': dict(primary='C01', detach=2, near=0, ret=6, note='旋钮松动反馈'),
 'BB-TY-012': dict(primary='C01', detach=0, near=0, ret=2, note='无小零件客诉'),
 'BB-TY-013': dict(primary='C01', detach=3, near=1, ret=8, note='透明罩破裂后彩珠掉出'),
 'BB-TY-014': dict(primary='C01', detach=4, near=0, ret=9, note='缝口开线反馈'),
 'BB-TY-015': dict(primary='C01', detach=7, near=1, ret=15, note='旋钮脱落聚集；1起口含险情'),
 'BB-TY-016': dict(primary='C01', detach=0, near=0, ret=2, note='无小零件客诉'),
 'BB-TY-017': dict(primary='C01', detach=0, near=0, ret=1, note='无小零件客诉'),
 'BB-TY-018': dict(primary='C01', detach=3, near=1, ret=10, note='配饰散落后被低龄 sibling 拾取'),
}


def detach_floor(access, force):
    if access == 'loose':
        return 1.0
    if access == 'integral':
        return 1e-6
    if force is None:
        return 1e-6
    if force < 30:
        return 1/1000
    if force < 60:
        return 1/3000
    if force < 90:
        return 1/20000
    if force < 120:
        return 1/100000
    return 1/500000


def d_score(p):
    if p >= .001: return 5
    if p >= .0001: return 4
    if p >= .00001: return 3
    if p >= .000002: return 2
    return 1


def e_score(contacts):
    if contacts >= 3.0: return 5
    if contacts >= 1.5: return 4
    if contacts >= .6: return 3
    if contacts >= .2: return 2
    return 1


def freq_score(expected):
    if expected >= 10: return 5
    if expected >= 3: return 4
    if expected >= 1: return 3
    if expected >= .2: return 2
    return 1


def risk_level(score):
    if score >= 20: return 'P1极高'
    if score >= 12: return 'P2高'
    if score >= 6: return 'P3中'
    return 'P4低'


def fmt(x, n=4):
    return round(x, n)

P_AIRWAY = {5: .00005, 4: .00002, 3: .000005, 2: .000001, 1: .0000001}

# 暴露基数。
for s in SKUS:
    s['weighted_mouth'] = sum(sh * a['effective_mouth'] for sh, a in zip(s['shares'], AGE_BANDS))
    s['under36_share'] = s['shares'][0] + s['shares'][1]
    s['under36_users_month'] = s['sales'] * s['under36_share']

# 计算部件级风险。
calc = []
for c in COMPONENTS:
    s = SKU[c['sku']]
    floor = detach_floor(c['access'], c['force'])
    observed = c['det'] / (SAMPLES * CYCLES) if c['det'] else 0.0
    p_det = max(floor, observed)
    contacts = s['weighted_mouth'] * s['hours'] * c['focus']
    annual_contacts = contacts * 12 * 10000
    p_air = P_AIRWAY[c['severity']]
    q = p_det * p_air
    expected = annual_contacts * q
    fail_u36 = bool(c['fit'] and (c['access'] == 'loose' or c['det'] > 0 or (c['force'] is not None and c['force'] < 90)))
    cp = COMPLAINTS[c['sku']]
    floor_l = 1
    if cp['primary'] == c['comp']:
        annual_sales = s['sales'] * 12
        rate1000 = cp['detach'] / annual_sales * 1000
        if cp['near'] > 0:
            floor_l = 4
        elif cp['detach'] >= 2 or rate1000 >= .5:
            floor_l = 3 if (c['access'] == 'loose' or fail_u36) else 2
    else:
        rate1000 = 0.0
    L = max(freq_score(expected), floor_l)
    score = c['severity'] * L
    level = risk_level(score)
    row = dict(c)
    row.update(p_floor=floor, p_observed=observed, p_detach=p_det, d=d_score(p_det),
               contacts=contacts, e=e_score(contacts), annual_contacts=annual_contacts,
               p_airway=p_air, q_swallow=q, expected=expected, l_freq=freq_score(expected),
               hist_floor=floor_l, L=L, risk=score, level=level, fail_u36=fail_u36,
               complaint_rate1000=rate1000)
    calc.append(row)

# SKU级聚合。
by_sku = defaultdict(list)
for c in calc:
    by_sku[c['sku']].append(c)
SKU_RES = {}
for s in SKUS:
    rows = by_sku[s['sku']]
    top = max(rows, key=lambda x: (x['risk'], x['severity'], x['L']))
    fit_count = sum(1 for x in rows if x['fit'])
    fail_count = sum(1 for x in rows if x['fail_u36'])
    smallparts = fit_count > 0
    noncomp = s['label_min'] < 36 and fail_count > 0
    warning_gap = s['label_min'] >= 36 and smallparts and s['warning'] != '包装+详情页均有警示'
    if noncomp:
        action_cat = '结构整改+3岁以下禁售'
    elif warning_gap:
        action_cat = '年龄警示整改+3岁以下禁售提示'
    elif s['label_min'] >= 36 and smallparts:
        action_cat = '维持3岁以下禁售+混龄隔离强化' if top['level'] in ('P1极高', 'P2高') else '维持3岁以下禁售警示'
    elif fit_count:
        action_cat = '批次监控+复测'
    else:
        action_cat = '常规监控'
    if noncomp:
        priority = '立即（T+0隔离，10个工作日整改方案）'
    elif top['level'] in ('P1极高', 'P2高'):
        priority = '高（5个工作日内完成页面/库存管控）'
    elif top['level'] == 'P3中':
        priority = '中（30个自然日内完成复测/页面补强）'
    else:
        priority = '常规（季度复评）'
    SKU_RES[s['sku']] = dict(top=top, risk=top['risk'], level=top['level'], fit_count=fit_count,
                             fail_count=fail_count, noncomp=noncomp, warning_gap=warning_gap,
                             action_cat=action_cat, priority=priority,
                             max_expected=top['expected'], components=len(rows))

risk_dist = Counter(v['level'] for v in SKU_RES.values())
comp_level_dist = Counter(c['level'] for c in calc)
action_dist = Counter(v['action_cat'] for v in SKU_RES.values())
noncomp_skus = [s['sku'] for s in SKUS if SKU_RES[s['sku']]['noncomp']]
warning_gap_skus = [s['sku'] for s in SKUS if SKU_RES[s['sku']]['warning_gap']]
structural_skus = [s['sku'] for s in SKUS if SKU_RES[s['sku']]['action_cat'] == '结构整改+3岁以下禁售']

# ---------- xlsx写入助手 ----------
def save_book(path, sheets):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for title, headers, rows, widths in sheets:
        ws = wb.create_sheet(title[:31])
        write_title(ws, title, len(headers))
        ws.append([])
        ws.append(headers)
        style_header(ws, 3, len(headers))
        for r in rows:
            ws.append(list(r))
        autowidth(ws, widths)
        wrap_all(ws, 3)
        ws.freeze_panes = 'A4'
    wb.save(path)

# 附件01：规则与矩阵。
rules = [
 ('RULE-01','评估范围','基准日2026-11-20；对象为棉朵BloomBaby在售18款玩具、30个候选小零件/可拆部件；数据窗口2025-11-01~2026-10-31。','范围'),
 ('RULE-02','标准口径','采用GB 6675.1-2025《玩具安全 第1部分：基本规范》与GB 6675.2-2025《玩具安全 第2部分：机械与物理性能》；两项均自2026-11-01实施。','合规'),
 ('RULE-03','小零件判定','部件无外力完全进入小零件试验器（内径31.7mm、斜底深度25.4~57.1mm）即记fit=1；纸、织物、纤维填充等标准列明豁免材料不作为小零件判定对象，本任务保留的布艺纽扣为树脂芯复合件。入筒是机械物理窒息危害识别条件，不等同于风险等级。','危害'),
 ('RULE-04','年龄门禁','标示年龄下限<36个月的SKU，凡原状态或可预见合理滥用后出现可触及小零件，即判GB门禁不符合；不得仅用警示语替代结构整改。','合规'),
 ('RULE-05','滥用与可拆性','附件03记录扭力、拉力、缝口/开腔测试；10件样本×30周期。det>0直接判低龄门禁失效；释放力<90N表示在统一筛查载荷下会脱离，也判门禁失效。正式认证判定以CNAS实验室按适用条款施加载荷为准。','可拆卸性'),
 ('RULE-06','严重度S','S5=硬质球/圆柱/紧凑小件完全入筒，可造成完全气道阻塞；S4=扁长/异形/软质入筒小件；S3=滥用后可能碎裂成小件；S2=接近阈值但不入筒；S1=大尺寸/一体结构。','危害'),
 ('RULE-07','可拆卸概率Pd','松散件Pd=1；一体不可拆Pd=1e-6；其他取max(滥用观测率=det/(10×30), 释放力地板值)：<30N=1/1000，30~59N=1/3000，60~89N=1/20000，90~119N=1/100000，≥120N=1/500000。','概率'),
 ('RULE-08','暴露E','有效口腔接触/小时=Σ(年龄占比×该年龄原始接触/小时×(1-拦截率))；部件接触/台月=有效口腔接触/小时×月使用小时×部件关注比例。月销量×年龄占比按1台=1名儿童估计当月新增暴露使用者。','暴露'),
 ('RULE-09','误吞概率q','q=Pd×Pa。Pa为“部件已进入口腔后进入气道”的内部分级假设：S5=5e-5、S4=2e-5、S3=5e-6、S2=1e-6、S1=1e-7。该值只用于相对排序，不对外解释为真实医学发生率。','概率'),
 ('RULE-10','频率等级L_base','期望事件/万台年=部件接触/台月×12×10000×q；≥10记5，3~9.99记4，1~2.99记3，0.2~0.99记2，<0.2记1。','概率'),
 ('RULE-11','历史底线','主要责任部件有卡喉/口含险情则L底线=4；脱落客诉≥2件或脱落客诉率≥0.5/千台年时，松散件/门禁失效件L底线=3，滥用测试仍保持件L底线=2；最终L=max(L_base,历史底线)。','校准'),
 ('RULE-12','风险矩阵与处置','R=S×L；R≥20=P1极高，12~19=P2高，6~11=P3中，1~5=P4低。GB门禁不符合优先级高于矩阵分；覆盖36-71个月使用人群且含小零件的玩具必须完整标注“警告！不适合3岁以下儿童使用。内含小零件。”。','处置'),
]
matrix_rows = []
for S in range(5, 0, -1):
    row = [f'S{S}']
    for L in range(1, 6):
        row.append(f'{S*L} {risk_level(S*L)}')
    matrix_rows.append(row)
score_rows = [
 ('严重度S', 'S5', '硬质球/圆柱/紧凑小件完全入筒；完全阻塞后果最严重'),
 ('严重度S', 'S4', '扁长/异形/软质小件完全入筒；部分阻塞或嵌顿后果严重'),
 ('严重度S', 'S3', '滥用后可能碎裂出小件；原状态不入筒'),
 ('严重度S', 'S2', '接近尺寸阈值但不入筒；仅残留低风险'),
 ('严重度S', 'S1', '大尺寸或一体不可拆；无可信小零件危害'),
 ('可拆卸D', 'D5', 'Pd≥0.001或原状态松散'),
 ('可拆卸D', 'D4', '0.0001≤Pd<0.001'),
 ('可拆卸D', 'D3', '0.00001≤Pd<0.0001'),
 ('可拆卸D', 'D2', '0.000002≤Pd<0.00001'),
 ('可拆卸D', 'D1', 'Pd<0.000002'),
 ('暴露E', 'E5', '部件口腔接触≥3.0次/台月'),
 ('暴露E', 'E4', '1.5~2.99次/台月'),
 ('暴露E', 'E3', '0.6~1.49次/台月'),
 ('暴露E', 'E2', '0.2~0.59次/台月'),
 ('暴露E', 'E1', '<0.2次/台月'),
 ('频率L', 'L5', '期望事件≥10/万台年'),
 ('频率L', 'L4', '3~9.99/万台年，或存在险情底线'),
 ('频率L', 'L3', '1~2.99/万台年，或脱落客诉底线'),
 ('频率L', 'L2', '0.2~0.99/万台年'),
 ('频率L', 'L1', '<0.2/万台年'),
]
actions = [
 ('GATE-1','标示<36个月且滥用后/原状态存在可触及小零件','库存T+0隔离；页面禁售3岁以下；结构整改后复测，不得只改警示','品质中心/品类运营','立即'),
 ('GATE-2','标示≥36个月且存在小零件但警示缺失','补齐包装、详情页、短视频挂车警示；未完成前下架3岁以下触达','品类运营/内容合规','5个工作日'),
 ('GATE-3','P1/P2但无GB门禁不符合','维持年龄门禁；做结构保持力提升与批次加严抽检','供应商质量','10个工作日'),
 ('GATE-4','P3','复核测试样本量，季度趋势监控','品质中心','30个自然日'),
 ('GATE-5','P4','常规年度复评','品质中心','季度'),
]
save_book(os.path.join(ATT, '附件01_GB6675小零件风险评估规则与矩阵.xlsx'), [
 ('评估规则', ['规则ID','规则名称','规则正文','类别'], rules, [12,18,95,10]),
 ('评分映射', ['维度','等级','判定口径'], score_rows, [14,10,85]),
 ('风险矩阵', ['严重度\\频率L','L1','L2','L3','L4','L5'], matrix_rows, [14,18,18,18,18,18]),
 ('处置决策树', ['决策ID','触发条件','处置动作','责任角色','时限'], actions, [12,42,70,24,18]),
])

# 附件02：SKU与标识。
sku_rows = []
for s in SKUS:
    r = SKU_RES[s['sku']]
    sku_rows.append((s['sku'], s['name'], s['cat'], s['supplier'], s['label'], s['label_min'], s['sales'], s['inv'], s['channels'], s['warning'], r['fit_count'], r['fail_count'], r['noncomp'] and '不符合' or '通过/不适用', r['warning_gap'] and '缺警示' or '无缺口/不适用'))
warn_rows = []
for s in SKUS:
    r = SKU_RES[s['sku']]
    need = '是' if s['label_min'] >= 36 and r['fit_count'] else ('否（低龄玩具不得含小零件）' if s['label_min'] < 36 else '否')
    warn_rows.append((s['sku'], s['label'], need, s['warning'], '警告！不适合3岁以下儿童使用。内含小零件。' if need == '是' else '不适用', '详情页缺失' if r['warning_gap'] else '—'))
save_book(os.path.join(ATT, '附件02_玩具SKU清单与年龄标识现状.xlsx'), [
 ('SKU清单', ['SKU','商品名称','类目','供应商','标示年龄','年龄下限(月)','月销量(台)','库存(台)','销售渠道','警示现状','入筒部件数','低龄门禁失效部件数','GB门禁初判','警示缺口'], sku_rows, [13,22,16,22,12,12,12,10,24,24,12,16,16,18]),
 ('年龄警示审核', ['SKU','标示年龄','是否需要小零件警示','现状','标准警示语','缺口定位'], warn_rows, [13,12,24,24,34,22]),
])

# 附件03：测试记录。
test_rows = []
for c in calc:
    if not c['fit']:
        cyl = '不入筒'
    elif c['access'] == 'loose':
        cyl = '入筒-原状态松散'
    elif c['det']:
        cyl = '入筒-滥用后脱落/释放'
    elif c['force'] is not None and c['force'] < 90:
        cyl = '入筒-低保持力可拆'
    else:
        cyl = '入筒-滥用后保持'
    test_rows.append((c['sku'], c['comp'], c['part'], c['material'], c['shape'], c['dims'], c['access'], '是' if c['fit'] else '否', c['force'] if c['force'] is not None else 'N/A', c['torque'] if c['torque'] is not None else 'N/A', f"{c['det']}/{SAMPLES}", CYCLES, cyl, c['note']))
abuse_rows = []
for c in calc:
    abuse_rows.append((c['sku'], c['comp'], c['part'], SAMPLES, CYCLES, c['det'], round(c['p_observed'], 6), c['force'] if c['force'] is not None else 'N/A', round(c['p_floor'], 8), round(c['p_detach'], 8), c['d']))
save_book(os.path.join(ATT, '附件03_小零件测试与可拆卸性记录.xlsx'), [
 ('部件测试明细', ['SKU','部件ID','部件名称','材质','形状','尺寸','触达类型','完全入筒','释放力(N)','扭矩(N·m)','脱落样本','滥用周期','小零件判定','备注'], test_rows, [13,9,20,14,15,18,12,10,10,12,10,10,24,35]),
 ('滥用试验汇总', ['SKU','部件ID','部件名称','样本数','周期/件','脱落样本数','观测脱落率/接触','释放力(N)','释放力地板Pd','采用Pd','可拆卸D'], abuse_rows, [13,9,20,10,10,12,18,12,16,16,10]),
])

# 附件04：暴露。
age_rows = [(a['code'], a['band'], a['raw_mouth'], a['intercept'], a['effective_mouth']) for a in AGE_BANDS]
dist_rows = []
param_rows = []
for s in SKUS:
    dist_rows.append((s['sku'], s['name'], *[round(x, 4) for x in s['shares']], round(s['under36_share'], 4), s['hours'], round(s['weighted_mouth'], 4), round(s['under36_users_month'], 1)))
for c in calc:
    param_rows.append((c['sku'], c['comp'], c['part'], c['focus'], round(c['contacts'], 4), c['e'], round(c['annual_contacts'], 1)))
save_book(os.path.join(ATT, '附件04_使用年龄段与口腔暴露数据.xlsx'), [
 ('年龄行为基线', ['年龄组','月龄段','原始口腔接触(次/小时)','照护者拦截率','有效口腔接触(次/小时)'], age_rows, [10,18,22,16,24]),
 ('SKU年龄分布', ['SKU','商品名称','A0占比','A1占比','A2占比','A3占比','36个月以下占比','月使用小时/台','加权有效接触(次/小时)','36个月以下使用者/月'], dist_rows, [13,22,10,10,10,10,16,14,22,20]),
 ('部件暴露参数', ['SKU','部件ID','部件名称','部件关注比例','部件接触(次/台月)','暴露E','部件接触(次/万台年)'], param_rows, [13,9,20,16,20,10,22]),
])

# 附件05：客诉与整改资源。
comp_rows = []
res_rows = []
for s in SKUS:
    cp = COMPLAINTS[s['sku']]
    annual_sales = s['sales'] * 12
    comp_rows.append((s['sku'], s['name'], DATA_WINDOW, annual_sales, cp['primary'], cp['detach'], cp['near'], cp['ret'], round(cp['detach'] / annual_sales * 1000, 3), cp['note']))
    # 供应商能力按供应商确定性赋值，便于处置时效评估。
    cap = {'东莞童安毛绒制品': ('高', 21, 0.92), '宁波贝乐塑胶': ('高', 18, 0.90), '惠州柔安硅胶': ('中', 30, 0.82), '苏州棉语纺织': ('中', 28, 0.84), '佛山星韵婴童用品': ('中', 35, 0.78), '东莞童安塑胶': ('高', 20, 0.91), '丽水森禾木玩': ('中', 32, 0.80), '汕头启智塑胶': ('高', 22, 0.89), '深圳启童电子': ('高', 24, 0.88), '义乌星童饰品': ('低', 45, 0.68)}[s['supplier']]
    res_rows.append((s['sku'], s['supplier'], cap[0], cap[1], cap[2], s['redesign']))
save_book(os.path.join(ATT, '附件05_客诉险情与整改资源台账.xlsx'), [
 ('客诉险情12个月', ['SKU','商品名称','统计窗口','年销量估算(台)','主要责任部件','脱落客诉(件)','卡喉/口含险情(件)','小零件相关退货(件)','脱落客诉率/千台年','摘要'], comp_rows, [13,22,24,16,14,14,18,18,20,44]),
 ('整改资源台账', ['SKU','供应商','整改能力','结构改模周期(自然日)','历史CAPA按期率','建议整改方向'], res_rows, [13,24,12,20,16,78]),
])

# 交付物。
summary_rows = [
 ('评估基准日', str(ASSESS_DATE)), ('数据窗口', DATA_WINDOW), ('SKU数', len(SKUS)), ('候选部件数', len(calc)),
 ('入筒小零件部件数', sum(1 for c in calc if c['fit'])),
 ('低龄门禁不符合SKU数', len(noncomp_skus)),
 ('P1极高SKU数', risk_dist.get('P1极高', 0)), ('P2高SKU数', risk_dist.get('P2高', 0)),
 ('P3中SKU数', risk_dist.get('P3中', 0)), ('P4低SKU数', risk_dist.get('P4低', 0)),
 ('需结构整改+3岁以下禁售SKU数', action_dist.get('结构整改+3岁以下禁售', 0)),
 ('需年龄警示整改SKU数', action_dist.get('年龄警示整改+3岁以下禁售提示', 0)),
 ('36个月以下月暴露使用者合计', round(sum(s['under36_users_month'] for s in SKUS), 1)),
 ('低龄门禁不符合库存', sum(s['inv'] for s in SKUS if SKU_RES[s['sku']]['noncomp'])),
 ('低龄门禁不符合月销售量', sum(s['sales'] for s in SKUS if SKU_RES[s['sku']]['noncomp'])),
 ('低龄门禁不符合36个月以下月暴露使用者', round(sum(s['under36_users_month'] for s in SKUS if SKU_RES[s['sku']]['noncomp']), 1)),
 ('12个月脱落客诉合计', sum(c['detach'] for c in COMPLAINTS.values())),
 ('12个月卡喉/口含险情合计', sum(c['near'] for c in COMPLAINTS.values())),
]
sku_rep = []
for s in SKUS:
    r = SKU_RES[s['sku']]
    sku_rep.append((s['sku'], s['name'], s['label'], round(s['under36_share']*100,1), round(s['under36_users_month'],1), r['components'], r['fit_count'], r['fail_count'], r['top']['part'], round(r['max_expected'],2), r['risk'], r['level'], '不符合' if r['noncomp'] else '通过/不适用', r['action_cat'], r['priority']))
haz_rows = []
for c in calc:
    haz_rows.append((c['sku'], SKU[c['sku']]['name'], c['comp'], c['part'], c['dims'], '是' if c['fit'] else '否', c['access'], c['severity'], c['d'], '是' if c['fail_u36'] else '否', c['note']))
exp_rows = []
for c in calc:
    exp_rows.append((c['sku'], c['comp'], c['part'], round(SKU[c['sku']]['weighted_mouth'],4), SKU[c['sku']]['hours'], c['focus'], round(c['contacts'],4), c['e'], round(c['p_detach'],8), c['p_airway'], round(c['q_swallow'],10), round(c['expected'],4)))
mat_rows = []
for c in calc:
    mat_rows.append((c['sku'], c['comp'], c['part'], c['severity'], round(c['expected'],4), c['l_freq'], c['hist_floor'], c['L'], c['risk'], c['level'], f"S{c['severity']}×L{c['L']}"))
rec_rows = []
for s in SKUS:
    r = SKU_RES[s['sku']]
    rec_rows.append((s['sku'], s['name'], r['level'], r['action_cat'], r['priority'], s['redesign'], '品质中心' if r['noncomp'] else '品类运营', '供应商质量+内容合规' if r['warning_gap'] else '供应商质量'))
comp_gate_rows = []
for s in SKUS:
    r = SKU_RES[s['sku']]
    comp_gate_rows.append((s['sku'], s['label'], r['fit_count'], r['fail_count'], '不符合' if r['noncomp'] else '通过/不适用', s['warning'], '是' if r['warning_gap'] else '否', '禁售3岁以下' if r['noncomp'] or (s['label_min'] >= 36 and r['fit_count']) else '不适用'))
method_rows = [(x[0], x[1], x[2]) for x in rules]
del_path = os.path.join(DEL, '玩具小零件窒息风险评估报告.xlsx')
save_book(del_path, [
 ('评估总览', ['指标','结果'], summary_rows, [34,42]),
 ('SKU风险分级', ['SKU','商品名称','标示年龄','36个月以下占比%','36个月以下使用者/月','部件数','入筒部件数','门禁失效部件数','最高风险部件','最高期望事件/万台年','最高R','SKU等级','GB门禁','处置类别','时限'], sku_rep, [13,22,12,16,20,9,12,16,20,20,9,12,14,30,34]),
 ('危害识别清单', ['SKU','商品名称','部件ID','部件名称','尺寸','完全入筒','触达类型','严重度S','可拆卸D','低龄门禁失效','危害说明'], haz_rows, [13,22,9,20,18,10,12,10,10,14,46]),
 ('暴露与概率计算', ['SKU','部件ID','部件名称','加权接触/小时','月使用小时','关注比例','部件接触/台月','E','Pd','Pa','q=Pd×Pa','期望事件/万台年'], exp_rows, [13,9,20,16,12,12,18,8,14,12,16,20]),
 ('风险矩阵明细', ['SKU','部件ID','部件名称','S','期望事件/万台年','L_base','历史底线','L最终','R=S×L','等级','矩阵坐标'], mat_rows, [13,9,20,8,20,10,10,10,10,12,14]),
 ('处置建议与期限', ['SKU','商品名称','等级','处置类别','时限','结构/页面措施','牵头','协同'], rec_rows, [13,22,12,32,34,80,16,22]),
 ('合规门禁与年龄警示', ['SKU','标示年龄','入筒部件数','门禁失效部件数','GB门禁','警示现状','警示整改','销售限制'], comp_gate_rows, [13,12,12,16,14,26,12,24]),
 ('口径与复核说明', ['规则ID','规则名称','规则正文'], method_rows, [12,18,110]),
])

stats = {
 'tid': '7709037446130650921', 'assessment_date': str(ASSESS_DATE), 'data_window': DATA_WINDOW,
 'sku_count': len(SKUS), 'component_count': len(calc),
 'fit_component_count': sum(1 for c in calc if c['fit']),
 'nonfit_component_count': sum(1 for c in calc if not c['fit']),
 'under36_noncompliant_count': len(noncomp_skus), 'under36_noncompliant_skus': noncomp_skus,
 'warning_gap_count': len(warning_gap_skus), 'warning_gap_skus': warning_gap_skus,
 'risk_distribution': dict(risk_dist), 'component_level_distribution': dict(comp_level_dist),
 'action_distribution': dict(action_dist), 'structural_skus': structural_skus,
 'under36_users_month_total': round(sum(s['under36_users_month'] for s in SKUS), 1),
 'inventory_total': sum(s['inv'] for s in SKUS),
 'noncomp_inventory': sum(s['inv'] for s in SKUS if SKU_RES[s['sku']]['noncomp']),
 'noncomp_monthly_sales': sum(s['sales'] for s in SKUS if SKU_RES[s['sku']]['noncomp']),
 'noncomp_under36_users_month': round(sum(s['under36_users_month'] for s in SKUS if SKU_RES[s['sku']]['noncomp']), 1),
 'warning_gap_inventory': sum(s['inv'] for s in SKUS if SKU_RES[s['sku']]['warning_gap']),
 'detach_complaints_total': sum(c['detach'] for c in COMPLAINTS.values()),
 'near_miss_total': sum(c['near'] for c in COMPLAINTS.values()),
 'matrix_cells': {f"S{c['severity']}xL{c['L']}": 0 for c in []},
 'top_components': sorted([(c['sku'], c['comp'], c['part'], round(c['expected'],4), c['severity'], c['L'], c['risk'], c['level']) for c in calc], key=lambda x: -x[6])[:10],
 'sku_results': {k: {'risk': v['risk'], 'level': v['level'], 'action': v['action_cat'], 'top_part': v['top']['part'], 'expected': round(v['max_expected'],4)} for k, v in SKU_RES.items()},
 'formula_checksum': round(sum(c['expected'] for c in calc), 6),
}
mc = Counter(f"S{c['severity']}xL{c['L']}" for c in calc)
stats['matrix_cells'] = dict(sorted(mc.items()))
with open(os.path.join(HERE, 'stats.json'), 'w', encoding='utf-8') as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print('generated', len(SKUS), 'SKUs', len(calc), 'components')
print('risk_distribution', dict(risk_dist), 'actions', dict(action_dist))
print('noncomp', len(noncomp_skus), noncomp_skus)
print('checksum', stats['formula_checksum'])
