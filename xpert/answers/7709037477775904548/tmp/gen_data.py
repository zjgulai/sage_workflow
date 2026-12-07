#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037477775904548 检查门店活动准备（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby「棉朵之家」2026年货节档期六店同开，开业大促前准备检查（任务编号RT-OPEN-2026-006）
#   四域验收清单25项/店：物料到位8项(M01~M08)/人员排班6项(H01~H06)/价签更换6项(P01~P06)/收银规则配置5项(C01~C05)
#   关键项7项：M01/M02/H01/H02/P01/C01/C02；单项判定=达标(1.0)/部分达标(0.5)/未达标(0)
#   开业门禁决策：任一关键项未达标或总达标率<80%→延迟开业(红灯)；
#     无关键项未达标且总达标率≥92%且四域均≥85%且关键项部分达标≤1→可开业(绿灯)；其余→限期整改(黄灯)
#   设计结果：杭州/上海=可开业(绿灯)，南京/成都=限期整改(黄灯)，武汉/西安=延迟开业(红灯)
# 自包含：六店参数/排班/价签/POS用例全部内联生成；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

# ================= 常量与时间锚点 =================
TASK_NO = 'RT-OPEN-2026-006'          # 检查任务编号
OPEN_DATE = dt.date(2026, 1, 17)      # 开业日 T（周六，年货节档期2026-01-10~02-17内）
CHK_DATE = dt.date(2026, 1, 14)       # 检查基准日 T-3
FIX_DUE = '2026-01-16 18:00'          # 整改截止复核 T-1
PROMO_END = dt.date(2026, 1, 25)      # 开业大促期 01-17~01-25，衔接年货节
EPS = 1e-9

# ================= 门店主数据 =================
# (编码, 简称, 全称, 城市, 店型, 赠品预算份, 宣传品预算套, 试用装预算份, 会员物料套,
#  预测3天销量件, 每班编制下限人, 支援人数, 全员人数, 应持证管理人数, 店长)
STORES = [
 ('MD-101', '杭州西溪店', '棉朵之家·杭州西溪龙湖天街店', '杭州', '旗舰店', 1200, 800, 1500, 40, 9600, 8, 5, 26, 4, '林嘉树'),
 ('MD-102', '上海前滩店', '棉朵之家·上海前滩太古里店', '上海', '旗舰店', 1200, 800, 1500, 40, 9200, 8, 5, 26, 4, '陆则明'),
 ('MD-103', '南京江宁店', '棉朵之家·南京江宁万达广场店', '南京', '标准店', 900, 600, 1100, 30, 6800, 6, 4, 20, 3, '许承泽'),
 ('MD-104', '成都高新店', '棉朵之家·成都高新悠方购物中心店', '成都', '标准店', 900, 600, 1100, 30, 7000, 6, 5, 20, 3, '宋雨桐'),
 ('MD-105', '武汉光谷店', '棉朵之家·武汉光谷世界城广场店', '武汉', '标准店', 950, 650, 1200, 32, 7200, 6, 5, 21, 3, '程亦楠'),
 ('MD-106', '西安曲江店', '棉朵之家·西安曲江大悦城店', '西安', '标准店', 900, 600, 1100, 30, 6500, 6, 4, 20, 3, '赵培安'),
]
SC = {s[0]: s for s in STORES}
S_ORDER = [s[0] for s in STORES]
SP = {s[0]: dict(zip(['code', 'short', 'full', 'city', 'size', 'gift_budget', 'promo_budget', 'trial_budget',
                      'member_kit', 'forecast_qty', 'shift_staff', 'support_n', 'crew_n', 'mgr_cert_n', 'mgr'], s))
      for s in STORES}
ACT_SKU = 180          # 开业大促活动SKU数（六店统一）
GIFT_SKU = 30          # 买赠参与SKU数（六店统一）
M01_KINDS = 10         # 主题物料应装类数
M08_PROPS = 12         # 陈列道具应装组数

# 检查组
INSP_LEAD = '梁漱'        # 验收组长（零售运营部）
INSP = {'物料到位': '姜莱', '人员排班': '穆清', '价签更换': '季安然', '收银规则配置': '高光远'}
REVIEWER = '梁建波'       # 复核人（零售运营总监）

# ================= 检查清单（25项） =================
# kind: ratio(高优比率) / reverse(低优计数) / testcount(用例通过数)
ITEMS = [
 dict(code='M01', domain='物料到位', crit=True, name='开业主题物料安装完成',
      metric='安装完成率=已安装类数/应装10类', kind='ratio', pass_th=1.0, part_th=0.80,
      crit_text='达标=完成率100%；部分达标=80%≤完成率<100%；未达标=完成率<80%',
      method='现场逐类清点门头/花篮/地贴/吊旗等10类主题物料安装状态'),
 dict(code='M02', domain='物料到位', crit=True, name='促销赠品到店数量充足',
      metric='赠品到店率=到店数量/活动方案预算量', kind='ratio', pass_th=0.95, part_th=0.85,
      crit_text='达标=到店率≥95%；部分达标=85%≤到店率<95%；未达标=到店率<85%',
      method='按附件02赠品预算量核对仓库实收与系统入账'),
 dict(code='M03', domain='物料到位', crit=False, name='宣传品（DM单/海报/吊旗）到店',
      metric='宣传品到店率=到店套数/预算套数', kind='ratio', pass_th=0.95, part_th=0.85,
      crit_text='达标=到店率≥95%；部分达标=85%≤到店率<95%；未达标=到店率<85%',
      method='按预算套数核对实收并抽点分发就位情况'),
 dict(code='M04', domain='物料到位', crit=False, name='会员招募物料到位',
      metric='会员物料到位率=到齐套数/预算套数', kind='ratio', pass_th=1.0, part_th=0.80,
      crit_text='达标=到位率100%；部分达标=80%≤到位率<100%；未达标=到位率<80%',
      method='核对入会礼/二维码立牌/会员须知展架成套到位'),
 dict(code='M05', domain='物料到位', crit=False, name='试用装/体验装到店',
      metric='试用装到店率=到店份数/预算份数', kind='ratio', pass_th=0.90, part_th=0.75,
      crit_text='达标=到店率≥90%；部分达标=75%≤到店率<90%；未达标=到店率<75%',
      method='核对纸尿裤试用装/洗护小样等到店数量'),
 dict(code='M06', domain='物料到位', crit=False, name='购物袋与包装耗材备货',
      metric='备货天数=耗材备货量/日均预估用量', kind='ratio', pass_th=7.0, part_th=5.0,
      crit_text='达标=备货≥7天；部分达标=5天≤备货<7天；未达标=备货<5天',
      method='按开业周日均预估用量折算备货可支撑天数'),
 dict(code='M07', domain='物料到位', crit=False, name='活动商品库存深度达标',
      metric='库存深度=活动商品库存件数/开业3天预测销量', kind='ratio', pass_th=1.2, part_th=1.0,
      crit_text='达标=深度≥1.2；部分达标=1.0≤深度<1.2；未达标=深度<1.0',
      method='系统库存快照对开业3天预测销量（附件02）折算'),
 dict(code='M08', domain='物料到位', crit=False, name='陈列道具安装到位',
      metric='道具安装完成率=已装组数/应装12组', kind='ratio', pass_th=1.0, part_th=0.85,
      crit_text='达标=完成率100%；部分达标=85%≤完成率<100%；未达标=完成率<85%',
      method='清点端架/堆头/中岛柜等12组陈列道具安装状态'),
 dict(code='H01', domain='人员排班', crit=True, name='开业3天排班覆盖率',
      metric='排班覆盖率=实际排班人次合计/编制人次合计（3天×2班次）', kind='ratio', pass_th=1.0, part_th=0.92,
      crit_text='达标=覆盖率≥100%；部分达标=92%≤覆盖率<100%；未达标=覆盖率<92%',
      method='逐班次核对排班表人数与编制下限'),
 dict(code='H02', domain='人员排班', crit=True, name='店长/值班经理开业培训认证',
      metric='管理持证率=已持证人数/应持证人数', kind='ratio', pass_th=1.0, part_th=0.75,
      crit_text='达标=持证率100%；部分达标=75%≤持证率<100%；未达标=持证率<75%',
      method='核对店长与值班经理开业大促专项培训认证记录'),
 dict(code='H03', domain='人员排班', crit=False, name='促销专员班次覆盖',
      metric='覆盖率=有≥1名受训促销专员在岗的班次数/总班次数', kind='ratio', pass_th=1.0, part_th=0.80,
      crit_text='达标=覆盖率100%；部分达标=80%≤覆盖率<100%；未达标=覆盖率<80%',
      method='逐班次核对促销专员在岗安排'),
 dict(code='H04', domain='人员排班', crit=False, name='高峰时段双收银台覆盖',
      metric='覆盖率=高峰时段双收银台班次/总班次数', kind='ratio', pass_th=1.0, part_th=0.80,
      crit_text='达标=覆盖率100%；部分达标=80%≤覆盖率<100%；未达标=覆盖率<80%',
      method='核对高峰时段（10:00-12:00/15:00-17:00/19:00-21:00）收银岗排班'),
 dict(code='H05', domain='人员排班', crit=False, name='总部支援人员到岗确认',
      metric='到岗确认率=已确认人数/应到人数', kind='ratio', pass_th=1.0, part_th=0.70,
      crit_text='达标=确认率100%；部分达标=70%≤确认率<100%；未达标=确认率<70%',
      method='核对总部支援人员名单与到岗确认回执'),
 dict(code='H06', domain='人员排班', crit=False, name='全员促销培训完成率',
      metric='培训完成率=完成培训人数/全员人数', kind='ratio', pass_th=0.90, part_th=0.80,
      crit_text='达标=完成率≥90%；部分达标=80%≤完成率<90%；未达标=完成率<80%',
      method='核对促销话术/活动规则培训签到与测评记录'),
 dict(code='P01', domain='价签更换', crit=True, name='促销价签更换完成',
      metric='更换完成率=已更换SKU数/应更换SKU数（180个）', kind='ratio', pass_th=1.0, part_th=0.95,
      crit_text='达标=完成率100%；部分达标=95%≤完成率<100%；未达标=完成率<95%',
      method='按开业大促SKU清单（180个）逐区核对价签更换进度'),
 dict(code='P02', domain='价签更换', crit=False, name='价签信息与价目表一致',
      metric='抽查准确率=抽查一致SKU数/抽查50个', kind='ratio', pass_th=0.98, part_th=0.95,
      crit_text='达标=准确率≥98%（差错≤1个）；部分达标=95%≤准确率<98%；未达标=准确率<95%',
      method='随机抽50个SKU比对外场价签与价目表价格/促销信息'),
 dict(code='P03', domain='价签更换', crit=False, name='旧价签撤除无一品双签',
      metric='旧签残留/一品双签处数', kind='reverse',
      crit_text='达标=0处；部分达标=1~2处；未达标=≥3处',
      method='全场巡场检查旧价签残留与一品双签'),
 dict(code='P04', domain='价签更换', crit=False, name='促销爆炸贴/插卡信息正确',
      metric='抽查正确率=抽查正确数/抽查30处', kind='ratio', pass_th=1.0, part_th=0.90,
      crit_text='达标=正确率100%；部分达标=90%≤正确率<100%；未达标=正确率<90%',
      method='抽30处爆炸贴/插卡核对折扣力度/买赠表述与活动方案一致性'),
 dict(code='P05', domain='价签更换', crit=False, name='扫码价格与价签一致',
      metric='扫码一致率=一致数/抽扫30个SKU', kind='ratio', pass_th=1.0, part_th=29.0 / 30.0,
      crit_text='达标=一致率100%（30/30）；部分达标=29/30；未达标=≤28/30',
      method='手持终端抽扫30个SKU比对系统价格与价签'),
 dict(code='P06', domain='价签更换', crit=False, name='赠品绑定标识覆盖',
      metric='标识覆盖率=已绑标识SKU数/买赠SKU数（30个）', kind='ratio', pass_th=1.0, part_th=0.90,
      crit_text='达标=覆盖率100%；部分达标=90%≤覆盖率<100%；未达标=覆盖率<90%',
      method='核对买赠商品赠品提示标识与系统绑定关系'),
 dict(code='C01', domain='收银规则配置', crit=True, name='满减/满赠规则POS配置生效',
      metric='测试通过率=通过用例数/10个满减满赠用例', kind='ratio', pass_th=1.0, part_th=0.90,
      crit_text='达标=10/10通过；部分达标=9/10；未达标=≤8/10',
      method='按10个测试用例在POS实测满299减50/满599减120与满399赠礼触发'),
 dict(code='C02', domain='收银规则配置', crit=True, name='叠加规则配置正确',
      metric='测试通过率=通过用例数/8个叠加规则用例', kind='ratio', pass_th=1.0, part_th=0.875,
      crit_text='达标=8/8通过；部分达标=7/8；未达标=≤6/8',
      method='按8个用例实测会员折扣顺序/券与满减互斥取优/秒杀品剔除/满赠独立性'),
 dict(code='C03', domain='收银规则配置', crit=False, name='会员开卡礼与新人券核销畅通',
      metric='测试通过率=通过用例数/6个会员券用例', kind='ratio', pass_th=1.0, part_th=5.0 / 6.0,
      crit_text='达标=6/6通过；部分达标=5/6；未达标=≤4/6',
      method='实测新注册发券/无门槛核销/核销期边界/互斥逻辑'),
 dict(code='C04', domain='收银规则配置', crit=False, name='满减分摊口径配置正确',
      metric='测试通过率=通过用例数/5个分摊用例', kind='ratio', pass_th=1.0, part_th=0.80,
      crit_text='达标=5/5通过；部分达标=4/5；未达标=≤3/5',
      method='实测按商品金额占比分摊与部分退货退款口径'),
 dict(code='C05', domain='收银规则配置', crit=False, name='异常处理权限配置到位',
      metric='配置通过率=通过检查项数/4项权限检查', kind='ratio', pass_th=1.0, part_th=0.75,
      crit_text='达标=4/4通过；部分达标=3/4；未达标=≤2/4',
      method='核对冲正/退货授权/大额退款双人复核/赠品手动发放权限岗位配置'),
]
DOMS = ['物料到位', '人员排班', '价签更换', '收银规则配置']
DOM_ITEMS = {d: [it for it in ITEMS if it['domain'] == d] for d in DOMS}
CRIT_ITEMS = [it['code'] for it in ITEMS if it['crit']]
assert len(ITEMS) == 25 and len(CRIT_ITEMS) == 7
SCORE = {'达标': 1.0, '部分达标': 0.5, '未达标': 0.0}


def eval_ratio(v, it):
    if v >= it['pass_th'] - EPS:
        return '达标'
    if v >= it['part_th'] - EPS:
        return '部分达标'
    return '未达标'


def eval_reverse(v, it):
    if v == 0:
        return '达标'
    if v <= 2:
        return '部分达标'
    return '未达标'


# ================= 偏差注入设计（目标状态） =================
# 未列出的 (店,项) 均为达标；原始证据按目标状态所在档位生成，判定由证据重算
INJ = {
 'MD-101': {'M05': '部分达标', 'P04': '部分达标'},
 'MD-102': {'H02': '部分达标', 'M03': '部分达标', 'P06': '部分达标'},
 'MD-103': {'M03': '未达标', 'H05': '部分达标', 'P06': '部分达标', 'C05': '部分达标'},
 'MD-104': {'H03': '部分达标', 'H04': '部分达标', 'H05': '未达标', 'H06': '部分达标'},
 'MD-105': {'P01': '未达标', 'C01': '部分达标', 'M02': '部分达标'},
 'MD-106': {'C01': '未达标', 'C02': '部分达标', 'M03': '未达标', 'M05': '未达标', 'P03': '未达标', 'H06': '未达标'},
}
DESIGN_GATE = {'MD-101': '可开业', 'MD-102': '可开业', 'MD-103': '限期整改',
               'MD-104': '限期整改', 'MD-105': '延迟开业', 'MD-106': '延迟开业'}


def target(code, sid):
    return INJ.get(sid, {}).get(code, '达标')


# ================= 1. 物料到位证据生成 =================
# evidence[sid][code] = dict(原始计量值...) ； ratio 证据统一给 numer/denom 或直接值
EV = {sid: {} for sid in S_ORDER}


def pick_ratio(status, pass_th, part_th, salt):
    """按目标状态在档位内取代表比率（确定性）"""
    if status == '达标':
        if pass_th >= 1.0 - EPS:
            return 1.0
        cands = [1.0, 0.99, 0.98, 0.97, 0.96]
        for c in cands[salt % 2:] + cands:
            if c >= pass_th - EPS:
                return c
        return pass_th + 0.02
    if status == '部分达标':
        lo, hi = part_th, pass_th
        mid = lo + (hi - lo) * (0.4 + 0.2 * (salt % 2))
        return round(min(mid, hi - 0.005), 4)
    # 未达标
    return round(part_th - (0.03 + 0.02 * (salt % 3)), 4)


# ---- M01 主题物料（10类） ----
M01_NAMES = ['门头横幅', '开业花篮', '地贴', '吊旗', '橱窗贴', '开业拱门', '签到墙', '气球链', '指示牌', '收银台装饰']
for i, sid in enumerate(S_ORDER):
    st = target('M01', sid)
    r = pick_ratio(st, 1.0, 0.80, i)
    done = int(round(M01_KINDS * r))
    if st == '达标':
        done = M01_KINDS
    EV[sid]['M01'] = dict(denom=M01_KINDS, numer=done, ratio=done / M01_KINDS)

# ---- M02 赠品到店 ----
for i, sid in enumerate(S_ORDER):
    st = target('M02', sid)
    budget = SP[sid]['gift_budget']
    if sid == 'MD-105':
        numer = 883                      # 883/950=92.9% 部分达标
    else:
        r = pick_ratio(st, 0.95, 0.85, i)
        numer = int(round(budget * r))
    EV[sid]['M02'] = dict(denom=budget, numer=numer, ratio=numer / budget)

# ---- M03 宣传品到店 ----
for i, sid in enumerate(S_ORDER):
    st = target('M03', sid)
    budget = SP[sid]['promo_budget']
    if sid == 'MD-102':
        numer = int(round(budget * 0.90))          # 720/800=90% 部分
    elif sid == 'MD-103':
        numer = 498                                # 498/600=83% 未达标
    elif sid == 'MD-106':
        numer = 492                                # 492/600=82% 未达标
    else:
        numer = int(round(budget * pick_ratio('达标', 0.95, 0.85, i)))
    EV[sid]['M03'] = dict(denom=budget, numer=numer, ratio=numer / budget)

# ---- M04 会员物料 ----
for i, sid in enumerate(S_ORDER):
    budget = SP[sid]['member_kit']
    st = target('M04', sid)
    numer = budget if st == '达标' else int(round(budget * pick_ratio(st, 1.0, 0.80, i)))
    EV[sid]['M04'] = dict(denom=budget, numer=numer, ratio=numer / budget)

# ---- M05 试用装 ----
for i, sid in enumerate(S_ORDER):
    st = target('M05', sid)
    budget = SP[sid]['trial_budget']
    if sid == 'MD-101':
        numer = 1320                               # 1320/1500=88% 部分
    elif sid == 'MD-106':
        numer = 792                                # 792/1100=72% 未达标
    else:
        numer = int(round(budget * pick_ratio('达标', 0.90, 0.75, i)))
    EV[sid]['M05'] = dict(denom=budget, numer=numer, ratio=numer / budget)

# ---- M06 耗材备货天数 ----
for i, sid in enumerate(S_ORDER):
    st = target('M06', sid)
    daily = 380 if SP[sid]['size'] == '旗舰店' else 260   # 日均预估耗材用量（套）
    days = {'达标': 7.0 + (i % 3) * 0.5}.get(st, 6.0)
    stock = int(round(daily * days))
    EV[sid]['M06'] = dict(daily=daily, numer=stock, ratio=stock / daily)

# ---- M07 库存深度 ----
for i, sid in enumerate(S_ORDER):
    st = target('M07', sid)
    fc = SP[sid]['forecast_qty']
    depth = 1.25 + (i % 4) * 0.05                  # 1.25~1.40
    stock = int(round(fc * depth))
    EV[sid]['M07'] = dict(denom=fc, numer=stock, ratio=stock / fc)

# ---- M08 陈列道具（12组） ----
for i, sid in enumerate(S_ORDER):
    st = target('M08', sid)
    done = M08_PROPS if st == '达标' else int(round(M08_PROPS * pick_ratio(st, 1.0, 0.85, i)))
    EV[sid]['M08'] = dict(denom=M08_PROPS, numer=done, ratio=done / M08_PROPS)

# ================= 2. 人员排班证据生成 =================
SHIFT_DAYS = [dt.date(2026, 1, 17), dt.date(2026, 1, 18), dt.date(2026, 1, 19)]
SHIFTS = ['早班09:00-16:30', '晚班16:00-22:00']
# 排班明细 rows: (sid, date, shift, 编制, 排班人数, 促销专员在岗, 收银岗人数, 高峰双收银, 值班经理)
ROSTER = []
for si, sid in enumerate(S_ORDER):
    need = SP[sid]['shift_staff']
    for d in SHIFT_DAYS:
        for sh_i, sh in enumerate(SHIFTS):
            staffed = need + (1 if (si + sh_i) % 3 == 0 else 0)   # 部分班次多排1人
            promotor = 1 + (1 if need >= 8 else 0)                # 受训促销专员在岗数
            cashier = 2 if need >= 6 else 1
            dual = '是'
            # S4 成都：1个班次促销专员缺岗（H03）、另1个班次高峰无双收银（H04）
            if sid == 'MD-104' and d == dt.date(2026, 1, 18) and sh_i == 0:
                promotor = 0
            if sid == 'MD-104' and d == dt.date(2026, 1, 19) and sh_i == 1:
                dual = '否'
                cashier = 1
            ROSTER.append(dict(sid=sid, date=d, shift=sh, need=need, staffed=staffed,
                               promotor=promotor, cashier=cashier, dual=dual,
                               duty=SP[sid]['mgr'] if sh_i == 0 else '值班经理'))

for sid in S_ORDER:
    rows = [r for r in ROSTER if r['sid'] == sid]
    cov = sum(r['staffed'] for r in rows) / sum(r['need'] for r in rows)
    EV[sid]['H01'] = dict(numer=sum(r['staffed'] for r in rows), denom=sum(r['need'] for r in rows), ratio=cov)
    p_cov = sum(1 for r in rows if r['promotor'] >= 1) / len(rows)
    EV[sid]['H03'] = dict(numer=sum(1 for r in rows if r['promotor'] >= 1), denom=len(rows), ratio=p_cov)
    d_cov = sum(1 for r in rows if r['dual'] == '是') / len(rows)
    EV[sid]['H04'] = dict(numer=sum(1 for r in rows if r['dual'] == '是'), denom=len(rows), ratio=d_cov)

# H02 持证 / H05 支援 / H06 培训
for i, sid in enumerate(S_ORDER):
    need_cert = SP[sid]['mgr_cert_n']
    st2 = target('H02', sid)
    if sid == 'MD-102':
        got = 3                                    # 3/4=75% 部分（值班经理1人认证未完成）
    else:
        got = need_cert
    EV[sid]['H02'] = dict(denom=need_cert, numer=got, ratio=got / need_cert)

    sup = SP[sid]['support_n']
    st5 = target('H05', sid)
    if sid == 'MD-103':
        conf = 3                                   # 3/4=75% 部分
    elif sid == 'MD-104':
        conf = 3                                   # 3/5=60% 未达标
    else:
        conf = sup
    EV[sid]['H05'] = dict(denom=sup, numer=conf, ratio=conf / sup)

    crew = SP[sid]['crew_n']
    st6 = target('H06', sid)
    if sid == 'MD-104':
        done = 17                                  # 17/20=85% 部分
    elif sid == 'MD-106':
        done = 15                                  # 15/20=75% 未达标
    else:
        done = int(round(crew * (0.95 if i % 2 == 0 else 1.0)))
        if done / crew < 0.90:
            done = int(round(crew * 0.95))
    EV[sid]['H06'] = dict(denom=crew, numer=done, ratio=done / crew)

# ================= 3. 价签证据生成 =================
for i, sid in enumerate(S_ORDER):
    # P01 更换完成率
    st = target('P01', sid)
    if sid == 'MD-105':
        done = 165                                 # 165/180=91.7% 未达标
    else:
        done = ACT_SKU
    EV[sid]['P01'] = dict(denom=ACT_SKU, numer=done, ratio=done / ACT_SKU)
    # P02 抽查50
    err = i % 2                                    # 0或1个差错 → 达标
    EV[sid]['P02'] = dict(denom=50, numer=50 - err, ratio=(50 - err) / 50)
    # P03 残留处数（反向）：仅 MD-106 注入4处，其余店无残留
    res = 4 if sid == 'MD-106' else 0
    EV[sid]['P03'] = dict(numer=res)
    # P04 爆炸贴30
    if sid == 'MD-101':
        ok = 29                                    # 29/30=96.7% 部分
    else:
        ok = 30
    EV[sid]['P04'] = dict(denom=30, numer=ok, ratio=ok / 30)
    # P05 扫码30
    EV[sid]['P05'] = dict(denom=30, numer=30 if i % 4 != 3 else 30, ratio=1.0)
    # P06 赠品标识（买赠30 SKU）
    if sid in ('MD-102', 'MD-103'):
        bound = 28                                 # 28/30=93.3% 部分
    else:
        bound = GIFT_SKU
    EV[sid]['P06'] = dict(denom=GIFT_SKU, numer=bound, ratio=bound / GIFT_SKU)

# ================= 4. 收银POS测试用例生成 =================
# 用例模板：(用例号, 所属项, 用例名称, 预期结果)
POS_CASES = [
 ('C01-T01', 'C01', '满299减50标准触发：普通商品¥350', '减¥50，实付¥300'),
 ('C01-T02', 'C01', '门槛边界¥299.00触发满减', '减¥50，实付¥249'),
 ('C01-T03', 'C01', '门槛下¥298.99不触发', '不减，实付¥298.99'),
 ('C01-T04', 'C01', '满599减120触发：普通商品¥700', '减¥120，实付¥580'),
 ('C01-T05', 'C01', '阶梯取高不叠加：¥620仅减¥120', '实付¥500（不再叠加减50）'),
 ('C01-T06', 'C01', '单笔¥1250仅享最高档一次不循环', '减¥120，实付¥1130'),
 ('C01-T07', 'C01', '满399赠开业礼触发并自动提示', '赠品棉柔巾礼盒1份入袋'),
 ('C01-T08', 'C01', '满赠门槛下¥398.99不赠', '不触发赠品'),
 ('C01-T09', 'C01', '赠品库存为0时提示缺货不承诺', 'POS提示赠品已赠完'),
 ('C01-T10', 'C01', '生效时段内规则生效（01-17 09:00起）', '试算单按开业大促价执行'),
 ('C02-T01', 'C02', '会员95折+满减顺序：先折后减（¥400会员价380→减50）', '实付¥330'),
 ('C02-T02', 'C02', '券与满减互斥取优：券减60 vs 满减50', '用券，实付按券后价'),
 ('C02-T03', 'C02', '券与满减互斥取优：券减30 vs 满减50', '用满减，实付¥300'),
 ('C02-T04', 'C02', '秒杀品不参与满减门槛（秒杀¥99+普通¥250）', '门槛按¥250计，不触发'),
 ('C02-T05', 'C02', '秒杀品不参与会员95折', '秒杀品按秒杀价不打折'),
 ('C02-T06', 'C02', '满赠按促销价合计判定不受用券影响（商品¥420用券后¥360）', '仍触发赠品'),
 ('C02-T07', 'C02', '会员95折+券同用顺序：先折后券（¥200折后190用券30）', '实付¥160'),
 ('C02-T08', 'C02', '券与满减同单仅能二选一不可并用', '系统拦截并提示互斥'),
 ('C03-T01', 'C03', '新注册会员¥30无门槛券实时到账', '注册完成即到账'),
 ('C03-T02', 'C03', '新人券无门槛核销：¥31订单抵¥30', '实付¥1'),
 ('C03-T03', 'C03', '核销期内（2026-01-17~02-17）可用', '正常核销'),
 ('C03-T04', 'C03', '核销期外（模拟2026-02-18）不可用', '系统拦截提示已过期'),
 ('C03-T05', 'C03', '每会员限1张重复注册不重复发', '不重复发放'),
 ('C03-T06', 'C03', '新人券归属券类与满减互斥', '互斥取优逻辑正确'),
 ('C04-T01', 'C04', '满299减50两品按金额占比分摊', '分摊金额占比误差≤¥0.01'),
 ('C04-T02', 'C04', '部分退货按分摊后实付价退款', '退款=单品分摊实付'),
 ('C04-T03', 'C04', '满599减120阶梯档分摊正确', '分摊合计=¥120'),
 ('C04-T04', 'C04', '含秒杀品订单分摊剔除秒杀品', '秒杀品不参与分摊'),
 ('C04-T05', 'C04', '部分退货后不回溯调整余下商品分摊', '按原分摊口径执行'),
 ('C05-T01', 'C05', '冲正权限仅值班经理及以上', '收银员账号无法冲正'),
 ('C05-T02', 'C05', '退货授权须收银主管及以上', '普通收银员需授权'),
 ('C05-T03', 'C05', '大额退款≥¥500双人复核', '触发双人复核流程'),
 ('C05-T04', 'C05', '赠品手动发放权限仅促销专员/值班经理', '其他岗位无发放按钮'),
]
# 各店失败用例注入
POS_FAIL = {
 'MD-103': {'C05-T04': '实测普通收银员账号可见赠品手动发放按钮（权限误开）'},
 'MD-105': {'C01-T07': '实测¥420订单未触发赠品（满赠门槛误配为¥499）'},
 'MD-106': {
  'C01-T02': '实测¥299.00未触发（门槛按">299"配置，边界错误）',
  'C01-T04': '实测实付¥650仅减¥50（满599减120档未生效，门槛误配为¥699）',
  'C01-T05': '实测实付¥450（两档叠加减¥170，阶梯互斥配置错误）',
  'C02-T04': '实测门槛按¥349计入秒杀品触发减¥50（秒杀品剔除未配置）',
 },
}
POS_ROWS = []
for sid in S_ORDER:
    for case_no, item, cname, expect in POS_CASES:
        fail = POS_FAIL.get(sid, {}).get(case_no)
        POS_ROWS.append(dict(sid=sid, case=case_no, item=item, name=cname, expect=expect,
                             result='通过' if not fail else '不通过', note=fail or '实测与预期一致'))
for sid in S_ORDER:
    for citem, total in [('C01', 10), ('C02', 8), ('C03', 6), ('C04', 5), ('C05', 4)]:
        rows = [r for r in POS_ROWS if r['sid'] == sid and r['item'] == citem]
        passed = sum(1 for r in rows if r['result'] == '通过')
        assert len(rows) == total
        EV[sid][citem] = dict(denom=total, numer=passed, ratio=passed / total)

# ================= 5. 判定与得分 =================
def judge(sid, it):
    ev = EV[sid][it['code']]
    if it['kind'] == 'ratio':
        st = eval_ratio(ev['ratio'], it)
    else:
        st = eval_reverse(ev['numer'], it)
    return st


RESULT = {sid: {} for sid in S_ORDER}          # code -> status
for sid in S_ORDER:
    for it in ITEMS:
        st = judge(sid, it)
        RESULT[sid][it['code']] = st
        # 校验：实际判定与注入设计一致
        want = target(it['code'], sid)
        assert st == want, f'{sid} {it["code"]}: 实际{st} != 设计{want} (ev={EV[sid][it["code"]]})'
print('全部150项判定与注入设计一致')

# 域得分/总得分/门禁决策
GATE = {}
for sid in S_ORDER:
    dom_score = {}
    dom_rate = {}
    for d in DOMS:
        items = DOM_ITEMS[d]
        sc = sum(SCORE[RESULT[sid][it['code']]] for it in items)
        dom_score[d] = sc
        dom_rate[d] = sc / len(items)
    total = sum(dom_score.values())
    rate = total / 25.0
    crit_fail = [c for c in CRIT_ITEMS if RESULT[sid][c] == '未达标']
    crit_part = [c for c in CRIT_ITEMS if RESULT[sid][c] == '部分达标']
    if crit_fail or rate < 0.80:
        gate = '延迟开业'
    elif rate >= 0.92 and all(dom_rate[d] >= 0.85 for d in DOMS) and len(crit_part) <= 1:
        gate = '可开业'
    else:
        gate = '限期整改'
    GATE[sid] = dict(total=total, rate=rate, dom_score=dom_score, dom_rate=dom_rate,
                     crit_fail=crit_fail, crit_part=crit_part, gate=gate)
    assert gate == DESIGN_GATE[sid], f'{sid}: {gate} != {DESIGN_GATE[sid]}'
    print('%s %s 总分%.1f/25=%.1f%% 关键未达标%s 关键部分%s → %s' % (
        sid, SP[sid]['short'], total, rate * 100, crit_fail or '无', crit_part or '无', gate))

# ================= 6. 附件01 验收规则与检查清单 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '检查清单25项'
write_title(ws, '棉朵BloomBaby · 附件01 棉朵之家新店开业大促准备验收规则与检查清单（任务编号%s · 检查基准日%s）' % (TASK_NO, CHK_DATE.isoformat()), 8)
ws.append([])
hdr = ['检查项编号', '验收域', '检查项', '关键项', '验收标准（达标/部分达标/未达标）', '检查方法', '证据来源', '计量口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
SRC_MAP = {'物料到位': '附件03', '人员排班': '附件04', '价签更换': '附件05-价签检查汇总', '收银规则配置': '附件05-收银POS测试明细'}
for it in ITEMS:
    ws.append([it['code'], it['domain'], it['name'], '★关键项' if it['crit'] else '一般项',
               it['crit_text'], it['method'], SRC_MAP[it['domain']], it['metric']])
autowidth(ws, [10, 12, 30, 9, 52, 44, 20, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('评分与门禁规则')
ws2.append(['规则编号', '名称', '规则内容', '口径说明', '备注']); style_header(ws2, 1, 5)
for r in [
 ['GO-R01', '单项判定', '每一检查项按"检查清单25项"验收标准判定为达标/部分达标/未达标三档', '以附件03/04/05原始证据计量值套档', '不允许缺项不判'],
 ['GO-R02', '单项得分', '达标=1.0分；部分达标=0.5分；未达标=0分', '每店满分25分', '得分用于达标率计算'],
 ['GO-R03', '域达标率', '域达标率=域内得分合计/域内检查项数', '物料到位8项/人员排班6项/价签更换6项/收银规则配置5项', '四域分别计算'],
 ['GO-R04', '总达标率', '总达标率=全店得分合计/25', '分母固定25', '以百分率表示保留1位小数'],
 ['GO-R05', '关键项', '关键项7项：M01/M02/H01/H02/P01/C01/C02', '关键项是开业安全与交易正确的底线项', '关键项未达标一票否决'],
 ['GO-R06', '门禁决策-红灯', '延迟开业：任一关键项判定=未达标，或总达标率<80%', '满足任一条件即触发', '须整改后重新验收方可定档开业'],
 ['GO-R07', '门禁决策-绿灯', '可开业：无关键项未达标，且关键项部分达标数≤1，且总达标率≥92%，且四域达标率均≥85%', '四个条件同时满足', '一般项遗留问题入整改台账限期闭环'],
 ['GO-R08', '门禁决策-黄灯', '限期整改：不满足绿灯条件，但无关键项未达标且总达标率≥80%', '兜底档', '整改截止%s前复核通过可按原计划开业' % FIX_DUE],
 ['GO-R09', '时间节点', '检查基准日T-3=%s；整改截止复核T-1=%s；开业日T=%s 09:00' % (CHK_DATE.isoformat(), FIX_DUE, OPEN_DATE.isoformat()), '开业大促期2026-01-17~01-25', '衔接年货节档期（01-10~02-17）'],
 ['GO-R10', '验收组织', '验收组长梁漱（零售运营部）；域检查员：物料姜莱/人员穆清/价签季安然/收银高光远；复核人梁建波（零售运营总监）', '检查与复核分离', '报告经复核人签发'],
]:
    ws2.append(r)
autowidth(ws2, [10, 16, 72, 36, 34]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('门店与档期')
ws3.append(['门店编码', '门店全称', '城市', '店型', '计划开业日', '每班编制下限', '全员人数', '店长', '备注']); style_header(ws3, 1, 9)
for s in STORES:
    ws3.append([s[0], s[2], s[3], s[4], OPEN_DATE.isoformat(), s[10], s[12], s[14],
                '年货节档期六店同开' if s[0] == 'MD-101' else ''])
autowidth(ws3, [10, 34, 8, 9, 13, 13, 10, 10, 22]); wrap_all(ws3, 2)
ws4 = wb.create_sheet('口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('检查口径', '本清单按"一店一清单"执行，每店25项独立判定；证据以检查基准日2026-01-14现场与系统记录为准'),
 ('关键项口径', '关键项=影响开业合法性/交易正确性/顾客安全的底线项，任一未达标即红灯延迟开业，不看总达标率'),
 ('门禁口径', '三档互斥穷尽：先判红灯条件，再判绿灯条件，其余为黄灯；黄灯店整改复核通过后可按期开业'),
 ('与促销方案关系', '收银规则配置判定以附件02促销规则（生效时段/适用门店/叠加规则/分摊口径）为预期结果基准'),
]:
    ws4.append([a, b])
autowidth(ws4, [14, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件01_开业大促准备验收规则与检查清单.xlsx')); print('att01 done')

# ================= 7. 附件02 开业大促活动方案与促销规则 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '促销规则'
write_title(ws, '棉朵BloomBaby · 附件02 棉朵之家新店开业大促活动方案与促销规则（开业大促期2026-01-17~01-25 · 六店同开）', 7)
ws.append([])
hdr = ['规则编号', '规则名称', '规则内容', '生效时段', '适用门店', '叠加规则', '分摊口径']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
PROMO_RULES = [
 ['PR-01', '开业阶梯满减', '单笔满¥299减¥50；满¥599减¥120（取最高档，不循环不累计）', '2026-01-17 09:00~01-25 22:00', '六家新店（MD-101~MD-106）', '与会员95折可叠加（先折后减）；与券类互斥取优；秒杀品不参与', '按商品金额占比分摊至单品，退货按分摊后实付价退款'],
 ['PR-02', '开业满赠礼', '单笔商品金额满¥399赠开业礼（棉柔巾礼盒）1份，每单限1份，每店每日限量200份', '2026-01-17 09:00~01-25 22:00', '六家新店', '独立于所有价格优惠，按促销价合计判定，用券/满减不影响赠品资格', '赠品不分摊价格，库存联动扣减'],
 ['PR-03', '新人开卡礼券', '新注册会员即赠¥30无门槛券1张，每会员限1张', '发券2026-01-17起；核销期2026-01-17~02-17', '六家新店+线上商城通用', '归属券类，与满减互斥取优；可与会员95折同用（先折后券）', '券抵减金额不分摊，整单抵减'],
 ['PR-04', '会员95折', '会员购全场正价商品享95折（秒杀品除外）', '2026-01-17 09:00起长期有效', '六家新店', '最先适用，可与满减或券叠加（先折后减/先折后券）', '折扣额按商品直接计，无需分摊'],
 ['PR-05', '开业限时秒杀', '开业前3天每日10:00/15:00/20:00三场，每场12个秒杀SKU', '2026-01-17~01-19 每日三场', '六家新店', '秒杀品不参与满减/会员折扣/券，且不计入满减门槛与分摊基数', '不参与任何分摊'],
]
for r in PROMO_RULES:
    ws.append(r)
autowidth(ws, [9, 14, 46, 26, 22, 40, 34]); wrap_all(ws, 4)

ws2 = wb.create_sheet('门店参数表')
ws2.append(['门店编码', '门店简称', '店型', '赠品预算量(份)', '宣传品预算(套)', '试用装预算(份)', '会员物料(套)',
            '活动SKU数', '买赠SKU数', '开业3天预测销量(件)', '每班编制下限(人)', '总编制人次(3天×2班)', '总部支援人数', '全员人数', '应持证管理人数'])
style_header(ws2, 1, 15)
for s in STORES:
    ws2.append([s[0], s[1], s[4], s[5], s[6], s[7], s[8], ACT_SKU, GIFT_SKU, s[9], s[10], s[10] * 6, s[11], s[12], s[13]])
autowidth(ws2, [10, 12, 9, 14, 13, 13, 12, 10, 10, 18, 14, 17, 12, 10, 14]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('活动SKU清单180个')
ws3.append(['SKU编码', '品名', '类目', '日常价(¥)', '开业大促价(¥)', '是否买赠SKU', '赠品绑定']); style_header(ws3, 1, 7)
SKU_FAMS = [
 ('NB-DB', '纸尿裤', 89.0), ('FW', '湿巾', 19.9), ('BF', '奶瓶喂养', 69.0), ('BS', '床品家居', 159.0),
 ('TK', '玩具早教', 99.0), ('CM', '洗护个护', 49.0), ('CS', '安全出行', 399.0), ('FM', '辅食电器', 199.0),
]
sku_rows = []
idx = 0
while len(sku_rows) < ACT_SKU:
    fam, cat, base = SKU_FAMS[idx % len(SKU_FAMS)]
    n = idx // len(SKU_FAMS) + 1
    code = '%s-%02d' % (fam, n)
    price = round(base * (1 + (idx % 5) * 0.25), 1)
    promo = round(price * 0.8, 1)
    is_gift = '是' if idx % 6 == 0 else '否'      # 180/6=30个买赠SKU
    sku_rows.append([code, '%s%s系列%02d' % ('棉朵', cat, n), cat, price, promo, is_gift,
                     '棉柔巾礼盒' if is_gift == '是' else '—'])
    idx += 1
for r in sku_rows:
    ws3.append(r)
assert sum(1 for r in sku_rows if r[5] == '是') == GIFT_SKU
autowidth(ws3, [11, 22, 10, 11, 13, 12, 12]); wrap_all(ws3, 2)
ws4 = wb.create_sheet('口径说明')
ws4.append(['说明项', '内容']); style_header(ws4, 1, 2)
for a, b in [
 ('规则口径', 'PR-01~PR-05为收银POS配置测试（附件05）的预期结果基准；生效时段/适用门店/叠加规则/分摊口径以本表为准'),
 ('门店参数口径', '赠品/宣传品/试用装/会员物料预算量为物料到位验收（M02~M05）的分母；预测销量为库存深度（M07）分母；编制人次为排班覆盖率（H01）分母'),
 ('SKU清单口径', '180个活动SKU为价签更换（P01）应更换全集；其中30个买赠SKU为赠品绑定标识（P06）核对全集'),
]:
    ws4.append([a, b])
autowidth(ws4, [14, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, '附件02_开业大促活动方案与促销规则.xlsx')); print('att02 done')

# ================= 8. 附件03 物料到位与库存检查记录 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '物料到位明细'
write_title(ws, '棉朵BloomBaby · 附件03 物料到位与库存检查记录（检查日%s · 检查员姜莱）' % CHK_DATE.isoformat(), 9)
ws.append([])
hdr = ['门店编码', '门店简称', '检查项', '指标', '基数/应达', '实际值', '比率/倍数', '检查时间', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
MAT_ROWS = [
 ('M01', '主题物料安装', '已安装类数/应装类数', '类'),
 ('M02', '促销赠品到店', '到店份数/预算份数', '份'),
 ('M03', '宣传品到店', '到店套数/预算套数', '套'),
 ('M04', '会员招募物料', '到齐套数/预算套数', '套'),
 ('M05', '试用装到店', '到店份数/预算份数', '份'),
 ('M08', '陈列道具安装', '已装组数/应装组数', '组'),
]
for sid in S_ORDER:
    for code, label, unit_desc, unit in MAT_ROWS:
        ev = EV[sid][code]
        note = ''
        if sid == 'MD-101' and code == 'M05':
            note = '纸尿裤试用装供应商第二批在途，01-15到货'
        if sid == 'MD-102' and code == 'M03':
            note = '吊旗补印中，01-15到店'
        if sid == 'MD-103' and code == 'M03':
            note = 'DM单印刷量不足，海报第二批未发货'
        if sid == 'MD-105' and code == 'M02':
            note = '开业礼棉柔巾礼盒2箱运输破损拒收，补发在途'
        if sid == 'MD-106' and code == 'M03':
            note = '宣传品物流延误，预计01-16到店'
        if sid == 'MD-106' and code == 'M05':
            note = '试用装配送错仓，调拨中'
        ws.append([sid, SP[sid]['short'], label, unit_desc, ev['denom'], ev['numer'],
                   '%.3f' % ev['ratio'], '2026-01-14 ' + ('10:%02d' % (10 + S_ORDER.index(sid) * 7)), note])
autowidth(ws, [10, 12, 16, 22, 10, 10, 10, 16, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('库存与耗材')
ws2.append(['门店编码', '门店简称', '活动商品库存(件)', '开业3天预测销量(件)', '库存深度(倍)',
            '耗材备货量(套)', '日均预估用量(套)', '备货天数(天)', '备注']); style_header(ws2, 1, 9)
for sid in S_ORDER:
    m7 = EV[sid]['M07']; m6 = EV[sid]['M06']
    ws2.append([sid, SP[sid]['short'], m7['numer'], m7['denom'], '%.2f' % m7['ratio'],
                m6['numer'], m6['daily'], '%.1f' % m6['ratio'],
                '库存含在途已到货部分' if sid == 'MD-101' else ''])
autowidth(ws2, [10, 12, 16, 19, 12, 14, 15, 12, 24]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('计量口径', '比率=实际值/基数，基数取自附件02门店参数表；库存深度=活动商品库存件数/开业3天预测销量；备货天数=耗材备货量/日均预估用量'),
 ('取数口径', '到店数量以仓库实收+系统入账孰低为准；在途未到店不计入；库存含已到货在途入库部分'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_物料到位与库存检查记录.xlsx')); print('att03 done')

# ================= 9. 附件04 人员排班与培训记录 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '开业3天排班明细'
write_title(ws, '棉朵BloomBaby · 附件04 人员排班与培训记录（开业3天2026-01-17~01-19 · 检查员穆清 · 检查日%s）' % CHK_DATE.isoformat(), 10)
ws.append([])
hdr = ['门店编码', '日期', '班次', '编制下限(人)', '排班人数', '受训促销专员在岗', '收银岗人数', '高峰双收银', '值班经理/店长', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in ROSTER:
    note = ''
    if r['sid'] == 'MD-104' and r['promotor'] == 0:
        note = '促销专员1人离职未补岗，该班次无受训促销专员'
    if r['sid'] == 'MD-104' and r['dual'] == '否':
        note = '收银员1人请假未替补，高峰时段仅单收银台'
    ws.append([r['sid'], r['date'].isoformat(), r['shift'], r['need'], r['staffed'], r['promotor'],
               r['cashier'], r['dual'], r['duty'], note])
autowidth(ws, [10, 12, 16, 12, 10, 15, 11, 11, 14, 40]); wrap_all(ws, 4)

ws2 = wb.create_sheet('培训资质与支援汇总')
ws2.append(['门店编码', '门店简称', '全员人数', '完成培训人数', '培训完成率', '应持证管理人数', '已持证人数', '持证率',
            '总部支援应到', '已确认到岗', '到岗确认率', '备注']); style_header(ws2, 1, 12)
for sid in S_ORDER:
    h6 = EV[sid]['H06']; h2 = EV[sid]['H02']; h5 = EV[sid]['H05']
    note = ''
    if sid == 'MD-102':
        note = '值班经理张某开业专项培训补考未过，01-15复训'
    if sid == 'MD-103':
        note = '总部支援1人行程未确认'
    if sid == 'MD-104':
        note = '支援2人未确认；5名新入职兼职未完成促销规则测评'
    if sid == 'MD-106':
        note = '培训组织滞后，5人未完成测评'
    ws2.append([sid, SP[sid]['short'], h6['denom'], h6['numer'], '%.3f' % h6['ratio'],
                h2['denom'], h2['numer'], '%.3f' % h2['ratio'],
                h5['denom'], h5['numer'], '%.3f' % h5['ratio'], note])
autowidth(ws2, [10, 12, 10, 13, 11, 14, 11, 9, 12, 12, 12, 42]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('排班口径', '开业3天每天2班次（早班09:00-16:30/晚班16:00-22:00，交接重叠30分钟），共6班次/店；排班覆盖率=排班人次合计/编制人次合计'),
 ('高峰口径', '高峰时段=10:00-12:00/15:00-17:00/19:00-21:00；高峰双收银=该班次高峰时段两收银台均有人在岗'),
 ('持证口径', '应持证=店长+值班经理；持证=完成开业大促专项培训并测评合格（促销规则/收银异常处置/客流管控）'),
 ('培训口径', '全员含专职与兼职；完成培训=参加促销话术与活动规则培训并测评≥80分'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_人员排班与培训记录.xlsx')); print('att04 done')

# ================= 10. 附件05 价签与收银系统检查记录 =================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '价签检查汇总'
write_title(ws, '棉朵BloomBaby · 附件05 价签与收银系统检查记录（检查日%s · 价签检查员季安然/收银检查员高光远）' % CHK_DATE.isoformat(), 12)
ws.append([])
hdr = ['门店编码', '门店简称', '应更换价签SKU', '已更换SKU', '更换完成率', '抽查数', '抽查一致数', '抽查准确率',
       '旧签残留/双签处数', '爆炸贴抽查正确/抽查数', '扫码一致/抽扫数', '赠品标识已绑/买赠SKU']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sid in S_ORDER:
    p1, p2, p3, p4, p5, p6 = (EV[sid][c] for c in ['P01', 'P02', 'P03', 'P04', 'P05', 'P06'])
    note_row = [sid, SP[sid]['short'], p1['denom'], p1['numer'], '%.3f' % p1['ratio'],
                p2['denom'], p2['numer'], '%.3f' % p2['ratio'], p3['numer'],
                '%d/%d' % (p4['numer'], p4['denom']), '%d/%d' % (p5['numer'], p5['denom']),
                '%d/%d' % (p6['numer'], p6['denom'])]
    ws.append(note_row)
autowidth(ws, [10, 12, 14, 11, 11, 8, 11, 11, 16, 19, 15, 19]); wrap_all(ws, 4)
ws1b = wb.create_sheet('价签问题明细')
ws1b.append(['门店编码', '问题类型', '问题描述', '位置/范围', '记录时间']); style_header(ws1b, 1, 5)
for r in [
 ['MD-105', '价签未更换', '促销价签更换进度滞后：180个活动SKU已更换165个，15个未更换（玩具早教区9个/洗护个护区6个）', '玩具早教区/洗护个护区', '2026-01-14 15:20'],
 ['MD-105', '进度原因', '价签打印设备故障半天，更换人力仅1人', '全店', '2026-01-14 15:25'],
 ['MD-106', '旧签残留', '旧价签残留/一品双签4处：纸尿裤货架2处/湿巾端架1处/玩具堆头1处', '纸尿裤区/湿巾区/玩具区', '2026-01-14 16:05'],
 ['MD-102', '赠品标识', '买赠SKU赠品提示标识缺2个（TK-01/TK-07）', '玩具早教区', '2026-01-14 11:40'],
 ['MD-103', '赠品标识', '买赠SKU赠品提示标识缺2个（FW-03/CM-05）', '湿巾区/洗护区', '2026-01-14 12:10'],
 ['MD-101', '爆炸贴表述', '1处爆炸贴写"满300减50"应为"满299减50"，与方案门槛不符', '入口堆头', '2026-01-14 10:30'],
]:
    ws1b.append(r)
autowidth(ws1b, [10, 12, 62, 22, 16]); wrap_all(ws1b, 2)

ws2 = wb.create_sheet('收银POS测试明细')
ws2.append(['门店编码', '用例编号', '所属检查项', '用例名称', '预期结果', '测试结果', '实测说明']); style_header(ws2, 1, 7)
ITEM_CN = {'C01': 'C01满减/满赠', 'C02': 'C02叠加规则', 'C03': 'C03会员券', 'C04': 'C04分摊口径', 'C05': 'C05权限配置'}
for r in POS_ROWS:
    ws2.append([r['sid'], r['case'], ITEM_CN[r['item']], r['name'], r['expect'], r['result'], r['note']])
autowidth(ws2, [10, 10, 14, 52, 26, 9, 46]); wrap_all(ws2, 2)
ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('价签抽查口径', '每店随机抽查50个SKU比对价签与价目表；扫码抽扫30个SKU比对系统价格；爆炸贴/插卡抽30处核对活动表述'),
 ('POS测试口径', '测试用例33个/店（C01=10/C02=8/C03=6/C04=5/C05=4）在门店POS测试模式逐笔实测，预期结果以附件02促销规则为准'),
 ('测试环境', '测试日期2026-01-14，测试流水不进入真实销售；失败用例须整改后复测方可关闭'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件05_价签与收银系统检查记录.xlsx')); print('att05 done')

# ================= 11. deliverable《新店开业大促准备检查验收报告》 =================
GATE_STYLE = {'可开业': '绿灯', '限期整改': '黄灯', '延迟开业': '红灯'}


def fmt_pct(v):
    return '%.1f%%' % (v * 100)


wb = openpyxl.Workbook(); ws = wb.active; ws.title = '验收总览'
write_title(ws, '棉朵BloomBaby · 新店开业大促准备检查验收报告（任务%s · 检查日%s · 开业日%s）' % (TASK_NO, CHK_DATE.isoformat(), OPEN_DATE.isoformat()), 11)
ws.append([])
hdr = ['门店编码', '门店简称', '总得分/25', '总达标率', '物料到位域', '人员排班域', '价签更换域', '收银规则域',
       '关键项未达标', '关键项部分达标', '门禁决策']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sid in S_ORDER:
    g = GATE[sid]
    ws.append([sid, SP[sid]['short'], '%.1f' % g['total'], fmt_pct(g['rate']),
               fmt_pct(g['dom_rate']['物料到位']), fmt_pct(g['dom_rate']['人员排班']),
               fmt_pct(g['dom_rate']['价签更换']), fmt_pct(g['dom_rate']['收银规则配置']),
               len(g['crit_fail']), len(g['crit_part']),
               '%s（%s）' % (g['gate'], GATE_STYLE[g['gate']])])
autowidth(ws, [10, 12, 10, 10, 11, 11, 11, 11, 12, 13, 14]); wrap_all(ws, 4)

ws = wb.create_sheet('逐项判定明细')
write_title(ws, '报告 · 六店×25项逐项判定明细（150项）', 9)
ws.append([])
hdr = ['门店编码', '门店简称', '检查项编号', '验收域', '检查项', '关键项', '计量值', '判定', '得分']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))


def metric_text(sid, it):
    ev = EV[sid][it['code']]
    c = it['code']
    if c == 'M06':
        return '%.1f天（备货%d套/日均%d套）' % (ev['ratio'], ev['numer'], ev['daily'])
    if c == 'M07':
        return '%.2f倍（库存%d件/预测%d件）' % (ev['ratio'], ev['numer'], ev['denom'])
    if c == 'P03':
        return '%d处' % ev['numer']
    if it['kind'] == 'ratio' and 'denom' in ev:
        return '%d/%d=%.3f' % (ev['numer'], ev['denom'], ev['ratio'])
    return str(ev)


for sid in S_ORDER:
    for it in ITEMS:
        st = RESULT[sid][it['code']]
        ws.append([sid, SP[sid]['short'], it['code'], it['domain'], it['name'],
                   '★' if it['crit'] else '', metric_text(sid, it), st, SCORE[st]])
autowidth(ws, [10, 12, 10, 12, 30, 7, 26, 9, 7]); wrap_all(ws, 4)

ws = wb.create_sheet('门店得分卡')
write_title(ws, '报告 · 门店×验收域得分矩阵（得分/项数）', 6)
ws.append([])
hdr = ['门店编码', '物料到位(/8)', '人员排班(/6)', '价签更换(/6)', '收银规则配置(/5)', '总分(/25)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sid in S_ORDER:
    g = GATE[sid]
    ws.append([sid] + ['%.1f' % g['dom_score'][d] for d in DOMS] + ['%.1f' % g['total']])
autowidth(ws, [10, 13, 13, 13, 16, 10]); wrap_all(ws, 4)

ws = wb.create_sheet('整改台账')
write_title(ws, '报告 · 未达标与部分达标整改台账（22项）', 9)
ws.append([])
hdr = ['整改编号', '门店编码', '检查项', '验收域', '关键项', '判定', '偏差事实', '整改要求与责任人', '整改时限']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
FIX_OWNER = {
 'M01': '店长+市场部物料专员', 'M02': '店长+供应链计划员', 'M03': '市场部物料专员', 'M04': '会员运营专员',
 'M05': '供应链计划员', 'M06': '店长', 'M07': '供应链计划员', 'M08': '店长+陈列督导',
 'H01': '店长+人力专员', 'H02': '人力专员+培训经理', 'H03': '店长', 'H04': '店长',
 'H05': '零售运营部支援协调人', 'H06': '培训经理',
 'P01': '店长+价签专员', 'P02': '价签专员', 'P03': '价签专员', 'P04': '市场部物料专员', 'P05': '价签专员', 'P06': '促销专员',
 'C01': '收银系统管理员', 'C02': '收银系统管理员', 'C03': '会员运营+系统管理员', 'C04': '收银系统管理员', 'C05': '收银系统管理员',
}
FIX_DUE_BY_GATE = {'可开业': '2026-01-16 18:00前', '限期整改': '2026-01-16 18:00前复核', '延迟开业': '重新验收前完成'}


def fact_text(sid, it):
    ev = EV[sid][it['code']]
    st = RESULT[sid][it['code']]
    base = '%s：计量值%s，判%s' % (it['name'], metric_text(sid, it), st)
    extra = {
     ('MD-105', 'P01'): '（15个SKU未更换：玩具早教区9个/洗护个护区6个，打印设备故障+人力不足）',
     ('MD-105', 'C01'): '（满赠门槛误配为¥499，用例C01-T07不通过）',
     ('MD-105', 'M02'): '（开业礼2箱运输破损拒收，补发在途）',
     ('MD-106', 'C01'): '（门槛边界/满599档/阶梯互斥3项配置错误，用例C01-T02/T04/T05不通过）',
     ('MD-106', 'C02'): '（秒杀品剔除未配置，用例C02-T04不通过）',
     ('MD-106', 'M03'): '（宣传品物流延误）',
     ('MD-106', 'M05'): '（试用装配送错仓）',
     ('MD-106', 'P03'): '（纸尿裤区2处/湿巾端架1处/玩具堆头1处）',
     ('MD-106', 'H06'): '（培训组织滞后5人未测评）',
     ('MD-104', 'H03'): '（促销专员1人离职未补岗，01-18早班无受训促销专员）',
     ('MD-104', 'H04'): '（01-19晚班收银员请假未替补，高峰单收银台）',
     ('MD-104', 'H05'): '（总部支援5人中2人未确认到岗）',
     ('MD-104', 'H06'): '（5名新入职兼职未完成促销规则测评）',
     ('MD-103', 'M03'): '（DM单印刷量不足+海报第二批未发货）',
     ('MD-103', 'H05'): '（总部支援1人行程未确认）',
     ('MD-103', 'P06'): '（FW-03/CM-05赠品提示标识缺失）',
     ('MD-103', 'C05'): '（赠品手动发放权限误开给普通收银员，权限检查1项不通过）',
     ('MD-102', 'H02'): '（值班经理1人专项培训补考未过）',
     ('MD-102', 'M03'): '（吊旗补印中01-15到店）',
     ('MD-102', 'P06'): '（TK-01/TK-07赠品提示标识缺失）',
     ('MD-101', 'M05'): '（纸尿裤试用装第二批在途）',
     ('MD-101', 'P04'): '（入口堆头爆炸贴"满300减50"应为"满299减50"）',
    }.get((sid, it['code']), '')
    return base + extra


fix_rows = []
fixn = 0
for sid in S_ORDER:
    for it in ITEMS:
        st = RESULT[sid][it['code']]
        if st == '达标':
            continue
        fixn += 1
        gate = GATE[sid]['gate']
        fix_rows.append(['FIX-%02d' % fixn, sid, it['code'], it['domain'], '★' if it['crit'] else '', st,
                         fact_text(sid, it), FIX_OWNER[it['code']], FIX_DUE_BY_GATE[gate]])
assert len(fix_rows) == 22, len(fix_rows)
for r in fix_rows:
    ws.append(r)
autowidth(ws, [9, 10, 8, 12, 7, 9, 66, 20, 18]); wrap_all(ws, 4)

ws = wb.create_sheet('开业门禁决策')
write_title(ws, '报告 · 开业门禁决策推导链（先红灯→再绿灯→兜底黄灯）', 6)
ws.append([])
hdr = ['门店编码', '门禁决策', '触发规则', '决策推导链', '整改与复验安排', '建议开业日']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for sid in S_ORDER:
    g = GATE[sid]
    if g['gate'] == '延迟开业':
        trig = 'GO-R06红灯：' + ('；'.join(['关键项%s未达标' % c for c in g['crit_fail']]) if g['crit_fail'] else '')
        if g['rate'] < 0.80:
            trig += ('；' if trig else '') + '总达标率%.1f%%<80%%' % (g['rate'] * 100)
        chain = '关键项未达标%s项（%s）；总达标率%s' % (len(g['crit_fail']), '+'.join(g['crit_fail']) if g['crit_fail'] else '无', fmt_pct(g['rate']))
        fixplan = '全面整改后重新验收；验收通过前不得开业'
        suggest = {'MD-105': '2026-01-19（价签更换完成后复验）', 'MD-106': '2026-01-21（收银规则重配+全量复测+人员补训后复验）'}[sid]
    elif g['gate'] == '可开业':
        trig = 'GO-R07绿灯：四条件同时满足'
        chain = '无关键项未达标；关键项部分达标%d项≤1；总达标率%s≥92%%；四域达标率均≥85%%' % (len(g['crit_part']), fmt_pct(g['rate']))
        fixplan = '一般项遗留问题%s前闭环' % FIX_DUE
        suggest = '2026-01-17（按期开业）'
    else:
        reasons = []
        if g['rate'] < 0.92:
            reasons.append('总达标率%s<92%%' % fmt_pct(g['rate']))
        low_doms = [d for d in DOMS if g['dom_rate'][d] < 0.85]
        if low_doms:
            reasons.append('%s域达标率%s<85%%' % ('/'.join(low_doms), '/'.join(fmt_pct(g['dom_rate'][d]) for d in low_doms)))
        trig = 'GO-R08黄灯：' + '；'.join(reasons)
        chain = '无关键项未达标且总达标率%s≥80%%（不触发红灯）；不满足绿灯（%s）' % (fmt_pct(g['rate']), '；'.join(reasons))
        fixplan = '%s前完成整改并复核通过，可按原计划开业；复核不通过转延迟开业' % FIX_DUE
        suggest = '2026-01-17（整改复核通过后按期开业）'
    ws.append([sid, '%s（%s）' % (g['gate'], GATE_STYLE[g['gate']]), trig, chain, fixplan, suggest])
autowidth(ws, [10, 13, 44, 52, 40, 30]); wrap_all(ws, 4)

ws = wb.create_sheet('收银与价签专项')
write_title(ws, '报告 · 收银POS失败用例与价签重点问题专项', 5)
ws.append([])
ws.append(['门店编码', '用例编号/问题', '预期/标准', '实测/现状', '整改方向']); style_header(ws, ws.max_row, 5)
for r in POS_ROWS:
    if r['result'] == '不通过':
        fix_dir = {'C01': '按附件02 PR-01/PR-02重新配置门槛与阶梯互斥并全量复测',
                   'C02': '配置秒杀品剔除规则并复测叠加矩阵',
                   'C05': '回收普通收银员赠品手动发放权限并复测4项权限检查'}[r['item']]
        ws.append([r['sid'], r['case'] + ' ' + r['name'], r['expect'], r['note'], fix_dir])
for r in [
 ['MD-105', 'P01 促销价签更换滞后', '开业前完成率100%', '已更换165/180=91.7%，15个SKU未更换', '增援2人+备用打印机，01-15完成更换并复核'],
 ['MD-106', 'P03 旧签残留/一品双签4处', '残留0处', '纸尿裤区2处/湿巾端架1处/玩具堆头1处', '全场巡场清除并建立双人复核'],
]:
    ws.append(r)
autowidth(ws, [10, 46, 24, 50, 40]); wrap_all(ws, 4)

ws = wb.create_sheet('口径与复核说明')
write_title(ws, '报告 · 口径说明与复核清单', 2)
ws.append([])
ws.append(['项目', '内容']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('判定口径', '25项/店独立判定：达标=1.0/部分达标=0.5/未达标=0；总达标率=得分合计/25；域达标率=域得分/域项数'),
 ('门禁口径', 'GO-R06红灯优先：任一关键项未达标或总达标率<80%→延迟开业；GO-R07绿灯：无关键项未达标+关键项部分达标≤1+总达标率≥92%+四域均≥85%→可开业；其余→限期整改'),
 ('决策结果', '可开业2店（MD-101杭州西溪/MD-102上海前滩）；限期整改2店（MD-103南京江宁/MD-104成都高新）；延迟开业2店（MD-105武汉光谷/MD-106西安曲江）'),
 ('关键案例', 'MD-105总达标率92.0%达绿灯线但关键项P01未达标，按GO-R05一票否决判红灯——门禁决策不能只看总达标率'),
 ('复核清单', '①150项判定可由附件03/04/05计量值套附件01标准复算 ②POS失败用例与附件05测试明细一一对应 ③域得分/总分/达标率可由逐项判定明细加总复算 ④门禁决策推导链见"开业门禁决策"表'),
 ('数据来源', '全部结论可由附件01~05独立复算；检查基准日2026-01-14，报告经复核人梁建波签发'),
]:
    ws.append([a, b])
autowidth(ws, [12, 120]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '新店开业大促准备检查验收报告.xlsx')); print('deliverable done')

# ================= 12. stats.json =================
stats = dict(
    task_no=TASK_NO, check_date=CHK_DATE.isoformat(), open_date=OPEN_DATE.isoformat(),
    fix_due=FIX_DUE, promo_period='2026-01-17~2026-01-25', stores=6, items_per_store=25,
    domains={d: len(DOM_ITEMS[d]) for d in DOMS}, crit_items=CRIT_ITEMS,
    activity_sku=ACT_SKU, gift_sku=GIFT_SKU, pos_cases_per_store=33,
    gates={sid: dict(store=SP[sid]['full'], total=round(GATE[sid]['total'], 2),
                     rate=round(GATE[sid]['rate'], 4),
                     dom_rate={d: round(GATE[sid]['dom_rate'][d], 4) for d in DOMS},
                     crit_fail=GATE[sid]['crit_fail'], crit_part=GATE[sid]['crit_part'],
                     decision=GATE[sid]['gate']) for sid in S_ORDER},
    decision_dist={g: sum(1 for sid in S_ORDER if GATE[sid]['gate'] == g) for g in ['可开业', '限期整改', '延迟开业']},
    item_status={(sid + '|' + it['code']): RESULT[sid][it['code']] for sid in S_ORDER for it in ITEMS},
    noncompliant_items=len(fix_rows),
    pos_fail_cases={sid: sorted(POS_FAIL.get(sid, {}).keys()) for sid in S_ORDER if POS_FAIL.get(sid)},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
