#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
棉朵母婴跨境平台BloomBaby 黑五+网一周推荐流量品类×人群交叉分布分析 任务数据生成器
任务：7709037506008813348 推荐搜索算法运营工作流 > 分析推荐流量分布（wave07 T5）
场景：黑五+网一复盘窗口 2025-11-25~12-01（7天），168行=7天×6品类×4人群分层，
      品类×人群交叉渗透/TGI偏好/长尾单元格/隐藏需求格/日结构异常核查，
      为双12（12-08~12-14）人群×品类精细化运营提供依据。
与参考题(7705057304764927779)差异：交叉维度=品类×人群而非流量位×类目；
      人群分层运营对标（曝光/GMV占比目标缺口）；长尾单元格+隐藏需求格双判定；
      双峰大促形态（黑五+网一）；日结构异常按"人群/品类占比健康区间"判定而非单日系数偏差。
生成：
  attachments/附件01_黑五网一周推荐流量品类×人群明细.xlsx（168行）
  attachments/附件02_指标口径与人群分层定义.xlsx（TR-01~09+人群定义）
  attachments/附件03_人群画像与运营目标对标表.xlsx（4人群目标）
  attachments/附件04_品类运营参数与战略角色.xlsx（6品类）
  attachments/附件05_大促日历预期系数与运营事件.xlsx（系数/健康区间/事件3条）
  deliverables/黑五网一周推荐流量品类×人群交叉分布分析报告.xlsx（7个工作表）
  tmp/stats.json
判定口径（附件02权威）：
  TR-01 CTR=点击/曝光；CVR=下单/点击；RPM=GMV/曝光×1000；AOV=GMV/下单；
       曝光/GMV占比分母=全站合计
  TR-03 人群内渗透率=cell曝光/该人群总曝光；品类渗透率=cell曝光/该品类总曝光
  TR-04 TGI=人群内品类GMV占比÷全站品类GMV占比×100（<30显著弱需求）
  TR-05 Top3集中度+品类HHI（>0.18高集中）
  TR-06 长尾单元格=CTR<全站CTR×55%，或曝光占比<0.8%且CTR<全站CTR×65%
  TR-07 隐藏需求格=曝光占比<0.8%且CTR≥全站CTR×90%
  TR-08 日异常=链式预期偏差>±8%，或人群/品类日占比超附件05健康区间；已登记事件可解释=预期内
  TR-09 人群对标=实际占比-目标占比，曝光缺口<-1.0pp判渗透不足
"""
import json, math, os, sys

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)
_BASE = os.path.dirname(os.path.dirname(_PKG))
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE

CATS = ['奶粉辅食', '纸尿裤湿巾', '喂养用品', '家居寝具', '洗护用品', '玩具早教']
PERS = ['孕期家庭', '0-1岁新生家庭', '1-3岁幼儿家庭', '3-6岁学龄前家庭']
PERS_DEF = {
 '孕期家庭': '宝宝月龄<0（孕期/备孕标签命中），待产囤货需求',
 '0-1岁新生家庭': '宝宝0~12月龄，奶粉/纸尿裤/喂养刚需核心人群',
 '1-3岁幼儿家庭': '宝宝12~36月龄，辅食/拉拉裤/早教玩具需求',
 '3-6岁学龄前家庭': '宝宝36~72月龄，玩具/家居/洗护需求，小月龄品类需求弱',
}
# 品类基础日曝光（kPV/日，趋势系数前）
BASE_E = {
 '奶粉辅食':  [300, 1400, 980, 260],
 '纸尿裤湿巾': [140, 1750, 1150, 90],
 '喂养用品':  [220, 960, 620, 80],
 '家居寝具':  [260, 480, 520, 250],
 '洗护用品':  [190, 640, 560, 230],
 '玩具早教':  [60, 280, 820, 860]}
CTR = {
 '奶粉辅食':  [.075, .106, .092, .048],
 '纸尿裤湿巾': [.068, .118, .096, .043],
 '喂养用品':  [.084, .102, .078, .049],
 '家居寝具':  [.096, .072, .079, .064],
 '洗护用品':  [.079, .088, .085, .071],
 '玩具早教':  [.096, .064, .098, .107]}
CVR = {
 '奶粉辅食':  [.056, .068, .059, .034],
 '纸尿裤湿巾': [.049, .075, .062, .028],
 '喂养用品':  [.062, .066, .051, .030],
 '家居寝具':  [.058, .046, .050, .042],
 '洗护用品':  [.052, .057, .055, .046],
 '玩具早教':  [.065, .042, .058, .066]}
AOV_BASE = {'奶粉辅食': 62, '纸尿裤湿巾': 38, '喂养用品': 34, '家居寝具': 58, '洗护用品': 22, '玩具早教': 44}
DAYS = ['2025-11-25', '2025-11-26', '2025-11-27', '2025-11-28', '2025-11-29', '2025-11-30', '2025-12-01']
DAYS_S = ['11-25', '11-26', '11-27', '11-28', '11-29', '11-30', '12-01']
WD = ['周二', '周三', '周四·感恩节', '周五·黑五', '周六', '周日', '周一·网一']
COEF = [.88, .90, .95, 1.75, 1.15, 1.10, 1.55]   # 全站日曝光预期系数（相对基线1.00）
# 已登记运营事件（附件05 EV-01~03）
EVENTS = [
 ('EV-01', '2025-11-27 14:00-18:00', '孕期人群定向推送资源位重复投放（push双发）',
  '孕期家庭全部品类曝光放大（约+62%），CTR稀释（约-18%）；已定位并于11-28恢复，属投放事故'),
 ('EV-02', '2025-11-29 00:00起', '纸尿裤湿巾类目资源位由首页第2位下调至第5位（双12预热位让渡）',
  '纸尿裤湿巾×全人群曝光约-30%，持续至11-30；运营主动动作'),
 ('EV-03', '2025-12-01 全天', '网一玩具早教类目加权+30%（大促排播动作）',
  '玩具早教×全人群曝光+30%，预期内动作'),
]
# 人群/品类日曝光占比健康区间（附件05权威，由窗口内正常日校准）
P_BAND = {'孕期家庭': (8.5, 9.5), '0-1岁新生家庭': (40.0, 43.0),
          '1-3岁幼儿家庭': (34.0, 36.5), '3-6岁学龄前家庭': (12.5, 15.0)}
C_BAND = {'奶粉辅食': (21.0, 24.0), '纸尿裤湿巾': (22.0, 24.5), '喂养用品': (13.0, 15.5),
          '家居寝具': (11.0, 13.0), '洗护用品': (11.5, 13.5), '玩具早教': (14.0, 18.0)}
# 人群运营目标（附件03权威）
P_TARGET = {
 '孕期家庭':     {'mau': '86万', 'exp_t': 8.0, 'gmv_t': 8.5, 'focus': '家居寝具/喂养用品/洗护用品（待产囤货）',
                  'res': '双12待产清单专题位+push专题2档'},
 '0-1岁新生家庭': {'mau': '214万', 'exp_t': 41.0, 'gmv_t': 48.0, 'focus': '奶粉辅食/纸尿裤湿巾/喂养用品',
                  'res': '双12奶粉纸尿裤满减日主资源位'},
 '1-3岁幼儿家庭': {'mau': '196万', 'exp_t': 35.0, 'gmv_t': 32.0, 'focus': '玩具早教/纸尿裤湿巾/奶粉辅食',
                  'res': '双12拉拉裤+早教玩具组合位'},
 '3-6岁学龄前家庭': {'mau': '128万', 'exp_t': 15.0, 'gmv_t': 12.5, 'focus': '玩具早教/家居寝具/洗护用品',
                  'res': '双12玩具专场+圣诞预热位'}}
# 品类运营参数（附件04权威）
CAT_PARAM = {
 '奶粉辅食':  {'band': '45-89 USD', 'aov': 62, 'margin': '中毛利', 'role': 'GMV压舱石（全站GMV第一来源）',
              'plan': '双12奶粉满减日+跨境保税仓直发'},
 '纸尿裤湿巾': {'band': '28-52 USD', 'aov': 38, 'margin': '中低毛利', 'role': '高频复购引流款',
              'plan': '双12囤货装主推，资源位11-29已让渡（EV-02）'},
 '喂养用品':  {'band': '24-46 USD', 'aov': 34, 'margin': '中高毛利', 'role': '中腰部利润款',
              'plan': '双12喂养套装（奶瓶+辅食机）组合位'},
 '家居寝具':  {'band': '42-78 USD', 'aov': 58, 'margin': '高毛利', 'role': '待产/换季高客单款',
              'plan': '双12待产清单专题位+床垫直降'},
 '洗护用品':  {'band': '15-32 USD', 'aov': 22, 'margin': '中毛利', 'role': '长尾培育款（提频低客单）',
              'plan': '双12连带推荐位（纸尿裤/喂养加购后链路）'},
 '玩具早教':  {'band': '32-68 USD', 'aov': 44, 'margin': '高毛利', 'role': '节点增量款（网一/圣诞/年货）',
              'plan': '网一加权已执行（EV-03），双12玩具专场+圣诞预热'}}


def noise(di, ci, pi):
    return 1 + 0.035 * math.sin(di * 7 + ci * 3 + pi)


# ============ 生成168行明细 ============
ROWS = []
for di, d in enumerate(DAYS):
    for ci, c in enumerate(CATS):
        for pi, p in enumerate(PERS):
            e = BASE_E[c][pi] * 1000 * COEF[di] * noise(di, ci, pi)
            ctr = CTR[c][pi]
            if d == '2025-11-27' and pi == 0:
                e *= 1.62; ctr *= 0.82                    # EV-01 孕期定向包重复投放
            if d in ('2025-11-29', '2025-11-30') and c == '纸尿裤湿巾':
                e *= 0.70                                  # EV-02 资源位下调
            if d == '2025-12-01' and c == '玩具早教':
                e *= 1.30                                  # EV-03 网一玩具加权
            exp = int(round(e))
            clk = int(round(exp * ctr * (1 + 0.02 * math.sin(di * 5 + ci + pi))))
            od = int(round(clk * CVR[c][pi]))
            gmv = round(od * AOV_BASE[c] * (1 + 0.05 * math.sin(ci * 2 + pi)), 2)
            ROWS.append({'date': d, 'cat': c, 'persona': p, 'exp': exp, 'clk': clk, 'od': od, 'gmv': gmv})
assert len(ROWS) == 168

TOT_E = sum(r['exp'] for r in ROWS); TOT_C = sum(r['clk'] for r in ROWS)
TOT_O = sum(r['od'] for r in ROWS); TOT_G = round(sum(r['gmv'] for r in ROWS), 2)
FULL_CTR = TOT_C / TOT_E


def agg(key=None, val=None):
    f = [r for r in ROWS if (key is None or r[key] == val)]
    return (sum(r['exp'] for r in f), sum(r['clk'] for r in f),
            sum(r['od'] for r in f), round(sum(r['gmv'] for r in f), 2))


# 人群聚合
P_STAT = {}
for p in PERS:
    e, c_, o, g = agg('persona', p)
    P_STAT[p] = {'exp': e, 'clk': c_, 'od': o, 'gmv': g,
                 'exp_sh': e / TOT_E * 100, 'gmv_sh': g / TOT_G * 100,
                 'ctr': c_ / e * 100, 'cvr': o / c_ * 100,
                 'rpm': g / e * 1000, 'aov': g / o}
# 品类聚合
C_STAT = {}
for c in CATS:
    e, c_, o, g = agg('cat', c)
    C_STAT[c] = {'exp': e, 'clk': c_, 'od': o, 'gmv': g,
                 'exp_sh': e / TOT_E * 100, 'gmv_sh': g / TOT_G * 100,
                 'ctr': c_ / e * 100, 'cvr': o / c_ * 100,
                 'rpm': g / e * 1000, 'aov': g / o}
# 单元格聚合
CELL = {}
for c in CATS:
    for p in PERS:
        f = [r for r in ROWS if r['cat'] == c and r['persona'] == p]
        e = sum(r['exp'] for r in f); c_ = sum(r['clk'] for r in f)
        o = sum(r['od'] for r in f); g = round(sum(r['gmv'] for r in f), 2)
        pg = P_STAT[p]['gmv']; cg = C_STAT[c]['gmv']
        CELL[(c, p)] = {'exp': e, 'clk': c_, 'od': o, 'gmv': g,
                        'exp_sh': e / TOT_E * 100, 'gmv_sh': g / TOT_G * 100,
                        'ctr': c_ / e * 100, 'cvr': o / c_ * 100, 'rpm': g / e * 1000,
                        'p_in_pen': e / P_STAT[p]['exp'] * 100,   # 人群内渗透率
                        'c_in_pen': e / C_STAT[c]['exp'] * 100,   # 品类渗透率
                        'tgi': (g / pg) / (cg / TOT_G) * 100}
# 集中度
CAT_GMV_SH = {c: C_STAT[c]['gmv_sh'] for c in CATS}
HHI = sum((v / 100) ** 2 for v in CAT_GMV_SH.values())
TOP3 = sorted(CAT_GMV_SH.items(), key=lambda x: -x[1])[:3]
TOP3_SH = sum(v for _, v in TOP3)
# 长尾格（TR-06）与隐藏需求格（TR-07）
LT = [(c, p) for (c, p), v in CELL.items()
      if v['ctr'] < FULL_CTR * 100 * 0.55 or (v['exp_sh'] < 0.8 and v['ctr'] < FULL_CTR * 100 * 0.65)]
GEM = [(c, p) for (c, p), v in CELL.items() if v['exp_sh'] < 0.8 and v['ctr'] >= FULL_CTR * 100 * 0.90]
LT = sorted(LT, key=lambda x: CATS.index(x[0])); GEM = sorted(GEM)
LT_E = sum(CELL[k]['exp'] for k in LT); LT_G = round(sum(CELL[k]['gmv'] for k in LT), 2)
# 日聚合 + 链式预期偏差（TR-08）
D_STAT = []
prev = None
for di, d in enumerate(DAYS):
    e, c_, o, g = agg('date', d)
    expect = prev * COEF[di] / COEF[di - 1] if prev else None
    dev = (e / expect - 1) * 100 if expect else None
    D_STAT.append({'date': DAYS_S[di], 'exp': e, 'clk': c_, 'od': o, 'gmv': g,
                   'expect': expect, 'dev': dev, 'ctr': c_ / e * 100})
    prev = e
# 人群×日占比 / 品类×日占比
PD_SHARE = {d: {p: sum(r['exp'] for r in ROWS if r['date'] == dd and r['persona'] == p) /
                sum(r['exp'] for r in ROWS if r['date'] == dd) * 100 for p in PERS}
            for d, dd in zip(DAYS_S, DAYS)}
CD_SHARE = {d: {c: sum(r['exp'] for r in ROWS if r['date'] == dd and r['cat'] == c) /
                sum(r['exp'] for r in ROWS if r['date'] == dd) * 100 for c in CATS}
            for d, dd in zip(DAYS_S, DAYS)}
# 异常核查结果
P_ABN = [(d, p, PD_SHARE[d][p]) for d in DAYS_S for p in PERS
         if not (P_BAND[p][0] <= PD_SHARE[d][p] <= P_BAND[p][1])]
C_ABN = [(d, c, CD_SHARE[d][c]) for d in DAYS_S for c in CATS
         if not (C_BAND[c][0] <= CD_SHARE[d][c] <= C_BAND[c][1])]
# P4 小月龄错配量化
P4_LT_E = (CELL[('奶粉辅食', '3-6岁学龄前家庭')]['exp'] +
           CELL[('纸尿裤湿巾', '3-6岁学龄前家庭')]['exp'] + CELL[('喂养用品', '3-6岁学龄前家庭')]['exp'])
P4_LT_G = round(CELL[('奶粉辅食', '3-6岁学龄前家庭')]['gmv'] +
                CELL[('纸尿裤湿巾', '3-6岁学龄前家庭')]['gmv'] + CELL[('喂养用品', '3-6岁学龄前家庭')]['gmv'], 2)
P4_LT_RPM = P4_LT_G / P4_LT_E * 1000
P4_TOY_RPM = CELL[('玩具早教', '3-6岁学龄前家庭')]['rpm']
OPP_COST = round(P4_LT_E * (P4_TOY_RPM - P4_LT_RPM) / 1000)

# ============ 断言（数字自洽锚点） ============
assert TOT_E == 108006053 and TOT_C == 10014822 and TOT_O == 615094 and TOT_G == 27291801.76
assert round(FULL_CTR * 100, 2) == 9.27
assert [round(P_STAT[p]['exp_sh'], 2) for p in PERS] == [9.56, 41.23, 35.28, 13.93]
assert [round(P_STAT[p]['gmv_sh'], 2) for p in PERS] == [7.88, 48.70, 31.85, 11.56]
assert [round(C_STAT[c]['gmv_sh'], 2) for c in CATS] == [33.37, 24.25, 10.16, 10.51, 4.91, 16.81]
assert round(HHI, 4) == 0.2222 and round(TOP3_SH, 1) == 74.4
assert LT == [('奶粉辅食', '3-6岁学龄前家庭'), ('纸尿裤湿巾', '3-6岁学龄前家庭'), ('喂养用品', '3-6岁学龄前家庭')]
assert GEM == [('玩具早教', '孕期家庭')]
assert round(LT_E / TOT_E * 100, 2) == 3.23 and round(LT_G / TOT_G * 100, 2) == 1.03
assert sorted((d, p) for d, p, _ in P_ABN) == [('11-27', '0-1岁新生家庭'), ('11-27', '1-3岁幼儿家庭'), ('11-27', '孕期家庭')]
assert sorted((d, c) for d, c, _ in C_ABN) == [('11-29', '纸尿裤湿巾'), ('11-30', '纸尿裤湿巾'), ('12-01', '玩具早教')]
assert [round(v['dev'], 1) for v in D_STAT[1:]] == [0.1, 5.7, -5.2, -7.3, -0.2, 12.8]
assert round(CELL[('玩具早教', '3-6岁学龄前家庭')]['tgi']) == 455
assert round(CELL[('家居寝具', '孕期家庭')]['tgi']) == 312
assert round(CELL[('纸尿裤湿巾', '3-6岁学龄前家庭')]['tgi']) == 4
print('ALL ASSERT PASS | total exp', TOT_E, 'gmv', TOT_G, '| LT', len(LT), 'GEM', len(GEM))
print('P_ABN', P_ABN); print('C_ABN', C_ABN)
print('P4_LT exp', P4_LT_E, 'gmv', P4_LT_G, 'rpm', round(P4_LT_RPM, 1), 'vs toy', round(P4_TOY_RPM, 1), 'opp', OPP_COST)

F1 = lambda x: f'{x:.1f}'
F2 = lambda x: f'{x:.2f}'
FMT = lambda x: f'{x:,}'

# ============ 附件01 明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '品类×人群日明细'
write_title(ws, '棉朵BloomBaby · 算法运营 · 附件01 黑五+网一周推荐流量品类×人群明细（2025-11-25~12-01，168行）', 7)
ws.append(['口径说明：①窗口=2025-11-25~12-01共7天，行粒度=日期×品类×人群分层；②人群分层口径见附件02 TR-02（按宝宝年龄标签归属，未命中标签流量不计入本表）；③曝光/点击为PV口径，下单数为归因口径（点击末次触点归因），GMV为USD；④11-27孕期人群存在已登记投放事件（附件05 EV-01）、11-29~30纸尿裤资源位下调（EV-02）、12-01玩具网一加权（EV-03），明细为实际发生值。', '', '', '', '', '', '', ''])
# 加购列=点击×品类级加购率系数（装饰列，不参与复算断言）
ADDCART = {'奶粉辅食': .38, '纸尿裤湿巾': .41, '喂养用品': .35, '家居寝具': .30, '洗护用品': .33, '玩具早教': .36}
ws.append(['日期', '品类', '人群分层', '曝光PV', '点击PV', '加购PV', '下单数', 'GMV(USD)'])
style_header(ws, 3, 8)
for r in ROWS:
    ws.append([r['date'], r['cat'], r['persona'], r['exp'], r['clk'],
               int(round(r['clk'] * ADDCART[r['cat']])), r['od'], r['gmv']])
ws.append(['合计', '全站（6品类×4人群×7天）', '', TOT_E, TOT_C,
           sum(int(round(r['clk'] * ADDCART[r['cat']])) for r in ROWS), TOT_O, TOT_G])
autowidth(ws, [12, 12, 15, 11, 11, 10, 9, 12]); wrap_all(ws)
ws.append([]); ws.append(['口径', '指标公式见附件02 TR-01；人群/品类占比健康区间见附件05；本表168行+1行合计，任何聚合维度可由本表独立复算。'])
wb.save(os.path.join(ATT, '附件01_黑五网一周推荐流量品类×人群明细.xlsx'))

# ============ 附件02 指标口径与人群分层定义 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '指标口径与判定规则'
write_title(ws, '棉朵BloomBaby · 附件02 指标口径与人群分层定义（TR-01~09，权威口径）', 3)
ws.append(['口径说明：①本附件为流量分布分析唯一权威口径，报告结论须引用规则编号；②占比类指标分母一律为全站合计；③金额一律USD。', '', ''])
ws.append(['规则编号', '规则名称', '规则内容'])
style_header(ws, 3, 3)
for r in [
 ('TR-01', '基础指标口径', 'CTR=点击PV/曝光PV；CVR=下单数/点击PV；RPM=GMV(USD)/曝光PV×1000；AOV=GMV/下单数；曝光占比分母=全站推荐曝光PV合计；GMV占比分母=全站推荐GMV合计；下单数=点击末次触点归因口径'),
 ('TR-02', '人群分层定义', '孕期家庭=宝宝月龄<0（孕期/备孕标签）；0-1岁新生家庭=宝宝0~12月龄；1-3岁幼儿家庭=宝宝12~36月龄；3-6岁学龄前家庭=宝宝36~72月龄；按用户宝宝年龄标签归属，未命中标签的推荐流量不计入本报表'),
 ('TR-03', '双向渗透率', '人群内渗透率=单元格曝光PV/该人群总曝光PV（回答"该人群流量流向了哪些品类"）；品类渗透率=单元格曝光PV/该品类总曝光PV（回答"该品类流量来自哪些人群"）'),
 ('TR-04', 'TGI品类偏好指数', 'TGI=(人群内品类GMV占比)÷(全站品类GMV占比)×100；TGI>100=该人群对该品类相对偏好，<100=相对弱需求，<30=显著弱需求'),
 ('TR-05', '集中度口径', 'TopN品类GMV占比=GMV前N品类合计GMV占比；品类HHI=Σ(品类GMV占比)²（占比用小数）；HHI>0.18判高集中、0.10~0.18判中集中、<0.10判分散'),
 ('TR-06', '长尾单元格判定', '以品类×人群单元格（7日合计）为对象：满足①CTR<全站CTR均值×55%，或②曝光占全站比<0.8%且CTR<全站CTR均值×65%，即判长尾单元格；统计长尾格数量、合计曝光占比与合计GMV占比'),
 ('TR-07', '隐藏需求格判定', '品类×人群单元格（7日合计）：曝光占全站比<0.8%且CTR≥全站CTR均值×90%，判隐藏需求/渗透不足格，列为扩量候选'),
 ('TR-08', '日趋势核查方法', '全站日曝光链式预期=前一日实际曝光×当日预期系数÷前一日预期系数（预期系数见附件05大促日历表）；实际vs预期偏差>±8%列入核查；人群/品类日曝光占比超出附件05健康区间即判结构异常；能被附件05已登记运营事件解释的区间外波动标记为"预期内"，未解释者判异常并量化影响'),
 ('TR-09', '人群运营对标', '人群实际曝光占比/GMV占比与附件03目标占比对比，缺口=实际-目标（pp）；曝光占比缺口<-1.0pp判渗透不足人群；曝光达标但GMV占比缺口<-0.5pp判低效人群'),
]:
    ws.append(list(r))
autowidth(ws, [10, 18, 118]); wrap_all(ws)
ws2 = wb.create_sheet('人群分层定义')
write_title(ws2, '人群分层定义与画像（TR-02引用）', 4)
ws2.append(['口径说明：人群按宝宝年龄标签唯一归属；月活规模为2025-10平台口径。', '', '', ''])
ws2.append(['人群分层', '宝宝月龄口径', '核心需求', '平台月活规模'])
style_header(ws2, 3, 4)
for p in PERS:
    ws2.append([p, PERS_DEF[p].split('，')[0], PERS_DEF[p].split('，')[1], P_TARGET[p]['mau']])
autowidth(ws2, [15, 22, 44, 13]); wrap_all(ws2)
wb.save(os.path.join(ATT, '附件02_指标口径与人群分层定义.xlsx'))

# ============ 附件03 人群画像与运营目标对标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '人群目标对标'
write_title(ws, '棉朵BloomBaby · 附件03 人群画像与运营目标对标表（黑五+网一周考核口径）', 6)
ws.append(['口径说明：①目标曝光/GMV占比为平台大促前制定的人群运营目标（占全站推荐流量比）；②缺口=实际占比-目标占比（pp），判定见TR-09；③重点运营品类为该人群双12主推方向。', '', '', '', '', ''])
ws.append(['人群分层', '月活规模', '目标曝光占比(%)', '目标GMV占比(%)', '重点运营品类', '双12资源承诺'])
style_header(ws, 3, 6)
for p in PERS:
    t = P_TARGET[p]
    ws.append([p, t['mau'], t['exp_t'], t['gmv_t'], t['focus'], t['res']])
ws.append(['全站合计', '624万', 100.0, 100.0, '—', '—'])
autowidth(ws, [15, 10, 14, 14, 34, 30]); wrap_all(ws)
ws.append([]); ws.append(['备注', '目标占比制定依据=人群月活规模×大促转化基线；双12资源承诺为运营侧已排期动作，实际兑现以双12复盘为准。'])
wb.save(os.path.join(ATT, '附件03_人群画像与运营目标对标表.xlsx'))

# ============ 附件04 品类运营参数与战略角色 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '品类运营参数'
write_title(ws, '棉朵BloomBaby · 附件04 品类运营参数与战略角色（6品类）', 6)
ws.append(['口径说明：①AOV基准为2025-10月均口径，明细行GMV已含±5%价格带内浮动；②战略角色为该品类在平台流量结构中的定位；③双12计划为已排期动作。', '', '', '', '', ''])
ws.append(['品类', '成交价格带', 'AOV基准(USD)', '毛利档', '战略角色', '双12运营计划'])
style_header(ws, 3, 6)
for c in CATS:
    v = CAT_PARAM[c]
    ws.append([c, v['band'], v['aov'], v['margin'], v['role'], v['plan']])
autowidth(ws, [12, 13, 13, 10, 30, 40]); wrap_all(ws)
wb.save(os.path.join(ATT, '附件04_品类运营参数与战略角色.xlsx'))

# ============ 附件05 大促日历/健康区间/运营事件 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '大促日历与预期系数'
write_title(ws, '棉朵BloomBaby · 附件05 大促日历、预期系数与已登记运营事件', 5)
ws.append(['口径说明：①预期系数=当日全站推荐曝光相对基线（1.00=日常水平）的预期倍数，用于TR-08链式预期推算；②本表与附件01按日期关联。', '', '', '', ''])
ws.append(['日期', '星期/节点', '全站流量预期系数', '说明', '是否大促峰值日'])
style_header(ws, 3, 5)
for i, d in enumerate(DAYS):
    ws.append([d, WD[i], COEF[i], '黑五+网一双峰窗口' if i in (3, 6) else ('感恩节' if i == 2 else ''), '是' if i in (3, 6) else '否'])
autowidth(ws, [12, 14, 16, 26, 14]); wrap_all(ws)
ws2 = wb.create_sheet('占比健康区间')
write_title(ws2, '人群/品类日曝光占比健康区间（TR-08判定阈值）', 4)
ws2.append(['口径说明：日曝光占比=该人群/品类当日曝光÷当日全站曝光；超出区间判结构异常；区间由近4周非事件日校准。', '', '', ''])
ws2.append(['维度', '对象', '健康区间下限(%)', '健康区间上限(%)'])
style_header(ws2, 3, 4)
for p in PERS:
    ws2.append(['人群', p, P_BAND[p][0], P_BAND[p][1]])
for c in CATS:
    ws2.append(['品类', c, C_BAND[c][0], C_BAND[c][1]])
autowidth(ws2, [8, 16, 15, 15]); wrap_all(ws2)
ws3 = wb.create_sheet('已登记运营事件')
write_title(ws3, '已登记运营事件（窗口内3条，TR-08异常归因引用）', 4)
ws3.append(['口径说明：能被登记事件解释的占比区间外波动标记"预期内"；未解释者判异常。', '', '', ''])
ws3.append(['事件编号', '时间', '事件内容', '影响范围与说明'])
style_header(ws3, 3, 4)
for r in EVENTS:
    ws3.append(list(r))
autowidth(ws3, [9, 20, 52, 48]); wrap_all(ws3)
wb.save(os.path.join(ATT, '附件05_大促日历预期系数与运营事件.xlsx'))

# ============ 交付物（7个工作表） ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '总览与口径'
write_title(w, '棉朵BloomBaby · 黑五+网一周推荐流量品类×人群交叉分布分析报告（2025-11-25~12-01）', 3)
w.append(['核查口径：TR-01~09（附件02）；健康区间与事件见附件05；人群目标见附件03；金额USD。', '', ''])
w.append(['指标', '数值', '口径'])
style_header(w, 3, 3)
for r in [
 ['分析窗口', '2025-11-25~12-01（7天）', '黑五11-28+网一12-01双峰'],
 ['明细粒度', '168行', '7天×6品类×4人群分层（附件01）'],
 ['全站推荐曝光', FMT(TOT_E) + ' PV', 'TR-01'],
 ['全站点击', FMT(TOT_C) + ' PV', f'CTR {F2(FULL_CTR * 100)}%'],
 ['全站下单', FMT(TOT_O) + ' 单', f'CVR {F2(TOT_O / TOT_C * 100)}%'],
 ['全站GMV', 'USD ' + FMT(TOT_G), f'RPM {F1(TOT_G / TOT_E * 1000)}、AOV {F1(TOT_G / TOT_O)}'],
 ['人群结构', 'P2 41.2% / P3 35.3% / P4 13.9% / P1 9.6%', '曝光占比，P1含11-27事件放大'],
 ['品类集中度', f'Top3={F1(TOP3_SH)}%（奶粉33.4+纸尿裤24.2+玩具16.8），HHI={HHI:.4f}', 'TR-05，HHI>0.18高集中'],
 ['长尾单元格', f'{len(LT)}格（P4×奶粉/纸尿裤/喂养）', f'合计曝光{F2(LT_E / TOT_E * 100)}%→GMV仅{F2(LT_G / TOT_G * 100)}%'],
 ['隐藏需求格', '1格（孕期×玩具早教）', f'曝光0.51%、CTR {F2(CELL[("玩具早教","孕期家庭")]["ctr"])}%≥全站×90%'],
 ['结构异常', '11-27人群占比×3 + 11-29/30纸尿裤占比×2', '12-01玩具占比区间外但已登记=预期内'],
]:
    w.append(list(r))
autowidth(w, [15, 52, 42]); wrap_all(w)

w = wbk.create_sheet('人群分层分布')
write_title(w, '人群分层流量分布与运营对标（TR-09）', 12)
w.append(['口径说明：占比分母=全站合计；缺口=实际-目标(pp)；判定=曝光缺口<-1.0pp渗透不足/曝光达标且GMV缺口<-0.5pp低效。', '', '', '', '', '', '', '', '', '', '', ''])
w.append(['人群分层', '曝光PV', '曝光占比%', 'CTR%', '下单数', 'CVR%', 'GMV(USD)', 'GMV占比%', 'RPM', 'AOV', '目标曝光%/GMV%', '缺口判定'])
style_header(w, 3, 12)
for p in PERS:
    v = P_STAT[p]; t = P_TARGET[p]
    gap_e = v['exp_sh'] - t['exp_t']; gap_g = v['gmv_sh'] - t['gmv_t']
    if gap_e < -1.0:
        judge = f'渗透不足：曝光缺口{gap_e:+.1f}pp、GMV缺口{gap_g:+.1f}pp'
    elif gap_e >= -1.0 and gap_g < -0.5:
        judge = f'低效：曝光达标({gap_e:+.1f}pp)但GMV缺口{gap_g:+.1f}pp'
    else:
        judge = f'达标（曝光{gap_e:+.1f}pp/GMV{gap_g:+.1f}pp）'
    w.append([p, v['exp'], F2(v['exp_sh']), F2(v['ctr']), v['od'], F2(v['cvr']), v['gmv'],
              F2(v['gmv_sh']), F1(v['rpm']), F1(v['aov']), f"{t['exp_t']}/{t['gmv_t']}", judge])
autowidth(w, [15, 11, 10, 8, 9, 8, 12, 10, 8, 7, 14, 44]); wrap_all(w)

w = wbk.create_sheet('品类分布与集中度')
write_title(w, '品类流量分布与集中度（TR-05）', 10)
w.append(['口径说明：占比分母=全站合计；Top3集中度74.4%、HHI=0.2223>0.18判高集中。', '', '', '', '', '', '', '', '', ''])
w.append(['品类', '曝光PV', '曝光占比%', 'CTR%', '下单数', 'GMV(USD)', 'GMV占比%', 'RPM', 'AOV', '战略角色（附件04）'])
style_header(w, 3, 10)
for c in sorted(CATS, key=lambda x: -C_STAT[x]['gmv']):
    v = C_STAT[c]
    w.append([c, v['exp'], F2(v['exp_sh']), F2(v['ctr']), v['od'], v['gmv'],
              F2(v['gmv_sh']), F1(v['rpm']), F1(v['aov']), CAT_PARAM[c]['role']])
w.append([])
w.append(['集中度', f'Top3品类GMV占比={F1(TOP3_SH)}%（奶粉辅食33.40+纸尿裤湿巾24.24+玩具早教16.80）',
          f'品类HHI={HHI:.4f}（>0.18高集中）',
          '洗护用品GMV占比4.91%、RPM 99.3为品类长尾（曝光12.50%仅产4.91%GMV，vs 全站RPM 252.7）', '', '', '', '', '', ''])
autowidth(w, [12, 11, 10, 8, 9, 12, 10, 8, 7, 34]); wrap_all(w)

w = wbk.create_sheet('品类×人群交叉矩阵')
write_title(w, '品类×人群交叉矩阵（24格：曝光占比/CTR/GMV占比/TGI）', 10)
w.append(['口径说明：人群内渗透率=cell曝光÷该人群总曝光（TR-03行读）；品类渗透率=cell曝光÷该品类总曝光（TR-03列读）；TGI=人群内品类GMV占比÷全站品类GMV占比×100（TR-04）。', '', '', '', '', '', '', '', '', ''])
w.append(['品类', '人群', '曝光PV', '曝光占比%', '人群内渗透率%', '品类渗透率%', 'CTR%', 'GMV(USD)', 'GMV占比%', 'TGI'])
style_header(w, 3, 10)
for c in CATS:
    for p in PERS:
        v = CELL[(c, p)]
        w.append([c, p, v['exp'], F2(v['exp_sh']), F2(v['p_in_pen']), F2(v['c_in_pen']),
                  F2(v['ctr']), v['gmv'], F2(v['gmv_sh']), round(v['tgi'])])
autowidth(w, [12, 15, 11, 10, 13, 12, 8, 12, 10, 7]); wrap_all(w)

w = wbk.create_sheet('长尾与隐藏需求格')
write_title(w, '长尾单元格与隐藏需求格（TR-06/07）', 9)
w.append(['口径说明：长尾=CTR<全站CTR×55%（即<5.10%），或曝光占比<0.8%且CTR<全站CTR×65%（即<6.03%）；隐藏需求=曝光占比<0.8%且CTR≥全站CTR×90%（即≥8.35%）。', '', '', '', '', '', '', '', ''])
w.append(['判定', '品类', '人群', '曝光PV', '曝光占比%', 'CTR%', 'GMV(USD)', 'GMV占比%', '说明'])
style_header(w, 3, 9)
for c, p in LT:
    v = CELL[(c, p)]
    w.append(['长尾', c, p, v['exp'], F2(v['exp_sh']), F2(v['ctr']), v['gmv'], F2(v['gmv_sh']),
              f"TGI{round(v['tgi'])}，小月龄品类错配3-6岁人群"])
for c, p in GEM:
    v = CELL[(c, p)]
    w.append(['隐藏需求', c, p, v['exp'], F2(v['exp_sh']), F2(v['ctr']), v['gmv'], F2(v['gmv_sh']),
              'CTR高于全站均值，扩量候选（待产清单安抚玩具/黑白卡）'])
w.append([])
w.append(['长尾合计', '', '', LT_E, F2(LT_E / TOT_E * 100), '', LT_G, F2(LT_G / TOT_G * 100),
          f'3格均为3-6岁×小月龄品类；占P4自身曝光{F1(P4_LT_E / P_STAT["3-6岁学龄前家庭"]["exp"] * 100)}%，RPM {F1(P4_LT_RPM)} vs P4×玩具RPM {F1(P4_TOY_RPM)}（约3.9倍效率差），若改投玩具早教估算机会成本约USD {FMT(OPP_COST)}/周'])
autowidth(w, [9, 12, 15, 11, 10, 8, 12, 10, 72]); wrap_all(w)

w = wbk.create_sheet('日趋势与异常核查')
write_title(w, '日趋势与结构异常核查（TR-08）', 9)
w.append(['口径说明：链式预期=前一日实际×当日系数÷前一日系数；偏差>±8%列核查；占比超附件05健康区间判结构异常；已登记事件可解释=预期内。', '', '', '', '', '', '', '', ''])
w.append(['日期', '节点', '曝光PV', 'CTR%', 'GMV(USD)', '链式预期PV', '偏差%', '人群占比区间外', '品类占比区间外'])
style_header(w, 3, 9)
for v in D_STAT:
    d = v['date']
    p_out = [f"{p} {PD_SHARE[d][p]:.2f}%（区间{P_BAND[p][0]}~{P_BAND[p][1]}）" for p in PERS if not (P_BAND[p][0] <= PD_SHARE[d][p] <= P_BAND[p][1])]
    c_out = [f"{c} {CD_SHARE[d][c]:.2f}%（区间{C_BAND[c][0]}~{C_BAND[c][1]}）" for c in CATS if not (C_BAND[c][0] <= CD_SHARE[d][c] <= C_BAND[c][1])]
    w.append([d, WD[DAYS_S.index(d)], v['exp'], F2(v['ctr']), v['gmv'],
              (int(round(v['expect'])) if v['expect'] else '—'),
              (f"{v['dev']:+.1f}" if v['dev'] is not None else '—'),
              '；'.join(p_out) if p_out else '区间内', '；'.join(c_out) if c_out else '区间内'])
w.append([])
for r in [
 ['异常归因①', '11-27', '孕期家庭13.79%超上限9.5%+4.3pp、0-1岁39.87%与1-3岁33.49%双破下限', 'EV-01孕期定向推送资源位重复投放（14:00-18:00 push双发）：P1曝光约+62%、CTR稀释约-18%；当日P1 CTR降至6.73%（窗口均值7.98%）', '', '', '', '', ''],
 ['异常归因②', '11-29/30', '纸尿裤湿巾占比18.44%/18.56%破下限22.0%', 'EV-02资源位第2→第5位下调：全人群纸尿裤曝光约-30%，挤压部分自然流向玩具（占比17.0%）', '', '', '', '', ''],
 ['预期内③', '12-01', '玩具早教占比19.35%超上限18.0%；全站偏差+12.8%>±8%', 'EV-03网一玩具加权+30%已登记→标记预期内；全站偏差主因该动作，属计划内放量', '', '', '', '', ''],
 ['其余偏差', '11-26 +0.1%/11-28 -5.2%/11-30 -0.2%', '均在±8%阈值内', '预期系数切换近似误差，未见未解释异常', '', '', '', '', ''],
]:
    w.append(list(r))
autowidth(w, [9, 14, 11, 8, 12, 12, 8, 40, 40]); wrap_all(w)

w = wbk.create_sheet('结构问题与双12建议')
write_title(w, '结构性问题清单与双12人群×品类策略建议', 4)
w.append(['口径说明：问题与建议均由附件01明细按TR-01~09复算支撑；金额USD。', '', '', ''])
w.append(['编号', '问题/发现', '量化证据', '双12策略建议'])
style_header(w, 3, 4)
for r in [
 ('Q1', '品类高集中：Top3占GMV74.4%、HHI0.2223高集中；洗护用品品类长尾（曝光12.5%→GMV4.9%、RPM99.3全品类最低）',
  '奶粉33.40%+纸尿裤24.24%+玩具16.80%=74.4%；洗护RPM 99.3 vs 全站RPM 252.8',
  '双12洗护转连带位（纸尿裤/喂养加购后链路），不作独立主投；控制Top3类目占比≤70%'),
 ('Q2', '3-6岁人群错配：P4流量23.2%耗于小月龄长尾格（奶粉/纸尿裤/喂养），RPM81.0 vs P4玩具RPM317.9',
  '长尾3格合计曝光3,484,048（3.23%）→GMV仅282,262（1.03%）；P4×玩具TGI=455',
  'P4人群小月龄品类降权/屏蔽，流量改投玩具+家居+洗护；估算周机会成本USD ' + FMT(OPP_COST)),
 ('Q3', '孕期人群量超效低：曝光9.56%超目标8.0%（+1.6pp），GMV仅7.88%低于目标8.5%；11-27事件放大曝光但CTR稀释',
  'P1 CTR 7.98%为全人群最低；P1×家居TGI=313/喂养149/洗护148为真实需求，P1×纸尿裤TGI=28/奶粉94',
  '双12孕期定向收敛至待产清单品类（家居/喂养/洗护），推堵住双发校验；P1曝光目标回调8.0~8.5%'),
 ('Q4', '3-6岁人群渗透不足：曝光13.93%低于目标15.0%（-1.1pp），GMV 11.61%低于目标12.5%',
  'P4曝光缺口-1.07pp；P4×玩具曝光7.03%但GMV 8.84%效率高',
  '双12玩具专场+圣诞预热位向P4倾斜，P4曝光目标15.0%配流量配额保底'),
 ('Q5', '隐藏需求未供给：孕期×玩具早教曝光仅0.51%但CTR 9.30%≥全站均值',
  'GEM格：曝光554,666（0.51%）、CTR 9.30% vs 全站9.28%',
  '待产清单内嵌安抚玩具/黑白卡/健身架子板块，小步扩量观察CTR保持度'),
 ('Q6', '结构异常敞口：11-27人群占比三破区间（P1+4.3pp/P2/P3破下限）、11-29/30纸尿裤破区间，均依赖事后事件登记',
  'EV-01 P1曝光+62%CTR稀释-18%；EV-02纸尿裤曝光-30%',
  '大促排播变更同步至算法运营事件台账T-1日；定向包双发加系统互斥校验'),
]:
    w.append(list(r))
autowidth(w, [7, 44, 44, 50]); wrap_all(w)
wbk.save(os.path.join(DEL, '黑五网一周推荐流量品类×人群交叉分布分析报告.xlsx'))
print('deliverable saved')

# ============ stats.json ============
stats = {
 'window': '2025-11-25~12-01', 'rows': 168,
 'total': {'exp': TOT_E, 'clk': TOT_C, 'od': TOT_O, 'gmv': TOT_G,
           'ctr': round(FULL_CTR * 100, 4), 'cvr': round(TOT_O / TOT_C * 100, 4),
           'rpm': round(TOT_G / TOT_E * 1000, 1), 'aov': round(TOT_G / TOT_O, 2)},
 'persona': {p: {'exp': P_STAT[p]['exp'], 'exp_sh': round(P_STAT[p]['exp_sh'], 2),
                 'gmv': P_STAT[p]['gmv'], 'gmv_sh': round(P_STAT[p]['gmv_sh'], 2),
                 'ctr': round(P_STAT[p]['ctr'], 2), 'rpm': round(P_STAT[p]['rpm'], 1),
                 'target': [P_TARGET[p]['exp_t'], P_TARGET[p]['gmv_t']]} for p in PERS},
 'cat': {c: {'exp': C_STAT[c]['exp'], 'exp_sh': round(C_STAT[c]['exp_sh'], 2),
             'gmv': C_STAT[c]['gmv'], 'gmv_sh': round(C_STAT[c]['gmv_sh'], 2),
             'ctr': round(C_STAT[c]['ctr'], 2), 'rpm': round(C_STAT[c]['rpm'], 1)} for c in CATS},
 'concentration': {'top3': round(TOP3_SH, 2), 'top3_list': [k for k, _ in TOP3], 'hhi': round(HHI, 4)},
 'long_tail': {'cells': [list(k) for k in LT], 'exp': LT_E, 'exp_sh': round(LT_E / TOT_E * 100, 2),
               'gmv': LT_G, 'gmv_sh': round(LT_G / TOT_G * 100, 2),
               'rpm': round(P4_LT_RPM, 1), 'p4_own_share': round(P4_LT_E / P_STAT['3-6岁学龄前家庭']['exp'] * 100, 1),
               'p4_toy_rpm': round(P4_TOY_RPM, 1), 'opp_cost_usd': OPP_COST},
 'hidden_gem': {'cells': [list(k) for k in GEM],
                'p1_toy': {'exp': CELL[('玩具早教', '孕期家庭')]['exp'],
                           'ctr': round(CELL[('玩具早教', '孕期家庭')]['ctr'], 2)}},
 'tgi_key': {'P4x玩具': round(CELL[('玩具早教', '3-6岁学龄前家庭')]['tgi']),
             'P1x家居': round(CELL[('家居寝具', '孕期家庭')]['tgi']),
             'P1x喂养': round(CELL[('喂养用品', '孕期家庭')]['tgi']),
             'P1x洗护': round(CELL[('洗护用品', '孕期家庭')]['tgi']),
             'P4x纸尿裤': round(CELL[('纸尿裤湿巾', '3-6岁学龄前家庭')]['tgi']),
             'P4x喂养': round(CELL[('喂养用品', '3-6岁学龄前家庭')]['tgi']),
             'P4x奶粉': round(CELL[('奶粉辅食', '3-6岁学龄前家庭')]['tgi']),
             'P2x纸尿裤': round(CELL[('纸尿裤湿巾', '0-1岁新生家庭')]['tgi']),
             'P2x玩具': round(CELL[('玩具早教', '0-1岁新生家庭')]['tgi']),
             'P1x纸尿裤': round(CELL[('纸尿裤湿巾', '孕期家庭')]['tgi'])},
 'daily': {v['date']: {'exp': v['exp'], 'gmv': v['gmv'], 'dev': (round(v['dev'], 1) if v['dev'] is not None else None)} for v in D_STAT},
 'persona_day_share': {d: {p: round(PD_SHARE[d][p], 2) for p in PERS} for d in DAYS_S},
 'cat_day_share': {d: {c: round(CD_SHARE[d][c], 2) for c in CATS} for d in DAYS_S},
 'anomaly': {'persona': [[d, p, round(v, 2)] for d, p, v in P_ABN],
             'cat': [[d, c, round(v, 2)] for d, c, v in C_ABN],
             'band_source': '附件05占比健康区间', 'events': ['EV-01', 'EV-02', 'EV-03']},
}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json saved')
