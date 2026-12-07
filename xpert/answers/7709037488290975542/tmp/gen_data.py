#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037488290975542 检索候选供应商（P1 meta_hit=true）
# 场景：棉朵BloomBaby 无纺布年度集采多渠道寻源（NW-2026-SS）；
# 1688线上检索/展会名录/协会推荐三源并集按USCC去重 → 长名单→初筛(G1~G7)→短名单漏斗，
# 含渠道覆盖率与质量对比 + 短名单配额平衡（每渠道≥2家）+ 边界判例。
# 全部派生数字由本脚本重算：去重合并/品类匹配/门槛归因/评分排序/配额替换/渠道通过率。

import json
import os
import sys
from collections import OrderedDict
from datetime import date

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

TID = '7709037488290975542'
BASE = date(2025, 11, 1)
FOUND_CUT = date(2022, 11, 1)          # G3 成立≥3年：成立日期≤2022-11-01
ENV_CUT = date(2026, 6, 30)            # G5 环评有效期≥2026-06-30（覆盖首年供货）
CAPITAL_MIN = 500                      # G4 注册资本≥500万元
ALLOW_PROV = {'浙江', '江苏', '上海', '山东', '广东'}   # G2 目标区域
SHORT_N = 6                            # 每品类入围6家
QUOTA_MIN = 2                          # 每渠道≥2家
CHANNELS = ['1688', '展会', '协会']
MEMBER_OK = {'正式会员', '理事单位', '副理事长单位'}     # G7 协会佐证
WEIGHTS = OrderedDict([('S1', 0.30), ('S2', 0.20), ('S3', 0.20), ('S4', 0.15), ('S5', 0.15)])

LOTS = {
    'L1': dict(name='纸尿裤面层无纺布', spec='SSS纺粘+热风复合 12~18gsm',
               accept={'纺粘SSS无纺布', '热风无纺布', '热轧复合无纺布'},
               year_need=3600, month_need=300, first_order=12,
               price_lo=12500, price_hi=14500, lead_target=35, moq_req=10),
    'L2': dict(name='湿巾基材无纺布', spec='水刺无纺布 40~60gsm',
               accept={'水刺无纺布'},
               year_need=1800, month_need=150, first_order=6,
               price_lo=15800, price_hi=18200, lead_target=30, moq_req=5),
}

GATES = [
    ('G1', '品类对口', '供应商主营无纺布品类标签须与需求品类承接标签集有交集（纺粘SSS/热风/热轧复合→L1；水刺→L2；熔喷/针刺土工/覆膜/织造面料等相邻类目不匹配）'),
    ('G2', '目标区域', '注册地须在目标物流半径内：浙江/江苏/上海/山东/广东五省（市）'),
    ('G3', '成立年限', '成立日期≤2022-11-01（基准日2025-11-01回推满3年），按日期精确计算不按整数年份'),
    ('G4', '注册资本', '注册资本≥500万元'),
    ('G5', '证照有效', '营业执照状态=在营；环评批复有效期≥2026-06-30（覆盖首年供货期）；具备ISO9001'),
    ('G6', '黑名单与失信', '不在附件05黑名单，且无失信被执行记录；渠道背书不免除本门槛'),
    ('G7', '渠道佐证', '任一渠道可信佐证：1688深度验厂=是，或展会现场核验=是，或协会会员等级≥正式会员；单一无任何佐证的条目落选'),
]

GATE_ORDER = ['G1', 'G2', 'G3', 'G4', 'G5', 'G6', 'G7']

# ---------------- 供应商主数据（38家唯一供应商，渠道出现见ch1688/expo/assoc字段） ----------------
# fields: code/name/alias(渠道显示名差异)/uscc/tags/prov/city/founded/capital(万元)/biz/env_expire/iso/
#         certs(增值认证{OEKO-TEX,FDA,GRS})/blacklist/dishonest/ch1688/expo/assoc/price(元/吨)/lead(天)/cap(吨/月)/coop/moq(吨)
S = []
def sup(code, name, uscc, tags, prov, city, founded, capital, biz, env, iso, certs,
        bl, dh, c1688, expo, assoc, price, lead, cap, coop, moq, alias=None):
    S.append(dict(code=code, name=name, uscc=uscc, tags=tags, prov=prov, city=city,
                  founded=founded, capital=capital, biz=biz, env=env, iso=iso,
                  certs=certs, bl=bl, dh=dh, c1688=c1688, expo=expo, assoc=assoc,
                  price=price, lead=lead, cap=cap, coop=coop, moq=moq, alias=alias or {}))

def c8(kw, qj, sj, rate, moq):   # 1688: keyword/实力商家/深度验厂/回头率%/起订量
    return dict(keyword=kw, qj=qj, sj=sj, rate=rate, moq=moq)

def ep(expo_name, booth, check):  # 展会: 展会名/展位/现场核验
    return dict(expo=expo_name, booth=booth, check=check)

def aso(batch, level, letter):  # 协会: 推荐批次/会员等级/推荐函号
    return dict(batch=batch, level=level, letter=letter)

CINTE = 'CINTE 2025中国国际产业用纺织品及非织造布展览会'
ANEX = 'ANEX 2025亚洲非织造布及深加工展'

# ---- L1 通过8家 ----
sup('NW-01', '恒纤无纺材料有限公司', '91330400MA29A1001X',
    ['纺粘SSS无纺布', '热风无纺布'], '浙江', '嘉兴', date(2016, 5, 12), 2000, '在营', date(2027, 3, 31), True,
    ['OEKO-TEX', 'FDA'], False, False,
    c8('SSS无纺布 纸尿裤面层', True, True, 32, 5), ep(CINTE, 'E7-B102', True), None,
    13800, 25, 500, 'A', 5, {'1688': '恒纤无纺实力工厂店'})
sup('NW-02', '柔盾新材料科技有限公司', '91320600MA30B2202Y',
    ['纺粘SSS无纺布'], '江苏', '南通', date(2017, 9, 1), 1500, '在营', date(2026, 12, 31), True,
    ['OEKO-TEX'], False, False,
    c8('SSS无纺布 热风复合', True, True, 28, 8), ep(CINTE, 'E7-B215', True), None,
    12900, 30, 400, 'B', 8)
sup('NW-03', '云柔科技有限公司', '91440600MA31C3303Z',
    ['热轧复合无纺布', '纺粘SSS无纺布'], '广东', '佛山', date(2018, 2, 20), 1200, '在营', date(2027, 6, 30), True,
    ['OEKO-TEX', 'FDA', 'GRS'], False, False,
    None, ep(CINTE, 'E6-A308', True), None,
    14500, 32, 360, None, 4)
sup('NW-04', '沪纤工贸有限公司', '91310100MA32D4404A',
    ['纺粘SSS无纺布'], '上海', '上海', date(2019, 7, 15), 500, '在营', date(2027, 1, 31), True,
    [], False, False,
    c8('热风无纺布 面层', False, True, 21, 3), None, None,
    12300, 28, 320, None, 3)
sup('NW-05', '洁维无纺制品有限公司', '91330100MA33E5505B',
    ['热风无纺布'], '浙江', '杭州', date(2015, 11, 30), 800, '在营', date(2026, 9, 30), True,
    ['OEKO-TEX', 'GRS'], False, False,
    None, ep(CINTE, 'E7-B330', True), None,
    13300, 35, 250, 'C', 5)
sup('NW-06', '锦诚纺材有限公司', '91370200MA34F6606C',
    ['纺粘SSS无纺布'], '山东', '青岛', date(2022, 11, 1), 600, '在营', date(2026, 6, 30), True,
    ['FDA'], False, False,
    None, None, aso('2025-H2', '理事单位', 'CATIA-2025-118'),
    15000, 40, 300, 'B', 4)
sup('NW-07', '博纺实业有限公司', '91330600MA35G7707D',
    ['纺粘SSS无纺布', '热风无纺布'], '浙江', '绍兴', date(2014, 3, 8), 3000, '在营', date(2026, 10, 31), True,
    ['OEKO-TEX'], False, False,
    c8('SSS无纺布 热风面层', True, True, 35, 6), None, aso('2025-H2', '正式会员', 'CATIA-2025-122'),
    16000, 45, 210, None, 6)
sup('NW-08', '安柔卫材科技有限公司', '91320500MA36H8808E',
    ['热风无纺布'], '江苏', '苏州', date(2020, 5, 19), 1000, '在营', date(2027, 4, 30), True,
    ['OEKO-TEX', 'FDA'], False, False,
    c8('热风无纺布 纸尿裤', True, True, 26, 5), ep(CINTE, 'E6-A412', True), None,
    14200, 50, 180, 'C', 5)
# ---- L1 落选12家 ----
sup('NW-09', '新禾纤材有限公司', '91330500MA37J9909F',
    ['纺粘SSS无纺布'], '浙江', '湖州', date(2024, 3, 15), 800, '在营', date(2027, 5, 31), True,
    ['OEKO-TEX'], False, False,
    c8('SSS无纺布 面层材料', True, True, 19, 5), None, aso('2025-H1', '正式会员', 'CATIA-2025-089'),
    14000, 30, 350, None, 5)
sup('NW-10', '苏源无纺科技有限公司', '91320200MA38K1010G',
    ['热风无纺布', '纺粘SSS无纺布'], '江苏', '无锡', date(2016, 8, 22), 499, '在营', date(2026, 11, 30), True,
    ['FDA'], False, False,
    c8('热风无纺布 面层', True, True, 24, 4), None, None,
    13900, 28, 400, None, 4)
sup('NW-11', '皖纤材料有限公司', '91340100MA39L1111H',
    ['纺粘SSS无纺布'], '安徽', '合肥', date(2017, 1, 10), 1000, '在营', date(2027, 2, 28), True,
    ['OEKO-TEX'], False, False,
    None, ep(ANEX, 'A3-C118', True), None,
    13600, 26, 380, 'B', 5)
sup('NW-12', '闽纤科技有限公司', '91350500MA40M1212J',
    ['热风无纺布'], '福建', '泉州', date(2015, 4, 18), 900, '在营', date(2026, 8, 31), True,
    [], False, False,
    c8('热风无纺布 面层复合', True, True, 22, 6), None, None,
    14100, 30, 320, None, 6)
sup('NW-13', '绿洲无纺材料有限公司', '91330300MA41N1313K',
    ['纺粘SSS无纺布'], '浙江', '温州', date(2018, 12, 5), 1100, '在营', date(2025, 8, 31), True,
    ['OEKO-TEX'], False, False,
    c8('SSS无纺布 面层', True, True, 30, 5), None, None,
    13700, 30, 360, 'B', 5)
sup('NW-14', '澄纺材料有限公司', '91320400MA42P1414L',
    ['热轧复合无纺布'], '江苏', '常州', date(2019, 6, 30), 700, '在营', date(2027, 3, 31), False,
    ['OEKO-TEX'], False, False,
    c8('热轧复合无纺布', True, True, 20, 5), None, None,
    14200, 34, 300, None, 5)
sup('NW-15', '富丽无纺材料有限公司', '91440100MA43Q1515M',
    ['纺粘SSS无纺布'], '广东', '广州', date(2013, 10, 25), 1800, '在营', date(2026, 12, 31), True,
    ['OEKO-TEX', 'FDA'], True, False,
    None, ep(ANEX, 'A3-C201', True), aso('2025-H1', '副理事长单位', 'CATIA-2025-031'),
    13400, 30, 450, None, 5, {'协会': '广州富丽无纺'})
sup('NW-16', '甬纺工贸有限公司', '91330200MA44R1616N',
    ['热风无纺布'], '浙江', '宁波', date(2016, 3, 14), 850, '在营', date(2026, 7, 31), True,
    [], False, True,
    c8('热风无纺布 面层', True, True, 25, 5), None, None,
    14000, 32, 330, 'C', 5)
sup('NW-17', '鲁纤无纺科技有限公司', '91370300MA45S1717P',
    ['纺粘SSS无纺布'], '山东', '淄博', date(2018, 9, 9), 1300, '在营', date(2027, 1, 31), True,
    ['OEKO-TEX'], False, False,
    c8('SSS无纺布', False, False, 18, 6), None, None,
    13500, 28, 340, None, 6)
sup('NW-18', '冀纺实业有限公司', '91130600MA46T1818Q',
    ['纺粘SSS无纺布'], '河北', '保定', date(2014, 7, 7), 1500, '在营', date(2026, 10, 31), True,
    ['FDA'], False, False,
    None, ep(ANEX, 'A2-D105', True), aso('2025-H2', '正式会员', 'CATIA-2025-140'),
    13900, 30, 400, 'B', 5)
sup('NW-19', '豫纤科技有限公司', '91410700MA47U1919R',
    ['热风无纺布'], '河南', '新乡', date(2017, 12, 1), 950, '在营', date(2026, 9, 30), True,
    ['OEKO-TEX'], False, False,
    None, None, aso('2025-H1', '正式会员', 'CATIA-2025-096'),
    13800, 30, 360, None, 5)
sup('NW-28', '盛禾复合材料有限公司', '91330700MA57Z2828K',
    ['热轧复合无纺布'], '浙江', '金华', date(2019, 4, 11), 1050, '在营', date(2027, 2, 28), True,
    ['OEKO-TEX'], False, False,
    None, ep(ANEX, 'A2-D220', False), None,
    14100, 33, 290, None, 5)
# ---- L2 通过8家 ----
sup('NW-20', '沁柔水刺科技有限公司', '91330500MA48V2020S',
    ['水刺无纺布'], '浙江', '湖州', date(2015, 6, 18), 2200, '在营', date(2027, 5, 31), True,
    ['OEKO-TEX', 'FDA', 'GRS'], False, False,
    c8('水刺无纺布 湿巾基材', True, True, 38, 4), ep(CINTE, 'E5-C118', True), aso('2025-H2', '副理事长单位', 'CATIA-2025-015'),
    16900, 20, 260, 'A', 4, {'1688': '沁柔母婴基材工厂店'})
sup('NW-21', '蓓柔卫材科技有限公司', '91440100MA49W2121T',
    ['水刺无纺布'], '广东', '广州', date(2016, 10, 10), 1600, '在营', date(2026, 11, 30), True,
    ['OEKO-TEX', 'FDA'], False, False,
    c8('水刺无纺布 湿巾', True, True, 29, 5), ep(CINTE, 'E5-C230', True), None,
    17200, 25, 200, 'B', 5)
sup('NW-22', '清涟无纺科技有限公司', '91320200MA50X2222U',
    ['水刺无纺布'], '江苏', '无锡', date(2018, 8, 15), 900, '在营', date(2027, 1, 31), True,
    ['OEKO-TEX'], False, False,
    None, None, aso('2025-H1', '正式会员', 'CATIA-2025-074'),
    15800, 28, 150, None, 4)
sup('NW-23', '柔水坊无纺制品有限公司', '91330200MA51Y2323V',
    ['水刺无纺布'], '浙江', '宁波', date(2019, 3, 22), 750, '在营', date(2026, 8, 31), True,
    ['OEKO-TEX', 'GRS'], False, False,
    None, ep(CINTE, 'E5-C305', True), None,
    17800, 30, 120, None, 4)
sup('NW-24', '淼源卫材科技有限公司', '91370700MA52Z2424W',
    ['水刺无纺布'], '山东', '潍坊', date(2017, 5, 5), 1100, '在营', date(2026, 12, 31), True,
    [], False, False,
    c8('水刺无纺布 基材', True, True, 23, 5), None, None,
    19000, 35, 180, 'C', 5)
sup('NW-25', '泓纺新材料有限公司', '91441900MA53A2525X',
    ['水刺无纺布'], '广东', '东莞', date(2016, 2, 29), 1300, '在营', date(2027, 3, 31), True,
    ['FDA'], False, False,
    None, ep(CINTE, 'E5-C318', True), aso('2025-H2', '理事单位', 'CATIA-2025-133'),
    18200, 40, 105, None, 5)
sup('NW-26', '蓝沁材料科技有限公司', '91330100MA54B2626Y',
    ['水刺无纺布'], '浙江', '杭州', date(2020, 9, 16), 600, '在营', date(2026, 10, 31), True,
    ['OEKO-TEX'], False, False,
    c8('水刺无纺布 湿巾基材', True, True, 17, 4), None, None,
    17500, 45, 100, None, 4)
sup('NW-27', '净源纺材有限公司', '91310100MA55C2727Z',
    ['水刺无纺布'], '上海', '上海', date(2018, 11, 11), 1400, '在营', date(2027, 6, 30), True,
    ['OEKO-TEX', 'FDA'], False, False,
    None, ep(CINTE, 'E5-C402', True), aso('2025-H1', '正式会员', 'CATIA-2025-107'),
    19900, 30, 90, 'B', 4)
# ---- L2 落选6家 ----
sup('NW-29', '楚纤水刺科技有限公司', '91420100MA58D2929C',
    ['水刺无纺布'], '湖北', '武汉', date(2016, 4, 20), 1200, '在营', date(2027, 4, 30), True,
    ['OEKO-TEX'], False, False,
    None, ep(ANEX, 'A3-C310', True), None,
    17000, 25, 160, 'B', 4)
sup('NW-30', '新秀无纺科技有限公司', '91331000MA59E3030D',
    ['水刺无纺布'], '浙江', '台州', date(2023, 6, 1), 700, '在营', date(2026, 9, 30), True,
    [], False, False,
    c8('水刺无纺布', True, True, 15, 4), None, None,
    16500, 28, 140, None, 4)
sup('NW-31', '苏涟水刺材料有限公司', '91320900MA60F3131E',
    ['水刺无纺布'], '江苏', '盐城', date(2018, 1, 30), 300, '在营', date(2027, 2, 28), True,
    ['OEKO-TEX'], False, False,
    c8('水刺无纺布 基材', True, True, 18, 3), None, None,
    17600, 30, 130, None, 3)
sup('NW-32', '粤水无纺科技有限公司', '91442000MA61G3232F',
    ['水刺无纺布'], '广东', '中山', date(2015, 8, 8), 900, '吊销', date(2026, 6, 30), True,
    ['FDA'], False, False,
    None, None, aso('2025-H2', '正式会员', 'CATIA-2025-156'),
    16800, 26, 170, None, 4)
sup('NW-33', '鲁源水刺科技有限公司', '91370600MA62H3333G',
    ['水刺无纺布'], '山东', '烟台', date(2017, 7, 14), 1000, '在营', date(2026, 11, 30), True,
    ['OEKO-TEX'], False, True,
    None, ep(ANEX, 'A2-D318', True), None,
    17300, 30, 150, 'C', 4)
sup('NW-34', '浙水纺材有限公司', '91330500MA63J3434H',
    ['水刺无纺布'], '浙江', '湖州', date(2019, 12, 9), 650, '在营', date(2027, 1, 31), True,
    [], False, False,
    c8('水刺无纺布 湿巾', False, False, 14, 4), None, None,
    16800, 30, 160, None, 4)
# ---- G1 双落选4家 ----
sup('NW-35', '盾熔滤材科技有限公司', '91330100MA64K3535I',
    ['熔喷无纺布'], '浙江', '杭州', date(2020, 3, 30), 800, '在营', date(2027, 3, 31), True,
    ['FDA'], False, False,
    c8('熔喷布 过滤材料', True, True, 20, 8), None, None,
    22000, 30, 200, None, 8)
sup('NW-36', '磐固土工材料有限公司', '91320300MA65L3636J',
    ['针刺无纺布（土工）'], '江苏', '徐州', date(2014, 6, 6), 2000, '在营', date(2026, 12, 31), True,
    [], False, False,
    None, ep(ANEX, 'A1-E112', True), None,
    9800, 30, 500, None, 10)
sup('NW-37', '膜丰复合材料有限公司', '91440600MA66M3737K',
    ['覆膜无纺布'], '广东', '佛山', date(2018, 5, 17), 900, '在营', date(2026, 8, 31), True,
    ['OEKO-TEX'], False, False,
    c8('覆膜无纺布 防水', True, True, 16, 6), None, None,
    15600, 30, 220, None, 6)
sup('NW-38', '鲁织布业有限公司', '91371400MA67N3838L',
    ['织造面料（针织布）'], '山东', '德州', date(2012, 9, 27), 1600, '在营', date(2027, 5, 31), True,
    [], False, False,
    None, None, aso('2025-H1', '正式会员', 'CATIA-2025-168'),
    18200, 30, 400, None, 8)

CODE2S = {s['code']: s for s in S}


def channels_of(s):
    ch = []
    if s['c1688']:
        ch.append('1688')
    if s['expo']:
        ch.append('展会')
    if s['assoc']:
        ch.append('协会')
    return ch


def display_name(s, channel):
    return s['alias'].get(channel, s['name'])


def verify_ok(s):
    """G7 渠道佐证：1688深度验厂 / 展会现场核验 / 协会正式会员及以上，任一即可。"""
    if s['c1688'] and s['c1688']['sj']:
        return True
    if s['expo'] and s['expo']['check']:
        return True
    if s['assoc'] and s['assoc']['level'] in MEMBER_OK:
        return True
    return False


def eval_gates(s, lot_id):
    """按G1~G7顺序评估，返回 (pass: bool, fail_gate, fail_reason)。"""
    lot = LOTS[lot_id]
    if not set(s['tags']) & lot['accept']:
        return False, 'G1', f"品类不匹配：主营{('+'.join(s['tags']))}不在{lot_id}承接标签集"
    if s['prov'] not in ALLOW_PROV:
        return False, 'G2', f"注册地{s['prov']}{s['city']}不在江浙沪鲁粤目标区域"
    if s['founded'] > FOUND_CUT:
        yrs = (BASE - s['founded']).days / 365.25
        return False, 'G3', f"成立{s['founded'].isoformat()}仅{yrs:.1f}年<3年"
    if s['capital'] < CAPITAL_MIN:
        return False, 'G4', f"注册资本{s['capital']}万元<500万"
    if s['biz'] != '在营':
        return False, 'G5', f"营业执照状态={s['biz']}"
    if s['env'] < ENV_CUT:
        return False, 'G5', f"环评批复{s['env'].isoformat()}<2026-06-30"
    if not s['iso']:
        return False, 'G5', '无ISO9001质量管理体系认证'
    if s['bl']:
        return False, 'G6', '在附件05黑名单（渠道背书不免除）'
    if s['dh']:
        return False, 'G6', '存在失信被执行记录'
    if not verify_ok(s):
        return False, 'G7', '无任何渠道佐证（1688无深度验厂/展会未现场核验/无协会正式会员）'
    return True, None, '通过'


def s1_score(s, lot):
    p = s['price']
    if p <= lot['price_lo']:
        return 100
    if p <= lot['price_hi']:
        return 85
    if p <= lot['price_hi'] * 1.10:
        return 60
    return 30


def s2_score(s):
    d = s['lead']
    return 100 if d <= 30 else 80 if d <= 40 else 60 if d <= 50 else 30


def s3_score(s, lot):
    need = lot['month_need']
    c = s['cap']
    return 100 if c >= need * 1.2 else 80 if c >= need else 60 if c >= need * 0.7 else 30


def s4_score(s):
    n = len(s['certs'])
    return 100 if n >= 3 else 80 if n == 2 else 60 if n == 1 else 30


def s5_score(s):
    g = s['coop']
    if g == 'A':
        return 100
    if g == 'B':
        return 85
    if g == 'C':
        return 60
    return 70 if len(channels_of(s)) >= 2 else 50


def score_of(s, lot_id):
    lot = LOTS[lot_id]
    parts = OrderedDict([
        ('S1', s1_score(s, lot)), ('S2', s2_score(s)), ('S3', s3_score(s, lot)),
        ('S4', s4_score(s)), ('S5', s5_score(s)),
    ])
    total = round(sum(WEIGHTS[k] * parts[k] for k in parts), 2)
    return parts, total


def apply_quota(passers_scored):
    """passers_scored: [(code, total)] 按分降序。返回(shortlist codes, swap_info)。"""
    ranked = sorted(passers_scored, key=lambda x: (-x[1], x[0]))
    sl = [c for c, _ in ranked[:SHORT_N]]
    rest = ranked[SHORT_N:]
    swaps = []
    for ch in CHANNELS:
        def ch_n(codes):
            return sum(1 for c in codes if ch in channels_of(CODE2S[c]))
        while ch_n(sl) < QUOTA_MIN:
            # 找该渠道得分最高的未入围候选
            cand = next((c for c, _ in rest if ch in channels_of(CODE2S[c]) and c not in sl), None)
            assert cand, f'{ch}渠道无可递补候选'
            # 找短名单中得分最低、不含该渠道、且移除后其他渠道仍≥2的成员
            victim = None
            for c, _ in sorted([(c, t) for c, t in ranked if c in sl], key=lambda x: (x[1], x[0])):
                if ch in channels_of(CODE2S[c]):
                    continue
                trial = [x for x in sl if x != c]
                ok = all(sum(1 for y in trial if o in channels_of(CODE2S[y])) >= QUOTA_MIN
                         for o in CHANNELS if o != ch)
                if ok:
                    victim = c
                    break
            assert victim, f'无可替换成员满足{ch}配额'
            sl.remove(victim)
            sl.append(cand)
            swaps.append(dict(channel=ch, out=victim, inn=cand,
                              out_score=dict(ranked)[victim], in_score=dict(ranked)[cand]))
    order = {c: i for i, (c, _) in enumerate(ranked)}
    sl.sort(key=lambda c: order[c])
    return sl, swaps


def eval_all():
    """全量评估：去重（本脚本即为38家唯一供应商）+ 两品类门槛 + 评分 + 配额。"""
    ev = {}
    for lot_id in LOTS:
        rows = []
        for s in S:
            ok, gate, reason = eval_gates(s, lot_id)
            rec = dict(code=s['code'], ok=ok, gate=gate, reason=reason)
            if ok:
                parts, total = score_of(s, lot_id)
                rec.update(parts=parts, total=total)
            rows.append(rec)
        passers = [(r['code'], r['total']) for r in rows if r['ok']]
        sl, swaps = apply_quota(passers)
        ev[lot_id] = dict(rows=rows, passers=passers, shortlist=sl, swaps=swaps)
    return ev


EVAL = eval_all()


def ch_stats():
    out = OrderedDict()
    for ch in CHANNELS:
        members = [s for s in S if ch in channels_of(s)]
        d = dict(raw=len(members), uniq=len(members))
        pass_total = 0
        match_total = 0
        for lot_id in LOTS:
            matched = [s for s in members if set(s['tags']) & LOTS[lot_id]['accept']]
            passed = [r['code'] for r in EVAL[lot_id]['rows']
                      if r['ok'] and ch in channels_of(CODE2S[r['code']])]
            d[f'{lot_id}_match'] = len(matched)
            d[f'{lot_id}_pass'] = len(passed)
            d[f'{lot_id}_short'] = sum(1 for c in EVAL[lot_id]['shortlist']
                                       if ch in channels_of(CODE2S[c]))
            match_total += len(matched)
            pass_total += len(passed)
        d['match_total'] = match_total
        d['pass_total'] = pass_total
        d['rate'] = round(pass_total / match_total * 100, 1)
        out[ch] = d
    return out


CHST = ch_stats()


def raw_count():
    return {ch: sum(1 for s in S if ch in channels_of(s)) for ch in CHANNELS}


RAW = raw_count()


def write_table(ws, title, headers, rows, widths=None, hdr_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=hdr_row, column=c, value=h)
    style_header(ws, hdr_row, len(headers))
    for r, row in enumerate(rows, hdr_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=hdr_row)
    ws.freeze_panes = ws.cell(row=hdr_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def fmt_tags(s):
    return '、'.join(s['tags'])


# ---------------- 附件 ----------------
def build_attachment1():
    wb, ws = new_book()
    ws.title = '需求参数'
    rows = []
    for lid, lot in LOTS.items():
        rows.append((
            lid, lot['name'], lot['spec'],
            f"年需求{lot['year_need']}吨/月均{lot['month_need']}吨",
            f"首批试单{lot['first_order']}吨",
            f"{lot['price_lo']:,}~{lot['price_hi']:,}元/吨",
            f"供应商起订量≤{lot['moq_req']}吨（首批试单量覆盖）",
            f"交期目标≤{lot['lead_target']}天（评分导向不作硬门槛，超目标降分）",
            '浙江/江苏/上海/山东/广东（含注册地）',
            '必需：ISO9001+环评批复有效期≥2026-06-30+营业执照在营；增值：OEKO-TEX/FDA/GRS',
        ))
    write_table(ws, '棉朵BloomBaby · NW-2026-SS无纺布年度集采寻源 · 附件01 需求参数',
                ['品类编号', '需求品类', '产品规格', '需求量', '首批试单', '目标价带',
                 'MOQ要求', '交期目标', '目标区域', '认证要求'],
                rows, [8, 16, 22, 20, 12, 18, 26, 30, 26, 52])

    ws = wb.create_sheet('口径与配额')
    rows = [
        ('检索基准日', '2025-11-01；成立年限/证照有效期均按该日回推或前推精确判定'),
        ('渠道定义', '三源并行：1688平台线上检索命中（附件02）、产业用纺织品展会参展商名录（附件03-展会）、中国产业用纺织品行业协会推荐名单（附件03-协会）'),
        ('去重规则', '以统一社会信用代码（USCC）为唯一合并键；同一USCC在不同渠道的不同名称（店铺名/简称）判同一家，名称差异不改判'),
        ('门槛顺序', 'G1品类对口→G2目标区域→G3成立年限≥3年→G4注册资本≥500万→G5证照有效→G6黑名单/失信→G7渠道佐证；首个未通过门槛归因'),
        ('入围规则', f'每品类短名单{SHORT_N}家，按加权总分降序；每渠道（1688/展会/协会）覆盖≥{QUOTA_MIN}家为硬约束，不足时以该渠道得分最高未入围候选替换得分最低且移除后其他渠道仍达标的候选'),
        ('评分权重', 'S1价格0.30/S2交期0.20/S3产能0.20/S4认证0.15/S5合作与交叉验证0.15（分档见附件04）'),
        ('MOQ口径', f'全部候选起订量≤首批试单量（L1 {LOTS["L1"]["first_order"]}吨/L2 {LOTS["L2"]["first_order"]}吨）即可承接，故MOQ不作独立门槛，入围后RFQ阶段复核'),
        ('数据噪声声明', '附件02/03为渠道名录原始快照：个别条目存在名称差异（店铺名/简称）、字段口径以附件05名称为准；无字段缺失'),
    ]
    write_table(ws, '口径与配额规则（摘要，完整规则见附件04）',
                ['口径项', '口径内容'], rows, [18, 120])
    save_wb(wb, os.path.join(ATT, '附件01_无纺布寻源需求单.xlsx'))


def build_attachment2():
    headers = ['序号', '店铺名称', '企业名称', '统一社会信用代码', '所在地', '主营标签',
               '成立日期', '注册资本(万元)', '营业执照状态', '环评批复有效期至', 'ISO9001',
               '增值认证', '报价中值(元/吨)', '交期(天)', '月产能(吨)', '起订量(吨)',
               '实力商家', '深度验厂', '回头率(%)', '检索关键词']
    wb2, ws2 = new_book()
    ws2.title = '1688命中列表'
    ws2.cell(row=1, column=1, value='棉朵BloomBaby · NW-2026-SS · 附件02 1688平台检索命中列表（2025-11-01快照）').font = openpyxl.styles.Font(bold=True, size=12)
    ws2.merge_cells('A1:T1')
    ws2.cell(row=2, column=1, value='检索词组：「SSS无纺布」「热风无纺布 纸尿裤面层」「水刺无纺布 湿巾基材」「无纺布 母婴」。命中并进入长名单条目共21条；店铺名为平台显示名，与企业名称差异以USCC为合并键。').font = openpyxl.styles.Font(size=10)
    ws2.merge_cells('A2:T2')
    for c, h in enumerate(headers, 1):
        ws2.cell(row=3, column=c, value=h)
    style_header(ws2, 3, len(headers))
    r = 4
    n = 0
    for s in S:
        if not s['c1688']:
            continue
        n += 1
        c = s['c1688']
        shop = s['alias'].get('1688', f"{s['name'][:2]}**工厂店")
        vals = [n, shop, s['name'], s['uscc'], f"{s['prov']}{s['city']}", fmt_tags(s),
                s['founded'].isoformat(), s['capital'], s['biz'], s['env'].isoformat(),
                '有' if s['iso'] else '无',
                '、'.join(s['certs']) if s['certs'] else '无',
                s['price'], s['lead'], s['cap'], c['moq'],
                '是' if c['qj'] else '否', '是' if c['sj'] else '否', c['rate'], c['keyword']]
        for cc, v in enumerate(vals, 1):
            ws2.cell(row=r, column=cc, value=v)
        r += 1
    autowidth(ws2, [6, 20, 24, 20, 12, 22, 12, 13, 11, 15, 8, 14, 13, 9, 10, 10, 9, 9, 9, 20])
    wrap_all(ws2, min_row=3)
    ws2.freeze_panes = ws2.cell(row=4, column=1)
    save_wb(wb2, os.path.join(ATT, '附件02_1688检索命中列表.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '展会参展商名录'
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NW-2026-SS · 附件03-A 展会参展商名录（CINTE 2025产业用纺织品展 + ANEX 2025亚洲非织造布展）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:S1')
    ws.cell(row=2, column=1, value='两展会无纺布类目参展商中符合母婴基材方向者共17条；现场核验=展位走访+资质影印件核对。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:S2')
    headers = ['序号', '展会名称', '展位号', '企业名称（名录登记）', '统一社会信用代码', '所在地', '主营标签',
               '成立日期', '注册资本(万元)', '营业执照状态', '环评批复有效期至', 'ISO9001',
               '增值认证', '报价中值(元/吨)', '交期(天)', '月产能(吨)', '起订量(吨)', '现场核验', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    n = 0
    for s in S:
        if not s['expo']:
            continue
        n += 1
        e = s['expo']
        vals = [n, e['expo'], e['booth'], display_name(s, '展会'), s['uscc'], f"{s['prov']}{s['city']}",
                fmt_tags(s), s['founded'].isoformat(), s['capital'], s['biz'], s['env'].isoformat(),
                '有' if s['iso'] else '无',
                '、'.join(s['certs']) if s['certs'] else '无',
                s['price'], s['lead'], s['cap'], s['moq'],
                '是' if e['check'] else '否',
                '未现场核验，仅名录登记' if not e['check'] else '']
        for cc, v in enumerate(vals, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    autowidth(ws, [6, 30, 10, 24, 20, 12, 20, 12, 13, 11, 15, 8, 14, 13, 9, 10, 10, 9, 18])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)

    ws = wb.create_sheet('协会推荐名单')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NW-2026-SS · 附件03-B 中国产业用纺织品行业协会推荐名单（2025-H1/H2两批）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:S1')
    ws.cell(row=2, column=1, value='协会推荐共12条；会员等级分为普通会员/正式会员/理事单位/副理事长单位；推荐≠免检，仍须按附件04 G1~G7复核。').font = openpyxl.styles.Font(size=10)
    ws.merge_cells('A2:S2')
    headers = ['序号', '推荐批次', '推荐函编号', '企业名称（名录登记）', '统一社会信用代码', '所在地', '主营标签',
               '成立日期', '注册资本(万元)', '营业执照状态', '环评批复有效期至', 'ISO9001',
               '增值认证', '报价中值(元/吨)', '交期(天)', '月产能(吨)', '起订量(吨)', '会员等级', '推荐理由摘要']
    for c, h in enumerate(headers, 1):
        ws.cell(row=3, column=c, value=h)
    style_header(ws, 3, len(headers))
    r = 4
    n = 0
    reason_map = {
        'NW-06': '纺粘产能稳定、山东区域头部', 'NW-07': '规模企业、双品类覆盖',
        'NW-09': '新锐产能、协会重点培育', 'NW-15': '老牌理事单位（注：另见黑名单记录）',
        'NW-18': '北方区域规模化纺粘产能', 'NW-19': '中原区域热风产能',
        'NW-20': '水刺基材标杆、理事单位', 'NW-22': '江苏水刺专业厂',
        'NW-25': '珠三角水刺产能', 'NW-27': '上海区域水刺头部',
        'NW-32': '广东水刺老牌厂（注：执照状态待复核）', 'NW-38': '产业用纺织品会员（非无纺布类目）',
    }
    for s in S:
        if not s['assoc']:
            continue
        n += 1
        a = s['assoc']
        vals = [n, a['batch'], a['letter'], display_name(s, '协会'), s['uscc'], f"{s['prov']}{s['city']}",
                fmt_tags(s), s['founded'].isoformat(), s['capital'], s['biz'], s['env'].isoformat(),
                '有' if s['iso'] else '无',
                '、'.join(s['certs']) if s['certs'] else '无',
                s['price'], s['lead'], s['cap'], s['moq'],
                a['level'], reason_map.get(s['code'], '会员企业推荐')]
        for cc, v in enumerate(vals, 1):
            ws.cell(row=r, column=cc, value=v)
        r += 1
    autowidth(ws, [6, 10, 16, 24, 20, 12, 20, 12, 13, 11, 15, 8, 14, 13, 9, 10, 10, 12, 30])
    wrap_all(ws, min_row=3)
    ws.freeze_panes = ws.cell(row=4, column=1)
    save_wb(wb, os.path.join(ATT, '附件03_展会与协会名录.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '门槛规则G1~G7'
    rows = [(g, n, c) for g, n, c in GATES]
    write_table(ws, '棉朵BloomBaby · NW-2026-SS · 附件04-A 门槛规则G1~G7（按序执行，首个未通过门槛归因）',
                ['门槛编号', '门槛名称', '判定口径'], rows, [9, 14, 120])

    ws = wb.create_sheet('品类标签映射')
    rows = [
        ('L1 纸尿裤面层无纺布', '纺粘SSS无纺布、热风无纺布、热轧复合无纺布',
         '熔喷无纺布、针刺无纺布（土工）、覆膜无纺布、织造面料等非承接标签不匹配'),
        ('L2 湿巾基材无纺布', '水刺无纺布',
         '纺粘/热风/热轧复合/熔喷/针刺/覆膜/织造面料等均不匹配'),
    ]
    write_table(ws, '品类承接标签映射（G1判定依据）',
                ['需求品类', '承接标签集', '不承接标签示例'], rows, [20, 44, 60])

    ws = wb.create_sheet('评分规则S1~S5')
    rows = [
        ('S1', '价格竞争力', 0.30,
         '报价中值≤价带下限→100分；价带内（下限<报价≤上限）→85分；超上限≤10%→60分；超上限>10%→30分',
         'L1价带12,500~14,500元/吨；L2价带15,800~18,200元/吨；边界含端点'),
        ('S2', '交期能力', 0.20,
         '承诺交期≤30天→100分；31~40天→80分；41~50天→60分；>50天→30分',
         '交期为名录承诺值；L1/L2交期目标为评分导向不作硬门槛'),
        ('S3', '产能保障', 0.20,
         '月产能≥月均需求×120%→100分；≥100%→80分；≥70%→60分；<70%→30分',
         'L1月均300吨（120%=360）；L2月均150吨（120%=180）；边界含端点'),
        ('S4', '增值认证', 0.15,
         'OEKO-TEX/FDA/GRS三项齐全→100分；两项→80分；一项→60分；无→30分',
         '增值认证为加分维度；必需证照（ISO/环评）在G5判定'),
        ('S5', '合作记录与交叉验证', 0.15,
         '合作评级A→100分；B→85分；C→60分；未合作但出现≥2渠道→70分；未合作单渠道→50分',
         '多渠道交叉出现视为市场佐证'),
    ]
    write_table(ws, 'S1~S5评分规则与权重（总分=0.30S1+0.20S2+0.20S3+0.15S4+0.15S5）',
                ['维度编号', '维度名称', '权重', '分档规则', '口径备注'], rows, [9, 20, 8, 60, 50])

    ws = wb.create_sheet('配额与入围规则')
    rows = [
        ('入围数', f'每品类短名单{SHORT_N}家，按加权总分降序取前6；同分按供应商编号升序'),
        ('配额硬约束', f'短名单内每渠道（1688/展会/协会）覆盖≥{QUOTA_MIN}家；双/三渠道供应商同时计入其全部来源渠道'),
        ('配额调整', '某渠道不足2家时：以该渠道得分最高的未入围候选替换短名单中得分最低、且不含该渠道、且移除后其他渠道仍≥2家的候选；调整后短名单保持6家'),
        ('归因规则', '门槛按G1→G7顺序执行，供应商命中首个未通过门槛即归因该门槛，不再进入后续门槛判定'),
        ('去重规则', 'USCC为唯一合并键；同一USCC不同渠道名称差异判同一家；分母=去重后38家'),
        ('通过率口径', '渠道通过率=该渠道供应商中通过全部G1~G7门槛家数÷该渠道品类匹配家数（两品类分别统计后合计）'),
        ('边界口径', '注册资本/价带/产能/有效期等阈值均含端点（≥/≤含等于）；成立年限按基准日回推精确到日'),
    ]
    write_table(ws, '配额/入围/归因/去重/口径规则',
                ['规则项', '规则内容'], rows, [16, 120])
    save_wb(wb, os.path.join(ATT, '附件04_筛选与评分规则.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '合作记录'
    rows = []
    coop_note = {
        'NW-01': '面层无纺布主力供应商，2024~2025合作', 'NW-20': '湿巾基材主力供应商，2024~2025合作',
        'NW-02': '2024年面层小批量合作', 'NW-06': '2024年面层试单合作',
        'NW-11': '2023年面层合作（区域调整暂停）', 'NW-13': '2023年面层合作',
        'NW-18': '2023年面层合作（区域调整暂停）', 'NW-21': '2024年基材合作',
        'NW-27': '2024年基材合作', 'NW-29': '2023年基材合作（区域调整暂停）',
        'NW-05': '2023年面层打样合作，交付延期记录', 'NW-08': '2023年面层小单，品质波动记录',
        'NW-16': '2023年面层合作（另见失信记录）', 'NW-24': '2023年基材小单',
        'NW-33': '2023年基材合作（另见失信记录）',
    }
    for s in S:
        if s['coop']:
            rows.append((s['code'], s['name'], s['uscc'], s['coop'], coop_note.get(s['code'], '')))
    write_table(ws, '合作供应商评级记录（A=主力稳定/B=常规合作/C=小额或有瑕疵）',
                ['供应商编号', '企业名称', '统一社会信用代码', '合作评级', '合作摘要'],
                rows, [11, 26, 20, 9, 44])

    ws = wb.create_sheet('黑名单与失信')
    rows = [
        ('黑名单', 'NW-15', '富丽无纺材料有限公司', '91440100MA43Q1515M',
         '2025-08因面层无纺布荧光剂超标质量事故列入采购黑名单，冻结期至2027-08；注：该企业同时为协会副理事长单位并参展，渠道背书不免除'),
        ('失信被执行', 'NW-16', '甬纺工贸有限公司', '91330200MA44R1616N',
         '2025-06因合同纠纷被法院列为失信被执行人'),
        ('失信被执行', 'NW-33', '鲁源水刺科技有限公司', '91370600MA62H3333G',
         '2025-09因货款纠纷被法院列为失信被执行人'),
    ]
    write_table(ws, '黑名单与失信名单（G6判定依据）',
                ['名单类型', '供应商编号', '企业名称', '统一社会信用代码', '记录说明'],
                rows, [12, 11, 26, 20, 84])

    ws = wb.create_sheet('名称勘误')
    rows = [
        ('NW-15', '91440100MA43Q1515M', '展会名录登记名「富丽无纺材料有限公司」；协会推荐名单登记名「广州富丽无纺」',
         'USCC相同判同一家，合并为双渠道来源'),
        ('NW-20', '91330500MA48V2020S', '1688店铺名「沁柔母婴基材工厂店」；展会/协会登记名「沁柔水刺科技有限公司」',
         'USCC相同判同一家，三渠道来源'),
        ('NW-01', '91330400MA29A1001X', '1688店铺名「恒纤无纺实力工厂店」；展会登记名「恒纤无纺材料有限公司」',
         'USCC相同判同一家，双渠道来源'),
        ('勘误说明', '—', '名录登记名与店铺名存在简称/字号差异属正常噪声；合并仅依据USCC，不得以名称相似度合并不同USCC条目',
         '本批名录无同名不同USCC误判案例'),
    ]
    write_table(ws, '名称差异勘误表（去重判定佐证）',
                ['供应商编号', '统一社会信用代码', '名称差异说明', '判定'], rows, [11, 20, 74, 36])
    save_wb(wb, os.path.join(ATT, '附件05_合作记录与黑名单.xlsx'))


# ---------------- 交付物 ----------------
def gate_name(g):
    return {x[0]: x[1] for x in GATES}[g]


def build_deliverable():
    wb, ws = new_book()
    ws.title = '检索结论总表'
    rows = []
    for lid in ('L1', 'L2'):
        e = EVAL[lid]
        lot = LOTS[lid]
        matched = sum(1 for r in e['rows'] if r['gate'] != 'G1')
        passed = len(e['passers'])
        ranked = sorted(e['passers'], key=lambda x: (-x[1], x[0]))
        top = ranked[0]
        alts = [c for c, _ in ranked[1:SHORT_N] if c in e['shortlist']]
        quota_note = '；'.join(
            f"{sw['channel']}渠道不足2家→{sw['inn']}替换{sw['out']}" for sw in e['swaps']) or '自然前6即达标，无需调整'
        chdist = '、'.join(f"{ch}={sum(1 for c in e['shortlist'] if ch in channels_of(CODE2S[c]))}家"
                           for ch in CHANNELS)
        rows.append((lid, lot['name'], f"{lot['spec']}",
                     f"{lot['year_need']}吨/年（月均{lot['month_need']}吨）",
                     matched, passed, SHORT_N,
                     f"{top[0]} {CODE2S[top[0]]['name'][:6]}（{top[1]}分）",
                     '、'.join(alts), quota_note, chdist))
    write_table(ws, '棉朵BloomBaby · NW-2026-SS · Sheet1 检索结论总表（基准日2025-11-01，分母=去重后38家）',
                ['品类编号', '需求品类', '产品规格', '需求量', '品类匹配数', '通过门槛数', '入围数',
                 '主推（第1名）', '备选', '配额调整说明', '短名单渠道分布'],
                rows, [8, 16, 24, 22, 10, 10, 8, 26, 34, 40, 26])
    r = len(rows) + 4
    ws.cell(row=r, column=1, value='去重结论：三渠道raw条目合计50条（1688=21/展会=17/协会=12）→USCC合并后38家唯一供应商：双渠道10家、三渠道1家、重复条目12条。').font = openpyxl.styles.Font(bold=True)
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=11)

    ws = wb.create_sheet('去重合并明细')
    headers = ['供应商编号', '企业名称', '统一社会信用代码', '来源渠道集合', '渠道数',
               'raw条目数', '名称差异说明', '主营标签', '所在地', '备注']
    r = 3
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NW-2026-SS · Sheet2 三渠道去重合并明细（50条raw→38家）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:J1')
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for s in S:
        chs = channels_of(s)
        alias_note = '；'.join(f"{ch}登记名「{s['alias'][ch]}」" for ch in chs if ch in s['alias']) or '—'
        note = '多渠道来源' if len(chs) > 1 else ''
        if s['code'] == 'NW-20':
            note = '唯一三渠道供应商'
        if s['code'] == 'NW-15':
            note = '名称差异按USCC合并；另见黑名单'
        vals = [s['code'], s['name'], s['uscc'], '+'.join(chs), len(chs), len(chs),
                alias_note, fmt_tags(s), f"{s['prov']}{s['city']}", note]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    ws.cell(row=r, column=1, value='合计：raw条目50条（1688=21/展会=17/协会=12）→去重38家；双渠道10家、三渠道1家、重复条目12条')
    style_header(ws, r, len(headers))
    autowidth(ws, [10, 26, 20, 14, 8, 9, 40, 24, 12, 22])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)

    for lid, sname in (('L1', 'L1过滤与归因'), ('L2', 'L2过滤与归因')):
        ws = wb.create_sheet(sname)
        e = EVAL[lid]
        ws.cell(row=1, column=1,
                value=f'棉朵BloomBaby · NW-2026-SS · {sname}（{LOTS[lid]["name"]}，G1~G7顺序执行首败归因）').font = openpyxl.styles.Font(bold=True, size=12)
        ws.merge_cells('A1:L1')
        headers = ['供应商编号', '企业名称', '来源渠道', '主营标签', '判定结果',
                   '归因门槛', '归因原因', 'S1价格', 'S2交期', 'S3产能', 'S4认证', 'S5合作']
        for c, h in enumerate(headers, 1):
            ws.cell(row=2, column=c, value=h)
        style_header(ws, 2, len(headers))
        r = 3
        for rec in e['rows']:
            s = CODE2S[rec['code']]
            if rec['ok']:
                p = rec['parts']
                vals = [rec['code'], s['name'], '+'.join(channels_of(s)), fmt_tags(s), '通过',
                        '—', '通过全部G1~G7', p['S1'], p['S2'], p['S3'], p['S4'], p['S5']]
            else:
                vals = [rec['code'], s['name'], '+'.join(channels_of(s)), fmt_tags(s), '落选',
                        rec['gate'], rec['reason'], '—', '—', '—', '—', '—']
            for c, v in enumerate(vals, 1):
                ws.cell(row=r, column=c, value=v)
            r += 1
        # 归因汇总
        ws.cell(row=r, column=1, value='归因汇总').font = openpyxl.styles.Font(bold=True)
        r += 1
        matched = sum(1 for x in e['rows'] if x['gate'] != 'G1')
        ws.cell(row=r, column=1, value=f"品类匹配={matched}家；G1不匹配={38 - matched}家")
        r += 1
        for g in GATE_ORDER:
            n = sum(1 for x in e['rows'] if x['gate'] == g)
            ws.cell(row=r, column=1, value=f"{g} {gate_name(g)}")
            ws.cell(row=r, column=2, value=f"{n}家")
            r += 1
        ws.cell(row=r, column=1, value='通过全部')
        ws.cell(row=r, column=2, value=f"{len(e['passers'])}家")
        autowidth(ws, [10, 26, 14, 22, 9, 9, 52, 8, 8, 8, 8, 9])
        wrap_all(ws, min_row=2)
        ws.freeze_panes = ws.cell(row=3, column=1)

    ws = wb.create_sheet('短名单评分明细')
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NW-2026-SS · Sheet5 短名单评分明细（权重0.30/0.20/0.20/0.15/0.15，每品类6家，每渠道≥2家）').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:N1')
    headers = ['品类', '排名', '供应商编号', '企业名称', '来源渠道', 'S1价格', 'S2交期', 'S3产能',
               'S4认证', 'S5合作', '加权总分', '入围结论', '报价(元/吨)', '备注']
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    r = 3
    swap_out = {}
    swap_in = {}
    for lid in ('L1', 'L2'):
        for sw in EVAL[lid]['swaps']:
            swap_out[sw['out']] = lid
            swap_in[sw['inn']] = lid
        ranked = sorted(EVAL[lid]['passers'], key=lambda x: (-x[1], x[0]))
        for i, (code, total) in enumerate(ranked, 1):
            s = CODE2S[code]
            p = next(rec['parts'] for rec in EVAL[lid]['rows'] if rec['code'] == code)
            in_sl = code in EVAL[lid]['shortlist']
            note = ''
            if code in swap_in:
                note = f"配额递补：{EVAL[lid]['swaps'][0]['channel']}渠道不足2家"
            if code in swap_out:
                note = '配额落选：被渠道配额规则替换'
            if i == 1:
                concl = '入围·主推'
            elif in_sl:
                concl = '入围·备选'
            elif code in swap_out:
                concl = '落选（配额替换）'
            else:
                concl = '落选（排名外）'
            vals = [lid, i, code, s['name'], '+'.join(channels_of(s)),
                    p['S1'], p['S2'], p['S3'], p['S4'], p['S5'], total, concl,
                    s['price'], note]
            for c, v in enumerate(vals, 1):
                ws.cell(row=r, column=c, value=v)
            r += 1
    autowidth(ws, [7, 6, 10, 26, 13, 8, 8, 8, 8, 8, 9, 14, 12, 34])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)

    ws = wb.create_sheet('渠道覆盖对比')
    headers = ['渠道', 'raw条目数', '去重供应商数', 'L1匹配', 'L1通过', 'L2匹配', 'L2通过',
               '合计通过/匹配', '通过率', 'L1入围', 'L2入围', '合计入围家次', '渠道质量结论']
    r = 3
    ws.cell(row=1, column=1, value='棉朵BloomBaby · NW-2026-SS · Sheet6 渠道覆盖率与质量对比').font = openpyxl.styles.Font(bold=True, size=12)
    ws.merge_cells('A1:M1')
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    concl = {
        '1688': '覆盖最广；佐证参差，深度验厂/实力商家为关键筛选条件',
        '展会': '通过率最高且入围贡献最大；建议下年度参展资源倾斜',
        '协会': '推荐名单质量分化（含黑名单/吊销/年限不足/区域不符），推荐≠免检须逐家复核',
    }
    for ch in CHANNELS:
        d = CHST[ch]
        vals = [ch, d['raw'], d['uniq'], d['L1_match'], d['L1_pass'], d['L2_match'], d['L2_pass'],
                f"{d['pass_total']}/{d['match_total']}", f"{d['rate']}%",
                d['L1_short'], d['L2_short'], d['L1_short'] + d['L2_short'], concl[ch]]
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [9, 10, 12, 9, 9, 9, 9, 12, 9, 9, 9, 12, 60])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)

    ws = wb.create_sheet('口径说明')
    rows = [
        ('检索基准日', '2025-11-01', '成立年限按该日回推；证照有效期按该日前推'),
        ('去重键', '统一社会信用代码（USCC）为唯一合并键；名称差异不改判',
         f'raw={RAW["1688"]}+{RAW["展会"]}+{RAW["协会"]}=50条→38家'),
        ('门槛顺序与归因', 'G1→G7顺序执行，首个未通过门槛归因',
         'L1匹配20/通过8；L2匹配14/通过8'),
        ('评分权重', '总分=0.30×S1+0.20×S2+0.20×S3+0.15×S4+0.15×S5',
         '分档表见附件04；边界含端点'),
        ('价带', 'L1 12,500~14,500元/吨；L2 15,800~18,200元/吨',
         'NW-03 14,500/NW-25 18,200=上沿85分；NW-22 15,800=下沿100分'),
        ('产能口径', '月产能对月均需求：L1 300吨/月（120%=360）、L2 150吨/月（120%=180）',
         'NW-24=180吨恰120%→100分'),
        ('配额规则', f'每品类短名单{SHORT_N}家；每渠道覆盖≥{QUOTA_MIN}家',
         'L1协会不足→NW-07替换NW-05；L2自然达标'),
        ('通过率口径', '渠道通过率=该渠道通过全门槛家数÷品类匹配家数（两品类合计）',
         '1688=9/19=47.4%；展会=10/16=62.5%；协会=6/11=54.5%'),
        ('MOQ口径', '首批试单L1=12吨/L2=6吨≥全部入围候选起订量，MOQ不作独立门槛',
         'RFQ阶段复核'),
        ('名称勘误', 'NW-15（富丽无纺材料/广州富丽无纺）、NW-20（沁柔母婴基材工厂店）、NW-01（恒纤无纺实力工厂店）按USCC判同一家',
         '见附件05名称勘误表'),
    ]
    write_table(ws, '棉朵BloomBaby · NW-2026-SS · Sheet7 口径说明',
                ['口径项', '口径内容', '数值/公式'], rows, [18, 66, 60])
    save_wb(wb, os.path.join(DEL, '无纺布多渠道候选供应商检索报告.xlsx'))


# ---------------- stats ----------------
def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby无纺布年度集采（NW-2026-SS）：1688/展会/协会三渠道并集USCC去重→G1~G7门槛漏斗→S1~S5评分→每渠道≥2家配额→两品类各6家短名单',
        'meta': {
            'meta_hit': True,
            'meta_source': '参考包answers/7705056649434451747/tmp/spec.json逐字复制skill_desc/roles',
            'ability_options_source': '参考包为旧格式无ability_options；options=其ability原文去除[2/6]后缀后5个文本条目，pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'input_counts': {
            'raw_1688': RAW['1688'], 'raw_expo': RAW['展会'], 'raw_assoc': RAW['协会'],
            'raw_total': sum(RAW.values()),
            'unique_suppliers': len(S),
            'multi_channel': sum(1 for s in S if len(channels_of(s)) == 2),
            'triple_channel': sum(1 for s in S if len(channels_of(s)) == 3),
            'duplicated_entries': sum(RAW.values()) - len(S),
        },
        'funnel': {},
        'scores': {},
        'shortlist': {},
        'channel_stats': CHST,
        'boundary_cases': [
            'NW-04注册资本恰500万→G4压线通过；NW-10为499万→压线落选（差1万元）',
            'NW-06成立2022-11-01恰满3年+环评2026-06-30恰等于下限→G3/G5双重压线通过',
            'NW-24月产能180吨=L2月耗150×120%→S3=100分边界',
            'NW-03报价14,500=L1价带上沿→85分；NW-25报价18,200=L2价带上沿→85分；NW-22报价15,800=L2价带下沿→100分',
            'NW-15协会副理事长单位+展会现场核验仍因黑名单否决（G6）；NW-09协会推荐但年限不足（G3）；NW-32协会推荐但执照吊销（G5）——渠道背书≠免检',
            'L1配额替换：NW-05得分74.5列第5被替换（每渠道≥2家硬约束），NW-07第8名递补',
            'L2短名单1688渠道恰=2家（NW-20/21）→配额压线达标',
            'NW-15两渠道名称差异按USCC合并不改判',
            'NW-17/NW-34单渠道1688无深度验厂、NW-28展会名录未现场核验→G7落选',
        ],
    }
    for lid in ('L1', 'L2'):
        e = EVAL[lid]
        matched = sum(1 for r in e['rows'] if r['gate'] != 'G1')
        attr = {g: sorted(r['code'] for r in e['rows'] if r['gate'] == g) for g in GATE_ORDER}
        stats['funnel'][lid] = {
            'matched': matched, 'passed': len(e['passers']),
            'g1_unmatched': 38 - matched,
            'attribution': {g: v for g, v in attr.items() if v and g != 'G1'},
            'g1_list': attr['G1'],
        }
        ranked = sorted(e['passers'], key=lambda x: (-x[1], x[0]))
        stats['scores'][lid] = OrderedDict(
            (c, {'total': t,
                 'parts': dict(next(r['parts'] for r in e['rows'] if r['code'] == c)),
                 'channels': channels_of(CODE2S[c]),
                 'rank': i})
            for i, (c, t) in enumerate(ranked, 1))
        stats['shortlist'][lid] = {
            'natural_top6': [c for c, _ in ranked[:SHORT_N]],
            'final': e['shortlist'],
            'swaps': e['swaps'],
            'channel_dist': {ch: sum(1 for c in e['shortlist']
                                     if ch in channels_of(CODE2S[c])) for ch in CHANNELS},
        }
    stats['equations'] = {
        'dedupe': f"raw 50=1688({RAW['1688']})+展会({RAW['展会']})+协会({RAW['协会']})→38家（双渠道10×1+三渠道1×2=12重复条目）",
        'L1_funnel': '匹配20→G2:4/G3:1/G4:1/G5:2/G6:2/G7:2→通过8',
        'L2_funnel': '匹配14→G2:1/G3:1/G4:1/G5:1/G6:1/G7:1→通过8',
        'L1_quota': '自然前6协会=1<2→NW-07(52.5)替换NW-05(74.5)；最终1688=4/展会=3/协会=2',
        'L2_quota': '自然前6即达标：1688=2(压线)/展会=5/协会=4；NW-24列第7落选',
        'channel_rate': '1688=9/19=47.4%；展会=10/16=62.5%；协会=6/11=54.5%',
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


# ---------------- 校验 ----------------
def validate():
    # 数据规模
    assert len(S) == 38
    assert RAW == {'1688': 21, '展会': 17, '协会': 12}
    assert sum(RAW.values()) == 50
    assert sum(1 for s in S if len(channels_of(s)) == 2) == 10
    assert sum(1 for s in S if len(channels_of(s)) == 3) == 1
    assert sum(RAW.values()) - len(S) == 12
    # USCC 唯一
    assert len({s['uscc'] for s in S}) == 38
    # L1 漏斗
    e1 = EVAL['L1']
    assert sum(1 for r in e1['rows'] if r['gate'] != 'G1') == 20
    assert len(e1['passers']) == 8
    attr1 = {g: sorted(r['code'] for r in e1['rows'] if r['gate'] == g) for g in GATE_ORDER}
    assert attr1['G2'] == ['NW-11', 'NW-12', 'NW-18', 'NW-19'], attr1['G2']
    assert attr1['G3'] == ['NW-09']
    assert attr1['G4'] == ['NW-10']
    assert attr1['G5'] == ['NW-13', 'NW-14']
    assert attr1['G6'] == ['NW-15', 'NW-16']
    assert attr1['G7'] == ['NW-17', 'NW-28']
    # L2 漏斗
    e2 = EVAL['L2']
    assert sum(1 for r in e2['rows'] if r['gate'] != 'G1') == 14
    assert len(e2['passers']) == 8
    attr2 = {g: sorted(r['code'] for r in e2['rows'] if r['gate'] == g) for g in GATE_ORDER}
    assert attr2['G2'] == ['NW-29'] and attr2['G3'] == ['NW-30']
    assert attr2['G4'] == ['NW-31'] and attr2['G5'] == ['NW-32']
    assert attr2['G6'] == ['NW-33'] and attr2['G7'] == ['NW-34']
    # G1 双落选（两品类均不匹配）= L1-G1落选 ∩ L2-G1落选 = 4家
    g1a = {r['code'] for r in e1['rows'] if r['gate'] == 'G1'}
    g1b = {r['code'] for r in e2['rows'] if r['gate'] == 'G1'}
    assert len(g1a) == 18 and len(g1b) == 24
    assert g1a & g1b == {'NW-35', 'NW-36', 'NW-37', 'NW-38'}
    # L1 评分排序
    r1 = [c for c, _ in sorted(e1['passers'], key=lambda x: (-x[1], x[0]))]
    assert r1 == ['NW-01', 'NW-02', 'NW-03', 'NW-04', 'NW-05', 'NW-06', 'NW-08', 'NW-07'], r1
    t1 = {c: t for c, t in e1['passers']}
    assert abs(t1['NW-01'] - 92.5) < 0.01 and abs(t1['NW-02'] - 87.25) < 0.01
    assert abs(t1['NW-03'] - 84.0) < 0.01 and abs(t1['NW-04'] - 78.0) < 0.01
    assert abs(t1['NW-05'] - 74.5) < 0.01 and abs(t1['NW-06'] - 71.75) < 0.01
    assert abs(t1['NW-08'] - 64.5) < 0.01 and abs(t1['NW-07'] - 52.5) < 0.01
    # L1 配额替换
    assert e1['shortlist'] == ['NW-01', 'NW-02', 'NW-03', 'NW-04', 'NW-06', 'NW-07']
    assert len(e1['swaps']) == 1 and e1['swaps'][0]['channel'] == '协会'
    assert e1['swaps'][0]['out'] == 'NW-05' and e1['swaps'][0]['inn'] == 'NW-07'
    d1 = {ch: sum(1 for c in e1['shortlist'] if ch in channels_of(CODE2S[c])) for ch in CHANNELS}
    assert d1 == {'1688': 4, '展会': 3, '协会': 2}
    # L2 评分排序与短名单
    r2 = [c for c, _ in sorted(e2['passers'], key=lambda x: (-x[1], x[0]))]
    assert r2 == ['NW-20', 'NW-21', 'NW-22', 'NW-23', 'NW-25', 'NW-27', 'NW-24', 'NW-26'], r2
    t2 = {c: t for c, t in e2['passers']}
    assert abs(t2['NW-20'] - 95.5) < 0.01 and abs(t2['NW-21'] - 90.25) < 0.01
    assert abs(t2['NW-22'] - 82.5) < 0.01 and abs(t2['NW-23'] - 77.0) < 0.01
    assert abs(t2['NW-25'] - 73.0) < 0.01 and abs(t2['NW-27'] - 68.75) < 0.01
    assert abs(t2['NW-24'] - 67.5) < 0.01 and abs(t2['NW-26'] - 60.0) < 0.01
    assert e2['shortlist'] == ['NW-20', 'NW-21', 'NW-22', 'NW-23', 'NW-25', 'NW-27']
    assert e2['swaps'] == []
    d2 = {ch: sum(1 for c in e2['shortlist'] if ch in channels_of(CODE2S[c])) for ch in CHANNELS}
    assert d2 == {'1688': 2, '展会': 5, '协会': 4}
    # 渠道统计
    assert CHST['1688']['raw'] == 21 and CHST['1688']['L1_match'] == 12
    assert CHST['1688']['L1_pass'] == 5 and CHST['1688']['L2_match'] == 7 and CHST['1688']['L2_pass'] == 4
    assert CHST['展会']['raw'] == 17 and CHST['展会']['L1_match'] == 9
    assert CHST['展会']['L1_pass'] == 5 and CHST['展会']['L2_match'] == 7 and CHST['展会']['L2_pass'] == 5
    assert CHST['协会']['raw'] == 12 and CHST['协会']['L1_match'] == 6
    assert CHST['协会']['L1_pass'] == 2 and CHST['协会']['L2_match'] == 5 and CHST['协会']['L2_pass'] == 4
    assert abs(CHST['1688']['rate'] - 47.4) < 0.1
    assert abs(CHST['展会']['rate'] - 62.5) < 0.1
    assert abs(CHST['协会']['rate'] - 54.5) < 0.1
    # 边界判例
    assert CODE2S['NW-04']['capital'] == 500 and eval_gates(CODE2S['NW-04'], 'L1')[0]
    assert CODE2S['NW-10']['capital'] == 499 and not eval_gates(CODE2S['NW-10'], 'L1')[0]
    assert CODE2S['NW-06']['founded'] == date(2022, 11, 1)
    assert CODE2S['NW-06']['env'] == ENV_CUT
    assert s3_score(CODE2S['NW-24'], LOTS['L2']) == 100
    assert s1_score(CODE2S['NW-03'], LOTS['L1']) == 85
    assert s1_score(CODE2S['NW-25'], LOTS['L2']) == 85
    assert s1_score(CODE2S['NW-22'], LOTS['L2']) == 100
    print('validate OK: raw50→38 L1(20→8+配额替换NW-07) L2(14→8) 通过率47.4/62.5/54.5%')


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print('done:', TID)


if __name__ == '__main__':
    main()
