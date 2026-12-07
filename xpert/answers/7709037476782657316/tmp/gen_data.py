#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037476782657316 核验客户身份一致性（P2 meta_hit=false）
# 场景：棉朵BloomBaby 跨境多站点客户身份一致性核验——Lazada/Shopee/独立站账号与
#       国内会员主档同人比对：邮箱变体/证件口径差异/收货人名翻译变体/支付币种映射/
#       家庭共享地址边界判例 + 置信度分级 + 合并/保留决策。
# 全部关键数字由本脚本从原始字段重算并断言：规范化→证据命中→豁免→评分→分级→合并→去重。

import json
import os
import re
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

TID = '7709037476782657316'
BATCH = 'IDV-2025-11'
WINDOW = '2025-08-01~2025-10-31'

# ================= 规范化引擎（附件03口径） =================

def email_norm(e):
    """邮箱规范化：小写；gmail/googlemail 本地部分去点、去+别名尾巴、googlemail→gmail。"""
    e = e.strip().lower()
    local, _, domain = e.partition('@')
    if domain in ('gmail.com', 'googlemail.com'):
        local = local.split('+', 1)[0].replace('.', '')
        domain = 'gmail.com'
    return local + '@' + domain


def phone_norm(p):
    """手机号规范化：去除非数字与加号以外的字符（空格/横杠），保留国码。"""
    if not p:
        return ''
    return re.sub(r'[^\d]', '', p)


def doc_norm(d):
    """证件号规范化：大写、去空格横杠。"""
    if not d:
        return ''
    return re.sub(r'[\s\-]', '', d).upper()


def addr_norm(a):
    """地址标准化：去空格、全角→半角、栋/座→幢、门牌写法统一。"""
    if not a:
        return ''
    a = a.replace('　', ' ').replace(' ', '')
    a = a.replace('栋', '幢').replace('座', '幢')
    a = a.replace('号院', '号').replace('单元', '单元')
    a = a.upper()
    return a


# 方言拼写映射表（附件03）：每个规范拼音 token -> 可接受的变体集合
PINYIN_VARIANTS = {
    # 姓氏
    'ZHANG': {'ZHANG', 'CHEUNG', 'CHEONG', 'CHANG'},
    'CHEN': {'CHEN', 'CHAN', 'TAN', 'CHIN'},
    'LIN': {'LIN', 'LIM', 'LAM', 'LING'},
    'LIU': {'LIU', 'LAU', 'LOW', 'LIEW'},
    'WANG': {'WANG', 'WONG', 'ONG', 'HENG'},
    'LI': {'LI', 'LEE', 'LY'},
    'SUN': {'SUN', 'SUEN', 'SOON'},
    'ZHAO': {'ZHAO', 'CHIU', 'CHAO', 'TEO'},
    'ZHOU': {'ZHOU', 'CHOW', 'CHAU', 'CHEW'},
    'HUANG': {'HUANG', 'WONG', 'NG', 'ONG'},
    'XU': {'XU', 'KOH', 'KHO', 'HSU'},
    'WU': {'WU', 'NGO', 'GOH', 'NG'},
    # 名
    'XIAO': {'XIAO', 'SIAO', 'HSIAO', 'SIO'},
    'WEN': {'WEN', 'BUN', 'VUN'},
    'HUI': {'HUI', 'HUEI', 'WAI', 'HOOI'},
    'MIN': {'MIN', 'MEN', 'MING'},
    'JIAN': {'JIAN', 'CHIEN', 'KIAN', 'KIEN'},
    'JUN': {'JUN', 'CHUN', 'JOON'},
    'YA': {'YA', 'NGA', 'AH'},
    'QIN': {'QIN', 'CHIN', 'KHIN'},
    'SI': {'SI', 'SZU', 'SU', 'SEE'},
    'YUAN': {'YUAN', 'YUEN'},
    'XIN': {'XIN', 'SIN', 'HSIN'},
    'YI': {'YI', 'EE', 'YIK', 'I'},
    'HUA': {'HUA', 'HWA', 'WA', 'FA'},
    'ZHI': {'ZHI', 'CHI', 'CHEE', 'TZE'},
    'QIANG': {'QIANG', 'CHIANG', 'KEONG', 'KIONG'},
    'FANG': {'FANG', 'FONG', 'PANG', 'HONG'},
    'YUN': {'YUN', 'WAN', 'YOON'},
}
_VARIANT2CANON = {}
for canon, variants in PINYIN_VARIANTS.items():
    for v in variants:
        _VARIANT2CANON[v] = canon


def name_tokens(n):
    """收货人名 token 归一：大写、去非字母、按空格分词、每个token经方言映射表归一到规范拼音。"""
    n = re.sub(r'[^A-Za-z\s]', ' ', n or '').upper()
    toks = [t for t in n.split() if t]
    return [_VARIANT2CANON.get(t, t) for t in toks]


def name_parts(site_name, member_surname):
    """站点收货人名归一为 (姓氏命中?, 给定名token列表)：任一token==会员规范姓氏即视为姓，其余token为给定名。"""
    toks = name_tokens(site_name)
    surname_hit = member_surname in toks
    given = [t for t in toks if t != member_surname]
    return surname_hit, given


def name_match(site_name, member_pinyin_tokens):
    """姓名归一命中：姓氏token命中（经方言映射）且给定名token连接后全等（倒序/空格/方言拼写兼容）。
    例：'HUIMIN LI' → 姓LI命中+给定'HUIMIN'='HUI'+'MIN'连接；'CHEONG SIAO WEN' → CHEONG→ZHANG+SIAOWEN。"""
    surname = member_pinyin_tokens[0]
    member_given = ''.join(member_pinyin_tokens[1:])
    surname_hit, given = name_parts(site_name, surname)
    return surname_hit and ''.join(given) == member_given


def given_differs(site_name, member_pinyin_tokens):
    """收货人给定名与会员给定名不同（家庭豁免条件）：站点给定名token集合 ≠ 会员给定名token集合。"""
    surname = member_pinyin_tokens[0]
    _, given = name_parts(site_name, surname)
    return sorted(given) != sorted(member_pinyin_tokens[1:])


def pay_key(p):
    """支付账户映射键：(类型, 键)。卡类=(CARD, 银行, 尾号) 忽略币种；钱包/账户按规范化标识。"""
    typ, ident = p
    if typ == 'CARD':
        bank, last4 = ident
        return ('CARD', bank, last4)
    if typ in ('PAYPAL', 'ALIPAY'):
        ident_n = email_norm(ident) if '@' in ident else phone_norm(ident)
        return (typ, ident_n)
    # 当地钱包：按规范化手机号/账号
    return (typ, phone_norm(ident) if ident.replace('+', '').isdigit() else ident)


# ================= 国内会员主档（附件02） =================
# (did, 姓名, 拼音tokens[姓,名...], 邮箱, 身份证, 备案护照, 国内手机号, 海外联系号,
#  支付账户[(typ,ident)], 默认收货地址, 设备指纹)
MEMBERS = OrderedDict([
    ('M-01', dict(did='M-01', name='张晓雯', pinyin=['ZHANG', 'XIAO', 'WEN'],
                  email='zhangxiaowen@gmail.com', idcard='330106199203154827',
                  passport='E12345678', phone='+86 13805712233', os_phone='+60 12-3456789',
                  pay=[('CARD', ('招行', '8842')), ('PAYPAL', 'zhangxiaowen@gmail.com')],
                  addr='上海市静安区延安中路1000号3幢502室', dev='FP-A01')),
    ('M-02', dict(did='M-02', name='李慧敏', pinyin=['LI', 'HUI', 'MIN'],
                  email='lihuimin85@qq.com', idcard='440305198512073322',
                  passport='E87654321', phone='+86 13711144455', os_phone='+1 415-555-0132',
                  pay=[('ALIPAY', '13711144455'), ('CARD', ('工行', '6621'))],
                  addr='广州市天河区体育西路191号华夏公寓1701室', dev='FP-B02')),
    ('M-03', dict(did='M-03', name='王建军', pinyin=['WANG', 'JIAN', 'JUN'],
                  email='wangjj@126.com', idcard='110108198808123012',
                  passport='', phone='+86 13901056677', os_phone='',
                  pay=[('ALIPAY', 'wangjj@126.com'), ('CARD', ('中信', '3321'))],
                  addr='北京市海淀区中关村大街27号院8号楼302室', dev='FP-C03')),
    ('M-04', dict(did='M-04', name='陈雅琴', pinyin=['CHEN', 'YA', 'QIN'],
                  email='chenyaqin@gmail.com', idcard='330203199011224466',
                  passport='E55667788', phone='+86 13588009900', os_phone='+65 91234567',
                  pay=[('CARD', ('中信万事达', '7788')), ('ALIPAY', '13588009900')],
                  addr='杭州市西湖区文三路100号金色家园5幢1单元801室', dev='FP-D04')),
    ('M-05', dict(did='M-05', name='刘思远', pinyin=['LIU', 'SI', 'YUAN'],
                  email='liusiyuan@gmail.com', idcard='310110199502091155',
                  passport='', phone='+86 13612345678', os_phone='',
                  pay=[('ALIPAY', 'liusiyuan@gmail.com'), ('CARD', ('浦发', '1122'))],
                  addr='成都市武侯区天府大道中段666号3幢2单元1101室', dev='FP-E05')),
    ('M-06', dict(did='M-06', name='赵欣怡', pinyin=['ZHAO', 'XIN', 'YI'],
                  email='zhaoxinyi@gmail.com', idcard='320505199307182244',
                  passport='E11223344', phone='+86 13855577766', os_phone='+63 9171234567',
                  pay=[('ALIPAY', 'zhaoxinyi@gmail.com'), ('CARD', ('建行', '8899'))],
                  addr='苏州市工业园区星海街168号玲珑湾花园12幢401室', dev='FP-F06')),
    ('M-07', dict(did='M-07', name='孙丽华', pinyin=['SUN', 'LI', 'HUA'],
                  email='sunlihua@qq.com', idcard='370202197911302569',
                  passport='', phone='+86 13963399988', os_phone='',
                  pay=[('ALIPAY', 'sunlihua@qq.com')],
                  addr='青岛市市南区香港中路76号颐和国际B幢1505室', dev='FP-G07')),
    ('M-08', dict(did='M-08', name='周晓芸', pinyin=['ZHOU', 'XIAO', 'YUN'],
                  email='zhouxiaoyun@gmail.com', idcard='350102199404156623',
                  passport='E99887766', phone='+86 13705918899', os_phone='+1 332-555-0099',
                  pay=[('CARD', ('招行全币种', '1102')), ('ALIPAY', '13705918899')],
                  addr='福州市台江区工业路233号宝龙公寓9幢909室', dev='FP-H08')),
])

# ================= 跨境站点账号（附件01） =================
# (xid, 站点, 邮箱, 证件类型, 证件号, 收货人名, 收货地址, 联系手机号, 支付账户, 设备指纹, 备注)
SITES = OrderedDict([
    ('X-01', dict(xid='X-01', site='Lazada马来站', email='zhang.xiaowen+my@gmail.com',
                  doc_type='中国护照', doc='e12345678', rname='ZHANG XIAOWEN',
                  addr='上海市静安区延安中路1000号3幢502室', phone='+86 138-0571-2233',
                  pay=('CARD', ('招行', '8842')), pay_disp='招行Visa尾号8842（MYR结算）',
                  dev='FP-A01', note='收货地址寄往国内住址')),
    ('X-02', dict(xid='X-02', site='Shopee马来站', email='xiaowen.zhang@hotmail.com',
                  doc_type='中国护照', doc='E12345678', rname='CHEONG SIAO WEN',
                  addr='上海市静安区延安中路1000号3幢502室', phone='+60 12-345 6789',
                  pay=('PAYPAL', 'zhang.xiaowen@gmail.com'), pay_disp='PayPal:zhang.xiaowen@gmail.com',
                  dev='FP-A02', note='收货人名为大马粤语方言拼写')),
    ('X-03', dict(xid='X-03', site='Shopify独立站·美区', email='li.huimin@gmail.com',
                  doc_type='中国护照', doc='E87654321', rname='HUIMIN LI',
                  addr='广州市天河区体育西路191号华夏公寓1701室', phone='+1 415-555-0132',
                  pay=('CARD', ('Amex', '1005')), pay_disp='Amex尾号1005（USD结算）',
                  dev='FP-B02', note='收货人名倒序（名在前姓在后）')),
    ('X-04', dict(xid='X-04', site='Lazada马来站', email='liufang1008@gmail.com',
                  doc_type='中国护照', doc='E33445566', rname='LIU FANG',
                  addr='北京市海淀区中关村大街27号院8号楼302室', phone='+60 16-888 7777',
                  pay=('CARD', ('中信', '3321')), pay_disp='中信卡尾号3321（MYR结算）',
                  dev='FP-C03', note='收货地址与M-03同址，收货人姓刘不姓王')),
    ('X-05', dict(xid='X-05', site='Shopee新加坡站', email='chen.yaqin@gmail.com',
                  doc_type='中国护照', doc='E55667788', rname='CHEN YA QIN',
                  addr='杭州市西湖区文三路100号金色家园5幢1单元801室', phone='+65 9123 4567',
                  pay=('CARD', ('中信万事达', '7788')), pay_disp='中信万事达尾号7788（SGD结算）',
                  dev='FP-D09', note='收货地址寄往国内住址')),
    ('X-06', dict(xid='X-06', site='Shopify独立站·美区', email='liu.siyuan+us@gmail.com',
                  doc_type='中国护照', doc='E77889900', rname='LIU SIYUAN',
                  addr='成都市武侯区天府大道中段666号3幢2单元1101室', phone='+86 136-1234-5678',
                  pay=('CARD', ('浦发', '9900')), pay_disp='浦发Visa尾号9900（USD结算）',
                  dev='FP-E05', note='收货地址寄往国内住址')),
    ('X-07', dict(xid='X-07', site='Lazada菲律宾站', email='zhaoxinyi+ph@gmail.com',
                  doc_type='中国护照', doc='E11223344', rname='ZHAO XIN YI',
                  addr='Unit 15C Tower2 BGC, Taguig, Metro Manila, PH', phone='+63 917 123 4567',
                  pay=('GCASH', '+639171234567'), pay_disp='GCash:+63 9171234567',
                  dev='FP-F06', note='菲律宾自购收货地址（非国内地址）')),
    ('X-08', dict(xid='X-08', site='Shopee印尼站', email='sunlihua@gmail.com',
                  doc_type='印尼护照', doc='A9876543', rname='SUN LI HUA',
                  addr='Sudirman Park Tower A-2102, Jakarta, ID', phone='+62 812 333 4444',
                  pay=('OVO', '+628123334444'), pay_disp='OVO:+62 8123334444',
                  dev='FP-J22', note='印尼雅加达本地客户')),
    ('X-09', dict(xid='X-09', site='Shopify独立站·美区', email='zhou.xy@gmail.com',
                  doc_type='中国护照', doc='E99887766', rname='XIAOYUN ZHOU',
                  addr='福州市台江区工业路233号宝龙公寓9幢909室', phone='+1 332-555-7711',
                  pay=('CARD', ('招行全币种', '1102')), pay_disp='招行全币种卡尾号1102（USD结算）',
                  dev='FP-K15', note='收货人名倒序（名在前姓在后）')),
    ('X-10', dict(xid='X-10', site='Lazada马来站', email='chenzhiqiang88@gmail.com',
                  doc_type='中国护照', doc='E44556677', rname='CHEN ZHIQIANG',
                  addr='杭州市西湖区文三路100号金色家园5幢1单元801室', phone='+60 12-999 8888',
                  pay=('CARD', ('中信万事达', '7788')), pay_disp='中信万事达尾号7788（MYR结算）',
                  dev='FP-D11', note='收货地址与M-04同址，收货人陈志强为M-04配偶')),
])

# 候选配对（首轮模糊召回）：pid -> (xid, did)
PAIRS = OrderedDict([
    ('P-01', ('X-01', 'M-01')),
    ('P-02', ('X-02', 'M-01')),
    ('P-03', ('X-03', 'M-02')),
    ('P-04', ('X-04', 'M-03')),
    ('P-05', ('X-05', 'M-04')),
    ('P-06', ('X-06', 'M-05')),
    ('P-07', ('X-07', 'M-06')),
    ('P-08', ('X-08', 'M-07')),
    ('P-09', ('X-09', 'M-08')),
    ('P-10', ('X-10', 'M-04')),
])

# ================= 证据权重与分级（附件04） =================
EV_W = OrderedDict([
    ('EV-PAY', ('支付账户同一（发卡行+尾号跨币种/钱包规范化账号）', 30)),
    ('EV-DOC', ('证件同一（站点证件=身份证或跨境备案护照映射）', 25)),
    ('EV-PHN', ('手机号同一（国码对齐，含海外联系号路径）', 15)),
    ('EV-DEV', ('设备指纹同一', 10)),
    ('EV-EML', ('邮箱规范化同一', 8)),
    ('EV-ADR', ('收货地址标准化同一', 7)),
    ('EV-NAM', ('收货人名归一同一（拼音/方言映射/倒序）', 5)),
])
assert sum(w for _, w in EV_W.values()) == 100

TIER_MERGE_HI = 80        # ≥80 且强证据 → 合并-高置信
TIER_MERGE_COND = 55      # 55~79 且强证据 → 合并-条件
TIER_WATCH = 40           # 40~54 或无强证据 → 保留-观察池
# <40 → 保留-非同人；FamilyFlag → 保留-非同人·家庭边界
STRONG_EVS = ('EV-PAY', 'EV-DOC')


def eval_pair(x, m):
    """返回 dict：规范化结果 + 各项命中 + 原始分 + 豁免 + 最终分 + 判定。"""
    ev = {}
    detail = {}
    # EV-EML
    se, me = email_norm(x['email']), email_norm(m['email'])
    ev['EV-EML'] = se == me
    detail['EV-EML'] = f"{x['email']}→{se} vs {me}"
    # EV-PHN：站点手机号 = 会员国内手机号 或 = 会员海外联系号
    sp = phone_norm(x['phone'])
    ph_dom = phone_norm(m['phone'])
    ph_os = phone_norm(m['os_phone'])
    ev['EV-PHN'] = sp == ph_dom or (ph_os and sp == ph_os)
    which = '国内手机号' if sp == ph_dom else ('海外联系号' if ph_os and sp == ph_os else '不命中')
    detail['EV-PHN'] = f"{x['phone']}→{sp} vs 会员国内{ph_dom}/海外{ph_os or '—'}：{which}"
    # EV-DOC：站点证件 = 会员身份证 或 = 会员备案护照
    sd = doc_norm(x['doc'])
    doc_hit = sd == doc_norm(m['idcard']) or (m['passport'] and sd == doc_norm(m['passport']))
    ev['EV-DOC'] = bool(doc_hit)
    via = '身份证' if sd == doc_norm(m['idcard']) else ('备案护照' if doc_hit else '不命中')
    detail['EV-DOC'] = f"{x['doc_type']}{x['doc']}→{sd} vs 身份证/备案护照{m['passport'] or '（无）'}：{via}"
    # EV-NAM
    ev['EV-NAM'] = name_match(x['rname'], m['pinyin'])
    detail['EV-NAM'] = f"{x['rname']}→{'/'.join(name_tokens(x['rname']))} vs {'/'.join(m['pinyin'])}"
    # EV-ADR
    sa, ma = addr_norm(x['addr']), addr_norm(m['addr'])
    ev['EV-ADR'] = sa == ma
    detail['EV-ADR'] = f"标准化后{'全等' if ev['EV-ADR'] else '不等'}"
    # EV-PAY
    sk = pay_key(x['pay'])
    mks = [pay_key(p) for p in m['pay']]
    ev['EV-PAY'] = sk in mks
    detail['EV-PAY'] = f"{x['pay_disp']}→{sk} vs {[k for k in mks]}"
    # EV-DEV
    ev['EV-DEV'] = x['dev'] == m['dev']
    detail['EV-DEV'] = f"{x['dev']} vs {m['dev']}"
    # 原始分
    raw = sum(EV_W[k][1] for k, v in ev.items() if v)
    # R-FAM 家庭豁免：ADR命中 且 NAM不命中 且 收货人给定名与会员给定名不同
    fam = ev['EV-ADR'] and (not ev['EV-NAM']) and given_differs(x['rname'], m['pinyin'])
    adj = raw - (EV_W['EV-ADR'][1] if fam else 0)
    # 强证据
    strong = ev['EV-PAY'] or ev['EV-DOC']
    return dict(ev=ev, detail=detail, raw=raw, fam=fam, adj=adj, strong=strong)


def verdict_of(r):
    """分级：FamilyFlag→保留-非同人·家庭；≥80+强证据→合并-高置信；55~79+强证据→合并-条件；
    其余≥40→保留-观察池（含≥55但无强证据）；<40→保留-非同人。"""
    if r['fam']:
        return '保留-非同人·家庭边界'
    if r['adj'] >= TIER_MERGE_HI and r['strong']:
        return '合并-高置信'
    if r['adj'] >= TIER_MERGE_COND and r['strong']:
        return '合并-条件'
    if r['adj'] >= TIER_WATCH:
        return '保留-观察池'
    return '保留-非同人'


# ================= 复算断言 =================
def validate():
    results = OrderedDict()
    for pid, (xid, did) in PAIRS.items():
        x, m = SITES[xid], MEMBERS[did]
        r = eval_pair(x, m)
        r['tier'] = verdict_of(r)
        results[pid] = r
    exp_score = {'P-01': 100, 'P-02': 82, 'P-03': 62, 'P-04': 40, 'P-05': 90,
                 'P-06': 45, 'P-07': 63, 'P-08': 5, 'P-09': 67, 'P-10': 30}
    exp_tier = {'P-01': '合并-高置信', 'P-02': '合并-高置信', 'P-03': '合并-条件',
                'P-04': '保留-非同人·家庭边界', 'P-05': '合并-高置信', 'P-06': '保留-观察池',
                'P-07': '合并-条件', 'P-08': '保留-非同人', 'P-09': '合并-条件',
                'P-10': '保留-非同人·家庭边界'}
    exp_raw = {'P-04': 47, 'P-10': 37}
    for pid, r in results.items():
        assert r['adj'] == exp_score[pid], (pid, r['adj'], r['ev'])
        assert r['tier'] == exp_tier[pid], (pid, r['tier'], r['adj'])
    assert results['P-04']['fam'] and results['P-10']['fam']
    assert results['P-04']['raw'] == 47 and results['P-10']['raw'] == 37
    # 合并对均含强证据
    for pid, r in results.items():
        if r['tier'].startswith('合并'):
            assert r['strong'], pid
    # 统计
    merged_pairs = [p for p, r in results.items() if r['tier'].startswith('合并')]
    kept_pairs = [p for p, r in results.items() if r['tier'].startswith('保留')]
    merged_x = [PAIRS[p][0] for p in merged_pairs]
    kept_x = [PAIRS[p][0] for p in kept_pairs]
    # 合并组：会员 -> 站点账号列表
    groups = OrderedDict()
    for p in merged_pairs:
        xid, did = PAIRS[p]
        groups.setdefault(did, []).append(xid)
    assert len(groups) == 5
    assert groups['M-01'] == ['X-01', 'X-02']
    n_before = len(SITES) + len(MEMBERS)          # 18
    n_after = len(MEMBERS) + len(kept_x)          # 12
    dedup = (n_before - n_after) / n_before
    assert n_before == 18 and n_after == 12
    assert abs(dedup - 1 / 3) < 1e-9
    print(f'validate OK: 合并{len(merged_pairs)}对/保留{len(kept_pairs)}对 '
          f'合并组{len(groups)} 档{n_before}→{n_after} 去重率{dedup:.1%}')
    return results, merged_pairs, kept_pairs, groups, n_before, n_after, dedup


# ================= xlsx 构建 =================
def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def pay_disp_of(m):
    out = []
    for typ, ident in m['pay']:
        if typ == 'CARD':
            out.append(f'{ident[0]}卡尾号{ident[1]}')
        else:
            out.append(f'{typ}:{ident}')
    return '；'.join(out)


def build_attachment1():
    wb, ws = new_book()
    ws.title = '跨境站点账号'
    rows = [(x['xid'], x['site'], x['email'], x['doc_type'], x['doc'], x['rname'],
             x['addr'], x['phone'], x['pay_disp'], x['dev'], x['note'])
            for x in SITES.values()]
    write_table(ws, f'棉朵BloomBaby · {BATCH} · 附件01 跨境站点账号主数据（10个）',
                ['账号ID', '站点', '注册邮箱', '实名证件类型', '证件号', '收货人名',
                 '收货地址', '联系手机号', '支付账户', '设备指纹', '站点备注'],
                rows, [9, 18, 30, 12, 12, 20, 46, 18, 34, 10, 30])
    ws = wb.create_sheet('候选配对')
    rows = [(pid, xid, SITES[xid]['site'], did, MEMBERS[did]['name'],
             '首轮模糊召回：邮箱本地部分/收货人名拼音近似+收货地址国内段重合')
            for pid, (xid, did) in PAIRS.items()]
    write_table(ws, '候选配对表（10对，召回≠判定，须逐对核验）',
                ['配对ID', '站点账号', '站点', '候选会员', '会员姓名', '召回依据'], rows,
                [9, 10, 20, 10, 12, 70])
    ws = wb.create_sheet('站点口径')
    rows = [
        ('实名证件', '跨境站点实名可为护照/当地ID；国内会员体系以身份证为基准，跨境另存「跨境备案护照」（附件02）'),
        ('支付账户', '站点侧按站点币种结算（USD/MYR/SGD/PHP/IDR）；同一实体卡在不同站点显示不同结算币种，映射口径见附件02/03'),
        ('收货地址', '跨境订单收货地址可为国外自购地址或国内收件地址（寄回国内/寄给家人）；国内地址可与会员默认地址比对'),
        ('联系手机号', '站点账号联系手机号可为当地号（+60/+65/+63/+62/+1）或国内号（+86）；会员海外联系号见会员主档'),
        ('设备指纹', '同一设备指纹=同一物理设备曾登录；家庭共用设备（平板/家用电脑）会产生跨账号命中但非同人证据'),
    ]
    write_table(ws, '站点字段口径与注意事项', ['口径项', '说明'], rows, [16, 110])
    save_wb(wb, os.path.join(ATT, '附件01_跨境站点账号与候选配对.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '会员主档'
    rows = [(m['did'], m['name'], m['email'], m['idcard'], m['passport'] or '（无备案护照）',
             m['phone'], m['os_phone'] or '—', pay_disp_of(m), m['addr'], m['dev'])
            for m in MEMBERS.values()]
    write_table(ws, f'棉朵BloomBaby · {BATCH} · 附件02 国内会员主档（8名）',
                ['会员ID', '姓名', '注册邮箱', '身份证号', '跨境备案护照', '国内手机号',
                 '海外联系号', '支付账户', '默认收货地址', '设备指纹'],
                rows, [9, 10, 28, 20, 14, 18, 18, 44, 46, 10])
    ws = wb.create_sheet('证件口径')
    rows = [
        ('身份证号', '18位（地址码6+生日8+顺序3+校验1）；仅国内会员体系使用'),
        ('跨境备案护照', '会员在跨境购/出国提货时向会员体系报备的护照号（E+8位）；站点实名护照经此字段映射命中'),
        ('当地ID', '部分站点允许当地证件实名（如印尼护照A+7位）；与国内证件无映射关系，无法直接比对'),
        ('口径差异', '同一客户在国内档用身份证、在跨境站点用护照：两证号码不同属正常口径差异，须走「备案护照」字段交叉映射；无备案护照的会员（M-03/M-05/M-07）EV-DOC结构性为0，属档案缺口而非否定证据'),
    ]
    write_table(ws, '证件号口径说明（跨体系映射）', ['口径项', '说明'], rows, [16, 110])
    ws = wb.create_sheet('支付映射口径')
    rows = [
        ('卡类映射', '同一实体卡=发卡行+卡尾号一致即同一支付账户，结算币种不同不影响（USD/MYR/SGD站点计价）'),
        ('PayPal', '按规范化邮箱判定（gmail去点/去别名）'),
        ('支付宝', '按规范化邮箱或手机号判定'),
        ('当地钱包', 'GCash/OVO等按绑定手机号判定；与国内支付账户无映射时判不命中'),
        ('家庭共用支付', '同一支付账户可被家庭成员共用（附属卡/家庭卡）：支付命中是同人强证据之一，但遇家庭共享地址豁免时不单独构成合并依据'),
    ]
    write_table(ws, '支付账户币种映射与口径', ['口径项', '说明'], rows, [16, 110])
    save_wb(wb, os.path.join(ATT, '附件02_国内会员主档与证件映射.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '邮箱规范化'
    rows = [
        ('E-01', '整体小写化', '大小写不敏感：Zhang.X@Gmail.com → zhang.x@gmail.com'),
        ('E-02', 'gmail去点', 'gmail/googlemail 本地部分的点不投递语义：zhang.xiaowen@gmail.com ≡ zhangxiaowen@gmail.com'),
        ('E-03', 'gmail去别名', '本地部分 + 及以后为别名尾巴不投递语义：zhang.xiaowen+my@gmail.com ≡ zhangxiaowen@gmail.com'),
        ('E-04', 'googlemail归并', 'googlemail.com 与 gmail.com 为同一邮箱服务：x@googlemail.com ≡ x@gmail.com'),
        ('E-05', '非gmail域不去点', 'qq/126/163/outlook/hotmail 等本地部分的点有投递语义：liu.siyuan@outlook.com ≠ liusiyuan@outlook.com（两个邮箱）；本地部分相同但域不同 ≠ 同一邮箱'),
        ('E-06', '判定', '规范化后完整地址全等 → EV-EML命中'),
    ]
    write_table(ws, '附件03 邮箱规范化规则（E-01~06）', ['编号', '规则', '说明/示例'], rows, [9, 22, 100])
    ws = wb.create_sheet('拼音与方言映射')
    rows = [(canon, '、'.join(sorted(vs))) for canon, vs in PINYIN_VARIANTS.items() if vs]
    write_table(ws, '收货人名拼音与方言拼写映射表（规范拼音←可接受变体）',
                ['规范拼音token', '可接受变体（大马/新加坡/粤语/闽南拼写）'], rows, [16, 60])
    ws = wb.create_sheet('名归一口径')
    rows = [
        ('N-01', 'token化：大写、剔除非字母、按空格分词；每个token经映射表归一到规范拼音'),
        ('N-02', '姓名token序列与会员标准拼音相同即命中；姓在前或姓在后（倒序）均命中：HUIMIN LI ≡ 李慧敏'),
        ('N-03', '给定名不同（名token集合不等）即不命中，且构成家庭豁免判定的「给定名不同」条件'),
        ('N-04', '拼音重名风险提示：常见名拼音相同≠同人，仅命中EV-NAM一项不构成合并依据'),
    ]
    write_table(ws, '收货人名归一判定口径（N-01~04）', ['编号', '口径'], rows, [9, 110])
    ws = wb.create_sheet('手机与地址')
    rows = [
        ('P-01', '手机号去空格/横杠/括号，保留国码前缀数字串；站点手机号=会员国内手机号 或 =会员海外联系号 均判EV-PHN命中'),
        ('A-01', '地址去空格、全角→半角、栋/座→幢标准化；标准化后全等判EV-ADR命中'),
        ('A-02', '国外地址（非国内门牌体系）与国内默认地址永不命中；站点收货地址为空判不命中'),
    ]
    write_table(ws, '手机号国码与地址标准化口径', ['编号', '口径'], rows, [9, 110])
    save_wb(wb, os.path.join(ATT, '附件03_名归一与规范化映射表.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '证据权重'
    rows = [(k, name, w) for k, (name, w) in EV_W.items()]
    rows.append(('合计', '证据权重合计', 100))
    write_table(ws, f'棉朵BloomBaby · {BATCH} · 附件04 证据项与权重（EV-01~07）',
                ['证据编号', '证据项', '权重分'], rows, [10, 70, 10])
    ws = wb.create_sheet('判定规则')
    rows = [
        ('R-01', '证据判定', '7项证据按附件03规范化后逐项判定✓/✗；命中项按权重计入原始分'),
        ('R-02', '强证据必要性', '任一合并判定（高置信或条件）须EV-PAY或EV-DOC至少一项命中；两项皆0者最高只能保留-观察池'),
        ('R-03', '阈值分级', '得分≥80→合并-高置信；55~79→合并-条件；40~54→保留-观察池；<40→保留-非同人'),
        ('R-FAM', '家庭共享地址豁免', 'EV-ADR命中 且 EV-NAM不命中 且 收货人给定名与会员给定名不同 → 触发FamilyFlag：EV-ADR得分置0、标注家庭共享地址，判定固定为保留-非同人·家庭边界（家庭共用支付/设备命中不单独升格）'),
        ('R-05', '合并主档归属', '合并以国内会员档为主档，站点账号作为子档归并；同人跨多站点账号同时并入同一主档'),
        ('R-06', '条件合并义务', '合并-条件判定：归并后30天内须补一项强证据（支付账户或证件）二次验证，逾期未补→降级观察池'),
        ('R-07', '观察池机制', '保留-观察池：30天内补证通道（邮箱验证送达/支付核验/证件核验），补一项强证据→升级合并-条件；连续90天无补证→降级保留-非同人'),
    ]
    write_table(ws, '判定规则与置信度分级（R-01~07）', ['规则编号', '规则', '口径'], rows, [10, 20, 110])
    ws = wb.create_sheet('输出要求')
    rows = [
        ('O-01', '逐对输出规范化执行记录、证据命中矩阵、原始分、豁免标记、豁免后分、档位与判定'),
        ('O-02', '合并组清单：主档会员ID+姓名，被并站点账号列表，合并类型（高置信/条件）'),
        ('O-03', '保留清单：逐对原因（观察池/非同人/家庭边界）与观察池后续验证安排'),
        ('O-04', '去重统计：合并前档案数（站点账号+会员）、合并后档案数、去重率'),
        ('O-05', '边界判例：家庭共享地址/同姓亲属/拼音重名/多站点同人/结构性缺失/弱证据不升格'),
    ]
    write_table(ws, '决策输出要求（O-01~05）', ['编号', '要求'], rows, [9, 110])
    save_wb(wb, os.path.join(ATT, '附件04_证据权重与置信度分级规则.xlsx'))


def build_attachment5(results):
    wb, ws = new_book()
    ws.title = '证据台账'
    ev_order = list(EV_W.keys())
    rows = []
    for pid, (xid, did) in PAIRS.items():
        r = results[pid]
        x, m = SITES[xid], MEMBERS[did]
        for e in ev_order:
            rows.append((pid, xid, did, e, EV_W[e][0],
                         r['detail'][e], '✓' if r['ev'][e] else '✗',
                         EV_W[e][1] if r['ev'][e] else 0))
    write_table(ws, f'棉朵BloomBaby · {BATCH} · 附件05 待核案件证据台账（10对×7项）',
                ['配对', '站点账号', '候选会员', '证据项', '证据定义', '规范化对照/判定依据', '命中', '得分'],
                rows, [8, 9, 9, 9, 50, 60, 6, 6])
    ws = wb.create_sheet('边界判例')
    rows = [
        ('B-01', '家庭共享地址+共用设备+共用支付卡', 'P-04：X-04收货人LIU FANG与M-03王建军给定名不同（实为配偶刘芳），地址/设备/中信卡3321三项命中仍判保留-非同人·家庭边界；ADR得分置0'),
        ('B-02', '同姓亲属陷阱', 'P-10：X-10收货人CHEN ZHIQIANG与M-04陈雅琴同姓不同名（配偶陈志强），共享家庭地址与中信万事达7788卡仍触发豁免→保留-非同人·家庭边界'),
        ('B-03', '拼音重名陷阱', 'P-08：X-08收货人SUN LI HUA与M-07孙丽华拼音完全相同，但邮箱同前缀不同域（gmail vs qq不算同一）、证件/支付/地址/设备均不命中→保留-非同人'),
        ('B-04', '多站点同人归并', 'P-01+P-02：同一客户在Lazada与Shopee各有一账号，邮箱不同、设备不同、手机号不同，但证件/支付/地址/姓名多证据互证→同时并入M-01主档'),
        ('B-05', '证件口径结构性缺失', 'M-03/M-05/M-07无跨境备案护照→EV-DOC恒0：属档案缺口非否定证据，不得据此判非同人'),
        ('B-06', '弱证据叠加不升格', 'P-06：EML/NAM/PHN/ADR/DEV五项弱证据命中得分45，无支付/证件强证据→保留-观察池，不因命中项多升格合并'),
    ]
    write_table(ws, '边界判例B-01~06（复算与争议处理基准）', ['编号', '判例', '声明'], rows, [9, 26, 110])
    save_wb(wb, os.path.join(ATT, '附件05_待核案件证据台账.xlsx'))


def build_deliverable(results, merged_pairs, kept_pairs, groups, n_before, n_after, dedup):
    wb, ws = new_book()
    ws.title = '项目概况与结论'
    n_hi = sum(1 for p, r in results.items() if r['tier'] == '合并-高置信')
    n_cond = sum(1 for p, r in results.items() if r['tier'] == '合并-条件')
    n_watch = sum(1 for p, r in results.items() if r['tier'] == '保留-观察池')
    n_diff = sum(1 for p, r in results.items() if r['tier'] == '保留-非同人')
    n_fam = sum(1 for p, r in results.items() if r['tier'] == '保留-非同人·家庭边界')
    rows = [
        ('核验批次', BATCH),
        ('数据窗口', WINDOW),
        ('候选配对', '10对（首轮模糊召回；站点分布：Lazada×4 / Shopee×3 / 独立站×3）'),
        ('判定汇总', f'合并-高置信{n_hi}对（P-01/P-02/P-05）；合并-条件{n_cond}对（P-03/P-07/P-09）；'
                     f'保留-观察池{n_watch}对（P-06）；保留-非同人{n_diff}对（P-08）；保留-家庭边界{n_fam}对（P-04/P-10）'),
        ('合并组', '5组：G-01 M-01张晓雯←{X-01,X-02}（同人双站点）；G-02 M-02李慧敏←{X-03}；G-03 M-04陈雅琴←{X-05}；G-04 M-06赵欣怡←{X-07}；G-05 M-08周晓芸←{X-09}'),
        ('去重统计', f'合并前{n_before}档（10站点+8会员）→合并后{n_after}档（8会员主档+4保留站点档）；去重率=({n_before}−{n_after})/{n_before}={dedup:.1%}'),
        ('主档归属', '国内会员档为主档，站点账号归并为子档；条件合并30天内补强证据二次验证'),
    ]
    write_table(ws, f'棉朵BloomBaby · 《跨境客户身份一致性核验与账号合并决策报告》Sheet1 项目概况与结论（{BATCH}）',
                ['字段', '内容'], rows, [16, 110])

    ws = wb.create_sheet('规范化执行记录')
    rows = []
    for pid, (xid, did) in PAIRS.items():
        x, m = SITES[xid], MEMBERS[did]
        r = results[pid]
        rows.append((pid, xid, did,
                     r['detail']['EV-EML'] + (' ✓' if r['ev']['EV-EML'] else ' ✗'),
                     r['detail']['EV-PHN'] + (' ✓' if r['ev']['EV-PHN'] else ' ✗'),
                     r['detail']['EV-DOC'] + (' ✓' if r['ev']['EV-DOC'] else ' ✗'),
                     r['detail']['EV-NAM'] + (' ✓' if r['ev']['EV-NAM'] else ' ✗'),
                     r['detail']['EV-ADR'] + (' ✓' if r['ev']['EV-ADR'] else ' ✗'),
                     r['detail']['EV-PAY'] + (' ✓' if r['ev']['EV-PAY'] else ' ✗')))
    write_table(ws, 'Sheet2 规范化执行记录（10对×六项规范化对照）',
                ['配对', '站点账号', '会员', '邮箱', '手机号', '证件', '收货人名', '地址', '支付账户'],
                rows, [8, 9, 8, 44, 44, 46, 34, 22, 50])

    ws = wb.create_sheet('证据命中矩阵')
    rows = []
    for pid, (xid, did) in PAIRS.items():
        r = results[pid]
        marks = ['✓' if r['ev'][e] else '✗' for e in EV_W]
        rows.append((pid, xid, did, *marks, r['raw'], r['adj'],
                     'FamilyFlag' if r['fam'] else ''))
    write_table(ws, 'Sheet3 证据命中矩阵（10对×EV-01~07，权重PAY30/DOC25/PHN15/DEV10/EML8/ADR7/NAM5）',
                ['配对', '站点账号', '会员', 'EV-PAY(30)', 'EV-DOC(25)', 'EV-PHN(15)', 'EV-DEV(10)',
                 'EV-EML(8)', 'EV-ADR(7)', 'EV-NAM(5)', '原始分', '豁免后分', '豁免标记'],
                rows, [8, 9, 8, 11, 11, 11, 11, 11, 11, 11, 8, 9, 12])

    ws = wb.create_sheet('置信度评分与分级')
    rows = []
    for pid, (xid, did) in PAIRS.items():
        r = results[pid]
        rows.append((pid, xid, did, r['adj'],
                     '是' if r['strong'] else '否',
                     r['tier'], 
                     '合并' if r['tier'].startswith('合并') else '保留'))
    write_table(ws, 'Sheet4 置信度评分与分级（≥80合并-高置信/55~79合并-条件/40~54观察/<40非同人/家庭豁免强制保留）',
                ['配对', '站点账号', '会员', '豁免后得分', '强证据命中', '档位判定', '决策'],
                rows, [8, 9, 8, 12, 12, 24, 10])

    ws = wb.create_sheet('合并组清单')
    rows = []
    for i, (did, xids) in enumerate(groups.items(), 1):
        m = MEMBERS[did]
        tiers = [results[p]['tier'] for p in merged_pairs if PAIRS[p][1] == did]
        rows.append((f'G-{i:02d}', f'{did} {m["name"]}', '、'.join(xids),
                     len(xids) + 1, '、'.join(sorted(set(tiers))),
                     '归并为会员主档子档' if '合并-条件' not in tiers else '归并+30天内补强证据二次验证'))
    write_table(ws, 'Sheet5 合并组清单（5组，会员档为主档）',
                ['合并组', '主档会员', '被并站点账号', '组内档数', '合并类型', '合并条件/义务'],
                rows, [9, 16, 20, 10, 24, 50])

    ws = wb.create_sheet('保留清单与原因')
    rows = []
    for pid in kept_pairs:
        xid, did = PAIRS[pid]
        r = results[pid]
        reasons = {
            'P-04': '收货人LIU FANG为M-03配偶刘芳：家庭共享地址/共用iPad/共用中信卡3321，FamilyFlag豁免→非同人',
            'P-06': '五项弱证据（邮箱/姓名/手机/地址/设备）得分45，无支付/证件强证据→观察池挂起待补证',
            'P-08': '仅拼音重名命中（5分）：印尼雅加达客户与青岛会员同名不同人，证件/支付/地址/设备皆不命中',
            'P-10': '收货人CHEN ZHIQIANG为M-04配偶陈志强：同姓不同名+共享家庭地址+共享万事达7788卡，FamilyFlag豁免→非同人',
        }
        rows.append((pid, xid, SITES[xid]['site'], did, r['adj'], r['tier'], reasons[pid]))
    write_table(ws, 'Sheet6 保留清单与原因（4对）',
                ['配对', '站点账号', '站点', '候选会员', '豁免后得分', '判定', '原因'],
                rows, [8, 9, 20, 10, 12, 24, 90])

    ws = wb.create_sheet('家庭边界判例')
    rows = [
        ('P-04', 'X-04(Lazada)↔M-03(王建军)', '收货人LIU FANG给定名与会员不同（配偶刘芳）；触发链：EV-ADR命中(北京海淀同址)+EV-NAM不命中+给定名不同→FamilyFlag；ADR置0后得分40（支付30+设备10仍命中：家庭共用iPad FP-C03与中信卡3321）→保留-非同人·家庭边界'),
        ('P-10', 'X-10(Lazada)↔M-04(陈雅琴)', '收货人CHEN ZHIQIANG给定名与会员不同（配偶陈志强，同姓）；触发链：EV-ADR命中(杭州同址)+EV-NAM不命中+给定名不同→FamilyFlag；ADR置0后得分30（支付30命中：家庭共享万事达7788卡）→保留-非同人·家庭边界'),
        ('规则声明', 'R-FAM', '家庭共用支付账户/共用设备命中不单独构成同人证据；EV-ADR豁免后得分仍参与展示但判定固定为保留-非同人·家庭边界'),
    ]
    write_table(ws, 'Sheet7 家庭共享地址边界判例（B-01/B-02）', ['配对/规则', '对象', '触发链路与豁免明细'],
                rows, [10, 28, 110])

    ws = wb.create_sheet('观察池与后续验证')
    rows = [
        ('P-06', 'X-06(独立站美区)↔M-05(刘思远)', '得分45：EML/NAM/PHN/ADR/DEV五项弱证据命中，EV-PAY/EV-DOC皆0',
         '①30天内向站点账号邮箱发验证邮件（邮箱已规范化同一，确认送达即补一项）；②下次支付/实名时核验支付账户或证件，命中即升级合并-条件；③连续90天无补证→降级保留-非同人'),
    ]
    write_table(ws, 'Sheet8 观察池与后续验证安排（R-07）', ['配对', '对象', '现状', '补证路径与升降级'],
                rows, [8, 34, 60, 80])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('规范化', '邮箱：gmail去点/去别名/googlemail归并（非gmail域不去点）；手机：去分隔符保国码含海外联系号路径；证件：大写去空格=身份证或备案护照；姓名：token归一+方言映射+倒序；地址：标准化全等；支付：卡类发卡行+尾号跨币种'),
        ('证据权重', 'PAY30/DOC25/PHN15/DEV10/EML8/ADR7/NAM5=100'),
        ('豁免', 'R-FAM：ADR命中+NAM不命中+给定名不同→FamilyFlag，ADR置0，固定保留-非同人·家庭边界'),
        ('分级', '≥80+强证据→合并-高置信；55~79+强证据→合并-条件（30天补强证据义务）；40~54或无强证据→保留-观察池；<40→保留-非同人'),
        ('去重率', '（合并前档案−合并后档案）/合并前档案=(18−12)/18=33.3%；分母=候选配对涉及档案数（10站点+8会员）'),
        ('判例声明', 'B-01~06见附件05；家庭共用支付/设备≠同人；同前缀不同域邮箱≠同一邮箱；无备案护照=结构性缺失非否定证据'),
    ]
    write_table(ws, 'Sheet9 口径说明与边界判例汇总', ['口径项', '声明'], rows, [14, 110])
    save_wb(wb, os.path.join(DEL, '跨境客户身份一致性核验与账号合并决策报告.xlsx'))


def write_stats(results, merged_pairs, kept_pairs, groups, n_before, n_after, dedup):
    ev_hits = {e: sum(1 for r in results.values() if r['ev'][e]) for e in EV_W}
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby跨境多站点客户身份一致性核验：Lazada/Shopee/独立站×国内会员同人比对+置信度分级+合并/保留决策',
        'batch': BATCH,
        'meta': {
            'meta_hit': False,
            'skill_desc': '', 'roles': '', 'ability_options': '', 'ability_pick': [],
            'note': 'P2无参考包，meta全部留空，领题后回填（spec-pending）',
        },
        'window': WINDOW,
        'pool': {
            'site_accounts': len(SITES), 'members': len(MEMBERS), 'candidate_pairs': len(PAIRS),
            'site_dist': {'Lazada': 4, 'Shopee': 3, 'Shopify独立站': 3},
        },
        'weights': {k: w for k, (_, w) in EV_W.items()},
        'weight_sum': sum(w for _, w in EV_W.values()),
        'thresholds': {'merge_hi': TIER_MERGE_HI, 'merge_cond': TIER_MERGE_COND,
                       'watch': TIER_WATCH, 'strong_evs': list(STRONG_EVS)},
        'evidence_hits': ev_hits,
        'pairs': {
            pid: {
                'xid': xid, 'did': did,
                'ev': results[pid]['ev'], 'raw': results[pid]['raw'],
                'family_flag': results[pid]['fam'], 'score': results[pid]['adj'],
                'strong': results[pid]['strong'], 'tier': results[pid]['tier'],
            } for pid, (xid, did) in PAIRS.items()
        },
        'verdicts': {
            'merge_hi': [p for p, r in results.items() if r['tier'] == '合并-高置信'],
            'merge_cond': [p for p, r in results.items() if r['tier'] == '合并-条件'],
            'watch': [p for p, r in results.items() if r['tier'] == '保留-观察池'],
            'keep_diff': [p for p, r in results.items() if r['tier'] == '保留-非同人'],
            'keep_family': [p for p, r in results.items() if r['tier'] == '保留-非同人·家庭边界'],
        },
        'merge_groups': {f'G-{i:02d}': {'master': did, 'name': MEMBERS[did]['name'], 'sites': xids}
                         for i, (did, xids) in enumerate(groups.items(), 1)},
        'dedup': {'before': n_before, 'after': n_after,
                  'merged_site_accounts': len(merged_pairs), 'kept_site_accounts': len(kept_pairs),
                  'dedup_rate': round(dedup * 100, 2)},
        'equations': {
            'score': 'Σ命中项权重（PAY30/DOC25/PHN15/DEV10/EML8/ADR7/NAM5=100），豁免对ADR置0',
            'P-04': '原始47=PAY30+ADR7+DEV10→豁免ADR→40',
            'P-10': '原始37=PAY30+ADR7→豁免ADR→30',
            'dedup': '(18−12)/18=33.3%',
        },
        'boundary_cases': [
            'B-01 P-04 家庭共享地址+共用设备+共用支付卡三项命中仍为非同人（配偶刘芳）',
            'B-02 P-10 同姓亲属给定名不同仍触发FamilyFlag（配偶陈志强，共享万事达7788）',
            'B-03 P-08 拼音重名+邮箱同前缀不同域=非同人（印尼客户SUN LI HUA vs 青岛孙丽华）',
            'B-04 P-01+P-02 同人双站点（Lazada+Shopee）同时并入M-01主档',
            'B-05 M-03/M-05/M-07无备案护照→EV-DOC结构性为0属缺口非否定证据',
            'B-06 P-06 五项弱证据45分不升格→观察池',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def main():
    results, merged_pairs, kept_pairs, groups, n_before, n_after, dedup = validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5(results)
    build_deliverable(results, merged_pairs, kept_pairs, groups, n_before, n_after, dedup)
    write_stats(results, merged_pairs, kept_pairs, groups, n_before, n_after, dedup)
    print(f'done tid={TID} merged={len(merged_pairs)} kept={len(kept_pairs)} '
          f'groups={len(groups)} dedup={dedup:.1%}')


if __name__ == '__main__':
    main()
