#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037404364017427 商家入驻与开店工作流 > 配置商家经营权限（P1，meta_hit=true）
场景：棉朵母婴跨境平台 BloomBaby，新店开业权限包配置。
  与参考题 7705057057644236582（在管22家商家双11大促权限包分配+违规调整+
  金牌升级+30条子账号审批+敏感操作/大促冻结）差异：
  - 对象为 2025-12 新店开业批次 18 家（非在管商家大促配置）；
  - 核心链路=类目经营权限开通（普通/特殊资质）+结算账户绑定核对+
    物流/发票功能开通清单核对+开业放行判定；
  - 违规为「同主体在营店违规连带」；金牌为「新店金牌权益预授」；
    子账号为「首批申请16条」；冻结窗口=双12（2025-12-10~12-15）。
  - 规则 OP-01~09（开通前提/类目资质/类目上限/违规连带/金牌预授/
    结算绑定/子账号审批/物流发票开通/放行与冻结标记）。
输入：附件01新店开业商家清单（18家）、附件02类目权限矩阵与开通前置条件、
  附件03新店开业权限配置规则OP-01~09、附件04结算账户与功能开通申请清单（18行）、
  附件05子账号首批申请清单（16条）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本按规则实际计算，保证可复算。
"""
import json, os, sys
from collections import defaultdict

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037404364017427")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

CFG_DATE = '2025-12-05'
FREEZE = '2025-12-10~2025-12-15'

# ============ 基础主数据 ============
# 类目：普通=满足开通前提即开通；特殊=另需对应资质审核通过
CATS = {
    '纸尿裤湿巾': ('普通', '—'),
    '奶粉辅食': ('特殊', '食品经营许可证'),
    '喂养':   ('普通', '—'),
    '家居寝具': ('普通', '—'),
    '洗护':   ('特殊', '化妆品备案'),
    '玩具':   ('特殊', '3C认证'),
    '服饰':   ('普通', '—'),
    '孕产':   ('普通', '—'),
    '健康监测': ('特殊', '二类医疗器械备案'),
    '出行装备': ('普通', '—'),
}
PACKS = {  # 店铺类型权限包
    '官方旗舰': dict(cat_cap=8, sub_cap=10, roles=['运营', '客服', '财务', '仓储'], gold=True),
    '品牌旗舰': dict(cat_cap=6, sub_cap=8,  roles=['运营', '客服', '财务', '仓储'], gold=True),
    '专营':    dict(cat_cap=4, sub_cap=5,  roles=['运营', '客服', '财务'],        gold=False),
    '普通':    dict(cat_cap=3, sub_cap=3,  roles=['运营', '客服'],               gold=False),
}
# 18家新店（申请类目顺序即申请顺序）
STORES = [
    dict(id='M-2001', name='棉朵海外旗舰店', entity='企业', stype='官方旗舰', sign='2025-11-20',
         deposit=True, subject=True,
         cats=['纸尿裤湿巾', '奶粉辅食', '喂养', '洗护', '玩具', '服饰', '孕产', '出行装备'],
         certs={'食品经营许可证', '化妆品备案', '3C认证', '二类医疗器械备案'},
         violate=0, brand='完整', subs_now=3),
    dict(id='M-2002', name='贝安萌品牌旗舰店', entity='企业', stype='品牌旗舰', sign='2025-11-21',
         deposit=True, subject=True,
         cats=['纸尿裤湿巾', '奶粉辅食', '喂养', '洗护', '玩具', '服饰'],
         certs={'食品经营许可证', '化妆品备案', '3C认证'}, violate=0, brand='完整', subs_now=1),
    dict(id='M-2003', name='优孕孕母婴专营店', entity='企业', stype='专营', sign='2025-11-21',
         deposit=True, subject=True, cats=['孕产', '纸尿裤湿巾', '喂养', '洗护'],
         certs={'化妆品备案'}, violate=7, brand='—', subs_now=0),
    dict(id='M-2004', name='萌萌玩具屋专营店', entity='企业', stype='专营', sign='2025-11-22',
         deposit=True, subject=True, cats=['玩具', '纸尿裤湿巾', '家居寝具', '服饰'],
         certs={'3C认证'}, violate=0, brand='—', subs_now=0),
    dict(id='M-2005', name='暖阳家居专营店', entity='企业', stype='专营', sign='2025-11-22',
         deposit=True, subject=True, cats=['家居寝具', '洗护', '孕产', '喂养', '出行装备'],
         certs={'化妆品备案'}, violate=0, brand='—', subs_now=0),
    dict(id='M-2006', name='宝贝出行品牌旗舰店', entity='企业', stype='品牌旗舰', sign='2025-11-24',
         deposit=True, subject=True, cats=['出行装备', '纸尿裤湿巾', '玩具'],
         certs={'3C认证'}, violate=0, brand='待补', subs_now=0),
    dict(id='M-2007', name='安途车品店', entity='个体工商户', stype='普通', sign='2025-11-24',
         deposit=True, subject=True, cats=['出行装备', '家居寝具', '洗护'],
         certs={'化妆品备案'}, violate=0, brand='—', subs_now=0),
    dict(id='M-2008', name='蜜芽喂养馆专营店', entity='企业', stype='专营', sign='2025-11-25',
         deposit=True, subject=True, cats=['喂养', '奶粉辅食', '纸尿裤湿巾', '洗护'],
         certs={'食品经营许可证', '化妆品备案'}, violate=11, brand='—', subs_now=0),
    dict(id='M-2009', name='星辰玩具工厂店', entity='企业', stype='普通', sign='2025-11-25',
         deposit=True, subject=True, cats=['玩具', '家居寝具', '服饰', '孕产'],
         certs={'3C认证'}, violate=0, brand='—', subs_now=0),
    dict(id='M-2010', name='小象服饰店', entity='个体工商户', stype='普通', sign='2025-11-26',
         deposit=True, subject=True, cats=['服饰', '孕产', '纸尿裤湿巾'],
         certs=set(), violate=0, brand='—', subs_now=2),
    dict(id='M-2011', name='乐孕母婴馆专营店', entity='企业', stype='专营', sign='2025-11-26',
         deposit=True, subject=True, cats=['奶粉辅食', '洗护', '喂养', '纸尿裤湿巾'],
         certs={'化妆品备案'}, violate=0, brand='—', subs_now=0),
    dict(id='M-2012', name='新芽母婴店', entity='个体工商户', stype='普通', sign='2025-11-27',
         deposit=True, subject=True, cats=['纸尿裤湿巾', '玩具', '健康监测'],
         certs={'3C认证'}, violate=0, brand='—', subs_now=0),
    dict(id='M-2013', name='初语婴童专营店', entity='企业', stype='专营', sign='2025-11-27',
         deposit=True, subject=True, cats=['纸尿裤湿巾', '喂养', '孕产', '服饰'],
         certs=set(), violate=0, brand='—', subs_now=1),
    dict(id='M-2014', name='糖果妈咪店', entity='个体工商户', stype='普通', sign='2025-11-28',
         deposit=False, subject=True, cats=['孕产', '喂养', '家居寝具'],
         certs=set(), violate=0, brand='—', subs_now=0),
    dict(id='M-2015', name='宝贝集合店专营店', entity='企业', stype='专营', sign='2025-11-28',
         deposit=True, subject=True, cats=['奶粉辅食', '玩具', '纸尿裤湿巾', '洗护'],
         certs={'食品经营许可证', '化妆品备案'}, violate=6, brand='—', subs_now=0),
    dict(id='M-2016', name='棉朵香港专营店', entity='香港主体', stype='专营', sign='2025-12-01',
         deposit=True, subject=True, cats=['奶粉辅食', '纸尿裤湿巾', '喂养', '洗护'],
         certs={'食品经营许可证', '化妆品备案'}, violate=0, brand='—', subs_now=0),
    dict(id='M-2017', name='全家福母婴店', entity='个体工商户', stype='普通', sign='2025-12-01',
         deposit=True, subject=False, cats=['纸尿裤湿巾', '家居寝具', '服饰'],
         certs=set(), violate=0, brand='—', subs_now=0),
    dict(id='M-2018', name='乐蓓健康专营店', entity='企业', stype='专营', sign='2025-12-02',
         deposit=True, subject=True, cats=['健康监测', '喂养', '洗护', '孕产'],
         certs={'二类医疗器械备案', '化妆品备案'}, violate=0, brand='—', subs_now=0),
]
SMAP = {s['id']: s for s in STORES}

# 附件04：结算账户与功能开通申请（raw 输入，结论由规则推导）
APPLY = {
    'M-2001': dict(acct='对公账户', usd=True,  ccy='CNY+USD', remit=0.52, back=0.52,
                   logi='保税仓', addr='已备案', xborder=True,  customs='HKGS2025-0481',
                   inv='增值税专用发票', tax='一般纳税人'),
    'M-2002': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.31, back=0.31,
                   logi='平台仓配', addr='已备案', xborder=False, customs='—',
                   inv='增值税专用发票', tax='一般纳税人'),
    'M-2003': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.44, back=0.44,
                   logi='自发货', addr='已备案', xborder=False, customs='—',
                   inv='电子普票', tax='小规模纳税人'),
    'M-2004': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.27, back=0.27,
                   logi='平台仓配', addr='已备案', xborder=False, customs='—',
                   inv='电子普票', tax='小规模纳税人'),
    'M-2005': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.68, back=0.86,
                   logi='自发货', addr='未备案', xborder=False, customs='—',
                   inv='增值税专用发票', tax='小规模纳税人'),
    'M-2006': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.35, back=0.35,
                   logi='平台仓配', addr='已备案', xborder=False, customs='—',
                   inv='增值税专用发票', tax='一般纳税人'),
    'M-2007': dict(acct='法人个人账户', usd=False, ccy='CNY', remit=0.19, back=0.19,
                   logi='自发货', addr='已备案', xborder=False, customs='—',
                   inv='电子普票', tax='小规模纳税人'),
    'M-2008': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.51, back=0.51,
                   logi='平台仓配', addr='已备案', xborder=False, customs='—',
                   inv='电子普票', tax='一般纳税人'),
    'M-2009': dict(acct='法人个人账户', usd=False, ccy='CNY', remit=0.22, back=0.22,
                   logi='自发货', addr='已备案', xborder=False, customs='—',
                   inv='电子普票', tax='小规模纳税人'),
    'M-2010': dict(acct='法人个人账户', usd=False, ccy='CNY', remit=0.13, back=0.13,
                   logi='自发货', addr='已备案', xborder=False, customs='—',
                   inv='电子普票', tax='小规模纳税人'),
    'M-2011': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.46, back=0.46,
                   logi='平台仓配', addr='已备案', xborder=False, customs='—',
                   inv='增值税专用发票', tax='小规模纳税人'),
    'M-2012': dict(acct='法人个人账户', usd=False, ccy='CNY', remit=0.11, back=0.11,
                   logi='自发货', addr='已备案', xborder=False, customs='—',
                   inv='电子普票', tax='小规模纳税人'),
    'M-2013': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.29, back=0.29,
                   logi='平台仓配', addr='已备案', xborder=False, customs='—',
                   inv='增值税专用发票', tax='一般纳税人'),
    'M-2014': dict(acct='法人个人账户', usd=False, ccy='CNY', remit=0.16, back=None,
                   logi='平台仓配', addr='已备案', xborder=False, customs='—',
                   inv='电子普票', tax='小规模纳税人'),
    'M-2015': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.38, back=0.38,
                   logi='平台仓配', addr='已备案', xborder=False, customs='—',
                   inv='电子普票', tax='小规模纳税人'),
    'M-2016': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.57, back=0.57,
                   logi='保税仓', addr='已备案', xborder=True, customs='HKGS2025-1120',
                   inv='形式发票', tax='—'),
    'M-2017': dict(acct='法人个人账户', usd=False, ccy='CNY', remit=0.09, back=None,
                   logi='自发货', addr='未备案', xborder=False, customs='—',
                   inv='电子普票', tax='小规模纳税人'),
    'M-2018': dict(acct='对公账户', usd=False, ccy='CNY', remit=0.41, back=0.41,
                   logi='平台仓配', addr='已备案', xborder=False, customs='—',
                   inv='增值税专用发票', tax='一般纳税人'),
}
# 附件05：子账号首批申请（处理顺序=申请日期+编号）
SUB_REQ = [
    ('SA-2025-101', 'M-2001', '运营', '2025-12-01'),
    ('SA-2025-102', 'M-2001', '仓储', '2025-12-01'),
    ('SA-2025-103', 'M-2002', '客服', '2025-12-01'),
    ('SA-2025-104', 'M-2003', '仓储', '2025-12-01'),
    ('SA-2025-105', 'M-2004', '财务', '2025-12-01'),
    ('SA-2025-106', 'M-2004', '运营', '2025-12-01'),
    ('SA-2025-107', 'M-2007', '财务', '2025-12-02'),
    ('SA-2025-108', 'M-2007', '运营', '2025-12-02'),
    ('SA-2025-109', 'M-2008', '运营', '2025-12-02'),
    ('SA-2025-110', 'M-2009', '店长', '2025-12-02'),
    ('SA-2025-111', 'M-2009', '运营', '2025-12-02'),
    ('SA-2025-112', 'M-2010', '客服', '2025-12-03'),
    ('SA-2025-113', 'M-2010', '运营', '2025-12-03'),
    ('SA-2025-114', 'M-2011', '财务', '2025-12-03'),
    ('SA-2025-115', 'M-2012', '运营', '2025-12-03'),
    ('SA-2025-116', 'M-2016', '仓储', '2025-12-04'),
]

# ============ 规则引擎（OP-01~09） ============
def premise_ok(s):
    """OP-01 开通前提：主体资质通过+保证金足额。"""
    return s['subject'] and s['deposit']

def cat_results(s):
    """OP-02/03：逐类目判定 -> [(cat, 判定, 说明)]"""
    out = []
    cap = PACKS[s['stype']]['cat_cap']
    ok_pre = premise_ok(s)
    for i, c in enumerate(s['cats']):
        ctype, req = CATS[c]
        if not ok_pre:
            reason = '保证金未足额' if not s['deposit'] else '主体资质审核待补'
            out.append((c, '暂缓', f'OP-01前提不满足（{reason}），补足后重审'))
            continue
        if i >= cap:
            out.append((c, '驳回', f'OP-03超{s["stype"]}类目上限{cap}个（按申请顺序保留前{cap}）'))
            continue
        if ctype == '特殊' and req not in s['certs']:
            out.append((c, '驳回', f'OP-02特殊类目需{req}，未提交/未过审→待补资质'))
            continue
        out.append((c, '开通', ''))
    return out

def violate_adj(s):
    """OP-04 违规连带。"""
    v = s['violate']
    if v >= 10: return '营销推广冻结+商品改价需审批', f'同主体在营店违规扣分{v}≥10'
    if v >= 6:  return '营销推广降一级（操作→查看）', f'同主体在营店违规扣分{v}∈[6,9]'
    return '不调整', ''

def gold_grant(s):
    """OP-05 金牌权益预授。"""
    if not PACKS[s['stype']]['gold']:
        return '不预授', f'{s["stype"]}无金牌预授资格'
    if s['brand'] != '完整':
        return '不预授', '品牌授权链待补'
    if not s['deposit']:
        return '不预授', '保证金未足额'
    if s['violate'] >= 6:
        return '不预授', f'违规连带扣分{s["violate"]}'
    return '预授', '数据看板升级为本店+类目对标'

def settle_result(s, a):
    """OP-06 结算账户绑定核对。"""
    e = s['entity']
    if e == '企业' and a['acct'] != '对公账户':
        return '驳回', '账户类型不符：企业主体须绑定对公账户，法人个人账户不可用'
    if e == '香港主体' and not (a['acct'] == '对公账户' and a['usd']):
        return '驳回', '香港主体须对公人民币+USD外币双账户，缺USD外币账户待补'
    if a['back'] is None:
        return '待验证', '平台打款待商户回填金额验证'
    if abs(a['remit'] - a['back']) > 1e-9:
        return '驳回', f'打款金额不符：平台打款{a["remit"]:.2f}元，商户回填{a["back"]:.2f}元，重新打款验证'
    return '已绑定', '打款验证通过'

def logi_result(s, a, cats_ok):
    """OP-08 物流功能开通核对。"""
    m = a['logi']
    if m == '平台仓配':
        if not s['deposit']:
            return '暂缓', '保证金未足额，补足后开通'
        if cats_ok < 1:
            return '暂缓', '无已开通类目'
        return '开通', '保证金足额+已开通类目≥1'
    if m == '自发货':
        return ('开通', '退货地址已备案') if a['addr'] == '已备案' else ('驳回', '退货地址未备案，补备案后开通')
    if m == '保税仓':
        ok = (s['entity'] == '香港主体' or a['xborder']) and a['customs'] != '—'
        return ('开通', '跨境资质+海关备案号齐全') if ok else ('驳回', '跨境资质或海关备案号缺失')
    return '驳回', '未知物流模式'

def inv_result(s, a):
    """OP-08 发票功能开通核对。"""
    t = a['inv']
    if t == '增值税专用发票':
        if s['entity'] == '香港主体':
            return '驳回', '香港主体不可开增值税专票，改开形式发票'
        if not s['subject']:
            return '暂缓', '主体资质审核待补'
        if a['tax'] != '一般纳税人':
            return '驳回', '非一般纳税人，改开电子普票'
        return '开通', '一般纳税人资格满足'
    if t == '电子普票':
        return ('开通', '主体资质通过') if s['subject'] else ('暂缓', '主体资质审核待补')
    if t == '形式发票':
        return ('开通', '香港主体适用') if s['entity'] == '香港主体' else ('驳回', '仅香港主体可开形式发票')
    return '驳回', '未知发票类型'

def sub_approve():
    """OP-07 子账号首批审批：日期+编号顺序，白名单+上限+店长唯一。"""
    res = []
    used = defaultdict(int)
    for rid, sid, role, d in sorted(SUB_REQ, key=lambda x: (x[3], x[0])):
        s = SMAP[sid]
        if role == '店长':
            res.append((rid, sid, s['name'], role, d, '驳回', '店长=店铺管理员唯一角色，不可作为子账号申请'))
            continue
        if role not in PACKS[s['stype']]['roles']:
            res.append((rid, sid, s['name'], role, d, '驳回',
                        f'角色不允许：{s["stype"]}白名单={"/".join(PACKS[s["stype"]]["roles"])}'))
            continue
        cap = PACKS[s['stype']]['sub_cap']
        if s['subs_now'] + used[sid] >= cap:
            res.append((rid, sid, s['name'], role, d, '驳回',
                        f'超上限：{s["stype"]}子账号上限{cap}，当前{s["subs_now"]}+已批{used[sid]}'))
            continue
        used[sid] += 1
        res.append((rid, sid, s['name'], role, d, '批准', f'{s["stype"]}上限{cap}，开通后{s["subs_now"]+used[sid]}/{cap}'))
    return res

# ============ 计算 ============
CAT_RES = {s['id']: cat_results(s) for s in STORES}
CATS_OK = {sid: sum(1 for r in res if r[1] == '开通') for sid, res in CAT_RES.items()}
VIO_RES = {s['id']: violate_adj(s) for s in STORES}
GOLD_RES = {s['id']: gold_grant(s) for s in STORES}
SET_RES = {sid: settle_result(SMAP[sid], a) for sid, a in APPLY.items()}
LOG_RES = {sid: logi_result(SMAP[sid], a, CATS_OK[sid]) for sid, a in APPLY.items()}
INV_RES = {sid: inv_result(SMAP[sid], a) for sid, a in APPLY.items()}
SUB_RES = sub_approve()

def open_judge(sid):
    s = SMAP[sid]
    if CATS_OK[sid] >= 1 and SET_RES[sid][0] == '已绑定' and LOG_RES[sid][0] == '开通' and INV_RES[sid][0] == '开通':
        return '可开业', '—'
    todos = []
    if CATS_OK[sid] < 1:
        pend = [r for r in CAT_RES[sid] if r[1] == '暂缓']
        todos.append('类目权限全部暂缓：' + (pend[0][2] if pend else '无可开通类目'))
    if SET_RES[sid][0] == '待验证':
        todos.append('结算账户打款待回填验证')
    elif SET_RES[sid][0] == '驳回':
        todos.append('结算账户：' + SET_RES[sid][1])
    if LOG_RES[sid][0] != '开通':
        todos.append('物流功能：' + LOG_RES[sid][1])
    if INV_RES[sid][0] != '开通':
        todos.append('发票功能：' + INV_RES[sid][1])
    rej = [r for r in CAT_RES[sid] if r[1] == '驳回']
    if rej:
        todos.append('驳回类目待办：' + '、'.join(f'{c}({w.split("，")[0].split("：")[0]})' for c, _, w in rej))
    return '暂缓开业', '；'.join(todos)

OPEN_RES = {s['id']: open_judge(s['id']) for s in STORES}

# ============ 汇总打印（供 spec/golden 引用） ============
n_cat_req = sum(len(s['cats']) for s in STORES)
n_cat_ok = sum(1 for res in CAT_RES.values() for r in res if r[1] == '开通')
n_cat_rej = sum(1 for res in CAT_RES.values() for r in res if r[1] == '驳回')
n_cat_pend = sum(1 for res in CAT_RES.values() for r in res if r[1] == '暂缓')
print('=== 类目 ==='); print(f'  申请{n_cat_req} 开通{n_cat_ok} 驳回{n_cat_rej} 暂缓{n_cat_pend}')
for sid, res in CAT_RES.items():
    bad = [f'{c}:{v}' for c, v, _ in res if v != '开通']
    if bad: print(f'  {sid} {SMAP[sid]["name"]}: {"; ".join(bad)}')
print('=== 违规连带 ==='); print(' ', {k: v[0] for k, v in VIO_RES.items() if v[0] != '不调整'})
print('=== 金牌预授 ==='); print(' ', [k for k, v in GOLD_RES.items() if v[0] == '预授'])
print('=== 结算 ===')
cnt = defaultdict(int)
for k, v in SET_RES.items():
    cnt[v[0]] += 1
    if v[0] != '已绑定': print(f'  {k}: {v[0]} {v[1]}')
print(' ', dict(cnt))
print('=== 子账号 ===')
scnt = defaultdict(int)
for r in SUB_RES:
    scnt[r[5]] += 1
    if r[5] == '驳回': print(f'  {r[0]} {r[1]} {r[3]}: {r[6]}')
print(' ', dict(scnt))
print('=== 物流/发票 ===')
lcnt = defaultdict(int); icnt = defaultdict(int)
for k, v in LOG_RES.items():
    lcnt[v[0]] += 1
    if v[0] != '开通': print(f'  物流 {k}: {v[0]} {v[1]}')
for k, v in INV_RES.items():
    icnt[v[0]] += 1
    if v[0] != '开通': print(f'  发票 {k}: {v[0]} {v[1]}')
print('  物流', dict(lcnt), ' 发票', dict(icnt))
print('=== 开业 ===')
ocnt = defaultdict(int)
for k, v in OPEN_RES.items():
    ocnt[v[0]] += 1
    if v[0] != '可开业': print(f'  {k} {SMAP[k]["name"]}: {v[1]}')
print(' ', dict(ocnt))

# ============ 写附件 ============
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

# ---- 附件01 新店开业商家清单 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '新店开业商家清单'
data = [[s['id'], s['name'], s['entity'], s['stype'], s['sign'],
         '足额' if s['deposit'] else '未足额', '通过' if s['subject'] else '待补',
         '、'.join(s['cats']), '、'.join(sorted(s['certs'])) if s['certs'] else '—',
         s['violate'], s['brand'], s['subs_now']] for s in STORES]
sheet(ws, ['店铺ID', '店铺名称', '主体类型', '店铺类型', '签约日期', '保证金状态', '主体资质审核',
           '申请经营类目（按申请顺序）', '已提交特殊类目资质', '同主体在营店违规扣分', '品牌授权链', '当前子账号数'],
      data, [10, 20, 12, 10, 12, 10, 12, 46, 30, 14, 10, 10],
      f'棉朵母婴跨境平台BloomBaby · 附件01 新店开业商家清单（配置基准日{CFG_DATE}，18家）',
      notes=['说明：①本表为OP-01~09全部判定的输入底表；②申请经营类目按商家提交顺序排列，OP-03类目上限按此顺序保留；③已提交特殊类目资质=商家入驻资料中已上传且过审的资质；④同主体在营店违规扣分=风控系统登记的同一主体名下在营店铺累计扣分，用于OP-04违规连带；⑤品牌授权链仅旗舰类店铺适用（专营/普通标记"—"）；⑥当前子账号数=店铺创建流程中已预开通的子账号数，OP-07审批时占用上限。'])
wb.save(os.path.join(ATT, '附件01_新店开业商家清单.xlsx'))

# ---- 附件02 类目权限矩阵与开通前置条件 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '类目权限矩阵'
data = [[c, t, req, '满足OP-01前提即开通' if t == '普通' else f'须提交{req}且审核通过（OP-02）']
        for c, (t, req) in CATS.items()]
sheet(ws, ['经营类目', '类目类型', '经营所需资质', '开通条件'], data, [14, 10, 22, 56],
      '棉朵母婴跨境平台BloomBaby · 附件02 类目经营权限矩阵（一级类目10个）',
      notes=['说明：特殊类目4个（奶粉辅食/洗护/玩具/健康监测）按监管要求绑定资质，资质未提交或未过审则该类目驳回"待补资质"，不影响同店其他类目判定。'])
ws2 = wb.create_sheet('店铺类型权限包')
data2 = [[t, p['cat_cap'], p['sub_cap'], '/'.join(p['roles']) + '（店长=店铺管理员唯一角色不可申请）',
          '有（OP-05）' if p['gold'] else '无'] for t, p in PACKS.items()]
sheet(ws2, ['店铺类型', '经营类目上限', '子账号上限', '子账号角色白名单', '金牌权益预授资格'],
      data2, [12, 12, 10, 52, 16],
      '棉朵母婴跨境平台BloomBaby · 附件02 店铺类型权限包矩阵',
      notes=['说明：①经营类目上限=单店可同时开通的经营类目数（OP-03）；②子账号上限含已预开通账号（OP-07）；③金牌权益预授仅限旗舰类店铺且须品牌授权链完整（OP-05）。'])
ws3 = wb.create_sheet('功能开通前置条件')
data3 = [
    ['结算账户绑定', '企业主体', '对公账户（人民币）；法人个人账户不可用', 'OP-06'],
    ['结算账户绑定', '个体工商户', '对公账户或法人个人账户均可', 'OP-06'],
    ['结算账户绑定', '香港主体', '对公账户（人民币）+USD外币账户双账户', 'OP-06'],
    ['结算账户绑定', '通用验证', '平台打款金额与商户回填金额一致→已绑定；不符→驳回重打款；未回填→待验证', 'OP-06'],
    ['物流-平台仓配', '全部主体', '保证金足额+已开通经营类目≥1', 'OP-08'],
    ['物流-自发货', '全部主体', '退货地址已备案', 'OP-08'],
    ['物流-保税仓', '跨境业务', '跨境资质（香港主体或已签跨境协议）+海关备案号', 'OP-08'],
    ['发票-电子普票', '全部主体', '主体资质审核通过（默认开通项）', 'OP-08'],
    ['发票-增值税专用发票', '境内主体', '一般纳税人资格+主体资质审核通过', 'OP-08'],
    ['发票-形式发票', '香港主体', '仅香港主体可申请', 'OP-08'],
]
sheet(ws3, ['功能项', '适用对象', '开通前置条件', '规则依据'], data3, [20, 12, 62, 10],
      '棉朵母婴跨境平台BloomBaby · 附件02 结算/物流/发票功能开通前置条件',
      notes=['说明：本表为附件04逐项申请核对的前置条件基准；任一前置不满足→驳回或暂缓并给出待办（OP-08）。'])
wb.save(os.path.join(ATT, '附件02_类目权限矩阵与开通前置条件.xlsx'))

# ---- 附件03 新店开业权限配置规则 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '配置规则OP-01~09'
rules = [
    ['OP-01', '开通前提', '主体资质审核通过且保证金足额缴纳，方可开通经营类目权限与平台仓配物流；不满足则该店全部类目申请标记"暂缓"（不计入驳回），补足后重审'],
    ['OP-02', '类目资质', '普通类目满足OP-01即开通；特殊类目（奶粉辅食=食品经营许可证、洗护=化妆品备案、玩具=3C认证、健康监测=二类医疗器械备案）须对应资质已提交且过审，否则驳回"待补资质"'],
    ['OP-03', '类目上限', '单店经营类目上限：官方旗舰≤8、品牌旗舰≤6、专营≤4、普通≤3；申请数超上限时按申请顺序保留前N个，超出类目驳回"超类目上限"'],
    ['OP-04', '违规连带', '同主体在营店违规扣分6~9→新店营销推广降一级（操作→查看）；≥10→营销推广冻结且商品改价需审批；<6不调整'],
    ['OP-05', '金牌预授', '官方旗舰/品牌旗舰且品牌授权链完整、保证金足额、无违规连带（扣分<6）→金牌商家权益预授：数据看板升级为"本店+类目对标"；专营/普通无预授资格'],
    ['OP-06', '结算绑定', '企业→对公人民币账户；个体工商户→对公或法人个人账户；香港主体→对公人民币+USD外币双账户；平台打款金额与商户回填一致→已绑定，金额不符→驳回重打款，未回填→待验证'],
    ['OP-07', '子账号首批审批', '按申请日期+编号顺序逐条处理；角色须在店铺类型白名单内；店长=店铺管理员唯一角色不可作为子账号；已开通数+已批数达上限→驳回"超上限"'],
    ['OP-08', '功能开通核对', '物流：平台仓配需保证金足额+已开通类目≥1，自发货需退货地址已备案，保税仓需跨境资质+海关备案号；发票：电子普票需主体资质通过，增值税专票需一般纳税人资格，形式发票仅香港主体'],
    ['OP-09', '放行与标记', '开业放行=已开通类目≥1+结算已绑定+物流≥1开通+发票≥1开通，否则暂缓开业并列待办；结算账户绑定/变更=敏感操作→权限管理员+风控专员双审；双12大促期2025-12-10~12-15全部新店商品改价与新增营销投放冻结'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], rules, [10, 16, 110],
      f'棉朵母婴跨境平台BloomBaby · 附件03 新店开业权限配置规则（OP-01~09，{CFG_DATE}版）',
      notes=['口径说明：①暂缓≠驳回，暂缓项满足前提后重审开通；②违规连带不阻断开业放行，仅调整营销/改价权限；③子账号审批结果独立输出，账号生效以店铺开业放行为准；④本规则为配置核对唯一依据。'])
wb.save(os.path.join(ATT, '附件03_新店开业权限配置规则.xlsx'))

# ---- 附件04 结算账户与功能开通申请清单 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '结算账户申请'
data = [[sid, SMAP[sid]['name'], SMAP[sid]['entity'], a['acct'], '是' if a['usd'] else '否',
         a['ccy'], a['remit'], a['back'] if a['back'] is not None else '（未回填）']
        for sid, a in APPLY.items()]
sheet(ws, ['店铺ID', '店铺名称', '主体类型', '申请账户类型', '含USD外币账户', '币种',
           '平台打款金额(元)', '商户回填金额(元)'], data,
      [10, 20, 12, 14, 12, 10, 14, 14],
      '棉朵母婴跨境平台BloomBaby · 附件04 结算账户绑定申请清单（18家）',
      notes=['说明：①结算账户规则见附件02前置条件与附件03 OP-06；②商户回填金额=商户在打款验证页面回填的收到金额，"（未回填）"=验证未完成；③结算账户绑定/变更为敏感操作，须权限管理员+风控专员双审（OP-09）。'])
ws2 = wb.create_sheet('物流与发票开通申请')
data2 = [[sid, SMAP[sid]['name'], a['logi'], a['addr'],
          '已签跨境协议' if a['xborder'] else ('香港主体' if SMAP[sid]['entity'] == '香港主体' else '无'),
          a['customs'], a['inv'], a['tax']] for sid, a in APPLY.items()]
sheet(ws2, ['店铺ID', '店铺名称', '申请物流模式', '退货地址备案', '跨境资质', '海关备案号',
            '申请发票类型', '纳税人类型'], data2,
      [10, 20, 12, 12, 14, 18, 16, 14],
      '棉朵母婴跨境平台BloomBaby · 附件04 物流/发票功能开通申请清单（18家）',
      notes=['说明：①物流前置条件=平台仓配（保证金足额+类目≥1）/自发货（退货地址备案）/保税仓（跨境资质+海关备案号）；②发票前置条件=电子普票（主体资质通过）/增值税专票（一般纳税人）/形式发票（仅香港主体），见附件02/03。'])
wb.save(os.path.join(ATT, '附件04_结算账户与功能开通申请清单.xlsx'))

# ---- 附件05 子账号首批申请清单 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '子账号首批申请'
data = [[rid, sid, SMAP[sid]['name'], SMAP[sid]['stype'], role, d, SMAP[sid]['subs_now'],
         PACKS[SMAP[sid]['stype']]['sub_cap']] for rid, sid, role, d in SUB_REQ]
sheet(ws, ['申请编号', '店铺ID', '店铺名称', '店铺类型', '申请角色', '申请日期', '当前子账号数', '子账号上限'],
      data, [13, 10, 20, 10, 10, 12, 12, 10],
      '棉朵母婴跨境平台BloomBaby · 附件05 新店子账号首批申请清单（16条）',
      notes=['说明：①按申请日期+编号顺序逐条审批（OP-07），前序批准占用上限名额；②角色须在店铺类型白名单内；③店长=店铺管理员唯一角色不可申请。'])
wb.save(os.path.join(ATT, '附件05_子账号首批申请清单.xlsx'))

# ============ deliverable 新店开业权限配置核对表 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '新店权限配置总表'
d = []
for s in STORES:
    sid = s['id']
    d.append([sid, s['name'], s['entity'], s['stype'], CATS_OK[sid],
              '、'.join(c for c, v, _ in CAT_RES[sid] if v == '开通') or '—',
              VIO_RES[sid][0], GOLD_RES[sid][0],
              SET_RES[sid][0], LOG_RES[sid][0], INV_RES[sid][0],
              OPEN_RES[sid][0], OPEN_RES[sid][1]])
sheet(ws, ['店铺ID', '店铺名称', '主体类型', '店铺类型', '类目开通数', '已开通类目',
           '违规连带调整(OP-04)', '金牌预授(OP-05)', '结算账户(OP-06)', '物流功能(OP-08)',
           '发票功能(OP-08)', '开业判定(OP-09)', '待办事项'],
      d, [10, 18, 11, 10, 9, 40, 24, 12, 12, 12, 12, 11, 52],
      f'棉朵母婴跨境平台BloomBaby · 新店开业权限配置总表（基准日{CFG_DATE}）',
      notes=['口径说明：①类目开通数/已开通类目由附件01申请类目+附件02矩阵按OP-01~03复算；②违规连带/金牌预授按OP-04/05；③结算/物流/发票结论由附件04逐项核对；④开业判定=OP-09四要素齐备。'])

ws2 = wb.create_sheet('类目权限开通明细')
d2 = []
for s in STORES:
    for c, v, w in CAT_RES[s['id']]:
        t, req = CATS[c]
        d2.append([s['id'], s['name'], s['stype'], c, t, req,
                   '已提交' if req in s['certs'] else ('—' if t == '普通' else '未提交'), v, w or '—'])
sheet(ws2, ['店铺ID', '店铺名称', '店铺类型', '申请类目', '类目类型', '所需资质', '资质状态', '判定', '判定说明'],
      d2, [10, 18, 10, 12, 9, 18, 10, 8, 52],
      f'棉朵母婴跨境平台BloomBaby · 类目权限开通明细（73条申请，按店按申请顺序）',
      notes=['口径说明：判定=开通/驳回/暂缓；暂缓=OP-01前提不满足（保证金/主体资质），不计入驳回；驳回含超类目上限与特殊资质待补。'])

ws3 = wb.create_sheet('结算账户核对')
d3 = []
for sid, a in APPLY.items():
    s = SMAP[sid]
    req = ('对公账户' if s['entity'] == '企业' else
           '对公或法人个人账户' if s['entity'] == '个体工商户' else '对公+USD外币双账户')
    d3.append([sid, s['name'], s['entity'], req, a['acct'], '是' if a['usd'] else '否',
               a['remit'], a['back'] if a['back'] is not None else '（未回填）',
               SET_RES[sid][0], SET_RES[sid][1]])
sheet(ws3, ['店铺ID', '店铺名称', '主体类型', '要求账户类型', '申请账户类型', '含USD账户',
            '平台打款(元)', '商户回填(元)', '核对结论', '核对说明'],
      d3, [10, 18, 11, 20, 14, 9, 10, 10, 10, 56],
      f'棉朵母婴跨境平台BloomBaby · 结算账户绑定核对结果（OP-06）',
      notes=['口径说明：核对结论=已绑定/待验证/驳回；金额一致判定精确到分；结算账户绑定与变更为敏感操作，须权限管理员+风控专员双审。'])

ws4 = wb.create_sheet('功能开通核对')
d4 = []
for sid, a in APPLY.items():
    s = SMAP[sid]
    d4.append([sid, s['name'], a['logi'], LOG_RES[sid][0], LOG_RES[sid][1],
               a['inv'], INV_RES[sid][0], INV_RES[sid][1]])
sheet(ws4, ['店铺ID', '店铺名称', '申请物流模式', '物流结论', '物流说明',
            '申请发票类型', '发票结论', '发票说明'],
      d4, [10, 18, 12, 10, 40, 14, 10, 40],
      f'棉朵母婴跨境平台BloomBaby · 物流/发票功能开通核对结果（OP-08）',
      notes=['口径说明：物流结论=开通/驳回/暂缓；发票结论=开通/驳回/暂缓；前置条件见附件02功能开通前置条件表。'])

ws5 = wb.create_sheet('子账号审批结果')
d5 = [[r[0], r[1], r[2], SMAP[r[1]]['stype'], r[3], r[4], r[5], r[6]] for r in SUB_RES]
sheet(ws5, ['申请编号', '店铺ID', '店铺名称', '店铺类型', '申请角色', '申请日期', '审批结论', '审批说明'],
      d5, [13, 10, 18, 10, 10, 12, 10, 56],
      f'棉朵母婴跨境平台BloomBaby · 子账号首批申请审批结果（OP-07，16条）',
      notes=['口径说明：按申请日期+编号顺序处理；批准占用上限名额；账号生效以店铺开业放行为准。'])

ws6 = wb.create_sheet('开业放行与标记')
d6 = []
for s in STORES:
    sid = s['id']
    d6.append([sid, s['name'], OPEN_RES[sid][0], OPEN_RES[sid][1],
               '权限管理员+风控专员双审',
               '商品改价需审批' if s['violate'] >= 10 else '—',
               f'双12冻结（{FREEZE}）：商品改价+新增营销投放冻结'])
sheet(ws6, ['店铺ID', '店铺名称', '开业判定', '待办事项', '敏感操作路由(结算绑定/变更)',
            '违规改价审批(OP-04)', '大促冻结标记(OP-09)'],
      d6, [10, 18, 11, 60, 22, 18, 44],
      f'棉朵母婴跨境平台BloomBaby · 开业放行判定与敏感操作/冻结标记（OP-09）',
      notes=['口径说明：①可开业=类目≥1+结算已绑定+物流≥1+发票≥1；②全部18家新店在双12冻结期（2025-12-10~12-15）商品改价与新增营销投放冻结，暂缓店开业落入窗口同样适用；③违规扣分≥10店铺叠加商品改价需审批。'])
wb.save(os.path.join(DEL, '新店开业权限配置核对表.xlsx'))

# ============ stats.json ============
stats = dict(
    config_date=CFG_DATE, freeze_window=FREEZE,
    stores=len(STORES),
    store_types=dict(官方旗舰=1, 品牌旗舰=2, 专营=9, 普通=6),
    entity_types=dict(企业=11, 个体工商户=5, 香港主体=1, _check='11+5+1=17→以实际计数为准'),
    categories=dict(
        applied=n_cat_req, opened=n_cat_ok, rejected=n_cat_rej, pending=n_cat_pend,
        rejected_items=[f'{sid}:{c}({w.split("，")[0]})'
                        for sid, res in CAT_RES.items() for c, v, w in res if v == '驳回'],
        pending_stores=[sid for sid, res in CAT_RES.items() if any(r[1] == '暂缓' for r in res)]),
    violate=dict(
        frozen=[sid for sid, v in VIO_RES.items() if v[0].startswith('营销推广冻结')],
        downgraded=[sid for sid, v in VIO_RES.items() if '降一级' in v[0]]),
    gold=[sid for sid, v in GOLD_RES.items() if v[0] == '预授'],
    gold_edge={'M-2006': '品牌旗舰但授权链待补→不预授'},
    settle={k: [sid for sid, v in SET_RES.items() if v[0] == k] for k in ('已绑定', '驳回', '待验证')},
    subs=dict(total=len(SUB_RES),
              approved=[r[0] for r in SUB_RES if r[5] == '批准'],
              rejected={r[0]: r[6].split('：')[0] for r in SUB_RES if r[5] == '驳回'}),
    logistics={k: [sid for sid, v in LOG_RES.items() if v[0] == k] for k in ('开通', '驳回', '暂缓')},
    invoice={k: [sid for sid, v in INV_RES.items() if v[0] == k] for k in ('开通', '驳回', '暂缓')},
    open_judge={k: [sid for sid, v in OPEN_RES.items() if v[0] == k] for k in ('可开业', '暂缓开业')},
    freeze_marked=len(STORES), sensitive_route='结算账户绑定/变更→权限管理员+风控专员双审（18家）',
)
del stats['entity_types']['_check']
stats['entity_types'] = {t: sum(1 for s in STORES if s['entity'] == t) for t in ('企业', '个体工商户', '香港主体')}
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
