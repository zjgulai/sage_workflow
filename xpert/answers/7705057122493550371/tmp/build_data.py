#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057122493550371 · 商业合同与争议工作流/核验合同主体权限
场景：棉朵BloomBaby 法务部对12份Q4待签合同做签署人权限核验——
签署人授权存在性/金额覆盖/业务范围/区域范围/授权时效/联合签署/代理签署/
币种折算口径（PA-01~PA-08）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave73_common as W73
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE = '/Users/pray/project/xpert/answers/7705057122493550371'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = '2025-11-01'
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')
FAIL_FILL = PatternFill('solid', fgColor='FCE4D6')
WARN_FILL = PatternFill('solid', fgColor='FFF2CC')
OK_FILL = PatternFill('solid', fgColor='E2EFDA')


def sheet(ws, title, notes, headers, rows, widths, flag_col=None, flag_map=None):
    ws.cell(1, 1, title).font = TITLE_FONT
    r = 2
    for n in notes:
        ws.cell(r, 1, n).font = NOTE_FONT
        r += 1
    r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) >= 1000:
                c.number_format = '#,##0'
        if flag_col and flag_map:
            f = flag_map.get(i)
            if f == '不通过':
                ws.cell(r, flag_col).fill = FAIL_FILL
            elif f == '须升级':
                ws.cell(r, flag_col).fill = WARN_FILL
            elif f == '通过':
                ws.cell(r, flag_col).fill = OK_FILL
        r += 1
    from openpyxl.utils import get_column_letter
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(5, 1)
    return r


# ============================================================
# 授权台账（附件03权威数据）
# biz_scope 用关键词集合判定；region 集合判定
# ============================================================
AUTH = [
    # 姓名, 授权编号, 授权职务, 金额上限USD, 业务范围关键词, 区域, 生效日, 到期日, 状态, 备注
    dict(name='周婷', az='AZ-2025-001', role='法务总监', cap=5000000,
         scope=['全部合同类型'], region=['全球'], eff='2025-01-01', exp='2026-12-31',
         status='有效', memo='公司最高签约权限人'),
    dict(name='陈默', az='AZ-2025-014', role='海外运营总监', cap=800000,
         scope=['渠道销售', '分销', '达人代言', '渠道营销服务'], region=['US', 'EU', 'MX', 'UK', 'CA'],
         eff='2025-03-01', exp='2026-02-28', status='有效', memo='海外渠道条线签约人'),
    dict(name='赵鹏', az='AZ-2024-007', role='供应链总监', cap=1200000,
         scope=['采购', 'OEM', '仓储', '物流'], region=['全球'],
         eff='2024-06-01', exp='2025-12-31', status='有效', memo='供应链条线签约人'),
    dict(name='吴桐', az='AZ-2025-003', role='商品总监', cap=300000,
         scope=['商品', 'IP授权', '联名'], region=['全球'],
         eff='2025-01-01', exp='2026-06-30', status='有效', memo='商品与知识产权条线'),
    dict(name='林悦', az='AZ-2025-009', role='品牌营销总监', cap=500000,
         scope=['营销', '达人', '联名', '广告代理'], region=['全球'],
         eff='2025-01-01', exp='2025-12-31', status='有效', memo='品牌营销条线签约人'),
    dict(name='李静', az='AZ-2025-020', role='合同专员', cap=50000,
         scope=['全部标准合同'], region=['CN'],
         eff='2025-01-01', exp='2025-12-31', status='有效', memo='法务部标准合同经办'),
    dict(name='王强', az='AZ-2025-022', role='采购经理', cap=150000,
         scope=['原材料', '包装', '辅料采购'], region=['CN', '海外'],
         eff='2025-02-01', exp='2026-01-31', status='有效', memo='采购执行岗'),
    dict(name='张伟', az='AZ-2025-031', role='北美区区域经理', cap=200000,
         scope=['渠道销售'], region=['US', 'CA'],
         eff='2025-04-01', exp='2026-03-31', status='有效', memo='北美区域执行岗'),
    dict(name='刘洋', az='AZ-2025-045', role='法务部副经理（代理周婷）', cap=1000000,
         scope=['法务总监权限内全部合同'], region=['全球'],
         eff='2025-06-01', exp='2025-12-31', status='有效', memo='代理人=周婷，须持有效委托书'),
    dict(name='孙丽', az='AZ-2024-019', role='前海外运营专员', cap=200000,
         scope=['渠道销售', '分销'], region=['US', 'EU'],
         eff='2024-04-01', exp='2025-12-31', status='已撤销',
         memo='2025-09-15岗位调整撤销授权，撤销前已签合同不受影响'),
    dict(name='钱进', az='AZ-2025-050', role='新任法务专员', cap=100000,
         scope=['法务支持合同'], region=['全球'],
         eff='2025-12-01', exp='2026-11-30', status='有效', memo='授权2025-12-01生效，生效前签署无效'),
    dict(name='郑华', az='AZ-2025-018', role='品牌营销专员', cap=80000,
         scope=['达人合作', '达人代言'], region=['全球'],
         eff='2025-05-01', exp='2025-11-30', status='有效', memo='达人合作经办，授权2025-11-30到期'),
]
AUTH_BY_NAME = {a['name']: a for a in AUTH}

# 签署人花名册（附件04）：含授权状态辅助字段
ROSTER = [
    ('周婷', '财务法务部', '总监', '在职', 'AZ-2025-001'),
    ('陈默', '海外运营中心', '总监', '在职', 'AZ-2025-014'),
    ('赵鹏', '供应链中心', '总监', '在职', 'AZ-2024-007'),
    ('吴桐', '商品中心', '总监', '在职', 'AZ-2025-003'),
    ('林悦', '品牌营销中心', '总监', '在职', 'AZ-2025-009'),
    ('李静', '财务法务部', '专员', '在职', 'AZ-2025-020'),
    ('王强', '供应链中心采购部', '经理', '在职', 'AZ-2025-022'),
    ('张伟', '海外运营中心', '经理', '在职', 'AZ-2025-031'),
    ('刘洋', '财务法务部', '副经理', '在职（代理周婷）', 'AZ-2025-045'),
    ('孙丽', '海外运营中心', '专员', '已调岗（2025-09）', 'AZ-2024-019（已撤销）'),
    ('钱进', '财务法务部', '专员', '在职（2025-10入职）', 'AZ-2025-050（2025-12-01生效）'),
    ('郑华', '品牌营销中心', '专员', '在职', 'AZ-2025-018（2025-11-30到期）'),
    ('方晴', '财务法务部', '专员', '在职', '无签约授权'),
]

# ============================================================
# 附件01 待签合同清单（12份）
# 字段：合同编号/合同名称/合同类型/关联业务/原币金额/币种/USD申报金额/
#       签署人/签署人职务/签署日期/合同区域/是否代理签署/会签升级审批记录/备注
# ============================================================
FX = W73.FX  # USD/CNY 7.10, EUR/CNY 7.80, MXN/CNY 0.41
EUR_USD = FX['EUR/CNY'] / FX['USD/CNY']          # 1.09859...
USD_MXN = FX['USD/CNY'] / FX['MXN/CNY']          # 17.317...


def cny_to_usd(x):
    return x / FX['USD/CNY']


def mxn_to_usd(x):
    return x / USD_MXN


def eur_to_usd(x):
    return x * EUR_USD


CONTRACTS = [
    # CT-01 PASS: 陈默 420k USD 渠道营销服务 EU
    dict(num='CT-01', name='Amazon EU广告投放服务协议', ctype='渠道营销服务', biz='海外渠道',
         amt_local=420000, ccy='USD', amt_usd=420000, signer='陈默', srole='海外运营总监',
         sdate='2025-11-08', region='EU', agent='否', approval='—',
         memo='Amazon EU站Q4广告代理年框，单笔结算'),
    # CT-02 PA-06 fail: 陈默 680k USD 独家区域代理 US（≥500k须双签，单签）
    dict(num='CT-02', name='北美独家区域代理协议', ctype='独家分销代理', biz='海外渠道',
         amt_local=680000, ccy='USD', amt_usd=680000, signer='陈默', srole='海外运营总监',
         sdate='2025-11-10', region='US', agent='否', approval='无',
         memo='覆盖美国+加拿大零售终端，首年最低采购承诺'),
    # CT-03 PA-02+PA-05 fail: 郑华 95k USD 达人代言，签署日2025-12-02超授权到期11-30，且95k>80k上限
    dict(num='CT-03', name='TikTok达人独家代言协议', ctype='达人代言', biz='品牌营销',
         amt_local=95000, ccy='USD', amt_usd=95000, signer='郑华', srole='品牌营销专员',
         sdate='2025-12-02', region='全球', agent='否', approval='—',
         memo='双11后达人排期合同，服务费$95k'),
    # CT-04 PASS: 陈默 8,300,000 MXN→~$479k 分销 MX
    dict(num='CT-04', name='Mercado Libre墨西哥分销协议', ctype='分销协议', biz='海外渠道',
         amt_local=8300000, ccy='MXN', amt_usd=round(mxn_to_usd(8300000), 0), signer='陈默', srole='海外运营总监',
         sdate='2025-11-12', region='MX', agent='否', approval='—',
         memo='拉美独家分销，金额MXN计价'),
    # CT-05 PA-06 fail: 赵鹏 1.1M USD OEM辅料采购 CN（≥500k须双签且>1M须总经理办公会，均无记录）
    dict(num='CT-05', name='OEM辅料年度采购框架', ctype='原材料采购', biz='供应链',
         amt_local=1100000, ccy='USD', amt_usd=1100000, signer='赵鹏', srole='供应链总监',
         sdate='2025-11-14', region='CN', agent='否', approval='无',
         memo='婴儿车辅料年度框架，超100万美元'),
    # CT-06 PA-02+PA-03 fail: 吴桐 CNY2.4M→$338k 门店租赁续约（金额>300k且门店租赁∉商品/IP授权/联名）
    dict(num='CT-06', name='上海门店租赁续约协议', ctype='门店租赁', biz='线下门店',
         amt_local=2400000, ccy='CNY', amt_usd=round(cny_to_usd(2400000), 0), signer='吴桐', srole='商品总监',
         sdate='2025-11-16', region='CN', agent='否', approval='—',
         memo='上海旗舰店租金续约，年租金240万元'),
    # CT-07 PASS: 林悦 260k USD 广告代理 全球
    dict(num='CT-07', name='品牌广告代理框架协议', ctype='广告代理', biz='品牌营销',
         amt_local=260000, ccy='USD', amt_usd=260000, signer='林悦', srole='品牌营销总监',
         sdate='2025-11-18', region='全球', agent='否', approval='—',
         memo='Q4-Q1全案广告代理，年度框架'),
    # CT-08 PA-03 fail: 王强 150k USD 仓储服务扩容（仓储服务∉原材料/包装/辅料采购；金额=150k上限边界通过）
    dict(num='CT-08', name='杭州仓储服务扩容协议', ctype='仓储服务', biz='供应链',
         amt_local=150000, ccy='USD', amt_usd=150000, signer='王强', srole='采购经理',
         sdate='2025-11-20', region='CN', agent='否', approval='—',
         memo='双11仓储面积扩容，恰为授权金额上限'),
    # CT-09 PASS: 吴桐 88k USD 联名IP授权 全球
    dict(num='CT-09', name='联名IP授权协议', ctype='IP授权', biz='商品',
         amt_local=88000, ccy='USD', amt_usd=88000, signer='吴桐', srole='商品总监',
         sdate='2025-11-22', region='全球', agent='否', approval='—',
         memo='辅食机联名形象授权，授权费+分成'),
    # CT-10 PA-02+PA-04 fail: 李静 €48,000→$52,733 EUR 税务代理 EU（折算后>50k上限且EU∉CN区域）
    dict(num='CT-10', name='欧洲VAT税务代理服务协议', ctype='税务代理服务', biz='财务法务',
         amt_local=48000, ccy='EUR', amt_usd=round(eur_to_usd(48000), 0), signer='李静', srole='合同专员',
         sdate='2025-11-24', region='EU', agent='否', approval='—',
         memo='Amazon EU站VAT合规代理，欧元计价'),
    # CT-11 PA-01 fail: 孙丽（授权已撤销）210k USD 物流快递服务 US
    dict(num='CT-11', name='北美尾程物流快递协议', ctype='物流快递服务', biz='海外渠道',
         amt_local=210000, ccy='USD', amt_usd=210000, signer='孙丽', srole='前海外运营专员',
         sdate='2025-11-26', region='US', agent='否', approval='—',
         memo='北美仓到门快递服务年框；签署人2025-09已调岗'),
    # CT-12 PASS: 刘洋代理周婷 480k USD 客服外包 全球（代理授权AZ-2025-045有效）
    dict(num='CT-12', name='Q4客服外包服务协议', ctype='客服外包', biz='海外运营',
         amt_local=480000, ccy='USD', amt_usd=480000, signer='刘洋', srole='法务部副经理（代理周婷）',
         sdate='2025-11-28', region='全球', agent='是', approval='—',
         memo='双11外包客服50人月框架；刘洋持周婷委托书AZ-2025-045'),
]

# ============================================================
# PA-01~PA-08 判定引擎
# ============================================================
def scope_hit(auth, ctype):
    """业务范围判定：授权scope关键词与合同类型/业务匹配。
    '全部合同类型'/'全部标准合同'/'法务总监权限内全部合同' 视为全覆盖。"""
    scope = auth['scope']
    if any('全部' in s for s in scope):
        return True
    # 合同类型与授权范围关键词匹配（取合同类型+biz字段做包含判断）
    text = ctype + c['biz']
    for kw in scope:
        if kw in text or any(kw in t for t in [ctype, c['biz']]):
            return True
    # 反向：合同类型关键词命中scope
    for kw in scope:
        for t in [ctype, c['biz']]:
            if kw in t or t in kw:
                return True
    return False


def region_hit(auth, region):
    if '全球' in auth['region']:
        return True
    return region in auth['region']


def eval_contract(c):
    """返回逐项判定结果 list[(rule, name, verdict, detail)]"""
    signer = c['signer']
    auth = AUTH_BY_NAME.get(signer)
    checks = []
    # PA-01 授权存在性
    if auth is None:
        checks.append(('PA-01', '授权记录存在且状态有效', '不通过', f'签署人{signer}无授权台账记录'))
        auth_eff = None
    else:
        ok = auth['status'] == '有效'
        checks.append(('PA-01', '授权记录存在且状态有效', '通过' if ok else '不通过',
                       f"授权{auth['az']}状态={auth['status']}" + ('' if ok else '（已撤销/失效）')))
        auth_eff = auth if ok else None
    # PA-05 授权时效（仅当PA-01通过时判定，否则不适用）
    if auth_eff is not None:
        ok = auth_eff['eff'] <= c['sdate'] <= auth_eff['exp']
        detail = f"签署日{c['sdate']} vs 授权期{auth_eff['eff']}~{auth_eff['exp']}"
        if c['sdate'] < auth_eff['eff']:
            detail += '（未生效）'
        elif c['sdate'] > auth_eff['exp']:
            detail += '（已过期）'
        checks.append(('PA-05', '签署日在授权有效期内', '通过' if ok else '不通过', detail))
    else:
        checks.append(('PA-05', '签署日在授权有效期内', '不适用', '无有效授权记录，由PA-01判定'))
    # PA-02/03/04 仅当有有效授权时判定
    if auth_eff is not None:
        ok = c['amt_usd'] <= auth_eff['cap']
        checks.append(('PA-02', '授权金额上限覆盖合同金额(USD)', '通过' if ok else '不通过',
                       f"合同${c['amt_usd']:,.0f} vs 上限${auth_eff['cap']:,}" + ('' if ok else '（超授权金额）')))
        ok = scope_hit(auth_eff, c['ctype'])
        checks.append(('PA-03', '合同类型在授权业务范围', '通过' if ok else '不通过',
                       f"授权范围={auth_eff['scope']}，合同类型={c['ctype']}/{c['biz']}" + ('' if ok else '（超范围）')))
        ok = region_hit(auth_eff, c['region'])
        checks.append(('PA-04', '合同区域在授权区域', '通过' if ok else '不通过',
                       f"授权区域={auth_eff['region']}，合同区域={c['region']}" + ('' if ok else '（超区域）')))
    else:
        for rid, rn in [('PA-02', '授权金额上限覆盖合同金额(USD)'),
                        ('PA-03', '合同类型在授权业务范围'),
                        ('PA-04', '合同区域在授权区域')]:
            checks.append((rid, rn, '不适用', '无有效授权记录，由PA-01判定'))
    # PA-06 联合签署/升级审批
    need_dual = c['amt_usd'] >= 500000
    need_gm = c['amt_usd'] > 1000000
    if need_dual or need_gm:
        appr = c['approval']
        ok = (need_dual and '双签' in appr) or (need_dual and appr == '通过')
        gm_ok = (not need_gm) or '总经理办公会' in appr
        verdict = '通过' if (ok and gm_ok) else '不通过'
        detail = f"金额${c['amt_usd']:,.0f}：≥$500k须双签" + ('；>$1M须总经理办公会批准' if need_gm else '') + f"；审批记录={appr}"
        checks.append(('PA-06', '大额合同联合签署与升级审批', verdict, detail))
    else:
        checks.append(('PA-06', '大额合同联合签署与升级审批', '不适用', f"金额${c['amt_usd']:,.0f}<$500k，单签即可"))
    # PA-07 币种折算口径（口径规则：始终适用，说明折算结果）
    rate_txt = {'USD': '1:1', 'CNY': 'USD/CNY=7.10', 'EUR': 'EUR/USD=1.0986', 'MXN': 'USD/MXN=17.317'}[c['ccy']]
    checks.append(('PA-07', '币种折算口径', '口径', f"{c['ccy']} {c['amt_local']:,} → USD ${c['amt_usd']:,.0f}（{rate_txt}）"))
    # PA-08 代理签署
    if c['agent'] == '是':
        if auth is not None and auth['status'] == '有效' and '代理' in auth['role']:
            # 校验代理授权范围覆盖（金额/区域/时效已在PA-02/04/05判定；此处确认委托关系有效）
            checks.append(('PA-08', '代理签署委托有效性', '通过',
                           f"{signer}持代理授权{auth['az']}（委托人周婷），时效与范围有效"))
        else:
            checks.append(('PA-08', '代理签署委托有效性', '不通过',
                           f'{signer}标记代理签署但无有效代理授权记录'))
    else:
        checks.append(('PA-08', '代理签署委托有效性', '不适用', '非代理签署'))
    return checks


def verdict_of(checks):
    fails = [r for r, _, v, _ in checks if v == '不通过']
    if not fails:
        return '权限内签署', fails
    hard = {'PA-02', 'PA-03', 'PA-04', 'PA-08'}
    if any(f in hard for f in fails):
        return '越权不得签署', fails
    if fails == ['PA-06'] or set(fails) == {'PA-06'}:
        return '须升级签批', fails
    return '授权失效须追认或重新授权', fails


# ============================================================
# 执行判定
# ============================================================
results = []
for c in CONTRACTS:
    checks = eval_contract(c)
    verdict, fails = verdict_of(checks)
    results.append(dict(c, checks=checks, verdict=verdict, fails=fails))

derived = {
    'base': ASOF,
    'contracts': [
        dict(num=r['num'], name=r['name'], ctype=r['ctype'], biz=r['biz'],
             amt_local=r['amt_local'], ccy=r['ccy'], amt_usd=r['amt_usd'],
             signer=r['signer'], srole=r['srole'], sdate=r['sdate'], region=r['region'],
             agent=r['agent'], approval=r['approval'],
             verdict=r['verdict'], fails=r['fails'],
             checks=[dict(rule=ch[0], name=ch[1], verdict=ch[2], detail=ch[3]) for ch in r['checks']])
        for r in results
    ],
}
tot_usd = sum(r['amt_usd'] for r in results)
n_pass = sum(1 for r in results if r['verdict'] == '权限内签署')
n_up = sum(1 for r in results if r['verdict'] == '须升级签批')
n_over = sum(1 for r in results if r['verdict'] == '越权不得签署')
n_rev = sum(1 for r in results if r['verdict'] == '授权失效须追认或重新授权')
n_fail_items = sum(len(r['fails']) for r in results)
rule_fail_cnt = {}
for r in results:
    for f in r['fails']:
        rule_fail_cnt[f] = rule_fail_cnt.get(f, 0) + 1
derived['summary'] = dict(
    n_contracts=len(results), total_usd=round(tot_usd),
    n_pass=n_pass, n_up=n_up, n_over=n_over, n_rev=n_rev,
    n_fail_items=n_fail_items, rule_fail_cnt=rule_fail_cnt)

# ============================================================
# 附件01 待签合同清单
# ============================================================
h1 = ['合同编号', '合同名称', '合同类型', '关联业务', '原币金额', '币种', 'USD申报金额', '签署人', '签署人职务',
      '签署日期', '合同区域', '是否代理签署', '会签/升级审批记录', '备注']
rows1 = [[c['num'], c['name'], c['ctype'], c['biz'], c['amt_local'], c['ccy'], c['amt_usd'],
          c['signer'], c['srole'], c['sdate'], c['region'], c['agent'], c['approval'], c['memo']]
         for c in CONTRACTS]
wb = Workbook(); ws = wb.active; ws.title = '待签合同清单'
sheet(ws, '棉朵BloomBaby · 附件01 待签合同清单（12份，CT-01~CT-12，基准日2025-11-01）',
      ['口径说明：①"USD申报金额"为统一比对口径：非USD合同按2025-10均值汇率折算（USD/CNY=7.10、EUR/USD=1.0986、USD/MXN=17.317）；②"会签/升级审批记录"列仅对≥$500k合同有意义，"无"表示未见双签或总经理办公会批准记录；③"是否代理签署"=是表示该合同由他人授权代理人签署。'],
      h1, rows1, [9, 30, 16, 12, 12, 7, 13, 10, 20, 12, 9, 12, 20, 44])
wb.save(os.path.join(ATT, '附件01_待签合同清单.xlsx'))

# ============================================================
# 附件02 授权管理办法与权限矩阵
# ============================================================
wb = Workbook()
ws = wb.active; ws.title = '权限矩阵'
h2a = ['签约权限层级', '适用人群', '单笔金额上限(USD)', '联合签署/升级审批要求', '业务范围', '区域范围']
rows2a = [
    ['L1 执行岗', '专员/经理（采购经理、区域经理、合同专员、营销专员等）', '以个人授权委托书为准（通常≤$200k）', '≥$500k须总经理+法务总监双签', '以授权委托书载明范围为准', '以授权委托书载明区域为准'],
    ['L2 条线负责人', '各中心总监（供应链/海外运营/商品/品牌营销）', '以个人授权委托书为准（$300k~$1.2M不等）', '≥$500k须总经理+法务总监双签；>$1M另须总经理办公会书面批准', '以授权委托书载明范围为准', '以授权委托书载明区域为准'],
    ['L3 公司级', '法务总监周婷', '$5,000,000', '≥$500k仍须总经理会签；>$1M须总经理办公会批准', '全部合同类型', '全球'],
    ['代理签署', '持有效授权委托书的代理人（如刘洋代理周婷）', '以委托书载明上限为准（≤委托人权限）', '代理权限不得超过委托人本人权限', '委托书载明范围', '委托书载明区域'],
]
sheet(ws, '棉朵BloomBaby · 附件02 对外签约授权管理办法（2025-11-01版）· 权限矩阵',
      ['口径说明：①公司对外签约实行"职务+授权委托书"双重管理：职务决定可签合同类型，授权委托书（附件03台账）决定金额上限、业务范围、区域与有效期；②单笔合同金额≥USD 500,000须总经理与法务总监双签；单笔>USD 1,000,000另须总经理办公会书面批准（纪要/邮件存档）；③代理签署仅在持有效授权委托书时有效，代理权限不得超过委托人权限。'],
      h2a, rows2a, [16, 40, 30, 44, 30, 26])
ws2 = wb.create_sheet('核验规则')
h2b = ['规则编号', '核验项', '判定条件', '不通过处置']
rows2b = [
    ['PA-01', '授权记录存在且状态有效', '签署人须在授权台账（附件03）有授权记录且状态=有效；无记录或状态=已撤销/待生效→不通过', '授权失效须追认：补办授权或更换有权签署人'],
    ['PA-02', '授权金额上限覆盖', '合同USD申报金额≤签署人授权金额上限；超出→不通过', '越权不得签署：退回重新授权或升级签批'],
    ['PA-03', '业务范围匹配', '合同类型/关联业务须在授权业务范围关键词内；超范围→不通过', '越权不得签署：移交有权条线签署'],
    ['PA-04', '区域范围匹配', '合同区域须在授权区域内（全球授权全覆盖）；超区域→不通过', '越权不得签署：移交区域授权人或升级审批'],
    ['PA-05', '授权时效有效', '签署日须在授权生效日~到期日区间内；未生效或已过期→不通过', '授权失效须追认：补办授权后补签或追认'],
    ['PA-06', '联合签署与升级审批', '金额≥$500k须双签记录（总经理+法务总监/有效代理）；>$1M另须总经理办公会批准记录；缺记录→不通过', '须升级签批：补双签/总经理办公会批准后方可生效'],
    ['PA-07', '币种折算口径（计算规则）', '非USD合同金额按2025-10均值汇率折算USD申报口径后与授权上限比对：USD/CNY=7.10、EUR/USD=1.0986、USD/MXN=17.317', '口径适用说明：PA-02金额比对以折算后USD金额为准'],
    ['PA-08', '代理签署委托有效性', '标记代理签署的合同，签署人须持有效代理授权（委托人明确+范围/时效覆盖）；无有效委托→不通过', '代理签署无效：须委托人本人签署或补办委托书'],
]
sheet(ws2, '棉朵BloomBaby · 附件02 核验规则PA-01~PA-08（2025-11-01版）',
      ['口径说明：①PA-01~PA-06、PA-08为判定规则；PA-07为金额折算口径说明，适用于PA-02比对；②一份合同可命中多条规则；③"不适用"表示该规则对该合同不触发（如<500k不适用PA-06、非代理不适用PA-08、无有效授权时PA-02~04不重复判定）。'],
      h2b, rows2b, [9, 22, 66, 36])
wb.save(os.path.join(ATT, '附件02_对外签约授权管理办法与权限矩阵.xlsx'))

# ============================================================
# 附件03 授权委托书台账
# ============================================================
h3 = ['授权编号', '姓名', '授权职务', '授权金额上限(USD)', '授权业务范围', '授权区域', '生效日', '到期日', '状态', '备注']
rows3 = []
for a in AUTH:
    rows3.append([a['az'], a['name'], a['role'], a['cap'], '、'.join(a['scope']), '、'.join(a['region']),
                  a['eff'], a['exp'], a['status'], a['memo']])
wb = Workbook(); ws = wb.active; ws.title = '授权委托书台账'
sheet(ws, '棉朵BloomBaby · 附件03 授权委托书台账（基准日2025-11-01）',
      ['口径说明：①本台账为签约授权唯一权威来源，权限核验以本表为准；②授权金额上限为USD口径；③状态=有效表示授权当前可用，已撤销表示授权已失效（撤销前签署的合同不受影响）；④代理授权（刘洋AZ-2025-045）委托人为周婷，权限不得超过委托人。'],
      h3, rows3, [13, 10, 26, 16, 30, 14, 12, 12, 10, 40])
wb.save(os.path.join(ATT, '附件03_授权委托书台账.xlsx'))

# ============================================================
# 附件04 签署人名册与组织关系
# ============================================================
h4 = ['姓名', '所属部门', '职级', '在职状态', '关联授权编号', '备注']
rows4 = [[n, d, lv, st, az, ''] for n, d, lv, st, az in ROSTER]
# 补充备注
extra = {'孙丽': '2025-09岗位调整至国内电商部，签约授权同步撤销',
         '钱进': '2025-10入职，授权2025-12-01生效',
         '郑华': '授权2025-11-30到期，续期审批中',
         '方晴': '法务部专员，无签约授权，仅合同文本经办',
         '刘洋': '持周婷书面授权委托书，可代理签署其权限内合同'}
for row in rows4:
    if row[0] in extra:
        row[5] = extra[row[0]]
wb = Workbook(); ws = wb.active; ws.title = '签署人名册'
sheet(ws, '棉朵BloomBaby · 附件04 签署人名册与组织关系（基准日2025-11-01）',
      ['口径说明：①本表为签署人组织背景佐证，与附件03授权台账交叉核对；②"关联授权编号"括号内为授权状态说明；③无签约授权人员不得作为合同签署人。'],
      h4, rows4, [10, 22, 12, 22, 26, 46])
wb.save(os.path.join(ATT, '附件04_签署人名册与组织关系.xlsx'))

# ============================================================
# 附件05 历史越权签署事件
# ============================================================
h5 = ['事件编号', '发生日期', '事件类型', '描述', '处理结果', '对应规则']
rows5 = [
    ['OV-2024-01', '2024-03-15', '金额越权', '采购专员未经授权签署8万元辅料采购合同，超个人授权上限3万元', '合同追认，责任人通报', 'PA-02'],
    ['OV-2024-02', '2024-08-20', '区域越权', '北美区经理签署德国站分销意向书，授权区域仅限US/CA', '意向书作废，移交陈默重签', 'PA-04'],
    ['OV-2025-01', '2025-02-10', '授权过期', '品牌专员授权到期次日仍签署达人合作合同，授权已于前日到期', '合同补签授权后生效', 'PA-05'],
    ['OV-2025-02', '2025-06-30', '代理签署无效', '行政助理代经理签署合同但无书面委托书，签署效力存疑', '补办委托书并由本人补签', 'PA-08'],
    ['OV-2025-03', '2025-09-15', '授权撤销后签署', '海外运营专员岗位调整授权撤销后仍被列为签署人，合同未签发', '流程拦截，未造成损失', 'PA-01'],
    ['OV-2025-04', '2025-10-20', '大额未双签', '供应链合同68万美元由总监单独签署，未走总经理双签程序', '补双签后归档', 'PA-06'],
]
wb = Workbook(); ws = wb.active; ws.title = '历史越权事件'
sheet(ws, '棉朵BloomBaby · 附件05 历史越权签署事件（2024-2025）',
      ['口径说明：①本表为公司历史签约权限违规事件台账，用于佐证权限核验规则的现实依据；②"对应规则"列标注与PA规则的关联，不直接构成判定依据。'],
      h5, rows5, [13, 12, 14, 56, 30, 10])
wb.save(os.path.join(ATT, '附件05_历史越权签署事件.xlsx'))

# ============================================================
# deliverable：合同主体权限核验报告.xlsx（4表）
# ============================================================
ADV = {'权限内签署': '可进入签署流程', '须升级签批': '补双签/总经理办公会批准后生效',
       '越权不得签署': '退回重新授权或移交有权签署人', '授权失效须追认或重新授权': '补办授权或更换签署人后补签/追认'}
VERDICT_FILL = {'权限内签署': OK_FILL, '须升级签批': WARN_FILL, '越权不得签署': FAIL_FILL,
                '授权失效须追认或重新授权': FAIL_FILL}
wb = Workbook()
# 表1 权限核验总表
ws = wb.active; ws.title = '权限核验总表'
rows_d1 = []
for r in results:
    fails_txt = '、'.join(r['fails']) if r['fails'] else '—'
    rows_d1.append([r['num'], r['name'], r['ctype'], r['amt_usd'], r['ccy'], r['amt_local'],
                    r['signer'], r['srole'], r['sdate'], len(r['fails']), fails_txt,
                    r['verdict'], ADV[r['verdict']]])
sheet(ws, '棉朵BloomBaby · 合同主体权限核验报告（基准日2025-11-01）· 权限核验总表',
      [f"口径说明：①核验结论四档：权限内签署/须升级签批/越权不得签署/授权失效须追认或重新授权；②不通过规则数=该合同命中PA规则失败条数；③金额为USD申报口径（非USD已折算）；④本批12份合同金额合计${tot_usd:,}，核验通过（权限内）{n_pass}份、须升级签批{n_up}份、越权不得签署{n_over}份、授权失效{n_rev}份。"],
      ['合同编号', '合同名称', '合同类型', 'USD申报金额', '币种', '原币金额', '签署人', '签署人职务', '签署日期', '不通过规则数', '不通过规则', '核验结论', '处理建议'],
      rows_d1, [9, 28, 16, 13, 7, 12, 10, 20, 12, 11, 18, 24, 34],
      flag_col=12, flag_map={i + 1: r['verdict'] for i, r in enumerate(results)})
for i, r in enumerate(results, 1):
    ws.cell(5 + i - 1, 12).fill = VERDICT_FILL[r['verdict']]
# 表2 逐项核验明细
ws2 = wb.create_sheet('逐项核验明细')
det = []
for r in results:
    for rid, rname, rv, rdetail in r['checks']:
        det.append([r['num'], r['name'], r['signer'], rid, rname, rv, rdetail])
sheet(ws2, '棉朵BloomBaby · 合同主体权限核验报告 · 逐项核验明细（12份×8规则）',
      ['口径说明：①每份合同对PA-01~PA-08逐项判定，结果为通过/不通过/不适用/口径；②"不适用"表示该规则对该合同不触发；③判定明细列为复核依据。'],
      ['合同编号', '合同名称', '签署人', '规则编号', '核验项', '判定', '判定明细'],
      det, [9, 28, 10, 9, 26, 9, 80],
      flag_col=6, flag_map={i + 1: ('不通过' if d[5] == '不通过' else '通过' if d[5] == '通过' else '口径') for i, d in enumerate(det)})
# 表3 异常清单
ws3 = wb.create_sheet('异常清单')
exc = []
for r in results:
    for f in r['fails']:
        chk = next(ch for ch in r['checks'] if ch[0] == f)
        exc.append([r['num'], r['name'], r['signer'], f, chk[1], chk[3], r['amt_usd'], r['verdict'], ADV[r['verdict']]])
sheet(ws3, f'棉朵BloomBaby · 合同主体权限核验报告 · 异常清单（{len(exc)}项）',
      ['口径说明：①一行=一条规则不通过；②"判定明细"列为PA规则判定依据原文；③处理建议按核验结论四档给出。'],
      ['合同编号', '合同名称', '签署人', '规则编号', '核验项', '判定明细', 'USD申报金额', '合同核验结论', '处理建议'],
      exc, [9, 28, 10, 9, 24, 70, 13, 24, 36],
      flag_col=8, flag_map={i + 1: e[7] for i, e in enumerate(exc)})
# 表4 汇总统计
ws4 = wb.create_sheet('汇总统计')
rows_s = [
    ['待签合同总数', len(results), '份', '—'],
    ['权限内签署', n_pass, '份', f'{n_pass}/{len(results)}={n_pass/len(results)*100:.1f}%'],
    ['须升级签批', n_up, '份', f'{n_up}/{len(results)}={n_up/len(results)*100:.1f}%'],
    ['越权不得签署', n_over, '份', f'{n_over}/{len(results)}={n_over/len(results)*100:.1f}%'],
    ['授权失效须追认或重新授权', n_rev, '份', f'{n_rev}/{len(results)}={n_rev/len(results)*100:.1f}%'],
    ['规则不通过总项数', n_fail_items, '项', '—'],
    ['合同金额合计(USD)', round(tot_usd), '美元', '—'],
    ['越权不得签署合同金额(USD)', sum(r['amt_usd'] for r in results if r['verdict'] == '越权不得签署'), '美元', '—'],
    ['须升级签批合同金额(USD)', sum(r['amt_usd'] for r in results if r['verdict'] == '须升级签批'), '美元', '—'],
]
for rid in ['PA-01', 'PA-02', 'PA-03', 'PA-04', 'PA-05', 'PA-06', 'PA-08']:
    rows_s.append([f'规则命中-{rid}', rule_fail_cnt.get(rid, 0), '项', '—'])
sheet(ws4, '棉朵BloomBaby · 合同主体权限核验报告 · 汇总统计',
      [f'口径说明：①合同数分母=本批12份待签合同；②规则命中项数分母={n_fail_items}项不通过；③金额均为USD申报口径。'],
      ['指标', '数值', '单位', '占比/说明'], rows_s, [34, 14, 8, 30])
wb.save(os.path.join(DEL, '合同主体权限核验报告.xlsx'))

# derived.json 补充 summary 已在内
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

print('contracts:', len(results))
for r in results:
    print(r['num'], r['verdict'], 'fails=', r['fails'], f"${r['amt_usd']:,.0f}")
print('summary:', json.dumps(derived['summary'], ensure_ascii=False))
