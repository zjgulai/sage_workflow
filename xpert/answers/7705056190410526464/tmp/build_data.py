#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056190410526464 · 商业合同与争议工作流/识别商业合同风险
场景：棉朵BloomBaby 法务部双11前对8份待签渠道/商务合作合同做签署前风险识别
（Amazon VC续约、独立站独家代理、TikTok达人代言、ML墨西哥分销、北美连锁经销、
天猫国际入仓服务、OEM代工、KOL联名授权），按RT-01~RT-10规则逐条判定。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
from xlsx_common import style_header, autowidth, write_title, wrap_all
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE = '/Users/pray/project/xpert/answers/7705056190410526464'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = '2025-11-01'
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')
WARN_FILL = PatternFill('solid', fgColor='FCE4D6')
MID_FILL = PatternFill('solid', fgColor='FFF2CC')
LOW_FILL = PatternFill('solid', fgColor='E2EFDA')


def sheet(ws, title, notes, headers, rows, widths, sev_col=None, sev_map=None):
    """通用表：第1行标题、第2行起口径说明、第4行表头、数据自第5行。"""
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
        if sev_col and sev_map:
            sev = sev_map.get(i)
            if sev == '高':
                ws.cell(r, sev_col).fill = WARN_FILL
            elif sev == '中':
                ws.cell(r, sev_col).fill = MID_FILL
            elif sev == '低':
                ws.cell(r, sev_col).fill = LOW_FILL
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[chr(64 + j) if j <= 26 else 'A' + chr(64 + j - 26)].width = w
    ws.freeze_panes = ws.cell(5, 1)
    return r


# ============================================================
# 附件01 待审合同条款清单（8份合同 × 26字段）
# 金额列=USD申报口径；账期天数字段=尾款账期天数（纯预付合同填0并在付款条款列注明）
# ============================================================
# 字段顺序：
# 合同编号/合作方/合同类型/市场区域/关联品类/合同金额(USD)/币种/签署日/合同期限(月)/
# 独家条款/排他期(月)/排他对价/价格约束条款/违约金-我方(%)/违约金-对方(%)/赔偿上限/
# IP相关性/IP归属/品牌授权范围/数据合规条款/自动续约/续约通知期(天)/
# 管辖地/争议解决方式/单方终止权/终止赔偿/账期(天)/汇率条款/备注
CONTRACTS = [
    # CT-S01 Amazon US VC 年度供货框架续约 —— 设计命中：RT-07低(有/60d)、RT-08中(对方所在地法院)
    dict(num='CT-S01', partner='Amazon Services International, LLC', ctype='渠道供货协议(Vendor Central)',
         market='US', category='全品类', amount=2400000, ccy='USD', sdate='2025-11-10', term=12,
         excl='否', excl_m=0, excl_pay='—', price_ctl='无', pen_us=1.0, pen_them=1.0,
         cap='1倍合同金额', ip_rel='涉及', ip='我方所有', brand_scope='限本合同商品',
         data='CCPA+州法完整', auto_renew='有', notice_d=60,
         venue='美国特拉华州法院', disp='诉讼', term_right='双方对等', term_pen='按实际履约比例',
         oa=60, fx='—', memo='双11后年度供货框架续约，年采购上限，平台结算无履约保函'),
    # CT-S02 独家区域代理 —— 设计命中：RT-01高(24月无对价…实为有对价? 定: 排他期24月>12→高)/RT-02高/RT-03高(3.0vs0.5)/RT-04高(3倍)/RT-05高(IP未约定+授权含对方自有品牌)/RT-07中(15d)/RT-08中/RT-09高(仅对方)/RT-10中(OA90)
    dict(num='CT-S02', partner='NorthStar Retail Group LLC（北美独家分销伙伴）', ctype='独家区域代理协议',
         market='US', category='全品类', amount=850000, ccy='USD', sdate='2025-11-12', term=24,
         excl='是', excl_m=24, excl_pay='无', price_ctl='最低售价约束', pen_us=3.0, pen_them=0.5,
         cap='3倍合同金额', ip_rel='涉及', ip='未约定', brand_scope='含对方自有品牌商品',
         data='CCPA+州法完整', auto_renew='有', notice_d=15,
         venue='美国特拉华州法院', disp='诉讼', term_right='仅对方', term_pen='剩余合同款项全额',
         oa=90, fx='—', memo='覆盖美国本土+加拿大零售终端，首年最低采购承诺80万美元'),
    # CT-S03 TikTok达人独家代言 —— 设计命中：RT-01低(12月有对价)/RT-04中(未约定)/RT-05中(共有)
    dict(num='CT-S03', partner='达人@JessicaMomLife（MCN机构ViralNest签约）', ctype='达人独家代言协议',
         market='US', category='纸尿裤/喂养/洗护', amount=120000, ccy='USD', sdate='2025-11-15', term=6,
         excl='是', excl_m=12, excl_pay='有（最低GMV保证$180k）', price_ctl='无', pen_us=0.0, pen_them=5.0,
         cap='未约定', ip_rel='涉及', ip='共有', brand_scope='限本合同商品',
         data='CCPA+州法完整', auto_renew='无', notice_d=0,
         venue='上海仲裁委员会仲裁', disp='仲裁', term_right='双方对等', term_pen='按实际履约比例',
         oa=30, fx='—', memo='双11前签约，服务费$120k=预付50%+验收后OA30天尾款'),
    # CT-S04 Mercado Libre 墨西哥分销 —— 设计命中：RT-01高(18月)/RT-04中(2倍)/RT-07低(90d)/RT-08中(墨西哥法院)/RT-10中(OA75+MXN我方承担)
    dict(num='CT-S04', partner='Mimpieso 婴童用品墨西哥独家分销', ctype='独家分销协议',
         market='MX', category='消耗品/家居', amount=480000, ccy='MXN', sdate='2025-11-18', term=18,
         excl='是', excl_m=18, excl_pay='有（年度最低采购$300k）', price_ctl='无', pen_us=2.0, pen_them=2.0,
         cap='2倍合同金额', ip_rel='涉及', ip='我方所有', brand_scope='限本合同商品',
         data='不适用（无个人数据处理）', auto_renew='有', notice_d=90,
         venue='墨西哥城当地法院', disp='诉讼', term_right='双方对等', term_pen='按实际履约比例',
         oa=75, fx='我方承担', memo='金额为USD申报口径（原币MXN 8,304,000），汇率波动超±5%按季重议'),
    # CT-S05 北美连锁经销 —— 设计命中：RT-02高(价格保护)/RT-03中(双方均无)/RT-04中(未约定)/RT-05中(共有+对方自有品牌)/RT-08中(亚利桑那法院)/RT-09中(未约定)
    dict(num='CT-S05', partner='Kids\' Corner 母婴连锁（美国西南区3店）', ctype='区域经销协议',
         market='US', category='全品类', amount=650000, ccy='USD', sdate='2025-11-20', term=24,
         excl='否', excl_m=0, excl_pay='—', price_ctl='价格保护条款（对手盘最低售价）', pen_us=0.0, pen_them=0.0,
         cap='未约定', ip_rel='涉及', ip='共有', brand_scope='含对方自有品牌商品',
         data='CCPA+州法完整', auto_renew='无', notice_d=0,
         venue='美国亚利桑那州法院', disp='诉讼', term_right='未约定', term_pen='—',
         oa=60, fx='—', memo='首批铺货3店、计划扩至8店，经销商要求MAP价格保护'),
    # CT-S06 天猫国际入仓服务 —— 设计命中：仅RT-07低(有/30d)
    dict(num='CT-S06', partner='GlowFulfillment 跨境保税仓', ctype='仓储物流服务协议',
         market='CN', category='仓储履约服务', amount=52000, ccy='CNY', sdate='2025-11-22', term=12,
         excl='否', excl_m=0, excl_pay='—', price_ctl='无', pen_us=1.0, pen_them=1.0,
         cap='1倍合同金额', ip_rel='不涉及', ip='未约定', brand_scope='—',
         data='不适用（境内仓服务）', auto_renew='有', notice_d=30,
         venue='杭州市仲裁委员会仲裁', disp='仲裁', term_right='双方对等', term_pen='按实际履约比例',
         oa=30, fx='—', memo='金额为USD申报口径（原币CNY 369,200），宁波保税仓双11仓储扩容'),
    # CT-S07 OEM代工 —— 设计命中：RT-02中(原材料联动调价)/RT-03高(2.0vs0.5)/RT-04中(2倍)/RT-08中(佛山仲裁)
    dict(num='CT-S07', partner='佛山恒瑞婴童制品（OEM）', ctype='OEM代工协议',
         market='全球', category='BB-1000婴儿车/BB-1100', amount=1150000, ccy='USD', sdate='2025-11-24', term=24,
         excl='否', excl_m=0, excl_pay='—', price_ctl='原材料联动调价（±8%触发）', pen_us=2.0, pen_them=0.5,
         cap='2倍合同金额', ip_rel='涉及', ip='我方所有', brand_scope='限本合同商品',
         data='不适用（无个人数据处理）', auto_renew='无', notice_d=0,
         venue='佛山市仲裁委员会仲裁', disp='仲裁', term_right='双方对等', term_pen='按实际履约比例',
         oa=60, fx='—', memo='年采购上限115万，2026Q1首批8,000台，品质协议另附'),
    # CT-S08 KOL联名授权 —— 设计命中：RT-01低(6月有对价)/RT-03中(双方均无)/RT-04中(未约定)/RT-05高(IP未约定+不限制用途)/RT-07低(45d)/RT-09高(仅对方)
    dict(num='CT-S08', partner='LittleBites Kitchen 联名（辅食内容创作者）', ctype='知识产权/联名授权协议',
         market='US+EU', category='联名辅食产品', amount=90000, ccy='USD', sdate='2025-11-26', term=12,
         excl='是', excl_m=6, excl_pay='有（授权费$90k即对价）', price_ctl='无', pen_us=0.0, pen_them=0.0,
         cap='未约定', ip_rel='涉及', ip='未约定', brand_scope='不限制用途',
         data='GDPR完整', auto_renew='有', notice_d=45,
         venue='杭州市西湖区人民法院', disp='诉讼', term_right='仅对方', term_pen='—',
         oa=30, fx='—', memo='联名辅食机FM-02衍生SKU，授权费+净销售额3%分成'),
]

# ============================================================
# RT-01~RT-10 风险识别规则引擎
# ============================================================
def rule_rt01(c):
    """独家排他条款：排他期>12月→高；≤12月且无对价→中；≤12月有对价→低；非独家→通过"""
    if c['excl'] != '是':
        return None
    if c['excl_m'] > 12:
        return ('高', f"独家排他期{c['excl_m']}个月超过12个月上限")
    if c['excl_pay'] == '无':
        return ('中', f"独家排他期{c['excl_m']}个月且无排他对价")
    return ('低', f"独家排他期{c['excl_m']}个月（≤12月）且有对价，仍需关注排他范围")


def rule_rt02(c):
    """价格约束条款：最低售价/价格保护→高；涨价须对方同意/原材料联动→中；无→通过"""
    v = c['price_ctl']
    if v == '无':
        return None
    if v in ('最低售价约束', '价格保护条款（对手盘最低售价）'):
        return ('高', f"价格约束条款={v}，限制我方自主定价")
    return ('中', f"价格约束条款={v}，存在调价受限风险")


def rule_rt03(c):
    """违约责任对等：仅我方有责或我方>2倍对方→高；1.2~2倍或双方均无→中；对等或仅对方有责→通过"""
    a, b = c['pen_us'], c['pen_them']
    if a == 0.0 and b == 0.0:
        return ('中', '双方均未约定违约金，缺乏履约约束')
    if a > 0 and b == 0.0:
        return ('高', f"仅约定我方违约金{a}%，对方无违约责任")
    if a == 0.0 and b > 0:
        return None
    r = a / b
    if r >= 2:
        return ('高', f"我方违约金{a}%为对方{b}%的{r:.1f}倍，不对等")
    if r > 1.2:
        return ('中', f"我方违约金{a}%高于对方{b}%（{r:.1f}倍），对等性不足")
    return None


def rule_rt04(c):
    """赔偿上限：无限/≥3倍→高；=2倍/未约定→中；≤1倍→通过"""
    v = c['cap']
    if v in ('无限连带责任', '未约定'):
        sev = '高' if v == '无限连带责任' else '中'
        return (sev, f"赔偿上限={v}{'，或有负债敞口无边界' if v=='无限连带责任' else '，未明确赔偿上限'}")
    mult = float(v.replace('倍合同金额', ''))
    if mult >= 3:
        return ('高', f"赔偿上限{v}，敞口过大")
    if mult >= 2:
        return ('中', f"赔偿上限{v}，高于公司标准1倍")
    return None


def rule_rt05(c):
    """IP与品牌授权（IP相关性=不涉及时免检）：IP未约定/对方所有→高，共有→中；授权不限制→高，含对方自有品牌→中；取较高"""
    if c['ip_rel'] == '不涉及':
        return None
    sev, reasons = None, []
    rank = {'高': 3, '中': 2, '低': 1}
    cur = 0
    if c['ip'] in ('未约定', '对方所有'):
        cur = max(cur, 3); reasons.append(f"IP归属={c['ip']}")
    elif c['ip'] == '共有':
        cur = max(cur, 2); reasons.append(f"IP归属={c['ip']}")
    if c['brand_scope'] == '不限制用途':
        cur = max(cur, 3); reasons.append('品牌授权范围不限制用途')
    elif c['brand_scope'] == '含对方自有品牌商品':
        cur = max(cur, 2); reasons.append('品牌授权范围含对方自有品牌商品')
    if cur == 0:
        return None
    return ({3: '高', 2: '中'}[cur], '；'.join(reasons))


def rule_rt06(c):
    """数据合规：不适用→通过；EU/UK须GDPR完整否则高；US须CCPA完整否则中；其他市场→通过"""
    if c['data'] in ('不适用（无个人数据处理）', '不适用（境内仓服务）'):
        return None
    m = c['market']
    if m in ('EU', 'UK', 'US+EU'):
        if c['data'] != 'GDPR完整':
            return ('高', f"涉欧合同数据合规条款={c['data']}，缺GDPR条款")
        return None
    if m == 'US':
        if c['data'] == '无':
            return ('中', '涉美合同缺CCPA数据合规条款')
        return None
    return None


def rule_rt07(c):
    """自动续约：无→通过；有且通知期<30天→中；≥30天→低"""
    if c['auto_renew'] != '有':
        return None
    if c['notice_d'] < 30:
        return ('中', f"自动续约且通知期仅{c['notice_d']}天，不足30天缓冲")
    return ('低', f"自动续约通知期{c['notice_d']}天，需关注到期管理")


def rule_rt08(c):
    """管辖与争议解决：协商解决→低；对方所在地法院/仲裁→中；我方所在地或中立仲裁→通过"""
    if c['disp'] == '协商解决':
        return ('低', '争议解决仅约定协商，无强制约束力')
    opp_markers = ('特拉华州', '亚利桑那州', '墨西哥城', '佛山市')
    if any(k in c['venue'] for k in opp_markers):
        return ('中', f"管辖地={c['venue']}（对方所在地），我方异地应诉成本高")
    return None


def rule_rt09(c):
    """终止条款：双方对等→通过；仅对方→高；仅我方→低；未约定→(赔偿全额→高，否则中)"""
    v = c['term_right']
    if v == '双方对等':
        return None
    if v == '仅对方':
        return ('高', '仅对方享有单方终止权')
    if v == '仅我方':
        return ('低', '仅我方享有单方终止权，对方退出成本低')
    # 未约定
    if c['term_pen'] == '剩余合同款项全额':
        return ('高', '未约定终止权且终止赔偿=剩余合同款项全额')
    return ('中', '未约定单方终止权与终止赔偿，缺乏退出机制')


def rule_rt10(c):
    """付款账期与汇率：账期>90天→高；61~90天→中；≤60→账期通过；币种≠USD且汇率我方承担→中；取较高"""
    sev, reasons, cur = None, [], 0
    if c['oa'] > 90:
        cur = 3; reasons.append(f"账期{c['oa']}天超过90天")
    elif c['oa'] > 60:
        cur = max(cur, 2); reasons.append(f"账期{c['oa']}天超60天公司标准")
    if c['ccy'] != 'USD' and c['fx'] == '我方承担':
        cur = max(cur, 2); reasons.append(f"币种{c['ccy']}且汇率波动风险由我方承担")
    if cur == 0:
        return None
    return ({3: '高', 2: '中'}[cur], '；'.join(reasons))


RULES = [
    ('RT-01', '独家排他条款', rule_rt01),
    ('RT-02', '价格约束条款', rule_rt02),
    ('RT-03', '违约责任对等性', rule_rt03),
    ('RT-04', '赔偿责任上限', rule_rt04),
    ('RT-05', '知识产权与品牌授权', rule_rt05),
    ('RT-06', '数据合规条款', rule_rt06),
    ('RT-07', '自动续约与通知期', rule_rt07),
    ('RT-08', '管辖与争议解决', rule_rt08),
    ('RT-09', '终止条款与退出机制', rule_rt09),
    ('RT-10', '付款账期与汇率风险', rule_rt10),
]

STD_REQ = {
    'RT-01': '独家排他期≤12个月且须约定对价',
    'RT-02': '不得限制我方自主定价；调价机制须对等',
    'RT-03': '双方违约责任对等，或仅约束对方',
    'RT-04': '赔偿上限≤1倍合同金额',
    'RT-05': 'IP归属明确约定我方所有/共有；品牌授权限本合同商品',
    'RT-06': '涉欧须GDPR完整条款；涉美须CCPA条款；不涉个人数据须声明不适用',
    'RT-07': '自动续约须提前≥30天书面通知可终止',
    'RT-08': '管辖地为我方所在地法院或中立仲裁机构',
    'RT-09': '单方终止权双方对等或均约定；终止赔偿按实际履约比例',
    'RT-10': '账期≤60天；非USD币种汇率风险共享或有重议机制',
}

DISP_ADVICE = {
    '高': '退回修订：签署前须删除/修改该条款并书面确认',
    '中': '修订或附条件确认：建议谈判压缩风险敞口，书面确认后可签',
    '低': '提示关注：纳入履约跟踪，不阻断签署',
}


def evaluate():
    """对8份合同执行RT-01~RT-10，返回derived结构。"""
    results = []
    for c in CONTRACTS:
        hits = []
        for rid, rname, fn in RULES:
            r = fn(c)
            if r:
                sev, reason = r
                hits.append(dict(rule=rid, rname=rname, sev=sev, reason=reason,
                                 std=STD_REQ[rid]))
        # 合同等级 = 命中规则最高severity
        lvl = '低'
        if any(h['sev'] == '高' for h in hits):
            lvl = '高'
        elif any(h['sev'] == '中' for h in hits):
            lvl = '中'
        results.append(dict(c, hits=hits, level=lvl,
                            n_high=sum(1 for h in hits if h['sev'] == '高'),
                            n_mid=sum(1 for h in hits if h['sev'] == '中'),
                            n_low=sum(1 for h in hits if h['sev'] == '低')))
    return results


derived = evaluate()

# ============================================================
# 附件01 xlsx
# ============================================================
h1 = ['合同编号', '合作方', '合同类型', '市场区域', '关联品类', '合同金额(USD)', '币种', '签署日', '合同期限(月)',
      '独家条款', '排他期(月)', '排他对价', '价格约束条款', '违约金-我方(%)', '违约金-对方(%)',
      '赔偿上限', 'IP相关性', 'IP归属', '品牌授权范围', '数据合规条款', '自动续约', '续约通知期(天)',
      '管辖地', '争议解决方式', '单方终止权', '终止赔偿', '账期(天)', '汇率条款', '备注']
rows1 = []
for c in CONTRACTS:
    rows1.append([c['num'], c['partner'], c['ctype'], c['market'], c['category'], c['amount'], c['ccy'],
                  c['sdate'], c['term'], c['excl'], c['excl_m'], c['excl_pay'], c['price_ctl'],
                  c['pen_us'], c['pen_them'], c['cap'], c['ip_rel'], c['ip'], c['brand_scope'], c['data'],
                  c['auto_renew'], c['notice_d'], c['venue'], c['disp'], c['term_right'], c['term_pen'],
                  c['oa'], c['fx'], c['memo']])
wb = Workbook(); ws = wb.active; ws.title = '待审合同条款清单'
sheet(ws, '棉朵BloomBaby · 附件01 待审合同条款清单（8份，CT-S01~S08，基准日2025-11-01）',
      ['口径说明：①本批合同为2025年11月待签渠道/商务合作合同，处于签署前风险识别环节；②"合同金额(USD)"为USD申报口径（非USD币种合同已按2025-10均值汇率折算）；③"账期(天)"为尾款账期天数，纯预付/即付合同按实际尾款天数填列；④违约金单位为合同金额百分比，0.0表示已明确约定为零；⑤排他期=0表示无排他条款。'],
      h1, rows1, [10, 30, 18, 10, 16, 14, 8, 12, 10, 9, 10, 22, 22, 12, 12, 14, 10, 10, 18, 18, 10, 12, 22, 10, 12, 18, 18, 9, 12, 40])
wb.save(os.path.join(ATT, '附件01_待审合同条款清单.xlsx'))

# ============================================================
# 附件02 风险识别规则 RT-01~RT-10
# ============================================================
h2 = ['规则编号', '核验项', '判定条件', '风险等级', '标准要求（公司口径）', '不通过/命中处置']
rows2 = [
    ['RT-01', '独家排他条款', '独家条款=否→通过；=是且排他期>12个月→高；≤12个月且排他对价=无→中；≤12个月且有对价→低', '高/中/低', STD_REQ['RT-01'], '高/中→退回修订排他期与对价；低→提示关注'],
    ['RT-02', '价格约束条款', '价格约束条款=无→通过；=最低售价约束/价格保护条款→高；=涨价须对方书面同意/原材料联动调价→中', '高/中', STD_REQ['RT-02'], '高→删除定价限制条款；中→明确调价触发条件与上限'],
    ['RT-03', '违约责任对等性', '双方违约金均为0→中；仅我方有违约金→高；双方均有且我方/对方≥2→高；比值>1.2且<2→中；≤1.2或仅对方有→通过', '高/中', STD_REQ['RT-03'], '高/中→违约金比例对等化'],
    ['RT-04', '赔偿责任上限', '赔偿上限=无限连带/≥3倍合同金额→高；=2倍/未约定→中；≤1倍→通过', '高/中', STD_REQ['RT-04'], '高/中→赔偿上限压至1倍合同金额'],
    ['RT-05', '知识产权与品牌授权', 'IP相关性=不涉及→通过；否则：IP归属=未约定/对方所有或品牌授权=不限制用途→高；IP归属=共有或授权含对方自有品牌→中；其余→通过（取子项较高等级）', '高/中', STD_REQ['RT-05'], '高→明确IP归属我方所有并限定授权范围；中→补充共有/授权边界'],
    ['RT-06', '数据合规条款', '数据合规=不适用→通过；市场=EU/UK/US+EU且≠GDPR完整→高；市场=US且=无→中；其他→通过', '高/中', STD_REQ['RT-06'], '高/中→补充GDPR/CCPA条款'],
    ['RT-07', '自动续约与通知期', '自动续约=无→通过；=有且续约通知期<30天→中；≥30天→低', '中/低', STD_REQ['RT-07'], '中→通知期≥30天；低→纳入到期管理'],
    ['RT-08', '管辖与争议解决', '争议解决=协商解决→低；管辖地为对方所在地法院/仲裁机构→中；我方所在地或中立仲裁→通过', '中/低', STD_REQ['RT-08'], '中→争取我方所在地或中立仲裁；低→明确争议升级路径'],
    ['RT-09', '终止条款与退出机制', '单方终止权=双方对等→通过；=仅对方→高；=仅我方→低；=未约定且终止赔偿=剩余合同款项全额→高；=未约定其他→中', '高/中/低', STD_REQ['RT-09'], '高/中→终止权对等化并约定按比例赔偿'],
    ['RT-10', '付款账期与汇率风险', '账期>90天→高；61~90天→中；≤60天账期通过；币种≠USD且汇率条款=我方承担→中；一份合同命中取较高等级', '高/中', STD_REQ['RT-10'], '高/中→压缩账期至60天内/汇率风险共享或约定重议机制'],
]
wb = Workbook(); ws = wb.active; ws.title = '风险识别规则'
sheet(ws, '棉朵BloomBaby · 附件02 商业合同风险识别规则（RT-01~RT-10，2025-11-01版）',
      ['口径说明：①每条规则独立判定，一份合同可命中多条规则；②一份合同的风险等级=其命中规则中的最高等级；③风险命中数按规则条数计，一份合同命中同一规则只计一次；④本批合同金额均为USD申报口径，账期以天数列示。'],
      h2, rows2, [9, 18, 60, 10, 34, 30])
wb.save(os.path.join(ATT, '附件02_合同风险识别规则.xlsx'))

# ============================================================
# 附件03 合作方背景与履约记录
# ============================================================
h3 = ['合作方', '合同类型', '成立年份', '注册资本/规模', '历史合同纠纷', '履约评分', '信用备注']
rows3 = [
    ['Amazon Services International, LLC', '渠道供货协议', '1994（Amazon子公司）', '平台方', '0起', 'A', '平台规则变化风险需关注，结算账期稳定'],
    ['NorthStar Retail Group LLC', '独家区域代理协议', '2018', 'US$2.5M', '1起（2024账期异议）', 'B+', '新兴分销商，北美零售终端覆盖待验证'],
    ['达人@JessicaMomLife（ViralNest）', '达人独家代言协议', '2020（MCN）', 'MCN年GMV约$8M', '1起（2024达人数据刷量整改）', 'B', '达人账号曾有刷量整改记录，GMV承诺须第三方数据验证'],
    ['Mimpieso 婴童用品墨西哥独家分销', '独家分销协议', '2015', '墨西哥本地企业', '2起（2023物流延误赔偿、2024返利结算争议）', 'B-', '拉美市场经验丰富但履约记录一般'],
    ['Kids\' Corner 母婴连锁', '区域经销协议', '2010', 'US西南区连锁3店', '0起', 'A-', '线下渠道稳定，曾主动要求MAP价格保护'],
    ['GlowFulfillment 跨境保税仓', '仓储物流服务协议', '2019', '年吞吐50万件', '1起（2024盘点差异赔偿）', 'B+', '双11扩容能力已验证，盘点差异率0.3%'],
    ['佛山恒瑞婴童制品（OEM）', 'OEM代工协议', '2008', '年产能200万件', '1起（2024批次不良退货）', 'B+', '婴儿车代工经验成熟，2024年QC整改后不良率降至0.8%'],
    ['LittleBites Kitchen 联名', '知识产权/联名授权协议', '2021', '个人内容创作者', '0起', 'B', '联名素材权属需在协议中明确，个人主体无公司担保'],
]
wb = Workbook(); ws = wb.active; ws.title = '合作方背景'
sheet(ws, '棉朵BloomBaby · 附件03 合作方背景与履约记录（基准日2025-11-01）',
      ['口径说明：①本表为合作方背景与历史履约佐证资料，用于风险识别报告的处置建议理由；②履约评分为公司供应商/合作方年度评估结果（A/B/C三级，+/-为细分）；③历史合同纠纷含账期异议、验收争议、质量事故、数据合规等。'],
      h3, rows3, [34, 20, 18, 16, 26, 10, 46])
wb.save(os.path.join(ATT, '附件03_合作方背景与履约记录.xlsx'))

# ============================================================
# 附件04 公司合同标准条款参考
# ============================================================
h4 = ['条款类别', '公司标准要求', '说明']
rows4 = [
    ['独家与排他', '排他期≤12个月且须约定明确对价（返点/最低采购承诺）；超12个月须总经理审批', '独家范围限约定渠道与区域，不得全渠道排他'],
    ['价格条款', '不得设置最低售价/MAP价格保护限制我方定价；调价机制双方对等，原材料联动须设上下限与协商机制', '双11大促期间价格自主权为底线'],
    ['违约责任', '双方违约金对等；仅约束对方的违约条款为优选；违约金比例≤合同金额5%', '履约保障与违约责任须对等'],
    ['赔偿责任', '赔偿上限≤1倍合同金额；不得接受无限连带责任；婴童品质量事故另设专项赔偿', '超1倍须法务总监+财务总监会签'],
    ['知识产权', '我方品牌/设计/内容IP归属我方所有；联名/合作开发IP须书面约定归属与使用范围', '授权范围限本合同约定商品'],
    ['数据合规', '涉欧合同须含GDPR完整条款；涉美合同须含CCPA条款；不涉及个人数据处理须书面声明不适用', '跨境数据传输另行评估'],
    ['自动续约', '自动续约须提前≥30天书面通知可终止；续约条款不得锁定超12个月', '到期管理纳入法务月度提醒'],
    ['管辖与争议解决', '优先我方所在地法院（杭州）或杭州仲裁委员会仲裁；对方所在地管辖须评估应诉成本并留书面确认', '涉欧美合同可接受新加坡/香港中立仲裁'],
    ['终止条款', '单方终止权双方对等；违约终止须约定；终止赔偿按实际履约比例结算，不得约定剩余款项全额赔偿', '退出机制是商务底线条款'],
    ['付款与汇率', '账期≤OA60天；币种非USD时汇率风险共享或约定季度重议机制，不得单方承担全部波动', '大额合同可用保函/信用证替代预付'],
]
wb = Workbook(); ws = wb.active; ws.title = '标准条款参考'
sheet(ws, '棉朵BloomBaby · 附件04 公司合同标准条款参考（2025-11-01版）',
      ['口径说明：①本表为公司合同审查口径基准，与附件02 RT-01~RT-10判定规则配套使用：规则判定"是否命中风险"，本表说明"标准要求是什么"；②标注"须总经理审批/会签"的条款突破须走升级审批。'],
      h4, rows4, [16, 62, 44])
wb.save(os.path.join(ATT, '附件04_公司合同标准条款参考.xlsx'))

# ============================================================
# 附件05 历史合同风险事件
# ============================================================
h5 = ['事件编号', '发生年份', '合同类型', '风险事件描述', '损失/影响', '教训与对应规则']
rows5 = [
    ['RISK-2023-01', '2023', '区域经销', '某经销合同未设最低售价条款，线下窜货至Amazon低价销售，价格体系受损', '约$12万销售损失+6个月价格战', 'RT-02：经销/分销合同须评估MAP与窜货条款'],
    ['RISK-2023-02', '2023', '达人代言', '达人代言协议未约定内容IP归属，合作结束后达人将联名视频用于竞品推广', '品牌素材维权成本约$3万', 'RT-05：达人合作须明确内容IP归属与竞品限制期'],
    ['RISK-2024-01', '2024', '独家分销', '墨西哥分销商账期OA120天，叠加比索贬值，我方垫资敞口约$8万', '资金占用成本+坏账风险$2万', 'RT-10：拉美合同账期须≤OA60且汇率风险共享'],
    ['RISK-2024-02', '2024', 'OEM代工', '原材料涨价触发联动调价条款但无上限，我方成本单月上升11%', '单批成本增加约$4万', 'RT-02：原材料联动调价须设涨幅上限与协商机制'],
    ['RISK-2024-03', '2024', '仓储服务', '第三方仓盘点差异率0.8%超合同0.5%标准，索赔流程拖延4个月', '索赔未果，损失约$1.5万', '履约指标与违约金须量化并入合同'],
    ['RISK-2025-01', '2025', '独家代理', '代理商排他期18个月无对价，到期后未达采购承诺仍要求续约独家', '渠道独家机会成本，北美DTC被动', 'RT-01：排他期>12个月或无对价一律退回修订'],
]
wb = Workbook(); ws = wb.active; ws.title = '历史风险事件'
sheet(ws, '棉朵BloomBaby · 附件05 历史合同风险事件（2023-2025）',
      ['口径说明：①本表为公司历史合同风险事件台账，用于佐证风险规则的现实依据与处置建议；②"对应规则"列标注与附件02 RT规则的关联，仅供参考不直接构成判定依据。'],
      h5, rows5, [14, 10, 14, 60, 30, 40])
wb.save(os.path.join(ATT, '附件05_历史合同风险事件.xlsx'))

# ============================================================
# deliverable：商业合同风险识别报告.xlsx（4表）
# ============================================================
wb = Workbook()
# --- 表1 风险识别总表 ---
ws = wb.active; ws.title = '风险识别总表'
tot_amt = sum(c['amount'] for c in CONTRACTS)
tot_hits = sum(len(r['hits']) for r in derived)
tot_high = sum(r['n_high'] for r in derived)
tot_mid = sum(r['n_mid'] for r in derived)
tot_low = sum(r['n_low'] for r in derived)
adv_map = {'高': '退回修订后复审', '中': '有条件签署（中风险项书面确认）', '低': '可签署'}
rows_d1 = []
for c, r in zip(CONTRACTS, derived):
    rules_hit = '、'.join(h['rule'] for h in r['hits']) if r['hits'] else '—'
    rows_d1.append([r['num'], r['partner'], r['ctype'], r['amount'], r['sdate'], r['term'],
                    len(r['hits']), r['n_high'], r['n_mid'], r['n_low'], rules_hit,
                    r['level'], adv_map[r['level']]])
sheet(ws, '棉朵BloomBaby · 商业合同风险识别报告（基准日2025-11-01）· 风险识别总表',
      [f'口径说明：①风险等级=命中规则最高等级（高>中>低）；②命中规则数=该合同命中RT规则条数；③合同金额为USD申报口径；④本批8份合同金额合计${tot_amt:,}，命中风险{tot_hits}项（高{tot_high}/中{tot_mid}/低{tot_low}）。',
       '签署建议口径：高风险=退回修订后复审；中风险=有条件签署（中风险项签署前书面确认）；低风险=可签署。'],
      ['合同编号', '合作方', '合同类型', '合同金额(USD)', '签署日', '合同期限(月)', '命中规则数', '高风险项', '中风险项', '低风险项', '命中规则', '风险等级', '签署建议'],
      rows_d1, [10, 32, 20, 14, 12, 10, 10, 9, 9, 9, 60, 9, 26],
      sev_col=12, sev_map={i + 1: r['level'] for i, r in enumerate(derived)})
# --- 表2 风险明细 ---
ws2 = wb.create_sheet('风险明细')
det_rows = []
for c, r in zip(CONTRACTS, derived):
    for h in r['hits']:
        det_rows.append([r['num'], r['partner'], h['rule'], h['rname'], h['reason'], h['std'],
                         c['amount'], h['sev'], DISP_ADVICE[h['sev']]])
sheet(ws2, f'棉朵BloomBaby · 商业合同风险识别报告 · 风险明细（{len(det_rows)}项）',
      ['口径说明：①一行=一条规则命中；②"合同申报值"列为附件01原文摘录；③"标准要求"列为附件02/04公司口径；④处置建议对应附件02规则处置列。'],
      ['合同编号', '合作方', '规则编号', '风险点', '合同申报值/命中原因', '标准要求', '合同金额(USD)', '风险等级', '处置建议'],
      det_rows, [10, 30, 9, 18, 50, 40, 13, 9, 40],
      sev_col=8, sev_map={i + 1: row[7] for i, row in enumerate(det_rows)})
# --- 表3 风险分级汇总 ---
ws3 = wb.create_sheet('风险分级汇总')
n_high_c = sum(1 for r in derived if r['level'] == '高')
n_mid_c = sum(1 for r in derived if r['level'] == '中')
n_low_c = sum(1 for r in derived if r['level'] == '低')
amt_high = sum(c['amount'] for c, r in zip(CONTRACTS, derived) if r['level'] == '高')
rows3 = [
    ['高风险合同数', n_high_c, '占8份合同', f'{n_high_c}/8={n_high_c/8*100:.1f}%'],
    ['中风险合同数', n_mid_c, '占8份合同', f'{n_mid_c}/8={n_mid_c/8*100:.1f}%'],
    ['低风险合同数', n_low_c, '占8份合同', f'{n_low_c}/8={n_low_c/8*100:.1f}%'],
    ['高风险合同金额(USD)', amt_high, '占全部合同金额', f'{amt_high:,}/{tot_amt:,}={amt_high/tot_amt*100:.1f}%'],
    ['风险命中总项数', tot_hits, '—', '—'],
    ['其中：高风险项', tot_high, '占命中项', f'{tot_high}/{tot_hits}={tot_high/tot_hits*100:.1f}%'],
    ['其中：中风险项', tot_mid, '占命中项', f'{tot_mid}/{tot_hits}={tot_mid/tot_hits*100:.1f}%'],
    ['其中：低风险项', tot_low, '占命中项', f'{tot_low}/{tot_hits}={tot_low/tot_hits*100:.1f}%'],
    ['按规则分布-RT-01', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-01'), '命中合同数', '—'],
    ['按规则分布-RT-02', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-02'), '命中合同数', '—'],
    ['按规则分布-RT-03', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-03'), '命中合同数', '—'],
    ['按规则分布-RT-04', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-04'), '命中合同数', '—'],
    ['按规则分布-RT-05', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-05'), '命中合同数', '—'],
    ['按规则分布-RT-06', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-06'), '命中合同数', '—'],
    ['按规则分布-RT-07', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-07'), '命中合同数', '—'],
    ['按规则分布-RT-08', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-08'), '命中合同数', '—'],
    ['按规则分布-RT-09', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-09'), '命中合同数', '—'],
    ['按规则分布-RT-10', sum(1 for r in derived for h in r['hits'] if h['rule'] == 'RT-10'), '命中合同数', '—'],
]
sheet(ws3, '棉朵BloomBaby · 商业合同风险识别报告 · 风险分级汇总',
      [f'口径说明：①合同数分母=本批8份待审合同；②风险命中项数分母={tot_hits}项规则命中；③金额均为USD申报口径。'],
      ['指标', '数值', '分母/口径', '占比'], rows3, [26, 14, 18, 34])
# --- 表4 处置建议与签署结论 ---
ws4 = wb.create_sheet('处置建议与签署结论')
adv_reason = {
    'CT-S01': '管辖地为对方所在地法院（中）+自动续约通知期60天（低）：建议争取新加坡/香港中立仲裁或保留应诉评估，续约管理纳入法务月度提醒，可签署',
    'CT-S02': '命中RT-01/02/03/04/05/07/08/09/10共9项（高6中3）：独家24月无对价、MAP限制定价、违约金6倍不对等、赔偿3倍、IP未约定、仅对方终止权——退回修订后复审',
    'CT-S03': '排他12月有GMV对价（低）+赔偿上限未约定（中）+IP共有（中）：建议补充赔偿上限≤1倍与IP归属约定，达人GMV承诺引入MCN连带担保，有条件签署',
    'CT-S04': '排他18月（高）+赔偿2倍（中）+通知90天（低）+墨西哥法院管辖（中）+OA75天且MXN汇率我方承担（中）：退回修订排他期至12月内并引入汇率重议机制',
    'CT-S05': '价格保护条款（高）+双方无违约金（中）+赔偿未约定（中）+IP共有+对方自有品牌（中）+亚利桑那法院（中）+终止权未约定（中）：退回修订，MAP条款须重谈',
    'CT-S06': '仅自动续约通知期30天（低）：无其他风险命中，可签署，续约到期前30天启动评估',
    'CT-S07': '原材料联动调价无上限（中）+违约金4倍不对等（高）+赔偿2倍（中）+佛山仲裁（中）：退回修订，联动调价设±8%上限与协商机制',
    'CT-S08': 'IP归属未约定+授权不限制用途（高）+仅对方终止权（高）+双方无违约金（中）+赔偿未约定（中）+排他6月有对价（低）+续约45天（低）：退回修订，联名IP归属与使用范围必须书面明确',
}
rows4 = []
for c, r in zip(CONTRACTS, derived):
    rows4.append([r['num'], r['partner'], r['amount'], r['level'], adv_map[r['level']], adv_reason[r['num']]])
sheet(ws4, '棉朵BloomBaby · 商业合同风险识别报告 · 处置建议与签署结论',
      ['口径说明：①签署建议三档：可签署/有条件签署/退回修订后复审；②"处置理由"列汇总该合同全部命中规则与关键谈判要点；③历史风险事件（附件05）已纳入处置建议佐证。'],
      ['合同编号', '合作方', '合同金额(USD)', '风险等级', '签署建议', '处置理由'],
      rows4, [10, 34, 14, 9, 22, 90])
wb.save(os.path.join(DEL, '商业合同风险识别报告.xlsx'))

# ============================================================
# derived.json
# ============================================================
out = {
    'base': ASOF,
    'contracts': [
        dict(num=r['num'], partner=r['partner'], ctype=r['ctype'], market=r['market'],
             amount=r['amount'], ccy=r['ccy'], sdate=r['sdate'], term=r['term'],
             level=r['level'], n_hits=len(r['hits']), n_high=r['n_high'], n_mid=r['n_mid'],
             n_low=r['n_low'],
             hits=[dict(rule=h['rule'], rname=h['rname'], sev=h['sev'], reason=h['reason'], std=h['std'])
                   for h in r['hits']])
        for r in derived
    ],
    'summary': {
        'n_contracts': len(derived),
        'total_amount_usd': tot_amt,
        'n_hits': tot_hits, 'n_high_hits': tot_high, 'n_mid_hits': tot_mid, 'n_low_hits': tot_low,
        'n_high_contracts': n_high_c, 'n_mid_contracts': n_mid_c, 'n_low_contracts': n_low_c,
        'high_amount_usd': amt_high,
        'adv_counts': {'退回修订后复审': n_high_c, '有条件签署': n_mid_c, '可签署': n_low_c},
    },
    'rules': [{'id': rid, 'name': rn} for rid, rn, _ in RULES],
}
json.dump(out, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

# 控制台校验输出
print('contracts:', len(derived))
for r in derived:
    print(r['num'], r['level'], f"hits={len(r['hits'])}(高{r['n_high']}/中{r['n_mid']}/低{r['n_low']})",
          [h['rule'] + ':' + h['sev'] for h in r['hits']])
print('summary:', json.dumps(out['summary'], ensure_ascii=False))
print('files written to', ATT, DEL, TMP)
