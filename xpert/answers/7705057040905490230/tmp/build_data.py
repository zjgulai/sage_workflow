#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057040905490230 · 商业合同与争议工作流/识别商业合同风险（存量体检）
场景：棉朵BloomBaby法务部对12份在履行中合同做年度履约风险体检——
聚焦存续风险：到期未续约/自动续约通知陷阱/履约指标缺失/违约救济缺失/
保险失效/调价机制失效/合作方资质降级/关联交易/数据合规存量/未决争议（HR-01~HR-10）。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
from datetime import date
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = '/Users/pray/project/xpert/answers/7705057040905490230'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = '2025-11-01'
BASE_DATE = date(2025, 11, 1)
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')
HIGH_FILL = PatternFill('solid', fgColor='FCE4D6')
MID_FILL = PatternFill('solid', fgColor='FFF2CC')
LOW_FILL = PatternFill('solid', fgColor='E2EFDA')


def sheet(ws, title, notes, headers, rows, widths, mark_col=None, mark_map=None):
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
        if mark_col and mark_map:
            m = mark_map.get(i)
            fill = {'高': HIGH_FILL, '中': MID_FILL, '低': LOW_FILL}.get(m)
            if fill:
                ws.cell(r, mark_col).fill = fill
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(5, 1)
    return r


# ============================================================
# 附件03 合作方资质与履约评分（先定义，HR-07引用）
# ============================================================
PARTNERS = {
    'Amazon Services International': ('平台方', '正常', 'A', '平台结算稳定'),
    'ViralNest（TikTok达人经纪）': ('达人经纪', '观察名单', 'B', '2025-10达人数据合规整改，GMV核验待第三方'),
    'SwiftLogistics（3PL仓储物流）': ('物流服务商', '正常', 'B+', '2024盘点差异赔偿后整改完成'),
    '上海棉朵旗舰店物业方': ('场地方', '正常', 'A-', '租赁关系稳定'),
    'Kids\' Corner 母婴连锁': ('经销商', '正常', 'A-', '线下渠道稳定'),
    'Mimpieso 墨西哥分销': ('分销商', '观察名单', 'B-', '2025-10账期异议未决，拉美履约一般'),
    '蓝标广告代理': ('广告代理', '正常', 'A', '品牌营销年度合作方'),
    '迅应客服外包': ('客服外包', '正常', 'B+', 'Q4外包50人月履约正常'),
    '佛山恒瑞婴童（OEM）': ('代工厂', '正常', 'B+', '2024 QC整改后不良率0.8%'),
    '香港棉朵国际有限公司': ('关联方（集团内）', '正常', '—', '东南亚商标/品牌授权主体，关联交易'),
    'CloudPeak SaaS（企业工具）': ('软件服务商', '正常', 'B', '订阅制SaaS，数据存境外节点'),
    'Sunrise Baby Stores（北美连锁）': ('场地合作方', '黑名单', 'C', '2025-10因窜货售假被列入黑名单，合作关系存续中'),
}

# ============================================================
# 附件01 在履合同台账（12份）
# 字段：合同编号/合作方/合同类型/签署日/到期日/自动续约/续约通知期(天)/
#       已发出终止通知/履约指标量化/违约救济条款/保险要求/保单状态/
#       调价机制/数据合规条款/是否关联方/未决争议金额USD/履约状态/年金额USD/备注
# ============================================================
CONTRACTS = [
    # L01 干净合同 → 0命中 → 低
    dict(num='CT-L01', partner='Amazon Services International', ctype='渠道供货框架(VP)',
         sdate='2024-04-01', exp='2026-03-31', renew='无', notice=0, notice_sent='不适用',
         kpi='是', penalty='有', ins='不适用', ins_status='不适用',
         price_adj='有', data='不适用', related='否', fair='不适用', dispute=0, perf='正常',
         amount=2400000, memo='Amazon EU VP年度供货框架，到期前150天启动续约评估'),
    # L02 → HR-02中(通知期90>60未发通知)+HR-03中(履约指标否) → 中
    dict(num='CT-L02', partner='ViralNest（TikTok达人经纪）', ctype='达人年度框架协议',
         sdate='2025-01-01', exp='2025-12-31', renew='有', notice=90, notice_sent='否',
         kpi='否', penalty='有', ins='不适用', ins_status='不适用',
         price_adj='无', data='CCPA完整', related='否', fair='不适用', dispute=0, perf='正常',
         amount=360000, memo='达人矩阵年度框架，GMV承诺未量化考核条款'),
    # L03 干净 → 低
    dict(num='CT-L03', partner='SwiftLogistics（3PL仓储物流）', ctype='仓储物流服务协议',
         sdate='2024-07-01', exp='2026-06-30', renew='有', notice=60, notice_sent='不适用',
         kpi='是', penalty='有', ins='有', ins_status='有效',
         price_adj='有', data='CCPA完整', related='否', fair='不适用', dispute=0, perf='正常',
         amount=380000, memo='在履旧框架；2025-11新框架修订谈判进行中（履约率/赔偿/调价条款重谈）'),
    # L04 → HR-02中(通知期120>60) → 中
    dict(num='CT-L04', partner='上海棉朵旗舰店物业方', ctype='门店租赁协议',
         sdate='2024-09-01', exp='2026-08-31', renew='有', notice=120, notice_sent='否',
         kpi='不适用', penalty='有', ins='有', ins_status='有效',
         price_adj='有', data='不适用', related='否', fair='不适用', dispute=0, perf='正常',
         amount=96000, memo='上海旗舰店租赁，租金年递增3%条款'),
    # L05 → HR-01高(44天无续约)+HR-03中+HR-04中 → 高
    dict(num='CT-L05', partner='Kids\' Corner 母婴连锁', ctype='区域经销协议',
         sdate='2024-03-01', exp='2025-12-15', renew='无', notice=0, notice_sent='否',
         kpi='否', penalty='无', ins='不适用', ins_status='不适用',
         price_adj='有', data='CCPA完整', related='否', fair='不适用', dispute=0, perf='预警',
         amount=650000, memo='西南区3店经销，2024合同无违约金条款，经销商MAP要求未决'),
    # L06 → HR-02中(通知期90>60)+HR-06低(调价无) → 中
    dict(num='CT-L06', partner='Mimpieso 墨西哥分销', ctype='独家分销协议',
         sdate='2024-09-15', exp='2026-02-28', renew='有', notice=90, notice_sent='否',
         kpi='是', penalty='有', ins='不适用', ins_status='不适用',
         price_adj='无', data='无', related='否', fair='不适用', dispute=0, perf='预警',
         amount=480000, memo='拉美独家分销，账期异议未决，汇率MXN波动我方承担'),
    # L07 干净 → 低
    dict(num='CT-L07', partner='蓝标广告代理', ctype='品牌广告代理框架',
         sdate='2025-05-01', exp='2026-04-30', renew='有', notice=45, notice_sent='不适用',
         kpi='是', penalty='有', ins='不适用', ins_status='不适用',
         price_adj='有', data='CCPA完整', related='否', fair='不适用', dispute=0, perf='正常',
         amount=520000, memo='Q4-Q1全案广告代理，曝光/转化KPI量化'),
    # L08 → HR-01高(76天无续约)+HR-10中(未决争议$12k) → 高
    dict(num='CT-L08', partner='迅应客服外包', ctype='客服外包服务协议',
         sdate='2025-02-01', exp='2026-01-15', renew='无', notice=0, notice_sent='否',
         kpi='是', penalty='有', ins='不适用', ins_status='不适用',
         price_adj='有', data='CCPA完整', related='否', fair='不适用', dispute=12000, perf='争议中',
         amount=210000, memo='Q4外包50人月延续年框；服务费计费口径争议$12,000未决'),
    # L09 干净 → 低
    dict(num='CT-L09', partner='佛山恒瑞婴童（OEM）', ctype='OEM代工协议',
         sdate='2025-01-15', exp='2026-05-31', renew='有', notice=30, notice_sent='不适用',
         kpi='是', penalty='有', ins='不适用', ins_status='不适用',
         price_adj='有', data='不适用', related='否', fair='不适用', dispute=0, perf='正常',
         amount=1150000, memo='婴儿车代工年框，交期/不良率KPI量化'),
    # L10 → HR-08中(关联方无公允说明) → 中
    dict(num='CT-L10', partner='香港棉朵国际有限公司', ctype='关联品牌授权协议',
         sdate='2025-01-01', exp='2027-12-31', renew='无', notice=0, notice_sent='不适用',
         kpi='不适用', penalty='有', ins='不适用', ins_status='不适用',
         price_adj='无', data='不适用', related='是', fair='无', dispute=0, perf='正常',
         amount=180000, memo='东南亚商标/品牌授权费，关联方交易，未见公允性定价说明'),
    # L11 → HR-02中(通知期180>60)+HR-09中(数据无) → 中
    dict(num='CT-L11', partner='CloudPeak SaaS（企业工具）', ctype='软件服务（SaaS订阅）',
         sdate='2024-11-01', exp='2026-03-31', renew='有', notice=180, notice_sent='否',
         kpi='不适用', penalty='有', ins='不适用', ins_status='不适用',
         price_adj='有', data='无', related='否', fair='不适用', dispute=0, perf='正常',
         amount=96000, memo='企业BI/协同SaaS订阅，数据存境外节点，无CCPA/GDPR条款'),
    # L12 → HR-07高(黑名单)+HR-03中+HR-04中+HR-05中(保单过期) → 高
    dict(num='CT-L12', partner='Sunrise Baby Stores（北美连锁）', ctype='门店场地合作协议',
         sdate='2024-06-01', exp='2025-12-31', renew='有', notice=60, notice_sent='不适用',
         kpi='否', penalty='无', ins='有', ins_status='已过期',
         price_adj='有', data='CCPA完整', related='否', fair='不适用', dispute=0, perf='争议中',
         amount=240000, memo='北美3店场地合作；合作方2025-10列入黑名单（窜货售假），保单2025-09已过期未续'),
]

# ============================================================
# HR-01~HR-10 规则引擎
# ============================================================
def days_left(c):
    y, m, d = map(int, c['exp'].split('-'))
    return (date(y, m, d) - BASE_DATE).days


def rule_hr01(c):
    """到期未续约风险：剩余<90天 且 自动续约=无 且 未发出终止/续约通知 → 高"""
    if days_left(c) < 90 and c['renew'] == '无' and c['notice_sent'] == '否':
        return ('高', f"距到期{days_left(c)}天<90天，无自动续约条款且未发出续约/终止通知，面临断供风险")
    return None


def rule_hr02(c):
    """自动续约通知陷阱：自动续约=有 且 通知期>60天 且 未发出终止通知 → 中"""
    if c['renew'] == '有' and c['notice'] > 60 and c['notice_sent'] == '否':
        return ('中', f"自动续约通知期{c['notice']}天>60天管理标准，未发出终止通知可能被动锁定续约")
    return None


def rule_hr03(c):
    """履约指标缺失：履约指标量化=否 → 中（不适用=合同类型本身无量化指标需求→通过）"""
    if c['kpi'] == '否':
        return ('中', '合同无量化履约指标（时效/准确率/投诉率等），履约考核无法执行')
    return None


def rule_hr04(c):
    """违约救济缺失：违约救济条款=无 → 中"""
    if c['penalty'] == '无':
        return ('中', '合同无违约金/赔偿救济条款，违约成本无法转嫁')
    return None


def rule_hr05(c):
    """保险失效：保险要求=有 且 保单状态∈{已过期,未提供} → 中"""
    if c['ins'] == '有' and c['ins_status'] in ('已过期', '未提供'):
        return ('中', f"合同要求投保但保单状态={c['ins_status']}，索赔保障失效")
    return None


def rule_hr06(c):
    """调价机制失效：调价机制=无 且 合同类型属成本敏感型（服务/物流/租赁/外包/分销）→ 低"""
    cost_types = ('服务', '物流', '仓储', '租赁', '外包', '分销', 'SaaS', '订阅')
    if c['price_adj'] == '无' and any(t in c['ctype'] for t in cost_types):
        return ('低', '成本敏感型合同无调价机制，成本波动风险由我方承担')
    return None


def rule_hr07(c):
    """合作方资质降级：附件03状态=黑名单/失信/停业 → 高"""
    status = PARTNERS[c['partner']][1]
    if status in ('黑名单', '失信', '停业'):
        return ('高', f"合作方当前状态={status}，存量合同履约与品牌风险叠加")
    return None


def rule_hr08(c):
    """关联交易：关联方=是 且 公允性定价说明=无 → 中"""
    if c['related'] == '是' and c.get('fair') == '无':
        return ('中', '关联方交易缺乏公允性定价说明，存在转移定价与合规风险')
    return None


def rule_hr09(c):
    """数据合规存量：数据合规=无 且 合同类型涉及个人数据处理（服务/外包/代言/广告/软件）→ 中"""
    dp_types = ('服务', '外包', '代言', '广告', '软件', 'SaaS', '客服')
    if c['data'] == '无' and any(t in c['ctype'] for t in dp_types):
        return ('中', '合同涉及个人数据处理但无CCPA/GDPR数据合规条款')
    return None


def rule_hr10(c):
    """未决争议：未决争议金额>0 → 中"""
    if c['dispute'] and c['dispute'] > 0:
        return ('中', f"存在未决争议/索赔挂账USD {c['dispute']:,}，履约状态=争议中")
    return None


RULES = [
    ('HR-01', '到期未续约风险', rule_hr01),
    ('HR-02', '自动续约通知陷阱', rule_hr02),
    ('HR-03', '履约指标缺失', rule_hr03),
    ('HR-04', '违约救济缺失', rule_hr04),
    ('HR-05', '保险保障失效', rule_hr05),
    ('HR-06', '调价机制失效', rule_hr06),
    ('HR-07', '合作方资质降级', rule_hr07),
    ('HR-08', '关联交易公允性', rule_hr08),
    ('HR-09', '数据合规存量风险', rule_hr09),
    ('HR-10', '未决争议挂账', rule_hr10),
]
STD_REQ = {
    'HR-01': '到期前90天启动续约评估；无自动续约合同须提前书面通知终止或续约',
    'HR-02': '自动续约通知期≤60天；超60天须纳入月度到期管理并提前发出通知',
    'HR-03': '服务/履约类合同须量化KPI（时效/准确率/投诉率/不良率）',
    'HR-04': '合同须含违约金或赔偿救济条款',
    'HR-05': '要求投保的合同须确保保单有效，过期前30天完成续保',
    'HR-06': '成本敏感型合同须约定年度调价机制（上限+通知期）',
    'HR-07': '黑名单/失信合作方存量合同须启动退出或整改程序',
    'HR-08': '关联交易须提供公允性定价说明并备案',
    'HR-09': '涉及个人数据处理的合同须含CCPA/GDPR条款或书面豁免',
    'HR-10': '未决争议须明确责任与解决时限，纳入法务月度跟踪',
}
DISP = {
    'HR-01': '立即启动续约谈判或发出终止通知，避免断供',
    'HR-02': '在通知窗口内发出书面终止/续约通知，纳入月度到期管理',
    'HR-03': '补充签订履约KPI补充协议或在续约时写入',
    'HR-04': '续约时补充违约金/赔偿条款，或对现合同发风险提示函',
    'HR-05': '督促合作方30天内完成续保并提供保单副本',
    'HR-06': '续约时增加调价机制条款（上限+提前通知）',
    'HR-07': '启动合同退出评估，同步法务与品牌合规审查',
    'HR-08': '补充公允性定价说明并完成关联交易备案',
    'HR-09': '补充数据合规条款或出具不适用说明',
    'HR-10': '明确争议责任与解决时限，纳入月度法务跟踪',
}


def evaluate():
    res = []
    for c in CONTRACTS:
        hits = []
        for rid, rname, fn in RULES:
            r = fn(c)
            if r:
                sev, reason = r
                hits.append(dict(rule=rid, rname=rname, sev=sev, reason=reason, std=STD_REQ[rid], disp=DISP[rid]))
        lvl = '低'
        if any(h['sev'] == '高' for h in hits):
            lvl = '高'
        elif any(h['sev'] == '中' for h in hits):
            lvl = '中'
        res.append(dict(c, days=days_left(c), hits=hits, level=lvl,
                        n_high=sum(1 for h in hits if h['sev'] == '高'),
                        n_mid=sum(1 for h in hits if h['sev'] == '中'),
                        n_low=sum(1 for h in hits if h['sev'] == '低')))
    return res


derived = evaluate()

# ============================================================
# 附件01 在履合同台账
# ============================================================
h1 = ['合同编号', '合作方', '合同类型', '签署日', '到期日', '剩余天数(基准日)', '自动续约条款', '续约通知期(天)',
      '已发出终止通知', '履约指标量化', '违约救济条款', '保险要求', '保单状态', '调价机制', '数据合规条款',
      '是否关联方', '公允性定价说明', '未决争议金额(USD)', '履约状态', '年合同金额(USD)', '备注']
rows1 = []
for r in derived:
    c = r
    rows1.append([c['num'], c['partner'], c['ctype'], c['sdate'], c['exp'], c['days'], c['renew'],
                  c['notice'], c['notice_sent'], c['kpi'], c['penalty'], c['ins'], c['ins_status'],
                  c['price_adj'], c['data'], c['related'], c['fair'], c['dispute'], c['perf'], c['amount'], c['memo']])
wb = Workbook(); ws = wb.active; ws.title = '在履合同台账'
sheet(ws, '棉朵BloomBaby · 附件01 在履行中合同台账（12份，基准日2025-11-01）',
      ['口径说明：①"剩余天数"=到期日-基准日2025-11-01；②"履约指标量化"指合同是否约定时效/准确率/投诉率/不良率等可考核KPI；③"不适用"表示该要素对该合同类型不适用；④"未决争议金额"为挂账争议/索赔金额USD，0=无未决争议；⑤"保单状态"仅对保险要求=有的合同填列；⑥"公允性定价说明"仅对关联方=是的合同填列（有/无），非关联方填不适用。'],
      h1, rows1, [9, 26, 20, 12, 12, 14, 10, 12, 12, 12, 12, 10, 10, 10, 14, 10, 14, 16, 10, 14, 46])
wb.save(os.path.join(ATT, '附件01_在履合同台账.xlsx'))

# ============================================================
# 附件02 履约风险识别规则 HR-01~HR-10
# ============================================================
h2 = ['规则编号', '风险项', '判定条件', '风险等级', '标准要求', '处置建议']
rows2 = [[rid, name, fn.__doc__.split('：')[1].split('\n')[0] if fn.__doc__ else '', '', STD_REQ[rid], DISP[rid]]
         for rid, name, fn in RULES]
# docstring第一行是描述不是条件，手工写判定条件更清晰
COND = {
    'HR-01': '剩余天数<90 且 自动续约=无 且 已发出终止通知=否',
    'HR-02': '自动续约=有 且 续约通知期>60天 且 已发出终止通知=否',
    'HR-03': '履约指标量化=否（=不适用或=是均不命中）',
    'HR-04': '违约救济条款=无',
    'HR-05': '保险要求=有 且 保单状态∈{已过期,未提供}',
    'HR-06': '调价机制=无 且 合同类型属成本敏感型（服务/物流/仓储/租赁/外包/分销/SaaS/订阅）',
    'HR-07': '合作方在附件03状态=黑名单/失信/停业',
    'HR-08': '是否关联方=是 且 公允性定价说明=无',
    'HR-09': '数据合规条款=无 且 合同类型涉及个人数据处理（服务/外包/代言/广告/软件/SaaS/客服）',
    'HR-10': '未决争议金额(USD)>0',
}
rows2 = [[rid, name, COND[rid], {'HR-01': '高', 'HR-07': '高'}.get(rid, '中' if rid not in ('HR-06',) else '低'), STD_REQ[rid], DISP[rid]]
         for rid, name, fn in RULES]
wb = Workbook(); ws = wb.active; ws.title = '履约风险规则'
sheet(ws, '棉朵BloomBaby · 附件02 存量合同履约风险识别规则（HR-01~HR-10，2025-11-01版）',
      ['口径说明：①本规则针对"在履行中"合同的存续与履约风险，与签署前商务条款审查（RT规则）互补；②一份合同可命中多条规则；③合同风险等级=命中规则最高等级；④"剩余天数"以基准日2025-11-01计算；⑤履约指标量化/保险要求等字段取自附件01台账。'],
      h2, rows2, [9, 20, 60, 10, 46, 40])
wb.save(os.path.join(ATT, '附件02_履约风险识别规则.xlsx'))

# ============================================================
# 附件03 合作方资质与履约评分
# ============================================================
h3 = ['合作方', '合作类型', '当前状态', '履约评分', '备注']
rows3 = [[p, v[0], v[1], v[2], v[3]] for p, v in PARTNERS.items()]
wb = Workbook(); ws = wb.active; ws.title = '合作方资质'
sheet(ws, '棉朵BloomBaby · 附件03 合作方资质与履约评分（基准日2025-11-01）',
      ['口径说明：①"当前状态"分正常/观察名单/黑名单/失信/停业五档，黑名单及以下状态触发HR-07；②履约评分为年度评估结果（A/B/C，+/-细分）；③本表为HR-07判定的唯一权威来源。'],
      h3, rows3, [34, 14, 12, 10, 52])
wb.save(os.path.join(ATT, '附件03_合作方资质与履约评分.xlsx'))

# ============================================================
# 附件04 公司合同管理标准
# ============================================================
h4 = ['管理事项', '公司标准', '说明']
rows4 = [
    ['续约提醒窗口', '合同到期前90天启动续约评估；无自动续约合同到期前60天须发出书面通知', 'HR-01判定基准'],
    ['自动续约管理', '自动续约通知期>60天的合同纳入月度到期管理，每季度评估是否发出终止通知', 'HR-02判定基准'],
    ['履约指标要求', '服务/履约/代工类合同须量化KPI（时效/准确率/投诉率/不良率/交付率）', 'HR-03判定基准'],
    ['违约救济要求', '合同须含违约金或赔偿救济条款；存量合同无救济条款的纳入续约整改清单', 'HR-04判定基准'],
    ['保险管理', '要求投保的合同保单到期前30天完成续保并归档保单副本', 'HR-05判定基准'],
    ['调价机制', '成本敏感型合同须约定年度调价机制（调价上限+提前通知期）', 'HR-06判定基准'],
    ['资质监控', '合作方进入黑名单/失信/停业状态的，存量合同启动退出或整改评估', 'HR-07判定基准'],
    ['关联交易', '关联方交易须提供公允性定价说明并完成关联交易备案', 'HR-08判定基准'],
    ['数据合规', '涉及个人数据处理的合同须含CCPA/GDPR条款或出具不适用说明', 'HR-09判定基准'],
    ['争议管理', '未决争议/索赔挂账须明确责任与解决时限，纳入法务月度跟踪', 'HR-10判定基准'],
    ['体检频率', '全部在履合同年度体检一次；黑名单合作方/临近到期合同按季度复查', '本次体检范围=12份在履合同'],
]
wb = Workbook(); ws = wb.active; ws.title = '合同管理标准'
sheet(ws, '棉朵BloomBaby · 附件04 公司合同管理标准（2025-11-01版）',
      ['口径说明：①本表为存量合同管理的制度基准，HR-01~HR-10各规则的判定阈值均源于本表；②体检频率与复查机制为法务部年度工作安排。'],
      h4, rows4, [18, 70, 26])
wb.save(os.path.join(ATT, '附件04_公司合同管理标准.xlsx'))

# ============================================================
# 附件05 历史履约风险事件
# ============================================================
h5 = ['事件编号', '发生年份', '事件类型', '事件描述', '损失/影响', '对应规则']
rows5 = [
    ['HR-2023-01', '2023', '到期断供', '某经销合同到期前未启动续约，合作方另签竞品导致北美渠道断供6周', '渠道GMV损失约$25万', 'HR-01'],
    ['HR-2023-02', '2023', '自动续约锁定', 'SaaS订阅自动续约通知期180天，我方错过终止窗口被动续约2年', '多付订阅费约$7万', 'HR-02'],
    ['HR-2024-01', '2024', '保单过期索赔拒付', '3PL货运险保单过期3个月，旺季丢件索赔被保险公司拒赔', '损失$4.2万无法追偿', 'HR-05'],
    ['HR-2024-02', '2024', '关联交易问询', '香港主体品牌授权费无公允性说明，被审计列为关联交易问询事项', '整改成本+管理层说明', 'HR-08'],
    ['HR-2025-01', '2025', '黑名单存续', '某场地合作方列入黑名单后合同仍存续，品牌合规风险升级', '启动退出评估，损失保证金$1万', 'HR-07'],
    ['HR-2025-02', '2025', '争议挂账', '客服外包服务费计费口径争议挂账4个月未决，影响年度结算', '挂账$1.2万+结算延迟', 'HR-10'],
]
wb = Workbook(); ws = wb.active; ws.title = '历史履约风险'
sheet(ws, '棉朵BloomBaby · 附件05 历史履约风险事件（2023-2025）',
      ['口径说明：①本表为存量合同履约风险事件台账，为HR规则提供现实依据；②"对应规则"列标注关联，仅供参考不直接构成判定依据。'],
      h5, rows5, [13, 10, 16, 60, 30, 10])
wb.save(os.path.join(ATT, '附件05_历史履约风险事件.xlsx'))

# ============================================================
# deliverable：存量合同履约风险体检报告.xlsx（4表）
# ============================================================
tot_amt = sum(c['amount'] for c in CONTRACTS)
tot_hits = sum(len(r['hits']) for r in derived)
tot_high = sum(r['n_high'] for r in derived)
tot_mid = sum(r['n_mid'] for r in derived)
tot_low = sum(r['n_low'] for r in derived)
n_hc = sum(1 for r in derived if r['level'] == '高')
n_mc = sum(1 for r in derived if r['level'] == '中')
n_lc = sum(1 for r in derived if r['level'] == '低')
amt_h = sum(c['amount'] for c, r in zip(CONTRACTS, derived) if r['level'] == '高')

ADV2 = {'高': '重点处置：本周内启动专项行动', '中': '限期整改：30天内完成处置', '低': '纳入观察：续约时一并处理'}
wb = Workbook()
# 表1 体检总表
ws = wb.active; ws.title = '体检总表'
rows_d1 = []
for c, r in zip(CONTRACTS, derived):
    rules_hit = '、'.join(h['rule'] for h in r['hits']) if r['hits'] else '—'
    rows_d1.append([r['num'], r['partner'], r['ctype'], r['exp'], r['days'], r['amount'],
                    len(r['hits']), r['n_high'], r['n_mid'], r['n_low'], rules_hit,
                    r['level'], ADV2[r['level']]])
sheet(ws, '棉朵BloomBaby · 存量合同履约风险体检报告（基准日2025-11-01）· 体检总表',
      [f"口径说明：①风险等级=命中规则最高等级；②剩余天数=到期日-2025-11-01；③本批12份在履合同金额合计${tot_amt:,}，命中风险{tot_hits}项（高{tot_high}/中{tot_mid}/低{tot_low}）；④高风险合同{n_hc}份、中{n_mc}份、低{n_lc}份。"],
      ['合同编号', '合作方', '合同类型', '到期日', '剩余天数', '年金额(USD)', '命中规则数', '高风险项', '中风险项', '低风险项', '命中规则', '风险等级', '处置建议'],
      rows_d1, [9, 26, 20, 12, 10, 13, 10, 9, 9, 9, 40, 9, 26],
      mark_col=12, mark_map={i + 1: r['level'] for i, r in enumerate(derived)})
# 表2 风险明细
ws2 = wb.create_sheet('风险明细')
det = []
for c, r in zip(CONTRACTS, derived):
    for h in r['hits']:
        det.append([r['num'], r['partner'], h['rule'], h['rname'], h['reason'], h['std'],
                    r['amount'], h['sev'], h['disp']])
sheet(ws2, f'棉朵BloomBaby · 存量合同履约风险体检报告 · 风险明细（{len(det)}项）',
      ['口径说明：①一行=一条规则命中；②"命中原因"列为判定依据原文；③"标准要求"与"处置建议"引自附件02/04。'],
      ['合同编号', '合作方', '规则编号', '风险点', '命中原因', '标准要求', '年金额(USD)', '风险等级', '处置建议'],
      det, [9, 26, 9, 18, 56, 44, 12, 9, 44],
      mark_col=8, mark_map={i + 1: d[7] for i, d in enumerate(det)})
# 表3 分级汇总
ws3 = wb.create_sheet('风险分级汇总')
rows3 = [
    ['高风险合同数', n_hc, '占12份', f'{n_hc}/12={n_hc/12*100:.1f}%'],
    ['中风险合同数', n_mc, '占12份', f'{n_mc}/12={n_mc/12*100:.1f}%'],
    ['低风险合同数', n_lc, '占12份', f'{n_lc}/12={n_lc/12*100:.1f}%'],
    ['高风险合同金额(USD)', amt_h, '占全部金额', f'{amt_h:,}/{tot_amt:,}={amt_h/tot_amt*100:.1f}%'],
    ['风险命中总项数', tot_hits, '—', '—'],
    ['其中：高风险项', tot_high, '占命中项', f'{tot_high}/{tot_hits}={tot_high/tot_hits*100:.1f}%'],
    ['其中：中风险项', tot_mid, '占命中项', f'{tot_mid}/{tot_hits}={tot_mid/tot_hits*100:.1f}%'],
    ['其中：低风险项', tot_low, '占命中项', f'{tot_low}/{tot_hits}={tot_low/tot_hits*100:.1f}%'],
    ['90天内到期合同数', sum(1 for c in CONTRACTS if days_left(c) < 90), '份', 'HR-01/02适用范围'],
    ['自动续约通知期>60天合同数', sum(1 for c in CONTRACTS if c['renew'] == '有' and c['notice'] > 60), '份', 'HR-02适用范围'],
]
for rid, _, _ in RULES:
    rows3.append([f'规则命中-{rid}', sum(1 for r in derived for h in r['hits'] if h['rule'] == rid), '份合同', '—'])
sheet(ws3, '棉朵BloomBaby · 存量合同履约风险体检报告 · 风险分级汇总',
      [f'口径说明：①合同数分母=本批12份在履合同；②风险命中项数分母={tot_hits}项；③金额为USD口径。'],
      ['指标', '数值', '分母/口径', '占比'], rows3, [30, 12, 20, 36])
# 表4 处置建议
ws4 = wb.create_sheet('处置建议与跟踪')
rows4 = []
for c, r in zip(CONTRACTS, derived):
    adv = '；'.join(f"{h['rule']}:{h['disp']}" for h in r['hits']) if r['hits'] else '无风险命中，续约时常规评估'
    rows4.append([r['num'], r['partner'], r['level'], ADV2[r['level']], adv])
sheet(ws4, '棉朵BloomBaby · 存量合同履约风险体检报告 · 处置建议与跟踪',
      ['口径说明：①处置建议按命中规则逐条给出处置动作；②高风险合同本周内启动专项行动，中风险30天内完成，低风险纳入续约评估；③跟踪责任：法务部合同管理员按月度台账更新。'],
      ['合同编号', '合作方', '风险等级', '处置时限', '处置建议（按命中规则）'],
      rows4, [9, 26, 9, 22, 110],
      mark_col=3, mark_map={i + 1: r['level'] for i, r in enumerate(derived)})
wb.save(os.path.join(DEL, '存量合同履约风险体检报告.xlsx'))

# ============================================================
# derived.json
# ============================================================
out = {
    'base': ASOF,
    'contracts': [
        dict(num=r['num'], partner=r['partner'], ctype=r['ctype'], exp=r['exp'], days=r['days'],
             amount=r['amount'], level=r['level'], n_hits=len(r['hits']),
             n_high=r['n_high'], n_mid=r['n_mid'], n_low=r['n_low'],
             hits=[dict(rule=h['rule'], rname=h['rname'], sev=h['sev'], reason=h['reason'], std=h['std'], disp=h['disp']) for h in r['hits']])
        for r in derived
    ],
    'summary': {
        'n_contracts': len(derived), 'total_amount_usd': tot_amt,
        'n_hits': tot_hits, 'n_high_hits': tot_high, 'n_mid_hits': tot_mid, 'n_low_hits': tot_low,
        'n_high_contracts': n_hc, 'n_mid_contracts': n_mc, 'n_low_contracts': n_lc,
        'high_amount_usd': amt_h,
        'within_90d': sum(1 for c in CONTRACTS if days_left(c) < 90),
        'renew_notice_gt60': sum(1 for c in CONTRACTS if c['renew'] == '有' and c['notice'] > 60),
    },
    'rules': [{'id': rid, 'name': rn} for rid, rn, _ in RULES],
}
json.dump(out, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

print('contracts:', len(derived))
for r in derived:
    print(r['num'], f"{r['days']}d", r['level'], f"hits={len(r['hits'])}(高{r['n_high']}/中{r['n_mid']}/低{r['n_low']})",
          [h['rule'] + ':' + h['sev'] for h in r['hits']])
print('summary:', json.dumps(out['summary'], ensure_ascii=False))
