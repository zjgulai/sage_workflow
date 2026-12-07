#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056052890816291 · 销售订单与回款工作流/检查客户信用额度
场景：棉朵BloomBaby 财务法务部信用专员，基准日2025-12-15，2026年B2B渠道拓展，
对9家新客户授信申请做准入核查，决定授信额度/账期/预付比例/观察名单/审批层级。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算，可由附件复算。
"""
import json, os
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 新客户授信申请（附件01 数据源） ============
# (编号, 名称, 国家, 币种, 联系人, 申请授信额度, 申请账期(天), 预计年采购额, 成立年限, 企业性质, 申请日期, 推荐渠道)
APPS = [
 ('N01', 'MapleKids Canada 连锁',      '加拿大', 'USD', 'Kevin Lau',    150000, 30, 320000, 8.0, '民营连锁',     '2025-11-20', '北美渠道拓展'),
 ('N02', 'Bambini Italia Distribuzione','意大利','EUR', 'Marco Bianchi', 120000, 60, 200000, 6.0, '民营分销',     '2025-11-22', '欧洲渠道拓展'),
 ('N03', 'BB Kids MX 北部分销',       '墨西哥', 'MXN', 'Jorge Silva',   600000, 30, 900000, 3.0, '民营分销',     '2025-11-25', '墨西哥站拓展'),
 ('N04', '华南母婴连锁',              '中国',   'CNY', '陈静',          800000, 60, 1200000, 2.0, '民营连锁',    '2025-11-26', '国内经销拓展'),
 ('N05', 'TinyTots EU 电商',          '德国',   'EUR', 'Lena Fischer',   80000, 30, 150000, 4.0, '民营电商',     '2025-11-28', '欧洲渠道拓展'),
 ('N06', 'Sunshine Baby AU',          '澳大利亚','AUD','Amy Watson',    200000, 45, 250000, 5.0, '民营连锁',     '2025-12-01', '大洋洲拓展'),
 ('N07', '丝路母婴集团',              '中国',   'CNY', '赵建国',         500000, 30, 600000, 10.0,'国有控股',     '2025-12-02', '国内经销拓展'),
 ('N08', 'KidZone Retail US',         '美国',   'USD', 'Tom Bradley',   250000, 30, 180000, 1.5, '民营连锁',     '2025-12-03', '北美渠道拓展'),
 ('N09', '恒信商贸有限公司',          '中国',   'CNY', '刘伟',          300000, 30, 400000, 5.0, '民营贸易',     '2025-12-05', '国内经销拓展'),
]

# ============ 外部资质查验（附件02 数据源） ============
# (编号, 营业执照状态, 经营范围是否覆盖母婴, 失信被执行, 涉诉记录, 经营异常, 行业评级, 查验机构, 查验日期, 备注)
CHECK = {
 'N01': ('有效', '是', '无', '无', '无', 'A', '天眼查+企查查', '2025-12-08', '12家门店连锁，母婴品类占比70%'),
 'N02': ('有效', '是', '无', '1条小额合同纠纷(2024,已了结)', '无', 'B', '天眼查+意大利商会', '2025-12-09', '涉诉已了结，金额8万欧元'),
 'N03': ('有效', '是', '失信被执行人记录1条(2024-06,已执行完毕)', '无', '无', 'C', '墨西哥商会+天眼查', '2025-12-10', '失信已执行完毕，需列观察名单'),
 'N04': ('有效', '是', '无', '无', '无', 'B', '企查查+天眼查', '2025-12-10', '成立刚满2年，8家门店'),
 'N05': ('有效', '是', '无', '无', '无', 'B', '德国商会(IHK)', '2025-12-11', '纯线上B2B，无线下门店'),
 'N06': ('有效', '是', '无', '无', '经营异常名录(2025-03简易注销申请,已撤回/移出)', 'C', '澳洲ABN查验', '2025-12-11', '经营异常已移出，列观察名单'),
 'N07': ('有效', '是', '无', '无', '无', 'A', '企查查+国资背景核实', '2025-12-12', '央企控股，母婴集团下属'),
 'N08': ('有效', '是', '无', '无', '无', 'C', '天眼查+企查查', '2025-12-12', '成立仅1.5年，经营范围含母婴但无实体经验'),
 'N09': ('有效', '否(经营范围为纺织品/服装贸易,不含母婴用品)', '无', '无', '无', 'B', '企查查', '2025-12-12', '申请类目与经营范围不符'),
}

# ============ 授信政策（附件03 数据源） ============
FX = {'USD': 7.10, 'EUR': 7.80, 'GBP': 9.35, 'MXN': 0.41, 'CNY': 1.00, 'AUD': 4.70}
NEW_CREDIT_RATIO = 0.50      # NR-02 首年授信额度= min(申请额度, 预计年采购额×50%)
TERM_CAP_DAYS = 30           # NR-03 新客账期上限(Net30/国内月结30)
PREPAY_STD = 0.30            # NR-04 新客首笔预付30%
PREPAY_QUALITY = 0.20        # NR-06 优质条款预付20%
APPROVAL_EQUIV = 100000      # NR-07 审批权限: ≤USD等值10万→销售总监; >10万→财务总监
MIN_YEARS = 2.0              # NR-01 经营年限底线
FIRST_ORDER = {  # 首笔意向订单额（附件04），预付金额=首笔订单×预付比例（NR-04）
 'N01': 45000, 'N02': 30000, 'N03': 150000, 'N04': 200000, 'N05': 18000,
 'N06': 60000, 'N07': 150000, 'N08': 40000, 'N09': 80000,
}

def to_usd(amount, ccy): return amount * FX[ccy] / FX['USD']

# ============ 准入判定 ============
def judge(code):
    a = next(x for x in APPS if x[0] == code)
    chk = CHECK[code]
    name, ccy = a[1], a[3]
    apply_limit, apply_term, expect = a[5], a[6], a[7]
    years, ntype = a[8], a[9]
    # NR-01 资质否决
    reject_reasons = []
    if not chk[0].startswith('有效'):
        reject_reasons.append('营业执照无效')
    if chk[1] != '是':
        reject_reasons.append('经营范围不覆盖母婴用品')
    if '未了结' in chk[2] or '未执行完毕' in chk[2]:
        reject_reasons.append('存在未了结失信/处罚')
    if chk[3] != '无' and '已了结' not in chk[3]:
        reject_reasons.append('存在未了结重大涉诉')
    if years < MIN_YEARS:
        reject_reasons.append(f'成立年限{years}年<2年')
    if reject_reasons:
        return dict(code=code, name=name, ccy=ccy, apply_limit=apply_limit,
                    apply_term=apply_term, expect=expect, years=years, ntype=ntype,
                    result='拒绝', reject='；'.join(reject_reasons),
                    credit_limit=0, eff_term=0, prepay=0, observe='否',
                    approver='风控委员会备案', quality=False,
                    chk=chk)
    # NR-02 额度上限
    cap = min(apply_limit, expect * NEW_CREDIT_RATIO)
    # NR-03 账期上限
    eff_term = min(apply_term, TERM_CAP_DAYS)
    # NR-06 优质条款：国有控股
    quality = (ntype == '国有控股')
    if quality:
        # NR-06: 国内客户可放宽至月结45天，预付20%；须总经理审批
        eff_term = 45 if ccy == 'CNY' else min(apply_term, 45)
        prepay_rate = PREPAY_QUALITY
        approver = '总经理审批'
    else:
        prepay_rate = PREPAY_STD
        approver = '销售总监审批' if to_usd(cap, ccy) <= APPROVAL_EQUIV else '财务总监审批'
    # NR-04: 预付金额=首笔意向订单额×预付比例
    prepay_amt = round(FIRST_ORDER[code] * prepay_rate, 2)
    # NR-05 观察名单：外部查验有不良记录
    observe = '是' if (chk[2] != '无' or chk[3] != '无' or chk[5] == 'C') else '否'
    return dict(code=code, name=name, ccy=ccy, apply_limit=apply_limit,
                apply_term=apply_term, expect=expect, years=years, ntype=ntype,
                result='批准', reject='', credit_limit=cap, eff_term=eff_term,
                prepay=prepay_amt, prepay_rate=prepay_rate, observe=observe,
                approver=approver, quality=quality, chk=chk,
                full=(cap == apply_limit))

RESULTS = {a[0]: judge(a[0]) for a in APPS}
for r in RESULTS.values():
    print(r['code'], r['result'], '额度', r['credit_limit'], '账期', r['eff_term'],
          '预付', r['prepay'], '观察', r['observe'], '审批', r['approver'], r.get('reject',''))

summary = dict(
    total=len(APPS),
    approved=sum(1 for r in RESULTS.values() if r['result'] == '批准'),
    rejected=sum(1 for r in RESULTS.values() if r['result'] == '拒绝'),
    quality=sum(1 for r in RESULTS.values() if r.get('quality')),
    observe=sum(1 for r in RESULTS.values() if r['observe'] == '是'),
)
print('summary:', summary)

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

# ---------- 附件01 授信申请清单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '授信申请清单'
hdr = ['申请编号', '客户名称', '国家/地区', '申请币种', '联系人', '申请授信额度(原币)',
       '申请账期(天)', '预计年采购额(原币)', '成立年限(年)', '企业性质', '申请日期', '推荐渠道']
data = [[a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9], a[10], a[11]] for a in APPS]
style_sheet(ws, hdr, data, [10, 26, 10, 10, 12, 18, 12, 20, 12, 10, 12, 14],
 '棉朵BloomBaby · 财务法务部 · 附件01 新客户授信申请清单（受理截止2025-12-10）',
 notes=['口径说明：①申请授信额度为客户申请的首年赊销额度上限（原币）；②预计年采购额为客户承诺的首年采购计划额（税前、FOB/批发口径），用于额度上限测算；③申请账期为客户希望的结算账期（海外=Net天数，国内=月结天数）；④成立年限与企业性质以营业执照为准；⑤申请材料齐全性已由销售运营中心初审确认，本表不含材料清单。'])
wb.save(os.path.join(ATT, '附件01_授信申请清单.xlsx'))

# ---------- 附件02 外部资质查验结果 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资质查验'
hdr = ['申请编号', '客户名称', '营业执照状态', '经营范围覆盖母婴', '失信被执行记录',
       '涉诉记录', '经营异常记录', '行业评级', '查验机构', '查验日期', '查验备注']
data = [[code, next(a[1] for a in APPS if a[0] == code)] + list(CHECK[code]) for code in [a[0] for a in APPS]]
style_sheet(ws, hdr, data, [10, 24, 10, 18, 30, 32, 30, 10, 18, 12, 44],
 '棉朵BloomBaby · 附件02 外部资质查验结果（信用专员委托第三方查验，2025-12-08~12）',
 notes=['口径说明：①查验范围：营业执照状态、经营范围、失信被执行人、涉诉、经营异常、行业评级；②"已了结/已执行完毕/已移出"不视为未了结风险，但列入首年观察名单（NR-05）；③行业评级为第三方机构综合评级（A优/B良/C中）；④查验结果为准入核查唯一外部证据来源，申请人自述不作为依据。'])
wb.save(os.path.join(ATT, '附件02_外部资质查验结果.xlsx'))

# ---------- 附件03 授信政策与准入规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '准入规则'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
 ['NR-01', '资质否决底线', '同时满足以下全部条件方可进入授信评审：①营业执照有效且经营范围覆盖母婴用品/日用百货/玩具零售或分销；②企业成立≥2年；③无法人失信被执行人未了结记录、无未了结重大行政处罚、无未了结重大涉诉。任一不满足→直接拒绝，不进入额度测算。'],
 ['NR-02', '首年授信额度上限', '授信额度 = min(申请授信额度, 预计年采购额×50%)。即首年授信额度不得超过预计年采购额的一半，也不得超过客户申请额。批准额度可以低于申请额度（限额批准）。'],
 ['NR-03', '新客账期上限', '首年账期上限=Net30（海外）/月结30天（国内）。申请账期超过上限的，按上限执行；申请账期低于上限的，按申请账期执行。'],
 ['NR-04', '新客预付比例', '首笔订单预付比例=30%；客户连续3笔按期回款后可降至20%，连续6笔后可申请免预付；首年内不执行免预付条款。预付比例按批准授信额度计（首笔订单金额×比例）。'],
 ['NR-05', '风险观察名单', '外部查验存在以下任一记录的客户列入首年观察名单：失信被执行（已了结）、涉诉（已了结）、经营异常（已移出）、行业评级C。观察名单客户预付降档条件从严（连续3笔→6笔）。'],
 ['NR-06', '优质客户条款', '央企/国资控股背景客户可申请优质条款：国内客户账期放宽至月结45天（海外Net45天）、首年预付比例20%；须总经理审批，不与NR-03上限冲突时从其优质条款。非国资客户不适用。'],
 ['NR-07', '审批权限', '授信额度折USD等值≤100,000→销售总监审批；>100,000→财务总监审批；优质条款（NR-06）→总经理审批；拒绝类→风控委员会备案。折算汇率见本附件"汇率折算表"。'],
 ['NR-08', '核查口径', '①各客户币种独立核算，额度比较不跨币种；②基准日=2025-12-15；③预计年采购额与申请额度均为原币口径；④本政策为新客户首年授信准入规则，存量客户年度复核按年度信用评审流程执行。'],
]
style_sheet(ws, hdr, rules, [10, 20, 100],
 '棉朵BloomBaby · 财务法务部 · 附件03 新客户授信准入规则（NR-01~08，2026版）',
 notes=['口径说明：①NR-01为否决项，先于额度测算执行；②NR-02~04为批准参数，NR-05~07为附加条件与审批；③规则冲突时按编号顺序从严执行（先否决→再限额→再附加条件）。'])
ws2 = wb.create_sheet('汇率折算表')
hdr2 = ['币种', '对CNY汇率', '对USD折算系数', '适用说明']
data2 = [
 ['USD', '7.10', '1.0000', '美元结算'],
 ['EUR', '7.80', '1.0986', '欧元区结算'],
 ['GBP', '9.35', '1.3169', '英国站结算'],
 ['MXN', '0.41', '0.0577', '墨西哥站结算'],
 ['CNY', '1.00', '0.1408', '境内结算'],
 ['AUD', '4.70', '0.6620', '=4.70/7.10，大洋洲站结算'],
]
style_sheet(ws2, hdr2, data2, [10, 14, 16, 40],
 '棉朵BloomBaby · 附件03 汇率折算表（2025-11均值，公司财务确认）',
 notes=['口径说明：汇率为2025年11月平均值；审批权限折算与汇总统计统一使用本表。'])
ws3 = wb.create_sheet('判定矩阵速查')
hdr3 = ['步骤', '判定内容', '规则', '输出']
data3 = [
 ['1', '资质否决', 'NR-01：执照有效+经营范围覆盖+成立≥2年+无未了结失信/涉诉/处罚', '通过→进入额度测算；任一不满足→拒绝'],
 ['2', '授信额度', 'NR-02：min(申请额度, 预计年采购额×50%)', '批准授信额度（可低于申请额）'],
 ['3', '账期', 'NR-03：min(申请账期, Net30/月结30)；NR-06优质条款可放宽至月结45/Net45', '执行账期'],
 ['4', '预付比例', 'NR-04：30%；NR-06优质条款20%', '首笔订单预付比例'],
 ['5', '观察名单', 'NR-05：失信/涉诉/经营异常已了结或行业评级C', '列入/不列入首年观察名单'],
 ['6', '审批层级', 'NR-07：≤USD10万等值销售总监/>10万财务总监/优质条款总经理/拒绝风控委员会', '审批人'],
]
style_sheet(ws3, hdr3, data3, [6, 18, 66, 40],
 '棉朵BloomBaby · 附件03 准入判定矩阵速查（NR-01~08汇总）',
 notes=['口径说明：本表为规则速查，与规则正文冲突时以规则正文为准。'])
wb.save(os.path.join(ATT, '附件03_授信政策与准入规则.xlsx'))

# ---------- 附件04 推荐与首批意向 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '推荐与意向'
hdr = ['申请编号', '推荐渠道', '渠道负责人', '首批意向订单(原币)', '意向品类', '预计首单日期', '备注']
data = [
 ['N01', '北美渠道拓展', 'Lily Chen', '45,000 USD', '纸尿裤NB+婴儿车BB-1000', '2026-01-15', '首批以纸尿裤引流，婴儿车为利润款'],
 ['N02', '欧洲渠道拓展', 'Sophie Li', '30,000 EUR', '婴儿车BB-1000+床品BS-4P', '2026-01-20', '意大利中北部5家门店试销'],
 ['N03', '墨西哥站拓展', 'Carlos Wu', '150,000 MXN', '纸尿裤NB系列+湿巾FW-80', '2026-01-18', '墨西哥北部连锁，西语市场'],
 ['N04', '国内经销拓展', '王芳', '200,000 CNY', '全品类年货节组合', '2026-01-10', '华南8家门店，年货节首发'],
 ['N05', '欧洲渠道拓展', 'Sophie Li', '18,000 EUR', '辅食机FM-02+吸管杯SC-250', '2026-02-01', '纯线上B2B，开学季备货'],
 ['N06', '大洋洲拓展', 'Anna Liu', '60,000 AUD', '婴儿车BB-1000+睡袋SW-01', '2026-01-25', '澳洲东部3家独立母婴店'],
 ['N07', '国内经销拓展', '李强', '150,000 CNY', '纸尿裤NB系列+床品BS-4P', '2026-01-12', '国企背景，集团采购框架'],
 ['N08', '北美渠道拓展', 'Lily Chen', '40,000 USD', '奶瓶BF-150+湿巾FW-80', '2026-01-22', '成立时间短，建议观察'],
 ['N09', '国内经销拓展', '王芳', '80,000 CNY', '服装类产品', '2026-01-28', '申请类目与经营范围不符'],
]
style_sheet(ws, hdr, data, [10, 14, 12, 18, 30, 12, 40],
 '棉朵BloomBaby · 附件04 新客户推荐与首批意向订单（销售运营中心2025-12-06版）',
 notes=['口径说明：①首批意向订单为客户计划首笔订单金额（原币），不计入授信额度测算，仅作商务参考；②意向品类为客户计划主推SKU族；③N08/N09已标注风险提示，供核查参考。'])
wb.save(os.path.join(ATT, '附件04_推荐与首批意向.xlsx'))

# ---------- 附件05 审批流程与材料清单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批流程'
hdr = ['步骤', '工作内容', '责任人', '时限', '输出物']
data = [
 [1, '接收授信申请并初审材料完整性', '销售运营中心', '申请后2个工作日', '《授信申请受理单》'],
 [2, '委托第三方外部资质查验（执照/失信/涉诉/经营异常）', '信用专员', '受理后3个工作日', '《外部资质查验报告》（附件02）'],
 [3, '按NR-01执行资质否决；通过者按NR-02~04测算额度/账期/预付', '信用专员', '查验后1个工作日', '《授信测算底稿》'],
 [4, '按NR-05判定观察名单；按NR-06判定优质条款适用性', '信用专员', '测算同步', '《观察名单判定表》'],
 [5, '按NR-07确定审批层级并提交审批', '信用专员→审批人', '测算后1个工作日', '《授信审批单》'],
 [6, '审批结果回写客户档案，签订授信协议/补充协议', '财务法务部', '审批后3个工作日', '《授信协议》'],
 [7, '首笔订单按预付比例收款后放行发货', '财务+仓储', '订单创建时', '发货放行单'],
]
style_sheet(ws, hdr, data, [6, 46, 18, 16, 30],
 '棉朵BloomBaby · 附件05 新客户授信审批流程（SOP-CREDIT-NEW-2026）',
 notes=['口径说明：①全流程时限自申请受理日起算，目标15个工作日内完成；②NR-01否决项在第3步前置执行；③审批通过后授信额度自授信协议生效日起算，首年有效期12个月。'])
ws2 = wb.create_sheet('申报材料清单')
hdr2 = ['编号', '材料名称', '对应规则', '提交形式']
data2 = [
 ['D1', '营业执照副本（加盖公章）', 'NR-01', '纸质+扫描件'],
 ['D2', '法人身份证明及授权委托书', 'NR-01', '扫描件'],
 ['D3', '近3年审计报告或完税证明', 'NR-02佐证', '扫描件'],
 ['D4', '企业征信授权书（外部查验用）', 'NR-01/NR-05', '原件'],
 ['D5', '首批采购意向书（盖章）', 'NR-02', '扫描件'],
 ['D6', '银行开户许可证/对公账户证明', '回款核验', '扫描件'],
 ['D7', '行业经营许可（如食品/母婴相关）', 'NR-01', '扫描件'],
 ['D8', '企业简介与门店/渠道证明', 'NR-02/NR-06', '扫描件'],
]
style_sheet(ws2, hdr2, data2, [8, 36, 16, 16],
 '棉朵BloomBaby · 新客户授信申报材料清单（D1~D8）',
 notes=['口径说明：材料缺项视为申请不完整，补正期限5个工作日；D4征信授权书为外部查验必要授权。'])
wb.save(os.path.join(ATT, '附件05_审批流程与材料清单.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 审批结论汇总
ws = wb.active; ws.title = '审批结论汇总'
hdr = ['审批结论', '客户数', '判定口径', '授信额度规则', '账期规则', '预付比例', '审批层级']
data = [
 ['批准（含限额）', summary['approved'] - summary['quality'], 'NR-01资质核验通过+NR-02~04参数测算', 'min(申请额度,预计年采购额×50%)', 'min(申请账期,Net30/月结30)', '首笔订单30%', '按NR-07权限'],
 ['批准（优质条款）', summary['quality'], '国资控股背景+NR-06优质条款', '同上', '月结45天/Net45', '首笔订单20%', '总经理审批'],
 ['拒绝', summary['rejected'], 'NR-01资质否决底线任一不满足', '—', '—', '—', '风控委员会备案'],
 ['合计', summary['total'], '—', '—', '—', '—', '—'],
]
style_sheet(ws, hdr, data, [20, 10, 44, 34, 30, 18, 18],
 '棉朵BloomBaby · 新客户授信准入审批建议表（基准日2025-12-15）',
 notes=[f'核查口径：NR-01~08（附件03）；申请{summary["total"]}家；批准{summary["approved"]}家（其中优质条款{summary["quality"]}家）、拒绝{summary["rejected"]}家；观察名单{summary["observe"]}家。'])
# Sheet2 逐户审批明细
ws2 = wb.create_sheet('逐户审批明细')
hdr2 = ['申请编号', '客户名称', '币种', '申请额度', '预计年采购额', '批准授信额度', '申请账期', '执行账期',
        '首笔预付比例', '预付金额(首笔)', '观察名单', '审批层级', '审批结论', '拒绝/附加原因']
data2 = []
for a in APPS:
    code = a[0]; r = RESULTS[code]
    if r['result'] == '拒绝':
        data2.append([code, r['name'], r['ccy'], r['apply_limit'], r['expect'], 0, r['apply_term'], 0,
                      '—', 0, '—', r['approver'], '拒绝', r['reject']])
    else:
        fo = FIRST_ORDER[code]
        prepay_amt = r['prepay']
        note = '优质条款(NR-06)：国资控股，账期放宽+预付20%' if r['quality'] else ''
        if r['observe'] == '是' and not r['quality']:
            note = (note + '；' if note else '') + '观察名单(NR-05)：外部查验有不良记录'
        if not r.get('full', False) and r['result'] == '批准':
            note = (note + '；' if note else '') + f'限额批准：申请{r["apply_limit"]:,.0f}→批准{r["credit_limit"]:,.0f}'
        data2.append([code, r['name'], r['ccy'], r['apply_limit'], r['expect'], r['credit_limit'],
                      r['apply_term'], r['eff_term'], f'{PREPAY_QUALITY*100:.0f}%' if r['quality'] else f'{PREPAY_STD*100:.0f}%',
                      prepay_amt, r['observe'], r['approver'], '批准', note or '—'])
style_sheet(ws2, hdr2, data2, [10, 24, 8, 14, 16, 16, 10, 10, 14, 14, 10, 16, 10, 52],
 '棉朵BloomBaby · 逐户审批明细（金额为原币；预付金额=首笔意向订单×预付比例）',
 notes=['口径说明：①批准授信额度=min(申请额度,预计年采购额×50%)（NR-02）；②执行账期=min(申请账期,30)（NR-03），优质条款可放宽至45（NR-06）；③首笔预付比例30%（NR-04），优质条款20%；④预付金额=首笔意向订单额（附件04）×预付比例，仅供参考非授信额度；⑤观察名单=NR-05外部查验不良记录。'])
# Sheet3 分币种汇总
ws3 = wb.create_sheet('分币种汇总')
hdr3 = ['币种', '申请户数', '批准户数', '批准授信额度合计', '拒绝户数', '折算USD(万美元)']
data3 = []
for ccy in ['USD', 'EUR', 'MXN', 'CNY', 'AUD']:
    rs = [r for r in RESULTS.values() if r['ccy'] == ccy]
    appr = [r for r in rs if r['result'] == '批准']
    lim = sum(r['credit_limit'] for r in appr)
    data3.append([ccy, len(rs), len(appr), lim, len(rs) - len(appr), round(to_usd(lim, ccy)/10000, 2)])
data3.append(['合计', 9, summary['approved'], '—', summary['rejected'],
              round(sum(to_usd(r['credit_limit'], r['ccy']) for r in RESULTS.values() if r['result']=='批准')/10000, 2)])
style_sheet(ws3, hdr3, data3, [8, 10, 10, 20, 10, 18],
 '棉朵BloomBaby · 分币种汇总（金额为原币；折算列为批准授信额度）',
 notes=['口径说明：分币种核算不跨币种加总；折算汇率见附件03汇率折算表；合计行折算列为全部批准授信额度折USD。'])
# Sheet4 规则与口径说明
ws4 = wb.create_sheet('规则与口径说明')
hdr4 = ['项目', '说明']
data4 = [
 ['核查基准日', '2025-12-15；外部查验数据截至2025-12-12'],
 ['核查范围', '9家新客户授信申请（附件01）；首年授信准入（NR-01~08）'],
 ['否决规则', 'NR-01：执照有效+经营范围覆盖+成立≥2年+无未了结失信/涉诉/处罚，任一不满足即拒绝'],
 ['额度规则', 'NR-02：min(申请额度,预计年采购额×50%)；批准额度可低于申请额（限额批准）'],
 ['账期/预付', 'NR-03账期≤Net30/月结30；NR-04首笔预付30%；NR-06优质条款账期45天+预付20%'],
 ['观察名单', 'NR-05：失信/涉诉/经营异常已了结或行业评级C→列入首年观察名单'],
 ['审批权限', 'NR-07：≤USD10万等值销售总监/>10万财务总监/优质条款总经理/拒绝风控委员会'],
 ['数据局限', '①预计年采购额为客户承诺口径，实际采购可能偏差；②外部查验为第三方快照，授信期内须定期复评；③首笔预付金额按意向订单估算，实际以PO为准'],
]
style_sheet(ws4, hdr4, data4, [16, 100],
 '棉朵BloomBaby · 准入核查规则与口径说明',
 notes=['本页为报告口径声明，供审计与复核引用。'])
wb.save(os.path.join(DEL, '新客户授信准入审批建议表.xlsx'))

# ---------- derived.json ----------
derived = dict(
    applicants=[dict(code=a[0], name=a[1], country=a[2], ccy=a[3], contact=a[4],
                     apply_limit=a[5], apply_term=a[6], expect=a[7], years=a[8],
                     ntype=a[9], apply_date=a[10], channel=a[11]) for a in APPS],
    checks={k: dict(lic=v[0], scope=v[1], dishonest=v[2], lawsuit=v[3], abnormal=v[4],
                    rating=v[5], agency=v[6], date=v[7], note=v[8]) for k, v in CHECK.items()},
    results=[{k: (round(v, 2) if isinstance(v, float) else v) for k, v in r.items() if k != 'chk'}
             for r in (RESULTS[a[0]] for a in APPS)],
    rules=dict(new_credit_ratio=NEW_CREDIT_RATIO, term_cap=TERM_CAP_DAYS,
               prepay_std=PREPAY_STD, prepay_quality=PREPAY_QUALITY,
               approval_equiv=APPROVAL_EQUIV, min_years=MIN_YEARS, fx=FX),
    first_order=FIRST_ORDER,
    summary=summary,
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
