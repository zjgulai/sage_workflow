#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037534777757481 销售订单与回款工作流 > 检查客户信用额度（P1，meta_hit=true）
场景：棉朵BloomBaby 跨境业务部 2026 年跨境分销客户授信核定
  （东南亚/欧美分销商 8 家，基准日 2026-01-20，币种 USD/EUR/THB/MYR）。
  与同 s3 姊妹题差异：T1 新客国内准入（人民币/国内资质查验）、
  T4 KA 经销商额度复核（存量客户历史回款修正）；本文为「跨境外币口径」——
  海外注册文件+信用报告+信用保险保单三要素核验、外币账期核定、
  信用保险覆盖率折算、未承保敞口约束、多币种额度折算核定（汇率波动缓冲）。
规则 XB-01~XB-08（附件03）：
  XB-01 跨境资质否决底线（注册文件/经营范围/成立≥2年/信用报告无未了结重大不良/保单有效承保）
  XB-02 授信额度上限 = min(申请额度, 预计年采购额×50%)
  XB-03 信用保险覆盖率折算与条款分档（承保额度=min(L0×覆盖率,保额上限)；
        实际覆盖率≥80%优质/60~80%标准/<60%从严，分档按测算口径判定）
  XB-04 未承保敞口约束（敞口折缓冲USD等值≤50,000，超限限额）
  XB-05 外币账期与预付核定（账期≤档位上限 Net75/60/45；预付=首笔意向×档位比例）
  XB-06 汇率波动缓冲折算（审批/汇总用缓冲USD等值，非USD×0.95）
  XB-07 审批权限（优质→总经理；从严/限额→风控委员会；标准→金额分档；拒绝→备案）
  XB-08 核查口径（币种独立/基准日/汇率快照/保单快照/首年12个月）
输入：附件01跨境授信申请清单、附件02跨境资质与外部查验结果、
  附件03跨境授信政策与准入规则、附件04推荐与首批意向、附件05跨境授信审批流程与材料清单。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本按规则实际计算，保证可复算。
"""
import json, os, sys
from collections import Counter

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037534777757481")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

BASE_DATE = '2026-01-20'          # 授信核定基准日
FX_DATE = '2025-12'               # 汇率取值月份
CREDIT_RATIO = 0.50               # XB-02 预计年采购额×50%
EXPOSURE_CAP_USD = 50000          # XB-04 未承保敞口上限（缓冲USD等值）
FX_BUFFER = 0.95                  # XB-06 非USD币种缓冲系数（不利变动5%）
APPROVAL_EQUIV = 100000           # XB-07 标准条款审批分档（缓冲USD等值）
MIN_LIMIT_LOCAL = 10000           # XB-04 限额后下限（原币）
TIER_QUALITY, TIER_STD, TIER_STRICT = '优质跨境条款', '标准条款', '从严条款'
COVER_QUALITY, COVER_STD = 0.80, 0.60   # XB-03 覆盖率分档阈值
TERM_CAP = {'优质跨境条款': 75, '标准条款': 60, '从严条款': 45}   # XB-03/XB-05 账期上限(Net天)
PREPAY_RATE = {'优质跨境条款': 0.15, '标准条款': 0.20, '从严条款': 0.30}

# 汇率表：对CNY汇率（1单位外币=CNY数），2025-12均值，公司财务确认
FX = {'USD': 7.10, 'EUR': 7.80, 'THB': 0.20, 'MYR': 1.55}

def to_usd(amount, ccy):
    """XB-06 缓冲USD等值：非USD币种按不利变动5%保守折算。"""
    buf = FX_BUFFER if ccy != 'USD' else 1.0
    return amount * FX[ccy] / FX['USD'] * buf

# ============ 附件01 数据源：跨境授信申请清单 ============
# (编号, 客户名称, 国家, 币种, 联系人, 申请授信额度, 申请账期(天), 预计年采购额, 成立年限, 企业性质, 申请日期, 推荐渠道)
APPS = [
 ('X01', 'MapleMart US 北美分销',      '美国',       'USD', 'Michael Tran',   200000,   60,  450000, 5.0, '民营连锁',   '2025-12-22', '北美跨境分销'),
 ('X02', 'EuroKids Deutschland GmbH',  '德国',       'EUR', 'Stefan Braun',   150000,   75,  320000, 6.0, '民营分销',   '2025-12-23', '欧洲跨境分销'),
 ('X03', 'SiamTots Thailand Co., Ltd.','泰国',       'THB', 'Nattaya Chai',  6000000,   90, 7000000, 4.0, '民营分销',   '2025-12-24', '东南亚跨境分销'),
 ('X04', 'MegaTots Malaysia Sdn Bhd',  '马来西亚',   'MYR', 'Ahmad Faizal',   350000,   60,  800000, 5.0, '民营分销',   '2025-12-26', '东南亚跨境分销'),
 ('X05', 'BabyRoute Distribution Inc.','美国',       'USD', 'Jessica Wu',     200000,   60,  500000, 3.0, '民营电商',   '2025-12-28', '北美跨境分销'),
 ('X06', 'PetitBebe France SAS',       '法国',       'EUR', 'Camille Laurent',180000,   60,  400000, 8.0, '民营分销',   '2025-12-29', '欧洲跨境分销'),
 ('X07', 'LittleOnes Bangkok Co., Ltd.','泰国',      'THB', 'Somchai Prai', 12000000,  75, 20000000, 7.0, '民营连锁',   '2026-01-05', '东南亚跨境分销'),
 ('X08', 'NurtureMY Sdn Bhd',          '马来西亚',   'MYR', 'Daniel Lim',     300000,   60,  600000, 5.0, '民营贸易',   '2026-01-08', '东南亚跨境分销'),
]

# ============ 附件02 数据源：跨境资质与外部查验结果 ============
# (注册文件, 经营范围覆盖母婴, 成立年限, 信用报告结论, 信用报告不良明细,
#  保单状态, 覆盖率, 保额上限, 等待期天, 免赔额%, 国家风险, 查验机构, 查验日期, 备注)
CHECK = {
 'X01': ('有效', '是', 5.0, '干净', '—',
         '有效', 0.90, 250000, 60, 5, 'A', '挚信征信+D&B+Euler Hermes', '2026-01-12',
         '北美母婴连锁分销商，12家门店，D&B PAYDEX 78'),
 'X02': ('有效', '是', 6.0, '干净', '—',
         '有效', 0.75, 200000, 60, 5, 'B', '挚信征信+Creditsafe+Atradius', '2026-01-13',
         '德国中部母婴批发，服务奥地利/瑞士下游'),
 'X03': ('有效', '是', 4.0, '基本良好', '2023年货款合同纠纷仲裁已和解（已了结1条）',
         '有效', 0.60, 2000000, 90, 10, 'C', '挚信征信+泰国DBD+Euler Hermes', '2026-01-14',
         '曼谷华人分销商，泰国中部3省覆盖'),
 'X04': ('有效', '是', 5.0, '干净', '—',
         '有效', 0.75, 400000, 60, 5, 'B', '挚信征信+Malaysia SSM+Atradius', '2026-01-15',
         '吉隆坡母婴连锁，6家门店'),
 'X05': ('有效', '是', 3.0, '干净', '—',
         '有效', 0.60, 100000, 90, 10, 'C', '挚信征信+D&B+Euler Hermes', '2026-01-16',
         '美国线上母婴分销，成立刚满3年'),
 'X06': ('有效', '是', 8.0, '干净', '—',
         '已过期', None, None, None, None, 'B', '挚信征信+Infogreffe+Atradius', '2026-01-16',
         '信用保险保单2025-12-31到期未续保，保单状态=已过期'),
 'X07': ('有效', '是', 7.0, '良好', '2022年货款纠纷仲裁已和解（已了结1条）',
         '有效', 0.85, 9000000, 60, 5, 'B', '挚信征信+泰国DBD+Euler Hermes', '2026-01-17',
         '曼谷大型母婴连锁，18家门店+电商'),
 'X08': ('有效', '是', 5.0, '重大不良', '2025-10法院裁定破产清算（未了结）',
         '有效', 0.80, 500000, 60, 5, 'C', '挚信征信+Malaysia SSM+Atradius', '2026-01-17',
         '信用报告显示未了结破产清算程序'),
}

# ============ 附件04 数据源：首批意向订单（预付基数） ============
FIRST_ORDER = {'X01': 70000, 'X02': 50000, 'X03': 3000000, 'X04': 120000,
               'X05': 80000, 'X06': 60000, 'X07': 4000000, 'X08': 100000}
FIRST_CHANNEL = {'X01': '北美跨境分销', 'X02': '欧洲跨境分销', 'X03': '东南亚跨境分销',
                 'X04': '东南亚跨境分销', 'X05': '北美跨境分销', 'X06': '欧洲跨境分销',
                 'X07': '东南亚跨境分销', 'X08': '东南亚跨境分销'}
FIRST_OWNER = {'X01': 'Lily Chen', 'X02': 'Sophie Li', 'X03': 'Nattaya Chai',
               'X04': 'Ahmad Faizal', 'X05': 'Jessica Wu', 'X06': 'Camille Laurent',
               'X07': 'Somchai Prai', 'X08': 'Daniel Lim'}
FIRST_CAT = {'X01': '纸尿裤NB系列+婴儿车BB-1000', 'X02': '奶粉NF-2+床品BS-4P',
             'X03': '纸尿裤NB系列+湿巾FW-80', 'X04': '辅食机FM-02+吸管杯SC-250',
             'X05': '纸尿裤NB系列+奶瓶BF-150', 'X06': '全品类试销组合',
             'X07': '纸尿裤NB系列+床品BS-4P', 'X08': '洗护BS-300+玩具SW-60'}
FIRST_DATE = {'X01': '2026-02-10', 'X02': '2026-02-15', 'X03': '2026-02-12',
              'X04': '2026-02-18', 'X05': '2026-02-20', 'X06': '2026-02-25',
              'X07': '2026-02-08', 'X08': '2026-03-01'}

# ============ XB-01~XB-08 规则引擎 ============
def judge(code):
    a = next(x for x in APPS if x[0] == code)
    chk = CHECK[code]
    name, ccy = a[1], a[3]
    apply_limit, apply_term, expect = a[5], a[6], a[7]
    years = chk[2]
    reg, scope, report, bad, pol_status = chk[0], chk[1], chk[3], chk[4], chk[5]
    p, P = chk[6], chk[7]

    # ---- XB-01 资质否决底线 ----
    rejects = []
    if not reg.startswith('有效'):
        rejects.append('海外注册文件无效')
    if scope != '是':
        rejects.append('经营范围不覆盖母婴/婴童用品/日用百货/玩具批发零售或分销')
    if years < 2.0:
        rejects.append(f'成立年限{years}年<2年')
    if '未了结' in str(bad) or '破产' in str(bad) or '清算' in str(bad) or '重组' in str(bad):
        rejects.append('信用报告存在未了结破产/清算/重组/重大不良')
    if not str(pol_status).startswith('有效'):
        rejects.append('信用保险承保无效（保单非有效状态或客户/国家不在承保范围）')
    if rejects:
        return dict(code=code, name=name, ccy=ccy, country=a[2], contact=a[4],
                    apply_limit=apply_limit, apply_term=apply_term, expect=expect,
                    years=years, ntype=a[9], apply_date=a[10], channel=a[11],
                    result='拒绝', reject='；'.join(rejects),
                    l0=0, cover_rate=0, insured_amt=0, uncovered=0,
                    tier=None, approved=0, eff_term=0, prepay_rate=0, prepay_amt=0,
                    observe='—', approver='风控委员会备案', limited=False,
                    exposure_usd=0, chk=chk)

    # ---- XB-02 授信额度上限 ----
    l0 = min(apply_limit, expect * CREDIT_RATIO)

    # ---- XB-03 信用保险覆盖率折算与条款分档（按测算口径判定） ----
    insured0 = min(l0 * p, P)               # 承保额度（测算口径）
    cover0 = insured0 / l0 if l0 else 0
    if cover0 >= COVER_QUALITY:
        tier = TIER_QUALITY
    elif cover0 >= COVER_STD:
        tier = TIER_STD
    else:
        tier = TIER_STRICT

    # ---- XB-04 未承保敞口约束 ----
    uncovered0 = l0 - insured0
    approved = l0
    limited = False
    if to_usd(uncovered0, ccy) > EXPOSURE_CAP_USD:
        # 求最大 L 使 E(L)=L-min(L*p,P) ≤ E_cap_local
        buf = FX_BUFFER if ccy != 'USD' else 1.0
        e_cap_local = EXPOSURE_CAP_USD * FX['USD'] / (FX[ccy] * buf)
        e_kink = P * (1 - p) / p            # kink点L=P/p处的敞口
        if e_cap_local <= e_kink:
            l_limit = e_cap_local / (1 - p)
        else:
            l_limit = e_cap_local + P
        approved = min(l0, l_limit)
        limited = approved < l0
        if approved < MIN_LIMIT_LOCAL:
            return dict(code=code, name=name, ccy=ccy, country=a[2], contact=a[4],
                        apply_limit=apply_limit, apply_term=apply_term, expect=expect,
                        years=years, ntype=a[9], apply_date=a[10], channel=a[11],
                        result='拒绝', reject='未承保敞口约束下批准额度低于下限',
                        l0=l0, cover_rate=cover0, insured_amt=insured0, uncovered=uncovered0,
                        tier=tier, approved=0, eff_term=0, prepay_rate=0, prepay_amt=0,
                        observe='—', approver='风控委员会备案', limited=False,
                        exposure_usd=0, chk=chk)

    # ---- XB-05 账期与预付核定（按批准额度口径重算承保/敞口） ----
    insured = min(approved * p, P)
    uncovered = approved - insured
    cover = insured / approved if approved else 0
    eff_term = min(apply_term, TERM_CAP[tier])
    prepay_rate = PREPAY_RATE[tier]
    prepay_amt = round(FIRST_ORDER[code] * prepay_rate, 2)

    # ---- XB-03 观察名单 + XB-07 审批权限 ----
    observe = '是' if (tier == TIER_STRICT or '已了结' in str(bad)) else '否'
    if tier == TIER_QUALITY:
        approver = '总经理审批'
    elif tier == TIER_STRICT or limited:
        approver = '风控委员会审批'
    else:
        approver = '海外业务总监审批' if to_usd(approved, ccy) <= APPROVAL_EQUIV else '财务总监审批'

    return dict(code=code, name=name, ccy=ccy, country=a[2], contact=a[4],
                apply_limit=apply_limit, apply_term=apply_term, expect=expect,
                years=years, ntype=a[9], apply_date=a[10], channel=a[11],
                result='批准', reject='', l0=l0, cover_rate=cover0,
                insured_amt=insured, uncovered=uncovered, cover=cover,
                tier=tier, approved=approved, eff_term=eff_term,
                prepay_rate=prepay_rate, prepay_amt=prepay_amt,
                observe=observe, approver=approver, limited=limited,
                exposure_usd=to_usd(approved, ccy), chk=chk)

RESULTS = {a[0]: judge(a[0]) for a in APPS}
for r in RESULTS.values():
    print(r['code'], r['result'], 'L0', r['l0'], '承保', r.get('insured_amt'),
          '覆盖', f"{r.get('cover',0)*100:.1f}%" if r['result']=='批准' else '-',
          '档', r.get('tier'), '批准', r['approved'], '账期', r['eff_term'],
          '预付', r['prepay_amt'], '敞口USD', round(r['exposure_usd']),
          '观察', r['observe'], '审批', r['approver'], r.get('reject', ''))

summary = dict(
    total=len(APPS),
    approved=sum(1 for r in RESULTS.values() if r['result'] == '批准'),
    rejected=sum(1 for r in RESULTS.values() if r['result'] == '拒绝'),
    quality=sum(1 for r in RESULTS.values() if r.get('tier') == TIER_QUALITY),
    standard=sum(1 for r in RESULTS.values() if r.get('tier') == TIER_STD),
    strict=sum(1 for r in RESULTS.values() if r.get('tier') == TIER_STRICT),
    limited=sum(1 for r in RESULTS.values() if r.get('limited')),
    observe=sum(1 for r in RESULTS.values() if r['observe'] == '是'),
)
print('summary:', summary)

# ============ xlsx 样式 ============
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

# ---- 附件01 跨境分销授信申请清单 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '授信申请清单'
data = [[a[0], a[1], a[2], a[3], a[4], a[5], a[6], a[7], a[8], a[9], a[10], a[11]] for a in APPS]
sheet(ws, ['申请编号', '客户名称', '国家/地区', '申请币种', '联系人', '申请授信额度(原币)',
           '申请账期(天)', '预计年采购额(原币)', '成立年限(年)', '企业性质', '申请日期', '推荐渠道'],
      data, [10, 26, 10, 10, 14, 18, 12, 20, 12, 10, 12, 16],
      f'棉朵BloomBaby · 跨境业务部 · 附件01 跨境分销客户授信申请清单（受理截止2026-01-10，基准日{BASE_DATE}）',
      notes=['口径说明：①申请授信额度为客户申请的首年赊销额度上限（原币，USD/EUR/THB/MYR四币种独立核算）；②预计年采购额为客户承诺的首年采购计划额（税前、FOB/批发口径），用于XB-02额度上限测算；③申请账期为客户希望的结算账期（Net天数），外币账期核定上限按XB-03条款分档执行；④成立年限与企业性质以海外注册文件为准；⑤本表不含首批意向订单与外部查验结果，分别见附件04/附件02。'])
wb.save(os.path.join(ATT, '附件01_跨境分销授信申请清单.xlsx'))

# ---- 附件02 跨境资质与外部查验结果 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '资质与保单查验'
hdr = ['申请编号', '客户名称', '国家/地区', '海外注册文件状态', '经营范围覆盖母婴',
       '成立年限(年)', '信用报告结论', '信用报告不良记录明细', '信用保险保单状态',
       '保单覆盖率', '保单保额上限(原币)', '等待期(天)', '免赔额(%)', '国家风险等级',
       '查验机构', '查验日期', '查验备注']
data = []
for code in [a[0] for a in APPS]:
    c = CHECK[code]
    data.append([code, next(a[1] for a in APPS if a[0] == code), next(a[2] for a in APPS if a[0] == code)] + list(c))
sheet(ws, hdr, data, [10, 24, 10, 12, 14, 11, 12, 36, 12, 10, 15, 11, 10, 11, 24, 12, 40],
      f'棉朵BloomBaby · 附件02 跨境资质与外部查验结果（信用专员委托第三方查验，2026-01-12~17）',
      notes=['口径说明：①查验范围：海外注册文件、经营范围、信用报告、信用保险保单四要素；②信用报告"已了结"记录不构成XB-01否决，但列入首年观察名单（XB-03）；③保单覆盖率=保险公司对合格索赔的赔付比例，保额上限=单一买方赔付上限（原币），等待期=出险后免赔天数，免赔额=每次索赔自担比例；④国家风险等级为保险公司承保口径（A优/B良/C中）；⑤查验结果为跨境授信准入核查唯一外部证据来源，申请人自述不作为依据。'])
wb.save(os.path.join(ATT, '附件02_跨境资质与外部查验结果.xlsx'))

# ---- 附件03 跨境授信政策与准入规则 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '准入规则'
rules = [
 ['XB-01', '跨境资质否决底线', '同时满足以下全部条件方可进入授信评审：①海外注册文件有效（公司注册证书/营业执照状态=有效）；②经营范围覆盖母婴用品/婴童用品/日用百货/玩具批发零售或分销；③企业成立≥2年（按海外注册日期）；④信用报告无未了结破产/清算/重组/重大行政处罚/未了结重大诉讼（已了结记录不否决但列观察名单）；⑤信用保险承保有效（保单状态=有效且客户与进口国在承保范围）。任一不满足→直接拒绝，不进入额度测算。'],
 ['XB-02', '授信额度上限', '授信额度 = min(申请授信额度, 预计年采购额×50%)。即首年授信额度不得超过预计年采购额的一半，也不得超过客户申请额。批准额度可以低于申请额度（限额批准）。'],
 ['XB-03', '信用保险覆盖率折算与条款分档', '承保额度 = min(授信额度×保单覆盖率, 保单保额上限)；实际覆盖率 = 承保额度/授信额度（按XB-02测算额度口径判定，XB-04限额不改变分档）。分档：实际覆盖率≥80%→优质跨境条款（账期上限Net75、预付15%、总经理审批）；60%≤实际覆盖率<80%→标准条款（账期上限Net60、预付20%、按XB-07金额分档审批）；<60%→从严条款（账期上限Net45、预付30%、列入首年观察名单、风控委员会审批）。'],
 ['XB-04', '未承保敞口约束', '未承保敞口 = 授信额度 - 承保额度；敞口折缓冲USD等值（XB-06口径）≤50,000→按XB-02额度批准；>50,000→限额至使敞口等值=50,000（限额批准，条款分档仍按XB-02测算口径）；限额后批准额度<10,000原币→拒绝。'],
 ['XB-05', '外币账期与预付核定', '执行账期 = min(申请账期, 条款档位上限)；档位上限：优质Net75/标准Net60/从严Net45。首笔预付比例 = 条款档位预付比例（优质15%/标准20%/从严30%）；预付金额 = 首笔意向订单额（附件04）×预付比例。'],
 ['XB-06', '汇率波动缓冲折算', '审批权限与汇总统计统一折算USD等值；非USD币种（EUR/THB/MYR）按缓冲系数0.95保守折算（即期汇率不利变动5%计提）；USD不计缓冲。折算公式：缓冲USD等值 = 原币金额×对CNY汇率/7.10×(非USD?0.95:1.0)。'],
 ['XB-07', '审批权限', '优质跨境条款（XB-03）→总经理审批；从严条款或XB-04限额批准→风控委员会审批；标准条款→缓冲USD等值≤100,000→海外业务总监审批/>100,000→财务总监审批；拒绝类→风控委员会备案。'],
 ['XB-08', '核查口径', '①各客户币种独立核算，额度比较不跨币种直接加总；②基准日=2026-01-20；③汇率表=2025年12月平均值（公司财务确认）；④预计年采购额与申请额度均为原币承诺口径；⑤保单与外部查验为快照口径，授信期内保单到期须续保核验、外部查验每年复评；⑥本政策为跨境分销客户首年授信准入规则，存量客户年度复核按年度信用评审流程执行。'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], rules, [10, 22, 100],
      f'棉朵BloomBaby · 跨境业务部 · 附件03 跨境分销授信准入规则（XB-01~08，2026版，基准日{BASE_DATE}）',
      notes=['口径说明：①XB-01为否决项，先于额度测算执行；②XB-02~05为批准参数与折算，XB-06~07为折算口径与审批；③规则冲突时按编号顺序从严执行（先否决→再限额→再折算→再审批）；④条款分档按XB-02测算额度口径的实际覆盖率判定，XB-04限额仅约束批准额度不改变分档。'])
ws2 = wb.create_sheet('汇率折算表')
data2 = [
 ['USD', '7.10', '1.0000', '1.0000', '美元结算，不计缓冲'],
 ['EUR', '7.80', '1.0986', '1.0437', '欧元区分销，缓冲系数0.95'],
 ['THB', '0.20', '0.0282', '0.0268', '泰国分销，缓冲系数0.95'],
 ['MYR', '1.55', '0.2183', '0.2074', '马来西亚分销，缓冲系数0.95'],
]
sheet(ws2, ['币种', '对CNY汇率', '对USD折算系数', '缓冲后对USD系数', '适用说明'], data2,
      [8, 12, 14, 16, 40],
      f'棉朵BloomBaby · 附件03 汇率折算表（{FX_DATE}平均值，公司财务确认）',
      notes=['口径说明：①对CNY汇率=1单位外币折合人民币；②对USD折算系数=对CNY汇率/7.10；③缓冲后对USD系数=对USD系数×0.95（非USD币种，XB-06）；④审批权限与汇总统计统一使用缓冲后系数；⑤汇率为月均值快照，授信期内汇率波动风险由XB-06缓冲与XB-04敞口约束覆盖。'])
ws3 = wb.create_sheet('条款分档速查')
data3 = [
 ['优质跨境条款', '实际覆盖率≥80%', '账期上限Net75天', '预付15%', '总经理审批', '不列入观察名单（信用报告已了结记录除外）'],
 ['标准条款', '60%≤实际覆盖率<80%', '账期上限Net60天', '预付20%', '缓冲USD等值≤10万海外业务总监/>10万财务总监', '不列入观察名单（信用报告已了结记录除外）'],
 ['从严条款', '实际覆盖率<60%', '账期上限Net45天', '预付30%', '风控委员会审批', '列入首年观察名单'],
]
sheet(ws3, ['条款档位', '判定条件（XB-03）', '账期上限（XB-05）', '预付比例（XB-05）', '审批层级（XB-07）', '观察名单'], data3,
      [14, 26, 18, 12, 44, 34],
      '棉朵BloomBaby · 附件03 条款分档速查（XB-03/XB-05/XB-07汇总）',
      notes=['口径说明：①分档按XB-02测算额度口径的实际覆盖率判定，XB-04限额不改变分档；②观察名单另含信用报告已了结不良记录客户（XB-01④口径）；③本表与规则正文冲突时以规则正文为准。'])
ws4 = wb.create_sheet('判定矩阵速查')
data4 = [
 ['1', '资质否决', 'XB-01：注册文件有效+经营范围覆盖+成立≥2年+信用报告无未了结重大不良+保单有效承保', '通过→进入额度测算；任一不满足→拒绝'],
 ['2', '授信额度', 'XB-02：min(申请额度, 预计年采购额×50%)', '测算授信额度L0'],
 ['3', '保险折算与分档', 'XB-03：承保额度=min(L0×覆盖率,保额上限)；覆盖率≥80%优质/60~80%标准/<60%从严', '条款档位+承保/敞口金额'],
 ['4', '敞口约束', 'XB-04：未承保敞口折缓冲USD等值≤50,000', '通过→批准L0；超限→限额批准'],
 ['5', '账期预付', 'XB-05：账期=min(申请,档位上限Net75/60/45)；预付=首笔意向×档位比例', '执行账期+预付金额'],
 ['6', '审批权限', 'XB-07：优质→总经理/从严或限额→风控委员会/标准→金额分档/拒绝→备案', '审批人'],
]
sheet(ws4, ['步骤', '判定内容', '规则', '输出'], data4, [6, 18, 70, 40],
      '棉朵BloomBaby · 附件03 准入判定矩阵速查（XB-01~08汇总）',
      notes=['口径说明：本表为规则速查，与规则正文冲突时以规则正文为准。'])
wb.save(os.path.join(ATT, '附件03_跨境授信政策与准入规则.xlsx'))

# ---- 附件04 推荐与首批意向 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '推荐与意向'
data = []
for a in APPS:
    code = a[0]
    data.append([code, FIRST_CHANNEL[code], FIRST_OWNER[code],
                 f'{FIRST_ORDER[code]:,} {a[3]}', FIRST_CAT[code], FIRST_DATE[code],
                 ('保单已过期，建议客户续保后重报' if code == 'X06' else
                  '信用报告未了结破产清算，建议待程序了结后重报' if code == 'X08' else '—')])
sheet(ws, ['申请编号', '推荐渠道', '渠道负责人', '首批意向订单(原币)', '意向品类', '预计首单日期', '备注'],
      data, [10, 14, 14, 20, 32, 12, 40],
      '棉朵BloomBaby · 附件04 新客户推荐与首批意向订单（跨境业务部2026-01-06版）',
      notes=['口径说明：①首批意向订单为客户计划首笔订单金额（原币），不计入授信额度测算，仅作XB-05预付金额核定基数；②意向品类为客户计划主推SKU族；③X06/X08已标注风险提示，供核查参考。'])
wb.save(os.path.join(ATT, '附件04_推荐与首批意向.xlsx'))

# ---- 附件05 跨境授信审批流程与材料清单 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审批流程'
data = [
 [1, '接收跨境授信申请并初审材料完整性', '跨境业务部', '申请后2个工作日', '《跨境授信申请受理单》'],
 [2, '委托第三方跨境资质查验（海外注册文件/信用报告/信用保险保单）', '信用专员', '受理后5个工作日', '《跨境资质与外部查验报告》（附件02）'],
 [3, '按XB-01执行资质否决；通过者按XB-02测算额度、XB-03保险折算分档', '信用专员', '查验后1个工作日', '《跨境授信测算底稿》'],
 [4, '按XB-04执行未承保敞口约束；按XB-05核定外币账期与预付条款', '信用专员', '测算同步', '《敞口约束与条款核定表》'],
 [5, '按XB-06折算缓冲USD等值；按XB-07确定审批层级并提交审批', '信用专员→审批人', '测算后1个工作日', '《跨境授信审批单》'],
 [6, '审批结果回写客户档案，签订跨境授信协议/信用保险保单确认', '财务法务部', '审批后3个工作日', '《跨境授信协议》'],
 [7, '首笔订单按预付比例收款后放行发货；保单到期前30天启动续保核验', '财务+跨境物流', '订单创建时/保单到期前', '发货放行单+《保单续保提醒》'],
]
sheet(ws, ['步骤', '工作内容', '责任人', '时限', '输出物'], data, [6, 50, 16, 18, 32],
      '棉朵BloomBaby · 附件05 跨境分销授信审批流程（SOP-XB-CREDIT-2026）',
      notes=['口径说明：①全流程时限自申请受理日起算，目标15个工作日内完成；②XB-01否决项在第3步前置执行；③保单有效期须覆盖授信期，授信期内到期须续保核验（XB-08⑤）；④审批通过后授信额度自授信协议生效日起算，首年有效期12个月。'])
ws2 = wb.create_sheet('申报材料清单')
data2 = [
 ['D1', '海外公司注册文件（Certificate of Incorporation/营业执照）', 'XB-01①', '扫描件+公证认证'],
 ['D2', '海外公司章程/股权结构证明', 'XB-01①', '扫描件'],
 ['D3', '法人/授权代表身份证明及授权委托书', 'XB-01①', '扫描件'],
 ['D4', '近2年审计报告或完税证明（或征信报告替代）', 'XB-01④/XB-02佐证', '扫描件'],
 ['D5', '国际信用报告授权书（D&B/Creditsafe/本地征信）', 'XB-01④', '原件'],
 ['D6', '信用保险保单正本及承保确认函', 'XB-01⑤/XB-03', '原件+扫描件'],
 ['D7', '首批采购意向书（盖章）', 'XB-02/XB-05', '扫描件'],
 ['D8', '对公银行账户证明及Swift Code确认', '回款核验', '扫描件'],
 ['D9', '进口国母婴用品进口许可/合规声明', 'XB-01②', '扫描件'],
]
sheet(ws2, ['编号', '材料名称', '对应规则', '提交形式'], data2, [8, 46, 16, 20],
      '棉朵BloomBaby · 跨境分销授信申报材料清单（D1~D9）',
      notes=['口径说明：材料缺项视为申请不完整，补正期限5个工作日；D5国际信用报告授权书与D6保单正本为跨境核查必要授权；D9进口国合规声明为母婴品类跨境准入必要文件。'])
wb.save(os.path.join(ATT, '附件05_跨境授信审批流程与材料清单.xlsx'))

# ============ deliverable 跨境分销客户授信核定审批建议表 ============
wb = openpyxl.Workbook()
# Sheet1 审批结论汇总
ws = wb.active; ws.title = '审批结论汇总'
data = [
 ['棉朵BloomBaby · 跨境分销客户授信核定审批建议表（基准日2026-01-20）', '', '', ''],
 ['', '', '', ''],
 ['审批结论', '客户数', '判定口径', '授信参数'],
 ['批准（优质跨境条款）', summary['quality'], 'XB-01资质核验通过+XB-03实际覆盖率≥80%', '账期≤Net75/预付15%/总经理审批'],
 ['批准（标准条款）', summary['standard'], 'XB-01通过+XB-03覆盖率60~80%+XB-04敞口达标', '账期≤Net60/预付20%/XB-07金额分档审批'],
 ['批准（从严条款）', summary['strict'], 'XB-01通过+XB-03覆盖率<60%', '账期≤Net45/预付30%/风控委员会审批+观察名单'],
 ['其中XB-04限额批准', summary['limited'], '未承保敞口>50,000缓冲USD等值限额至50,000', '条款分档按XB-02测算口径不变'],
 ['拒绝', summary['rejected'], 'XB-01资质否决底线任一不满足或XB-04限额后额度<下限', '—'],
 ['合计', summary['total'], '—', '—'],
 ['', '', '', ''],
 ['分币种批准额度合计（原币）', '', '缓冲USD等值合计', f"约{sum(RESULTS[c]['exposure_usd'] for c in RESULTS if RESULTS[c]['result']=='批准')/10000:.2f}万美元"],
]
sheet(ws, ['项目', '数值/说明', '', ''], data, [30, 14, 30, 30],
      f'棉朵BloomBaby · 跨境分销客户授信核定审批建议表（基准日{BASE_DATE}；规则XB-01~08）',
      notes=[f'核查口径：XB-01~08（附件03）；申请{summary["total"]}家；批准{summary["approved"]}家（优质{summary["quality"]}/标准{summary["standard"]}/从严{summary["strict"]}）、拒绝{summary["rejected"]}家；XB-04限额{summary["limited"]}家；观察名单{summary["observe"]}家。'])
# Sheet2 逐户核定明细
ws2 = wb.create_sheet('逐户核定明细')
hdr2 = ['申请编号', '客户名称', '国家', '币种', '申请额度', '测算额度L0(XB-02)',
        '保单覆盖率', '保额上限', '承保额度', '未承保敞口', '条款档位(XB-03)',
        '敞口缓冲USD等值', '限额标记', '批准额度', '执行账期(天)', '预付比例',
        '首笔预付金额', '观察名单', '审批层级', '审批结论', '拒绝/附加原因']
data2 = []
for a in APPS:
    code = a[0]; r = RESULTS[code]; c = r['chk']
    if r['result'] == '拒绝':
        data2.append([code, r['name'], r['country'], r['ccy'], r['apply_limit'],
                      r['l0'] or '—', '—', '—', '—', '—', '—', '—', '—', '—',
                      '—', '—', '—', '—', r['approver'], '拒绝', r['reject']])
    else:
        note = ''
        if r['limited']:
            note = f'XB-04限额：未承保敞口缓冲USD等值超50,000→批准额度由{r["l0"]:,.0f}限至{r["approved"]:,.0f}'
        elif r['tier'] == TIER_STRICT:
            note = 'XB-03从严：实际覆盖率<60%，预付30%+Net45+观察名单'
        elif r['tier'] == TIER_QUALITY:
            note = 'XB-03优质：实际覆盖率≥80%，Net75+预付15%+总经理审批'
        if r['observe'] == '是' and '已了结' in str(c[4]):
            note = (note + '；' if note else '') + '信用报告已了结记录列入观察名单'
        data2.append([code, r['name'], r['country'], r['ccy'], r['apply_limit'],
                      r['l0'], f"{c[6]*100:.0f}%", c[7], r['insured_amt'], r['uncovered'],
                      r['tier'], round(r['exposure_usd']), '是(XB-04)' if r['limited'] else '否',
                      r['approved'], r['eff_term'], f"{r['prepay_rate']*100:.0f}%",
                      r['prepay_amt'], r['observe'], r['approver'], '批准', note or '—'])
sheet(ws2, hdr2, data2, [10, 24, 8, 8, 13, 15, 10, 13, 13, 13, 12, 15, 11, 13, 11, 10, 14, 10, 15, 9, 50],
      f'棉朵BloomBaby · 逐户核定明细（金额为原币；敞口缓冲USD等值按XB-06口径）',
      notes=['口径说明：①测算额度L0=min(申请额度,预计年采购额×50%)（XB-02）；②承保额度=min(批准额度×覆盖率,保额上限)，未承保敞口=批准额度-承保额度；③条款档位按XB-02测算口径实际覆盖率判定（XB-03），XB-04限额不改变分档；④敞口缓冲USD等值=批准额度折USD×非USD缓冲0.95（XB-06）；⑤首笔预付金额=首批意向订单额（附件04）×档位预付比例（XB-05）；⑥观察名单=从严档或信用报告已了结记录（XB-01④/XB-03）。'])
# Sheet3 分币种与USD折算汇总
ws3 = wb.create_sheet('分币种USD折算汇总')
data3 = []
for ccy in ['USD', 'EUR', 'THB', 'MYR']:
    rs = [r for r in RESULTS.values() if r['ccy'] == ccy]
    appr = [r for r in rs if r['result'] == '批准']
    lim = sum(r['approved'] for r in appr)
    data3.append([ccy, len(rs), len(appr), lim,
                  round(sum(r['exposure_usd'] for r in appr), 2),
                  len(rs) - len(appr)])
data3.append(['合计', summary['total'], summary['approved'], '—',
              round(sum(r['exposure_usd'] for r in RESULTS.values() if r['result']=='批准'), 2),
              summary['rejected']])
sheet(ws3, ['币种', '申请户数', '批准户数', '批准额度合计(原币)', '缓冲USD等值合计', '拒绝户数'], data3,
      [8, 10, 10, 20, 20, 10],
      f'棉朵BloomBaby · 分币种与缓冲USD折算汇总（基准日{BASE_DATE}）',
      notes=['口径说明：①分币种核算不跨币种加总；②缓冲USD等值按XB-06：非USD币种×0.95保守折算；③合计行缓冲USD等值=全部批准授信额度折算合计；④汇率见附件03汇率折算表。'])
# Sheet4 规则与口径说明
ws4 = wb.create_sheet('规则与口径说明')
data4 = [
 ['核定基准日', BASE_DATE],
 ['规则依据', '附件03 XB-01~XB-08（跨境分销授信准入规则2026版）'],
 ['核查范围', '8家跨境分销客户授信申请（附件01）；东南亚/欧美市场，USD/EUR/THB/MYR四币种'],
 ['否决规则', 'XB-01：注册文件有效+经营范围覆盖+成立≥2年+信用报告无未了结重大不良+保单有效承保，任一不满足即拒绝'],
 ['额度规则', 'XB-02：min(申请额度,预计年采购额×50%)；XB-04未承保敞口≤50,000缓冲USD等值，超限限额'],
 ['保险折算', 'XB-03：承保额度=min(额度×覆盖率,保额上限)；覆盖率≥80%优质/60~80%标准/<60%从严（按测算口径判定）'],
 ['账期预付', 'XB-05：账期=min(申请,Net75/60/45按档位)；预付=首批意向×15%/20%/30%按档位'],
 ['折算口径', 'XB-06：审批与汇总折算缓冲USD等值，非USD币种×0.95；汇率=2025-12均值'],
 ['审批权限', 'XB-07：优质→总经理/从严或限额→风控委员会/标准→≤10万USD等值海外业务总监/>10万财务总监/拒绝→备案'],
 ['数据局限', '①预计年采购额为客户承诺口径，实际采购可能偏差；②保单与外部查验为快照，授信期内须续保/复评；③首笔预付按意向订单估算，实际以PO为准；④汇率波动风险由XB-06缓冲与XB-04敞口约束覆盖，不替代授信期内动态监控'],
]
sheet(ws4, ['项目', '说明'], data4, [16, 100],
      f'棉朵BloomBaby · 规则与口径说明（基准日{BASE_DATE}）',
      notes=['本页为报告口径声明，供审计与复核引用。'])
wb.save(os.path.join(DEL, '跨境分销客户授信核定审批建议表.xlsx'))

# ============ stats.json ============
stats = dict(
    base_date=BASE_DATE, fx_month=FX_DATE,
    applicants=len(APPS), currencies=['USD', 'EUR', 'THB', 'MYR'],
    rules={k: v for k, v in dict(
        credit_ratio=CREDIT_RATIO, exposure_cap_usd=EXPOSURE_CAP_USD,
        fx_buffer=FX_BUFFER, approval_equiv=APPROVAL_EQUIV,
        min_limit_local=MIN_LIMIT_LOCAL,
        cover_quality=COVER_QUALITY, cover_std=COVER_STD,
        term_cap=TERM_CAP, prepay_rate=PREPAY_RATE, fx=FX).items()},
    summary=summary,
    results=[{k: (round(v, 4) if isinstance(v, float) else v)
              for k, v in r.items() if k != 'chk'} for r in RESULTS.values()],
    per_currency={},
    edge_cases={
        'X05': 'p=60%+保额10万USD→测算口径覆盖率50%从严；未承保敞口100,000USD>50,000→XB-04限额至125,000USD（敞口恰=50,000）',
        'X03': '覆盖率60%但保额200万THB封顶→实际覆盖率57.1%从严；Net90→Net45、预付30%、风控委员会、观察名单',
        'X06': '信用保险保单2025-12-31到期未续保→XB-01⑤拒绝（资质其他项均通过）',
        'X08': '信用报告2025-10破产清算未了结→XB-01④拒绝（保单有效不能豁免）',
        'X07': '优质条款（覆盖率85%）但信用报告2022年已了结仲裁→观察名单仍标记',
        'X02': '申请Net75恰等于优质上限但覆盖率75%属标准→账期压至Net60',
    },
)
for ccy in ['USD', 'EUR', 'THB', 'MYR']:
    rs = [r for r in RESULTS.values() if r['ccy'] == ccy]
    appr = [r for r in rs if r['result'] == '批准']
    stats['per_currency'][ccy] = dict(
        applicants=len(rs), approved=len(appr),
        approved_limit=sum(r['approved'] for r in appr),
        exposure_usd=round(sum(r['exposure_usd'] for r in appr), 2))
stats['total_exposure_usd'] = round(sum(r['exposure_usd'] for r in RESULTS.values() if r['result'] == '批准'), 2)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
