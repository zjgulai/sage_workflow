#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037484982898486 销售订单与回款工作流 > 检查客户信用额度（P1，meta_hit=true）
场景：棉朵BloomBaby KA 经销商年度授信额度复核（存量客户，基准日2026-01-15）。
  与同 s3 姊妹题差异：
  - T1 7709037405202779945 新客授信准入：资质外部查验+授信上限测算+账期条款核定；
  - T6 7709037534777757481 跨境分销授信：外币账期+信用保险+多币种额度折算核定；
  - 本题 T4：存量 KA 年度复核——2025 年回款表现（DSO/逾期率/坏账率→A/B/C/D 绩效）+
    月度额度占用峰值利用率+外部风险事件（失信/涉诉/行业评级）→上调/维持/下调/冻结
    四档调整+账期与预付条款复核+审批权限分级。全部 CNY，无外币折算、无信用保险。
输入：附件01 KA经销商授信与申请台账（8户）、附件02 应收回款明细台账（发票级45行）、
  附件03 月度额度占用余额（12个月×8户峰值）、附件04 风险事件与外部查验结果、
  附件05 年度额度复核政策与审批规则 R-01~08。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json
所有 golden 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys
from datetime import date, datetime, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037484982898486")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

BASE_DATE = date(2026, 1, 15)          # 复核基准日
STAT_PERIOD = (date(2025, 1, 1), date(2025, 12, 31))  # 回款表现统计期间=2025自然年度
MIN_COOP_YEARS = 2                    # R-01 合作年限门槛
MIN_PURCH25 = 200.0                   # R-01 2025赊销采购额门槛（万CNY）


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


# ============ KA 经销商台账（附件01） ============
# id, 名称, 区域, 合作起始, 合同账期(天), 当前额度(万), 预付%, 2025赊销采购(万), 2026预测(万),
# 申请额度(万, None=维持申请), 申请账期(天), 申请预付(%)
CUSTOMERS = [
    dict(id='K01', name='华东优选母婴连锁', region='华东·上海', start='2021-03-15', terms=45,
         limit=800.0, prepay=20, purch25=2150.0, fc26=2600.0, apply_limit=1200.0,
         apply_terms=60, apply_prepay=20),
    dict(id='K02', name='北方贝乐母婴商贸', region='华北·北京', start='2019-06-20', terms=60,
         limit=600.0, prepay=20, purch25=1480.0, fc26=1550.0, apply_limit=None,
         apply_terms=60, apply_prepay=20),
    dict(id='K03', name='南方童贝供应链', region='华南·广州', start='2020-11-08', terms=45,
         limit=500.0, prepay=30, purch25=1320.0, fc26=1400.0, apply_limit=800.0,
         apply_terms=45, apply_prepay=30),
    dict(id='K04', name='西南蜀娃娃母婴', region='西南·成都', start='2022-04-18', terms=45,
         limit=450.0, prepay=30, purch25=980.0, fc26=1000.0, apply_limit=None,
         apply_terms=45, apply_prepay=30),
    dict(id='K05', name='中原婴贝连锁', region='华中·郑州', start='2018-09-12', terms=60,
         limit=400.0, prepay=20, purch25=1650.0, fc26=780.0, apply_limit=None,
         apply_terms=60, apply_prepay=20),
    dict(id='K06', name='东北雪宝母婴', region='东北·沈阳', start='2021-08-25', terms=45,
         limit=350.0, prepay=30, purch25=860.0, fc26=700.0, apply_limit=None,
         apply_terms=45, apply_prepay=30),
    dict(id='K07', name='西北锦娃母婴', region='西北·西安', start='2023-01-16', terms=30,
         limit=350.0, prepay=30, purch25=720.0, fc26=700.0, apply_limit=None,
         apply_terms=30, apply_prepay=30),
    dict(id='K08', name='新疆天山母婴', region='西北·乌鲁木齐', start='2025-06-10', terms=30,
         limit=300.0, prepay=40, purch25=180.0, fc26=600.0, apply_limit=None,
         apply_terms=30, apply_prepay=40),
]
CUST = {c['id']: c for c in CUSTOMERS}

# ============ 应收回款明细（附件02，发票级） ============
# (开票日, 应收万, 回款日|None, 回款金额万|None(默认=应收-坏账), 坏账万)
# 回款金额<应收-坏账 时差额为基准日仍未回款余额。
INVOICES = {
 'K01': [('2025-01-10',360,'2025-02-24',None,0), ('2025-03-05',380,'2025-04-19',None,0),
         ('2025-05-08',340,'2025-06-21',None,0), ('2025-07-02',350,'2025-08-15',None,0),
         ('2025-09-04',360,'2025-10-18',None,0), ('2025-11-06',360,'2025-12-19',None,0)],
 'K02': [('2025-01-15',240,'2025-03-14',None,0), ('2025-03-10',260,'2025-05-09',None,0),
         ('2025-05-12',250,'2025-07-09',None,0), ('2025-07-08',250,'2025-10-05',None,0),
         ('2025-09-02',240,'2025-10-28',None,0), ('2025-11-10',240,'2026-01-05',None,0)],
 'K03': [('2025-01-08',220,'2025-02-21',None,0), ('2025-03-03',220,'2025-04-16',None,0),
         ('2025-05-06',220,'2025-06-19',None,0), ('2025-07-01',220,'2025-08-14',None,0),
         ('2025-09-03',220,'2025-10-17',None,0), ('2025-11-05',220,'2025-12-19',None,0)],
 'K04': [('2025-01-12',160,'2025-02-23',None,0), ('2025-03-06',170,'2025-04-19',None,0),
         ('2025-05-09',160,'2025-07-18',None,0), ('2025-07-04',160,'2025-08-18',None,0),
         ('2025-09-05',165,'2025-10-19',None,0), ('2025-10-20',165,'2026-01-03',100,15)],
 'K05': [('2025-01-14',280,'2025-03-10',None,0), ('2025-03-11',270,'2025-05-08',None,0),
         ('2025-05-13',280,'2025-07-04',None,0), ('2025-07-09',270,'2025-10-12',200,30),
         ('2025-09-03',250,'2025-11-30',None,0), ('2025-11-11',300,'2026-01-10',None,0)],
 'K06': [('2025-01-09',140,'2025-02-18',None,0), ('2025-03-04',150,'2025-04-17',None,0),
         ('2025-05-07',140,'2025-07-14',None,0), ('2025-07-03',140,'2025-08-14',None,0),
         ('2025-09-02',145,'2025-10-16',None,0), ('2025-11-04',145,'2025-12-19',None,0)],
 'K07': [('2025-01-13',120,'2025-02-10',None,0), ('2025-03-05',120,'2025-04-04',None,0),
         ('2025-05-08',120,'2025-06-07',None,0), ('2025-07-07',120,'2025-08-02',None,0),
         ('2025-09-04',120,'2025-10-06',None,0), ('2025-11-06',120,'2025-12-04',None,0)],
 'K08': [('2025-07-08',60,'2025-08-02',None,0), ('2025-09-09',60,'2025-10-07',None,0),
         ('2025-11-10',60,'2025-12-10',None,0)],
}

# ============ 月度额度占用余额（附件03，万CNY；口径=月末在途应收+已下单未到货预占） ============
MONTHLY_OCC = {
 'K01': [420,430,460,480,510,540,560,590,610,630,660,640],
 'K02': [280,290,300,310,320,330,335,340,345,350,360,355],
 'K03': [300,310,320,330,340,350,360,370,380,385,390,385],
 'K04': [180,190,200,210,220,225,230,235,240,245,250,248],
 'K05': [160,170,175,180,185,190,195,200,205,210,220,215],
 'K06': [75,78,80,82,85,88,90,92,95,98,102,100],
 'K07': [120,125,130,135,140,145,150,155,160,170,180,175],
 'K08': [0,0,0,0,0,62,66,70,74,80,86,90],
}
MONTHS = [f'2025-{m:02d}' for m in range(1, 13)]

# ============ 风险事件与外部查验（附件04） ============
RISKS = {
 'K01': dict(shixin='无', susong='无', jingying='无', rating='A',
             note='母婴连锁12店，回款稳定'),
 'K02': dict(shixin='无', susong='无', jingying='无', rating='B',
             note='区域批发商，账期执行良好'),
 'K03': dict(shixin='无', susong='无', jingying='无', rating='B',
             note='供应链公司，资金周转正常'),
 'K04': dict(shixin='无', susong='无', jingying='无', rating='C',
             note='母婴行业下行+同业逾期事件，需关注'),
 'K05': dict(shixin='失信1条已了结(2023-05被执行,2023-11执行完毕)',
             susong='涉诉1条已了结(2024-03合同纠纷,2024-09判决执行完毕)',
             jingying='无', rating='B', note='历史失信已清偿，列入观察名单'),
 'K06': dict(shixin='无', susong='无', jingying='无', rating='B',
             note='东北区域经销商，采购规模收缩'),
 'K07': dict(shixin='失信1条未了结(2025-11-18被执行,涉案86万CNY)',
             susong='涉诉1条未了结(2025-10-09合同纠纷,涉案120万CNY)',
             jingying='无', rating='B', note='新增失信+未了结诉讼，触发冻结'),
 'K08': dict(shixin='无', susong='无', jingying='无', rating='B',
             note='2025-06新签KA，合作未满2年'),
}
AGENCY = '天眼查+企查查+中国执行信息公开网'
CHK_DATE = '2025-12-22'


# ============ 指标计算（R-02/R-03/R-04/R-05/R-06/R-07/R-08） ============
def d(s):
    return datetime.strptime(s, '%Y-%m-%d').date()


def pay_metrics(cid):
    """发票级回款指标：应收/回款/逾期/坏账/DSO。"""
    c = CUST[cid]; terms = c['terms']
    rows = []
    for i, (idt, amt, pdt, pamt, bd) in enumerate(INVOICES[cid], 1):
        idate = d(idt); pdate = d(pdt) if pdt else None
        recv = (pamt if pamt is not None else amt - bd)
        recv = round(recv, 2)
        unpaid = round(amt - recv - bd, 2)
        pay_days = (pdate - idate).days if pdate else None
        due = idate + timedelta(days=terms)
        overdue_days = 0
        is_over = False
        if pdate and pdate > due:
            is_over = True; overdue_days = max(overdue_days, (pdate - due).days)
        if unpaid > 0 and BASE_DATE > due:
            is_over = True; overdue_days = max(overdue_days, (BASE_DATE - due).days)
        rows.append(dict(inv=f'{cid}-{i:02d}', idate=idt, amt=amt, terms=terms,
                         pdate=pdt or '未回款', recv=recv, pay_days=pay_days,
                         unpaid=unpaid, bd=bd, due=str(due), over=is_over,
                         over_days=overdue_days))
    n = len(rows)
    total_recv = round(sum(r['recv'] for r in rows), 2)
    total_amt = round(sum(r['amt'] for r in rows), 2)
    total_bd = round(sum(r['bd'] for r in rows), 2)
    over_n = sum(1 for r in rows if r['over'])
    over_amt = round(sum(r['amt'] for r in rows if r['over']), 2)
    max_over = max([r['over_days'] or 0 for r in rows] + [0])
    dso = round(sum(r['recv'] * r['pay_days'] for r in rows if r['pay_days'] is not None)
                / total_recv, 1) if total_recv else 0.0
    return dict(n=n, amt=total_amt, recv=total_recv, bd=total_bd,
                over_n=over_n, over_rate=round(over_n / n * 100, 1),
                over_amt=over_amt, max_over=max_over, dso=dso, rows=rows)


def perf_grade(c, m):
    """R-02 绩效等级。"""
    bd_rate = m['bd'] / m['amt'] * 100 if m['amt'] else 0
    cap = c['terms']
    a = (m['over_rate'] <= 10 and bd_rate == 0 and m['dso'] <= cap + 15)
    b = (m['over_rate'] <= 20 and bd_rate <= 1 and m['dso'] <= cap + 30)
    cc = (m['over_rate'] <= 35 and bd_rate <= 3 and m['dso'] <= cap + 50)
    if a: return 'A'
    if b: return 'B'
    if cc: return 'C'
    return 'D'


def util_grade(c):
    """R-03 利用率=峰值占用/当前额度。"""
    peak = max(MONTHLY_OCC[c['id']])
    u = peak / c['limit'] * 100
    if u >= 80: g = '高'
    elif u >= 50: g = '中'
    elif u >= 30: g = '低'
    else: g = '闲置'
    return dict(peak=peak, util=round(u, 1), grade=g)


def risk_flags(cid):
    """R-04 冻结触发 + R-07 观察名单。"""
    r = RISKS[cid]
    freeze = False; reasons = []
    if '未了结' in r['shixin']: freeze = True; reasons.append('失信被执行未了结')
    # 涉诉未了结且涉案>=100万
    if '未了结' in r['susong']:
        import re
        mm = re.search(r'涉案(\d+(?:\.\d+)?)万', r['susong'])
        amt = float(mm.group(1)) if mm else 0
        if amt >= 100: freeze = True; reasons.append(f'涉诉未了结涉案{amt}万≥100万')
    watch = ('已了结' in r['shixin'] or '已了结' in r['susong']
             or '已移出' in r['jingying'] or r['rating'] in ('C', 'D'))
    return freeze, reasons, watch


def decide(cid, grade, util, freeze, freeze_reasons, watch, m):
    """R-04/R-05/R-06/R-08 复核结论。返回 dict。"""
    c = CUST[cid]
    # R-01 范围
    coop_ok = d(c['start']) <= date(2024, 1, 15)
    purch_ok = c['purch25'] >= MIN_PURCH25
    in_scope = coop_ok and purch_ok
    res = dict(id=cid, grade=grade, util=util, freeze=freeze, freeze_reasons=freeze_reasons,
               watch=watch, in_scope=in_scope, conclusion=None, new_limit=None,
               new_terms=None, new_prepay=None, approve=None, delta=0.0, reason='')
    if not in_scope:
        res.update(conclusion='不纳入复核', new_limit=c['limit'], new_terms=c['terms'],
                   new_prepay=c['prepay'], approve='信用经理确认',
                   reason='合作年限<2年或2025赊销采购额<200万，不满足R-01纳入条件，维持原合同条款并转新客授信准入流程另行核定')
        return res

    def approve_of(new_lim, is_freeze=False):
        """R-08 审批权限：冻结或坏账>0或幅度>20%→财务总监(冻结/坏账+风控备案)；其余→信用经理。"""
        delta = (new_lim - c['limit']) / c['limit'] * 100 if c['limit'] else 0
        if is_freeze or m['bd'] > 0:
            return '财务总监审批+风控委员会备案'
        if abs(delta) > 20:
            return '财务总监审批'
        return '信用经理审批'
    # R-04 决策顺序
    if freeze or (grade == 'D' and m['bd'] > 0):
        res.update(conclusion='冻结', new_limit=0.0, new_terms=0, new_prepay=100,
                   approve=approve_of(0.0, is_freeze=True),
                   reason='；'.join(freeze_reasons) or '绩效D级且存在坏账核销，触发R-04冻结')
        res['delta'] = -100.0
        return res
    down = (grade in ('C', 'D')) or (util['grade'] == '闲置') or (c['apply_limit'] is not None and c['apply_limit'] < c['limit'])
    if down:
        new_lim = min(c['limit'], c['fc26'] * 0.30)
        new_lim = round(new_lim, 0)
        # R-06 账期/预付
        if grade == 'C': new_terms, new_prepay = 30, min(c['prepay'] + 10, 50)
        elif grade == 'D': new_terms, new_prepay = 15, 50
        else: new_terms, new_prepay = c['terms'], c['prepay']  # 闲置下调但绩效B→账期维持
        delta = round((new_lim - c['limit']) / c['limit'] * 100, 1)
        res.update(conclusion='下调', new_limit=new_lim, new_terms=new_terms,
                   new_prepay=new_prepay, delta=delta,
                   approve=approve_of(new_lim),
                   reason=f"{'绩效'+grade+'级' if grade in ('C','D') else '额度利用率'+util['grade']+'(<30%)'}触发R-04下调；新额度=min(当前{c['limit']:g}万,2026预测{c['fc26']:g}万×30%)={new_lim:g}万")
        return res
    up = (grade == 'A' and util['util'] >= 80 and not watch
          and c['apply_limit'] is not None and c['apply_limit'] > c['limit'])
    if up:
        new_lim = round(min(c['apply_limit'], c['fc26'] * 0.50), 0)
        if new_lim <= c['limit']:
            up = False  # 测算上限不高于现行→转维持
    if up:
        # R-06 A级账期可按申请放宽≤60
        new_terms = min(c['apply_terms'], 60) if c['apply_terms'] else c['terms']
        new_prepay = c['apply_prepay'] if c['apply_prepay'] is not None else c['prepay']
        delta = round((new_lim - c['limit']) / c['limit'] * 100, 1)
        res.update(conclusion='上调', new_limit=new_lim, new_terms=new_terms,
                   new_prepay=new_prepay, delta=delta, approve=approve_of(new_lim),
                   reason=f"绩效A级+峰值利用率{util['util']}%≥80%+无观察名单+申请上调，触发R-04上调；新额度=min(申请{c['apply_limit']:g}万,2026预测{c['fc26']:g}万×50%)={new_lim:g}万")
        return res
    # 维持
    res.update(conclusion='维持', new_limit=c['limit'], new_terms=c['terms'],
               new_prepay=c['prepay'], delta=0.0, approve='信用经理审批',
               reason='未触发冻结/下调/上调条件，按R-04维持现行额度与条款')
    if grade == 'A' and c['apply_limit'] and c['apply_limit'] > c['limit']:
        res['reason'] = f"绩效A级但峰值利用率{util['util']}%<80%未达R-04上调条件（{'观察名单' if watch else '利用率不足'}），维持现行额度"
    elif watch and grade == 'A':
        res['reason'] = '观察名单客户不得上调（R-07），维持现行额度'
    return res


# ============ 执行全部计算 ============
PERF = {}; DEC = {}
for c in CUSTOMERS:
    cid = c['id']
    m = pay_metrics(cid)
    g = perf_grade(c, m)
    u = util_grade(c)
    fz, fr, wt = risk_flags(cid)
    dd = decide(cid, g, u, fz, fr, wt, m)
    PERF[cid] = dict(metrics=m, grade=g, util=u, freeze=fz, freeze_reasons=fr, watch=wt)
    DEC[cid] = dd

# ============ 附件01：KA经销商授信与申请台账 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '授信台账'
notes = [
 '口径说明：①授信额度/采购额单位为万CNY；②2025年度赊销采购额=对应形成应收的赊销口径采购额（预付现金采购不计入）；',
 '③合同账期为月结天数（如月结45天=开票日+45天为到期日）；④申请调整为客户2026年度额度复核申请，结论以附件05规则复核为准；',
 '⑤基准日2026-01-15，复核期间=2025-01-01~2025-12-31。']
hdr = ['客户编号','客户名称','区域','合作起始日','合同账期(天)','当前授信额度(万CNY)','预付比例(%)',
       '2025年度赊销采购额(万CNY)','2026年度预测采购额(万CNY)','客户申请调整','申请调整后额度(万CNY)',
       '申请账期(天)','申请预付比例(%)','信用等级(现行)']
data = []
for c in CUSTOMERS:
    data.append([c['id'], c['name'], c['region'], c['start'], c['terms'], c['limit'], c['prepay'],
                 c['purch25'], c['fc26'],
                 ('上调至%g万' % c['apply_limit']) if c['apply_limit'] else '维持',
                 c['apply_limit'] if c['apply_limit'] else c['limit'],
                 c['apply_terms'], c['apply_prepay'], 'B'])
sheet(ws, hdr, data, [9,22,11,12,11,15,10,18,18,14,15,11,13,12],
      '棉朵BloomBaby · 财务部 · 附件01 KA经销商授信与申请台账（年度复核基准日2026-01-15）', notes)
wb.save(os.path.join(ATT, '附件01_KA经销商授信与申请台账.xlsx'))

# ============ 附件02：应收回款明细台账 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '回款明细'
notes = [
 '口径说明：①发票级台账，金额单位万CNY；②回款天数=实际回款日-开票日（自然日），由使用方按开票日期/账期/回款日期复算；',
 '③到期日=开票日+合同账期天数；逾期=回款日晚于到期日，或基准日仍有未回款余额且已过到期日；',
 '④未回款余额=应收金额-回款金额-坏账核销金额；⑤坏账核销为年内已核销坏账。']
hdr = ['客户编号','客户名称','发票号','开票日期','应收金额(万CNY)','合同账期(天)','回款日期',
       '回款金额(万CNY)','坏账核销金额(万CNY)','未回款余额(万CNY)']
data = []
for c in CUSTOMERS:
    cid = c['id']
    for i, (idt, amt, pdt, pamt, bd) in enumerate(INVOICES[cid], 1):
        recv = pamt if pamt is not None else amt - bd
        recv = round(recv, 2); unpaid = round(amt - recv - bd, 2)
        data.append([cid, c['name'], f'{cid}-{i:02d}', idt, amt, c['terms'],
                     pdt or '未回款', recv, bd, unpaid])
sheet(ws, hdr, data, [9,20,11,12,14,11,12,14,15,14],
      '棉朵BloomBaby · 附件02 应收回款明细台账（2025年度发票级，45张）', notes)
wb.save(os.path.join(ATT, '附件02_应收回款明细台账.xlsx'))

# ============ 附件03：月度额度占用余额 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '月度占用'
notes = [
 '口径说明：①月末额度占用余额=月末在途应收+已下单未到货订单预占（含订单预占），与发票级应收开票口径不同；',
 '②利用率=2025年内月末占用余额峰值/当前授信额度（附件01）；③金额单位万CNY。']
hdr = ['月份'] + [c['id'] for c in CUSTOMERS]
data = []
for mi, mth in enumerate(MONTHS):
    data.append([mth] + [MONTHLY_OCC[c['id']][mi] for c in CUSTOMERS])
# 峰值行
data.append(['峰值(年内最大)'] + [max(MONTHLY_OCC[c['id']]) for c in CUSTOMERS])
sheet(ws, hdr, data, [10,8,8,8,8,8,8,8,8],
      '棉朵BloomBaby · 附件03 KA经销商月度额度占用余额（2025-01~2025-12，万CNY）', notes)
wb.save(os.path.join(ATT, '附件03_月度额度占用余额.xlsx'))

# ============ 附件04：风险事件与外部查验结果 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '风险查验'
notes = [
 f'口径说明：①查验基准日{CHK_DATE}，机构={AGENCY}；②失信/涉诉区分已了结与未了结（未了结含执行中/审理中）；',
 '③行业风险评级A(优)/B(良)/C(关注)/D(高风险)；④已了结记录触发观察名单（R-07），未了结失信或涉诉未了结涉案≥100万触发冻结（R-04）。']
hdr = ['客户编号','客户名称','失信被执行记录','涉诉记录','经营异常记录','行业风险评级','查验机构','查验日期','查验备注']
data = []
for c in CUSTOMERS:
    r = RISKS[c['id']]
    data.append([c['id'], c['name'], r['shixin'], r['susong'], r['jingying'], r['rating'],
                 AGENCY, CHK_DATE, r['note']])
sheet(ws, hdr, data, [9,20,34,36,10,10,26,12,32],
      '棉朵BloomBaby · 附件04 KA经销商风险事件与外部查验结果（基准日2025-12-22）', notes)
wb.save(os.path.join(ATT, '附件04_风险事件与外部查验结果.xlsx'))

# ============ 附件05：年度额度复核政策与审批规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '复核规则'
notes = ['口径说明：①R-01~R-08为本次年度额度复核唯一规则依据，与历史合同冲突时以本规则为准；',
         '②金额单位除特别注明外均为万CNY；③复核基准日2026-01-15，回款统计期间2025-01-01~2025-12-31。']
rules = [
 ['R-01','复核范围与基准','复核基准日2026-01-15。纳入本次年度复核须同时满足：①合作起始日≤2024-01-15（合作年限≥2年）；②2025年度赊销采购额≥200万CNY。任一不满足→不纳入本次复核，维持原合同条款，转新客授信准入流程另行核定。'],
 ['R-02','回款表现等级','指标口径：逾期率=逾期发票笔数/应收发票总笔数；坏账率=年内坏账核销金额/年内应收开票金额；DSO=Σ(各发票回款金额×回款天数)/Σ回款金额（加权平均回款天数，自然日，未回款及坏账部分不计入分子分母）。逾期判定：回款日>开票日+合同账期天数，或基准日仍有未回款余额且已过到期日。等级：A级=逾期率≤10%且坏账率=0且DSO≤合同账期+15天；B级=逾期率≤20%且坏账率≤1%且DSO≤合同账期+30天；C级=逾期率≤35%且坏账率≤3%且DSO≤合同账期+50天；D级=任一指标超出C级标准。'],
 ['R-03','额度占用与利用率','利用率=2025年内月末额度占用余额峰值/当前授信额度。占用余额口径=月末在途应收+已下单未到货订单预占（附件03）。分档：≥80%高利用率；50%~80%中利用率；30%~50%低利用率；<30%额度闲置。'],
 ['R-04','调整决策顺序','逐户按序判定，先命中先适用：①冻结——失信被执行未了结，或涉诉未了结且涉案金额≥100万CNY，或绩效D级且坏账率>0→冻结；②下调——绩效C级或D级（未触发冻结），或利用率<30%额度闲置，或客户申请下调→下调；③上调——绩效A级且利用率≥80%且无观察名单标记且客户申请上调→上调；④其余→维持。'],
 ['R-05','额度调整公式','上调后额度=min(客户申请额度,2026年度预测采购额×50%)，且须高于当前额度；下调后额度=min(当前额度,2026年度预测采购额×30%)；维持=当前额度；冻结=额度冻结（执行额度0，存量应收正常回收）。'],
 ['R-06','账期与预付条款复核','账期：A级可按申请放宽（上限月结60天）；B级维持合同账期；C级收紧至月结30天；D级收紧至月结15天；冻结=暂停赊销（账期0，全额预付）；不纳入复核=维持原合同。预付比例：A级/B级维持原比例；C级=原比例+10个百分点（封顶50%）；D级=50%；冻结=100%；不纳入=维持原比例。'],
 ['R-07','观察名单','存在已了结失信/涉诉/经营异常记录，或行业风险评级为C/D级→列入观察名单；观察名单客户不得上调，复核报告须标记。'],
 ['R-08','审批权限','①冻结，或年内坏账核销金额>0，或额度调整幅度绝对值>20%→财务总监审批；其中冻结或坏账核销>0须财务总监审批+风控委员会备案；②其余（含维持与幅度≤20%调整）→信用经理审批；不纳入复核→信用经理确认范围。'],
]
sheet(ws, ['规则编号','规则名称','规则内容'], rules, [9,18,110],
      '棉朵BloomBaby · 财务部 · 附件05 KA经销商年度额度复核政策与审批规则（R-01~R-08）', notes)
ws2 = wb.create_sheet('判定矩阵速查')
notes2 = ['口径说明：本表为规则速查，与规则正文冲突时以规则正文为准。']
mat = [
 ['1','复核范围','R-01：合作≥2年+2025赊销采购≥200万','通过→进入指标计算；任一不满足→不纳入复核'],
 ['2','回款表现','R-02：逾期率/坏账率/DSO→A/B/C/D四级','输出绩效等级'],
 ['3','额度利用率','R-03：峰值占用/当前额度→高/中/低/闲置','输出利用率分档'],
 ['4','冻结判定','R-04①：失信未了结/涉诉未了结≥100万/D级且坏账>0','命中→冻结(额度0+全额预付)'],
 ['5','下调判定','R-04②：C/D级/利用率<30%/申请下调','命中→下调(新额度=min(现行,预测×30%))'],
 ['6','上调判定','R-04③：A级+利用率≥80%+无观察+申请上调','命中→上调(新额度=min(申请,预测×50%))'],
 ['7','账期预付','R-06：按等级收紧/放宽账期+预付比例','输出调整后账期与预付'],
 ['8','观察名单','R-07：已了结风险记录或行业评级C/D','标记+不得上调'],
 ['9','审批权限','R-08：冻结/坏账>0/幅度>20%→财务总监(+风控备案)；其余→信用经理','输出审批层级'],
]
sheet(ws2, ['步骤','判定内容','规则','输出'], mat, [8,16,60,50],
      '棉朵BloomBaby · 附件05 复核判定矩阵速查（R-01~R-08）', notes2)
ws3 = wb.create_sheet('复核流程与归档')
notes3 = ['口径说明：年度复核每年1月执行，时限自基准日起15个工作日内完成并归档。']
flow = [
 ['1','汇总8家KA经销商授信台账与2026年度复核申请','信用专员','基准日后3个工作日','《KA经销商授信台账》'],
 ['2','提取2025年度发票级回款明细，复算逾期率/坏账率/DSO','信用专员','基准日后5个工作日','《回款表现明细》'],
 ['3','汇总月度额度占用峰值，计算利用率分档','信用专员','基准日后5个工作日','《额度占用分析》'],
 ['4','核验外部风险事件（失信/涉诉/经营异常/行业评级）','信用专员','基准日后7个工作日','《风险查验报告》'],
 ['5','按R-01~R-08逐户判定复核结论，形成审批建议','信用经理','基准日后10个工作日','《年度额度复核审批建议表》'],
 ['6','按R-08分级审批（信用经理/财务总监/风控委员会备案）','审批人','基准日后15个工作日','《额度调整批复单》'],
]
sheet(ws3, ['步骤','工作内容','责任人','时限','输出物'], flow, [8,52,12,18,26],
      '棉朵BloomBaby · 附件05 KA经销商年度额度复核流程与归档要求', notes3)
wb.save(os.path.join(ATT, '附件05_年度额度复核政策与审批规则.xlsx'))

# ============ 交付物：KA经销商年度额度复核审批建议表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '复核结论汇总'
notes = [
 '口径说明：①基准日2026-01-15，回款统计期间2025年度；②金额单位万CNY；③结论=上调/维持/下调/冻结/不纳入复核五档；',
 '④规则依据附件05 R-01~R-08；⑤调整幅度=(调整后额度-调整前额度)/调整前额度。']
hdr = ['客户编号','客户名称','绩效等级','DSO(天)','逾期率(%)','坏账率(%)','峰值利用率(%)',
       '观察名单','调整前额度(万)','调整后额度(万)','调整幅度(%)','调整后账期(天)',
       '调整后预付(%)','复核结论','审批层级']
data = []
for c in CUSTOMERS:
    cid = c['id']; p = PERF[cid]; dd = DEC[cid]; m = p['metrics']
    data.append([cid, c['name'], p['grade'], m['dso'], m['over_rate'],
                 round(m['bd']/m['amt']*100, 2) if m['amt'] else 0,
                 p['util']['util'], '是' if p['watch'] else '否',
                 c['limit'], dd['new_limit'], dd['delta'], dd['new_terms'],
                 dd['new_prepay'], dd['conclusion'], dd['approve']])
sheet(ws, hdr, data, [9,20,9,9,9,9,11,9,13,13,10,12,11,12,26],
      'KA经销商年度额度复核审批建议表 · 复核结论汇总（基准日2026-01-15）', notes)

ws2 = wb.create_sheet('回款表现明细')
notes2 = ['口径说明：①发票级台账汇总，2025年度；②DSO=Σ(回款金额×回款天数)/Σ回款金额（加权平均，未回款及坏账不计）；',
          '③逾期率=逾期发票笔数/应收发票总笔数；坏账率=坏账核销/应收开票金额；逾期金额=逾期发票应收合计。']
hdr2 = ['客户编号','应收笔数','开票应收(万)','回款合计(万)','逾期笔数','逾期率(%)','逾期金额(万)',
        '最长逾期天数','坏账核销(万)','坏账率(%)','DSO(天)','绩效等级']
data2 = []
for c in CUSTOMERS:
    cid = c['id']; m = PERF[cid]['metrics']
    data2.append([cid, m['n'], m['amt'], m['recv'], m['over_n'], m['over_rate'],
                  m['over_amt'], m['max_over'], m['bd'],
                  round(m['bd']/m['amt']*100, 2) if m['amt'] else 0,
                  m['dso'], PERF[cid]['grade']])
sheet(ws2, hdr2, data2, [9,9,12,12,9,9,11,12,11,9,9,9],
      'KA经销商年度额度复核审批建议表 · 回款表现明细（2025年度）', notes2)

ws3 = wb.create_sheet('额度与条款复核')
notes3 = ['口径说明：①利用率=峰值占用余额/当前额度；②额度调整公式见R-05；③账期/预付复核见R-06。']
hdr3 = ['客户编号','峰值占用余额(万)','当前额度(万)','利用率(%)','利用率分档','客户申请',
        '复核结论','调整公式','调整后额度(万)','调整后账期(天)','调整后预付(%)','观察名单']
data3 = []
for c in CUSTOMERS:
    cid = c['id']; p = PERF[cid]; dd = DEC[cid]
    app = ('上调至%g万' % c['apply_limit']) if c['apply_limit'] else '维持'
    formula = {'上调':'min(申请,预测×50%)','下调':'min(现行,预测×30%)',
               '维持':'现行额度','冻结':'0(冻结)','不纳入复核':'维持原合同'}[dd['conclusion']]
    data3.append([cid, p['util']['peak'], c['limit'], p['util']['util'], p['util']['grade'],
                  app, dd['conclusion'], formula, dd['new_limit'], dd['new_terms'],
                  dd['new_prepay'], '是' if p['watch'] else '否'])
sheet(ws3, hdr3, data3, [9,14,12,9,9,14,10,18,13,12,11,9],
      'KA经销商年度额度复核审批建议表 · 额度与条款复核', notes3)

ws4 = wb.create_sheet('风险事件与口径')
notes4 = ['口径说明：①风险事件=附件04查验结果（基准日2025-12-22）；②冻结触发=失信未了结/涉诉未了结≥100万/D级且坏账>0（R-04①）；',
          '③观察名单=已了结风险记录或行业评级C/D（R-07）；④审批权限见R-08。']
hdr4 = ['客户编号','失信被执行','涉诉','经营异常','行业评级','冻结触发','观察名单','复核结论','审批层级']
data4 = []
for c in CUSTOMERS:
    cid = c['id']; p = PERF[cid]; dd = DEC[cid]; r = RISKS[cid]
    data4.append([cid, r['shixin'], r['susong'], r['jingying'], r['rating'],
                  '是' if p['freeze'] else '否', '是' if p['watch'] else '否',
                  dd['conclusion'], dd['approve']])
sheet(ws4, hdr4, data4, [9,32,34,10,9,10,9,12,26],
      'KA经销商年度额度复核审批建议表 · 风险事件与口径说明', notes4)
wb.save(os.path.join(DEL, 'KA经销商年度额度复核审批建议表.xlsx'))

# ============ stats.json ============
stats = dict(
    base_date=str(BASE_DATE), period='2025-01-01~2025-12-31',
    scope_rule='R-01: 合作≥2年(≤2024-01-15) + 2025赊销采购≥200万',
    customers={cid: dict(
        name=CUST[cid]['name'], grade=PERF[cid]['grade'],
        dso=PERF[cid]['metrics']['dso'], over_rate=PERF[cid]['metrics']['over_rate'],
        over_n=PERF[cid]['metrics']['over_n'], over_amt=PERF[cid]['metrics']['over_amt'],
        max_over=PERF[cid]['metrics']['max_over'], bd=PERF[cid]['metrics']['bd'],
        bd_rate=round(PERF[cid]['metrics']['bd']/PERF[cid]['metrics']['amt']*100,2),
        invoices=PERF[cid]['metrics']['n'], amt=PERF[cid]['metrics']['amt'],
        recv=PERF[cid]['metrics']['recv'],
        peak_occ=PERF[cid]['util']['peak'], util=PERF[cid]['util']['util'],
        util_grade=PERF[cid]['util']['grade'], watch=PERF[cid]['watch'],
        freeze=PERF[cid]['freeze'], freeze_reasons=PERF[cid]['freeze_reasons'],
        in_scope=DEC[cid]['in_scope'], conclusion=DEC[cid]['conclusion'],
        old_limit=CUST[cid]['limit'], new_limit=DEC[cid]['new_limit'],
        delta=DEC[cid]['delta'], new_terms=DEC[cid]['new_terms'],
        new_prepay=DEC[cid]['new_prepay'], approve=DEC[cid]['approve'],
        reason=DEC[cid]['reason']) for cid in CUST},
    summary=dict(
        total=8, in_scope=7, out_scope=1,
        up=sum(1 for c in DEC.values() if c['conclusion']=='上调'),
        keep=sum(1 for c in DEC.values() if c['conclusion']=='维持'),
        down=sum(1 for c in DEC.values() if c['conclusion']=='下调'),
        freeze=sum(1 for c in DEC.values() if c['conclusion']=='冻结'),
        out=sum(1 for c in DEC.values() if c['conclusion']=='不纳入复核'),
        watch=sum(1 for c in PERF.values() if c['watch']),
        grades={g: sum(1 for c in PERF.values() if c['grade']==g) for g in 'ABCD'},
    ),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
print('\n=== 复核结论 ===')
for cid in CUST:
    d_ = DEC[cid]; p_ = PERF[cid]
    print(f"{cid} {CUST[cid]['name']}: grade={p_['grade']} dso={p_['metrics']['dso']} "
          f"over={p_['metrics']['over_rate']}% util={p_['util']['util']}% "
          f"watch={p_['watch']} -> {d_['conclusion']} {d_['new_limit']}万 "
          f"terms={d_['new_terms']} prepay={d_['new_prepay']}% {d_['approve']}")
print('\nsummary:', stats['summary'])
