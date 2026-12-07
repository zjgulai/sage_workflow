#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037511326961462 内部控制与审计工作流 > 验证控制整改效果（P1，meta_hit=true）
场景：棉朵BloomBaby 上年度（2025年度）内审缺陷整改复核——存量缺陷整改措施运行有效性重测。
  2025年度内审报告日 2025-10-20 登记 12 项缺陷（重大2/重要5/一般5），整改期限分档
  30/60/90天（重大2025-11-19/重要2025-12-19/一般2026-01-18），管理层全部自验完成。
  复核基准日 2026-02-05，测试窗=各措施运行起始日~2026-01-31。
  与同 s3 姊妹题差异：T6(7709037511327420214)=新上线系统控制验证(ITGC+业务双层)、
  T7(7709037534777806633)=门店POS整改前后对比；本题=存量缺陷整改复核（12项全量重测+残余风险）。
判定规则 RT-01~08（附件03）+ 评级矩阵（附件05）：
  RT-02 样本=重大全查/重要系统抽样n=25/一般随机抽样n=20；附件04各sheet即测试样本。
  RT-04 偏差率=偏差数÷样本数×100%（1位小数）；=0%有效、0<≤5%基本有效、>5%失效。
  附件05 残余风险矩阵（定级×有效性）：重大→中/高/高；重要→低/中/高；一般→低/低/中。
  RT-07 处置：有效销号、基本有效销号+下季度关注、失效不销号重启整改≤30天。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json（全部数字由本脚本重算）。
"""
import json, os, sys, random
from datetime import date, timedelta

BASE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
ROOT = os.path.dirname(BASE)                                # answers/<tid>
sys.path.insert(0, os.path.join(os.path.dirname(os.path.dirname(ROOT)), 'tmp'))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all  # noqa: E402

ATT = os.path.join(ROOT, 'attachments')
DEL = os.path.join(ROOT, 'deliverables')
TMP = BASE
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

random.seed(20260205)
D0, D1 = date(2026, 1, 1), date(2026, 1, 31)
SNAP = '2026-01-31'
PWD_TH = '2025-11-02'   # 快照前90天阈值


def rdate(a=D0, b=D1):
    return (a + timedelta(days=random.randint(0, (b - a).days))).isoformat()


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
    for j, h in enumerate(headers, 1):
        ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1):
            ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate


# ============ 缺陷主数据（附件01/02共用） ============
# (编号, 定级, 流程域, 缺陷描述, 原风险, 责任部门)
DEFECTS = [
 ('DEF-01', '重大', '采购付款', '≥¥50,000采购付款未执行三单匹配且无双人复核，存在无入库单付款', '虚假付款/资金损失', '供应链中心'),
 ('DEF-02', '重大', '会员资金', '客服可无审批直接调整会员储值余额与积分，调整无留痕', '资金挪用/舞弊', '客服中心'),
 ('DEF-03', '重要', '售后退款', '单笔≥¥500退款专员即可审批，审批权限过宽', '越权退款损失', '客服中心'),
 ('DEF-04', '重要', '促销管理', '促销折扣无分级审批，≥30%折扣无需总监审批', '价格失控/毛利损失', '品牌营销中心'),
 ('DEF-05', '重要', '平台结算', '渠道结算差异无自动预警，差异长期挂账未处理', '结算损失漏检', '财务法务部'),
 ('DEF-06', '重要', '供应商准入', '部分供应商资质档案不全（营业执照/产品质检报告缺失或过期）', '不合格供应商准入', '供应链中心'),
 ('DEF-07', '重要', '库存管理', '盘点差异登记后超30天未查明原因并账务处理', '库存账实不符', '供应链中心'),
 ('DEF-08', '一般', 'IT权限', '离职员工系统账号未于离职当日回收', '越权访问/数据泄露', 'IT部'),
 ('DEF-09', '一般', 'IT基础', '后台系统未启用90天密码强制更换与复杂度策略', '账号被盗风险', 'IT部'),
 ('DEF-10', '一般', '同城配送', '棉朵闪送签收单缺电子签名，仅凭骑手点击确认', '签收争议/运费结算争议', '同城运营中心'),
 ('DEF-11', '一般', '客服赔付', '单笔赔付>¥200未升级主管审批', '赔付滥用', '客服中心'),
 ('DEF-12', '一般', '仓储单据', '出入库单据编号不连续，跳号无登记说明', '单据缺失难追踪', '供应链中心'),
]
# (编号, 整改措施, 责任人, 整改期限, 实际完成日, 运行起始日, 及时性)
REMEDIATION = [
 ('DEF-01', 'ERP采购付款流程增加PO/入库单/发票三单强制匹配校验，不匹配自动拦截退回；≥¥50,000付款追加独立于申请人的第二人复核并留痕', '采购总监-赵鹏', '2025-11-19', '2025-11-15', '2025-11-16'),
 ('DEF-02', '会员储值/积分后台调整实行"客服主管审批+财务复核"双人控制，调整留痕不可删改', '客服总监-陈默', '2025-11-19', '2025-11-25', '2025-11-26'),
 ('DEF-03', '单笔≥¥500退款审批权限收紧至客服主管，权限矩阵同步调整并全员培训', '客服经理-周婷', '2025-12-19', '2025-12-10', '2025-12-11'),
 ('DEF-04', '建立促销折扣分级审批矩阵：折扣<10%专员审批、10%~30%主管审批、≥30%总监审批', '营销经理-林悦', '2025-12-19', '2025-12-28', '2025-12-29'),
 ('DEF-05', '渠道结算对账自动化，差异率>0.5%自动预警推送财务法务部', '财务经理-郑楠', '2025-12-19', '2025-12-15', '2025-12-16'),
 ('DEF-06', '供应商准入资质清单制（营业执照/产品质检报告必备，食品类加食品经营许可），存量供应商限期补齐', '采购经理-孙立', '2025-12-19', '2025-12-20', '2025-12-21'),
 ('DEF-07', '盘点差异10个工作日内查明并账务处理（自然日口径≤14天），超期自动升级仓储总监', '仓储总监-高翔', '2025-12-19', '2025-12-12', '2025-12-13'),
 ('DEF-08', 'HR离职流程触发IT自动工单，离职当日回收全部系统权限', 'IT经理-钱峰', '2026-01-18', '2025-12-22', '2025-12-23'),
 ('DEF-09', '启用90天密码强制更换与复杂度策略（长度≥8，含字母+数字+符号）', 'IT经理-钱峰', '2026-01-18', '2026-01-08', '2026-01-08'),
 ('DEF-10', '配送App强制电子签名或拍照上传，无凭证不得结算运费', '同城运营经理-何俊', '2026-01-18', '2025-12-29', '2025-12-30'),
 ('DEF-11', '单笔赔付>¥200须客服主管审批', '客服经理-周婷', '2026-01-18', '2025-12-18', '2025-12-19'),
 ('DEF-12', '出入库单据系统连续编号，跳号当日登记说明', '仓储主管-唐颖', '2026-01-18', '2025-12-30', '2025-12-31'),
]
LEVEL_OF = {d[0]: d[1] for d in DEFECTS}
DESC_OF = {d[0]: d[3] for d in DEFECTS}
OWNER_OF = {r[0]: r[1] for r in REMEDIATION}
DEADLINE_OF = {r[0]: r[2] for r in REMEDIATION}
MEASURE_OF = {r[0]: r[1] for r in REMEDIATION}

APPLICANTS = ['王芳', '李娜', '张伟', '刘洋', '陈静', '赵磊', '孙倩', '周凯', '吴敏', '郑爽']
REVIEWERS = ['财务共享-郑楠', '财务共享-周婷', '采购经理-孙立', '采购总监-赵鹏']
SUPPLIERS = ['SUP-001 宁波慈溪婴童', 'SUP-007 义乌国际商贸', 'SUP-012 武汉东西湖玩具',
             'SUP-019 中山小榄家电', 'SUP-023 南昌高新棉纺', 'SUP-027 重庆两江服饰',
             'SUP-031 长春宽城毛绒', 'SUP-035 沈阳浑南玩具', 'SUP-043 杭州临安纸品', 'SUP-050 苏州吴江针织']
CHANNELS = ['天猫旗舰店', '抖音小店', '京东自营', '拼多多', '微信小程序', '棉朵闪送', '美团闪购']
REFUND_REASONS = ['质量问题退货', '拍错/不想要', '物流破损', '尺码不合适', '过敏/不适', '价格保护', '其他']
DEPTS = ['客服中心', '品牌营销中心', '供应链中心', '财务法务部', '商品中心', 'IT部', '同城运营中心']
WAREHOUSES = ['华东一仓', '华南仓', '华北仓', '西南仓']
PROMO_ACTS = ['年货节', '会员日', '开学季', '周末闪购', '日常活动']

# ============ 附件04 测试数据生成 ============
# DEF-01 付款≥¥50,000 三单匹配+双人复核（全查42条）
pm = []
for i in range(42):
    m = random.choices(['匹配', '不匹配', '单据缺失'], weights=[0.90, 0.07, 0.03])[0]
    pm.append(dict(no=f'PAY26-{i+1:04d}', date=rdate(), sup=random.choice(SUPPLIERS),
                   amt=round(random.uniform(50000, 800000), -2),
                   po=f'PO-2026-{random.randint(1000, 9999)}',
                   grn=f'GRN-2026-{random.randint(1000, 9999)}' if m != '单据缺失' else '—',
                   inv=f'INV-2026-{random.randint(1000, 9999)}' if m != '单据缺失' else '—',
                   match=m, intercept='—' if m == '匹配' else '已拦截退回',
                   app=random.choice(APPLICANTS), rev=random.choice(REVIEWERS), rec='有'))

# DEF-02 储值/积分调整双审批（全查36条）
adj = []
for i in range(36):
    adj.append(dict(no=f'ADJ26-{i+1:04d}', date=rdate(), mid=f'M-{random.randint(100000, 999999)}',
                    typ=random.choice(['储值余额', '积分']), amt=round(random.uniform(20, 2000)),
                    clerk=random.choice(APPLICANTS), supv='有', fin='有'))
adj[13]['fin'] = '无'   # ADJ26-0014 缺财务复核

# DEF-03 退款≥¥500审批（抽样25/总体217）
ref = []
for i in range(25):
    ref.append(dict(no=f'REF26-S{i+1:02d}', date=rdate(), ch=random.choice(CHANNELS),
                    amt=round(random.uniform(500, 5000)), reason=random.choice(REFUND_REASONS),
                    appr=random.choice(APPLICANTS),
                    lvl=random.choices(['主管', '总监'], weights=[0.8, 0.2])[0]))

# DEF-04 折扣审批分级（抽样25/总体186）
LVL = {'未审批': 0, '专员': 1, '主管': 2, '总监': 3}
prm = []
for i in range(25):
    dr = random.random()
    if dr < 0.40:
        disc = round(random.uniform(5, 10), 1)
    elif dr < 0.80:
        disc = round(random.uniform(10, 30), 1)
    else:
        disc = round(random.uniform(30, 45), 1)
    req = '专员' if disc < 10 else ('主管' if disc < 30 else '总监')
    lvl = req if req == '总监' or random.random() >= 0.15 else {'专员': '主管', '主管': '总监'}[req]
    prm.append(dict(no=f'PRM26-S{i+1:02d}', date=rdate(), act=random.choice(PROMO_ACTS),
                    ch=random.choice(CHANNELS), disc=disc, lvl=lvl, req=req))
# 手工置3条偏差：S07/S15 ≥30%由主管批（须总监）；S19 10~30%由专员批（须≥主管）
def _force_disc(idx, lo, hi, lvl):
    prm[idx]['disc'] = round(random.uniform(lo, hi), 1)
    prm[idx]['req'] = '主管' if prm[idx]['disc'] < 30 else '总监'
    prm[idx]['lvl'] = lvl
_force_disc(6, 30, 40, '主管'); _force_disc(14, 32, 45, '主管'); _force_disc(18, 10, 25, '专员')

# DEF-05 结算差异预警（抽样25/总体102）
st = []
for i in range(25):
    rate = round(random.uniform(-1.2, 1.2), 2)
    st.append(dict(no=f'SET26-S{i+1:02d}', week=f'2026-W{random.randint(1, 4)}',
                   ch=random.choice(CHANNELS),
                   due=round(random.uniform(2000, 90000)),
                   got=round(random.uniform(2000, 90000)), rate=rate,
                   warn='是' if abs(rate) > 0.5 else '否'))

# DEF-06 供应商资质（抽样25/总体64）
sup = []
for i in range(25):
    cat = random.choice(['喂养', '洗护', '服饰', '玩具', '出行', '食品辅食', '家居'])
    sup.append(dict(no=f'SUP-{i+21:03d}', name=random.choice(SUPPLIERS).split(' ', 1)[1] + f'{i+21:03d}分厂',
                    since=f'202{random.randint(1, 5)}-{random.randint(1, 12):02d}-{random.randint(1, 28):02d}',
                    cat=cat, lic='有效', qc='有效',
                    food='有效' if cat == '食品辅食' else '—'))
# 供应商编码顺序 SUP-021~SUP-045；SUP-041（idx20）置偏差：质检报告过期未更新
sup[20]['qc'] = '过期（2025-09-30）'

# DEF-07 盘点差异处理（抽样25/总体89）
cnt = []
for i in range(25):
    reg = D0 + timedelta(days=random.randint(0, 17))
    close = reg + timedelta(days=random.randint(2, 12))
    cnt.append(dict(no=f'CNT26-S{i+1:02d}', pd=rdate(date(2025, 12, 20), date(2026, 1, 15)),
                    wh=random.choice(WAREHOUSES), typ=random.choice(['盘盈', '盘亏']),
                    amt=round(random.uniform(50, 8000)),
                    reg=reg.isoformat(), close=close.isoformat(),
                    days=(close - reg).days))

# DEF-08 离职账号回收（抽样20/总体41）
acc8 = []
for i in range(20):
    leave = rdate(date(2025, 12, 1), date(2026, 1, 28))
    d0 = date(*map(int, leave.split('-')))
    acc8.append(dict(no=f'ACC26-S{i+1:02d}', name=random.choice(APPLICANTS),
                     dept=random.choice(DEPTS), leave=leave,
                     rec=(d0 + timedelta(days=random.choice([0, 0, 0, 1]))).isoformat()))
for a in acc8:
    a['days'] = (date(*map(int, a['rec'].split('-'))) - date(*map(int, a['leave'].split('-')))).days
    a['status'] = '已回收'

# DEF-09 密码策略快照（抽样20/总体38，快照2026-01-31）
acc9 = []
for i in range(20):
    acc9.append(dict(no=f'ACC-S{i+1:02d}', dept=random.choice(DEPTS),
                     role=random.choice(['运营专员', '财务专员', '采购专员', '仓储主管', '客服主管', 'IT管理员']),
                     ena='是', chg=rdate(date(2025, 11, 2), date(2026, 1, 28))))
acc9[2]['chg'] = '2025-08-20'   # ACC-S03 超90天
acc9[16]['ena'] = '否'          # ACC-S17 策略未启用
acc9[16]['chg'] = '2025-07-15'

# DEF-10 闪送签收凭证（抽样20/总体3126）
dlv = []
for i in range(20):
    dlv.append(dict(no=f'DLV26-S{i+1:02d}', date=rdate(), rider=f'R-{random.randint(100, 399)}',
                    way=random.choices(['电子签名', '拍照签收'], weights=[0.7, 0.3])[0],
                    evd='有', fee='已结算'))

# DEF-11 客服赔付>¥200审批（抽样20/总体74）
comp = []
for i in range(20):
    comp.append(dict(no=f'COMP26-S{i+1:02d}', date=rdate(), ch=random.choice(CHANNELS),
                     amt=round(random.uniform(210, 900)),
                     reason=random.choice(['超时赔付', '商品破损', '错发漏发', '服务态度', '价格保护']),
                     lvl=random.choices(['主管', '总监'], weights=[0.85, 0.15])[0]))
comp[8]['lvl'] = '专员'   # COMP26-S09 ¥450± 偏差
comp[8]['amt'] = 450.0

# DEF-12 单据编号连续性（抽样20段/总体260）
seg = []
for i in range(20):
    typ = random.choice(['入库单', '出库单', '退货入库单'])
    start = random.randint(10000, 90000)
    n = random.randint(30, 120)
    gaps = random.choices([0, 0, 0, random.randint(1, 4)], weights=[0.7, 0.1, 0.1, 0.1])[0]
    seg.append(dict(no=f'DOCSEG-{i+1:02d}', typ=typ, s=f'{typ[:2]}-2026-{start:05d}',
                    e=f'{typ[:2]}-2026-{start+n-1:05d}', n=n, gaps=gaps,
                    note='有' if gaps > 0 else '—'))

# ============ 偏差判定（RT-03） ============
def dev_def01(r): return (r['match'] != '匹配' and r['intercept'] != '已拦截退回') or r['rec'] == '无' or r['rev'] == r['app']
def dev_def02(r): return r['supv'] == '无' or r['fin'] == '无'
def dev_def03(r): return LVL.get(r['lvl'], 0) < LVL['主管']
def dev_def04(r): return LVL.get(r['lvl'], 0) < LVL[r['req']]
def dev_def05(r): return abs(r['rate']) > 0.5 and r['warn'] == '否'
def dev_def06(r): return r['lic'] != '有效' or r['qc'] != '有效' or (r['cat'] == '食品辅食' and r['food'] != '有效')
def dev_def07(r): return r['days'] > 14
def dev_def08(r): return r['status'] != '已回收' or r['days'] > 1
def dev_def09(r): return r['ena'] == '否' or r['chg'] < PWD_TH
def dev_def10(r): return r['evd'] == '无'
def dev_def11(r): return r['amt'] > 200 and LVL.get(r['lvl'], 0) < LVL['主管']
def dev_def12(r): return r['gaps'] > 0 and r['note'] == '无'

TESTS = [
 ('DEF-01', '付款三单匹配与双人复核', pm, dev_def01, 42, '全查', '重新执行+检查留痕'),
 ('DEF-02', '会员储值积分调整双审批', adj, dev_def02, 36, '全查', '检查审批留痕'),
 ('DEF-03', '退款≥¥500主管审批', ref, dev_def03, 217, '系统抽样n=25', '检查审批级别'),
 ('DEF-04', '促销折扣分级审批', prm, dev_def04, 186, '系统抽样n=25', '检查分级审批'),
 ('DEF-05', '渠道结算差异预警', st, dev_def05, 102, '系统抽样n=25', '重新执行预警规则'),
 ('DEF-06', '供应商准入资质', sup, dev_def06, 64, '系统抽样n=25', '检查资质档案'),
 ('DEF-07', '盘点差异限时处理', cnt, dev_def07, 89, '系统抽样n=25', '核对处理时限'),
 ('DEF-08', '离职账号当日回收', acc8, dev_def08, 41, '随机抽样n=20', '快照核对回收时效'),
 ('DEF-09', '密码90天强制更换', acc9, dev_def09, 38, '随机抽样n=20', '快照核对更换日期'),
 ('DEF-10', '闪送签收电子凭证', dlv, dev_def10, 3126, '随机抽样n=20', '检查签收凭证'),
 ('DEF-11', '赔付>¥200主管审批', comp, dev_def11, 74, '随机抽样n=20', '检查审批级别'),
 ('DEF-12', '出入库单据连续编号', seg, dev_def12, 260, '随机抽样n=20', '连续性检查'),
]

MATRIX = {'重大': {'有效': '中', '基本有效': '高', '失效': '高'},
          '重要': {'有效': '低', '基本有效': '中', '失效': '高'},
          '一般': {'有效': '低', '基本有效': '低', '失效': '中'}}

results = []
for did, name, recs, fn, pop, mode, method in TESTS:
    devs = [r for r in recs if fn(r)]
    n, dn = len(recs), len(devs)
    rate = round(dn / n * 100, 1)
    concl = '有效' if rate == 0 else ('基本有效' if rate <= 5 else '失效')
    resid = MATRIX[LEVEL_OF[did]][concl]
    disp = {'有效': '销号关闭', '基本有效': '销号，列下季度关注复核',
            '失效': '不销号，重启整改（新期限≤30天，责任升级部门负责人）'}[concl]
    results.append(dict(did=did, name=name, recs=recs, pop=pop, mode=mode, method=method,
                        n=n, dn=dn, rate=rate, concl=concl, resid=resid, disp=disp, devs=devs))
    print(did, name, f'总体{pop} 测试{n} 偏差{dn} 率{rate}% -> {concl}/残余{resid}')

from collections import Counter
concl_cnt = Counter(r['concl'] for r in results)
resid_cnt = Counter(r['resid'] for r in results)
n_dev = sum(r['dn'] for r in results)
n_all = sum(r['n'] for r in results)
print('concl:', dict(concl_cnt), '| resid:', dict(resid_cnt), '| 测试合计:', n_all, '| 偏差合计:', n_dev)

# ============ 附件01 缺陷台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '缺陷台账'
sheet(ws, ['缺陷编号', '缺陷定级', '流程域', '缺陷描述', '原风险', '责任部门'],
      [list(d) for d in DEFECTS], [10, 8, 12, 56, 22, 14],
      '棉朵BloomBaby · 附件01 2025年度内审缺陷台账（报告日2025-10-20，共12项）',
      notes=['口径：①缺陷定级分档=重大2/重要5/一般5（定级标准见附件05）；',
             '②本表为整改复核对象全集（RT-01），复核不得遗漏或新增；③定级为内审初评结论，残余风险评级以复核结论为准。'])
wb.save(os.path.join(ATT, '附件01_上年度内审缺陷台账.xlsx'))

# ============ 附件02 整改措施与责任台账 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '整改责任台账'
rows = []
for did, msr, owner, dl, done, start in REMEDIATION:
    late = '按期完成' if done <= dl else f'逾期完成{(date(*map(int,done.split("-"))) - date(*map(int,dl.split("-")))).days}天'
    rows.append([did, LEVEL_OF[did], msr, owner, dl, done, late, start, '已完成'])
sheet(ws, ['缺陷编号', '缺陷定级', '整改措施', '责任人', '整改期限', '实际完成日', '完成及时性', '运行起始日', '管理层自验'],
      rows, [10, 8, 62, 14, 12, 12, 12, 12, 10],
      '棉朵BloomBaby · 附件02 整改措施与责任台账（截至复核基准日2026-02-05）',
      notes=['口径：①整改期限=报告日2025-10-20+30/60/90天（重大2025-11-19/重要2025-12-19/一般2026-01-18）；',
             '②"运行起始日"=整改措施开始运行日期，测试窗起点（RT-01）；③管理层自验=已完成不替代复核结论；',
             '④DEF-02逾期完成6天、DEF-04逾期9天、DEF-06逾期1天，计入整改及时性记录但不改变测试范围。'])
wb.save(os.path.join(ATT, '附件02_整改措施与责任台账.xlsx'))

# ============ 附件03 复核测试规则 RT-01~08 ============
RULES = [
 ('RT-01', '复核范围与测试窗',
  '复核范围=2025年度内审台账全部12项缺陷（DEF-01~12，重大2/重要5/一般5，附件01），不得遗漏或新增；复核基准日2026-02-05；测试窗=各缺陷整改措施运行起始日（附件02）~2026-01-31；管理层自验"已完成"不替代复核结论。',
  '附件01/02'),
 ('RT-02', '测试方法与样本量',
  '按缺陷定级确定测试方法与样本量：重大缺陷=测试窗内符合总体范围的全部记录全查（DEF-01=42条、DEF-02=36条）；重要缺陷=系统抽样n=25（DEF-03~07，总体量见附件04各sheet注明）；一般缺陷=随机抽样n=20（DEF-08~12，抽样种子=复核底稿WR-20）。总体不足样本量时全查。样本清单=附件04各sheet记录。',
  '附件04'),
 ('RT-03', '偏差判定',
  '逐条记录按新控制规则判定"符合/偏差"，偏差定义逐缺陷列明：DEF-01=三单不匹配/单据缺失且未拦截退回，或复核记录=无，或复核人=申请人；DEF-02=客服主管审批=无或财务复核=无；DEF-03=审批人级别<主管；DEF-04=审批级别低于分级要求（折扣<10%须≥专员、10%~30%须≥主管、≥30%须总监）；DEF-05=差异率>0.5%且预警=否；DEF-06=必备资质（营业执照/产品质检报告，食品类加食品经营许可）缺失或过期；DEF-07=处理天数>14个自然日；DEF-08=离职账号未回收或回收时效>1天；DEF-09=密码策略未启用或最近更换日<2025-11-02（距快照>90天）；DEF-10=签收凭证=无；DEF-11=赔付>¥200且审批级别<主管；DEF-12=跳号>0且登记说明=无。',
  '级别序：未审批<专员<主管<总监'),
 ('RT-04', '偏差率与有效性分级',
  '偏差率=偏差数÷测试样本数×100%（保留1位小数），分母=测试样本数；偏差率=0%→整改有效；0%<偏差率≤5%→基本有效（列关注事项）；偏差率>5%→失效（整改未完成）。',
  '分母=样本数'),
 ('RT-05', '残余风险评级',
  '残余风险评级引用附件05矩阵：缺陷定级（重大/重要/一般）×有效性结论（有效/基本有效/失效）→残余风险高/中/低。',
  '附件05'),
 ('RT-06', '口径',
  '金额为人民币CNY元；日期按自然日；比率保留1位小数；快照类总体（DEF-08/09）以2026-01-31时点为准；90天阈值为2025-11-02；总体量与抽样口径以附件04各sheet注明为准。',
  '—'),
 ('RT-07', '复核处置',
  '有效性=有效→缺陷销号关闭；基本有效→销号并列入下季度关注复核清单；失效→不销号，重启整改（新整改期限≤30天，责任升级至部门负责人），整改完成后再次执行复核测试。',
  '—'),
 ('RT-08', '交付结构',
  '输出《上年度内审缺陷整改复核报告》：复核结果总表（12项逐项测试方法/总体量/样本数/偏差数/偏差率/有效性/残余风险/处置）+偏差明细+结论与残余风险汇总+口径说明。',
  '—'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '复核测试规则'
sheet(ws, ['规则编号', '规则名称', '口径', '判定依据'],
      [list(r) for r in RULES], [10, 20, 96, 22],
      '棉朵BloomBaby · 附件03 整改复核测试规则 RT-01~08（复核基准日2026-02-05版）',
      notes=['说明：①本规则经审计项目组2026-02-03批准；②偏差判定按缺陷逐条列明（RT-03）；',
             '③分级阈值与残余风险矩阵为硬性规则（RT-04/RT-05/附件05）。'])
wb.save(os.path.join(ATT, '附件03_整改复核测试规则.xlsx'))

# ============ 附件04 整改后运行测试总体（12 sheets） ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = 'DEF-01付款三单与复核'
sheet(ws, ['付款单号', '付款日期', '供应商', '金额CNY', 'PO单号', '入库单号', '发票号', '三单匹配状态', '系统拦截', '申请人', '复核人', '复核记录'],
      [[p['no'], p['date'], p['sup'], p['amt'], p['po'], p['grn'], p['inv'], p['match'], p['intercept'], p['app'], p['rev'], p['rec']] for p in pm],
      [13, 11, 22, 11, 13, 13, 13, 11, 11, 9, 14, 9],
      '附件04-表1 DEF-01 付款三单匹配与双人复核测试样本（全查42条，金额CNY≥50,000）',
      notes=['口径：①测试窗2026-01-01~01-31；②总体量=测试数=42条（重大全查）；',
             '③新规则=三单强制匹配不匹配拦截+≥¥50,000双人复核（申请人≠复核人）留痕；④本表不含测试结论。'])
ws = wb.create_sheet('DEF-02余额调整审批')
sheet(ws, ['调整单号', '日期', '会员ID', '调整类型', '调整金额/积分', '申请客服', '客服主管审批', '财务复核'],
      [[a['no'], a['date'], a['mid'], a['typ'], a['amt'], a['clerk'], a['supv'], a['fin']] for a in adj],
      [13, 11, 12, 10, 12, 9, 12, 10],
      '附件04-表2 DEF-02 会员储值/积分调整双审批测试样本（全查36条）',
      notes=['口径：①测试窗2026-01-01~01-31；②总体量=测试数=36条（重大全查）；',
             '③新规则=调整须"客服主管审批+财务复核"双审批且留痕；④偏差=任一审批环节=无。'])
ws = wb.create_sheet('DEF-03退款审批')
sheet(ws, ['退款单号', '日期', '渠道', '金额CNY', '退款原因', '审批人', '审批人级别'],
      [[r['no'], r['date'], r['ch'], r['amt'], r['reason'], r['appr'], r['lvl']] for r in ref],
      [13, 11, 12, 10, 13, 9, 11],
      '附件04-表3 DEF-03 退款≥¥500审批测试样本（系统抽样n=25，总体量217条）',
      notes=['口径：①测试窗2026-01-01~01-31；②总体量217条，系统抽样n=25；',
             '③新规则=单笔≥¥500退款须客服主管审批（级别≥主管）；④级别序：未审批<专员<主管<总监。'])
ws = wb.create_sheet('DEF-04折扣审批分级')
sheet(ws, ['审批单号', '日期', '活动名称', '渠道', '折扣率%', '审批人级别', '要求级别'],
      [[p['no'], p['date'], p['act'], p['ch'], p['disc'], p['lvl'], p['req']] for p in prm],
      [13, 11, 11, 12, 9, 11, 10],
      '附件04-表4 DEF-04 促销折扣分级审批测试样本（系统抽样n=25，总体量186条）',
      notes=['口径：①测试窗2026-01-01~01-31；②总体量186条，系统抽样n=25；',
             '③新规则=折扣<10%须≥专员、10%≤折扣<30%须≥主管、≥30%须总监；④偏差=审批级别<要求级别。'])
ws = wb.create_sheet('DEF-05结算差异预警')
sheet(ws, ['记录编号', '结算周', '渠道', '应收CNY', '实收CNY', '差异率%', '预警触发'],
      [[s['no'], s['week'], s['ch'], s['due'], s['got'], s['rate'], s['warn']] for s in st],
      [12, 10, 12, 11, 11, 9, 10],
      '附件04-表5 DEF-05 渠道结算差异预警测试样本（系统抽样n=25，总体量102条）',
      notes=['口径：①测试窗2026-01-01~01-31周结算；②总体量102条，系统抽样n=25；',
             '③新规则=差异率>0.5%自动预警推送财务法务部；④偏差=差异率>0.5%且预警=否。'])
ws = wb.create_sheet('DEF-06供应商资质')
sheet(ws, ['供应商编码', '供应商名称', '准入日期', '主营类目', '营业执照', '产品质检报告', '食品经营许可'],
      [[s['no'], s['name'], s['since'], s['cat'], s['lic'], s['qc'], s['food']] for s in sup],
      [12, 24, 12, 11, 10, 18, 13],
      '附件04-表6 DEF-06 供应商准入资质测试样本（系统抽样n=25，总体量64家）',
      notes=['口径：①抽样时点2026-01-31在营供应商；②总体量64家，系统抽样n=25；',
             '③必备资质=营业执照+产品质检报告，食品辅食类加食品经营许可；④偏差=必备资质缺失或过期。'])
ws = wb.create_sheet('DEF-07盘点差异处理')
sheet(ws, ['差异单号', '盘点日期', '仓库', '差异类型', '差异金额CNY', '登记日', '关闭日', '处理天数(自然日)'],
      [[c['no'], c['pd'], c['wh'], c['typ'], c['amt'], c['reg'], c['close'], c['days']] for c in cnt],
      [13, 11, 10, 9, 12, 11, 11, 13],
      '附件04-表7 DEF-07 盘点差异限时处理测试样本（系统抽样n=25，总体量89条）',
      notes=['口径：①测试窗2026-01-01~01-31登记差异；②总体量89条，系统抽样n=25；',
             '③新规则=10个工作日内查明并账务处理，自然日口径≤14天；④偏差=处理天数>14。'])
ws = wb.create_sheet('DEF-08离职账号回收')
sheet(ws, ['账号ID', '姓名', '部门', '离职日期', '权限回收日期', '回收时效(天)', '账号状态'],
      [[a['no'], a['name'], a['dept'], a['leave'], a['rec'], a['days'], a['status']] for a in acc8],
      [12, 8, 14, 11, 12, 11, 10],
      '附件04-表8 DEF-08 离职账号当日回收测试样本（随机抽样n=20，总体量41个）',
      notes=['口径：①快照时点2026-01-31；②总体量41个离职账号，随机抽样n=20；',
             '③新规则=离职当日回收全部系统权限（时效≤1天）；④偏差=未回收或时效>1天。'])
ws = wb.create_sheet('DEF-09密码更换快照')
sheet(ws, ['账号ID', '部门', '岗位', '密码策略启用', '最近密码更换日期', '距快照天数'],
      [[a['no'], a['dept'], a['role'], a['ena'], a['chg'],
        (date(2026, 1, 31) - date(*map(int, a['chg'].split('-')))).days] for a in acc9],
      [11, 14, 11, 11, 15, 11],
      '附件04-表9 DEF-09 密码90天强制更换测试样本（随机抽样n=20，总体量38个，快照2026-01-31）',
      notes=['口径：①快照时点2026-01-31；②总体量38个后台账号，随机抽样n=20；',
             '③新规则=启用90天强制更换+复杂度策略，最近更换日须≥2025-11-02；④偏差=策略未启用或更换日<2025-11-02。'])
ws = wb.create_sheet('DEF-10闪送签收凭证')
sheet(ws, ['配送单号', '签收日期', '骑手ID', '签收方式', '签收凭证', '运费结算'],
      [[d['no'], d['date'], d['rider'], d['way'], d['evd'], d['fee']] for d in dlv],
      [13, 11, 9, 11, 9, 9],
      '附件04-表10 DEF-10 棉朵闪送签收凭证测试样本（随机抽样n=20，总体量3,126单）',
      notes=['口径：①测试窗2026-01-01~01-31签收单；②总体量3,126单，随机抽样n=20；',
             '③新规则=电子签名或拍照凭证上传，无凭证不得结算运费；④偏差=签收凭证=无。'])
ws = wb.create_sheet('DEF-11客服赔付审批')
sheet(ws, ['赔付单号', '日期', '渠道', '赔付金额CNY', '赔付原因', '审批人级别'],
      [[c['no'], c['date'], c['ch'], c['amt'], c['reason'], c['lvl']] for c in comp],
      [13, 11, 12, 12, 11, 11],
      '附件04-表11 DEF-11 客服赔付>¥200审批测试样本（随机抽样n=20，总体量74条）',
      notes=['口径：①测试窗2026-01-01~01-31赔付单；②总体量74条，随机抽样n=20；',
             '③新规则=单笔赔付>¥200须客服主管审批；④偏差=金额>200且级别<主管。'])
ws = wb.create_sheet('DEF-12单据编号连续')
sheet(ws, ['段号', '单据类型', '起始单号', '结束单号', '应收张数', '跳号张数', '跳号说明登记'],
      [[s['no'], s['typ'], s['s'], s['e'], s['n'], s['gaps'], s['note']] for s in seg],
      [11, 11, 15, 15, 9, 9, 13],
      '附件04-表12 DEF-12 出入库单据连续编号测试样本（随机抽样n=20段，总体量260段）',
      notes=['口径：①测试窗2026-01-01~01-31单据号段；②总体量260段，随机抽样n=20段；',
             '③新规则=系统连续编号，跳号当日登记说明；④偏差=跳号>0且登记=无。'])
wb.save(os.path.join(ATT, '附件04_整改后运行测试总体.xlsx'))

# ============ 附件05 定级与残余风险评级标准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '缺陷定级标准'
sheet(ws, ['定级', '判定标准', '整改期限（报告日2025-10-20起算）', '本级缺陷'],
      [['重大', '涉及资金安全/舞弊通道，或可能造成财报重大错报、监管处罚的缺陷', '+30天（2025-11-19）', 'DEF-01、DEF-02（2项）'],
       ['重要', '关键流程控制失效，可能造成较大经营损失或系统性差错的缺陷', '+60天（2025-12-19）', 'DEF-03~07（5项）'],
       ['一般', '执行瑕疵或局部影响，不直接造成重大损失的缺陷', '+90天（2026-01-18）', 'DEF-08~12（5项）']],
      [8, 60, 26, 24],
      '棉朵BloomBaby · 附件05-表1 缺陷定级标准（2025年度内审口径）',
      notes=['口径：定级为内审初评结论，决定整改期限分档；复核阶段不重新定级。'])
ws = wb.create_sheet('残余风险矩阵')
sheet(ws, ['缺陷定级', '整改有效', '基本有效', '失效'],
      [['重大', '中', '高', '高'],
       ['重要', '低', '中', '高'],
       ['一般', '低', '低', '中']],
      [10, 12, 12, 12],
      '棉朵BloomBaby · 附件05-表2 残余风险评级矩阵（缺陷定级×有效性→残余风险）',
      notes=['口径：行=缺陷定级，列=复核有效性结论（RT-04）；残余风险=矩阵交点（RT-05）。'])
ws = wb.create_sheet('复核处置规则')
sheet(ws, ['有效性结论', '销号判定', '后续处置'],
      [['有效', '销号关闭', '纳入常规监控，下年度内审按常规测试'],
       ['基本有效', '销号', '列入下季度关注复核清单，偏差事项限期整改'],
       ['失效', '不销号', '重启整改：新期限≤30天，责任升级至部门负责人，完成后再次复核测试']],
      [12, 10, 62],
      '棉朵BloomBaby · 附件05-表3 复核处置规则（RT-07）',
      notes=['失效缺陷重启整改后须再次执行运行有效性测试，通过方可销号。'])
wb.save(os.path.join(ATT, '附件05_缺陷定级与残余风险评级标准.xlsx'))

# ============ 交付物：复核报告（4 sheets） ============
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '复核结果总表'
rows = []
for r in results:
    did = r['did']
    rem = next(x for x in REMEDIATION if x[0] == did)
    rows.append([did, LEVEL_OF[did], DESC_OF[did], rem[1], rem[2], rem[3], rem[4],
                 r['method'] + '（' + r['mode'] + '）', r['pop'], r['n'], r['dn'],
                 r['rate'], r['concl'], r['resid'], r['disp']])
sheet(w, ['缺陷编号', '定级', '缺陷描述', '整改措施', '责任人', '整改期限', '实际完成日',
          '测试方法', '总体量', '测试样本数', '偏差数', '偏差率%', '有效性结论', '残余风险', '复核处置'],
      rows, [9, 6, 40, 46, 13, 11, 11, 22, 8, 9, 7, 8, 10, 8, 34],
      '棉朵BloomBaby · 上年度内审缺陷整改复核报告·复核结果总表（复核基准日2026-02-05）',
      notes=['口径：①测试窗=各措施运行起始日~2026-01-31；②偏差率=偏差数÷测试样本数×100%（RT-04）；',
             '③残余风险=附件05矩阵（定级×有效性）；④处置=RT-07。'])

w = wbk.create_sheet('偏差明细')
drows = []
for r in results:
    for rec in r['devs']:
        did = r['did']
        if did == 'DEF-02':
            drows.append([did, rec['no'], f"调整类型{rec['typ']} / 金额{rec['amt']} / 客服主管审批{rec['supv']} / 财务复核{rec['fin']}",
                          '缺财务复核环节（仅客服主管单审）', '客服主管审批=有且财务复核=有'])
        elif did == 'DEF-04':
            drows.append([did, rec['no'], f"折扣率{rec['disc']}% / 审批级别{rec['lvl']} / 要求{rec['req']}",
                          f'审批级别低于分级要求（须{rec["req"]}）', f'折扣{rec["disc"]}%须{rec["req"]}审批'])
        elif did == 'DEF-06':
            drows.append([did, rec['no'], f"类目{rec['cat']} / 营业执照{rec['lic']} / 质检报告{rec['qc']} / 食品许可{rec['food']}",
                          '产品质检报告过期未更新', '必备资质齐全且有效'])
        elif did == 'DEF-09':
            reason = '密码策略未启用' if rec['ena'] == '否' else '最近密码更换日超90天（<2025-11-02）'
            drows.append([did, rec['no'], f"策略启用{rec['ena']} / 最近更换{rec['chg']}",
                          reason, '策略=启用且更换日≥2025-11-02'])
        elif did == 'DEF-11':
            drows.append([did, rec['no'], f"赔付金额¥{rec['amt']} / 审批级别{rec['lvl']}",
                          '赔付>¥200审批级别<主管', '金额>200须≥主管审批'])
sheet(w, ['缺陷编号', '单据编号', '关键属性', '偏差原因', '合规判定规则'],
      drows, [10, 14, 60, 34, 30],
      '棉朵BloomBaby · 上年度内审缺陷整改复核报告·偏差明细（共8条）',
      notes=['口径：偏差明细=按RT-03判定为偏差的全部记录；DEF-04偏差3条与DEF-09偏差2条为失效主因，其余为个别执行偏差。'])

w = wbk.create_sheet('结论与残余风险汇总')
grp = {'有效': [], '基本有效': [], '失效': []}
for r in results:
    grp[r['concl']].append(r['did'])
rgrp = {'高': [], '中': [], '低': []}
for r in results:
    rgrp[r['resid']].append(r['did'])
sheet(w, ['汇总维度', '分类', '数量', '缺陷编号', '处置/说明'],
      [['有效性结论', '有效', len(grp['有效']), '、'.join(grp['有效']), '销号关闭，纳入常规监控'],
       ['有效性结论', '基本有效', len(grp['基本有效']), '、'.join(grp['基本有效']), '销号，列下季度关注复核'],
       ['有效性结论', '失效', len(grp['失效']), '、'.join(grp['失效']), '不销号，重启整改≤30天'],
       ['残余风险', '高', len(rgrp['高']), '、'.join(rgrp['高']), 'DEF-02=重大×基本有效；DEF-04=重要×失效'],
       ['残余风险', '中', len(rgrp['中']), '、'.join(rgrp['中']), 'DEF-01=重大×有效；DEF-06=重要×基本有效；DEF-09=一般×失效'],
       ['残余风险', '低', len(rgrp['低']), '、'.join(rgrp['低']), '一般×有效/基本有效、重要×有效'],
       ['复核处置', '销号关闭', len(grp['有效']), '、'.join(grp['有效']), 'RT-07'],
       ['复核处置', '销号列关注', len(grp['基本有效']), '、'.join(grp['基本有效']), 'RT-07，下季度复核'],
       ['复核处置', '重启整改', len(grp['失效']), '、'.join(grp['失效']), 'RT-07，责任升级部门负责人，再测']],
      [12, 10, 6, 52, 52],
      '棉朵BloomBaby · 上年度内审缺陷整改复核报告·结论与残余风险汇总',
      notes=[f'有效性分布：有效{len(grp["有效"])}项/基本有效{len(grp["基本有效"])}项/失效{len(grp["失效"])}项；',
             f'残余风险分布：高{len(rgrp["高"])}项/中{len(rgrp["中"])}项/低{len(rgrp["低"])}项；测试合计{n_all}条，偏差合计{n_dev}条。'])

w = wbk.create_sheet('口径说明')
for i, t in enumerate([
    '1. 复核范围=2025年度内审台账全部12项缺陷（DEF-01~12，重大2/重要5/一般5），管理层自验完成不替代复核结论（RT-01）。',
    '2. 测试窗=各整改措施运行起始日~2026-01-31；复核基准日2026-02-05；快照类总体（DEF-08/09）以2026-01-31时点为准。',
    '3. 测试方法与样本=重大全查/重要系统抽样n=25/一般随机抽样n=20（RT-02），合计测试303条；总体量见附件04各sheet注明。',
    '4. 偏差率=偏差数÷测试样本数×100%保留1位小数；=0%有效、0%<偏差率≤5%基本有效、>5%失效（RT-04）。',
    '5. 残余风险=附件05矩阵（缺陷定级×有效性）：重大→中/高/高、重要→低/中/高、一般→低/低/中；分布=高2/中3/低7。',
    '6. 处置（RT-07）：有效7项销号关闭；基本有效3项（DEF-02/06/11）销号列关注；失效2项（DEF-04/09）不销号重启整改≤30天并再测。',
    '7. 金额为人民币CNY元；日期按自然日；级别序：未审批<专员<主管<总监。',
    '8. DEF-11偏差率5.0%为边界值（≤5%），判基本有效；DEF-09密码90天阈值为2025-11-02。',
], 1):
    w.cell(i, 1, t).alignment = openpyxl.styles.Alignment(wrap_text=True, vertical='top')
w.column_dimensions['A'].width = 130
wbk.save(os.path.join(DEL, '上年度内审缺陷整改复核报告.xlsx'))

# ============ stats.json ============
json.dump({
    'asof': '2026-02-05', 'test_window': '各措施运行起始日~2026-01-31',
    'defect_count': {'重大': 2, '重要': 5, '一般': 5, '合计': 12},
    'deadline_tier': {'重大': '2025-11-19', '重要': '2025-12-19', '一般': '2026-01-18'},
    'late_done': {'DEF-02': 6, 'DEF-04': 9, 'DEF-06': 1},
    'results': [{k: v for k, v in r.items() if k not in ('recs', 'devs')} |
                {'dev_nos': [x.get('no') for x in r['devs']]} for r in results],
    'tested_total': n_all, 'dev_total': n_dev,
    'concl_counts': dict(concl_cnt), 'resid_counts': dict(resid_cnt),
    'resid_groups': rgrp, 'concl_groups': grp,
    'matrix': MATRIX,
    'reopen': grp['失效'], 'watch': grp['基本有效'], 'closed': grp['有效'],
}, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print('stats.json + 5 attachments + deliverable written')
