#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037511327420214 内部控制与审计工作流 > 验证控制整改效果（P1，meta_hit=true）
场景：棉朵BloomBaby 会员积分与价格引擎系统（MPE-CORE v1.0）2026-03-01 全量上线，
内审部在上线后首个完整运行月（测试窗 2026-03-02~03-31，30 天）执行控制有效性验证：
ITGC 层（权限矩阵/生产变更管理/接口日志与告警）+ 业务层（积分发放/积分核销/价格规则命中）
双层测试。与同 s3 姊妹题差异：本题=新系统上线验证（新控制实施有效性），
姊妹题分别做存量缺陷整改复核与门店 POS 整改验证。

6 控制点 / 偏差 8 条 / 测试数 292：
  ITGC-01 权限矩阵（全查52）偏差2→3.8%基本有效；ITGC-02 变更管理（全查36）偏差0→0%有效；
  ITGC-03 接口日志（分层抽样56）偏差2→3.6%基本有效；
  BIZ-01 积分发放（分层抽样50）偏差1→2.0%基本有效；BIZ-02 积分核销（分层抽样48）偏差0→0%有效；
  BIZ-03 价格规则命中（分层抽样50）偏差3→6.0%>5%控制失效→退回整改。

输入：无外部输入；产出 attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有 golden 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys, random
from datetime import date, datetime, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037511327420214")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

random.seed(14214)

# ============ 时间轴常量 ============
GO_LIVE = '2026-03-01'                 # 系统全量上线日（测试窗排除）
W0, W1 = date(2026, 3, 2), date(2026, 3, 31)   # 测试窗=上线后首个完整自然月30天
SPAN = (W1 - W0).days
def rdate(): return W0 + timedelta(days=random.randint(0, SPAN))
def rtime():
    return datetime.combine(rdate(), datetime.min.time()).replace(
        hour=random.randint(8, 22), minute=random.choice([5, 15, 20, 30, 40, 50]))

# ============ 业务规则常量（附件04基准，golden口径唯一来源） ============
LEVELS = ['普通会员', '银卡', '金卡', '黑卡']
LEVEL_DISC = {'普通会员': None, '银卡': 0.98, '金卡': 0.95, '黑卡': 0.90}
MEMBER_DAYS = {8, 18, 28}                       # 每月会员日
VENUE0, VENUE1 = date(2026, 3, 16), date(2026, 3, 22)   # 开学季会场期
BOOST0, BOOST1 = date(2026, 3, 16), date(2026, 3, 22)   # 积分加倍期（同会场期）
FLASH_WINDOWS = [(10, 0, 12, 0), (20, 0, 22, 0)]        # 每日秒杀时段
POINTS_RATE, POINTS_BOOST, POINTS_CAP = 1.0, 2.0, 5000  # 基础倍率/加倍倍率/单笔上限
PT_VALUE = 0.01                                # 1积分=¥0.01
REVIEW_FLOOR = date(2025, 12, 31)               # 权限复核≥90天（基准日03-31）
POP_IFACE = 168000                             # 接口调用总体（8接口×30天）
POP_ISSUE, POP_REDEEM, POP_PRICE = 17942, 9186, 27540  # 业务总体

CATS = ['纸尿裤', '奶粉', '辅食', '童装', '喂养用品', '洗护清洁', '寝具', '出行装备', '玩具', '孕产用品']
PRICES = [39, 59, 69, 89, 99, 129, 159, 189, 199, 229, 259, 299, 300, 399, 459]
COUPONS = [5, 10, 15, 20, 30]
COUPON_SCOPES = CATS + ['全场']

NAMES = ['王芳', '李娜', '张伟', '刘洋', '陈静', '赵磊', '孙倩', '周凯', '吴敏', '郑爽',
         '何俊', '唐颖', '林悦', '赵琪', '吴桐', '郑好', '高翔', '苏敏', '罗成', '沈青',
         '顾北', '孟瑶', '韩雪', '程野', '曹阳', '袁琪', '邓超', '许晴', '傅斌', '潘越',
         '董琳', '袁红', '蔡明', '潘霜', '董强', '袁静', '蔡宇', '潘桐', '董悦', '袁峰',
         '蔡琳', '潘杉', '董岩', '袁洁', '蔡颖', '潘琪', '董森', '袁航', '蔡雨', '潘昊',
         '沈越', '顾岩', '孟晴', '韩越']

DEPTS = ['信息技术部', '商品价格部', '会员运营部', '客服中心', '财务共享中心', '供应链中心', '品牌营销中心']

# ============ 角色权限矩阵（附件04 Sheet3，ITGC-01判定基准） ============
PERM_ITEMS = ['价格规则配置-测试', '价格规则配置-生产', '价格规则查询',
              '积分规则配置-测试', '积分规则配置-生产', '积分规则查询',
              '积分人工调整-≤5000', '积分人工调整->5000',
              '会员等级查询', '会员标签配置-测试', '工单积分补发-≤200',
              '接口日志查看', '变更单提交', '变更单审批', '报表导出']
ROLE_PERMS = {
    '系统管理员': PERM_ITEMS[:],
    '价格运营经理': ['价格规则配置-测试', '价格规则配置-生产', '价格规则查询', '变更单提交'],
    '价格运营专员': ['价格规则配置-测试', '价格规则查询'],
    '积分运营经理': ['积分规则配置-测试', '积分规则配置-生产', '积分规则查询',
                    '积分人工调整-≤5000', '积分人工调整->5000', '变更单提交'],
    '积分运营专员': ['积分规则查询', '积分人工调整-≤5000'],
    '会员运营专员': ['会员等级查询', '会员标签配置-测试'],
    '客服主管': ['积分人工调整-≤5000', '工单积分补发-≤200', '积分规则查询'],
    '数据分析师': ['价格规则查询', '积分规则查询', '报表导出'],
    '财务复核': ['积分规则查询', '报表导出', '接口日志查看'],
}
# (部门, 角色, 数量) 合计52
STAFF_PLAN = [
    ('信息技术部', '系统管理员', 3), ('信息技术部', '数据分析师', 2),
    ('商品价格部', '价格运营经理', 3), ('商品价格部', '价格运营专员', 8), ('商品价格部', '数据分析师', 1),
    ('会员运营部', '积分运营经理', 2), ('会员运营部', '积分运营专员', 5), ('会员运营部', '会员运营专员', 4),
    ('客服中心', '客服主管', 4), ('客服中心', '积分运营专员', 2), ('客服中心', '数据分析师', 2),
    ('财务共享中心', '财务复核', 4), ('财务共享中心', '数据分析师', 2),
    ('供应链中心', '财务复核', 2), ('供应链中心', '数据分析师', 2),
    ('品牌营销中心', '会员运营专员', 2), ('品牌营销中心', '数据分析师', 4),
]
assert sum(c for _, _, c in STAFF_PLAN) == 52

# ============ 关键接口清单（附件04 Sheet4 / ITGC-03总体） ============
IFACES = [
    ('IF-ORD-01', '订单完结事件推送', 620), ('IF-PTS-01', '积分发放回执', 620),
    ('IF-PTS-02', '积分核销请求', 310), ('IF-PTS-03', '积分余额查询', 2400),
    ('IF-PRC-01', '价格试算', 950), ('IF-PRC-02', '价格规则同步', 40),
    ('IF-MEM-01', '会员等级同步', 180), ('IF-LOG-01', '审计日志归档', 480),
]
assert sum(d for _, _, d in IFACES) * 30 == POP_IFACE

# =====================================================
# xlsx 写表助手
# =====================================================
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

# =====================================================
# 附件01 系统上线与控制点清单
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '系统概况'
sheet(ws, ['项目', '内容'], [
    ['系统名称', '会员积分与价格引擎系统（MPE-CORE）v1.0.0'],
    ['上线方式', '2026-02-24 灰度（5%流量）→ 2026-03-01 全量切换'],
    ['验证测试窗', '2026-03-02 ~ 2026-03-31（上线后首个完整自然月，共30天；排除上线日03-01）'],
    ['业务范围', '棉朵BloomBaby 主站（APP/小程序）+ 棉朵闪送/棉朵同城速配（同城即时零售）会员交易'],
    ['业务量级', '会员约52.6万；测试窗日均订单约920单、日均积分发放约598笔、日均核销申请约306笔'],
    ['验证依据', '上线准入要求「上线后首月控制有效性验证」+ 内审计划 IA-2026-04'],
    ['验证执行', '内部审计部内审经理牵头，IT/会员运营/商品价格/客服责任部门配合'],
    ['报告出具日', '2026-04-10'],
], [18, 90], '棉朵BloomBaby · 会员积分与价格引擎系统上线与控制有效性验证——系统概况')

ws2 = wb.create_sheet('控制点清单')
CPS = [
    ['ITGC-01', 'ITGC', '系统权限矩阵控制',
     '价格/积分规则配置与人工调整权限按角色矩阵授权，无越权配置',
     '期末权限账号快照全量（2026-03-31）', '全查', 52,
     '信息技术部', 'IT运营经理-吴桐', '内审部-内审经理'],
    ['ITGC-02', 'ITGC', '生产变更管理控制',
     '生产环境变更经审批+测试环境验证+UAT签署+双人复核后方可上线；紧急变更24h内补审',
     '测试窗内生产变更单全查', '全查', 36,
     '信息技术部', '变更管理员-郑好', '内审部-内审经理'],
    ['ITGC-03', 'ITGC', '接口日志与告警控制',
     '8个关键接口调用日志完整留存≥180天，关键字段齐全，异常调用自动告警',
     '8接口测试窗全部调用记录分层抽样', '分层随机抽样', 56,
     '信息技术部', '平台运维-高翔', '内审部-内审经理'],
    ['BIZ-01', '业务', '积分自动发放控制',
     '订单完结按规则自动发放积分：实付基数×适用倍数，单笔上限5,000积分',
     '测试窗积分发放明细分层抽样', '分层随机抽样', 50,
     '会员运营部', '会员运营经理-苏敏', '内审部-内审经理'],
    ['BIZ-02', '业务', '积分核销校验控制',
     '核销前校验余额/有效期/适用标的/≤订单实付50%比例，违规申请拦截',
     '测试窗核销申请（含拦截）分层抽样', '分层随机抽样', 48,
     '客服中心', '客服运营主管-唐颖', '内审部-内审经理'],
    ['BIZ-03', '业务', '价格规则命中控制',
     '多规则命中按P1>P2>P3>P5优先级取价，券-秒杀互斥、会员日资格校验',
     '测试窗成交订单行分层抽样', '分层随机抽样', 50,
     '商品价格部', '价格运营经理-罗成', '内审部-内审经理'],
]
sheet(ws2, ['控制点编号', '层别', '控制点名称', '控制目标', '测试总体', '样本方式', '测试数', '责任部门', '责任人', '复核人'],
      CPS, [10, 8, 18, 52, 30, 12, 8, 12, 20, 16],
      '棉朵BloomBaby · MPE系统上线后控制有效性验证——控制点清单（6项，ITGC层3项+业务层3项）')

ws3 = wb.create_sheet('双层验证安排')
sheet(ws3, ['层别', '控制点', '验证重点', '测试方式', '计划完成'], [
    ['ITGC层', 'ITGC-01/02/03', '权限越权、变更绕行、日志缺失与告警遗漏', '全查+分层抽样（置信度95%）', '2026-04-03'],
    ['业务层', 'BIZ-01/02/03', '积分多发/少发、核销越权、价格规则错配与违规让利', '分层抽样（置信度95%）', '2026-04-07'],
    ['汇总', '全部6项', '偏差率分级（=0%有效/(0,5%]基本有效/>5%失效）+失效退回整改', '双层测试结果总表+偏差明细+分层结论', '2026-04-10'],
], [10, 18, 46, 30, 14], '棉朵BloomBaby · 双层验证安排')
wb.save(os.path.join(ATT, '附件01_系统上线与控制点清单.xlsx'))

# =====================================================
# 附件02 控制有效性测试规则 VT-01~08
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active
VT = [
    ['VT-01', '测试范围',
     '验证范围=附件01全部6项控制点（ITGC层3项+业务层3项），全部纳入测试；测试窗=2026-03-02~2026-03-31；排除上线日2026-03-01数据、内部测试账号（U-TEST前缀）、员工内购单。'],
    ['VT-02', '总体与样本',
     '总体界定：ITGC-01=期末权限账号快照全量52个；ITGC-02=测试窗内生产变更单36张；ITGC-03=8个关键接口测试窗全部调用日志（约168,000次）；BIZ-01=测试窗积分发放明细17,942笔；BIZ-02=测试窗核销申请9,186笔（含拦截）；BIZ-03=测试窗成交订单行27,540行。样本：ITGC-01/02全查不抽样；ITGC-03/BIZ-01/02/03按总体特征分层随机抽样——接口按8接口分层每接口7条共56条、积分发放按活动标记分层50条、核销按标的类型分层48条、价格命中按命中规则组合分层50条；抽样置信度95%，可容忍偏差率5%（与VT-04分级阈值一致）。'],
    ['VT-03', '偏差判定',
     '逐控制偏差定义（判定基准=附件04）：①ITGC-01偏差=授权权限项超出角色权限矩阵允许范围，或最近权限复核日期<2025-12-31（90天），或已离职/停用账号仍保留授权权限；②ITGC-02偏差=变更审批缺失/审批不通过、测试环境验证未通过、UAT未签署、复核人缺失或与上线操作人/申请人同人、紧急变更24h内未事后补审；③ITGC-03偏差=调用成功但关键字段（接口编号/关联单号/调用时间）缺失，或调用失败/超时未触发告警，或日志归档留存<180天；④BIZ-01偏差=实发积分≠规则应发积分（应发=min(实付基数×适用倍数,5000)，倍数取1.0常规/2.0加倍期），或应发>0未发放；⑤BIZ-02偏差=核销成功但违反四规则（积分≤可用余额、批次未过期、标的∈{实物商品,运费险}、抵扣≤订单实付50%）；违规申请被系统拦截不算偏差；⑥BIZ-03偏差=引擎成交单价≠按规则矩阵重算应成交单价（基准价=P1>P2>P3>P5最高优先级命中规则价，券仅非秒杀且标的匹配时抵扣），含券叠加秒杀、非会员日误用会员折扣、双命中取价优先级错误。'],
    ['VT-04', '偏差率与分级',
     '偏差率=偏差数÷测试数×100%，保留1位小数，分母=测试数；结论分级：偏差率=0%→控制有效；0%<偏差率≤5%→基本有效（关注）；偏差率>5%→控制失效。'],
    ['VT-05', '口径说明',
     '①金额单位=人民币元，保留2位小数；积分单位=积分，1积分=¥0.01；②时间口径=北京时间；③百分比保留1位小数；④抽样置信度95%，可容忍偏差率5%；⑤「应发/应成交」均须由测试人员按附件04基准从原始字段独立重算，不得直接采用系统自报值；⑥已冲正/作废记录不纳入测试总体。'],
    ['VT-06', '边界与排除',
     '①测试窗外数据（含上线日2026-03-01、灰度期）不纳入；②内部测试账号（账号编号U-TEST前缀）、员工内购单不纳入；③ITGC-03抽样仅覆盖附件04列明的8个关键接口，非关键接口日志不在本次验证范围；④BIZ-02总体含成功与拦截两类申请，拦截记录用于验证控制拦截有效性；⑤价格命中总体=成交订单行（SKU×订单粒度），同一订单多行分别判定。'],
    ['VT-07', '失效处理',
     '偏差率>5%的控制判定为控制失效：退回责任部门限期整改（重要缺陷90日/一般缺陷180日，责任人+复核人签认），整改完成后于下一测试窗（2026-04）再次执行有效性测试；偏差率(0,5%]的控制列为基本有效（关注），纳入下一测试窗复核；偏差率=0%的控制维持运行并纳入常规监控。'],
    ['VT-08', '交付结构',
     '输出《会员积分与价格引擎系统控制有效性验证报告》xlsx，须含四表：①双层测试结果总表（6控制点：层别/测试数/偏差数/偏差率/测试结论，含层别小计与合计）；②偏差明细（全部偏差记录：编号/控制点/记录编号/偏差描述/偏差原因/缺陷定级/责任人与整改建议）；③分层结论汇总（ITGC层与业务层分别按有效/基本有效/失效分组）；④口径说明。'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], VT, [10, 16, 110],
      '棉朵BloomBaby · MPE系统上线后控制有效性验证——《控制有效性测试规则》（VT-01~08，2026-03-15版）',
      notes=['口径说明：VT-03偏差判定为唯一判定依据；「应发/应成交」须按附件04基准独立重算。'])
wb.save(os.path.join(ATT, '附件02_控制有效性测试规则.xlsx'))

# =====================================================
# 附件03 上线后运行测试总体（6 sheet）
# =====================================================
wb = openpyxl.Workbook()

# ---------- ITGC-01 权限账号快照（52条全查，期末快照2026-03-31） ----------
ws = wb.active; ws.title = 'ITGC01_权限账号快照'
# 生成52个账号
def pick_perms(role, rng):
    allowed = ROLE_PERMS[role]
    n = min(len(allowed), rng.randint(1, 3) if role != '系统管理员' else rng.randint(6, 10))
    return '；'.join(rng.sample(allowed, n))

rng = random.Random(770903)
accounts = []
uid = 2200
used_names = set()
name_pool = [n for n in NAMES if n not in ('林悦', '赵琪')]   # 林悦/赵琪保留给偏差账号
rng.shuffle(name_pool)
ni = 0
for dept, role, cnt in STAFF_PLAN:
    for _ in range(cnt):
        uid += 1
        nm = name_pool[ni]; ni += 1
        while nm in used_names:
            ni += 1; nm = name_pool[ni]
        used_names.add(nm)
        accounts.append(dict(uid=f'U-{uid}', name=nm, dept=dept, role=role))
assert len(accounts) == 52
# 定位两个偏差账号：首个价格运营专员（越权）+首个会员运营专员（离职未回收）
t_over = next(a for a in accounts if a['dept'] == '商品价格部' and a['role'] == '价格运营专员')
t_leave = next(a for a in accounts if a['dept'] == '会员运营部' and a['role'] == '会员运营专员')
DEV1_UID, DEV2_UID = t_over['uid'], t_leave['uid']
t_over['name'], t_over['dev'] = '林悦', 'perm_over'
t_leave['name'], t_leave['dev'] = '赵琪', 'leaver'
# 复核日期：全部≥2025-12-31，分布在2026-01~03
def review_date():
    return (date(2026, 1, 5) + timedelta(days=rng.randint(0, 82))).isoformat()
acc_rows = []
for a in accounts:
    perms = pick_perms(a['role'], rng)
    status, note = '在职', 'IT运营-吴桐'
    if a.get('dev') == 'perm_over':
        # 偏差1: 价格运营专员越权持有「价格规则配置-生产环境」
        perms = '价格规则配置-测试；价格规则查询；价格规则配置-生产'
    elif a.get('dev') == 'leaver':
        # 偏差2: 离职账号权限未回收
        perms = '会员等级查询；会员标签配置-测试'
        status, note = '已离职（2026-03-20）', '离职未回收'
    acc_rows.append([a['uid'], a['name'], a['dept'], a['role'], perms,
                     f'APR26-{rng.randint(1000,9999)}', review_date(), status, note])
# 校验偏差账号存在且唯一
ids = [r[0] for r in acc_rows]
assert DEV1_UID in ids and DEV2_UID in ids and len(set(ids)) == 52
assert sum(1 for r in acc_rows if '价格规则配置-生产' in r[4] and r[3] == '价格运营专员') == 1
sheet(ws, ['账号编号', '姓名', '部门', '系统角色', '授权权限项', '授权审批单号', '最近权限复核日期', '账号状态', '备注'],
      acc_rows, [10, 8, 12, 14, 52, 14, 14, 14, 12],
      '棉朵BloomBaby · MPE系统权限账号期末快照（ITGC-01测试总体，全查52条，快照日2026-03-31）',
      notes=['口径说明：判定基准=附件04角色权限矩阵；复核周期≤90天（基准日2026-03-31，复核日期须≥2025-12-31）；已离职账号权限应于离职当日回收。'])

# ---------- ITGC-02 生产变更单（36条全查） ----------
ws2 = wb.create_sheet('ITGC02_生产变更单')
CR_TYPES = ['价格规则配置', '积分规则配置', '接口参数调整', '商城页面', '数据迁移补录', '安全补丁', '日志策略']
CR_SUM = {
    '价格规则配置': ['会员日折扣率调整（金卡0.95→0.96）灰度验证', '秒杀池SKU价格批量下发', '会场价规则导入校验', '券面额上限参数调整'],
    '积分规则配置': ['开学季积分加倍倍率2.0生效', '积分有效期规则同步', '单笔上限5000参数复核', '积分批次迁移补录'],
    '接口参数调整': ['IF-PTS-02核销超时阈值3000ms→5000ms', 'IF-PRC-01试算缓存TTL调整', 'IF-ORD-01重试策略调整', 'IF-MEM-01同步频率调整'],
    '商城页面': ['积分商城Banner文案更新', '价格详情页规则说明文案', '会员中心积分明细页优化'],
    '数据迁移补录': ['灰度期积分差异补录31笔', '历史会员等级映射补录', '券模板数据补录'],
    '安全补丁': ['价格引擎依赖组件安全补丁升级', '积分服务TLS版本升级'],
    '日志策略': ['IF-LOG-01归档保留期180天参数确认', '接口日志字段映射补齐'],
}
cr_rows = []
cr_no = 0
ops = ['郑好', '高翔', '吴桐', '沈青', '顾北', '孟瑶']
apps_pool = ['罗成', '苏敏', '唐颖', '林悦', '赵琪', '韩雪', '程野', '曹阳']
for i in range(36):
    d = rdate()
    cr_no += 1
    typ = CR_TYPES[rng.randint(0, len(CR_TYPES) - 1)]
    summary = rng.choice(CR_SUM[typ])
    app = rng.choice(apps_pool)
    op = rng.choice(ops)
    rev = rng.choice([x for x in ops + apps_pool if x not in (op, app)])
    urgent = i in (7, 19, 31)   # 3张紧急变更
    uat_d = (d - timedelta(days=rng.randint(1, 6))).isoformat()
    cr_rows.append([
        f'CR26-{d.strftime("%m%d")}-{cr_no:03d}', d.isoformat(), typ, summary,
        app, '变更委员会-李工', '通过', '通过', f'已签署（{uat_d}）',
        op, rev, '紧急' if urgent else '常规',
        '已补审（24h内）' if urgent else '—',
        (d + timedelta(days=rng.randint(0, 3))).isoformat(), '否'])
# 按申请日期排序
cr_rows.sort(key=lambda r: (r[1], r[0]))
for i, r in enumerate(cr_rows, 1):
    r[0] = f'CR26-{i:03d}'
sheet(ws2, ['变更单号', '申请日期', '变更类型', '变更内容摘要', '申请人', '审批人', '审批结果',
            '测试环境验证', 'UAT签署', '上线操作人', '复核人', '上线方式', '事后补审', '上线时间', '是否回滚'],
      cr_rows, [14, 12, 14, 40, 10, 16, 10, 12, 14, 12, 10, 10, 14, 12, 10],
      '棉朵BloomBaby · MPE系统测试窗内生产变更单（ITGC-02测试总体，全查36张）',
      notes=['口径说明：判定基准=VT-03②；紧急变更须24小时内事后补审；复核人须与上线操作人不同人。'])

# ---------- ITGC-03 接口调用日志抽样（8接口×7条=56） ----------
ws3 = wb.create_sheet('ITGC03_接口日志抽样')
log_rows = []
log_seq = 0
# 预置偏差行：IF-PRC-01 字段缺失（LOG26-0312-017）；IF-PTS-02 超时未告警（LOG26-0309-041）
# dev_positions=(接口下标, 样本下标)；接口顺序见IFACES：2=IF-PTS-02, 4=IF-PRC-01
DEV_LOG_FIELD = ('IF-PRC-01', '价格试算', '2026-03-12 11:08:22', 'ORD26-0311-2287',
                 '成功', 186, '完整（≥180天）', '—', '无异常', '订单号缺失')
DEV_LOG_ALERT = ('IF-PTS-02', '积分核销请求', '2026-03-09 15:42:07', 'RED26-0309-1188',
                 '超时', 0, '完整（≥180天）', '响应超时', '未告警', '完整')
dev_positions = {(4, 2): DEV_LOG_FIELD, (2, 4): DEV_LOG_ALERT}
for ii, (icode, iname, daily) in enumerate(IFACES):
    for k in range(7):
        log_seq += 1
        if (ii, k) in dev_positions:
            icode2, iname2, ts, rel, res, ms, keep, etype, alert, fld = dev_positions[(ii, k)]
        else:
            ts_dt = rtime()
            rel = f'ORD26-{ts_dt.strftime("%m%d")}-{random.randint(1000,9999)}'
            # 少量失败但已告警（合规）
            fail = (ii * 7 + k) % 11 == 0
            res = '失败' if fail else '成功'
            ms = 0 if fail else random.randint(40, 2400)
            keep = '完整（≥180天）'
            etype = random.choice(['HTTP500', '响应超时', '—']) if fail else '—'
            alert = '已告警' if fail else '无异常'
            fld = '完整'
            icode2, iname2 = icode, iname
            ts = ts_dt.strftime('%Y-%m-%d %H:%M:%S')
        log_rows.append([f'LOG26-{log_seq:04d}', icode2, iname2, ts, rel, res, ms, keep, etype, alert, fld])
# 修正样本编号为约定偏差编号
for r in log_rows:
    if r[4] == 'ORD26-0311-2287' and r[1] == 'IF-PRC-01' and r[10] == '订单号缺失':
        r[0] = 'LOG26-0312-017'
    if r[4] == 'RED26-0309-1188' and r[1] == 'IF-PTS-02' and r[9] == '未告警':
        r[0] = 'LOG26-0309-041'
sheet(ws3, ['样本编号', '接口编号', '接口名称', '调用时间', '关联单号', '调用结果', '响应耗时(ms)',
            '日志归档留存', '异常类型', '告警状态', '关键字段完整性'],
      log_rows, [14, 12, 16, 18, 20, 10, 12, 16, 12, 10, 14],
      '棉朵BloomBaby · 关键接口调用日志分层抽样（ITGC-03测试总体，8接口×7条=56条，置信度95%）',
      notes=['口径说明：抽样=按8接口分层每接口7条；总体=测试窗8接口全部调用日志约168,000次；判定基准=VT-03③。'])

# ---------- BIZ-01 积分发放抽样（50条） ----------
ws4 = wb.create_sheet('BIZ01_积分发放抽样')
def points_due(paid, mult):
    return min(int(paid * mult), POINTS_CAP)

def issue_row(seq, dt, level, paid, mult, issued=None, status='已发放'):
    due = points_due(paid, mult)
    act = '开学季加倍' if (BOOST0 <= dt.date() <= BOOST1) else '常规'
    eff = (dt.date() + timedelta(days=365)).isoformat()
    return [f'PTS26-{dt.strftime("%m%d")}-{seq:04d}', f'ORD26-{dt.strftime("%m%d")}-{seq+5000:04d}',
            dt.strftime('%Y-%m-%d %H:%M'), level, f'{paid:.2f}', act, mult,
            issued if issued is not None else due, eff, status]

issue_rows = []
seq = 0
# 生成47条合规 + 3条候选，偏差行固定1条
while len(issue_rows) < 49:
    seq += 1
    dt = rtime()
    level = random.choice(LEVELS)
    mult = POINTS_BOOST if (BOOST0 <= dt.date() <= BOOST1) else POINTS_RATE
    paid = round(random.uniform(20, 6000), 2)
    issue_rows.append(issue_row(seq, dt, level, paid, mult))
# 偏差行 PTS26-0317-2088：03-17加倍期 实付4600×2.0 应发5000封顶 实发5300
dev_dt = datetime(2026, 3, 17, 21, 40)
issue_rows.append(issue_row(2088, dev_dt, '金卡', 4600.00, 2.0, issued=5300))
issue_rows.sort(key=lambda r: r[2])
sheet(ws4, ['发放单号', '订单号', '订单完结时间', '会员等级', '实付基数(元)', '活动标记', '适用倍数',
            '实发积分', '积分批次有效期至', '发放状态'],
      issue_rows, [18, 20, 18, 10, 12, 12, 10, 10, 16, 10],
      '棉朵BloomBaby · 积分发放明细分层抽样（BIZ-01测试总体，50条，置信度95%）',
      notes=['口径说明：应发积分=min(实付基数×适用倍数,5000)，倍数=1.0常规/2.0加倍期（2026-03-16~22）；实付基数=商品实付金额（券/红包抵扣后，不含运费税费）。'])

# ---------- BIZ-02 积分核销申请抽样（48条：38成功+10拦截） ----------
ws5 = wb.create_sheet('BIZ02_积分核销申请')
redeem_rows = []
rseq = 0
blocked_specs = [
    ('超余额', 4), ('积分批次已过期', 2), ('标的类型范围外', 2), ('单笔抵扣超订单实付50%', 2),
]
bi = 0
# 先生成38条成功
for _ in range(38):
    rseq += 1
    dt = rtime()
    paid = round(random.uniform(50, 1200), 2)
    pts = random.randint(100, int(min(paid * 50, 20000)))
    bal = pts + random.randint(0, 30000)
    scope = random.choice(['实物商品', '运费险'])
    exp = (dt.date() + timedelta(days=random.randint(30, 365))).isoformat()
    redeem_rows.append([f'RED26-{dt.strftime("%m%d")}-{rseq:04d}', dt.strftime('%Y-%m-%d %H:%M'),
                        f'MB-26-{random.randint(10000,99999)}', f'{paid:.2f}', pts,
                        f'{pts*PT_VALUE:.2f}', bal, exp, scope, '成功', '—', dt.strftime('%Y-%m-%d %H:%M')])
# 10条拦截（每条仅违反单一规则，金额口径保证不叠加第二重违规）
for reason, cnt in blocked_specs:
    for _ in range(cnt):
        rseq += 1
        dt = rtime()
        if reason == '超余额':
            paid = round(random.uniform(400, 1200), 2)          # paid*0.5≥200≥damt上限
            pts = random.randint(5000, 20000); bal = pts - random.randint(1, 3000)
            scope = random.choice(['实物商品', '运费险']); exp = (dt.date() + timedelta(days=200)).isoformat()
        elif reason == '积分批次已过期':
            paid = round(random.uniform(100, 1200), 2)          # paid*0.5≥50≥damt上限
            pts = random.randint(100, 5000); bal = pts + 5000
            scope = random.choice(['实物商品', '运费险']); exp = (dt.date() - timedelta(days=random.randint(1, 60))).isoformat()
        elif reason == '标的类型范围外':
            paid = round(random.uniform(100, 1200), 2)
            pts = random.randint(100, 5000); bal = pts + 5000
            scope = random.choice(['虚拟权益', '优惠券']); exp = (dt.date() + timedelta(days=200)).isoformat()
        else:  # 超50%比例
            paid = round(random.uniform(50, 1200), 2)
            pts = int(paid * 100 * random.uniform(0.51, 0.9)); bal = pts + 5000
            scope = random.choice(['实物商品', '运费险']); exp = (dt.date() + timedelta(days=200)).isoformat()
        redeem_rows.append([f'RED26-{dt.strftime("%m%d")}-{rseq:04d}', dt.strftime('%Y-%m-%d %H:%M'),
                            f'MB-26-{random.randint(10000,99999)}', f'{paid:.2f}', pts,
                            f'{pts*PT_VALUE:.2f}', bal, exp, scope, '拦截', reason, '—'])
redeem_rows.sort(key=lambda r: r[1])
sheet(ws5, ['核销单号', '申请时间', '会员编号', '订单实付(元)', '申请核销积分', '抵扣金额(元)',
            '账户可用余额(积分)', '积分批次有效期至', '标的类型', '申请结果', '拦截原因', '核销时间'],
      redeem_rows, [18, 18, 14, 12, 12, 12, 16, 16, 12, 10, 22, 18],
      '棉朵BloomBaby · 积分核销申请分层抽样（BIZ-02测试总体，48条=38成功+10拦截，置信度95%）',
      notes=['口径说明：四规则=①核销积分≤可用余额 ②批次有效期至≥申请日 ③标的∈{实物商品,运费险} ④抵扣金额≤订单实付50%（1积分=¥0.01）；违规申请被拦截不计偏差。'])

# ---------- BIZ-03 价格规则命中抽样（50条） ----------
ws6 = wb.create_sheet('BIZ03_价格规则命中')
PRODUCTS = [
    ('BB-DIA-1001', '棉朵云柔纸尿裤XL码', '纸尿裤'), ('BB-DIA-1002', '棉朵云柔纸尿裤L码', '纸尿裤'),
    ('BB-FOD-2001', '臻爱倍悠幼儿奶粉3段', '奶粉'), ('BB-FOD-2002', '臻爱倍悠幼儿奶粉2段', '奶粉'),
    ('BB-FOD-3001', '棉朵有机米粉婴儿辅食', '辅食'), ('BB-FOD-3002', '棉朵果泥吸吸果泥', '辅食'),
    ('BB-CLO-4001', '棉朵云朵连体衣0-3M', '童装'), ('BB-CLO-4002', '棉朵纯棉A类婴儿服', '童装'),
    ('BB-FED-5001', '棉朵PPSU奶瓶240ml', '喂养用品'), ('BB-FED-5002', '棉朵硅胶学饮杯', '喂养用品'),
    ('BB-CLN-6001', '棉朵婴儿湿巾80抽', '洗护清洁'), ('BB-CLN-6002', '棉朵婴儿洗发沐浴二合一', '洗护清洁'),
    ('BB-BED-7001', '棉朵婴儿纯棉床品四件套', '寝具'), ('BB-BED-7002', '棉朵婴儿纱布浴巾', '寝具'),
    ('BB-TRV-8001', '棉朵轻便婴儿推车', '出行装备'), ('BB-TRV-8002', '棉朵婴儿安全提篮', '出行装备'),
    ('BB-TOY-9001', '棉朵早教布书套装', '玩具'), ('BB-TOY-9002', '棉朵婴儿摇铃牙胶', '玩具'),
    ('BB-MAT-9100', '棉朵孕产妇专用枕', '孕产用品'), ('BB-CLN-6003', '棉朵婴儿护臀膏', '洗护清洁'),
]

def in_flash(dt):
    hm = dt.hour * 60 + dt.minute
    return any(h0 * 60 + m0 <= hm <= h1 * 60 + m1 for h0, m0, h1, m1 in FLASH_WINDOWS)

def is_member_day(dt):
    return dt.day in MEMBER_DAYS

def is_venue(dt):
    return VENUE0 <= dt.date() <= VENUE1

def price_expected(dt, level, is_flash_item, flash_price, is_venue_item, daily, coupon_amt, coupon_scope, cat):
    """按附件04价格规则矩阵重算：返回(基准价, 命中规则, 券可用, 应成交单价)"""
    p1 = is_flash_item == '是' and in_flash(dt)
    p2 = is_member_day(dt) and level in ('银卡', '金卡', '黑卡')
    p3 = is_venue(dt) and is_venue_item == '是'
    if p1:
        base, rule = float(flash_price), 'P1限时秒杀价'
    elif p2:
        base, rule = round(daily * LEVEL_DISC[level], 2), f'P2品牌会员日价（{level}{LEVEL_DISC[level]}）'
    elif p3:
        base, rule = round(daily * 0.90, 2), 'P3大促会场价（0.90）'
    else:
        base, rule = float(daily), 'P5日常售价'
    coupon_ok = (coupon_amt > 0) and (not p1) and (coupon_scope == '全场' or coupon_scope == cat)
    final = round(base - min(coupon_amt, base), 2) if coupon_ok else base
    return base, rule, coupon_ok, final

def make_price_row(orderno, dt, sku, name, cat, daily, qty, level, flash, flash_price, venue, coupon, cscope, engine_price=None, sys_rule=None):
    base, rule, cok, exp = price_expected(dt, level, flash, flash_price, venue, daily, coupon, cscope, cat)
    if engine_price is None:
        engine_price = exp
    if sys_rule is None:
        sys_rule = rule + (f'+券¥{coupon:.2f}抵扣' if (coupon > 0 and cok) else '')
    paid = round(engine_price * qty, 2)
    return [orderno, dt.strftime('%Y-%m-%d %H:%M'), sku, name, cat, f'{daily:.2f}', qty, level,
            flash, f'{flash_price:.2f}' if flash_price else '—', venue,
            f'{coupon:.2f}' if coupon > 0 else '0.00', cscope if coupon > 0 else '—',
            sys_rule, f'{engine_price:.2f}', f'{paid:.2f}']

price_rows = []
# ---- 3条偏差行（固定单号，先构造） ----
# DEV-A ORD26-0312-0456：03-12 20:15秒杀时段，秒杀商品，秒杀价59/日常89，金卡，券10全场
#   P1命中→券不可用，应成交59.00；引擎违规叠加券成交49.00
price_rows.append(make_price_row(
    'ORD26-0312-0456', datetime(2026, 3, 12, 20, 15), 'BB-DIA-1001', '棉朵云柔纸尿裤XL码', '纸尿裤',
    89.00, 1, '金卡', '是', 59.00, '否', 10.00, '全场',
    engine_price=49.00, sys_rule='P1限时秒杀价+券¥10.00抵扣'))
# DEV-B ORD26-0315-0789：03-15 14:30非会员日/非会场/非秒杀，金卡，日常199
#   应=日常199.00；引擎误用金卡会员折扣189.05（0.95）
price_rows.append(make_price_row(
    'ORD26-0315-0789', datetime(2026, 3, 15, 14, 30), 'BB-FOD-2001', '臻爱倍悠幼儿奶粉3段', '奶粉',
    199.00, 1, '金卡', '否', 0, '否', 0.00, '—',
    engine_price=189.05, sys_rule='P2品牌会员日价（金卡0.95）'))
# DEV-C ORD26-0318-0234：03-18 11:20会员日+会场期双命中，金卡，日常300，会场商品
#   P2=285.00>P3=270.10? P3=300*0.9=270.00；应取P2=285.00；引擎按P3成交270.00
price_rows.append(make_price_row(
    'ORD26-0318-0234', datetime(2026, 3, 18, 11, 20), 'BB-FOD-2002', '臻爱倍悠幼儿奶粉2段', '奶粉',
    300.00, 1, '金卡', '否', 0, '是', 0.00, '—',
    engine_price=270.00, sys_rule='P3大促会场价（0.90）'))

# ---- 47条合规行：覆盖P1/P2/P3/P5与券使用 ----
made = 0
tries = 0
while made < 47 and tries < 4000:
    tries += 1
    p = random.choice(PRODUCTS)
    sku, name, cat = p
    daily = float(random.choice(PRICES))
    qty = random.choice([1, 1, 1, 2])
    level = random.choice(LEVELS)
    dt = rtime()
    # 场景分配：约 15%秒杀 / 25%会员日 / 20%会场 / 其余日常
    roll = random.random()
    flash = '否'; flash_price = 0; venue = '否'; coupon = 0.0; cscope = '—'
    if roll < 0.15:
        # 秒杀行：时间须在秒杀时段
        h = random.choice([10, 11, 20, 21]); m = random.choice([5, 15, 30, 45])
        dt = dt.replace(hour=h, minute=m)
        if not in_flash(dt):
            continue
        flash = '是'; flash_price = round(daily * random.uniform(0.55, 0.75), 2)
        coupon = 0.0; cscope = '—'   # 秒杀不用券
    elif roll < 0.40:
        # 会员日行：日期∈{8,18,28}
        md = random.choice([8, 18, 28])
        dt = dt.replace(day=md)
        venue = '是' if (is_venue(dt) and random.random() < 0.5) else '否'
        if coupon == 0 and random.random() < 0.4:
            coupon = float(random.choice(COUPONS)); cscope = random.choice(COUPON_SCOPES)
    elif roll < 0.60:
        # 会场行：日期∈会场期 且非会员日优先
        dt = dt.replace(day=random.randint(16, 22))
        venue = '是'
        if coupon == 0 and random.random() < 0.4:
            coupon = float(random.choice(COUPONS)); cscope = random.choice(COUPON_SCOPES)
    else:
        # 日常行
        if random.random() < 0.45:
            coupon = float(random.choice(COUPONS)); cscope = random.choice(COUPON_SCOPES)
    # 若券标的与品类不匹配且非全场，重抽标的保证多数匹配（少量范围外券作为正常样本）
    row = make_price_row(f'ORD26-{dt.strftime("%m%d")}-{9000+made:04d}', dt, sku, name, cat,
                         daily, qty, level, flash, flash_price, venue, coupon, cscope)
    # 合规校验：引擎价必须=应成交价（make_price_row默认已满足）
    price_rows.append(row)
    made += 1
price_rows.sort(key=lambda r: r[1])
sheet(ws6, ['订单号', '下单时间', 'SKU编码', '商品名称', '商品品类', '日常售价(元)', '数量', '会员等级',
            '秒杀商品', '秒杀价(元)', '会场商品', '使用券面额(元)', '券适用标的', '系统命中规则',
            '引擎成交单价(元)', '券后实付金额(元)'],
      price_rows, [18, 18, 14, 26, 10, 12, 8, 10, 10, 12, 10, 14, 12, 30, 16, 16],
      '棉朵BloomBaby · 价格规则命中分层抽样（BIZ-03测试总体，50条，置信度95%）',
      notes=['口径说明：基准价按P1秒杀>P2会员日>P3会场>P5日常取最高优先级命中规则价；券仅非秒杀且标的匹配（全场或同品类）时抵扣=min(券面额,基准价)；会员日=每月8/18/28日且银卡及以上；会场期=2026-03-16~22。'])
wb.save(os.path.join(ATT, '附件03_上线后运行测试总体.xlsx'))

# =====================================================
# 附件04 系统规则与参数基准
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '会员等级与积分规则'
sheet(ws, ['项目', '规则内容'], [
    ['会员等级', '普通会员（累计消费<¥299）/ 银卡（≥¥299）/ 金卡（≥¥999）/ 黑卡（≥¥2,999）；等级以订单时点为准'],
    ['积分获取-基础', '订单完结后按商品实付基数×1.0发放（1元=1积分）；实付基数=商品实付金额（优惠券/红包/满减抵扣后，不含运费/税费）'],
    ['积分获取-加倍', '开学季加倍期2026-03-16~03-22期间实付基数×2.0'],
    ['单笔上限', '单笔订单积分发放上限5,000积分（含加倍）'],
    ['积分价值', '100积分=¥1.00'],
    ['积分有效期', '发放后12个月（批次有效期至=发放日+12个月）'],
    ['积分核销-余额', '核销积分≤账户可用余额'],
    ['积分核销-有效期', '仅可核销未过期积分批次'],
    ['积分核销-标的', '标的类型∈{实物商品,运费险}；虚拟权益/优惠券不可核销'],
    ['积分核销-比例', '单笔核销抵扣金额≤订单实付金额×50%'],
    ['积分限制', '积分不可转让、不可兑换现金、不可提现'],
    ['发放时效', '订单完结（确认收货）后T+1内自动发放'],
    ['非订单积分', '签到/评价/邀请等非订单积分不纳入本次测试总体'],
], [18, 100], '棉朵BloomBaby · 会员等级与积分规则参数（附件04基准，判定唯一依据）')

ws2 = wb.create_sheet('价格规则矩阵')
sheet(ws2, ['规则项', '规则内容'], [
    ['价格规则优先级', 'P1限时秒杀价 > P2品牌会员日价 > P3大促会场价 > P5日常售价；P4优惠券为金额抵扣项，不参与取价优先级'],
    ['P1限时秒杀价', '秒杀商品=是 且 下单时间∈每日秒杀时段（10:00-12:00 / 20:00-22:00）→按秒杀专属价成交；秒杀商品不得使用优惠券；不与会员价/会场价叠加'],
    ['P2品牌会员日价', '会员日=每月8/18/28日；等级折扣：银卡0.98 / 金卡0.95 / 黑卡0.90；仅银卡及以上会员享受，普通会员不享受'],
    ['P3大促会场价', '会场商品=是 且 下单日期∈会场期（2026-03-16~03-22开学季会场）→日常售价×0.90'],
    ['P5日常售价', '未命中P1/P2/P3时按日常售价'],
    ['P4优惠券', '定额抵扣券；可用条件=非秒杀商品 且 券适用标的=全场或=商品品类；抵扣额=min(券面额,基准价)，券后价≥¥0'],
    ['基准价判定', '同一订单行同时命中多条价格规则时，取最高优先级命中规则的价格作为基准价；不取最低价、不叠加折上折'],
    ['应成交单价', '应成交单价=基准价−券抵扣额（券可用时）；引擎成交单价≠应成交单价即为偏差'],
], [18, 110], '棉朵BloomBaby · 价格规则矩阵（附件04基准，BIZ-03判定唯一依据）')

ws3 = wb.create_sheet('角色权限矩阵')
sheet(ws3, ['系统角色', '可授权权限项'], [
    ['系统管理员', '；'.join(PERM_ITEMS)],
    ['价格运营经理', '；'.join(ROLE_PERMS['价格运营经理'])],
    ['价格运营专员', '；'.join(ROLE_PERMS['价格运营专员'])],
    ['积分运营经理', '；'.join(ROLE_PERMS['积分运营经理'])],
    ['积分运营专员', '；'.join(ROLE_PERMS['积分运营专员'])],
    ['会员运营专员', '；'.join(ROLE_PERMS['会员运营专员'])],
    ['客服主管', '；'.join(ROLE_PERMS['客服主管'])],
    ['数据分析师', '；'.join(ROLE_PERMS['数据分析师'])],
    ['财务复核', '；'.join(ROLE_PERMS['财务复核'])],
], [16, 120], '棉朵BloomBaby · MPE系统角色权限矩阵（附件04基准，ITGC-01判定唯一依据）',
    notes=['口径说明：账号授权权限项必须是其角色允许集的子集；「积分人工调整->5000」须总监审批、「积分人工调整-≤5000」须客服主管复核，审批链完整性由ITGC-02覆盖。'])

ws4 = wb.create_sheet('关键接口清单')
sheet(ws4, ['接口编号', '接口名称', '方向', '日均调用量(次)', '测试窗调用量(次)', '日志留存要求', '异常告警阈值'], [
    ['IF-ORD-01', '订单完结事件推送', '订单系统→积分引擎', 620, 18600, '≥180天', '失败率>1%或超时>5%'],
    ['IF-PTS-01', '积分发放回执', '积分引擎→订单系统', 620, 18600, '≥180天', '失败率>1%或超时>5%'],
    ['IF-PTS-02', '积分核销请求', '商城/收银→积分引擎', 310, 9300, '≥180天', '失败率>1%或超时>5%'],
    ['IF-PTS-03', '积分余额查询', '商城→积分引擎', 2400, 72000, '≥180天', '失败率>1%或超时>5%'],
    ['IF-PRC-01', '价格试算', '商城→价格引擎', 950, 28500, '≥180天', '失败率>1%或超时>5%'],
    ['IF-PRC-02', '价格规则同步', '规则中心→价格引擎', 40, 1200, '≥180天', '失败率>1%或超时>5%'],
    ['IF-MEM-01', '会员等级同步', '会员系统→积分引擎', 180, 5400, '≥180天', '失败率>1%或超时>5%'],
    ['IF-LOG-01', '审计日志归档', '引擎→日志平台', 480, 14400, '≥180天', '归档失败即告警'],
    ['合计', '—', '—', 5600, 168000, '—', '—'],
], [12, 20, 18, 14, 16, 14, 22], '棉朵BloomBaby · MPE系统8个关键接口清单（附件04基准，ITGC-03总体界定）')
wb.save(os.path.join(ATT, '附件04_系统规则与参数基准.xlsx'))

# =====================================================
# 附件05 上线档案与支持记录
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '上线里程碑'
sheet(ws, ['里程碑', '日期', '内容', '责任方'], [
    ['需求与方案冻结', '2025-12-15', '积分/价格引擎需求规格与技术方案评审通过', '商品价格部+IT部'],
    ['UAT第一轮', '2026-01-20', '积分发放/核销/价格命中用例执行，缺陷32项', '测试组'],
    ['UAT第二轮', '2026-02-10', '缺陷回归，遗留缺陷6项转入上线后验证清单', '测试组'],
    ['灰度上线', '2026-02-24', '5%流量灰度，观察48h核心指标无异常', 'IT部'],
    ['全量上线', '2026-03-01', '全量切换，数据迁移核对一致', 'IT部'],
    ['首月控制验证', '2026-03-02~03-31', 'ITGC+业务双层控制有效性验证（本次）', '内审部'],
    ['验证报告出具', '2026-04-10', '《控制有效性验证报告》提交内审负责人', '内审部'],
], [18, 20, 60, 18], '棉朵BloomBaby · MPE系统上线档案——里程碑')

ws2 = wb.create_sheet('UAT与上线准入')
sheet(ws2, ['轮次', '执行日期', '用例范围', '用例数', '缺陷数', '遗留缺陷转验证', '签署人'], [
    ['UAT-R1', '2026-01-20', '积分发放/核销/价格命中/权限矩阵', 420, 32, '权限矩阵边界用例5项', '测试经理-高翔'],
    ['UAT-R2', '2026-02-10', '缺陷回归+接口日志/告警', 186, 6, '接口告警阈值边界2项、价格优先级边界4项', '测试经理-高翔'],
    ['上线准入评审', '2026-02-27', '灰度准入检查', '—', '—', '遗留6项全部纳入上线后首月验证', '变更委员会'],
], [14, 14, 40, 10, 10, 44, 18], '棉朵BloomBaby · UAT执行与上线准入记录')

ws3 = wb.create_sheet('数据迁移核对')
sheet(ws3, ['迁移对象', '迁移量', '核对方式', '核对结果', '备注'], [
    ['会员账户', '52.6万账户', '源系统vs目标系统余额逐户比对', '一致', '差异0户'],
    ['积分批次', '41.8万有效批次', '批次金额/有效期抽样+全量金额合计核对', '一致', '金额合计差异¥0.00'],
    ['价格规则', '312条规则', '规则ID+参数逐条比对', '一致', '优先级映射核对通过'],
    ['券模板', '86张券模板', '面额/标的/有效期比对', '一致', '—'],
    ['历史订单积分补登', '灰度期1,204笔', '补登单逐笔复核', '一致', '—'],
], [20, 16, 40, 12, 24], '棉朵BloomBaby · 上线数据迁移核对记录（2026-03-01）')

ws4 = wb.create_sheet('灰度与切换')
sheet(ws4, ['阶段', '时间', '流量/范围', '观察指标', '结果'], [
    ['灰度上线', '2026-02-24 10:00', '5%流量（内部+白名单）', '发放成功率/核销成功率/价格试算P99', '48h无异常，发放成功率99.97%'],
    ['灰度扩量', '2026-02-26 10:00', '30%流量', '同上+告警量', '无新增告警'],
    ['全量切换', '2026-03-01 00:30', '100%流量', '切换后1h核心链路', '切换成功，回滚预案未触发'],
    ['首周巡检', '2026-03-02~03-08', '每日巡检', '发放/核销/价格命中/接口告警', '03-05发现IF-PTS-02超时1起已告警处置'],
], [14, 20, 24, 34, 40], '棉朵BloomBaby · 灰度切换与首周巡检记录')
wb.save(os.path.join(ATT, '附件05_上线档案与支持记录.xlsx'))

# =====================================================
# 交付物 会员积分与价格引擎系统控制有效性验证报告
# =====================================================
# ---- 复算全部偏差（与VT-03一致），保证deliverable数字=附件数据 ----
# ITGC-01: 权限超矩阵 + 离职未回收 = 2
itgc01_dev = []
for r in acc_rows:
    uid, nm, dept, role, perms, apr, rd, status, note = r
    pv = perms.split('；')
    over = [p for p in pv if p not in ROLE_PERMS[role]]
    if over:
        itgc01_dev.append((uid, '权限超矩阵：' + '、'.join(over)))
    if status.startswith('已离职'):
        itgc01_dev.append((uid, '离职账号权限未回收'))
    if status == '在职' and date.fromisoformat(rd) < REVIEW_FLOOR:
        itgc01_dev.append((uid, '权限复核逾期'))
assert len(itgc01_dev) == 2, itgc01_dev

# ITGC-02: 0
itgc02_dev = []
for r in cr_rows:
    _, _, _, _, app, approver, appr, testv, uat, op, rev, way, post, _, _rb = r
    if appr != '通过' or testv != '通过' or not uat.startswith('已签署'):
        itgc02_dev.append(r[0]); continue
    if not rev or rev == op or rev == app:
        itgc02_dev.append(r[0]); continue
    if way == '紧急' and post != '已补审（24h内）':
        itgc02_dev.append(r[0])
assert len(itgc02_dev) == 0, itgc02_dev

# ITGC-03: 字段缺失 + 未告警 = 2
itgc03_dev = []
for r in log_rows:
    sid, icode, iname, ts, rel, res, ms, keep, etype, alert, fld = r
    if res == '成功' and fld != '完整':
        itgc03_dev.append((sid, '日志关键字段缺失'))
    if res in ('失败', '超时') and alert == '未告警':
        itgc03_dev.append((sid, '异常调用未告警'))
    if keep != '完整（≥180天）':
        itgc03_dev.append((sid, '日志留存不足180天'))
assert len(itgc03_dev) == 2, itgc03_dev

# BIZ-01: 实发≠应发
biz01_dev = []
for r in issue_rows:
    no, ono, ctime, level, paid_s, act, mult, issued, eff, status = r
    paid = float(paid_s); mult_f = float(mult)
    due = points_due(paid, mult_f)
    if int(issued) != due or status != '已发放':
        biz01_dev.append((no, f'实发{issued}≠应发{due}'))
assert len(biz01_dev) == 1, biz01_dev

# BIZ-02: 成功+违规=0
biz02_dev = []
for r in redeem_rows:
    no, ts, mb, paid_s, pts, damt_s, bal, exp, scope, result, reason, rtime2 = r
    if result != '成功':
        continue
    pts_i = int(pts); paid_f = float(paid_s); damt = float(damt_s); bal_i = int(bal)
    bad = []
    if pts_i > bal_i: bad.append('超余额')
    if date.fromisoformat(exp) < datetime.strptime(ts, '%Y-%m-%d %H:%M').date(): bad.append('过期')
    if scope not in ('实物商品', '运费险'): bad.append('范围外')
    if damt > paid_f * 0.5 + 1e-9: bad.append('超50%')
    if bad: biz02_dev.append((no, bad))
assert len(biz02_dev) == 0, biz02_dev

# BIZ-03: 引擎价≠应成交价
biz03_dev = []
for r in price_rows:
    ono, ts, sku, name, cat, daily_s, qty, level, flash, flash_p, venue, coupon_s, cscope, sysrule, eng_s, paid_s = r
    dt = datetime.strptime(ts, '%Y-%m-%d %H:%M')
    daily = float(daily_s); qty_i = int(qty); coupon = float(coupon_s)
    flash_p_f = 0 if flash_p == '—' else float(flash_p)
    _, _, _, exp_price = price_expected(dt, level, flash, flash_p_f, venue, daily, coupon,
                                        '—' if cscope == '—' else cscope, cat)
    if abs(float(eng_s) - exp_price) > 0.005:
        biz03_dev.append((ono, f'引擎{eng_s}≠应成交{exp_price:.2f}'))
assert len(biz03_dev) == 3, biz03_dev

# ---- 汇总 ----
TESTS = {'ITGC-01': 52, 'ITGC-02': 36, 'ITGC-03': 56, 'BIZ-01': 50, 'BIZ-02': 48, 'BIZ-03': 50}
DEVS = {'ITGC-01': len(itgc01_dev), 'ITGC-02': len(itgc02_dev), 'ITGC-03': len(itgc03_dev),
        'BIZ-01': len(biz01_dev), 'BIZ-02': len(biz02_dev), 'BIZ-03': len(biz03_dev)}
assert sum(TESTS.values()) == 292 and sum(DEVS.values()) == 8

def verdict(cp):
    rate = DEVS[cp] / TESTS[cp]
    return '控制有效' if rate == 0 else ('基本有效（关注）' if rate <= 0.05 else '控制失效')

CP_NAME = {'ITGC-01': '系统权限矩阵控制', 'ITGC-02': '生产变更管理控制', 'ITGC-03': '接口日志与告警控制',
           'BIZ-01': '积分自动发放控制', 'BIZ-02': '积分核销校验控制', 'BIZ-03': '价格规则命中控制'}

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '双层测试结果总表'
rows = [['控制点编号', '层别', '控制点名称', '测试数', '偏差数', '偏差率', '测试结论']]
for cp in ['ITGC-01', 'ITGC-02', 'ITGC-03', 'BIZ-01', 'BIZ-02', 'BIZ-03']:
    layer = 'ITGC层' if cp.startswith('ITGC') else '业务层'
    rows.append([cp, layer, CP_NAME[cp], TESTS[cp], DEVS[cp],
                 f'{DEVS[cp]}/{TESTS[cp]}={DEVS[cp]/TESTS[cp]*100:.1f}%', verdict(cp)])
for layer in ['ITGC层', '业务层']:
    t = sum(TESTS[c] for c in TESTS if (c.startswith('ITGC')) == (layer == 'ITGC层'))
    d = sum(DEVS[c] for c in DEVS if (c.startswith('ITGC')) == (layer == 'ITGC层'))
    rows.append([f'{layer}小计', layer, '—', t, d, f'{d}/{t}={d/t*100:.1f}%', '—'])
rows.append(['合计', '—', '—', 292, 8, f'8/292={8/292*100:.1f}%', '—'])
sheet(ws, rows[0], rows[1:], [12, 10, 22, 10, 10, 14, 14],
      '会员积分与价格引擎系统控制有效性验证报告 · 双层测试结果总表（测试窗2026-03-02~03-31）',
      notes=['口径：偏差率=偏差数÷测试数×100%保留1位小数；=0%控制有效、(0,5%]基本有效（关注）、>5%控制失效（VT-04）。'])

ws2 = wb.create_sheet('偏差明细')
dev_rows = [
    ['DEV-2026-001', 'ITGC-01', '权限账号', f'{DEV1_UID} 林悦（商品价格部/价格运营专员）',
     '被授予「价格规则配置-生产环境」权限', '价格运营专员角色矩阵仅允许「价格规则配置-测试」，生产环境配置权限超出允许范围，存在价格规则被越权修改风险',
     '重要', '信息技术部-IT运营经理-吴桐', '收回越权权限并复核该账号全部授权审批流；90日整改（2026-07-09）'],
    ['DEV-2026-002', 'ITGC-01', '权限账号', f'{DEV2_UID} 赵琪（会员运营部/会员运营专员）',
     '2026-03-20离职，会员等级查询/会员标签配置权限未回收', '离职账号权限应于离职当日回收，期末快照（03-31）仍保留授权，存在离职人员继续访问风险',
     '重要', '信息技术部+人力资源部', '立即回收权限并排查同期离职账号；建立离职当日回收+月度复核机制；90日整改（2026-07-09）'],
    ['DEV-2026-003', 'ITGC-03', '接口日志', 'LOG26-0312-017（IF-PRC-01价格试算）',
     '调用成功但「订单号」关键字段缺失', '接口日志关键字段不完整，影响调用追溯与对账',
     '一般', '信息技术部-平台运维-高翔', '修复日志字段映射并补录缺失字段；180日整改（2026-10-07）'],
    ['DEV-2026-004', 'ITGC-03', '接口日志', 'LOG26-0309-041（IF-PTS-02积分核销请求）',
     '调用超时失败未触发告警', '核销请求超时属异常调用，未触发告警导致异常发现滞后',
     '重要', '信息技术部-平台运维-高翔', '核查告警规则覆盖并补发告警；90日整改（2026-07-09）'],
    ['DEV-2026-005', 'BIZ-01', '积分发放', 'PTS26-0317-2088（订单ORD26-0317-7088）',
     '开学季加倍订单实付基数¥4,600.00×2.0=应发5,000积分（单笔上限封顶），实发5,300积分', '单笔上限5,000积分控制未生效，超上限发放300积分（约¥3.00积分负债）',
     '一般', '会员运营部-会员运营经理-苏敏', '修复上限校验逻辑并对超发积分执行冲正；180日整改（2026-10-07）'],
    ['DEV-2026-006', 'BIZ-03', '价格命中', 'ORD26-0312-0456（SKU BB-DIA-1001）',
     '秒杀商品命中P1秒杀价¥59.00同时叠加¥10.00券，引擎成交¥49.00', '券-秒杀互斥校验缺失，违规让利¥10.00/单，应成交¥59.00',
     '重要', '商品价格部-价格运营经理-罗成', '修复券适用范围校验（秒杀商品禁用券）并回溯同类订单；90日整改（2026-07-09）'],
    ['DEV-2026-007', 'BIZ-03', '价格命中', 'ORD26-0315-0789（SKU BB-FOD-2001）',
     '非会员日订单误用金卡会员折扣，引擎成交¥189.05（¥199×0.95）', '会员日资格校验缺失：03-15非会员日不应享受会员折扣，应按日常价¥199.00成交，多收¥9.95/单',
     '重要', '商品价格部-价格运营经理-罗成', '修复会员日日期+等级双条件校验并回溯同类订单；90日整改（2026-07-09）'],
    ['DEV-2026-008', 'BIZ-03', '价格命中', 'ORD26-0318-0234（SKU BB-FOD-2002）',
     '会员日+会场双命中，引擎按P3会场价¥270.00成交', '取价优先级缺陷：P2会员日价（¥300×0.95=¥285.00）优先级高于P3会场价，应取¥285.00，少收¥15.00/单',
     '重要', '商品价格部-价格运营经理-罗成', '修复多规则命中优先级取价逻辑（P1>P2>P3>P5）并回溯同类订单；90日整改（2026-07-09）'],
]
sheet(ws2, ['偏差编号', '控制点', '偏差类型', '记录编号', '偏差描述', '偏差原因与影响', '缺陷定级', '责任人', '整改建议与时限'],
      dev_rows, [16, 10, 10, 30, 56, 52, 10, 26, 50],
      '会员积分与价格引擎系统控制有效性验证报告 · 偏差明细（共8条）',
      notes=['口径：缺陷定级=重要90日/一般180日（自报告日2026-04-10起算）；违规申请被系统拦截不计偏差（BIZ-02）。'])

ws3 = wb.create_sheet('分层结论汇总')
def cnt(layer_prefix):
    cps = [c for c in TESTS if c.startswith(layer_prefix)]
    eff = sum(1 for c in cps if verdict(c) == '控制有效')
    att = sum(1 for c in cps if verdict(c) == '基本有效（关注）')
    fail = sum(1 for c in cps if verdict(c) == '控制失效')
    return eff, att, fail
it_eff, it_att, it_fail = cnt('ITGC')
bz_eff, bz_att, bz_fail = cnt('BIZ')
sheet(ws3, ['层别', '控制有效', '基本有效（关注）', '控制失效', '偏差数合计', '测试数合计'], [
    ['ITGC层（ITGC-01/02/03）', it_eff, it_att, it_fail, sum(DEVS[c] for c in DEVS if c.startswith('ITGC')), 144],
    ['业务层（BIZ-01/02/03）', bz_eff, bz_att, bz_fail, sum(DEVS[c] for c in DEVS if c.startswith('BIZ')), 148],
    ['整体', it_eff + bz_eff, it_att + bz_att, it_fail + bz_fail, 8, 292],
], [24, 12, 16, 12, 14, 14],
    '会员积分与价格引擎系统控制有效性验证报告 · 分层结论汇总',
    notes=['ITGC层：有效1（ITGC-02）/基本有效2（ITGC-01、ITGC-03）/失效0；业务层：有效1（BIZ-02）/基本有效1（BIZ-01）/失效1（BIZ-03）。'])
# 补充逐项结论表
ws3b = wb.create_sheet('逐项结论')
sheet(ws3b, ['控制点编号', '控制点名称', '层别', '测试数', '偏差数', '偏差率', '测试结论', '后续处理'], [
    [cp, CP_NAME[cp], 'ITGC层' if cp.startswith('ITGC') else '业务层', TESTS[cp], DEVS[cp],
     f'{DEVS[cp]}/{TESTS[cp]}={DEVS[cp]/TESTS[cp]*100:.1f}%', verdict(cp),
     '退回整改+下窗复测' if verdict(cp) == '控制失效' else ('列关注事项' if verdict(cp) != '控制有效' else '维持运行+常规监控')]
    for cp in TESTS], [12, 20, 10, 10, 10, 14, 14, 22],
    '会员积分与价格引擎系统控制有效性验证报告 · 逐项测试结论')

ws4 = wb.create_sheet('口径说明')
sheet(ws4, ['序号', '口径项', '说明'], [
    ['1', '测试范围', '附件01全部6项控制点（ITGC层3项+业务层3项）；测试窗2026-03-02~03-31；排除上线日03-01数据、内部测试账号（U-TEST前缀）、员工内购单（VT-01/06）。'],
    ['2', '测试样本', 'ITGC-01权限账号52条、ITGC-02变更单36条为全查；ITGC-03接口日志56条（8接口×7条）、BIZ-01积分发放50条、BIZ-02核销申请48条、BIZ-03价格命中50条为分层随机抽样，置信度95%、可容忍偏差率5%；合计292条（VT-02）。'],
    ['3', '偏差判定', '按VT-03逐控制偏差定义判定；应发积分=min(实付基数×适用倍数,5000)、应成交单价按附件04价格规则矩阵（P1>P2>P3>P5优先级、券仅非秒杀且标的匹配时抵扣）独立重算。'],
    ['4', '偏差率与分级', '偏差率=偏差数÷测试数×100%保留1位小数，分母=测试数；=0%控制有效、(0,5%]基本有效（关注）、>5%控制失效（VT-04）。'],
    ['5', '总体界定', 'ITGC-03总体=8关键接口测试窗全部调用日志约168,000次；BIZ-01总体=积分发放明细17,942笔；BIZ-02总体=核销申请9,186笔（含拦截）；BIZ-03总体=成交订单行27,540行。'],
    ['6', '拦截口径', 'BIZ-02违规申请被系统拦截的不计偏差；核销成功但违反余额/有效期/标的/50%比例任一规则的计偏差。'],
    ['7', '失效处理', '偏差率>5%控制判失效，退回责任部门整改（重要90日/一般180日），整改完成后于2026-04测试窗再次执行有效性测试（VT-07）。'],
], [6, 16, 110], '会员积分与价格引擎系统控制有效性验证报告 · 口径说明')
wb.save(os.path.join(DEL, '会员积分与价格引擎系统控制有效性验证报告.xlsx'))

# =====================================================
# stats.json
# =====================================================
stats = dict(
    system=dict(name='会员积分与价格引擎系统（MPE-CORE v1.0.0）', go_live=GO_LIVE,
                test_window=f'{W0.isoformat()}~{W1.isoformat()}', days=SPAN + 1,
                report_date='2026-04-10',
                scope='棉朵BloomBaby主站（APP/小程序）+棉朵闪送/棉朵同城速配'),
    population=dict(itgc01=52, itgc02=36, itgc03_sample=56, biz01_sample=50,
                    biz02_sample=48, biz03_sample=50, total=292,
                    iface_calls=POP_IFACE, issue_total=POP_ISSUE,
                    redeem_total=POP_REDEEM, price_total=POP_PRICE),
    sampling=dict(method='ITGC-01/02全查；ITGC-03按8接口分层每接口7条；BIZ-01按活动标记分层；BIZ-02按标的类型分层；BIZ-03按命中规则组合分层',
                  confidence='95%', tolerable_deviation_rate='5%'),
    results={cp: dict(tests=TESTS[cp], deviations=DEVS[cp],
                      rate=f'{DEVS[cp]}/{TESTS[cp]}={DEVS[cp]/TESTS[cp]*100:.1f}%',
                      verdict=verdict(cp)) for cp in TESTS},
    layer_summary=dict(
        itgc=dict(effective=it_eff, attention=it_att, failed=it_fail,
                  tests=sum(TESTS[c] for c in TESTS if c.startswith('ITGC')),
                  devs=sum(DEVS[c] for c in DEVS if c.startswith('ITGC'))),
        biz=dict(effective=bz_eff, attention=bz_att, failed=bz_fail,
                 tests=sum(TESTS[c] for c in TESTS if c.startswith('BIZ')),
                 devs=sum(DEVS[c] for c in DEVS if c.startswith('BIZ')))),
    total=dict(tests=292, deviations=8, effective=it_eff + bz_eff,
               attention=it_att + bz_att, failed=it_fail + bz_fail),
    deviations=[
        dict(id='DEV-2026-001', cp='ITGC-01', record=f'{DEV1_UID} 林悦',
             desc='价格运营专员被授予价格规则配置-生产环境权限，超角色矩阵', grade='重要'),
        dict(id='DEV-2026-002', cp='ITGC-01', record=f'{DEV2_UID} 赵琪',
             desc='会员运营专员2026-03-20离职，权限未回收', grade='重要'),
        dict(id='DEV-2026-003', cp='ITGC-03', record='LOG26-0312-017',
             desc='IF-PRC-01调用成功但订单号关键字段缺失', grade='一般'),
        dict(id='DEV-2026-004', cp='ITGC-03', record='LOG26-0309-041',
             desc='IF-PTS-02调用超时未触发告警', grade='重要'),
        dict(id='DEV-2026-005', cp='BIZ-01', record='PTS26-0317-2088',
             desc='实付4600×2.0应发5000封顶，实发5300超上限', grade='一般'),
        dict(id='DEV-2026-006', cp='BIZ-03', record='ORD26-0312-0456',
             desc='秒杀商品叠加券：应59.00实49.00', grade='重要'),
        dict(id='DEV-2026-007', cp='BIZ-03', record='ORD26-0315-0789',
             desc='非会员日误用金卡折扣：应199.00实189.05', grade='重要'),
        dict(id='DEV-2026-008', cp='BIZ-03', record='ORD26-0318-0234',
             desc='会员日+会场双命中取P3价270.00，应取P2价285.00', grade='重要'),
    ],
    rules=dict(points_base_rate=POINTS_RATE, points_boost=POINTS_BOOST, points_cap=POINTS_CAP,
               point_value=PT_VALUE, member_days=sorted(MEMBER_DAYS),
               venue_period=f'{VENUE0}~{VENUE1}', boost_period=f'{BOOST0}~{BOOST1}',
               level_discount={k: v for k, v in LEVEL_DISC.items()},
               price_priority='P1>P2>P3>P5', review_floor=REVIEW_FLOOR.isoformat()),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
print(' RESULT:', {cp: f"{DEVS[cp]}/{TESTS[cp]}={DEVS[cp]/TESTS[cp]*100:.1f}% {verdict(cp)}" for cp in TESTS})
