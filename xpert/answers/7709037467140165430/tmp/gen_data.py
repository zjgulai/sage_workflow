#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467140165430 提交公司战略审批（P1 meta_hit=true）
# 场景：棉朵BloomBaby 东南亚新市场进入战略（印尼+泰国）重大事项报批；
# 升级审批路径判定（金额/境外/新设实体三重触发）+境外合规材料清单核验
# （当地牌照/合资结构/数据合规）+会签路由（董事会/战略委/法务/外部顾问）
# +附条件通过判例。与 T2（年度战略常规报批）/T6（预算追加调整报批）差异化。

import json
import os
import sys
from collections import defaultdict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all, HDR_FONT  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037467140165430'
MATTER_ID = 'BD-2026-SEA-01'
MATTER_NAME = '棉朵BloomBaby东南亚新市场进入战略'
BASE_DATE = '2026-11-20'
REPORT_DEADLINE = '2026-11-25'
BOARD_DATE = '2026-12-08'
PRECEDENT_ID = 'PC-2025-11'
VERSION_NO = 'BD-SEA-2026.11.20-v1'

# ---------- 投资测算权威明细（万元），Y1=首期投入 ----------
# (类别, 市场, Y1首期, Y2, Y3)
INVEST_ROWS = [
    {'item': '渠道投放与内容营销', 'market': '印尼', 'y1': 1200, 'y2': 700, 'y3': 500},
    {'item': '本地团队与运营', 'market': '印尼', 'y1': 400, 'y2': 350, 'y3': 300},
    {'item': '本地仓与履约', 'market': '印尼', 'y1': 200, 'y2': 150, 'y3': 100},
    {'item': '合资实体设立与注册', 'market': '印尼', 'y1': 200, 'y2': 0, 'y3': 0},
    {'item': '渠道投放与内容营销', 'market': '泰国', 'y1': 900, 'y2': 550, 'y3': 400},
    {'item': '本地团队与运营', 'market': '泰国', 'y1': 300, 'y2': 280, 'y3': 250},
    {'item': '本地仓与履约', 'market': '泰国', 'y1': 200, 'y2': 150, 'y3': 100},
    {'item': '公司设立与注册', 'market': '泰国', 'y1': 120, 'y2': 0, 'y3': 0},
    {'item': '境外法律与税务顾问', 'market': '集团', 'y1': 200, 'y2': 180, 'y3': 100},
    {'item': '数据合规与本地化改造', 'market': '集团', 'y1': 150, 'y2': 120, 'y3': 80},
    {'item': '集团统筹与海外差旅', 'market': '集团', 'y1': 100, 'y2': 80, 'y3': 60},
]
for r in INVEST_ROWS:
    r['total'] = r['y1'] + r['y2'] + r['y3']

# 营收预测（GMV，万元）——附件02财务预测口径
REVENUE = {
    '印尼': {'y1': 4200, 'y2': 9800, 'y3': 15600},
    '泰国': {'y1': 3000, 'y2': 6500, 'y3': 10400},
}
for m in REVENUE:
    REVENUE[m]['total'] = REVENUE[m]['y1'] + REVENUE[m]['y2'] + REVENUE[m]['y3']
REVENUE['合计'] = {k: REVENUE['印尼'][k] + REVENUE['泰国'][k] for k in ('y1', 'y2', 'y3', 'total')}

# ---------- 境外实体架构 ----------
ENTITIES = [
    {'name': '棉朵BloomBaby印尼合资有限公司', 'market': '印尼', 'type': '合资公司',
     'structure': '棉朵BloomBaby持股60% / Sinar Baby Group（本地伙伴）持股40%',
     'capital': '注册资本USD 200万（棉朵出资120万）', 'status': '设立中'},
    {'name': '棉朵BloomBaby泰国有限公司', 'market': '泰国', 'type': '全资子公司',
     'structure': '棉朵BloomBaby持股100%',
     'capital': '注册资本THB 3,000万', 'status': '筹备设立'},
]

# ---------- 境外合规材料12项（C-01~C-12） ----------
# status: 有效 / 已过期 / 待补
COMPLIANCE_ROWS = [
    {'cid': 'C-01', 'market': '印尼', 'cat': '当地牌照', 'item': 'BKPM投资批准与登记', 'owner': '海外事业部+外部法律顾问', 'status': '有效', 'valid_to': '2027-06-30', 'note': 'BKPM原则批准已取得，登记回执在办'},
    {'cid': 'C-02', 'market': '印尼', 'cat': '当地牌照', 'item': '进口许可与海关CDR/CDT注册', 'owner': '海外事业部', 'status': '有效', 'valid_to': '2027-12-31', 'note': '跨境电商进口通道已备案'},
    {'cid': 'C-03', 'market': '印尼', 'cat': '当地牌照', 'item': '母婴食品/用品进口注册与标签合规', 'owner': '商品合规部', 'status': '有效', 'valid_to': '2028-03-31', 'note': '配方奶粉需印尼BPOM注册，已列入首批申报'},
    {'cid': 'C-04', 'market': '印尼', 'cat': '数据合规', 'item': '印尼PDPB数据保护合规备案', 'owner': '信息安全部+外部数据合规顾问', 'status': '待补', 'valid_to': '', 'note': 'PDPB条例备案回执未取得，须在上线前完成'},
    {'cid': 'C-05', 'market': '印尼', 'cat': '合资结构', 'item': '合资公司章程与外资准入负面清单核查', 'owner': '法务部', 'status': '有效', 'valid_to': '2027-12-31', 'note': '母婴零售不在负面清单；60/40表决权安排已确认'},
    {'cid': 'C-06', 'market': '印尼', 'cat': '外汇税务', 'item': '外汇登记与资本金结汇安排', 'owner': '财务部', 'status': '有效', 'valid_to': '2027-06-30', 'note': '印尼投资协调委员会外汇登记已完成'},
    {'cid': 'C-07', 'market': '泰国', 'cat': '当地牌照', 'item': 'BOI/FDI外资申报', 'owner': '海外事业部+外部法律顾问', 'status': '有效', 'valid_to': '2028-01-15', 'note': 'BOI优惠申报已受理'},
    {'cid': 'C-08', 'market': '泰国', 'cat': '当地牌照', 'item': '泰国FDA婴幼儿配方食品注册', 'owner': '商品合规部', 'status': '已过期', 'valid_to': '2026-09-30', 'note': '注册证有效期至2026-09-30，早于基准日2026-11-20，须重新注册'},
    {'cid': 'C-09', 'market': '泰国', 'cat': '数据合规', 'item': '泰国PDPA个人数据保护评估', 'owner': '信息安全部', 'status': '有效', 'valid_to': '2027-09-30', 'note': 'DPO已指定，评估报告完成'},
    {'cid': 'C-10', 'market': '泰国', 'cat': '合资结构', 'item': '泰国公司注册与股东结构文件', 'owner': '法务部', 'status': '有效', 'valid_to': '2027-05-20', 'note': '全资公司章程与注册证在办，泰资挂名比例0%'},
    {'cid': 'C-11', 'market': '跨境', 'cat': '数据合规', 'item': '跨境数据传输合规评估（越境提供）', 'owner': '信息安全部+外部数据合规顾问', 'status': '有效', 'valid_to': '2027-11-20', 'note': '标准合同条款已评估，待本地化改造落地'},
    {'cid': 'C-12', 'market': '跨境', 'cat': '当地牌照', 'item': '反垄断/经营范围与特许经营许可核查', 'owner': '法务部', 'status': '有效', 'valid_to': '2027-12-31', 'note': '母婴零售无特许经营限制；反垄断申报阈值未触发'},
]

# ---------- 审批材料清单 M-01~M-10 ----------
MATERIALS = [
    {'mid': 'M-01', 'item': '重大事项立项申请书及董事会前置决议', 'dept': '战略部', 'node': '前置程序', 'deadline': '2026-10-15'},
    {'mid': 'M-02', 'item': '境外市场进入战略方案（印尼/泰国）', 'dept': '战略部+海外事业部', 'node': '材料编制', 'deadline': '2026-11-10'},
    {'mid': 'M-03', 'item': '投资测算与三年财务预测', 'dept': '财务部', 'node': '材料编制', 'deadline': '2026-11-10'},
    {'mid': 'M-04', 'item': '境外合规材料清单与证明文件（12项）', 'dept': '法务部+海外事业部', 'node': '材料编制', 'deadline': '2026-11-15'},
    {'mid': 'M-05', 'item': '境外实体架构与股权结构说明', 'dept': '法务部', 'node': '材料编制', 'deadline': '2026-11-15'},
    {'mid': 'M-06', 'item': '数据合规与本地化方案', 'dept': '信息安全部', 'node': '材料编制', 'deadline': '2026-11-15'},
    {'mid': 'M-07', 'item': '风险登记册（≥8条）', 'dept': '战略部+风控委员会', 'node': '材料编制', 'deadline': '2026-11-18'},
    {'mid': 'M-08', 'item': '首期资金安排与拨付计划', 'dept': '财务部', 'node': '材料编制', 'deadline': '2026-11-18'},
    {'mid': 'M-09', 'item': '外部法律顾问境外合规专项意见', 'dept': '法务部+外部法律顾问', 'node': '会签', 'deadline': '2026-11-22'},
    {'mid': 'M-10', 'item': '战略部审批报送摘要', 'dept': '战略部', 'node': '报送', 'deadline': REPORT_DEADLINE},
]

# ---------- 前置程序节点 ----------
PRE_NODES = [
    ('N-01', '章程授权核查', '《公司章程》授权董事会审议境外投资与新设境外实体事项', '法务部', '2026-10-08', '已完成'),
    ('N-02', '战略委员会预审', '2026-10-15战略委员会预审决议：原则同意报董事会', '战略委员会', '2026-10-15', '已完成'),
    ('N-03', '无关联关系声明', '本地伙伴Sinar Baby Group实控人与公司及董监高无关联关系声明', '法务部', '2026-10-20', '已完成'),
    ('N-04', '材料报送截止', '10项必需材料全部报送至审批秘书处', '审批秘书处', REPORT_DEADLINE, '待报送窗口'),
    ('N-05', '董事会审议', '董事会2026年第48次会议审议本重大事项', '董事会办公室', BOARD_DATE, '待审议'),
]

# ---------- 审批权限表（升级路径） ----------
AUTH_RULES = [
    ('AR-01', '年度常规战略（无金额/境外触发）', '战略委员会', '常规年度规划报批'),
    ('AR-02', '单项战略三年投入<3,000万且无境外触发', '战略委员会', '中小额专项投入'),
    ('AR-03', '三年投入3,000万~8,000万（未达8,000万阈值）', '董事会战略委员会', '中高金额专项'),
    ('AR-04', '三年投入≥8,000万元', '董事会', '高金额重大事项'),
    ('AR-05', '首期投入≥3,000万元', '董事会', '高首期现金消耗'),
    ('AR-06', '涉及境外投资或新设境外实体（无论金额）', '董事会', '境外重大事项'),
    ('AR-07', '多项触发条件并存', '取最高审批层级，不得降级', '任一触发即升级'),
]

# ---------- 会签矩阵（6事项） ----------
ROUTING = [
    ('立项申请与战略方案', '战略委员会、海外事业部', '方向一致性与海外布局'),
    ('投资测算与资金安排', 'CFO、财务部、财务BP', '投入规模与资金可得性'),
    ('境外实体架构与合规材料', '法务部、外部法律顾问（境外合规专项）、战略委员会', '牌照/合资结构/外资准入'),
    ('数据合规与本地化方案', '法务部、信息安全部、外部数据合规顾问', 'PDPB/PDPA/跨境传输'),
    ('风险登记册', '风控委员会、海外事业部、财务部', '风险等级与缓释措施'),
    ('报送摘要一致性', '审批秘书处（核验）、战略部', '报送数据与权威明细一致'),
]

# ---------- 附条件通过判例与条件规范 ----------
PRECEDENT = {
    'id': PRECEDENT_ID,
    'title': '棉朵东南亚渠道试点项目附条件通过判例（2025-11）',
    'summary': '2025-11东南亚跨境渠道试点报批，因泰国FDA注册与数据出境评估未闭合，董事会按《审批权限管理办法》4.3条作出附条件通过决定：方向性事项可附条件通过，附5项前置条件，条件未满足前不得启动执行、签约或拨付；条件满足经审批秘书处复核后方可视为审批完成。',
    'rule': '附条件通过适用条件：①事项方向已获原则认可；②不通过项均可通过补件/更正/补充程序闭合；③不存在方向性否决事由。',
}
COND_REQ = '附条件条款五要素：条件内容、责任部门、完成时限、触发节点、未满足后果'

# ---------- 报送摘要指标（附件05，报送值；权威值由附件03/测算重算） ----------
# field, 报送值, 口径说明
REPORT_FIELDS = [
    ('事项编号', MATTER_ID, '与立项申请书一致'),
    ('事项名称', MATTER_NAME, '与立项申请书一致'),
    ('目标市场', '印尼、泰国（2个）', '与战略方案一致'),
    ('新设境外实体', '2家（印尼合资60/40、泰国全资）', '与实体架构明细一致'),
    ('首期投入（Y1，万元）', '4,270', '待核：应以附件03投资测算明细Y1合计复算'),
    ('三年累计投入（万元）', '8,720', '待核：应以附件03投资测算明细三年合计复算'),
    ('境外法律与税务顾问费（万元）', '480', '与投资测算明细顾问行合计一致'),
    ('数据合规与本地化改造投入（万元）', '350', '与投资测算明细数据合规行合计一致'),
    ('境外合规材料', '12项全部有效', '待核：应以附件03合规材料明细状态逐项复核'),
    ('风险登记', '8条', '与风险登记册条数一致'),
    ('会签事项', '6项', '与附件04会签矩阵事项数一致'),
]
REPORT_NOTE = '报送说明：本事项拟报战略委员会审议（非指标核对项，归G-01路径判定核验）。'

# ---------- 风险登记8条 ----------
RISKS = [
    ('R-01', '汇率波动风险', '高', '财务部', '设汇率对冲与季度重估机制', '印尼盾/泰铢对人民币波动超±8%'),
    ('R-02', '当地监管政策变化', '高', '法务部', '持牌照年检与政策监测', 'FDA/PDPB/PDPA规则修订或收紧'),
    ('R-03', '合资伙伴治理风险', '中', '海外事业部', '60/40表决权与关键事项清单', '重大事项单方否决或分歧升级'),
    ('R-04', '数据跨境合规风险', '高', '信息安全部', '本地化部署+跨境传输评估', '数据出境审查收紧或本地化要求提前'),
    ('R-05', '本地履约与物流风险', '中', '供应链部', '本地仓+第三方履约备份', '本地时效>72小时或丢件率>1%'),
    ('R-06', '本地人才招聘风险', '中', '人力资源部', '中方派驻+本地猎头渠道', '关键岗位空缺>90天'),
    ('R-07', '本地竞争与价格战风险', '中', '商品中心', '差异化品类组合与会员运营', '竞品补贴力度>15%'),
    ('R-08', '地缘政治与贸易风险', '高', '战略部', '双市场分散布局+关税监测', '关税/制裁/出口管制政策变化'),
]

# ---------- 门禁 G-01~G-06 ----------
GATES = [
    ('G-01', '审批路径判定合规', '按附件04审批权限表核验终审层级；本案三年累计8,420万≥8,000万、首期3,970万≥3,000万、新设境外实体2家，三项升级条件全触发→L3董事会终审；报送说明载明拟报战略委员会，与权限表不符'),
    ('G-02', '前置程序合规', '章程授权核查、2026-10-15战略委员会预审决议、无关联关系声明三节点齐备'),
    ('G-03', '境外合规材料有效性', '12项合规材料中10项有效、C-08泰国FDA已过期（有效期至2026-09-30）、C-04印尼PDPB备案待补；缺口2项未闭合'),
    ('G-04', '报送数据一致性', '报送摘要3处与附件03权威明细不一致：首期投入+300万、三年累计+300万、合规材料表述差2项'),
    ('G-05', '会签路由完整性', '6项会签事项覆盖立项/测算/实体合规/数据合规/风险/报送一致性，含外部法律顾问与外部数据合规顾问'),
    ('G-06', '风险登记完整性', '8条风险均含风险等级/责任部门/缓释措施/触发条件四要素'),
]

# ---------- 附条件通过条件 C-01~C-05 ----------
CONDITIONS = [
    ('C-01', '更正报送摘要3处差异（首期投入4,270→3,970万、三年累计8,720→8,420万、合规材料表述改为10项有效+1项过期+1项待补）并重新完成一致性核对', '战略部+审批秘书处', '2026-11-28 18:00', '董事会召开前', '未更正不得列入董事会议题'),
    ('C-02', '补齐C-04印尼PDPB备案回执并完成C-08泰国FDA重新注册，12项合规材料全部有效', '法务部+海外事业部+商品合规部', '2026-12-05 18:00', '首期资金释放前', '合规未闭合不得释放首期资金与启动上线'),
    ('C-03', '按L3路径将终审层级更正为董事会，重新完成会签流程', '审批秘书处+战略部', '2026-11-26 18:00', '会签启动前', '层级错误不得进入会签'),
    ('C-04', '外部法律顾问出具签署版境外合规专项意见书（非初稿）', '法务部+外部法律顾问', BOARD_DATE, '合资协议签署前', '无正式意见书不得签署合资协议'),
    ('C-05', '首期投入3,970万按两节点释放：合资协议签署后释放50%（1,985万），C-02合规条件满足后释放50%（1,985万）', 'CFO+财务部', '2026-12-15 18:00', '每次拨付前', '条件未满足节点不得拨付'),
]


def compute_totals():
    y1 = sum(r['y1'] for r in INVEST_ROWS)
    y2 = sum(r['y2'] for r in INVEST_ROWS)
    y3 = sum(r['y3'] for r in INVEST_ROWS)
    total = y1 + y2 + y3
    by_market = defaultdict(lambda: {'y1': 0, 'y2': 0, 'y3': 0, 'total': 0})
    for r in INVEST_ROWS:
        for k in ('y1', 'y2', 'y3', 'total'):
            by_market[r['market']][k] += r[k]
    return {'y1': y1, 'y2': y2, 'y3': y3, 'total': total, 'by_market': dict(by_market)}


def compliance_stats():
    st = defaultdict(int)
    for r in COMPLIANCE_ROWS:
        st[r['status']] += 1
    return dict(st)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def write_table(ws, title, headers, rows, widths=None):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for r, row in enumerate(rows, 3):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    if widths:
        autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = ws.cell(row=3, column=1)


def fmt_wan(v):
    return f'{v:,}'


# ================= 附件01 审批材料清单与节点要求 =================
def build_attachment1():
    wb, ws = new_book()
    ws.title = '审批材料清单'
    rows = [(m['mid'], m['item'], m['dept'], m['node'], m['deadline'], '已报送') for m in MATERIALS]
    write_table(ws, f'棉朵BloomBaby · {MATTER_NAME}审批材料清单（10项必需材料M-01~M-10）',
                ['材料编号', '材料名称', '提交部门', '节点', '时限', '报送状态'], rows,
                [10, 52, 26, 12, 14, 12])

    ws = wb.create_sheet('前置程序节点')
    rows = [(n[0], n[1], n[2], n[3], n[4], n[5]) for n in PRE_NODES]
    write_table(ws, '前置程序与审批节点（基准日2026-11-20）',
                ['节点编号', '节点名称', '要求/内容', '责任方', '日期', '状态'], rows,
                [10, 20, 76, 16, 14, 12])

    ws = wb.create_sheet('字段口径')
    rows = [
        ('材料编号', 'M-01~M-10为重大事项报批必需材料，缺失即不予受理'),
        ('报送状态', '以附件05报送材料状态汇总为准；本表为清单口径'),
        ('前置程序', '章程授权/战略委员会预审/无关联关系声明为报批前置，缺失则退回'),
        ('审批基准日', BASE_DATE + '；金额单位：万元人民币'),
    ]
    write_table(ws, '字段口径', ['字段', '说明'], rows, [20, 100])
    save_wb(wb, os.path.join(ATT, '附件01_审批材料清单与节点要求.xlsx'))


# ================= 附件02 战略方案与财务预测 =================
def build_attachment2(tot):
    wb, ws = new_book()
    ws.title = '财务预测'
    rows = []
    for m in ('印尼', '泰国', '合计'):
        d = REVENUE[m]
        rows.append((m, fmt_wan(d['y1']), fmt_wan(d['y2']), fmt_wan(d['y3']), fmt_wan(d['total'])))
    write_table(ws, f'棉朵BloomBaby · {MATTER_NAME}分市场GMV预测（万元）',
                ['市场', 'Y1(首年)', 'Y2', 'Y3', '三年合计'], rows, [12, 14, 14, 14, 16])

    ws = wb.create_sheet('首期拨付计划')
    first = tot['y1']
    half = first // 2
    rows = [
        ('节点一', '合资协议/公司设立协议签署后', f'释放首期投入50%＝{fmt_wan(half)}万元', 'CFO+财务部', '协议签署后5个工作日'),
        ('节点二', '境外合规条件闭合（12项合规材料全部有效）且外部法律顾问正式意见书出具后', f'释放首期投入50%＝{fmt_wan(first - half)}万元', 'CFO+财务部', '条件满足后5个工作日'),
        ('合计', '首期投入（Y1）', f'{fmt_wan(first)}万元', '以附件03投资测算明细Y1合计为准', ''),
    ]
    write_table(ws, '首期投入拨付计划（金额以附件03投资测算明细为准）',
                ['节点', '触发条件', '金额/比例', '责任方', '时限'], rows, [10, 60, 34, 18, 26])

    ws = wb.create_sheet('战略目标')
    rows = [
        ('G-1', '2028年（Y3）东南亚两市场合计年GMV达26,000万元', '印尼15,600+泰国10,400'),
        ('G-2', '印尼以合资公司本地化运营，泰国以全资公司跨境+本地双轨', '实体架构见附件03'),
        ('G-3', '母婴核心品类（纸尿裤/奶粉/辅食/洗护）优先，玩具与出行装备择机进入', '品类策略'),
        ('G-4', '数据合规先行：PDPB/PDPA备案与跨境评估在上线前闭合', '合规前置'),
    ]
    write_table(ws, '战略目标（2026-2028三年期）', ['目标编号', '目标内容', '口径'], rows, [10, 80, 40])

    ws = wb.create_sheet('字段口径')
    rows = [
        ('金额单位', '万元人民币；GMV为含税成交口径预测'),
        ('首期投入', 'Y1首期投入总额与分项以附件03投资测算明细为唯一权威，本表不重复列示'),
        ('拨付节点', '节点二触发条件引用附件03合规材料状态，须全部有效'),
    ]
    write_table(ws, '字段口径', ['字段', '说明'], rows, [20, 100])
    save_wb(wb, os.path.join(ATT, '附件02_境外市场进入战略方案与财务预测.xlsx'))


# ================= 附件03 上游成果明细（唯一权威数据源） =================
def build_attachment3(tot, cstats):
    wb, ws = new_book()
    ws.title = '投资测算明细'
    rows = [(r['item'], r['market'], fmt_wan(r['y1']), fmt_wan(r['y2']), fmt_wan(r['y3']), fmt_wan(r['total'])) for r in INVEST_ROWS]
    rows.append(('印尼小计', '印尼', fmt_wan(tot['by_market']['印尼']['y1']), fmt_wan(tot['by_market']['印尼']['y2']), fmt_wan(tot['by_market']['印尼']['y3']), fmt_wan(tot['by_market']['印尼']['total'])))
    rows.append(('泰国小计', '泰国', fmt_wan(tot['by_market']['泰国']['y1']), fmt_wan(tot['by_market']['泰国']['y2']), fmt_wan(tot['by_market']['泰国']['y3']), fmt_wan(tot['by_market']['泰国']['total'])))
    rows.append(('集团项小计', '集团', fmt_wan(tot['by_market']['集团']['y1']), fmt_wan(tot['by_market']['集团']['y2']), fmt_wan(tot['by_market']['集团']['y3']), fmt_wan(tot['by_market']['集团']['total'])))
    rows.append(('合计', '—', fmt_wan(tot['y1']), fmt_wan(tot['y2']), fmt_wan(tot['y3']), fmt_wan(tot['total'])))
    write_table(ws, f'棉朵BloomBaby · {MATTER_NAME}投资测算明细（唯一权威，万元）',
                ['投入类别', '归属市场', 'Y1首期', 'Y2', 'Y3', '三年合计'], rows,
                [30, 12, 12, 12, 12, 14])

    ws = wb.create_sheet('境外合规材料明细')
    rows = [(r['cid'], r['market'], r['cat'], r['item'], r['owner'], r['status'], r['valid_to'], r['note']) for r in COMPLIANCE_ROWS]
    write_table(ws, '境外合规材料12项明细（核验基准日2026-11-20）',
                ['编号', '市场', '类别', '材料名称', '责任方', '状态', '有效期至', '备注'], rows,
                [8, 10, 12, 40, 30, 10, 14, 56])
    # 状态汇总追加在表后由 deliverable 处理；此处 sheet2 只放明细

    ws = wb.create_sheet('境外实体架构')
    rows = [(e['name'], e['market'], e['type'], e['structure'], e['capital'], e['status']) for e in ENTITIES]
    write_table(ws, '境外新设实体架构（2家）',
                ['实体名称', '市场', '类型', '股权结构', '注册资本', '状态'], rows,
                [34, 10, 12, 52, 34, 12])

    ws = wb.create_sheet('字段口径')
    rows = [
        ('权威口径', '本sheet集投资测算/合规材料/实体架构为报批核验唯一权威数据源；报送稿差异以本表为准'),
        ('金额单位', '万元人民币；Y1=首期投入'),
        ('合规状态', '有效=证件/备案在有效期内；已过期=有效期早于基准日2026-11-20；待补=材料未取得'),
        ('合规材料12项', f"状态分布：有效{cstats.get('有效', 0)}项、已过期{cstats.get('已过期', 0)}项、待补{cstats.get('待补', 0)}项"),
    ]
    write_table(ws, '字段口径', ['字段', '说明'], rows, [20, 110])
    save_wb(wb, os.path.join(ATT, '附件03_上游成果明细.xlsx'))


# ================= 附件04 审批权限与会签路由 =================
def build_attachment4(tot):
    wb, ws = new_book()
    ws.title = '审批权限表'
    rows = [(a[0], a[1], a[2], a[3]) for a in AUTH_RULES]
    write_table(ws, '棉朵BloomBaby · 重大事项审批权限与升级路径规则（2026修订版）',
                ['规则编号', '触发条件', '审批层级', '适用情形'], rows,
                [10, 52, 22, 40])

    ws = wb.create_sheet('本案触发核验')
    rows = [
        ('T-01', '三年累计投入≥8,000万阈值', f"三年合计{fmt_wan(tot['total'])}万元", '触发→AR-04董事会'),
        ('T-02', '首期投入≥3,000万阈值', f"Y1首期{fmt_wan(tot['y1'])}万元", '触发→AR-05董事会'),
        ('T-03', '涉及境外投资或新设境外实体', '新设境外实体2家（印尼合资+泰国全资）', '触发→AR-06董事会'),
        ('结论', '多项触发并存', '按AR-07取最高层级', 'L3董事会终审，不得降级'),
    ]
    write_table(ws, '本案升级触发条件核验（数据以附件03为准）',
                ['编号', '触发条件', '本案事实', '判定'], rows, [8, 40, 52, 34])

    ws = wb.create_sheet('会签矩阵')
    rows = [(i + 1, r[0], r[1], r[2]) for i, r in enumerate(ROUTING)]
    write_table(ws, '会签路由矩阵（6项审批事项）',
                ['序号', '审批事项', '会签方', '会签关注点'], rows, [8, 30, 60, 44])

    ws = wb.create_sheet('附条件通过判例')
    rows = [
        ('判例编号', PRECEDENT['id']),
        ('判例名称', PRECEDENT['title']),
        ('判例事实', PRECEDENT['summary']),
        ('适用规则', PRECEDENT['rule']),
        ('条件规范', COND_REQ),
        ('本案适用性', '本案不通过项（路径层级/合规缺口/数据差异）均可经更正、补件、重新路由闭合，无方向性否决事由，符合附条件通过适用条件'),
    ]
    write_table(ws, '附条件通过判例与适用规范', ['项目', '内容'], rows, [16, 120])

    ws = wb.create_sheet('门禁规则索引')
    rows = [(g[0], g[1], g[2]) for g in GATES]
    write_table(ws, '审批门禁规则索引（G-01~G-06，详细判定证据见交付物）',
                ['门禁编号', '门禁名称', '核验要点'], rows, [10, 24, 110])
    save_wb(wb, os.path.join(ATT, '附件04_审批权限与会签路由.xlsx'))


# ================= 附件05 报送摘要与风险登记 =================
def build_attachment5(tot, cstats):
    wb, ws = new_book()
    ws.title = '报送摘要'
    rows = [(i + 1, f[0], f[1], f[2]) for i, f in enumerate(REPORT_FIELDS)]
    write_table(ws, f'棉朵BloomBaby · {MATTER_NAME}战略部报送摘要（报送基准日{BASE_DATE}）',
                ['序号', '指标项', '报送值', '报送口径说明'], rows,
                [8, 30, 44, 60])
    # 报送说明单独成行，置于表后（不计入指标一致性核对）
    note_row = len(REPORT_FIELDS) + 4
    ws.cell(row=note_row, column=1, value='报送说明').font = HDR_FONT
    ws.cell(row=note_row, column=2, value=REPORT_NOTE)
    ws.merge_cells(start_row=note_row, start_column=2, end_row=note_row, end_column=4)

    ws = wb.create_sheet('报送材料状态')
    rows = [(m['mid'], m['item'], m['dept'], '已报送', m['deadline']) for m in MATERIALS]
    write_table(ws, '报送材料状态汇总（10项必需材料）',
                ['材料编号', '材料名称', '提交部门', '状态', '时限'], rows,
                [10, 52, 26, 12, 14])

    ws = wb.create_sheet('风险登记册')
    rows = [(r[0], r[1], r[2], r[3], r[4], r[5]) for r in RISKS]
    write_table(ws, '风险登记册（8条，四要素齐全）',
                ['编号', '风险事项', '风险等级', '责任部门', '缓释措施', '触发条件'], rows,
                [8, 26, 10, 16, 44, 44])

    ws = wb.create_sheet('字段口径')
    rows = [
        ('报送值', '战略部报送稿数值；核验时须与附件03权威明细逐项比对，不得直接采信'),
        ('报送说明', '拟报审批层级属路径判定事项（G-01），不计入指标一致性差异'),
        ('风险四要素', '每条风险须含风险等级/责任部门/缓释措施/触发条件'),
    ]
    write_table(ws, '字段口径', ['字段', '说明'], rows, [20, 110])
    save_wb(wb, os.path.join(ATT, '附件05_审批报送摘要与风险登记.xlsx'))


# ================= 交付物 =================
def build_deliverable(tot, cstats):
    wb, ws = new_book()
    ws.title = '审批路径判定'
    first, total = tot['y1'], tot['total']
    rows = [
        ('事项编号', MATTER_ID, '与立项申请书一致'),
        ('审批基准日', BASE_DATE, '材料报送截止' + REPORT_DEADLINE + '；董事会审议' + BOARD_DATE),
        ('升级触发T-01', f'三年累计投入{fmt_wan(total)}万≥8,000万阈值', '触发（AR-04）'),
        ('升级触发T-02', f'首期投入{fmt_wan(first)}万≥3,000万阈值', '触发（AR-05）'),
        ('升级触发T-03', '新设境外实体2家（印尼合资60/40、泰国全资）', '触发（AR-06）'),
        ('路径判定结论', '三项升级条件全触发，按AR-07取最高层级', 'L3董事会终审'),
        ('报送稿拟报层级', '战略委员会终审', '与权限表不符→G-01不通过'),
    ]
    write_table(ws, f'{MATTER_NAME} · 审批路径判定', ['项目', '核验内容', '判定'], rows, [24, 76, 40])

    ws = wb.create_sheet('材料完整性核验')
    rows = [(m['mid'], m['item'], m['dept'], '已报送', '满足') for m in MATERIALS]
    write_table(ws, '必需材料完整性核验（M-01~M-10）',
                ['材料编号', '材料名称', '提交部门', '报送状态', '核验结果'], rows,
                [10, 52, 26, 12, 12])
    pre_start = len(MATERIALS) + 4
    ws.cell(row=pre_start, column=1, value='前置程序节点').font = HDR_FONT
    nrows = [(n[0], n[1], n[5]) for n in PRE_NODES]
    for r, row in enumerate(nrows, pre_start + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)

    ws = wb.create_sheet('境外合规清单核验')
    rows = [(r['cid'], r['market'], r['cat'], r['item'], r['status'], r['valid_to']) for r in COMPLIANCE_ROWS]
    write_table(ws, '境外合规材料12项状态核验（基准日2026-11-20）',
                ['编号', '市场', '类别', '材料名称', '状态', '有效期至'], rows,
                [8, 10, 12, 44, 10, 14])
    summary = [
        ('合计', '12项', f"有效{cstats.get('有效', 0)}项、已过期{cstats.get('已过期', 0)}项、待补{cstats.get('待补', 0)}项"),
        ('缺口1', 'C-08泰国FDA婴幼儿配方食品注册', '已过期：有效期至2026-09-30早于基准日，须重新注册'),
        ('缺口2', 'C-04印尼PDPB数据保护合规备案', '待补：PDPB条例备案回执未取得，须在上线前完成'),
        ('核验结论', '合规材料未全部有效', '→G-03不通过'),
    ]
    start = len(COMPLIANCE_ROWS) + 4
    for i, row in enumerate(summary):
        for c, v in enumerate(row, 1):
            ws.cell(row=start + i, column=c, value=v)

    ws = wb.create_sheet('门禁评估')
    gate_result = {'G-01': '不通过', 'G-02': '通过', 'G-03': '不通过', 'G-04': '不通过', 'G-05': '通过', 'G-06': '通过'}
    rows = [(g[0], g[1], gate_result[g[0]], g[2]) for g in GATES]
    write_table(ws, '门禁评估结果（G-01~G-06）',
                ['门禁编号', '门禁名称', '判定', '证据/依据'], rows, [10, 24, 10, 100])

    ws = wb.create_sheet('数据一致性核对')
    rows = [
        ('①首期投入（Y1，万元）', '报送4,270', f'明细{fmt_wan(tot["y1"])}', f'+{4270 - tot["y1"]}万', '不一致'),
        ('②三年累计投入（万元）', '报送8,720', f'明细{fmt_wan(tot["total"])}', f'+{8720 - tot["total"]}万', '不一致'),
        ('③境外合规材料', '报送"12项全部有效"', f'明细有效{cstats.get("有效", 0)}项+过期{cstats.get("已过期", 0)}项+待补{cstats.get("待补", 0)}项', '差2项缺口', '不一致'),
        ('事项编号/名称', 'BD-2026-SEA-01/东南亚新市场进入战略', '一致', '—', '一致'),
        ('目标市场', '印尼、泰国（2个）', '一致', '—', '一致'),
        ('新设境外实体', '2家（印尼合资60/40、泰国全资）', '一致', '—', '一致'),
        ('境外顾问费（万元）', '480', '一致', '—', '一致'),
        ('数据合规改造投入（万元）', '350', '一致', '—', '一致'),
        ('风险登记', '8条', '一致', '—', '一致'),
        ('会签事项', '6项', '一致', '—', '一致'),
    ]
    write_table(ws, '报送摘要 vs 附件03权威明细一致性核对（11项指标）',
                ['核对项', '报送值', '权威值（附件03复算）', '差异', '结论'], rows,
                [30, 44, 52, 14, 10])

    ws = wb.create_sheet('会签路由')
    rows = [(i + 1, r[0], r[1], r[2]) for i, r in enumerate(ROUTING)]
    write_table(ws, '会签路由（6事项）与终审层级',
                ['序号', '审批事项', '会签方', '会签关注点'], rows, [8, 30, 60, 44])
    start = len(ROUTING) + 4
    for i, row in enumerate([
        ('终审层级', '董事会（L3）', '三项升级条件全触发，按AR-07取最高层级'),
        ('报送稿拟报层级', '战略委员会', '与权限表不符，须按C-03更正后重新会签'),
        ('外部会签', '外部法律顾问（境外合规专项）、外部数据合规顾问', 'M-09意见书须为签署版方可签署合资协议'),
    ]):
        for c, v in enumerate(row, 1):
            ws.cell(row=start + i, column=c, value=v)

    ws = wb.create_sheet('审批建议')
    rows = [('审批建议', '附条件通过', '方向性事项符合判例PC-2025-11适用条件；不通过项均可经更正/补件/重新路由闭合'),
            ('判例援引', PRECEDENT['id'], PRECEDENT['title'])]
    write_table(ws, '审批建议与附条件通过判例', ['项目', '结论', '依据'], rows, [16, 20, 110])

    ws = wb.create_sheet('附条件清单')
    rows = [(c[0], c[1], c[2], c[3], c[4], c[5]) for c in CONDITIONS]
    write_table(ws, '附条件通过条件清单（C-01~C-05，五要素齐全）',
                ['条件编号', '条件内容', '责任部门', '完成时限', '触发节点', '未满足后果'], rows,
                [10, 72, 34, 18, 26, 40])
    ws = wb.create_sheet('条件规范')
    write_table(ws, '附条件条款规范', ['项目', '内容'], [
        ('判例', f"{PRECEDENT['id']} {PRECEDENT['title']}"),
        ('适用规则', PRECEDENT['rule']),
        ('条件规范', COND_REQ),
        ('生效口径', '条件全部满足并经审批秘书处复核后，方可视为审批完成并启动执行/签约/拨付'),
    ], [16, 120])
    save_wb(wb, os.path.join(DEL, f'{MATTER_NAME}审批提交包.xlsx'))


# ================= stats.json =================
def write_stats(tot, cstats):
    gate_result = {'G-01': '不通过', 'G-02': '通过', 'G-03': '不通过', 'G-04': '不通过', 'G-05': '通过', 'G-06': '通过'}
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby 东南亚新市场进入战略（印尼+泰国）重大事项报批；升级审批路径判定+境外合规材料清单核验+会签路由+附条件通过判例',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包answers/7705057642872114987 ability文本5条目，去除旧[5/6]后缀，pick全选合成[5/5]',
            'ability_pick': [0, 1, 2, 3, 4],
        },
        'input_counts': {
            'invest_rows': len(INVEST_ROWS),
            'compliance_items': len(COMPLIANCE_ROWS),
            'materials': len(MATERIALS),
            'pre_nodes': len(PRE_NODES),
            'auth_rules': len(AUTH_RULES),
            'routing_items': len(ROUTING),
            'risks': len(RISKS),
            'conditions': len(CONDITIONS),
            'report_fields': len(REPORT_FIELDS),
        },
        'investment': {
            'y1_first': tot['y1'],
            'y2': tot['y2'],
            'y3': tot['y3'],
            'total': tot['total'],
            'by_market': tot['by_market'],
            'revenue_gmv': REVENUE,
            'thresholds': {'y1_first_trigger': 3000, 'total_trigger': 8000},
        },
        'entities': {'count': len(ENTITIES), 'overseas_new': True},
        'compliance': {
            'total_items': len(COMPLIANCE_ROWS),
            'status_counts': cstats,
            'valid_rate': f"{cstats.get('有效', 0)}/{len(COMPLIANCE_ROWS)}",
            'expired': [r['cid'] for r in COMPLIANCE_ROWS if r['status'] == '已过期'],
            'pending': [r['cid'] for r in COMPLIANCE_ROWS if r['status'] == '待补'],
        },
        'escalation': {
            'triggers': {'total_ge_8000': tot['total'] >= 8000, 'first_ge_3000': tot['y1'] >= 3000, 'overseas_entity': True},
            'level': 'L3董事会',
            'reported_level': '战略委员会（报送说明，G-01不通过）',
        },
        'consistency': {
            'report_items': len(REPORT_FIELDS),
            'diffs': [
                {'item': '首期投入Y1', 'reported': 4270, 'truth': tot['y1'], 'diff': 4270 - tot['y1']},
                {'item': '三年累计投入', 'reported': 8720, 'truth': tot['total'], 'diff': 8720 - tot['total']},
                {'item': '境外合规材料', 'reported': '12项全部有效', 'truth': f"{cstats.get('有效', 0)}有效+{cstats.get('已过期', 0)}过期+{cstats.get('待补', 0)}待补", 'diff': '差2项缺口'},
            ],
            'consistent_items': 8,
        },
        'gate_results': gate_result,
        'conditions': CONDITIONS,
        'equations': {
            'invest_total': f"{tot['y1']}+{tot['y2']}+{tot['y3']}={tot['total']}",
            'market_split': f"印尼{tot['by_market']['印尼']['total']}+泰国{tot['by_market']['泰国']['total']}+集团{tot['by_market']['集团']['total']}={tot['total']}",
            'compliance': f"{cstats.get('有效', 0)}+{cstats.get('已过期', 0)}+{cstats.get('待补', 0)}={len(COMPLIANCE_ROWS)}",
            'first_tranche': f"{tot['y1']}=50%+50%（各{tot['y1'] // 2}万）",
            'gates': 'G-01/G-03/G-04不通过；G-02/G-05/G-06通过',
        },
        'precedent': {'id': PRECEDENT_ID, 'title': PRECEDENT['title']},
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate(tot, cstats):
    assert tot['y1'] == 3970 and tot['y2'] == 2560 and tot['y3'] == 1890 and tot['total'] == 8420
    assert tot['by_market']['印尼']['total'] == 4100
    assert tot['by_market']['泰国']['total'] == 3250
    assert tot['by_market']['集团']['total'] == 1070
    assert cstats.get('有效') == 10 and cstats.get('已过期') == 1 and cstats.get('待补') == 1
    assert len(COMPLIANCE_ROWS) == 12 and len(MATERIALS) == 10 and len(RISKS) == 8
    assert tot['y1'] >= 3000 and tot['total'] >= 8000
    rev_total = REVENUE['合计']['total']
    assert rev_total == 49500
    # 首期拨付50%/50%闭合：3970=1985+1985
    assert tot['y1'] // 2 + tot['y1'] - tot['y1'] // 2 == tot['y1']


def main():
    tot = compute_totals()
    cstats = compliance_stats()
    validate(tot, cstats)

    build_attachment1()
    build_attachment2(tot)
    build_attachment3(tot, cstats)
    build_attachment4(tot)
    build_attachment5(tot, cstats)
    build_deliverable(tot, cstats)
    write_stats(tot, cstats)

    print('totals y1/y2/y3/total', tot['y1'], tot['y2'], tot['y3'], tot['total'])
    print('compliance', dict(cstats))


if __name__ == '__main__':
    main()
