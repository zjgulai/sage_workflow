#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057113949376283 · 关务与贸易合规工作流/跟踪海关放行状态
场景：棉朵BloomBaby 海外运营中心关务专员，基准日2025-11-01，双11备货关键期，
对17票在途报关货物（US FBA美西/EU FBA德国/MX海外仓/保税进口仓4条线路）做
海关放行状态全量跟踪，输出《在途货物海关放行状态跟踪与异常处置建议表》。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算，可由附件复算。
"""
import json, os
from datetime import date
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = date(2025, 11, 1)

def wd_between(d1, d2):
    """d1(含)~d2(含)之间的工作日数(周一至周五)"""
    n, cur = 0, d1
    while cur <= d2:
        if cur.weekday() < 5: n += 1
        cur = cur.fromordinal(cur.toordinal() + 1)
    return n

def pd(s): return date.fromisoformat(s)

# ============ 在途货物清单（附件01 数据源） ============
# (票号, 报关单号, 提单号, 渠道仓, 目的港, 运输方式, 离境日, 预计到港日, 品类, 件数, 申报货值USD, 单证状态)
SHIPMENTS = [
 ('BG-US-01', 'US-IMP-20251028-0117', 'COSU6501283741', 'FBA美西(ONT8)', '洛杉矶/长滩', '海运', '2025-10-02', '2025-11-06', '纸尿裤NB系列', 12000, 85000, '齐全'),
 ('BG-US-02', 'US-IMP-20251031-0245', 'MAEU8821459063', 'FBA美西(ONT8)', '洛杉矶/长滩', '海运', '2025-10-05', '2025-11-08', '婴儿车BB系列', 800, 62000, '齐全'),
 ('BG-US-03', 'US-IMP-20251101-0312', 'HLCUSHA2509B221', 'FBA美西(ONT8)', '洛杉矶/长滩', '海运', '2025-10-08', '2025-11-12', '奶瓶BF系列', 15000, 36000, '齐全'),
 ('BG-US-04', 'US-IMP-20251102-0408', 'MEDUXT5521789034', 'FBA美西(ONT8)', '洛杉矶/长滩', '海运', '2025-10-10', '2025-11-15', '床品套件BS-4P', 6000, 45000, '齐全'),
 ('BG-US-05', 'US-IMP-20251103-0515', 'YMLU5512387609', 'FBA美西(LGB8)', '洛杉矶/长滩', '空运', '2025-10-28', '2025-11-04', '玩具TK-100/SW-60', 4000, 22000, '齐全'),
 ('BG-US-06', 'US-IMP-20251104-0622', 'ONEYTA2208A4417', 'FBA美西(LGB8)', '洛杉矶/长滩', '海运', '2025-10-12', '2025-11-18', '洗护BS-300/CM-50', 8000, 28000, '不符(见台账)'),
 ('BG-EU-01', 'DE-IMP-20251028-0089', 'MSCU9021463387', 'FBA欧洲(LBA4)', '汉堡/鹿特丹', '海运', '2025-10-03', '2025-11-07', '纸尿裤NB系列', 10000, 78000, '齐全'),
 ('BG-EU-02', 'DE-IMP-20251031-0156', 'CMAU4712385502', 'FBA欧洲(LBA4)', '汉堡/鹿特丹', '海运', '2025-10-06', '2025-11-12', '婴儿车BB系列', 800, 58000, '齐全'),
 ('BG-EU-03', 'DE-IMP-20251101-0223', 'MEDUXT5521834119', 'FBA欧洲(LBA4)', '汉堡/鹿特丹', '海运', '2025-10-09', '2025-11-14', '辅食机FM-02/水壶PT-03', 3000, 52000, '齐全'),
 ('BG-EU-04', 'DE-IMP-20251102-0301', 'HLCUSHA2509B287', 'FBA欧洲(LBA4)', '汉堡/鹿特丹', '海运', '2025-10-11', '2025-11-08', '床品套件/睡袋SW-01', 5000, 41000, '齐全'),
 ('BG-MX-01', 'MX-PED-20251029-0044', 'OOLU8901456732', '墨西哥海外仓(MTY)', '曼萨尼约', '海运', '2025-10-04', '2025-11-08', '纸尿裤NB+湿巾FW-80', 9000, 35000, '齐全'),
 ('BG-MX-02', 'MX-PED-20251031-0112', 'TLLU5201482937', '墨西哥海外仓(MTY)', '曼萨尼约', '海运', '2025-10-07', '2025-11-11', '奶瓶BF/吸管杯SC-250', 6000, 19000, '齐全'),
 ('BG-MX-03', 'MX-PED-20251101-0189', 'MAEU8821460274', '墨西哥海外仓(MTY)', '曼萨尼约', '海运', '2025-10-10', '2025-11-13', '玩具TK-100', 3000, 12000, '齐全'),
 ('BG-CN-01', 'CN-BOND-20251026-0771', 'COSU6501295542', '保税仓(上海浦东)', '上海/广州保税区', '海运', '2025-10-01', '2025-11-05', '纸尿裤NB系列', 11000, 58000, '齐全'),
 ('BG-CN-02', 'CN-BOND-20251102-0855', 'EKCH1012078331', '保税仓(上海浦东)', '上海/广州保税区', '空运', '2025-10-20', '2025-11-03', '奶瓶BF/辅食机FM-02', 4000, 16000, '齐全'),
 ('BG-CN-03', 'CN-BOND-20251103-0920', 'MEDUXT5521977802', '保税仓(上海浦东)', '上海/广州保税区', '海运', '2025-10-13', '2025-11-09', '床品套件/洗护BS-300', 6000, 24000, '齐全'),
 ('BG-CN-04', 'CN-BOND-20251104-0988', 'HLCUSHA2509B356', '保税仓(上海浦东)', '上海/广州保税区', '海运', '2025-10-15', '2025-11-06', '全品类年货节补货', 5000, 30000, '齐全'),
]
SHIP = {s[0]: s for s in SHIPMENTS}

# ============ 海关放行状态台账（附件02 数据源） ============
# (票号, 清关状态, 查验类型, 申报日期, 放行日期, 扣留通知日期, 扣留原因, 补充资料状态, 海关状态说明)
STATUS = {
 'BG-US-01': ('已放行', '机检', '2025-10-24', '2025-10-28', None, None, '无', 'CBP机检通过，正常放行'),
 'BG-US-02': ('查验中', '开箱查验', '2025-10-24', None, None, None, '不需要', 'CBP intensive exam，商品抽样检测中'),
 'BG-US-03': ('扣留', '归类质疑', '2025-10-26', None, '2025-10-26', '归类质疑：奶瓶申报3924.10.00，海关认为应归3924.90.00，要求提供材质与用途说明', '待提交', 'CBP归类复核中，需48h内补充说明'),
 'BG-US-04': ('已放行', '文审', '2025-10-27', '2025-10-30', None, None, '无', 'CBP文审通过，正常放行'),
 'BG-US-05': ('查验中', '文审', '2025-10-29', None, None, None, '不需要', 'CBP document review，发票与舱单核对中'),
 'BG-US-06': ('扣留', '单证不符', '2025-10-29', None, '2025-10-29', '单证不符：商业发票总金额与舱单/装箱单不一致（差异USD 2,300），须更正发票', '待提交', 'CBP要求更正单证后重新审核'),
 'BG-EU-01': ('已放行', '机检', '2025-10-25', '2025-10-29', None, None, '无', 'Zoll机检通过，正常放行'),
 'BG-EU-02': ('查验中', '开箱查验', '2025-10-26', None, None, None, '不需要', 'Zoll intensive exam，婴儿车整车抽检中'),
 'BG-EU-03': ('扣留', '归类质疑', '2025-10-27', None, '2025-10-27', '归类质疑：辅食机申报8509.40.90，海关认为应归8516.79.90，要求提供技术参数与检测报告', '待提交', 'Zoll归类复核中，需5个工作日内答复'),
 'BG-EU-04': ('已放行', '文审', '2025-10-28', '2025-10-31', None, None, '无', 'Zoll文审通过，正常放行'),
 'BG-MX-01': ('已放行', '机检', '2025-10-26', '2025-10-30', None, None, '无', 'SAT机检通过，正常放行'),
 'BG-MX-02': ('查验中', '机检', '2025-10-25', None, None, None, '不需要', 'SAT机检+抽样，清关代理跟进中'),
 'BG-MX-03': ('扣留', '原产地证缺失', '2025-10-28', None, '2025-10-28', '原产地证缺失：未提供FORM JV/非JV原产地证明，影响协定税率适用', '待提交', 'SAT要求补办原产地证后重新审核'),
 'BG-CN-01': ('已放行', '机检', '2025-10-23', '2025-10-27', None, None, '无', '保税进口机检通过，正常放行'),
 'BG-CN-02': ('查验中', '文审', '2025-10-29', None, None, None, '不需要', '保税进口文审，品名与HS编码核对中'),
 'BG-CN-03': ('扣留', '低报价格嫌疑', '2025-10-30', None, '2025-10-30', '低报价格嫌疑：申报单价低于同类成交价格，海关启动价格审核，要求提供成交价格证明', '待提交', '海关价格审核中，需10个工作日内答复'),
 'BG-CN-04': ('已放行', '文审', '2025-10-29', '2025-10-31', None, None, '无', '保税进口文审通过，正常放行'),
}

# ============ 大促到货排期与安全库存（附件03 数据源） ============
# (线路, 品类, 双11前需到货件数(11-08), 需到货日, 备注)
DEMAND = [
 ('FBA美西(ONT8/LGB8)', '纸尿裤NB系列', 15000, '2025-11-08', '双11主推，安全库存口径'),
 ('FBA美西(ONT8/LGB8)', '婴儿车BB系列', 1000, '2025-11-08', '高客单引流款'),
 ('FBA美西(ONT8/LGB8)', '奶瓶BF系列', 10000, '2025-11-08', '复购耗材'),
 ('FBA美西(ONT8/LGB8)', '床品套件BS-4P', 5000, '2025-11-08', '成长期'),
 ('FBA美西(ONT8/LGB8)', '玩具TK-100/SW-60', 4000, '2025-11-08', '双11礼赠'),
 ('FBA美西(ONT8/LGB8)', '洗护BS-300/CM-50', 8000, '2025-11-08', '复购耗材'),
 ('FBA欧洲(LBA4)', '纸尿裤NB系列', 12000, '2025-11-08', '双11主推'),
 ('FBA欧洲(LBA4)', '婴儿车BB系列', 800, '2025-11-08', '高客单引流款'),
 ('FBA欧洲(LBA4)', '辅食机FM-02/水壶PT-03', 3000, '2025-11-08', '开学季前置'),
 ('FBA欧洲(LBA4)', '床品套件/睡袋SW-01', 4000, '2025-11-08', '换季备货'),
 ('墨西哥海外仓(MTY)', '纸尿裤NB+湿巾FW-80', 8000, '2025-11-08', 'Mercado Libre双11'),
 ('墨西哥海外仓(MTY)', '奶瓶BF/吸管杯SC-250', 6000, '2025-11-08', '复购耗材'),
 ('墨西哥海外仓(MTY)', '玩具TK-100', 3000, '2025-11-08', '西语市场礼赠'),
 ('保税仓(上海浦东)', '纸尿裤NB系列', 10000, '2025-11-15', '年货节预售期前到货'),
 ('保税仓(上海浦东)', '奶瓶BF/辅食机FM-02', 4000, '2025-11-15', '年货节预售期前到货'),
 ('保税仓(上海浦东)', '床品套件/洗护BS-300', 6000, '2025-11-15', '年货节预售期前到货'),
 ('保税仓(上海浦东)', '全品类年货节补货', 5000, '2025-11-15', '年货节预售期前到货'),
]
LANE_DEADLINE = {'FBA美西(ONT8/LGB8)': '2025-11-08', 'FBA欧洲(LBA4)': '2025-11-08',
                 '墨西哥海外仓(MTY)': '2025-11-08', '保税仓(上海浦东)': '2025-11-15'}
LANE_MAP = {'FBA美西(ONT8)': 'FBA美西(ONT8/LGB8)', 'FBA美西(LGB8)': 'FBA美西(ONT8/LGB8)'}
def norm_lane(lane): return LANE_MAP.get(lane, lane)

# ============ 规则参数（附件04/05 数据源） ============
INSPECT_SLA = 3            # CL-01 查验中正常时限(工作日)
DEMURRAGE_DAY = 150        # CL-05 滞港费 USD/天/票(40HQ柜)
STORAGE_DAY = 0.35         # CL-05 目的港仓储费 USD/件/天
FREE_DAYS = 5              # CL-05 免费用箱期(天)
# 扣留原因→处置时限(工作日)
REASON_SLA = {'归类质疑': 5, '单证不符': 2, '原产地证缺失': 3, '低报价格嫌疑': 10}

# ============ 判定计算 ============
def status_of(code):
    """返回 (状态类别, 等级, 判定说明)"""
    s = STATUS[code]; lane = norm_lane(SHIP[code][3])
    st = s[0]  # 已放行/查验中/扣留
    if st == '已放行':
        return '正常', '—', '已放行，按预计到港日正常履约'
    if st == '扣留':
        # P0=扣留且品类在双11到货缺口内(US/EU/MX线路); CN保税仓按年货节口径→P1
        return '异常', 'P0' if lane != '保税仓(上海浦东)' else 'P1', '扣留待处置'
    # 查验中: 计算申报日至基准日工作日
    decl = pd(s[2])
    wds = wd_between(decl, BASE_DATE) if decl <= BASE_DATE else 0
    if wds > INSPECT_SLA:
        return '异常', 'P1', f'查验中{wds}个工作日>时限{INSPECT_SLA}个工作日(超期)'
    return '关注', 'P2', f'查验中{wds}个工作日≤时限{INSPECT_SLA}个工作日(正常时限内)'

def coverage_of(code):
    """该票对双11/年货节到货需求的覆盖量(件): 已放行ETA≤需到货日 或 查验中正常时限内预计放行不超期"""
    s = STATUS[code]; ship = SHIP[code]
    lane, eta, qty = norm_lane(ship[3]), pd(ship[7]), ship[9]
    deadline = pd(LANE_DEADLINE[lane])
    st = s[0]
    if st == '已放行':
        return qty if eta <= deadline else 0
    if st == '查验中':
        # 预计放行日=ETA-清关缓冲2天+查验延误(超期票按超期天数顺延)
        decl = pd(s[2]); wds = wd_between(decl, BASE_DATE)
        delay = max(0, wds - INSPECT_SLA) * 2 + (INSPECT_SLA if wds <= INSPECT_SLA else 0)
        # 简化: 正常时限内查验预计ETA+2天; 超期票预计ETA+超期工作日×2天
        if wds <= INSPECT_SLA:
            exp_eta = eta.fromordinal(eta.toordinal() + 2)
        else:
            exp_eta = eta.fromordinal(eta.toordinal() + 2 + (wds - INSPECT_SLA) * 2)
        return qty if exp_eta <= deadline else 0
    return 0  # 扣留不覆盖

# 逐票判定
ROWS = []
for code, ship in SHIP.items():
    st = STATUS[code]
    cat, lvl, note = status_of(code)
    cov = coverage_of(code)
    # 滞期天数(自然日,仅扣留票)
    dem_days = None; dem_cost = 0.0
    if st[0] == '扣留':
        dem_days = (BASE_DATE - pd(st[4])).days
        port_fee = max(0, dem_days - FREE_DAYS) * DEMURRAGE_DAY
        dem_cost = port_fee + ship[9] * STORAGE_DAY * dem_days
    ROWS.append(dict(code=code, decl=ship[1], bl=ship[2], lane=ship[3], dlane=norm_lane(ship[3]), port=ship[4],
                     mode=ship[5], depart=ship[6], eta=ship[7], category=ship[8],
                     qty=ship[9], value=ship[10], doc=ship[11],
                     cstatus=st[0], inspect=st[1], decl_date=st[2], release=st[3],
                     detain_date=st[4], reason=st[5], docs=st[6], note=st[7],
                     cat_status=cat, level=lvl, det_note=note, coverage=cov,
                     dem_days=dem_days, dem_cost=dem_cost))

# 缺口测算: per lane×category 需求 − 覆盖
GAP = []
for lane, cat, need, ddl, memo in DEMAND:
    cov = sum(r['coverage'] for r in ROWS if r['dlane'] == lane and r['category'] == cat)
    # 覆盖也可能来自其他同品类票(本设计一一对应)
    gap = need - cov
    GAP.append(dict(lane=lane, category=cat, need=need, deadline=ddl, covered=cov, gap=max(gap, 0)))
# 若同品类多票,coverage_of按票算需去重——本数据每lane×category仅1票在途,安全
lane_gap = {}
for g in GAP:
    lane_gap[g['lane']] = lane_gap.get(g['lane'], 0) + g['gap']
total_gap_dual11 = sum(v for k, v in lane_gap.items() if '保税' not in k)
total_gap_all = sum(lane_gap.values())
dem_total = sum(r['dem_cost'] for r in ROWS)
released = sum(1 for r in ROWS if r['cstatus'] == '已放行')
insp = sum(1 for r in ROWS if r['cstatus'] == '查验中')
det = sum(1 for r in ROWS if r['cstatus'] == '扣留')
print(f'放行{released}/查验中{insp}/扣留{det} 共{len(ROWS)}票')
print('lane_gap:', lane_gap, '| 双11口径缺口:', total_gap_dual11, '| 含保税:', total_gap_all)
print('滞期成本合计 USD:', round(dem_total, 2))
for r in ROWS:
    if r['cat_status'] != '正常':
        print(r['code'], r['cat_status'], r['level'], r['det_note'], '| cov', r['coverage'], '| dem', r['dem_days'], r['dem_cost'])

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

# ---------- 附件01 在途货物清单 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '在途货物清单'
hdr = ['票号', '进口报关单号', '提单号', '渠道仓', '目的港', '运输方式', '离境日', '预计到港日',
       '品类', '件数', '申报货值(USD)', '单证状态']
data = [[s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7], s[8], s[9], s[10], s[11]] for s in SHIPMENTS]
style_sheet(ws, hdr, data, [10, 20, 16, 20, 14, 8, 11, 11, 22, 8, 14, 12],
 '棉朵BloomBaby · 海外运营中心 · 附件01 在途货物清单（基准日2025-11-01）',
 notes=['口径说明：①件数为物流件数（SKU件数合计，婴儿车按台折算为件）；②申报货值为报关单申报金额（USD口径，按离岸价FOB）；③单证状态="不符"的票见附件02台账扣留原因；④预计到港日为船公司/航司ETA，实际以目的港靠泊为准。'])
wb.save(os.path.join(ATT, '附件01_在途货物清单.xlsx'))

# ---------- 附件02 海关放行状态台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '放行状态台账'
hdr = ['票号', '清关状态', '查验类型', '申报日期', '放行日期', '扣留通知日期', '扣留原因',
       '补充资料状态', '海关/代理状态说明', '状态查询时间']
data = [[code, STATUS[code][0], STATUS[code][1], STATUS[code][2], STATUS[code][3] or '—',
         STATUS[code][4] or '—', STATUS[code][5] or '—', STATUS[code][6], STATUS[code][7], '2025-11-01']
        for code in [s[0] for s in SHIPMENTS]]
style_sheet(ws, hdr, data, [10, 10, 12, 11, 11, 12, 52, 10, 52, 12],
 '棉朵BloomBaby · 附件02 海关放行状态台账（清关代理每日回传，基准日2025-11-01）',
 notes=['口径说明：①清关状态三态：已放行/查验中/扣留；查验类型=机检(VACIS)/开箱(intensive)/文审(document review)；②查验中=海关已受理但未放行，含正常时限内与超期两种；③扣留=海关发出扣留/要求补料通知，须按扣留原因分类处置（附件04）；④补充资料状态：待提交/已提交/已补齐/不需要；⑤状态查询时间=清关代理最近一次系统查询时间。'])
wb.save(os.path.join(ATT, '附件02_海关放行状态台账.xlsx'))

# ---------- 附件03 大促到货排期与安全库存 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '到货排期'
hdr = ['线路/渠道仓', '品类', '需到货件数', '需到货日', '口径说明']
data = [[d[0], d[1], d[2], d[3], d[4]] for d in DEMAND]
style_sheet(ws, hdr, data, [24, 30, 12, 12, 30],
 '棉朵BloomBaby · 附件03 大促到货排期与安全库存要求（海外运营中心2025-10-30版）',
 notes=['口径说明：①需到货件数=双11/年货节安全库存口径下，该线路该品类须在需到货日前到仓的最低件数；②需到货日：US/EU/MX线路=2025-11-08（双11开售日），保税仓=2025-11-15（年货节预售期前）；③覆盖判定：货物须"已放行且ETA≤需到货日"或"查验中正常时限内预计放行不超期"方计入覆盖；扣留与超期查验票不覆盖（CL-04）。'])
ws2 = wb.create_sheet('线路汇总')
hdr2 = ['线路', '需到货日', '品类数', '需到货件数合计', '当前在途票数', '当前扣留票数']
data2 = []
for lane in ['FBA美西(ONT8/LGB8)', 'FBA欧洲(LBA4)', '墨西哥海外仓(MTY)', '保税仓(上海浦东)']:
    need = sum(d[2] for d in DEMAND if d[0] == lane)
    cats = sum(1 for d in DEMAND if d[0] == lane)
    inflight = sum(1 for r in ROWS if r['dlane'] == lane)
    det_n = sum(1 for r in ROWS if r['dlane'] == lane and r['cstatus'] == '扣留')
    data2.append([lane, LANE_DEADLINE[lane], cats, need, inflight, det_n])
style_sheet(ws2, hdr2, data2, [24, 12, 8, 16, 12, 12],
 '棉朵BloomBaby · 分线路到货需求汇总',
 notes=['口径说明：需到货件数为各品类合计；在途票数含已放行/查验中/扣留全部状态。'])
wb.save(os.path.join(ATT, '附件03_大促到货排期与安全库存要求.xlsx'))

# ---------- 附件04 关务异常处置SOP与判定规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '判定规则'
hdr = ['规则编号', '规则名称', '规则内容']
rules = [
 ['CL-01', '放行状态判定', '清关状态三态：已放行=正常；查验中=按申报日至基准日(2025-11-01)工作日数判定——≤3个工作日为「关注」(P2)，>3个工作日为「异常·超期」(P1)；扣留=「异常」(P0或P1按CL-02)。工作日=周一至周五。'],
 ['CL-02', '异常等级划分', 'P0=扣留且品类在双11/年货节到货缺口内（US/EU/MX线路按11-08口径，保税仓按11-15口径）；P1=扣留但品类不在缺口内、或查验中超期；P2=查验中正常时限内(关注)。'],
 ['CL-03', '处置时限', '按扣留原因分类：归类质疑→5个工作日内完成归类复核并答复海关；单证不符→2个工作日(48h)内补正单证；原产地证缺失→3个工作日内补办原产地证；低报价格嫌疑→10个工作日内提供成交价格证明。超时限未处置的升级至关务经理+报关行协调。'],
 ['CL-04', '到货缺口测算', '按附件03排期：覆盖量=该票"已放行且ETA≤需到货日"或"查验中正常时限内预计放行不超期"的件数；缺口=需到货件数−覆盖量（下限0）。扣留票与超期查验票不覆盖。'],
 ['CL-05', '滞期成本估算', '仅对扣留票估算：滞期天数=基准日−扣留通知日(自然日)；滞期成本=滞港费+仓储费。滞港费=滞期天数超过免费用箱期5天的部分×USD150/天（≤5天免费期内不计滞港费）；仓储费=件数×USD0.35/件/天×滞期天数（自扣留通知日起全程计）。'],
 ['CL-06', '汇总口径', '基准日2025-11-01；放行率=已放行票数/在途总票数；异常=扣留+超期查验；关注=正常时限内查验中；金额均为USD口径。'],
]
style_sheet(ws, hdr, rules, [10, 20, 100],
 '棉朵BloomBaby · 海外运营中心 · 附件04 关务异常处置SOP与判定规则（2025版，双11适用）',
 notes=['口径说明：①本SOP为公司级关务治理规则，跟踪结论须引用CL-01~06；②查验时限3个工作日为公司管控阈值（严于海关法定时限），超期即触发升级；③滞期成本为估算口径，实际以船公司/码头账单为准。'])
ws2 = wb.create_sheet('扣留原因分类与处置')
hdr2 = ['扣留原因', '典型情形', '处置动作', '时限', '责任方', '升级路径']
data2 = [
 ['归类质疑', '申报码与海关认定不符，要求说明归类理由', '启动归类复核（引品目注释/先例），准备材质/用途/检测报告，必要时申请预裁定', '5个工作日', '关务专员+报关行', '逾期→关务经理→法务部'],
 ['单证不符', '发票/舱单/装箱单金额或品名不一致', '核对单证差异，向海关提交更正发票/说明函', '2个工作日(48h)', '单证专员+报关行', '逾期→关务经理'],
 ['原产地证缺失', '未提供原产地证明，影响协定税率', '向贸促会/CCPIT补办原产地证，提交海关', '3个工作日', '关务专员+单证组', '逾期→关务经理→供应商协同'],
 ['低报价格嫌疑', '申报价格低于同类成交价，启动价格审核', '提供成交价格证明（合同/发票/付款记录）+市场调研报告，财务准备保证金', '10个工作日', '关务专员+财务', '逾期→法务部+财务总监'],
 ['其他(知识产权/禁限物)', '外观专利质疑/禁限物查获', '转法务部+质量部评估，必要时退运或整改', '按法务流程', '法务部', 'CEO知会'],
]
style_sheet(ws2, hdr2, data2, [16, 40, 52, 14, 20, 24],
 '棉朵BloomBaby · 扣留原因分类处置表（CL-03依据）',
 notes=['口径说明：处置时限自扣留通知日起算；本批次扣留原因均属前四类，无知识产权/禁限物情形。'])
wb.save(os.path.join(ATT, '附件04_关务异常处置SOP与判定规则.xlsx'))

# ---------- 附件05 运费与滞期成本参数 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '成本参数'
hdr = ['参数项', '数值', '单位', '口径说明']
data = [
 ['滞港费(DEMURRAGE)', '150', 'USD/天/票', '40HQ柜目的港滞期费率，按票计（每票对应一个柜/拼箱组）'],
 ['目的港仓储费', '0.35', 'USD/件/天', '洛杉矶/汉堡/曼萨尼约/上海保税区仓储费率，按件数×天数'],
 ['免费用箱期', '5', '天', '船公司免费用箱期，超期后计滞港费'],
 ['汇率(USD/CNY)', '7.10', '—', '2025-10均值，公司财务确认'],
 ['FBA入库截止', '双11前5天', '—', 'FBA仓需提前5天完成check-in，逾期顺延至下批入库'],
 ['查验费(开箱)', '300', 'USD/票', 'intensive exam查验费，由货主承担'],
 ['归类复核工时', '16', '小时/票', '关务专员归类复核+文书准备标准工时'],
]
style_sheet(ws, hdr, data, [20, 12, 14, 60],
 '棉朵BloomBaby · 附件05 运费与滞期成本参数（2025-10版）',
 notes=['口径说明：①滞期成本估算按CL-05公式执行；②查验费仅对开箱查验票计提；③FBA入库截止为软约束，逾期影响双11销售节奏但非硬性违约。'])
wb.save(os.path.join(ATT, '附件05_运费与滞期成本参数.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 放行状态汇总
ws = wb.active; ws.title = '放行状态汇总'
hdr = ['指标', '数值', '口径']
data = [
 ['在途总票数', len(ROWS), '附件01全部17票'],
 ['已放行', released, f'{released}/{len(ROWS)}={released/len(ROWS)*100:.1f}%，放行率'],
 ['查验中', insp, f'其中超期{sum(1 for r in ROWS if r["cat_status"]=="异常" and r["level"]=="P1" and "超期" in r["det_note"])}票、正常时限{sum(1 for r in ROWS if r["cat_status"]=="关注")}票'],
 ['扣留', det, f'{det}票全部进入异常处置流程'],
 ['异常合计', sum(1 for r in ROWS if r['cat_status']=='异常'), '扣留+超期查验（P0/P1）'],
 ['关注合计', sum(1 for r in ROWS if r['cat_status']=='关注'), '正常时限内查验（P2）'],
 ['P0级异常', sum(1 for r in ROWS if r['level']=='P0'), '扣留且品类在双11缺口内'],
 ['双11到货缺口(US/EU/MX)', total_gap_dual11, '需到货件数−覆盖量，三线路合计'],
 ['年货节到货缺口(保税仓)', lane_gap.get('保税仓(上海浦东)', 0), '保税仓按11-15口径'],
 ['滞期成本估算合计', round(dem_total, 2), 'USD，仅扣留票（CL-05）'],
]
style_sheet(ws, hdr, data, [30, 14, 70],
 '棉朵BloomBaby · 在途货物海关放行状态跟踪与异常处置建议表（基准日2025-11-01）',
 notes=['核查口径：CL-01~06（附件04）；放行率=已放行/在途总票数；缺口按附件03排期与CL-04覆盖规则测算；滞期成本按CL-05公式估算。'])
# Sheet2 逐票跟踪明细
ws2 = wb.create_sheet('逐票跟踪明细')
hdr2 = ['票号', '渠道仓', '品类', '件数', '清关状态', '查验类型', '申报日', '判定', '等级',
        '覆盖量(件)', '缺口影响', '处置时限', '处置建议']
SUG = {
 'BG-US-03': '归类质疑：48h内提交奶瓶材质/用途说明+GB4806检测报告，关务专员引3924.10先例复核，5个工作日内答复CBP',
 'BG-US-06': '单证不符：48h内核对商业发票/舱单/装箱单，向CBP提交更正发票（差异USD2,300）',
 'BG-EU-03': '归类质疑：5个工作日内提交辅食机技术参数+EN/CE检测报告，复核8509.40 vs 8516.79归类，必要时申请预裁定',
 'BG-MX-03': '原产地证缺失：3个工作日内向贸促会补办原产地证，提交SAT重新审核',
 'BG-CN-03': '低报价格嫌疑：10个工作日内提供成交价格证明+市场调研，财务准备补税保证金',
 'BG-US-02': '查验中超期：每日跟进CBP查验进度，48h内取得抽样结果，超7工作日升级报关行协调',
 'BG-EU-02': '查验中超期：每日跟进Zoll整车抽检进度，准备技术文档配合',
 'BG-MX-02': '查验中超期：每日跟进SAT机检+抽样进度，清关代理每日回传',
 'BG-US-05': '关注：正常时限内文审，预计11-06前放行，跟进确认',
 'BG-CN-02': '关注：正常时限内文审，预计11-05前放行，跟进确认',
}
data2 = []
for r in ROWS:
    sla = REASON_SLA.get(r['reason'], 3) if r['cstatus'] == '扣留' else ('—' if r['cstatus']=='已放行' else '持续跟进')
    data2.append([r['code'], r['lane'], r['category'], r['qty'], r['cstatus'], r['inspect'],
                  r['decl_date'], r['det_note'], r['level'], r['coverage'],
                  '影响双11到货' if r['coverage'] < r['qty'] and r['cstatus'] != '已放行' else '—',
                  sla, SUG.get(r['code'], '正常跟进')])
style_sheet(ws2, hdr2, data2, [10, 20, 22, 8, 9, 10, 11, 34, 7, 11, 14, 12, 60],
 '棉朵BloomBaby · 逐票跟踪明细与处置建议',
 notes=['口径说明：①判定=CL-01状态判定结果（正常/关注/异常）；②等级=P0/P1/P2按CL-02；③覆盖量=该票对排期需求的覆盖件数（CL-04）；④处置时限=扣留原因对应CL-03时限（工作日），关注票为持续跟进；⑤已放行票处置建议=正常履约。'])
# Sheet3 到货缺口测算
ws3 = wb.create_sheet('到货缺口测算')
hdr3 = ['线路', '品类', '需到货件数', '需到货日', '覆盖量(件)', '缺口(件)', '缺口成因']
data3 = []
for g in GAP:
    # 找出该lane×category的在途票及其状态
    rel = [r for r in ROWS if r['dlane'] == g['lane'] and r['category'] == g['category']]
    cause = '；'.join(f"{r['code']}({r['cstatus']}{r['level'] if r['level']!='—' else ''})" for r in rel)
    data3.append([g['lane'], g['category'], g['need'], g['deadline'], g['covered'], g['gap'], cause or '无在途票'])
data3.append(['合计', '—', sum(g['need'] for g in GAP), '—', sum(g['covered'] for g in GAP), sum(g['gap'] for g in GAP), '—'])
style_sheet(ws3, hdr3, data3, [24, 28, 12, 12, 12, 10, 50],
 '棉朵BloomBaby · 到货缺口测算（CL-04覆盖规则）',
 notes=['口径说明：①覆盖量=已放行且ETA≤需到货日，或查验中正常时限内预计放行不超期的件数；②扣留票与超期查验票不覆盖；③缺口=需到货件数−覆盖量（下限0）；④US/EU/MX按11-08口径（双11），保税仓按11-15口径（年货节）。'])
# Sheet4 滞期成本估算
ws4 = wb.create_sheet('滞期成本估算')
hdr4 = ['票号', '品类', '件数', '扣留通知日', '滞期天数', '滞港费(USD)', '仓储费(USD)', '合计(USD)', '说明']
data4 = []
for r in ROWS:
    if r['cstatus'] == '扣留':
        port_fee = max(0, r['dem_days'] - FREE_DAYS) * DEMURRAGE_DAY
        stor_fee = r['qty'] * STORAGE_DAY * r['dem_days']
        data4.append([r['code'], r['category'], r['qty'], r['detain_date'], r['dem_days'],
                      port_fee, round(stor_fee, 2), round(r['dem_cost'], 2),
                      r['reason'] + ('（免费期内不计滞港费）' if r['dem_days'] <= FREE_DAYS else '')])
data4.append(['合计', '—', '—', '—', '—', '—', '—', round(dem_total, 2), '仅扣留票5票'])
style_sheet(ws4, hdr4, data4, [10, 22, 8, 12, 10, 12, 12, 12, 40],
 '棉朵BloomBaby · 滞期成本估算（CL-05，仅扣留票）',
 notes=['口径说明：①滞期天数=基准日2025-11-01−扣留通知日(自然日)；②滞港费=滞期天数超过免费用箱期5天的部分×USD150/天（≤5天免费期内为0）；③仓储费=件数×USD0.35/件/天×滞期天数（全程计）；④估算口径，实际以船公司/码头账单为准。'])
# Sheet5 行动计划与口径说明
ws5 = wb.create_sheet('行动计划与口径')
hdr5 = ['类别', '内容']
data5 = [
 ['P0优先处置', 'BG-US-03(奶瓶归类)、BG-US-06(单证不符)、BG-EU-03(辅食机归类)、BG-MX-03(原产地证)——4票扣留均致双11品类缺口，须在CL-03时限内完成处置'],
 ['P1跟进', 'BG-CN-03(低报价格,保税仓年货节口径)、BG-US-02/BG-EU-02/BG-MX-02(查验超期)——按SOP升级路径每日跟进'],
 ['P2关注', 'BG-US-05、BG-CN-02正常时限内查验，预计近日放行，持续跟进确认'],
 ['缺口应对', '双11口径缺口41,800件：建议①加急处置4票P0扣留；②评估空运/快船补货方案覆盖奶瓶/洗护/辅食机缺口；③婴儿车缺口小可调配现有库存'],
 ['滞期成本', '扣留票滞期成本合计USD 53,700（含免费用箱期5天规则），随处置进度每日更新；US-03单票31,650为最大项'],
 ['口径声明', '基准日2025-11-01；放行率=已放行/17票；缺口按CL-04；滞期按CL-05；金额USD口径'],
]
style_sheet(ws5, hdr5, data5, [16, 110],
 '棉朵BloomBaby · 行动计划与口径说明',
 notes=['本页为管理建议与口径声明，供关务经理与运营中心决策参考。'])
wb.save(os.path.join(DEL, '在途货物海关放行状态跟踪与异常处置建议表.xlsx'))

# ---------- derived.json ----------
derived = dict(
    shipments=[dict(code=s[0], decl=s[1], bl=s[2], lane=s[3], port=s[4], mode=s[5],
                    depart=s[6], eta=s[7], category=s[8], qty=s[9], value=s[10], doc=s[11])
               for s in SHIPMENTS],
    status={k: dict(cstatus=v[0], inspect=v[1], decl_date=v[2], release=v[3],
                   detain_date=v[4], reason=v[5], docs=v[6], note=v[7])
            for k, v in STATUS.items()},
    demand=[dict(lane=d[0], category=d[1], need=d[2], deadline=d[3], memo=d[4]) for d in DEMAND],
    results=[{k: (round(v, 2) if isinstance(v, float) else v) for k, v in r.items()}
             for r in ROWS],
    gaps=[{k: (round(v, 2) if isinstance(v, float) else v) for k, v in g.items()} for g in GAP],
    lane_gap=lane_gap,
    stats=dict(total=len(ROWS), released=released, inspecting=insp, detained=det,
               abnormal=sum(1 for r in ROWS if r['cat_status']=='异常'),
               watch=sum(1 for r in ROWS if r['cat_status']=='关注'),
               p0=sum(1 for r in ROWS if r['level']=='P0'),
               gap_dual11=total_gap_dual11, gap_all=total_gap_all,
               demurrage_total=round(dem_total, 2)),
    params=dict(inspect_sla=INSPECT_SLA, demurrage_day=DEMURRAGE_DAY,
                storage_day=STORAGE_DAY, free_days=FREE_DAYS,
                reason_sla=REASON_SLA, base_date=str(BASE_DATE)),
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
