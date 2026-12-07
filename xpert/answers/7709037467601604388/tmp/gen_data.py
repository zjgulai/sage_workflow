#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467601604388 配置会员权益规则（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby 2026年度会员权益清单配置（国内渠道口径）——权益×等级矩阵
# （券面额/折扣率/积分倍率/免邮门槛/生日礼/专属客服 6类×4级）+ 单调递增约束校验
# + 发放规则（触发时点/有效期/叠加互斥）+ 预算约束（人群×人均成本→分级预算+预警线）。
# 全部关键数字由本脚本重算并断言：人均权益成本/级预算/升级券池/总预算/预警线/压力情景。
# 自包含：档位库/成本参数/治理规则全部内联；样式助手复用 tmp/package_template/xlsx_common.py

import json
import os
import sys
from collections import OrderedDict

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037467601604388'
CONFIG_VERSION = '2026-V1.0'
EFFECTIVE_DATE = '2026-01-01'
SNAPSHOT_DATE = '2025-12-31'
BUDGET_CAP = 390_000_000          # 年度权益预算上限（元）

# ============ 等级与人群（附件01） ============
# (编码, 名称, 会员数, 人均年消费额ARPU, 人均年订单数, 免邮订单占比, 折扣享受订单占比, 年度升级进入人次)
LEVELS = [
    ('L1', '普通会员', 1_360_000, 800.0, 4, 0.25, 0.10, 0),
    ('L2', '银卡会员',   420_000, 2_000.0, 8, 0.50, 0.20, 50_000),
    ('L3', '金卡会员',   180_000, 4_800.0, 16, 0.75, 0.30, 15_000),
    ('L4', '钻石会员',    40_000, 12_000.0, 30, 1.00, 0.50, 3_000),
]
TOTAL_MEMBERS = sum(x[2] for x in LEVELS)                  # 2,000,000
AOV = {x[0]: x[3] / x[4] for x in LEVELS}                  # 200/250/300/400

# ============ 权益档位库（附件02）：6类权益×4档，等级Li对应档位i（EM-02档位对齐） ============
# E1 月度券（每月1日发1张）：(档位, 券面额, 满减门槛)
E1_TIERS = [(1, 10, 99), (2, 20, 199), (3, 40, 399), (4, 80, 699)]
# E2 会员专属折扣率（大促/会员日）：(档位, 折扣率, 折扣让利率=1-折扣率)
E2_TIERS = [(1, 0.98, 0.02), (2, 0.95, 0.05), (3, 0.90, 0.10), (4, 0.85, 0.15)]
# E3 积分倍率：(档位, 倍率)
E3_TIERS = [(1, 1.0), (2, 1.5), (3, 2.0), (4, 3.0)]
# E4 免邮门槛（单笔券后商品实付，不含运费）：(档位, 门槛元) 0=全免邮
E4_TIERS = [(1, 99), (2, 79), (3, 59), (4, 0)]
# E5 生日礼（每年1次）：(档位, 生日券面额, 生日积分)
E5_TIERS = [(1, 20, 200), (2, 30, 500), (3, 50, 1000), (4, 100, 2000)]
# E6 专属客服：(档位, 层级名称, 人均年度服务成本池分摊口径)
E6_TIERS = [
    (1, '普通在线客服', '通用客服成本，不计入会员权益预算'),
    (2, '优先在线客服（工单插队）', '专属服务成本池分摊'),
    (3, '专属客服群+工单优先处理', '专属服务成本池分摊'),
    (4, '1v1客户经理+专属热线', '专属服务成本池分摊'),
]

# ============ 成本参数（附件02） ============
COUPON_REDEEM = 0.40          # 优惠券核销率（月券/升级券/生日券统一口径）
UPGRADE_MULT = 3               # 升级券面额 = 当级月券面额 × 3
POINTS_BASE_RATE = 1.0         # 基础积分获取率：1元实付=1积分
POINT_COST = 0.01              # 积分成本率：100积分=¥1.00（即1积分=¥0.01）
SHIPPING_SUBSIDY = 8.00        # 单均运费补贴（元/单）
BIRTHDAY_COVER = 0.90          # 生日礼发放覆盖率（无有效生日资料不发放）
SERVICE_POOL = {'L2': 5_040_000, 'L3': 8_100_000, 'L4': 7_200_000}  # 各级专属客服年度成本池（元）

# ============ 预算约束（附件05） ============
ALERT_YELLOW = 0.85            # 累计执行≥预算×85% 黄色预警
ALERT_ORANGE = 0.95            # ≥95% 橙色预警
ALERT_RED = 1.00               # =100% 红色冻结
STRESS_L4_POP = 50_000         # 压力情景：钻石会员扩容至50,000人


def coupon_cost(face, times=12):
    """券类人均年成本 = 面额 × 核销率 × 年发放次数"""
    return face * COUPON_REDEEM * times


def level_cost(idx):
    """返回 (人均权益成本, 分项dict)；idx=0..3 对应 L1..L4 档位i"""
    code, name, pop, arpu, orders, free_ship_ratio, disc_ratio, _up = LEVELS[idx]
    tier = idx + 1
    e1_face, e1_min = E1_TIERS[idx][1], E1_TIERS[idx][2]
    e2_disc, e2_loss = E2_TIERS[idx][1], E2_TIERS[idx][2]
    e3_mult = E3_TIERS[idx][1]
    e4_min = E4_TIERS[idx][1]
    e5_face, e5_pts = E5_TIERS[idx][1], E5_TIERS[idx][2]

    c_monthly = coupon_cost(e1_face, 12)                       # 月券：12次/年
    c_discount = arpu * disc_ratio * e2_loss                   # 折扣让利
    c_points = arpu * POINTS_BASE_RATE * e3_mult * POINT_COST  # 积分成本
    c_ship = orders * free_ship_ratio * SHIPPING_SUBSIDY       # 免邮补贴
    c_birthday = BIRTHDAY_COVER * (coupon_cost(e5_face, 1) + e5_pts * POINT_COST)
    c_service = SERVICE_POOL.get(code, 0) / pop                # 客服分摊（L1=0）
    parts = OrderedDict([
        ('月度券', c_monthly), ('会员折扣', c_discount), ('积分', c_points),
        ('免邮补贴', c_ship), ('生日礼', c_birthday), ('专属客服', c_service),
    ])
    return sum(parts.values()), parts


def upgrade_pool(idx):
    """升级券成本池 = 升级进入人次 × (月券面额×3) × 核销率"""
    _, _, _, _, _, _, _, up_people = LEVELS[idx]
    e1_face = E1_TIERS[idx][1]
    return up_people * (e1_face * UPGRADE_MULT) * COUPON_REDEEM


def r1(x):
    return round(x, 1)


def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


def build_attachment1():
    wb, ws = new_book()
    ws.title = '等级与人群'
    rows = [(c, n, f'{p:,}', f'{p/TOTAL_MEMBERS:.1%}', f'{aov:,.0f}', f'{o}',
             f'{fs:.0%}', f'{dr:.0%}', f'{up:,}' if up else '—（注册非升级）')
            for (c, n, p, a, o, fs, dr, up), aov in zip(LEVELS, AOV.values())]
    rows.append(('合计', '', f'{TOTAL_MEMBERS:,}', '100.0%', '—', '—', '—', '—', f'{sum(x[7] for x in LEVELS):,}'))
    write_table(ws, f'棉朵BloomBaby · {CONFIG_VERSION} · 附件01 会员等级体系与人群规模（快照日{SNAPSHOT_DATE}，国内渠道口径）',
                ['等级编码', '等级名称', '会员数(人)', '占比', '人均年消费额ARPU(元)', '人均年订单数(单)',
                 '免邮订单占比', '专属折扣享受订单占比', '年度升级进入人次(人)'],
                rows, [10, 12, 14, 8, 18, 12, 14, 18, 20])
    ws = wb.create_sheet('等级规则摘要')
    rows = [
        ('等级门槛', 'L1注册即享/L2银卡/L3金卡/L4钻石', '升级条件（成长值/消费门槛）与生效时点以《2026会员等级体系V2.0》为准，本配置不重复定义'),
        ('保级规则', '年度评估，未达保级条件降一级（至多降至L1）', 'EM-07；双11/年货节大促冻结期2025-11-08~12-02不执行降级判定'),
        ('降级规则', '降级自次月1日生效', 'EM-06；当月已发权益不追回、已用券有效期不变，降级当月起按新等级配置发放'),
        ('权益映射', '权益随等级编码自动映射配置表', 'EM-08；配置版本化管理，本版为2026-V1.0'),
        ('渠道口径', '国内渠道统一适用', 'EM-09；天猫国际/京东国际/独立站（人民币结算）/线下体验店；跨境渠道权益本地化另案配置'),
        ('数据口径', '人群=2025-12-31会员快照；成本=2026预算测算口径', 'EM-10；单位均为人民币元'),
    ]
    write_table(ws, '等级规则摘要（详见附件03治理规则EM-06~10）', ['规则项', '口径', '说明'], rows, [12, 44, 80])
    save_wb(wb, os.path.join(ATT, '附件01_会员等级体系与人群规模表.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '权益档位库'
    rows = []
    for i in range(4):
        f1, m1 = E1_TIERS[i][1], E1_TIERS[i][2]
        rows.append(('E1 月度券', f'档{i+1}', f'满{m1}减{f1}元', '每月1日发1张', f'面额{f1}元/门槛{m1}元'))
    for i in range(4):
        d, loss = E2_TIERS[i][1], E2_TIERS[i][2]
        rows.append(('E2 会员专属折扣率', f'档{i+1}', f'{d*10:.1f}折', '大促/会员日场景', f'让利率{loss:.0%}'))
    for i in range(4):
        rows.append(('E3 积分倍率', f'档{i+1}', f'{E3_TIERS[i][1]:.1f}x', '消费确认收货T+1入账', '基础1元=1分×倍率'))
    for i in range(4):
        rows.append(('E4 免邮门槛', f'档{i+1}', f'{"全免邮" if E4_TIERS[i][1]==0 else f"≥{E4_TIERS[i][1]}元"}', '下单实时判定', '按券后商品实付（不含运费）'))
    for i in range(4):
        f5, p5 = E5_TIERS[i][1], E5_TIERS[i][2]
        rows.append(('E5 生日礼', f'档{i+1}', f'{f5}元券+{p5}积分', '生日当月发放，每年1次', f'券面额{f5}元/积分{p5}分'))
    for i in range(4):
        rows.append(('E6 专属客服', f'档{i+1}', E6_TIERS[i][1], '服务层级', E6_TIERS[i][2]))
    write_table(ws, f'棉朵BloomBaby · {CONFIG_VERSION} · 附件02 权益档位库（6类权益×4档；等级Li对应档位i，EM-02档位对齐）',
                ['权益类别', '档位', '档位取值', '发放/生效场景', '参数说明'], rows, [14, 8, 22, 26, 40])
    ws = wb.create_sheet('成本参数')
    rows = [
        ('优惠券核销率', '40%', '月券/升级券/生日券统一口径；核销=达到满减门槛且完成支付'),
        ('升级券面额', '当级月券面额×3', '升级礼包券；每人每级终身限1次，降级再升级不重复发放'),
        ('积分基础获取率', '1元实付=1积分', '全部实付消费额参与；不含运费/支付手续费'),
        ('积分成本率', '100积分=¥1.00', '即1积分=¥0.01；积分有效期12个月先到期先扣'),
        ('运费补贴', '¥8.00/单', '单均实际运费成本口径；免邮订单按人均年订单数×免邮占比计'),
        ('生日礼覆盖率', '90%', '无有效生日注册资料会员不发放；覆盖率来源=2025会员资料完整度实测'),
        ('专属客服成本池', 'L2 ¥5,040,000/L3 ¥8,100,000/L4 ¥7,200,000', '各级年度专属服务成本池（人力+系统分摊）；L1普通在线客服为通用成本不计入权益预算'),
    ]
    write_table(ws, '权益成本参数（预算测算统一口径）', ['参数项', '取值', '口径说明'], rows, [16, 44, 80])
    ws = wb.create_sheet('单调方向')
    rows = [
        ('E1 月度券面额', '单调递增', '高等级券面额≥低等级（10→20→40→80元）'),
        ('E2 会员折扣率', '单调递增（反向数值）', '折扣率数值递减=折扣加深=权益提升（9.8→9.5→9.0→8.5折），校验按让利率2%→15%递增'),
        ('E3 积分倍率', '单调递增', '1.0x→1.5x→2.0x→3.0x'),
        ('E4 免邮门槛', '单调递增（反向数值）', '门槛越低权益越好，校验按门槛99→79→59→0元递减'),
        ('E5 生日礼面额', '单调递增', '券面额20→30→50→100元、积分200→500→1,000→2,000同步递增'),
        ('E6 专属客服', '单调递增', '普通在线→优先插队→专属群→1v1客户经理，服务等级递增'),
    ]
    write_table(ws, '单调性校验方向声明（EM-01：高等级权益不得劣于低等级，方向按本表判定）',
                ['权益类别', '单调方向', '校验口径'], rows, [16, 26, 76])
    save_wb(wb, os.path.join(ATT, '附件02_权益档位库与成本参数.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '治理规则'
    rows = [
        ('EM-01', '权益单调性', '同一权益高等级取值不得劣于低等级；方向按附件02单调方向表判定（折扣率/免邮门槛为反向数值校验）', '矩阵逐项校验通过才可生效'),
        ('EM-02', '档位对齐', '等级Li对应权益档位i（L1→档1…L4→档4），不得跨档、不得重复、不得缺档', '矩阵对角线配置'),
        ('EM-03', '预算约束', f'年度权益预算=Σ级(会员数×人均权益成本)+Σ级升级券成本池 ≤ {BUDGET_CAP:,}元；执行预警三级见附件05', '预算测算表'),
        ('EM-04', '发放规则', '各权益触发时点/有效期/叠加互斥按附件04 R-01~R-07执行', '发放规则表'),
        ('EM-05', '叠加互斥', '同单优惠券限1张取面额最大；积分抵现≤订单实付30%；免邮按券后商品实付判定', '结算顺序表'),
        ('EM-06', '降级规则', '等级降级自次月1日生效；当月已发权益不追回、已用券有效期不变；降级当月起按新等级配置发放', '等级变动单'),
        ('EM-07', '保级规则', '会员等级年度评估；未达保级条件降一级（至多降至L1）；双11/年货节大促冻结期2025-11-08~12-02不执行降级判定', '年度评估批次'),
        ('EM-08', '权益映射', '权益随等级编码自动映射配置表；配置变更须版本化，本版为2026-V1.0', '配置版本表'),
        ('EM-09', '渠道口径', '本配置适用国内渠道（天猫国际/京东国际/独立站人民币结算/线下体验店）；跨境渠道权益本地化另案配置，不在本预算', '渠道清单'),
        ('EM-10', '数据口径', '人群规模=2025-12-31会员快照；成本=2026预算测算口径；单位均为人民币元', '口径说明'),
    ]
    write_table(ws, f'棉朵BloomBaby · {CONFIG_VERSION} · 附件03 权益治理规则EM-01~10',
                ['规则编号', '规则名称', '判定口径', '输出/联动'], rows, [10, 14, 96, 22])
    save_wb(wb, os.path.join(ATT, '附件03_权益治理规则EM-01-10.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '发放规则'
    rows = [
        ('R-01', '月度券', '每月1日00:00发放当月券；有效期=发放日起30个自然日（跨月有效）；每人每月限领1张；上月未用完不结转不累计', '券账户'),
        ('R-02', '升级券', '等级晋升判定生效后实时发放升级礼包券（面额=当级月券面额×3）；每人每级终身限1次，降级再升级不重复发放；有效期30天；与月券同单互斥取面额最大', '券账户'),
        ('R-03', '生日礼', '会员生日当月1日发放；有效期=发放日起60天；以注册资料生日为准，年内资料变更不重复发放；无有效生日资料不发放（对应90%覆盖率）', '券账户+积分账户'),
        ('R-04', '积分', '确认收货后T+1入账；1元实付=1积分×等级倍率；有效期12个月先到期先扣；积分可抵现单笔≤订单实付30%或兑换商品；积分不可转让不可提现', '积分账户'),
        ('R-05', '免邮', '下单时实时判定；门槛按「券后商品实付（不含运费）」判定；分仓订单以实际发货仓库存为准；组合装按单件计', '结算引擎'),
        ('R-06', '专属折扣', '大促/会员日场景生效；折扣率按等级档位（9.8/9.5/9.0/8.5折）；与券/积分/免邮可叠加', '价格引擎'),
        ('R-07', '叠加互斥与结算顺序', '商品原价→会员折扣→优惠券（同单限1张，多张取面额最大，生日券/月券/升级券同属优惠券类别）→积分抵现（≤30%）→运费免邮判定（按券后商品实付）', '结算引擎'),
    ]
    write_table(ws, f'棉朵BloomBaby · {CONFIG_VERSION} · 附件04 发放规则与叠加互斥（R-01~R-07）',
                ['规则编号', '权益/规则', '口径', '系统落点'], rows, [10, 14, 100, 14])
    ws = wb.create_sheet('边界判例')
    rows = [
        ('月券跨月', '2月1日发放的月券有效期至3月2日（30天），跨月仍可用，不因月份切换失效'),
        ('券后免邮', '免邮按券后商品实付判定：L3门槛59元，券后实付58.9元则不免邮——用券可能使订单跌破门槛'),
        ('降级当月', '会员降级自次月1日生效：降级当月已按原等级发放的券/积分不追回，当月消费仍按原等级倍率入账'),
        ('生日资料', '年内补填生日资料不补发当年生日礼；生日当月注册会员不补发当年礼（发放以当月1日快照为准）'),
        ('升级再降级', '升级券每人每级终身限1次：L2→L3→降回L2→再升L3不重复发放L3升级券'),
        ('券类别互斥', '同单限用1张优惠券取面额最大：升级券(240)与月券(80)同单仅升级券生效，生日券与月券同单取大'),
        ('积分上限', '积分抵现单笔≤订单实付30%：订单500元最多抵150元，超出部分不可用'),
        ('渠道边界', '本配置仅国内渠道（天猫国际/京东国际/独立站/线下门店）；跨境渠道会员权益本地化另案配置（币种/税费口径不同）'),
    ]
    write_table(ws, '发放规则边界判例（复算与客服口径争议处理基准）', ['判例项', '口径声明'], rows, [14, 110])
    save_wb(wb, os.path.join(ATT, '附件04_发放规则与叠加互斥.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '预算约束'
    rows = [
        ('年度权益预算上限', f'{BUDGET_CAP:,}元', '2026年度国内渠道会员权益总成本上限（EM-03）'),
        ('预算基数', '国内渠道会员权益成本', '天猫国际/京东国际/独立站（人民币结算）/线下体验店；不含跨境渠道本地化权益与线下门店活动成本'),
        ('分摊规则', '级预算=会员数×人均权益成本+升级券成本池', '升级券成本池归升级接收级（L2/L3/L4）；L1无升级券'),
        ('人均成本口径', '6项权益分项加总', '月券+会员折扣+积分+免邮+生日礼+专属客服（客服=L1为0，L2~L4=成本池÷会员数）'),
        ('压力情景参数', f'钻石会员扩容至{STRESS_L4_POP:,}人', '其余参数不变，用于预算敏感性测算'),
    ]
    write_table(ws, f'棉朵BloomBaby · {CONFIG_VERSION} · 附件05 预算约束与预警线',
                ['约束项', '取值/规则', '说明'], rows, [18, 40, 80])
    ws = wb.create_sheet('预警线')
    rows = [
        ('黄色预警', f'累计执行≥预算×{ALERT_YELLOW:.0%}（{BUDGET_CAP*ALERT_YELLOW:,.0f}元）', '暂停非必要补发与营销性加赠，周报升级至会员运营总监'),
        ('橙色预警', f'累计执行≥预算×{ALERT_ORANGE:.0%}（{BUDGET_CAP*ALERT_ORANGE:,.0f}元）', '冻结升级券与生日礼外新发放，启动成本复盘'),
        ('红色冻结', f'累计执行≥预算×{ALERT_RED:.0%}（{BUDGET_CAP:,.0f}元）', '全量冻结新增权益发放，直至年度重检或追加预算审批'),
    ]
    write_table(ws, '超支预警线三级（按累计执行金额判定，月度核对）', ['预警级别', '触发阈值', '处置动作'], rows, [12, 44, 76])
    ws = wb.create_sheet('预算基数说明')
    rows = [
        ('纳入口径', '国内渠道全部注册会员（2,000,000人）权益成本', '含券/折扣/积分/免邮/生日礼/专属客服六项'),
        ('不含口径', '跨境渠道会员权益（Amazon/TikTok/Mercado Libre）', '币种/税费/本地合规差异化，另案配置'),
        ('不含口径', '线下门店活动成本与会员日场地/物料', '属营销费用非权益成本'),
        ('测算基准', '人群=2025-12-31快照；行为参数=2025年度实测；成本参数=附件02', '全部可由附件01/02复算'),
    ]
    write_table(ws, '预算基数与口径边界', ['口径项', '说明'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件05_预算约束与预警线.xlsx'))


def build_deliverable():
    R = compute_all()
    grand_regular = R['grand_regular']
    up_total = R['upgrade_pool_total']
    total_budget = R['total_budget']
    wb, ws = new_book()
    ws.title = '总览'
    rows = [
        ('配置方案编号', f'BB-VIP-AC-{CONFIG_VERSION}'),
        ('配置名称', '2026年度会员权益清单与发放规则配置方案'),
        ('适用范围', '棉朵BloomBaby国内渠道（天猫国际/京东国际/独立站/线下体验店）全体会员'),
        ('会员基数', f'{TOTAL_MEMBERS:,}人（L1 136万/L2 42万/L3 18万/L4 4万，2025-12-31快照）'),
        ('生效日期', EFFECTIVE_DATE),
        ('权益类别', '6类：月度券/会员折扣/积分倍率/免邮门槛/生日礼/专属客服；等级L1~L4对应档位1~4（EM-02）'),
        ('年度预算', f'测算总成本{total_budget:,.0f}元 ≤ 上限{BUDGET_CAP:,}元；执行率{total_budget/BUDGET_CAP:.2%}，余量{BUDGET_CAP-total_budget:,.0f}元'),
        ('预警线', f'黄色≥{BUDGET_CAP*ALERT_YELLOW:,.0f}元/橙色≥{BUDGET_CAP*ALERT_ORANGE:,.0f}元/红色={BUDGET_CAP:,}元'),
    ]
    write_table(ws, f'棉朵BloomBaby · 《2026年度会员权益规则配置方案》Sheet1 项目概况',
                ['字段', '内容'], rows, [16, 110])

    ws = wb.create_sheet('权益等级矩阵')
    rows = []
    for i, (code, name, *_rest) in enumerate(LEVELS):
        f1, m1 = E1_TIERS[i][1], E1_TIERS[i][2]
        d, loss = E2_TIERS[i][1], E2_TIERS[i][2]
        m3 = E3_TIERS[i][1]
        e4 = E4_TIERS[i][1]
        f5, p5 = E5_TIERS[i][1], E5_TIERS[i][2]
        svc = E6_TIERS[i][1]
        rows.append((f'{code} {name}', f'档{i+1}', f'满{m1}减{f1}元', f'{d*10:.1f}折（让利{loss:.0%}）',
                     f'{m3:.1f}x', '全免邮' if e4 == 0 else f'≥{e4}元',
                     f'{f5}元券+{p5}积分', svc))
    write_table(ws, 'Sheet2 权益×等级矩阵（6类权益×4级；档位对齐EM-02；单调校验见Sheet3）',
                ['等级', '档位', '月度券', '会员折扣', '积分倍率', '免邮门槛', '生日礼', '专属客服'],
                rows, [14, 8, 14, 18, 10, 12, 16, 30])

    ws = wb.create_sheet('单调性校验')
    rows = [
        ('E1 月度券面额', '10→20→40→80元', '递增', '通过'),
        ('E2 会员折扣让利率', '2%→5%→10%→15%', '递增（折扣率9.8→8.5折反向）', '通过'),
        ('E3 积分倍率', '1.0x→1.5x→2.0x→3.0x', '递增', '通过'),
        ('E4 免邮门槛', '99→79→59→0元', '递减（门槛越低权益越好，反向校验）', '通过'),
        ('E5 生日礼', '券20→30→50→100元+积分200→500→1,000→2,000', '递增', '通过'),
        ('E6 专属客服', '普通→优先插队→专属群→1v1客户经理', '递增', '通过'),
    ]
    rows.append(('合计', '6类权益×4级全部满足EM-01单调约束', '—', '通过'))
    write_table(ws, 'Sheet3 单调递增约束校验（EM-01；方向按附件02单调方向表）',
                ['权益类别', '各级取值序列', '单调方向', '校验结果'], rows, [16, 44, 30, 10])

    ws = wb.create_sheet('成本测算')
    pc_rows = []
    for i, lv in enumerate(LEVELS):
        code = lv[0]
        pc, parts = level_cost(i)
        pc_rows.append((f'{code} {lv[1]}', f'{pc:,.1f}', f'{parts["月度券"]:,.1f}', f'{parts["会员折扣"]:,.1f}',
                        f'{parts["积分"]:,.1f}', f'{parts["免邮补贴"]:,.1f}', f'{parts["生日礼"]:,.1f}',
                        f'{parts["专属客服"]:,.1f}'))
    write_table(ws, 'Sheet4a 人均年度权益成本（元/人/年；6项分项加总）',
                ['等级', '人均成本合计', '月度券', '会员折扣', '积分', '免邮补贴', '生日礼', '专属客服'],
                pc_rows, [14, 14, 12, 12, 10, 12, 10, 12])
    lv_rows = []
    grand_regular = 0
    for i, lv in enumerate(LEVELS):
        code, name, pop = lv[0], lv[1], lv[2]
        pc, _parts = level_cost(i)
        regular = pop * pc
        up = upgrade_pool(i)
        total = regular + up
        grand_regular += regular
        lv_rows.append((f'{code} {name}', f'{pop:,}', f'{pc:,.1f}', f'{regular:,.0f}',
                        f'{up:,.0f}' if up else '—', f'{total:,.0f}'))
    lv_rows.append(('常规权益成本合计', f'{TOTAL_MEMBERS:,}', '—', f'{grand_regular:,.0f}', '—', '—'))
    up_total = sum(upgrade_pool(i) for i in range(4))
    lv_rows.append(('升级券成本池合计', '—', '—', '—', f'{up_total:,.0f}', f'{up_total:,.0f}'))
    lv_rows.append(('年度权益预算合计', f'{TOTAL_MEMBERS:,}', '—', f'{grand_regular:,.0f}', f'{up_total:,.0f}', f'{total_budget:,.0f}'))
    write_table(ws, 'Sheet4b 分级预算测算（级预算=会员数×人均成本+升级券成本池）',
                ['等级', '会员数(人)', '人均成本(元/年)', '常规权益成本(元)', '升级券成本池(元)', '级预算合计(元)'],
                lv_rows, [18, 14, 14, 18, 18, 18])
    ws = wb.create_sheet('预算预警')
    rows = [
        ('预算上限', f'{BUDGET_CAP:,}元', 'EM-03年度权益预算约束'),
        ('测算总成本', f'{total_budget:,.0f}元', f'=常规{grand_regular:,.0f}+升级券池{up_total:,.0f}'),
        ('预算余量', f'{BUDGET_CAP-total_budget:,.0f}元', f'=上限-测算总成本'),
        ('预算执行率', f'{total_budget/BUDGET_CAP:.2%}', '测算总成本÷上限'),
        ('黄色预警线', f'{BUDGET_CAP*ALERT_YELLOW:,.0f}元（≥85%）', '暂停非必要补发，周报升级'),
        ('橙色预警线', f'{BUDGET_CAP*ALERT_ORANGE:,.0f}元（≥95%）', '冻结升级券与生日礼外新发放'),
        ('红色冻结线', f'{BUDGET_CAP:,}元（100%）', '全量冻结新增权益发放'),
        ('预警判断', f'测算总成本{total_budget:,.0f}元>橙色线{BUDGET_CAP*ALERT_ORANGE:,.0f}元', '按测算口径年度内将触发橙色预警，建议月度监控并预留机动'),
    ]
    write_table(ws, 'Sheet5 预算分摊与超支预警线', ['项目', '数值/规则', '说明'], rows, [16, 40, 70])

    ws = wb.create_sheet('发放规则')
    rows = [
        ('R-01 月度券', '每月1日00:00发放；有效期发放日起30个自然日（跨月有效）；每人每月限领1张；不结转不累计'),
        ('R-02 升级券', '晋升生效后实时发放；面额=当级月券×3；每人每级终身限1次；有效期30天；与月券同单互斥取大'),
        ('R-03 生日礼', '生日当月1日发放；有效期60天；以注册资料生日为准；无有效资料不发放（覆盖率90%）'),
        ('R-04 积分', '确认收货T+1入账；1元=1分×等级倍率；有效期12个月先到期先扣；抵现单笔≤订单实付30%'),
        ('R-05 免邮', '下单实时判定；按券后商品实付（不含运费）判定门槛；分仓按实际发货仓'),
        ('R-06 专属折扣', '大促/会员日生效；9.8/9.5/9.0/8.5折按等级；与券/积分/免邮可叠加'),
        ('R-07 结算顺序', '商品原价→会员折扣→优惠券（同单限1张取面额最大）→积分抵现（≤30%）→运费免邮判定'),
    ]
    write_table(ws, 'Sheet6 发放规则与叠加互斥（R-01~R-07）', ['规则', '口径'], rows, [16, 110])

    ws = wb.create_sheet('口径说明')
    rows = [
        ('渠道口径', '本配置仅国内渠道（天猫国际/京东国际/独立站人民币结算/线下体验店）；跨境渠道权益本地化另案配置，不在本预算（EM-09）'),
        ('成本口径', '人均权益成本=月券(面额×40%×12)+折扣(ARPU×享受占比×让利率)+积分(ARPU×倍率×0.01)+免邮(订单数×免邮占比×¥8)+生日礼(90%×(券面额×40%+积分×0.01))+客服(成本池÷会员数)'),
        ('升级券口径', '升级券成本池=年度升级进入人次×(月券面额×3)×40%，归升级接收级；L1注册非升级无此项'),
        ('单调校验口径', 'E2折扣率按让利率2%→15%递增校验（数值9.8→8.5折反向）；E4免邮门槛按99→79→59→0元递减校验'),
        ('压力情景', '钻石会员扩容至50,000人（其余不变）：L4预算=50,000×2,118+288,000=106,188,000元，总成本403,790,000元，超支13,790,000元；缓解预案=L4折扣享受占比50%→30%（人均省360元）后总成本385,790,000元≤上限'),
        ('版本管理', f'本配置为{CONFIG_VERSION}，生效{EFFECTIVE_DATE}；变更须版本化并经会员运营总监+财务复核'),
    ]
    write_table(ws, 'Sheet7 口径说明与边界判例', ['口径项', '声明'], rows, [16, 110])
    save_wb(wb, os.path.join(DEL, '2026年度会员权益规则配置方案.xlsx'))


def compute_all():
    """重算全部关键数字并返回结构化结果（供stats与validate共用）"""
    pc = []
    for i in range(4):
        c, parts = level_cost(i)
        pc.append({'level': LEVELS[i][0], 'per_capita': c, 'parts': dict(parts)})
    budgets = []
    for i, lv in enumerate(LEVELS):
        regular = lv[2] * pc[i]['per_capita']
        up = upgrade_pool(i)
        budgets.append({'level': lv[0], 'pop': lv[2], 'per_capita': pc[i]['per_capita'],
                        'regular': regular, 'upgrade_pool': up, 'total': regular + up})
    grand_regular = sum(b['regular'] for b in budgets)
    up_total = sum(b['upgrade_pool'] for b in budgets)
    total_budget = grand_regular + up_total
    # 压力情景：L4扩至STRESS_L4_POP，其余不变
    l4_pc = pc[3]['per_capita']
    l4_up = upgrade_pool(3)
    stress_l4_total = STRESS_L4_POP * l4_pc + l4_up
    others_total = total_budget - budgets[3]['total']
    stress_total = others_total + stress_l4_total
    stress_over = stress_total - BUDGET_CAP
    # 缓解预案：L4折扣享受占比50%→30%
    l4_idx = 3
    l4_arpu = LEVELS[l4_idx][3]
    l4_disc_ratio_old = LEVELS[l4_idx][6]
    l4_loss = E2_TIERS[l4_idx][2]
    save_per_capita = l4_arpu * (l4_disc_ratio_old - 0.30) * l4_loss
    stress_mitigated = stress_total - STRESS_L4_POP * save_per_capita
    return {
        'per_capita': pc, 'budgets': budgets, 'grand_regular': grand_regular,
        'upgrade_pool_total': up_total, 'total_budget': total_budget,
        'headroom': BUDGET_CAP - total_budget,
        'execution_rate': total_budget / BUDGET_CAP,
        'alert_lines': {'yellow': BUDGET_CAP * ALERT_YELLOW,
                        'orange': BUDGET_CAP * ALERT_ORANGE, 'red': BUDGET_CAP},
        'stress': {'l4_pop': STRESS_L4_POP, 'l4_total': stress_l4_total,
                   'total': stress_total, 'over': stress_over,
                   'save_per_capita': save_per_capita,
                   'mitigated_total': stress_mitigated},
    }


def write_stats():
    R = compute_all()
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby 2026年度会员权益清单配置（国内渠道口径）：权益×等级矩阵+单调校验+发放规则+预算约束',
        'config_version': CONFIG_VERSION,
        'meta': {
            'meta_hit': False,
            'ability_options': '', 'ability_pick': [],
            'note': 'P2无参考包：skill_desc/roles/ability_options留空，ability占位串，领题后回填',
        },
        'levels': [{'code': c, 'name': n, 'pop': p, 'arpu': a, 'orders': o,
                    'free_ship_ratio': fs, 'disc_ratio': dr, 'upgrade_people': up}
                   for (c, n, p, a, o, fs, dr, up) in LEVELS],
        'total_members': TOTAL_MEMBERS,
        'aov': AOV,
        'tiers': {
            'E1_coupon': E1_TIERS, 'E2_discount': E2_TIERS, 'E3_points': E3_TIERS,
            'E4_free_ship': E4_TIERS, 'E5_birthday': E5_TIERS, 'E6_service': E6_TIERS,
        },
        'cost_params': {
            'coupon_redeem': COUPON_REDEEM, 'upgrade_mult': UPGRADE_MULT,
            'points_base_rate': POINTS_BASE_RATE, 'point_cost': POINT_COST,
            'shipping_subsidy': SHIPPING_SUBSIDY, 'birthday_cover': BIRTHDAY_COVER,
            'service_pool': SERVICE_POOL,
        },
        'per_capita_cost': [{'level': x['level'], 'total': round(x['per_capita'], 2),
                             'parts': {k: round(v, 2) for k, v in x['parts'].items()}}
                            for x in R['per_capita']],
        'level_budgets': [{'level': b['level'], 'pop': b['pop'],
                           'per_capita': round(b['per_capita'], 2),
                           'regular': round(b['regular'], 2),
                           'upgrade_pool': round(b['upgrade_pool'], 2),
                           'total': round(b['total'], 2)} for b in R['budgets']],
        'budget': {
            'cap': BUDGET_CAP,
            'regular_total': round(R['grand_regular'], 2),
            'upgrade_pool_total': round(R['upgrade_pool_total'], 2),
            'total': round(R['total_budget'], 2),
            'headroom': round(R['headroom'], 2),
            'execution_rate': round(R['execution_rate'], 6),
            'alert_lines': {k: round(v, 2) for k, v in R['alert_lines'].items()},
        },
        'stress_scenario': {
            'l4_pop': STRESS_L4_POP,
            'l4_budget': round(R['stress']['l4_total'], 2),
            'total': round(R['stress']['total'], 2),
            'over_budget': round(R['stress']['over'], 2),
            'mitigation': 'L4折扣享受占比50%→30%',
            'save_per_capita': round(R['stress']['save_per_capita'], 2),
            'mitigated_total': round(R['stress']['mitigated_total'], 2),
        },
        'equations': {
            'per_capita_L1': '48+1.6+8+8+9+0=74.6',
            'per_capita_L3': '192+144+96+96+27+45=600.0',
            'per_capita_L4': '384+900+360+240+54+180=2118.0',
            'regular_total': f'{R["grand_regular"]:,.0f}=Σ(人数×人均成本)',
            'upgrade_pool': f'{R["upgrade_pool_total"]:,.0f}=Σ(升级人次×月券面额×3×40%)',
            'total_budget': f'{R["total_budget"]:,.0f}={R["grand_regular"]:,.0f}+{R["upgrade_pool_total"]:,.0f}≤{BUDGET_CAP:,}',
            'execution_rate': f'{R["total_budget"]/BUDGET_CAP:.2%}',
        },
        'boundary_cases': [
            '月券有效期30个自然日跨月有效：2月券3月仍可用至发放后30天，不随月份失效',
            '免邮按券后商品实付判定：L3门槛59元，券后58.9元不免邮——用券可致跌破门槛',
            '降级自次月1日生效：降级当月已发券/积分不追回，当月消费按原等级倍率入账',
            '生日礼覆盖率90%：无有效生日注册资料不发放，年内补填不补发当年礼',
            '升级券每人每级终身限1次：降级再升级不重复发放',
            '同单优惠券限1张取面额最大：升级券/生日券/月券同属优惠券类别互斥',
            '积分抵现单笔≤订单实付30%；积分不可转让不可提现',
            '本配置仅国内渠道；跨境渠道权益本地化（币种/税费）另案，不在本预算',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    R = compute_all()
    # 人群
    assert TOTAL_MEMBERS == 2_000_000
    assert [x[2] for x in LEVELS] == [1_360_000, 420_000, 180_000, 40_000]
    assert abs(sum(x[2] / TOTAL_MEMBERS for x in LEVELS) - 1.0) < 1e-9
    # 客单价
    assert [round(AOV[c]) for c, *_ in LEVELS] == [200, 250, 300, 400]
    # 档位库单调性（EM-01，方向感知）
    assert [t[1] for t in E1_TIERS] == [10, 20, 40, 80]          # 券面额递增
    assert [t[1] for t in E2_TIERS] == [0.98, 0.95, 0.90, 0.85]  # 折扣率递减=让利递增
    assert [t[2] for t in E2_TIERS] == [0.02, 0.05, 0.10, 0.15]  # 让利率递增
    assert [t[1] for t in E3_TIERS] == [1.0, 1.5, 2.0, 3.0]      # 积分倍率递增
    assert [t[1] for t in E4_TIERS] == [99, 79, 59, 0]           # 免邮门槛递减
    assert [t[1] for t in E5_TIERS] == [20, 30, 50, 100]         # 生日券递增
    assert [t[2] for t in E5_TIERS] == [200, 500, 1000, 2000]    # 生日积分递增
    # 人均成本关键值
    pc = [x['per_capita'] for x in R['per_capita']]
    assert abs(pc[0] - 74.6) < 0.05, pc[0]
    assert abs(pc[1] - 205.3) < 0.05, pc[1]
    assert abs(pc[2] - 600.0) < 0.05, pc[2]
    assert abs(pc[3] - 2118.0) < 0.05, pc[3]
    # 分项抽查
    p1 = R['per_capita'][0]['parts']
    assert abs(p1['月度券'] - 48.0) < 1e-6 and abs(p1['专属客服']) < 1e-6
    p4 = R['per_capita'][3]['parts']
    assert abs(p4['会员折扣'] - 900.0) < 1e-6 and abs(p4['专属客服'] - 180.0) < 1e-6
    # 级预算（浮点容差<1元）
    b = R['budgets']
    assert abs(b[0]['regular'] - 101_456_000) < 1
    assert abs(b[1]['regular'] - 86_226_000) < 1 and abs(b[1]['upgrade_pool'] - 1_200_000) < 1
    assert abs(b[2]['regular'] - 108_000_000) < 1 and abs(b[2]['upgrade_pool'] - 720_000) < 1
    assert abs(b[3]['regular'] - 84_720_000) < 1 and abs(b[3]['upgrade_pool'] - 288_000) < 1
    assert abs(R['grand_regular'] - 380_402_000) < 1
    assert abs(R['upgrade_pool_total'] - 2_208_000) < 1
    assert abs(R['total_budget'] - 382_610_000) < 1
    assert abs(R['headroom'] - 7_390_000) < 1
    assert abs(R['execution_rate'] - 0.981051) < 1e-4
    # 预警线
    assert abs(R['alert_lines']['yellow'] - 331_500_000) < 1
    assert abs(R['alert_lines']['orange'] - 370_500_000) < 1
    assert abs(R['alert_lines']['red'] - 390_000_000) < 1
    assert R['total_budget'] > R['alert_lines']['orange']  # 测算口径将触发橙色预警
    # 压力情景
    assert abs(R['stress']['l4_total'] - 106_188_000) < 1
    assert abs(R['stress']['total'] - 403_790_000) < 1
    assert abs(R['stress']['over'] - 13_790_000) < 1
    assert abs(R['stress']['save_per_capita'] - 360.0) < 1e-6
    assert abs(R['stress']['mitigated_total'] - 385_790_000) < 1
    assert R['stress']['mitigated_total'] < BUDGET_CAP
    # 客服成本池分摊
    assert abs(SERVICE_POOL['L2'] / 420_000 - 12.0) < 1e-9
    assert abs(SERVICE_POOL['L3'] / 180_000 - 45.0) < 1e-9
    assert abs(SERVICE_POOL['L4'] / 40_000 - 180.0) < 1e-9
    print(f'validate OK: 会员{TOTAL_MEMBERS:,}人 人均成本{pc[0]:.1f}/{pc[1]:.1f}/{pc[2]:.1f}/{pc[3]:.1f} '
          f'总预算{R["total_budget"]:,.0f}元≤{BUDGET_CAP:,}元 执行率{R["execution_rate"]:.2%} '
          f'压力情景超支{R["stress"]["over"]:,.0f}元')


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    R = compute_all()
    print(f'done tid={TID} members={TOTAL_MEMBERS:,} budget={R["total_budget"]:,.0f}')


if __name__ == '__main__':
    main()
