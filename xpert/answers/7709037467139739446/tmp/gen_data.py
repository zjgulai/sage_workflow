#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467139739446 配置会员升级条件（P1 meta_hit=true）
# 场景：棉朵BloomBaby消费升级路径配置——近12月累计消费额/订单数/活跃天数多维门槛
#       +等级权益映射+生效时点+保级降级衔接+边界判例，含60会员试算验证。
# 全部关键数字由本脚本重算并断言：三维门槛/加权达标分W/等级分布/迁移/权益成本/约束校验。

import json
import os
import random
import sys
from collections import OrderedDict
from fractions import Fraction

import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037467139739446'
BASE_DATE = '2025-12-15'          # 配置基准日
WINDOW = '2024-12~2025-11'        # 近12个完整自然月滚动窗口
EFFECTIVE = '2026-01-01'          # 新规则生效日
N_MEM = 60
LEVELS = ['普通', '银卡', '金卡', '黑卡']
random.seed(20251216)

# ---------- 现行规则（单指标，附件01/04口径） ----------
OLD_THR_G = {'银卡': 6000, '金卡': 18000, '黑卡': 45000}   # 仅看有效消费额G(元)
OLD_EVAL = '每月1日统一评估；未达当前级门槛降一级；黑卡保底12个月'

# ---------- 新规则门槛（附件04 UP参数，三维） ----------
# 等级: (G门槛元, O门槛笔, A门槛天)
NEW_THR = OrderedDict([
    ('银卡', (4000, 8, 60)),
    ('金卡', (12000, 20, 150)),
    ('黑卡', (30000, 40, 240)),
])
W_G, W_O, W_A = Fraction(1, 2), Fraction(3, 10), Fraction(1, 5)   # 权重 50%/30%/20%
W_PASS = Fraction(9, 10)                                          # 达标分阈值 0.90
GATE = 'G≥该级消费门槛为必要条件（AND硬门槛），再按三维加权达标分W≥0.90判定'

# 权益映射（沿用现行，附件01）：等级 -> (核心权益, 月度权益成本元)
BENEFITS = OrderedDict([
    ('普通', ('会员价9折、生日券¥10、积分1倍、专属客服入口', 3)),
    ('银卡', ('会员价8.5折、月度券¥30、积分1.5倍、生日礼¥50、生日双倍积分', 12)),
    ('金卡', ('会员价8折、月度券¥60、积分2倍、生日礼¥100、免邮券月1张、新品优先购', 30)),
    ('黑卡', ('会员价7.5折、月度券¥120、积分3倍、生日礼¥200、免邮券月3张、专属客服、线下体验优先', 70)),
])

# ---------- 业务约束（附件04 C-01~05，试算须全部满足） ----------
CONSTRAINTS = [
    ('C-01', '付费会员(银+金+黑)占比', '≤70%', '防止过度升级稀释权益'),
    ('C-02', '黑卡占比', '≤10%', '保持最高等级稀缺性'),
    ('C-03', '月度权益成本', '≤¥1,200/样本(平均≤¥20/人·月)', '权益预算约束'),
    ('C-04', '月度新增升级人数', '≤18人(样本30%)', '运营与权益发放承接上限'),
    ('C-05', '降级人数占比', '≤25%', '降级冲击控制'),
]
COST_BUDGET = 1200
PAID_MAX = 0.70
BLACK_MAX = 0.10
UPGRADE_MAX_N = 18
DOWNGRADE_MAX_RATIO = 0.25

# ---------- 会员样本（附件02）：先手工边界案例，再画像生成 ----------
# (id, 渠道, G元, O笔, A天, 备注, current_override或None)
SPECIALS = [
    # 恰好达标三连：G=门槛端点 / W=0.90端点 / W=0.90下沿对照
    ('M-0001', '天猫国际', 4000, 8, 60, '恰好达标：G=银卡门槛4,000端点，W=1.000', None),
    ('M-0002', '独立站', 4000, 8, 30, '恰好达标：W=0.500+0.300+0.100=0.900端点(≥判定达标)', None),
    ('M-0003', '小程序', 4000, 8, 29, '边界下沿：W=0.897<0.900不达标→普通', None),
    # AND硬门槛：低消费高活跃不晋级
    ('M-0004', '独立站', 3500, 45, 290, '低消费高活跃：G=3,500<4,000硬门槛→普通(防刷判例)', None),
    # 跨级直升：新注册合并账户，现行等级=普通(注册默认未评估快照)
    ('M-0005', '线下门店', 33000, 42, 250, '跨级直升：2025-12-10新注册合并历史订单(窗口为合并前记录)，未评估现行=普通→新规则判黑卡', '普通'),
    # 顶档直升：金卡→黑卡
    ('M-0006', '独立站', 32000, 41, 245, '大额囤货会员：G=32,000达黑卡→金卡直升黑卡', None),
    # 高消费低参与降级判例
    ('M-0007', 'Amazon US', 18500, 12, 120, '高消费低订单活跃：金卡门槛G达但W=0.840<0.900→银卡', None),
    ('M-0008', '天猫国际', 47000, 15, 100, '极高消费低参与：黑卡G达但三维W均不达→银卡(现行黑卡→银卡降两级)', None),
    # 恰好达标-G端点升级 + 退货回退
    ('M-0009', '独立站', 12000, 21, 155, '恰好达标：G=12,000金卡门槛端点,W=1.000→金卡', None),
    ('M-0010', '天猫国际', 11900, 20, 148, '退货回退：双11订单退货¥800已冲减，G=11,900<12,000→银卡(未冲减则达金卡)', None),
    # 窗口滑出 / 拆单防刷 / 赠品单 / 休眠复活 / 跨店合并 / W下沿
    ('M-0011', 'Amazon US', 9000, 15, 110, '窗口边界：2024-10大额订单¥22,000已滑出12月窗口未计入', None),
    ('M-0012', '独立站', 6500, 9, 75, '拆单防刷：双11同日3店14笔订单按日×店合并计9笔', None),
    ('M-0013', '小程序', 5200, 7, 68, '赠品单：含赠品0元单3笔未计入G/O→W=0.963达标银卡', None),
    ('M-0014', '线下门店', 7800, 11, 95, '休眠复活：连续11月无活跃，2025-11恢复购物A重新累计', None),
    ('M-0015', '独立站', 12500, 13, 95, 'W下沿：G=12,500达金卡门槛但W=0.822<0.900→银卡', None),
    ('M-0016', '线下门店', 9800, 14, 88, '跨店合并：独立站4,800+天猫3,000+门店2,000=9,800合并计G', None),
]

CHANNELS = ['独立站', '小程序', '天猫国际', 'Amazon US', '线下门店']
CH_W = [0.34, 0.18, 0.22, 0.14, 0.12]
PROFILES = [  # (权重, G区间, O区间, A区间)
    ('big', 0.18, (20500, 44000), (5, 16), (40, 115)),
    ('freq', 0.26, (2800, 14800), (14, 46), (85, 295)),
    ('mid', 0.28, (2400, 16500), (8, 24), (55, 175)),
    ('low', 0.28, (500, 4300), (1, 8), (6, 58)),
]


def old_level(G):
    if G >= OLD_THR_G['黑卡']:
        return '黑卡'
    if G >= OLD_THR_G['金卡']:
        return '金卡'
    if G >= OLD_THR_G['银卡']:
        return '银卡'
    return '普通'


def ratio(v, t):
    return min(Fraction(v, t), Fraction(1))


def eval_member(G, O, A):
    """返回(新等级, 判定W, 命中门槛明细)。等级=满足条件的最高级。"""
    detail = {}
    best = '普通'
    for lv in ['黑卡', '金卡', '银卡']:
        gt, ot, at = NEW_THR[lv]
        if G < gt:
            detail[lv] = f'G{G}<{gt}'
            continue
        W = W_G * ratio(G, gt) + W_O * ratio(O, ot) + W_A * ratio(A, at)
        ok = W >= W_PASS
        detail[lv] = f'G{G}≥{gt},W={float(W):.3f}{"≥" if ok else "<"}0.900'
        if ok:
            best = lv
            break
    # 记录每级W供明细
    Ws = {}
    for lv in NEW_THR:
        gt, ot, at = NEW_THR[lv]
        if G >= gt:
            Ws[lv] = W_G * ratio(G, gt) + W_O * ratio(O, ot) + W_A * ratio(A, at)
    return best, Ws, detail


def build_members():
    members = []
    for mid, ch, G, O, A, note, ov in SPECIALS:
        members.append(dict(id=mid, ch=ch, G=G, O=O, A=A, note=note, ov=ov))
    for i in range(N_MEM - len(SPECIALS)):
        mid = 'M-%04d' % (len(members) + 1)
        r = random.random()
        acc = 0
        for name, w, gr, orr, ar in PROFILES:
            acc += w
            if r <= acc:
                G = random.randint(*gr)
                O = random.randint(*orr)
                A = random.randint(*ar)
                break
        ch = random.choices(CHANNELS, CH_W)[0]
        members.append(dict(id=mid, ch=ch, G=G, O=O, A=A, note='', ov=None))
    # 现行等级：override优先，否则按G单指标
    for m in members:
        m['lv_old'] = m['ov'] if m['ov'] else old_level(m['G'])
        m['lv_new'], m['W'], m['detail'] = eval_member(m['G'], m['O'], m['A'])
        oi, ni = LEVELS.index(m['lv_old']), LEVELS.index(m['lv_new'])
        m['migrate'] = '升级' if ni > oi else ('降级' if ni < oi else '不变')
    return members


def stats_of(members):
    dist_old = {t: sum(1 for m in members if m['lv_old'] == t) for t in LEVELS}
    dist_new = {t: sum(1 for m in members if m['lv_new'] == t) for t in LEVELS}
    n_up = sum(1 for m in members if m['migrate'] == '升级')
    n_down = sum(1 for m in members if m['migrate'] == '降级')
    n_same = N_MEM - n_up - n_down
    cost_old = sum(BENEFITS[m['lv_old']][1] for m in members)
    cost_new = sum(BENEFITS[m['lv_new']][1] for m in members)
    paid_new = dist_new['银卡'] + dist_new['金卡'] + dist_new['黑卡']
    return dict(dist_old=dist_old, dist_new=dist_new, n_up=n_up, n_down=n_down,
                n_same=n_same, cost_old=cost_old, cost_new=cost_new,
                paid_new=paid_new, paid_ratio=paid_new / N_MEM,
                black_ratio=dist_new['黑卡'] / N_MEM)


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
    ws.title = '现行等级体系'
    rows = [
        ('普通', 'G<6,000', '会员价9折、生日券¥10、积分1倍、专属客服入口', '¥3', '默认等级'),
        ('银卡', 'G≥6,000', '会员价8.5折、月度券¥30、积分1.5倍、生日礼¥50、生日双倍积分', '¥12', '入门付费等级'),
        ('金卡', 'G≥18,000', '会员价8折、月度券¥60、积分2倍、生日礼¥100、免邮券月1张、新品优先购', '¥30', '中高价值等级'),
        ('黑卡', 'G≥45,000', '会员价7.5折、月度券¥120、积分3倍、生日礼¥200、免邮券月3张、专属客服、线下体验优先', '¥70', '最高等级'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件01 现行会员等级体系与权益（评估基准日2025-12-15）',
                ['等级', '现行升级门槛(近12月有效消费额G,元)', '核心权益', '月度权益成本(元/会员/月)', '说明'],
                rows, [8, 26, 60, 20, 16])
    ws = wb.create_sheet('现行评估规则')
    rows = [
        ('CUR-01', '升级/降级评估', OLD_EVAL, '每月1日按近12月窗口统一评估'),
        ('CUR-02', '门槛指标', '仅看有效消费额G单指标（口径见附件03）', '不看订单数/活跃天数'),
        ('CUR-03', '降级幅度', '未达当前级门槛降一级', '黑卡保底12个月不降级'),
        ('CUR-04', '权益成本', '月度权益成本=普通¥3/银¥12/金¥30/黑¥70', '用于成本约束校验'),
    ]
    write_table(ws, '现行升级条件评估规则（CUR-01~04）',
                ['规则编号', '规则项', '规则内容', '备注'], rows, [10, 16, 56, 40])
    save_wb(wb, os.path.join(ATT, '附件01_现行会员等级与权益.xlsx'))


def build_attachment2(members):
    wb, ws = new_book()
    ws.title = '会员经营样本'
    hdr = ['会员ID', '注册渠道', '现行等级', '近12月有效消费额G(元)', '近12月有效订单数O(笔)', '近12月活跃天数A(天)', '备注/边界标记']
    rows = [(m['id'], m['ch'], m['lv_old'], f"{m['G']:,}", m['O'], m['A'], m['note'] or '—') for m in members]
    write_table(ws, f'棉朵BloomBaby · 附件02 会员近12月经营数据样本（{N_MEM}名会员，窗口{WINDOW}，基准日{BASE_DATE}）',
                hdr, rows, [10, 12, 10, 18, 16, 16, 60])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('统计窗口', f'{WINDOW}（近12个完整自然月，基准日{BASE_DATE}）', '新规则生效后按T+1滚动重算'),
        ('现行等级', '会员当前持有等级快照（最近一次月度评估结果）；按现行单指标G规则对同一窗口数据可复算，备注标注的新注册/合并账户为未评估快照', 'M-0005为2025-12-10新注册未评估快照=普通(注册默认)'),
        ('指标来源', 'G/O/A三维指标口径见附件03数据字典', '附件03为唯一口径权威'),
        ('样本性质', f'{N_MEM}名会员分层抽样，覆盖全渠道与全消费画像', '用于配置方案试算验证'),
    ]
    write_table(ws, '附件02口径说明', ['项目', '说明', '备注'], rows, [14, 70, 50])
    save_wb(wb, os.path.join(ATT, '附件02_会员近12月经营数据样本.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '指标口径'
    rows = [
        ('G 有效消费额', '元', '已完成订单实付合计（商品+运费-平台优惠）-已退款金额；跨店合并；赠品/0元单与未完成支付定金单不计；退货退款于退款完成次日冲减；跨境订单按下单日汇率折CNY', '是否含退单：退款完成后从G扣减（T+1入账）；赠品单：不计入；跨店：合并计'),
        ('O 有效订单数', '笔', '同一会员同一自然日同一店铺的多笔订单合并计1笔；不同店铺同日订单分别计；整单退货订单不计，部分退货仍计1笔（金额按净额）；赠品0元单不计', '是否含退单：整退不计/部分退计1笔；赠品单：不计；跨店：按日×店去重'),
        ('A 活跃天数', '天', '自然日去重；当日发生有效行为（登录且浏览≥3页/加购/下单/签到/客服会话）计1天；跨店合并；售后/退款行为不计活跃；同日多次访问计1天', '是否含退单：退款不影响活跃；跨店：合并去重'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件03 指标口径与数据字典（G/O/A字段化定义，口径权威）',
                ['指标', '单位', '字段化口径', '边界处理'], rows, [14, 8, 80, 50])
    ws = wb.create_sheet('边界口径')
    rows = [
        ('BC-01', '恰好达标', '门槛判定含端点：G=门槛值、W=0.900均判定达标（≥口径）'),
        ('BC-02', '退货回退', '退款完成次日G扣减；T+1重算后若不达标且不在保级期→等级回退；保级期内不降级、期满统一评估'),
        ('BC-03', '跨级直升', '满足最高级门槛即直接授予，不逐级；含账户合并/数据修正场景'),
        ('BC-04', '拆单防刷', '同日同店多笔订单合并计1笔O；跨店同日分别计'),
        ('BC-05', '赠品/0元单', '不计入G与O；若赠品附带实付则按实付计G'),
        ('BC-06', '跨店合并', 'G与A跨全渠道合并；O按会员×自然日×店铺去重'),
        ('BC-07', '窗口滑出', '满12个月的第13个月数据滑出窗口，不再计入'),
        ('BC-08', '休眠复活', '连续无活跃不清零历史G；A按自然日重新累计'),
        ('BC-09', '保级期回退', '保级期12个月内指标下滑不触发降级，期满按窗口统一评估'),
        ('BC-10', 'W边界', 'W≥0.900达标；W=0.899不达标；r_X=min(指标/阈值,1)超额不累计'),
    ]
    write_table(ws, '口径边界判例BC-01~10（配置方案须逐条给出处置）',
                ['编号', '判例', '口径声明'], rows, [8, 16, 100])
    save_wb(wb, os.path.join(ATT, '附件03_指标口径与数据字典.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '调整方案'
    rows = []
    for lv, (gt, ot, at) in NEW_THR.items():
        rows.append((f'UP-{lv}', f'{lv}三维门槛', f'G≥{gt:,}元/O≥{ot}笔/A≥{at}天',
                     f'G={gt:,}、O={ot}、A={at}', '管理层已定参数，配置方案须字段化落地'))
    rows += [
        ('UP-R1', '组合规则', '三维多指标门槛', '消费额G为必要条件(AND)；三维加权达标分W≥0.900(50%/30%/20%)',
         '防低消费刷级；允许订单/活跃单项补偿'),
        ('UP-R2', '判定端点', '门槛判定含端点', 'G=门槛、W=0.900均达标(≥)', '与附件03 BC-01/BC-10一致'),
        ('UP-M1', '权益映射', '等级权益沿用现行', '四级权益包与月度权益成本不变(见附件01)', '仅升级条件变化，不改权益'),
        ('UP-E1', '生效日', '2026-01-01', '新规则2026-01-01生效；配置2025-12-31冻结', '与年度评估节点衔接'),
        ('UP-D1', '降级衔接', '保级+宽限+保底', '保级期12个月；首次降级90天权益宽限；黑卡保底24个月', '降低降级冲击'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件04 2026消费升级路径调整方案（UP参数与业务约束）',
                ['编号', '调整项', '现行/基线', '拟配置值', '说明'], rows, [9, 14, 40, 52, 40])
    ws = wb.create_sheet('业务约束')
    rows = [(c[0], c[1], c[2], c[3]) for c in CONSTRAINTS]
    write_table(ws, '试算业务约束C-01~05（配置方案试算须全部满足）',
                ['约束编号', '约束项', '阈值', '目的'], rows, [10, 22, 34, 44])
    save_wb(wb, os.path.join(ATT, '附件04_2026升级路径调整方案.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '系统能力'
    rows = [
        ('SYS-01', 'T+1每日批', '每日00:10~02:00批量重算三维指标，数据截至前一日24:00', '支持升级判定'),
        ('SYS-02', '实时重算', '仅支持G单指标快照实时展示，不支持O/A实时', '不得用于三维升级判定'),
        ('SYS-03', '自然月评估批', '每月1日00:30执行降级评估', '保级/降级节点'),
        ('SYS-04', '等级展示', '会员中心等级读每日快照；"预计等级"实时预览不生效', '体验与生效分离'),
        ('SYS-05', '退货冲减', '退款完成次日T+1入账冲减G', '口径见附件03'),
        ('SYS-06', '数据窗口', '近12个自然月滚动切片，月末冻结', '窗口边界见BC-07'),
    ]
    write_table(ws, '棉朵BloomBaby · 附件05 系统能力与评审要求',
                ['编号', '能力项', '能力说明', '对配置的约束'], rows, [9, 16, 66, 36])
    ws = wb.create_sheet('边界判例要求')
    rows = [
        ('BP-01', '恰好达标', 'G=门槛或W=0.900端点判定', '方案须声明≥含端点口径'),
        ('BP-02', '退货回退', '退款冲减后不达标的回退路径', '须区分保级期内外'),
        ('BP-03', '跨级直升', '满足最高级直接授予', '须给出判例与不逐级说明'),
        ('BP-04', '拆单/赠品/跨店', 'O按日×店合并、赠品不计、G跨店合并', '须与附件03口径一致'),
        ('BP-05', '窗口滑出', '满12月第13月数据滑出', '须声明滚动窗口边界'),
        ('BP-06', '休眠复活', '长休眠后恢复', '须声明A重新累计、G不清零'),
        ('BP-07', '保级期回退', '保级期内指标下滑', '须声明期满统一评估'),
    ]
    write_table(ws, '边界判例处理要求BP-01~07（方案须逐条覆盖）',
                ['编号', '判例', '要求', '覆盖口径'], rows, [8, 16, 44, 60])
    ws = wb.create_sheet('上线检查点')
    rows = [
        ('CK-01', '2025-12-31', '配置冻结：门槛/权重/口径/生效时点定稿并版本化'),
        ('CK-02', '2026-01-01', '新规则生效；首批T+1升级评估执行'),
        ('CK-03', '2026-01-31', '首月升级名单与权益发放核对；降级宽限标记完成'),
        ('CK-04', '2026-03-31', '90天降级宽限到期复核'),
        ('CK-05', '2026-04-30', '新规则首季复盘：分布/成本/投诉率'),
    ]
    write_table(ws, '上线检查点CK-01~05', ['编号', '日期', '动作'], rows, [8, 14, 90])
    save_wb(wb, os.path.join(ATT, '附件05_系统能力与评审要求.xlsx'))


def build_deliverable(members, st):
    wb, ws = new_book()
    ws.title = '配置总览'
    rows = [
        ('方案编号', 'MEM-UPGRADE-2026-V1.0'),
        ('品牌/项目', '棉朵BloomBaby · 2026消费升级路径配置'),
        ('基准日/生效日', f'{BASE_DATE} / {EFFECTIVE}（2025-12-31配置冻结）'),
        ('统计窗口', f'{WINDOW}（近12个完整自然月滚动窗口；生效后T+1滚动重算）'),
        ('门槛指标', '三维：G有效消费额(元)/O有效订单数(笔)/A活跃天数(天)，口径见附件03'),
        ('组合规则', GATE),
        ('升级生效时点', 'T+1每日批量重算（次日00:10执行，数据截至前一日24:00），达标次日生效'),
        ('降级机制', '每年1月1日统一评估；保级期12个月；首次降级90天权益宽限；黑卡保底24个月'),
        ('权益映射', '四级权益包与月度权益成本沿用现行（附件01），仅升级条件变化'),
        ('试算样本', f'{N_MEM}名会员（附件02），分布/迁移/成本见Sheet8'),
    ]
    write_table(ws, '棉朵BloomBaby · 《消费升级路径配置方案》Sheet1 配置总览',
                ['字段', '内容'], rows, [16, 110])

    ws = wb.create_sheet('指标口径')
    rows = [
        ('G 有效消费额', '元', '已完成订单实付(商品+运费-优惠)-已退款；跨店合并；赠品/0元单与未完成支付不计；退货退款完成次日冲减；跨境按下单日汇率折CNY', '含退单=退款后扣减；赠品=不计；跨店=合并'),
        ('O 有效订单数', '笔', '同会员×同自然日×同店铺合并计1笔；跨店同日分别计；整退不计/部分退计1笔；赠品0元单不计', '含退单=整退不计；赠品=不计；跨店=按日×店'),
        ('A 活跃天数', '天', '自然日去重；登录且(浏览≥3页/加购/下单/签到/客服会话)计1天；跨店合并；售后退款不计', '跨店=合并；退款不影响'),
    ]
    write_table(ws, 'Sheet2 指标口径与字段定义（与附件03一致，口径唯一权威）',
                ['指标', '单位', '字段化口径', '边界处理'], rows, [14, 8, 80, 50])

    ws = wb.create_sheet('门槛与组合规则')
    rows = []
    for lv in ['银卡', '金卡', '黑卡']:
        gt, ot, at = NEW_THR[lv]
        rows.append((lv, f'G≥{gt:,}元', f'O≥{ot}笔', f'A≥{at}天',
                     f'W=0.50×rG+0.30×rO+0.20×rA≥0.900，r=min(指标/阈值,1)'))
    rows.append(('普通', '—', '—', '—', '未达银卡条件'))
    write_table(ws, 'Sheet3 等级门槛与组合规则（UP-R1：G硬门槛AND + 三维加权W≥0.900）',
                ['等级', '消费额门槛G(元)', '订单数门槛O(笔)', '活跃天数门槛A(天)', '组合规则'], rows, [8, 16, 14, 14, 80])
    rows2 = [
        ('判定流程', '1)按高到低检查黑卡→金卡→银卡；2)G<门槛直接不达该级；3)G达标算W，W≥0.900达标；4)取满足的最高级'),
        ('达标分W', 'W=0.50×min(G/Gt,1)+0.30×min(O/Ot,1)+0.20×min(A/At,1)；权重50%/30%/20%合计100%；阈值0.900含端点'),
        ('必要条件', 'G≥该级消费门槛为AND硬门槛：低消费高活跃/高订单不晋级（防刷）'),
        ('补偿机制', 'G达标后O与A可相互补偿：如O满分时A达50%即可过线（0.30+0.10=0.40）'),
        ('规则比选', '纯AND三维全达：过严，边界争议多；纯OR任一达标：可刷；纯加权无G门槛：低消费可刷。本方案=G硬门槛+加权补偿，兼顾防刷与弹性'),
    ]
    ws2 = wb.create_sheet('规则说明')
    write_table(ws2, 'Sheet3补充 组合规则比选与判定流程', ['项目', '说明'], rows2, [14, 110])

    ws = wb.create_sheet('权益映射')
    rows = [(lv, BENEFITS[lv][0], f'¥{BENEFITS[lv][1]}', '沿用现行') for lv in LEVELS]
    write_table(ws, 'Sheet4 等级权益映射表（权益包与月度成本沿用现行附件01，仅升级条件变化）',
                ['等级', '核心权益', '月度权益成本(元/会员/月)', '映射说明'], rows, [8, 80, 24, 16])

    ws = wb.create_sheet('生效时点')
    rows = [
        ('升级判定', 'T+1每日批量重算：每日00:10执行，数据截至前一日24:00；达标会员次日生效，权益自生效日起发放'),
        ('升级展示', '会员中心"预计等级"实时预览（SYS-04），不生效；生效等级读每日快照'),
        ('降级评估', '每年1月1日00:30自然月评估批统一执行；窗口=上年1~12月滚动切片'),
        ('生效时点选择理由', '实时重算仅支持G单指标（SYS-02），三维口径须T+1批保证退货冲减/活跃去重数据完整；T+1兼顾时效与口径准确'),
        ('首次评估', '2026-01-01生效首日按2024-12~2025-11窗口执行首批升级评估'),
    ]
    write_table(ws, 'Sheet5 升级生效时点与评估机制', ['项目', '配置'], rows, [16, 110])

    ws = wb.create_sheet('保级降级')
    rows = [
        ('保级期', '自升级或年度评估通过之日起12个月；期内指标下滑不触发降级，期满按窗口统一评估'),
        ('降级幅度', '未达当前级门槛降一级；如三维均不达银卡→普通'),
        ('降级宽限', '首次降级会员享90天权益宽限：宽限期内按原等级发放权益，会员中心展示"宽限期"标识'),
        ('黑卡保底', '黑卡会员保底24个月不降级（较现行12个月延长）'),
        ('降级预告', '降级生效前30天站内信+会员中心横幅预告，附达标差距明细'),
        ('恢复升级', '降级/普通会员再次达标后T+1升级，无冷却期'),
        ('退货回退衔接', '退款完成次日G冲减；T+1重算不达标且不在保级期→次日回退；保级期内不降级、期满评估'),
    ]
    write_table(ws, 'Sheet6 保级降级衔接规则（UP-D1落地）', ['项目', '配置'], rows, [16, 110])

    ws = wb.create_sheet('边界判例')
    rows = [
        ('BC-01 恰好达标', '含端点：G=门槛值或W=0.900均达标（≥）；判例M-0001/M-0002/M-0009'),
        ('BC-02 退货回退', '退款完成次日G扣减，T+1重算回退；保级期内不降级期满评估；判例M-0010(退¥800后G=11,900<12,000维持银卡)'),
        ('BC-03 跨级直升', '满足最高级条件直接授予不逐级；判例M-0005合并账户普通→黑卡、M-0006金卡→黑卡'),
        ('BC-04 拆单防刷', '同日同店多单合并计1笔O；判例M-0012(同日3店14笔合并计9笔)'),
        ('BC-05 赠品/0元单', '不计入G/O；判例M-0013(赠品3笔未计，W=0.963达标)'),
        ('BC-06 跨店合并', 'G/A跨店合并、O按日×店；判例M-0016(三渠道G=9,800合并)'),
        ('BC-07 窗口滑出', '满12月第13月数据滑出；判例M-0011(2024-10订单¥22,000未计入)'),
        ('BC-08 休眠复活', '长休眠不清零G、A重新累计；判例M-0014(11月休眠后2025-11恢复)'),
        ('BC-09 保级期回退', '保级期12个月内下滑不降级，期满统一评估', '—'),
        ('BC-10 W边界', 'W≥0.900达标、0.899不达标；r=min(指标/阈值,1)超额不累计；判例M-0002/M-0003'),
    ]
    write_table(ws, 'Sheet7 边界判例处理（BC-01~10逐条覆盖，判例取自试算样本）',
                ['判例', '处置口径', '备注'], rows, [18, 90, 60])

    ws = wb.create_sheet('试算验证')
    write_title(ws, f'棉朵BloomBaby · Sheet8a 试算验证：分布/迁移/成本/约束校验（{N_MEM}名会员）', 5)
    hdr = ['等级', '现行人数', '新规则人数', '净变化', '新占比']
    for c, h in enumerate(hdr, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(hdr))
    r = 3
    for lv in LEVELS:
        ws.cell(row=r, column=1, value=lv)
        ws.cell(row=r, column=2, value=st['dist_old'][lv])
        ws.cell(row=r, column=3, value=st['dist_new'][lv])
        ws.cell(row=r, column=4, value=st['dist_new'][lv] - st['dist_old'][lv])
        ws.cell(row=r, column=5, value=f"{st['dist_new'][lv]/N_MEM*100:.1f}%")
        r += 1
    ws.cell(row=r, column=1, value='合计')
    ws.cell(row=r, column=2, value=N_MEM)
    ws.cell(row=r, column=3, value=N_MEM)
    ws.cell(row=r, column=4, value=0)
    ws.cell(row=r, column=5, value='100.0%')
    r += 2
    for c, h in enumerate(['迁移统计', '人数', '占比', '说明'], 1):
        ws.cell(row=r, column=c, value=h)
    style_header(ws, r, 4)
    r += 1
    mig = [('升级', st['n_up'], '新等级高于现行'), ('降级', st['n_down'], '新等级低于现行'), ('不变', st['n_same'], '等级不变')]
    for name, n, note in mig:
        ws.cell(row=r, column=1, value=name)
        ws.cell(row=r, column=2, value=n)
        ws.cell(row=r, column=3, value=f'{n/N_MEM*100:.1f}%')
        ws.cell(row=r, column=4, value=note)
        r += 1
    r += 1
    for c, h in enumerate(['约束校验', '试算值', '阈值', '结论'], 1):
        ws.cell(row=r, column=c, value=h)
    style_header(ws, r, 4)
    r += 1
    checks = [
        ('C-01 付费占比', f"{st['paid_new']}/{N_MEM}={st['paid_ratio']*100:.1f}%", '≤70%', '通过' if st['paid_ratio'] <= PAID_MAX else '未通过'),
        ('C-02 黑卡占比', f"{st['dist_new']['黑卡']}/{N_MEM}={st['black_ratio']*100:.1f}%", '≤10%', '通过' if st['black_ratio'] <= BLACK_MAX else '未通过'),
        ('C-03 月度权益成本', f'¥{st["cost_new"]}/月(旧¥{st["cost_old"]}/月)', f'≤¥{COST_BUDGET}', '通过' if st['cost_new'] <= COST_BUDGET else '未通过'),
        ('C-04 新增升级人数', f'{st["n_up"]}人({st["n_up"]/N_MEM*100:.1f}%)', '≤18人(30%)', '通过' if st['n_up'] <= UPGRADE_MAX_N else '未通过'),
        ('C-05 降级人数占比', f'{st["n_down"]}/{N_MEM}={st["n_down"]/N_MEM*100:.1f}%', '≤25%', '通过' if st['n_down']/N_MEM <= DOWNGRADE_MAX_RATIO else '未通过'),
    ]
    for row in checks:
        for c, v in enumerate(row, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    autowidth(ws, [16, 22, 22, 12, 14])
    wrap_all(ws, min_row=2)

    ws = wb.create_sheet('迁移矩阵')
    hdr = ['现行等级\\新等级', '普通', '银卡', '金卡', '黑卡', '合计']
    for c, h in enumerate(hdr, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(hdr))
    matrix = {(o, n): 0 for o in LEVELS for n in LEVELS}
    for m in members:
        matrix[(m['lv_old'], m['lv_new'])] += 1
    r = 3
    for o in LEVELS:
        ws.cell(row=r, column=1, value=o)
        tot = 0
        for j, n in enumerate(LEVELS):
            c = matrix[(o, n)]
            tot += c
            ws.cell(row=r, column=2 + j, value=c if c else '—')
        ws.cell(row=r, column=6, value=tot)
        r += 1
    write_title(ws, 'Sheet8b 会员等级迁移矩阵（行=现行等级，列=新规则等级）', 6)
    autowidth(ws, [16, 10, 10, 10, 10, 10])
    wrap_all(ws, min_row=2)

    ws = wb.create_sheet('迁移明细')
    hdr = ['会员ID', '渠道', 'G(元)', 'O(笔)', 'A(天)', '等级(现行)', '等级(新)', '迁移', '达标W', '备注']
    for c, h in enumerate(hdr, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(hdr))
    order = {'降级': 0, '升级': 1, '不变': 2}
    r = 3
    for m in sorted(members, key=lambda x: (order[x['migrate']], x['id'])):
        Ws = m['W']
        wtxt = '；'.join(f'{lv}:{float(Ws[lv]):.3f}' for lv in Ws) if Ws else '—'
        vals = [m['id'], m['ch'], f"{m['G']:,}", m['O'], m['A'], m['lv_old'], m['lv_new'], m['migrate'], wtxt, m['note'] or '—']
        for c, v in enumerate(vals, 1):
            ws.cell(row=r, column=c, value=v)
        r += 1
    write_title(ws, f'Sheet8c 会员迁移明细（{N_MEM}名，降级/升级/不变排序）', len(hdr))
    autowidth(ws, [10, 11, 10, 8, 8, 11, 9, 8, 40, 56])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'

    save_wb(wb, os.path.join(DEL, '消费升级路径配置方案.xlsx'))


def write_stats(members, st):
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby消费升级路径配置：近12月累计消费额/订单数/活跃天数多维门槛+等级权益映射+生效时点+保级降级衔接+边界判例（60会员试算）',
        'meta': {
            'meta_hit': True,
            'ability_options_source': '参考包7705057466896207670 ability文本6个条目，去除旧后缀[6/6]后pick全选合成[6/6]',
            'ability_pick': [0, 1, 2, 3, 4, 5],
        },
        'window': {'baseline': BASE_DATE, 'window': WINDOW, 'effective': EFFECTIVE,
                   'eval_old': OLD_EVAL, 'eval_new_upgrade': 'T+1每日批(次日00:10)',
                   'eval_new_downgrade': '每年1月1日00:30自然月评估批'},
        'metrics': {
            'G': '有效消费额(元):已完成订单实付(商品+运费-优惠)-已退款;跨店合并;赠品/0元单与未完成支付不计;退货退款完成次日冲减;跨境按下单日汇率折CNY',
            'O': '有效订单数(笔):同会员×同自然日×同店铺合并计1笔;跨店同日分别计;整退不计/部分退计1笔;赠品0元单不计',
            'A': '活跃天数(天):自然日去重;登录且(浏览≥3页/加购/下单/签到/客服会话)计1天;跨店合并;售后退款不计',
        },
        'thresholds': {
            'old_single_metric_G': OLD_THR_G,
            'new_three_dim': {lv: {'G': v[0], 'O': v[1], 'A': v[2]} for lv, v in NEW_THR.items()},
        },
        'combo_rule': {
            'formula': 'W=0.50×min(G/Gt,1)+0.30×min(O/Ot,1)+0.20×min(A/At,1)',
            'weights': {'G': 0.5, 'O': 0.3, 'A': 0.2},
            'pass_threshold': 0.9,
            'gate': 'G≥该级消费门槛为AND必要条件',
            'endpoint': '含端点(≥)',
        },
        'timing': {
            'upgrade': 'T+1每日批量重算,次日生效,权益自生效日起发放',
            'preview': '会员中心预计等级实时预览不生效(SYS-04)',
            'downgrade': '每年1月1日统一评估;保级期12个月;首次降级90天权益宽限;黑卡保底24个月;降级前30天预告',
            'recover': '达标后T+1升级无冷却',
        },
        'benefit_cost': {lv: BENEFITS[lv][1] for lv in LEVELS},
        'dry_run': {
            'n_members': N_MEM,
            'dist_old': st['dist_old'], 'dist_new': st['dist_new'],
            'n_upgrade': st['n_up'], 'n_downgrade': st['n_down'], 'n_same': st['n_same'],
            'paid_new': st['paid_new'], 'paid_ratio': round(st['paid_ratio'], 4),
            'black_ratio': round(st['black_ratio'], 4),
            'cost_old_monthly': st['cost_old'], 'cost_new_monthly': st['cost_new'],
            'cost_budget': COST_BUDGET,
        },
        'constraints': {
            'C-01_paid_ratio': {'limit': '≤70%', 'actual': f"{st['paid_ratio']*100:.1f}%", 'pass': st['paid_ratio'] <= PAID_MAX},
            'C-02_black_ratio': {'limit': '≤10%', 'actual': f"{st['black_ratio']*100:.1f}%", 'pass': st['black_ratio'] <= BLACK_MAX},
            'C-03_monthly_cost': {'limit': f'≤¥{COST_BUDGET}', 'actual': f'¥{st["cost_new"]}', 'pass': st['cost_new'] <= COST_BUDGET},
            'C-04_new_upgrades': {'limit': '≤18人', 'actual': st['n_up'], 'pass': st['n_up'] <= UPGRADE_MAX_N},
            'C-05_downgrade_ratio': {'limit': '≤25%', 'actual': f'{st["n_down"]/N_MEM*100:.1f}%', 'pass': st['n_down']/N_MEM <= DOWNGRADE_MAX_RATIO},
        },
        'boundary_cases': [
            'M-0001/M-0009恰好达标：G=4,000/12,000门槛端点→含端点达标',
            'M-0002 W=0.900端点达标 vs M-0003 W=0.897不达标→普通',
            'M-0004低消费高活跃G=3,500<4,000→普通(AND硬门槛防刷)',
            'M-0005合并账户普通→黑卡跨级直升(现行=未评估快照)',
            'M-0006金卡→黑卡顶档直升',
            'M-0007/M-0008高消费低参与：金卡→银卡、黑卡→银卡降级',
            'M-0010退货¥800冲减后G=11,900<12,000→维持银卡(退货回退)',
            'M-0011窗口滑出：2024-10订单¥22,000不计入',
            'M-0012拆单合并：同日3店14笔→9笔',
            'M-0013赠品0元单3笔不计入',
            'M-0014休眠复活：11月无活跃后恢复',
            'M-0016跨店合并：三渠道G=9,800',
        ],
        'members': [{k: (str(v) if isinstance(v, Fraction) else v) for k, v in m.items()
                     if k in ('id', 'ch', 'G', 'O', 'A', 'lv_old', 'lv_new', 'migrate', 'note')} for m in members],
        'equations': {
            'W': 'W=0.50×rG+0.30×rO+0.20×rA; r=min(指标/阈值,1); W≥0.900',
            'silver_example': 'M-0002: W=0.5+0.3+0.2×(30/60)=0.900达标',
            'gold_example': 'M-0009: G=12,000端点,O=21≥20,A=155≥150→W=1.000金卡',
            'cost': f'月度权益成本=Σ等级人数×成本(3/12/30/70):旧¥{st["cost_old"]}→新¥{st["cost_new"]}',
        },
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2, default=str)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate(members, st):
    # 门槛与权重
    assert list(NEW_THR.keys()) == ['银卡', '金卡', '黑卡']
    assert W_G + W_O + W_A == 1
    assert W_PASS == Fraction(9, 10)
    assert OLD_THR_G == {'银卡': 6000, '金卡': 18000, '黑卡': 45000}
    # 手工边界案例复核
    by_id = {m['id']: m for m in members}
    assert by_id['M-0002']['lv_new'] == '银卡'      # W=0.900端点达标
    assert by_id['M-0003']['lv_new'] == '普通'      # W=0.897不达标
    assert by_id['M-0004']['lv_new'] == '普通'      # G硬门槛
    assert by_id['M-0005']['lv_new'] == '黑卡' and by_id['M-0005']['migrate'] == '升级'
    assert by_id['M-0006']['lv_new'] == '黑卡'
    assert by_id['M-0008']['lv_new'] == '银卡' and by_id['M-0008']['migrate'] == '降级'
    assert by_id['M-0009']['lv_new'] == '金卡'
    assert by_id['M-0010']['lv_new'] == '银卡'
    # 约束全过
    assert st['paid_ratio'] <= PAID_MAX, st['paid_ratio']
    assert st['black_ratio'] <= BLACK_MAX, st['black_ratio']
    assert st['cost_new'] <= COST_BUDGET, st['cost_new']
    assert st['n_up'] <= UPGRADE_MAX_N, st['n_up']
    assert st['n_down'] / N_MEM <= DOWNGRADE_MAX_RATIO, st['n_down']
    assert sum(st['dist_new'].values()) == N_MEM
    assert sum(st['dist_old'].values()) == N_MEM
    print(f"validate OK: 新分布{st['dist_new']} 迁移 up{st['n_up']}/down{st['n_down']}/same{st['n_same']} "
          f"成本¥{st['cost_old']}→¥{st['cost_new']} 付费{st['paid_ratio']*100:.1f}% 黑卡{st['black_ratio']*100:.1f}%")


def main():
    members = build_members()
    st = stats_of(members)
    validate(members, st)
    build_attachment1()
    build_attachment2(members)
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable(members, st)
    write_stats(members, st)
    print(f'done tid={TID} new_dist={st["dist_new"]} cost={st["cost_new"]}')


if __name__ == '__main__':
    main()
