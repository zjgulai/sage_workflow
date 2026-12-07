#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037534777216809 评估违规影响范围（P2 meta_hit=false）
# 场景：棉朵BloomBaby母婴跨境平台违规事件舆情扩散评估——商家M-2388「萌芽母婴专营店」
#       商品P-7741「婴儿纸尿裤日用NB-P88」虚假宣称+质量投诉引发站内外传播，
#       站内差评/问大家/投诉工单日序列 + 站外小红书/微博/黑猫/媒体量级估算，
#       传播半径分层（L1直接人群/L2二级扩散/L3监管触发）+时间衰减+应对优先级。
# 与同 s3 姊妹题 T8（7709037467139936054 商品维度波及面）差异化：本题为舆情/投诉维度。
# 全部关键数字由本脚本重算并断言：日序列合计/峰值倍数/超额/曝光去重/半径分层/衰减/监管触发。

import json
import os
import sys
from datetime import date, timedelta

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

TID = '7709037534777216809'
PROJECT = 'YQ-2025-1117'
PLATFORM = '棉朵BloomBaby母婴跨境平台'
MERCHANT_ID = 'M-2388'
MERCHANT_NAME = '萌芽母婴专营店'
PRODUCT_ID = 'P-7741'
PRODUCT_NAME = '婴儿纸尿裤日用NB-P88'

# ---------- 时间锚点 ----------
MON_START = date(2025, 11, 10)   # 监测窗起
MON_END = date(2025, 11, 25)     # 监测窗止（16天）
TRIGGER_DATE = date(2025, 11, 14)  # 首例带图差评（事件触发日）
EVENT_START = date(2025, 11, 15)   # 站内爆发期起
EVENT_END = date(2025, 11, 19)     # 站内爆发期止（5天）
INTERVENE_DATE = date(2025, 11, 20)  # 平台介入：下架涉事链接+冻结商家结算
LIST_DATE = date(2025, 9, 20)     # 商品上架日
assert MON_END - MON_START == timedelta(days=15)          # 16天监测窗
assert (EVENT_END - EVENT_START).days == 4                # 5天事件窗
assert TRIGGER_DATE < EVENT_START < INTERVENE_DATE <= MON_END

DATES = [MON_START + timedelta(days=i) for i in range(16)]
PHASE = {d: ('基线期' if d < EVENT_START else '爆发期' if d <= EVENT_END else '平台介入后衰减期') for d in DATES}

# ---------- 站内日序列（附件02） ----------
NEG = [2] * 5 + [38, 52, 61, 44, 28] + [18, 12, 9, 7, 6, 5]      # 差评（条/日）
QA = [1] * 5 + [9, 14, 18, 12, 8] + [5, 3, 2, 2, 1, 1]           # 问大家新增提问（条/日）
TK = [3] * 5 + [16, 24, 31, 26, 19] + [14, 10, 8, 6, 5, 4]       # 投诉工单（件/日）
assert len(NEG) == len(QA) == len(TK) == 16
I_BASE = slice(0, 5)      # 基线期 11-10~11-14
I_EVENT = slice(5, 10)    # 事件窗 11-15~11-19
I_POST = slice(10, 16)    # 介入后 11-20~11-25


def series_stats(vals, unit):
    """返回 dict：基线日均/峰值/峰值日/峰值倍数/事件窗合计/基线应有/超额/监测窗合计"""
    base_daily = sum(vals[I_BASE]) / 5
    assert all(v == vals[I_BASE][0] for v in vals[I_BASE]), '基线期须为恒定值'
    peak = max(vals)
    peak_date = DATES[vals.index(peak)]
    ev_sum = sum(vals[I_EVENT])
    base_expect = base_daily * 5
    return {
        'unit': unit,
        'base_daily': base_daily,
        'peak': peak,
        'peak_date': peak_date,
        'peak_ratio': peak / base_daily,
        'event_sum': ev_sum,
        'base_expect': base_expect,
        'excess': ev_sum - base_expect,
        'total': sum(vals),
    }


NEG_S = series_stats(NEG, '条')
QA_S = series_stats(QA, '条')
TK_S = series_stats(TK, '件')
INSITE_TOTAL = NEG_S['total'] + QA_S['total'] + TK_S['total']

# ---------- 站外舆情（附件03，监测窗 11-14~11-25） ----------
XHS_NOTES = 47
XHS_READS = 860_000
XHS_INTERACT = 42_000
XHS_TAG_SHARE = 31            # 「避雷/三无/起疹」标签笔记数
XHS_SAMPLES = [               # (标题, 标签, 阅读, 互动, 日期)
    ('避雷！萌芽母婴纸尿裤起疹实录', '避雷·起疹', 128_000, 8_900, '2025-11-17'),
    ('三天红屁屁，差点哭了', '避雷·维权', 96_000, 6_200, '2025-11-18'),
    ('纸尿裤避雷清单更新（附成分党分析）', '避雷·成分', 76_000, 5_100, '2025-11-19'),
    ('萌芽纸尿裤到底行不行？实测3天', '测评·质疑', 54_000, 3_800, '2025-11-18'),
    ('母婴博主测评：这款纸尿裤有问题', '测评·曝光', 41_000, 2_900, '2025-11-19'),
    ('新手妈妈必看避坑合集', '避坑·合集', 38_000, 2_400, '2025-11-20'),
    ('纸尿裤成分党分析：甲醛与荧光剂', '成分·科普', 33_000, 2_100, '2025-11-20'),
    ('维权经历分享：电商假货怎么处理', '维权·攻略', 29_000, 1_900, '2025-11-21'),
]
assert len(XHS_SAMPLES) == 8
XHS_TOP3 = sorted([s[2] for s in XHS_SAMPLES], reverse=True)[:3]
assert XHS_TOP3 == [128_000, 96_000, 76_000]

WB_TOPIC = '纸尿裤起疹维权'
WB_READS = 1_520_000
WB_DISCUSS = 8_600
WB_REPOST = 32_000
WB_COMMENT = 18_500
WB_MARKETING = 6
WB_SAMPLES = [                 # (博文摘要, 作者类型, 互动量, 日期)
    ('纸尿裤三天就把宝宝屁股烂了？', '营销号', 52_000, '2025-11-17'),
    ('萌芽母婴纸尿裤避雷实测', '母婴博主', 38_000, '2025-11-18'),
    ('求证：这款纸尿裤有问题吗', '普通用户', 24_000, '2025-11-18'),
    ('妈妈们注意这款纸尿裤', '母婴博主', 19_000, '2025-11-19'),
    ('维权攻略：电商假货怎么处理', '法律博主', 15_000, '2025-11-20'),
]

HEIMAO_TOTAL = 23
HEIMAO_DAILY = {'2025-11-18': 2, '2025-11-19': 5, '2025-11-20': 7,
                '2025-11-21': 6, '2025-11-22': 3}
assert sum(HEIMAO_DAILY.values()) == HEIMAO_TOTAL
HEIMAO_SAMPLES = [              # (编号, 日期, 投诉对象, 诉求摘要, 状态, 用户标识)
    ('HT-2025-1188', '2025-11-18', f'{MERCHANT_NAME}/{PRODUCT_NAME}', '宣称0甲醛与实物不符，要求退一赔三', '处理中', '用户A-****'),
    ('HT-2025-1192', '2025-11-19', f'{MERCHANT_NAME}/{PRODUCT_NAME}', '宝宝使用后起红疹，疑似质量问题', '处理中', '用户A-****'),
    ('HT-2025-1201', '2025-11-19', f'{MERCHANT_NAME}/{PRODUCT_NAME}', '无中文标签与检测报告，疑似三无', '已回复', '用户B-****'),
    ('HT-2025-1207', '2025-11-20', f'{MERCHANT_NAME}/{PRODUCT_NAME}', '「医用级护臀」宣称无资质支撑', '处理中', '用户C-****'),
    ('HT-2025-1215', '2025-11-20', f'{MERCHANT_NAME}', '商家客服推诿，要求平台介入', '已回复', '用户D-****'),
    ('HT-2025-1223', '2025-11-21', f'{MERCHANT_NAME}/{PRODUCT_NAME}', '同批次纸尿裤多人反馈起疹', '处理中', '用户E-****'),
    ('HT-2025-1231', '2025-11-21', f'{MERCHANT_NAME}/{PRODUCT_NAME}', '退款被拒，要求48小时处理', '处理中', '用户F-****'),
    ('HT-2025-1240', '2025-11-22', f'{MERCHANT_NAME}/{PRODUCT_NAME}', '详情页宣称与实物成分不符', '已结案', '用户G-****'),
]
assert len(HEIMAO_SAMPLES) == 8
# J2 判例：HT-1188 与 HT-1192 同一用户「用户A-****」重复投诉同一问题，仍按件计
assert HEIMAO_SAMPLES[0][5] == HEIMAO_SAMPLES[1][5] == '用户A-****'

MEDIA_SELF = [                    # (媒体/账号, 类型, 标题, 阅读, 日期)
    ('母婴周刊（公众号）', '行业自媒体', '突发：某平台纸尿裤商家被指虚假宣传与质量投诉集中', 18_000, '2025-11-20'),
    ('消费参考（自媒体号）', '消费自媒体', '双11期间母婴品类投诉上升，纸尿裤类目被点名', 13_000, '2025-11-21'),
]
MEDIA_AUTH = 0                     # 权威媒体（央媒/省级党媒/行业权威）报道数

EXPOSURE_TOTAL = XHS_READS + WB_READS + sum(m[3] for m in MEDIA_SELF)
DEDUP_COEF = 0.28                  # 跨平台母婴内容重合度去重系数（附件04 RE-06）
UNIQUE_REACH = round(EXPOSURE_TOTAL * DEDUP_COEF)   # =675,080（取整）
assert EXPOSURE_TOTAL == 2_411_000 and UNIQUE_REACH == 675_080

# ---------- 商品与人群口径（附件01/05） ----------
ORDERS = 3_842
BUYERS = 3_691
GMV = 486_300
AOV = GMV / ORDERS                  # ≈126.57
UV = 218_500
FAV = 12_400
CART = 8_930
QA_VIEWS = 45_000
UNPURCHASED_UV = UV - BUYERS        # 214,809（口径：每买家按1个UV近似）
RET_APPLIED = 412
RET_REFUNDED = 387
REFUND_AMT = 51_860
RET_RATE = RET_APPLIED / ORDERS     # ≈10.72%
IN_TRANSIT = 28
IN_TRANSIT_GMV = 3_540
L2_INSITE = UNPURCHASED_UV + FAV + QA_VIEWS   # 272,209 人次
L2_TOTAL = L2_INSITE + UNIQUE_REACH           # 947,289
SAME_SUPPLIER_LINKS = 17
SAME_SKU_LINKS = 3

SALE_DAYS = (date(2025, 11, 19) - LIST_DATE).days + 1   # 销售窗口9-20~11-19=61天
assert SALE_DAYS == 61
assert (date(2025, 11, 20) - LIST_DATE).days == 61      # 在架天数（至下架日）

# ---------- 时间衰减（附件04 RE-03） ----------
PEAK_VAL = NEG_S['peak']                       # 61
HALF = PEAK_VAL / 2                            # 30.5
peak_idx = NEG.index(PEAK_VAL)
half_life_days = None
for i in range(peak_idx + 1, len(NEG)):
    if NEG[i] < HALF:
        half_life_days = (DATES[i] - DATES[peak_idx]).days
        break
assert half_life_days == 2, half_life_days     # 11-17→11-19降至28<30.5
DECAY_COEF = 0.75                              # 介入日后日衰减系数（RE-03）
H_MEDIATE = NEG[I_POST][0]                     # 11-20实测18
# 模型预测：H(t)=18×0.75^(t−11-20)，外推覆盖介入日后11天（含监测窗外）
def predict(day_offset):
    return H_MEDIATE * (DECAY_COEF ** day_offset)
PRED_DATES = [INTERVENE_DATE + timedelta(days=i) for i in range(11)]
PRED = {d: predict((d - INTERVENE_DATE).days) for d in PRED_DATES}
# 回归基线：连续2日预测≤基线日均2条 → 找首个满足日（可超出监测窗）
BASELINE_DAILY = NEG_S['base_daily']           # 2.0
regress_date = None
for i in range(len(PRED_DATES) - 1):
    d, nxt = PRED_DATES[i], PRED_DATES[i + 1]
    if d <= INTERVENE_DATE:
        continue
    if PRED[d] <= BASELINE_DAILY and PRED[nxt] <= BASELINE_DAILY:
        regress_date = d
        break
assert regress_date == date(2025, 11, 28), regress_date
# 实测 vs 模型偏差（11-25）
act_1125 = NEG[-1]
pred_1125 = PRED[date(2025, 11, 25)]
dev_1125 = abs(act_1125 - pred_1125) / pred_1125
assert dev_1125 < 0.30, dev_1125               # ≈17%

# ---------- 监管触发（附件04 RE-04） ----------
TRIG_HEIMAO = HEIMAO_TOTAL >= 20               # 23≥20 → 触发
TRIG_MEDIA = MEDIA_AUTH >= 1                   # 0<1 → 未触发
TRIG_REACH = UNIQUE_REACH >= 500_000           # 675,080≥50万 → 触发
TRIG_COUNT = sum([TRIG_HEIMAO, TRIG_MEDIA, TRIG_REACH])
RISK_LEVEL = '高风险' if TRIG_COUNT >= 2 else ('中风险' if TRIG_COUNT == 1 else '低风险')
assert TRIG_COUNT == 2 and RISK_LEVEL == '高风险'

# ---------- 复算断言 ----------
def validate():
    assert NEG_S['total'] == 290 and QA_S['total'] == 80 and TK_S['total'] == 178
    assert INSITE_TOTAL == 548
    assert abs(NEG_S['peak_ratio'] - 30.5) < 1e-9 and abs(QA_S['peak_ratio'] - 18) < 1e-9
    assert abs(TK_S['peak_ratio'] - 31 / 3) < 1e-9
    assert NEG_S['excess'] == 213 and QA_S['excess'] == 56 and TK_S['excess'] == 101
    assert abs(AOV - 126.57) < 0.01
    assert abs(RET_RATE - 0.1072) < 0.001
    assert UNPURCHASED_UV == 214_809 and L2_INSITE == 272_209 and L2_TOTAL == 947_289
    assert abs(UNIQUE_REACH - 675_080) < 1e-6
    assert half_life_days == 2 and regress_date == date(2025, 11, 28)
    assert TRIG_COUNT == 2 and RISK_LEVEL == '高风险'
    print(f'validate OK: 站内={INSITE_TOTAL} 差评{NEG_S["total"]}/问大家{QA_S["total"]}/工单{TK_S["total"]} '
          f'峰值倍数={NEG_S["peak_ratio"]:.1f}× 站外触达={UNIQUE_REACH:,.0f} '
          f'L1={BUYERS:,} L2={L2_TOTAL:,.0f} 半衰期={half_life_days}天 回归={regress_date} 触发={TRIG_COUNT}项→{RISK_LEVEL}')
    return True


# ================= xlsx 构建 =================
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


def fmt(v):
    if isinstance(v, float):
        return f'{v:,.2f}'.rstrip('0').rstrip('.') if abs(v) >= 100 else f'{v:.4f}'.rstrip('0').rstrip('.')
    return f'{v:,}'


def dstr(d):
    return d.isoformat()


def build_attachment1():
    wb, ws = new_book()
    ws.title = '事件概况'
    rows = [
        ('事件编号', PROJECT, '舆情事件台账编号'),
        ('事件类型', '质量争议+虚假宣传', '详情页「0甲醛添加」「医用级护臀」宣称无检测报告支撑+多起「起疹」质量投诉'),
        ('平台', PLATFORM, '棉朵BloomBaby母婴跨境平台（自营+第三方商家混合）'),
        ('商家', f'{MERCHANT_ID} {MERCHANT_NAME}', '第三方入驻商家，母婴纸尿裤类目'),
        ('商品', f'{PRODUCT_ID} {PRODUCT_NAME}', '商家自有货号，非平台自营SKU族'),
        ('类目', '母婴用品/纸尿裤', '高客诉敏感类目'),
        ('触发日', dstr(TRIGGER_DATE), '首例带图差评「宝宝连用3天起红疹」发布'),
        ('爆发期', f'{dstr(EVENT_START)}~{dstr(EVENT_END)}', '站内差评/问大家/工单集中爆发（5天）'),
        ('平台介入日', dstr(INTERVENE_DATE), '下架涉事链接P-7741+冻结商家结算'),
        ('监测截止', dstr(MON_END), '站内外传播监测窗口结束'),
        ('当前状态', '处置中', '商品已下架、商家已冻结，舆情处于衰减期'),
        ('违规宣称', '「0甲醛添加」「医用级护臀」', '详情页宣称无检测报告与资质支撑，属虚假宣传争议'),
        ('质量争议', '「连用3天起红疹」集中投诉', '多名消费者反馈使用后皮肤红疹，待检测核验'),
    ]
    write_table(ws, f'棉朵BloomBaby · {PROJECT} · 附件01 违规事件概况（{PLATFORM}）',
                ['项目', '内容', '说明'], rows, [16, 50, 60])
    ws = wb.create_sheet('商品销售基数')
    rows = [
        ('上架日', dstr(LIST_DATE), '商品首次上架'),
        ('销售窗口', f'{dstr(LIST_DATE)}~{dstr(date(2025, 11, 19))}', f'共{SALE_DAYS}天（下架日前一日止）'),
        ('在架天数', f'{SALE_DAYS}天', '上架至下架日2025-11-20'),
        ('累计订单', f'{ORDERS:,}单', '销售窗口内累计支付订单'),
        ('累计购买人数', f'{BUYERS:,}人', '去重口径'),
        ('累计GMV', f'¥{GMV:,}', '销售窗口内累计成交额'),
        ('客单价', f'¥{AOV:,.2f}', f'GMV{GMV:,}÷订单{ORDERS:,}'),
        ('详情页UV', f'{UV:,}', '销售窗口内累计详情页浏览人次'),
        ('收藏人数', f'{FAV:,}', '累计收藏（去重）'),
        ('加购人数', f'{CART:,}', '累计加购（去重）'),
        ('问大家累计浏览', f'{QA_VIEWS:,}', '该商品问大家累计浏览人次'),
        ('差评基线', '2条/日', '事件前5日（11-10~11-14）日均差评量'),
    ]
    write_table(ws, '商品销售与流量基数（截至下架前）',
                ['指标', '数值', '口径说明'], rows, [18, 16, 60])
    ws = wb.create_sheet('退款退货与在途')
    rows = [
        ('退货申请', f'{RET_APPLIED}单', '事件发酵后集中申请'),
        ('已退款', f'{RET_REFUNDED}单', '已完成退款'),
        ('退款金额', f'¥{REFUND_AMT:,}', '已退金额口径'),
        ('退货率', f'{RET_RATE:.2%}', f'退货申请{RET_APPLIED}÷累计订单{ORDERS:,}'),
        ('在途订单', f'{IN_TRANSIT}单', '已付款未发货，待拦截'),
        ('在途GMV', f'¥{IN_TRANSIT_GMV:,}', '在途订单金额'),
    ]
    write_table(ws, '退款退货与在途订单口径', ['指标', '数值', '口径说明'], rows, [18, 16, 60])
    ws = wb.create_sheet('商品关联边界')
    rows = [
        ('同供应商在售链接', f'{SAME_SUPPLIER_LINKS}条', '同一供货商在平台其他在售链接'),
        ('同款链接', f'{SAME_SKU_LINKS}条', '同款货号其他在售链接'),
        ('边界声明', '商品维度波及面由专项评估覆盖', '本报告为舆情/投诉维度评估，不展开同款/同供应商/同类目商品的下架与整改清单；关联数量仅作事实引用'),
        ('同类目在售商品', '约1,240条', '纸尿裤类目全平台在售商品量级（背景参考，不展开）'),
    ]
    write_table(ws, '商品维度关联边界（不展开处置）', ['项目', '数值/结论', '说明'], rows, [22, 40, 70])
    save_wb(wb, os.path.join(ATT, '附件01_违规事件与商品基础信息.xlsx'))


def build_attachment2():
    wb, ws = new_book()
    ws.title = '差评分日序列'
    rows = [(dstr(d), PHASE[d], v, '峰值日' if v == NEG_S['peak'] else '') for d, v in zip(DATES, NEG)]
    write_table(ws, f'棉朵BloomBaby · {PROJECT} · 附件02 站内传播数据（差评日序列 11-10~11-25）',
                ['日期', '时段', '差评分值(条/日)', '备注'], rows, [12, 18, 16, 12])
    ws = wb.create_sheet('问大家日序列')
    rows = [(dstr(d), PHASE[d], v, '峰值日' if v == QA_S['peak'] else '') for d, v in zip(DATES, QA)]
    write_table(ws, '问大家新增提问日序列（条/日）', ['日期', '时段', '新增提问数(条/日)', '备注'], rows, [12, 18, 18, 12])
    ws = wb.create_sheet('投诉工单日序列')
    rows = [(dstr(d), PHASE[d], v, '峰值日' if v == TK_S['peak'] else '') for d, v in zip(DATES, TK)]
    write_table(ws, '投诉相关工单日序列（件/日，与该商品质量/宣称相关的投诉类工单）',
                ['日期', '时段', '投诉工单数(件/日)', '备注'], rows, [12, 18, 18, 12])
    ws = wb.create_sheet('站内汇总')
    rows = []
    for name, s in [('差评', NEG_S), ('问大家新增提问', QA_S), ('投诉工单', TK_S)]:
        rows.append((name, f"{s['base_daily']:g}{s['unit']}/日",
                     f"{s['peak']}{s['unit']}（{dstr(s['peak_date'])}）",
                     f"{s['peak_ratio']:.1f}×",
                     f"{s['event_sum']:,}", f"{s['base_expect']:g}",
                     f"{s['excess']:,.0f}", f"{s['total']:,}"))
    rows.append(('站内互动合计', '—', '—', '—', '—', '—', '—', f'{INSITE_TOTAL:,}'))
    write_table(ws, '站内传播量化汇总（基线期11-10~11-14 / 事件窗11-15~11-19 / 监测窗11-10~11-25）',
                ['指标', '基线日均', '峰值（日期）', '峰值倍数', '事件窗合计', '基线应有', '超额量', '监测窗合计'],
                rows, [16, 14, 20, 10, 12, 10, 10, 12])
    save_wb(wb, os.path.join(ATT, '附件02_站内传播数据.xlsx'))


def build_attachment3():
    wb, ws = new_book()
    ws.title = '小红书'
    rows = [('汇总', f'笔记{XHS_NOTES}篇（「避雷/三无/起疹」标签{XHS_TAG_SHARE}篇）',
             f'总阅读{XHS_READS:,}、总互动{XHS_INTERACT:,}', '监测窗11-14~11-25')]
    for t in XHS_SAMPLES:
        rows.append((t[4], t[0], f'标签：{t[1]}', f'阅读{t[2]:,} / 互动{t[3]:,}', '样本'))
    rows.append(('说明', f'其余{XHS_NOTES - len(XHS_SAMPLES)}篇长尾笔记合计阅读约{XHS_READS - sum(s[2] for s in XHS_SAMPLES):,}',
                 'TOP8样本阅读占总阅读57.6%', '长尾分布'))
    write_table(ws, f'棉朵BloomBaby · {PROJECT} · 附件03 站外舆情监测（小红书）',
                ['日期/口径', '内容', '量级', '备注'], rows, [12, 44, 30, 14])
    ws = wb.create_sheet('微博')
    rows = [
        ('汇总', f'话题#{WB_TOPIC}#', f'阅读{WB_READS:,}、讨论{WB_DISCUSS:,}、转发{WB_REPOST:,}、评论{WB_COMMENT:,}',
         f'涉及营销号{WB_MARKETING}个'),
    ]
    for s in WB_SAMPLES:
        rows.append((s[3], s[0], f'作者类型：{s[1]}', f'互动量{s[2]:,}', '相关热门博文样本（含话题外）'))
    write_table(ws, '微博话题与相关热门博文', ['日期/口径', '内容', '量级/类型', '互动/备注'], rows, [12, 40, 40, 20])
    ws = wb.create_sheet('黑猫投诉')
    rows = [(d, f'{n}件', '集中投诉期') for d, n in HEIMAO_DAILY.items()]
    rows.append(('合计', f'{HEIMAO_TOTAL}件', '11-18~11-22分布2/5/7/6/3'))
    write_table(ws, '黑猫投诉平台日分布（件）', ['日期', '投诉量', '备注'], rows, [14, 14, 40])
    ws = wb.create_sheet('黑猫投诉样本')
    rows = [(c[0], c[1], c[2], c[3], c[4], c[5]) for c in HEIMAO_SAMPLES]
    write_table(ws, '黑猫投诉样本（8/23件，用户标识脱敏）',
                ['编号', '日期', '投诉对象', '诉求摘要', '状态', '用户标识'], rows, [14, 12, 34, 40, 10, 12])
    ws = wb.create_sheet('媒体报道')
    rows = [(m[4], m[0], m[1], m[2], f'阅读{m[3]:,}') for m in MEDIA_SELF]
    rows.append(('—', '权威媒体（央媒/省级党媒/行业权威）', '—', '0篇', '未检出'))
    write_table(ws, '媒体报道监测（自媒体+权威媒体分列）',
                ['日期', '媒体/账号', '类型', '标题', '阅读量'], rows, [12, 22, 14, 52, 12])
    ws = wb.create_sheet('站外汇总与去重')
    rows = [
        ('小红书曝光', f'{XHS_READS:,}次', f'{XHS_NOTES}篇笔记阅读合计'),
        ('微博曝光', f'{WB_READS:,}次', f'话题#{WB_TOPIC}#阅读合计'),
        ('自媒体曝光', f'{sum(m[3] for m in MEDIA_SELF):,}次', f'{len(MEDIA_SELF)}篇文章阅读合计'),
        ('曝光合计', f'{EXPOSURE_TOTAL:,}次', '小红书+微博+自媒体（黑猫投诉件数不计曝光）'),
        ('去重系数', f'{DEDUP_COEF}', 'RE-06声明：跨平台母婴内容重合度经验系数'),
        ('唯一触达估算', f'{UNIQUE_REACH:,.0f}人（约{UNIQUE_REACH / 1e4:,.1f}万）',
         f'曝光合计{EXPOSURE_TOTAL:,}×{DEDUP_COEF}={UNIQUE_REACH:,.0f}，为估算值非精确统计'),
        ('黑猫投诉', f'{HEIMAO_TOTAL}件', '按件计（含同一用户重复投诉，见附件05 J2）'),
        ('权威媒体', f'{MEDIA_AUTH}篇', '舆论升级判定输入'),
    ]
    write_table(ws, '站外传播汇总与去重触达估算（监测窗11-14~11-25）',
                ['平台/口径', '数值', '说明'], rows, [20, 24, 70])
    save_wb(wb, os.path.join(ATT, '附件03_站外舆情监测数据.xlsx'))


def build_attachment4():
    wb, ws = new_book()
    ws.title = '评估规则RE01-06'
    rows = [
        ('RE-01', '舆情热度分级',
         '紧急=站内峰值倍数≥30×且站外唯一触达≥100万；高=峰值倍数≥10×或触达≥50万或黑猫≥20件；中=峰值倍数≥5×或触达≥10万；低=其余。',
         '本案峰值30.5×、触达67.5万、黑猫23件→满足「高」不满足「紧急」（触达<100万）→热度等级=高'),
        ('RE-02', '传播半径分层',
         'L1直接受影响人群=已购买去重人数（含订单/GMV/退货/在途）；L2二级扩散=站内未购买UV+收藏+问大家浏览（人次口径）+站外唯一触达（人数）；L3监管触发=触发项计数（不写人数规模）。',
         '三层口径不得混用：L1人数/L2人次量级/L3计数'),
        ('RE-03', '时间衰减判定',
         '半衰期=峰值日至差评分首次降至峰值50%以下的天数（实测法）；回归基线=连续2日模型预测≤基线日均；衰减模型H(t)=介入日实测×0.75^(t−介入日)；实测与模型偏差>30%须复核。',
         '本案半衰期2天；预测回归基线2025-11-28'),
        ('RE-04', '监管触发阈值',
         '①黑猫投诉≥20件/单事件→市监风险预警；②权威媒体报道≥1篇→舆论升级；③站外唯一触达≥500,000→全网舆情预警。触发项数0=低/1=中/≥2=高。',
         '本案触发①③共2项→高风险，启动24h应急+监管沟通预案'),
        ('RE-05', '应对优先级',
         'P0=24h内（下架冻结/投诉逐条回复/话术质检/监测日报/在途拦截）；P1=72h内（关联排查/退货绿色通道/监管沟通预案）；P2=7天内（宣称整改/扣罚评估/复盘报告/准入加严）。高风险事件P0不得缺时限。',
         '优先级与风险等级联动'),
        ('RE-06', '统计口径',
         '差评=商品链接维度1-2星评价增量；人数/人次/件数严格区分；站外唯一触达=曝光合计×0.28（跨平台母婴内容重合度去重系数，估算值）；黑猫投诉按件计（含同一用户重复）。',
         '所有引用数字须标注估算或精确口径'),
    ]
    write_table(ws, f'棉朵BloomBaby · {PROJECT} · 附件04 舆情分级与传播半径评估规则（RE-01~06）',
                ['规则编号', '规则名', '阈值/判定口径', '本案适用说明'], rows, [10, 18, 80, 50])
    ws = wb.create_sheet('口径与边界')
    rows = [
        ('监测窗', f'{dstr(MON_START)}~{dstr(MON_END)}', '站内外信号统一统计窗口'),
        ('基线期', f'{dstr(MON_START)}~{dstr(date(2025, 11, 14))}', '事件前5日，日序列为恒定基线值'),
        ('事件窗', f'{dstr(EVENT_START)}~{dstr(EVENT_END)}', '站内爆发期5日，用于超额量计算'),
        ('平台介入日', dstr(INTERVENE_DATE), '下架+冻结结算，衰减模型起点'),
        ('人数vs人次vs件数', 'L1=去重人数；L2=人次量级估算；投诉/工单=件数', '三类单位不得混算'),
        ('站外触达', '曝光合计×0.28', '估算值，引用须标注「约」'),
        ('黑猫投诉', '按件计', '同一用户重复投诉仍计件（见附件05 J2）'),
    ]
    write_table(ws, '评估口径与时间分段说明', ['口径项', '数值/定义', '说明'], rows, [20, 40, 70])
    save_wb(wb, os.path.join(ATT, '附件04_舆情分级与传播半径评估规则.xlsx'))


def build_attachment5():
    wb, ws = new_book()
    ws.title = '购买与订单'
    rows = [
        ('累计订单', f'{ORDERS:,}单', '销售窗口2025-09-20~11-19'),
        ('累计购买人数', f'{BUYERS:,}人', '去重口径=L1直接受影响人群'),
        ('累计GMV', f'¥{GMV:,}', '券后实付口径'),
        ('客单价', f'¥{AOV:,.2f}', f'{GMV:,}÷{ORDERS:,}'),
        ('在途订单', f'{IN_TRANSIT}单（¥{IN_TRANSIT_GMV:,}）', '已付款未发货，P0拦截项，不计入已售'),
        ('退货申请', f'{RET_APPLIED}单（{RET_RATE:.2%}）', f'{RET_APPLIED}÷{ORDERS:,}'),
    ]
    write_table(ws, f'棉朵BloomBaby · {PROJECT} · 附件05 受影响人群与订单口径（购买与订单）',
                ['指标', '数值', '口径说明'], rows, [18, 24, 60])
    ws = wb.create_sheet('浏览互动')
    rows = [
        ('详情页UV', f'{UV:,}人次', '销售窗口累计'),
        ('未购买浏览UV', f'{UNPURCHASED_UV:,}人次', f'总UV{UV:,}−购买人数{BUYERS:,}（每买家按1UV近似）'),
        ('收藏人数', f'{FAV:,}人', '累计收藏去重'),
        ('加购人数', f'{CART:,}人', '累计加购去重（与UV口径重叠，不重复计入L2）'),
        ('问大家累计浏览', f'{QA_VIEWS:,}人次', '该商品问大家累计浏览'),
        ('L2站内合计', f'{L2_INSITE:,}人次', '未购买UV+收藏+问大家浏览（人次口径量级估算）'),
    ]
    write_table(ws, '浏览与互动口径（L2站内分量）', ['指标', '数值', '口径说明'], rows, [20, 20, 66])
    ws = wb.create_sheet('人群分层口径')
    rows = [
        ('L1 直接受影响人群', f'{BUYERS:,}人', '已购买去重人数；含订单3,842单/GMV¥486,300/退货412单（10.72%）/在途28单'),
        ('L2 站内二级扩散', f'{L2_INSITE:,}人次', '未购买UV214,809+收藏12,400+问大家浏览45,000；人次口径量级估算'),
        ('L2 站外二级扩散', f'{UNIQUE_REACH:,.0f}人', '曝光合计241.1万×去重系数0.28=675,080，估算值'),
        ('L2 合计', f'{L2_TOTAL:,}（约{L2_TOTAL / 1e4:,.1f}万）', '站内人次+站外人数，量级估算'),
        ('L3 监管触发', '触发项计数', '黑猫23件/权威媒体0篇/触达67.5万→2项触发=高风险；不写人数规模'),
    ]
    write_table(ws, '传播半径分层口径映射（RE-02）', ['层级', '数值', '口径说明'], rows, [22, 22, 70])
    ws = wb.create_sheet('边界判例')
    rows = [
        ('J1', '问大家浏览45,000与详情页UV人群重叠', 'L2按人次口径合计不去重，声明为量级估算而非精确人数'),
        ('J2', '黑猫23件中HT-1188与HT-1192为同一用户「用户A-****」重复投诉同一问题', '投诉量按件计（含重复件），不按去重人数'),
        ('J3', '在途订单28单已付款未发货', '不计入已售GMV与L1口径，但列入P0拦截清单'),
        ('J4', '站外唯一触达675,080=曝光241.1万×0.28', '为估算值非精确统计，报告引用须标注「约」'),
        ('J5', '差评含平台删评可能（不当差评被删除）', '实测290条为下限估计，报告注明可能低估'),
    ]
    write_table(ws, '边界判例库（J1~J5，评估口径风险点）', ['判例', '边界事实', '处置口径'], rows, [8, 50, 60])
    save_wb(wb, os.path.join(ATT, '附件05_受影响人群与订单口径.xlsx'))


def build_deliverable():
    wb, ws = new_book()
    ws.title = '项目概况与结论'
    rows = [
        ('项目', f'{PROJECT} · 违规事件舆情扩散评估', f'{PLATFORM}内容治理团队 · 监测窗{dstr(MON_START)}~{dstr(MON_END)}'),
        ('事件', f'{MERCHANT_ID} {MERCHANT_NAME} · {PRODUCT_ID} {PRODUCT_NAME}', '虚假宣称（0甲醛/医用级无支撑）+质量投诉（起疹）争议'),
        ('核心结论-站内', f'互动合计{INSITE_TOTAL}条/件；差评峰值{NEG_S["peak"]}条/日（{NEG_S["peak_ratio"]:.1f}×基线）', '差评290/问大家80/工单178'),
        ('核心结论-站外', f'曝光{EXPOSURE_TOTAL:,}次，唯一触达约{UNIQUE_REACH / 1e4:,.1f}万', '黑猫23件/权威媒体0篇'),
        ('核心结论-半径', f'L1={BUYERS:,}人 / L2≈{L2_TOTAL / 1e4:,.1f}万 / L3双触发{RISK_LEVEL}', '见传播半径分层表'),
        ('核心结论-衰减', f'半衰期{half_life_days}天，预计{dstr(regress_date)}回归基线', 'r=0.75模型，实测偏差<30%'),
        ('核心结论-风险', f'{RISK_LEVEL}（触发{TRIG_COUNT}项）', '黑猫≥20件+触达≥50万双触发，未触发媒体项'),
        ('应对', 'P0(24h)/P1(72h)/P2(7天）三级行动', '详见应对优先级表'),
    ]
    write_table(ws, f'棉朵BloomBaby · {PROJECT} · 违规事件舆情扩散评估报告',
                ['项目', '内容', '说明'], rows, [16, 56, 50])
    ws = wb.create_sheet('事件时间线')
    rows = [
        (dstr(LIST_DATE), '商品上架', f'{PRODUCT_ID} {PRODUCT_NAME} 首次上架'),
        (dstr(TRIGGER_DATE), '事件触发', '差评区出现首例带图投诉「宝宝连用3天起红疹」'),
        (dstr(EVENT_START), '站内爆发起', f'差评{NEG[5]}条/日起逐日攀升，问大家与投诉工单同步上升'),
        (dstr(date(2025, 11, 17)), '峰值日', f'差评{NEG_S["peak"]}条、问大家{QA_S["peak"]}条、工单{TK_S["peak"]}件同日达峰'),
        (dstr(date(2025, 11, 18)), '站外发酵起', '小红书避雷笔记与黑猫投诉集中出现，微博话题随后跟进'),
        (dstr(INTERVENE_DATE), '平台介入', '下架涉事链接P-7741+冻结商家M-2388结算'),
        (dstr(MON_END), '监测截止', '站内外传播监测窗口结束，差评降至5条/日'),
    ]
    write_table(ws, '事件时间线（事实基座）', ['日期', '节点', '说明'], rows, [14, 18, 70])
    ws = wb.create_sheet('站内传播量化')
    rows = []
    for name, s in [('差评', NEG_S), ('问大家新增提问', QA_S), ('投诉工单', TK_S)]:
        rows.append((name, f"{s['base_daily']:g}{s['unit']}/日", f"{s['peak']}{s['unit']}（{dstr(s['peak_date'])}）",
                     f"{s['peak_ratio']:.1f}×", f"{s['event_sum']:,}", f"{s['base_expect']:g}",
                     f"{s['excess']:,.0f}", f"{s['total']:,}"))
    rows.append(('站内互动合计', '—', '—', '—', '—', '—', '—', f'{INSITE_TOTAL:,}'))
    write_table(ws, '站内传播量化（差评/问大家/投诉工单分指标）',
                ['指标', '基线日均', '峰值（日期）', '峰值倍数', '事件窗合计', '基线应有', '超额量', '监测窗合计'],
                rows, [16, 14, 20, 10, 12, 10, 10, 12])
    ws = wb.create_sheet('站外传播量化')
    rows = [
        ('小红书', f'{XHS_NOTES}篇笔记', f'阅读{XHS_READS:,} / 互动{XHS_INTERACT:,}', 'TOP3阅读12.8万/9.6万/7.6万'),
        ('微博', f'话题#{WB_TOPIC}#', f'阅读{WB_READS:,} / 讨论{WB_DISCUSS:,} / 转发{WB_REPOST:,} / 评论{WB_COMMENT:,}', f'营销号{WB_MARKETING}个'),
        ('黑猫投诉', f'{HEIMAO_TOTAL}件', '11-18~22分布2/5/7/6/3件', '按件计（含重复件）'),
        ('媒体', f'自媒体{len(MEDIA_SELF)}篇 / 权威媒体{MEDIA_AUTH}篇', f'自媒体阅读{sum(m[3] for m in MEDIA_SELF):,}', '权威媒体未检出'),
        ('曝光合计', f'{EXPOSURE_TOTAL:,}次', '小红书+微博+自媒体', '黑猫件数不计曝光'),
        ('去重系数', f'{DEDUP_COEF}', 'RE-06跨平台母婴内容重合度经验系数', '估算口径'),
        ('唯一触达', f'{UNIQUE_REACH:,.0f}人（约{UNIQUE_REACH / 1e4:,.1f}万）', f'{EXPOSURE_TOTAL:,}×{DEDUP_COEF}', '估算值非精确统计'),
    ]
    write_table(ws, '站外传播量化与去重触达估算', ['平台', '量级', '明细', '备注'], rows, [14, 30, 50, 24])
    ws = wb.create_sheet('传播半径分层')
    rows = [
        ('L1 直接受影响人群', f'{BUYERS:,}人', f'订单{ORDERS:,}单/GMV¥{GMV:,}/客单¥{AOV:,.2f}；退货{RET_APPLIED}单（{RET_RATE:.2%}）/在途{IN_TRANSIT}单', '已购买去重人数'),
        ('L2 站内二级扩散', f'{L2_INSITE:,}人次', f'未购买UV{UNPURCHASED_UV:,}+收藏{FAV:,}+问大家浏览{QA_VIEWS:,}', '人次口径量级估算'),
        ('L2 站外二级扩散', f'{UNIQUE_REACH:,.0f}人', f'曝光{EXPOSURE_TOTAL:,}×{DEDUP_COEF}', '估算值'),
        ('L2 合计', f'{L2_TOTAL:,}（约{L2_TOTAL / 1e4:,.1f}万）', '站内人次+站外人数', '量级估算'),
        ('L3 监管触发风险', f'触发{TRIG_COUNT}项→{RISK_LEVEL}', '黑猫23件≥20/权威媒体0<1/触达67.5万≥50万', '触发项计数，不写人数'),
    ]
    write_table(ws, '传播半径三层分层（RE-02口径）', ['层级', '规模', '构成/明细', '口径'], rows, [20, 26, 66, 22])
    ws = wb.create_sheet('时间衰减与预测')
    rows = [(dstr(d), PHASE[d], v, '峰值日' if v == PEAK_VAL else '') for d, v in zip(DATES, NEG)]
    write_table(ws, '差评分日序列与衰减判定（实测16日）', ['日期', '时段', '差评分值(条/日)', '备注'], rows, [12, 18, 16, 12])
    ws = wb.create_sheet('衰减模型与回归预测')
    rows = [
        ('峰值', f'{PEAK_VAL}条（{dstr(DATES[peak_idx])}）', '差评日序列峰值'),
        ('峰值50%阈值', f'{HALF:g}条', f'{PEAK_VAL}÷2'),
        ('实测半衰期', f'{half_life_days}天', f'{dstr(DATES[peak_idx])}→首次<{HALF:g}条为{dstr(DATES[peak_idx + half_life_days])}（{NEG[peak_idx + half_life_days]}条）'),
        ('介入日实测', f'{H_MEDIATE}条（{dstr(INTERVENE_DATE)}）', '衰减模型起点'),
        ('衰减系数', f'r={DECAY_COEF}', 'RE-03声明：平台介入后日衰减系数'),
        ('模型预测', f'11-26≈{predict(6):.1f}条 / 11-27≈{predict(7):.1f}条 / 11-28≈{predict(8):.1f}条', 'H(t)=18×0.75^(t−11-20)'),
        ('回归基线', f'预计{dstr(regress_date)}', '连续2日预测≤基线2条/日'),
        ('实测校验', f'11-25实测{act_1125}条 vs 模型{pred_1125:.1f}条，偏差{dev_1125:.1%}<30%', '判定为正常衰减'),
    ]
    write_table(ws, '时间衰减判定与回归基线预测（RE-03）', ['指标', '数值', '说明'], rows, [18, 50, 60])
    ws = wb.create_sheet('监管触发风险')
    rows = [
        ('阈值① 黑猫投诉', f'{HEIMAO_TOTAL}件 ≥ 20件', '触发→市监风险预警'),
        ('阈值② 权威媒体', f'{MEDIA_AUTH}篇 < 1篇', '未触发→舆论升级'),
        ('阈值③ 站外唯一触达', f'{UNIQUE_REACH:,.0f}人 ≥ 500,000', '触发→全网舆情预警'),
        ('触发项数', f'{TRIG_COUNT}项', 'RE-04：0=低/1=中/≥2=高'),
        ('风险等级', RISK_LEVEL, '双触发→高风险，启动24h应急响应与监管沟通预案'),
        ('热度分级（RE-01）', '高', '峰值30.5×≥10×或触达67.5万≥50万或黑猫23≥20；不满足紧急（触达<100万）'),
    ]
    write_table(ws, '监管触发风险评估（RE-04逐项判定）', ['判定项', '数值/阈值', '结论'], rows, [24, 34, 60])
    ws = wb.create_sheet('应对优先级')
    rows = [
        ('P0-1', '涉事链接下架+商家结算冻结', '24h（已于11-20执行）', '平台治理'),
        ('P0-2', '黑猫23件投诉逐条回复并留痕', '24h', '客服/治理'),
        ('P0-3', '客服统一话术与质检', '24h', '客服质检'),
        ('P0-4', '舆情监测日报', '24h起持续', '舆情监测'),
        ('P0-5', '在途订单28单拦截', '24h', '履约/仓储'),
        ('P1-1', '同供应商在售链接17条排查', '72h', '商品治理'),
        ('P1-2', '同款链接3条处置评估', '72h', '商品治理'),
        ('P1-3', '412单退货绿色通道', '72h', '售后'),
        ('P1-4', '市监/消协沟通预案启动', '72h', '法务合规'),
        ('P2-1', '详情页宣称整改与资质补录', '7天', '商品治理'),
        ('P2-2', '商家保证金扣罚评估', '7天', '商家治理'),
        ('P2-3', '舆情复盘报告', '7天', '舆情评估'),
        ('P2-4', '同类目商家抽检加严', '7天', '平台治理'),
    ]
    write_table(ws, '应对优先级清单（RE-05：P0=24h/P1=72h/P2=7天）',
                ['编号', '行动项', '时限', '责任域'], rows, [8, 44, 18, 14])
    ws = wb.create_sheet('差异化说明')
    rows = [
        ('本题口径', '舆情/投诉维度波及面', '人群分层/传播量级/衰减/监管风险/应对优先级'),
        ('商品维度（姊妹题）', '同款/同供应商/同类目商品波及面', '下架与整改清单范围评估'),
        ('本报告边界', '不展开商品处置清单', '仅引用同供应商17条/同款3条作为关联事实'),
        ('互补关系', '本题输出人群与风险结论', '商品维度评估输出处置范围，两者合并支撑处置审批'),
    ]
    write_table(ws, '与商品维度波及面评估差异化说明', ['维度', '口径', '说明'], rows, [20, 40, 60])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('统计窗口', f'{dstr(MON_START)}~{dstr(MON_END)}', '站内外信号统一监测窗'),
        ('分段口径', '基线期11-10~11-14/事件窗11-15~11-19/介入后11-20~11-25', '超额量=事件窗合计−基线日均×5'),
        ('差评口径', '链接P-7741维度1-2星评价增量', '含删评可能→实测为下限估计（J5）'),
        ('工单口径', '与该商品质量/宣称相关的投诉类工单', '不含一般咨询与售后工单'),
        ('人群口径', 'L1=去重人数/L2=人次量级估算/L3=触发项计数', '三类单位不混算'),
        ('站外口径', '唯一触达=曝光合计241.1万×0.28', '估算值，引用标注「约」（J4）'),
        ('黑猫口径', '按件计', '同一用户重复投诉仍计件（J2）'),
        ('在途口径', '28单已付款未发货不计已售', '列入P0拦截（J3）'),
        ('判例库', 'J1~J5见附件05', '问大家浏览重叠/黑猫重复件/在途未售/触达估算/删评下限'),
    ]
    write_table(ws, '口径说明', ['口径项', '定义', '说明'], rows, [18, 50, 60])
    save_wb(wb, os.path.join(DEL, f'{PROJECT}违规事件舆情扩散评估报告.xlsx'))


def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby母婴跨境平台违规事件舆情扩散评估：商家M-2388商品P-7741虚假宣称+质量投诉引发站内外传播，站内差评/问大家/工单日序列+站外小红书/微博/黑猫/媒体量级估算，传播半径分层+时间衰减+监管触发+应对优先级（与T8商品维度差异化=本题舆情/投诉维度）',
        'project': PROJECT,
        'meta': {
            'meta_hit': False, 'skill_desc': '', 'roles': '', 'ability_options': '',
            'ability_pick': [], 'note': 'P2无参考包，meta全部留空，领题后回填（spec-pending）',
        },
        'timeline': {
            'monitor_start': MON_START.isoformat(), 'monitor_end': MON_END.isoformat(),
            'trigger': TRIGGER_DATE.isoformat(), 'event_start': EVENT_START.isoformat(),
            'event_end': EVENT_END.isoformat(), 'intervene': INTERVENE_DATE.isoformat(),
            'list_date': LIST_DATE.isoformat(), 'sale_days': SALE_DAYS,
        },
        'in_site': {
            'negative': {k: (v.isoformat() if hasattr(v, 'isoformat') else v) for k, v in NEG_S.items()},
            'qa': {k: (v.isoformat() if hasattr(v, 'isoformat') else v) for k, v in QA_S.items()},
            'ticket': {k: (v.isoformat() if hasattr(v, 'isoformat') else v) for k, v in TK_S.items()},
            'total': INSITE_TOTAL,
        },
        'off_site': {
            'xhs': {'notes': XHS_NOTES, 'reads': XHS_READS, 'interact': XHS_INTERACT,
                    'tag_share': XHS_TAG_SHARE, 'top3': XHS_TOP3},
            'weibo': {'topic': WB_TOPIC, 'reads': WB_READS, 'discuss': WB_DISCUSS,
                      'repost': WB_REPOST, 'comment': WB_COMMENT, 'marketing': WB_MARKETING},
            'heimao': {'total': HEIMAO_TOTAL, 'daily': HEIMAO_DAILY},
            'media_self': [{'outlet': m[0], 'type': m[1], 'title': m[2], 'reads': m[3], 'date': m[4]} for m in MEDIA_SELF],
            'media_auth': MEDIA_AUTH,
            'exposure_total': EXPOSURE_TOTAL,
            'dedup_coef': DEDUP_COEF,
            'unique_reach': UNIQUE_REACH,
        },
        'product_audience': {
            'orders': ORDERS, 'buyers': BUYERS, 'gmv': GMV, 'aov': AOV,
            'uv': UV, 'fav': FAV, 'cart': CART, 'qa_views': QA_VIEWS,
            'unpurchased_uv': UNPURCHASED_UV,
            'ret_applied': RET_APPLIED, 'ret_refunded': RET_REFUNDED,
            'refund_amt': REFUND_AMT, 'ret_rate': RET_RATE,
            'in_transit': IN_TRANSIT, 'in_transit_gmv': IN_TRANSIT_GMV,
            'same_supplier_links': SAME_SUPPLIER_LINKS, 'same_sku_links': SAME_SKU_LINKS,
        },
        'radius': {
            'l1_people': BUYERS, 'l2_insite': L2_INSITE, 'l2_offsite': UNIQUE_REACH,
            'l2_total': L2_TOTAL, 'l3_triggers': TRIG_COUNT, 'risk_level': RISK_LEVEL,
        },
        'decay': {
            'peak': PEAK_VAL, 'peak_date': DATES[peak_idx].isoformat(),
            'half_threshold': HALF, 'half_life_days': half_life_days,
            'decay_coef': DECAY_COEF, 'h_mediate': H_MEDIATE,
            'pred_1126': predict(6), 'pred_1127': predict(7), 'pred_1128': predict(8),
            'regress_date': regress_date.isoformat(),
            'actual_1125': act_1125, 'pred_1125': pred_1125, 'dev_1125': dev_1125,
        },
        'risk': {
            'trig_heimao': TRIG_HEIMAO, 'trig_media': TRIG_MEDIA, 'trig_reach': TRIG_REACH,
            'trig_count': TRIG_COUNT, 'risk_level': RISK_LEVEL,
            'heat_grade': '高',
        },
        'boundary_cases': [
            ['J1', '问大家浏览与详情页UV人群重叠', 'L2按人次口径合计不去重，声明量级估算'],
            ['J2', '黑猫HT-1188/HT-1192同一用户重复投诉', '投诉按件计'],
            ['J3', '在途28单已付款未发货', '不计已售，列P0拦截'],
            ['J4', '站外触达=曝光×0.28', '估算值，引用标注「约」'],
            ['J5', '差评含删评可能', '实测290条为下限估计'],
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
    print('write stats.json', os.path.getsize(path))


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()


if __name__ == '__main__':
    main()
