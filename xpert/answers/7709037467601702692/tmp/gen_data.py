#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467601702692 定义店铺页面结构（P2 meta_hit=false）
# 场景：棉朵BloomBaby Shopify美国站跨境旗舰首页V2.0落地页结构定义；
# 多语言(en-US/zh-CN/zh-TW)+关税说明(DDP/$800免税)+物流时效(4线路)；
# 核心是跨境合规信任口径，刻意区别于新品首发页(T3)与清仓页(T4)的促销结构。
# 全部派生数字由本脚本机械重算，不硬编码进 answer.json。
import json
import math
import os
import sys
from collections import OrderedDict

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

BRAND = '棉朵BloomBaby'
PAGE_NAME = f'{BRAND}美国站跨境旗舰店首页V2.0'
LAUNCH_DATE = '2026-03-16'
BASELINE_MONTH = '2026-01'
VER = 'V1.0'

# ============ 流量基线 ============
UV_MONTH = 450000
LANG_SHARE = OrderedDict([('en-US', 0.62), ('zh-CN', 0.28), ('zh-TW', 0.10)])
DEVICE_MOBILE = 0.68
AOV_USD = 78.00
GMV_TARGET = 155000.0
PAGE_BUDGET = 18000.0

LANG_UV = {k: int(round(UV_MONTH * v)) for k, v in LANG_SHARE.items()}
MOBILE_UV = UV_MONTH * DEVICE_MOBILE
DESKTOP_UV = UV_MONTH - MOBILE_UV
NON_EN_UV = UV_MONTH - LANG_UV['en-US']

# ============ 转化漏斗 ============
F_CTR = 0.058      # UV→商品点击
F_ADD = 0.24       # 点击→加购
F_ORD = 0.36       # 加购→下单
F_PAY = 0.93       # 下单→支付
_clicks = UV_MONTH * F_CTR
_adds = _clicks * F_ADD
_orders_f = _adds * F_ORD
_pays_f = _orders_f * F_PAY
CLICKS = int(round(_clicks))
ADDS = int(round(_adds))
ORDERS = int(math.floor(_orders_f + 0.5))
PAYS = int(math.floor(_orders_f * F_PAY + 0.5))
GMV = PAYS * AOV_USD
GMV_ACHIEVE = GMV / GMV_TARGET * 100
# 分语种/分设备支付拆分（按流量占比分摊后取整，尾差并入最大份额）
PAY_BY_LANG = {}
_rem = PAYS
for i, (k, s) in enumerate(LANG_SHARE.items()):
    if i == len(LANG_SHARE) - 1:
        PAY_BY_LANG[k] = _rem
    else:
        v = int(math.floor(PAYS * s + 0.5))
        PAY_BY_LANG[k] = v
        _rem -= v
PAY_MOBILE = int(math.floor(PAYS * DEVICE_MOBILE + 0.5))
PAY_DESKTOP = PAYS - PAY_MOBILE
# 流失归因（加购未支付）
ATTR = OrderedDict([('关税运费疑虑', 0.34), ('支付方式', 0.21), ('清关信息填写', 0.16),
                    ('比价流失', 0.14), ('其他', 0.15)])

# ============ 关税（附件03） ============
DE_MINIMIS = 800.0
CLEAR_FEE = 3.50
# 类目：名称/代表HS段/预估综合费率%/合规要点
TAX_CATS = [
    ('纸尿裤', 'HTS 9619.00', 0.021, 'CPSIA追踪标签+儿童产品安全标准'),
    ('进口奶粉', 'HTS 1901.10', 0.009, 'FDA注册+Prior Notice食品提前通报'),
    ('婴幼儿辅食', 'HTS 2106.90', 0.092, 'FDA食品设施注册+营养标签'),
    ('洗护用品', 'HTS 3401.30', 0.034, 'MoCRA化妆品注册+成分标识'),
    ('玩具', 'HTS 9503.00', 0.048, 'CPC儿童产品证书+ASTM F963'),
    ('出行装备', 'HTS 8715/9401', 0.075, 'CPSC标准（推车/安全座椅）'),
]
TAX_RATE = {c[0]: c[2] for c in TAX_CATS}
# 在售SKU：16个，11个有海外仓库存（奶粉3+纸尿裤3+辅食3+洗护2=11）
SKUS = [
    ('FM-900', '成长奶粉3段900g', '进口奶粉', 58.00, True),
    ('FM-ORG', '有机奶粉800g', '进口奶粉', 92.00, True),
    ('FM-123', '初生儿奶粉900g', '进口奶粉', 54.00, True),
    ('NB-S48', '纸尿裤小码48片', '纸尿裤', 26.00, True),
    ('NB-M64', '纸尿裤中码64片', '纸尿裤', 28.00, True),
    ('NB-L72', '纸尿裤大码72片', '纸尿裤', 30.00, True),
    ('FD-RICE', '婴儿米粉350g', '婴幼儿辅食', 15.90, True),
    ('FD-FRUIT', '果泥吸吸袋5支', '婴幼儿辅食', 19.90, True),
    ('FD-MEAL', '婴儿营养餐包6袋', '婴幼儿辅食', 24.90, True),
    ('BT-KIT', '婴儿洗护礼盒', '洗护用品', 31.90, True),
    ('CL-LOTION', '婴儿润肤乳200ml', '洗护用品', 22.90, True),
    ('TY-BLOCK', '早教积木100粒', '玩具', 39.90, False),
    ('TY-BOOK', '启蒙布书套装', '玩具', 24.50, False),
    ('TY-CLAY', '安全黏土套装', '玩具', 19.90, False),
    ('TR-STROLL', '轻便折叠推车', '出行装备', 189.00, False),
    ('CS-CARSEAT', '婴儿安全座椅', '出行装备', 219.00, False),
]
WH_SKUS = [s for s in SKUS if s[4]]
WH_RATE = len(WH_SKUS) / len(SKUS)
SKU_PRICE = {s[0]: s[3] for s in SKUS}
SKU_CAT = {s[0]: s[2] for s in SKUS}
# 典型订单测算
ORDERS_TAX = [
    ('订单A', '单罐奶粉试用装', [('FM-900', 1)]),
    ('订单B', '纸尿裤囤货月包', [('NB-M64', 6)]),
    ('订单C', '新生儿囤货大礼包×2', [('FM-900', 4), ('NB-M64', 12), ('FD-RICE', 12),
                                   ('BT-KIT', 4), ('TY-BLOCK', 2), ('TR-STROLL', 1)]),
]
TAX_ROWS = []
for oname, onote, lines in ORDERS_TAX:
    goods = sum(SKU_PRICE[s] * q for s, q in lines)
    if goods <= DE_MINIMIS:
        duty = 0.0
        fee = 0.0
        verdict = '免税（≤$800 de minimis）'
    else:
        duty = sum(SKU_PRICE[s] * q * TAX_RATE[SKU_CAT[s]] for s, q in lines)
        fee = CLEAR_FEE
        verdict = '超免税额，按类目费率计征'
    landed = goods + duty + fee
    TAX_ROWS.append(OrderedDict([
        ('order', oname), ('note', onote), ('goods', goods), ('duty', duty),
        ('fee', fee), ('landed', landed), ('verdict', verdict),
        ('lines', '; '.join(f'{s}×{q}=${SKU_PRICE[s] * q:.2f}' for s, q in lines)),
    ]))
ORDER_C = TAX_ROWS[2]
assert ORDER_C['goods'] == 1155.20 and round(ORDER_C['duty'], 2) == 49.04
assert round(ORDER_C['landed'], 2) == 1207.74

# ============ 物流（附件04） ============
# 线路：ID/名称/起运仓/目的区域/时效区间(工作日)/准时率/单票成本USD/截单/适用范围
LANES = [
    ('LN-01', '商业快递·美西仓→美西区', '美西海外仓', '美国西海岸', (5, 7), 0.960, 8.40, '16:00 PT', '全品类SKU'),
    ('LN-02', '商业快递·美西仓→美东区', '美西海外仓', '美国东海岸', (6, 8), 0.940, 9.10, '16:00 PT', '全品类SKU'),
    ('LN-03', '标准小包·华东仓→全美', '华东保税仓', '全美', (10, 14), 0.910, 4.20, '16:00 CST', '全品类SKU'),
    ('LN-04', '海外仓·美西3PL→全美', '美西3PL仓', '全美', (2, 4), 0.980, 6.80, '14:00 PT', '11个海外仓SKU（68.8%）'),
]
HOLIDAYS_US = ['元旦 New Year\'s Day(01-01)', '马丁·路德·金日 MLK Day(01-19第三个周一)',
               '总统日 Washington\'s Birthday(02-16第三个周一)', '阵亡将士纪念日 Memorial Day(05-25最后一个周一)',
               'Juneteenth(06-19)', '独立日 Independence Day(07-04)', '劳动节 Labor Day(09-07第一个周一)',
               '退伍军人节 Veterans Day(11-11)', '感恩节 Thanksgiving(11-26第四个周四)',
               '圣诞节 Christmas Day(12-25)']
DELAY_COMP_PER_DAY = 2.00
DELAY_CAP = 10.00
DELAY_LOSS_DAYS = 5
# 预计送达示例：2026-03-16周一15:00PT截单前下单→LN-01当日发货→第5~7个工作日=03-23~03-25
ETA_EXAMPLE = ('2026-03-16（周一）15:00 PT下单，早于16:00 PT截单→当日发货；'
               '第5个工作日=2026-03-23、第7个工作日=2026-03-25，'
               '页面展示「预计2026-03-23~03-25送达」；若16:00后下单发货顺延1个工作日→预计03-24~03-26')

# ============ 文案键值（附件02） ============
KEYS_PER_FLOOR = OrderedDict([('F01', 10), ('F02', 30), ('F03', 8), ('F04', 12), ('F05', 44),
                              ('F06', 18), ('F07', 24), ('F08', 14), ('F09', 8), ('F10', 16),
                              ('F11', 24), ('F12', 10)])
TOTAL_KEYS = sum(KEYS_PER_FLOOR.values())
assert TOTAL_KEYS == 218
LANGS = OrderedDict([
    ('en-US', ('English（默认）', 0.62, 279000, 'MM/DD/YYYY', 'USD', '1,234.56')),
    ('zh-CN', ('简体中文', 0.28, 126000, 'YYYY年MM月DD日', 'USD', '1,234.56')),
    ('zh-TW', ('繁體中文', 0.10, 45000, 'YYYY年MM月DD日', 'USD', '1,234.56')),
])
KEY_COVER_N = {'en-US': 218, 'zh-CN': 215, 'zh-TW': 211}
KEY_REQ = {'zh-CN': 0.98, 'zh-TW': 0.96}
GLOSSARY_N = 36
FORBIDDEN_N = 12
CTA_LIMIT = {'en-US': 32, 'zh-CN': 16, 'zh-TW': 16}

# ============ 楼层（12） ============
# ID/名称/模块类型/展示规则/KPI/移动端高度px/图片KB/键值数
FLOORS = [
    ('F01', '顶部公告条', 'MT-01公告条', '全局1条，文案轮播≤3条/5s，点击锚点跳F05/F04', '点击率≥6.0%', 44, 0, 10),
    ('F02', 'Hero主视觉轮播', 'MT-02 Hero轮播', '首屏3帧、每帧5s、CTA直达品类会场', 'CTA点击率≥4.2%', 560, 420, 30),
    ('F03', '信任认证条', 'MT-03认证条', '5枚认证图标静态墙，首屏内完整可见', '曝光率100%', 72, 60, 8),
    ('F04', '多语言切换器', 'MT-04语言切换', 'header固定位，非EN访客首访引导≤1次/会话', '非EN切换率≥12%', 56, 0, 12),
    ('F05', '关税与物流说明', 'MT-05信息模块', '手风琴3块（关税/物流/退换），支持F01/F09锚点直达', '展开点击率≥12%', 400, 20, 44),
    ('F06', '品类导航宫格', 'MT-06品类宫格', '移动端2列×3行6品类，点击进品类页', '点击率≥3.5%', 420, 180, 18),
    ('F07', '爆款商品瀑布流', 'MT-07商品瀑布流', '移动端2列、首屏6卡、懒加载', '商品卡CTR≥2.8%', 780, 300, 24),
    ('F08', '优惠券弹层', 'MT-08优惠券弹层', '首访8s后弹出，每会话≤1次/24h≤2次', 'CTR≥3.5%', 480, 60, 14),
    ('F09', '倒计时条', 'MT-09倒计时条', 'sticky顶部，活动期2026-03-16~03-22全量', 'CTR≥2.1%', 40, 0, 8),
    ('F10', '用户评价墙', 'MT-10评价组件', '懒加载、首屏3条、按语种过滤', '展开浏览率≥15%', 480, 90, 16),
    ('F11', 'FAQ手风琴', 'MT-11 FAQ手风琴', '16条默认折叠、单页同时展开≤3项', '展开率≥10%', 360, 0, 24),
    ('F12', '页脚合规区', 'MT-12页脚合规', '12条合规链接+召回入口+客服入口', '合规链接全覆盖', 600, 40, 10),
]
assert len(FLOORS) == 12
assert all(f[7] == KEYS_PER_FLOOR[f[0]] for f in FLOORS)
assert sum(f[7] for f in FLOORS) == TOTAL_KEYS
IMG_BUDGET_FLOOR = {f[0]: f[6] for f in FLOORS}
IMG_TOTAL = sum(IMG_BUDGET_FLOOR.values())
assert IMG_TOTAL == 1170  # ≤1200KB口径
PAGE_WEIGHT = OrderedDict([('图片合计', IMG_TOTAL), ('JavaScript', 450), ('CSS', 60),
                           ('字体', 120), ('HTML及其他', 100)])
PAGE_WEIGHT_TOTAL = sum(PAGE_WEIGHT.values())
assert PAGE_WEIGHT_TOTAL == 1900
HEIGHT_BUDGET = {f[0]: f[5] for f in FLOORS}

# ============ 营销组件（7） ============
# ID/名称/曝光基数规则/基数/CTR或使用率/预估交互量/月预算/占比上限/展示规则摘要
COMP_DEFS = [
    ('CM-01', 'Hero轮播组件', '全量UV', UV_MONTH, 0.042, '首屏3帧轮播5s/帧', 6000.0, 0.40),
    ('CM-02', '优惠券弹层', '弹出会话85%', int(UV_MONTH * 0.85), 0.035, '首访8s后弹出，每会话≤1次/24h≤2次', 4000.0, 0.25),
    ('CM-03', '倒计时条', '全量UV', UV_MONTH, 0.021, 'sticky顶部，活动期全量', 1800.0, 0.12),
    ('CM-04', '评价墙组件', '滚动到达60%', int(UV_MONTH * 0.60), 0.018, '懒加载，首屏3条', 2200.0, 0.15),
    ('CM-05', '语言切换组件', '非EN UV', int(NON_EN_UV), 0.12, 'header固定位，非EN首访引导≤1次/会话', 1500.0, 0.10),
    ('CM-06', 'FAQ模块', '滚动到达35%', int(UV_MONTH * 0.35), 0.10, '手风琴16条，单页同时展开≤3项', 800.0, 0.06),
    ('CM-07', '邮件订阅条', '全量UV', UV_MONTH, 0.032, '页脚上方常驻，提交率口径', 1700.0, 0.10),
]
COMPS = []
for cid, name, basis_rule, base, rate, rule, bud, cap in COMP_DEFS:
    inter = base * rate
    COMPS.append(OrderedDict([
        ('id', cid), ('name', name), ('basis_rule', basis_rule), ('base', base),
        ('rate', rate), ('rule', rule), ('budget', bud), ('cap', cap),
        ('interactions', int(math.floor(inter + 0.5))), ('share', bud / PAGE_BUDGET),
        ('cpx', bud / inter),
    ]))
COMP_BUDGET_TOTAL = sum(c['budget'] for c in COMPS)
COMP_INTER_TOTAL = sum(c['interactions'] for c in COMPS)
COMP_CPX_AVG = PAGE_BUDGET / COMP_INTER_TOTAL
assert COMP_BUDGET_TOTAL == PAGE_BUDGET
assert all(c['share'] <= c['cap'] + 1e-9 for c in COMPS)

# ============ 机械勾稽断言 ============
assert sum(LANG_UV.values()) == UV_MONTH
assert LANG_UV['en-US'] == 279000 and LANG_UV['zh-CN'] == 126000 and LANG_UV['zh-TW'] == 45000
assert MOBILE_UV == 306000 and DESKTOP_UV == 144000 and NON_EN_UV == 171000
assert CLICKS == 26100 and ADDS == 6264 and ORDERS == 2255 and PAYS == 2097
assert round(GMV, 2) == 163566.0 and round(GMV_ACHIEVE, 1) == 105.5
assert sum(PAY_BY_LANG.values()) == PAYS and PAY_BY_LANG['en-US'] == 1300
assert PAY_BY_LANG['zh-CN'] == 587 and PAY_BY_LANG['zh-TW'] == 210
assert PAY_MOBILE == 1426 and PAY_DESKTOP == 671
assert abs(sum(ATTR.values()) - 1.0) < 1e-9
assert len(WH_SKUS) == 11 and abs(WH_RATE - 11 / 16) < 1e-9
assert round(WH_RATE * 100, 1) == 68.8
assert TAX_ROWS[0]['duty'] == 0 and TAX_ROWS[1]['duty'] == 0
assert round(TAX_ROWS[2]['duty'], 2) == 49.04 and round(TAX_ROWS[2]['landed'], 2) == 1207.74
assert COMP_INTER_TOTAL == 97268

# ============ 工具 ============
def r2(x):
    return round(x + 1e-9, 2)


def pct1(a, b):
    return round(a / b * 100 + 1e-9, 1)


def fmt_usd(x):
    return f'${x:,.2f}'


def fill_sheet(ws, title, headers, rows, widths):
    write_title(ws, title, len(headers))
    ws.append([])
    ws.append(headers)
    style_header(ws, ws.max_row, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, 3)


def kv_sheet(ws, title, rows):
    fill_sheet(ws, title, ['项目', '内容'], rows, [20, 120])


def save(wb, folder, name):
    path = os.path.join(folder, name)
    wb.save(path)
    print('written:', name)
    return path


# ============ 附件01 页面模块库与展示规则 ============
MODULE_LIB = [
    ('MT-01', '顶部公告条', 'F01', '全局仅1条；文案轮播≤3条、每条5s；点击锚点跳转F05/F04', '与弹层/倒计时不争夺首屏注意力', '≤44px', '0KB', '通用'),
    ('MT-02', 'Hero主视觉轮播', 'F02', '3~5帧、每帧5s、支持左右滑动；CTA直达品类会场', '首帧必须含核心卖点与关税/物流信任标识', '≤560px', '≤180KB/帧', '通用'),
    ('MT-03', '信任认证条', 'F03', '静态图标墙≤6枚；FDA/CPC/ASTM/有机/召回保障', '首屏内完整可见，不做轮播', '≤72px', '≤15KB/图标', '母婴跨境必备'),
    ('MT-04', '语言/币种切换器', 'F04', 'header固定位；非EN访客首访引导气泡≤1次/会话', '切换后全站文案即时生效，不刷新丢失购物车', '≤56px', '0KB', '多语言站必备'),
    ('MT-05', '信息说明模块', 'F05/F11共用', '手风琴卡片；关税/物流/退换3块；单页同时展开≤3项', '支持锚点直达；展开状态随会话保持', '≤400px（折叠态）', '≤20KB', '合规模块'),
    ('MT-06', '品类导航宫格', 'F06', '移动端2列×3行=6品类；点击进品类页', '宫格图标统一线性风格', '≤420px', '≤40KB/格', '通用'),
    ('MT-07', '商品瀑布流', 'F07', '移动端2列瀑布流；首屏≥6卡；懒加载', '卡片含价格/评分/海外仓时效标签', '首屏≤780px', '≤60KB/卡首图', '通用'),
    ('MT-08', '优惠券弹层', 'F08', '首访8s后弹出；每会话≤1次、24h≤2次；关闭7天不再弹', '与倒计时条展示互不遮挡；移动端宽≤340px', '弹层≤480px', '≤80KB', '促销组件'),
    ('MT-09', '倒计时条', 'F09', 'sticky顶部；活动期全量展示；倒计时精确到小时', '与弹层时段互斥规则见展示规则表', '≤40px', '0KB', '促销组件'),
    ('MT-10', '评价组件', 'F10', '懒加载；首屏3条；按当前语种优先展示', '评分≥4.5星才展示模块', '≤480px', '首屏≤120KB', '信任组件'),
    ('MT-11', 'FAQ手风琴', 'F11', '≤20条；默认全折叠；单页同时展开≤3项', '高频问题（关税/物流/退换）置顶', '≤360px', '0KB', '合规组件'),
    ('MT-12', '页脚合规区', 'F12', '合规链接≥12条；含隐私/条款/召回/客服/关税政策', '召回入口必须可见', '≤600px', '≤60KB', '合规必备'),
    ('MT-13', '邮件订阅条', 'F12上方', '页脚上方常驻；提交率口径', '订阅成功赠$5券（与弹层券互斥不叠加）', '≤80px', '0KB', '留资组件'),
    ('MT-14', '悬浮帮助按钮', '全局', '右下角悬浮；点击展开客服/FAQ快捷入口', '不遮挡CTA与弹层', '按钮≤56px', '0KB', '辅助组件'),
]
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '模块类型库'
fill_sheet(ws, f'{BRAND} · 附件01 页面模块类型库（14类白名单）',
           ['模块类型ID', '名称', '允许楼层', '展示规则', '频控与互斥', '移动端高度上限', '图片预算上限', '适用场景'], MODULE_LIB,
           [10, 18, 12, 56, 40, 16, 14, 14])
ws = wb.create_sheet('展示与互斥规则')
fill_sheet(ws, '展示、频控与互斥规则',
           ['规则ID', '规则内容', '适用模块', '违反后果'],
           [('DR-01', '弹层每会话≤1次、24h≤2次、关闭后7天不再弹', 'MT-08优惠券弹层', '弹层频次超标投诉'),
            ('DR-02', '倒计时条活动期全量展示；弹层弹出时倒计时保持置顶不遮挡', 'MT-08/MT-09', '组件遮挡冲突'),
            ('DR-03', '手风琴单页同时展开≤3项，展开新项自动折叠最旧项', 'MT-05/MT-11', '页面过长流失'),
            ('DR-04', '轮播支持触摸滑动；悬停/触摸暂停自动轮播', 'MT-02 Hero轮播', '误触跳失'),
            ('DR-05', '首屏以下模块一律懒加载；评价/瀑布流滚动到达才请求', 'MT-07/MT-10', 'LCP超标'),
            ('DR-06', '语言切换即时生效且保留购物车/筛选状态；未翻译键EN fallback+角标', 'MT-04', '文案空白'),
            ('DR-07', '弹层与订阅条优惠券互斥不叠加；订阅成功改发免运费券', 'MT-08/MT-13', '重复优惠损失'),
            ('DR-08', '页脚合规链接（隐私/条款/召回/关税政策）全量可点', 'MT-12', '合规缺失')],
           [10, 66, 22, 22])
ws = wb.create_sheet('移动端约束规范')
fill_sheet(ws, '移动端优先设计约束（流量占比68%）',
           ['约束项', '阈值', '适用范围', '校验方式'],
           [('触控目标', '可点元素≥44×44px；CTA按钮高≥48px', '全站', '走查+自动化'),
            ('正文字号', '正文≥16px；辅助说明≥14px', '全站', '走查'),
            ('页面性能', 'LCP≤2.5s、CLS≤0.10、总重≤1,900KB', '全站', 'Lighthouse'),
            ('图片格式', 'WebP优先，单图≤规定预算，禁用横向滚动', '全站', '构建检查'),
            ('首屏构成', 'F01~F04首屏内可见；Hero首帧含核心卖点', '首页', '截图验收'),
            ('弹层尺寸', '宽≤340px或92vw，高≤480px，含关闭按钮', 'MT-08', '走查'),
            ('瀑布流', '移动端2列；首屏6卡；卡片高度差≤30%', 'MT-07', '走查'),
            ('手风琴', '单项标题≥48px可点；展开动画≤300ms', 'MT-05/MT-11', '走查')],
           [16, 62, 14, 16])
save(wb, ATT, '附件01_页面模块库与展示规则.xlsx')

# ============ 附件02 多语言与文案合规口径 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '语种矩阵'
rows = [(k, v[0], f'{v[1] * 100:.0f}%', int(v[2]), v[3], v[4], v[5], '否') for k, v in LANGS.items()]
rows.append(('合计', '—', '100%', UV_MONTH, '—', 'USD固定', '—', '—'))
fill_sheet(ws, '3语种矩阵（美国站跨境落地页）',
           ['语种代码', '语言', '流量占比', '月UV', '日期格式', '货币', '数字格式', 'RTL'], rows,
           [12, 16, 10, 12, 18, 10, 12, 8])
ws = wb.create_sheet('文案键值盘点')
rows = [(fid, name, KEYS_PER_FLOOR[fid], f'{KEYS_PER_FLOOR[fid] / TOTAL_KEYS * 100:.1f}%')
        for fid, name, *_ in FLOORS]
rows.append(('合计', '—', TOTAL_KEYS, '100.0%'))
fill_sheet(ws, f'218个文案键值按楼层盘点（总键值={TOTAL_KEYS}）',
           ['楼层ID', '楼层名称', '文案键值数', '占比'], rows, [10, 24, 14, 10])
ws = wb.create_sheet('覆盖率与Fallback')
cov_rows = [('en-US', TOTAL_KEYS, KEY_COVER_N['en-US'], f'{KEY_COVER_N["en-US"] / TOTAL_KEYS * 100:.1f}%', '100%（源语言）', '达标', '源语言，无fallback'),
            ('zh-CN', TOTAL_KEYS, KEY_COVER_N['zh-CN'], f'{KEY_COVER_N["zh-CN"] / TOTAL_KEYS * 100:.1f}%', '≥98%', '达标（缺3键）', '缺键显示EN原文+语言角标'),
            ('zh-TW', TOTAL_KEYS, KEY_COVER_N['zh-TW'], f'{KEY_COVER_N["zh-TW"] / TOTAL_KEYS * 100:.1f}%', '≥96%', '达标（缺7键）', '缺键显示EN原文+语言角标')]
fill_sheet(ws, '覆盖率阈值、核算与fallback规则',
           ['语种', '键值总数', '已覆盖', '覆盖率', '阈值', '达标判定', 'fallback规则'], cov_rows,
           [10, 10, 10, 10, 14, 18, 50])
kv_sheet(ws, 'fallback与上线规则', [
    ('覆盖率口径', '覆盖率=该语种已翻译键值数÷218；按楼层逐键核对，不得抽样估算。'),
    ('fallback规则', '未覆盖键一律显示EN原文并在右上角显示语言角标；禁止空白、禁止【TODO】类占位符、禁止机器直译未审校的医疗/合规表述。'),
    ('术语表', f'{GLOSSARY_N}条强制术语（duties & taxes/DDP/de minimis/customs clearance/estimated delivery/prior notice等）全语种统一，见术语表sheet。'),
    ('禁用词', f'{FORBIDDEN_N}条禁用词（最/第一/100%/治疗/治愈/无添加绝对化/医生推荐等）上线前全量扫描0命中。'),
    ('CTA字符限制', 'en-US≤32字符、zh-CN/zh-TW≤16字符；超长拆两行而非缩字号。'),
    ('合规免责', '关税模块必须含「以美国海关当日政策为准」；物流模块必须含「工作日不含周末与联邦假日」；时效为预测非承诺。'),
])
ws = wb.create_sheet('禁用词与免责口径')
fill_sheet(ws, '禁用词清单与必备免责文案',
           ['类型', '条目', '适用位置', '处理方式'],
           [('禁用词', '最/第一/顶级/100%/治疗/治愈/医生推荐/无添加（绝对化）', '全站文案', '扫描替换后法务复核'),
            ('禁用词', 'guaranteed delivery/包税包邮（未含DDU情形）/zero customs（超免税额订单）', '关税物流模块', '改为预测性表述'),
            ('必备免责', '「Duties & taxes estimated; final amount confirmed at checkout.」', '关税说明模块EN版', '必现'),
            ('必备免责', '「关税税费为预估，最终以结算页为准；低值免税以美国海关当日政策为准。」', '关税说明模块zh版', '必现'),
            ('必备免责', '「Delivery estimate in business days, excluding weekends & US federal holidays.」', '物流时效模块', '必现'),
            ('必备免责', '「时效为预测区间非承诺；超时按赔付规则补偿。」', '物流时效模块zh版', '必现')],
           [10, 70, 20, 30])
GLOSSARY = [
    ('Duties & Taxes', '关税与税费', '關稅與稅費', '关税模块'), ('DDP (Delivered Duty Paid)', '完税后交货（关税含在售价内）', '完稅後交貨', '关税模块'),
    ('De Minimis', '低值免税', '低值免稅', '关税模块'), ('Customs Clearance', '清关', '清關', '关税/物流'),
    ('Estimated Delivery', '预计送达', '預計送達', '物流模块'), ('Working Days', '工作日', '工作日', '物流模块'),
    ('Tracking Number', '物流单号', '物流單號', '物流/订单'), ('Overseas Warehouse', '海外仓', '海外倉', '物流模块'),
    ('Bonded Warehouse', '保税仓', '保稅倉', '物流模块'), ('Last-Mile Delivery', '末端配送', '末端配送', '物流模块'),
    ('Signature Required', '需签收', '需簽收', '物流/订单'), ('Duties & Taxes Included', '关税税费已含', '關稅稅費已含', '关税模块'),
    ('Import VAT', '进口增值税', '進口增值稅', '关税模块'), ('HTS Code', '美国协调关税表税号', '美國協調關稅表稅號', '关税模块'),
    ('Prior Notice', '食品提前通报', '食品提前通報', '奶粉合规'), ('FDA Registration', 'FDA注册', 'FDA註冊', '奶粉合规'),
    ('CPC Certificate', 'CPC儿童产品证书', 'CPC兒童產品證書', '玩具合规'), ('CPSIA Tracking Label', 'CPSIA追踪标签', 'CPSIA追蹤標籤', '纸尿裤合规'),
    ('MoCRA Registration', 'MoCRA化妆品注册', 'MoCRA化妝品註冊', '洗护合规'), ('Organic Certification', '有机认证', '有機認證', '认证条'),
    ('Free Shipping', '免运费', '免運費', '公告条'), ('Subscription', '订阅制', '訂閱制', '订阅条'),
    ('Welcome Coupon', '新人券', '新人券', '弹层'), ('Loyalty Points', '会员积分', '會員積分', '会员'),
    ('Product Recall', '商品召回', '商品召回', '页脚合规'), ('Safety Warning', '安全警示', '安全警示', '页脚/详情'),
    ('Age Grade', '适用年龄', '適用年齡', '商品卡'), ('Net Weight', '净含量', '淨含量', '商品详情'),
    ('Expiration Date', '保质期至', '保質期至', '商品详情'), ('Batch Number', '批次号', '批號', '商品详情'),
    ('Authenticity Guarantee', '正品保障', '正品保障', '认证条'), ('Easy Returns', '无忧退货', '無憂退貨', 'FAQ'),
    ('Customer Service', '客服', '客服', '页脚/悬浮钮'), ('Order History', '订单历史', '訂單歷史', '会员中心'),
    ('Currency Exchange Rate', '汇率', '匯率', '切换器'), ('Local Warehouse', '本地仓', '本地倉', '物流'),
]
assert len(GLOSSARY) == GLOSSARY_N
ws = wb.create_sheet('术语表')
fill_sheet(ws, f'强制术语表（{GLOSSARY_N}条，三语种统一）',
           ['English', '简体中文', '繁體中文', '适用模块'], GLOSSARY, [34, 34, 34, 16])
save(wb, ATT, '附件02_多语言与文案合规口径.xlsx')

# ============ 附件03 关税费率与类目映射 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '类目费率表'
rows = [(c[0], c[1], f'{c[2] * 100:.1f}%', '订单≤$800免税；超限按本费率', c[3], '页面展示为预估区间并标注「以结算页为准」')
        for c in TAX_CATS]
fill_sheet(ws, '6类目预估综合费率（关税+进口环节税+处理费分摊）',
           ['类目', '代表HS编码段', '预估综合费率', '低值免税适用', '合规要点', '页面展示口径'], rows,
           [14, 16, 16, 26, 44, 34])
ws = wb.create_sheet('免税与DDP规则')
kv_sheet(ws, '免税口径、DDP规则与免责文案', [
    ('低值免税', f'订单商品金额≤${DE_MINIMIS:.0f}按de minimis规则免关税；页面须标注「以美国海关当日政策为准」。'),
    ('超限计征', f'订单>${DE_MINIMIS:.0f}时按SKU类目费率逐项计征预估关税，并加收清关服务费${CLEAR_FEE:.2f}/单。'),
    ('DDP口径', '本站统一DDP（Delivered Duty Paid）含税价：页面价已含预估关税税费，结算页明示「duties & taxes included」；不提供DDU到付选项，避免清关二次收费客诉。'),
    ('费率性质', '费率为预估综合口径（HTS税率+MPF/处理费分摊），最终以美国海关核定为准；页面不得承诺具体税额。'),
    ('合规要点', '奶粉须FDA注册+Prior Notice；辅食须FDA食品设施注册；玩具须CPC+ASTM F963；纸尿裤须CPSIA追踪标签；洗护须MoCRA注册；出行装备须CPSC标准。'),
])
ws = wb.create_sheet('在售SKU与价格')
rows = [(s[0], s[1], s[2], f'${s[3]:.2f}', '是' if s[4] else '否', '海外仓可发2~4工作日' if s[4] else '仅LN-01/02/03线路')
        for s in SKUS]
rows.append(('合计', f'{len(SKUS)}个SKU', '—', '—', f'海外仓{len(WH_SKUS)}个', f'覆盖率{WH_RATE * 100:.1f}%'))
fill_sheet(ws, '16个在售SKU价格与海外仓标记（关税测算与物流覆盖共用底账）',
           ['SKU', '名称', '类目', '价格USD', '海外仓库存', '发货说明'], rows,
           [12, 22, 12, 12, 14, 30])
ws = wb.create_sheet('典型订单测算示例')
rows = []
for t in TAX_ROWS:
    rows.append((t['order'], t['note'], t['goods'], t['duty'], t['fee'], t['landed'], t['verdict']))
fill_sheet(ws, '关税说明模块典型订单到岸价测算（DDP口径）',
           ['订单', '构成', '商品金额USD', '预估关税USD', '清关服务费USD', '到岸价USD', '判定'], rows,
           [10, 26, 14, 14, 16, 14, 30])
rows2 = [(t['order'], t['lines']) for t in TAX_ROWS]
fill_sheet(ws, '订单明细行', ['订单', 'SKU×数量=金额'], rows2, [10, 110])
ws = wb.create_sheet('页面文案键')
kv_sheet(ws, '关税说明模块必备文案键（F05共44键中的核心键）', [
    ('tariff.title', 'Shipping & Duties / 物流与关税 / 物流與關稅'),
    ('tariff.de_minimis', 'Orders under $800: duties & taxes estimated at $0 at checkout（以海关当日政策为准）'),
    ('tariff.over_threshold', 'Orders over $800: estimated duties 0.9%~9.2% by category + $3.50 clearance fee'),
    ('tariff.ddp_note', 'All prices include estimated duties & taxes (DDP). Final amount confirmed at checkout.'),
    ('tariff.rate_table', '6类目费率表：纸尿裤2.1%/奶粉0.9%/辅食9.2%/洗护3.4%/玩具4.8%/出行7.5%'),
    ('tariff.compliance', 'FDA/CPC/CPSIA/MoCRA合规要点随类目展示'),
    ('tariff.disclaimer', '关税税费为预估，最终以结算页与美国海关核定为准'),
])
save(wb, ATT, '附件03_关税费率与类目映射.xlsx')

# ============ 附件04 物流线路与时效承诺 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '线路表'
rows = [(l[0], l[1], l[2], l[3], f'{l[4][0]}~{l[4][1]}工作日', f'{l[5] * 100:.1f}%',
         f'${l[6]:.2f}', l[7], l[8]) for l in LANES]
fill_sheet(ws, '4条跨境物流线路（美国站）',
           ['线路ID', '线路名称', '起运仓', '目的区域', '时效区间', '准时率', '单票成本USD', '截单时间', '适用范围'], rows,
           [10, 30, 14, 14, 16, 10, 14, 12, 30])
ws = wb.create_sheet('工作日与假日规则')
kv_sheet(ws, '工作日定义、截单规则与预计送达公式', [
    ('工作日定义', '周一至周五；剔除美国联邦法定假日10个（见下表）；中国法定节假日对华东仓发货同样顺延。'),
    ('截单规则', '以起运仓当地时间为准：美西仓16:00 PT、华东仓16:00 CST、美西3PL仓14:00 PT；截单后下单发货顺延1个工作日。'),
    ('预计送达公式', '页面展示「下单后N~M个工作日送达」；截单前下单当日发货，截单后次日发货；N/M取线路时效区间。'),
    ('示例', ETA_EXAMPLE),
    ('时效免责', '时效为预测区间而非承诺；海关查验/极端天气/地址异常导致的延迟按赔付规则处理。'),
])
fill_sheet(ws, '美国联邦法定假日清单（10个，工作日剔除）',
           ['#', '假日', '日期规则'],
           [(i + 1, h.split('(')[0].strip(), h[h.find('(') + 1:-1]) for i, h in enumerate(HOLIDAYS_US)],
           [6, 40, 40])
ws = wb.create_sheet('超时赔付与异常')
fill_sheet(ws, '超时赔付、丢件与破损规则',
           ['场景', '判定', '赔付/处理', '时限'],
           [('时效超承诺上限', f'实际送达晚于线路max工作日', f'每延迟1个工作日补偿${DELAY_COMP_PER_DAY:.2f}优惠券，单笔封顶${DELAY_CAP:.2f}', '签收后3个工作日内自动核算'),
            ('严重延迟', f'延迟>{DELAY_LOSS_DAYS}个工作日', '按丢件流程赔付：退款或补发二选一+运费返还', '签收后5个工作日内'),
            ('丢件', '承运商确认丢件或签收后15工作日无轨迹', '全额退款或免费补发，用户选择', '确认后48小时内'),
            ('破损/错发', '签收48小时内上传照片', '免费补发或按件退款', '审核48小时'),
            ('清关延误', '海关查验导致延迟', '不计入赔付延迟天数，但主动通知新预计日期', '查验确认后24小时内通知')],
           [16, 34, 56, 30])
ws = wb.create_sheet('海外仓覆盖')
wh_rows = [(s[0], s[1], s[2]) for s in WH_SKUS]
fill_sheet(ws, '海外仓覆盖SKU清单（LN-04线路）',
           ['SKU', '名称', '类目'], wh_rows, [12, 24, 14])
kv_sheet(ws, '海外仓覆盖口径', [
    ('覆盖范围', f'11个SKU（{len(WH_SKUS)}/{len(SKUS)}={WH_RATE * 100:.1f}%），集中于奶粉/纸尿裤/辅食/洗护四类；玩具与出行装备为大件或长尾，不备海外仓库存。'),
    ('发货时效', '海外仓现货2~4个工作日送达全美；截单14:00 PT，当日打包。'),
    ('混合订单', '含海外仓+非海外仓SKU的订单拆单：海外仓部分走LN-04、其余走LN-01/02/03，页面须明示拆单与分别时效。'),
    ('库存同步', '海外仓库存每15分钟同步；下单时库存不足自动降级至LN-03线路并提示时效变化。'),
])
save(wb, ATT, '附件04_物流线路与时效承诺.xlsx')

# ============ 附件05 流量转化基线与页面预算 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '流量基线'
rows = [
    ('月UV基线', UV_MONTH, BASELINE_MONTH + '整月自然流量+投放汇总'),
    ('移动端UV', int(MOBILE_UV), f'占比{DEVICE_MOBILE * 100:.0f}%'),
    ('桌面及平板UV', int(DESKTOP_UV), f'占比{(1 - DEVICE_MOBILE) * 100:.0f}%'),
    ('en-US UV', int(LANG_UV['en-US']), '占比62%'),
    ('zh-CN UV', int(LANG_UV['zh-CN']), '占比28%'),
    ('zh-TW UV', int(LANG_UV['zh-TW']), '占比10%'),
    ('AOV', f'${AOV_USD:.2f}', '近30天支付订单均值'),
    ('GMV目标', f'${GMV_TARGET:,.0f}/月', '管理层2026Q1目标'),
]
fill_sheet(ws, '流量与交易基线（美国站首页V2.0改版前）', ['指标', '数值', '口径'], rows, [20, 16, 60])
ws = wb.create_sheet('转化漏斗基线')
rows = [('曝光UV', UV_MONTH, '—', '100.0%'),
        ('商品点击', CLICKS, f'CTR={F_CTR * 100:.1f}%', f'{CLICKS / UV_MONTH * 100:.1f}%'),
        ('加购', ADDS, f'加购率={F_ADD * 100:.0f}%', f'{ADDS / UV_MONTH * 100:.1f}%'),
        ('下单', ORDERS, f'下单率={F_ORD * 100:.0f}%', f'{ORDERS / UV_MONTH * 100:.2f}%'),
        ('支付', PAYS, f'支付率={F_PAY * 100:.0f}%', f'{PAYS / UV_MONTH * 100:.2f}%')]
fill_sheet(ws, '页面转化漏斗基线（UV→点击→加购→下单→支付）',
           ['环节', '数量', '环节转化率', '较UV转化率'], rows, [14, 12, 18, 16])
kv_sheet(ws, '漏斗口径与GMV核算', [
    ('漏斗口径', '商品点击=点击商品卡/CTA进入详情或加购锚点的UV去重数；下单=创建订单；支付=支付成功。'),
    ('GMV核算', f'支付{PAYS}单×AOV${AOV_USD:.2f}=${GMV:,.2f}/月；目标${GMV_TARGET:,.0f}，达成率{GMV_ACHIEVE:.1f}%。'),
    ('分语种支付', 'en-US 1,300单/zh-CN 587单/zh-TW 210单（按语种UV占比分摊取整）。'),
    ('分设备支付', '移动端1,426单/桌面及平板671单（按设备占比分摊取整）。'),
])
ws = wb.create_sheet('流失归因')
rows = [(k, f'{v * 100:.0f}%', '加购未支付订单的归因调查（近90天样本）') for k, v in ATTR.items()]
rows.append(('合计', '100%', '—'))
fill_sheet(ws, '加购→支付流失归因（5项合计100%）', ['归因项', '占比', '说明'], rows, [18, 10, 70])
ws = wb.create_sheet('页面预算与组件参数')
kv_sheet(ws, '页面营销预算总额与分配约束', [
    ('预算总额', f'${PAGE_BUDGET:,.2f}/月，覆盖7个营销组件；工具类基础设施（A/B、埋点、CDN）不计入本预算。'),
    ('分配规则', '各组件月预算合计须=${PAGE_BUDGET:,.2f}；单组件占比不得超该组件类型上限（见组件参数表cap列）。'),
    ('占比上限', 'Hero轮播≤40%、优惠券弹层≤25%、倒计时≤12%、评价墙≤15%、语言切换≤10%、FAQ≤6%、邮件订阅≤10%。'),
])
rows = [(c['id'], c['name'], c['basis_rule'], c['base'], f'{c["rate"] * 100:.1f}%',
         int(c['interactions']), f'${c["budget"]:,.2f}', f'{c["share"] * 100:.1f}%', f'{c["cap"] * 100:.0f}%')
        for c in COMPS]
rows.append(('合计', '—', '—', '—', '—', COMP_INTER_TOTAL, f'${COMP_BUDGET_TOTAL:,.2f}', '100.0%', '—'))
fill_sheet(ws, '7个营销组件参数（曝光基数×CTR假设→预估交互量→预算勾稽）',
           ['组件ID', '组件名称', '曝光基数规则', '曝光基数', 'CTR/使用率假设', '预估交互量/月',
            '月预算USD', '预算占比', '占比上限'], rows,
           [10, 18, 18, 12, 14, 14, 14, 10, 10])
kv_sheet(ws, '组件勾稽说明', [
    ('交互量口径', '预估交互量=曝光基数×CTR（语言切换为使用率、FAQ为展开率、订阅为提交率）；与漏斗「商品点击」口径不同，不直接相加。'),
    ('CPX口径', '单次交互成本=月预算÷预估交互量；全组件平均CPX≈$0.19，语言切换与FAQ为低成本高杠杆组件。'),
    ('频控互斥', '弹层每会话≤1次/24h≤2次；倒计时活动期全量；手风琴单页同时展开≤3项；弹层与订阅券互斥不叠加。'),
])
save(wb, ATT, '附件05_流量转化基线与页面预算.xlsx')

# ============ 交付物：落地页结构定义方案 ============
wb = openpyxl.Workbook()
ws = wb.active
ws.title = '页面结构总览'
kv_sheet(ws, f'{BRAND} · {PAGE_NAME}结构定义方案（{VER}）', [
    ('页面定位', 'Shopify美国站跨境旗舰首页焕新版；面向美国市场的多语言落地页，核心=关税透明+物流时效+合规信任，区别于新品首发/清仓促销结构。'),
    ('上线日期', f'{LAUNCH_DATE}（周一）；数据基线={BASELINE_MONTH}'),
    ('市场与语种', '美国站；en-US/zh-CN/zh-TW三语种，货币USD'),
    ('流量基线', f'月UV {UV_MONTH:,}（移动端{MOBILE_UV:,}占68%）；语种UV en-US {LANG_UV["en-US"]:,.0f}/zh-CN {LANG_UV["zh-CN"]:,.0f}/zh-TW {LANG_UV["zh-TW"]:,.0f}'),
    ('预算与目标', f'页面营销预算${PAGE_BUDGET:,.0f}/月；AOV${AOV_USD:.2f}；GMV目标${GMV_TARGET:,.0f}/月'),
    ('漏斗预期', f'支付{PAYS:,}单/月，GMV${GMV:,.2f}，达成目标{GMV_ACHIEVE:.1f}%'),
    ('楼层规模', f'{len(FLOORS)}个楼层、{TOTAL_KEYS}个文案键值、{len(COMPS)}个营销组件'),
    ('合规要点', 'DDP含税口径+$800免税+免责文案；4条物流线路SLA；FDA/CPC/CPSIA/MoCRA分类合规；召回入口。'),
])
ws = wb.create_sheet('楼层模块清单')
rows = [(f[0], f[1], f[2], '全局自上而下', f[3], f[4], f[5], f[6], f[7]) for f in FLOORS]
fill_sheet(ws, '12楼层模块清单（转化目标=量化KPI）',
           ['楼层ID', '楼层名称', '模块类型', '位置', '展示规则', '转化目标KPI', '移动端高度px', '图片预算KB', '文案键值数'], rows,
           [8, 20, 16, 14, 56, 18, 14, 14, 12])
ws = wb.create_sheet('多语言适配方案')
rows = [(k, v[0], f'{v[1] * 100:.0f}%', int(v[2]), v[3], v[4], v[5]) for k, v in LANGS.items()]
fill_sheet(ws, '3语种矩阵', ['语种代码', '语言', '流量占比', '月UV', '日期格式', '货币', '数字格式'], rows,
           [12, 16, 10, 12, 18, 10, 12])
kv_sheet(ws, '键值覆盖率核算（总键值218）', [
    ('en-US', f'{KEY_COVER_N["en-US"]}/{TOTAL_KEYS}={KEY_COVER_N["en-US"] / TOTAL_KEYS * 100:.1f}%，源语言全量'),
    ('zh-CN', f'{KEY_COVER_N["zh-CN"]}/{TOTAL_KEYS}={KEY_COVER_N["zh-CN"] / TOTAL_KEYS * 100:.1f}%，≥98%阈值达标；缺3键走EN fallback+角标'),
    ('zh-TW', f'{KEY_COVER_N["zh-TW"]}/{TOTAL_KEYS}={KEY_COVER_N["zh-TW"] / TOTAL_KEYS * 100:.1f}%，≥96%阈值达标；缺7键走EN fallback+角标'),
    ('fallback规则', '未覆盖键显示EN原文+语言角标；禁止空白/占位符/未审校直译'),
    ('术语与禁用词', f'{GLOSSARY_N}条强制术语全语种统一；{FORBIDDEN_N}条禁用词上线前扫描0命中'),
    ('CTA限制', 'en-US≤32字符、zh-CN/zh-TW≤16字符；超长拆行不缩字号'),
    ('楼层键值分布', 'F05关税物流44键最多、F02 Hero 30键、F07商品卡24键、F11 FAQ 24键，其余楼层10~18键'),
])
ws = wb.create_sheet('关税说明模块')
rows = [(c[0], c[1], f'{c[2] * 100:.1f}%', '≤$800免税；超限按费率', c[3]) for c in TAX_CATS]
fill_sheet(ws, '6类目预估综合费率表（DDP含税口径）',
           ['类目', 'HS编码段', '预估综合费率', '低值免税适用', '合规要点'], rows,
           [14, 16, 18, 26, 52])
kv_sheet(ws, '免税与DDP口径', [
    ('低值免税', f'订单≤${DE_MINIMIS:.0f}免关税，页面标注「以美国海关当日政策为准」'),
    ('超限计征', f'订单>${DE_MINIMIS:.0f}按类目费率逐项计征+清关服务费${CLEAR_FEE:.2f}/单'),
    ('DDP口径', '统一DDP含税价，页面明示duties & taxes included；不提供DDU到付'),
    ('费率免责', '费率为预估综合口径，最终以结算页与海关核定为准'),
])
rows = [(t['order'], t['note'], f'${t["goods"]:,.2f}', f'${t["duty"]:,.2f}', f'${t["fee"]:,.2f}',
         f'${t["landed"]:,.2f}', t['verdict']) for t in TAX_ROWS]
fill_sheet(ws, '典型订单到岸价测算', ['订单', '构成', '商品金额', '预估关税', '清关服务费', '到岸价', '判定'], rows,
           [10, 28, 14, 12, 14, 14, 32])
ws = wb.create_sheet('物流时效承诺')
rows = [(l[0], l[1], l[3], f'{l[4][0]}~{l[4][1]}工作日', f'{l[5] * 100:.1f}%', f'${l[6]:.2f}',
         l[7], l[8]) for l in LANES]
fill_sheet(ws, '4条物流线路承诺', ['线路ID', '线路名称', '目的区域', '时效区间', '准时率', '单票成本', '截单', '适用范围'],
           rows, [10, 30, 14, 16, 10, 12, 12, 30])
kv_sheet(ws, '时效规则与赔付', [
    ('工作日定义', '周一至周五，剔除美国联邦假日10个；截单16:00仓当地时间（3PL仓14:00 PT），超时发货顺延1个工作日'),
    ('预计送达示例', ETA_EXAMPLE),
    ('超时赔付', f'每延迟1个工作日补偿${DELAY_COMP_PER_DAY:.2f}券、封顶${DELAY_CAP:.2f}/单；延迟>{DELAY_LOSS_DAYS}个工作日按丢件赔付'),
    ('海外仓覆盖', f'11/16个SKU={WH_RATE * 100:.1f}%（奶粉/纸尿裤/辅食/洗护）；混合订单拆单并明示分别时效'),
    ('异常处理', '清关查验不计赔付延迟但主动通知新预计日期；破损错发签收48h内免费补发'),
])
ws = wb.create_sheet('营销组件配置')
rows = [(c['id'], c['name'], c['basis_rule'], c['base'], f'{c["rate"] * 100:.1f}%', c['interactions'],
         f'${c["budget"]:,.2f}', f'{c["share"] * 100:.1f}%', f'{c["cap"] * 100:.0f}%', f'${c["cpx"]:.2f}')
        for c in COMPS]
rows.append(('合计', '—', '—', '—', '—', COMP_INTER_TOTAL, f'${COMP_BUDGET_TOTAL:,.2f}', '100.0%', '—', f'${COMP_CPX_AVG:.2f}'))
fill_sheet(ws, '7个营销组件配置（预算合计$18,000勾稽）',
           ['组件ID', '名称', '曝光基数规则', '曝光基数', 'CTR/使用率', '预估交互量/月', '月预算', '占比', '占比上限', 'CPX'],
           rows, [10, 18, 18, 12, 12, 14, 12, 10, 10, 8])
kv_sheet(ws, '组件展示规则', [
    ('频控互斥', '弹层每会话≤1次/24h≤2次关闭7天不弹；倒计时活动期全量sticky；手风琴单页同时展开≤3项；弹层与订阅券互斥不叠加'),
    ('交互量口径', '预估交互量=曝光基数×CTR（语言切换=使用率、FAQ=展开率、订阅=提交率），与漏斗商品点击口径不同不直接相加'),
    ('预算勾稽', '月预算合计$18,000=页面预算总额；各组件占比均≤类型上限'),
])
ws = wb.create_sheet('移动端优先约束')
kv_sheet(ws, '页面级性能与尺寸预算', [
    ('流量依据', f'移动端UV {MOBILE_UV:,.0f}占{DEVICE_MOBILE * 100:.0f}%，移动端优先设计'),
    ('LCP', '≤2.5s（4G中端机基准）'), ('CLS', '≤0.10'), ('总重', f'≤{PAGE_WEIGHT_TOTAL:,}KB'),
    ('触控/字号', '可点元素≥44×44px、CTA≥48px、正文≥16px、辅助≥14px、禁止横向滚动'),
    ('图片格式', 'WebP优先；首屏以下模块懒加载'),
])
rows = [(fid, name, f'{HEIGHT_BUDGET[fid]}px', f'{IMG_BUDGET_FLOOR[fid]}KB') for fid, name, *_ in FLOORS]
rows.append(('合计', '—', '—', f'{IMG_TOTAL}KB（≤1,200KB口径）'))
fill_sheet(ws, '每楼层高度与图片预算', ['楼层ID', '楼层名称', '高度预算', '图片预算'], rows, [10, 24, 14, 18])
kv_sheet(ws, '页面级资源预算明细', [(k, f'{v}KB') for k, v in PAGE_WEIGHT.items()] +
        [('合计', f'{PAGE_WEIGHT_TOTAL}KB（≤1,900KB）')])
ws = wb.create_sheet('转化漏斗与验收清单')
rows = [('曝光UV', UV_MONTH, '—', '100.0%'),
        ('商品点击', CLICKS, f'CTR {F_CTR * 100:.1f}%', '5.8%'),
        ('加购', ADDS, f'加购率 {F_ADD * 100:.0f}%', '1.4%'),
        ('下单', ORDERS, f'下单率 {F_ORD * 100:.0f}%', '0.50%'),
        ('支付', PAYS, f'支付率 {F_PAY * 100:.0f}%', '0.47%')]
fill_sheet(ws, '逐级漏斗（UV→点击→加购→下单→支付）', ['环节', '数量', '环节转化率', '较UV占比'], rows,
           [14, 12, 18, 14])
kv_sheet(ws, '漏斗拆分与GMV核算', [
    ('分语种支付', 'en-US 1,300单/zh-CN 587单/zh-TW 210单'),
    ('分设备支付', '移动端1,426单/桌面及平板671单'),
    ('GMV核算', f'{PAYS}单×${AOV_USD:.2f}=${GMV:,.2f}；目标${GMV_TARGET:,.0f}达成{GMV_ACHIEVE:.1f}%'),
    ('流失归因', '关税运费疑虑34%/支付方式21%/清关信息16%/比价14%/其他15%→F05关税物流与F12合规区针对前两大归因'),
])
fill_sheet(ws, '上线验收清单（9项）',
           ['#', '验收项', '通过标准', '责任方'],
           [(1, '三语种文案覆盖', '218键覆盖率en-US 100%/zh-CN≥98%/zh-TW≥96%，fallback演练通过', '多语言运营'),
            (2, '关税文案合规', '费率表+免税口径+免责文案经法务审批', '法务合规'),
            (3, '物流SLA配置', '4条线路时效/准时率/截单/赔付参数录入系统并与承运商核对', '物流运营'),
            (4, '组件预算签批', '7组件$18,000分配签批，占比均≤上限', '页面运营'),
            (5, '移动端性能', 'LCP≤2.5s/CLS≤0.10/总重≤1,900KB实测达标', '前端技术'),
            (6, '埋点事件', '楼层曝光/点击/展开/切换/提交事件全量上线并联调', '数据组'),
            (7, '禁用词扫描', '12条禁用词0命中', '内容审核'),
            (8, '合规链接', '页脚12条合规链接+召回入口可点', '法务合规'),
            (9, '灰度回滚', 'V2.0灰度10%→50%→100%方案与回滚触发条件就绪', '页面运营')],
           [6, 20, 70, 14])
save(wb, DEL, '棉朵BloomBaby美国站跨境旗舰落地页结构定义方案.xlsx')

# ============ stats.json ============
stats = OrderedDict([
    ('page', PAGE_NAME), ('version', VER), ('launch_date', LAUNCH_DATE), ('baseline_month', BASELINE_MONTH),
    ('brand', BRAND), ('market', '美国站（Shopify US）'),
    ('traffic', OrderedDict([
        ('uv_month', UV_MONTH), ('mobile_uv', int(MOBILE_UV)), ('desktop_uv', int(DESKTOP_UV)),
        ('lang_uv', {k: int(v) for k, v in LANG_UV.items()}), ('aov_usd', AOV_USD),
    ])),
    ('funnel', OrderedDict([
        ('clicks', CLICKS), ('click_ctr', F_CTR), ('adds', ADDS), ('add_rate', F_ADD),
        ('orders', ORDERS), ('order_rate', F_ORD), ('pays', PAYS), ('pay_rate', F_PAY),
        ('pay_by_lang', PAY_BY_LANG), ('pay_mobile', PAY_MOBILE), ('pay_desktop', PAY_DESKTOP),
        ('gmv_usd', r2(GMV)), ('gmv_target', GMV_TARGET), ('gmv_achieve_pct', round(GMV_ACHIEVE, 1)),
        ('attr_shares', {k: v for k, v in ATTR.items()}),
    ])),
    ('floors', OrderedDict([
        ('count', len(FLOORS)), ('ids', [f[0] for f in FLOORS]),
        ('keys_per_floor', dict(KEYS_PER_FLOOR)), ('total_keys', TOTAL_KEYS),
        ('image_budget_kb', IMG_TOTAL), ('page_weight_total_kb', PAGE_WEIGHT_TOTAL),
    ])),
    ('languages', OrderedDict([
        ('count', len(LANGS)),
        ('coverage', {k: {'covered': KEY_COVER_N[k], 'pct': round(KEY_COVER_N[k] / TOTAL_KEYS * 100, 1)}
                      for k in KEY_COVER_N}),
        ('thresholds', KEY_REQ),
        ('glossary_terms', GLOSSARY_N), ('forbidden_terms', FORBIDDEN_N), ('cta_limits', CTA_LIMIT),
    ])),
    ('tariff', OrderedDict([
        ('de_minimis_usd', DE_MINIMIS), ('clear_fee_usd', CLEAR_FEE), ('ddp_mode', '统一DDP含税'),
        ('category_rates', {c[0]: c[2] for c in TAX_CATS}),
        ('sample_orders', [OrderedDict([('order', t['order']), ('goods', t['goods']),
                                        ('duty', r2(t['duty'])), ('fee', t['fee']),
                                        ('landed', r2(t['landed'])), ('verdict', t['verdict'])])
                                   for t in TAX_ROWS]),
        ('overseas_warehouse_skus', len(WH_SKUS)), ('wh_coverage_pct', round(WH_RATE * 100, 1)),
    ])),
    ('logistics', OrderedDict([
        ('lanes', [OrderedDict([('id', l[0]), ('name', l[1]), ('eta_workdays', f'{l[4][0]}~{l[4][1]}'),
                                ('on_time', l[5]), ('cost_usd', l[6]), ('cutoff', l[7]), ('scope', l[8])])
                               for l in LANES]),
        ('holidays_count', len(HOLIDAYS_US)), ('delay_comp_per_day', DELAY_COMP_PER_DAY),
        ('delay_cap', DELAY_CAP), ('delay_loss_days', DELAY_LOSS_DAYS),
    ])),
    ('components', OrderedDict([
        ('count', len(COMPS)), ('budget_total', COMP_BUDGET_TOTAL),
        ('items', [OrderedDict([('id', c['id']), ('name', c['name']), ('budget', c['budget']),
                                ('share_pct', round(c['share'] * 100, 1)), ('cap_pct', c['cap'] * 100),
                                ('interactions', c['interactions']), ('cpx', r2(c['cpx']))])
                           for c in COMPS]),
        ('interactions_total', COMP_INTER_TOTAL), ('avg_cpx', r2(COMP_CPX_AVG)),
    ])),
    ('mobile', OrderedDict([('mobile_uv', int(MOBILE_UV)), ('mobile_share', DEVICE_MOBILE),
                            ('lcp_s', 2.5), ('cls', 0.10), ('weight_total_kb', PAGE_WEIGHT_TOTAL),
                            ('image_kb', IMG_TOTAL), ('touch_px', 44), ('cta_px', 48), ('body_px', 16)])),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done; GMV', stats['funnel']['gmv_usd'], 'achieve', stats['funnel']['gmv_achieve_pct'])
