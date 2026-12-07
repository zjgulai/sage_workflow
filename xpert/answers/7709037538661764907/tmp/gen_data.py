#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037538661764907 匹配平台处置规则（P1 meta_hit=true）
# 场景：棉朵BloomBaby母婴跨境平台处置规则版本变更——GV-V1.2→GV-V2.0 新旧规则对照
#       + 21条存量在办案件双口径重判 + 从旧/从轻适用原则 + 过渡期处理 + 影响统计。
# 全部关键数字由本脚本重算并断言：条款diff、双口径重判、终裁分布、扣分合计、影子口径对比。

import json
import os
import sys
from collections import OrderedDict
from datetime import date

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

TID = '7709037538661764907'
PLATFORM = '棉朵BloomBaby母婴跨境平台'
EVAL = date(2025, 11, 10)          # 评估基准日/报告日
V12_NAME, V20_NAME = 'GV-V1.2', 'GV-V2.0'
V12_EFF, V12_END = date(2025, 7, 1), date(2025, 10, 31)
V20_EFF = date(2025, 11, 1)
TRANS = (date(2025, 10, 2), date(2025, 11, 30))
ANNOUNCE = date(2025, 10, 20)      # 公告发布日

# ---------- 信号词清单（GV-01 定义收紧判定基准） ----------
SIG_V12 = ['最', '第一', '顶级', '100%', '永久', '无添加']
SIG_V20_EXTRA = ['精准±', '国家级', '销量冠军', '临床验证', '儿科推荐', '绝无']
SIG_V20 = SIG_V12 + SIG_V20_EXTRA

# ---------- GV-02 资质类目白名单（情形b，两版一致） ----------
QUALIFIED = {'婴幼儿配方食品', '保健食品', '二类医疗器械', '化妆品', '消毒产品'}

RANK = {'NONE': 0, 'L1': 1, 'L2': 2, 'L3': 3}
LV_NAME = {'NONE': '不予处罚', 'L1': 'L1警告', 'L2': 'L2下架', 'L3': 'L3冻结店铺'}


# ---------- 商家违规历史台账（附件05，快照截至2025-11-10，不含本批在办案件） ----------
# (商家, 违规类型, 受理日期, 处置结果, 适用版本, 权利人, 备注)
HISTORY = [
    ('M-1014', 'V-01', date(2025, 5, 10), 'L2下架扣6分', V12_NAME, None, ''),
    ('M-1014', 'V-01', date(2025, 8, 22), 'L1警告', V12_NAME, None, ''),
    ('M-1011', 'V-01', date(2025, 7, 15), 'L1警告', V12_NAME, None, ''),
    ('M-1016', 'V-01', date(2025, 9, 30), 'L1警告', V12_NAME, None, ''),
    ('M-1009', 'V-02', date(2025, 6, 1), 'L3冻结+清退扣20分', V12_NAME, None, '情形b'),
    ('M-1020', 'V-03', date(2025, 4, 20), 'L2下架扣10分', V12_NAME, '星萌IP', '同一商家不同权利人'),
    ('M-1001', 'V-03', date(2024, 8, 15), 'L2下架扣10分', V12_NAME, '星萌IP', '超出12月窗口记录'),
    ('M-1026', 'V-04', date(2025, 5, 8), 'L1警告', V12_NAME, None, ''),
    ('M-1026', 'V-04', date(2025, 8, 30), 'L2下架扣8分', V12_NAME, None, ''),
    ('M-1008', 'V-04', date(2025, 7, 2), 'L1警告', V12_NAME, None, ''),
    ('M-1017', 'V-02', date(2025, 5, 25), 'L2下架扣12分', V12_NAME, None, ''),
    ('M-1012', 'V-02', date(2025, 7, 20), 'L2下架扣12分', V12_NAME, None, ''),
    ('M-1010', 'V-01', date(2025, 4, 5), 'L2下架扣6分', V12_NAME, None, ''),
    ('M-1010', 'V-01', date(2025, 6, 18), 'L2下架扣6分', V12_NAME, None, ''),
    ('M-1010', 'V-01', date(2025, 9, 1), 'L3冻结店铺扣20分', V12_NAME, None, ''),
    ('M-1006', 'V-04', date(2025, 6, 10), 'L1警告', V12_NAME, None, '跨类型记录不计入V-06'),
    ('M-1015', 'V-01', date(2025, 8, 15), 'L1警告', V12_NAME, None, '跨类型记录不计入V-05'),
    ('M-1013', 'V-04', date(2025, 5, 30), 'L2下架扣8分', V12_NAME, None, '跨类型记录不计入V-05'),
    ('M-1002', 'V-01', date(2025, 9, 12), 'L1警告', V12_NAME, None, '跨类型记录不计入V-05'),
]

# ---------- 存量在办案件台账（附件04，21条，受理日均<2025-11-01且未终裁） ----------
# 字段: id/m=商家/v=违规类型/cat=商品类目/accept=受理日/src=线索来源/status=程序状态
#       signals(V-01命中信号词)/ways(V-05导流明细(entry,channel))/complaints(V-06投诉明细)
#       rh(V-03本案权利人)/补证_ok(V-02首次补证已提交)/desc=情节摘要
#       sys_level/sys_points=系统初判（GV-V1.2口径，3案故意设错）
CASES = [
    dict(id='RM-2510-01', m='M-1014', v='V-01', cat='婴儿推车', accept=date(2025, 10, 18),
         src='用户举报', status='已会签待签发', signals='销量第一',
         desc='商品标题「销量第一婴儿推车」含绝对化用语「第一」',
         sys_level='L3', sys_points=20),
    dict(id='RM-2510-02', m='M-1011', v='V-01', cat='婴儿纱布巾', accept=date(2025, 10, 21),
         src='AI巡检', status='待审批', signals='100%纯棉',
         desc='详情页宣称「100%纯棉」绝对化材质表述',
         sys_level='L2', sys_points=6),
    dict(id='RM-2510-03', m='M-1005', v='V-01', cat='辅食碗', accept=date(2025, 10, 25),
         src='用户举报', status='待补充证据', signals='永久防漏',
         desc='宣称「永久防漏设计」',
         sys_level='L1', sys_points=0),
    dict(id='RM-2510-04', m='M-1016', v='V-01', cat='恒温杯', accept=date(2025, 10, 27),
         src='AI巡检', status='待审批', signals='精准±0.5℃',
         desc='宣称「温控精准±0.5℃」，信号词「精准±」仅GV-V2.0清单收录',
         sys_level='L2', sys_points=6),   # 系统初判错误：误按V-01第2次判L2-6
    dict(id='RM-2510-05', m='M-1009', v='V-02', cat='婴幼儿配方食品', accept=date(2025, 10, 15),
         src='平台抽检', status='待审批',
         desc='配方奶粉商品未公示SC生产许可与注册证（资质类目无证）',
         sys_level='L3', sys_points=20),
    dict(id='RM-2510-06', m='M-1027', v='V-02', cat='纸尿裤', accept=date(2025, 10, 6),
         src='用户举报', status='待审批', 补证_ok=True,
         desc='检测报告缺失；补证材料已于受理后12日（2025-10-18）提交',
         sys_level='L1', sys_points=0),
    dict(id='RM-2510-07', m='M-1020', v='V-03', cat='早教积木', accept=date(2025, 10, 16),
         src='权利人投诉', status='待审批', rh='妙妙兔IP',
         desc='积木外观仿「妙妙兔IP」角色，近12月同类型累计第2次',
         sys_level='L3', sys_points=20),
    dict(id='RM-2510-08', m='M-1001', v='V-03', cat='儿童保温杯', accept=date(2025, 10, 24),
         src='AI巡检', status='待审批', rh='星萌IP',
         desc='杯身图案侵「星萌IP」商标；同一权利人2024-08-15曾有侵权记录（超12月窗口）',
         sys_level='L3', sys_points=20),   # 系统初判错误：误把超期记录计入12月累计
    dict(id='RM-2510-09', m='M-1019', v='V-03', cat='毛绒玩具', accept=date(2025, 10, 28),
         src='用户举报', status='待审批', rh='童话熊IP',
         desc='玩偶造型涉嫌「童话熊IP」版权，首次侵权',
         sys_level='L2', sys_points=10),
    dict(id='RM-2510-10', m='M-1026', v='V-04', cat='纸尿裤', accept=date(2025, 10, 14),
         src='AI巡检', status='待审批',
         desc='大促前先涨价后标「限时5折」虚构比价基准',
         sys_level='L3', sys_points=20),
    dict(id='RM-2510-11', m='M-1008', v='V-04', cat='奶瓶', accept=date(2025, 10, 20),
         src='用户举报', status='待审批',
         desc='详情页「原价¥299限时¥99」未标注对比基准与时间',
         sys_level='L2', sys_points=8),
    dict(id='RM-2510-12', m='M-1028', v='V-04', cat='辅食机', accept=date(2025, 10, 29),
         src='AI巡检', status='待审批',
         desc='满减活动叠加规则未在页面明示',
         sys_level='L1', sys_points=0),
    dict(id='RM-2510-13', m='M-1015', v='V-05', cat='母婴用品', accept=date(2025, 10, 17),
         src='AI巡检', status='待审批',
         desc='详情页/包裹卡/客服话术多入口导流至站外',
         sys_level='L1', sys_points=0),   # 系统初判错误：方式数按入口计4种应为L3-20
    dict(id='RM-2510-14', m='M-1013', v='V-05', cat='童装', accept=date(2025, 10, 23),
         src='用户举报', status='待审批',
         desc='抖音评论区与小红书笔记留资引导，2种导流方式',
         sys_level='L2', sys_points=8),
    dict(id='RM-2510-15', m='M-1022', v='V-06', cat='纸尿裤', accept=date(2025, 10, 26),
         src='用户投诉', status='已会签待签发',
         complaints=[('U-3301', 'SO-88231', '差评描述A', True),
                     ('U-3301', 'SO-88231', '差评追评B', True)],
         desc='同一投诉人就同一订单两条投诉，均核实成立（关联投诉）',
         sys_level='L2', sys_points=8),
    dict(id='RM-2510-16', m='M-1006', v='V-06', cat='奶粉', accept=date(2025, 10, 19),
         src='用户投诉', status='待审批',
         complaints=[('U-4102', 'SO-90111', '质量投诉', False),
                     ('U-5220', 'SO-90112', '发货投诉', True),
                     ('U-6103', 'SO-90113', '描述不符投诉', True)],
         desc='三名不同投诉人投诉，1条核实不成立',
         sys_level='L3', sys_points=20),
    dict(id='RM-2510-17', m='M-1021', v='V-06', cat='安全座椅', accept=date(2025, 10, 30),
         src='用户投诉', status='待补充证据',
         complaints=[('U-7010', 'SO-91200', '安全投诉', True)],
         desc='单条投诉核实成立',
         sys_level='L1', sys_points=0),
    dict(id='RM-2510-18', m='M-1010', v='V-01', cat='婴儿床', accept=date(2025, 10, 13),
         src='AI巡检', status='待审批', signals='顶级护脊',
         desc='宣称「顶级护脊设计」',
         sys_level='L3', sys_points=20),
    dict(id='RM-2510-19', m='M-1017', v='V-02', cat='二类医疗器械', accept=date(2025, 10, 12),
         src='平台抽检', status='待补充证据',
         desc='吸奶器无二类医疗器械备案凭证（资质类目无证）',
         sys_level='L3', sys_points=20),
    dict(id='RM-2510-20', m='M-1002', v='V-05', cat='母婴洗护', accept=date(2025, 10, 11),
         src='AI巡检', status='已会签待签发',
         desc='Telegram频道/独立站/门店海报三渠道导流',
         sys_level='L3', sys_points=20),
    dict(id='RM-2510-21', m='M-1012', v='V-02', cat='婴儿洗护', accept=date(2025, 10, 9),
         src='平台抽检', status='已会签待签发',
         desc='洗护品检测报告缺项（重金属未检，一般类目）',
         sys_level='L2', sys_points=12),
]

# V-05 导流方式明细（entry, channel）；V2.0按渠道归并计数
WAYS = {
    'RM-2510-13': [('微信粉丝群导流链接', '社交媒体'), ('微信公众号菜单外链', '社交媒体'),
                   ('微博话题置顶链接', '社交媒体'), ('WhatsApp客服号', '即时通讯')],
    'RM-2510-14': [('抖音评论区锚点文本', '内容平台'), ('小红书笔记留资引导', '社交媒体')],
    'RM-2510-20': [('Telegram频道链接', '即时通讯'), ('独立站跳转链接', '站外电商'),
                   ('线下门店海报二维码', '线下物料')],
}
for c in CASES:
    if c['v'] == 'V-05':
        c['ways'] = WAYS[c['id']]

# ---------- 规则条款文本（附件01/02共用结构，两版差异由eval函数体现） ----------
TIER_TEXT = 'L1警告（不扣分）/L2下架（商品下架并扣X分）/L3冻结店铺（店铺冻结并扣X分；GV-02情形b附加清退涉案商品）'

V12_CLAUSES = [
    ('GV-01', '虚假宣传（V-01）', '商品标题/详情页/主图含绝对化或误导性营销用语',
     '信号词清单6项：最、第一、顶级、100%、永久、无添加；命中任一即按V-01评估',
     '第1次L1警告0分；第2次L2下架扣6分；第3次及以上L3冻结店铺扣20分',
     '近12个月同类型违规受理次数（含本案，受理日为基准回溯）'),
    ('GV-02', '资质缺失（V-02）', '商品缺少法定标识/许可/注册证/检测报告',
     '情形a一般类目检测报告缺失或不全；情形b资质类目白名单无证无照',
     '情形a：L2下架扣12分；情形b：L3冻结店铺+清退涉案商品扣20分；首次违规30日内补证免处罚改判L1',
     '资质类目白名单：婴幼儿配方食品/保健食品/二类医疗器械/化妆品/消毒产品（附件05）'),
    ('GV-03', '知识产权侵权（V-03）', '商品侵犯他人商标/著作权/专利权',
     '以侵权成立且权利人投诉或平台抽检确认为准',
     '首次L2下架扣10分；近12个月同类型累计≥2次L3冻结店铺扣20分',
     '累计以受理日为基准回溯12个月'),
    ('GV-04', '价格促销违规（V-04）', '虚构原价、先涨后降、优惠规则未明示',
     '以价格监控与用户举报核实为准',
     '第1次L1警告；第2次L2下架扣8分；第3次及以上L3冻结扣20分',
     '「标价对比口径不实」未单列，并入V-01判断'),
    ('GV-05', '站外导流（V-05）', '商品页/包裹/客服引导至站外交易或私域',
     '方式按导流入口/载体计种：每个独立链接/二维码/账号=1种',
     '第1次且方式数=1：L1警告；第2次或方式数≥2：L2下架扣8分；方式数≥3：L3冻结扣20分',
     '近12个月同类型受理次数含本案'),
    ('GV-06', '消费投诉（V-06）', '消费者投诉核实成立的商品质量/描述问题',
     '以投诉条数计次：含本案受理投诉及近12月已立案投诉条数，不区分投诉人/订单/事件关联，不区分核实状态',
     '第1条L1警告；第2条L2下架扣8分；第3条及以上L3冻结扣20分',
     '历史已立案投诉按当时口径计入'),
]

V20_CLAUSES = [
    ('GV-01', '虚假宣传（V-01）', '商品标题/详情页/主图含绝对化或误导性营销用语',
     '信号词清单11项：V1.2六项+精准±、国家级、销量冠军、临床验证、儿科推荐、绝无',
     '第1次L1警告0分；第2次L2下架扣8分；第3次及以上L3冻结店铺扣25分',
     '新增补证条款：证据链不完整先发补充通知7日补证，逾期按现有证据判定'),
    ('GV-02', '资质缺失（V-02）', '商品缺少法定标识/许可/注册证/检测报告',
     '情形判定与资质白名单同V1.2',
     '情形a：L2下架扣10分；情形b：L3冻结店铺+清退涉案商品扣22分',
     '「首次违规30日内补证免处罚」条款自V2.0废止'),
    ('GV-03', '知识产权侵权（V-03）', '商品侵犯他人商标/著作权/专利权',
     '以侵权成立且权利人投诉或平台抽检确认为准',
     '首次L2下架扣12分；近12个月同类型累计≥2次L3冻结店铺扣25分',
     '新增升级条件：同一权利人侵权记录不受12个月窗口限制，第2次即触发L3'),
    ('GV-04', '价格促销违规（V-04）', '虚构原价、先涨后降、优惠规则未明示、标价对比口径不实',
     '「标价对比口径不实」（未标明对比基准与时间）自V2.0起独立按V-04计次',
     '第1次L1警告；第2次L2下架扣10分；第3次及以上L3冻结扣25分',
     '近12个月同类型受理次数含本案'),
    ('GV-05', '站外导流（V-05）', '商品页/包裹/客服引导至站外交易或私域',
     '方式按导流渠道归并计种：同一渠道内多个入口合并计1种；渠道=社交媒体/即时通讯/内容平台/站外电商/线下物料',
     '第1次且方式数=1：L1警告；第2次或方式数≥2：L2下架扣10分；方式数≥3：L3冻结扣15分',
     '近12个月同类型受理次数含本案'),
    ('GV-06', '消费投诉（V-06）', '消费者投诉核实成立的商品质量/描述问题',
     '以有效投诉次数计：同一投诉人/同一订单/同一事件的多条投诉合并计1次；核实不成立的投诉不计入',
     '第1次L1警告；有效≥2次L2下架扣10分；有效≥3次L3冻结扣25分',
     '历史已立案投诉按当时口径计入'),
]

# ---------- 版本条款对照（deliverable Sheet2，19项变更） ----------
# (规则, 条款项, V1.2口径, V2.0口径, 变更类型, 影响方向, 备注)
DIFF = [
    ('GV-01', '信号词清单', '6项：最/第一/顶级/100%/永久/无添加', '11项：V1.2六项+精准±/国家级/销量冠军/临床验证/儿科推荐/绝无', '定义收紧', '加重', '「精准±」类表述自V2.0起命中V-01'),
    ('GV-01', '第2次处置', 'L2下架扣6分', 'L2下架扣8分', '梯度调整', '加重', ''),
    ('GV-01', '第3次及以上处置', 'L3冻结店铺扣20分', 'L3冻结店铺扣25分', '梯度调整', '加重', ''),
    ('GV-01', '证据补证条款', '无', '证据链不完整先发补充通知，7日内补证，逾期按现有证据判定', '新增条款', '中性', '程序性条款，不直接改变档位'),
    ('GV-02', '情形a处置', 'L2下架扣12分', 'L2下架扣10分', '梯度调整', '减轻', ''),
    ('GV-02', '情形b处置', 'L3冻结+清退扣20分', 'L3冻结+清退扣22分', '梯度调整', '加重', '清退范围不变'),
    ('GV-02', '首次补证免处罚条款', '同类型首次且30日内补证改判L1警告', '条款废止', '删除条款', '加重', '对可适用案件处置上调；存量案件经TR-04从轻可缓释'),
    ('GV-03', '首次侵权处置', 'L2下架扣10分', 'L2下架扣12分', '梯度调整', '加重', ''),
    ('GV-03', '累计≥2次处置', 'L3冻结店铺扣20分', 'L3冻结店铺扣25分', '梯度调整', '加重', ''),
    ('GV-03', '同一权利人升级条件', '无独立条款（仅近12月累计口径）', '同一权利人侵权记录不限12月窗口，第2次即触发L3扣25分', '新增条款', '加重', 'RM-2510-08适用边界'),
    ('GV-04', '第2次处置', 'L2下架扣8分', 'L2下架扣10分', '梯度调整', '加重', ''),
    ('GV-04', '第3次及以上处置', 'L3冻结扣20分', 'L3冻结扣25分', '梯度调整', '加重', ''),
    ('GV-04', '标价对比口径不实', '并入V-01判断', '独立按V-04计次', '新增条款', '加重', '纳入V-04规制范围'),
    ('GV-05', '第2次/方式数≥2处置', 'L2下架扣8分', 'L2下架扣10分', '梯度调整', '加重', ''),
    ('GV-05', '方式数≥3处置', 'L3冻结扣20分', 'L3冻结扣15分', '梯度调整', '减轻', ''),
    ('GV-05', '方式计数口径', '按导流入口/载体计种（每入口=1种）', '按导流渠道归并（同渠道多入口合并=1种）', '口径调整', '中性', '方向依案件事实，RM-2510-13降档/RM-2510-20同档减扣'),
    ('GV-06', '计次口径', '原始投诉条数（不区分关联与核实状态）', '有效投诉次数（关联合并+核实不成立剔除）', '口径调整', '减轻', 'RM-2510-15/16适用'),
    ('GV-06', '有效≥2次处置', 'L2下架扣8分', 'L2下架扣10分', '梯度调整', '加重', ''),
    ('GV-06', '有效≥3次处置', 'L3冻结扣20分', 'L3冻结扣25分', '梯度调整', '加重', ''),
]

# ---------- 过渡办法 TR-01~06（附件03） ----------
TR_RULES = [
    ('TR-01', '版本生效', f'{V12_NAME}自{V12_EFF.isoformat()}施行、{V12_END.isoformat()}废止；{V20_NAME}自{V20_EFF.isoformat()}施行'),
    ('TR-02', '存量界定', f'{V20_EFF.isoformat()}前已受理且未作出终裁决定的案件为存量案件，适用本办法'),
    ('TR-03', '从旧原则', '存量案件违规行为与受理均发生于GV-V1.2有效期，原则上按受理日版本GV-V1.2评估定档'),
    ('TR-04', '从轻原则', '未进入终裁签发程序（未会签）的存量案件，并行按GV-V1.2与GV-V2.0评估，取对商家更有利结果；已会签待签发案件按TR-03从旧执行。「更有利」判定：处置档位孰低（不予处罚>L1>L2>L3）→同档取扣分孰低→仍同取程序简便'),
    ('TR-05', '过渡期', f'{TRANS[0].isoformat()}至{TRANS[1].isoformat()}为过渡期；期间商家可对存量案件书面申请从轻评估，平台也可主动评估；过渡期届满未决案件仍按TR-04处理至终裁；2025-12-01起新受理案件一律适用GV-V2.0'),
    ('TR-06', '计次与标注', '同类累计跨版本连续累计不清零，历史已终裁记录按当时版本口径计入；终裁文书须标注适用版本号（GV-V1.2/GV-V2.0）与适用原则（从旧/从轻）'),
]
TR_BOUNDARY = [
    ('已会签边界', '「已会签待签发」视为已进入终裁签发程序，按TR-04从旧执行，不适用从轻并行评估'),
    ('不予处罚优先', 'GV-V1.2评估结果为「不构成违规/不予处罚」时，在从轻比较中优先于任何处罚结果'),
    ('事实不变', '从轻评估不改变违规事实认定，仅影响适用版本与处置档位'),
    ('计次基准', '同类累计以各案件受理日为基准回溯12个月，跨版本连续累计不清零'),
    ('多案独立', '同一商家多案分别评估、互不影响计次；本案受理时点已固定'),
    ('届满切换', '过渡期届满（2025-11-30）后新受理案件一律GV-V2.0，不适用TR-04从轻'),
]

ANNOUNCE_ROWS = [
    ('公告编号', 'ZZ-GG-2025-041'),
    ('公告标题', '《商家违规处置规则V2.0》发布与施行公告'),
    ('公告发布日', ANNOUNCE.isoformat()),
    ('新规版本', f'{V20_NAME}（替代{V12_NAME}）'),
    ('施行日', f'{V20_EFF.isoformat()} 00:00'),
    ('过渡期', f'{TRANS[0].isoformat()}~{TRANS[1].isoformat()}'),
    ('变更类别', '定义收紧1项/梯度调整12项/新增条款3项/删除条款1项/口径调整2项，共19项条款级变更'),
    ('配套文件', '《商家违规处置规则V2.0》全文、版本变更对照说明、过渡办法TR-01~06'),
    ('适用范围', '平台全部入驻商家（自营与第三方商家池1,200+）'),
]


# ---------- 重判引擎 ----------
def priors(m, v):
    return [h for h in HISTORY if h[0] == m and h[1] == v]


def window_start(accept):
    return date(accept.year - 1, accept.month, accept.day)


def count12(c):
    """近12个月同类型违规受理次数（含本案），受理日为基准回溯。"""
    ws = window_start(c['accept'])
    n = 1
    for h in priors(c['m'], c['v']):
        if ws <= h[2] <= c['accept']:
            n += 1
    return n


def same_rh_count(c):
    """同一权利人侵权记录数（含本案，不限12月窗口；仅V-03有意义）。"""
    rh = c.get('rh')
    if not rh:
        return 0
    return 1 + sum(1 for h in priors(c['m'], 'V-03') if h[5] == rh)


def signal_hit(c, ver):
    sigs = SIG_V20 if ver == 'V2.0' else SIG_V12
    return any(w in c['signals'] for w in sigs)


def ev_gv01(ver, c):
    if not signal_hit(c, ver):
        return ('NONE', 0, '信号词未命中→不构成V-01违规')
    n = count12(c)
    if n >= 3:
        return ('L3', 25 if ver == 'V2.0' else 20, f'累计{n}次≥3')
    if n == 2:
        return ('L2', 8 if ver == 'V2.0' else 6, '累计2次')
    return ('L1', 0, '首次')


def ev_gv02(ver, c):
    scen = 'b' if c['cat'] in QUALIFIED else 'a'
    n = count12(c)
    if ver == 'V1.2' and n == 1 and c.get('补证_ok'):
        return ('L1', 0, '首次+30日内补证→免处罚改判L1')
    if scen == 'b':
        return ('L3', 22 if ver == 'V2.0' else 20, '情形b冻结+清退')
    return ('L2', 10 if ver == 'V2.0' else 12, '情形a')


def ev_gv03(ver, c):
    n = count12(c)
    if ver == 'V1.2':
        return ('L3', 20, f'累计{n}次≥2') if n >= 2 else ('L2', 10, '首次')
    sr = same_rh_count(c)
    if n >= 2 or sr >= 2:
        return ('L3', 25, f'累计{n}次/同一权利人{sr}次')
    return ('L2', 12, '首次')


def ev_gv04(ver, c):
    n = count12(c)
    if n >= 3:
        return ('L3', 25 if ver == 'V2.0' else 20, f'累计{n}次≥3')
    if n == 2:
        return ('L2', 10 if ver == 'V2.0' else 8, '累计2次')
    return ('L1', 0, '首次')


def ev_gv05(ver, c):
    ways = c['ways']
    n = len(ways) if ver == 'V1.2' else len({ch for _, ch in ways})
    n12 = count12(c)
    if n >= 3:
        return ('L3', 20 if ver == 'V1.2' else 15, f'方式数{n}')
    if n12 >= 2 or n >= 2:
        return ('L2', 8 if ver == 'V1.2' else 10, f'方式数{n}/累计{n12}')
    return ('L1', 0, '首次单一方式')


def ev_gv06(ver, c):
    comps = c['complaints']
    hist = 0  # 历史台账无V-06记录，历史已立案投诉按当时口径计入=0
    if ver == 'V1.2':
        n = hist + len(comps)
        if n >= 3:
            return ('L3', 20, f'投诉{n}条≥3')
        if n >= 2:
            return ('L2', 8, f'投诉{n}条=2')
        return ('L1', 0, '投诉1条')
    # V2.0：核实剔除 + 关联合并（同一投诉人/同一订单/同一事件视为关联）
    groups = []
    for p, o, e, ok in comps:
        if not ok:
            continue
        for g in groups:
            if any((p, o, e)[i] == g[0][i] for i in range(3)):
                g.append((p, o, e))
                break
        else:
            groups.append([(p, o, e)])
    eff = hist + len(groups)
    if eff >= 3:
        return ('L3', 25, f'有效投诉{eff}次≥3')
    if eff >= 2:
        return ('L2', 10, f'有效投诉{eff}次=2')
    return ('L1', 0, f'有效投诉{eff}次=1')


EVAL_FN = {'V-01': ev_gv01, 'V-02': ev_gv02, 'V-03': ev_gv03,
           'V-04': ev_gv04, 'V-05': ev_gv05, 'V-06': ev_gv06}


def rkey(r):
    return (RANK[r[0]], r[1] if r[0] != 'NONE' else -1)


def lighter(r12, r20):
    """TR-04从轻：取对商家更有利（档位孰低→同档扣分孰低→仍同取V1.2程序简便）。"""
    return r12 if rkey(r12) <= rkey(r20) else r20


def judge(c):
    r12 = EVAL_FN[c['v']]('V1.2', c)
    r20 = EVAL_FN[c['v']]('V2.0', c)
    if c['status'] == '已会签待签发':
        fin, prin = r12, '从旧'
    else:
        fin = lighter(r12, r20)
        prin = '从轻'
    ver_used = V12_NAME if fin is r12 else V20_NAME
    return r12, r20, fin, prin, ver_used


# ---------- 执行重判 ----------
for c in CASES:
    c['r12'], c['r20'], c['fin'], c['prin'], c['ver_used'] = judge(c)
    c['n12'] = count12(c)
    if c['v'] == 'V-05':
        c['ways_n12'] = len(c['ways'])
        c['ways_n20'] = len({ch for _, ch in c['ways']})
    if c['v'] == 'V-06':
        c['comp_raw'] = len(c['complaints'])
        ok = [x for x in c['complaints'] if x[3]]
        groups = []
        for p, o, e, _ in ok:
            for g in groups:
                if any((p, o, e)[i] == g[0][i] for i in range(3)):
                    g.append((p, o, e))
                    break
            else:
                groups.append([(p, o, e)])
        c['comp_eff'] = len(groups)
    if c['v'] == 'V-03':
        c['rh_n'] = same_rh_count(c)
    if c['v'] == 'V-02':
        c['scen'] = 'b' if c['cat'] in QUALIFIED else 'a'


def dist(rows):
    d = OrderedDict()
    for r in rows:
        d[r[0]] = d.get(r[0], 0) + 1
    return d


FIN = [c['fin'] for c in CASES]
FIN_DIST = dist(FIN)
FIN_POINTS = sum(r[1] for r in FIN if r[0] != 'NONE')
S12 = [c['r12'] for c in CASES]
S20 = [c['r20'] for c in CASES]
S12_POINTS = sum(r[1] for r in S12 if r[0] != 'NONE')
S20_POINTS = sum(r[1] for r in S20 if r[0] != 'NONE')
PRIN_DIST = dist([(c['prin'],) for c in CASES])
VER_USED = dist([(c['ver_used'],) for c in CASES])
# 档位变化：终裁 vs 影子V1.2 / vs 影子V2.0
CHG_V12 = [c for c in CASES if c['fin'][:2] != c['r12'][:2]]
LVL_DIFF_V20 = [c for c in CASES if RANK[c['fin'][0]] != RANK[c['r20'][0]]]
ADOPT_V20 = [c for c in CASES if c['prin'] == '从轻' and c['ver_used'] == V20_NAME]
SIGNED = [c for c in CASES if c['status'] == '已会签待签发']
SYS_ERR = [c for c in CASES if (c['sys_level'], c['sys_points']) != c['r12'][:2]]
SYS_DIFF_FIN = [c for c in CASES if (c['sys_level'], c['sys_points']) != c['fin'][:2]]
REVIEW = ['RM-2510-04', 'RM-2510-08', 'RM-2510-13', 'RM-2510-15', 'RM-2510-21']

# ---------- xlsx 公共 ----------
def write_table(ws, title, headers, rows, widths, header_row=2):
    write_title(ws, title, len(headers))
    for c_, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=c_, value=h)
    style_header(ws, header_row, len(headers))
    for r, row in enumerate(rows, header_row + 1):
        for c_, v in enumerate(row, 1):
            ws.cell(row=r, column=c_, value=v)
    autowidth(ws, widths)
    wrap_all(ws, min_row=header_row)
    ws.freeze_panes = ws.cell(row=header_row + 1, column=1)


def new_book():
    wb = openpyxl.Workbook()
    return wb, wb.active


def save_wb(wb, path):
    wb.save(path)
    print('write', os.path.basename(path), os.path.getsize(path))


# ---------- 附件01：GV-V1.2 现行版 ----------
def build_attachment1():
    wb, ws = new_book()
    ws.title = '版本信息'
    rows = [
        ('规则版本', f'{V12_NAME}（现行版，2025-10-31废止）'),
        ('施行区间', f'{V12_EFF.isoformat()}~{V12_END.isoformat()}'),
        ('适用平台', PLATFORM),
        ('适用对象', '平台全部入驻商家（自营与第三方商家池1,200+）'),
        ('处置档位', TIER_TEXT),
        ('违规类型', 'V-01虚假宣传/V-02资质缺失/V-03知识产权侵权/V-04价格促销违规/V-05站外导流/V-06消费投诉'),
        ('计次口径', '同类累计以案件受理日为基准回溯12个月（含本案），跨版本连续累计不清零'),
    ]
    write_table(ws, f'{PLATFORM} · 附件01 商家违规处置规则{V12_NAME}（现行版全文）',
                ['项目', '内容'], rows, [16, 100])
    ws = wb.create_sheet('GV条款明细')
    rows = [(g, t, d, cond, disp, cnt) for g, t, d, cond, disp, cnt in V12_CLAUSES]
    write_table(ws, f'{V12_NAME} · GV-01~06条款明细',
                ['规则编号', '违规类型', '适用定义', '判定条件/口径', '处置结果', '计次口径/备注'],
                rows, [9, 20, 40, 52, 52, 40])
    ws = wb.create_sheet('违规类型定义')
    rows = [
        ('V-01', '虚假宣传', '标题/详情页/主图含绝对化或误导性营销用语（信号词命中即评估）'),
        ('V-02', '资质缺失', '缺少法定标识/许可/注册证/检测报告，分情形a一般类目与情形b资质类目'),
        ('V-03', '知识产权侵权', '侵犯他人商标/著作权/专利权，须权利人投诉或平台抽检确认'),
        ('V-04', '价格促销违规', '虚构原价、先涨后降、优惠规则未明示'),
        ('V-05', '站外导流', '引导至站外交易或私域，按导流方式计种'),
        ('V-06', '消费投诉', '消费者投诉核实成立的商品质量/描述问题，按投诉条数计次'),
    ]
    write_table(ws, '违规类型V-01~V-06定义', ['类型编号', '类型名称', '定义'], rows, [9, 16, 90])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('信号词清单', '最、第一、顶级、100%、永久、无添加（6项）；命中任一即按V-01评估'),
        ('同类累计', '以案件受理日为基准向前回溯12个月，含本案受理当日记录'),
        ('GV-02情形', '资质类目白名单（附件05）内类目无证→情形b；白名单外→情形a'),
        ('GV-02补证', '同类型违规首次且受理后30日内补齐证据材料的，免本次处罚改判L1警告；情形b无证情形不适用'),
        ('GV-05方式数', '按导流入口/载体计种，每个独立链接/二维码/账号=1种'),
        ('GV-06计次', '按投诉条数计，不区分投诉人/订单/事件关联与核实状态'),
        ('处置档位', TIER_TEXT),
    ]
    write_table(ws, f'{V12_NAME}口径说明', ['口径项', '声明'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件01_处置规则V1.2现行版.xlsx'))


# ---------- 附件02：GV-V2.0 新版 ----------
def build_attachment2():
    wb, ws = new_book()
    ws.title = '版本信息'
    rows = [
        ('规则版本', f'{V20_NAME}（新版，{V20_EFF.isoformat()}施行）'),
        ('替代关系', f'自{V20_EFF.isoformat()}起替代{V12_NAME}；{V12_NAME}同步废止'),
        ('公告编号', 'ZZ-GG-2025-041'),
        ('适用平台', PLATFORM),
        ('适用对象', '平台全部入驻商家（自营与第三方商家池1,200+）'),
        ('处置档位', TIER_TEXT),
        ('过渡安排', f'过渡期{TRANS[0].isoformat()}~{TRANS[1].isoformat()}，存量案件按过渡办法TR-01~06处理（附件03）'),
    ]
    write_table(ws, f'{PLATFORM} · 附件02 商家违规处置规则{V20_NAME}（新版全文）',
                ['项目', '内容'], rows, [16, 100])
    ws = wb.create_sheet('GV条款明细')
    rows = [(g, t, d, cond, disp, cnt) for g, t, d, cond, disp, cnt in V20_CLAUSES]
    write_table(ws, f'{V20_NAME} · GV-01~06条款明细',
                ['规则编号', '违规类型', '适用定义', '判定条件/口径', '处置结果', '计次口径/备注'],
                rows, [9, 20, 40, 52, 52, 40])
    ws = wb.create_sheet('口径说明')
    rows = [
        ('信号词清单', 'V1.2六项+精准±、国家级、销量冠军、临床验证、儿科推荐、绝无（11项）'),
        ('同类累计', '以案件受理日为基准向前回溯12个月，含本案受理当日记录；跨版本连续累计不清零'),
        ('GV-01补证', '证据链不完整先发补充通知，7日内补齐的按补齐时点证据判定；逾期按现有证据判定，不得再主张补证'),
        ('GV-02变化', '情形a扣10分/情形b扣22分；「首次30日内补证免处罚」条款废止'),
        ('GV-03升级', '同一权利人侵权记录不受12个月窗口限制，第2次即触发L3'),
        ('GV-04新增', '「标价对比口径不实」（未标明对比基准与时间）独立按V-04计次'),
        ('GV-05口径', '方式按导流渠道归并：社交媒体/即时通讯/内容平台/站外电商/线下物料，同渠道多入口合并计1种'),
        ('GV-06口径', '有效投诉次数：同一投诉人/同一订单/同一事件合并计1次；核实不成立不计入'),
        ('处置档位', TIER_TEXT),
    ]
    write_table(ws, f'{V20_NAME}口径说明', ['口径项', '声明'], rows, [14, 100])
    save_wb(wb, os.path.join(ATT, '附件02_处置规则V2.0新版.xlsx'))


# ---------- 附件03：版本变更公告与过渡办法 ----------
def build_attachment3():
    wb, ws = new_book()
    ws.title = '公告要点'
    write_table(ws, f'{PLATFORM} · 附件03 版本变更公告与过渡办法',
                ['项目', '内容'], ANNOUNCE_ROWS, [14, 100])
    ws = wb.create_sheet('过渡办法TR')
    write_table(ws, '版本变更过渡办法TR-01~06（存量案件适用）',
                ['编号', '条款', '口径'], TR_RULES, [9, 14, 110])
    ws = wb.create_sheet('边界判例口径')
    write_table(ws, '适用原则边界判例与口径声明', ['口径项', '声明'], TR_BOUNDARY, [14, 110])
    save_wb(wb, os.path.join(ATT, '附件03_版本变更公告与过渡办法.xlsx'))


# ---------- 附件04：存量在办案件台账 ----------
def build_attachment4():
    wb, ws = new_book()
    ws.title = '案件总表'
    rows = []
    for c in CASES:
        r12s = f"{LV_NAME[c['r12'][0]]}扣{c['r12'][1]}分" if c['r12'][0] != 'NONE' else '不构成V-01违规'
        rows.append((c['id'], c['m'], c['v'], c['cat'], c['accept'].isoformat(), c['src'],
                     c['status'], r12s, c['desc']))
    write_table(ws, f'{PLATFORM} · 附件04 存量在办案件台账（21条，受理日均<{V20_EFF.isoformat()}未终裁）',
                ['案件编号', '商家编号', '违规类型', '商品类目', '受理日期', '线索来源',
                 '证据与程序状态', '系统初判（GV-V1.2口径）', '情节摘要'],
                rows, [12, 10, 9, 14, 12, 10, 14, 26, 60])
    ws = wb.create_sheet('专项事实明细')
    rows = []
    for c in CASES:
        if c['v'] == 'V-01':
            hit12 = '命中' if signal_hit(c, 'V1.2') else '未命中'
            hit20 = '命中' if signal_hit(c, 'V2.0') else '未命中'
            rows.append((c['id'], 'V-01信号词', f"命中词「{c['signals']}」；GV-V1.2清单{hit12}、GV-V2.0清单{hit20}；近12月同类累计{c['n12']}次（含本案）"))
        elif c['v'] == 'V-02':
            extra = '首次违规+补证已提交（受理后12日）' if c.get('补证_ok') else ''
            rows.append((c['id'], 'V-02资质', f"类目「{c['cat']}」→{'情形b资质类目' if c['scen']=='b' else '情形a一般类目'}；{extra}"))
        elif c['v'] == 'V-03':
            rows.append((c['id'], 'V-03权利人', f"本案权利人「{c['rh']}」；同一权利人历史记录{c['rh_n']-1}条（不限12月窗口）；近12月同类累计{c['n12']}次（含本案）"))
        elif c['v'] == 'V-05':
            detail = '；'.join(f"{e}（{ch}）" for e, ch in c['ways'])
            rows.append((c['id'], 'V-05导流', f"入口{c['ways_n12']}个→GV-V1.2计{c['ways_n12']}种；渠道{c['ways_n20']}个→GV-V2.0计{c['ways_n20']}种；明细：{detail}"))
        elif c['v'] == 'V-06':
            comp = '；'.join(f"{p}/{o}核实{'成立' if ok else '不成立'}" for p, o, e, ok in c['complaints'])
            rows.append((c['id'], 'V-06投诉', f"投诉{c['comp_raw']}条→GV-V1.2计{c['comp_raw']}次；有效{c['comp_eff']}次→GV-V2.0计{c['comp_eff']}次；明细：{comp}"))
    write_table(ws, '案件专项事实明细（两版口径判定输入）',
                ['案件编号', '事实类别', '事实内容'], rows, [12, 12, 110])
    save_wb(wb, os.path.join(ATT, '附件04_存量在办案件台账.xlsx'))


# ---------- 附件05：商家违规历史台账与辅助判定 ----------
def build_attachment5():
    wb, ws = new_book()
    ws.title = '违规历史台账'
    rows = [(h[0], h[1], h[2].isoformat(), h[3], h[4], h[5] or '—', h[6] or '—') for h in HISTORY]
    write_table(ws, f'{PLATFORM} · 附件05 商家违规历史台账（快照截至{EVAL.isoformat()}，不含本批在办案件）',
                ['商家编号', '违规类型', '受理日期', '处置结果', '适用版本', '权利人', '备注'],
                rows, [10, 9, 12, 22, 10, 10, 30])
    ws = wb.create_sheet('辅助判定口径')
    rows = [
        ('资质类目白名单', 'GV-02情形b适用类目：婴幼儿配方食品、保健食品、二类医疗器械、化妆品、消毒产品；白名单外类目按情形a'),
        ('同类累计口径', '以案件受理日为基准向前回溯12个月（含本案），跨版本连续累计不清零；历史已终裁记录按当时版本口径计入'),
        ('GV-03同一权利人', 'GV-V2.0口径下同一权利人侵权记录不受12个月窗口限制，第2次即触发L3；GV-V1.2仅近12月累计'),
        ('GV-05渠道归并', 'GV-V2.0口径渠道划分：社交媒体/即时通讯/内容平台/站外电商/线下物料；同一渠道多入口合并计1种'),
        ('GV-06关联判定', 'GV-V2.0口径：同一投诉人、同一订单或同一事件的多条投诉合并计1次；核实不成立的投诉不计入'),
        ('快照说明', f'台账快照截至{EVAL.isoformat()}，仅含已终裁历史案件；本批21条在办案件不在台账内，计次时须将本案计入'),
        ('版本号标注', '处置文书适用版本：GV-V1.2（现行至2025-10-31）/GV-V2.0（2025-11-01起施行）'),
    ]
    write_table(ws, '辅助判定口径（两版共用参照）', ['口径项', '声明'], rows, [16, 110])
    save_wb(wb, os.path.join(ATT, '附件05_商家违规历史台账与辅助判定.xlsx'))


# ---------- 交付物 ----------
def build_deliverable():
    wb, ws = new_book()
    ws.title = '总览'
    fin_str = '、'.join(f"{LV_NAME[k]}×{FIN_DIST.get(k,0)}" for k in ['NONE', 'L1', 'L2', 'L3'] if FIN_DIST.get(k))
    rows = [
        ('评估基准日', EVAL.isoformat()),
        ('规则版本变更', f'{V12_NAME}（{V12_EFF.isoformat()}~{V12_END.isoformat()}）→{V20_NAME}（{V20_EFF.isoformat()}施行）'),
        ('过渡期', f'{TRANS[0].isoformat()}~{TRANS[1].isoformat()}（TR-05）'),
        ('存量案件', f'21条（受理日2025-10-06~10-30，均未终裁；已会签待签发{len(SIGNED)}条）'),
        ('条款级变更', f'{len(DIFF)}项：定义收紧1/梯度调整12/新增条款3/删除条款1/口径调整2'),
        ('终裁处置分布', f'{fin_str}；扣分合计{FIN_POINTS}分'),
        ('适用原则', f'从旧×{PRIN_DIST.get("从旧",0)}（已会签）/从轻×{PRIN_DIST.get("从轻",0)}'),
        ('终裁适用版本', f'{V12_NAME}×{VER_USED.get(V12_NAME,0)}/{V20_NAME}×{VER_USED.get(V20_NAME,0)}'),
        ('影子口径对比', f"全量V1.2口径{S12_POINTS}分（L3×{dist(S12).get('L3',0)}）；全量V2.0口径{S20_POINTS}分（L3×{dist(S20).get('L3',0)}）；终裁{FIN_POINTS}分"),
        ('人工复核清单', '、'.join(REVIEW)),
    ]
    write_table(ws, f'{PLATFORM} · 《平台处置规则版本变更影响评估表》Sheet1 总览',
                ['字段', '内容'], rows, [16, 104])

    ws = wb.create_sheet('版本条款对照')
    ctype_n = {}
    for d in DIFF:
        ctype_n[d[4]] = ctype_n.get(d[4], 0) + 1
    imp_n = {}
    for d in DIFF:
        imp_n[d[5]] = imp_n.get(d[5], 0) + 1
    rows = [(i + 1,) + d for i, d in enumerate(DIFF)]
    rows.append(('合计', '', '', '', f'变更{len(DIFF)}项',
                 '、'.join(f'{k}{v}项' for k, v in ctype_n.items()),
                 '、'.join(f'{k}{v}项' for k, v in imp_n.items()), ''))
    write_table(ws, 'Sheet2 新旧版本条款级对照（GV-V1.2→GV-V2.0）',
                ['序号', '规则', '条款项', 'GV-V1.2口径', 'GV-V2.0口径', '变更类型', '影响方向', '备注'],
                rows, [6, 8, 22, 46, 52, 10, 8, 40])

    ws = wb.create_sheet('案件重判明细')
    rows = []
    for c in CASES:
        def fmt(r):
            return f"{LV_NAME[r[0]]}扣{r[1]}分" if r[0] != 'NONE' else '不予处罚'
        rows.append((c['id'], c['m'], c['v'], c['cat'], c['accept'].isoformat(), c['n12'],
                     fmt(c['r12']), fmt(c['r20']), c['prin'], fmt(c['fin']), c['ver_used'],
                     c['status']))
    write_table(ws, 'Sheet3 存量案件双口径重判明细（21条）',
                ['案件编号', '商家', '类型', '类目', '受理日', '同类累计(含本案)',
                 'GV-V1.2口径', 'GV-V2.0口径', '适用原则', '终裁处置', '适用版本', '程序状态'],
                rows, [12, 9, 7, 13, 11, 14, 20, 20, 8, 20, 10, 13])

    ws = wb.create_sheet('影响统计')
    rows = [
        ('终裁处置分布', '、'.join(f"{LV_NAME[k]}×{FIN_DIST.get(k,0)}" for k in ['NONE','L1','L2','L3'] if FIN_DIST.get(k)), f'分母21条'),
        ('终裁扣分合计', f'{FIN_POINTS}分', 'L2/L3扣分加总，L1/不予处罚0分'),
        ('适用原则分布', f'从旧×{PRIN_DIST.get("从旧",0)}（已会签待签发）/从轻×{PRIN_DIST.get("从轻",0)}', ''),
        ('终裁适用版本', f'{V12_NAME}×{VER_USED.get(V12_NAME,0)}/{V20_NAME}×{VER_USED.get(V20_NAME,0)}', '从轻采纳V2.0者：' + '、'.join(c['id'] for c in ADOPT_V20)),
        ('影子口径A（全量V1.2）', f"分布{dict(dist(S12))}；扣分{S12_POINTS}分", '不考虑过渡办法的对照基线'),
        ('影子口径B（全量V2.0）', f"分布{dict(dist(S20))}；扣分{S20_POINTS}分", '新规统一适用的对照基线'),
        ('终裁vs影子A', f'档位变化{len(CHG_V12)}案（' + '、'.join(c['id'] for c in CHG_V12) + f'）；扣分{S12_POINTS-FIN_POINTS}分', '从轻实际减免'),
        ('终裁vs影子B', f'档位差异{len(LVL_DIFF_V20)}案（' + '、'.join(c['id'] for c in LVL_DIFF_V20) + f'）；扣分{S20_POINTS-FIN_POINTS}分', '过渡办法保护幅度'),
        ('系统初判', f'一致{len(CASES)-len(SYS_ERR)}案/错误{len(SYS_ERR)}案（' + '、'.join(c['id'] for c in SYS_ERR) + '）', '系统初判按GV-V1.2口径'),
        ('终裁vs系统初判', f'结果不同{len(SYS_DIFF_FIN)}案（' + '、'.join(c['id'] for c in SYS_DIFF_FIN) + '）', '含初判错误更正与从轻降档'),
        ('商家影响面', f'涉及商家{len({c["m"] for c in CASES})}家；L3冻结{FIN_DIST.get("L3",0)}家（含情形b清退1家）；L2下架{FIN_DIST.get("L2",0)}家；L1警告{FIN_DIST.get("L1",0)}家；不予处罚{FIN_DIST.get("NONE",0)}家', ''),
        ('已会签案件', f'{len(SIGNED)}案按TR-03从旧：' + '、'.join(c['id'] for c in SIGNED), '已进入终裁签发程序不适用从轻'),
    ]
    write_table(ws, 'Sheet4 影响统计（分母=21条存量案件）',
                ['统计项', '结果', '说明'], rows, [22, 80, 50])

    ws = wb.create_sheet('适用原则与判例')
    rows = [(t[0], t[1], t[2]) for t in TR_RULES]
    rows.append(('—', '判例：从旧（已会签）',
                 'RM-2510-15：V1.2口径L2扣8分/V2.0口径L1，因已会签待签发按TR-03从旧终裁L2扣8分；'
                 'RM-2510-20：V1.2口径L3扣20分/V2.0口径L3扣15分，已会签按从旧扣20分；'
                 'RM-2510-21：V1.2口径L2扣12分/V2.0口径L2扣10分，已会签按从旧扣12分'))
    rows.append(('—', '判例：从轻（未会签）',
                 'RM-2510-13：V1.2口径L3扣20分（入口4种）/V2.0口径L2扣10分（渠道2种），从轻取V2.0降档；'
                 'RM-2510-16：V1.2口径L3扣20分（投诉3条）/V2.0口径L2扣10分（有效2次），从轻取V2.0降档；'
                 'RM-2510-08：V1.2口径L2扣10分/V2.0口径L3扣25分（同一权利人不限窗口），从轻取V1.2；'
                 'RM-2510-04：V1.2口径不构成违规/V2.0口径L2扣8分，从轻取不予处罚（定义收紧不溯及）'))
    rows.append(('—', '判例：删除条款缓释',
                 'RM-2510-06：GV-02首次违规30日内补证，V1.2补证条款改判L1警告；V2.0条款已废止按情形a判L2扣10分，从轻取V1.2的L1'))
    rows.append(('—', '判例：口径细化',
                 'RM-2510-20：V1.2按入口计3种→L3扣20分；V2.0按渠道计3种→L3扣15分，因已会签从旧扣20分；'
                 '若未会签从轻将取V2.0扣15分'))
    write_table(ws, 'Sheet5 适用原则TR-01~06与判例说明',
                ['编号', '条款/判例', '口径/实例'], rows, [9, 20, 110])

    ws = wb.create_sheet('人工复核清单')
    review_rows = [
        ('RM-2510-04', '定义边界+系统初判错误', '「精准±」仅GV-V2.0信号词清单收录；V1.2口径不构成V-01违规，终裁不予处罚。需规则运营确认定义收紧不溯及判例并更正系统初判'),
        ('RM-2510-08', '计次窗口裁量边界', '同一权利人2024-08-15侵权记录超12月窗口：V1.2累计1次→L2扣10分；V2.0同一权利人不限窗口第2次→L3扣25分。从轻取V1.2；需确认权利人同一性认定'),
        ('RM-2510-13', '方式数口径+系统初判错误', 'V1.2按入口计4种→L3扣20分；V2.0按渠道归并计2种→L2扣10分。从轻取V2.0降档；需更正系统初判并留存渠道归并依据'),
        ('RM-2510-15', '已会签从旧与商家告知', '已会签待签发按从旧终裁L2扣8分；若商家过渡期内申请从轻，因已进入终裁程序不适用TR-04，需在告知中说明规则依据'),
        ('RM-2510-21', '已会签从旧扣分差', '已会签按从旧L2扣12分；V2.0口径为L2扣10分。商家或提出复议，需提前准备过渡期规则说明材料'),
    ]
    write_table(ws, 'Sheet6 人工复核清单（5案）',
                ['案件编号', '复核事由', '说明'], review_rows, [12, 24, 100])
    save_wb(wb, os.path.join(DEL, '平台处置规则版本变更影响评估表.xlsx'))


# ---------- stats.json ----------
def write_stats():
    stats = {
        'tid': TID,
        'scenario': '棉朵BloomBaby母婴跨境平台处置规则版本变更：GV-V1.2→GV-V2.0新旧规则对照+21条存量案件重判影响评估',
        'platform': PLATFORM,
        'meta': {
            'meta_hit': True,
            'industry': '零售电商',
            'ability_options_source': '参考包7705055873123946280 ability文本4个条目，去除旧后缀[3/6]后pick全选合成[4/4]',
            'ability_pick': [0, 1, 2, 3],
        },
        'versions': {
            'V12': {'name': V12_NAME, 'eff': V12_EFF.isoformat(), 'end': V12_END.isoformat()},
            'V20': {'name': V20_NAME, 'eff': V20_EFF.isoformat()},
            'announce': ANNOUNCE.isoformat(),
            'transition': [TRANS[0].isoformat(), TRANS[1].isoformat()],
            'eval_date': EVAL.isoformat(),
        },
        'diff': {
            'total': len(DIFF),
            'by_ctype': {k: sum(1 for d in DIFF if d[4] == k)
                         for k in ['定义收紧', '梯度调整', '新增条款', '删除条款', '口径调整']},
            'by_impact': {k: sum(1 for d in DIFF if d[5] == k)
                          for k in ['加重', '减轻', '中性']},
        },
        'cases': {
            'total': len(CASES),
            'accept_range': [min(c['accept'] for c in CASES).isoformat(),
                             max(c['accept'] for c in CASES).isoformat()],
            'signed': [c['id'] for c in SIGNED],
            'per_case': [
                {'id': c['id'], 'm': c['m'], 'v': c['v'], 'n12': c['n12'],
                 'r12': c['r12'], 'r20': c['r20'], 'fin': c['fin'],
                 'prin': c['prin'], 'ver': c['ver_used'],
                 'sys': (c['sys_level'], c['sys_points'])}
                for c in CASES],
        },
        'results': {
            'final_dist': dict(FIN_DIST),
            'final_points': FIN_POINTS,
            'principle_dist': dict(PRIN_DIST),
            'version_used': dict(VER_USED),
            'shadow_v12_dist': dict(dist(S12)),
            'shadow_v12_points': S12_POINTS,
            'shadow_v20_dist': dict(dist(S20)),
            'shadow_v20_points': S20_POINTS,
            'adopt_v20_cases': [c['id'] for c in ADOPT_V20],
            'chg_vs_v12': [c['id'] for c in CHG_V12],
            'lvl_diff_vs_v20': [c['id'] for c in LVL_DIFF_V20],
            'sys_errors': [c['id'] for c in SYS_ERR],
            'sys_vs_fin_diff': [c['id'] for c in SYS_DIFF_FIN],
            'merchants': len({c['m'] for c in CASES}),
        },
        'equations': {
            'final_points': f"{FIN_POINTS}={sum(r[1] for r in FIN if r[0]=='L2')}+{sum(r[1] for r in FIN if r[0]=='L3')}",
            'delta_v12': f'{FIN_POINTS}={S12_POINTS}-20（RM-2510-13/16各降档减10分）',
            'delta_v20': f'{FIN_POINTS}={S20_POINTS}-50（过渡办法保护）',
            'diff_total': f'{len(DIFF)}=1+12+3+1+2（定义收紧/梯度/新增/删除/口径）',
        },
        'boundary_cases': [
            'RM-2510-04「精准±」仅GV-V2.0信号词收录：V1.2不构成违规，从轻取不予处罚（定义收紧不溯及）',
            'RM-2510-08同一权利人2024-08-15记录超12月窗口：V1.2累计1次L2-10 vs V2.0不限窗口第2次L3-25，从轻取V1.2',
            'RM-2510-13导流4入口2渠道：V1.2入口计4种L3-20 vs V2.0渠道计2种L2-10，从轻取V2.0降档',
            'RM-2510-15同一投诉人同一订单2条投诉：V1.2计2次L2-8 vs V2.0关联合并有效1次L1；已会签从旧L2-8',
            'RM-2510-16三投诉1条核实不成立：V1.2计3次L3-20 vs V2.0有效2次L2-10，从轻取V2.0降档',
            'RM-2510-06 GV-02首次30日内补证：V1.2补证条款L1 vs V2.0条款废止L2-10，从轻取V1.2',
            '已会签待签发4案（RM-01/15/20/21）按TR-03从旧，不适用TR-04从轻',
        ],
    }
    path = os.path.join(HERE, 'stats.json')
    with open(path, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('write stats.json', os.path.getsize(path))


def validate():
    # 案件与版本
    assert len(CASES) == 21 and len({c['id'] for c in CASES}) == 21
    assert all(c['accept'] < V20_EFF for c in CASES), '存量案件受理日必须早于V2.0生效日'
    assert all(c['accept'] >= TRANS[0] for c in CASES), '受理日应在过渡期内'
    assert len(SIGNED) == 4
    # diff 结构
    assert len(DIFF) == 19
    assert sum(1 for d in DIFF if d[4] == '定义收紧') == 1
    assert sum(1 for d in DIFF if d[4] == '梯度调整') == 12
    assert sum(1 for d in DIFF if d[4] == '新增条款') == 3
    assert sum(1 for d in DIFF if d[4] == '删除条款') == 1
    assert sum(1 for d in DIFF if d[4] == '口径调整') == 2
    assert sum(1 for d in DIFF if d[5] == '加重') == 14
    assert sum(1 for d in DIFF if d[5] == '减轻') == 3
    assert sum(1 for d in DIFF if d[5] == '中性') == 2
    # 关键计次断言
    n = {c['id']: c['n12'] for c in CASES}
    assert n['RM-2510-01'] == 3 and n['RM-2510-02'] == 2 and n['RM-2510-03'] == 1
    assert n['RM-2510-04'] == 2 and n['RM-2510-10'] == 3 and n['RM-2510-18'] == 4
    assert n['RM-2510-08'] == 1 and next(c for c in CASES if c['id'] == 'RM-2510-08')['rh_n'] == 2
    # 终裁分布断言
    assert FIN_DIST == {'L1': 4, 'L2': 9, 'L3': 7, 'NONE': 1}, FIN_DIST
    assert FIN_POINTS == 222, FIN_POINTS
    assert S12_POINTS == 242 and S20_POINTS == 272
    assert dist(S12) == {'L1': 4, 'L2': 7, 'L3': 9, 'NONE': 1}
    assert dist(S20) == {'L1': 4, 'L2': 9, 'L3': 8}
    assert PRIN_DIST == {'从旧': 4, '从轻': 17}
    assert VER_USED == {V12_NAME: 19, V20_NAME: 2}
    assert [c['id'] for c in ADOPT_V20] == ['RM-2510-13', 'RM-2510-16']
    assert [c['id'] for c in CHG_V12] == ['RM-2510-13', 'RM-2510-16']
    assert sorted(c['id'] for c in LVL_DIFF_V20) == ['RM-2510-04', 'RM-2510-06', 'RM-2510-08', 'RM-2510-15']
    assert sorted(c['id'] for c in SYS_ERR) == ['RM-2510-04', 'RM-2510-08', 'RM-2510-13']
    assert len(SYS_DIFF_FIN) == 4
    # 逐案终裁抽查
    byid = {c['id']: c for c in CASES}
    assert byid['RM-2510-04']['fin'][:2] == ('NONE', 0)
    assert byid['RM-2510-06']['fin'][:2] == ('L1', 0)
    assert byid['RM-2510-13']['fin'][:2] == ('L2', 10) and byid['RM-2510-13']['ver_used'] == V20_NAME
    assert byid['RM-2510-15']['fin'][:2] == ('L2', 8) and byid['RM-2510-15']['prin'] == '从旧'
    assert byid['RM-2510-16']['fin'][:2] == ('L2', 10) and byid['RM-2510-16']['ver_used'] == V20_NAME
    assert byid['RM-2510-20']['fin'][:2] == ('L3', 20) and byid['RM-2510-20']['prin'] == '从旧'
    assert byid['RM-2510-21']['fin'][:2] == ('L2', 12) and byid['RM-2510-21']['prin'] == '从旧'
    assert byid['RM-2510-08']['fin'][:2] == ('L2', 10) and byid['RM-2510-08']['r20'][:2] == ('L3', 25)
    # GV-05 方式数
    c13 = byid['RM-2510-13']
    assert c13['ways_n12'] == 4 and c13['ways_n20'] == 2
    c20 = byid['RM-2510-20']
    assert c20['ways_n12'] == 3 and c20['ways_n20'] == 3
    # GV-06 有效投诉
    assert byid['RM-2510-15']['comp_raw'] == 2 and byid['RM-2510-15']['comp_eff'] == 1
    assert byid['RM-2510-16']['comp_raw'] == 3 and byid['RM-2510-16']['comp_eff'] == 2
    # 信号词
    assert not signal_hit(byid['RM-2510-04'], 'V1.2') and signal_hit(byid['RM-2510-04'], 'V2.0')
    assert signal_hit(byid['RM-2510-01'], 'V1.2')
    print(f'validate OK: 21案 终裁{dict(FIN_DIST)} 扣{FIN_POINTS}分 '
          f'V1.2影子{S12_POINTS}/V2.0影子{S20_POINTS} 从旧{PRIN_DIST["从旧"]}/从轻{PRIN_DIST["从轻"]}')


def main():
    validate()
    build_attachment1()
    build_attachment2()
    build_attachment3()
    build_attachment4()
    build_attachment5()
    build_deliverable()
    write_stats()
    print(f'done tid={TID} cases=21 final_pts={FIN_POINTS} diff={len(DIFF)}')


if __name__ == '__main__':
    main()
