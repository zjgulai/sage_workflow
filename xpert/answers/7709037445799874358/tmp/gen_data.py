#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037445799874358 跟踪商家任务完成（P2 meta_hit=false）
# 场景：棉朵BloomBaby严选开放平台11月日常商家成长激励任务月末验收跟踪（20家跨S/A/B/C层级商家 × 36项成长任务）。
# 时间锚点：2025-11-30 23:59（月度成长任务窗口 2025-11-01~11-30 收口验收），货币 CNY。
# 与 T9（7709037538660470571，双12合规整改强制任务倒计时+复检打回+熔断锁定）强制差异化：
# 本题仅覆盖正向日常成长激励任务，聚焦系统回传vs商家自报交叉核验、95%~99%临界容差边界、
# 不可抗力延期豁免、商家维度完成率与阶梯权益解锁核算、未完任务催办分级。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import sys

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

TID = '7709037445799874358'
ANCHOR_TIME = '2025-11-30 23:59'
WINDOW = '2025-11-01~2025-11-30'
EXT_DEADLINE = '2025-12-07 23:59'
RECHECK_DEADLINE = '2025-12-03 23:59'
CREDIT_PENALTY = 5  # TRK-02 虚假勾选每项扣减信用分

# ============================================================
# 8 个成长任务模板（GT-01 ~ GT-08）
# ============================================================
TEMPLATES = [
    dict(code='GT-01', name='48h发货率优化', kind='刚性指标类', unit='%',
         formula='48h内揽收订单数 ÷ 11月应发总订单数 × 100%',
         tolerance_ok='否（刚性履约底线须100%达成目标值）',
         note='体现日常发货响应效率，月结锁盘后不可追溯变更'),
    dict(code='GT-02', name='详情页育儿安全标识覆盖率', kind='刚性指标类', unit='%',
         formula='已配置规范育儿安全标识SKU数 ÷ 在售应配SKU数 × 100%',
         tolerance_ok='否（刚性规范底线须100%达成目标值）',
         note='母婴商品详情页月度标准化呈现覆盖率'),
    dict(code='GT-03', name='会员复购券按期配置上线率', kind='刚性指标类', unit='%',
         formula='按期生效复购券活动数 ÷ 应配置复购券活动数 × 100%',
         tolerance_ok='否（刚性配置底线须100%达成目标值）',
         note='月度会员复购工具配置完整度'),
    dict(code='GT-04', name='新品上新动销SKU数', kind='数量推进类', unit='个',
         formula='站内首销动销SKU数 + 内容渠道带货SKU数 - 退货无效SKU数',
         tolerance_ok='是（目标达成比≥95.00%视同达标）',
         note='新品破冰与动销拉新任务'),
    dict(code='GT-05', name='育儿短视频/图文种草篇数', kind='数量推进类', unit='条',
         formula='审核通过育儿短视频数 + 审核通过育儿图文笔记数',
         tolerance_ok='是（目标达成比≥95.00%视同达标）',
         note='站内外种草内容沉淀数量'),
    dict(code='GT-06', name='母婴达人建联合作数', kind='数量推进类', unit='位',
         formula='已签样寄出且成功挂载商品链接达人数',
         tolerance_ok='是（目标达成比≥95.00%视同达标）',
         note='母婴垂类达人矩阵拓展'),
    dict(code='GT-07', name='会员复购券核销订单数', kind='数量推进类', unit='单',
         formula='复购券核销成交总单数 - 取消及退款订单数',
         tolerance_ok='是（目标达成比≥95.00%视同达标）',
         note='老客复购券实际拉动转化单量'),
    dict(code='GT-08', name='育儿主题直播场次', kind='数量推进类', unit='场',
         formula='单场时长≥60分钟且挂载推荐商品的有效开播场次数',
         tolerance_ok='是（目标达成比≥95.00%视同达标）',
         note='日常店铺自播频次培育'),
]
TPL_MAP = {t['code']: t for t in TEMPLATES}

# ============================================================
# 20 家母婴合作商家档案（M01~M20，跨 S/A/B/C 四层）
# ============================================================
MERCHANTS = [
    dict(mid='M01', name='初芽母婴官方旗舰店', tier='S', cat='纸尿裤', mode='品牌直营', months=36, gmv30=2850000, credit=98, am='林舒'),
    dict(mid='M02', name='臻爱宝奶粉旗舰店', tier='S', cat='奶粉', mode='品牌直营', months=42, gmv30=3420000, credit=96, am='林舒'),
    dict(mid='M03', name='贝诺星洗护旗舰店', tier='S', cat='洗护', mode='品牌直营', months=29, gmv30=2180000, credit=95, am='周川'),
    dict(mid='M04', name='禾润谷辅食官方店', tier='A', cat='辅食', mode='品牌直营', months=24, gmv30=1260000, credit=94, am='周川'),
    dict(mid='M05', name='萌象哺育喂养专营店', tier='A', cat='喂养', mode='联营优选', months=19, gmv30=980000, credit=92, am='陈默'),
    dict(mid='M06', name='小鹿出行装备旗舰店', tier='A', cat='出行装备', mode='品牌直营', months=27, gmv30=1540000, credit=95, am='陈默'),
    dict(mid='M07', name='云朵棉品家居馆', tier='A', cat='纸尿裤', mode='联营优选', months=21, gmv30=1120000, credit=90, am='苏瑾'),
    dict(mid='M08', name='童趣智造玩具官方店', tier='A', cat='玩具', mode='品牌授权', months=18, gmv30=890000, credit=93, am='苏瑾'),
    dict(mid='M09', name='麦田宝宝辅食专营店', tier='B', cat='辅食', mode='品牌授权', months=15, gmv30=520000, credit=91, am='林舒'),
    dict(mid='M10', name='绵羊森林洗护优选店', tier='B', cat='洗护', mode='联营优选', months=14, gmv30=480000, credit=89, am='周川'),
    dict(mid='M11', name='柔润亲肤纸尿裤专卖店', tier='B', cat='纸尿裤', mode='品牌授权', months=16, gmv30=610000, credit=90, am='陈默'),
    dict(mid='M12', name='暖阳喂养器具专营店', tier='B', cat='喂养', mode='品牌授权', months=12, gmv30=430000, credit=88, am='苏瑾'),
    dict(mid='M13', name='乐行童车安全座椅店', tier='B', cat='出行装备', mode='品牌直营', months=17, gmv30=690000, credit=94, am='林舒'),
    dict(mid='M14', name='喜乐童年益智玩具店', tier='B', cat='玩具', mode='联营优选', months=11, gmv30=390000, credit=86, am='周川'),
    dict(mid='M15', name='舒睡宝贝母婴店', tier='B', cat='纸尿裤', mode='品牌授权', months=10, gmv30=350000, credit=85, am='陈默'),
    dict(mid='M16', name='甜心萌宝奶粉专营店', tier='C', cat='奶粉', mode='品牌授权', months=7, gmv30=210000, credit=89, am='苏瑾'),
    dict(mid='M17', name='清新小象洗护店', tier='C', cat='洗护', mode='品牌授权', months=6, gmv30=175000, credit=88, am='林舒'),
    dict(mid='M18', name='优米佳辅食小站', tier='C', cat='辅食', mode='联营优选', months=8, gmv30=240000, credit=90, am='周川'),
    dict(mid='M19', name='乖乖兔喂养用品店', tier='C', cat='喂养', mode='品牌授权', months=5, gmv30=145000, credit=86, am='陈默'),
    dict(mid='M20', name='星河玩具优选店', tier='C', cat='玩具', mode='联营优选', months=6, gmv30=190000, credit=91, am='苏瑾'),
]
M_MAP = {m['mid']: m for m in MERCHANTS}

# ============================================================
# 官方故障公告清单（附件04）
# ============================================================
INCIDENTS = [
    dict(inc_id='INC-20251118-WH02', inc_type='官方物流仓网故障',
         period='2025-11-18 06:00~2025-11-20 12:00',
         scope='华东官方前置仓（杭州/苏州仓）分拣线升级维护停摆54小时，影响样品与道具调拨',
         eligible='GT-04/GT-06/GT-08 涉及官方仓样品寄出与道具调拨任务'),
    dict(inc_id='INC-20251122-SYS03', inc_type='平台数据总线故障',
         period='2025-11-22 10:00~2025-11-24 18:00',
         scope='开放平台会员复购券核销实时回传总线接口延迟，导致部分C端核销链路阻塞',
         eligible='GT-07 会员复购券核销订单统计受阻商家'),
    dict(inc_id='INC-20251126-API05', inc_type='平台开放接口故障',
         period='2025-11-26 09:00~2025-11-28 20:00',
         scope='棉朵BloomBaby达人建联开放API回传队列异常中断，影响签约寄样状态同步',
         eligible='GT-06 母婴达人建联合作数回传受阻商家'),
]
INC_MAP = {i['inc_id']: i for i in INCIDENTS}

# ============================================================
# 不可抗力豁免审批单（附件04：3项已批准 + 2项已驳回）
# ============================================================
EXEMPTIONS = [
    dict(ex_id='EX-01', tid='TK-1107', mid='M03', reason_type='官方仓网分拣停摆',
         inc_id='INC-20251118-WH02', submit_time='2025-11-28 14:20',
         status='已批准', ext_days=7, ext_deadline=EXT_DEADLINE,
         opinion='核实杭州官方样品仓受WH02故障停摆影响直播样机调拨，准予顺延7天至12-07复验'),
    dict(ex_id='EX-02', tid='TK-1114', mid='M06', reason_type='平台达人接口中断',
         inc_id='INC-20251126-API05', submit_time='2025-11-29 10:05',
         status='已批准', ext_days=7, ext_deadline=EXT_DEADLINE,
         opinion='核实API05接口异常导致5位达人挂链回传受阻，准予顺延7天至12-07复验'),
    dict(ex_id='EX-03', tid='TK-1124', mid='M11', reason_type='申报外部快递拥堵',
         inc_id='无匹配官方故障', submit_time='2025-11-30 22:40',
         status='已驳回', ext_days=0, ext_deadline='-',
         opinion='申报理由为第三方通用快递网点拥堵，不在官方仓网公告清单内，且无故障单佐证，驳回豁免'),
    dict(ex_id='EX-04', tid='TK-1132', mid='M16', reason_type='会员券统计总线延迟',
         inc_id='INC-20251122-SYS03', submit_time='2025-11-27 16:35',
         status='已批准', ext_days=7, ext_deadline=EXT_DEADLINE,
         opinion='核实SYS03总线中断导致会员券核销链路受阻3天，准予顺延7天至12-07复验'),
    dict(ex_id='EX-05', tid='TK-1135', mid='M19', reason_type='商家自身排期不足',
         inc_id='无匹配官方故障', submit_time='2025-11-29 19:15',
         status='已驳回', ext_days=0, ext_deadline='-',
         opinion='申报原因为店铺美工与寄样排期人手不足，属商家自身经营原因，不符合不可抗力条件，驳回'),
]
EX_BY_TASK = {e['tid']: e for e in EXEMPTIONS}

# ============================================================
# 36 项任务实例明细（TK-1101 ~ TK-1136）
# 注意：所有系统回传完成值均由 raw_num / raw_den 或 raw_a / raw_b / raw_c 底层流水复算！
# ============================================================
def _pct_calc(a, b):
    return round(a / b * 100.0, 2)

def _sum_minus(a, b, c=0):
    return a + b - c

TASKS = [
    # ---------- M01 (S层: 2必选+1加分 -> 全额解锁) ----------
    dict(tid='TK-1101', mid='M01', code='GT-01', attr='必选', target=98.0,
         desc='11月48h发货率≥98.0%', traffic=3500, rebate=2500,
         self_status='自报已完成', self_val=98.6, self_time='2025-11-30 18:10',
         ev_type='物流单号表', ev_comp='完整', self_note='全月仓配稳定达标',
         raw_desc='48h内揽收2465单 / 应发总单2500单', raw_parts=(2465, 2500, 0), calc_mode='pct'),
    dict(tid='TK-1102', mid='M01', code='GT-04', attr='必选', target=20,
         desc='新品上新动销SKU≥20个', traffic=3000, rebate=2000,
         self_status='自报已完成', self_val=22, self_time='2025-11-29 15:20',
         ev_type='后台导出表', ev_comp='完整', self_note='新品拉链裤与护臀膏动销良好',
         raw_desc='站内首销16个 + 内容带货8个 - 退货无效2个', raw_parts=(16, 8, 2), calc_mode='sum_minus'),
    dict(tid='TK-1103', mid='M01', code='GT-05', attr='加分', target=25,
         desc='育儿短视频/图文种草≥25条', traffic=2000, rebate=1500,
         self_status='自报已完成', self_val=27, self_time='2025-11-30 11:45',
         ev_type='达人链接清单', ev_comp='完整', self_note='已全部通过内容审核',
         raw_desc='审核通过短视频18条 + 图文笔记9条', raw_parts=(18, 9, 0), calc_mode='sum_minus'),

    # ---------- M02 (S层: 1必选+1加分容差95% -> 全额解锁) ----------
    dict(tid='TK-1104', mid='M02', code='GT-02', attr='必选', target=100.0,
         desc='详情页育儿安全标识覆盖率=100.0%', traffic=3500, rebate=2500,
         self_status='自报已完成', self_val=100.0, self_time='2025-11-25 16:00',
         ev_type='活动截图', ev_comp='完整', self_note='40款在售奶粉已全量更新段位喂养标识',
         raw_desc='已配置规范标识40款 / 在售应配40款', raw_parts=(40, 40, 0), calc_mode='pct'),
    dict(tid='TK-1105', mid='M02', code='GT-06', attr='加分', target=20,
         desc='母婴达人建联合作≥20位', traffic=2500, rebate=1500,
         self_status='自报进行中', self_val=19, self_time='2025-11-30 21:00',
         ev_type='达人链接清单', ev_comp='完整', self_note='实寄出并挂链19位，第20位待排期',
         raw_desc='已签样寄出且挂链19位（1位未挂链未计入）', raw_parts=(19, 0, 0), calc_mode='sum_minus'),

    # ---------- M03 (S层: 1必选+1加分不可抗力豁免 -> 部分阶梯解锁含顺延冻结) ----------
    dict(tid='TK-1106', mid='M03', code='GT-07', attr='必选', target=300,
         desc='会员复购券核销订单≥300单', traffic=3000, rebate=2500,
         self_status='自报已完成', self_val=315, self_time='2025-11-30 19:30',
         ev_type='后台导出表', ev_comp='完整', self_note='洗护会员月核销超目标',
         raw_desc='核销成交328单 - 取消退款13单', raw_parts=(328, 0, 13), calc_mode='sum_minus'),
    dict(tid='TK-1107', mid='M03', code='GT-08', attr='加分', target=20,
         desc='育儿主题直播场次≥20场', traffic=2000, rebate=1500,
         self_status='已申请延期', self_val=14, self_time='2025-11-28 14:20',
         ev_type='活动截图', ev_comp='完整', self_note='受杭州官方仓停摆影响样机调拨，已报EX-01',
         raw_desc='有效开播≥60分钟场次14场（豁免顺延待复验）', raw_parts=(14, 0, 0), calc_mode='sum_minus'),

    # ---------- M04 (A层: 2必选1过1未过90%+1加分过 -> 必选50%阶梯80%, 加分前置未通回收) ----------
    dict(tid='TK-1108', mid='M04', code='GT-04', attr='必选', target=10,
         desc='新品上新动销SKU≥10个', traffic=2000, rebate=1000,
         self_status='自报已完成', self_val=11, self_time='2025-11-28 11:00',
         ev_type='后台导出表', ev_comp='完整', self_note='辅食果泥新品全部动销',
         raw_desc='站内首销8个 + 内容带货4个 - 退货无效1个', raw_parts=(8, 4, 1), calc_mode='sum_minus'),
    dict(tid='TK-1109', mid='M04', code='GT-07', attr='必选', target=200,
         desc='会员复购券核销订单≥200单', traffic=2500, rebate=1500,
         self_status='自报进行中', self_val=180, self_time='2025-11-30 22:15',
         ev_type='后台导出表', ev_comp='完整', self_note='部分券待收货核销，目前180单',
         raw_desc='核销成交192单 - 取消退款12单', raw_parts=(192, 0, 12), calc_mode='sum_minus'),
    dict(tid='TK-1110', mid='M04', code='GT-05', attr='加分', target=20,
         desc='育儿短视频/图文种草≥20条', traffic=1500, rebate=500,
         self_status='自报已完成', self_val=21, self_time='2025-11-29 17:40',
         ev_type='达人链接清单', ev_comp='完整', self_note='辅食食谱图文反响佳',
         raw_desc='审核通过短视频13条 + 图文笔记8条', raw_parts=(13, 8, 0), calc_mode='sum_minus'),

    # ---------- M05 (A层: 1必选刚性98%临界未过 + 1加分过 -> 必选0%全体未解锁回收) ----------
    dict(tid='TK-1111', mid='M05', code='GT-02', attr='必选', target=100.0,
         desc='详情页育儿安全标识覆盖率=100.0%', traffic=2000, rebate=1000,
         self_status='自报进行中', self_val=98.0, self_time='2025-11-30 20:50',
         ev_type='活动截图', ev_comp='完整', self_note='49款已配，1款新测吸管杯尚待图审',
         raw_desc='已配置规范标识49款 / 在售应配50款', raw_parts=(49, 50, 0), calc_mode='pct'),
    dict(tid='TK-1112', mid='M05', code='GT-05', attr='加分', target=20,
         desc='育儿短视频/图文种草≥20条', traffic=1200, rebate=800,
         self_status='自报已完成', self_val=22, self_time='2025-11-29 14:10',
         ev_type='达人链接清单', ev_comp='完整', self_note='奶瓶清洗测评种草完成',
         raw_desc='审核通过短视频14条 + 图文笔记8条', raw_parts=(14, 8, 0), calc_mode='sum_minus'),

    # ---------- M06 (A层: 1必选过 + 1加分豁免批准 -> 部分阶梯解锁含顺延冻结) ----------
    dict(tid='TK-1113', mid='M06', code='GT-01', attr='必选', target=98.0,
         desc='11月48h发货率≥98.0%', traffic=2500, rebate=1500,
         self_status='自报已完成', self_val=98.5, self_time='2025-11-30 19:00',
         ev_type='物流单号表', ev_comp='完整', self_note='安全座椅仓配全部按时揽收',
         raw_desc='48h内揽收1182单 / 应发总单1200单', raw_parts=(1182, 1200, 0), calc_mode='pct'),
    dict(tid='TK-1114', mid='M06', code='GT-06', attr='加分', target=20,
         desc='母婴达人建联合作≥20位', traffic=1500, rebate=1000,
         self_status='已申请延期', self_val=15, self_time='2025-11-29 10:05',
         ev_type='达人链接清单', ev_comp='完整', self_note='开放平台API异常回传受阻，已提交EX-02',
         raw_desc='已签样寄出且挂链15位（豁免顺延待复验）', raw_parts=(15, 0, 0), calc_mode='sum_minus'),

    # ---------- M07 (A层: 1必选过 + 1加分虚假自报 -> 必选80%折减部分解锁, 信用-5) ----------
    dict(tid='TK-1115', mid='M07', code='GT-03', attr='必选', target=100.0,
         desc='会员复购券按期配置上线率=100.0%', traffic=2500, rebate=1500,
         self_status='自报已完成', self_val=100.0, self_time='2025-11-10 12:00',
         ev_type='活动截图', ev_comp='完整', self_note='10档复购券均已按期上线',
         raw_desc='按期生效复购券10档 / 应配置10档', raw_parts=(10, 10, 0), calc_mode='pct'),
    dict(tid='TK-1116', mid='M07', code='GT-07', attr='加分', target=200,
         desc='会员复购券核销订单≥200单', traffic=2000, rebate=1500,
         self_status='自报已完成', self_val=205, self_time='2025-11-30 21:40',
         ev_type='后台导出表', ev_comp='残缺', self_note='商家汇总表含已退款与作废单，勾选已完成',
         raw_desc='核销成交156单 - 取消退款12单（系统实绩144单）', raw_parts=(156, 0, 12), calc_mode='sum_minus'),

    # ---------- M08 (A层: 1必选过 + 1加分过 -> 全额解锁) ----------
    dict(tid='TK-1117', mid='M08', code='GT-04', attr='必选', target=20,
         desc='新品上新动销SKU≥20个', traffic=2000, rebate=1500,
         self_status='自报已完成', self_val=20, self_time='2025-11-29 20:00',
         ev_type='后台导出表', ev_comp='完整', self_note='益智早教积木新品刚好达标',
         raw_desc='站内首销15个 + 内容带货6个 - 退货无效1个', raw_parts=(15, 6, 1), calc_mode='sum_minus'),
    dict(tid='TK-1118', mid='M08', code='GT-08', attr='加分', target=12,
         desc='育儿主题直播场次≥12场', traffic=1500, rebate=1000,
         self_status='自报已完成', self_val=13, self_time='2025-11-30 17:30',
         ev_type='活动截图', ev_comp='完整', self_note='共完成13场有效自播',
         raw_desc='有效开播≥60分钟场次13场', raw_parts=(13, 0, 0), calc_mode='sum_minus'),

    # ---------- M09 (B层: 1必选过 + 1加分容差95% -> 全额解锁) ----------
    dict(tid='TK-1119', mid='M09', code='GT-01', attr='必选', target=98.0,
         desc='11月48h发货率≥98.0%', traffic=2000, rebate=1000,
         self_status='自报已完成', self_val=98.2, self_time='2025-11-30 16:40',
         ev_type='物流单号表', ev_comp='完整', self_note='常温辅食发货稳定',
         raw_desc='48h内揽收982单 / 应发总单1000单', raw_parts=(982, 1000, 0), calc_mode='pct'),
    dict(tid='TK-1120', mid='M09', code='GT-05', attr='加分', target=20,
         desc='育儿短视频/图文种草≥20条', traffic=1500, rebate=500,
         self_status='自报进行中', self_val=19, self_time='2025-11-30 22:00',
         ev_type='达人链接清单', ev_comp='完整', self_note='最后1条审核中，实过19条',
         raw_desc='审核通过短视频12条 + 图文笔记7条', raw_parts=(12, 7, 0), calc_mode='sum_minus'),

    # ---------- M10 (B层: 1必选容差96% + 1加分未达标80% -> 部分阶梯解锁) ----------
    dict(tid='TK-1121', mid='M10', code='GT-04', attr='必选', target=25,
         desc='新品上新动销SKU≥25个', traffic=2000, rebate=1000,
         self_status='自报进行中', self_val=24, self_time='2025-11-30 21:30',
         ev_type='后台导出表', ev_comp='完整', self_note='实销24个新品，差1个达25',
         raw_desc='站内首销18个 + 内容带货7个 - 退货无效1个', raw_parts=(18, 7, 1), calc_mode='sum_minus'),
    dict(tid='TK-1122', mid='M10', code='GT-06', attr='加分', target=10,
         desc='母婴达人建联合作≥10位', traffic=1400, rebate=800,
         self_status='自报进行中', self_val=8, self_time='2025-11-30 20:10',
         ev_type='达人链接清单', ev_comp='完整', self_note='完成8位洗护垂类达人合作',
         raw_desc='已签样寄出且挂链8位', raw_parts=(8, 0, 0), calc_mode='sum_minus'),

    # ---------- M11 (B层: 2必选 1过+1豁免驳回未达标88% -> 50%阶梯80%) ----------
    dict(tid='TK-1123', mid='M11', code='GT-01', attr='必选', target=98.0,
         desc='11月48h发货率≥98.0%', traffic=2000, rebate=1000,
         self_status='自报已完成', self_val=98.1, self_time='2025-11-30 18:50',
         ev_type='物流单号表', ev_comp='完整', self_note='1079单及时揽收',
         raw_desc='48h内揽收1079单 / 应发总单1100单', raw_parts=(1079, 1100, 0), calc_mode='pct'),
    dict(tid='TK-1124', mid='M11', code='GT-07', attr='必选', target=100,
         desc='会员复购券核销订单≥100单', traffic=1500, rebate=1000,
         self_status='已申请延期', self_val=88, self_time='2025-11-30 22:40',
         ev_type='后台导出表', ev_comp='完整', self_note='补报EX-03申请延期被驳回',
         raw_desc='核销成交95单 - 取消退款7单', raw_parts=(95, 0, 7), calc_mode='sum_minus'),

    # ---------- M12 (B层: 1必选过 + 1加分未达标90% -> 部分阶梯解锁) ----------
    dict(tid='TK-1125', mid='M12', code='GT-03', attr='必选', target=100.0,
         desc='会员复购券按期配置上线率=100.0%', traffic=1500, rebate=1000,
         self_status='自报已完成', self_val=100.0, self_time='2025-11-12 09:30',
         ev_type='活动截图', ev_comp='完整', self_note='10项会员券全部上线',
         raw_desc='按期生效复购券10档 / 应配置10档', raw_parts=(10, 10, 0), calc_mode='pct'),
    dict(tid='TK-1126', mid='M12', code='GT-05', attr='加分', target=20,
         desc='育儿短视频/图文种草≥20条', traffic=1000, rebate=600,
         self_status='自报进行中', self_val=18, self_time='2025-11-30 21:20',
         ev_type='达人链接清单', ev_comp='完整', self_note='实过18条，2条尚待二审',
         raw_desc='审核通过短视频11条 + 图文笔记7条', raw_parts=(11, 7, 0), calc_mode='sum_minus'),

    # ---------- M13 (B层: 1必选过 + 1加分容差98% -> 全额解锁) ----------
    dict(tid='TK-1127', mid='M13', code='GT-02', attr='必选', target=100.0,
         desc='详情页育儿安全标识覆盖率=100.0%', traffic=2000, rebate=1000,
         self_status='自报已完成', self_val=100.0, self_time='2025-11-22 14:15',
         ev_type='活动截图', ev_comp='完整', self_note='30款出行装备全部配齐国标说明',
         raw_desc='已配置规范标识30款 / 在售应配30款', raw_parts=(30, 30, 0), calc_mode='pct'),
    dict(tid='TK-1128', mid='M13', code='GT-07', attr='加分', target=100,
         desc='会员复购券核销订单≥100单', traffic=1500, rebate=1000,
         self_status='自报进行中', self_val=98, self_time='2025-11-30 22:30',
         ev_type='后台导出表', ev_comp='完整', self_note='净核销98单，达98%',
         raw_desc='核销成交104单 - 取消退款6单', raw_parts=(104, 0, 6), calc_mode='sum_minus'),

    # ---------- M14 (B层: 1必选刚性96%虚假自报 -> 未解锁回收, 信用-5) ----------
    dict(tid='TK-1129', mid='M14', code='GT-01', attr='必选', target=98.0,
         desc='11月48h发货率≥98.0%', traffic=1800, rebate=1000,
         self_status='自报已完成', self_val=98.5, self_time='2025-11-30 20:00',
         ev_type='物流单号表', ev_comp='残缺', self_note='只上传部分打单时间截图勾选已完成',
         raw_desc='48h内揽收768单 / 应发总单800单', raw_parts=(768, 800, 0), calc_mode='pct'),

    # ---------- M15 (B层: 1必选数量40%虚假自报 -> 未解锁回收, 信用-5) ----------
    dict(tid='TK-1130', mid='M15', code='GT-04', attr='必选', target=10,
         desc='新品上新动销SKU≥10个', traffic=1200, rebate=600,
         self_status='自报已完成', self_val=10, self_time='2025-11-30 19:50',
         ev_type='后台导出表', ev_comp='残缺', self_note='将未付款加购SKU也算作动销勾选完成',
         raw_desc='站内首销3个 + 内容带货1个 - 退货无效0个', raw_parts=(3, 1, 0), calc_mode='sum_minus'),

    # ---------- M16 (C层: 1必选过 + 1加分豁免批准 -> 部分阶梯解锁含顺延冻结) ----------
    dict(tid='TK-1131', mid='M16', code='GT-03', attr='必选', target=100.0,
         desc='会员复购券按期配置上线率=100.0%', traffic=1200, rebate=800,
         self_status='自报已完成', self_val=100.0, self_time='2025-11-15 10:00',
         ev_type='活动截图', ev_comp='完整', self_note='8档复购券全部生效',
         raw_desc='按期生效复购券8档 / 应配置8档', raw_parts=(8, 8, 0), calc_mode='pct'),
    dict(tid='TK-1132', mid='M16', code='GT-07', attr='加分', target=100,
         desc='会员复购券核销订单≥100单', traffic=800, rebate=700,
         self_status='已申请延期', self_val=60, self_time='2025-11-27 16:35',
         ev_type='后台导出表', ev_comp='完整', self_note='受SYS03总线中断影响核销链路，已报EX-04',
         raw_desc='核销成交63单 - 取消退款3单（豁免顺延待复验）', raw_parts=(63, 0, 3), calc_mode='sum_minus'),

    # ---------- M17 (C层: 1必选刚性96%诚实未过 -> 未解锁回收) ----------
    dict(tid='TK-1133', mid='M17', code='GT-01', attr='必选', target=98.0,
         desc='11月48h发货率≥98.0%', traffic=1200, rebate=600,
         self_status='自报进行中', self_val=96.0, self_time='2025-11-30 22:10',
         ev_type='物流单号表', ev_comp='完整', self_note='实发96.0%，未达98.0%刚性线',
         raw_desc='48h内揽收480单 / 应发总单500单', raw_parts=(480, 500, 0), calc_mode='pct'),

    # ---------- M18 (C层: 1必选数量容差95% -> 全额解锁) ----------
    dict(tid='TK-1134', mid='M18', code='GT-05', attr='必选', target=20,
         desc='育儿短视频/图文种草≥20条', traffic=1200, rebate=800,
         self_status='自报进行中', self_val=19, self_time='2025-11-30 21:55',
         ev_type='达人链接清单', ev_comp='完整', self_note='通过19条，差1条完成',
         raw_desc='审核通过短视频13条 + 图文笔记6条', raw_parts=(13, 6, 0), calc_mode='sum_minus'),

    # ---------- M19 (C层: 1必选数量50%豁免驳回未达标 -> 未解锁回收) ----------
    dict(tid='TK-1135', mid='M19', code='GT-06', attr='必选', target=10,
         desc='母婴达人建联合作≥10位', traffic=1000, rebate=500,
         self_status='已申请延期', self_val=5, self_time='2025-11-29 19:15',
         ev_type='达人链接清单', ev_comp='完整', self_note='申报EX-05自身排期不足被驳回',
         raw_desc='已签样寄出且挂链5位', raw_parts=(5, 0, 0), calc_mode='sum_minus'),

    # ---------- M20 (C层: 1必选足额达标 -> 全额解锁) ----------
    dict(tid='TK-1136', mid='M20', code='GT-08', attr='必选', target=4,
         desc='育儿主题直播场次≥4场', traffic=1000, rebate=500,
         self_status='自报已完成', self_val=5, self_time='2025-11-29 21:00',
         ev_type='活动截图', ev_comp='完整', self_note='超额开播5场有效直播',
         raw_desc='有效开播≥60分钟场次5场', raw_parts=(5, 0, 0), calc_mode='sum_minus'),
]

assert len(MERCHANTS) == 20, f'MERCHANTS={len(MERCHANTS)}'
assert len(TASKS) == 36, f'TASKS={len(TASKS)}'

# ============================================================
# 核心复算引擎：TRK-01 ~ TRK-07
# ============================================================
def compute_sys_val(t):
    a, b, c = t['raw_parts']
    if t['calc_mode'] == 'pct':
        return _pct_calc(a, b)
    return _sum_minus(a, b, c)


def evaluate_task(t):
    tpl = TPL_MAP[t['code']]
    kind = tpl['kind']
    sys_val = compute_sys_val(t)
    ratio = round(sys_val / t['target'] * 100.0, 2)
    ex = EX_BY_TASK.get(t['tid'])

    # 1. TRK-04 不可抗力豁免优先检查
    if ex and ex['status'] == '已批准':
        task_status = '顺延-不可抗力豁免'
        passed = False
        is_exempt = True
        is_false = False
        credit_deduct = 0
        basis = f"命中已批准豁免{ex['ex_id']}({ex['inc_id']}), 顺延7天至{EXT_DEADLINE}"
    else:
        is_exempt = False
        if kind == '刚性指标类':
            strict_pass = (sys_val >= t['target'])
            if strict_pass:
                task_status = '通过-足额达标'
                passed = True
                is_false = False
                credit_deduct = 0
                basis = f"刚性指标系统值{sys_val}{tpl['unit']}≥目标{t['target']}{tpl['unit']}"
            elif t['self_status'] == '自报已完成' or t['self_val'] >= t['target']:
                task_status = '驳回-虚假自报'
                passed = False
                is_false = True
                credit_deduct = CREDIT_PENALTY
                basis = f"自报完成({t['self_val']})而系统仅{sys_val}{tpl['unit']}＜刚性目标{t['target']}{tpl['unit']}, TRK-02驳回"
            else:
                task_status = '未达标-刚性不豁免'
                passed = False
                is_false = False
                credit_deduct = 0
                basis = f"刚性指标达成比{ratio:.2f}%＜100%, 即使∈[95%,100%)亦不适用TRK-03容差"
        else:
            # 数量推进类
            if sys_val >= t['target']:
                task_status = '通过-足额达标'
                passed = True
                is_false = False
                credit_deduct = 0
                basis = f"系统实绩{sys_val}{tpl['unit']}≥目标{t['target']}{tpl['unit']}"
            elif ratio >= 95.0:
                # 临界容差窗口 [95%, 100%)
                if t['self_status'] == '自报已完成' and t['self_val'] > sys_val * 1.1:
                    task_status = '驳回-虚假自报'
                    passed = False
                    is_false = True
                    credit_deduct = CREDIT_PENALTY
                    basis = f"自报严重虚高({t['self_val']} vs {sys_val}), TRK-02驳回"
                else:
                    task_status = '通过-容差视同达标'
                    passed = True
                    is_false = False
                    credit_deduct = 0
                    basis = f"数量类达成比{ratio:.2f}%∈[95%,100%), 触发TRK-03容差视同达标"
            else:
                if t['self_status'] == '自报已完成' or t['self_val'] >= t['target']:
                    task_status = '驳回-虚假自报'
                    passed = False
                    is_false = True
                    credit_deduct = CREDIT_PENALTY
                    basis = f"自报完成({t['self_val']})而系统仅{sys_val}{tpl['unit']}({ratio:.2f}%＜95%), TRK-02驳回"
                else:
                    task_status = '未达标-正常未完成'
                    passed = False
                    is_false = False
                    credit_deduct = 0
                    ex_note = f"（含豁免驳回{ex['ex_id']}）" if ex else ''
                    basis = f"数量类达成比{ratio:.2f}%＜95%{ex_note}, 判定未达标"

    base_total = t['traffic'] + t['rebate']
    # TRK-06 催办优先级（对未达标/驳回/顺延任务分级）
    if passed:
        urge_tier = '无需催办'
        urge_action = '已验收达标闭环，按商家结算结果发放'
    elif task_status == '顺延-不可抗力豁免':
        urge_tier = '自动顺延'
        urge_action = f'12-05温和提醒，顺延至{EXT_DEADLINE}复验'
    elif kind == '刚性指标类' or ratio < 60.0 or (base_total < 2000 and ratio < 85.0):
        urge_tier = '回收作废'
        urge_action = '刚性锁盘或滞后过深/低价值，直接回收预算不再催办'
    elif base_total >= 3000 or is_false:
        urge_tier = '紧急催办'
        urge_action = f'P1高优触达：AM于24h内电联，限{RECHECK_DEADLINE}前补证/重做申诉'
    else:
        urge_tier = '常规提醒'
        urge_action = f'P2站内信通知：提醒商家于{RECHECK_DEADLINE}前补传遗漏回执'

    return dict(
        tid=t['tid'], mid=t['mid'], code=t['code'], name=tpl['name'],
        kind=kind, attr=t['attr'], unit=tpl['unit'], target=t['target'],
        sys_val=sys_val, ratio=ratio, ex_id=ex['ex_id'] if ex else '-',
        ex_status=ex['status'] if ex else '-',
        task_status=task_status, passed=passed, is_exempt=is_exempt,
        is_false=is_false, credit_deduct=credit_deduct, basis=basis,
        traffic=t['traffic'], rebate=t['rebate'], base_total=base_total,
        urge_tier=urge_tier, urge_action=urge_action,
    )


TASK_RES = {t['tid']: evaluate_task(t) for t in TASKS}


def evaluate_merchants():
    m_res = {}
    for m in MERCHANTS:
        mid = m['mid']
        mtasks = [TASK_RES[t['tid']] for t in TASKS if t['mid'] == mid]
        req = [x for x in mtasks if x['attr'] == '必选']
        bon = [x for x in mtasks if x['attr'] == '加分']

        req_total = len(req)
        req_exempt = sum(1 for x in req if x['is_exempt'])
        req_eval = req_total - req_exempt
        req_pass = sum(1 for x in req if x['passed'])
        req_rate = round(req_pass / req_eval * 100.0, 2) if req_eval > 0 else 100.0

        bon_total = len(bon)
        bon_exempt = sum(1 for x in bon if x['is_exempt'])
        bon_eval = bon_total - bon_exempt
        bon_pass = sum(1 for x in bon if x['passed'])
        bon_rate = round(bon_pass / bon_eval * 100.0, 2) if bon_eval > 0 else None

        false_cnt = sum(1 for x in mtasks if x['is_false'])
        req_false = any(x['is_false'] for x in req)
        bon_false = any(x['is_false'] for x in bon)
        credit_deduct = sum(x['credit_deduct'] for x in mtasks)
        final_credit = m['credit'] - credit_deduct

        # TRK-05 商家权益解锁判定与系数核算
        if req_false or req_rate < 50.0:
            unlock_tier = '未解锁回收'
            req_coef = 0.0
            bon_coef = 0.0
            unlock_note = '必选虚假自报或必选完成率＜50%，当月全额回收'
        elif req_rate < 100.0:
            # 50% <= req_rate < 100%, 且无虚假自报
            unlock_tier = '部分阶梯解锁'
            req_coef = 0.8
            bon_coef = 0.0  # 必选前置门槛未全通，加分不解锁
            unlock_note = '必选完成率∈[50%,100%)，已达标必选按80%阶梯解锁，加分前置未通回收'
        elif bon_false:
            # 必选100%达标，但加分出现虚假自报
            unlock_tier = '部分阶梯解锁'
            req_coef = 0.8
            bon_coef = 0.0
            unlock_note = '必选全通但加分虚假自报，必选按80%诚信折减解锁，虚假加分回收'
        elif (bon_eval > 0 and bon_pass < bon_eval) or bon_exempt > 0 or req_exempt > 0:
            unlock_tier = '部分阶梯解锁'
            req_coef = 1.0
            bon_coef = 1.0
            if bon_exempt > 0 and bon_pass == bon_eval:
                unlock_note = '必选100%全额发放，加分项因不可抗力豁免顺延冻结7天'
            else:
                unlock_note = '必选100%全额发放，已达标加分按项解锁，未达标加分回收'
        else:
            unlock_tier = '全额解锁'
            req_coef = 1.0
            bon_coef = 1.0
            unlock_note = '必选与加分应验收任务100%达标，全额发放'

        # 将系数精确分摊至每项任务，确保任务层与商家层对账 100% 一致
        t_unlocked = r_unlocked = 0
        t_frozen = r_frozen = 0
        t_recycled = r_recycled = 0

        for x in mtasks:
            if x['is_exempt']:
                tu, ru = 0, 0
                tf, rf = x['traffic'], x['rebate']
                tr, rr = 0, 0
            elif x['passed']:
                coef = req_coef if x['attr'] == '必选' else bon_coef
                tu = int(round(x['traffic'] * coef))
                ru = int(round(x['rebate'] * coef))
                tf, rf = 0, 0
                tr = x['traffic'] - tu
                rr = x['rebate'] - ru
            else:
                tu, ru = 0, 0
                tf, rf = 0, 0
                tr, rr = x['traffic'], x['rebate']

            assert tu + tf + tr == x['traffic']
            assert ru + rf + rr == x['rebate']
            x['traffic_unlocked'] = tu
            x['rebate_unlocked'] = ru
            x['unlocked_total'] = tu + ru
            x['traffic_frozen'] = tf
            x['rebate_frozen'] = rf
            x['frozen_total'] = tf + rf
            x['traffic_recycled'] = tr
            x['rebate_recycled'] = rr
            x['recycled_total'] = tr + rr

            t_unlocked += tu
            r_unlocked += ru
            t_frozen += tf
            r_frozen += rf
            t_recycled += tr
            r_recycled += rr

        budget_traffic = sum(x['traffic'] for x in mtasks)
        budget_rebate = sum(x['rebate'] for x in mtasks)
        budget_total = budget_traffic + budget_rebate
        unlocked_total = t_unlocked + r_unlocked
        frozen_total = t_frozen + r_frozen
        recycled_total = t_recycled + r_recycled
        assert unlocked_total + frozen_total + recycled_total == budget_total

        m_res[mid] = dict(
            mid=mid, name=m['name'], tier=m['tier'], cat=m['cat'], mode=m['mode'],
            init_credit=m['credit'], credit_deduct=credit_deduct, final_credit=final_credit,
            task_cnt=len(mtasks), req_total=req_total, req_pass=req_pass, req_exempt=req_exempt,
            req_eval=req_eval, req_rate=req_rate,
            bon_total=bon_total, bon_pass=bon_pass, bon_exempt=bon_exempt,
            bon_eval=bon_eval, bon_rate=bon_rate,
            false_cnt=false_cnt, unlock_tier=unlock_tier,
            req_coef=req_coef, bon_coef=bon_coef, unlock_note=unlock_note,
            budget_traffic=budget_traffic, budget_rebate=budget_rebate, budget_total=budget_total,
            traffic_unlocked=t_unlocked, rebate_unlocked=r_unlocked, unlocked_total=unlocked_total,
            traffic_frozen=t_frozen, rebate_frozen=r_frozen, frozen_total=frozen_total,
            traffic_recycled=t_recycled, rebate_recycled=r_recycled, recycled_total=recycled_total,
        )
    return m_res


MERCHANT_RES = evaluate_merchants()


# ============================================================
# 通用写表助手
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01 商家档案与任务分配清单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = [[m['mid'], m['name'], m['tier'], m['cat'], m['mode'], m['months'],
               m['gmv30'], m['credit'], m['am']] for m in MERCHANTS]
    write_table(wb, '商家分层档案', '棉朵BloomBaby严选开放平台 · 11月成长任务参与商家档案（20家）',
                ['商家ID', '商家名称', '商家层级', '主营品类', '合作模式', '入驻月数',
                 '近30日基础GMV元', '初始信用分', '运营对接人'],
                m_rows, [10, 24, 10, 12, 12, 10, 16, 12, 12])

    t_rows = []
    for t in TASKS:
        tpl = TPL_MAP[t['code']]
        t_rows.append([t['tid'], t['mid'], M_MAP[t['mid']]['tier'], t['code'], tpl['name'],
                       tpl['kind'], t['attr'], t['desc'], t['target'], tpl['unit'],
                       WINDOW, ANCHOR_TIME, t['traffic'], t['rebate'], t['traffic'] + t['rebate']])
    write_table(wb, '成长任务分配明细', '2025年11月商家成长激励任务分配明细（共36项）',
                ['任务实例ID', '商家ID', '商家层级', '任务编码', '任务名称', '任务类别', '任务属性',
                 '目标口径说明', '目标值', '计量单位', '任务窗口', '验收截止时间',
                 '流量券基准元', '返点基准元', '任务总预算元'],
                t_rows, [12, 10, 10, 10, 22, 12, 8, 30, 10, 10, 22, 18, 14, 14, 14])

    tpl_rows = [[x['code'], x['name'], x['kind'], x['unit'], x['formula'],
                 x['tolerance_ok'], x['note']] for x in TEMPLATES]
    write_table(wb, '任务模板与口径基准', '成长任务模板与验收属性对照表（GT-01~GT-08）',
                ['任务编码', '任务名称', '任务类别', '计量单位', '系统指标复算公式',
                 '是否适用95%容差', '业务说明'],
                tpl_rows, [10, 24, 12, 10, 44, 30, 36])
    wb.save(os.path.join(ATT, '附件01_商家档案与任务分配清单.xlsx'))

    # ---------- 附件02 商家自报进度与举证台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    s_rows = [[t['tid'], t['mid'], M_MAP[t['mid']]['name'], t['code'], TPL_MAP[t['code']]['name'],
               t['self_status'], t['self_val'], TPL_MAP[t['code']]['unit'],
               t['self_time'], t['ev_type'], t['ev_comp'], t['self_note']] for t in TASKS]
    write_table(wb, '商家自报明细', f'商家自报成长任务进度台账（截止 {ANCHOR_TIME}，共36项）',
                ['任务实例ID', '商家ID', '商家名称', '任务编码', '任务名称', '商家自报状态',
                 '商家自报完成值', '单位', '自报提交时间', '举证材料类型', '举证完整度', '自报备注'],
                s_rows, [12, 10, 22, 10, 22, 14, 14, 8, 18, 14, 12, 36])

    abn_rows = []
    for t in TASKS:
        if t['ev_comp'] != '完整' or t['self_status'] == '已申请延期':
            abn_rows.append([t['tid'], t['mid'], t['self_status'], t['ev_comp'], t['self_note']])
    write_table(wb, '举证与异常备注', '举证残缺及延期申报特别备注表',
                ['任务实例ID', '商家ID', '自报状态', '举证完整度', '备注说明'],
                abn_rows, [12, 10, 14, 12, 56])
    wb.save(os.path.join(ATT, '附件02_商家自报进度与举证台账.xlsx'))

    # ---------- 附件03 平台数据总线系统回传明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sys_rows = []
    raw_rows = []
    for t in TASKS:
        tpl = TPL_MAP[t['code']]
        sv = compute_sys_val(t)
        a, b, c = t['raw_parts']
        ex = EX_BY_TASK.get(t['tid'])
        col_state = '接口受限/待顺延复验' if (ex and ex['status'] == '已批准') else '正常采集锁盘'
        sys_rows.append([t['tid'], t['mid'], f'BUS-{t["code"]}', WINDOW, ANCHOR_TIME,
                         sv, tpl['unit'], col_state])
        raw_rows.append([t['tid'], t['mid'], t['code'], tpl['name'], t['calc_mode'],
                         a, b, c, sv, tpl['unit'], t['raw_desc']])
    write_table(wb, '系统回传主表', f'平台数据总线系统回传完成值（收口对账时间 {ANCHOR_TIME}）',
                ['任务实例ID', '商家ID', '数据总线指标编码', '回传统计周期', '对账时间',
                 '系统回传完成值', '单位', '系统采集状态'],
                sys_rows, [12, 10, 16, 22, 18, 16, 8, 22])
    write_table(wb, '系统底层流水核验明细', '系统回传值底层流水复算明细（用于独立复算核验）',
                ['任务实例ID', '商家ID', '任务编码', '任务名称', '复算模式',
                 '原始项A/分子', '原始项B/分母', '扣减项C', '复算系统完成值', '单位', '底层流水明细说明'],
                raw_rows, [12, 10, 10, 22, 12, 14, 14, 10, 16, 8, 44])
    wb.save(os.path.join(ATT, '附件03_平台数据总线系统回传明细.xlsx'))

    # ---------- 附件04 不可抗力豁免审批与沟通记录 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ex_rows = [[e['ex_id'], e['tid'], e['mid'], M_MAP[e['mid']]['name'], e['reason_type'],
                e['inc_id'], e['submit_time'], e['status'], e['ext_days'], e['ext_deadline'],
                e['opinion']] for e in EXEMPTIONS]
    write_table(wb, '不可抗力豁免审批单', '11月成长任务不可抗力延期豁免申请与审批结果（共5单）',
                ['豁免单号', '任务实例ID', '商家ID', '商家名称', '申请事由类型', '关联官方故障单号',
                 '提交时间', '审批结论', '顺延天数', '顺延截止时间', '审批意见'],
                ex_rows, [10, 12, 10, 22, 18, 20, 18, 12, 10, 18, 48])

    inc_rows = [[i['inc_id'], i['inc_type'], i['period'], i['scope'], i['eligible']] for i in INCIDENTS]
    write_table(wb, '官方故障公告清单', '棉朵BloomBaby严选开放平台 2025年11月官方仓网与系统故障公告',
                ['故障单号', '故障类型', '影响时段', '故障影响范围', '适用豁免任务范围'],
                inc_rows, [20, 18, 30, 48, 36])

    comm_rows = [
        ['2025-11-25 10:00', '全量任务未完商家(15家)', '站内信+企微群', '月末倒计时5日提醒，要求及时核对自报与真实进度', '系统自动触达'],
        ['2025-11-28 15:00', 'M03/M06/M16', '豁免审批工单', '确认关联官方故障单WH02/API05/SYS03并批复顺延7天', '已批准豁免'],
        ['2025-11-29 19:30', 'M19', '豁免审批工单', '驳回M19自身排期不足申请，提示按期完结或回收', '已驳回'],
        ['2025-11-30 22:50', 'M11', '豁免审批工单', '驳回M11无官方故障佐证的第三方快递拥堵申请', '已驳回'],
        ['2025-11-30 23:00', 'M07/M14/M15', '数据总线预警', '系统监测自报与回传差异过大，转入月末交叉核验驳回队列', '待收口处置'],
    ]
    write_table(wb, '月度催办与触达日志', '11月日常任务过程中催办与预警触达记录',
                ['触达时间', '涉及对象', '触达渠道', '沟通内容摘要', '阶段结果'],
                comm_rows, [18, 22, 16, 48, 16])
    wb.save(os.path.join(ATT, '附件04_不可抗力豁免审批与沟通记录.xlsx'))

    # ---------- 附件05 任务验收规则与权益核算口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['TRK-01', '任务分类与数据口径',
         '成长任务分为「刚性指标类」（GT-01/02/03，要求100%达到目标值）与「数量推进类」（GT-04/05/06/07/08），并标注「必选/加分」属性。验收实绩唯一以附件03平台数据总线系统回传完成值为准，不采信商家自报覆盖系统值。',
         '系统总线一票为准'],
        ['TRK-02', '交叉核验与虚假勾选驳回',
         f'逐项比对商家自报与系统回传：若商家自报状态=「自报已完成」（或自报完成值≥目标值），但系统回传未达有效达标线（且无获批TRK-04豁免），判定「驳回-虚假自报」；该项不计完成、权益回收，每项扣减商家信用分{CREDIT_PENALTY}分。数量类若进入[95%,100%)但自报值超系统值10%以上亦按虚假驳回。',
         '严禁虚假自报'],
        ['TRK-03', '95%–99%临界容差规则',
         '目标达成比=系统回传完成值÷目标值×100%。仅对「数量推进类」生效：当95.00%≤目标达成比<100.00%且无虚假自报时，触发容差判「通过-容差视同达标」，计入已完成数及解锁分子。「刚性指标类」不适用容差，即使达成比在95%~99.99%之间仍判「未达标-刚性不豁免」。',
         '区分刚性底线与数量容差'],
        ['TRK-04', '不可抗力延期豁免规则',
         f'因附件04《官方故障公告清单》所列官方仓网/平台接口故障受阻且获批（「审批结论=已批准」）的任务，判「顺延-不可抗力豁免」：不计逾期、不扣信用分，给予7天顺延验收期至{EXT_DEADLINE}；其预算暂计入「顺延保留冻结元」，在计算当期应验收完成率时从分母剔除。申报未批准（「已驳回」）按实际进度正常验收。',
         '须精确匹配官方故障单'],
        ['TRK-05', '商家完成率与权益解锁核算',
         '必选应验收完成率=必选达标数÷(必选总数-必选顺延数)。分三档判定：①「全额解锁」：应验收必选与加分均100%达标且无虚假自报与顺延挂起，全部预算100%发放；②「部分阶梯解锁」：(a)必选100%达标但加分未全过或含顺延项→必选100%发放、已达标加分100%发放（豁免项冻结保留、未达标加分回收）；(b)必选完成率∈[50%,100%)且无虚假自报→已达标必选按80%阶梯发放（20%折减回收），加分因前置必选门槛未全通全部回收；(c)必选100%达标但加分发生虚假自报→虚假加分回收、已达标必选降为80%诚信折减发放；③「未解锁回收」：必选虚假自报或必选完成率<50%→当月该商家全部任务预算（含已达标加分）一律回收，发放为0。',
         '精确到元、无歧义'],
        ['TRK-06', '未完任务催办分级队列',
         f'对未达标/驳回/顺延任务按状态、剩余价值与可挽回性分四级：①「自动顺延」：顺延-不可抗力豁免任务（12-05温和提醒，12-07复验）；②「回收作废」：刚性指标类（月结锁盘不可追改）或达成比<60.00%或(剩余价值<2000元且达成比<85.00%)；③「紧急催办」：其余数量类任务中剩余价值≥3000元或状态为驳回-虚假自报（24h内电联，限{RECHECK_DEADLINE}前补证/申诉）；④「常规提醒」：其余未达标数量类任务（站内信通知{RECHECK_DEADLINE}前补传回执）。',
         '四级互斥决定树'],
        ['TRK-07', '账期平衡与业务边界声明',
         '月度预算恒等式：任务总预算=已解锁发放(流量券+返点)+顺延保留冻结+未达标回收。本题仅涵盖棉朵BloomBaby日常成长激励任务月末验收核算与正向权益发放，不含双12大促合规整改强制任务、复检打回熔断或整店锁定操作。',
         '预算100%守恒校验'],
    ]
    write_table(wb, '核心验收规则总表', '成长任务验收与权益核算规则（TRK-01~TRK-07）',
                ['规则编号', '规则名称', '规则正文与判定公式', '执行要点'],
                rules, [12, 24, 96, 22])

    matrix = [
        ['全额解锁', '应验收必选=100% 且 应验收加分=100% 且 无顺延挂起 且 无虚假自报', '100%', '100%', '无回收、无冻结'],
        ['部分阶梯解锁(必选全通)', '必选=100% 且 (加分部分达标/未达标 或 含顺延冻结项) 且 无虚假自报', '100%', '已达标加分100%', '豁免项顺延冻结，未达标加分回收'],
        ['部分阶梯解锁(必选半通)', '50%≤必选完成率<100% 且 无虚假自报', '已达标必选80%', '0%（前置门槛回收）', '20%阶梯折减+未达标必选+全部加分均回收'],
        ['部分阶梯解锁(加分虚假惩罚)', '必选=100% 且 加分存在驳回-虚假自报', '已达标必选80%', '0%（驳回回收）', '必选20%诚信折减+加分回收，扣信用5分/项'],
        ['未解锁回收', '必选完成率<50% 或 必选存在驳回-虚假自报', '0%', '0%', '该商家当月全部预算回收（含已达标加分）'],
    ]
    write_table(wb, '商家解锁阶梯矩阵', '商家权益解锁档位与折算系数矩阵（TRK-05）',
                ['解锁档位', '触发条件', '已达标必选发放系数', '已达标加分发放系数', '其余预算去向'],
                matrix, [24, 52, 18, 22, 38])

    urge_tbl = [
        ['1', '自动顺延', '任务状态 = 顺延-不可抗力豁免', '12-05温和提醒，12-07复验', '预算顺延冻结保留'],
        ['2', '回收作废', '非豁免且(刚性指标类 OR 达成比<60% OR (剩余价值<2000且达成比<85%))', '直接收口作废，不再占用AM催办工时', '11月账期直接回收'],
        ['3', '紧急催办', '非豁免数量类且未入作废，且(剩余价值≥3000元 OR 驳回-虚假自报)', 'P1高优：24h内AM电联，12-03前补证/重做申诉', '11月暂按回收计提，补证过后再补发'],
        ['4', '常规提醒', '非豁免数量类且未入作废/紧急催办（60%≤达成比<95%且剩余<3000元）', 'P2站内信通知，12-03前补传遗漏回执', '11月暂按回收计提，过期转终态回收'],
    ]
    write_table(wb, '催办分级判定表', '未完及驳回任务催办分级判定顺序（TRK-06）',
                ['判定顺序', '催办优先级', '匹配条件', '运营动作与时限', '账期预算口径'],
                urge_tbl, [10, 14, 54, 42, 34])
    wb.save(os.path.join(ATT, '附件05_任务验收规则与权益核算口径.xlsx'))


# ============================================================
# 生成交付物：月度商家成长激励任务验收与权益核算台账（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # 汇总全局统计
    tot_budget = sum(x['budget_total'] for x in MERCHANT_RES.values())
    tot_traffic_b = sum(x['budget_traffic'] for x in MERCHANT_RES.values())
    tot_rebate_b = sum(x['budget_rebate'] for x in MERCHANT_RES.values())
    tot_unlocked = sum(x['unlocked_total'] for x in MERCHANT_RES.values())
    tot_t_un = sum(x['traffic_unlocked'] for x in MERCHANT_RES.values())
    tot_r_un = sum(x['rebate_unlocked'] for x in MERCHANT_RES.values())
    tot_frozen = sum(x['frozen_total'] for x in MERCHANT_RES.values())
    tot_t_fr = sum(x['traffic_frozen'] for x in MERCHANT_RES.values())
    tot_r_fr = sum(x['rebate_frozen'] for x in MERCHANT_RES.values())
    tot_recycled = sum(x['recycled_total'] for x in MERCHANT_RES.values())
    tot_t_rc = sum(x['traffic_recycled'] for x in MERCHANT_RES.values())
    tot_r_rc = sum(x['rebate_recycled'] for x in MERCHANT_RES.values())
    assert tot_unlocked + tot_frozen + tot_recycled == tot_budget

    # Sheet 1: 验收总览与预算对账
    ov_rows = [
        ['全局汇总', '全部20家商家 × 36项成长任务', 20, 36,
         tot_traffic_b, tot_rebate_b, tot_budget,
         tot_t_un, tot_r_un, tot_unlocked,
         tot_frozen, tot_recycled,
         f'{tot_unlocked / tot_budget * 100:.2f}%']
    ]
    for tier in ['S', 'A', 'B', 'C']:
        ms = [v for v in MERCHANT_RES.values() if v['tier'] == tier]
        ts = [TASK_RES[t['tid']] for t in TASKS if M_MAP[t['mid']]['tier'] == tier]
        tb = sum(v['budget_traffic'] for v in ms)
        rb = sum(v['budget_rebate'] for v in ms)
        bt = sum(v['budget_total'] for v in ms)
        tu = sum(v['traffic_unlocked'] for v in ms)
        ru = sum(v['rebate_unlocked'] for v in ms)
        ut = sum(v['unlocked_total'] for v in ms)
        ft = sum(v['frozen_total'] for v in ms)
        rt = sum(v['recycled_total'] for v in ms)
        ov_rows.append([f'{tier}层汇总', f'{tier}层商家表现汇总', len(ms), len(ts),
                        tb, rb, bt, tu, ru, ut, ft, rt, f'{ut / bt * 100:.2f}%'])

    for utier in ['全额解锁', '部分阶梯解锁', '未解锁回收']:
        ms = [v for v in MERCHANT_RES.values() if v['unlock_tier'] == utier]
        tcnt = sum(v['task_cnt'] for v in ms)
        tb = sum(v['budget_traffic'] for v in ms)
        rb = sum(v['budget_rebate'] for v in ms)
        bt = sum(v['budget_total'] for v in ms)
        tu = sum(v['traffic_unlocked'] for v in ms)
        ru = sum(v['rebate_unlocked'] for v in ms)
        ut = sum(v['unlocked_total'] for v in ms)
        ft = sum(v['frozen_total'] for v in ms)
        rt = sum(v['recycled_total'] for v in ms)
        ov_rows.append([f'档位:{utier}', f'解锁档位={utier}', len(ms), tcnt,
                        tb, rb, bt, tu, ru, ut, ft, rt, f'{ut / bt * 100:.2f}%'])

    write_table(wb, '验收总览与预算对账',
                f'棉朵BloomBaby 11月成长激励任务月末验收总览与预算对账（锚点 {ANCHOR_TIME}）',
                ['汇总维度', '口径说明', '商家数', '任务数', '流量券总预算元', '返点总预算元',
                 '激励总预算元', '已发放流量券元', '已发放返点元', '已解锁发放总额元',
                 '顺延保留冻结元', '未达标回收元', '预算实际兑现率'],
                ov_rows, [18, 28, 8, 8, 14, 14, 14, 14, 14, 16, 16, 14, 14])

    # Sheet 2: 任务级交叉核验明细
    t_rows = []
    for t in TASKS:
        r = TASK_RES[t['tid']]
        m = M_MAP[t['mid']]
        t_rows.append([
            r['tid'], r['mid'], m['name'], m['tier'], r['code'], r['name'], r['kind'], r['attr'],
            r['target'], t['self_status'], t['self_val'], r['sys_val'], r['unit'],
            f"{r['ratio']:.2f}%", t['raw_desc'], r['ex_id'], r['ex_status'],
            r['task_status'], r['basis'], r['credit_deduct'],
            r['base_total'], r['traffic_unlocked'], r['rebate_unlocked'], r['unlocked_total'],
            r['frozen_total'], r['recycled_total'], r['urge_tier']
        ])
    write_table(wb, '任务级交叉核验明细',
                '36项成长任务系统回传 vs 商家自报交叉核验与单项核算明细',
                ['任务实例ID', '商家ID', '商家名称', '层级', '任务编码', '任务名称', '任务类别', '任务属性',
                 '目标值', '自报状态', '自报值', '系统回传值', '单位', '目标达成比', '底层流水依据',
                 '豁免单号', '豁免审批', '最终验收结论', '判定依据', '信用扣分',
                 '任务总预算元', '发放流量券元', '发放返点元', '已解锁元', '顺延冻结元',
                 '未达标回收元', '催办优先级'],
                t_rows, [11, 8, 20, 6, 9, 20, 12, 8, 9, 12, 9, 10, 6, 10, 34, 9, 10, 18, 38, 9,
                         12, 12, 12, 11, 11, 12, 12])

    # Sheet 3: 商家维度完成率与权益解锁
    m_rows = []
    for m in MERCHANTS:
        v = MERCHANT_RES[m['mid']]
        bon_rate_str = f"{v['bon_rate']:.2f}%" if v['bon_rate'] is not None else '-'
        m_rows.append([
            v['mid'], v['name'], v['tier'], v['cat'], v['init_credit'], v['credit_deduct'],
            v['final_credit'], v['task_cnt'], v['req_total'], v['req_pass'], v['req_exempt'],
            f"{v['req_rate']:.2f}%", v['bon_total'], v['bon_pass'], v['bon_exempt'], bon_rate_str,
            v['false_cnt'], v['unlock_tier'], f"{int(v['req_coef']*100)}%", f"{int(v['bon_coef']*100)}%",
            v['budget_total'], v['traffic_unlocked'], v['rebate_unlocked'], v['unlocked_total'],
            v['frozen_total'], v['recycled_total'], v['unlock_note']
        ])
    write_table(wb, '商家维度完成率与权益解锁',
                '20家商家必选/加分完成率汇总与正向权益解锁台账',
                ['商家ID', '商家名称', '层级', '主营品类', '初始信用分', '信用扣分', '最终信用分',
                 '任务总数', '必选数', '必选达标', '必选顺延', '必选完成率', '加分数', '加分达标',
                 '加分顺延', '加分完成率', '虚假项数', '解锁档位', '必选系数', '加分系数',
                 '任务总预算元', '发放流量券元', '发放返点元', '已解锁总额元',
                 '顺延保留冻结元', '未达标回收元', '核算判定说明'],
                m_rows, [8, 22, 6, 10, 10, 9, 10, 9, 8, 9, 9, 11, 8, 9, 9, 11, 9, 14, 9, 9,
                         12, 12, 12, 12, 14, 12, 42])

    # Sheet 4: 催办分级队列
    urge_order = {'紧急催办': 1, '常规提醒': 2, '自动顺延': 3, '回收作废': 4}
    unpassed = [TASK_RES[t['tid']] for t in TASKS if not TASK_RES[t['tid']]['passed']]
    unpassed_sorted = sorted(unpassed, key=lambda x: (urge_order[x['urge_tier']], -x['base_total'], x['tid']))
    q_rows = []
    for idx, r in enumerate(unpassed_sorted, 1):
        m = M_MAP[r['mid']]
        q_rows.append([
            idx, r['urge_tier'], r['tid'], r['mid'], m['name'], m['tier'], m['am'],
            r['name'], r['kind'], r['attr'], r['task_status'], f"{r['ratio']:.2f}%",
            r['base_total'], r['urge_action']
        ])
    write_table(wb, '催办分级队列',
                f'未完成/驳回/顺延任务催办分级队列（共{len(q_rows)}项 · 按优先级与剩余价值排序）',
                ['队列序号', '催办优先级', '任务实例ID', '商家ID', '商家名称', '层级', '对接AM',
                 '任务名称', '任务类别', '属性', '验收结论', '达成比', '剩余任务价值元', '处置动作与时限'],
                q_rows, [9, 12, 12, 8, 22, 6, 10, 22, 12, 8, 18, 10, 14, 44])

    # Sheet 5: 关键判例与规则说明
    case_rows = [
        ['虚假自报驳回（加分连带折减）', 'TK-1116 (M07 · A层)',
         'M07必选TK-1115达标(100%)，但加分TK-1116复购券核销仅144单(72.00%)却在自报中填写205单且勾选「自报已完成」。按TRK-02驳回并扣信用分5分；按TRK-05触发诚信降档，必选TK-1115降为80%解锁(3200元)，加分3500元回收，合计发放3200元/回收4300元；因剩余价值3500元≥3000元入「紧急催办」。'],
        ['虚假自报驳回（刚性/低进度一票回收）', 'TK-1129 (M14), TK-1130 (M15)',
         'M14 48h发货率实绩仅96.00%（低于98.0%刚性线）却自报98.5%已完成；M15新品动销仅4个(40.00%)却把未付款加购计入自报10个已完成。两家均判「驳回-虚假自报」、各扣信用分5分、当月激励全额回收（未解锁回收），且因刚性锁盘或达成比＜60%列为「回收作废」。'],
        ['临界容差视同达标（数量推进类95%~99%）', 'TK-1105(95.0%), TK-1120(95.0%), TK-1121(96.0%), TK-1128(98.0%), TK-1134(95.0%)',
         '5项数量推进类任务均落在[95.00%,100.00%)临界区间且商家如实自报「进行中」无虚报，触发TRK-03容差判「通过-容差视同达标」，助推M02/M09/M13/M18进入全额解锁、M10完成必选解锁。'],
        ['临界不豁免（刚性指标类95%~99%）', 'TK-1111 (M05 · 98.0%), TK-1133 (M17 · 97.96%)',
         'M05安全标识覆盖率49/50=98.00%，M17 48h发货率96.0/98.0=97.96%，虽达成比均在95%~99%内，但属刚性指标类（TRK-03不适用容差），均判「未达标-刚性不豁免」，且直接入「回收作废」。M05虽加分TK-1112达标，但必选0%＜50%故全店当月预算5000元全部回收。'],
        ['不可抗力豁免批准 vs 申报驳回', '批准: EX-01(M03)/EX-02(M06)/EX-04(M16); 驳回: EX-03(M11)/EX-05(M19)',
         'M03/M06/M16精准关联官方故障单WH02/API05/SYS03并获批顺延7天至12-07，预算(3500+2500+1500=7500元)计入顺延保留冻结，不计逾期、入「自动顺延」；M11通用快递拥堵无官方故障单、M19自身美工排期不足均被驳回豁免，按实际进度判未达标。'],
        ['必选半通阶梯解锁与前置门槛拦截', 'M04 (A层 · 50%必选) / M11 (B层 · 50%必选)',
         'M04 必选TK-1108过(3000元)、必选TK-1109未过(90%,4000元)、加分TK-1110过(2000元)。因必选完成率50%∈[50%,100%)且无虚假自报，TRK-05仅对已达标必选TK-1108按80%阶梯发放(2400元)，加分TK-1110虽自身达标但前置必选未全通全部回收，TK-1109进入「紧急催办」冲刺T+3补核销。'],
    ]
    write_table(wb, '关键判例与规则说明', '关键边界判例与复算解释汇总',
                ['判例类型', '涉及对象', '判定逻辑与账期影响说明'],
                case_rows, [26, 36, 92])

    # Sheet 6: 口径与数据血缘
    cal_rows = [
        ['验收锚点与窗口', f'2025-11-01~2025-11-30 日常成长激励任务，月末收口时间 {ANCHOR_TIME}，币种 CNY', '附件01/03'],
        ['数据采集唯一性', '系统回传完成值由附件03底层流水（原始项A/B/C）复算，唯一作为验收实绩基准', 'TRK-01 / 附件03'],
        ['目标达成比公式', '目标达成比 = 系统回传完成值 ÷ 目标值 × 100%', 'TRK-03'],
        ['虚假自报判定', '自报已完成(或≥目标)但系统未达标且无获批豁免，判驳回并扣信用分5分/项', 'TRK-02'],
        ['临界容差边界', '仅数量推进类 ∈ [95.00%, 100.00%) 触发容差视同达标；刚性指标类必须 100.00%', 'TRK-03'],
        ['不可抗力豁免', '匹配官方故障单且获批顺延7天至 2025-12-07 23:59，从当期分母剔除，预算冻结保留', 'TRK-04 / 附件04'],
        ['解锁阶梯与守恒', '全额解锁(100%) / 部分阶梯解锁(100%或80%必选) / 未解锁回收(0%)；总预算=发放+冻结+回收', 'TRK-05 / TRK-07'],
        ['业务范围边界', '仅正向日常成长激励任务核算；不含双12大促合规整改强制任务、复检打回熔断与整店锁定', 'TRK-07'],
    ]
    write_table(wb, '口径与数据血缘', '指标公式口径、数据血缘与范围边界声明',
                ['口径项目', '公式/规则定义', '来源依据'],
                cal_rows, [20, 88, 20])

    wb.save(os.path.join(DEL, '月度商家成长激励任务验收与权益核算台账.xlsx'))


def build_stats():
    tot_budget = sum(v['budget_total'] for v in MERCHANT_RES.values())
    tot_t_b = sum(v['budget_traffic'] for v in MERCHANT_RES.values())
    tot_r_b = sum(v['budget_rebate'] for v in MERCHANT_RES.values())
    tot_un = sum(v['unlocked_total'] for v in MERCHANT_RES.values())
    tot_t_un = sum(v['traffic_unlocked'] for v in MERCHANT_RES.values())
    tot_r_un = sum(v['rebate_unlocked'] for v in MERCHANT_RES.values())
    tot_fr = sum(v['frozen_total'] for v in MERCHANT_RES.values())
    tot_t_fr = sum(v['traffic_frozen'] for v in MERCHANT_RES.values())
    tot_r_fr = sum(v['rebate_frozen'] for v in MERCHANT_RES.values())
    tot_rc = sum(v['recycled_total'] for v in MERCHANT_RES.values())
    tot_t_rc = sum(v['traffic_recycled'] for v in MERCHANT_RES.values())
    tot_r_rc = sum(v['rebate_recycled'] for v in MERCHANT_RES.values())

    task_status_counts = {}
    for r in TASK_RES.values():
        task_status_counts[r['task_status']] = task_status_counts.get(r['task_status'], 0) + 1

    urge_counts = {}
    for r in TASK_RES.values():
        if not r['passed']:
            urge_counts[r['urge_tier']] = urge_counts.get(r['urge_tier'], 0) + 1

    tier_summary = {}
    for tier in ['S', 'A', 'B', 'C']:
        ms = [v for v in MERCHANT_RES.values() if v['tier'] == tier]
        tier_summary[tier] = dict(
            merchants=len(ms),
            budget_total=sum(v['budget_total'] for v in ms),
            unlocked_total=sum(v['unlocked_total'] for v in ms),
            frozen_total=sum(v['frozen_total'] for v in ms),
            recycled_total=sum(v['recycled_total'] for v in ms),
        )

    unlock_groups = {
        k: [m['mid'] for m in MERCHANTS if MERCHANT_RES[m['mid']]['unlock_tier'] == k]
        for k in ['全额解锁', '部分阶梯解锁', '未解锁回收']
    }

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 11月日常商家成长激励任务月末验收跟踪与权益解锁核算',
        anchor_time=ANCHOR_TIME,
        window=WINDOW,
        merchants_count=len(MERCHANTS),
        tasks_count=len(TASKS),
        required_tasks_count=sum(1 for t in TASKS if t['attr'] == '必选'),
        bonus_tasks_count=sum(1 for t in TASKS if t['attr'] == '加分'),
        budget_summary=dict(
            budget_traffic=tot_t_b, budget_rebate=tot_r_b, budget_total=tot_budget,
            unlocked_traffic=tot_t_un, unlocked_rebate=tot_r_un, unlocked_total=tot_un,
            frozen_traffic=tot_t_fr, frozen_rebate=tot_r_fr, frozen_total=tot_fr,
            recycled_traffic=tot_t_rc, recycled_rebate=tot_r_rc, recycled_total=tot_rc,
            payout_rate_pct=round(tot_un / tot_budget * 100.0, 2),
        ),
        task_status_counts=task_status_counts,
        urge_counts=urge_counts,
        urge_queues={
            k: [r['tid'] for r in TASK_RES.values() if not r['passed'] and r['urge_tier'] == k]
            for k in ['紧急催办', '常规提醒', '自动顺延', '回收作废']
        },
        unlock_groups=unlock_groups,
        tier_summary=tier_summary,
        false_claim_tasks=[r['tid'] for r in TASK_RES.values() if r['is_false']],
        tolerance_passed_tasks=[r['tid'] for r in TASK_RES.values() if r['task_status'] == '通过-容差视同达标'],
        rigid_boundary_failed_tasks=[r['tid'] for r in TASK_RES.values() if r['task_status'] == '未达标-刚性不豁免'],
        exempt_approved_tasks=[r['tid'] for r in TASK_RES.values() if r['is_exempt']],
        exempt_rejected_tasks=[e['tid'] for e in EXEMPTIONS if e['status'] == '已驳回'],
        merchants=MERCHANT_RES,
        tasks=TASK_RES,
    )
    return stats


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    print('budget=', json.dumps(stats['budget_summary'], ensure_ascii=False))
    print('task_status=', json.dumps(stats['task_status_counts'], ensure_ascii=False))
    print('urge_queues=', json.dumps(stats['urge_queues'], ensure_ascii=False))
    print('unlock_groups=', json.dumps(stats['unlock_groups'], ensure_ascii=False))


if __name__ == '__main__':
    main()
