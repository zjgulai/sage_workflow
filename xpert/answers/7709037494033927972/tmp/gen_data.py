#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037494033927972 · 技术服务与事件响应工作流 > 识别技术事件等级（P1，meta_hit=true）
场景：棉朵BloomBaby 2026年年货节备货与私域大促期（2026-01-12 ~ 01-18，全表人民币CNY主口径）
      国内全链路（微信小程序商城 / SH-S01与CD-S01门店POS收银 / 会员CRM / 国内WMS仓配）
      15起技术事件上报单受理剔除、影响档×范围档矩阵定级、母婴隐私保底与优惠券资损升级、
      自报偏差统计及SLA匹配。
差异化：与 T3（黑五跨境全渠道/USD口径/14起）完全区隔。
产出：attachments/ × 5 xlsx + deliverables/年货节国内全链路技术事件定级报告.xlsx + tmp/stats.json
"""
import json
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp", "package_template"))

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from xlsx_common import autowidth, pct, style_header, wrap_all, write_title

TID = "7709037494033927972"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-01-19 10:00"
WINDOW = "2026-01-12 ~ 2026-01-18"
CURRENCY = "CNY"
DELIVERABLE_NAME = "年货节国内全链路技术事件定级报告.xlsx"

# ============ 样式 helper ============
HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
HDR_FONT = Font(color="FFFFFF", bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color="1F4E78")
SECT_FONT = Font(bold=True, size=11, color="1F4E78")
NOTE_FONT = Font(size=9, color="666666", italic=True)
THIN = Border(*[Side(style="thin", color="D0D0D0")] * 4)
WRAP = Alignment(wrap_text=True, vertical="top")


def r2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def rsum(xs):
    return float(sum(Decimal(str(x)) for x in xs).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def put_table(ws, start_row, headers, data, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL
        c.font = HDR_FONT
        c.border = THIN
        c.alignment = Alignment(wrap_text=True, vertical="center")
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts:
                c.number_format = fmts[j]
    if widths:
        autowidth(ws, widths)
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)


def add_title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = TITLE_FONT
    return row + 1


def add_note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text)
    c.font = NOTE_FONT
    c.alignment = WRAP
    return row + 1


# ============ 1. 规则与阈值常量（附件01 & 附件05 镜像） ============
LEVEL_RANK = {"P1": 1, "P2": 2, "P3": 3, "P4": 4}
RANK_LEVEL = {1: "P1", 2: "P2", 3: "P3", 4: "P4"}

MATRIX = {
    ("I1", "S1"): "P1", ("I1", "S2"): "P1", ("I1", "S3"): "P2", ("I1", "S4"): "P2",
    ("I2", "S1"): "P1", ("I2", "S2"): "P2", ("I2", "S3"): "P2", ("I2", "S4"): "P3",
    ("I3", "S1"): "P2", ("I3", "S2"): "P3", ("I3", "S3"): "P3", ("I3", "S4"): "P4",
    ("I4", "S1"): "P3", ("I4", "S2"): "P4", ("I4", "S3"): "P4", ("I4", "S4"): "P4",
}

IMPACT_LABELS = {
    "I1": "I1（极高）",
    "I2": "I2（高）",
    "I3": "I3（中）",
    "I4": "I4（低）",
}

SCOPE_LABELS = {
    "S1": "S1（全局全链路）",
    "S2": "S2（跨端/多域）",
    "S3": "S3（单端/单店全量）",
    "S4": "S4（局部单点）",
}

SLA_SPEC = {
    "P1": ("<=10分钟", "15分钟内通报CTO/技术值班总监/法务合规负责人", "<=1小时", "24小时内提交专项复盘（隐私合规类同步法务归档）"),
    "P2": ("<=15分钟", "30分钟内通报技术值班经理及业务负责人", "<=2小时", "48小时内提交复盘报告"),
    "P3": ("<=30分钟", "值班组长及系统Owner跟进通报", "<=4小时", "纳入周度复盘例会"),
    "P4": ("<=60分钟", "工单流转模块负责人处理", "<=8小时（次工作日内）", "纳入双周技术优化清单"),
}

# ============ 2. 原始输入数据：排期、专项核查、基线、15起上报单与监控实测 ============
DRILL_SCHEDULE = [
    ("DRILL-20260112-WMS", "2026-01-12 23:00~23:45", "国内WMS仓配中台", "年货节备货全链路压测演练（杭州主仓入库打标接口模拟超时）", "运维压测组-赵雪", "已审批", "演练未摘除监控告警标签"),
    ("CHG-20260114-CRM", "2026-01-14 02:00~03:00", "会员CRM", "年货节会员标签索引常规例行重建", "DBA组-刘洋", "已审批", "低峰无告警、无业务受影响"),
    ("DRILL-20260117-POS", "2026-01-17 01:00~01:30", "SH-S01 / CD-S01 POS", "门店POS弱网断线切离线兜底切换演练", "门店IT-孙磊", "已审批", "非营业时间演练且已摘牌"),
]

# 专项1：母婴会员隐私合规审计日志（附件04 Sheet2）
# (audit_id, inc_id, system, pii_fields, exposure_mode, is_public_unauth, pii_count, duration_min, conclusion)
PRIVACY_AUDIT = [
    ("DLP-260114-01", "INC-CN-2603", "会员CRM-宝宝礼遇档案导出接口",
     "会员手机号、宝宝出生年月、收货城市明文", "公网接口未鉴权被外部爬取访问", "是", 320, 35,
     "触发SPEC-01A（公网未鉴权暴露且>=100人）：强制保底升P1"),
    ("DLP-260116-02", "INC-CN-2605", "会员CRM-育儿顾问弹窗调试日志与BI临时表",
     "会员手机号、宝宝月龄明文（内部调试日志未掩码）", "仅内部客服日志及BI临时看板可见，未公网扩散", "否", 38, 12,
     "触发SPEC-01B（内部未脱敏小范围暴露<100人）：强制保底升P2"),
]

# 专项2：优惠券溢价错配与资损核查明细（附件04 Sheet3）
# (loss_id, inc_id, channel_node, coupon_batch, sku_code, sku_name, unit_price, abnormal_orders,
#  expected_disc, actual_disc, duration_min, root_note)
COUPON_AUDIT_RAW = [
    ("CPN-260113-01", "INC-CN-2602", "微信小程序商城", "NY-LIVE-399", "CM-90", "护脊婴儿床垫90×190",
     399.00, 220, 100.00, 370.00, 38,
     "直播「满399减100」未与VIP券/口令券互斥，单笔多让利¥270.00"),
    ("CPN-260116-02", "INC-CN-2606", "CD-S01 成都旗舰店 POS（自助核销灰度入口）", "NY-STORE-500", "MB-300", "新生儿提篮",
     449.00, 50, 50.00, 350.00, 32,
     "灰度储值券配置错将满400减50配成每满100减50叠减，单笔多扣¥300.00"),
    ("CPN-260118-03", "INC-CN-2615", "微信小程序商城（私域返场拼团活动页）", "NY-BACK-69", "NB-DB01", "纸尿裤日用NB",
     69.00, 80, 5.00, 45.00, 25,
     "返场拼团券误叠加赠品抵扣立减券，单笔多让利¥40.00"),
]

COUPON_AUDIT = []
COUPON_BY_INC = {}
for row in COUPON_AUDIT_RAW:
    (lid, inc_id, node, batch, sku, sname, price, orders, exp_d, act_d, dur, note_txt) = row
    unit_loss = r2(act_d - exp_d)
    abn_gmv = r2(price * orders)
    tot_loss = r2(unit_loss * orders)
    rec = dict(
        loss_id=lid, inc_id=inc_id, node=node, batch=batch, sku=sku, sname=sname,
        unit_price=price, orders=orders, exp_disc=exp_d, act_disc=act_d,
        unit_loss=unit_loss, abn_gmv=abn_gmv, total_loss=tot_loss,
        dur=dur, note=note_txt
    )
    COUPON_AUDIT.append(rec)
    COUPON_BY_INC[inc_id] = rec

PRIVACY_BY_INC = {r[1]: r for r in PRIVACY_AUDIT}

# 系统小时基线（附件03 Sheet2）
# (系统/门店节点, 主管域, 平时段订单/h, 平时段客单CNY, 平时段GMV/h, 晚高峰订单/h, 晚高峰客单CNY, 晚高峰GMV/h, 晚高峰活跃会员/h, 节点配置说明)
BASELINES = [
    ("微信小程序商城", "线上私域", 240, 275.00, 66000.00, 560, 300.00, 168000.00, 2200, "年货节私域大促主商城与直播下单页"),
    ("SH-S01 上海旗舰店 POS", "线下门店", 72, 350.00, 25200.00, 160, 400.00, 64000.00, 185, "上海直营旗舰店：3台收银POS+3个O2O工位"),
    ("CD-S01 成都旗舰店 POS", "线下门店", 48, 330.00, 15840.00, 110, 380.00, 41800.00, 130, "成都直营旗舰店：2台收银POS+2个O2O工位"),
    ("会员 CRM 系统", "会员中台", 180, 220.00, 39600.00, 410, 214.00, 87740.00, 1650, "全国会员档案、积分、优惠券与宝宝档案服务"),
    ("国内 WMS 仓配中台", "仓配履约", 150, 240.00, 36000.00, 360, 260.00, 93600.00, 310, "杭州主仓+华东/西南前置分仓波次履约中台"),
]

# 15起原始技术事件上报单（附件02）
# (inc_id, report_time, occur_window, primary_node, reporter_role, reporter_name, self_level,
#  title, symptom, self_est_note, ref_note, status)
RAW_INCIDENTS = [
    ("INC-CN-2601", "2026-01-15 20:14", "2026-01-15 20:12~21:20", "微信小程序商城", "客服值班主管", "林薇", "P2",
     "小程序年货节直播专场微信支付回调与锁库中断",
     "晚高峰直播放量期间微信支付回调网关阻塞，连带会员CRM锁券与WMS订单锁库超时，小程序下单页报错无法付款",
     "单端小程序支付波动，预估影响150单左右（未统计CRM/WMS级联）", "关联大促保障单OPS-0115", "已恢复"),
    ("INC-CN-2602", "2026-01-13 11:25", "2026-01-13 10:30~11:08", "微信小程序商城", "私域运营专员", "陈志远", "P3",
     "年货节「满399减100」与VIP礼券配置错配叠减",
     "私域预热专享券误开启与VIP礼券、直播口令券三重叠加，护脊床垫CM-90出现异常低价批量拍下",
     "券参数小配置误操作已下架，暂未核对财务资损金额", "关联批次NY-LIVE-399", "已熔断下线"),
    ("INC-CN-2603", "2026-01-14 16:05", "2026-01-14 15:20~15:55", "会员 CRM 系统", "后端开发工程师", "周建华", "P3",
     "宝宝礼遇档案查询导出接口鉴权校验缺失",
     "CRM新增年货节宝宝礼遇导出接口遗漏Token鉴权，WAF告警检测到外部异常脚本批量拉取会员手机号及宝宝出生年月",
     "业务下单零中断、无交易资损，仅单个接口权限Bug", "安全WAF拦截告警", "已封禁修复"),
    ("INC-CN-2604", "2026-01-12 23:18", "2026-01-12 23:10~23:35", "国内 WMS 仓配中台", "夜班监控值班员", "吴婷", "P2",
     "杭州主仓WMS入库打标接口504超时告警",
     "监控平台夜间弹出杭州主仓WMS入库打标接口大量504超时，值班员按异常报警建单上报",
     "仓库夜间接口超时，怀疑备货入库阻塞（未核对排期表）", "实际对应压测DRILL-20260112-WMS", "已核销归档"),
    ("INC-CN-2605", "2026-01-16 11:30", "2026-01-16 11:10~11:22", "会员 CRM 系统", "测试工程师", "张敏", "P4",
     "育儿顾问弹窗接口调试日志未对母婴字段脱敏",
     "内部客服工单调试日志及BI临时宽表将部分会员手机号与宝宝月龄明文输出，未对公网暴露",
     "仅内部调试日志字段问题且影响人数较少（<50人），零业务中断", "安全巡检发现DLP-260116-02", "已掩码修复"),
    ("INC-CN-2606", "2026-01-16 17:20", "2026-01-16 16:40~17:12", "CD-S01 成都旗舰店 POS", "门店运营专员", "王凯", "P3",
     "CD-S01自助核销灰度券配置错配导致超额抵扣",
     "成都门店企微扫码专柜灰度上线储值核销券错配为每满100减50叠减，新生儿提篮MB-300出现异常套利核销",
     "仅成都单店灰度小入口报错，常规收银正常，自估影响轻微", "关联批次NY-STORE-500", "已锁券止损"),
    ("INC-CN-2607", "2026-01-15 20:09", "2026-01-15 20:05~20:52", "会员 CRM 系统", "SRE工程师", "刘洋", "P2",
     "会员CRM积分与领券服务Redis主节点OOM中断",
     "晚高峰领券并发突增导致CRM Redis集群主节点内存溢出重启，会员积分抵扣与微信小程序领券功能完全不可用",
     "影响会员CRM与小程序领券核销，预估受阻约300余单", "主单（关联重复单2608）", "已主从切换恢复"),
    ("INC-CN-2608", "2026-01-15 20:18", "2026-01-15 20:10~20:52", "微信小程序商城", "私域客服组长", "郑浩", "P1",
     "微信小程序领券中心点击无响应报错（重复上报）",
     "私域社群会员集中反馈小程序领券页白屏报错，客服未排查主单直接按P1建单上报",
     "小程序活动高峰无法领券，怀疑商城宕机（与2607同根因）", "经查实为2607级联重复单", "已合并主单"),
    ("INC-CN-2609", "2026-01-16 20:20", "2026-01-16 20:15~20:33", "SH-S01 上海旗舰店 POS", "上海门店值班店长", "孙磊", "P1",
     "SH-S01上海旗舰店全部3台POS收银台网络脱机中断",
     "晚高峰门店客流集中结算期间，SH-S01店内交换机链路闪断导致3台POS收银机无法完成聚合支付结算18分钟",
     "正值晚高峰排队严重，店长按全店瘫痪紧急报P1", "SH-S01单店网络，CD-S01正常", "已切备用链路恢复"),
    ("INC-CN-2610", "2026-01-12 09:48", "2026-01-12 09:40~10:25", "国内 WMS 仓配中台", "仓储调度主管", "陈志远", "P1",
     "WMS杭州主仓与西南前置分仓波次下发调度卡顿",
     "年货节首日备货批量生单触发WMS波次表行锁等待，杭州主仓及西南分仓拣货波次下发延迟45分钟",
     "备货大批量作业堆积，仓库主管急报P1（实际仍可单笔补录）", "备货波次降级，非实时支付中断", "已杀锁恢复"),
    ("INC-CN-2611", "2026-01-17 10:28", "2026-01-17 10:20~10:32", "微信小程序商城", "客服专员", "林薇", "P2",
     "微信小程序局部地区辅食机详情页评价图加载缓慢",
     "华南局部CDN灰度节点图片压缩worker异常，部分安卓机型打开FM-02评价区配图加载慢，不影响下单支付",
     "接3位VIP反馈加载慢，客服按大促页面故障报P2", "CDN灰度节点<5%流量", "已切回源站恢复"),
    ("INC-CN-2612", "2026-01-17 14:08", "2026-01-17 14:05~14:38", "会员 CRM 系统", "运维工程师", "刘洋", "P3",
     "会员CRM积分实名核销同步网关超时降级",
     "CRM与SH-S01 POS间会员积分实时同步网关连接池耗尽，积分抵扣降级为先原价结算后补积分，无数据泄露",
     "仅积分扣减延迟，客户可正常付款购买", "主单（关联重复单2613）", "已扩容连接池恢复"),
    ("INC-CN-2613", "2026-01-17 14:22", "2026-01-17 14:10~14:38", "SH-S01 上海旗舰店 POS", "上海门店导购主管", "孙磊", "P3",
     "SH-S01门店会员扫码积分核销超时失败（重复上报）",
     "SH-S01导购收银时提示会员积分同步超时，未查运维群通知重复提交事件单",
     "门店POS积分无法即时抵扣（与2612为同一起网关故障）", "经查实为2612下游重复单", "已合并主单"),
    ("INC-CN-2614", "2026-01-18 11:18", "2026-01-18 11:15~11:26", "CD-S01 成都旗舰店 POS", "成都门店收银员", "王凯", "P4",
     "CD-S01 2号收银台热敏小票打印机驱动卡死",
     "CD-S01门店2号POS收银台打印驱动异常卡顿11分钟，顾客实时分流至1号收银台完成结账",
     "单台打印机卡顿，顾客已引导至旁台结算", "单店单台终端故障", "已重启驱动恢复"),
    ("INC-CN-2615", "2026-01-18 16:06", "2026-01-18 16:00~16:25", "微信小程序商城", "私域运营专员", "郑浩", "P3",
     "年货节返场拼团纸尿裤活动错配叠送立减礼券",
     "小程序返场拼团页误允许NB-DB01纸尿裤订单叠用满减赠品券，运营巡检25分钟内关闭入口",
     "部分拼团订单多扣减礼券，涉及数量有限", "关联批次NY-BACK-69", "已下线入口"),
]

# 权威监控实测与核查数据（附件03 Sheet3，15条一一对应）
# Note: coupon loss figures for 2602/2606/2615 are pulled straight from COUPON_BY_INC!
# (inc_id, intake_status, parent_id, domain_cnt, coverage_tag, scope_desc, traffic_pct,
#  fault_kind, is_core, is_peak, dur_min, base_orders_h, blocked_orders, blocked_gmv, direct_loss, affected_users, pii_users, verify_note)
TELEMETRY_RAW = [
    ("INC-CN-2601", "已受理", "—", 3, "跨线上线下/全链路核心", "微信小程序商城 + 会员CRM + 国内WMS三核心域级联中断", 82.0,
     "完全中断", "是", "是", 68, 560, 640, 192000.00, 0.00, 2450, 0,
     "核心下单支付与WMS锁库全链路中断68min，实测阻断640单/¥192,000"),
    ("INC-CN-2602", "已受理", "—", 1, "单端全量", "仅微信小程序商城直播专享券入口全量用户可领", 16.0,
     "资损泄露", "否", "否", COUPON_BY_INC["INC-CN-2602"]["dur"], 240,
     COUPON_BY_INC["INC-CN-2602"]["orders"], COUPON_BY_INC["INC-CN-2602"]["abn_gmv"],
     COUPON_BY_INC["INC-CN-2602"]["total_loss"], 195, 0,
     "附件04核实220笔CM-90异常叠减，直接资损¥59,400.00（>=¥50,000）"),
    ("INC-CN-2603", "已受理", "—", 1, "单端全量", "仅会员CRM宝宝礼遇档案单个导出接口暴露全量风险", 12.0,
     "资损泄露", "否", "否", PRIVACY_BY_INC["INC-CN-2603"][7], 180, 0, 0.00, 0.00,
     PRIVACY_BY_INC["INC-CN-2603"][6], PRIVACY_BY_INC["INC-CN-2603"][6],
     "附件04 DLP确认公网未鉴权暴露320位母婴会员敏感隐私（>=100人）"),
    ("INC-CN-2604", "剔除-计划内演练", "—", 1, "演练隔离", "杭州主仓压测演练DRILL-20260112-WMS（非真实故障）", 0.0,
     "计划内演练", "否", "否", 0, 150, 0, 0.00, 0.00, 0, 0,
     "经附件04排期表核实属计划内压测演练未摘牌，剔除出有效故障池"),
    ("INC-CN-2605", "已受理", "—", 1, "局部单点", "仅会员CRM内部客服调试日志及BI临时看板字段暴露", 1.2,
     "资损泄露", "否", "否", PRIVACY_BY_INC["INC-CN-2605"][7], 180, 0, 0.00, 0.00,
     PRIVACY_BY_INC["INC-CN-2605"][6], PRIVACY_BY_INC["INC-CN-2605"][6],
     "附件04 DLP确认内部日志未脱敏暴露38位母婴会员信息（<100人，未外泄）"),
    ("INC-CN-2606", "已受理", "—", 1, "局部单点", "仅CD-S01成都旗舰店1个自助核销企微扫码灰度入口", 2.4,
     "资损泄露", "否", "否", COUPON_BY_INC["INC-CN-2606"]["dur"], 48,
     COUPON_BY_INC["INC-CN-2606"]["orders"], COUPON_BY_INC["INC-CN-2606"]["abn_gmv"],
     COUPON_BY_INC["INC-CN-2606"]["total_loss"], 34, 0,
     "附件04核实50笔MB-300异常核销，直接资损¥15,000.00（¥10,000~¥49,999.99）"),
    ("INC-CN-2607", "已受理", "—", 2, "跨端/多域", "会员CRM系统 + 微信小程序商城领券及积分抵扣双域", 34.0,
     "完全中断", "是", "是", 47, 410, 320, 68500.00, 0.00, 1280, 0,
     "晚高峰Redis OOM核心领券与积分中断47min，主单（合并2608）"),
    ("INC-CN-2608", "剔除-重复上报", "INC-CN-2607", 2, "并入主单", "与INC-CN-2607同起Redis故障级联症状重复上报", 0.0,
     "重复上报", "是", "是", 0, 560, 0, 0.00, 0.00, 0, 0,
     "属2607下游重复报警，损失与影响已计入2607，本单剔除防重复统计"),
    ("INC-CN-2609", "已受理", "—", 1, "单端全量", "仅SH-S01上海旗舰店全部3台POS收银终端", 8.5,
     "完全中断", "是", "是", 18, 160, 48, 19200.00, 0.00, 56, 0,
     "晚高峰20:15~20:33 SH-S01全店POS完全中断18min（>=15min触发高峰加权）"),
    ("INC-CN-2610", "已受理", "—", 2, "跨端/多域", "国内WMS杭州主仓 + 西南前置分仓双仓波次联动", 28.0,
     "降级异常", "是", "否", 45, 150, 110, 26400.00, 0.00, 92, 0,
     "备货期波次调度表锁降级45min（可单笔补录非中断），影响110单"),
    ("INC-CN-2611", "已受理", "—", 1, "局部单点", "仅微信小程序华南局部CDN灰度节点（部分安卓机型图加载慢）", 3.8,
     "降级异常", "否", "否", 12, 240, 12, 3228.00, 0.00, 28, 0,
     "非核心下单链路局部CDN图片降级12min，流量<5%"),
    ("INC-CN-2612", "已受理", "—", 2, "跨端/多域", "会员CRM系统 + SH-S01门店POS积分实时核销双域", 22.0,
     "降级异常", "是", "否", 33, 180, 64, 14080.00, 0.00, 85, 0,
     "非高峰积分同步降级33min（支持先购后补，无隐私泄露），主单（合并2613）"),
    ("INC-CN-2613", "剔除-重复上报", "INC-CN-2612", 1, "并入主单", "与INC-CN-2612同起CRM积分同步网关超时重复上报", 0.0,
     "重复上报", "是", "否", 0, 72, 0, 0.00, 0.00, 0, 0,
     "属2612门店侧重复上报，影响已计入2612，本单剔除"),
    ("INC-CN-2614", "已受理", "—", 1, "局部单点", "仅CD-S01成都旗舰店2号收银台1台设备驱动异常", 1.5,
     "降级异常", "否", "否", 11, 48, 5, 1890.00, 0.00, 6, 0,
     "单台POS打印机卡顿11min，顾客即时分流至1号收银台"),
    ("INC-CN-2615", "已受理", "—", 1, "单端全量", "仅微信小程序商城返场拼团活动页全量访客", 11.0,
     "资损泄露", "否", "否", COUPON_BY_INC["INC-CN-2615"]["dur"], 240,
     COUPON_BY_INC["INC-CN-2615"]["orders"], COUPON_BY_INC["INC-CN-2615"]["abn_gmv"],
     COUPON_BY_INC["INC-CN-2615"]["total_loss"], 76, 0,
     "附件04核实80笔NB-DB01异常赠券，直接资损¥3,200.00（<¥10,000未触升级）"),
]

# 一致性校验断言
assert len(RAW_INCIDENTS) == 15
assert len(TELEMETRY_RAW) == 15
for raw, tel in zip(RAW_INCIDENTS, TELEMETRY_RAW):
    assert raw[0] == tel[0], f"ID mismatch {raw[0]} vs {tel[0]}"

# ============ 3. 确定性定级评估引擎 ============
def judge_impact(fault_kind, is_core, dur, orders, gmv, loss, users):
    """按附件01业务影响档标准（满足任一指标取最高档：I1>I2>I3>I4）"""
    reasons_i1 = []
    if loss >= 50000:
        reasons_i1.append(f"直接资损¥{loss:,.2f}>=¥50,000")
    if gmv >= 150000:
        reasons_i1.append(f"阻断GMV¥{gmv:,.2f}>=¥150,000")
    if orders >= 500:
        reasons_i1.append(f"受阻订单{orders}笔>=500笔")
    if fault_kind == "完全中断" and is_core == "是" and dur >= 60:
        reasons_i1.append(f"核心链路完全中断{dur}min>=60min")
    if users >= 2000:
        reasons_i1.append(f"影响会员{users}人>=2,000人")
    if reasons_i1:
        return "I1", "；".join(reasons_i1)

    reasons_i2 = []
    if loss >= 10000:
        reasons_i2.append(f"直接资损¥{loss:,.2f}∈[1万,5万)")
    if gmv >= 40000:
        reasons_i2.append(f"阻断GMV¥{gmv:,.2f}∈[4万,15万)")
    if orders >= 150:
        reasons_i2.append(f"受阻订单{orders}笔∈[150,500)")
    if fault_kind == "完全中断" and is_core == "是" and dur >= 20:
        reasons_i2.append(f"核心链路完全中断{dur}min∈[20,60)")
    if fault_kind == "降级异常" and is_core == "是" and dur >= 60:
        reasons_i2.append(f"核心链路降级{dur}min>=60min")
    if users >= 500:
        reasons_i2.append(f"影响会员{users}人∈[500,2000)")
    if reasons_i2:
        return "I2", "；".join(reasons_i2)

    reasons_i3 = []
    if loss >= 2000:
        reasons_i3.append(f"直接资损¥{loss:,.2f}∈[2千,1万)")
    if gmv >= 8000:
        reasons_i3.append(f"阻断GMV¥{gmv:,.2f}∈[8千,4万)")
    if orders >= 30:
        reasons_i3.append(f"受阻订单{orders}笔∈[30,150)")
    if fault_kind == "完全中断" and dur >= 10:
        reasons_i3.append(f"完全中断{dur}min>=10min")
    if fault_kind in ("降级异常", "资损泄露") and dur >= 15:
        reasons_i3.append(f"{fault_kind}{dur}min>=15min")
    if users >= 50:
        reasons_i3.append(f"影响会员{users}人∈[50,500)")
    if reasons_i3:
        return "I3", "；".join(reasons_i3)

    return "I4", f"各项核心指标均低于I3下限（资损¥{loss:,.0f}/GMV¥{gmv:,.0f}/{orders}单/{dur}min/{users}人）"


def judge_scope(domain_cnt, coverage_tag, traffic_pct):
    """按附件01影响范围档标准（S1>S2>S3>S4）"""
    if domain_cnt >= 3 or traffic_pct >= 50.0:
        return "S1", f"覆盖{domain_cnt}个核心域且国内流量占比{traffic_pct:.1f}%>=50%"
    if domain_cnt == 2 or 20.0 <= traffic_pct < 50.0:
        return "S2", f"跨{domain_cnt}个域/仓联动（流量覆盖{traffic_pct:.1f}%∈[20%,50%)）"
    if coverage_tag == "单端全量" or 5.0 <= traffic_pct < 20.0:
        return "S3", f"单业务端/单门店全量受影响（流量覆盖{traffic_pct:.1f}%∈[5%,20%)）"
    return "S4", f"局部灰度/单台终端/内部模块（流量覆盖{traffic_pct:.1f}%<5%）"


def apply_special_clauses(inc_id, base_level, fault_kind, is_core, is_peak, dur, direct_loss, pii_users):
    """按附件01 SPEC-01~03 应用保底与升级条款，多条同时触发取最高等级（最小rank）"""
    base_rank = LEVEL_RANK[base_level]
    candidates = [(base_rank, "无（维持矩阵基础等级）")]

    # SPEC-01 母婴会员隐私合规保底条款
    if pii_users > 0:
        priv = PRIVACY_BY_INC[inc_id]
        is_pub = priv[5] == "是"
        if is_pub or pii_users >= 100:
            candidates.append((1, f"SPEC-01A母婴隐私保底P1（公网未鉴权暴露{pii_users}人>=100人）"))
        else:
            candidates.append((2, f"SPEC-01B母婴隐私保底P2（内部日志未脱敏暴露{pii_users}人<100人）"))

    # SPEC-02 优惠券溢价错配资损升级条款
    if inc_id in COUPON_BY_INC:
        if direct_loss >= 50000:
            candidates.append((1, f"SPEC-02A优惠券资损升P1（直接资损¥{direct_loss:,.2f}>=¥50,000）"))
        elif direct_loss >= 10000:
            up_rank = min(2, max(1, base_rank - 1))
            candidates.append((up_rank, f"SPEC-02B优惠券资损升1级保底P2（直接资损¥{direct_loss:,.2f}∈[1万,5万)）"))

    # SPEC-03 年货节晚高峰19:00-22:00核心下单/收银中断>=15min
    if is_peak == "是" and fault_kind == "完全中断" and is_core == "是" and dur >= 15:
        if base_rank == 3:
            candidates.append((2, f"SPEC-03晚高峰核心中断加权升P2（19:00-22:00完全中断{dur}min>=15min）"))

    # 选出最高级别（rank最小）
    best_rank = min(c[0] for c in candidates)
    triggered = [c[1] for c in candidates if c[0] < base_rank]
    if not triggered:
        # 特殊备注：若是优惠券小额<1万未触发升级，记录核查说明
        if inc_id in COUPON_BY_INC and direct_loss < 10000:
            clause_note = f"核查未触发SPEC-02（直接资损¥{direct_loss:,.2f}<¥10,000升级门槛，维持{base_level}）"
        else:
            clause_note = "无（维持矩阵基础等级）"
    else:
        clause_note = "；".join(triggered)
    return RANK_LEVEL[best_rank], clause_note, (best_rank < base_rank)


RECS = []
for raw, tel in zip(RAW_INCIDENTS, TELEMETRY_RAW):
    (inc_id, rep_time, occur_win, node, rep_role, rep_name, self_lvl,
     title_txt, symptom, self_est, ref_note, cur_status) = raw
    (_, intake_status, parent_id, dom_cnt, cov_tag, scope_desc, traffic_pct,
     f_kind, is_core, is_peak, dur, base_ord_h, blk_ord, blk_gmv, dir_loss, aff_usr, pii_usr, v_note) = tel

    if intake_status != "已受理":
        RECS.append(dict(
            inc_id=inc_id, rep_time=rep_time, occur_win=occur_win, node=node,
            rep_role=rep_role, rep_name=rep_name, self_level=self_lvl,
            title=title_txt, symptom=symptom, self_est=self_est, ref_note=ref_note,
            intake_status=intake_status, parent_id=parent_id, valid=False,
            dom_cnt=dom_cnt, cov_tag=cov_tag, scope_desc=scope_desc, traffic_pct=traffic_pct,
            fault_kind=f_kind, is_core=is_core, is_peak=is_peak, dur=dur,
            orders=0, gmv=0.0, loss=0.0, users=0, pii_users=0,
            impact_code="—", impact_label="—", impact_reason="无效单不参与影响档判定",
            scope_code="—", scope_label="—", scope_reason="无效单不参与范围档判定",
            matrix_level="—", clause_note="SPEC-04无效单剔除", upgraded=False,
            final_level="无效-剔除", dev_type="无效虚报", dev_delta=0,
            dev_reason=f"实为{intake_status.replace('剔除-', '')}（自报{self_lvl}）",
            sla_resp="—", sla_esc="—", sla_rto="—", sla_post="—", verify_note=v_note,
        ))
        continue

    imp_code, imp_reason = judge_impact(f_kind, is_core, dur, blk_ord, blk_gmv, dir_loss, aff_usr)
    scp_code, scp_reason = judge_scope(dom_cnt, cov_tag, traffic_pct)
    mat_lvl = MATRIX[(imp_code, scp_code)]
    fin_lvl, clause_note, upgraded = apply_special_clauses(
        inc_id, mat_lvl, f_kind, is_core, is_peak, dur, dir_loss, pii_usr
    )

    s_rank = LEVEL_RANK[self_lvl]
    f_rank = LEVEL_RANK[fin_lvl]
    delta = s_rank - f_rank  # >0 表示自报数字更大(等级更低)->漏报低估; <0 -> 虚报高估
    if delta > 0:
        dev_type = "漏报低估"
        dev_reason = f"自报{self_lvl}→实定{fin_lvl}（低报{delta}级）"
    elif delta < 0:
        dev_type = "虚报高估"
        dev_reason = f"自报{self_lvl}→实定{fin_lvl}（高报{-delta}级）"
    else:
        dev_type = "定级一致"
        dev_reason = f"自报{self_lvl}与实定{fin_lvl}完全一致"

    sla_r, sla_e, sla_t, sla_p = SLA_SPEC[fin_lvl]
    RECS.append(dict(
        inc_id=inc_id, rep_time=rep_time, occur_win=occur_win, node=node,
        rep_role=rep_role, rep_name=rep_name, self_level=self_lvl,
        title=title_txt, symptom=symptom, self_est=self_est, ref_note=ref_note,
        intake_status=intake_status, parent_id=parent_id, valid=True,
        dom_cnt=dom_cnt, cov_tag=cov_tag, scope_desc=scope_desc, traffic_pct=traffic_pct,
        fault_kind=f_kind, is_core=is_core, is_peak=is_peak, dur=dur,
        orders=blk_ord, gmv=blk_gmv, loss=dir_loss, users=aff_usr, pii_users=pii_usr,
        impact_code=imp_code, impact_label=IMPACT_LABELS[imp_code], impact_reason=imp_reason,
        scope_code=scp_code, scope_label=SCOPE_LABELS[scp_code], scope_reason=scp_reason,
        matrix_level=mat_lvl, clause_note=clause_note, upgraded=upgraded,
        final_level=fin_lvl, dev_type=dev_type, dev_delta=delta, dev_reason=dev_reason,
        sla_resp=sla_r, sla_esc=sla_e, sla_rto=sla_t, sla_post=sla_p, verify_note=v_note,
    ))

VALID = [r for r in RECS if r["valid"]]
INVALID = [r for r in RECS if not r["valid"]]

# ============ 4. 汇总指标重算 ============
level_counts = {lv: sum(1 for r in VALID if r["final_level"] == lv) for lv in ["P1", "P2", "P3", "P4"]}
matrix_counts = {lv: sum(1 for r in VALID if r["matrix_level"] == lv) for lv in ["P1", "P2", "P3", "P4"]}
intake_counts = {
    "已受理": len(VALID),
    "剔除-计划内演练": sum(1 for r in INVALID if r["intake_status"] == "剔除-计划内演练"),
    "剔除-重复上报": sum(1 for r in INVALID if r["intake_status"] == "剔除-重复上报"),
}
dev_counts_all = {
    k: sum(1 for r in RECS if r["dev_type"] == k)
    for k in ["定级一致", "漏报低估", "虚报高估", "无效虚报"]
}
dev_counts_valid = {
    k: sum(1 for r in VALID if r["dev_type"] == k)
    for k in ["定级一致", "漏报低估", "虚报高估"]
}
upgraded_recs = [r for r in VALID if r["upgraded"]]
privacy_recs = [r for r in VALID if r["pii_users"] > 0]
coupon_recs = [r for r in VALID if r["inc_id"] in COUPON_BY_INC]

total_orders = sum(r["orders"] for r in VALID)
total_gmv = rsum(r["gmv"] for r in VALID)
outage_gmv = rsum(r["gmv"] for r in VALID if r["inc_id"] not in COUPON_BY_INC)
coupon_gmv = rsum(r["gmv"] for r in VALID if r["inc_id"] in COUPON_BY_INC)
total_loss = rsum(r["loss"] for r in VALID)
total_users = sum(r["users"] for r in VALID)
total_pii = sum(r["pii_users"] for r in VALID)

level_breakdown = {}
for lv in ["P1", "P2", "P3", "P4"]:
    rs = [r for r in VALID if r["final_level"] == lv]
    level_breakdown[lv] = dict(
        count=len(rs),
        share_pct=round(len(rs) / len(VALID) * 100, 1),
        orders=sum(r["orders"] for r in rs),
        gmv=rsum(r["gmv"] for r in rs),
        loss=rsum(r["loss"] for r in rs),
        users=sum(r["users"] for r in rs),
        pii=sum(r["pii_users"] for r in rs),
        ids=[r["inc_id"] for r in rs],
    )

node_order = [b[0] for b in BASELINES]
node_breakdown = {}
for nd in node_order:
    rs_all = [r for r in RECS if r["node"] == nd]
    rs_val = [r for r in VALID if r["node"] == nd]
    best_lv = RANK_LEVEL[min(LEVEL_RANK[r["final_level"]] for r in rs_val)] if rs_val else "—"
    node_breakdown[nd] = dict(
        raw_count=len(rs_all),
        valid_count=len(rs_val),
        invalid_count=len(rs_all) - len(rs_val),
        highest_level=best_lv,
        orders=sum(r["orders"] for r in rs_val),
        gmv=rsum(r["gmv"] for r in rs_val),
        loss=rsum(r["loss"] for r in rs_val),
        users=sum(r["users"] for r in rs_val),
        pii=sum(r["pii_users"] for r in rs_val),
    )

# ============ 5. 生成 5 份输入附件 (.xlsx) ============

# --- 附件01_事件定级标准与保底规则.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件01 · 棉朵BloomBaby 年货节国内全链路技术事件定级标准与保底规则")
r = add_note(ws, r + 1, f"评估窗口：{WINDOW}（年货节备货与私域大促期） | 定级基准时点：{ASOF}（CST） | 全表唯一币种：人民币 CNY")
r = add_note(ws, r, "覆盖国内全链路5大核心系统/门店节点：微信小程序商城、SH-S01上海旗舰店POS、CD-S01成都旗舰店POS、会员CRM系统、国内WMS仓配中台。")
r = add_note(ws, r, "定级执行顺序：Step1 受理剔除(ACC-01~04) -> Step2 业务影响档判定(I1~I4) -> Step3 影响范围档判定(S1~S4) -> Step4 矩阵基础定级 -> Step5 特殊保底与升级条款(SPEC-01~03) -> Step6 自报偏差统计与SLA匹配。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("受理与剔除规则")
ACC_ROWS = [
    ["ACC-01", "计划内演练剔除", "上报单发生时间、系统组件与附件04《变更与压测演练排期》已审批演练吻合（含压测未摘除告警标签），判定为无效单（剔除-计划内演练）。", "全部15起上报单"],
    ["ACC-02", "重复上报剔除", "与同时间窗（故障起止重叠）、同根因组件（或上游同一根因级联触发）且已受理的主事件重复上报，并入主单ID，判定为无效单（剔除-重复上报）。", "全部15起上报单"],
    ["ACC-03", "权威实测采信", "业务影响与范围判定一律采信附件03《监控实测明细》与附件04《专项核查台账》的核实数据，不得采信附件02上报单中的一线主观预估描述。", "全部有效事件"],
    ["ACC-04", "无效单统计边界", "剔除后的无效单不参与I/S矩阵映射，也不计入受阻订单、阻断GMV、直接资损或影响会员汇总，但在《自报偏差分析》中计为「无效虚报」。", "剔除无效单"],
]
put_table(ws2, 1, ["规则编号", "规则名称", "判定细则", "适用范围"], ACC_ROWS, widths=[10, 18, 86, 18])

ws3 = wb.create_sheet("业务影响档标准")
IMP_ROWS = [
    ["I1（极高）", ">= ¥50,000.00", ">= ¥150,000.00", ">= 500 笔", "核心链路完全中断 >= 60 分钟", ">= 2,000 人", "满足任一项即命中I1；同时命中多档取最高档（I1>I2>I3>I4）"],
    ["I2（高）", "¥10,000.00 ~ ¥49,999.99", "¥40,000.00 ~ ¥149,999.99", "150 ~ 499 笔", "核心链路完全中断 20~59 分钟 或 核心降级 >= 60 分钟", "500 ~ 1,999 人", "未达I1且满足任一项即命中I2"],
    ["I3（中）", "¥2,000.00 ~ ¥9,999.99", "¥8,000.00 ~ ¥39,999.99", "30 ~ 149 笔", "完全中断 10~19 分钟 或 降级异常/资损泄露 >= 15 分钟", "50 ~ 499 人", "未达I2且满足任一项即命中I3"],
    ["I4（低）", "< ¥2,000.00", "< ¥8,000.00", "< 30 笔", "完全中断 < 10 分钟 且 降级异常/资损泄露 < 15 分钟", "< 50 人", "全部核心业务指标均低于I3下限"],
]
put_table(ws3, 1, ["影响档", "直接资损(CNY)", "阻断/异常GMV(CNY)", "受阻/异常订单", "故障时长与性质", "影响会员数", "命中规则"], IMP_ROWS, widths=[12, 22, 24, 15, 36, 15, 38])

ws4 = wb.create_sheet("影响范围档标准")
SCP_ROWS = [
    ["S1（全局全链路）", ">= 3 个核心域", ">= 50.0%", "同时波及线上私域商城 + 线下/中台 >= 3 个核心业务域（全链路阻断）"],
    ["S2（跨端/多域）", "2 个域/仓联动", "20.0% ~ 49.9%", "波及2个业务端/系统或双仓联动（如CRM+小程序、CRM+门店、双仓WMS）"],
    ["S3（单端/单店全量）", "1 个域（单端全量）", "5.0% ~ 19.9%", "影响单个业务端全部用户、单个接口全量风险或单门店全部POS终端"],
    ["S4（局部单点）", "1 个域（局部单点）", "< 5.0%", "仅影响单店单台收银终端、灰度节点、单个活动灰度入口或内部局部调试模块"],
]
put_table(ws4, 1, ["范围档", "受影响域数量", "国内流量覆盖占比", "判定说明"], SCP_ROWS, widths=[18, 18, 18, 64])

ws5 = wb.create_sheet("定级矩阵与特殊条款")
add_title(ws5, 1, "表1 · 业务影响档(I) × 影响范围档(S) 二维定级矩阵")
MAT_ROWS = [
    ["I1（极高）", "P1", "P1", "P2", "P2"],
    ["I2（高）", "P1", "P2", "P2", "P3"],
    ["I3（中）", "P2", "P3", "P3", "P4"],
    ["I4（低）", "P3", "P4", "P4", "P4"],
]
next_r = put_table(ws5, 2, ["业务影响档 \\ 影响范围档", "S1（全局全链路）", "S2（跨端/多域）", "S3（单端/单店全量）", "S4（局部单点）"], MAT_ROWS, widths=[24, 18, 18, 22, 18])
ws5.cell(row=next_r + 2, column=1, value="表2 · 特殊保底与升级条款（矩阵映射后叠加执行，多条同时触发取最高等级 P1 > P2 > P3 > P4）").font = SECT_FONT
SPEC_ROWS = [
    ["SPEC-01A", "母婴会员隐私合规保底P1", "涉母婴会员敏感PII（手机号/宝宝出生年月/住址/实名档案）公网未鉴权暴露或外部批量泄露 >= 100人", "强制保底升至 P1"],
    ["SPEC-01B", "母婴会员隐私合规保底P2", "涉母婴会员敏感PII内部日志未脱敏/内部越权可见（< 100人且未公网外泄）", "强制保底升至 P2"],
    ["SPEC-02A", "优惠券溢价错配重度资损", "年货节优惠券/储值券/价格配置错配引发核实直接资损 >= ¥50,000.00", "强制升至 P1"],
    ["SPEC-02B", "优惠券溢价错配中度资损", "年货节优惠券/储值券/价格配置错配引发核实直接资损 ¥10,000.00 ~ ¥49,999.99（低于¥10,000不触发）", "矩阵等级上调1级且保底 P2（P3/P4→P2，P2→P1）"],
    ["SPEC-03", "晚高峰核心链路加权", "发生在私域/门店晚高峰（19:00~22:00）且导致核心下单或POS收银完全中断 >= 15分钟", "若矩阵基础为P3则上调1级至 P2（不叠加高于P2）"],
    ["SPEC-04", "无效单固定标记", "经ACC-01/02剔除的演练/重复上报无效单", "标注「无效-剔除」，不参与矩阵与保底"],
]
put_table(ws5, next_r + 3, ["条款编号", "条款名称", "触发条件", "定级调整规则"], SPEC_ROWS, widths=[12, 24, 68, 38])

ws6 = wb.create_sheet("SLA与自报偏差口径")
SLA_ROWS = [[lv, *SLA_SPEC[lv]] for lv in ["P1", "P2", "P3", "P4"]]
r_sla = put_table(ws6, 1, ["最终等级", "响应时限", "升级通报要求", "恢复目标(RTO)", "复盘要求"], SLA_ROWS, widths=[10, 14, 42, 20, 44])
ws6.cell(row=r_sla + 2, column=1, value="自报偏差判定口径：比较【上报单自报等级】与【最终审核定级】（数字映射 P1=1, P2=2, P3=3, P4=4）").font = SECT_FONT
DEV_ROWS = [
    ["定级一致", "有效单且 自报数字 == 最终数字", "自报精准匹配审核结果"],
    ["漏报低估", "有效单且 自报数字 > 最终数字（如自报P3实定P1）", "低报等级数 = 自报数字 - 最终数字（含未触发保底/未统计资损/级联盲区）"],
    ["虚报高估", "有效单且 自报数字 < 最终数字（如自报P1实定P3）", "高报等级数 = 最终数字 - 自报数字（含恐慌报高/单店误判全局）"],
    ["无效虚报", "经ACC-01/02剔除的演练或重复上报无效单", "不应建单或未核对排期/主单导致虚报"],
]
put_table(ws6, r_sla + 3, ["偏差类别", "判定公式", "业务归因说明"], DEV_ROWS, widths=[14, 38, 66])
wb.save(os.path.join(ATT, "附件01_事件定级标准与保底规则.xlsx"))

# --- 附件02_年货节事件上报单明细.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件02 · 棉朵BloomBaby 年货节国内全链路技术事件上报单明细（15起原始工单）")
r = add_note(ws, r + 1, f"采集周期：{WINDOW} | 涉及系统/门店：微信小程序商城、SH-S01上海旗舰店POS、CD-S01成都旗舰店POS、会员CRM系统、国内WMS仓配中台。")
r = add_note(ws, r, "数据噪声与口径声明：本表「自报等级」与「自报影响摘要」为一线发现人员初始上报信息，存在典型噪声（如未统计优惠券叠加资损、忽略PII隐私合规保底、演练未摘牌误报、级联症状重复上报或局部故障恐慌报高）。")
r = add_note(ws, r, "依据附件01规则ACC-03：正式定级必须先结合附件04剔除无效单，并以附件03《监控实测明细》及附件04《专项核查台账》的核实数值作为定级计算唯一依据。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("事件上报单明细")
INC_ROWS = [
    [r_item[0], r_item[1], r_item[2], r_item[3], r_item[4], r_item[5], r_item[6],
     r_item[7], r_item[8], r_item[9], r_item[10], r_item[11]]
    for r_item in RAW_INCIDENTS
]
put_table(ws2, 1, ["上报单ID", "上报时间", "故障发生窗口", "上报系统/门店", "上报人角色", "上报人",
                   "自报等级", "事件标题", "故障现象描述", "自报影响摘要（含初始盲区）", "关联变更/工单备注", "当前处置状态"],
          INC_ROWS, widths=[13, 16, 22, 20, 14, 9, 9, 32, 46, 36, 26, 13])
wb.save(os.path.join(ATT, "附件02_年货节事件上报单明细.xlsx"))

# --- 附件03_国内全链路监控实测与基线.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "口径说明"
r = add_title(ws, 1, "附件03 · 国内全链路系统小时基线与事件监控实测台账（CNY口径）")
r = add_note(ws, r + 1, "基线说明：基于2026-01-05~01-11常态周叠加年货节备货大促系数建立各系统/门店平时段与晚高峰（19:00-22:00）小时级基线。")
r = add_note(ws, r, "实测明细说明：表3《事件监控实测明细》为SRE监控日志+交易中台+附件04专项核查共同确认的权威指标。其中「受阻/异常GMV(CNY)」在中断/降级事件中表示受阻断GMV，在优惠券错配事件中表示异常核销涉及订单GMV；「直接资损(CNY)」来自附件04财务/运营实算，不与阻断GMV混淆。")
r = add_note(ws, r, "无效单（INC-CN-2604演练、INC-CN-2608/2613重复单）在实测表中的受阻订单/GMV/资损/影响人数均置0，避免与主单重复累计。")
ws.column_dimensions["A"].width = 110

ws2 = wb.create_sheet("系统小时基线")
put_table(ws2, 1, ["系统/门店节点", "业务域", "平时段订单/h", "平时段客单CNY", "平时段GMV/h(CNY)",
                   "晚高峰订单/h", "晚高峰客单CNY", "晚高峰GMV/h(CNY)", "晚高峰活跃会员/h", "节点规模配置说明"],
          BASELINES, fmts={4: "#,##0.00", 5: "#,##0.00", 7: "#,##0.00", 8: "#,##0.00"},
          widths=[22, 12, 13, 14, 16, 13, 14, 16, 16, 40])

ws3 = wb.create_sheet("事件监控实测明细")
TEL_ROWS = [
    [t[0], t[1], t[2], t[3], t[4], t[5], t[6] / 100.0, t[7], t[8], t[9],
     t[10], t[11], t[12], t[13], t[14], t[15], t[16], t[17]]
    for t in TELEMETRY_RAW
]
put_table(ws3, 1, ["上报单ID", "核实受理状态", "归并主单ID", "受影响域数", "范围分类标签", "覆盖系统/门店范围描述", "国内流量占比",
                   "故障性质", "是否核心链路", "是否晚高峰(19-22)", "实测时长(min)", "同小时基线订单/h",
                   "实测受阻/异常订单", "受阻/异常GMV(CNY)", "核实直接资损(CNY)", "影响会员数(人)", "涉PII暴露人数", "监控核实结论"],
          TEL_ROWS, fmts={7: "0.0%", 14: "#,##0.00", 15: "#,##0.00"},
          widths=[13, 15, 13, 10, 14, 36, 12, 11, 12, 15, 12, 14, 15, 16, 16, 14, 13, 44])
wb.save(os.path.join(ATT, "附件03_国内全链路监控实测与基线.xlsx"))

# --- 附件04_专项核查与排期台账.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "变更与压测演练排期"
add_title(ws, 1, "附件04 · 变更演练排期、母婴隐私审计与优惠券资损核查台账")
add_note(ws, 2, "本台账为 ACC-01（演练剔除）、SPEC-01（母婴隐私保底P1/P2）及 SPEC-02（优惠券溢价错配资损升级）的唯一专项核查依据。")
put_table(ws, 4, ["排期/演练单号", "执行窗口", "涉及系统/门店", "演练/变更内容", "执行团队", "审批状态", "核查备注"],
          DRILL_SCHEDULE, widths=[20, 22, 20, 44, 16, 10, 32])

ws2 = wb.create_sheet("母婴隐私合规审计日志")
add_title(ws2, 1, "表2 · 母婴会员敏感隐私（PII）DLP 审计与暴露核查明细")
put_table(ws2, 3, ["审计单号", "关联事件ID", "涉事系统/接口", "涉及母婴敏感字段", "暴露途径", "是否公网未鉴权", "实测暴露会员数", "持续时长(min)", "保底条款核查结论"],
          PRIVACY_AUDIT, widths=[15, 13, 28, 30, 34, 13, 14, 13, 44])

ws3 = wb.create_sheet("优惠券与资损核查明细")
add_title(ws3, 1, "表3 · 年货节优惠券溢价错配与直接资损实算明细（CNY）")
add_note(ws3, 2, "计算公式：单笔溢价资损 = 实际单笔抵扣 - 原定应扣；异常GMV = SKU单价 × 异常订单数；直接资损合计 = 单笔溢价资损 × 异常订单数。")
CPN_ROWS = [
    [c["loss_id"], c["inc_id"], c["node"], c["batch"], c["sku"], c["sname"],
     c["unit_price"], c["orders"], c["exp_disc"], c["act_disc"], c["unit_loss"],
     c["abn_gmv"], c["total_loss"], c["dur"], c["note"]]
    for c in COUPON_AUDIT
]
put_table(ws3, 4, ["核查单号", "关联事件ID", "渠道/门店", "券批次", "SKU编码", "商品名称",
                   "商品单价CNY", "异常订单数", "原定应扣CNY", "实际抵扣CNY", "单笔溢价资损CNY",
                   "异常涉及GMV(CNY)", "核实直接资损CNY", "持续时长(min)", "错配原因说明"],
          CPN_ROWS, fmts={7: "#,##0.00", 9: "#,##0.00", 10: "#,##0.00", 11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00"},
          widths=[15, 13, 28, 13, 10, 20, 12, 11, 12, 12, 14, 16, 16, 13, 46])
wb.save(os.path.join(ATT, "附件04_专项核查与排期台账.xlsx"))

# --- 附件05_定级任务单与验收标准.xlsx ---
wb = openpyxl.Workbook()
ws = wb.active
ws.title = "任务单"
add_title(ws, 1, "附件05 · 年货节国内全链路技术事件定级任务单与验收标准")
TASK_INFO = [
    ("任务背景", f"棉朵BloomBaby 2026年年货节备货与私域大促期（{WINDOW}），国内全链路（微信小程序商城、SH-S01与CD-S01门店POS、会员CRM、国内WMS仓配）累计收集15起技术事件上报单。一线自报存在演练误报、级联重复、忽视母婴隐私合规底线及低估优惠券溢价资损等问题，须在基准时点{ASOF}完成权威定级与偏差复盘。"),
    ("核心目标", "①按ACC-01~04受理15起上报单并剔除演练/重复上报无效单；②采信附件03/04实测指标判定业务影响档(I1~I4)与影响范围档(S1~S4)；③执行4×4矩阵映射得基础等级；④叠加SPEC-01~03母婴隐私保底P1/P2、优惠券资损升级及晚高峰加权；⑤统计自报偏差并匹配P1~P4 SLA要求，输出6表审计报告。"),
    ("输入附件", "附件01_事件定级标准与保底规则.xlsx；附件02_年货节事件上报单明细.xlsx；附件03_国内全链路监控实测与基线.xlsx；附件04_专项核查与排期台账.xlsx；附件05_定级任务单与验收标准.xlsx。"),
    ("交付物要求", f"{DELIVERABLE_NAME}，包含6个Sheet：事件受理与剔除清单 / 有效事件定级明细 / 等级与矩阵分布汇总 / 保底升级与自报偏差分析 / 系统与门店维度汇总 / 定级汇总指标。"),
    ("口径红线", "全表统一人民币CNY；无效单不计入矩阵计数与业务损失；多条保底/升级条款触发取最高级别（P1最高）；百分比须标明分母（15起上报单 vs 12起有效事件）。"),
]
rr = 3
for k, v in TASK_INFO:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions["A"].width = 16
for col in "BCDEF":
    ws.column_dimensions[col].width = 24

ws2 = wb.create_sheet("验收标准")
AC_ROWS = [
    ["AC-01", "受理与无效剔除完整", "15起原始上报单逐单审查；准确剔除计划内演练1起（INC-CN-2604）及重复上报2起（INC-CN-2608并入2607、INC-CN-2613并入2612），确认12起有效事件。"],
    ["AC-02", "实测采信与资损复算", "定级指标严格采信附件03与附件04核实值（CNY口径）；3起优惠券事件资损可独立乘法复算（¥59,400+¥15,000+¥3,200=¥77,600.00）；不累加无效单损失。"],
    ["AC-03", "影响档与范围档判定", "12起有效事件逐单标注I1~I4与S1~S4及具体触发指标/域数/流量占比，满足多指标取最高档原则。"],
    ["AC-04", "4×4矩阵映射准确", "每起有效事件的矩阵基础等级严格匹配附件01 4×4二维矩阵，无跳档错位。"],
    ["AC-05", "隐私保底与资损升级", "准确触发5起升级事件：SPEC-01A隐私保底P1（2603）、SPEC-01B隐私保底P2（2605）、SPEC-02A资损升P1（2602）、SPEC-02B资损升P2（2606）、SPEC-03晚高峰加权升P2（2609）；且2615资损<¥10,000正确不升。"],
    ["AC-06", "自报偏差精准量化", "逐单对比自报与最终定级，区分全15起（一致4/漏报5/虚报3/无效虚报3）与12起有效（一致4/漏报5/虚报3），标注偏差级数与成因。"],
    ["AC-07", "SLA匹配与交付结构", "P1~P4响应、通报、RTO与复盘要求100%对齐附件01；交付物6表齐全且汇总与明细加总零误差。"],
]
put_table(ws2, 1, ["验收编号", "验收项", "验收标准细则"], AC_ROWS, widths=[10, 22, 92])

ws3 = wb.create_sheet("规则参数速查")
PARAM_ROWS = [
    ["I1（极高）阈值", "资损>=¥50,000 或 GMV>=¥150,000 或 订单>=500笔 或 核心完全中断>=60min 或 会员>=2,000人"],
    ["I2（高）阈值", "资损>=¥10,000 或 GMV>=¥40,000 或 订单>=150笔 或 核心中断>=20min 或 核心降级>=60min 或 会员>=500人"],
    ["I3（中）阈值", "资损>=¥2,000 或 GMV>=¥8,000 或 订单>=30笔 或 完全中断>=10min 或 降级/资损>=15min 或 会员>=50人"],
    ["S1~S4范围档", "S1:>=3核心域或>=50%流量 | S2:2域或20%~49.9% | S3:单端/单店全量或5%~19.9% | S4:局部单点<5%"],
    ["矩阵基础映射", "I1×(S1/S2->P1,S3/S4->P2); I2×(S1->P1,S2/S3->P2,S4->P3); I3×(S1->P2,S2/S3->P3,S4->P4); I4×(S1->P3,S2~S4->P4)"],
    ["SPEC-01A/B隐私保底", "公网未鉴权或>=100人母婴PII泄露->保底P1；内部未脱敏且<100人->保底P2"],
    ["SPEC-02A/B资损升级", "优惠券错配直接资损>=¥50,000->升P1；¥10,000~¥49,999.99->矩阵升1级且保底P2；<¥10,000不触发"],
    ["SPEC-03晚高峰加权", "19:00-22:00核心下单或POS收银完全中断>=15min且矩阵基础=P3->升P2"],
]
put_table(ws3, 1, ["规则模块", "参数与公式速查"], PARAM_ROWS, widths=[22, 96])
wb.save(os.path.join(ATT, "附件05_定级任务单与验收标准.xlsx"))
print("attachments written:", sorted(os.listdir(ATT)))

# ============ 6. 生成交付物《年货节国内全链路技术事件定级报告.xlsx》（6 Sheets） ============
wb = openpyxl.Workbook()

# Sheet 1: 事件受理与剔除清单 (15 rows)
ws1 = wb.active
ws1.title = "事件受理与剔除清单"
add_title(ws1, 1, f"棉朵BloomBaby 年货节国内全链路技术事件受理与剔除清单（共{len(RECS)}起上报单，基准{ASOF}）")
add_note(ws1, 2, f"已受理有效事件：{len(VALID)}起；剔除无效单：{len(INVALID)}起（计划内演练{intake_counts['剔除-计划内演练']}起 + 重复上报{intake_counts['剔除-重复上报']}起）。")
S1_HDR = ["上报单ID", "上报时间", "故障发生窗口", "系统/门店节点", "上报人", "事件标题",
          "受理状态", "归并主单ID", "自报等级", "最终定级", "自报偏差结论", "核查依据与说明"]
S1_DATA = [
    [x["inc_id"], x["rep_time"], x["occur_win"], x["node"], f"{x['rep_name']}({x['rep_role']})", x["title"],
     x["intake_status"], x["parent_id"], x["self_level"], x["final_level"], x["dev_type"], x["verify_note"]]
    for x in RECS
]
put_table(ws1, 4, S1_HDR, S1_DATA, widths=[13, 16, 22, 20, 18, 32, 15, 13, 9, 11, 11, 44])

# Sheet 2: 有效事件定级明细 (12 rows)
ws2 = wb.create_sheet("有效事件定级明细")
add_title(ws2, 1, f"有效技术事件定级明细表（{len(VALID)}起，全表CNY口径，矩阵映射+保底升级）")
add_note(ws2, 2, "全部指标源自附件03监控实测与附件04专项核查；直接资损合计¥77,600.00，受阻/异常GMV合计¥441,048.00。")
S2_HDR = ["事件ID", "发生窗口", "主归属系统/门店", "故障性质", "核心链路", "晚高峰", "时长(min)",
          "受阻/异常订单", "受阻/异常GMV(CNY)", "直接资损(CNY)", "影响会员数", "涉PII暴露人数",
          "业务影响档", "影响档命中依据", "影响范围档", "范围档命中依据",
          "矩阵基础等级", "特殊升级/保底条款", "最终定级", "自报等级", "自报偏差", "偏差说明",
          "SLA响应时限", "SLA升级通报", "SLA恢复目标", "复盘要求"]
S2_DATA = [
    [x["inc_id"], x["occur_win"], x["node"], x["fault_kind"], x["is_core"], x["is_peak"], x["dur"],
     x["orders"], x["gmv"], x["loss"], x["users"], x["pii_users"],
     x["impact_label"], x["impact_reason"], x["scope_label"], x["scope_reason"],
     x["matrix_level"], x["clause_note"], x["final_level"], x["self_level"], x["dev_type"], x["dev_reason"],
     x["sla_resp"], x["sla_esc"], x["sla_rto"], x["sla_post"]]
    for x in VALID
]
put_table(ws2, 4, S2_HDR, S2_DATA, fmts={9: "#,##0.00", 10: "#,##0.00"},
          widths=[13, 21, 20, 10, 9, 8, 10, 12, 16, 14, 11, 12,
                  12, 34, 15, 30, 12, 36, 10, 9, 10, 24, 12, 30, 16, 32])

# Sheet 3: 等级与矩阵分布汇总
ws3 = wb.create_sheet("等级与矩阵分布汇总")
add_title(ws3, 1, "最终定级分布与二维矩阵命中统计（分母=12起有效事件）")
S3_HDR = ["最终等级", "事件数", "占有效单比", "受阻/异常订单", "受阻/异常GMV(CNY)", "直接资损(CNY)", "影响会员人次", "涉PII泄露人数", "事件ID清单", "SLA响应/RTO标准"]
S3_DATA = []
for lv in ["P1", "P2", "P3", "P4"]:
    b = level_breakdown[lv]
    S3_DATA.append([
        lv, b["count"], pct(b["count"], len(VALID)), b["orders"], b["gmv"], b["loss"],
        b["users"], b["pii"], "、".join(b["ids"]) if b["ids"] else "—",
        f"{SLA_SPEC[lv][0]} / {SLA_SPEC[lv][2]}"
    ])
S3_DATA.append([
    "有效事件合计", len(VALID), f"{len(VALID)}/{len(VALID)}=100.0%", total_orders, total_gmv, total_loss,
    total_users, total_pii, "12起有效事件", "—"
])
r_s3 = put_table(ws3, 3, S3_HDR, S3_DATA, fmts={5: "#,##0.00", 6: "#,##0.00"},
                 widths=[14, 9, 18, 13, 18, 15, 13, 13, 38, 22])

ws3.cell(row=r_s3 + 2, column=1, value="矩阵基础等级 vs 保底升级后最终等级对照（12起有效事件）").font = SECT_FONT
MAT_CMP = []
for lv in ["P1", "P2", "P3", "P4"]:
    MAT_CMP.append([lv, matrix_counts[lv], pct(matrix_counts[lv], len(VALID)),
                    level_counts[lv], pct(level_counts[lv], len(VALID)), level_counts[lv] - matrix_counts[lv]])
put_table(ws3, r_s3 + 3, ["等级", "矩阵基础事件数", "基础占比", "保底升级后最终数", "最终占比", "净增减"],
          MAT_CMP, widths=[10, 15, 18, 17, 18, 10])

# Sheet 4: 保底升级与自报偏差分析
ws4 = wb.create_sheet("保底升级与自报偏差分析")
add_title(ws4, 1, f"Part A · 特殊保底/升级条款触发及边界核查明细（触发升级{len(upgraded_recs)}起 + 未触升级边界1起）")
UP_ROWS = []
for r_item in VALID:
    if r_item["upgraded"] or r_item["inc_id"] == "INC-CN-2615":
        UP_ROWS.append([
            r_item["inc_id"], r_item["node"], r_item["title"], r_item["impact_label"], r_item["scope_label"],
            r_item["matrix_level"], r_item["final_level"], "是" if r_item["upgraded"] else "否（边界对照）",
            r_item["loss"], r_item["pii_users"], r_item["clause_note"]
        ])
r_s4 = put_table(ws4, 3, ["事件ID", "系统/门店", "事件标题", "影响档", "范围档", "矩阵基础", "最终定级",
                          "是否升档", "直接资损(CNY)", "涉PII人数", "条款触发与核查说明"],
                 UP_ROWS, fmts={9: "#,##0.00"}, widths=[13, 20, 30, 11, 15, 10, 10, 14, 14, 11, 48])

ws4.cell(row=r_s4 + 2, column=1, value="Part B · 自报偏差分类汇总（全口径15起上报单 vs 有效口径12起）").font = SECT_FONT
DEV_TBL = [
    ["定级一致", dev_counts_all["定级一致"], pct(dev_counts_all["定级一致"], len(RECS)),
     dev_counts_valid["定级一致"], pct(dev_counts_valid["定级一致"], len(VALID)),
     "、".join(r["inc_id"] for r in RECS if r["dev_type"] == "定级一致")],
    ["漏报低估", dev_counts_all["漏报低估"], pct(dev_counts_all["漏报低估"], len(RECS)),
     dev_counts_valid["漏报低估"], pct(dev_counts_valid["漏报低估"], len(VALID)),
     "、".join(r["inc_id"] for r in RECS if r["dev_type"] == "漏报低估")],
    ["虚报高估", dev_counts_all["虚报高估"], pct(dev_counts_all["虚报高估"], len(RECS)),
     dev_counts_valid["虚报高估"], pct(dev_counts_valid["虚报高估"], len(VALID)),
     "、".join(r["inc_id"] for r in RECS if r["dev_type"] == "虚报高估")],
    ["无效虚报（演练/重复）", dev_counts_all["无效虚报"], pct(dev_counts_all["无效虚报"], len(RECS)),
     "—（已剔除）", "—",
     "、".join(r["inc_id"] for r in RECS if r["dev_type"] == "无效虚报")],
]
put_table(ws4, r_s4 + 3, ["偏差类别", "全量上报单数", "全量占比(分母=15)", "有效事件数", "有效占比(分母=12)", "涉及工单ID"],
          DEV_TBL, widths=[20, 14, 20, 14, 20, 44])

# Sheet 5: 系统与门店维度汇总
ws5 = wb.create_sheet("系统与门店维度汇总")
add_title(ws5, 1, "国内全链路系统与门店维度事件定级汇总（CNY）")
S5_ROWS = []
for nd in node_order:
    nb = node_breakdown[nd]
    S5_ROWS.append([nd, nb["raw_count"], nb["valid_count"], nb["invalid_count"], nb["highest_level"],
                    nb["orders"], nb["gmv"], nb["loss"], nb["users"], nb["pii"]])
S5_ROWS.append(["全链路合计", len(RECS), len(VALID), len(INVALID), "P1", total_orders, total_gmv, total_loss, total_users, total_pii])
put_table(ws5, 3, ["系统/门店节点", "原始上报单", "有效事件数", "剔除无效单", "最高定级",
                   "受阻/异常订单", "受阻/异常GMV(CNY)", "直接资损(CNY)", "影响会员人次", "涉PII暴露人数"],
          S5_ROWS, fmts={7: "#,##0.00", 8: "#,##0.00"}, widths=[22, 11, 11, 11, 10, 13, 17, 15, 13, 13])

# Sheet 6: 定级汇总指标
ws6 = wb.create_sheet("定级汇总指标")
add_title(ws6, 1, f"棉朵BloomBaby 年货节国内全链路技术事件定级汇总指标（基准{ASOF}）")
SUM_ROWS = [
    ["原始上报工单总数", len(RECS), "起（INC-CN-2601 ~ INC-CN-2615）"],
    ["剔除无效工单数", len(INVALID), f"起（计划内演练{intake_counts['剔除-计划内演练']}起：2604；重复上报{intake_counts['剔除-重复上报']}起：2608并入2607、2613并入2612）"],
    ["有效待定级事件数", len(VALID), "起（进入I×S矩阵与特殊条款审核）"],
    ["最终等级分布", f"P1 {level_counts['P1']} / P2 {level_counts['P2']} / P3 {level_counts['P3']} / P4 {level_counts['P4']}", f"分母=12起有效事件（P1占比{level_breakdown['P1']['share_pct']}%、P2占比{level_breakdown['P2']['share_pct']}%）"],
    ["矩阵基础等级分布", f"P1 {matrix_counts['P1']} / P2 {matrix_counts['P2']} / P3 {matrix_counts['P3']} / P4 {matrix_counts['P4']}", "保底与升级前4×4矩阵映射结果"],
    ["特殊条款升级事件数", len(upgraded_recs), "起（SPEC-01A隐私P1:2603、SPEC-01B隐私P2:2605、SPEC-02A资损P1:2602、SPEC-02B资损P2:2606、SPEC-03晚高峰P2:2609）"],
    ["母婴隐私合规涉事事件", f"{len(privacy_recs)}起 / 共{total_pii}人", "2603公网泄露320人保底P1；2605内部日志暴露38人保底P2"],
    ["优惠券溢价错配直接资损", f"¥{total_loss:,.2f}", f"3起共{sum(c['orders'] for c in COUPON_AUDIT)}单（2602 ¥59,400.00 + 2606 ¥15,000.00 + 2615 ¥3,200.00）"],
    ["受阻/异常GMV合计", f"¥{total_gmv:,.2f}", f"中断/降级阻断GMV ¥{outage_gmv:,.2f} + 优惠券异常订单GMV ¥{coupon_gmv:,.2f}"],
    ["受阻/异常订单总数", total_orders, "笔（12起有效事件累计，不含无效单）"],
    ["受影响会员累计人次", total_users, "人次（含隐私暴露358人，不含无效单）"],
    ["全口径自报偏差(分母=15)", f"一致{dev_counts_all['定级一致']} / 漏报低估{dev_counts_all['漏报低估']} / 虚报高估{dev_counts_all['虚报高估']} / 无效虚报{dev_counts_all['无效虚报']}", "总准确率=4/15=26.7%"],
    ["有效单自报偏差(分母=12)", f"一致{dev_counts_valid['定级一致']} / 漏报低估{dev_counts_valid['漏报低估']} / 虚报高估{dev_counts_valid['虚报高估']}", f"有效单准确率=4/12=33.3%，漏报率=5/12=41.7%"],
]
put_table(ws6, 3, ["核心指标", "汇总数值", "口径与明细说明"], SUM_ROWS, widths=[24, 38, 68])

wb.save(os.path.join(DEL, DELIVERABLE_NAME))
print("deliverable written:", sorted(os.listdir(DEL)))

# ============ 7. 写入 tmp/stats.json ============
stats = {
    "tid": TID,
    "scenario": {
        "brand": "棉朵BloomBaby",
        "scope": "国内全链路（微信小程序商城 / SH-S01与CD-S01门店POS / 会员CRM / 国内WMS仓配）",
        "window": WINDOW,
        "asof": ASOF,
        "currency": CURRENCY,
        "deliverable": DELIVERABLE_NAME,
    },
    "intake": {
        "raw_total": len(RECS),
        "valid_total": len(VALID),
        "invalid_total": len(INVALID),
        "intake_counts": intake_counts,
        "invalid_ids": [r["inc_id"] for r in INVALID],
        "invalid_details": [
            {"id": r["inc_id"], "status": r["intake_status"], "parent": r["parent_id"], "self": r["self_level"]}
            for r in INVALID
        ],
    },
    "levels": {
        "final_counts": level_counts,
        "matrix_counts": matrix_counts,
        "breakdown": level_breakdown,
    },
    "upgrades": {
        "upgraded_count": len(upgraded_recs),
        "upgraded_ids": [r["inc_id"] for r in upgraded_recs],
        "items": [
            {
                "id": r["inc_id"],
                "matrix": r["matrix_level"],
                "final": r["final_level"],
                "clause": r["clause_note"],
                "loss": r["loss"],
                "pii": r["pii_users"],
            }
            for r in upgraded_recs
        ],
        "boundary_no_upgrade": {
            "id": "INC-CN-2615",
            "loss": COUPON_BY_INC["INC-CN-2615"]["total_loss"],
            "matrix": "P3",
            "final": "P3",
        },
    },
    "totals": {
        "orders": total_orders,
        "affected_gmv": total_gmv,
        "outage_blocked_gmv": outage_gmv,
        "coupon_abnormal_gmv": coupon_gmv,
        "direct_loss": total_loss,
        "affected_users": total_users,
        "pii_exposed_users": total_pii,
    },
    "deviations": {
        "all_15": dev_counts_all,
        "valid_12": dev_counts_valid,
        "all_accuracy_pct": round(dev_counts_all["定级一致"] / len(RECS) * 100, 1),
        "valid_accuracy_pct": round(dev_counts_valid["定级一致"] / len(VALID) * 100, 1),
        "valid_under_pct": round(dev_counts_valid["漏报低估"] / len(VALID) * 100, 1),
        "valid_over_pct": round(dev_counts_valid["虚报高估"] / len(VALID) * 100, 1),
        "by_type_ids": {
            k: [r["inc_id"] for r in RECS if r["dev_type"] == k]
            for k in ["定级一致", "漏报低估", "虚报高估", "无效虚报"]
        },
    },
    "nodes": node_breakdown,
    "records": [
        {
            "id": r["inc_id"],
            "node": r["node"],
            "valid": r["valid"],
            "intake_status": r["intake_status"],
            "parent_id": r["parent_id"],
            "impact": r["impact_code"],
            "scope": r["scope_code"],
            "matrix": r["matrix_level"],
            "final": r["final_level"],
            "self": r["self_level"],
            "dev_type": r["dev_type"],
            "orders": r["orders"],
            "gmv": r["gmv"],
            "loss": r["loss"],
            "users": r["users"],
            "pii": r["pii_users"],
            "upgraded": r["upgraded"],
            "clause": r["clause_note"],
        }
        for r in RECS
    ],
}
with open(os.path.join(TMP, "stats.json"), "w", encoding="utf-8") as f:
    json.dump(stats, f, ensure_ascii=False, indent=1)

print("stats written:", os.path.join(TMP, "stats.json"))
print(json.dumps({
    "intake": stats["intake"]["intake_counts"],
    "final_levels": level_counts,
    "matrix_levels": matrix_counts,
    "upgraded_ids": stats["upgrades"]["upgraded_ids"],
    "totals": stats["totals"],
    "dev_all": dev_counts_all,
    "dev_valid": dev_counts_valid,
}, ensure_ascii=False, indent=1))
