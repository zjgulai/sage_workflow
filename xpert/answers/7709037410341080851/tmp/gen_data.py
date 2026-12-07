#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037410341080851 跟踪体验改进任务（P2 meta_hit=false）
# 场景：棉朵BloomBaby 2026Q1 改进任务月度跟踪台账。跟踪基准日 2026-03-31，
# 覆盖 16 项跨部门改进任务：状态机（待启动/进行中/待验收/已关闭+逾期派生标记）、
# SLA 分级督办（优先级×逾期天数）、RACI 责任矩阵、效果验证指标回填（前后对比）。
# 与同 s3 姊妹题 T7（7709037446717017892，大促前清零专项）差异化：
# 本题为月度常规台账跟踪口径——全量任务状态核对+周期督办+验收回填，
# 不做大促倒排计划、清零率考核与资源冲突仲裁。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import sys
from datetime import date, timedelta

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

TID = '7709037410341080851'
BASE = date(2026, 3, 31)          # 2026Q1 月度跟踪复盘基准日
BASE_STR = '2026-03-31'
BASE_PERIOD = '2025-10~2025-12'   # 改进前基线期（近3个月）
VERIFY_PERIOD = '2026-01~2026-03' # 改进后验证期（近3个月）
ACCEPT_DAYS = 5                   # 待验收状态验收时限（工作日，TRK-04）

# 角色字典（RACI 8 角色）
ROLES = [
    ('R01', 'CX数据分析师', '客户体验中心', '改进办协调人，负责台账核对、指标回填与数据复算'),
    ('R02', '客服主管', '客户体验中心', '客服域改进任务执行与验收配合'),
    ('R03', '供应链经理', '供应链中心', '物流/库存/履约域改进任务执行'),
    ('R04', '商品运营专员', '商品中心', '商品页/详情/退货域改进任务执行'),
    ('R05', '品牌营销专员', '品牌营销中心', '内容/达人/活动域改进任务执行'),
    ('R06', '财务BP', '财务法务部', '费用/规则/退款域改进任务执行与合规把关'),
    ('R07', 'IT产品经理', 'IT与数据中心', '系统功能/数据管道/自动化改进任务执行'),
    ('R08', 'CX总监', '客户体验中心', '全部改进任务批准人（A），主持督办会'),
]
ROLE_CODE = {r[0]: r for r in ROLES}

# ============================================================
# 主数据：16 项跨部门改进任务（2026Q1）。
# 原始字段为输入；逾期天数/督办等级/改善率均由本脚本重算。
# status ∈ 待启动/进行中/待验收/已关闭；逾期为 SLA 派生标记（TRK-03）。
# ============================================================
TASKS = [
    dict(tid='IMP-2026-001', name='干线运输时效优化（美西FBA干线）', dept='供应链中心',
         pri='P0', src='大促复盘', start='2026-01-05', plan_end='2026-02-27',
         status='已关闭', accept='2026-02-27', submit='2026-02-20',
         approver='CX总监', scope='美西FBA干线干线时效压缩与截单节点重排，覆盖 Amazon US/DE/UK 与 Shopify 独立站订单',
         deliverable='干线时效压缩方案+截单节点表+验收复盘'),
    dict(tid='IMP-2026-002', name='客服首响时效优化（AI质检+排班）', dept='客户体验中心',
         pri='P0', src='NPS下滑归因', start='2026-01-12', plan_end='2026-04-10',
         status='进行中', accept='', submit='',
         approver='CX总监', scope='客服排班模型重构+AI质检前置，目标首响≤60s占比提升',
         deliverable='排班模型V2+质检规则库+阶段验收报告'),
    dict(tid='IMP-2026-003', name='纸尿裤NB-DB01尺码描述页更新', dept='商品中心',
         pri='P1', src='VOC文本聚类', start='2026-02-02', plan_end='2026-03-20',
         status='待验收', accept='', submit='2026-03-20',
         approver='商品总监', scope='NB-DB01 日/夜用尺码对照表与测量指引更新，覆盖天猫/京东/Amazon US 详情页',
         deliverable='新版尺码对照模块+多站点详情页上线记录'),
    dict(tid='IMP-2026-004', name='差评挽回SOP与话术库上线', dept='客户体验中心',
         pri='P1', src='渠道差评', start='2026-01-19', plan_end='2026-03-06',
         status='已关闭', accept='2026-03-06', submit='2026-03-02',
         approver='CX总监', scope='差评24h内挽回SOP+分品类话术库+挽回率台账',
         deliverable='挽回SOP文档+话术库+首月挽回数据'),
    dict(tid='IMP-2026-005', name='大促满减规则页面口径统一', dept='品牌营销中心',
         pri='P1', src='投诉聚类', start='2026-02-09', plan_end='2026-03-22',
         status='进行中', accept='', submit='',
         approver='品牌总监', scope='天猫/京东/TikTok Shop US/UK 满减规则文案与结算口径统一，消除规则争议咨询',
         deliverable='规则口径白皮书+各渠道页面改版清单'),
    dict(tid='IMP-2026-006', name='退货运费争议自动判定规则', dept='客户体验中心+财务法务部',
         pri='P2', src='工单分类统计', start='2026-02-16', plan_end='2026-03-27',
         status='进行中', accept='', submit='',
         approver='财务BP+客服主管', scope='退货运费责任自动判定规则引擎，覆盖非质量问题退货场景',
         deliverable='判定规则表+工单系统配置单+灰度数据'),
    dict(tid='IMP-2026-007', name='辅食机FM-02详情页烹饪视频', dept='商品中心',
         pri='P2', src='VOC文本聚类', start='2026-01-26', plan_end='2026-02-28',
         status='已关闭', accept='2026-02-28', submit='2026-02-25',
         approver='商品总监', scope='FM-02 详情页新增15分钟烹饪教程视频，主推 Amazon EU 与 Shopify 独立站',
         deliverable='视频成片+详情页嵌入记录+素材版权存档'),
    dict(tid='IMP-2026-008', name='TikTok达人brief模板库', dept='品牌营销中心',
         pri='P2', src='季度复盘', start='2026-03-02', plan_end='2026-03-25',
         status='待验收', accept='', submit='2026-03-25',
         approver='品牌总监', scope='TikTok Shop US/UK 达人合作 brief 标准模板库（脚本框架/合规红线/报备流程）',
         deliverable='模板库文档+首批3个达人试用反馈'),
    dict(tid='IMP-2026-009', name='库存快照周更自动化', dept='IT与数据中心',
         pri='P1', src='系统升级', start='2026-01-15', plan_end='2026-03-31',
         status='待启动', accept='', submit='',
         approver='IT产品经理', scope='分仓库存快照从月更改为周更自动推送，覆盖杭州仓/FBA美西/FBA欧洲/墨西哥海外仓',
         deliverable='自动化任务配置+首期周报样例'),
    dict(tid='IMP-2026-010', name='客诉工单分类编码v2上线', dept='客户体验中心+IT与数据中心',
         pri='P0', src='NPS下滑归因', start='2026-01-08', plan_end='2026-03-09',
         status='进行中', accept='', submit='',
         approver='CX总监+IT产品经理', scope='工单分类编码从v1升级v2，新增品类×问题域二级编码，支撑归因分析',
         deliverable='编码字典v2+历史工单重分类脚本+灰度报告'),
    dict(tid='IMP-2026-011', name='Mercado Libre西语客服话术包', dept='客户体验中心',
         pri='P2', src='渠道差评', start='2026-02-23', plan_end='2026-03-13',
         status='已关闭', accept='2026-03-13', submit='2026-03-10',
         approver='CX总监', scope='墨西哥站西语客服话术包（售前/售后/投诉三场景），覆盖 Mercado Libre MX',
         deliverable='西语话术包+坐席培训记录+上线公告'),
    dict(tid='IMP-2026-012', name='发票抬头自助修改功能', dept='财务法务部+IT与数据中心',
         pri='P2', src='工单分类统计', start='2026-03-09', plan_end='2026-04-10',
         status='待验收', accept='', submit='2026-03-28',
         approver='财务总监', scope='小程序私域订单发票抬头自助修改入口，减少人工改票工单',
         deliverable='功能上线说明+权限配置+首周使用数据'),
    dict(tid='IMP-2026-013', name='NB-DB02渗漏问题专项整改', dept='供应链中心+商品中心',
         pri='P0', src='VOC文本聚类', start='2026-01-19', plan_end='2026-03-13',
         status='进行中', accept='', submit='',
         approver='CX总监+供应链总监', scope='NB-DB02 夜用纸尿裤闷湿渗漏整改：供应商批次筛查+吸水层材料升级+详情页表述修正',
         deliverable='批次筛查报告+材料升级验收+整改复盘'),
    dict(tid='IMP-2026-014', name='NPS调研题库精简', dept='客户体验中心',
         pri='P2', src='季度复盘', start='2026-04-01', plan_end='2026-04-30',
         status='待启动', accept='', submit='',
         approver='CX总监', scope='NPS 调研题库从38题精简至12题核心题，提升回收率',
         deliverable='精简题库+回收率预测模型'),
    dict(tid='IMP-2026-015', name='大促库存预警阈值重设', dept='供应链中心+IT与数据中心',
         pri='P1', src='大促复盘', start='2026-01-26', plan_end='2026-03-06',
         status='已关闭', accept='2026-03-06', submit='2026-03-02',
         approver='供应链总监', scope='双11/黑五备货预警阈值重设，分仓分级预警推送',
         deliverable='预警阈值表+分仓推送规则+双11模拟验证'),
    dict(tid='IMP-2026-016', name='门店POS反馈月度回流', dept='品牌营销中心+客户体验中心',
         pri='P2', src='季度复盘', start='2026-04-05', plan_end='2026-04-30',
         status='待启动', accept='', submit='',
         approver='品牌总监', scope='上海SH-S01/成都CD-S01 门店POS顾客反馈月度回流至VOC库',
         deliverable='回流SOP+首月回流台账'),
]
TASK_IDS = [t['tid'] for t in TASKS]
TASK_MAP = {t['tid']: t for t in TASKS}

# 状态流转流水（附件02）：(任务tid, 日期, 原状态, 新状态, 操作人, 说明)
EVENTS = [
    ('IMP-2026-001', '2026-01-05', '待启动', '进行中', 'R03', '项目启动会通过，干线时效基线锁定'),
    ('IMP-2026-001', '2026-02-20', '进行中', '待验收', 'R03', '干线时效压缩方案提交验收'),
    ('IMP-2026-001', '2026-02-27', '待验收', '已关闭', 'R08', '验收通过，指标已回填'),
    ('IMP-2026-002', '2026-01-12', '待启动', '进行中', 'R02', '排班模型V2开发启动'),
    ('IMP-2026-003', '2026-02-02', '待启动', '进行中', 'R04', '尺码对照模块开发启动'),
    ('IMP-2026-003', '2026-03-20', '进行中', '待验收', 'R04', '多站点详情页上线，提交验收'),
    ('IMP-2026-004', '2026-01-19', '待启动', '进行中', 'R02', '挽回SOP编制启动'),
    ('IMP-2026-004', '2026-03-02', '进行中', '待验收', 'R02', 'SOP与话术库提交验收'),
    ('IMP-2026-004', '2026-03-06', '待验收', '已关闭', 'R08', '验收通过，首月挽回数据归档'),
    ('IMP-2026-005', '2026-02-09', '待启动', '进行中', 'R05', '规则口径盘点启动'),
    ('IMP-2026-006', '2026-02-16', '待启动', '进行中', 'R02', '判定规则引擎立项'),
    ('IMP-2026-007', '2026-01-26', '待启动', '进行中', 'R04', '视频脚本与拍摄启动'),
    ('IMP-2026-007', '2026-02-25', '进行中', '待验收', 'R04', '详情页嵌入完成，提交验收'),
    ('IMP-2026-007', '2026-02-28', '待验收', '已关闭', 'R08', '验收通过'),
    ('IMP-2026-008', '2026-03-02', '待启动', '进行中', 'R05', '模板库编制启动'),
    ('IMP-2026-008', '2026-03-25', '进行中', '待验收', 'R05', '模板库V1提交验收，指标待回填'),
    ('IMP-2026-009', '2026-01-15', '待启动', '待启动', 'R07', '计划启动日到达，资源未到位未启动（启动逾期）'),
    ('IMP-2026-010', '2026-01-08', '待启动', '进行中', 'R02', '编码v2开发启动'),
    ('IMP-2026-011', '2026-02-23', '待启动', '进行中', 'R02', '西语话术包编制启动'),
    ('IMP-2026-011', '2026-03-10', '进行中', '待验收', 'R02', '话术包提交验收'),
    ('IMP-2026-011', '2026-03-13', '待验收', '已关闭', 'R08', '验收通过'),
    ('IMP-2026-012', '2026-03-09', '待启动', '进行中', 'R06', '功能需求评审通过'),
    ('IMP-2026-012', '2026-03-28', '进行中', '待验收', 'R07', '功能上线，提交验收'),
    ('IMP-2026-013', '2026-01-19', '待启动', '进行中', 'R03', '专项整改启动，批次筛查中'),
    ('IMP-2026-014', '2026-03-30', '待启动', '待启动', 'R02', '任务登记，计划2026-04-01启动'),
    ('IMP-2026-015', '2026-01-26', '待启动', '进行中', 'R03', '阈值重设启动'),
    ('IMP-2026-015', '2026-03-02', '进行中', '待验收', 'R03', '预警规则配置完成，提交验收'),
    ('IMP-2026-015', '2026-03-06', '待验收', '已关闭', 'R08', '验收通过'),
    ('IMP-2026-016', '2026-03-30', '待启动', '待启动', 'R05', '任务登记，计划2026-04-05启动'),
]

# RACI 矩阵：任务tid -> {角色码: R/A/C/I}；未列出角色为「—」
RACI = {
    'IMP-2026-001': {'R03': 'R', 'R07': 'R', 'R08': 'A', 'R01': 'C', 'R02': 'C',
                     'R04': 'I', 'R05': 'I', 'R06': 'I'},
    'IMP-2026-002': {'R02': 'R', 'R08': 'A', 'R07': 'C', 'R01': 'C',
                     'R03': 'I', 'R04': 'I', 'R05': 'I', 'R06': 'I'},
    'IMP-2026-003': {'R04': 'R', 'R08': 'A', 'R02': 'C', 'R05': 'C',
                     'R01': 'I', 'R03': 'I', 'R06': 'I', 'R07': 'I'},
    'IMP-2026-004': {'R02': 'R', 'R08': 'A', 'R05': 'C', 'R01': 'C',
                     'R03': 'I', 'R04': 'I', 'R06': 'I', 'R07': 'I'},
    'IMP-2026-005': {'R05': 'R', 'R08': 'A', 'R06': 'C', 'R02': 'C',
                     'R01': 'I', 'R03': 'I', 'R04': 'I', 'R07': 'I'},
    'IMP-2026-006': {'R02': 'R', 'R06': 'R', 'R08': 'A', 'R07': 'C',
                     'R01': 'I', 'R03': 'I', 'R04': 'I', 'R05': 'I'},
    'IMP-2026-007': {'R04': 'R', 'R08': 'A', 'R05': 'C', 'R01': 'C',
                     'R02': 'I', 'R03': 'I', 'R06': 'I', 'R07': 'I'},
    'IMP-2026-008': {'R05': 'R', 'R08': 'A', 'R04': 'C', 'R01': 'C',
                     'R02': 'I', 'R03': 'I', 'R06': 'I', 'R07': 'I'},
    'IMP-2026-009': {'R07': 'R', 'R08': 'A', 'R03': 'C', 'R01': 'C',
                     'R02': 'I', 'R04': 'I', 'R05': 'I', 'R06': 'I'},
    'IMP-2026-010': {'R02': 'R', 'R07': 'R', 'R08': 'A', 'R01': 'C',
                     'R03': 'I', 'R04': 'I', 'R05': 'I', 'R06': 'I'},
    'IMP-2026-011': {'R02': 'R', 'R08': 'A', 'R05': 'C',
                     'R01': 'I', 'R03': 'I', 'R04': 'I', 'R06': 'I', 'R07': 'I'},
    'IMP-2026-012': {'R06': 'R', 'R07': 'R', 'R08': 'A', 'R02': 'C',
                     'R01': 'I', 'R03': 'I', 'R04': 'I', 'R05': 'I'},
    'IMP-2026-013': {'R03': 'R', 'R04': 'R', 'R08': 'A', 'R02': 'C', 'R07': 'C',
                     'R01': 'I', 'R05': 'I', 'R06': 'I'},
    'IMP-2026-014': {'R02': 'R', 'R08': 'A', 'R01': 'C', 'R05': 'C',
                     'R03': 'I', 'R04': 'I', 'R06': 'I', 'R07': 'I'},
    'IMP-2026-015': {'R03': 'R', 'R07': 'R', 'R08': 'A', 'R02': 'C',
                     'R01': 'I', 'R04': 'I', 'R05': 'I', 'R06': 'I'},
    'IMP-2026-016': {'R05': 'R', 'R01': 'R', 'R08': 'A', 'R02': 'C',
                     'R03': 'I', 'R04': 'I', 'R06': 'I', 'R07': 'I'},
}

# ============================================================
# 效果验证指标（附件04）：status ∈ filled/pending/observing/pending_verify
# direction: down=越低越好, up=越高越好
# ============================================================
def M(task, idx, name, caliber, base, verify, unit, direction, status,
      vperiod=VERIFY_PERIOD, vnote=''):
    return dict(task=task, idx=idx, name=name, caliber=caliber,
                base_period=BASE_PERIOD, verify_period=vperiod,
                base=base, verify=verify, unit=unit, direction=direction,
                status=status, vnote=vnote)

METRICS = [
    # ---- 已关闭任务（指标全部回填） ----
    M('IMP-2026-001', 1, '物流时效类工单占比', '客服工单中归类为物流时效类的工单数÷当期工单总数',
      4.6, 2.8, '%', 'down', 'filled'),
    M('IMP-2026-001', 2, '物流延迟退款率', '物流延迟导致退款订单数÷当期物流类订单数',
      1.7, 0.9, '%', 'down', 'filled'),
    M('IMP-2026-004', 1, '商品差评率', '商品评论中差评数÷当期有效评论数',
      6.4, 4.3, '%', 'down', 'filled'),
    M('IMP-2026-004', 2, '客服态度类投诉占比', '投诉工单中客服态度类占比',
      8.2, 5.1, '%', 'down', 'filled'),
    M('IMP-2026-007', 1, 'FM-02描述不符退货率', 'FM-02 因描述不符发起退货数÷FM-02 当期订单数',
      5.9, 3.4, '%', 'down', 'filled'),
    M('IMP-2026-007', 2, 'FM-02详情页加购转化率', '详情页UV中加购UV占比',
      3.2, 4.1, '%', 'up', 'filled'),
    M('IMP-2026-011', 1, '墨西哥站客服CSAT', 'Mercado Libre MX 客服满意度评分（5分制均值）',
      3.9, 4.4, '分', 'up', 'filled'),
    M('IMP-2026-011', 2, '西语工单平均解决时长', '墨西哥站工单平均解决时长',
      26.5, 18.2, 'h', 'down', 'filled'),
    M('IMP-2026-015', 1, '核心SKU月均缺货天数', '核心SKU当月任一仓缺货天数均值',
      3.2, 1.4, '天', 'down', 'filled'),
    M('IMP-2026-015', 2, '缺货流失订单占比', '因缺货流失订单数÷当期总订单数',
      2.1, 0.7, '%', 'down', 'filled'),
    # ---- 待验收任务 ----
    M('IMP-2026-003', 1, 'NB-DB01尺码不符退货率', 'NB-DB01 因尺码不符发起退货数÷NB-DB01 当期订单数',
      7.8, 5.6, '%', 'down', 'filled', vnote='待验收复核'),
    M('IMP-2026-003', 2, '尺码咨询工单月均量', '客服工单中尺码咨询类月均工单数',
      86, 52, '单', 'down', 'filled', vnote='待验收复核'),
    M('IMP-2026-012', 1, '发票类工单月均量', '客服工单中发票类月均工单数',
      42, 31, '单', 'down', 'filled', vnote='待验收复核'),
    M('IMP-2026-008', 1, '达人内容合规驳回率', 'TikTok 达人投稿中合规驳回占比',
      12.6, None, '%', 'down', 'pending', vnote='验收退回：指标未回填'),
    M('IMP-2026-008', 2, '达人按期交付率', '达人按约定节点提交内容占比',
      71, None, '%', 'up', 'pending', vnote='验收退回：指标未回填'),
    # ---- 进行中任务（观察中/待验证） ----
    M('IMP-2026-002', 1, '客服首响≤60s占比', '客服工单首响时长≤60秒占比',
      78.3, 81.6, '%', 'up', 'observing',
      vperiod='2026-03 单月观察值', vnote='验证期未满，仅观察值'),
    M('IMP-2026-005', 1, '满减规则类咨询工单月均量', '客服工单中满减规则咨询类月均工单数',
      57, None, '单', 'down', 'pending_verify'),
    M('IMP-2026-006', 1, '退货运费争议工单月均量', '客服工单中退货运费争议类月均工单数',
      39, None, '单', 'down', 'pending_verify'),
    M('IMP-2026-010', 1, '工单分类准确率', '工单编码v2抽检准确率',
      82, 86.4, '%', 'up', 'observing',
      vperiod='2026-03 抽检观察值', vnote='验证期未满，仅观察值'),
    M('IMP-2026-013', 1, 'NB-DB02渗漏类差评占比', 'NB-DB02 评论中渗漏/闷湿类差评占比',
      3.4, 2.6, '%', 'down', 'observing',
      vperiod='2026-03 单月观察值', vnote='专项整改进行中，观察值'),
    # ---- 待启动任务（待验证） ----
    M('IMP-2026-009', 1, '库存快照周更及时率', '分仓库存快照按周更新及时率',
      71, None, '%', 'up', 'pending_verify'),
    M('IMP-2026-014', 1, 'NPS调研完成率', 'NPS 调研发出后有效回收率',
      61, None, '%', 'up', 'pending_verify'),
    M('IMP-2026-016', 1, '门店POS反馈月回流条数', 'SH-S01/CD-S01 门店POS顾客反馈月回流条数',
      0, None, '条', 'up', 'pending_verify'),
]

METRIC_STATUS = {'filled': '已回填', 'pending': '待回填（验收退回）',
                 'observing': '观察中（验证期未满）', 'pending_verify': '待验证（窗口未到）'}


# ============================================================
# SLA / 督办计算（TRK-02~05）
def d(s):
    y, m, dd = map(int, s.split('-'))
    return date(y, m, dd)


def add_workdays(start, n):
    """start 当日不计，从次日开始加 n 个工作日（周一~周五）。"""
    cur = start
    added = 0
    while added < n:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            added += 1
    return cur


def sla_deadline(t):
    """TRK-03：各状态 SLA 截止日。已关闭返回 None（不判逾期）。"""
    if t['status'] == '已关闭':
        return None
    if t['status'] == '待启动':
        return d(t['start'])          # 计划开始日即启动截止
    if t['status'] == '进行中':
        return d(t['plan_end'])        # 计划完成日
    if t['status'] == '待验收':
        return add_workdays(d(t['plan_end']), ACCEPT_DAYS)  # 计划完成+5工作日
    raise ValueError(t['status'])


def overdue_days(t):
    dl = sla_deadline(t)
    if dl is None:
        return None
    return (BASE - dl).days           # 正数=已逾期；负数=剩余天数


def supervise(t, od):
    """TRK-05 督办分级矩阵。od=逾期天数(正=逾期)/剩余天数(负)。"""
    if t['status'] == '已关闭':
        return '—', '已关闭任务不纳入督办'
    pri = t['pri']
    if od > 0:
        if pri == 'P0':
            return 'A-红色', '当日督办：CX总监+责任部门负责人联合督办，24h内提交纠偏方案'
        if pri == 'P1':
            if od >= 7:
                return 'A-红色', '当日督办：部门负责人督办，48h内提交追赶计划'
            if od >= 3:
                return 'B-橙色', '周督办：CX经理周会点名，周报跟踪'
            return 'C-黄色', '月度通报：台账标记+责任人提醒'
        # P2
        if od >= 14:
            return 'B-橙色', '周督办：CX经理周会点名'
        if od >= 7:
            return 'C-黄色', '月度通报：台账标记'
        return 'D-蓝色', '台账标记，不单独督办'
    # 未逾期
    remain = -od
    if remain <= 3:
        return 'C-黄色预警', 'SLA截止临近（≤3天），启动倒计时提醒'
    return '正常', '常规周报跟踪'


# 启动逾期标记：待启动且计划开始日已过 → 视同逾期，备注标注
LAUNCH_OVERDUE = [t['tid'] for t in TASKS
                  if t['status'] == '待启动' and d(t['start']) < BASE]


def task_eval(t):
    dl = sla_deadline(t)
    od = overdue_days(t)
    lvl, action = supervise(t, od) if od is not None else ('—', '已关闭任务不纳入督办')
    launch = '是' if t['tid'] in LAUNCH_OVERDUE else '否'
    if launch == '是' and lvl != '—':
        action = '【启动逾期】' + action
    return dict(deadline=dl, od=od, level=lvl, action=action, launch=launch)


EVAL = {t['tid']: task_eval(t) for t in TASKS}


def improve_rate(m):
    """改善率（相对变化，按方向取正为改善）。"""
    if m['base'] is None or m['verify'] is None:
        return None
    if m['direction'] == 'down':
        return (m['base'] - m['verify']) / m['base']
    return (m['verify'] - m['base']) / m['base']


def verdict(m):
    """达标判定：仅对已回填指标判定；观察中/待验证不判定（TRK-08）。"""
    if m['status'] in ('pending', 'pending_verify'):
        return '—'
    if m['status'] == 'observing':
        return '观察中不判定'
    r = improve_rate(m)
    if r is None:
        return '—'
    if r >= 0.20:
        return '达标'
    if r >= 0.10:
        return '部分达标'
    return '未达标'


def accept_action(t):
    """TRK-07/08 验收动作判定。"""
    ms = [m for m in METRICS if m['task'] == t['tid']]
    if t['status'] == '已关闭':
        partial = [m for m in ms if m['status'] == 'filled' and verdict(m) == '部分达标']
        if partial:
            return '已关闭·附条件说明（' + '、'.join(m['name'] for m in partial) + '部分达标）'
        return '已关闭·指标复核通过'
    if t['status'] == '待验收':
        pend = [m for m in ms if m['status'] == 'pending']
        if pend:
            return '退回补录指标，不予关闭'
        return '可关闭（进入验收流程）'
    return '—'


# ============================================================
# 附件生成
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


def generate_attachments():
    # ---------- 附件01 改进任务台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows = [[t['tid'], t['name'], t['dept'], t['pri'], t['src'], t['start'],
             t['plan_end'], t['status'], t['approver'], t['scope'], t['deliverable']]
            for t in TASKS]
    write_table(wb, '任务总清单', '2026Q1改进任务台账·任务总清单（16项跨部门任务）',
                ['任务编号', '任务名称', '责任部门', '优先级', '任务来源', '计划开始日',
                 '计划完成日', '当前状态', '验收人', '任务范围', '交付物'],
                rows, [14, 26, 20, 8, 12, 12, 12, 10, 16, 56, 30])
    ev_rows = [[e[0], TASK_MAP[e[0]]['name'], e[1], e[2], e[3], e[4], e[5]] for e in EVENTS]
    write_table(wb, '任务来源与立项', '任务来源与立项说明',
                ['任务编号', '任务名称', '来源类型', '立项依据'], [
                    ['IMP-2026-001', '干线运输时效优化（美西FBA干线）', '大促复盘', '双11大促物流时效投诉集中，复盘立项'],
                    ['IMP-2026-002', '客服首响时效优化（AI质检+排班）', 'NPS下滑归因', 'Q4 NPS下滑归因定位客服响应时效为Top3根因'],
                    ['IMP-2026-003', '纸尿裤NB-DB01尺码描述页更新', 'VOC文本聚类', '尺码不符类差评聚类占比上升'],
                    ['IMP-2026-004', '差评挽回SOP与话术库上线', '渠道差评', '差评率高于行业均值，需建立挽回机制'],
                    ['IMP-2026-005', '大促满减规则页面口径统一', '投诉聚类', '满减规则争议工单聚类上升'],
                    ['IMP-2026-006', '退货运费争议自动判定规则', '工单分类统计', '退货运费争议工单量居客服工单Top5'],
                    ['IMP-2026-007', '辅食机FM-02详情页烹饪视频', 'VOC文本聚类', '描述不符退货聚类指向使用指导缺失'],
                    ['IMP-2026-008', 'TikTok达人brief模板库', '季度复盘', '达人内容质量参差，需标准化brief'],
                    ['IMP-2026-009', '库存快照周更自动化', '系统升级', '月度快照无法支撑周度补货决策'],
                    ['IMP-2026-010', '客诉工单分类编码v2上线', 'NPS下滑归因', 'v1编码粒度不足，归因分析受限'],
                    ['IMP-2026-011', 'Mercado Libre西语客服话术包', '渠道差评', '墨西哥站差评中语言障碍占比高'],
                    ['IMP-2026-012', '发票抬头自助修改功能', '工单分类统计', '发票类人工改票工单量居高'],
                    ['IMP-2026-013', 'NB-DB02渗漏问题专项整改', 'VOC文本聚类', 'NB-DB02 闷湿渗漏差评潮专项跟踪'],
                    ['IMP-2026-014', 'NPS调研题库精简', '季度复盘', '38题题库回收率偏低'],
                    ['IMP-2026-015', '大促库存预警阈值重设', '大促复盘', '双11缺货损失复盘立项'],
                    ['IMP-2026-016', '门店POS反馈月度回流', '季度复盘', '线下门店反馈未入VOC库'],
                ], [14, 26, 14, 60])
    write_table(wb, '字段口径说明', '任务台账字段口径',
                ['字段', '口径'], [
                    ['任务编号', 'IMP-年份-序号，公司级唯一'],
                    ['优先级', 'P0=最高/P1=高/P2=常规，决定SLA督办分级（TRK-05）'],
                    ['计划开始日/计划完成日', '立项时批准的计划节点，逾期判定基准'],
                    ['当前状态', '待启动/进行中/待验收/已关闭四态；逾期为派生标记不占状态位（TRK-03）'],
                    ['验收人', '任务关闭审批人，指标回填确认责任人'],
                    ['任务来源', '改进任务的立项证据来源，便于效果归因'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件01_改进任务台账.xlsx'))

    # ---------- 附件02 任务状态与SLA记录 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    flow_rows = [[e[0], TASK_MAP[e[0]]['name'], e[1], e[2], e[3], e[4], e[5]]
                 for e in EVENTS]
    write_table(wb, '状态流转明细', '任务状态流转流水（2026Q1，基准日2026-03-31）',
                ['任务编号', '任务名称', '变更日期', '原状态', '新状态', '操作人', '变更说明'],
                flow_rows, [14, 26, 12, 10, 10, 10, 52])
    node_rows = []
    for t in TASKS:
        evs = [e for e in EVENTS if e[0] == t['tid']]
        starts = [e[1] for e in evs if e[3] == '进行中']
        submits = [e[1] for e in evs if e[3] == '待验收']
        closes = [e[1] for e in evs if e[3] == '已关闭']
        has_accept_path = bool(submits) or t['status'] in ('待验收', '已关闭')
        node_rows.append([t['tid'], t['name'], t['start'], t['plan_end'],
                          starts[0] if starts else '—',
                          submits[0] if submits else '—',
                          add_workdays(d(t['plan_end']), ACCEPT_DAYS).isoformat()
                          if has_accept_path else '—',
                          closes[0] if closes else '—', t['status']])
    write_table(wb, '任务节点日期', '任务节点日期台账（SLA截止测算输入）',
                ['任务编号', '任务名称', '计划开始日', '计划完成日', '实际开始日',
                 '实际提交验收日', '验收截止日(计划完成+5工作日)', '实际关闭日', '当前状态'],
                node_rows, [14, 26, 12, 12, 12, 14, 22, 12, 10])
    write_table(wb, '口径说明', '状态与SLA口径',
                ['项目', '口径'], [
                    ['状态机', '待启动→进行中→待验收→已关闭；逾期为派生标记不占状态位（TRK-03）'],
                    ['待启动SLA截止', '计划开始日；计划开始日已过仍未启动=启动逾期'],
                    ['进行中SLA截止', '计划完成日'],
                    ['待验收SLA截止', '计划完成日+5个工作日（周一~周五，不含节假日调整）'],
                    ['已关闭', '不判逾期，不纳入督办'],
                    ['基准日', '2026-03-31（2026Q1月度跟踪复盘日）'],
                    ['操作人', '状态流转操作人工号对应附件03角色（R01~R08）'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件02_任务状态与SLA记录.xlsx'))

    # ---------- 附件03 RACI责任矩阵 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    role_codes = [r[0] for r in ROLES]
    raci_rows = []
    for t in TASKS:
        row = [t['tid'], t['name'], t['dept'], t['pri'], t['status']]
        row += [RACI[t['tid']].get(rc, '—') for rc in role_codes]
        row.append(t['approver'])
        raci_rows.append(row)
    write_table(wb, 'RACI矩阵', '改进任务RACI责任矩阵（16任务×8角色）',
                ['任务编号', '任务名称', '责任部门', '优先级', '当前状态'] +
                [f'{rc} {ROLE_CODE[rc][1]}' for rc in role_codes] + ['验收人'],
                raci_rows,
                [14, 26, 20, 8, 10] + [11] * 8 + [16])
    role_rows = [[rc, name, dept, duty] for rc, name, dept, duty in ROLES]
    write_table(wb, '角色字典', 'RACI角色字典',
                ['角色编码', '角色名称', '所属部门', '职责说明'],
                role_rows, [10, 18, 18, 60])
    write_table(wb, 'RACI口径', 'RACI口径说明（TRK-06）',
                ['符号', '含义', '规则'], [
                    ['R', 'Responsible 负责执行', '每任务至少1个R；跨部门任务可有2个R（主责+协办）'],
                    ['A', 'Accountable 批准验收', '每任务恰好1个A；本季全部任务A=CX总监(R08)，跨部门任务联签部门负责人见验收人列'],
                    ['C', 'Consulted 咨询', '被咨询方须在里程碑节点反馈意见'],
                    ['I', 'Informed 知会', '状态变更与验收结果知会'],
                    ['—', '不适用', '矩阵空白单元格'],
                ], [10, 30, 80])
    wb.save(os.path.join(ATT, '附件03_RACI责任矩阵.xlsx'))

    # ---------- 附件04 效果验证指标数据 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = []
    for m in METRICS:
        t = TASK_MAP[m['task']]
        m_rows.append([m['task'], t['name'], m['idx'], m['name'], m['caliber'],
                       m['base_period'], m['verify_period'],
                       m['base'] if m['base'] is not None else '—',
                       m['verify'] if m['verify'] is not None else '待回填',
                       m['unit'], '越低越好' if m['direction'] == 'down' else '越高越好',
                       METRIC_STATUS[m['status']], m['vnote'] or '—',
                       t['status'], t['submit'] or '—', t['approver']])
    write_table(wb, '指标登记与回填', '效果验证指标登记与回填明细（基线期2025-10~12 / 验证期2026-01~03）',
                ['任务编号', '任务名称', '指标序号', '指标名称', '指标口径', '基线期',
                 '验证期', '基线值', '验证值', '单位', '指标方向', '回填状态', '备注',
                 '任务状态', '提交验收日', '验收人'],
                m_rows,
                [14, 24, 8, 20, 46, 16, 16, 10, 10, 8, 12, 18, 22, 10, 12, 14])
    write_table(wb, '口径说明', '指标口径说明（TRK-08）',
                ['项目', '口径'], [
                    ['基线期', '改进前近3个月：2025-10~2025-12'],
                    ['验证期', '改进后近3个月：2026-01~2026-03；进行中任务以单月观察值代替并标注'],
                    ['指标方向', 'down=越低越好（退货率/投诉占比/工单量/时长等）；up=越高越好（转化率/CSAT/占比等）'],
                    ['改善率', 'down指标=(基线-验证)/基线；up指标=(验证-基线)/基线；观察中/待验证不判定'],
                    ['达标阈值', '改善率≥20%达标；[10%,20%)部分达标；<10%未达标（TRK-08）'],
                    ['回填责任', '任务验收人负责指标回填；待验收任务指标未全部回填不得关闭（TRK-07）'],
                    ['数据来源', '客服工单系统/评论与评分库/NPS平台/ERP库存快照/门店POS回流'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件04_效果验证指标数据.xlsx'))

    # ---------- 附件05 跟踪规则与口径标准 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['TRK-01', '状态机定义', '任务状态四态流转：待启动→进行中→待验收→已关闭。待启动=已登记未动工；进行中=执行中；待验收=交付物提交等待验收；已关闭=验收通过归档。「逾期」不是独立状态，是由SLA截止日派生的标记。', '状态只能按序流转，不得跳态；退回须重新进入进行中'],
        ['TRK-02', 'SLA截止日', '待启动：SLA截止=计划开始日；进行中：SLA截止=计划完成日；待验收：SLA截止=计划完成日+5个工作日；已关闭：不判逾期。基准日=2026-03-31。', '工作日=周一~周五，不扣节假日'],
        ['TRK-03', '逾期判定', '基准日>该状态SLA截止日且状态≠已关闭 → 判定逾期，逾期天数=基准日-截止日（自然日）。待启动任务计划开始日已过未启动=启动逾期，按同一公式计逾期天数并在台账标注「启动逾期」。', '逾期天数一律自然日，不扣除周末节假日'],
        ['TRK-04', '验收时限', '待验收任务须在计划完成日后5个工作日内完成验收；逾期未验收按进行中同规则计逾期。验收通过→已关闭；验收不通过→退回进行中。', '指标未全部回填的待验收任务一律退回（TRK-07）'],
        ['TRK-05', 'SLA分级督办', 'P0逾期≥1天→A级当日督办；P1逾期≥7天→A级、3~6天→B级、1~2天→C级；P2逾期≥14天→B级、7~13天→C级、1~6天→D级；未逾期未关闭且距截止≤3天→C级预警；已关闭不督办。', 'A级=当日督办+24h纠偏方案；B级=周督办；C级=月度通报/预警；D级=台账标记'],
        ['TRK-06', 'RACI规则', '每任务恰好1个A（批准验收=CX总监R08）；R≥1个（跨部门任务可2个）；C=咨询、I=知会按需标注；矩阵与附件03一致。', 'A不得为空或多个；R为「—」的任务无效'],
        ['TRK-07', '指标回填与验收', '待验收任务关闭前须全部效果指标回填验证值；任一指标未回填→验收退回补录，不予关闭。已关闭任务指标复核发现部分达标→附条件关闭说明。', '观察中/待验证状态的指标不影响当前验收，但须在台账标注'],
        ['TRK-08', '指标口径', '改善率按指标方向计算（down=(基线-验证)/基线；up=(验证-基线)/基线）；≥20%达标、[10%,20%)部分达标、<10%未达标；基线期2025-10~12、验证期2026-01~03。', '单月观察值仅作参考，不替代验证期判定'],
    ]
    write_table(wb, '跟踪规则总表', '改进任务跟踪规则TRK-01~08',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules,
                [12, 20, 100, 40])
    sup_rows = [
        ['P0', '逾期≥1天', 'A级·红色', '当日督办：CX总监+责任部门负责人联合督办，24h内提交纠偏方案'],
        ['P1', '逾期≥7天', 'A级·红色', '当日督办：部门负责人督办，48h内提交追赶计划'],
        ['P1', '逾期3~6天', 'B级·橙色', '周督办：CX经理周会点名，周报跟踪'],
        ['P1', '逾期1~2天', 'C级·黄色', '月度通报：台账标记+责任人提醒'],
        ['P2', '逾期≥14天', 'B级·橙色', '周督办：CX经理周会点名'],
        ['P2', '逾期7~13天', 'C级·黄色', '月度通报：台账标记'],
        ['P2', '逾期1~6天', 'D级·蓝色', '台账标记，不单独督办'],
        ['任意', '未逾期且距截止≤3天', 'C级·黄色预警', 'SLA截止临近，启动倒计时提醒'],
        ['任意', '已关闭', '—', '不纳入督办'],
    ]
    write_table(wb, '督办分级矩阵', 'SLA分级督办矩阵（TRK-05）',
                ['优先级', '逾期天数/条件', '督办等级', '督办动作'], sup_rows,
                [10, 24, 14, 70])
    write_table(wb, '留痕字段字典', '跟踪台账留痕字段字典',
                ['字段', '必填', '说明'], [
                    ['任务编号/名称/部门/优先级', '是', '与附件01一致'],
                    ['当前状态', '是', '四态之一；逾期另列标记'],
                    ['SLA截止日', '是', '按TRK-02由状态推算'],
                    ['逾期天数', '是', '基准日-截止日（自然日）；未逾期填剩余天数并标注'],
                    ['督办等级/动作', '是', '按TRK-05矩阵'],
                    ['RACI确认', '是', 'R/A/C/I与附件03一致，每任务1个A'],
                    ['指标回填状态', '是', '已回填/待回填/观察中/待验证'],
                    ['验收结论', '是', '可关闭/退回/附条件说明/—'],
                ], [24, 10, 80])
    wb.save(os.path.join(ATT, '附件05_跟踪规则与口径标准.xlsx'))


# ============================================================
# 交付物：2026Q1改进任务月度跟踪台账（6 sheet，含真实公式）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # ---- Sheet1 跟踪总览 ----
    ws = wb.create_sheet('跟踪总览')
    write_title(ws, '2026Q1改进任务月度跟踪总览（16项·基准日2026-03-31）', 12)
    headers = ['任务编号', '任务名称', '责任部门', '优先级', '当前状态',
               'SLA截止日', '逾期/剩余天数', '是否逾期', '督办等级', '验收结论',
               '验收人', '数据来源']
    ws.append(headers)
    style_header(ws, 2, len(headers))
    r = 3
    for t in TASKS:
        e = EVAL[t['tid']]
        od = e['od']
        od_txt = f'{od}天逾期' if od is not None and od > 0 else (
            f'剩余{-od}天' if od is not None else '—')
        overdue_flag = '是' if (od is not None and od > 0) else '否'
        ws.append([t['tid'], t['name'], t['dept'], t['pri'], t['status'],
                   e['deadline'] if e['deadline'] else '—',
                   od_txt, overdue_flag, e['level'], accept_action(t),
                   t['approver'], '附件01~05'])
        r += 1
    # 统计块（真实公式，统计项/数值两列）
    ws.append(['统计项', '数值', '', '', '', '', '', '', '', '', '', ''])
    style_header(ws, ws.max_row, len(headers))
    last = r - 1  # 数据末行=18
    stat_defs = [
        ('已关闭任务数', f'=COUNTIF(E3:E{last},"已关闭")'),
        ('进行中任务数', f'=COUNTIF(E3:E{last},"进行中")'),
        ('待验收任务数', f'=COUNTIF(E3:E{last},"待验收")'),
        ('待启动任务数', f'=COUNTIF(E3:E{last},"待启动")'),
        ('逾期任务数', f'=COUNTIF(H3:H{last},"是")'),
        ('A级督办任务数', f'=COUNTIF(I3:I{last},"A-*")'),
        ('B级督办任务数', f'=COUNTIF(I3:I{last},"B-*")'),
        ('C级督办/预警任务数', f'=COUNTIF(I3:I{last},"C*")'),
        ('D级督办任务数', f'=COUNTIF(I3:I{last},"D-*")'),
        ('正常跟踪任务数', f'=COUNTIF(I3:I{last},"正常")'),
    ]
    for name, formula in stat_defs:
        ws.append([name, formula] + [''] * (len(headers) - 2))
    widths = [14, 26, 20, 8, 10, 12, 14, 10, 14, 30, 16, 12]
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'

    # ---- Sheet2 任务状态机明细 ----
    ws2 = wb.create_sheet('任务状态机明细')
    write_title(ws2, '任务状态机与流转路径明细（基准日2026-03-31）', 9)
    h2 = ['任务编号', '任务名称', '当前状态', '状态流转路径', '计划开始日',
          '计划完成日', 'SLA截止日', '逾期天数', '启动逾期标记']
    ws2.append(h2)
    style_header(ws2, 2, len(h2))
    for t in TASKS:
        evs = [e for e in EVENTS if e[0] == t['tid']]
        path = ' → '.join(dict.fromkeys([e[3] for e in evs])) or '待启动'
        e = EVAL[t['tid']]
        ws2.append([t['tid'], t['name'], t['status'], path, t['start'],
                    t['plan_end'],
                    e['deadline'] if e['deadline'] else '—',
                    e['od'] if e['od'] is not None else '—',
                    '是（计划开始日已过未启动）' if e['launch'] == '是' else '否'])
    autowidth(ws2, [14, 26, 10, 30, 12, 12, 12, 10, 22])
    wrap_all(ws2, min_row=2)
    ws2.freeze_panes = 'A3'

    # ---- Sheet3 SLA督办分级 ----
    ws3 = wb.create_sheet('SLA督办分级')
    write_title(ws3, 'SLA分级督办清单（未关闭任务11项）', 8)
    h3 = ['任务编号', '任务名称', '优先级', '当前状态', 'SLA截止日',
          '逾期天数(公式)', '督办等级', '督办动作']
    ws3.append(h3)
    style_header(ws3, 2, len(h3))
    r3 = 3
    for t in TASKS:
        if t['status'] == '已关闭':
            continue
        e = EVAL[t['tid']]
        ws3.append([t['tid'], t['name'], t['pri'], t['status'],
                    e['deadline'],   # date对象，供F列公式计算
                    f'=DATE(2026,3,31)-E{r3}',  # 逾期天数真实公式（基准日-截止日）
                    e['level'], e['action']])
        r3 += 1
    ws3.append([])
    ws3.append(['注', '逾期天数列公式=基准日(2026-03-31)-SLA截止日；正值=已逾期天数，负值=剩余天数。督办等级按附件05 TRK-05矩阵判定。',
                '', '', '', '', '', ''])
    autowidth(ws3, [14, 26, 8, 10, 12, 16, 14, 70])
    wrap_all(ws3, min_row=2)
    ws3.freeze_panes = 'A3'

    # ---- Sheet4 RACI责任矩阵 ----
    ws4 = wb.create_sheet('RACI责任矩阵')
    write_title(ws4, '改进任务RACI责任矩阵确认版（16任务×8角色）', 14)
    h4 = ['任务编号', '任务名称', '责任部门', '优先级', '当前状态'] + \
         [f'{rc}' for rc, _, _, _ in ROLES] + ['验收人(A)', 'R计数', 'A计数']
    ws4.append(h4)
    style_header(ws4, 2, len(h4))
    for t in TASKS:
        vals = [RACI[t['tid']].get(rc, '—') for rc, _, _, _ in ROLES]
        ws4.append([t['tid'], t['name'], t['dept'], t['pri'], t['status']] +
                   vals + [t['approver'],
                           f'=COUNTIF(F{ws4.max_row+1}:M{ws4.max_row+1},"R")',
                           f'=COUNTIF(F{ws4.max_row+1}:M{ws4.max_row+1},"A")'])
    autowidth(ws4, [14, 26, 20, 8, 10] + [8] * 8 + [14, 8, 8])
    wrap_all(ws4, min_row=2)
    ws4.freeze_panes = 'A3'

    # ---- Sheet5 效果验证指标回填 ----
    ws5 = wb.create_sheet('效果验证指标回填')
    write_title(ws5, '效果验证指标回填与改善判定（基线2025-10~12/验证2026-01~03）', 11)
    h5 = ['任务编号', '任务名称', '指标名称', '指标方向', '基线值', '验证值',
          '单位', '改善率(公式)', '达标判定', '回填状态', '验收动作']
    ws5.append(h5)
    style_header(ws5, 2, len(h5))
    r5 = 3
    for m in METRICS:
        t = TASK_MAP[m['task']]
        base_v = m['base']
        ver_v = m['verify']
        # 改善率公式：仅对已回填/观察中（有验证值）行生成真实公式
        if ver_v is not None and base_v not in (None, 0):
            if m['direction'] == 'down':
                formula = f'=ROUND((E{r5}-F{r5})/E{r5}*100,1)'
            else:
                formula = f'=ROUND((F{r5}-E{r5})/E{r5}*100,1)'
        else:
            formula = '待回填'
        ws5.append([m['task'], t['name'], m['name'],
                    '越低越好' if m['direction'] == 'down' else '越高越好',
                    base_v if base_v is not None else '—',
                    ver_v if ver_v is not None else '待回填',
                    m['unit'], formula,
                    verdict(m),
                    METRIC_STATUS[m['status']], accept_action(t)])
        r5 += 1
    autowidth(ws5, [14, 24, 20, 10, 10, 10, 8, 14, 10, 20, 30])
    wrap_all(ws5, min_row=2)
    ws5.freeze_panes = 'A3'

    # ---- Sheet6 口径说明与判例 ----
    ws6 = wb.create_sheet('口径说明与判例')
    write_title(ws6, '口径说明与关键判例（TRK-01~08）', 3)
    cal_rows = [
        ['状态机', '待启动→进行中→待验收→已关闭四态；逾期为SLA派生标记不占状态位', 'TRK-01/03'],
        ['SLA截止', '待启动=计划开始日；进行中=计划完成日；待验收=计划完成+5工作日；已关闭不判', 'TRK-02'],
        ['逾期判定', '基准日2026-03-31>截止日且未关闭→逾期；逾期天数=基准日-截止日（自然日）', 'TRK-03'],
        ['督办分级', 'P0逾期≥1天→A；P1≥7天→A/3~6天→B/1~2天→C；P2≥14天→B/7~13天→C/1~6天→D；距截止≤3天→C预警', 'TRK-05'],
        ['RACI', '每任务恰1个A=CX总监(R08)；R≥1；C/I按需', 'TRK-06'],
        ['指标回填', '待验收任务指标未全部回填→退回不予关闭；改善率≥20%达标/[10%,20%)部分/<10%未达标', 'TRK-07/08'],
        ['数据血缘', '任务台账←附件01；状态流转←附件02；RACI←附件03；指标←附件04；规则←附件05', '本台账'],
    ]
    ws6.append(['口径项', '公式/定义', '依据'])
    style_header(ws6, 2, 3)
    for row in cal_rows:
        ws6.append(row)
    case_rows = [
        ['IMP-2026-009', '启动逾期判例', '库存快照周更自动化计划2026-01-15启动，至基准日75天未启动（资源未到位）。待启动任务启动日已过=启动逾期，按P1逾期≥7天判定A级红色督办，当日督办+48h追赶计划；台账标注「启动逾期」。'],
        ['IMP-2026-010', 'P0执行逾期判例', '工单分类编码v2计划2026-03-09完成，逾期22天仍在进行中。P0任务任何逾期≥1天即A级红色督办，CX总监+IT产品经理联合督办，24h内提交纠偏方案；影响NPS归因数据链路。'],
        ['IMP-2026-013', 'P0专项逾期判例', 'NB-DB02渗漏专项整改计划2026-03-13完成，逾期18天。供应商批次筛查周期长于预期，渗漏类差评占比观察值3.4%→2.6%改善中但未达标线。P0逾期→A级督办，整改复盘延期至4月。'],
        ['IMP-2026-008', '验收退回判例', 'TikTok达人brief模板库已提交验收但2项效果指标（合规驳回率/按期交付率）均未回填。按TRK-07验收退回补录指标，不予关闭；督办等级C预警（距验收截止1天）。'],
        ['IMP-2026-003', '验收环节逾期判例', '尺码描述页更新执行完成已提交验收，但验收截止日2026-03-27已过4天未关闭（验收人排期冲突）。按TRK-02待验收截止=计划完成+5工作日，逾期4天P1→B级橙色周督办；指标已回填且改善达标，可优先验收关闭。'],
        ['IMP-2026-011', '部分达标判例', '西语客服话术包已关闭：解决时长26.5h→18.2h改善31.3%达标，但CSAT 3.9→4.4仅提升12.8%属部分达标。按TRK-08附条件关闭说明，Q2跟踪CSAT是否继续爬坡。'],
    ]
    r6 = ws6.max_row + 2
    ws6.cell(row=r6, column=1, value='判例编号').font = HDR_FONT
    ws6.cell(row=r6, column=2, value='判例类型与说明').font = HDR_FONT
    ws6.cell(row=r6, column=3, value='').font = HDR_FONT
    for cid, ctype, desc in case_rows:
        ws6.append([cid, f'{ctype}：{desc}', ''])
    autowidth(ws6, [16, 110, 14])
    wrap_all(ws6, min_row=2)

    wb.save(os.path.join(DEL, '2026Q1改进任务月度跟踪台账.xlsx'))


# ============================================================
# stats.json
# ============================================================
def build_stats():
    status_dist = {}
    for t in TASKS:
        status_dist[t['status']] = status_dist.get(t['status'], 0) + 1
    overdue_tasks = [t['tid'] for t in TASKS if EVAL[t['tid']]['od'] is not None
                     and EVAL[t['tid']]['od'] > 0]
    level_dist = {}
    for t in TASKS:
        lvl = EVAL[t['tid']]['level']
        key = lvl.split('-')[0] if lvl != '—' else '—'
        level_dist[key] = level_dist.get(key, 0) + 1
    metric_filled = sum(1 for m in METRICS if m['status'] == 'filled')
    metric_total = len(METRICS)
    return dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026Q1改进任务月度跟踪台账',
        base_date=BASE_STR,
        caliber='月度常规台账跟踪口径（与T7大促清零专项区隔）',
        periods=dict(baseline=BASE_PERIOD, verify=VERIFY_PERIOD,
                     accept_workdays=ACCEPT_DAYS),
        task_count=len(TASKS),
        status_distribution=status_dist,
        overdue=dict(
            count=len(overdue_tasks), tasks=overdue_tasks,
            detail={t: dict(
                deadline=EVAL[t]['deadline'].isoformat(),
                days=EVAL[t]['od'], level=EVAL[t]['level'],
                launch_overdue=(t in LAUNCH_OVERDUE)) for t in overdue_tasks},
        ),
        supervision_distribution=level_dist,
        launch_overdue=LAUNCH_OVERDUE,
        metrics=dict(
            total=metric_total, filled=metric_filled,
            pending=[m['task'] for m in METRICS if m['status'] == 'pending'],
            observing=[m['task'] for m in METRICS if m['status'] == 'observing'],
            pending_verify=[m['task'] for m in METRICS if m['status'] == 'pending_verify'],
            verdicts={f"{m['task']}-M{m['idx']}": dict(
                name=m['name'], base=m['base'], verify=m['verify'],
                rate=improve_rate(m), verdict=verdict(m))
                for m in METRICS if m['verify'] is not None},
        ),
        acceptance={t['tid']: accept_action(t) for t in TASKS},
        tasks={t['tid']: dict(
            name=t['name'], dept=t['dept'], pri=t['pri'], status=t['status'],
            plan_start=t['start'], plan_end=t['plan_end'],
            sla_deadline=EVAL[t['tid']]['deadline'].isoformat()
            if EVAL[t['tid']]['deadline'] else None,
            overdue_days=EVAL[t['tid']]['od'],
            supervise=EVAL[t['tid']]['level'], action=EVAL[t['tid']]['action'],
        ) for t in TASKS},
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverables=1 stats=', sp)
    for t in TASKS:
        e = EVAL[t['tid']]
        print(t['tid'], t['pri'], t['status'],
              'deadline=', e['deadline'], 'od=', e['od'],
              'level=', e['level'], '|', accept_action(t))
    print('overdue_tasks=', stats['overdue']['tasks'])
    print('supervision=', stats['supervision_distribution'])
    print('metrics filled=', stats['metrics']['filled'], '/', stats['metrics']['total'])


if __name__ == '__main__':
    main()
