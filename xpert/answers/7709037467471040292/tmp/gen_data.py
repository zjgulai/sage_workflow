#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037467471040292 跟踪数据问题关闭（P2 meta_hit=false）

场景：棉朵BloomBaby 2026Q1 数据问题工单季度台账关闭跟踪。跟踪基准日
2026-03-31，覆盖 24 张在册数据问题工单。状态机为「待认领/处理中/待验收/
已关闭/复发重开」，并跟踪 SLA 督办升级、验收退回、复发判例与根因分类。

产出：attachments/ 5 份 xlsx + deliverables/ 1 份 xlsx（真实 Excel 公式 +
OOXML 缓存值）+ tmp/stats.json。所有聚合数字均由本脚本从工单明细实算。
"""
import io
import json
import os
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter
from datetime import date, timedelta

import openpyxl
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
for _d in (ATT, DEL):
    os.makedirs(_d, exist_ok=True)

TID = '7709037467471040292'
BASE = date(2026, 3, 31)
BASE_STR = BASE.isoformat()
QUARTER = '2026Q1'
BRAND = '棉朵BloomBaby'
COMPANY = '棉朵（上海）母婴科技有限公司'
SECT_FONT = Font(bold=True, size=11)

RESOLUTION_DAYS = {'P0': 7, 'P1': 15, 'P2': 30}
CLAIM_WORKDAYS = {'P0': 1, 'P1': 1, 'P2': 2}
ACCEPT_WORKDAYS = {'P0': 2, 'P1': 3, 'P2': 5}
RECURRENCE_DAYS = {'P0': 3, 'P1': 5, 'P2': 7}

ROOTCAUSES = [
    '源系统字段变更', '接口/调度作业失败', '口径规则缺失/冲突', '主数据重复/错码',
    '权限/配置错误', '手工录入/补数错误', '第三方返回延迟/限流'
]
DOMAINS = ['订单交易', '库存履约', '商品主数据', '财务结算', '会员客户', '营销投放']


def d(s):
    if not s:
        return None
    y, m, dd = map(int, s.split('-'))
    return date(y, m, dd)


def iso(x):
    return x.isoformat() if isinstance(x, date) else (x or '—')


def add_workdays(start, n):
    """start 当日不计，从次日开始加 n 个工作日（周一~周五）。"""
    cur = start
    added = 0
    while added < n:
        cur += timedelta(days=1)
        if cur.weekday() < 5:
            added += 1
    return cur


def tk(tid, title, domain, system, pri, source, owner, steward, acceptor,
       created, claimed, status, root, impact, scope, fix, evidence,
       affected, submits=None, returns=None, close=None, first_close=None,
       reopen=None, reopen_count=0, rework_start=None, rework_submit=None,
       recurrence_cause='', signature=0.0):
    return dict(
        id=tid, title=title, domain=domain, system=system, pri=pri, source=source,
        owner=owner, steward=steward, acceptor=acceptor, created=created,
        claimed=claimed, status=status, root=root, impact=impact, scope=scope,
        fix=fix, evidence=evidence, affected=affected,
        submits=submits or [], returns=returns or [], close=close,
        first_close=first_close, reopen=reopen, reopen_count=reopen_count,
        rework_start=rework_start, rework_submit=rework_submit,
        recurrence_cause=recurrence_cause, signature=signature,
    )


# ============================================================
# 1) 原始工单主数据（24 张，2026Q1 在册）
# submits 为每次提交验收日期；returns 为(退回日期,退回原因,缺失证据)。
# 对复发后再次关闭的工单：first_close=首次关闭，reopen=复发重开，
# rework_start/rework_submit/close=二次修复关键节点。
# ============================================================
TICKETS = [
    tk('DQ-2026-001', 'OMS订单事实重复写入EDW导致GMV虚增', '订单交易', 'OMS→EDW订单链路', 'P0',
       '质量规则告警', '数据平台组', '订单交易数据管家', '财务结算数据管家',
       '2026-01-05', '2026-01-05', '已关闭', '接口/调度作业失败',
       '重复订单行12,840条，GMV虚增US$86,400.00',
       'Amazon US/DE与Shopify订单事实表2026-01-04~01-08分区',
       '补齐幂等键、重刷重复分区、上线订单号+行号唯一性质量规则',
       'edo_fact_order_dup_rule连续3次告警；重复键样本与重跑日志一致', 12840,
       submits=['2026-01-09'], close='2026-01-12'),
    tk('DQ-2026-002', 'WMS批次库存新增字段导致履约快照映射断链', '库存履约', 'WMS→EDW库存链路', 'P1',
       '报表稽核', '供应链数据组', '库存履约数据管家', '供应链计划负责人',
       '2026-03-02', '2026-03-03', '处理中', '源系统字段变更',
       '库存快照缺口涉及18,600件可售库存',
       '杭州仓/FBA美西/FBA欧洲分仓库存快照与补货看板',
       '补齐batch_reserve_type字段映射并回刷3月快照，等待WMS供应商确认枚举终值',
       'WMS 2026-02-28接口变更说明；ods_inv_snapshot空值率由0.2%升至18.7%', 18600),
    tk('DQ-2026-003', '退款手续费扣减口径缺失导致结算金额偏差', '财务结算', 'ERP财务结算', 'P1',
       '财务对账', '财务数据组', '财务结算数据管家', '财务BP负责人',
       '2026-01-12', '2026-01-13', '已关闭', '口径规则缺失/冲突',
       '结算偏差US$12,470.00，覆盖3个渠道',
       'Amazon US/EU与Mercado Libre MX退款结算流水',
       '明确退款手续费按退款成功日扣减，补录口径说明并回刷差异凭证',
       '银行流水、平台结算单与ERP凭证三向核对差异明细', 12470,
       submits=['2026-01-23', '2026-01-28'],
       returns=[('2026-01-26', '部分退款场景未覆盖', '缺少部分退款手续费回冲样例与凭证号映射')],
       close='2026-01-30'),
    tk('DQ-2026-004', '同款SKU条码重复导致库存扣减串码', '商品主数据', 'MDM商品主数据', 'P1',
       '业务反馈', '商品数据组', '商品主数据管家', '商品中心负责人',
       '2026-03-09', '2026-03-09', '待验收', '主数据重复/错码',
       '串码SKU 42个，库存扣减差异1,180件',
       'NB-DB01/FW-80/BF-150相关条码池与WMS扣减流水',
       '冻结重复条码、合并主档、保留历史映射别名并回刷WMS扣减映射',
       'MDM重复条码清单42个；WMS扣减流水与商品主档交叉样本', 1180,
       submits=['2026-03-18', '2026-03-23'],
       returns=[('2026-03-20', '合并范围遗漏捆绑装SKU', '缺少捆绑装条码映射与库存回滚说明')]),
    tk('DQ-2026-005', '取消单可见性权限配置错误导致订单虚占库存', '订单交易', 'OMS权限中心', 'P2',
       '客服升级', '订单数据组', '订单交易数据管家', '客服运营负责人',
       '2026-01-15', '2026-01-15', '已关闭', '权限/配置错误',
       '虚占库存2,460件，影响1,030张订单',
       'OMS取消单状态权限、客服工作台与可发货池',
       '修正取消单只读过滤权限，回收越权视图并复算可发货池',
       '权限审计日志；取消单仍入可发货池的订单样本1,030张', 2460,
       submits=['2026-02-06'], close='2026-02-10'),
    tk('DQ-2026-006', '海外仓EDI库存回传重试非幂等导致在途重复', '库存履约', 'WMS/EDI网关', 'P0',
       '质量规则告警', '供应链数据组', '库存履约数据管家', '仓储运营负责人',
       '2026-03-04', '2026-03-04', '处理中', '接口/调度作业失败',
       '在途库存重复7,320件，覆盖墨西哥海外仓',
       '墨西哥海外仓EDI ASN回传、ERP在途库存与补货建议',
       '修复EDI重试幂等键，清除重复在途并补做3月1~10日差异核销',
       'edi_asn_retry_log显示同一ASN最多重放4次；重复在途样本已锁定', 7320,
       submits=['2026-03-13'],
       returns=[('2026-03-17', '修复只覆盖增量，不覆盖历史重复', '缺少3月1~10日重复在途核销明细')]),
    tk('DQ-2026-007', 'CRM会员合并映射字段变更导致会员权益丢失', '会员客户', 'CRM→CDP会员链路', 'P1',
       '业务反馈', '客户数据组', '会员客户数据管家', '客户运营负责人',
       '2026-01-20', '2026-01-20', '已关闭', '源系统字段变更',
       '会员权益丢失4,215人，积分余额偏差318,600分',
       'CRM会员合并、CDP会员标签、积分权益账户',
       '适配member_merge_ver字段、回刷合并映射并补偿权益账户',
       'CRM schema变更单；合并前后member_id映射缺口4,215个', 4215,
       submits=['2026-01-30'], close='2026-02-15', first_close='2026-02-02',
       reopen='2026-02-10', reopen_count=1, rework_start='2026-02-11', rework_submit='2026-02-13',
       recurrence_cause='首次修复只处理CRM实时同步，未覆盖批量导入会员的合并映射',
       signature=0.94),
    tk('DQ-2026-008', '手工补录退款单漏填渠道导致对账差', '订单交易', 'OMS手工补录台', 'P2',
       '财务对账', '订单数据组', '订单交易数据管家', '财务结算数据管家',
       '2026-03-30', '', '待认领', '手工录入/补数错误',
       '退款对账差US$3,260.00，漏填渠道618单',
       '3月27~29日手工补录退款单、平台退款流水与银行到账',
       '补填渠道字段并上线必填校验，复核同批618张退款单',
       '退款补录台账中渠道字段空值618条，银行流水可逐笔匹配', 618),
    tk('DQ-2026-009', '商品计量单位换算口径冲突导致销量汇总偏差', '商品主数据', 'MDM/BI指标层', 'P1',
       '报表稽核', '商品数据组', '商品主数据管家', 'BI负责人',
       '2026-03-18', '2026-03-18', '待验收', '口径规则缺失/冲突',
       '销量汇总偏差9.6%，涉及湿巾/纸尿裤6个SKU',
       'FW-80、NB-DB01箱/包/片三层计量单位与BI销量指标',
       '统一以最小销售单位入库，箱规换算以MDM生效日期为准并回刷指标层',
       'MDM箱规版本表与BI销量公式对比，6个SKU偏差样本', 6,
       submits=['2026-03-30']),
    tk('DQ-2026-010', 'TikTok广告花费接口延迟导致投放日报缺口', '营销投放', 'TikTok Open API→ADS', 'P2',
       '报表稽核', '营销数据组', '营销投放数据管家', '品牌营销负责人',
       '2026-01-26', '2026-01-27', '已关闭', '第三方返回延迟/限流',
       '投放日报缺口US$8,940.00，影响TikTok US/UK',
       'TikTok Shop US/UK广告花费、达人短视频投放日报',
       '增加延迟回补窗口与分层重试，日报展示数据成熟时间',
       'TikTok API响应日志；1月19~22日花费缺口逐活动核对表', 8940,
       submits=['2026-02-16'], close='2026-02-20'),
    tk('DQ-2026-011', '分仓库存快照调度间歇失败导致可售库存滞后', '库存履约', 'WMS调度中心', 'P2',
       '系统监控', '供应链数据组', '库存履约数据管家', '仓储运营负责人',
       '2026-03-23', '2026-03-24', '处理中', '接口/调度作业失败',
       '可售库存滞后最长26小时，涉及4个仓',
       '杭州仓/FBA美西/FBA欧洲/墨西哥海外仓可售库存快照',
       '修复调度依赖锁，补做失败窗口快照并增加失败自动重跑',
       '调度中心3月24/27/30日失败日志与补跑记录', 4),
    tk('DQ-2026-012', '发票税率主数据错码导致结算税额偏差', '财务结算', 'ERP发票主数据', 'P1',
       '审计抽查', '财务数据组', '财务结算数据管家', '财务BP负责人',
       '2026-02-02', '2026-02-02', '已关闭', '主数据重复/错码',
       '税额偏差US$6,780.00，发票412张',
       'Amazon EU与Shopify EU发票税率主数据、结算凭证',
       '修正DE/FR/IT税率码，重开412张发票凭证并建立税率变更复核',
       'ERP税率码表与欧盟站点发票样本，错码率1.9%', 412,
       submits=['2026-02-10', '2026-02-16', '2026-02-19'],
       returns=[('2026-02-12', '仅修正德国站，法国/意大利站遗漏', '缺少FR/IT站点税率码对照表'),
                ('2026-02-18', '红冲凭证与原始发票号未完全关联', '缺少红冲凭证号映射清单')],
       close='2026-02-20'),
    tk('DQ-2026-013', 'Amazon退款状态枚举变更导致退款单漏同步', '订单交易', 'Amazon SP-API→OMS', 'P0',
       '客服升级', '订单数据组', '订单交易数据管家', '客服运营负责人',
       '2026-02-10', '2026-02-10', '复发重开', '源系统字段变更',
       '退款漏同步1,126单，售后金额US$41,350.00',
       'Amazon US/DE/UK退款状态、OMS售后单与客服工单',
       '适配refund_status_v2枚举、重放漏同步消息并增加枚举变更契约测试',
       'SP-API变更通知、漏同步消息样本与OMS售后单缺口清单', 1126,
       submits=['2026-02-13'], first_close='2026-02-16', reopen='2026-03-26', reopen_count=1,
       recurrence_cause='首次修复覆盖US站，DE/UK站枚举别名表未同步，复发签名一致率0.96',
       signature=0.96),
    tk('DQ-2026-014', '会员标签写权限配置错误导致圈层投放错发', '会员客户', 'CDP权限中心', 'P2',
       '合规审查', '客户数据组', '会员客户数据管家', '客户运营负责人',
       '2026-02-06', '2026-02-09', '已关闭', '权限/配置错误',
       '错发圈层人群12,480人，优惠券成本US$4,920.00',
       'CDP会员标签、营销圈层、优惠券投放任务',
       '回收标签写权限、增加双人复核并回滚错发圈层',
       '权限变更审计日志与错发投放任务清单', 12480,
       submits=['2026-02-27'], close='2026-03-04'),
    tk('DQ-2026-015', '多币种结算汇率时点口径冲突导致毛利波动', '财务结算', 'ERP财务结算', 'P1',
       '经营分析反馈', '财务数据组', '财务结算数据管家', '经营分析负责人',
       '2026-03-10', '2026-03-10', '待验收', '口径规则缺失/冲突',
       '毛利波动±1.8pp，涉及USD/EUR/MXN三币种',
       '订单入账汇率、平台结算汇率、财务月结汇率三层口径',
       '统一毛利分析采用订单入账日汇率，结算差异单列为汇兑损益并回刷2~3月报表',
       'ERP汇率表、平台结算单与BI毛利口径三者差异矩阵', 3,
       submits=['2026-03-18', '2026-03-23', '2026-03-30'],
       returns=[('2026-03-20', 'EUR渠道仍按结算日汇率计算', '缺少EUR订单入账日汇率映射'),
                ('2026-03-25', '汇兑损益与毛利调整混列', '缺少汇兑损益单列凭证号')]),
    tk('DQ-2026-016', '商品别名表未同步导致重复SKU合并后回流', '商品主数据', 'MDM商品主数据', 'P2',
       '质量规则告警', '商品数据组', '商品主数据管家', '商品中心负责人',
       '2026-01-28', '2026-01-29', '已关闭', '主数据重复/错码',
       '重复档案回流37个SKU，库存报表重复1,020件',
       'MDM商品主档、渠道商品别名表、库存汇总报表',
       '清理重复档案、同步别名表并设置合并后防回流校验',
       '重复档案合并审计与TikTok渠道别名回流样本', 1020,
       submits=['2026-02-20'], close='2026-03-11', first_close='2026-02-25',
       reopen='2026-03-05', reopen_count=1, rework_start='2026-03-06', rework_submit='2026-03-10',
       recurrence_cause='合并主档完成但TikTok渠道别名表未同步，渠道同步任务再次写入旧编码',
       signature=0.91),
    tk('DQ-2026-017', 'WMS与ERP在途库存字段断裂导致补货量失真', '库存履约', 'WMS→ERP在途链路', 'P0',
       '供应链预警', '供应链数据组', '库存履约数据管家', '供应链计划负责人',
       '2026-03-16', '2026-03-18', '处理中', '接口/调度作业失败',
       '补货量失真9,800件，覆盖FBA美西/欧洲',
       'WMS在途库存、ERP采购在途、补货建议模型',
       '修复in_transit_qty字段映射，重放3月在途快照并复核采购建议',
       'WMS字段映射版本与ERP接口报文缺失样本', 9800),
    tk('DQ-2026-018', 'Shopify客户授权字段schema变更导致同意状态丢失', '会员客户', 'Shopify API→CDP', 'P1',
       '合规审查', '客户数据组', '会员客户数据管家', '数据合规专员',
       '2026-02-18', '2026-02-18', '复发重开', '源系统字段变更',
       '授权状态丢失8,930人，影响欧盟合规报表',
       'Shopify欧盟客户营销授权、CDP同意状态、合规报送表',
       '适配consent_status_v2、回填历史授权并增加schema漂移监控',
       'Shopify API schema diff与CDP同意状态空值样本', 8930,
       submits=['2026-02-27'], first_close='2026-03-03', reopen='2026-03-25', reopen_count=1,
       recurrence_cause='首次修复未覆盖Shopify test consent字段映射，欧盟站点二次变更后复发',
       signature=0.93),
    tk('DQ-2026-019', 'Amazon广告API限流导致投放消耗回传延迟', '营销投放', 'Amazon Ads API→BI', 'P2',
       '报表稽核', '营销数据组', '营销投放数据管家', '品牌营销负责人',
       '2026-02-20', '2026-02-23', '已关闭', '第三方返回延迟/限流',
       '消耗延迟US$11,260.00，影响Amazon US/EU',
       'Amazon US/EU广告消耗、BI投放日报与预算预警',
       '增加分页限速与夜间补偿窗口，重跑2月15~18日消耗数据',
       'Amazon Ads API 429响应日志与补跑批次记录', 11260,
       submits=['2026-03-13'], close='2026-03-18'),
    tk('DQ-2026-020', '库存快照并发写覆盖导致分仓库存跳变', '库存履约', 'WMS调度中心', 'P0',
       '供应链预警', '供应链数据组', '库存履约数据管家', '仓储运营负责人',
       '2026-03-05', '2026-03-05', '复发重开', '接口/调度作业失败',
       '库存跳变5,400件，触发超卖预警312单',
       '四仓库存快照、超卖预警、补货建议模型',
       '增加快照版本锁与并发写冲突检测，重放3月4~8日快照',
       '并发写冲突日志、库存跳变审计表与312张超卖预警订单', 5400,
       submits=['2026-03-10'], first_close='2026-03-11', reopen='2026-03-28', reopen_count=1,
       recurrence_cause='首次修复只锁定单仓任务，跨仓汇总任务仍可并发覆盖，复发签名一致率0.92',
       signature=0.92),
    tk('DQ-2026-021', '类目映射错码导致商品GMV归集错位', '商品主数据', 'MDM类目中心', 'P1',
       '经营分析反馈', '商品数据组', '商品主数据管家', '经营分析负责人',
       '2026-03-12', '2026-03-13', '处理中', '主数据重复/错码',
       '类目GMV错位US$52,700.00，涉及玩具/洗护',
       'MDM类目树、商品主档、BI类目GMV汇总',
       '修正二级类目错码，回刷3月GMV归集并增加类目变更审批',
       '类目映射版本diff与错位SKU清单', 52700),
    tk('DQ-2026-022', '风控标志权限配置错误导致拦截单误入发货池', '订单交易', 'OMS风控中心', 'P2',
       '内控审计', '订单数据组', '订单交易数据管家', '仓储运营负责人',
       '2026-02-24', '2026-02-24', '已关闭', '权限/配置错误',
       '拦截单误入发货池186单，风险敞口US$9,830.00',
       'OMS风控拦截、仓储发货池、权限审计日志',
       '修正风控标志读权限，拦截单强制排除发货池并追溯186单处置结果',
       '权限配置变更记录与误入发货池订单清单', 186,
       submits=['2026-03-18'], close='2026-03-25'),
    tk('DQ-2026-023', '达人投放ROI归因口径缺失导致渠道ROI失真', '营销投放', '达人投放平台→BI', 'P2',
       '经营分析反馈', '营销数据组', '营销投放数据管家', '品牌营销负责人',
       '2026-03-25', '2026-03-26', '待验收', '口径规则缺失/冲突',
       'ROI偏差0.42，影响达人投放复盘27个活动',
       'TikTok达人短视频/直播归因、优惠券核销、BI ROI指标',
       '统一末次点击+优惠券码双口径，补写归因优先级并回刷27个活动',
       '达人归因日志、优惠券核销明细与BI ROI公式差异表', 27,
       submits=['2026-03-31']),
    tk('DQ-2026-024', '手工补录汇率小数位错误导致结算金额异常', '财务结算', 'ERP汇率补录台', 'P0',
       '财务对账', '财务数据组', '财务结算数据管家', '财务BP负责人',
       '2026-03-27', '', '待认领', '手工录入/补数错误',
       '结算金额异常US$18,600.00，影响3月最后一周',
       'MXN/CNY手工补录汇率、Mercado Libre结算流水、ERP凭证',
       '冻结错误汇率版本、按权威汇率表重算并上线双人复核',
       '0.41误录为4.10的版本记录与异常凭证样本', 18600),
]

assert len(TICKETS) == 24
TMAP = {t['id']: t for t in TICKETS}

# 非复发关闭工单 first_close 默认等于 close。
for _t in TICKETS:
    if _t['close'] and not _t['first_close']:
        _t['first_close'] = _t['close']


# ============================================================
# 2) 计算口径
# ============================================================
def resolution_due(t):
    return d(t['created']) + timedelta(days=RESOLUTION_DAYS[t['pri']])


def claim_due(t):
    return add_workdays(d(t['created']), CLAIM_WORKDAYS[t['pri']])


def latest_submit(t):
    return d(t['submits'][-1]) if t['submits'] else None


def acceptance_due(t):
    ls = latest_submit(t)
    return add_workdays(ls, ACCEPT_WORKDAYS[t['pri']]) if ls else None


def recurrence_due(t):
    # 复发处置SLA按自然日计（CLZ-03），与验收时限的工作日口径不同。
    return d(t['reopen']) + timedelta(days=RECURRENCE_DAYS[t['pri']]) if t['reopen'] else None


def control_deadline(t):
    """当前状态控制截止日。待验收取关闭SLA与验收SLA较早者。"""
    if t['status'] == '已关闭':
        return None
    if t['status'] == '待认领':
        return claim_due(t)
    if t['status'] == '处理中':
        return resolution_due(t)
    if t['status'] == '待验收':
        return min(resolution_due(t), acceptance_due(t))
    if t['status'] == '复发重开':
        return recurrence_due(t)
    raise ValueError(t['status'])


def signed_overdue_days(t):
    cd = control_deadline(t)
    return None if cd is None else (BASE - cd).days


def return_count(t):
    return len(t['returns'])


def acceptance_overdue_days(t):
    """仅当前待验收工单计算验收SLA逾期；未逾期为负数。"""
    if t['status'] != '待验收':
        return None
    return (BASE - acceptance_due(t)).days


def resolution_breach_days(t):
    """活跃处理中/待验收工单的关闭SLA逾期；负数为剩余。"""
    if t['status'] not in ('处理中', '待验收'):
        return None
    return (BASE - resolution_due(t)).days


def escalation(t):
    """CLZ-05 督办升级矩阵。"""
    if t['status'] == '已关闭':
        return '—', '已关闭工单不纳入督办，仅保留复核留痕'
    od = signed_overdue_days(t)
    rc = return_count(t)
    if od is not None and od > 0 and (t['pri'] == 'P0' or od >= 10 or t['status'] == '复发重开'):
        return 'A-红色', '当日升级数据治理负责人+业务负责人联合督办，24小时内提交纠偏方案，次日复核'
    if (t['status'] == '复发重开' or rc >= 2 or
            (t['pri'] == 'P1' and od is not None and od >= 5) or
            (t['pri'] == 'P2' and od is not None and od >= 10)):
        return 'B-橙色', '48小时内专项督办，数据治理办公室周会点名并冻结关闭申请'
    if ((od is not None and od > 0) or (od is not None and -od <= 3) or rc == 1):
        return 'C-黄色', '黄色预警，责任组长每日跟进并在台账登记倒计时'
    return 'D-蓝色', '常规跟踪，周报复核'


def closed_sla(t):
    """已关闭工单SLA结论。复发后再关闭需两次关闭均按期。"""
    if t['status'] != '已关闭':
        return None
    original_ok = d(t['first_close']) <= resolution_due(t)
    if t['reopen']:
        recur_ok = d(t['close']) <= recurrence_due(t)
        ok = original_ok and recur_ok
        detail = f"首次{'按期' if original_ok else '逾期'}；复发修复{'按期' if recur_ok else '逾期'}"
    else:
        ok = original_ok
        late = (d(t['close']) - resolution_due(t)).days
        detail = '按期关闭' if ok else f'逾期关闭{late}天'
    return ok, detail


def gap_text(label, gap):
    if gap > 0:
        return f'{label}逾期{gap}天'
    if gap < 0:
        return f'{label}剩余{-gap}天'
    return f'{label}今日到期'


def stage_breach(t):
    parts = []
    if t['status'] == '待认领':
        parts.append(gap_text('认领SLA', (BASE - claim_due(t)).days))
    if t['status'] in ('处理中', '待验收'):
        parts.append(gap_text('关闭SLA', resolution_breach_days(t)))
    if t['status'] == '待验收':
        parts.append(gap_text('验收SLA', acceptance_overdue_days(t)))
    if t['status'] == '复发重开':
        parts.append(gap_text('复发处置SLA', (BASE - recurrence_due(t)).days))
    return '；'.join(parts)


def acceptance_conclusion(t):
    rc = return_count(t)
    if t['status'] == '已关闭':
        base_txt = '验收通过后关闭'
        if rc:
            base_txt += f'（曾退回{rc}次）'
        ok, detail = closed_sla(t)
        return base_txt + f'；{detail}'
    if t['status'] == '待验收':
        return f'已退回{rc}次，复审中' if rc else '首次验收中'
    if t['status'] == '复发重开':
        return '原关闭结论失效，复发根因复核中，需重新验收'
    if t['status'] == '处理中' and rc:
        return f'验收退回{rc}次后返工中'
    return '—'


def build_events():
    events = []
    for t in TICKETS:
        tid = t['id']
        events.append(dict(ticket=tid, date=t['created'], old='登记', new='待认领',
                           actor='质量告警/业务登记', note=t['source'] + '登记入季度台账'))
        if t['claimed']:
            events.append(dict(ticket=tid, date=t['claimed'], old='待认领', new='处理中',
                               actor=t['owner'], note='责任人认领并确认影响范围'))
        for i, sub in enumerate(t['submits']):
            events.append(dict(ticket=tid, date=sub, old='处理中', new='待验收',
                               actor=t['owner'], note='提交修复证据与验收申请'))
            if i < len(t['returns']):
                rdate, reason, missing = t['returns'][i]
                events.append(dict(ticket=tid, date=rdate, old='待验收', new='处理中',
                                   actor=t['acceptor'], note='验收退回：' + reason))
        if t['first_close']:
            events.append(dict(ticket=tid, date=t['first_close'], old='待验收', new='已关闭',
                               actor=t['acceptor'], note='验收通过，首次关闭'))
        if t['reopen']:
            events.append(dict(ticket=tid, date=t['reopen'], old='已关闭', new='复发重开',
                               actor='质量规则告警', note='同根因签名复发，原关闭结论失效'))
        if t['rework_start']:
            events.append(dict(ticket=tid, date=t['rework_start'], old='复发重开', new='处理中',
                               actor=t['owner'], note='复发根因复核完成，进入二次修复'))
        if t['rework_submit']:
            events.append(dict(ticket=tid, date=t['rework_submit'], old='处理中', new='待验收',
                               actor=t['owner'], note='复发修复证据提交验收'))
        if t['reopen'] and t['close']:
            events.append(dict(ticket=tid, date=t['close'], old='待验收', new='已关闭',
                               actor=t['acceptor'], note='复发修复验收通过，二次关闭'))
    # sorted 是稳定排序：只按工单排序，保留每张工单内部的事件追加顺序。
    # 创建日与认领日常常相同，不能把状态名称当作排序键。
    return sorted(events, key=lambda x: x['ticket'])


EVENTS = build_events()
VALID_TRANSITIONS = {
    ('登记', '待认领'), ('待认领', '处理中'), ('处理中', '待验收'), ('待验收', '处理中'),
    ('待验收', '已关闭'), ('已关闭', '复发重开'), ('复发重开', '处理中')
}
INVALID_EVENTS = [e for e in EVENTS if (e['old'], e['new']) not in VALID_TRANSITIONS]

EVAL = {}
for t in TICKETS:
    lvl, action = escalation(t)
    cd = control_deadline(t)
    sla = closed_sla(t)
    EVAL[t['id']] = dict(
        resolution_due=resolution_due(t), claim_due=claim_due(t),
        acceptance_due=acceptance_due(t), recurrence_due=recurrence_due(t),
        control_deadline=cd, overdue_days=signed_overdue_days(t),
        is_overdue=(signed_overdue_days(t) is not None and signed_overdue_days(t) > 0),
        escalation=lvl, action=action, stage_breach=stage_breach(t),
        acceptance=acceptance_conclusion(t), sla_ok=(sla[0] if sla else None),
        sla_detail=(sla[1] if sla else '—'),
    )


def transition_path(tid):
    evs = [e for e in EVENTS if e['ticket'] == tid]
    seq = []
    for e in evs:
        if not seq or seq[-1] != e['new']:
            seq.append(e['new'])
    return ' → '.join(seq)


def recurrence_cases():
    return [t for t in TICKETS if t['reopen_count'] > 0]


def ever_closed_count():
    return sum(1 for t in TICKETS if t['first_close'])


def status_counter():
    return dict(Counter(t['status'] for t in TICKETS))


def priority_counter():
    return dict(Counter(t['pri'] for t in TICKETS))


def domain_counter():
    return dict(Counter(t['domain'] for t in TICKETS))


def rootcause_counter():
    return dict(Counter(t['root'] for t in TICKETS))


def supervision_counter():
    return dict(Counter(EVAL[t['id']]['escalation'] for t in TICKETS))


# ============================================================
# 3) 附件生成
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
    # ---------- 附件01 工单季度台账 ----------
    wb = Workbook()
    wb.remove(wb.active)
    rows = [[t['id'], t['title'], t['domain'], t['system'], t['pri'], t['source'],
             t['created'], t['status'], t['owner'], t['steward'], t['acceptor'],
             t['root'], t['impact'], t['scope'], t['fix']] for t in TICKETS]
    write_table(wb, '工单总清单', '2026Q1数据问题工单季度台账·总清单（24张）',
                ['工单号', '问题标题', '数据域', '来源系统/链路', '优先级', '发现来源',
                 '创建日期', '当前状态', '责任组', '数据管家', '验收人', '根因分类',
                 '影响量化', '影响范围', '修复方案摘要'],
                rows, [13, 34, 12, 20, 8, 12, 12, 10, 14, 18, 18, 18, 34, 44, 52])
    dict_rows = [
        ['订单交易', 'OMS、Amazon SP-API、退款/风控/订单事实', '订单状态、售后、风控、订单事实准确性'],
        ['库存履约', 'WMS、ERP在途、EDI、分仓库存快照', '库存准确性、在途一致性、补货建议'],
        ['商品主数据', 'MDM、类目中心、渠道商品别名', '商品档唯一性、计量/类目/条码一致'],
        ['财务结算', 'ERP结算、发票、汇率、平台账单', '结算金额、税额、汇率口径与凭证一致'],
        ['会员客户', 'CRM、CDP、Shopify授权', '会员合并、标签、授权与合规状态'],
        ['营销投放', '广告API、达人平台、BI投放报表', '花费、消耗、ROI归因与日报完整'],
    ]
    write_table(wb, '数据域与系统字典', '数据域与系统链路字典',
                ['数据域', '覆盖系统/链路', '治理关注点'], dict_rows, [14, 42, 58])
    write_table(wb, '字段口径说明', '工单台账字段口径',
                ['字段', '口径'], [
                    ['工单号', 'DQ-年份-序号，公司级唯一，季度内不得复用'],
                    ['优先级', 'P0=核心链路/资损/合规高风险；P1=经营决策或跨域高影响；P2=局部影响'],
                    ['当前状态', '五态之一：待认领/处理中/待验收/已关闭/复发重开（CLZ-02）'],
                    ['根因分类', '验收时确认的七大类根因之一，不以表面症状代替根因（CLZ-08）'],
                    ['影响量化', '工单登记时锁定的量化影响，作为验收证据之一'],
                    ['责任组/数据管家/验收人', '责任组执行修复，数据管家复核证据，验收人批准关闭'],
                ], [22, 96])
    wb.save(os.path.join(ATT, '附件01_数据问题工单季度台账.xlsx'))

    # ---------- 附件02 状态流转与SLA记录 ----------
    wb = Workbook()
    wb.remove(wb.active)
    ev_rows = [[e['ticket'], TMAP[e['ticket']]['title'], e['date'], e['old'], e['new'],
                e['actor'], e['note']] for e in EVENTS]
    write_table(wb, '状态流转流水', f'状态流转流水（{len(EVENTS)}条，基准日{BASE_STR}）',
                ['工单号', '问题标题', '变更日期', '原状态', '新状态', '操作方', '变更说明'],
                ev_rows, [13, 34, 12, 10, 10, 18, 58])
    node_rows = []
    for t in TICKETS:
        e = EVAL[t['id']]
        node_rows.append([t['id'], t['title'], t['pri'], t['created'], iso(e['claim_due']),
                          t['claimed'] or '未认领', iso(e['resolution_due']),
                          iso(latest_submit(t)), iso(e['acceptance_due']), t['first_close'] or '—',
                          t['reopen'] or '—', t['close'] or '—', t['status'],
                          iso(e['control_deadline']),
                          e['overdue_days'] if e['overdue_days'] is not None else '—'])
    write_table(wb, '节点日期台账', 'SLA节点日期台账（当前控制截止日测算输入）',
                ['工单号', '问题标题', '优先级', '创建日期', '认领截止日', '实际认领日',
                 '关闭SLA截止日', '最近提交验收日', '验收截止日', '首次关闭日', '复发重开日',
                 '最终关闭日', '当前状态', '当前控制截止日', '逾期(+)/剩余(-)天数'],
                node_rows, [13, 34, 8, 12, 12, 12, 14, 14, 14, 12, 12, 12, 10, 14, 16])
    write_table(wb, 'SLA参数表', 'SLA参数与状态控制口径（CLZ-03/04）',
                ['优先级', '认领时限(工作日)', '关闭SLA(自然日)', '验收时限(工作日)', '复发处置SLA(自然日)'],
                [[p, CLAIM_WORKDAYS[p], RESOLUTION_DAYS[p], ACCEPT_WORKDAYS[p], RECURRENCE_DAYS[p]]
                 for p in ['P0', 'P1', 'P2']],
                [10, 18, 18, 18, 20])
    write_table(wb, '口径说明', '状态机合法迁移与SLA口径',
                ['项目', '口径'], [
                    ['合法迁移', '登记→待认领→处理中→待验收→已关闭；待验收可退回处理中；已关闭可因同根因复发进入复发重开；复发重开可再入处理中'],
                    ['当前控制截止日', '待认领=认领截止；处理中=关闭SLA截止；待验收=关闭SLA截止与验收截止较早者；复发重开=复发处置截止；已关闭不判'],
                    ['逾期天数', '基准日2026-03-31-当前控制截止日，自然日；正数逾期，负数剩余'],
                    ['工作日', '周一~周五，不额外扣除节假日；验收时限从提交次日计'],
                    ['流转校验', f'附件流水共{len(EVENTS)}条，非法迁移{len(INVALID_EVENTS)}条'],
                ], [24, 108])
    wb.save(os.path.join(ATT, '附件02_状态流转与SLA记录.xlsx'))

    # ---------- 附件03 督办升级与验收记录 ----------
    wb = Workbook()
    wb.remove(wb.active)
    review_rows = []
    for t in TICKETS:
        for i, sub in enumerate(t['submits']):
            if i < len(t['returns']):
                rdate, reason, missing = t['returns'][i]
                result = '退回'
                decision_date = rdate
                note = reason + '；缺失证据：' + missing
            elif t['close'] and i == len(t['submits']) - 1 and not t['reopen']:
                result = '通过'
                decision_date = t['close']
                note = '修复证据、影响复算与防复发校验齐全'
            elif t['first_close'] and i == len(t['submits']) - 1:
                result = '通过'
                decision_date = t['first_close']
                note = '首次验收通过；后续复发情况另见复发判例'
            elif t['status'] == '待验收' and i == len(t['submits']) - 1:
                result = '验收中'
                decision_date = '—'
                note = '验收人复核中'
            else:
                result = '通过'
                decision_date = t['close'] or '—'
                note = '验收通过'
            review_rows.append([t['id'], t['title'], t['pri'], i + 1, sub, result,
                                decision_date, t['acceptor'], note, t['status']])
        if t['rework_submit']:
            review_rows.append([t['id'], t['title'], t['pri'], len(t['submits']) + 1,
                                t['rework_submit'], '通过' if t['close'] else '验收中',
                                t['close'] or '—', t['acceptor'],
                                '复发修复证据提交；二次验收覆盖同签名防复发校验', t['status']])
    write_table(wb, '验收审查记录', '验收提交、退回与通过记录',
                ['工单号', '问题标题', '优先级', '提交轮次', '提交日期', '验收结论',
                 '结论日期', '验收人', '验收说明/退回原因', '当前状态'],
                review_rows, [13, 34, 8, 10, 12, 10, 12, 18, 72, 10])
    active_rows = []
    for t in TICKETS:
        if t['status'] == '已关闭':
            continue
        e = EVAL[t['id']]
        active_rows.append([t['id'], t['title'], t['pri'], t['status'], iso(e['control_deadline']),
                            e['overdue_days'], e['stage_breach'], e['escalation'], e['action'],
                            t['owner'], t['steward'], return_count(t)])
    write_table(wb, '督办动作台账', '未关闭工单督办动作台账（输入明细）',
                ['工单号', '问题标题', '优先级', '当前状态', '控制截止日', '逾期(+)/剩余(-)',
                 'SLA位置', '督办等级', '督办动作', '责任组', '数据管家', '累计退回次数'],
                active_rows, [13, 34, 8, 10, 13, 14, 42, 10, 64, 14, 18, 12])
    write_table(wb, '督办升级矩阵', 'SLA督办升级矩阵（CLZ-05）',
                ['等级', '触发条件', '动作要求', '升级对象'], [
                    ['A-红色', 'P0逾期≥1天；或任意工单逾期≥10天；或复发重开已逾期', '当日联合督办，24小时内提交纠偏方案，次日复核', '数据治理负责人+业务负责人'],
                    ['B-橙色', '复发重开未逾期；或验收退回≥2次；或P1逾期≥5天；或P2逾期≥10天', '48小时内专项督办，周会点名，冻结关闭申请', '数据治理办公室'],
                    ['C-黄色', '其他逾期；或距当前控制截止≤3天；或验收退回1次', '黄色预警，责任组长每日跟进并登记倒计时', '责任组长/数据管家'],
                    ['D-蓝色', '未触发以上条件的未关闭工单', '常规跟踪，周报复核', '数据管家'],
                    ['—', '已关闭', '不纳入督办，仅保留复核留痕', '—'],
                ], [10, 66, 54, 28])
    wb.save(os.path.join(ATT, '附件03_督办升级与验收记录.xlsx'))

    # ---------- 附件04 复发判例与根因证据 ----------
    wb = Workbook()
    wb.remove(wb.active)
    rec_rows = []
    for t in recurrence_cases():
        rec_rows.append([t['id'], t['title'], t['pri'], t['root'], t['first_close'], t['reopen'],
                         t['close'] or '未关闭', t['status'], t['signature'], t['recurrence_cause'],
                         t['evidence']])
    write_table(wb, '复发判例明细', '复发重开判例明细（同根因签名复发）',
                ['工单号', '问题标题', '优先级', '根因分类', '首次关闭日', '复发重开日',
                 '最终关闭日', '当前状态', '签名一致率', '复发原因判例', '证据摘要'],
                rec_rows, [13, 34, 8, 18, 12, 12, 12, 10, 12, 70, 58])
    root_rows = [[t['id'], t['title'], t['domain'], t['system'], t['pri'], t['root'],
                  t['evidence'], t['affected'], t['status']] for t in TICKETS]
    write_table(wb, '根因证据登记', '24张工单根因证据登记',
                ['工单号', '问题标题', '数据域', '来源系统/链路', '优先级', '根因分类',
                 '证据摘要', '影响量(原始计数)', '当前状态'],
                root_rows, [13, 34, 12, 20, 8, 18, 72, 14, 10])
    write_table(wb, '根因分类字典', '根因分类字典（CLZ-08）',
                ['根因分类', '定义', '典型证据'], [
                    ['源系统字段变更', '上游schema、枚举、字段含义或版本变更未被下游适配', '接口变更通知、schema diff、空值率突变'],
                    ['接口/调度作业失败', '接口重试、调度依赖、幂等键、并发写入等执行链路失败', '作业日志、重放记录、重复键审计'],
                    ['口径规则缺失/冲突', '业务口径未定义、口径冲突或公式时点不一致', '口径矩阵、公式版本、三向核对差异'],
                    ['主数据重复/错码', '商品、税率、类目、条码等主数据重复或编码错误', '主档版本、错码清单、重复合并审计'],
                    ['权限/配置错误', '可见性、写权限、过滤配置或审批配置错误', '权限审计日志、配置版本、越权样本'],
                    ['手工录入/补数错误', '人工补录漏填、错填、小数位或版本错误', '补录台账、版本记录、双人复核缺口'],
                    ['第三方返回延迟/限流', '外部API分页、限流、延迟或返回窗口导致数据缺口', 'HTTP日志、429/延迟记录、补跑批次'],
                ], [20, 70, 58])
    write_table(wb, '复发判定口径', '复发判定口径（CLZ-07）',
                ['判定项', '规则'], [
                    ['同根因签名', '同一工单关闭后，相同根因分类+相同链路+相似异常指纹再次触发，签名一致率≥0.90判定复发'],
                    ['关闭结论失效', '复发重开后原关闭结论失效，必须重新提交证据并验收'],
                    ['复发处置SLA', 'P0=3个自然日、P1=5个自然日、P2=7个自然日，从复发重开日起算'],
                    ['判例留痕', '首次关闭日、复发日、签名一致率、复发原因、二次修复证据必须入台账'],
                ], [20, 108])
    wb.save(os.path.join(ATT, '附件04_复发判例与根因证据.xlsx'))

    # ---------- 附件05 关闭跟踪规则与口径标准 ----------
    wb = Workbook()
    wb.remove(wb.active)
    rules = [
        ['CLZ-01', '跟踪范围', '2026Q1在册数据问题工单24张；跟踪基准日2026-03-31；只统计本季度台账内工单，不含专项项目任务。', '工单号、状态、优先级、日期、根因均以附件01/02为准'],
        ['CLZ-02', '状态机', '待认领→处理中→待验收→已关闭；待验收可退回处理中；已关闭可因同根因复发进入复发重开；复发重开可再入处理中。', '逾期不是状态，只是SLA派生标记'],
        ['CLZ-03', 'SLA参数', '关闭SLA：P0=7自然日、P1=15自然日、P2=30自然日；认领时限：P0/P1=1工作日、P2=2工作日；验收时限：P0=2/P1=3/P2=5工作日；复发处置：P0=3/P1=5/P2=7自然日。', '自然日不扣周末；工作日周一~周五'],
        ['CLZ-04', '当前控制截止日', '待认领取认领截止；处理中取关闭SLA截止；待验收取关闭SLA截止与验收截止较早者；复发重开取复发处置截止；已关闭不判逾期。逾期天数=基准日-控制截止日。', '正数=逾期，负数=剩余'],
        ['CLZ-05', '督办升级', 'P0逾期或任意逾期≥10天或复发逾期→A；复发未逾期/退回≥2次/P1逾期≥5天/P2逾期≥10天→B；其他逾期/距截止≤3天/退回1次→C；其余未关闭→D。', '等级决定动作，不得只看优先级'],
        ['CLZ-06', '验收与退回', '关闭前必须提交修复证据、影响复算、根因说明、防复发校验；任一缺失即退回。退回次数按验收退回事件计数。', '退回后重新进入处理中，重新提交验收'],
        ['CLZ-07', '复发判定', '同一工单关闭后同根因签名再次触发且签名一致率≥0.90，判复发重开；原关闭结论失效。复发后再关闭须同时复核首次关闭SLA与复发处置SLA。', '签名一致率与证据入附件04'],
        ['CLZ-08', '根因分类', '根因只使用七类：源系统字段变更/接口或调度失败/口径缺失冲突/主数据重复错码/权限配置错误/手工补数错误/第三方延迟限流。', '不得用“系统问题”“数据错误”等泛化标签'],
        ['CLZ-09', 'SLA达成率', '仅对已关闭工单统计。未复发工单：关闭日≤关闭SLA截止；复发再关闭工单：首次关闭与复发修复关闭均按期才算达成。SLA达成率=达成工单数/已关闭工单数。', '活跃工单不计入分母'],
        ['CLZ-10', '可审计性', '交付物所有状态分布、逾期天数、督办分布、验收退回、复发判例、根因统计必须能回到附件01~05复算；关键统计使用真实Excel公式并保留缓存值。', '禁止无来源数字'],
    ]
    write_table(wb, '关闭跟踪规则', '数据问题关闭跟踪规则CLZ-01~10',
                ['规则编号', '规则名称', '规则正文', '执行说明'], rules,
                [12, 18, 110, 44])
    write_table(wb, '状态机迁移表', '状态机合法迁移表（CLZ-02）',
                ['原状态', '新状态', '触发动作', '是否验收相关'], [
                    ['登记', '待认领', '工单创建并入季度台账', '否'],
                    ['待认领', '处理中', '责任组认领并确认影响范围', '否'],
                    ['处理中', '待验收', '提交修复证据与验收申请', '是'],
                    ['待验收', '处理中', '验收退回，证据或修复范围不足', '是'],
                    ['待验收', '已关闭', '验收通过并归档', '是'],
                    ['已关闭', '复发重开', '同根因签名复发，原关闭结论失效', '是'],
                    ['复发重开', '处理中', '复发根因确认，进入二次修复', '是'],
                ], [12, 12, 64, 14])
    write_table(wb, '留痕字段字典', '关闭跟踪留痕字段字典',
                ['字段组', '必填字段', '审计用途'], [
                    ['工单身份', '工单号/标题/数据域/系统链路/优先级/发现来源', '定位范围与责任边界'],
                    ['状态流转', '状态/流转日期/操作方/退回原因/复发原因', '核对状态机与验收链'],
                    ['SLA', '创建/认领/提交/关闭/复发日期、控制截止日、逾期天数、督办等级', '复算SLA与督办升级'],
                    ['验收证据', '修复证据/影响复算/根因说明/防复发校验/验收结论', '判定能否关闭'],
                    ['根因与复发', '根因分类/证据摘要/签名一致率/复发处置结果', '根因统计与复发判例'],
                ], [18, 70, 52])
    wb.save(os.path.join(ATT, '附件05_关闭跟踪规则与口径标准.xlsx'))


# ============================================================
# 4) 交付物生成（真实公式 + OOXML 缓存值）
# ============================================================
FORMULA_CACHE = {}


def put(ws, r, c, v, fmt=None):
    cell = ws.cell(row=r, column=c)
    if isinstance(v, tuple) and isinstance(v[0], str) and v[0].startswith('='):
        cell.value = v[0]
        FORMULA_CACHE.setdefault(ws.title, {})[f'{get_column_letter(c)}{r}'] = v[1]
    else:
        cell.value = v
    if fmt:
        cell.number_format = fmt


def put_row(ws, r, vals, fmts=None):
    for i, v in enumerate(vals, 1):
        put(ws, r, i, v, (fmts or {}).get(i))


def write_formula_note(ws, row, ncol):
    ws.cell(row=row, column=1, value='公式说明').font = SECT_FONT
    ws.cell(row=row, column=2, value='带公式单元格均由gen_data.py写入OOXML缓存值，可用Excel或openpyxl data_only回读复核。')
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=ncol)


def generate_deliverable():
    global FORMULA_CACHE
    FORMULA_CACHE = {}
    wb = Workbook()
    wb.remove(wb.active)

    # ---------- Sheet1 工单关闭总览 ----------
    ws = wb.create_sheet('工单关闭总览')
    write_title(ws, f'{BRAND} 2026Q1数据问题工单关闭跟踪总览（24张·基准日{BASE_STR}）', 17)
    headers = ['工单号', '问题标题', '数据域', '来源系统/链路', '优先级', '当前状态',
               '创建日期', '当前控制截止日', '逾期(+)/剩余(-)天数', '是否逾期', '督办等级',
               'SLA结论', '复发次数', '退回次数', '根因分类', '验收/处置结论', '责任组']
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for i, t in enumerate(TICKETS, 3):
        e = EVAL[t['id']]
        cd = e['control_deadline']
        od = e['overdue_days']
        overdue_formula = (f'=DATE(2026,3,31)-H{i}', od) if cd else '—'
        put_row(ws, i, [
            t['id'], t['title'], t['domain'], t['system'], t['pri'], t['status'],
            d(t['created']), cd if cd else '—', overdue_formula,
            '是' if e['is_overdue'] else '否', e['escalation'],
            e['sla_detail'] if t['status'] == '已关闭' else '—',
            t['reopen_count'], return_count(t), t['root'], e['acceptance'], t['owner']
        ], {7: 'yyyy-mm-dd', 8: 'yyyy-mm-dd', 9: '0'})
    autowidth(ws, [13, 34, 12, 20, 8, 10, 12, 14, 16, 10, 10, 22, 10, 10, 18, 46, 14])
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    stats_start = 28
    ws.cell(row=stats_start, column=1, value='状态分布统计（真实公式）').font = SECT_FONT
    for j, st in enumerate(['已关闭', '处理中', '待验收', '待认领', '复发重开'], stats_start + 1):
        cnt = sum(1 for t in TICKETS if t['status'] == st)
        put_row(ws, j, [st, (f'=COUNTIF(F3:F26,"{st}")', cnt)], {2: '0'})
    put_row(ws, stats_start + 6, ['活跃逾期工单数', ('=COUNTIF(J3:J26,"是")',
            sum(1 for t in TICKETS if EVAL[t['id']]['is_overdue']))], {2: '0'})
    write_formula_note(ws, stats_start + 8, len(headers))

    # ---------- Sheet2 状态机流转核对 ----------
    ws2 = wb.create_sheet('状态机流转核对')
    write_title(ws2, '状态机流转路径核对（合法迁移零异常）', 8)
    h2 = ['工单号', '当前状态', '状态流转路径', '流转事件数', '非法迁移数',
          '验收退回次数', '是否经历复发', '核对结论']
    ws2.append(h2)
    style_header(ws2, 2, len(h2))
    for i, t in enumerate(TICKETS, 3):
        evs = [e for e in EVENTS if e['ticket'] == t['id']]
        invalid = sum(1 for e in evs if (e['old'], e['new']) not in VALID_TRANSITIONS)
        put_row(ws2, i, [t['id'], t['status'], transition_path(t['id']), len(evs), invalid,
                         return_count(t), '是' if t['reopen_count'] else '否',
                         '合法' if invalid == 0 else '存在非法迁移'])
    last2 = len(TICKETS) + 2
    put_row(ws2, last2 + 2, ['流转事件总数', (f'=SUM(D3:D{last2})', len(EVENTS)),
                             '非法迁移总数', (f'=SUM(E3:E{last2})', len(INVALID_EVENTS))], {2: '0', 4: '0'})
    put_row(ws2, last2 + 3, ['经历复发工单数', (f'=COUNTIF(G3:G{last2},"是")', len(recurrence_cases())),
                             '含退回工单数', (f'=COUNTIF(F3:F{last2},">0")', sum(1 for t in TICKETS if return_count(t)))], {2: '0', 4: '0'})
    autowidth(ws2, [13, 10, 78, 12, 12, 12, 12, 14])
    wrap_all(ws2, min_row=2)
    ws2.freeze_panes = 'A3'

    # ---------- Sheet3 SLA督办升级清单 ----------
    ws3 = wb.create_sheet('SLA督办升级清单')
    active = [t for t in TICKETS if t['status'] != '已关闭']
    write_title(ws3, f'SLA督办升级清单（未关闭{len(active)}张）', 11)
    h3 = ['工单号', '问题标题', '优先级', '当前状态', '当前控制截止日',
          '逾期(+)/剩余(-)天数(公式)', 'SLA位置', '督办等级', '督办动作', '责任组', '下一检查点']
    ws3.append(h3)
    style_header(ws3, 2, len(h3))
    for i, t in enumerate(active, 3):
        e = EVAL[t['id']]
        next_cp = '2026-04-01 10:00' if e['escalation'] == 'A-红色' else (
            '2026-04-02 周督办会' if e['escalation'] == 'B-橙色' else (
                '每日站会' if e['escalation'] == 'C-黄色' else '下周例行复核'))
        put_row(ws3, i, [t['id'], t['title'], t['pri'], t['status'], e['control_deadline'],
                         (f'=DATE(2026,3,31)-E{i}', e['overdue_days']), e['stage_breach'],
                         e['escalation'], e['action'], t['owner'], next_cp],
                {5: 'yyyy-mm-dd', 6: '0'})
    a0, a1 = 3, len(active) + 2
    srow = len(active) + 5
    ws3.cell(row=srow, column=1, value='督办等级分布（真实公式）').font = SECT_FONT
    for rr, lvl in enumerate(['A-红色', 'B-橙色', 'C-黄色', 'D-蓝色'], srow + 1):
        cnt = sum(1 for t in active if EVAL[t['id']]['escalation'] == lvl)
        put_row(ws3, rr, [lvl, (f'=COUNTIF(H{a0}:H{a1},"{lvl}")', cnt)], {2: '0'})
    autowidth(ws3, [13, 34, 8, 10, 14, 20, 48, 10, 66, 14, 18])
    wrap_all(ws3, min_row=2)
    ws3.freeze_panes = 'A3'

    # ---------- Sheet4 验收退回明细 ----------
    ws4 = wb.create_sheet('验收退回明细')
    write_title(ws4, '验收退回明细与复审要求', 10)
    h4 = ['工单号', '优先级', '退回轮次', '提交日期', '退回日期', '退回原因',
          '缺失证据', '当前状态', '复审要求', '关闭影响']
    ws4.append(h4)
    style_header(ws4, 2, len(h4))
    ret_rows = []
    for t in TICKETS:
        for i, (rdate, reason, missing) in enumerate(t['returns']):
            sub_date = t['submits'][i] if i < len(t['submits']) else t['submits'][-1]
            ret_rows.append((t, i + 1, sub_date, rdate, reason, missing))
    ret_rows.sort(key=lambda x: (x[3], x[0]['id']))
    for i, (t, seq, sub_date, rdate, reason, missing) in enumerate(ret_rows, 3):
        close_impact = '已影响首次按期关闭' if t['id'] in ('DQ-2026-003', 'DQ-2026-012') else '关闭前必须补齐证据'
        put_row(ws4, i, [t['id'], t['pri'], seq, sub_date, rdate, reason, missing,
                         t['status'], '补齐证据后由原验收人复审；复发风险工单追加防复发校验', close_impact])
    rend = len(ret_rows) + 2
    put_row(ws4, rend + 2, ['退回事件总数', (f'=COUNTA(A3:A{rend})', len(ret_rows)),
                            '涉及工单数', sum(1 for t in TICKETS if return_count(t))], {2: '0', 4: '0'})
    write_formula_note(ws4, rend + 4, len(h4))
    autowidth(ws4, [13, 8, 10, 12, 12, 48, 48, 10, 54, 28])
    wrap_all(ws4, min_row=2)
    ws4.freeze_panes = 'A3'

    # ---------- Sheet5 复发重开判例 ----------
    ws5 = wb.create_sheet('复发重开判例')
    recs = recurrence_cases()
    write_title(ws5, '复发重开判例（同根因签名一致率≥0.90）', 11)
    h5 = ['工单号', '根因分类', '首次关闭日', '复发重开日', '最终关闭日', '当前状态',
          '签名一致率', '复发原因判例', '复发处置SLA截止', '当前逾期(+)/剩余(-)', '治理动作']
    ws5.append(h5)
    style_header(ws5, 2, len(h5))
    for i, t in enumerate(recs, 3):
        e = EVAL[t['id']]
        rd = recurrence_due(t)
        gap = (BASE - rd).days if t['status'] == '复发重开' else (d(t['close']) - rd).days
        action = ('二次关闭已完成，保留90天同签名监控' if t['status'] == '已关闭'
                  else '原关闭结论失效，冻结关闭申请并执行根因复核')
        put_row(ws5, i, [t['id'], t['root'], d(t['first_close']), d(t['reopen']),
                         d(t['close']) if t['close'] else '未关闭', t['status'], t['signature'],
                         t['recurrence_cause'], rd, gap, action],
                {3: 'yyyy-mm-dd', 4: 'yyyy-mm-dd', 5: 'yyyy-mm-dd', 7: '0.00', 9: 'yyyy-mm-dd', 10: '0'})
    rec_end = len(recs) + 2
    current_reopened = sum(1 for t in TICKETS if t['status'] == '复发重开')
    reclosed = len(recs) - current_reopened
    put_row(ws5, rec_end + 2, ['复发判例工单数', (f'=COUNTA(A3:A{rec_end})', len(recs)),
                               '当前复发重开', (f'=COUNTIF(F3:F{rec_end},"复发重开")', current_reopened),
                               '复发后再关闭', reclosed], {2: '0', 4: '0', 6: '0'})
    rate = len(recs) / ever_closed_count()
    put_row(ws5, rec_end + 3, ['复发率（按曾关闭工单）',
                               (f'=COUNTA(A3:A{rec_end})/(COUNTIF(\'工单关闭总览\'!F3:F26,"已关闭")+COUNTIF(\'工单关闭总览\'!F3:F26,"复发重开"))', rate),
                               '曾关闭工单数', ever_closed_count()], {2: '0.0%', 4: '0'})
    autowidth(ws5, [13, 18, 12, 12, 12, 10, 12, 72, 14, 16, 48])
    wrap_all(ws5, min_row=2)
    ws5.freeze_panes = 'A3'

    # ---------- Sheet6 根因分类统计 ----------
    ws6 = wb.create_sheet('根因分类统计')
    write_title(ws6, '根因分类统计与关闭风险透视', 9)
    h6 = ['根因分类', '工单数', '已关闭', '未关闭', '复发判例数', '当前关闭率',
          '活跃逾期数', '治理解读', '代表工单']
    ws6.append(h6)
    style_header(ws6, 2, len(h6))
    root_notes = {
        '源系统字段变更': '变更治理不足，复发占比高，应建立schema契约测试',
        '接口/调度作业失败': '执行链路脆弱，P0库存链路积压，应补幂等与并发锁',
        '口径规则缺失/冲突': '财务与指标口径待验收集中，关闭前必须完成凭证级复核',
        '主数据重复/错码': '关闭率中等，合并后防回流校验有效但仍需类目审批',
        '权限/配置错误': '本季全部关闭，后续转入季度权限复核',
        '手工录入/补数错误': '两张均未认领，暴露补录双人复核缺口',
        '第三方返回延迟/限流': '本季全部关闭，需保留补偿窗口监控',
    }
    for i, rc in enumerate(ROOTCAUSES, 3):
        subset = [t for t in TICKETS if t['root'] == rc]
        total = len(subset)
        closed = sum(1 for t in subset if t['status'] == '已关闭')
        recn = sum(1 for t in subset if t['reopen_count'] > 0)
        active_overdue = sum(1 for t in subset if t['status'] != '已关闭' and EVAL[t['id']]['is_overdue'])
        reps = '、'.join(t['id'].replace('DQ-2026-', '') for t in subset[:4])
        put_row(ws6, i, [
            rc,
            (f'=COUNTIF(\'工单关闭总览\'!O3:O26,A{i})', total),
            (f'=COUNTIFS(\'工单关闭总览\'!O3:O26,A{i},\'工单关闭总览\'!F3:F26,"已关闭")', closed),
            (f'=B{i}-C{i}', total - closed),
            (f'=COUNTIFS(\'工单关闭总览\'!O3:O26,A{i},\'工单关闭总览\'!M3:M26,">0")', recn),
            (f'=C{i}/B{i}', closed / total),
            (f'=COUNTIFS(\'工单关闭总览\'!O3:O26,A{i},\'工单关闭总览\'!J3:J26,"是")', active_overdue),
            root_notes[rc], reps
        ], {2: '0', 3: '0', 4: '0', 5: '0', 6: '0.0%', 7: '0'})
    autowidth(ws6, [22, 10, 10, 10, 12, 12, 12, 68, 30])
    wrap_all(ws6, min_row=2)
    ws6.freeze_panes = 'A3'

    # ---------- Sheet7 执行摘要与核心指标 ----------
    ws0 = wb.create_sheet('执行摘要与核心指标', 0)
    write_title(ws0, f'{BRAND} 2026Q1数据问题工单季度关闭跟踪执行摘要（基准日{BASE_STR}）', 5)
    ws0.append(['指标', '数值', '公式/口径', '管理含义', '证据位置'])
    style_header(ws0, 2, 5)
    scount = status_counter()
    closed_n = scount.get('已关闭', 0)
    active_n = len(TICKETS) - closed_n
    overdue_active = sum(1 for t in TICKETS if EVAL[t['id']]['is_overdue'])
    sla_ok_n = sum(1 for t in TICKETS if t['status'] == '已关闭' and EVAL[t['id']]['sla_ok'])
    ret_event_n = len(ret_rows)
    rows0 = [
        ('工单总数', ('=COUNTA(\'工单关闭总览\'!A3:A26)', len(TICKETS)), '2026Q1在册工单', '全量季度台账', '附件01/交付物总览'),
        ('已关闭', ('=COUNTIF(\'工单关闭总览\'!F3:F26,"已关闭")', closed_n), '当前状态=已关闭', '关闭存量', '状态机核对'),
        ('未关闭活跃工单', (f'=B3-B4', active_n), '总数-已关闭', '仍需督办', 'SLA督办清单'),
        ('活跃逾期工单', ('=COUNTIF(\'工单关闭总览\'!J3:J26,"是")', overdue_active), '当前控制截止日已过', '督办重点', 'SLA督办清单'),
        ('SLA按期关闭率', ('=COUNTIF(\'工单关闭总览\'!L3:L26,"*按期*")/COUNTIF(\'工单关闭总览\'!F3:F26,"已关闭")', sla_ok_n / closed_n), '按期关闭数/已关闭数', '关闭质量', 'CLZ-09'),
        ('验收退回事件', ('=COUNTA(\'验收退回明细\'!A3:A9)', ret_event_n), '按退回事件计数', '验收证据质量', '验收退回明细'),
        ('复发判例工单数', ('=COUNTA(\'复发重开判例\'!A3:A7)', len(recs)), '同根因签名≥0.90', '关闭有效性风险', '复发重开判例'),
        ('当前复发重开', ('=COUNTIF(\'工单关闭总览\'!F3:F26,"复发重开")', scount.get('复发重开', 0)), '当前状态=复发重开', '原关闭结论失效', '状态机核对'),
        ('根因最高类工单数', ('=MAX(\'根因分类统计\'!B3:B9)', max(rootcause_counter().values())), '七大根因分类计数最大值', '根因治理焦点', '根因分类统计'),
    ]
    for i, row in enumerate(rows0, 3):
        put_row(ws0, i, list(row), {2: '0.0%' if '率' in row[0] else '0'})
    conclusion_row = len(rows0) + 5
    ws0.cell(row=conclusion_row, column=1, value='结论摘要').font = SECT_FONT
    conclusions = [
        f'状态分布：已关闭{closed_n}、处理中{scount.get("处理中", 0)}、待验收{scount.get("待验收", 0)}、待认领{scount.get("待认领", 0)}、复发重开{scount.get("复发重开", 0)}。',
        f'SLA：已关闭工单中{sla_ok_n}/{closed_n}按期，达成率{sla_ok_n / closed_n:.1%}；活跃逾期{overdue_active}张，其中A级红色督办{supervision_counter().get("A-红色", 0)}张。',
        f'验收：退回事件{ret_event_n}起，涉及{sum(1 for t in TICKETS if return_count(t))}张工单；DQ-2026-015已退回2次仍处复审。',
        f'复发：判例{len(recs)}张，当前复发重开{current_reopened}张，复发后再关闭{reclosed}张；复发率{rate:.1%}（按曾关闭工单）。',
        '根因：接口/调度作业失败5张最高；权限/配置错误与第三方延迟/限流已全部关闭；手工补数错误2张均未认领。',
    ]
    for idx, txt in enumerate(conclusions, conclusion_row + 1):
        ws0.cell(row=idx, column=1, value=f'结论{idx - conclusion_row}')
        ws0.cell(row=idx, column=2, value=txt)
        ws0.merge_cells(start_row=idx, start_column=2, end_row=idx, end_column=5)
    autowidth(ws0, [22, 14, 34, 32, 28])
    wrap_all(ws0, min_row=2)
    ws0.freeze_panes = 'A3'

    # ---------- Sheet8 口径说明与血缘 ----------
    ws7 = wb.create_sheet('口径说明与血缘')
    write_title(ws7, '口径说明、数据血缘与关键判例', 4)
    ws7.append(['项目', '口径/结论', '证据位置', '备注'])
    style_header(ws7, 2, 4)
    lineage_rows = [
        ['跟踪范围', '2026Q1在册数据问题工单24张；基准日2026-03-31；不纳入专项项目任务', '附件01/CLZ-01', '季度台账口径'],
        ['状态机', '待认领→处理中→待验收→已关闭；验收退回回处理中；已关闭可复发重开', '附件05 CLZ-02/状态机迁移表', f'非法迁移{len(INVALID_EVENTS)}条'],
        ['SLA', 'P0/P1/P2关闭SLA=7/15/30自然日；当前控制截止日按CLZ-04', '附件02节点日期+附件05 CLZ-03/04', '逾期为派生标记'],
        ['督办升级', 'A/B/C/D按CLZ-05矩阵判定；已关闭不督办', '附件03督办升级矩阵', '不只看优先级'],
        ['验收退回', '证据缺任一项即退回；退回事件按次计数', '附件03验收审查记录/CLZ-06', 'DQ-003/012曾退回且逾期关闭'],
        ['复发判例', '同根因签名一致率≥0.90；复发后原关闭结论失效', '附件04复发判例/CLZ-07', '复发率按曾关闭工单计'],
        ['根因统计', '只使用七类根因；根因以验收证据为准，不以症状代替', '附件04根因分类字典', '接口/调度失败5张最高'],
        ['SLA达成率', '已关闭工单中，首次关闭与复发修复（如有）均按期才计达成', '附件05 CLZ-09', '活跃工单不进分母'],
        ['数据血缘', '工单主数据←附件01；日期与流水←附件02；督办/验收←附件03；复发/根因←附件04；规则←附件05', '附件01~05', '全部数字可复算'],
    ]
    for r in lineage_rows:
        ws7.append(r)
    autowidth(ws7, [18, 86, 34, 34])
    wrap_all(ws7, min_row=2)

    # 让公式在Excel打开时可全量重算，同时保留OOXML缓存值。
    try:
        wb.calculation.fullCalcOnLoad = True
        wb.calculation.forceFullCalc = True
    except Exception:
        pass

    out = os.path.join(DEL, '2026Q1数据问题工单季度关闭跟踪台账.xlsx')
    wb.save(out)
    apply_cached_values_to_xlsx(out, FORMULA_CACHE)
    return out


def apply_cached_values_to_xlsx(xlsx_path, cache_by_sheet):
    ns = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    rel_ns = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    ET.register_namespace('', ns)
    with open(xlsx_path, 'rb') as f:
        raw = f.read()
    zin = zipfile.ZipFile(io.BytesIO(raw), 'r')
    wb_root = ET.fromstring(zin.read('xl/workbook.xml'))
    rels_root = ET.fromstring(zin.read('xl/_rels/workbook.xml.rels'))
    rid_to_target = {}
    for rel in rels_root:
        tgt = rel.attrib['Target'].lstrip('/')
        if not tgt.startswith('xl/'):
            tgt = 'xl/' + tgt
        rid_to_target[rel.attrib['Id']] = tgt
    target_to_sheet = {}
    for sh in wb_root.findall(f'.//{{{ns}}}sheet'):
        rid = sh.attrib[f'{{{rel_ns}}}id']
        target_to_sheet[rid_to_target[rid]] = sh.attrib['name']
    out_buf = io.BytesIO()
    with zipfile.ZipFile(out_buf, 'w', zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            sheet = target_to_sheet.get(item.filename)
            if sheet and sheet in cache_by_sheet:
                root = ET.fromstring(data)
                sheet_cache = cache_by_sheet[sheet]
                for c_el in root.findall(f'.//{{{ns}}}c'):
                    ref = c_el.attrib.get('r')
                    if ref not in sheet_cache:
                        continue
                    val = sheet_cache[ref]
                    v_el = c_el.find(f'{{{ns}}}v')
                    if v_el is None:
                        v_el = ET.SubElement(c_el, f'{{{ns}}}v')
                    if isinstance(val, bool):
                        c_el.attrib['t'] = 'b'
                        v_el.text = '1' if val else '0'
                    elif isinstance(val, (int, float)):
                        c_el.attrib.pop('t', None)
                        v_el.text = str(val)
                    else:
                        c_el.attrib['t'] = 'str'
                        v_el.text = str(val)
                data = ET.tostring(root, encoding='utf-8', xml_declaration=True)
            zout.writestr(item, data)
    zin.close()
    with open(xlsx_path, 'wb') as f:
        f.write(out_buf.getvalue())


def validate_cached_values(xlsx_path, cache_by_sheet):
    wbv = openpyxl.load_workbook(xlsx_path, data_only=True)
    errors = []
    checked = 0
    for sheet, cells in cache_by_sheet.items():
        ws = wbv[sheet]
        for ref, expected in cells.items():
            actual = ws[ref].value
            checked += 1
            if isinstance(expected, (int, float)) and not isinstance(expected, bool):
                if actual is None or abs(float(actual) - float(expected)) > 1e-9:
                    errors.append(f'{sheet}!{ref}: expected {expected}, got {actual}')
            elif str(actual) != str(expected):
                errors.append(f'{sheet}!{ref}: expected {expected}, got {actual}')
    return checked, errors


# ============================================================
# 5) stats.json
# ============================================================
def build_stats(deliverable_path, formula_checked, formula_errors):
    sc = status_counter()
    pc = priority_counter()
    dc = domain_counter()
    rc = rootcause_counter()
    sup = supervision_counter()
    closed = [t for t in TICKETS if t['status'] == '已关闭']
    sla_ok = [t['id'] for t in closed if EVAL[t['id']]['sla_ok']]
    active = [t for t in TICKETS if t['status'] != '已关闭']
    overdue = [t for t in active if EVAL[t['id']]['is_overdue']]
    ret_flat = []
    for t in TICKETS:
        for i, (rdate, reason, missing) in enumerate(t['returns'], 1):
            ret_flat.append(dict(ticket=t['id'], round=i, submit=t['submits'][i - 1],
                                 date=rdate, reason=reason, missing=missing))
    recs = recurrence_cases()
    claim_evaluated = [t for t in TICKETS if t['claimed']]
    claim_ok = [t['id'] for t in claim_evaluated if d(t['claimed']) <= claim_due(t)]
    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby 2026Q1数据问题工单季度关闭跟踪台账',
        brand=BRAND,
        company=COMPANY,
        base_date=BASE_STR,
        quarter=QUARTER,
        caliber='季度在册工单关闭跟踪口径；逾期为SLA派生标记，不是状态',
        rules=dict(
            resolution_days=RESOLUTION_DAYS, claim_workdays=CLAIM_WORKDAYS,
            accept_workdays=ACCEPT_WORKDAYS, recurrence_days=RECURRENCE_DAYS,
            recurrence_signature_threshold=0.90,
        ),
        ticket_count=len(TICKETS),
        status_distribution=sc,
        priority_distribution=pc,
        domain_distribution=dc,
        rootcause_distribution=rc,
        rootcause_detail={rcat: dict(
            total=sum(1 for t in TICKETS if t['root'] == rcat),
            closed=sum(1 for t in TICKETS if t['root'] == rcat and t['status'] == '已关闭'),
            active=sum(1 for t in TICKETS if t['root'] == rcat and t['status'] != '已关闭'),
            recurrence=sum(1 for t in TICKETS if t['root'] == rcat and t['reopen_count'] > 0),
            active_overdue=sum(1 for t in TICKETS if t['root'] == rcat and t['status'] != '已关闭' and EVAL[t['id']]['is_overdue']),
            tickets=[t['id'] for t in TICKETS if t['root'] == rcat],
        ) for rcat in ROOTCAUSES},
        sla=dict(
            closed_count=len(closed), achieved_count=len(sla_ok), achieved_ticket_ids=sla_ok,
            missed_ticket_ids=[t['id'] for t in closed if not EVAL[t['id']]['sla_ok']],
            attainment_rate=round(len(sla_ok) / len(closed), 4),
            active_count=len(active), active_overdue_count=len(overdue),
            active_overdue_ticket_ids=[t['id'] for t in overdue],
            claim_evaluated_count=len(claim_evaluated), claim_on_time_count=len(claim_ok),
            claim_on_time_rate=round(len(claim_ok) / len(claim_evaluated), 4),
            detail={t['id']: dict(
                status=t['status'], priority=t['pri'],
                resolution_due=iso(EVAL[t['id']]['resolution_due']),
                claim_due=iso(EVAL[t['id']]['claim_due']),
                acceptance_due=iso(EVAL[t['id']]['acceptance_due']),
                recurrence_due=iso(EVAL[t['id']]['recurrence_due']),
                control_deadline=iso(EVAL[t['id']]['control_deadline']),
                signed_days=EVAL[t['id']]['overdue_days'],
                is_overdue=EVAL[t['id']]['is_overdue'],
                sla_result=EVAL[t['id']]['sla_detail'],
            ) for t in TICKETS},
        ),
        supervision=dict(
            distribution=sup,
            detail={t['id']: dict(level=EVAL[t['id']]['escalation'], action=EVAL[t['id']]['action'],
                                  stage=EVAL[t['id']]['stage_breach'])
                    for t in TICKETS if t['status'] != '已关闭'},
        ),
        acceptance=dict(
            return_event_count=len(ret_flat),
            tickets_with_returns=sum(1 for t in TICKETS if return_count(t)),
            return_events=ret_flat,
            pending_acceptance=[t['id'] for t in TICKETS if t['status'] == '待验收'],
            acceptance_overdue={t['id']: acceptance_overdue_days(t)
                                for t in TICKETS
                                if t['status'] == '待验收' and acceptance_overdue_days(t) is not None and acceptance_overdue_days(t) > 0},
            conclusions={t['id']: EVAL[t['id']]['acceptance'] for t in TICKETS},
        ),
        recurrence=dict(
            case_count=len(recs), case_ticket_ids=[t['id'] for t in recs],
            current_reopened=sum(1 for t in TICKETS if t['status'] == '复发重开'),
            reclosed_after_recurrence=sum(1 for t in recs if t['status'] == '已关闭'),
            ever_closed_count=ever_closed_count(),
            recurrence_rate=round(len(recs) / ever_closed_count(), 4),
            detail={t['id']: dict(first_close=t['first_close'], reopen=t['reopen'], close=t['close'],
                                  status=t['status'], signature=t['signature'],
                                  reason=t['recurrence_cause'], rootcause=t['root']) for t in recs},
        ),
        state_machine=dict(
            event_count=len(EVENTS), invalid_transition_count=len(INVALID_EVENTS),
            valid_transitions=sorted(list(VALID_TRANSITIONS)),
            paths={t['id']: transition_path(t['id']) for t in TICKETS},
        ),
        deliverable=dict(path=os.path.basename(deliverable_path),
                         formula_cache_cells=formula_checked,
                         formula_validation_errors=formula_errors),
        tickets={t['id']: dict(
            title=t['title'], domain=t['domain'], system=t['system'], priority=t['pri'],
            status=t['status'], rootcause=t['root'], created=t['created'], claimed=t['claimed'],
            submits=t['submits'], returns=t['returns'], first_close=t['first_close'],
            reopen=t['reopen'], close=t['close'], reopen_count=t['reopen_count'],
            return_count=return_count(t), control_deadline=iso(EVAL[t['id']]['control_deadline']),
            overdue_days=EVAL[t['id']]['overdue_days'], escalation=EVAL[t['id']]['escalation'],
            acceptance=EVAL[t['id']]['acceptance'], sla_detail=EVAL[t['id']]['sla_detail'],
        ) for t in TICKETS},
    )
    return stats


def main():
    generate_attachments()
    deliverable_path = generate_deliverable()
    checked, errors = validate_cached_values(deliverable_path, FORMULA_CACHE)
    stats = build_stats(deliverable_path, checked, errors)
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print('generated attachments=5 deliverable=1 stats=', sp)
    print('status=', stats['status_distribution'])
    print('sla=', stats['sla']['achieved_count'], '/', stats['sla']['closed_count'],
          '=', stats['sla']['attainment_rate'])
    print('active_overdue=', stats['sla']['active_overdue_count'], stats['sla']['active_overdue_ticket_ids'])
    print('supervision=', stats['supervision']['distribution'])
    print('recurrence=', stats['recurrence']['case_count'], stats['recurrence']['case_ticket_ids'],
          'rate=', stats['recurrence']['recurrence_rate'])
    print('returns=', stats['acceptance']['return_event_count'],
          'tickets=', stats['acceptance']['tickets_with_returns'])
    print('formula_cache_cells=', checked, 'errors=', len(errors))
    if errors:
        raise SystemExit('formula cache validation failed: ' + '; '.join(errors[:5]))


if __name__ == '__main__':
    main()
