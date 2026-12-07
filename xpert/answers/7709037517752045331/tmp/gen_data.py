#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
tid=7709037517752045331 评估组织方案影响（P2 meta_hit=false）
场景：棉朵BloomBaby海外电商团队“按平台垂直事业部→按大区矩阵整合+共享投流/合规中台”
组织变革影响评估（2025-11-01评估基准，拟2026-01-01启动）。
覆盖74名跨境员工、USD主口径 + USD/CNY=7.10对照，核算冗余FTE压降、多法域合规解约与安家调岗成本、
年化净节约与Payback、3~6个月过渡期GMV波动敏感性压力测试及分大区放行风险闸门。
与T8（国内直营门店大区扁平化，CNY口径，68人）彻底区隔。
产出：attachments/ 5份 + deliverables/ 1份 + tmp/stats.json。
"""
import json
import os
import sys

import openpyxl
from openpyxl.styles import Border, Side

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037517752045331'
EVAL_DATE = '2025-11-01'
LAUNCH_DATE = '2026-01-01'
USD_CNY = 7.10

# ============================================================
# 1. 多法域雇主附加率与法定解约/合规参数（附件03唯一真值）
# ============================================================
BURDEN_RATE = {
    'US-CA': 0.22,
    'US-NY': 0.22,
    'US-TX': 0.18,
    'DE': 0.28,
    'UK': 0.20,
    'MX': 0.26,
    'CN-HZ': 0.32,
}

# 解约补偿规则：
# severance = max(min_m, sev_per_yr * tenure) * base_m + notice_m * base_m + fixed_usd
SEVERANCE_RULES = {
    'US-CA': dict(min_m=1.0, sev_per_yr=0.50, notice_m=0.5, fixed_usd=4200.0,
                  legal_days=15, desc='max(1.0, 0.50×司龄)月Base + 0.5月代通知金 + COBRA医疗补贴$2,400 + 州合规审查费$1,800'),
    'US-NY': dict(min_m=1.0, sev_per_yr=0.50, notice_m=0.5, fixed_usd=4200.0,
                  legal_days=15, desc='max(1.0, 0.50×司龄)月Base + 0.5月代通知金 + COBRA医疗补贴$2,400 + 州合规审查费$1,800'),
    'US-TX': dict(min_m=1.0, sev_per_yr=0.50, notice_m=0.5, fixed_usd=2800.0,
                  legal_days=10, desc='max(1.0, 0.50×司龄)月Base + 0.5月代通知金 + COBRA医疗补贴$1,800 + 合规审查费$1,000'),
    'DE':    dict(min_m=1.5, sev_per_yr=1.00, notice_m=2.0, fixed_usd=5500.0,
                  legal_days=45, desc='max(1.5, 1.00×司龄)月Base + 2.0月法定通知期代通知金 + 职工委员会及本地劳务律师费$5,500'),
    'UK':    dict(min_m=1.0, sev_per_yr=0.75, notice_m=1.0, fixed_usd=2800.0,
                  legal_days=30, desc='max(1.0, 0.75×司龄)月Base + 1.0月代通知金 + 协商离职律师费$2,800'),
    'MX':    dict(min_m=3.0, sev_per_yr=0.65, notice_m=0.0, fixed_usd=2200.0,
                  legal_days=25, desc='(3.0 + 0.65×司龄)月Base（墨西哥联邦劳动法3月+服务年资折算）+ 劳工局公证和解费$2,200'),
    'CN-HZ': dict(min_m=1.0, sev_per_yr=1.00, notice_m=1.0, fixed_usd=0.0,
                  legal_days=10, desc='(1.0×司龄 + 1.0)月Base（N+1口径），无外部跨境律师费'),
}

# 跨区调岗安家包标准 (USD/人)
RELOCATION_PKG = {
    'US-NY→US-LA': 14000.0,
    'CN-HZ→US-LA': 24000.0,
    'UK→DE': 18500.0,
    'CN-HZ→MX': 22000.0,
}

RESKILL_FEE_TRANSFER = 1800.0     # 转岗入中台培训费（USD/人）
RESKILL_FEE_RELOCATE = 2400.0     # 跨区调岗适应与合规培训费（USD/人）
RETENTION_BONUS_MONTHS = 1.5      # 关键人才留任激励 = 1.5个月 Base（保留/转岗/调岗中的关键人才）
RECRUIT_FEE_RATE = 0.20           # 新增外部补招猎头费 = 年化 Base × 20%
IT_MIGRATION_COSTS = [
    ('IT-01', '广告账户MCC/BM主主体与归因标签重构', '共享广告投流中台', 16500.0, '整合Amazon/Meta/Google/TikTok/ML独立账户为大区共享投放架构'),
    ('IT-02', 'ERP分大区库存配额与S&OP多仓协同模块升级', '本地合规与供应链中台', 18000.0, '打通美西/德英/墨西哥仓配接口，消除4个BU各自要货冲突'),
    ('IT-03', '多法域用工合同/GDPR与跨境税务主体文书修订', '全海外三大区', 13500.0, '更新US州间调岗、DE职工委员会协商、MX联邦劳动法文本与隐私条款'),
]

# 稳态年化外部工具/冗余代理费节约（取消独立BU重复SaaS席位与重复投放外包月费）
SAAS_AGENCY_SAVINGS = [
    ('SAV-01', '北美大区', '取消Shopify/TikTok重复广告监播SaaS与分散代理 retainer', 28800.0),
    ('SAV-02', '欧洲大区', '合并Amazon DE/UK与独立站ERP/客服工单冗余订阅席位', 14400.0),
    ('SAV-03', '拉美大区', '合并Mercado Libre独立投流外包服务费至共享投放中台', 7200.0),
]

# ============================================================
# 2. 74名海外电商在册员工明细（唯一主输入，全部派生指标由脚本重算）
# ============================================================
STAFF_RAW = [
    # ---------- Amazon BU · North America (16人) ----------
    ('OE-001', 'Marcus Vance',   'Amazon BU', '北美大区', 'Amazon事业部总监',       'BU管理层',   'M3', 'US-CA', 4.0, 11500, '是', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-002', 'Claire Bennett', 'Amazon BU', '北美大区', 'Amazon US广告投放主管',  '广告投流',   'M1', 'US-CA', 3.0,  7600, '是', '已确认',   '共享广告投流中台',     '转岗入中台',   '无',           '原地转中台'),
    ('OE-003', 'David Kim',      'Amazon BU', '北美大区', 'Amazon US资深站点运营',  '运营与达人', 'P6', 'US-CA', 3.0,  6400, '是', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-004', 'Rachel Green',   'Amazon BU', '北美大区', 'Amazon US站点运营专员',  '运营与达人', 'P5', 'US-TX', 2.0,  4800, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-005', 'Lucas Zhou',     'Amazon BU', '北美大区', 'Amazon US Listing运营',   '运营与达人', 'P5', 'CN-HZ', 2.5,  3200, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-006', 'Nora Chen',      'Amazon BU', '北美大区', 'Amazon US页面与A+运营',    '运营与达人', 'P4', 'CN-HZ', 1.5,  2500, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-007', 'Ethan Brooks',   'Amazon BU', '北美大区', 'Amazon US初级运营专员',  '运营与达人', 'P4', 'US-TX', 1.0,  3800, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-008', 'Kevin Park',     'Amazon BU', '北美大区', 'Amazon US站内广告优化师', '广告投流',   'P5', 'US-CA', 2.0,  5400, '否', '已确认',   '共享广告投流中台',     '转岗入中台',   '无',           '原地转中台'),
    ('OE-009', 'Mia Lin',        'Amazon BU', '北美大区', 'Amazon US广告素材投放员', '广告投流',   'P4', 'CN-HZ', 2.0,  2600, '否', '不适用',   '拟优化退出',           '冗余优化解约', '重复广告投放', '优化退出'),
    ('OE-010', 'Jason Wu',       'Amazon BU', '北美大区', 'Amazon US FBA头程主管',   '供应链接口', 'P6', 'CN-HZ', 3.5,  3900, '是', '已确认',   '北美大区',             '跨区调岗安家', '无',           'CN-HZ→US-LA'),
    ('OE-011', 'Hannah Miller',  'Amazon BU', '北美大区', 'Amazon US美西仓配专员',  '供应链接口', 'P5', 'US-CA', 2.5,  5000, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-012', 'Leo Tang',       'Amazon BU', '北美大区', 'Amazon US补货协调接口',  '供应链接口', 'P4', 'CN-HZ', 2.0,  2700, '否', '不适用',   '拟优化退出',           '冗余优化解约', '供应链接口冗余', '优化退出'),
    ('OE-013', 'Owen Davis',     'Amazon BU', '北美大区', 'Amazon US库存计划接口',  '供应链接口', 'P5', 'US-CA', 2.0,  5100, '否', '已确认',   '本地合规与供应链中台', '转岗入中台',   '无',           '原地转中台'),
    ('OE-014', 'Grace Liu',      'Amazon BU', '北美大区', 'Amazon US CPSC合规专家', '本地合规',   'P6', 'US-CA', 3.0,  6200, '是', '已确认',   '本地合规与供应链中台', '转岗入中台',   '无',           '原地转中台'),
    ('OE-015', 'Daniel Foster',  'Amazon BU', '北美大区', 'Amazon US售后税务接口',  '本地合规',   'P5', 'US-TX', 2.0,  4600, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-016', 'Sophia Patel',   'Amazon BU', '北美大区', 'Amazon US新品合规专员',  '本地合规',   'P5', 'US-CA', 1.5,  4800, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),

    # ---------- Amazon BU · Europe (14人) ----------
    ('OE-017', 'Lukas Weber',    'Amazon BU', '欧洲大区', 'Amazon EU区域运营主管',  'BU管理层',   'M1', 'DE',    3.5,  7400, '是', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-018', 'Anna Mueller',   'Amazon BU', '欧洲大区', 'Amazon DE资深站点运营',  '运营与达人', 'P6', 'DE',    3.0,  5800, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-019', 'Oliver Smith',   'Amazon BU', '欧洲大区', 'Amazon UK站点运营专员',  '运营与达人', 'P5', 'UK',    2.0,  4700, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-020', 'Felix Becker',   'Amazon BU', '欧洲大区', 'Amazon DE站点运营专员',  '运营与达人', 'P5', 'DE',    2.0,  4600, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-021', 'Charlotte Taylor','Amazon BU','欧洲大区', 'Amazon UK促销运营专员',  '运营与达人', 'P4', 'UK',    1.5,  3900, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-022', 'Chloe Xu',       'Amazon BU', '欧洲大区', 'Amazon EU多语种Listing', '运营与达人', 'P5', 'CN-HZ', 2.0,  3100, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-023', 'Maximilian Braun','Amazon BU','欧洲大区', 'Amazon DE页面转化专员',  '运营与达人', 'P4', 'DE',    1.0,  3800, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-024', 'George Evans',   'Amazon BU', '欧洲大区', 'Amazon UK站内广告投手',  '广告投流',   'P5', 'UK',    2.5,  4600, '否', '不适用',   '拟优化退出',           '冗余优化解约', '重复广告投放', '优化退出'),
    ('OE-025', 'Lena Hoffmann',  'Amazon BU', '欧洲大区', 'Amazon DE站内广告优化',  '广告投流',   'P5', 'DE',    2.0,  4800, '否', '已确认',   '共享广告投流中台',     '转岗入中台',   '无',           '原地转中台'),
    ('OE-026', 'Victor Sun',     'Amazon BU', '欧洲大区', 'Amazon EU广告投放助理',  '广告投流',   'P4', 'CN-HZ', 1.5,  2400, '否', '已确认',   '共享广告投流中台',     '转岗入中台',   '无',           '原地转中台'),
    ('OE-027', 'Jonas Wagner',   'Amazon BU', '欧洲大区', 'Amazon DE FBA仓配接口',  '供应链接口', 'P5', 'DE',    2.5,  4700, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-028', 'Eva He',         'Amazon BU', '欧洲大区', 'Amazon EU中欧头程接口',  '供应链接口', 'P5', 'CN-HZ', 2.0,  2900, '否', '不适用',   '拟优化退出',           '冗余优化解约', '供应链接口冗余', '优化退出'),
    ('OE-029', 'Katharina Klein','Amazon BU', '欧洲大区', 'Amazon DE VAT/EPR专家',  '本地合规',   'P6', 'DE',    3.0,  5900, '是', '已确认',   '本地合规与供应链中台', '转岗入中台',   '无',           '原地转中台'),
    ('OE-030', 'Amelia Brown',   'Amazon BU', '欧洲大区', 'Amazon UK退税合规专员',  '本地合规',   'P5', 'UK',    2.0,  4500, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),

    # ---------- Shopify BU · North America (11人) ----------
    ('OE-031', 'Ryan Mitchell',  'Shopify BU','北美大区', 'Shopify独立站BU负责人',  'BU管理层',   'M2', 'US-NY', 3.0,  9400, '否', '不适用',   '拟优化退出',           '冗余优化解约', '重复BU管理',   '优化退出'),
    ('OE-032', 'Zoe Zhang',      'Shopify BU','北美大区', 'Shopify供应链与合规主管','供应链接口', 'M1', 'US-CA', 3.5,  7200, '是', '已确认',   '本地合规与供应链中台', '转岗入中台',   '无',           '原地转中台'),
    ('OE-033', 'Maya Collins',   'Shopify BU','北美大区', 'Shopify US资深CRO运营',  '运营与达人', 'P6', 'US-NY', 2.5,  6100, '是', '已确认',   '北美大区',             '跨区调岗安家', '无',           'US-NY→US-LA'),
    ('OE-034', 'Liam Ross',      'Shopify BU','北美大区', 'Shopify US网站运营专员', '运营与达人', 'P5', 'US-TX', 2.0,  4700, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-035', 'Ivy Wang',       'Shopify BU','北美大区', 'Shopify US会员EDM运营',  '运营与达人', 'P4', 'CN-HZ', 1.5,  2600, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-036', 'Noah Adams',     'Shopify BU','北美大区', 'Shopify US Meta投流师',  '广告投流',   'P5', 'US-NY', 2.0,  5300, '否', '不适用',   '拟优化退出',           '冗余优化解约', '重复广告投放', '优化退出'),
    ('OE-037', 'Tyler Reed',     'Shopify BU','北美大区', 'Shopify US Google投流师','广告投流',   'P5', 'US-CA', 2.0,  5500, '否', '已确认',   '共享广告投流中台',     '转岗入中台',   '无',           '原地转中台'),
    ('OE-038', 'Bella Wu',       'Shopify BU','北美大区', 'Shopify US归因素材专员', '广告投流',   'P4', 'CN-HZ', 1.5,  2500, '否', '已确认',   '共享广告投流中台',     '转岗入中台',   '无',           '原地转中台'),
    ('OE-039', 'Caleb White',    'Shopify BU','北美大区', 'Shopify US 3PL仓配接口', '供应链接口', 'P5', 'US-CA', 2.0,  4900, '否', '不适用',   '拟优化退出',           '冗余优化解约', '供应链接口冗余', '优化退出'),
    ('OE-040', 'Megan Scott',    'Shopify BU','北美大区', 'Shopify US订单履约接口', '供应链接口', 'P4', 'US-TX', 1.5,  3900, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-041', 'Dylan Price',    'Shopify BU','北美大区', 'Shopify US支付风控接口', '本地合规',   'P5', 'US-CA', 2.0,  4800, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),

    # ---------- Shopify BU · Europe (5人) ----------
    ('OE-042', 'Sophie Laurent', 'Shopify BU','欧洲大区', 'Shopify EU站点运营',     '运营与达人', 'P5', 'UK',    2.5,  4800, '是', '高流失风险','欧洲大区',            '跨区调岗安家', '无',           'UK→DE'),
    ('OE-043', 'Clara Richter',  'Shopify BU','欧洲大区', 'Shopify EU本地内容运营', '运营与达人', 'P4', 'DE',    1.5,  3900, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-044', 'Tobias Koch',    'Shopify BU','欧洲大区', 'Shopify EU Meta投流师',  '广告投流',   'P5', 'DE',    2.0,  4900, '否', '不适用',   '拟优化退出',           '冗余优化解约', '重复广告投放', '优化退出'),
    ('OE-045', 'Hannah Vogel',   'Shopify BU','欧洲大区', 'Shopify EU海外仓接口',   '供应链接口', 'P5', 'DE',    2.0,  4600, '否', '已确认',   '本地合规与供应链中台', '转岗入中台',   '无',           '原地转中台'),
    ('OE-046', 'Emilia Meyer',   'Shopify BU','欧洲大区', 'Shopify EU GDPR专员',    '本地合规',   'P5', 'DE',    2.0,  4800, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),

    # ---------- TikTok Shop BU · North America (11人) ----------
    ('OE-047', 'Brandon Cole',   'TikTok Shop BU','北美大区','TikTok Shop BU负责人',  'BU管理层',   'M2', 'US-CA', 2.5,  9100, '否', '不适用',   '拟优化退出',           '冗余优化解约', '重复BU管理',   '优化退出'),
    ('OE-048', 'Aria Gomez',     'TikTok Shop BU','北美大区','TikTok US资深达人BD',   '运营与达人', 'P6', 'US-CA', 2.5,  6000, '是', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-049', 'Chloe Carter',   'TikTok Shop BU','北美大区','TikTok US直播运营专员', '运营与达人', 'P5', 'US-CA', 2.0,  4900, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-050', 'Jason Xu',       'TikTok Shop BU','北美大区','TikTok US短视频运营',   '运营与达人', 'P5', 'CN-HZ', 2.0,  3100, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-051', 'Taylor Morgan',  'TikTok Shop BU','北美大区','TikTok US达人建联专员', '运营与达人', 'P4', 'US-TX', 1.0,  3800, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-052', 'Ruby Zhou',      'TikTok Shop BU','北美大区','TikTok US直播场控助理', '运营与达人', 'P4', 'CN-HZ', 1.0,  2400, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-053', 'Justin Lee',     'TikTok Shop BU','北美大区','TikTok US信息流投手',   '广告投流',   'P5', 'US-CA', 2.0,  5200, '否', '不适用',   '拟优化退出',           '冗余优化解约', '重复广告投放', '优化退出'),
    ('OE-054', 'Amber Young',    'TikTok Shop BU','北美大区','TikTok US达人投流师',   '广告投流',   'P5', 'US-CA', 2.0,  5100, '否', '已确认',   '共享广告投流中台',     '转岗入中台',   '无',           '原地转中台'),
    ('OE-055', 'Derek Bell',     'TikTok Shop BU','北美大区','TikTok US备货履约接口', '供应链接口', 'P5', 'US-TX', 2.0,  4500, '否', '不适用',   '拟优化退出',           '冗余优化解约', '供应链接口冗余', '优化退出'),
    ('OE-056', 'Nina Zhao',      'TikTok Shop BU','北美大区','TikTok US本地仓配接口', '供应链接口', 'P5', 'US-CA', 2.0,  4900, '否', '已确认',   '北美大区',             '保留归建',     '无',           '原地'),
    ('OE-057', 'Victor Hall',    'TikTok Shop BU','北美大区','TikTok US内容合规接口', '本地合规',   'P5', 'US-CA', 1.5,  4700, '否', '已确认',   '本地合规与供应链中台', '转岗入中台',   '无',           '原地转中台'),

    # ---------- TikTok Shop BU · Europe (7人) ----------
    ('OE-058', 'James Walker',   'TikTok Shop BU','欧洲大区','TikTok UK站点主管',     'BU管理层',   'M1', 'UK',    2.5,  6800, '否', '不适用',   '拟优化退出',           '冗余优化解约', '重复BU管理',   '优化退出'),
    ('OE-059', 'Freya Davies',   'TikTok Shop BU','欧洲大区','TikTok UK资深直播运营', '运营与达人', 'P6', 'UK',    2.5,  5500, '是', '高流失风险','欧洲大区',            '跨区调岗安家', '无',           'UK→DE'),
    ('OE-060', 'Mia Hughes',     'TikTok Shop BU','欧洲大区','TikTok UK达人运营专员', '运营与达人', 'P5', 'UK',    1.5,  4300, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-061', 'Ella Robinson',  'TikTok Shop BU','欧洲大区','TikTok UK短视频剪辑',   '运营与达人', 'P4', 'UK',    1.0,  3600, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-062', 'Cindy Chen',     'TikTok Shop BU','欧洲大区','TikTok UK达人运营助理', '运营与达人', 'P4', 'CN-HZ', 1.5,  2500, '否', '已确认',   '欧洲大区',             '保留归建',     '无',           '原地'),
    ('OE-063', 'Jack Wright',    'TikTok Shop BU','欧洲大区','TikTok UK海外仓接口',   '供应链接口', 'P5', 'UK',    2.0,  4500, '否', '不适用',   '拟优化退出',           '冗余优化解约', '供应链接口冗余', '优化退出'),
    ('OE-064', 'Poppy Lewis',    'TikTok Shop BU','欧洲大区','TikTok UK直播合规接口', '本地合规',   'P5', 'UK',    1.5,  4400, '否', '已确认',   '本地合规与供应链中台', '转岗入中台',   '无',           '原地转中台'),

    # ---------- Mercado Libre BU · Latin America (10人) ----------
    ('OE-065', 'Carlos Mendoza', 'Mercado Libre BU','拉美大区','Mercado Libre BU负责人','BU管理层',   'M2', 'MX',    3.0,  5800, '是', '已确认',   '拉美大区',             '保留归建',     '无',           '原地'),
    ('OE-066', 'Sofia Morales',  'Mercado Libre BU','拉美大区','ML墨西哥资深站点运营',  '运营与达人', 'P5', 'MX',    2.0,  3400, '否', '已确认',   '拉美大区',             '保留归建',     '无',           '原地'),
    ('OE-067', 'Diego Herrera',  'Mercado Libre BU','拉美大区','ML西语内容与客服运营',  '运营与达人', 'P4', 'MX',    1.5,  2600, '否', '已确认',   '拉美大区',             '保留归建',     '无',           '原地'),
    ('OE-068', 'Linus Qian',     'Mercado Libre BU','拉美大区','ML拉美选品与大促骨干',  '运营与达人', 'P5', 'CN-HZ', 2.5,  3300, '是', '待协商签约','拉美大区',            '跨区调岗安家', '无',           'CN-HZ→MX'),
    ('OE-069', 'Valeria Cruz',   'Mercado Libre BU','拉美大区','ML大促促销运营专员',    '运营与达人', 'P4', 'MX',    1.0,  2400, '否', '已确认',   '拉美大区',             '保留归建',     '无',           '原地'),
    ('OE-070', 'Mateo Silva',    'Mercado Libre BU','拉美大区','ML站内广告优化师',      '广告投流',   'P5', 'MX',    2.0,  3200, '否', '已确认',   '共享广告投流中台',     '转岗入中台',   '无',           '原地转中台'),
    ('OE-071', 'Alan Gao',       'Mercado Libre BU','拉美大区','ML站内推广协同专员',    '广告投流',   'P4', 'CN-HZ', 2.0,  2500, '否', '不适用',   '拟优化退出',           '冗余优化解约', '重复广告投放', '优化退出'),
    ('OE-072', 'Camila Ortiz',   'Mercado Libre BU','拉美大区','ML墨城海外仓接口专员',  '供应链接口', 'P5', 'MX',    2.0,  3100, '否', '不适用',   '拟优化退出',           '冗余优化解约', '供应链接口冗余', '优化退出'),
    ('OE-073', 'Luis Navarro',   'Mercado Libre BU','拉美大区','ML头程清关计划专员',    '供应链接口', 'P4', 'CN-HZ', 1.5,  2600, '否', '已确认',   '拉美大区',             '保留归建',     '无',           '原地'),
    ('OE-074', 'Elena Vargas',   'Mercado Libre BU','拉美大区','ML RFC税务与NOM合规专员','本地合规',   'P6', 'MX',    2.5,  3800, '是', '已确认',   '本地合规与供应链中台', '转岗入中台',   '无',           '原地转中台'),
]

# ============================================================
# 3. 目标架构新增补招岗位（3名，均为专业专家级IC P6）
# ============================================================
NEW_HIRES_RAW = [
    ('NH-01', '北美多渠道归因与FP&A资深专家', '北美大区', '运营与达人', 'P6', 'US-CA', 6800, '补充状态：招聘进行中（终面）', '支撑北美Amazon/Shopify/TikTok跨渠道利润归因，非强合规阻塞岗'),
    ('NH-02', '欧洲GPSR/DSA高级合规官',      '欧洲大区', '本地合规',   'P6', 'DE',    6400, '补充状态：外部招聘中（未到岗）', '欧盟产品安全GPSR与数字服务法DSA强制合规前置岗位，阻塞欧洲切换'),
    ('NH-03', '拉美多式联运供应链资深专员',   '拉美大区', '供应链接口', 'P6', 'MX',    3800, '补充状态：招聘立项中（待发Offer）','补足墨城本地供应链接口压降后的单点冗余备份'),
]

# ============================================================
# 4. 大区业务基线、2026 H1 月度预测GMV与压力情景假设（附件04唯一输入）
# ============================================================
REGIONS = ['北美大区', '欧洲大区', '拉美大区']
TOBE_UNITS = ['北美大区', '欧洲大区', '拉美大区', '共享广告投流中台', '本地合规与供应链中台']

# LTM 年化基线 GMV ($26,000,000) 与 2026-01~06 月度基线预测 (USD)
REGION_LTM = {
    '北美大区': dict(ltm_gmv=15600000.0, cm_rate=0.22,
                     monthly_h1={'2026-01': 1060000.0, '2026-02': 1120000.0, '2026-03': 1252000.0,
                                 '2026-04': 1220000.0, '2026-05': 1310000.0, '2026-06': 1214000.0},
                     platforms='Amazon US / Shopify US / TikTok Shop US'),
    '欧洲大区': dict(ltm_gmv=7200000.0, cm_rate=0.20,
                     monthly_h1={'2026-01': 490000.0, '2026-02': 515000.0, '2026-03': 579000.0,
                                 '2026-04': 560000.0, '2026-05': 605000.0, '2026-06': 563000.0},
                     platforms='Amazon DE & UK / Shopify EU / TikTok Shop UK'),
    '拉美大区': dict(ltm_gmv=3200000.0, cm_rate=0.18,
                     monthly_h1={'2026-01': 218000.0, '2026-02': 230000.0, '2026-03': 256000.0,
                                 '2026-04': 250000.0, '2026-05': 268000.0, '2026-06': 250000.0},
                     platforms='Mercado Libre MX'),
}
# 验证月度预测与Q1(22%)/H1(46%)口径精确一致
for _r, _c in REGION_LTM.items():
    _q1 = sum(_c['monthly_h1'][m] for m in ('2026-01', '2026-02', '2026-03'))
    _h1 = sum(_c['monthly_h1'].values())
    assert abs(_q1 - _c['ltm_gmv'] * 0.22) < 1e-6, (_r, _q1)
    assert abs(_h1 - _c['ltm_gmv'] * 0.46) < 1e-6, (_r, _h1)

STRESS_MATRIX = [
    ('S1-3M-Base',     '3个月集中切换',   '基准情景', 3, 0.825, {'北美大区': 0.030, '欧洲大区': 0.040, '拉美大区': 0.050}),
    ('S2-3M-Moderate', '3个月集中切换',   '中度承压', 3, 0.825, {'北美大区': 0.060, '欧洲大区': 0.080, '拉美大区': 0.090}),
    ('S3-3M-Severe',   '3个月集中切换',   '极端压力', 3, 0.825, {'北美大区': 0.100, '欧洲大区': 0.140, '拉美大区': 0.150}),
    ('S4-6M-Base',     '6个月分阶段切换', '基准情景', 6, 0.750, {'北美大区': 0.015, '欧洲大区': 0.020, '拉美大区': 0.025}),
    ('S5-6M-Moderate', '6个月分阶段切换', '中度承压', 6, 0.750, {'北美大区': 0.035, '欧洲大区': 0.045, '拉美大区': 0.050}),
    ('S6-6M-Severe',   '6个月分阶段切换', '极端压力', 6, 0.750, {'北美大区': 0.060, '欧洲大区': 0.080, '拉美大区': 0.090}),
]

# ============================================================
# 5. 数据结构解析与核心重算函数
# ============================================================
def parse_staff():
    rows = []
    for t in STAFF_RAW:
        eid, name, bu, orig_reg, role, func, grade, juris, tenure, base_m, kt, ready, tobe_unit, action, red_cat, route = t
        br = BURDEN_RATE[juris]
        ann_base = round(base_m * 12.0, 2)
        ann_loaded = round(ann_base * (1.0 + br), 2)

        sev_comp = notice_comp = legal_fee = sev_total = 0.0
        if action == '冗余优化解约':
            r = SEVERANCE_RULES[juris]
            sev_m = max(r['min_m'], r['sev_per_yr'] * tenure)
            sev_comp = round(sev_m * base_m, 2)
            notice_comp = round(r['notice_m'] * base_m, 2)
            legal_fee = float(r['fixed_usd'])
            sev_total = round(sev_comp + notice_comp + legal_fee, 2)

        reloc_fee = RELOCATION_PKG[route] if action == '跨区调岗安家' else 0.0
        if action == '跨区调岗安家':
            train_fee = RESKILL_FEE_RELOCATE
        elif action == '转岗入中台':
            train_fee = RESKILL_FEE_TRANSFER
        else:
            train_fee = 0.0

        ret_bonus = round(base_m * RETENTION_BONUS_MONTHS, 2) if (kt == '是' and action != '冗余优化解约') else 0.0
        one_time = round(sev_total + reloc_fee + train_fee + ret_bonus, 2)

        rows.append(dict(
            eid=eid, name=name, bu=bu, orig_reg=orig_reg, role=role, func=func,
            grade=grade, juris=juris, tenure=tenure, base_m=float(base_m),
            burden_rate=br, ann_base=ann_base, ann_loaded=ann_loaded,
            key_talent=kt, readiness=ready, tobe_unit=tobe_unit,
            action=action, red_cat=red_cat, route=route,
            sev_comp=sev_comp, notice_comp=notice_comp, legal_fee=legal_fee,
            sev_total=sev_total, reloc_fee=reloc_fee, train_fee=train_fee,
            ret_bonus=ret_bonus, one_time=one_time,
        ))
    return rows


def parse_new_hires():
    rows = []
    for nh_id, role, reg, func, grade, juris, base_m, status, note in NEW_HIRES_RAW:
        br = BURDEN_RATE[juris]
        ann_base = round(base_m * 12.0, 2)
        ann_loaded = round(ann_base * (1.0 + br), 2)
        rec_fee = round(ann_base * RECRUIT_FEE_RATE, 2)
        rows.append(dict(
            nh_id=nh_id, role=role, region=reg, func=func, grade=grade,
            juris=juris, base_m=float(base_m), burden_rate=br,
            ann_base=ann_base, ann_loaded=ann_loaded, rec_fee=rec_fee,
            status=status, note=note,
        ))
    return rows


STAFF = parse_staff()
NEW_HIRES = parse_new_hires()
assert len(STAFF) == 74
assert len(NEW_HIRES) == 3


def compute_all_metrics():
    asis_total = len(STAFF)
    sep_staff = [s for s in STAFF if s['action'] == '冗余优化解约']
    rel_staff = [s for s in STAFF if s['action'] == '跨区调岗安家']
    trn_staff = [s for s in STAFF if s['action'] == '转岗入中台']
    ret_staff = [s for s in STAFF if s['action'] == '保留归建']
    kt_retained = [s for s in STAFF if s['key_talent'] == '是' and s['action'] != '冗余优化解约']

    gross_red = len(sep_staff)
    new_hires_cnt = len(NEW_HIRES)
    tobe_total = asis_total - gross_red + new_hires_cnt
    net_red = gross_red - new_hires_cnt

    asis_mgr = sum(1 for s in STAFF if s['grade'] in ('M1', 'M2', 'M3'))
    asis_span = round((asis_total - asis_mgr) / asis_mgr, 2)
    tobe_mgr = sum(1 for s in STAFF if s['action'] != '冗余优化解约' and s['grade'] in ('M1', 'M2', 'M3'))
    tobe_span = round((tobe_total - tobe_mgr) / tobe_mgr, 2)

    # 按冗余类别统计
    red_by_cat = {}
    for cat in ('重复广告投放', '供应链接口冗余', '重复BU管理'):
        sub = [s for s in sep_staff if s['red_cat'] == cat]
        red_by_cat[cat] = dict(
            count=len(sub),
            ann_loaded=round(sum(s['ann_loaded'] for s in sub), 2),
            sev_total=round(sum(s['sev_total'] for s in sub), 2),
        )

    # 按目标单元统计
    by_tobe_unit = {}
    for u in TOBE_UNITS:
        sub_ret = sum(1 for s in STAFF if s['tobe_unit'] == u and s['action'] == '保留归建')
        sub_rel = sum(1 for s in STAFF if s['tobe_unit'] == u and s['action'] == '跨区调岗安家')
        sub_trn = sum(1 for s in STAFF if s['tobe_unit'] == u and s['action'] == '转岗入中台')
        sub_nh = sum(1 for n in NEW_HIRES if n['region'] == u)
        tobe_u = sub_ret + sub_rel + sub_trn + sub_nh
        pay_u = round(
            sum(s['ann_loaded'] for s in STAFF if s['tobe_unit'] == u and s['action'] != '冗余优化解约')
            + sum(n['ann_loaded'] for n in NEW_HIRES if n['region'] == u), 2
        )
        by_tobe_unit[u] = dict(
            retain=sub_ret, relocate=sub_rel, transfer_middle=sub_trn,
            new_hires=sub_nh, tobe_fte=tobe_u, ann_loaded_usd=pay_u,
        )

    # 按用工辖区解约成本统计
    by_juris_sep = {}
    for j in SEVERANCE_RULES:
        sub = [s for s in sep_staff if s['juris'] == j]
        if sub:
            by_juris_sep[j] = dict(
                count=len(sub),
                sev_total=round(sum(s['sev_total'] for s in sub), 2),
                avg_sev=round(sum(s['sev_total'] for s in sub) / len(sub), 2),
            )

    # 一次性成本拆解
    sev_total_usd = round(sum(s['sev_total'] for s in sep_staff), 2)
    sev_comp_usd = round(sum(s['sev_comp'] for s in sep_staff), 2)
    notice_comp_usd = round(sum(s['notice_comp'] for s in sep_staff), 2)
    legal_fee_usd = round(sum(s['legal_fee'] for s in sep_staff), 2)
    reloc_total_usd = round(sum(s['reloc_fee'] for s in rel_staff), 2)
    train_total_usd = round(sum(s['train_fee'] for s in STAFF), 2)
    ret_bonus_usd = round(sum(s['ret_bonus'] for s in STAFF), 2)
    rec_fee_usd = round(sum(n['rec_fee'] for n in NEW_HIRES), 2)
    it_mig_usd = round(sum(x[3] for x in IT_MIGRATION_COSTS), 2)

    one_time_total_usd = round(
        sev_total_usd + reloc_total_usd + train_total_usd + ret_bonus_usd + rec_fee_usd + it_mig_usd, 2
    )

    # 稳态年化收支与节约
    asis_payroll_usd = round(sum(s['ann_loaded'] for s in STAFF), 2)
    sep_payroll_saving_usd = round(sum(s['ann_loaded'] for s in sep_staff), 2)
    newhire_payroll_cost_usd = round(sum(n['ann_loaded'] for n in NEW_HIRES), 2)
    net_fte_saving_usd = round(sep_payroll_saving_usd - newhire_payroll_cost_usd, 2)
    saas_saving_usd = round(sum(x[3] for x in SAAS_AGENCY_SAVINGS), 2)
    gross_annual_saving_usd = round(sep_payroll_saving_usd + saas_saving_usd, 2)
    net_annual_saving_usd = round(net_fte_saving_usd + saas_saving_usd, 2)
    tobe_payroll_usd = round(asis_payroll_usd - net_fte_saving_usd, 2)
    static_payback_months = round(one_time_total_usd / (net_annual_saving_usd / 12.0), 2)

    # GMV基线与EBIT前后对照
    ltm_gmv_total = round(sum(v['ltm_gmv'] for v in REGION_LTM.values()), 2)
    ltm_cm_total = round(sum(v['ltm_gmv'] * v['cm_rate'] for v in REGION_LTM.values()), 2)
    ebit_before = round(ltm_cm_total - asis_payroll_usd, 2)
    ebit_after = round(ltm_cm_total - tobe_payroll_usd + saas_saving_usd, 2)

    # 6组 GMV 波动压力测试（从月度基线累加，保证严丝合缝）
    q1_months = ('2026-01', '2026-02', '2026-03')
    h1_months = ('2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06')
    stress_results = []
    for sid, win_label, scen_label, win_m, y1_ramp, drops in STRESS_MATRIX:
        m_list = q1_months if win_m == 3 else h1_months
        reg_break = {}
        tot_base_gmv = 0.0
        tot_lost_gmv = 0.0
        tot_lost_cm = 0.0
        for reg in REGIONS:
            cfg = REGION_LTM[reg]
            base_gmv = round(sum(cfg['monthly_h1'][m] for m in m_list), 2)
            drop_r = drops[reg]
            lost_gmv = round(base_gmv * drop_r, 2)
            lost_cm = round(lost_gmv * cfg['cm_rate'], 2)
            tot_base_gmv += base_gmv
            tot_lost_gmv += lost_gmv
            tot_lost_cm += lost_cm
            reg_break[reg] = dict(base_gmv=base_gmv, drop_pct=round(drop_r * 100, 1),
                                  lost_gmv=lost_gmv, lost_cm=lost_cm)
        tot_base_gmv = round(tot_base_gmv, 2)
        tot_lost_gmv = round(tot_lost_gmv, 2)
        tot_lost_cm = round(tot_lost_cm, 2)
        y1_realized_saving = round(net_annual_saving_usd * y1_ramp, 2)
        y1_net_impact = round(y1_realized_saving - one_time_total_usd - tot_lost_cm, 2)
        dyn_payback = round((one_time_total_usd + tot_lost_cm) / (net_annual_saving_usd / 12.0), 2)
        weighted_cm = sum(reg_break[r]['base_gmv'] * REGION_LTM[r]['cm_rate'] for r in REGIONS)
        y1_buffer = y1_realized_saving - one_time_total_usd
        break_even_y1_pct = round(y1_buffer / weighted_cm * 100, 2)
        stress_results.append(dict(
            sid=sid, window=win_label, scenario=scen_label, months=win_m,
            y1_ramp=y1_ramp, base_gmv=tot_base_gmv, lost_gmv=tot_lost_gmv,
            lost_gmv_pct=round(tot_lost_gmv / tot_base_gmv * 100, 2),
            lost_cm=tot_lost_cm, y1_realized_saving=y1_realized_saving,
            y1_net_impact=y1_net_impact, dyn_payback=dyn_payback,
            break_even_y1_pct=break_even_y1_pct,
            regions=reg_break,
        ))

    # 分大区四维放行闸门 (ORG-06)
    saas_by_reg = {x[1]: x[3] for x in SAAS_AGENCY_SAVINGS}
    nh_by_reg = {r: [n for n in NEW_HIRES if n['region'] == r] for r in REGIONS}
    s3_severe = next(x for x in stress_results if x['sid'] == 'S3-3M-Severe')

    region_gates = {}
    for reg in REGIONS:
        r_staff = [s for s in STAFF if s['orig_reg'] == reg]
        r_sep = [s for s in r_staff if s['action'] == '冗余优化解约']
        r_ret = [s for s in r_staff if s['action'] == '保留归建']
        r_rel = [s for s in r_staff if s['action'] == '跨区调岗安家']
        r_trn = [s for s in r_staff if s['action'] == '转岗入中台']
        r_nh = nh_by_reg[reg]

        r_gross_save = round(sum(s['ann_loaded'] for s in r_sep) + saas_by_reg[reg], 2)
        r_nh_cost = round(sum(n['ann_loaded'] for n in r_nh), 2)
        r_net_save = round(r_gross_save - r_nh_cost, 2)
        r_sev_cost = round(sum(s['sev_total'] for s in r_sep), 2)
        r_reloc_cost = round(sum(s['reloc_fee'] for s in r_rel), 2)
        r_train_cost = round(sum(s['train_fee'] for s in r_staff), 2)
        r_ret_bonus = round(sum(s['ret_bonus'] for s in r_staff), 2)
        r_rec_fee = round(sum(n['rec_fee'] for n in r_nh), 2)
        r_onetime = round(r_sev_cost + r_reloc_cost + r_train_cost + r_ret_bonus + r_rec_fee, 2)
        r_payback = round(r_onetime / (r_net_save / 12.0), 2)

        r_kt = [s for s in r_staff if s['key_talent'] == '是' and s['action'] != '冗余优化解约']
        r_kt_ok = [s for s in r_kt if s['readiness'] == '已确认']
        g1_rate = round(len(r_kt_ok) / len(r_kt) * 100, 1)
        g1_light = '绿灯' if g1_rate >= 85.0 else ('黄灯' if g1_rate >= 65.0 else '红灯')

        max_legal_days = max(SEVERANCE_RULES[s['juris']]['legal_days'] for s in r_sep)
        comp_backfill_blocked = any(n['func'] == '本地合规' and '未到岗' in n['status'] for n in r_nh)
        if comp_backfill_blocked or max_legal_days > 30:
            g2_light = '红灯'
        elif max_legal_days > 20:
            g2_light = '黄灯'
        else:
            g2_light = '绿灯'

        local_confirmed_iface = [
            s for s in r_staff
            if s['func'] in ('本地合规', '供应链接口')
            and s['action'] in ('保留归建', '转岗入中台')
            and s['readiness'] == '已确认'
            and s['juris'] != 'CN-HZ'
        ]
        g3_cnt = len(local_confirmed_iface)
        g3_light = '绿灯' if g3_cnt >= 3 else ('黄灯' if g3_cnt >= 1 else '红灯')

        r_lost_cm_sev = s3_severe['regions'][reg]['lost_cm']
        g4_ratio = round(r_lost_cm_sev / r_net_save * 100, 1)
        g4_light = '绿灯' if g4_ratio < 30.0 else ('黄灯' if g4_ratio < 80.0 else '红灯')

        lights = [g1_light, g2_light, g3_light, g4_light]
        if '红灯' in lights:
            overall = '红灯·暂缓切换(HOLD)'
            wave = 'Wave 2（2026-Q2 合规与备份就绪后放行）'
        elif '黄灯' in lights:
            overall = '黄灯·有条件放行(CONDITIONAL GO)'
            wave = 'Wave 1 试点切投流（供应链接口待备份就位后合并）'
        else:
            overall = '绿灯·直接放行(GO)'
            wave = 'Wave 1（2026-01 首批全面切换）'

        region_gates[reg] = dict(
            asis_hc=len(r_staff), retain=len(r_ret), relocate=len(r_rel),
            transfer_mo=len(r_trn), separate=len(r_sep), new_hires=len(r_nh),
            gross_save_usd=r_gross_save, nh_cost_usd=r_nh_cost, net_save_usd=r_net_save,
            onetime_usd=r_onetime, payback_months=r_payback,
            g1_kt_total=len(r_kt), g1_kt_confirmed=len(r_kt_ok),
            g1_rate_pct=g1_rate, g1_light=g1_light,
            g2_max_legal_days=max_legal_days, g2_comp_blocked=comp_backfill_blocked,
            g2_light=g2_light,
            g3_local_iface_cnt=g3_cnt, g3_light=g3_light,
            g4_sev_lost_cm=r_lost_cm_sev, g4_ratio_pct=g4_ratio, g4_light=g4_light,
            overall=overall, wave=wave,
        )

    return dict(
        tid=TID, eval_date=EVAL_DATE, launch_date=LAUNCH_DATE, usd_cny=USD_CNY,
        headcount=dict(
            asis_total=asis_total, retain=len(ret_staff), transfer_middle=len(trn_staff),
            relocate=len(rel_staff), gross_reduction=gross_red, new_hires=new_hires_cnt,
            net_reduction=net_red, tobe_total=tobe_total,
            key_talent_retained=len(kt_retained),
            asis_managers=asis_mgr, tobe_managers=tobe_mgr,
            asis_span=asis_span, tobe_span=tobe_span,
            layers_asis=4, layers_tobe=3,
        ),
        by_tobe_unit=by_tobe_unit,
        redundancy_by_cat=red_by_cat,
        by_juris_sep=by_juris_sep,
        costs_usd=dict(
            sev_comp=sev_comp_usd, notice_comp=notice_comp_usd, legal_fee=legal_fee_usd,
            sev_total=sev_total_usd, relocation=reloc_total_usd, training=train_total_usd,
            retention_bonus=ret_bonus_usd, recruiting=rec_fee_usd, it_migration=it_mig_usd,
            one_time_total=one_time_total_usd,
        ),
        costs_cny=dict(
            sev_total=round(sev_total_usd * USD_CNY, 2),
            one_time_total=round(one_time_total_usd * USD_CNY, 2),
        ),
        recurring_usd=dict(
            asis_payroll=asis_payroll_usd, tobe_payroll=tobe_payroll_usd,
            sep_payroll_saving=sep_payroll_saving_usd, newhire_payroll_cost=newhire_payroll_cost_usd,
            net_fte_saving=net_fte_saving_usd, saas_agency_saving=saas_saving_usd,
            gross_annual_saving=gross_annual_saving_usd, net_annual_saving=net_annual_saving_usd,
            static_payback_months=static_payback_months,
        ),
        recurring_cny=dict(
            asis_payroll=round(asis_payroll_usd * USD_CNY, 2),
            tobe_payroll=round(tobe_payroll_usd * USD_CNY, 2),
            net_fte_saving=round(net_fte_saving_usd * USD_CNY, 2),
            net_annual_saving=round(net_annual_saving_usd * USD_CNY, 2),
        ),
        gmv_baseline=dict(
            ltm_gmv_usd=ltm_gmv_total,
            ltm_gmv_cny=round(ltm_gmv_total * USD_CNY, 2),
            ltm_cm_usd=ltm_cm_total,
            weighted_cm_pct=round(ltm_cm_total / ltm_gmv_total * 100, 2),
            ebit_before_usd=ebit_before,
            ebit_after_usd=ebit_after,
            ebit_before_pct=round(ebit_before / ltm_gmv_total * 100, 2),
            ebit_after_pct=round(ebit_after / ltm_gmv_total * 100, 2),
        ),
        stress_tests=stress_results,
        region_gates=region_gates,
    )


STATS = compute_all_metrics()
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4)


def write_sheet(wb, name, title, headers, rows, widths):
    ws = wb.create_sheet(name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for r in rows:
        ws.append(r)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row, max_col=len(headers)):
        for c in row:
            c.border = THIN
            if isinstance(c.value, float):
                c.number_format = '#,##0.00'
            elif isinstance(c.value, int) and abs(c.value) >= 1000:
                c.number_format = '#,##0'
    ws.freeze_panes = 'A3'
    return ws


def generate_attachments():
    hc = STATS['headcount']
    cu = STATS['costs_usd']

    # ---------- 附件01 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    r_rows = [[
        s['eid'], s['name'], s['bu'], s['orig_reg'], s['role'], s['func'], s['grade'],
        s['juris'], s['tenure'], s['base_m'], f"{s['burden_rate']*100:.0f}%",
        s['ann_loaded'], s['key_talent'], s['readiness'], s['tobe_unit'],
        s['action'], s['red_cat'], s['route'],
    ] for s in STAFF]
    write_sheet(
        wb, '74人在册花名册',
        f'棉朵BloomBaby 海外电商团队在册花名册（基准日 {EVAL_DATE}，共{hc["asis_total"]}人，USD口径）',
        ['员工ID', '姓名', '原平台BU', '业务大区归属', '原岗位名称', '职能大类', '职级',
         '用工法律辖区', '司龄(年)', '基础月薪(USD)', '雇主附加率', '年化总人工成本(USD)',
         '关键人才', '留任/调岗状态', '拟定目标归属', '组织变更动作', '冗余类别', '调岗路线'],
        r_rows, [10, 16, 16, 12, 22, 12, 8, 12, 10, 14, 11, 18, 10, 14, 20, 14, 16, 14]
    )

    bu_list = ['Amazon BU', 'Shopify BU', 'TikTok Shop BU', 'Mercado Libre BU']
    bu_rows = []
    for bu in bu_list:
        sub = [s for s in STAFF if s['bu'] == bu]
        mgr = sum(1 for s in sub if s['grade'] in ('M1', 'M2', 'M3'))
        kt = sum(1 for s in sub if s['key_talent'] == '是')
        pay = round(sum(s['ann_loaded'] for s in sub), 2)
        bu_rows.append([
            bu, len(sub),
            sum(1 for s in sub if s['func'] == '运营与达人'),
            sum(1 for s in sub if s['func'] == '广告投流'),
            sum(1 for s in sub if s['func'] == '供应链接口'),
            sum(1 for s in sub if s['func'] == '本地合规'),
            mgr, kt, pay, round(pay * USD_CNY, 2),
        ])
    bu_rows.append([
        '合计（现状4个垂直BU）', len(STAFF),
        sum(1 for s in STAFF if s['func'] == '运营与达人'),
        sum(1 for s in STAFF if s['func'] == '广告投流'),
        sum(1 for s in STAFF if s['func'] == '供应链接口'),
        sum(1 for s in STAFF if s['func'] == '本地合规'),
        hc['asis_managers'],
        hc['key_talent_retained'],
        STATS['recurring_usd']['asis_payroll'],
        STATS['recurring_cny']['asis_payroll'],
    ])
    write_sheet(
        wb, '现状平台BU架构汇总',
        f'现状（As-Is）按平台垂直事业部编制与年化人工成本汇总（{hc["asis_total"]}人）',
        ['原平台BU', '总人数(FTE)', '运营与达人', '广告投流', '供应链接口',
         '本地合规', '管理层(M1-M3)', '关键人才数', '年化总成本(USD)', '折合CNY(7.10)'],
        bu_rows, [22, 12, 12, 12, 12, 12, 14, 12, 18, 18]
    )

    write_sheet(
        wb, '口径与字段说明',
        '花名册口径与本任务边界声明',
        ['项目', '说明'],
        [
            ['评估范围', f'仅涵盖棉朵BloomBaby海外电商团队{hc["asis_total"]}名全职员工（Amazon/Shopify/TikTok/Mercado Libre），不含国内直营门店（SH-S01/CD-S01/SZ-P01）与天猫/京东国内团队。'],
            ['年化总人工成本', '年化总成本(USD) = 基础月薪(USD) × 12 × (1 + 雇主社保与福利附加率)。'],
            ['管理跨度(Span)', f"现状管理层M1~M3共{hc['asis_managers']}人，非管理岗{hc['asis_total']-hc['asis_managers']}人，管理跨度={hc['asis_span']}，汇报层级={hc['layers_asis']}层。"],
            ['关键人才定义', f"具备稀缺语种达人资源、跨区合规认证（CPSC/VAT/EPR/RFC/NOM）或核心站点/S&OP经验的骨干员工（共{hc['key_talent_retained']}人）。"],
            ['汇率基准', f'USD主口径；人民币对照统一采用 USD/CNY = {USD_CNY:.2f}。'],
        ], [20, 96]
    )
    wb.save(os.path.join(ATT, '附件01_海外电商组织与74人花名册.xlsx'))

    # ---------- 附件02 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    mat_rows = []
    for u in TOBE_UNITS:
        d = STATS['by_tobe_unit'][u]
        mat_rows.append([u, d['retain'], d['relocate'], d['transfer_middle'], d['new_hires'],
                         d['tobe_fte'], d['ann_loaded_usd'], round(d['ann_loaded_usd'] * USD_CNY, 2)])
    mat_rows.append([
        '目标架构合计（To-Be）', hc['retain'], hc['relocate'], hc['transfer_middle'],
        hc['new_hires'], hc['tobe_total'], STATS['recurring_usd']['tobe_payroll'],
        STATS['recurring_cny']['tobe_payroll'],
    ])
    write_sheet(
        wb, '目标架构编制矩阵',
        f'目标架构（To-Be）：三大区矩阵 + 双共享中台编制与年化人工成本（{hc["tobe_total"]}.0 FTE）',
        ['目标组织单元', '保留归建', '跨区调岗安家', '转岗入中台', '外部新增补招',
         '目标总编制(FTE)', '目标年化总成本(USD)', '折合CNY(7.10)'],
        mat_rows, [24, 12, 14, 12, 14, 16, 20, 18]
    )

    tr_rows = []
    for s in STAFF:
        if s['action'] in ('跨区调岗安家', '转岗入中台'):
            tr_rows.append([
                s['eid'], s['name'], s['orig_reg'], s['tobe_unit'], s['action'],
                s['route'], s['key_talent'], s['readiness'],
                s['reloc_fee'], s['train_fee'], s['ret_bonus'],
                round(s['reloc_fee'] + s['train_fee'] + s['ret_bonus'], 2)
            ])
    write_sheet(
        wb, '调岗安家与中台转岗明细',
        f'跨区调岗安家（{hc["relocate"]}人）与转岗入中台（{hc["transfer_middle"]}人）费用及留任状态明细',
        ['员工ID', '姓名', '原业务大区', '目标单元', '变更动作', '调岗路线',
         '关键人才', '签约/风险状态', '安家费(USD)', '转岗培训费(USD)', '关键人才留任激励(USD)', '个人过渡总费(USD)'],
        tr_rows, [10, 16, 12, 22, 14, 14, 10, 14, 14, 16, 18, 18]
    )

    nh_rows = [[
        n['nh_id'], n['role'], n['region'], n['func'], n['grade'], n['juris'],
        n['base_m'], f"{n['burden_rate']*100:.0f}%", n['ann_loaded'], n['rec_fee'],
        n['status'], n['note']
    ] for n in NEW_HIRES]
    write_sheet(
        wb, '新设关键岗位补招计划',
        f'目标架构新增关键能力补招计划（{hc["new_hires"]}人，专家级P6）',
        ['补招编号', '岗位名称', '归属大区', '职能大类', '职级', '用工辖区',
         '月薪Base(USD)', '雇主附加率', '年化总成本(USD)', '外部猎头费(USD)', '当前招聘状态', '岗位作用与风控意义'],
        nh_rows, [10, 28, 12, 12, 8, 10, 14, 12, 18, 16, 24, 44]
    )

    sav_rows = [[x[0], x[1], x[2], x[3], round(x[3] * USD_CNY, 2)] for x in SAAS_AGENCY_SAVINGS]
    sav_rows.append(['合计', '全海外三大区', '取消重复平台SaaS订阅与分散代理 retainer 年化节约',
                     STATS['recurring_usd']['saas_agency_saving'],
                     round(STATS['recurring_usd']['saas_agency_saving'] * USD_CNY, 2)])
    write_sheet(
        wb, '协同工具与代理节约',
        '组织整合后取消重复SaaS席位及外包代理年化节约明细',
        ['项目编号', '归属大区', '节约内容说明', '年化节约(USD)', '折合CNY(7.10)'],
        sav_rows, [12, 14, 52, 16, 16]
    )
    wb.save(os.path.join(ATT, '附件02_目标大区矩阵与转岗补招方案.xlsx'))

    # ---------- 附件03 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    sr_rows = [[
        j, f"{BURDEN_RATE[j]*100:.0f}%", r['min_m'], r['sev_per_yr'], r['notice_m'],
        r['fixed_usd'], r['legal_days'], r['desc']
    ] for j, r in SEVERANCE_RULES.items()]
    write_sheet(
        wb, '各辖区法定解约与附加率',
        '各用工法律辖区雇主附加率、法定解约公式与前置协商周期',
        ['用工法律辖区', '雇主社保附加率', '最低解约月数', '每年司龄折算月数', '代通知金月数',
         '固定法务/COBRA费(USD)', '法定协商前置期(天)', '法定解约计算公式'],
        sr_rows, [14, 14, 14, 18, 14, 22, 18, 68]
    )

    rel_rows = [[k, v, round(v * USD_CNY, 2), RESKILL_FEE_RELOCATE, '含机票、搬迁物流、2个月过渡租房及跨州/跨国税务合规登记']
                for k, v in RELOCATION_PKG.items()]
    rel_rows.append(['原地转岗入中台', 0.0, 0.0, RESKILL_FEE_TRANSFER, '跨平台MCC/BM/S&OP系统实操重塑培训费（无安家费）'])
    rel_rows.append(['关键人才留任激励', 0.0, 0.0, 0.0,
                     f"针对保留/转岗/调岗中的关键人才({hc['key_talent_retained']}人)，发放 {RETENTION_BONUS_MONTHS} 个月 Base Salary 锁定奖金"])
    rel_rows.append(['外部补招猎头费', 0.0, 0.0, 0.0,
                     f"针对{hc['new_hires']}名新增补招，按年化 Base Salary × {RECRUIT_FEE_RATE*100:.0f}% 计提"])
    write_sheet(
        wb, '安家培训与留任激励标准',
        '跨区安家包、中台转岗培训、关键人才留任激励与猎头费标准（USD）',
        ['项目/路线', '安家费标准(USD)', '安家费CNY对照', '培训费(USD/人)', '口径说明'],
        rel_rows, [20, 16, 16, 16, 60]
    )

    it_rows = [[x[0], x[1], x[2], x[3], round(x[3] * USD_CNY, 2), x[4]] for x in IT_MIGRATION_COSTS]
    it_rows.append(['合计', 'IT与合规迁移固定费总计', '全海外', cu['it_migration'],
                    round(cu['it_migration'] * USD_CNY, 2), '计入一次性变革总成本'])
    write_sheet(
        wb, '系统与合规迁移预算',
        '一次性IT系统改造与多法域法律文书迁移固定费用预算',
        ['项目编号', '迁移项目名称', '受益范围', '预算金额(USD)', '折合CNY(7.10)', '业务说明'],
        it_rows, [12, 34, 22, 16, 16, 52]
    )
    wb.save(os.path.join(ATT, '附件03_跨境用工合规与解约安家费率表.xlsx'))

    # ---------- 附件04 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    gmv_rows = []
    for reg in REGIONS:
        c = REGION_LTM[reg]
        q1_gmv = round(sum(c['monthly_h1'][m] for m in ('2026-01', '2026-02', '2026-03')), 2)
        h1_gmv = round(sum(c['monthly_h1'].values()), 2)
        ltm_cm = round(c['ltm_gmv'] * c['cm_rate'], 2)
        gmv_rows.append([reg, c['platforms'], c['ltm_gmv'], round(c['ltm_gmv'] * USD_CNY, 2),
                         f"{c['cm_rate']*100:.1f}%", ltm_cm, q1_gmv, h1_gmv])
    gmv_rows.append([
        '海外电商合计', '4大平台全海外矩阵',
        STATS['gmv_baseline']['ltm_gmv_usd'], STATS['gmv_baseline']['ltm_gmv_cny'],
        f"{STATS['gmv_baseline']['weighted_cm_pct']:.2f}%", STATS['gmv_baseline']['ltm_cm_usd'],
        round(sum(sum(REGION_LTM[r]['monthly_h1'][m] for m in ('2026-01', '2026-02', '2026-03')) for r in REGIONS), 2),
        round(sum(sum(REGION_LTM[r]['monthly_h1'].values()) for r in REGIONS), 2),
    ])
    write_sheet(
        wb, '大区GMV与贡献毛利基线',
        '分大区 LTM（2024-11~2025-10）年化 GMV 及 2026 Q1/H1 基线预测（USD）',
        ['大区', '覆盖平台渠道', 'LTM年化GMV(USD)', 'LTM年化GMV折CNY',
         '边际贡献率(含投流物流不含人力)', 'LTM年化贡献毛利(USD)',
         '2026 Q1(3个月)基线GMV', '2026 H1(6个月)基线GMV'],
        gmv_rows, [12, 40, 18, 18, 24, 20, 20, 20]
    )

    m_rows = []
    for m in ('2026-01', '2026-02', '2026-03', '2026-04', '2026-05', '2026-06'):
        na = REGION_LTM['北美大区']['monthly_h1'][m]
        eu = REGION_LTM['欧洲大区']['monthly_h1'][m]
        la = REGION_LTM['拉美大区']['monthly_h1'][m]
        tot = round(na + eu + la, 2)
        m_rows.append([m, 'Q1(3个月窗口)' if m <= '2026-03' else 'Q2(纳入6个月窗口)', na, eu, la, tot, round(tot * USD_CNY, 2)])
    write_sheet(
        wb, '2026H1月度GMV预测明细',
        '2026年1~6月分大区基线 GMV 月度明细（USD，3个月与6个月窗口聚合基准）',
        ['月份', '所属窗口', '北美大区(USD)', '欧洲大区(USD)', '拉美大区(USD)', '月度合计(USD)', '折合CNY(7.10)'],
        m_rows, [12, 22, 16, 16, 16, 18, 18]
    )

    sc_rows = []
    for sid, win, scen, wm, ramp, drops in STRESS_MATRIX:
        sc_rows.append([
            sid, win, scen, wm, f"{ramp*100:.1f}%",
            f"-{drops['北美大区']*100:.1f}%",
            f"-{drops['欧洲大区']*100:.1f}%",
            f"-{drops['拉美大区']*100:.1f}%",
            '集中切换单月冲击大但人力节约提前释放' if wm == 3 else '分批并行平滑单月冲击但节约达产延后'
        ])
    write_sheet(
        wb, '过渡期GMV压力情景参数',
        '3~6个月过渡期 GMV 波动敏感性压力测试参数表（6组情景）',
        ['情景编号', '过渡窗口模式', '压力档位', '过渡月数', '首年净节约综合达产折算',
         '北美GMV波动', '欧洲GMV波动', '拉美GMV波动', '情景机制说明'],
        sc_rows, [16, 18, 12, 10, 22, 14, 14, 14, 44]
    )

    write_sheet(
        wb, '大区业务依赖与单点风险',
        '分大区跨平台协同痛点与过渡执行风险特征',
        ['大区', '跨平台重复痛点', '合规与供应链单点风险说明'],
        [
            ['北美大区', 'Amazon/Shopify/TikTok三端各自投流导致品牌词竞价内耗；三端各自向美西仓与杭州要货造成安全库存冗余。',
             'US州际劳动法灵活（前置期≤15天），6名关键人才全部确认留任，仅1名NY→LA及1名CN→LA需按期发放安家包。'],
            ['欧洲大区', 'DE/UK双税号、独立站与Amazon EU各自维护仓储与站内投放。',
             '德国解约受职工委员会45天法定协商约束且遣散费最高；2名UK→DE关键人才面临跨国签证与高流失风险；NH-02欧洲GPSR/DSA合规官尚未到岗。'],
            ['拉美大区', 'Mercado Libre MX 体量较小但单独配备站内投流与墨城仓接口。',
             '墨西哥联邦劳动法解约补偿极高（3月+服务年资），直接压降供应链接口后墨城本地仅余1名合规专员且CN→MX调岗尚待签约，易产生单点断档风险。'],
        ], [12, 52, 62]
    )
    wb.save(os.path.join(ATT, '附件04_大区GMV基线与过渡期业务数据.xlsx'))

    # ---------- 附件05 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    rules = [
        ['ORG-01', '核心编制与管理跨度口径',
         f'现状FTE={hc["asis_total"]}.0；总压降FTE(Gross)=冗余优化解约人数；净FTE变化=总压降-外部新增补招；目标FTE={hc["asis_total"]}-总压降+补招。管理跨度=非管理岗(P4-P6)÷管理岗(M1-M3)。',
         '区分Gross压降与Net压降'],
        ['ORG-02', '一次性变革总成本构成',
         '一次性总成本 = 法定解约成本(基础解约金+代通知金+固定法务/COBRA费) + 跨区安家费 + 转岗与适应培训费 + 关键人才留任激励(1.5月Base) + 新岗猎头费(20%年Base) + IT与合规系统迁移固定费。',
         '全部以USD核算，严禁漏项'],
        ['ORG-03', '年化净节约与回本周期(Payback)',
         '年化毛节约 = 优化人员年化总包 + 取消重复SaaS/代理费；稳态年化净节约 = 年化毛节约 - 新增补招年化总包；静态Payback(月) = 一次性总成本 ÷ (稳态年化净节约÷12)。',
         '稳态口径与首年动态口径并列'],
        ['ORG-04', '3~6个月GMV波动压力测试与动态Payback',
         '过渡期贡献毛利损失 = Σ(大区窗口基线GMV × 大区GMV跌幅% × 大区边际贡献率)；首年达产净节约 = 稳态年化净节约 × 达产折算(3个月=82.5% / 6个月=75.0%)；首年全口径净影响 = 首年达产净节约 - 一次性总成本 - 过渡期贡献毛利损失；动态Payback(月) = (一次性总成本 + 过渡期贡献毛利损失) ÷ (稳态年化净节约÷12)。',
         '6组情景全量测算+临界跌幅'],
        ['ORG-05', '双币对照与汇率基准',
         f'所有原始台账与测算均以USD为主口径；人民币对照统一采用固定基准汇率 USD/CNY = {USD_CNY:.2f}，不采用浮动即期汇率。',
         'Brand Bible 锚点 7.10'],
        ['ORG-06', '分大区放行风险闸门（Go/No-Go）',
         '每大区评估4项定量闸门：G1关键人才留任确认率(≥85%绿/[65%,85%)黄/<65%红)；G2法定协商周期与强合规补招阻塞(≤20天且无阻塞绿/(20,30]天黄/>30天或合规补招未到岗红)；G3本地现场已确认非CN-HZ合规与供应链接口备份人数(≥3绿/1~2黄/0红)；G4 3个月极端压力贡献毛利损失÷区域直接年化净节约(<30%绿/[30%,80%)黄/≥80%红)。一票红灯即暂缓(HOLD)，无红有黄为有条件放行(CONDITIONAL GO)，全绿为直接放行(GO)。',
         '决定Wave 1/Wave 2节奏'],
        ['ORG-07', '区域直接净节约归因口径',
         '测算分大区G4及单区Payback时，区域直接净节约 = 该区优化人员年化总包 + 该区SaaS节约 - 该区新增补招年化总包；IT系统固定迁移费归属全公司公共投资，不强行摊入单区。',
         '区域测算唯一分摊口径'],
        ['ORG-08', '海外团队与T8国内门店边界声明',
         f'本题严格限定为棉朵BloomBaby海外电商团队{hc["asis_total"]}名员工（Amazon/Shopify/TikTok/Mercado Libre），按多法域用工与大区GMV评估；不包含国内直营门店（SH-S01/CD-S01/SZ-P01）或国内O2O履约中台，与T8彻底区隔。',
         '防止国内外口径混用'],
    ]
    write_sheet(wb, '评估规则总表', '海外组织变革评估规则 ORG-01~08（唯一口径）',
                ['规则编号', '规则名称', '规则正文与公式', '执行要点'], rules, [12, 26, 98, 24])

    gate_def = [
        ['G1', '关键人才留任确认率', '区域已确认留任/转岗关键人才 ÷ 区域总关键人才', '≥ 85.0%', '[65.0%, 85.0%)', '< 65.0%'],
        ['G2', '法定合规前置与补招就绪', '区域解约最长法定前置期(天) & 强合规补招状态', '≤20天且无强合规阻塞', '(20,30]天且无阻塞', '>30天或合规补招未到岗'],
        ['G3', '本地现场合规与供应链备份', '本地现场已确认非CN-HZ的合规+供应链接口人数', '≥ 3 人', '1 ~ 2 人', '0 人'],
        ['G4', '极端压力损失/区域净节约', '3M极端情景贡献毛利损失 ÷ 区域直接年化净节约', '< 30.0%', '[30.0%, 80.0%)', '≥ 80.0%'],
    ]
    write_sheet(wb, '风险闸门阈值表', 'ORG-06 分大区四维放行闸门阈值矩阵',
                ['闸门编号', '指标名称', '计算口径', '绿灯(GO)', '黄灯(有条件)', '红灯(暂缓)'],
                gate_def, [12, 26, 46, 20, 20, 26])

    wb.save(os.path.join(ATT, '附件05_组织影响评估规则与风险闸门口径.xlsx'))


def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    hc = STATS['headcount']
    cu = STATS['costs_usd']
    ru = STATS['recurring_usd']
    rc = STATS['recurring_cny']
    gb = STATS['gmv_baseline']
    red = STATS['redundancy_by_cat']
    s1 = next(x for x in STATS['stress_tests'] if x['sid'] == 'S1-3M-Base')
    s3 = next(x for x in STATS['stress_tests'] if x['sid'] == 'S3-3M-Severe')
    s4 = next(x for x in STATS['stress_tests'] if x['sid'] == 'S4-6M-Base')
    s6 = next(x for x in STATS['stress_tests'] if x['sid'] == 'S6-6M-Severe')

    # ---------- Sheet 1: 评估执行总览 ----------
    ov_rows = [
        ['组织规模与层级', '现状在册总人数 (As-Is)', f"{hc['asis_total']} 人", '-', '4大平台垂直BU（Amazon/Shopify/TikTok/Mercado Libre）'],
        ['组织规模与层级', '冗余优化压降 (Gross FTE)', f"-{hc['gross_reduction']} 人", '-',
         f"重复投放{red['重复广告投放']['count']} + 供应链冗余{red['供应链接口冗余']['count']} + 重复BU管理{red['重复BU管理']['count']}"],
        ['组织规模与层级', '外部新增关键补招', f"+{hc['new_hires']} 人", '-', 'NH-01北美归因FP&A / NH-02欧洲GPSR合规 / NH-03拉美供应链'],
        ['组织规模与层级', '目标编制 (To-Be) 与净压降', f"{hc['tobe_total']} 人 (净-{hc['net_reduction']})", '-',
         f"净压降比例 {hc['net_reduction']/hc['asis_total']*100:.1f}%；中台{hc['transfer_middle']}人+调岗{hc['relocate']}人"],
        ['组织规模与层级', '管理层与Span of Control', f"{hc['asis_managers']}→{hc['tobe_managers']}人 / {hc['asis_span']}→{hc['tobe_span']}", '-',
         f"汇报层级由 {hc['layers_asis']}层 压减至 {hc['layers_tobe']}层"],
        ['稳态财务影响', '现状年化人工总成本', ru['asis_payroll'], rc['asis_payroll'], f'{hc["asis_total"]}人含各辖区雇主社保福利附加'],
        ['稳态财务影响', '目标年化人工总成本', ru['tobe_payroll'], rc['tobe_payroll'], f'保留+转岗+调岗+{hc["new_hires"]}名补招合计'],
        ['稳态财务影响', '年化净人力成本节约', ru['net_fte_saving'], rc['net_fte_saving'],
         f"优化{hc['gross_reduction']}人释放${ru['sep_payroll_saving']:,.2f} - {hc['new_hires']}名补招${ru['newhire_payroll_cost']:,.2f}"],
        ['稳态财务影响', '取消重复SaaS与外包代理节约', ru['saas_agency_saving'], round(ru['saas_agency_saving']*USD_CNY, 2), '三大区重复投放工具与外包retainer合并'],
        ['稳态财务影响', '稳态年化总净节约 (Net)', ru['net_annual_saving'], rc['net_annual_saving'], 'ORG-03稳态口径（不含一次性过渡支出）'],
        ['稳态财务影响', '海外业务营业利润(EBIT)改善', f"${gb['ebit_before_usd']:,.2f} → ${gb['ebit_after_usd']:,.2f}",
         round((gb['ebit_after_usd']-gb['ebit_before_usd'])*USD_CNY, 2),
         f"EBIT率由 {gb['ebit_before_pct']:.2f}% 提升至 {gb['ebit_after_pct']:.2f}%（LTM GMV ${gb['ltm_gmv_usd']:,.0f}）"],
        ['一次性过渡成本', '一次性变革总成本', cu['one_time_total'], STATS['costs_cny']['one_time_total'], '解约合规+安家+培训+关键留任+猎头+IT迁移'],
        ['回本周期与压力', '静态回本周期 (Payback)', f"{ru['static_payback_months']} 个月", '-', '一次性总成本 ÷ (稳态年化总净节约÷12)'],
        ['回本周期与压力', '3个月基准切换首年净收益 / 动态Payback', f"${s1['y1_net_impact']:,.2f} / {s1['dyn_payback']}月",
         round(s1['y1_net_impact']*USD_CNY, 2), f"含3M基准GMV损失${s1['lost_gmv']:,.2f}(毛利损失${s1['lost_cm']:,.2f})"],
        ['回本周期与压力', '3个月极端压力首年净收益 / 动态Payback', f"${s3['y1_net_impact']:,.2f} / {s3['dyn_payback']}月",
         round(s3['y1_net_impact']*USD_CNY, 2), f"含3M极端GMV损失${s3['lost_gmv']:,.2f}(毛利损失${s3['lost_cm']:,.2f})"],
        ['回本周期与压力', '6个月基准切换首年净收益 / 动态Payback', f"${s4['y1_net_impact']:,.2f} / {s4['dyn_payback']}月",
         round(s4['y1_net_impact']*USD_CNY, 2), f"含6M基准GMV损失${s4['lost_gmv']:,.2f}(毛利损失${s4['lost_cm']:,.2f})"],
        ['回本周期与压力', '6个月极端压力首年净收益 / 动态Payback', f"${s6['y1_net_impact']:,.2f} / {s6['dyn_payback']}月",
         round(s6['y1_net_impact']*USD_CNY, 2), f"含6M极端GMV损失${s6['lost_gmv']:,.2f}(毛利损失${s6['lost_cm']:,.2f})"],
    ]
    for reg in REGIONS:
        g = STATS['region_gates'][reg]
        ov_rows.append(['分大区放行闸门', f"{reg}放行结论", g['overall'], '-', g['wave']])

    write_sheet(
        wb, '评估执行总览',
        f'棉朵BloomBaby 海外电商组织变革影响评估执行总览（基准 {EVAL_DATE}，USD主口径 / CNY 7.10对照）',
        ['评估模块', '核心指标', 'USD/主口径数值', 'CNY对照(7.10)', '口径与业务说明'],
        ov_rows, [18, 34, 30, 20, 58]
    )

    # ---------- Sheet 2: 74人迁移与冗余压降明细 ----------
    m_rows = []
    for s in STAFF:
        m_rows.append([
            s['eid'], s['name'], s['bu'], s['orig_reg'], s['func'], s['grade'], s['juris'],
            s['tenure'], s['ann_loaded'], s['key_talent'], s['readiness'], s['tobe_unit'],
            s['action'], s['red_cat'], s['route'], s['sev_total'], s['reloc_fee'],
            s['train_fee'], s['ret_bonus'], s['one_time'], round(s['one_time']*USD_CNY, 2)
        ])
    for n in NEW_HIRES:
        m_rows.append([
            n['nh_id'], n['role'], '外部补招', n['region'], n['func'], n['grade'], n['juris'],
            0.0, n['ann_loaded'], '是', n['status'], n['region'],
            '外部新增补招', '无', '外部入职', 0.0, 0.0, 0.0, 0.0, n['rec_fee'], round(n['rec_fee']*USD_CNY, 2)
        ])
    write_sheet(
        wb, '74人迁移与冗余压降明细',
        f'{hc["asis_total"]}名在册员工迁移映射与{hc["new_hires"]}名新增补招明细（含个人年化成本与一次性变革支出）',
        ['编号', '姓名/岗位', '原BU/来源', '大区', '职能', '职级', '辖区', '司龄',
         '年化总成本(USD)', '关键人才', '就绪状态', '目标归属', '变更动作', '冗余类别',
         '调岗路线', '解约合规费', '安家费', '培训费', '留任激励', '个人一次性费用(USD)', '折合CNY'],
        m_rows, [10, 22, 16, 12, 12, 7, 9, 8, 16, 9, 14, 20, 14, 15, 13, 13, 11, 10, 11, 18, 16]
    )

    # ---------- Sheet 3: 一次性合规解约与调岗成本测算 ----------
    c_rows = [
        ['1. 法定解约与合规成本', '基础解约金（按各辖区司龄公式）', cu['sev_comp'], round(cu['sev_comp']*USD_CNY, 2), f"{cu['sev_comp']/cu['one_time_total']*100:.1f}%", f'覆盖{hc["gross_reduction"]}名冗余优化人员'],
        ['1. 法定解约与合规成本', '法定代通知金', cu['notice_comp'], round(cu['notice_comp']*USD_CNY, 2), f"{cu['notice_comp']/cu['one_time_total']*100:.1f}%", 'US 0.5月 / UK 1月 / DE 2月 / CN 1月'],
        ['1. 法定解约与合规成本', 'COBRA医疗补贴与本地法务/公证费', cu['legal_fee'], round(cu['legal_fee']*USD_CNY, 2), f"{cu['legal_fee']/cu['one_time_total']*100:.1f}%", '含DE职工委员会律师费与MX劳工局公证'],
        ['1. 法定解约与合规成本', f'【小计】合规解约总成本 ({hc["gross_reduction"]}人)', cu['sev_total'], STATS['costs_cny']['sev_total'], f"{cu['sev_total']/cu['one_time_total']*100:.1f}%",
         f"重复投放{red['重复广告投放']['count']} + 供应链冗余{red['供应链接口冗余']['count']} + 重复管理{red['重复BU管理']['count']}"],
        ['2. 调岗与人才锁定成本', f'跨区调岗安家费 ({hc["relocate"]}人)', cu['relocation'], round(cu['relocation']*USD_CNY, 2), f"{cu['relocation']/cu['one_time_total']*100:.1f}%", 'NY→LA / CN→LA / UK→DE×2 / CN→MX'],
        ['2. 调岗与人才锁定成本', f'中台转岗与调岗培训费 ({hc["transfer_middle"]+hc["relocate"]}人)', cu['training'], round(cu['training']*USD_CNY, 2), f"{cu['training']/cu['one_time_total']*100:.1f}%",
         f"{hc['transfer_middle']}名转中台×$1,800 + {hc['relocate']}名调岗×$2,400"],
        ['2. 调岗与人才锁定成本', f'关键人才留任锁定激励 ({hc["key_talent_retained"]}人)', cu['retention_bonus'], round(cu['retention_bonus']*USD_CNY, 2), f"{cu['retention_bonus']/cu['one_time_total']*100:.1f}%",
         f"保留/转岗/调岗中{hc['key_talent_retained']}名关键人才×1.5月Base"],
        ['3. 补招与系统迁移成本', f'新增关键岗外部猎头费 ({hc["new_hires"]}人)', cu['recruiting'], round(cu['recruiting']*USD_CNY, 2), f"{cu['recruiting']/cu['one_time_total']*100:.1f}%", 'NH-01/02/03年化Base×20%'],
        ['3. 补招与系统迁移成本', 'IT系统重构与多法域文书修订固定费', cu['it_migration'], round(cu['it_migration']*USD_CNY, 2), f"{cu['it_migration']/cu['one_time_total']*100:.1f}%", '广告MCC重构+ERP分仓升级+多法域合同'],
        ['总计', '一次性变革总成本合计', cu['one_time_total'], STATS['costs_cny']['one_time_total'], '100.0%', 'ORG-02全口径一次性支出'],
    ]
    write_sheet(
        wb, '一次性合规解约与调岗成本测算',
        '一次性变革成本结构拆解与多法域合规解约测算（USD + CNY 7.10）',
        ['成本大类', '成本明细项', '金额(USD)', '折合CNY(7.10)', '占总成本比', '核算说明'],
        c_rows, [22, 36, 16, 16, 12, 52]
    )

    # ---------- Sheet 4: 3至6月GMV波动压力测试与Payback ----------
    st_rows = []
    for st in STATS['stress_tests']:
        st_rows.append([
            st['sid'], st['window'], st['scenario'], st['months'],
            f"{st['y1_ramp']*100:.1f}%",
            st['base_gmv'], st['lost_gmv'], f"-{st['lost_gmv_pct']:.2f}%",
            st['lost_cm'], round(st['lost_cm']*USD_CNY, 2),
            st['y1_realized_saving'], cu['one_time_total'],
            st['y1_net_impact'], round(st['y1_net_impact']*USD_CNY, 2),
            st['dyn_payback'], f"{st['break_even_y1_pct']:.2f}%"
        ])
    write_sheet(
        wb, '3至6月GMV波动压力测试与Payback',
        '3个月集中切换 vs 6个月分阶段切换 GMV 敏感性压力测试与Payback测算',
        ['情景ID', '过渡窗口模式', '压力档位', '月数', '首年达产折算',
         '窗口基线GMV(USD)', '受损GMV(USD)', '综合GMV跌幅',
         '贡献毛利损失(USD)', '毛利损失CNY', '首年达产净节约(USD)',
         '一次性总成本(USD)', '首年全口径净影响(USD)', '首年净影响CNY',
         '动态Payback(月)', '首年盈亏临界跌幅'],
        st_rows, [14, 16, 12, 7, 13, 17, 15, 13, 17, 15, 18, 17, 19, 16, 15, 16]
    )

    # ---------- Sheet 5: 分大区放行风险闸门与处置路径 ----------
    g_rows = []
    for reg in REGIONS:
        g = STATS['region_gates'][reg]
        g_rows.append([
            reg, g['asis_hc'], g['separate'], g['new_hires'],
            g['net_save_usd'], g['onetime_usd'], g['payback_months'],
            f"{g['g1_kt_confirmed']}/{g['g1_kt_total']} ({g['g1_rate_pct']:.1f}%) [{g['g1_light']}]",
            f"{g['g2_max_legal_days']}天 / 合规补招阻塞:{'是' if g['g2_comp_blocked'] else '否'} [{g['g2_light']}]",
            f"{g['g3_local_iface_cnt']}人 [{g['g3_light']}]",
            f"${g['g4_sev_lost_cm']:,.2f} / {g['g4_ratio_pct']:.1f}% [{g['g4_light']}]",
            g['overall'], g['wave']
        ])
    write_sheet(
        wb, '分大区放行风险闸门与处置路径',
        '分大区四维风险闸门（G1~G4）评估结果与分阶段实施路径（ORG-06）',
        ['大区', '现状人数', '压降人数', '补招人数', '区域直接年化净节约(USD)',
         '区域直接一次性成本(USD)', '区域单区Payback(月)',
         'G1 关键人才留任确认率', 'G2 法定协商周期与合规阻塞',
         'G3 本地合规与供应链备份', 'G4 3M极端损失/区域净节约',
         '综合闸门结论', '推荐放行节奏与缓释动作'],
        g_rows, [12, 10, 10, 10, 22, 22, 17, 24, 28, 18, 24, 28, 42]
    )

    # ---------- Sheet 6: 规则口径与数据血缘说明 ----------
    cal_rows = [
        ['ORG-01 编制与Span', f"As-Is {hc['asis_total']}人(管理{hc['asis_managers']}/跨度{hc['asis_span']}) → Gross压降{hc['gross_reduction']} + 补招{hc['new_hires']} → To-Be {hc['tobe_total']}人(净-{hc['net_reduction']}，管理{hc['tobe_managers']}/跨度{hc['tobe_span']})", '附件01/附件02'],
        ['ORG-02 一次性总成本', f"解约${cu['sev_total']:,.2f} + 安家${cu['relocation']:,.2f} + 培训${cu['training']:,.2f} + 留任激励${cu['retention_bonus']:,.2f} + 猎头${cu['recruiting']:,.2f} + IT迁移${cu['it_migration']:,.2f} = ${cu['one_time_total']:,.2f}", '附件01/02/03'],
        ['ORG-03 稳态净节约与Payback', f"年化净人力节约${ru['net_fte_saving']:,.2f} + 取消SaaS/代理${ru['saas_agency_saving']:,.2f} = ${ru['net_annual_saving']:,.2f}/年；静态Payback = {ru['static_payback_months']}月", '附件01/02/05'],
        ['ORG-04 GMV敏感性压力', '3个月窗口达产82.5% vs 6个月窗口达产75.0%；受损贡献毛利=受损GMV×大区边际贡献率（北美22%/欧洲20%/拉美18%）', '附件04/05'],
        ['ORG-05 汇率锚点', f"USD主口径，CNY对照严格按 USD/CNY = {USD_CNY:.2f} 折算", 'Brand Bible / 附件05'],
        ['ORG-06 分大区闸门', '北美四绿放行；拉美G1/G2/G3/G4黄灯有条件放行（先切投流暂留接口）；欧洲G1/G2红灯暂缓至Wave 2 Q2', '附件01/03/04/05'],
        ['ORG-08 与T8口径区隔', f'仅覆盖棉朵BloomBaby海外{hc["asis_total"]}名跨境人员（USD主口径、多法域解约、平台→大区矩阵），不含国内直营门店与T8国内CNY方案', '附件01/05'],
    ]
    write_sheet(
        wb, '规则口径与数据血缘说明',
        '评估口径、公式字典、数据血缘与边界声明',
        ['口径规则项', '计算公式与实测核心结论', '数据依据来源'],
        cal_rows, [24, 92, 24]
    )

    wb.save(os.path.join(DEL, '海外电商组织变革影响评估报告.xlsx'))


def main():
    generate_attachments()
    generate_deliverable()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(STATS, f, ensure_ascii=False, indent=2)
        f.write('\n')

    print('generated attachments=5 deliverables=1 stats=', sp)
    print('HC:', json.dumps(STATS['headcount'], ensure_ascii=False))
    print('BY_TOBE_UNIT:', json.dumps(STATS['by_tobe_unit'], ensure_ascii=False))
    print('RED_CAT:', json.dumps(STATS['redundancy_by_cat'], ensure_ascii=False))
    print('BY_JURIS_SEP:', json.dumps(STATS['by_juris_sep'], ensure_ascii=False))
    print('COSTS_USD:', json.dumps(STATS['costs_usd'], ensure_ascii=False))
    print('RECURRING_USD:', json.dumps(STATS['recurring_usd'], ensure_ascii=False))
    print('GMV_BASE:', json.dumps(STATS['gmv_baseline'], ensure_ascii=False))
    for st in STATS['stress_tests']:
        print(st['sid'], 'base_gmv=', st['base_gmv'], 'lost_gmv=', st['lost_gmv'], 'lost_cm=', st['lost_cm'],
              'y1_save=', st['y1_realized_saving'], 'y1_net=', st['y1_net_impact'],
              'dyn_pb=', st['dyn_payback'], 'be_pct=', st['break_even_y1_pct'])
    for r, g in STATS['region_gates'].items():
        print('GATE', r, g)


if __name__ == '__main__':
    main()
