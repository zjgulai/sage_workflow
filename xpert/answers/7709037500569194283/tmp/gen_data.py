#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037500569194283 设计零售岗位体系（P2 meta_hit=false）
# 场景：棉朵BloomBaby海外多平台电商与跨境本地化运营岗位体系及RACI权责矩阵设计
# 覆盖：Amazon US/EU、Shopify独立站、TikTok Shop US/UK、Mercado Libre MX 4大海外区域
#      + 杭州总部供应链与商品中台，共16个核心岗位、34名现有人岗员工、20项核心业务活动。
# 口径：USD主口径 + USD/CNY=7.10对照；与T6国内直营门店职级晋升体系彻底区分。
# 产出：attachments 5份 + deliverables 1份（7 sheet）+ tmp/stats.json。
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

TID = '7709037500569194283'
BASE_DATE = '2025-11-01'
LTM_WINDOW = '2024-11~2025-10'
FX_USD_CNY = 7.10
ADJ_BUDGET_CAP_PCT = 0.05  # 存量年度固薪调薪预算池上限=现有人力固薪总额的5.0%

MONTHS = [
    '2024-11', '2024-12', '2025-01', '2025-02', '2025-03', '2025-04',
    '2025-05', '2025-06', '2025-07', '2025-08', '2025-09', '2025-10',
]

# ============================================================
# 1. 品牌真实SKU主表子集（源自棉朵BloomBaby SKU总表，共27个主SKU）
# ============================================================
SKUS_MASTER = [
    ('BB-1000', '轻便婴儿车', '出行', '婴儿车', 199.0),
    ('BB-1100', '双人折叠婴儿车', '出行', '婴儿车', 289.0),
    ('CS-200', '提篮式安全座椅', '出行', '安全座椅', 139.0),
    ('MB-300', '新生儿提篮', '出行', '提篮', 119.0),
    ('HT-01', '婴儿背带', '出行', '背带', 34.9),
    ('NB-DB01', '纸尿裤日用NB', '消耗品', '纸尿裤', 9.9),
    ('NB-DB02', '纸尿裤夜用NB+', '消耗品', '纸尿裤', 11.9),
    ('NB-Pull', '拉拉裤NB', '消耗品', '纸尿裤', 12.9),
    ('FW-80', '婴儿湿巾80抽', '消耗品', '湿巾', 4.9),
    ('BF-150', '防胀气奶瓶150ml', '喂养', '奶瓶', 8.9),
    ('BF-250', '防胀气奶瓶250ml', '喂养', '奶瓶', 9.9),
    ('FM-02', '辅食料理机', '喂养', '辅食电器', 69.0),
    ('SC-250', '吸管杯250ml', '喂养', '学饮杯', 12.9),
    ('PT-03', '恒温水壶1.5L', '喂养', '水具', 32.9),
    ('BS-4P', '婴儿床品4件套', '家居', '床品', 39.9),
    ('CM-90', '护脊婴儿床垫90×190', '家居', '床垫', 99.0),
    ('MP-60', '隔尿床笠60×80', '家居', '床品', 10.9),
    ('NP-01', '婴儿床围护栏', '家居', '安全护栏', 44.9),
    ('SW-01', '防惊跳睡袋', '家居', '睡袋', 27.9),
    ('BS-300', '二类婴儿洗发沐浴', '洗护', '洗护', 8.9),
    ('CM-50', '护臀膏50ml', '洗护', '护肤', 7.9),
    ('TK-100', '早教积木100pcs', '玩具', '益智玩具', 24.9),
    ('SW-60', '婴儿感统球60cm', '玩具', '感统玩具', 19.9),
    ('TK-Xmas', '圣诞主题积木', '玩具', '益智玩具', 34.9),
    ('TP-02', '婴儿体温计额温枪', '健康', '监测', 29.9),
    ('BB-Rain', '婴儿车雨罩', '配件', '雨具', 14.9),
    ('CM-Winter', '加厚连体睡衣NB', '服饰', '服饰', 22.9),
]
SKU_INFO = {s[0]: s for s in SKUS_MASTER}

# ============================================================
# 2. 4大海外区域与6大平台站点原始经营参数
# ============================================================
SITES = [
    dict(
        site='Amazon US', region='Amazon US/EU', ltm_gmv=4080000.0,
        target_2026_gmv=4800000.0, target_2026_skus=26, avg_ticket=58.0,
        refund_rate=0.042, ops_role='POS-06', complexity='高（FBA+VC双轨/CPC认证）',
        skus=[s[0] for s in SKUS_MASTER[:24]],  # 24 SKU
    ),
    dict(
        site='Amazon EU (DE/UK)', region='Amazon US/EU', ltm_gmv=2040000.0,
        target_2026_gmv=2550000.0, target_2026_skus=22, avg_ticket=62.0,
        refund_rate=0.048, ops_role='POS-06', complexity='极高（EPR/VAT/CE多国合规）',
        skus=[s[0] for s in (SKUS_MASTER[:17] + SKUS_MASTER[24:27])],  # 20 SKU（含季节款3个）
    ),
    dict(
        site='Shopify DTC', region='Shopify独立站', ltm_gmv=2400000.0,
        target_2026_gmv=2880000.0, target_2026_skus=25, avg_ticket=72.0,
        refund_rate=0.036, ops_role='POS-10', complexity='中（Meta/Google引流+EDM复购）',
        skus=[s[0] for s in SKUS_MASTER[:22]],  # 22 SKU
    ),
    dict(
        site='TikTok Shop US', region='TikTok Shop US/UK', ltm_gmv=1850000.0,
        target_2026_gmv=2750000.0, target_2026_skus=20, avg_ticket=34.0,
        refund_rate=0.055, ops_role='POS-13', complexity='高（达人高频测品+本地直播）',
        skus=[s[0] for s in SKUS_MASTER[4:19]],  # 15 SKU
    ),
    dict(
        site='TikTok Shop UK', region='TikTok Shop US/UK', ltm_gmv=950000.0,
        target_2026_gmv=1450000.0, target_2026_skus=16, avg_ticket=31.0,
        refund_rate=0.051, ops_role='POS-13', complexity='高（UK内容电商+本地合规）',
        skus=[s[0] for s in SKUS_MASTER[5:18]],  # 13 SKU
    ),
    dict(
        site='Mercado Libre MX', region='Mercado Libre MX', ltm_gmv=1280000.0,
        target_2026_gmv=1600000.0, target_2026_skus=20, avg_ticket=38.0,
        refund_rate=0.045, ops_role='POS-15', complexity='高（NOM清关+RFC税务+西语服务）',
        skus=[s[0] for s in SKUS_MASTER[3:21]],  # 18 SKU
    ),
]

REGION_ORDER = ['Amazon US/EU', 'Shopify独立站', 'TikTok Shop US/UK', 'Mercado Libre MX']

# 月度季节系数（体现黑五11月、圣诞12月、夏季7-8月耗材季、9月开学/换季）
MONTH_WEIGHTS = [1.22, 1.30, 0.88, 0.78, 0.90, 0.92, 0.96, 0.98, 1.02, 1.00, 1.01, 1.03]

# ============================================================
# 3. 16个核心岗位定义与USD宽带薪酬矩阵（不含派生HC与人均指标，均由脚本重算）
# ============================================================
ROLES = [
    # 杭州总部供应链与商品中台（4岗）
    dict(pos='POS-01', name='海外电商总负责人（海外运营总监）', block='杭州总部中台',
         region='全海外4区统筹', location='杭州总部', seq='M管理序列', grade='M3',
         report_to='品牌CEO', p25=84000, p50=100000, p75=118000, pmax=132000,
         span_type='非直接SKU管理（全盘P&L统筹）', sku_cap=None, gmv_base=None,
         duty='统筹4大海外区域战略目标、年度预算、全球定价红线及跨区资源调配'),
    dict(pos='POS-02', name='跨境商品企划与定价专家', block='杭州总部中台',
         region='全海外4区统筹', location='杭州总部', seq='P商品序列', grade='P6',
         report_to='POS-01', p25=46000, p50=55000, p75=65000, pmax=74000,
         span_type='全盘主SKU企划', sku_cap=15, gmv_base=5000000.0,
         duty='主导全球母婴新品立项、跨平台SKU生命周期规划与毛利底价红线（≥45%）制定'),
    dict(pos='POS-03', name='海外仓与FBA补货计划主管', block='杭州总部中台',
         region='全海外4区统筹', location='杭州总部', seq='P供应链序列', grade='P5',
         report_to='POS-01', p25=32000, p50=38000, p75=45000, pmax=51000,
         span_type='全海外站点-SKU补货节点', sku_cap=32, gmv_base=3500000.0,
         duty='负责杭州总仓至FBA美西/欧洲/墨西哥Full仓头程补货计划与安全库存周转'),
    dict(pos='POS-04', name='跨境产品安全与质检中台专员', block='杭州总部中台',
         region='全海外4区统筹', location='杭州总部', seq='P合规序列', grade='P5',
         report_to='POS-01', p25=30000, p50=36000, p75=42000, pmax=48000,
         span_type='非直接SKU管理（出厂安全基准）', sku_cap=None, gmv_base=None,
         duty='负责出厂CPSC/CE/NOM基础检测归档、全球产品安全召回预案与中台质检标准'),

    # Amazon US/EU 区域运营与合规团队（4岗）
    dict(pos='POS-05', name='Amazon US/EU 区域运营经理', block='Amazon US/EU',
         region='Amazon US/EU', location='北美/欧洲本地', seq='M管理序列', grade='M2',
         report_to='POS-01', p25=95000, p50=112000, p75=132000, pmax=148000,
         span_type='非直接SKU管理（区域经营统筹）', sku_cap=None, gmv_base=None,
         duty='统筹Amazon US与EU(DE/UK)自营及VC业务目标、红线内促销决策与团队管理'),
    dict(pos='POS-06', name='Amazon 店铺运营专员', block='Amazon US/EU',
         region='Amazon US/EU', location='北美/欧洲本地', seq='P运营序列', grade='P5',
         report_to='POS-05', p25=56000, p50=66000, p75=78000, pmax=88000,
         span_type='Amazon站点-SKU', sku_cap=10, gmv_base=1300000.0,
         duty='负责Amazon US/EU Listing优化、VC/FBA库容预警响应与站内促销执行'),
    dict(pos='POS-07', name='Amazon 站内广告投放专家', block='Amazon US/EU',
         region='Amazon US/EU', location='北美/欧洲本地', seq='P营销序列', grade='P6',
         report_to='POS-05', p25=70000, p50=82000, p75=96000, pmax=108000,
         span_type='非直接SKU管理（PPC/DSP投放）', sku_cap=None, gmv_base=None,
         duty='负责Amazon Sponsored Ads与DSP预算分配、关键词竞价与TACOS效率优化'),
    dict(pos='POS-08', name='欧美本地税务与准入合规专员', block='Amazon US/EU',
         region='Amazon US/EU', location='欧洲/北美本地', seq='P合规序列', grade='P6',
         report_to='POS-05', p25=74000, p50=86000, p75=100000, pmax=112000,
         span_type='非直接SKU管理（本地EPR/VAT合规）', sku_cap=None, gmv_base=None,
         duty='负责欧盟EPR/VAT申报、美国CPC/FDA标签本地准入审核与平台合规申诉'),

    # Shopify 独立站本地增长与体验团队（3岗）
    dict(pos='POS-09', name='Shopify 独立站运营主管', block='Shopify独立站',
         region='Shopify独立站', location='北美本地', seq='M管理序列', grade='M1',
         report_to='POS-01', p25=78000, p50=92000, p75=108000, pmax=122000,
         span_type='非直接SKU管理（独立站经营统筹）', sku_cap=None, gmv_base=None,
         duty='统筹Shopify欧美DTC独立站增长、站内动线转化规划与品牌私域会员运营'),
    dict(pos='POS-10', name='DTC 独立站转化与留存运营专员', block='Shopify独立站',
         region='Shopify独立站', location='北美本地', seq='P运营序列', grade='P5',
         report_to='POS-09', p25=54000, p50=64000, p75=75000, pmax=85000,
         span_type='Shopify站点-SKU', sku_cap=10, gmv_base=750000.0,
         duty='负责独立站商品落地页CRO、A/B测试、套装搭配销售与EDM邮件留存复购'),
    dict(pos='POS-11', name='独立站海外效果投放专员', block='Shopify独立站',
         region='Shopify独立站', location='北美本地', seq='P营销序列', grade='P5',
         report_to='POS-09', p25=58000, p50=68000, p75=80000, pmax=90000,
         span_type='非直接SKU管理（Meta/Google投放）', sku_cap=None, gmv_base=None,
         duty='负责Meta/Google Ads拉新与再营销投放、素材测试与独立站全站ROAS达成'),

    # TikTok Shop US/UK 本地内容与直播团队（3岗）
    dict(pos='POS-12', name='TikTok Shop 区域直播运营主管', block='TikTok Shop US/UK',
         region='TikTok Shop US/UK', location='北美/英国本地', seq='M管理序列', grade='M1',
         report_to='POS-01', p25=75000, p50=88000, p75=104000, pmax=118000,
         span_type='非直接SKU管理（内容电商统筹）', sku_cap=None, gmv_base=None,
         duty='统筹TikTok Shop US/UK达人生态政策、红线内佣金梯度授权与本地直播排期'),
    dict(pos='POS-13', name='海外达人建联与短视频运营专员', block='TikTok Shop US/UK',
         region='TikTok Shop US/UK', location='北美/英国本地', seq='P营销序列', grade='P5',
         report_to='POS-12', p25=52000, p50=62000, p75=73000, pmax=82000,
         span_type='TikTok站点-SKU', sku_cap=8, gmv_base=750000.0,
         duty='负责英美母婴垂类达人BD、样品履约追踪、佣金议价与爆款短视频脚本共创'),
    dict(pos='POS-14', name='本地自播间场控与主播运营专员', block='TikTok Shop US/UK',
         region='TikTok Shop US/UK', location='北美/英国本地', seq='P运营序列', grade='P4',
         report_to='POS-12', p25=42000, p50=50000, p75=58000, pmax=65000,
         span_type='非直接SKU管理（自播间现场执行）', sku_cap=None, gmv_base=None,
         duty='负责美东/伦敦自播间排班、货盘口播节奏控制与直播间即时互动转化'),

    # Mercado Libre MX 拉美本地运营与关务合规团队（2岗）
    dict(pos='POS-15', name='Mercado Libre MX 本地站点运营专员', block='Mercado Libre MX',
         region='Mercado Libre MX', location='墨西哥本地', seq='P运营序列', grade='P5',
         report_to='POS-01', p25=26000, p50=31000, p75=37000, pmax=42000,
         span_type='Mercado Libre站点-SKU', sku_cap=8, gmv_base=500000.0,
         duty='负责墨西哥站西语Listing本地化、Full海外仓日常运营与美客多大促提报'),
    dict(pos='POS-16', name='拉美关务与西语合规专员', block='Mercado Libre MX',
         region='Mercado Libre MX', location='墨西哥本地', seq='P合规序列', grade='P5',
         report_to='POS-01', p25=28000, p50=33000, p75=39000, pmax=44000,
         span_type='非直接SKU管理（NOM清关/西语合规）', sku_cap=None, gmv_base=None,
         duty='负责墨西哥NOM认证清关协调、RFC本地税务对接与西语升级客诉合规处理'),
]
ROLE_IDS = [r['pos'] for r in ROLES]
ROLE_MAP = {r['pos']: r for r in ROLES}
HQ_ROLES = {r['pos'] for r in ROLES if r['location'] == '杭州总部'}
LOCAL_ROLES = {r['pos'] for r in ROLES if r['location'] != '杭州总部'}
COMP_ROLES = {'POS-04', 'POS-08', 'POS-16'}  # 合规条线岗位

# 岗位职级双通道晋升标准（用于附件02）
GRADE_STANDARDS = [
    ('P4', '初级专员', '专业通道', '0~2年跨境运营/内容执行经验，能按SOP独立完成单站点或单直播间日常执行；单语种（英语/西语）沟通达标。'),
    ('P5', '骨干专员', '专业通道', '2~4年对应海外平台实战经验，独立承接指定SKU组GMV与库存/合规运营指标，具备跨时区与杭州总部协同能力。'),
    ('P6', '资深专家', '专业通道', '4年以上海外电商/广告/商品或本地监管合规经验，负责区域性方法论沉淀、复杂风险裁决与跨平台方案输出。'),
    ('P7', '首席专家（预留）', '专业通道', '6年以上全球化品牌出海架构经验，主导跨区域商品/供应链/合规体系顶层建设（2026年作为P6晋升通道预留）。'),
    ('M1', '平台运营主管', '管理通道', '3年以上运营经验+1年带教经验，管理3~6人独立站或内容电商本地小团队，承担单平台GMV与人效达成。'),
    ('M2', '区域运营经理', '管理通道', '5年以上多国平台操盘经验，管理8~12人跨职能本地团队（运营/广告/合规），承担多国复合体P&L。'),
    ('M3', '海外业务总监', '管理通道', '8年以上跨境电商全球化管理经验，统管全海外4大区域及总部出海支撑中台（30+人），承担全球利润与合规红线。'),
]

# ============================================================
# 4. 34名现有人岗员工台账（原始输入，所有对标与调薪由脚本重算）
# ============================================================
EMPLOYEES = [
    # 杭州总部中台 8人
    dict(emp='EMP-001', code='MB-HQ-001', pos='POS-01', grade='M3', hire='2023-03-15', salary=105000, perf='A', comp_ok='达标'),
    dict(emp='EMP-002', code='MB-HQ-002', pos='POS-02', grade='P6', hire='2023-06-01', salary=50000, perf='A', comp_ok='达标'),
    dict(emp='EMP-003', code='MB-HQ-003', pos='POS-02', grade='P6', hire='2024-02-19', salary=62000, perf='B+', comp_ok='达标'),
    dict(emp='EMP-004', code='MB-HQ-004', pos='POS-03', grade='P5', hire='2023-08-10', salary=35000, perf='S', comp_ok='达标'),
    dict(emp='EMP-005', code='MB-HQ-005', pos='POS-03', grade='P5', hire='2024-04-08', salary=29000, perf='B+', comp_ok='达标'),
    dict(emp='EMP-006', code='MB-HQ-006', pos='POS-03', grade='P5', hire='2024-07-01', salary=41000, perf='B', comp_ok='达标'),
    dict(emp='EMP-007', code='MB-HQ-007', pos='POS-04', grade='P5', hire='2023-11-12', salary=38000, perf='A', comp_ok='达标'),
    dict(emp='EMP-008', code='MB-HQ-008', pos='POS-04', grade='P5', hire='2024-09-02', salary=34000, perf='B', comp_ok='基本达标'),

    # Amazon US/EU 9人
    dict(emp='EMP-009', code='MB-AMZ-001', pos='POS-05', grade='M2', hire='2023-05-01', salary=125000, perf='S', comp_ok='达标'),
    dict(emp='EMP-010', code='MB-AMZ-002', pos='POS-06', grade='P5', hire='2023-10-16', salary=53000, perf='A', comp_ok='达标'),
    dict(emp='EMP-011', code='MB-AMZ-003', pos='POS-06', grade='P5', hire='2024-01-08', salary=64000, perf='S', comp_ok='达标'),
    dict(emp='EMP-012', code='MB-AMZ-004', pos='POS-06', grade='P5', hire='2024-05-20', salary=70000, perf='B+', comp_ok='达标'),
    dict(emp='EMP-013', code='MB-AMZ-005', pos='POS-06', grade='P5', hire='2023-04-10', salary=92000, perf='A', comp_ok='超配待晋升'),
    dict(emp='EMP-014', code='MB-AMZ-006', pos='POS-07', grade='P6', hire='2024-03-11', salary=80000, perf='A', comp_ok='达标'),
    dict(emp='EMP-015', code='MB-AMZ-007', pos='POS-07', grade='P6', hire='2023-09-04', salary=98000, perf='B+', comp_ok='达标'),
    dict(emp='EMP-016', code='MB-AMZ-008', pos='POS-08', grade='P6', hire='2024-02-01', salary=90000, perf='A', comp_ok='达标'),
    dict(emp='EMP-017', code='MB-AMZ-009', pos='POS-08', grade='P6', hire='2024-11-18', salary=71000, perf='C', comp_ok='待改进'),

    # Shopify 独立站 6人
    dict(emp='EMP-018', code='MB-DTC-001', pos='POS-09', grade='M1', hire='2023-07-03', salary=95000, perf='A', comp_ok='达标'),
    dict(emp='EMP-019', code='MB-DTC-002', pos='POS-10', grade='P5', hire='2024-01-15', salary=60000, perf='A', comp_ok='达标'),
    dict(emp='EMP-020', code='MB-DTC-003', pos='POS-10', grade='P5', hire='2024-06-10', salary=68000, perf='B+', comp_ok='达标'),
    dict(emp='EMP-021', code='MB-DTC-004', pos='POS-10', grade='P5', hire='2024-08-19', salary=51000, perf='B', comp_ok='基本达标'),
    dict(emp='EMP-022', code='MB-DTC-005', pos='POS-11', grade='P5', hire='2023-12-04', salary=72000, perf='S', comp_ok='达标'),
    dict(emp='EMP-023', code='MB-DTC-006', pos='POS-11', grade='P5', hire='2024-10-14', salary=66000, perf='B', comp_ok='达标'),

    # TikTok Shop US/UK 7人
    dict(emp='EMP-024', code='MB-TTS-001', pos='POS-12', grade='M1', hire='2023-09-25', salary=121000, perf='B+', comp_ok='超配待评估'),
    dict(emp='EMP-025', code='MB-TTS-002', pos='POS-13', grade='P5', hire='2024-03-04', salary=50000, perf='S', comp_ok='达标'),
    dict(emp='EMP-026', code='MB-TTS-003', pos='POS-13', grade='P5', hire='2024-04-22', salary=61000, perf='A', comp_ok='达标'),
    dict(emp='EMP-027', code='MB-TTS-004', pos='POS-13', grade='P5', hire='2023-11-06', salary=74000, perf='B+', comp_ok='达标'),
    dict(emp='EMP-028', code='MB-TTS-005', pos='POS-13', grade='P5', hire='2024-09-16', salary=58000, perf='B', comp_ok='达标'),
    dict(emp='EMP-029', code='MB-TTS-006', pos='POS-14', grade='P4', hire='2024-05-13', salary=45000, perf='A', comp_ok='达标'),
    dict(emp='EMP-030', code='MB-TTS-007', pos='POS-14', grade='P4', hire='2024-10-21', salary=52000, perf='B+', comp_ok='达标'),

    # Mercado Libre MX 4人
    dict(emp='EMP-031', code='MB-MLM-001', pos='POS-15', grade='P5', hire='2024-02-26', salary=24500, perf='A', comp_ok='达标'),
    dict(emp='EMP-032', code='MB-MLM-002', pos='POS-15', grade='P5', hire='2024-06-17', salary=33000, perf='B', comp_ok='达标'),
    dict(emp='EMP-033', code='MB-MLM-003', pos='POS-15', grade='P5', hire='2024-08-05', salary=29000, perf='B+', comp_ok='达标'),
    dict(emp='EMP-034', code='MB-MLM-004', pos='POS-16', grade='P5', hire='2024-03-18', salary=32000, perf='A', comp_ok='达标'),
]

# ============================================================
# 5. 20项跨境核心业务活动 + 现行RACI草案（含5个刻意缺陷）+ 修复后终版
# ============================================================
# 边界类型：'HQ控制' -> A必须归属总部中台(POS-01~04)
#          '本地授权' -> A必须归属海外本地团队(POS-05~16)
ACTIVITIES = [
    ('ACT-01', '商品企划与定价', '年度海外产品线规划与新品出海立项', '否', 'HQ控制', '需总部统管研发节奏与各区SKU结构'),
    ('ACT-02', '商品企划与定价', '新品上线合规准入前置评审（CPSC/CE/NOM）', '是', 'HQ控制', '涉及安全门槛，禁止先上线后补证'),
    ('ACT-03', '商品企划与定价', '跨区域新品首发与全球底价/毛利红线(≥45%)设定', '否', 'HQ控制', '现行草案中总部与Amazon经理双头审批，易致跨区破价'),
    ('ACT-04', '商品企划与定价', '生命周期尾部/高库龄SKU海外清仓底线审批', '否', 'HQ控制', '大促后季节性商品（如SW-01/TK-Xmas）清库需总部控损'),
    ('ACT-05', '供应链与备货履约', '月度滚动备货需求预测汇总与生产排产下达', '否', 'HQ控制', '各区需求需汇总至杭州商品/供应链中台排产'),
    ('ACT-06', '供应链与备货履约', '杭州总仓→FBA/海外仓跨境海运空运头程发运', '否', 'HQ控制', '头程干线资源与关税优化由总部统一集采执行'),
    ('ACT-07', '供应链与备货履约', '跨区FBA/海外仓安全库存红线调整与紧急调拨', '否', 'HQ控制', '现行草案仅标执行人未明确最终拍板问责人，应急响应迟缓'),
    ('ACT-08', '供应链与备货履约', 'Amazon FBA单站库容预警响应与日常移仓', '否', '本地授权', '单仓日常IPI/库容应急操作需Amazon本地运营即时处理'),
    ('ACT-09', '站店运营与流量增长', 'Amazon US/EU 站内日常调价与促销提报（底价红线内）', '否', '本地授权', '红线以上站内秒杀/LD促销应由本地经理直接拍板'),
    ('ACT-10', '站店运营与流量增长', 'Amazon PPC/DSP 站内广告预算动态分配与ACOS优化', '否', '本地授权', '按周在区域广告预算包内灵活调整竞价策略'),
    ('ACT-11', '站店运营与流量增长', 'TikTok Shop US/UK 达人建联寄样与佣金梯度(≤20%)审批', '否', '本地授权', '现行草案误由杭州总部审批，12小时时差拖慢达人签约'),
    ('ACT-12', '站店运营与流量增长', 'TikTok Shop 美英自播间排班与本地主播脚本执行', '否', '本地授权', '本地自播间需贴合欧美母婴消费时段与直播话术'),
    ('ACT-13', '站店运营与流量增长', 'Shopify 独立站落地页CRO优化与EDM会员留存活动', '否', '本地授权', '独立站页面迭代与邮件营销由北美本地团队闭环'),
    ('ACT-14', '站店运营与流量增长', 'Shopify Meta/Google 站外广告投放与素材A/B测试', '否', '本地授权', '现行草案仅标主管审批，未落位具体投手执行责任'),
    ('ACT-15', '站店运营与流量增长', 'Mercado Libre MX 西语Listing本地化与站内大促运营', '否', '本地授权', '西语习惯表达与美客多本土大促由墨西哥运营直管'),
    ('ACT-16', '合规风控与售后', '海外全平台季度合规预算与重大法务规则升级决策', '是', 'HQ控制', '重大合规投入及平台政策冲击需总部统筹'),
    ('ACT-17', '合规风控与售后', '欧美EPR/VAT季度税务申报与Amazon违规申诉(POA)', '是', '本地授权', '依赖欧洲/北美本地实体资质与即时POA答复'),
    ('ACT-18', '合规风控与售后', 'Mercado Libre MX 清关异常处置与西语升级客诉处理', '是', '本地授权', '现行草案仅站点运营单兵处理，缺乏拉美合规与总部合规协同'),
    ('ACT-19', '合规风控与售后', '海外消费者严重安全健康投诉响应与批次下架召回', '是', 'HQ控制', '母婴安全零容忍，必须由总部统一决策召回范围并本地执行'),
    ('ACT-20', '合规风控与售后', '独立站GDPR/CCPA用户隐私合规与支付拒付风控', '是', '本地授权', '独立站数据隐私与Stripe/Shopify支付争议本地闭环'),
]

# RACI 辅助构造器：给定 sparse dict {pos: code} 生成16岗全列表
def make_row(d):
    return [d.get(p, '-') for p in ROLE_IDS]

# 现行RACI草案（含5个真实缺陷：ACT-03多A、ACT-07无A、ACT-11总部越界A、ACT-14无R、ACT-18合规缺席）
RACI_DRAFT = {
    'ACT-01': make_row({'POS-01': 'A', 'POS-02': 'R', 'POS-03': 'C', 'POS-04': 'C', 'POS-05': 'C', 'POS-09': 'C', 'POS-12': 'C', 'POS-15': 'C'}),
    'ACT-02': make_row({'POS-01': 'I', 'POS-02': 'C', 'POS-04': 'A/R', 'POS-08': 'C', 'POS-16': 'C'}),
    # 缺陷1（多A冲突）：POS-01 与 POS-05 同时担 A
    'ACT-03': make_row({'POS-01': 'A', 'POS-02': 'R', 'POS-05': 'A', 'POS-09': 'C', 'POS-12': 'C', 'POS-15': 'C'}),
    'ACT-04': make_row({'POS-01': 'A', 'POS-02': 'R', 'POS-03': 'C', 'POS-05': 'I', 'POS-06': 'R', 'POS-10': 'R', 'POS-15': 'R'}),
    'ACT-05': make_row({'POS-01': 'I', 'POS-02': 'C', 'POS-03': 'A/R', 'POS-05': 'C', 'POS-09': 'C', 'POS-12': 'C', 'POS-15': 'C'}),
    'ACT-06': make_row({'POS-01': 'I', 'POS-03': 'A/R', 'POS-04': 'C', 'POS-06': 'I', 'POS-15': 'I'}),
    # 缺陷2（A责真空）：无人标 A，仅 POS-03 标 R
    'ACT-07': make_row({'POS-01': 'I', 'POS-03': 'R', 'POS-05': 'C', 'POS-09': 'C', 'POS-12': 'C', 'POS-15': 'C'}),
    'ACT-08': make_row({'POS-03': 'I', 'POS-05': 'A', 'POS-06': 'R'}),
    'ACT-09': make_row({'POS-02': 'I', 'POS-05': 'A', 'POS-06': 'R'}),
    'ACT-10': make_row({'POS-05': 'A', 'POS-06': 'C', 'POS-07': 'R'}),
    # 缺陷3（边界错配/总部越界）：本地授权活动误由总部 POS-02 担 A
    'ACT-11': make_row({'POS-02': 'A', 'POS-12': 'C', 'POS-13': 'R'}),
    'ACT-12': make_row({'POS-12': 'A', 'POS-13': 'C', 'POS-14': 'R'}),
    'ACT-13': make_row({'POS-02': 'I', 'POS-09': 'A', 'POS-10': 'R', 'POS-11': 'C'}),
    # 缺陷4（执行悬空）：POS-09 标 A，无人标 R
    'ACT-14': make_row({'POS-09': 'A', 'POS-10': 'I', 'POS-11': 'C'}),
    'ACT-15': make_row({'POS-01': 'I', 'POS-02': 'I', 'POS-15': 'A/R', 'POS-16': 'C'}),
    'ACT-16': make_row({'POS-01': 'A', 'POS-04': 'R', 'POS-05': 'C', 'POS-08': 'C', 'POS-16': 'C'}),
    'ACT-17': make_row({'POS-04': 'I', 'POS-05': 'I', 'POS-08': 'A/R'}),
    # 缺陷5（合规缺席）：合规强关联活动仅 POS-15 运营单兵担 A/R，合规岗 POS-04/POS-16 全部为 '-'
    'ACT-18': make_row({'POS-01': 'I', 'POS-15': 'A/R'}),
    'ACT-19': make_row({'POS-01': 'A', 'POS-04': 'R', 'POS-05': 'I', 'POS-08': 'R', 'POS-09': 'I', 'POS-12': 'I', 'POS-16': 'R'}),
    'ACT-20': make_row({'POS-04': 'C', 'POS-08': 'C', 'POS-09': 'A', 'POS-10': 'R'}),
}

# 修正后终版RACI矩阵（5项缺陷均按RACI-01~04与总部/本地边界闭环修正）
RACI_FINAL = dict(RACI_DRAFT)
RACI_FINAL['ACT-03'] = make_row({'POS-01': 'A', 'POS-02': 'R', 'POS-05': 'C', 'POS-09': 'C', 'POS-12': 'C', 'POS-15': 'C'})
RACI_FINAL['ACT-07'] = make_row({'POS-01': 'A', 'POS-03': 'R', 'POS-05': 'C', 'POS-09': 'C', 'POS-12': 'C', 'POS-15': 'C'})
RACI_FINAL['ACT-11'] = make_row({'POS-02': 'I', 'POS-12': 'A', 'POS-13': 'R'})
RACI_FINAL['ACT-14'] = make_row({'POS-09': 'A', 'POS-10': 'C', 'POS-11': 'R'})
RACI_FINAL['ACT-18'] = make_row({'POS-01': 'I', 'POS-04': 'C', 'POS-15': 'C', 'POS-16': 'A/R'})

# ============================================================
# 6. 程序化计算核心引擎（由上述原始输入真实计算，禁止硬编码输出）
# ============================================================
def build_monthly_gmv_rows():
    """根据各站点年度LTM GMV与季节权重生成48条区域×月度GMV明细（精准平差至0.01）。"""
    # 先按4个区域聚合金额，再分摊至12个月
    reg_totals = {reg: 0.0 for reg in REGION_ORDER}
    reg_ticket_acc = {reg: [] for reg in REGION_ORDER}
    for s in SITES:
        reg_totals[s['region']] += s['ltm_gmv']
        reg_ticket_acc[s['region']].append((s['ltm_gmv'], s['avg_ticket'], s['refund_rate']))

    w_sum = sum(MONTH_WEIGHTS)
    rows = []
    for reg in REGION_ORDER:
        tot = reg_totals[reg]
        # 加权客单价与退货率
        w_ticket = sum(g * t for g, t, _ in reg_ticket_acc[reg]) / tot
        w_refund = sum(g * rf for g, _, rf in reg_ticket_acc[reg]) / tot
        acc = 0.0
        for idx, m in enumerate(MONTHS):
            if idx == len(MONTHS) - 1:
                gmv = round(tot - acc, 2)
            else:
                gmv = round(tot * MONTH_WEIGHTS[idx] / w_sum, 2)
                acc += gmv
            orders = max(1, round(gmv / w_ticket))
            rows.append(dict(
                region=reg, month=m, orders=orders, gmv_usd=gmv,
                refund_pct=round(w_refund * 100, 2), avg_ticket=round(gmv / orders, 2),
            ))
    return rows


def build_site_sku_rows():
    """生成112行站点-SKU明细，按SKU建议零售价与站点权重确定性分配GMV并精确平差。"""
    rows = []
    for s in SITES:
        skus = s['skus']
        # 以建议零售价的平方根+类别系数构造确定性权重，体现大件与高频消耗品差异
        weights = []
        for idx, code in enumerate(skus):
            price = SKU_INFO[code][4]
            cat = SKU_INFO[code][2]
            cat_boost = 1.45 if cat in ('消耗品', '出行') else (1.15 if cat in ('喂养', '家居') else 0.85)
            weights.append((price ** 0.35) * cat_boost * (1.0 + (idx % 3) * 0.08))
        w_sum = sum(weights)
        acc = 0.0
        for idx, code in enumerate(skus):
            info = SKU_INFO[code]
            if idx == len(skus) - 1:
                gmv = round(s['ltm_gmv'] - acc, 2)
            else:
                gmv = round(s['ltm_gmv'] * weights[idx] / w_sum, 2)
                acc += gmv
            monthly_orders = max(1, round(gmv / max(info[4], 10.0) / 12.0))
            rows.append(dict(
                site=s['site'], region=s['region'], sku=code, name=info[1],
                cat1=info[2], cat2=info[3], price_usd=info[4],
                monthly_orders=monthly_orders, ltm_gmv_usd=gmv, ops_role=s['ops_role'],
            ))
    return rows


def audit_raci(matrix):
    """按RACI-01~04校验全部20项业务活动，返回每项审计结果与总合规率。"""
    results = []
    for act_id, domain, name, comp_req, boundary, note in ACTIVITIES:
        row = matrix[act_id]
        a_roles = [ROLE_IDS[i] for i, v in enumerate(row) if 'A' in v]
        r_roles = [ROLE_IDS[i] for i, v in enumerate(row) if 'R' in v]
        c_roles = [ROLE_IDS[i] for i, v in enumerate(row) if 'C' in v]
        defects = []
        if len(a_roles) == 0:
            defects.append('A责真空(无A)')
        elif len(a_roles) > 1:
            defects.append(f"多A冲突({'/'.join(a_roles)})")
        if len(r_roles) == 0:
            defects.append('执行悬空(无R)')
        if len(a_roles) == 1:
            a_pos = a_roles[0]
            if boundary == 'HQ控制' and a_pos not in HQ_ROLES:
                defects.append(f'边界错配(HQ控制活动误由本地{a_pos}担A)')
            if boundary == '本地授权' and a_pos not in LOCAL_ROLES:
                defects.append(f'边界错配(总部越界{a_pos}担A)')
        if comp_req == '是':
            comp_involved = [p for p in (a_roles + r_roles + c_roles) if p in COMP_ROLES]
            if not comp_involved:
                defects.append('合规缺席(强合规活动无合规岗参与)')
        status = '合规' if not defects else '违规：' + '；'.join(defects)
        results.append(dict(
            act_id=act_id, domain=domain, name=name, comp_req=comp_req,
            boundary=boundary, a_roles=a_roles, r_roles=r_roles,
            c_roles=c_roles, defects=defects, status=status, ok=(len(defects) == 0),
        ))
    ok_cnt = sum(1 for x in results if x['ok'])
    return results, ok_cnt


def compute_span_and_hc(site_sku_rows, monthly_rows, emp_counts):
    """由附件明细真实计算各区域GMV、人均GMV及SKU管理幅度校核与编制建议。"""
    # 从月度明细汇总各区域LTM GMV
    reg_gmv = {reg: 0.0 for reg in REGION_ORDER}
    for r in monthly_rows:
        reg_gmv[r['region']] = round(reg_gmv[r['region']] + r['gmv_usd'], 2)
    total_gmv = round(sum(reg_gmv.values()), 2)

    # 从站点-SKU明细汇总各区域/各岗在管SKU节点数与去重主SKU数
    reg_site_skus = {reg: 0 for reg in REGION_ORDER}
    distinct_skus = set()
    role_site_skus = {p: 0 for p in ROLE_IDS}
    for r in site_sku_rows:
        reg_site_skus[r['region']] += 1
        distinct_skus.add(r['sku'])
        role_site_skus[r['ops_role']] += 1

    # 2026目标GMV与目标SKU节点数（源自SITES）
    reg_target_gmv = {reg: 0.0 for reg in REGION_ORDER}
    reg_target_skus = {reg: 0 for reg in REGION_ORDER}
    role_target_skus = {p: 0 for p in ROLE_IDS}
    role_target_gmv = {p: 0.0 for p in ROLE_IDS}
    for s in SITES:
        reg_target_gmv[s['region']] += s['target_2026_gmv']
        reg_target_skus[s['region']] += s['target_2026_skus']
        role_target_skus[s['ops_role']] += s['target_2026_skus']
        role_target_gmv[s['ops_role']] += s['target_2026_gmv']

    # 区域层面人均GMV汇总
    reg_summary = []
    for reg in REGION_ORDER:
        reg_roles = [r['pos'] for r in ROLES if r['region'] == reg]
        hc = sum(emp_counts[p] for p in reg_roles)
        gmv = reg_gmv[reg]
        tgmv = reg_target_gmv[reg]
        reg_summary.append(dict(
            region=reg, hc=hc, ltm_gmv_usd=gmv,
            ltm_gmv_cny=round(gmv * FX_USD_CNY, 2),
            gmv_share_pct=round(gmv / total_gmv * 100, 1),
            per_hc_gmv_usd=round(gmv / hc, 2),
            site_skus=reg_site_skus[reg],
            target_2026_gmv_usd=tgmv,
            target_2026_skus=reg_target_skus[reg],
        ))

    # 16岗逐岗SKU管理幅度与GMV人效校核
    role_span = []
    for r in ROLES:
        p = r['pos']
        hc = emp_counts[p]
        if p == 'POS-02':
            cur_skus = len(distinct_skus)  # 27个主SKU
            cur_gmv = total_gmv
            fut_skus = len(distinct_skus)
            fut_gmv = sum(reg_target_gmv.values())
        elif p == 'POS-03':
            cur_skus = len(site_sku_rows)  # 112个站点-SKU节点
            cur_gmv = total_gmv
            fut_skus = sum(reg_target_skus.values())
            fut_gmv = sum(reg_target_gmv.values())
        elif r['sku_cap'] is not None:
            cur_skus = role_site_skus[p]
            cur_gmv = reg_gmv[r['region']]
            fut_skus = role_target_skus[p]
            fut_gmv = role_target_gmv[p]
        else:
            cur_skus = None
            cur_gmv = reg_gmv[r['region']] if r['region'] in reg_gmv else total_gmv
            fut_skus = None
            fut_gmv = reg_target_gmv[r['region']] if r['region'] in reg_target_gmv else sum(reg_target_gmv.values())

        if r['sku_cap'] is not None:
            sku_per_hc = round(cur_skus / hc, 2)
            sku_load_pct = round(sku_per_hc / r['sku_cap'] * 100, 1)
            gmv_per_hc = round(cur_gmv / hc, 2)
            gmv_attain_pct = round(gmv_per_hc / r['gmv_base'] * 100, 1)
            fut_sku_per_hc = round(fut_skus / hc, 2)
            fut_load_pct = round(fut_sku_per_hc / r['sku_cap'] * 100, 1)

            # 判定规则（SPAN-03）：
            # 1) 2025现状 SKU负荷率 > 100% -> 现状超幅过载，立即+1 HC
            # 2) 现状正常但2026扩张情景 SKU负荷率 > 100% -> 2026预留+1 HC
            # 3) GMV达成率 < 90% 且 SKU负荷率 <= 85% -> 人效偏低冻结扩编
            # 4) 其余 -> 负荷健康维持编制
            if sku_load_pct > 100.0:
                status_2025 = '超幅过载（>100%上限）'
                delta = 1
                action = f'立即增编+1人（{hc}→{hc+1}）：现状单人{sku_per_hc:.2f}>{r["sku_cap"]}上限，增编后降为{cur_skus/(hc+1):.2f}'
            elif fut_load_pct > 100.0:
                status_2025 = '现状正常/2026扩张超幅'
                delta = 1
                action = f'2026规划增编+1人（{hc}→{hc+1}）：现状{sku_per_hc:.2f}≤{r["sku_cap"]}，但扩至{fut_skus}SKU后将达{fut_sku_per_hc:.2f}超限'
            elif gmv_attain_pct < 90.0:
                status_2025 = '低人效/冻结扩编'
                delta = 0
                action = f'维持{hc}人冻结扩编：SKU饱和度{sku_load_pct:.1f}%但人均GMV仅达成{gmv_attain_pct:.1f}%（<90%），优先提效'
            else:
                status_2025 = '负荷健康'
                delta = 0
                action = f'维持{hc}人：SKU负荷{sku_load_pct:.1f}%与GMV达成{gmv_attain_pct:.1f}%均健康'
        else:
            sku_per_hc = None
            sku_load_pct = None
            gmv_per_hc = round(cur_gmv / hc, 2)
            gmv_attain_pct = None
            fut_sku_per_hc = None
            fut_load_pct = None
            status_2025 = '非SKU管理职能'
            delta = 0
            action = f'维持{hc}人（管理/营销/合规支撑编制按配比维持稳定）'

        role_span.append(dict(
            pos=p, name=r['name'], block=r['block'], location=r['location'],
            seq=r['seq'], grade=r['grade'], hc=hc, target_hc=hc + delta, hc_delta=delta,
            span_type=r['span_type'], cur_skus=cur_skus, sku_cap=r['sku_cap'],
            sku_per_hc=sku_per_hc, sku_load_pct=sku_load_pct,
            cur_gmv=cur_gmv, gmv_base=r['gmv_base'], gmv_per_hc=gmv_per_hc,
            gmv_attain_pct=gmv_attain_pct, fut_skus=fut_skus,
            fut_sku_per_hc=fut_sku_per_hc, fut_load_pct=fut_load_pct,
            status=status_2025, action=action,
        ))

    return reg_summary, role_span, total_gmv, len(distinct_skus), len(site_sku_rows)


def evaluate_compensation():
    """按COMP-01~05对34名员工逐人执行USD宽带对标、红绿点判定与调薪落位测算。"""
    rows = []
    for e in EMPLOYEES:
        rm = ROLE_MAP[e['pos']]
        sal = e['salary']
        p25, p50, p75, pmax = rm['p25'], rm['p50'], rm['p75'], rm['pmax']
        compa = round(sal / p50 * 100, 1)

        if sal < p25:
            dot = '红点低位(<P25)'
        elif sal < p50:
            dot = '绿点偏低([P25,P50))'
        elif sal <= p75:
            dot = '绿点标准([P50,P75])'
        elif sal <= pmax:
            dot = '绿点高位((P75,Max])'
        else:
            dot = '红点超限(>Max)'

        perf = e['perf']
        # COMP-03 互斥5步规则
        if perf == 'C':
            target = sal
            rule = 'COMP-03-1:绩效C冻结调薪（进入绩效改进观察期）'
        elif sal > pmax:
            target = sal
            rule = 'COMP-03-1:红点超限(>Max)冻结固薪（建议晋升或一次性奖金消化）'
        elif sal < p25:
            if perf in ('S', 'A'):
                target = p50
                rule = 'COMP-03-2:红点低位(<P25)+绩优(S/A)一步修复至P50'
            else:
                target = p25
                rule = 'COMP-03-2:红点低位(<P25)+常规(B/B+)托底拉齐至P25'
        elif perf == 'S' and sal < p75:
            target = p75
            rule = 'COMP-03-3:核心卓越骨干(S)对标落位至P75'
        elif perf == 'A' and sal < p50:
            target = p50
            rule = 'COMP-03-4:优秀绩效(A)且低于中位值对齐至P50'
        else:
            target = sal
            rule = 'COMP-03-5:已在适配区间或常规绩效维持现薪'

        adj_usd = target - sal
        adj_cny = round(adj_usd * FX_USD_CNY, 2)
        rows.append(dict(
            emp=e['emp'], code=e['code'], pos=e['pos'], pos_name=rm['name'],
            block=rm['block'], location=rm['location'], grade=e['grade'],
            hire=e['hire'], salary=sal, p25=p25, p50=p50, p75=p75, pmax=pmax,
            compa_pct=compa, dot=dot, perf=perf, comp_ok=e['comp_ok'],
            target_salary=target, adj_usd=adj_usd, adj_cny=adj_cny,
            adj_pct=round(adj_usd / sal * 100, 1) if adj_usd else 0.0,
            rule=rule,
        ))
    return rows


# 执行重算
EMP_COUNTS = {p: sum(1 for e in EMPLOYEES if e['pos'] == p) for p in ROLE_IDS}
MONTHLY_GMV = build_monthly_gmv_rows()
SITE_SKU_ROWS = build_site_sku_rows()
RACI_AUDIT_DRAFT, RACI_DRAFT_OK = audit_raci(RACI_DRAFT)
RACI_AUDIT_FINAL, RACI_FINAL_OK = audit_raci(RACI_FINAL)
assert RACI_FINAL_OK == len(ACTIVITIES), f'终版RACI未全合规: {RACI_FINAL_OK}'
REG_SUMMARY, ROLE_SPAN, TOTAL_GMV_USD, DISTINCT_SKU_CNT, SITE_SKU_NODE_CNT = compute_span_and_hc(
    SITE_SKU_ROWS, MONTHLY_GMV, EMP_COUNTS
)
COMP_ROWS = evaluate_compensation()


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
# 7. 生成 5 份输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01：海外平台业务台账与SKU分布 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = [
        [r['region'], r['month'], r['orders'], r['gmv_usd'],
         round(r['gmv_usd'] * FX_USD_CNY, 2), f"{r['refund_pct']:.2f}%", r['avg_ticket']]
        for r in MONTHLY_GMV
    ]
    write_table(wb, '月度GMV与订单明细', f'棉朵BloomBaby海外4大区域近12月GMV明细（{LTM_WINDOW}，USD主口径）',
                ['海外区域', '月份', '订单数', 'GMV(USD)', '折合GMV(CNY@7.10)', '退款率', '客单价(USD)'],
                m_rows, [20, 10, 10, 14, 18, 10, 12])

    s_rows = [
        [r['site'], r['region'], r['sku'], r['name'], r['cat1'], r['cat2'],
         r['price_usd'], r['monthly_orders'], r['ltm_gmv_usd'], r['ops_role']]
        for r in SITE_SKU_ROWS
    ]
    write_table(wb, '站点在管SKU明细', f'棉朵BloomBaby海外6站点在管SKU明细（共{SITE_SKU_NODE_CNT}个站点-SKU节点，覆盖{DISTINCT_SKU_CNT}个主SKU）',
                ['平台站点', '归属区域', 'SKU编码', '商品名称', '一级类目', '二级类目',
                 '建议零售价(USD)', '月均订单数', 'LTM GMV(USD)', '主责运营岗位'],
                s_rows, [18, 20, 12, 20, 10, 12, 14, 12, 14, 14])

    sum_rows = [
        [r['region'], r['ltm_gmv_usd'], r['ltm_gmv_cny'], f"{r['gmv_share_pct']:.1f}%",
         r['site_skus'], r['target_2026_gmv_usd'],
         round((r['target_2026_gmv_usd'] / r['ltm_gmv_usd'] - 1) * 100, 1),
         r['target_2026_skus'], '含欧盟EPR/VAT与北美/拉美本地化合规要求']
        for r in REG_SUMMARY
    ]
    write_table(wb, '区域业务汇总与2026目标', '海外4大区域经营汇总与2026扩张蓝图',
                ['海外区域', 'LTM GMV(USD)', '折合CNY(@7.10)', 'GMV占比',
                 '现管站点-SKU数', '2026目标GMV(USD)', '2026增速(%)', '2026目标站点-SKU数', '业务与合规特征'],
                sum_rows, [20, 14, 16, 10, 14, 16, 12, 16, 40])

    write_table(wb, '口径说明', '业务台账口径说明',
                ['项目', '说明'], [
                    ['主币种口径', '所有海外站点统一采用平台ERP结算后USD为主口径；汇率锚点USD/CNY=7.10'],
                    ['统计时间窗', f'LTM近12个月：{LTM_WINDOW}（基准日{BASE_DATE}）'],
                    ['站点-SKU节点口径', f'同一主SKU在不同平台站点独立上架运营记为1个站点-SKU节点（全海外合计{SITE_SKU_NODE_CNT}个节点，对应{DISTINCT_SKU_CNT}个品牌主SKU）'],
                    ['SKU数据源', '全部SKU编码及建议零售价源自棉朵BloomBaby SKU总表（2025-10-31快照）'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件01_海外平台业务台账与SKU分布.xlsx'))

    # ---------- 附件02：海外零售岗位体系与宽带薪酬标准 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    pos_rows = [
        [r['pos'], r['name'], r['block'], r['region'], r['location'], r['seq'],
         r['grade'], r['report_to'], EMP_COUNTS[r['pos']], r['duty']]
        for r in ROLES
    ]
    write_table(wb, '16核心岗位体系总表', '棉朵BloomBaby海外多平台与总部中台16核心岗位架构（基准日2025-11-01）',
                ['岗位编码', '岗位名称', '归属板块', '服务区域', '驻地类型',
                 '职级序列', '标准职级', '汇报上级', '现状编制HC', '核心职责定位'],
                pos_rows, [10, 28, 18, 16, 14, 12, 10, 10, 12, 54])

    band_rows = [
        [r['pos'], r['name'], r['location'], r['grade'], 'USD/年',
         r['p25'], r['p50'], r['p75'], r['pmax'],
         round(r['pmax'] / r['p25'], 2), round(r['p50'] * FX_USD_CNY, 0)]
        for r in ROLES
    ]
    write_table(wb, 'USD宽带薪酬矩阵', '16核心岗位USD年度固薪宽带对标矩阵（含P25/P50/P75/Max）',
                ['岗位编码', '岗位名称', '驻地类型', '标准职级', '口径',
                 'P25(USD)', 'P50中位值(USD)', 'P75(USD)', 'Max上限(USD)', '宽带极差', 'P50折合CNY(@7.10)'],
                band_rows, [10, 28, 14, 10, 10, 12, 14, 12, 14, 10, 18])

    span_base_rows = [
        [r['pos'], r['name'], r['span_type'],
         r['sku_cap'] if r['sku_cap'] is not None else 'N/A',
         r['gmv_base'] if r['gmv_base'] is not None else 'N/A',
         '达标线按单人承接LTM GMV(USD)衡量；SKU幅度按上限校核']
        for r in ROLES
    ]
    write_table(wb, 'SKU管理幅度与GMV基线', '岗位单人SKU管理幅度上限与人均GMV达标基线',
                ['岗位编码', '岗位名称', '管理幅度对象', '单人SKU/节点上限', '人均GMV达标基线(USD)', '校验口径说明'],
                span_base_rows, [10, 28, 22, 16, 20, 48])

    write_table(wb, '双通道职级晋升标准', 'P专业通道与M管理通道任职标准',
                ['职级', '职级名称', '通道', '核心胜任力与出海门槛'],
                [list(g) for g in GRADE_STANDARDS], [8, 18, 12, 90])
    wb.save(os.path.join(ATT, '附件02_海外零售岗位体系与宽带薪酬标准.xlsx'))

    # ---------- 附件03：RACI权责矩阵草案与流程清单 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    act_rows = [list(a) for a in ACTIVITIES]
    write_table(wb, '跨境核心业务活动清单', '棉朵BloomBaby海外电商20项端到端核心业务活动与权责边界属性',
                ['活动编码', '业务域', '核心业务活动名称', '合规强关联', '权责边界分类', '现行痛点与业务说明'],
                act_rows, [10, 18, 38, 12, 14, 52])

    draft_headers = ['活动编码', '业务活动名称'] + ROLE_IDS
    draft_rows = []
    for act_id, _, name, _, _, _ in ACTIVITIES:
        draft_rows.append([act_id, name] + RACI_DRAFT[act_id])
    write_table(wb, '现行RACI权责矩阵草案', '现行跨境业务RACI权责矩阵草案（待审计优化）',
                draft_headers, draft_rows, [10, 36] + [8] * len(ROLE_IDS))

    write_table(wb, 'RACI职责代码与角色映射', 'RACI职责定义及16岗总部/本地分组',
                ['代码/分类', '定义与归属岗位'], [
                    ['A (Accountable)', '最终审批人与结果问责人，每项活动必须且只能有1个A'],
                    ['R (Responsible)', '直接执行人与落地交付人，每项活动至少有1个R；A兼R记为A/R'],
                    ['C (Consulted)', '事前必须咨询并取得专业意见的协同方（如合规复核、跨区会签）'],
                    ['I (Informed)', '结果知会与数据抄送方，不阻塞本地日常执行流转'],
                    ['杭州总部中台', 'POS-01(总监)、POS-02(商品企划)、POS-03(补货计划)、POS-04(安全质检中台)'],
                    ['海外本地团队', 'Amazon(POS-05~08)、Shopify(POS-09~11)、TikTok Shop(POS-12~14)、Mercado Libre(POS-15~16)'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件03_RACI权责矩阵草案与流程清单.xlsx'))

    # ---------- 附件04：现有人岗台账与绩效评估 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    emp_rows = [
        [e['emp'], e['code'], e['pos'], ROLE_MAP[e['pos']]['name'],
         ROLE_MAP[e['pos']]['block'], ROLE_MAP[e['pos']]['location'],
         e['grade'], e['hire'], e['salary'],
         round(e['salary'] * FX_USD_CNY, 2), e['perf'], e['comp_ok']]
        for e in EMPLOYEES
    ]
    write_table(wb, '现有人岗在编明细', f'棉朵BloomBaby海外团队现有人岗在编明细（共{len(EMPLOYEES)}人，USD主口径）',
                ['员工ID', '工号', '岗位编码', '岗位名称', '归属板块', '驻地',
                 '当前职级', '入职日期', '当前年薪(USD)', '折合CNY(@7.10)', '2025绩效评级', '胜任力评价'],
                emp_rows, [10, 12, 10, 26, 18, 14, 10, 12, 14, 14, 12, 14])

    pos_sum_rows = []
    for r in ROLES:
        p = r['pos']
        es = [e for e in EMPLOYEES if e['pos'] == p]
        tot_usd = sum(e['salary'] for e in es)
        pos_sum_rows.append([
            p, r['name'], r['location'], len(es), tot_usd,
            round(tot_usd / len(es), 2), round(tot_usd * FX_USD_CNY, 2),
        ])
    write_table(wb, '分岗位现状人数与薪资汇总', '16核心岗位现有人数与年度固定薪酬基数汇总',
                ['岗位编码', '岗位名称', '驻地', '在岗人数HC', '固定年薪总额(USD)', '平均年薪(USD)', '折合CNY(@7.10)'],
                pos_sum_rows, [10, 28, 14, 12, 16, 14, 16])

    write_table(wb, '数据口径说明', '现有人岗与薪酬统计口径',
                ['项目', '口径说明'], [
                    ['薪酬统计口径', '当前年薪(USD)指年度固定现金总包（含固定月薪×12+固定13薪），不含绩效浮薪与股权'],
                    ['绩效评级档位', 'S（卓越，约前15%）、A（优秀）、B+（良好）、B（合格）、C（待改进）'],
                    ['汇率基准', f'USD/CNY = {FX_USD_CNY:.2f}（2025-10均值锚点）'],
                    ['口径边界', '仅包含海外多平台运营及杭州出海支撑中台16核心岗位34人，不含国内直营门店导购/店长'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件04_现有人岗台账与绩效评估.xlsx'))

    # ---------- 附件05：岗位体系设计规则与校核口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules_all = [
        ['ORG-01', '双通道职级体系', '设置专业P序列（P4初级/P5骨干/P6资深/P7首席预留）与管理M序列（M1主管/M2经理/M3总监）双通道，禁止与国内门店店长/导购职级混用。', '与T6国内门店区隔'],
        ['ORG-02', '汇率与币种主口径', f'全海外组织薪酬、GMV与人效统一采用USD为主口径，并以固定汇率USD/CNY={FX_USD_CNY:.2f}列示人民币对照。', '汇率锚点不可改'],
        ['RACI-01', '唯一A责铁律', '20项核心业务活动中，每项有且仅有1个A（最终问责人）；0个A判「A责真空」，≥2个A判「多A冲突」。', '强制校验'],
        ['RACI-02', '执行R责落地', '每项活动至少有1个R（直接执行人）；A兼R记作A/R（同计1A和1R）；无R判「执行悬空」。', '强制校验'],
        ['RACI-03', '总部vs本地边界', '「HQ控制」活动（立项/安全准入/≥45%底价红线/跨区调度/召回）A责必须归总部POS-01~04；「本地授权」活动A责必须下放海外本地POS-05~16。', '消除跨时区卡点'],
        ['RACI-04', '合规强制参与', '标记「合规强关联=是」的活动，合规条线岗位（POS-04/08/16）必须至少担A、R或C之一，禁止缺席。', '合规零遗漏'],
        ['SPAN-01', '人均GMV校核', '区域人均GMV=区域LTM GMV÷区域总HC；SKU承接岗人均GMV=负责范围LTM GMV÷该岗HC；达成率=实际人均GMV÷达标基线。', 'LTM窗口12个月'],
        ['SPAN-02', 'SKU管理幅度上限', 'SKU承接岗单人负载=在管SKU(或站点-SKU节点)数÷岗位HC；负荷率=单人负载÷上限；>100%判为超幅过载。', '见附件02基线'],
        ['SPAN-03', '编制调整触发规则', '现状负荷>100%→立即+1 HC；现状≤100%但2026扩张情景>100%→2026规划+1 HC；GMV达成率<90%→低效冻结扩编。', '精准控编'],
        ['COMP-01', '宽带红绿点分类', 'Compa-Ratio=当前年薪÷P50。红点低位：<P25；绿点偏低：[P25,P50)；绿点标准：[P50,P75]；绿点高位：(P75,Max]；红点超限：>Max。', '5档互斥'],
        ['COMP-02', 'P50/P75对标原则', '以P50作为合格/优秀骨干市场公平锚点，以P75作为卓越核心骨干(S)保留锚点，以P25作为最低入轨地板，Max为固薪红线。', '市场竞争力'],
        ['COMP-03', '调薪落位5步规则', '①绩效C或>Max红点超限→冻结($0)；②<P25红点低位：S/A→对齐P50，B+/B→托底P25；③P25≤薪<P75且绩效S→对齐P75；④P25≤薪<P50且绩效A→对齐P50；⑤其余→$0。', '逐人确定性计算'],
        ['COMP-04', '调薪预算上限校验', f'存量员工年度固薪调薪总额原则上不得超过现有人力固薪总额的{ADJ_BUDGET_CAP_PCT*100:.1f}%；若≤上限则一次全额落位。', '财务可控'],
        ['COMP-05', '新增编制预算口径', '凡SPAN-03建议新增的规划编制，均按对应岗位USD宽带P50中位值测算年化固定人力成本，并折算CNY汇总。', '年度增投预算'],
    ]
    write_table(wb, '设计规则总表', '棉朵BloomBaby岗位体系、RACI、管理幅度与USD宽带薪酬全部规则（ORG/RACI/SPAN/COMP）',
                ['规则编号', '规则名称', '规则正文与判定公式', '控制目标'], rules_all, [12, 20, 96, 22])

    write_table(wb, 'RACI边界准则', '总部中台 vs 海外本地RACI分类校验准则',
                ['边界分类', '适用活动编号', 'A责合法归属', '授权逻辑'], [
                    ['HQ控制', 'ACT-01~07, ACT-16, ACT-19', '仅限杭州总部中台(POS-01~04)', '守住新品立项、安全准入、≥45%毛利底价、干线补货与召回总闸门'],
                    ['本地授权', 'ACT-08~15, ACT-17, ACT-18, ACT-20', '仅限海外本地团队(POS-05~16)', '红线内促销、达人佣金、站内外广告调优与本地税务/POA/清关一线闭环'],
                ], [14, 24, 30, 64])

    write_table(wb, '幅度与人效判定矩阵', 'SKU管理幅度与GMV人效触发规则矩阵',
                ['校核指标', '阈值区间', '判定结论', '编制动作'], [
                    ['2025现状SKU负荷率', '>100.0%', '超幅过载', '立即增编+1人并重算增编后负荷'],
                    ['2026目标SKU负荷率', '现状≤100%且2026>100%', '扩张预备超幅', '纳入2026规划增编+1人'],
                    ['GMV人效达成率', '<90.0%（且现状SKU未超限）', '低人效预警', '冻结扩编，优先提效转化'],
                    ['双指标正常', 'SKU≤100%且GMV≥90%', '负荷健康', '维持现有编制'],
                ], [20, 22, 18, 46])

    write_table(wb, '红绿点调薪落位规则', 'USD宽带薪酬红绿点分区与COMP-03确定性落位表',
                ['步骤优先级', '薪资带宽位置', '绩效条件', '目标落位薪资', '处置与预算备注'], [
                    ['1', '任意区间', '绩效 = C（待改进）', '维持现薪（$0）', '不因低薪奖励低绩效，进入PIP观察'],
                    ['1', '红点超限（>Max）', '任意绩效（≠C）', '维持现薪（$0）', '固薪封顶冻结，建议通过晋升或一次性奖金激励'],
                    ['2', '红点低位（<P25）', '绩效 ∈ {S, A}', '对齐 P50', '消除核心骨干严重倒挂风险'],
                    ['2', '红点低位（<P25）', '绩效 ∈ {B+, B}', '托底拉齐 P25', '补齐至岗位最低合规起薪线'],
                    ['3', '[P25, P75)', '绩效 = S（卓越）', '对标落位 P75', '向高分位牵引保留核心骨干'],
                    ['4', '[P25, P50)', '绩效 = A（优秀）', '对标落位 P50', '向市场中位值靠拢'],
                    ['5', '其余带宽区间', 'B+ / B 或 ≥P50非S', '维持现薪（$0）', '避免中位以上常规绩效无效普调'],
                ], [12, 22, 18, 18, 52])
    wb.save(os.path.join(ATT, '附件05_岗位体系设计规则与校核口径.xlsx'))


# ============================================================
# 8. 生成 1 份多 Sheet 交付物
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    base_payroll_usd = sum(r['salary'] for r in COMP_ROWS)
    adj_total_usd = sum(r['adj_usd'] for r in COMP_ROWS)
    adj_cnt = sum(1 for r in COMP_ROWS if r['adj_usd'] > 0)
    red_low_cnt = sum(1 for r in COMP_ROWS if '红点低位' in r['dot'])
    red_high_cnt = sum(1 for r in COMP_ROWS if '红点超限' in r['dot'])
    green_cnt = len(COMP_ROWS) - red_low_cnt - red_high_cnt
    budget_cap_usd = round(base_payroll_usd * ADJ_BUDGET_CAP_PCT, 2)
    new_hc_cnt = sum(r['hc_delta'] for r in ROLE_SPAN)
    new_hc_cost_usd = sum(r['hc_delta'] * ROLE_MAP[r['pos']]['p50'] for r in ROLE_SPAN)
    total_inc_usd = adj_total_usd + new_hc_cost_usd

    # ---------- Sheet 1: 执行摘要与核心指标 ----------
    exec_rows = [
        ['组织架构覆盖规模', f"{len(ROLES)}个核心岗位（总部中台4岗8人 + 海外4大本地团队12岗26人）", f"现状{len(EMPLOYEES)}人 → 2026规划{len(EMPLOYEES)+new_hc_cnt}人（+{new_hc_cnt}HC）", '附件02/04'],
        ['海外LTM总GMV与人效', f"${TOTAL_GMV_USD:,.2f} USD（折合¥{TOTAL_GMV_USD*FX_USD_CNY:,.2f} CNY）", f"全出海34人综合人均GMV=${TOTAL_GMV_USD/len(EMPLOYEES):,.2f} USD", '附件01/04'],
        ['在管SKU规模', f"{DISTINCT_SKU_CNT}个品牌主SKU / {SITE_SKU_NODE_CNT}个海外站点-SKU节点", '覆盖Amazon US/EU(44)、Shopify(22)、TikTok(28)、Mercado Libre(18)', '附件01'],
        ['RACI草案审计与修正', f"草案合规率 {RACI_DRAFT_OK}/{len(ACTIVITIES)}={RACI_DRAFT_OK/len(ACTIVITIES)*100:.1f}%（检出5处缺陷）", f"终版合规率 {RACI_FINAL_OK}/{len(ACTIVITIES)}={RACI_FINAL_OK/len(ACTIVITIES)*100:.1f}%（唯一A责/边界/合规闭环）", '附件03/05'],
        ['GMV与SKU幅度校核', '现状超载：POS-03(37.33>32)、POS-06(11.0>10)', '建议增编：POS-03(+1)、POS-06(+1)、POS-13(2026扩张+1)；POS-15低人效(85.3%)冻结', '附件01/02/05'],
        ['USD宽带红绿点分布', f"绿点{green_cnt}人；红点低位(<P25){red_low_cnt}人；红点超限(>Max){red_high_cnt}人", f"调薪覆盖{adj_cnt}人（占比{adj_cnt/len(COMP_ROWS)*100:.1f}%），其余{len(COMP_ROWS)-adj_cnt}人维持/冻结", '附件02/04/05'],
        ['年度存量调薪总成本', f"${adj_total_usd:,.2f} USD（折合¥{adj_total_usd*FX_USD_CNY:,.2f} CNY）", f"占存量固薪${base_payroll_usd:,.0f}的{adj_total_usd/base_payroll_usd*100:.2f}%（≤5.0%预算上限${budget_cap_usd:,.0f}）", '附件04/05'],
        ['新增编制与总增投预算', f"新增{new_hc_cnt}HC按P50测算=${new_hc_cost_usd:,.0f} USD（¥{new_hc_cost_usd*FX_USD_CNY:,.0f}）", f"2026组织人力总增投=${total_inc_usd:,.0f} USD（¥{total_inc_usd*FX_USD_CNY:,.0f}）", '附件02/05'],
    ]
    write_table(wb, '执行摘要与核心指标', f'棉朵BloomBaby海外多平台岗位体系与RACI权责评估执行摘要（汇率USD/CNY={FX_USD_CNY:.2f}）',
                ['评估模块', '核心量化结果', '关键判断与管理行动', '依据来源'],
                exec_rows, [22, 46, 58, 16])

    # ---------- Sheet 2: 16岗位体系与编制规划 ----------
    s2_rows = []
    for sp in ROLE_SPAN:
        rm = ROLE_MAP[sp['pos']]
        s2_rows.append([
            rm['pos'], rm['name'], rm['block'], rm['location'], rm['seq'], rm['grade'],
            rm['report_to'], sp['hc'], sp['target_hc'], sp['hc_delta'],
            rm['p25'], rm['p50'], rm['p75'], rm['pmax'],
            round(rm['p50'] * FX_USD_CNY, 0), sp['action'],
        ])
    write_table(wb, '16岗位体系与编制规划', '16核心岗位组织架构、2026编制规划与USD宽带薪酬对标',
                ['岗位编码', '岗位名称', '归属板块', '驻地', '序列', '职级', '汇报上级',
                 '现状HC', '2026目标HC', '增编Δ', 'P25(USD)', 'P50(USD)', 'P75(USD)',
                 'Max(USD)', 'P50折合CNY', '编制规划依据'],
                s2_rows, [10, 26, 16, 14, 12, 8, 10, 9, 11, 8, 11, 11, 11, 11, 13, 44])

    # ---------- Sheet 3: RACI草案审计与边界修正 ----------
    audit_rows = []
    fix_notes = {
        'ACT-03': '收回Amazon经理A责，由总部POS-01唯一担A、POS-02担R，各区经理降为C（会签）',
        'ACT-07': '补齐总部POS-01唯一担A，POS-03保持R执行跨区调拨，各区经理为C',
        'ACT-11': '解除总部POS-02越界A责（降为I备案），下放本地主管POS-12担A、POS-13担R',
        'ACT-14': '保留POS-09主管A责，补齐效果投手POS-11直接担R（POS-10为C联动落地页）',
        'ACT-18': '补齐本地合规POS-16担A/R，总部合规POS-04担C复核，POS-15运营转为C协同',
    }
    for d, f in zip(RACI_AUDIT_DRAFT, RACI_AUDIT_FINAL):
        audit_rows.append([
            d['act_id'], d['domain'], d['name'], d['comp_req'], d['boundary'],
            '/'.join(d['a_roles']) or '无', '/'.join(d['r_roles']) or '无',
            d['status'],
            '/'.join(f['a_roles']), '/'.join(f['r_roles']),
            f['status'], fix_notes.get(d['act_id'], '草案已合规，维持不变'),
        ])
    write_table(wb, 'RACI草案审计与边界修正', f'20项跨境核心活动RACI审计（草案{RACI_DRAFT_OK}/20合规 → 终版{RACI_FINAL_OK}/20合规）',
                ['活动编码', '业务域', '核心业务活动', '合规强关联', '权责边界',
                 '草案A责', '草案R责', '草案审计结论', '终版A责', '终版R责', '终版校验', '总部vs本地边界修正说明'],
                audit_rows, [10, 16, 32, 11, 11, 14, 14, 28, 10, 14, 10, 44])

    # ---------- Sheet 4: 终版RACI权责矩阵 ----------
    fin_headers = ['活动编码', '业务活动名称', '权责边界', '合规强关联'] + ROLE_IDS
    fin_rows = [
        [a[0], a[2], a[4], a[3]] + RACI_FINAL[a[0]]
        for a in ACTIVITIES
    ]
    write_table(wb, '终版RACI权责矩阵', '修正后终版16岗位×20项活动RACI权责矩阵（100%唯一A责与边界闭环）',
                fin_headers, fin_rows, [10, 34, 12, 11] + [8] * len(ROLE_IDS))

    # ---------- Sheet 5: 人均GMV与SKU幅度校核 ----------
    # 表A：4大海外区域维度人均GMV汇总（含全出海总计行）
    reg_tbl_rows = [
        [r['region'], r['hc'], r['ltm_gmv_usd'], r['ltm_gmv_cny'],
         f"{r['gmv_share_pct']:.1f}%", r['per_hc_gmv_usd'], r['site_skus'],
         round(r['site_skus'] / r['hc'], 2), r['target_2026_gmv_usd'], r['target_2026_skus']]
        for r in REG_SUMMARY
    ]
    total_local_hc = sum(r['hc'] for r in REG_SUMMARY)
    reg_tbl_rows.append([
        '海外4区本地团队小计', total_local_hc, TOTAL_GMV_USD, round(TOTAL_GMV_USD * FX_USD_CNY, 2),
        '100.0%', round(TOTAL_GMV_USD / total_local_hc, 2), SITE_SKU_NODE_CNT,
        round(SITE_SKU_NODE_CNT / total_local_hc, 2),
        sum(r['target_2026_gmv_usd'] for r in REG_SUMMARY),
        sum(r['target_2026_skus'] for r in REG_SUMMARY),
    ])
    reg_tbl_rows.append([
        '全出海团队含总部(16岗)', len(EMPLOYEES), TOTAL_GMV_USD, round(TOTAL_GMV_USD * FX_USD_CNY, 2),
        '100.0%', round(TOTAL_GMV_USD / len(EMPLOYEES), 2), SITE_SKU_NODE_CNT,
        round(SITE_SKU_NODE_CNT / len(EMPLOYEES), 2),
        sum(r['target_2026_gmv_usd'] for r in REG_SUMMARY),
        sum(r['target_2026_skus'] for r in REG_SUMMARY),
    ])
    ws5 = write_table(
        wb, '人均GMV与SKU幅度校核',
        '表A：海外4大区域人均GMV与在管站点-SKU规模汇总（2025现状 vs 2026目标）',
        ['海外区域/口径', '现状HC', 'LTM GMV(USD)', '折合CNY(@7.10)', 'GMV占比',
         '区域人均GMV(USD)', '现管站点-SKU数', '人均站点-SKU', '2026目标GMV(USD)', '2026目标站点-SKU'],
        reg_tbl_rows, [22, 10, 14, 16, 10, 16, 14, 13, 16, 16],
    )
    # 表B：6个直接SKU/GMV承接核心岗位管理幅度与人效校核（独立同构表头）
    ws5.append([])
    b_title_row = ws5.max_row + 1
    ws5.cell(row=b_title_row, column=1, value='表B：6个核心SKU/GMV承接岗位管理幅度上限与2025/2026编制校核')
    ws5.cell(row=b_title_row, column=1).font = openpyxl.styles.Font(bold=True, size=11)
    b_headers = [
        '岗位编码', '岗位名称', '现状HC', '负责LTM GMV(USD)', '实际人均GMV(USD)',
        'GMV达标基线(USD)', 'GMV达成率', '现管SKU/节点数', '单人SKU负载',
        '单人SKU上限', '2025SKU负荷率', '2026目标SKU', '2026预期负荷率',
        '建议2026HC', '增编Δ', '校核结论与编制建议',
    ]
    ws5.append(b_headers)
    style_header(ws5, ws5.max_row, len(b_headers))
    for sp in ROLE_SPAN:
        if sp['sku_cap'] is None:
            continue
        ws5.append([
            sp['pos'], sp['name'], sp['hc'], sp['cur_gmv'], sp['gmv_per_hc'],
            sp['gmv_base'], f"{sp['gmv_attain_pct']:.1f}%", sp['cur_skus'],
            sp['sku_per_hc'], sp['sku_cap'], f"{sp['sku_load_pct']:.1f}%",
            sp['fut_skus'], f"{sp['fut_load_pct']:.1f}%", sp['target_hc'],
            sp['hc_delta'], f"{sp['status']}｜{sp['action']}",
        ])
    autowidth(ws5, [22, 26, 10, 16, 16, 16, 11, 14, 12, 12, 13, 13, 14, 12, 9, 50])
    wrap_all(ws5, min_row=2)

    # ---------- Sheet 6: 人岗薪酬对标与调薪落位 ----------
    comp_sheet_rows = [
        [c['emp'], c['code'], c['pos'], c['pos_name'], c['block'], c['grade'],
         c['perf'], c['salary'], c['p25'], c['p50'], c['p75'], c['pmax'],
         f"{c['compa_pct']:.1f}%", c['dot'], c['target_salary'], c['adj_usd'],
         c['adj_cny'], f"{c['adj_pct']:.1f}%", c['rule']]
        for c in COMP_ROWS
    ]
    write_table(wb, '人岗薪酬对标与调薪落位', f'34名现有人岗员工USD宽带对标、红绿点判定与调薪落位明细（总调薪${adj_total_usd:,.0f} USD）',
                ['员工ID', '工号', '岗位编码', '岗位名称', '归属板块', '职级', '绩效',
                 '当前年薪(USD)', 'P25', 'P50', 'P75', 'Max', 'Compa-Ratio',
                 '红绿点分类', '目标落位(USD)', '年度调薪(USD)', '调薪折合CNY', '调薪幅度', '命中规则与处置说明'],
                comp_sheet_rows, [10, 12, 10, 24, 16, 8, 7, 13, 10, 10, 10, 10, 12, 20, 13, 13, 13, 10, 44])

    # ---------- Sheet 7: 预算测算与口径说明 ----------
    blocks_order = ['杭州总部中台', 'Amazon US/EU', 'Shopify独立站', 'TikTok Shop US/UK', 'Mercado Libre MX']
    b_rows = []
    for blk in blocks_order:
        cs = [c for c in COMP_ROWS if c['block'] == blk]
        sps = [sp for sp in ROLE_SPAN if sp['block'] == blk]
        cur_hc = len(cs)
        new_hc = sum(sp['hc_delta'] for sp in sps)
        b_pay = sum(c['salary'] for c in cs)
        b_adj = sum(c['adj_usd'] for c in cs)
        b_new = sum(sp['hc_delta'] * ROLE_MAP[sp['pos']]['p50'] for sp in sps)
        b_rows.append([
            blk, cur_hc, new_hc, cur_hc + new_hc,
            b_pay, b_adj, f"{b_adj/b_pay*100:.2f}%",
            b_new, b_adj + b_new, round((b_adj + b_new) * FX_USD_CNY, 2),
        ])
    b_rows.append([
        '合计（16岗全盘）', len(COMP_ROWS), new_hc_cnt, len(COMP_ROWS) + new_hc_cnt,
        base_payroll_usd, adj_total_usd, f"{adj_total_usd/base_payroll_usd*100:.2f}%",
        new_hc_cost_usd, total_inc_usd, round(total_inc_usd * FX_USD_CNY, 2),
    ])
    write_table(wb, '预算测算与口径说明', f'分板块2026年度调薪与新编预算汇总（存量调薪预算上限5.0%=${budget_cap_usd:,.0f} USD，实测达标）',
                ['组织板块', '现状HC', '2026新增HC', '规划总HC', '现行固薪基数(USD)',
                 '存量调薪成本(USD)', '存量调薪率', '新编按P50预算(USD)', '总增投成本(USD)', '总增投折合CNY(@7.10)'],
                b_rows, [20, 10, 12, 10, 18, 16, 12, 18, 16, 20])

    # 在同一张表底部追加口径与边界声明行
    ws_b = wb['预算测算与口径说明']
    ws_b.append([])
    ws_b.append(['口径与边界声明', '说明', '依据'])
    notes = [
        ['币种与汇率', f'全表采用USD为主口径，固定汇率USD/CNY={FX_USD_CNY:.2f}对照（2025-10均值锚点）', 'ORG-02'],
        ['调薪预算约束', f'存量调薪${adj_total_usd:,.0f}占固薪${base_payroll_usd:,.0f}的{adj_total_usd/base_payroll_usd*100:.2f}%，严格低于5.0%预算上限${budget_cap_usd:,.0f}', 'COMP-04'],
        ['与T6国内门店区隔', '本方案仅覆盖棉朵BloomBaby海外4大电商区域及杭州出海支撑中台，不含国内直营店SH-S01/CD-S01及O2O门店职级晋升口径', 'ORG-01'],
        ['数据血缘', 'GMV/SKU←附件01；16岗与USD宽带←附件02；RACI草案←附件03；34人在编台账←附件04；规则←附件05', '全部附件'],
    ]
    for n in notes:
        ws_b.append(n)
    wrap_all(ws_b, min_row=2)

    wb.save(os.path.join(DEL, '海外多平台岗位体系与RACI权责评估报告.xlsx'))


def build_stats():
    base_payroll_usd = sum(r['salary'] for r in COMP_ROWS)
    adj_total_usd = sum(r['adj_usd'] for r in COMP_ROWS)
    budget_cap_usd = round(base_payroll_usd * ADJ_BUDGET_CAP_PCT, 2)
    new_hc_cnt = sum(r['hc_delta'] for r in ROLE_SPAN)
    new_hc_cost_usd = sum(r['hc_delta'] * ROLE_MAP[r['pos']]['p50'] for r in ROLE_SPAN)
    total_inc_usd = adj_total_usd + new_hc_cost_usd

    dot_counts = {}
    for r in COMP_ROWS:
        dot_counts[r['dot']] = dot_counts.get(r['dot'], 0) + 1

    return dict(
        tid=TID,
        scenario='棉朵BloomBaby海外多平台电商与跨境本地化运营岗位体系及RACI权责矩阵设计',
        base_date=BASE_DATE,
        ltm_window=LTM_WINDOW,
        fx_usd_cny=FX_USD_CNY,
        roles_count=len(ROLES),
        hq_roles=[r['pos'] for r in ROLES if r['pos'] in HQ_ROLES],
        local_roles=[r['pos'] for r in ROLES if r['pos'] in LOCAL_ROLES],
        employees_count=len(EMPLOYEES),
        target_2026_hc=len(EMPLOYEES) + new_hc_cnt,
        new_hc_delta=new_hc_cnt,
        business_scale=dict(
            total_ltm_gmv_usd=TOTAL_GMV_USD,
            total_ltm_gmv_cny=round(TOTAL_GMV_USD * FX_USD_CNY, 2),
            per_hc_all_usd=round(TOTAL_GMV_USD / len(EMPLOYEES), 2),
            distinct_master_skus=DISTINCT_SKU_CNT,
            site_sku_nodes=SITE_SKU_NODE_CNT,
            regions={r['region']: r for r in REG_SUMMARY},
        ),
        raci_audit=dict(
            activities_count=len(ACTIVITIES),
            draft_ok_count=RACI_DRAFT_OK,
            draft_ok_pct=round(RACI_DRAFT_OK / len(ACTIVITIES) * 100, 1),
            final_ok_count=RACI_FINAL_OK,
            final_ok_pct=round(RACI_FINAL_OK / len(ACTIVITIES) * 100, 1),
            draft_defects={
                d['act_id']: d['status'] for d in RACI_AUDIT_DRAFT if not d['ok']
            },
            final_assignments={
                f['act_id']: dict(A=f['a_roles'], R=f['r_roles']) for f in RACI_AUDIT_FINAL
            },
        ),
        span_check={
            sp['pos']: sp for sp in ROLE_SPAN if sp['sku_cap'] is not None
        },
        compensation=dict(
            base_payroll_usd=base_payroll_usd,
            base_payroll_cny=round(base_payroll_usd * FX_USD_CNY, 2),
            adj_budget_cap_pct=ADJ_BUDGET_CAP_PCT * 100,
            adj_budget_cap_usd=budget_cap_usd,
            adj_total_usd=adj_total_usd,
            adj_total_cny=round(adj_total_usd * FX_USD_CNY, 2),
            adj_ratio_pct=round(adj_total_usd / base_payroll_usd * 100, 2),
            within_budget=(adj_total_usd <= budget_cap_usd),
            adj_employees_count=sum(1 for r in COMP_ROWS if r['adj_usd'] > 0),
            frozen_or_unchanged_count=sum(1 for r in COMP_ROWS if r['adj_usd'] == 0),
            dot_distribution=dot_counts,
            red_low_emps=[r['emp'] for r in COMP_ROWS if '红点低位' in r['dot']],
            red_high_emps=[r['emp'] for r in COMP_ROWS if '红点超限' in r['dot']],
            new_hc_cost_usd=new_hc_cost_usd,
            new_hc_cost_cny=round(new_hc_cost_usd * FX_USD_CNY, 2),
            total_2026_inc_usd=total_inc_usd,
            total_2026_inc_cny=round(total_inc_usd * FX_USD_CNY, 2),
            employee_details={r['emp']: r for r in COMP_ROWS},
        ),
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
    print('GMV USD:', stats['business_scale']['total_ltm_gmv_usd'],
          'CNY:', stats['business_scale']['total_ltm_gmv_cny'],
          'SKUs:', stats['business_scale']['distinct_master_skus'], '/', stats['business_scale']['site_sku_nodes'])
    print('RACI draft:', stats['raci_audit']['draft_ok_count'], '->', stats['raci_audit']['final_ok_count'])
    print('RACI defects:', json.dumps(stats['raci_audit']['draft_defects'], ensure_ascii=False))
    for k, v in stats['span_check'].items():
        print('SPAN', k, 'hc=', v['hc'], '->', v['target_hc'],
              'sku/hc=', v['sku_per_hc'], 'load%=', v['sku_load_pct'],
              'gmv/hc=', v['gmv_per_hc'], 'attain%=', v['gmv_attain_pct'],
              '2026_load%=', v['fut_load_pct'], v['status'])
    comp = stats['compensation']
    print('COMP base=', comp['base_payroll_usd'], 'adj=', comp['adj_total_usd'],
          f"({comp['adj_ratio_pct']}%) cap={comp['adj_budget_cap_usd']} ok={comp['within_budget']}",
          'new_hc_cost=', comp['new_hc_cost_usd'], 'total_inc=', comp['total_2026_inc_usd'])
    print('DOTS:', json.dumps(comp['dot_distribution'], ensure_ascii=False))


if __name__ == '__main__':
    main()
