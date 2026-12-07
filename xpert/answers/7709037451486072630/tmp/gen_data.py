#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037451486072630 筛选直播商品货盘（P2 meta_hit=false）
# 场景：棉朵BloomBaby 抖音日常日播稳定复购货盘筛选（30 候选 SKU → 精选 18 款入池 + 4 款替补备选，纯 CNY，锚点 2025-11-25）。
# 与同 s3 姊妹题差异化：
#   - T5 (7709037451486236470)：双12大促巅峰专场爆发货盘筛选（32进16，大促10天备货/价保红线/机制让利≥15%）
#   - T8 (7709037488291991350)：TikTok Shop US 圣诞季跨境直播货盘筛选（26进14，USD/美西海外仓/CPSC合规）
#   - 本题 T4：国内抖音日常品牌自播稳定复购货盘筛选（30进18，CNY/杭州主仓DOS≥3天/四象限配比4+6+5+3/R1~R4硬红线）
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

TID = '7709037451486072630'
ANCHOR_DATE = '2025-11-25'
WINDOW = '2025-10-26~2025-11-24'
WAREHOUSE = '杭州主仓'

# 规则阈值与象限配额（DY-POOL-01~08，全部写入附件05）
MIN_DOS = 3.0
MAX_RETURN_RATE = 0.18
ROLE_FLOOR = {
    '引流钩子款': 0.00,
    '常规主力爆款': 0.18,
    '高毛利利润款': 0.30,
    '新品测款': 0.15,
}
ROLE_QUOTA = {
    '引流钩子款': 4,
    '常规主力爆款': 6,
    '高毛利利润款': 5,
    '新品测款': 3,
}
ROLE_SHARE_TARGET = {
    '引流钩子款': '20%（精确配额4款）',
    '常规主力爆款': '35%（精确配额6款）',
    '高毛利利润款': '30%（精确配额5款）',
    '新品测款': '15%（精确配额3款）',
}
ROLES_ORDER = ['引流钩子款', '常规主力爆款', '高毛利利润款', '新品测款']

# ============================================================
# 30 候选 SKU 原始输入数据（全部指标均从下述原始计数/价格/费率/库存实时计算）
# 注：所有单件净毛利设计为精确2位小数，确保 unit_profit * qty == profit30 零尾差
# ============================================================
SKUS = [
    # ---------- 一、引流钩子款（C01~C07，共7款，配额4款，淘汰2款，备选1款） ----------
    dict(cid='C01', sku='FW-80-5P', name='棉朵婴儿手口湿巾80抽×5包', cat1='消耗品', cat2='湿巾',
         spec='80抽×5大包', launch_date='2023-08-12', role='引流钩子款', slot_type='开场/整点引流品', slot_min=5,
         qc_batch='QC-2025Q4-01', qc_result='合格', label_status='已过审', qc_note='EDI纯水+无敏检测合格',
         tag_price=49.90, live_price=29.90, cost=18.20, plat_rate=0.02, comm_rate=0.03, ads_rate=0.15, ship_fee=3.80,
         impr=280000, clicks=100000, orders=8800, qty=9000, cust=7500, repeat_cust=2100,
         shipped=9000, returns=225, tot_rev=4000, good_rev=3920, ret_reason='偶发运输外箱压痕',
         phys_stock=4800, locked_stock=400, safety_stock=800, expiry_flag='正常', restock_eta='2025-11-28', stock_note='库存充足',
         avg7_qty=310, oos_alerts=0, lead_days=7),
    dict(cid='C02', sku='MP-60-2P', name='棉朵隔尿垫60×80cm两片装', cat1='家居', cat2='床品',
         spec='60×80cm×2片', launch_date='2024-03-10', role='引流钩子款', slot_type='半点过品引流', slot_min=5,
         qc_batch='QC-2025Q4-02', qc_result='合格', label_status='已过审', qc_note='A类婴幼儿标准合格',
         tag_price=39.90, live_price=24.90, cost=13.50, plat_rate=0.05, comm_rate=0.03, ads_rate=0.12, ship_fee=3.80,
         impr=190000, clicks=80000, orders=7040, qty=7500, cust=6500, repeat_cust=1300,
         shipped=7500, returns=300, tot_rev=3000, good_rev=2925, ret_reason='尺寸买错换货',
         phys_stock=3200, locked_stock=300, safety_stock=600, expiry_flag='正常', restock_eta='2025-11-29', stock_note='库存充足',
         avg7_qty=255, oos_alerts=0, lead_days=10),
    dict(cid='C03', sku='CM-30-T', name='棉朵舒缓护臀膏30ml随行装', cat1='洗护', cat2='护肤',
         spec='30ml便携支', launch_date='2024-06-18', role='引流钩子款', slot_type='新手妈妈拉新钩子', slot_min=4,
         qc_batch='QC-2025Q4-03', qc_result='合格', label_status='已过审', qc_note='药监局备案齐全',
         tag_price=35.00, live_price=19.90, cost=9.60, plat_rate=0.02, comm_rate=0.03, ads_rate=0.15, ship_fee=3.50,
         impr=190000, clicks=60000, orders=4500, qty=4500, cust=4200, repeat_cust=924,
         shipped=4500, returns=225, tot_rev=2000, good_rev=1930, ret_reason='个人肤质偏好退货',
         phys_stock=2100, locked_stock=150, safety_stock=450, expiry_flag='正常', restock_eta='2025-12-01', stock_note='库存健康',
         avg7_qty=152, oos_alerts=0, lead_days=12),
    dict(cid='C04', sku='NB-TR-18', name='棉朵超薄透气纸尿裤体验装18片', cat1='消耗品', cat2='纸尿裤',
         spec='NB/S码18片装', launch_date='2024-01-20', role='引流钩子款', slot_type='老带新试用钩子', slot_min=5,
         qc_batch='QC-2025Q4-04', qc_result='合格', label_status='已过审', qc_note='皮肤刺激性测试通过',
         tag_price=29.90, live_price=19.90, cost=11.00, plat_rate=0.02, comm_rate=0.03, ads_rate=0.15, ship_fee=3.80,
         impr=140000, clicks=60000, orders=4200, qty=4500, cust=4000, repeat_cust=1040,
         shipped=4500, returns=180, tot_rev=1500, good_rev=1440, ret_reason='拍错尺码',
         phys_stock=1180, locked_stock=200, safety_stock=500, expiry_flag='正常', restock_eta='2025-11-26', stock_note='临界可售3.20天，明日补货到仓',
         avg7_qty=155, oos_alerts=1, lead_days=5),
    dict(cid='C05', sku='SC-180-B', name='棉朵重力球吸管训练杯180ml', cat1='喂养', cat2='学饮杯',
         spec='180ml PPSU', launch_date='2024-05-09', role='引流钩子款', slot_type='喂养阶段拉新钩子', slot_min=5,
         qc_batch='QC-2025Q4-05', qc_result='合格', label_status='已过审', qc_note='食品接触级检测合格',
         tag_price=59.00, live_price=39.90, cost=25.50, plat_rate=0.02, comm_rate=0.03, ads_rate=0.15, ship_fee=4.80,
         impr=120000, clicks=50000, orders=3000, qty=3000, cust=2800, repeat_cust=420,
         shipped=3000, returns=240, tot_rev=1000, good_rev=955, ret_reason='宝宝吸管咬痕误退',
         phys_stock=1200, locked_stock=100, safety_stock=300, expiry_flag='正常', restock_eta='2025-12-03', stock_note='临界正毛利(4.06%)，引流替补',
         avg7_qty=102, oos_alerts=0, lead_days=14),
    dict(cid='C06', sku='FW-20-6P', name='棉朵便携随身湿巾20抽×6包', cat1='消耗品', cat2='湿巾',
         spec='20抽×6包', launch_date='2024-02-14', role='引流钩子款', slot_type='出行便携引流', slot_min=4,
         qc_batch='QC-2025Q4-06', qc_result='合格', label_status='已过审', qc_note='抽检合格',
         tag_price=24.90, live_price=16.90, cost=9.30, plat_rate=0.02, comm_rate=0.03, ads_rate=0.15, ship_fee=3.40,
         impr=120000, clicks=50000, orders=3500, qty=3600, cust=3000, repeat_cust=780,
         shipped=3600, returns=108, tot_rev=1200, good_rev=1170, ret_reason='物流延迟退款',
         phys_stock=556, locked_stock=140, safety_stock=200, expiry_flag='正常', restock_eta='2025-12-05', stock_note='可用仅216件(DOS=1.80天)触发断货告警',
         avg7_qty=126, oos_alerts=3, lead_days=10),
    dict(cid='C07', sku='CT-99-3P', name='棉朵纯棉干湿两用柔巾3包体验装', cat1='消耗品', cat2='棉柔巾',
         spec='80抽×3包', launch_date='2024-07-01', role='引流钩子款', slot_type='低价福利款', slot_min=3,
         qc_batch='QC-2025Q4-07', qc_result='合格', label_status='已过审', qc_note='抽检合格',
         tag_price=19.90, live_price=9.90, cost=5.60, plat_rate=0.02, comm_rate=0.03, ads_rate=0.15, ship_fee=3.20,
         impr=300000, clicks=120000, orders=11400, qty=12000, cust=11000, repeat_cust=2200,
         shipped=12000, returns=960, tot_rev=3000, good_rev=2865, ret_reason='包装挤压退货',
         phys_stock=6500, locked_stock=300, safety_stock=900, expiry_flag='正常', restock_eta='2025-12-02', stock_note='价格倒挂负毛利引流',
         avg7_qty=410, oos_alerts=0, lead_days=7),

    # ---------- 二、常规主力爆款（C08~C16，共9款，配额6款，淘汰2款，备选1款） ----------
    dict(cid='C08', sku='NB-DB01-BX', name='棉朵云柔透气纸尿裤日用箱装4包', cat1='消耗品', cat2='纸尿裤',
         spec='M/L/XL码×4包整箱', launch_date='2023-06-01', role='常规主力爆款', slot_type='核心循环主推', slot_min=10,
         qc_batch='QC-2025Q4-08', qc_result='合格', label_status='已过审', qc_note='透气性/回渗量优等品',
         tag_price=299.00, live_price=219.00, cost=122.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.10, ship_fee=9.00,
         impr=500000, clicks=100000, orders=8800, qty=4500, cust=4000, repeat_cust=1160,
         shipped=4500, returns=135, tot_rev=3000, good_rev=2940, ret_reason='尺码调换',
         phys_stock=2800, locked_stock=250, safety_stock=600, expiry_flag='正常', restock_eta='2025-11-29', stock_note='核心爆款库存稳健',
         avg7_qty=155, oos_alerts=0, lead_days=7),
    dict(cid='C09', sku='NB-Pull-BX', name='棉朵泡泡腰围拉拉裤囤货箱4包', cat1='消耗品', cat2='纸尿裤',
         spec='L/XL/XXL×4包整箱', launch_date='2023-09-15', role='常规主力爆款', slot_type='黄金时段连带爆款', slot_min=10,
         qc_batch='QC-2025Q4-09', qc_result='合格', label_status='已过审', qc_note='吸水量抽检合格',
         tag_price=319.00, live_price=239.00, cost=135.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.10, ship_fee=9.50,
         impr=400000, clicks=80000, orders=5440, qty=3000, cust=2800, repeat_cust=756,
         shipped=3000, returns=120, tot_rev=2000, good_rev=1950, ret_reason='拍错尺码',
         phys_stock=1900, locked_stock=150, safety_stock=450, expiry_flag='正常', restock_eta='2025-11-30', stock_note='库存充足',
         avg7_qty=104, oos_alerts=0, lead_days=7),
    dict(cid='C10', sku='BS-300-2P', name='棉朵二类婴儿洗发沐浴露2瓶装', cat1='洗护', cat2='洗护',
         spec='300ml×2瓶', launch_date='2023-11-01', role='常规主力爆款', slot_type='洗护复购爆款', slot_min=8,
         qc_batch='QC-2025Q4-10', qc_result='合格', label_status='已过审', qc_note='无泪配方微生物检测合格',
         tag_price=139.00, live_price=99.00, cost=49.50, plat_rate=0.02, comm_rate=0.04, ads_rate=0.11, ship_fee=5.50,
         impr=250000, clicks=60000, orders=4200, qty=4500, cust=4000, repeat_cust=880,
         shipped=4500, returns=225, tot_rev=2000, good_rev=1944, ret_reason='泵头偶发漏液补发',
         phys_stock=2400, locked_stock=200, safety_stock=500, expiry_flag='正常', restock_eta='2025-12-01', stock_note='库存充足',
         avg7_qty=150, oos_alerts=0, lead_days=10),
    dict(cid='C11', sku='NB-DB02-3P', name='棉朵安睡夜用纸尿裤3大包', cat1='消耗品', cat2='纸尿裤',
         spec='L/XL×3包', launch_date='2024-02-01', role='常规主力爆款', slot_type='夜用场景主力', slot_min=8,
         qc_batch='QC-2025Q4-11', qc_result='合格', label_status='已过审', qc_note='夜用干爽度合格',
         tag_price=249.00, live_price=179.00, cost=101.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.11, ship_fee=7.50,
         impr=280000, clicks=50000, orders=3400, qty=2400, cust=2200, repeat_cust=572,
         shipped=2400, returns=144, tot_rev=1500, good_rev=1440, ret_reason='尺码偏小换大一码',
         phys_stock=1450, locked_stock=120, safety_stock=330, expiry_flag='正常', restock_eta='2025-11-30', stock_note='库存充足',
         avg7_qty=82, oos_alerts=0, lead_days=7),
    dict(cid='C12', sku='CM-50-2P', name='棉朵氧化锌护臀膏50ml×2支', cat1='洗护', cat2='护肤',
         spec='50ml×2支家庭装', launch_date='2024-04-12', role='常规主力爆款', slot_type='连带复购主力', slot_min=7,
         qc_batch='QC-2025Q4-12', qc_result='合格', label_status='已过审', qc_note='特护备案合规',
         tag_price=118.00, live_price=79.00, cost=36.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.12, ship_fee=4.80,
         impr=200000, clicks=50000, orders=3500, qty=3600, cust=3200, repeat_cust=704,
         shipped=3600, returns=180, tot_rev=1500, good_rev=1434, ret_reason='误拍重复下单',
         phys_stock=1800, locked_stock=150, safety_stock=350, expiry_flag='正常', restock_eta='2025-12-02', stock_note='库存健康',
         avg7_qty=120, oos_alerts=0, lead_days=10),
    dict(cid='C13', sku='BF-150-2P', name='棉朵防胀气PPSU奶瓶150ml双瓶装', cat1='喂养', cat2='奶瓶',
         spec='150ml×2支含S/M奶嘴', launch_date='2023-12-10', role='常规主力爆款', slot_type='喂养痛点主力', slot_min=8,
         qc_batch='QC-2025Q4-13', qc_result='合格', label_status='已过审', qc_note='双酚A未检出合格',
         tag_price=199.00, live_price=149.00, cost=82.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.11, ship_fee=5.50,
         impr=192000, clicks=40000, orders=2720, qty=1800, cust=1700, repeat_cust=221,
         shipped=1800, returns=162, tot_rev=1000, good_rev=960, ret_reason='奶嘴流速换货',
         phys_stock=960, locked_stock=80, safety_stock=220, expiry_flag='正常', restock_eta='2025-12-01', stock_note='与C14同分76，凭更高GPM胜出入主池',
         avg7_qty=62, oos_alerts=0, lead_days=12),
    dict(cid='C14', sku='PT-03', name='棉朵恒温调奶水壶1.5L静音版', cat1='喂养', cat2='水具',
         spec='1.5L高硼硅玻璃', launch_date='2024-03-22', role='常规主力爆款', slot_type='待机替补主力', slot_min=8,
         qc_batch='QC-2025Q4-14', qc_result='合格', label_status='已过审', qc_note='3C认证+食品级检测合格',
         tag_price=299.00, live_price=219.00, cost=128.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.12, ship_fee=10.50,
         impr=230000, clicks=40000, orders=2760, qty=1350, cust=1300, repeat_cust=182,
         shipped=1350, returns=135, tot_rev=800, good_rev=768, ret_reason='体积与台面预期差异',
         phys_stock=800, locked_stock=50, safety_stock=150, expiry_flag='正常', restock_eta='2025-12-03', stock_note='与C13同分76因GPM较低惜败且爆款满额溢出→替补第1顺位',
         avg7_qty=46, oos_alerts=0, lead_days=14),
    dict(cid='C15', sku='HO-150', name='棉朵冷榨有机宝宝核桃油150ml', cat1='辅食', cat2='辅食油',
         spec='150ml避光玻璃瓶', launch_date='2024-05-01', role='常规主力爆款', slot_type='辅食连带爆款', slot_min=7,
         qc_batch='QC-2025Q4-15', qc_result='合格', label_status='整改中', qc_note='抖音婴幼儿辅食标签营养宣称字号整改未过审',
         tag_price=129.00, live_price=89.00, cost=44.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.10, ship_fee=5.00,
         impr=200000, clicks=50000, orders=4000, qty=3600, cust=3000, repeat_cust=780,
         shipped=3600, returns=144, tot_rev=1500, good_rev=1460, ret_reason='极少瓶盖磕碰',
         phys_stock=1800, locked_stock=120, safety_stock=360, expiry_flag='正常', restock_eta='2025-12-01', stock_note='标签未过审禁止排播',
         avg7_qty=122, oos_alerts=0, lead_days=10),
    dict(cid='C16', sku='BF-250-2P', name='棉朵防胀气宽口径奶瓶250ml双瓶', cat1='喂养', cat2='奶瓶',
         spec='250ml×2支', launch_date='2023-12-10', role='常规主力爆款', slot_type='喂养大号奶瓶', slot_min=7,
         qc_batch='QC-2025Q4-16', qc_result='合格', label_status='已过审', qc_note='抽检合格',
         tag_price=219.00, live_price=149.00, cost=92.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.13, ship_fee=5.50,
         impr=480000, clicks=60000, orders=3000, qty=2700, cust=2500, repeat_cust=350,
         shipped=2700, returns=378, tot_rev=1200, good_rev=1128, ret_reason='宝宝不适应奶嘴材质',
         phys_stock=456, locked_stock=90, safety_stock=150, expiry_flag='正常', restock_eta='2025-12-06', stock_note='库存仅2.40天且毛利15.56%破18%底线',
         avg7_qty=95, oos_alerts=2, lead_days=12),

    # ---------- 三、高毛利利润款（C17~C24，共8款，配额5款，淘汰2款，备选1款） ----------
    dict(cid='C17', sku='BB-1000', name='棉朵高景观轻便折叠婴儿推车', cat1='出行', cat2='婴儿车',
         spec='双向可躺铝合金车架', launch_date='2023-07-20', role='高毛利利润款', slot_type='高客单利润压舱石', slot_min=12,
         qc_batch='QC-2025Q4-17', qc_result='合格', label_status='已过审', qc_note='3C童车认证+制动耐久合格',
         tag_price=1899.00, live_price=1399.00, cost=640.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.09, ship_fee=28.00,
         impr=250000, clicks=30000, orders=2040, qty=360, cust=360, repeat_cust=27,
         shipped=360, returns=32, tot_rev=600, good_rev=585, ret_reason='后备箱尺寸不匹配退回',
         phys_stock=240, locked_stock=20, safety_stock=40, expiry_flag='正常', restock_eta='2025-12-04', stock_note='高GPM高利润压舱款',
         avg7_qty=12, oos_alerts=0, lead_days=15),
    dict(cid='C18', sku='CS-200', name='棉朵360°旋转i-Size安全座椅', cat1='出行', cat2='安全座椅',
         spec='0-7岁ISOFIX接口', launch_date='2023-10-15', role='高毛利利润款', slot_type='核心利润专场款', slot_min=12,
         qc_batch='QC-2025Q4-18', qc_result='合格', label_status='已过审', qc_note='ECE R129+3C双认证合格',
         tag_price=1499.00, live_price=1099.00, cost=495.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.10, ship_fee=25.00,
         impr=210000, clicks=25000, orders=1250, qty=300, cust=300, repeat_cust=27,
         shipped=300, returns=24, tot_rev=500, good_rev=486, ret_reason='车型接口确认误购',
         phys_stock=200, locked_stock=15, safety_stock=35, expiry_flag='正常', restock_eta='2025-12-05', stock_note='安全座椅库存充沛',
         avg7_qty=10, oos_alerts=0, lead_days=15),
    dict(cid='C19', sku='CM-90', name='棉朵护脊透气独立弹簧婴儿床垫', cat1='家居', cat2='床垫',
         spec='70×130cm标准床', launch_date='2024-01-10', role='高毛利利润款', slot_type='睡眠场景利润款', slot_min=10,
         qc_batch='QC-2025Q4-19', qc_result='合格', label_status='已过审', qc_note='甲醛未检出+阻燃合格',
         tag_price=899.00, live_price=699.00, cost=315.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.09, ship_fee=22.00,
         impr=140000, clicks=20000, orders=1360, qty=300, cust=290, repeat_cust=38,
         shipped=300, returns=24, tot_rev=500, good_rev=486, ret_reason='床垫尺码量错退回',
         phys_stock=220, locked_stock=20, safety_stock=50, expiry_flag='正常', restock_eta='2025-12-03', stock_note='库存健康',
         avg7_qty=10, oos_alerts=0, lead_days=14),
    dict(cid='C20', sku='FM-02', name='棉朵蒸煮搅拌一体辅食料理机', cat1='喂养', cat2='辅食电器',
         spec='玻璃杯体800ml', launch_date='2024-03-05', role='高毛利利润款', slot_type='辅食电器利润款', slot_min=10,
         qc_batch='QC-2025Q4-20', qc_result='合格', label_status='已过审', qc_note='3C认证+噪音测试合格',
         tag_price=599.00, live_price=429.00, cost=195.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.10, ship_fee=12.00,
         impr=150000, clicks=30000, orders=1980, qty=450, cust=440, repeat_cust=66,
         shipped=450, returns=45, tot_rev=600, good_rev=576, ret_reason='刀头清洗咨询退换',
         phys_stock=280, locked_stock=30, safety_stock=70, expiry_flag='正常', restock_eta='2025-12-02', stock_note='库存健康',
         avg7_qty=15, oos_alerts=0, lead_days=12),
    dict(cid='C21', sku='BS-4P', name='棉朵新疆长绒棉婴儿床品4件套', cat1='家居', cat2='床品',
         spec='全棉A类被套枕套床笠', launch_date='2024-02-28', role='高毛利利润款', slot_type='床品高频利润款', slot_min=9,
         qc_batch='QC-2025Q4-21', qc_result='合格', label_status='已过审', qc_note='A类无荧光剂检测合格',
         tag_price=459.00, live_price=329.00, cost=155.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.10, ship_fee=10.00,
         impr=150000, clicks=35000, orders=2450, qty=600, cust=560, repeat_cust=112,
         shipped=600, returns=60, tot_rev=800, good_rev=768, ret_reason='花色更换',
         phys_stock=350, locked_stock=30, safety_stock=80, expiry_flag='正常', restock_eta='2025-12-01', stock_note='压线过30%净毛利(30.85%)入池',
         avg7_qty=20, oos_alerts=0, lead_days=10),
    dict(cid='C22', sku='MB-300', name='棉朵新生儿车载两用安全提篮', cat1='出行', cat2='提篮',
         spec='0-15个月含遮阳棚', launch_date='2024-04-20', role='高毛利利润款', slot_type='出行利润备选款', slot_min=10,
         qc_batch='QC-2025Q4-22', qc_result='合格', label_status='已过审', qc_note='3C认证+提手承重合格',
         tag_price=999.00, live_price=749.00, cost=355.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.10, ship_fee=20.00,
         impr=120000, clicks=20000, orders=1340, qty=210, cust=200, repeat_cust=20,
         shipped=210, returns=36, tot_rev=400, good_rev=382, ret_reason='临产提前买错尺寸(退货率17.14%压线过18%)',
         phys_stock=160, locked_stock=10, safety_stock=30, expiry_flag='正常', restock_eta='2025-12-04', stock_note='退货率17.14%压线过关，高分溢出转利润第1替补',
         avg7_qty=7, oos_alerts=0, lead_days=14),
    dict(cid='C23', sku='SW-01', name='棉朵四季恒温防惊跳分腿睡袋', cat1='家居', cat2='睡袋',
         spec='S/M/L竹棉恒温款', launch_date='2024-09-01', role='高毛利利润款', slot_type='换季睡眠款', slot_min=8,
         qc_batch='QC-2025Q4-23', qc_result='合格', label_status='已过审', qc_note='A类安全标准合格',
         tag_price=329.00, live_price=229.00, cost=115.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.12, ship_fee=6.00,
         impr=420000, clicks=60000, orders=3600, qty=1500, cust=1400, repeat_cust=224,
         shipped=1500, returns=180, tot_rev=900, good_rev=864, ret_reason='厚度选错换码',
         phys_stock=850, locked_stock=50, safety_stock=150, expiry_flag='正常', restock_eta='2025-12-02', stock_note='净毛利26.16%跌破利润款30%底线',
         avg7_qty=52, oos_alerts=0, lead_days=10),
    dict(cid='C24', sku='RC-500', name='棉朵智能声控电动哄睡摇椅', cat1='家居', cat2='哄睡神器',
         spec='蓝牙+五档摇摆', launch_date='2024-08-15', role='高毛利利润款', slot_type='高端家居款', slot_min=10,
         qc_batch='QC-2025Q4-24', qc_result='合格', label_status='已过审', qc_note='电机安全测试合格',
         tag_price=1099.00, live_price=799.00, cost=370.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.09, ship_fee=24.00,
         impr=380000, clicks=40000, orders=1600, qty=450, cust=450, repeat_cust=24,
         shipped=450, returns=104, tot_rev=600, good_rev=528, ret_reason='组装复杂+运输磕碰导致高退货(23.11%)',
         phys_stock=280, locked_stock=15, safety_stock=45, expiry_flag='正常', restock_eta='2025-12-06', stock_note='退货率23.11%踩R4黑洞红线',
         avg7_qty=15, oos_alerts=0, lead_days=15),

    # ---------- 四、新品测款（C25~C30，共6款，配额3款，淘汰2款，备选1款） ----------
    dict(cid='C25', sku='TK-100', name='棉朵榉木早教大颗粒积木100粒', cat1='玩具', cat2='益智玩具',
         spec='100粒收纳桶装', launch_date='2025-10-15', role='新品测款', slot_type='益智新品测款', slot_min=7,
         qc_batch='QC-2025Q4-25', qc_result='合格', label_status='已过审', qc_note='EN71+3C玩具安全合格',
         tag_price=249.00, live_price=169.00, cost=84.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.11, ship_fee=9.00,
         impr=100000, clicks=20000, orders=1400, qty=900, cust=860, repeat_cust=112,
         shipped=900, returns=72, tot_rev=500, good_rev=482, ret_reason='礼盒压角换新',
         phys_stock=720, locked_stock=60, safety_stock=150, expiry_flag='正常', restock_eta='2025-12-03', stock_note='新品表现最优',
         avg7_qty=32, oos_alerts=0, lead_days=12),
    dict(cid='C26', sku='HT-01', name='棉朵透气网眼腰凳婴儿背带', cat1='出行', cat2='背带',
         spec='四季款0-36个月', launch_date='2025-10-18', role='新品测款', slot_type='出行轻便新品', slot_min=7,
         qc_batch='QC-2025Q4-26', qc_result='合格', label_status='已过审', qc_note='扣具拉力测试合格',
         tag_price=329.00, live_price=239.00, cost=118.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.11, ship_fee=9.50,
         impr=90000, clicks=18000, orders=1188, qty=450, cust=440, repeat_cust=44,
         shipped=450, returns=45, tot_rev=400, good_rev=382, ret_reason='腰围调节不适',
         phys_stock=400, locked_stock=30, safety_stock=90, expiry_flag='正常', restock_eta='2025-12-04', stock_note='新品数据稳健',
         avg7_qty=16, oos_alerts=0, lead_days=14),
    dict(cid='C27', sku='NP-01', name='棉朵无感无缝升降婴儿床护栏', cat1='家居', cat2='安全护栏',
         spec='2.0米单片装', launch_date='2025-10-20', role='新品测款', slot_type='居家防护新品', slot_min=7,
         qc_batch='QC-2025Q4-27', qc_result='合格', label_status='已过审', qc_note='防卡夹测试合格',
         tag_price=399.00, live_price=289.00, cost=148.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.12, ship_fee=16.00,
         impr=80000, clicks=15000, orders=750, qty=300, cust=290, repeat_cust=40,
         shipped=300, returns=36, tot_rev=300, good_rev=286, ret_reason='床架间隙测量误拍',
         phys_stock=260, locked_stock=20, safety_stock=60, expiry_flag='正常', restock_eta='2025-12-05', stock_note='顺利入新品池第3席',
         avg7_qty=10, oos_alerts=0, lead_days=15),
    dict(cid='C28', sku='SW-60', name='棉朵婴儿曼哈顿感统抚触球套装', cat1='玩具', cat2='感统玩具',
         spec='6件礼盒装', launch_date='2025-10-22', role='新品测款', slot_type='早教感统新品', slot_min=6,
         qc_batch='QC-2025Q4-28', qc_result='合格', label_status='已过审', qc_note='食品级TPU咬胶合格',
         tag_price=169.00, live_price=119.00, cost=58.00, plat_rate=0.05, comm_rate=0.04, ads_rate=0.12, ship_fee=6.50,
         impr=75000, clicks=16000, orders=760, qty=450, cust=430, repeat_cust=38,
         shipped=450, returns=45, tot_rev=300, good_rev=280, ret_reason='礼品盒破损',
         phys_stock=380, locked_stock=30, safety_stock=80, expiry_flag='正常', restock_eta='2025-12-04', stock_note='新品配额满额溢出转第1替补',
         avg7_qty=15, oos_alerts=0, lead_days=12),
    dict(cid='C29', sku='WN-02', name='棉朵二合一恒温温奶消毒器', cat1='喂养', cat2='喂养电器',
         spec='双瓶触控恒温款', launch_date='2025-10-16', role='新品测款', slot_type='喂养电器测款', slot_min=7,
         qc_batch='QC-2025Q4-29', qc_result='不合格', label_status='已过审', qc_note='季度抽检恒温探头±2.5℃超标（国标±1℃），退厂整改中',
         tag_price=359.00, live_price=249.00, cost=125.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.11, ship_fee=10.00,
         impr=90000, clicks=20000, orders=1200, qty=450, cust=440, repeat_cust=52,
         shipped=450, returns=54, tot_rev=400, good_rev=372, ret_reason='偶发温差反馈',
         phys_stock=300, locked_stock=20, safety_stock=60, expiry_flag='正常', restock_eta='2025-12-10', stock_note='质检抽检不合格一票淘汰',
         avg7_qty=16, oos_alerts=0, lead_days=15),
    dict(cid='C30', sku='FP-08', name='棉朵硅胶分格吸盘辅食餐盘套装', cat1='喂养', cat2='餐具',
         spec='餐盘+软勺+围兜', launch_date='2025-10-24', role='新品测款', slot_type='辅食餐具测款', slot_min=6,
         qc_batch='QC-2025Q4-30', qc_result='合格', label_status='已过审', qc_note='铂金硅胶检测合格',
         tag_price=119.00, live_price=79.00, cost=45.00, plat_rate=0.02, comm_rate=0.04, ads_rate=0.14, ship_fee=8.50,
         impr=240000, clicks=40000, orders=1280, qty=1200, cust=1150, repeat_cust=80,
         shipped=1200, returns=240, tot_rev=600, good_rev=522, ret_reason='桌面吸力不稳+异味退货(20.0%)',
         phys_stock=720, locked_stock=40, safety_stock=120, expiry_flag='正常', restock_eta='2025-12-06', stock_note='毛利12.28%<15%且退货20.0%>18%双红线淘汰',
         avg7_qty=40, oos_alerts=0, lead_days=12),
]


# ============================================================
# 评分函数（DY-POOL-01~08，完全从原始数据复算）
# ============================================================
def d1_conv_score(conv):
    if conv >= 0.085:
        return 20, f'转化率{conv*100:.2f}%≥8.5%'
    if conv >= 0.065:
        return 16, f'转化率{conv*100:.2f}%∈[6.5%,8.5%)'
    if conv >= 0.045:
        return 12, f'转化率{conv*100:.2f}%∈[4.5%,6.5%)'
    if conv >= 0.030:
        return 8, f'转化率{conv*100:.2f}%∈[3.0%,4.5%)'
    return 4, f'转化率{conv*100:.2f}%<3.0%'


def d2_gpm_score(gpm):
    if gpm >= 1600:
        return 25, f'GPM={gpm:.2f}元≥1600'
    if gpm >= 1200:
        return 20, f'GPM={gpm:.2f}元∈[1200,1600)'
    if gpm >= 850:
        return 15, f'GPM={gpm:.2f}元∈[850,1200)'
    if gpm >= 500:
        return 10, f'GPM={gpm:.2f}元∈[500,850)'
    return 5, f'GPM={gpm:.2f}元<500'


def d3_repurchase_score(rep):
    if rep >= 0.25:
        return 20, f'复购率{rep*100:.2f}%≥25.0%'
    if rep >= 0.18:
        return 16, f'复购率{rep*100:.2f}%∈[18.0%,25.0%)'
    if rep >= 0.12:
        return 12, f'复购率{rep*100:.2f}%∈[12.0%,18.0%)'
    if rep >= 0.06:
        return 8, f'复购率{rep*100:.2f}%∈[6.0%,12.0%)'
    return 4, f'复购率{rep*100:.2f}%<6.0%'


def d4_good_score(good):
    if good >= 0.97:
        return 15, f'好评率{good*100:.2f}%≥97.0%'
    if good >= 0.95:
        return 12, f'好评率{good*100:.2f}%∈[95.0%,97.0%)'
    if good >= 0.925:
        return 9, f'好评率{good*100:.2f}%∈[92.5%,95.0%)'
    if good >= 0.89:
        return 6, f'好评率{good*100:.2f}%∈[89.0%,92.5%)'
    return 3, f'好评率{good*100:.2f}%<89.0%'


def d5_profit_score(profit30):
    if profit30 >= 80000:
        return 20, f'近30天净毛利{profit30:,.2f}元≥80000'
    if profit30 >= 50000:
        return 16, f'近30天净毛利{profit30:,.2f}元∈[50000,80000)'
    if profit30 >= 25000:
        return 12, f'近30天净毛利{profit30:,.2f}元∈[25000,50000)'
    if profit30 >= 10000:
        return 8, f'近30天净毛利{profit30:,.2f}元∈[10000,25000)'
    if profit30 > 0:
        return 4, f'近30天净毛利{profit30:,.2f}元∈(0,10000)'
    return 0, f'近30天净毛利{profit30:,.2f}元≤0'


def compute_all():
    rows = []
    for s in SKUS:
        lp = s['live_price']
        tot_rate = round(s['plat_rate'] + s['comm_rate'] + s['ads_rate'], 6)
        unit_profit_raw = lp * (1.0 - tot_rate) - s['cost'] - s['ship_fee']
        unit_profit = round(unit_profit_raw, 2)
        assert abs(unit_profit_raw - unit_profit) < 1e-9, f"{s['cid']} unit_profit not exact 2dp: {unit_profit_raw}"
        net_margin = unit_profit / lp
        gmv30 = round(lp * s['qty'], 2)
        profit30 = round(unit_profit * s['qty'], 2)
        conv = s['orders'] / s['clicks']
        gpm = gmv30 / (s['impr'] / 1000.0)
        rep = s['repeat_cust'] / s['cust']
        ret_rate = s['returns'] / s['shipped']
        good_rate = s['good_rev'] / s['tot_rev']
        avail_stock = s['phys_stock'] - s['locked_stock'] - s['safety_stock']
        daily_qty = s['qty'] / 30.0
        assert abs(daily_qty - round(daily_qty)) < 1e-9, f"{s['cid']} qty not divisible by 30"
        dos = avail_stock / daily_qty

        red_lines = []
        red_reasons = []
        if s['qc_result'] != '合格' or s['label_status'] != '已过审':
            red_lines.append('R1')
            red_reasons.append(f"质检={s['qc_result']}/安全标签={s['label_status']}")
        if dos < MIN_DOS:
            red_lines.append('R2')
            red_reasons.append(f"可售天数DOS={dos:.2f}天<{MIN_DOS:.1f}天")
        floor = ROLE_FLOOR[s['role']]
        if net_margin < floor:
            red_lines.append('R3')
            red_reasons.append(f"净毛利率{net_margin*100:.2f}%<{s['role']}底线{floor*100:.0f}%")
        if ret_rate > MAX_RETURN_RATE:
            red_lines.append('R4')
            red_reasons.append(f"退货率{ret_rate*100:.2f}%>{MAX_RETURN_RATE*100:.0f}%")

        s1, n1 = d1_conv_score(conv)
        s2, n2 = d2_gpm_score(gpm)
        s3, n3 = d3_repurchase_score(rep)
        s4, n4 = d4_good_score(good_rate)
        s5, n5 = d5_profit_score(profit30)
        total_score = s1 + s2 + s3 + s4 + s5

        rows.append(dict(
            **s,
            tot_rate=tot_rate,
            unit_profit=unit_profit,
            net_margin=net_margin,
            gmv30=gmv30,
            profit30=profit30,
            conv=conv,
            gpm=gpm,
            rep=rep,
            ret_rate=ret_rate,
            good_rate=good_rate,
            avail_stock=avail_stock,
            daily_qty=int(daily_qty),
            dos=dos,
            red_lines=red_lines,
            red_reason='；'.join(red_reasons) if red_reasons else '全部通过',
            qualified=(len(red_lines) == 0),
            s1=s1, s2=s2, s3=s3, s4=s4, s5=s5,
            score_notes=[n1, n2, n3, n4, n5],
            total_score=total_score,
        ))

    # 象限内按 DY-POOL-06 排序合格品：综合得分↓ → GPM↓ → 净毛利率↓ → DOS↓ → cid↑
    for role in ROLES_ORDER:
        qual = [r for r in rows if r['role'] == role and r['qualified']]
        qual.sort(key=lambda r: (-r['total_score'], -round(r['gpm'], 2),
                                 -round(r['net_margin'], 6), -round(r['dos'], 4), r['cid']))
        quota = ROLE_QUOTA[role]
        for idx, r in enumerate(qual, 1):
            r['quad_rank'] = idx
            if idx <= quota:
                r['decision'] = '入选主池'
                r['backup_rank'] = None
                r['pool_note'] = f"{role}第{idx}/{quota}名入选"
            else:
                b_idx = idx - quota
                r['decision'] = '替补备选池'
                r['backup_rank'] = b_idx
                r['pool_note'] = f"{role}配额({quota}款)满额溢出→替补第{b_idx}顺位"
        for r in rows:
            if r['role'] == role and not r['qualified']:
                r['quad_rank'] = None
                r['backup_rank'] = None
                r['decision'] = '一票淘汰'
                r['pool_note'] = f"触犯{'+'.join(r['red_lines'])}：{r['red_reason']}"

    return rows


ROWS = compute_all()


def portfolio_metrics(subset):
    tot_gmv = sum(r['gmv30'] for r in subset)
    tot_impr_k = sum(r['impr'] / 1000.0 for r in subset)
    tot_profit = sum(r['profit30'] for r in subset)
    tot_shipped = sum(r['shipped'] for r in subset)
    tot_returns = sum(r['returns'] for r in subset)
    w_gpm = tot_gmv / tot_impr_k
    w_margin = tot_profit / tot_gmv
    w_ret = tot_returns / tot_shipped
    arith_ret = sum(r['ret_rate'] for r in subset) / len(subset)
    avg_score = sum(r['total_score'] for r in subset) / len(subset)
    return dict(
        count=len(subset),
        total_gmv=round(tot_gmv, 2),
        total_impr_k=round(tot_impr_k, 1),
        total_profit=round(tot_profit, 2),
        total_shipped=tot_shipped,
        total_returns=tot_returns,
        weighted_gpm=round(w_gpm, 2),
        weighted_margin_pct=round(w_margin * 100, 2),
        weighted_return_pct=round(w_ret * 100, 2),
        arith_return_pct=round(arith_ret * 100, 2),
        avg_score=round(avg_score, 2),
    )


def write_table(wb, sheet_name, title, headers, data_rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in data_rows:
        ws.append(row)
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


def generate_attachments():
    # ---------- 附件01 抖音日播候选商品主档与质检资质 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    m_rows = [[r['cid'], r['sku'], r['name'], r['cat1'], r['cat2'], r['spec'],
               r['launch_date'], r['role'], r['slot_type'], r['slot_min']] for r in ROWS]
    write_table(wb, '候选商品主档', f'棉朵BloomBaby抖音日常日播候选商品主档（锚点{ANCHOR_DATE}，共30款，纯CNY）',
                ['候选编号', 'SKU编码', '商品名称', '一级品类', '二级品类', '规格包装',
                 '上市日期', '四象限候选角色', '历史主推坑位类型', '单次建议过品分钟'],
                m_rows, [10, 14, 34, 10, 12, 20, 12, 16, 18, 16])
    q_rows = [[r['cid'], r['sku'], r['name'], r['qc_batch'], r['qc_result'],
               r['label_status'], r['qc_note']] for r in ROWS]
    write_table(wb, '质检与安全标签审核', '2025Q4季度质检抽检与抖音母婴安全标签合规台账',
                ['候选编号', 'SKU编码', '商品名称', '抽检批次', '季度质检抽检结果',
                 '抖音安全标签审核状态', '质检与标签备注'],
                q_rows, [10, 14, 34, 14, 16, 20, 48])
    write_table(wb, '字段口径说明', '主档与质检资质口径说明',
                ['字段', '口径说明'], [
                    ['筛选场景', '棉朵BloomBaby抖音官方旗舰店日常品牌自播稳定复购货盘（非双12大促爆发场，非跨境美元场）'],
                    ['四象限候选角色', '引流钩子款/常规主力爆款/高毛利利润款/新品测款，用于DY-POOL-01底线检验与DY-POOL-04分象限配比筛选'],
                    ['季度质检抽检结果', '2025Q4第三方及品控抽检结论；「不合格」直接触发DY-POOL-01 R1一票淘汰'],
                    ['抖音安全标签审核状态', '母婴商品类目资质与合规标签平台核验状态；非「已过审」直接触发DY-POOL-01 R1一票淘汰'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件01_抖音日播候选商品主档与质检资质.xlsx'))

    # ---------- 附件02 日播价格成本与毛利测算底表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    p_rows = [[r['cid'], r['sku'], r['name'], r['role'],
               round(r['tag_price'], 2), round(r['live_price'], 2), round(r['cost'], 2),
               f"{r['plat_rate']*100:.1f}%", f"{r['comm_rate']*100:.1f}%",
               f"{r['ads_rate']*100:.1f}%", round(r['ship_fee'], 2)] for r in ROWS]
    write_table(wb, '价格成本与费率明细', '抖音日播价格、采购成本与单件费率输入底表（纯CNY）',
                ['候选编号', 'SKU编码', '商品名称', '四象限候选角色', '日常吊牌价(元)',
                 '日播到手价(元)', '含税采购成本(元)', '平台技术服务费率', '主播提成费率',
                 '投流分摊费率', '单件履约快递包材费(元)'],
                p_rows, [10, 14, 34, 16, 14, 14, 16, 16, 14, 14, 22])
    f_rows = [[role, f"{ROLE_FLOOR[role]*100:.1f}%", ROLE_SHARE_TARGET[role]] for role in ROLES_ORDER]
    write_table(wb, '象限毛利底线对照', '四象限日播净毛利率底线与配比目标（DY-POOL-01/04）',
                ['四象限角色', '日播净毛利率最低红线', '目标入池配比与精确配额'],
                f_rows, [18, 22, 30])
    write_table(wb, '口径说明', '日播净毛利率计算公式',
                ['口径项', '计算公式与说明'], [
                    ['单件日播净毛利额', '日播到手价 × (1 - 平台技术服务费率 - 主播提成费率 - 投流分摊费率) - 含税采购成本 - 单件履约快递包材费'],
                    ['日播净毛利率', '单件日播净毛利额 ÷ 日播到手价'],
                    ['R3硬红线', '日播净毛利率严格低于所属四象限角色最低红线（引流<0%、爆款<18%、利润<30%、新品<15%）即一票淘汰'],
                    ['币种', '全部人民币 CNY 口径'],
                ], [20, 96])
    wb.save(os.path.join(ATT, '附件02_日播价格成本与毛利测算底表.xlsx'))

    # ---------- 附件03 近30天抖音直播运营表现明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    op_rows = [[r['cid'], r['sku'], r['name'], WINDOW, r['impr'], r['clicks'],
                r['orders'], r['qty'], round(r['gmv30'], 2), r['cust'], r['repeat_cust']] for r in ROWS]
    write_table(wb, '直播流量转化与GMV明细', f'近30天（{WINDOW}）抖音日播流量转化与复购原始统计',
                ['候选编号', 'SKU编码', '商品名称', '统计窗口', '近30天直播曝光次数',
                 '近30天商品点击UV', '近30天直播成交单数', '近30天直播销售件数',
                 '近30天直播GMV(元)', '近30天成交客户数', '近30天老客复购人数'],
                op_rows, [10, 14, 34, 22, 18, 16, 16, 16, 18, 16, 18])
    ret_rows = [[r['cid'], r['sku'], r['name'], r['shipped'], r['returns'],
                 r['tot_rev'], r['good_rev'], r['ret_reason']] for r in ROWS]
    write_table(wb, '退货与评价明细', f'近30天（{WINDOW}）直播发货退货与有效评价原始统计',
                ['候选编号', 'SKU编码', '商品名称', '近30天发货件数', '近30天退货件数',
                 '近30天总评价数', '近30天好评数', '主要退货与中差评原因摘要'],
                ret_rows, [10, 14, 34, 16, 16, 14, 14, 44])
    write_table(wb, '口径说明', '运营表现与退货评价指标公式',
                ['指标', '计算公式与权威分母'], [
                    ['近30天直播转化率', '近30天直播成交单数 ÷ 近30天商品点击UV'],
                    ['千次曝光成交金额 GPM', '近30天直播GMV ÷ (近30天直播曝光次数 ÷ 1000)'],
                    ['近30天老客复购率', '近30天老客复购人数 ÷ 近30天成交客户数'],
                    ['近30天直播退货率', '近30天退货件数 ÷ 近30天发货件数（>18.0%触发R4一票淘汰，≤18.0%合格）'],
                    ['近30天商品好评率', '近30天好评数 ÷ 近30天总评价数'],
                    ['近30天日均销量', '近30天直播销售件数 ÷ 30（统一30天日播窗口，新品已完成30天冷启动测试）'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件03_近30天抖音直播运营表现明细.xlsx'))

    # ---------- 附件04 杭州总仓日播可用库存快照 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    inv_rows = [[r['cid'], r['sku'], r['name'], WAREHOUSE, r['phys_stock'],
                 r['locked_stock'], r['safety_stock'], r['expiry_flag'],
                 r['restock_eta'], r['stock_note']] for r in ROWS]
    write_table(wb, '库存可用量快照', f'{WAREHOUSE}库存快照（快照时间：{ANCHOR_DATE} 09:00）',
                ['候选编号', 'SKU编码', '商品名称', '仓库名称', '当前实物总库存(件)',
                 '未发货锁定预占(件)', '安全垫底库存(件)', '效期状态', '在途补货预计到货日', '库存状态备注'],
                inv_rows, [10, 14, 34, 12, 18, 18, 16, 10, 18, 42])
    w7_rows = [[r['cid'], r['sku'], r['avg7_qty'], r['oos_alerts'], r['lead_days']] for r in ROWS]
    write_table(wb, '近7天销量波动校验', '供应链补货周期与近7天日均参考（R2以近30天日均销量为准）',
                ['候选编号', 'SKU编码', '近7天日均销量参考(件/天)', '近30天缺货告警次数', '采购补货周期(天)'],
                w7_rows, [10, 14, 24, 18, 18])
    write_table(wb, '口径说明', '可用库存与可售天数DOS计算口径',
                ['口径项', '公式与规则'], [
                    ['日播可用库存(件)', '当前实物总库存 - 未发货锁定预占 - 安全垫底库存'],
                    ['近30天日均销量(件/天)', '近30天直播销售件数 ÷ 30（来自附件03）'],
                    ['可售天数 DOS(天)', '日播可用库存 ÷ 近30天日均销量'],
                    ['R2一票淘汰红线', 'DOS < 3.0天（含刚断货风险）即触发R2一票淘汰；DOS ≥ 3.0天合格'],
                ], [22, 92])
    wb.save(os.path.join(ATT, '附件04_杭州总仓日播可用库存快照.xlsx'))

    # ---------- 附件05 日播货盘筛选规则与口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['DY-POOL-01', '一票淘汰硬红线(R1~R4)',
         '逐一审计30款候选SKU，触及以下任一红线即一票淘汰，既禁止入选18款主池，亦禁止进入替补备选池：'
         'R1质检/安全标签不合格（季度抽检不合格或抖音安全标签≠已过审）；'
         'R2可用库存可售天数DOS < 3.0天；'
         'R3日播净毛利率跌破所属象限底线（引流钩子款<0.0%、常规主力爆款<18.0%、高毛利利润款<30.0%、新品测款<15.0%）；'
         'R4近30天直播退货率 > 18.0%。若同时触犯多条红线须全部列明（如R2+R3）。',
         '硬门槛优先于评分'],
        ['DY-POOL-02', '日播毛利与贡献计算口径',
         '单件日播净毛利额 = 日播到手价 × (1 - 平台技术服务费率 - 主播提成费率 - 投流分摊费率) - 含税采购成本 - 单件履约快递包材费；'
         '日播净毛利率 = 单件日播净毛利额 ÷ 日播到手价；'
         '近30天直播净毛利贡献额 = 单件日播净毛利额 × 近30天直播销售件数。',
         '纯CNY统一口径'],
        ['DY-POOL-03', '五维综合评分模型(满分100)',
         '对全部候选按五维离散分档计分（总分100）：D1近30天直播转化率(20分) + D2千次曝光成交金额GPM(25分) + '
         'D3近30天老客复购率(20分) + D4近30天商品好评率(15分) + D5近30天直播净毛利贡献额(20分)。仅通过R1~R4的合格品参与入池排序。',
         '分档表见Sheet2'],
        ['DY-POOL-04', '四象限精确配比(目标18款)',
         '合格品按所属四象限分别排序，严格按目标结构配比录取18款：引流钩子款20%→精确4款、常规主力爆款35%→精确6款、'
         '高毛利利润款30%→精确5款、新品测款15%→精确3款，合计4+6+5+3=18款。严禁跨象限挪用或挤占名额。',
         '精确配额锁定'],
        ['DY-POOL-05', '替补备选池机制',
         '通过R1~R4硬红线、但因所属象限配额已满未能进入18款主池的合格SKU，按同象限得分降序进入「替补备选池」并编排替补顺位。'
         '高分合格品如因本象限满额溢出，只能转入本象限替补池，不得挤占其他象限名额；一票淘汰品严禁入替补池。',
         '高分溢出判例依据'],
        ['DY-POOL-06', '同分排序与边界裁决',
         '同象限同分时依次按：①GPM降序 → ②日播净毛利率降序 → ③可售天数DOS降序 → ④候选编号升序 决出顺位。'
         '边界包含规则：DOS≥3.0天合格、净毛利率≥角色底线合格、退货率≤18.0%合格（严格>18.0%才淘汰）。',
         '同分与压线判例依据'],
        ['DY-POOL-07', '整体货盘对比与改善口径',
         '对比入选18款 vs 全量30款候选三大核心指标：'
         '①组合加权GPM = ∑(近30天GMV) ÷ ∑(近30天曝光次数/1000)；'
         '②组合加权净毛利率 = ∑(近30天净毛利贡献额) ÷ ∑(近30天GMV)；'
         '③组合加权退货率(主导口径) = ∑(近30天退货件数) ÷ ∑(近30天发货件数)，另列算术平均退货率作辅参对照。'
         '改善幅度同时列示绝对差值(元/pp)与相对变化率(%)。',
         '全盘可复算对比'],
        ['DY-POOL-08', '台账交付与审计留痕',
         '交付《抖音日常日播货盘筛选审计台账.xlsx》，须含6个工作表：货盘筛选总览(30款)、入选主池清单(18款)、'
         '一票淘汰原因表、替补备选队列、货盘对比与关键判例、口径与规则映射。',
         '6个Sheet齐全'],
    ]
    write_table(wb, '筛选规则总表', '抖音日常日播货盘筛选规则 DY-POOL-01~08',
                ['规则编号', '规则名称', '规则正文与计算口径', '执行约束'],
                rules, [14, 24, 100, 22])

    tiers = [
        ['D1直播转化率(20)', '近30天成交单数÷点击UV', '≥8.5%', 20, '最高档'],
        ['D1直播转化率(20)', '近30天成交单数÷点击UV', '[6.5%,8.5%)', 16, '—'],
        ['D1直播转化率(20)', '近30天成交单数÷点击UV', '[4.5%,6.5%)', 12, '—'],
        ['D1直播转化率(20)', '近30天成交单数÷点击UV', '[3.0%,4.5%)', 8, '—'],
        ['D1直播转化率(20)', '近30天成交单数÷点击UV', '<3.0%', 4, '—'],
        ['D2千次曝光GPM(25)', 'GMV÷(曝光次数÷1000)', '≥1600元', 25, '最高档'],
        ['D2千次曝光GPM(25)', 'GMV÷(曝光次数÷1000)', '[1200,1600)元', 20, '—'],
        ['D2千次曝光GPM(25)', 'GMV÷(曝光次数÷1000)', '[850,1200)元', 15, '—'],
        ['D2千次曝光GPM(25)', 'GMV÷(曝光次数÷1000)', '[500,850)元', 10, '—'],
        ['D2千次曝光GPM(25)', 'GMV÷(曝光次数÷1000)', '<500元', 5, '—'],
        ['D3老客复购率(20)', '老客复购人数÷成交客户数', '≥25.0%', 20, '最高档'],
        ['D3老客复购率(20)', '老客复购人数÷成交客户数', '[18.0%,25.0%)', 16, '—'],
        ['D3老客复购率(20)', '老客复购人数÷成交客户数', '[12.0%,18.0%)', 12, '—'],
        ['D3老客复购率(20)', '老客复购人数÷成交客户数', '[6.0%,12.0%)', 8, '—'],
        ['D3老客复购率(20)', '老客复购人数÷成交客户数', '<6.0%', 4, '—'],
        ['D4商品好评率(15)', '好评数÷总评价数', '≥97.0%', 15, '最高档'],
        ['D4商品好评率(15)', '好评数÷总评价数', '[95.0%,97.0%)', 12, '—'],
        ['D4商品好评率(15)', '好评数÷总评价数', '[92.5%,95.0%)', 9, '—'],
        ['D4商品好评率(15)', '好评数÷总评价数', '[89.0%,92.5%)', 6, '—'],
        ['D4商品好评率(15)', '好评数÷总评价数', '<89.0%', 3, '—'],
        ['D5净毛利贡献(20)', '单件净毛利额×近30天销量', '≥80000元', 20, '最高档'],
        ['D5净毛利贡献(20)', '单件净毛利额×近30天销量', '[50000,80000)元', 16, '—'],
        ['D5净毛利贡献(20)', '单件净毛利额×近30天销量', '[25000,50000)元', 12, '—'],
        ['D5净毛利贡献(20)', '单件净毛利额×近30天销量', '[10000,25000)元', 8, '—'],
        ['D5净毛利贡献(20)', '单件净毛利额×近30天销量', '(0,10000)元', 4, '—'],
        ['D5净毛利贡献(20)', '单件净毛利额×近30天销量', '≤0元', 0, '负毛利/零贡献'],
    ]
    write_table(wb, '五维评分分档取值表', '合格候选SKU五维综合评分分档取值表（满分100）',
                ['评估维度(满分)', '计算口径', '区间分档', '得分', '说明'],
                tiers, [20, 26, 18, 8, 22])

    params = [
        ['R1质检标签红线', '季度抽检≠合格 或 抖音安全标签≠已过审', '一票淘汰（禁入主池及备选池）'],
        ['R2可售天数红线', '可用库存÷近30天日均销量 < 3.0天', '一票淘汰（可用=实物-锁定-安全）'],
        ['R3毛利底线-引流钩子款', '日播净毛利率 < 0.0%', '一票淘汰（禁负毛利引流）'],
        ['R3毛利底线-常规主力爆款', '日播净毛利率 < 18.0%', '一票淘汰'],
        ['R3毛利底线-高毛利利润款', '日播净毛利率 < 30.0%', '一票淘汰'],
        ['R3毛利底线-新品测款', '日播净毛利率 < 15.0%', '一票淘汰'],
        ['R4高退货红线', '近30天直播退货率 > 18.0%', '一票淘汰（≤18.0%合格）'],
        ['配额-引流钩子款', '20%基准 → 精确配额 4 款', '18款主池占比 22.2%'],
        ['配额-常规主力爆款', '35%基准 → 精确配额 6 款', '18款主池占比 33.3%'],
        ['配额-高毛利利润款', '30%基准 → 精确配额 5 款', '18款主池占比 27.8%'],
        ['配额-新品测款', '15%基准 → 精确配额 3 款', '18款主池占比 16.7%'],
    ]
    write_table(wb, '四象限配额与硬红线参数表', '硬红线阈值与18款精确配额表',
                ['参数项', '阈值/配额定义', '执行说明'], params, [24, 38, 36])

    dict_rows = [
        ['候选编号/SKU编码', '是', '与附件01~04完全一致'],
        ['硬红线判定与编号', '是', '列出R1/R2/R3/R4具体触犯编号及实测数值，全部通过写「通过」'],
        ['日播净毛利率/净毛利额', '是', '按DY-POOL-02复算，保留两位小数'],
        ['可用库存与DOS', '是', '可用=实物-锁定-安全，DOS=可用÷(近30天销量÷30)'],
        ['五维子项得分与总分', '是', 'D1(20)+D2(25)+D3(20)+D4(15)+D5(20)=总分(100)'],
        ['象限排名与最终去向', '是', '入选主池(18款) / 替补备选池(4款) / 一票淘汰(8款)'],
        ['整体货盘改善指标', '是', '18款 vs 30款加权GPM、加权净毛利率、加权退货率(附算术均值)改善幅度'],
    ]
    write_table(wb, '留痕字段字典', '交付台账留痕字段字典',
                ['字段', '必填', '口径要求'], dict_rows, [24, 8, 76])
    wb.save(os.path.join(ATT, '附件05_日播货盘筛选规则与口径.xlsx'))


# ============================================================
# 交付物：抖音日常日播货盘筛选审计台账（6 sheet）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    selected = [r for r in ROWS if r['decision'] == '入选主池']
    eliminated = [r for r in ROWS if r['decision'] == '一票淘汰']
    backups = [r for r in ROWS if r['decision'] == '替补备选池']

    # Sheet 1: 货盘筛选总览（30款）
    ov_rows = []
    for r in ROWS:
        ov_rows.append([
            r['cid'], r['sku'], r['name'], r['role'],
            round(r['live_price'], 2), f"{r['net_margin']*100:.2f}%",
            round(r['dos'], 2), f"{r['ret_rate']*100:.2f}%",
            round(r['gpm'], 2), r['s1'], r['s2'], r['s3'], r['s4'], r['s5'], r['total_score'],
            '+'.join(r['red_lines']) if r['red_lines'] else '通过',
            r['quad_rank'] if r['quad_rank'] is not None else '-',
            r['decision'], r['pool_note'],
        ])
    write_table(wb, '货盘筛选总览', '30款候选SKU硬红线审计、五维评分与最终筛选去向总览',
                ['候选编号', 'SKU编码', '商品名称', '所属象限', '日播到手价(元)', '日播净毛利率',
                 '可售DOS(天)', '退货率', 'GPM(元)', 'D1转化(20)', 'D2_GPM(25)', 'D3复购(20)',
                 'D4好评(15)', 'D5毛利(20)', '综合得分', '红线审计', '象限排名', '最终去向', '裁决说明'],
                ov_rows, [10, 14, 30, 14, 14, 12, 12, 10, 10, 10, 10, 10, 10, 10, 10, 12, 10, 12, 36])

    # Sheet 2: 入选主池清单（18款）
    sel_sorted = []
    for role in ROLES_ORDER:
        grp = [r for r in selected if r['role'] == role]
        grp.sort(key=lambda x: x['quad_rank'])
        sel_sorted.extend(grp)
    sel_rows = []
    for idx, r in enumerate(sel_sorted, 1):
        sel_rows.append([
            idx, r['role'], r['quad_rank'], r['cid'], r['sku'], r['name'], r['cat1'],
            round(r['live_price'], 2), round(r['unit_profit'], 2), f"{r['net_margin']*100:.2f}%",
            r['avail_stock'], round(r['dos'], 2), f"{r['conv']*100:.2f}%", round(r['gpm'], 2),
            f"{r['rep']*100:.2f}%", f"{r['good_rate']*100:.2f}%", f"{r['ret_rate']*100:.2f}%",
            round(r['profit30'], 2), r['total_score'], r['slot_type'], r['slot_min']
        ])
    write_table(wb, '入选主池清单（18款）', '抖音日常日播正式入选主池清单（4引流+6爆款+5利润+3新品=18款）',
                ['池内序号', '所属象限', '象限名次', '候选编号', 'SKU编码', '商品名称', '一级品类',
                 '日播到手价(元)', '单件净毛利(元)', '日播净毛利率', '可用库存(件)', '可售DOS(天)',
                 '直播转化率', 'GPM(元)', '复购率', '好评率', '退货率', '近30天净毛利(元)',
                 '综合得分', '建议坑位类型', '建议过品时长(min)'],
                sel_rows, [10, 14, 10, 10, 14, 30, 10, 14, 14, 12, 12, 12, 12, 10, 10, 10, 10, 16, 10, 18, 16])

    # Sheet 3: 一票淘汰原因表（8款）
    elim_rows = []
    for r in eliminated:
        elim_rows.append([
            r['cid'], r['sku'], r['name'], r['role'],
            '+'.join(r['red_lines']), len(r['red_lines']),
            r['qc_result'], r['label_status'], round(r['dos'], 2),
            f"{r['net_margin']*100:.2f}%", f"{ROLE_FLOOR[r['role']]*100:.0f}%",
            f"{r['ret_rate']*100:.2f}%", r['total_score'], r['red_reason'],
            '禁止入池且禁止进入替补备选池'
        ])
    write_table(wb, '一票淘汰原因表', '触犯DY-POOL-01硬红线(R1~R4)一票淘汰商品审计表（共8款）',
                ['候选编号', 'SKU编码', '商品名称', '所属象限', '触犯红线编号', '触犯条数',
                 '质检结论', '安全标签', '可售DOS(天)', '实测净毛利率', '象限底线',
                 '实测退货率', '原五维得分', '具体淘汰依据', '合规处置'],
                elim_rows, [10, 14, 30, 14, 14, 10, 10, 12, 12, 12, 10, 12, 10, 44, 24])

    # Sheet 4: 替补备选队列（4款）
    bak_sorted = []
    for role in ROLES_ORDER:
        grp = [r for r in backups if r['role'] == role]
        grp.sort(key=lambda x: x['backup_rank'])
        bak_sorted.extend(grp)
    bak_rows = []
    for r in bak_sorted:
        bak_rows.append([
            r['role'], r['backup_rank'], r['cid'], r['sku'], r['name'],
            round(r['live_price'], 2), f"{r['net_margin']*100:.2f}%", round(r['dos'], 2),
            f"{r['ret_rate']*100:.2f}%", round(r['gpm'], 2), r['total_score'],
            f"所属象限{ROLE_QUOTA[r['role']]}席满额溢出；当同象限主池品DOS跌破3天或下架时第{r['backup_rank']}顺位顶替"
        ])
    write_table(wb, '替补备选队列', '合格但因象限满额溢出转入替补备选池清单（共4款，分象限顺位补位）',
                ['所属象限', '象限替补顺位', '候选编号', 'SKU编码', '商品名称', '日播到手价(元)',
                 '日播净毛利率', '可售DOS(天)', '退货率', 'GPM(元)', '综合得分', '替补触发与说明'],
                bak_rows, [16, 12, 10, 14, 30, 14, 12, 12, 10, 10, 10, 48])

    # Sheet 5: 货盘对比与关键判例
    m30 = portfolio_metrics(ROWS)
    m18 = portfolio_metrics(selected)
    gpm_diff = round(m18['weighted_gpm'] - m30['weighted_gpm'], 2)
    gpm_pct = round(gpm_diff / m30['weighted_gpm'] * 100, 2)
    margin_pp = round(m18['weighted_margin_pct'] - m30['weighted_margin_pct'], 2)
    margin_rel = round(margin_pp / m30['weighted_margin_pct'] * 100, 2)
    ret_pp = round(m18['weighted_return_pct'] - m30['weighted_return_pct'], 2)
    ret_rel = round(ret_pp / m30['weighted_return_pct'] * 100, 2)
    aret_pp = round(m18['arith_return_pct'] - m30['arith_return_pct'], 2)
    aret_rel = round(aret_pp / m30['arith_return_pct'] * 100, 2)

    c06 = next(r for r in ROWS if r['cid'] == 'C06')
    c13 = next(r for r in ROWS if r['cid'] == 'C13')
    c14 = next(r for r in ROWS if r['cid'] == 'C14')
    c15 = next(r for r in ROWS if r['cid'] == 'C15')
    c16 = next(r for r in ROWS if r['cid'] == 'C16')
    c22 = next(r for r in ROWS if r['cid'] == 'C22')
    c04 = next(r for r in ROWS if r['cid'] == 'C04')
    c23 = next(r for r in ROWS if r['cid'] == 'C23')
    c26 = next(r for r in ROWS if r['cid'] == 'C26')
    c27 = next(r for r in ROWS if r['cid'] == 'C27')
    c30 = next(r for r in ROWS if r['cid'] == 'C30')

    comp_rows = [
        ['商品数量', f"{m30['count']} 款", f"{m18['count']} 款", '-12 款（8淘汰+4替补）', '-40.00%'],
        ['近30天直播总GMV', f"{m30['total_gmv']:,.2f} 元", f"{m18['total_gmv']:,.2f} 元",
         f"{m18['total_gmv']-m30['total_gmv']:+,.2f} 元", f"{(m18['total_gmv']/m30['total_gmv']-1)*100:+.2f}%"],
        ['加权预估GPM（按曝光千次加权）', f"{m30['weighted_gpm']:.2f} 元", f"{m18['weighted_gpm']:.2f} 元",
         f"{gpm_diff:+.2f} 元", f"{gpm_pct:+.2f}%"],
        ['加权日播净毛利率（按GMV加权）', f"{m30['weighted_margin_pct']:.2f}%", f"{m18['weighted_margin_pct']:.2f}%",
         f"{margin_pp:+.2f} pp", f"{margin_rel:+.2f}%"],
        ['加权退货率（主导口径：∑退货/∑发货）', f"{m30['weighted_return_pct']:.2f}%", f"{m18['weighted_return_pct']:.2f}%",
         f"{ret_pp:+.2f} pp（改善{-ret_pp:.2f}pp）", f"{ret_rel:+.2f}%"],
        ['算术平均退货率（辅参对照）', f"{m30['arith_return_pct']:.2f}%", f"{m18['arith_return_pct']:.2f}%",
         f"{aret_pp:+.2f} pp（改善{-aret_pp:.2f}pp）", f"{aret_rel:+.2f}%"],
        ['平均五维综合得分', f"{m30['avg_score']:.2f} 分", f"{m18['avg_score']:.2f} 分",
         f"{m18['avg_score']-m30['avg_score']:+.2f} 分", f"{(m18['avg_score']/m30['avg_score']-1)*100:+.2f}%"],
        ['--- 关键边界判例说明 ---', '', '', '', ''],
        ['判例1：高分但R1一票淘汰', f"C15 核桃油（爆款，{c15['total_score']}分）", 'R1 标签整改未过审', '严禁入主池亦禁入替补池', '验证DY-POOL-01硬红线一票否决'],
        ['判例2：同分决胜+高分象限溢出', f"C13 奶瓶 vs C14 水壶（同{c13['total_score']}分）",
         f"C13 GPM={c13['gpm']:.2f} > C14 GPM={c14['gpm']:.2f}",
         f"C13占爆款第6席，C14({c14['total_score']}分)溢出转爆款第1替补",
         f"验证DY-POOL-06同分优先GPM且禁跨象限挤占新品({c27['total_score']}~{c26['total_score']}分)"],
        ['判例3：高分利润款象限溢出', f"C22 新生儿提篮（利润款，{c22['total_score']}分）",
         f"退货率{c22['ret_rate']*100:.2f}%≤18%压线过R4",
         '因利润款5席满额转利润第1替补', f"虽高于新品C26({c26['total_score']})/C27({c27['total_score']})，仍恪守4+6+5+3配比"],
        ['判例4：角色专属毛利底线+双红线', f"C23 睡袋({c23['net_margin']*100:.2f}%<30%) / C16({c16['dos']:.2f}天+{c16['net_margin']*100:.2f}%) / C30({c30['net_margin']*100:.2f}%+{c30['ret_rate']*100:.2f}%)",
         'C23超爆款18%线但破利润30%线；C16(R2+R3)、C30(R3+R4)', '全数一票淘汰并列明全部红线编号', '防止用统一毛利线误判不同角色或漏列多红线'],
        ['判例5：临界可售天数保级', f"C04 纸尿裤体验装（引流款，{c04['total_score']}分）",
         f"可用{c04['avail_stock']}件÷{c04['daily_qty']}件/天={c04['dos']:.2f}天≥3.0天",
         f"对比C06({c06['dos']:.2f}天淘汰)压线入引流第3席", '验证DOS≥3.0天合格不等号边界'],
    ]
    write_table(wb, '货盘对比与关键判例', '入选18款 vs 全量30候选整体表现对比与边界判例说明',
                ['指标/判例维度', '全量30候选 / 对象', '入选18款 / 判定依据', '绝对变化 / 裁决结果', '相对改善 / 规则依据'],
                comp_rows, [28, 30, 32, 34, 40])

    # Sheet 6: 口径与规则映射
    cal_rows = [
        ['DY-POOL-01', '一票淘汰硬红线', 'R1质检≠合格或安全标签≠已过审；R2 DOS<3.0天；R3净毛利率<象限底线(引流0%/爆款18%/利润30%/新品15%)；R4退货率>18.0%', '附件01/02/03/04/05'],
        ['DY-POOL-02', '日播净毛利率口径', '单件净毛利=到手价×(1-平台-提成-投流)-采购成本-快递；净毛利率=单件净毛利÷到手价；30天毛利=单件净毛利×销量', '附件02/03/05'],
        ['DY-POOL-03', '五维评分模型', 'D1转化率(20)+D2 GPM(25)+D3复购率(20)+D4好评率(15)+D5 30天净毛利贡献(20)=100分，按分档表赋分', '附件03/05'],
        ['DY-POOL-04', '四象限精确配比', '引流钩子款4(20%)+常规主力爆款6(35%)+高毛利利润款5(30%)+新品测款3(15%)=18款，禁止跨象限挪用', '附件05'],
        ['DY-POOL-05', '替补备选池机制', '通过R1~R4但因本象限满额溢出的合格SKU进入同象限替补池；一票淘汰品严禁入替补池', '附件05'],
        ['DY-POOL-06', '同分与边界裁决', '同分依次按GPM↓→净毛利率↓→DOS↓→编号↑；DOS≥3.0天合格、净毛利率≥底线合格、退货率≤18.0%合格', '附件05'],
        ['DY-POOL-07', '整体货盘改善口径', '加权GPM=∑GMV÷∑千次曝光；加权净毛利率=∑毛利÷∑GMV；加权退货率=∑退货÷∑发货（附算术均值）', '附件03/05'],
    ]
    write_table(wb, '口径与规则映射', 'DY-POOL规则体系与附件数据血缘映射',
                ['规则编号', '规则名称', '权威公式与口径', '数据源附件'],
                cal_rows, [14, 20, 82, 20])

    wb.save(os.path.join(DEL, '抖音日常日播货盘筛选审计台账.xlsx'))


def build_stats():
    selected = [r for r in ROWS if r['decision'] == '入选主池']
    eliminated = [r for r in ROWS if r['decision'] == '一票淘汰']
    backups = [r for r in ROWS if r['decision'] == '替补备选池']

    m30 = portfolio_metrics(ROWS)
    m18 = portfolio_metrics(selected)

    quad_summary = {}
    for role in ROLES_ORDER:
        all_q = [r for r in ROWS if r['role'] == role]
        sel_q = sorted([r for r in selected if r['role'] == role], key=lambda x: x['quad_rank'])
        bak_q = sorted([r for r in backups if r['role'] == role], key=lambda x: x['backup_rank'])
        elim_q = [r for r in eliminated if r['role'] == role]
        quad_summary[role] = dict(
            candidates=len(all_q),
            quota=ROLE_QUOTA[role],
            share_in_18=f"{len(sel_q)}/18={len(sel_q)/18*100:.1f}%",
            qualified=len(sel_q) + len(bak_q),
            selected=[r['cid'] for r in sel_q],
            backup=[r['cid'] for r in bak_q],
            eliminated=[r['cid'] for r in elim_q],
        )

    stats = dict(
        tid=TID,
        scenario='棉朵BloomBaby抖音日常日播稳定复购货盘筛选（30候选→18款入池+4款替补）',
        anchor_date=ANCHOR_DATE,
        window=WINDOW,
        currency='CNY',
        warehouse=WAREHOUSE,
        counts=dict(
            total_candidates=len(ROWS),
            eliminated=len(eliminated),
            qualified=len(selected) + len(backups),
            selected=len(selected),
            backup=len(backups),
        ),
        quadrant_summary=quad_summary,
        eliminated_details=[
            dict(
                cid=r['cid'], sku=r['sku'], name=r['name'], role=r['role'],
                red_lines=r['red_lines'], red_reason=r['red_reason'],
                dos=round(r['dos'], 2), net_margin_pct=round(r['net_margin'] * 100, 2),
                return_rate_pct=round(r['ret_rate'] * 100, 2),
                qc_result=r['qc_result'], label_status=r['label_status'],
                score=r['total_score'],
            ) for r in eliminated
        ],
        backup_queue=[
            dict(
                cid=r['cid'], sku=r['sku'], name=r['name'], role=r['role'],
                backup_rank=r['backup_rank'], score=r['total_score'],
                gpm=round(r['gpm'], 2), net_margin_pct=round(r['net_margin'] * 100, 2),
                dos=round(r['dos'], 2), return_rate_pct=round(r['ret_rate'] * 100, 2),
            ) for r in sorted(backups, key=lambda x: (ROLES_ORDER.index(x['role']), x['backup_rank']))
        ],
        portfolio_comparison=dict(
            all_30=m30,
            selected_18=m18,
            improvement=dict(
                weighted_gpm_diff=round(m18['weighted_gpm'] - m30['weighted_gpm'], 2),
                weighted_gpm_pct=round((m18['weighted_gpm'] / m30['weighted_gpm'] - 1) * 100, 2),
                weighted_margin_pp=round(m18['weighted_margin_pct'] - m30['weighted_margin_pct'], 2),
                weighted_margin_rel_pct=round((m18['weighted_margin_pct'] / m30['weighted_margin_pct'] - 1) * 100, 2),
                weighted_return_pp=round(m18['weighted_return_pct'] - m30['weighted_return_pct'], 2),
                weighted_return_rel_pct=round((m18['weighted_return_pct'] / m30['weighted_return_pct'] - 1) * 100, 2),
                arith_return_pp=round(m18['arith_return_pct'] - m30['arith_return_pct'], 2),
                arith_return_rel_pct=round((m18['arith_return_pct'] / m30['arith_return_pct'] - 1) * 100, 2),
            ),
        ),
        skus={
            r['cid']: dict(
                sku=r['sku'], name=r['name'], role=r['role'],
                live_price=r['live_price'], unit_profit=r['unit_profit'],
                net_margin_pct=round(r['net_margin'] * 100, 2),
                gmv30=r['gmv30'], profit30=r['profit30'],
                conv_pct=round(r['conv'] * 100, 2), gpm=round(r['gpm'], 2),
                rep_pct=round(r['rep'] * 100, 2), good_pct=round(r['good_rate'] * 100, 2),
                return_pct=round(r['ret_rate'] * 100, 2),
                avail_stock=r['avail_stock'], daily_qty=r['daily_qty'], dos=round(r['dos'], 2),
                s1=r['s1'], s2=r['s2'], s3=r['s3'], s4=r['s4'], s5=r['s5'],
                total_score=r['total_score'], red_lines=r['red_lines'],
                quad_rank=r['quad_rank'], backup_rank=r['backup_rank'],
                decision=r['decision'],
            ) for r in ROWS
        },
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

    print('counts:', stats['counts'])
    for r in ROWS:
        print(f"{r['cid']} {r['sku']:10s} [{r['role']}] up={r['unit_profit']:6.2f} margin={r['net_margin']*100:6.2f}% "
              f"dos={r['dos']:5.2f} ret={r['ret_rate']*100:5.2f}% gpm={r['gpm']:7.2f} "
              f"scores=({r['s1']},{r['s2']},{r['s3']},{r['s4']},{r['s5']})={r['total_score']:3d} "
              f"red={r['red_lines']} -> {r['decision']} rank={r['quad_rank']} bak={r['backup_rank']}")
    print('comparison:', json.dumps(stats['portfolio_comparison'], ensure_ascii=False, indent=2))


if __name__ == '__main__':
    main()
