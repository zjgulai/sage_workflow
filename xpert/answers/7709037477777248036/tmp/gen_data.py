#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037477777248036 设计直播互动机制（P2 meta_hit=false）
# 场景：棉朵BloomBaby双12大促高客单囤货与裂变冲榜阶梯互动玩法设计（纯CNY，锚点2025-12-06）。
# 预算硬上限<=65,000元，边际净毛利率硬底线>=18.0%。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import os
import sys

import openpyxl
from openpyxl.styles import PatternFill, Font

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037477777248036'
ANCHOR_DATE = '2025-12-06'
PROMO_WINDOW = '2025-12-08 ~ 2025-12-12'
BUDGET_CAP = 65000.00
MARGIN_FLOOR = 0.18
PLAT_DISCOUNT_RATE = 0.06   # 平台跨店满减/立减品牌分摊率 6.0%（按双12大促直播价）
PLAT_FEE_RATE = 0.05        # 平台技术服务费 3.0% + 退换损耗备抵 2.0% = 5.0%
PLAT_TOTAL_RATE = PLAT_DISCOUNT_RATE + PLAT_FEE_RATE  # 11.0%
SAFETY_STOCK_MULT = 1.10    # 赠品备货安全冗余系数

WARN_FILL = PatternFill('solid', fgColor='FCE4D6')
OK_FILL = PatternFill('solid', fgColor='E2EFDA')
WARN_FONT = Font(bold=True, color='C00000')
OK_FONT = Font(bold=True, color='375623')

# ============================================================
# 1. 附件01原始主数据：8款双12高客单主推货盘（纯CNY）
# ============================================================
SKUS = [
    dict(sku='PKG-FEED6', name='防胀气奶瓶+恒温水壶+纸尿裤2箱入门囤货组', cat='喂养+耗材',
         tier='满599档', daily_price=749.00, live_price=599.00, bom_cost=360.00, ship_cost=20.00,
         base_qty=140, inc_qty=60, presale_ratio=0.20, peak_ratio=0.45,
         note='低毛利边际敏感款，防叠券穿底重点SKU'),
    dict(sku='PKG-NP04', name='纸尿裤日夜用4箱囤货装', cat='耗材囤货',
         tier='满599档', daily_price=796.00, live_price=629.00, bom_cost=340.00, ship_cost=22.00,
         base_qty=210, inc_qty=110, presale_ratio=0.25, peak_ratio=0.40,
         note='高复购引流囤货核心款，大促销量第一'),
    dict(sku='PKG-FM02', name='智能辅食料理机+消毒喂养套组', cat='喂养电器',
         tier='满599档', daily_price=829.00, live_price=659.00, bom_cost=345.00, ship_cost=18.00,
         base_qty=120, inc_qty=60, presale_ratio=0.25, peak_ratio=0.40,
         note='中毛利喂养组合，适合老客带新转化'),
    dict(sku='PKG-CM90', name='护脊婴儿床垫+4件套床品大礼包', cat='家居床品',
         tier='满999档', daily_price=1329.00, live_price=1049.00, bom_cost=585.00, ship_cost=32.00,
         base_qty=90, inc_qty=50, presale_ratio=0.50, peak_ratio=0.35,
         note='居于1099神券门槛下方，靠预售红包撬动'),
    dict(sku='PKG-CS200', name='提篮式婴儿安全座椅旗舰款', cat='出行大件',
         tier='满999档', daily_price=1399.00, live_price=1099.00, bom_cost=610.00, ship_cost=35.00,
         base_qty=115, inc_qty=65, presale_ratio=0.55, peak_ratio=0.30,
         note='刚好踩1099神券门槛，须验证券后落Tier2与毛利底线'),
    dict(sku='PKG-BB1000', name='轻便高景观婴儿车旗舰版', cat='出行大件',
         tier='满1999档', daily_price=2499.00, live_price=1999.00, bom_cost=1192.00, ship_cost=48.00,
         base_qty=55, inc_qty=35, presale_ratio=0.60, peak_ratio=0.25,
         note='高客单冲榜主推款，裸毛利偏紧，严防重度叠赠穿底'),
    dict(sku='PKG-BB1100', name='双人折叠婴儿车出行旗舰套组', cat='出行大件',
         tier='满1999档', daily_price=2899.00, live_price=2399.00, bom_cost=1320.00, ship_cost=58.00,
         base_qty=30, inc_qty=20, presale_ratio=0.66, peak_ratio=0.20,
         note='高单价高毛利支撑款'),
    dict(sku='PKG-VIP01', name='新生儿待产全套囤货礼盒（推车+提篮+纸尿裤2箱）', cat='综合囤货',
         tier='满1999档', daily_price=3599.00, live_price=2899.00, bom_cost=1590.00, ship_cost=65.00,
         base_qty=20, inc_qty=20, presale_ratio=0.60, peak_ratio=0.25,
         note='冲击累计实付2999榜单的核心待产全套组合'),
]

# ============================================================
# 2. 附件02原始主数据：12款候选赠品BOM与物流成本库
# ============================================================
GIFTS = [
    dict(gid='GF-01', name='恒温玻璃奶瓶+奶瓶刷礼盒', role='Tier1初设赠品（淘汰）',
         retail_val=129.00, bom=29.00, pack=2.00, ship_mode='单独寄送',
         solo_ship=7.00, bundle_ship=3.00, stock=450,
         note='单独寄送成本38元偏高且库存450件不足（需>=616件），引发Tier1穿底'),
    dict(gid='GF-02', name='柔棉云感口水巾3条+婴儿湿巾80抽便携装', role='Tier1优化替换赠品（启用）',
         retail_val=119.00, bom=14.50, pack=1.00, ship_mode='随主品合包',
         solo_ship=5.50, bundle_ship=1.50, stock=750,
         note='高感知低采购，随主品合包总成本仅17.00元/单，库存750件充足'),
    dict(gid='GF-03', name='卡通安抚巾礼盒', role='Tier1备选（库存不足淘汰）',
         retail_val=99.00, bom=16.00, pack=1.00, ship_mode='随主品合包',
         solo_ship=5.50, bundle_ship=1.50, stock=180,
         note='库存仅180件远低于安全需求616件，禁用于满599主档'),
    dict(gid='GF-04', name='便携可折叠宝宝餐椅垫+不锈钢辅食餐具套', role='Tier2初设赠品（淘汰）',
         retail_val=249.00, bom=62.00, pack=3.00, ship_mode='单独寄送',
         solo_ship=8.00, bundle_ship=4.00, stock=320,
         note='单独寄送成本73元过高，叠加神券直接击穿18%底线'),
    dict(gid='GF-05', name='高支全棉隔尿床笠+护臀膏50ml+湿巾2包组合', role='Tier2优化替换赠品（启用）',
         retail_val=239.00, bom=34.00, pack=2.00, ship_mode='随主品合包',
         solo_ship=7.00, bundle_ship=2.00, stock=380,
         note='母婴刚需高感知组合，随主品合包总成本38.00元/单，库存380件充足'),
    dict(gid='GF-06', name='四合一大容量妈咪多功能保温背包礼盒', role='Tier3初设赠品（淘汰）',
         retail_val=469.00, bom=122.00, pack=5.00, ship_mode='单独寄送',
         solo_ship=10.00, bundle_ship=5.50, stock=200,
         note='单独寄送成本137元极高，PKG-BB1000叠券必穿底'),
    dict(gid='GF-07', name='婴儿车防风保暖脚套+雨罩+恒温水壶组合', role='Tier3优化替换赠品（启用）',
         retail_val=459.00, bom=68.00, pack=3.50, ship_mode='随主品合包',
         solo_ship=9.00, bundle_ship=3.50, stock=220,
         note='与推车/大件强关联高感知，随车合包总成本75.00元/单，库存220件充足'),
    dict(gid='GF-08', name='婴儿柔护棉柔巾6包家庭装', role='M07初设新客赠品（淘汰）',
         retail_val=69.00, bom=12.00, pack=1.00, ship_mode='单独寄送',
         solo_ship=5.00, bundle_ship=2.00, stock=500,
         note='单独寄送18元偏高，且老客现金40元使M07单组成本达58元'),
    dict(gid='GF-09', name='新生儿60×80隔尿垫', role='冲榜备选礼品',
         retail_val=109.00, bom=21.00, pack=1.50, ship_mode='单独寄送',
         solo_ship=5.50, bundle_ship=2.50, stock=150,
         note='单件成本28元，可用作冲榜备选'),
    dict(gid='GF-10', name='早教积木100pcs礼盒', role='M08冲榜Top30实物加赠（启用）',
         retail_val=159.00, bom=36.00, pack=2.00, ship_mode='单独寄送',
         solo_ship=7.00, bundle_ship=3.50, stock=60,
         note='7天确收后单独寄送总成本45.00元，Top30需安全备货33件，库存60件充足'),
    dict(gid='GF-11', name='待产护理小样8件旅行装', role='M07优化新客随单礼（启用）',
         retail_val=59.00, bom=6.50, pack=1.00, ship_mode='随主品合包',
         solo_ship=4.50, bundle_ship=0.50, stock=320,
         note='随新客主品合包总成本仅8.00元/单，库存320件满足220件安全线'),
    dict(gid='GF-12', name='食品级硅胶围兜2件装', role='机动替补礼',
         retail_val=79.00, bom=11.00, pack=1.00, ship_mode='随主品合包',
         solo_ship=5.00, bundle_ship=1.50, stock=260,
         note='合包成本13.50元/单，作应急替补池'),
]

# ============================================================
# 3. 附件03原始主数据：9项双12初设互动玩法与优化参数
# ============================================================
# 触发基数说明：M01初设445单/优化280单源自附件01全店预售单与>=999预售单；
# M02/M03/M04分别源自附件01对应档位总单数700/320/180单。
MECHS = [
    dict(mid='M01', name='预售定金锁单瓜分红包池', mtype='预售锁客', window='12-08 20:00~12-10 23:59',
         init_rule='全店付定金满400单解锁瓜分池，单均红包30元（不限客单）',
         init_base=445, init_rate=0.90, init_unit=30.00, init_gid='-',
         opt_status='保留优化',
         opt_rule='仅限单笔实付>=999预售大件/囤货单瓜分，单均封顶25元，与M05互斥',
         opt_base=280, opt_rate=0.90, opt_unit=25.00, opt_gid='-',
         inc_orders=68, avg_inc_aov=1100.00,
         risk_gap='初设未限高客单门槛且可与神券叠加，稀释毛利'),
    dict(mid='M02', name='第一阶梯满赠（实付满599档）', mtype='阶梯满赠', window='12-08~12-12 全周期',
         init_rule='实付满599赠GF-01恒温奶瓶礼盒（单独寄送38元）',
         init_base=700, init_rate=0.80, init_unit=38.00, init_gid='GF-01',
         opt_status='保留优化',
         opt_rule='实付满599改赠GF-02合包（17元），仅享最高一档不累加',
         opt_base=700, opt_rate=0.80, opt_unit=17.00, opt_gid='GF-02',
         inc_orders=95, avg_inc_aov=630.00,
         risk_gap='初设GF-01导致PKG-FEED6净毛利跌至15.88%且库存不足'),
    dict(mid='M03', name='第二阶梯满赠（实付满999档）', mtype='阶梯满赠', window='12-08~12-12 全周期',
         init_rule='实付满999赠GF-04餐椅垫餐具套（单独寄送73元）',
         init_base=320, init_rate=0.85, init_unit=73.00, init_gid='GF-04',
         opt_status='保留优化',
         opt_rule='实付满999改赠GF-05隔尿床笠组合合包（38元），不与Tier1累加',
         opt_base=320, opt_rate=0.85, opt_unit=38.00, opt_gid='GF-05',
         inc_orders=65, avg_inc_aov=1050.00,
         risk_gap='初设单独寄送73元叠加神券必穿底'),
    dict(mid='M04', name='第三阶梯冲榜满赠（实付满1999档）', mtype='阶梯满赠', window='12-08~12-12 全周期',
         init_rule='实付满1999赠GF-06妈咪背包礼盒（单独寄送137元）',
         init_base=180, init_rate=0.85, init_unit=137.00, init_gid='GF-06',
         opt_status='保留优化',
         opt_rule='券后实付满1999改赠GF-07推车配件水壶合包（75元），不与Tier1/2累加',
         opt_base=180, opt_rate=0.85, opt_unit=75.00, opt_gid='GF-07',
         inc_orders=48, avg_inc_aov=2000.00,
         risk_gap='初设GF-06达137元，BB1000叠券直跌至10.71%'),
    dict(mid='M05', name='邀好友助力解锁高额隐藏神券', mtype='裂变助力', window='12-08~12-12 全周期',
         init_rule='邀3人助力领80元神券（满599可用，限500张，无设备互斥）',
         init_base=500, init_rate=0.70, init_unit=80.00, init_gid='-',
         opt_status='保留优化',
         opt_rule='邀4人助力（含>=1新客）领50元神券，大促价满1099可用且与M01互斥，限260张',
         opt_base=260, opt_rate=0.65, opt_unit=50.00, opt_gid='-',
         inc_orders=62, avg_inc_aov=1150.00,
         risk_gap='初设80元+低门槛+无设备限领，成本28000元且批量击穿18%毛利'),
    dict(mid='M06', name='大促巅峰夜整点抽尾款免单', mtype='巅峰抽奖', window='12-12 20:00~24:00',
         init_rule='5个整点各抽4名共20名免全部尾款（单均按1200元，未设确收门槛）',
         init_base=20, init_rate=1.00, init_unit=1200.00, init_gid='-',
         opt_status='保留优化',
         opt_rule='5个整点各抽3名共15名，单名封顶免600元，过7天无理由确收T+1返现',
         opt_base=15, opt_rate=0.80, opt_unit=600.00, opt_gid='-',
         inc_orders=32, avg_inc_aov=680.00,
         risk_gap='初设24000元使单均摊销高达20元，且未防中奖后退单占坑'),
    dict(mid='M07', name='老客带新晒单返现激励', mtype='老客拉新', window='12-08~12-12 全周期',
         init_rule='不限门槛晒单老客返40元+新客赠GF-08棉柔巾（18元），立即发放',
         init_base=300, init_rate=0.70, init_unit=58.00, init_gid='GF-08',
         opt_status='保留优化',
         opt_rule='新客首单实付>=629且过7天确收后老客返20元+新客随单合包赠GF-11（8元）',
         opt_base=250, opt_rate=0.80, opt_unit=28.00, opt_gid='GF-11',
         inc_orders=38, avg_inc_aov=640.00,
         risk_gap='初设不限门槛直接拉穿PKG-FEED6，且未过7天即返现易被P图套利'),
    dict(mid='M08', name='高客单囤货累计冲榜加赠', mtype='冲榜激励', window='12-08~12-12 全周期',
         init_rule='累计实付Top50各赠GF-10积木（45元）+100元现金红包',
         init_base=50, init_rate=1.00, init_unit=145.00, init_gid='GF-10',
         opt_status='保留优化',
         opt_rule='单账号累计确收实付>=2999入围Top30，各赠GF-10（45元）+30元现金（7天后发）',
         opt_base=30, opt_rate=1.00, opt_unit=75.00, opt_gid='GF-10',
         inc_orders=12, avg_inc_aov=2350.00,
         risk_gap='初设无2999最低入围线且现金过高'),
    dict(mid='M09', name='整点秒杀无门槛30元立减券', mtype='普发立减券', window='12-08~12-12 每晚20点',
         init_rule='每晚发400张共2000张无门槛30元券，预估核销25%（500张）',
         init_base=2000, init_rate=0.25, init_unit=30.00, init_gid='-',
         opt_status='全盘裁撤',
         opt_rule='直接取消：双11套利占比34%且净增量极低，释出15000元预算',
         opt_base=0, opt_rate=0.00, opt_unit=0.00, opt_gid='-',
         inc_orders=0, avg_inc_aov=0.00,
         risk_gap='被低客单羊毛党批量抢领叠加退货，ROI最低且严重挤压预算'),
]

# ============================================================
# 4. 附件04原始主数据：双11历史羊毛党异常样本（16条）+ 机制流量核销历史参照
# ============================================================
FRAUD_SAMPLES = [
    ('FR-01', '2025-11-11', '凑单退主品留赠品', 'DEV-8821', '138****1024', '杭州滨江A区',
     '安全座椅1099+辅食49凑单领GF-04赠品，签收当日退安全座椅仅留49元辅食', 249.00, '原方案未设按零售价扣回'),
    ('FR-02', '2025-11-11', '凑单退主品留赠品', 'DEV-3109', '139****4418', '广州天河B栋',
     '下单BB1000婴儿车领GF-06背包，仅退主品推车保留背包礼盒', 469.00, '原方案仅扣50元包材费净亏'),
    ('FR-03', '2025-11-11', '凑单退主品留赠品', 'DEV-7742', '150****8831', '成都高新C座',
     '凑单两件纸尿裤箱领Tier1礼盒后退掉1箱，实付跌破599但未追回赠品', 129.00, '缺失部分退货重算门槛校验'),
    ('FR-04', '2025-11-11', '凑单退主品留赠品', 'DEV-5520', '186****2209', '苏州园区D栋',
     '凑单床品+奶瓶领Tier2礼盒后拆单退床品，单独寄送赠品无法拦截', 249.00, '单独寄送赠品难与主单同步截停'),
    ('FR-05', '2025-11-11', '同设备小号裂变刷券', 'DEV-9901', '137****6612', '深圳南山E区',
     '单台设备切换9个小号互相助力，套领80元神券后低价倒卖湿巾纸尿裤', 720.00, '未限制单设备单周期限领1张'),
    ('FR-06', '2025-11-11', '同地址多账号刷券', 'DEV-9902~08', '135****3310等', '东莞长安某代收点',
     '同一收货地址关联7个账号互助解锁6张80元隐藏券，全部叠加满599档下单', 480.00, '未对同收件地址/手机号合并计数'),
    ('FR-07', '2025-11-11', '无门槛券羊毛套利', 'DEV-1140', '136****9087', '武汉洪山F区',
     '脚本抢M09同类无门槛30元券12张用于购买低客单试用品及凑单退差', 360.00, '无门槛立减券极易遭脚本批量收割'),
    ('FR-08', '2025-11-11', '无门槛券羊毛套利', 'DEV-2041', '158****7740', '郑州金水G区',
     '8个关联小号抢无门槛立减券后下单低利润耗材，套利退货率达34%', 240.00, '占库存不产生真实复购净增量'),
    ('FR-09', '2025-11-10', '预售红包7天内退单套利', 'DEV-4412', '189****5102', '上海浦东H区',
     '预售锁单瓜分30元红包后收货第3天全额退货，红包等价积分已用于小号消费', 30.00, '未绑定尾款7天无理由期追回'),
    ('FR-10', '2025-11-10', '预售红包低客单稀释', 'DEV-4490', '152****1980', '南京鼓楼I区',
     '批量用低客单单品付定金抢占红包池份额，拉低高客单大件补贴池', 90.00, '原方案未限制仅>=999订单参池'),
    ('FR-11', '2025-11-11', '晒单返现P图/退货套现', 'DEV-6615', '181****3094', '佛山顺德J区',
     '收货当天借网图晒单套现40元红包+棉柔巾，第5天发起七天无理由全额退货', 109.00, '未设过7天无理由期T+1发奖'),
    ('FR-12', '2025-11-11', '晒单返现老客自买套现', 'DEV-6619', '181****3094', '佛山顺德J区',
     '同一手机号注册小号充当“新客”购买低毛利入门品套取老带新58元奖励', 58.00, '未校验同设备/同收件人且门槛过低'),
    ('FR-13', '2025-11-11', '巅峰免单退货占坑', 'DEV-8103', '177****6421', '长沙岳麓K区',
     '整点抢单中奖免单后先发空包/后对部分合并品退款，占坑消耗大额奖池', 1200.00, '未限制单名封顶且未延迟7天确收打款'),
    ('FR-14', '2025-11-11', '冲榜退单刷榜', 'DEV-9204', '133****8155', '青岛市南L区',
     '大促末期拍下高客单婴儿车冲进Top50领完赠品红包后拒收主品退单', 259.00, '须单账号确收过7天再核发榜单礼'),
    ('FR-15', '2025-11-11', '僵尸新客助力', 'DEV-3391', '159****7120', '西安雁塔M区',
     '3个180天内已退单老号互点即解锁神券，未带来任何真实拉新流量', 80.00, '须要求4人助力且含>=1名180天真实新客'),
    ('FR-16', '2025-11-11', '跨档赠品兼得漏洞', 'DEV-7011', '188****0932', '宁波鄞州N区',
     '大促系统未设互斥，一笔2399订单同时挂接Tier1+Tier2+Tier3三重赠品', 339.00, '必须硬锁阶梯满赠只享最高一档'),
]

CHANNEL_REF = [
    ('M01', '预售定金锁单瓜分红包池', 0.14, 0.90, 68, '限>=999大件参池后，高客单锁单增量稳健'),
    ('M02', '第一阶梯满赠（实付满599档）', 0.08, 0.80, 95, '替换合包GF-02后防薅扣回按119元执行'),
    ('M03', '第二阶梯满赠（实付满999档）', 0.07, 0.85, 65, '替换合包GF-05后防薅扣回按239元执行'),
    ('M04', '第三阶梯冲榜满赠（实付满1999档）', 0.05, 0.85, 48, '替换合包GF-07后单品净毛利稳住>=19%'),
    ('M05', '邀好友助力解锁高额隐藏神券', 0.24, 0.65, 62, '提高至满1099减50+同设备限1次，压降套利24%->6%'),
    ('M06', '大促巅峰夜整点抽尾款免单', 0.09, 0.80, 32, '封顶600元+过7天确收后返现，杜绝退单占坑'),
    ('M07', '老客带新晒单返现激励', 0.19, 0.80, 38, '限制新客>=629且7天确收发20元+GF-11'),
    ('M08', '高客单囤货累计冲榜加赠', 0.06, 1.00, 12, '限制>=2999且7天确收发放'),
    ('M09', '整点秒杀无门槛30元立减券（已裁撤）', 0.34, 0.25, 0, '双11历史套利占比高达34%，低效且穿底，决定裁撤'),
]

# ============================================================
# 5. 计算引擎：从原始输入确定性复算全部衍生结果
# ============================================================
GIFT_MAP = {g['gid']: g for g in GIFTS}


def gift_cost(gid, mode=None):
    g = GIFT_MAP[gid]
    m = mode or g['ship_mode']
    ship = g['solo_ship'] if m == '单独寄送' else g['bundle_ship']
    return round(g['bom'] + g['pack'] + ship, 2)


def mech_init_cost(m):
    return round(m['init_base'] * m['init_rate'] * m['init_unit'], 2)


def mech_opt_cost(m):
    return round(m['opt_base'] * m['opt_rate'] * m['opt_unit'], 2)


TOTAL_ORDERS = sum(s['base_qty'] + s['inc_qty'] for s in SKUS)          # 1200
TOTAL_BASE_ORDERS = sum(s['base_qty'] for s in SKUS)                     # 780
TOTAL_INC_ORDERS = sum(s['inc_qty'] for s in SKUS)                       # 420
TOTAL_PRESALE_ALL = sum(round((s['base_qty'] + s['inc_qty']) * s['presale_ratio']) for s in SKUS)  # 445
TOTAL_PRESALE_GE999 = sum(
    round((s['base_qty'] + s['inc_qty']) * s['presale_ratio'])
    for s in SKUS if s['live_price'] >= 999.00
)  # 280

INIT_TOTAL_BUDGET = round(sum(mech_init_cost(m) for m in MECHS), 2)
OPT_TOTAL_BUDGET = round(sum(mech_opt_cost(m) for m in MECHS), 2)

M06_INIT_AMORT = round(mech_init_cost(next(m for m in MECHS if m['mid'] == 'M06')) / TOTAL_ORDERS, 2)  # 20.00
M06_OPT_AMORT = round(mech_opt_cost(next(m for m in MECHS if m['mid'] == 'M06')) / TOTAL_ORDERS, 2)    # 6.00

# Sanity assertions linking 附件01 & 附件03
assert TOTAL_ORDERS == 1200, TOTAL_ORDERS
assert TOTAL_PRESALE_ALL == 445, TOTAL_PRESALE_ALL
assert TOTAL_PRESALE_GE999 == 280, TOTAL_PRESALE_GE999
assert sum(m['inc_orders'] for m in MECHS) == TOTAL_INC_ORDERS
assert OPT_TOTAL_BUDGET <= BUDGET_CAP

# 计算8个SKU的三态毛利：基准 / 初设(主叠与最坏) / 修复后最大允许叠加
SKU_RESULTS = []
for s in SKUS:
    tot_qty = s['base_qty'] + s['inc_qty']
    presale_qty = round(tot_qty * s['presale_ratio'])
    price_drop = round(s['daily_price'] - s['live_price'], 2)
    drop_rate = price_drop / s['daily_price']
    plat_disc = round(s['live_price'] * PLAT_DISCOUNT_RATE, 2)
    plat_fee = round(s['live_price'] * PLAT_FEE_RATE, 2)
    base_margin_amt = round(s['live_price'] - s['bom_cost'] - s['ship_cost'] - plat_disc - plat_fee, 2)
    base_margin_rate = round(base_margin_amt / s['live_price'], 4)

    # Tier gift costs (initial vs repaired)
    if s['tier'] == '满599档':
        init_gift_id, opt_gift_id = 'GF-01', 'GF-02'
    elif s['tier'] == '满999档':
        init_gift_id, opt_gift_id = 'GF-04', 'GF-05'
    else:
        init_gift_id, opt_gift_id = 'GF-06', 'GF-07'
    init_gift_c = gift_cost(init_gift_id)
    opt_gift_c = gift_cost(opt_gift_id)

    # Initial main stacking: initial tier gift + M06 init amort (20) + M05 init coupon (80, since M05 threshold was >=599)
    init_main_promo = round(init_gift_c + M06_INIT_AMORT + 80.00, 2)
    init_main_amt = round(base_margin_amt - init_main_promo, 2)
    init_main_rate = round(init_main_amt / s['live_price'], 4)

    # Initial worst stacking: also add M01 (30) + M07 (58) + M08 (145 if >=1999)
    init_worst_extra = 30.00 + 58.00 + (145.00 if s['live_price'] >= 2399.00 else 0.00)
    init_worst_promo = round(init_main_promo + init_worst_extra, 2)
    init_worst_amt = round(base_margin_amt - init_worst_promo, 2)
    init_worst_rate = round(init_worst_amt / s['live_price'], 4)

    # Also test single-tier gift + M06 only on Tier1 edge SKU
    init_gift_only_promo = round(init_gift_c + M06_INIT_AMORT, 2)
    init_gift_only_amt = round(base_margin_amt - init_gift_only_promo, 2)
    init_gift_only_rate = round(init_gift_only_amt / s['live_price'], 4)

    # Repaired max allowed stacking per INT12-04 & INT12-05:
    # - Gift: opt_gift_c (with note for BB1000 if using M05 voucher post-paid drops to 1949 -> Tier2 GF-05;
    #   here we test BOTH full Tier gift + voucher for strict stress test!)
    # - M06 amort: 6.00
    # - Coupon/Red packet (mutually exclusive M01 vs M05):
    #     live_price < 999: 0
    #     999 <= live_price < 1099: M01 = 25.00 (M05 >=1099 blocked)
    #     live_price >= 1099: max(M01=25, M05=50) = 50.00
    if s['live_price'] < 999.00:
        opt_coupon = 0.00
        coupon_note = '无(门槛<999禁券)'
    elif s['live_price'] < 1099.00:
        opt_coupon = 25.00
        coupon_note = 'M01预售红包25(M05禁)'
    else:
        opt_coupon = 50.00
        coupon_note = 'M05神券50(与M01互斥)'

    # - M07 referral cashback: allowed if live_price >= 629 (PKG-FEED6 599 blocked)
    opt_m07 = 28.00 if s['live_price'] >= 629.00 else 0.00
    # - M08 ranking reward: only if live_price >= 2899 (or cumulative >= 2999; included on VIP01 for strict stress)
    opt_m08 = 75.00 if s['live_price'] >= 2899.00 else 0.00

    opt_promo = round(opt_gift_c + M06_OPT_AMORT + opt_coupon + opt_m07 + opt_m08, 2)
    opt_amt = round(base_margin_amt - opt_promo, 2)
    opt_rate = round(opt_amt / s['live_price'], 4)

    assert opt_rate >= MARGIN_FLOOR, f"{s['sku']} repaired margin {opt_rate} < 0.18!"

    SKU_RESULTS.append(dict(
        **s,
        tot_qty=tot_qty,
        presale_qty=presale_qty,
        price_drop=price_drop,
        drop_rate=round(drop_rate, 4),
        plat_disc=plat_disc,
        plat_fee=plat_fee,
        base_margin_amt=base_margin_amt,
        base_margin_rate=base_margin_rate,
        init_gift_id=init_gift_id,
        init_gift_c=init_gift_c,
        opt_gift_id=opt_gift_id,
        opt_gift_c=opt_gift_c,
        init_gift_only_promo=init_gift_only_promo,
        init_gift_only_amt=init_gift_only_amt,
        init_gift_only_rate=init_gift_only_rate,
        init_main_promo=init_main_promo,
        init_main_amt=init_main_amt,
        init_main_rate=init_main_rate,
        init_worst_promo=init_worst_promo,
        init_worst_amt=init_worst_amt,
        init_worst_rate=init_worst_rate,
        opt_coupon=opt_coupon,
        coupon_note=coupon_note,
        opt_m07=opt_m07,
        opt_m08=opt_m08,
        opt_promo=opt_promo,
        opt_amt=opt_amt,
        opt_rate=opt_rate,
    ))

# 汇总全盘GMV与ROI
BASE_GMV = round(sum(r['base_qty'] * r['live_price'] for r in SKU_RESULTS), 2)
INC_GMV = round(sum(r['inc_qty'] * r['live_price'] for r in SKU_RESULTS), 2)
TOT_GMV = round(BASE_GMV + INC_GMV, 2)
assert round(sum(m['inc_orders'] * m['avg_inc_aov'] for m in MECHS), 2) == INC_GMV

BASE_PROD_PROFIT = round(sum(r['base_qty'] * r['base_margin_amt'] for r in SKU_RESULTS), 2)
INC_PROD_PROFIT = round(sum(r['inc_qty'] * r['base_margin_amt'] for r in SKU_RESULTS), 2)
TOT_PROD_PROFIT = round(BASE_PROD_PROFIT + INC_PROD_PROFIT, 2)

NET_INC_PROFIT = round(INC_PROD_PROFIT - OPT_TOTAL_BUDGET, 2)
NET_ALL_PROFIT = round(TOT_PROD_PROFIT - OPT_TOTAL_BUDGET, 2)
ALL_NET_MARGIN_RATE = round(NET_ALL_PROFIT / TOT_GMV, 4)

GMV_ROI = round(INC_GMV / OPT_TOTAL_BUDGET, 2)
MARGIN_ROI = round(INC_PROD_PROFIT / OPT_TOTAL_BUDGET, 2)
PROMO_EXPENSE_RATE = round(OPT_TOTAL_BUDGET / TOT_GMV, 4)

# ============================================================
# 6. 写入辅助
# ============================================================
def write_table(wb, sheet_name, title, headers, rows, widths, first=False):
    ws = wb.active if first else wb.create_sheet(sheet_name)
    ws.title = sheet_name
    write_title(ws, title, len(headers))
    for c, h in enumerate(headers, 1):
        ws.cell(row=2, column=c, value=h)
    style_header(ws, 2, len(headers))
    for i, r in enumerate(rows, 3):
        for c, val in enumerate(r, 1):
            ws.cell(row=i, column=c, value=val)
    wrap_all(ws, min_row=2)
    autowidth(ws, widths)
    return ws


# ============================================================
# 7. 生成 5 份附件
# ============================================================
def generate_attachments():
    # 附件01：双12高客单货盘与基准毛利底账.xlsx
    wb1 = openpyxl.Workbook()
    r1 = [[s['sku'], s['name'], s['cat'], s['tier'], s['daily_price'], s['live_price'],
           round(s['daily_price'] - s['live_price'], 2), s['bom_cost'], s['ship_cost'],
           s['base_qty'] + s['inc_qty'], s['note']] for s in SKUS]
    write_table(wb1, '主推货盘成本与价格',
                f'棉朵BloomBaby双12高客单主推货盘原始底账（纯CNY，锚点{ANCHOR_DATE}）',
                ['SKU编码', '商品/组合名称', '品类', '初设满赠档位', '日常零售价(元)',
                 '双12大促直播价(元)', '大促价降幅(元)', '采购BOM成本(元)',
                 '主品基础履约费(元)', '大促预计总单量(单)', '货盘定位说明'],
                r1, [14, 38, 12, 12, 15, 16, 14, 15, 16, 16, 38], first=True)

    r1b = [[r['sku'], r['name'], r['base_qty'], r['inc_qty'], r['tot_qty'],
            f"{r['presale_ratio']*100:.0f}%", r['presale_qty'],
            '是(>=999)' if r['live_price'] >= 999 else '否(<999)',
            f"{r['peak_ratio']*100:.0f}%", round(r['tot_qty'] * r['live_price'], 2)]
           for r in SKU_RESULTS]
    r1b.append(['合计', '全盘8款主推汇总', TOTAL_BASE_ORDERS, TOTAL_INC_ORDERS, TOTAL_ORDERS,
                '-', TOTAL_PRESALE_ALL, f'其中>=999预售={TOTAL_PRESALE_GE999}单', '-', TOT_GMV])
    write_table(wb1, '自然基线与预售分布',
                '双12自然基线 vs 互动增量单量及预售/爆发拆分（元/单）',
                ['SKU编码', '商品/组合名称', '无互动基线单量', '互动归因增量单量', '大促总单量',
                 '预售占比', '预售锁单数', '预售>=999资格', '巅峰夜占比', '大促预计GMV(元)'],
                r1b, [14, 38, 15, 16, 13, 11, 13, 16, 12, 16])
    wb1.save(os.path.join(ATT, '附件01_双12高客单货盘与基准毛利底账.xlsx'))

    # 附件02：互动赠品BOM采购与物流成本库.xlsx
    wb2 = openpyxl.Workbook()
    r2 = [[g['gid'], g['name'], g['role'], g['retail_val'], g['bom'], g['pack'],
           g['ship_mode'], g['solo_ship'], g['bundle_ship'],
           gift_cost(g['gid'], '单独寄送'), gift_cost(g['gid'], '随主品合包'),
           g['stock'], g['note']] for g in GIFTS]
    write_table(wb2, '候选赠品BOM与物流报价',
                '棉朵BloomBaby双12候选赠品BOM采购、仓内包材与双模式物流报价表（CNY）',
                ['赠品编码', '赠品名称', '用途定位', '对外感知零售价(元)', '采购BOM单价(元)',
                 '仓内打包耗材(元)', '默认发货方式', '单独寄送快递费(元)', '合包续重附加费(元)',
                 '单独寄送总成本(元)', '随主品合包总成本(元)', '当前备货库存(件)', '选品与库存备注'],
                r2, [10, 34, 24, 16, 15, 15, 13, 16, 16, 16, 16, 15, 42], first=True)
    wb2.save(os.path.join(ATT, '附件02_互动赠品BOM采购与物流成本库.xlsx'))

    # 附件03：双12互动玩法初设方案与预估触发台账.xlsx
    wb3 = openpyxl.Workbook()
    r3 = [[m['mid'], m['name'], m['mtype'], m['window'], m['init_rule'],
           m['init_base'], f"{m['init_rate']*100:.0f}%", m['init_unit'],
           mech_init_cost(m), m['opt_status'], m['opt_rule'],
           m['opt_base'], f"{m['opt_rate']*100:.0f}%", m['opt_unit'],
           mech_opt_cost(m), m['inc_orders'], m['avg_inc_aov'],
           round(m['inc_orders'] * m['avg_inc_aov'], 2), m['risk_gap']] for m in MECHS]
    r3.append(['合计', '全盘9项机制总计', '-', PROMO_WINDOW, '初设超上限+存在穿底',
               '-', '-', '-', INIT_TOTAL_BUDGET, '留8裁1', f'预算硬上限={BUDGET_CAP:.0f}元',
               '-', '-', '-', OPT_TOTAL_BUDGET, TOTAL_INC_ORDERS, '-', INC_GMV,
               f'预算净压降={round(INIT_TOTAL_BUDGET - OPT_TOTAL_BUDGET, 2)}元'])
    write_table(wb3, '初设玩法与裁剪预算台账',
                '棉朵BloomBaby双12大促互动玩法初设草案与优化参数对照输入台账（CNY）',
                ['玩法ID', '玩法名称', '玩法类型', '适用时段', '初设机制规则',
                 '初设触发基数', '初设核销率', '初设单次成本(元)', '初设预计总投入(元)',
                 '审定处置', '优化调整后规则', '核定触发基数', '核定核销率', '核定单次成本(元)',
                 '核定预计总投入(元)', '归因增量单数', '归因客单均值(元)', '机制归因增量GMV(元)', '初设风险诊断'],
                r3, [9, 26, 12, 22, 36, 13, 12, 14, 16, 12, 38, 13, 12, 14, 16, 13, 15, 16, 38], first=True)
    wb3.save(os.path.join(ATT, '附件03_双12互动玩法初设方案与预估触发台账.xlsx'))

    # 附件04：大促羊毛党风控监测样本与历史异常台账.xlsx
    wb4 = openpyxl.Workbook()
    write_table(wb4, '双11历史异常羊毛样本',
                '棉朵BloomBaby双11大促历史羊毛党与异常套利抽检样本（16起，双12风控依据）',
                ['样本ID', '发生日期', '异常类型', '关联设备指纹', '脱敏手机号', '收件聚集区域',
                 '异常行为路径描述', '单案净损失/套利额(元)', '风控缺陷归因'],
                FRAUD_SAMPLES, [10, 12, 20, 14, 14, 18, 44, 16, 36], first=True)

    r4b = [[mid, name, f"{abuse*100:.0f}%", f"{keep*100:.0f}%", inc, note]
           for mid, name, abuse, keep, inc, note in CHANNEL_REF]
    write_table(wb4, '各玩法历史套利与留存参照',
                '各互动玩法历史套利率、确收留存率及净增量归因对照',
                ['玩法ID', '玩法名称', '历史异常套利占比', '确收有效留存率', '双12归因增量单数', '风控治理结论'],
                r4b, [10, 28, 16, 16, 16, 46])
    wb4.save(os.path.join(ATT, '附件04_大促羊毛党风控监测样本与历史异常台账.xlsx'))

    # 附件05：双12互动规则与毛利风控口径.xlsx
    wb5 = openpyxl.Workbook()
    rules = [
        ['INT12-01', '总预算硬上限与币种口径',
         f'锚点日期 {ANCHOR_DATE}，大促周期 {PROMO_WINDOW}，全盘纯 CNY 核算；全部保留互动玩法核定预期总投入硬上限 <= {BUDGET_CAP:,.2f} 元。初设超限须通过裁撤冗余玩法+改用合包赠品+提门槛压缩至硬上限内，并设 {BUDGET_CAP:,.0f} 元全盘预算熔断线。'],
        ['INT12-02', '边际净毛利穿透公式与18.0%硬底线',
         '平台满减品牌分摊 = 双12大促直播价 × 6.0%；平台基础扣点及售后备抵 = 双12大促直播价 × 5.0%（佣金3%+损耗2%，合计11.0%）；基准净毛利额 = 双12大促直播价 - 主品BOM - 主品履约费 - 平台满减分摊(6%) - 平台基础扣点(5%)；单均免单摊销 = M06总预算 ÷ 全盘总单数(1200单，初设20.00元/单，修复后6.00元/单)；边际净毛利额 = 基准净毛利额 - 赠品采购及物流成本 - 叠加券/红包/返现/冲榜成本 - 单均免单摊销；边际净毛利率 = 边际净毛利额 ÷ 双12大促直播价，硬底线 >= 18.0%。'],
        ['INT12-03', '赠品履约成本与安全库存校验',
         '单独寄送总成本 = 采购BOM + 打包耗材 + 单独快递费；随主品合包总成本 = 采购BOM + 打包耗材 + 合包续重费；主档赠品备货库存须 >= 有效核销单数 × 1.10（安全冗余10%），库存不足严禁入选（GF-01 450件<616件、GF-03 180件<616件均淘汰）。'],
        ['INT12-04', '三档阶梯满赠互斥与不累加规则',
         '按扣除优惠券后的最终实付金额判定档位：满599元享Tier1、满999元享Tier2、满1999元享Tier3。单笔订单只享最高达标一档赠品，严禁跨档逐级累加；用券后实付跌破原档位门槛的，按券后实付降档发放或须凑单补足。'],
        ['INT12-05', '叠券互斥锁与用券/返现门槛红线',
         'M01预售定金红包(25元)限实付>=999元参池；M05邀友助力隐藏神券调整为4人助力(含>=1名180天新客)、大促价满1099元减50元，且与M01预售红包严格互斥（系统择优二选一）；M07老客带新晒单返现(老客20元+新客GF-11 8元=28元)限新客首单实付>=629元触发；M08冲榜Top30须单账号累计确收实付>=2999元入围。'],
        ['INT12-06', '全盘增量GMV与互动ROI口径',
         '互动归因增量GMV = SUM(SKU增量单量 × 双12大促直播价)；互动增量商品净毛利 = SUM(SKU增量单量 × SKU基准净毛利额)；全盘互动净收益 = 互动增量商品净毛利 - 核定互动总预算；互动GMV ROI = 增量GMV ÷ 核定总预算；互动毛利ROI = 增量商品净毛利 ÷ 核定总预算；全盘费率 = 核定总预算 ÷ 全盘大促总GMV。'],
        ['INT12-07', '防羊毛党硬性风控与追回规则',
         '(1) 凑单退主品留赠品：部分退货导致剩余实付跌破满赠/冲榜门槛且赠品未完整未拆封退回的，按附件02「对外感知零售价」从退款中全额扣回（GF-02扣119元、GF-05扣239元、GF-07扣459元、GF-10扣159元）；(2) 裂变限领：同设备指纹、同收件手机号或同详细收货地址，双12全周期限领1张隐藏神券且最多助力1次；(3) 7天追回：M06免单、M07晒单返现、M08冲榜红包均于过7天无理由确收且无退货后T+1发放，7天内退款直接取消资格并追回。'],
        ['INT12-08', '台账交付与可审计规范',
         '《双12大促互动机制设计与边际毛利风控台账.xlsx》须包含6个工作表：互动机制矩阵与预算核定 / 阶梯赠品选型与成本对照 / 单品边际毛利穿透测试 / 极端叠券情景压力测试 / 防薅风控阈值与执行SOP / ROI测算与口径说明。全部数字须可由附件01~04按INT12-01~07复算。'],
    ]
    write_table(wb5, '核心规则INT12_01_08',
                '棉朵BloomBaby双12大促互动设计、毛利穿透与防薅风控官方口径（INT12-01~08）',
                ['规则编号', '规则名称', '官方执行口径与阈值定义'],
                rules, [14, 28, 105], first=True)

    param_rows = [
        ['BUDGET_CAP', '核定互动总预算硬上限', f'{BUDGET_CAP:.2f} 元', 'INT12-01'],
        ['MARGIN_FLOOR', '单笔边际净毛利率硬底线', f'{MARGIN_FLOOR*100:.1f}%', 'INT12-02'],
        ['PLAT_DISCOUNT_RATE', '平台大促满减品牌分摊率', f'{PLAT_DISCOUNT_RATE*100:.1f}% (按双12大促直播价)', 'INT12-02'],
        ['PLAT_FEE_RATE', '平台佣金及售后损耗备抵率', f'{PLAT_FEE_RATE*100:.1f}% (佣金3%+损耗2%)', 'INT12-02'],
        ['SAFETY_STOCK_MULT', '赠品安全备货冗余系数', f'{SAFETY_STOCK_MULT:.2f}x (有效单数×1.10)', 'INT12-03'],
        ['M06_AMORT_INIT', '初设免单单均摊销基准', f'{M06_INIT_AMORT:.2f} 元/单 (24000÷1200)', 'INT12-02'],
        ['M06_AMORT_OPT', '修复免单单均摊销基准', f'{M06_OPT_AMORT:.2f} 元/单 (7200÷1200)', 'INT12-02'],
        ['RETENTION_DAYS', '免单/返现/冲榜延迟确收观察期', '7天无理由期满且无局部退货后T+1打款', 'INT12-07'],
        ['ANTI_FRAUD_CAP', '同设备/手机号/地址限领上限', '全周期神券限领1张、助力限1次、凑单退货按感知零售价扣回', 'INT12-07'],
    ]
    write_table(wb5, '参数字典与阈值清单',
                '双12大促互动计算参数与风控阈值权威字典',
                ['参数代号', '参数含义', '权威取值/口径', '对应规则'],
                param_rows, [22, 30, 56, 14])
    wb5.save(os.path.join(ATT, '附件05_双12互动规则与毛利风控口径.xlsx'))


# ============================================================
# 8. 生成交付物（6 sheet 可审计台账）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()

    # Sheet 1: 互动机制矩阵与预算核定
    s1 = []
    for m in MECHS:
        ic = mech_init_cost(m)
        oc = mech_opt_cost(m)
        diff = round(oc - ic, 2)
        inc_gmv = round(m['inc_orders'] * m['avg_inc_aov'], 2) if m['opt_status'] != '全盘裁撤' else 0.00
        s1.append([m['mid'], m['name'], m['mtype'], m['window'],
                   m['init_base'], f"{m['init_rate']*100:.0f}%", m['init_unit'], ic,
                   m['opt_status'], m['opt_base'], f"{m['opt_rate']*100:.0f}%", m['opt_unit'], oc,
                   diff, m['inc_orders'], inc_gmv, m['opt_rule']])
    s1.append(['合计', '双12全盘互动机制总计', '-', PROMO_WINDOW,
               '-', '-', '-', INIT_TOTAL_BUDGET,
               '留8裁1', '-', '-', '-', OPT_TOTAL_BUDGET,
               round(OPT_TOTAL_BUDGET - INIT_TOTAL_BUDGET, 2), TOTAL_INC_ORDERS, INC_GMV,
               f'硬上限{BUDGET_CAP:.0f}元，使用率{OPT_TOTAL_BUDGET/BUDGET_CAP*100:.2f}%，余量{BUDGET_CAP-OPT_TOTAL_BUDGET:.2f}元'])
    write_table(wb, '互动机制矩阵与预算核定',
                f'双12互动机制矩阵与预算裁剪核定表（硬上限{BUDGET_CAP:,.0f}元 · 纯CNY）',
                ['玩法ID', '玩法名称', '玩法类型', '生效时段',
                 '初设基数', '初设核销率', '初设单次成本', '初设总投入(元)',
                 '审定处置', '核定基数', '核定核销率', '核定单次成本', '核定总投入(元)',
                 '预算增减(元)', '归因增量单数', '归因增量GMV(元)', '优化后执行规则'],
                s1, [9, 25, 11, 20, 10, 11, 13, 14, 11, 10, 11, 13, 14, 13, 13, 15, 42], first=True)

    # Sheet 2: 阶梯赠品选型与成本对照
    tier_checks = [
        ('满599档(M02)', 'GF-01', 'GF-02', 560),
        ('满999档(M03)', 'GF-04', 'GF-05', 272),
        ('满1999档(M04)', 'GF-06', 'GF-07', 153),
        ('老客带新新客礼(M07)', 'GF-08', 'GF-11', 200),
        ('冲榜Top30礼(M08)', 'GF-10', 'GF-10', 30),
    ]
    s2 = []
    for tname, igid, ogid, eff_qty in tier_checks:
        ig, og = GIFT_MAP[igid], GIFT_MAP[ogid]
        ic, oc = gift_cost(igid), gift_cost(ogid)
        safe_req = int(-(-eff_qty * SAFETY_STOCK_MULT // 1))  # ceil
        s2.append([tname, eff_qty, safe_req,
                   f"{igid} {ig['name']}", ig['ship_mode'], ic, ig['stock'],
                   '库存不足' if ig['stock'] < safe_req else '库存充足',
                   f"{ogid} {og['name']}", og['ship_mode'], og['bom'], og['pack'],
                   og['solo_ship'] if og['ship_mode'] == '单独寄送' else og['bundle_ship'],
                   oc, og['retail_val'], og['stock'],
                   '达标(充足)' if og['stock'] >= safe_req else '不达标',
                   round(ic - oc, 2), round((ic - oc) * eff_qty, 2)])
    # Add GF-03 rejected decoy row
    g3 = GIFT_MAP['GF-03']
    s2.append(['满599档备选拦截', 560, 616,
               f"GF-03 {g3['name']}", g3['ship_mode'], gift_cost('GF-03'), g3['stock'],
               '库存不足(180<616)', '淘汰不入选', '-', '-', '-', '-', '-', g3['retail_val'], g3['stock'],
               '淘汰', 0.00, 0.00])
    write_table(wb, '阶梯赠品选型与成本对照',
                '阶梯满赠与专项赠品选型、物流模式成本及1.10倍库存冗余校验表',
                ['适用档位/机制', '预计有效核销单', '安全备货需求(1.1x)',
                 '初设赠品', '初设发货方式', '初设单件成本(元)', '初设库存', '初设库存校验',
                 '最终选用赠品', '核定发货方式', '采购BOM', '仓内耗材', '物流/续重费',
                 '核定单件成本(元)', '防薅扣回零售价(元)', '核定库存', '核定库存校验',
                 '单件节省(元)', '该档总节省(元)'],
                s2, [18, 14, 15, 28, 13, 14, 10, 14, 28, 13, 10, 10, 11, 14, 16, 10, 13, 12, 14])

    # Sheet 3: 单品边际毛利穿透测试
    s3 = []
    ws3_flags = []
    for r in SKU_RESULTS:
        s3.append([r['sku'], r['name'], r['tier'], r['daily_price'], r['live_price'],
                   r['price_drop'], f"{r['drop_rate']*100:.2f}%",
                   round(r['bom_cost'] + r['ship_cost'], 2), r['plat_disc'], r['plat_fee'],
                   r['base_margin_amt'], f"{r['base_margin_rate']*100:.2f}%",
                   r['init_main_promo'], r['init_main_amt'], f"{r['init_main_rate']*100:.2f}%",
                   '穿底(<18%)' if r['init_main_rate'] < MARGIN_FLOOR else '达标',
                   r['init_worst_promo'], f"{r['init_worst_rate']*100:.2f}%",
                   r['opt_gift_c'], M06_OPT_AMORT, r['opt_coupon'], r['opt_m07'], r['opt_m08'],
                   r['opt_promo'], r['opt_amt'], f"{r['opt_rate']*100:.2f}%",
                   '达标(>=18%)' if r['opt_rate'] >= MARGIN_FLOOR else '穿底',
                   r['coupon_note']])
        ws3_flags.append((r['init_main_rate'] < MARGIN_FLOOR, r['opt_rate'] >= MARGIN_FLOOR))
    ws3 = write_table(wb, '单品边际毛利穿透测试',
                      '8款主推SKU基准毛利、初设穿底诊断与修复后最大允许叠加边际毛利率穿透表（底线18.0%）',
                      ['SKU编码', '商品名称', '满赠档位', '日常价', '双12大促价',
                       '大促降幅', '降幅率', '主品BOM+履约', '平台满减(6%)', '平台扣点(5%)',
                       '基准净毛利', '基准净毛利率',
                       '初设主叠成本', '初设主叠毛利', '初设主叠毛利率', '初设判定',
                       '初设极叠成本', '初设极叠毛利率',
                       '核定赠品费', '核定免单摊销', '允许用券/红包', '允许晒单返现', '冲榜专款',
                       '修复叠加总成本', '修复净毛利', '修复边际净毛利率', '修复判定', '用券互斥约束'],
                      s3, [12, 32, 10, 9, 11, 9, 9, 13, 12, 12, 11, 12, 12, 12, 13, 12, 12, 13,
                           11, 12, 13, 12, 10, 13, 11, 15, 13, 24])
    for idx, (init_breach, opt_ok) in enumerate(ws3_flags, 3):
        if init_breach:
            ws3.cell(row=idx, column=15).fill = WARN_FILL
            ws3.cell(row=idx, column=16).fill = WARN_FILL
            ws3.cell(row=idx, column=16).font = WARN_FONT
        if opt_ok:
            ws3.cell(row=idx, column=26).fill = OK_FILL
            ws3.cell(row=idx, column=27).fill = OK_FILL
            ws3.cell(row=idx, column=27).font = OK_FONT

    # Sheet 4: 极端叠券情景压力测试
    # 展示典型单笔叠加场景（包含券后落档判例与穿底对比）
    stress_scenarios = [
        ('SC-01', 'PKG-FEED6(599)', '初设仅赠GF-01+免单摊销', 599.00, 153.11, 38.00 + 20.00,
         'GF-01(38)+M06(20)', '不用券即跌破18%底线，必须改用合包GF-02'),
        ('SC-02', 'PKG-FEED6(599)', '初设叠助力神券+预售红包(不含晒单)', 599.00, 153.11, 38.00 + 20.00 + 80.00 + 30.00,
         'GF-01(38)+M06(20)+M05(80)+M01(30)', '直接负毛利亏损(-2.49%)，严禁低客单叠券'),
        ('SC-02b', 'PKG-FEED6(599)', '初设极端全叠(含晒单返现58元)', 599.00, 153.11, 38.00 + 20.00 + 80.00 + 30.00 + 58.00,
         'GF-01(38)+M06(20)+M05(80)+M01(30)+M07(58)', '极端全叠亏损(-12.17%)，单单倒贴72.89元'),
        ('SC-03', 'PKG-FEED6(599)', '修复后合法上线态(合包GF-02+免单)', 599.00, 153.11, 17.00 + 6.00,
         'GF-02(17)+M06(6); M01/M05/M07均锁死禁叠', '边际净毛利率21.72%，安全守住18%红线'),
        ('SC-04', 'PKG-NP04(629)', '修复后最高叠加(合包GF-02+免单+晒单)', 629.00, 197.81, 17.00 + 6.00 + 28.00,
         'GF-02(17)+M06(6)+M07(28)', '符合>=629晒单门槛，边际净毛利率23.34%'),
        ('SC-05', 'PKG-CM90(1049)', '修复后最高叠加(合包GF-05+免单+预售+晒单)', 1049.00, 316.61, 38.00 + 6.00 + 25.00 + 28.00,
         'GF-05(38)+M06(6)+M01(25)+M07(28); <1099禁M05', '边际净毛利率20.94%，预售+晒单可并发'),
        ('SC-06', 'PKG-CS200(1099)', '初设叠GF-04+M05神券+免单', 1099.00, 333.11, 73.00 + 20.00 + 80.00,
         'GF-04(73)+M06(20)+M05(80)', '毛利率跌至14.57%穿底'),
        ('SC-07', 'PKG-CS200(1099)', '修复后最高叠加(合包GF-05+M05+免单+晒单)', 1099.00, 333.11, 38.00 + 6.00 + 50.00 + 28.00,
         'GF-05(38)+M06(6)+M05(50)+M07(28); M01互斥', '用50元券实付1049>=999仍享Tier2，毛利率19.21%>=18%'),
        ('SC-08', 'PKG-BB1000(1999)', '初设极叠(GF-06+M05+M01+M06+M07)', 1999.00, 539.11, 137.00 + 20.00 + 80.00 + 30.00 + 58.00,
         'GF-06(137)+M06(20)+M05(80)+M01(30)+M07(58)', '跌至10.71%严重穿底，必须替换GF-07并加互斥锁'),
        ('SC-09', 'PKG-BB1000(1999)', '修复后用M05(实付1949落Tier2 GF-05)+免单+晒单', 1999.00, 539.11, 38.00 + 6.00 + 50.00 + 28.00,
         'GF-05(38)+M06(6)+M05(50)+M07(28) [INT12-04券后落档]', '按券后实付1949落Tier2赠礼，毛利率20.87%>=18%'),
        ('SC-10', 'PKG-BB1000(1999)', '修复后强压满配(Tier3 GF-07+M05+免单+晒单)', 1999.00, 539.11, 75.00 + 6.00 + 50.00 + 28.00,
         'GF-07(75)+M06(6)+M05(50)+M07(28)', '即便凑单保留Tier3赠品并并发M05+M07，仍达19.02%>=18%'),
        ('SC-11', 'PKG-VIP01(2899)', '初设全叠(GF-06+M05+M01+M06+M07+M08)', 2899.00, 925.11, 137.00 + 20.00 + 80.00 + 30.00 + 58.00 + 145.00,
         '含初设M08(145)全叠', '跌至15.70%穿底'),
        ('SC-12', 'PKG-VIP01(2899)', '修复后全叠(GF-07+M05+M06+M07+M08)', 2899.00, 925.11, 75.00 + 6.00 + 50.00 + 28.00 + 75.00,
         'GF-07(75)+M06(6)+M05(50)+M07(28)+M08(75)', '即便含冲榜加赠75元，毛利率仍达23.84%>=18%'),
    ]
    s4 = []
    for sid, sku, scen, live_p, base_m, cost_sum, items, concl in stress_scenarios:
        net_m = round(base_m - cost_sum, 2)
        rate = round(net_m / live_p, 4)
        verdict = '达标(>=18.0%)' if rate >= MARGIN_FLOOR else '穿底(<18.0%)'
        s4.append([sid, sku, scen, live_p, base_m, items, round(cost_sum, 2),
                   net_m, f"{rate*100:.2f}%", verdict, concl])
    ws4 = write_table(wb, '极端叠券情景压力测试',
                      '典型单品多机制并发叠券压力测试（验证穿底判例、券后落档与互斥锁效果）',
                      ['情景ID', '测试SKU(大促价)', '叠加情景名称', '大促基准价', '基准净毛利',
                       '叠加费用构成明细', '叠加成本合计', '叠后边际净毛利', '叠后边际净毛利率',
                       '红线判定', '风控解释与结论'],
                      s4, [9, 18, 34, 11, 11, 34, 12, 13, 14, 14, 42])
    for idx, row in enumerate(s4, 3):
        c_cell = ws4.cell(row=idx, column=10)
        r_cell = ws4.cell(row=idx, column=9)
        if '穿底' in row[9]:
            c_cell.fill = WARN_FILL
            r_cell.fill = WARN_FILL
            c_cell.font = WARN_FONT
        else:
            c_cell.fill = OK_FILL
            r_cell.fill = OK_FILL
            c_cell.font = OK_FONT

    # Sheet 5: 防薅风控阈值与执行SOP
    s5 = [
        ['RF-01', '凑单退主品留赠品扣回', 'M02/M03/M04/M08',
         '部分退货导致剩余实付跌破对应满赠/冲榜门槛且赠品未完整未拆封退回',
         '按附件02对外感知零售价全额从退款扣回：GF-02扣119元、GF-05扣239元、GF-07扣459元、GF-10扣159元',
         'OMS售后系统自动校验剩余实付并生成赠品差价扣款单'],
        ['RF-02', '裂变助力同设备/同地址限领', 'M05',
         '同设备指纹、同收件手机号或同详细收货地址批量刷隐藏神券',
         '同设备/同手机/同地址整个双12周期限领1张50元神券、最多助力1次；4人助力须含>=1名180天无成交新客',
         '下单风控网关实时拦截并冻结异常助力券核销资格'],
        ['RF-03', '7天无理由确收后延迟打款', 'M06/M07/M08',
         '中奖/晒单/冲榜后立即退单或P图套取现金红包/免单',
         '全数实行过7天无理由确认收货且无局部退货后T+1自动打款；7天内发起退货退款即刻作废资格',
         '财务对账表与客服售后闭环联动，确认无在途退款方放款'],
        ['RF-04', '用券互斥与跨档不累加硬锁', 'M01/M02/M03/M04/M05',
         '订单同时挂接多档满赠或叠加预售红包与隐藏神券致毛利破底',
         '阶梯满赠只享最高达标一档；M01预售红包(25元)与M05神券(50元)系统互斥二选一；M05限>=1099可用；M07限新客>=629触发',
         '促销引擎配置互斥组，券后实付自动重算所属满赠档位'],
        ['RF-05', '无门槛小额普发券熔断裁撤', 'M09',
         '双11历史套利率高达34%且净增量极低的普发无门槛立减券',
         '双12全盘裁撤M09整点30元无门槛券（直接省15,000元）；全盘总预算达65,000元上限即刻熔断停止发券',
         '中控与运营每2小时监控预算消耗率，>95%时自动收紧M05发放量'],
    ]
    write_table(wb, '防薅风控阈值与执行SOP',
                '双12大促防羊毛党风控硬阈值、扣回标准与系统执行SOP（INT12-07）',
                ['风控编号', '风控场景', '覆盖玩法', '触发条件', '硬性处置/扣回阈值', '系统落地与审计岗位'],
                s5, [10, 24, 18, 36, 48, 34])

    # Sheet 6: ROI测算与口径说明
    s6 = [
        ['无互动自然基线单量', f'{TOTAL_BASE_ORDERS} 单', f'自然基线GMV = {BASE_GMV:,.2f} 元', '附件01 Sheet2'],
        ['互动归因增量单量', f'{TOTAL_INC_ORDERS} 单', f'增量GMV = {INC_GMV:,.2f} 元（+57.83% vs基线）', '附件01/附件03'],
        ['双12大促预期总盘', f'{TOTAL_ORDERS} 单', f'大促总GMV = {TOT_GMV:,.2f} 元', '附件01合计'],
        ['增量商品净毛利（扣预算前）', f'{INC_PROD_PROFIT:,.2f} 元', 'SUM(SKU增量单量 × SKU基准净毛利额)', '附件01+INT12-02'],
        ['初设互动方案总投入', f'{INIT_TOTAL_BUDGET:,.2f} 元', f'超预算上限({BUDGET_CAP:,.0f}元)达 {INIT_TOTAL_BUDGET-BUDGET_CAP:,.2f} 元', '附件03初设汇总'],
        ['核定互动最终总预算', f'{OPT_TOTAL_BUDGET:,.2f} 元', f'占预算上限 {OPT_TOTAL_BUDGET/BUDGET_CAP*100:.2f}%，安全余量 {BUDGET_CAP-OPT_TOTAL_BUDGET:,.2f} 元', 'INT12-01'],
        ['全盘互动净收益（扣总预算后）', f'{NET_INC_PROFIT:,.2f} 元', f'增量商品净毛利 {INC_PROD_PROFIT:,.2f} - 核定互动总预算 {OPT_TOTAL_BUDGET:,.2f}', 'INT12-06'],
        ['互动GMV ROI', f'{GMV_ROI:.2f}x', f'增量GMV {INC_GMV:,.2f} ÷ 核定总预算 {OPT_TOTAL_BUDGET:,.2f}', 'INT12-06'],
        ['互动毛利ROI', f'{MARGIN_ROI:.2f}x', f'增量商品净毛利 {INC_PROD_PROFIT:,.2f} ÷ 核定总预算 {OPT_TOTAL_BUDGET:,.2f}', 'INT12-06'],
        ['全盘互动费用率', f'{PROMO_EXPENSE_RATE*100:.2f}%', f'核定总预算 {OPT_TOTAL_BUDGET:,.2f} ÷ 大促总GMV {TOT_GMV:,.2f}', 'INT12-06'],
        ['全盘综合净毛利率（含互动后）', f'{ALL_NET_MARGIN_RATE*100:.2f}%', f'全盘商品净毛利 {TOT_PROD_PROFIT:,.2f} - 预算 {OPT_TOTAL_BUDGET:,.2f} = {NET_ALL_PROFIT:,.2f} 元 ÷ {TOT_GMV:,.2f}', '全盘自洽校验'],
        ['边际净毛利公式口径', '分子÷双12大促直播价', '分子=直播价-主品BOM-主品履约-平台满减6%-基础扣点5%-赠品-券/红包/返现-免单摊销；硬底线>=18.0%', 'INT12-02'],
        ['业务边界与姊妹题切分', '棉朵BloomBaby双12高客单', '纯CNY，锚点2025-12-06，聚焦婴儿车/安全座椅/囤货箱大促阶梯互动与18%毛利穿底防护（区别于日常4h自播18000元福袋拉新CPF）', '全局边界'],
    ]
    write_table(wb, 'ROI测算与口径说明',
                '双12互动ROI核心测算表与全流程公式血缘说明',
                ['指标/口径项', '核定数值/结论', '计算明细与依据说明', '口径/数据来源'],
                s6, [26, 20, 68, 22])

    wb.save(os.path.join(DEL, '双12大促互动机制设计与边际毛利风控台账.xlsx'))


# ============================================================
# 9. 输出 stats.json
# ============================================================
def build_stats():
    mechs_stats = {}
    for m in MECHS:
        mechs_stats[m['mid']] = dict(
            name=m['name'],
            init_cost=mech_init_cost(m),
            opt_status=m['opt_status'],
            opt_cost=mech_opt_cost(m),
            saved=round(mech_init_cost(m) - mech_opt_cost(m), 2),
            inc_orders=m['inc_orders'],
            avg_inc_aov=m['avg_inc_aov'],
            inc_gmv=round(m['inc_orders'] * m['avg_inc_aov'], 2),
        )
    sku_stats = {}
    for r in SKU_RESULTS:
        sku_stats[r['sku']] = dict(
            name=r['name'],
            tier=r['tier'],
            daily_price=r['daily_price'],
            live_price=r['live_price'],
            price_drop=r['price_drop'],
            tot_qty=r['tot_qty'],
            base_qty=r['base_qty'],
            inc_qty=r['inc_qty'],
            presale_qty=r['presale_qty'],
            base_margin_amt=r['base_margin_amt'],
            base_margin_pct=round(r['base_margin_rate'] * 100, 2),
            init_gift_only_pct=round(r['init_gift_only_rate'] * 100, 2),
            init_main_amt=r['init_main_amt'],
            init_main_pct=round(r['init_main_rate'] * 100, 2),
            init_worst_amt=r['init_worst_amt'],
            init_worst_pct=round(r['init_worst_rate'] * 100, 2),
            opt_promo=r['opt_promo'],
            opt_amt=r['opt_amt'],
            opt_pct=round(r['opt_rate'] * 100, 2),
        )
    gifts_stats = {
        g['gid']: dict(
            name=g['name'],
            retail_val=g['retail_val'],
            solo_cost=gift_cost(g['gid'], '单独寄送'),
            bundle_cost=gift_cost(g['gid'], '随主品合包'),
            default_cost=gift_cost(g['gid']),
            stock=g['stock'],
        )
        for g in GIFTS
    }
    stats = dict(
        tid=TID,
        brand='棉朵BloomBaby',
        anchor_date=ANCHOR_DATE,
        promo_window=PROMO_WINDOW,
        currency='CNY',
        budget_cap=BUDGET_CAP,
        margin_floor_pct=round(MARGIN_FLOOR * 100, 1),
        platform_rates=dict(discount_pct=6.0, fee_pct=5.0, total_pct=11.0),
        m06_amort=dict(init=M06_INIT_AMORT, opt=M06_OPT_AMORT),
        orders=dict(base=TOTAL_BASE_ORDERS, inc=TOTAL_INC_ORDERS, total=TOTAL_ORDERS,
                    presale_all=TOTAL_PRESALE_ALL, presale_ge999=TOTAL_PRESALE_GE999),
        budget=dict(init_total=INIT_TOTAL_BUDGET, opt_total=OPT_TOTAL_BUDGET,
                    saved=round(INIT_TOTAL_BUDGET - OPT_TOTAL_BUDGET, 2),
                    cut_pct=round((INIT_TOTAL_BUDGET - OPT_TOTAL_BUDGET) / INIT_TOTAL_BUDGET * 100, 2),
                    cap_util_pct=round(OPT_TOTAL_BUDGET / BUDGET_CAP * 100, 2),
                    buffer=round(BUDGET_CAP - OPT_TOTAL_BUDGET, 2)),
        roi=dict(base_gmv=BASE_GMV, inc_gmv=INC_GMV, total_gmv=TOT_GMV,
                 inc_prod_profit=INC_PROD_PROFIT, total_prod_profit=TOT_PROD_PROFIT,
                 net_inc_profit=NET_INC_PROFIT, net_all_profit=NET_ALL_PROFIT,
                 all_net_margin_pct=round(ALL_NET_MARGIN_RATE * 100, 2),
                 gmv_roi=GMV_ROI, margin_roi=MARGIN_ROI,
                 promo_expense_pct=round(PROMO_EXPENSE_RATE * 100, 2)),
        mechs=mechs_stats,
        gifts=gifts_stats,
        skus=sku_stats,
        bb1000_tier2_fallback=dict(
            post_coupon_paid=1949.00,
            promo_cost=round(38.00 + 6.00 + 50.00 + 28.00, 2),
            margin_amt=round(539.11 - 122.00, 2),
            margin_pct=round((539.11 - 122.00) / 1999.00 * 100, 2),
        ),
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
    print('budget init=', INIT_TOTAL_BUDGET, 'opt=', OPT_TOTAL_BUDGET,
          'saved=', stats['budget']['saved'], 'util=', stats['budget']['cap_util_pct'], '%')
    print('inc_gmv=', INC_GMV, 'inc_prod_profit=', INC_PROD_PROFIT,
          'net_inc_profit=', NET_INC_PROFIT, 'gmv_roi=', GMV_ROI, 'margin_roi=', MARGIN_ROI)
    for r in SKU_RESULTS:
        print(r['sku'], 'base=', f"{r['base_margin_rate']*100:.2f}%",
              'init_main=', f"{r['init_main_rate']*100:.2f}%",
              'init_worst=', f"{r['init_worst_rate']*100:.2f}%",
              'opt=', f"{r['opt_rate']*100:.2f}%")


if __name__ == '__main__':
    main()
