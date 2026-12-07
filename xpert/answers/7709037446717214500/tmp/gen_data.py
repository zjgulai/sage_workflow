#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037446717214500 采集目标市场价格（P2 meta_hit=false）
# 场景：棉朵BloomBaby 北美多平台常规日销与隐性券后价采集标准化（2025-11-10基准窗口）
# 覆盖：8个棉朵BloomBaby核心对标SKU × 4个北美主流平台（Amazon US / Target / Walmart / TikTok Shop US），
# 40条纯USD原始采价明细。执行四层价格拆解（划线原价→公开售价→Coupon/S&S订阅折后价→未达免邮运费分摊）、
# 包装规格标准单位折算、三类异常脏数据剔除（断货畸高价/无购物车低销量跟卖/过期或货币规格错配）、
# 合法促销券保留判定、P25/P50/P75价格带聚合、我方偏离率及A/B/C置信度与定向补采任务单输出。
# 产出：attachments 5份 + deliverables 1份 + tmp/stats.json。
import json
import math
import os
import sys
from decimal import Decimal, ROUND_HALF_UP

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

TID = '7709037446717214500'
ANCHOR_DATE = '2025-11-10'
VALID_START_DATE = '2025-11-03'  # 距基准日2025-11-10 <= 7天（含）
MARKET_CALIBER = '北美常规日销基准窗口（2025-11-03~2025-11-10），纯USD价外税口径（不涉VAT剔除、不含黑五大促脉冲价）'


def d(x):
    return Decimal(str(x))


def r2(x):
    return float(d(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP))


def r4(x):
    return float(d(x).quantize(Decimal('0.0001'), rounding=ROUND_HALF_UP))


def percentile_inc(sorted_vals, p):
    """线性插值分位数（等价于 Excel PERCENTILE.INC 口径）。"""
    n = len(sorted_vals)
    if n == 0:
        return None
    if n == 1:
        return sorted_vals[0]
    idx = p * (n - 1)
    lo = int(math.floor(idx))
    hi = int(math.ceil(idx))
    frac = idx - lo
    return sorted_vals[lo] + frac * (sorted_vals[hi] - sorted_vals[lo])


# ============================================================
# 1. 附件01输入：我方 8 个核心对标 SKU 基准清单与标准规格
# ============================================================
SKUS = [
    dict(sku='NB-DB01', name='纸尿裤日用NB/M', cat1='消耗品', cat2='纸尿裤',
         us_spec='72片/包（美版双联家庭装，对应单包36片×2）', unit='片',
         our_qty=72, norm_base=1, unit_label='$/片', our_price=24.99,
         master_ref='SKU总表单包36片建议零售$9.90，美版主销双联72片装现价$24.99',
         note='重点对比60/72/84/96/120片箱装单价差异及S&S订阅折后价'),
    dict(sku='FW-80', name='婴儿湿巾80抽×6包', cat1='消耗品', cat2='湿巾',
         us_spec='480抽/箱（80抽×6包）', unit='抽',
         our_qty=480, norm_base=100, unit_label='$/100抽', our_price=18.99,
         master_ref='SKU总表单包80抽建议零售$4.90，美版主销6连包480抽现价$18.99',
         note='重点对比480/576/640/720抽装量并剔除新店低销量跟卖'),
    dict(sku='BF-150', name='防胀气奶瓶150ml', cat1='喂养', cat2='奶瓶',
         us_spec='1只装（150ml标准瓶）', unit='只',
         our_qty=1, norm_base=1, unit_label='$/只', our_price=8.90,
         master_ref='与SKU总表BF-150建议零售价$8.90完全一致',
         note='多平台多为2只/3只装，须按$/只折算并识别单只装运费抬升'),
    dict(sku='SC-250', name='吸管杯250ml', cat1='喂养', cat2='学饮杯',
         us_spec='1只装（250ml重力球款）', unit='只',
         our_qty=1, norm_base=1, unit_label='$/只', our_price=12.90,
         master_ref='与SKU总表SC-250建议零售价$12.90完全一致',
         note='区分1只装与2只装；排查Target过期快照与Amazon断货高价'),
    dict(sku='FM-02', name='辅食料理机', cat1='喂养', cat2='辅食电器',
         us_spec='1套（主机+蒸煮搅拌杯整机）', unit='套',
         our_qty=1, norm_base=1, unit_label='$/套', our_price=69.00,
         master_ref='与SKU总表FM-02建议零售价$69.00完全一致',
         note='高客单整机均达免邮门槛；严防把单搅拌杯配件错采为整机'),
    dict(sku='BS-300', name='二类婴儿洗发沐浴300ml', cat1='洗护', cat2='洗护',
         us_spec='300ml/瓶', unit='ml',
         our_qty=300, norm_base=100, unit_label='$/100ml', our_price=8.90,
         master_ref='与SKU总表BS-300建议零售价$8.90完全一致',
         note='250/300/500/800ml多容量并存；识别小瓶运费放大与跟卖噪声'),
    dict(sku='CM-50', name='护臀膏50ml', cat1='洗护', cat2='护肤',
         us_spec='50ml/支', unit='ml',
         our_qty=50, norm_base=100, unit_label='$/100ml', our_price=7.90,
         master_ref='与SKU总表CM-50建议零售价$7.90完全一致',
         note='规格50/75/100ml换算$/100ml；严查CAD货币错配与过期样本'),
    dict(sku='TK-100', name='早教积木100pcs', cat1='玩具', cat2='益智玩具',
         us_spec='100粒/盒（100pcs标准组）', unit='粒',
         our_qty=100, norm_base=100, unit_label='$/100粒', our_price=24.90,
         master_ref='与SKU总表TK-100建议零售价$24.90完全一致',
         note='竞品80/100/120/150粒不等，统一折算$/100粒验证四平台覆盖'),
]
SKU_MAP = {s['sku']: s for s in SKUS}
SKU_IDS = [s['sku'] for s in SKUS]

# ============================================================
# 2. 附件03输入（Sheet1）：四平台免邮门槛与标准运费规则
# ============================================================
PLATFORM_SHIP = {
    'Amazon US': dict(threshold=35.00, ship_fee=6.99,
                      note='普通非Prime消费者单件结算基准，商品券后净价<$35加收$6.99'),
    'Target': dict(threshold=35.00, ship_fee=5.99,
                   note='非Circle 360常规访客单件寄递基准，商品净价<$35加收$5.99'),
    'Walmart': dict(threshold=35.00, ship_fee=6.99,
                    note='非Walmart+常规访客单件结算基准，商品净价<$35加收$6.99'),
    'TikTok Shop US': dict(threshold=30.00, ship_fee=4.99,
                           note='平台常规包邮门槛$30.00，未达门槛标准运费$4.99'),
}
PLATFORMS = list(PLATFORM_SHIP.keys())

# ============================================================
# 3. 附件02 + 附件03(Sheet2) + 附件04 原始输入明细（共40条 P-01~P-40）
#    所有计算字段（券后价/订阅价/运费/真实到手总价/单位价/清洗结论）均由脚本复算！
# ============================================================
SAMPLES = [
    # ---------- NB-DB01 纸尿裤日用NB/M (6条: 5有效, 1剔除a断货畸高) ----------
    dict(sid='P-01', sku='NB-DB01', plat='Amazon US', brand='PureNest',
         title='PureNest Ultra-Soft Diapers Size NB 84 Count', link='AMZ-B09NB84',
         ts='2025-11-08 14:20', curr='USD', pack_qty=84, unit='片',
         list_p=34.99, sale_p=29.99, c_type='直减金额', c_amt=3.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.15, stock='有货', avail_qty=185, buybox='是',
         seller='品牌旗舰FBA', sales30=420, spec_chk='匹配', page_note='页面勾选$3 Clip Coupon + S&S 15%'),
    dict(sid='P-02', sku='NB-DB01', plat='Amazon US', brand='LittleCloud',
         title='LittleCloud Breathable Diapers Size M 120 Count Box', link='AMZ-B09M120',
         ts='2025-11-09 10:05', curr='USD', pack_qty=120, unit='片',
         list_p=44.99, sale_p=39.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.10, stock='有货', avail_qty=310, buybox='是',
         seller='平台自营', sales30=680, spec_chk='匹配', page_note='箱装大包装支持S&S 10%，且折后仍达$35免邮'),
    dict(sid='P-03', sku='NB-DB01', plat='Target', brand='TenderCare',
         title='TenderCare Gentle Diapers Newborn 60ct Pack', link='TGT-882104',
         ts='2025-11-09 16:40', curr='USD', pack_qty=60, unit='片',
         list_p=24.99, sale_p=21.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.05, stock='有货', avail_qty=96, buybox='是',
         seller='平台自营', sales30=210, spec_chk='匹配', page_note='Target定期购享5%折扣，单包未达免邮'),
    dict(sid='P-04', sku='NB-DB01', plat='Walmart', brand='SunnyBabe',
         title='SunnyBabe Daily Comfort Diapers Size M 96ct', link='WMT-554021',
         ts='2025-11-10 09:15', curr='USD', pack_qty=96, unit='片',
         list_p=32.99, sale_p=28.99, c_type='直减金额', c_amt=2.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=140, buybox='是',
         seller='平台自营', sales30=315, spec_chk='匹配', page_note='Walmart商品页带$2立减券，无订阅折扣'),
    dict(sid='P-05', sku='NB-DB01', plat='TikTok Shop US', brand='HappyCub',
         title='HappyCub CloudFit Baby Diapers NB 72pcs', link='TTS-701198',
         ts='2025-11-10 11:30', curr='USD', pack_qty=72, unit='片',
         list_p=26.99, sale_p=22.99, c_type='直减金额', c_amt=3.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=230, buybox='是',
         seller='品牌旗舰', sales30=190, spec_chk='匹配', page_note='TikTok达人短视频隐性直减券$3.00'),
    dict(sid='P-06', sku='NB-DB01', plat='Amazon US', brand='PureNest',
         title='PureNest Ultra-Soft Diapers Size M 72 Count', link='AMZ-B09M72X',
         ts='2025-11-09 18:10', curr='USD', pack_qty=72, unit='片',
         list_p=59.99, sale_p=54.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='断货缺货', avail_qty=0, buybox='否',
         seller='第三方FBA', sales30=18, spec_chk='匹配', page_note='库存为0且挂出$54.99防拍畸高锚定价'),

    # ---------- FW-80 婴儿湿巾80抽×6包 (5条: 4有效, 1剔除b无BuyBox新店低销量低价跟卖) ----------
    dict(sid='P-07', sku='FW-80', plat='Amazon US', brand='PureNest',
         title='PureNest Fragrance-Free Baby Wipes 72ct x 8 Packs (576ct)', link='AMZ-B08WP576',
         ts='2025-11-08 11:20', curr='USD', pack_qty=576, unit='抽',
         list_p=24.99, sale_p=21.99, c_type='百分比券', c_amt=0.00, c_pct=0.10,
         ss_flag='是', ss_pct=0.15, stock='有货', avail_qty=410, buybox='是',
         seller='品牌旗舰FBA', sales30=540, spec_chk='匹配', page_note='页面10% Coupon叠加S&S 15%合法大额优惠'),
    dict(sid='P-08', sku='FW-80', plat='Amazon US', brand='GentleSprout',
         title='GentleSprout Plant-Based Baby Wipes 80ct x 9 (720ct)', link='AMZ-B08WP720',
         ts='2025-11-10 08:45', curr='USD', pack_qty=720, unit='抽',
         list_p=27.99, sale_p=24.99, c_type='直减金额', c_amt=2.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.10, stock='有货', avail_qty=280, buybox='是',
         seller='平台自营', sales30=390, spec_chk='匹配', page_note='720抽家庭箱装，页面$2券+S&S 10%'),
    dict(sid='P-09', sku='FW-80', plat='Target', brand='TenderCare',
         title='TenderCare Sensitive Baby Wipes 80ct x 6 (480ct)', link='TGT-882480',
         ts='2025-11-09 15:10', curr='USD', pack_qty=480, unit='抽',
         list_p=19.99, sale_p=17.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.05, stock='有货', avail_qty=130, buybox='是',
         seller='平台自营', sales30=245, spec_chk='匹配', page_note='Target自营同规格480抽，订阅享5%'),
    dict(sid='P-10', sku='FW-80', plat='Walmart', brand='CozyTot',
         title='CozyTot Soft Baby Wipes Flip-Top 80ct x 8 (640ct)', link='WMT-554640',
         ts='2025-11-07 13:50', curr='USD', pack_qty=640, unit='抽',
         list_p=21.99, sale_p=19.99, c_type='直减金额', c_amt=1.50, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=195, buybox='是',
         seller='平台自营', sales30=310, spec_chk='匹配', page_note='640抽页面立减$1.50，常规在售'),
    dict(sid='P-11', sku='FW-80', plat='TikTok Shop US', brand='KiddoJoy',
         title='KiddoJoy Baby Wipes 80ct x 6 Packs (480ct)', link='TTS-701480',
         ts='2025-11-10 10:00', curr='USD', pack_qty=480, unit='抽',
         list_p=18.99, sale_p=7.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=8, buybox='否',
         seller='第三方新店跟卖', sales30=4, spec_chk='匹配', page_note='无BuyBox新店低价跟卖，近30天仅售4件'),

    # ---------- BF-150 防胀气奶瓶150ml (5条: 4有效, 1剔除c规格错配) ----------
    dict(sid='P-12', sku='BF-150', plat='Amazon US', brand='SunnyBabe',
         title='SunnyBabe Anti-Colic Baby Bottle 5oz/150ml 2-Pack', link='AMZ-B07BF2P',
         ts='2025-11-09 12:15', curr='USD', pack_qty=2, unit='只',
         list_p=21.99, sale_p=18.99, c_type='百分比券', c_amt=0.00, c_pct=0.10,
         ss_flag='是', ss_pct=0.05, stock='有货', avail_qty=260, buybox='是',
         seller='品牌旗舰FBA', sales30=340, spec_chk='匹配', page_note='2只装带10% Coupon+S&S 5%'),
    dict(sid='P-13', sku='BF-150', plat='Amazon US', brand='LittleCloud',
         title='LittleCloud VentFlow Bottle 150ml 3-Pack', link='AMZ-B07BF3P',
         ts='2025-11-08 17:40', curr='USD', pack_qty=3, unit='只',
         list_p=29.99, sale_p=26.99, c_type='直减金额', c_amt=2.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.10, stock='有货', avail_qty=190, buybox='是',
         seller='品牌旗舰FBA', sales30=410, spec_chk='匹配', page_note='3只装带$2券+S&S 10%，有效摊薄运费'),
    dict(sid='P-14', sku='BF-150', plat='Target', brand='TenderCare',
         title='TenderCare Anti-Colic Newborn Bottle 150ml Single', link='TGT-882150',
         ts='2025-11-10 09:50', curr='USD', pack_qty=1, unit='只',
         list_p=11.99, sale_p=9.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.05, stock='有货', avail_qty=88, buybox='是',
         seller='平台自营', sales30=165, spec_chk='匹配', page_note='单只装<$35门槛加$5.99运费后单价显著抬升'),
    dict(sid='P-15', sku='BF-150', plat='Walmart', brand='MeadowBaby',
         title='MeadowBaby Glass-Feel Anti-Colic Bottle 150ml 2ct', link='WMT-554150',
         ts='2025-11-06 14:30', curr='USD', pack_qty=2, unit='只',
         list_p=19.99, sale_p=17.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=115, buybox='是',
         seller='平台自营', sales30=195, spec_chk='匹配', page_note='2只装无券常态价'),
    dict(sid='P-16', sku='BF-150', plat='Amazon US', brand='BioBabe',
         title='BioBabe Silicone Bottle Brush & Nipple Cleaner Set', link='AMZ-B07BRSH',
         ts='2025-11-09 19:00', curr='USD', pack_qty=1, unit='只',
         list_p=9.99, sale_p=8.49, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=120, buybox='是',
         seller='第三方FBA', sales30=90, spec_chk='错配-非主体配件', page_note='实为奶瓶硅胶刷清洗配件，非150ml奶瓶主体'),

    # ---------- SC-250 吸管杯250ml (5条: 3有效, 2剔除[1过期+1断货高价] -> 置信度B级) ----------
    dict(sid='P-17', sku='SC-250', plat='Amazon US', brand='HappyCub',
         title='HappyCub Weighted Straw Cup 250ml Single', link='AMZ-B06SC01',
         ts='2025-11-07 10:25', curr='USD', pack_qty=1, unit='只',
         list_p=15.99, sale_p=13.99, c_type='直减金额', c_amt=1.50, c_pct=0.00,
         ss_flag='是', ss_pct=0.05, stock='有货', avail_qty=210, buybox='是',
         seller='品牌旗舰FBA', sales30=275, spec_chk='匹配', page_note='单只装含$1.50券+S&S 5%，需承担$6.99运费'),
    dict(sid='P-18', sku='SC-250', plat='Walmart', brand='CozyTot',
         title='CozyTot Spill-Proof Straw Cup 250ml 2-Pack', link='WMT-554250',
         ts='2025-11-09 13:15', curr='USD', pack_qty=2, unit='只',
         list_p=24.99, sale_p=21.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=145, buybox='是',
         seller='平台自营', sales30=220, spec_chk='匹配', page_note='2只装常态价，折合单只摊薄运费'),
    dict(sid='P-19', sku='SC-250', plat='TikTok Shop US', brand='KiddoJoy',
         title='KiddoJoy Toddler Straw Training Cup 250ml', link='TTS-701250',
         ts='2025-11-10 15:40', curr='USD', pack_qty=1, unit='只',
         list_p=14.99, sale_p=11.99, c_type='直减金额', c_amt=1.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=170, buybox='是',
         seller='品牌旗舰', sales30=155, spec_chk='匹配', page_note='TikTok店铺$1隐性满减券'),
    dict(sid='P-20', sku='SC-250', plat='Target', brand='SunnyBabe',
         title='SunnyBabe Easy-Grip Straw Cup 250ml', link='TGT-882250',
         ts='2025-10-28 11:10', curr='USD', pack_qty=1, unit='只',
         list_p=14.99, sale_p=12.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=75, buybox='是',
         seller='平台自营', sales30=110, spec_chk='匹配', page_note='采价日期2025-10-28距基准日已13天(>7天窗口)'),
    dict(sid='P-21', sku='SC-250', plat='Amazon US', brand='PureNest',
         title='PureNest Silicone Straw Cup 250ml', link='AMZ-B06SC99',
         ts='2025-11-09 20:05', curr='USD', pack_qty=1, unit='只',
         list_p=39.99, sale_p=38.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='断货缺货', avail_qty=0, buybox='否',
         seller='第三方FBA', sales30=12, spec_chk='匹配', page_note='断货缺货但挂出$38.99畸高锚定价'),

    # ---------- FM-02 辅食料理机 (6条: 5有效全免邮, 1剔除c规格错配) ----------
    dict(sid='P-22', sku='FM-02', plat='Amazon US', brand='GentleSprout',
         title='GentleSprout 4-in-1 Baby Food Maker Steamer & Blender', link='AMZ-B05FM01',
         ts='2025-11-09 09:30', curr='USD', pack_qty=1, unit='套',
         list_p=89.99, sale_p=69.99, c_type='直减金额', c_amt=8.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=160, buybox='是',
         seller='品牌旗舰FBA', sales30=290, spec_chk='匹配', page_note='页面$8.00 Clip Coupon，净价$61.99达$35免邮'),
    dict(sid='P-23', sku='FM-02', plat='Target', brand='MeadowBaby',
         title='MeadowBaby Smart Baby Food Processor Set', link='TGT-882901',
         ts='2025-11-08 16:20', curr='USD', pack_qty=1, unit='套',
         list_p=84.99, sale_p=72.99, c_type='百分比券', c_amt=0.00, c_pct=0.05,
         ss_flag='是', ss_pct=0.05, stock='有货', avail_qty=84, buybox='是',
         seller='平台自营', sales30=140, spec_chk='匹配', page_note='Circle 5%券+5%订阅，净价$65.87免邮'),
    dict(sid='P-24', sku='FM-02', plat='Walmart', brand='TenderCare',
         title='TenderCare Glass Bowl Baby Food Maker 1 Set', link='WMT-554901',
         ts='2025-11-09 14:45', curr='USD', pack_qty=1, unit='套',
         list_p=79.99, sale_p=64.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=112, buybox='是',
         seller='平台自营', sales30=185, spec_chk='匹配', page_note='常态直降$64.99免邮'),
    dict(sid='P-25', sku='FM-02', plat='TikTok Shop US', brand='HappyCub',
         title='HappyCub Compact Baby Food Steamer Blender', link='TTS-701901',
         ts='2025-11-10 12:10', curr='USD', pack_qty=1, unit='套',
         list_p=74.99, sale_p=59.99, c_type='直减金额', c_amt=5.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=95, buybox='是',
         seller='品牌旗舰', sales30=130, spec_chk='匹配', page_note='达人券$5.00后$54.99仍超$30门槛免邮'),
    dict(sid='P-26', sku='FM-02', plat='Amazon US', brand='PureNest',
         title='PureNest Pro Steam & Blend Baby Food Maker', link='AMZ-B05FM02',
         ts='2025-11-10 14:55', curr='USD', pack_qty=1, unit='套',
         list_p=94.99, sale_p=74.99, c_type='直减金额', c_amt=5.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=125, buybox='是',
         seller='平台自营', sales30=210, spec_chk='匹配', page_note='中高端定位券后$69.99免邮'),
    dict(sid='P-27', sku='FM-02', plat='Walmart', brand='BioBabe',
         title='BioBabe Replacement Mixing Bowl & Blade for Food Maker', link='WMT-554999',
         ts='2025-11-08 18:30', curr='USD', pack_qty=1, unit='套',
         list_p=24.99, sale_p=19.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=65, buybox='是',
         seller='第三方FBA', sales30=48, spec_chk='错配-非主体配件', page_note='实为辅食机备用刀头搅拌杯配件，非整机'),

    # ---------- BS-300 二类婴儿洗发沐浴300ml (5条: 4有效但离散度>30% -> 置信度B级, 1剔除b) ----------
    dict(sid='P-28', sku='BS-300', plat='Amazon US', brand='PureNest',
         title='PureNest Tear-Free Baby Wash & Shampoo 500ml', link='AMZ-B04BS500',
         ts='2025-11-08 13:10', curr='USD', pack_qty=500, unit='ml',
         list_p=14.99, sale_p=12.99, c_type='百分比券', c_amt=0.00, c_pct=0.15,
         ss_flag='是', ss_pct=0.15, stock='有货', avail_qty=320, buybox='是',
         seller='品牌旗舰FBA', sales30=260, spec_chk='匹配', page_note='15%Coupon+15%S&S合法大额促销券保留样本'),
    dict(sid='P-29', sku='BS-300', plat='Amazon US', brand='LittleCloud',
         title='LittleCloud Organic Baby Shampoo & Body Wash 400ml x 2 (800ml)', link='AMZ-B04BS800',
         ts='2025-11-09 11:45', curr='USD', pack_qty=800, unit='ml',
         list_p=24.99, sale_p=21.99, c_type='直减金额', c_amt=2.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.10, stock='有货', avail_qty=240, buybox='是',
         seller='平台自营', sales30=310, spec_chk='匹配', page_note='800ml双瓶家庭装摊薄单次运费'),
    dict(sid='P-30', sku='BS-300', plat='Target', brand='TenderCare',
         title='TenderCare Gentle Wash & Shampoo 250ml', link='TGT-882251',
         ts='2025-11-10 10:20', curr='USD', pack_qty=250, unit='ml',
         list_p=9.99, sale_p=8.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.05, stock='有货', avail_qty=110, buybox='是',
         seller='平台自营', sales30=175, spec_chk='匹配', page_note='250ml小瓶单买叠加$5.99运费拉高$/100ml'),
    dict(sid='P-31', sku='BS-300', plat='Walmart', brand='SunnyBabe',
         title='SunnyBabe Mild Baby Wash 300ml', link='WMT-554300',
         ts='2025-11-09 17:05', curr='USD', pack_qty=300, unit='ml',
         list_p=10.99, sale_p=9.49, c_type='直减金额', c_amt=1.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=135, buybox='是',
         seller='平台自营', sales30=190, spec_chk='匹配', page_note='300ml单瓶叠加$6.99运费后$/100ml偏高'),
    dict(sid='P-32', sku='BS-300', plat='Amazon US', brand='MeadowBaby',
         title='MeadowBaby Calming Baby Wash 300ml', link='AMZ-B04BS300X',
         ts='2025-11-10 16:00', curr='USD', pack_qty=300, unit='ml',
         list_p=9.99, sale_p=3.49, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=6, buybox='否',
         seller='第三方新店跟卖', sales30=3, spec_chk='匹配', page_note='无BuyBox新店低价跟卖，近30天销量仅3件'),

    # ---------- CM-50 护臀膏50ml (4条: 2有效, 2剔除[1货币CAD+1过期] -> 置信度C级+强制补采) ----------
    dict(sid='P-33', sku='CM-50', plat='Amazon US', brand='PureNest',
         title='PureNest Zinc Oxide Diaper Rash Cream 100ml', link='AMZ-B03CM100',
         ts='2025-11-08 15:30', curr='USD', pack_qty=100, unit='ml',
         list_p=13.99, sale_p=11.99, c_type='直减金额', c_amt=1.50, c_pct=0.00,
         ss_flag='是', ss_pct=0.15, stock='有货', avail_qty=280, buybox='是',
         seller='品牌旗舰FBA', sales30=360, spec_chk='匹配', page_note='100ml装含$1.50券+S&S 15%合法大额折扣保留'),
    dict(sid='P-34', sku='CM-50', plat='Walmart', brand='TenderCare',
         title='TenderCare Soothing Diaper Cream 75ml', link='WMT-554075',
         ts='2025-11-09 12:40', curr='USD', pack_qty=75, unit='ml',
         list_p=9.99, sale_p=8.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=140, buybox='是',
         seller='平台自营', sales30=205, spec_chk='匹配', page_note='75ml单支叠加$6.99运费'),
    dict(sid='P-35', sku='CM-50', plat='Amazon US', brand='GentleSprout',
         title='GentleSprout Natural Diaper Balm 50ml', link='AMZ-CA-CM50',
         ts='2025-11-09 19:20', curr='CAD', pack_qty=50, unit='ml',
         list_p=11.99, sale_p=10.49, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=95, buybox='是',
         seller='平台自营', sales30=88, spec_chk='匹配', page_note='爬虫误抓加拿大站页面，标价币种为CAD非USD'),
    dict(sid='P-36', sku='CM-50', plat='Target', brand='CozyTot',
         title='CozyTot Daily Barrier Diaper Cream 100ml', link='TGT-882050',
         ts='2025-10-25 10:15', curr='USD', pack_qty=100, unit='ml',
         list_p=12.99, sale_p=10.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=110, buybox='是',
         seller='平台自营', sales30=150, spec_chk='匹配', page_note='采价日期2025-10-25距基准日16天，属过期快照'),

    # ---------- TK-100 早教积木100pcs (4条: 4有效全平台覆盖 -> 置信度A级) ----------
    dict(sid='P-37', sku='TK-100', plat='Amazon US', brand='KiddoJoy',
         title='KiddoJoy Soft Building Blocks 120pcs Toddler Set', link='AMZ-B02TK120',
         ts='2025-11-09 10:50', curr='USD', pack_qty=120, unit='粒',
         list_p=32.99, sale_p=27.99, c_type='直减金额', c_amt=3.00, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=175, buybox='是',
         seller='品牌旗舰FBA', sales30=240, spec_chk='匹配', page_note='120粒大盒含$3.00 Coupon'),
    dict(sid='P-38', sku='TK-100', plat='Target', brand='MeadowBaby',
         title='MeadowBaby Sensory Stacking Blocks 80pcs', link='TGT-882080',
         ts='2025-11-08 17:15', curr='USD', pack_qty=80, unit='粒',
         list_p=23.99, sale_p=19.99, c_type='无', c_amt=0.00, c_pct=0.00,
         ss_flag='是', ss_pct=0.05, stock='有货', avail_qty=92, buybox='是',
         seller='平台自营', sales30=135, spec_chk='匹配', page_note='80粒盒装享5%订阅折扣'),
    dict(sid='P-39', sku='TK-100', plat='Walmart', brand='SunnyBabe',
         title='SunnyBabe Early Learning Blocks 150pcs Tub', link='WMT-554151',
         ts='2025-11-10 08:30', curr='USD', pack_qty=150, unit='粒',
         list_p=39.99, sale_p=36.99, c_type='直减金额', c_amt=1.50, c_pct=0.00,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=120, buybox='是',
         seller='平台自营', sales30=180, spec_chk='匹配', page_note='150粒桶装券后$35.49达$35免邮门槛'),
    dict(sid='P-40', sku='TK-100', plat='TikTok Shop US', brand='HappyCub',
         title='HappyCub Montessori Soft Blocks 100pcs', link='TTS-701100',
         ts='2025-11-10 13:20', curr='USD', pack_qty=100, unit='粒',
         list_p=27.99, sale_p=21.99, c_type='百分比券', c_amt=0.00, c_pct=0.10,
         ss_flag='否', ss_pct=0.00, stock='有货', avail_qty=160, buybox='是',
         seller='品牌旗舰', sales30=205, spec_chk='匹配', page_note='100粒标准盒带达人10%隐性券'),
]

# ============================================================
# 4. 四层价格拆解 + 单位折算 + 异常清洗计算引擎
# ============================================================
def compute_sample_layers(s):
    sku_info = SKU_MAP[s['sku']]
    norm_base = sku_info['norm_base']
    our_qty = sku_info['our_qty']
    ship_cfg = PLATFORM_SHIP[s['plat']]

    # 第一层/第二层
    list_p = r2(s['list_p'])
    sale_p = r2(s['sale_p'])

    # 第三层：先扣减隐性Coupon（直减金额或百分比），再乘(1 - 订阅折扣率)
    if s['c_type'] == '直减金额':
        p_coupon = r2(d(sale_p) - d(s['c_amt']))
    elif s['c_type'] == '百分比券':
        p_coupon = r2(d(sale_p) * (Decimal('1') - d(s['c_pct'])))
    else:
        p_coupon = sale_p
    p_net_item = r2(d(p_coupon) * (Decimal('1') - d(s['ss_pct'])))

    # 第四层：以第三层净商品价对比平台免邮门槛，未达门槛加标准运费
    free_ship = p_net_item >= ship_cfg['threshold']
    ship_fee = 0.00 if free_ship else ship_cfg['ship_fee']
    landed_total = r2(d(p_net_item) + d(ship_fee))

    # 隐性优惠让利与标准单位价折算
    hidden_save = r2(d(sale_p) - d(p_net_item))
    hidden_disc_pct = r4(d(hidden_save) / d(sale_p)) if sale_p > 0 else 0.0
    surface_unit_p = r4(d(sale_p) / d(s['pack_qty']) * d(norm_base))
    landed_unit_p = r4(d(landed_total) / d(s['pack_qty']) * d(norm_base))
    net_item_unit_p = r4(d(p_net_item) / d(s['pack_qty']) * d(norm_base))
    equiv_our_pack_p = r2(d(landed_total) * (d(our_qty) / d(s['pack_qty'])))

    return dict(
        list_p=list_p,
        sale_p=sale_p,
        p_coupon=p_coupon,
        p_net_item=p_net_item,
        free_ship='是' if free_ship else '否',
        ship_fee=ship_fee,
        landed_total=landed_total,
        hidden_save=hidden_save,
        hidden_disc_pct=hidden_disc_pct,
        surface_unit_p=surface_unit_p,
        net_item_unit_p=net_item_unit_p,
        landed_unit_p=landed_unit_p,
        equiv_our_pack_p=equiv_our_pack_p,
        has_coupon=(s['c_type'] != '无'),
        has_ss=(s['ss_flag'] == '是'),
        has_hidden=(s['c_type'] != '无' or s['ss_flag'] == '是'),
    )


# 先预计算各条样本的基础物理量，再执行依赖同SKU正常基准的异常识别规则 (a)(b)(c)
BASE_CALC = {s['sid']: compute_sample_layers(s) for s in SAMPLES}

# 对每个SKU建立「有货+有BuyBox+时间有效+USD+规格匹配」常规基准池（用于校验规则a断货高价倍数与规则b低价偏离度）
CLEAN_REFS = {}
for sku in SKU_IDS:
    refs = []
    for s in SAMPLES:
        if s['sku'] != sku:
            continue
        dt_str = s['ts'][:10]
        if (s['stock'] == '有货' and s['buybox'] == '是'
                and VALID_START_DATE <= dt_str <= ANCHOR_DATE
                and s['curr'] == 'USD' and s['spec_chk'] == '匹配'):
            refs.append(BASE_CALC[s['sid']]['surface_unit_p'])
    refs.sort()
    CLEAN_REFS[sku] = percentile_inc(refs, 0.50) if refs else 0.0


def audit_sample(s):
    calc = BASE_CALC[s['sid']]
    dt_str = s['ts'][:10]
    ref_med = CLEAN_REFS[s['sku']]
    reasons = []
    excl_code = None

    # 规则(c) 过期快照 / 货币错配 / 规格错配
    if not (VALID_START_DATE <= dt_str <= ANCHOR_DATE):
        reasons.append(f"过期快照(采价日期{dt_str}<{VALID_START_DATE}，超7天)")
        excl_code = 'PRC-02(c)过期快照'
    if s['curr'] != 'USD':
        reasons.append(f"货币错配(页面币种={s['curr']}≠USD)")
        excl_code = excl_code or 'PRC-02(c)货币错配'
    if s['spec_chk'] != '匹配':
        reasons.append(f"规格错配({s['spec_chk']})")
        excl_code = excl_code or 'PRC-02(c)规格错配'

    # 规则(a) 断货缺货且挂出畸高锚定价（表面单位价 >= 1.50×常规中位）
    if s['stock'] == '断货缺货' and ref_med > 0 and calc['surface_unit_p'] >= ref_med * 1.50:
        ratio = calc['surface_unit_p'] / ref_med
        reasons.append(f"断货缺货(库存=0)且挂出畸高价(表面单位价为常规中位{ratio:.2f}倍≥1.50倍)")
        excl_code = excl_code or 'PRC-02(a)断货畸高价'

    # 规则(b) 无购物车 + 第三方新店跟卖 + 近30天销量<10 + 表面单位价 < 0.65×常规中位
    if (s['buybox'] == '否' and s['seller'] == '第三方新店跟卖'
            and s['sales30'] < 10 and ref_med > 0 and calc['surface_unit_p'] < ref_med * 0.65):
        ratio = calc['surface_unit_p'] / ref_med
        reasons.append(f"无购物车+新店跟卖+近30天销量{s['sales30']}<10且低价({ratio:.2f}倍<0.65倍)")
        excl_code = excl_code or 'PRC-02(b)无购物车低销量跟卖'

    if excl_code:
        status = '异常剔除'
        retain_tag = excl_code
    else:
        status = '有效保留'
        if calc['hidden_disc_pct'] >= 0.15:
            retain_tag = 'PRC-02保留-大额合法促销/订阅券'
            reasons.append(f"综合隐性让利{calc['hidden_disc_pct']*100:.1f}%≥15%，但有货/有BuyBox/30天销量{s['sales30']}≥10，予以保留")
        elif calc['has_hidden']:
            retain_tag = '有效保留-含常规券/订阅'
            reasons.append('通过时间/币种/规格/库存/销量全项核验')
        else:
            retain_tag = '有效保留-纯公开价'
            reasons.append('通过全项核验(无Coupon/无订阅)')

    return dict(
        **calc,
        ref_surface_med=r4(ref_med),
        status=status,
        retain_tag=retain_tag,
        is_promo_retained=(status == '有效保留' and calc['hidden_disc_pct'] >= 0.15),
        audit_note='；'.join(reasons),
    )


AUDITED = {s['sid']: audit_sample(s) for s in SAMPLES}

# ============================================================
# 5. SKU 级聚合：P25/P50/P75、渗透率、偏离率、置信度 A/B/C 与补采触发
# ============================================================
def summarize_sku(sku_info):
    sku = sku_info['sku']
    rows = [s for s in SAMPLES if s['sku'] == sku]
    valid_pairs = [(s, AUDITED[s['sid']]) for s in rows if AUDITED[s['sid']]['status'] == '有效保留']
    excl_pairs = [(s, AUDITED[s['sid']]) for s in rows if AUDITED[s['sid']]['status'] == '异常剔除']

    n_raw = len(rows)
    n_valid = len(valid_pairs)
    n_excl = len(excl_pairs)
    plats_covered = sorted({s['plat'] for s, _ in valid_pairs}, key=lambda p: PLATFORMS.index(p))
    plats_missing = [p for p in PLATFORMS if p not in plats_covered]
    n_plat = len(plats_covered)

    unit_vals = sorted(a['landed_unit_p'] for _, a in valid_pairs)
    net_unit_vals = sorted(a['net_item_unit_p'] for _, a in valid_pairs)
    surf_unit_vals = sorted(a['surface_unit_p'] for _, a in valid_pairs)

    p25_u = r4(percentile_inc(unit_vals, 0.25))
    p50_u = r4(percentile_inc(unit_vals, 0.50))
    p75_u = r4(percentile_inc(unit_vals, 0.75))
    net_p50_u = r4(percentile_inc(net_unit_vals, 0.50))
    surf_p50_u = r4(percentile_inc(surf_unit_vals, 0.50))

    scale = d(sku_info['our_qty']) / d(sku_info['norm_base'])
    p25_pack = r2(d(p25_u) * scale)
    p50_pack = r2(d(p50_u) * scale)
    p75_pack = r2(d(p75_u) * scale)

    cv_iqr = r4((d(p75_u) - d(p25_u)) / d(p50_u)) if p50_u > 0 else 0.0
    hidden_cnt = sum(1 for _, a in valid_pairs if a['has_hidden'])
    coupon_cnt = sum(1 for _, a in valid_pairs if a['has_coupon'])
    ss_cnt = sum(1 for _, a in valid_pairs if a['has_ss'])
    ship_cnt = sum(1 for _, a in valid_pairs if a['free_ship'] == '否')

    hidden_pen = r4(d(hidden_cnt) / d(n_valid)) if n_valid else 0.0
    ship_trig = r4(d(ship_cnt) / d(n_valid)) if n_valid else 0.0

    our_unit_p = r4(d(sku_info['our_price']) / d(sku_info['our_qty']) * d(sku_info['norm_base']))
    dev_vs_p50 = r4((d(our_unit_p) - d(p50_u)) / d(p50_u)) if p50_u > 0 else 0.0
    dev_vs_net_p50 = r4((d(our_unit_p) - d(net_p50_u)) / d(net_p50_u)) if net_p50_u > 0 else 0.0

    # 我方若计入Amazon标准$6.99运费后的同口径单位价（用于小件运费效应辅助对照）
    our_ship_add = PLATFORM_SHIP['Amazon US']['ship_fee'] if sku_info['our_price'] < 35.0 else 0.0
    our_landed_if_amz = r2(d(sku_info['our_price']) + d(our_ship_add))
    our_landed_unit_if_amz = r4(d(our_landed_if_amz) / d(sku_info['our_qty']) * d(sku_info['norm_base']))

    if our_unit_p > p75_u:
        band_pos = '高于P75上限(溢价预警)'
    elif our_unit_p < p25_u:
        band_pos = '低于P25下限(标价占优/单件含运提示)'
    else:
        band_pos = '处于P25-P75主流带内'

    # PRC-07 置信度评级
    if n_valid >= 4 and n_plat >= 3 and cv_iqr <= 0.30:
        conf = 'A'
        conf_reason = f'有效样本{n_valid}≥4、覆盖{n_plat}≥3平台、离散度{cv_iqr*100:.1f}%≤30%'
        repl_need = '否'
        repl_target = 0
        repl_action = '无需补采，可直接作为黑五前调价锚定基准'
    elif n_valid >= 3 and n_plat >= 2 and cv_iqr <= 0.50:
        conf = 'B'
        reasons_b = []
        if n_valid < 4:
            reasons_b.append(f'有效样本{n_valid}<4')
        if n_plat < 3:
            reasons_b.append(f'覆盖平台{n_plat}<3')
        if cv_iqr > 0.30:
            reasons_b.append(f'离散度{cv_iqr*100:.1f}%>30%(∈(30%,50%])')
        conf_reason = '；'.join(reasons_b)
        repl_need = '是(建议补充)'
        repl_target = max(1, 4 - n_valid) if n_valid < 4 else 1
        miss_str = '、'.join(plats_missing) if plats_missing else '同规格大/小瓶分层'
        repl_action = f'定向补采{repl_target}条以上有效样本，重点覆盖{miss_str}'
    else:
        conf = 'C'
        reasons_c = []
        if n_valid < 3:
            reasons_c.append(f'有效样本{n_valid}<3')
        if n_plat < 2:
            reasons_c.append(f'覆盖平台{n_plat}<2')
        if cv_iqr > 0.50:
            reasons_c.append(f'离散度{cv_iqr*100:.1f}%>50%')
        conf_reason = '；'.join(reasons_c)
        repl_need = '是(强制紧急补采)'
        repl_target = max(2, 4 - n_valid)
        miss_str = '、'.join(plats_missing)
        repl_action = f'禁止直接锚定；须于2025-11-15前强制补采≥{repl_target}条有效样本，优先补齐{miss_str}'

    return dict(
        sku=sku, name=sku_info['name'], us_spec=sku_info['us_spec'],
        unit_label=sku_info['unit_label'], our_qty=sku_info['our_qty'],
        norm_base=sku_info['norm_base'], our_price=sku_info['our_price'],
        our_unit_p=our_unit_p, our_landed_if_amz=our_landed_if_amz,
        our_landed_unit_if_amz=our_landed_unit_if_amz,
        n_raw=n_raw, n_valid=n_valid, n_excl=n_excl,
        n_plat=n_plat, plats_covered=plats_covered, plats_missing=plats_missing,
        p25_u=p25_u, p50_u=p50_u, p75_u=p75_u,
        net_p50_u=net_p50_u, surf_p50_u=surf_p50_u,
        p25_pack=p25_pack, p50_pack=p50_pack, p75_pack=p75_pack,
        cv_iqr=cv_iqr, hidden_cnt=hidden_cnt, coupon_cnt=coupon_cnt, ss_cnt=ss_cnt,
        hidden_pen=hidden_pen, ship_cnt=ship_cnt, ship_trig=ship_trig,
        dev_vs_p50=dev_vs_p50, dev_vs_net_p50=dev_vs_net_p50,
        band_pos=band_pos, conf=conf, conf_reason=conf_reason,
        repl_need=repl_need, repl_target=repl_target, repl_action=repl_action,
    )


SKU_SUM = {s['sku']: summarize_sku(s) for s in SKUS}


# ============================================================
# 6. 平台级结构统计
# ============================================================
def summarize_platforms():
    out = {}
    for p in PLATFORMS:
        all_p = [s for s in SAMPLES if s['plat'] == p]
        val_p = [(s, AUDITED[s['sid']]) for s in all_p if AUDITED[s['sid']]['status'] == '有效保留']
        n_all = len(all_p)
        n_val = len(val_p)
        n_exc = n_all - n_val
        c_cnt = sum(1 for _, a in val_p if a['has_coupon'])
        ss_cnt = sum(1 for _, a in val_p if a['has_ss'])
        hid_cnt = sum(1 for _, a in val_p if a['has_hidden'])
        shp_cnt = sum(1 for _, a in val_p if a['free_ship'] == '否')
        avg_hid_disc = r4(sum(a['hidden_disc_pct'] for _, a in val_p) / n_val) if n_val else 0.0
        avg_ship_lift = r4(
            sum(a['ship_fee'] / a['p_net_item'] for _, a in val_p if a['p_net_item'] > 0) / n_val
        ) if n_val else 0.0
        out[p] = dict(
            platform=p, n_raw=n_all, n_valid=n_val, n_excl=n_exc,
            coupon_cnt=c_cnt, ss_cnt=ss_cnt, hidden_cnt=hid_cnt,
            hidden_pen=r4(hid_cnt / n_val) if n_val else 0.0,
            avg_hidden_disc=avg_hid_disc,
            ship_trig_cnt=shp_cnt,
            ship_trig_rate=r4(shp_cnt / n_val) if n_val else 0.0,
            avg_ship_lift_pct=avg_ship_lift,
        )
    return out


PLAT_SUM = summarize_platforms()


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
# 7. 生成 5 份标准输入附件
# ============================================================
def generate_attachments():
    # ---------- 附件01 我方SKU基准清单与标准规格 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows_01 = []
    for s in SKUS:
        u_p = r4(d(s['our_price']) / d(s['our_qty']) * d(s['norm_base']))
        rows_01.append([
            s['sku'], s['name'], s['cat1'], s['cat2'], s['us_spec'],
            s['unit'], s['our_qty'], s['norm_base'], s['unit_label'],
            s['our_price'], u_p, s['master_ref'], s['note']
        ])
    write_table(
        wb, '我方SKU基准清单',
        f'棉朵BloomBaby 北美8个核心对标SKU基准清单与标准规格（基准日 {ANCHOR_DATE}）',
        ['SKU编码', '品名', '一级类目', '二级类目', '美版标准规格',
         '基准计量单位', '我方标准装量', '单位折算基数', '标准单位口径',
         '我方现行US售价(USD)', '我方现行标准单位价(USD)', '主数据映射依据', '采价关注要点'],
        rows_01, [11, 20, 10, 10, 32, 12, 12, 12, 12, 16, 18, 36, 36]
    )
    rows_01_b = [
        ['标准单位折算公式', '标准单位价 = 价格(USD) ÷ 包装装量 × 单位折算基数；如湿巾480抽装折算基数为100，故价格÷480×100得$/100抽'],
        ['整包参考价反推公式', '折算我方标准规格参考价 = 标准单位价 × (我方标准装量 ÷ 单位折算基数) = 价格 × (我方标准装量 ÷ 包装装量)'],
        ['税制与币种口径', '美国市场页面标价均为价外销售税前价格(Excl. Sales Tax)，无VAT剔除；本轮纯USD结算，无跨币种汇率换算'],
        ['时间锚点', f'基准日 {ANCHOR_DATE}（黑五11-28前常规日销锚定窗口），有效采集时间窗 {VALID_START_DATE}~{ANCHOR_DATE}'],
    ]
    write_table(wb, '规格映射与单位口径', '包装规格与标准单位换算口径说明', ['口径项', '公式与业务说明'], rows_01_b, [24, 96])
    wb.save(os.path.join(ATT, '附件01_我方SKU基准清单与标准规格.xlsx'))

    # ---------- 附件02 北美四平台原始价格采集明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows_02 = [
        [s['sid'], s['sku'], s['plat'], s['brand'], s['title'], s['link'],
         s['ts'], s['curr'], s['pack_qty'], s['unit'], s['list_p'], s['sale_p'], s['page_note']]
        for s in SAMPLES
    ]
    write_table(
        wb, '原始价格采集明细',
        f'北美四平台原始价格采集明细（{VALID_START_DATE}~{ANCHOR_DATE}，共{len(SAMPLES)}条）',
        ['采样ID', '对标SKU', '采集平台', '竞品品牌', '竞品SKU名称', '链接ID',
         '采价时间戳', '页面标示币种', '采集包装装量', '装量单位',
         '划线原价(List Price USD)', '页面公开售价(Sale Price USD)', '页面采价备注'],
        rows_02, [9, 10, 16, 14, 42, 14, 18, 12, 12, 10, 18, 18, 38]
    )
    rows_02_sum = []
    for p in PLATFORMS:
        cnt = sum(1 for s in SAMPLES if s['plat'] == p)
        rows_02_sum.append([p, cnt, len({s['sku'] for s in SAMPLES if s['plat'] == p})])
    write_table(wb, '平台采样分布统计', '原始采价记录平台覆盖分布（未清洗）',
                ['采集平台', '原始采集条数', '覆盖SKU数'], rows_02_sum, [20, 16, 16])
    wb.save(os.path.join(ATT, '附件02_北美四平台原始价格采集明细.xlsx'))

    # ---------- 附件03 隐性券订阅与平台运费规则表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows_03_ship = [
        [p, cfg['threshold'], cfg['ship_fee'], cfg['note']]
        for p, cfg in PLATFORM_SHIP.items()
    ]
    write_table(
        wb, '平台运费与免邮规则',
        '北美四平台常规访客免邮门槛与标准运费分摊规则（纯USD口径）',
        ['采集平台', '标准免邮门槛(USD)', '未达门槛标准运费(USD)', '判定口径说明'],
        rows_03_ship, [18, 20, 22, 68]
    )
    rows_03_disc = [
        [s['sid'], s['sku'], s['plat'], s['link'], s['c_type'],
         s['c_amt'], s['c_pct'], s['ss_flag'], s['ss_pct'],
         '先扣Coupon再乘(1-订阅折扣率)' if (s['c_type'] != '无' and s['ss_flag'] == '是') else '单项或无优惠']
        for s in SAMPLES
    ]
    write_table(
        wb, '隐性券与订阅折扣明细',
        f'各采样链接隐性Coupon与S&S/订阅折扣参数表（共{len(SAMPLES)}条）',
        ['采样ID', '对标SKU', '采集平台', '链接ID', '隐性Coupon类型',
         'Coupon直减金额(USD)', 'Coupon百分比折扣率', '是否支持订阅(S&S/定期购)',
         '适用订阅折扣率', '优惠叠加顺序规则'],
        rows_03_disc, [9, 10, 16, 14, 16, 18, 18, 22, 16, 30]
    )
    wb.save(os.path.join(ATT, '附件03_隐性券订阅与平台运费规则表.xlsx'))

    # ---------- 附件04 竞品链接状态与库存快照表 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rows_04 = [
        [s['sid'], s['sku'], s['plat'], s['link'], s['stock'], s['avail_qty'],
         s['buybox'], s['seller'], s['sales30'], s['spec_chk'], s['page_note']]
        for s in SAMPLES
    ]
    write_table(
        wb, '链接状态与库存快照',
        f'竞品链接实时库存、购物车、卖家类型与近30天销量快照（{ANCHOR_DATE}）',
        ['采样ID', '对标SKU', '采集平台', '链接ID', '库存状态', '可用库存件数',
         '是否有购物车(BuyBox)', '卖家类型', '近30天销量(件)', '规格核验状态', '异常/核验情况说明'],
        rows_04, [9, 10, 16, 14, 12, 12, 18, 16, 14, 18, 44]
    )
    rows_04_meta = [
        ['库存状态', '有货 / 断货缺货；断货缺货且可用库存=0时，高挂防拍价不可作为可成交市场价'],
        ['是否有购物车', '是 / 否；无BuyBox且为第三方新店跟卖、近30天销量<10件的异常低价属跟卖噪声'],
        ['近30天销量', '链接近30自然日真实成交单量；≥10件的大额合法促销券样本应予保留'],
        ['规格核验状态', '匹配 / 错配-非主体配件；若误抓配件或非目标容量/功能链接须剔除'],
    ]
    write_table(wb, '快照字段字典', '链接核验字段定义说明', ['字段名', '判定含义'], rows_04_meta, [20, 86])
    wb.save(os.path.join(ATT, '附件04_竞品链接状态与库存快照表.xlsx'))

    # ---------- 附件05 采价清洗标准化与置信度判定口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules_05 = [
        ['PRC-01', '时间窗与税制币种基准',
         f'基准日{ANCHOR_DATE}；有效采价日期须在{VALID_START_DATE}~{ANCHOR_DATE}（距基准日≤7天）；仅接受纯USD价外销售税前价格，不涉VAT剔除与大促脉冲价。',
         '附件02采价时间戳、币种'],
        ['PRC-02(a)', '断货畸高锚定价剔除',
         '当库存状态="断货缺货"(可用库存=0)且页面表面Sale单位价≥同SKU在售常规正常样本表面单位价中位值的1.50倍时，判定为断货畸高防拍价并剔除。',
         '附件04库存状态、附件02 Sale Price'],
        ['PRC-02(b)', '无购物车低销量跟卖剔除',
         '当同时满足：是否有购物车="否" 且 卖家类型="第三方新店跟卖" 且 近30天销量<10 且 表面Sale单位价<同SKU常规中位0.65倍时，判定为低价跟卖噪声并剔除。',
         '附件04 BuyBox/卖家类型/销量'],
        ['PRC-02(c)', '过期/货币/规格错配剔除',
         f'满足以下任一即剔除：(1)采价日期早于{VALID_START_DATE}(>7天过期)；(2)页面币种≠USD；(3)附件04规格核验状态≠"匹配"(如误抓配件非主体)。',
         '附件02时间/币种、附件04规格核验'],
        ['PRC-02保留', '合法促销券保留规则',
         '库存="有货"、BuyBox="是"、近30天销量≥10且时间/币种/规格均有效的样本，即便综合隐性让利≥15%(如大额Clip Coupon+S&S 15%)仍判定为有效并保留。',
         '附件03优惠参数、附件04状态'],
        ['PRC-03', '四层价格拆解与叠加顺序',
         'L1划线原价→L2页面Sale价→L3净商品价：先扣Coupon(直减:Sale-金额;百分比:Sale×(1-券率)，取2位小数)，再乘(1-订阅率)得净商品价(2位小数)→L4运费分摊：若净商品价<平台免邮门槛(Amazon/Target/Walmart $35, TikTok $30)则加标准运费($6.99/$5.99/$6.99/$4.99)，否则$0，得真实到手整包总价(2位小数)。',
         '附件02/附件03'],
        ['PRC-04', '包装规格标准单位折算',
         '真实到手标准单位价 = 真实到手整包总价 ÷ 采集包装装量 × 单位折算基数(保留4位小数)；折算我方标准规格参考价 = 真实到手整包总价 × (我方标准装量 ÷ 采集包装装量)(保留2位小数)。',
         '附件01折算基数、附件02装量'],
        ['PRC-05', '价格带分位与渗透率口径',
         '仅基于各SKU清洗后有效样本的真实到手标准单位价升序序列，按线性插值法(等价Excel PERCENTILE.INC)计算P25/P50/P75及折算我方规格价；离散度CV_iqr=(P75-P25)/P50；隐性优惠渗透率=含Coupon或订阅的有效样本占比；运费触发率=未达免邮门槛有效样本占比。',
         '有效样本聚合底稿'],
        ['PRC-06', '我方偏离率与定位分档',
         '偏离率 = (我方现行标准单位价 - 竞品单位P50) ÷ 竞品单位P50。定位：>P75判"高于P75上限(溢价预警)"；<P25判"低于P25下限(标价占优/单件含运提示)"；[P25,P75]判"处于P25-P75主流带内"。另列纯商品券后单位P50及我方Amazon未达免邮试算对照。',
         '附件01我方现行售价'],
        ['PRC-07', 'A/B/C置信度与补采触发',
         'A级(高)：有效样本≥4 且 覆盖平台≥3 且 离散度≤30%（可直接锚定）；B级(中)：不满足A但 有效样本≥3 且 平台≥2 且 离散度≤50%（触发建议补采）；C级(低)：有效样本<3 或 平台<2 或 离散度>50%（禁止直接锚定，触发强制紧急补采，补足至≥4样本≥3平台）。',
         'SKU聚合置信度审计'],
    ]
    write_table(
        wb, '采价清洗与标准化规则',
        '北美竞品采价清洗、四层拆解、单位折算与置信度规则全集（PRC-01~PRC-07）',
        ['规则编号', '规则名称', '规则公式与数值阈值定义', '依据数据源'],
        rules_05, [14, 24, 96, 26]
    )
    wb.save(os.path.join(ATT, '附件05_采价清洗标准化与置信度判定口径.xlsx'))


# ============================================================
# 8. 生成可审计交付物台账
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    # Sheet 1: SKU价格带总览
    s1_rows = []
    for s in SKUS:
        r = SKU_SUM[s['sku']]
        s1_rows.append([
            r['sku'], r['name'], r['us_spec'], r['unit_label'],
            r['n_raw'], r['n_valid'], r['n_excl'], r['n_plat'],
            r['p25_u'], r['p50_u'], r['p75_u'], r['net_p50_u'],
            r['p25_pack'], r['p50_pack'], r['p75_pack'],
            round(r['cv_iqr'] * 100, 1), round(r['hidden_pen'] * 100, 1),
            round(r['ship_trig'] * 100, 1),
            r['our_price'], r['our_unit_p'], round(r['dev_vs_p50'] * 100, 1),
            r['band_pos'], r['conf'], r['repl_need']
        ])
    write_table(
        wb, 'SKU价格带总览',
        f'棉朵BloomBaby 北美8个对标SKU竞品标准价格带总览（基准日 {ANCHOR_DATE}，纯USD）',
        ['SKU编码', '品名', '我方标准规格', '计量口径',
         '原始采样数', '有效样本数', '剔除样本数', '覆盖平台数',
         '单位P25(USD)', '单位P50中位(USD)', '单位P75(USD)', '纯商品券后单位P50(USD)',
         '折算我方规格P25(USD)', '折算我方规格P50(USD)', '折算我方规格P75(USD)',
         '离散度IQR/P50(%)', '隐性券/订阅渗透率(%)', '运费触发率(%)',
         '我方现行US售价(USD)', '我方标准单位价(USD)', '较P50偏离率(%)',
         '价格带定位', '置信度', '补采触发'],
        s1_rows, [10, 18, 28, 10, 10, 10, 10, 10, 12, 14, 12, 18, 16, 16, 16, 14, 16, 14, 16, 16, 14, 24, 10, 16]
    )

    # Sheet 2: 四层价格与单位折算明细 (40行)
    s2_rows = []
    for s in SAMPLES:
        a = AUDITED[s['sid']]
        s2_rows.append([
            s['sid'], s['sku'], s['plat'], s['brand'], s['ts'], s['curr'],
            s['pack_qty'], s['unit'], a['list_p'], a['sale_p'],
            s['c_type'], s['c_amt'], round(s['c_pct'] * 100, 1), round(s['ss_pct'] * 100, 1),
            a['p_coupon'], a['p_net_item'], a['free_ship'], a['ship_fee'], a['landed_total'],
            round(a['hidden_disc_pct'] * 100, 1), a['surface_unit_p'], a['landed_unit_p'],
            a['equiv_our_pack_p'], a['status'], a['retain_tag']
        ])
    write_table(
        wb, '四层价格与单位折算明细',
        f'全量40条采样四层价格拆解与标准单位折算审计底稿（{ANCHOR_DATE}）',
        ['采样ID', '对标SKU', '采集平台', '竞品品牌', '采价时间戳', '币种',
         '采集装量', '单位', 'L1划线原价', 'L2公开Sale价',
         'Coupon类型', 'Coupon额', 'Coupon率(%)', '订阅率(%)',
         '券后商品价', 'L3净商品价', '达免邮', 'L4运费分摊', '真实到手整包总价',
         '隐性让利(%)', '表面Sale单位价', '真实到手单位价',
         '折算我方规格价', '清洗状态', '清洗标签/规则'],
        s2_rows, [9, 10, 15, 13, 17, 8, 10, 8, 12, 12, 12, 10, 12, 10, 12, 12, 9, 12, 16, 12, 14, 14, 14, 12, 26]
    )

    # Sheet 3: 异常样本清洗与判例审计
    s3_rows = []
    n_excl_s3 = sum(1 for s in SAMPLES if AUDITED[s['sid']]['status'] == '异常剔除')
    n_promo_s3 = sum(1 for s in SAMPLES if AUDITED[s['sid']]['is_promo_retained'])
    for s in SAMPLES:
        a = AUDITED[s['sid']]
        if a['status'] == '异常剔除' or a['is_promo_retained']:
            s3_rows.append([
                s['sid'], s['sku'], s['plat'], s['brand'], s['ts'], s['curr'],
                s['stock'], s['avail_qty'], s['buybox'], s['seller'], s['sales30'], s['spec_chk'],
                a['surface_unit_p'], a['ref_surface_med'], round(a['hidden_disc_pct'] * 100, 1),
                a['status'], a['retain_tag'], a['audit_note']
            ])
    write_table(
        wb, '异常样本清洗与判例审计',
        f'异常脏数据剔除（{n_excl_s3}条）与大额合法促销券保留（{n_promo_s3}条）逐条核验审计表',
        ['采样ID', '对标SKU', '采集平台', '竞品品牌', '采价时间', '币种',
         '库存状态', '可用库存', 'BuyBox', '卖家类型', '30天销量', '规格核验',
         '表面Sale单位价', '常规参考中位', '综合隐性让利(%)',
         '清洗结论', '规则编号', '核验依据说明'],
        s3_rows, [9, 10, 15, 13, 17, 8, 11, 10, 9, 15, 10, 16, 14, 14, 14, 11, 24, 52]
    )

    # Sheet 4: 平台结构与隐性优惠对比
    s4_rows = []
    for p in PLATFORMS:
        ps = PLAT_SUM[p]
        cfg = PLATFORM_SHIP[p]
        s4_rows.append([
            p, cfg['threshold'], cfg['ship_fee'],
            ps['n_raw'], ps['n_valid'], ps['n_excl'],
            ps['coupon_cnt'], ps['ss_cnt'], ps['hidden_cnt'],
            round(ps['hidden_pen'] * 100, 1), round(ps['avg_hidden_disc'] * 100, 1),
            ps['ship_trig_cnt'], round(ps['ship_trig_rate'] * 100, 1),
            round(ps['avg_ship_lift_pct'] * 100, 1)
        ])
    write_table(
        wb, '平台结构与隐性优惠对比',
        '北美四平台采样质量、隐性优惠渗透率与运费抬升结构对比（基于31条有效样本）',
        ['采集平台', '免邮门槛(USD)', '标准运费(USD)',
         '原始采样数', '有效样本数', '剔除样本数',
         '含Coupon样本数', '含订阅样本数', '含任一隐性优惠数',
         '隐性优惠渗透率(%)', '平均隐性折扣率(%)',
         '触发运费样本数', '运费触发率(%)', '平均运费占净价抬升(%)'],
        s4_rows, [16, 14, 14, 11, 11, 11, 14, 13, 15, 16, 16, 14, 14, 20]
    )

    # Sheet 5: 置信度评级与定向补采任务单
    s5_rows = []
    for s in SKUS:
        r = SKU_SUM[s['sku']]
        s5_rows.append([
            r['sku'], r['name'], r['n_valid'], r['n_plat'],
            '、'.join(r['plats_covered']),
            '、'.join(r['plats_missing']) if r['plats_missing'] else '无',
            round(r['cv_iqr'] * 100, 1), r['conf'], r['conf_reason'],
            r['repl_need'], r['repl_target'], r['repl_action'],
            f"Amazon含运试算${r['our_landed_if_amz']:.2f}(${r['our_landed_unit_if_amz']:.4f}) vs 竞品P50 ${r['p50_u']:.4f}"
        ])
    write_table(
        wb, '置信度评级与定向补采任务单',
        '8个SKU价格带置信度评级（A/B/C）与定向补采及黑五前动作建议',
        ['SKU编码', '品名', '有效样本数', '覆盖平台数', '已覆盖平台', '缺失平台',
         '离散度IQR/P50(%)', '置信度评级', '评级依据',
         '是否触发补采', '建议补采样本数', '定向补采与执行要求', '小件含运对比与调价启示'],
        s5_rows, [10, 18, 11, 11, 30, 20, 15, 12, 34, 16, 14, 42, 42]
    )

    # Sheet 6: 口径与规则依据说明
    s6_rows = [
        ['时间与市场边界', MARKET_CALIBER, 'PRC-01'],
        ['四层价格拆解', 'L1划线原价 → L2公开Sale价 → L3先扣Coupon后乘(1-S&S订阅率) → L4净商品价<免邮门槛加平台标准运费', 'PRC-03 / 附件03'],
        ['标准单位折算', '真实到手标准单位价 = 真实到手整包总价 ÷ 采集包装装量 × 单位折算基数；折算我方规格 = 单位价 × (我方装量 ÷ 基数)', 'PRC-04 / 附件01'],
        ['异常剔除规则', '(a)断货且表面单位价≥1.50×常规中位；(b)无BuyBox+新店跟卖+30天销量<10且<0.65×常规中位；(c)超7天过期/非USD/规格错配', 'PRC-02 / 附件04'],
        ['合法促销保留', '有货+有BuyBox+30天销量≥10+时间/币种/规格有效时，即便隐性让利≥15%仍予以保留', 'PRC-02保留'],
        ['分位数算法', '线性插值法（等价 Excel PERCENTILE.INC），仅纳入清洗后有效样本计算 P25/P50/P75', 'PRC-05'],
        ['置信度评级', 'A级(≥4样本且≥3平台且离散≤30%)；B级(≥3样本且≥2平台且离散≤50%)；其余C级强制补采', 'PRC-07'],
        ['数据血缘', '我方SKU←附件01；原始标价←附件02；Coupon/S&S/运费←附件03；库存/BuyBox/销量←附件04；规则←附件05', '本台账全表'],
    ]
    write_table(wb, '口径与规则依据说明', '指标口径、计算公式与数据血缘声明',
                ['项目', '公式/口径说明', '依据'], s6_rows, [20, 88, 22])

    wb.save(os.path.join(DEL, '北美多平台竞品采价标准化台账.xlsx'))


# ============================================================
# 9. stats.json 自洽输出
# ============================================================
def build_stats():
    excl_by_rule = {
        'a_stockout_high': [s['sid'] for s in SAMPLES if 'PRC-02(a)' in AUDITED[s['sid']]['retain_tag']],
        'b_hijack_low_sales': [s['sid'] for s in SAMPLES if 'PRC-02(b)' in AUDITED[s['sid']]['retain_tag']],
        'c_expired_snapshot': [s['sid'] for s in SAMPLES if '过期快照' in AUDITED[s['sid']]['retain_tag']],
        'c_currency_mismatch': [s['sid'] for s in SAMPLES if '货币错配' in AUDITED[s['sid']]['retain_tag']],
        'c_spec_mismatch': [s['sid'] for s in SAMPLES if '规格错配' in AUDITED[s['sid']]['retain_tag']],
    }
    promo_retained = [s['sid'] for s in SAMPLES if AUDITED[s['sid']]['is_promo_retained']]
    valid_all = [s for s in SAMPLES if AUDITED[s['sid']]['status'] == '有效保留']
    hidden_all = [s for s in valid_all if AUDITED[s['sid']]['has_hidden']]
    ship_all = [s for s in valid_all if AUDITED[s['sid']]['free_ship'] == '否']

    return dict(
        tid=TID,
        scenario='棉朵BloomBaby北美多平台常规日销与隐性券后价采集标准化',
        anchor_date=ANCHOR_DATE,
        valid_window=f'{VALID_START_DATE}~{ANCHOR_DATE}',
        caliber=MARKET_CALIBER,
        sku_count=len(SKUS),
        platform_count=len(PLATFORMS),
        raw_samples=len(SAMPLES),
        valid_samples=len(valid_all),
        excluded_samples=len(SAMPLES) - len(valid_all),
        overall_hidden_penetration=r4(len(hidden_all) / len(valid_all)),
        overall_ship_trigger_rate=r4(len(ship_all) / len(valid_all)),
        excluded_by_rule=excl_by_rule,
        promo_retained_samples=promo_retained,
        confidence_groups=dict(
            A=[k for k in SKU_IDS if SKU_SUM[k]['conf'] == 'A'],
            B=[k for k in SKU_IDS if SKU_SUM[k]['conf'] == 'B'],
            C=[k for k in SKU_IDS if SKU_SUM[k]['conf'] == 'C'],
        ),
        skus={k: SKU_SUM[k] for k in SKU_IDS},
        platforms=PLAT_SUM,
        samples={s['sid']: dict(sku=s['sku'], plat=s['plat'], brand=s['brand'],
                               pack_qty=s['pack_qty'], **AUDITED[s['sid']]) for s in SAMPLES},
    )


def main():
    generate_attachments()
    generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print(f'generated attachments=5 deliverables=1 raw={stats["raw_samples"]} valid={stats["valid_samples"]} excl={stats["excluded_samples"]} stats={sp}')
    for k in SKU_IDS:
        r = SKU_SUM[k]
        print(f"{k}: raw={r['n_raw']} valid={r['n_valid']} excl={r['n_excl']} plat={r['n_plat']} "
              f"P25/P50/P75={r['p25_u']}/{r['p50_u']}/{r['p75_u']} "
              f"packP50={r['p50_pack']} our={r['our_price']}({r['our_unit_p']}) "
              f"dev={r['dev_vs_p50']*100:+.1f}% cv={r['cv_iqr']*100:.1f}% conf={r['conf']} pos={r['band_pos']}")
    print('excl_by_rule:', json.dumps(stats['excluded_by_rule'], ensure_ascii=False))
    print('promo_retained:', stats['promo_retained_samples'])
    print('confidence:', json.dumps(stats['confidence_groups'], ensure_ascii=False))


if __name__ == '__main__':
    main()
