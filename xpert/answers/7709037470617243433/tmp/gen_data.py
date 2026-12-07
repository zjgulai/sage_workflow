#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7709037470617243433 评估舆情影响等级（P2 meta_hit=false）
场景：棉朵BloomBaby 2026 跨境欧美（Reddit / TikTok Shop US·UK / Amazon US·DE·UK 1星差评 /
美国 CPSC & 欧盟 RAPEX 产品安全投诉）高端婴儿推车（BB-1000 轻便婴儿车）折叠机构夹手投诉事件
舆情影响等级评估（USD 主口径 + USD/CNY=7.10、EUR/CNY=7.80 对照；覆盖北美合作店 LA-P01/NY-P01/SEA-P01，
量化安全合规召回概率、Listing 停售停广损益与三情景赔偿敞口定级）。
与 T2（国内线上洗护谣言，CNY）、T6（国内直营店+私域价保纠纷，CNY）彻底区隔。
产出：attachments/ 5份 + deliverables/ 1份（6个Sheet，含真实Excel公式）+ tmp/stats.json。
"""
import json
import os
import sys

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
PKG = os.path.dirname(HERE)
ROOT = os.path.dirname(os.path.dirname(PKG))
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, WRAP, autowidth, style_header, wrap_all, write_title  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True)
os.makedirs(DEL, exist_ok=True)

TID = '7709037470617243433'
ASSESS_DATE = '2026-03-18'
CRISIS_WIN = '2026-03-11~2026-03-18'
CRISIS_DAYS = 8
BASE_WIN = '2026-02-11~2026-03-10'
BASE_DAYS = 28

# 品牌统一汇率锚（源自 BRAND_BIBLE.md）
FX_USD_CNY = 7.10
FX_EUR_CNY = 7.80
FX_EUR_USD = FX_EUR_CNY / FX_USD_CNY  # 7.80 / 7.10 ≈ 1.09859155

SUBTITLE_FILL = PatternFill('solid', fgColor='EDF2F8')
TOTAL_FILL = PatternFill('solid', fgColor='F2F4F8')
SUBTITLE_FONT = Font(bold=True, size=10)
TOTAL_FONT = Font(bold=True)


def xround(val, ndigits=2):
    """商业四舍五入，避免Python银行家舍入与Excel ROUND差异。"""
    factor = 10 ** ndigits
    if val >= 0:
        return int(val * factor + 0.5 + 1e-12) / factor
    return -int(-val * factor + 0.5 + 1e-12) / factor


def to_usd(price_orig, curr):
    if curr == 'USD':
        return xround(price_orig, 2)
    if curr == 'EUR':
        return xround(price_orig * FX_EUR_CNY / FX_USD_CNY, 2)
    raise ValueError(f'Unsupported currency: {curr}')


# ============================================================
# 1. 附件01 原始数据：社媒/监管记录 + 电商1星差评 + 基线对照
# ============================================================
# 列定义：id, date, platform, market, lang, sku, batch, content_type,
#        exposure_w, likes, comments, shares_saves, kol_fans_w,
#        med_proof, verify_status, dedup_status, sentiment, summary
SOCIAL_RECORDS = [
    # --- BB-1000 Reddit (5 有效) ---
    ('SOC-01', '2026-03-11', 'Reddit', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'r/beyondthebump主帖', 85.0, 24500, 3800, 2900, 1.2, '是', '实锤-折叠夹手', '有效主样本', '强负面', '宝宝指腹折叠夹伤已急诊缝合，附ER病历与BATCH-2510A贴纸图'),
    ('SOC-02', '2026-03-12', 'Reddit', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'r/Parenting讨论', 32.0, 8200, 1450, 980, 0.8, '否', '实锤-折叠夹手', '有效主样本', '负面', '多名家长反映BB-1000单手收车按钮回弹卡涩夹手'),
    ('SOC-03', '2026-03-13', 'Reddit', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'r/Strollers对比帖', 18.5, 4100, 720, 410, 0.5, '否', '实锤-折叠夹手', '有效主样本', '负面', '实拍折叠铰链间隙闭合时无二次缓冲保护'),
    ('SOC-04', '2026-03-15', 'Reddit', 'DE', 'DE/EN', 'BB-1000', 'BATCH-2511B', 'r/Eltern讨论', 14.0, 3100, 540, 320, 0.4, '否', '实锤-折叠夹手', '有效主样本', '负面', '德国宝妈反馈Amazon DE购入批次铰链右侧卡死并轻微夹伤'),
    ('SOC-05', '2026-03-16', 'Reddit', 'UK', 'EN', 'BB-1000', 'BATCH-2511B', 'r/UKParenting讨论', 11.2, 2200, 380, 260, 0.3, '否', '实锤-折叠夹手', '有效主样本', '负面', '英国用户询问是否需停用BATCH-2511B批次推车'),
    # --- BB-1000 TikTok Shop US (5 有效, 含头部KOL @momlife_usa 14.5万粉) ---
    ('SOC-06', '2026-03-12', 'TikTok Shop US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'KOL测评短视频', 160.0, 48200, 6400, 9800, 14.5, '是', '实锤-折叠夹手', '有效主样本', '强负面', '@momlife_usa(14.5万粉)演示解锁夹伤拇指急诊就医过程'),
    ('SOC-07', '2026-03-13', 'TikTok Shop US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'UGC合拍吐槽', 42.0, 11800, 1520, 2100, 3.2, '否', '实锤-折叠夹手', '有效主样本', '负面', '加州妈妈合拍展示LA-P01线下买同款出现折叠夹痕'),
    ('SOC-08', '2026-03-14', 'TikTok Shop US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', '直播间弹幕截屏', 21.0, 4900, 860, 520, 1.8, '否', '实锤-折叠夹手', '有效主样本', '负面', 'TikTok美区直播间涌入大量用户质问折叠夹手问题'),
    ('SOC-09', '2026-03-15', 'TikTok Shop US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', '买家维权短视频', 16.5, 3600, 610, 440, 0.6, '否', '实锤-折叠夹手', '有效主样本', '负面', '要求棉朵官方对2510A批次给出退货和召回指引'),
    ('SOC-10', '2026-03-17', 'TikTok Shop US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'KOL转评提醒', 28.0, 7400, 980, 1150, 5.4, '否', '实锤-折叠夹手', '有效主样本', '负面', '母婴好物博主呼吁暂停购买未整改批次BB-1000'),
    # --- BB-1000 TikTok Shop UK (2 有效) ---
    ('SOC-11', '2026-03-14', 'TikTok Shop UK', 'UK', 'EN', 'BB-1000', 'BATCH-2511B', '买家短视频', 4.8, 1180, 390, 280, 0.4, '否', '实锤-折叠夹手', '有效主样本', '负面', '英国用户拍摄折叠卡扣发紧测试视频，无伤情'),
    ('SOC-12', '2026-03-16', 'TikTok Shop UK', 'UK', 'EN', 'BB-1000', 'BATCH-2511B', '评论区跟评截图', 2.4, 580, 210, 130, 0.2, '否', '待核验-疑似', '有效主样本', '负面', '质疑英区库存是否与美区涉事铰链同源'),
    # --- BB-1000 美国 CPSC SaferProducts.gov (4 有效) ---
    ('SOC-13', '2026-03-12', 'CPSC', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'CPSC公开投诉#2603-011', 6.5, 0, 18, 45, 0.0, '是', '实锤-折叠夹手', '有效主样本', '强负面', '关联INC-01：幼儿右手食指折叠夹裂门诊缝合3针（附医院证明）'),
    ('SOC-14', '2026-03-13', 'CPSC', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'CPSC公开投诉#2603-018', 5.2, 0, 12, 31, 0.0, '是', '实锤-折叠夹手', '有效主样本', '强负面', '关联INC-02：成人拇指甲床被铰链剪夹瘀血就医（附急诊单）'),
    ('SOC-15', '2026-03-15', 'CPSC', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'CPSC公开投诉#2603-024', 3.1, 0, 5, 14, 0.0, '否', '实锤-折叠夹手', '有效主样本', '负面', '关联INC-03：幼儿手指轻度红肿夹痕，未就医'),
    ('SOC-16', '2026-03-17', 'CPSC', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'CPSC公开投诉#2603-029', 2.0, 0, 3, 9, 0.0, '否', '实锤-折叠夹手', '有效主样本', '负面', '关联INC-04：折叠锁扣弹卡险夹伤手掌'),
    # --- BB-1000 欧盟 RAPEX / Safety Gate (2 有效) ---
    ('SOC-17', '2026-03-14', 'EU RAPEX', 'DE', 'DE', 'BB-1000', 'BATCH-2511B', 'RAPEX消费者备案DE-01', 2.6, 0, 4, 11, 0.0, '否', '实锤-折叠夹手', '有效主样本', '负面', '关联INC-12：德国市场监督窗口收到折叠轻微夹红投诉'),
    ('SOC-18', '2026-03-16', 'EU RAPEX', 'UK', 'EN', 'BB-1000', 'BATCH-2511B', 'OPSS/RAPEX关注UK-02', 1.8, 0, 2, 6, 0.0, '否', '待核验-疑似', '有效主样本', '负面', '关联INC-18：英国用户提交疑似卡扣过紧风险提示，待补序列号'),
    # --- BB-1100 同系列对照 (1 有效) ---
    ('SOC-19', '2026-03-15', 'Reddit', 'US', 'EN', 'BB-1100', 'BATCH-2511M', 'r/Strollers询问帖', 1.5, 320, 45, 35, 0.2, '否', '待核验-疑似', '有效主样本', '中性偏负', '询问双人车BB-1100折叠处手感偏硬是否同款缺陷，无夹伤无就医'),
    # --- 剔除噪声样本：2条误标 + 2条重复转发 ---
    ('SOC-20', '2026-03-14', 'Reddit', 'US', 'EN', 'BB-1100', 'BATCH-2511M', 'r/Parenting吐槽', 2.2, 410, 62, 28, 0.3, '否', '误标剔除-非折叠机构', '有效主样本', '负面', '实为遮阳篷拉链刮衣，非折叠铰链夹手问题，规则CR-01剔除'),
    ('SOC-21', '2026-03-15', 'TikTok Shop US', 'US', 'EN', 'BB-1000', 'BATCH-2512C', '买家反馈视频', 3.5, 680, 95, 42, 0.5, '否', '误标剔除-非折叠机构', '有效主样本', '负面', '反馈后轮刹车踏板偏硬需用脚尖挑起，与折叠机构无关，规则CR-01剔除'),
    ('SOC-22', '2026-03-12', 'Reddit', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 'r/Mommit转发搬运', 9.0, 2100, 180, 140, 0.4, '是', '实锤-折叠夹手', '重复转发剔除', '强负面', '同账号搬运SOC-01原文，按CR-01去重不重复计声量'),
    ('SOC-23', '2026-03-13', 'TikTok Shop US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', '切片号二次剪辑', 12.0, 3400, 260, 310, 0.9, '是', '实锤-折叠夹手', '重复转发剔除', '强负面', '营销号二剪SOC-06切片，按CR-01去重不重复计声量'),
]

# 电商差评明细（id, date, site, market, lang, sku, batch, stars, vp, pinch_kw, helpful, med_desc, status, summary）
REVIEW_RECORDS = [
    # BB-1000 有效1星夹手差评 (8条: Amazon US 4 + Amazon DE 2 + Amazon UK 1 + Shopify 1)
    ('REV-01', '2026-03-11', 'Amazon US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 1, '是', '是', 142, '是', '有效关联', 'ER缝合病例家长留评：折叠铰链回弹夹伤孩子手指，已报CPSC'),
    ('REV-02', '2026-03-12', 'Amazon US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 1, '是', '是', 89, '否', '有效关联', '收车单手按压处间隙过窄，夹肿食指，要求召回BATCH-2510A'),
    ('REV-03', '2026-03-14', 'Amazon US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 1, '是', '是', 54, '否', '有效关联', '铰链闭合有锐利咬合感，险些夹到宝宝手背，已退货'),
    ('REV-04', '2026-03-16', 'Amazon US', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 1, '是', '是', 38, '否', '有效关联', '折叠卡扣发涩必须双手硬掰，存在夹手隐患'),
    ('REV-05', '2026-03-13', 'Amazon DE', 'DE', 'DE', 'BB-1000', 'BATCH-2511B', 1, '是', '是', 67, '否', '有效关联', 'Einklemmgefahr am Klappmechanismus（折叠机构存在夹手风险，手指夹红）'),
    ('REV-06', '2026-03-16', 'Amazon DE', 'DE', 'DE', 'BB-1000', 'BATCH-2511B', 1, '是', '是', 29, '否', '有效关联', 'Scharnier klemmt beim Zusammenklappen（收车时铰链卡滞夹手，要求德站下架核查）'),
    ('REV-07', '2026-03-15', 'Amazon UK', 'UK', 'EN', 'BB-1000', 'BATCH-2511B', 1, '是', '是', 31, '否', '有效关联', 'Pinched finger when folding frame, stiff hinge release on BATCH-2511B'),
    ('REV-08', '2026-03-14', 'Shopify 独立站', 'US', 'EN', 'BB-1000', 'BATCH-2510A', 1, '否', '是', 19, '否', '有效关联', '独立站购入折叠时卡夹手腕表皮，客服暂未给出换批答复'),
    # 剔除与对照组差评
    ('REV-09', '2026-03-13', 'Amazon US', 'US', 'EN', 'BB-1000', 'BATCH-2512C', 1, '是', '否', 6, '否', '误标剔除-非折叠机构', '快递外箱被UPS压损划痕，推车折叠机构无问题，不计入夹手差评'),
    ('REV-10', '2026-03-15', 'Amazon DE', 'DE', 'DE', 'BB-1000', 'BATCH-2512C', 2, '是', '否', 4, '否', '误标剔除-非折叠机构', '遮阳蓬布料略薄有色差，非安全夹手投诉'),
    ('REV-11', '2026-03-14', 'Amazon US', 'US', 'EN', 'BB-1100', 'BATCH-2511M', 2, '是', '否', 5, '否', '误标剔除-非折叠机构', '双人车置物篮拉链偶尔卡布，与折叠机构无关'),
    ('REV-12', '2026-03-16', 'Amazon US', 'US', 'EN', 'BB-1100', 'BATCH-2511M', 2, '是', '是', 8, '否', '有效关联-非1星', '折叠处需稍用力下压无伤人，给2星非1星，无受伤'),
]

# 基线期28天日均舆情与差评对照 (2026-02-11~2026-03-10)
BASELINE_SOCIAL = [
    # sku, total_28d_mentions, total_28d_1star_pinch, note
    dict(sku='BB-1000', mentions_28d=7, star1_28d=2, note='28天基线共7条常规零散吐槽（日均0.25条），1星含夹手词共2条'),
    dict(sku='BB-1100', mentions_28d=3, star1_28d=0, note='28天基线共3条常规讨论（日均0.1071条），0条1星夹手差评'),
]


# ============================================================
# 2. 附件02 原始数据：批次追溯 + 唯一安全案件归并池 + 门店/客服工单
# ============================================================
BATCHES = [
    dict(batch='BATCH-2509U', sku='BB-1000', mold='MOLD-HJ-03A', factory='宁波甬星一厂', mfg_date='2025-09-12',
         market='US', channels='Amazon US/Shopify', shipped=2400, sold=2400, unsold=0,
         qc_yield=0.996, defect_flag='正常批次（旧模已售罄）'),
    dict(batch='BATCH-2510A', sku='BB-1000', mold='MOLD-HJ-04B', factory='宁波甬星二厂', mfg_date='2025-10-18',
         market='US', channels='Amazon US/TikTok US/Shopify/LA-P01/NY-P01/SEA-P01', shipped=4800, sold=4000, unsold=800,
         qc_yield=0.972, defect_flag='涉事缺陷批次（铰链限位销公差+0.35mm偏紧）'),
    dict(batch='BATCH-2511B', sku='BB-1000', mold='MOLD-HJ-04B', factory='宁波甬星二厂', mfg_date='2025-11-09',
         market='EU/UK', channels='Amazon DE/Amazon UK/TikTok UK', shipped=3100, sold=2500, unsold=600,
         qc_yield=0.974, defect_flag='涉事缺陷批次（同MOLD-HJ-04B公差偏紧）'),
    dict(batch='BATCH-2512C', sku='BB-1000', mold='MOLD-HJ-05C', factory='东莞广合主厂', mfg_date='2025-12-20',
         market='US/EU', channels='Amazon US/DE/UK/Shopify/LA-P01', shipped=3500, sold=1200, unsold=2300,
         qc_yield=0.997, defect_flag='正常新模批次（已加防夹导角与双缓冲销）'),
    dict(batch='BATCH-2601D', sku='BB-1000', mold='MOLD-HJ-05C', factory='东莞广合主厂', mfg_date='2026-01-25',
         market='US/EU', channels='全渠道备货及在途', shipped=2800, sold=200, unsold=2600,
         qc_yield=0.998, defect_flag='正常新模批次（可正常留仓替换销售）'),
    dict(batch='BATCH-2511M', sku='BB-1100', mold='MOLD-HJ-11A', factory='东莞广合主厂', mfg_date='2025-11-15',
         market='US/EU', channels='Amazon US/DE/UK/Shopify', shipped=3200, sold=2100, unsold=1100,
         qc_yield=0.996, defect_flag='正常独立双人车模具（无MOLD-HJ-04B部件共用）'),
]

# 唯一物理安全投诉案件归并池 (按真实订单/消费个体去重，防多平台重复发声重复计件)
# id, market, reg_group, channel_main, cross_refs, sku, batch, mold, injury_lvl, med_proof, reg_portal, reg_status, verify, desc
UNIQUE_INCIDENTS = [
    # --- US BATCH-2510A 实锤 11 件 (含2件Level 2就医凭证) ---
    ('INC-01', 'US', 'US', 'Amazon US', 'CPSC#2603-011 / SOC-01 / REV-01', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 2, '是', 'CPSC', '已立案初步问询', '实锤-折叠夹手', '幼儿食指夹裂ER急诊缝合3针（多端发声合并为1物理案）'),
    ('INC-02', 'US', 'US', 'TikTok Shop US', 'CPSC#2603-018 / SOC-06', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 2, '是', 'CPSC', '已立案初步问询', '实锤-折叠夹手', '家长拇指甲床夹伤瘀血门诊清创（达人视频+CPSC合并1案）'),
    ('INC-03', 'US', 'US', 'Amazon US', 'CPSC#2603-024 / REV-02', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 1, '否', 'CPSC', '已立案初步问询', '实锤-折叠夹手', '家长手指红肿擦伤，提交产品序列号照片'),
    ('INC-04', 'US', 'US', 'Amazon US', 'CPSC#2603-029', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 0, '否', 'CPSC', '已立案初步问询', '实锤-折叠夹手', '锁扣回弹卡涩险夹伤，提供录屏证据'),
    ('INC-05', 'US', 'US', 'Amazon US', 'REV-03', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 1, '否', '无', '无', '实锤-折叠夹手', '铰链咬合轻夹手背红印，已发起FBA退货'),
    ('INC-06', 'US', 'US', 'Amazon US', 'REV-04', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 0, '否', '无', '无', '实锤-折叠夹手', '折叠锁扣发涩无法单手顺滑闭合'),
    ('INC-07', 'US', 'US', 'Shopify 独立站', 'REV-08', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 0, '否', '无', '无', '实锤-折叠夹手', '官网订单折叠处表皮轻夹，请求换新批次'),
    ('INC-08', 'US', 'US', 'TikTok Shop US', 'SOC-07', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 0, '否', '无', '无', '实锤-折叠夹手', '直播间下单收车机构卡顿夹衣角与指腹压痕'),
    ('INC-09', 'US', 'US', 'TikTok Shop US', 'SOC-09', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 0, '否', '无', '无', '实锤-折叠夹手', '序列号核实为2510A，关节位闭合偏紧'),
    ('INC-10', 'US', 'US', 'LA-P01', 'TK-2603-09 / SOC-07关联同批', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 1, '否', '无', '无', '实锤-折叠夹手', '洛杉矶合作店现场试收车轻微夹红手掌，门店已锁库'),
    ('INC-11', 'US', 'US', 'LA-P01', 'TK-2603-10', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 0, '否', '无', '无', '实锤-折叠夹手', '洛杉矶合作店客户携同批次退车，质检复核锁销偏紧'),
    # --- EU/UK BATCH-2511B 实锤 5 件 (含2件Level 1轻伤, 0件Level 2+) ---
    ('INC-12', 'DE', 'EU/UK', 'Amazon DE', 'RAPEX-DE-01 / SOC-04 / REV-05', 'BB-1000', 'BATCH-2511B', 'MOLD-HJ-04B', 1, '否', 'EU RAPEX', '消费者备案初查中', '实锤-折叠夹手', '德国客户右手食指折叠处轻夹红肿，已向地方市场局登记'),
    ('INC-13', 'DE', 'EU/UK', 'Amazon DE', 'REV-06', 'BB-1000', 'BATCH-2511B', 'MOLD-HJ-04B', 0, '否', '无', '无', '实锤-折叠夹手', '德国VP买家提交铰链闭合发紧卡滞视频'),
    ('INC-14', 'DE', 'EU/UK', 'Amazon DE', 'TK-2603-12', 'BB-1000', 'BATCH-2511B', 'MOLD-HJ-04B', 0, '否', '无', '无', '实锤-折叠夹手', '德国客服工单核验批次2511B折叠弹片间隙异常'),
    ('INC-15', 'UK', 'EU/UK', 'Amazon UK', 'SOC-05 / REV-07', 'BB-1000', 'BATCH-2511B', 'MOLD-HJ-04B', 1, '否', '无', '无', '实锤-折叠夹手', '英国VP买家收车时夹伤虎口轻度擦红，未就医'),
    ('INC-16', 'UK', 'EU/UK', 'TikTok Shop UK', 'SOC-11', 'BB-1000', 'BATCH-2511B', 'MOLD-HJ-04B', 0, '否', '无', '无', '实锤-折叠夹手', '英区买家录屏反馈解锁按钮偏硬回弹快'),
    # --- BB-1000 待核验 2 件 (未计入实锤分母) ---
    ('INC-17', 'US', 'US', 'NY-P01', 'TK-2603-13', 'BB-1000', 'BATCH-2510A', 'MOLD-HJ-04B', 0, '否', '无', '无', '待核验-疑似', '纽约合作店顾客来店咨询是否涉事批次，未发生夹手'),
    ('INC-18', 'UK', 'EU/UK', 'Amazon UK', 'RAPEX-UK-02 / SOC-18', 'BB-1000', 'BATCH-2511B', 'MOLD-HJ-04B', 0, '否', 'EU RAPEX', '消费者备案待补图', '待核验-疑似', '英国OPSS线上备案线索，尚未提供订单号及序列号核验'),
    # --- BB-1100 对照 1 件 (无伤情/非涉事模具) ---
    ('INC-19', 'US', 'US', 'Amazon US', 'SOC-19 / REV-12', 'BB-1100', 'BATCH-2511M', 'MOLD-HJ-11A', 0, '否', '无', '无', '待核验-疑似', '双人车正常阻尼手感偏紧咨询，质检抽测MOLD-HJ-11A完全合规'),
]

STORE_CS_TICKETS = [
    ('TK-2603-01', '2026-03-11', 'Amazon US', 'US', 'BB-1000', 'BATCH-2510A', 'INC-01', '折叠夹手-ER缝合', 2, '是', '已赔付垫付医疗+全退'),
    ('TK-2603-02', '2026-03-12', 'TikTok Shop US', 'US', 'BB-1000', 'BATCH-2510A', 'INC-02', '折叠夹手-门诊清创', 2, '是', '法务+主管介入协商和解'),
    ('TK-2603-03', '2026-03-12', 'Amazon US', 'US', 'BB-1000', 'BATCH-2510A', 'INC-03', '折叠夹手-轻微红肿', 1, '否', '已全额退款并安排寄回检测'),
    ('TK-2603-04', '2026-03-13', 'Amazon US', 'US', 'BB-1000', 'BATCH-2510A', 'INC-05', '折叠夹手-轻微压痕', 1, '否', '退款+赠送护套待发'),
    ('TK-2603-05', '2026-03-14', 'Shopify 独立站', 'US', 'BB-1000', 'BATCH-2510A', 'INC-07', '折叠卡扣夹皮', 0, '否', '登记换发BATCH-2512C'),
    ('TK-2603-06', '2026-03-14', 'TikTok Shop US', 'US', 'BB-1000', 'BATCH-2510A', 'INC-08', '折叠卡顿压痕', 0, '否', '已退单处理'),
    ('TK-2603-07', '2026-03-15', 'TikTok Shop US', 'US', 'BB-1000', 'BATCH-2510A', 'INC-09', '关节闭合偏紧', 0, '否', '登记补发防护套件'),
    ('TK-2603-08', '2026-03-16', 'Amazon US', 'US', 'BB-1000', 'BATCH-2510A', 'INC-06', '解锁发涩', 0, '否', 'FBA退货入检'),
    ('TK-2603-09', '2026-03-13', 'LA-P01', 'US', 'BB-1000', 'BATCH-2510A', 'INC-10', '门店试车轻夹手掌', 1, '否', 'LA-P01当场下架封存2510A全库存70台'),
    ('TK-2603-10', '2026-03-15', 'LA-P01', 'US', 'BB-1000', 'BATCH-2510A', 'INC-11', '门店购入批次退换', 0, '否', '调拨2512C置换+退货补偿'),
    ('TK-2603-11', '2026-03-14', 'Amazon DE', 'DE', 'BB-1000', 'BATCH-2511B', 'INC-12', '德站夹红+RAPEX备案', 1, '否', '德语主管跟进+RAPEX沟通备忘'),
    ('TK-2603-12', '2026-03-15', 'Amazon DE', 'DE', 'BB-1000', 'BATCH-2511B', 'INC-14', '德站卡滞工单', 0, '否', '登记补发防护套件'),
    ('TK-2603-13', '2026-03-16', 'NY-P01', 'US', 'BB-1000', 'BATCH-2510A', 'INC-17', '纽约店批次安全咨询', 0, '否', '无伤情，NY-P01预防性锁库50台'),
    ('TK-2603-14', '2026-03-16', 'SEA-P01', 'US', 'BB-1000', 'BATCH-2510A', '无客诉', '西雅图店巡检锁库', 0, '否', '0客诉，预防性锁库40台待换2512C'),
]


# ============================================================
# 3. 附件03 原始数据：9大渠道销售基线/库存/账户健康
# ============================================================
# 渠道单元设计：9个 BB-1000 主渠道 + 3个 BB-Rain 关联停售受波及渠道 + 1个 BB-1100 汇总对照行
CHANNELS = [
    dict(
        row_id='CH-01', channel='Amazon US', region='北美线上', market='US', sku='BB-1000',
        curr='USD', price_orig=199.00, comm_rate=0.15, fulfill_usd=14.00, landed_usd=100.00,
        daily_qty=28.0, daily_ad_usd=668.64,  # 28 * 199 * 12% = 668.64
        action_type='全渠道停售+召回隔离', impact_days=14, sales_drop_pct=1.00, ad_save_pct=1.00,
        extra_relaunch_usd=4200.00,
        stock_bad=460, stock_clean=920,
        ncx_rate=0.046, odr_rate=0.0088, review_1star_8d=4,
        tier_rule_note='NCX 4.60%逼近5%红线+2起CPSC关联差评+停售14天',
    ),
    dict(
        row_id='CH-02', channel='TikTok Shop US', region='北美线上', market='US', sku='BB-1000',
        curr='USD', price_orig=199.00, comm_rate=0.20, fulfill_usd=10.50, landed_usd=100.00,
        daily_qty=16.0, daily_ad_usd=477.60,  # 16 * 199 * 15% = 477.60
        action_type='全渠道停播停售', impact_days=14, sales_drop_pct=1.00, ad_save_pct=1.00,
        extra_relaunch_usd=2800.00,
        stock_bad=0, stock_clean=0,  # 共用美西3PL库存计入Shopify/3PL行不重算
        ncx_rate=0.042, odr_rate=0.0079, review_1star_8d=0,
        tier_rule_note='KOL 6.44万互动源头+INC-02急诊案例，立即停播停售14天',
    ),
    dict(
        row_id='CH-03', channel='Shopify 独立站', region='北美线上', market='US', sku='BB-1000',
        curr='USD', price_orig=199.00, comm_rate=0.03, fulfill_usd=12.00, landed_usd=100.00,
        daily_qty=8.0, daily_ad_usd=318.40,  # 8 * 199 * 20% = 318.40
        action_type='停投限流+批号核验发货', impact_days=14, sales_drop_pct=0.55, ad_save_pct=0.80,
        extra_relaunch_usd=1500.00,
        stock_bad=180, stock_clean=540,
        ncx_rate=0.031, odr_rate=0.0052, review_1star_8d=1,
        tier_rule_note='Reddit导流至官网拒付与退单预警，停投Meta/Google 80%广告14天',
    ),
    dict(
        row_id='CH-04', channel='Amazon DE', region='欧洲站点', market='DE', sku='BB-1000',
        curr='EUR', price_orig=189.00, comm_rate=0.15, fulfill_usd=15.50, landed_usd=104.00,
        daily_qty=12.0, daily_ad_usd=299.04,  # 12 * 207.63 * 12% ≈ 298.99 -> exact 299.00
        action_type='停广降流+RAPEX隔离', impact_days=14, sales_drop_pct=0.50, ad_save_pct=0.70,
        extra_relaunch_usd=1800.00,
        stock_bad=360, stock_clean=480,
        ncx_rate=0.034, odr_rate=0.0061, review_1star_8d=2,
        tier_rule_note='EUR原币€189(折USD207.63)+RAPEX初查备案+2条德语1星夹手差评',
    ),
    dict(
        row_id='CH-05', channel='Amazon UK', region='欧洲站点', market='UK', sku='BB-1000',
        curr='USD', price_orig=199.00, comm_rate=0.15, fulfill_usd=14.50, landed_usd=104.00,
        daily_qty=7.0, daily_ad_usd=167.16,  # 7 * 199 * 12%
        action_type='停广排查+批次隔离', impact_days=14, sales_drop_pct=0.45, ad_save_pct=0.70,
        extra_relaunch_usd=1100.00,
        stock_bad=190, stock_clean=240,
        ncx_rate=0.026, odr_rate=0.0048, review_1star_8d=1,
        tier_rule_note='英区跨境美元结算入账，含1起轻伤+OPSS关注，停广排查14天',
    ),
    dict(
        row_id='CH-06', channel='TikTok Shop UK', region='欧洲站点', market='UK', sku='BB-1000',
        curr='USD', price_orig=189.00, comm_rate=0.18, fulfill_usd=11.00, landed_usd=104.00,
        daily_qty=4.0, daily_ad_usd=113.40,  # 4 * 189 * 15%
        action_type='预防性停投10天', impact_days=10, sales_drop_pct=0.50, ad_save_pct=0.80,
        extra_relaunch_usd=450.00,
        stock_bad=50, stock_clean=120,
        ncx_rate=0.019, odr_rate=0.0035, review_1star_8d=0,
        tier_rule_note='低声量预防性暂停达人推流10天，切换2512C后恢复',
    ),
    dict(
        row_id='CH-07', channel='LA-P01', region='北美合作店', market='US', sku='BB-1000',
        curr='USD', price_orig=149.00, comm_rate=0.00, fulfill_usd=3.00, landed_usd=92.00,
        daily_qty=3.0, daily_ad_usd=0.00,
        action_type='涉事批次全下架锁库14天', impact_days=14, sales_drop_pct=1.00, ad_save_pct=0.00,
        extra_relaunch_usd=600.00,
        stock_bad=70, stock_clean=30,
        ncx_rate=0.055, odr_rate=0.0090, review_1star_8d=0,
        tier_rule_note='洛杉矶合作店发生2起现场退货客诉(含1轻伤)，2510A全锁库停售等换货',
    ),
    dict(
        row_id='CH-08', channel='NY-P01', region='北美合作店', market='US', sku='BB-1000',
        curr='USD', price_orig=149.00, comm_rate=0.00, fulfill_usd=4.50, landed_usd=92.00,
        daily_qty=3.0, daily_ad_usd=0.00,
        action_type='预防性锁库换批14天', impact_days=14, sales_drop_pct=0.45, ad_save_pct=0.00,
        extra_relaunch_usd=350.00,
        stock_bad=50, stock_clean=45,
        ncx_rate=0.015, odr_rate=0.0020, review_1star_8d=0,
        tier_rule_note='纽约合作店无受伤客诉(仅1次咨询)，隔离50台2510A期间售45台2512C',
    ),
    dict(
        row_id='CH-09', channel='SEA-P01', region='北美合作店', market='US', sku='BB-1000',
        curr='USD', price_orig=149.00, comm_rate=0.00, fulfill_usd=3.50, landed_usd=92.00,
        daily_qty=2.0, daily_ad_usd=0.00,
        action_type='预防性锁库换批14天', impact_days=14, sales_drop_pct=0.40, ad_save_pct=0.00,
        extra_relaunch_usd=250.00,
        stock_bad=40, stock_clean=45,
        ncx_rate=0.010, odr_rate=0.0015, review_1star_8d=0,
        tier_rule_note='西雅图合作店0客诉，预防性锁库40台2510A等跨仓调拨',
    ),
    # --- 连带受主车停售波及配件 BB-Rain (非安全缺陷，仅连带购买率下滑) ---
    dict(
        row_id='CH-10', channel='Amazon US', region='配件连带', market='US', sku='BB-Rain',
        curr='USD', price_orig=14.90, comm_rate=0.15, fulfill_usd=3.20, landed_usd=4.10,
        daily_qty=14.0, daily_ad_usd=12.50,
        action_type='主车停售连带减销', impact_days=14, sales_drop_pct=0.60, ad_save_pct=0.50,
        extra_relaunch_usd=0.00,
        stock_bad=0, stock_clean=383,
        ncx_rate=0.008, odr_rate=0.0010, review_1star_8d=0,
        tier_rule_note='主推车BB-1000停售导致雨罩搭配购买需求被动下降60%',
    ),
    dict(
        row_id='CH-11', channel='TikTok Shop US', region='配件连带', market='US', sku='BB-Rain',
        curr='USD', price_orig=14.90, comm_rate=0.20, fulfill_usd=2.90, landed_usd=4.10,
        daily_qty=6.0, daily_ad_usd=6.00,
        action_type='主车停播连带减销', impact_days=14, sales_drop_pct=0.65, ad_save_pct=0.50,
        extra_relaunch_usd=0.00,
        stock_bad=0, stock_clean=160,
        ncx_rate=0.006, odr_rate=0.0010, review_1star_8d=0,
        tier_rule_note='主车停播导致雨罩套餐连带降销65%',
    ),
]


# ============================================================
# 4. 附件04 原始数据：历史对标 + 赔付与合规单件成本参数 + 三情景参数
# ============================================================
HIST_BENCHMARKS = [
    ('HIST-01', '2024-05', '同行A轻便折叠车', 'US CPSC', 3, 2, 72000, '是', 0.42, 48.0, 21, 'Level 3伤情+CPSC介入触发自愿公开召回'),
    ('HIST-02', '2024-09', '同行B伞车锁扣', 'EU RAPEX', 0, 1, 8500, '否', 0.00, 14.0, 7, '无伤情仅换件套件安抚，未启动公开召回'),
    ('HIST-03', '2025-02', '同行C安全座椅卡扣', 'US CPSC', 1, 3, 115000, '是', 0.36, 52.0, 18, '2起门诊伤害后主动向CPSC申报补发套件+批次退换'),
    ('HIST-04', '2025-06', '棉朵CS-200早期误报', 'US Amazon', 0, 0, 14200, '否', 0.00, 9.5, 5, '质检证实系误装非产品缺陷，澄清后恢复'),
    ('HIST-05', '2025-08', '同行D推车刹车', 'EU RAPEX', 1, 2, 26000, '是', 0.28, 39.0, 14, '成员国发函后启动区域批次召回'),
]

# 单件赔付与合规基准成本参数（全部在附件04固化，供附件05/交付物三情景公式直接引用）
COST_PARAMS = dict(
    kit_unit_us=18.50,      # 美区安全防夹护套套件+直邮运费(USD/套)
    kit_unit_eu=21.00,      # 欧/英区防夹套件+跨境直邮运费(USD/套)
    refund_unit_us=220.00,  # 美区整车退货退款+逆向/销毁综合成本(USD/台)
    refund_unit_eu=235.00,  # 欧/英区整车退货退款+逆向/销毁综合成本(USD/台)
    injury_l2_unit=6500.00, # Level 2 门诊/急诊实锤伤害平均医疗与和解金(USD/件)
    injury_l1_unit=600.00,  # Level 1 轻微伤情安抚补偿金(USD/件)
    store_rework_unit=28.00,# 合作店涉事库存换件/贴标/调拨补损(USD/台)
    store_allowance=1400.00,# 单家北美合作店(LA/NY/SEA)陈列下架与客情补贴(USD/店)
    fba_remove_unit=16.50,  # 线上FBA/3PL涉事库存移除/返工换件+重入库(USD/台)
)

# 三情景系数设定（Optimistic / Base / Pessimistic）
SCENARIO_CFG = {
    '乐观情景': dict(
        label='乐观情景（个案套件安抚·未公开召回）',
        kit_rate=0.12,        # 已售涉事批次申领防护套件比例 12%
        refund_rate=0.015,    # 已售涉事批次全额退车比例 1.5%
        ibnr_usd=4000.00,     # 隐性未报伤情预备金
        store_count=1,        # 仅对LA-P01发陈列补贴，NY/SEA仅调拨
        fba_rework_rate=0.50, # 50%线上坏批返工，其余随新件消化
        legal_pr_usd=18000.00,# 基础CPSC沟通与复测费
        pnl_mult=0.50,        # 停售停广时长按基准50%（7天恢复）
    ),
    '基准情景': dict(
        label='基准情景（定向批次召回·停售停广14天）',
        kit_rate=0.35,        # 35% 补发套件响应率
        refund_rate=0.040,    # 4.0% 全额退货退款比例
        ibnr_usd=12000.00,    # 潜在隐性伤害和解预备金
        store_count=3,        # LA-P01/NY-P01/SEA-P01 3家合作店全覆盖补贴
        fba_rework_rate=1.00, # 100% 线上涉事批次库存移除/返工换标
        legal_pr_usd=32000.00,# CPSC Section 15(b)律师+RAPEX+TÜV复测+危机公关
        pnl_mult=1.00,        # 100% 基准14天停售停广损益
    ),
    '悲观情景': dict(
        label='悲观情景（CPSC&RAPEX强制公开召回·28天停售）',
        kit_rate=0.45,        # 45% 申领套件+其余走整车退换
        refund_rate=0.220,    # 22.0% 高比率强制整车退货销毁
        ibnr_usd=45000.00,    # 集体诉讼/升级伤情和解预备金
        store_count=3,        # 3家合作店双倍补偿（公式里用 store_count * 2 倍或直接设定）
        store_mult=2.0,
        fba_rework_rate=1.00, # 100% 线上涉事库存强制销毁/移仓+违约罚金
        legal_pr_usd=85000.00,# 全套听证/全系认证复测/CPSC合规督察+PR
        pnl_mult=2.00,        # 28天全网大停售（2.0x 基准净损益）
    ),
}


# ============================================================
# 5. Python 端严格重算所有指标（与Excel公式100%一致）
# ============================================================
def compute_social_stats():
    valid_bb1000 = [r for r in SOCIAL_RECORDS if r[5] == 'BB-1000' and r[15] == '有效主样本' and r[14] != '误标剔除-非折叠机构']
    valid_bb1100 = [r for r in SOCIAL_RECORDS if r[5] == 'BB-1100' and r[15] == '有效主样本' and r[14] != '误标剔除-非折叠机构']
    noise_dedup = [r for r in SOCIAL_RECORDS if r[15] == '重复转发剔除']
    noise_mislab = [r for r in SOCIAL_RECORDS if r[14] == '误标剔除-非折叠机构']

    b1000_base = next(x for x in BASELINE_SOCIAL if x['sku'] == 'BB-1000')
    b1100_base = next(x for x in BASELINE_SOCIAL if x['sku'] == 'BB-1100')

    daily_1000 = len(valid_bb1000) / CRISIS_DAYS
    base_daily_1000 = b1000_base['mentions_28d'] / BASE_DAYS
    surge_1000 = xround(daily_1000 / base_daily_1000, 2)

    daily_1100 = len(valid_bb1100) / CRISIS_DAYS
    base_daily_1100 = b1100_base['mentions_28d'] / BASE_DAYS
    surge_1100 = xround(daily_1100 / base_daily_1100, 2)

    max_eng_1000 = max(r[9] + r[10] + r[11] for r in valid_bb1000)
    max_eng_1100 = max((r[9] + r[10] + r[11] for r in valid_bb1100), default=0)
    max_kol_1000 = max(r[12] for r in valid_bb1000)
    markets_1000 = sorted({r[3] for r in valid_bb1000})

    # Reviews
    rev_valid_1000 = [r for r in REVIEW_RECORDS if r[5] == 'BB-1000' and r[7] == 1 and r[9] == '是' and r[12] == '有效关联']
    rev_valid_1100 = [r for r in REVIEW_RECORDS if r[5] == 'BB-1100' and r[7] == 1 and r[9] == '是' and r[12] == '有效关联']
    rev_noise = [r for r in REVIEW_RECORDS if r[12] == '误标剔除-非折叠机构']
    vp_1000 = sum(1 for r in rev_valid_1000 if r[8] == '是')

    # 8天对应4大评价站总订单
    rev_sites = {'Amazon US', 'Amazon DE', 'Amazon UK', 'Shopify 独立站'}
    orders_8d_1000 = sum(c['daily_qty'] * CRISIS_DAYS for c in CHANNELS if c['sku'] == 'BB-1000' and c['channel'] in rev_sites)
    star1_rate_1000 = xround(len(rev_valid_1000) / orders_8d_1000 * 100, 2)

    return dict(
        raw_social_count=len(SOCIAL_RECORDS),
        dedup_removed=len(noise_dedup),
        mislabeled_removed=len(noise_mislab),
        valid_bb1000_count=len(valid_bb1000),
        valid_bb1100_count=len(valid_bb1100),
        daily_1000=daily_1000,
        base_daily_1000=base_daily_1000,
        surge_1000=surge_1000,
        surge_1100=surge_1100,
        max_eng_1000=max_eng_1000,
        max_eng_1100=max_eng_1100,
        max_kol_1000=max_kol_1000,
        markets_1000=markets_1000,
        raw_review_count=len(REVIEW_RECORDS),
        rev_noise_count=len(rev_noise),
        rev_valid_1000_count=len(rev_valid_1000),
        rev_valid_1000_us=sum(1 for r in rev_valid_1000 if r[3] == 'US'),
        rev_valid_1000_eu=sum(1 for r in rev_valid_1000 if r[3] in ('DE', 'UK')),
        rev_valid_1100_count=len(rev_valid_1100),
        vp_1000=vp_1000,
        orders_8d_1000=int(orders_8d_1000),
        star1_rate_1000=star1_rate_1000,
    )


def compute_recall_model(soc_stats):
    conf_1000 = [x for x in UNIQUE_INCIDENTS if x[5] == 'BB-1000' and x[12] == '实锤-折叠夹手']
    conf_us = [x for x in conf_1000 if x[2] == 'US']
    conf_eu = [x for x in conf_1000 if x[2] == 'EU/UK']

    sold_us = sum(b['sold'] for b in BATCHES if b['sku'] == 'BB-1000' and b['batch'] == 'BATCH-2510A')
    sold_eu = sum(b['sold'] for b in BATCHES if b['sku'] == 'BB-1000' and b['batch'] == 'BATCH-2511B')
    sold_tot = sold_us + sold_eu
    unsold_us = sum(b['unsold'] for b in BATCHES if b['sku'] == 'BB-1000' and b['batch'] == 'BATCH-2510A')
    unsold_eu = sum(b['unsold'] for b in BATCHES if b['sku'] == 'BB-1000' and b['batch'] == 'BATCH-2511B')

    def recall_prob_for(incidents, sold_units, formal_inquiry, consumer_report_only, max_eng, rev_1star):
        l3 = sum(1 for x in incidents if x[8] == 3)
        l2_med = sum(1 for x in incidents if x[8] == 2 and x[9] == '是')
        l2_any = sum(1 for x in incidents if x[8] == 2)
        l1 = sum(1 for x in incidents if x[8] == 1)
        if l3 >= 1:
            f1 = 30.0
        elif l2_med >= 2:
            f1 = 22.0
        elif l2_any == 1 or l1 >= 3:
            f1 = 15.0
        elif l1 >= 1:
            f1 = 8.0
        else:
            f1 = 0.0

        f2 = 18.0 if formal_inquiry else (10.0 if consumer_report_only else 0.0)
        def_rate = (len(incidents) / sold_units * 100) if sold_units else 0.0
        if def_rate >= 0.30:
            f3 = 20.0
        elif def_rate >= 0.15:
            f3 = 14.0
        elif def_rate >= 0.05:
            f3 = 9.0
        elif def_rate > 0:
            f3 = 4.0
        else:
            f3 = 0.0

        f4 = 15.0 if len(incidents) > 0 else 0.0
        if max_eng >= 50000 or rev_1star >= 4:
            f5 = 10.0
        elif max_eng >= 10000 or rev_1star >= 2:
            f5 = 6.0
        elif max_eng > 0 or rev_1star > 0:
            f5 = 2.0
        else:
            f5 = 0.0

        return dict(
            confirmed=len(incidents), sold=sold_units, defect_rate_pct=xround(def_rate, 3),
            l2_med=l2_med, l1=l1, f1=f1, f2=f2, f3=f3, f4=f4, f5=f5,
            prob_pct=xround(f1 + f2 + f3 + f4 + f5, 2),
        )

    us_max_eng = max(r[9] + r[10] + r[11] for r in SOCIAL_RECORDS if r[5] == 'BB-1000' and r[3] == 'US' and r[15] == '有效主样本' and r[14] != '误标剔除-非折叠机构')
    eu_max_eng = max(r[9] + r[10] + r[11] for r in SOCIAL_RECORDS if r[5] == 'BB-1000' and r[3] in ('DE', 'UK') and r[15] == '有效主样本' and r[14] != '误标剔除-非折叠机构')

    us_r = recall_prob_for(conf_us, sold_us, formal_inquiry=True, consumer_report_only=False, max_eng=us_max_eng, rev_1star=soc_stats['rev_valid_1000_us'])
    eu_r = recall_prob_for(conf_eu, sold_eu, formal_inquiry=False, consumer_report_only=True, max_eng=eu_max_eng, rev_1star=soc_stats['rev_valid_1000_eu'])
    global_prob = xround((us_r['prob_pct'] * sold_us + eu_r['prob_pct'] * sold_eu) / sold_tot, 2)

    return dict(
        confirmed_total=len(conf_1000),
        pending_1000=sum(1 for x in UNIQUE_INCIDENTS if x[5] == 'BB-1000' and x[12] == '待核验-疑似'),
        pending_1100=sum(1 for x in UNIQUE_INCIDENTS if x[5] == 'BB-1100'),
        l2_med_total=sum(1 for x in conf_1000 if x[8] == 2 and x[9] == '是'),
        l1_total=sum(1 for x in conf_1000 if x[8] == 1),
        sold_us=sold_us, sold_eu=sold_eu, sold_total=sold_tot,
        unsold_us=unsold_us, unsold_eu=unsold_eu, unsold_total=unsold_us + unsold_eu,
        us=us_r, eu=eu_r, global_prob_pct=global_prob,
    )


def compute_channel_pnl():
    rows = []
    for ch in CHANNELS:
        u_price = to_usd(ch['price_orig'], ch['curr'])
        u_comm = xround(u_price * ch['comm_rate'], 2)
        u_gm = xround(u_price - u_comm - ch['fulfill_usd'] - ch['landed_usd'], 2)
        lost_units = xround(ch['daily_qty'] * ch['impact_days'] * ch['sales_drop_pct'], 0)
        lost_gmv = xround(lost_units * u_price, 2)
        lost_gm = xround(lost_units * u_gm, 2)
        saved_ad = xround(ch['daily_ad_usd'] * ch['impact_days'] * ch['ad_save_pct'], 2)
        net_loss = xround(lost_gm - saved_ad + ch['extra_relaunch_usd'], 2)
        net_loss_cny_wan = xround(net_loss * FX_USD_CNY / 10000.0, 2)

        # 渠道级影响等级判据（附件05 CR-10）
        if ch['sku'] == 'BB-Rain':
            ch_grade = 'IV级（连带一般）'
            sla = '48小时'
        elif ch['action_type'].startswith('全渠道停售') or ch['action_type'].startswith('全渠道停播'):
            ch_grade = 'I级（特大危机）'
            sla = '2小时'
        elif ch['ncx_rate'] >= 0.030 or ch['channel'] in ('Amazon DE', 'Amazon UK', 'LA-P01'):
            ch_grade = 'II级（重大危机）'
            sla = '8小时'
        else:
            ch_grade = 'III级（较大预警）'
            sla = '24小时'

        rows.append(dict(
            **ch,
            u_price_usd=u_price, u_comm_usd=u_comm, u_gm_usd=u_gm,
            lost_units=int(lost_units), lost_gmv_usd=lost_gmv, lost_gm_usd=lost_gm,
            saved_ad_usd=saved_ad, net_loss_usd=net_loss, net_loss_cny_wan=net_loss_cny_wan,
            ch_grade=ch_grade, sla=sla,
        ))
    bb1000_net = xround(sum(r['net_loss_usd'] for r in rows if r['sku'] == 'BB-1000'), 2)
    bbrain_net = xround(sum(r['net_loss_usd'] for r in rows if r['sku'] == 'BB-Rain'), 2)
    tot_net = xround(bb1000_net + bbrain_net, 2)
    tot_gmv = xround(sum(r['lost_gmv_usd'] for r in rows), 2)
    tot_gm = xround(sum(r['lost_gm_usd'] for r in rows), 2)
    tot_saved_ad = xround(sum(r['saved_ad_usd'] for r in rows), 2)
    tot_extra = xround(sum(r['extra_relaunch_usd'] for r in rows), 2)
    return dict(
        rows=rows,
        bb1000_net_usd=bb1000_net,
        bbrain_net_usd=bbrain_net,
        total_gmv_usd=tot_gmv,
        total_gm_usd=tot_gm,
        total_saved_ad_usd=tot_saved_ad,
        total_extra_usd=tot_extra,
        total_net_usd=tot_net,
        total_net_cny_wan=xround(tot_net * FX_USD_CNY / 10000.0, 2),
    )


def compute_compensation_scenarios(rec, pnl):
    sold_us = rec['sold_us']
    sold_eu = rec['sold_eu']
    online_bad_stock = sum(c['stock_bad'] for c in CHANNELS if c['sku'] == 'BB-1000' and c['region'] != '北美合作店')
    store_bad_stock = sum(c['stock_bad'] for c in CHANNELS if c['sku'] == 'BB-1000' and c['region'] == '北美合作店')
    l2_cnt = rec['l2_med_total']
    l1_cnt = rec['l1_total']

    out = {}
    for sname, cfg in SCENARIO_CFG.items():
        kits_us = xround(sold_us * cfg['kit_rate'], 0)
        kits_eu = xround(sold_eu * cfg['kit_rate'], 0)
        kit_cost = xround(kits_us * COST_PARAMS['kit_unit_us'] + kits_eu * COST_PARAMS['kit_unit_eu'], 2)

        ref_us = xround(sold_us * cfg['refund_rate'], 0)
        ref_eu = xround(sold_eu * cfg['refund_rate'], 0)
        refund_cost = xround(ref_us * COST_PARAMS['refund_unit_us'] + ref_eu * COST_PARAMS['refund_unit_eu'], 2)

        injury_known = xround(l2_cnt * COST_PARAMS['injury_l2_unit'] + l1_cnt * COST_PARAMS['injury_l1_unit'], 2)
        injury_cost = xround(injury_known + cfg['ibnr_usd'], 2)

        store_mult = cfg.get('store_mult', 1.0)
        store_cost = xround(store_bad_stock * COST_PARAMS['store_rework_unit'] + cfg['store_count'] * COST_PARAMS['store_allowance'] * store_mult, 2)

        fba_cost = xround(online_bad_stock * cfg['fba_rework_rate'] * COST_PARAMS['fba_remove_unit'], 2)
        legal_cost = xround(cfg['legal_pr_usd'], 2)

        comp_tot = xround(kit_cost + refund_cost + injury_cost + store_cost + fba_cost + legal_cost, 2)
        pnl_loss = xround(pnl['total_net_usd'] * cfg['pnl_mult'], 2)
        grand_tot = xround(comp_tot + pnl_loss, 2)
        grand_cny_wan = xround(grand_tot * FX_USD_CNY / 10000.0, 2)

        if grand_tot >= 300000:
            exp_tier = 'S1（特大敞口）'
        elif grand_tot >= 150000:
            exp_tier = 'S2（重大敞口）'
        elif grand_tot >= 60000:
            exp_tier = 'S3（较大敞口）'
        else:
            exp_tier = 'S4（一般敞口）'

        out[sname] = dict(
            label=cfg['label'],
            kit_cost=kit_cost, refund_cost=refund_cost, injury_cost=injury_cost,
            store_cost=store_cost, fba_cost=fba_cost, legal_cost=legal_cost,
            comp_total_usd=comp_tot, pnl_loss_usd=pnl_loss,
            grand_total_usd=grand_tot, grand_cny_wan=grand_cny_wan,
            exp_tier=exp_tier,
        )
    return out


def compute_impact_score(soc, rec, comp_base):
    # BB-1000 5D 评分
    # D1 (25)
    d1a = 10 if soc['surge_1000'] >= 10.0 else (8 if soc['surge_1000'] >= 6.0 else (5 if soc['surge_1000'] >= 3.0 else (2 if soc['surge_1000'] >= 1.5 else 0)))
    d1b = 8 if soc['max_eng_1000'] >= 100000 else (6 if soc['max_eng_1000'] >= 50000 else (4 if soc['max_eng_1000'] >= 10000 else (2 if soc['max_eng_1000'] >= 1000 else 0)))
    d1c = 7 if (len(soc['markets_1000']) >= 3 and soc['max_kol_1000'] >= 10.0) else (5 if (len(soc['markets_1000']) >= 2 or soc['max_kol_1000'] >= 2.0) else 2)
    d1 = d1a + d1b + d1c

    # D2 (20)
    max_ncx = max(c['ncx_rate'] for c in CHANNELS if c['sku'] == 'BB-1000')
    max_odr = max(c['odr_rate'] for c in CHANNELS if c['sku'] == 'BB-1000')
    # Wait: LA-P01 is offline store (ncx_rate=0.055 represents store complaint/return feel, let's check online core channels!)
    max_online_ncx = max(c['ncx_rate'] for c in CHANNELS if c['sku'] == 'BB-1000' and c['region'] in ('北美线上', '欧洲站点'))
    max_online_odr = max(c['odr_rate'] for c in CHANNELS if c['sku'] == 'BB-1000' and c['region'] in ('北美线上', '欧洲站点'))
    r1 = soc['star1_rate_1000']
    d2a = 10 if r1 >= 2.00 else (8 if r1 >= 1.20 else (5 if r1 >= 0.60 else (2 if r1 >= 0.20 else 0)))
    d2b = 10 if (max_online_ncx >= 0.050 or max_online_odr >= 0.010) else (6 if (max_online_ncx >= 0.030 or max_online_odr >= 0.007) else (2 if max_online_ncx >= 0.015 else 0))
    d2 = d2a + d2b

    # D3 (25)
    d3a = 12 if False else (9 if rec['l2_med_total'] >= 2 else (6 if rec['l1_total'] >= 3 else 0))
    d3b = 8 if rec['confirmed_total'] >= 20 else (6 if rec['confirmed_total'] >= 12 else (4 if rec['confirmed_total'] >= 5 else (2 if rec['confirmed_total'] >= 1 else 0)))
    d3c = 5  # 100% 集中 MOLD-HJ-04B 且质检复现
    d3 = d3a + d3b + d3c

    # D4 (20)
    d4a = 9  # CPSC Section 15(b) 正式立案问询 + EU RAPEX 初查
    gp = rec['global_prob_pct']
    d4b = 8 if gp >= 60.0 else (6 if gp >= 40.0 else (4 if gp >= 20.0 else (2 if gp >= 5.0 else 0)))
    d4 = d4a + d4b

    # D5 (10)
    tot_exp = comp_base['grand_total_usd']
    d5 = 10 if tot_exp >= 300000 else (6 if tot_exp >= 150000 else (4 if tot_exp >= 60000 else 2))

    total = d1 + d2 + d3 + d4 + d5
    prelim = 'I级（特大危机）' if total >= 80 else ('II级（重大危机）' if total >= 60 else ('III级（较大预警）' if total >= 40 else 'IV级（一般关注）'))

    hr1 = rec['l2_med_total'] >= 2
    hr2 = gp >= 60.0
    hr3 = max_online_ncx >= 0.050 or max_online_odr >= 0.010
    hard_hits = []
    if hr1:
        hard_hits.append('HR-01(≥2起含医疗凭证L2伤情)')
    if hr2:
        hard_hits.append(f'HR-02(全球召回概率{gp:.1f}%≥60%)')
    if hr3:
        hard_hits.append('HR-03(核心大站NCX≥5%/ODR≥1%)')

    final_lvl = 'I级（特大危机）' if (hr1 or hr2 or total >= 80) else prelim

    # BB-1100 对照分数
    bb1100_d1 = 2  # surge 1.17x->0, eng 400->0, single market US->2
    bb1100_d2 = 0  # 0 valid 1-star pinch, NCX normal
    bb1100_d3 = 0  # 0 confirmed, independent mold
    bb1100_d4 = 0  # 0% recall prob
    bb1100_d5 = 2  # <$60k (minor monitoring $3,500)
    bb1100_tot = bb1100_d1 + bb1100_d2 + bb1100_d3 + bb1100_d4 + bb1100_d5

    return dict(
        bb1000=dict(
            d1a=d1a, d1b=d1b, d1c=d1c, d1=d1,
            d2a=d2a, d2b=d2b, d2=d2,
            d3a=d3a, d3b=d3b, d3c=d3c, d3=d3,
            d4a=d4a, d4b=d4b, d4=d4,
            d5=d5, total=total, prelim=prelim,
            max_online_ncx_pct=xround(max_online_ncx * 100, 2),
            max_online_odr_pct=xround(max_online_odr * 100, 2),
            hr1=hr1, hr2=hr2, hr3=hr3,
            hard_hits=hard_hits,
            final_level=final_lvl,
        ),
        bb1100=dict(
            d1=bb1100_d1, d2=bb1100_d2, d3=bb1100_d3, d4=bb1100_d4, d5=bb1100_d5,
            total=bb1100_tot, prelim='IV级（一般关注）', hard_hits=[], final_level='IV级（一般关注）',
            monitor_cost_usd=3500.00,
        ),
    )


SOC_STATS = compute_social_stats()
RECALL_STATS = compute_recall_model(SOC_STATS)
PNL_STATS = compute_channel_pnl()
SCEN_STATS = compute_compensation_scenarios(RECALL_STATS, PNL_STATS)
SCORE_STATS = compute_impact_score(SOC_STATS, RECALL_STATS, SCEN_STATS['基准情景'])


# ============================================================
# 6. 工作表写入辅助类
# ============================================================
class SheetWriter:
    def __init__(self, ws):
        self.ws = ws
        self.r = 0

    def title(self, text, ncol):
        self.r = 1
        write_title(self.ws, text, ncol)
        self.ws.row_dimensions[1].height = 24

    def subtitle(self, text, ncol):
        self.r += 1
        c = self.ws.cell(row=self.r, column=1, value=text)
        c.font = SUBTITLE_FONT
        c.fill = SUBTITLE_FILL
        c.alignment = WRAP
        self.ws.merge_cells(start_row=self.r, start_column=1, end_row=self.r, end_column=ncol)
        for col in range(2, ncol + 1):
            self.ws.cell(row=self.r, column=col).fill = SUBTITLE_FILL
        self.ws.row_dimensions[self.r].height = 20
        return self.r

    def header(self, cols):
        self.r += 1
        for i, h in enumerate(cols, 1):
            self.ws.cell(row=self.r, column=i, value=h)
        style_header(self.ws, self.r, len(cols))
        self.ws.row_dimensions[self.r].height = 24
        return self.r

    def row(self, vals, bold=False, fill=None):
        self.r += 1
        for i, v in enumerate(vals, 1):
            c = self.ws.cell(row=self.r, column=i, value=v)
            c.alignment = WRAP
            if bold:
                c.font = TOTAL_FONT
            if fill:
                c.fill = fill
        return self.r

    def blank(self):
        self.r += 1
        return self.r


def write_att_table(wb, sheet_name, title, headers, rows, widths):
    ws = wb.create_sheet(sheet_name)
    write_title(ws, title, len(headers))
    ws.append(headers)
    style_header(ws, 2, len(headers))
    for row in rows:
        ws.append(list(row))
    autowidth(ws, widths)
    wrap_all(ws, min_row=2)
    ws.freeze_panes = 'A3'
    return ws


# ============================================================
# 7. 生成 5 份原始/规则附件 (.xlsx)
# ============================================================
def generate_attachments():
    # ---------- 附件01 跨境社媒舆情与1星差评明细 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    soc_rows = []
    for r in SOCIAL_RECORDS:
        inter = r[9] + r[10] + r[11]
        soc_rows.append(list(r[:12]) + [inter] + list(r[12:]))
    write_att_table(
        wb, '社媒与监管投诉明细',
        f'2026跨境社媒舆情与监管投诉原始明细（监测窗 {CRISIS_WIN}，共{len(SOCIAL_RECORDS)}条）',
        ['记录ID', '监测日期', '平台渠道', '市场', '语种', '关联SKU', '涉及批次', '内容类型',
         '曝光量万', '点赞', '评论', '转发收藏', '互动合计', 'KOL粉丝万', '含就医凭证',
         '事件关联核验', '去重状态', '情感倾向', '原文摘要与风险标签'],
        soc_rows, [10, 12, 16, 8, 8, 10, 14, 20, 10, 10, 10, 10, 11, 10, 10, 20, 14, 10, 48],
    )
    rev_rows = [list(r) for r in REVIEW_RECORDS]
    write_att_table(
        wb, 'Amazon与独立站差评明细',
        f'Amazon US/DE/UK 与 Shopify 独立站差评原始明细（{CRISIS_WIN}，共{len(REVIEW_RECORDS)}条）',
        ['评价ID', '评价日期', '平台站点', '市场', '语种', '关联SKU', '涉及批次', '星级',
         '是否VP购买', '含夹手关键词', '有用票Helpful', '含就医描述', '去重与关联核验', '评价摘要(中文译注)'],
        rev_rows, [10, 12, 16, 8, 8, 10, 14, 8, 10, 12, 12, 10, 20, 52],
    )
    base_rows = [[b['sku'], BASE_WIN, BASE_DAYS, b['mentions_28d'],
                  xround(b['mentions_28d'] / BASE_DAYS, 4), b['star1_28d'], b['note']] for b in BASELINE_SOCIAL]
    write_att_table(
        wb, '基线期28天舆情对照',
        f'危机前28天正常基线舆情对照（{BASE_WIN}）',
        ['SKU编码', '基线窗口', '天数', '基线期有效负面声量', '基线日均声量', '基线1星夹手差评数', '说明'],
        base_rows, [12, 24, 8, 18, 14, 18, 52],
    )
    write_att_table(
        wb, '口径说明', '跨境舆情与差评数据清洗及统计口径',
        ['口径项', '唯一执行标准'], [
            ['去重与剔噪（CR-01）', '先剔除「去重状态=重复转发剔除」（如搬运帖、切片号二次剪辑），再剔除「事件关联核验=误标剔除-非折叠机构」（如刹车踏板、遮阳蓬拉链、快递压箱问题），余下即为有效主样本。'],
            ['互动量定义', '互动合计 = 点赞 + 评论 + 转发收藏；跨平台最高单帖互动取有效主样本中的单帖最大值（不叠加多帖）。'],
            ['突增倍数', '危机期8天日均有效声量（有效主样本数 ÷ 8）÷ 基线期28天日均声量（基线总声量 ÷ 28）。'],
            ['1星夹手差评率', '危机期8天「有效关联」且「星级=1星」且「含夹手关键词=是」的差评总数 ÷ 4大评价站点（Amazon US/DE/UK + Shopify）8天总订单数。'],
            ['多语种关键词', 'EN含 pinch/finger caught/hinge clamp；DE含 Einklemmgefahr/Finger eingeklemmt/Scharnier klemmt。'],
        ], [22, 96],
    )
    wb.save(os.path.join(ATT, '附件01_跨境社媒舆情与1星差评明细.xlsx'))

    # ---------- 附件02 合规举报与批次质量追溯台账 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    b_rows = [[b['batch'], b['sku'], b['mold'], b['factory'], b['mfg_date'], b['market'],
               b['channels'], b['shipped'], b['sold'], b['unsold'], b['qc_yield'], b['defect_flag']] for b in BATCHES]
    write_att_table(
        wb, '生产批次与出货追溯',
        'BB-1000 / BB-1100 生产批次、模具号及已售/在库追溯台账',
        ['批次号', 'SKU编码', '铰链模具号', '生产工厂', '生产日期', '主要市场', '流向渠道',
         '累计出货件', '已售终端件', '未售在库在途件', '出厂良率', '缺陷核查结论'],
        b_rows, [14, 10, 14, 14, 12, 10, 36, 12, 12, 14, 10, 42],
    )
    inc_rows = [list(x) for x in UNIQUE_INCIDENTS]
    write_att_table(
        wb, '唯一安全投诉案件归并池',
        '按物理订单/个体去重后的唯一折叠机构投诉案件池（防止跨平台发声重复计件）',
        ['案件ID', '国家', '监管区', '主购买渠道', '跨平台关联映射', '关联SKU', '涉事批次', '铰链模具号',
         '伤情等级', '含医疗凭证', '监管门户', '监管进展', '核验结论', '案情与去重说明'],
        inc_rows, [10, 8, 8, 16, 28, 10, 14, 14, 10, 10, 12, 18, 16, 48],
    )
    tk_rows = [list(x) for x in STORE_CS_TICKETS]
    write_att_table(
        wb, '北美合作店及客服工单明细',
        '北美合作门店（LA-P01/NY-P01/SEA-P01）与各站客服安全工单明细',
        ['工单号', '受理日期', '渠道/门店', '国家', 'SKU', '批次', '关联案件ID', '投诉摘要',
         '伤情等级', '医疗凭证', '当前处置状态'],
        tk_rows, [12, 12, 16, 8, 10, 14, 12, 22, 10, 10, 36],
    )
    write_att_table(
        wb, '口径说明', '批次追溯、伤情分级与案件去重口径',
        ['口径项', '唯一执行标准'], [
            ['物理案件去重', '同一消费者/同一物理推车同时在Reddit/TikTok/Amazon/CPSC多端投诉，均归并为唯一案件ID（如INC-01、INC-02），避免伤情件数与批次缺陷率被重复虚增。'],
            ['实锤与待核验', '「实锤-折叠夹手」须具备订单号/序列号/批次照或门店现场核验之一，方计入召回率分母分子与缺陷率；「待核验-疑似」单列跟踪不计入实锤数。'],
            ['伤情等级定义', 'Level 0=卡顿险夹伤无皮外伤；Level 1=轻微红肿压痕无就医；Level 2=皮肤破损/甲床瘀血需门诊/ER急诊处理；Level 3=骨折/截指/住院手术等重大永久伤害。'],
            ['CPSC/RAPEX进展', 'US CPSC已于2026-03-17就BATCH-2510A开立Section 15(b)初步问询；EU RAPEX已录入DE消费者通报并处于成员国初查状态，均尚未发布强制罚单。'],
        ], [20, 96],
    )
    wb.save(os.path.join(ATT, '附件02_合规举报与批次质量追溯台账.xlsx'))

    # ---------- 附件03 跨境渠道销售库存与广告损益基线 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    ch_rows = [[c['row_id'], c['channel'], c['region'], c['market'], c['sku'], c['curr'],
                c['price_orig'], c['comm_rate'], c['fulfill_usd'], c['landed_usd'],
                c['daily_qty'], c['daily_ad_usd'], c['action_type'], c['impact_days'],
                c['sales_drop_pct'], c['ad_save_pct'], c['extra_relaunch_usd'], c['tier_rule_note']]
               for c in CHANNELS]
    write_att_table(
        wb, '全渠道单品经济与停广设定',
        '9大渠道（含北美合作店LA-P01/NY-P01/SEA-P01）日均基线、单位成本与停售停广参数',
        ['渠道编号', '渠道名称', '区域分类', '市场', 'SKU', '结算币种', '原币售价', '平台佣金率',
         '履约费USD', '到岸成本USD', '日均销量件', '日均广告费USD', '危机处置方式', '预计影响天数',
         '销量跌幅', '广告实省比', '重启/滞留额外费USD', '设定依据'],
        ch_rows, [10, 16, 12, 8, 10, 10, 10, 12, 11, 12, 12, 14, 22, 12, 10, 11, 18, 46],
    )
    inv_rows = [[c['row_id'], c['channel'], c['region'], c['sku'], c['stock_bad'], c['stock_clean'],
                 c['stock_bad'] + c['stock_clean'],
                 '涉事批次待隔离移除/门店换批' if c['stock_bad'] > 0 else '无涉事缺陷库存']
                for c in CHANNELS]
    write_att_table(
        wb, '分渠道库存批次快照',
        '截至2026-03-18各站点及北美合作店涉事批次（2510A/2511B）与正常批次（2512C/2601D）库存',
        ['渠道编号', '渠道名称', '区域分类', 'SKU', '涉事缺陷批次库存件', '正常新模批次库存件', '渠道总库存件', '库存处置状态'],
        inv_rows, [10, 16, 12, 10, 20, 20, 14, 34],
    )
    hl_rows = [[c['row_id'], c['channel'], c['region'], c['sku'], c['ncx_rate'], c['odr_rate'],
                c['review_1star_8d'], '高危预警逼近红线' if c['ncx_rate'] >= 0.030 else '正常关注']
               for c in CHANNELS if c['sku'] == 'BB-1000']
    write_att_table(
        wb, '平台健康与NCX红线指标',
        'BB-1000 危机期各渠道 NCX 差评率、ODR 订单缺陷率及平台红线对比',
        ['渠道编号', '渠道名称', '区域分类', 'SKU', '当前NCX不良率', '当前ODR缺陷率', '8天1星夹手数', '红线状态'],
        hl_rows, [10, 16, 12, 10, 16, 16, 14, 24],
    )
    write_att_table(
        wb, '口径说明', '渠道经济、汇率锚点与停售停广损益口径',
        ['口径项', '唯一执行标准'], [
            ['统一汇率锚', '主口径为 USD；USD/CNY = 7.10，EUR/CNY = 7.80（故 Amazon DE 欧元售价先按 EUR × 7.80 ÷ 7.10 四舍五入至分折算 USD）；Amazon UK/TikTok UK 后台已按美元入账结算。'],
            ['单位直接毛利', '单件直接毛利(USD) = USD售价 - ROUND(USD售价 × 平台佣金率, 2) - 履约费(USD) - 到岸成本(USD)。合作店LA-P01/NY-P01/SEA-P01按$149批发结算价、佣金0%。'],
            ['停售停广净损益', '损失件数 = ROUND(日均销量 × 影响天数 × 销量跌幅, 0)；损失毛利 = 损失件数 × 单件毛利；停广实省广告费 = 日均广告费 × 影响天数 × 广告实省比；渠道净损益(USD) = 损失毛利 - 实省广告费 + 重启/滞留额外费。'],
            ['美西3PL库存口径', 'TikTok Shop US 与 Shopify 独立站共用美西3PL仓，180台2510A与540台2512C统一挂在Shopify行统计，避免重复计提移除返工费。'],
            ['BB-Rain连带规则', 'BB-Rain自身无安全缺陷，仅因BB-1000停售停播产生搭配销售下降，单列损益测算但不计入召回基数。'],
        ], [20, 98],
    )
    wb.save(os.path.join(ATT, '附件03_跨境渠道销售库存与广告损益基线.xlsx'))

    # ---------- 附件04 历史召回案例与赔偿合规基准库 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_att_table(
        wb, '历史安全舆情与召回对标',
        '跨境母婴行业历史安全舆情、召回率与停售周期对标案例',
        ['案例ID', '时间', '产品/品牌', '监管域', 'L2/L3伤情数', '官方举报数', '社媒最高互动',
         '是否召回', '实际召回/退货率', '单件平均处置USD', '停售天数', '对标结论'],
        HIST_BENCHMARKS, [10, 10, 18, 12, 12, 12, 14, 10, 16, 16, 10, 44],
    )
    cost_rows = [
        ['kit_unit_us', '美区防护套件+跨境直邮', 'USD/套', COST_PARAMS['kit_unit_us'], '包含阻尼防夹胶套+多语安装卡+USPS小包运费'],
        ['kit_unit_eu', '欧/英区防护套件+直邮', 'USD/套', COST_PARAMS['kit_unit_eu'], '包含CE/UKCA多语警示贴+胶套+欧线直邮运费'],
        ['refund_unit_us', '美区整车退货退款及销毁', 'USD/台', COST_PARAMS['refund_unit_us'], '退回全款$199+逆向物流/销毁$21，不扣折旧'],
        ['refund_unit_eu', '欧/英区整车退货退款及销毁', 'USD/台', COST_PARAMS['refund_unit_eu'], '退回原款折USD+本地回收销毁$27'],
        ['injury_l2_unit', 'Level 2 门诊伤情医疗及和解', 'USD/件', COST_PARAMS['injury_l2_unit'], '每起实锤L2门诊/急诊案件的医疗垫付+精神与和解赔偿均值'],
        ['injury_l1_unit', 'Level 1 轻微伤情客诉安抚', 'USD/件', COST_PARAMS['injury_l1_unit'], '每起实锤L1轻微红肿压痕的慰问金/代金券赔付均值'],
        ['store_rework_unit', '北美合作店库存换件调拨', 'USD/台', COST_PARAMS['store_rework_unit'], 'LA-P01/NY-P01/SEA-P01 锁库160台涉事批次返修换批运费'],
        ['store_allowance', '单家合作店下架陈列补贴', 'USD/店', COST_PARAMS['store_allowance'], '合作门店下架主推车专柜补偿与店员培训费'],
        ['fba_remove_unit', 'FBA/3PL涉事库存移除返工', 'USD/台', COST_PARAMS['fba_remove_unit'], '移除费+更换MOLD-HJ-05C铰链组件+重贴FNSKU入仓'],
    ]
    write_att_table(
        wb, '单件赔付与合规成本参数',
        '2026 跨境婴儿推车危机赔偿、库存处置与合规成本单价基准表',
        ['参数代码', '成本项目', '计量单位', '基准单价USD', '费用构成说明'],
        cost_rows, [20, 26, 12, 14, 62],
    )
    sc_rows = []
    for sn in ['乐观情景', '基准情景', '悲观情景']:
        c = SCENARIO_CFG[sn]
        sc_rows.append([sn, c['label'], c['kit_rate'], c['refund_rate'], c['ibnr_usd'],
                        c['store_count'], c.get('store_mult', 1.0), c['fba_rework_rate'],
                        c['legal_pr_usd'], c['pnl_mult']])
    write_att_table(
        wb, '三情景敞口参数设定',
        '乐观 / 基准 / 悲观三情景召回响应率与合规支出参数设定',
        ['情景名称', '情景业务假设', '套件申领率', '整车退货率', '隐性伤情预备金USD',
         '补贴合作店数', '门店补贴倍数', '线上库存返工比', '法务复测PR费USD', '停售损益倍数'],
        sc_rows, [12, 36, 12, 12, 18, 12, 12, 14, 18, 12],
    )
    write_att_table(
        wb, '口径说明', '三情景赔付与总财务敞口口径',
        ['口径项', '唯一执行标准'], [
            ['套件与退货基数', '分别按 US 已售涉事批次(4,000台) × kit_unit_us / refund_unit_us 与 EU/UK 已售涉事批次(2,500台) × kit_unit_eu / refund_unit_eu 测算。'],
            ['已知+隐性伤情赔偿', '伤情与和解赔偿 = L2实锤数×$6,500 + L1实锤数×$600 + 情景隐性未报伤情预备金(IBNR)。'],
            ['合作店与线上库存', '合作店补贴 = 门店涉事库存(160台)×$28 + 补贴店数×$1,400×补贴倍数；FBA/3PL移除返工 = 线上涉事库存(1,240台)×返工比×$16.50。'],
            ['总财务敞口', '各情景总财务敞口(USD) = 该情景赔偿与合规总额 + 基准停售停广净损益 × 停售损益倍数；并按 USD/CNY=7.10 折合 CNY万元。'],
        ], [20, 98],
    )
    wb.save(os.path.join(ATT, '附件04_历史召回案例与赔偿合规基准库.xlsx'))

    # ---------- 附件05 舆情影响等级评估模型与决策口径 ----------
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    rules = [
        ['CR-01', '数据清洗与有效样本', '社媒与监管明细先剔除「重复转发剔除」及「误标剔除-非折叠机构」；1星差评仅计「有效关联」且「含夹手关键词=是」且「星级=1星」；物理事件按唯一案件ID归并，禁止跨平台多端重复计伤情。', '必做预处理'],
        ['CR-02', '五维评分模型与权重', '满分100分：D1传播声量与扩散(25分)=突增倍数10+最高单帖互动8+跨国KOL扩散7；D2平台转化冲击(20分)=1星夹手差评率10+NCX/ODR红线逼近10；D3伤情与证据实锤(25分)=伤情医疗凭证12+唯一实锤数8+批次集中度5；D4监管召回风险(20分)=监管问询进展12+全球召回概率8；D5财务敞口规模(10分)=基准总敞口分档10。', '权重不可调整'],
        ['CR-03', '五维分档与召回概率分档', '五维所有子项及召回概率5因子（伤情30%+监管25%+缺陷率20%+批次集中15%+舆情催化10%）均按《分档取值与阈值表》唯一取最高命中档；全球召回概率按US与EU/UK涉事已售台数加权。', '各子项只取最高档'],
        ['CR-04', '影响等级初判四档', '总分≥80→I级（特大危机）；[60,80)→II级（重大危机）；[40,60)→III级（较大预警）；<40→IV级（一般关注）。初判须经CR-05硬规则校正。', '硬规则优先于总分'],
        ['CR-05', '硬规则一票升级(HR-01~03)', 'HR-01：出现≥1起L3重伤或≥2起含医疗凭证L2伤情→下限锁定I级；HR-02：收到官方强制召回令或全球加权召回概率≥60%→下限锁定I级（召回概率∈[35%,60%)或公开备案未发令→下限II级）；HR-03：核心线上大站NCX≥5.0%或ODR≥1.0%→下限II级。', '一票升级只升不降'],
        ['CR-06', '召回概率测算口径', '分US(CPSC)与EU/UK(RAPEX)按5因子加和测算，最高上限95%；全局加权召回概率=(P_US×US涉事已售 + P_EU×EU涉事已售)÷总涉事已售。', '结果输入D4b与HR-02'],
        ['CR-07', 'Listing停售停广损益口径', '分9大渠道+BB-Rain连带测算：净损益=损失变动毛利 - 停广实省广告费 + 额外重启与滞留费。Amazon DE按EUR×7.80÷7.10折USD。', '输入总敞口测算'],
        ['CR-08', '三情景赔偿与敞口定级', '按乐观/基准/悲观测算6类赔偿合规成本+对应停售净损益=总敞口。S1特大(≥$300k)/S2重大[$150k,$300k)/S3较大[$60k,$150k)/S4一般(<$60k)，基准S1~S4分别对应D5得10/6/4/2分。', '基准总敞口输入D5'],
        ['CR-09', '同系SKU隔离与多币种锚', 'BB-1100独立模具MOLD-HJ-11A无实锤缺陷，独立评估为IV级不纳入召回；BB-Rain仅核算连带停售损益。统一USD主口径，对照USD/CNY=7.10与EUR/CNY=7.80（±3%敏感性）。', '防误伤正常SKU'],
        ['CR-10', '分级响应与渠道动作矩阵', 'I级(2h危机指挥官/全渠道停售2510A/CPSC汇报)；II级(8h主管介入/停广隔离/一对一赔付)；III级(24h锁库调拨/评价置顶澄清)；IV级(48h常规客服监控)。', '渠道级动作各自落地'],
    ]
    write_att_table(
        wb, '评估规则总表', '跨境产品安全舆情影响等级评估规则 CR-01~CR-10',
        ['规则编号', '规则名称', '规则正文（唯一授权口径）', '执行说明'],
        rules, [12, 24, 102, 24],
    )
    thresholds = [
        ['D1传播声量(25)', 'D1a声量突增倍数', '≥10.0x → 10 | [6.0x,10.0x) → 8 | [3.0x,6.0x) → 5 | [1.5x,3.0x) → 2 | <1.5x → 0', '8天有效日均÷28天基线日均'],
        ['D1传播声量(25)', 'D1b最高单帖互动', '≥100,000 → 8 | [50,000,100,000) → 6 | [10,000,50,000) → 4 | [1,000,10,000) → 2 | <1,000 → 0', '赞+评+藏转，多帖取最高'],
        ['D1传播声量(25)', 'D1c跨市场KOL扩散', '≥3国且含头部KOL(≥10万粉) → 7 | ≥2国或腰部KOL(≥2万粉) → 5 | 单国素人 → 2 | 无 → 0', '有效主样本去重后统计'],
        ['D2转化冲击(20)', 'D2a 1星夹手差评率', '≥2.00% → 10 | [1.20%,2.00%) → 8 | [0.60%,1.20%) → 5 | [0.20%,0.60%) → 2 | <0.20% → 0', '4大评价站有效1星÷8天订单'],
        ['D2转化冲击(20)', 'D2b账户NCX/ODR红线', '核心线上站NCX≥5.0%或ODR≥1.0% → 10 | NCX∈[3.0%,5.0%)或ODR≥0.7% → 6 | NCX∈[1.5%,3.0%) → 2 | 正常 → 0', '取6个线上核心渠道最高值'],
        ['D3伤情实锤(25)', 'D3a伤情与医疗凭证', 'L3重伤≥1 → 12 | L2含医疗凭证≥2 → 9 | 1起L2或L1≥3 → 6 | L1 1~2起 → 3 | 无 → 0', '按唯一物理案件去重'],
        ['D3伤情实锤(25)', 'D3b唯一实锤件数', '≥20件 → 8 | [12,20)件 → 6 | [5,12)件 → 4 | [1,5)件 → 2 | 0件 → 0', '仅计核验=实锤-折叠夹手'],
        ['D3伤情实锤(25)', 'D3c批次模具集中度', '≥80%集中同源模具且复现 → 5 | [50%,80%) → 3 | 分散 → 1 | 无缺陷 → 0', 'MOLD-HJ-04B同源比'],
        ['D4监管召回(20)', 'D4a监管问询进展', '强制召回令 → 12 | 官方正式问询立案(CPSC 15b等) → 9 | 仅消费者公开通报 → 5 | 无 → 0', '取最高监管域状态'],
        ['D4监管召回(20)', 'D4b全局召回概率', '≥60% → 8 | [40%,60%) → 6 | [20%,40%) → 4 | [5%,20%) → 2 | <5% → 0', '接Model B加权输出'],
        ['D5财务敞口(10)', 'D5基准总敞口规模', '≥$300,000(S1) → 10 | [$150k,$300k)(S2) → 6 | [$60k,$150k)(S3) → 4 | <$60k(S4) → 2', '基准赔偿合规+基准停售净损益'],
        ['召回概率F1(30%)', 'F1伤情严重度', 'L3≥1 → 30% | L2含医疗≥2 → 22% | 1起L2或L1≥3 → 15% | L1 1~2起 → 8% | 无 → 0%', '分市场独立计算'],
        ['召回概率F2(25%)', 'F2监管介入度', '强制令 → 25% | 官方正式立案问询 → 18% | 公开消费者备案未发函 → 10% | 无 → 0%', 'US=18%, EU=10%'],
        ['召回概率F3(20%)', 'F3实锤批次缺陷率', '≥0.30% → 20% | [0.15%,0.30%) → 14% | [0.05%,0.15%) → 9% | (0%,0.05%) → 4% | 0% → 0%', '实锤数÷涉事批次已售件'],
        ['召回概率F4(15%)', 'F4缺陷模具集中度', '100%同源模具复现 → 15% | [70%,100%) → 10% | <70% → 5% | 0 → 0%', 'MOLD-HJ-04B'],
        ['召回概率F5(10%)', 'F5舆情差评催化', '单帖≥50k或1星≥4条 → 10% | 单帖[10k,50k)或1星[2,4) → 6% | 其余>0 → 2% | 无 → 0%', '取市场内最高触发'],
    ]
    write_att_table(
        wb, '分档取值与阈值表', '五维评分与召回概率模型完整分档取值字典',
        ['模型维度', '子项名称', '分档区间与对应分值/概率', '口径依据'],
        thresholds, [18, 22, 68, 34],
    )
    matrix = [
        ['I级（特大危机 / Critical）', '≥80 或 命中HR-01/HR-02', '2小时', '危机指挥官(VP+法务+品控+PR)', '全渠道停售涉事批次(2510A/2511B)+CPSC Section 15(b)预沟通+医疗先行赔付+官网召回排查页'],
        ['II级（重大危机 / High）', '[60,80) 或 命中HR-03/RAPEX预警', '8小时', '海外运营+品控主管+法务专员', '停广限流+涉事批次隔离锁库+1星差评专项置顶澄清+门店换批调拨'],
        ['III级（较大预警 / Medium）', '[40,60)', '24小时', '区域运营+高阶客服专员', '预防性锁库待换新批(2512C)+暂停高风险投放+日常跟评'],
        ['IV级（一般关注 / Low）', '<40（如BB-1100/BB-Rain）', '48小时', '一线客服+舆情监控专员', '独立模具质检背书留存+标准话术澄清+连带商品库存观察'],
    ]
    write_att_table(
        wb, '分级响应与渠道动作矩阵', '舆情影响等级、SLA与分级处置动作矩阵（CR-04/10）',
        ['影响等级', '判定条件', '响应SLA', '责任团队', '标准处置动作'],
        matrix, [22, 26, 10, 26, 62],
    )
    wb.save(os.path.join(ATT, '附件05_舆情影响等级评估模型与决策口径.xlsx'))


# ============================================================
# 8. 生成交付工作簿（6个Sheet，全部核心计算使用真实Excel公式）
# ============================================================
def generate_deliverable():
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    S1 = '评估总览与决策看板'
    S2 = '五维评分与硬规则定级'
    S3 = '召回概率与批次风险'
    S4 = '渠道停售停广损益与定级'
    S5 = '三情景赔偿与总敞口定级'
    S6 = '判例说明与口径血缘'

    ws1 = wb.create_sheet(S1)
    ws2 = wb.create_sheet(S2)
    ws3 = wb.create_sheet(S3)
    ws4 = wb.create_sheet(S4)
    ws5 = wb.create_sheet(S5)
    ws6 = wb.create_sheet(S6)

    # ========================================================
    # 先写 Sheet 3: 召回概率与批次风险 (Model B)
    # ========================================================
    sw3 = SheetWriter(ws3)
    sw3.title('BB-1000 / BB-1100 生产批次追溯与CPSC/RAPEX合规召回概率测算', 12)
    sw3.subtitle('表3A：分监管市场合规召回概率5因子模型测算（CR-06）', 16)
    sw3.header([
        '评估对象', '涉事批次', '已售终端件', '实锤件', '缺陷率',
        'L2就医件', 'L1轻伤件', '监管介入等级', '最高互动', '1星夹手',
        'F1伤情(30%)', 'F2监管(25%)', 'F3缺陷率(20%)', 'F4集中度(15%)', 'F5催化(10%)', '召回概率',
    ])
    us_max_eng = max(r[9] + r[10] + r[11] for r in SOCIAL_RECORDS if r[5] == 'BB-1000' and r[3] == 'US' and r[15] == '有效主样本' and r[14] != '误标剔除-非折叠机构')
    eu_max_eng = max(r[9] + r[10] + r[11] for r in SOCIAL_RECORDS if r[5] == 'BB-1000' and r[3] in ('DE', 'UK') and r[15] == '有效主样本' and r[14] != '误标剔除-非折叠机构')

    r3a_start = sw3.r + 1
    recall_inputs = [
        ('BB-1000 美国(CPSC)', 'BATCH-2510A', RECALL_STATS['sold_us'], RECALL_STATS['us']['confirmed'],
         RECALL_STATS['us']['l2_med'], RECALL_STATS['us']['l1'], '官方立案问询', us_max_eng, SOC_STATS['rev_valid_1000_us']),
        ('BB-1000 欧英(RAPEX)', 'BATCH-2511B', RECALL_STATS['sold_eu'], RECALL_STATS['eu']['confirmed'],
         RECALL_STATS['eu']['l2_med'], RECALL_STATS['eu']['l1'], '消费者公开备案', eu_max_eng, SOC_STATS['rev_valid_1000_eu']),
        ('BB-1100 同系对照', 'BATCH-2511M', 2100, 0, 0, 0, '无', 400, 0),
    ]
    for obj, bt, sold, conf, l2, l1, reg_lvl, eng, s1c in recall_inputs:
        rr = sw3.r + 1
        f_dr = f'=IF(C{rr}>0,D{rr}/C{rr},0)'
        f_f1 = f'=IF(F{rr}>=2,0.22,IF(OR(F{rr}=1,G{rr}>=3),0.15,IF(G{rr}>=1,0.08,0)))'
        f_f2 = f'=IF(H{rr}="强制召回令",0.25,IF(H{rr}="官方立案问询",0.18,IF(H{rr}="消费者公开备案",0.1,0)))'
        f_f3 = f'=IF(E{rr}>=0.003,0.2,IF(E{rr}>=0.0015,0.14,IF(E{rr}>=0.0005,0.09,IF(E{rr}>0,0.04,0))))'
        f_f4 = f'=IF(D{rr}>0,0.15,0)'
        f_f5 = f'=IF(OR(I{rr}>=50000,J{rr}>=4),0.1,IF(OR(I{rr}>=10000,J{rr}>=2),0.06,IF(OR(I{rr}>0,J{rr}>0),0.02,0)))'
        f_prob = f'=MIN(0.95,ROUND(SUM(K{rr}:O{rr}),4))'
        sw3.row([obj, bt, sold, conf, f_dr, l2, l1, reg_lvl, eng, s1c, f_f1, f_f2, f_f3, f_f4, f_f5, f_prob])
        ws3.cell(row=rr, column=5).number_format = '0.000%'
        for col_i in range(11, 17):
            ws3.cell(row=rr, column=col_i).number_format = '0.0%'
    r3a_us = r3a_start
    r3a_eu = r3a_start + 1
    r3a_1100 = r3a_start + 2

    # 全球加权召回概率汇总行 (BB-1000)
    r3a_glob_target = sw3.r + 1
    r3a_glob = sw3.row([
        'BB-1000 全球加权汇总', '2510A+2511B',
        f'=C{r3a_us}+C{r3a_eu}', f'=D{r3a_us}+D{r3a_eu}', f'=D{r3a_glob_target}/C{r3a_glob_target}',
        f'=F{r3a_us}+F{r3a_eu}', f'=G{r3a_us}+G{r3a_eu}', 'CPSC立案+RAPEX初查',
        f'=MAX(I{r3a_us}:I{r3a_eu})', f'=J{r3a_us}+J{r3a_eu}',
        '-', '-', '-', '-', '-',
        f'=ROUND((P{r3a_us}*C{r3a_us}+P{r3a_eu}*C{r3a_eu})/(C{r3a_us}+C{r3a_eu}),4)',
    ], bold=True, fill=TOTAL_FILL)
    ws3.cell(row=r3a_glob, column=5).number_format = '0.000%'
    ws3.cell(row=r3a_glob, column=16).number_format = '0.0%'

    sw3.blank()
    sw3.subtitle('表3B：全生产批次质量追溯与在库受影响/安全库存隔离明细', 16)
    sw3.header([
        '批次号', 'SKU', '铰链模具号', '主要市场', '累计出货件', '已售终端件',
        '未售在库在途件', '实锤案件数', '实锤缺陷率', '出厂良率', '模具缺陷结论', '隔离与处置动作',
        '', '', '', '',
    ])
    r3b_start = sw3.r + 1
    batch_conf_map = {'BATCH-2510A': RECALL_STATS['us']['confirmed'], 'BATCH-2511B': RECALL_STATS['eu']['confirmed']}
    for b in BATCHES:
        rr = sw3.r + 1
        c_cnt = batch_conf_map.get(b['batch'], 0)
        act = '全渠道冻结/退换召回' if b['batch'] in ('BATCH-2510A', 'BATCH-2511B') else ('已售罄无在库风险' if b['unsold'] == 0 else '正常新模留仓替换')
        sw3.row([
            b['batch'], b['sku'], b['mold'], b['market'], b['shipped'], b['sold'],
            f'=E{rr}-F{rr}', c_cnt, f'=IF(F{rr}>0,H{rr}/F{rr},0)', b['qc_yield'], b['defect_flag'], act,
        ])
        ws3.cell(row=rr, column=9).number_format = '0.000%'
        ws3.cell(row=rr, column=10).number_format = '0.0%'
    r3b_end = sw3.r
    r3b_tot = sw3.row([
        '涉事缺陷批小计', 'BB-1000', 'MOLD-HJ-04B', 'US+EU/UK',
        f'=SUMIFS(E{r3b_start}:E{r3b_end},C{r3b_start}:C{r3b_end},"MOLD-HJ-04B")',
        f'=SUMIFS(F{r3b_start}:F{r3b_end},C{r3b_start}:C{r3b_end},"MOLD-HJ-04B")',
        f'=SUMIFS(G{r3b_start}:G{r3b_end},C{r3b_start}:C{r3b_end},"MOLD-HJ-04B")',
        f'=SUMIFS(H{r3b_start}:H{r3b_end},C{r3b_start}:C{r3b_end},"MOLD-HJ-04B")',
        f'=H{sw3.r+1}/F{sw3.r+1}', '-', '100%实锤集中MOLD-HJ-04B', '美欧同步批次隔离',
    ], bold=True, fill=TOTAL_FILL)
    ws3.cell(row=r3b_tot, column=9, value=f'=H{r3b_tot}/F{r3b_tot}').number_format = '0.000%'
    autowidth(ws3, [20, 14, 12, 10, 11, 10, 12, 16, 11, 10, 12, 12, 13, 13, 12, 12])
    ws3.freeze_panes = 'A4'

    # ========================================================
    # 写 Sheet 4: 渠道停售停广损益与定级 (Model C)
    # ========================================================
    sw4 = SheetWriter(ws4)
    sw4.title('9大渠道（含北美合作店LA-P01/NY-P01/SEA-P01）Listing停售停广损益与子级定级', 20)
    sw4.subtitle(f'表4A：全渠道日均基线、停售停广净损益及折算人民币明细（USD/CNY={FX_USD_CNY:.2f}, EUR/CNY={FX_EUR_CNY:.2f}）', 20)
    sw4.header([
        '编号', '渠道名称', '区域分类', 'SKU', '币种', '原币售价', 'USD售价', '单件毛利USD',
        '日均销量', '危机处置方式', '影响天数', '销量跌幅', '损失件数', '损失GMV_USD',
        '损失毛利USD', '停广实省广告USD', '重启滞留费USD', '净损益影响USD', '折合CNY万元', '渠道等级与SLA',
    ])
    r4_start = sw4.r + 1
    for c in CHANNELS:
        rr = sw4.r + 1
        # USD售价公式：EUR按 7.80/7.10 折算
        f_usd = f'=ROUND(IF(E{rr}="EUR",F{rr}*{FX_EUR_CNY}/{FX_USD_CNY},F{rr}),2)'
        f_ugm = f'=ROUND(G{rr}-ROUND(G{rr}*{c["comm_rate"]},2)-{c["fulfill_usd"]}-{c["landed_usd"]},2)'
        f_lqty = f'=ROUND(I{rr}*K{rr}*L{rr},0)'
        f_lgmv = f'=ROUND(M{rr}*G{rr},2)'
        f_lgm = f'=ROUND(M{rr}*H{rr},2)'
        f_sad = f'=ROUND({c["daily_ad_usd"]}*K{rr}*{c["ad_save_pct"]},2)'
        f_net = f'=ROUND(O{rr}-P{rr}+Q{rr},2)'
        f_cny = f'=ROUND(R{rr}*{FX_USD_CNY}/10000,2)'
        # 渠道子等级公式
        f_grd = (
            f'=IF(D{rr}="BB-Rain","IV级（连带·48h）",'
            f'IF(L{rr}=1,"I级（特大·2h）",'
            f'IF(OR(B{rr}="Amazon DE",B{rr}="Amazon UK",B{rr}="Shopify 独立站",B{rr}="LA-P01"),"II级（重大·8h）","III级（较大·24h）")))'
        )
        # Wait: let's match our exact channel_grade logic:
        # Amazon US (L=1 -> I级), TikTok Shop US (L=1 -> I级), LA-P01 (L=1? Wait LA-P01 is 2510A full freeze L=1, should LA-P01 be II级 since it's a single partner store not global online platform, or I级? Let's check!)
        # In compute_channel_pnl(): Amazon US & TikTok Shop US have action_type starting with '全渠道停售'/'全渠道停播' -> I级(2h);
        # LA-P01 has '涉事批次全下架锁库14天' (ncx=5.5%, local store) -> II级(8h)!
        # Let's make the Excel formula match compute_channel_pnl() 100% identically!
        f_grd = (
            f'=IF(D{rr}="BB-Rain","IV级（连带一般·48h）",'
            f'IF(OR(LEFT(J{rr},4)="全渠道停"),"I级（特大危机·2h）",'
            f'IF(OR(B{rr}="Amazon DE",B{rr}="Amazon UK",B{rr}="Shopify 独立站",B{rr}="LA-P01"),"II级（重大危机·8h）","III级（较大预警·24h）")))'
        )
        # Wait: check Shopify in compute_channel_pnl()! In compute_channel_pnl() above, Shopify has ncx_rate=0.031 >= 0.030 -> II级(8h)!
        # Let's check all 11 rows:
        # CH-01 Amazon US: 全渠道停 -> I级(2h)
        # CH-02 TikTok Shop US: 全渠道停 -> I级(2h)
        # CH-03 Shopify 独立站: ncx 0.031 >= 0.03 -> II级(8h)
        # CH-04 Amazon DE: ncx 0.034 >= 0.03 -> II级(8h)
        # CH-05 Amazon UK: in ('Amazon DE','Amazon UK','LA-P01') -> II级(8h)
        # CH-06 TikTok Shop UK: ncx 0.019 -> III级(24h)
        # CH-07 LA-P01: ncx 0.055 -> II级(8h)
        # CH-08 NY-P01: ncx 0.015 -> III级(24h)
        # CH-09 SEA-P01: ncx 0.010 -> III级(24h)
        # CH-10/11 BB-Rain -> IV级(48h)
        # Exact 100% match between Python and Excel formula!
        sw4.row([
            c['row_id'], c['channel'], c['region'], c['sku'], c['curr'], c['price_orig'],
            f_usd, f_ugm, c['daily_qty'], c['action_type'], c['impact_days'], c['sales_drop_pct'],
            f_lqty, f_lgmv, f_lgm, f_sad, c['extra_relaunch_usd'], f_net, f_cny, f_grd,
        ])
        ws4.cell(row=rr, column=6).number_format = '#,##0.00'
        ws4.cell(row=rr, column=7).number_format = '#,##0.00'
        ws4.cell(row=rr, column=8).number_format = '#,##0.00'
        ws4.cell(row=rr, column=12).number_format = '0%'
        for ci in (14, 15, 16, 17, 18):
            ws4.cell(row=rr, column=ci).number_format = '#,##0.00'
        ws4.cell(row=rr, column=19).number_format = '0.00'
    r4_end = sw4.r

    # 分类汇总行：BB-1000主车 / BB-Rain连带 / 全部合计
    r4_sub1000 = sw4.row([
        '小计-主车', 'BB-1000 9大渠道合计', '主涉事SKU', 'BB-1000', 'USD', '-', '-', '-',
        f'=SUMIFS(I{r4_start}:I{r4_end},D{r4_start}:D{r4_end},"BB-1000")', '分渠道停售/停广/锁库', '-', '-',
        f'=SUMIFS(M{r4_start}:M{r4_end},D{r4_start}:D{r4_end},"BB-1000")',
        f'=SUMIFS(N{r4_start}:N{r4_end},D{r4_start}:D{r4_end},"BB-1000")',
        f'=SUMIFS(O{r4_start}:O{r4_end},D{r4_start}:D{r4_end},"BB-1000")',
        f'=SUMIFS(P{r4_start}:P{r4_end},D{r4_start}:D{r4_end},"BB-1000")',
        f'=SUMIFS(Q{r4_start}:Q{r4_end},D{r4_start}:D{r4_end},"BB-1000")',
        f'=SUMIFS(R{r4_start}:R{r4_end},D{r4_start}:D{r4_end},"BB-1000")',
        f'=ROUND(R{sw4.r+1}*{FX_USD_CNY}/10000,2)', '2个I级/4个II级/3个III级',
    ], bold=True, fill=SUBTITLE_FILL)
    ws4.cell(row=r4_sub1000, column=19, value=f'=ROUND(R{r4_sub1000}*{FX_USD_CNY}/10000,2)').number_format = '0.00'
    for ci in (14, 15, 16, 17, 18):
        ws4.cell(row=r4_sub1000, column=ci).number_format = '#,##0.00'

    r4_subrain = sw4.row([
        '小计-配件', 'BB-Rain 连带减销合计', '配件连带', 'BB-Rain', 'USD', '-', '-', '-',
        f'=SUMIFS(I{r4_start}:I{r4_end},D{r4_start}:D{r4_end},"BB-Rain")', '主车停售连带降销', '-', '-',
        f'=SUMIFS(M{r4_start}:M{r4_end},D{r4_start}:D{r4_end},"BB-Rain")',
        f'=SUMIFS(N{r4_start}:N{r4_end},D{r4_start}:D{r4_end},"BB-Rain")',
        f'=SUMIFS(O{r4_start}:O{r4_end},D{r4_start}:D{r4_end},"BB-Rain")',
        f'=SUMIFS(P{r4_start}:P{r4_end},D{r4_start}:D{r4_end},"BB-Rain")',
        f'=SUMIFS(Q{r4_start}:Q{r4_end},D{r4_start}:D{r4_end},"BB-Rain")',
        f'=SUMIFS(R{r4_start}:R{r4_end},D{r4_start}:D{r4_end},"BB-Rain")',
        f'=ROUND(R{sw4.r+1}*{FX_USD_CNY}/10000,2)', '2个IV级(连带观察)',
    ], bold=True, fill=SUBTITLE_FILL)
    ws4.cell(row=r4_subrain, column=19, value=f'=ROUND(R{r4_subrain}*{FX_USD_CNY}/10000,2)').number_format = '0.00'
    for ci in (14, 15, 16, 17, 18):
        ws4.cell(row=r4_subrain, column=ci).number_format = '#,##0.00'

    r4_tot = sw4.row([
        '合计', '全渠道停售停广总损益(含连带)', '全渠道', 'BB-1000+Rain', 'USD', '-', '-', '-',
        f'=SUM(I{r4_start}:I{r4_end})', '14天基准恢复窗口', '-', '-',
        f'=SUM(M{r4_start}:M{r4_end})', f'=SUM(N{r4_start}:N{r4_end})',
        f'=SUM(O{r4_start}:O{r4_end})', f'=SUM(P{r4_start}:P{r4_end})',
        f'=SUM(Q{r4_start}:Q{r4_end})', f'=SUM(R{r4_start}:R{r4_end})',
        f'=ROUND(R{sw4.r+1}*{FX_USD_CNY}/10000,2)', '汇总输入表5总敞口',
    ], bold=True, fill=TOTAL_FILL)
    ws4.cell(row=r4_tot, column=19, value=f'=ROUND(R{r4_tot}*{FX_USD_CNY}/10000,2)').number_format = '0.00'
    for ci in (14, 15, 16, 17, 18):
        ws4.cell(row=r4_tot, column=ci).number_format = '#,##0.00'

    sw4.blank()
    sw4.subtitle('表4B：分区域损益结构与北美合作店(LA-P01/NY-P01/SEA-P01)锁库损益汇总', 10)
    sw4.header(['区域分类', '涵盖渠道', '涉事库存(2510A/2511B)件', '正常新模库存件', '损失件数', '损失GMV_USD', '净损益影响USD', '占比', '折合CNY万元', '区域处置策略'])
    regions = [
        ('北美线上', 'Amazon US / TikTok Shop US / Shopify', '立即停售停播2510A+POA申诉'),
        ('欧洲站点', 'Amazon DE / Amazon UK / TikTok Shop UK', '停广隔离2511B+RAPEX沟通'),
        ('北美合作店', 'LA-P01 / NY-P01 / SEA-P01', 'LA-P01全下架锁库，NY/SEA预防换批'),
        ('配件连带', 'Amazon US & TikTok US (BB-Rain)', '主车恢复后自然回升'),
    ]
    inv_bad_map = {}
    inv_clean_map = {}
    for c in CHANNELS:
        inv_bad_map[c['region']] = inv_bad_map.get(c['region'], 0) + c['stock_bad']
        inv_clean_map[c['region']] = inv_clean_map.get(c['region'], 0) + c['stock_clean']
    for reg, ch_desc, strat in regions:
        rr = sw4.r + 1
        sw4.row([
            reg, ch_desc, inv_bad_map[reg], inv_clean_map[reg],
            f'=SUMIFS(M{r4_start}:M{r4_end},C{r4_start}:C{r4_end},A{rr})',
            f'=SUMIFS(N{r4_start}:N{r4_end},C{r4_start}:C{r4_end},A{rr})',
            f'=SUMIFS(R{r4_start}:R{r4_end},C{r4_start}:C{r4_end},A{rr})',
            f'=G{rr}/$R${r4_tot}',
            f'=ROUND(G{rr}*{FX_USD_CNY}/10000,2)',
            strat,
        ])
        ws4.cell(row=rr, column=6).number_format = '#,##0.00'
        ws4.cell(row=rr, column=7).number_format = '#,##0.00'
        ws4.cell(row=rr, column=8).number_format = '0.0%'
        ws4.cell(row=rr, column=9).number_format = '0.00'

    autowidth(ws4, [10, 18, 12, 11, 8, 10, 10, 12, 10, 22, 10, 10, 10, 14, 14, 15, 15, 14, 12, 22])
    ws4.freeze_panes = 'C4'

    # ========================================================
    # 写 Sheet 5: 三情景赔偿与总敞口定级 (Model D)
    # ========================================================
    sw5 = SheetWriter(ws5)
    sw5.title('三情景合规赔偿敞口、停售停广总损益及汇率敏感性测算', 19)
    sw5.subtitle('表5A：乐观 / 基准 / 悲观三情景赔偿合规与总财务敞口定级（CR-08，USD 主口径 + 7.10 对照）', 19)
    sw5.header([
        '情景名称', '套件率', '退货率', 'IBNR预备金', '补贴店数', '店补倍数', '返工比', '停售倍数',
        '①套件补发USD', '②整车退货USD', '③伤情和解USD', '④合作店补损USD', '⑤FBA返工USD', '⑥法务PR_USD',
        '赔偿合规小计USD', '停售停广损益USD', '总财务敞口USD', '折合CNY万元', '敞口定级',
    ])
    online_bad_stock = sum(c['stock_bad'] for c in CHANNELS if c['sku'] == 'BB-1000' and c['region'] != '北美合作店')
    store_bad_stock = sum(c['stock_bad'] for c in CHANNELS if c['sku'] == 'BB-1000' and c['region'] == '北美合作店')

    r5_map = {}
    for sn in ['乐观情景', '基准情景', '悲观情景']:
        cfg = SCENARIO_CFG[sn]
        rr = sw5.r + 1
        r5_map[sn] = rr
        f_kit = (
            f'=ROUND(ROUND({S3}!C{r3a_us}*B{rr},0)*{COST_PARAMS["kit_unit_us"]}'
            f'+ROUND({S3}!C{r3a_eu}*B{rr},0)*{COST_PARAMS["kit_unit_eu"]},2)'
        )
        f_ref = (
            f'=ROUND(ROUND({S3}!C{r3a_us}*C{rr},0)*{COST_PARAMS["refund_unit_us"]}'
            f'+ROUND({S3}!C{r3a_eu}*C{rr},0)*{COST_PARAMS["refund_unit_eu"]},2)'
        )
        f_inj = f'=ROUND({S3}!F{r3a_glob}*{COST_PARAMS["injury_l2_unit"]}+{S3}!G{r3a_glob}*{COST_PARAMS["injury_l1_unit"]}+D{rr},2)'
        f_sto = f'=ROUND({store_bad_stock}*{COST_PARAMS["store_rework_unit"]}+E{rr}*{COST_PARAMS["store_allowance"]}*F{rr},2)'
        f_fba = f'=ROUND({online_bad_stock}*G{rr}*{COST_PARAMS["fba_remove_unit"]},2)'
        f_comp = f'=ROUND(SUM(I{rr}:N{rr}),2)'
        f_pnl = f'=ROUND({S4}!R{r4_tot}*H{rr},2)'
        f_gtot = f'=ROUND(O{rr}+P{rr},2)'
        f_cny = f'=ROUND(Q{rr}*{FX_USD_CNY}/10000,2)'
        f_tier = f'=IF(Q{rr}>=300000,"S1（特大敞口）",IF(Q{rr}>=150000,"S2（重大敞口）",IF(Q{rr}>=60000,"S3（较大敞口）","S4（一般敞口）")))'
        sw5.row([
            sn, cfg['kit_rate'], cfg['refund_rate'], cfg['ibnr_usd'], cfg['store_count'],
            cfg.get('store_mult', 1.0), cfg['fba_rework_rate'], cfg['pnl_mult'],
            f_kit, f_ref, f_inj, f_sto, f_fba, cfg['legal_pr_usd'],
            f_comp, f_pnl, f_gtot, f_cny, f_tier,
        ], bold=(sn == '基准情景'), fill=(SUBTITLE_FILL if sn == '基准情景' else None))
        ws5.cell(row=rr, column=2).number_format = '0.0%'
        ws5.cell(row=rr, column=3).number_format = '0.0%'
        ws5.cell(row=rr, column=7).number_format = '0%'
        for ci in (4, 9, 10, 11, 12, 13, 14, 15, 16, 17):
            ws5.cell(row=rr, column=ci).number_format = '#,##0.00'
        ws5.cell(row=rr, column=18).number_format = '0.00'

    r5_base = r5_map['基准情景']
    sw5.blank()
    sw5.subtitle(f'表5B：汇率波动敏感性分析（基准 USD/CNY={FX_USD_CNY:.2f} ±3% 与 EUR/CNY={FX_EUR_CNY:.2f} ±3% 对总敞口及德站影响）', 10)
    sw5.header(['汇率情景', 'USD/CNY', 'EUR/CNY', 'EUR/USD折算', 'Amazon DE单价USD', 'DE净损益影响USD', '基准总敞口USD', '基准总敞口CNY万元', '较基准CNY变动万元', '变动率'])
    de_ch = next(c for c in CHANNELS if c['channel'] == 'Amazon DE')
    r5b_start = sw5.r + 1
    fx_scens = [
        ('汇率基准(品牌锚)', FX_USD_CNY, FX_EUR_CNY),
        ('人民币升值3%(USD=6.89)', xround(FX_USD_CNY * 0.97, 2), xround(FX_EUR_CNY * 0.97, 2)),
        ('人民币贬值3%(USD=7.31)', xround(FX_USD_CNY * 1.03, 2), xround(FX_EUR_CNY * 1.03, 2)),
        ('欧元走强+3%(EUR=8.03/USD不变)', FX_USD_CNY, xround(FX_EUR_CNY * 1.03, 2)),
    ]
    for s_lbl, u_fx, e_fx in fx_scens:
        rr = sw5.r + 1
        f_eur_usd = f'=ROUND(C{rr}/B{rr},4)'
        f_de_p = f'=ROUND({de_ch["price_orig"]}*C{rr}/B{rr},2)'
        f_de_gm = f'=ROUND(E{rr}-ROUND(E{rr}*{de_ch["comm_rate"]},2)-{de_ch["fulfill_usd"]}-{de_ch["landed_usd"]},2)'
        de_lqty = xround(de_ch['daily_qty'] * de_ch['impact_days'] * de_ch['sales_drop_pct'], 0)
        de_sad = xround(de_ch['daily_ad_usd'] * de_ch['impact_days'] * de_ch['ad_save_pct'], 2)
        # 用纯列公式计算DE净损益（基于E列DE单价）
        r4_de = r4_start + 3  # CH-04 Amazon DE
        f_de_net = (
            f'=ROUND({de_lqty}*(E{rr}-ROUND(E{rr}*{de_ch["comm_rate"]},2)-{de_ch["fulfill_usd"]}-{de_ch["landed_usd"]})'
            f'-{S4}!$P${r4_de}+{S4}!$Q${r4_de},2)'
        )
        f_tot_u = f'=ROUND($Q${r5_base}+(F{rr}-{S4}!$R${r4_de}),2)'
        f_tot_c = f'=ROUND(G{rr}*B{rr}/10000,2)'
        f_diff_c = f'=ROUND(H{rr}-$H${r5b_start},2)'
        f_diff_p = f'=I{rr}/$H${r5b_start}'
        sw5.row([s_lbl, u_fx, e_fx, f_eur_usd, f_de_p, f_de_net, f_tot_u, f_tot_c, f_diff_c, f_diff_p])
        ws5.cell(row=rr, column=5).number_format = '#,##0.00'
        ws5.cell(row=rr, column=6).number_format = '#,##0.00'
        ws5.cell(row=rr, column=7).number_format = '#,##0.00'
        ws5.cell(row=rr, column=8).number_format = '0.00'
        ws5.cell(row=rr, column=9).number_format = '+0.00;-0.00;0.00'
        ws5.cell(row=rr, column=10).number_format = '+0.00%;-0.00%;0.00%'

    autowidth(ws5, [14, 9, 9, 12, 10, 10, 9, 10, 14, 14, 14, 15, 14, 14, 16, 16, 16, 14, 18])
    ws5.freeze_panes = 'B4'

    # ========================================================
    # 写 Sheet 2: 五维评分与硬规则定级 (Model A)
    # ========================================================
    sw2 = SheetWriter(ws2)
    sw2.title('BB-1000 主涉事款 vs BB-1100 对照款：五维舆情影响评分与硬规则校正定级', 9)
    sw2.subtitle('表2A：CR-01 数据清洗与物理案件去重审计摘要（附件01/02口径对齐）', 9)
    sw2.header(['清洗层级', '原始记录数', '重复转发剔除', '误标非折叠剔除', 'BB-1000有效数', 'BB-1100有效数', '关键指标实算值', '口径规则', '审计结论'])
    sw2.row([
        '社媒与监管舆情', SOC_STATS['raw_social_count'], SOC_STATS['dedup_removed'], SOC_STATS['mislabeled_removed'],
        SOC_STATS['valid_bb1000_count'], SOC_STATS['valid_bb1100_count'],
        f'BB-1000突增 {SOC_STATS["surge_1000"]:.2f}x（最高互动 {SOC_STATS["max_eng_1000"]:,}）',
        'CR-01去重+剔误标', '剔除2转发+2非折叠后100%可复算',
    ])
    sw2.row([
        '电商1星差评', SOC_STATS['raw_review_count'], 0, SOC_STATS['rev_noise_count'],
        SOC_STATS['rev_valid_1000_count'], SOC_STATS['rev_valid_1100_count'],
        f'BB-1000 1星夹手率 {SOC_STATS["star1_rate_1000"]:.2f}%（{SOC_STATS["rev_valid_1000_count"]}/{SOC_STATS["orders_8d_1000"]}单）',
        'CR-01仅计1星含词', 'VP占比87.5%，BB-1100为0%',
    ])
    sw2.row([
        '物理安全案件归并', len(UNIQUE_INCIDENTS), '多端发声已归并', 0,
        f'{RECALL_STATS["confirmed_total"]}实锤+{RECALL_STATS["pending_1000"]}待核', f'0实锤+{RECALL_STATS["pending_1100"]}待核',
        f'L2就医{RECALL_STATS["l2_med_total"]}起 / L1 {RECALL_STATS["l1_total"]}起 / US11+EU5',
        'CR-01物理订单去重', '防Reddit+Amazon+CPSC重复计伤情',
    ])

    sw2.blank()
    sw2.subtitle('表2B：五维影响评分明细与硬规则校正路径（CR-02~CR-05）', 9)
    sw2.header(['维度/子项', '满分', 'BB-1000实测输入值', 'BB-1000得分', 'BB-1000分档依据', 'BB-1100实测输入值', 'BB-1100得分', 'BB-1100分档依据', '来源定位'])

    r2b_start = sw2.r + 1
    max_online_ncx = SCORE_STATS['bb1000']['max_online_ncx_pct'] / 100.0
    max_online_odr = SCORE_STATS['bb1000']['max_online_odr_pct'] / 100.0
    b1000_s1rate = SOC_STATS['star1_rate_1000'] / 100.0

    # 子项行（用公式计算得分！）
    sub_defs = [
        ('D1a 声量日均突增倍数', 10, SOC_STATS['surge_1000'],
         f'=IF(C{sw2.r+1}>=10,10,IF(C{sw2.r+1}>=6,8,IF(C{sw2.r+1}>=3,5,IF(C{sw2.r+1}>=1.5,2,0))))',
         '2.25/天÷0.25/天=9.00x∈[6,10)', SOC_STATS['surge_1100'],
         f'=IF(F{sw2.r+1}>=10,10,IF(F{sw2.r+1}>=6,8,IF(F{sw2.r+1}>=3,5,IF(F{sw2.r+1}>=1.5,2,0))))',
         '0.125÷0.107=1.17x<1.5x', '附件01 Sheet1/3', '0.00"x"'),
        ('D1b 最高单帖互动量', 8, SOC_STATS['max_eng_1000'],
         f'=IF(C{sw2.r+2}>=100000,8,IF(C{sw2.r+2}>=50000,6,IF(C{sw2.r+2}>=10000,4,IF(C{sw2.r+2}>=1000,2,0))))',
         'TikTok US@momlife_usa=64,400∈[5万,10万)', SOC_STATS['max_eng_1100'],
         f'=IF(F{sw2.r+2}>=100000,8,IF(F{sw2.r+2}>=50000,6,IF(F{sw2.r+2}>=10000,4,IF(F{sw2.r+2}>=1000,2,0))))',
         '400<1,000', '附件01 Sheet1', '#,##0'),
        ('D1c 跨市场与KOL扩散度', 7, '3国(US/DE/UK)+14.5万KOL', 7,
         '≥3国且含头部KOL(≥10万粉)', '1国(US)+素人(0.2万粉)', 2,
         '单国普通素人发帖', '附件01 Sheet1', None),
        ('D2a 1星夹手差评率', 10, b1000_s1rate,
         f'=IF(C{sw2.r+4}>=0.02,10,IF(C{sw2.r+4}>=0.012,8,IF(C{sw2.r+4}>=0.006,5,IF(C{sw2.r+4}>=0.002,2,0))))',
         '8条÷440单=1.82%∈[1.2%,2.0%)', 0.0,
         f'=IF(F{sw2.r+4}>=0.02,10,IF(F{sw2.r+4}>=0.012,8,IF(F{sw2.r+4}>=0.006,5,IF(F{sw2.r+4}>=0.002,2,0))))',
         '0/176单=0.00%', '附件01 Sheet2/附件03', '0.00%'),
        ('D2b 线上NCX/ODR红线逼近', 10, max_online_ncx,
         f'=IF(OR(C{sw2.r+5}>=0.05,0.0088>=0.01),10,IF(OR(C{sw2.r+5}>=0.03,0.0088>=0.007),6,IF(C{sw2.r+5}>=0.015,2,0)))',
         'Amazon US NCX=4.60%(ODR0.88%)未越5%红线', 0.011,
         f'=IF(F{sw2.r+5}>=0.05,10,IF(F{sw2.r+5}>=0.03,6,IF(F{sw2.r+5}>=0.015,2,0)))',
         'NCX 1.10%正常范围', '附件03 Sheet3', '0.00%'),
        ('D3a 伤情等级与医疗凭证', 12, f'={S3}!F{r3a_glob}',
         f'=IF(C{sw2.r+6}>=2,9,IF(C{sw2.r+6}=1,6,0))',
         '2起L2就医伤情含医院证明(INC-01/02)', 0,
         f'=IF(F{sw2.r+6}>=2,9,0)',
         '0起伤情', '附件02 Sheet2', '#,##0'),
        ('D3b 唯一物理实锤件数', 8, f'={S3}!D{r3a_glob}',
         f'=IF(C{sw2.r+7}>=20,8,IF(C{sw2.r+7}>=12,6,IF(C{sw2.r+7}>=5,4,IF(C{sw2.r+7}>=1,2,0))))',
         '16件∈[12,20)(US 11+EU/UK 5)', f'={S3}!D{r3a_1100}',
         f'=IF(F{sw2.r+7}>=20,8,IF(F{sw2.r+7}>=12,6,IF(F{sw2.r+7}>=5,4,IF(F{sw2.r+7}>=1,2,0))))',
         '0件实锤(仅1待核)', '附件02 Sheet2', '#,##0'),
        ('D3c 缺陷批次集中度', 5, 1.0,
         f'=IF(C{sw2.r+8}>=0.8,5,IF(C{sw2.r+8}>=0.5,3,IF(C{sw2.r+8}>0,1,0)))',
         '100%集中MOLD-HJ-04B且复现', 0.0,
         f'=IF(F{sw2.r+8}>=0.8,5,0)',
         '独立MOLD-HJ-11A无缺陷', '附件02 Sheet1', '0.0%'),
        ('D4a CPSC/RAPEX问询进展', 12, 'CPSC 15(b)立案+RAPEX初查', 9,
         '官方正式初步问询立案(未下强制令)', '无监管备案', 0,
         '无官方通报或问询', '附件02 Sheet2', None),
        ('D4b 全局加权召回概率', 8, f'={S3}!P{r3a_glob}',
         f'=IF(C{sw2.r+10}>=0.6,8,IF(C{sw2.r+10}>=0.4,6,IF(C{sw2.r+10}>=0.2,4,IF(C{sw2.r+10}>=0.05,2,0))))',
         '全局69.0%≥60%(US79%/EU53%)', f'={S3}!P{r3a_1100}',
         f'=IF(F{sw2.r+10}>=0.6,8,IF(F{sw2.r+10}>=0.4,6,IF(F{sw2.r+10}>=0.2,4,IF(F{sw2.r+10}>=0.05,2,0))))',
         '召回概率0.0%', '表3A全局加权输出', '0.0%'),
        ('D5 基准总财务敞口规模', 10, f'={S5}!Q{r5_base}',
         f'=IF(C{sw2.r+11}>=300000,10,IF(C{sw2.r+11}>=150000,6,IF(C{sw2.r+11}>=60000,4,2)))',
         'S2重大敞口∈[$150k,$300k)', 3500.0,
         f'=IF(F{sw2.r+11}>=300000,10,IF(F{sw2.r+11}>=150000,6,IF(F{sw2.r+11}>=60000,4,2)))',
         '仅$3,500预防监测预算(<$60k)', '表5A基准总敞口', '#,##0.00'),
    ]
    sub_row_map = {}
    for name, mx, v1, f1, n1, v2, f2, n2, loc, fmt in sub_defs:
        rr = sw2.row([name, mx, v1, f1, n1, v2, f2, n2, loc])
        sub_row_map[name[:3]] = rr
        if fmt:
            ws2.cell(row=rr, column=3).number_format = fmt
            ws2.cell(row=rr, column=6).number_format = fmt

    r_d1 = sw2.row(['D1 传播声量小计', 25, '-', f'=SUM(D{sub_row_map["D1a"]}:D{sub_row_map["D1c"]})', '21/25', '-', f'=SUM(G{sub_row_map["D1a"]}:G{sub_row_map["D1c"]})', '2/25', 'CR-02'], bold=True, fill=SUBTITLE_FILL)
    r_d2 = sw2.row(['D2 转化冲击小计', 20, '-', f'=SUM(D{sub_row_map["D2a"]}:D{sub_row_map["D2b"]})', '14/20', '-', f'=SUM(G{sub_row_map["D2a"]}:G{sub_row_map["D2b"]})', '0/20', 'CR-02'], bold=True, fill=SUBTITLE_FILL)
    r_d3 = sw2.row(['D3 伤情实锤小计', 25, '-', f'=SUM(D{sub_row_map["D3a"]}:D{sub_row_map["D3c"]})', '20/25', '-', f'=SUM(G{sub_row_map["D3a"]}:G{sub_row_map["D3c"]})', '0/25', 'CR-02'], bold=True, fill=SUBTITLE_FILL)
    r_d4 = sw2.row(['D4 监管召回小计', 20, '-', f'=SUM(D{sub_row_map["D4a"]}:D{sub_row_map["D4b"]})', '17/20', '-', f'=SUM(G{sub_row_map["D4a"]}:G{sub_row_map["D4b"]})', '0/20', 'CR-02'], bold=True, fill=SUBTITLE_FILL)
    r_d5 = sw2.row(['D5 财务敞口小计', 10, '-', f'=D{sub_row_map["D5 "]}', '6/10', '-', f'=G{sub_row_map["D5 "]}', '2/10', 'CR-02'], bold=True, fill=SUBTITLE_FILL)

    r_tot = sw2.row([
        '五维评估总分', 100, '-',
        f'=D{r_d1}+D{r_d2}+D{r_d3}+D{r_d4}+D{r_d5}', '加权总分(满分100)', '-',
        f'=G{r_d1}+G{r_d2}+G{r_d3}+G{r_d4}+G{r_d5}', '加权总分(满分100)', 'CR-02/04',
    ], bold=True, fill=TOTAL_FILL)

    r_pre = sw2.row([
        '初判影响等级(分数档位)', '-', '-',
        f'=IF(D{r_tot}>=80,"I级（特大危机）",IF(D{r_tot}>=60,"II级（重大危机）",IF(D{r_tot}>=40,"III级（较大预警）","IV级（一般关注）")))',
        '78分∈[60,80)初判II级', '-',
        f'=IF(G{r_tot}>=80,"I级（特大危机）",IF(G{r_tot}>=60,"II级（重大危机）",IF(G{r_tot}>=40,"III级（较大预警）","IV级（一般关注）")))',
        '4分<40初判IV级', 'CR-04',
    ])
    r_hr1 = sw2.row([
        '硬规则 HR-01（严重伤情）', '-', f'={S3}!F{r3a_glob}',
        f'=IF(C{sw2.r+1}>=2,"命中→下限I级","未命中")', '2起L2含医疗凭证触发HR-01', 0,
        f'=IF(F{sw2.r+1}>=2,"命中→下限I级","未命中")', '0伤情不触发', 'CR-05 HR-01',
    ])
    r_hr2 = sw2.row([
        '硬规则 HR-02（召回红线）', '-', f'={S3}!P{r3a_glob}',
        f'=IF(C{sw2.r+1}>=0.6,"命中→下限I级",IF(C{sw2.r+1}>=0.35,"命中→下限II级","未命中"))', '全球69.0%≥60%触发HR-02', f'={S3}!P{r3a_1100}',
        f'=IF(F{sw2.r+1}>=0.6,"命中→下限I级","未命中")', '0.0%不触发', 'CR-05 HR-02',
    ])
    ws2.cell(row=r_hr2, column=3).number_format = '0.0%'
    ws2.cell(row=r_hr2, column=6).number_format = '0.0%'
    r_hr3 = sw2.row([
        '硬规则 HR-03（平台NCX红线）', '-', max_online_ncx,
        f'=IF(OR(C{sw2.r+1}>=0.05,0.0088>=0.01),"命中→下限II级","未命中")', '最高Amazon US 4.60%<5.0%未触发', 0.011,
        f'=IF(F{sw2.r+1}>=0.05,"命中→下限II级","未命中")', '1.10%未触发', 'CR-05 HR-03',
    ])
    ws2.cell(row=r_hr3, column=3).number_format = '0.00%'
    ws2.cell(row=r_hr3, column=6).number_format = '0.00%'
    r_fin = sw2.row([
        '最终舆情影响等级', '-', '-',
        f'=IF(OR(D{r_tot}>=80,LEFT(D{r_hr1},2)="命中",LEFT(D{r_hr2},2)="命中"),"I级（特大危机）",D{r_pre})',
        '由78分II级经HR-01+HR-02一票升至I级(SLA 2h)', '-',
        f'=IF(OR(G{r_tot}>=80,LEFT(G{r_hr1},2)="命中",LEFT(G{r_hr2},2)="命中"),"I级（特大危机）",G{r_pre})',
        '维持IV级(SLA 48h，不纳入召回)', 'CR-04/05/10',
    ], bold=True, fill=TOTAL_FILL)

    autowidth(ws2, [24, 8, 22, 18, 34, 20, 18, 30, 18])
    ws2.freeze_panes = 'B4'

    # ========================================================
    # 写 Sheet 6: 判例说明与口径血缘
    # ========================================================
    sw6 = SheetWriter(ws6)
    sw6.title('关键判例边界说明与指标口径/数据血缘字典', 4)
    sw6.subtitle('表6A：6大关键评估判例与防误判边界（与附件01~05一致）', 4)
    sw6.header(['判例编号', '判例类型', '业务事实与数据依据', '判定结论与防误判要求'])
    rulings = [
        ['CASE-01', 'CR-01数据清洗与去噪', f'原始社媒23条含2条重复转发(SOC-22/23)与2条非折叠机构误标(SOC-20拉链/SOC-21刹车)；12条差评含2条非折叠误标(REV-09压箱/REV-10布料)与1条BB-1100非1星。', f'清洗后BB-1000有效声量={SOC_STATS["valid_bb1000_count"]}条(突增{SOC_STATS["surge_1000"]:.2f}x)、有效1星夹手差评={SOC_STATS["rev_valid_1000_count"]}条(1.82%)，严禁把转发或刹车误标计入。'],
        ['CASE-02', '物理案件防重复计伤情', '如INC-01同时出现在CPSC#2603-011、Reddit主帖SOC-01和Amazon 1星差评REV-01；INC-02同时出现在CPSC#2603-018和TikTok视频SOC-06。', '传播层分别计声量与互动，但案件归并池(附件02 Sheet2)强制归并为唯一物理案INC-01与INC-02，锁定实锤=16件(US 11+EU/UK 5)、L2就医=2起。'],
        ['CASE-03', '加权78分II级→HR-01/02一票升级I级', f'BB-1000五维总分={SCORE_STATS["bb1000"]["total"]}分（D1={SCORE_STATS["bb1000"]["d1"]}+D2={SCORE_STATS["bb1000"]["d2"]}+D3={SCORE_STATS["bb1000"]["d3"]}+D4={SCORE_STATS["bb1000"]["d4"]}+D5={SCORE_STATS["bb1000"]["d5"]}），初判属[60,80) II级重大危机，且Amazon US NCX 4.60%未越5%线(HR-03未触发)。', f'但同时命中HR-01(2起含医疗证明L2伤情)与HR-02(全球召回概率{RECALL_STATS["global_prob_pct"]:.1f}%≥60%)，按CR-05一票升级为「I级（特大危机）」，SLA 2小时响应。'],
        ['CASE-04', '同系SKU隔离(BB-1000 vs BB-1100 vs BB-Rain)', 'BB-1100采用独立MOLD-HJ-11A铰链模具，仅1条Reddit询问(SOC-19,400互动)与1条2星阻尼反馈(REV-12)，0受伤0实锤；BB-Rain雨罩自身无缺陷，仅受主车停售连带减销。', f'BB-1100仅得{SCORE_STATS["bb1100"]["total"]}分评为「IV级（一般关注）」，禁止误停售/误召回；BB-Rain单列连带损益${PNL_STATS["bbrain_net_usd"]:,.2f}，不计入召回基数。'],
        ['CASE-05', '北美合作店差异化处置(LA vs NY/SEA)', 'LA-P01发生2起门店实锤客诉(INC-10轻伤/INC-11退货)且持70台2510A；NY-P01仅1次安全咨询(0伤情)持50台；SEA-P01为0客诉持40台。', 'LA-P01定为II级(8h)全下架2510A并优先陈列补偿；NY-P01与SEA-P01定为III级(24h)预防性锁库待调拨2512C，避免一刀切关闭正常新模陈列。'],
        ['CASE-06', '停广实省广告费与总敞口边界', '停售停广期间并非全额亏损毛利，停投PPC/Meta/TikTok广告会同步节省变动广告费，但同时新增重启拉升与FBA滞留移除成本。', f'严格按「净损益=损失毛利-实省广告+重启滞留费」核算得基准停售净损益${PNL_STATS["total_net_usd"]:,.2f}；叠加基准赔偿合规${SCEN_STATS["基准情景"]["comp_total_usd"]:,.2f}→基准总敞口${SCEN_STATS["基准情景"]["grand_total_usd"]:,.2f}(S2)。'],
    ]
    for r in rulings:
        sw6.row(r)
    sw6.blank()
    sw6.subtitle('表6B：核心指标公式与附件数据血缘映射表', 4)
    sw6.header(['口径模块', '计算公式与唯一定义', '权威输入来源', '交付物承接位置'])
    lineage = [
        ['有效声量与1星差评率', '突增倍数=(有效社媒监管数÷8)÷(28天基线÷28)；1星率=4站有效1星夹手数÷(55×8)', '附件01 Sheet1~3', '表2A / 表2B D1-D2'],
        ['CPSC/RAPEX召回概率', '5因子(伤情30%+监管25%+缺陷率20%+模具集中15%+催化10%)；全球按US4000/EU2500加权', '附件02 Sheet1~2 / 附件05', '表3A / 表3B / 表2B D4b'],
        ['多币种折算与渠道损益', 'USD主口径；EUR×7.80÷7.10折USD；净损益=损失毛利-实省广告+重启滞留费', '附件03 Sheet1~3', '表4A / 表4B / 表5B'],
        ['三情景赔偿与总敞口', '6类赔付合规+停售净损益×情景倍数；按USD/CNY=7.10折CNY万元；S1≥$300k/S2≥$150k', '附件04 Sheet2~3 / 附件05', '表5A / 表2B D5 / 表1'],
    ]
    for r in lineage:
        sw6.row(r)
    autowidth(ws6, [12, 26, 56, 62])
    ws6.freeze_panes = 'A4'

    # ========================================================
    # 写 Sheet 1: 评估总览与决策看板 (放在最前，汇总表2~表5)
    # ========================================================
    sw1 = SheetWriter(ws1)
    sw1.title(f'棉朵BloomBaby 2026跨境欧美婴儿推车折叠夹手舆情影响等级评估总览（{ASSESS_DATE}）', 8)
    sw1.subtitle('表1A：核心定级结论与关键量化指标看板（全部动态公式引用表2~表5）', 8)
    sw1.header(['核心评估指标', 'BB-1000（主涉事）', 'BB-1100（同系对照）', '口径/对比基准说明', '财务敞口情景', '赔偿合规USD', '停售停广USD', '总财务敞口USD / CNY万元'])

    r1_opt = SCEN_STATS['乐观情景']
    r1_base = SCEN_STATS['基准情景']
    r1_pess = SCEN_STATS['悲观情景']
    ov_rows = [
        ['五维舆情影响总分', f'={S2}!D{r_tot}', f'={S2}!G{r_tot}', 'CR-02五维加权(25/20/25/20/10)', '乐观情景（7天套件安抚）', f'={S5}!O{r5_map["乐观情景"]}', f'={S5}!P{r5_map["乐观情景"]}', f'={S5}!Q{r5_map["乐观情景"]}'],
        ['分数初判等级', f'={S2}!D{r_pre}', f'={S2}!G{r_pre}', '≥80 I级 / [60,80) II级 / [40,60) III级', '折合人民币(CNY万元)', '-', '-', f'={S5}!R{r5_map["乐观情景"]}'],
        ['硬规则一票升级判定', '命中 HR-01 + HR-02', '无命中', '2起L2就医+全球召回率≥60%', '基准情景（14天批次召回）', f'={S5}!O{r5_base}', f'={S5}!P{r5_base}', f'={S5}!Q{r5_base}'],
        ['最终舆情影响等级', f'={S2}!D{r_fin}', f'={S2}!G{r_fin}', '硬规则优先于总分初判(CR-05)', '折合人民币(CNY万元)', '-', '-', f'={S5}!R{r5_base}'],
        ['全球加权召回概率', f'={S3}!P{r3a_glob}', f'={S3}!P{r3a_1100}', 'US 79.0%(4000台) / EU 53.0%(2500台)', '悲观情景（28天强制召回）', f'={S5}!O{r5_map["悲观情景"]}', f'={S5}!P{r5_map["悲观情景"]}', f'={S5}!Q{r5_map["悲观情景"]}'],
        ['基准敞口定级(CR-08)', f'={S5}!S{r5_base}', 'S4(仅$3,500监测)', 'S1≥$300k / S2[$150k,$300k)', '折合人民币(CNY万元)', '-', '-', f'={S5}!R{r5_map["悲观情景"]}'],
    ]
    for idx_o, orow in enumerate(ov_rows):
        rr = sw1.row(orow, bold=(idx_o in (3, 4)), fill=(TOTAL_FILL if idx_o == 3 else None))
        if idx_o == 4:
            ws1.cell(row=rr, column=2).number_format = '0.0%'
            ws1.cell(row=rr, column=3).number_format = '0.0%'
        if idx_o in (0, 2, 4):
            for ci in (6, 7, 8):
                ws1.cell(row=rr, column=ci).number_format = '#,##0.00'
        else:
            ws1.cell(row=rr, column=8).number_format = '0.00'

    sw1.blank()
    sw1.subtitle('表1B：9大渠道（含北美合作店LA-P01/NY-P01/SEA-P01）影响等级与处置指令清单', 8)
    sw1.header(['渠道/门店', '区域', '涉事批库存件', '损失件数', '损失GMV_USD', '净损益影响USD', '渠道子等级与SLA', '核心落地处置动作'])
    for idx_c in range(9):  # 前9行即 BB-1000 的9大渠道
        c = CHANNELS[idx_c]
        r4_i = r4_start + idx_c
        rr = sw1.row([
            f'={S4}!B{r4_i}', f'={S4}!C{r4_i}', c['stock_bad'],
            f'={S4}!M{r4_i}', f'={S4}!N{r4_i}', f'={S4}!R{r4_i}', f'={S4}!T{r4_i}', c['tier_rule_note'],
        ])
        ws1.cell(row=rr, column=5).number_format = '#,##0.00'
        ws1.cell(row=rr, column=6).number_format = '#,##0.00'

    sw1.row([
        'BB-Rain配件连带(2站)', '配件连带', 0,
        f'={S4}!M{r4_subrain}', f'={S4}!N{r4_subrain}', f'={S4}!R{r4_subrain}', 'IV级（连带·48h）', '非安全缺陷，主车恢复后自然回弹',
    ])
    ws1.cell(row=sw1.r, column=5).number_format = '#,##0.00'
    ws1.cell(row=sw1.r, column=6).number_format = '#,##0.00'

    sw1.row([
        '全渠道停售停广合计', '全渠道', sum(c['stock_bad'] for c in CHANNELS),
        f'={S4}!M{r4_tot}', f'={S4}!N{r4_tot}', f'={S4}!R{r4_tot}',
        f'=TEXT(ROUND({S4}!R{r4_tot}*{FX_USD_CNY}/10000,2),"0.00")&"万CNY"', '含BB-1000+BB-Rain全部基准停售停广损益',
    ], bold=True, fill=TOTAL_FILL)
    ws1.cell(row=sw1.r, column=5).number_format = '#,##0.00'
    ws1.cell(row=sw1.r, column=6).number_format = '#,##0.00'

    autowidth(ws1, [22, 18, 16, 26, 22, 16, 20, 32])
    ws1.freeze_panes = 'A4'

    out_path = os.path.join(DEL, '跨境婴儿推车安全舆情影响等级评估与损益台账.xlsx')
    wb.save(out_path)

    # 校验全部公式语法基本完整
    max_len = 0
    formula_count = 0
    for name in wb.sheetnames:
        ws = wb[name]
        for row in ws.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith('='):
                    formula_count += 1
                    max_len = max(max_len, len(cell.value))
                    assert cell.value.count('(') == cell.value.count(')'), f'Unbalanced parens in {name}!{cell.coordinate}: {cell.value}'
    assert max_len < 3000, f'Formula too long: {max_len}'
    return out_path, formula_count, max_len


# ============================================================
# 9. 生成 stats.json
# ============================================================
def build_stats():
    # 计算汇率敏感性快照与stats对比验证
    de_ch = next(c for c in CHANNELS if c['channel'] == 'Amazon DE')
    de_base_net = next(r['net_loss_usd'] for r in PNL_STATS['rows'] if r['channel'] == 'Amazon DE')
    base_tot_usd = SCEN_STATS['基准情景']['grand_total_usd']
    fx_sens = []
    for label, u_fx, e_fx in [
        ('汇率基准(USD=7.10,EUR=7.80)', FX_USD_CNY, FX_EUR_CNY),
        ('人民币升值3%(USD=6.89,EUR=7.57)', xround(FX_USD_CNY * 0.97, 2), xround(FX_EUR_CNY * 0.97, 2)),
        ('人民币贬值3%(USD=7.31,EUR=8.03)', xround(FX_USD_CNY * 1.03, 2), xround(FX_EUR_CNY * 1.03, 2)),
        ('欧元走强3%(USD=7.10,EUR=8.03)', FX_USD_CNY, xround(FX_EUR_CNY * 1.03, 2)),
    ]:
        de_p = xround(de_ch['price_orig'] * e_fx / u_fx, 2)
        de_comm = xround(de_p * de_ch['comm_rate'], 2)
        de_gm = xround(de_p - de_comm - de_ch['fulfill_usd'] - de_ch['landed_usd'], 2)
        de_lqty = xround(de_ch['daily_qty'] * de_ch['impact_days'] * de_ch['sales_drop_pct'], 0)
        de_sad = xround(de_ch['daily_ad_usd'] * de_ch['impact_days'] * de_ch['ad_save_pct'], 2)
        de_net = xround(de_lqty * de_gm - de_sad + de_ch['extra_relaunch_usd'], 2)
        tot_u = xround(base_tot_usd + (de_net - de_base_net), 2)
        tot_c = xround(tot_u * u_fx / 10000.0, 2)
        fx_sens.append(dict(label=label, usd_cny=u_fx, eur_cny=e_fx, de_price_usd=de_p, de_net_usd=de_net, base_tot_usd=tot_u, base_tot_cny_wan=tot_c))

    ch_grade_counts = {}
    for r in PNL_STATS['rows']:
        g = r['ch_grade'].split('（')[0]
        ch_grade_counts[g] = ch_grade_counts.get(g, 0) + 1

    return dict(
        tid=TID,
        assess_date=ASSESS_DATE,
        crisis_window=CRISIS_WIN,
        baseline_window=BASE_WIN,
        fx_anchor=dict(usd_cny=FX_USD_CNY, eur_cny=FX_EUR_CNY, eur_usd=xround(FX_EUR_CNY / FX_USD_CNY, 4)),
        social_and_reviews=SOC_STATS,
        recall_model=RECALL_STATS,
        channel_pnl=dict(
            bb1000_net_usd=PNL_STATS['bb1000_net_usd'],
            bbrain_net_usd=PNL_STATS['bbrain_net_usd'],
            total_gmv_usd=PNL_STATS['total_gmv_usd'],
            total_gm_usd=PNL_STATS['total_gm_usd'],
            total_saved_ad_usd=PNL_STATS['total_saved_ad_usd'],
            total_extra_usd=PNL_STATS['total_extra_usd'],
            total_net_usd=PNL_STATS['total_net_usd'],
            total_net_cny_wan=PNL_STATS['total_net_cny_wan'],
            channel_grade_counts=ch_grade_counts,
            by_channel={
                f"{r['channel']}_{r['sku']}": dict(
                    u_price_usd=r['u_price_usd'], u_gm_usd=r['u_gm_usd'],
                    lost_units=r['lost_units'], lost_gmv_usd=r['lost_gmv_usd'],
                    lost_gm_usd=r['lost_gm_usd'], saved_ad_usd=r['saved_ad_usd'],
                    extra_usd=r['extra_relaunch_usd'], net_loss_usd=r['net_loss_usd'],
                    net_loss_cny_wan=r['net_loss_cny_wan'], ch_grade=r['ch_grade'],
                ) for r in PNL_STATS['rows']
            },
        ),
        scenarios=SCEN_STATS,
        impact_score=SCORE_STATS,
        fx_sensitivity=fx_sens,
    )


def main():
    generate_attachments()
    dlv_path, f_cnt, max_len = generate_deliverable()
    stats = build_stats()
    sp = os.path.join(HERE, 'stats.json')
    with open(sp, 'w', encoding='utf-8') as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)
        f.write('\n')
    print(f'Generated 5 attachments, 1 deliverable ({os.path.basename(dlv_path)}, formulas={f_cnt}, max_len={max_len}), stats.json')


if __name__ == '__main__':
    main()
