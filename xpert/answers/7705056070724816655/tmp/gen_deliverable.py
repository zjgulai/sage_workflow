#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056070724816655 · 交付物《直播商品链接配置表.xlsx》生成。"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056070724816655'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(DEL, exist_ok=True)
der = json.load(open(os.path.join(TMP, 'derived.json')))
results = der['results']

wb = Workbook(); ws = wb.active; ws.title = '链接配置总表'
headers = ['购物车位序', '讲解顺序', 'SKU编码', '商品名称', '类型', '直播展示价(USD)',
           '可挂库存(件)', '限购(件/单)', '挂车判定', '不挂车原因/规则', '合规标签',
           '券标注', '规则依据']
# 按讲解顺序输出全部22条（挂车在前按cart_seq，仍按讲解序混排展示更直观→按seq排序）
sorted_results = sorted(results, key=lambda x: x['seq'])
rows = []
for r in sorted_results:
    rows.append([r['cart_seq'] if r['cart_seq'] != '—' else '—', r['seq'],
                 r['sku'] or '—', r['name'], r['typ'],
                 r['show_price'] if r['show_price'] != '' else r['live_price'],
                 r['stock_cap'], r['limit_qty'] if r['limit_qty'] != '' else '—',
                 r['hang'], r['reason'], r['compliance'] if r['compliance'] else '—',
                 r['coupon_tag'] if r['coupon_tag'] else '—', r['rules']])
W.style_sheet(ws, headers, rows,
              [9, 9, 10, 22, 9, 12, 11, 10, 9, 40, 40, 34, 12],
              '棉朵BloomBaby · TikTok Shop US 双11直播商品链接配置表（场次LIVE-TTUS-20251109-01，配置完成2025-11-09 18:52 UTC-5）',
              notes=['购物车位序=挂车SKU按讲解顺序升序编1..18；不挂车条目不占位（LK-06）。',
                     '可挂库存=min(计划库存,US场可售-安全库存50)；BB-Rain计划800件按可售上限挂696件。',
                     '价格列：挂车SKU为直播展示价；不挂车SKU列示申请价备查。'],
              freeze=4, warn_col=9,
              warn_rows={i for i, r in enumerate(sorted_results, 1) if r['hang'] == '否'})

# ============ Sheet2 校验异常清单 ============
ws2 = wb.create_sheet('校验异常清单')
nohang = [r for r in results if r['hang'] == '否']
partial = [r for r in results if r['hang'] == '是' and r['stock_cap'] < r['plan_stock']]
W.style_sheet(ws2, ['异常类型', 'SKU/条目', '讲解顺序', '问题描述', '规则依据', '处理动作', '状态'], [
    ['价格违规', 'FM-02辅食料理机', 14, '直播申请价$79.00高于站内售价$69.00', 'LK-02',
     '本场不挂车，价格待商品中心核实后下场补配', '已拦截'],
    ['缺货', 'TK-Xmas圣诞主题积木', 19, '库存快照无该SKU记录，US场可售按0处理，扣安全库存后为0', 'LK-03',
     '本场不挂车，讲解环节改推TK-100早教积木', '已拦截'],
    ['赠品不挂车', '双11福袋（随机3款小件）', 21, '赠品福袋不设购物车链接', 'LK-08',
     '仅作口播发放环节，不占购物车位', '合规'],
    ['赠品不挂车', '直播间优惠券礼包', 22, '优惠券礼包不设购物车链接', 'LK-08',
     '仅作口播发放环节，不占购物车位', '合规'],
    ['部分库存', 'BB-Rain婴儿车雨罩', 20, f"计划挂车800件，US场可售746件扣安全库存50后上限696件",
     'LK-03', '按可挂库存696件上架，售罄后自动下架', '已上架(限量)'],
], [12, 24, 9, 52, 8, 40, 12],
    '直播商品链接配置 · 校验异常与边界处理清单', freeze=4)

# ============ Sheet3 统计汇总 ============
ws3 = wb.create_sheet('统计汇总')
hung = [r for r in results if r['hang'] == '是']
W.style_sheet(ws3, ['统计维度', '分组', '数量', '说明'], [
    ['商品池条目', '正装SKU', der['pos_items'], '20个'],
    ['商品池条目', '赠品福袋', 2, '不设链接'],
    ['挂车判定', '挂车', der['hang_n'], f"{der['hang_n']}/20正装={der['hang_n']/20*100:.0f}%"],
    ['挂车判定', '不挂车', 4, '价格违规1+缺货1+赠品2'],
    ['限购分布', '大件限购1件/单', der['limit_dist']['大件'], 'BB-1000/CM-90/CS-200'],
    ['限购分布', '耗材限购5件/单', der['limit_dist']['耗材'], 'NB-DB01/NB-DB02/FW-80'],
    ['限购分布', '其他限购3件/单', der['limit_dist']['其他'], '其余15个挂车SKU'],
    ['合规标签', '二类医疗器械', len(der['med']), 'TP-02·浙械注准2025-00412·仅自营店'],
    ['合规标签', '婴幼儿专用洗护', len(der['wash']), 'BS-300/CM-50'],
    ['券标注', '不参与直播券(大件排除)', len(der['coupon_excl']), 'BB-1000/CM-90'],
    ['库存边界', '部分挂车', len(der['partial']), 'BB-Rain按696件上架'],
], [16, 30, 10, 40], '配置统计汇总', freeze=4)

# ============ Sheet4 口径说明 ============
ws4 = wb.create_sheet('口径说明')
W.style_sheet(ws4, ['项目', '说明'], [
    ['判定依据', '附件02 LK-01~LK-09；可售库存=FBA美西+floor(杭州仓×0.8)，安全库存50件，快照无记录按0'],
    ['价格口径', '直播展示价≤站内售价（SKU主数据建议零售价）；违规不挂车'],
    ['购物车排序', '挂车SKU按讲解顺序升序编位序1..18，不挂车不占位'],
    ['赠品处理', '类型=赠品福袋/优惠券礼包不设购物车链接，仅口播发放'],
    ['提交时限', 'LK-09：开播前30min(19:30)前提交场控系统；本表配置完成时间18:52'],
    ['数据噪声', 'FM-02备注"FBA补货中"不影响本场判定（价格违规已拦截）；库存按18:00快照'],
], [14, 100], '口径与判定说明', freeze=4)
wb.save(os.path.join(DEL, '直播商品链接配置表.xlsx'))
print('saved:', os.path.join(DEL, '直播商品链接配置表.xlsx'))
