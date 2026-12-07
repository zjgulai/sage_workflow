#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705055549913698075 · 生成交付物《直播价格库存核验报告.xlsx》
数据源：tmp/derived.json（gen_data.py 核验引擎输出）
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705055549913698075'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(DEL, exist_ok=True)
D = json.load(open(os.path.join(TMP, 'derived.json')))

wb = Workbook()

# ---- Sheet1 逐项核验明细 ----
ws = wb.active; ws.title = '逐项核验明细'
rows = []
for r in D['results']:
    dr = r['draft']
    exc_txt = '；'.join(f"{e[0]}{e[1]}" for e in r['exceptions']) or '—'
    rows.append([
        r['seq'], r['sku'], r['name'], r['typ'],
        dr['up'], dr['price'], r['off'],
        '一致' if dr['price'] == r['off'] else ('超站内价' if dr['price'] and r['site'] and dr['price'] > r['site'] else '不符'),
        dr['plan'], r['avail'], r['cap'],
        dr['limit'], r['should_limit'],
        '一致' if dr['coupon'] == r['should_cpn'] else '不符',
        '齐全' if dr['comp'] == r['should_comp'] or (not dr['comp'] and not r['should_comp']) else '缺失/不符',
        dr['cart'], r.get('cart_seq') or '—',
        r['mount'], r['mount_reason'], exc_txt])
W.style_sheet(ws, ['讲解序', 'SKU编码', '商品名称', '类型', '草稿上架', '草稿价', '核定价',
                   '价格核验', '草稿计划库存', 'US可售', '可挂库存',
                   '草稿限购', '应限购', '券核验', '合规核验', '草稿序号', '应序号',
                   '核验结论', '结论说明', '异常汇总'], rows,
              [7, 9, 20, 8, 8, 8, 8, 9, 11, 8, 8, 8, 8, 8, 9, 8, 8, 9, 16, 30],
              '棉朵BloomBaby · 直播价格库存逐项核验明细（LIVE-TTUS-20251113-01）',
              notes=['核验规则VP-01~008（附件03）；US可售=FBA美西+floor(杭州×0.8)，安全库存50；'
                     '核定价=附件04价目表；序号按挂车正装讲解序1..N连续编号。'],
              freeze=4)

# ---- Sheet2 异常清单 ----
ws2 = wb.create_sheet('异常清单')
SEV = {'VP-01': '高', 'VP-02': '高', 'VP-03': '高', 'VP-04': '中', 'VP-05': '中',
       'VP-06': '高', 'VP-07': '低'}
rows2 = [[e['seq'], e['sku'], e['name'], e['rule'], e['item'], e['draft'], e['fix'],
          SEV[e['rule']], '须修正后方可开播'] for e in D['exceptions']]
W.style_sheet(ws2, ['讲解序', 'SKU编码', '商品名称', '规则编号', '核验项', '草稿值',
                    '应为值/处理', '严重度', '处理要求'], rows2,
              [7, 9, 20, 9, 11, 34, 30, 8, 16],
              '核验异常清单（13条，按讲解序排列）',
              notes=['严重度：高=价格/上架/合规/库存类须处理后方可播；中=限购/券标注修正；'
                     '低=序号重排。FM-02价格违规、TK-Xmas缺货、福袋误挂车为不挂车项。'],
              freeze=4)

# ---- Sheet3 修正后配置表 ----
ws3 = wb.create_sheet('修正后配置表')
rows3 = []
for r in D['results']:
    if r['mount'] != '是':
        continue
    sku = r['sku']
    comp = '二类医疗器械备案·浙械注准2025-00412·仅限品牌自营店挂车' if sku == 'TP-02' else \
           ('婴幼儿专用洗护·成人勿食·敏感肌建议先局部试用' if sku in ('BS-300', 'CM-50') else '—')
    cpn = '不参与直播券（大件排除款）' if sku in ('BB-1000', 'BB-1100', 'CM-90') else \
          '直播券专享·满$50减$8·不与店铺券叠加'
    rows3.append([r['cart_seq'], r['seq'], sku, r['name'], r['off'], r['cap'],
                  r['should_limit'], comp, cpn])
W.style_sheet(ws3, ['购物车序号', '讲解序', 'SKU编码', '商品名称', '修正直播价(USD)',
                    '可挂库存(件)', '限购(件/单)', '合规标签', '券标注'], rows3,
              [10, 8, 10, 22, 14, 13, 11, 50, 40],
              '修正后商品链接配置表（18个挂车SKU，按购物车序号1..18）',
              notes=['直播价=核定价（VP-02）；可挂库存=min(计划,可售-50)（VP-03）；'
                     '限购按VP-04；合规标签按VP-06补标；券标注按VP-05。'],
              freeze=4)

# ---- Sheet4 汇总统计 ----
ws4 = wb.create_sheet('汇总统计')
rows4 = [
    ['商品池总条目', 22, '20个正装SKU+2个赠品'],
    ['草稿上架意向=是', 21, '20正装+1福袋'],
    ['核验后挂车', D['mounted'], '18个正装SKU'],
    ['不挂车', 4, 'FM-02价格违规/TK-Xmas缺货/福袋误挂/券礼包本不挂'],
    ['异常条目总数', len(D['exceptions']), '覆盖VP-01~VP-07全部规则'],
    ['异常SKU行数', len(D['exc_row_skus']), '占商品池22条的59.1%（13/22）'],
]
for rule in ['VP-01', 'VP-02', 'VP-03', 'VP-04', 'VP-05', 'VP-06', 'VP-07']:
    rows4.append([f'{rule}异常数', D['rule_counts'][rule], ''])
rows4 += [
    ['价格违规不挂车', 'FM-02', '草稿75.0>站内69.0（核定62.1）'],
    ['价格修正可挂', 'MP-60', '草稿10.8→核定9.8'],
    ['缺货不挂车', 'TK-Xmas', '可售32-安全50<=0'],
    ['库存上限调整', 'BB-Rain', '计划800→可挂696'],
    ['限购修正', 'NB-DB01/CS-200', '耗材3→5；大件3→1'],
    ['券标注修正', 'BF-150/BB-1000', '叠加→不叠加；直播券→不参与'],
    ['合规补标', 'BS-300/TP-02', '洗护提示/医疗器械备案'],
    ['序号重排', 'TK-100/SW-60', '草稿12/11→应11/12'],
    ['赠品误挂', '福袋', 'VP-01不挂车'],
]
W.style_sheet(ws4, ['统计项', '数值', '说明'], rows4, [18, 14, 60],
              '核验汇总统计', freeze=4)

# ---- Sheet5 口径说明 ----
ws5 = wb.create_sheet('口径说明')
W.style_sheet(ws5, ['说明项', '内容'], [
    ['核验对象', '场控提交的《商品链接配置草稿》（附件02），场次LIVE-TTUS-20251113-01'],
    ['核验规则', 'VP-01~008（附件03）；价目券规则见附件04；库存快照见附件05'],
    ['可售口径', 'US场可售=FBA美西+floor(杭州仓可售×0.8)，在途不计、无记录=0；安全库存50件'],
    ['可挂口径', '可挂库存=min(草稿计划库存,可售-50)；可挂<=0不挂车；可挂<计划按可挂上架'],
    ['价格口径', '核定直播价=站内售价×0.9（附件04价目表）；草稿价须精确一致且<=站内价'],
    ['序号口径', '购物车序号=挂车正装按讲解顺序从1连续编号，不挂车条目不占位'],
    ['判定口径', '任一规则异常→该条计入异常清单；价格违规/缺货/赠品误挂→不挂车；其余修正后可挂'],
    ['核验时限', '2025-11-13 19:30前完成（VP-08），本报告为核验留痕'],
], [14, 110], '口径说明', freeze=4)

wb.save(os.path.join(DEL, '直播价格库存核验报告.xlsx'))
print('deliverable saved:', os.path.join(DEL, '直播价格库存核验报告.xlsx'))
