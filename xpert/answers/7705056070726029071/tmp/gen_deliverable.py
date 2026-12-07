#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056070726029071 · 交付物《达人专场商品链接配置表.xlsx》生成。"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056070726029071'
TMP = os.path.join(BASE, 'tmp'); DEL = os.path.join(BASE, 'deliverables')
os.makedirs(DEL, exist_ok=True)
der = json.load(open(os.path.join(TMP, 'derived.json')))
results = der['results']

wb = Workbook(); ws = wb.active; ws.title = '链接配置总表'
headers = ['购物车位序', '讲解顺序', 'SKU编码', '商品名称', '类型', '达人展示价(GBP)',
           '可挂库存(件)', '限购(件/单)', '挂车判定', '不挂车原因/规则', '样品与合规标签',
           '券标注', '佣金率', '规则依据']
sorted_results = sorted(results, key=lambda x: x['seq'])
rows = []
for r in sorted_results:
    rows.append([r['cart_seq'], r['seq'], r['sku'] or '—', r['name'], r['typ'],
                 r['show_price'] if r['show_price'] != '' else r['creator_gbp'],
                 r['stock_cap'], r['limit_qty'] if r['limit_qty'] != '' else '—',
                 r['hang'], r['reason'],
                 (r['tag'] or '—'),
                 r['coupon_tag'] if r['coupon_tag'] else '—',
                 r['commission'] if r.get('commission') else '—', r['rules']])
W.style_sheet(ws, headers, rows,
              [9, 9, 10, 20, 9, 14, 11, 10, 9, 42, 24, 30, 8, 16],
              '棉朵BloomBaby · TikTok Shop UK 达人专场商品链接配置表（场次LIVE-TTUK-20251110-01，配置完成2025-11-10 18:22 GMT）',
              notes=['购物车位序=挂车SKU按讲解顺序升序编1..13；不挂车条目不占位（D-LK-06）。',
                     '可挂库存=min(计划库存,UK场可售-安全库存40)；UK场可售=FBA欧洲+floor(杭州×0.6)；MP-60计划800件按上限挂699件。',
                     '价格列：挂车SKU为达人展示价；不挂车SKU列示申请价备查；佣金率18%（达人粉丝10-50万档）。'],
              freeze=4, warn_col=9,
              warn_rows={i for i, r in enumerate(sorted_results, 1) if r['hang'] == '否'})

# ============ Sheet2 校验异常清单 ============
ws2 = wb.create_sheet('校验异常清单')
W.style_sheet(ws2, ['异常类型', 'SKU/条目', '讲解顺序', '问题描述', '规则依据', '处理动作', '状态'], [
    ['价格违规-高于站内', 'SC-250吸管杯250ml', 6, '达人申请价£11.50高于站内售价£10.16', 'D-LK-02',
     '本场不挂车，达人价按[站内×0.85,站内]区间重新报备后下场补配', '已拦截'],
    ['价格违规-折扣过深', 'TK-100早教积木100pcs', 13, '达人申请价£15.00低于站内价×0.85下限£16.67', 'D-LK-02',
     '本场不挂车，达人价不得低于站内价85%，待达人调整报备价', '已拦截'],
    ['医疗器械限制', 'TP-02婴儿体温计额温枪', 16, '二类医疗器械达人专场禁止挂车，仅限品牌自营店', 'D-LK-04',
     '本场不挂车，TP-02改由品牌自营店链接承接', '已拦截'],
    ['断货', 'BB-Rain婴儿车雨罩', 17, '库存快照状态=断货补货中，UK场可售按0处理', 'D-LK-03',
     '本场不挂车，讲解环节改推BB-1000轻便婴儿车', '已拦截'],
    ['赠品不挂车', '达人粉丝福利福袋', 18, '赠品/福利福袋不设购物车链接', 'D-LK-08',
     '仅作口播发放环节，不占购物车位', '合规'],
    ['部分库存', 'MP-60隔尿床笠60×80', 8, f"计划挂车800件，UK场可售739件(382+floor(595×0.6))扣安全库存40后上限699件",
     'D-LK-03', '按可挂库存699件上架，售罄后自动下架', '已上架(限量)'],
], [16, 22, 9, 58, 8, 42, 12],
    '达人专场商品链接配置 · 校验异常与边界处理清单', freeze=4)

# ============ Sheet3 统计汇总 ============
ws3 = wb.create_sheet('统计汇总')
hung = [r for r in results if r['hang'] == '是']
W.style_sheet(ws3, ['统计维度', '分组', '数量', '说明'], [
    ['商品池条目', '正装SKU', der['pos_items'], '17个'],
    ['商品池条目', '赠品福袋', 1, '不设链接'],
    ['挂车判定', '挂车', der['hang_n'], f"{der['hang_n']}/17正装={der['hang_n']/17*100:.0f}%"],
    ['挂车判定', '不挂车', der['nohang_n'], '价格违规2+医疗器械1+断货1+赠品1'],
    ['限购分布', '大件限购1件/单', der['limit_dist']['大件'], 'BB-1000/CM-90/CS-200'],
    ['限购分布', '耗材限购5件/单', der['limit_dist']['耗材'], 'NB-DB01/NB-DB02/FW-80'],
    ['限购分布', '其他限购3件/单', der['limit_dist']['其他'], '其余10个挂车SKU'],
    ['样品标注', '未寄样标注', len(der['unsampled']), 'SW-01/BS-300/CM-50→"未寄样·达人凭详情页讲解"'],
    ['券标注', '大件排除达人专场券', len(der['coupon_excl']), 'BB-1000/CM-90→不参与BBUK5券'],
    ['佣金率', '达人专场统一佣金率', 1, '18%（粉丝10-50万档），挂车13条均标注'],
    ['库存边界', '部分挂车', len(der['partial']), 'MP-60按699件上架'],
], [16, 30, 10, 44], '配置统计汇总', freeze=4)

# ============ Sheet4 口径说明 ============
ws4 = wb.create_sheet('口径说明')
W.style_sheet(ws4, ['项目', '说明'], [
    ['判定依据', '附件02 D-LK-01~D-LK-09；UK场可售=FBA欧洲+floor(杭州仓×0.6)，安全库存40件，快照状态≠正常按0'],
    ['价格口径', '达人展示价须∈[站内价×0.85, 站内价]；站内价GBP=USD建议零售价÷1.27；区间外不挂车'],
    ['购物车排序', '挂车SKU按讲解顺序升序编位序1..13，不挂车不占位'],
    ['医疗器械', 'TP-02二类医疗器械达人专场禁挂（D-LK-04），仅品牌自营店可挂'],
    ['佣金与券', '佣金率18%对实付GMV计提、T+15结算；BBUK5券满£30减£5可与达人价叠加、大件排除'],
    ['赠品处理', '类型=赠品福袋/粉丝福利不设购物车链接，仅口播发放'],
    ['提交时限', 'D-LK-09：开播前30min(18:30 GMT)前提交场控系统；本表配置完成时间18:22'],
    ['数据噪声', 'BB-Rain备注"断货补货中"属真实拦截信号非噪声；库存按2025-11-09 18:00快照'],
], [14, 104], '口径与判定说明', freeze=4)
wb.save(os.path.join(DEL, '达人专场商品链接配置表.xlsx'))
print('saved:', os.path.join(DEL, '达人专场商品链接配置表.xlsx'))
