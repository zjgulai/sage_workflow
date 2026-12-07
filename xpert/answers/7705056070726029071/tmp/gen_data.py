#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056070726029071 · 直播场控运营工作流/配置直播商品链接
场景：TikTok Shop UK 达人合作专场 LIVE-TTUK-20251110-01，2025-11-10 19:00(GMT)
开播，达人Lily&Mia(42.3万粉)专场，须按D-LK-01~09完成商品链接配置。
差异点：GBP计价/欧洲仓库存/达人佣金18%/样品登记/医疗器械达人场禁挂/折扣区间校验。
产出：attachments 5份 + tmp/derived.json
"""
import json, os, sys, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056070726029071'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SAFETY_STOCK = 40          # D-LK-03 UK场安全库存
HZ_RATE = 0.6              # 杭州仓→欧洲调拨比例
LIM = {'大件': 1, '耗材': 5, '其他': 3}
MED = {'TP-02'}
COUPON_EXCLUDE = {'BB-1000', 'CM-90'}   # 达人专场券大件排除
DISCOUNT_LO, DISCOUNT_HI = 0.85, 1.0    # D-LK-02 达人价区间[0.85×站内, 站内]
COMMISSION = 0.18          # 达人粉丝10-50万档→18%

def uk_available(eu, hz, status):
    """D-LK-03：UK场可售=FBA欧洲+floor(杭州×0.6)；状态≠正常→0；无记录→0"""
    if status != '正常' or eu is None:
        return 0
    return eu + math.floor(hz * HZ_RATE)

def limit_type(sku):
    if W.SKU_BIG.get(sku):
        return '大件'
    if W.SKU_CAT1.get(sku) == '消耗品':
        return '耗材'
    return '其他'

def gbp(usd):
    return round(usd / 1.27, 2)

# (sku, 名称, 类型, 讲解序, 站内价GBP, 达人申请价GBP, 计划库存, 样品状态)
POOL = [
    ('BB-1000', '轻便婴儿车', '正装', 1, None, None, 70, '已寄样'),
    ('NB-DB01', '纸尿裤日用NB', '正装', 2, None, None, 380, '已寄样'),
    ('CM-90', '护脊婴儿床垫90×190', '正装', 3, None, None, 80, '已寄样'),
    ('BF-150', '防胀气奶瓶150ml', '正装', 4, None, None, 280, '已寄样'),
    ('CS-200', '提篮式安全座椅', '正装', 5, None, None, 55, '已寄样'),
    ('SC-250', '吸管杯250ml', '正装', 6, None, None, 240, '已寄样'),   # 高价违规
    ('NB-DB02', '纸尿裤夜用NB+', '正装', 7, None, None, 320, '已寄样'),
    ('MP-60', '隔尿床笠60×80', '正装', 8, None, None, 800, '已寄样'),   # 部分挂
    ('SW-01', '防惊跳睡袋', '正装', 9, None, None, 130, '未寄样'),
    ('BS-4P', '婴儿床品4件套', '正装', 10, None, None, 150, '已寄样'),
    ('BS-300', '二类婴儿洗发沐浴', '正装', 11, None, None, 260, '未寄样'),
    ('CM-50', '护臀膏50ml', '正装', 12, None, None, 280, '未寄样'),
    ('TK-100', '早教积木100pcs', '正装', 13, None, None, 200, '已寄样'),   # 低价违规
    ('BF-250', '防胀气奶瓶250ml', '正装', 14, None, None, 220, '已寄样'),
    ('FW-80', '婴儿湿巾80抽', '正装', 15, None, None, 360, '已寄样'),
    ('TP-02', '婴儿体温计额温枪', '正装', 16, None, None, 120, '已寄样'),   # 医疗器械禁挂
    ('BB-Rain', '婴儿车雨罩', '正装', 17, None, None, 150, '已寄样'),       # 断货不挂
    (None, '达人粉丝福利福袋', '赠品福袋', 18, 0, 0, 0, '—'),
]

# 达人申请价覆盖（默认=站内×0.9四舍五入到0.01；违规两条手工指定）
CREATOR_PRICE = {'SC-250': 11.50, 'TK-100': 15.00}

# (sku, fba_eu, hz, status)
INV = [
    ('BB-1000', 100, 124, '正常'), ('NB-DB01', 315, 883, '正常'),
    ('CM-90', 103, 385, '正常'), ('BF-150', 226, 794, '正常'),
    ('CS-200', 183, 625, '正常'), ('SC-250', 121, 424, '正常'),
    ('NB-DB02', 274, 560, '正常'), ('MP-60', 382, 595, '正常'),
    ('SW-01', 167, 407, '正常'), ('BS-4P', 262, 780, '正常'),
    ('BS-300', 233, 739, '正常'), ('CM-50', 155, 661, '正常'),
    ('TK-100', 342, 224, '正常'), ('BF-250', 167, 421, '正常'),
    ('FW-80', 166, 738, '正常'), ('TP-02', 366, 609, '正常'),
    ('BB-Rain', 94, 454, '断货补货中'),
]

def evaluate(item, inv_map):
    sku, typ = item['sku'], item['type']
    res = dict(sku=sku, name=item['name'], typ=typ, seq=item['seq'],
               site_gbp=item['site_gbp'], creator_gbp=item['creator_gbp'],
               plan=item['plan'], sample=item['sample'], coupon=item['coupon'])
    if typ != '正装':
        res.update(hang='否', reason='D-LK-08赠品/福利福袋不设购物车链接',
                   show_price='', stock_cap=0, limit_qty='', tag='', cart_seq='—', rules='D-LK-08')
        return res
    eu, hz, status = inv_map.get(sku, (None, None, '无记录'))
    avail = uk_available(eu, hz, status)
    cap = max(0, min(item['plan'], avail - SAFETY_STOCK))
    if cap == 0:
        res.update(hang='否', reason='D-LK-03可售库存扣除安全库存后为0（或断货状态），不挂车',
                   show_price='', stock_cap=0, limit_qty='', tag='', cart_seq='—', rules='D-LK-03')
        return res
    # D-LK-04 医疗器械达人场禁挂
    if sku in MED:
        res.update(hang='否', reason='D-LK-04二类医疗器械TP-02达人专场禁止挂车（仅限品牌自营店）',
                   show_price='', stock_cap=cap, limit_qty='', tag='', cart_seq='—', rules='D-LK-04')
        return res
    # D-LK-02 价格区间校验
    lo, hi = item['site_gbp'] * DISCOUNT_LO, item['site_gbp'] * DISCOUNT_HI
    if item['creator_gbp'] > hi + 1e-9:
        res.update(hang='否', reason='D-LK-02达人价高于站内价，价格违规不挂车',
                   show_price='', stock_cap=cap, limit_qty='', tag='', cart_seq='—', rules='D-LK-02')
        return res
    if item['creator_gbp'] < lo - 1e-9:
        res.update(hang='否', reason='D-LK-02达人价低于站内价85%折扣下限，折扣过深违规不挂车',
                   show_price='', stock_cap=cap, limit_qty='', tag='', cart_seq='—', rules='D-LK-02')
        return res
    lt = limit_type(sku)
    tag = '未寄样·达人凭详情页讲解' if item['sample'] == '未寄样' else ''
    coupon_tag = '不参与达人专场券（大件排除）' if sku in COUPON_EXCLUDE else '达人专场券·满£30减£5·可与达人价叠加'
    res.update(hang='是', reason='通过全部校验', show_price=item['creator_gbp'],
               stock_cap=cap, limit_qty=LIM[lt], tag=tag, coupon_tag=coupon_tag,
               commission=f'{COMMISSION*100:.0f}%', cart_seq='', rules='D-LK-01~D-LK-07,D-LK-09')
    return res


def main():
    inv_map = {s: (e, h, st) for s, e, h, st in INV}
    inv_note = {}
    items = []
    for sku, name, typ, seq, sp, cp, ps, sample in POOL:
        site = gbp(W.SKU_PRICE_USD[sku]) if sku else 0
        creator = CREATOR_PRICE.get(sku, round(site * 0.9, 2)) if sku else 0
        coupon = ('不参与(大件排除)' if sku in COUPON_EXCLUDE else
                  ('—' if typ != '正装' else '达人专场券'))
        items.append(dict(sku=sku, name=name, type=typ, seq=seq, site_gbp=site,
                          creator_gbp=creator, plan=ps, sample=sample, coupon=coupon))
    results = [evaluate(it, inv_map) for it in items]
    hung = sorted([r for r in results if r['hang'] == '是'], key=lambda r: r['seq'])
    for i, r in enumerate(hung, 1):
        r['cart_seq'] = i

    # ============ 附件01 达人与场次 ============
    wb = Workbook(); ws = wb.active; ws.title = '达人与场次'
    W.style_sheet(ws, ['项目', '内容'], [
        ['场次编号', 'LIVE-TTUK-20251110-01'],
        ['平台/站点', 'TikTok Shop UK（GBP）'],
        ['场次类型', '达人合作专场·双11'],
        ['达人', 'Lily&Mia 母婴好物分享（达人ID: CR-UK-0342）'],
        ['达人粉丝量', '42.3万（TikTok UK母婴类目）'],
        ['佣金率档位', '粉丝10-50万档→统一佣金率18%（见附件04）'],
        ['开播时间', '2025-11-10 19:00 (GMT)'],
        ['链接配置截止', '开播前30min，即18:30前完成并提交场控系统'],
        ['坑位费/保底', '坑位费£800；场次GMV保底£5,000（未达保底达人补贴差额50%，见附件04）'],
        ['履约仓', '欧洲仓WH-EU（德国3PL→英国配送）'],
        ['商品池条目', '18条：17个正装SKU+1个达人粉丝福利福袋（讲解顺序1~18）'],
    ], [16, 70], '棉朵BloomBaby · TikTok Shop UK 达人合作专场卡', freeze=4)
    ws2 = wb.create_sheet('商品池')
    W.style_sheet(ws2,
                  ['讲解顺序', 'SKU编码', '商品名称', '类型', '站内售价(GBP)',
                   '达人申请价(GBP)', '计划挂车库存(件)', '样品状态', '券适用性'],
                  [[it['seq'], it['sku'] or '—', it['name'], it['type'], it['site_gbp'],
                    it['creator_gbp'], it['plan'], it['sample'], it['coupon']] for it in items],
                  [9, 10, 22, 9, 13, 14, 13, 10, 16],
                  '达人专场商品池（站内价=SKU主数据折GBP；达人申请价为达人报备价）',
                  notes=['达人申请价须落在[站内价×0.85, 站内价]区间（D-LK-02）；'
                         '样品状态影响链接卡标注（D-LK-06）；赠品福袋不设链接（D-LK-08）。'],
                  freeze=4)
    wb.save(os.path.join(ATT, '附件01_达人专场排期与商品池.xlsx'))

    # ============ 附件02 配置规则 ============
    wb = Workbook(); ws = wb.active; ws.title = '配置规则'
    W.style_sheet(ws, ['规则编号', '规则名称', '判定口径', '动作'], [
        ['D-LK-01', '链接卡要素', '每个挂车SKU生成商品链接卡：SKU编码/达人展示价(GBP)/可挂库存/限购数量/合规与样品标签/佣金率/券标注',
         '按要素完整生成链接卡'],
        ['D-LK-02', '价格区间校验', '达人展示价须∈[站内售价×0.85, 站内售价]；站内售价=SKU主数据USD价÷1.27折GBP',
         '高于站内价→价格违规不挂；低于85%下限→折扣过深违规不挂'],
        ['D-LK-03', '库存校验', 'UK场可售=FBA欧洲仓+floor(杭州仓可售×0.6)，在途不计；快照无记录或状态≠正常→0；安全库存40件',
         '可挂=min(计划,可售-40)；=0→不挂；<计划→按上限上架'],
        ['D-LK-04', '医疗器械限制', '二类医疗器械(TP-02)达人专场禁止挂车，仅限品牌自营店',
         'TP-02本场不挂车'],
        ['D-LK-05', '限购规则', '大件(≥3.0kg)限购1件/单；耗材类限购5件/单；其他限购3件/单',
         '链接卡限购数量按类目填写'],
        ['D-LK-06', '样品与排序', '未寄样SKU挂车须标"未寄样·达人凭详情页讲解"；购物车按讲解顺序升序',
         '链接卡标签+购物车位序1..N'],
        ['D-LK-07', '佣金标注', '达人粉丝10-50万档→佣金率18%，链接卡统一标注；赠品/福袋不计佣金不挂车',
         '链接卡佣金率列=18%'],
        ['D-LK-08', '赠品处理', '类型=赠品福袋/粉丝福利的条目不设购物车链接',
         '赠品标记不挂车，仅口播发放'],
        ['D-LK-09', '配置时限', '开播前30min(18:30 GMT)前完成配置并提交场控系统',
         '配置表记录提交时间戳'],
    ], [10, 16, 62, 40],
        '棉朵BloomBaby · 达人专场商品链接配置规则（D-LK-2025-11版，TTUK达人场适用）',
        notes=['可售口径：FBA欧洲仓可售+杭州仓可售×0.6向下取整（欧洲调拨损耗），在途不计；'
               '安全库存40件；库存快照状态≠"正常"（断货/盘点）按可售0处理。',
               '达人价区间：[站内价×0.85, 站内价]；站内价GBP=USD建议零售价÷1.27。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件02_达人直播链接配置规则.xlsx'))

    # ============ 附件03 欧洲仓库存 ============
    wb = Workbook(); ws = wb.active; ws.title = '库存快照'
    rows = []
    for sku, eu, hz, st in INV:
        avail = uk_available(eu, hz, st)
        rows.append([sku, W.SKU_NAME.get(sku, ''), eu, hz, avail, st])
    W.style_sheet(ws, ['SKU编码', '商品名称', 'FBA欧洲仓可售(件)', '杭州仓可售(件)',
                       'UK场可售合计(件)', '库存状态'],
                  rows, [10, 20, 16, 14, 17, 12],
                  '棉朵BloomBaby · 欧洲仓库存可售快照（2025-11-09 18:00 GMT）',
                  notes=['UK场可售合计=FBA欧洲+floor(杭州仓×0.6)；在途不计；'
                         '状态=断货补货中/盘点中→可售按0处理；BB-Rain本场断货。'],
                  freeze=4)
    wb.save(os.path.join(ATT, '附件03_欧洲仓库存与在售状态.xlsx'))

    # ============ 附件04 佣金与结算 ============
    wb = Workbook(); ws = wb.active; ws.title = '佣金规则'
    W.style_sheet(ws, ['项目', '内容'], [
        ['达人粉丝量', '42.3万 → 命中"10-50万粉"档'],
        ['佣金率', '18%（对达人专场实付GMV计提）'],
        ['佣金分档', '<10万粉→15%；10-50万粉→18%；≥50万粉→20%'],
        ['佣金基数', '达人链接成交实付金额（含达人价折扣后）；退款/取消单不计；赠品福袋不计佣金'],
        ['结算账期', 'T+15（每月15日对账打款）'],
        ['达人专场券', 'BBUK5：满£30减£5，适用挂车正装SKU；大件排除（BB-1000/CM-90）；可与达人价叠加'],
        ['坑位费/保底', '坑位费£800已付；场次GMV保底£5,000，未达保底达人获差额50%补贴'],
        ['样品规则', '讲解SKU须完成寄样；未寄样SKU链接卡须标注"未寄样·达人凭详情页讲解"'],
    ], [16, 90], '棉朵BloomBaby · 达人佣金分档与结算规则（TTUK专场）', freeze=4)
    ws2 = wb.create_sheet('正装SKU价目')
    W.style_sheet(ws2, ['SKU编码', '商品名称', '站内售价(GBP)', '达人申请价(GBP)',
                        '折扣率', '券适用'],
                  [[it['sku'], it['name'], it['site_gbp'], it['creator_gbp'],
                    f"{it['creator_gbp']/it['site_gbp']*100:.1f}%" if it['site_gbp'] else '—',
                    '排除' if it['sku'] in COUPON_EXCLUDE else '适用']
                   for it in items if it['type'] == '正装'],
                  [10, 22, 14, 15, 9, 8], '正装SKU达人价目（达人价以商品池为准，此表供核对）', freeze=4)
    wb.save(os.path.join(ATT, '附件04_达人佣金分档与结算规则.xlsx'))

    # ============ 附件05 达人履约与历史场次 ============
    wb = Workbook(); ws = wb.active; ws.title = '达人履约'
    W.style_sheet(ws, ['场次', '日期', '挂车SKU数', '场观(万)', 'GMV(£)', '佣金率', '违规记录', '备注'], [
        ['LIVE-TTUK-20251019-01', '2025-10-19', 14, 8.2, 6200, '18%', '无', '秋季睡袋专场'],
        ['LIVE-TTUK-20251026-01', '2025-10-26', 15, 9.5, 7800, '18%', '无', '双11预热'],
        ['LIVE-TTUK-20251102-01', '2025-11-02', 16, 11.3, 9400, '18%', '1次话术提醒', '达人口播绝对化用语被提醒'],
        ['LIVE-TTUK-20251106-01', '2025-11-06', 12, 7.8, 5100, '18%', '无', '小家电专场'],
    ], [22, 11, 10, 10, 10, 9, 14, 22],
        'Lily&Mia 达人历史场次履约数据（粉丝量42.3万档→佣金18%）',
        notes=['历史场次佣金率均为18%（粉丝量档位未变）；2025-11-02场次有1次话术提醒记录，'
               '本场配置须关注合规标签完整性。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件05_达人履约与历史场次数据.xlsx'))

    # ============ derived.json ============
    hung_n = len(hung)
    derived = dict(
        snap='2025-11-10 18:30', scene='LIVE-TTUK-20251110-01', creator='Lily&Mia',
        commission='18%', total_items=len(items), pos_items=17,
        hang_n=hung_n, nohang_n=len(items) - hung_n,
        nohang=[{'sku': r['sku'], 'name': r['name'], 'reason': r['reason'], 'rules': r['rules']}
                for r in results if r['hang'] == '否'],
        partial=[{'sku': r['sku'], 'plan': r['plan'], 'cap': r['stock_cap']}
                 for r in results if r['hang'] == '是' and r['stock_cap'] < r['plan']],
        unsampled=[r['sku'] for r in results if r['hang'] == '是' and r['tag'].startswith('未寄样')],
        coupon_excl=[r['sku'] for r in results if r['hang'] == '是' and '不参与' in r['coupon_tag']],
        limit_dist={lt: sum(1 for r in hung if limit_type(r['sku']) == lt) for lt in LIM},
        results=[{k: r.get(k, '') for k in ['sku', 'name', 'typ', 'seq', 'site_gbp',
                                           'creator_gbp', 'plan', 'sample', 'hang', 'reason',
                                           'show_price', 'stock_cap', 'limit_qty', 'tag',
                                           'coupon_tag', 'commission', 'cart_seq', 'rules']}
                 for r in results])
    json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
              ensure_ascii=False, indent=1, default=str)
    print('items:', len(items), '挂车:', hung_n, '不挂:', len(items) - hung_n)
    print('不挂:', [(r['sku'] or r['name'], r['reason'][:30]) for r in results if r['hang'] == '否'])
    print('部分挂:', derived['partial'], '未寄样:', derived['unsampled'],
          'limit:', derived['limit_dist'], '券排除:', derived['coupon_excl'])
    print('cart:', [(r['cart_seq'], r['sku']) for r in hung])


if __name__ == '__main__':
    main()
