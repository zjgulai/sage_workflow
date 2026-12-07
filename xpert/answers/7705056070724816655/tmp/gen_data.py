#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056070724816655 · 直播场控运营工作流/配置直播商品链接
场景：棉朵BloomBaby TikTok Shop US 双11品牌自播专场，2025-11-09 20:00开播，
19:30前场控完成购物车商品链接配置。22个商品池条目（20正装+2赠品福袋）。
产出：attachments 5份 + tmp/derived.json（链接配置判定结果，引擎口径）
"""
import json, os, sys, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705056070724816655'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============================================================
# 规则引擎（与附件02 LK-01~LK-09 一一对应）
# ============================================================
SAFETY_STOCK = 50          # LK-03 安全库存（件）
HANGZHOU_RATE = 0.8        # LK-03 杭州仓可调拨比例
LIM = {'大件': 1, '耗材': 5, '其他': 3}   # LK-05 限购
COUPON_EXCLUDE = {'BB-1000', 'BB-1100', 'CM-90'}  # LK-07 附件04券排除款
MED = {'TP-02'}
WASH = {'BS-300', 'CM-50'}


def us_available(fba, hz):
    """LK-03：US场可售库存 = FBA美西 + floor(杭州仓×0.8)；快照无记录→0"""
    if fba is None:
        return 0
    return fba + math.floor(hz * HANGZHOU_RATE)


def limit_type(sku):
    if sku in W.SKU_BIG and W.SKU_BIG[sku]:
        return '大件'
    if W.SKU_CAT1.get(sku) == '消耗品':
        return '耗材'
    return '其他'


def evaluate(item, inv):
    """item: 商品池行；inv: {sku:(fba,hz)} 或 None。返回判定 dict。"""
    sku = item['sku']; typ = item['type']
    res = dict(sku=sku, name=item['name'], typ=typ, seq=item['seq'],
               live_price=item['live_price'], site_price=item['site_price'],
               plan_stock=item['plan_stock'], coupon=item['coupon'])
    # LK-08 赠品福袋不挂车（最高优先，不再判其他）
    if typ != '正装':
        res.update(hang='否', reason='LK-08赠品/福袋不设购物车链接',
                   show_price='', stock_cap=0, limit_qty='', compliance='',
                   coupon_tag='', cart_seq='—', rules='LK-08')
        return res
    # LK-03 缺货判定
    fba, hz = inv.get(sku, (None, None)) if inv else (None, None)
    avail = us_available(fba, hz)
    stock_cap = max(0, min(item['plan_stock'], avail - SAFETY_STOCK))
    if stock_cap == 0:
        res.update(hang='否', reason='LK-03可售库存扣除安全库存后为0，不挂车',
                   show_price='', stock_cap=0, limit_qty='', compliance='',
                   coupon_tag='', cart_seq='—', rules='LK-03')
        return res
    # LK-02 价格违规判定
    if item['live_price'] > item['site_price']:
        res.update(hang='否', reason='LK-02直播价高于站内售价，价格违规不挂车',
                   show_price='', stock_cap=stock_cap, limit_qty='', compliance='',
                   coupon_tag='', cart_seq='—', rules='LK-02')
        return res
    # LK-04 合规标签
    comp = ''
    if sku in MED:
        comp = '二类医疗器械备案·浙械注准2025-00412·仅限品牌自营店挂车'
    elif sku in WASH:
        comp = '婴幼儿专用洗护·成人勿食·敏感肌建议先局部试用'
    # LK-05 限购
    lt = limit_type(sku)
    limit_qty = LIM[lt]
    # LK-07 券标注
    if sku in COUPON_EXCLUDE:
        coupon_tag = '不参与直播券（大件排除款）'
    else:
        coupon_tag = '直播券专享·满$50减$8·不与店铺券叠加'
    res.update(hang='是', reason='通过全部校验',
               show_price=item['live_price'], stock_cap=stock_cap,
               limit_qty=limit_qty, compliance=comp, coupon_tag=coupon_tag,
               cart_seq='', rules='LK-01~LK-07')
    return res


# ============================================================
# 附件01 场次与商品池（22行：20正装+2赠品）
# ============================================================
# (sku或None, 名称, 类型, 讲解顺序, 直播价USD, 计划库存, 券适用)
POOL = [
    ('NB-DB01', '纸尿裤日用NB', '正装', 1, 8.9, 400, '直播券'),
    ('FW-80', '婴儿湿巾80抽', '正装', 2, 4.4, 400, '直播券'),
    ('BF-150', '防胀气奶瓶150ml', '正装', 3, 8.0, 300, '直播券'),
    ('SC-250', '吸管杯250ml', '正装', 4, 11.6, 250, '直播券'),
    ('NB-DB02', '纸尿裤夜用NB+', '正装', 5, 10.7, 350, '直播券'),
    ('PT-03', '恒温水壶1.5L', '正装', 6, 29.6, 120, '直播券'),
    ('BB-1000', '轻便婴儿车', '正装', 7, 179.0, 80, '不参与(大件排除)'),
    ('CM-90', '护脊婴儿床垫90×190', '正装', 8, 89.0, 90, '不参与(大件排除)'),
    ('CM-50', '护臀膏50ml', '正装', 9, 7.1, 300, '直播券'),
    ('BS-300', '二类婴儿洗发沐浴', '正装', 10, 8.0, 280, '直播券'),
    ('TK-100', '早教积木100pcs', '正装', 11, 22.4, 220, '直播券'),
    ('SW-60', '婴儿感统球60cm', '正装', 12, 17.9, 200, '直播券'),
    ('CS-200', '提篮式安全座椅', '正装', 13, 125.0, 60, '直播券'),
    ('FM-02', '辅食料理机', '正装', 14, 79.0, 150, '直播券'),   # 价格违规：直播价79>站内69
    ('BS-4P', '婴儿床品4件套', '正装', 15, 35.9, 160, '直播券'),
    ('MP-60', '隔尿床笠60×80', '正装', 16, 9.8, 260, '直播券'),
    ('SW-01', '防惊跳睡袋', '正装', 17, 25.1, 140, '直播券'),
    ('TP-02', '婴儿体温计额温枪', '正装', 18, 26.9, 130, '直播券'),
    ('TK-Xmas', '圣诞主题积木', '正装', 19, 31.4, 180, '直播券'),   # 库存快照无记录→缺货
    ('BB-Rain', '婴儿车雨罩', '正装', 20, 13.4, 800, '直播券'),      # 计划库存超可售→部分挂
    (None, '双11福袋（随机3款小件）', '赠品福袋', 21, 0, 0, '—'),
    (None, '直播间优惠券礼包', '赠品福袋', 22, 0, 0, '—'),
]

# ============================================================
# 附件03 库存可售快照（美西/杭州；TK-Xmas无记录）
# ============================================================
# (sku, fba_us, hz, 备注)
INV = [
    ('NB-DB01', 365, 883, ''), ('FW-80', 511, 738, ''), ('BF-150', 404, 794, ''),
    ('SC-250', 177, 424, ''), ('NB-DB02', 345, 560, ''), ('PT-03', 260, 355, ''),
    ('BB-1000', 91, 124, ''), ('CM-90', 356, 385, ''), ('CM-50', 515, 661, ''),
    ('BS-300', 142, 739, ''), ('TK-100', 566, 224, ''), ('SW-60', 142, 767, ''),
    ('CS-200', 138, 625, ''), ('FM-02', 151, 895, 'FBA仓补货中，3日到仓'),
    ('BS-4P', 371, 780, ''), ('MP-60', 531, 595, ''), ('SW-01', 310, 407, ''),
    ('TP-02', 392, 609, ''), ('BB-Rain', 383, 454, ''),
    # TK-Xmas 故意缺失 → 可售按0处理
]


def main():
    inv_map = {s: (f, h) for s, f, h, _ in INV}
    inv_note = {s: n for s, f, h, n in INV}
    items = []
    for sku, name, typ, seq, lp, ps, cp in POOL:
        items.append(dict(sku=sku, name=name, type=typ, seq=seq,
                          live_price=lp, site_price=W.SKU_PRICE_USD.get(sku),
                          plan_stock=ps, coupon=cp))
    results = [evaluate(it, inv_map) for it in items]
    # 购物车位序：挂车正装按讲解顺序升序编1..N
    hung = sorted([r for r in results if r['hang'] == '是'], key=lambda r: r['seq'])
    for i, r in enumerate(hung, 1):
        r['cart_seq'] = i
    # ============ 附件01 场次与商品池 ============
    wb = Workbook(); ws = wb.active; ws.title = '场次信息'
    W.style_sheet(ws, ['项目', '内容'], [
        ['场次编号', 'LIVE-TTUS-20251109-01'],
        ['平台/站点', 'TikTok Shop US（USD）'],
        ['场次类型', '品牌自播·双11专场'],
        ['开播时间', '2025-11-09 20:00 (UTC-5 美东)'],
        ['链接配置截止', '开播前30min，即2025-11-09 19:30前完成并提交场控系统'],
        ['场控负责人', '小林（海外运营中心·直播组）'],
        ['主播', '棉朵BloomBaby官方号'],
        ['履约仓', '美西仓WH-US（FBA+三方调拨）'],
        ['商品池条目', '22条：20个正装SKU+2个赠品福袋（讲解顺序1~22）'],
    ], [16, 60], '棉朵BloomBaby · TikTok Shop US 双11品牌自播场次卡', freeze=4)
    ws2 = wb.create_sheet('商品池')
    W.style_sheet(ws2,
                  ['讲解顺序', 'SKU编码', '商品名称', '类型', '直播展示价(USD)',
                   '站内售价(USD)', '计划挂车库存(件)', '券适用性', '备注'],
                  [[it['seq'], it['sku'] or '—', it['name'], it['type'],
                    it['live_price'], it['site_price'], it['plan_stock'], it['coupon'],
                    '二类医疗器械·备案号浙械注准2025-00412' if it['sku'] in MED else
                    ('大件排除款' if it['sku'] in COUPON_EXCLUDE else '')] for it in items],
                  [9, 10, 22, 9, 12, 12, 13, 15, 14],
                  '直播商品池（讲解顺序=购物车排序基准，LK-06）',
                  notes=['直播展示价为场控申请价，须≤站内售价（LK-02）；'
                         '计划挂车库存为场控申请上限，实际可挂=min(计划,可售-安全库存50)（LK-03）；'
                         '赠品福袋不设购物车链接（LK-08）。'], freeze=4)
    wb.save(os.path.join(ATT, '附件01_直播场次与商品池.xlsx'))

    # ============ 附件02 链接配置规则 ============
    wb = Workbook(); ws = wb.active; ws.title = '配置规则'
    W.style_sheet(ws, ['规则编号', '规则名称', '判定口径', '动作'], [
        ['LK-01', '链接卡要素', '每个挂车SKU生成商品链接卡：SKU编码/直播展示价/可挂库存/限购数量/合规标签/券标注',
         '按要素完整生成链接卡'],
        ['LK-02', '价格锚点校验', '直播展示价≤站内售价（附件01两列）；站内售价以SKU主数据建议零售价为准',
         '直播价>站内价→该SKU本场不挂车，标记“价格违规待核”'],
        ['LK-03', '库存校验', 'US场可售库存=FBA美西+floor(杭州仓可售×0.8)，在途不计；快照无记录视为0；安全库存50件',
         '可挂库存=min(计划库存,可售-50)；可挂=0→不挂车标记缺货；可挂<计划→按可挂库存上架'],
        ['LK-04', '合规标签', '二类医疗器械(TP-02)须标注备案号且仅限品牌自营店挂车；洗护类(BS-300/CM-50)须标注“婴幼儿专用”提示',
         '链接卡合规标签列填写对应标注'],
        ['LK-05', '限购规则', '大件(单件≥3.0kg)限购1件/单；耗材类(一级类目=消耗品)限购5件/单；其他限购3件/单',
         '链接卡限购数量按类目填写'],
        ['LK-06', '购物车排序', '购物车链接按讲解顺序字段升序排列；不挂车条目不占位',
         '输出购物车位序1..N（N=挂车数）'],
        ['LK-07', '券标注', '适用直播券的SKU标注“直播券专享·满$50减$8·不与店铺券叠加”；附件04排除款标注“不参与直播券”',
         '链接卡券标注列填写'],
        ['LK-08', '赠品处理', '类型=赠品福袋/优惠券礼包的条目不设购物车链接',
         '赠品条目标记“不挂车”，仅作讲解环节'],
        ['LK-09', '配置时限', '开播前30min(19:30)前完成配置并提交场控系统；配置后变更须二次确认',
         '配置表记录提交时间戳'],
    ], [10, 16, 60, 44],
        '棉朵BloomBaby · 直播商品链接配置规则（LK-2025-11版，双11场次适用）',
        notes=['可售库存口径：FBA美西仓可售+杭州仓可售×0.8向下取整（调拨损耗），在途库存不计入；'
               '安全库存50件为不可售缓冲。',
               '大件判定：单件重量≥3.0kg（见SKU主数据）；限购按“单笔订单”计。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件02_直播链接配置规则.xlsx'))

    # ============ 附件03 库存可售快照 ============
    wb = Workbook(); ws = wb.active; ws.title = '库存快照'
    rows = []
    for sku, fba, hz, note in INV:
        avail = us_available(fba, hz)
        rows.append([sku, W.SKU_NAME.get(sku, ''), fba, hz, avail, note])
    rows.append(['TK-Xmas', '圣诞主题积木', '无记录', '无记录', 0, '快照无该SKU记录→按可售0处理'])
    W.style_sheet(ws, ['SKU编码', '商品名称', 'FBA美西可售(件)', '杭州仓可售(件)',
                       'US场可售合计(件)', '备注'],
                  rows, [10, 20, 15, 14, 17, 34],
                  '棉朵BloomBaby · 分仓库存可售快照（2025-11-08 18:00 UTC-5）',
                  notes=['US场可售合计=FBA美西+floor(杭州仓×0.8)；在途库存不计入；'
                         '快照未收录SKU（如TK-Xmas）按可售0处理；杭州仓“可售”为可调拨量口径。'],
                  freeze=4)
    wb.save(os.path.join(ATT, '附件03_库存可售快照.xlsx'))

    # ============ 附件04 直播券与活动价目表 ============
    wb = Workbook(); ws = wb.active; ws.title = '活动价目'
    W.style_sheet(ws, ['项目', '内容'], [
        ['场次活动', '双11品牌自播专场（LIVE-TTUS-20251109-01）'],
        ['直播券', '满$50减$8（直播间专享券，单笔订单满$50可用）'],
        ['叠加规则', '直播券与店铺优惠券/SAVE10不可叠加；每单限用1张'],
        ['券排除款', 'BB-1000、BB-1100、CM-90（大件高客单不参与满减）'],
        ['价格口径', '直播展示价为本场专属活动价，不高于站内售价；大促价已含平台补贴'],
        ['赠品规则', '福袋/优惠券礼包由主播口播发放，不设购物车链接、不计库存'],
    ], [14, 90], '棉朵BloomBaby · TikTok Shop US 双11直播活动价目表', freeze=4)
    ws2 = wb.create_sheet('正装SKU活动价')
    W.style_sheet(ws2, ['SKU编码', '商品名称', '站内售价(USD)', '本场直播价(USD)', '券适用'],
                  [[it['sku'], it['name'], it['site_price'], it['live_price'],
                    '排除' if it['sku'] in COUPON_EXCLUDE else '适用']
                   for it in items if it['type'] == '正装'],
                  [10, 22, 13, 15, 8], '正装SKU活动价目（直播价以商品池为准，此表供核对）', freeze=4)
    wb.save(os.path.join(ATT, '附件04_直播券与活动价目表.xlsx'))

    # ============ 附件05 历史场次链接配置回执 ============
    wb = Workbook(); ws = wb.active; ws.title = '历史回执'
    W.style_sheet(ws, ['场次', '日期', '挂车SKU数', '赠品处理', '典型问题', '处理结果'], [
        ['LIVE-TTUS-20251026-01', '2025-10-26', 15, '福袋不挂车', '1个SKU直播价误填高于站内价', '价格校验拦截，改价后上架'],
        ['LIVE-TTUS-20251102-01', '2025-11-02', 18, '券礼包不挂车', '库存快照未更新致超卖风险', '按可售-50重算上限'],
        ['LIVE-TTUK-20251103-01', '2025-11-03', 14, '样品不挂车', '达人橱窗误挂自营限定款', 'TP-02类目限定自营店'],
        ['LIVE-TTUS-20251106-01', '2025-11-06', 16, '福袋不挂车', '限购未按大件/耗材区分', '按LK-05重设限购'],
    ], [22, 11, 10, 14, 34, 30],
        '棉朵BloomBaby · 历史直播场次链接配置回执（格式参考，非本场数据）',
        notes=['本表为历史场次配置结果摘要，仅供格式与常见问题参考；本场判定以附件01~04为准。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件05_历史场次链接配置回执.xlsx'))

    # ============ derived.json ============
    hung_n = len(hung); total_pos = sum(1 for r in results if r['typ'] == '正装')
    derived = dict(
        snap='2025-11-09 19:30', scene='LIVE-TTUS-20251109-01',
        total_items=len(items), pos_items=total_pos,
        hang_n=hung_n, nohang_n=len(items) - hung_n,
        nohang=[{k: r[k] for k in ['sku', 'name', 'typ', 'reason', 'rules']} for r in results if r['hang'] == '否'],
        partial=[{'sku': r['sku'], 'plan': r['plan_stock'], 'cap': r['stock_cap']}
                 for r in results if r['hang'] == '是' and r['stock_cap'] < r['plan_stock']],
        med=[r['sku'] for r in results if r['hang'] == '是' and r['compliance'].startswith('二类')],
        wash=[r['sku'] for r in results if r['hang'] == '是' and r['compliance'].startswith('婴幼儿')],
        coupon_excl=[r['sku'] for r in results if r['hang'] == '是' and '不参与' in r['coupon_tag']],
        limit_dist={lt: sum(1 for r in hung if limit_type(r['sku']) == lt)
                    for lt in ('大件', '耗材', '其他')},
        results=[{k: r[k] for k in ['sku', 'name', 'typ', 'seq', 'live_price', 'site_price',
                                   'plan_stock', 'hang', 'reason', 'show_price', 'stock_cap',
                                   'limit_qty', 'compliance', 'coupon_tag', 'cart_seq', 'rules']}
                 for r in results])
    json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
              ensure_ascii=False, indent=1, default=str)
    print('items:', len(items), '正装:', total_pos, '挂车:', hung_n, '不挂:', len(items) - hung_n)
    print('不挂:', [(r['sku'] or r['name'], r['reason']) for r in results if r['hang'] == '否'])
    print('部分挂:', derived['partial'], 'limit:', derived['limit_dist'])
    print('cart_seq order:', [(r['cart_seq'], r['sku']) for r in hung])


if __name__ == '__main__':
    main()
