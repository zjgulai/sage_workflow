#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705055549913698075 · 直播策划与排品工作流/核验直播价格库存
场景：棉朵BloomBaby TikTok Shop US 双11返场专场 LIVE-TTUS-20251113-01，
2025-11-13 20:00(UTC-5)开播。场控已提交《商品链接配置草稿》（附件02），
直播运营专员须在19:30前按VP-01~008核验规则+附件03库存快照+附件04价目券规则，
输出逐项核验结论、异常清单与修正后配置表。
产出：attachments 5份 + tmp/derived.json（核验引擎口径）
"""
import json, os, sys, math
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
from openpyxl import Workbook

BASE = '/Users/pray/project/xpert/answers/7705055549913698075'
ATT = os.path.join(BASE, 'attachments'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(TMP, exist_ok=True)

SAFETY_STOCK = 50
HANGZHOU_RATE = 0.8
LIM = {'大件': 1, '耗材': 5, '其他': 3}
COUPON_EXCLUDE = {'BB-1000', 'BB-1100', 'CM-90'}
MED_TXT = '二类医疗器械备案·浙械注准2025-00412·仅限品牌自营店挂车'
WASH_TXT = '婴幼儿专用洗护·成人勿食·敏感肌建议先局部试用'
COUPON_OK = '直播券专享·满$50减$8·不与店铺券叠加'
COUPON_EXC = '不参与直播券（大件排除款）'


def us_available(fba, hz):
    if fba is None:
        return 0
    return fba + math.floor(hz * HANGZHOU_RATE)


def limit_type(sku):
    if W.SKU_BIG.get(sku):
        return '大件'
    if W.SKU_CAT1.get(sku) == '消耗品':
        return '耗材'
    return '其他'


def official_price(sku):
    """VP-02：核定直播价=附件04价目表（=站内售价×0.9四舍五入至0.1）"""
    return round(W.SKU_PRICE_USD[sku] * 0.9, 1)


def req_compliance(sku):
    if sku == 'TP-02':
        return MED_TXT
    if sku in ('BS-300', 'CM-50'):
        return WASH_TXT
    return ''


# ============================================================
# 附件01 商品池（22条：20正装+2赠品）——主数据，不含草稿
# (讲解序, sku, 名称, 类型, cat1, kg, site)
# ============================================================
POOL = [
    (1, 'NB-DB01', '纸尿裤日用NB', '正装'), (2, 'FW-80', '婴儿湿巾80抽', '正装'),
    (3, 'BF-150', '防胀气奶瓶150ml', '正装'), (4, 'SC-250', '吸管杯250ml', '正装'),
    (5, 'BB-1000', '轻便婴儿车', '正装'), (6, 'CM-90', '护脊婴儿床垫90×190', '正装'),
    (7, 'CS-200', '提篮式安全座椅', '正装'), (8, 'FM-02', '辅食料理机', '正装'),
    (9, 'BS-4P', '婴儿床品4件套', '正装'), (10, 'TK-Xmas', '圣诞主题积木', '正装'),
    (11, 'MB-300', '新生儿提篮', '正装'), (12, 'BB-Rain', '婴儿车雨罩', '正装'),
    (13, 'TK-100', '早教积木100pcs', '正装'), (14, 'SW-60', '婴儿感统球60cm', '正装'),
    (15, 'PT-03', '恒温水壶1.5L', '正装'), (16, 'NB-DB02', '纸尿裤夜用NB+', '正装'),
    (17, 'MP-60', '隔尿床笠60×80', '正装'), (18, 'BS-300', '二类婴儿洗发沐浴', '正装'),
    (19, 'TP-02', '婴儿体温计额温枪', '正装'), (20, 'BB-1100', '双人折叠婴儿车', '正装'),
    (21, None, '双11爆款福袋（随机3款小件）', '赠品福袋'),
    (22, None, '直播间优惠券礼包', '赠品福袋'),
]

# ============================================================
# 附件02 场控配置草稿（待核验对象）——含13处埋点异常
# (讲解序, 上架意向, 草稿直播价, 草稿计划库存, 草稿限购, 草稿券标注,
#  草稿合规标签, 草稿购物车序号)
# ============================================================
DRAFT = {
    1:  ('是', 8.9, 400, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 1),      # 限购应5
    2:  ('是', 4.4, 400, 5, '直播券专享·满$50减$8·不与店铺券叠加', '', 2),      # 通过
    3:  ('是', 8.0, 300, 3, '直播券专享·满$50减$8·可与店铺券叠加', '', 3),      # 券叠加错
    4:  ('是', 11.6, 250, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 4),     # 通过
    5:  ('是', 179.1, 80, 1, '直播券专享·满$50减$8·不与店铺券叠加', '', 5),    # 大件券应排除
    6:  ('是', 89.1, 90, 1, '不参与直播券（大件排除款）', '', 6),               # 通过
    7:  ('是', 125.1, 60, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 7),    # 限购应1
    8:  ('是', 75.0, 150, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 8),    # 价>站内69
    9:  ('是', 35.9, 160, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 8),     # 通过→应8
    10: ('是', 31.4, 180, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 10),   # 缺货不应上架
    11: ('是', 107.1, 80, 1, '直播券专享·满$50减$8·不与店铺券叠加', '', 9),    # 通过→应9
    12: ('是', 13.4, 800, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 10),   # 计划超可挂→应10
    13: ('是', 22.4, 220, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 12),   # 序号应11(对调)
    14: ('是', 17.9, 200, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 11),   # 序号应12(对调)
    15: ('是', 29.6, 120, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 13),   # 通过→应13
    16: ('是', 10.7, 350, 5, '直播券专享·满$50减$8·不与店铺券叠加', '', 14),   # 通过→应14
    17: ('是', 10.8, 260, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 15),   # 价应9.8→应15
    18: ('是', 8.0, 280, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 16),    # 合规缺失→应16
    19: ('是', 26.9, 130, 3, '直播券专享·满$50减$8·不与店铺券叠加', '', 17),   # 合规缺失→应17
    20: ('是', 260.1, 100, 1, '不参与直播券（大件排除款）', '', 18),            # 通过→应18
    21: ('是', 0, 0, '', '—', '', ''),                                        # 福袋应不挂车
    22: ('否', 0, 0, '', '—', '', ''),                                         # 通过
}

# ============================================================
# 附件03 库存快照（fba美西, 杭州）
# ============================================================
INV = {
    'NB-DB01': (365, 883), 'FW-80': (511, 738), 'BF-150': (404, 794),
    'SC-250': (177, 424), 'BB-1000': (91, 124), 'CM-90': (356, 385),
    'CS-200': (138, 625), 'FM-02': (151, 895), 'BS-4P': (371, 780),
    'TK-Xmas': (20, 15), 'MB-300': (81, 149), 'BB-Rain': (383, 454),
    'TK-100': (566, 224), 'SW-60': (142, 767), 'PT-03': (260, 355),
    'NB-DB02': (345, 560), 'MP-60': (531, 595), 'BS-300': (142, 739),
    'TP-02': (392, 609), 'BB-1100': (350, 197),
}
INV_NOTE = {'FM-02': 'FBA仓补货中，3日到仓', 'TK-Xmas': '清仓款库存极低'}


def verify(seq):
    """对单个商品池条目执行VP-01~008核验，返回核验dict"""
    ent = next(e for e in POOL if e[0] == seq)
    dseq, sku, name, typ = ent
    up, dp, dplan, dlimit, dcpn, dcomp, dcart = DRAFT[seq]
    site = W.SKU_PRICE_USD.get(sku)
    cat1 = W.SKU_CAT1.get(sku); kg = W.SKU[sku][1] if sku else 0
    off = official_price(sku) if sku else 0
    fba, hz = INV.get(sku, (None, None)) if sku else (None, None)
    avail = us_available(fba, hz)
    cap = max(0, min(dplan, avail - SAFETY_STOCK)) if typ == '正装' else 0
    lt = limit_type(sku) if sku else ''
    should_limit = LIM[lt] if sku else ''
    should_cpn = COUPON_EXC if sku in COUPON_EXCLUDE else COUPON_OK
    should_comp = req_compliance(sku) if sku else ''
    res = dict(seq=seq, sku=sku or '—', name=name, typ=typ, site=site,
               draft=dict(up=up, price=dp, plan=dplan, limit=dlimit,
                          coupon=dcpn, comp=dcomp, cart=dcart),
               avail=avail, cap=cap, off=off, lt=lt,
               should_limit=should_limit, should_cpn=should_cpn,
               should_comp=should_comp, exceptions=[])

    # VP-01 上架资格：非正装不得挂车
    if typ != '正装':
        if up == '是':
            res['exceptions'].append(('VP-01', '上架意向', '草稿=上架', '赠品/福袋不设购物车链接'))
        res['mount'] = '否'
        res['mount_reason'] = 'VP-01赠品不挂车' if typ != '正装' else ''
        return res
    # VP-03 库存：可挂<=0 → 不挂车
    if cap <= 0:
        res['exceptions'].append(('VP-03', '可挂库存', f'可售{avail}-安全{SAFETY_STOCK}<=0',
                                  '缺货不挂车'))
        res['mount'] = '否'; res['mount_reason'] = 'VP-03缺货不挂车'
        return res
    # VP-02 价格：草稿价>站内价 → 价格违规不挂车；≠核定价 → 修正
    price_bad = False
    if dp > site:
        res['exceptions'].append(('VP-02', '直播价', f'草稿{dp}>站内{site}',
                                  f'价格违规不挂车（核定价{off}）'))
        price_bad = True
    elif abs(dp - off) > 1e-9:
        res['exceptions'].append(('VP-02', '直播价', f'草稿{dp}≠核定{off}',
                                  f'按核定价{off}修正'))
    if price_bad:
        res['mount'] = '否'; res['mount_reason'] = 'VP-02价格违规不挂车'
        return res
    # VP-04 限购
    if dlimit != should_limit:
        res['exceptions'].append(('VP-04', '限购', f'草稿{dlimit}件/单', f'应{should_limit}件/单({lt})'))
    # VP-05 券
    if dcpn != should_cpn:
        res['exceptions'].append(('VP-05', '券标注', '草稿标注与规则不符',
                                  '排除款' if sku in COUPON_EXCLUDE else '适用款'))
    # VP-06 合规
    if (dcomp or '') != should_comp:
        res['exceptions'].append(('VP-06', '合规标签', '草稿缺失/不符',
                                  '应补标' if should_comp else '应为空'))
    # VP-03 库存上限：计划>可挂 → 调整
    if dplan > cap:
        res['exceptions'].append(('VP-03', '计划库存', f'计划{dplan}>可挂{cap}',
                                  f'按可挂{cap}上架'))
    res['mount'] = '是'
    res['mount_reason'] = '核验通过（含修正项）' if res['exceptions'] else '核验通过'
    return res


def main():
    results = [verify(s) for s, *_ in POOL]
    # VP-07 购物车序号复算：挂车正装按讲解序从1连续编号
    mounted = [r for r in results if r['mount'] == '是']
    for i, r in enumerate(mounted, 1):
        r['cart_seq'] = i
        if r['draft']['cart'] != i:
            r['exceptions'].append(('VP-07', '购物车序号',
                                    f"草稿{r['draft']['cart']}≠应{i}", '按讲解序重排'))
    # 汇总
    exc_rows = []
    for r in results:
        for rule, item, draft_v, fix in r['exceptions']:
            exc_rows.append(dict(seq=r['seq'], sku=r['sku'], name=r['name'],
                                 rule=rule, item=item, draft=draft_v, fix=fix))
    n_mount = len(mounted)
    n_exc_row = sum(1 for r in results if r['exceptions'])
    print('挂车:', n_mount, '异常行:', n_exc_row, '异常条目:', len(exc_rows))
    for e in exc_rows:
        print(' ', e['seq'], e['sku'], e['rule'], e['item'], '|', e['draft'], '→', e['fix'])

    # ============ 附件01 场次与商品池 ============
    wb = Workbook(); ws = wb.active; ws.title = '场次信息'
    W.style_sheet(ws, ['项目', '内容'], [
        ['场次编号', 'LIVE-TTUS-20251113-01'],
        ['平台/站点', 'TikTok Shop US（USD）'],
        ['场次类型', '品牌自播·双11返场专场'],
        ['开播时间', '2025-11-13 20:00 (UTC-5 美东)'],
        ['核验截止', '开播前30min，即2025-11-13 19:30前完成核验并回执场控'],
        ['核验负责人', '直播运营专员·阿May'],
        ['场控提交人', '小林（海外运营中心·直播组）'],
        ['履约仓', '美西仓WH-US（FBA+三方调拨）'],
        ['商品池条目', '22条：20个正装SKU+2个赠品（讲解顺序1~22）'],
    ], [14, 62], '棉朵BloomBaby · TikTok Shop US 双11返场自播场次卡', freeze=4)
    ws2 = wb.create_sheet('商品池')
    W.style_sheet(ws2, ['讲解顺序', 'SKU编码', '商品名称', '类型', '一级类目',
                        '单件重量(kg)', '站内售价(USD)'], [
        [s, sku or '—', name, typ, W.SKU_CAT1.get(sku, '赠品'),
         W.SKU[sku][1] if sku else '—', W.SKU_PRICE_USD.get(sku, '—')]
        for s, sku, name, typ in POOL],
        [9, 10, 22, 9, 10, 12, 13],
        '直播商品池主数据（讲解顺序=购物车排序基准；核定直播价见附件04）',
        notes=['大件判定=单件重量>=3.0kg（VP-04限购口径）；站内售价为核定零售价，'
               '草稿直播价核验基准见附件04价目表。'], freeze=4)
    wb.save(os.path.join(ATT, '附件01_直播场次与商品池.xlsx'))

    # ============ 附件02 场控配置草稿 ============
    wb = Workbook(); ws = wb.active; ws.title = '配置草稿'
    W.style_sheet(ws, ['讲解顺序', 'SKU编码', '商品名称', '类型', '上架意向',
                       '草稿直播价(USD)', '草稿计划库存(件)', '草稿限购(件/单)',
                       '草稿券标注', '草稿合规标签', '草稿购物车序号'], [
        [s, sku or '—', name, typ] + list(DRAFT[s])
        for s, sku, name, typ in POOL],
        [9, 10, 22, 9, 8, 13, 14, 12, 40, 30, 12],
        '场控提交的《商品链接配置草稿》（LIVE-TTUS-20251113-01，2025-11-13 18:40提交）',
        notes=['本表为待核验草稿，所有字段均为场控填写值；核验结论以VP-01~008规则'
               '（附件03）与附件04价目券规则、附件05库存快照为准。'], freeze=4)
    wb.save(os.path.join(ATT, '附件02_场控配置草稿.xlsx'))

    # ============ 附件03 核验规则 VP-01~008 ============
    wb = Workbook(); ws = wb.active; ws.title = '核验规则'
    W.style_sheet(ws, ['规则编号', '规则名称', '核验口径', '判定与处理'], [
        ['VP-01', '上架资格', '仅类型=正装的SKU可设购物车链接；赠品福袋/优惠券礼包一律不挂车',
         '草稿上架意向=是但类型非正装→异常"赠品误挂车"，修正为不挂车'],
        ['VP-02', '价格核验', '草稿直播价必须=附件04核定直播价（精确一致）；且必须<=站内售价（附件01）',
         '草稿价>站内价→"价格违规"该SKU本场不挂车；草稿价≠核定价但<=站内→"价格不符"按核定价修正'],
        ['VP-03', '库存核验', 'US场可售=FBA美西+floor(杭州仓可售×0.8)，在途不计，快照无记录=0；安全库存50件；可挂=min(草稿计划,可售-50)',
         '可挂<=0→缺货不挂车；可挂<计划→按可挂库存上架并标注"库存上限调整"'],
        ['VP-04', '限购核验', '大件(单件>=3.0kg)限购1件/单；耗材(一级类目=消耗品)限购5件/单；其他限购3件/单',
         '草稿限购≠规则值→"限购错误"按规则值修正'],
        ['VP-05', '券适用核验', '附件04排除款(BB-1000/BB-1100/CM-90)不得标直播券；适用款券标注须含"满$50减$8·不与店铺券叠加"，不得标注可叠加',
         '券标注与规则不符→"券标注错误"按附件04修正'],
        ['VP-06', '合规标签核验', 'TP-02须含"二类医疗器械备案·浙械注准2025-00412·仅限品牌自营店挂车"；BS-300/CM-50须含"婴幼儿专用洗护"提示；其余SKU合规标签应为空',
         '缺失或不符→"合规标签缺失"补标后方可挂车'],
        ['VP-07', '购物车序号核验', '挂车正装按讲解顺序从1连续编号；不挂车条目不占位',
         '草稿序号≠复算值→"序号错误"按讲解序重排'],
        ['VP-08', '核验时限与回执', '开播前30min(19:30)前完成核验；输出逐项结论+异常清单+修正后配置表，回执场控系统',
         '核验报告记录核验时间戳与核验人'],
    ], [10, 14, 66, 52],
        '棉朵BloomBaby · 直播价格库存核验规则（VP-2025-11版，双11返场场次适用）',
        notes=['可售库存口径：FBA美西仓可售+杭州仓可售×0.8向下取整（调拨损耗），在途库存不计入；'
               '安全库存50件为不可售缓冲；快照未收录SKU按可售0处理。',
               '核验顺序建议：VP-01→VP-03→VP-02→VP-04→VP-05→VP-06→VP-07；'
               '任一规则判定不挂车的条目，其余字段仍需在核验明细中列示草稿值备查。'],
        freeze=4)
    wb.save(os.path.join(ATT, '附件03_直播价格库存核验规则.xlsx'))

    # ============ 附件04 价目券与活动规则 ============
    wb = Workbook(); ws = wb.active; ws.title = '活动规则'
    W.style_sheet(ws, ['项目', '内容'], [
        ['场次活动', '双11品牌自播返场专场（LIVE-TTUS-20251113-01）'],
        ['直播券', '满$50减$8（直播间专享券，单笔订单满$50可用，每单限1张）'],
        ['叠加规则', '直播券与店铺优惠券/SAVE10不可叠加'],
        ['券排除款', 'BB-1000、BB-1100、CM-90（大件高客单不参与满减）'],
        ['核定价口径', '核定直播价=站内售价×0.9四舍五入至0.1（见"核定价目"sheet）；草稿价须精确一致'],
        ['价格红线', '任何直播价不得高于站内售价；大促价已含平台补贴'],
        ['合规要求', 'TP-02二类医疗器械须标备案号且仅限品牌自营店；BS-300/CM-50婴幼儿洗护须标"婴幼儿专用"提示'],
        ['赠品规则', '福袋/优惠券礼包由主播口播发放，不设购物车链接、不计库存'],
    ], [12, 95], '棉朵BloomBaby · TikTok Shop US 双11返场直播活动价目与券规则', freeze=4)
    ws2 = wb.create_sheet('核定价目')
    W.style_sheet(ws2, ['SKU编码', '商品名称', '站内售价(USD)', '核定直播价(USD)', '券适用', '合规标签要求'], [
        [sku, W.SKU_NAME[sku], W.SKU_PRICE_USD[sku], official_price(sku),
         '排除' if sku in COUPON_EXCLUDE else '适用', req_compliance(sku) or '—']
        for _, sku, _, typ in POOL if typ == '正装'],
        [10, 22, 13, 15, 8, 60], '正装SKU核定直播价目（VP-02核验基准）', freeze=4)
    wb.save(os.path.join(ATT, '附件04_直播价目券与活动规则.xlsx'))

    # ============ 附件05 库存可售快照 ============
    wb = Workbook(); ws = wb.active; ws.title = '库存快照'
    rows = []
    for s, sku, name, typ in POOL:
        if typ != '正装':
            continue
        fba, hz = INV.get(sku, (None, None))
        avail = us_available(fba, hz)
        rows.append([sku, name, fba if fba is not None else '无记录',
                     hz if hz is not None else '无记录', avail,
                     INV_NOTE.get(sku, '')])
    W.style_sheet(ws, ['SKU编码', '商品名称', 'FBA美西可售(件)', '杭州仓可售(件)',
                       'US场可售合计(件)', '备注'], rows,
                  [10, 22, 15, 14, 17, 30],
                  '棉朵BloomBaby · 分仓库存可售快照（2025-11-13 18:00 UTC-5）',
                  notes=['US场可售合计=FBA美西+floor(杭州仓×0.8)；在途库存不计入；'
                         '安全库存50件；快照未收录SKU按可售0处理。'], freeze=4)
    wb.save(os.path.join(ATT, '附件05_库存可售快照.xlsx'))

    # ============ derived.json ============
    derived = dict(
        scene='LIVE-TTUS-20251113-01', snap='2025-11-13 19:30',
        total=len(POOL), mounted=n_mount, exc_rows=len(exc_rows),
        exc_row_skus=[r['sku'] for r in results if r['exceptions']],
        exceptions=exc_rows,
        results=[{k: r.get(k) for k in ['seq', 'sku', 'name', 'typ', 'site', 'avail', 'cap',
                                       'off', 'lt', 'should_limit', 'should_cpn',
                                       'should_comp', 'mount', 'mount_reason', 'cart_seq']}
                 | {'exceptions': [[e[0], e[1], e[2], e[3]] for e in r['exceptions']]}
                 | {'draft': r['draft']} for r in results],
        rule_counts={rule: sum(1 for e in exc_rows if e['rule'] == rule)
                     for rule in ['VP-01', 'VP-02', 'VP-03', 'VP-04', 'VP-05', 'VP-06', 'VP-07']},
        nomount=[{'seq': r['seq'], 'sku': r['sku'], 'reason': r['mount_reason']}
                 for r in results if r['mount'] == '否'],
        partial=[{'seq': r['seq'], 'sku': r['sku'], 'plan': r['draft']['plan'], 'cap': r['cap']}
                 for r in results if r['mount'] == '是' and r['draft']['plan'] > r['cap']],
    )
    json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'),
              ensure_ascii=False, indent=1, default=str)
    print('derived.json written')


if __name__ == '__main__':
    main()
