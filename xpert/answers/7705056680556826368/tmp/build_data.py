#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务4 build_data：商品上架-配置商品渠道属性
产出 attachments×5 + deliverables×1 + tmp/derived.json
PA-01~10 校验逻辑在此实现，golden/rubric 由 derived.json 驱动。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave92_common as U
import openpyxl
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments')
DEL = os.path.join(BASE, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

# ---------- 0. 与 SKU总表.xlsx 主数据一致性校验（防漂移） ----------
wb = openpyxl.load_workbook('/Users/pray/project/xpert/answers/_shared/data/SKU总表.xlsx')
ws = wb['SKU总表']
master = {}
for row in ws.iter_rows(min_row=3, values_only=True):
    if row[0]:
        master[row[0]] = dict(name=row[1], c1=row[2], c2=row[3], cost=row[5], price=row[6],
                              wt=row[7], vol=row[8])
mismatch = []
for sku, chs in U.LISTING_BATCH:
    a = U.LISTING_SKU_ATTR[sku]; m = master.get(sku)
    if m is None:
        mismatch.append(f'{sku} 不在SKU总表'); continue
    exp = (a[0], a[1], a[2], a[5], a[6], a[3], a[4])
    got = (m['name'], m['c1'], m['c2'], m['cost'], m['price'], m['wt'], m['vol'])
    if exp != got:
        mismatch.append(f'{sku}: attr={exp} master={got}')
assert not mismatch, 'SKU主数据不一致: ' + '; '.join(mismatch)
print('SKU master consistency OK, batch SKUs =', len(U.LISTING_BATCH))

# ---------- 1. 附件 ----------
def save(wbk, fname):
    p = os.path.join(ATT, fname); wbk.save(p); return p

# 附件01 SKU清单与商品资料
wbk = openpyxl.Workbook(); w = wbk.active; w.title = '上架批次SKU清单'
rows = []
for sku, chs in U.LISTING_BATCH:
    a = U.LISTING_SKU_ATTR[sku]
    rows.append([sku, a[0], a[1], a[2], a[7], a[8], a[9], a[10], '是' if a[11] else '否',
                 a[5], a[6], a[3], a[4], '、'.join(chs)])
U.style_sheet(w,
    ['SKU编码', '商品名称', '一级类目', '二级类目', '材质', '认证资质', '卖点文案', '图片数(张)', '有视频',
     '采购成本(USD)', '建议零售价(USD)', '重量(kg)', '体积(m³)', '目标渠道'],
    rows, [10, 22, 9, 9, 18, 20, 24, 9, 8, 11, 13, 9, 9, 26],
    'Q4上架批次SKU清单与商品资料（2025-11）',
    notes=['数据口径：品名/类目/成本/售价/重量/体积与SKU总表2025-10-31快照一致；材质/认证/卖点/图片/视频为商品中心上架资料。'])
save(wbk, '附件01_Q4上架批次SKU清单与商品资料.xlsx')

# 附件02 渠道属性要求矩阵
wbk = openpyxl.Workbook(); w = wbk.active; w.title = '渠道属性要求'
rows = []
for ch, r in U.CHANNEL_ATTR_REQ.items():
    rows.append([ch, r['ch_name'], r['site'], r['ccy'],
                 r['title_len'] if r['title_len'] else '不限', r['bullet_num'] if r['bullet_num'] else '不要求',
                 r['bullet_len'] if r['bullet_len'] else '—', r['img_min'], r['img_max'],
                 r['price_min'], r['price_max'], r['weight_unit'], r['size_unit'],
                 '必需' if r['video_req'] else '不要求',
                 '任一' if r['certs_any'] else '无', '、'.join(r['certs_any']) if r['certs_any'] else '—'])
U.style_sheet(w,
    ['渠道代码', '渠道名称', '站点', '币种', '标题上限(字符)', 'Bullet条数', '单条Bullet上限(字符)',
     '主图最低像素(px)', '图片数上限(张)', '价格下限', '价格上限', '重量单位', '尺寸/体积单位',
     '视频要求', '认证要求方式', '可接受证书代码'],
    rows, [9, 20, 6, 6, 13, 10, 15, 13, 12, 9, 9, 9, 12, 9, 12, 30],
    '渠道属性要求矩阵（2025-11版）',
    notes=['图片数下限按平台通用规范≥3张执行（PA-04）；img_min为主图像素门槛，商品资料未含像素信息时按已提供图片数校验。'])
save(wbk, '附件02_渠道属性要求矩阵.xlsx')

# 附件03 类目映射 + ML西语标题
wbk = openpyxl.Workbook(); w = wbk.active; w.title = '类目映射'
all_c2 = sorted({a[2] for _, chs in U.LISTING_BATCH for a in [U.LISTING_SKU_ATTR[_]]} |
                set(U.CAT_MAP.keys()))
ch_codes = ['AMZ-US', 'AMZ-EU', 'TT-US', 'TT-UK', 'ML-MX', 'SF-US']
rows = []
for c2 in all_c2:
    m = U.CAT_MAP.get(c2, {})
    row = [c2]
    for ch in ch_codes:
        v = m.get(ch)
        row.append(f'{v[0]}|{v[1]}' if v else '未映射')
    rows.append(row)
U.style_sheet(w, ['内部二级类目'] + [f'{c}类目ID|路径' for c in ch_codes],
    rows, [12] + [30] * 6,
    '渠道类目映射表（内部二级类目→渠道类目）',
    notes=['“未映射”表示该渠道无对应类目，按PA-01判定为阻断项，不得自行编造类目ID。'])
w2 = wbk.create_sheet('ML西语标题')
U.style_sheet(w2, ['SKU编码', '商品名称', 'ML-MX西语标题'],
    [[s, U.LISTING_SKU_ATTR[s][0], t] for s, t in U.ML_ES_TITLE.items()],
    [10, 20, 40], 'Mercado Libre MX 西语标题（PA-10）',
    notes=['仅ML-MX站点要求西班牙语标题；未列SKU不得上架ML-MX。'])
save(wbk, '附件03_渠道类目映射表.xlsx')

# 附件04 PA规则
wbk = openpyxl.Workbook(); w = wbk.active; w.title = '属性配置规则'
PA_RULES = [
    ['PA-01', '类目映射', 'SKU二级类目须在附件03存在目标渠道映射；无映射=阻断，不得配置', '阻断'],
    ['PA-02', '标题长度', '标题字符数≤渠道title_len上限（title_len=0表示不限）', '不通过'],
    ['PA-03', 'Bullet规范', 'bullet_num>0的渠道：卖点按“+”拆分生成Bullet，不足条数以材质/规格补齐；每条≤bullet_len，总条数=bullet_num；bullet_num=0不要求', '不通过'],
    ['PA-04', '图片规范', '图片数≥3张且≤渠道img_max', '不通过'],
    ['PA-05', '价格区间', '渠道价=建议零售价USD×coeff×fx(USD→本地币)；须≥price_min、≤price_max、≥MAP底价(=成本×2.2×fx)', '不通过'],
    ['PA-06', '单位换算', 'US站(AMZ-US/TT-US/SF-US)：重量lb=kg×2.20462、体积in³=m³×61023.77；EU/UK/MX站：kg与L(m³×1000)', '不通过'],
    ['PA-07', '认证覆盖', 'SKU认证资质须包含渠道certs_any中至少一个证书代码（子串匹配）；certs_any为空则不要求', '不通过'],
    ['PA-08', '视频要求', 'video_req=必需的渠道，SKU有视频须为“是”', '不通过'],
    ['PA-09', '宣称合规', '卖点文案不得含医疗/疗效宣称词：' + '、'.join(U.BANNED_CLAIMS), '不通过'],
    ['PA-10', 'ML语言', 'ML-MX站点标题必须使用附件03西语标题，不得使用中文标题', '不通过'],
]
U.rule_sheet(w, ['规则编号', '规则名称', '校验口径', '违反后果'],
    PA_RULES, [9, 12, 80, 10], '渠道属性配置校验规则 PA-01~10（2025-11版）',
    notes=['判定顺序：PA-01阻断优先；其余规则独立判定，任一不通过即“待补”；全部通过即“通过”。'])
save(wbk, '附件04_渠道属性配置规则PA-01~10.xlsx')

# 附件05 定价/汇率/MAP参数
wbk = openpyxl.Workbook(); w = wbk.active; w.title = '定价汇率参数'
rows = []
for ch, p in U.CHANNEL_ATTR_REQ.items():
    pr = U.CHANNEL_PRICE[ch]
    rows.append([ch, pr['coeff'], pr['fx'], pr['note'], U.MAP_MULT])
U.style_sheet(w, ['渠道代码', '渠道系数coeff', '汇率fx(USD→本地币)', '计价公式说明', 'MAP底价倍率'],
    rows, [9, 13, 18, 50, 12], '渠道定价与汇率参数（2025-11）',
    notes=['fx口径：EUR×0.91(USD→EUR)、GBP×0.7874(USD→GBP)、MXN×17.32(USD→MXN)、USD×1.0；汇率锚点2025-10均值。'])
w2 = wbk.create_sheet('汇率锚点')
U.style_sheet(w2, ['币种对', '汇率', '说明'], [
    ['USD/CNY', 7.10, 'BRAND_BIBLE §3 2025-10均值'],
    ['EUR/CNY', 7.80, 'BRAND_BIBLE §3'],
    ['MXN/CNY', 0.41, 'BRAND_BIBLE §3'],
    ['USD→EUR', 0.91, 'EUR/CNY÷USD/CNY≈1.099 → USD→EUR×0.91'],
    ['USD→GBP', round(1/1.27, 4), 'GBP/USD=1.27（沿用渠道运营汇率口径）'],
    ['USD→MXN', 17.32, 'USD/CNY÷MXN/CNY≈17.32'],
], [12, 10, 55], '汇率锚点表')
save(wbk, '附件05_渠道定价汇率与MAP参数.xlsx')

# ---------- 2. 配置计算（PA-01~10） ----------
def gen_bullets(sku, req):
    """生成Bullet文案：卖点拆分+'+'补齐至bullet_num条；返回(条数, 是否合规)"""
    a = U.LISTING_SKU_ATTR[sku]
    segs = [s for s in a[9].split('+') if s]
    fillers = [f'{a[7]}材质', f'{a[1]}>{a[2]}类目', '符合平台婴幼儿产品质检标准']
    i = 0
    while len(segs) < req['bullet_num'] and i < len(fillers):
        segs.append(fillers[i]); i += 1
    ok = all(len(s) <= req['bullet_len'] for s in segs) and len(segs) <= req['bullet_num']
    return len(segs), ok, ' / '.join(segs[:3]) + ('…' if len(segs) > 3 else '')

def configure(sku, ch):
    a = U.LISTING_SKU_ATTR[sku]; req = U.CHANNEL_ATTR_REQ[ch]; pr = U.CHANNEL_PRICE[ch]
    viol = []  # (规则, 说明)
    cat = U.CAT_MAP.get(a[2], {}).get(ch)
    if cat is None:
        viol.append(('PA-01', f'{a[2]}类目在{ch}无映射（附件03标注未映射）'))
    # PA-02 标题
    title = U.ML_ES_TITLE.get(sku, a[0]) if ch == 'ML-MX' else a[0]
    if req['title_len'] and len(title) > req['title_len']:
        viol.append(('PA-02', f'标题{len(title)}字符>{req["title_len"]}'))
    # PA-03 bullet
    bnum, bok, bsample = gen_bullets(sku, req)
    if req['bullet_num'] > 0 and not bok:
        viol.append(('PA-03', 'Bullet条数/长度不合规'))
    # PA-04 图片
    if not (3 <= a[10] <= req['img_max']):
        viol.append(('PA-04', f'图片{a[10]}张，要求3~{req["img_max"]}'))
    # PA-05 价格
    price_local = round(a[6] * pr['coeff'] * pr['fx'], 2)
    map_local = round(a[5] * U.MAP_MULT * pr['fx'], 2)
    if not (req['price_min'] <= price_local <= req['price_max']):
        viol.append(('PA-05', f'渠道价{price_local}{req["ccy"]}越界[{req["price_min"]},{req["price_max"]}]'))
    elif price_local < map_local:
        viol.append(('PA-05', f'渠道价{price_local}{req["ccy"]}<MAP底价{map_local}{req["ccy"]}'))
    # PA-06 单位（生成值恒合规，仍记录换算结果）
    us_site = req['site'] == 'US'
    wt_disp = round(a[3] * 2.20462, 2) if req['weight_unit'] == 'lb' else a[3]
    wt_unit = req['weight_unit']
    vol_l = round(a[4] * 1000, 3)
    vol_in3 = round(a[4] * 61023.77, 1)
    vol_disp, vol_unit = (vol_in3, 'in³') if req['size_unit'] == 'in' else (vol_l, 'L')
    # PA-07 认证
    if req['certs_any']:
        hit = [c for c in req['certs_any'] if c in a[8]]
        if not hit:
            viol.append(('PA-07', f'认证"{a[8]}"不含可接受证书{list(req["certs_any"])}'))
    # PA-08 视频
    if req['video_req'] and not a[11]:
        viol.append(('PA-08', '渠道必需视频，SKU无视频'))
    # PA-09 宣称
    bad = [w for w in U.BANNED_CLAIMS if w in a[9]]
    if bad:
        viol.append(('PA-09', f'卖点含禁用宣称词：{"、".join(bad)}'))
    # PA-10 ML语言
    if ch == 'ML-MX':
        if sku not in U.ML_ES_TITLE:
            viol.append(('PA-10', '无ML西语标题'))
        elif any('一' <= c <= '鿿' for c in title):
            viol.append(('PA-10', '标题含中文字符'))
    status = '阻断' if any(v[0] == 'PA-01' for v in viol) else ('待补' if viol else '通过')
    return dict(sku=sku, ch=ch, cat=cat, title=title, bnum=bnum, bsample=bsample,
                img=a[10], wt=wt_disp, wt_unit=wt_unit, vol=vol_disp, vol_unit=vol_unit,
                price=price_local, ccy=req['ccy'], map_local=map_local,
                cert=a[8], video='是' if a[11] else '否', viol=viol, status=status)

configs = []
for sku, chs in U.LISTING_BATCH:
    for ch in chs:
        configs.append(configure(sku, ch))

n_pass = sum(1 for c in configs if c['status'] == '通过')
n_pend = sum(1 for c in configs if c['status'] == '待补')
n_block = sum(1 for c in configs if c['status'] == '阻断')
print(f'configs={len(configs)} 通过={n_pass} 待补={n_pend} 阻断={n_block}')
for c in configs:
    if c['viol']:
        print(' ', c['sku'], c['ch'], c['status'], '->', '; '.join(f'{r}:{d}' for r, d in c['viol']))

# ---------- 3. 交付物 ----------
wbk = openpyxl.Workbook()
w = wbk.active; w.title = '渠道属性配置表'
warn = {i + 1 for i, c in enumerate(configs) if c['status'] != '通过'}
rows = []
for c in configs:
    a = U.LISTING_SKU_ATTR[c['sku']]
    cat_id, cat_path = (c['cat'] if c['cat'] else ('—', '未映射'))
    req = U.CHANNEL_ATTR_REQ[c['ch']]
    rows.append([c['sku'], a[0], a[2], c['ch'], req['ch_name'], req['site'], c['ccy'],
                 cat_id, cat_path, c['title'],
                 c['bnum'] if req['bullet_num'] else '—', c['img'],
                 c['wt'], c['wt_unit'], c['vol'], c['vol_unit'],
                 c['price'], c['map_local'], c['cert'], c['video'],
                 '；'.join(r for r, _ in c['viol']) or '—', c['status']])
U.style_sheet(w,
    ['SKU编码', '商品名称', '内部二级类目', '目标渠道', '渠道名称', '站点', '币种',
     '渠道类目ID', '渠道类目路径', '商品标题', 'Bullet条数', '图片数(张)',
     '重量', '体积', '渠道价(本地币)', 'MAP底价(本地币)', '认证资质', '视频',
     '违规规则', '配置状态'],
    rows, [9, 20, 9, 8, 18, 5, 5, 11, 30, 26, 9, 9, 16, 14, 14, 14, 20, 6, 14, 8],
    'Q4上架批次·渠道属性配置表（2025-11）',
    notes=['价格=建议零售价USD×渠道系数×汇率fx；MAP底价=成本USD×2.2×fx；单位换算见PA-06。'],
    warn_col=20, warn_rows=warn)

w = wbk.create_sheet('校验结果汇总')
agg = {}
for c in configs:
    agg.setdefault(c['ch'], {'通过': 0, '待补': 0, '阻断': 0})
    agg[c['ch']][c['status']] += 1
rows = [[ch, U.CHANNEL_ATTR_REQ[ch]['ch_name'], v['通过'], v['待补'], v['阻断'], v['通过'] + v['待补'] + v['阻断']]
        for ch, v in agg.items()]
rows.append(['合计', '', n_pass, n_pend, n_block, len(configs)])
U.style_sheet(w, ['渠道代码', '渠道名称', '通过', '待补', '阻断', 'SKU-渠道对数'],
    rows, [9, 20, 8, 8, 8, 14], '校验结果汇总（按渠道）')

w = wbk.create_sheet('异常清单')
rows = []
for i, c in enumerate([c for c in configs if c['viol']], 1):
    a = U.LISTING_SKU_ATTR[c['sku']]
    for rule, desc in c['viol']:
        rows.append([f'E{i:02d}', c['sku'], a[0], c['ch'], U.CHANNEL_ATTR_REQ[c['ch']]['ch_name'],
                     rule, desc, c['status'],
                     {'PA-01': '补充渠道类目映射或放弃该渠道',
                      'PA-02': '精简标题至上限内',
                      'PA-03': '按规范重组Bullet文案',
                      'PA-04': '补充产品图片至≥3张',
                      'PA-05': '调整售价或核实MAP底价',
                      'PA-07': '补齐对应渠道认证资质',
                      'PA-08': '补拍产品视频',
                      'PA-09': '删除医疗/疗效宣称词',
                      'PA-10': '改用西语标题'}.get(rule, '按规则整改')])
U.style_sheet(w, ['序号', 'SKU编码', '商品名称', '渠道代码', '渠道名称', '违规规则', '违规说明', '配置状态', '整改建议'],
    rows, [6, 9, 20, 9, 18, 9, 46, 8, 30], '异常清单（全部违规项）')

w = wbk.create_sheet('配置说明')
U.style_sheet(w, ['项目', '内容'], [
    ['交付范围', '12个SKU×30个SKU-渠道对的渠道属性配置'],
    ['配置状态', '通过=全部PA规则合规可上架；待补=存在非阻断违规需整改后上架；阻断=PA-01类目未映射不可配置'],
    ['价格公式', '渠道价=建议零售价USD×coeff×fx；MAP底价=成本USD×2.2×fx（fx见附件05）'],
    ['标题规则', '默认中文品名；ML-MX用附件03西语标题；长度≤渠道上限'],
    ['Bullet规则', '卖点按“+”拆分，不足条数以材质/规格/质检标准补齐至bullet_num条'],
    ['单位规则', 'US站lb/in³，EU/UK/MX站kg/L（PA-06换算系数）'],
    ['统计', f'通过{n_pass} / 待补{n_pend} / 阻断{n_block}，共{len(configs)}对'],
], [14, 110], '配置口径说明')

out = os.path.join(DEL, 'Q4上架批次渠道属性配置表.xlsx')
wbk.save(out)

# ---------- 4. derived.json ----------
derived = {
    'batch_size': len(U.LISTING_BATCH), 'pair_count': len(configs),
    'n_pass': n_pass, 'n_pend': n_pend, 'n_block': n_block,
    'configs': [{k: (v if not isinstance(v, tuple) else list(v)) for k, v in c.items()} for c in configs],
    'exceptions': [{'sku': c['sku'], 'ch': c['ch'], 'status': c['status'],
                    'viol': [list(v) for v in c['viol']]} for c in configs if c['viol']],
}
json.dump(derived, open(os.path.join(BASE, 'tmp', 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('deliverable + derived.json saved')
