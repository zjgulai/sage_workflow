#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037467471662884 评估目标市场竞争（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby跨境母婴电商，市场进入团队评估沙特纸尿裤市场竞争格局（评估基准日2026-01-15，
# 基准期=2025日历年）——品牌份额与集中度（CR3/CR5/HHI）+价格带划分与空隙判定+进入机会加权评分
# +拟进入SKU到岸成本与毛利检验。规则体系CR-01~08自成一体：
# 市场口径→份额/集中度→价格带划分（片均价）→空隙判定（增速>市场且主带品牌≤2）→子带空白（采样SKU落入数）
# →竞争强度判读（HHI）→四维加权评分→成本适配（毛利≥30%）。
# 与同s3姊妹题差异化：T9=印尼洗护品成分/价格/渠道三维对标；本题=沙特纸尿裤份额格局+价格带空隙定位。
# 自包含：市场细分/品牌台账/渠道采样/规则/棉朵成本全部内联；样式助手复用 tmp/package_template/xlsx_common.py
import json, os, sys
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

BASE_DATE = '2026-01-15'     # 评估基准日
PERIOD = '2025日历年'        # 数据基准期
BRAND = '棉朵BloomBaby'
TASK = '沙特纸尿裤市场竞争格局与进入机会评估'
MARKET_RETAIL = 1500.0       # 市场零售额（百万SAR）
VAT, TARIFF, CHANNEL_PCT, MKT_PC = 0.15, 0.05, 0.22, 0.05  # 增值税/关税/渠道扣点/营销分摊(片)
FORECAST_CAGR = 0.064        # 2026-2028E CAGR

# ============ 价格带划分（CR-03：按片均价，零售含VAT，SAR/片） ============
BANDS = ['经济', '主流', '中高端', '高端']
BAND_DEF = OrderedDict([
    ('经济',   (0.00, 0.45)),
    ('主流',   (0.45, 0.65)),
    ('中高端', (0.65, 0.90)),
    ('高端',   (0.90, float('inf'))),
])
BAND_LABEL = {'经济': '经济带<0.45', '主流': '主流带0.45–0.65',
              '中高端': '中高端带0.65–0.90', '高端': '高端带>0.90'}

def band_of(p):
    if p < 0.45: return '经济'
    if p <= 0.65: return '主流'
    if p <= 0.90: return '中高端'
    return '高端'

# ============ 附件02 品牌份额与竞争定位台账（8行，零售额百万SAR/销量百万片） ============
# (品牌, 集团/属性, 零售额, 销量, 渠道强项, 备注)
BRANDS = [
    ('Pampers帮宝适', '宝洁P&G',      555.0, 600.0, '线上+商超全渠道最强，NB/M码段与高端系列垄断', '市占第一，溢价标杆'),
    ('BabyJoy',      '尤妮佳Unicharm', 255.0, 375.0, '日系柔薄心智，电商+母婴专营强',           '中高端带内一家独大'),
    ('Fine Baby',    'Nuqul集团',     180.0, 300.0, '线下商超+药房渠道深，本土认知度高',         '区域本土集团品牌'),
    ('Molfix',       'Hayat Kimya',   120.0, 216.0, '性价比走量，电商大促份额高',               '土系品牌'),
    ('Huggies好奇',  '金佰利Kimberly-Clark', 90.0, 100.0, '商超货架位稳定',                    '份额收缩，均价贴近带上沿'),
    ('Sanita Bambi', 'INDEVCO',        75.0, 125.0, '药房+区域商超',                           '黎巴嫩集团品牌'),
    ('商超自有品牌合计', 'Panda/Lulu/BinDawood', 75.0, 175.0, '低价自有货架，价格敏感客群',      '多零售商自有品牌合并行'),
    ('其他长尾合计', '白牌/小进口商',   150.0, 270.0, '独立母婴店+社交电商',                    '混合带，拆分估=经济60+主流90'),
]
OTHER_SPLIT = {'经济': 60.0, '主流': 90.0}   # 其他长尾零售额带间拆分估计（附件02口径）
assert abs(sum(b[2] for b in BRANDS) - MARKET_RETAIL) < 1e-9
MARKET_VOL = sum(b[3] for b in BRANDS)       # 2161.0 百万片
MARKET_AVG = MARKET_RETAIL / MARKET_VOL      # 0.6941 SAR/片

def pct1(x): return round(x * 100, 1)

brand_rows = []   # (品牌,集团,零售额,额份额%,销量,量份额%,片均价,主带,渠道强项,备注)
for nm, grp, r, v, ch, note in BRANDS:
    avg = r / v
    main_band = band_of(avg) if nm != '其他长尾合计' else '混合'
    brand_rows.append((nm, grp, r, pct1(r / MARKET_RETAIL), v, pct1(v / MARKET_VOL),
                       round(avg, 3), main_band, ch, note))
shares = [b[3] for b in brand_rows]
CR3 = round(sum(sorted(shares, reverse=True)[:3]), 1)    # 66.0
CR5 = round(sum(sorted(shares, reverse=True)[:5]), 1)    # 84.0
HHI = round(sum(s * s for s in shares))                  # 2052
assert (CR3, CR5, HHI) == (66.0, 84.0, 2052), (CR3, CR5, HHI)

# ============ 价格带聚合（CR-03/04） ============
BAND_GROWTH = {'经济': 2.1, '主流': 4.0, '中高端': 9.8, '高端': 5.5}  # 2025 YoY %
band_retail = OrderedDict((bd, 0.0) for bd in BANDS)
band_brands = OrderedDict((bd, []) for bd in BANDS)
for nm, grp, r, rs, v, vs, avg, mb, ch, note in brand_rows:
    if nm == '其他长尾合计':
        for bd, part in OTHER_SPLIT.items():
            band_retail[bd] += part
    else:
        band_retail[mb] += r
        band_brands[mb].append(nm)
assert abs(sum(band_retail.values()) - MARKET_RETAIL) < 1e-9
MARKET_GROWTH = round(sum(band_retail[bd] / MARKET_RETAIL * BAND_GROWTH[bd] for bd in BANDS), 1)
assert MARKET_GROWTH == 5.7, MARKET_GROWTH
band_share = {bd: pct1(band_retail[bd] / MARKET_RETAIL) for bd in BANDS}
assert [band_share[bd] for bd in BANDS] == [9.0, 31.0, 23.0, 37.0]
band_cr1 = OrderedDict()
for bd in BANDS:
    top = max((r for nm, grp, r, rs, v, vs, avg, mb, ch, note in brand_rows
               if mb == bd and nm != '其他长尾合计'), default=0.0)
    band_cr1[bd] = pct1(top / band_retail[bd])
# CR-04 空隙判定：带增速>市场增速 且 主带品牌数≤2
GAP_BANDS = [bd for bd in BANDS if BAND_GROWTH[bd] > MARKET_GROWTH and len(band_brands[bd]) <= 2]
assert GAP_BANDS == ['中高端'], GAP_BANDS

# ============ 附件03 渠道SKU价格采样明细（24个样本） ============
# (样本号, 品牌, 产品, 尺码, 渠道, 片数/包, 零售价SAR)
SAMPLES = [
    ('SP-01', 'Pampers', 'Premium Care纸尿裤', 'L', 'Amazon.sa', 58, 56.84),
    ('SP-02', 'Pampers', 'Baby-Dry纸尿裤', 'L', 'Carrefour', 64, 55.04),
    ('SP-03', 'Pampers', 'Premium Care拉拉裤', 'XL', 'Noon', 46, 49.68),
    ('SP-04', 'Pampers', 'Baby-Dry纸尿裤', 'M', 'Panda', 64, 55.68),
    ('SP-05', 'BabyJoy', '钻石棉柔纸尿裤', 'L', 'Amazon.sa', 54, 36.72),
    ('SP-06', 'BabyJoy', '纸尿裤', 'M', 'Noon', 62, 39.68),
    ('SP-07', 'BabyJoy', '拉拉裤', 'XL', 'Amazon.sa', 44, 33.00),
    ('SP-08', 'BabyJoy', '纸尿裤', 'NB', 'Mumzworld', 90, 52.20),
    ('SP-09', 'Fine Baby', '纸尿裤', 'L', 'Carrefour', 60, 34.20),
    ('SP-10', 'Fine Baby', '纸尿裤', 'M', 'Panda', 68, 37.40),
    ('SP-11', 'Fine Baby', '拉拉裤', 'L', 'Noon', 50, 30.50),
    ('SP-12', 'Fine Baby', '纸尿裤', 'XL', 'BinDawood', 54, 31.32),
    ('SP-13', 'Molfix', '纸尿裤', 'L', 'Noon', 62, 33.48),
    ('SP-14', 'Molfix', '拉拉裤', 'XL', 'Amazon.sa', 48, 27.36),
    ('SP-15', 'Molfix', '纸尿裤', 'M', 'Panda', 72, 36.72),
    ('SP-16', 'Huggies', '铂金装纸尿裤', 'L', 'Amazon.sa', 56, 50.40),
    ('SP-17', 'Huggies', '纸尿裤', 'M', 'Carrefour', 62, 55.80),
    ('SP-18', 'Huggies', '拉拉裤', 'XL', 'Noon', 42, 37.80),
    ('SP-19', 'Sanita Bambi', '纸尿裤', 'L', 'Panda', 58, 34.80),
    ('SP-20', 'Sanita Bambi', '纸尿裤', 'M', 'Carrefour', 66, 39.60),
    ('SP-21', 'Panda自有', '纸尿裤', 'L', 'Panda', 64, 27.52),
    ('SP-22', 'Lulu Little Angels', '纸尿裤', 'M', 'Lulu', 70, 30.10),
    ('SP-23', 'Dada', '纸尿裤', 'L', '独立母婴店', 50, 24.00),
    ('SP-24', 'Canbebe', '纸尿裤', 'XL', 'Noon', 46, 21.16),
]
sample_rows = []  # +片价,价格带
for sp, br, prod, sz, ch, pcs, price in SAMPLES:
    pp = price / pcs
    sample_rows.append((sp, br, prod, sz, ch, pcs, price, round(pp, 3), band_of(pp)))
band_samples = OrderedDict((bd, 0) for bd in BANDS)
for r in sample_rows: band_samples[r[8]] += 1
assert [band_samples[bd] for bd in BANDS] == [2, 13, 7, 2], band_samples
# 子带空白（CR-04）：中高端带内 (0.75,0.85] SAR/片区间——采样SKU落入数=0，且无品牌片均价落入
SUB_LO, SUB_HI = 0.75, 0.85
sub_samples = [r[0] for r in sample_rows if SUB_LO < r[7] <= SUB_HI]
sub_brand_avg = [b[0] for b in brand_rows if SUB_LO < b[6] <= SUB_HI]
assert sub_samples == [] and sub_brand_avg == [], (sub_samples, sub_brand_avg)

# ============ 附件05 棉朵拟进入SKU与到岸成本测算（3 SKU） ============
# (SKU, 产品, 片数/包, 包零售价SAR, FOB片成本, 海运保险/片, 清关费/片)
MDD = [
    ('MDD-A', '棉朵云感纸尿裤', 'L', 52, 40.56, 0.260, 0.030, 0.010),
    ('MDD-B', '棉朵云柔拉拉裤', 'XL', 40, 33.60, 0.300, 0.035, 0.010),
    ('MDD-C', '棉朵柔薄纸尿裤', 'M', 58, 44.08, 0.240, 0.028, 0.010),
]
def landed(fob, freight, clearance):
    return round((fob + freight) * (1 + TARIFF) + clearance, 4)
def margin_of(retail_pc, ld):
    net = retail_pc / (1 + VAT) * (1 - CHANNEL_PCT) - MKT_PC
    return round((net - ld) / net * 100, 1), round(net, 4)
mdd_rows = []
for sku, prod, sz, pcs, pack_price, fob, fr, cl in MDD:
    rpc = round(pack_price / pcs, 3)
    ld = landed(fob, fr, cl)
    mg, net = margin_of(rpc, ld)
    mdd_rows.append((sku, prod, sz, pcs, pack_price, rpc, fob, fr, cl, ld, net, mg,
                     band_of(rpc), '达标' if mg >= 30.0 else '不达标'))
assert [r[11] for r in mdd_rows] == [34.3, 30.4, 37.4], [r[11] for r in mdd_rows]
assert all(r[13] == '达标' for r in mdd_rows)
assert all(SUB_LO < r[5] <= SUB_HI for r in mdd_rows)   # 3 SKU全部落入空隙子带
# 反证：MDD-A若按主流带0.62定价 → 毛利<30% 不成立
cf_net = 0.62 / (1 + VAT) * (1 - CHANNEL_PCT) - MKT_PC
CF_MARGIN = round((cf_net - 0.3145) / cf_net * 100, 1)
assert CF_MARGIN == 15.1, CF_MARGIN

# ============ 进入机会评分（CR-06：四维加权，1–5分） ============
DIMS = OrderedDict([('scale', ('带规模', 0.30)), ('growth', ('带增速', 0.25)),
                    ('rival', ('竞争缓和度', 0.25)), ('fit', ('棉朵成本适配', 0.20))])
SCORE = {
    '经济':   {'scale': 1, 'growth': 1, 'rival': 3, 'fit': 2},
    '主流':   {'scale': 4, 'growth': 2, 'rival': 3, 'fit': 1},
    '中高端': {'scale': 3, 'growth': 5, 'rival': 4, 'fit': 5},
    '高端':   {'scale': 5, 'growth': 3, 'rival': 1, 'fit': 3},
}
score_total = {bd: round(sum(SCORE[bd][d] * w for d, (_, w) in DIMS.items()), 2) for bd in BANDS}
assert score_total == {'经济': 1.7, '主流': 2.65, '中高端': 4.15, '高端': 3.1}, score_total
RANK = sorted(BANDS, key=lambda bd: -score_total[bd])
assert RANK == ['中高端', '高端', '主流', '经济'], RANK
REC_BAND = RANK[0]

# ============ 附件01 市场细分 ============
CAT_SPLIT = [('婴儿纸尿裤', 1035.0, 69.0, 3.3), ('婴儿拉拉裤', 465.0, 31.0, 11.0)]
CH_SPLIT = [('线上渠道合计', 495.0, 33.0, 13.8), ('线下渠道合计', 1005.0, 67.0, 1.7)]
assert abs(sum(c[1] for c in CAT_SPLIT) - MARKET_RETAIL) < 1e-9
assert abs(sum(c[1] for c in CH_SPLIT) - MARKET_RETAIL) < 1e-9
f26 = round(MARKET_RETAIL * (1 + FORECAST_CAGR), 1)
f27 = round(f26 * (1 + FORECAST_CAGR), 1)
f28 = round(f27 * (1 + FORECAST_CAGR), 1)

print('市场', MARKET_RETAIL, 'M SAR /', MARKET_VOL, 'M片 /均价', round(MARKET_AVG, 3), '/YoY', MARKET_GROWTH)
print('CR3', CR3, 'CR5', CR5, 'HHI', HHI, '| 带份额', band_share, '| 空隙带', GAP_BANDS,
      '| 子带空白样本', len(sub_samples), '| 评分', score_total)

# ============ 附件01 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '市场规模与细分'
write_title(ws, f'{BRAND} · 附件01 沙特纸尿裤市场规模与细分（基准期{PERIOD}，评估基准日{BASE_DATE}）', 6)
ws.append([])
hdr = ['口径', '细分项', '零售额（百万SAR）', '占比', 'YoY增速', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
ws.append(['市场总量', '婴儿纸尿裤+拉拉裤全渠道', MARKET_RETAIL, '100.0%', f'{MARKET_GROWTH}%',
           f'销量{MARKET_VOL:.0f}百万片，片均价{MARKET_AVG:.3f}SAR'])
for nm, r, sh, g in CAT_SPLIT:
    ws.append(['按品类', nm, r, f'{sh}%', f'{g}%', '拉拉裤增速显著高于纸尿裤'])
for nm, r, sh, g in CH_SPLIT:
    ws.append(['按渠道', nm, r, f'{sh}%', f'{g}%', '线上=Amazon.sa/Noon/Mumzworld/独立站；线下=商超/母婴店/药房'])
for y, v in [('2026E', f26), ('2027E', f27), ('2028E', f28)]:
    ws.append(['规模预测', y, v, '—', f'CAGR {FORECAST_CAGR*100:.1f}%', '按2025基数逐年外推'])
autowidth(ws, [10, 26, 17, 9, 14, 46]); wrap_all(ws, ws.max_row - 9)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('基准期与币种', f'数据基准期={PERIOD}；评估基准日{BASE_DATE}；金额单位=百万沙特里亚尔（百万SAR，零售含VAT15%口径）'),
    ('市场范围', '沙特阿拉伯婴儿纸尿裤+婴儿拉拉裤，全渠道零售额口径；不含成人失禁用品与婴儿湿巾'),
    ('细分闭合', f'品类69%:31%与渠道33%:67%两轴各自闭合至市场总额{MARKET_RETAIL:.1f}；两轴独立不可交叉还原'),
    ('规模预测', f'2026–2028E按CAGR {FORECAST_CAGR*100:.1f}%外推：{f26}/{f27}/{f28}百万SAR'),
    ('数据来源说明', '市场进入团队案头研究汇编（零售监测+渠道访谈+海关进口量校验），供竞争评估使用'),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_沙特纸尿裤市场规模与细分.xlsx')); print('att01 done')

# ============ 附件02 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '品牌份额台账'
write_title(ws, f'{BRAND} · 附件02 沙特纸尿裤品牌份额与竞争定位台账（{PERIOD}零售额口径）', 10)
ws.append([])
hdr = ['品牌', '集团/属性', '零售额（百万SAR）', '零售额份额', '销量（百万片）', '销量份额',
       '片均价（SAR/片）', '主价格带', '渠道强项', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in brand_rows: ws.append(list(r))
ws.append(['市场合计', '—', MARKET_RETAIL, '100.0%', MARKET_VOL, '100.0%',
           round(MARKET_AVG, 3), '—', '—', '—'])
autowidth(ws, [20, 22, 17, 11, 14, 10, 15, 9, 40, 26]); wrap_all(ws, ws.max_row - len(brand_rows))
ws = wb.create_sheet('集中度指标')
ws.append(['指标', '数值', '判读（CR-05）']); style_header(ws, 1, 3)
for a, v, c in [
    ('CR3（额份额前三合计）', f'{CR3}%', 'CR3>60%→头部主导市场'),
    ('CR5（额份额前五合计）', f'{CR5}%', '前五品牌/桶控制逾八成市场'),
    ('HHI（Σ份额²，其他长尾按一桶计）', HHI, 'HHI 1500–2500→中高集中度市场'),
    ('第一名份额', f'{shares[0]}%（Pampers）', '单寡头份额>35%，高端带绝对主导'),
]: ws.append([a, v, c])
autowidth(ws, [34, 18, 40]); wrap_all(ws, 2)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('份额口径', '零售额份额=品牌零售额/市场总额（CR-02）；销量份额=品牌销量/市场总量；片均价=零售额/销量'),
    ('主价格带归属', '品牌主带=其片均价所落带（CR-03）；「其他长尾合计」为混合带，不按单一品牌判带'),
    ('其他长尾拆分', f'其他长尾零售额150.0按消费层级估拆：经济带+{OTHER_SPLIT["经济"]:.0f}、主流带+{OTHER_SPLIT["主流"]:.0f}（带间聚合时使用）'),
    ('带内聚合结果', '；'.join(f'{bd}带={band_retail[bd]:.0f}百万SAR（{band_share[bd]}%，主带品牌{len(band_brands[bd])}个：{"/".join(band_brands[bd]) if band_brands[bd] else "—"}）' for bd in BANDS)),
]: ws2.append([a, b])
autowidth(ws2, [18, 120]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件02_品牌份额与竞争定位台账.xlsx')); print('att02 done')

# ============ 附件03 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道SKU价格采样'
write_title(ws, f'{BRAND} · 附件03 渠道SKU价格采样明细（采样窗口2025-11~2026-01，含VAT零售价）', 9)
ws.append([])
hdr = ['样本号', '品牌', '产品', '尺码', '渠道', '片数/包', '零售价（SAR）', '片价（SAR/片）', '价格带']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in sample_rows: ws.append(list(r))
autowidth(ws, [8, 18, 20, 7, 14, 9, 14, 14, 9]); wrap_all(ws, ws.max_row - len(sample_rows) + 1)
ws = wb.create_sheet('带内样本汇总')
ws.append(['价格带', '片价区间（SAR/片）', '样本数', '样本号']); style_header(ws, 1, 4)
for bd in BANDS:
    ids = '/'.join(r[0] for r in sample_rows if r[8] == bd)
    ws.append([bd, BAND_LABEL[bd], band_samples[bd], ids])
ws.append(['中高端子带(0.75,0.85]', '空隙子带', 0, '无样本落入'])
autowidth(ws, [18, 24, 8, 60]); wrap_all(ws, 2)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('采样口径', '每品牌取主力在售SKU按尺码×渠道采样，片价=包装零售价/片数（含VAT15%），价格带按CR-03归属'),
    ('样本分布', f'样本共{len(sample_rows)}个：经济带{band_samples["经济"]}个、主流带{band_samples["主流"]}个、中高端带{band_samples["中高端"]}个、高端带{band_samples["高端"]}个'),
    ('子带空白判定', f'中高端带内(0.75,0.85]子带采样SKU数=0，且品牌片均价无一落入（BabyJoy 0.680低于、Huggies 0.900与Pampers 0.925高于）→子带空白'),
    ('边界归属', '片价恰等于带上沿归入该带（如0.750、0.900归中高端带）；带间空隙判定不受影响'),
]: ws2.append([a, b])
autowidth(ws2, [16, 115]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件03_渠道SKU价格采样明细.xlsx')); print('att03 done')

# ============ 附件04 ============
RULES = [
    ('CR-01', '评估口径', f'评估基准日{BASE_DATE}，数据基准期={PERIOD}；市场=沙特婴儿纸尿裤+拉拉裤全渠道零售额（百万SAR，含VAT15%）；份额默认零售额口径', '与销量口径并列披露，结论以额口径为准'),
    ('CR-02', '份额与集中度', '额份额=品牌零售额/市场总额；量份额=品牌销量/市场总量；CR3/CR5=额份额前三/前五合计；HHI=Σ(额份额%)²，其他长尾按单一桶计', '集中度是竞争强度判读的量化基础'),
    ('CR-03', '价格带划分', '按片均价四带：经济带<0.45、主流带0.45–0.65、中高端带0.65–0.90、高端带>0.90（SAR/片，含VAT）；品牌主带=品牌片均价所落带；边界值归入对应带上沿', '片均价=零售额/销量；采样SKU同规则归带'),
    ('CR-04', '空隙判定', f'价格带空隙=带增速>市场增速（{MARKET_GROWTH}%）且主带品牌数≤2；子带空白=带内无采样SKU落入且无品牌片均价落入的连续片价区间', '增速与集中度双条件同时成立才判定空隙'),
    ('CR-05', '竞争强度判读', 'HHI<1500分散、1500–2500中高集中、>2500高集中；CR3>60%头部主导；带内CR1=带内第一大品牌零售额/带零售额', 'HHI按品牌表全行（含其他长尾桶）计算'),
    ('CR-06', '进入机会评分', '四维加权：带规模30%+带增速25%+竞争缓和度25%+棉朵成本适配20%；各维1–5分；总分=Σ维分×权重；推荐进入带=总分最高带', '评分表见进入机会评估表，分值须附依据'),
    ('CR-07', '成本适配与毛利检验', '到岸成本=(FOB片成本+海运保险)×(1+关税5%)+清关费；品牌片净收入=零售片价/(1+VAT15%)×(1-渠道扣点22%)-营销分摊0.05；毛利=(净收入-到岸成本)/净收入≥30%→适配', '关税5%按CIF计；VAT为终端口径按含VAT零售价折除'),
    ('CR-08', '报告字段与复核', '评估报告必含5表：评估概况/品牌份额格局/价格带空隙分析/进入机会评估/口径与复核说明；复核链=市场分析师生成→品类负责人初审→市场进入委员会终审', '全部数字可由附件01~05按CR-01~08复算'),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估规则'
write_title(ws, f'{BRAND} · 附件04 竞争评估规则（CR-01~08，{TASK}）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in RULES: ws.append(list(r))
autowidth(ws, [9, 18, 105, 34]); wrap_all(ws, ws.max_row - len(RULES) + 1)
ws2 = wb.create_sheet('评分维度与权重')
ws2.append(['维度', '权重', '评分锚点（1→5分）']); style_header(ws2, 1, 3)
for d, (nm, w) in DIMS.items():
    anchor = {'scale': '带零售额份额<10%→1；≥35%→5',
              'growth': '带增速<3%→1；≥8%→5',
              'rival': '带内CR1>90%或品牌≥5个→1；品牌≤2个且次席缺位→4–5',
              'fit': '拟进SKU带内定价毛利<20%→1；全部≥30%→5'}[d]
    ws2.append([f'{nm}（{d}）', f'{w*100:.0f}%', anchor])
autowidth(ws2, [18, 8, 70]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件04_竞争评估规则CR-01~08.xlsx')); print('att04 done')

# ============ 附件05 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '拟进入SKU成本测算'
write_title(ws, f'{BRAND} · 附件05 棉朵拟进入SKU与到岸成本测算（关税{TARIFF*100:.0f}%·VAT{VAT*100:.0f}%·渠道扣点{CHANNEL_PCT*100:.0f}%）', 14)
ws.append([])
hdr = ['SKU', '产品', '尺码', '片数/包', '包零售价(SAR)', '零售片价(SAR)', 'FOB片成本',
       '海运保险/片', '清关费/片', '到岸成本/片', '片净收入(SAR)', '毛利(净额%)', '片价落带', '毛利判定(≥30%)']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in mdd_rows: ws.append(list(r))
autowidth(ws, [8, 16, 7, 9, 14, 13, 11, 12, 10, 12, 13, 12, 9, 15]); wrap_all(ws, ws.max_row - len(mdd_rows) + 1)
ws2 = wb.create_sheet('测算口径与反证')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
    ('到岸成本公式', f'到岸成本=(FOB+海运保险)×(1+关税{TARIFF*100:.0f}%)+清关费；MDD-A=({mdd_rows[0][6]}+{mdd_rows[0][7]})×1.05+{mdd_rows[0][8]}={mdd_rows[0][9]}、MDD-B={mdd_rows[1][9]}、MDD-C={mdd_rows[2][9]} SAR/片'),
    ('净收入公式', f'片净收入=零售片价/(1+VAT{VAT*100:.0f}%)×(1-渠道扣点{CHANNEL_PCT*100:.0f}%)-营销分摊{MKT_PC}；MDD-A={mdd_rows[0][10]}、MDD-B={mdd_rows[1][10]}、MDD-C={mdd_rows[2][10]}'),
    ('毛利判定', f'毛利=(净收入-到岸成本)/净收入≥30%为达标：MDD-A {mdd_rows[0][11]}%、MDD-B {mdd_rows[1][11]}%、MDD-C {mdd_rows[2][11]}%，全部达标'),
    ('子带定位', f'3 SKU零售片价{mdd_rows[2][5]}/{mdd_rows[0][5]}/{mdd_rows[1][5]} SAR全部落入(0.75,0.85]空隙子带，包零售价{mdd_rows[1][4]}/{mdd_rows[0][4]}/{mdd_rows[2][4]} SAR'),
    ('主流带反证', f'MDD-A若按主流带0.62 SAR/片定价：净收入{round(cf_net,4)}，毛利仅{CF_MARGIN}%<30%→主流带定价毛利不成立，棉朵成本结构仅支撑中高端及以上定价'),
]: ws2.append([a, b])
autowidth(ws2, [16, 118]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_棉朵拟进入SKU与到岸成本测算.xlsx')); print('att05 done')

# ============ 交付物 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '评估概况'
write_title(ws, f'{BRAND} · 沙特纸尿裤市场竞争格局与进入机会评估（基准期{PERIOD}·评估基准日{BASE_DATE}·依据附件04 CR-01~08）', 2)
ws.append([])
for a, b in [
    ('评估口径', f'市场=沙特婴儿纸尿裤+拉拉裤全渠道零售额；基准期{PERIOD}；金额=百万SAR（含VAT15%）；份额默认零售额口径（CR-01）'),
    ('市场规模', f'零售额{MARKET_RETAIL:.1f}百万SAR、销量{MARKET_VOL:.0f}百万片、片均价{MARKET_AVG:.3f}SAR；YoY +{MARKET_GROWTH}%；2026–2028E CAGR {FORECAST_CAGR*100:.1f}%（{f26}/{f27}/{f28}）'),
    ('竞争格局', f'9行品牌台账：Pampers 37.0%单寡头领衔，CR3={CR3}%、CR5={CR5}%、HHI={HHI}→中高集中头部主导（CR-02/05）'),
    ('价格带空隙', f'中高端带（0.65–0.90）=唯一空隙带：份额23.0%、增速9.8%>市场{MARKET_GROWTH}%、主带品牌仅2个（BabyJoy/Huggies）；其内(0.75,0.85]子带采样SKU=0、品牌均价落入=0→双重空白（CR-03/04）'),
    ('进入结论', f'四维加权评分中高端带4.15分居首（高端3.10/主流2.65/经济1.70）→推荐中高端带(0.75,0.85]子带切入；棉朵3 SKU定价0.76/0.78/0.84全部落子带且毛利{mdd_rows[0][11]}%/{mdd_rows[1][11]}%/{mdd_rows[2][11]}%≥30%达标（CR-06/07）'),
]: ws.append([a, b])
style_header(ws, 2, 2); autowidth(ws, [14, 125]); wrap_all(ws, 3)

ws = wb.create_sheet('品牌份额格局')
hdr = ['品牌', '集团/属性', '零售额（百万SAR）', '额份额', '销量（百万片）', '量份额',
       '片均价（SAR/片）', '主价格带', '定位标签']
ws.append(hdr); style_header(ws, 1, len(hdr))
TAG = {'Pampers帮宝适': '高端单寡头', 'BabyJoy': '中高端带主导', 'Fine Baby': '主流带头部·本土',
       'Molfix': '主流带·性价比', 'Huggies好奇': '中高端带次席·收缩', 'Sanita Bambi': '主流带·区域',
       '商超自有品牌合计': '经济带·零售商自有', '其他长尾合计': '混合·白牌合计'}
for nm, grp, r, rs, v, vs, avg, mb, ch, note in brand_rows:
    ws.append([nm, grp, r, f'{rs}%', v, f'{vs}%', avg, mb, TAG[nm]])
ws.append(['集中度', f'CR3={CR3}% / CR5={CR5}% / HHI={HHI}', '', '', '', '', '', '', '中高集中头部主导（CR-05）'])
autowidth(ws, [20, 24, 17, 9, 14, 9, 15, 9, 22]); wrap_all(ws, 2)

ws = wb.create_sheet('价格带空隙分析')
hdr = ['价格带', '片价区间(SAR/片)', '零售额(百万SAR)', '带份额', '带YoY增速', '主带品牌数',
       '采样SKU数', '带内CR1', 'CR-04空隙判定']
ws.append(hdr); style_header(ws, 1, len(hdr))
for bd in BANDS:
    judge = ('空隙带：增速9.8%>市场5.7%且品牌数=2' if bd in GAP_BANDS
             else f'否：增速{BAND_GROWTH[bd]}%{">" if BAND_GROWTH[bd] > MARKET_GROWTH else "≤"}市场{MARKET_GROWTH}%'
                  + (f'但品牌数{len(band_brands[bd])}>2' if len(band_brands[bd]) > 2 else ''))
    ws.append([bd, BAND_LABEL[bd], band_retail[bd], f'{band_share[bd]}%', f'{BAND_GROWTH[bd]}%',
               len(band_brands[bd]), band_samples[bd], f'{band_cr1[bd]}%', judge])
ws.append(['市场合计', '—', MARKET_RETAIL, '100.0%', f'{MARKET_GROWTH}%', '—', len(sample_rows), '—',
           '空隙子带=(0.75,0.85]：采样SKU=0、品牌片均价落入=0（BabyJoy0.680/Huggies0.900/Pampers0.925夹出空白）'])
autowidth(ws, [9, 20, 15, 8, 10, 10, 10, 9, 52]); wrap_all(ws, 2)

ws = wb.create_sheet('进入机会评估')
hdr = ['价格带', '带规模×30%', '带增速×25%', '竞争缓和×25%', '成本适配×20%', '加权总分', '排名']
ws.append(hdr); style_header(ws, 1, len(hdr))
for bd in RANK:
    ws.append([bd, SCORE[bd]['scale'], SCORE[bd]['growth'], SCORE[bd]['rival'],
               SCORE[bd]['fit'], score_total[bd], RANK.index(bd) + 1])
ws.append([])
ws.append(['推荐结论', f'进入中高端带·(0.75,0.85]子带（加权总分{score_total[REC_BAND]}居首）：子带内无采样SKU且无品牌均价落入，棉朵3 SKU（MDD-A纸尿裤L 0.78/MDD-B拉拉裤XL 0.84/MDD-C纸尿裤M 0.76 SAR/片）全部落位，毛利{mdd_rows[0][11]}%/{mdd_rows[1][11]}%/{mdd_rows[2][11]}%≥30%；主流带定价反证毛利仅{CF_MARGIN}%不成立', '', '', '', '', ''])
ws.append(['评分依据', '规模=带份额锚点；增速=带YoY锚点；缓和=带内品牌数与次席缺位；适配=拟进SKU毛利达标度与定价落带（锚点见附件04评分维度表）', '', '', '', '', ''])
autowidth(ws, [10, 12, 12, 13, 13, 10, 7]); wrap_all(ws, 2)

ws = wb.create_sheet('口径与复核说明')
ws.append(['说明项', '内容']); style_header(ws, 1, 2)
for a, b in [
    ('口径复算', f'市场{MARKET_RETAIL:.1f}百万SAR={"/".join(str(b2[2]) for b2 in BRANDS)}；带份额9/31/23/37闭合；CR3={CR3}/CR5={CR5}/HHI={HHI}；市场增速{MARKET_GROWTH}%为带份额加权复算值；全部可由附件01~05按CR-01~08复算'),
    ('空隙复算', 'CR-04双条件：中高端增速9.8>5.7且主带品牌2个→唯一空隙带；子带(0.75,0.85]采样SKU数=0且品牌均价落入=0→子带空白'),
    ('评分复算', '中高端总分=3×0.30+5×0.25+4×0.25+5×0.20=4.15；高端3.10、主流2.65、经济1.70'),
    ('成本复算', f'到岸=(FOB+海运)×1.05+清关；净收入=片价/1.15×0.78-0.05；毛利={mdd_rows[0][11]}%/{mdd_rows[1][11]}%/{mdd_rows[2][11]}%；主流带反证{CF_MARGIN}%<30%'),
    ('数据边界', '其他长尾拆分(经济60/主流90)与带增速为案头估计，影响限于带级判断；样本片价为采样窗口零售价，大促价格波动不改变带归属结论'),
    ('复核链', '市场进入分析师生成→品类负责人初审→市场进入委员会终审；评估版本=2026-01期'),
    ('口径区分', '本评估为单一市场(沙特)单类目(纸尿裤)竞争格局评估，与T9印尼洗护品成分/价格/渠道三维对标任务分属不同类目与维度口径'),
]: ws.append([a, b])
autowidth(ws, [14, 125]); wrap_all(ws, 2)
wb.save(os.path.join(DEL, '沙特纸尿裤市场竞争格局与进入机会评估.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = OrderedDict([
    ('base_date', BASE_DATE), ('period', PERIOD),
    ('market', OrderedDict([('retail_m_sar', MARKET_RETAIL), ('vol_m_pcs', MARKET_VOL),
                            ('avg_sar_pc', round(MARKET_AVG, 3)), ('yoy_pct', MARKET_GROWTH),
                            ('cagr_26_28', FORECAST_CAGR),
                            ('forecast', [f26, f27, f28])])),
    ('concentration', OrderedDict([('cr3', CR3), ('cr5', CR5), ('hhi', HHI)])),
    ('brands', OrderedDict((b[0], OrderedDict([('retail', b[2]), ('share', b[3]), ('vol', b[4]),
                                              ('avg_pc', b[6]), ('band', b[7])])) for b in brand_rows)),
    ('bands', OrderedDict((bd, OrderedDict([('retail', band_retail[bd]), ('share', band_share[bd]),
                                           ('growth', BAND_GROWTH[bd]), ('n_brands', len(band_brands[bd])),
                                           ('n_samples', band_samples[bd]), ('cr1', band_cr1[bd]),
                                           ('score', score_total[bd])])) for bd in BANDS)),
    ('gap', OrderedDict([('gap_band', GAP_BANDS), ('sub_band', '(0.75,0.85]'),
                         ('sub_samples_n', len(sub_samples)), ('sub_brand_avg_n', len(sub_brand_avg))])),
    ('scores', score_total), ('rank', RANK),
    ('mdd', OrderedDict((r[0], OrderedDict([('retail_pc', r[5]), ('landed', r[9]),
                                            ('net', r[10]), ('margin', r[11])])) for r in mdd_rows)),
    ('counterfactual_mainstream_margin', CF_MARGIN),
    ('closure', '带份额9+31+23+37=100；品牌零售额8行合计1500.0；样本2+13+7+2=24'),
])
json.dump(stats, open(os.path.join(HERE, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json done')
