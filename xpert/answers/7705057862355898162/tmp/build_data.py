#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057862355898162 · 推荐搜索算法运营工作流/分析推荐流量分布（B3）
场景：朵芽母婴跨境平台 Dooya，双11峰值窗口（2025-11-11~11-14，新模型全量期）
商家层级推荐流量分布复盘，为黑五商家分层流量策略提供依据。
与任务1差异：任务1=流量位×类目平台级分布（双11首周7天）；本题=商家层级×类目
商家池级分布（峰值4天，46家商家明细+集中度+覆盖缺口）。

产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
数据源：tmp/wave39_common.py merchants()/tier_cat_week_rows()（确定性生成）。
"""
import json, os, sys
import openpyxl
from collections import defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp'))
import wave39_common as W
from xlsxutil import style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

MR = W.merchant_rows()          # 46 商家
TC = W.tier_cat_week_rows()     # 24 行 层级×类目

# ============ 附件01 商家流量明细 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商家流量明细'
hdr = ['商家ID', '商家名称', '商家层级', '主营类目', '平台一级类目', '在售商品数', '近30天GMV(USD)',
       '曝光PV', '点击PV', '下单数', 'GMV(USD)']
data = [[m['mid'], m['name'], m['tier'], m['cat_raw'], m['cat1'], m['items'], m['gmv30d'],
         m['imp'], m['clk'], m['od'], round(m['gmv'], 2)] for m in MR]
style_sheet(ws, hdr, data, [10, 20, 9, 14, 12, 11, 14, 12, 11, 10, 13],
 '朵芽Dooya · 附件01 双11峰值窗口商家流量明细（2025-11-11~11-14，46家）',
 notes=['口径说明：①窗口=2025-11-11~11-14四天，新模型v2025.11.11全量期；②GMV=推荐归因口径（点击后7天），USD；③曝光PV为推荐流量位合计口径；④近30天GMV为分层参考值（非考核口径）；⑤CTR=点击PV/曝光PV、CVR=下单数/点击PV、AOV=GMV/下单数、RPM=GMV/曝光PV×1000需自行计算；⑥商家状态备注见附件04。'])
wb.save(os.path.join(ATT, '附件01_商家流量明细.xlsx'))

# ============ 附件02 商家层级×类目汇总 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '层级×类目汇总'
hdr = ['商家层级', '平台一级类目', '商家数', '在售商品数', '曝光PV', '点击PV', '下单数', 'GMV(USD)']
data = [[r['tier'], r['cat'], r['merchants'], r['items'], r['imp'], r['clk'], r['od'], round(r['gmv'], 2)] for r in TC]
style_sheet(ws, hdr, data, [10, 14, 9, 12, 13, 11, 10, 13],
 '朵芽Dooya · 附件02 双11峰值窗口 商家层级×平台一级类目汇总（24行）',
 notes=['口径说明：①由附件01商家明细按层级×类目聚合，可与附件01交叉验证；②平台一级类目含综合母婴/日用品两类非标准类目（商家主营归集）；③出行装备类目在推荐商家池中无入驻商家，不出现在本表。'])
wb.save(os.path.join(ATT, '附件02_商家层级×类目汇总.xlsx'))

# ============ 附件03 指标口径与分层目标 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '指标口径'
hdr = ['指标', '计算公式', '口径说明']
rows = [
 ['CTR点击率', '点击PV ÷ 曝光PV', '分母=曝光PV（推荐流量位合计，不去重）'],
 ['下单转化率CVR', '下单数 ÷ 点击PV', '推荐归因口径：点击后7天内下单'],
 ['RPM', 'GMV(USD) ÷ 曝光PV × 1000', '每千次曝光产出GMV，商家效率核心指标'],
 ['AOV客单价', 'GMV ÷ 下单数', '商家级加权客单价'],
 ['曝光占比', '层级曝光PV ÷ 全池曝光PV合计', '分母=46家商家曝光合计'],
 ['GMV占比', '商家/层级GMV ÷ 全池GMV合计', '分母=46家商家GMV合计'],
 ['商家数占比', '层级商家数 ÷ 46家', '静态结构参考'],
 ['集中度HHI', 'Σ(各商家GMV占比²)', '0~1，按GMV占比平方和；商家级集中度核心指标'],
 ['TopN集中度', 'TopN商家GMV ÷ 全池GMV', 'N=1/3/5/10，识别头部依赖度'],
]
style_sheet(ws, hdr, rows, [16, 34, 60],
 '朵芽Dooya · 附件03 指标计算口径',
 notes=['口径说明：①所有比率保留4位小数、占比保留1位小数；②GMV统一USD；③层级/类目占比分母均为"推荐商家池46家"合计，非全站口径。'])
ws2 = wb.create_sheet('分层运营目标')
hdr2 = ['商家层级', '商家数', '商家数占比', '曝光占比目标带', 'GMV占比目标带', '层级定位']
rows2 = [
 ['头部', '8', '17.4%', '≤50%', '≤62%', '月GMV≥$20万，保GMV与服务，防过度集中'],
 ['成长', '16', '34.8%', '27%~40%', '≥25%', '月GMV $2万~$20万，冲量扶持中坚力量'],
 ['新店', '22', '47.8%', '≥18%', '≥10%', '入驻<90天或月GMV<$2万，冷启动扶持'],
]
style_sheet(ws2, hdr2, rows2, [10, 8, 11, 16, 15, 44],
 '朵芽Dooya · 附件03 商家层级分层运营目标（2025Q4黑五口径）',
 notes=['口径说明：①目标带为平台2025Q4流量治理目标值，供结构对标；②曝光占比/GMV占比分母=推荐商家池46家合计；③商家数为推荐流量归因口径在池商家。'])
wb.save(os.path.join(ATT, '附件03_指标口径与分层目标.xlsx'))

# ============ 附件04 商家池背景与状态备注 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '商家池概况'
hdr = ['项目', '数值', '说明']
rows = [
 ['在池商家总数', '46家', '推荐流量归因口径在池商家（头部8/成长16/新店22）'],
 ['覆盖平台一级类目', '11个', '10个标准类目中出行装备无商家入驻；另含综合母婴/日用品2个归集类目'],
 ['在售商品总数', '543件', '附件01在售商品数合计'],
 ['分析窗口', '2025-11-11~11-14', '双11峰值4天，新模型v2025.11.11全量期'],
 ['数据主体', '商家池流量分布', '非棉朵BloomBaby自家SKU，主体为入驻商家'],
]
style_sheet(ws, hdr, rows, [20, 40, 70],
 '朵芽Dooya · 附件04 商家池背景',
 notes=['口径说明：①本表为商家池结构背景；②类目覆盖缺口（出行装备0家）为结构性事实，分析时须显式处理。'])
ws2 = wb.create_sheet('商家状态备注')
hdr2 = ['商家ID', '商家名称', '层级', '状态类型', '备注', '数据解读提示']
rows2 = [
 ['M-1033', '桃夭母婴', '新店', '清库中', '11月毛利让利清仓，纸尿裤湿巾主推款折扣30%', 'GMV含让利折扣，不代表正常毛利结构'],
 ['M-1047', '星尘集', '新店', '效期临近', '健康监测单品效期剩余90天，平台要求控量推荐', '曝光权重受限，CTR/CVR可能偏低'],
 ['M-1048', '半山集', '新店', '库存紧张', '综合母婴大促库存仅支撑3天，限流50%', '曝光已按限流口径记录'],
 ['M-1009', '安安妈用品', '新店', '冷启动期', '入驻第78天，尚在新店流量扶持期', '入驻天数见备注，指标处于爬坡阶段属预期'],
 ['M-1044', '初见号', '新店', '冷启动期', '入驻第52天，新链接无评分积累', '入驻天数见备注，指标处于爬坡阶段属预期'],
 ['M-1017', '朵拉小屋', '头部', '类目混合', '综合母婴类目自营+POP混合经营', '类目归集口径为综合母婴'],
 ['M-1020', '康护康', '成长', '正常经营', '洗护类目连续2月平台TOP3', '—'],
 ['M-1036', '萌萌派', '新店', '正常经营', '服饰类目新店代表', '—'],
]
style_sheet(ws2, hdr2, rows2, [10, 16, 8, 12, 52, 40],
 '朵芽Dooya · 附件04 商家状态备注（8家重点商家）',
 notes=['口径说明：①状态备注为运营侧已知信息，分析商家GMV结构时须考虑其口径影响；②"数据解读提示"仅提示口径注意事项，不构成剔除依据——清库/效期/限流商家数据仍计入池内合计。'])
wb.save(os.path.join(ATT, '附件04_商家池背景与状态备注.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '层级分布漏斗'
ti = sum(m['imp'] for m in MR); tc = sum(m['clk'] for m in MR); to = sum(m['od'] for m in MR); tg = sum(m['gmv'] for m in MR)
hdr = ['商家层级', '商家数', '数占比', '曝光PV', '曝光占比', '点击PV', '点击占比', 'CTR', '下单数', '下单占比', 'CVR', 'GMV(USD)', 'GMV占比', 'RPM', 'AOV', '目标判定']
data = []
tier_order = ['头部', '成长', '新店']
agg = defaultdict(lambda: [0, 0, 0, 0, 0.0])
for m in MR:
    a = agg[m['tier']]; a[0] += 1; a[1] += m['imp']; a[2] += m['clk']; a[3] += m['od']; a[4] += m['gmv']
verdict_map = {'头部': '曝光/GMV双超上限', '成长': '双达标', '新店': '曝光/GMV双不达标'}
for t in tier_order:
    a = agg[t]
    data.append([t, a[0], '%.1f%%' % (a[0]/46*100), a[1], '%.1f%%' % (a[1]/ti*100), a[2],
                 '%.1f%%' % (a[2]/tc*100), '%.4f' % (a[2]/a[1]), a[3], '%.1f%%' % (a[3]/to*100),
                 '%.4f' % (a[3]/a[2]), round(a[4], 0), '%.1f%%' % (a[4]/tg*100),
                 '%.1f' % (a[4]/a[1]*1000), '%.1f' % (a[4]/a[3]), verdict_map[t]])
data.append(['合计', 46, '100.0%', ti, '100.0%', tc, '100.0%', '%.4f' % (tc/ti), to, '100.0%',
             '%.4f' % (to/tc), round(tg, 0), '100.0%', '%.1f' % (tg/ti*1000), '%.1f' % (tg/to), '—'])
style_sheet(ws, hdr, data, [9, 8, 8, 12, 9, 11, 9, 9, 10, 9, 9, 13, 9, 9, 9, 20],
 '朵芽Dooya · 双11峰值窗口 商家层级流量分布漏斗（2025-11-11~11-14）',
 notes=['口径说明：①分母=推荐商家池46家合计；②曝光占比目标带：头部≤50%/成长27~40%/新店≥18%；GMV占比目标带：头部≤62%/成长≥25%/新店≥10%（附件03）；③新店曝光11.8%→GMV6.7%逐级收缩，CTR 3.60%为三层级最低。'])

ws2 = wb.create_sheet('层级×类目矩阵')
hdr2 = ['商家层级', '平台一级类目', '商家数', '曝光PV', '曝光占比', 'CTR', 'CVR', 'RPM', 'AOV', 'GMV(USD)', 'GMV占比']
data2 = []
for r in TC:
    a = (r['imp'], r['clk'], r['od'], r['gmv'])
    data2.append([r['tier'], r['cat'], r['merchants'], r['imp'], '%.1f%%' % (r['imp']/ti*100),
                  '%.4f' % (r['clk']/r['imp']), '%.4f' % (r['od']/r['clk']),
                  '%.1f' % (r['gmv']/r['imp']*1000), '%.1f' % (r['gmv']/r['od']),
                  round(r['gmv'], 0), '%.1f%%' % (r['gmv']/tg*100)])
style_sheet(ws2, hdr2, data2, [9, 14, 8, 12, 9, 9, 9, 9, 9, 13, 9],
 '朵芽Dooya · 双11峰值窗口 商家层级×平台一级类目矩阵（24格）',
 notes=['口径说明：①单元格可由附件02聚合+附件03公式复算；②头部8家仅覆盖5个类目组（纸尿裤湿巾/奶粉辅食/家居寝具/玩具/综合母婴），成长16家覆盖9个，新店22家覆盖10个（含日用品/综合母婴归集类）；③出行装备类目0商家不入表。'])

ws3 = wb.create_sheet('商家集中度')
gs = sorted(MR, key=lambda m: -m['gmv'])
hdr3 = ['排名', '商家ID', '商家名称', '层级', '主营类目', 'GMV(USD)', 'GMV占比', '曝光PV', 'CTR', 'CVR', 'RPM']
data3 = []
for i, m in enumerate(gs[:15], 1):
    data3.append([i, m['mid'], m['name'], m['tier'], m['cat1'], round(m['gmv'], 0),
                  '%.2f%%' % (m['gmv']/tg*100), m['imp'], '%.4f' % (m['ctr']), '%.4f' % (m['cvr']),
                  '%.1f' % (m['gmv']/m['imp']*1000)])
hhi = sum((m['gmv']/tg)**2 for m in MR)
style_sheet(ws3, hdr3, data3, [6, 9, 18, 8, 12, 13, 9, 12, 9, 9, 9],
 '朵芽Dooya · 双11峰值窗口 商家GMV集中度Top15',
 notes=['口径说明：①商家级GMV占比=商家GMV÷全池GMV合计8,895,017 USD；②HHI=0.0711；Top1=15.16%/Top3=36.04%/Top5=49.81%/Top10=74.63%；③头部8家中前2家（贝安萌/爱倍婴，均为奶粉辅食）合计占27.06%。'])

ws4 = wb.create_sheet('结构问题与建议')
ins = [
 ['新店冷启动不达标', '新店22家（商家数占比47.8%）曝光占比仅11.8%（目标≥18%）、GMV占比6.7%（目标≥10%）；CTR 3.60%为三层级最低，曝光→点击→GMV逐级收窄（11.8%→8.7%→6.7%）'],
 ['头部过度集中', '头部8家（17.4%）曝光占比58.6%（目标≤50%）、GMV占比66.8%（目标≤62%）；Top5商家GMV占比49.81%、HHI=0.0711；头部×奶粉辅食单格2家商家贡献全池GMV 27.06%'],
 ['类目覆盖缺口', '出行装备（平台10类目之一，类目AOV 85为最高）在推荐商家池0家入驻→高客单类目无推荐供给；头部仅覆盖5个类目组，喂养/洗护/孕产/健康监测/服饰/出行装备均无头部商家'],
 ['新店类目结构偏低客单', '新店GMV内部结构偏向低AOV类目（服饰17.5%/玩具15.9%/纸尿裤湿巾15.1%），AOV均值30.9 vs 头部42.5；即便GMV达标，结构质量仍弱'],
 ['效率分化', 'RPM：头部102.9/成长81.1/新店50.9；CVR反而成长层最高5.02%（头部4.59%/新店4.58%）——成长层转化效率最好但AOV偏低，是被低估的中坚层'],
 ['状态商家扰动', 'M-1033清库（GMV含30%让利折扣）、M-1047效期临近90天控量、M-1048库存紧张限流50%——解读新店GMV结构时须考虑口径影响，清库GMV不代表正常毛利结构'],
]
style_sheet(ws4, ['问题项', '内容'], ins, [18, 110],
 '朵芽Dooya · 双11峰值窗口 商家层级流量分布结构洞察（分析结论）',
 notes=['口径说明：本表为分析师结论汇总，所有数字可由前3表复算；占比分母=推荐商家池46家合计。'])
wb.save(os.path.join(DEL, '双11峰值窗口商家层级推荐流量分布分析报告.xlsx'))

# ============ derived.json ============
def pct(a, b): return round(a / b * 100, 2)
json.dump(dict(
    totals=dict(imp=ti, clk=tc, od=to, gmv=round(tg, 0)),
    tier={t: dict(n=agg[t][0], n_pct=round(agg[t][0]/46*100, 1),
                 imp=agg[t][1], imp_pct=pct(agg[t][1], ti), clk=agg[t][2], clk_pct=pct(agg[t][2], tc),
                 ctr=round(agg[t][2]/agg[t][1], 4), od=agg[t][3], od_pct=pct(agg[t][3], to),
                 cvr=round(agg[t][3]/agg[t][2], 4), gmv=round(agg[t][4], 0), gmv_pct=pct(agg[t][4], tg),
                 rpm=round(agg[t][4]/agg[t][1]*1000, 2), aov=round(agg[t][4]/agg[t][3], 2)) for t in tier_order},
    conc=dict(hhi=round(hhi, 4), top1=round(gs[0]['gmv']/tg*100, 2),
              top3=round(sum(m['gmv'] for m in gs[:3])/tg*100, 2),
              top5=round(sum(m['gmv'] for m in gs[:5])/tg*100, 2),
              top10=round(sum(m['gmv'] for m in gs[:10])/tg*100, 2)),
    top15=[dict(mid=m['mid'], name=m['name'], tier=m['tier'], cat=m['cat1'], gmv=round(m['gmv'], 0),
                share=round(m['gmv']/tg*100, 2)) for m in gs[:15]],
    cat_cells=[dict(tier=r['tier'], cat=r['cat'], n=r['merchants'], imp=r['imp'], clk=r['clk'], od=r['od'],
                    gmv=round(r['gmv'], 0), gmv_pct=pct(r['gmv'], tg),
                    ctr=round(r['clk']/r['imp'], 4), cvr=round(r['od']/r['clk'], 4),
                    rpm=round(r['gmv']/r['imp']*1000, 1), aov=round(r['gmv']/r['od'], 1)) for r in TC],
    head_top2_gmv_pct=round(sum(m['gmv'] for m in gs[:2] if m['tier']=='头部')/tg*100, 2),
    new_internal=sorted(((c, round(v/sum(x['gmv'] for x in MR if x['tier']=='新店')*100, 1))
                         for c, v in ((cc, sum(m['gmv'] for m in MR if m['tier']=='新店' and m['cat1']==cc))
                                      for cc in set(m['cat1'] for m in MR if m['tier']=='新店'))),
                        key=lambda x: -x[1])[:5],
    zero_cat='出行装备',
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
print('tier:', {t: (round(v['imp_pct'],1), round(v['gmv_pct'],1), v['ctr'], v['cvr'], v['rpm']) for t,v in json.load(open(os.path.join(TMP,'derived.json')))['tier'].items()})
