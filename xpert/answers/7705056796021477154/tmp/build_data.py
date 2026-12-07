#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056796021477154 · 公司战略与年度规划工作流/分析零售行业趋势
场景：2025-11-01 战略与规划部启动2026年度规划前行业趋势分析专项，
覆盖全球母婴零售市场、渠道结构、品类趋势、宏观政策与公司暴露度，
输出《2026母婴跨境零售行业趋势分析报告》。

生成 attachments(6份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave76_common as W
import openpyxl
from openpyxl.styles import Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet
r2 = W.r2
ASOF, CUTOFF = W.ASOF, W.DATA_CUTOFF

# ============ 附件01 全球母婴零售市场规模 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '区域市场规模'
hdr = ['区域编码', '区域', '2020年(USD B)', '2025E(USD B)', '2030E(USD B)',
       '2020-25复合增速%', '2026-30复合增速%', '2030E占全球比重%', 'CR5%', '线上可及市场2025E(USD B)', '线上可及2030E(USD B)', '备注']
data = []
for code in W.REG_ORDER:
    m = W.REGION_MKT[code]
    v2030 = r2(m['v2025'] * (1 + m['fc'] / 100) ** 5)
    data.append([code, m['name'], m['v2020'], m['v2025'], v2030, m['hist'], m['fc'],
                 round(v2030 / W.MKT_2030_TOTAL * 100, 1), m['cr5'],
                 m['online_2025'], m['online_2030'], m['note']])
data.append(['合计', '全球', W.REGION_MKT['NA']['v2020'] + W.REGION_MKT['EU']['v2020'] +
             W.REGION_MKT['SEA']['v2020'] + W.REGION_MKT['LATAM']['v2020'],
             W.MKT_2025_TOTAL, W.MKT_2030_TOTAL, '', W.GLOBAL_FC_CAGR, 100.0, '',
             sum(m['online_2025'] for m in W.REGION_MKT.values()),
             sum(m['online_2030'] for m in W.REGION_MKT.values()), ''])
style_sheet(ws, hdr, data, [9, 26, 14, 14, 14, 16, 16, 16, 8, 20, 18, 34],
 '棉朵BloomBaby · 附件01-1 全球母婴用品零售市场规模（2025E为估算值，USD B）',
 notes=['口径说明：①市场=母婴用品零售市场（线上+线下，不含食品/服务/医疗）；②2025E为估算值、2030E为预测值；③复合增速列为区间复合年均增速；④线上可及市场=该区域通过跨境电商可触达的线上母婴市场规模，用于SOM测算；⑤CR5=区域前5名企业合计市场份额。'], freeze=4)

ws = wb.create_sheet('历史与预测序列')
hdr = ['区域', '2020', '2021', '2022', '2023', '2024', '2025E', '2026E', '2027E', '2028E', '2029E', '2030E']
data = []
for code in W.REG_ORDER:
    m = W.REGION_MKT[code]
    # 2020-2025 按 hist 回推/插值（对数线性），2026-2030 按 fc 外推
    import math
    vals = {}
    vals[2020] = m['v2020']
    for y in range(2021, 2026):
        vals[y] = r2(m['v2020'] * (1 + m['hist'] / 100) ** (y - 2020))
    vals[2025] = m['v2025']  # 锚定
    for y in range(2026, 2031):
        vals[y] = r2(m['v2025'] * (1 + m['fc'] / 100) ** (y - 2025))
    data.append([m['name']] + [vals[y] for y in range(2020, 2031)])
style_sheet(ws, hdr, data, [26] + [10] * 11,
 '棉朵BloomBaby · 附件01-2 区域市场规模年度序列（USD B）',
 notes=['口径说明：①2021-2024为按区间复合增速插值的估算序列，2025E/2030E锚定区域汇总表；②序列用于趋势方向判断，精度以区域汇总表为准；③金额USD B。'], freeze=4)
wb.save(os.path.join(ATT, '附件01_全球母婴零售市场规模数据.xlsx'))

# ============ 附件02 电商渠道结构趋势 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '渠道份额'
hdr = ['渠道', '2020份额%', '2022份额%', '2025份额%', '2026E份额%', '2020-26份额变动pp', '备注']
data = []
for name, v in W.CH_STRUCT.items():
    data.append([name, v['share'][2020], v['share'][2022], v['share'][2025], v['share'][2026],
                 v['share'][2026] - v['share'][2020], v['note']])
data.append(['合计', 100, 100, 100, 100, 0, '份额合计恒为100%'])
style_sheet(ws, hdr, data, [16, 12, 12, 12, 12, 16, 44],
 '棉朵BloomBaby · 附件02-1 全球母婴电商GMV渠道份额（%）',
 notes=['口径说明：①份额=该渠道GMV÷全球母婴电商GMV合计；②2026E为预测值；③直播电商为独立统计口径（部分平台将其计入社媒电商，本表按可比口径单列，合计仍为100%）；④分母=全球母婴用品电商GMV（线上口径，不含线下）。'], freeze=4)

ws = wb.create_sheet('渠道GMV绝对值')
hdr = ['渠道', '2020(USD B)', '2022(USD B)', '2025(USD B)', '2026E(USD B)', '2025-26增速%', '2020-26复合增速%']
data = []
for name, v in W.CH_STRUCT.items():
    a20, a25, a26 = v['abs'][2020], v['abs'][2025], v['abs'][2026]
    data.append([name, a20, v['abs'][2022], a25, a26, round((a26 / a25 - 1) * 100, 1),
                 round(((a26 / a20) ** (1 / 6) - 1) * 100, 1)])
data.append(['合计', W.CH_STRUCT['综合电商平台']['gmv'][2020], W.CH_STRUCT['综合电商平台']['gmv'][2022],
             W.CH_STRUCT['综合电商平台']['gmv'][2025], W.CH_STRUCT['综合电商平台']['gmv'][2026],
             round((238 / 218 - 1) * 100, 1), round(((238 / 128) ** (1 / 6) - 1) * 100, 1)])
style_sheet(ws, hdr, data, [16, 14, 14, 14, 14, 14, 18],
 '棉朵BloomBaby · 附件02-2 全球母婴电商GMV绝对值（USD B）',
 notes=['口径说明：①绝对值=全球电商GMV合计×渠道份额；②2026E为预测值；③增速列分母为上年/基期同渠道GMV。'], freeze=4)
wb.save(os.path.join(ATT, '附件02_电商渠道结构趋势.xlsx'))

# ============ 附件03 品类细分趋势 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '品类趋势'
hdr = ['品类', '2026-30E增速%', '趋势方向', '高端化指数(0-100)', '可持续关注度(0-100)', '趋势说明']
data = [[k, v['cagr'], v['trend'], v['prem'], v['sust'], v['note']] for k, v in W.CAT_TREND.items()]
data.append(['全品类加权', W.GLOBAL_FC_CAGR, '—', round(sum(v['prem'] for v in W.CAT_TREND.values()) / 8, 1),
             round(sum(v['sust'] for v in W.CAT_TREND.values()) / 8, 1), '加权=八品类算术平均'])
style_sheet(ws, hdr, data, [26, 16, 14, 20, 22, 60],
 '棉朵BloomBaby · 附件03 母婴用品品类细分趋势（2026-2030E预测口径）',
 notes=['口径说明：①增速=该品类全球母婴用品市场2026-2030预测复合增速；②高端化指数=品类价格中枢上移与功能升级程度评分（0-100，研究机构口径）；③可持续关注度=消费者对环保/有机/可降解属性的关注权重（0-100）；④趋势方向为研究机构定性判断。'], freeze=4)
wb.save(os.path.join(ATT, '附件03_品类细分趋势.xlsx'))

# ============ 附件04 宏观政策与汇率 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '关税与政策'
hdr = ['市场', '对华进口关税假设', '消费税/VAT', '小包政策', '政策风险提示']
data = [
 ['美国(US)', '301条款+新关税综合约25%', '各州销售税0-10%不等',
  '800USD de minimis对华自2025-08-29起暂停', '直邮小包成本上升，FBA备货占比提升'],
 ['德国/欧盟(DE/EU)', '品类关税约6-12%', 'VAT 19%（IOSS简化申报）', '≤150EUR免税额度', 'EPR包装法/各国VAT合规成本'],
 ['英国(UK)', '品类关税约4-8%', 'VAT 20%', '≤135GBP免税额度', '脱欧后独立关税与VAT体系'],
 ['墨西哥(MX)', '品类关税约5-15%', 'IVA 16%', '≤50USD免税额度', '本地化清关要求提升'],
 ['泰国(TH)', '品类关税约0-20%', 'VAT 7%', '≤1500THB低值免税', '东南亚首发市场，认证为主要门槛'],
 ['越南(VN)', '品类关税约0-20%', 'VAT 10%', '≤100万VND免税', '同上'],
 ['中国跨境(天猫/京东)', '保税仓备货模式', '行邮税/综合税', '—', '监管政策波动风险'],
]
style_sheet(ws, hdr, data, [16, 26, 22, 30, 44],
 '棉朵BloomBaby · 附件04-1 主要市场关税与税务政策（2025-11口径）',
 notes=['口径说明：①关税税率为品类加权假设值，实际以HS编码归类为准；②小包免税额度为跨境直邮场景；③de minimis暂停为2025-08-29生效的政策事实；④本表为趋势分析的政策环境输入，非精确税务意见。'], freeze=4)

ws = wb.create_sheet('汇率与信心')
hdr = ['项目', '数值', '期间/口径', '说明']
data = [
 ['USD/CNY', W.FX['USD/CNY'], '2025-10均值', '管理口径折算锚点'],
 ['EUR/CNY', W.FX['EUR/CNY'], '2025-10均值', '—'],
 ['MXN/CNY', W.FX['MXN/CNY'], '2025-10均值', '—'],
 ['THB/CNY', W.FX['THB/CNY'], '2025-10均值', '东南亚扩张场景'],
 ['VND/CNY', W.FX['VND/CNY'], '2025-10均值', '东南亚扩张场景'],
 ['消费者信心指数-北美', 96.2, '2025Q3', '100=长期均值，越高越乐观'],
 ['消费者信心指数-欧洲', 94.8, '2025Q3', '—'],
 ['消费者信心指数-东南亚', 103.5, '2025Q3', '区域内泰国/越南高于均值'],
 ['消费者信心指数-拉美', 89.4, '2025Q3', '低于均值，价格敏感'],
]
style_sheet(ws, hdr, data, [30, 12, 14, 50],
 '棉朵BloomBaby · 附件04-2 汇率锚点与消费者信心指数',
 notes=['口径说明：①FX为2025-10均值；②消费者信心指数为区域加权指数（100=长期均值）；③信心指数用于判断区域需求韧性，非公司经营数据。'], freeze=4)
wb.save(os.path.join(ATT, '附件04_宏观政策与汇率环境.xlsx'))

# ============ 附件05 公司经营结构基线 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '渠道收入结构'
hdr = ['渠道编码', '渠道名称', 'FY2025E收入(USD)', '占比%', 'FY2025E同比%', '与行业趋势关联']
data = []
trend_map = {'AMZ-US': '综合电商平台份额收缩', 'AMZ-EU': '综合电商平台份额收缩',
             'DTC': '独立站DTC份额上升', 'TT': '社媒电商+直播电商上升',
             'ML': '拉美区域市场', 'TM': '中国跨境渠道'}
for ch in W.W73.CH_ORDER:
    data.append([ch, W.W73.CHANNELS[ch]['name'], W.CH_FY25E[ch], W.CH_FY25E_SHARE[ch],
                 W.CH_FY25E_YOY[ch], trend_map[ch]])
data.append(['合计', '—', W.REV_FY25E, 100.0, round(W.REV_FY25E_YOY, 1), '—'])
style_sheet(ws, hdr, data, [10, 30, 18, 10, 14, 30],
 '棉朵BloomBaby · 附件05-1 FY2025E分渠道收入结构（管理口径）',
 notes=['口径说明：①FY2025E=2025-01~10实际+11/12模型估算；②占比分母=六渠道确认收入合计US$8,110,549；③同比=FY2025E vs FY2024同渠道；④"与行业趋势关联"为渠道归类标注，非结论。'], freeze=4)

ws = wb.create_sheet('品类收入结构')
hdr = ['品类', 'FY2025E收入占比%', '对应行业品类', '行业2026-30E增速%', '我司品类增速假设%']
data = []
for cat, share in W.CAT_REV_SHARE.items():
    # 映射到 CAT_TREND 键
    key = {'消耗品': '消耗品（纸尿裤/湿巾）', '喂养': '喂养（奶瓶/辅食/水具）', '家居': '家居（床品/床垫/护栏）',
           '洗护': '洗护个护', '玩具': '玩具益智', '服饰': '服饰', '健康': '健康监测',
           '出行': '大件出行（车/座椅/背带）'}[cat]
    data.append([cat, share, key, W.CAT_TREND[key]['cagr'], W.CAT_TREND[key]['cagr']])
style_sheet(ws, hdr, data, [14, 20, 30, 20, 20],
 '棉朵BloomBaby · 附件05-2 FY2025E品类收入结构与行业增速对照',
 notes=['口径说明：①品类收入占比为商品中心管理口径快照（合计100%）；②行业增速取自附件03；③"我司品类增速假设"暂按行业增速填列，供暴露度测算参考，非经营承诺。'], freeze=4)
# ============ 附件05-3 2026年度目标与预算项（G1~G7） ============
ws = wb.create_sheet('2026目标与预算项')
hdr = ['目标编号', '目标事项', '预算(USD)', '预算状态', '历史ROI', '备注']
data = [
 ['G1','东南亚站开拓（泰国/越南首批品类）',2800000,'全额保障',1.8,'与行业最高增速区域匹配'],
 ['G2','会员体系与复购提升',1200000,'按计划推进',2.1,'复购率目标+2pp'],
 ['G3','DTC品牌升级（独立站品牌化）',900000,'预算顺延',2.4,'延后至2027评估'],
 ['G4','TikTok达人矩阵扩张',1500000,'预算顺延',3.00,'ROI=3.00为G1~G7预算项中最高'],
 ['G5','核心品类高端化升级',800000,'按计划推进',2.7,'消耗品/洗护高端线'],
 ['G6','供应链与海外仓优化',1500000,'按计划推进',1.6,'FBA备货与逆向履约'],
 ['G7','Mercado Libre墨西哥站优化',600000,'预算顺延',1.3,'西语本地化与物流'],
]
style_sheet(ws, hdr, data, [9, 34, 13, 11, 9, 40],
 '棉朵BloomBaby · 附件05-3 2026年度目标与预算项（G1~G7，战略与规划部2025-10-30发布）',
 notes=['口径说明：①预算状态=2026年度预算审议结果：全额保障=预算全额批准；按计划推进=预算批准按原计划执行；预算顺延=预算延后至2027或削减，本年不执行；②历史ROI=该预算项近12个月投入产出比（贡献利润÷投入），用于战略含义分析；③本表为附件06 TREND-08"对2026年度计划的战略含义"判定的公司侧基线。'], freeze=4)
wb.save(os.path.join(ATT, '附件05_公司经营结构基线.xlsx'))

# ============ 附件06 趋势分析口径与评级规则 ============
RULES = [
 ['TREND-01', '趋势定义',
  '趋势=同一指标连续≥2个观测点同向变化且幅度达阈值：市场规模类=区间复合增速绝对值≥3%；渠道份额类=份额变动≥3pp；品类类=增速排名前3或后2；宏观类=政策/汇率发生实质变化。单点波动不构成趋势',
  '判定门槛'],
 ['TREND-02', '数据来源分级',
  'A=官方统计/监管文件/上市公司披露；B=行业研究机构报告；C=媒体/自媒体/论坛。结论须标注来源等级；本附件数据默认B级（行业研究机构口径），宏观政策为A/B级混合',
  '可信度分级'],
 ['TREND-03', '置信度评级',
  '高=≥2个独立B级以上来源一致或A/B级官方数据；中=单一B级来源或口径存疑；低=C级来源或模型推测。每条趋势须给出置信度',
  '结论强度'],
 ['TREND-04', '时间窗口径',
  '趋势判断基于2020-2025实际+2026-2030E预测；预测值须标注E后缀；历史序列2021-2024为插值估算，仅用于方向判断',
  '期间纪律'],
 ['TREND-05', '重大性阈值',
  '对公司FY2025E收入影响≥5%（=US$405,527，分母FY2025E收入US$8,110,549）或涉及≥2个渠道/≥3个品类的趋势标记"高相关"；低于阈值标记"一般相关"；无直接关联标记"间接相关"',
  '公司相关性'],
 ['TREND-06', '口径区分',
  '市场规模=母婴用品零售市场（线上+线下）；电商GMV=线上交易总额（未扣退款/平台费）；公司收入=确认收入口径（GMV扣除退款与平台佣金/履约费后净额）。三者不得混用，引用时须注明口径',
  '防混淆'],
 ['TREND-07', '方向分类',
  '趋势方向分三类：增长（指标上升）、下降（指标下降）、结构迁移（份额此消彼长）。结构迁移必须给出份额变动pp值与至少两个方向相反的渠道/品类对照',
  '分类标准'],
 ['TREND-08', '交付要求',
  '输出《2026母婴跨境零售行业趋势分析报告》：含趋势清单（≥8条，每条含方向/幅度/置信度/公司相关性/数据来源等级）、区域机会排序、渠道结构迁移量化、品类趋势与我司品类结构对照、宏观风险评估、对2026年度计划的战略含义',
  '报告结构'],
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '趋势分析规则'
hdr = ['规则编号', '规则名称', '规则内容', '类别']
data = [list(r) for r in RULES]
style_sheet(ws, hdr, data, [10, 18, 110, 14],
 '棉朵BloomBaby · 附件06 趋势分析口径与评级规则 TREND-01~08（战略与规划部2025-10-30发布）',
 notes=['说明：①本规则集适用于2026年度规划前行业趋势分析专项；②规则优先级：TREND-06口径定义>TREND-01趋势判定>TREND-05相关性分级>TREND-03置信度>TREND-02来源分级。'], freeze=4)
wb.save(os.path.join(ATT, '附件06_趋势分析口径与评级规则.xlsx'))

# ============ deliverable ============
# 预计算关键衍生值
MKT_GROW = {c: W.REGION_MKT[c]['fc'] for c in W.REG_ORDER}
SEA_2030 = r2(W.REGION_MKT['SEA']['v2025'] * (1 + W.REGION_MKT['SEA']['fc'] / 100) ** 5)
SEA_SHARE25 = r2(W.REGION_MKT['SEA']['v2025'] / W.MKT_2025_TOTAL * 100)
SEA_SHARE30 = r2(SEA_2030 / W.MKT_2030_TOTAL * 100)
AMZ_DEP = r2(W.CH_FY25E_SHARE['AMZ-US'] + W.CH_FY25E_SHARE['AMZ-EU'])
MATERIALITY = r2(W.REV_FY25E * 0.05)
CH_ABS_CHG = {k: r2((v['abs'][2026] / v['abs'][2025] - 1) * 100) for k, v in W.CH_STRUCT.items()}

wb = openpyxl.Workbook()
ws = wb.active; ws.title = '趋势清单总览'
hdr = ['趋势编号', '趋势名称', '方向', '幅度', '置信度', '公司相关性', '来源等级', '战略含义']
data = [
 ['T01', '东南亚市场高增长', '增长', 'SEA 2026-30E CAGR 9.8%（全球5.3%的1.8倍）；2030E 61.6B，占全球比重14.7%→18.2%', '高', '高相关', 'B', '2026Q2东南亚站为最大增量机会；泰国+越南首批品类已锁定'],
 ['T02', '社媒电商份额跃升', '结构迁移', '份额6%→22%（+16pp，2020→2026E）；GMV 7.7B→52.4B（约5.8倍）', '高', '高相关', 'B', 'TikTok Shop已验证（我司TT收入同比+206.4%）；2026计划+76.7%'],
 ['T03', '直播电商快速渗透', '增长', '份额2%→12%（+10pp）；GMV 2.6B→28.6B（约10倍）', '高', '高相关', 'B', '达人矩阵G4举措被预算顺延，存在机会成本'],
 ['T04', '综合平台份额收缩', '结构迁移', '份额52%→35%（-17pp）；GMV增速仅+0.6%（2025→2026E）', '高', '高相关', 'B', 'Amazon依赖风险：AMZ-US+EU占我司收入50.95%，平台迁移需对冲'],
 ['T05', '独立站DTC份额上升', '结构迁移', '份额15%→26%（+11pp）；GMV 19.2B→61.9B（+222%）', '高', '高相关', 'B', '我司DTC占比16.25%低于行业26%，品牌升级G3被顺延'],
 ['T06', '品类高端化加速', '结构迁移', '洗护/健康/大件出行高端化指数74-81；全品类加权68.4', '中', '高相关', 'B', '消耗品占我司收入38%但行业增速仅4.1%，组合向高端品倾斜'],
 ['T07', '可持续消费权重上升', '增长', '洗护可持续关注度82、消耗品78；全品类加权62.5', '中', '一般相关', 'B', '有机/可降解属性成差异化卖点，供应链需认证配合'],
 ['T08', '美国de minimis暂停推高直邮成本', '下降（成本项）', '800USD小包免税对华2025-08-29暂停；母婴类综合税负约25%+销售税', '高', '高相关', 'A/B', '跨境直邮模式成本上升；SEA直邮与FBA备货结构需重估'],
 ['T09', '区域需求韧性分化', '结构迁移', '消费者信心：东南亚103.5>北美96.2>欧洲94.8>拉美89.4', '中', '一般相关', 'B', '拉美（ML收入占比5.42%）需求偏弱，东南亚信心最强支持扩张'],
 ['T10', '拉美市场中速增长但价格敏感', '增长', 'LATAM 2026-30E CAGR 6.2%；线上可及8.5B→11.9B', '中', '一般相关', 'B', '墨西哥站优化G7被顺延合理；价格带策略需本地化'],
]
style_sheet(ws, hdr, data, [9, 26, 14, 52, 10, 12, 10, 56],
 '棉朵BloomBaby · 2026母婴跨境零售行业趋势分析报告——趋势清单（基准日2025-11-01）',
 notes=['口径：①方向∈{增长/下降/结构迁移}；②幅度须含数值与分母；③置信度按TREND-03；④相关性按TREND-05（阈值=FY2025E收入5%=US$405,527）；⑤来源等级按TREND-02。'], freeze=4)

ws = wb.create_sheet('区域机会排序')
hdr = ['排名', '区域', '2025E市场(USD B)', '2030E市场(USD B)', '2026-30E CAGR%', '线上可及2030E(USD B)', 'CR5%', '机会评分(主观1-5)', '排序依据']
data = []
scores = {'SEA': 5, 'LATAM': 3, 'EU': 3, 'NA': 4}
for i, code in enumerate(sorted(W.REG_ORDER, key=lambda c: -W.REGION_MKT[c]['fc']), 1):
    m = W.REGION_MKT[code]
    v2030 = r2(m['v2025'] * (1 + m['fc'] / 100) ** 5)
    data.append([i, m['name'], m['v2025'], v2030, m['fc'], m['online_2030'], m['cr5'],
                 scores[code], '增速×可及规模×我司现状匹配'])
style_sheet(ws, hdr, data, [8, 26, 16, 16, 16, 20, 10, 18, 40],
 '棉朵BloomBaby · 区域市场机会排序（2026-2030E）',
 notes=['口径：①排序按2026-30E复合增速降序：东南亚9.8%>拉美6.2%>欧洲3.6%>北美4.4%（并列时按可及规模）；②机会评分为分析师综合判断（1-5），非规则计算值；③线上可及市场为SOM测算基数。'], freeze=4)

ws = wb.create_sheet('渠道结构迁移量化')
hdr = ['渠道', '2020份额%', '2025份额%', '2026E份额%', '份额变动pp(20→26)', 'GMV 2025(USD B)', 'GMV 2026E(USD B)', '25→26增速%', '我司对应渠道及FY2025E占比%']
data = []
comp_map = {'综合电商平台': 'Amazon US+EU（31.65%+19.30%=50.95%）', '独立站DTC': '独立站DTC（16.25%）',
            '社媒电商': 'TikTok Shop US/UK（13.26%）', '直播电商': 'TikTok Shop直播（含于13.26%）',
            '其他': '天猫国际等（14.12%）'}
for name, v in W.CH_STRUCT.items():
    data.append([name, v['share'][2020], v['share'][2025], v['share'][2026],
                 v['share'][2026] - v['share'][2020], v['abs'][2025], v['abs'][2026],
                 CH_ABS_CHG[name], comp_map[name]])
style_sheet(ws, hdr, data, [14, 12, 12, 12, 18, 16, 16, 12, 40],
 '棉朵BloomBaby · 渠道结构迁移量化对照',
 notes=['口径：①份额变动pp=2026E份额−2020份额；②GMV绝对值=全球母婴电商GMV口径；③我司占比分母=FY2025E确认收入US$8,110,549（确认收入口径，与GMV口径不同，见TREND-06）。'], freeze=4)

ws = wb.create_sheet('品类趋势与我司结构对照')
hdr = ['我司品类', '我司收入占比%', '行业品类', '行业2026-30E增速%', '高端化指数', '可持续关注度', '组合含义']
data = []
key_map = {'消耗品': '消耗品（纸尿裤/湿巾）', '喂养': '喂养（奶瓶/辅食/水具）', '家居': '家居（床品/床垫/护栏）',
           '洗护': '洗护个护', '玩具': '玩具益智', '服饰': '服饰', '健康': '健康监测',
           '出行': '大件出行（车/座椅/背带）'}
meaning = {'消耗品': '占比最大但行业增速低于均值，需靠高端化/可持续属性提价',
           '喂养': '增速高于均值，材质升级是差异化方向',
           '家居': '增速中性，环保面料与护脊功能升级',
           '洗护': '增速+高端化+可持续三高，战略优先级应上调',
           '玩具': '增速中性偏上，STEM/感统细分机会',
           '服饰': '增速最快品类之一但我司占比仅3%，扩张空间大',
           '健康': '增速最快但占比仅2%，器械认证壁垒制约',
           '出行': '增速最低但高客单，认证壁垒与长换购周期'}
for cat, share in W.CAT_REV_SHARE.items():
    key = key_map[cat]; t = W.CAT_TREND[key]
    data.append([cat, share, key, t['cagr'], t['prem'], t['sust'], meaning[cat]])
style_sheet(ws, hdr, data, [12, 16, 30, 20, 14, 16, 56],
 '棉朵BloomBaby · 品类趋势与我司收入结构对照',
 notes=['口径：①我司占比分母=FY2025E品类收入结构快照（合计100%）；②行业增速=2026-30E预测；③组合含义为分析师判断，非规则计算。'], freeze=4)

ws = wb.create_sheet('宏观风险评估')
hdr = ['风险项', '量化影响', '涉及渠道/模式', '应对方向']
data = [
 ['美国de minimis对华暂停（2025-08-29）', '800USD以下直邮小包需缴关税+销售税；母婴类综合税负约25%+', '跨境直邮、独立站小包', '提高FBA备货占比；SEA直邮模式成本重估'],
 ['关税税率上行风险', 'US 25%/EU 6-12%+VAT19%/UK VAT20%/MX IVA16%', '全渠道', '价格联动与税费传导机制；高关税市场优先FBA模式'],
 ['汇率波动', 'USD/CNY 7.10、EUR/CNY 7.80、MXN/CNY 0.41、THB/CNY 0.206、VND/CNY 0.002（2025-10均值）', '全渠道', '分币种定价与套保策略；新兴市场币种波动更大'],
 ['消费者信心分化', '东南亚103.5 vs 拉美89.4（100=均值）', '区域选择', '资源向高信心区域倾斜；拉美以性价比品类切入'],
 ['合规认证周期', '东南亚出行/健康品类合规门槛=高，认证周期>6个月', '东南亚扩张', '首批品类选服饰+喂养规避高门槛品类'],
]
style_sheet(ws, hdr, data, [26, 44, 24, 44],
 '棉朵BloomBaby · 宏观政策与环境风险评估',
 notes=['口径：①量化影响取自附件04；②应对方向为分析建议，非承诺；③政策时点以2025-11-01为基准。'], freeze=4)

ws = wb.create_sheet('战略含义与口径说明')
notes = [
 f'1. 分析基准日{ASOF}；市场数据为2025E实际估算+2026-30E预测（TREND-04）。',
 f'2. 全球母婴零售市场2025E合计{W.MKT_2025_TOTAL}B USD、2030E合计{W.MKT_2030_TOTAL}B USD，2026-30E复合增速{W.GLOBAL_FC_CAGR}%；东南亚增速{W.REGION_MKT["SEA"]["fc"]}%为四区域最快，2030E占比升至{round(SEA_SHARE30,1)}%。',
 f'3. 电商渠道结构迁移：社媒电商份额6%→22%（+16pp）、直播2%→12%（+10pp）、独立站15%→26%（+11pp）、综合平台52%→35%（-17pp）；2025→2026E GMV增速社媒+33.4%、直播+45.6%、DTC+18.3%、平台+0.6%、其他-50.4%。',
 f'4. 公司暴露度：Amazon系渠道（AMZ-US+AMZ-EU）占FY2025E收入{AMZ_DEP}%——平台份额收缩趋势直接影响半数收入；TikTok Shop占13.26%且同比+206.4%，社媒电商上行已被验证；DTC占16.25%低于行业2026E的26%。',
 f'5. 品类组合：消耗品占我司收入38%但行业增速4.1%低于均值；服饰（3%）/健康（2%）增速7.1%/8.8%为最快品类，组合向高增速品类倾斜空间大。',
 f'6. 重大性阈值=FY2025E收入5%=US${MATERIALITY:,.0f}；趋势清单10条中高相关6条（T01-T06+T08）。',
 '7. 数据来源：附件01-05为行业研究机构口径（B级），附件04宏观政策为A/B级混合；置信度按TREND-03评级。',
]
for i, t in enumerate(notes, 1):
    ws.cell(i, 1, t).alignment = Alignment(wrap_text=True, vertical='top')
ws.column_dimensions['A'].width = 120
wb.save(os.path.join(DEL, '2026母婴跨境零售行业趋势分析报告.xlsx'))

# ============ derived.json ============
json.dump(dict(
    asof=ASOF, mkt_2025=W.MKT_2025_TOTAL, mkt_2030=W.MKT_2030_TOTAL, global_fc=W.GLOBAL_FC_CAGR,
    region={c: dict(v2025=W.REGION_MKT[c]['v2025'], v2030=r2(W.REGION_MKT[c]['v2025'] * (1 + W.REGION_MKT[c]['fc'] / 100) ** 5), fc=W.REGION_MKT[c]['fc']) for c in W.REG_ORDER},
    sea_2030=SEA_2030, sea_share25=SEA_SHARE25, sea_share30=SEA_SHARE30,
    ch_abs_chg=CH_ABS_CHG, amz_dep=AMZ_DEP, materiality=MATERIALITY,
    rev_fy25e=W.REV_FY25E, ch_fy25e_share=W.CH_FY25E_SHARE, cat_rev_share=W.CAT_REV_SHARE,
), open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)

print('MKT 2025/2030:', W.MKT_2025_TOTAL, W.MKT_2030_TOTAL, 'global fc:', W.GLOBAL_FC_CAGR)
print('SEA 2030:', SEA_2030, 'share25/30:', SEA_SHARE25, SEA_SHARE30)
print('AMZ_DEP:', AMZ_DEP, 'MATERIALITY:', MATERIALITY)
print('CH_ABS_CHG:', CH_ABS_CHG)
