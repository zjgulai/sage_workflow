#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057001507753771 · 渠道战略与拓展工作流/提交渠道合作审批
场景：2025-11-01，棉朵BloomBaby 2026 年度新渠道拓展尽调完成，5 个候选渠道
（Shopee Thailand / Lazada Vietnam / Temu US / TikTok Shop UK 扩展 / Walmart Marketplace US）
须按 CH-01~10 审批规则评分并提交《2026新渠道合作审批申请》。
生成 attachments(5份xlsx) + deliverables + tmp/derived.json。
"""
import json, os, sys
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave36_common as W
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)
style_sheet = W.style_sheet

# ============ 评分规则（附件01 内置，CH-02~06 分档表） ============
# 五维评分：类目匹配度/佣金竞争力/履约可行性/市场需求/合规风险，各 0-20 分，总分 100
DIM_SCORE = {
    'cat':   {'一级类目': 20, '二级类目': 16, '三级泛类目': 10, '无对应类目': 4},
    'comm':  [(0.08, 20), (0.12, 16), (0.16, 12), (0.20, 8)],   # 上界含；>0.20→4
    'ful':   {'direct': 20, 'newline': 16, 'overseas': 12, 'forced': 6, 'none': 2},
    'mkt':   [(20e9, 0.08, 20), (10e9, 0.05, 16), (5e9, None, 12), (2e9, None, 8)],  # 其他→4
    'comp':  [(0, 20), (1, 16), (2, 12), (3, 8)],              # 资质项数；≥4→4
}

def comm_score(rate):
    for ub, pt in DIM_SCORE['comm']:
        if rate <= ub + 1e-9:
            return pt
    return 4

def mkt_score(tam_usd_b, cagr):
    tam = tam_usd_b * 1e9
    for t_ub, c_min, pt in DIM_SCORE['mkt']:
        if tam >= t_ub and (c_min is None or cagr >= c_min):
            return pt
    return 4

def comp_score(n):
    for ub, pt in DIM_SCORE['comp']:
        if n <= ub:
            return pt
    return 4

# ============ 候选渠道（附件02） ============
# code,name,country,platform_type,cat_level,comm_rate,pay_fee,ful_mode_key,
# tam_b,cagr,qual_n,settle,prefund_pct,price_power,model,banned_class2
CHANNELS = [
 ('CH-NEW-01','Shopee Thailand','TH','综合电商平台','二级类目',0.060,0.025,'overseas',
  12.0,0.075,3,'T+15',0.00,'有','半托管（卖家自发货，SLS物流可选）','否'),
 ('CH-NEW-02','Lazada Vietnam','VN','综合电商平台','二级类目',0.050,0.030,'overseas',
  9.0,0.090,2,'T+30',0.10,'有','半托管（卖家自发货，LEX履约可选）','否'),
 ('CH-NEW-03','Temu US','US','全托管平台','二级类目',0.180,0.040,'forced',
  25.0,0.050,1,'T+45',0.00,'无（平台统一定价）','全托管（平台代发货并定价）','否'),
 ('CH-NEW-04','TikTok Shop UK','UK','内容电商平台','一级类目',0.080,0.020,'direct',
  8.0,0.060,1,'T+30',0.00,'有','半托管（商家自发货/FBA）','是（软商品受UKCA限制）'),
 ('CH-NEW-05','Walmart Marketplace US','US','综合电商平台','一级类目',0.120,0.020,'forced',
  25.0,0.040,4,'T+60',0.00,'有','半托管（WFS平台履约强制倾向）','否'),
]
FUL_SCORE = {'direct': 20, 'newline': 16, 'overseas': 12, 'forced': 6, 'none': 2}
FUL_LABEL = {'direct':'现有履约网络直接覆盖','newline':'需新开跨境直发线路',
             'overseas':'需新建海外仓或第三方仓配合','forced':'平台履约强制且成本高','none':'无可行履约'}

# ============ 附件01 规则 ============
def build_rules():
    wb = openpyxl.Workbook()
    ws = wb.active; ws.title = '评分标准CH-01~06'
    rows = [
     ('规则编号','规则名称','判定口径','分值/阈值','适用维度'),
     ('CH-01','五维评分框架','每个候选渠道按类目匹配度、佣金竞争力、履约可行性、市场需求、合规风险五个维度独立评分，合计100分','各维度0-20分，总分=五维之和','全部'),
     ('CH-02','类目匹配度评分','母婴一级类目=20；母婴二级类目=16；三级/泛类目=10；无对应类目=4','20/16/10/4','类目匹配度'),
     ('CH-03','佣金竞争力评分','综合佣金率=平台佣金率+支付手续费率；≤8%=20；(8%,12%]=16；(12%,16%]=12；(16%,20%]=8；>20%=4','20/16/12/8/4','佣金竞争力'),
     ('CH-04','履约可行性评分','现有履约网络直接覆盖=20；需新开跨境直发线路=16；需新建海外仓或第三方仓配合=12；平台履约强制且成本高=6；无可行履约=2','20/16/12/6/2','履约可行性'),
     ('CH-05','市场需求评分','以附件04目标市场母婴TAM与近2年CAGR判定：TAM≥$20B且CAGR≥8%=20；TAM≥$10B且CAGR≥5%=16；TAM≥$5B=12；TAM≥$2B=8；其他=4','20/16/12/8/4','市场需求'),
     ('CH-06','合规风险评分','按准入资质要求项数判定：0项=20；1项=16；2项=12；3项=8；≥4项或需本地牌照/实体=4','20/16/12/8/4','合规风险'),
    ]
    style_sheet(ws, ['规则编号','规则名称','判定口径','分值/阈值','适用维度'],
                [r[1:] for r in rows[1:]], [10,16,70,16,12],
                '棉朵BloomBaby · 2026新渠道合作审批规则（评分部分 CH-01~06）',
                notes=['数据基准日2025-11-01；评分对象为附件02五个候选渠道。'])
    ws2 = wb.create_sheet('否决与决策CH-07~10')
    rows2 = [
     ('CH-07','硬性否决条件','满足任一条即直接否决，不再计算决策分档：①综合佣金率>25%；②平台禁止母婴二类产品（洗护/喂养器具/二类医疗器械）入驻；③结算账期>T+60天且预付款比例>30%；④全托管模式且品牌无自主定价权','否决优先于评分','全部'),
     ('CH-08','决策阈值','总分≥75=批准；60≤总分<75=有条件批准；45≤总分<60=暂缓（须补充尽调材料后重新提交）；总分<45=否决','批准/有条件批准/暂缓/否决','全部'),
     ('CH-09','有条件批准约束','有条件批准渠道须同时满足：试点期≤90天；首个季度GMV上限≤$200,000；保证金缴纳上限≤$50,000；试点期内按周回传经营数据','试点期/GMV上限/保证金上限','有条件批准渠道'),
     ('CH-10','审批路由','批准→总经理审批；有条件批准→渠道副总裁审批；暂缓→渠道总监审批（退回补件）；否决→渠道总监备案','按决策结果路由','全部'),
    ]
    style_sheet(ws2, ['规则编号','规则名称','判定口径','约束/阈值','适用范围'],
                [r[1:] for r in rows2], [10,18,80,26,16],
                '棉朵BloomBaby · 2026新渠道合作审批规则（否决/决策/路由 CH-07~10）',
                notes=['否决条件逐项核查，任一命中即否决；否决优先于CH-08评分分档。'])
    wb.save(f'{ATT}/附件01_渠道合作审批规则与评分标准.xlsx')

# ============ 附件02 候选渠道基本信息 ============
def build_candidates():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '候选渠道清单'
    hdr = ['渠道编码','渠道名称','国家/站点','平台类型','母婴类目层级','平台佣金率','支付手续费率',
           '综合佣金率','履约模式','目标市场母婴TAM(USD亿)','近2年CAGR','准入资质要求项数',
           '结算账期','预付款比例','自主定价权','合作模式','二类产品准入']
    data = []
    for c in CHANNELS:
        code,name,cty,pt,cat,comm,pay,ful,tam,cagr,qual,settle,prefund,pp,model,b2 = c
        data.append([code,name,cty,pt,cat,comm,pay,round(comm+pay,4),FUL_LABEL[ful],tam,cagr,qual,
                     settle,prefund,pp,model,b2])
    style_sheet(ws, hdr, data, [11,20,10,12,10,10,11,11,26,14,10,13,9,10,14,30,10],
                '棉朵BloomBaby · 2026新渠道候选清单（尽调完成，待审批）',
                notes=['综合佣金率=平台佣金率+支付手续费率（CH-03口径）；TAM/CAGR口径见附件04；履约模式判定见附件03条款。'])
    wb.save(f'{ATT}/附件02_候选渠道基本信息.xlsx')

# ============ 附件03 商务条款明细 ============
def build_terms():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '商务条款明细'
    hdr = ['渠道编码','渠道名称','佣金阶梯说明','参考广告成本','平台退货率参考','结算与账期',
           '预付款/保证金','GMV相关条款','定价权说明','履约条款','准入资质清单','独家/排他条款']
    terms = {
     'CH-NEW-01': ['阶梯佣金：月GMV<$50k按6.0%；$50k-200k按5.5%；>$200k按5.0%','CPC参考$0.18-0.35；CPM参考$4.5','约18-22%（母婴均值）','每周结算，T+15到账','预付款0%；店铺保证金约$1,000-5,000','无GMV上限；新店90天流量扶持','卖家自主定价','SLS物流可选；大件（>5kg）直发时效>21天，建议海外仓','泰国FDA部分品类备案；跨境电商营业登记；本地进口代理','无排他要求'],
     'CH-NEW-02': ['阶梯佣金：月GMV<$30k按5.0%；$30k-150k按4.5%；>$150k按4.0%','CPC参考$0.12-0.28；CPM参考$3.8','约16-20%','半月结，T+30到账','预付款10%（首批补货）；保证金约$500-3,000','无GMV上限','卖家自主定价','LEX履约可选；东南亚直发时效10-18天','越南经销许可；跨境电商登记','无排他要求'],
     'CH-NEW-03': ['全托管模式：佣金+履约+流量打包扣点，综合费率约22%','平台统一投流，卖家不可控','平台履约退货率约25%','T+45结算','预付款0%；无保证金（全托管）','平台分配GMV目标，卖家无经营自主权','无定价权（平台统一定价）','全托管发货，卖家仅供货','一般贸易资质即可','无排他要求'],
     'CH-NEW-04': ['跨境佣金8.0%；本地仓发货佣金9.5%','GMV Max广告按销售额3-6%','约15-18%','T+30结算','预付款0%；保证金约$500','无GMV上限','卖家自主定价','商家自发货或FBA欧洲仓发货','UKCA标志（软商品/服饰类目受限）；VAT注册','无排他要求'],
     'CH-NEW-05': ['推荐佣金：母婴类目12%；WFS履约费另计约6-8%','CPC参考$0.35-0.60；Walmart Connect按CPC','约12-15%','月结，T+60到账','预付款0%；保证金$50/品类','部分类目设置GMV门槛；WFS使用率要求','卖家自主定价（WFS模式除外）','WFS平台履约对多数卖家强制倾向；FBW备货周期长','美国实体/税号 resale certificate；WFS入仓；类目审核','无排他要求'],
    }
    data = []
    for c in CHANNELS:
        code = c[0]
        data.append([code, c[1]] + terms[code])
    style_sheet(ws, hdr, data, [11,20,30,22,18,20,20,26,18,26,26,16],
                '棉朵BloomBaby · 候选渠道商务条款明细（尽调摘录）',
                notes=['佣金阶梯/广告成本/退货率为尽调参考值；履约与资质条款与附件02履约模式、资质项数一一对应。'])
    wb.save(f'{ATT}/附件03_渠道商务条款明细.xlsx')

# ============ 附件04 目标市场需求数据 ============
def build_market():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '目标市场需求数据'
    hdr = ['目标市场','覆盖渠道','母婴市场规模TAM(USD亿)','近2年CAGR','0-3岁人口(百万)',
           '母婴线上渗透率','主要平台格局','跨境物流时效参考','数据来源口径']
    data = [
     ['美国US','Temu US / Walmart US / TikTok Shop UK(参照)',25.0,0.050,19.5,0.62,'Amazon主导；Walmart/Temu/TikTok份额上升','海外仓5-8天；直发10-15天','第三方研究院2025H1估算'],
     ['英国UK','TikTok Shop UK',8.0,0.060,3.2,0.58,'Amazon主导；TikTok Shop增速最快','FBA欧洲仓3-6天','第三方研究院2025H1估算'],
     ['泰国TH','Shopee Thailand',12.0,0.075,2.1,0.41,'Shopee主导；Lazada第二','海外仓2-4天；直发7-15天','第三方研究院2025H1估算'],
     ['越南VN','Lazada Vietnam',9.0,0.090,3.8,0.33,'Shopee/Lazada双寡头','海外仓3-5天；直发10-18天','第三方研究院2025H1估算'],
     ['墨西哥MX','MercadoLibre MX（既有）',6.5,0.070,4.6,0.29,'MercadoLibre近乎垄断','墨西哥海外仓2-5天','第三方研究院2025H1估算'],
     ['德国DE','Amazon DE（既有）',11.0,0.045,2.4,0.60,'Amazon主导','FBA欧洲仓3-6天','第三方研究院2025H1估算'],
    ]
    style_sheet(ws, hdr, data, [12,30,16,10,14,14,32,22,20],
                '棉朵BloomBaby · 2026新渠道目标市场需求数据（尽调汇总）',
                notes=['TAM=目标市场母婴（0-6岁用品）线上零售规模估算；CAGR=近2年复合增速；候选渠道TAM/CAGR取值与附件02一致。'])
    wb.save(f'{ATT}/附件04_目标市场需求数据.xlsx')

# ============ 附件05 既有渠道经营基准 ============
def build_existing():
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = '既有渠道基准'
    hdr = ['渠道','2025Q3 GMV(USD)','综合佣金率','净利率','Q3订单量','履约模式','备注']
    data = [
     ['Amazon US', 875544, 0.15, 0.102, 41230, 'FBA美西', '基本盘；广告费率6.5%'],
     ['Amazon DE', 454258, 0.15, 0.092, 18640, 'FBA欧洲', '欧洲放量中；汇兑折损-$1,816'],
     ['Amazon UK', 345043, 0.15, 0.086, 15980, 'FBA欧洲', '软商品受UKCA限制'],
     ['Shopify US', 279968, 0.03, 0.201, 12450, '杭州仓直发', '净利率最高；品牌私域'],
     ['TikTok Shop US', 179663, 0.08, 0.056, 21300, '杭州仓/三方仓', '达人直播；广告费率21.9%'],
     ['MercadoLibre MX', 115148, 0.14, -0.051, 9800, '墨西哥海外仓', '唯一亏损渠道；大件尾程+关税侵蚀'],
    ]
    style_sheet(ws, hdr, data, [18,16,12,10,12,18,34],
                '棉朵BloomBaby · 既有渠道2025Q3经营基准（对比参照）',
                notes=['GMV/净利率为2025Q3口径；用于新渠道协同与替代分析，不参与CH评分。'])
    wb.save(f'{ATT}/附件05_既有渠道经营基准.xlsx')

# ============ 评分计算 ============
def score_channel(c):
    code,name,cty,pt,cat,comm,pay,ful,tam,cagr,qual,settle,prefund,pp,model,b2 = c
    total_rate = comm + pay
    s_cat = DIM_SCORE['cat'][cat]
    s_comm = comm_score(total_rate)
    s_ful = FUL_SCORE[ful]
    s_mkt = mkt_score(tam, cagr)
    s_comp = comp_score(qual)
    total = s_cat + s_comm + s_ful + s_mkt + s_comp
    vetoes = []
    if total_rate > 0.25: vetoes.append('CH-07①综合佣金率>25%')
    if b2 == '是': vetoes.append('CH-07②平台禁止二类产品入驻')
    if settle_days(settle) > 60 and prefund > 0.30: vetoes.append('CH-07③账期>T+60且预付>30%')
    if '全托管' in model and pp.startswith('无'): vetoes.append('CH-07④全托管且无自主定价权')
    if total >= 75: dec = '批准'
    elif total >= 60: dec = '有条件批准'
    elif total >= 45: dec = '暂缓'
    else: dec = '否决'
    if vetoes: dec = '否决'
    route = {'批准':'总经理审批','有条件批准':'渠道副总裁审批','暂缓':'渠道总监审批（退回补件）','否决':'渠道总监备案'}[dec]
    return dict(code=code,name=name,cat=cat,total_rate=round(total_rate,4),
                s_cat=s_cat,s_comm=s_comm,s_ful=s_ful,s_mkt=s_mkt,s_comp=s_comp,total=total,
                vetoes=vetoes,decision=dec,route=route,
                ful_label=FUL_LABEL[ful],model=model,tam=tam,cagr=cagr)

def settle_days(s):
    return int(s.replace('T+',''))

SCORES = [score_channel(c) for c in CHANNELS]

# ============ deliverable ============
def build_deliverable():
    wb = openpyxl.Workbook()
    # Sheet1 评分总表
    ws = wb.active; ws.title = '评分总表'
    style_sheet(ws,
        ['渠道编码','渠道名称','类目匹配度(20)','佣金竞争力(20)','履约可行性(20)','市场需求(20)','合规风险(20)','总分(100)','否决核查','审批决策','审批路由'],
        [[s['code'],s['name'],s['s_cat'],s['s_comm'],s['s_ful'],s['s_mkt'],s['s_comp'],s['total'],
          ('命中:'+'；'.join(s['vetoes'])) if s['vetoes'] else '通过',
          s['decision'],s['route']] for s in SCORES],
        [11,20,12,12,12,12,12,10,34,12,22],
        '棉朵BloomBaby · 2026新渠道合作审批申请表（评分汇总，基准日2025-11-01）',
        notes=['评分规则CH-01~06、否决与决策规则CH-07~10见附件01；五维得分依据附件02~04逐项核定。'])
    # Sheet2 否决条件核查
    ws2 = wb.create_sheet('否决条件核查')
    veto_rows = []
    for s,c in zip(SCORES,CHANNELS):
        code,name,cty,pt,cat,comm,pay,ful,tam,cagr,qual,settle,prefund,pp,model,b2 = c
        tr = round(comm+pay,4)
        veto_rows.append([s['code'],s['name'],'CH-07①佣金率>25%',f'{tr:.1%}','否' if tr>0.25 else '是',
                          '否' if tr>0.25 else '通过'])
        veto_rows.append([s['code'],s['name'],'CH-07②二类产品禁入',b2,'否' if b2=='是' else '是',
                          '否' if b2=='是' else '通过'])
        sd = settle_days(settle)
        veto_rows.append([s['code'],s['name'],'CH-07③账期>T+60且预付>30%',f'{settle}/{prefund:.0%}',
                          '否' if (sd>60 and prefund>0.30) else '是','否' if (sd>60 and prefund>0.30) else '通过'])
        pp_hit = ('全托管' in model) and (pp=='无')
        veto_rows.append([s['code'],s['name'],'CH-07④全托管且无定价权',model[:20],
                          '否' if pp_hit else '是','否' if pp_hit else '通过'])
    style_sheet(ws2, ['渠道编码','渠道名称','否决条件','核查值','是否触发','核查结论'],
                veto_rows, [11,20,24,22,10,10],
                'CH-07硬性否决条件逐项核查表（任一触发即否决）',
                notes=['核查值列为原始参数；是否触发=条件是否命中；核查结论为该单项结果。'])
    # Sheet3 决策与条件
    ws3 = wb.create_sheet('决策与附加条件')
    dec_rows = []
    for s in SCORES:
        cond = ''
        if s['decision']=='有条件批准':
            cond = '试点期≤90天；首季GMV上限$200,000；保证金≤$50,000；按周回传经营数据（CH-09）'
        elif s['decision']=='暂缓':
            cond = '补充尽调：本地实体可行性、WFS成本测算、类目审核周期（CH-08/CH-10）'
        elif s['decision']=='否决':
            cond = '否决原因：' + '；'.join(s['vetoes']) if s['vetoes'] else '总分<75未达批准线'
        dec_rows.append([s['code'],s['name'],s['total'],s['decision'],s['route'],cond])
    style_sheet(ws3, ['渠道编码','渠道名称','总分','审批决策','审批路由','附加条件/说明'],
                dec_rows, [11,20,8,12,24,60],
                '2026新渠道审批决策与附加条件一览',
                notes=['决策依据CH-08阈值；否决优先于评分；有条件批准约束见CH-09。'])
    # Sheet4 口径说明
    ws4 = wb.create_sheet('口径说明')
    style_sheet(ws4, ['项目','口径说明'],
        [['评分框架','五维各0-20分合计100分（CH-01）；类目匹配度按附件02类目层级、佣金竞争力按综合佣金率=佣金+支付手续费、履约可行性按履约模式、市场需求按TAM与CAGR、合规风险按资质项数（CH-02~06）'],
         ['否决优先','CH-07任一条件命中即否决，不再适用CH-08分档（Temu US为实例）'],
         ['决策阈值','≥75批准；60-74.9有条件批准；45-59.9暂缓；<45否决（CH-08）'],
         ['数据基准','尽调数据基准日2025-11-01；TAM/CAGR为附件04口径；佣金率为附件02综合口径'],
         ['既有渠道','附件05为2025Q3经营基准，仅作协同分析参照，不参与评分']],
        [16,100], '口径说明', notes=[])
    wb.save(f'{DEL}/2026新渠道合作审批申请表.xlsx')

build_rules(); build_candidates(); build_terms(); build_market(); build_existing(); build_deliverable()

# ============ derived.json ============
derived = {
 'scores': SCORES,
 'decision_counts': {d: sum(1 for s in SCORES if s['decision']==d) for d in ['批准','有条件批准','暂缓','否决']},
}
json.dump(derived, open(f'{TMP}/derived.json','w'), ensure_ascii=False, indent=1)
print('scores:')
for s in SCORES:
    print(s['code'], s['name'], s['s_cat'], s['s_comm'], s['s_ful'], s['s_mkt'], s['s_comp'], '=>', s['total'], s['decision'], s['route'], '| veto:', s['vetoes'])
print('counts:', derived['decision_counts'])
