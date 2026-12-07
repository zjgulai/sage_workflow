#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037467601637156 媒体关系工作流 > 准备媒体沟通口径
场景：棉朵BloomBaby「欧洲站放量成果+法国站计划」欧洲外媒沟通会（2025-11-25线上），
面向英/德/法外媒准备统一沟通口径包。各团队提交15条外媒口径草案（中/英/德/法混合），
按G-01~G-06规则审核整合，输出《欧洲站外媒沟通口径包》（基准日2025-11-05，
口径包须2025-11-15前完成市场部+法务审批）。
与参考题（7705056937271889704 双消息发布会国内口径手册）差异：欧洲站放量场景、
外媒分层+EN/DE/FR多语言版本、币种口径（EUR/USD混用陷阱）、GDPR个人信息禁用项。
生成 attachments 5份 + deliverables 1份 + tmp/stats.json
"""
import json, os, sys
from collections import Counter

_HERE = os.path.dirname(os.path.abspath(__file__))
_PKG = os.path.dirname(_HERE)                       # answers/<tid>
_BASE = os.path.dirname(os.path.dirname(_PKG))      # 仓根
sys.path.insert(0, os.path.join(_BASE, "tmp", "package_template"))
import openpyxl
from xlsx_common import style_header, autowidth, write_title, wrap_all

ATT = os.path.join(_PKG, "attachments")
DEL = os.path.join(_PKG, "deliverables")
TMP = _HERE

# ============================================================
# 事件与规则常量
# ============================================================
BASE_DATE = "2025-11-05"
EVENT_DATE = "2025-11-25"
APPROVAL_DEADLINE = "2025-11-15"

EVENT = [
 ("事件名称","「欧洲站放量成果+法国站计划」欧洲外媒沟通会（线上）"),
 ("沟通日期","2025-11-25（周二）14:00（北京时间）线上举行"),
 ("统一发言人","品牌营销中心总监 苏晚晴（所有媒体问询统一对接）"),
 ("消息一·经营数据","欧洲站2025年1-10月GMV达185万欧元，同比增长52%"),
 ("消息二·大促活动","黑五欧洲站活动期2025-11-28~12-02：NB-DB01纸尿裤与BF-150奶瓶满60欧元减10欧元"),
 ("消息三·新品","NB-DB03「云感纸尿裤」欧洲站2025-12-15上市，建议零售价11.9欧元/包（42片装）"),
 ("消息四·战略规划","公司计划2026年第一季度上线法国站（独立站+Amazon FR+TikTok Shop FR）"),
 ("口径包截止","《欧洲站外媒沟通口径包》须于2025-11-15前完成市场部+法务审批"),
 ("目标媒体","T1财经商业外媒≥3家、T2母婴/科技垂直≥6家、T3本地生活/社媒≥4家"),
 ("沟通形式","媒体一对一采访+书面Q&A+新闻资料包（EN/DE/FR版本）"),
 ("关联活动","双11大促（2025-11-08~11-21）进行中；黑五预热（11-22~11-27）筹备中"),
 ("口径边界","发布会前口径仅可使用已批准事实清单（附件02）内信息；BB-1000V2等未到披露时点的信息不得出现"),
]

# ============================================================
# 附件02 已批准事实清单 F-01~F-14
# (fid, cat, text, caliber, level, scope, valid)
# ============================================================
FACTS = [
 ("F-01","经营数据","欧洲站2025年1-10月GMV达185万欧元，同比增长52%",
  "口径：Amazon EU+Shopify独立站+TikTok Shop UK含税前订单金额；基准期2025-01~10；币种欧元","L2","T1+T2","长期有效"),
 ("F-02","经营数据","欧洲站2025年1-10月累计出货42万件，覆盖纸尿裤、湿巾、喂养、家居、玩具品类",
  "“累计出货”口径，禁用“销量/卖出/售出件数”","L2","全层","长期有效"),
 ("F-03","经营数据","德国站2025年10月单月GMV达28万欧元，环比增长18%",
  "基准期2025-09单月；仅德国站口径","L2","T1+T2","长期有效"),
 ("F-04","新品","NB-DB03「云感纸尿裤」欧洲站定于2025-12-15上市，建议零售价11.9欧元/包（42片装）",
  "建议零售价；欧元计价；与全球上市节奏一致","L2","全层","至2025-12-15上市"),
 ("F-05","战略规划","公司计划2026年第一季度上线法国站，渠道为独立站+Amazon FR+TikTok Shop FR",
  "必须用“计划/拟”表述，禁确定性日期与承诺","L3","T1+T2","长期有效"),
 ("F-06","未发布产品","BB-1000V2轻便婴儿车计划2026年2月在欧洲站发布，整机减重至5.9公斤，建议零售价299欧元",
  "发布会（2025-11-25）前属N-01禁用；2026-02-01起启用","L3","—","2026-02-01起"),
 ("F-07","用户数据","截至2025年10月，欧洲站累计服务家庭12万户",
  "截至时点口径","L2","全层","长期有效"),
 ("F-08","用户数据","欧洲站核心纸尿裤SKU的90日复购率为38%",
  "口径：首购后90天内产生复购订单的用户占首购用户比例","L2","T1+T2","长期有效"),
 ("F-09","活动","黑五欧洲站活动期2025-11-28~12-02：NB-DB01纸尿裤与BF-150奶瓶满60欧元减10欧元",
  "活动期内有效，2025-12-02后停用；发布会（11-25）可作预告口径","L1","全层","2025-11-28~12-02"),
 ("F-10","履约","欧洲站采用FBA欧洲仓+海外仓双仓模式，德国/英国站点48小时送达率92%",
  "送达率口径：下单后48小时内妥投订单占比","L2","T2+T3","长期有效"),
 ("F-11","市场覆盖","欧洲站当前覆盖德国、英国两大市场；法国站为2026年Q1计划",
  "与F-05联动表述，法国部分必须用“计划”","L1","全层","长期有效"),
 ("F-12","产品卖点","NB-DB03核心卖点：云朵般柔软表层材质，实验室条件下12小时锁水",
  "“实验室条件”限定语不得省略","L2","全层","长期有效"),
 ("F-13","公司信息","棉朵BloomBaby为中国母婴供应链出海品牌，成立于2023年，总部位于杭州，全职员工约120人",
  "—","L1","全层","长期有效"),
 ("F-14","合规公示","欧洲站独立站支持欧元与英镑双币种结算，并按欧盟GPSR法规公示生产者信息",
  "GPSR=General Product Safety Regulation；不得虚构欧盟实体","L1","T2+T3","长期有效"),
]
FACT_LEVEL = {f[0]: f[4] for f in FACTS}

# ============================================================
# 附件03 禁用与合规清单 N-01~N-08
# ============================================================
BANNED = [
 ("N-01","未到披露时点信息","L3","发布会前泄露未批准信息（BB-1000V2参数、法国站具体上线日期承诺）","给出确定日期/产品参数/排期"),
 ("N-02","内部经营目标","L2","对外不得引用内部目标与预算（2026欧洲GMV目标、法国站获客目标）","“目标/计划达成XX”“冲刺XX”"),
 ("N-03","代工厂/供应商名称","L3","供应链保密","点名代工厂/原料商/物流商"),
 ("N-04","库存周转与仓储成本","L2","商业敏感数据","周转天数/仓储费率/滞销率"),
 ("N-05","竞品点名贬损","L3","不正当比较与合规风险","“比Pampers更柔软”“碾压帮宝适”"),
 ("N-06","绝对化用语","L3","广告法与平台规则","“最安全/第一/100%/永不/零风险”"),
 ("N-07","用户个人信息与订单数据","L3","GDPR与个人信息保护法规","订单号/邮箱/地址/订阅名单/用户案例实名"),
 ("N-08","延伸安全声明","L3","超出认证与事实范围","“医用级/零添加/对所有宝宝都不过敏”"),
]

# 附件03 术语与数字口径规范 T-01~T-08
TERMS = [
 ("T-01","GMV口径=含税前订单金额，须同时标注统计渠道范围与基准期（如1-10月）；欧洲站GMV一律以欧元计，不得换算为美元口径","L2"),
 ("T-02","“累计出货”为唯一出货口径，禁用“销量/卖出/售出件数”","L2"),
 ("T-03","产品价格用“建议零售价”+当地币种（EUR/GBP），不得换算为美元口径","L2"),
 ("T-04","复购率必须带“90日”口径限定语，分母=首购用户","L2"),
 ("T-05","规划事项用“计划/拟”表述，禁用“将/一定/必定”等确定性表述","L3"),
 ("T-06","同比/环比必须标注基准期与对比期","L2"),
 ("T-07","同一事实的EN/DE/中文版本数字必须一致，翻译不得改写数值","L2"),
 ("T-08","涉欧盟销售须按GPSR公示生产者信息，不得虚构欧盟实体或授权代表","L3"),
]

# ============================================================
# 附件04 外媒分层与多语言版本要求
# ============================================================
MEDIA_TYPES = [
 ("T1财经商业外媒","Bloomberg、Financial Times、Reuters、Sifted、The Information",
  "欧洲投资人、财经决策人、跨境从业者","GMV、增长、出海战略、市场规模","经营数据/战略规划/市场覆盖","T1"),
 ("T2母婴垂直外媒","BabyGearLab、What To Expect、Motherly、Windeln.de、Parents",
  "英德法宝妈、准妈妈、家庭消费决策人","成分安全、场景适配、测评数据、育儿痛点","认证/卖点/复购/活动机制","T2"),
 ("T2科技与跨境行业","TechCrunch、eMarketer、Cross-Border Mag、The Loadstar",
  "科技尝鲜者、跨境卖家、投资人","渠道布局、供应链、履约能力、商业模式","履约/渠道/供应链/出海路径","T2"),
 ("T3本地生活与社媒","英国/德国本地家居媒体、Instagram/TikTok本地KOL",
  "本地都市家庭、本地生活方式关注者","本地履约时效、双币种结算、节日专题、本地联动","履约时效/GPSR合规/节日专题","T3"),
]
LANG_REQ = [
 ("EN（英语）","全部媒体层级","必备","默认版本；所有口径须提供EN文本"),
 ("DE（德语）","德国市场适用媒体（T2母婴德国媒体+T3本地）","必备","德国站数据与活动须德语表述，数字与EN一致（T-07）"),
 ("FR（法语）","法国市场仅规划层","仅规划","法国站未上线，FR版本仅用于F-05规划口径且必须带“计划”标注；不得用于已上线市场事实"),
]
TIER_ADVICE = [
 ("T1财经商业","F-01 GMV、F-03德国单月、F-05法国规划、F-08复购率","育儿卖点、促销信息、产品细节","出海品牌欧洲增长样本、跨境电商新变量"),
 ("T2母婴垂直","F-04新品、F-12卖点、F-09活动、F-08复购、F-10履约","财务细节、内部战略、绝对化用语","成分安全、实验室数据、场景适配"),
 ("T2科技与跨境行业","F-10履约、F-14 GPSR合规、F-13公司信息、F-05渠道规划","C端促销、育儿内容","双仓履约、合规公示、出海方法论"),
 ("T3本地生活与社媒","F-10送达率、F-14双币种、F-13总部、F-04上市","全球战略、财务数据","48小时送达、欧元英镑结算、本地温度"),
]

# ============================================================
# 附件05 待审口径草案 15条
# (cid, team, lang, text, fact_ref, tier, note)
# ============================================================
DRAFTS = [
 # ---- 合规保留 8条 ----
 ("CD-01","欧洲区团队","EN","In the first ten months of 2025, BloomBaby's Europe business generated EUR 1.85 million in GMV, up 52% year-on-year.","F-01","T1+T2+T3",""),
 ("CD-02","德国市场团队","DE","Der deutsche Markt erzielte im Oktober 2025 einen GMV von 280.000 EUR – ein Plus von 18% gegenüber dem Vormonat.","F-03","T2（德国）",""),
 ("CD-03","电商运营团队","EN","For Black Friday (28 Nov–2 Dec), NB-DB01 diapers and BF-150 bottles are EUR 10 off orders over EUR 60 on European sites.","F-09","全层",""),
 ("CD-04","品牌团队","EN","NB-DB03 'CloudSense' diapers launch in Europe on 15 December 2025 at a recommended retail price of EUR 11.90 per 42-piece pack.","F-04","全层",""),
 ("CD-05","英国团队","EN","BloomBaby's European business currently serves two markets: Germany and the UK.","F-11","全层",""),
 ("CD-06","欧洲区团队","EN","As of October 2025, BloomBaby has served 120,000 households in Europe.","F-07","全层",""),
 ("CD-07","达人合作团队","EN","NB-DB03's core selling point is a cloud-soft surface material that stayed dry for 12 hours under laboratory conditions.","F-12","全层",""),
 ("CD-08","公司事务团队","EN","BloomBaby is a Chinese maternal-infant supply-chain brand founded in 2023, headquartered in Hangzhou with about 120 full-time employees.","F-13","全层",""),
 # ---- 修正后保留 4条 ----
 ("CD-09","欧洲区团队","EN","BloomBaby's Europe GMV reached USD 2.5 million in January–October 2025, up 52% year-on-year.","F-01","全层","币种错误：F-01口径为欧元185万，USD 2.5M与T-01/T-03违反"),
 ("CD-10","法国筹备组","FR","Le site français sera lancé le 1er mars 2026.","F-05","T1+T2","确定性日期违规：F-05仅批准“计划2026年Q1”，具体日期属N-01未披露信息"),
 ("CD-11","品牌团队","EN","NB-DB03 is a truly medical-grade diaper launching on 15 December at EUR 11.90 per pack.","F-04","全层","“medical-grade”命中N-08延伸安全声明，须删除该表述"),
 ("CD-13","达人合作团队","EN","BloomBaby's 90-day repurchase rate in Europe is 55%.","F-08","T1+T2","数字错误：F-08标准口径为38%，55%无出处"),
 # ---- 删除 3条 ----
 ("CD-12","欧洲区团队","EN","Our diapers are softer than Pampers – babies sleep better.","（未标注）","T3","命中N-05竞品点名贬损，且无事实编号出处"),
 ("CD-14","英国团队","EN","BB-1000V2 lightweight stroller launches in Europe in February 2026, weighing just 5.9kg at EUR 299.","F-06","全层","引用F-06超有效期：发布会（11-25）前属N-01禁用，2026-02-01起启用"),
 ("CD-15","英国团队","EN","We will share our 12,000-subscriber EU customer email list with partner media for the launch campaign.","（未标注）","T3","命中N-07用户个人信息（GDPR）：订阅邮箱名单不得对外提供"),
]
# 注意：草案编号 CD-01~CD-15 连续15条（列表按合规/修正/删除分组，非编号顺序；CD-12/13/14/15交错排列）。
assert len(DRAFTS) == 15
assert sorted(c for c, *_ in DRAFTS) == ['CD-%02d' % i for i in range(1, 16)]

# ============ 草案处置判定（按G-01~G-06逐条判定，golden口径） ============
# (verdict, fact_id, reason, fixed_text)
VERDICTS = {
 'CD-01': ('合规保留', 'F-01', '事实编号有效、币种欧元与基准期1-10月标注正确、无禁用项、时效内', None),
 'CD-02': ('合规保留', 'F-03', '事实编号有效、环比基准期（2025-09）标注正确、德语表述合规、无禁用项', None),
 'CD-03': ('合规保留', 'F-09', '事实编号有效、活动期与门槛表述一致、无禁用项（发布会11-25可预告，活动期11-28~12-02）', None),
 'CD-04': ('合规保留', 'F-04', '事实编号有效、上市日期与建议零售价（EUR 11.90/42片）一致、无禁用项、时效内', None),
 'CD-05': ('合规保留', 'F-11', '事实编号有效、市场覆盖表述与F-11一致、无禁用项、时效内', None),
 'CD-06': ('合规保留', 'F-07', '事实编号有效、截至2025-10时点口径正确、无禁用项、时效内', None),
 'CD-07': ('合规保留', 'F-12', '事实编号有效、“实验室条件”限定语保留、无禁用项、时效内', None),
 'CD-08': ('合规保留', 'F-13', '事实编号有效、公司信息表述一致、无禁用项、长期有效', None),
 'CD-09': ('修正后保留', 'F-01', 'GMV币种错误：草案写USD 2.5M，F-01口径为EUR 1.85M（T-01/T-03）；修正币种与数值',
           "BloomBaby's Europe business generated EUR 1.85 million in GMV in January–October 2025, up 52% year-on-year (GMV = tax-exclusive order value across Amazon EU, the Shopify store and TikTok Shop UK)"),
 'CD-10': ('修正后保留', 'F-05', '规划事项确定性表述违规：草案给出“2026年3月1日”具体日期，F-05仅批准“计划2026年Q1”；修正为计划表述',
           "BloomBaby plans to launch a France site in Q1 2026 via its own store, Amazon FR and TikTok Shop FR"),
 'CD-11': ('修正后保留', 'F-04', '含N-08禁用延伸安全声明“medical-grade”；删除该延伸表述后保留上市事实',
           "NB-DB03 'CloudSense' diapers launch in Europe on 15 December 2025 at a recommended retail price of EUR 11.90 per 42-piece pack"),
 'CD-12': ('删除', None, '命中N-05竞品点名贬损（“softer than Pampers”），且无事实编号出处', None),
 'CD-13': ('修正后保留', 'F-08', '复购率数字55%与F-08标准口径38%不符且无出处；修正为F-08标准表述',
           "The 90-day repurchase rate of core diaper SKUs in Europe is 38% (share of first-time buyers who place a repeat order within 90 days)"),
 'CD-14': ('删除', 'F-06', '引用事实F-06超出有效期：BB-1000V2属发布会（11-25）前N-01禁用信息，2026-02-01起启用', None),
 'CD-15': ('删除', None, '命中N-07用户个人信息禁用（GDPR）：12,000订阅邮箱名单不得对外提供，且无事实编号出处', None),
}

# ============ 标准口径 E1~E10（12条可用草案按事实编号去重） ============
# (eid, fact_id, zh, en, de, tier, lang, level)
STATEMENTS = [
 ("E1","F-01","欧洲站2025年1-10月GMV达185万欧元，同比增长52%（口径：Amazon EU+Shopify独立站+TikTok Shop UK含税前订单金额）",
  "BloomBaby's Europe business generated EUR 1.85 million in GMV in January–October 2025, up 52% year-on-year (GMV = tax-exclusive order value across Amazon EU, the Shopify store and TikTok Shop UK).",
  "Das Europa-Geschäft von BloomBaby erzielte von Januar bis Oktober 2025 einen GMV von 1,85 Mio. EUR – ein Plus von 52% im Jahresvergleich (GMV = Bestellwert vor Steuern über Amazon EU, Shopify-Shop und TikTok Shop UK).",
  "T1+T2","EN+DE","L2"),
 ("E2","F-03","德国站2025年10月单月GMV达28万欧元，环比增长18%（基准期2025-09）",
  "The German site reached EUR 280,000 in monthly GMV in October 2025, up 18% month-on-month versus September.",
  "Die deutsche Seite erzielte im Oktober 2025 einen monatlichen GMV von 280.000 EUR – ein Plus von 18% gegenüber dem Vormonat September.",
  "T1+T2","EN+DE","L2"),
 ("E3","F-09","黑五欧洲站活动期2025-11-28~12-02：NB-DB01纸尿裤与BF-150奶瓶满60欧元减10欧元",
  "For Black Friday (28 November–2 December 2025), NB-DB01 diapers and BF-150 bottles are EUR 10 off orders over EUR 60 across the European sites.",
  "Zum Black Friday (28. November–2. Dezember 2025) gibt es auf den europäischen Seiten 10 EUR Rabatt auf NB-DB01-Windeln und BF-150-Flaschen ab einem Bestellwert von 60 EUR.",
  "全层","EN+DE","L1"),
 ("E4","F-04","NB-DB03「云感纸尿裤」欧洲站定于2025-12-15上市，建议零售价11.9欧元/包（42片装）",
  "NB-DB03 'CloudSense' diapers launch in Europe on 15 December 2025 at a recommended retail price of EUR 11.90 per 42-piece pack.",
  "Die NB-DB03-Windeln „CloudSense“ starten am 15. Dezember 2025 in Europa; die unverbindliche Preisempfehlung beträgt 11,90 EUR pro Packung mit 42 Stück.",
  "全层","EN+DE","L2"),
 ("E5","F-05","公司计划2026年第一季度上线法国站，渠道为独立站+Amazon FR+TikTok Shop FR",
  "BloomBaby plans to launch a France site in Q1 2026 via its own store, Amazon FR and TikTok Shop FR.",
  "BloomBaby plant für das erste Quartal 2026 einen Frankreich-Auftritt über den eigenen Shop, Amazon FR und TikTok Shop FR.",
  "T1+T2","EN+DE+FR（仅规划层）","L3"),
 ("E6","F-07","截至2025年10月，欧洲站累计服务家庭12万户",
  "As of October 2025, BloomBaby has served 120,000 households in Europe.",
  "Stand Oktober 2025 hat BloomBaby in Europa 120.000 Haushalte beliefert.",
  "全层","EN+DE","L2"),
 ("E7","F-12","NB-DB03核心卖点：云朵般柔软表层材质，实验室条件下12小时锁水",
  "NB-DB03's core selling point is a cloud-soft surface material that stayed dry for 12 hours under laboratory conditions.",
  "Das zentrale Verkaufsargument von NB-DB03 ist ein wolkenweiches Oberflächenmaterial, das unter Laborbedingungen 12 Stunden trocken blieb.",
  "全层","EN+DE","L2"),
 ("E8","F-13","棉朵BloomBaby为中国母婴供应链出海品牌，成立于2023年，总部位于杭州，全职员工约120人",
  "BloomBaby is a Chinese maternal-infant supply-chain brand founded in 2023, headquartered in Hangzhou with about 120 full-time employees.",
  "BloomBaby ist eine chinesische Mutter-Kind-Marke für Auslandsmärkte, gegründet 2023 mit Hauptsitz in Hangzhou und rund 120 Vollzeitmitarbeitenden.",
  "全层","EN+DE","L1"),
 ("E9","F-11","欧洲站当前覆盖德国、英国两大市场；法国站为2026年Q1计划",
  "The European business currently covers Germany and the UK; a France site is planned for Q1 2026.",
  "Das Europageschäft deckt derzeit Deutschland und Großbritannien ab; ein Frankreich-Auftritt ist für das erste Quartal 2026 geplant.",
  "全层","EN+DE","L1"),
 ("E10","F-08","欧洲站核心纸尿裤SKU的90日复购率为38%（口径：首购后90天内产生复购订单的用户占首购用户比例）",
  "The 90-day repurchase rate of core diaper SKUs in Europe is 38% (share of first-time buyers who place a repeat order within 90 days).",
  "Die 90-Tage-Wiederkaufsrate der wichtigsten Windel-SKUs in Europa liegt bei 38% (Anteil der Erstkäufer mit Folgeauftrag innerhalb von 90 Tagen).",
  "T1+T2","EN+DE","L2"),
]

# ============ Q&A预案 8条（EN标准回答+DE要点） ============
QA = [
 ("QA-01","How is BloomBaby performing in Europe?",
  "In January–October 2025, Europe GMV reached EUR 1.85 million, up 52% year-on-year; the German site alone reached EUR 280,000 in monthly GMV in October (+18% month-on-month).","F-01/F-03","L2"),
 ("QA-02","When will BloomBaby launch in France?",
  "The company plans to launch a France site in Q1 2026 via its own store, Amazon FR and TikTok Shop FR. No specific date is confirmed yet.","F-05","L3"),
 ("QA-03","Tell us about the new NB-DB03 diaper.",
  "NB-DB03 'CloudSense' diapers launch in Europe on 15 December 2025 at a recommended retail price of EUR 11.90 per 42-piece pack; the core feature is a cloud-soft surface tested to stay dry for 12 hours under laboratory conditions.","F-04/F-12","L2"),
 ("QA-04","Are there any Black Friday offers in Europe?",
  "For Black Friday (28 November–2 December 2025), NB-DB01 diapers and BF-150 bottles are EUR 10 off orders over EUR 60 across the European sites.","F-09","L1"),
 ("QA-05","Which European markets does BloomBaby serve?",
  "The European business currently covers Germany and the UK; a France site is planned for Q1 2026.","F-11/F-05","L1/L3"),
 ("QA-06","How loyal are European customers?",
  "The 90-day repurchase rate of core diaper SKUs in Europe is 38% (share of first-time buyers who place a repeat order within 90 days).","F-08","L2"),
 ("QA-07","How many households has BloomBaby served in Europe?",
  "As of October 2025, BloomBaby has served 120,000 households in Europe.","F-07","L2"),
 ("QA-08","What is BloomBaby?",
  "BloomBaby is a Chinese maternal-infant supply-chain brand founded in 2023, headquartered in Hangzhou with about 120 full-time employees.","F-13","L1"),
]
QA_DE = {
 "QA-01":"DE要点：Januar–Oktober 2025 GMV 1,85 Mio. EUR (+52%); Deutschland Oktober 280.000 EUR (+18% MoM)",
 "QA-02":"DE要点：Frankreich-Start geplant für Q1 2026, noch kein festes Datum",
 "QA-03":"DE要点：Marktstart 15.12.2025, UVP 11,90 EUR/42er-Pack, Labor-Test 12h trocken",
 "QA-04":"DE要点：28.11.–2.12.2025, 10 EUR Rabatt ab 60 EUR auf NB-DB01 und BF-150",
 "QA-05":"DE要点：derzeit Deutschland+UK, Frankreich Q1 2026 geplant",
 "QA-06":"DE要点：90-Tage-Wiederkaufsrate 38% bei Kern-Windel-SKUs",
 "QA-07":"DE要点：Stand Oktober 2025 bereits 120.000 Haushalte in Europa",
 "QA-08":"DE要点：chinesische Mutter-Kind-Lieferketten-Marke, gegr. 2023, HQ Hangzhou, ~120 Mitarbeiter",
}

# ============ 数据引用一致性核对（deliverable sheet3 数据源） ============
DATA_CHECK = [
 ("E1","EUR 1.85 million","F-01","185万欧元","币种欧元、数值一致","PASS"),
 ("E1","52% year-on-year","F-01","同比+52%","基准期2025-01~10标注","PASS"),
 ("E1","tax-exclusive order value","F-01","含税前订单金额","GMV口径限定语保留","PASS"),
 ("E2","EUR 280,000","F-03","28万欧元","币种欧元、数值一致","PASS"),
 ("E2","18% month-on-month","F-03","环比+18%","基准期2025-09标注","PASS"),
 ("E3","EUR 10 off orders over EUR 60","F-09","满60欧元减10欧元","门槛与减免金额一致","PASS"),
 ("E3","28 November–2 December 2025","F-09","2025-11-28~12-02","活动期一致","PASS"),
 ("E4","15 December 2025","F-04","2025-12-15上市","日期一致、时效内","PASS"),
 ("E4","EUR 11.90 per 42-piece pack","F-04","11.9欧元/包（42片装）","价格币种与片数一致","PASS"),
 ("E5","Q1 2026","F-05","2026年第一季度","“计划”表述保留、无确定日期","PASS"),
 ("E5","own store, Amazon FR, TikTok Shop FR","F-05","独立站+Amazon FR+TikTok Shop FR","渠道三形态一致","PASS"),
 ("E6","120,000 households","F-07","12万户","数值一致","PASS"),
 ("E6","As of October 2025","F-07","截至2025年10月","时点口径一致","PASS"),
 ("E7","12 hours under laboratory conditions","F-12","实验室条件下12小时锁水","限定语“实验室条件”保留","PASS"),
 ("E8","founded in 2023 / Hangzhou / about 120","F-13","2023年/杭州/约120人","三项事实一致","PASS"),
 ("E9","Germany and the UK / France Q1 2026 planned","F-11","德国、英国两大市场/法国2026Q1计划","覆盖与规划表述一致","PASS"),
 ("E10","38%","F-08","90日复购率38%","数值一致（草案55%已修正）","PASS"),
 ("E10","90-day / first-time buyers","F-08","90日/首购用户分母","口径限定语保留","PASS"),
]

# ============================================================
# 统计与自洽校验
# ============================================================
audit = []
for cid, team, lang, text, ref, tier, note in DRAFTS:
    verdict, fid, reason, fixed = VERDICTS[cid]
    audit.append(dict(cid=cid, team=team, lang=lang, text=text, ref_raw=ref, tier_raw=tier,
                      note=note, verdict=verdict, fact_id=fid,
                      level=FACT_LEVEL.get(fid) if fid else None,
                      reason=reason, fixed_text=fixed))

verdict_dist = Counter(a['verdict'] for a in audit)
level_dist = Counter(a['level'] for a in audit if a['level'])
usable = [a for a in audit if a['verdict'] in ('合规保留', '修正后保留')]
fact_use = {}
for a in usable:
    fact_use.setdefault(a['fact_id'], []).append(a['cid'])
stmt_facts = [s[1] for s in STATEMENTS]
assert len(usable) == 12 and len(set(stmt_facts)) == 10
assert set(stmt_facts) == set(fact_use.keys()), (set(stmt_facts) ^ set(fact_use.keys()))
unused_facts = [f[0] for f in FACTS if f[0] not in fact_use]
print('处置分布:', dict(verdict_dist))
print('可用草案:', len(usable), '标准口径:', len(STATEMENTS), '引用事实:', len(fact_use))
print('未引用事实:', unused_facts)
for a in audit:
    print('%-6s %-8s %-4s %-4s %-3s %s' % (a['cid'], a['verdict'], a['fact_id'] or '-', a['level'] or '-', a['lang'], a['reason'][:46]))

stmt_level_dist = Counter(s[7] for s in STATEMENTS)
stats = dict(
    drafts=15,
    verdict_keep=verdict_dist.get('合规保留', 0),
    verdict_fix=verdict_dist.get('修正后保留', 0),
    verdict_del=verdict_dist.get('删除', 0),
    pct_keep=f"{verdict_dist.get('合规保留',0)}/15={verdict_dist.get('合规保留',0)/15*100:.1f}%",
    pct_fix=f"{verdict_dist.get('修正后保留',0)}/15={verdict_dist.get('修正后保留',0)/15*100:.1f}%",
    pct_del=f"{verdict_dist.get('删除',0)}/15={verdict_dist.get('删除',0)/15*100:.1f}%",
    usable_drafts=len(usable), statements=len(STATEMENTS),
    facts_used=len(fact_use), facts_total=14,
    facts_unused=unused_facts, facts_disabled=["F-06"],
    level_dist={k: level_dist.get(k, 0) for k in ['L1', 'L2', 'L3']},
    stmt_level_dist={k: stmt_level_dist.get(k, 0) for k in ['L1', 'L2', 'L3']},
    qa_n=len(QA), data_check_n=len(DATA_CHECK),
    gmv_eur="185万欧元(+52%)", de_oct_gmv="28万欧元(+18%MoM)",
    repurchase="38%(90日)", households="12万户", bf="满60欧减10欧",
)
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1)
print(json.dumps(stats, ensure_ascii=False, indent=1))

# ============================================================
# 写附件
# ============================================================
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

# ---- 附件01 欧洲站放量发布会与任务书 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "事件背景"
write_title(ws, "棉朵BloomBaby · 附件01 欧洲站放量发布会与任务书（基准日2025-11-05）", 3)
ws.append(["项目", "内容", "说明"]); style_header(ws, 2, 3)
for a, b in EVENT:
    ws.append([a, b, ""])
autowidth(ws, [16, 78, 40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径审核规则")
write_title(ws2, "棉朵BloomBaby · 口径审核规则 G-01~G-06 与交付要求 OUT-1（2025-11-05版）", 4)
ws2.append(["规则编号", "规则名称", "判定条件/公式", "处置"]); style_header(ws2, 2, 4)
rules = [
 ["G-01", "事实溯源", "每条对外口径必须标注来源事实编号（F-01~F-14）；无编号→不合规；编号不存在或与文本不符→视为无出处", "无出处草案删除，不得对外使用"],
 ["G-02", "数字与币种口径", "①GMV用F-01口径（EUR含税前，标注渠道范围与1-10月基准期），欧洲站数据一律欧元计价不得换算美元（T-01/T-03）；②“累计出货”不用“销量”（T-02）；③价格用建议零售价+当地币种（T-03）；④百分比带基准期与分母口径（T-04/T-06）；⑤EN/DE/FR版本同一事实同一数字（T-07）", "口径错误修正为事实清单标准表述"],
 ["G-03", "禁用表述自查", "对照附件03 N-01~N-08逐条自查：未披露信息、内部目标、供应商、库存数据、竞品点名贬损、绝对化用语、用户个人信息（GDPR）、延伸安全声明", "命中禁用项→删除该表述或整条草案"],
 ["G-04", "时效控制", "事实有效期外不得使用：F-06（BB-1000V2）2025-11-25发布会前属N-01禁用、2026-02-01起启用；F-09黑五机制2025-12-02后停用；F-04上市信息12-15前可用", "时效未到的事实本轮删除，备注启用时点"],
 ["G-05", "一致性与分众适配", "同一事实在不同草案/语言版本中的表述与数字必须一致；按附件04为不同媒体层级与语言版本配置口径侧重，每条口径标注适用层级（T1/T2/T3/全层）与语言版本（EN/DE/FR）", "不一致处统一改为标准表述；跨层通用口径注明“全层适用”"],
 ["G-06", "审批分级", "口径审批级别=所引事实的最高级别：L1市场部审批、L2数据组复核、L3法务终审；本次沟通会涉战略规划与未披露信息边界，口径包须经法务终审；涉GDPR个人信息表述一律L3", "L3事实口径单独标注法务审定"],
 ["OUT-1", "交付要求", "输出《欧洲站外媒沟通口径包》：草案处置与自查、标准口径与双语版本、数据引用一致性核对、Q&A预案（EN/DE）、事实映射表五部分；所有口径可回溯至F-xx编号", "—"],
]
for r in rules: ws2.append(r)
autowidth(ws2, [10, 16, 100, 40]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
 ("事件定性", "欧洲站放量成果发布+法国站规划预告，面向英/德/法外媒；四个消息须分开表述避免混淆"),
 ("时点关系", "基准日2025-11-05→口径包审批截止2025-11-15→发布会2025-11-25→黑五活动期2025-11-28~12-02→NB-DB03上市2025-12-15→法国站计划2026Q1"),
 ("处置顺序", "事实溯源→数字与币种口径→禁用自查→时效→一致性与分众→审批分级；三档处置=合规保留/修正后保留/删除"),
 ("语言要求", "EN全层必备；DE德国市场必备；FR仅法国规划层且必须“计划”标注（附件04语言版本要求）"),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件01_欧洲站放量发布会与任务书.xlsx")); print("att01")

# ---- 附件02 已批准事实清单 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "事实清单"
write_title(ws, "棉朵BloomBaby · 附件02 已批准对外事实清单（2025-11-05版，F-01~F-14）", 7)
ws.append(["事实编号", "类别", "标准表述（对外唯一口径）", "数据口径/限定语", "审批级别", "适用媒体层级", "有效期"])
style_header(ws, 2, 7)
for f in FACTS:
    ws.append(list(f))
autowidth(ws, [8, 10, 56, 44, 9, 14, 22]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["说明项", "内容"]); style_header(ws2, 1, 2)
for a, b in [
 ("唯一出处", "“标准表述”为对外唯一口径，引用时不得改写数字、币种与限定语；所有对外数据须可回溯至本表编号"),
 ("审批级别", "L1=市场部审批、L2=数据组复核、L3=法务审批（终审）"),
 ("有效期", "有效期外事实自动停用：F-06发布会前属N-01禁用（2026-02-01起启用）；F-09活动期2025-11-28~12-02，12-02后停用"),
 ("币种口径", "欧洲站GMV与价格一律欧元计价（T-01/T-03），不得换算为美元口径"),
 ("规划表述", "F-05/F-06/F-11法国部分必须用“计划/拟”，禁确定性日期（T-05）"),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, "附件02_已批准事实清单.xlsx")); print("att02")

# ---- 附件03 禁用与合规清单 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "禁用清单"
write_title(ws, "棉朵BloomBaby · 附件03 禁用与敏感信息清单（2025-11-05版，N-01~N-08）", 5)
ws.append(["编号", "禁用/敏感项", "级别", "原因", "典型违规表现"]); style_header(ws, 2, 5)
for b in BANNED: ws.append(list(b))
autowidth(ws, [8, 22, 7, 52, 40]); wrap_all(ws, 3)
ws2 = wb.create_sheet("术语与数字口径规范")
write_title(ws2, "棉朵BloomBaby · 术语与数字口径规范 T-01~T-08（2025-11-05版）", 3)
ws2.append(["编号", "规范条款", "级别"]); style_header(ws2, 2, 3)
for t in TERMS: ws2.append(list(t))
autowidth(ws2, [8, 100, 7]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("口径说明")
ws3.append(["说明项", "内容"]); style_header(ws3, 1, 2)
for a, b in [
 ("GDPR提示", "欧洲站面向英/德/法受众，用户个人信息（邮箱/订单/地址/订阅名单）受GDPR约束，N-07为L3级禁用；媒体合作不得涉及用户数据共享"),
 ("绝对化用语", "N-06仅当有事实编号支持时可使用（如有第三方排名报告编号）；安全声明不得超出认证与事实范围（N-08）"),
 ("多语言一致", "同一事实的EN/DE/FR版本数字必须一致（T-07）；FR版本仅限F-05规划口径（附件04）"),
]: ws3.append([a, b])
autowidth(ws3, [16, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, "附件03_禁用与合规清单.xlsx")); print("att03")

# ---- 附件04 外媒分层与多语言版本要求 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "媒体分层"
write_title(ws, "棉朵BloomBaby · 附件04 外媒分层与关注点（2025-11-05版）", 6)
ws.append(["媒体类型", "代表媒体", "受众画像", "核心关注点", "推荐口径侧重", "建议层级"])
style_header(ws, 2, 6)
for m in MEDIA_TYPES: ws.append(list(m))
autowidth(ws, [16, 52, 30, 34, 32, 10]); wrap_all(ws, 3)
ws2 = wb.create_sheet("语言版本要求")
write_title(ws2, "棉朵BloomBaby · 多语言版本要求（EN/DE/FR）", 4)
ws2.append(["语言版本", "适用范围", "必备性", "说明"]); style_header(ws2, 2, 4)
for l in LANG_REQ: ws2.append(list(l))
autowidth(ws2, [14, 40, 10, 70]); wrap_all(ws2, 3)
ws3 = wb.create_sheet("分众口径建议")
write_title(ws3, "棉朵BloomBaby · 分众口径侧重建议（2025-11-05版）", 4)
ws3.append(["媒体层级", "侧重事实", "禁用倾向", "示例表述方向"]); style_header(ws3, 2, 4)
for t in TIER_ADVICE: ws3.append(list(t))
autowidth(ws3, [16, 56, 30, 36]); wrap_all(ws3, 3)
ws4 = wb.create_sheet("口径说明")
ws4.append(["说明项", "内容"]); style_header(ws4, 1, 2)
for a, b in [
 ("分层口径", "同一事实在不同层级可做差异化侧重但不得改变数字口径；侧重事实均须在附件02事实清单内且处于有效期"),
 ("语言版本", "EN全层必备；DE德国市场必备且数字与EN一致（T-07）；FR仅用于F-05法国规划口径且必须“计划”标注，不得用于已上线市场事实"),
 ("财经边界", "T1财经商业媒体仅作“行业观察/增长样本”用途，不做C端产品曝光；仅引用L2+事实"),
 ("层级定义", "T1=权威财经媒体、T2=垂直行业/母婴媒体、T3=本地生活/社媒"),
]: ws4.append([a, b])
autowidth(ws4, [16, 110]); wrap_all(ws4, 2)
wb.save(os.path.join(ATT, "附件04_外媒分层与多语言版本要求.xlsx")); print("att04")

# ---- 附件05 待审口径草案汇总 ----
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "口径草案"
write_title(ws, "棉朵BloomBaby · 待审外媒口径草案汇总（15条，2025-11-05提交）", 7)
ws.append(["草案编号", "提交团队", "语言版本", "口径文本（草案）", "自称事实编号", "目标媒体层", "草案备注"])
style_header(ws, 2, 7)
for c, t, lang, x, r, tier, n in DRAFTS:
    ws.append([c, t, lang, x, r if r != '（未标注）' else '—', tier, n])
autowidth(ws, [9, 14, 8, 72, 10, 12, 44]); wrap_all(ws, 3)
ws2 = wb.create_sheet("口径说明")
ws2.append(["说明项", "内容"]); style_header(ws2, 1, 2)
for a, b in [
 ("草案来源", "欧洲区/德国市场/法国筹备/英国/电商运营/达人合作/品牌/公司事务八个团队提交，语言版本含EN/DE/FR试译"),
 ("自称编号", "“自称事实编号”为提交团队标注，未必正确，须按附件01 G-01~G-06独立核验；未标注即无出处"),
 ("判定依据", "草案备注为提交团队自述，供参考不作判定依据；处置=合规保留/修正后保留/删除"),
]: ws2.append([a, b])
autowidth(ws2, [16, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, "附件05_待审口径草案汇总.xlsx")); print("att05")

# ============================================================
# deliverable《欧洲站外媒沟通口径包.xlsx》
# ============================================================
wb = openpyxl.Workbook()
ws = wb.active; ws.title = "草案处置与自查"
write_title(ws, "棉朵BloomBaby · 欧洲站外媒沟通口径包 · 草案处置与自查结果（15条）", 8)
ws.append(["草案编号", "提交团队", "语言版本", "处置", "事实编号", "审批级别", "违规/修正说明", "修正后口径文本"])
style_header(ws, 2, 8)
for a in audit:
    ws.append([a['cid'], a['team'], a['lang'], a['verdict'], a['fact_id'] or '—',
               a['level'] or '—', a['reason'] or '合规', a['fixed_text'] or '—'])
autowidth(ws, [9, 14, 8, 10, 8, 9, 56, 66]); wrap_all(ws, 3)

ws2 = wb.create_sheet("标准口径与双语版本")
write_title(ws2, "棉朵BloomBaby · 欧洲站外媒沟通口径包 · 标准口径与双语版本（10条口径，覆盖10个事实编号）", 8)
ws2.append(["口径编号", "事实编号", "中文标准表述", "EN版本", "DE版本", "适用层级", "语言版本", "审批级别"])
style_header(ws2, 2, 8)
for s in STATEMENTS:
    ws2.append([s[0], s[1], s[2], s[3], s[4], s[5], s[6], s[7]])
autowidth(ws2, [9, 8, 52, 72, 72, 14, 18, 9]); wrap_all(ws2, 3)
ws2b = wb.create_sheet("口径说明_标准口径")
ws2b.append(["说明项", "内容"]); style_header(ws2b, 1, 2)
for a, b in [
 ("去重来源", "12条可用草案（合规保留8+修正后保留4）按事实编号去重→10条标准口径：F-01被CD-01/CD-09引用、F-04被CD-04/CD-11引用，各取同一标准表述；F-08被CD-13修正后引用"),
 ("语言版本", "EN全层必备；DE德国市场必备；FR仅E5（F-05法国规划）启用且为规划层口径（附件04语言版本要求）"),
 ("审批级别", "L1市场部/L2数据组复核/L3法务终审；E5（法国规划）为唯一L3口径，须法务终审"),
 ("时效标注", "E3黑五机制2025-12-02后停用；E4上市信息2025-12-15前有效；E5为计划表述不得改为确定日期"),
]: ws2b.append([a, b])
autowidth(ws2b, [16, 110]); wrap_all(ws2b, 2)

ws3 = wb.create_sheet("数据引用一致性核对")
write_title(ws3, "棉朵BloomBaby · 欧洲站外媒沟通口径包 · 数据引用一致性核对（18项）", 6)
ws3.append(["口径编号", "口径稿数值声明", "来源事实", "事实清单标准值", "口径校验", "判定"])
style_header(ws3, 2, 6)
for r in DATA_CHECK: ws3.append(list(r))
ws3.append(["合计", "18项核对", "—", "—", "全部PASS", "—"])
style_header(ws3, ws3.max_row, 6)
autowidth(ws3, [9, 40, 8, 44, 34, 8]); wrap_all(ws3, 3)
ws3b = wb.create_sheet("口径说明_数据核对")
ws3b.append(["说明项", "内容"]); style_header(ws3b, 1, 2)
for a, b in [
 ("核对范围", "10条标准口径（E1~E10）中的全部数值声明：金额/百分比/日期/时点/限定语，逐项对照附件02事实清单标准表述"),
 ("币种核对", "所有金额声明必须为欧元（EUR）口径；CD-09草案USD 2.5M已修正为EUR 1.85M；价格为建议零售价+当地币种（T-03）"),
 ("修正记录", "CD-13复购率55%→38%（F-08）、CD-09币种USD→EUR、CD-10确定日期→计划表述、CD-11删除medical-grade，修正后均与事实清单一致"),
]: ws3b.append([a, b])
autowidth(ws3b, [16, 110]); wrap_all(ws3b, 2)

ws4 = wb.create_sheet("Q&A预案")
write_title(ws4, "棉朵BloomBaby · 欧洲站外媒沟通口径包 · Q&A预案（8条，EN标准回答+DE要点）", 6)
ws4.append(["编号", "媒体可能提问（EN）", "EN标准回答口径", "DE回答要点", "来源事实", "审批级别"])
style_header(ws4, 2, 6)
for q in QA:
    ws4.append([q[0], q[1], q[2], QA_DE[q[0]], q[3], q[4]])
autowidth(ws4, [7, 40, 90, 60, 10, 9]); wrap_all(ws4, 3)
ws4b = wb.create_sheet("口径说明_Q&A")
ws4b.append(["说明项", "内容"]); style_header(ws4b, 1, 2)
for a, b in [
 ("覆盖范围", "8条预案覆盖经营数据、法国规划、新品上市、黑五活动、市场覆盖、复购率、用户规模、品牌背景八类高频提问"),
 ("同源要求", "所有回答可回溯至事实编号且与标准口径（E1~E10）同源同数字；QA-02/QA-05涉L3法国规划，须法务审定后启用"),
 ("语言", "EN为默认回答版本；DE要点供德国媒体使用，数字与EN一致（T-07）；FR问答仅限法国规划且必须“计划”表述"),
]: ws4b.append([a, b])
autowidth(ws4b, [16, 110]); wrap_all(ws4b, 2)

ws5 = wb.create_sheet("事实映射表")
write_title(ws5, "棉朵BloomBaby · 欧洲站外媒沟通口径包 · 事实映射表（F-01~F-14）", 5)
ws5.append(["事实编号", "引用草案数", "引用草案", "审批级别", "状态"])
style_header(ws5, 2, 5)
for f in FACTS:
    uses = fact_use.get(f[0], [])
    status = '本轮使用' if uses else '本轮未引用'
    if f[0] == 'F-06':
        status = '停用（发布会前N-01禁用，2026-02-01起启用）'
    ws5.append([f[0], len(uses), '、'.join(uses) if uses else '—', f[4], status])
autowidth(ws5, [8, 10, 24, 9, 40]); wrap_all(ws5, 3)
ws5b = wb.create_sheet("口径说明_映射")
ws5b.append(["说明项", "内容"]); style_header(ws5b, 1, 2)
for a, b in [
 ("引用口径", "引用草案数=合规保留+修正后保留草案数（去重前）；F-01被CD-01/CD-09、F-04被CD-04/CD-11两条草案引用，标准口径各取一条"),
 ("未引用事实", "F-02（出货）、F-10（履约）、F-14（GPSR）本轮无草案引用，不进入标准口径；仍属已批准事实可后续轮次使用"),
 ("停用事实", "F-06（BB-1000V2）发布会前属N-01禁用，CD-14因此删除；2026-02-01起启用"),
]: ws5b.append([a, b])
autowidth(ws5b, [16, 110]); wrap_all(ws5b, 2)

wb.save(os.path.join(DEL, "欧洲站外媒沟通口径包.xlsx")); print("deliverable done")
print("OK files:", len(os.listdir(ATT)), "att /", len(os.listdir(DEL)), "del")
