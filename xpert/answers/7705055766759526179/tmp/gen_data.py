#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705055766759526179 制定危机回应方案：Amazon US合规暂停 → 申诉+渠道转移72h方案
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705055766759526179"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

# ============================================================
# 数据模型
# 2025-11-21 Amazon US 健康账户通知：6个儿童产品ASIN因缺CPC证书/ASTM测试报告被暂停
# 账户ODR超标→At Risk；FBA库存8,640件stranded；需72h内制定回应方案
# ============================================================

# ---- 受影响ASIN（附件01）----
# asin, sku, product, reason_code, suspend_date
ASINS = [
 ("B0D4K2M8Q1","NB-DB01","纸尿裤NB码4包装","缺CPC证书+CPSC认可实验室报告","2025-11-21"),
 ("B0D5N7P3R9","BS-4P","婴儿床品4件套","CPC证书过期（2025-08到期未续）","2025-11-21"),
 ("B0D6T9W2Y4","CM-90","护脊婴儿床垫90×190","缺ASTM F963测试报告","2025-11-21"),
 ("B0D8V4X6Z2","MP-60","隔尿床笠60×80","缺CPC证书","2025-11-21"),
 ("B0D9C3H5J7","CM-Winter","加厚连体睡衣NB","缺CPC证书+CPSC认可实验室报告","2025-11-21"),
 ("B0DBM2L8N4","SW-01","防惊跳睡袋0-24M","CPC证书过期（2025-09到期未续）","2025-11-21"),
]

# ---- 账户绩效指标（附件01）----
# 统计窗2025-10-22~11-20(30天)；指标/数值/分母/阈值/状态
PERF = [
 ("Order Defect Rate (ODR)","1.20%","缺陷订单237/总订单19,750","阈值1.0%","超标-账户At Risk主因"),
 ("Late Shipment Rate","3.60%","延迟发货712/需追踪订单19,750","阈值4.0%","合格（接近阈值）"),
 ("Valid Tracking Rate","97.1%","有效追踪19,178/需追踪19,750","阈值95%","合格"),
 ("Order Cancellation Rate","0.80%","取消订单158/总订单19,750","阈值2.5%","合格"),
 ("Account Health Rating","190/200","—","200=健康","At Risk（ODR超标触发）"),
]

# ---- 销售与库存影响（附件01/04）----
SALES_30D = 412800          # 受影响ASIN近30天销售额USD
SALES_PER_DAY = 13760       # 日均
AMZ_US_TOTAL = 1050000      # Amazon US近30天总销售额USD
AFFECT_PCT = SALES_30D/AMZ_US_TOTAL  # 39.3%
STRANDED_UNITS = 8640       # FBA stranded库存件数
STRANDED_USD = 186000       # stranded货值USD
STRANDED_US = 6200          # 美西
STRANDED_EU = 2440          # 欧洲

# ---- 资质台账（附件02）：sku级缺口与补办成本 ----
# sku, asin, cpc_status, astm_status, gots_status, cpsc_lab_status, gap, est_cost_usd, lead_days
QUAL = [
 ("NB-DB01","B0D4K2M8Q1","未上传","ASTM F2906报告为国内CNAS实验室","GOTS证书有效","缺失","CPC+认可实验室报告","5,800","18-25"),
 ("BS-4P","B0D5N7P3R9","已过期2025-08","床品类无需ASTM F963","GOTS证书有效","缺失","CPC续期+认可实验室报告","4,200","15-20"),
 ("CM-90","B0D6T9W2Y4","CPC在库","缺ASTM F963测试报告","无GOTS要求","缺失","ASTM F963测试+CPC更新","6,500","20-28"),
 ("MP-60","B0D8V4X6Z2","未上传","ASTM F963报告为国内CNAS实验室","无GOTS要求","缺失","CPC+认可实验室报告","4,800","15-22"),
 ("CM-Winter","B0D9C3H5J7","未上传","服装类无需ASTM F963","GOTS证书有效","缺失","CPC+认可实验室报告","4,500","15-20"),
 ("SW-01","B0DBM2L8N4","已过期2025-09","ASTM F963报告为国内CNAS实验室","无GOTS要求","缺失","CPC续期+认可实验室报告","4,200","15-20"),
]
QUAL_TOTAL = sum(int(q[7].replace(",", "")) for q in QUAL)   # 30,000

# ---- 渠道库存（附件04）----
CHANNELS = [
 ("Amazon US受影响ASIN","近30天销售额$412,800","日均$13,760","占Amazon US总销售39.3%（分母$1,050,000）","暂停中"),
 ("Amazon US其他ASIN","正常销售","日均$21,240","占60.7%","不受影响"),
 ("Shopify独立站","可售库存杭州仓24,000件","日均订单420单（全站）","大件类可承接","正常"),
 ("TikTok Shop US","正常销售","日均订单300单","服饰/家居可承接","正常"),
 ("Mercado Libre","正常销售","日均订单90单","墨西哥站","正常"),
 ("FBA stranded库存","8,640件/货值$186,000","美西6,200+欧洲2,440","暂停listing对应库存","不可售"),
 ("在途补货","美西6,800件ETA 11-22","受影响SKU约40%≈2,720件","可改派独立站/TikTok","在途"),
]

# ---- 舆情（附件05）----
SENT = [
 ("Amazon评论","暂停后差评激增","近7天新增1-2星评论1,296条","其中含“召回/有害/下架”关键词386条","占30.2%（分母1,296）"),
 ("TikTok","#BloomBabyRecall 类视频","新增视频47条","“被Amazon下架/产品有问题”解读","播放合计380万"),
 ("Google搜索","“BloomBaby recall”相关搜索","周环比+420%","品牌词+recall组合上升","需SEO/声明压制"),
 ("客服工单","合规类咨询工单","近7天新增412条","环比+356%","占总工单5.6%（分母7,350）"),
 ("Instagram/社媒","妈妈群组讨论","负面帖112条","“产品被召回了”不实解读扩散","未出现组织化攻击"),
]

# ---- 平台规则 AMZ-RULE ----
RULES = [
 ("AMZ-201","危机分级","A0=账户停用（全部ASIN暂停+销售回款冻结20天）；A1=大面积listing暂停（≥5个ASIN或含核心SKU）+账户At Risk；A2=局部listing暂停（<5个ASIN且账户健康）；A3=绩效警告/差评激增无暂停；本事件6个ASIN暂停+ODR 1.20%超标→A1，若申诉逾期未恢复或账户降级→A0"),
 ("AMZ-202","申诉SLA","通知后17个日历日内提交首轮Plan of Action（root cause/corrective actions/preventive actions）；Amazon审核周期3-5个工作日/轮；被拒可补件重提但总窗口17日；逾期listing永久下架风险；建议第3-5日提交以留补件余量"),
 ("AMZ-203","申诉材料","必备：①问题根因分析；②纠正措施（CAPA）；③预防措施；④佐证文件——CPC证书+CPSC认可实验室测试报告+供应商资质+改善后文件；缺佐证直接驳回"),
 ("AMZ-204","库存处置","暂停listing对应FBA库存标记stranded（不可售）；处置路径：①申诉恢复后回架；②移仓海外仓/多渠道履约（Shopify/TikTok）；③移除处理（仅滞销尾货）；在途库存到仓前必须完成渠道改派决策"),
 ("AMZ-205","话术红线","对外统一口径=“平台合规审核导致部分listing暂停销售，产品本身符合各项安全标准，已启动申诉并补充文件”；禁止：承认产品缺陷/承认召回/指责Amazon审核/使用“安全无害”绝对化用语/承诺恢复时间"),
 ("AMZ-206","舆情处置","“产品被召回/有害”属不实解读，须官方澄清声明（事实陈述+合规说明+申诉进展）；声明发布渠道=官网+独立站+品牌社媒；客服FAQ同步更新"),
 ("AMZ-207","资源调用","可调用：法务合规专员（申诉主笔）、CPSC认可实验室加急检测（15-28工作日）、外包客服+20人（合规咨询分流）、杭州仓库存调拨权限"),
 ("AMZ-208","复盘要求","listing全部恢复或事件关闭后14个日历日内提交合规整改报告：资质管理流程缺口/申诉响应时效/渠道转移效果/预防措施落地"),
 ("AMZ-209","应急预算","Q4危机专项预算$45,000；单事件应急支出上限$45,000；超支须总经理审批。应急成本估算口径：资质补办=附件02台账6 SKU合计约$30,000；渠道转移/客服加班/实验室差旅等其他应急项预估$8,000；合计应急支出约$38,000，预算$45,000内剩余$7,000机动"),
]

# ============================================================
# 统计
# ============================================================
tot_sales_loss = SALES_PER_DAY * 20   # 按20工作日估算恢复周期的销售损失
tot_comp = QUAL_TOTAL + 8000          # 资质补办30,000+客服/差旅等8,000
stats=dict(
 n_asin=len(ASINS),skus=len(set(a[1] for a in ASINS)),
 odr="237/19750=1.20%",
 affect_pct=f"{SALES_30D}/{AMZ_US_TOTAL}={AFFECT_PCT*100:.1f}%",
 stranded=f"{STRANDED_UNITS}件/${STRANDED_USD:,}",
 sales_loss_20d=tot_sales_loss,
 qual_total=QUAL_TOTAL,extra_cost=8000,total_cost=tot_comp,
 budget_left=45000-tot_comp,
)
json.dump(stats,open(os.path.join(TMP,"stats.json"),"w"),ensure_ascii=False,indent=1)
print(json.dumps(stats,ensure_ascii=False,indent=1))

# ============================================================
# 写附件
# ============================================================
# 附件01 事件通知与绩效
wb=openpyxl.Workbook(); ws=wb.active; ws.title="合规事件通知"
write_title(ws,"棉朵BloomBaby · Amazon US合规暂停事件（通知2025-11-21）",5)
ws.append(["项目","内容"]); style_header(ws,2,2)
for a,b in [
 ("通知时间","2025-11-21 14:32 (PT) · Account Health Notification"),
 ("暂停原因","Product Safety — 儿童产品缺CPC证书/ASTM测试报告（CPSIA合规）"),
 ("受影响范围","6个ASIN（6个SKU）listing暂停销售；账户评级At Risk"),
 ("申诉窗口","通知后17个日历日内提交Plan of Action（截止2025-12-08）"),
 ("当前状态","6个ASIN已暂停；其余ASIN正常销售；FBA对应库存8,640件标记stranded"),
]: ws.append([a,b])
autowidth(ws,[18,110]); wrap_all(ws,3)
ws2=wb.create_sheet("受影响ASIN清单")
ws2.append(["ASIN","SKU","商品名称","暂停原因代码","暂停日期"]); style_header(ws2,1,5)
for r in ASINS: ws2.append(list(r))
autowidth(ws2,[14,10,26,40,12]); wrap_all(ws2,2)
ws3=wb.create_sheet("账户绩效指标")
ws3.append(["指标","数值","计算口径","阈值","状态"]); style_header(ws3,1,5)
for r in PERF: ws3.append(list(r))
ws3.append(["统计窗","2025-10-22~11-20（30天）","—","—","—"])
style_header(ws3,ws3.max_row,5)
autowidth(ws3,[28,14,34,14,30]); wrap_all(ws3,2)
ws4=wb.create_sheet("销售与库存影响")
ws4.append(["项目","数值","口径/分母","备注"]); style_header(ws4,1,4)
for a,b,c,d in [
 ("受影响ASIN近30天销售额","$412,800","日均$13,760","6个ASIN合计"),
 ("占Amazon US总销售","39.3%","分母$1,050,000","Amazon US近30天总销售额"),
 ("FBA stranded库存","8,640件/货值$186,000","美西6,200+欧洲2,440","暂停listing对应库存"),
 ("暂停销售损失估算","日均$13,760×恢复天数","按20工作日估算≈$275,200","不含排名/BSR长期损失"),
]: ws4.append([a,b,c,d])
autowidth(ws4,[28,34,30,50]); wrap_all(ws4,2)
ws5=wb.create_sheet("口径说明")
ws5.append(["说明项","内容"]); style_header(ws5,1,2)
for a,b in [
 ("ODR口径","Order Defect Rate=缺陷订单(A-to-Z纠纷+差评+退款)/总订单，阈值1.0%",
 ),
 ("stranded口径","暂停listing对应FBA库存自动标记stranded不可售；在途库存到仓前须完成渠道改派决策",
 ),
 ("暂停性质","listing级暂停（非账户停用）；账户评级At Risk系ODR超标叠加事件触发",
 ),
]: ws5.append([a,b])
autowidth(ws5,[16,110]); wrap_all(ws5,2)
wb.save(os.path.join(ATT,"附件01_Amazon合规事件通知与绩效.xlsx")); print("att01")

# 附件02 资质台账
wb=openpyxl.Workbook(); ws=wb.active; ws.title="资质台账"
write_title(ws,"棉朵BloomBaby · 儿童产品资质台账（2025-11-21核查）",8)
ws.append(["SKU","ASIN","CPC证书","ASTM测试","GOTS","CPSC认可实验室报告","缺口","补办成本(USD)","周期(工作日)"]); style_header(ws,1,9)
for q in QUAL: ws.append(list(q))
ws.append(["合计","6 ASIN","—","—","—","—","—",QUAL_TOTAL,"15-28"])
style_header(ws,ws.max_row,9)
autowidth(ws,[10,13,16,34,14,22,30,14,14]); wrap_all(ws,2)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("CPC定义","Children's Product Certificate（儿童产品证书），CPSIA要求，须由CPSC认可实验室测试支撑",
 ),
 ("CPSC认可实验室","CPSC-accepted laboratory（美国消费品安全委员会认可），国内CNAS报告不被Amazon接受",
 ),
 ("补办成本","含检测费+CPC签发费+加急费，按SKU计（同SKU多ASIN共享一份资质）",
 ),
 ("合规对照","CM-Winter服装类无需ASTM F963（玩具标准）；NB-DB01纸尿裤适用ASTM F2906",
 ),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件02_合规证书与资质台账.xlsx")); print("att02")

# 附件03 平台规则
wb=openpyxl.Workbook(); ws=wb.active; ws.title="平台危机规则"
write_title(ws,"棉朵BloomBaby · Amazon平台危机规则（AMZ-RULE，2025-10-01版）",3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws,2,3)
for r in RULES: ws.append(list(r))
autowidth(ws,[12,18,120]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件03_危机分级与平台规则.xlsx")); print("att03")

# 附件04 渠道与库存
wb=openpyxl.Workbook(); ws=wb.active; ws.title="渠道与库存"
write_title(ws,"棉朵BloomBaby · 渠道销售与库存快照（2025-11-21）",5)
ws.append(["渠道/库存","数据","口径","备注"]); style_header(ws,2,4)
for r in CHANNELS: ws.append(list(r))
autowidth(ws,[24,30,36,26]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("stranded处置","暂停listing对应FBA库存标记stranded；可申诉恢复回架/移仓海外仓/移除；在途2,720件（受影响SKU约40%）到仓前须完成改派决策",
 ),
 ("渠道承接","Shopify日均420单+TikTok US日均300单为主要承接渠道；杭州仓24,000件可售库存支撑",
 ),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件04_渠道销售与库存数据.xlsx")); print("att04")

# 附件05 舆情与外部影响
wb=openpyxl.Workbook(); ws=wb.active; ws.title="舆情与外部影响"
write_title(ws,"棉朵BloomBaby · 合规暂停舆情与外部影响（截至2025-11-21）",5)
ws.append(["渠道","对象","指标","数值","备注"]); style_header(ws,2,5)
for r in SENT: ws.append(list(r))
autowidth(ws,[16,34,26,36,40]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("不实解读","“产品被召回/有害”为不实解读——本次为平台合规审核listing暂停，非产品召回/安全事件",
 ),
 ("声量口径","Amazon差评=暂停后新增1-2星中含召回/有害/下架关键词的评论；TikTok播放为累计",
 ),
]: ws2.append([a,b])
autowidth(ws2,[16,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件05_舆情与外部影响.xlsx")); print("att05")

# ============================================================
# deliverable《Amazon合规暂停危机回应方案.xlsx》
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title="事件定性与分级"
write_title(ws,"棉朵BloomBaby · Amazon合规暂停危机回应方案（基准日2025-11-21）",10)
ws.append(["项目","内容"]); style_header(ws,2,2)
dec=[
 ("事件编号","CR-2025-1121-AMZ-COMPLIANCE（Amazon US合规暂停）"),
 ("危机级别","A1（AMZ-201：6个ASIN暂停≥5+账户At Risk；非A0账户未停用/资金未冻结；若申诉逾期→A0）"),
 ("事件性质","listing级合规暂停（CPSIA儿童产品CPC/ASTM文件缺失），非产品召回/安全事件"),
 ("申诉窗口","通知后17个日历日内提交Plan of Action（截止2025-12-08，AMZ-202）"),
 ("核心矛盾","资质补办周期15-28工作日 vs 申诉窗口17日→需并行推进申诉+渠道转移"),
 ("响应机制","每日跨部门同步会；法务合规主笔申诉；实验室加急检测并行"),
]
for a,b in dec: ws.append([a,b])
autowidth(ws,[18,115]); wrap_all(ws,3)
ws2=wb.create_sheet("申诉行动计划")
ws2.append(["阶段","时间窗","行动项","责任部门","依据"]); style_header(ws2,1,5)
for a,b,c,d,e in [
 ("T+0~24h","定级与盘点","确认A1定级；附件02资质台账缺口逐SKU核对；冻结受影响ASIN广告投放","危机指挥官+法务合规","AMZ-201/附件02"),
 ("T+24~72h","材料准备","①联系CPSC认可实验室下单加急检测（15-28工作日）；②起草Plan of Action（root cause/CAPA/preventive）；③收集佐证文件清单","法务合规+供应链","AMZ-202/203/207"),
 ("T+3~5日","首轮申诉","提交首轮Plan of Action（17日窗口内第3-5日提交留补件余量）","法务合规","AMZ-202"),
 ("T+5~17日","审核跟进","跟进Amazon审核（3-5工作日/轮）；若被拒→48h内补件重提；同步启动渠道转移预案","法务合规+海外运营","AMZ-202/204"),
 ("T+17日后","升级预案","若未恢复→评估A0风险（账户停用）；全量渠道转移；启动移除处置评估","危机指挥官+总经理","AMZ-201/204"),
]: ws2.append([a,b,c,d,e])
autowidth(ws2,[12,12,60,20,20]); wrap_all(ws2,3)
ws3=wb.create_sheet("资质补办清单")
ws3.append(["SKU","ASIN","缺口","补办路径","成本(USD)","周期(工作日)"]); style_header(ws3,1,6)
for q in QUAL: ws3.append([q[0],q[1],q[6],"CPSC认可实验室检测+CPC签发",q[7],q[8]])
ws3.append(["合计","6 ASIN","—","—",QUAL_TOTAL,"15-28"])
style_header(ws3,ws3.max_row,6)
autowidth(ws3,[10,13,30,30,12,14]); wrap_all(ws3,2)
ws4=wb.create_sheet("渠道与库存处置")
ws4.append(["处置项","方案","量化依据","时限","责任"]); style_header(ws4,1,5)
for a,b,c,d,e in [
 ("FBA stranded库存","申诉恢复后回架（首选）；同步评估移仓海外仓","8,640件/货值$186,000（美西6,200+欧洲2,440）","随申诉进度","供应链中心"),
 ("在途补货改派","受影响SKU约2,720件（在途6,800×40%）到仓前改派Shopify/TikTok","附件04在途数据","到仓前（ETA 11-22）","海外运营中心"),
 ("独立站承接","杭州仓24,000件可售库存支撑独立站/TikTok承接","日均420单（Shopify）+300单（TikTok）","即刻","品牌营销中心"),
 ("广告调整","暂停受影响ASIN广告投放；预算向未受影响ASIN/独立站倾斜","Amazon US其他ASIN日均$21,240正常","即刻","投放团队"),
]: ws4.append([a,b,c,d,e])
autowidth(ws4,[18,50,40,18,16]); wrap_all(ws4,2)
ws5=wb.create_sheet("舆情回应与话术")
ws5.append(["事项","内容","渠道","时限","责任"]); style_header(ws5,1,5)
for a,b,c,d,e in [
 ("官方声明","“平台合规审核导致部分listing暂停销售，产品本身符合各项安全标准，已启动申诉并补充文件”（AMZ-205）","官网+独立站+品牌社媒","24h内","品牌营销中心"),
 ("不实解读澄清","“产品被召回/有害”属不实解读——本次为合规审核listing暂停非产品召回","官网FAQ+客服话术+社媒评论区","24h内","品牌营销中心+客服中心"),
 ("客服FAQ","合规类咨询统一话术（中英西三语）：说明暂停性质+申诉进展+补救渠道","客服系统+外包+20人","12h内下发","客服中心"),
 ("社媒监测","#BloomBabyRecall类视频/“被下架”解读每日监测；负面帖112条/差评386条关键词","舆情雷达","每日滚动","舆情专员"),
]: ws5.append([a,b,c,d,e])
autowidth(ws5,[18,60,26,14,16]); wrap_all(ws5,2)
ws6=wb.create_sheet("统计汇总")
ws6.append(["统计项","数值","口径/分母","备注"]); style_header(ws6,1,4)
for a,b,c,d in [
 ("受影响ASIN","6个","6个SKU","AMZ-201 A1定级依据"),
 ("账户绩效","ODR 1.20%","237/19,750","阈值1.0%超标→At Risk"),
 ("受影响销售占比","39.3%","$412,800/$1,050,000","Amazon US近30天"),
 ("FBA stranded","8,640件/$186,000","美西6,200+欧洲2,440","不可售"),
 ("申诉窗口","17个日历日","截止2025-12-08","AMZ-202"),
 ("资质补办成本","$30,000","6 SKU合计","加急检测+CPC"),
 ("总应急成本","$38,000","资质30,000+其他8,000","预算$45,000内"),
 ("恢复周期估算","20工作日","资质15-28工作日","销售损失≈$275,200"),
]: ws6.append([a,b,c,d])
autowidth(ws6,[20,22,34,46]); wrap_all(ws6,2)
wb.save(os.path.join(DEL,"Amazon合规暂停危机回应方案.xlsx")); print("deliverable done")
