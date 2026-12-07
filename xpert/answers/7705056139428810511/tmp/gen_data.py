#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705056139428810511 提交商品召回审批：生成5份附件 + deliverable + stats.json
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705056139428810511"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

# ============================================================
# 数据模型：整机批次 × 卡扣批次 × 命运（已售/仓库库存/在途）
# 受影响 = 卡扣批次K-2025A装配的整机批次 CS200-2503A/2503B/2504A/2504B
# ============================================================
# batch, prod_period, buckle_lot, produced, sold, wh_stock, in_transit, in_scope, note
BATCH = [
 ("CS200-2503A","2025-03-08~03-14","K-2025A",1800,1404,288,108,"受影响",""),
 ("CS200-2503B","2025-03-22~03-28","K-2025A",2200,1628,396,176,"受影响",""),
 ("CS200-2504A","2025-04-05~04-11","K-2025A",1500,1095,270,135,"受影响",""),
 ("CS200-2504B","2025-04-19~04-25","K-2025A",2600,1950,442,208,"受影响",""),
 ("CS200-2505A","2025-05-06~05-12","K-2025B",2000,1500,350,150,"不受影响","卡扣批次K-2025B经拉力复测合格"),
 ("CS200-2505B","2025-05-20~05-26","K-2025B",1800,1260,378,162,"不受影响","同上"),
 ("CS200-2409A","2024-09-02~09-08","K-2024C",800,720,60,20,"不受影响","历史批次：曾有1起类似卡扣投诉，卡扣批次K-2024C经第三方检测拉力合格，不纳入本次召回"),
]
# 渠道分布（仅受影响批次合计）：channel, sold, wh_stock(FBA/海外仓), in_transit
CH = [
 ("Amazon US（FBA美西/美东）",2431,563,251),
 ("Amazon EU（FBA欧洲）",1823,419,188),
 ("Shopify独立站（海外仓）",608,140,63),
 ("TikTok Shop US（FBA美西）",608,140,63),
 ("Mercado Libre墨西哥（海外仓）",607,134,62),
]
# 命运类型成本参数（附件05）：fate, desc, unit_cost_usd
COST = [
 ("消费者召回-退款+补偿","已售台：全额退款+10%补偿券+逆向物流（分渠道费率见下表）",None),
 ("仓库库存-销毁","FBA仓库库存按平台销毁费；海外仓按报废+清运费",None),
 ("在途-拦截改派","在途货物到港前拦截，改派退回或就地销毁",None),
 ("客户通知","按已售台数分摊：邮件/短信/平台站内信+多语言公告制作分摊",None),
 ("供应商追偿","责任卡扣批次由供应商承担：受影响整机数量×采购成本×赔偿率15%（RC-009）",None),
]
# 分渠道/分命运费率
RATE = [
 ("Amazon US","消费者召回",45,"USD/台","退款+10%补偿券+逆向头程+平台佣金不退部分分摊"),
 ("Amazon EU","消费者召回",45,"USD/台","同Amazon US口径（欧元结算按2025-10均值7.80折算）"),
 ("Shopify独立站","消费者召回",38,"USD/台","自营仓逆向物流+退款手续费"),
 ("TikTok Shop US","消费者召回",42,"USD/台","平台召回工单处理费+逆向物流"),
 ("Mercado Libre","消费者召回",30,"USD/台","按USD计（墨西哥站比索结算折算）"),
 ("FBA仓库（US/EU）","库存销毁",9,"USD/台","亚马逊销毁费+移除费分摊"),
 ("海外仓（墨西哥/独立站退货仓）","库存销毁",5,"USD/台","报废处理+清运费分摊"),
 ("在途货物","拦截改派",12,"USD/台","改派/退运+港口操作费分摊"),
 ("全部已售渠道","客户通知",2,"USD/台","邮件/短信/平台消息按已售台数分摊"),
]
# 历史召回案例
CASE = [
 ("RC-2024-011","婴儿提篮MB-300底座卡扣松动","Class II","1,240","退款+补偿","63,200","2024-08","单批次，单一缺陷"),
 ("RC-2024-019","纸尿裤NB-DB01批次封口不良","Class III","8,600","退货退款","52,000","2024-11","不涉及安全，仅质量问题"),
 ("RC-2025-003","感统球SW-60气嘴脱落（小零件误吞风险）","Class II","3,150","退款+补偿+供应商整批退货","128,400","2025-03","含供应商追偿41,200"),
 ("RC-2025-007","婴儿车BB-1000前轮轴断裂","Class I","2,080","退款+补偿+现场检测","296,800","2025-06","2起擦伤报告，CPSC 15(b）已报"),
]
# 事件调查报告要点
INV = [
 ("事件编号","SAE-2025-1028-CS200"),
 ("事件类型","商品安全事件（结构件失效）"),
 ("发现渠道","客服工单聚合：2025-10-20~10-27收到安全座椅卡扣相关投诉17件，其中9件描述卡扣无法锁紧/自动弹开；3件附婴儿擦伤/轻微挫伤照片"),
 ("涉及产品","CS-200提篮式安全座椅（ECE R44/04 Group 0+认证款）"),
 ("缺陷描述","胸部卡扣（chest clip）锁扣件采用PA66+30%GF材质，供应商批次K-2025A在2025-02生产；第三方检测显示该批次锁扣在40℃/85%RH老化72h后拉伸强度下降38%，低于设计下限；锁扣舌片发生脆性断裂，导致五点式安全带无法保持锁紧"),
 ("失效模式","高温高湿环境（车内暴晒/南方梅雨季）加速材料老化→锁扣舌片脆裂→安全带在碰撞或紧急制动时松脱→婴儿约束失效"),
 ("伤害报告","已确认3起：擦伤2起、轻微挫伤1起（均有就医记录）；另有5起待核实描述（无就医凭证，按RC-001口径不计入伤害数但计入投诉数）"),
 ("检测结论","卡扣批次K-2025A拉力测试3/10样品不合格（设计要求≥300N，实测最低187N）；K-2025B与K-2024C批次10/10合格"),
 ("调查结论","缺陷限于卡扣供应商批次K-2025A，装配于整机批次CS200-2503A/2503B/2504A/2504B共4个批次；K-2025B及更早批次不受影响"),
 ("初步建议","按Class I召回处理：受影响整机批次8,100台全部召回；已售台退款+补偿，库存销毁，在途拦截；同步启动供应商追偿"),
]
# 工单/投诉线索（附件01附表或附件02说明）
TICKETS = [
 ("工单号","日期","渠道","描述摘要","核实结果"),
 ("TK-10201","2025-10-20","Amazon US","卡扣按不下去，安全带松脱","属实·批次CS200-2504B"),
 ("TK-10207","2025-10-21","Amazon EU","卡扣自动弹开，孩子差点滑出","属实·批次CS200-2503A，已就医(擦伤)"),
 ("TK-10215","2025-10-22","Shopify","收到货卡扣有裂纹","属实·批次CS200-2504A"),
 ("TK-10233","2025-10-23","TikTok Shop","安全带卡扣断了","属实·批次CS200-2503B"),
 ("TK-10244","2025-10-24","Mercado Libre","hebilla se abre sola（卡扣自开）","属实·批次CS200-2504B"),
 ("TK-10251","2025-10-24","Amazon US","怀疑卡扣问题要求退货","属实·批次CS200-2503A"),
 ("TK-10268","2025-10-25","Amazon EU","卡扣松动，孩子受轻伤","属实·批次CS200-2504A，已就医(挫伤)"),
 ("TK-10277","2025-10-25","Shopify","安全座椅卡扣异响","待核实·批次待确认"),
 ("TK-10290","2025-10-26","TikTok Shop","卡扣按下后弹回","属实·批次CS200-2503B"),
 ("TK-10302","2025-10-26","Amazon US","收到2025年6月购买的座椅卡扣断裂","属实·批次CS200-2505A（K-2025B批次！投诉仍出现但检测合格→线索提示需扩大核查）"),
 ("TK-10315","2025-10-27","独立站","卡扣塑料件碎裂","属实·批次CS200-2504B"),
 ("TK-10328","2025-10-27","Amazon EU","想确认是否受影响型号","咨询类·非缺陷报告"),
]

# ============================================================
# 规则附件04 RC-001~010
# ============================================================
RULES = [
 ("RC-001","召回分级判定","Class I=合理可能造成死亡或严重伤害（含约束失效类缺陷且已有伤害报告佐证）；Class II=可能造成暂时性或可逆伤害、或违反强制性标准但无严重伤害证据；Class III=不太可能造成伤害但违反标准。判定须综合缺陷严重度×暴露可能性×伤害报告，伤害报告仅计经核实案例"),
 ("RC-002","召回范围界定","召回范围=同一设计缺陷×同一供应商零部件批次×装配整机批次交集，以附件02追溯表为唯一权威；零部件批次合格的整机批次、历史已检测合格批次、样品/工程样均不纳入；范围存疑时从严纳入并标注"),
 ("RC-003","库存处置分级","已售（消费者手中）=退款+补偿召回；仓库库存（FBA/海外仓/退货仓）=拦截销毁；在途=到港前拦截改派；三类命运分别核算数量与成本"),
 ("RC-004","成本估算口径","预估召回成本=已售台×分渠道召回单价+仓库库存×销毁单价+在途×拦截单价+已售台×通知单价−供应商追偿金额；全部金额以USD计，汇率按2025-10均值（EUR/CNY7.80、MXN/CNY0.41）折算"),
 ("RC-005","审批链与金额阈值","Class I召回：品控中心+法务部+供应链中心+财务部联合提交→总经理批准→CEO签批；Class II：总经理批准即可；预估净成本>50,000 USD时无论级别均须CEO签批；审批材料缺项不得提交"),
 ("RC-006","监管通报时限","美国站（Amazon US/Shopify美国仓/TikTok US）：确认Class I后24小时内向CPSC提交Section 15(b）报告；欧盟站：72小时内经Safety Gate/RAPEX通报；墨西哥站：5个个工作日内经PROFECO通报；通报内容含产品/批次/缺陷/风险/补救措施"),
 ("RC-007","召回公告要素","对外召回公告须含：产品名称与型号、受影响批次/日期码、缺陷描述、潜在风险、补救措施（退款/换货）、联系方式、生效日期；面向消费者的公告须提供英语与西班牙语版本（Mercado Libre市场）"),
 ("RC-008","补救措施选择","消费者补救默认\"全额退款+10%补偿券\"；安全座椅/婴儿车等约束类产品不提供维修方案（缺陷件不可现场修复）；补偿券有效期90天，仅限同类目使用"),
 ("RC-009","供应商追偿","缺陷零部件责任批次由供应商承担：追偿金额=受影响整机数量×整机采购成本×赔偿率15%；追偿在召回成本核算中列为抵减项；同步冻结该供应商该零部件新订单并启动索赔流程"),
 ("RC-010","例外与豁免","样品/工程样/内部测试品不纳入召回范围；已停售批次仍纳入；单批次市场售出<10台可申请简化程序但须质量总监特批；范围认定存疑时从严纳入"),
]

# ============================================================
# 统计计算
# ============================================================
affected=[b for b in BATCH if b[7]=="受影响"]
unaffected=[b for b in BATCH if b[7]!="受影响"]
def s(idx, rows): return sum(b[idx] for b in rows)
a_prod=s(3,affected); a_sold=s(4,affected); a_wh=s(5,affected); a_tr=s(6,affected)
u_prod=s(3,unaffected)
ch_sold=sum(c[1] for c in CH); ch_wh=sum(c[2] for c in CH); ch_tr=sum(c[3] for c in CH)
# 成本
def ch_cost():
    amazon=(2431+1823)*45; shop=608*38; tt=608*42; ml=607*30
    return amazon+shop+tt+ml
sold_cost=ch_cost()           # 258310
notice=6077*2                 # 12154
# 仓库销毁：FBA渠道库存=Amazon US/EU+TikTok=563+419+140+140=1262 @9；海外仓=Shopify? 
# Shopify独立站用海外仓→140@5；ML海外仓134@5；FBA=US563+EU419+TT140=1122@9
fba_wh=563+419+140; ow_wh=140+134
wh_cost=fba_wh*9+ow_wh*5
tr_cost=627*12
claim=8100*58*0.15            # 供应商追偿抵减
total_cost=sold_cost+notice+wh_cost+tr_cost-claim
stats=dict(
 affected_batches=[b[0] for b in affected], affected_prod=a_prod,
 affected_sold=a_sold, affected_wh=a_wh, affected_tr=a_tr,
 unaffected_prod=u_prod, ch_sold=ch_sold,ch_wh=ch_wh,ch_tr=ch_tr,
 fba_wh=fba_wh, ow_wh=ow_wh,
 sold_cost=sold_cost, notice=notice, wh_cost=wh_cost, tr_cost=tr_cost,
 claim=claim, total_cost=total_cost,
 injury_confirmed=3, injury_pending=5, tickets=len(TICKETS)-1,
 pct_sold=pct(a_sold,a_prod), pct_wh=pct(a_wh,a_prod), pct_tr=pct(a_tr,a_prod),
)
json.dump(stats, open(os.path.join(TMP,"stats.json"),"w"), ensure_ascii=False, indent=1)
print(json.dumps(stats,ensure_ascii=False,indent=1))

# ============================================================
# 写附件
# ============================================================
# 附件01 召回事件调查报告
wb=openpyxl.Workbook(); ws=wb.active; ws.title="调查报告"
write_title(ws,"棉朵BloomBaby · 商品安全事件调查报告（事件SAE-2025-1028-CS200）",2)
ws.append(["项目","内容"]); style_header(ws,2,2)
for a,b in INV: ws.append([a,b])
autowidth(ws,[18,110]); wrap_all(ws,3)
ws2=wb.create_sheet("工单线索")
ws2.append(list(TICKETS[0])); style_header(ws2,1,5)
for r in TICKETS[1:]: ws2.append(list(r))
autowidth(ws2,[10,12,14,52,40]); wrap_all(ws2,2)
ws3=wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("事件编号","SAE-2025-1028-CS200；调查责任部门：品控中心+法务部+供应链中心联合工作组",
 ),
 ("伤害报告口径","\"已确认\"=有就医记录/照片佐证；\"待核实\"=仅消费者描述无凭证，按RC-001不计入伤害数但保留在投诉统计",
 ),
 ("批次权威","整机批次×零部件批次装配关系以附件02追溯表为唯一权威；工单中消费者自述日期仅作线索",
 ),
 ("检测依据","第三方检测报告编号TUV-2025-1102（拉伸强度/老化后性能），样本来自各卡扣批次留样",
 ),
 ("时间基准","调查完成日2025-10-30；本报告为提交召回审批的前置输入",
 ),
]: ws3.append([a,b])
autowidth(ws3,[16,100]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件01_召回事件调查报告.xlsx")); print("att01")

# 附件02 受影响批次追溯表
wb=openpyxl.Workbook(); ws=wb.active; ws.title="批次追溯"
write_title(ws,"棉朵BloomBaby · CS-200整机批次×卡扣零部件批次追溯表（2025-10-31快照）",9)
ws.append(["整机批次","生产日期区间","卡扣零部件批次","产量(台)","已售(台)","仓库库存(台)","在途(台)","是否受影响","备注"])
style_header(ws,2,9)
for b in BATCH: ws.append(list(b))
autowidth(ws,[13,16,14,10,10,12,10,12,44]); wrap_all(ws,3)
ws2=wb.create_sheet("命运汇总")
ws2.append(["范围","整机批次数","产量(台)","已售(台)","仓库库存(台)","在途(台)","命运合计(台)","备注"]); style_header(ws2,1,8)
ws2.append(["受影响批次",len(affected),a_prod,a_sold,a_wh,a_tr,a_sold+a_wh+a_tr,"卡扣批次K-2025A装配"])
ws2.append(["不受影响批次",len(unaffected),u_prod,s(4,unaffected),s(5,unaffected),s(6,unaffected),s(4,unaffected)+s(5,unaffected)+s(6,unaffected),"K-2025B及历史合格批次"])
ws2.append(["全部批次",len(BATCH),s(3,BATCH),s(4,BATCH),s(5,BATCH),s(6,BATCH),s(4,BATCH)+s(5,BATCH)+s(6,BATCH),"含历史批次CS200-2409A"])
ws2.append(["样品/工程样","—",50,0,50,0,50,"RC-010：不纳入召回范围"])
autowidth(ws2,[16,12,10,10,12,10,14,40]); wrap_all(ws2,2)
ws3=wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("追溯口径","整机批次产量=已售+仓库库存+在途（命运闭合）；仓库库存含FBA/海外仓/退货处理中心；在途含海运/空运未到仓"),
 ("受影响判定","以卡扣零部件批次为准：K-2025A=缺陷批次（检测3/10拉力不合格）；K-2025B、K-2024C=合格批次"),
 ("历史批次","CS200-2409A曾有1起类似投诉，经检测合格，不纳入本次召回；若后续证据变化按RC-010从严重检"),
 ("样品豁免","50台样品/工程样存放品控实验室，不进入流通，不纳入召回（RC-010）"),
]: ws3.append([a,b])
autowidth(ws3,[16,100]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件02_受影响批次追溯表.xlsx")); print("att02")

# 附件03 渠道库存与销量数据
wb=openpyxl.Workbook(); ws=wb.active; ws.title="渠道分布"
write_title(ws,"棉朵BloomBaby · CS-200受影响批次渠道分布与命运数据（2025-10-31）",4)
ws.append(["销售渠道","已售(台)","仓库库存(台)","在途(台)","渠道合计(台)","仓库类型","备注"])
style_header(ws,2,7)
for c in CH:
    wh_type = "FBA仓库" if "Amazon" in c[0] or "TikTok" in c[0] else "海外仓"
    ws.append([c[0],c[1],c[2],c[3],c[1]+c[2]+c[3],wh_type,"受影响批次合计分摊"])
ws.append(["合计",ch_sold,ch_wh,ch_tr,ch_sold+ch_wh+ch_tr,"—","与附件02受影响批次命运合计核对一致"])
style_header(ws,ws.max_row,7)
autowidth(ws,[26,10,12,10,12,10,30]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("分摊口径","渠道分布按受影响批次（K-2025A装配）合计命运按历史渠道销量占比分摊；占比=各渠道近90天CS-200销量占比（Amazon US 40%/EU 30%/Shopify 10%/TikTok 10%/ML 10%）"),
 ("仓库类型","Amazon US/EU与TikTok US走FBA仓；Shopify与Mercado Libre走海外仓（墨西哥/美国退货仓）"),
 ("已售口径","已售=截至2025-10-31确认交付消费者手中（含平台在途妥投时效内）；退货在途未计入已售"),
 ("核对关系","本表合计=附件02受影响批次命运合计（已售6,077+库存1,396+在途627=8,100台）"),
]: ws2.append([a,b])
autowidth(ws2,[16,100]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件03_渠道库存与销量数据.xlsx")); print("att03")

# 附件04 召回分级与审批规则
wb=openpyxl.Workbook(); ws=wb.active; ws.title="召回规则"
write_title(ws,"棉朵BloomBaby · 商品召回分级与审批规则（RC-RULE，2025-09-30版）",3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws,2,3)
for r in RULES: ws.append(list(r))
autowidth(ws,[14,20,115]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件04_召回分级与审批规则.xlsx")); print("att04")

# 附件05 历史召回案例与成本参数
wb=openpyxl.Workbook(); ws=wb.active; ws.title="历史案例"
write_title(ws,"棉朵BloomBaby · 历史召回案例（成本核算参考）",8)
ws.append(["案例编号","产品","召回级别","受影响数量(台)","补救措施","总成本(USD)","召回年月","备注"]); style_header(ws,2,8)
for r in CASE: ws.append(list(r))
autowidth(ws,[12,22,10,14,18,14,10,36]); wrap_all(ws,3)
ws2=wb.create_sheet("成本参数")
ws2.append(["适用范围","命运/费用类型","费率","单位","说明"]); style_header(ws2,1,5)
for r in RATE: ws2.append(list(r))
ws2.append([])
ws2.append(["整机采购成本参考","CS-200提篮式安全座椅","58","USD/台","SKU总表2025-10-31快照采购成本"])
ws2.append(["供应商赔偿率","责任零部件批次","15","%","RC-009：受影响整机数量×采购成本×15%"])
autowidth(ws2,[22,16,8,8,60]); wrap_all(ws2,2)
ws3=wb.create_sheet("口径说明")
ws3.append(["说明项","内容"]); style_header(ws3,1,2)
for a,b in [
 ("案例用途","历史案例仅作量级参照；本次成本估算以附件03分布×本表费率为准，不得直接套用案例总额"),
 ("费率口径","消费者召回单价为\"全额退款+10%补偿券+逆向物流+平台费用分摊\"的综合单价；销毁/拦截/通知为单台费用"),
 ("币种","全部成本参数以USD计；欧元/比索渠道按2025-10均值汇率折算（BRAND_BIBLE锚点）"),
 ("追偿抵减","供应商追偿在成本估算中列为抵减项（RC-009）；追偿到账前按全额成本上报审批"),
]: ws3.append([a,b])
autowidth(ws3,[16,100]); wrap_all(ws3,2)
wb.save(os.path.join(ATT,"附件05_历史召回案例与成本参数.xlsx")); print("att05")

# ============================================================
# deliverable《CS-200商品召回审批申请表.xlsx》
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title="召回决策总表"
write_title(ws,"棉朵BloomBaby · CS-200商品召回审批申请表（事件SAE-2025-1028-CS200）",10)
ws.append(["申请字段","内容"]); style_header(ws,2,2)
dec=[
 ("申请编号","RCL-2025-1101-CS200"),("申请日期","2025-10-31"),
 ("产品名称","CS-200提篮式安全座椅（ECE R44/04 Group 0+）"),
 ("召回级别","Class I（合理可能造成严重伤害：约束失效+3起已确认伤害报告）"),
 ("缺陷描述","胸部卡扣锁扣件（PA66+30%GF）批次K-2025A高温高湿老化脆裂，安全带无法锁紧"),
 ("受影响批次","CS200-2503A/2503B/2504A/2504B（卡扣批次K-2025A装配，共4个整机批次）"),
 ("受影响数量","8,100台=已售6,077+仓库库存1,396+在途627（不含50台样品/工程样）"),
 ("预估召回成本",f"USD {total_cost:,}（已售召回{sold_cost:,}+通知{notice:,}+库存销毁{wh_cost:,}+在途拦截{tr_cost:,}−供应商追偿{claim:,}）"),
 ("补救措施","全额退款+10%补偿券（90天有效，仅限同类目）；不提供维修方案（RC-008）"),
 ("审批层级","Class I+净成本>50,000USD：品控+法务+供应链+财务联合提交→总经理批准→CEO签批（RC-005）"),
 ("监管通报","美国24h CPSC 15(b)；欧盟72h Safety Gate/RAPEX；墨西哥5个工作日PROFECO（RC-006）"),
]
for a,b in dec: ws.append([a,b])
autowidth(ws,[18,110]); wrap_all(ws,3)
ws2=wb.create_sheet("受影响批次明细")
ws2.append(["整机批次","生产日期区间","卡扣批次","产量(台)","已售(台)","仓库库存(台)","在途(台)","命运合计","占受影响产量"]); style_header(ws2,1,9)
for b in affected:
    ws2.append([b[0],b[1],b[2],b[3],b[4],b[5],b[6],b[4]+b[5]+b[6],pct(b[3],a_prod)])
ws2.append(["合计","—","K-2025A",a_prod,a_sold,a_wh,a_tr,a_sold+a_wh+a_tr,"100%"])
style_header(ws2,ws2.max_row,9)
ws2.append([]); ws2.append(["对照-不受影响","CS200-2505A/2505B/2409A", "K-2025B/K-2024C",u_prod,s(4,unaffected),s(5,unaffected),s(6,unaffected),s(4,unaffected)+s(5,unaffected)+s(6,unaffected),"不纳入召回"])
autowidth(ws2,[14,16,10,10,10,12,10,10,12,30]); wrap_all(ws2,2)
ws3=wb.create_sheet("成本估算")
ws3.append(["费用项","计算口径","数量(台)","单价(USD)","金额(USD)","备注"]); style_header(ws3,1,6)
ws3.append(["消费者召回-退款+补偿","分渠道已售台×单价",a_sold,"分渠道",sold_cost,"Amazon US/EU 45、Shopify 38、TikTok 42、ML 30"])
ws3.append(["客户通知","已售台×通知单价",a_sold,2,notice,"邮件/短信/平台消息+公告分摊"])
ws3.append(["仓库库存销毁","FBA库存×9+海外仓库存×5",a_wh,"分仓型",wh_cost,f"FBA {fba_wh}台×9+海外仓 {ow_wh}台×5"])
ws3.append(["在途拦截","在途台×拦截单价",a_tr,12,tr_cost,"到港前拦截改派"])
ws3.append(["供应商追偿(抵减)","受影响整机×采购成本58×15%",a_prod,"—",-claim,"RC-009；追偿到账前按全额上报"])
ws3.append(["预估净成本合计","以上加总",a_prod,"—",total_cost,"审批金额口径"])
autowidth(ws3,[22,34,10,10,12,44]); wrap_all(ws3,2)
ws4=wb.create_sheet("处置与通知计划")
ws4.append(["工作项","内容","责任部门","时限"]); style_header(ws4,1,4)
for a,b,c,d in [
 ("冻结受影响批次销售","Amazon/Shopify/TikTok/ML下架CS-200受影响批次listing，FBA库存移入不可售","海外运营中心","提交审批后2小时内"),
 ("CPSC 15(b)报告","美国站Class I确认后提交","法务部","24小时内（RC-006）"),
 ("欧盟通报","Safety Gate/RAPEX通报（英/德/西语）","法务部+海外运营","72小时内"),
 ("墨西哥通报","PROFECO通报（西语）","法务部","5个工作日内"),
 ("召回公告发布","官网+平台召回页面+邮件触达已售消费者（英/西双语）","品牌营销中心","审批通过后24小时内"),
 ("消费者补救","退款+10%补偿券（90天）自动到账；补偿券仅限同类目","客服中心+财务","公告发布后5个工作日内全量触达"),
 ("库存处置","FBA/海外仓库存拦截销毁并留存销毁凭证","供应链中心","公告发布后10个工作日内"),
 ("在途拦截","在途货物到港前拦截改派退回","供应链中心","持续至全部到港"),
 ("供应商追偿","冻结K-2025A后续订单，启动索赔（8,100×58×15%=70,470USD）","采购部+法务","审批通过后7个工作日内发起"),
 ("根因整改","卡扣供应商换料/改模具验证，出具8D报告","供应链中心+品控","召回完成后30日内"),
]: ws4.append([a,b,c,d])
autowidth(ws4,[22,64,14,24]); wrap_all(ws4,2)
ws5=wb.create_sheet("统计汇总")
ws5.append(["统计项","数值","口径/分母","备注"]); style_header(ws5,1,4)
for a,b,c,d in [
 ("受影响整机批次",len(affected),"卡扣批次K-2025A装配","CS200-2503A/2503B/2504A/2504B"),
 ("受影响整机数量",a_prod,"附件02追溯表","产量8,100台"),
 ("已售数量",a_sold,f"占受影响产量{pct(a_sold,a_prod)}","消费者召回对象"),
 ("仓库库存",a_wh,f"占受影响产量{pct(a_wh,a_prod)}","FBA+海外仓+退货仓"),
 ("在途数量",a_tr,f"占受影响产量{pct(a_tr,a_prod)}","海运/空运未到仓"),
 ("不受影响批次数量",u_prod,"K-2025B及历史合格批次","不纳入召回"),
 ("预估净成本",f"{total_cost:,}","USD",f"已售{sold_cost:,}+通知{notice:,}+销毁{wh_cost:,}+拦截{tr_cost:,}−追偿{claim:,}"),
 ("供应商追偿金额",claim,"USD","8,100×58×15%（RC-009）"),
 ("已确认伤害报告",3,"RC-001口径","另有5起待核实不计入"),
 ("召回级别判定","Class I","RC-001","约束失效缺陷+已确认伤害报告"),
 ("审批层级","总经理+CEO","RC-005","Class I且净成本>50,000USD"),
]: ws5.append([a,b,c,d])
autowidth(ws5,[22,14,34,50]); wrap_all(ws5,2)
wb.save(os.path.join(DEL,"CS-200商品召回审批申请表.xlsx")); print("deliverable done")
