#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705056972723703587 核验商品安全事件（事件B：SW-60感统球气嘴脱落误吞·线索真伪甄别）
import json, os, sys
sys.path.insert(0, "/Users/pray/project/xpert/tmp")
import openpyxl
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all

BASE = "/Users/pray/project/xpert/answers/7705056972723703587"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

# ============================================================
# 线索明细48条：src,date,desc,verify(属实/待核实/无效),safety(Y/N/-),batch,cred,channel
# 确认案例 = 属实 + safety=Y + cred∈{就医,照片}
# ============================================================
DET = []
def add(src, date, desc, verify, safety, batch, cred, ch):
    DET.append((src,date,desc,verify,safety,batch,cred,ch))
# --- 客服工单 18条 ---
add("客服工单","2025-08-06","球漏气，气嘴掉了","属实","Y","SW60-2508A","无","Amazon US")
add("客服工单","2025-08-11","孩子咬气嘴后脱落，喉咙有异物感已就医排除异物","属实","Y","SW60-2508A","就医","Amazon US")
add("客服工单","2025-08-15","气嘴整个掉出来了，照片为证","属实","Y","SW60-2508A","照片","Amazon US")
add("客服工单","2025-08-20","气嘴松了担心孩子误吞","属实","Y","SW60-2508A","无","Amazon US")
add("客服工单","2025-08-25","气嘴老化脱落，球瘪了","属实","Y","SW60-2507A","无","Amazon EU")
add("客服工单","2025-09-02","气嘴掉了但球用了3个月","属实","Y","SW60-2506A","无","TikTok Shop")
add("客服工单","2025-09-09","气嘴有点松想确认是否安全","待核实","-","待确认","无","Amazon US")
add("客服工单","2025-09-15","球漏气要求退换","属实","N","SW60-2508A","无","Shopify")
add("客服工单","2025-09-19","气嘴颜色变黄","属实","N","SW60-2508A","无","Amazon US")
add("客服工单","2025-09-24","想问气嘴能否单独购买","待核实","-","待确认","无","独立站")
add("客服工单","2025-09-28","气嘴脱落孩子没事就是吓一跳","待核实","-","待确认","无","Amazon US")
add("客服工单","2025-10-03","气嘴断了球不能用","属实","Y","SW60-2509A","无","Amazon EU")
add("客服工单","2025-10-08","气嘴掉了，孩子抓去玩","属实","Y","SW60-2508A","无","Amazon US")
add("客服工单","2025-10-12","气嘴松动异响","待核实","-","待确认","无","TikTok Shop")
add("客服工单","2025-10-16","气嘴老化正常现象吧","无效","-","—","无","Amazon US")
add("客服工单","2025-10-18","球漏气但已过保","无效","-","—","无","Amazon EU")
add("客服工单","2025-10-20","气嘴掉了可能是我没拧紧","无效","-","—","无","Shopify")
add("客服工单","2025-10-22","气嘴断了要求赔偿","无效","-","—","无","Amazon US")
# --- 退货核实 10条 ---
add("退货核实","2025-08-08","退货原因：气嘴脱落","属实","Y","SW60-2508A","无","Amazon US")
add("退货核实","2025-08-19","退货原因：气嘴断裂","属实","Y","SW60-2508A","无","Amazon US")
add("退货核实","2025-08-30","退货原因：球漏气气嘴掉","属实","Y","SW60-2508A","无","Amazon US")
add("退货核实","2025-09-05","退货原因：气嘴老化","属实","Y","SW60-2507A","无","Amazon EU")
add("退货核实","2025-09-12","退货原因：气嘴松动","待核实","-","待确认","无","TikTok Shop")
add("退货核实","2025-09-20","退货原因：气嘴掉了孩子吓到","属实","Y","SW60-2508A","无","Amazon US")
add("退货核实","2025-09-26","退货原因：气嘴断了","属实","N","SW60-2510A","无","Amazon US")
add("退货核实","2025-10-02","退货原因：气嘴老化脱落","属实","N","SW60-2506A","无","Amazon EU")
add("退货核实","2025-10-09","退货原因：不喜欢颜色","无效","-","—","无","Shopify")
add("退货核实","2025-10-15","退货原因：气嘴掉了但球用了半年","无效","-","—","无","Amazon US")
# --- 评论核实样本 20条 ---
add("评论核实样本","2025-08-07","valve popped off, baby choked a little, scary","属实","Y","SW60-2508A","就医","Amazon US")
add("评论核实样本","2025-08-16","air valve detached after 3 days, photo attached","属实","Y","SW60-2508A","照片","Amazon US")
add("评论核实样本","2025-08-24","ball lost air, valve came off in my daughter's hand","属实","Y","SW60-2508A","无","Amazon US")
add("评论核实样本","2025-09-01","valve is loose, worried about choking hazard","属实","Y","SW60-2508A","无","Amazon US")
add("评论核实样本","2025-09-08","valve fell off while pumping, luckily caught it","属实","Y","SW60-2507A","无","Amazon EU")
add("评论核实样本","2025-09-14","air nozzle broke off, ball useless now","属实","Y","SW60-2508A","无","TikTok Shop")
add("评论核实样本","2025-09-21","does valve come off easily? mine did","待核实","-","待确认","无","Amazon US")
add("评论核实样本","2025-09-27","pump valve cracked after a month","待核实","-","待确认","无","Amazon US")
add("评论核实样本","2025-10-01","valve loose but no injury","待核实","-","待确认","无","独立站")
add("评论核实样本","2025-10-06","air valve detached, small piece could be swallowed","待核实","-","待确认","无","Amazon US")
add("评论核实样本","2025-10-10","valve fell off and rolled under couch, can't find","待核实","-","待确认","无","Amazon EU")
add("评论核实样本","2025-10-13","ball deflated, valve broke","待核实","-","待确认","无","TikTok Shop")
add("评论核实样本","2025-10-17","1 star ball leaked after 2 weeks","无效","-","—","无","Amazon US")
add("评论核实样本","2025-10-19","competitor brand balls are better quality","无效","-","—","无","Amazon US")
add("评论核实样本","2025-10-20","bought during sale, valve issue maybe batch related","无效","-","—","无","Amazon US")
add("评论核实样本","2025-10-21","my baby chewed the valve off lol","无效","-","—","无","Amazon US")
add("评论核实样本","2025-10-22","valve came off because I overinflated","无效","-","—","无","Shopify")
add("评论核实样本","2025-10-23","returned it already, valve was loose","无效","-","—","无","Amazon US")
add("评论核实样本","2025-10-24","great ball but valve could be better design","无效","-","—","无","Amazon EU")
add("评论核实样本","2025-10-25","five stars ball is perfect","无效","-","—","无","Amazon US")

# ============================================================
# 统计
# ============================================================
from collections import Counter, defaultdict
total=len(DET)
ver=Counter(r[3] for r in DET)
eff=[r for r in DET if r[3]=="属实"]
# 安全相关属实 = 属实且 safety=Y
saf_eff=[r for r in eff if r[4]=="Y"]
nonsaf_eff=[r for r in eff if r[4]=="N"]
def bcls(b):
    if b.startswith("SW60-"): return b
    return "未指明/其他"
eff_cls=Counter(bcls(r[5]) for r in eff)
saf_cls=Counter(bcls(r[5]) for r in saf_eff)
# 确认案例 = 属实+Y+凭证
conf=[r for r in DET if r[3]=="属实" and r[4]=="Y" and r[5] and r[6] in ("就医","照片")]
conf_cls=Counter(bcls(r[5]) for r in conf)
conf_ch=Counter(r[7] for r in conf)
src_res=defaultdict(Counter)
for r in DET: src_res[r[0]][r[3]]+=1
# 2508A 批次
B=dict(produced=6000,sold=5100,wh=540,tr=360)
# 其他批次背景
OTHER=[("SW60-2506A","2025-06-07~06-25",4500,3980,400,120),("SW60-2507A","2025-07-05~07-23",5200,4610,450,140),
       ("SW60-2509A","2025-09-06~09-24",5500,4870,480,150),("SW60-2510A","2025-10-04~10-22",4800,3600,900,300)]
# 检测
TEST=[("SW60-2508A","气嘴防脱卡扣触发力",10,"min 20.3N（设计≥18N）","合格"),
      ("SW60-2508A","气嘴极端拉拔脱出力",10,"min 14.8N/均值16.2N","合格（防脱卡扣有效，极端破坏性测试方可脱出，属非预期使用）"),
      ("SW60-2508A","EN71-1小零件测试",10,"气嘴组件不可脱落，不适用小零件判定","合格"),
      ("SW60-2508A","TPE材质迁移",10,"符合EN71-3限量","合格"),
      ("SW60-2507A","气嘴防脱卡扣触发力",10,"min 21.0N","合格"),
      ("SW60-2509A","气嘴防脱卡扣触发力",10,"min 20.6N","合格")]
stats=dict(total=total,ver=dict(ver),eff=len(eff),saf_eff=len(saf_eff),nonsaf=len(nonsaf_eff),
           eff_cls=dict(eff_cls),saf_cls=dict(saf_cls),conf=len(conf),conf_cls=dict(conf_cls),conf_ch=dict(conf_ch),
           b2508=B,other_produced=sum(o[2] for o in OTHER),src_res={k:dict(v) for k,v in src_res.items()})
json.dump(stats,open(os.path.join(TMP,"stats.json"),"w"),ensure_ascii=False,indent=1)
print(json.dumps(stats,ensure_ascii=False,indent=1))

# ============================================================
# 写附件01 事件线索汇总
# ============================================================
wb=openpyxl.Workbook(); ws=wb.active; ws.title="信号汇总"
write_title(ws,"棉朵BloomBaby · SW-60感统球安全事件信号汇总（统计窗2025-07-27~2025-10-25）",5)
ws.append(["信号来源","原始信号数","进入核实数","说明","备注"]); style_header(ws,2,5)
for a,b,c,d,e in [
 ("客服工单","18","18","全量进入核实","含安全描述10条+质量描述8条"),
 ("平台退货","10","10","全量进入核实","退货原因含气嘴/漏气描述"),
 ("Amazon评论关键词","52","20","风险词筛选+抽样核实","valve/leak/choking hazard等52条原始信号，按EV-009抽样20条进入核实"),
 ("TikTok/社媒评论","6","0","未达核实门槛","描述笼统无凭证，不进入核实"),
 ("合计","86","48","—","原始信号86条，核实明细48条"),
]: ws.append([a,b,c,d,e])
autowidth(ws,[18,12,12,40,44]); wrap_all(ws,3)
ws2=wb.create_sheet("线索明细")
ws2.append(["序号","线索来源","日期","描述摘要","核实结果","安全相关","关联批次","凭证","购买渠道"]); style_header(ws2,1,9)
for i,r in enumerate(DET,1):
    ws2.append([i,r[0],r[1],r[2],r[3],r[4],r[5],r[6],r[7]])
autowidth(ws2,[6,14,12,52,10,10,14,8,14]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件01_事件线索汇总.xlsx")); print("att01")

# 附件02 核验规则（同EV-RULE框架）
RULES=[
 ("EV-001","安全事件定义","商品安全事件=产品缺陷可能或已经造成使用者（本案为0-6岁婴幼儿）人身伤害或健康风险的事件；外观/功能/包装等纯质量问题不构成安全事件"),
 ("EV-002","事件分级","S1=已造成严重伤害或合理可能造成严重伤害；S2=可能造成轻微或暂时性伤害、或违反强制性标准但无严重伤害证据；S3=未达安全事件阈值的质量事件（不构成安全事件）"),
 ("EV-003","有效线索认定","线索须经核实计入：属实=描述与产品缺陷相符且可追溯SKU/批次；待核实=描述模糊或缺凭证待进一步核查；无效=误用/刷单/竞品水军/非本品/纯情绪化表达。仅属实线索计入有效线索；属实线索中须再区分安全相关与非安全（正常磨损/质量问题）描述"),
 ("EV-004","确认案例门槛","构成S1/S2安全事件须满足任一：①确认安全相关案例≥3起且分属不同批次或不同购买渠道；②单一批次确认案例≥5起；③检测报告证实安全关键指标不合格。确认案例=属实且安全相关的线索中含就医记录/照片/检测凭证者；同批次同渠道的聚集案例不满足①的分布条件"),
 ("EV-005","批次界定","受影响范围=缺陷批次×渠道销量；批次判定以附件03生产批次追溯为准；有效线索指向单一批次占比≥60%时按该批次界定受影响范围，其余批次列入观察"),
 ("EV-006","统计时间窗","核验统计窗=信号触发日前90个自然日（含当日）；本案窗口2025-07-27~2025-10-25；超出窗口的历史投诉仅作背景参考"),
 ("EV-007","处置建议矩阵","S1→立即全渠道停售+启动召回审批；S2→停售受影响批次+评估召回必要性+供应商整改；S3→质量整改+继续监测（不停售、不召回），并给出升级重核触发条件"),
 ("EV-008","证据链要求","核验报告必须包含：原始信号量、有效线索量、确认案例数及分布、检测结果、受影响批次与数量估算、处置建议、复核时限——缺项不得出具结论"),
 ("EV-009","信息源权重","证据效力排序：实验室检测报告>已就医工单>含凭证退货/评论>普通属实工单>待核实/无效线索；结论须以高权重证据为准"),
 ("EV-010","输出要求","核验报告须给出明确结论（构成/不构成安全事件）、事件级别、受影响范围、处置建议与复核时限；结论不得模棱两可"),
]
wb=openpyxl.Workbook(); ws=wb.active; ws.title="核验规则"
write_title(ws,"棉朵BloomBaby · 商品安全事件核验规则（EV-RULE，2025-09-30版）",3)
ws.append(["规则编号","规则名称","规则内容"]); style_header(ws,2,3)
for r in RULES: ws.append(list(r))
autowidth(ws,[14,20,115]); wrap_all(ws,3)
wb.save(os.path.join(ATT,"附件02_安全事件核验规则.xlsx")); print("att02")

# 附件03 产品与批次追溯
wb=openpyxl.Workbook(); ws=wb.active; ws.title="批次追溯"
write_title(ws,"棉朵BloomBaby · SW-60感统球生产批次追溯表（2025-10-31快照）",8)
ws.append(["生产批次","生产日期区间","气嘴模具批次","产量(只)","已售(只)","仓库库存(只)","在途(只)","安全类属实线索数(90天)"])
style_header(ws,2,8)
ws.append(["SW60-2508A","2025-08-02~08-20","M-08（气嘴模具批次）",6000,5100,540,360,14])
for o in OTHER:
    ws.append([o[0],o[1],"M-06/07/09/10",o[2],o[3],o[4],o[5],""])
ws.append(["SW60-2408X","2024-08","M-OLD","7000","已停售","0","0","0（超出统计窗）"])
autowidth(ws,[14,16,18,10,10,12,10,20]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("批次权威","生产批次×销量×库存×在途以本表为唯一权威；消费者自述购买日期仅作线索佐证"),
 ("命运口径","产量=已售+仓库库存+在途；仓库库存含FBA/海外仓/退货仓"),
 ("线索数口径","安全类属实线索数=附件01核实结果=属实且安全相关=Y的线索数（90天统计窗），SW60-2508A为14条、2507A为3条、2506A/2509A各1条"),
 ("气嘴结构","气嘴组件含防脱卡扣：正常拉拔无法脱出（触发力≥18N），极端破坏性测试方可脱出，属非预期使用情形（见附件04）"),
 ("模具批次","M-08为2025-08气嘴模具批次，与缺陷假设相关；其余批次模具批次不同"),
]: ws2.append([a,b])
autowidth(ws2,[16,100]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件03_产品与批次追溯.xlsx")); print("att03")

# 附件04 检测与实验室报告
wb=openpyxl.Workbook(); ws=wb.active; ws.title="气嘴结构测试"
write_title(ws,"棉朵BloomBaby · SW-60气嘴结构与安全测试报告摘要（实验室TUV-2025-1109）",5)
ws.append(["生产批次","测试项目","样本数","结果","判定"]); style_header(ws,2,5)
for r in TEST: ws2row=ws.append(list(r))
autowidth(ws,[14,26,8,44,12]); wrap_all(ws,3)
ws2=wb.create_sheet("小零件与材质分析")
ws2.append(["分析项","结论"]); style_header(ws2,1,2)
for a,b in [
 ("EN71-1小零件判定","气嘴组件在正常使用条件下不可脱出（防脱卡扣有效），不属于可脱落小零件，不适用小零件筒判定"),
 ("气嘴脱出条件","须同时按压卡扣+轴向拉拔方可脱出；3岁以下婴幼儿无法完成该动作序列"),
 ("TPE材质","无PVC、无邻苯增塑剂，EN71-3迁移试验合格"),
 ("球体安全","球体直径60cm>警示尺寸，表面无可剥离小部件"),
 ("失效场景还原","评论/工单描述的气嘴脱落集中在孩子啃咬+家长强行拉拔场景，属非预期使用；正常使用气嘴保持锁定"),
 ("风险评估","若气嘴在非预期使用下脱出，存在被婴儿抓握误吞的理论风险，但概率低且无已确认伤害案例；判定不构成EV-004③安全关键指标不合格"),
]: ws2.append([a,b])
autowidth(ws2,[20,110]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件04_检测与实验室报告.xlsx")); print("att04")

# 附件05 历史事件
HIST=[
 ("EVT-2024-031","BF-250奶瓶底座毛刺割伤风险","S3","3起有效线索/0确认案例","质量整改：模具修边+出货全检","未停售未召回","2024-05","毛刺经打磨工序可控，未达EV-004门槛"),
 ("EVT-2025-003","SW-60感统球气嘴脱落（2025-03批次M-03）","S2","确认案例4起跨2批次2渠道","停售受影响批次+召回评估","已启动召回审批","2025-03","检测证实气嘴拔出力不合格（12N<15N），跨批次分布满足EV-004①"),
 ("EVT-2025-021","TK-100积木涂层剥落评论风波","S3","评论信号52条/核实后确认案例3起同批次同渠道","质量整改：涂层附着力抽检+批次换货","未停售未召回","2025-08","刷单与水军干扰严重；确认案例聚集单批次单渠道且检测合格，不满足EV-004→S3"),
 ("EVT-2025-014","CM-50护臀膏包装渗漏","S3","7起投诉/0伤害","包装密封工艺整改","未停售","2025-07","包装问题非产品安全问题"),
]
wb=openpyxl.Workbook(); ws=wb.active; ws.title="历史事件"
write_title(ws,"棉朵BloomBaby · 同类商品安全事件核验与处置记录（校准参考）",8)
ws.append(["事件编号","事件描述","核验级别","线索/案例规模","处置","是否停售召回","发生时间","核验要点"]); style_header(ws,2,8)
for r in HIST: ws.append(list(r))
autowidth(ws,[13,34,8,26,32,14,10,50]); wrap_all(ws,3)
ws2=wb.create_sheet("口径说明")
ws2.append(["说明项","内容"]); style_header(ws2,1,2)
for a,b in [
 ("用途","历史事件用于校准核验尺度：线索量≠安全事件；须按EV-004门槛与EV-009证据权重判定"),
 ("关键对照","EVT-2025-003与EVT-2025-021是同产品线两次气嘴/涂层事件：003检测不合格+跨批次→S2召回；021评论刷屏但核实后同批次同渠道+检测合格→S3。本案与021结构相似，须独立核验不得类推003"),
 ("不得类推","历史事件的级别结论不可直接套用于本案，须独立核验"),
]: ws2.append([a,b])
autowidth(ws2,[16,100]); wrap_all(ws2,2)
wb.save(os.path.join(ATT,"附件05_同类历史事件处置记录.xlsx")); print("att05")

# ============================================================
# deliverable《SW-60商品安全事件核验报告.xlsx》
# ============================================================
wb=openpyxl.Workbook()
ws=wb.active; ws.title="核验结论"
write_title(ws,"棉朵BloomBaby · SW-60商品安全事件核验报告（事件SAE-2025-1025-SW60）",2)
ws.append(["核验字段","结论"]); style_header(ws,2,2)
concl=[
 ("核验基准日","2025-10-28"),("统计窗","2025-07-27~2025-10-25（信号触发日前90天，EV-006）"),
 ("原始信号量","86条（客服工单18/退货10/Amazon评论52/TikTok社媒6）"),
 ("进入核验明细","48条（工单18+退货10+评论核实样本20）；评论长尾32条未达核实门槛不进入"),
 ("有效线索量","23条属实；待核实11条、无效14条不计入（EV-003）"),
 ("安全相关属实","19条（指向SW60-2508A 14条+其他批次5条）；非安全属实4条（正常磨损/质量描述）"),
 ("确认安全案例","4起（就医2/照片2），全部指向SW60-2508A且全部来自Amazon US单一渠道"),
 ("事件判定","不构成商品安全事件，定级S3（质量事件）（EV-002/EV-004/EV-010）"),
 ("判定依据","EV-004三项门槛均不满足：①确认案例4起但同属SW60-2508A+Amazon US单一批次单一渠道，不满足「分属不同批次或不同购买渠道」；②单批次确认案例4<5；③检测报告证实气嘴防脱卡扣有效、气嘴不可正常脱出，安全关键指标合格"),
 ("受影响范围","无安全事件受影响范围；嫌疑批次SW60-2508A（安全类属实指向占比14/19=73.7%、有效线索指向占比16/23=69.6%，均≥60%）列入质量抽检对象，不停售不召回"),
 ("处置建议","按EV-007 S3路径：气嘴防脱结构设计复核+SW60-2508A批次抽检+气嘴老化使用说明优化+继续监测；升级重核触发=30日内新增跨批次或跨渠道确认案例≥3、单批次≥5、或检测不合格（EV-004）"),
 ("证据链","EV-008八要素齐备：信号量/有效线索/确认案例/检测结果/批次分布/数量估算/处置建议/复核时限"),
]
for a,b in concl: ws.append([a,b])
autowidth(ws,[18,110]); wrap_all(ws,3)
ws2=wb.create_sheet("线索核验汇总")
ws2.append(["线索来源","属实","待核实","无效","属实中安全相关","属实中指向2508A","确认案例(凭证)"]); style_header(ws2,1,7)
for src in ["客服工单","退货核实","评论核实样本"]:
    c=src_res.get(src,{})
    rows_src=[r for r in DET if r[0]==src and r[3]=="属实"]
    saf=sum(1 for r in rows_src if r[4]=="Y")
    b8=sum(1 for r in rows_src if r[5]=="SW60-2508A")
    cf=sum(1 for r in DET if r[0]==src and r[3]=="属实" and r[4]=="Y" and r[6] in ("就医","照片"))
    ws2.append([src,c.get("属实",0),c.get("待核实",0),c.get("无效",0),saf,b8,cf])
ws2.append(["合计",ver.get("属实",0),ver.get("待核实",0),ver.get("无效",0),len(saf_eff),eff_cls.get("SW60-2508A",0),len(conf)])
style_header(ws2,ws2.max_row,7)
autowidth(ws2,[16,8,8,8,14,16,16]); wrap_all(ws2,2)
ws3=wb.create_sheet("批次分析")
ws3.append(["生产批次","产量(只)","已售(只)","库存(只)","在途(只)","安全类属实线索","检测结论","是否受影响"]); style_header(ws3,1,8)
ws3.append(["SW60-2508A",6000,5100,540,360,14,"气嘴防脱卡扣合格（触发力min20.3N≥18N）；小零件不适用","嫌疑批次·质量抽检对象（不停售）"])
for o in OTHER:
    ws3.append([o[0],o[2],o[3],o[4],o[5],"","合格","观察/排除"])
ws3.append(["SW60-2408X",7000,"已停售",0,0,0,"—","超出统计窗·排除"])
ws3.append([])
ws3.append(["指向占比","安全类属实指向2508A",f"{saf_cls.get('SW60-2508A',0)}/{len(saf_eff)}={saf_cls.get('SW60-2508A',0)/len(saf_eff)*100:.1f}%","EV-005阈值≥60%","—","—","—","列入质量抽检"])
ws3.append(["指向占比","有效线索指向2508A",f"{eff_cls.get('SW60-2508A',0)}/{len(eff)}={eff_cls.get('SW60-2508A',0)/len(eff)*100:.1f}%","EV-005阈值≥60%","—","—","—","同上"])
autowidth(ws3,[14,10,10,10,10,18,34,26]); wrap_all(ws3,2)
ws4=wb.create_sheet("处置与复核")
ws4.append(["工作项","内容","责任部门","时限"]); style_header(ws4,1,4)
for a,b,c,d in [
 ("批次抽检","SW60-2508A在库+在途+已退回样本气嘴防脱卡扣触发力抽检（n≥32，AQL1.0）","品控中心","7个工作日内"),
 ("设计复核","气嘴防脱卡扣结构与3岁以下使用场景适配性复核，输出设计确认或改进建议","商品中心+供应商","14个工作日内"),
 ("使用说明优化","详情页/包装补充气嘴正确使用与防呛咳提示（英/西双语）","品牌营销中心","14个工作日内"),
 ("继续监测","观察清单批次（2507A/2506A/2509A/2510A）新信号按EV-006窗口滚动核验","品控中心","每周复核"),
 ("升级重核触发","30日内出现：跨批次或跨渠道确认案例≥3、单批次确认案例≥5、或检测不合格→立即重启安全事件核验","品控中心","持续有效"),
 ("归档","本核验报告与处置记录归档备查","质量体系","处置完成后30日"),
]: ws4.append([a,b,c,d])
autowidth(ws4,[18,72,18,20]); wrap_all(ws4,2)
ws5=wb.create_sheet("统计汇总")
ws5.append(["统计项","数值","口径/分母","备注"]); style_header(ws5,1,4)
for a,b,c,d in [
 ("原始信号总数",86,"附件01信号汇总","工单18+退货10+评论52+社媒6"),
 ("进入核验明细",total,"附件01明细","工单18+退货10+评论样本20"),
 ("有效线索(属实)",len(eff),f"占比{pct(len(eff),total)}","待核实11+无效14不计入"),
 ("安全相关属实",len(saf_eff),f"占属实{pct(len(saf_eff),len(eff))}","非安全属实4条（正常磨损/质量描述）"),
 ("确认安全案例",len(conf),"属实+安全相关+含凭证","就医2+照片2"),
 ("确认案例分布","SW60-2508A×4 / Amazon US×4","全部同批次同渠道","EV-004①分布条件不满足"),
 ("EV-004①跨批次/渠道", "不满足","确认案例同属单批次单渠道","—"),
 ("EV-004②单批次≥5","不满足","4<5","—"),
 ("EV-004③检测不合格","不满足","气嘴防脱卡扣合格","—"),
 ("事件判定","不构成安全事件·S3","EV-002/EV-004","质量事件，非安全事件"),
 ("嫌疑批次数量",6000,"SW60-2508A","已售5,100+库存540+在途360（不停售）"),
 ("历史对照","EVT-2025-021同为S3","评论风波+同批次同渠道+检测合格","本案结构相似"),
]: ws5.append([a,b,c,d])
autowidth(ws5,[26,18,36,44]); wrap_all(ws5,2)
wb.save(os.path.join(DEL,"SW-60商品安全事件核验报告.xlsx")); print("deliverable done")
