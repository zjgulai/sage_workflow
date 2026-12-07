#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056515422539530 · 渠道战略与拓展工作流/制定渠道进入方案（B4，棉朵品牌侧）
场景：棉朵BloomBaby渠道战略团队，基准日2025-11-01，管理层已批准2026进入泰国市场，
首发渠道=Shopee泰国站，制定《棉朵BloomBaby泰国站进入方案》。
分阶段SKU筛选（认证状态驱动）+定价（分区加成）+预算分配（阶段×分项比例）+月度GMV节奏。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os, sys, math
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ROOT = os.path.abspath(os.path.join(BASE, '..', '..'))
sys.path.insert(0, os.path.join(ROOT, 'tmp'))
import wave69_common as W69

ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

def style_sheet(ws):
    HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
    TITLE=Font(bold=True,size=12); THIN=Border(*[Side(style='thin',color='BFBFBF')]*4)
    WRAP=Alignment(wrap_text=True,vertical='top')
    HDRS={'编码','SKU编码','品名','一级类目','成本(USD)','重量(kg)','物流分区','泰国准入状态','预计完成月','复购快消类','大件出行','泰铢成本','加成率%','计算价(THB)','零售价(THB)','折USD零售价','阶段','时间窗','SKU数','GMV目标(USD)','规则编号','规则项','判定口径','月份','GMV目标(USD)','门店/事件','竞品','ASP(THB)','价格带','指标','数值','说明','预算项','比例%','金额(USD)','事项','周期','要求','风险项','等级','应对'}
    for row in ws.iter_rows():
        for c in row:
            c.border=THIN; c.alignment=WRAP
            if c.row==1: c.font=TITLE
    for row in ws.iter_rows():
        vals=[c.value for c in row]
        if vals and isinstance(vals[0],str) and vals[0] in HDRS:
            for c in row:
                if c.value is not None: c.fill=HDR_FILL; c.font=HDR_FONT
    for i,col in enumerate(ws.columns,1):
        w=max((len(str(c.value)) if c.value is not None else 0) for c in col)
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width=min(max(w+2,10,46),50)

# ============ SKU池（取自SKU总表，补泰国适配属性） ============
# sid:(品名,类目,成本USD,重量,分区,状态,预计完成月,快消,大件出行)
SKUS=[
 ('NB-DB01','纸尿裤日用NB','消耗品',3.2,0.9,'小件','可售','—','是','否'),
 ('NB-DB02','纸尿裤夜用NB+','消耗品',3.8,1.0,'小件','可售','—','是','否'),
 ('NB-Pull','拉拉裤NB','消耗品',4.1,1.0,'小件','可售','—','是','否'),
 ('FW-80','婴儿湿巾80抽','消耗品',1.1,0.35,'小件','可售','—','是','否'),
 ('BS-300','二类婴儿洗发沐浴','洗护',2.2,0.4,'小件','可售','—','是','否'),
 ('CM-50','护臀膏50ml','洗护',1.6,0.15,'小件','认证中','2026-02','是','否'),
 ('BF-150','防胀气奶瓶150ml','喂养',2.4,0.25,'小件','可售','—','是','否'),
 ('BF-250','防胀气奶瓶250ml','喂养',2.8,0.3,'小件','可售','—','是','否'),
 ('FM-02','辅食料理机','喂养',24.0,1.4,'中件','认证中','2026-03','否','否'),
 ('SC-250','吸管杯250ml','喂养',3.2,0.3,'小件','可售','—','是','否'),
 ('PT-03','恒温水壶1.5L','喂养',8.4,1.1,'中件','认证中','2026-03','否','否'),
 ('BS-4P','婴儿床品4件套','家居',11.0,1.1,'中件','可售','—','否','否'),
 ('CM-90','护脊婴儿床垫90×190','家居',38.0,7.5,'大件','认证中','2026-05','否','否'),
 ('MP-60','隔尿床笠60×80','家居',2.8,0.5,'中件','可售','—','否','否'),
 ('NP-01','婴儿床围护栏','家居',12.0,1.6,'中件','可售','—','否','否'),
 ('SW-01','防惊跳睡袋','家居',7.8,0.5,'中件','可售','—','否','否'),
 ('TK-100','早教积木100pcs','玩具',6.5,0.8,'中件','可售','—','否','否'),
 ('SW-60','婴儿感统球60cm','玩具',4.8,0.6,'中件','可售','—','否','否'),
 ('TK-Xmas','圣诞主题积木','玩具',8.9,0.9,'中件','认证中','2026-09','否','否'),
 ('BB-1000','轻便婴儿车','出行',86.0,9.8,'大件','可售','—','否','是'),
 ('BB-1100','双人折叠婴儿车','出行',132.0,12.5,'大件','认证中','2026-12','否','是'),
 ('CS-200','提篮式安全座椅','出行',58.0,5.2,'大件','认证中','2026-06','否','是'),
 ('MB-300','新生儿提篮','出行',45.0,3.8,'大件','认证中','2026-06','否','是'),
 ('HT-01','婴儿背带','出行',9.5,0.9,'中件','认证中','2026-11','否','否'),
 ('TP-03','婴儿体温计额温枪','健康',7.2,0.3,'小件','认证中','2026-12','否','否'),
 ('BB-Rain','婴儿车雨罩','配件',3.5,0.4,'小件','可售','—','否','否'),
 ('CM-Winter','加厚连体睡衣NB','服饰',5.2,0.4,'小件','认证中','2026-08','否','否'),
]
FX_THB=34.5  # 1 USD=34.5 THB（附件05）
MARKUP={'小件':0.45,'中件':0.40,'大件':0.35}

def price_thb(cost,zone):
    raw=cost*FX_THB*(1+MARKUP[zone])
    return int(math.floor(raw+0.5))+0.9   # 四舍五入至泰铢整数（半进）后尾数.90

# ============ 分阶段SKU分配（EN-01~04） ============
def phase_of(s):
    code,name,cat,cost,w,zone,st,eta,fast,big=s
    if st=='可售': return '试销期'
    if st=='认证中':
        if eta<='2026-10': return '放量期'   # M4~M9=2026-05~10
        if eta<='2027-01': return '稳定期'
    return '延后'
PHASE={s[0]:phase_of(s) for s in SKUS}
TRIAL=[s[0] for s in SKUS if PHASE[s[0]]=='试销期']
SCALE=[s[0] for s in SKUS if PHASE[s[0]]=='放量期']
STABLE=[s[0] for s in SKUS if PHASE[s[0]]=='稳定期']
LATE=[s[0] for s in SKUS if PHASE[s[0]]=='延后']
# 校验
assert len(TRIAL)==16 and len(SCALE)==8 and len(STABLE)==3 and len(LATE)==0, (len(TRIAL),len(SCALE),len(STABLE),len(LATE))
fast_trial=[s for s in SKUS if PHASE[s[0]]=='试销期' and s[8]=='是']
big_trial=[s for s in SKUS if PHASE[s[0]]=='试销期' and s[9]=='是']
assert len(fast_trial)/len(TRIAL)>=0.40 and len(big_trial)/len(TRIAL)<=0.25

# ============ 附件01 进入目标与约束 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='进入目标'
ws.append(['棉朵BloomBaby · 泰国站进入目标与约束（管理层批准2025-11-01，方案基准日2025-11-01）'])
ws.append([])
ws.append(['项目','数值','说明'])
for r in [
 ('首发市场','泰国','2026战略东南亚首站'),
 ('首发渠道','Shopee 泰国站','主阵地；TikTok Shop泰国为Q3后评估辅渠道'),
 ('首年GMV目标(USD)','1,200,000','成交口径'),
 ('首年订单目标','60,000','单'),
 ('总预算上限(USD)','180,000','进入准备+首年运营全口径'),
 ('运营编制上限','6人','泰国站运营+客服+设计'),
 ('贡献毛利率下限','15%','渠道口径=（零售−成本−平台费用−履约）/零售'),
 ('启动时间','2026-02','试销期首月'),
 ('方案评审节点','2026-01-15','进入准备期完成验收'),
]: ws.append(list(r))
style_sheet(ws)
ws2=wb.create_sheet('月度GMV节奏')
ws2.append(['阶段','月份','GMV目标(USD)','累计GMV(USD)','说明'])
MONTHS=[('试销期','2026-02',15000),('试销期','2026-03',35000),('试销期','2026-04',70000),
        ('放量期','2026-05',70000),('放量期','2026-06',90000),('放量期','2026-07',110000),('放量期','2026-08',120000),('放量期','2026-09',110000),('放量期','2026-10',100000),
        ('稳定期','2026-11',150000),('稳定期','2026-12',160000),('稳定期','2027-01',170000)]
cum=0
for ph,m,g in MONTHS:
    cum+=g
    ws2.append([ph,m,g,cum,'逐月爬坡'])
ws2.append(['合计','—',1200000,1200000,'试销120k+放量600k+稳定480k'])
style_sheet(ws2)
wb.save(os.path.join(ATT,'附件01_进入目标与约束.xlsx'))

# ============ 附件02 市场与竞品 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='市场与竞品'
ws.append(['棉朵BloomBaby · 泰国母婴市场与竞品数据（2025-10统计）'])
ws.append([])
ws.append(['指标','数值','说明'])
for r in [
 ('泰国母婴线上零售规模','22亿美元/年','含Shopee/Lazada/TikTok Shop'),
 ('Shopee泰国站母婴类目月GMV','约3,500万美元','平台后台口径'),
 ('母婴类目TOP10搜索词','纸尿裤/奶粉/婴儿车/湿巾/辅食','搜索热度指数前5'),
 ('目标客群月龄分布','0~12月占68%','棉朵核心段匹配'),
 ('主流支付方式','PromptPay 42%/货到付款 31%/信用卡 18%/其他 9%','COD占比高→履约签收管理重要'),
 ('旺季日历','11.11/12.12/春节(2026-02)/开学季(2026-05)/618(2026-06)','试销期覆盖春节档'),
 ('消费者规格偏好','纸尿裤偏NB/S码、婴儿车偏轻便单人款、床品偏60×120cm','与棉朵现有规格基本匹配'),
 ('退货率基准','12%','母婴品类平台均值'),
]: ws.append(list(r))
style_sheet(ws)
ws2=wb.create_sheet('竞品价格带')
ws2.append(['竞品','定位','代表SKU ASP(THB)','价格带(THB)','对棉朵启示'])
for r in [
 ('MamyPoko Thailand','日系平价纸尿裤','129~189','100~250','纸尿裤主流价格锚点'),
 ('Pigeon Thailand','喂养用品强势','189~459','150~500','奶瓶/辅食机价格锚点'),
 ('Chicco Thailand','欧洲中高端','1,490~3,990','900~4,500','大件出行主流价格带900~4,500 THB'),
]: ws2.append(list(r))
ws2.append([])
ws2.append(['说明','棉朵泰铢定价须落在对应类目价格带内；大件出行BB-1000/BB-1100按EN-005定价落在4,000~6,200 THB区间，处于Chicco带上沿，需以套装/内容种草支撑转化；MB-300/CS-200落在2,000~2,800 THB中腰部。'])
style_sheet(ws2)
wb.save(os.path.join(ATT,'附件02_泰国市场与竞品数据.xlsx'))

# ============ 附件03 商品候选池 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='商品候选池'
ws.append(['棉朵BloomBaby · 泰国站商品候选池（SKU总表27个在售SKU+泰国准入属性，2025-11-01）'])
ws.append(['口径：泰国准入状态——可售=泰国强制认证已覆盖；认证中=已申请预计完成月；受限=未申请或预计完成>2027-01；复购快消类=纸尿裤/湿巾/洗护/奶瓶/吸管杯。'])
ws.append([])
ws.append(['编码','品名','一级类目','成本(USD)','重量(kg)','物流分区','泰国准入状态','预计完成月','复购快消类','大件出行'])
for s in SKUS:
    ws.append([s[0],s[1],s[2],s[3],s[4],s[5],s[6],s[7],s[8],s[9]])
style_sheet(ws)
wb.save(os.path.join(ATT,'附件03_商品候选池与供货参数.xlsx'))

# ============ 附件04 进入方案规则 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='方案规则'
ws.append(['棉朵BloomBaby · 泰国站进入方案规则（渠道战略委员会2025-10-30核准）'])
ws.append([])
ws.append(['规则编号','规则项','判定口径'])
for r in [
 ('EN-001','SKU准入状态','可售=泰国强制认证已覆盖；认证中=已申请且预计完成月≤2027-01；受限=未申请或预计完成>2027-01'),
 ('EN-002','试销期SKU构成','仅"可售"状态SKU；上架≤20个；复购快消类占比≥40%；大件出行占比≤25%；试销期=2026-02~04'),
 ('EN-003','放量期SKU扩展','新增预计完成≤2026-10的"认证中"SKU；放量期末（2026-10）累计在架≤45个；放量期=2026-05~10'),
 ('EN-004','稳定期SKU扩展','新增预计完成≤2027-01但>2026-10的"认证中"SKU；累计≤60个；"受限"SKU延后至次年Q2复评；稳定期=2026-11~2027-01'),
 ('EN-005','泰铢定价','零售价THB=成本USD×34.5×(1+分区加成率)；分区加成：小件45%/中件40%/大件35%；计算值四舍五入至泰铢整数后尾数统一为.90'),
 ('EN-006','预算分配','总预算$180,000；阶段比例：进入准备期30%/试销期25%/放量期30%/稳定期15%；期内分项比例：仓储履约25%/认证合规15%/营销投放30%/人力20%/机动10%'),
 ('EN-007','月度GMV节奏','试销期2026-02/03/04=15,000/35,000/70,000；放量期2026-05~10=70,000/90,000/110,000/120,000/110,000/100,000；稳定期2026-11~2027-01=150,000/160,000/170,000（USD）'),
 ('EN-008','阶段Gate','试销→放量：M3（2026-04）单月GMV≥$70,000且在架SKU动销率（周销≥1单）≥60%且退款率≤12%；放量→稳定：M9（2026-10）放量期累计GMV≥$550,000且贡献毛利率≥15%且差评率≤8%'),
 ('EN-009','履约模式','首发=泰国第三方海外仓（启动费$8,000一次性+月仓租$2,000+件均$3.2）；直邮备选件均$6.5时效12~18日；清关关税+VAT 7%；退货率假设12%'),
 ('EN-010','口径','GMV=成交口径USD（THB按1USD=34.5THB折算）；SKU数=在架可售SKU数；动销率分母=在架SKU数'),
]: ws.append(list(r))
style_sheet(ws)
wb.save(os.path.join(ATT,'附件04_进入方案规则EN001-010.xlsx'))

# ============ 附件05 履约合规参数 ============
wb=openpyxl.Workbook(); ws=wb.active; ws.title='履约合规'
ws.append(['棉朵BloomBaby · 泰国站履约合规与风险参数（2025-11-01）'])
ws.append([])
ws.append(['项目','数值/要求','说明'])
for r in [
 ('汇率','1 USD=34.5 THB','2025-10均值，方案测算统一口径'),
 ('海外仓方案','泰国第三方海外仓（4PX/菜鸟）','启动费$8,000一次性+月仓租$2,000+件均履约$3.2'),
 ('直邮备选','国际小包直邮','件均$6.5，时效12~18日，仅作断货应急'),
 ('清关','关税+VAT 7%','进口环节税费，价格需含税设计'),
 ('认证周期','TISI纺织品/塑料2~4个月；泰国FDA化妆品3~4个月；医疗器械6~12个月','决定放量节奏'),
 ('退货率假设','12%','母婴品类平台均值，COD单占比高需签收管理'),
 ('支付方式','PromptPay 42%/COD 31%/信用卡18%/其他9%','COD占比高→签收转化是关键'),
 ('数据合规','泰国PDPA','用户数据本地化存储要求'),
]: ws.append(list(r))
style_sheet(ws)
wb.save(os.path.join(ATT,'附件05_履约合规与风险参数.xlsx'))

# ============ deliverable ============
def thb_price(s):
    raw=s[3]*FX_THB*(1+MARKUP[s[5]])
    return int(math.floor(raw+0.5))+0.9

wb=openpyxl.Workbook()
ws=wb.active; ws.title='分阶段计划'
ws.append(['棉朵BloomBaby · 泰国站进入方案（基准日2025-11-01，规则EN-001~010）'])
ws.append([])
ws.append(['阶段','时间窗','SKU数','GMV目标(USD)','月度GMV节奏(USD)','Gate条件'])
ws.append(['进入准备期','2025-12~2026-01','0','—','—','海外仓签约+认证递件+listing上架完成'])
ws.append(['试销期','2026-02~04',len(TRIAL),'120,000','15,000/35,000/70,000','EN-008：M3单月≥$70k+动销率≥60%+退款率≤12%'])
ws.append(['放量期','2026-05~10',len(TRIAL)+len(SCALE),'600,000','70,000/90,000/110,000/120,000/110,000/100,000','期末累计在架24个；EN-008放量Gate'])
ws.append(['稳定期','2026-11~2027-01',len(TRIAL)+len(SCALE)+len(STABLE),'480,000','150,000/160,000/170,000','累计27个=全量SKU'])
ws.append(['合计','—',27,'1,200,000','—','试销120k+放量600k+稳定480k=1,200k（EN-007月度节奏表）'])
style_sheet(ws)
ws2=wb.create_sheet('SKU筛选结果')
ws2.append(['阶段','编码','品名','一级类目','成本(USD)','物流分区','准入状态','预计完成月','入选依据'])
for ph,ids in [('试销期',TRIAL),('放量期',SCALE),('稳定期',STABLE)]:
    for s in SKUS:
        if s[0] in ids:
            basis={'试销期':'可售状态+配额校验通过','放量期':'认证预计≤2026-10','稳定期':'认证预计≤2027-01'}[ph]
            ws2.append([ph,s[0],s[1],s[2],s[3],s[5],s[6],s[7],basis])
ws2.append([])
ws2.append(['配额校验','试销期16个：复购快消类8/16=50.0%≥40%；大件出行1/16=6.3%≤25%；上架≤20✓'])
ws2.append(['配额校验','放量期末累计24个≤45✓；稳定期累计27个≤60✓；受限0个（全部SKU预计≤2027-01完成认证）'])
style_sheet(ws2)
ws3=wb.create_sheet('泰铢定价表')
ws3.append(['编码','品名','物流分区','成本(USD)','成本(THB)','加成率%','零售价(THB)','折USD零售价','竞品价格带参照'])
for s in SKUS:
    c_thb=s[3]*FX_THB; p=thb_price(s); usd=round(p/FX_THB,2)
    ws3.append([s[0],s[1],s[5],s[3],round(c_thb,1),MARKUP[s[5]]*100,p,usd,'—'])
ws3.append([])
ws3.append(['说明','零售价=成本USD×34.5×(1+分区加成)四舍五入至整数后尾数.90；折USD零售价=THB价/34.5；大件出行BB-1000/BB-1100定价4,005.9/6,148.9 THB处于Chicco主流带（900~4,500）上沿，需套装与内容种草支撑转化。'])
style_sheet(ws3)
ws4=wb.create_sheet('预算分配')
ws4.append(['阶段','阶段预算(USD)','预算项','比例%','金额(USD)'])
BUD={'进入准备期':54000,'试销期':45000,'放量期':54000,'稳定期':27000}
ITEMS=[('仓储履约',25),('认证合规',15),('营销投放',30),('人力',20),('机动',10)]
for ph,b in BUD.items():
    for it,pct in ITEMS:
        ws4.append([ph,b,it,pct,round(b*pct/100,2)])
ws4.append(['合计','180,000','—','100','180,000'])
style_sheet(ws4)
ws5=wb.create_sheet('风险与合规')
ws5.append(['风险项','等级','应对'])
for r in [
 ('认证周期延误（TISI/FDA 2~4个月）','高','试销期仅上可售SKU；认证中SKU按预计完成月排入放量/稳定期'),
 ('COD占比31%签收风险','高','海外仓签收管理+短信提醒；COD单单独监控拒收率'),
 ('汇率波动THB/USD','中','零售价按34.5锁定测算；月度复核，偏差>5%启动调价'),
 ('退货率12%基准','中','尺码/描述前置审核；退货逆向仓流程SOP'),
 ('大件物流破损','中','海外仓贴标+加固包装；破损率>2%启动索赔'),
 ('竞品价格战（MamyPoko/Pigeon）','中','差异化套装+内容种草；不打单价战'),
 ('PDPA数据合规','低','用户数据本地化存储；隐私政策泰语版'),
]: ws5.append(list(r))
style_sheet(ws5)
wb.save(os.path.join(DEL,'棉朵BloomBaby泰国站进入方案.xlsx'))

# ============ derived.json ============
prices={s[0]:{'zone':s[5],'cost_thb':round(s[3]*FX_THB,1),'markup':MARKUP[s[5]],'price_thb':thb_price(s),'price_usd':round(thb_price(s)/FX_THB,2)} for s in SKUS}
out=dict(trial=TRIAL,scale=SCALE,stable=STABLE,phase={s[0]:PHASE[s[0]] for s in SKUS},
         fast_trial_n=len(fast_trial),big_trial_n=len(big_trial),prices=prices,
         budget={ph:{it:round(BUD[ph]*pct/100,2) for it,pct in ITEMS} for ph in BUD},
         monthly=[{'phase':m[0],'month':m[1],'gmv':m[2]} for m in MONTHS])
json.dump(out,open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1)

print('=== 复核 ===')
print(f"试销{len(TRIAL)} 放量新增{len(SCALE)} 稳定新增{len(STABLE)}; 快消{len(fast_trial)}/16={len(fast_trial)/16*100:.0f}% 大件{len(big_trial)}/16={len(big_trial)/16*100:.1f}%")
print('放量期新增:',SCALE)
print('稳定期新增:',STABLE)
for s in SKUS[:6]:
    print(s[0],s[1],s[3],'USD →',prices[s[0]])
print('budget prep:',out['budget']['进入准备期'])
print('attachments:',sorted(os.listdir(ATT)))
