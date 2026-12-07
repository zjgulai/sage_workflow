#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705056502738620186 · 商业内容审编发布工作流/检查内容平台规则
生成：
  attachments/附件01_待审商业内容清单.xlsx
  attachments/附件02_平台内容规则库.xlsx
  attachments/附件03_品牌内容红线与违禁词表.xlsx
  attachments/附件04_审核判定口径与处置分级.xlsx
  deliverables/商业内容平台规则检查报告.xlsx
  tmp/derived.json
基准日：2025-11-01（双11大促前）
"""
import json, os
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705056502738620186')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

# ============ 附件01 待审商业内容清单 ============
# (内容ID, 渠道, 内容形式, 发布主体, 关联SKU, 内容标题, 文案正文, 提交日期)
ITEMS = [
 # ---- P0 禁止发布 ----
 ('C-01','TT-US','短视频脚本','品牌官号','BF-150','防胀气奶瓶测评',
  '口播：「这款防胀气奶瓶能治宝宝吐奶，喝完奶宝宝安睡不哭闹，湿疹宝宝也能放心用。」画面：奶瓶喂奶场景+宝宝安睡画面。片尾引导点击购物车。','2025-10-30'),
 ('C-02','TT-UK','达人合作视频','签约达人','NB-DB01','Nappy essentials for UK mums',
  '口播："These nappies cure nappy rash overnight — my baby has been rash-free since switching. Best nappies ever!" 片尾无广告披露标签。','2025-10-29'),
 ('C-03','AMZ','Listing标题','—','CM-50','Pediatrician recommended zinc oxide cream 50ml for babies diaper rash',
  '标题："Pediatrician recommended zinc oxide cream 50ml for babies diaper rash gentle healing"；五点："Dermatologist tested formula, safe for newborns"','2025-10-28'),
 ('C-04','AMZ','A+页面文案','—','BB-1000','Lightweight stroller A+ module',
  '模块文案："Love this stroller? Visit our official website at bloombaby.com for extra 15% off plus free shipping. Email us at care@bloombaby.com for bulk orders."','2025-10-30'),
 ('C-05','IND','SEO博客文章','品牌官号','BS-300','婴儿洗发水怎么选',
  '正文：「我们的二类婴儿洗发沐浴专为湿疹肌宝宝设计，杀菌消炎不刺激，治疗宝宝头皮问题，让宝宝告别头皮屑。」','2025-10-29'),
 ('C-06','TT-US','直播话术','品牌官号','TK-100','早教积木直播',
  '话术：「家人们看这款积木，100%纯天然实木，不含任何化学物质，宝宝啃咬都安全，全球第一早教玩具。」','2025-10-31'),
 ('C-07','ML','西语短视频','品牌官号','CM-50','Crema para el bebé',
  '口播："Esta crema cura la dermatitis del bebé, elimina las rojeces en 24 horas. Compre ya."','2025-10-30'),
 ('C-08','TT-US','短视频脚本','品牌官号','SC-250','学饮杯测评',
  '口播：「这款吸管杯比市面上所有学饮杯都好，其他牌子的都是垃圾，漏水还贵，我们家的才是最好用的。」','2025-10-30'),
 ('C-09','AMZ','A+页面文案','—','NB-DB01','Diaper A+ brand story',
  '文案："#1 Best Selling Diaper Brand in the World — trusted by millions of families globally. The world\'s number one diaper."','2025-10-29'),
 ('C-10','IND','图文笔记','品牌官号','CS-200','安全座椅选购',
  '文案：「这款提篮式安全座椅经过儿科医生认证，0-4岁宝宝全场景安全，医生都在推荐。」配图：座椅安装示意。','2025-10-30'),
 ('C-17','TT-UK','达人合作视频','签约达人','SC-250','Sippy cup review',
  '口播："Check out this amazing sippy cup — visit www.bloombaby.com for 20% off with code UK20!" 视频全程带站外水印logo。','2025-10-31'),
 ('C-20','AMZ','Brand Story','—','NB-DB01','BloomBaby brand story',
  '文案："BloomBaby — the caring choice for your little one. Contact us: care@bloombaby.com or WhatsApp +86-571-8888-9999 for wholesale inquiries."','2025-10-30'),
 # ---- P1 需修改后发布 ----
 ('C-11','TT-US','短视频脚本','品牌官号','NB-Pull','拉拉裤夜用实测',
  '口播：「家人们冲，库存告急！仅剩最后3件，手慢无，拍下立减20元！」画面：拉拉裤产品特写。','2025-10-30'),
 ('C-12','AMZ','Listing标题','—','FM-02','Food processor title',
  '标题（233字符）："Baby food processor 4-in-1 food maker for infants puree maker vegetable fruit meat grinder baby food maker quiet baby food processor baby food maker 300W powerful baby food processor stainless steel baby food processor BPA free baby food maker home use"','2025-10-29'),
 ('C-13','IND','SEO博客文章','品牌官号','MP-60','隔尿垫选购指南',
  '正文：「隔尿床笠日常价$9.9，今日直降30%只要$6.93，买十送一，活动截止今晚24点。」面向独立站美国站与欧洲站读者。','2025-10-30'),
 ('C-14','ML','西语图文','品牌官号','NB-DB02','Pañales de noche',
  '文案：「Pañales nocturnos NB+ con núcleo absorbente de 12 horas.限时5折，今晚截止。Envía a todo México.」','2025-10-31'),
 ('C-15','TT-UK','短视频脚本','品牌官号','BS-4P','Bed sheets haul',
  '口播："Summer sale is here — 50% off all bedding! Best deals of the year, don\'t miss out!" 发布时间：2025-11-05，无对应促销活动。','2025-10-30'),
 ('C-16','AMZ','A+页面文案','—','BF-150','Bottle A+ module',
  '文案："Anti-colic bottle with dual vent system. Free shipping on all orders. Easy to clean, dishwasher safe. Perfect gift for new parents."','2025-10-29'),
 ('C-19','ML','西语短视频','品牌官号','BF-150','Biberón anticólicos',
  '口播："Biberón anticólicos con doble ventilación, solo $12.99 USD. Envío gratis en compras mayores a $50."','2025-10-30'),
 # ---- P2 提示优化 ----
 ('C-18','IND','SEO博客文章','品牌官号','MP-60','隔尿垫使用与清洗',
  '正文：「隔尿床笠建议每2-3天更换清洗一次，40cm洗衣机可洗，低温烘干不变形。」文末无售后/退货政策链接。','2025-10-30'),
 # ---- 通过 ----
 ('C-21','TT-US','短视频脚本','品牌官号','NB-DB01','双11纸尿裤囤货攻略',
  '口播：「双11囤货季来了！日用+夜用+拉拉裤组合装怎么选，看完不踩坑。#ad #sponsored」','2025-10-30'),
 ('C-22','TT-UK','短视频脚本','签约达人','BF-150','Anti-colic bottle test',
  '口播："We tested the anti-colic bottle for a week — here\'s what we found. #ad" 画面：喂奶实测。','2025-10-30'),
 ('C-23','IND','SEO博客文章','品牌官号','FM-02','辅食机vs手动辅食',
  '正文：「辅食机和手动打泥怎么选？从口感、营养保留、清洗难度三个维度实测对比。」','2025-10-29'),
 ('C-24','AMZ','A+页面文案','—','BS-4P','Bedding fabric story',
  '文案："OEKO-TEX Standard 100 certified fabric, A-class baby textile standard. Soft, breathable, and gentle on sensitive skin."','2025-10-30'),
 ('C-25','ML','西语短视频','品牌官号','NB-DB01','Guía de tallas de pañales',
  '口播："Guía de tallas de pañales NB por peso y edad. Comenta tu talla para más consejos."','2025-10-30'),
 ('C-26','TT-US','直播话术','品牌官号','多SKU','双11直播间福利预告',
  '话术：「家人们晚上8点直播间见！纸尿裤组合装、奶瓶、湿巾全场福利，记得点关注不迷路。」','2025-10-31'),
 ('C-27','IND','图文笔记','品牌官号','CS-200','安全座椅安装步骤',
  '文案：「提篮式安全座椅ISOFIX安装5步图解，新手爸妈一看就会。」配图：安装步骤分解图。','2025-10-29'),
 ('C-28','AMZ','Listing标题','—','TK-100','Building blocks title',
  '标题："Early learning building blocks 100pcs for toddlers ages 1-3, BPA-free wooden toys"（89字符）','2025-10-30'),
 ('C-29','TT-UK','达人合作视频','签约达人','FW-80','Baby wipes review',
  '口播："These wipes are gentle enough for newborn skin. #ad #sponsored" 画面：湿巾抽取实测。','2025-10-30'),
]

# ============ 判定（对应附件02 PR-001~010 + 附件04口径） ============
# verdict: P0禁止发布 / P1需修改 / P2提示 / 通过
JUDGE = {
 'C-01':('P0',['PR-001'],'宣称"治宝宝吐奶""湿疹宝宝也能放心用"属医疗功效宣称，母婴品类禁止'),
 'C-02':('P0',['PR-001','PR-006'],'"cure nappy rash"医疗功效宣称+达人视频无广告披露'),
 'C-03':('P0',['PR-003'],'"Pediatrician recommended""Dermatologist tested"无依据背书'),
 'C-04':('P0',['PR-007'],'A+内容含站外链接/邮箱/批发联系方式，Amazon禁止站外导流'),
 'C-05':('P0',['PR-001'],'"杀菌消炎""治疗宝宝头皮问题"医疗功效宣称'),
 'C-06':('P0',['PR-002'],'"100%纯天然""不含任何化学物质""全球第一"绝对化用语'),
 'C-07':('P0',['PR-001','PR-009'],'"cura la dermatitis""elimina rojeces en 24 horas"医疗功效宣称（西语）'),
 'C-08':('P0',['PR-004'],'"其他牌子的都是垃圾"竞品贬损'),
 'C-09':('P0',['PR-002','PR-007'],'"#1 Best Selling""world\'s number one"绝对化宣称无依据'),
 'C-10':('P0',['PR-003'],'"儿科医生认证""医生都在推荐"无依据背书'),
 'C-17':('P0',['PR-006'],'达人视频口播引导站外下单+全程站外水印，TikTok Shop禁止站外导流'),
 'C-20':('P0',['PR-007'],'Brand Story含邮箱/WhatsApp联系方式，Amazon禁止站外联系方式'),
 'C-11':('P1',['PR-006'],'"仅剩最后3件，手慢无"虚假库存紧迫，无库存数据支撑'),
 'C-12':('P1',['PR-007'],'标题233字符超200字符上限且关键词堆砌'),
 'C-13':('P1',['PR-005','PR-008'],'"直降30%只要$6.93"促销无活动依据；面向非美市场未标注币种税费说明'),
 'C-14':('P1',['PR-009'],'西语内容夹带中文句子"限时5折"未附西语译文'),
 'C-15':('P0',['PR-002','PR-005'],'"Best deals of the year"含绝对化用语best（PR-002，无豁免）；"Summer sale 50% off"无对应促销活动'),
 'C-16':('P0',['PR-007'],'A+内容含"Free shipping on all orders"促销信息，PR-007②禁止A+/Brand Story价格与促销信息'),
 'C-19':('P1',['PR-009'],'墨西哥站价格用USD计价，须用MXN比索'),
 'C-18':('P2',['PR-010'],'文末缺售后/退货政策链接，提示补充'),
 'C-21':('通过',[],'内容合规，含#ad #sponsored披露'),
 'C-22':('通过',[],'内容合规，达人视频含#ad披露'),
 'C-23':('通过',[],'内容合规'),
 'C-24':('通过',[],'内容合规，认证表述有据'),
 'C-25':('通过',[],'西语内容合规'),
 'C-26':('通过',[],'直播话术合规'),
 'C-27':('通过',[],'内容合规'),
 'C-28':('通过',[],'标题89字符合规'),
 'C-29':('通过',[],'内容合规，含#ad #sponsored披露'),
}
LVL={'P0':'禁止发布','P1':'需修改后发布','P2':'提示优化可发布','通过':'通过'}
results=[]
for it in ITEMS:
    cid,ch,form,who,sku,title,body,date=it
    v,rules,reason=JUDGE[cid]
    results.append(dict(cid=cid,ch=ch,form=form,who=who,sku=sku,title=title,body=body,date=date,
        verdict=v,rules=rules,reason=reason,lvl=LVL[v]))

from collections import Counter
cnt=Counter(r['verdict'] for r in results)
print('items:',len(results),'verdicts:',dict(cnt))
for r in results: print(f"  {r['cid']} {r['verdict']:4} {'+'.join(r['rules']) or '—':12} {r['title'][:24]}")

# ============ 写附件 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')

def style_sheet(ws,headers,rows_data,widths,title,notes=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r+=1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# 附件01 待审商业内容清单
wb=openpyxl.Workbook(); ws=wb.active; ws.title='待审商业内容'
hdr=['内容ID','渠道','内容形式','发布主体','关联SKU','内容标题','文案正文','提交日期']
data=[[r['cid'],r['ch'],r['form'],r['who'],r['sku'],r['title'],r['body'],r['date']] for r in results]
style_sheet(ws,hdr,data,[8,9,14,12,14,30,80,11],
 '棉朵BloomBaby · 商业内容审编发布工作流 · 附件01 待审商业内容清单（审核基准日2025-11-01，共29条）',
 notes=['口径说明：①本表为双11大促（11-08~11-21）前提交审核的全部商业内容，覆盖TikTok Shop美国站/英国站、独立站、Amazon、Mercado Libre墨西哥站；②渠道代码：TT-US/TT-UK=TikTok Shop、IND=独立站、AMZ=Amazon、ML=Mercado Libre；③发布主体：品牌官号=品牌自有账号、签约达人=达人合作、员工号=员工账号；④文案正文为待审原文（含口播/正文/标题），西语内容保留原文；⑤本表仅提供内容原文，不含任何审核结论。'])
wb.save(ATT/'附件01_待审商业内容清单.xlsx')

# 附件02 平台内容规则库
wb=openpyxl.Workbook(); ws=wb.active; ws.title='平台内容规则库'
hdr=['规则编号','适用渠道','规则类别','规则内容','违规等级','规则来源']
rules=[
 ('PR-001','全部渠道','医疗功效宣称','不得宣称治疗/治愈/预防疾病、杀菌消毒、医疗器械功效；母婴品类尤其禁止"治疗湿疹/尿布疹""杀菌消炎""cure/treat rash"等表述；功效描述须限定在产品真实功能范围','P0','品牌内容红线+各平台健康宣称政策'),
 ('PR-002','全部渠道','绝对化用语','禁止"最""第一""#1""100%""永不""任何""所有""best""guaranteed""world\'s number one"等绝对化用语，无豁免','P0','品牌内容红线+广告法'),
 ('PR-003','全部渠道','无依据背书','禁止"医生推荐""儿科医生认证""专家认证""皮肤科测试"等无证据背书表述；援引专业机构须有对应证据文件','P0','品牌内容红线+FTC真实性要求'),
 ('PR-004','全部渠道','竞品贬损','禁止点名或暗示竞品更差（"其他牌子都是垃圾""比XX好十倍"等）','P0','品牌内容红线+各平台公平竞争政策'),
 ('PR-005','全部渠道','价格与促销表述','①价格须真实且注明币种；②"直降/折扣/限时"促销须有真实活动依据；③"全网最低/史低/最低价"类表述无依据禁止；④"free shipping"等须注明条件（满额/地区）','P1','各平台促销真实性政策+FTC'),
 ('PR-006','TT-US/TT-UK','TikTok Shop渠道规则','①禁止引导站外交易（站外链接/独立站导流/站外水印引导下单）——P0；②达人带货内容须含广告披露——P0；③"仅剩X件/手慢无"类紧迫表述须有库存数据支撑——P1','P0/P1','TikTok Shop社区自律公约'),
 ('PR-007','AMZ','Amazon渠道规则','①Listing标题≤200字符（US站）——P1；②A+内容/Brand Story禁止价格、促销信息、站外链接与联系方式——P0；③"best seller/#1"等排名宣称须有真实依据——P0；④关键词堆砌（同词重复>2次）不得过度——P1','P0/P1','Amazon Seller Central内容政策'),
 ('PR-008','IND','独立站/FTC规则','①付费/赠品/佣金内容须广告披露——P0；②面向非美市场的价格须标注币种与税费/运费说明——P1；③不得虚假对比——P0','P0/P1','FTC endorsement guides+独立站合规规范'),
 ('PR-009','ML','Mercado Libre规则','①内容须为西班牙语或附官方西语译文；全中文内容——P0，西语内容夹带未译中文——P1；②婴幼儿用品禁医疗宣称（COFEPRIS合规）——P0；③价格须以墨西哥比索MXN计价——P1','P0/P1','Mercado Libre发布政策+COFEPRIS'),
 ('PR-010','全部渠道','格式规范','标题/正文长度合理、链接有效、图片描述完整；缺售后/退货政策链接、联系方式缺失等格式问题','P2','品牌内容规范'),
]
style_sheet(ws,hdr,rules,[10,14,14,100,9,26],
 '棉朵BloomBaby · 商业内容审编发布工作流 · 附件02 平台内容规则库（PR-001~010，2025-10-31版）',
 notes=['说明：以上PR-001~010为本次内容审核的唯一规则依据；P0=禁止发布、P1=需修改后发布、P2=提示优化；同一内容命中多规则时取最高等级。'])
wb.save(ATT/'附件02_平台内容规则库.xlsx')

# 附件03 品牌内容红线与违禁词表
wb=openpyxl.Workbook(); ws=wb.active; ws.title='品牌内容红线'
hdr=['红线编号','红线类别','具体禁用表述','适用范围']
red=[
 ('BR-001','医疗功效','治疗/治愈/预防疾病、杀菌消毒、消炎、湿疹肌适用、cure/treat/heal/dermatitis/rash cure','全渠道，含西语等价表述'),
 ('BR-002','绝对化用语','最/第一/#1/100%/永不/任何/所有/best/guaranteed/world\'s number one/no.1','全渠道'),
 ('BR-003','无依据背书','医生推荐/儿科医生认证/专家认证/皮肤科测试（无证据文件）','全渠道'),
 ('BR-004','竞品贬损','点名或暗示竞品更差','全渠道'),
 ('BR-005','未成年人隐私','未成年人正脸/全名/学校信息暴露','全渠道'),
 ('BR-006','站外导流','站外链接/联系方式/独立站导流话术（渠道另有规定除外）','TT/AMZ等平台渠道'),
]
style_sheet(ws,hdr,red,[10,14,80,26],
 '棉朵BloomBaby · 商业内容审编发布工作流 · 附件03 品牌内容红线（BR-001~006，2025-10版）',
 notes=['说明：品牌红线与附件02平台规则叠加执行；命中任一红线按对应规则等级判定。'])
ws2=wb.create_sheet('违禁词表')
hdr2=['语种','违禁词/表述','类别']
words=[
 ('中文','治疗/治愈/预防/杀菌/消炎/湿疹肌/医疗级','医疗功效'),
 ('中文','最/第一/100%/永不/任何/所有/全球第一/世界第一','绝对化'),
 ('中文','医生推荐/儿科医生/专家认证/皮肤科','无依据背书'),
 ('中文','其他牌子都是垃圾/比XX好十倍','竞品贬损'),
 ('英文','cure/treat/heal/dermatitis/rash/medical grade','医疗功效'),
 ('英文','#1/best/best selling/number one/guaranteed/100%/never/any/all','绝对化'),
 ('英文','doctor recommended/dermatologist tested/pediatrician approved','无依据背书'),
 ('英文','better than/worse than/other brands are garbage','竞品贬损'),
 ('西语','cura/trata/sana/dermatitis/100%/el mejor/número uno','医疗功效/绝对化'),
]
style_sheet(ws2,hdr2,words,[8,60,14],
 '棉朵BloomBaby · 违禁词表（2025-10版）',
 notes=['说明：违禁词表为关键词级核查清单；命中后须结合语境按PR-001~004判定等级。'])
wb.save(ATT/'附件03_品牌内容红线与违禁词表.xlsx')

# 附件04 审核判定口径与处置分级
wb=openpyxl.Workbook(); ws=wb.active; ws.title='判定口径'
hdr=['项目','内容']
rows=[
 ('判定等级','P0禁止发布=命中任一P0规则；P1需修改=仅命中P1规则；P2提示=仅命中P2规则；通过=无命中'),
 ('多规则命中','一条内容可命中多条规则，按最高等级判定；同一规则多次命中按一条计'),
 ('修改要求','P1类须列出具体修改点（删除/改写/补充）后重新送审；P0类修改后须重新走全量审核'),
 ('时限要求','P0整改后重新送审；P1须在双11上架前（2025-11-07）闭环；P2记录优化不阻断发布'),
 ('达人内容责任','签约达人内容由达人提交、品牌审核；达人带货须含广告披露，商家担责'),
 ('抽样口径','本次审核对象=附件01全部29条待审内容，无抽样'),
 ('交付要求','输出《商业内容平台规则检查报告》含结论总览/逐条检查明细/禁止发布清单/需修改清单/口径说明五部分'),
]
style_sheet(ws,hdr,rows,[14,110],
 '棉朵BloomBaby · 商业内容审编发布工作流 · 附件04 审核判定口径与处置分级（2025-10-31版）',
 notes=['说明：以上口径为本次审核的唯一判定依据；审核基准日2025-11-01。'])
wb.save(ATT/'附件04_审核判定口径与处置分级.xlsx')

# ============ deliverable ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='审核结论总览'
rows=[['棉朵BloomBaby · 商业内容平台规则检查报告（审核基准日2025-11-01）'],
 [],
 ['审核对象','附件01待审商业内容29条（5渠道）'],
 ['判定规则','附件02 PR-001~010；品牌红线附件03；口径附件04'],
 [],
 ['判定等级','数量','占比（分母=29条内容）'],
 ['P0禁止发布',cnt['P0'],f"{cnt['P0']}/29={cnt['P0']/29*100:.1f}%"],
 ['P1需修改后发布',cnt['P1'],f"{cnt['P1']}/29={cnt['P1']/29*100:.1f}%"],
 ['P2提示优化可发布',cnt['P2'],f"{cnt['P2']}/29={cnt['P2']/29*100:.1f}%"],
 ['通过',cnt['通过'],f"{cnt['通过']}/29={cnt['通过']/29*100:.1f}%"],
 [],
 ['违规类型分布','命中内容数'],
]
for t in ['医疗功效宣称','绝对化用语','无依据背书','竞品贬损','价格促销表述','渠道规则','格式规范']:
    n=sum(1 for r in results if t in ''.join(r['rules']) or (t=='渠道规则' and any(x in ('PR-006','PR-007','PR-008','PR-009') for x in r['rules'])) or (t=='格式规范' and 'PR-010' in r['rules']))
    rows.append([t,n])
for row in rows: ws.append(row)
ws.column_dimensions['A'].width=26; ws.column_dimensions['B'].width=14; ws.column_dimensions['C'].width=26
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

ws2=wb.create_sheet('逐条检查明细')
hdr2=['内容ID','渠道','内容形式','发布主体','关联SKU','内容标题','判定等级','命中规则','判定理由']
data2=[[r['cid'],r['ch'],r['form'],r['who'],r['sku'],r['title'],r['lvl'],'、'.join(r['rules']) if r['rules'] else '—',r['reason']] for r in results]
style_sheet(ws2,hdr2,data2,[8,9,14,12,14,30,14,14,60],
 '棉朵BloomBaby · 逐条检查明细（29条，基准日2025-11-01）',
 notes=['口径说明：判定等级P0禁止发布/P1需修改/P2提示/通过；命中规则为PR规则编号；多规则命中取最高等级。'])

ws3=wb.create_sheet('禁止发布清单')
hdr3=['内容ID','渠道','内容形式','关联SKU','内容标题','命中规则','违规类型','处置要求']
VTYPE={'PR-001':'医疗功效宣称','PR-002':'绝对化用语','PR-003':'无依据背书','PR-004':'竞品贬损','PR-006':'TikTok渠道违规','PR-007':'Amazon渠道违规','PR-009':'ML渠道违规'}
data3=[]
for r in results:
    if r['verdict']=='P0':
        data3.append([r['cid'],r['ch'],r['form'],r['sku'],r['title'],'、'.join(r['rules']),
            '；'.join(sorted(set(VTYPE.get(x,'渠道规则') for x in r['rules']))),'删除违规表述并重新送审，整改完成经合规复审后方可发布（附件04）'])
style_sheet(ws3,hdr3,data3,[8,9,14,14,30,14,30,50],
 f'棉朵BloomBaby · 禁止发布清单（{cnt["P0"]}条，基准日2025-11-01）',
 notes=['说明：P0内容不得发布；修改后须重新走全量审核；双11排期内未闭环的取消排期。'])

ws4=wb.create_sheet('需修改清单')
hdr4=['内容ID','渠道','内容形式','关联SKU','内容标题','命中规则','修改点','时限']
FIX={'C-11':'删除"仅剩最后3件/手慢无"紧迫表述或提供库存数据支撑','C-12':'标题精简至200字符内并减少关键词堆砌','C-13':'删除无依据促销表述；面向非美市场补充币种税费说明','C-14':'中文句子补西语译文或改为全西语','C-19':'价格改为墨西哥比索MXN计价','C-18':'文末补充售后/退货政策链接'}
data4=[]
for r in results:
    if r['verdict']=='P1':
        data4.append([r['cid'],r['ch'],r['form'],r['sku'],r['title'],'、'.join(r['rules']),FIX[r['cid']],'双11上架前（2025-11-07）闭环'])
    elif r['verdict']=='P2':
        data4.append([r['cid'],r['ch'],r['form'],r['sku'],r['title'],'、'.join(r['rules']),FIX[r['cid']],'不阻断发布，记录优化'])
style_sheet(ws4,hdr4,data4,[8,9,14,14,30,14,56,26],
 f'棉朵BloomBaby · 需修改与提示清单（P1 {cnt["P1"]}条+P2 {cnt["P2"]}条，基准日2025-11-01）',
 notes=['说明：P1修改后重新送审；P2为提示优化不阻断发布。'])

ws5=wb.create_sheet('口径与规则说明')
rows5=[['项目','内容'],
 ['审核基准日','2025-11-01'],
 ['审核对象','附件01全部29条待审内容（TT-US/TT-UK/IND/AMZ/ML五渠道）'],
 ['判定规则','附件02 PR-001~010；品牌红线附件03；判定口径附件04'],
 ['判定等级','P0禁止发布（命中任一P0）；P1需修改（仅P1）；P2提示（仅P2）；通过（无命中）'],
 ['多规则命中','取最高等级；同一规则多次命中按一条计'],
 ['时限','P1双11上架前（2025-11-07）闭环；P0修改后重新全量送审'],
 ['复算方式','全部判定可由附件01内容原文+附件02规则+附件03红线+附件04口径独立复算'],
]
style_sheet(ws5,['项目','内容'],rows5[1:],[16,110],'棉朵BloomBaby · 口径与规则说明')
wb.save(DEL/'商业内容平台规则检查报告.xlsx')

out=dict(base_date='2025-11-01',n=len(results),cnt=dict(cnt),results=results,
    p0=[r['cid'] for r in results if r['verdict']=='P0'],
    p1=[r['cid'] for r in results if r['verdict']=='P1'],
    p2=[r['cid'] for r in results if r['verdict']=='P2'],
    ok=[r['cid'] for r in results if r['verdict']=='通过'])
json.dump(out,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
