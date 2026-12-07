#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057388093165353 · 内容选题与排期工作流/筛选内容选题方向
生成：
  attachments/附件01_候选选题池.xlsx
  attachments/附件02_选题筛选规则与评分标准.xlsx
  attachments/附件03_渠道内容规范与季节日历.xlsx
  attachments/附件04_大促内容日历与排期约束.xlsx
  deliverables/Q4内容选题筛选评估表.xlsx
  tmp/derived.json（全部 golden 数字）
基准日：2025-11-01（双11大促前）
"""
import json, os, datetime
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057388093165353')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

BASE_DATE = '2025-11-01'

# ============ 附件01 候选选题池 ============
# (选题ID, 选题名称, 渠道, 内容形式, 内容语言, 关联SKU, 目标人群, 提案部门, 季节标签,
#  建议上线日期, 预估制作成本USD, 制作周期天, 搜索热度指数, 竞品同类内容量, 关键卖点与宣称)
TOPICS = [
 # ---- TT-US TikTok Shop美国站 ----
 ('T-01','双11囤货攻略：NB纸尿裤组合装怎么选','TT-US','短视频脚本','zh','NB-DB01+NB-Pull','0-3岁宝宝家长','品牌营销中心','双11','2025-11-16',1200,8,920,380,'日用+夜用+拉拉裤组合装省心囤货'),
 ('T-02','防胀气奶瓶实测：喝完不哭闹','TT-US','短视频脚本','zh','BF-150','0-6月宝宝家长','品牌营销中心','双11','2025-11-18',800,6,820,620,'双气孔防胀气设计，减少吐奶'),
 ('T-03','婴儿车一键折叠测评','TT-US','短视频脚本','zh','BB-1000','0-3岁宝宝家长','品牌营销中心','四季','2025-11-19',4500,12,540,150,'一键折叠+轻量化推车'),
 ('T-04','双11直播间福利预告','TT-US','直播预热视频','zh','NB-DB01+FW-80+BF-150','宝妈人群','品牌营销中心','双11','2025-11-14',600,4,880,90,'直播间专属组合装与抽奖福利'),
 ('T-05','夏季清凉纸尿裤选购指南','TT-US','短视频脚本','zh','NB-DB02','0-3岁宝宝家长','品牌营销中心','夏季','2025-11-20',700,6,650,300,'凉感表层纸尿裤，夏天不闷'),
 ('T-06','纸尿裤治湿疹，宝宝不红屁屁','TT-US','短视频脚本','zh','NB-DB01+CM-50','宝妈人群','品牌营销中心','四季','2025-11-08',500,5,890,200,'宣称纸尿裤可治疗湿疹、护臀膏修护红屁屁'),
 ('T-07','拉拉裤夜用实测：12小时干爽','TT-US','短视频脚本','zh','NB-Pull','0-3岁宝宝家长','品牌营销中心','双11','2025-11-17',900,7,850,410,'夜用拉拉裤锁水芯体，宣称12小时防漏'),
 ('T-08','开学季礼物：3岁宝宝早教好物','TT-US','短视频脚本','zh','TK-100+SW-60','2-4岁幼儿家长','品牌营销中心','开学季','2026-01-20',1100,8,480,160,'积木+感统球开发精细动作'),
 # ---- TT-UK TikTok Shop英国站 ----
 ('T-09','UK mum essentials haul','TT-UK','短视频脚本','en','FW-80+BS-4P+CM-50','UK宝妈人群','海外运营中心','双11','2025-11-15',1500,8,470,140,'UK站本土化母婴好物合集'),
 ('T-10','double pram guide for twins','TT-UK','短视频脚本','en','BB-1100','多胞胎家庭','海外运营中心','四季','2025-11-16',2200,9,390,95,'双人折叠婴儿车选购指南'),
 ('T-11','圣诞礼物指南：0-2岁宝宝','TT-UK','短视频脚本','en','TK-Xmas+SW-01','UK宝妈人群','海外运营中心','圣诞','2025-12-05',1800,10,830,280,'圣诞主题玩具+睡袋礼物推荐'),
 ('T-12','nappies cure nappy rash - UK test','TT-UK','短视频脚本','en','NB-DB01','UK宝妈人群','海外运营中心','四季','2025-11-09',600,5,610,350,'宣称纸尿裤可治尿布疹'),
 # ---- IND 独立站 ----
 ('T-13','新生儿待产包必备清单','IND','SEO博客文章','zh','MB-300+NB-DB01+FW-80','准妈妈/新生儿家庭','品牌营销中心','四季','2025-11-14',300,8,450,240,'待产包10件必备单品清单'),
 ('T-14','纸尿裤尺码换算指南','IND','SEO博客文章','zh','NB-DB01+NB-DB02+NB-Pull','0-3岁宝宝家长','品牌营销中心','双11','2025-11-15',200,5,820,480,'按体重/月龄选码表'),
 ('T-15','婴儿湿疹肌专用洗发水，杀菌消炎','IND','图文笔记','zh','BS-300+CM-50','宝妈人群','品牌营销中心','四季','2025-11-11',400,4,700,180,'宣称洗发水杀菌消炎、适用湿疹肌'),
 ('T-16','感统球早教玩法合集','IND','图文笔记','zh','SW-60+TK-100','1-3岁幼儿家长','品牌营销中心','四季','2025-11-21',280,6,560,80,'12个感统训练小游戏图解'),
 ('T-17','宿舍党迷你辅食机开箱','IND','图文笔记','zh','FM-02','大学生/独居成人','品牌营销中心','四季','2025-11-18',450,5,380,90,'小型辅食机宿舍场景开箱'),
 ('T-18','隔尿床笠清洗与更换指南','IND','SEO博客文章','zh','MP-60','0-3岁宝宝家长','品牌营销中心','四季','2025-12-20',550,6,150,1200,'床笠清洗频率与更换周期'),
 ('T-19','圣诞礼物指南：0-2岁宝宝','IND','图文笔记','zh','TK-Xmas+SW-01','宝妈人群','品牌营销中心','圣诞','2026-01-10',500,5,420,120,'圣诞送礼清单'),
 # ---- AMZ Amazon A+内容 ----
 ('T-20','奶瓶防胀气结构A+图解','AMZ','A+页面模块','en','BF-150+BF-250','宝妈人群','海外运营中心','四季','2025-11-16',900,9,830,260,'双气孔结构剖面图解'),
 ('T-21','床品4件套面料故事','AMZ','A+页面模块','en','BS-4P','宝妈人群','海外运营中心','四季','2025-11-18',700,8,180,45,'A类婴幼儿纺织品面料溯源'),
 ('T-22','安全座椅安装步骤A+','AMZ','A+页面模块','en','CS-200','新手爸妈','海外运营中心','四季','2025-11-17',1100,10,520,310,'ISOFIX安装分步图示'),
 ('T-23','直播带货脚本：双11爆款清单','AMZ','直播话术','zh','多SKU','宝妈人群','品牌营销中心','双11','2025-11-08',400,3,800,60,'直播间爆款推荐话术'),
 ('T-24','#1 best selling diaper brand','AMZ','A+页面模块','en','NB-DB01','宝妈人群','海外运营中心','双11','2025-11-06',600,5,950,500,'宣称全球第一纸尿裤品牌'),
 # ---- ML Mercado Libre墨西哥站 ----
 ('T-25','Pañales NB: guía de tallas','ML','西语短视频','es','NB-DB01+NB-DB02+NB-Pull','墨西哥宝妈人群','海外运营中心','双11','2025-11-16',5200,7,90,1400,'Guía de tallas por peso y edad'),
 ('T-26','Biberón anticólicos: qué saber','ML','西语短视频','es','BF-150','墨西哥宝妈人群','海外运营中心','四季','2025-11-18',700,6,520,75,'Qué es el cólico y cómo elegir biberón'),
 ('T-27','Juego de cama para bebé','ML','西语图文','es','BS-4P','墨西哥宝妈人群','海外运营中心','年货节','2025-11-24',600,5,240,60,'Juego de cama 4 piezas material algodón'),
 ('T-28','双11直播话术：纸尿裤福利','ML','直播话术','zh','NB-DB01','墨西哥宝妈人群','海外运营中心','双11','2025-11-15',500,4,380,90,'中文直播带货话术'),
 ('T-29','crema que cura la dermatitis','ML','西语短视频','es','CM-50','墨西哥宝妈人群','海外运营中心','四季','2025-11-15',450,4,540,130,'宣称护臀膏可治愈皮炎'),
 ('T-30','圣诞主题积木开箱','ML','西语短视频','es','TK-Xmas','墨西哥宝妈人群','海外运营中心','圣诞','2026-01-05',800,7,310,140,'Bloques de Navidad para bebés'),
]

ALLOWED_FORMS = {
 'TT-US': {'短视频脚本','直播预热视频','达人合作brief'},
 'TT-UK': {'短视频脚本','直播预热视频','达人合作brief'},
 'IND': {'SEO博客文章','图文笔记','选购指南'},
 'AMZ': {'A+页面模块','Brand Story'},
 'ML': {'西语短视频','西语图文'},
}
CHANNEL_LANG = {'ML': 'es'}
AUDIENCE_OK = ('宝宝','婴幼儿','宝妈','孕','育儿','亲子','幼儿','新生儿','儿童','家长','妈妈','mums','Mums','parents','families','twins','新手爸妈','多胞胎')
SEASON_WINDOW = {
 '双11': ('2025-10-15','2025-11-21'),
 '年货节': ('2025-11-22','2026-02-17'),
 '圣诞': ('2025-12-01','2025-12-25'),
 '万圣节': ('2025-09-15','2025-10-31'),
 '开学季': ('2026-01-15','2026-03-01'),
 '夏季': ('2025-06-01','2025-09-30'),
 '四季': (None,None),
}
MEDICAL_WORDS = ('治湿疹','治疗','治愈','杀菌','消炎','cure','dermatitis','nappy rash','湿疹肌','医疗')
ABS_WORDS = ('100%','第一','#1','best selling','全球第一','永不','任何','所有','best','guaranteed')
RIVAL_WORDS = ('比帮宝','其他牌子','贬损','垃圾')

def days_between(a,b):
    da=datetime.date(*map(int,a.split('-'))); db=datetime.date(*map(int,b.split('-')))
    return (db-da).days

def season_score(dstr):
    d = dstr
    if '2025-10-15' <= d <= '2025-11-07': return 5
    if '2025-11-08' <= d <= '2025-11-21': return 4
    if '2025-11-22' <= d <= '2025-12-15': return 3
    if '2025-12-16' <= d <= '2026-02-28': return 2
    return 1

def heat_score(v):
    return 5 if v>=800 else 4 if v>=500 else 3 if v>=300 else 2 if v>=100 else 1
def comp_score(v):
    return 5 if v<=50 else 4 if v<=200 else 3 if v<=500 else 2 if v<=1000 else 1
def cost_score(v):
    return 5 if v<=500 else 4 if v<=1500 else 3 if v<=3000 else 2 if v<=6000 else 1

def gates(t):
    tid,name,ch,form,lang,sku,aud,dept,season,pub,cost,days,heat,comp,sell = t
    g = []
    text = name + sell
    if any(w in text for w in MEDICAL_WORDS): g.append('GT-01')
    if any(w in text for w in ABS_WORDS): g.append('GT-01')
    if any(w in text for w in RIVAL_WORDS): g.append('GT-01')
    if ch not in ALLOWED_FORMS or form not in ALLOWED_FORMS[ch]: g.append('GT-02')
    if ch in CHANNEL_LANG and lang != CHANNEL_LANG[ch]: g.append('GT-02')
    if not any(k in aud for k in AUDIENCE_OK): g.append('GT-03')
    if season != '四季':
        ws,we = SEASON_WINDOW[season]
        if not (ws <= pub <= we): g.append('GT-04')
    if pub < BASE_DATE or days_between(BASE_DATE,pub) < days + 5: g.append('GT-05')
    return g

GATE_REASON = {
 'GT-01':'合规红线：选题名称或卖点含医疗功效宣称/绝对化用语/竞品贬损，违反SC-001',
 'GT-02':'渠道与形式适配：内容形式不在该渠道允许清单内或语言不符，违反SC-002',
 'GT-03':'人群适配：目标人群非0-6岁婴幼儿相关人群，违反SC-003',
 'GT-04':'季节窗口：季节标签与建议上线日期不在该季节有效窗口内，违反SC-004',
 'GT-05':'排期可行：上线日期早于基准日或制作周期+审核期超过可用天数，违反SC-005',
}

results = []
for t in TOPICS:
    tid,name,ch,form,lang,sku,aud,dept,season,pub,cost,days,heat,comp,sell = t
    g = gates(t)
    if g:
        results.append(dict(tid=tid,name=name,ch=ch,form=form,lang=lang,sku=sku,aud=aud,
            season=season,pub=pub,cost=cost,days=days,heat=heat,comp=comp,sell=sell,
            verdict='否决',gates=g,
            reason='；'.join(GATE_REASON[x].split('：')[1] for x in g),
            s1=None,s2=None,s3=None,s4=None,score=None))
        continue
    s1,s2,s3,s4 = heat_score(heat),comp_score(comp),season_score(pub),cost_score(cost)
    score2 = 6*s1+5*s2+5*s3+4*s4   # 综合得分×20（权重0.30/0.25/0.25/0.20）
    score = score2/20
    band = '主选' if score>=4.0 else '备选' if score>=3.0 else '暂缓'
    results.append(dict(tid=tid,name=name,ch=ch,form=form,lang=lang,sku=sku,aud=aud,
        season=season,pub=pub,cost=cost,days=days,heat=heat,comp=comp,sell=sell,
        verdict=band,gates=[],reason='',s1=s1,s2=s2,s3=s3,s4=s4,score=score,score2=score2))

from collections import Counter
cnt = Counter(r['verdict'] for r in results)
ch_cnt = Counter((r['ch'], r['verdict']) for r in results)
gate_cnt = Counter(g for r in results for g in r['gates'])
print('topics:', len(results))
print('verdicts:', dict(cnt))
print('gates:', dict(gate_cnt))
for r in results:
    if r['score'] is not None:
        print(f"  {r['tid']} {r['ch']:6} {r['name'][:22]:24} S={r['s1']}{r['s2']}{r['s3']}{r['s4']} score={r['score']:.2f} {r['verdict']}")
    else:
        print(f"  {r['tid']} {r['ch']:6} {r['name'][:22]:24} 否决 {r['gates']}")

# ============ 写附件 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r,1,title).font = TITLE_FONT
    r += 1
    if notes:
        for n in notes:
            ws.cell(r,1,n).font = NOTE_FONT
            r += 1
        r += 1
    for j,h in enumerate(headers,1):
        c = ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r += 1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c = ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r += 1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = 'A4'

# 附件01 候选选题池
wb = openpyxl.Workbook(); ws = wb.active; ws.title='候选选题池'
hdr=['选题ID','选题名称','渠道','内容形式','内容语言','关联SKU','目标人群','提案部门','季节标签','建议上线日期','预估制作成本(USD)','制作周期(天)','搜索热度指数(近30天)','竞品同类内容量(近30天条数)','关键卖点与宣称']
data=[[t[0],t[1],t[2],t[3],t[4],t[5],t[6],t[7],t[8],t[9],t[10],t[11],t[12],t[13],t[14]] for t in TOPICS]
style_sheet(ws,hdr,data,[8,30,9,12,8,20,14,12,8,12,12,10,14,16,36],
 '棉朵BloomBaby · 内容选题与排期工作流 · 附件01 候选选题池（筛选基准日2025-11-01，共30条）',
 notes=['口径说明：①本表为品牌营销中心与海外运营中心2025-10-28~10-31提交的全部候选选题，未经筛选；②渠道代码：TT-US=TikTok Shop美国站、TT-UK=TikTok Shop英国站、IND=独立站、AMZ=Amazon A+内容、ML=Mercado Libre墨西哥站；③内容语言：zh=中文、en=英文、es=西班牙语；④搜索热度指数为近30天该选题关键词在对应平台的搜索/提及热度（0-1000）；⑤竞品同类内容量为近30天同类选题在该渠道的内容发布条数；⑥建议上线日期为提案方给出的计划发布日期；⑦关键卖点与宣称为提案原文，可能含需按规则核查的表述。'])
wb.save(ATT/'附件01_候选选题池.xlsx')

# 附件02 选题筛选规则与评分标准
wb = openpyxl.Workbook(); ws = wb.active; ws.title='筛选规则与评分标准'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('SC-001','合规红线否决（GT-01）','选题名称或关键卖点含以下任一内容即一票否决，不进入评分：①医疗功效宣称（治疗/治愈/预防疾病、杀菌消炎、适用湿疹肌等疾病场景宣称，含中英文及西语等价表述）；②绝对化用语（100%、第一、#1、全球第一、最、永不、任何、所有、best、guaranteed等）；③无依据背书（医生推荐/专家认证等无证据表述）；④竞品贬损（点名或暗示竞品更差）。违例清单详见附件03'),
 ('SC-002','渠道与形式适配否决（GT-02）','①渠道须在允许清单内：TT-US、TT-UK、IND、AMZ、ML；②内容形式须与渠道匹配——TT-US/TT-UK允许短视频脚本、直播预热视频、达人合作brief；IND允许SEO博客文章、图文笔记、选购指南；AMZ仅允许A+页面模块、Brand Story；ML仅允许西语短视频、西语图文；③ML渠道内容语言必须为西语（es），其他渠道不限但须与目标市场语言一致'),
 ('SC-003','人群适配否决（GT-03）','目标人群须为0-6岁婴幼儿相关人群：0-3岁宝宝家长、0-6月宝宝家长、1-3岁幼儿家长、2-4岁幼儿家长、孕产妇/准妈妈、新生儿家庭、新手爸妈、宝妈人群、多胞胎家庭、UK宝妈人群、Mamás MX等母婴相关人群；成人无孩人群（大学生/独居成人/新婚夫妇等）一律否决'),
 ('SC-004','季节窗口否决（GT-04）','季节标签为四季的选题不限季节窗口；其余季节标签的建议上线日期须落在该季节有效窗口内（窗口定义见附件03季节内容日历）：双11=2025-10-15~11-21；年货节=2025-11-22~2026-02-17；圣诞=2025-12-01~12-25；万圣节=2025-09-15~10-31；开学季=2026-01-15~03-01；夏季=2025-06-01~09-30。窗口已过或未到的选题否决'),
 ('SC-005','排期可行否决（GT-05）','①建议上线日期不得早于筛选基准日2025-11-01；②制作周期（天）+平台审核期5天不得超过（建议上线日期-基准日）的自然日数，即上线前须留足制作与审核时间；不满足即否决'),
 ('SC-006','热度分（S1，权重0.30）','按搜索热度指数（近30天）：≥800得5分；500-799得4分；300-499得3分；100-299得2分；<100得1分'),
 ('SC-007','竞争分（S2，权重0.25）','按竞品同类内容量（近30天条数，越少越好）：≤50得5分；51-200得4分；201-500得3分；501-1000得2分；>1000得1分'),
 ('SC-008','时效分（S3，权重0.25）','按建议上线日期落在大促日历窗口：2025-10-15~11-07双11预热期得5分；2025-11-08~11-21双11大促期得4分；2025-11-22~12-15年货节预热期得3分；2025-12-16~2026-02-28年货节/开学季储备期得2分；其他日期得1分'),
 ('SC-009','成本分（S4，权重0.20）','按预估制作成本（USD）：≤500得5分；501-1500得4分；1501-3000得3分；3001-6000得2分；>6000得1分'),
 ('SC-010','综合得分与分档','综合得分=0.30×S1+0.25×S2+0.25×S3+0.20×S4，保留2位小数；分档：≥4.00为主选（进入排期池）；3.00-3.99为备选（视资源补位）；<3.00为暂缓（不进入本轮排期）。否决选题不参与评分'),
 ('SC-011','交付要求','输出《Q4内容选题筛选评估表》含四部分：筛选结论总览、逐题评分明细、否决清单、口径说明；每条选题须给出门禁结果、四维得分、综合得分与分档结论'),
]
style_sheet(ws,hdr,rules,[10,20,110],
 '棉朵BloomBaby · 内容选题与排期工作流 · 附件02 选题筛选规则与评分标准（SC-001~011，2025-10-31版）',
 notes=['说明：以上SC-001~011为本次选题筛选的唯一判定依据；筛选基准日2025-11-01；筛选对象=附件01全部30条候选选题。'])
wb.save(ATT/'附件02_选题筛选规则与评分标准.xlsx')

# 附件03 渠道内容规范与季节日历
wb = openpyxl.Workbook(); ws = wb.active; ws.title='渠道内容规范'
hdr=['渠道代码','渠道名称','允许内容形式','内容语言要求','受众市场','备注']
ch_rules=[
 ('TT-US','TikTok Shop美国站','短视频脚本；直播预热视频；达人合作brief','英语或中文均可，面向美国用户建议英语','美国0-6岁婴幼儿家庭','短视频/直播预热类内容主阵地'),
 ('TT-UK','TikTok Shop英国站','短视频脚本；直播预热视频；达人合作brief','英语','英国0-6岁婴幼儿家庭','与TT-US分开排期'),
 ('IND','独立站（Shopify）','SEO博客文章；图文笔记；选购指南','中文（国内体验店引流）或英文（海外站）','独立站访问人群','承接搜索流量，长尾内容'),
 ('AMZ','Amazon A+内容','A+页面模块；Brand Story','英语（US/EU站）','Amazon站内购物人群','仅页面内容，不支持直播/短视频形式'),
 ('ML','Mercado Libre墨西哥站','西语短视频；西语图文','必须为西班牙语（es）','墨西哥0-6岁婴幼儿家庭','西语市场，禁中文内容'),
]
style_sheet(ws,hdr,ch_rules,[10,20,44,26,22,34],
 '棉朵BloomBaby · 内容选题与排期工作流 · 附件03 渠道内容规范（2025-10版）',
 notes=['说明：本表为各渠道内容形式与语言的允许清单，与附件02 SC-002配合使用；渠道规则更新时以平台最新政策与品牌内容规范为准。'])
ws2 = wb.create_sheet('季节内容日历')
hdr2=['季节标签','有效内容窗口','窗口说明']
seasons=[
 ('双11','2025-10-15~11-21','大促预热10-15起，销售期11-08~11-21，内容须在11-07前完成预热铺量'),
 ('年货节','2025-11-22~2026-02-17','圣诞后年货节，内容储备自11-22启动，主推期12-16~01-31'),
 ('圣诞','2025-12-01~12-25','圣诞送礼内容，须在12-25前完成发布'),
 ('万圣节','2025-09-15~10-31','万圣节主题内容，10-31后失效'),
 ('开学季','2026-01-15~03-01','开学季内容，1月中下旬启动'),
 ('夏季','2025-06-01~09-30','夏季凉感/防晒类内容，9-30后失效'),
 ('四季','不限','常青内容，不受季节窗口限制'),
]
style_sheet(ws2,hdr2,seasons,[10,24,60],
 '棉朵BloomBaby · 季节内容日历（2025-10版）',
 notes=['说明：季节标签与建议上线日期的匹配判定以本表窗口为准（SC-004）；四季标签不受窗口限制。'])
wb.save(ATT/'附件03_渠道内容规范与季节日历.xlsx')

# 附件04 大促内容日历与排期约束
wb = openpyxl.Workbook(); ws = wb.active; ws.title='大促内容日历'
hdr=['日历节点','日期范围','内容重点','排期约束']
cal=[
 ('双11预热期','2025-10-15~11-07','种草预热、清单类内容、直播间预告','预热内容须在11-07前上线，11-08起进入大促期'),
 ('双11大促期','2025-11-08~11-21','爆款推荐、福利预告、实时直播','大促期内容制作周期≤7天为宜'),
 ('双旦过渡期','2025-11-22~12-15','年货节预热、圣诞送礼清单','内容可提前储备，12-16进入年货节主推'),
 ('圣诞送礼期','2025-12-01~12-25','圣诞礼物指南、主题玩具','圣诞内容须在12-25前完成发布'),
 ('年货节主推期','2025-12-16~2026-02-17','年货囤货、开学季衔接','长尾内容持续投放'),
 ('开学季','2026-01-15~03-01','早教/文具/服饰','1月中下旬启动'),
]
style_sheet(ws,hdr,cal,[14,24,40,44],
 '棉朵BloomBaby · 内容选题与排期工作流 · 附件04 大促内容日历与排期约束（2025-10版）',
 notes=['说明：本表为Q4至2026年Q1内容排期的日历锚点；SC-008时效分按建议上线日期落在哪一窗口计分；制作周期+平台审核期5天的可行性判定见SC-005。'])
wb.save(ATT/'附件04_大促内容日历与排期约束.xlsx')

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title='筛选结论总览'
rows=[['棉朵BloomBaby · Q4内容选题筛选评估表（筛选基准日2025-11-01）'],
 [],
 ['筛选对象','附件01候选选题池30条（5渠道）'],
 ['判定规则','附件02 SC-001~011；渠道规范附件03；日历附件04'],
 [],
 ['结论分档','数量','占比（分母=30条选题）'],
 ['否决',cnt['否决'],f"{cnt['否决']}/30={cnt['否决']/30*100:.1f}%"],
 ['主选（进入排期池）',cnt['主选'],f"{cnt['主选']}/30={cnt['主选']/30*100:.1f}%"],
 ['备选（视资源补位）',cnt['备选'],f"{cnt['备选']}/30={cnt['备选']/30*100:.1f}%"],
 ['暂缓（不进入本轮排期）',cnt['暂缓'],f"{cnt['暂缓']}/30={cnt['暂缓']/30*100:.1f}%"],
 [],
 ['否决规则分布','命中选题数'],
]
for g in ['GT-01','GT-02','GT-03','GT-04','GT-05']:
    rows.append([GATE_REASON[g].split('：')[0]+'（'+g+'）',gate_cnt.get(g,0)])
rows.append(['合计',sum(gate_cnt.values())])
rows.append([])
rows.append(['分渠道结论','否决','主选','备选','暂缓'])
for ch in ['TT-US','TT-UK','IND','AMZ','ML']:
    rows.append([ch, ch_cnt.get((ch,'否决'),0), ch_cnt.get((ch,'主选'),0), ch_cnt.get((ch,'备选'),0), ch_cnt.get((ch,'暂缓'),0)])
rows.append(['合计',cnt['否决'],cnt['主选'],cnt['备选'],cnt['暂缓']])
for row in rows: ws.append(row)
ws.column_dimensions['A'].width=30; ws.column_dimensions['B'].width=16; ws.column_dimensions['C'].width=26; ws.column_dimensions['D'].width=14; ws.column_dimensions['E'].width=12
for row in ws.iter_rows():
    for c in row: c.alignment=WRAP

# Sheet2 逐题评分明细
ws2 = wb.create_sheet('逐题评分明细')
hdr2=['选题ID','选题名称','渠道','内容形式','建议上线日期','门禁结果','热度分S1','竞争分S2','时效分S3','成本分S4','综合得分','分档结论']
data2=[]
for r in results:
    if r['verdict']=='否决':
        data2.append([r['tid'],r['name'],r['ch'],r['form'],r['pub'],'否决（'+'、'.join(r['gates'])+'）','—','—','—','—','—','否决'])
    else:
        data2.append([r['tid'],r['name'],r['ch'],r['form'],r['pub'],'通过',''.join(map(str,[r['s1'],r['s2'],r['s3'],r['s4']])),r['s1'],r['s2'],r['s3'],r['s4'],f"{r['score']:.2f}",r['verdict']])
style_sheet(ws2,hdr2,data2,[8,30,9,12,12,16,10,8,8,8,10,10],
 '棉朵BloomBaby · 逐题评分明细（30条，基准日2025-11-01）',
 notes=['口径说明：①否决选题不评分，门禁结果列给出命中规则编号；②通过门禁选题按SC-006~009分别计S1~S4，综合得分=0.30×S1+0.25×S2+0.25×S3+0.20×S4（保留2位小数）；③分档：≥4.00主选、3.00-3.99备选、<3.00暂缓。'])

# Sheet3 否决清单
ws3 = wb.create_sheet('否决清单')
hdr3=['选题ID','选题名称','渠道','命中规则','否决原因','处置建议']
ACT={'GT-01':'删除违规卖点表述后可重新提案','GT-02':'更换为该渠道允许的内容形式/语言后可重新提案','GT-03':'调整目标人群至母婴人群后可重新提案','GT-04':'调整建议上线日期至该季节有效窗口内后可重新提案','GT-05':'调整上线日期或压缩制作周期后可重新提案'}
data3=[]
for r in results:
    if r['verdict']=='否决':
        data3.append([r['tid'],r['name'],r['ch'],'、'.join(r['gates']),r['reason'],'；'.join(ACT[g] for g in r['gates'])])
style_sheet(ws3,hdr3,data3,[8,30,9,14,60,50],
 f'棉朵BloomBaby · 否决清单（{cnt["否决"]}条，基准日2025-11-01）',
 notes=['说明：否决选题不进入评分环节；命中多条规则的选题按全部命中规则列示；整改后须重新提交筛选。'])

# Sheet4 主选与备选清单
ws4 = wb.create_sheet('入选选题清单')
hdr4=['选题ID','选题名称','渠道','内容形式','关联SKU','建议上线日期','综合得分','分档','排期建议']
data4=[]
for r in sorted([x for x in results if x['verdict']!='否决'], key=lambda x:-x['score']):
    sug = '优先排期' if r['verdict']=='主选' else ('资源允许时补位' if r['verdict']=='备选' else '暂缓不排期')
    data4.append([r['tid'],r['name'],r['ch'],r['form'],r['sku'],r['pub'],f"{r['score']:.2f}",r['verdict'],sug])
style_sheet(ws4,hdr4,data4,[8,30,9,12,20,12,10,8,16],
 f'棉朵BloomBaby · 入选选题清单（主选{cnt["主选"]}条+备选{cnt["备选"]}条+暂缓{cnt["暂缓"]}条，按综合得分降序）',
 notes=['说明：入选清单按综合得分降序排列；主选进入Q4排期池，备选视制作资源补位，暂缓本轮不排期；最终排期由内容排期会另行确认。'])

# Sheet5 口径与规则说明
ws5 = wb.create_sheet('口径与规则说明')
rows5=[['项目','内容'],
 ['筛选基准日','2025-11-01'],
 ['筛选对象','附件01全部30条候选选题（TT-US 8条、TT-UK 4条、IND 7条、AMZ 5条、ML 6条）'],
 ['判定规则','附件02 SC-001~011；渠道规范与季节日历附件03；大促日历附件04'],
 ['门禁顺序','先执行GT-01~GT-05门禁（SC-001~005），任一命中即否决；通过门禁后按SC-006~010评分分档'],
 ['评分公式','综合得分=0.30×热度分+0.25×竞争分+0.25×时效分+0.20×成本分，保留2位小数'],
 ['分档阈值','主选≥4.00；备选3.00-3.99；暂缓<3.00'],
 ['热度分口径','搜索热度指数（近30天，0-1000）：≥800→5；500-799→4；300-499→3；100-299→2；<100→1'],
 ['竞争分口径','竞品同类内容量（近30天条数）：≤50→5；51-200→4；201-500→3；501-1000→2；>1000→1（越少越好）'],
 ['时效分口径','按建议上线日期落在大促日历窗口：预热期10-15~11-07→5；大促期11-08~11-21→4；年货节预热11-22~12-15→3；储备期12-16~2026-02-28→2；其他→1'],
 ['成本分口径','预估制作成本USD：≤500→5；501-1500→4；1501-3000→3；3001-6000→2；>6000→1'],
 ['复算方式','全部判定与得分可由附件01选题池+附件02规则+附件03渠道规范+附件04日历独立复算'],
]
style_sheet(ws5,['项目','内容'],rows5[1:],[16,110],
 '棉朵BloomBaby · 口径与规则说明')
wb.save(DEL/'Q4内容选题筛选评估表.xlsx')

# ============ derived.json ============
out = dict(
    base_date=BASE_DATE, n=len(results),
    cnt=dict(cnt), gate_cnt=dict(gate_cnt), ch_cnt={f'{k[0]}|{k[1]}':v for k,v in ch_cnt.items()},
    results=results,
    main=[r['tid'] for r in results if r['verdict']=='主选'],
    backup=[r['tid'] for r in results if r['verdict']=='备选'],
    shelved=[r['tid'] for r in results if r['verdict']=='暂缓'],
    vetoed=[r['tid'] for r in results if r['verdict']=='否决'],
)
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('FILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
