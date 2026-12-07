#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057371210796815 · 商品内容与合规审核工作流/提取商品卖点信息
生成：
  attachments/附件01_SKU产品规格书汇总.xlsx
  attachments/附件02_竞品卖点对标表.xlsx
  attachments/附件03_卖点提取与评分规则.xlsx
  attachments/附件04_卖点历史表现数据.xlsx
  deliverables/SKU卖点提取与评分表.xlsx
  tmp/derived.json（全部 golden 数字）
基准日：2025-11-01
"""
import json, re
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057371210796815')
ATT = ROOT / 'attachments'; DEL = ROOT / 'deliverables'; TMP = ROOT / 'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

# ============ 维度历史表现（附件04 全渠道合计行，驱动 SP-003 基准分） ============
# (维度, 全渠道平均CTR%, 全渠道平均转化率%)
DIM_PERF = [
 ('差异化优势', 4.6, 3.4),
 ('功能性能',   3.8, 2.9),
 ('认证资质',   3.2, 2.6),
 ('材质工艺',   2.5, 2.1),
 ('使用场景',   2.3, 1.9),
 ('目标人群',   1.7, 1.5),
]
# 渠道分项（供附件04明细，围绕全渠道值波动）
CH_PERF = {
 '差异化优势': [('Amazon US',4.9,3.6),('Amazon EU',4.4,3.2),('独立站',4.7,3.5),('TikTok Shop',5.1,3.8),('Mercado Libre',3.9,2.9)],
 '功能性能':   [('Amazon US',4.0,3.0),('Amazon EU',3.6,2.7),('独立站',3.9,3.0),('TikTok Shop',4.2,3.1),('Mercado Libre',3.4,2.6)],
 '认证资质':   [('Amazon US',3.4,2.8),('Amazon EU',3.3,2.7),('独立站',3.5,2.8),('TikTok Shop',2.9,2.3),('Mercado Libre',2.8,2.2)],
 '材质工艺':   [('Amazon US',2.6,2.2),('Amazon EU',2.5,2.1),('独立站',2.7,2.3),('TikTok Shop',2.3,1.9),('Mercado Libre',2.4,2.0)],
 '使用场景':   [('Amazon US',2.4,2.0),('Amazon EU',2.3,1.9),('独立站',2.5,2.1),('TikTok Shop',2.6,2.2),('Mercado Libre',2.1,1.7)],
 '目标人群':   [('Amazon US',1.8,1.6),('Amazon EU',1.7,1.5),('独立站',1.9,1.7),('TikTok Shop',1.6,1.4),('Mercado Libre',1.5,1.3)],
}
def ctr_base(ctr):
    if ctr >= 4.0: return 5
    if ctr >= 3.0: return 4
    if ctr >= 2.0: return 3
    return 2
DIM_BASE = {d: ctr_base(c) for d,c,_ in DIM_PERF}
print('维度基准分:', DIM_BASE)

# ============ 规格书数据 ============
# (SKU, 名称, 一级类目, 二级类目, 生命周期, 材质, {参数}, [功能特性], [认证资质], 目标人群, 使用场景)
SPECS = [
 ('BB-1000','轻便婴儿车','出行','婴儿车','成长期',
  '航空铝车架+耐磨牛津布篷+EVA一体轮',
  {'展开尺寸':'95×55×105cm','折叠后尺寸':'85×55×30cm','整车重量':'9.8kg','承重':'15kg','座椅靠背':'4档'},
  ['[独家]一键折叠12秒收车','四轮避震悬挂平稳过减速带','可调节推把5档适配不同身高','防晒篷UPF50+全遮阳','[检测支撑]承重15kg通过拉力测试','医用级皮革扶手握感舒适'],
  ['ASTM F833检测报告（US）','EN 1888检测报告（EU）'],
  '0-36月宝宝','城市通勤/地铁出行/商场逛街/旅行带娃'),
 ('CS-200','提篮式安全座椅','出行','安全座椅','成长期',
  'PP树脂座椅+铝合金底座+记忆棉内衬',
  {'适用月龄':'0-13kg','五点式安全带':'带肩垫','安装方式':'LATCH+安全带双安装','座椅角度':'多角度可调'},
  ['[专利]侧碰防护骨架设计','五点式安全带带肩垫不勒肩','LATCH快装3分钟完成','座椅多角度可调适应睡眠','一体式提篮可直接上推车'],
  ['ASTM F2050检测报告（US）'],
  '0-12月宝宝','驾车出行/短途旅行/商场代步'),
 ('BF-150','防胀气奶瓶150ml','喂养','奶瓶','成长期',
  '食品级PPSU瓶身+硅胶奶嘴+PP防胀气阀',
  {'容量':'150ml','奶嘴流速':'SS/M/L三档','耐温范围':'-20℃~120℃','瓶身材质':'PPSU'},
  ['[独家]气囊防胀气阀减少呛奶','奶嘴SS/M/L三档流速可调','宽口径设计易清洗','耐高温可蒸汽消毒','防胀气阀气流设计','Anti-Colic防胀气气囊阀','[检测支撑]BPA未检出'],
  ['FDA食品接触合规声明（US）','EU 1935/2004迁移量检测（EU）'],
  '0-12月宝宝','母乳喂养/配方奶喂养/夜间喂奶'),
 ('FM-02','辅食料理机','喂养','辅食电器','成长期',
  'ABS机身+316不锈钢刀头+硅胶密封圈',
  {'功率':'300W','容量':'800ml','刀头材质':'316不锈钢','噪音':'≤65dB'},
  ['[独家]15分钟一键辅食泥','316不锈钢刀头耐腐蚀','双层防漏设计','静音运行不扰宝宝','[检测支撑]噪音≤65dB'],
  ['食品接触材料检测报告（US/EU）'],
  '6-36月宝宝辅食期','辅食制作/批量备餐/断奶过渡'),
 ('BS-4P','婴儿床品4件套','家居','床品','成熟期',
  'A类婴幼儿面料（针织棉）+包边工艺',
  {'件数':'被套+床单+枕套×2','面料支数':'A类婴幼儿标准','尺寸':'标准婴儿床135×75cm','可拆洗':'全套可机洗'},
  ['[独家]3D透气网眼面料','A类婴幼儿标准面料','包边工艺不易脱线','全套可机洗不变形','婴幼儿A类标准面料','[检测支撑]甲醛未检出'],
  ['OEKO-TEX Standard 100认证证书','全系无荧光剂检测报告'],
  '0-3岁宝宝','婴儿床配套/新生儿床品/送礼'),
 ('CM-90','护脊婴儿床垫90×190','家居','床品','成长期',
  '高密度海绵+椰棕层+针织面料+防螨抗菌处理',
  {'尺寸':'90×190cm','厚度':'8cm','分区设计':'头部软背部硬','重量':'7.5kg','可拆洗':'外罩可拆洗'},
  ['[独家]护脊分区人体工学设计','椰棕层天然环保支撑','头部软背部硬科学分区','防螨抗菌处理','可拆洗外罩方便清洁','[检测支撑]承重≥200kg'],
  ['CM-90人体工学检测报告','甲醛与TVOC释放检测报告'],
  '0-3岁宝宝','婴儿床配套/分床过渡/旅行床垫'),
 ('BS-300','二类婴儿洗发沐浴','洗护','洗护','成熟期',
  '氨基酸表活+天然植萃+无硫酸盐配方',
  {'规格':'500ml','适用年龄':'0-3岁','pH值':'5.5-7.0','功效':'洗发+沐浴二合一'},
  ['[独家]氨基酸温和配方不刺激眼睛','0硫酸盐0矿物油配方','婴幼儿专研pH5.5-7.0','二合一洗发沐浴省时省钱','临床测试低敏配方','医用级温和成分'],
  ['化妆品备案凭证（NMPA）','安全功效检测报告'],
  '0-3岁宝宝','日常洗护/沐浴时光/亲子共浴'),
 ('CM-50','护臀膏50ml','洗护','护肤','成熟期',
  '氧化锌10%+凡士林+泛醇水溶性配方',
  {'规格':'50ml','核心成分':'氧化锌10%','适用场景':'尿布区隔离保护','质地':'水溶性易清洗'},
  ['[独家]氧化锌10%高浓度隔离','水溶性配方洗手即净不黏腻','泛醇修护成分','每片纸尿裤前必涂','纯天然配方无添加','治疗轻度湿疹肌肤'],
  ['化妆品备案凭证（NMPA）','配方备案文件'],
  '0-3岁宝宝','尿布更换护理/预防红屁屁/干燥季护肤'),
 ('NB-DB01','纸尿裤日用NB','消耗品','纸尿裤','成熟期',
  '高分子吸水树脂+无纺布+弹性腰围',
  {'尺码':'NB(3-6kg)','单包片数':'64片','吸水量':'≥750ml/片','腰围弹力':'弹性贴合'},
  ['[独家]3D立体护臀设计','快速吸水锁水防回渗','弹性腰围贴合不勒痕','日夜两用通用款','无荧光剂检测合格','单片吸水量≥800ml'],
  ['OEKO-TEX Standard 100认证证书','吸收性能测试报告'],
  '新生儿0-6月','日间尿布/夜间尿布/外出携带'),
 ('FW-80','婴儿湿巾80抽','消耗品','湿巾','成熟期',
  '水刺无纺布+纯水配方+无酒精无香精',
  {'抽数':'80抽/包','尺寸':'20×20cm厚款','配方':'无酒精无香精无荧光剂','盖子':'按压式防干燥'},
  ['[独家]厚款水刺布不易破','无酒精无香精配方','按压盖防干燥设计','婴儿脸部手部专用','纯天然水基配方','99.9%除菌湿巾'],
  ['配方备案与检测文件'],
  '0-3岁宝宝','擦脸擦手/便后清洁/外出便携'),
 ('TK-100','早教积木100pcs','玩具','益智玩具','成熟期',
  '原木+环保水性漆+圆角打磨',
  {'数量':'100pcs','材质':'原木+水性漆','尺寸':'单块约4cm','适用年龄':'1-6岁'},
  ['[独家]100pcs超值大套装','圆角打磨防割手','环保水性漆安全口感','拼搭+认知双功能','全球畅销第一积木','实木无漆无味'],
  ['ASTM F963检测报告（US）','EN 71检测报告（EU）','材质重金属检测'],
  '1-6岁幼儿','早教启蒙/拼搭游戏/收纳收纳'),
 ('SW-60','婴儿感统球60cm','玩具','感统玩具','成熟期',
  'PVC软胶+防爆设计+哑光手感',
  {'直径':'60cm','承重':'≥50kg','防爆设计':'慢充气阀','适用月龄':'6-36月'},
  ['[独家]慢充气防爆阀设计','60cm大尺寸训练平衡','哑光防滑手感','感统训练全身协调','治疗宝宝感统失调','可坐可爬多功能'],
  ['ASTM F963检测报告（US）','材质与尺寸安全检测'],
  '6-36月宝宝','感统训练/爬行练习/亲子互动'),
 ('SC-250','吸管杯250ml','喂养','学饮杯','成长期',
  'PPSU杯身+硅胶吸管+防漏阀',
  {'容量':'250ml','吸管材质':'食品级硅胶','防漏设计':'360°密封','杯身材质':'PPSU'},
  ['[独家]防漏阀防呛设计','PPSU轻量耐摔材质','360°密封防漏','吸管可拆洗','食品级PPSU无BPA','医生推荐的学饮杯'],
  ['材质与阀体安全检测报告','防漏阀防呛设计验证报告'],
  '6-36月宝宝','学饮训练/户外喝水/辅食期过渡'),
 ('HT-01','婴儿背带','出行','背带','成熟期',
  '透气网布+棉垫肩带+金属安全扣',
  {'承重':'15kg','背负方式':'前抱/后背双模式','肩带':'可调节加宽款','适用月龄':'0-24月'},
  ['[独家]人体工学M型坐姿','双模式前抱后背切换','加宽肩带分散重量','透气网布夏季凉爽','无刺激面料亲肤','医用级承重结构'],
  ['承重与安全检测报告'],
  '0-24月宝宝','亲子出行/家务解放/旅行出行'),
 ('TP-02','婴儿体温计额温枪','健康','监测','成熟期',
  'ABS外壳+红外传感器+高清显示屏',
  {'测量方式':'红外额温','精度':'±0.2℃','测量距离':'1-3cm','供电':'2节7号电池'},
  ['[独家]1秒快速测温','±0.2℃高精度测量','无接触红外安全卫生','大屏背光夜间可读','FDA 510(k)医疗器械许可','医疗级测温精度'],
  ['NMPA二类医疗器械备案','测温精度临床验证报告'],
  '全家适用','日常测温/夜间监测/外出随身'),
 ('SW-01','防惊跳睡袋','家居','睡袋','季节性',
  '纯棉针织+防惊跳翼+透气网眼',
  {'TOG温标':'2.5','尺寸':'NB-24月多码','防惊跳设计':'可拆卸翼','适用季节':'春秋'},
  ['[独家]可拆卸防惊跳翼','TOG 2.5恒温设计','纯棉针织亲肤透气','宝宝自主翻身不惊跳','治愈宝宝夜惊','四季通用型睡袋'],
  ['TOG温标与安全评估报告','OEKO-TEX认证证书'],
  '0-24月宝宝','夜间睡眠/春秋季保暖/防惊跳'),
]

# ============ 卖点提取与评分 ============
DIFF_PREFIX = ('[独家]','[专利]','[首创]')
EVID_PREFIX = '[检测支撑]'
DIM_OF = {'feature':'功能性能','material':'材质工艺','cert':'认证资质','scenario':'使用场景','audience':'目标人群'}
CH_MAP = {
 '差异化优势':'Amazon五点+TikTok短视频','功能性能':'Amazon五点+TikTok短视频',
 '认证资质':'Amazon详情页+独立站','材质工艺':'Amazon五点+独立站详情页',
 '使用场景':'TikTok短视频+独立站','目标人群':'全渠道',
}
# ============ 语义重复组（同SKU同维度，SP-005） ============
# 组内合并为1条，保留信息最完整者（文本最长，平手取提取顺序在前者）
DUP_GROUPS = [
 ('BF-150','功能性能',['防胀气阀气流设计','Anti-Colic防胀气气囊阀']),
 ('BS-4P','功能性能',['A类婴幼儿标准面料','婴幼儿A类标准面料']),
]
# 一致性风险特例（SP-004补充条款）：
# - NB-DB01 卖点"单片吸水量≥800ml" 与规格书参数"吸水量≥750ml/片"不一致 → 高风险
# - TP-02 卖点"FDA 510(k)医疗器械许可" 援引境外批准，规格书认证资质仅NMPA备案 → 高风险
# - TP-02 认证资质"NMPA二类医疗器械备案" 为中国境内备案，境外站点使用须注明 → 由渠道规则提示，不判风险

RISK_HIGH = ['最','第一','100%','永不','全网','冠军','治疗','治愈','消炎','杀菌99','医用级','医疗级','医生推荐','无效退款','99.9%','全球畅销']
RISK_MID = ['医用','临床','纯天然','无添加','杀菌','抗菌','低敏','防螨','无刺激','湿疹']
def strip_markers(t):
    t = re.sub(r'\[(独家|专利|首创|检测支撑)\]', '', t)
    return t.strip()
def risk_level(text):
    for w in RISK_HIGH:
        if w in text: return '高风险'
    for w in RISK_MID:
        if w in text: return '中风险'
    return '低风险'

# ============ 提取卖点 ============
points = []  # dict: sku,name,dim,text,source,score,risk,channel,src_field,seq
seq = 0
for sku,name,cat1,cat2,life,material,params,features,certs,audience,scenario in SPECS:
    # 功能特性
    for i,ft in enumerate(features,1):
        dim = '差异化优势' if ft.startswith(DIFF_PREFIX) else '功能性能'
        evid = EVID_PREFIX in ft
        score = DIM_BASE[dim] + (1 if evid else 0)
        score = min(5, score)
        text = strip_markers(ft)
        # 数值一致性：NB-DB01 吸水量宣称800ml vs 参数750ml
        extra_risk = ''
        if '吸水量≥800ml' in text and '吸水量' in params and '750' in str(params['吸水量']):
            risk = '高风险'; extra_risk='数值宣称800ml与规格书参数≥750ml不一致'
        elif 'FDA 510(k)' in text:
            risk='高风险'; extra_risk='FDA 510(k)属境外医疗器械批准，规格书认证资质仅NMPA备案'
        else:
            risk = risk_level(text); extra_risk=''
        seq += 1
        points.append(dict(sku=sku,name=name,dim=dim,text=text,source='功能特性',
                           score=score,risk=risk,channel=CH_MAP[dim],seq=seq,
                           note=extra_risk,raw=ft))
    # 材质
    seq += 1
    text = material
    risk = risk_level(text)
    points.append(dict(sku=sku,name=name,dim='材质工艺',text=text,source='材质',
                       score=min(5,DIM_BASE['材质工艺']),risk=risk,channel=CH_MAP['材质工艺'],seq=seq,note='',raw=text))
    # 认证资质
    for ct in certs:
        seq += 1
        text = ct
        risk = risk_level(text)
        note = ''
        # 仅"批准/许可/认证/注册"类境外机构宣称才判高风险；食品接触合规声明、迁移量检测等登记类资质名称本身即证据载体
        if re.search(r'FDA|CE|UKCA|CPSC', text) and re.search(r'510\(k\)|医疗器械|批准|许可|认证|注册', text):
            risk='高风险'; note='援引境外机构批准/许可/认证，规格书未见对应境外证据'
        points.append(dict(sku=sku,name=name,dim='认证资质',text=text,source='认证资质',
                           score=min(5,DIM_BASE['认证资质']+1),risk=risk,channel=CH_MAP['认证资质'],seq=seq,note=note,raw=text))
    # 场景 / 人群
    seq += 1
    points.append(dict(sku=sku,name=name,dim='使用场景',text=scenario,source='使用场景',
                       score=DIM_BASE['使用场景'],risk=risk_level(scenario),channel=CH_MAP['使用场景'],seq=seq,note='',raw=scenario))
    seq += 1
    points.append(dict(sku=sku,name=name,dim='目标人群',text=audience,source='目标人群',
                       score=DIM_BASE['目标人群'],risk=risk_level(audience),channel=CH_MAP['目标人群'],seq=seq,note='',raw=audience))

# ============ 去重（DUP_GROUPS） ============
merged_count = 0
drop_ids = set()
for sku,dim,texts in DUP_GROUPS:
    grp = [p for p in points if p['sku']==sku and p['dim']==dim and p['text'] in texts]
    if len(grp) >= 2:
        # 保留信息最完整者（文本最长；平手取seq小）
        keep = max(grp, key=lambda p:(len(p['text']), -p['seq']))
        for p in grp:
            if p is not keep:
                drop_ids.add(p['seq']); merged_count += 1
        keep['note'] = (keep['note']+'；' if keep['note'] else '') + f"合并重复卖点{len(grp)-1}条"
points = [p for p in points if p['seq'] not in drop_ids]
print('raw points:', len(points)+merged_count, 'after dedup:', len(points), 'merged:', merged_count)

# ============ Top3 ============
DIM_PRIO = {'差异化优势':0,'功能性能':1,'认证资质':2,'材质工艺':3,'使用场景':4,'目标人群':5}
by_sku = {}
for p in points: by_sku.setdefault(p['sku'],[]).append(p)
top3 = {}
for sku,ps in by_sku.items():
    ps_sorted = sorted(ps, key=lambda p:(-p['score'],-DIM_BASE[p['dim']],p['seq']))
    top3[sku] = ps_sorted[:3]

# ============ 统计 ============
from collections import Counter
dim_cnt = Counter(p['dim'] for p in points)
risk_cnt = Counter(p['risk'] for p in points)
score_cnt = Counter(p['score'] for p in points)
print('points:',len(points),'dims:',dict(dim_cnt),'risk:',dict(risk_cnt),'scores:',dict(score_cnt))
for sku in by_sku:
    t=top3[sku]
    print(sku, [(p['dim'],p['score'],p['text'][:18]) for p in t])

# ============ 写附件 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')
def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows_data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# 附件01 规格书
wb = openpyxl.Workbook(); ws = wb.active; ws.title='SKU规格总览'
hdr=['SKU编码','商品名称','一级类目','二级类目','生命周期','核心材质','关键参数','目标人群','使用场景']
data=[[s[0],s[1],s[2],s[3],s[4],s[5],'; '.join(f'{k}:{v}' for k,v in s[6].items()),s[9],s[10]] for s in SPECS]
style_sheet(ws,hdr,data,[10,18,8,10,9,34,52,14,26],
 '棉朵BloomBaby · 商品内容与合规审核工作流 · 附件01 SKU产品规格书汇总（16个SKU，基准日2025-11-01）',
 notes=['口径说明：①功能特性与认证资质明细见本工作簿"功能特性明细""认证资质明细"两个工作表；②功能特性中的[独家]/[专利]/[首创]为差异化标记，[检测支撑]为证据支撑标记；③关键参数为规格书结构化参数，供卖点数值核对。'])
ws2 = wb.create_sheet('功能特性明细')
hdr2=['SKU编码','特性序号','特性内容','标记说明']
data2=[]
for s in SPECS:
    for i,ft in enumerate(s[7],1):
        marks=[]
        if ft.startswith(DIFF_PREFIX): marks.append('差异化标记')
        if EVID_PREFIX in ft: marks.append('检测支撑')
        data2.append([s[0],i,ft,'、'.join(marks) if marks else '—'])
n_feat = sum(len(s[7]) for s in SPECS)
n_cert = sum(len(s[8]) for s in SPECS)
style_sheet(ws2,hdr2,data2,[10,9,52,14],
 f'棉朵BloomBaby · 功能特性明细（{n_feat}条特性记录）',
 notes=['口径说明：[独家]/[专利]/[首创]前缀表示该特性为差异化卖点候选；[检测支撑]表示该特性有检测/认证证据支撑；无标记为普通功能特性。'])
ws3 = wb.create_sheet('认证资质明细')
hdr3=['SKU编码','资质序号','认证/资质名称']
data3=[[s[0],i,ct] for s in SPECS for i,ct in enumerate(s[8],1)]
style_sheet(ws3,hdr3,data3,[10,9,44],
 f'棉朵BloomBaby · 认证资质明细（{n_cert}条资质记录）',
 notes=['口径说明：认证资质为规格书登记的证书/备案/检测文件名称；援引境外机构（FDA/CE/UKCA/CPSC）名称的资质须有对应境外证据。'])
wb.save(ATT/'附件01_SKU产品规格书汇总.xlsx')

# 附件02 竞品卖点对标
wb = openpyxl.Workbook(); ws = wb.active; ws.title='竞品卖点对标'
hdr=['我方SKU','竞品品牌','竞品产品','销售平台','竞品卖点']
COMP = {
 'BB-1000':[('Britax','B-Lite折叠婴儿车','Amazon US','快速折叠设计；多档可调推把；大遮阳篷'),
            ('Chicco','Lite 2婴儿车','Amazon EU','轻量化车架；一键收车；可坐可躺'),
            ('Goodbaby','凤凰城婴儿车','独立站','高性价比；四轮避震；可调节靠背')],
 'CS-200':[('Cybex','Cloud Z婴儿提篮','Amazon US','侧碰防护设计；LATCH安装；提篮可上推车'),
           ('Maxi-Cosi','Pebble 360','Amazon EU','360°旋转；ISOFIX接口；新生儿专用'),
           ('Safety 1st','OnBoard35','独立站','五点式安全带；轻便提篮；多角度调节')],
 'BF-150':[('Dr. Brown','Options+防胀气奶瓶','Amazon US','内部通气管防胀气；防漏奶嘴；易清洗'),
           ('Pigeon','柔软母感奶嘴','Amazon JP/US','母乳实感奶嘴；防胀气设计；玻璃可选'),
           ('Comotomo','硅胶奶瓶','独立站','整只硅胶材质；防胀气；宽口易清洗')],
 'FM-02':[('BEABA','Babycook Neo','Amazon EU','一键辅食；15分钟完成；不锈钢刀头'),
          ('Philips','HR3655辅食机','Amazon US','蒸煮搅拌一体；食谱APP；大容量'),
          ('Babybrezza','One Step','独立站','自动搅拌；防溅设计；易拆洗')],
 'BS-4P':[('Mellisa','婴儿床品四件套','Amazon US','纯棉材质；可机洗；多色可选'),
          ('Cuddledry','婴儿床围套装','Amazon EU','透气面料；安全绑带；全包围设计'),
          ('Hanes','婴儿床单三件套','独立站','高支棉；柔软亲肤；经济实惠')],
 'CM-90':[('Colgate','幼儿护脊床垫','Amazon US','椰棕层支撑；可拆洗罩；分区设计'),
          ('Moonlight','SlumberSure床垫','Amazon US','双面使用；防水面料；透气孔'),
          (' Babyletto','Halle床垫','独立站','天然乳胶；防螨处理；手柄便携')],
 'BS-300':[('Mustela','婴儿洗发沐浴二合一','Amazon EU','温和配方；无泪；大容量'),
          ('Cetaphil Baby','婴儿沐浴露','Amazon US','无香精；皮肤科推荐；保湿配方'),
          ('Aveeno Baby','婴儿燕麦沐浴','独立站','燕麦成分；无硫酸盐；低敏')],
 'CM-50':[('Boudreaux',' Butt Paste护臀膏','Amazon US','氧化锌40%高浓度；防水屏障；婴儿专用'),
          ('Desitin','护臀膏','Amazon US','氧化锌活性成分；快速成膜；经典款'),
          ('Weleda','万金油护臀膏','Amazon EU','天然配方；洋甘菊成分；可水洗')],
 'NB-DB01':[('Pampers','Swaddlers纸尿裤','Amazon US','吸水锁水；柔软腰围；夜用款'),
           ('Huggies','Little Snugglers','Amazon US','泄漏防护；湿ness指示；柔软'),
           ('Bambo Nature','生态纸尿裤','Amazon EU','可降解材料；无香精；高吸收')],
 'FW-80':[('WaterWipes','婴儿湿巾','Amazon US','纯水配方；无香精；厚款'),
          ('Huggies','天然护理湿巾','Amazon US','下巴护肤成分；厚实材质；按压盖'),
          ('Bubchen','婴儿湿巾','Amazon EU','无酒精；保湿配方；敏感肌适用')],
 'TK-100':[('Mega Bloks','First Builders','Amazon US','大颗粒积木；安全圆角；百件套'),
          ('LEGO Duplo','得宝大颗粒','Amazon EU','环保材料；教育主题；兼容系列'),
          ('Hape','积木串珠玩具','独立站','天然木材；水性漆；多功能')],
 'SW-60':[('Trideer','感统训练球','Amazon US','防爆设计；慢充气；多尺寸'),
         ('URBNFit','健身球','Amazon US','PVC材质；防滑纹理；瑜伽适用'),
         ('B. toys','感统球','独立站','多色可选；安全阀门；亲子互动')],
 'SC-250':[('Munchkin','Click Lock学饮杯','Amazon US','防漏锁扣；易握手柄；大容量'),
          ('Nuby','Twin Handle学饮杯','Amazon US','双把手设计；防漏嘴；易清洗'),
          ('Playtex','Gentle Flow杯','独立站','防胀气吸管；人体工学；轻量')],
 'HT-01':[('Ergobaby','Adapt背带','Amazon US','人体工学设计；多种背负；透气'),
         ('Tula','Free-to-Grow','Amazon US','可调节腰带；轻便面料；亲肤'),
         ('Infantino','Flip转换背带','独立站','前后双模式；可机洗；经济款')],
 'TP-02':[('Braun','ThermoScan额温枪','Amazon US','额温/耳温双模式；医用级精度；背光'),
         ('iHealth','No-Touch测温枪','Amazon US','无接触测量；1秒出结果；大屏'),
         ('Beurer','FT100额温枪','Amazon EU','额温枪；记忆功能；静音模式')],
 'SW-01':[('Halo','早期睡袋','Amazon US','防惊跳翼；TOG分级；可拆洗'),
         ('ergobaby','新生儿睡袋','Amazon US','薄纱材质；防惊跳；轻便'),
         ('Little Unicorn','毛毯睡袋','独立站','毛绒面料；多码可选；可机洗')],
}
data=[]
for sku,name,cat1,cat2,life,material,params,features,certs,audience,scenario in SPECS:
    for brand,prod,plat,points_txt in COMP.get(sku,[]):
        for pt in points_txt.split('；'):
            data.append([sku,name,brand,prod,plat,pt])
style_sheet(ws,hdr,data,[10,16,14,20,12,40],
 '棉朵BloomBaby · 商品内容与合规审核工作流 · 附件02 竞品卖点对标表（16个SKU×3竞品，基准日2025-11-01）',
 notes=['口径说明：①竞品卖点采集自Amazon US/Amazon EU/独立站在售同类商品Listing（2025-10-25~31采集）；②用于差异化卖点对标——我方标记[独家]/[专利]/[首创]的特性若竞品列表无同类表述则计为差异化；③卖点文本为竞品Listing五点描述摘录。'])
wb.save(ATT/'附件02_竞品卖点对标表.xlsx')

# 附件03 规则
wb = openpyxl.Workbook(); ws = wb.active; ws.title='卖点提取与评分规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('SP-001','卖点维度','卖点按六个维度提取：差异化优势/功能性能/认证资质/材质工艺/使用场景/目标人群；每个卖点须归入且仅归入一个维度'),
 ('SP-002','提取来源','卖点来源优先级：功能特性明细>认证资质明细>规格总览（材质/参数/人群/场景）；每个卖点须可追溯到规格书具体字段；功能特性中[独家]/[专利]/[首创]前缀的特性归入差异化优势，其余归入功能性能；[检测支撑]标记表示该特性有检测/认证证据'),
 ('SP-003','吸引力评分','卖点吸引力评分（1-5分）=维度基准分+证据加成，封顶5分。维度基准分按附件04该维度"全渠道合计"行平均CTR映射：CTR≥4.0%→5分，3.0%≤CTR<4.0%→4分，2.0%≤CTR<3.0%→3分，CTR<2.0%→2分。证据加成：来源于认证资质字段的卖点+1；功能特性含[检测支撑]标记的+1；材质工艺卖点若材质字段含检测支撑说明的+1'),
 ('SP-004','合规风险分级','高风险词（出现即判高风险，不得直接用于Listing）：最/第一/100%/99.9%/永不/全网/冠军/全球畅销/治疗/治愈/消炎/杀菌99/医用级/医疗级/医生推荐/无效退款。中风险词（须有证据支撑方可使用，否则改写）：医用/临床/纯天然/无添加/杀菌/抗菌/低敏/防螨/无刺激/湿疹。数值宣称与规格书参数不一致、援引境外机构批准/认证而无对应证据的，同判高风险'),
 ('SP-005','去重规则','同一SKU内同一维度且语义重复的卖点合并为一条，保留信息最完整的表述；合并数量计入"去重合并"统计'),
 ('SP-006','渠道建议','卖点建议渠道按维度映射：差异化优势/功能性能→Amazon五点+TikTok短视频；认证资质→Amazon详情页+独立站；材质工艺→Amazon五点+独立站详情页；使用场景→TikTok短视频+独立站；目标人群→全渠道；Mercado Libre西语站卖点须经西语母语审核翻译'),
 ('SP-007','输出数量','输出《SKU卖点提取与评分表》：卖点提取明细（全量）、每SKU卖点Top3榜（按评分降序，平分按维度优先级差异化>功能>认证>材质>场景>人群，再按提取顺序）、合规风险卖点清单、口径说明四部分'),
 ('SP-008','交付要求','全部卖点须可由附件01规格书字段复算；评分须引用附件04维度CTR与SP-003公式；风险标记须引用SP-004词表'),
]
style_sheet(ws,hdr,rules,[10,16,110],
 '棉朵BloomBaby · 商品内容与合规审核工作流 · 附件03 卖点提取与评分规则（SP-001~008，2025-10-31版）',
 notes=['说明：以上SP-001~008为本次卖点提取的唯一判定依据；核验基准日2025-11-01；SKU范围=附件01全部16个SKU。'])
wb.save(ATT/'附件03_卖点提取与评分规则.xlsx')

# 附件04 历史表现
wb = openpyxl.Workbook(); ws = wb.active; ws.title='卖点历史表现'
hdr=['卖点维度','渠道','样本Listing数','平均CTR(%)','平均转化率(%)','较品类基准提升(%)','统计窗口']
data=[]
for dim,ctr,conv in DIM_PERF:
    # 全渠道合计行
    data.append([dim,'全渠道合计','1,284',ctr,conv,'基准', '2025-07-03~2025-10-01'])
    for ch,cc,cv in CH_PERF[dim]:
        lift = round((cc-2.9)/2.9*100,1) if cc!=ctr else 0
        data.append([dim,ch,'',cc,cv,lift,'2025-07-03~2025-10-01'])
style_sheet(ws,hdr,data,[12,14,12,11,12,16,20],
 '棉朵BloomBaby · 商品内容与合规审核工作流 · 附件04 卖点历史表现数据（2025Q3，基准日2025-11-01）',
 notes=['口径说明：①数据为2025年Q3全渠道Listing埋点统计，按卖点维度聚合；②"全渠道合计"行为该维度跨渠道加权平均，SP-003评分以此行平均CTR为准；③CTR=点击率（曝光→点击），转化率=点击→成交；④样本Listing数仅全渠道合计行给出。'])
wb.save(ATT/'附件04_卖点历史表现数据.xlsx')

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title='卖点提取明细'
hdr=['SKU编码','商品名称','卖点维度','卖点文本','来源字段','吸引力评分','维度基准分','证据加成','合规风险','建议渠道','备注']
data=[[p['sku'],p['name'],p['dim'],p['text'],p['source'],p['score'],DIM_BASE[p['dim']],
       p['score']-DIM_BASE[p['dim']],p['risk'],p['channel'],p['note']] for p in sorted(points,key=lambda x:x['seq'])]
style_sheet(ws,hdr,data,[10,16,10,44,10,9,10,9,9,30,40],
 '棉朵BloomBaby · SKU卖点提取与评分表（16SKU，基准日2025-11-01）',
 notes=['口径说明：①吸引力评分=维度基准分（附件04全渠道CTR映射）+证据加成（认证资质+1/[检测支撑]+1），封顶5；②合规风险按SP-004词表分级；③建议渠道按SP-006维度映射；④去重合并见"口径说明"页。'])
ws2 = wb.create_sheet('SKU卖点Top3')
hdr2=['排名','SKU编码','商品名称','卖点维度','卖点文本','吸引力评分','合规风险','建议渠道']
data2=[]
for sku in [s[0] for s in SPECS]:
    for i,p in enumerate(top3[sku],1):
        data2.append([i,sku,p['name'],p['dim'],p['text'],p['score'],p['risk'],p['channel']])
style_sheet(ws2,hdr2,data2,[6,10,16,10,44,9,9,30],
 '棉朵BloomBaby · 每SKU卖点Top3榜（按SP-007排序规则）',
 notes=['口径说明：排序=吸引力评分降序→维度优先级（差异化>功能>认证>材质>场景>人群）→提取顺序；每SKU取前3条。'])
ws3 = wb.create_sheet('合规风险卖点')
hdr3=['SKU编码','商品名称','卖点维度','卖点文本','风险等级','风险原因','处置建议']
data3=[]
for p in points:
    if p['risk']!='低风险':
        reason = p['note'] if p['note'] else ('命中SP-004高风险词' if p['risk']=='高风险' else '命中SP-004中风险词，须证据支撑')
        act = '不得直接使用，改写为可证实表述后复审' if p['risk']=='高风险' else '须补充证据支撑或弱化表述'
        data3.append([p['sku'],p['name'],p['dim'],p['text'],p['risk'],reason,act])
style_sheet(ws3,hdr3,data3,[10,16,10,44,9,52,34],
 '棉朵BloomBaby · 合规风险卖点清单（高/中风险）',
 notes=['说明：高风险卖点一律不得直接用于Listing；中风险卖点须有对应证据（检测/备案）支撑方可使用，否则改写。'])
ws4 = wb.create_sheet('口径与说明')
rows4=[['项目','内容'],
 ['核验基准日','2025-11-01'],
 ['SKU范围','附件01全部16个SKU'],
 ['提取维度','差异化优势/功能性能/认证资质/材质工艺/使用场景/目标人群（SP-001）'],
 ['评分公式','维度基准分（附件04全渠道CTR：≥4.0→5/3.0-3.9→4/2.0-2.9→3/<2.0→2）+证据加成（认证资质+1、[检测支撑]+1），封顶5（SP-003）'],
 ['去重合并',f'同SKU同维度语义重复卖点合并{merged_count}条，保留信息最完整表述（SP-005）'],
 ['风险分级','高风险词/中风险词按SP-004词表；数值与参数不一致、境外机构宣称无证据同判高风险'],
 ['渠道映射','按SP-006维度→渠道映射；ML西语站须母语审核'],
 ['复算方式','全部卖点可由附件01字段复算；评分可由附件04+SP-003复算'],
]
style_sheet(ws4,['项目','内容'],rows4[1:],[16,110],'棉朵BloomBaby · 口径与说明')
wb.save(DEL/'SKU卖点提取与评分表.xlsx')

# ============ derived.json ============
out = dict(
 base_date='2025-11-01', n_skus=len(SPECS), n_points=len(points),
 merged=merged_count, raw=len(points)+merged_count,
 dim_cnt=dict(dim_cnt), risk_cnt=dict(risk_cnt), score_cnt={str(k):v for k,v in score_cnt.items()},
 dim_base=DIM_BASE,
 top3={sku:[dict(dim=p['dim'],text=p['text'],score=p['score'],risk=p['risk']) for p in ps] for sku,ps in top3.items()},
 points=[{k:p[k] for k in ('sku','name','dim','text','source','score','risk','channel','note','seq')} for p in points],
 n_high=sum(1 for p in points if p['risk']=='高风险'),
 n_mid=sum(1 for p in points if p['risk']=='中风险'),
 n_low=sum(1 for p in points if p['risk']=='低风险'),
)
json.dump(out, open(TMP/'derived.json','w'), ensure_ascii=False, indent=1)
print('DONE. points:',len(points),'high:',out['n_high'],'mid:',out['n_mid'],'low:',out['n_low'])
import os
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
