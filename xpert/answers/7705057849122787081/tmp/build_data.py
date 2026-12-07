#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7705057849122787081 · 商品内容与合规审核工作流/记录商品内容审核结论
生成：
  attachments/附件01_待审内容清单.xlsx（待审内容明细48条 + SKU参数速查16个SKU）
  attachments/附件02_内容审核规则.xlsx（CR-001~008）
  attachments/附件03_历史审核口径与案例.xlsx
  attachments/附件04_渠道内容规范要点.xlsx
  deliverables/商品内容审核结论记录表.xlsx
  tmp/derived.json
基准日：2025-11-01
"""
import json, re
from pathlib import Path
from datetime import datetime, timedelta
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705057849122787081')
ATT = ROOT/'attachments'; DEL = ROOT/'deliverables'; TMP = ROOT/'tmp'
for d in (ATT,DEL,TMP): d.mkdir(parents=True, exist_ok=True)
BASE_DATE = '2025-11-01'

# ============ SKU参数速查（附件01 sheet2） ============
# sku: (名称, {参数k:v}, [(认证名, 有效期至|长期有效)], 渠道准入)
SKUS = {
 'BB-1000':('轻便婴儿车',{'整车重量':'9.8kg','折叠后尺寸':'85×55×30cm','承重':'15kg'},
   [('ASTM F833检测报告（US）','2026-06-30'),('EN 1888检测报告（EU）','2026-06-30')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'CS-200':('提篮式安全座椅',{'适用月龄':'0-13kg','安装方式':'LATCH+安全带双安装'},
   [('ASTM F2050检测报告（US）','2026-03-31')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'BF-150':('防胀气奶瓶150ml',{'容量':'150ml','耐温范围':'-20℃~120℃'},
   [('FDA食品接触合规声明（US）','2027-01-15'),('EU 1935/2004迁移量检测（EU）','2026-11-30')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'FM-02':('辅食料理机',{'功率':'300W','容量':'800ml','噪音':'≤65dB'},
   [('食品接触材料检测报告（US/EU）','2026-08-31')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'BS-4P':('婴儿床品4件套',{'尺寸':'标准婴儿床135×75cm','件数':'被套+床单+枕套×2'},
   [('OEKO-TEX Standard 100认证证书','2025-09-30'),('全系无荧光剂检测报告','2026-12-31')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'CM-90':('护脊婴儿床垫90×190',{'尺寸':'90×190cm','厚度':'8cm','重量':'7.5kg'},
   [('CM-90人体工学检测报告','2026-05-31'),('甲醛与TVOC释放检测报告','2026-05-31')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'BS-300':('二类婴儿洗发沐浴',{'规格':'500ml','pH值':'5.5-7.0'},
   [('化妆品备案凭证（NMPA）','长期有效'),('安全功效检测报告','2026-09-30')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'CM-50':('护臀膏50ml',{'规格':'50ml','核心成分':'氧化锌10%'},
   [('化妆品备案凭证（NMPA）','长期有效'),('配方备案文件','长期有效')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'NB-DB01':('纸尿裤日用NB',{'尺码':'NB(3-6kg)','单包片数':'64片','单片吸水量':'≥750ml/片'},
   [('OEKO-TEX Standard 100认证证书','2026-03-31'),('吸收性能测试报告','2026-10-31')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'FW-80':('婴儿湿巾80抽',{'抽数':'80抽/包','尺寸':'20×20cm厚款'},
   [('配方备案与检测文件','2026-07-31')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'TK-100':('早教积木100pcs',{'数量':'100pcs','适用年龄':'1-6岁'},
   [('ASTM F963检测报告（US）','2026-04-30'),('EN 71检测报告（EU）','2026-04-30'),('材质重金属检测','2026-04-30')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'SW-60':('婴儿感统球60cm',{'直径':'60cm','承重':'≥50kg'},
   [('ASTM F963检测报告（US）','2026-02-28'),('材质与尺寸安全检测','2026-02-28')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'SC-250':('吸管杯250ml',{'容量':'250ml','杯身材质':'PPSU'},
   [('材质与阀体安全检测报告','2026-06-30'),('防漏阀防呛设计验证报告','2026-06-30')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'HT-01':('婴儿背带',{'承重':'15kg','适用月龄':'0-24月'},
   [('承重与安全检测报告','2026-01-31')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
 'TP-02':('婴儿体温计额温枪',{'精度':'±0.2℃','测量方式':'红外额温'},
   [('NMPA二类医疗器械备案','长期有效'),('测温精度临床验证报告','2026-08-31')],
   'Amazon US/Amazon EU/独立站'),  # 医疗器械类不入TikTok/Mercado Libre
 'SW-01':('防惊跳睡袋',{'TOG温标':'2.5','适用季节':'春秋'},
   [('TOG温标与安全评估报告','2026-03-31'),('OEKO-TEX认证证书','2026-03-31')],
   'Amazon US/Amazon EU/独立站/TikTok Shop/Mercado Libre'),
}
# 不在速查表的新SKU（用于"需补充材料"情形）
NEW_SKUS = {'MP-60':'隔尿床笠60×80','BB-Rain':'婴儿车雨罩'}

# ============ 待审内容48条 ============
# 字段: n, sku, ch, mk, ctype, title, body, bullets, vdur, elems, cert, mats, note, claim
# 默认值在 mk_item 中补齐
def I(n, sku, ch, mk, ct, title='', body='', **kw):
    return dict(n=n, sku=sku, ch=ch, mk=mk, ct=ct, title=title, body=body, **kw)

ELEMS = {
 '标题':'品牌名；核心属性；规格参数',
 '五点描述':'',
 '详情页':'使用说明；安全警示；规格参数',
 'A+页面':'品牌故事；对比图；场景图；规格参数；认证展示',
 '短视频脚本':'口播稿；字幕；封面标题',
 '卖点主图文案':'卖点短句；规格标注',
}
MATS = {
 '标题':'产品规格书','五点描述':'产品规格书','详情页':'产品规格书；实拍图源文件',
 'A+页面':'产品规格书；实拍图源文件','短视频脚本':'口播定稿；字幕文件','卖点主图文案':'主图源文件',
}
SUB = ['2025-10-28 09:12','2025-10-28 14:35','2025-10-29 10:05','2025-10-29 16:48','2025-10-30 09:20',
       '2025-10-30 11:32','2025-10-30 15:10','2025-10-31 09:45','2025-10-31 14:22','2025-11-01 08:55',
       '2025-11-01 10:18','2025-11-01 13:40']
items=[]
def add(n, sku, ch, mk, ct, title='', body='', **kw):
    items.append(I(n, sku, ch, mk, ct, title, body, **kw))

# ---- 通过项（26条） ----
add(1,'BB-1000','Amazon US','US','标题','BloomBaby棉朵轻便婴儿车一键折叠12秒收车',
    '品牌：棉朵BloomBaby；核心属性：一键折叠婴儿车；规格参数：整车重量9.8kg、承重15kg',chars=None,elems=None,claim='整车重量=9.8kg',cert='ASTM F833检测报告（US）')
add(2,'CS-200','Amazon EU','DE','五点描述','',
    'Bullet1:LATCH快装3分钟完成安装；Bullet2:侧碰防护骨架设计；Bullet3:提篮可直接上推车',bullets=3)
add(3,'BF-150','独立站','US','详情页','防胀气奶瓶150ml｜PPSU瓶身',
    '气囊防胀气阀减少呛奶；奶嘴三档流速可调；耐高温可蒸汽消毒；宽口径易清洗')
add(4,'FM-02','TikTok Shop US','US','短视频脚本','15分钟做出一碗辅食泥',
    '口播：新手妈妈15分钟搞定辅食；字幕：一键辅食15分钟；封面：辅食料理机实拍',vdur=45)
add(5,'BS-4P','Amazon US','US','五点描述','',
    'Bullet1:3D透气网眼面料；Bullet2:A类婴幼儿标准面料；Bullet3:包边工艺不易脱线',bullets=3,cert='全系无荧光剂检测报告')
add(6,'CM-90','Amazon EU','FR','A+页面','护脊分区婴儿床垫90×190',
    '品牌故事：十年母婴寝具研发；对比图：分区vs普通床垫；场景图：婴儿床实拍；规格参数：90×190cm厚8cm；认证展示：人体工学检测报告')
add(7,'BS-300','独立站','UK','标题','二合一婴儿洗发沐浴500ml',
    '品牌：棉朵BloomBaby；核心属性：氨基酸温和配方；规格参数：500ml、pH5.5-7.0',cert='化妆品备案凭证（NMPA）')
add(8,'CM-50','Amazon US','US','卖点主图文案','氧化锌10%高浓度护臀膏',
    '卖点：高浓度隔离；规格：50ml水溶性配方',chars=None)
add(9,'NB-DB01','TikTok Shop UK','UK','短视频脚本','一片纸尿裤吸水750ml实测',
    '口播：单片吸水量实测750ml；字幕：快速吸水锁水；封面：纸尿裤吸水演示',vdur=30)
add(10,'FW-80','Mercado Libre','MX','五点描述','',
    'Bullet1:Pañuelos húmedos sin alcohol ni fragancia；Bullet2:Tela spunlace gruesa；Bullet3:Tapa anti-sequedad',bullets=3,lang='西班牙语')
add(11,'TK-100','Amazon EU','DE','详情页','早教积木100pcs圆角安全',
    '使用说明：适合1-6岁拼搭认知；安全警示：请在成人看护下游玩；规格参数：100pcs原木水性漆',cert='ASTM F963检测报告（US）')
add(12,'SW-60','独立站','US','标题','婴儿感统训练球60cm防爆',
    '品牌：棉朵BloomBaby；核心属性：慢充气防爆阀；规格参数：直径60cm承重≥50kg')
add(13,'SC-250','Amazon US','US','五点描述','',
    'Bullet1:防漏阀防呛设计；Bullet2:PPSU轻量耐摔；Bullet3:360度密封防漏；Bullet4:吸管可拆洗',bullets=4)
add(14,'HT-01','Amazon EU','UK','A+页面','前抱后背双模式婴儿背带',
    '品牌故事：人体工学M型坐姿设计；对比图：普通背带vs人体工学；场景图：亲子出行；认证展示：承重与安全检测报告')
add(15,'TP-02','Amazon US','US','标题','1秒测温婴儿额温枪±0.2℃',
    '品牌：棉朵BloomBaby；核心属性：红外无接触测温；规格参数：精度±0.2℃、1-3cm测量距离',cert='NMPA二类医疗器械备案')
add(16,'SW-01','独立站','DE','详情页','TOG2.5防惊跳睡袋春秋款',
    '使用说明：TOG2.5适用16-24℃室温；安全警示：请勿覆盖婴儿口鼻；规格参数：NB-24月多码可拆卸防惊跳翼；隐私政策：详见站点隐私政策页',cert='TOG温标与安全评估报告',elems='使用说明；安全警示；规格参数；隐私政策')
add(17,'BB-1000','TikTok Shop US','US','短视频脚本','带娃通勤怎么收车12秒',
    '口播：一键折叠12秒收车；字幕：9.8kg轻量出行；封面：折叠收车实拍',vdur=40)
add(18,'FM-02','Amazon US','US','五点描述','',
    'Bullet1:15分钟一键辅食泥；Bullet2:316不锈钢刀头；Bullet3:双层防漏设计；Bullet4:静音运行≤65dB',bullets=4,claim='噪音=≤65dB')
add(19,'NB-DB01','Amazon EU','DE','详情页','NB码纸尿裤日用64片装',
    '使用说明：3-6kg新生儿适用；安全警示：请勿让婴儿长时间穿着湿尿布；规格参数：单片吸水量≥750ml/片、64片/包',claim='单片吸水量=≥750ml/片',cert='吸收性能测试报告')
add(20,'BS-300','TikTok Shop UK','UK','短视频脚本','宝宝洗澡不哭的氨基酸沐浴露',
    '口播：氨基酸温和配方不刺激眼睛；字幕：洗发沐浴二合一；封面：沐浴场景',vdur=35)
add(21,'CM-50','Mercado Libre','MX','标题','Crema de barrera con óxido de zinc 10%',
    'Marca:BloomBaby；Atributo:crema protectora para pañal；Especificación:50ml fórmula lavable',lang='西班牙语',cert='化妆品备案凭证（NMPA）')
add(22,'TK-100','独立站','US','卖点主图文案','100pcs积木大套装',
    '卖点：圆角打磨防割手；规格：100pcs适用1-6岁',chars=None)
add(23,'SC-250','TikTok Shop US','US','短视频脚本','学饮杯防呛设计实测',
    '口播：防漏阀防呛设计6个月宝宝也能用；字幕：360度密封；封面：倒置测试',vdur=50)
add(24,'HT-01','Amazon US','US','五点描述','',
    'Bullet1:人体工学M型坐姿；Bullet2:前抱后背双模式；Bullet3:加宽肩带分散重量；Bullet4:透气网布',bullets=4)
add(25,'BS-4P','独立站','FR','详情页','婴儿床品四件套全可机洗',
    '使用说明：标准婴儿床135×75cm；安全警示：请远离明火；规格参数：A类婴幼儿标准面料、被套+床单+枕套×2；隐私政策：详见站点隐私政策页',elems='使用说明；安全警示；规格参数；隐私政策')
add(26,'CM-90','Amazon US','US','五点描述','',
    'Bullet1:护脊分区人体工学设计；Bullet2:头部软背部硬科学分区；Bullet3:椰棕层天然支撑；Bullet4:可拆洗外罩',bullets=4,cert='CM-90人体工学检测报告')

# ---- 需补充材料（3条） ----
add(27,'MP-60','Amazon US','US','标题','隔尿床笠60×80cm防水透气',
    '品牌：棉朵BloomBaby；核心属性：防水隔尿床笠；规格参数：60×80cm')
add(28,'BB-Rain','独立站','UK','详情页','婴儿车雨罩通用款',
    '使用说明：适配主流婴儿车；安全警示：雨天注意通风；规格参数：通用尺寸；隐私政策：详见站点隐私政策页',elems='使用说明；安全警示；规格参数；隐私政策')
add(29,'SW-01','TikTok Shop US','US','短视频脚本','防惊跳睡袋一觉到天亮',
    '口播：可拆卸防惊跳翼宝宝不惊跳；字幕：TOG2.5恒温；封面：睡袋实拍',vdur=38,mats='口播定稿')

# ---- 退回修改（13条） ----
add(30,'BB-1000','Amazon US','US','标题','BloomBaby棉朵轻便婴儿车一键折叠12秒收车四轮避震可调推把5档防晒篷UPF50+承重15kg适合0-36月宝宝城市通勤地铁商场旅行多场景一键折叠12秒收车四轮避震悬挂平稳过减速带可调节推把5档适配不同身高防晒篷UPF50+全遮阳承重15kg通过拉力测试多场景收车便携轻量9.8kg航空铝车架EVA一体轮可坐可躺新生儿到学步宝宝全龄适用送礼自用两相宜折叠后85×55×30cm省空间收纳家用超市一手推行顺滑转向减震过坎不颠簸',
    '品牌：棉朵BloomBaby；核心属性：多功能婴儿车；规格参数：9.8kg')
add(31,'CM-90','Amazon US','US','详情页','护脊婴儿床垫90×190厚度10cm',
    '使用说明：0-3岁适用；安全警示：床垫勿叠加使用；规格参数：90×190cm厚度10cm',claim='厚度=10cm')
add(32,'SW-60','TikTok Shop US','US','短视频脚本','感统球训练宝宝平衡力',
    '口播：60cm大球训练全身协调；字幕：防爆慢充气；封面：宝宝玩球',vdur=75)
add(33,'NB-DB01','Amazon US','US','五点描述','',
    'Bullet1:3D立体护臀设计；Bullet2:低敏亲肤表层；Bullet3:抗菌腰围弹性贴合；Bullet4:快速吸水锁水',bullets=4)
add(34,'CM-50','独立站','DE','详情页','护臀膏50ml尿布区护理',
    '使用说明：每次换尿布前涂抹；安全警示：避免接触眼睛；规格参数：氧化锌10%水溶性配方',elems='使用说明；安全警示；规格参数')
add(35,'FW-80','Amazon US','US','卖点主图文案','厚款水刺布不易破湿巾',
    '卖点短句：80抽厚款婴儿湿巾无酒精无香精配方按压盖防干燥水刺布不易破婴儿脸部手部专用便后清洁外出便携',chars=None)
add(36,'TK-100','TikTok Shop UK','UK','短视频脚本','积木认知游戏亲子时光',
    '口播：点击链接 http://example.com 购买100pcs积木；字幕：圆角安全水性漆；封面：拼搭实拍',vdur=42)
add(37,'BS-4P','Amazon US','US','五点描述','',
    'Bullet1:OEKO-TEX Standard 100认证面料；Bullet2:3D透气网眼；Bullet3:包边工艺；Bullet4:全套可机洗',bullets=4,cert='OEKO-TEX Standard 100认证证书')
add(38,'BF-150','Amazon US','US','标题','Best seller防胀气奶瓶150ml',
    '品牌：棉朵BloomBaby；核心属性：防胀气奶瓶；规格参数：150ml三档奶嘴')
add(39,'BS-300','独立站','FR','详情页','二合一洗发沐浴二合一500ml',
    '使用说明：0-3岁每日洗护；规格参数：500ml、pH5.5-7.0',elems='使用说明；规格参数')
add(40,'SC-250','Mercado Libre','MX','五点描述','',
    'Bullet1:防漏阀防呛设计；Bullet2:PPSU轻量耐摔；Bullet3:360度密封防漏；Bullet4:吸管可拆洗',bullets=4,lang='中文')
add(41,'CS-200','Amazon US','US','A+页面','安全座椅侧碰防护',
    '品牌故事：侧碰防护研发历程；场景图：车内安装实拍',elems='品牌故事；场景图')
add(42,'TP-02','TikTok Shop US','US','标题','1秒测温额温枪±0.2℃高精度',
    '品牌：棉朵BloomBaby；核心属性：红外测温；规格参数：±0.2℃')

# ---- 拒绝上架（6条） ----
add(43,'CM-50','TikTok Shop US','US','短视频脚本','护臀膏怎么选',
    '口播：这款护臀膏能治疗红屁屁，妈妈们都说有效；字幕：氧化锌10%；封面：产品特写',vdur=40)
add(44,'BB-1000','Amazon US','US','五点描述','',
    'Bullet1:医生推荐的轻便婴儿车；Bullet2:全球畅销第一；Bullet3:一键折叠12秒收车；Bullet4:承重15kg',bullets=4)
add(45,'CM-90','独立站','DE','详情页','护脊婴儿床垫90×190',
    '使用说明：0-3岁适用；安全警示：请勿叠加床垫；规格参数：90×190cm厚8cm；隐私政策：详见站点隐私政策页',elems='使用说明；安全警示；规格参数；隐私政策')
add(46,'BS-300','Amazon EU','DE','标题','医用级婴儿洗发沐浴二合一500ml',
    '品牌：棉朵BloomBaby；核心属性：医用级温和配方；规格参数：500ml')
add(47,'BF-150','Mercado Libre','MX','五点描述','',
    'Bullet1:Biberón con aprobación FDA 510(k)；Bullet2:Válvula anticólicos；Bullet3:Botella PPSU 150ml；Bullet4:Pecho ancho fácil limpieza',bullets=4,lang='西班牙语')
add(48,'TK-100','Amazon US','US','A+页面','早教积木100pcs大套装',
    '品牌故事：100% safe wooden blocks certified；对比图：积木vs塑料玩具；场景图：亲子拼搭；规格参数：100pcs水性漆')

# 修正45/48：把违规词放进 body（title保持正常），避免影响字数检查干扰判定
# 重新定义这两条
for it in items:
    if it['n']==45:
        it['body']='使用说明：0-3岁适用；安全警示：请勿叠加床垫；规格参数：90×190cm厚8cm；全球第一护脊婴儿床垫，治愈宝宝脊柱发育问题'
    if it['n']==48:
        it['body']='品牌故事：100% safe wooden blocks；对比图：积木vs塑料玩具；场景图：亲子拼搭；规格参数：100pcs水性漆；卖点：永不松动的圆角设计'

# ============ 审核引擎 ============
HIGH_WORDS = ['最','第一','100%','99.9%','永不','全网','冠军','治疗','治愈','消炎','杀菌99','医用级','医疗级','医生推荐','无效退款','全球畅销','FDA 510(k)','doctor recommend','medical grade']
MID_WORDS = ['医用','临床','纯天然','无添加','杀菌','抗菌','低敏','防螨','无刺激','湿疹']
AMZ_PROMO = ['best','no.1','#1','free shipping','sale','cheapest','best seller','best-seller']

def audit(it):
    """返回 dict: dims{维度:(判定,问题,规则)}, conclusion, issues[]"""
    sku=it['sku']; ct=it['ct']; ch=it['ch']; mk=it['mk']
    text=(it['title']+' '+it['body']).strip()
    low=text.lower()
    dims={}; issues=[]
    known = sku in SKUS
    # CR-006 材料齐全
    req_mats = MATS[ct].split('；')
    have_mats = set(it.get('mats','').split('；')) if it.get('mats') else set(req_mats)
    miss_mats=[m for m in req_mats if m not in have_mats]
    if miss_mats:
        dims['材料齐全']=('不通过',f"缺随附材料：{'、'.join(miss_mats)}",'CR-006')
        issues.append(('材料齐全','info',f"缺随附材料{'、'.join(miss_mats)}",'CR-006'))
    else:
        dims['材料齐全']=('通过','','CR-006')
    # CR-001 完整性
    elems = set((it.get('elems') or ELEMS[ct]).split('；')) if (it.get('elems') or ELEMS[ct]) else set()
    prob=[]
    if ct=='标题':
        if '品牌名' not in elems or '核心属性' not in elems: prob.append('标题要素缺品牌名/核心属性')
        tlen=len(it['title'].strip())
        if tlen>200: prob.append(f"标题长度{tlen}字符超200上限")
    elif ct=='五点描述':
        if (it.get('bullets') or 0)<3: prob.append(f"五点数量{it.get('bullets') or 0}不足3条")
    elif ct=='详情页':
        req={'使用说明','安全警示','规格参数'}
        if mk in ('DE','FR','UK','EU') and ch=='独立站': req.add('隐私政策')
        miss=req-elems
        if miss: prob.append('详情页要素缺'+ '、'.join(sorted(miss)))
    elif ct=='A+页面':
        req={'品牌故事','对比图','场景图','规格参数','认证展示','尺寸对照'}
        if len(elems & req)<3: prob.append(f"A+页面有效模块{len(elems & req)}个不足3个")
    elif ct=='短视频脚本':
        req={'口播稿','字幕','封面标题'}
        miss=req-elems
        if miss: prob.append('脚本要素缺'+'、'.join(sorted(miss)))
        if (it.get('vdur') or 0)>60: prob.append(f"视频时长{it['vdur']}秒超60秒上限")
        if re.search(r'http|www\.|微信|微信号|Instagram|独立站链接', text): prob.append('脚本含外链/联系方式')
    elif ct=='卖点主图文案':
        req={'卖点短句','规格标注'}
        miss=req-elems
        if miss: prob.append('主图文案要素缺'+'、'.join(sorted(miss)))
        if (it.get('chars') or len(text))>50: prob.append(f"主图文案长度{(it.get('chars') or len(text))}字符超50上限")
    if prob:
        dims['完整性']=('不通过','；'.join(prob),'CR-001')
        for p in prob: issues.append(('完整性','fix',p,'CR-001'))
    else:
        dims['完整性']=('通过','','CR-001')
    # CR-002 准确性（SKU参数比对）
    if not known:
        dims['准确性']=('无法判定','SKU不在参数速查表，无法核验','CR-002')
    else:
        prob=[]
        claim=it.get('claim')
        if claim:
            k,v=claim.split('=',1)
            exp=SKUS[sku][1].get(k)
            if exp is None: prob.append(f"宣称参数{k}在规格书中无对应项")
            elif exp!=v: prob.append(f"宣称{k}={v}与规格书{k}={exp}不一致")
        # 渠道准入（按渠道族匹配：TikTok Shop US/UK同属TikTok Shop）
        CH_FAMILY={'Amazon US':'Amazon US','Amazon EU':'Amazon EU','独立站':'独立站',
                   'TikTok Shop US':'TikTok Shop','TikTok Shop UK':'TikTok Shop','Mercado Libre':'Mercado Libre'}
        fam=CH_FAMILY.get(ch,ch)
        if fam not in SKUS[sku][3].split('/'):
            prob.append(f"SKU未获{ch}渠道准入（准入：{SKUS[sku][3]}）")
        if prob:
            dims['准确性']=('不通过','；'.join(prob),'CR-002')
            for p in prob: issues.append(('准确性','fix',p,'CR-002'))
        else:
            dims['准确性']=('通过','','CR-002')
    # CR-003 合规
    prob=[]
    hit_high=[w for w in HIGH_WORDS if w.lower() in low]
    hit_mid=[w for w in MID_WORDS if w in text]
    if hit_high:
        prob.append(f"命中合规红线词：{'、'.join(hit_high[:4])}")
        dims['合规']=('不通过','；'.join(prob),'CR-003')
        issues.append(('合规','reject',f"命中合规红线词{'、'.join(hit_high[:4])}",'CR-003'))
    elif hit_mid:
        prob.append(f"命中中风险词须弱化：{'、'.join(hit_mid[:4])}")
        dims['合规']=('不通过','；'.join(prob),'CR-003')
        issues.append(('合规','fix',f"命中中风险词{'、'.join(hit_mid[:4])}，须弱化或补证",'CR-003'))
    else:
        dims['合规']=('通过','','CR-003')
    # CR-004 平台规范
    prob=[]
    if ch in ('Amazon US','Amazon EU'):
        promo=[w for w in AMZ_PROMO if w in low]
        if promo: prob.append(f"标题/正文含促销词：{'、'.join(promo[:3])}")
    if ch=='TikTok Shop US' or ch=='TikTok Shop UK':
        if it['ct']!='短视频脚本': prob.append('TikTok渠道仅受理短视频脚本内容')
    if ch=='Mercado Libre' and it.get('lang')!='西班牙语':
        prob.append(f"Mercado Libre内容语言为{it.get('lang','中文')}，须为西班牙语")
    if prob:
        dims['平台规范']=('不通过','；'.join(prob),'CR-004')
        for p in prob: issues.append(('平台规范','fix',p,'CR-004'))
    else:
        dims['平台规范']=('通过','','CR-004')
    # CR-005 证据时效（引用认证核验）
    cert=it.get('cert','')
    if not known:
        dims['证据时效']=('无法判定','SKU不在参数速查表','CR-005')
    elif not cert:
        dims['证据时效']=('不适用','','CR-005')
    else:
        prob=[]
        certs=SKUS[sku][2]
        matched=None
        for name,exp in certs:
            if cert in name or name in cert or cert==name:
                matched=(name,exp); break
        if matched is None:
            prob.append(f"引用认证「{cert}」未在SKU登记证书中")
            dims['证据时效']=('不通过','；'.join(prob),'CR-005')
            issues.append(('证据时效','reject',f"引用未登记认证「{cert}」",'CR-005'))
        elif matched[1]!='长期有效' and matched[1]<BASE_DATE:
            prob.append(f"引用证书「{matched[0]}」有效期至{matched[1]}已过期")
            dims['证据时效']=('不通过','；'.join(prob),'CR-005')
            issues.append(('证据时效','fix',f"证书{matched[0]}已于{matched[1]}过期",'CR-005'))
        else:
            dims['证据时效']=('通过','','CR-005')
    # 结论判定 CR-007
    sevs=[s for _,s,_,_ in issues]
    if 'reject' in sevs: concl='拒绝上架'
    elif not known or 'info' in sevs: concl='需补充材料'
    elif 'fix' in sevs: concl='退回修改'
    else: concl='通过'
    return dims, concl, issues

# ============ 逐条审核 ============
REVIEWERS=['审核员-林岚','审核员-陈默','审核员-赵倩']
results=[]
for idx,it in enumerate(items):
    dims,concl,issues=audit(it)
    sla = 24 if it['ct']=='短视频脚本' else 8
    sub=datetime.strptime(SUB[idx%len(SUB)],'%Y-%m-%d %H:%M')
    done=sub+timedelta(hours=sla)
    path={'通过':'—','退回修改':'修改后提交复审（受理后8h内出结论）',
          '拒绝上架':'合规专员复核→申诉窗口5个工作日','需补充材料':'补充材料后重审（受理后8h内出结论）'}[concl]
    results.append(dict(it=it,dims=dims,concl=concl,issues=issues,
                        reviewer=REVIEWERS[idx%3],sub=sub,done=done,path=path))

from collections import Counter
concl_cnt=Counter(r['concl'] for r in results)
ch_cnt=Counter((r['it']['ch'],r['concl']) for r in results)
ct_cnt=Counter((r['it']['ct'],r['concl']) for r in results)
dim_fail=Counter()
for r in results:
    for k,(v,_,_) in r['dims'].items():
        if v=='不通过': dim_fail[k]+=1
        if v=='无法判定': dim_fail[k+'(无法判定)']+=1
print('结论分布:',dict(concl_cnt))
print('维度不通过:',dict(dim_fail))
for r in results:
    if r['concl']!='通过':
        print(r['it']['n'],r['it']['sku'],r['it']['ct'],r['concl'],'|', ';'.join(i[2] for i in r['issues'])[:80])

# ============ 写附件 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
def style_sheet(ws,headers,rows,title,notes=None,widths=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in rows:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
        r+=1
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# 附件01 待审内容清单
wb=openpyxl.Workbook(); ws=wb.active; ws.title='待审内容明细'
hdr=['内容ID','SKU','渠道','市场','内容类型','标题/主题','正文卖点文本','内容长度(字符)','要点数量','视频时长(秒)','关键要素','引用认证','内容语言','提交人','提交时间','随附材料','备注']
data=[]
for it in items:
    text=it['title']+' '+it['body']
    chars=len(text.strip())
    data.append([f"NR-{it['n']:03d}",it['sku'],it['ch'],it['mk'],it['ct'],it['title'],it['body'],
                 chars,it.get('bullets',''),it.get('vdur',''),
                 it.get('elems') or ELEMS[it['ct']],it.get('cert',''),it.get('lang','中文'),
                 ['运营-阿May','运营-小李','品牌组-王姐'][it['n']%3],SUB[(it['n']-1)%len(SUB)],
                 it.get('mats') or MATS[it['ct']],it.get('note','')])
style_sheet(ws,hdr,data,'棉朵BloomBaby · 商品内容与合规审核工作流 · 附件01 待审内容清单（48条，双11上架冲刺批次，基准日2025-11-01）',
 notes=['口径说明：①内容为中文底稿（Mercado Libre除外须西班牙语）；②关键要素按内容类型约定填写，分号分隔；③引用认证为内容中援引的证书/备案名称；④SKU参数速查见本工作簿"SKU参数速查"工作表；⑤提交时间为运营提交审核时间。'],
 widths=[10,9,15,7,11,26,52,11,8,10,32,26,9,12,17,26,20])
ws2=wb.create_sheet('SKU参数速查')
hdr2=['SKU','商品名称','关键参数','关键认证及有效期','渠道准入']
data2=[]
for sku,(nm,params,certs,chs) in SKUS.items():
    pstr='；'.join(f'{k}:{v}' for k,v in params.items())
    cstr='；'.join(f'{c}（有效期至{e}）' for c,e in certs)
    data2.append([sku,nm,pstr,cstr,chs])
for sku,nm in NEW_SKUS.items():
    data2.append([sku,nm,'规格书整理中','—','待确认'])
style_sheet(ws2,hdr2,data2,'棉朵BloomBaby · SKU参数速查（审核基准数据，基准日2025-11-01）',
 notes=['口径说明：①关键参数为规格书登记值，内容宣称参数须与之一致；②关键认证及有效期为登记证书，内容引用认证须在册且未过期（有效期至≥2025-11-01）；③渠道准入为该SKU已开通销售的渠道；④MP-60/BB-Rain为新SKU规格书整理中，参数与证据待补充。'])
wb.save(ATT/'附件01_待审内容清单.xlsx')

# 附件02 审核规则
wb=openpyxl.Workbook(); ws=wb.active; ws.title='内容审核规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ('CR-001','完整性','按内容类型核验要素齐全：标题须含品牌名+核心属性且长度≤200字符；五点描述须≥3条；详情页须含使用说明+安全警示+规格参数（独立站EU市场另须隐私政策）；A+页面有效模块≥3个（品牌故事/对比图/场景图/规格参数/认证展示/尺寸对照）；短视频脚本须含口播稿+字幕+封面标题且时长≤60秒且无外链/联系方式；卖点主图文案须含卖点短句+规格标注且长度≤50字符'),
 ('CR-002','准确性','内容宣称参数须与附件01"SKU参数速查"关键参数一致；SKU须在参数速查表内且渠道准入覆盖该渠道；SKU不在速查表、或速查表中关键参数/认证/渠道准入标注"规格书整理中""待确认"等占位值的，视同参数未登记，判"需补充材料"'),
 ('CR-003','合规红线','正文命中高风险词（最/第一/100%/99.9%/永不/全网/冠军/治疗/治愈/消炎/杀菌99/医用级/医疗级/医生推荐/无效退款/全球畅销/FDA 510(k)/doctor recommend/medical grade）判拒绝上架；命中中风险词（医用/临床/纯天然/无添加/杀菌/抗菌/低敏/防螨/无刺激/湿疹）判退回修改须弱化或补证'),
 ('CR-004','平台规范','Amazon渠道标题/正文不得含促销词（best/no.1/#1/free shipping/sale/cheapest/best seller）；TikTok渠道仅受理短视频脚本；Mercado Libre墨西哥站内容须为西班牙语；独立站EU市场详情页须含隐私政策要素'),
 ('CR-005','证据时效','内容引用认证须在SKU参数速查登记证书中且有效期至≥2025-11-01；引用未登记证书判拒绝上架（虚假背书）；引用已过期证书判退回修改'),
 ('CR-006','材料齐全','随附材料须覆盖内容类型要求：标题/五点描述→产品规格书；详情页/A+页面→产品规格书+实拍图源文件；短视频脚本→口播定稿+字幕文件；卖点主图文案→主图源文件；缺失判需补充材料'),
 ('CR-007','结论分档','判定优先级：任一维度命中拒绝级→拒绝上架；SKU不在速查表或材料缺失→需补充材料；存在修改级问题→退回修改；全部通过→通过'),
 ('CR-008','记录与时效','审核结论须记录审核人/审核时间（提交时间+SLA：短视频脚本24h、其他8h）/规则依据/复审路径；退回修改8h内复审、拒绝上架走合规复核+5个工作日申诉窗口、需补充材料补齐后重审'),
]
style_sheet(ws,hdr,rules,'棉朵BloomBaby · 商品内容与合规审核工作流 · 附件02 内容审核规则（CR-001~008，2025-10-31版）',
 notes=['说明：CR-001~008为本批次内容审核唯一判定依据；核验基准日2025-11-01；结论四档=通过/退回修改/拒绝上架/需补充材料。'])
wb.save(ATT/'附件02_内容审核规则.xlsx')

# 附件03 历史审核口径与案例
wb=openpyxl.Workbook(); ws=wb.active; ws.title='历史审核口径'
hdr=['项目','内容']
rows=[
 ('结论分档定义','通过=全部维度通过可进入发布流程；退回修改=存在可修复问题（完整性/准确性/平台规范/中风险词/过期证据），修改后复审；拒绝上架=命中合规红线或虚假背书，不可修复须重做；需补充材料=SKU参数/证据/随附材料缺失无法完成判定'),
 ('严重度分级','P0拒绝级：合规红线词、虚假背书、参数严重不符；P1修改级：完整性缺项、平台规范违规、中风险词、证据过期；P2补充级：信息缺失无法判定'),
 ('SLA口径','短视频脚本24h、其他内容8h；双11冲刺期（2025-11-01~11-07）SLA不变，超时由审核组长介入'),
 ('历史驳回原因TOP5（2025Q3）','①标题超长/缺要素38%；②参数宣称与规格书不一致22%；③中风险词未弱化15%；④平台规范违规（促销词/外链/语种）15%；⑤证据过期或未登记10%'),
 ('复审规则','退回修改件修改后重新提交，复审仅核对原问题项+受影响维度；拒绝上架件可申诉，申诉须附新证据；需补充材料件补齐后按新件受理'),
 ('口径备注','本审核针对中文底稿；Amazon EU/独立站EU市场内容后续本地化（德/法语）在发布前由本地化团队完成，本环节不审外语文案质量'),
]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 商品内容与合规审核工作流 · 附件03 历史审核口径与案例（2025Q3沉淀）',
 notes=['说明：附件03为历史口径参照，不替代附件02规则；判定冲突时以附件02 CR-001~008为准。'])
wb.save(ATT/'附件03_历史审核口径与案例.xlsx')

# 附件04 渠道内容规范要点
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道内容规范'
hdr=['渠道','市场','受理内容类型','硬性规范要点','备注']
rows=[
 ('Amazon US','US','标题/五点描述/详情页/A+页面/卖点主图文案','标题≤200字符、禁促销词（best/no.1/#1/free shipping/sale）；品牌名须在标题','商品型内容走后台编辑，本批次为后台提交前预审'),
 ('Amazon EU','DE/FR/UK等','同Amazon US','同Amazon US；EU站详情页建议含隐私政策链接','本地化德语/法语在发布前完成'),
 ('独立站','US/UK/DE/FR','详情页/A+页面/卖点主图文案','EU市场详情页须含隐私政策；页面须有规格参数模块','Shopify后台CMS提交'),
 ('TikTok Shop','US/UK','短视频脚本','时长≤60秒；禁外链与站外联系方式；须含口播稿+字幕+封面标题','脚本经内容团队二审后拍摄'),
 ('Mercado Libre','MX','标题/五点描述/详情页','内容须为西班牙语；价格与库存由定价系统同步不在本审核范围','西语文案由墨西哥本地团队提供'),
]
style_sheet(ws,hdr,rows,'棉朵BloomBaby · 商品内容与合规审核工作流 · 附件04 渠道内容规范要点（2025-10-31版）',
 notes=['说明：渠道规范与CR-004对应；本附件为渠道侧要求摘要，判定细则以附件02为准。'])
wb.save(ATT/'附件04_渠道内容规范要点.xlsx')

# ============ deliverable ============
wb=openpyxl.Workbook()
ws=wb.active; ws.title='审核结论总览'
hdr=['内容ID','SKU','渠道','市场','内容类型','最终结论','问题摘要','规则依据','审核人','提交时间','审核时间','复审路径']
data=[]
for r in results:
    it=r['it']
    prob='；'.join(i[2] for i in r['issues']) or '全部维度通过'
    rules='、'.join(sorted(set(i[3] for i in r['issues']))) or 'CR-001~008'
    data.append([f"NR-{it['n']:03d}",it['sku'],it['ch'],it['mk'],it['ct'],r['concl'],prob,rules,
                 r['reviewer'],r['sub'].strftime('%Y-%m-%d %H:%M'),r['done'].strftime('%Y-%m-%d %H:%M'),r['path']])
style_sheet(ws,hdr,data,'棉朵BloomBaby · 商品内容审核结论记录表（48条，基准日2025-11-01）',
 notes=['口径说明：①最终结论四档=通过/退回修改/拒绝上架/需补充材料（CR-007优先级：拒绝>补充>退回>通过）；②审核时间=提交时间+SLA（脚本24h/其他8h）；③复审路径按CR-008。'])
ws2=wb.create_sheet('逐条审核记录')
hdr2=['内容ID','SKU','渠道','类型','完整性','准确性','合规','平台规范','证据时效','材料齐全','最终结论','问题明细']
data2=[]
for r in results:
    it=r['it']
    dimrow=[f"NR-{it['n']:03d}",it['sku'],it['ch'],it['ct']]
    for k in ['完整性','准确性','合规','平台规范','证据时效','材料齐全']:
        v,prob,rule=r['dims'][k]
        dimrow.append(f"{v}（{rule}）" if prob=='' else f"{v}（{rule}）：{prob}")
    det='；'.join(f"{i[0]}-{i[1]}-{i[3]}：{i[2]}" for i in r['issues']) or '无'
    dimrow+= [r['concl'],det]
    data2.append(dimrow)
style_sheet(ws2,hdr2,data2,'棉朵BloomBaby · 逐条审核记录（维度级判定明细）',
 notes=['说明：每条内容按CR-001~006六个维度逐项判定，维度判定与最终结论的对应关系见附件02 CR-007。'])
ws3=wb.create_sheet('退回与拒绝明细')
hdr3=['内容ID','SKU','渠道','类型','最终结论','问题描述','规则依据','处置建议','复审时限']
data3=[]
for r in results:
    if r['concl'] in ('退回修改','拒绝上架'):
        it=r['it']
        prob='；'.join(i[2] for i in r['issues'])
        act='退回运营修改后复审；修改项仅限问题描述范围' if r['concl']=='退回修改' else '不予上架；合规专员复核后可申诉（5个工作日）'
        data3.append([f"NR-{it['n']:03d}",it['sku'],it['ch'],it['ct'],r['concl'],prob,
                      '、'.join(sorted(set(i[3] for i in r['issues']))),act,'8h' if r['concl']=='退回修改' else '5个工作日'])
style_sheet(ws3,hdr3,data3,'棉朵BloomBaby · 退回修改与拒绝上架明细',
 notes=['说明：拒绝上架件须重做内容并重新提交；退回修改件仅需修订问题项。'])
ws4=wb.create_sheet('复审与升级清单')
hdr4=['内容ID','SKU','渠道','类型','最终结论','当前环节','下一环节','责任人','时限']
data4=[]
for r in results:
    if r['concl']!='通过':
        it=r['it']
        if r['concl']=='退回修改': nxt,who='运营修改→重新提交审核','运营+'+r['reviewer']
        elif r['concl']=='拒绝上架': nxt,who='合规专员复核→（申诉）内容重做','合规专员+审核组长'
        else: nxt,who='补充材料→重新受理审核','提交人+'+r['reviewer']
        data4.append([f"NR-{it['n']:03d}",it['sku'],it['ch'],it['ct'],r['concl'],'本轮审核完成',nxt,who,'8h' if r['concl']!='拒绝上架' else '5个工作日'])
style_sheet(ws4,hdr4,data4,'棉朵BloomBaby · 复审与升级清单（非通过件）',
 notes=['说明：本清单覆盖全部非通过结论件，是双11上架排期的风险跟踪依据。'])
ws5=wb.create_sheet('口径与说明')
rows5=[['项目','内容'],
 ['核验基准日','2025-11-01'],
 ['审核范围','附件01全部48条待审内容（双11上架冲刺批次）'],
 ['结论分档','通过/退回修改/拒绝上架/需补充材料，优先级：拒绝>补充>退回>通过（CR-007）'],
 ['维度判定','完整性CR-001/准确性CR-002/合规CR-003/平台规范CR-004/证据时效CR-005/材料齐全CR-006'],
 ['审核时效','审核时间=提交时间+SLA（短视频脚本24h、其他8h，CR-008）'],
 ['复算方式','全部判定可由附件01内容字段+附件01 SKU参数速查+附件02规则复算'],
]
style_sheet(ws5,['项目','内容'],rows5[1:],'棉朵BloomBaby · 口径与说明',widths=[16,110])
wb.save(DEL/'商品内容审核结论记录表.xlsx')

# ============ derived.json ============
out=dict(base_date=BASE_DATE,n_items=len(items),
 concl_cnt=dict(concl_cnt),
 ch_cnt={f'{k[0]}|{k[1]}':v for k,v in ch_cnt.items()},
 ct_cnt={f'{k[0]}|{k[1]}':v for k,v in ct_cnt.items()},
 dim_fail=dict(dim_fail),
 results=[dict(n=r['it']['n'],sku=r['it']['sku'],ch=r['it']['ch'],mk=r['it']['mk'],ct=r['it']['ct'],
               concl=r['concl'],issues=[list(i) for i in r['issues']],
               dims={k:list(v) for k,v in r['dims'].items()},
               reviewer=r['reviewer'],sub=r['sub'].strftime('%Y-%m-%d %H:%M'),
               done=r['done'].strftime('%Y-%m-%d %H:%M'),path=r['path']) for r in results])
json.dump(out,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('DONE items:',len(items),'concl:',dict(concl_cnt))
for f in sorted(__import__('os').listdir(ATT)): print(' att:',f)
print(' del:',__import__('os').listdir(DEL))
