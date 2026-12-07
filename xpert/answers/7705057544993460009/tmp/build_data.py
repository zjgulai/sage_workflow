#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057544993460009 · 搜索与站内流量运营工作流/分析商品搜索词
生成 attachments(5份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import os, sys, json, re, random
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp'))
import wave56_common as W

style_sheet = W.style_sheet
BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 1. 广告活动结构（附件01） ============
# cid, sku, ctype, target_acos, brand_flag(是/否), cname
CAMP = {
 'C01': ('NB-DB01','SP手动-精准',0.30,'否','SP-EXACT-NB01'),
 'C02': ('NB-DB01','SP手动-词组',0.30,'否','SP-PH-NB01'),
 'C03': ('NB-DB01','SP自动',0.30,'否','SP-AUTO-NB01'),
 'C04': ('NB-DB01','SB品牌词',0.30,'是','SB-BRAND-NB01'),
 'C05': ('NB-DB02','SP手动-词组',0.30,'否','SP-PH-NB02'),
 'C06': ('NB-DB02','SP自动',0.30,'否','SP-AUTO-NB02'),
 'C07': ('NB-Pull','SP手动-精准',0.30,'否','SP-EXACT-NBP'),
 'C08': ('NB-Pull','SP自动',0.30,'否','SP-AUTO-NBP'),
 'C09': ('FW-80','SP手动-精准',0.32,'否','SP-EXACT-FW80'),
 'C10': ('FW-80','SP自动',0.32,'否','SP-AUTO-FW80'),
 'C11': ('FW-80','SB品牌词',0.32,'是','SB-BRAND-FW80'),
 'C12': ('BF-150','SP手动-词组',0.32,'否','SP-PH-BF150'),
 'C13': ('BF-150','SP自动',0.32,'否','SP-AUTO-BF150'),
 'C14': ('SC-250','SP手动-精准',0.32,'否','SP-EXACT-SC250'),
 'C15': ('BS-4P','SP手动-词组',0.35,'否','SP-PH-BS4P'),
 'C16': ('CM-90','SP手动-精准',0.30,'否','SP-EXACT-CM90'),
 'C17': ('CM-90','SP自动',0.30,'否','SP-AUTO-CM90'),
 'C18': ('BS-300','SP手动-词组',0.30,'否','SP-PH-BS300'),
 'C19': ('BS-300','SB品牌词',0.30,'是','SB-BRAND-BS300'),
 'C20': ('TK-100','SP手动-精准',0.30,'否','SP-EXACT-TK100'),
 'C21': ('TK-100','SP自动',0.30,'否','SP-AUTO-TK100'),
 'C22': ('BB-1000','SP手动-精准',0.28,'否','SP-EXACT-BB1000'),
 'C23': ('BB-1000','SP自动',0.28,'否','SP-AUTO-BB1000'),
 'C24': ('SW-60','SP手动-词组',0.30,'否','SP-PH-SW60'),
}

# ============ 2. 词库与品牌清单（附件04） ============
BRAND_VAR = ['bloombaby','cotton bud baby','cottonbud','bbloom baby']
COMP_BRAND = ['pampers','huggies','waterwipes','honest company','johnson','dove baby','aveeno','mustela','chicco','graco','uppababy','baby jogger','babyzen','joolz','ergobaby','tula','munchkin','nuk','tommee tippee','camelbak','melissa and doug','lego duplo','hape','magna tiles','sassy','edushape','fisher price','newton baby','halo sleep','dream on me','carter','aden anais','mickey mouse','cloud b','nanobebe','pigeon','comotomo','philips avent','cygnus','mamypoko','bebeKA'.lower(),'好孩子','dr brown','nuby','spectrum','woolino']
GENERIC = ['baby diapers','newborn diapers','diapers size','size 1 diapers','pull up','pull ups','training pants','overnight diapers','daytime diapers','baby wipes','baby wash','baby shampoo','baby bottles','anti colic','glass baby bottle','crib mattress','crib sheets','crib bedding','baby bedding','building blocks','wooden blocks','sensory ball','baby toys','tummy time','stroller','sippy cup','straw cup','360 cup','kids cup','toddler cup','montessori']
IRRELEVANT = ['adult','diaper rash cream','diaper rash ointment','diaper genie','cloth diaper','disposal system','free overnight','adult diapers','adult pull ups','adult overnight','diaper cake','diy diaper','diaper pail','makeup','pet ','dog ','cat ','pet supplies','swim diaper','swim play','water play','water table','pool float','disinfecting','hand sanitizer','wipe warmer','bottle warmer','sterilizer','kitchen','wine','coffee','sports bottle','sports water','tumbler','gym','yoga','exercise ball','massage','electric scooter','bike trailer','wheelchair','camping','floor mattress','air mattress','mattress topper','mattress pad','mattress protector','dog bed','dog crate','dog chew','dog stroller','crib tent','shape sorter','magnetic tiles','magnetic building','foam blocks','foam play','building bricks','city set','puzzle mat','crayon','balance board','stacking rings','rain shield','wholesale','free sample','free diapers','free wipes','sample pack','doll','weighted blanket','for adults','for men','body wash for men','face wash','cleanser','dandruff','dog shampoo','pet grooming','rain cover','stroller fan','stroller organizer','stroller hook','stroller caddy','stroller tray','stroller boot','basket liner','basket cover']
MISSPELL_TOKENS = ['diapar','daiper','diper','diapper','bottel','botle','stroler','senceory','sensoryy','wipess','wipies','cribb','new born','newborne','pullups','sippyyp','wipesx','strollerx']

# 目标关键词库（每SKU 7个，归一化小写）
TARGET_LIB = {
 'NB-DB01': ['newborn diapers size 1','nb diapers 40 count','size 1 diapers newborn','diapers for newborn babies','overnight diapers nb size','daytime diapers newborn 40ct','diapers for sensitive skin newborn'],
 'NB-DB02': ['overnight diapers nb plus','night time diapers newborn','nb overnight diapers 36ct','diapers for nighttime leaks','extra absorbency overnight diapers','12 hour leak protection diapers','diapers with wetness indicator overnight'],
 'NB-Pull': ['pull up diapers newborn','nb pull ups diapers','newborn pull up diapers 30ct','training pants for newborns','leak proof pull ups nb','pull ups with wetness indicator','gentle pull ups for sensitive skin'],
 'FW-80': ['organic baby wipes','fragrance free baby wipes 80ct','sensitive skin baby wipes no alcohol','baby wipes for diaper rash prevention','thick baby wipes for messy eaters','baby wipes refill pack','alcohol free baby wipes'],
 'BF-150': ['anti colic bottles newborn','vented baby bottles no drip','wide neck baby bottles 150ml','baby bottles with soft silicone nipple','drip free baby bottles','baby bottles dishwasher safe','colic relief baby bottles'],
 'SC-250': ['kids straw cup 250ml','360 degree rotating straw cup','straw cup with handles toddler','straw cup for 1 year old','straw training cup no spill','weighted straw cup toddler','straw cup for 6 month old'],
 'BS-4P': ['baby crib bedding set','crib sheets baby 4 piece set','baby bedding sets for girls','neutral baby crib bedding','crib bedding set unisex grey','100 cotton baby crib sheets','fitted crib sheets with elastic'],
 'CM-90': ['crib mattress baby 90x190','infant crib mattress breathable','baby mattress for crib standard size','newborn crib mattress firm','breathable crib mattress baby','hypoallergenic baby mattress','dual sided crib mattress infant toddler'],
 'BS-300': ['organic baby wash shampoo','sensitive skin baby wash no tears','baby wash for eczema prone skin','hypoallergenic baby shampoo wash','baby wash no sulfates paraben free','calming baby wash chamomile','baby wash refill pouch'],
 'TK-100': ['wooden blocks for toddlers','building blocks for kids 3+','educational toys for toddlers blocks','100 piece building blocks kids','montessori toys for toddlers','non toxic wooden blocks baby safe','large building blocks for babies'],
 'SW-60': ['baby sensory ball 60cm','sensory play ball for infants','tummy time sensory ball baby','inflatable sensory ball baby','baby play ball with sounds','weighted sensory ball for babies','multi texture baby ball'],
 'BB-1000': ['lightweight stroller for travel','compact baby stroller one hand fold','travel stroller for airplane','umbrella stroller lightweight','baby stroller under 20 lbs','foldable stroller newborn','stroller with big canopy upf50'],
}

def norm(t):
    t = t.lower().strip()
    t = re.sub(r'[^a-z0-9\u4e00-\u9fff]+', ' ', t)
    return re.sub(r'\s+', ' ', t).strip()

def norm_keep(t):
    """词边界口径：归一化但保留词尾空格——无关词典 'pet '/'dog '/'cat ' 的尾随空格
    为词边界标记，'cat ' 只匹配 cat 后随空格的整词，不命中 indicator/educational/vacation 等词内子串"""
    t = t.lower()
    t = re.sub(r'[^a-z0-9\u4e00-\u9fff]+', ' ', t)
    t = re.sub(r'\s+', ' ', t)
    return t if (t.startswith(' ') or t.endswith(' ')) else t.strip()

BRAND_N = [norm(x) for x in BRAND_VAR]
COMP_N = [norm(x) for x in COMP_BRAND]
GEN_N = [norm(x) for x in GENERIC]
# 词边界口径（第三轮DOCUMENTED切换）：无关词典 'pet '/'dog '/'cat ' 的尾随空格为词边界标记，
# 'cat ' 只匹配 cat 后随空格的整词，不命中 indicator/educational/vacation 等词内子串；
# IRR_N_LEGACY 保留旧子串口径，仅用于指标画像/零点击抽样，保证附件02观察值不变
IRR_N = [norm_keep(x) for x in IRRELEVANT]
IRR_N_LEGACY = [norm(x) for x in IRRELEVANT]
TGT_N = {s: set(norm(x) for x in v) for s, v in TARGET_LIB.items()}

def contains_any(text, dic):
    return any(x and x in text for x in dic)

def classify(term_raw, sku, irr_n=None):
    irr_n = IRR_N if irr_n is None else irr_n
    t = norm(term_raw)
    # ST-01 优先级：品牌>竞品>目标库>无关>泛词>错拼>长尾
    if contains_any(t, BRAND_N):
        return '品牌词'
    if contains_any(t, COMP_N):
        return '竞品品牌词'
    if t in TGT_N[sku]:
        return '目标关键词'
    if contains_any(t, irr_n):
        return '无关词'
    if contains_any(t, GEN_N):
        return '品类泛词'
    if contains_any(t, MISSPELL_TOKENS):
        return '错拼变体'
    return '长尾词'

# ============ 3. 搜索词报告明细（附件02） ============
# (campaign, term_raw)
TERMS = {
 'C01': ['newborn diapers size 1','nb diapers 40 count','size 1 diapers newborn','diapers for newborn babies',
         'overnight diapers nb size','pampers newborn diapers','huggies nb diapers','bloombaby diapers',
         'adult diapers large size','baby diapers size 1','new born diapers size 1','diapers for sensitive skin newborn 40 count',
         'hospital bag newborn must haves','free diapers samples','diper size 1'],
 'C02': ['daytime diapers newborn 40ct','fragrance free newborn diapers','soft cotton feel diapers nb',
         'diapers with wetness indicator','pampers swaddlers size 1','bloombaby newborn diapers',
         'diaper rash cream zinc','newborn essentials kit','sleep training baby essentials','big box store diapers'],
 'C03': ['newborn baby diapers','size 1 diapers for sensitive skin','eco friendly diapers newborn',
         'huggies overnight diapers','cotton bud baby diapers','adult pull ups diapers','cloth diapers for babies',
         'daiper size 1','diapers nb+ overnight','baby registry must haves'],
 'C04': ['bloombaby diapers','bloombaby newborn diapers','bloombaby official store','cotton bud baby',
         'bloombaby baby essentials','pampers newborn diapers','baby diapers'],
 'C05': ['overnight diapers nb plus','night time diapers newborn','nb+ overnight diapers 36ct',
         'diapers for nighttime leaks','extra absorbency overnight diapers','pampers overnight diapers',
         'huggies overnites','overnight pull ups for babies','leak proof diapers for heavy wetters',
         'free overnight diapers sample','diapar overnight nb'],
 'C06': ['12 hour leak protection diapers','diapers with wetness indicator overnight','soft overnight diapers sensitive skin',
         'night time leaks solution diapers','bamboo fiber diapers nb','huggies nighttime diapers',
         'adult overnight diapers','newborn night routine must haves','diaper pail liners refill','wipess overnight sensitive'],
 'C07': ['pull up diapers newborn','nb pull ups diapers','newborn pull up diapers 30ct','training pants for newborns',
         'leak proof pull ups nb','pull ups with wetness indicator','pampers easy ups newborn','huggies little movers nb',
         'pull ups diapers for toddlers','pampers splashers swim pants','cloth diaper inserts reusable','swim diapers for babies',
         'diaper genie disposal system','pullups newborn sensitive'],
 'C08': ['training pants newborn overnight','newborn pull ups for sensitive skin','toddler pull up diapers 3t',
         'huggies snug & dry','eco pull ups for babies','overnight training pants size 4','free pull ups sample pack',
         'pull up diapers size 5','bamboo pull ups newborn','diaper rash ointment for babies'],
 'C09': ['organic baby wipes','fragrance free baby wipes 80ct','sensitive skin baby wipes no alcohol',
         'baby wipes for diaper rash prevention','thick baby wipes for messy eaters','baby wipes refill pack',
         'alcohol free baby wipes','waterwipes sensitive 12 pack','pampers sensitive wipes','huggies natural care wipes',
         'baby wipes 80 count','unscented baby wipes bulk','makeup remover wipes adult','pet grooming wipes',
         'newborn care gift set','wipess sensitive skin baby','baby wipes for eczema prone skin','baby essentials for new parents'],
 'C10': ['hypoallergenic baby wipes','baby wipes sensitive skin','newborn baby wipes gentle','baby essentials for new parents',
         'baby shower gift basket','hand sanitizer wipes travel','alcohol free wipes for kids','baby wipe warmer',
         'fragrance free wipes 80 count refill','bloombaby sensitive wipes'],
 'C11': ['bloombaby baby wipes','cotton bud baby wipes','bloombaby wipes sensitive','waterwipes baby sensitive',
         'baby wipes hypoallergenic','bloombaby official store','johnson baby wash tear free'],
 'C12': ['anti colic bottles newborn','vented baby bottles no drip','wide neck baby bottles 150ml',
         'baby bottles with soft silicone nipple','drip free baby bottles','baby bottles dishwasher safe',
         'colic relief baby bottles','pigeon anti colic bottle','tommee tippee bottles','avent baby bottles',
         'glass baby bottles anti colic','newborn baby bottles slow flow','baby doll clothes set',
         'sports water bottle 32oz','bottel anti colic 150ml','wide neck feeding bottles for reflux','bottel vented no drip'],
 'C13': ['nanobebe baby bottles','baby bottles for breastfed babies','newborn feeding essentials kit',
         'baby shower gift bottle set','first time mom feeding guide','baby bottle sterilizer microwave',
         'bottle opener kitchen gadget','botle slow flow newborn'],
 'C14': ['kids straw cup 250ml','360 degree rotating straw cup','straw cup with handles toddler',
         'straw cup for 1 year old','straw training cup no spill','weighted straw cup toddler',
         'munchkin miracle 360 cup','nuk learner cup','camelbak kids straw bottle','sippy cup for toddlers 250ml',
         'spoutless sippy cup kids','leak proof straw cup toddler','coffee tumbler straw 40oz','sports water bottle straw',
         'straw cup for 6 month old','toddler essentials gift set','sippyyp cup leak proof'],
 'C15': ['baby crib bedding set','crib sheets baby 4 piece set','baby bedding sets for girls',
         'neutral baby crib bedding','crib bedding set unisex grey','100 cotton baby crib sheets',
         'fitted crib sheets with elastic','carter baby bedding set','aden anais crib sheets',
         'mickey mouse crib bedding','crib sheets for baby girl floral','baby bedding king size',
         'adult bedding king size','dog bed orthopedic large','weighted blanket for adults',
         'crib tent canopy mesh','cribb sheets baby soft'],
 'C16': ['crib mattress baby 90x190','infant crib mattress breathable','baby mattress for crib standard size',
         'newborn crib mattress firm','breathable crib mattress baby','hypoallergenic baby mattress',
         'newton baby crib mattress','halo sleep mattress','graco crib mattress','dream on me crib mattress',
         'crib mattress organic cotton','baby mattress breathable foam','mattress topper queen size',
         'dog crate mattress medium','floor mattress camping'],
 'C17': ['dual sided crib mattress infant toddler','organic cotton crib mattress','crib mattress for sensitive skin',
         'baby mattress waterproof cover','newborn sleep surface safety','hypoallergenic mattress baby',
         'mattress pad for crib','air mattress twin size','baby crib mattress sale'],
 'C18': ['organic baby wash shampoo','sensitive skin baby wash no tears','baby wash for eczema prone skin',
         'hypoallergenic baby shampoo wash','baby wash no sulfates paraben free','calming baby wash chamomile',
         'baby wash refill pouch','dove baby wash','aveeno baby wash','mustela baby wash',
         'johnson baby shampoo','tear free baby wash','2 in 1 baby shampoo wash','adult dandruff shampoo',
         'dog shampoo oatmeal','body wash for men','face wash cleanser foaming','bloombaby daily wash'],
 'C19': ['bloombaby baby wash','bloombaby shampoo wash','cotton bud baby wash','dove baby sensitive wash',
         'baby wash tear free','bloombaby official','johnson baby wash tear free'],
 'C20': ['wooden blocks for toddlers','building blocks for kids 3+','educational toys for toddlers blocks',
         '100 piece building blocks kids','montessori toys for toddlers','non toxic wooden blocks baby safe',
         'large building blocks for babies','melissa and doug blocks','lego duplo compatible blocks',
         'hape blocks alternative','magna tiles building set','building blocks for kids',
         'wooden toys for babies','magnetic tiles neon','foam play blocks baby','building bricks city set',
         'puzzle mat foam kids','montessori practical life toys'],
 'C21': ['wooden stacking blocks toddler','color sorting blocks preschool','storage bin included blocks set',
         'stem toys for toddlers gift','first learning toys for baby','christmas toys for toddlers',
         'baby shower educational gifts','toddler birthday gift ideas','wood blocks for 2 year old',
         'shape sorter for babies','magnetic building tiles kids','block crayons for kids','stacking rings for babies'],
 'C22': ['lightweight stroller for travel','compact baby stroller one hand fold','travel stroller for airplane',
         'umbrella stroller lightweight','baby stroller under 20 lbs','foldable stroller newborn',
         'stroller with big canopy upf50','baby jogger city mini','uppababy vista stroller','chicco bravo stroller',
         'graco modes stroller','stroller for tall parents','umbrella stroller for rain','jogging stroller for runners',
         'electric scooter for kids','bike trailer for children','dog stroller pet carrier','wheelchair stroller transport',
         'stroller fan for hot weather','babyzen yoyo stroller','stroller rain cover','stroller boot cover winter','stroler for travel'],
 'C23': ['stroller with storage basket','one hand fold stroller travel','stroller with adjustable handlebar',
         'reclining stroller for newborn','stroller with cup holder','traveling with baby tips essentials',
         'family vacation baby gear','airport survival kit baby','baby registry top picks stroller',
         'car seat stroller travel system','compact stroller for preemies','stroller organizer hooks',
         'stroller rain shield','joolz aer stroller'],
 'C24': ['baby sensory ball 60cm','sensory play ball for infants','tummy time sensory ball baby',
         'inflatable sensory ball baby','baby play ball with sounds','weighted sensory ball for babies',
         'sassy developmental ball','edushape ball set','fisher price ball baby','sensory ball for babies',
         'tummy time toys for babies','baby play gym essentials','newborn development toys set',
         'sensory bin fillers for babies','swim play ball for babies','baby shower sensory gifts',
         'exercise ball for adults 65cm','yoga ball with pump','dog chew ball large','massage ball set for feet',
         'balance board for toddlers','crinkle ball for baby','sensoryy ball baby','stacking rings for babies'],
}

# ============ 4. 指标生成 ============
rng = random.Random(20251101)
rows = []
for cid, terms in TERMS.items():
    sku, ctype, tacos, bflag, cname = CAMP[cid]
    price = W.SKU_PRICE_USD[sku]
    for i, term in enumerate(terms):
        rid = f'ST-{cid}-{i+1:02d}'
        cat = classify(term, sku)
        rows.append(dict(rid=rid, cid=cid, cname=cname, sku=sku, ctype=ctype,
                         tacos=tacos, bflag=bflag, term=term, cat=cat, price=price))

# 类别指标画像（impressions范围, cpc系数, cvr范围）
IMP = {'品牌词': (200,3000), '竞品品牌词': (500,8000), '目标关键词': (800,9000),
       '品类泛词': (3000,30000), '无关词': (500,15000), '错拼变体': (100,1500), '长尾词': (200,5000)}
CVR = {'品牌词': (0.15,0.30), '竞品品牌词': (0.04,0.12), '目标关键词': (0.07,0.22),
       '品类泛词': (0.02,0.08), '无关词': (0.0,0.03), '错拼变体': (0.03,0.10), '长尾词': (0.06,0.22)}
# CPC基准按SKU价格带
CPC_BASE = {'NB-DB01':0.55,'NB-DB02':0.60,'NB-Pull':0.65,'FW-80':0.35,'BF-150':0.40,'SC-250':0.45,
            'BS-4P':0.90,'CM-90':1.80,'BS-300':0.38,'TK-100':0.65,'SW-60':0.50,'BB-1000':2.20}
CAT_CPC = {'品牌词':0.55,'竞品品牌词':1.0,'目标关键词':0.9,'品类泛词':1.15,'无关词':1.0,'错拼变体':0.8,'长尾词':0.75}

# 指标生成口径类别=旧子串分类（附件02为观察值，不随词边界切换变化）；
# rng.randint拒绝采样随范围宽度变化，必须用同一口径类别才能复现原随机流
catm = {r['rid']: classify(r['term'], r['sku'], IRR_N_LEGACY) for r in rows}

for idx, r in enumerate(rows):
    cm = catm[r['rid']]
    lo, hi = IMP[cm]
    imp = rng.randint(lo, hi)
    ctr = rng.uniform(0.004, 0.016)
    clicks = max(0, round(imp * ctr))
    cpc = round(CPC_BASE[r['sku']] * CAT_CPC[cm] * rng.uniform(0.75, 1.35), 2)
    cpc = max(0.05, cpc)
    spend = round(clicks * cpc, 2)
    if clicks == 0:
        spend = 0.0
    clo, chi = CVR[cm]
    cvr = round(rng.uniform(clo, chi), 4)
    orders = int(round(clicks * cvr))
    sales = round(orders * r['price'], 2)
    r.update(imp=imp, clicks=clicks, cpc=cpc, spend=spend, cvr=cvr, orders=orders, sales=sales)

# 点击=0的行（无消耗不动作）：在长尾/泛词中均匀挑12条（按指标口径类别，与旧抽样集一致）
zero_pool = [i for i, r in enumerate(rows) if catm[r['rid']] in ('长尾词', '品类泛词')]
zero_idx = [zero_pool[int(k * len(zero_pool) / 12)] for k in range(12)]
for i in zero_idx:
    rows[i].update(clicks=0, spend=0.0, orders=0, sales=0.0)

# 高消耗低转化行（保证ST-04④无效花费分支有足够样本）：覆盖指标后重算派生值
OVERRIDES = {
 ('C03','newborn baby diapers'): dict(imp=25000, clicks=320, cpc=0.55, orders=2),
 ('C09','baby wipes 80 count'): dict(imp=18000, clicks=260, cpc=0.42, orders=1),
 ('C15','baby bedding king size'): dict(imp=12000, clicks=170, cpc=0.95, orders=2),
 ('C16','crib mattress organic cotton'): dict(imp=9000, clicks=110, cpc=1.90, orders=1),
 ('C23','stroller with storage basket'): dict(imp=15000, clicks=210, cpc=2.30, orders=2),
 ('C24','sensory ball for babies'): dict(imp=20000, clicks=240, cpc=0.52, orders=2),
 ('C18','tear free baby wash'): dict(imp=14000, clicks=180, cpc=0.40, orders=1),
 ('C07','pull ups diapers for toddlers'): dict(imp=16000, clicks=200, cpc=0.68, orders=2),
 # 错拼变体：订单<2且花费≥$20→否定（ST-04⑤）
 ('C05','diapar overnight nb'): dict(imp=3000, clicks=80, cpc=0.50, orders=1),
 ('C06','wipess overnight sensitive'): dict(imp=2500, clicks=60, cpc=0.45, orders=0),
 # 目标关键词/长尾词：订单<3且花费≥$40→否定（ST-04④无效花费，目标词同样适用）
 ('C14','straw cup for 6 month old'): dict(imp=6000, clicks=90, cpc=0.50, orders=2),
 ('C24','crinkle ball for baby'): dict(imp=4000, clicks=70, cpc=0.60, orders=1),
}
for r in rows:
    ov = OVERRIDES.get((r['cid'], r['term']))
    if ov:
        r.update(imp=ov['imp'], clicks=ov['clicks'], cpc=ov['cpc'], orders=ov['orders'])
        r['spend'] = round(ov['clicks'] * ov['cpc'], 2)
        r['sales'] = round(ov['orders'] * r['price'], 2)
        r['cvr'] = round(ov['orders'] / ov['clicks'], 4)

# ============ 5. 处置判定（ST-04/05/06） ============
def eff_metrics(r):
    imp, clk, sp, sa, od = r['imp'], r['clicks'], r['spend'], r['sales'], r['orders']
    ctr = round(clk / imp * 100, 2) if imp else 0
    cpc = round(sp / clk, 2) if clk else 0
    cvr = round(od / clk * 100, 2) if clk else 0
    acos = round(sp / sa * 100, 1) if sa and sa > 0 else None
    return ctr, cpc, cvr, acos

for r in rows:
    cat = r['cat']
    r['ctr'], r['cpc_d'], r['cvr_d'], r['acos'] = eff_metrics(r)
    r['new_cand'] = False
    if r['clicks'] == 0:
        r['action'] = '无消耗不动作'; r['reason'] = 'ST-02 点击=0不参与处置'; r['neg_level'] = ''
        continue
    tgt = r['tacos']
    if cat == '无关词':
        r['action'] = '否定精准'; r['reason'] = 'ST-04①无关词'; r['neg_level'] = 'campaign级精准否定'
    elif cat == '竞品品牌词':
        r['action'] = '否定精准'; r['reason'] = 'ST-04②竞品词品牌防守'; r['neg_level'] = 'campaign级精准否定' if r['ctype'] != 'SB品牌词' else 'ad group级词组否定'
    elif cat == '品牌词':
        if r['bflag'] == '是':
            r['action'] = '保持'; r['reason'] = 'ST-04③品牌防守活动品牌词'; r['neg_level'] = ''
        else:
            r['action'] = '否定精准'; r['reason'] = 'ST-04③非品牌活动品牌词移交品牌活动'; r['neg_level'] = 'campaign级精准否定'
    elif cat == '错拼变体':
        if r['orders'] >= 2:
            r['action'] = '保留观察'; r['reason'] = 'ST-04⑤错拼高效词'; r['neg_level'] = ''
        elif r['spend'] >= 20:
            r['action'] = '否定精准'; r['reason'] = 'ST-04⑤错拼无效花费'; r['neg_level'] = 'campaign级精准否定' if r['ctype'] != 'SB品牌词' else 'ad group级词组否定'
        else:
            r['action'] = '保留观察'; r['reason'] = 'ST-04⑤错拼低消耗'; r['neg_level'] = ''
    else:  # 目标关键词/品类泛词/长尾词
        if r['orders'] >= 3:
            if r['acos'] is not None and r['acos'] <= tgt * 1.2 * 100:
                r['action'] = '保持'; r['reason'] = 'ST-04④订单≥3且ACoS≤目标×1.2'; r['neg_level'] = ''
            else:
                r['action'] = '降价优化'; r['reason'] = 'ST-04④订单≥3但ACoS>目标×1.2'; r['neg_level'] = ''
        elif r['spend'] >= 40:
            r['action'] = '否定精准'; r['reason'] = 'ST-04④无效花费(订单<3且花费≥$40)'; r['neg_level'] = 'campaign级精准否定' if r['ctype'] != 'SB品牌词' else 'ad group级词组否定'
        else:
            r['action'] = '保留观察'; r['reason'] = 'ST-04④低消耗观察'; r['neg_level'] = ''
    # ST-05 新增候选
    if cat in ('品类泛词', '长尾词', '错拼变体') and r['orders'] >= 5 and r['acos'] is not None \
       and r['acos'] <= tgt * 100 and norm(r['term']) not in TGT_N[r['sku']]:
        r['new_cand'] = True

# ============ 6. 汇总 ============
def agg_rows(rs):
    return dict(n=len(rs), imp=sum(r['imp'] for r in rs), clk=sum(r['clicks'] for r in rs),
                spend=round(sum(r['spend'] for r in rs), 2), sales=round(sum(r['sales'] for r in rs), 2),
                orders=sum(r['orders'] for r in rs))

cat_agg = {}
for c in ['品牌词','竞品品牌词','目标关键词','品类泛词','无关词','错拼变体','长尾词']:
    rs = [r for r in rows if r['cat'] == c]
    a = agg_rows(rs)
    a['acos'] = round(a['spend'] / a['sales'] * 100, 1) if a['sales'] else None
    a['actions'] = {}
    for r in rs:
        a['actions'][r['action']] = a['actions'].get(r['action'], 0) + 1
    a['new_cand'] = sum(1 for r in rs if r['new_cand'])
    cat_agg[c] = a

camp_agg = {}
for cid in CAMP:
    rs = [r for r in rows if r['cid'] == cid]
    a = agg_rows(rs)
    a['acos'] = round(a['spend'] / a['sales'] * 100, 1) if a['sales'] else None
    a['tacos'] = CAMP[cid][2]
    camp_agg[cid] = a

summary = dict(
    rows_total=len(rows),
    cat_counts={c: sum(1 for r in rows if r['cat'] == c) for c in cat_agg},
    action_counts={a: sum(1 for r in rows if r['action'] == a) for a in
                   ['保持','降价优化','否定精准','保留观察','无消耗不动作']},
    neg_total=sum(1 for r in rows if r['action'] == '否定精准'),
    neg_spend=round(sum(r['spend'] for r in rows if r['action'] == '否定精准'), 2),
    new_cand=sum(1 for r in rows if r['new_cand']),
    new_cand_spend=round(sum(r['spend'] for r in rows if r['new_cand']), 2),
    new_cand_sales=round(sum(r['sales'] for r in rows if r['new_cand']), 2),
    zero_click=sum(1 for r in rows if r['clicks'] == 0),
    brand_in_brand=sum(1 for r in rows if r['cat'] == '品牌词' and r['bflag'] == '是'),
    brand_in_non=sum(1 for r in rows if r['cat'] == '品牌词' and r['bflag'] == '否'),
    cat_agg=cat_agg, camp_agg=camp_agg,
    totals=agg_rows(rows),
)
summary['totals']['acos'] = round(summary['totals']['spend'] / summary['totals']['sales'] * 100, 1) if summary['totals']['sales'] else None
json.dump(dict(rows=rows, cat_agg=cat_agg, camp_agg=camp_agg, summary=summary),
          open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1, default=str)
print(json.dumps({k: summary[k] for k in ['rows_total','cat_counts','action_counts','neg_total','neg_spend','new_cand','zero_click','brand_in_brand','brand_in_non','totals']}, ensure_ascii=False, indent=1, default=str))

# ============ 7. xlsx 写入工具 ============
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=13, color='1F4E78')
NOTE_FONT = Font(size=9, color='808080', italic=True)
SECT_FONT = Font(bold=True, size=11, color='1F4E78')
THIN = Border(left=Side(style='thin', color='D0D0D0'), right=Side(style='thin', color='D0D0D0'),
              top=Side(style='thin', color='D0D0D0'), bottom=Side(style='thin', color='D0D0D0'))
WRAP = Alignment(wrap_text=True, vertical='top')

def put_table(ws, start_row, headers, data, fmts=None, widths=None):
    for j, h in enumerate(headers, 1):
        c = ws.cell(row=start_row, column=j, value=h)
        c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = Alignment(wrap_text=True, vertical='center')
    for i, row in enumerate(data):
        for j, v in enumerate(row, 1):
            c = ws.cell(row=start_row + 1 + i, column=j, value=v)
            c.border = THIN; c.alignment = WRAP
            if fmts and j in fmts: c.number_format = fmts[j]
    if widths:
        for j, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(row=start_row + 1, column=1)
    return start_row + 1 + len(data)

def note(ws, row, text):
    c = ws.cell(row=row, column=1, value=text); c.font = NOTE_FONT; c.alignment = WRAP
    return row + 1

def title(ws, row, text):
    c = ws.cell(row=row, column=1, value=text); c.font = TITLE_FONT
    return row + 1

# ============ 8. 附件01 广告活动与SKU结构 ============
wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件01 · Amazon US站广告活动与SKU结构（2025年10月）')
r = note(ws, r + 1, '数据窗口：2025-10-01 至 2025-10-31（报告导出日 2025-11-02）。币种：USD。')
r = note(ws, r, '本表为广告结构主数据：每个广告活动对应唯一SKU；目标ACOS为该活动设定的考核线（小数，0.30=30%）。')
r = note(ws, r, '品牌防守活动=是：仅承接我方品牌词流量，不执行否定操作；=否：常规投放活动。')
ws2 = wb.create_sheet('广告活动结构')
CAMP_ROWS = []
COST = {'C01':45,'C02':40,'C03':55,'C04':20,'C05':40,'C06':50,'C07':35,'C08':45,'C09':40,'C10':55,'C11':18,
        'C12':40,'C13':50,'C14':35,'C15':45,'C16':40,'C17':45,'C18':40,'C19':18,'C20':40,'C21':50,'C22':50,'C23':55,'C24':35}
OWNERS = ['陈晨','李楠','王倩','赵一帆','孙悦','周凯','吴桐','郑好','冯雪','褚宁','卫东','蒋丽']
for i, (cid, (sku, ctype, tacos, bflag, cname)) in enumerate(CAMP.items()):
    CAMP_ROWS.append([cname, cid, ctype, sku, W.SKU_NAME[sku], W.SKU_CAT2.get(sku,''),
                      round(tacos*100,0), COST[cid], bflag, OWNERS[i % len(OWNERS)],
                      '品牌词活动仅投放品牌防守词' if bflag=='是' else '常规SP/SB投放'])
put_table(ws2, 1, ['活动名称','活动ID','广告类型','关联SKU','SKU名称','二级类目','目标ACOS%','日预算USD','品牌防守活动','负责人','备注'],
          CAMP_ROWS, widths=[22,10,12,9,26,10,10,10,12,9,30])
ws3 = wb.create_sheet('SKU基准')
SKU_ROWS = [[sku, W.SKU_NAME[sku], W.SKU_CAT1.get(sku,''), W.SKU_CAT2.get(sku,''), W.SKU_PRICE_USD[sku],
             round(CAMP[[c for c,(s,_,_,_,_) in CAMP.items() if s==sku][0]][2]*100,0)]
            for sku in ['NB-DB01','NB-DB02','NB-Pull','FW-80','BF-150','SC-250','BS-4P','CM-90','BS-300','TK-100','BB-1000','SW-60']]
put_table(ws3, 1, ['SKU','SKU名称','一级类目','二级类目','售价USD','SKU目标ACOS%'], SKU_ROWS, widths=[10,30,10,12,10,14])
wb.save(os.path.join(ATT, '附件01_广告活动与SKU结构.xlsx'))

# ============ 9. 附件02 搜索词报告明细 ============
wb = wb = Workbook(); ws = wb.active; ws.title = '口径说明'
r = title(ws, 1, '附件02 · Amazon US站广告搜索词报告明细（2025年10月）')
r = note(ws, r + 1, '数据窗口：2025-10-01 至 2025-10-31。币种：USD。报告粒度：客户搜索词 × 广告活动（已按活动+搜索词聚合）。')
r = note(ws, r, '字段说明：曝光=广告展示次数；点击=广告点击次数；花费=该行广告花费(USD)；广告销售额=由该搜索词带来的广告归因销售额(USD)；订单数=归因订单数。')
r = note(ws, r, '注意：客户搜索词为买家实际输入，含错拼、同义词、场景词；同一搜索词可能出现在多个广告活动下。报告为原始导出，未做二次清洗。')
ws2 = wb.create_sheet('搜索词报告')
REP = []
for r_ in sorted(rows, key=lambda x: (x['cid'], x['rid'])):
    REP.append([r_['rid'], r_['cid'], r_['cname'], r_['sku'], r_['term'], r_['imp'], r_['clicks'],
                r_['spend'], r_['sales'], r_['orders']])
put_table(ws2, 1, ['报告行ID','活动ID','活动名称','关联SKU','客户搜索词（原始）','曝光','点击','花费USD','广告销售额USD','订单数'],
          REP, fmts={7:'#,##0',8:'#,##0',9:'#,##0.00',10:'#,##0.00',11:'#,##0'},
          widths=[12,9,20,9,42,10,8,10,14,9])
wb.save(os.path.join(ATT, '附件02_搜索词报告明细.xlsx'))

# ============ 10. 附件03 分析与处置规则 ============
wb = Workbook(); ws = wb.active; ws.title = '规则总览'
r = title(ws, 1, '附件03 · 搜索词分析与处置规则（ST-01 ~ ST-08）')
r = note(ws, r + 1, '本规则为本次搜索词分析的唯一判定依据；所有阈值、优先级、口径均以本附件为准。')
RULES = [
 ('ST-01','词类别判定','按以下优先级判定每条搜索词类别，全文转小写、压缩空格、去除标点后做包含匹配，先命中先归类：①我方品牌词变体→品牌词；②竞品品牌清单→竞品品牌词；③目标关键词库精确命中→目标关键词；④无关词典→无关词；⑤品类泛词典→品类泛词；⑥错拼词典→错拼变体；⑦其余→长尾词。词库与清单见附件04。','全部搜索词行'),
 ('ST-02','聚合与归一化口径','分析最小单元=报告行（归一化搜索词×活动）。归一化=小写+压缩空格+去除标点（如 nb+ overnight → nb overnight）。点击=0的行不参与处置判定，记为"无消耗不动作"。汇总指标一律按行求和后重算比率。','全部'),
 ('ST-03','效率指标口径','CTR=点击/曝光；CPC=花费/点击；转化率CVR=订单数/点击；ACOS=花费/广告销售额（销售额=0时记"—"，按超限处理）。目标ACOS取附件01该活动值。所有百分比须标明分母。','全部'),
 ('ST-04','处置规则','对点击>0的行按类别执行：①无关词→否定精准；②竞品品牌词→否定精准；③品牌词→品牌防守活动=是则保持，=否则否定精准（移交品牌活动）；④目标关键词/品类泛词/长尾词→订单≥3且ACoS≤目标×1.2保持，订单≥3且ACoS>目标×1.2降价优化，订单<3且花费≥$40否定精准（无效花费），订单<3且花费<$40保留观察；⑤错拼变体→订单≥2保留观察，订单<2且花费≥$20否定精准，否则保留观察。','点击>0的行'),
 ('ST-05','新增关键词候选','类别∈{品类泛词,长尾词,错拼变体} 且 订单≥5 且 ACoS≤目标ACOS×1.0 且归一化搜索词不在该SKU目标词库 → 标记"新增候选"。新增候选不改变该行处置动作；同一（归一化词,Sku）跨活动重复时取订单数最高行。','候选标记'),
 ('ST-06','否定词层级','SP活动→campaign级精准否定；SB活动→ad group级词组否定；品牌防守活动不执行否定（品牌词保持，其余按ST-04判定后按SB层级否定）。','否定行'),
 ('ST-07','节省测算口径','否定词预计节省=Σ否定行花费；新增候选预计贡献=Σ候选行广告销售额。测算仅作量级参考，不预测增量。','汇总指标'),
 ('ST-08','交付物结构','须输出：分类处置汇总、搜索词处置明细、否定词清单、新增关键词候选、活动效率汇总、汇总指标6个sheet；明细须含派生指标与处置理由；汇总百分比须标明分母。','交付物'),
]
put_table(ws, 3, ['规则编号','规则名称','规则内容','适用范围'], RULES, widths=[9,16,90,14])
ws2 = wb.create_sheet('分类优先级')
PR = [['判定顺序','类别','判定依据（附件04）','说明'],
      ['1','品牌词','我方品牌词变体（包含匹配）','我方品牌任何变体优先'],
      ['2','竞品品牌词','竞品品牌清单（包含匹配）','含竞品品牌即归竞品'],
      ['3','目标关键词','目标关键词库精确命中（归一化后全等）','仅该SKU词库'],
      ['4','无关词','无关词典（包含匹配）','不同品类/用途/人群'],
      ['5','品类泛词','品类泛词典（包含匹配）','品类级通用词'],
      ['6','错拼变体','错拼词典（包含匹配）','错拼/变体token'],
      ['7','长尾词','以上均未命中','其余长尾属性/场景词']]
put_table(ws2, 1, PR[0], PR[1:], widths=[10,14,40,40])
wb.save(os.path.join(ATT, '附件03_搜索词分析与处置规则.xlsx'))

# ============ 11. 附件04 词库与品牌清单 ============
wb = Workbook()
ws = wb.active; ws.title = '匹配口径'
r = title(ws, 1, '附件04 · 词库与品牌清单（分类判定依据）')
r = note(ws, r + 1, '归一化规则：转小写、压缩连续空格、去除除字母数字与中文外的字符（如 "nb+"→"nb"、"3+"→"3"）。')
r = note(ws, r, '匹配方式：品牌/竞品/泛词/无关/错拼词典均为"归一化后包含匹配"；目标关键词库为"归一化后全等匹配"且仅对该行SKU生效。')
r = note(ws, r, '判定优先级见附件03 ST-01：品牌词→竞品品牌词→目标关键词→无关词→品类泛词→错拼变体→长尾词，先命中先归类。')
ws2 = wb.create_sheet('我方品牌词变体')
put_table(ws2, 1, ['序号','品牌词变体','说明'], [[i+1,x,'我方品牌在US站的常见写法/变体'] for i,x in enumerate(BRAND_VAR)], widths=[6,22,40])
ws3 = wb.create_sheet('竞品品牌清单')
put_table(ws3, 1, ['序号','竞品品牌','主要品类'], [[i+1,x,'母婴竞品品牌'] for i,x in enumerate(COMP_BRAND)], widths=[6,24,30])
ws4 = wb.create_sheet('目标关键词库')
TK = []
for sku, kws in TARGET_LIB.items():
    for k in kws: TK.append([sku, W.SKU_NAME[sku], k])
put_table(ws4, 1, ['SKU','SKU名称','目标关键词（归一化前原文）'], TK, widths=[10,30,45])
ws5 = wb.create_sheet('品类泛词典')
put_table(ws5, 1, ['序号','品类泛词','说明'], [[i+1,x,'品类级通用搜索词'] for i,x in enumerate(GENERIC)], widths=[6,30,40])
ws6 = wb.create_sheet('无关词典')
put_table(ws6, 1, ['序号','无关词条','说明'], [[i+1,x,'非本品类/用途/人群/配件等不相关搜索特征'] for i,x in enumerate(IRRELEVANT)], widths=[6,30,50])
ws7 = wb.create_sheet('错拼词典')
put_table(ws7, 1, ['序号','错拼/变体token','说明'], [[i+1,x,'常见错拼、连写、分写变体'] for i,x in enumerate(MISSPELL_TOKENS)], widths=[6,20,50])
wb.save(os.path.join(ATT, '附件04_词库与品牌清单.xlsx'))

# ============ 12. 附件05 任务单与验收标准 ============
wb = Workbook(); ws = wb.active; ws.title = '任务单'
r = title(ws, 1, '附件05 · 搜索词分析任务单与验收标准')
TASK = [
 ('任务背景','棉朵BloomBaby Amazon US站2025年10月SP/SB广告搜索词报告已导出（附件02，322行）。双11大促（11-08起）前需完成搜索词健康度体检：识别浪费花费、保护品牌词、防守目标词、沉淀可新增关键词。'),
 ('分析目标','①按ST-01~ST-03完成全部322行的词类别判定与效率指标重算；②按ST-04~ST-06输出处置动作、否定层级与新增候选标记；③按ST-07~ST-08输出6个sheet的交付物，全部数字可由附件独立复算。'),
 ('输入附件','附件01广告活动与SKU结构；附件02搜索词报告明细；附件03分析与处置规则；附件04词库与品牌清单。'),
 ('交付物','搜索词分析与否定建议表.xlsx，含：分类处置汇总/搜索词处置明细/否定词清单/新增关键词候选/活动效率汇总/汇总指标6个sheet。'),
 ('质量要求','所有处置判定须引用ST规则编号；百分比须标明分母（如 ACoS=花费/广告销售额）；汇总数=明细行加总；新增候选按（归一化词,Sku）去重取订单最高行。'),
]
rr = 3
for k, v in TASK:
    ws.cell(row=rr, column=1, value=k).font = SECT_FONT
    ws.cell(row=rr, column=2, value=v).alignment = WRAP
    ws.merge_cells(start_row=rr, start_column=2, end_row=rr, end_column=6)
    rr += 1
ws.column_dimensions['A'].width = 14
for col in 'BCDEF': ws.column_dimensions[col].width = 26
ws2 = wb.create_sheet('验收标准')
ACC = [
 ['AC-01','词类别判定','322行全部完成ST-01分类；类别分布与词库匹配一致，无遗漏行'],
 ['AC-02','效率指标','CTR/CPC/CVR/ACOS按ST-03口径重算；销售额=0行ACOS记"—"并按超限处理'],
 ['AC-03','处置完整性','点击>0行均有处置动作；点击=0行记"无消耗不动作"；处置理由引用ST-04条款'],
 ['AC-04','否定层级','SP活动否定=campaign级精准否定；SB活动否定=ad group级词组否定；品牌防守活动无否定'],
 ['AC-05','新增候选','候选满足ST-05全部条件；按（归一化词,Sku）去重；不改变原处置动作'],
 ['AC-06','汇总一致','分类处置汇总/活动效率汇总/汇总指标与明细行加总一致；百分比标明分母'],
 ['AC-07','交付物结构','6个sheet齐全；否定词清单含预计节省=该行花费；单位USD'],
]
put_table(ws2, 1, ['编号','验收项','验收标准'], ACC, widths=[8,18,90])
wb.save(os.path.join(ATT, '附件05_分析任务单与验收标准.xlsx'))
print('attachments written:', os.listdir(ATT))

# ============ 13. 交付物 搜索词分析与否定建议表 ============
CAT_ORDER = ['品牌词','竞品品牌词','目标关键词','品类泛词','无关词','错拼变体','长尾词']
ACT_ORDER = ['保持','降价优化','否定精准','保留观察','无消耗不动作']

def d_metrics(r):
    return [r['ctr'], r['cpc_d'], r['cvr_d'], r['acos'] if r['acos'] is not None else '—']

wb = Workbook()
# Sheet1 分类处置汇总
ws = wb.active; ws.title = '分类处置汇总'
r_ = title(ws, 1, '搜索词分类处置汇总（322行，2025-10）')
r_ = note(ws, r_ + 1, 'ACOS=花费/广告销售额；CTR=点击/曝光；CVR=订单/点击；处置分布按行计数。')
HDR = ['词类别','行数','曝光','点击','花费USD','广告销售额USD','订单数','ACOS%','CTR%','CVR%','保持','降价优化','否定精准','保留观察','无消耗不动作','新增候选数']
data = []
for c in CAT_ORDER:
    a = cat_agg[c]
    data.append([c, a['n'], a['imp'], a['clk'], a['spend'], a['sales'], a['orders'], a['acos'],
                 round(a['clk']/a['imp']*100,2) if a['imp'] else 0,
                 round(a['orders']/a['clk']*100,2) if a['clk'] else 0,
                 a['actions'].get('保持',0), a['actions'].get('降价优化',0), a['actions'].get('否定精准',0),
                 a['actions'].get('保留观察',0), a['actions'].get('无消耗不动作',0), a['new_cand']])
t = summary['totals']
data.append(['合计', t['n'], t['imp'], t['clk'], t['spend'], t['sales'], t['orders'],
             round(t['spend']/t['sales']*100,1) if t['sales'] else '—',
             round(t['clk']/t['imp']*100,2), round(t['orders']/t['clk']*100,2),
             summary['action_counts']['保持'], summary['action_counts']['降价优化'], summary['action_counts']['否定精准'],
             summary['action_counts']['保留观察'], summary['action_counts']['无消耗不动作'], summary['new_cand']])
put_table(ws, 3, HDR, data, fmts={5:'#,##0.00',6:'#,##0.00'}, widths=[12,7,10,8,11,14,8,8,8,8,7,9,9,9,11,10])
# Sheet2 搜索词处置明细
ws = wb.create_sheet('搜索词处置明细')
r_ = title(ws, 1, '搜索词处置明细（322行）')
r_ = note(ws, r_ + 1, '派生指标：CTR=点击/曝光、CPC=花费/点击、CVR=订单/点击、ACOS=花费/广告销售额；处置理由引用ST-04/05条款。')
HDR2 = ['报告行ID','活动ID','活动名称','SKU','客户搜索词','词类别','曝光','点击','花费USD','广告销售额USD','订单数','CTR%','CPC','CVR%','ACOS%','处置动作','处置理由','否定层级','新增候选']
data2 = []
for x in sorted(rows, key=lambda z: (z['cid'], z['rid'])):
    ctr, cpc, cvr, acos = d_metrics(x)
    data2.append([x['rid'], x['cid'], x['cname'], x['sku'], x['term'], x['cat'], x['imp'], x['clicks'],
                  x['spend'], x['sales'], x['orders'], ctr, cpc, cvr, acos,
                  x['action'], x['reason'], x['neg_level'], '是' if x['new_cand'] else '否'])
put_table(ws, 3, HDR2, data2, fmts={9:'#,##0.00',10:'#,##0.00'}, widths=[12,9,20,9,40,10,9,7,10,13,8,8,7,8,8,10,34,18,9])
# Sheet3 否定词清单
ws = wb.create_sheet('否定词清单')
r_ = title(ws, 1, f"否定词清单（{summary['neg_total']}行，预计节省=Σ该行花费）")
r_ = note(ws, r_ + 1, '预计节省=该否定行本月花费（USD），按ST-07口径；否定层级按ST-06。')
negs = [x for x in rows if x['action'] == '否定精准']
data3 = [[x['rid'], x['cid'], x['cname'], x['sku'], x['term'], x['cat'], x['spend'], x['orders'],
          x['acos'] if x['acos'] is not None else '—', x['neg_level'], x['spend']] for x in sorted(negs, key=lambda z: -z['spend'])]
put_table(ws, 3, ['报告行ID','活动ID','活动名称','SKU','客户搜索词','词类别','本月花费USD','订单数','ACOS%','否定层级','预计节省USD'],
          data3, fmts={7:'#,##0.00',11:'#,##0.00'}, widths=[12,9,20,9,40,10,12,8,8,20,12])
ws.cell(row=3 + len(data3) + 2, column=1, value=f"合计：{len(data3)}行，预计节省 ${summary['neg_spend']:,.2f}").font = SECT_FONT
# Sheet4 新增关键词候选
ws = wb.create_sheet('新增关键词候选')
r_ = title(ws, 1, f"新增关键词候选（{summary['new_cand']}条，按ST-05去重）")
r_ = note(ws, r_ + 1, '候选条件：类别∈{品类泛词,长尾词,错拼变体} 且 订单≥5 且 ACoS≤目标ACOS×1.0 且不在目标词库；同一（归一化词,Sku）取订单最高行。')
cand_rows = [x for x in rows if x['new_cand']]
# 去重：同(norm,sku)取orders最高
def nk(x): return (norm(x['term']), x['sku'])
best = {}
for x in cand_rows:
    k = nk(x)
    if k not in best or x['orders'] > best[k]['orders']: best[k] = x
cands = sorted(best.values(), key=lambda z: (-z['orders'], z['sku']))
data4 = [[x['term'], x['sku'], W.SKU_NAME[x['sku']], x['cid'], x['cname'], x['cat'], x['imp'], x['clicks'],
          x['spend'], x['sales'], x['orders'], x['acos'] if x['acos'] is not None else '—',
          round(x['tacos']*100,0), '加入手动精准/词组并观察14天'] for x in cands]
put_table(ws, 3, ['建议新增关键词','SKU','SKU名称','来源活动ID','来源活动','词类别','曝光','点击','花费USD','广告销售额USD','订单数','ACOS%','目标ACOS%','建议动作'],
          data4, fmts={9:'#,##0.00',10:'#,##0.00'}, widths=[42,9,28,10,20,10,9,7,10,14,8,8,11,26])
# Sheet5 活动效率汇总
ws = wb.create_sheet('活动效率汇总')
r_ = title(ws, 1, '广告活动效率汇总（24个活动）')
r_ = note(ws, r_ + 1, '实际ACOS=Σ花费/Σ广告销售额；达标=实际ACOS≤目标ACOS；品牌防守活动仅作参考不考核。')
data5 = []
for cid, (sku, ctype, tacos, bflag, cname) in CAMP.items():
    a = camp_agg[cid]
    acos = a['acos']
    verdict = '—' if bflag == '是' else ('达标' if (acos is not None and acos <= tacos*100) else '超标')
    data5.append([cname, cid, ctype, sku, round(tacos*100,0), bflag, a['imp'], a['clk'], a['spend'], a['sales'], a['orders'], acos, verdict])
put_table(ws, 3, ['活动名称','活动ID','广告类型','SKU','目标ACOS%','品牌防守','曝光','点击','花费USD','广告销售额USD','订单数','实际ACOS%','达标判定'],
          data5, fmts={9:'#,##0.00',10:'#,##0.00'}, widths=[22,10,12,9,10,9,10,8,11,14,8,10,10])
# Sheet6 汇总指标
ws = wb.create_sheet('汇总指标')
r_ = title(ws, 1, '搜索词分析汇总指标')
SUM_ROWS = [
 ['报告总行数', summary['rows_total'], '行（归一化词×活动）'],
 ['总曝光', f"{summary['totals']['imp']:,}", '次'],
 ['总点击', f"{summary['totals']['clk']:,}", '次'],
 ['总花费', f"${summary['totals']['spend']:,.2f}", 'USD'],
 ['总广告销售额', f"${summary['totals']['sales']:,.2f}", 'USD'],
 ['总订单数', f"{summary['totals']['orders']:,}", '单'],
 ['整体CTR', f"{round(summary['totals']['clk']/summary['totals']['imp']*100,2)}%", f"点击/曝光={summary['totals']['clk']:,}/{summary['totals']['imp']:,}"],
 ['整体CPC', f"${round(summary['totals']['spend']/summary['totals']['clk'],2)}", '花费/点击'],
 ['整体CVR', f"{round(summary['totals']['orders']/summary['totals']['clk']*100,2)}%", f"订单/点击={summary['totals']['orders']:,}/{summary['totals']['clk']:,}"],
 ['整体ACOS', f"{summary['totals']['acos']}%", f"花费/广告销售额={summary['totals']['spend']:,.2f}/{summary['totals']['sales']:,.2f}"],
 ['否定词行数', summary['neg_total'], '行'],
 ['否定词预计节省', f"${summary['neg_spend']:,.2f}", 'USD=Σ否定行花费'],
 ['新增关键词候选', summary['new_cand'], '条（去重后）'],
 ['候选行花费/销售', f"${summary['new_cand_spend']:,.2f} / ${summary['new_cand_sales']:,.2f}", 'USD'],
 ['品牌词-品牌防守活动', summary['brand_in_brand'], '行→保持'],
 ['品牌词-非品牌活动', summary['brand_in_non'], '行→否定移交'],
 ['零点击行', summary['zero_click'], '行→无消耗不动作'],
]
data6 = [[k, v, d] for k, v, d in SUM_ROWS]
put_table(ws, 3, ['指标','数值','口径/分母'], data6, widths=[22,34,50])
wb.save(os.path.join(DEL, '搜索词分析与否定建议表.xlsx'))
print('deliverable written:', os.listdir(DEL))
print('cands dedup:', len(cands), 'neg:', summary['neg_total'], 'zero:', summary['zero_click'])
