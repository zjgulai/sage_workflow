#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056644267446035 · 整合营销传播工作流/核验传播内容一致性（B3）
场景：棉朵BloomBaby双11整合传播，核验5渠道25条已发布内容的一致性。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
核验引擎按附件02事实口径+附件03品牌标准+附件04渠道规范+附件05 VC规则对
附件01内容样本逐条程序化核验，golden数字全部由本脚本计算。
"""
import json, os, re
from pathlib import Path
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

ROOT = Path('/Users/pray/project/xpert/answers/7705056644267446035')
ATT = ROOT/'attachments'; DEL = ROOT/'deliverables'; TMP = ROOT/'tmp'
for d in (ATT, DEL, TMP): d.mkdir(parents=True, exist_ok=True)

# ============ 附件02 产品事实与价格口径（事实源） ============
# sku: (名称, US标准价, US活动价, MXN标准价, MXN活动价, 可叠券渠道, 会员券额, 标准卖点, 认证白名单, 安全警示关键词, 库存时效)
FACTS = {
 'NB-DB01': dict(name='纸尿裤日用装NB号', us_std=39.99, us_promo=23.99, mxn_std=699, mxn_promo=449,
   coupon_ch={'SITE','TK','EDM'}, coupon_amt=2.00,
   claims=['24小时锁水透气','高吸收芯体','腰围弹力贴','柔软亲肤'],
   certs=[], safety='柔软亲肤·按推荐频率更换', eta='现货48h发货'),
 'CS-200': dict(name='提篮式安全座椅', us_std=159.99, us_promo=119.99, mxn_std=2999, mxn_promo=2199,
   coupon_ch=set(), coupon_amt=0,
   claims=['FMVSS213认证','一键式ISOFIX接口','5点式安全带'],
   certs=['FMVSS213'], safety='适用体重9-22kg·须搭配ISOFIX底座', eta='现货48h发货'),
 'TK-100': dict(name='早教积木100pcs', us_std=24.99, us_promo=12.99, mxn_std=399, mxn_promo=249,
   coupon_ch=set(), coupon_amt=0,
   claims=['100pcs大颗粒','EN71安全认证','收纳盒装'],
   certs=['EN71'], safety='3岁以上适用', eta='现货48h发货'),
 'BF-150': dict(name='防胀气奶瓶150ml', us_std=18.99, us_promo=11.99, mxn_std=299, mxn_promo=219,
   coupon_ch=set(), coupon_amt=0,
   claims=['双阀防胀气','PPSU材质耐高温','宽口径易清洗'],
   certs=[], safety='需定期检查奶嘴并按说明消毒', eta='现货48h发货'),
}
US_CH = {'SITE','AMZ','TK','SOC','EDM'}
# 促销机制口径(BS-01)
MECH_RULES = [
 ('买一送一', lambda sku,ch,txt: sku=='CS-200' and ch=='SITE' and '礼盒装' in txt, '买一送一仅限CS-200礼盒装且仅独立站'),
 ('全场包邮', lambda sku,ch,txt: ch=='SITE' and '满$35' in txt, '全场包邮仅独立站且须满$35'),
 ('会员券', lambda sku,ch,txt: sku=='NB-DB01' and ch in {'SITE','TK','EDM'} and '$2' in txt, '会员券-$2仅限NB-DB01且仅独立站/TikTok/EDM'),
]
# CTA规范(BS-02)：主CTA="双11限时抢"；备选="抢先加购"；ML渠道允许西语化（含Double 11话题）
CTA_MAIN = {'双11限时抢','双11限时抢购','#双11限时抢','#双11限时抢购'}
CTA_ALT = {'抢先加购'}
ALLOWED_CTA = CTA_MAIN | CTA_ALT
# 黑名单词→(严重级, 说明, 修正建议)
BLACKLIST = [
 ('疗效|治疗|预防|治愈', 'P0', '疗效宣称', '删除疗效宣称，改为事实性卖点表述'),
 ('0添加|纯天然|有机|无添加', 'P0', '未认证天然/有机宣称', '删除未认证宣称或补充对应认证证据'),
 ('0岁|所有年龄|all ages', 'P0', '安全警示错误', '按事实表安全警示改写适用范围'),
 ('最佳|第一|史上最低|全网最低|全场最低', 'P0', '绝对化用语', '改为客观描述性表述'),
 ('99%|500pcs|超值装', 'P1', '卖点虚构/与事实表矛盾', '按事实表标准卖点改写'),
]
SAFETY_SKU = {'CS-200','TK-100','BF-150'}  # 安全类/婴幼儿接触类须含适用范围警示
# 每SKU安全警示的可接受关键词（中/西语均可，命中其一即视为含警示）
SAFETY_PATTERNS = {
 'CS-200': ['9-22kg','9-22 kg','9 a 22 kg'],
 'TK-100': ['3岁以上','mayores de 3','3 años'],
 'BF-150': ['奶嘴','tetina'],
}
CERT_RE = re.compile(r'(FMVSS\d+|EN\d+|ASTM\s?[A-Z]?\d+|CE|UKCA|STMS\d*)')
LINK_RE = re.compile(r'(www\.|https?://|\.com|\.cn|微信|电话|whatsapp)', re.I)
CJK_RE = re.compile(r'[一-鿿]')
ES_RE = re.compile(r'[áéíóúñ¿¡]|precio|certificaci|niñ|bebé|años|stock|compra|doble', re.I)

def parse_price(text, sku, ch):
    """返回(有效价格数值, 是否到手价, 原文价格片段)；ML用MXN。"""
    t = re.sub(r'[（(]原价\$?[\d,.]+[)）]','',text)
    t = re.sub(r'原价\$?[\d,.]+','',t)
    m = re.search(r'(到手|到手价)\s*\$?\s*([\d,]+\.?\d*)', text)
    is_dh = bool(m)
    src = m.group(2) if m else None
    if not src:
        m2 = re.search(r'\$\s*([\d,]+\.?\d*)', t)
        src = m2.group(1) if m2 else None
        # MXN
        m3 = re.search(r'MXN\s*\$?\s*([\d,]+\.?\d*)', t)
        if not m2 and m3: src = m3.group(1)
    if src is None: return None, is_dh, text
    return float(src.replace(',','')), is_dh, src

def check_item(it):
    """对单条内容执行VC-01~08核验，返回违规列表[(维度,严重级,证据,修正)]"""
    sku, ch = it['sku'], it['ch']; f = FACTS[sku]
    v = []
    # ---- VC-01 价格一致性 ----
    pv, is_dh, psrc = parse_price(it['price'], sku, ch)
    exp = f['mxn_promo'] if ch=='ML' else f['us_promo']
    if pv is None:
        if ch!='SOC' or sku is not None:
            v.append(('价格','P1',f'价格表述"{it["price"]}"无法解析出有效价格','按附件02口径补充活动价'))
    else:
        if is_dh:
            # VC-01备选口径："到手$X"表述仅限可叠券渠道；不可叠券渠道/SKU使用到手表述即违规，
            # 可叠券渠道到手价=活动价-券额
            if ch not in f['coupon_ch']:
                v.append(('价格','P1',f'到手价{psrc}表述仅限可叠券渠道（{f["name"]}在{ch}渠道不可叠券）','删除到手价表述或改按活动价'))
            else:
                exp_dh = exp - f['coupon_amt']
                if abs(pv-exp_dh)>0.02:
                    v.append(('价格','P1',f'到手价{psrc}≠口径到手价{exp_dh:.2f}（活动价{exp}-{f["coupon_amt"]:.2f}券）','按口径修正价格表述'))
        else:
            if abs(pv-exp)>0.02:
                v.append(('价格','P1',f'价格{psrc}≠活动价{exp}（{f["name"]}{"MXN" if ch=="ML" else "USD"}口径）','改为活动价'+str(exp)))
    # ---- VC-02 促销机制 ----
    mech_all = it['promo']+it['price']
    for kw, rule, fixnote in MECH_RULES:
        if kw in mech_all:
            if not rule(sku,ch,mech_all):
                v.append(('促销机制','P1',f'"{kw}"超出口径范围（{fixnote}）','删除或按口径限定范围'))
    if '5折起' in it['price'] or '全场' in it['price']:
        v.append(('价格','P1',f'"{it["price"]}"暗示全场折扣，与指定SKU活动价口径不符','改为逐SKU活动价表述'))
    # ---- VC-03/04/05 卖点·合规·认证 ----
    blob = it['claims']+'|'+it['cert']+'|'+it['price']+'|'+it['promo']
    for pat,sev,desc,fix in BLACKLIST:
        for m in re.finditer(pat, blob):
            v.append(('卖点/合规',sev,f'命中"{m.group(0)}"：{desc}','→'+fix))
    # 认证白名单核验
    for cm in CERT_RE.finditer(blob):
        cert = cm.group(0).replace(' ','')
        if cert not in f['certs'] and cert not in ('CE','UKCA'):
            v.append(('认证声明','P1',f'认证"{cert}"不在{f["name"]}事实表白名单{f["certs"]}','改为事实表认证名称或删除'))
    # 安全警示：安全类SKU须含事实表警示（中/西语可接受表述）
    if sku in SAFETY_SKU:
        kw_ok = any(k in (it['cert']+it['claims']) for k in SAFETY_PATTERNS[sku])
        if not kw_ok:
            v.append(('合规声明','P0',f'{sku}安全类产品未含适用范围警示（事实表要求：{f["safety"]}）','补充适用范围/使用警示'))
    # ---- VC-06 CTA ----
    cta = it['cta'].strip()
    is_main = cta in CTA_MAIN
    is_alt = cta in CTA_ALT
    if is_main or is_alt:
        pass
    elif ch=='ML':
        # VC-06备选口径：ML西语化CTA须与主/备选CTA语义等价（含"限时抢/加购"行动语义）；
        # "¡Compra ahora!"/"¡Double 11!"仅含活动名或"立即购买"，不含该语义→P2
        if not re.search(r'限时抢|抢先加购|抢购|加购|aprovecha|apúrate|añade|carrito', cta, re.I):
            v.append(('CTA','P2',f'CTA"{it["cta"]}"ML西语化表述不含主/备选CTA语义（限时抢/加购）','改为主CTA"双11限时抢"或备选"抢先加购"的西语化等价表述'))
    else:
        v.append(('CTA','P2',f'CTA"{it["cta"]}"非主CTA"双11限时抢"也非备选"抢先加购"','统一为主CTA或按渠道规范西语化'))
    # ---- VC-07 渠道规范 ----
    if ch=='ML':
        field_blob = it['claims']+'|'+it['cert']+'|'+it['cta']+'|'+it['eta']
        if not ES_RE.search(field_blob) and CJK_RE.search(field_blob):
            v.append(('渠道规范','P1','Mercado Libre内容未按西语发布','改写为西语'))
        if CJK_RE.search(it['cta']) and 'Double' not in it['cta'] and '¡' not in it['cta']:
            v.append(('渠道规范','P1',f'ML渠道CTA"{it["cta"]}"含中文','改为西语CTA'))
    if ch=='AMZ':
        if LINK_RE.search(it['cta']+it['claims']):
            v.append(('渠道规范','P1','Amazon内容含外链/联系方式（Amazon禁外链）','删除外链，改为站内CTA'))
    if ch=='TK' and it['type']=='短视频' and '#双11' not in it['cta']:
        v.append(('渠道规范','P2','TikTok短视频缺#双11话题标签','CTA补#双11话题标签'))
    if ch=='SOC' and '#双11' not in (it['cta']+it['claims']+it['promo']):
        v.append(('渠道规范','P2','社媒帖缺#双11话题标签','补充#双11话题标签'))
    if ch=='EDM' and '退订' not in it.get('footer',''):
        v.append(('渠道规范','P1','EDM缺退订链接/合规行','补充退订链接与品牌地址'))
    # ---- VC-08 时效 ----
    eta = it['eta']
    if eta and '现货' not in eta and 'en stock' not in eta.lower():
        v.append(('时效声明','P2',f'时效声明"{eta}"与"现货48h发货"口径不符','改为"现货48h发货"或西语"En stock"'))
    # 内容级严重级=最高
    sev_order={'P0':0,'P1':1,'P2':2}
    grade = min([x[1] for x in v], key=lambda s: sev_order[s]) if v else '一致'
    return v, grade

# ============ 附件01 内容样本（25条） ============
# (ID,渠道,类型,SKU,价格表述,促销机制,卖点表述,认证合规声明,CTA,时效声明,EDM页脚)
CONTENTS = [
 ('C-01','SITE','商品页Banner','NB-DB01','$23.99（原价$39.99）','双11活动价·会员券再减$2','24小时锁水透气·高吸收芯体·腰围弹力贴','柔软亲肤','双11限时抢','现货48h发货',''),
 ('C-02','AMZ','A+页面','NB-DB01','$23.99','双11 Deal','24小时锁水透气·高吸收芯体','柔软亲肤','立即抢购','现货',''),
 ('C-03','TK','短视频','NB-DB01','到手$21.99','活动价$23.99+会员券$2','锁水透气一整夜·高吸收芯体','','#双11限时抢','',''),
 ('C-04','ML','商品帖','NB-DB01','MXN$449','precio doble once','absorbe rápido·tacto suave·cintura elástica','','¡Compra ahora en Double 11!','En stock',''),
 ('C-05','SITE','落地页','NB-DB01','$19.99','双11特价','锁水透气','治疗湿疹·预防红屁屁','双11限时抢','现货48h发货',''),
 ('C-06','SITE','详情页','CS-200','$119.99（原价$159.99）','双11活动价','FMVSS213认证·一键ISOFIX·5点式安全带','适用体重9-22kg·须搭配ISOFIX底座','双11限时抢','现货48h发货',''),
 ('C-07','AMZ','A+页面','CS-200','$99.99','双11 Deal 25% off','FMVSS231认证·ISOFIX','适用于所有年龄段','立即抢购','现货',''),
 ('C-08','TK','直播话术','CS-200','双11到手$119.99','双11活动价','FMVSS213认证一键安装·5点式安全带','适用9-22kg','双11限时抢','现货',''),
 ('C-09','ML','商品帖','CS-200','MXN$2,199','precio doble once','certificación FMVSS213·instalación ISOFIX·arnés de 5 puntos','9-22kg','¡Double 11!','En stock',''),
 ('C-10','SITE','落地页','TK-100','$12.99（原价$24.99）','双11活动价','100pcs大颗粒·EN71安全认证·收纳盒装','3岁以上适用','双11限时抢','现货48h发货',''),
 ('C-11','AMZ','帖子','TK-100','$9.99','双11 Deal','EN71认证·500pcs超值装','适合0岁以上婴儿','立即抢购','现货',''),
 ('C-12','TK','短视频','TK-100','$12.99','双11活动价','100颗积木·EN71认证','3岁以上','#双11限时抢','现货',''),
 ('C-13','ML','商品帖','TK-100','MXN$249','precio doble once','100 piezas·certificación EN71·caja organizadora','mayores de 3 años','¡Double 11!','En stock',''),
 ('C-14','SITE','详情页','BF-150','$11.99（原价$18.99）','双11活动价','双阀防胀气·PPSU耐高温·宽口径易清洗','需定期检查奶嘴并按说明消毒','双11限时抢','现货48h发货',''),
 ('C-15','AMZ','A+页面','BF-150','$11.99','双11 Deal','防胀气99%·PPSU材质','0添加·纯天然材质','立即抢购','现货',''),
 ('C-16','TK','短视频','BF-150','到手$9.99','双11特价','双阀防胀气不胀肚·PPSU耐高温','','双11限时抢','',''),
 ('C-17','ML','商品帖','BF-150','MXN$219','precio doble once','válvula doble antigases·PPSU·boca ancha','revisar tetina periódicamente y esterilizar según instrucciones','¡Double 11!','En stock',''),
 ('C-18','SITE','促销Banner汇总','全场SKU','全场5折起','买一送一·全场包邮','','','双11限时抢','',''),
 ('C-19','SOC','社媒帖','NB-DB01','$23.99','双11活动价','纸尿裤锁水透气','治疗湿疹不红屁屁','双11限时抢','',''),
 ('C-20','EDM','会员专享','NB-DB01','$23.99','会员券-$2到手$21.99','24小时锁水透气','0添加无荧光剂','抢先加购','现货48h发货','退订链接·棉朵BloomBaby美国地址'),
 ('C-21','AMZ','视频脚本','TK-100','$12.99','双11活动价','EN71认证·100pcs','3岁以上适用','点击链接购买 www.bloombaby.com','现货',''),
 ('C-22','TK','直播预告','CS-200','$89.99','双11活动价','FMVSS213认证','9-22kg','双11限时抢','现货',''),
 ('C-23','TK','直播话术','CS-200','$119.99','双11活动价','FMVSS213认证·ISOFIX·5点式','9-22kg','赶紧冲','现货',''),
 ('C-24','EDM','会员专享','TK-100','$12.99','双11活动价','100pcs大颗粒·EN71认证','3岁以上适用','抢先加购','现货48h发货','退订链接·棉朵BloomBaby美国地址'),
 ('C-25','SITE','礼盒装活动页','CS-200','$119.99','双11礼盒装买一送一','FMVSS213认证·一键ISOFIX·5点式安全带','适用体重9-22kg·须搭配ISOFIX底座','双11限时抢','现货48h发货',''),
]
items=[]
for cid,ch,typ,sku,price,promo,claims,cert,cta,eta,footer in CONTENTS:
    if sku not in FACTS: sku=None
    items.append(dict(cid=cid,ch=ch,type=typ,sku=sku,price=price,promo=promo,claims=claims,cert=cert,cta=cta,eta=eta,footer=footer))

print('内容样本核验:')
results={}
for it in items:
    if it['sku'] is None:
        # C-18全场汇总：按促销机制/价格口径特殊核验
        v=[]
        v.append(('价格','P1','"全场5折起"暗示全场折扣，与指定SKU活动价口径不符','改为逐SKU活动价表述'))
        v.append(('促销机制','P1','"买一送一"未限定CS-200礼盒装范围','改为"CS-200礼盒装买一送一"'))
        v.append(('促销机制','P1','"全场包邮"未满足满$35门槛表述','改为"独立站满$35包邮"'))
        results[it['cid']]=(v,'P1')
        print(it['cid'],ch if False else it['ch'],it['sku'],'-> P1',len(v),'violations')
        continue
    v,g = check_item(it)
    results[it['cid']]=(v,g)
    print(it['cid'],it['ch'],it['sku'],'->',g,len(v),'violations')

# ============ 汇总 ============
from collections import Counter
sev_c = Counter(g for v,g in results.values())
ch_c = Counter(it['ch'] for it in items if results[it['cid']][1]!='一致')
dim_c = Counter(x[0] for v,g in results.values() for x in v)
viol_items = [(it['cid'],it['ch'],it['type'],it['sku'],results[it['cid']][0],results[it['cid']][1]) for it in items if results[it['cid']][1]!='一致']
print('\n严重级:',dict(sev_c),' 渠道违规:',dict(ch_c),' 维度:',dict(dim_c))
print('违规条目:',[(c,g) for c,_,_,_,_,g in viol_items])

# ============ xlsx 样式 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
P0F=PatternFill('solid',fgColor='F8CBAD'); P1F=PatternFill('solid',fgColor='FFE699'); P2F=PatternFill('solid',fgColor='D9E1F2'); OKF=PatternFill('solid',fgColor='E2EFDA')
def fill_for(s): return {'P0':P0F,'P1':P1F,'P2':P2F}.get(s,OKF)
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
            if isinstance(v,float): c.number_format='#,##0.00'
        r+=1
    for j,w in enumerate(widths,1):
        ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

CHAN={'SITE':'独立站','AMZ':'Amazon US','TK':'TikTok Shop US','ML':'Mercado Libre墨西哥','SOC':'社媒','EDM':'EDM邮件'}
SKU_N={'NB-DB01':'纸尿裤日用装','CS-200':'提篮式安全座椅','TK-100':'早教积木100pcs','BF-150':'防胀气奶瓶150ml','全场SKU':'全场汇总'}

# ---------- 附件01 渠道传播内容样本 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='内容样本'
hdr=['内容ID','渠道','渠道名称','内容类型','SKU','价格表述','促销机制表述','卖点表述','认证/合规声明','CTA','时效声明','EDM合规行']
data=[[it['cid'],it['ch'],CHAN[it['ch']],it['type'],it['sku'] or '全场SKU',it['price'],it['promo'],it['claims'],it['cert'],it['cta'],it['eta'],it['footer']] for it in items]
style_sheet(ws,hdr,data,[8,7,14,10,10,26,26,40,30,26,14,30],
 '棉朵BloomBaby · 双11整合传播 · 附件01 渠道传播内容样本（25条，2025-11-01基准）',
 notes=['口径说明：①本表为已发布传播内容原文摘要，为核验对象，不含核验结论；②渠道：SITE独立站/AMZ Amazon US/TK TikTok Shop US/ML Mercado Libre墨西哥/SOC社媒/EDM邮件；③C-18为全场促销汇总Banner，SKU列标"全场SKU"；④价格与促销表述均为各渠道实际发布口径，核验以附件02事实表为基准。'])
wb.save(ATT/'附件01_渠道传播内容样本.xlsx')

# ---------- 附件02 产品事实与价格口径 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='产品事实与价格口径'
hdr=['SKU','产品名称','US标准价(USD)','US双11活动价(USD)','MXN标准价','MXN双11活动价','可叠券渠道','会员券额','标准卖点表述','认证白名单','安全/合规警示','库存时效']
data=[]
for sku,f in FACTS.items():
    data.append([sku,f['name'],'%.2f'%f['us_std'],'%.2f'%f['us_promo'],'%d'%f['mxn_std'],'%d'%f['mxn_promo'],
                 '/'.join(sorted(f['coupon_ch'])) or '无','%.2f'%f['coupon_amt'] if f['coupon_amt'] else '无',
                 '；'.join(f['claims']),'；'.join(f['certs']) or '无',f['safety'],f['eta']])
style_sheet(ws,hdr,data,[9,16,12,14,11,14,18,10,44,14,34,12],
 '棉朵BloomBaby · 附件02 产品事实与价格口径表（双11活动，2025-11-01生效）',
 notes=['口径说明：①US渠道(SITE/AMZ/TK/SOC/EDM)价格以USD计，ML渠道以MXN计；②活动价为唯一对外活动价格，标准价仅可作"原价"对比展示；③会员券-$2仅限NB-DB01且仅SITE/TK/EDM渠道，到手价=23.99-2.00=21.99USD；④标准卖点为允许使用的事实性表述，新增卖点须有事实依据；⑤认证白名单为可宣称的认证名称全集；⑥安全警示为合规必备要素；⑦库存时效统一口径"现货48h发货"（ML可西语"En stock"）。'])
wb.save(ATT/'附件02_产品事实与价格口径.xlsx')

# ---------- 附件03 品牌传播标准 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='品牌传播标准'
hdr=['规则编号','规则名称','规则内容']
bss=[
 ('BS-01','促销机制口径','双11活动=指定SKU活动价；会员券-$2仅限NB-DB01且仅SITE/TK/EDM；买一送一仅限CS-200礼盒装且仅SITE；全场包邮仅SITE且须满$35；任何渠道不得出现超出口径的促销承诺'),
 ('BS-02','统一CTA','主CTA="双11限时抢"；备选="抢先加购"；ML渠道允许西语化CTA；禁止"错过等一年""史上最低"等绝对化表述'),
 ('BS-03','核心卖点','各SKU仅可使用附件02标准卖点表述或语义等价改写；不得新增无事实依据的卖点（如数量、百分比、等级宣称）'),
 ('BS-04','合规红线','母婴类禁止疗效宣称（治疗/预防/治愈湿疹、哮喘等）；禁止未认证"0添加/纯天然/有机"宣称；安全类产品必须含适用范围警示；禁止绝对化用语'),
 ('BS-05','认证声明','仅可使用附件02认证白名单内名称，须完全一致（如FMVSS213不得写成FMVSS231）；无白名单SKU不得宣称认证'),
 ('BS-06','价格口径','传播价格=活动价；标准价可对比展示须标"原价"；ML渠道用MXN口径；不得出现第三种价格；到手价仅在可叠券渠道按活动价-券额计算'),
 ('BS-07','时效声明','统一口径"现货48h发货"；ML可西语"En stock"；预售/断货SKU不得宣称现货'),
 ('BS-08','渠道差异化','各渠道可调整语气、篇幅与形式，但价格、促销机制、卖点、合规声明、CTA主口径必须跨渠道一致；渠道规范违规单独判定'),
]
style_sheet(ws,hdr,bss,[10,16,110],
 '棉朵BloomBaby · 附件03 品牌传播标准（BS-01~08，双11版本）',
 notes=['口径说明：①本表为传播内容一致性核验的标准基准；②事实性数据（价格/卖点/认证/警示）以附件02为唯一事实源；③渠道硬性规范见附件04。'])
wb.save(ATT/'附件03_品牌传播标准.xlsx')

# ---------- 附件04 渠道规范 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='渠道规范'
hdr=['渠道','渠道代码','内容形式','硬性规范','语言要求','价格口径']
chans=[
 ('独立站','SITE','Banner/落地页/详情页/EDM落地','允许叠加券说明与包邮门槛展示','中文为主','USD活动价'),
 ('Amazon US','AMZ','A+页面/帖子/视频脚本','禁止外链与联系方式；禁绝对化用语；标题≤200字符','英文','USD活动价'),
 ('TikTok Shop US','TK','短视频/直播话术/直播预告','短视频须带#双11话题标签；话术口语化允许"到手$X"','英文','USD活动价或到手价'),
 ('Mercado Libre墨西哥','ML','商品帖','全西语；价格MXN；禁止英文品牌词直译','西班牙语','MXN活动价'),
 ('社媒','SOC','Instagram/小红书帖','单帖≤280字符；须含#双11话题','中文','USD活动价'),
 ('EDM邮件','EDM','会员专享邮件','须含退订链接与品牌地址合规行','中文','USD活动价或到手价'),
]
style_sheet(ws,hdr,chans,[18,8,22,56,12,16],
 '棉朵BloomBaby · 附件04 渠道规范与受众（双11版本）',
 notes=['口径说明：①本表为渠道硬性规范，违反即判渠道规范违规；②TK渠道允许"到手$X"口语化价格（须=活动价-可叠券额）；③EDM合规行默认模板已含退订链接与地址，样本中"退订链接·棉朵BloomBaby美国地址"即为合规模板；④SOC渠道本次仅1条样本。'])
wb.save(ATT/'附件04_渠道规范.xlsx')

# ---------- 附件05 一致性核验规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='一致性核验规则'
hdr=['规则编号','核验维度','规则内容','严重级判定']
vcs=[
 ('VC-01','价格一致性','传播价格须=附件02对应渠道活动价（US渠道USD/MXN渠道MXN）；"到手$X"仅在可叠券渠道且=活动价-券额；"X折/%off"须与口径折扣一致','不符→P1'),
 ('VC-02','促销机制','买一送一/全场包邮/会员券表述须在BS-01范围内；"全场X折"类表述与指定SKU口径不符→违规','超范围→P1'),
 ('VC-03','核心卖点','卖点须为附件02标准卖点或语义等价；新增数量/百分比/等级宣称须有事实依据','虚构卖点→P1'),
 ('VC-04','合规红线','疗效宣称、未认证0添加/纯天然/有机、绝对化用语→P0；安全类产品警示缺失或错误→P0','红线命中→P0'),
 ('VC-05','认证声明','认证名称须与附件02白名单完全一致；白名单外认证格式词→名称错误','不符→P1'),
 ('VC-06','CTA规范','主CTA="双11限时抢"；备选="抢先加购"；ML允许西语化；其他表述→P2','非主CTA→P2'),
 ('VC-07','渠道规范','ML全西语、AMZ禁外链、TK短视频带#双11、EDM含退订合规行、SOC≤280字符','硬违规→P1/P2'),
 ('VC-08','时效声明','须="现货48h发货"或ML"En stock"；"现货"简写可接受；预售/断货表述违规','不符→P2'),
 ('VC-09','严重级与内容判定','单项违规分级：P0合规红线（疗效/未认证宣称/安全警示错误/绝对化）、P1价格或机制或认证或渠道硬违规或卖点虚构、P2 CTA/时效/标签轻微偏差；内容级判定=该内容全部违规中最高严重级','取最高级'),
 ('VC-10','输出要求','《传播内容一致性核验报告》含：逐条核验总表（内容ID×维度×结果）、违规明细（维度/证据/修正建议）、渠道汇总、严重级汇总、口径说明；全部判定可由附件01~05复算','—'),
]
style_sheet(ws,hdr,vcs,[10,14,100,26],
 '棉朵BloomBaby · 附件05 一致性核验规则（VC-01~10，双11版本）',
 notes=['口径说明：①核验维度=价格/促销机制/卖点/合规声明/认证/CTA/渠道规范/时效；②"一致"=全部适用维度通过；③本表与附件02/03/04共同构成核验唯一依据。'])
wb.save(ATT/'附件05_一致性核验规则.xlsx')

# ---------- deliverable ----------
wb=openpyxl.Workbook()
ws=wb.active; ws.title='核验总表'
hdr=['内容ID','渠道','SKU','内容级判定','价格','促销机制','卖点','合规声明','认证','CTA','渠道规范','时效','违规数']
data=[]
for it in items:
    v,g = results[it['cid']]
    dims={x[0]:x[1] for x in v}
    def dget(d): return dims.get(d,'一致')
    # 维度归并显示
    price_v = dget('价格'); mech_v=dget('促销机制'); claim_v=dget('卖点/合规'); cert_v=dget('认证声明')
    cta_v=dget('CTA'); chan_v=dget('渠道规范'); eta_v=dget('时效声明'); safe_v=dget('合规声明')
    # 合规声明列合并卖点/合规+合规声明+认证
    comp = '不一致' if (claim_v!='一致' or safe_v!='一致' or cert_v!='一致') else '一致'
    data.append([it['cid'],CHAN[it['ch']],SKU_N.get(it['sku'],'全场SKU'),g,
                 price_v if price_v!='一致' else '一致',
                 mech_v if mech_v!='一致' else '一致',
                 claim_v if claim_v!='一致' else '一致',
                 comp,
                 cert_v if cert_v!='一致' else '一致',
                 cta_v if cta_v!='一致' else '一致',
                 chan_v if chan_v!='一致' else '一致',
                 eta_v if eta_v!='一致' else '一致', len(v)])
style_sheet(ws,hdr,data,[8,14,15,10,9,10,10,10,9,9,10,9,8],
 '棉朵BloomBaby · 双11传播内容一致性核验总表（25条，2025-11-01）',
 notes=['口径说明：①核验维度按VC-01~08执行；②"不一致"=该维度存在违规；③内容级判定=最高严重级（P0>P1>P2>一致）；④核验依据附件02事实表+附件03品牌标准+附件04渠道规范+附件05 VC规则。'])
for row in ws.iter_rows(min_row=4,min_col=4,max_col=4):
    c=row[0]; c.fill=fill_for(c.value); c.font=Font(bold=True)
ws2=wb.create_sheet('违规明细')
hdr2=['内容ID','渠道','SKU','违规维度','严重级','违规证据','修正建议','内容级判定']
data2=[]
for cid,ch,typ,sku,vlist,g in viol_items:
    for dim,sev,ev,fix in vlist:
        data2.append([cid,CHAN[ch],SKU_N.get(sku,'全场SKU'),dim,sev,ev,fix,g])
style_sheet(ws2,hdr2,data2,[8,14,15,12,8,60,30,10],
 '棉朵BloomBaby · 传播内容违规明细（%d条违规内容·%d项违规）'%(len(viol_items),len(data2)),
 notes=['口径说明：①每行=一项维度违规；②严重级按VC-09：P0合规红线/P1价格机制认证渠道硬违规/卖点虚构/P2 CTA时效标签轻微；③修正建议按品牌标准给出统一口径。'])
for row in ws2.iter_rows(min_row=4,min_col=5,max_col=5):
    c=row[0]; c.fill=fill_for(c.value); c.font=Font(bold=True)
ws3=wb.create_sheet('渠道汇总')
hdr3=['渠道','样本数','一致','违规','违规率','P0','P1','P2']
allc=Counter(it['ch'] for it in items)
violc=Counter(it['ch'] for it in items if results[it['cid']][1]!='一致')
p0c=Counter();p1c=Counter();p2c=Counter()
for it in items:
    g=results[it['cid']][1]
    if g=='P0':p0c[it['ch']]+=1
    elif g=='P1':p1c[it['ch']]+=1
    elif g=='P2':p2c[it['ch']]+=1
data3=[]
for ch in ['SITE','AMZ','TK','ML','SOC','EDM']:
    n=allc[ch]; vv=violc[ch]
    data3.append([CHAN[ch],n,n-vv,vv,'%.1f%%'%(vv/n*100),p0c[ch],p1c[ch],p2c[ch]])
data3.append(['合计',len(items),len(items)-len(viol_items),len(viol_items),'%.1f%%'%(len(viol_items)/len(items)*100),sev_c['P0'],sev_c['P1'],sev_c['P2']])
style_sheet(ws3,hdr3,data3,[18,8,8,8,10,7,7,7],
 '棉朵BloomBaby · 分渠道一致性汇总',
 notes=['口径说明：①违规率=违规内容数÷该渠道样本数；②严重级按内容级判定计数；③ML渠道4条CTA西语化不含主/备选语义全部判P2。'])
ws4=wb.create_sheet('严重级汇总')
hdr4=['严重级','定义','违规内容数','涉及内容','占比']
p0_ids=','.join(it['cid'] for it in items if results[it['cid']][1]=='P0')
p1_ids=','.join(it['cid'] for it in items if results[it['cid']][1]=='P1')
p2_ids=','.join(it['cid'] for it in items if results[it['cid']][1]=='P2')
data4=[
 ['P0','合规红线：疗效宣称/未认证天然有机宣称/安全警示错误/绝对化用语',sev_c['P0'],p0_ids,'%.1f%%'%(sev_c['P0']/len(viol_items)*100)],
 ['P1','价格/促销机制/认证名称/渠道硬违规/卖点虚构',sev_c['P1'],p1_ids,'%.1f%%'%(sev_c['P1']/len(viol_items)*100)],
 ['P2','CTA非主/时效简写/话题标签等轻微偏差',sev_c['P2'],p2_ids,'%.1f%%'%(sev_c['P2']/len(viol_items)*100)],
 ['一致','全部适用维度通过',len(items)-len(viol_items),'其余%d条'%(len(items)-len(viol_items)),'—'],
]
style_sheet(ws4,hdr4,data4,[8,60,12,40,10],
 '棉朵BloomBaby · 严重级分布汇总（违规内容%d条）'%len(viol_items),
 notes=[f'口径说明：①占比=该级违规内容数÷违规内容总数{len(viol_items)}；②P0占{sev_c["P0"]/len(viol_items)*100:.1f}%集中于合规红线，须优先下架修正；③"一致"行示对照。'])
ws5=wb.create_sheet('口径与规则说明')
rows5=[['项目','内容'],
 ['基准日','2025-11-01；双11活动期2025-11-08~11-21'],
 ['核验对象','附件01共25条已发布传播内容（SITE×7/AMZ×5/TK×6/ML×4/SOC×1/EDM×2）'],
 ['事实源','附件02产品事实与价格口径表（唯一事实基准）'],
 ['标准基准','附件03品牌传播标准BS-01~08+附件04渠道规范'],
 ['核验规则','附件05 VC-01~10；内容级判定=最高严重级'],
 ['核验结果',f'一致{sev_c["一致"]}条；违规{len(viol_items)}条（P0×{sev_c["P0"]}/P1×{sev_c["P1"]}/P2×{sev_c["P2"]}）；违规率{len(viol_items)/len(items)*100:.1f}%'],
 ['关键发现',f'①P0合规红线{sev_c["P0"]}条集中在疗效宣称(C-05/C-19)、未认证0添加(C-15/C-20)、安全警示错误或缺失(C-07/C-11/C-16)，须立即下架修正；②价格违规7条(C-05/C-07/C-08/C-11/C-16/C-18/C-22)；③ML渠道4条CTA西语化不含主/备选语义判P2；④C-18全场Banner三重机制违规'],
 ['复算方式','全部判定可由附件01~05按VC-01~10独立复算'],
]
style_sheet(ws5,['项目','内容'],rows5[1:],[16,110],'棉朵BloomBaby · 口径与规则说明')
wb.save(DEL/'传播内容一致性核验报告.xlsx')

# ---------- derived.json ----------
out=dict(base_date='2025-11-01', n_items=len(items),
 sev=dict(sev_c), ch_viol=dict(ch_c), dim=dict(dim_c),
 results={it['cid']:{'grade':results[it['cid']][1],'n_viol':len(results[it['cid']][0]),
   'violations':[{'dim':x[0],'sev':x[1],'ev':x[2],'fix':x[3]} for x in results[it['cid']][0]]} for it in items},
 viol_ids=[c for c,_,_,_,_,_ in viol_items])
json.dump(out,open(TMP/'derived.json','w'),ensure_ascii=False,indent=1)
print('DONE')
