# -*- coding: utf-8 -*-
"""盲答缺陷判定：42行×RU-01~18逐项核验"""
import json
drafts=json.load(open('tmp/work/drafts.json'))
NAME={d['SKU编码']:d['商品名称'] for d in drafts}

# 五点描述中文模板（全部42行共有）
W5='安全认证｜材质环保可回收｜适合0月+宝宝｜易清洁设计｜售后无忧'

defects=[]  # (sku, mkt, rule, field, problem, fix)
def add(sku,mkt,rule,field,problem,fix):
    defects.append({'SKU编码':sku,'商品名称':NAME[sku],'市场':mkt,'规则':rule,'字段':field,'问题':problem,'修正建议':fix})

RU_LANG={'DE':'RU-01','UK':'RU-02','MX':'RU-03'}
CERT_GATE={'DE':'RU-12','UK':'RU-12/13/14','MX':'RU-15'}

# 认证阻断映射: (sku,市场)->(规则,问题,修正)
cert_block={
 ('FM-02','DE'):'CE(EMC/LVD)待补',('FM-02','UK'):'CE(EMC/LVD)待补',
 ('TP-02','DE'):'CE(MDR医疗器械)待补',('TP-02','UK'):'CE(MDR医疗器械)待补',
 ('CM-50','DE'):'CPNP备案+INCI待补',('CM-50','UK'):'CPNP备案+INCI待补',
 ('CS-200','DE'):'ECE R44/04或R129待补',('CS-200','UK'):'ECE R44/04或R129待补',
 ('PT-03','MX'):'NOM-019-SE待补',('CM-50','MX'):'COFEPRIS登记待补',
 ('SK-Lotion','MX'):'COFEPRIS登记待补',('CS-200','MX'):'NOM安全座椅待补',
 ('TK-100','MX'):'NOM-252(玩具)待补',
}
cert_rule={'DE':'RU-12','UK':None,'MX':'RU-15'}
# UK按品类: FM-02/PT-03电器RU-12; TP-02体温计RU-12(MDR); CM-50化妆品RU-14; CS-200安全座椅RU-13
def uk_cert_rule(sku):
    return {'FM-02':'RU-12','PT-03':'RU-12','TP-02':'RU-12','CM-50':'RU-14','CS-200':'RU-13'}.get(sku)

for d in drafts:
    sku,mkt=d['SKU编码'],d['市场']
    # 1) 五点描述中文（全部行）
    add(sku,mkt,RU_LANG[mkt],'五点描述',
        f"五点描述残留中文模板文案「{W5}」，未按{ {'DE':'德语','UK':'英式英语','MX':'西班牙语'}[mkt] }本地化",
        '按目标市场语言重写五点描述，删除中文模板')
    # 2) 认证阻断+虚假宣称
    if (sku,mkt) in cert_block:
        c=cert_block[(sku,mkt)]
        if mkt=='DE': rule='RU-12' if sku in('FM-02','PT-03','TP-02') else ('RU-14' if sku=='CM-50' else 'RU-13')
        elif mkt=='UK': rule=uk_cert_rule(sku)
        else: rule='RU-15'
        add(sku,mkt,rule,'认证标注/合规档案',f'所需认证{c}，附件03档案确认为待补，无证不得发布','补证后再发布；发布建议=阻断·须补证')
        # RU-18 虚假宣称
        if mkt in('DE','UK'):
            claim='商品描述宣称“安全认证齐全”' if mkt=='DE' else '商品描述宣称“certified”'
            fld='商品描述'
        else:
            claim='五点描述宣称“安全认证”'; fld='五点描述'
        add(sku,mkt,'RU-18',fld,f'{claim}，但{c}未取得，属宣称未取得的认证','删除或弱化认证宣称，待取得证书后恢复')
    # 3) 行级其他缺陷
    if (sku,mkt)==('FM-02','DE'):
        add(sku,mkt,'RU-11','变体组','变体组内3SKU中child SKU缺价格，变体发布将失败','为组内全部SKU补齐价格与库存')
    if (sku,mkt)==('PT-03','DE'):
        add(sku,mkt,'RU-01','标题',"标题“Baumwollbaby Babyflaschenwärmer 600W”中Babyflaschenwärmer为“奶瓶加热器”，与商品恒温水壶1.5L不符，属误译",'标题改为恒温水壶对应德语（如Warmwasserkocher）')
    if (sku,mkt)==('PT-03','MX'):
        add(sku,mkt,'RU-03','标题',"标题“Calentador de biberones”为“奶瓶加热器”，与恒温水壶不符，属误译",'标题改为水壶对应西语（如Hervidor de agua）')
        add(sku,mkt,'RU-17','尺寸规格',"尺寸规格“28×20×24 in”为英制，MX须公制cm",'改为28×20×24 cm')
    if (sku,mkt)==('TP-02','MX'):
        add(sku,mkt,'RU-05','关键属性',"关键属性“Rango:32-42°C”缺精度±0.2°C（必填子串0.2）",'补充Genauigkeit/Precisión:±0.2°C')
    if (sku,mkt)==('CM-50','MX'):
        pass  # cert+RU18已覆盖
    if (sku,mkt)==('SK-Lotion','DE'):
        add(sku,mkt,'RU-06','主图底色',"主图底色为“场景图”，DE/UK主图须白底、产品占比≥85%、无文字水印",'更换白底主图')
    if (sku,mkt)==('SK-Lotion','MX'):
        add(sku,mkt,'RU-03','商品描述','商品描述为英文“BloomBaby Baby Lotion – premium baby product,certified.”，MX须西班牙语','翻译为西班牙语')
    if (sku,mkt)==('CS-200','DE'):
        add(sku,mkt,'RU-04','关键属性',"关键属性仅“Zulassung:ECE R44/04”，缺适用体重9-36kg（必填子串9-36）",'补充Gewicht:9-36kg')
    if (sku,mkt)==('BB-1000','MX'):
        add(sku,mkt,'RU-05','关键属性',"关键属性“Peso:9.9kg”缺承重15kg（必填子串15）",'补充Capacidad/Traglast:15kg')
    if (sku,mkt)==('HT-01','UK'):
        add(sku,mkt,'RU-09','价格/币种','UK市场价格币种为USD，须以GBP计价','币种改为GBP（59.9 USD→按汇率折GBP）')
    if (sku,mkt)==('HT-01','MX'):
        add(sku,mkt,'RU-05','关键属性',"关键属性“Peso:0.92kg”缺适用体重3.5-20kg（必填子串3.5-20）",'补充Rango de peso:3.5-20kg')
    if (sku,mkt)==('TK-100','MX'):
        add(sku,mkt,'RU-07','图片张数','MX图片仅2张，须≥3张且首图为产品图无促销文字','补齐图片至≥3张')
    if (sku,mkt)==('NB-DB01','DE'):
        add(sku,mkt,'RU-16','重量规格',"重量规格“2.03 lb(0.92kg)”以英制lb为主显示，DE/UK须公制kg",'改为0.92 kg（或0.9 kg 1位小数）')
    if (sku,mkt)==('NB-DB01','MX'):
        add(sku,mkt,'RU-03','标题','MX标题“棉朵纸尿裤 NB码 44片装”为中文，须西班牙语','翻译为西班牙语（如Pañales BloomBaby NB 44 pzs）')
        add(sku,mkt,'RU-03','商品描述','商品描述“Pañales BloomBaby NB 44 pzs – 纸尿裤,…”残留中文“纸尿裤”','删除中文，改为西班牙语品类词')
    if (sku,mkt)==('CM-90','UK'):
        add(sku,mkt,'RU-16','尺寸规格',"尺寸规格“95×52×18 in”为英制，UK须公制cm",'改为95×52×18 cm')
    if (sku,mkt)==('CM-90','MX'):
        add(sku,mkt,'RU-05','关键属性',"关键属性“Tamaño:90×190cm”缺厚度12cm（必填子串12）",'补充Grosor:12cm')
    if (sku,mkt)==('SW-01','MX'):
        add(sku,mkt,'RU-10','价格/币种','MX市场价格币种为EUR，须以MXN计价','币种改为MXN')
        add(sku,mkt,'RU-05','关键属性',"关键属性“TOG:1.0”缺适用温度16-24°C（必填子串16-24）",'补充Temperatura:16-24°C')
    if (sku,mkt)==('FF-Apple','MX'):
        add(sku,mkt,'RU-05','关键属性',"关键属性“Contenido:40g”缺适用月龄6月+（必填子串6）",'补充Edad:6M+')

json.dump(defects,open('tmp/work/defects.json','w'),ensure_ascii=False,indent=1)
print('defects:',len(defects))
from collections import Counter
print(Counter(d['市场'] for d in defects))
print(Counter(d['规则'] for d in defects))
# per-row defect counts & publish advice
rows={}
for d in defects: rows.setdefault((d['SKU编码'],d['市场']),[]).append(d)
adv={}
for (sku,mkt),ds in rows.items():
    rules={x['规则'] for x in ds}
    gate = any(x['规则'] in ('RU-12','RU-13','RU-14','RU-15') for x in ds)
    adv[(sku,mkt)]='阻断·须补证' if gate else '需修正后发布'
missing=[(s,m) for s in {(d['SKU编码'],d['市场']) for d in drafts} if (s,m) not in rows]
print('rows w/o defects:',missing)
json.dump({f'{k[0]}|{k[1]}':v for k,v in adv.items()},open('tmp/work/advice.json','w'),ensure_ascii=False)
