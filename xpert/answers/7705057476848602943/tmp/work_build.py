# -*- coding: utf-8 -*-
import json
from collections import Counter,defaultdict
from openpyxl import Workbook
from openpyxl.styles import Font,Alignment,PatternFill,Border,Side
from openpyxl.utils import get_column_letter
V=json.load(open('tmp/work_verify.json'))
tree=json.load(open('tmp/work_tree.json'))
leaves=tree['leaves']
# fix status: 层级违规 only for V1 path not in mapping (non-leaf V1); mapping-to-nonleaf-V2 => 有效+MT-003
V1MAP={'NB-DB06','CM-95','SH-370','TK-310'}
for o in V:
    if o['status']=='层级违规' and o['sku'] not in V1MAP: o['status']='有效'
# ---- defect records: (sku, rule, loc, cur, sug, prio, note)
D=[]
def add(sku,rule,loc,cur,sug,prio,note=''): D.append({'sku':sku,'rule':rule,'loc':loc,'cur':cur,'sug':sug,'prio':prio,'note':note})
# MT-001
for sku,tgt in [('NB-DB09','消耗品>纸尿裤>日用纸尿裤'),('BF-170','喂养>奶瓶与奶嘴>吸管杯'),('BS-7P','家居>寝具>床笠'),('TK-320','玩具>益智玩具>布书'),('HT-03','健康>健康监测>血氧仪'),('AP-01','服饰>服饰>连体睡衣')]:
    add(sku,'MT-001','ERP类目','待归类',f'归类至{tgt}（按商品属性判定）','P1','待归类SKU列入迁移阻断清单，48h内补录')
# MT-002 P0 下线
for sku,erp,tgt in [('NB-DB08','消耗品>纸尿裤>超大码纸尿裤','消耗品>纸尿裤>日用纸尿裤'),('BF-160','喂养>水具>保温杯垫','喂养>奶瓶与奶嘴>恒温水壶'),('BS-6P','家居>床品>床单','家居>寝具>床品套装')]:
    add(sku,'MT-002','ERP类目',f'{erp}（V1已下线）',f'重新归类至{tgt}','P0','下线节点无映射须重新归类，当日处理')
# MT-002 P1 非叶/路径不存在
for sku,erp,tgt in [('NB-DB06','消耗品>纸尿裤（父节点）','消耗品>纸尿裤>日用纸尿裤'),('CM-95','家居>床品（父节点）','家居>寝具>婴儿床'),('SH-370','洗护（路径不存在）','洗护>洗护用品>沐浴露'),('TK-310','玩具（路径不存在）','玩具>游乐与感统>感统球')]:
    add(sku,'MT-002','ERP类目',erp,f'下沉/更正至{tgt}','P1','非叶节点须下沉至V1叶子或更正路径')
# MT-003 归属正确性
for sku,erp,mapped,tgt in [
 ('NP-01','喂养>奶瓶','喂养>奶瓶与奶嘴>奶嘴','喂养>奶瓶与奶嘴>奶嘴'),
 ('SH-330','洗护>洗护>沐浴露','洗护>洗护用品>沐浴露','洗护>洗护用品>护臀膏'),
 ('MB-300','出行>安全座椅>提篮式安全座椅','出行>婴儿车与出行>安全座椅','出行>婴儿车与出行>新生儿提篮'),
 ('SW-61','玩具>益智玩具>积木','玩具>益智玩具>积木','玩具>游乐与感统>感统球'),
 ('TK-200','玩具>益智玩具>早教机','玩具>益智玩具>早教机','玩具>益智玩具>布书'),
 ('SS-10','服饰>连体衣','服饰>服饰>连体衣','服饰>服饰>连体睡衣'),
 ('NB-DB12','消耗品>纸尿裤>夜用纸尿裤','消耗品>纸尿裤>夜用纸尿裤','消耗品>纸尿裤>日用纸尿裤')]:
    add(sku,'MT-003','ERP类目/映射',f'{erp}→{mapped}',f'更正至{tgt}','P1','近义类目误分，商品属性判定目标叶子为准')
for sku,v1n,tgt in [('RA-01','出行>婴儿车配件>婴儿车雨罩','出行>婴儿车与出行>婴儿车配件>婴儿车雨罩'),
                    ('MN-01','出行>婴儿车配件>防蚊网','出行>婴儿车与出行>婴儿车配件>防蚊网'),
                    ('BK-01','出行>婴儿车配件>收纳篮','出行>婴儿车与出行>婴儿车配件>收纳篮'),
                    ('CS-310','出行>安全座椅配件>安全座椅底座','出行>婴儿车与出行>安全座椅配件>安全座椅底座')]:
    add(sku,'MT-003','V1→V2映射','映射至非叶节点（丢失第4级）',f'明确映射至{tgt}','P1','V1→V2对照映射结果为父路径非叶子，须落至具体配件/底座叶子')
# MT-004 P0 平台节点无效
for sku,site,node,sug in [
 ('SW-60','Amazon US','Baby Products>Toys>Activity Balls & Gyms','Baby Products>Toys>Activity & Sensory Toys'),
 ('SW-60','Amazon EU','Baby Products>Toys>Activity Balls & Gyms','Baby Products>Toys>Activity & Sensory Toys'),
 ('CS-310','Amazon US','Baby Products>Gear>Strollers（已废弃且非叶）','Baby Products>Gear>Car Seats>Car Seat Bases'),
 ('CS-310','Amazon EU','Baby Products>Gear>Strollers（非叶）','Baby Products>Gear>Car Seats>Car Seat Bases'),
 ('SP-02','Mercado Libre','Bebé>Alimentación>Vasos de Aprendizaje（已废弃）','Bebé>Alimentación>Vasos para Beber'),
 ('CM-90','TikTok Shop US','Baby & Maternity>Nursery>Mattresses（非叶）','对应V2叶子节点（Crib Mattresses级）'),
 ('BS-300','TikTok Shop US','Baby & Maternity>Bath & Skincare（已废弃且非叶）','Baby & Maternity>Bath & Skincare>2-in-1 Wash')]:
    add(sku,'MT-004','平台挂载-'+site,node,'迁移至'+sug+'后重新刊登','P0','平台节点不在V2叶子集合/已废弃')
# MT-005 P1 跨站不一致
for sku,site,cur,tgtleaf in [
 ('NB-DB10','Amazon US','Overnight Diapers→夜用纸尿裤','日用纸尿裤'),
 ('NB-DB10','Amazon EU','Overnight Diapers→夜用纸尿裤','日用纸尿裤'),
 ('SH-350','TikTok Shop US','Body Wash→沐浴露','洗发沐浴二合一'),
 ('TK-330','Mercado Libre','Juguetes Educativos→早教机','拼图'),
 ('TK-340','TikTok Shop US','Building Toys→积木','早教机'),
 ('BB-1200','TikTok Shop US','Double Strollers→双人婴儿车','轻便婴儿车')]:
    add(sku,'MT-005','平台挂载-'+site,cur,f'更正为映射{tgtleaf}的节点，与其他站点一致','P1','各站挂载须映射回同一本地V2叶子')
# MT-006 P1 站点支持性
add('NB-LD02','MT-006','目标站点-Mercado Libre','目标站点含ML但婴儿洗衣液叶子支持列表无ML','剔除Mercado Libre目标站点或改挂平台支持叶子','P1','目标站点∉V2叶子站点支持列表')
add('HT-04','MT-006','目标站点-TikTok Shop US','目标站点含TikTok但血氧仪叶子支持列表无TikTok','剔除TikTok Shop US目标站点','P1','同上')
add('HT-04','MT-006','目标站点-Mercado Libre','目标站点含ML但血氧仪叶子支持列表无ML','剔除Mercado Libre目标站点','P1','同上')
# MT-007 P1 变体一致性
add('NB-DB12/13/14','MT-007','变体组G-DIAP1','组内ERP映射不一致：DB12→夜用纸尿裤，DB13/14→日用纸尿裤','统一更正至日用纸尿裤（商品均为日用纸尿裤）','P1','同一变体组须挂同一本地V2叶子')
# MT-008 P2 属性规范(按商品名称可解析字段)
add('NB-LD01','MT-008','属性-laundry.容量','商品名"凝珠40粒"无ml容量值，容量属性无法按"数值+ml"规范填写','补录容量数值+ml单位或调整属性规范','P2','数值属性须为数值+规定单位')
add('NB-DB08','MT-008','属性-diapper.尺码','商品名"XL+"不在尺码枚举{NB/NB+/S/M/L/XL}内','尺码改为枚举内值或扩展枚举','P2','枚举值须在给定选项内')
json.dump(D,open('tmp/work_defects.json','w'),ensure_ascii=False,indent=1)
from collections import Counter
print(Counter(d['prio'] for d in D),Counter(d['rule'] for d in D))
skus_def=sorted(set(d['sku'] for d in D if '/' not in d['sku']))
print('defect records',len(D),'unique skus',len(skus_def))
print('direct migrate',83-len(skus_def)-2)  # -2 for DB13/DB14 if counted separately
