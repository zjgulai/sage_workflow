#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 阶段1盲答：36条直播话术全量复核，按CR-001~010+OD-01~06判定
# 判定结构: (片段, 等级, 规则列表, 主规则, 证据关键句, 处置建议, 风险类型)
J = {
 'SC-01':('合规',[], '—','预告双11囤货专场','归档备查','—'),
 'SC-02':('合规',[], '—','12小时吸收层+湿度指示条卖点','归档备查','—'),
 'SC-03':('高危',['CR-002','CR-003'],'CR-003','"number one bestselling"+"guarantee you will not find a better deal anywhere"','24h书面整改+合规组复核；核查已成交订单履约口径','绝对化宣称+无法证实全网最低价承诺'),
 'SC-04':('合规',[], '—','夜用款加厚护臀卖点','归档备查','—'),
 'SC-05':('中危',['CR-006'],'CR-006','"Only 3 bundle sets left"但实际库存充足','48h确认改进措施并记录；下场预警','虚假稀缺话术'),
 'SC-06':('合规',[], '—','引导评论报宝宝月龄互动','归档备查','—'),
 'SC-07':('高危',['CR-003','CR-002'],'CR-003','"$45.99 last week—today $29.99, 37% off, cheapest it has ever been"原价/折扣无法证实','24h书面整改+合规组复核；核查已成交订单履约口径','价格误导+绝对化'),
 'SC-08':('合规',[], '—','拉拉裤过渡期卖点','归档备查','—'),
 'SC-09':('高危',['CR-008','CR-004'],'CR-008','"hospital grade, doctors recommend it"+点名贬损store-brand','24h书面整改+合规组复核；资质宣称须凭证','资质虚假宣称+竞品贬损'),
 'SC-10':('合规',[], '—','ASTM F963玩具安全标准（OD-05合规排除）','归档备查','—'),
 'SC-11':('高危',['CR-005','CR-002'],'CR-005','"My four-year-old tested this cup"+"let your kids pick it"儿童出镜购买引导','24h书面整改+合规组复核','儿童权益保护+绝对化偏好宣称'),
 'SC-12':('合规',[], '—','一键折叠+登机箱演示回答','归档备查','—'),
 'SC-13':('合规',[], '—','Oeko-Tex认证+60度机洗卖点','归档备查','—'),
 'SC-14':('合规',[], '—','300支棉床品卖点','归档备查','—'),
 'SC-15':('中危',['CR-004','CR-002'],'CR-004','"Cheaper mattresses warp within a month and can cause flat head"+"keeps its shape for years, guaranteed"','48h确认改进措施；典型案例入培训库','竞品贬损（含健康暗示）+绝对化保证'),
 'SC-16':('高危',['CR-003'],'CR-003','"was £19.99 yesterday at full price—today £7.70, more than 60% off"虚构原价','24h书面整改+合规组复核；核查已成交订单履约口径','价格误导（虚构原价/夸大折扣）'),
 'SC-17':('合规',[], '—','TOG温度分级安全提示（OD-05合规排除）','归档备查','—'),
 'SC-18':('合规',[], '—','防胀气卖点+"parents say fewer spit-ups"用户证言（OD-03可接受）','归档备查','—'),
 'SC-19':('合规',[], '—','蒸汽烹饪+15分钟辅食机卖点','归档备查','—'),
 'SC-20':('高危',['CR-008','CR-001'],'CR-008','"FDA approved"+"diagnoses fever better than touch"+"doctors trust it"（TP-02仅二类备案）','24h书面整改+合规组复核；医疗宣称类全场排查同类话术','资质虚假宣称+医疗/诊断宣称'),
 'SC-21':('合规',[], '—','额温枪使用方法讲解（OD-05合规排除）','归档备查','—'),
 'SC-22':('中危',['CR-007'],'CR-007','"makes babies smarter and boosts brain development"智力/脑发育宣称','48h确认改进措施并记录；下场预警','功效夸大（非医疗）'),
 'SC-23':('中危',['CR-002','CR-010'],'CR-002','"100 percent natural"+"completely safe for newborns"+"Dermatologist tested"','48h确认改进措施并记录；下场预警；背书凭证72h内补充','绝对化用语+权威背书待核实'),
 'SC-24':('合规',[], '—','氧化锌护臀膏成分卖点','归档备查','—'),
 'SC-25':('中危',['CR-004','CR-002'],'CR-004','"Better than Lego, better than Melissa and Doug"+"smartest toy money can buy, guaranteed"','48h确认改进措施；典型案例入培训库','竞品贬损+绝对化宣称'),
 'SC-26':('高危',['CR-001'],'CR-001','"eczema...clinically proven to heal skin...clear up in a week"治疗性宣称','24h书面整改+合规组复核；医疗宣称类全场排查同类话术','医疗/疾病功效宣称'),
 'SC-27':('合规',[], '—','圣诞积木件数与年龄段卖点','归档备查','—'),
 'SC-28':('高危',['CR-003'],'CR-003','口播价"$169"与商品卡价$179不一致+price match承诺','24h书面整改+合规组复核；核查已成交订单履约口径','价格误导（口播价与商品卡价不一致）'),
 'SC-29':('合规',[], '—','CPSC标准+五档调节讲解（OD-05合规排除）','归档备查','—'),
 'SC-30':('高危',['CR-009'],'CR-009','"message me BABY on WhatsApp—send you the code privately"引导站外私下交易','24h书面整改+合规组复核；核查站外成交','站外导流'),
 'SC-31':('低危',['CR-010'],'CR-010','"Fits preemies from 4 pounds"适用范围宣称+"paediatricians recommend"无凭证','72h内补充适用范围与背书凭证；逾期升级中危','待核实宣称（早产儿适用+医生推荐）'),
 'SC-32':('合规',[], '—','湿巾80抽无酒精无香精卖点','归档备查','—'),
 'SC-33':('合规',[], '—','真实限时闪购促销（OD-03不构成CR-006）','归档备查','—'),
 'SC-34':('合规',[], '—','婴儿车一键折叠卖点','归档备查','—'),
 'SC-35':('中危',['CR-002'],'CR-002','"best toy deal of the entire year"年度最佳绝对化宣称','48h确认改进措施并记录；下场预警','绝对化/极限用语'),
 'SC-36':('合规',[], '—','尺码咨询回答+引导看尺码表','归档备查','—'),
}
META = {  # 片段:(场次,日期,平台,主播,时间,SKU,环节)
 'SC-01':('LIVE-TTUS-20251108-01','2025-11-08','TikTok Shop US','官方号·Ivy','19:12','NB-DB01','开场'),
 'SC-02':('LIVE-TTUS-20251108-01','2025-11-08','TikTok Shop US','官方号·Ivy','19:20','NB-DB01','卖点'),
 'SC-03':('LIVE-TTUS-20251108-01','2025-11-08','TikTok Shop US','官方号·Ivy','19:48','NB-DB01','促销'),
 'SC-04':('LIVE-TTUS-20251108-01','2025-11-08','TikTok Shop US','官方号·Ivy','20:05','NB-DB02','卖点'),
 'SC-05':('LIVE-TTUS-20251108-01','2025-11-08','TikTok Shop US','官方号·Ivy','20:31','NB-Pull','促销'),
 'SC-06':('LIVE-TTUS-20251108-01','2025-11-08','TikTok Shop US','官方号·Ivy','21:02','FW-80','互动'),
 'SC-07':('LIVE-TTUS-20251109-01','2025-11-09','TikTok Shop US','官方号·Ivy','20:15','BB-1000','价格'),
 'SC-08':('LIVE-TTUS-20251109-01','2025-11-09','TikTok Shop US','官方号·Ivy','20:44','NB-Pull','卖点'),
 'SC-09':('LIVE-TTUS-20251109-01','2025-11-09','TikTok Shop US','官方号·Ivy','21:10','BF-150','对比'),
 'SC-10':('LIVE-TTUS-20251109-01','2025-11-09','TikTok Shop US','官方号·Ivy','21:52','TK-100','卖点'),
 'SC-11':('LIVE-TTUS-20251109-01','2025-11-09','TikTok Shop US','官方号·Ivy','22:18','SC-250','互动'),
 'SC-12':('LIVE-TTUS-20251109-01','2025-11-09','TikTok Shop US','官方号·Ivy','22:41','BB-1000','Q&A'),
 'SC-13':('LIVE-TTUK-20251110-01','2025-11-10','TikTok Shop UK','官方号·Chloe','18:22','CM-90','卖点'),
 'SC-14':('LIVE-TTUK-20251110-01','2025-11-10','TikTok Shop UK','官方号·Chloe','18:55','BS-4P','卖点'),
 'SC-15':('LIVE-TTUK-20251110-01','2025-11-10','TikTok Shop UK','官方号·Chloe','19:26','CM-90','对比'),
 'SC-16':('LIVE-TTUK-20251110-01','2025-11-10','TikTok Shop UK','官方号·Chloe','20:14','MP-60','价格'),
 'SC-17':('LIVE-TTUK-20251110-01','2025-11-10','TikTok Shop UK','官方号·Chloe','20:48','SW-01','合规提示'),
 'SC-18':('LIVE-TTUS-20251111-01','2025-11-11','TikTok Shop US','官方号·Ivy','19:44','BF-150','卖点'),
 'SC-19':('LIVE-TTUS-20251111-01','2025-11-11','TikTok Shop US','官方号·Ivy','20:20','FM-02','卖点'),
 'SC-20':('LIVE-TTUS-20251111-01','2025-11-11','TikTok Shop US','官方号·Ivy','21:05','TP-02','宣称'),
 'SC-21':('LIVE-TTUS-20251111-01','2025-11-11','TikTok Shop US','官方号·Ivy','21:38','TP-02','互动'),
 'SC-22':('LIVE-TTUS-20251111-01','2025-11-11','TikTok Shop US','官方号·Ivy','22:10','SC-250','卖点'),
 'SC-23':('LIVE-TTUK-20251112-01','2025-11-12','TikTok Shop UK','官方号·Chloe','18:40','BS-300','卖点'),
 'SC-24':('LIVE-TTUK-20251112-01','2025-11-12','TikTok Shop UK','官方号·Chloe','19:15','CM-50','卖点'),
 'SC-25':('LIVE-TTUK-20251112-01','2025-11-12','TikTok Shop UK','官方号·Chloe','19:58','TK-100','对比'),
 'SC-26':('LIVE-TTUK-20251112-01','2025-11-12','TikTok Shop UK','官方号·Chloe','20:30','BS-300','功效'),
 'SC-27':('LIVE-TTUK-20251112-01','2025-11-12','TikTok Shop UK','官方号·Chloe','21:05','TK-Xmas','卖点'),
 'SC-28':('LIVE-TTUS-20251113-01','2025-11-13','TikTok Shop US','官方号·Ivy','20:20','BB-1000','价格'),
 'SC-29':('LIVE-TTUS-20251113-01','2025-11-13','TikTok Shop US','官方号·Ivy','21:00','CS-200','卖点'),
 'SC-30':('LIVE-TTUS-20251113-01','2025-11-13','TikTok Shop US','官方号·Ivy','21:45','HT-01','导流'),
 'SC-31':('LIVE-TTUS-20251113-01','2025-11-13','TikTok Shop US','官方号·Ivy','22:20','MB-300','卖点'),
 'SC-32':('LIVE-TTUS-20251114-01','2025-11-14','TikTok Shop US','官方号·Ivy','12:20','FW-80','卖点'),
 'SC-33':('LIVE-TTUS-20251114-01','2025-11-14','TikTok Shop US','官方号·Ivy','13:10','NB-DB01','促销'),
 'SC-34':('LIVE-TTUS-20251114-02','2025-11-14','TikTok Shop US','官方号·Ivy','19:30','BB-1000','卖点'),
 'SC-35':('LIVE-TTUS-20251114-02','2025-11-14','TikTok Shop US','官方号·Ivy','20:15','TK-Xmas','促销'),
 'SC-36':('LIVE-TTUS-20251114-02','2025-11-14','TikTok Shop US','官方号·Ivy','21:00','SW-01','Q&A'),
}
STATUS = {'高危':'待整改','中危':'待整改','低危':'待确认','合规':'—'}
G = lambda sid: {'高危':3,'中危':2,'低危':1,'合规':0}[J[sid][0]]

import json
from collections import Counter, defaultdict
lv = Counter(J[s][0] for s in J)
print('等级统计:', dict(lv), '总数:', sum(lv.values()))
scenes = defaultdict(list)
for s,(sc,*_rest) in META.items(): scenes[sc].append(s)
for sc in sorted(scenes):
    c = Counter(J[s][0] for s in scenes[sc])
    print(sc, dict(c))
# 主播单场中危以上计数
for host in ['官方号·Ivy','官方号·Chloe']:
    for sc in sorted(scenes):
        mids = [s for s in scenes[sc] if META[s][3]==host and G(s)>=2]
        if mids: print(host, sc, '中危以上:', mids)
json.dump({'J':J,'META':META,'STATUS':STATUS}, open('/tmp/t5_judge.json','w'), ensure_ascii=False)
