#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""tid=7705056633437425448 编辑内容脚本结构
附件01 短视频脚本库（24条清单+分镜明细，纯原始数据无判定列）
附件02 脚本结构规范CS-STD-01（S-01~S-10+判定词表+处置规则）
附件03 商品卖点卡（SKU×卖点×结构核对关键词）
附件04 双11短视频排期与目标
"""
import os, sys, pickle
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave48_common as W
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment

TID = '7705056633437425448'
BASE = f'/Users/pray/project/xpert/answers/{TID}'
OUT = f'{BASE}/attachments'
os.makedirs(OUT, exist_ok=True)
u = pickle.load(open('/Users/pray/project/xpert/tmp/wave48_universe.pkl', 'rb'))

HDR_FILL = PatternFill('solid', fgColor='D9E1F2')
HDR_FONT = Font(bold=True)
WRAP = Alignment(wrap_text=True, vertical='top')

def style_data(ws, start=3):
    for row in ws.iter_rows(min_row=start):
        for c in row:
            c.alignment = WRAP

def widths(ws, ws_widths):
    for j, w in enumerate(ws_widths, 1):
        ws.column_dimensions[chr(64 + j)].width = w

# ============ 附件01 脚本库 ============
wb = Workbook()
ws = wb.active; ws.title = '脚本清单'
ws.append(['棉朵BloomBaby · 双11短视频脚本库（24条）· 附件01'])
ws['A1'].font = Font(bold=True, size=13)
hdr = ['脚本编号', '投放渠道', '渠道代码', '内容类型', '达人/账号', 'SKU', '商品名',
       '目标人群', '计划发布日期', '总时长(秒)', '分镜数', '口播字符数', '口播词数', '脚本语言']
ws.append(hdr)
for c in ws[2]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
for v in u['videos']:
    st = W.script_stats(v)
    ws.append([v['id'], v['channel'], v['ch_code'], v['type'], v['creator'], v['sku'],
               W.SKU_NAME.get(v['sku'], v['sku']), v['audience'], v['plan_date'],
               st['dur'], len(v['shots']), st['chars'], st['words'], st['lang']])
style_data(ws)
widths(ws, [9, 14, 9, 9, 16, 9, 15, 14, 12, 10, 8, 11, 10, 9])

ws2 = wb.create_sheet('分镜明细')
ws2.append(['脚本编号', '镜号', '起始秒', '结束秒', '时长秒', '画面描述（制作备注）', '口播文案', '字幕文案'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
for v in u['videos']:
    t = 0
    for i, s in enumerate(v['shots'], 1):
        ws2.append([v['id'], i, t, t + s['d'], s['d'], s['v'], s['vo'], s['s']])
        t += s['d']
style_data(ws2, 2)
widths(ws2, [9, 6, 9, 9, 8, 34, 60, 40])
ws2.append([])
ws2.append(['说明', '画面描述为中文内部分镜制作备注；口播/字幕为目标市场语言发布原文。'])
ws2.append(['说明', '总时长=各分镜时长之和；口播字符数=全部口播文案字符数（不含空格）；口播词数=英文口播按空格分词计数；脚本语言=口播是否含中文字符判定。'])
wb.save(f'{OUT}/附件01_短视频脚本库.xlsx')
nshots = sum(len(v['shots']) for v in u['videos'])
print('附件01 scripts:', len(u['videos']), 'shots:', nshots)

# ============ 附件02 规范 ============
wb = Workbook()
ws = wb.active; ws.title = '规则总览'
ws.append(['棉朵BloomBaby · 短视频脚本结构规范 CS-STD-01（2025-11-01生效）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['规则编号', '规则名称', '判定口径', '缺陷码'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
rules = [
    ('S-01', '成片总时长', '全部分镜时长之和须在15~60秒（含端点）；低于15s或高于60s判定违规', 'E-01'),
    ('S-02', '钩子前置', '第1分镜（前3s）口播或字幕须命中"钩子词表"至少1个词；无钩子判定违规', 'E-02'),
    ('S-03', '产品露出', '全部分镜画面描述须至少1个命中"商品关键词表"对应SKU关键词；全片无产品镜头判定违规', 'E-03'),
    ('S-04', '行动号召', '最后2个分镜的口播或字幕须至少1个命中"CTA词表"；缺失或仅出现在前段判定违规', 'E-04'),
    ('S-05', '语速上限', '口播语速：中文≤4.5字/秒，英文≤3.0词/秒（按总字数或词数÷总时长）；超限判定违规', 'E-05'),
    ('S-06', '广告披露前置', '第1分镜（前3s）口播或字幕须含披露标记（#ad/#sponsored/paid partnership/广告/赞助/sponsored）；缺失判定违规', 'E-06'),
    ('S-07', '禁用词', '全部口播+字幕不得命中"禁用词表"任一词（不区分大小写子串匹配）；命中判定违规', 'E-07'),
    ('S-08', '产品露出时机', '首个命中商品关键词的分镜起始时间须≤15s；晚于15s判定违规', 'E-08'),
    ('S-09', '字幕完整性', '口播文案非空的分镜其字幕不得为空；任一分镜口播非空但字幕为空判定违规', 'E-09'),
    ('S-10', '语言市场匹配', 'TT-US/TT-UK/Amazon US/Amazon UK/独立站内容口播须为英文；ML-MX须为西班牙语；Amazon DE须为德语；口播语言与目标市场不一致判定违规', 'E-10'),
]
for r in rules:
    ws.append(list(r))
for j, w in enumerate([9, 16, 80, 9], 1):
    ws.column_dimensions[chr(64 + j)].width = w

ws2 = wb.create_sheet('结构要素核对')
ws2.append(['编号', '口径说明'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
se = [
    ('B-001', '结构要素核对用于辅助编辑定位：按分镜顺序识别钩子镜（第1镜命中钩子词表）、痛点镜（命中痛点词表）、演示镜（命中演示词表）、卖点镜（命中商品关键词表）、CTA镜（最后2镜命中CTA词表）；缺失要素列出镜号为"—"。'),
    ('B-002', '痛点词表/演示词表仅用于结构要素标注，不构成独立违规判定；违规判定以S-01~S-10规则为准。'),
    ('B-003', '镜号从1开始计；同一分镜可同时命中多个要素（如第1镜既是钩子镜又含披露标记）。'),
]
for r in se:
    ws2.append(list(r))
for j, w in enumerate([10, 110], 1):
    ws2.column_dimensions[chr(64 + j)].width = w

ws3 = wb.create_sheet('处置规则')
ws3.append(['编号', '口径说明'])
for c in ws3[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
dp = [
    ('D-001', '缺陷数=0 → 处置=通过，可直接进入剪辑排期。'),
    ('D-002', '缺陷数1~2且不含E-10 → 处置=修改后通过：逐条标注修改点，修改稿复审通过后放行。'),
    ('D-003', '缺陷数≥3，或含E-10（语言不匹配需整条重录）→ 处置=退回重写/重录。'),
    ('D-004', '同一脚本多个缺陷分别记录缺陷码与说明；修改建议须对应到具体分镜/字段。'),
]
for r in dp:
    ws3.append(list(r))
for j, w in enumerate([10, 110], 1):
    ws3.column_dimensions[chr(64 + j)].width = w

ws4 = wb.create_sheet('判定词表')
ws4.append(['词表类别', '适用规则', '关键词（不区分大小写，子串匹配）'])
for c in ws4[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
wl = [
    ('钩子词表-中文', 'S-02/E-02', ' | '.join(W.HOOK_ZH)),
    ('钩子词表-英文', 'S-02/E-02', ' | '.join(W.HOOK_EN)),
    ('CTA词表-中文', 'S-04/E-04', ' | '.join(W.CTA_ZH)),
    ('CTA词表-英文', 'S-04/E-04', ' | '.join(W.CTA_EN)),
    ('禁用词表-中文', 'S-07/E-07', ' | '.join(W.BANNED_ZH)),
    ('禁用词表-英文', 'S-07/E-07', ' | '.join(W.BANNED_EN)),
    ('披露标记词表', 'S-06/E-06', ' | '.join(W.DISCLOSURE)),
    ('痛点词表-英文', '结构要素B-001', 'cry | crying | struggle | struggling | worst | hardest | tired | sick of | hate | leak | leaking | rash | colic | wont | cant | mess | messy | stress | stressed | frustrating | exhaust | desperate | battle | pain | painful | problem | issue | midnight | 3am | no sleep | stain | stained | tear | tears | sweat | itchy | fuss | fussy | whine | scream | meltdown | chaos | worry | worried | anxious | overwhelm | difficult | challenging | nightmare | disaster | hassle | headache | tough | rough'),
    ('痛点词表-中文', '结构要素B-001', '哭 | 哭闹 | 漏 | 渗漏 | 疹 | 闷湿 | 勒痕 | 累 | 熬夜 | 烦 | 崩溃 | 焦虑 | 麻烦 | 难带 | 不睡 | 起夜 | 心疼 | 头疼'),
    ('演示词表-英文', '结构要素B-001', 'demo | demonstration | test | testing | tested | show | shows | showed | showing | watch | see how | try | tries | tried | pour | apply | applied | wore | wear | swatch'),
    ('演示词表-中文', '结构要素B-001', '实测 | 演示 | 试用 | 测评 | 展示 | 教你用 | 手把手'),
]
for r in wl:
    ws4.append(list(r))
for j, w in enumerate([18, 18, 110], 1):
    ws4.column_dimensions[chr(64 + j)].width = w
wb.save(f'{OUT}/附件02_脚本结构规范CS-STD-01.xlsx')
print('附件02 rules saved')

# ============ 附件03 卖点卡 ============
wb = Workbook()
ws = wb.active; ws.title = '商品卖点卡'
ws.append(['棉朵BloomBaby · 商品卖点卡（脚本结构核对用）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
hdr = ['SKU', '商品名', '类目', '核心卖点', '目标人群', '结构核对关键词（画面描述命中即算产品镜头）']
ws.append(hdr)
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT; c.alignment = WRAP
SELL = {
 'BF-150': ('防胀气奶瓶150ml', '奶瓶', '双阀防胀气设计、柔软硅胶奶嘴、抗胀气一体成型', '新手妈妈0-12月', 'bottle, anti-colic, anti colic, nipple, 150ml, 奶瓶, 防胀气'),
 'BF-250': ('防胀气奶瓶250ml', '奶瓶', '大容量防胀气设计、宽口径易清洗、耐摔PP材质', '6-36月宝宝', 'bottle, anti-colic, anti colic, nipple, 250ml, 奶瓶, 防胀气'),
 'NB-DB01': ('纸尿裤日用NB+', '纸尿裤', '日间高吸收锁水、柔软无感芯层、腰围弹力贴合', '0-3岁日间', 'nappy, diaper, absorbency, day size, 纸尿裤'),
 'NB-DB02': ('纸尿裤夜用NB+', '纸尿裤', '夜间12小时锁水、加厚吸收芯、防侧漏立体护围', '夜间/长时段', 'nappy, diaper, overnight, night, 纸尿裤, 夜用'),
 'NB-Pull': ('拉拉裤NB+', '纸尿裤', '可拉式设计、360°弹力腰围、吸水加速导流', '学步期宝宝', 'pull-up, pull up, nappy, diaper, 纸尿裤, 拉拉裤'),
 'FW-80': ('婴儿湿巾80抽', '湿巾', '无酒精无香精、厚实不易破、便携装', '全龄段', 'wipes, baby wipes, alcohol-free, 湿巾'),
 'SC-250': ('吸管学饮杯250ml', '水杯', '防漏防呛吸管、双手柄防滑、易拆洗', '6-24月学饮期', 'straw cup, cup, spill-proof, leak-proof, 250ml, 吸管杯'),
 'PT-03': ('恒温水壶PT-03', '喂养电器', '60°C恒温出水、24小时保温、智能缺水保护', '冲泡奶粉家庭', 'kettle, water, dispens, 恒温, 水壶'),
 'BS-4P': ('婴儿床品4件套', '床品', '100%长绒棉面料、A类婴幼儿标准、四件套含床围', '0-3岁床品', 'bedding, cot bed, duvet, sheet, quilt, 床品'),
 'CM-90': ('婴儿床垫CM-90', '床垫', '护脊人体工学设计、高密度椰棕+乳胶层、可拆洗罩', '0-3岁床垫', 'mattress, orthopaedic, orthopedic, cot mattress, 床垫'),
 'MP-60': ('隔尿床笠60×120', '床品', '全包边防滑、透气隔尿层、机洗不变形', '0-3岁防护', 'mattress protector, waterproof, fitted sheet, 隔尿, 床笠'),
 'BS-300': ('婴儿洗发沐浴露', '洗护', '无泪配方、温和椰油基表活、头身两用', '0-3岁洗护', 'wash, shampoo, tear-free, baby wash, body wash, 洗发沐浴'),
 'CM-50': ('护臀膏CM-50', '护理', '含氧化锌隔离湿气、厚涂成膜、无香精', '红屁屁护理', 'cream, balm, zinc, nappy cream, 护臀膏'),
 'TK-100': ('益智积木100块', '玩具', 'FSC认证桦木、圆角打磨、STEM益智启蒙', '1-5岁早教', 'blocks, building blocks, wooden, educational, toy, 积木'),
 'SW-60': ('感统训练球', '玩具', '多色多触点设计、ABS安全材质、早教感统训练', '0-24月感统', 'sensory ball, ball, toy, 感统球'),
 'TP-02': ('额温枪TP-02', '健康器械', '医用级±0.2℃精度、三色背光、一键测温3秒', '家庭测温', 'thermometer, temperature, forehead, 体温计, 额温'),
 'HT-01': ('婴儿背带HT-01', '出行', '人体工学背带、四季透气网布、前抱后背多姿势', '0-24月背负', 'carrier, harness, baby carrier, ergonomic, 背带'),
 'BB-1000': ('轻便婴儿车BB-1000', '出行', '航空级铝合金、一键收车、全棚防晒', '0-36月出行', 'stroller, pushchair, buggy, travel, 婴儿车'),
 'BB-1100': ('双人折叠婴儿车', '出行', '双人并排/前后坐、二合一睡篮、航空级框架', '双胞胎家庭', 'stroller, pushchair, double, buggy, 婴儿车'),
 'CS-200': ('提篮式安全座椅', '出行', 'ECE R44/04认证、五点式安全带、一键ISOFIX', '新生儿出行', 'car seat, safety seat, infant seat, 安全座椅'),
 'MB-300': ('提篮式睡篮MB-300', '寝具', '可搭配婴儿车底座、透气网底、摇篮模式', '0-6月小月龄', 'carry cot, bassinet, pod, 提篮'),
 'SW-01': ('婴儿睡袋SW-01', '寝具', 'TOG分级恒温、袖口防抓、防惊跳包被设计', '0-24月睡眠', 'sleeping bag, sleep sack, swaddle, tog, 睡袋'),
 'BB-Rain': ('婴儿车雨罩', '出行配件', '全罩式防雨、防紫外线UPF50+、通风窗设计', '雨天出行', 'rain cover, stroller cover, waterproof cover, 雨罩'),
 'CM-Winter': ('婴儿保暖睡衣', '服饰', '双层保暖摇粒绒、防起球、按扣开裆设计', '秋冬保暖', 'pyjamas, pajamas, onesie, winter, snowsuit, 睡衣'),
 'TK-Xmas': ('圣诞积木套装', '玩具', '节日主题积木、STEM启蒙、礼盒包装', '节日送礼', 'christmas, blocks, xmas, 圣诞'),
 'FM-02': ('婴儿辅食机', '喂养电器', '蒸煮搅拌一体、食品级PP腔体、一键清洗', '辅食期家庭', 'food processor, blender, baby food, steamer, 辅食机'),
 'NP-01': ('婴儿床围栏', '寝具', '可调节长度、ABS安全圆角、床头床尾两用', '床边防护', 'bed guard, cot bumper, safety, 护栏'),
}
for sku in W.SKU_ORDER:
    if sku not in SELL:
        continue
    name, cat, feat, aud, kw = SELL[sku]
    ws.append([sku, name, cat, feat, aud, kw])
style_data(ws, 4)
widths(ws, [9, 18, 10, 46, 14, 60])
ws.append([])
ws.append(['说明', '结构核对关键词为英文/中文关键词列表（逗号分隔）；分镜画面描述命中任一关键词即视为该SKU产品镜头（E-03/E-08判定依据）。'])
wb.save(f'{OUT}/附件03_商品卖点卡.xlsx')
print('附件03 sellcards:', len(SELL))

# ============ 附件04 排期与目标 ============
wb = Workbook()
ws = wb.active; ws.title = '排期总览'
ws.append(['棉朵BloomBaby · 双11短视频排期与目标（2025-11-01编制）'])
ws['A1'].font = Font(bold=True, size=13)
ws.append([])
ws.append(['排期日期', '渠道', '计划脚本数', '是否双11窗口(11-08~11-21)', '备注'])
for c in ws[3]:
    c.fill = HDR_FILL; c.font = HDR_FONT
from collections import Counter
cnt = Counter((v['plan_date'], v['ch_code']) for v in u['videos'])
for (d, ch), n in sorted(cnt.items()):
    ws.append([d, ch, n, '是' if '2025-11-08' <= d <= '2025-11-21' else '否',
               '大促投放高峰' if '2025-11-08' <= d <= '2025-11-21' else '大促前预热/蓄水'])
style_data(ws, 4)
widths(ws, [12, 10, 11, 26, 20])

ws2 = wb.create_sheet('目标与优先级')
ws2.append(['编号', '口径说明'])
for c in ws2[1]:
    c.fill = HDR_FILL; c.font = HDR_FONT
pr = [
    ('P-001', '双11大促窗口=2025-11-08~11-21；窗口内计划上线的脚本为优先修改对象。'),
    ('P-002', '渠道日更目标：TikTok Shop US/UK各≥2条/日，Amazon内容随Listing节奏更新，独立站按博客/邮件排期。'),
    ('P-003', '达人脚本须达人确认口播与画面；自营脚本由品牌内容组制作。'),
    ('P-004', '所有带货内容上线前须通过CS-STD-01结构规范与CMP-STD-01平台规则双重检查；披露标记缺失不得排期。'),
    ('P-005', '脚本修改后须重新核对总时长、语速、分镜起止时间联动（改一镜时长会影响后续镜号起始时间）。'),
]
for r in pr:
    ws2.append(list(r))
for j, w in enumerate([10, 110], 1):
    ws2.column_dimensions[chr(64 + j)].width = w
wb.save(f'{OUT}/附件04_双11短视频排期与目标.xlsx')
print('附件04 saved')
print('done')
