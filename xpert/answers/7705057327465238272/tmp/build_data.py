#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057327465238272 · 客户咨询处理工作流/识别客户咨询意图（B3）
场景：棉朵BloomBaby 海外客服中心，双11预热期（基准日2025-11-02）。
客服质检组需对一批跨渠道买家咨询做意图预分类：8类意图体系+复合意图优先级，
输出《咨询意图识别结果表》。

产出：attachments 3份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 标签由咨询池构造时写入（真值），规则附件给出判定口径。
"""
import json, os, re, sys, random
import openpyxl
from collections import Counter, defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp', 'wave35'))
import wave35_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ORDERS, POOL = W.load_world(300)

# ============ 抽取批次：96条，按意图分层 ==========
TARGET = {'C1':18,'C2':15,'C3':13,'C4':14,'C5':11,'C6':10,'C7':8,'C8':7}
bypool = defaultdict(list)
for p in POOL: bypool[p['intent']].append(p)
batch = []
for intent, k in TARGET.items():
    take = bypool[intent][:k]
    assert len(take) == k, (intent, len(take), k)
    batch.extend(take)
batch.sort(key=lambda p: p['inq_no'])
N = len(batch)
print('batch size:', N)

# ============ 原文提及订单号抽取（仅展示用，不参与意图判定） ============
OID_RES = [
 re.compile(r'\b\d{3}-\d{7}-\d{7}\b'),
 re.compile(r'\bBB-(?:US|EU)-\d{5}\b', re.I),
 re.compile(r'\b577[78]\d{15}\b'),
 re.compile(r'\b2000\d{10}\b'),
]
def extract_oid(text):
    for pat in OID_RES:
        m = pat.search(text)
        if m: return m.group(0)
    return ''

# ============ 意图体系（与附件02一致） ============
INTENT_META = {
 'C1': ('物流与配送','已下单订单的物流问题：运输进度查询、延误、丢件、派送异常、签收确认'),
 'C2': ('退换货与退款','退货/换货/退款申请、退货流程咨询、退款进度与金额异议'),
 'C3': ('商品质量与安全','商品破损/错发/质量缺陷、安全隐患、召回相关投诉'),
 'C4': ('商品信息咨询','售前商品咨询：尺码/材质/适用年龄/用法/兼容性/保修'),
 'C5': ('价格与促销','价格异议、优惠券/折扣码、促销活动、满减套装、比价'),
 'C6': ('订单与支付','订单修改/取消/地址变更、支付失败/重复扣款、发票与税费'),
 'C7': ('账号与隐私','账户登录/注册/密码、个人数据与隐私（GDPR等）、账号删除'),
 'C8': ('其他与无法识别','售前配送范围咨询、好评/闲聊、催办无实质内容、无法判读'),
}
PRI = ['C3','C2','C1','C6','C4','C5','C7','C8']

def golden_label(p):
    """返回 (主意图, 次意图, 复核)"""
    pri = p['intent']; sec = p['intent2'] or ''
    review = '是' if pri == 'C8' else '否'
    return pri, sec, review

# ============ 附件01 咨询记录批次 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '咨询记录批次'
hdr = ['咨询单号','接收时间','渠道','国家/站点','语言','客户标识(邮箱/昵称)','涉及SKU','原文提及订单号','咨询原文']
data = []
for p in batch:
    data.append([p['inq_no'], p['dt'], p['ch'], W.CHANNELS[p['ch']]['country'], p['lang'],
                 '', p['sku'] or '', extract_oid(p['text']), p['text']])
W.style_sheet(ws, hdr, data, [16,17,10,9,7,24,10,22,95],
 '棉朵BloomBaby · 附件01 咨询记录批次（双11预热期，2025-10-25~11-02接收，共%d条）' % N,
 notes=['口径说明：①本批为客服质检组抽样的跨渠道买家咨询，需按附件02意图体系完成预分类；②"涉及SKU"为商品中心按文本识别的SKU编码，可为空；③"原文提及订单号"为文本中订单号样式token，未必存在；④语言字段：EN=英语、ES=西班牙语（ML-MX站）、DE=德语（少量AMZ-DE/SF-EU）；⑤客户标识列留空表示该渠道消息未带可用标识，不影响意图判定。'])
wb.save(os.path.join(ATT, '附件01_咨询记录批次.xlsx'))

# ============ 附件02 意图分类标准 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '意图分类标准'
hdr = ['规则编号','意图编码','意图名称','定义','典型特征/判定线索','优先级']
rows = []
CODE_ORDER = ['C1','C2','C3','C4','C5','C6','C7','C8']
for i, code in enumerate(CODE_ORDER, 1):
    name, df = INTENT_META[code]
    rank = PRI.index(code) + 1
    rows.append([f'IT-{i:02d}', code, name, df, '见判定示例表', f'P{rank}（{"最高" if rank==1 else "次之" if rank==2 else ""}）'])
W.style_sheet(ws, hdr, rows, [10,10,16,60,16,14],
 '棉朵BloomBaby · 附件02 客服咨询意图分类标准（8类，IT-01~08，2025-11-01版）',
 notes=['口径说明：①每条咨询判定一个主意图；②含两个及以上诉求时按IT-09优先级取最高者为主意图，次高者填次意图；③优先级依据：安全质量>退款退换>履约物流>交易支付>商品信息>营销价格>账户隐私>其他，涉及安全与资金的诉求优先分流。'])
ws2 = wb.create_sheet('判定示例')
hdr2 = ['规则编号','场景','判定','说明']
rows2 = [
 ['IT-01','"Where is my order? Tracking hasn\'t updated"','C1 物流与配送','已下单订单的运输进度/延误/丢件'],
 ['IT-02','"I want to return the stroller, how do I start a return?"','C2 退换货与退款','退货/退款申请与流程咨询'],
 ['IT-03','"The bottle arrived broken, seams split"','C3 商品质量与安全','破损/质量缺陷属质量投诉，即使提及订单号'],
 ['IT-04','"What size diapers for a 6-month-old? Is it true to size?"','C4 商品信息咨询','售前尺码/材质/用法咨询'],
 ['IT-05','"Do you have a discount code or any promotions?"','C5 价格与促销','优惠券/促销/比价咨询'],
 ['IT-06','"Payment declined but I see a pending charge"','C6 订单与支付','支付异常属交易问题'],
 ['IT-07','"Can\'t log in, reset email never arrives"','C7 账号与隐私','账户访问问题'],
 ['IT-08','"Thank you! My baby loves it" / "??" / "Do you ship to Canada?"','C8 其他','好评闲聊、无法判读、售前配送范围咨询（未下单）归其他'],
 ['IT-09','复合意图优先级','C3>C2>C1>C6>C4>C5>C7>C8','主意图=文本中优先级最高的意图；次意图=次高者（可空）'],
 ['IT-10','次意图标注','文本含≥2个独立诉求时必填次意图','次意图按同一优先级表取第二顺位'],
 ['IT-11','复核规则','主意图=C8的记录复核标记=是','其他/无法识别必须人工确认；其余=否'],
 ['IT-12','交付要求','输出《咨询意图识别结果表》：逐条主意图/次意图/复核标记/判定依据+分布统计','所有标签可由文本与规则复核'],
]
W.style_sheet(ws2, hdr2, rows2, [10,44,34,52],
 '棉朵BloomBaby · 附件02 意图判定示例与边界案例（IT-09~12补充规则）',
 notes=['口径说明：①IT-01~08为八类意图定义，IT-09为复合意图优先级，IT-10次意图标注，IT-11复核规则，IT-12交付要求；②边界：售前配送范围咨询(C8)与已下单物流问题(C1)以是否已下单为界；质量投诉(C3)优先于物流(C1)即使同句出现；退款诉求(C2)优先于商品咨询(C4)。'])
wb.save(os.path.join(ATT, '附件02_意图分类标准.xlsx'))

# ============ 附件03 标注口径与一致性要求 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '标注口径'
hdr = ['项目','口径','说明']
rows = [
 ['标注对象','附件01全部%d条咨询'%N,'不重不漏，每条恰好一个主意图'],
 ['主意图字段','意图编码C1~C8','按附件02 IT-01~08定义判定'],
 ['次意图字段','意图编码或空','仅当原文含≥2个独立诉求时填写，按IT-09取第二顺位；单一诉求留空'],
 ['复核标记','是/否','主意图=C8→是；其余→否（IT-11）'],
 ['判定依据','规则编号+文本证据','须引用IT编号并摘录关键短语，便于质检复核'],
 ['一致性要求','同一文本模式判定一致','同模板/同诉求结构的记录意图判定必须一致，不得随机漂移'],
 ['语言处理','EN/ES/DE均按语义判定','西语ML-MX与德语少量记录与英语同标准，不得因语言降级为C8'],
 ['噪声说明','一线标签缺失不影响判定','本批无一线预标注，以原文为准；订单号/物流单号等数字串不构成意图证据'],
]
W.style_sheet(ws, hdr, rows, [16,40,80],
 '棉朵BloomBaby · 附件03 意图标注口径与一致性要求（2025-11-01版）',
 notes=['口径说明：①次意图仅在复合诉求时填写，禁止为凑数虚构次意图；②C8不是"不重要"而是"需人工判读"，复核标记=是；③判定依据须可复核：质检专员凭规则编号+原文即可重判。'])
wb.save(os.path.join(ATT, '附件03_标注口径与一致性要求.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '意图标注明细'
hdr = ['咨询单号','渠道','语言','咨询原文摘要','主意图','次意图','复核标记','判定依据']
BASIS = {
 'C1':'IT-01 物流进度/延误/丢件诉求',
 'C2':'IT-02 退换货/退款诉求',
 'C3':'IT-03 质量缺陷/安全投诉',
 'C4':'IT-04 售前商品信息咨询',
 'C5':'IT-05 价格/促销咨询',
 'C6':'IT-06 订单变更/支付问题',
 'C7':'IT-07 账户/隐私问题',
 'C8':'IT-08 好评闲聊/无法判读/售前配送范围',
}
data = []
for p in batch:
    pri, sec, rev = golden_label(p)
    summ = p['text'] if len(p['text']) <= 60 else p['text'][:57] + '…'
    basis = BASIS[pri]
    if sec: basis += f'；IT-09/IT-10 复合意图次诉求={INTENT_META[sec][0]}'
    data.append([p['inq_no'], p['ch'], p['lang'], summ, INTENT_META[pri][0]+'('+pri+')', INTENT_META[sec][0]+'('+sec+')' if sec else '', rev, basis])
W.style_sheet(ws, hdr, data, [16,10,7,62,20,20,9,52],
 '棉朵BloomBaby · 咨询意图识别结果表（基准日2025-11-02）· 意图标注明细',
 notes=['口径说明：①主意图/次意图按附件02 IT-01~12判定；②复核标记=是的记录（C8类）须人工确认；③判定依据列引用规则编号与文本证据。'],
 warn_rows={i+1 for i,p in enumerate(batch) if golden_label(p)[0]=='C8'}, warn_col=7)

ws2 = wb.create_sheet('意图分布统计')
ic = Counter(golden_label(p)[0] for p in batch)
sec_n = sum(1 for p in batch if p['intent2'])
rev_n = sum(1 for p in batch if golden_label(p)[2]=='是')
lang_c = Counter(p['lang'] for p in batch)
hdr2 = ['统计项','分组','数量','占比(%)','说明']
data2 = []
for code in PRI:
    data2.append(['主意图分布', INTENT_META[code][0]+'('+code+')', str(ic[code]), '%.1f'%(ic[code]/N*100), '分母=%d条'%N])
data2.append(['复合意图','含次意图记录', str(sec_n), '%.1f'%(sec_n/N*100), '按IT-10标注次意图'])
data2.append(['复核标记','C8类需人工复核', str(rev_n), '%.1f'%(rev_n/N*100), 'IT-11规则'])
data2.append(['语言分布','EN', str(lang_c['EN']), '%.1f'%(lang_c['EN']/N*100), ''])
data2.append(['语言分布','ES', str(lang_c['ES']), '%.1f'%(lang_c['ES']/N*100), 'ML-MX站'])
data2.append(['语言分布','DE', str(lang_c['DE']), '%.1f'%(lang_c['DE']/N*100), 'AMZ-DE/SF-EU少量'])
# 渠道×意图 top
ch_int = Counter((p['ch'], golden_label(p)[0]) for p in batch)
top = ch_int.most_common(8)
data2.append(['渠道×意图TOP8','—', '；'.join(f'{c}/{i}:{n}' for (c,i),n in top), '—', '明细见附表'])
W.style_sheet(ws2, hdr2, data2, [16,26,10,10,40],
 '棉朵BloomBaby · 意图分布统计（基准日2025-11-02）',
 notes=['口径说明：①占比分母=本批%d条咨询；②复合意图=原文含≥2个独立诉求按IT-09/IT-10标注次意图的记录；③C8类按IT-11全部转人工复核。' % N])

ws3 = wb.create_sheet('渠道×意图交叉')
hdr3 = ['渠道','C1物流','C2退换','C3质量','C4商品','C5价格','C6订单','C7账号','C8其他','合计']
data3 = []
for ch in sorted({p['ch'] for p in batch}):
    row = [ch] + [str(sum(1 for p in batch if p['ch']==ch and golden_label(p)[0]==c)) for c in PRI] + [str(sum(1 for p in batch if p['ch']==ch))]
    data3.append(row)
W.style_sheet(ws3, hdr3, data3, [10,8,8,8,8,8,8,8,8,8],
 '棉朵BloomBaby · 渠道×意图交叉分布',
 notes=['口径说明：①行=渠道、列=主意图编码；②合计=该渠道咨询数；③用于识别渠道意图结构差异（如ML-MX西语站点C1占比）。'])
wb.save(os.path.join(DEL, '咨询意图识别结果表.xlsx'))

# ============ derived.json ============
labels = [golden_label(p) for p in batch]
json.dump(dict(
    n=N,
    intent_counts=dict(Counter(l[0] for l in labels)),
    secondary_count=sum(1 for l in labels if l[1]),
    review_count=sum(1 for l in labels if l[2]=='是'),
    lang_counts=dict(Counter(p['lang'] for p in batch)),
    ch_counts=dict(Counter(p['ch'] for p in batch)),
    ch_intent={f'{p["ch"]}|{l[0]}': sum(1 for q,ll in zip(batch,labels) if q['ch']==p['ch'] and ll[0]==l[0]) for p,l in zip(batch,labels)},
    detail=[dict(inq=p['inq_no'], ch=p['ch'], lang=p['lang'], intent=l[0], intent2=l[1], review=l[2],
                 text=p['text'][:80], oid=extract_oid(p['text'])) for p,l in zip(batch,labels)],
), open(os.path.join(TMP,'derived.json'),'w'), ensure_ascii=False, indent=1)
print('OK:', len(os.listdir(ATT)),'att /', len(os.listdir(DEL)),'del')
