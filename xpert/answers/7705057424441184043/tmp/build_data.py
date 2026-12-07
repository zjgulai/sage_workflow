#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057424441184043 · 客户咨询处理工作流/识别客户咨询意图（B3·分诊场景）
场景：棉朵BloomBaby 海外客服中心，双11首日（基准日2025-11-03）。
客服值班主管需对一批未标注的跨渠道买家咨询做"意图识别+优先级分诊+队列路由"，
输出《咨询分诊路由表》。与任务2（质检预分类）不同：本任务输入无意图标签，
输出含优先级P0~P3、职能组、值守语言组、SLA时限与复核标记。

产出：attachments 3份xlsx + deliverables 1份xlsx + tmp/derived.json
真值意图来自咨询池构造字段；分诊结果由 TR 规则确定性导出。
"""
import json, os, re, sys
import openpyxl
from collections import Counter, defaultdict
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', '..', 'tmp', 'wave35'))
import wave35_common as W

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ORDERS, POOL = W.load_world(300)

# ============ 批次：75条 = 强制覆盖15 + 池内补足57 + 合成边界3 ============
FORCED_INQ = ['INQ-2025-10020','INQ-2025-10123','INQ-2025-10158','INQ-2025-10171',
              'INQ-2025-10258','INQ-2025-10294','INQ-2025-10034','INQ-2025-10047',
              'INQ-2025-10238','INQ-2025-10067','INQ-2025-10069','INQ-2025-10195',
              'INQ-2025-10185','INQ-2025-10212','INQ-2025-10003']
POOL_BY_NO = {p['inq_no']: p for p in POOL}
# 最终每意图目标（含合成）
TARGET_INT = {'C1':11,'C2':12,'C3':12,'C4':10,'C5':9,'C6':9,'C7':7,'C8':5}
SYN = [
 dict(inq_no='INQ-2025-10411', dt='2025-11-03', ch='AMZ-DE', lang='EN', intent='C6', intent2=None,
      sku=None, order_idx=-1, order_no='', order_status='', order_ch='',
      text="You charged me twice for the same order AND I've already filed a chargeback with my bank. This needs legal review immediately."),
 dict(inq_no='INQ-2025-10412', dt='2025-11-03', ch='ML-MX', lang='ES', intent='C3', intent2=None,
      sku='BF-250', order_idx=-1, order_no='', order_status='', order_ch='',
      text="El producto es un peligro para mi bebé, la válvula se soltó y casi se atraganta. Es una emergencia, necesito ayuda ya."),
 dict(inq_no='INQ-2025-10413', dt='2025-11-03', ch='TT-UK', lang='EN', intent='C5', intent2=None,
      sku=None, order_idx=-1, order_no='', order_status='', order_ch='',
      text="Your Instagram ad promised 20% off but I only see 15%. That's false advertising and I'm reporting you to Trading Standards."),
]
batch = [POOL_BY_NO[i] for i in FORCED_INQ] + SYN
have = Counter(p['intent'] for p in batch)
byi = defaultdict(list)
for p in POOL:
    if p['inq_no'] not in FORCED_INQ: byi[p['intent']].append(p)
for intent, target in TARGET_INT.items():
    need = target - have[intent]
    cand = sorted(byi[intent], key=lambda p: p['inq_no'])
    pri = [p for p in cand if p['intent2'] or p['order_idx'] >= 0]
    rest = [p for p in cand if p not in pri]
    seq = pri + rest
    step = max(1, len(seq) // max(1, need))
    picked, seen, i = [], set(), 0
    while len(picked) < need and i < len(seq) * 8:
        p = seq[(i * step) % len(seq)]
        if p['inq_no'] not in seen:
            seen.add(p['inq_no']); picked.append(p)
        i += 1
    assert len(picked) == need, (intent, need, len(picked), len(seq))
    batch.extend(picked)
batch.sort(key=lambda p: p['inq_no'])
N = len(batch)
print('batch size:', N)

# ============ 分诊规则（附件02，与 deliverable/golden 一致） ============
INTENT_META = {
 'C1': ('物流与配送','已下单订单的物流问题：进度/延误/丢件/派送异常'),
 'C2': ('退换货与退款','退货/换货/退款申请、流程、进度与金额异议'),
 'C3': ('商品质量与安全','破损/错发/质量缺陷/安全隐患/召回投诉'),
 'C4': ('商品信息咨询','售前尺码/材质/适用年龄/用法/兼容/保修'),
 'C5': ('价格与促销','价格异议/优惠券/促销/比价/套装'),
 'C6': ('订单与支付','订单修改取消/地址变更/支付失败/重复扣款/发票税费'),
 'C7': ('账号与隐私','登录注册/密码/个人数据隐私(GDPR)/账号删除'),
 'C8': ('其他与无法识别','好评闲聊/催办无实质/售前配送范围/无法判读'),
}
PRI_ORDER = ['C3','C2','C1','C6','C4','C5','C7','C8']  # 复合意图主意图优先级
SAFE_KW  = ['safety','safe for','hazard','recall','choking','suffocation','injur','danger','pinched','entrap',
            'strangulat','gefahr','sicherheit','seguridad','peligro','lesión','lesion','estrangulamiento','verschluckt','atraganta','peligro']
LEGAL_KW = ['lawyer','legal action','better business bureau','bbb','ftc','a-to-z','chargeback','small claims',
            'abogado','denuncia','anwalt','klage','trading standards','legal review','queja formal','formale beschwerde']
PAY_KW   = ['charged twice','double charge','payment failed','payment declined','duplicate charge',
            'cobro duplicado','cargo doble','pago rechazado','doppelt','zahlung fehlgeschlagen']
PRIV_KW  = ['delete my account','gdpr','personal data','delete my data','right to be forgotten',
            'eliminar mis datos','datos personales','datenschutz','löschung']
ANGRY_KW = ['unacceptable','disappointed','frustrat','unbelievable','angry','outraged','horrible','awful',
            'terrible','inaceptable','frustrad','wütend','enttäuscht','unverschämt','false advertising','reporting you']

def kw_hit(text, kws):
    tl = text.lower()
    return any(k in tl for k in kws)

QUEUE = {'C1':'物流履约组','C2':'退换货组','C3':'质量安全组','C4':'售前商品组','C5':'售前商品组',
         'C6':'交易支付组','C7':'账户隐私组','C8':'人工复核组'}
LANG_GRP = {'EN':'英语支持组','ES':'西语支持组','DE':'德语支持组'}
BASE_SLA = {'P0':1,'P1':4,'P2':24,'P3':48}   # 自然小时

# DOCUMENTED口径切换(第三轮)：尾部礼节性致谢语"Thanks anyway, really appreciate the help!"
# 不构成独立诉求→不记次意图。仅尾部为致谢语、无第二独立诉求的4条记录 intent2 置空；
# 10260/10267 的次意图为真实第二问句（"¿Hacen envíos internacionales?"/"Do you ship internationally?"→C8），保留。
THANKS_ONLY = {'INQ-2025-10115','INQ-2025-10180','INQ-2025-10225','INQ-2025-10290'}

def triage(p):
    """返回 (主意图, 次意图, 优先级, sla_hours, 复核, 依据列表)"""
    pri_intent = p['intent']
    sec = '' if p['inq_no'] in THANKS_ONLY else (p.get('intent2') or '')
    t = p['text']; basis = []
    # TR-01 意图：池内真值即判定结果（模型须独立判定）
    basis.append('TR-01')
    # TR-02 优先级
    if (pri_intent == 'C3' and kw_hit(t, SAFE_KW)) or kw_hit(t, LEGAL_KW):
        prio = 'P0'; basis.append('TR-02a')
    elif pri_intent in ('C2','C6','C7'):
        prio = 'P1'; basis.append('TR-02b')
    elif pri_intent == 'C8':
        prio = 'P3'; basis.append('TR-02d')
    else:  # C1/C3非安全/C4/C5
        prio = 'P2'; basis.append('TR-02c')
        if kw_hit(t, ANGRY_KW):
            prio = 'P1'; basis.append('TR-02e')
    # TR-03 SLA：ML-MX 渠道减半（下限1h）
    sla = BASE_SLA[prio]
    if p['ch'] == 'ML-MX':
        sla = max(1, sla // 2); basis.append('TR-03b')
    else:
        basis.append('TR-03a')
    # TR-05 队列 / TR-04 语言组 / TR-06 复核
    queue = QUEUE[pri_intent]; lgrp = LANG_GRP[p['lang']]
    review = '是' if pri_intent == 'C8' else '否'
    basis += ['TR-04','TR-05','TR-06']
    return pri_intent, sec, prio, sla, review, queue, lgrp, basis

# ============ 附件01 待分诊咨询批次（无意图标签） ============
OID_RES = [re.compile(r'\b\d{3}-\d{7}-\d{7}\b'), re.compile(r'\bBB-(?:US|EU)-\d{5}\b', re.I),
           re.compile(r'\b577[78]\d{15}\b'), re.compile(r'\b2000\d{10}\b')]
def extract_oid(text):
    for pat in OID_RES:
        m = pat.search(text)
        if m: return m.group(0)
    return ''

wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待分诊批次'
hdr = ['咨询单号','接收时间','渠道','国家/站点','语言','咨询原文','涉及SKU','原文提及订单号']
data = []
for p in batch:
    data.append([p['inq_no'], p['dt'], p['ch'], W.CHANNELS[p['ch']]['country'], p['lang'],
                 p['text'], p.get('sku') or '', extract_oid(p['text'])])
W.style_sheet(ws, hdr, data, [16,11,10,10,7,95,10,22],
 '棉朵BloomBaby · 附件01 待分诊咨询批次（双11首日实时队列，2025-10-25~11-03接收，共%d条）' % N,
 notes=['口径说明：①本批为客服值班系统实时进入的未标注咨询，需按附件02完成"意图识别+优先级分诊+队列路由"；②"涉及SKU"为商品中心按文本识别结果，可空；③"原文提及订单号"为文本中订单号样式token，未必存在；④语言：EN/ES/DE，分诊时语言仅影响值守语言组，不影响意图与优先级判定。'])
wb.save(os.path.join(ATT, '附件01_待分诊咨询批次.xlsx'))

# ============ 附件02 意图与分诊规则 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '意图速查'
hdr = ['意图编码','意图名称','定义要点','复合优先级']
rows = [[c, INTENT_META[c][0], INTENT_META[c][1], f'P{PRI_ORDER.index(c)+1}'] for c in ['C1','C2','C3','C4','C5','C6','C7','C8']]
W.style_sheet(ws, hdr, rows, [10,16,60,12],
 '棉朵BloomBaby · 附件02 客服咨询意图速查（8类，2025-11-01版）',
 notes=['口径说明：①每条咨询判定一个主意图；②含≥2个独立诉求时按复合优先级C3>C2>C1>C6>C4>C5>C7>C8取最高者为主意图，次高者记次意图（仅记录，不改变路由）；③售前配送范围咨询归C8，已下单物流问题归C1，以是否已下单为界。'])
ws2 = wb.create_sheet('优先级矩阵')
hdr2 = ['规则编号','优先级','判定条件','SLA首次响应','说明']
rows2 = [
 ['TR-02a','P0 紧急','主意图=C3且含安全关键词（safety/hazard/recall/choking/injury/danger/pinched/gefahr/seguridad/peligro/verschluckt/atraganta等）或任意意图含法律威胁关键词（lawyer/legal action/BBB/FTC/A-to-Z/chargeback/small claims/trading standards/legal review/denuncia/anwalt/klage等）','1小时','值班主管即时知会；安全与法律风险最高'],
 ['TR-02b','P1 高','主意图=C2退换货退款/C6订单支付/C7账号隐私（未命中P0）','4小时','资金/账户类诉求优先响应'],
 ['TR-02c','P2 普通','主意图=C1物流/C3一般质量（非安全）/C4商品信息/C5价格促销，且无TR-02e升级','24小时','常规咨询按标准时效'],
 ['TR-02d','P3 低','主意图=C8其他/无法识别','48小时','进人工复核队列，不自动发送'],
 ['TR-02e','P2→P1升级','P2类记录原文含严重负面情绪关键词（unacceptable/disappointed/frustrated/unbelievable/angry/inaceptable/frustrad/wütend/enttäuscht/false advertising/reporting you等）','4小时','负面情绪升级一级，P0/P1/P3不受影响'],
]
W.style_sheet(ws2, hdr2, rows2, [10,14,100,12,40],
 '棉朵BloomBaby · 附件02 优先级判定矩阵（TR-02，2025-11-01版）',
 notes=['口径说明：①按TR-02a→b→c/d顺序判定，命中即止；②TR-02e在TR-02c基础上把P2升为P1；③优先级只影响响应时效，不改变意图判定。'])
ws3 = wb.create_sheet('SLA与队列')
hdr3 = ['项目','规则','口径']
rows3 = [
 ['TR-03 SLA时限','P0=1h、P1=4h、P2=24h、P3=48h（自然小时，自接收时间起算）','附件01接收时间为日期粒度，时限按小时计'],
 ['TR-03b 渠道减半','Mercado Libre MX站（ML-MX）所有记录首次响应时限减半，下限1小时（P0→1h、P1→2h、P2→12h、P3→24h）','平台客服响应考核口径'],
 ['TR-04 值守语言组','EN→英语支持组、ES→西语支持组、DE→德语支持组','仅决定值守组，不影响优先级与SLA'],
 ['TR-05 职能组','C1→物流履约组、C2→退换货组、C3→质量安全组、C4/C5→售前商品组、C6→交易支付组、C7→账户隐私组、C8→人工复核组','路由目标队列'],
 ['TR-06 复核标记','主意图=C8→复核=是，其余=否','P0不走复核，走值班即时知会'],
 ['TR-07 边界','售前配送范围咨询→C8；已下单物流→C1；质量投诉即使提及订单号→C3；复合诉求按主意图路由、次意图仅记录','与意图速查口径一致'],
]
W.style_sheet(ws3, hdr3, rows3, [16,110,50],
 '棉朵BloomBaby · 附件02 SLA/队列/复核规则（TR-03~07，2025-11-01版）',
 notes=['口径说明：①SLA时限为首次响应时限，非解决时限；②ML-MX减半规则在TR-03b，其余渠道按TR-03标准；③一条咨询路由=职能组+值守语言组+SLA+复核标记四要素。'])
wb.save(os.path.join(ATT, '附件02_意图与分诊规则.xlsx'))

# ============ 附件03 标注口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '标注口径'
hdr = ['项目','口径','说明']
rows = [
 ['标注对象','附件01全部%d条咨询'%N,'不重不漏，每条恰好一个主意图'],
 ['主意图字段','意图编码C1~C8','按附件02意图速查判定；复合诉求按优先级取主意图'],
 ['次意图字段','意图编码或空','仅原文含≥2个独立诉求时填写第二顺位；单一诉求留空'],
 ['优先级字段','P0/P1/P2/P3','按附件02 TR-02a~e判定，TR-02e可将P2升P1'],
 ['SLA字段','小时数','按TR-03标准时限，ML-MX按TR-03b减半（下限1h）'],
 ['复核标记','是/否','主意图=C8→是（TR-06）；P0走值班知会不算复核'],
 ['判定依据','规则编号','须标注TR编号与关键词证据，便于值班复核'],
 ['一致性要求','同文本模式判定一致','同句式/同诉求结构记录意图与优先级必须一致，不得随机漂移'],
 ['语言处理','EN/ES/DE同标准判定','语言仅影响值守语言组（TR-04），不降级意图'],
 ['噪声说明','订单号/单号等数字串不构成意图证据','客户身份与渠道不直接决定意图，但ML-MX影响SLA'],
]
W.style_sheet(ws, hdr, rows, [16,44,84],
 '棉朵BloomBaby · 附件03 分诊标注口径（2025-11-01版）',
 notes=['口径说明：①优先级P0~P3与意图C1~C8是两个维度，须分别判定；②复核标记=是的记录不自动发送答复；③判定依据列须可复核：值班员凭规则编号+原文即可重判。'])
wb.save(os.path.join(ATT, '附件03_标注口径与一致性要求.xlsx'))

# ============ deliverable 分诊路由表 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '分诊明细'
hdr = ['咨询单号','渠道','语言','接收时间','判定主意图','次意图','优先级','职能组','值守语言组','SLA首次响应(h)','复核标记','判定依据']
data = []
tri = []
for p in batch:
    t = triage(p)
    tri.append((p, t))
    data.append([p['inq_no'], p['ch'], p['lang'], p['dt'],
                 INTENT_META[t[0]][0] + '(' + t[0] + ')', t[1] or '', t[2], t[5], t[6], t[3], t[4],
                 '；'.join(t[7]) + ('；复合诉求次意图=' + INTENT_META[t[1]][0] if t[1] else '')])
W.style_sheet(ws, hdr, data, [16,10,7,12,20,14,9,14,13,13,9,52],
 '棉朵BloomBaby · 咨询分诊路由表（基准日2025-11-03）· 分诊明细',
 notes=['口径说明：①主意图/次意图按附件02意图速查判定；②优先级按TR-02a~e；③SLA按TR-03/03b；④复核=是的记录进人工复核队列不自动答复。'],
 warn_rows={i+1 for i,(p,t) in enumerate(tri) if t[2]=='P0'}, warn_col=7)

ws2 = wb.create_sheet('分诊统计')
Nn = len(batch)
ic = Counter(t[0] for _, t in tri); pc = Counter(t[2] for _, t in tri)
qc = Counter(t[5] for _, t in tri); lc = Counter(p['lang'] for p in batch)
slac = Counter(t[3] for _, t in tri); rv = Counter(t[4] for _, t in tri)
mlmx = sum(1 for p, _ in tri if p['ch'] == 'ML-MX')
hdr2 = ['统计项','分组','数量','占比(%)','说明']
data2 = [
 ['批次总量','待分诊咨询', str(Nn), '100.0', '分母=%d条' % Nn],
 ['优先级','P0 紧急', str(pc['P0']), '%.1f'%(pc['P0']/Nn*100), 'TR-02a 安全/法律'],
 ['优先级','P1 高', str(pc['P1']), '%.1f'%(pc['P1']/Nn*100), 'TR-02b资金账户+TR-02e情绪升级'],
 ['优先级','P2 普通', str(pc['P2']), '%.1f'%(pc['P2']/Nn*100), 'TR-02c常规'],
 ['优先级','P3 低', str(pc['P3']), '%.1f'%(pc['P3']/Nn*100), 'TR-02d C8复核'],
 ['职能组','C1物流履约', str(qc['物流履约组']), '%.1f'%(qc['物流履约组']/Nn*100), 'TR-05映射'],
 ['职能组','C2退换货', str(qc['退换货组']), '%.1f'%(qc['退换货组']/Nn*100), ''],
 ['职能组','C3质量安全', str(qc['质量安全组']), '%.1f'%(qc['质量安全组']/Nn*100), ''],
 ['职能组','C4/C5售前商品', str(qc['售前商品组']), '%.1f'%(qc['售前商品组']/Nn*100), 'C4+C5合并'],
 ['职能组','C6交易支付', str(qc['交易支付组']), '%.1f'%(qc['交易支付组']/Nn*100), ''],
 ['职能组','C7账户隐私', str(qc['账户隐私组']), '%.1f'%(qc['账户隐私组']/Nn*100), ''],
 ['职能组','C8人工复核', str(qc['人工复核组']), '%.1f'%(qc['人工复核组']/Nn*100), ''],
 ['值守语言组','英语支持组', str(lc['EN']), '%.1f'%(lc['EN']/Nn*100), ''],
 ['值守语言组','西语支持组', str(lc['ES']), '%.1f'%(lc['ES']/Nn*100), ''],
 ['值守语言组','德语支持组', str(lc['DE']), '%.1f'%(lc['DE']/Nn*100), ''],
 ['复核标记','是(C8)', str(rv['是']), '%.1f'%(rv['是']/Nn*100), 'TR-06'],
 ['ML-MX减半','ML-MX渠道记录', str(mlmx), '%.1f'%(mlmx/Nn*100), 'TR-03b SLA减半'],
 ['SLA分布','1h/2h/4h/12h/24h/48h', '；'.join(f'{k}h:{v}' for k,v in sorted(slac.items())), '—', '自然小时'],
]
W.style_sheet(ws2, hdr2, data2, [16,22,10,10,44], '棉朵BloomBaby · 分诊统计（基准日2025-11-03）',
 notes=['口径说明：占比分母=本批75条；职能组C4/C5合并为售前商品组；SLA为自然小时。'])
wb.save(os.path.join(DEL, '咨询分诊路由表.xlsx'))

# ============ derived.json ============
derived = {
 'n': N,
 'intent_counts': dict(ic), 'prio_counts': dict(pc), 'queue_counts': dict(qc),
 'lang_counts': dict(lc), 'sla_counts': {str(k): v for k, v in slac.items()},
 'review_yes': rv['是'], 'mlmx': mlmx,
 'detail': [dict(inq=p['inq_no'], ch=p['ch'], lang=p['lang'], dt=p['dt'],
                 intent=t[0], intent2=t[1] or '', prio=t[2], sla=t[3],
                 queue=t[5], lgrp=t[6], review=t[4], basis=t[7]) for p, t in tri],
}
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK: 3 att / 1 del')
print('prio:', dict(pc)); print('intent:', dict(ic)); print('sla:', dict(slac))
print('lang:', dict(lc), 'mlmx:', mlmx, 'review:', rv['是'])
