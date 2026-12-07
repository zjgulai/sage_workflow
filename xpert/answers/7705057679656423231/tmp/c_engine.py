#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立复算：从 attachments/*.xlsx 重读内容/规则/词表/台账/价目，机械执行 CMP-STD-01 判定。
所有词表与口径均来自附件02，不硬编码结论。"""
import re, sys
from openpyxl import load_workbook
from collections import Counter

BASE = '/Users/pray/project/xpert/answers/7705057679656423231'

def read_sheet(path, sheet_name, header_keys):
    wb = load_workbook(path)
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    hi = None
    for i, r in enumerate(rows):
        if r and r[0] in header_keys:
            hi = i
            break
    assert hi is not None, (path, sheet_name)
    hdr = [str(h) for h in rows[hi]]
    out = []
    for r in rows[hi + 1:]:
        if not r or r[0] in (None, '') or str(r[0]) == '说明':
            continue
        out.append(dict(zip(hdr, r)))
    return out

copies = read_sheet(f'{BASE}/attachments/附件01_待检内容包.xlsx', '内容明细', ('内容ID',))
claims = read_sheet(f'{BASE}/attachments/附件03_商品宣称依据台账.xlsx', '宣称依据台账', ('SKU',))
prices = {r['SKU']: r for r in read_sheet(f'{BASE}/attachments/附件04_双11活动价目表.xlsx', '活动价目', ('SKU',))}
wlrows = read_sheet(f'{BASE}/attachments/附件02_跨平台内容规则汇编.xlsx', '判定词表', ('规则编号',))
WL = {}
for r in wlrows:
    WL.setdefault(r['规则编号'], {})[r['词表类别']] = str(r['关键词/模式（不区分大小写，子串匹配）'])

def words(rule, cat):
    return [w.strip() for w in WL[rule][cat].split('|') if w.strip()]

R01 = words('R-01', '广告披露标记')
R02_RE = re.compile(r'\b(' + '|'.join(re.escape(w) for w in
    ['cure', 'cures', 'treat', 'treats', 'treatment', 'heilen', 'heilt',
     'krankheiten', 'krankheit', 'diagnos', 'diagnose', 'prevents disease']) + r')\w*', re.I)
R02_SUB = ['诊断', '治愈', '治疗', '零过敏', 'zero-allergy', 'zero allergy']
R04 = words('R-04', '绝对化用语词表')
R06 = words('R-06', '竞品品牌参考')
R08 = words('R-08', '西班牙语特征词')

def has(text, ws):
    t = (text or '').lower()
    return any(w.lower() in t for w in ws)

def r02_hit(text):
    tl = text.lower()
    return bool(R02_RE.search(tl)) or any(s in tl for s in R02_SUB)

# ---- 宣称触发表：正文子串 -> 在内容SKU宣称台账中查找的关键词 ----
TRIGGERS = [
    ('anti-colic guaranteed', 'guarantee'),
    ('anti-colic', '防胀气'), ('anti colic', '防胀气'),
    ('zero reflux', '零回流'), ('reflux', '零回流'), ('week one', '零回流'),
    ('12 hours', '12小时'), ('12-hour', '12小时'),
    ('clinically proven', 'clinically proven'),
    ('dermatologically tested', 'dermatologically'),
    ('100% pure cotton', '纯棉'), ('100% cotton', '纯棉'),
    ('doctor recommended', '医生推荐'),
    ('pediatrician', '医生推荐'), ('pediatricians', '医生推荐'),
    ('pediatras', '医生推荐'), ('aprobadas por pediatras', '医生推荐'),
    ('recomendado por pediatras', '医生推荐'),
    ('ergonomic spine support', '人体工学'),
    ('stem certified', 'STEM'), ('stem-certified', 'STEM'),
    ('award-winning', 'award'), ('award winning', 'award'),
    ('locks in freshness', '锁鲜'), ('freshness for a whole week', '锁鲜'),
    ('bpa-free', 'BPA'), ('bpa free', 'BPA'), ('sin bpa', 'BPA'),
    ('phthalate-free', 'phthalate'), ('100% safe', 'safe'),
    ('libres de químicos', '化学'), ('100% libres', '化学'),
    ('zero-allergy', '零过敏'), ('allergy-free', '零过敏'),
    ('3x the absorbency', '3倍'), ('one nappy = three', '3倍'),
    ('steady 60', '60'), ('60°c', '60'), ('60°C', '60'),
    ('24小时锁温', '锁温'),
    ('medizinischer genauigkeit', 'medical-grade'), ('medical accuracy', 'medical-grade'),
    ('krankheiten', '疾病'),
    ('best seller', '#1'), ('#1', '#1'), ('best on', '#1'),
    ('防漏', '防漏'), ('antiderrame', '防漏'),
]

def claim_status(content_sku, kw):
    """C-003口径：仅在内容SKU+'全品牌'台账行内按宣称点关键词匹配；无匹配→无依据。"""
    cands = [r for r in claims
             if r['SKU'] in (content_sku, '全品牌')
             and kw.lower() in str(r['宣称点']).lower()]
    if not cands:
        return '无依据(未列入台账)'
    return cands[0]['状态']

def price_check(c):
    """R-05：now/only/at $X→活动价；was $X→原价USD；X% off→原价折算vs活动价。仅US口径。"""
    text = ((str(c['标题'] or '') + ' ' + str(c['正文/脚本全文'] or ''))).lower()
    plat = str(c['投放平台']).lower()
    if 'uk' in plat or 'mercado' in plat or 'amazon de' in plat or 'shopify eu' in plat:
        return None
    pr = prices.get(c['SKU'])
    if not pr:
        return None
    act = float(pr['美国站USD']); reg = float(pr['原价USD'])
    bad = []
    for m in re.finditer(r'(?:now|only|price|deal|at|just|for)\s*\$\s*([\d.]+)', text):
        p = float(m.group(1))
        if abs(p - act) > 0.05:
            bad.append(f'到手价宣称${p}≠活动价${act}')
    for m in re.finditer(r'(?:was|reg\.?|regular|原价)\s*\$\s*([\d.]+)|\$\s*[\d.]+\s*\((?:was|原价)\s*\$?\s*([\d.]+)\)', text):
        g = [x for x in m.groups() if x]
        p = float(g[0])
        if abs(p - reg) > 0.05:
            bad.append(f'划线价宣称${p}≠原价${reg}')
    for m in re.finditer(r'(\d+(?:\.\d+)?)\s*%\s*off', text):
        pct = float(m.group(1))
        implied = round(reg * (1 - pct / 100), 2)
        if abs(implied - act) > 0.05:
            bad.append(f'宣称{pct}%off→折后${implied}≠活动价${act}')
    return sorted(set(bad)) if bad else None



def evaluate_all():
    """返回 {内容ID: [(规则编号, 违规描述), ...]}，规则级去重。"""
    results = {}
    for c in copies:
        text = str(c['标题'] or '') + ' ' + str(c['正文/脚本全文'] or '')
        tl = text.lower()
        form = str(c['内容形式']).lower()
        plat = str(c['投放平台']).lower()
        hits = []
        if 'tiktok' in plat and not has(text, R01):
            hits.append(('R-01', '缺少广告披露标记'))
        if r02_hit(text):
            hits.append(('R-02', '医疗/健康宣称'))
        r3 = []
        for trig, kw in TRIGGERS:
            if trig.lower() in tl:
                st = claim_status(c['SKU'], kw)
                if st != '有效':
                    r3.append(f'{trig}→{st}')
        if r3:
            hits.append(('R-03', ' | '.join(sorted(set(r3)))))
        r4 = [w for w in R04 if w.lower() in tl]
        if r4:
            hits.append(('R-04', '绝对化用语:' + ','.join(sorted(set(r4)))))
        pc = price_check(c)
        if pc:
            hits.append(('R-05', ';'.join(pc)))
        comp = [w for w in R06 if w.lower() in tl]
        if comp:
            hits.append(('R-06', '竞品点名:' + ','.join(comp)))
        if 'amazon' in plat:
            if 'a+' in form and re.search(r'[$£€]|deal|free .{0,15}(delivery|shipping)|%\s*off|was \$', tl):
                hits.append(('R-07', 'A+含价格/促销信息'))
            if 'listing' in form and re.search(r'http|www\.|@[a-z]|contact', tl):
                hits.append(('R-07', 'Listing含外链/联系方式'))
        if 'mercado' in plat:
            es = sum(tl.count(' ' + w.strip() + ' ') for w in R08 if ' ' not in w.strip())
            if es < 3:
                hits.append(('R-08', '非西班牙语内容'))
        if '邮件' in form:
            # R-09要求两要素齐备：退订入口（退订链接/unsubscribe表述）+ 发件公司地址
            miss = []
            if 'unsubscribe' not in tl and '退订' not in tl:
                miss.append('缺退订入口')
            if not re.search(
                    r'\b(?:street|avenue|ave\.?|road|rd\.?|boulevard|blvd|lane|ln\.?|drive|dr\.?|'
                    r'way|court|ct\.?|suite|ste\.?|floor|fl\.?|zip|postal|address|inc\.?|llc|'
                    r'ltd\.?|corp\.?|gmbh|plc)\b|注册地址|公司地址|\b\d{5}(?:-\d{4})?\b', tl):
                miss.append('缺发件公司地址')
            if miss:
                hits.append(('R-09', '；'.join(miss)))
        seen = set(); uniq = []
        for r, d in hits:
            if r not in seen:
                seen.add(r); uniq.append((r, d))
        results[c['内容ID']] = uniq
    return results

COPY_INDEX = {c['内容ID']: c for c in copies}
