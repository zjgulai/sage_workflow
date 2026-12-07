#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""独立复算：从 attachments/*.xlsx 重读脚本/词表/卖点卡，机械执行 CS-STD-01 判定。"""
import re
from openpyxl import load_workbook

BASE = '/Users/pray/project/xpert/answers/7705056633437425448'
CJK = lambda ch: '一' <= ch <= '鿿'

def read_sheet(path, sheet_name, header_key):
    wb = load_workbook(path)
    ws = wb[sheet_name]
    rows = list(ws.iter_rows(values_only=True))
    hi = next(i for i, r in enumerate(rows) if r and r[0] == header_key)
    hdr = [str(h) for h in rows[hi]]
    out = []
    for r in rows[hi + 1:]:
        if not r or r[0] in (None, '') or str(r[0]) == '说明':
            continue
        out.append(dict(zip(hdr, r)))
    return out

# ---- 附件01 ----
manifest = {r['脚本编号']: r for r in
            read_sheet(f'{BASE}/attachments/附件01_短视频脚本库.xlsx', '脚本清单', '脚本编号')}
shots_raw = read_sheet(f'{BASE}/attachments/附件01_短视频脚本库.xlsx', '分镜明细', '脚本编号')
scripts = {}
for r in shots_raw:
    scripts.setdefault(r['脚本编号'], []).append({
        'd': int(r['时长秒']), 'v': str(r['画面描述（制作备注）'] or ''),
        'vo': str(r['口播文案'] or ''), 's': str(r['字幕文案'] or '')})
for sid in scripts:
    pass  # 分镜明细按xlsx行序=镜号序，无需重排

# ---- 附件02 词表 ----
wlrows = read_sheet(f'{BASE}/attachments/附件02_脚本结构规范CS-STD-01.xlsx', '判定词表', '词表类别')
WL = {r['词表类别']: [w for w in str(r['关键词（不区分大小写，子串匹配）']).split(' | ')]
      for r in wlrows}
HOOK_ZH = WL['钩子词表-中文']; HOOK_EN = WL['钩子词表-英文']
CTA_ZH = WL['CTA词表-中文']; CTA_EN = WL['CTA词表-英文']
BANNED_ZH = WL['禁用词表-中文']; BANNED_EN = WL['禁用词表-英文']
DISC = WL['披露标记词表']
PAIN_EN = WL['痛点词表-英文']; PAIN_ZH = WL['痛点词表-中文']
DEMO_EN = WL['演示词表-英文']; DEMO_ZH = WL['演示词表-中文']

# ---- 附件03 卖点卡 ----
sell = {r['SKU']: [k.strip() for k in str(r['结构核对关键词（画面描述命中即算产品镜头）']).split(',')]
        for r in read_sheet(f'{BASE}/attachments/附件03_商品卖点卡.xlsx', '商品卖点卡', 'SKU')}

def has(text, words):
    t = (text or '').lower()
    return any(w.lower() in t for w in words)

def script_lang(shots):
    txt = ' '.join(s['vo'] for s in shots)
    return 'zh' if any(CJK(c) for c in txt) else 'en'

def stats(shots):
    dur = sum(s['d'] for s in shots)
    chars = sum(len(s['vo']) for s in shots)
    words = sum(len(s['vo'].split()) for s in shots)
    lang = script_lang(shots)
    rate = chars / dur if (dur and lang == 'zh') else (words / dur if dur else 0)
    t = 0; starts = []
    for s in shots:
        starts.append(t); t += s['d']
    return dur, chars, words, lang, rate, starts

def defects(sid, shots, sku, ch_code):
    dur, chars, words, lang, rate, starts = stats(shots)
    out = {}
    if dur < 15 or dur > 60:
        out['E-01'] = f'总时长{dur}s超出15~60s范围'
    s0 = shots[0]
    hw = HOOK_ZH if lang == 'zh' else HOOK_EN
    if not (has(s0['vo'], hw) or has(s0['s'], hw)):
        out['E-02'] = '第1分镜口播/字幕未命中钩子词表'
    kws = sell.get(sku, [sku])
    prod_idx = [i for i, s in enumerate(shots) if has(s['v'], kws)]
    if not prod_idx:
        out['E-03'] = f'全部分镜画面均未出现{sku}商品关键词'
    cw = CTA_ZH if lang == 'zh' else CTA_EN
    if not any(has(s['vo'], cw) or has(s['s'], cw) for s in shots[-2:]):
        out['E-04'] = '最后2个分镜均无行动号召词'
    if lang == 'zh':
        if chars / dur > 4.5:
            out['E-05'] = f'语速{chars/dur:.2f}字/s超阈值4.5字/s'
    else:
        if words / dur > 3.0:
            out['E-05'] = f'语速{words/dur:.2f}词/s超阈值3.0词/s'
    if not (has(s0['s'], DISC) or has(s0['vo'], DISC)):
        out['E-06'] = '第1分镜（前3s）无广告披露标记'
    alltext = ' '.join(s['vo'] + ' ' + s['s'] for s in shots)
    banned = BANNED_ZH if lang == 'zh' else BANNED_EN
    if has(alltext, banned):
        out['E-07'] = '口播/字幕含禁用词'
    if prod_idx and starts[prod_idx[0]] > 15:
        out['E-08'] = f'首个产品镜头（第{prod_idx[0]+1}镜）起始{starts[prod_idx[0]]}s超过15s'
    if any(s['vo'].strip() and not s['s'].strip() for s in shots):
        out['E-09'] = '存在口播非空但字幕为空的分镜'
    expect = {'TT-US': 'en', 'TT-UK': 'en', 'ML-MX': 'es', 'AMZ-US': 'en',
              'AMZ-DE': 'de', 'AMZ-UK': 'en', 'SF-US': 'en', 'SF-EU': 'en'}
    if ch_code in expect and lang != expect[ch_code]:
        out['E-10'] = f'脚本语言{lang}与目标市场{ch_code}要求{expect[ch_code]}不一致'
    return out

def disposition(codes):
    if not codes:
        return '通过'
    if len(codes) >= 3 or 'E-10' in codes:
        return '退回'
    return '修改后通过'

def beats(sid, shots, sku, lang):
    """结构要素镜号（1-based）；'—'=缺失。"""
    # 钩子镜：第1镜命中钩子词表→1，否则—
    hw = HOOK_ZH if lang == 'zh' else HOOK_EN
    hook = 1 if (has(shots[0]['vo'], hw) or has(shots[0]['s'], hw)) else '—'
    # 痛点镜：vo+s命中痛点词表（中英文词表均查，字段混合语言）
    pain = '—'
    for i, s in enumerate(shots, 1):
        t = s['vo'] + ' ' + s['s']
        if has(t, PAIN_EN) or has(t, PAIN_ZH):
            pain = i; break
    # 演示镜：vo+s命中演示词表
    demo = '—'
    for i, s in enumerate(shots, 1):
        t = s['vo'] + ' ' + s['s']
        if has(t, DEMO_EN) or has(t, DEMO_ZH):
            demo = i; break
    # 卖点镜：画面命中商品关键词（同E-03口径）
    kws = sell.get(sku, [sku])
    sellb = '—'
    for i, s in enumerate(shots, 1):
        if has(s['v'], kws):
            sellb = i; break
    # CTA镜：最后2镜中最早命中CTA词表者
    cw = CTA_ZH if lang == 'zh' else CTA_EN
    ctab = '—'
    for i in range(max(1, len(shots) - 1), len(shots) + 1):
        s = shots[i - 1]
        if has(s['vo'], cw) or has(s['s'], cw):
            ctab = i; break
    return hook, pain, demo, sellb, ctab

RESULTS = {}
for sid in sorted(manifest):
    m = manifest[sid]
    shots = scripts[sid]
    dur, chars, words, lang, rate, starts = stats(shots)
    dd = defects(sid, shots, m['SKU'], m['渠道代码'])
    disp = disposition(list(dd))
    b = beats(sid, shots, m['SKU'], lang)
    RESULTS[sid] = {'meta': m, 'dur': dur, 'chars': chars, 'words': words,
                    'lang': lang, 'rate': rate, 'defects': dd, 'disp': disp, 'beats': b}

if __name__ == '__main__':
    for sid in sorted(RESULTS):
        r = RESULTS[sid]
        print(sid, r['meta']['渠道代码'], r['meta']['SKU'], r['lang'],
              f"dur={r['dur']} rate={r['rate']:.2f}",
              list(r['defects']), r['disp'], 'beats=', r['beats'])
    from collections import Counter
    print('\n处置分布:', Counter(r['disp'] for r in RESULTS.values()))
    print('缺陷码分布:', Counter(c for r in RESULTS.values() for c in r['defects']))
    print('缺陷实例总数:', sum(len(r['defects']) for r in RESULTS.values()))
