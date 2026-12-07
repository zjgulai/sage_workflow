#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# 任务 7705056243433606921 归类商品海关编码 —— 一致性核对脚本
# 读取 attachments/ 与 deliverables/，核对编码格式、候选树覆盖、统计一致性
import os, re, json, sys
import openpyxl
from collections import Counter

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(ROOT, 'attachments')
DEL = os.path.join(ROOT, 'deliverables')
RESULTS = os.path.join(ROOT, 'tmp', 'hs_results.json')

CODE8 = re.compile(r'^\d{4}\.\d{2}\.\d{2}$')
CODE6 = re.compile(r'^\d{4}\.\d{2}$')

def load_results():
    return json.load(open(RESULTS))

def main():
    res = load_results()
    skus = res['skus']
    issues = []
    stats = {}

    # 1. SKU 数量
    stats['sku_total'] = len(skus)
    if len(skus) != 46:
        issues.append(f'SKU总数异常: {len(skus)} != 46')

    # 2. 编码格式校验
    bad_fmt = []
    for s in skus:
        if not CODE8.match(s['hs8']):
            bad_fmt.append((s['sku'], s['hs8']))
        for a in s['alts']:
            if not (CODE8.match(a) or CODE6.match(a)):
                bad_fmt.append((s['sku'], 'alt:'+a))
    stats['bad_code_format'] = len(bad_fmt)
    if bad_fmt: issues.append(f'编码格式异常: {bad_fmt}')

    # 3. 候选编码树覆盖校验（主码+备选码须在附件02候选树或其HS6前缀内）
    wb2 = openpyxl.load_workbook(os.path.join(ATT,'附件02_HS归类规则与编码候选树.xlsx'))
    tree = set()
    for row in wb2['候选编码树'].iter_rows(min_row=3, values_only=True):
        if row and row[0]:
            tree.add(str(row[0]).strip())
    # HS6 前缀集合
    tree6 = {c[:7] for c in tree if CODE8.match(c)} | {c for c in tree if CODE6.match(c)}
    not_in_tree = []
    for s in skus:
        if s['hs8'] not in tree:
            not_in_tree.append((s['sku'], s['hs8']))
        for a in s['alts']:
            if a not in tree and a not in tree6:
                not_in_tree.append((s['sku'], 'alt:'+a))
    stats['not_in_tree'] = len(not_in_tree)
    if not_in_tree: issues.append(f'编码不在候选树: {not_in_tree}')

    # 4. 章节分布
    ch = Counter(s['hs8'][:2] for s in skus)
    stats['chapter_dist'] = dict(sorted(ch.items()))
    stats['chapter_count'] = len(ch)

    # 5. 边界案例/复核数
    stats['boundary_count'] = sum(1 for s in skus if s['boundary'])
    stats['review_count'] = sum(1 for s in skus if s['review'])
    stats['boundary_skus'] = [s['sku'] for s in skus if s['boundary']]
    stats['review_skus'] = [s['sku'] for s in skus if s['review']]

    # 6. 归类理由完整性（须含品目/子目引用特征）
    no_reason = [s['sku'] for s in skus if not s['reason'] or len(s['reason'])<30]
    stats['missing_reason'] = len(no_reason)
    if no_reason: issues.append(f'归类理由缺失/过短: {no_reason}')

    # 7. 交付物 xlsx 行数与主码一致性
    wb = openpyxl.load_workbook(os.path.join(DEL,'跨境商品HS编码归类与申报要素表.xlsx'))
    ws = wb['归类与申报要素表']
    del_rows = []
    for r in ws.iter_rows(min_row=3, values_only=True):
        if r and r[0]:
            del_rows.append(r)
    stats['deliverable_rows'] = len(del_rows)
    if len(del_rows) != len(skus):
        issues.append(f'交付物行数 {len(del_rows)} != SKU数 {len(skus)}')
    mism = []
    resmap = {s['sku']: s for s in skus}
    for r in del_rows:
        sku = r[0]
        if sku not in resmap:
            mism.append((sku,'not in results')); continue
        # 主归类编码在第9列（index 8）
        if str(r[8]).strip() != resmap[sku]['hs8']:
            mism.append((sku, f"deliverable={r[8]} vs results={resmap[sku]['hs8']}"))
    stats['deliverable_mismatch'] = mism
    if mism: issues.append(f'交付物与结果不一致: {mism}')
    # 检查必需列齐全（15列）
    if len(del_rows[0]) < 15:
        issues.append(f'交付物列数不足: {len(del_rows[0])}')

    # 8. 附件01 SKU 清单行数
    wb1 = openpyxl.load_workbook(os.path.join(ATT,'附件01_待归类商品清单.xlsx'))
    ws1 = wb1['待归类商品清单']
    att1_skus = [r[0] for r in ws1.iter_rows(min_row=3, values_only=True) if r and r[0]]
    stats['att01_rows'] = len(att1_skus)
    if set(att1_skus) != set(resmap.keys()):
        issues.append('附件01 SKU集合与结果不一致')

    # 9. 覆盖品类要求检查（纸尿裤/奶瓶/安抚巾/辅食/玩具/婴儿车/洗护）
    names = ' '.join(s['name'] for s in skus)
    need = {'纸尿裤':'纸尿裤','奶瓶':'奶瓶','安抚巾':'安抚巾','辅食':'辅食','积木':'积木','婴儿车':'婴儿车','洗护':'洗发沐浴'}
    missing_cat = [k for k,v in need.items() if v not in names]
    stats['missing_required_category'] = missing_cat
    if missing_cat: issues.append(f'缺少必需品类: {missing_cat}')

    # 输出
    print('='*60)
    print('HS编码归类一致性核对报告')
    print('='*60)
    for k,v in stats.items():
        print(f'{k}: {v}')
    print('-'*60)
    if issues:
        print('发现问题:')
        for i in issues: print('  ✗', i)
        sys.exit(1)
    else:
        print('✓ 全部核对通过，无编码不一致')
        sys.exit(0)

if __name__ == '__main__':
    main()
