#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""将 simulation/ 结果回填 answer.json 豆包节（阶段4）。
用法: python3 tmp/backfill_simulation.py <tid> <难度> <评级> <评价>
"""
import json, sys
from pathlib import Path

BASE = Path('/Users/pray/project/xpert/answers')
tid, difficulty, rating, eval_text = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4]
tdir = BASE/tid
ans_path = tdir/'answer.json'
ans = json.load(open(ans_path))

md = (tdir/'simulation/attempt_answer.md').read_text()
PREFIX = '【模拟作答-SWE-2代答，非真实豆包2.1Pro输出】'
# 若md已含前缀则不重复
if not md.startswith(PREFIX):
    out_text = PREFIX + '\n\n' + md
else:
    out_text = md

FIELD_MAP = {
 '模型版本确认': '【模拟】SWE-2 Max 代答（非豆包2.1Pro实测）',
 '豆包工作任务模式（2.1 Pro）输出文本': out_text,
 '豆包工作任务模式（2.1 Pro）回答分享链接': '',
 '豆包工作任务模式（2.1 Pro）回答反馈链接': '',
 '豆包工作任务模式（2.1 Pro）输出附件': 'simulation/attempt_deliverable.xlsx（模拟）',
 '难度': difficulty,
 '豆包工作任务模式（2.1 Pro）回答评级': rating,
 '豆包工作任务模式（2.1 Pro）回答评价': eval_text,
 '豆包工作任务模式（2.1 Pro）模型运行时长': '模拟未实测',
}

filled = []
for r in ans:
    f = r.get('字段','')
    if f in FIELD_MAP:
        r['内容'] = FIELD_MAP[f]
        filled.append(f)

missing = set(FIELD_MAP) - set(filled)
if missing:
    print('WARN missing fields:', missing)
json.dump(ans, open(ans_path,'w'), ensure_ascii=False, indent=1)
print(f'{tid}: backfilled {len(filled)} fields, rows={len(ans)}')
