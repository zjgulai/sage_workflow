# -*- coding: utf-8 -*-
"""题 7705057165627035402 · 库存健康与清理工作流/监控库存清理进度
Q4库存清理专项进度监控（截至2025-11-01=W5周末）
任务=SKU×清理动作，含目标量/截止周次/责任人/计划累计/实际周度清理量。
计划累计=round(目标×min(周次,D)/D)；状态按MP规则判定。
口径：监控周次W1~W5=2025-09-29~11-01；实际清理量=已下架/已报废/已调拨核销量。
"""
import json, os
BASE = "/Users/pray/project/xpert/answers/7705057165627035402"
TMP = f"{BASE}/tmp"; os.makedirs(TMP, exist_ok=True)

WEEKS = ["W1(09-29~10-05)","W2(10-06~10-12)","W3(10-13~10-19)","W4(10-20~10-26)","W5(10-27~11-01)"]
CUR = 5  # 当前监控周次

# task: (id, sku, 名称, 清理类型, 渠道/动作, 目标T, 截止周D, 责任人, 实际周度[5])
TASKS = [
 ("CL-101","BS-300","二类婴儿洗发沐浴","过期报废","杭州仓+海外仓效期隔离报废",231,2,"品控-王芳",[115,116,0,0,0]),
 ("CL-102","CM-50","护臀膏50ml","过期报废","杭州仓+海外仓效期隔离报废",318,2,"品控-王芳",[150,168,0,0,0]),
 ("CL-103","FW-80","婴儿湿巾80抽","过期报废","杭州仓+海外仓效期隔离报废",245,2,"品控-李明",[60,60,30,20,15]),
 ("CL-201","FW-80","婴儿湿巾80抽-批2311","临期清仓","Amazon Outlet+独立站清仓",150,4,"渠道-张伟",[38,37,35,30,10]),
 ("CL-202","CM-50","护臀膏50ml-批2312","临期清仓","Amazon Outlet+独立站清仓",190,6,"渠道-赵敏",[28,30,32,35,30]),
 ("CL-203","BS-300","二类婴儿洗发沐浴-批2311","临期清仓","Amazon Outlet+独立站清仓",182,6,"品控-王芳",[20,20,25,30,25]),
 ("CL-301","SW-60","婴儿感统球60cm","滞销清库","Amazon Outlet+Removal+独立站",600,10,"供应链-陈静",[55,60,60,55,60]),
 ("CL-302","BB-Rain","婴儿车雨罩","滞销清库","独立站+TikTok+ML清仓",500,10,"供应链-陈静",[45,45,40,40,35]),
 ("CL-303","FW-80","婴儿湿巾80抽","滞销清仓","Amazon Outlet+独立站清仓",800,12,"渠道-张伟",[60,65,65,60,60]),
 ("CL-304","MB-300","新生儿提篮","滞销清库","Amazon Outlet+独立站清仓收尾",300,10,"供应链-刘洋",[30,30,30,30,30]),
 ("CL-401","BS-4P","婴儿床品4件套","慢动销清仓","Amazon Outlet+独立站清仓",400,12,"渠道-赵敏",[0,0,0,0,0]),
 ("CL-402","CM-50","护臀膏50ml","慢动销清仓","Amazon Outlet+独立站清仓",350,12,"渠道-赵敏",[25,25,25,20,20]),
 ("CL-403","NP-01","婴儿床围护栏","慢动销清仓","Amazon Outlet+独立站清仓",300,12,"渠道-孙磊",[24,24,24,24,24]),
 ("CL-404","TP-02","婴儿体温计额温枪","慢动销清仓","Amazon Outlet+独立站清仓",350,12,"渠道-孙磊",[28,28,28,28,28]),
]

def planned_cum(T, D):
    return [round(T*min(w,D)/D) for w in range(1,6)]

def status(T, D, weekly, planned):
    cum = sum(weekly); pc = planned[-1]
    if cum >= T: return "完成", cum
    if D <= CUR and cum < T: return "逾期", cum
    if cum == 0: return "停滞", cum
    if weekly[-1]==0 and weekly[-2]==0 and cum < pc: return "停滞", cum
    ratio = cum/pc if pc else 0
    return ("按计划" if ratio>=0.9 else "滞后"), cum

rows=[]
for tid,sku,name,typ,chan,T,D,owner,weekly in TASKS:
    planned = planned_cum(T,D)
    st,cum = status(T,D,weekly,planned)
    rows.append(dict(id=tid,sku=sku,name=name,typ=typ,chan=chan,T=T,D=D,owner=owner,
                     weekly=weekly,planned=planned,cum=cum,remain=T-cum,status=st,
                     ratio=round(cum/planned[-1],3) if planned[-1] else 0))

# 校验
assert all(sum(r['weekly'])==r['cum'] for r in rows)
assert all(r['planned'][-1] <= r['T'] or r['D']>5 for r in rows)
tot_T=sum(r['T'] for r in rows); tot_A=sum(r['cum'] for r in rows)
print("="*80)
print(f"任务数{len(rows)}  Σ目标{tot_T}  Σ实际(W5){tot_A}  完成率{tot_A/tot_T*100:.1f}%  剩余{tot_T-tot_A}")
from collections import Counter
print(Counter(r['status'] for r in rows))
for r in rows:
    print(f"{r['id']} {r['sku']:8s} {r['typ']:6s} T{r['T']:>4} D{r['D']:>2} 实际{r['cum']:>4} 计划{r['planned'][-1]:>4} 比{r['ratio']:.2f} {r['status']:4s} {r['owner']}")
json.dump(dict(weeks=WEEKS,tasks=rows,tot=dict(T=tot_T,A=tot_A)),
          open(f"{TMP}/cleanup_progress_derived.json","w"),ensure_ascii=False,indent=1)
print("saved")
