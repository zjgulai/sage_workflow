# -*- coding: utf-8 -*-
"""题 7705057165627035402 · deliverable《库存清理进度监控报告》xlsx"""
import json
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

BASE="/Users/pray/project/xpert/answers/7705057165627035402"
D=json.load(open(f"{BASE}/tmp/cleanup_progress_derived.json")); TASKS=D["tasks"]
bold=Font(bold=True); hdr_fill=PatternFill("solid",fgColor="D9E1F2")
fill={"完成":PatternFill("solid",fgColor="C6EFCE"),"按计划":PatternFill("solid",fgColor="DDEBF7"),
      "滞后":PatternFill("solid",fgColor="FFF2CC"),"逾期":PatternFill("solid",fgColor="F8CBAD"),"停滞":PatternFill("solid",fgColor="FFC7CE")}
def sh(ws,row):
    for c in ws[row]: c.font=bold; c.fill=hdr_fill

wb=Workbook(); ws=wb.active; ws.title="进度总览"
ws.append(["棉朵BloomBaby · Q4库存清理专项进度监控报告"])
ws.append(["报告期","W5=2025-10-27~11-01","监控周次","第5周/共约13周","规则依据","MP-01~08（附件01）"])
ws.append([])
tot_T=D["tot"]["T"]; tot_A=D["tot"]["A"]
ws.append(["核心KPI","数值","口径/分母"]); sh(ws,5)
for r in [
 ["整体清理完成率",f"{tot_A/tot_T*100:.1f}%",f"Σ实际{tot_A}÷Σ目标{tot_T}（分母=14项任务目标量4,916件）"],
 ["任务总数","14项","过期报废3+临期清仓3+滞销清库4+慢动销清仓4"],
 ["完成",f"{sum(1 for t in TASKS if t['status']=='完成')}项","累计实际≥目标"],
 ["按计划",f"{sum(1 for t in TASKS if t['status']=='按计划')}项","完成率≥90%计划累计"],
 ["滞后",f"{sum(1 for t in TASKS if t['status']=='滞后')}项","完成率<90%计划累计"],
 ["逾期",f"{sum(1 for t in TASKS if t['status']=='逾期')}项","已过截止周次未完成"],
 ["停滞",f"{sum(1 for t in TASKS if t['status']=='停滞')}项","累计=0或连续2周无进展"],
 ["按计划及以上占比",f"{sum(1 for t in TASKS if t['status'] in ('完成','按计划'))/len(TASKS)*100:.1f}%","(完成3+按计划6)÷14"],
 ["剩余清理量",f"{tot_T-tot_A}件","Σ(目标-累计实际)=4,916-2,489"],
]:
    ws.append(r)
ws.append([])
ws.append(["结论","整体完成率50.6%处于中期合理区间，但存在1项逾期（CL-103过期报废）、1项停滞（CL-401慢动销清仓5周零进展）、3项滞后，需按MP-06升级跟踪；过期报废组仅完成2/3，FW-80过期批次处置延误须优先解决。"])

ws2=wb.create_sheet("任务进度明细")
ws2.append(["任务×周进度明细（截至W5）"]); ws2.append([])
ws2.append(["任务编号","SKU","清理类型","目标","截止周次","责任人","W1","W2","W3","W4","W5","累计实际","完成率","状态"]); sh(ws2,3)
for t in TASKS:
    cum=sum(t["weekly"])
    ws2.append([t["id"],t["sku"],t["typ"],t["T"],t["D"],t["owner"]]+t["weekly"]+[cum,f"{cum/t['T']*100:.1f}%",t["status"]])
    for c in ws2[ws2.max_row][13:14]: c.fill=fill[t["status"]]
ws2.append([]); ws2.append(["口径说明","周度=当周实际清理量（已下架/报废核销/调拨核销，MP-03）；累计=各周之和；完成率=累计÷目标；状态按MP-04判定。"])

ws3=wb.create_sheet("异常与升级清单")
ws3.append(["需升级/跟踪的异常任务（按MP-06）"]); ws3.append([])
ws3.append(["任务编号","SKU","状态","累计/目标","核心问题","升级动作","时限"]); sh(ws3,3)
for r in [
 ["CL-103","FW-80","逾期","185/245","过期报废评审未通过，供应商退货谈判中，效期隔离区积压","升级供应链经理+财务法务部，24h提交追赶方案","立即"],
 ["CL-401","BS-4P","停滞","0/400","清仓折扣55%超审批上限，方案未批，5周零进展","升级供应链经理+渠道总监，重新审批48%折扣","立即"],
 ["CL-203","BS-300-2311","滞后","120/182","Amazon Outlet审核未过+独立站清仓页未上线","滞后连续2周，责任人周报说明，协调加急","本周内"],
 ["CL-302","BB-Rain","滞后","205/500","停采SKU渠道收缩，TikTok达人排期延后","滞后连续3周，预警，补档期+ML清仓上线","本周内"],
 ["CL-402","CM-50","滞后","115/350","清仓折扣力度不足动销慢，与临期清仓抢渠道资源","纳入周报跟踪，加大达人佣金","持续跟踪"],
]:
    ws3.append(r)
ws3.append([]); ws3.append(["说明","逾期/停滞按MP-06当日升级；滞后连续2周需周报说明；完成率<50%且过半程触发专项复盘（当前完成率50.6%未触发，但逾期/停滞已达升级线）。"])

ws4=wb.create_sheet("周度累计趋势")
ws4.append(["各状态组周度累计清理量趋势（件）"]); ws4.append([])
# 按清理类型分组累计
from collections import defaultdict
groups=defaultdict(lambda:[0]*5)
for t in TASKS:
    for i,w in enumerate(t["weekly"]): groups[t["typ"]][i]+=w
ws4.append(["清理类型","W1","W2","W3","W4","W5","W5累计"]); sh(ws4,3)
for typ in ["过期报废","临期清仓","滞销清库","慢动销清仓"]:
    g=groups[typ]; ws4.append([typ]+g+[sum(g)])
ws4.append(["合计"]+[sum(groups[t][i] for t in groups) for i in range(5)]+[sum(sum(v) for v in groups.values())])
ws4.append([]); ws4.append(["说明","周度累计=当周各任务实际清理量合计；可观察过期报废组W2后趋零（已完成）、滞销清库组稳定推进、慢动销清仓组W5受CL-401停滞拖累。"])

wb.save(f"{BASE}/deliverables/库存清理进度监控报告.xlsx")
print("saved deliverable")
print("完成率", f"{tot_A/tot_T*100:.1f}%", "剩余", tot_T-tot_A)
