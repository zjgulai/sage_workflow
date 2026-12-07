# -*- coding: utf-8 -*-
"""Part4：10-监控与预案，sheet排序，输出最终工作簿。"""
from openpyxl import load_workbook
from styles import *
from build_data import PERF, CASES

PATH = "/Users/pray/project/xpert/build/wb_partial.xlsx"
OUT = "/Users/pray/project/xpert/跨境履约路线选择与成本测算表.xlsx"
wb = load_workbook(PATH)

ws = wb.create_sheet("10-监控与预案")
setup(ws)
widths = [22,26,30,20,34]
for j, w in enumerate(widths, 1):
    ws.column_dimensions[chr(64+j)].width = w
title_block(ws, "履约节点监控口径、例外件处置与双11/黑五风险预案（依据RS-07/CR-05/附件05）", 5)

# 一、节点监控
r = 3
section(ws, r, 5, "一、履约节点监控口径（自下单至签收全链路）"); r += 1
header_row(ws, r, ["监控节点","监控指标","阈值/口径","数据来源","触发动作"]); r += 1
nodes = [
 ("杭州仓揽收→出口申报\n（RT-D-*直发，缓冲2天）","揽收及时率、报关资料齐套率、IOSS/VAT/RFC税号校验","下单后2个自然日内完成揽收+出口申报；税号资料100%前置校验","WMS/TMS+关务系统","缺资料或超24h未揽收即锁单升级；IOSS号/英国VAT校验不通过不放行（防2025-10-20退运复发）"),
 ("干线/头程运输","在途轨迹更新率、到港/到仓准时率、锁舱满足率","轨迹每24h更新；FedEx/DHL提前锁舱，偏离计划>1天预警","承运商轨迹+TMS","延误预警即启备用舱位/分仓发货（防2025-10-28中西部积压）"),
 ("目的国清关","单票扣货/退运/查验时长、月度扣货率","单票查验延误>48小时记异常；月度扣货率>3%暂停该路线直发（CR-05）","关务台账+承运商考核","触发即暂停直发改备选路线+关务复核；HS预归类+统一单证模板（防2025-09-12品名不符扣货）"),
 ("海外仓入库/拣货\n（缓冲1天）","入库预约准时率、库存水位、拣货时效、产能占用率","WH-US/EU/MX产能1,400/1,400/1,500；占用率≥85%预警、=100%按RS-05溢出","WMS仓配系统","达85%即预排直发溢出名额并按渠道优先级锁量；拣货超1天升级仓内调度"),
 ("FBA入仓/在库\n（缓冲0天）","头程入库准时率、FBA在库可发对账、爆仓风险","入仓计划提前30天锁定+安全库存缓冲；FBA 5,450件每日对账","Seller Central+补货计划","入库延误即启动安全库存并调整MFN分流（防2025-08-15爆仓延误11天）"),
 ("末端派送→签收","路线时效达成率、破损率、丢件率","达成率基线见区块三（91.6%~97.8%）；低于基线2个百分点预警；破损/丢件按承运商考核","仓配/承运商签收扫描","预警即启备用末端商；墨西哥飓风季偏远件评估改直发（防2025-09-05延误）"),
 ("例外件工单","例外清单闭环率、渠道承诺豁免确认","RS-07例外120件单独建工单，补仓/豁免/替代节点三选一闭环","履约工单系统","2025-11-01前确认处置路径，未闭环不得上架ML对应链接库存"),
]
for node, kpi, thr, src, act in nodes:
    put(ws, r, 1, node, align=ALIGN_L); put(ws, r, 2, kpi, align=ALIGN_L)
    put(ws, r, 3, thr, align=ALIGN_L); put(ws, r, 4, src, align=ALIGN_L); put(ws, r, 5, act, align=ALIGN_L)
    ws.row_dimensions[r].height = 56
    r += 1
r += 1

# 二、CR-05数据限制
section(ws, r, 5, "二、CR-05 扣货率阈值口径与本期数据限制"); r += 1
cr05_notes = [
 "规则口径：单票扣货/退运/查验延误>48小时记为清关异常；某直发路线月度清关扣货率>3%（分母=该路线当月承运总件数，分子=当月扣货件数）即暂停直发、改走备选并报关务复核。",
 "数据限制：附件05仅提供2025-07~10季度扣货事件次数（0~4次/季）及时效达成率/破损率/丢件率，未提供逐月扣货件数与月度承运总件数，故3%月度扣货率无法仅凭附件01~05定量复算，本表不虚构扣货率。",
 "定性处置：RT-D-EU2（4次/季、达成率76.5%）与RT-D-MX2（3次/季、73.9%）已降级且本期不入选；RT-D-US1/US2/EU1/UK1/MX1季度事件1~2次，未见超阈值证据，纳入月度台账跟踪，一旦按月计算>3%立即暂停。",
 "台账要求：大促期间按路线建立『当月扣货件数/当月承运件数/扣货率』日报，分母统一为该路线当月承运件数，留痕可审。",
]
for t in cr05_notes:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    put(ws, r, 1, t, align=ALIGN_L, border=None); ws.row_dimensions[r].height = 40; r += 1
r += 1

# 三、绩效摘要
section(ws, r, 5, "三、路线历史绩效摘要（2025-07~10，附件05；率类分母=该路线同期承运件数）"); r += 1
header_row(ws, r, ["路线","时效达成率","破损率","丢件率","季度扣货事件/数据来源"]); r += 1
for rt, ot, br, lr, ev, src in [(p[0],p[1],p[2],p[3],p[4],p[5]) for p in PERF]:
    put(ws, r, 1, rt, align=ALIGN_L)
    put(ws, r, 2, ot, font=f_input(), fmt=FMT_PCT)
    put(ws, r, 3, br, font=f_input(), fmt=FMT_PCT2)
    put(ws, r, 4, lr, font=f_input(), fmt=FMT_PCT2)
    put(ws, r, 5, f"{ev}次｜{src}", font=f_aux(), align=ALIGN_L)
    if rt in ("RT-D-EU2", "RT-D-MX2"):
        for j in range(1, 6): ws.cell(row=r, column=j).fill = FILL_WARN
    r += 1
r += 1

# 四、例外处置
section(ws, r, 5, "四、RS-07 例外件处置建议（需求行33：NB-DB01 纸尿裤 / 墨西哥 Mercado Libre / 120件）"); r += 1
header_row(ws, r, ["处置方案","具体动作","时效可行性","成本影响(CNY/件)","结论"]); r += 1
exceptions = [
 ("方案② 提前补仓WH-MX（首选）","11-08前海运/加急空运向WH-MX补仓≥120件，使本地仓产能覆盖1,620件，全部走RT-W-MX","RT-W-MX中大件4+缓冲1=5天≤ML 8天，满足承诺","RT-W-MX中大件86.10（对比直发292.00，每件省205.90）","按期承诺履约且成本最低，11-01前锁定头程舱位与入库预约"),
 ("方案③ 替代履约节点","启用墨西哥备用末端商/周边仓调拨120件，或就近仓转ML官方仓","视调拨时效，目标≤8天","参照本地仓86.10~区间，另计调拨费","作为补仓不足时的并行备份，需先验证备用商覆盖与清关资质"),
 ("方案① 协商渠道放宽承诺","若补仓/调拨均落空，与ML协商将120件承诺由8天放宽至RT-D-MX1可满足的18天","RT-D-MX1中大件16+缓冲2=18天，超承诺10天，须平台书面豁免","RT-D-MX1中大件292.00（DDP，已含8元操作费），120件合计35,040","兜底方案，存绩效违约风险；06/08页该成本按例外估算单列，不计入主方案承诺成本"),
]
for a, b, c, d, e in exceptions:
    put(ws, r, 1, a, font=f_normal(bold=True), align=ALIGN_L)
    put(ws, r, 2, b, align=ALIGN_L); put(ws, r, 3, c, align=ALIGN_L)
    put(ws, r, 4, d, align=ALIGN_L); put(ws, r, 5, e, align=ALIGN_L)
    ws.row_dimensions[r].height = 64
    r += 1
r += 1

# 五、风险预案与排产
section(ws, r, 5, "五、双11/黑五风险预案（异常案例映射）与排产节奏"); r += 1
header_row(ws, r, ["历史异常(附件05)","风险点","本期预案","落地动作","责任节点"]); r += 1
plans = [
 ("2025-09-12 RT-D-EU2德国扣货38件","申报品名与实物不符、HS归类偏差","EU2本期不入选；统一单证模板+目的国HS预归类复核","出货前关务100%核对09页HS/品名；DDP/IOSS分流","关务组"),
 ("2025-10-08 RT-D-MX2墨西哥查验积压","清关高峰积压平均延误6天","ML零售件1,620件全走RT-W-MX；MX2不入选","错峰出货+提前报关+RFC备案；120例外按区块四补仓","墨西哥仓/关务"),
 ("2025-10-20 RT-D-EU1英国IOSS退运19件","IOSS税号错误、VAT申报异常","IOSS号校验前置；英国站一律DDP含VAT(RT-D-UK1)","税号系统校验+英国不走IOSS；VAT随DDP申报","关务组/IT"),
 ("2025-10-28 RT-D-US2中西部派送积压","双11预热运力紧张、达成率降至89%","提前锁舱+分仓发货+节点预警","US2溢出120件锁FedEx舱位；WH-US分仓配置","运输商管理"),
 ("2025-09-05 RT-W-MX飓风季延误","末端派送短期达成率降至90%","备用末端商待命+偏远件改直发评估","飓风预警提前72h切换末端；本期需求不含偏远件","墨西哥仓"),
 ("2025-08-15 RT-FBA-US爆仓入库延误11天","头程入库受阻拖累备货","入仓计划提前30天锁定+安全库存缓冲","FBA 5,450件10月中旬起分批入仓，MFN分流预案","FBA运营"),
]
for a, b, c, d, e in plans:
    put(ws, r, 1, a, align=ALIGN_L); put(ws, r, 2, b, align=ALIGN_L); put(ws, r, 3, c, align=ALIGN_L)
    put(ws, r, 4, d, align=ALIGN_L); put(ws, r, 5, e, align=ALIGN_L)
    ws.row_dimensions[r].height = 50
    r += 1
r += 1
section(ws, r, 5, "排产节奏（基准日2025-11-01）"); r += 1
sched = [
 "10-15~10-31：FBA头程分批到仓（提前30天锁定）、WH-US/EU/MX补仓到货并完成入库预约；例外120件补仓方案闭环；DHL/FedEx锁舱、税号与HS单证复核完成。",
 "11-01：完成路线选择与成本测算冻结，海外仓占用率看板上线（85%预警/100%溢出），月度扣货率台账启用。",
 "11-08~11-21 双11：FBA 5,450+海外仓4,300主仓发货；1,510件直发溢出按US1/US2/EU1路由执行；每日节点时效与扣货监控。",
 "11-22~11-27 促间窗口：根据双11实际动销与在库余量，向海外仓/FBA紧急补货，复算黑五产能占用与溢出名额。",
 "11-28~12-02 黑五：沿用同一路由与监控口径；旺季结束后5个工作日内输出实际vs测算成本、时效达成率与异常复盘。",
]
for t in sched:
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    put(ws, r, 1, t, align=ALIGN_L, border=None); ws.row_dimensions[r].height = 30; r += 1

# ---- sheet 排序 ----
order = ["00-封面说明","01-参数与假设","02-SKU与需求","03-路线与运价","04-RS规则核验",
         "05-时效核验","06-分配明细","07-单件成本","08-成本汇总","09-CR合规核验","10-监控与预案"]
wb._sheets = [wb[name] for name in order]
wb.active = 0
wb.save(OUT)
wb.save(PATH)
print("final saved:", OUT)
print("sheets:", wb.sheetnames)
