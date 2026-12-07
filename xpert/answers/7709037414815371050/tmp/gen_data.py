#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7709037414815371050 提交内容发布审核（P2 meta_hit=false）：生成5份附件 + deliverable + stats.json
# 场景：棉朵BloomBaby品牌内容中心，双11收官后战报系列内容15条提交法务+品牌双线审核。
# 提交审核日2025-11-13，计划发布窗口2025-11-15~11-20。
# 核验依据附件03 REV-01~08：提交范围/素材齐备性/敏感要素与风险分级/审核链路由/
# 预审意见整合/数据权威源/发布窗口核验/交付口径。
# 自包含：内容清单/材料台账/规则/链路/预审意见/排期全部内联；样式复用 tmp/package_template/xlsx_common.py
import json, os, sys, datetime as dt
from collections import OrderedDict
import openpyxl

HERE = os.path.dirname(os.path.abspath(__file__))          # answers/<tid>/tmp
PKG = os.path.dirname(HERE)                                # answers/<tid>
ROOT = os.path.dirname(os.path.dirname(PKG))               # 仓库根
sys.path.insert(0, os.path.join(ROOT, 'tmp', 'package_template'))
from xlsx_common import style_header, autowidth, write_title, pct, wrap_all  # noqa: E402

ATT = os.path.join(PKG, 'attachments')
DEL = os.path.join(PKG, 'deliverables')
TMP = HERE
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True)

SUBMIT_DATE = dt.date(2025, 11, 13)   # 审核提交日（周四）
WIN = '2025-11-15~11-20'              # 计划发布窗口
CURE_DATE = '2025-11-14 18:00'        # 缓交件补齐时限

# ============================================================
# 附件01 待审内容清单（15条双11战报系列）
# (cid, 标题, 内容类型, 目标平台, 计划发布日, 敏感要素list, 内容要点)
# ============================================================
ITEMS = [
 ('BR-01', '双11总战报：棉朵全渠道GMV破1.2亿', '战报长图', '微博/抖音/微信', '2025-11-15',
  ['GMV数据', '排名宣称'], '全渠道GMV 1.2亿元；纸尿裤类目TOP1（排名宣称）'),
 ('BR-02', '双11开门红战报短视频', '战报短视频', '抖音/视频号', '2025-11-15',
  ['GMV数据', '绝对化用语'], '开门红GMV数字；口播含「全网最低价」表述'),
 ('BR-03', 'NB-DB03云感纸尿裤双11单品战报', '战报长图', '小红书/微博', '2025-11-17',
  ['销量数据'], '单品预售首日破50万片'),
 ('BR-04', 'BB-1000V2婴儿车双11战报笔记', '图文笔记', '小红书', '2025-11-18',
  ['竞品对比', '销量数据'], '「同价位段轻便TOP」对比表述；首周订单数据'),
 ('BR-05', '双11直播间战报：观看破300万', '直播切片', '抖音', '2025-11-17',
  ['观看数据', '人物出镜'], '累计观看300万；主播口播「卖爆了」'),
 ('BR-06', '达人@小鹿妈妈双11带货战报', '达人合作稿', '小红书', '2025-11-17',
  ['达人合作', '销量数据'], '达人带货GMV与佣金数据展示'),
 ('BR-07', '双11会员增长战报', '图文笔记', '微博/微信', '2025-11-17',
  ['会员数据'], '双11新增会员12.8万'),
 ('BR-08', '双11×黑五联动预热长图', '战报长图', '微博', '2025-11-18',
  [], '双11收官+黑五联动预热，纯视觉无数据宣称'),
 ('BR-09', '双11用户口碑战报：好评率98.6%', '图文笔记', '小红书', '2025-11-18',
  ['好评数据'], '好评率98.6%（待注统计口径）'),
 ('BR-10', '双11物流时效战报', '战报长图', '微信/微博', '2025-11-18',
  ['物流数据'], '48小时送达率95%'),
 ('BR-11', '双11感恩回馈海报', '战报海报', '微博', '2025-11-19',
  [], '感恩回馈主题海报，纯视觉'),
 ('BR-12', '双11幕后花絮短视频', '战报短视频', '抖音', '2025-11-19',
  ['人物出镜'], '仓库打包/客服值守花絮，员工出镜'),
 ('BR-13', '双11跨境订单战报（海外版）', '图文笔记', '小红书/TikTok', '2025-11-19',
  ['海外数据'], '海外订单3.2万单（双语版）'),
 ('BR-14', '双11达人矩阵战报合集', '达人合作稿', '抖音/小红书', '2025-11-20',
  ['达人合作', '销量数据'], '8位签约达人带货数据合集'),
 ('BR-15', '双11收官倒计时战报', '战报长图', '微博/抖音', '2025-11-20',
  ['GMV数据', '紧迫表述'], '收官GMV数字；「最后4小时」紧迫表述'),
]
assert len(ITEMS) == 15

# ============ REV-02 材料清单规则（M1~M10） ============
# (mid, 材料名, 适用条件(要素), 必备性说明)
MATERIALS = [
 ('M1', '内容终稿（脚本/长图/视频成片）', 'ALL', '全部内容必备'),
 ('M2', '广告标识自检表', 'ALL', '全部商业内容必备（「广告」字样/利益声明/平台标星自检）'),
 ('M3', '数据来源证明（后台截图+BI/财务确认函）', 'DATA', '含任一经营数据宣称（GMV/销量/观看/会员/好评/物流/海外订单）必备'),
 ('M4', '排名/榜单证明（第三方榜单或平台后台截图）', '排名宣称', '含排名宣称必备'),
 ('M5', '竞品对比依据（第三方测评报告/公开数据）', '竞品对比', '含竞品对比表述必备'),
 ('M6', '达人授权协议（含佣金条款页）', '达人合作', '达人合作稿必备'),
 ('M7', '肖像授权书', '人物出镜', '含真人出镜必备'),
 ('M8', '版权素材授权（音乐/字体/图库）', 'CTYPE', '战报长图/战报短视频/直播切片/战报海报必备'),
 ('M9', '法务预审记录', 'HIGH', '含高风险要素（排名宣称/竞品对比/绝对化用语）必备'),
 ('M10', '品牌VI自检表', 'ALL', '全部内容必备'),
]
DATA_ELEMS = {'GMV数据', '销量数据', '观看数据', '会员数据', '好评数据', '物流数据', '海外数据'}
HIGH_ELEMS = {'排名宣称', '竞品对比', '绝对化用语'}
CTYPE_MAT8 = {'战报长图', '战报短视频', '直播切片', '战报海报'}

def required_materials(item):
    cid, title, ctype, plat, plan, elems, note = item
    req = []
    for mid, mname, cond, desc in MATERIALS:
        if cond == 'ALL':
            req.append(mid)
        elif cond == 'DATA':
            if DATA_ELEMS & set(elems):
                req.append(mid)
        elif cond == 'CTYPE':
            if ctype in CTYPE_MAT8:
                req.append(mid)
        elif cond == 'HIGH':
            if HIGH_ELEMS & set(elems):
                req.append(mid)
        else:
            if cond in elems:
                req.append(mid)
    return req

# ---- 附件02 台账：材料提交状态（素材管理系统台账=权威源，REV-06） ----
# 默认全部已提交；下列为缺失项
MISSING = {
 'BR-02': {'M3': '后台GMV数据截图未附，BI确认函未回传', 'M9': '「全网最低价」绝对化用语未送法务预审'},
 'BR-06': {'M6': '达人授权协议佣金条款补充页未附（主协议已附）'},
}

item_rows = []
for it in ITEMS:
    cid = it[0]
    req = required_materials(it)
    miss = MISSING.get(cid, {})
    status = {m: ('缺失' if m in miss else '已提交') for m in req}
    complete = not miss
    item_rows.append(dict(item=it, req=req, status=status, miss=miss, complete=complete))

SUBMIT = [r for r in item_rows if r['complete']]          # 13 提交
HOLD = [r for r in item_rows if not r['complete']]        # 2 缓交

# ============ REV-03 敏感要素 → 风险分级 ============
def risk_level(item):
    elems = set(item[5])
    if elems & HIGH_ELEMS:
        return '高'
    if elems & (DATA_ELEMS | {'达人合作', '紧迫表述'}):
        return '中'
    return '低'

RISK_DESC = {'高': '含排名宣称/竞品对比/绝对化用语',
             '中': '含经营数据宣称/达人合作/紧迫表述',
             '低': '无敏感要素'}

# ============ REV-04 审核链路由 ============
# (链型, 环节序列, 每级时限, 链长工作日, 完成日)
CHAINS = {
 '高': ('双线会签', ['法务经理审核', '品牌总监审核', '内容中心负责人签批'], 1, 3, dt.date(2025, 11, 18)),
 '中': ('法务+品牌', ['法务专员审核', '品牌负责人签批'], 1, 2, dt.date(2025, 11, 17)),
 '低': ('品牌单线', ['品牌负责人签批'], 1, 1, dt.date(2025, 11, 14)),
}

routing = []
for r in SUBMIT:
    it = r['item']
    risk = risk_level(it)
    chain_name, stages, sla, span, finish = CHAINS[risk]
    plan = dt.date.fromisoformat(it[4])
    feasible = finish <= plan
    adj = ''
    if not feasible:
        adj = '常规链完成日%s晚于计划发布日%s→调整计划发布日至%s（或申请加急并联会签）' % (
            finish.isoformat(), plan.isoformat(), finish.isoformat())
    routing.append(dict(item=it, risk=risk, chain=chain_name, stages=stages,
                        finish=finish, plan=plan, feasible=feasible, adj=adj))

INFEASIBLE = [x for x in routing if not x['feasible']]

# ============ 附件04 预审意见（法务8+品牌8，REV-05整合） ============
# (oid, 来源, cid, 级别, 意见内容, 冲突标记, 采纳状态, 处置说明)
OPINIONS = [
 ('L-01', '法务', 'BR-01', 'P0',
  '「纸尿裤类目TOP1」排名宣称须标注统计平台、统计周期与口径（天猫生意参谋/抖音电商罗盘，2025-11-01~11-11），否则删除排名表述',
  '', '已修改采纳', '已加数据来源与统计口径标注'),
 ('L-02', '法务', 'BR-04', 'P0',
  '「同价位段轻便TOP」对比表述须附第三方测评/榜单依据，否则改为描述性表述',
  '冲突C1：品牌预审建议保留原表述吸引点击；按REV-05②合规优先以法务为准',
  '已修改采纳', '改为「同价位段轻便婴儿车销量领先」并附测评报告EVAL-2025-112'),
 ('L-03', '法务', 'BR-03', 'P1', '「预售首日破50万片」须与销售台账数字一致', '', '已采纳', '与BI台账核对一致（511,247片→表述为破50万片）'),
 ('L-04', '法务', 'BR-09', 'P1', '好评率98.6%须注明统计周期与样本量', '', '已采纳', '已加注「2025-11-01~11-11全渠道评价，样本量42,316条」'),
 ('L-05', '法务', 'BR-10', 'P1', '48小时送达率95%须注明覆盖区域（不含偏远地区）', '', '已采纳', '已加注覆盖范围说明'),
 ('L-06', '法务', 'BR-13', 'P1', '海外订单3.2万单须与ERP出库口径一致', '', '已采纳', '已核对ERP口径并加注'),
 ('L-07', '法务', 'BR-15', 'P1', '「最后4小时」不得虚构库存/活动紧张感，须按真实活动截止时间表述',
  '冲突C2：品牌预审建议保留紧迫文案；按REV-05②合规优先以法务为准',
  '已采纳', '改为「活动截止2025-11-11 24:00」客观表述'),
 ('L-08', '法务', 'BR-05', 'P2', '主播口播「卖爆了」建议改为「热销中」', '', '不采纳', '「卖爆了」非违禁词，保留直播真实语境（建议级可不采纳）'),
 ('B-01', '品牌', 'BR-01', 'P1', '战报主色用品牌珊瑚红，GMV数字置顶展示', '', '已采纳', '已按VI调整'),
 ('B-02', '品牌', 'BR-08', 'P1', '黑五联动长图叠加年货节预告角标', '', '不采纳', '战报系列VI规范不含下档活动角标；年货节另有独立内容系列'),
 ('B-03', '品牌', 'BR-11', 'P1', '海报字体统一为品牌定制体', '', '已采纳', '已替换字体'),
 ('B-04', '品牌', 'BR-13', 'P1', '海外战报需中英双语标题', '', '已采纳', '已加双语标题'),
 ('B-05', '品牌', 'BR-14', 'P1', '达人合集按带货GMV降序展示', '', '不采纳', '按达人签约序列展示，避免GMV排序引发达人侧争议'),
 ('B-06', '品牌', 'BR-03', 'P2', '突出「云感」卖点icon', '', '已采纳', '已加icon'),
 ('B-07', '品牌', 'BR-12', 'P2', '花絮片头加品牌slogan', '', '不采纳', '片头已定版交付，不再改动'),
 ('B-08', '品牌', 'BR-10', 'P2', '物流时效数字放大展示', '', '已采纳', '已放大时效数字'),
]
OP_N = len(OPINIONS)                       # 16
OP_L = sum(1 for o in OPINIONS if o[1] == '法务')   # 8
OP_B = sum(1 for o in OPINIONS if o[1] == '品牌')   # 8
P0 = [o for o in OPINIONS if o[3] == 'P0']
P1 = [o for o in OPINIONS if o[3] == 'P1']
P2 = [o for o in OPINIONS if o[3] == 'P2']
ADOPT = [o for o in OPINIONS if o[6].startswith('已')]
REJECT = [o for o in OPINIONS if o[6] == '不采纳']
CONFLICT = [o for o in OPINIONS if o[5]]
P0_FIXED = sum(1 for o in P0 if o[6].startswith('已修改'))

# ============ 汇总打印 ============
print('待审%d | 提交%d | 缓交%d' % (len(ITEMS), len(SUBMIT), len(HOLD)))
for r in routing:
    it = r['item']
    print('%s %s 风险=%s 链=%s 完成=%s 计划=%s %s' % (
        it[0], it[1][:22], r['risk'], r['chain'], r['finish'], it[4],
        'OK' if r['feasible'] else '不可行→调整'))
print('意见%d条: 法务%d 品牌%d | P0=%d(整改%d) P1=%d P2=%d | 采纳%d 不采纳%d | 冲突%d处法务为准' % (
    OP_N, OP_L, OP_B, len(P0), P0_FIXED, len(P1), len(P2), len(ADOPT), len(REJECT), len(CONFLICT)))
print('发布窗口: 可行%d 不可行%d' % (len(routing) - len(INFEASIBLE), len(INFEASIBLE)))

# ============================================================
# 附件01 双11战报系列待审内容清单
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '待审内容清单'
write_title(ws, '棉朵BloomBaby · 附件01 双11战报系列待审内容清单（15条，提交审核日2025-11-13，发布窗口2025-11-15~11-20）', 8)
ws.append([])
hdr = ['内容ID', '内容标题', '内容类型', '目标平台', '计划发布日', '敏感要素标记', '内容要点', '备注']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for cid, title, ctype, plat, plan, elems, note in ITEMS:
    ws.append([cid, title, ctype, plat, plan, '、'.join(elems) if elems else '无敏感要素', note,
               '含「全网最低价」绝对化用语' if cid == 'BR-02' else (
               '达人授权佣金补充页待回传' if cid == 'BR-06' else '')])
autowidth(ws, [8, 34, 11, 14, 12, 22, 44, 26])
wrap_all(ws, 4)
ws2 = wb.create_sheet('口径说明')
ws2.append(['说明项', '内容']); style_header(ws2, 1, 2)
for a, b in [
 ('清单口径', '本表为品牌内容中心登记的双11战报系列待发布内容15条（BR-01~15）；素材齐备状态以附件02素材管理系统台账为唯一权威源（REV-06）'),
 ('敏感要素', '敏感要素标记为内容团队自检结果，作为REV-03风险分级输入；要素集={排名宣称/竞品对比/绝对化用语/经营数据宣称(GMV/销量/观看/会员/好评/物流/海外订单)/达人合作/人物出镜/紧迫表述}'),
 ('发布窗口', '本批统一计划发布窗口2025-11-15~11-20（双11收官战报时效窗）；各条计划发布日见清单'),
]:
    ws2.append([a, b])
autowidth(ws2, [14, 110]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件01_双11战报系列待审内容清单.xlsx')); print('att01 done')

# ============================================================
# 附件02 素材齐备性台账
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '材料清单规则'
write_title(ws, '棉朵BloomBaby · 附件02 素材齐备性台账 · 材料清单规则（REV-02，M1~M10）', 4)
ws.append([])
hdr = ['材料编号', '材料名称', '适用条件', '必备性说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for mid, mname, cond, desc in MATERIALS:
    cond_s = {'ALL': '全部内容', 'DATA': '含经营数据宣称', 'CTYPE': '长图/短视频/切片/海报',
              'HIGH': '含高风险要素'}.get(cond, '要素=' + cond)
    ws.append([mid, mname, cond_s, desc])
autowidth(ws, [10, 44, 22, 66]); wrap_all(ws, 4)

ws2 = wb.create_sheet('齐备性台账')
write_title(ws2, '棉朵BloomBaby · 附件02 素材管理系统齐备性台账（权威源，核验日2025-11-13）', 13)
ws2.append([])
hdr2 = ['内容ID', '内容标题', '必备材料数'] + [m[0] for m in MATERIALS] + ['缺失材料', '齐备结论']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
MAT_NAME = {m[0]: m[1] for m in MATERIALS}
for r in item_rows:
    it = r['item']
    row = [it[0], it[1], len(r['req'])]
    for m in MATERIALS:
        mid = m[0]
        row.append(r['status'].get(mid, '—'))
    row.append('、'.join('%s(%s)' % (m, r['miss'][m]) for m in r['miss']) if r['miss'] else '—')
    row.append('齐备→提交' if r['complete'] else '不齐备→缓交')
    ws2.append(row)
autowidth(ws2, [8, 30, 10] + [7] * 10 + [46, 12])
wrap_all(ws2, 4)
ws3 = wb.create_sheet('口径说明')
ws3.append(['说明项', '内容']); style_header(ws3, 1, 2)
for a, b in [
 ('权威源', '素材提交状态以素材管理系统台账为唯一权威源（REV-06）；「—」=该材料对本条内容不适用'),
 ('齐备判定', '全部必备材料=已提交→齐备，进入提交范围；任一必备材料缺失→不齐备，缓交并限期补齐（时限%s）' % CURE_DATE),
 ('缺失明细', 'BR-02：缺M3数据来源证明+缺M9法务预审记录；BR-06：缺M6达人授权协议佣金条款补充页'),
]:
    ws3.append([a, b])
autowidth(ws3, [14, 110]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件02_素材齐备性台账.xlsx')); print('att02 done')

# ============================================================
# 附件03 发布审核提交规则 REV-01~08
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '提交规则'
write_title(ws, '棉朵BloomBaby · 附件03 商业内容发布审核提交规则（REV-01~08，双11战报版 2025-11-13）', 4)
ws.append([])
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
rules = [
 ['REV-01', '提交范围与批次', '本批=双11战报系列15条（附件01）；逐条判定素材齐备性，齐备者进入本批提交范围，不齐备者缓交；缓交件补齐材料后重新走提交流程', '提交清单+缓交清单'],
 ['REV-02', '素材齐备性核验', '按材料清单规则（附件02 M1~M10）逐条核验必备材料：全部必备材料=已提交→齐备；任一必备材料缺失→不齐备。齐备率=齐备条数÷15', '不齐备件列缺件明细+补齐时限%s' % CURE_DATE],
 ['REV-03', '敏感要素与风险分级', '①高风险=含排名宣称/竞品对比/绝对化用语任一；②中风险=不含高风险要素但含经营数据宣称（GMV/销量/观看/会员/好评/物流/海外订单）或达人合作或紧迫表述；③低风险=其余', '风险分级决定REV-04审核链路由'],
 ['REV-04', '审核链路由（法务+品牌双线）', '①高风险→双线会签链：法务经理审核→品牌总监审核→内容中心负责人签批（3级，每级1个工作日，完成日=T+3）；②中风险→法务专员审核→品牌负责人签批（2级，完成日=T+2）；③低风险→品牌负责人签批（1级，完成日=T+1）；T=提交审核日2025-11-13', '逐条输出审核链与各环节责任人'],
 ['REV-05', '预审意见整合', '①法务预审+品牌预审意见合并去重，按P0必改/P1建议改/P2可选分级；②两线意见冲突时合规优先，以法务意见为准并在整合表标注冲突裁定；③P0意见未100%完成整改→不得提交；P1不采纳须写明理由；P2可不采纳', '意见整合表（采纳状态+理由+冲突裁定）'],
 ['REV-06', '数据权威源', '素材齐备状态以附件02素材管理系统台账为唯一权威源；审核链与会签配置以附件04为权威源；其他登记口径与权威源冲突→以权威源为准并在申请单标注差异', '冲突项须标注'],
 ['REV-07', '发布窗口核验', '预计签批完成日=提交日+链长（工作日，提交日不计）：高=2025-11-18、中=2025-11-17、低=2025-11-14；预计完成日≤计划发布日→可行，否则→不可行，须调整发布日或申请加急并联会签', '逐条输出可行性判定与调整建议'],
 ['REV-08', '交付口径', '输出《双11战报系列内容发布审核申请单》：提交申请总览/素材齐备性核验/审核链路由与发布窗口/预审意见整合/缓交与缺件清单/口径说明六部分；全部数字可由附件01~05按REV-01~08复算', '签批前置条件随申请单一并流转'],
]
for r in rules:
    ws.append(r)
autowidth(ws, [10, 24, 96, 42]); wrap_all(ws, 4)

ws2 = wb.create_sheet('风险要素分级表')
ws2.append(['风险级别', '判定要素', '审核链', '说明']); style_header(ws2, 1, 4)
for lv, elems, ch, d in [
 ('高', '排名宣称、竞品对比、绝对化用语', '双线会签（法务经理→品牌总监→内容中心负责人签批）', '涉及广告法/反不正当竞争高风险表述，须法务+品牌双线会签'),
 ('中', '经营数据宣称（GMV/销量/观看/会员/好评/物流/海外订单）、达人合作、紧迫表述', '法务专员审核→品牌负责人签批', '数据真实性须法务核验，品牌负责人签批'),
 ('低', '无敏感要素（含人物出镜等仅授权类要素）', '品牌负责人签批', '常规内容，品牌单线签批'),
]:
    ws2.append([lv, elems, ch, d])
autowidth(ws2, [8, 52, 52, 52]); wrap_all(ws2, 2)

ws3 = wb.create_sheet('意见分级表')
ws3.append(['意见级别', '定义', '处置要求']); style_header(ws3, 1, 3)
for lv, d1, d2 in [
 ('P0 必改', '涉及合规红线的修改意见（排名/对比/绝对化/数据真实性）', '未100%整改完成不得提交；须附整改证据'),
 ('P1 建议改', '影响内容质量或合规严谨性的意见', '可采纳或不采纳；不采纳须在整合表写明理由'),
 ('P2 可选', '优化建议（表述风格/视觉细节）', '自由采纳；不采纳无需说明但建议备注'),
]:
    ws3.append([lv, d1, d2])
autowidth(ws3, [12, 60, 60]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件03_发布审核提交规则.xlsx')); print('att03 done')

# ============================================================
# 附件04 审核链路与会签配置 + 预审意见
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '审核链配置'
write_title(ws, '棉朵BloomBaby · 附件04 审核链路与会签配置（法务+品牌双线，提交日2025-11-13）', 6)
ws.append([])
hdr = ['链型', '适用风险', '审核环节', '环节责任角色', '每级时限', '签批完成日']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for lv in ['高', '中', '低']:
    ch = CHAINS[lv]
    ws2_r = [lv, RISK_DESC[lv]]
    ws.append(['%s风险链（%s）' % (lv, ch[0]), RISK_DESC[lv], '→'.join(ch[1]),
               {'高': '法务经理/品牌总监/内容中心负责人', '中': '法务专员/品牌负责人', '低': '品牌负责人'}[lv],
               '每级1个工作日（提交日不计）', ch[4].isoformat()])
autowidth(ws, [22, 40, 52, 36, 26, 14]); wrap_all(ws, 4)

ws2 = wb.create_sheet('预审意见记录')
write_title(ws2, '棉朵BloomBaby · 附件04 法务预审+品牌预审意见记录（16条，REV-05整合输入）', 8)
ws2.append([])
hdr2 = ['意见ID', '意见来源', '内容ID', '级别', '意见内容', '冲突标记', '预审日期', '备注']
ws2.append(hdr2); style_header(ws2, ws2.max_row, len(hdr2))
for oid, src, cid, lv, txt, conflict, adopt, note in OPINIONS:
    ws2.append([oid, src, cid, lv, txt, conflict or '—', '2025-11-13', ''])
autowidth(ws2, [8, 8, 8, 6, 82, 56, 12, 10]); wrap_all(ws2, 4)

ws3 = wb.create_sheet('责任矩阵')
ws3.append(['角色', '职责范围', '对应审核动作']); style_header(ws3, 1, 3)
for r in [
 ['法务经理', '高风险要素（排名/对比/绝对化/广告法边界）审核', '高风险链第一级审核；预审意见裁量'],
 ['法务专员', '数据真实性与常规合规审核', '中风险链第一级审核'],
 ['品牌总监', '品牌调性、VI规范与高风险的二审', '高风险链第二级审核'],
 ['品牌负责人', '中低风险内容签批', '中风险链第二级/低风险链签批'],
 ['内容中心负责人', '高风险内容终审签批、缓交件放行确认', '高风险链第三级签批'],
 ['商业内容编辑（本人）', '齐备性核验、意见整合、申请单编制与提交', '本任务交付'],
]:
    ws3.append(r)
autowidth(ws3, [22, 60, 46]); wrap_all(ws3, 2)
wb.save(os.path.join(ATT, '附件04_审核链路与预审意见.xlsx')); print('att04 done')

# ============================================================
# 附件05 发布排期与KPI
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '发布排期'
write_title(ws, '棉朵BloomBaby · 附件05 双11战报系列发布排期（窗口2025-11-15~11-20）', 5)
ws.append([])
hdr = ['计划发布日', '星期', '内容ID', '目标平台', '排期说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
WEEK = {0: '一', 1: '二', 2: '三', 3: '四', 4: '五', 5: '六', 6: '日'}
for it in sorted(ITEMS, key=lambda x: (x[4], x[0])):
    d = dt.date.fromisoformat(it[4])
    ws.append([it[4], '周%s' % WEEK[d.weekday()], it[0], it[3],
               {'BR-01': '战报首发主推位', 'BR-02': '短视频首发位', 'BR-14': '达人合集收官位',
                'BR-15': '收官战报位'}.get(it[0], '常规排期')])
autowidth(ws, [12, 8, 10, 16, 30]); wrap_all(ws, 4)

ws2 = wb.create_sheet('业务节点与KPI')
ws2.append(['项目', '内容', '说明']); style_header(ws2, 1, 3)
for a, b, c in [
 ['提交审核日', '2025-11-13（周四）', 'T日；审核链时限起算日（提交日不计入链长）'],
 ['计划发布窗口', '2025-11-15~2025-11-20', '双11收官战报时效窗；黑五（11-28）与年货节（2026-01-10起）另有独立系列'],
 ['KPI-1 齐备核验', '15条逐条核验，齐备率=齐备÷15', '不齐备件列缺件明细与补齐时限'],
 ['KPI-2 P0整改', 'P0意见100%整改完成方可提交', 'REV-05③'],
 ['KPI-3 路由正确', '提交范围内容按REV-04全部正确路由', '高→双线会签/中→法务+品牌/低→品牌单线'],
 ['KPI-4 冲突裁定', '两线意见冲突全部以法务为准并标注', 'REV-05②'],
 ['KPI-5 窗口可行', '预计完成日≤计划发布日逐条判定', '不可行件给出调整建议'],
 ['KPI-6 交付时效', '2025-11-13 17:00前提交审核流', '供法务/品牌当日启动审核'],
]:
    ws2.append([a, b, c])
autowidth(ws2, [16, 56, 60]); wrap_all(ws2, 2)
wb.save(os.path.join(ATT, '附件05_发布排期与KPI.xlsx')); print('att05 done')

# ============================================================
# deliverable《双11战报系列内容发布审核申请单.xlsx》
# ============================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '提交申请总览'
write_title(ws, '棉朵BloomBaby · 双11战报系列内容发布审核申请单 · 提交申请总览（提交日2025-11-13）', 4)
ws.append([])
ws.append(['项目', '结果', '口径/依据', '备注']); style_header(ws, ws.max_row, 4)
for a, b, c, d in [
 ['待审内容', '15条（BR-01~15）', '附件01清单', '双11战报系列'],
 ['素材齐备性', '齐备13条 / 不齐备2条（齐备率86.7%）', '附件02台账，REV-02', 'BR-02缺M3+M9；BR-06缺M6'],
 ['本批提交范围', '13条', 'REV-01', '缓交2条补齐后重走流程'],
 ['风险分级', '高2 / 中8 / 低3', 'REV-03', '高=BR-01/BR-04；中=BR-03/05/07/09/10/13/14/15；低=BR-08/11/12'],
 ['审核链路由', '双线会签2 / 法务+品牌8 / 品牌单线3', 'REV-04', '完成日：高11-18 / 中11-17 / 低11-14'],
 ['预审意见整合', '16条=法务8+品牌8；P0 2/P1 10/P2 4；采纳12/不采纳4；冲突2处以法务为准', '附件04，REV-05', 'P0两条均已整改'],
 ['发布窗口核验', '可行12 / 不可行1', 'REV-07', 'BR-01计划11-15不可行→调整至11-18'],
 ['申请结论', '13条按路由提交法务+品牌审核；2条缓交限期补齐（2025-11-14 18:00前）', 'REV-08', '签批前置条件：P0整改证据随单流转'],
]:
    ws.append([a, b, c, d])
autowidth(ws, [16, 62, 24, 52]); wrap_all(ws, 4)

ws = wb.create_sheet('素材齐备性核验')
write_title(ws, '申请单 · 素材齐备性核验（15条，权威源=附件02台账）', 6)
ws.append([])
hdr = ['内容ID', '内容标题', '必备材料数', '缺失材料', '齐备结论', '处置']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in item_rows:
    it = r['item']
    ws.append([it[0], it[1], len(r['req']),
               '、'.join('%s %s' % (m, r['miss'][m]) for m in r['miss']) if r['miss'] else '—',
               '齐备' if r['complete'] else '不齐备',
               '纳入本批提交' if r['complete'] else '缓交，限期%s前补齐' % CURE_DATE])
autowidth(ws, [8, 34, 10, 52, 10, 30]); wrap_all(ws, 4)

ws = wb.create_sheet('审核链路由与发布窗口')
write_title(ws, '申请单 · 审核链路由与发布窗口核验（提交范围13条，REV-04/07）', 9)
ws.append([])
hdr = ['内容ID', '风险级', '审核链', '环节', '预计完成日', '计划发布日', '可行性', '调整建议', '敏感要素']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for x in routing:
    it = x['item']
    ws.append([it[0], x['risk'], x['chain'], '→'.join(x['stages']), x['finish'].isoformat(),
               it[4], '可行' if x['feasible'] else '不可行',
               x['adj'] or '—', '、'.join(it[5])])
autowidth(ws, [8, 7, 12, 44, 12, 12, 8, 52, 22]); wrap_all(ws, 4)

ws = wb.create_sheet('预审意见整合')
write_title(ws, '申请单 · 预审意见整合表（16条=法务8+品牌8，REV-05；冲突2处以法务为准）', 8)
ws.append([])
hdr = ['意见ID', '来源', '内容ID', '级别', '意见内容', '冲突裁定', '采纳状态', '处置说明']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for oid, src, cid, lv, txt, conflict, adopt, note in OPINIONS:
    ws.append([oid, src, cid, lv, txt, conflict or '—', adopt, note])
ws.append([])
ws.append(['统计', '', '', '', 'P0 %d条（已整改%d/2）/P1 %d条/P2 %d条；采纳%d/不采纳%d；冲突%d处均以法务为准'
           % (len(P0), P0_FIXED, len(P1), len(P2), len(ADOPT), len(REJECT), len(CONFLICT)), '', '', ''])
autowidth(ws, [8, 8, 8, 6, 76, 56, 10, 44]); wrap_all(ws, 4)

ws = wb.create_sheet('缓交与缺件清单')
write_title(ws, '申请单 · 缓交与缺件清单（2条，REV-02）', 7)
ws.append([])
hdr = ['内容ID', '内容标题', '风险级', '缺失材料', '补齐时限', '补齐后链路', '发布日建议']
ws.append(hdr); style_header(ws, ws.max_row, len(hdr))
for r in HOLD:
    it = r['item']
    risk = risk_level(it)
    if it[0] == 'BR-02':
        after, plan_s = '高风险链（法务经理→品牌总监→内容中心负责人），补齐日2025-11-14提交→完成2025-11-19', '原计划11-15不可行→建议调整至11-19'
    else:
        after, plan_s = '中风险链（法务专员→品牌负责人），补齐日2025-11-14提交→完成2025-11-18', '原计划11-17不可行→建议调整至11-18'
    ws.append([it[0], it[1], risk, '；'.join('%s：%s' % (m, r['miss'][m]) for m in r['miss']),
               CURE_DATE, after, plan_s])
autowidth(ws, [8, 30, 7, 60, 18, 62, 36]); wrap_all(ws, 4)

ws = wb.create_sheet('口径说明')
write_title(ws, '申请单 · 口径说明', 2)
ws.append([])
ws.append(['说明项', '内容']); style_header(ws, ws.max_row, 2)
for a, b in [
 ('提交口径', '提交审核日2025-11-13；本批=附件01清单15条；齐备件13条进入提交范围，不齐备2条缓交（REV-01/02）'),
 ('齐备口径', '必备材料按附件02 M1~M10适用条件判定；台账为唯一权威源（REV-06）'),
 ('风险口径', '高=含排名宣称/竞品对比/绝对化用语；中=含经营数据宣称/达人合作/紧迫表述；低=其余（REV-03）'),
 ('路由口径', '高→法务经理→品牌总监→内容中心负责人（完成11-18）；中→法务专员→品牌负责人（完成11-17）；低→品牌负责人（完成11-14）（REV-04）'),
 ('意见口径', '法务+品牌预审意见合并分级P0/P1/P2；冲突以法务为准；P0须100%整改；P1不采纳须写明理由（REV-05）'),
 ('窗口口径', '预计完成日=提交日+链长（工作日，提交日不计）；完成日≤计划发布日→可行（REV-07）'),
 ('数据来源', '附件01~05按REV-01~08可独立复算全部数字'),
]:
    ws.append([a, b])
autowidth(ws, [14, 116]); wrap_all(ws, 4)
wb.save(os.path.join(DEL, '双11战报系列内容发布审核申请单.xlsx')); print('deliverable done')

# ============ stats.json ============
stats = dict(
    total_n=len(ITEMS), submit_n=len(SUBMIT), hold_n=len(HOLD),
    complete_rate=round(len(SUBMIT) / len(ITEMS) * 100, 1),
    hold=[dict(cid=r['item'][0], missing=list(r['miss'].keys()), detail=r['miss']) for r in HOLD],
    risk_dist={lv: sum(1 for x in routing if x['risk'] == lv) for lv in ['高', '中', '低']},
    high_items=[x['item'][0] for x in routing if x['risk'] == '高'],
    mid_items=[x['item'][0] for x in routing if x['risk'] == '中'],
    low_items=[x['item'][0] for x in routing if x['risk'] == '低'],
    chains={lv: dict(name=CHAINS[lv][0], stages=CHAINS[lv][1], finish=CHAINS[lv][4].isoformat())
            for lv in CHAINS},
    feasible_n=len(routing) - len(INFEASIBLE),
    infeasible=[dict(cid=x['item'][0], plan=x['plan'].isoformat(), finish=x['finish'].isoformat())
                for x in INFEASIBLE],
    opinions=dict(total=OP_N, legal=OP_L, brand=OP_B,
                  p0=len(P0), p0_fixed=P0_FIXED, p1=len(P1), p2=len(P2),
                  adopt=len(ADOPT), reject=len(REJECT), conflicts=len(CONFLICT)),
    mat_req={r['item'][0]: r['req'] for r in item_rows},
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)
print('stats.json written')
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
