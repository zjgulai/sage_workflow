#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057304764534563 · 商业合同与争议工作流/生成合同修改建议
场景：棉朵BloomBaby供应链中心收到3PL物流商SwiftLogistics《仓储物流服务协议》
修订稿（13条），法务须对照《合同审查立场书》逐条给出修改建议
（坚持我方/折中/接受对方/新增条款）+建议条款文本+谈判理由+优先级。
产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = '/Users/pray/project/xpert/answers/7705057304764534563'
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

ASOF = '2025-11-01'
HDR_FILL = PatternFill('solid', fgColor='1F4E78')
HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13)
NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')] * 4)
WRAP = Alignment(wrap_text=True, vertical='top')
HIGH_FILL = PatternFill('solid', fgColor='FCE4D6')
MID_FILL = PatternFill('solid', fgColor='FFF2CC')
LOW_FILL = PatternFill('solid', fgColor='E2EFDA')


def sheet(ws, title, notes, headers, rows, widths, mark_col=None, mark_map=None):
    ws.cell(1, 1, title).font = TITLE_FONT
    r = 2
    for n in notes:
        ws.cell(r, 1, n).font = NOTE_FONT
        r += 1
    r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for i, row in enumerate(rows, 1):
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, (int, float)) and not isinstance(v, bool) and abs(v) >= 1000:
                c.number_format = '#,##0'
        if mark_col and mark_map:
            m = mark_map.get(i)
            fill = {'高': HIGH_FILL, '中': MID_FILL, '低': LOW_FILL}.get(m)
            if fill:
                ws.cell(r, mark_col).fill = fill
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(5, 1)
    return r


# ============================================================
# 13条条款：对方修订稿(附件01) vs 我方立场书(附件02)
# adv_type: 坚持我方/折中/接受对方/新增条款
# ============================================================
CLAUSES = [
    dict(cid='CL-01', name='履约SLA与时效',
         counter='履约率承诺≥97%，妥投时效72h（核心城市）/96h（偏远地区）',
         counter_note='对方称97%为行业通行水平，拒绝承诺99.5%',
         stance='必须条款', our_std='履约率≥99.5%；妥投时效48h（核心城市）/72h（偏远地区）；连续两月不达标按日万分之五扣款',
         concede='无可让步空间，履约率是服务核心承诺',
         adv='坚持我方', prio='高',
         reason='对方97%履约率与48h时效均低于我方底线，双11大促期间履约波动将直接影响发货时效与平台绩效'),
    dict(cid='CL-02', name='赔偿责任上限',
         counter='因对方原因造成我方损失的，赔偿上限为合同金额的3倍',
         counter_note='对方称3倍为其保险覆盖上限',
         stance='必须条款', our_std='赔偿上限≤合同金额1倍；货损/丢件按货值全额赔付；数据泄露与质量事故另设专项赔偿不受上限约束',
         concede='可谈至1.5倍为极限，不接受≥2倍',
         adv='坚持我方', prio='高',
         reason='对方3倍赔偿上限虽看似有利我方方向，但立场书明确赔偿敞口≤1倍为红线（对等原则+历史盘点索赔拖延教训）；且丢件全额赔付条款已覆盖实际损失场景'),
    dict(cid='CL-03', name='逾期交付违约金',
         counter='逾期交付按日万分之五赔付，累计不超过合同金额10%',
         counter_note='对方称日万分之五已高于市场均值',
         stance='可让步条款', our_std='逾期按日万分之八赔付，累计封顶15%合同金额',
         concede='可接受区间：日万分之六~八、封顶10%~15%',
         adv='折中', prio='高',
         suggest='逾期交付按日万分之六赔付，累计不超过合同金额12%（折中文本）',
         reason='对方日万分之五低于可接受下限日万分之六，按区间下限折中为日万分之六/封顶12%，兼顾约束力与成交概率'),
    dict(cid='CL-04', name='服务价格与调价机制',
         counter='服务费按年度CPI+3%自动上调，无需另行协商',
         counter_note='对方称自动调价条款行业惯例',
         stance='必须条款', our_std='年度调价幅度≤5%，须提前60天书面通知；超5%部分须双方书面协商一致；CPI数据以国家统计局公布为准',
         concede='调价上限可谈至6%，通知期不得低于45天',
         adv='坚持我方', prio='高',
         reason='CPI+3%自动上调无上限且无需协商，我方成本不可控；2024年调价争议教训要求调价必须有上限+通知+协商三要件'),
    dict(cid='CL-05', name='付款账期',
         counter='服务验收合格后OA90天付款',
         counter_note='对方称90天为其标准账期',
         stance='可让步条款', our_std='验收合格后OA60天付款',
         concede='可接受区间：OA60~OA75天',
         adv='折中', prio='中',
         suggest='验收合格后OA75天付款（折中文本）',
         reason='对方OA90超出可接受上限OA75，按区间上限折中为OA75天，较我方标准让步15天换取其他条款让步空间'),
    dict(cid='CL-06', name='数据安全与信息保护',
         counter='删除我方模板第6条数据安全条款，仅保留"双方应遵守相关法律法规"',
         counter_note='对方称数据安全由其内部制度管理无需合同约定',
         stance='必须条款', our_std='订单数据传输全程加密（TLS1.2及以上）；数据泄露须在24小时内书面通知；业务数据不出境、不用于对方其他客户；合同终止后30天内销毁全部数据并出具证明',
         concede='通知时限可谈至48小时，其他要件无让步',
         adv='坚持我方', prio='高',
         reason='对方删除数据安全条款实质剥夺我方数据保护救济；2023年行业3PL数据泄露事件为直接教训，数据要件为红线'),
    dict(cid='CL-07', name='知识产权归属',
         counter='服务过程中产生的系统界面、报表模板、数据产品IP归对方所有',
         counter_note='对方称服务成果归服务提供方是行业惯例',
         stance='可让步条款', our_std='服务交付成果（定制报表/系统界面/数据产品）IP归我方所有；对方原有底层技术与通用工具IP归对方',
         concede='可接受：交付成果IP归我方或共有均可；对方自有底层技术IP除外',
         adv='折中', prio='中',
         suggest='服务交付成果IP归棉朵BloomBaby所有；对方原有底层技术、通用工具及其改进IP归对方所有（折中文本）',
         reason='对方主张全部IP归对方超出可接受边界（交付成果须归我方）；折中方案承认对方底层技术IP但保住交付成果归属'),
    dict(cid='CL-08', name='保密条款',
         counter='保密期限5年（优于我方模板3年）',
         counter_note='对方主动提高保密期至5年',
         stance='可让步条款', our_std='保密期限≥3年，范围含商业秘密/客户数据/价格体系',
         concede='保密期≥3年即可，长于3年对我方有利可接受',
         adv='接受对方修订', prio='低',
         suggest='保密期限5年，范围含商业秘密/客户数据/价格体系（接受对方修订文本）',
         reason='对方保密期5年严于我方标准3年且方向对我方有利，落在可接受区间内，建议接受'),
    dict(cid='CL-09', name='争议解决',
         counter='由对方所在地（深圳市）人民法院管辖',
         counter_note='对方称深圳法院方便其应诉',
         stance='必须条款', our_std='提交杭州仲裁委员会仲裁，仲裁地杭州',
         concede='可接受新加坡/香港中立仲裁，必须条款底线是不接受对方所在地法院',
         adv='坚持我方', prio='高',
         reason='对方所在地法院管辖意味着我方异地应诉、适用对方属地规则；公司标准为杭州仲裁委或中立仲裁，对方所在地法院不可接受'),
    dict(cid='CL-10', name='单方终止权',
         counter='对方有权随时单方终止本协议，提前30天通知我方，无需承担任何赔偿责任',
         counter_note='对方称服务行业需保留灵活退出权',
         stance='必须条款', our_std='单方终止权双方对等；任一方违约致合同目的不能实现的，守约方有权解除并索赔；无责终止须提前60天通知并按实际履约量结算',
         concede='通知期可谈至45天，终止权对等为底线',
         adv='坚持我方', prio='高',
         reason='对方单方无责终止权在双11旺季场景下可致断供风险（2024年物流商单方终止事件教训）；终止权对等是底线'),
    dict(cid='CL-11', name='保险要求',
         counter='删除我方模板第11条保险条款',
         counter_note='对方称其已投保无需合同重复约定',
         stance='必须条款', our_std='对方须投保货运险（保额不低于货值110%）与公众责任险（每次事故限额不低于100万美元），并在签约后10日内提供保单副本',
         concede='保额可谈至货值100%/责任险50万美元为下限',
         adv='坚持我方', prio='中',
         reason='货运险与责任险是货损索赔的直接保障，删除保险条款后CL-02赔偿承诺缺乏履约保障；保单副本提供义务须保留'),
    dict(cid='CL-12', name='自动续约条款',
         counter='合同期满自动续约12个月，须提前90天书面通知方可终止',
         counter_note='对方称90天通知期为其排产计划需要',
         stance='可让步条款', our_std='自动续约须提前30天书面通知可终止；续约价格重新协商',
         concede='可接受区间：通知期30~60天',
         adv='折中', prio='低',
         suggest='合同期满自动续约12个月，须提前60天书面通知方可终止，续约价格重新协商（折中文本）',
         reason='对方90天通知期超出可接受上限60天，按上限折中为60天；自动续约本身可接受但须保留价格重议机制'),
    dict(cid='CL-13', name='旺季人力保障（新增条款）',
         counter='对方修订稿未涉及旺季人力安排',
         counter_note='对方稿全文无旺季保障条款',
         stance='必须条款（新增）', our_std='双11及年货节旺季（11月1日-12月10日、次年1月10日-2月17日）日均出库人力≥300人；临时用工占比≤40%；旺季产能不足须提前15天书面告知并提供替代方案',
         concede='人力指标可谈至日均250人为下限',
         adv='新增条款', prio='高',
         reason='对方稿缺失旺季人力保障条款；2022年旺季人力不足导致发货延误教训要求将产能保障写入合同，属必备新增条款'),
]

# ============================================================
# 附件01 对方修订稿条款清单
# ============================================================
h1 = ['条款编号', '条款名称', '对方修订文本（摘要）', '对方修订说明']
rows1 = [[c['cid'], c['name'], c['counter'], c['counter_note']] for c in CLAUSES]
wb = Workbook(); ws = wb.active; ws.title = '对方修订稿条款'
sheet(ws, '棉朵BloomBaby · 附件01 合作方合同修订稿条款清单（SwiftLogistics，13条）',
      ['口径说明：①本表为对方（深圳SwiftLogistics）对我方《仓储物流服务协议》模板的修订稿，逐条摘录对方修订文本与说明；②"对方修订文本"为对方稿要点摘要，完整条款以对方合同文本为准；③对方未涉及的条款以"未涉及"标注。'],
      h1, rows1, [10, 18, 60, 40])
wb.save(os.path.join(ATT, '附件01_合作方合同修订稿条款清单.xlsx'))

# ============================================================
# 附件02 我方合同审查立场书
# ============================================================
wb = Workbook()
ws = wb.active; ws.title = '使用说明'
use_rows = [
    ['审查对象', 'SwiftLogistics《仓储物流服务协议》修订稿（附件01，13条）'],
    ['审查基准', '我方《合同审查立场书》（本表）+《我方标准合同模板关键条款》（附件03）'],
    ['立场类型定义', '必须条款=红线条款，对方触碰即坚持我方标准文本；可让步条款=有谈判空间，按可接受区间判定接受/折中；禁止条款=对方稿出现即删除'],
    ['建议类型判定规则', '①必须条款被触碰→建议类型=坚持我方，建议文本=立场书"我方标准条款文本"；②可让步条款对方值落在可接受区间内→接受对方修订；③可让步条款对方值超出可接受区间→折中，建议文本=立场书"折中建议文本"；④对方稿缺失必备条款→新增条款，建议文本=立场书"我方标准条款文本"'],
    ['优先级口径', '高=影响履约/资金安全/数据/IP/退出机制的核心条款；中=成本与保障类重要条款；低=程序性与边缘条款'],
    ['商务约束', '协议须2025-11-15前签署（双11备货），详见附件05谈判约束；让步顺序建议：先让CL-05账期与CL-12续约通知期，守住CL-01/02/04/06/09/10/13'],
]
sheet(ws, '棉朵BloomBaby · 附件02 合同审查立场书 · 使用说明',
      [], ['项目', '说明'], use_rows, [22, 110])
ws2 = wb.create_sheet('审查立场')
h2 = ['条款编号', '条款名称', '立场类型', '我方标准条款文本', '可让步边界/折中建议', '谈判要点']
rows2 = []
for c in CLAUSES:
    boundary = c['concede']
    if c['adv'] == '折中':
        boundary += '；折中建议文本：' + c['suggest']
    rows2.append([c['cid'], c['name'], c['stance'], c['our_std'], boundary, c['reason']])
sheet(ws2, '棉朵BloomBaby · 附件02 合同审查立场书（13条，2025-11-01版）',
      ['口径说明：①"我方标准条款文本"为我方底线条款表述；②"可让步边界"列明可接受区间与折中建议文本（若有）；③立场类型判定建议类型的规则见"使用说明"工作表。'],
      h2, rows2, [10, 18, 14, 66, 50, 60])
wb.save(os.path.join(ATT, '附件02_合同审查立场书.xlsx'))

# ============================================================
# 附件03 我方标准合同模板关键条款
# ============================================================
h3 = ['条款编号', '条款名称', '我方模板原文条款（要点）']
rows3 = [
    ['TPL-01', '服务范围与SLA', '乙方负责宁波保税仓仓储、杭州/上海分拨及北美尾程配送；履约率≥99.5%，妥投48h/72h'],
    ['TPL-02', '价格与费用', '仓租按 pallet-day 计费，操作费按件计费；年度调价≤5%且提前60天书面通知'],
    ['TPL-03', '付款条款', '月结，验收合格后OA60天付款；争议部分可暂缓支付无争议部分'],
    ['TPL-04', '履约与违约', '逾期交付日万分之八赔付封顶15%；连续两月履约率<99.5%甲方有权解约'],
    ['TPL-05', '质量与货损', '丢件/货损按货值全额赔付；盘点差异>0.5%部分全额赔付'],
    ['TPL-06', '数据安全', '订单数据TLS1.2+加密传输；泄露24h通知；数据不出境；终止后30天销毁并出具证明'],
    ['TPL-07', '知识产权', '定制开发成果IP归甲方；乙方原有底层技术IP归乙方'],
    ['TPL-08', '保密', '保密期3年，范围含商业秘密/客户数据/价格体系'],
    ['TPL-09', '争议解决', '杭州仲裁委员会仲裁，仲裁地杭州'],
    ['TPL-10', '合同期限与终止', '期限12个月；单方终止权对等；无责终止提前60天通知按实际履约结算'],
    ['TPL-11', '保险', '乙方投保货运险（≥货值110%）与公众责任险（≥$1M/次），签约后10日内提供保单'],
    ['TPL-12', '旺季保障', '双11及年货节旺季日均出库人力≥300人，临时用工≤40%，产能不足提前15天书面告知'],
]
wb = Workbook(); ws = wb.active; ws.title = '标准模板条款'
sheet(ws, '棉朵BloomBaby · 附件03 我方标准合同模板关键条款（《仓储物流服务协议》模板，2025-10版）',
      ['口径说明：①本表为我方模板原文要点，与立场书（附件02）配套：立场书给出审查立场与可让步边界，本表给出模板原文表述；②对方修订稿与本表的差异即为修订点。'],
      h3, rows3, [10, 18, 100])
wb.save(os.path.join(ATT, '附件03_我方标准合同模板关键条款.xlsx'))

# ============================================================
# 附件04 历史合同争议与教训
# ============================================================
h4 = ['事件编号', '发生年份', '事件类型', '事件描述', '损失/影响', '对应条款']
rows4 = [
    ['DIS-2022-01', '2022', '旺季人力不足', '双11期间3PL临时用工超60%且日均人力不足200人，出库延误3天，大促GMV损失约15%', 'GMV损失约$18万+平台绩效扣分', 'CL-13旺季人力保障'],
    ['DIS-2023-01', '2023', '数据泄露', '某3PL订单数据泄露给竞品客服外包商，用户地址信息被滥用', '用户投诉47起+法务整改成本$4万', 'CL-06数据安全'],
    ['DIS-2023-02', '2023', '盘点索赔拖延', '年末盘点差异1.2%，物流商以"不可抗力"拒赔，索赔谈判拖延5个月', '实际追回仅60%损失', 'CL-02赔偿责任/CL-11保险'],
    ['DIS-2024-01', '2024', '单方终止断供', '物流商以"成本上涨"为由提前30天单方终止，旺季备货期临时切换仓储', '切换成本约$6万+发货延误', 'CL-10单方终止权'],
    ['DIS-2024-02', '2024', '调价争议', '物流商援引"行业惯例"单方面上调服务费8%，我方被动接受后年度成本增加$9万', '年度成本增加$9万', 'CL-04调价机制'],
    ['DIS-2025-01', '2025', '时效不达标', '某仓妥投时效仅92h（承诺72h），未达标扣款条款缺失导致无法索赔', '损失约$3万无法追偿', 'CL-01履约SLA/CL-03违约金'],
]
wb = Workbook(); ws = wb.active; ws.title = '历史争议教训'
sheet(ws, '棉朵BloomBaby · 附件04 历史合同争议与教训（2022-2025）',
      ['口径说明：①本表为公司物流/仓储合同历史争议台账，为立场书各条款"必须/可让步"判定提供现实依据；②"对应条款"列标注与本次13条修订条款的关联，仅供参考不直接构成判定依据。'],
      h4, rows4, [13, 10, 16, 66, 30, 22])
wb.save(os.path.join(ATT, '附件04_历史合同争议与教训.xlsx'))

# ============================================================
# 附件05 商务背景与谈判约束
# ============================================================
h5 = ['项目', '内容']
rows5 = [
    ['合同标的', 'SwiftLogistics为棉朵BloomBaby提供宁波保税仓仓储、杭州/上海分拨及北美尾程配送服务'],
    ['合同规模', '年框服务费约USD 380,000（2025年双11+年货节旺季量）+按件操作费'],
    ['签署时限', '协议须2025-11-15前签署生效，否则双11旺季仓容无法锁定'],
    ['我方底线（红线）', 'CL-01履约率99.5%、CL-02赔偿≤1倍、CL-04调价≤5%+60天通知、CL-06数据安全四要件、CL-09杭州仲裁、CL-10终止权对等、CL-13旺季人力≥300人——任一被触碰即坚持我方文本'],
    ['对方让步空间（商务部摸底）', '赔偿上限可谈至2倍、账期可谈OA75天、续约通知期可谈60天、违约金可谈日万分之六'],
    ['谈判策略建议', '先让CL-05账期（OA75）与CL-12续约通知期（60天）换取对方在CL-01/02/04/06让步；CL-03/CL-07按立场书折中文本直接提出'],
    ['决策链', '修改建议书经法务经理审核后提交供应链中心总监与法务总监会签，再与对方进入第二轮谈判'],
]
wb = Workbook(); ws = wb.active; ws.title = '商务背景与约束'
sheet(ws, '棉朵BloomBaby · 附件05 商务背景与谈判约束（2025-11-01）',
      ['口径说明：①本表为商务谈判背景与约束条件，供修改建议的优先级与谈判理由参考；②"我方底线"与立场书"必须条款"一致；③对方让步空间为商务部与对方非正式沟通结果，仅供谈判参考不构成合同依据。'],
      h5, rows5, [20, 110])
wb.save(os.path.join(ATT, '附件05_商务背景与谈判约束.xlsx'))

# ============================================================
# deliverable：合同修改建议书.xlsx（4表）
# ============================================================
from collections import Counter
adv_cnt = Counter(c['adv'] for c in CLAUSES)
prio_cnt = Counter(c['prio'] for c in CLAUSES)
wb = Workbook()
# 表1 修改建议总表
ws = wb.active; ws.title = '修改建议总表'
rows_d1 = [[c['cid'], c['name'], c['adv'], c['prio'],
            ('坚持我方标准条款' if c['adv'] == '坚持我方' else
             c['suggest'] if c['adv'] == '折中' else
             '接受对方修订文本' if c['adv'] == '接受对方' else '新增我方标准条款'),
            c['reason'][:80] + ('…' if len(c['reason']) > 80 else '')]
           for c in CLAUSES]
sheet(ws, '棉朵BloomBaby · 合同修改建议书（SwiftLogistics《仓储物流服务协议》修订稿，基准日2025-11-01）· 修改建议总表',
      [f"口径说明：①建议类型四档：坚持我方/折中/接受对方/新增条款；②本批13条修订：坚持我方{adv_cnt['坚持我方']}条、折中{adv_cnt['折中']}条、接受对方{adv_cnt['接受对方']}条、新增{adv_cnt['新增条款']}条；③优先级分布：高{prio_cnt['高']}/中{prio_cnt['中']}/低{prio_cnt['低']}。"],
      ['条款编号', '条款名称', '建议类型', '优先级', '建议条款文本（摘要）', '核心理由'],
      rows_d1, [10, 18, 12, 9, 60, 60],
      mark_col=4, mark_map={i + 1: c['prio'] for i, c in enumerate(CLAUSES)})
# 表2 逐条修改建议明细
ws2 = wb.create_sheet('逐条修改建议明细')
rows_d2 = []
for c in CLAUSES:
    sug_text = c.get('suggest') or (c['our_std'] if c['adv'] in ('坚持我方', '新增条款') else c['counter'])
    rows_d2.append([c['cid'], c['name'], c['counter'], c['stance'], c['adv'], sug_text, c['reason'], c['prio']])
sheet(ws2, '棉朵BloomBaby · 合同修改建议书 · 逐条修改建议明细（13条）',
      ['口径说明：①"对方修订内容"列为附件01摘录；②"我方立场"列为附件02立场类型；③"建议条款文本"为最终拟写入合同的条款表述（坚持=我方标准文本/折中=折中文本/接受=对方文本/新增=我方新增文本）；④"谈判理由"说明建议依据。'],
      ['条款编号', '条款名称', '对方修订内容', '我方立场', '建议类型', '建议条款文本', '谈判理由', '优先级'],
      rows_d2, [10, 18, 46, 14, 12, 66, 60, 9],
      mark_col=8, mark_map={i + 1: c['prio'] for i, c in enumerate(CLAUSES)})
# 表3 坚持条款谈判要点
ws3 = wb.create_sheet('坚持条款谈判要点')
must = [c for c in CLAUSES if c['adv'] == '坚持我方']
rows3 = [[c['cid'], c['name'], c['our_std'], c['concede'], c['reason']] for c in must]
sheet(ws3, f'棉朵BloomBaby · 合同修改建议书 · 坚持我方条款谈判要点（{len(must)}条）',
      ['口径说明：①本表汇总7条"坚持我方"条款的底线文本与可让步边界；②谈判中触碰红线即坚持文本，可让步边界内可作第二轮让步空间；③优先级均为高/中。'],
      ['条款编号', '条款名称', '我方底线条款文本', '可让步边界', '坚持理由'],
      rows3, [10, 18, 70, 50, 60])
# 表4 汇总统计
ws4 = wb.create_sheet('汇总统计')
rows_s = [
    ['修订条款总数', len(CLAUSES), '条', '—'],
    ['坚持我方', adv_cnt['坚持我方'], '条', f"{adv_cnt['坚持我方']}/{len(CLAUSES)}={adv_cnt['坚持我方']/len(CLAUSES)*100:.1f}%"],
    ['折中', adv_cnt['折中'], '条', f"{adv_cnt['折中']}/{len(CLAUSES)}={adv_cnt['折中']/len(CLAUSES)*100:.1f}%"],
    ['接受对方修订', adv_cnt['接受对方'], '条', f"{adv_cnt['接受对方']}/{len(CLAUSES)}={adv_cnt['接受对方']/len(CLAUSES)*100:.1f}%"],
    ['新增条款', adv_cnt['新增条款'], '条', f"{adv_cnt['新增条款']}/{len(CLAUSES)}={adv_cnt['新增条款']/len(CLAUSES)*100:.1f}%"],
    ['优先级-高', prio_cnt['高'], '条', f"{prio_cnt['高']}/{len(CLAUSES)}={prio_cnt['高']/len(CLAUSES)*100:.1f}%"],
    ['优先级-中', prio_cnt['中'], '条', f"{prio_cnt['中']}/{len(CLAUSES)}={prio_cnt['中']/len(CLAUSES)*100:.1f}%"],
    ['优先级-低', prio_cnt['低'], '条', f"{prio_cnt['低']}/{len(CLAUSES)}={prio_cnt['低']/len(CLAUSES)*100:.1f}%"],
    ['红线条款数（必须条款被触碰）', sum(1 for c in CLAUSES if c['stance'].startswith('必须') and c['adv'] == '坚持我方'), '条', '—'],
    ['合同标的金额(USD/年)', 380000, '美元', '附件05商务背景'],
]
sheet(ws4, '棉朵BloomBaby · 合同修改建议书 · 汇总统计',
      [f'口径说明：①条款数分母=对方修订稿13条；②建议类型与优先级分布按条款计；③红线条款数=必须条款被触碰且坚持我方的条款数。'],
      ['指标', '数值', '单位', '占比/说明'], rows_s, [30, 12, 8, 40])
wb.save(os.path.join(DEL, '合同修改建议书.xlsx'))

# ============================================================
# derived.json
# ============================================================
out = {
    'base': ASOF,
    'contract': {'counterparty': 'SwiftLogistics（深圳）', 'title': '仓储物流服务协议',
                 'annual_fee_usd': 380000, 'sign_deadline': '2025-11-15'},
    'clauses': [dict(cid=c['cid'], name=c['name'], counter=c['counter'], stance=c['stance'],
                     our_std=c['our_std'], adv=c['adv'], prio=c['prio'],
                     suggest=(c.get('suggest') or (c['counter'] if c['adv'] == '接受对方' else c['our_std'])),
                     reason=c['reason']) for c in CLAUSES],
    'summary': {
        'n_clauses': len(CLAUSES),
        'adv_counts': dict(adv_cnt), 'prio_counts': dict(prio_cnt),
        'must_hit': sum(1 for c in CLAUSES if c['stance'].startswith('必须') and c['adv'] == '坚持我方'),
    },
}
json.dump(out, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)

print('clauses:', len(CLAUSES))
for c in CLAUSES:
    print(c['cid'], c['adv'], c['prio'], c['name'])
print('summary:', json.dumps(out['summary'], ensure_ascii=False))
