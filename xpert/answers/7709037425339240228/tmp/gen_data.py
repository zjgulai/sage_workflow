#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037425339240228 门店促销执行工作流 > 监控门店促销执行（P1，meta_hit=true）
场景：棉朵BloomBaby 年货节「棉朵囤年货」档期促销（2026-01-12~01-25）12家棉朵之家
直营门店执行监控。巡检日2026-01-15/16，四项检查=陈列8点位/话术6点/赠品20单抽样/
价签15 SKU抽样，每店49检查点，合计588检查点。
与同 s3 姊妹题差异：本题=促销执行合规四项检查（陈列/话术/赠品/价签+门店分级+处置闭环），
姊妹题 7709037497003101995=临期清仓折扣梯度执行监控。

关键数字：
  陈列88/96=91.7%；话术65/72=90.3%；赠品223/240=92.9%（漏发15+错发2+拒收合格1）；
  价签169/180=93.9%（3 SKU价格不符+8规范不符）；全盘545/588=92.7%。
  分级：合规7店/基本合规2店(S05,S06)/异常3店（S07价签73.3%<80%单项触发、S09综合67.3%、
  S11综合83.7%+赠品75%<80%）。异常事件23条=严重4+一般19。

输入：无外部输入；产出 attachments 5份xlsx + deliverables 1份xlsx + tmp/stats.json。
所有 golden 数字由本脚本数据直接生成，保证可复算。
"""
import json, os, sys, random
from datetime import date, datetime, timedelta

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
sys.path.insert(0, os.path.join(ROOT, "tmp"))
import openpyxl
from xlsx_common import style_header, autowidth, wrap_all

BASE = os.path.join(ROOT, "answers", "7709037425339240228")
ATT = os.path.join(BASE, "attachments"); DEL = os.path.join(BASE, "deliverables"); TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

random.seed(74228)
rng = random.Random(770903)

# ============ 档期与监控常量 ============
CAMP0, CAMP1 = date(2026, 1, 12), date(2026, 1, 25)          # 年货节档期14天
INSP_DAYS = [date(2026, 1, 15), date(2026, 1, 16)]           # 巡检日
GIFT0, GIFT1 = date(2026, 1, 12), date(2026, 1, 15)          # 赠品抽样订单范围
BASE_DATE = '2026-01-17'                                    # 报告基准日

STORES = [
    ('S01', '上海徐汇店'), ('S02', '北京朝阳店'), ('S03', '广州天河店'), ('S04', '深圳南山店'),
    ('S05', '杭州西湖店'), ('S06', '成都高新店'), ('S07', '武汉江汉店'), ('S08', '南京鼓楼店'),
    ('S09', '西安雁塔店'), ('S10', '重庆渝中店'), ('S11', '长沙天心店'), ('S12', '郑州金水店'),
]
SNAME = dict(STORES)

# ============ 检查点定义（附件02） ============
DISPLAY_POINTS = ['主通道堆头A', '主通道堆头B', '端架-纸尿裤区', '端架-奶粉区',
                  '年货节专区海报位', '收银区吊旗', '赠品陈列台', '安全与通道检查']
SCRIPT_POINTS = ['迎宾话术', '年货节满减介绍', '赠品活动提示', '会员拉新话术', '奶粉限购提示', '送客话术']
GIFT_N, TAG_N = 20, 15
CHK_PER_STORE = len(DISPLAY_POINTS) + len(SCRIPT_POINTS) + GIFT_N + TAG_N   # 49
assert CHK_PER_STORE == 49

# ============ 不合格布置（唯一事实源，全部由明细行体现） ============
DISPLAY_FAIL = {
    'S03': {'端架-纸尿裤区': '端架混入3个非促销SKU'},
    'S05': {'年货节专区海报位': '悬挂双12旧档期海报未撤换'},
    'S07': {'收银区吊旗': '年货节吊旗缺失未悬挂'},
    'S08': {'主通道堆头B': '堆头商品与档期不符（仍陈列常规品）'},
    'S09': {'主通道堆头A': '年货节专区堆头未搭建', '端架-奶粉区': '端架促销SKU空位率>30%',
            '赠品陈列台': '赠品台空置未陈列红袜礼盒'},
    'S11': {'年货节专区海报位': '海报画面与档期不符（仍为上期会员日画面）'},
}
SCRIPT_FAIL = {
    'S04': {'会员拉新话术': '未主动引导入会'},
    'S05': {'赠品活动提示': '未提示实付满299赠红袜礼盒'},
    'S07': {'年货节满减介绍': '未介绍满399减60/满599减100'},
    'S09': {'迎宾话术': '未执行迎宾', '年货节满减介绍': '未介绍满减规则', '赠品活动提示': '未提示赠品活动'},
    'S11': {'赠品活动提示': '未提示赠品活动'},
}
# 赠品：miss=应发未发(漏发), wrong=错发品种, refuse=顾客当场拒收(登记后判合格)
GIFT_FAIL = {
    'S02': ['miss'], 'S05': ['miss'], 'S06': ['wrong', 'wrong'], 'S07': ['miss'],
    'S09': ['miss'] * 7, 'S10': ['refuse'], 'S11': ['miss'] * 5,
}
GIFT_NOSIGN = {'S11': 2}          # S11漏发中含2单签收登记缺失
LEDGER = {s: None for s, _ in STORES}
LEDGER['S09'] = (80, 140, 186, 41)   # 期初80+申领140-台账发出186=账面34, 实盘41→账实差异7
LEDGER['S11'] = (60, 120, 152, 33)   # 账面28, 实盘33→差异5
# 价签：price=促销价与系统不符(标示价)；yellow=缺黄底价签；strike=原价未划线
TAG_FAIL = {
    'S05': {'BB-CLO-4003': ('yellow',)},
    'S06': {'BB-FED-5003': ('strike',)},
    'S07': {'BB-DIA-2008': ('price', 89.00), 'BB-FOD-3101': ('price', 219.00),
            'BB-TOY-9001': ('yellow',), 'BB-SN-1101': ('strike',)},
    'S08': {'BB-TRV-8001': ('strike',)},
    'S09': {'BB-CLN-6102': ('price', 39.90), 'BB-BED-7001': ('yellow',), 'BB-MAT-9100': ('strike',)},
    'S11': {'BB-FED-5001': ('yellow',)},
}

# ============ 促销SKU清单（24个，价签每店随机抽15） ============
SKU_POOL = [
    ('BB-DIA-1001', '棉朵云柔纸尿裤XL码', '纸尿裤', 89.00, 69.00),
    ('BB-DIA-2008', '棉朵拉拉裤XXL码', '纸尿裤', 99.00, 79.00),
    ('BB-DIA-3005', '棉朵云柔棉柔巾100抽', '洗护清洁', 29.90, 24.90),
    ('BB-FOD-4001', '臻爱倍悠婴儿奶粉1段', '奶粉', 229.00, 209.00),
    ('BB-FOD-3101', '臻爱倍悠幼儿奶粉2段', '奶粉', 219.00, 199.00),
    ('BB-FOD-2002', '臻爱倍悠幼儿奶粉3段', '奶粉', 209.00, 189.00),
    ('BB-CLN-6102', '棉朵婴儿湿巾80抽×3包', '洗护清洁', 39.90, 34.90),
    ('BB-CLN-6001', '棉朵婴儿洗发沐浴二合一', '洗护清洁', 59.00, 49.00),
    ('BB-CLN-6105', '棉朵婴儿洗衣液1L', '洗护清洁', 45.00, 36.00),
    ('BB-CLO-4001', '棉朵云朵连体衣0-3M', '童装', 129.00, 99.00),
    ('BB-CLO-4003', '棉朵新年红棉衣套装', '童装', 159.00, 129.00),
    ('BB-CLO-4010', '棉朵婴儿新年红袜3双装', '童装', 35.00, 27.00),
    ('BB-FED-5001', '棉朵PPSU奶瓶240ml', '喂养用品', 99.00, 79.00),
    ('BB-FED-5003', '棉朵儿童保温杯', '喂养用品', 89.00, 69.00),
    ('BB-FED-5010', '棉朵PPSU吸管杯', '喂养用品', 75.00, 59.00),
    ('BB-BED-7001', '棉朵婴儿床品四件套', '寝具', 259.00, 199.00),
    ('BB-BED-7005', '棉朵婴儿恒温睡袋', '寝具', 189.00, 149.00),
    ('BB-TOY-9001', '棉朵早教布书套装', '玩具', 79.00, 59.00),
    ('BB-TOY-9010', '棉朵婴儿积木套装', '玩具', 99.00, 79.00),
    ('BB-TRV-8001', '棉朵轻便婴儿推车', '出行装备', 899.00, 799.00),
    ('BB-TRV-8005', '棉朵儿童安全座椅', '出行装备', 1299.00, 1099.00),
    ('BB-MAT-9100', '棉朵孕产妇专用枕', '孕产用品', 139.00, 109.00),
    ('BB-MAT-9200', '棉朵待产包套装', '孕产用品', 169.00, 139.00),
    ('BB-SN-1101', '棉朵有机高铁米粉', '辅食', 49.00, 39.00),
]
SKU = {s[0]: s for s in SKU_POOL}
assert len(SKU_POOL) == 24

def rdt(d0, d1, h0=9, h1=21):
    d = d0 + timedelta(days=rng.randint(0, (d1 - d0).days))
    return datetime.combine(d, datetime.min.time()).replace(
        hour=rng.randint(h0, h1), minute=rng.choice([5, 10, 15, 25, 30, 40, 45, 50]))

def sheet(ws, headers, data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = openpyxl.styles.Font(bold=True, size=12)
    r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = openpyxl.styles.Font(italic=True, size=9, color='555555')
            r += 1
        r += 1
    hr = r
    for j, h in enumerate(headers, 1): ws.cell(hr, j, h)
    style_header(ws, hr, len(headers))
    r += 1
    for row in data:
        for j, v in enumerate(row, 1): ws.cell(r, j, v)
        r += 1
    autowidth(ws, widths)
    wrap_all(ws, min_row=hr)
    ws.freeze_panes = ws.cell(hr + 1, 1).coordinate

# =====================================================
# 附件01 年货节促销执行方案摘要
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '方案摘要'
sheet(ws, ['项目', '内容'], [
    ['档期名称', '年货节「棉朵囤年货」档期促销'],
    ['生效时段', '2026-01-12 00:00 ~ 2026-01-25 23:59（共14天）；监控窗=活动首段2026-01-12~01-16，巡检日2026-01-15/16'],
    ['适用门店', '12家棉朵之家直营门店（S01~S12，华东/华北/华南/华中/华西覆盖；同城即时零售同享价，本次监控仅门店执行）'],
    ['满减规则', '单笔实付满399减60、满599减100；阶梯不叠加取最高档；按订单实付金额自动抵扣'],
    ['赠品规则', '单笔实付≥299赠「棉朵新年红袜礼盒」1份，每单限1份，可与满减叠加；赠完即止须登记；顾客当场拒收须登记拒收记录'],
    ['券叠加规则', '满减不与任何优惠券叠加；会员折扣（银卡0.98/金卡0.95/黑卡0.90）可与满减叠加；赠品不与其他赠品活动叠加'],
    ['分摊口径', '满减金额按订单行实付金额占比分摊到行；赠品成本计入市场费用不按行分摊；差价退还按销售日报逐笔登记'],
    ['限购规则', '奶粉每单限购4罐（话术点含限购提示）'],
    ['价签规范', '促销SKU一律更换黄底促销价签+原价划线，价签促销价必须与系统促销价一致；严禁手工改价签'],
    ['陈列规范', '主通道年货节专区堆头×2+品类端架（纸尿裤区/奶粉区）+专区海报位+收银区吊旗+赠品陈列台；促销SKU满陈无空位'],
    ['话术规范', '六项必讲：迎宾话术/年货节满减介绍/赠品活动提示/会员拉新话术/奶粉限购提示/送客话术；由神秘顾客实测'],
    ['赠品管理', '门店赠品台账=期初+申领-发出=结存；台账发出须与订单发放记录一致，账实差异即异常'],
], [16, 100], '棉朵BloomBaby · 年货节「棉朵囤年货」促销执行方案摘要')

ws2 = wb.create_sheet('促销SKU清单')
sheet(ws2, ['SKU编码', '商品名称', '品类', '日常售价(元)', '档期促销价(元)', '促销价签规范'], [
    [s[0], s[1], s[2], f'{s[3]:.2f}', f'{s[4]:.2f}', '黄底促销价签+原价划线']
    for s in SKU_POOL], [14, 30, 10, 14, 14, 30],
    '棉朵BloomBaby · 年货节促销SKU清单（24个，价签核查抽样总体）',
    notes=['口径说明：价签核查=每店自本清单随机抽15个SKU核对；价签促销价须与本表档期促销价一致。'])

ws3 = wb.create_sheet('赠品与派发规则')
sheet(ws3, ['规则项', '规则内容'], [
    ['赠品品项', '棉朵新年红袜礼盒（市场费用采购，统一配送到店）'],
    ['派发条件', '单笔实付≥299元，每单限1份，与满减可叠加'],
    ['签收要求', '发放须顾客签收登记（签收本或POS电子签收）'],
    ['拒收口径', '顾客当场拒收须登记拒收记录，登记后视为合格（不计漏发）'],
    ['库存台账', '期初+申领-台账发出=账面结存；台账发出须与订单发放一致，实盘结存与账面差异即账实不符'],
    ['补发义务', '应发未发订单48小时内补发或联系顾客履约，并同步核查台账'],
], [14, 100], '棉朵BloomBaby · 年货节赠品派发规则')
wb.save(os.path.join(ATT, '附件01_年货节促销执行方案摘要.xlsx'))

# =====================================================
# 附件02 四项检查清单与判定规则
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '四项检查规则'
sheet(ws, ['检查项', '检查点数/店', '抽样口径', '单项合格判定', '执行方式'], [
    ['I-01 陈列合规', 8, '8个固定点位全查（主通道堆头×2/端架×2/专区海报位/收银吊旗/赠品陈列台/安全通道）',
     '商品在列且位置达标且物料规范且无安全隐患，四项同时达标', '督导现场核查'],
    ['I-02 话术执行', 6, '6项必讲话术全查',
     '神秘顾客实测中该话术点完整执行（现场+录音比对）', '神秘顾客实测'],
    ['I-03 赠品发放', 20, '活动期2026-01-12~15实付≥299订单中随机抽20单/店',
     '应发=实发且签收记录完整；顾客当场拒收并登记者判合格；错发品种/应发未发/签收缺失判不合格', '订单抽样+台账核对'],
    ['I-04 价签合规', 15, '促销SKU清单24个中随机抽15个/店',
     '价签促销价=系统档期促销价，且黄底价签规范，且原价划线；三项同时达标', '督导现场核查'],
], [14, 12, 46, 56, 14],
    '棉朵BloomBaby · 年货节促销执行四项检查清单（每店49检查点，合计588）',
    notes=['口径说明：判定细则见MON-02；检查点数合计=8+6+20+15=49/店。'])

ws2 = wb.create_sheet('陈列点位标准')
sheet(ws2, ['点位', '达标标准'], [
    ['主通道堆头A', '年货节专区堆头按陈列图搭建，促销SKU满陈'],
    ['主通道堆头B', '堆头商品与档期一致，不得陈列常规品'],
    ['端架-纸尿裤区', '仅陈列档期促销SKU，不得混入非促销品'],
    ['端架-奶粉区', '促销SKU满陈，空位率≤10%'],
    ['年货节专区海报位', '档期画面为年货节版本，无过期档期物料'],
    ['收银区吊旗', '年货节吊旗悬挂齐全'],
    ['赠品陈列台', '红袜礼盒实物陈列，附赠品规则说明牌'],
    ['安全与通道检查', '堆头/物料不遮挡消防通道与安全标识'],
], [20, 80], '棉朵BloomBaby · 陈列点位达标标准（8点位）')

ws3 = wb.create_sheet('话术点标准')
sheet(ws3, ['话术点', '要求话术', '判定'], [
    ['迎宾话术', '欢迎光临棉朵之家，年货节囤货享满减', '完整执行判合格'],
    ['年货节满减介绍', '单笔实付满399减60、满599减100，可与会员折扣叠加', '两档门槛均介绍判合格'],
    ['赠品活动提示', '单笔实付满299赠新年红袜礼盒，赠完即止', '主动提示判合格'],
    ['会员拉新话术', '非会员顾客引导入会享会员折扣', '主动引导判合格'],
    ['奶粉限购提示', '奶粉每单限购4罐', '涉奶粉购买时提示判合格'],
    ['送客话术', '感谢惠顾，祝您新年愉快', '完整执行判合格'],
], [16, 62, 22], '棉朵BloomBaby · 话术点执行标准（6项必讲）')
wb.save(os.path.join(ATT, '附件02_四项检查清单与判定规则.xlsx'))

# =====================================================
# 附件03 门店巡检记录台账（陈列96行+话术72行）
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '陈列点位巡检明细'
disp_rows = []
for code, _name in STORES:
    day = INSP_DAYS[(int(code[1:]) - 1) % 2].isoformat()
    for pt in DISPLAY_POINTS:
        reason = DISPLAY_FAIL.get(code, {}).get(pt)
        disp_rows.append([f'DP-{code}-{DISPLAY_POINTS.index(pt)+1:02d}', code, SNAME[code], day, pt,
                          '合格' if not reason else '不合格', reason or '—'])
assert len(disp_rows) == 96
sheet(ws, ['检查编号', '门店编号', '门店', '巡检日', '点位', '判定', '不合格原因'],
      disp_rows, [14, 10, 12, 12, 20, 10, 50],
      '棉朵BloomBaby · 年货节陈列点位巡检明细（96检查点=12店×8点位）',
      notes=['口径说明：判定标准见附件02陈列点位标准；不合格原因由督导现场记录。'])

ws2 = wb.create_sheet('话术执行检查明细')
script_rows = []
for code, _name in STORES:
    day = INSP_DAYS[(int(code[1:]) - 1) % 2].isoformat()
    for pt in SCRIPT_POINTS:
        reason = SCRIPT_FAIL.get(code, {}).get(pt)
        script_rows.append([f'SC-{code}-{SCRIPT_POINTS.index(pt)+1:02d}', code, SNAME[code], day, pt,
                            '神秘顾客实测', '已执行' if not reason else '未执行', reason or '—'])
assert len(script_rows) == 72
sheet(ws2, ['检查编号', '门店编号', '门店', '巡检日', '话术点', '执行方式', '判定', '未执行说明'],
      script_rows, [14, 10, 12, 12, 16, 14, 10, 50],
      '棉朵BloomBaby · 年货节话术执行检查明细（72检查点=12店×6话术点，神秘顾客实测）',
      notes=['口径说明：判定=现场实测+录音比对；「未执行」为不合格。'])
wb.save(os.path.join(ATT, '附件03_门店巡检记录台账.xlsx'))

# =====================================================
# 附件04 赠品与价签抽查明细
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '赠品订单抽样'
gift_rows = []
gift_fail_idx = {}
for code, _name in STORES:
    fails = GIFT_FAIL.get(code, [])
    n_fail = len(fails)
    pos = set(rng.sample(range(20), n_fail)) if n_fail else set()
    gift_fail_idx[code] = {p: f for p, f in zip(sorted(pos), fails)}
    nosign_left = GIFT_NOSIGN.get(code, 0)
    for i in range(20):
        dt = rdt(GIFT0, GIFT1, 9, 21)
        paid = round(rng.uniform(299, 1180), 2)
        typ = gift_fail_idx[code].get(i)
        no = f'XJ2601-{dt.strftime("%m%d")}-{code}{i:02d}'
        if typ == 'miss':
            actual, sign, verdict = '未发', '—', '不合格'
            note = '应发未发（漏发）'
            if nosign_left > 0:
                note += '；签收登记缺失'; nosign_left -= 1
        elif typ == 'wrong':
            actual, sign, verdict = '发常规湿巾80抽（非约定赠品）', '已签收', '不合格'
            note = '错发品种'
        elif typ == 'refuse':
            actual, sign, verdict = '顾客当场拒收', '拒收已登记', '合格'
            note = '顾客当场拒收，已登记（MON-07判合格）'
        else:
            actual, sign, verdict, note = '红袜礼盒×1', '已签收', '合格', '—'
        gift_rows.append([no, code, SNAME[code], dt.strftime('%Y-%m-%d %H:%M'), f'{paid:.2f}',
                          '红袜礼盒×1', actual, sign, verdict, note])
assert len(gift_rows) == 240
sheet(ws, ['抽样单号', '门店编号', '门店', '下单时间', '订单实付(元)', '应发赠品', '实发情况',
           '签收记录', '判定', '备注'],
      gift_rows, [20, 10, 12, 18, 12, 14, 30, 12, 10, 40],
      '棉朵BloomBaby · 年货节赠品发放订单抽样明细（240单=12店×20单，抽样总体=01-12~15实付≥299订单）',
      notes=['口径说明：应发=实付≥299赠红袜礼盒×1；拒收登记判合格（MON-07）；错发品种/漏发/签收缺失判不合格。'])

ws2 = wb.create_sheet('赠品库存台账')
ledger_rows = []
for code, _name in STORES:
    if LEDGER[code]:
        init, claim, issued, actual_left = LEDGER[code]
    else:
        init = rng.choice([60, 80, 100]); claim = rng.choice([100, 120, 140])
        issued = rng.randint(140, 180); actual_left = init + claim - issued
    book_left = init + claim - issued
    diff = actual_left - book_left
    ledger_rows.append([code, SNAME[code], init, claim, issued, book_left, actual_left,
                        diff if diff else '0（账实相符）',
                        '台账虚记发出，账实不符' if diff else '—'])
sheet(ws2, ['门店编号', '门店', '期初库存', '活动期申领', '台账发出', '账面结存', '实盘结存',
            '账实差异(实盘-账面)', '备注'],
      ledger_rows, [10, 12, 10, 12, 10, 10, 10, 18, 40],
      '棉朵BloomBaby · 年货节赠品库存台账（12店，盘点日2026-01-16）',
      notes=['口径说明：账面结存=期初+申领-台账发出；账实差异=实盘-账面，差异>0即台账虚记发出（MON-05严重异常证据）。'])

ws3 = wb.create_sheet('价签SKU抽样明细')
tag_rows = []
for code, _name in STORES:
    pinned = list(TAG_FAIL.get(code, {}).keys())
    others = [s[0] for s in SKU_POOL if s[0] not in pinned]
    sample = pinned + rng.sample(others, 15 - len(pinned))
    rng.shuffle(sample)
    assert len(sample) == 15
    day = INSP_DAYS[(int(code[1:]) - 1) % 2].isoformat()
    for j, sku_id in enumerate(sample, 1):
        s = SKU[sku_id]
        vio = TAG_FAIL.get(code, {}).get(sku_id)
        if vio:
            kind = vio[0]
            if kind == 'price':
                tag_price, yellow, strike, verdict = f'{vio[1]:.2f}', '是', '是', '不合格'
                reason = f'价签促销价{vio[1]:.2f}≠系统促销价{s[4]:.2f}'
            elif kind == 'yellow':
                tag_price, yellow, strike, verdict = f'{s[4]:.2f}', '否', '是', '不合格'
                reason = '缺黄底促销价签（用常规价签）'
            else:
                tag_price, yellow, strike, verdict = f'{s[4]:.2f}', '是', '否', '不合格'
                reason = '原价未划线'
        else:
            tag_price, yellow, strike, verdict, reason = f'{s[4]:.2f}', '是', '是', '合格', '—'
        tag_rows.append([f'TG-{code}-{j:02d}', code, SNAME[code], day, s[0], s[1], s[2],
                         f'{s[4]:.2f}', tag_price, yellow, strike, verdict, reason])
assert len(tag_rows) == 180
sheet(ws3, ['检查编号', '门店编号', '门店', '巡检日', 'SKU编码', '商品名称', '品类',
            '系统促销价(元)', '价签标示价(元)', '黄底价签', '原价划线', '判定', '不合格原因'],
      tag_rows, [14, 10, 12, 12, 14, 30, 10, 14, 14, 10, 10, 10, 44],
      '棉朵BloomBaby · 年货节价签SKU抽样明细（180检查点=12店×15 SKU，抽样总体=促销SKU清单24个）',
      notes=['口径说明：判定=价签标示价=系统促销价 且 黄底价签 且 原价划线，三项同时达标；促销价不符为价格红线（MON-05严重）。'])
wb.save(os.path.join(ATT, '附件04_赠品与价签抽查明细.xlsx'))

# =====================================================
# 附件05 门店促销执行监控管理办法 MON-01~08
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active
MON = [
    ['MON-01', '监控范围与抽样',
     '监控范围=年货节档期12家棉朵之家直营门店全覆盖；每店49检查点=陈列8点位+话术6点+赠品20单+价签15 SKU，合计588检查点。抽样口径：赠品=活动期2026-01-12~15单笔实付≥299订单中每店随机抽20单；价签=促销SKU清单24个中每店随机抽15个；陈列8点位与话术6项为全查。执行分工：陈列/价签/赠品台账由督导现场核查，话术由神秘顾客实测。'],
    ['MON-02', '单项合格判定',
     '①陈列点位=商品在列+位置达标+物料规范+无安全隐患四项同时达标；②话术点=神秘顾客实测完整执行（现场+录音比对）；③赠品单=应发=实发且签收记录完整，顾客当场拒收并登记者判合格，错发品种/应发未发/签收缺失判不合格；④价签SKU=价签标示价=系统档期促销价 且 黄底价签规范 且 原价划线，三项同时达标。'],
    ['MON-03', '合规率计算',
     '维度合规率=该维度合格数÷该维度检查数×100%；门店综合合规率=四项合格数合计÷49×100%；均保留1位小数。全盘合规率=合格检查点合计÷588×100%。'],
    ['MON-04', '门店分级',
     '综合合规率≥95%→合规；85%≤综合合规率<95%→基本合规（关注）；综合合规率<85% 或 任一维度合规率<80%→异常门店（单项红线触发即异常，不因综合达标豁免）。'],
    ['MON-05', '异常事件定级',
     '严重异常=①任一SKU价签促销价与系统促销价不符（价格红线）；②赠品应发未发≥3单，或赠品台账账实不符；一般异常=其余不合格项（陈列点位/话术点不合格、赠品零星漏发<3单、赠品错发、价签规范类不符）。同一门店同一检查项的连续不合格归并为一条事件，事件内逐条列明细。'],
    ['MON-06', '处置与闭环',
     '①异常门店：巡检结束后24h内下发《整改通知单》，48h内完成整改并提交《整改报告》，督导于整改期满后72h内复核，复核合格→闭环；复核不合格→升级区域运营经理并24h内复改。②严重异常事件：店长当日向区域运营经理书面说明；价签促销价不符=当日调价并回溯近7日该SKU销售差价退还；赠品批量漏发=48h内补发或联系顾客履约+赠品台账核查。③综合合规率<70%门店：区域运营经理驻店复盘，7日内二次巡检。④基本合规（关注）门店：列入关注名单，不合格项48h整改，下一巡检周期复查。'],
    ['MON-07', '口径与边界',
     '①金额单位=人民币元，保留2位小数；②百分比保留1位小数；③报告基准日=2026-01-17，监控窗=2026-01-12~01-16；④顾客当场拒收赠品并登记者判合格（不计漏发）；⑤赠品错发品种判不合格；⑥已冲正/取消订单不纳入赠品抽样总体；⑦检查记录缺失项按不合格计。'],
    ['MON-08', '交付结构',
     '输出《年货节多门店促销执行监控报告》xlsx，须含：①监控总览（12店×四项合格数/维度合规率/综合合规率/触发异常维度/门店分级）；②维度合规汇总（四项合计合规率+不达标门店清单）；③异常事件清单（事件编号/门店/检查项/事件明细/定级/违反条款/处置建议）；④整改闭环跟踪（异常门店与严重事件的整改时限/复核/责任人/闭环要求）；⑤口径说明。'],
]
sheet(ws, ['规则编号', '规则名称', '规则内容'], MON, [10, 16, 120],
      '棉朵BloomBaby · 门店促销执行监控管理办法（MON-01~08，2026-01-10版）',
      notes=['口径说明：MON-02为单项判定唯一依据；MON-04/05为分级定级唯一依据。'])
wb.save(os.path.join(ATT, '附件05_门店促销执行监控管理办法.xlsx'))

# =====================================================
# 复算（与MON-02一致），保证deliverable数字=附件数据
# =====================================================
dim_pass = {'陈列': {}, '话术': {}, '赠品': {}, '价签': {}}
for code, _ in STORES:
    dim_pass['陈列'][code] = sum(1 for r in disp_rows if r[1] == code and r[5] == '合格')
    dim_pass['话术'][code] = sum(1 for r in script_rows if r[1] == code and r[6] == '已执行')
    dim_pass['赠品'][code] = sum(1 for r in gift_rows if r[1] == code and r[8] == '合格')
    dim_pass['价签'][code] = sum(1 for r in tag_rows if r[1] == code and r[11] == '合格')
CHK = {'陈列': 8, '话术': 6, '赠品': 20, '价签': 15}
EXP_PASS = {'S01': (8, 6, 20, 15), 'S02': (8, 6, 19, 15), 'S03': (7, 6, 20, 15), 'S04': (8, 5, 20, 15),
            'S05': (7, 5, 19, 14), 'S06': (8, 6, 18, 14), 'S07': (7, 5, 19, 11), 'S08': (7, 6, 20, 14),
            'S09': (5, 3, 13, 12), 'S10': (8, 6, 20, 15), 'S11': (7, 5, 15, 14), 'S12': (8, 6, 20, 15)}
for code, _ in STORES:
    got = (dim_pass['陈列'][code], dim_pass['话术'][code], dim_pass['赠品'][code], dim_pass['价签'][code])
    assert got == EXP_PASS[code], (code, got, EXP_PASS[code])

def dim_rate(dim, code):
    return dim_pass[dim][code] / CHK[dim] * 100

def store_pass(code):
    return sum(dim_pass[d][code] for d in CHK)

def store_rate(code):
    return store_pass(code) / 49 * 100

def grade(code):
    r = store_rate(code)
    trig = [d for d in CHK if dim_rate(d, code) < 80 - 1e-9]
    if r < 85 or trig:
        return '异常', trig
    return ('合规' if r >= 95 else '基本合规（关注）'), []

grades = {}
for code, _ in STORES:
    grades[code] = grade(code)

# 预期分级断言
EXP_GRADE = {'S01': '合规', 'S02': '合规', 'S03': '合规', 'S04': '合规', 'S05': '基本合规（关注）',
             'S06': '基本合规（关注）', 'S07': '异常', 'S08': '合规', 'S09': '异常', 'S10': '合规',
             'S11': '异常', 'S12': '合规'}
assert {c: grades[c][0] for c in grades} == EXP_GRADE
assert grades['S07'][1] == ['价签']          # S07仅价签单项触发
assert set(grades['S09'][1]) == {'陈列', '话术', '赠品'}   # 价签80.0%不触发
assert set(grades['S11'][1]) == {'赠品'}

# ---- 异常事件清单（同店同检查项归并，顺序=店码×维度[陈列/话术/赠品/价签]） ----
events = []
for code, _name in STORES:
    # 陈列
    fails = [r for r in disp_rows if r[1] == code and r[5] == '不合格']
    if fails:
        det = '；'.join(f'{r[4]}{r[6]}' for r in fails)
        events.append([code, '陈列', f'{len(fails)}处点位不合格：{det}', '一般', 'MON-02①/MON-05', '并入《整改通知单》48h整改，按陈列图复位复核'])
    fails = [r for r in script_rows if r[1] == code and r[6] == '未执行']
    if fails:
        det = '；'.join(f'{r[4]}{r[7]}' for r in fails)
        events.append([code, '话术', f'{len(fails)}项话术未执行：{det}', '一般', 'MON-02②/MON-05', '并入《整改通知单》48h整改，班次话术复训'])
    fails = [r for r in gift_rows if r[1] == code and r[8] == '不合格']
    if fails:
        n_miss = sum(1 for r in fails if '漏发' in r[9])
        n_wrong = sum(1 for r in fails if '错发' in r[9])
        lrow = next(r for r in ledger_rows if r[0] == code)
        diff_txt = f'；赠品台账账实差异{lrow[7]}（台账虚记）' if isinstance(lrow[7], int) and lrow[7] else ''
        nosign = sum(1 for r in fails if '签收登记缺失' in r[9])
        det = []
        if n_miss: det.append(f'应发未发（漏发）{n_miss}单')
        if n_wrong: det.append(f'错发品种{n_wrong}单（发常规湿巾非约定赠品）')
        if nosign: det.append(f'其中{nosign}单签收登记缺失')
        severe = n_miss >= 3 or (isinstance(lrow[7], int) and lrow[7] > 0)
        events.append([code, '赠品', '、'.join(det) + diff_txt,
                       '严重' if severe else '一般', 'MON-02③/MON-05②' if severe else 'MON-02③/MON-05',
                       '48h内补发或联系顾客履约+赠品台账核查，店长当日书面说明' if severe
                       else '并入《整改通知单》48h整改，补发漏发订单并登记'])
    fails = [r for r in tag_rows if r[1] == code and r[11] == '不合格']
    if fails:
        price_f = [r for r in fails if '≠系统促销价' in r[12]]
        norm_f = [r for r in fails if '≠系统促销价' not in r[12]]
        det = '；'.join([f'{r[4]} {r[12]}' for r in price_f] +
                       [f'{r[4]} {r[12]}' for r in norm_f])
        severe = len(price_f) > 0
        events.append([code, '价签', f'{len(fails)}项不合格：{det}',
                       '严重' if severe else '一般', 'MON-02④/MON-05①' if severe else 'MON-02④/MON-05',
                       '当日调价+回溯7日该SKU差价退还，店长当日书面说明' if severe
                       else '并入《整改通知单》48h整改，更换规范价签'])

for i, e in enumerate(events, 1):
    e.insert(0, f'EV-{i:02d}')
sev = [e for e in events if e[4] == '严重']
assert len(events) == 23 and len(sev) == 4
assert [e[0] for e in sev] == ['EV-13', 'EV-18', 'EV-19', 'EV-22']

# 汇总数字
dim_tot = {d: (sum(dim_pass[d].values()), CHK[d] * 12) for d in CHK}
total_pass = sum(v[0] for v in dim_tot.values())
assert dim_tot == {'陈列': (88, 96), '话术': (65, 72), '赠品': (223, 240), '价签': (169, 180)}
assert total_pass == 545
gift_miss = sum(1 for r in gift_rows if r[8] == '不合格' and '漏发' in r[9])
gift_wrong = sum(1 for r in gift_rows if r[8] == '不合格' and '错发' in r[9])
gift_refuse = sum(1 for r in gift_rows if '拒收' in r[9])
assert (gift_miss, gift_wrong, gift_refuse) == (15, 2, 1)
tag_price_f = [r for r in tag_rows if '≠系统促销价' in r[12]]
assert len(tag_price_f) == 3 and len(tag_rows) - 169 - 0 == 11

# =====================================================
# 交付物 年货节多门店促销执行监控报告（5 sheet）
# =====================================================
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '监控总览'
ov_rows = []
for code, name in STORES:
    g, trig = grades[code]
    ov_rows.append([code, name,
                    f"{dim_pass['陈列'][code]}/8={dim_rate('陈列', code):.1f}%",
                    f"{dim_pass['话术'][code]}/6={dim_rate('话术', code):.1f}%",
                    f"{dim_pass['赠品'][code]}/20={dim_rate('赠品', code):.1f}%",
                    f"{dim_pass['价签'][code]}/15={dim_rate('价签', code):.1f}%",
                    f'{store_pass(code)}/49', f'{store_rate(code):.1f}%',
                    '、'.join(f'{d}{dim_rate(d, code):.1f}%<80%' for d in trig) if trig else '—', g])
ov_rows.append(['合计', '12店', f"{dim_tot['陈列'][0]}/96={dim_tot['陈列'][0]/96*100:.1f}%",
                f"{dim_tot['话术'][0]}/72={dim_tot['话术'][0]/72*100:.1f}%",
                f"{dim_tot['赠品'][0]}/240={dim_tot['赠品'][0]/240*100:.1f}%",
                f"{dim_tot['价签'][0]}/180={dim_tot['价签'][0]/180*100:.1f}%",
                f'{total_pass}/588', f'{total_pass/588*100:.1f}%', '—', '合规7/基本合规2/异常3'])
sheet(ws, ['门店编号', '门店', '陈列合规率', '话术合规率', '赠品合规率', '价签合规率',
           '合格/检查', '综合合规率', '触发异常维度(<80%)', '门店分级'],
      ov_rows, [10, 12, 18, 18, 18, 18, 12, 12, 30, 16],
      '年货节多门店促销执行监控报告 · 监控总览（监控窗2026-01-12~01-16，基准日2026-01-17）',
      notes=['口径：综合合规率=四项合格合计÷49（MON-03）；分级=≥95%合规/85~95%基本合规/<85%或任一维度<80%异常（MON-04）。'])

ws2 = wb.create_sheet('维度合规汇总')
sheet(ws2, ['检查项', '合格数', '检查数', '维度合规率', '不合格数', '不达标门店(合规率最低前3)', '判定'], [
    ['I-01 陈列合规', dim_tot['陈列'][0], 96, f"{dim_tot['陈列'][0]/96*100:.1f}%", 8,
     'S09 62.5%、S05/S07/S11 87.5%、S03/S08 87.5%', '低于全盘均值'],
    ['I-02 话术执行', dim_tot['话术'][0], 72, f"{dim_tot['话术'][0]/72*100:.1f}%", 7,
     'S09 50.0%、S04/S05/S07/S11 83.3%', '四项最低'],
    ['I-03 赠品发放', dim_tot['赠品'][0], 240, f"{dim_tot['赠品'][0]/240*100:.1f}%", 17,
     'S09 65.0%、S11 75.0%、S06 90.0%', 'S09/S11<80%触发异常'],
    ['I-04 价签合规', dim_tot['价签'][0], 180, f"{dim_tot['价签'][0]/180*100:.1f}%", 11,
     'S07 73.3%、S09 80.0%、S05/S06/S08/S11 93.3%', 'S07<80%触发异常'],
    ['合计', total_pass, 588, f'{total_pass/588*100:.1f}%', 43, '—', '—'],
], [14, 10, 10, 12, 10, 60, 18],
    '年货节多门店促销执行监控报告 · 四项维度合规汇总',
    notes=['口径：维度合规率=合格数÷检查数（MON-03）；任一维度<80%单项触发异常门店（MON-04）。'])

ws3 = wb.create_sheet('异常事件清单')
sheet(ws3, ['事件编号', '门店编号', '检查项', '事件明细', '定级', '违反条款', '处置建议'],
      [[e[0], e[1], e[2], e[3], e[4], e[5], e[6]] for e in events],
      [10, 10, 10, 90, 8, 18, 50],
      '年货节多门店促销执行监控报告 · 异常事件清单（23条=严重4+一般19）',
      notes=['口径：定级按MON-05——严重=价签促销价与系统不符(任一)/赠品应发未发≥3单/台账账实不符；其余为一般。'])

ws4 = wb.create_sheet('整改闭环跟踪')
track = [
    ['EV-13', 'S07武汉江汉', '严重（价签价格不符×2 SKU）',
     '店长当日（01-17 12:00前）向区域运营经理书面说明', '当日调价至系统促销价+回溯01-09~15该2 SKU销售差价退还', '24h内整改通知/48h整改/72h督导复核', '区域运营经理-华东区', '复核合格闭环；S07列入异常门店下周期必查'],
    ['EV-18', 'S09西安雁塔', '严重（赠品漏发7单+账实差异7）',
     '店长当日（01-17 12:00前）向区域运营经理书面说明', '48h内补发或联系顾客履约+赠品台账核查（台账虚记追责）', '24h内整改通知/48h整改/72h督导复核', '区域运营经理-华西区', '综合67.3%<70%：驻店复盘+7日内二次巡检'],
    ['EV-19', 'S09西安雁塔', '严重（价签价格不符×1 SKU）',
     '并入EV-18同店书面说明', '当日调价至34.90+回溯7日差价退还', '同上', '区域运营经理-华西区', '并入S09整改通知单'],
    ['EV-22', 'S11长沙天心', '严重（赠品漏发5单+账实差异5）',
     '店长当日（01-17 12:00前）向区域运营经理书面说明', '48h内补发履约+台账核查+签收登记流程整改', '24h内整改通知/48h整改/72h督导复核', '区域运营经理-华中区', '复核合格闭环；S11列入异常门店下周期必查'],
    ['—', 'S05杭州西湖', '基本合规（关注）91.8%',
     '—', '4项一般不合格48h整改（过期海报/赠品提示/漏发1单/缺黄底价签）', '48h整改+下周期复查', '督导-华东组', '列关注名单'],
    ['—', 'S06成都高新', '基本合规（关注）93.9%',
     '—', '3项一般不合格48h整改（错发2单/原价未划线）', '48h整改+下周期复查', '督导-华西组', '列关注名单'],
]
sheet(ws4, ['关联事件', '门店', '性质', '书面说明时限', '处置动作', '整改与复核时限', '责任方', '闭环要求'],
      track, [10, 12, 26, 32, 56, 30, 18, 36],
      '年货节多门店促销执行监控报告 · 整改闭环跟踪（MON-06）',
      notes=['口径：异常门店S07/S09/S11均按24h通知-48h整改-72h复核执行；复核不合格升级区域运营经理24h复改。'])

ws5 = wb.create_sheet('口径说明')
sheet(ws5, ['序号', '口径项', '说明'], [
    ['1', '监控范围', '12家棉朵之家直营门店全覆盖；每店49检查点=陈列8+话术6+赠品20+价签15，合计588（MON-01）。'],
    ['2', '抽样口径', '赠品=01-12~15实付≥299订单随机20单/店；价签=促销SKU清单24个随机15个/店；陈列与话术全查；话术由神秘顾客实测（MON-01）。'],
    ['3', '合规率', '维度合规率=合格数÷检查数；综合合规率=四项合格合计÷49；保留1位小数（MON-03）。'],
    ['4', '门店分级', '≥95%合规/85~95%基本合规（关注）/<85%或任一维度<80%异常（MON-04）；S07综合85.7%但价签73.3%<80%单项触发异常。'],
    ['5', '事件定级', '严重=价签促销价与系统不符(任一)/赠品漏发≥3单/台账账实不符；一般=其余（MON-05）。'],
    ['6', '赠品口径', '拒收登记判合格；错发品种判不合格；台账账实差异=S09差异7/S11差异5（MON-02⑦/MON-07）。'],
    ['7', '处置闭环', '24h通知→48h整改→72h复核→闭环；严重事件店长当日书面说明；S09<70%驻店复盘+7日二次巡检（MON-06）。'],
], [6, 14, 110], '年货节多门店促销执行监控报告 · 口径说明')
wb.save(os.path.join(DEL, '年货节多门店促销执行监控报告.xlsx'))

# =====================================================
# stats.json
# =====================================================
stats = dict(
    campaign=dict(name='年货节「棉朵囤年货」档期促销', period='2026-01-12~2026-01-25',
                  monitor_window='2026-01-12~2026-01-16', inspect_days=['2026-01-15', '2026-01-16'],
                  base_date=BASE_DATE, stores=12, brand='棉朵BloomBaby/棉朵之家'),
    checks=dict(per_store=49, total=588,
                display=dict(points=8, checked=96, passed=88, rate='91.7%', fails=8),
                script=dict(points=6, checked=72, passed=65, rate='90.3%', fails=7),
                gift=dict(sampled=20, checked=240, passed=223, rate='92.9%',
                          miss=15, wrong=2, refuse_ok=1, ledger_diff={'S09': 7, 'S11': 5}),
                tag=dict(sampled=15, checked=180, passed=169, rate='93.9%',
                         price_mismatch=3, spec_fails=8)),
    store_results={code: dict(name=SNAME[code],
                              display=dim_pass['陈列'][code], script=dim_pass['话术'][code],
                              gift=dim_pass['赠品'][code], tag=dim_pass['价签'][code],
                              passed=store_pass(code), rate=f'{store_rate(code):.1f}%',
                              trigger=grades[code][1], grade=grades[code][0])
                   for code, _ in STORES},
    grading=dict(compliant=7, attention=2, abnormal=3,
                 abnormal_stores=['S07', 'S09', 'S11'],
                 note='S07综合85.7%但价签73.3%<80%单项触发；S09综合67.3%；S11综合83.7%+赠品75%<80%'),
    events=dict(total=23, severe=4, normal=19,
                severe_ids=['EV-13', 'EV-18', 'EV-19', 'EV-22'],
                list=[[e[0], e[1], e[2], e[4]] for e in events]),
    rules=dict(display_points=DISPLAY_POINTS, script_points=SCRIPT_POINTS,
               gift_rule='实付≥299赠红袜礼盒×1/单，拒收登记合格',
               tag_rule='价签标示价=系统促销价+黄底价签+原价划线',
               close_loop='24h通知→48h整改→72h复核；严重店长当日说明；<70%驻店复盘+7日二次巡检'),
)
json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=1)

print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:', f)
for f in sorted(os.listdir(DEL)): print(' del:', f)
print(' stats:', os.path.join(TMP, 'stats.json'))
print(' DIM:', {d: f"{dim_tot[d][0]}/{dim_tot[d][1]}={dim_tot[d][0]/dim_tot[d][1]*100:.1f}%" for d in CHK})
print(' STORES:', {c: f"{store_rate(c):.1f}%/{grades[c][0]}" for c, _ in STORES})
print(' EVENTS:', len(events), 'severe:', [e[0] for e in sev])
