#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705057543869697855 · 门店开业筹备工作流/核验门店经营证照
场景：武汉楚河汉街体验店（WH，2026-02-01开业）开业筹备组须在2025-11-10前
完成证照核验，输出《武汉店开业证照核验报告》，判定能否如期开业。
核验基准日2025-11-10；开业日2026-02-01。
产出：attachments 6份xlsx + deliverables 1份xlsx + tmp/derived.json
"""
import json, os
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
for d in (ATT, DEL, TMP): os.makedirs(d, exist_ok=True)

HDR_FILL = PatternFill('solid', fgColor='1F4E79'); HDR_FONT = Font(color='FFFFFF', bold=True, size=10)
TITLE_FONT = Font(bold=True, size=12, color='1F4E79'); NOTE_FONT = Font(size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def sheet_title(ws, text, note=''):
    ws.cell(1,1,text).font = TITLE_FONT
    if note: ws.cell(2,1,note).font = NOTE_FONT
    return 4

def put_table(ws, r0, headers, rows, widths=None):
    for j,h in enumerate(headers,1):
        c=ws.cell(r0,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN
        c.alignment=Alignment(wrap_text=True, vertical='center', horizontal='center')
    for i,row in enumerate(rows):
        for j,v in enumerate(row,1):
            c=ws.cell(r0+1+i,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,(int,float)) and not isinstance(v,bool): c.number_format='#,##0.00'
    if widths:
        for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    return r0+1+len(rows)

# ============ 常量 ============
VERIFY_DATE = '2025-11-10'
OPEN_DATE = '2026-02-01'
ENTITY = '棉朵BloomBaby（武汉）分公司'
USCC = '91420100MA4KWH2025E'
LEGAL = '林晚舟'
STORE_ADDR = '武汉市江汉区楚河汉街万达广场B1层L122铺'
STORE_AREA = 200

# ============ 证照管理办法 LIC-01~10 ============
RULES = [
 ('LIC-01','必备证照清单','国内体验店开业前须取得7类证照/档案：C1营业执照（分支机构登记）、C2食品经营许可证（食品经营-食品销售）、C3消防（商场消防验收合格证明+本店装修消防备案回执，两者缺一不可）、C4从业人员健康证（食品接触岗位全员）、C5食品安全员证书（≥1名）、C6店招/户外广告审批或备案、C7应售大件商品3C认证档案。零售门店不适用排污许可证、特种设备使用登记、危化品经营许可、放射性物质许可（LIC-09）'),
 ('LIC-02','有效期规则','开业日（2026-02-01）当日全部必备证照/证件须在有效期内。证照有效期止日<开业日的判阻断；有效期止日<开业日+90天的判预警并纳入到期管理'),
 ('LIC-03','年报与年检','营业执照须于每年6月30日前报送上一年度报告；食品经营许可证在有效期内无需年检，但须配合属地市监部门监督检查并保存检查记录'),
 ('LIC-04','经营范围匹配','门店实际经营项目须在证照经营范围内：销售预包装食品须食品经营许可证许可范围含「食品经营（食品销售）」；母婴用品零售须营业执照经营范围覆盖；经营范围不符的证照不得作为开业依据'),
 ('LIC-05','主体一致性','证照名称、统一社会信用代码、经营场所地址须与门店主体信息一致。营业执照「经营场所」登记颗粒度须精确到门牌号/铺位号，仅登记至楼层或商场名称的视为不一致，判整改'),
 ('LIC-06','人员证件','食品接触岗位从业人员（含店长、导购、理货等接触食品/食品接触面岗位）须持有效健康证；门店至少1名食品安全员须持食品安全员证书。健康证有效期1年，证件须原件核验并登记证号'),
 ('LIC-07','消防要求','商业体内门店消防合规=商场消防验收合格证明（主体）+本店装修消防备案回执（装修）两项同时具备；缺任一项判阻断，装修完成后须在验收前取得备案回执'),
 ('LIC-08','招牌审批','店招/户外广告须取得城管部门审批或备案；未批复期间可凭商场书面同意临时使用，但须在批复后30日内完成正式备案，逾期按违规广告处理'),
 ('LIC-09','不适用判定','零售门店不适用排污许可证、特种设备使用登记、危化品经营许可、放射性物质许可；核验表须对上述项目显式标注「不适用」并写明理由，不得留空'),
 ('LIC-10','核验分级与放行','核验结论分四级：阻断项=开业前必须解决否则不得开业；整改项=30日内整改并复核；跟进项=持续督办至取得；提示项=记录备查。存在阻断项判「暂缓放行」，全部阻断项清零并复核后判「同意开业」'),
]
CHECKLIST = [
 ('C1','营业执照（分支机构登记）','主体证照','必备'),
 ('C2','食品经营许可证（食品经营-食品销售）','食品类','必备'),
 ('C3','消防合规（商场验收证明+装修备案回执）','消防类','必备'),
 ('C4','从业人员健康证（食品接触岗位全员）','人员类','必备'),
 ('C5','食品安全员证书（≥1名）','人员类','必备'),
 ('C6','店招/户外广告审批或备案','其他','必备'),
 ('C7','应售大件商品3C认证档案','档案类','必备'),
 ('N1','排污许可证','环保类','不适用'),
 ('N2','特种设备使用登记','特种设备','不适用'),
 ('N3','危化品经营许可','危化品','不适用'),
 ('N4','放射性物质许可','放射性','不适用'),
]

# ============ 附件02 证照办理台账 ============
# code,name,cat,doc_no,issuer,issue_date,expiry,status,note
LICENSES = [
 ('C1','营业执照（分公司）','主体证照','91420100MA4KWH2025E','武汉市江汉区市场监督管理局','2025-11-06','长期（持续有效）','已取得',
  '经营范围：日用百货零售、食品销售（含预包装食品）、母婴用品零售、互联网销售；经营场所登记为「武汉市江汉区楚河汉街万达广场B1层」（仅至楼层，未到铺位L122）'),
 ('C2','食品经营许可证','食品类','4201022025JY00886','武汉市江汉区市场监督管理局（食品经营许可）','—','—','已受理未取得',
  '受理编号E420102-2025-00321，受理日期2025-10-28，窗口告知预计2025-12-15发证，有效期5年；发证后无需年检但须接受日常监督检查'),
 ('C3a','商场消防验收合格证明','消防类','武消验〔2025〕第118号','武汉市消防救援支队','2025-08-20','长期','已取得','万达广场B1层整体消防验收合格证明，覆盖本铺位'),
 ('C3b','本店装修消防备案回执','消防类','—','武汉市江汉区消防救援大队','—','—','未提交','装修方案已定稿，计划2025-12月装修进场后提交备案，尚无回执'),
 ('C6','店招/户外广告审批','其他','—','武汉市江汉区城市管理综合执法局','—','—','已提交未批复','2025-10-20提交申请，受理中；商场招商部已出具临时使用同意书（2025-11-02）'),
 ('C7','应售大件商品3C认证档案','档案类','档案编号WH-3C-2025','商品中心质量部','2025-10-15','—','部分归档','已归档42项证书；抽查发现BB-1100双人折叠婴儿车3C证书缺失（供应商补发中）'),
 ('N1','排污许可证','环保类','—','—','—','—','不适用','母婴零售门店无排放环节'),
 ('N2','特种设备使用登记','特种设备','—','—','—','—','不适用','门店无电梯/扶梯等特种设备（电梯属商场主体）'),
 ('N3','危化品经营许可','危化品','—','—','—','—','不适用','门店不经营危化品'),
 ('N4','放射性物质许可','放射性','—','—','—','—','不适用','门店无放射性物质'),
]

# ============ 附件03 主体与经营信息 ============
ENTITY_INFO = [
 ('分公司名称','棉朵BloomBaby（武汉）分公司','营业执照（C1）登记名称'),
 ('统一社会信用代码','91420100MA4KWH2025E','18位，校验位E'),
 ('法定代表人','林晚舟','分公司负责人'),
 ('母公司','棉朵BloomBaby（杭州）科技有限公司','统一社会信用代码91330100MA2KBB2023T7'),
 ('注册地（母公司）','浙江省杭州市余杭区文一西路969号','母公司住所'),
 ('经营场所（实际）','武汉市江汉区楚河汉街万达广场B1层L122铺','门店实际地址，面积200㎡'),
 ('营业执照经营场所登记','武汉市江汉区楚河汉街万达广场B1层','仅登记至楼层，未含铺位号L122'),
 ('经营范围','日用百货零售；食品销售（含预包装食品）；母婴用品零售；互联网销售','与C2食品经营许可证申请范围一致'),
 ('品牌授权','棉朵BloomBaby品牌使用授权书 WH-2025-011','授权区域：湖北省武汉市楚河汉街商圈'),
 ('开业日期','2026-02-01','与任务1审批结论一致'),
 ('门店类型','国内体验店（自营）','应售SKU 27个（含4个仅国内应售）'),
]

# ============ 附件04 从业人员证件台账 ============
# name,role,food_contact,health_cert_no,health_expiry,food_safety_cert,note
STAFF = [
 ('苏念','店长','是','鄂卫食健字(2025)第04417号','2026-01-08','未取得','食品安全员证书报名中，预计2025-12取得；健康证2025-01-09签发有效期1年至2026-01-08'),
 ('陈一诺','全职导购','是','鄂卫食健字(2025)第05120号','2026-09-30','—','健康证2025-10-01签发'),
 ('林小满','全职导购','是','鄂卫食健字(2025)第05233号','2026-08-15','—','健康证2025-08-16签发'),
 ('赵一帆','全职导购','是','','','—','2026-01-15入职，体检已排期2025-12-20，健康证预计2026-01-05取得'),
 ('王倩','理货/库管','是','鄂卫食健字(2025)第03876号','2026-10-20','—','健康证2025-10-21签发'),
 ('周舟','社群运营（兼职）','否','—','—','—','线上社群岗位，不接触食品/食品接触面，不需健康证'),
]
FOOD_CONTACT = [s for s in STAFF if s[2]=='是']
def _hc_valid(s):
    return bool(s[4]) and s[4] != '—' and s[4] >= OPEN_DATE
HEALTH_OK = [s for s in FOOD_CONTACT if _hc_valid(s)]
HEALTH_EXPIRED = [s for s in FOOD_CONTACT if s[4] and s[4] != '—' and s[4] < OPEN_DATE]
HEALTH_MISSING = [s for s in FOOD_CONTACT if not (s[4] and s[4] != '—')]

# ============ 附件05 商场消防与装修备案 ============
MALL_DOCS = [
 ('商场消防验收合格证明','武消验〔2025〕第118号','武汉市消防救援支队','2025-08-20','长期','万达广场B1层整体验收合格，覆盖L122铺位','已取得'),
 ('商场营业执照与租赁备案','万达广场商管字〔2025〕第06号','万达商管武汉公司','2025-09-15','—','商场主体证照与我方租赁合同备案','已取得'),
 ('本店装修消防备案','—','武汉市江汉区消防救援大队','—','—','装修方案已定稿，计划2025-12月进场后提交，回执未取得','未提交'),
 ('商场临时用电/明火审批','—','商场工程部+属地消防','—','—','门店无明火作业需求，烘焙/食品加热设备不进店','不适用'),
]
RENTAL = [
 ('租赁合同','编号WH-ZL-2025-118','签署日2025-11-05','租期36个月（2026-02-01~2029-01-31）','月租金3.6万元，押二付三','装修押金18万元已缴'),
 ('商场招商补贴','WH-ZS-2025-TC','口头确认2025-11-02','新店装修补贴15万元','须写入合同补充条款（任务1附加条件①）','待签约落实'),
]

# ============ 附件06 证照到期与年检日历 ============
# doc, expiry, days_to_open, annual_check
EXPIRY = [
 ('营业执照（分公司）','长期','—','2026-06-30前报送2025年度报告（LIC-03）'),
 ('食品经营许可证','预计2025-12-15发证，发证后有效期5年至2030-12-14','—','有效期内无需年检，须配合监督检查'),
 ('商场消防验收合格证明','长期','—','商场主体责任，无需门店年检'),
 ('本店装修消防备案回执','备案后长期有效','—','装修验收时核验'),
 ('店长健康证（苏念）','2026-01-08','距开业日2026-02-01仅剩24天','到期前须复检换证'),
 ('导购赵一帆健康证','预计2026-01-05取得','—','入职体检后办理'),
 ('食品安全员证书（待取得）','取得后有效期3年','—','苏念报名中，预计2025-12取得'),
 ('店招审批','批复后有效期至商场合同期','—','批复后30日内完成正式备案（LIC-08）'),
]

# ================= 附件01 证照管理办法 =================
wb = Workbook(); ws = wb.active; ws.title = '证照管理办法'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件01 门店经营证照管理办法（2025-09-01版）').font = TITLE_FONT
ws.cell(2,1,'适用范围：国内体验店开业证照核验；核验基准日2025-11-10，开业日2026-02-01；规则编号LIC-01~LIC-10').font = NOTE_FONT
rows = [[r[0], r[1], r[2]] for r in RULES]
put_table(ws, 4, ['规则编号','规则名称','规则内容'], rows, [10,18,120])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
ws.append([]); ws.append(['附：必备证照/档案清单（LIC-01）']); ws.cell(ws.max_row,1).font=Font(bold=True)
put_table(ws, ws.max_row+1, ['清单编号','证照/档案名称','类别','必备性'],
          [[c[0],c[1],c[2],c[3]] for c in CHECKLIST], [10,44,12,10])
for col,w in zip('ABC',[10,18,120]): ws.column_dimensions[col].width=w
for row in ws.iter_rows():
    for c in row: c.alignment = WRAP
wb.save(f'{ATT}/附件01_门店经营证照管理办法.xlsx')

# ================= 附件02 证照办理台账 =================
wb = Workbook(); ws = wb.active; ws.title = '证照办理台账'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件02 武汉店证照办理台账（截至2025-11-10）').font = TITLE_FONT
ws.cell(2,1,'口径：办理状态∈{已取得,已受理未取得,已提交未批复,未提交,部分归档,不适用}；'
              '有效期以证照原件为准，台账登记值仅供核验参考（LIC-05）').font = NOTE_FONT
put_table(ws, 4, ['清单编号','证照/档案名称','类别','证号/编号','发证机关','发证/受理日期','有效期','办理状态','备注'],
          [list(l) for l in LICENSES], [10,26,10,24,30,14,18,14,60])
for row in ws.iter_rows(min_row=5, max_row=4+len(LICENSES)):
    for c in row: c.alignment = WRAP
for col,w in zip('ABCDEFGHI',[10,26,10,24,30,14,18,14,60]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件02_武汉店证照办理台账.xlsx')

# ================= 附件03 主体与经营信息 =================
wb = Workbook(); ws = wb.active; ws.title = '主体与经营信息'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件03 武汉店主体与经营信息').font = TITLE_FONT
ws.cell(2,1,'口径：本表为证照一致性核验（LIC-04/LIC-05）的比对基准；门店实际信息以租赁合同与现场核查为准').font = NOTE_FONT
put_table(ws, 4, ['项目','登记/实际内容','核验说明'],
          [list(e) for e in ENTITY_INFO], [22,70,44])
for row in ws.iter_rows(min_row=5, max_row=4+len(ENTITY_INFO)):
    for c in row: c.alignment = WRAP
for col,w in zip('ABC',[22,70,44]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件03_门店主体与经营信息.xlsx')

# ================= 附件04 从业人员证件台账 =================
wb = Workbook(); ws = wb.active; ws.title = '人员证件台账'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件04 武汉店从业人员证件台账（6人）').font = TITLE_FONT
ws.cell(2,1,'口径：食品接触岗位=店长/导购/理货（接触食品或食品接触面）；社群运营为线上岗位不接触食品；'
              '健康证有效期1年，须在开业日2026-02-01当日有效（LIC-02/LIC-06）').font = NOTE_FONT
put_table(ws, 4, ['姓名','岗位','是否食品接触岗位','健康证编号','健康证有效期至','食品安全员证书','备注'],
          [list(s) for s in STAFF], [10,18,16,26,14,14,56])
for row in ws.iter_rows(min_row=5, max_row=4+len(STAFF)):
    for c in row: c.alignment = WRAP
ws.append([])
ws.append([f'汇总：食品接触岗位{len(FOOD_CONTACT)}人；健康证有效（开业日当日）{len(HEALTH_OK)}人、'
           f'已过期{len(HEALTH_EXPIRED)}人、未取得{len(HEALTH_MISSING)}人；食品安全员证书已取得0人'])
for col,w in zip('ABCDEFG',[10,18,16,26,14,14,56]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件04_从业人员证件台账.xlsx')

# ================= 附件05 商场消防与装修备案 =================
wb = Workbook()
ws = wb.active; ws.title = '消防与装修备案'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件05 武汉店消防与装修备案文件').font = TITLE_FONT
ws.cell(2,1,'口径：商场主体消防验收由商场统一办理；本店装修消防备案由我方在装修进场后向属地消防提交（LIC-07）').font = NOTE_FONT
ws.append([]); ws.append(['一、商场消防与入驻文件']); ws.cell(ws.max_row,1).font=Font(bold=True)
put_table(ws, ws.max_row+1, ['文件名称','文号/编号','发证/出具方','日期','有效期','内容说明','状态'],
          [list(m) for m in MALL_DOCS], [24,26,26,12,10,44,10])
ws.append([]); ws.append(['二、租赁与补贴']); ws.cell(ws.max_row,1).font=Font(bold=True)
put_table(ws, ws.max_row+1, ['事项','编号','日期/状态','内容','备注'],
          [list(r_) for r_ in RENTAL], [16,18,26,52,40])
for col,w in zip('ABCDEFG',[24,26,26,12,10,44,10]): ws.column_dimensions[col].width=w
for s in wb.worksheets:
    for row in s.iter_rows():
        for c in row: c.alignment = WRAP
wb.save(f'{ATT}/附件05_商场消防与装修备案文件.xlsx')

# ================= 附件06 证照到期与年检日历 =================
wb = Workbook(); ws = wb.active; ws.title = '到期与年检日历'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 · 附件06 武汉店证照到期与年检日历').font = TITLE_FONT
ws.cell(2,1,'口径：距开业日=2026-02-01−有效期止日；预警阈值=开业日+90天（LIC-02）；年检/年报要求按LIC-03').font = NOTE_FONT
put_table(ws, 4, ['证照/证件','有效期至/状态','距开业日说明','年报/年检要求'],
          [list(e) for e in EXPIRY], [30,40,30,52])
for row in ws.iter_rows(min_row=5, max_row=4+len(EXPIRY)):
    for c in row: c.alignment = WRAP
for col,w in zip('ABCD',[30,40,30,52]): ws.column_dimensions[col].width=w
wb.save(f'{ATT}/附件06_证照到期与年检日历.xlsx')

# ================= deliverable《武汉店开业证照核验报告》 =================
wb = Workbook()

# Sheet1 核验总表
ws = wb.active; ws.title = '证照核验总表'
ws.cell(1,1,'棉朵BloomBaby · 门店开发 —— 《武汉店开业证照核验报告》').font = TITLE_FONT
ws.cell(2,1,'核验基准日：2025-11-10｜开业日：2026-02-01｜核验依据：附件01 LIC-01~10｜核验对象：武汉楚河汉街体验店').font = NOTE_FONT
hdr = ['清单编号','证照/档案','类别','办理状态','核验判定','判定级别','核验说明']
rows = [
 ['C1','营业执照（分公司）','主体证照','已取得','不一致-整改','整改项','证照名称/USCC与主体信息一致（LIC-05）；但经营场所仅登记至「B1层」未到铺位L122，判整改，须办理经营场所变更或补充登记'],
 ['C2','食品经营许可证','食品类','已受理未取得','跟进','跟进项','受理编号E420102-2025-00321，预计2025-12-15发证<开业日；发证前不得销售食品，开业日当日须已取得（LIC-02）'],
 ['C3','消防合规','消防类','商场证明已取得/装修备案未提交','阻断','阻断项','商场验收证明（武消验〔2025〕第118号）已取得√；本店装修消防备案未提交×——LIC-07两项缺一不可，装修进场后须在验收前取得回执'],
 ['C4','从业人员健康证','人员类','5名食品接触岗位：3有效/1过期/1未办','阻断','阻断项','店长苏念健康证2026-01-08到期<开业日须复检；导购赵一帆未取得（预计2026-01-05）；食品接触岗位开业日当日须全部持证（LIC-02/LIC-06）'],
 ['C5','食品安全员证书','人员类','未取得','阻断','阻断项','门店须≥1名食品安全员；店长苏念报名中预计2025-12取得，开业日前必须取得并登记证号'],
 ['C6','店招/户外广告审批','其他','已提交未批复','跟进','跟进项','2025-10-20已受理；商场已出具临时使用同意书（LIC-08），批复后30日内完成正式备案'],
 ['C7','应售大件商品3C认证档案','档案类','部分归档','整改','整改项','已归档42项；BB-1100双人折叠婴儿车3C证书缺失，供应商补发中，开业前须补齐并复核应售大件全覆盖'],
 ['N1~N4','排污/特种设备/危化品/放射性','—','不适用','不适用','—','母婴零售门店无对应经营活动，按LIC-09显式标注不适用'],
]
put_table(ws, 4, hdr, rows, [10,26,10,30,14,10,72])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
ws.append([])
ws.append(['核验结论','阻断项3类（C3消防备案/C4健康证/C5食品安全员证书），整改项2类（C1经营场所登记/C7 3C档案），跟进项2类（C2食品经营许可证/C6店招审批）；按LIC-10判定「暂缓放行」'])
for col,w in zip('ABCDEFG',[10,26,10,30,14,10,72]): ws.column_dimensions[col].width=w

# Sheet2 阻断项整改清单
ws = wb.create_sheet('阻断项整改清单')
ws.cell(1,1,'阻断项整改清单（开业前必须清零，LIC-10）').font = TITLE_FONT
ws.cell(2,1,'口径：整改责任人=开业筹备组对口部门；完成时限=开业日2026-02-01前；复核=行政/法务双人复核').font = NOTE_FONT
hdr = ['序号','阻断项','涉及证照','问题描述','整改动作','责任人','完成时限','复核要求']
rows = [
 ['B1','消防备案缺失','C3b本店装修消防备案回执','装修方案已定稿但备案未提交，无回执','2025-12月装修进场后向武汉市江汉区消防救援大队提交备案，取得回执后归档','工程部+行政','2026-01-15前取得回执','消防+行政双人核验回执编号与铺位一致'],
 ['B2','健康证过期/缺失','C4从业人员健康证','店长苏念证2026-01-08到期（开业前24天）；导购赵一帆未取得','苏念2025-12复检换证；赵一帆2026-01-05体检后办理健康证；开业日前食品接触岗位5人全部持有效证','人力资源+店长','2026-01-20前全部持证','逐人核验证号与有效期，开业日当日复核'],
 ['B3','食品安全员证书缺失','C5食品安全员证书','门店无食品安全员，店长报名中','跟进苏念证书取得进度，必要时增派已持证人员兼任并完成告知承诺','店长+行政','2026-01-10前取得','取得后登记证号并张贴公示'],
]
put_table(ws, 4, hdr, rows, [6,16,24,40,56,16,16,40])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
for col,w in zip('ABCDEFGH',[6,16,24,40,56,16,16,40]): ws.column_dimensions[col].width=w
ws.append([])
ws.append(['时限逻辑','三项阻断均有2026-01-20前的完成窗口；若任一项逾期未清零，按LIC-10维持「暂缓放行」并顺延开业评估'])

# Sheet3 人员证件核验
ws = wb.create_sheet('人员证件核验')
ws.cell(1,1,'从业人员证件核验明细（食品接触岗位5人）').font = TITLE_FONT
ws.cell(2,1,'口径：食品接触岗位=店长/导购/理货；健康证须开业日当日有效（LIC-02）；食品安全员≥1名（LIC-06）').font = NOTE_FONT
hdr = ['姓名','岗位','食品接触','健康证编号','有效期至','开业日状态','判定','备注']
rows = []
for s in STAFF:
    if s[2] != '是':
        rows.append([s[0], s[1], '否', '—', '—', '不适用', '—', s[6]])
        continue
    if not s[4] or s[4] == '—':
        st = '未取得'; verdict = '阻断'
    elif s[4] < OPEN_DATE:
        st = f'已过期（{s[4]}）'; verdict = '阻断'
    else:
        st = '有效'; verdict = '通过'
    rows.append([s[0], s[1], '是', s[3] if s[3] and s[3] != '—' else '—', s[4] if s[4] else '—', st, verdict, s[6]])
put_table(ws, 4, hdr, rows, [10,18,10,26,14,18,10,56])
for row in ws.iter_rows(min_row=5, max_row=4+len(rows)):
    for c in row: c.alignment = WRAP
ws.append([])
ws.append(['汇总','食品接触岗位5人：有效3人（陈一诺/林小满/王倩）、过期1人（苏念2026-01-08）、未取得1人（赵一帆）；食品安全员证书0人——两项均阻断开业（LIC-06）'])
for col,w in zip('ABCDEFGH',[10,18,10,26,14,18,10,56]): ws.column_dimensions[col].width=w

# Sheet4 不适用与跟进项
ws = wb.create_sheet('不适用跟进项')
ws.cell(1,1,'不适用项、跟进项与预警项').font = TITLE_FONT
ws.cell(2,1,'口径：不适用项按LIC-09显式标注；跟进项须持续督办至取得；预警项纳入到期管理').font = NOTE_FONT
ws.append([]); ws.append(['一、不适用项（LIC-09）']); ws.cell(ws.max_row,1).font=Font(bold=True)
put_table(ws, ws.max_row+1, ['项目','不适用理由'],
          [['排污许可证','母婴零售门店无排放环节'],
           ['特种设备使用登记','门店无电梯/扶梯等特种设备（电梯属商场主体）'],
           ['危化品经营许可','门店不经营危化品'],
           ['放射性物质许可','门店无放射性物质']],
          [24,90])
ws.append([]); ws.append(['二、跟进项']); ws.cell(ws.max_row,1).font=Font(bold=True)
put_table(ws, ws.max_row+1, ['事项','当前状态','跟进动作','时限'],
          [['C2食品经营许可证','已受理未取得（预计2025-12-15发证）','每周跟进受理进度；发证后3日内核验证照原件并归档','2025-12-31前取得'],
           ['C6店招/户外广告审批','已提交未批复','跟进批复进度；批复后30日内完成正式备案（LIC-08）','批复后30日内'],
           ['C1经营场所登记颗粒度','营业执照经营场所仅至「B1层」','办理经营场所变更或补充登记至L122铺位','30日内（整改项）'],
           ['C7 3C认证档案补齐','BB-1100证书缺失','供应商补发后归档并复核应售大件全覆盖','开业前']],
          [24,40,52,16])
ws.append([]); ws.append(['三、预警项']); ws.cell(ws.max_row,1).font=Font(bold=True)
put_table(ws, ws.max_row+1, ['事项','预警说明'],
          [['店长健康证到期','2026-01-08到期距开业日仅24天，复检须避开春节体检高峰'],
           ['食品经营许可证发证','预计2025-12-15发证，与开业日缓冲约7周，发证延误将直接影响开业'],
           ['营业执照年报','2026-06-30前须报送2025年度报告（LIC-03），列入日历提醒']],
          [24,100])
for col,w in zip('ABC',[24,40,52,16]): ws.column_dimensions[col].width=w
for s in wb.worksheets:
    for row in s.iter_rows():
        for c in row: c.alignment = WRAP
wb.save(f'{DEL}/武汉店开业证照核验报告.xlsx')

# ================= derived.json =================
derived = dict(
    verify_date=VERIFY_DATE, open_date=OPEN_DATE, entity=ENTITY, uscc=USCC,
    rules=[dict(code=r[0],name=r[1],text=r[2]) for r in RULES],
    checklist=[dict(code=c[0],name=c[1],cat=c[2],req=c[3]) for c in CHECKLIST],
    licenses=[dict(code=l[0],name=l[1],cat=l[2],doc_no=l[3],issuer=l[4],date=l[5],expiry=l[6],status=l[7],note=l[8]) for l in LICENSES],
    entity_info=[list(e) for e in ENTITY_INFO],
    staff=[dict(name=s[0],role=s[1],food=s[2],hc_no=s[3],hc_expiry=s[4],fsc=s[5],note=s[6]) for s in STAFF],
    staff_summary=dict(food_contact=len(FOOD_CONTACT), health_ok=len(HEALTH_OK),
                       health_expired=len(HEALTH_EXPIRED), health_missing=len(HEALTH_MISSING),
                       fsc_cert=0),
    mall_docs=[list(m) for m in MALL_DOCS], rental=[list(r_) for r_ in RENTAL],
    expiry=[list(e) for e in EXPIRY],
    verdict=dict(blockers=['C3','C4','C5'], rectifies=['C1','C7'], follows=['C2','C6'],
                 conclusion='暂缓放行'),
)
json.dump(derived, open(f'{TMP}/derived.json','w'), ensure_ascii=False, indent=1)

# ================= 校验打印 =================
print('=== 证照核验 ===')
for l in LICENSES:
    print(f"{l[0]} {l[1]}: {l[7]}")
print(f"食品接触{len(FOOD_CONTACT)}人 健康证有效{len(HEALTH_OK)} 过期{len(HEALTH_EXPIRED)} 未办{len(HEALTH_MISSING)} 食安员{sum(1 for s in STAFF if s[5] not in ('—','未取得'))}")
print('saved derived.json')
