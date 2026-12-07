#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056379748585243 · 供应商准入工作流/创建供应商主数据
场景：棉朵BloomBaby 批次 ONB-2026-01「2026年货节备货季新供应商准入建档」，
20家申请进入主数据创建环节。采购专员按 MD-01~10 字段规范、CL-01~08 清洗规则、
RK-01~04 查重规则、TB-01~04/RJ-01~02 处理规则，输出《供应商主数据创建工作簿》。
基准日 2025-12-01。产出：attachments 5份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本确定性计算。
"""
import json, os, re, datetime
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

BASE_DATE = '2025-12-01'

# ============ 统一社会信用代码校验位（GB 32100-2015） ============
CC_CHARS = '0123456789ABCDEFGHJKLMNPQRTUWXY'   # 31字符，排除 I/O/Z/S/V
CC_WEIGHTS = [1,3,9,27,19,26,16,17,20,29,25,13,8,24,10,30,28]
def cc_check_digit(prefix17):
    s = sum(CC_WEIGHTS[i] * CC_CHARS.index(prefix17[i]) for i in range(17))
    return CC_CHARS[s % 31]
def make_cc(prefix17):
    prefix17 = prefix17.ljust(17, '0')[:17]
    return prefix17 + cc_check_digit(prefix17)
def cc_valid(code):
    if len(code) != 18 or any(c not in CC_CHARS for c in code): return False
    return code[17] == cc_check_digit(code[:17])

# ============ 字段规范（附件01 数据源） ============
FIELDS = [
 ('F-01','申请编号','AP-YYYY-NNN','是','准入系统生成，不可修改'),
 ('F-02','公司全称','工商注册全称（含组织形式后缀）','是','与营业执照一致'),
 ('F-03','统一社会信用代码','18位，GB32100-2015校验位合法','是','大写存储'),
 ('F-04','法定代表人','姓名','是','与营业执照一致'),
 ('F-05','联系人','姓名','是','采购对接人'),
 ('F-06','联系电话','11位手机号（1开头）','是','CL-02标准化'),
 ('F-07','省份','标准行政区划全称','是','CL-04标准化'),
 ('F-08','城市','标准行政区划全称','是','须与省份匹配'),
 ('F-09','注册地址','详细地址','是','与营业执照一致'),
 ('F-10','收货地址','详细地址','否','可与注册地址相同'),
 ('F-11','主营类目','一级类目','是','纸尿裤/奶瓶辅食/床品家居/洗护/玩具/出行配件'),
 ('F-12','申请合作SKU','SKU编码，1~3个','是','须存在于SKU总表'),
 ('F-13','注册资本','数值（万元），两位小数','是','CL-05数值化'),
 ('F-14','参保人数','正整数','是',''),
 ('F-15','成立日期','YYYY-MM-DD','是',''),
 ('F-16','纳税人识别号','税务登记号','是','TB-04：一般纳税人=统一社会信用代码'),
 ('F-17','开户银行','银行全称','是',''),
 ('F-18','银行账号','16~19位纯数字','是','TB-03校验'),
 ('F-19','开户名称','银行账户户名','是','CL-07须与公司全称一致'),
 ('F-20','发票类型','可开专票/仅普票','是',''),
 ('F-21','结算方式','月结30天/月结45天/现款','是',''),
 ('F-22','申请日期','YYYY-MM-DD','是','批次受理日'),
]
REQUIRED = [f[0] for f in FIELDS if f[3] == '是']

# ============ 现有供应商台账 SUP-001~020（附件03 数据源） ============
# code,name,prov,city,credit,tax,phone,category,status
EXISTING = [
 ('SUP-001','恒康纸尿裤有限公司','江苏省','南通市',make_cc('91320600MA1F0001'),make_cc('91320600MA1F0001'),'13862880001','纸尿裤/湿巾','在供'),
 ('SUP-002','可靠卫生用品有限公司','安徽省','蚌埠市',make_cc('91340600MA1F0002'),make_cc('91340600MA1F0002'),'13955220002','纸尿裤/无纺布','在供'),
 ('SUP-003','益优无纺材料有限公司','浙江省','温州市',make_cc('91330300MA1F0003'),make_cc('91330300MA1F0003'),'13757730003','无纺布/卫生用品','在供'),
 ('SUP-004','洁柔无纺制品有限公司','浙江省','绍兴市',make_cc('91330600MA1F0004'),make_cc('91330600MA1F0004'),'13667540004','无纺布/卫生用品','在供'),
 ('SUP-005','美婴护理用品有限公司','广东省','广州市',make_cc('91440100MA1F0005'),make_cc('91440100MA1F0005'),'13580050005','纸尿裤/护理用品','在供'),
 ('SUP-006','洁立卫生用品有限公司','山东省','潍坊市',make_cc('91370700MA1F0006'),make_cc('91370700MA1F0006'),'15605360006','纸尿裤/无纺布','在供'),
 ('SUP-007','安尔康护理用品有限公司','河北省','沧州市',make_cc('91330900MA1F0007'),make_cc('91330900MA1F0007'),'15030770007','纸尿裤/卫生用品','在供'),
 ('SUP-008','天然卫材卫生用品有限公司','四川省','成都市',make_cc('91510100MA1F0008'),make_cc('91510100MA1F0008'),'18980680008','纸尿裤/卫生用品','在供'),
 ('SUP-009','博斯特无纺制品有限公司','江苏省','南通市',make_cc('91320600MA1F0009'),make_cc('91320600MA1F0009'),'13814590009','无纺布/卫生用品','暂停'),
 ('SUP-010','康舒宝卫生用品有限公司','福建省','厦门市',make_cc('91350200MA1F0010'),make_cc('91350200MA1F0010'),'1395920010','纸尿裤/卫生用品','在供'),
 ('SUP-011','爱倍初护理用品有限公司','浙江省','杭州市',make_cc('91330100MA1F0011'),make_cc('91330100MA1F0011'),'15857110011','纸尿裤/护理用品','在供'),
 ('SUP-012','顺洁卫生用品有限公司','广东省','佛山市',make_cc('91440600MA1F0012'),make_cc('91440600MA1F0012'),'13726350012','卫生用品/无纺布','在供'),
 ('SUP-013','美晨护理用品有限公司','北京市','北京市',make_cc('91110100MA1F0013'),make_cc('91110100MA1F0013'),'13910030013','纸尿裤/卫生用品','在供'),
 ('SUP-014','乳畅婴童用品有限公司','浙江省','宁波市',make_cc('91330200MA1F0014'),make_cc('91330200MA1F0014'),'13657440014','奶瓶/辅食器具','在供'),
 ('SUP-015','贝舒婴童家居有限公司','广东省','佛山市',make_cc('91440600MA1F0015'),make_cc('91440600MA1F0015'),'13578900015','床品/家居','在供'),
 ('SUP-016','润泽日化有限公司','江苏省','扬州市','91321000MA1F0016','91321000MA1F0016','13751420016','洗护','在供'),
 ('SUP-017','智玩教育科技有限公司','广东省','深圳市',make_cc('91440300MA1F0017'),make_cc('91440300MA1F0017'),'15889670017','玩具','在供'),
 ('SUP-018','远行母婴出行用品有限公司','浙江省','金华市',make_cc('91330700MA1F0018'),make_cc('91330700MA1F0018'),'13957980018','出行配件','在供'),
 ('SUP-019','唯品家居纺织有限公司','江苏省','常州市',make_cc('91320400MA1F0019'),make_cc('91320400MA1F0019'),'13606190019','床品/家居','在供'),
 ('SUP-020','纯护健康科技有限公司','上海市','上海市','91310100MA1F0020','91310100MA1F0020','13917200020','洗护','在供'),
]
# 修正两处手误：SUP-016/020 应调用 make_cc
EXISTING[15] = ('SUP-016','润泽日化有限公司','江苏省','扬州市',make_cc('91321000MA1F0016'),make_cc('91321000MA1F0016'),'13751420016','洗护','在供')
EXISTING[19] = ('SUP-020','纯护健康科技有限公司','上海市','上海市',make_cc('91310100MA1F0020'),make_cc('91310100MA1F0020'),'13917200020','洗护','在供')

# ============ 20家新供应商准入申请（附件02 数据源） ============
# 字段与 FIELDS 对应：ap,name,cc,legal,contact,phone,prov,city,addr,haddr,cat,sku,
#                    cap,insured,founded,tax,bank,acct,acct_name,inv,settle,adate,note
A = []
def app(**kw): A.append(kw)

app(ap='AP-2026-001', name='软糯卫生材料有限公司', cc=make_cc('91330500MA1F0101'), legal='李秀兰',
    contact='王芳', phone='13867230001', prov='浙江省', city='湖州市',
    addr='浙江省湖州市吴兴区织里镇晨光路88号', haddr='同注册地址', cat='纸尿裤/湿巾', sku='NB-DB01,FW-80',
    cap=3000, insured=150, founded='2019-04-12', tax=make_cc('91330500MA1F0101'),
    bank='中国工商银行湖州分行', acct='1202024501102098371', acct_name='软糯卫生材料有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-05', note='无纺布+锁水层自产')
app(ap='AP-2026-002', name='安诺护理用品有限公司', cc=make_cc('91341600MA1F0102'), legal='张伟民',
    contact='刘洋', phone='13955221102', prov='安徽省', city='亳州市',
    addr='安徽省亳州市谯城区芍花路126号', haddr='同注册地址', cat='纸尿裤/湿巾', sku='NB-DB02,NB-Pull',
    cap=5000, insured=260, founded='2016-08-22', tax=make_cc('91341600MA1F0102'),
    bank='中国建设银行亳州分行', acct='1055260110238845120', acct_name='安诺护理用品有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-06', note='高端线NB+已通过国内商超供货')
app(ap='AP-2026-003', name='康贝贝卫生用品有限公司', cc=make_cc('91330900MA1F0007'), legal='孙立新',
    contact='赵磊', phone='15030776666', prov='河北省', city='沧州市',
    addr='河北省沧州市泊头市交通路55号', haddr='同注册地址', cat='纸尿裤/湿巾', sku='NB-DB01',
    cap=4500, insured=210, founded='2017-03-10', tax=make_cc('91330900MA1F0007'),
    bank='中国农业银行沧州分行', acct='103456789012345678', acct_name='康贝贝卫生用品有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-07', note='渠道推荐，要求尽快建档')
app(ap='AP-2026-004', name='柔棉时代纺织有限公司', cc=make_cc('91320600MA1F0104'), legal='陈美玲',
    contact='林晓彤', phone='13814671104', prov='江苏省', city='南通市',
    addr='江苏省南通市崇川区幸福北路66号', haddr='同注册地址', cat='床品/家居', sku='BS-4P,MP-60',
    cap=2000, insured=120, founded='2020-02-18', tax=make_cc('91320600MA1F0104'),
    bank='中国银行南通分行', acct='621785610204883455', acct_name='柔棉时代纺织有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-08', note='婴儿床品A类面料')
app(ap='AP-2026-005', name='初棉乳业有限公司', cc=make_cc('91330700MA1F0105'), legal='陈立群',
    contact='何静', phone='13957991105', prov='浙江省', city='金华市',
    addr='浙江省金华市婺城区秋滨街道工农路21号', haddr='同注册地址', cat='奶瓶/辅食器具', sku='BF-150,SC-250',
    cap=1500, insured=80, founded='2021-06-30', tax=make_cc('91330700MA1F0105'),
    bank='宁波银行金华分行', acct='781562039884102566', acct_name='初棉乳业有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-10', note='PPSU奶瓶基材')
app(ap='AP-2026-006', name='喂呀实业有限公司', cc=make_cc('91442000MA1F0106'), legal='黄志强',
    contact='吴敏', phone='138 2556 7890', prov='广东省', city='中山市',
    addr='广东省中山市小榄镇工业大道北9号', haddr='同注册地址', cat='奶瓶/辅食器具', sku='FM-02,PT-03',
    cap=2500, insured=140, founded='2018-11-05', tax=make_cc('91442000MA1F0106'),
    bank='中国工商银行中山分行', acct='1209223409882155344', acct_name='喂呀实业有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-11', note='辅食机代工经验5年')
app(ap='AP-2026-007', name='安睡家纺有限公司', cc=make_cc('91510100MA1F0107'), legal='罗建军',
    contact='唐丽', phone='18980667707', prov='四川省', city='成都市',
    addr='四川省成都市双流区西航港街道腾飞大道100号', haddr='同注册地址', cat='床品/家居', sku='CM-90,SW-01',
    cap=1800, insured=95, founded='2019-09-14', tax=make_cc('91510100MA1F0107'),
    bank='中国建设银行成都分行', acct='510501123456789012', acct_name='安睡家纺有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-12', note='护脊床垫OEM')
app(ap='AP-2026-008', name='童乐积木科技有限公司', cc='91510200MA1F108', legal='郑凯文',
    contact='谢婉婷', phone='13308006608', prov='福建省', city='厦门市',
    addr='福建省厦门市集美区杏林湾路99号', haddr='同注册地址', cat='玩具', sku='TK-100,SW-60',
    cap=1200, insured=70, founded='2022-05-20', tax='91510200MA1F108',
    bank='兴业银行厦门分行', acct='2160200399887712', acct_name='童乐积木科技有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-13', note='EN71检测中')
app(ap='AP-2026-009', name='润护宝日化有限公司', cc=make_cc('91420100MA1F0109'), legal='冯国栋',
    contact='褚晓燕', phone='13707110009', prov='湖北省', city='武汉市',
    addr='湖北省武汉市东西湖区吴家山产业园8栋', haddr='同注册地址', cat='洗护', sku='BS-300,CM-50',
    cap=2200, insured=110, founded='2017-12-08', tax=make_cc('91420100MA1F0109'),
    bank='招商银行武汉分行', acct='755988123450009876', acct_name='润护宝日化有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-14', note='二类婴儿洗发沐浴')
app(ap='AP-2026-010', name='轻步出行用品有限公司', cc=make_cc('91330700MA1F0110'), legal='韩立诚',
    contact='曹丽娟', phone='13957992210', prov='浙江省', city='义乌市',
    addr='浙江省义乌市佛堂镇新塘路33号', haddr='同注册地址', cat='出行配件', sku='HT-01,BB-Rain',
    cap=1600, insured=90, founded='2020-08-19', tax=make_cc('91330700MA1F0110'),
    bank='稠州银行义乌分行', acct='309988112233445566', acct_name='轻步出行用品有限公司',
    inv='可开专票', settle='现款', adate='2025-11-15', note='婴儿背带/推车配件')
app(ap='AP-2026-011', name='初见婴童用品有限公司', cc=make_cc('91320500MA1F0111'), legal='沈国平',
    contact='韩雪梅', phone='13646231111', prov='浙江', city='苏州市',
    addr='江苏省苏州市吴中区胥口镇孙武路128号', haddr='同注册地址', cat='床品/家居', sku='BS-4P,MP-60',
    cap=1300, insured=75, founded='2021-03-25', tax=make_cc('91320500MA1F0111'),
    bank='江苏银行苏州分行', acct='207777123456789001', acct_name='初见婴童用品有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-17', note='申请表省份误填')
app(ap='AP-2026-012', name='健优纸品有限公司', cc=make_cc('91370100MA1F0112'), legal='高永强',
    contact='崔丽华', phone='15605362212', prov='山东省', city='济南市',
    addr='山东省济南市历城区港西工业园纬五路12号', haddr='同注册地址', cat='纸尿裤/湿巾', sku='FW-80,NB-DB01',
    cap=3500, insured=180, founded='2015-10-30', tax=make_cc('91370100MA1F0112'),
    bank='中国工商银行济南分行', acct='160202098877665544', acct_name='健优纸品有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-18', note='湿巾大单可优先')
app(ap='AP-2026-013', name='守护者母婴用品有限公司', cc=make_cc('91310100MA1F0113'), legal='潘志远',
    contact='董文静', phone='13917223313', prov='上海市', city='上海市',
    addr='上海市嘉定区安亭镇园大路55号', haddr='同注册地址', cat='洗护', sku='BS-300',
    cap=1000, insured=60, founded='2023-01-15', tax='',
    bank='上海银行嘉定支行', acct='313066889900112233', acct_name='守护者母婴用品有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-19', note='新设小微，税号待补')
app(ap='AP-2026-014', name='棉初实业有限公司', cc=make_cc('91330700MA1F0114'), legal='陈立群',
    contact='何静', phone='13957991105', prov='浙江省', city='金华市',
    addr='浙江市金华市婺城区秋滨街道工农路21号附7号', haddr='同注册地址', cat='奶瓶/辅食器具', sku='BF-250,SC-250',
    cap=800, insured=40, founded='2022-09-01', tax=make_cc('91330700MA1F0114'),
    bank='浙江农商银行金华分行', acct='201988776655443322', acct_name='棉初实业有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-20', note='同一实控人第二主体')
app(ap='AP-2026-015', name='乐沐家居用品有限公司', cc=make_cc('91440600MA1F0115'), legal='梁国栋',
    contact='宋佳琪', phone='13726354415', prov='广东省', city='佛山市',
    addr='广东省佛山市南海区里水镇盐步工业区A6栋', haddr='同注册地址', cat='床品/家居', sku='BS-4P,CM-90',
    cap=2800, insured=160, founded='2016-05-17', tax=make_cc('91440600MA1F0115'),
    bank='中国工商银行佛山分行', acct='440200112233445566', acct_name='乐沐家居用品有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-21', note='床品+床垫组合供货')
app(ap='AP-2026-016', name='安睡伴婴童用品有限公司', cc=make_cc('91430100MA1F0116'), legal='曾庆华',
    contact='彭丽萍', phone='13874067716', prov='湖南省', city='长沙市',
    addr='湖南省长沙市雨花区机电市场A区18栋', haddr='同注册地址', cat='出行配件', sku='HT-01,BB-Rain',
    cap=900, insured=55, founded='2022-11-11', tax=make_cc('91430100MA1F0116'),
    bank='中国建设银行长沙分行', acct='731045566778899001', acct_name='安睡伴婴童用品有限公司',
    inv='可开专票', settle='现款', adate='2025-11-24', note='背带小单起订')
app(ap='AP-2026-017', name='安诺护理用品有限公司亳州分公司', cc=make_cc('91341600MA1F0102'), legal='张伟民',
    contact='刘洋', phone='13955221102', prov='安徽省', city='亳州市',
    addr='安徽省亳州市谯城区芍花路126号', haddr='同注册地址', cat='纸尿裤/湿巾', sku='NB-DB01',
    cap=5000, insured=260, founded='2016-08-22', tax=make_cc('91341600MA1F0102'),
    bank='中国建设银行亳州分行', acct='1055260110238845120', acct_name='安诺护理用品有限公司亳州分公司',
    inv='可开专票', settle='月结30天', adate='2025-11-25', note='与AP-002同主体重复提交')
app(ap='AP-2026-018', name='小法师玩具有限公司', cc=make_cc('91440300MA1F0118'), legal='冯晓东',
    contact='董佳妮', phone='13723778818', prov='广东省', city='深圳市',
    addr='广东省深圳市宝安区西乡街道宝安大道5010号', haddr='同注册地址', cat='玩具', sku='TK-100,TK-Xmas',
    cap=3500, insured=200, founded='2014-07-08', tax=make_cc('91440300MA1F0118'),
    bank='招商银行深圳分行', acct='755923456789012345', acct_name='小法师玩具有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-26', note='积木+节日限定款')
app(ap='AP-2026-019', name='温润护理科技有限公司', cc=make_cc('91510100MA1F0119'), legal='石磊',
    contact='贺敏', phone='18908221119', prov='四川省', city='成都市',
    addr='四川省成都市温江区柳城经济开发区科创路18号', haddr='同注册地址', cat='洗护', sku='CM-50',
    cap=1500, insured=85, founded='2020-04-16', tax=make_cc('91510100MA1F0119'),
    bank='成都银行温江支行', acct='', acct_name='温润护理科技有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-27', note='护臀膏，银行账号待补')
app(ap='AP-2026-020', name='悦芽家纺有限公司', cc=make_cc('91330200MA1F0120'), legal='毛国安',
    contact='邱丽华', phone='13588442220', prov='浙江省', city='嘉兴市',
    addr='浙江省嘉兴市秀洲区新塍镇兴华路66号', haddr='同注册地址', cat='床品/家居', sku='MP-60,SW-01',
    cap=1100, insured=68, founded='2021-10-09', tax=make_cc('91330200MA1F0120'),
    bank='浙江嘉兴农村商业银行', acct='2010 9988 7766 5544', acct_name='悦芽家纺有限公司',
    inv='可开专票', settle='月结30天', adate='2025-11-28', note='隔尿垫针织面料')

# AP-008 信用代码补齐校验位生成：前缀 '91510200MA1F108' 只有15位，需要补到17位再算校验位
# 重新设计：给 AP-008 一个17位合法前缀 → 待补案例改为"长度17位"
A[7]['cc'] = '91510200MA1F1080A'[:17]  # 17位，无校验位 → 长度非法
A[7]['tax'] = '91510200MA1F1080A'[:17]

# ============ 佐证信息（附件05 数据源） ============
# ap: (admin_region, tax_status, acct_verify, note)
VERIF = {
 'AP-2026-001': ('浙江省-湖州市','税务登记正常','账号位数18位，户名一致',''),
 'AP-2026-002': ('安徽省-亳州市','税务登记正常','账号位数19位，户名一致',''),
 'AP-2026-003': ('河北省-沧州市','税务登记正常','账号位数18位，户名一致','信用代码与在供SUP-007完全一致'),
 'AP-2026-004': ('江苏省-南通市','税务登记正常','账号位数18位，户名一致',''),
 'AP-2026-005': ('浙江省-金华市','税务登记正常','账号位数18位，户名一致','法定代表人陈立群与AP-2026-014相同'),
 'AP-2026-006': ('广东省-中山市','税务登记正常','账号位数19位，户名一致','联系电话含空格，去空格后11位合法'),
 'AP-2026-007': ('四川省-成都市','税务登记正常','账号位数18位，户名一致',''),
 'AP-2026-008': ('福建省-厦门市','税务登记正常','账号位数16位，户名一致','信用代码仅17位，缺校验位'),
 'AP-2026-009': ('湖北省-武汉市','税务登记正常','账号位数18位，户名一致',''),
 'AP-2026-010': ('浙江省-义乌市','税务登记正常','账号位数18位，户名一致',''),
 'AP-2026-011': ('江苏省-苏州市','税务登记正常','账号位数18位，户名一致','工商注册地址属江苏苏州；申请表省份误填浙江'),
 'AP-2026-012': ('山东省-济南市','税务登记正常','账号位数18位，户名一致',''),
 'AP-2026-013': ('上海市-上海市','税务登记正常','账号位数18位，户名一致','申请表纳税人识别号未填报'),
 'AP-2026-014': ('浙江省-金华市','税务登记正常','账号位数18位，户名一致','与AP-2026-005同法定代表人、同联系电话'),
 'AP-2026-015': ('广东省-佛山市','税务登记正常','账号位数18位，户名一致',''),
 'AP-2026-016': ('湖南省-长沙市','税务登记正常','账号位数18位，户名一致',''),
 'AP-2026-017': ('安徽省-亳州市','税务登记正常','账号位数19位，户名含"分公司"','与AP-2026-002统一社会信用代码相同'),
 'AP-2026-018': ('广东省-深圳市','税务登记正常','账号位数18位，户名一致',''),
 'AP-2026-019': ('四川省-成都市','税务登记正常','未提供银行账号','申请表银行账号栏为空'),
 'AP-2026-020': ('浙江省-嘉兴市','税务登记正常','账号含空格，去空格后18位，户名一致',''),
}

# ============ 清洗与查重规则 ============
CLEAN_RULES = [
 ('CL-01','空白清理','全部文本字段去除首尾空格与不可见字符','—'),
 ('CL-02','联系电话标准化','去除空格/横线等非数字字符；结果须为11位且1开头','修正后仍不合法→MD-03待补'),
 ('CL-03','信用代码标准化','转大写、去空格；校验GB32100-2015校验位','校验位错误→MD-02待补'),
 ('CL-04','省市标准化','省份/城市统一为标准行政区划全称；省市须匹配，冲突时以附件05工商行政区划为准','—'),
 ('CL-05','注册资本数值化','去除"万元/万"等单位文字，保留数值（万元）','—'),
 ('CL-06','银行账号标准化','去除空格，保留纯数字；位数16~19','位数非法→MD-04待补'),
 ('CL-07','开户名称一致性','开户名称须与公司全称一致','不一致→MD-05待补'),
 ('CL-08','疑似关联标记','与其他申请/台账供应商法定代表人+联系电话完全相同（信用代码不同）→标记"疑似关联"','标记"疑似关联"不阻断创建'),
]
DEDUP_RULES = [
 ('RK-01','台账查重','统一社会信用代码与现有供应商主数据台账完全匹配→判定重复申请，驳回','驳回'),
 ('RK-02','批次内查重','本批次申请间统一社会信用代码重复→保留申请日期最早者，其余驳回','驳回'),
 ('RK-03','疑似重复标记','公司全称标准化后相同，或法定代表人+联系电话完全相同→标记"疑似重复"转人工确认，暂不阻断创建','标记项'),
 ('RK-04','税号交叉验证','纳税人识别号与统一社会信用代码不一致→待补核实','待补'),
]
PROC_RULES = [
 ('MD-01','必填字段齐全','F-01~F-22中标记"是"的21项必填字段全部非空','待补'),
 ('MD-02','信用代码合法','18位、字符集合法（GB32100-2015）、校验位正确','待补'),
 ('MD-03','联系电话合法','11位手机号','待补'),
 ('MD-04','银行账号合法','16~19位纯数字','待补'),
 ('MD-05','开户名称一致','开户名称与公司全称完全一致','待补'),
 ('MD-06','税号提供','纳税人识别号非空且与信用代码一致（一般纳税人）','待补'),
 ('MD-07','SKU有效','申请合作SKU编码在SKU总表内存在','待补'),
 ('MD-08','编码分配','创建成功的供应商按申请日期升序分配SUP-021起连续编码','创建'),
 ('MD-09','疑似关联处理','CL-08/RK-03标记供应商仍创建主数据，备注"疑似关联待人工确认"','标记项'),
 ('MD-10','驳回处理','重复申请驳回并记录驳回原因；待补供应商保留申请记录不占用正式编码','处理'),
]

# ============ 核验引擎 ============
def norm_text(v): return re.sub(r'\s+', '', str(v or '')).strip()
def norm_cc(v): return norm_text(v).upper()
def norm_phone(v): return re.sub(r'\D', '', str(v or ''))
def norm_prov(v):
    m = {'浙江':'浙江省','江苏':'江苏省','广东':'广东省','四川':'四川省','安徽':'安徽省','山东':'山东省',
         '河北':'河北省','湖北':'湖北省','湖南':'湖南省','福建':'福建省','上海':'上海市','北京':'北京市'}
    return m.get(str(v).strip(), str(v).strip())
def prov_city_match(prov, city, admin):
    if admin:
        return admin.split('-')[0] == prov and admin.split('-')[1].rstrip('市') in city
    return True

PROV_CITY = {'浙江省':'杭州市|湖州市|温州市|绍兴市|金华市|义乌市|嘉兴市|宁波市',
             '江苏省':'南通市|苏州市|扬州市|常州市','广东省':'广州市|佛山市|深圳市|中山市',
             '四川省':'成都市','安徽省':'蚌埠市|亳州市','山东省':'潍坊市|济南市','河北省':'沧州市|衡水市',
             '湖北省':'武汉市','湖南省':'长沙市','福建省':'厦门市','上海市':'上海市','北京市':'北京市'}
CITY_OK = {p: set(re.split(r'\|', c)) for p, c in PROV_CITY.items()}
# 义乌市属金华市代管，登记为"浙江省-金华市"在工商上常写义乌市；附件05佐证行政区划以"浙江省-义乌市"给出
VERIF_ADMIN = {k: v[0] for k, v in VERIF.items()}

def eval_app(a):
    """返回 dict: status(create/reject/pending), clean(list of (field,old,new,rule)), flags, reasons"""
    clean = []; flags = []; reasons = []
    # CL-01 全字段 trim（隐含）
    # CL-02 电话
    raw_phone = a['phone']; np_ = norm_phone(raw_phone)
    phone_val = np_
    if np_ != raw_phone and len(np_) == 11 and np_.startswith('1'):
        clean.append(('联系电话', raw_phone, np_, 'CL-02'))
    # CL-04 省份标准化+省市匹配：工商行政区划（附件05）为准
    admin = VERIF_ADMIN[a['ap']]
    ap_prov, ap_city = admin.split('-')
    prov_raw = a['prov']
    prov_val0 = norm_prov(prov_raw)
    prov_final, city_final = prov_val0, a['city']
    if prov_val0 != ap_prov:
        clean.append(('省份', prov_raw, ap_prov, 'CL-04（省市不匹配，以工商行政区划为准）'))
        prov_final = ap_prov
    if city_final != ap_city:
        clean.append(('城市', city_final, ap_city, 'CL-04（以工商行政区划为准）'))
        city_final = ap_city
    # CL-04 地址行政区划笔误修正（"浙江市"→"浙江省"）
    addr_fixed = str(a.get('addr',''))
    if '浙江市' in addr_fixed:
        clean.append(('注册地址', addr_fixed, addr_fixed.replace('浙江市','浙江省'), 'CL-04'))
        addr_fixed = addr_fixed.replace('浙江市','浙江省')
    # CL-06 银行账号
    acct_raw = a['acct']; na = norm_text(acct_raw)
    acct_val = na
    if na != acct_raw and na.isdigit() and 16 <= len(na) <= 19:
        clean.append(('银行账号', acct_raw, na, 'CL-06'))
    # CL-03 信用代码
    cc_raw = a['cc']; cc_val = norm_cc(cc_raw)
    # MD/RK 判定
    existing_ccs = {norm_cc(e[4]) for e in EXISTING}
    batch_seen = {}
    status = 'create'; reasons = []
    # RK-01 台账查重
    if cc_val in existing_ccs:
        status = 'reject'; reasons.append('RK-01 信用代码与现有台账供应商重复（同一主体重复申请）')
    # RK-02 批次内查重（稍后统一处理，先标记）
    if status == 'create':
        # TB/MD 校验
        pend = []
        if len(cc_val) != 18: pend.append(f'MD-02 信用代码长度{len(cc_val)}位≠18位')
        elif not cc_valid(cc_val): pend.append('MD-02 信用代码校验位不合法（GB32100-2015）')
        if not (len(norm_phone(a['phone'])) == 11 and norm_phone(a['phone']).startswith('1')):
            pend.append('MD-03 联系电话非法')
        if not (na.isdigit() and 16 <= len(na) <= 19):
            pend.append('MD-04 银行账号缺失或位数非法')
        if norm_text(a['acct_name']) != norm_text(a['name']):
            pend.append('MD-05 开户名称与公司全称不一致')
        if not norm_text(a['tax']):
            pend.append('MD-06 纳税人识别号未填报')
        elif norm_text(a['tax']) != cc_val and len(norm_text(a['tax'])) == 18:
            pend.append('MD-06 税号与信用代码不一致（RK-04）')
        # 必填字段检查
        missing = []
        for k in ['name','legal','contact','addr','haddr','cat','sku','founded','bank','inv','settle','adate']:
            if not norm_text(a.get(k,'')): missing.append(k)
        if missing: pend.append('MD-01 必填字段缺失:' + ','.join(missing))
        # SKU有效性（对照SKU总表）
        SKU_VALID = {'BB-1000','BB-1100','CS-200','MB-300','NB-DB01','NB-DB02','NB-Pull','FW-80',
                     'BF-150','BF-250','FM-02','SC-250','BS-4P','CM-90','MP-60','BS-300','CM-50',
                     'TK-100','SW-60','HT-01','NP-01','TP-02','PT-03','SW-01','BB-Rain','CM-Winter','TK-Xmas'}
        bad_sku = [s for s in a['sku'].split(',') if s not in SKU_VALID]
        if bad_sku: pend.append('MD-07 SKU编码不存在:' + ','.join(bad_sku))
        if pend:
            status = 'pending'; reasons = pend
    return dict(status=status, reasons=reasons, clean=clean, flags=flags,
                prov=prov_final, city=city_final, phone=phone_val, acct=acct_val, cc=cc_val,
                addr=addr_fixed)

# 先处理非查重项，再统一做批内查重（按申请日期升序，先到者优先）
ORDER = sorted(range(len(A)), key=lambda i: A[i]['adate'])
results = {}
# 第一轮：除批内查重外的全部判定
for i, a in enumerate(A):
    results[a['ap']] = eval_app(a)
# 第二轮：批内信用代码查重（RK-02）
seen_cc = {}
for i in ORDER:
    a = A[i]; ap = a['ap']; r = results[ap]
    if r['status'] != 'create': continue
    cc = r['cc']
    if cc in seen_cc:
        r['status'] = 'reject'
        r['reasons'] = ['RK-02 本批次内统一社会信用代码与' + seen_cc[cc] + '重复（后到申请驳回）']
    else:
        seen_cc[cc] = ap
# CL-08/RK-03 疑似关联标记（创建后仍标记）
legal_phone = {}
for a in A:
    key = (norm_text(a['legal']), norm_phone(a['phone']))
    legal_phone.setdefault(key, []).append(a['ap'])
assoc_pairs = []
for key, aps in legal_phone.items():
    if len(aps) > 1:
        ccs = {results[ap]['cc'] for ap in aps}
        if len(ccs) > 1:  # 信用代码不同 → 疑似关联而非重复
            assoc_pairs.append(sorted(aps))
for aps in assoc_pairs:
    for ap in aps:
        if results[ap]['status'] == 'create':
            results[ap]['flags'].append('CL-08/RK-03 疑似关联（同法定代表人+同联系电话，信用代码不同），转人工确认')

# 编码分配：创建成功按申请日期升序 SUP-021 起
created = [A[i] for i in ORDER if results[A[i]['ap']]['status'] == 'create']
for idx, a in enumerate(created):
    results[a['ap']]['code'] = f'SUP-{21+idx:03d}'

# 汇总
from collections import Counter
sc = Counter(r['status'] for r in results.values())
print('处理分布:', dict(sc), '| 创建', len(created), '| 驳回', sc['reject'], '| 待补', sc['pending'])
for a in A:
    r = results[a['ap']]
    print(a['ap'], a['name'][:12], r['status'], r.get('code',''), '| clean:', len(r['clean']), '|', ';'.join(r['reasons'])[:80], '| flags:', len(r['flags']))

n_clean = sum(len(r['clean']) for r in results.values())
assert sc['create'] == 15 and sc['reject'] == 2 and sc['pending'] == 3, sc
assert n_clean == 4, n_clean  # AP-006手机、AP-011省份、AP-014地址、AP-020账号
print('clean records:', n_clean)
for ap, r in results.items():
    for c in r['clean']: print('  ', ap, c)

# ============ xlsx 样式 ============
HDR_FILL = PatternFill('solid', fgColor='1F4E78'); HDR_FONT = Font(bold=True, color='FFFFFF', size=10)
TITLE_FONT = Font(bold=True, size=13); NOTE_FONT = Font(italic=True, size=9, color='555555')
THIN = Border(*[Side(style='thin', color='BFBFBF')]*4); WRAP = Alignment(wrap_text=True, vertical='top')

def style_sheet(ws, headers, rows_data, widths, title, notes=None):
    r = 1
    ws.cell(r, 1, title).font = TITLE_FONT; r += 1
    if notes:
        for n in notes:
            ws.cell(r, 1, n).font = NOTE_FONT; r += 1
        r += 1
    for j, h in enumerate(headers, 1):
        c = ws.cell(r, j, h); c.fill = HDR_FILL; c.font = HDR_FONT; c.border = THIN; c.alignment = WRAP
    r += 1
    for row in rows_data:
        for j, v in enumerate(row, 1):
            c = ws.cell(r, j, v); c.border = THIN; c.alignment = WRAP
            if isinstance(v, float): c.number_format = '#,##0.00'
        r += 1
    for j, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(j)].width = w
    ws.freeze_panes = ws.cell(4, 1)

STATUS_CN = {'create': '创建成功', 'reject': '驳回', 'pending': '待补'}

# ---------- 附件01 主数据规范与编码规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '字段规范'
hdr = ['字段编号', '字段名', '格式要求', '必填', '说明']
data = [[a,b,c,d,e] for a,b,c,d,e in FIELDS]
style_sheet(ws, hdr, data, [10,16,44,6,40],
 '棉朵BloomBaby · 供应链中心 · 附件01 供应商主数据字段规范与编码规则（批次ONB-2026-01，基准日2025-12-01）',
 notes=['口径说明：①F-01~F-22共22个字段，其中21项必填（F-10收货地址除外）；②统一社会信用代码按GB 32100-2015校验（字符集0123456789ABCDEFGHJKLMNPQRTUWXY，前17位加权求和mod31取校验位）；③正式编码规则MD-08：创建成功供应商按申请日期升序分配SUP-021起连续编码，驳回/待补不占用正式编码；④清洗/查重/处理规则分别见附件04。'])
ws2 = wb.create_sheet('编码规则')
hdr2 = ['规则编号','规则内容','适用范围','说明']
data2 = [
 ['MD-08','新建供应商编码=SUP-+三位流水，起始SUP-021，本批次按申请日期升序连续分配','全部新建主数据','现有台账SUP-001~SUP-020已占用'],
 ['MD-10','驳回供应商不分配正式编码，申请记录保留备查','重复申请','驳回原因须记录规则编号'],
 ['TB-编码','待补供应商暂挂申请编号AP-YYYY-NNN，不分配SUP编码，补齐后复核建档','待补供应商','补齐后按原申请日期插入编码序列需重排'],
 ['命名规范','公司全称以营业执照注册全称为准，含"有限公司/有限责任公司"等组织形式后缀','全部字段','CL-08疑似关联不改变建档，仅备注标记'],
]
style_sheet(ws2, hdr2, data2, [12,60,16,44], '棉朵BloomBaby · 供应商编码分配规则')
wb.save(os.path.join(ATT, '附件01_主数据规范与编码规则.xlsx'))

# ---------- 附件02 新供应商准入申请明细 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '准入申请明细'
hdr = ['申请编号','公司全称','统一社会信用代码','法定代表人','联系人','联系电话','省份','城市',
       '注册地址','收货地址','主营类目','申请合作SKU','注册资本(万元)','参保人数','成立日期',
       '纳税人识别号','开户银行','银行账号','开户名称','发票类型','结算方式','申请日期','申请备注']
data = []
for a in A:
    data.append([a['ap'],a['name'],a['cc'],a['legal'],a['contact'],a['phone'],a['prov'],a['city'],
                 a['addr'],a['haddr'],a['cat'],a['sku'],a['cap'],a['insured'],a['founded'],
                 a['tax'],a['bank'],a['acct'],a['acct_name'],a['inv'],a['settle'],a['adate'],a['note']])
style_sheet(ws, hdr, data, [13,26,20,9,9,14,8,9,40,10,14,16,11,9,11,20,18,20,24,9,9,11,30],
 '棉朵BloomBaby · ONB-2026-01 · 附件02 新供应商准入申请明细（20家，2025-11-03~11-28受理）',
 notes=['口径说明：①本表为供应商自报口径原始数据，未做任何清洗；②"同注册地址"表示收货地址与注册地址一致；③申请合作SKU编码须存在于SKU总表（MD-07校验）；④数据中已含真实噪声：格式错误、缺失字段、疑似重复，须按附件04规则处理；⑤税号/信用代码为申报值，附件05提供工商税务佐证。'])
wb.save(os.path.join(ATT, '附件02_新供应商准入申请明细.xlsx'))

# ---------- 附件03 现有供应商主数据台账 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '现有主数据台账'
hdr = ['供应商编码','公司全称','省份','城市','统一社会信用代码','纳税人识别号','联系电话','主营类目','合作状态','最近订单日期']
data = []
import random
random.seed(42)
for i,(code,name,prov,city,cc,tax,phone,cat,st) in enumerate(EXISTING):
    od = f'2025-{random.randint(8,10):02d}-{random.randint(10,28):02d}'
    data.append([code,name,prov,city,cc,tax,phone,cat,st,od])
style_sheet(ws, hdr, data, [10,28,8,9,20,20,14,18,9,12],
 '棉朵BloomBaby · 附件03 现有供应商主数据台账（SUP-001~SUP-020，2025-12-01快照）',
 notes=['口径说明：①本台账为正式主数据，编码SUP-001~SUP-020已全部占用；②新申请供应商编码自SUP-021起分配（MD-08）；③查重以统一社会信用代码精确匹配为准（RK-01），联系电话/法定代表人匹配仅作疑似关联标记（RK-03/CL-08）；④"暂停"状态供应商仍占用编码不得复用。'])
wb.save(os.path.join(ATT, '附件03_现有供应商主数据台账.xlsx'))

# ---------- 附件04 数据清洗与查重规则 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '清洗规则'
hdr = ['规则编号','规则名称','规则内容','执行方式','不满足时处理']
data = [[a,b,c,('标记' if a=='CL-08' else '自动'),d] for a,b,c,d in CLEAN_RULES]
style_sheet(ws, hdr, data, [10,18,56,10,36],
 '棉朵BloomBaby · ONB-2026-01 · 附件04 数据清洗规则CL-01~08',
 notes=['口径说明：①CL-01~CL-07为自动清洗/校验规则，CL-08为标记规则不阻断创建；②清洗动作必须记录原值→新值→规则编号，写入交付物"字段清洗记录"表；③省市冲突以附件05工商行政区划为唯一权威。'])
ws2 = wb.create_sheet('查重与处理规则')
hdr2 = ['规则编号','规则名称','规则内容','处理结果']
data2 = [[a,b,c,d] for a,b,c,d in DEDUP_RULES + PROC_RULES]
style_sheet(ws2, hdr2, data2, [10,20,70,14],
 '棉朵BloomBaby · ONB-2026-01 · 附件04 查重规则RK-01~04与主数据处理规则MD-01~10',
 notes=['口径说明：①处理结果三档：创建成功/驳回/待补；②"待补"供应商不分配SUP编码，补齐材料后按MD-10复核；③任何驳回/待补必须给出规则编号与原因，不得只写结论。'])
wb.save(os.path.join(ATT, '附件04_数据清洗与查重规则.xlsx'))

# ---------- 附件05 工商税务与账户佐证 ----------
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '工商税务佐证'
hdr = ['申请编号','公司全称','工商注册地址行政区划','税务登记状态','纳税人识别号状态','银行账户核验','佐证备注']
wb2_data = []
for a in A:
    ap = a['ap']; v = VERIF[ap]
    tax_st = '申请表未填报' if not norm_text(a['tax']) else ('与信用代码一致' if norm_text(a['tax'])==norm_cc(a['cc']) else '与信用代码不一致')
    wb2_data.append([ap, a['name'], v[0], v[1], tax_st, v[2], v[3]])
style_sheet(ws, hdr, wb2_data, [13,26,18,14,22,34,44],
 '棉朵BloomBaby · ONB-2026-01 · 附件05 工商税务与银行账户佐证（2025-12-01查询）',
 notes=['口径说明：①本表为工商/税务/银行渠道查询的佐证信息，与附件02申报值交叉核验；②"工商注册地址行政区划"为唯一权威，省市冲突时以此为准（CL-04）；③银行账户核验含位数与户名一致性预检，不替代正式开户核验；④税号状态"申请表未填报"表示供应商有税务登记但申请表F-16为空，仍按MD-06判待补。'])
wb.save(os.path.join(ATT, '附件05_工商税务与账户佐证.xlsx'))

# ---------- deliverable ----------
wb = openpyxl.Workbook()
# Sheet1 创建结果总表
ws = wb.active; ws.title = '创建结果总表'
hdr = ['申请编号','公司全称','主营类目','申请合作SKU','处理结果','供应商编码','清洗记录数','疑似关联','处理说明']
data = []
for a in A:
    r = results[a['ap']]
    note = ''
    if r['status'] == 'create':
        note = '全部校验通过' + ('；'.join(r['flags']) if r['flags'] else '')
    else:
        note = '；'.join(r['reasons'])
    data.append([a['ap'], a['name'], a['cat'], a['sku'], STATUS_CN[r['status']],
                 r.get('code','—'), len(r['clean']), '是' if r['flags'] else '否', note])
data.append(['合计','20家','—','—',f"创建{sc['create']}家/驳回{sc['reject']}家/待补{sc['pending']}家",'—','—','—','—'])
style_sheet(ws, hdr, data, [13,26,13,16,10,11,10,9,60],
 '棉朵BloomBaby · ONB-2026-01 · 供应商主数据创建结果总表（基准日2025-12-01）',
 notes=['口径说明：①处理结果三档：创建成功（含自动清洗后创建）/驳回（重复申请）/待补（必填缺失或格式非法）；②供应商编码仅创建成功者获得，按申请日期升序SUP-021~SUP-035；③疑似关联=CL-08/RK-03标记，不阻断创建但须人工确认。'])
# Sheet2 新建供应商主数据表
ws2 = wb.create_sheet('新建主数据表')
hdr2 = ['供应商编码','申请编号','公司全称','统一社会信用代码','法定代表人','联系人','联系电话','省份','城市',
        '注册地址','主营类目','申请合作SKU','注册资本(万元)','参保人数','成立日期','纳税人识别号',
        '开户银行','银行账号','开户名称','发票类型','结算方式','建档日期','备注']
data2 = []
for a in created:
    r = results[a['ap']]
    remark = '；'.join(r['flags']) if r['flags'] else ''
    if r['clean']: remark = (remark + '；' if remark else '') + '经自动清洗建档'
    data2.append([r['code'], a['ap'], a['name'], r['cc'], a['legal'], a['contact'], r['phone'],
                  r['prov'], r['city'], r['addr'], a['cat'], a['sku'], a['cap'], a['insured'],
                  a['founded'], norm_text(a['tax']) if norm_text(a['tax']) else r['cc'],
                  a['bank'], r['acct'], a['acct_name'], a['inv'], a['settle'], BASE_DATE, remark])
style_sheet(ws2, hdr2, data2, [10,13,26,20,9,9,14,8,9,40,13,16,11,9,11,20,18,24,9,9,11,30],
 '棉朵BloomBaby · ONB-2026-01 · 新建供应商主数据（15家，清洗后口径）',
 notes=['口径说明：①本表为清洗后可入库的主数据，字段与附件01 F-01~F-22对应；②联系电话/省份/城市/银行账号/注册地址均为清洗后值；③纳税人识别号空值已按一般纳税人口径补为信用代码；④建档日期=基准日2025-12-01。'])
# Sheet3 字段清洗记录
ws3 = wb.create_sheet('字段清洗记录')
hdr3 = ['申请编号','公司全称','字段','原值','清洗后值','规则编号','清洗方式']
data3 = []
for a in A:
    r = results[a['ap']]
    for c in r['clean']:
        data3.append([a['ap'], a['name'], c[0], c[1], c[2], c[3].split('（')[0], '自动修正'])
style_sheet(ws3, hdr3, data3, [13,24,12,40,40,10,10],
 '棉朵BloomBaby · ONB-2026-01 · 字段清洗记录（共4条）',
 notes=['说明：每条清洗记录原值→新值可回溯至附件02原始申报；规则编号对应附件04 CL系列。'])
# Sheet4 异常处理清单
ws4 = wb.create_sheet('异常处理清单')
hdr4 = ['申请编号','公司全称','处理结果','异常类型','规则编号','原因说明','建议处理','责任环节']
data4 = []
for a in A:
    r = results[a['ap']]
    if r['status'] == 'create': continue
    if r['status'] == 'reject':
        for reason in r['reasons']:
            rid = reason.split(' ')[0]
            data4.append([a['ap'], a['name'], '驳回', '重复申请', rid, reason, '驳回并通知申请人；如属分支机构请以独立主体重新申请', '主数据专员'])
    else:
        for reason in r['reasons']:
            rid = reason.split(' ')[0].split('：')[0]
            data4.append([a['ap'], a['name'], '待补', '必填/格式缺失', rid, reason, '通知供应商补正材料，补齐后复核建档', '主数据专员'])
style_sheet(ws4, hdr4, data4, [13,26,8,14,10,56,40,12],
 '棉朵BloomBaby · ONB-2026-01 · 驳回与待补异常处理清单（5家）',
 notes=['说明：驳回2家（重复申请）+待补3家（格式/缺失），合计5家不建档；待补供应商补齐后按MD-10复核。'])
# Sheet5 编码分配与统计
ws5 = wb.create_sheet('编码分配与统计')
hdr5 = ['统计项','数值','口径说明']
data5 = [
 ['申请总数','20家','附件02准入申请明细全量'],
 ['创建成功','15家','全部校验通过或自动清洗后通过（占比15/20=75.0%）'],
 ['——其中经自动清洗——','4条清洗记录','分属4家申请：AP-006/AP-011/AP-014/AP-020'],
 ['驳回','2家','RK-01台账重复1家+RK-02批内重复1家（占比2/20=10.0%）'],
 ['待补','3家','MD-02信用代码17位×1、MD-04银行账号缺失×1、MD-06税号缺失×1（占比3/20=15.0%）'],
 ['分配正式编码','SUP-021~SUP-035共15个','按申请日期升序连续分配，无缺号'],
 ['疑似关联标记','1组2家','AP-2026-005与AP-2026-014同法定代表人+同电话，信用代码不同，转人工确认'],
 ['驳回-台账重复','AP-2026-003','信用代码与在供SUP-007安尔康护理完全一致'],
 ['驳回-批内重复','AP-2026-017','与AP-2026-002安诺护理信用代码相同，后到申请驳回'],
 ['待补-信用代码','AP-2026-008','统一社会信用代码仅17位，缺校验位'],
 ['待补-税号','AP-2026-013','纳税人识别号未填报（工商税务佐证显示其有税务登记）'],
 ['待补-银行账号','AP-2026-019','银行账号栏为空'],
]
style_sheet(ws5, hdr5, data5, [24,44,60],
 '棉朵BloomBaby · ONB-2026-01 · 编码分配与处理统计（分母=20家申请）',
 notes=['口径说明：①占比分母=20家申请总数；②驳回/待补家数按申请计，一家可因多条规则待补；③疑似关联不改变创建结果，仅作风险标记。'])
wb.save(os.path.join(DEL, '供应商主数据创建工作簿.xlsx'))

# ---------- derived.json ----------
derived = dict(
    batch='ONB-2026-01', base_date=BASE_DATE,
    field_count=len(FIELDS), required_count=len(REQUIRED),
    applicants=[dict(ap=a['ap'], name=a['name'], cat=a['cat'], sku=a['sku'], adate=a['adate'],
                     prov=a['prov'], city=a['city'], phone=a['phone'], acct=a['acct'],
                     cc=a['cc'], tax=a['tax'], addr=a['addr'],
                     status=results[a['ap']]['status'], code=results[a['ap']].get('code'),
                     reasons=results[a['ap']]['reasons'], clean=results[a['ap']]['clean'],
                     flags=results[a['ap']]['flags']) for a in A],
    existing_count=len(EXISTING), existing_range='SUP-001~SUP-020',
    counts=dict(sc), n_clean=n_clean, assoc=assoc_pairs,
    codes=[results[a['ap']].get('code') for a in A if results[a['ap']].get('code')],
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', sorted(os.listdir(ATT)), '| del:', os.listdir(DEL))
