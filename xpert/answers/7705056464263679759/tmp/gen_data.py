#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056464263679759 · 商品可售率管理工作流/核验门店库存差异
场景：2025年10月末全量盘点（盘点日2025-11-02），5家门店POS账面 vs 实物盘点。
生成 attachments(4份xlsx) + deliverables + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, random
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE,'attachments'); DEL = os.path.join(BASE,'deliverables'); TMP = os.path.join(BASE,'tmp')
for p in (ATT,DEL,TMP): os.makedirs(p,exist_ok=True)

random.seed(20251102)

# ============ 1. 门店主数据 ============
STORES = [
 ('NA-SF','北美连锁母婴店·旧金山','美国加州旧金山','连锁门店'),
 ('NA-LA','北美连锁母婴店·洛杉矶','美国加州洛杉矶','连锁门店'),
 ('NA-NYC','北美连锁母婴店·纽约','美国纽约州纽约','连锁门店'),
 ('CN-SH','国内体验店·上海','中国上海','体验店'),
 ('CN-CD','国内体验店·成都','中国成都','体验店'),
]
# 门店在售SKU目录（应在售）
CORE16 = ['BB-1000','BB-1100','CS-200','MB-300','NB-DB01','NB-DB02','FW-80','BF-150',
          'FM-02','SC-250','BS-4P','CM-90','MP-60','BS-300','TK-100','SW-01']
CN10 = ['NB-DB01','NB-DB02','FW-80','BF-150','FM-02','SC-250','MP-60','BS-300','TK-100','SW-01']
ASSORT = {'NA-SF':CORE16,'NA-LA':CORE16,'NA-NYC':CORE16,'CN-SH':CN10,'CN-CD':CN10}
SKU_NAME = {'BB-1000':'轻便婴儿车','BB-1100':'双人折叠婴儿车','CS-200':'提篮式安全座椅','MB-300':'新生儿提篮',
 'NB-DB01':'纸尿裤日用NB','NB-DB02':'纸尿裤夜用NB+','FW-80':'婴儿湿巾80抽','BF-150':'防胀气奶瓶150ml',
 'FM-02':'辅食料理机','SC-250':'吸管杯250ml','BS-4P':'婴儿床品4件套','CM-90':'护脊婴儿床垫90×190',
 'MP-60':'隔尿床笠60×80','BS-300':'二类婴儿洗发沐浴','TK-100':'早教积木100pcs','SW-01':'防惊跳睡袋'}
# 销量层级 -> (期初区间, 月销区间)
TIER = {'NB-DB01':(40,90,18,45),'NB-DB02':(40,90,18,45),'FW-80':(35,80,15,40),'BF-150':(30,70,12,35),
        'SC-250':(25,60,10,30),'BS-300':(30,70,12,35),'MP-60':(20,50,8,25),'FM-02':(8,25,3,10),
        'BS-4P':(8,25,3,10),'TK-100':(10,30,4,12),'SW-01':(10,30,4,12),'CM-50':(10,30,3,10),
        'BB-1000':(2,8,0,2),'BB-1100':(2,8,0,2),'CS-200':(3,10,0,3),'MB-300':(2,8,0,2),'CM-90':(2,8,0,2)}

def gen_flow(sku):
    """生成一条干净流水，返回 dict"""
    t = TIER.get(sku,(8,25,3,10))
    op = random.randint(*t[:2])
    pin = random.randint(0,6) if random.random()<0.5 else 0
    tin = random.randint(0,4) if random.random()<0.3 else 0
    tout = random.randint(0,3) if random.random()<0.3 else 0
    sout = random.randint(*t[2:])
    rin = random.randint(0,2)
    lout = random.randint(0,1) if random.random()<0.4 else 0
    gout = random.randint(0,1) if random.random()<0.3 else 0
    book = op+pin+tin-tout-sout-lout-gout+rin
    if book<0: book=0; op = book - (pin+tin-tout-sout-lout-gout+rin)
    return dict(op=op,pin=pin,tin=tin,tout=tout,sout=sout,rin=rin,lout=lout,gout=gout,book=book)

# ============ 2. 设计差异案例 ============
# key=(store,sku): dict(flow覆盖, pos_err=POS账面-流水账面, 实盘方式, 盘点状态, 备注)
CASES = {
 ('NA-SF','CM-90'):   dict(pos_err=0, phys='book-3',  st='已盘', note='库房发现3件床垫外包装破损未登记报损，实物已隔离'),
 ('NA-SF','NB-DB01'): dict(pos_err=0, phys='book+12', st='已盘', note='11-01到货12件纸尿裤未录入采购入库单，实物在架'),
 ('NA-SF','TK-100'):  dict(pos_err=0, phys='book-1',  st='已盘', note='抽查1件积木缺件，疑似赠品未登记'),
 ('NA-SF','BS-4P'):   dict(pos_err=0, phys=None,      st='待盘', note='盘点日店内盘点人手不足，该SKU顺延至下周循环盘点'),
 ('NA-SF','MB-300'):  dict(pos_err=0, phys='book',    st='重盘', note='首次盘点差异较大，复盘后差异消除，判定首次盘点差错'),
 ('NA-LA','CS-200'):  dict(pos_err=0, phys='book-8',  st='已盘', note='POS销售出库与实物不符，疑似8笔销售未同步录入'),
 ('NA-LA','MP-60'):   dict(pos_err=0, phys='book+2',  st='已盘', note='顾客退货2件未入退货库，实物在架'),
 ('NA-LA','BS-300'):  dict(pos_err=5, phys='book-2',  st='已盘', note='POS账面与流水轧差不符(多记5件)；复盘实物较修正账面少2件，2件瓶身渗漏应报损未登记'),
 ('NA-NYC','FM-02'):  dict(pos_err=0, phys='book+15', st='已盘', note='11-02上午到货15台辅食机，收货单未录入系统'),
 ('NA-NYC','SW-01'):  dict(pos_err=0, phys='book-2',  st='已盘', note='2件睡袋吊牌损坏按报损处理但未登记报损出库'),
 ('NA-NYC','TK-100'): dict(pos_err=0, phys=0,        st='已盘', note='账面12件，货架与库房均未找到实物，疑似未盘点周期内被未登记出库'),
 ('CN-SH','BF-150'):  dict(pos_err=0, phys='book-6',  st='已盘', note='6件奶瓶作为开业随礼赠出，未登记赠品出库'),
 ('CN-SH','NB-DB02'): dict(pos_err=0, phys='book+9',  st='已盘', note='9件夜用纸尿裤为门店调拨补货，调拨入库单未同步'),
 ('CN-SH','SC-250'):  dict(pos_err=0, phys=None,      st='待盘', note='体验店SKU较少但动销快，本次抽样未覆盖，顺延下周'),
 ('CN-SH','FM-02'):   dict(pos_err=-3,phys='book+1',  st='已盘', note='POS账面与流水轧差不符(少记3件)；复盘实物较修正账面多1件，1件为顾客退货未入库'),
 ('CN-CD','SW-01'):   dict(pos_err=0, phys='book-9',  st='已盘', note='9件睡袋吊牌开线损坏，判报损但报损单未提交'),
 ('CN-CD','MP-60'):   dict(pos_err=0, phys='book+1',  st='已盘', note='1件隔尿垫为客户退货，退货未入库'),
 ('CN-CD','BS-300'):  dict(pos_err=0, phys='book+3',  st='已盘', note='3件洗发沐浴为总部样品调拨，门店未登记调拨入库'),
}

def eval_phys(expr, book):
    if expr is None: return None
    if expr=='book': return book
    if expr=='book-3': return book-3
    if expr=='book+12': return book+12
    if expr=='book-1': return book-1
    if expr=='book-8': return book-8
    if expr=='book+2': return book+2
    if expr=='book-2': return book-2
    if expr=='book+15': return book+15
    if expr=='book-6': return book-6
    if expr=='book+9': return book+9
    if expr=='book-9': return book-9
    if expr=='book-14': return book-14
    if expr=='book+1': return book+1
    if expr=='book+3': return book+3
    if expr==0: return 0
    raise ValueError(expr)

# ============ 3. 生成流水+账面+实盘 ============
PAIRS=[]
for st,_,_,_ in STORES:
    for sku in ASSORT[st]:
        f = gen_flow(sku)
        case = CASES.get((st,sku), {})
        pos_err = case.get('pos_err',0)
        pos_book = f['book'] + pos_err
        phys = eval_phys(case.get('phys','book'), f['book']) if (st,sku) in CASES else f['book']
        status = case.get('st','已盘')
        note = case.get('note','')
        PAIRS.append(dict(store=st,sku=sku,name=SKU_NAME[sku],**f,
                          pos_book=pos_book,pos_err=pos_err,phys=phys,status=status,note=note))

# ============ 4. 核对引擎（DIFF-001~008） ============
def classify(diff, book_fix):
    """diff=实盘-修正账面; book_fix=修正账面(流水轧差)
    DIFF-003: 重大=|diff|>=10 或 (差异率>20%且|diff|>=4); 轻微=|diff|<=2; 其余=一般"""
    if diff==0: return '无差异'
    ad=abs(diff)
    rate = 100.0 if book_fix==0 else ad/book_fix*100
    if ad>=10 or (rate>20 and ad>=4): return '重大'
    if ad<=2: return '轻微'
    return '一般'

def cause(r):
    """归因针对'修正账面后的实盘差异'；账务差错额另列(DIFF-001)"""
    if r['phys'] is None: return '待盘'
    d = r['phys']-r['book']
    if d==0 and r['pos_err']==0: return '无差异'
    if d==0: return '账务差错(已修正账面)'
    n=r['note'] or ''
    if '盘点差错' in n or '首次盘点' in n or '复盘后差异消除' in n: return '盘点差错(复盘消除)'
    if '未录入采购' in n or '到货' in n or ('调拨' in n and '未登记' in n) or ('调拨' in n and '未同步' in n): return '收货/调拨未入账'
    if '退货' in n and ('未入' in n or '未入库' in n): return '退货未入账'
    if '报损' in n or '破损' in n or '受潮' in n or '渗漏' in n: return '报损未登记'
    if '赠品' in n or '赠出' in n or '样品' in n or '随礼' in n: return '赠品/样品未登记'
    if '销售未同步' in n or '未同步录入' in n: return '销售未同步'
    if '未登记出库' in n or '未盘点周期' in n: return '未登记出库'
    return '其他(待归因)'

for r in PAIRS:
    r['book_fix']=r['book']           # 修正账面=流水轧差
    r['book_err']=r['pos_book']-r['book']  # 账务差错额
    if r['phys'] is None:
        r['diff']=None; r['diff_rate']=None; r['grade']='待盘'; r['cause']='待盘'
    else:
        r['diff']=r['phys']-r['book_fix']
        bf=r['book_fix']
        r['diff_rate']=None if r['diff']==0 else (100.0 if bf==0 else round(abs(r['diff'])/bf*100,1))
        r['grade']=classify(r['diff'],bf) if r['diff']!=0 else '无差异'
        r['cause']=cause(r)

# 门店汇总
STORE_SUM=[]
for st,_,_,_ in STORES:
    prs=[r for r in PAIRS if r['store']==st]
    n=len(prs); counted=[r for r in prs if r['phys'] is not None]
    diff_rows=[r for r in prs if r['diff'] not in (None,0)]
    major=[r for r in prs if r['grade']=='重大']
    general=[r for r in prs if r['grade']=='一般']
    minor=[r for r in prs if r['grade']=='轻微']
    pending=[r for r in prs if r['phys'] is None]
    ghost=[r for r in prs if r['phys']==0 and r['book_fix']>0]
    # 可售率
    book_avail=sum(1 for r in prs if r['book_fix']>0)
    phys_avail=sum(1 for r in prs if r['phys'] is not None and r['phys']>0)
    # 待盘计入分母不计入分子(保守)
    phys_avail_cons=phys_avail
    STORE_SUM.append(dict(store=st,n=n,counted=len(counted),pending=len(pending),
        diff_sku=len(diff_rows),major=len(major),general=len(general),minor=len(minor),
        ghost=len(ghost),book_avail=book_avail,phys_avail=phys_avail,
        book_rate=round(book_avail/n*100,1),phys_rate=round(phys_avail_cons/n*100,1)))

print('== 门店汇总 ==')
for s in STORE_SUM: print(s)
all_diff=[r for r in PAIRS if r['diff'] not in (None,0)]
print('差异SKU总数:',len(all_diff),'重大:',sum(1 for r in all_diff if r['grade']=='重大'),
      '一般:',sum(1 for r in all_diff if r['grade']=='一般'),'轻微:',sum(1 for r in all_diff if r['grade']=='轻微'))
print('账务差错:',[(r['store'],r['sku'],r['book_err']) for r in PAIRS if r['book_err']!=0])
print('待盘:',[(r['store'],r['sku']) for r in PAIRS if r['phys'] is None])
print('幽灵库存:',[(r['store'],r['sku'],r['book_fix']) for r in PAIRS if r['phys']==0 and r['book_fix']>0])
for r in all_diff: print(f"  {r['store']} {r['sku']:8s} book={r['book_fix']:3d} pos={r['pos_book']:3d} phys={r['phys']:3d} diff={r['diff']:+d} rate={r['diff_rate']} grade={r['grade']} cause={r['cause']}")

# ============ 5. xlsx 生成 ============
HDR_FILL=PatternFill('solid',fgColor='1F4E78'); HDR_FONT=Font(bold=True,color='FFFFFF',size=10)
TITLE_FONT=Font(bold=True,size=13); NOTE_FONT=Font(italic=True,size=9,color='555555')
THIN=Border(*[Side(style='thin',color='BFBFBF')]*4); WRAP=Alignment(wrap_text=True,vertical='top')
STORE_NAME={s[0]:s[1] for s in STORES}

def style_sheet(ws,headers,data,widths,title,notes=None):
    r=1; ws.cell(r,1,title).font=TITLE_FONT; r+=1
    if notes:
        for n in notes: ws.cell(r,1,n).font=NOTE_FONT; r+=1
        r+=1
    for j,h in enumerate(headers,1):
        c=ws.cell(r,j,h); c.fill=HDR_FILL; c.font=HDR_FONT; c.border=THIN; c.alignment=WRAP
    r+=1
    for row in data:
        for j,v in enumerate(row,1):
            c=ws.cell(r,j,v); c.border=THIN; c.alignment=WRAP
            if isinstance(v,float): c.number_format='#,##0.0'
        r+=1
    for j,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(j)].width=w
    ws.freeze_panes='A4'

# ---------- 附件01 门店主数据与在售目录 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='门店主数据'
hdr=['门店编码','门店名称','所在城市','门店类型','应在售SKU数','POS系统','本次盘点日']
data=[[s[0],s[1],s[2],s[3],len(ASSORT[s[0]]),'门店POS v4.2(统一)','2025-11-02'] for s in STORES]
style_sheet(ws,hdr,data,[10,26,16,10,12,22,12],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件01 门店主数据（2025-11月末盘点）',
 notes=['口径说明：①应在售SKU数=该店在售目录SKU数，差异核对与可售率分母均以此为准；②5家门店共68个门店×SKU盘点对象；③POS系统为统一门店POS v4.2。'])
ws2=wb.create_sheet('在售目录')
hdr2=['门店编码','门店名称','SKU编码','商品名称','应在售','备注']
data=[]
for st,_,_,_ in STORES:
    for sku in ASSORT[st]:
        note='体验店主推款' if st.startswith('CN') else ''
        data.append([st,STORE_NAME[st],sku,SKU_NAME[sku],'是',note])
style_sheet(ws2,hdr2,data,[10,26,10,20,9,14],
 '棉朵BloomBaby · 门店在售SKU目录（应在售口径）')
wb.save(os.path.join(ATT,'附件01_门店主数据与在售目录.xlsx'))

# ---------- 附件02 门店业务流水与POS账面 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='流水与账面'
hdr=['门店编码','SKU编码','商品名称','期初库存(10-01)','采购入库','调拨入库','调拨出库','销售出库','退货入库','报损出库','赠品出库','流水轧差账面','POS账面期末','账务差错额']
data=[]
for r in PAIRS:
    data.append([r['store'],r['sku'],r['name'],r['op'],r['pin'],r['tin'],r['tout'],r['sout'],
                 r['rin'],r['lout'],r['gout'],r['book'],r['pos_book'],r['book_err']])
style_sheet(ws,hdr,data,[10,10,18,11,10,10,10,10,10,10,10,12,12,11],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件02 门店业务流水与POS账面（2025-10-01~10-31）',
 notes=['口径说明：①流水轧差账面=期初+采购入库+调拨入库−调拨出库−销售出库−报损出库−赠品出库+退货入库；②POS账面期末为POS系统期末结存；③账务差错额=POS账面−流水轧差账面，非0即账面与流水不符(DIFF-001)；④销售出库为POS成交出库，退货入库为顾客退货回库。'])
wb.save(os.path.join(ATT,'附件02_门店业务流水与POS账面.xlsx'))

# ---------- 附件03 实物盘点表 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='实物盘点'
hdr=['门店编码','SKU编码','商品名称','实盘数量','盘点状态','盘点备注']
data=[]
for r in PAIRS:
    data.append([r['store'],r['sku'],r['name'],r['phys'] if r['phys'] is not None else '—',r['status'],r['note']])
style_sheet(ws,hdr,data,[10,10,18,11,10,60],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件03 实物盘点表（盘点日2025-11-02）',
 notes=['口径说明：①实盘数量="—"表示待盘(未盘)；②盘点状态=已盘/待盘/重盘；重盘以复盘数为准，首次盘点数仅留痕；③盘点备注为盘点人员现场记录，是差异归因(DIFF-004)的证据来源。'])
wb.save(os.path.join(ATT,'附件03_实物盘点表.xlsx'))

# ---------- 附件04 核对规则 ----------
wb=openpyxl.Workbook(); ws=wb.active; ws.title='核对规则'
hdr=['规则编号','规则名称','规则内容']
rules=[
 ['DIFF-001','账面校验','POS账面期末应=期初+采购入库+调拨入库−调拨出库−销售出库−报损出库−赠品出库+退货入库(即附件02"流水轧差账面")；若POS账面≠流水轧差账面，标记"账务差错"并以流水轧差账面为修正账面，再计算实盘差异；账务差错额单独列示并须立即修账'],
 ['DIFF-002','差异定义','差异=实盘数量−修正账面(件)，可正可负；差异率=|差异|÷修正账面×100%(修正账面=0且|差异|>0时差异率记100%)；实盘="—"(待盘)不参与差异计算'],
 ['DIFF-003','差异分级','重大差异：|差异|≥10件，或(差异率>20%且|差异|≥4件)；轻微差异：|差异|≤2件；一般差异：其余情形；差异=0为无差异'],
 ['DIFF-004','差异归因','按盘点备注与业务流水归因，归类取值：收货/调拨未入账(实盘>账面)、退货未入账(实盘>账面)、报损未登记(实盘<账面)、赠品/样品未登记(实盘<账面)、销售未同步(实盘<账面)、未登记出库(实盘<账面)、盘点差错(复盘后消除)、账务差错(已按DIFF-001修正)、其他(证据不足待查)'],
 ['DIFF-005','盘点状态处理','待盘SKU不参与差异判定，列入"未盘清单"；重盘SKU以复盘数为准，首次盘点差异仅留痕不计入正式差异'],
 ['DIFF-006','可售率口径','门店可售率=实盘>0的SKU数÷应在售SKU数×100%(实盘口径)；账面可售率=修正账面>0的SKU数÷应在售SKU数×100%；待盘SKU计入分母、不计入分子(保守口径)；"账面>0但实盘=0"记为幽灵库存，拉低实盘可售率'],
 ['DIFF-007','复核时限','重大差异24小时内复核并报供应链中心；一般差异72小时内归因；轻微差异月度汇总；账务差错立即修账不受时限约束'],
 ['DIFF-008','交付要素','《门店月末库存差异核验报告》须含：分店差异汇总、差异明细(含分级与归因)、未盘清单、账务差错清单、可售率影响对比、口径说明'],
]
style_sheet(ws,hdr,rules,[10,16,110],
 '棉朵BloomBaby · 商品可售率管理工作流 · 附件04 门店库存核对规则与差异分级（2025-11-02版）',
 notes=['说明：DIFF-001~008为本次核对的唯一依据；分级阈值与可售率口径为硬约束。'])
ws2=wb.create_sheet('分级参数')
svc=[['分级','判定条件','复核时限'],
     ['重大','|差异|≥10件，或差异率>20%且|差异|≥4件','24小时内复核并报供应链中心'],
     ['一般','|差异|3~9件且未达重大，或差异率≤20%但|差异|≥3件','72小时内归因'],
     ['轻微','|差异|≤2件','月度汇总'],
     ['账务差错','POS账面≠流水轧差账面','立即修账'],
     ['待盘','实盘="—"','列入未盘清单，顺延下周循环盘点']]
style_sheet(ws2,['分级','判定条件','复核时限'],svc,[12,60,40],'棉朵BloomBaby · 差异分级与复核参数')
wb.save(os.path.join(ATT,'附件04_库存核对规则与差异分级.xlsx'))

# ---------- deliverable ----------
wb=openpyxl.Workbook()
# Sheet1 差异汇总
ws=wb.active; ws.title='差异汇总'
hdr=['门店编码','门店名称','应在售SKU数','已盘SKU数','待盘SKU数','差异SKU数','重大','一般','轻微','账务差错','幽灵库存','账面可售率(%)','实盘可售率(%)','可售率差(pp)']
data=[]
for s in STORE_SUM:
    st=s['store']
    book_err=sum(1 for r in PAIRS if r['store']==st and r['book_err']!=0)
    data.append([st,STORE_NAME[st],s['n'],s['counted'],s['pending'],s['diff_sku'],s['major'],s['general'],s['minor'],book_err,s['ghost'],s['book_rate'],s['phys_rate'],round(s['book_rate']-s['phys_rate'],1)])
style_sheet(ws,hdr,data,[10,24,11,10,10,11,8,8,8,10,10,13,13,12],
 '棉朵BloomBaby · 门店月末库存差异核验报告（盘点日2025-11-02，口径DIFF-001~008）',
 notes=['口径说明：①差异SKU数=|差异|>0的已盘SKU数；②可售率差=账面可售率−实盘可售率(百分点)，正值表示账面高估；③待盘SKU计入分母不计入分子(DIFF-006)；④账务差错为POS账面与流水轧差不符条数。'])
# Sheet2 差异明细
ws2=wb.create_sheet('差异明细')
hdr2=['门店编码','SKU编码','商品名称','流水轧差账面','POS账面','实盘数量','差异(件)','差异率(%)','分级','归因','盘点备注']
data=[]
for r in PAIRS:
    if r['phys'] is None:
        continue
    if r['diff']==0 and r['book_err']==0:
        continue
    data.append([r['store'],r['sku'],r['name'],r['book'],r['pos_book'],r['phys'],
                 r['diff'],r['diff_rate'] if r['diff_rate'] is not None else '—',
                 r['grade'],r['cause'],r['note']])
style_sheet(ws2,hdr2,data,[10,10,18,12,10,10,9,10,8,18,56],
 '棉朵BloomBaby · 差异明细（仅列示有差异或账务差错记录）',
 notes=['口径说明：差异=实盘−修正账面(流水轧差)；POS账面≠流水轧差账面时先按DIFF-001修正再计算差异；归因为DIFF-004归类。'])
# Sheet3 未盘与差错清单
ws3=wb.create_sheet('未盘与差错清单')
hdr3=['类型','门店编码','SKU编码','商品名称','说明','处置建议']
data=[]
for r in PAIRS:
    if r['phys'] is None:
        data.append(['待盘',r['store'],r['sku'],r['name'],'盘点日未盘，实盘="—"','顺延下周循环盘点；期间该SKU可售率按保守口径处理'])
    if r['book_err']!=0:
        data.append(['账务差错',r['store'],r['sku'],r['name'],f"POS账面{r['pos_book']}≠流水轧差{r['book']}(差错{r['book_err']:+d}件)",'立即修账：以流水轧差为准调整POS期末结存'])
    if r['status']=='重盘':
        data.append(['重盘',r['store'],r['sku'],r['name'],'首次盘点差异较大，复盘后差异消除','首次盘点差异仅留痕，不计入正式差异(DIFF-005)'])
style_sheet(ws3,hdr3,data,[10,10,10,18,60,40],'棉朵BloomBaby · 未盘/账务差错/重盘清单',
 notes=['说明：待盘2条、账务差错2条、重盘1条；账务差错不受复核时限约束须立即修账(DIFF-007)。'])
# Sheet4 可售率影响
ws4=wb.create_sheet('可售率影响')
hdr4=['门店编码','门店名称','应在售SKU数','账面有货SKU数','实盘有货SKU数','账面可售率(%)','实盘可售率(%)','差异(pp)','幽灵库存SKU','主要失真原因']
data=[]
for s in STORE_SUM:
    st=s['store']
    ghosts=[r['sku'] for r in PAIRS if r['store']==st and r['phys']==0 and r['book_fix']>0]
    reason='账实不符导致账面高估' if s['ghost']>0 or s['diff_sku']>0 else '账实基本一致'
    data.append([st,STORE_NAME[st],s['n'],s['book_avail'],s['phys_avail'],s['book_rate'],s['phys_rate'],round(s['book_rate']-s['phys_rate'],1),'、'.join(ghosts) if ghosts else '无',reason])
style_sheet(ws4,hdr4,data,[10,24,11,12,12,13,13,10,24,30],
 '棉朵BloomBaby · 门店可售率影响对比（DIFF-006口径）',
 notes=['口径说明：待盘SKU计入分母不计入分子；幽灵库存=账面>0但实盘=0，会直接拉低实盘可售率；可售率差=账面−实盘(百分点)。'])
wb.save(os.path.join(DEL,'门店月末库存差异核验报告.xlsx'))

json.dump(dict(stores=STORES,assort={k:v for k,v in ASSORT.items()},pairs=PAIRS,store_sum=STORE_SUM),
          open(os.path.join(TMP,'derived.json'),'w'),ensure_ascii=False,indent=1,default=str)
print('\nFILES WRITTEN')
for f in sorted(os.listdir(ATT)): print(' att:',f)
print(' del:',os.listdir(DEL))
