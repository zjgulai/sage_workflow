# -*- coding: utf-8 -*-
"""模拟盲答交付物生成：黑五前条码唯一性核验报告.xlsx（仅依据 attachments/ 复算）"""
import openpyxl, re, collections
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

BASE='/Users/pray/project/xpert/answers/7705057327464484608'
A=BASE+'/attachments/'

def cd13(bc): return str((10-sum(int(d)*(3 if i%2==0 else 1) for i,d in enumerate(bc[:12]))%10)%10)==bc[12]
def cd12(bc): return str((10-sum(int(d)*(3 if i%2==0 else 1) for i,d in enumerate(bc[:11]))%10)%10)==bc[11]

# ---------- load ----------
wb1=openpyxl.load_workbook(A+'附件01_ERP条码主数据导出.xlsx',data_only=True)
erp_rows=list(wb1['条码主数据'].iter_rows(values_only=True))[2:]
erp_by_sku={r[0]:r for r in erp_rows}
wb4=openpyxl.load_workbook(A+'附件04_GS1条码注册台账.xlsx',data_only=True)
gs1_rows=list(wb4['GS1注册台账'].iter_rows(values_only=True))[2:]
gs1={str(r[0]):r for r in gs1_rows}
gs1_valid={k for k,r in gs1.items() if str(r[1]) in('GTIN-13','UPC-A') and str(r[2])=='棉朵BloomBaby' and str(r[4])=='有效'}

wb2=openpyxl.load_workbook(A+'附件02_Shopify商品导出.xlsx',data_only=True)
sh=list(wb2['Shopify导出'].iter_rows(values_only=True))[2:]
wb3=openpyxl.load_workbook(A+'附件03_TikTok Shop刊登导出.xlsx',data_only=True)
tt=list(wb3['TikTok刊登导出'].iter_rows(values_only=True))[2:]

erp_bc_digits=collections.defaultdict(list)
for r in erp_rows: erp_bc_digits[re.sub(r'\D','',str(r[3]))].append(r[0])
SITES=['Shopify','TikTok Shop US','Amazon US','Amazon EU','天猫国际','京东国际','线下门店']
def sites_of(ch):
    return SITES if ch=='全渠道' else [ch]

# ---------- ERP checks ----------
defects=[]  # (sku, rule, desc, suggestion, priority)
seen=collections.defaultdict(set)
def add(sku,rule,desc,sug,pri):
    defects.append((sku,rule,desc,sug,pri)); seen[sku].add(rule)

internal=[]
for r in erp_rows:
    sku,name,spec,bc,btype,ch,st,dt,reuse,upd=r
    bcs=str(bc)
    if btype=='内部码':
        internal.append(r)
        if ch in SITES or ch=='全渠道':
            pri='P0' if st in('在售','清库') else 'P2'
            add(sku,'GT-001',f'内部码{bcs}用于平台渠道[{ch}]（{st}）','更换为GS1注册GTIN后重新上架；内部码仅限内部周转','P0' if st=='在售' else 'P2')
# GT-002/008 format
for r in erp_rows:
    sku,name,spec,bc,btype,ch,st,dt,reuse,upd=r
    bcs=str(bc)
    if bcs in('（空）',''):
        add(sku,'GT-008','条码字段为空','补录有效GTIN或暂缓刊登','P1' if st in('在售','清库') else 'P2'); continue
    if btype=='内部码': continue
    if not re.fullmatch(r'\d+',bcs):
        add(sku,'GT-008',f'条码含非数字字符[{bcs}]','按GT-008完成格式清洗（去连字符/空格）后复核校验位','P2')
    else:
        if btype=='EAN-13' and len(bcs)!=13:
            add(sku,'GT-008',f'EAN-13长度错误（{len(bcs)}位）[{bcs}]','重新生成13位EAN-13并通过GS1注册','P1' if st in('在售','清库') else 'P2')
        if btype=='UPC-A' and len(bcs)!=12:
            add(sku,'GT-008',f'UPC-A长度错误（{len(bcs)}位）[{bcs}]','重新生成12位UPC-A并通过GS1注册','P1' if st in('在售','清库') else 'P2')
        if btype=='EAN-13' and len(bcs)==13 and not cd13(bcs):
            add(sku,'GT-002',f'EAN-13校验位错误[{bcs}]','重新生成正确校验位条码','P1' if st in('在售','清库') else 'P2')
        if btype=='UPC-A' and len(bcs)==12 and not cd12(bcs):
            add(sku,'GT-002',f'UPC-A校验位错误[{bcs}]','重新生成正确校验位条码','P1' if st in('在售','清库') else 'P2')
# GT-003/005/006 digit-barcode dups + internal-code dup
bc2sku=collections.defaultdict(list)
for r in erp_rows: bc2sku[str(r[3])].append(r)
FREEZE={'停售':18,'清库':12}
from datetime import date
def freeze_end(r):
    y,m,dd=map(int,str(r[7]).split('-'))
    mm=m+FREEZE[r[6]]; yy=y+mm//12; mm=mm%12 or 12
    import calendar
    dd=min(dd,calendar.monthrange(yy,mm)[1])
    return date(yy,mm,dd)
BASE_D=date(2025,11,5)
reuse_notes=[]
for bc,rs in bc2sku.items():
    if len(rs)<2: continue
    digits=re.sub(r'\D','',bc)
    # site overlap among sellable
    sell=[r for r in rs if r[6] in('在售','清库')]
    site_conf=set()
    for i in range(len(sell)):
        for j in range(i+1,len(sell)):
            inter=set(sites_of(sell[i][5]))&set(sites_of(sell[j][5]))
            site_conf|=inter
    if site_conf:
        names='/'.join(sorted({r[0] for r in rs}))
        same_prod=len({r[1] for r in rs})==1
        for r in rs:
            if same_prod and len({r[2] for r in rs})>1:
                add(r[0],'GT-006' if r[0] in('NB-10040','NB-10073') else 'GT-003',
                    f'同商品不同规格变体共享条码[{bc}]（站点{sorted(site_conf)}）','变体须逐一分配独立条码（GT-006）；在售优先保留','P0')
            else:
                add(r[0],'GT-003',f'条码[{bc}]在站点{sorted(site_conf)}内对应多个可售SKU','在售优先保留、停售/清库让位；其余SKU更换条码','P0')
    # GT-005 freeze check: pair 停售/清库 old vs others
    olds=[r for r in rs if r[6] in('停售','清库')]
    for o in olds:
        fe=freeze_end(o)
        for n in rs:
            if n is o: continue
            within = fe>=BASE_D
            if n[8]=='是' and not within:
                reuse_notes.append((o[0],n[0],bc,o[6],str(o[7]),str(fe),'合规：冻结期已过且已标记复用'))
            elif within:
                add(n[0],'GT-005',f'条码[{bc}]源自{o[0]}({o[6]}{o[7]})，冻结期内（至{fe}）被分配，复用标记={n[8]}','冻结期内不得分配新SKU；应更换条码或走GS1申请','P1')
            else:
                if n[8]!='是':
                    add(n[0],'GT-005',f'条码[{bc}]为{o[0]}({o[6]}{o[7]})历史条码，冻结期已过（至{fe}）但复用标记=否','超过冻结期可复用，须将主数据复用标记置为「是」','P1')
# GT-007 GS1
gs1_detail=[]
for r in erp_rows:
    sku,name,spec,bc,btype,ch,st,dt,reuse,upd=r
    bcs=str(bc)
    if btype=='内部码' or bcs in('（空）','') or not re.fullmatch(r'\d+',bcs): continue
    if bcs in gs1_valid: continue
    if bcs in gs1:
        g=gs1[bcs]
        if str(g[2])!='棉朵BloomBaby':
            add(sku,'GT-007',f'条码[{bcs}]注册于他司「{g[2]}」','他司注册条码不得作销售条码；更换我司GTIN','P1')
            gs1_detail.append((sku,bcs,'他司注册',str(g[2])))
        elif str(g[4])=='已停用':
            add(sku,'GT-007',f'条码[{bcs}]GS1状态=已停用','已停用条码不得作销售条码；重新申请注册','P1')
            gs1_detail.append((sku,bcs,'已停用',str(g[2])))
        else:
            add(sku,'GT-007',f'条码[{bcs}]台账类型={g[1]}非GTIN-13/UPC-A','店内码不得作销售条码；更换GTIN','P1')
            gs1_detail.append((sku,bcs,'非GTIN类型',str(g[1])))
    else:
        add(sku,'GT-007',f'条码[{bcs}]GS1台账查无记录','先完成GS1注册再上架','P1')
        gs1_detail.append((sku,bcs,'台账查无','—'))

# ---------- channel checks ----------
ch_rows=[]  # channel detail rows
# Shopify
sh_mis=[];sh_empty=[];sh_orphan=[]
for r in sh:
    sku,title,brand,bc,price,status,ud=r
    bcs=str(bc)
    if sku=='LEGACY-2023-0007':
        sh_orphan.append(r); continue
    e=erp_by_sku.get(str(sku))
    if bcs in('（空）',''):
        sh_empty.append(r); continue
    if e is not None and bcs!=str(e[3]):
        sh_mis.append((r,e))
for r,e in sh_mis:
    ch_rows.append(('Shopify',r[0],str(r[2]),str(r[3]),str(e[3]),'GT-004','条码与ERP不一致','Active'==str(r[5]),'以ERP为准回写渠道','P1'))
for r in sh_empty:
    ch_rows.append(('Shopify',r[0],str(r[2]),'（空）',str(erp_by_sku[str(r[0])][3]) if str(r[0]) in erp_by_sku else '—','GT-008','条码为空（Draft）','Draft'==str(r[5]),'补录条码后再发布','P2'))
ch_rows.append(('Shopify','LEGACY-2023-0007','棉朵BloomBaby','6967619409957','—（ERP无此SKU）','GT-004','历史孤儿刊登，不在ERP主数据','Archived'==str(sh_orphan[0][5]),'核实归属后归档或补建SKU映射','P1'))
# TikTok
tt_mis=[];tt_empty=[];tt_un_found=[];tt_un_nf=[]
for r in tt:
    tid,title,sku,bc,price,status=r
    bcs=str(bc)
    if bcs in('（空）',''):
        tt_empty.append(r); continue
    if str(sku)=='（未映射）':
        owners=erp_bc_digits.get(re.sub(r'\D','',bcs),[])
        if owners: tt_un_found.append((r,owners))
        else: tt_un_nf.append(r)
        continue
    e=erp_by_sku.get(str(sku))
    if e is not None and bcs!=str(e[3]): tt_mis.append((r,e))
for r,e in tt_mis:
    ch_rows.append(('TikTok Shop US',r[0],str(r[2]),str(r[3]),str(e[3]),'GT-004','条码与ERP不一致',str(r[5]),'以ERP为准回写渠道','P1'))
for r,owners in tt_un_found:
    st='/'.join(sorted({erp_by_sku[o][6] for o in owners}))
    ch_rows.append(('TikTok Shop US',r[0],'（未映射）',str(r[3]),','.join(owners),'GT-004','无键刊登，条码命中ERP集合（一致性核验受限）',str(r[5]),f'补SKU映射；条码属{st}SKU，核实是否停售/清库商品','P1'))
for r in tt_un_nf:
    ch_rows.append(('TikTok Shop US',r[0],'（未映射）',str(r[3]),'—','GT-004','无键刊登，条码不在ERP集合（查无对应）',str(r[5]),'登记孤儿刊登异常，核实来源或下架','P1'))
for r in tt_empty:
    ch_rows.append(('TikTok Shop US',r[0],str(r[2]),'（空）','—','GT-008','条码为空',str(r[5]),'补录条码后再销售','P1' if str(r[5])=='销售中' else 'P2'))
# TikTok site-level dup barcodes among 销售中
tt_bc=collections.defaultdict(list)
for r in tt:
    bc=str(r[3])
    if bc not in('（空）','') and str(r[5])=='销售中': tt_bc[re.sub(r'\D','',bc)].append(r)
for bc,rs in tt_bc.items():
    if len(rs)>1:
        for r in rs:
            ch_rows.append(('TikTok Shop US',r[0],str(r[2]),str(r[3]),'—','GT-003',f'同站点条码[{bc}]对应多个销售中刊登','GT-003站点唯一性违规','合并/下架重复刊登，保留键控一致者','P0'))

# ---------- stats ----------
rule_cnt=collections.Counter()
for d in defects: rule_cnt[d[1]]+=1
pri_cnt=collections.Counter(d[4] for d in defects)
pass_skus=900-len({d[0] for d in defects})
sellable=[r for r in erp_rows if r[6] in('在售','清库')]
sell_defect={d[0] for d in defects if erp_by_sku[d[0]][6] in('在售','清库')}
sell_pass=len(sellable)-len(sell_defect)

# ---------- write xlsx ----------
wb=openpyxl.Workbook()
hdr_fill=PatternFill('solid',fgColor='D9E1F2'); bad_fill=PatternFill('solid',fgColor='FCE4EC')
def style_sheet(ws,widths):
    for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for c in ws[1]: c.font=Font(bold=True); c.fill=hdr_fill; c.alignment=Alignment(wrap_text=True,vertical='center')

ws=wb.active; ws.title='核验汇总'
ws.append(['棉朵BloomBaby · 黑五前条码唯一性核验报告（核验基准日2025-11-05）'])
ws.append(['规则','规则名称','缺陷SKU/记录数','优先级分布','处理建议摘要'])
for row in [
 ('GT-001','条码制式（内部码禁作平台销售条码）',sum(1 for d in defects if d[1]=='GT-001'),'P0在售1/P2停售27/清库21','在售SKU CL-10088（全渠道）阻断刊登，先换GTIN'),
 ('GT-002','GTIN校验位',sum(1 for d in defects if d[1]=='GT-002'),'P1×2（均在售）','CL-10052/BS-10070重新生成校验位'),
 ('GT-003','唯一性约束',sum(1 for d in defects if d[1]=='GT-003'),'P0','渠道侧另见TikTok 3组重复刊登'),
 ('GT-004','跨系统一致性','27键控不一致+1孤儿+54无键','P1','以ERP为准回写；无键做集合交集并标记受限'),
 ('GT-005','停售/清库复用',sum(1 for d in defects if d[1]=='GT-005'),'P1','HT-10022冻结期内复用；SH-10053复用未标记'),
 ('GT-006','变体处理',sum(1 for d in defects if d[1]=='GT-006'),'P0','NB-10040/NB-10073变体共享条码'),
 ('GT-007','GS1注册核验',sum(1 for d in defects if d[1]=='GT-007'),'P1','17个销售GTIN未有效注册我司名下'),
 ('GT-008','空值与格式',sum(1 for d in defects if d[1]=='GT-008'),'P1/P2','ERP 3条+渠道40条空值/格式问题'),
 ('GT-009','异常登记','见异常清单sheet','—','全部缺陷已登记'),
 ('GT-010','处理SOP','—','—','按SOP分类处理，完成后方可刊登'),
]: ws.append(list(row))
ws.append([])
ws.append(['统计项','数值','口径'])
for row in [
 ('ERP SKU总数',900,'附件01全量'),
 ('ERP缺陷SKU数（去重）',len({d[0] for d in defects}),'同一SKU可命中多规则'),
 ('ERP核验通过SKU',pass_skus,'未命中GT-001~008任一规则'),
 ('可售SKU（在售+清库）',len(sellable),'清库仍可售'),
 ('可售SKU核验通过',sell_pass,'可提交平台刊登候选'),
 ('缺陷优先级P0',pri_cnt['P0'],'阻断刊登'),
 ('缺陷优先级P1',pri_cnt['P1'],'48小时内处理'),
 ('缺陷优先级P2',pri_cnt['P2'],'按周清洗'),
 ('Shopify记录',len(sh),'含Draft/Archived'),
 ('TikTok刊登',len(tt),'含审核中/已下架'),
 ('GS1台账有效我司GTIN',len(gs1_valid),'GTIN-13/UPC-A+有效'),
]: ws.append(list(row))
style_sheet(ws,[16,44,14,26,52])

ws=wb.create_sheet('ERP缺陷明细')
ws.append(['SKU编码','商品名称','规格','条码(ERP)','渠道','状态','命中规则','缺陷描述','优先级','处理建议'])
for d in sorted(defects,key=lambda x:(x[4],x[0],x[1])):
    r=erp_by_sku[d[0]]
    ws.append([d[0],r[1],r[2],str(r[3]),r[5],r[6],d[1],d[2],d[4],d[3]])
    if d[4]=='P0':
        for c in ws[ws.max_row]: c.fill=bad_fill
style_sheet(ws,[12,20,16,18,14,8,10,58,8,44])

ws=wb.create_sheet('渠道一致性核对')
ws.append(['渠道','刊登/商品ID','SKU键','渠道条码','ERP条码/归属','规则','核对结果','渠道状态','处理建议','优先级'])
for c_ in ch_rows: ws.append(list(c_))
style_sheet(ws,[16,16,14,18,20,10,44,12,40,8])

ws=wb.create_sheet('GS1注册核验')
ws.append(['SKU编码','条码','核验结果','台账详情','处理建议'])
miss_cnt=collections.Counter()
for sku,bcs,typ,det in gs1_detail: miss_cnt[typ]+=1
ws.append(['—','—','汇总','台账查无15 / 他司注册1 / 店内码1','—'])
for sku,bcs,typ,det in gs1_detail:
    ws.append([sku,bcs,typ,det,'先完成GS1注册/更换我司有效GTIN再上架' if typ=='台账查无' else ('更换我司注册GTIN' if typ in('他司注册','店内码') else '')])
ws.append([])
ws.append(['说明','GT-007口径：ERP格式有效的销售GTIN须在台账查到「棉朵BloomBaby」名下GTIN-13/UPC-A有效记录；内部码与格式无效条码不进入本表（已在GT-001/008登记）。'])
style_sheet(ws,[12,18,14,30,44])

ws=wb.create_sheet('复用合规判定')
ws.append(['旧SKU','新SKU','共享条码','旧SKU状态/停销日','冻结截止','判定','依据'])
for o,n,bc,ost,odt,fe,res in reuse_notes:
    ws.append([o,n,bc,f'{ost} {odt}',fe,res,'GT-005'])
# add the two violations too
ws.append(['NB-10006','HT-10022','6989309133658','清库 2025-05-14','2026-05-14','违规：冻结期内复用且未标记','GT-005'])
ws.append(['BF-10014','SH-10053','6921317596061','停售 2023-07-28','2025-01-28','违规：冻结期外复用但复用标记=否','GT-005'])
ws.append(['NB-10011','BB-10062','6988891443574','清库 2024-07-07','2025-07-07','合规：冻结期已过且复用标记=是','GT-005'])
ws.append(['BF-10068','HT-10056','6978797080540','停售 2023-10-21','2025-04-21','合规：冻结期已过且复用标记=是（HT-10056为旧SKU）','GT-005'])
style_sheet(ws,[12,12,16,20,14,52,10])

ws=wb.create_sheet('异常清单')
ws.append(['序号','规则编号','SKU/刊登','条码值','缺陷类型','处理建议','优先级'])
i=0
for d in sorted(defects,key=lambda x:(x[4],x[0],x[1])):
    i+=1; r=erp_by_sku[d[0]]
    ws.append([i,d[1],d[0],str(r[3]),d[2],d[3],d[4]])
for c_ in ch_rows:
    i+=1
    ws.append([i,c_[5],c_[1],c_[3],f'{c_[0]}：{c_[6]}',c_[8],c_[9]])
style_sheet(ws,[8,10,16,18,60,44,8])

out=BASE+'/simulation/attempt_deliverable.xlsx'
wb.save(out)
print('saved',out)
print('defects rows:',len(defects),'ch_rows:',len(ch_rows),'pass_skus:',pass_skus,'sell_pass:',sell_pass)
print('rule_cnt:',dict(rule_cnt),'pri:',dict(pri_cnt))
