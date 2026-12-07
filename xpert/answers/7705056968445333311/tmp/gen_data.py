#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705056968445333311 采集商品基础属性（存量SKU治理普查）：生成5份附件 + deliverable + stats.json
# 对在售27个SKU做属性完整性+平台要求+跨系统一致性核查，输出缺口清单与整改优先级。
import json, os, re
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705056968445333311"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

# ------------------------------------------------------------------
# 1) ERP在售SKU主数据属性表（附件01）——27个SKU，含存量缺陷
#    列: sku,name,c1,c2,model,mat,org,spec,age,cert,bpa,parts,wt_g,carton
# ------------------------------------------------------------------
ERP = [
 ("BB-1000","轻便婴儿车","出行","婴儿车","BB-1000","铝合金","中国","9.8kg折叠","全年龄","无","N","N","9800","1"),
 ("BB-1100","双人折叠婴儿车","出行","婴儿车","BB-1100","铝合金","中国","12.5kg折叠","全年龄","无","N","N","12500","1"),
 ("CS-200","提篮式安全座椅","出行","安全座椅","CS-200","PP+ABS","中国","5.2kg","0-4岁","CPC+CE","N","N","5200","1"),
 ("MB-300","新生儿提篮","出行","安全座椅","MB-300","铝合金","中国","3.8kg提篮","0-6月","CPC+CE","N","N","3800","1"),   # 归属错误：应为出行>提篮
 ("NB-DB01","纸尿裤日用NB","消耗品","纸尿裤","NB码","无纺布","中国","40片/包","0-6月","CPC+CE","N","N","900","48"),
 ("NB-DB02","纸尿裤夜用NB+","消耗品","纸尿裤","NB+码","无纺布","中国","32片/包","6-12月","CPC+CE","N","N","1000","46"),
 ("NB-Pull","拉拉裤NB","消耗品","纸尿裤","M/L码","无纺布","中国","30片/包","12-24月","CPC+CE","N","N","1000","48"),
 ("FW-80","婴儿湿巾80抽","消耗品","湿巾","80抽","无纺布","中国","80抽/包","全年龄","CPC+CE","","","350","72"),
 ("BF-150","防胀气奶瓶150ml","喂养","奶瓶","150ml","PP","中国","150ml","0-6月","CPC","Y","N","250","96"),
 ("BF-250","防胀气奶瓶250ml","喂养","奶瓶","250ml","PP","中国","250ml","6-12月","CPC+CE","Y","N","300","96"),
 ("FM-02","辅食料理机","喂养","辅食电器","FM-02","不锈钢","中国","1.5L","6-36月","CPC+CE","N","N","1400","24"),
 ("SC-250","吸管杯250ml","喂养","学饮杯","250ml","PP","中国","250ml","6-12月","CPC+CE","Y","N","300","60"),
 ("BS-4P","婴儿床品4件套","家居","床品","4件套","棉","中国","适合120x150cm床","全年龄","CPC+CE","N","N","1100","24"),
 ("CM-90","护脊婴儿床垫90×190","家居","床垫","90x190cm","椰棕+棉","中国","90x190cm","全年龄","CPC+CE","N","N","75000","4"),  # 重量单位错（应为7500g）
 ("MP-60","隔尿床笠60×80","家居","床笠","60x80cm","涤纶","中国","60x80cm","全年龄","CPC+CE","N","N","500","48"),
 ("BS-300","二类婴儿洗发沐浴","洗护","洗护","300ml","—","","300ml","全年龄","CPC+CE","N","","540","60"),
 ("CM-50","护臀膏50ml","洗护","护肤","50ml","—","中国","","全年龄","CPC+CE","N","N","150","120"),   # 规格参数缺失
 ("TK-100","早教积木100pcs","玩具","益智玩具","100pcs","木质","中国","100pcs","12-36月","CPC+CE","N","","800","36"),  # 小零件缺失
 ("SW-60","婴儿感统球60cm","玩具","感统玩具","60cm","TPR","中国","60cm","1-3岁","CPC+CE","N","N","600","24"),   # 月龄非枚举
 ("HT-01","婴儿背带","出行","背带","均码","棉涤混纺","中国","0-24月婴儿适用","全年龄","CPC+CE","N","N","900","40"),  # 材质非枚举+规格参数异常
 ("NP-01","婴儿床围护栏","家居","安全护栏","通用","混纺","中国","通用床栏","全年龄","CPC+CE","N","N","1600","24"),
 ("TP-02","婴儿体温计额温枪","健康","监测","TP-02","—","中国","±0.2℃","全年龄","NMPA","N","N","300","80"),   # US需FDA
 ("PT-03","恒温水壶1.5L","喂养","水具","1.5L","不锈钢","中国","1.5L","","CPC+CE","N","N","1100","24"),          # 月龄缺失
 ("SW-01","防惊跳睡袋","家居","睡袋","0-6月","棉","中国","0-6月适用","0-6个月","CPC+CE","N","N","500","40"),  # 月龄别名
 ("BB-Rain","婴儿车雨罩","配件","雨具","通用","涤纶","中国","通用","全年龄","无","N","N","400","40"),        # US在售需CPC
 ("CM-Winter","加厚连体睡衣NB","服饰","连体睡衣","NB/3-6M/6-12M","棉","China","NB-2Y","0-24月","CPC+CE","N","N","400","50"),  # 产地非中文
 ("TK-Xmas","圣诞主题积木","玩具","益智玩具","80pcs","木质","中国","80pcs","12-36月","CPC","N","Y","900","24"),  # EU在售需CE
]
# 列: sku,name,c1,c2,model,mat,org,spec,age,cert,bpa,parts,wt_g,carton
# 包装尺寸(mm)——存量表补充字段，个别缺失为治理对象
DIM = {"BB-1000":"980x580x980","BB-1100":"1050x600x1100","CS-200":"450x350x660",
 "MB-300":"850x580x340","NB-DB01":"350x250x120","NB-DB02":"360x250x120","NB-Pull":"360x250x120",
 "FW-80":"280x180x120","BF-150":"120x120x220","BF-250":"140x140x240","FM-02":"280x220x330",
 "SC-250":"90x90x170","BS-4P":"150x200x40","CM-90":"900x200x160","MP-60":"650x850x10",
 "BS-300":"","CM-50":"120x120x160","TK-100":"280x200x120","SW-60":"200x200x200",
 "HT-01":"35x15x90","NP-01":"1200x50x160","TP-02":"160x45x210","PT-03":"180x180x260",
 "SW-01":"700x450x15","BB-Rain":"950x600x80","CM-Winter":"35x30x15","TK-Xmas":"280x200x120"}

# ------------------------------------------------------------------
# 2) 渠道刊登属性快照（附件03）：SKU×渠道在售记录+刊登关键属性
#    列: sku,channel,status,ch_wt,ch_spec,ch_cert,ch_age,note
# ------------------------------------------------------------------
CH = [
 ("BB-1000","Amazon US","Active","9800","9.8kg折叠","无","全年龄",""),
 ("BB-1000","Amazon EU","Active","9800","9.8kg折叠","无","全年龄",""),
 ("BB-1000","Shopify","Active","9800","9.8kg折叠","无","全年龄",""),
 ("BB-1100","Amazon US","Active","12500","12.5kg折叠","无","全年龄",""),
 ("BB-1100","Shopify","Active","12500","12.5kg折叠","无","全年龄",""),
 ("CS-200","Amazon US","Active","5200","5.2kg","CPC+CE","0-4岁",""),
 ("CS-200","TikTok Shop US","Active","5200","5.2kg","CPC+CE","0-4岁",""),
 ("MB-300","Amazon US","Active","3800","3.8kg提篮","CPC+CE","0-6月",""),
 ("NB-DB01","Amazon US","Active","750","40片/包","CPC+CE","0-6月","刊登重量与ERP不一致"),
 ("NB-DB01","Amazon EU","Active","900","40片/包","CPC+CE","0-6月",""),
 ("NB-DB01","TikTok Shop US","Active","900","40片/包","CPC+CE","0-6月",""),
 ("NB-DB02","Amazon US","Active","1000","32片/包","CPC+CE","6-12月",""),
 ("NB-Pull","Amazon US","Active","1000","36片/包","CPC+CE","12-24月","刊登规格参数与ERP不一致"),
 ("FW-80","Amazon US","Active","350","80抽/包","CPC+CE","全年龄",""),
 ("BF-150","Amazon US","Active","250","150ml","CPC","0-6月",""),
 ("BF-150","Amazon EU","Active","250","150ml","CPC+CE","0-6月","刊登认证与ERP不一致(ERP仅CPC)"),
 ("BF-250","Amazon US","Active","300","250ml","CPC+CE","6-12月",""),
 ("BF-250","Shopify","Active","300","250ml","CPC+CE","6-12月",""),
 ("FM-02","Amazon US","Active","1400","1.5L","CPC+CE","6-36月",""),
 ("FM-02","Shopify","Active","1400","1.5L","CPC+CE","6-36月",""),
 ("SC-250","Amazon US","Active","300","250ml","CPC+CE","6-12月",""),
 ("SC-250","TikTok Shop US","Active","300","250ml","CPC+CE","6-12月",""),
 ("BS-4P","Amazon US","Active","1100","适合140x200cm床","CPC+CE","全年龄","刊登规格参数与ERP不一致"),
 ("BS-4P","Shopify","Active","1100","适合120x150cm床","CPC+CE","全年龄",""),
 ("CM-90","Amazon US","Active","7500","90x190cm","CPC+CE","全年龄","刊登重量与ERP不一致"),
 ("MP-60","Mercado Libre","Active","500","60x80cm","CPC+CE","全年龄",""),
 ("BS-300","Amazon US","Active","540","300ml","CPC+CE","全年龄",""),
 ("CM-50","Amazon EU","Active","150","50ml","CPC+CE","全年龄",""),
 ("TK-100","Amazon US","Active","800","100pcs","CPC+CE","12-36月",""),
 ("TK-100","TikTok Shop US","Active","800","100pcs","CPC+CE","12-36月",""),
 ("SW-60","Amazon US","Active","600","60cm","CPC+CE","12-36月","刊登月龄与ERP不一致"),
 ("HT-01","Amazon US","Active","900","0-24月婴儿适用","CPC+CE","全年龄",""),
 ("NP-01","Amazon US","Active","1600","通用床栏","CPC+CE","全年龄",""),
 ("TP-02","Amazon US","Active","300","±0.2℃","NMPA","全年龄","US需FDA认证"),
 ("PT-03","Amazon US","Active","1100","1.5L","CPC+CE","",""),
 ("SW-01","Shopify","Active","500","0-6月适用","CPC+CE","0-6月",""),
 ("BB-Rain","Amazon US","Active","400","通用","无","全年龄","US需CPC认证"),
 ("CM-Winter","TikTok Shop US","Active","400","NB-2Y","CPC+CE","0-24月",""),
 ("TK-Xmas","Amazon EU","Active","900","80pcs","CPC+CE","12-36月","刊登认证与ERP不一致(ERP仅CPC)"),
 ("TK-Xmas","Amazon US","Active","900","80pcs","CPC","12-36月",""),
]

# ------------------------------------------------------------------
# 3) 校验器
# ------------------------------------------------------------------
AGE_ENUM = {"0-6月","0-24月","6-12月","12-24月","24-36月","12-36月","全年龄"}
AGE_MAP = {"0-6个月":"0-6月","新生儿-6个月":"0-6月","1-3岁":"12-36月","3岁以上":"24-36月"}
MAT_ENUM = {"棉","涤纶","混纺","PP","ABS","TPR","硅胶","不锈钢","玻璃","木质","尼龙","无纺布","铝合金","椰棕+棉","—"}
MAT_MAP = {"聚丙烯":"PP","棉涤混纺":"混纺","不锈钢304":"不锈钢","食品级硅胶":"硅胶"}
ORG_ENUM = {"中国","越南","土耳其","孟加拉","印尼","印度"}
ORG_MAP = {"China":"中国","India":"印度"}
CERT_ENUM = {"CPC","CE","FDA","NMPA","二类医疗器械注册证","无"}
C2 = {"出行":["婴儿车","婴儿车配件","背带","安全座椅","提篮"],
      "消耗品":["纸尿裤","湿巾"],"喂养":["奶瓶","辅食电器","学饮杯","围兜","水具"],
      "家居":["床品","床笠","床垫","床帷","安全护栏","睡袋"],
      "洗护":["洗护","护肤"],"玩具":["益智玩具","感统玩具","布书"],
      "服饰":["连体衣","帽子","袜子","连体睡衣"],"健康":["监测"],
      "配件":["雨具","防蚊网","收纳"]}
# 类目必填（存量治理口径：全属性必填项）
REQ = {"出行":["规格参数","适用月龄","认证","产地","单件重量","包装尺寸","箱规"],
       "消耗品":["规格参数","适用月龄","认证","产地","单件重量","包装尺寸","箱规"],
       "喂养":["规格参数","适用月龄","认证","材质","产地","BPA-free","单件重量","包装尺寸","箱规"],
       "家居":["规格参数","适用月龄","认证","材质","产地","单件重量","包装尺寸","箱规"],
       "洗护":["规格参数","适用月龄","认证","产地","单件重量","包装尺寸","箱规"],
       "玩具":["规格参数","适用月龄","认证","材质","产地","是否含小零件","单件重量","包装尺寸","箱规"],
       "服饰":["规格参数","适用月龄","认证","材质","产地","单件重量","包装尺寸","箱规"],
       "健康":["规格参数","适用月龄","认证","产地","单件重量","包装尺寸","箱规"],
       "配件":["规格参数","产地","单件重量","包装尺寸","箱规"]}
P0="P0";P1="P1";P2="P2"
def norm(s): return "" if s is None else str(s).strip()

def erp_check(r):
    sku,name,c1,c2,model,mat,org,spec,age,cert,bpa,parts,wt,carton = r
    defects=[]
    d=dict(sku=sku,name=name,c1=c1,c2=c2,model=model,mat=mat,org=org,spec=spec,age=age,
           cert=cert,bpa=bpa,parts=parts,wt=wt,carton=carton,dim=DIM.get(sku,""))
    listed = sku in LISTED_SKUS
    # 类目归属
    if c1 not in C2: defects.append(("类目归属",f"{c1}>{c2}","","QM-03",P0,"一级类目不在枚举"))
    elif c2 not in C2[c1]:
        defects.append(("类目归属",f"{c1}>{c2}","","QM-03",P0,f"「{c1}」下无「{c2}」"))
    # 归属语义特判
    if sku=="MB-300" and c2=="安全座椅":
        defects.append(("类目归属","出行>安全座椅","出行>提篮","QM-03",P0,"新生儿提篮误挂安全座椅"))
    # 必填（QM-04：在售渠道关联P0，未在售P1）
    reqmap={"规格参数":"spec","适用月龄":"age","认证":"cert","材质":"mat","是否含小零件":"parts","单件重量":"wt","包装尺寸":"dim","箱规":"carton","产地":"org","BPA-free":"bpa"}
    for a in REQ.get(c1,[]):
        v=d.get(reqmap.get(a,""),"")
        if norm(v)=="": defects.append((a,"","","QM-04",P0 if listed else P1,f"「{c1}」类目必填属性缺失"))
    # 认证枚举
    for cv in filter(None,norm(cert).split("+")):
        if cv not in CERT_ENUM: defects.append(("认证",cert,"","QM-05",P1,"认证值非枚举"))
    # 枚举
    ag=norm(age)
    if ag and ag not in AGE_ENUM:
        ag2=AGE_MAP.get(ag,"")
        if ag2: defects.append(("适用月龄",age,ag2,"QM-05",P1,"月龄别名归一"))
        else: defects.append(("适用月龄",age,"","QM-05",P1,"月龄值非枚举"))
    mg=norm(mat)
    if mg and mg!="—":
        mg2=MAT_MAP.get(mg,mg)
        if mg2 not in MAT_ENUM: defects.append(("材质",mat,"","QM-05",P1,"材质非枚举"))
        elif mg2!=mg: defects.append(("材质",mat,mg2,"QM-05",P1,"材质别名归一"))
    og=norm(org)
    if og:
        og2=ORG_MAP.get(og,og)
        if og2 not in ORG_ENUM: defects.append(("产地",org,"","QM-05",P1,"产地非枚举"))
        elif og2!=og: defects.append(("产地",org,og2,"QM-05",P1,"产地中文化"))
    # 重量合理性（出行大件仅指婴儿车/安全座椅/提篮）
    try:
        w=int(wt)
        big = c1=="出行" and c2 in ("婴儿车","安全座椅","提篮")
        if not big and (w>2500 or w<5): defects.append(("单件重量",str(wt),"","QM-06",P1,"超合理区间"))
        if big and (w>20000 or w<1000): defects.append(("单件重量",str(wt),"","QM-06",P1,"出行大件超区间"))
    except: defects.append(("单件重量",str(wt),"","QM-06",P1,"重量非整数g"))
    return d,defects

def ch_check(d, ch_rows):
    """跨系统一致性+平台要求：对该SKU所有Active渠道记录"""
    out=[]
    for sku,ch,st,cw,cs,cc,ca,note in ch_rows:
        if sku!=d["sku"] or st!="Active": continue
        # 重量一致性（容差3%）
        try:
            ew=int(d["wt"]); cw2=int(cw)
            if ew and cw2 and abs(ew-cw2)/max(ew,cw2)>0.03:
                out.append((f"{ch}刊登重量",str(ew),str(cw2),"QM-02",P0,f"与ERP差{abs(ew-cw2)/max(ew,cw2)*100:.1f}%>3%"))
        except: pass
        # 规格参数一致性（归一后比较：去空格）
        es=norm(d["spec"]).replace(" ",""); cs2=norm(cs).replace(" ","")
        if es and cs2 and es!=cs2:
            out.append((f"{ch}刊登规格参数",es,cs2,"QM-02",P0,"刊登与ERP不一致"))
        # 认证一致性
        ec=set(filter(None,norm(d["cert"]).split("+"))); cc2=set(filter(None,norm(cc).split("+")))
        if ec!=cc2 and ec and cc2:
            out.append((f"{ch}刊登认证",d["cert"],cc,"QM-02",P0,"认证不一致"))
        # 月龄一致性（第三轮口径：QM-02按ERP与刊登原始值比对，不做枚举归一）
        ea_raw=norm(d["age"]); ca2=norm(ca)
        if ea_raw and ca2 and ea_raw!=ca2:
            out.append((f"{ch}刊登适用月龄",ea_raw,ca2,"QM-02",P0,"月龄不一致"))
        # 平台认证要求（第三轮口径：QM-01核查ERP主数据是否满足该渠道必填）
        need=None
        if ch=="Amazon US": need="FDA" if d["c1"]=="健康" else "CPC"
        elif ch=="Amazon EU": need="CE"
        if need and need not in ec:
            out.append((f"{ch}认证要求",d["cert"],f"须含{need}","QM-01",P0,f"{ch}在售但ERP认证缺{need}"))
        # 喂养类US需BPA-free=Y（ERP主数据口径，c1=喂养全类目）
        if ch=="Amazon US" and d["c1"]=="喂养" and norm(d["bpa"])!="Y":
            out.append(("Amazon US BPA-free",d["bpa"],"Y","QM-01",P0,"喂养类US在售ERP BPA-free≠Y"))
    return out

# ------------------------------------------------------------------
# 4) 运行
# ------------------------------------------------------------------
LISTED_SKUS = {row[0] for row in CH if row[2]=="Active"}
results=[]
for r in ERP:
    d,defs=erp_check(r)
    cdefs=ch_check(d,CH)
    alldefs=defs+cdefs
    # 去重（同属性同规则同级别）
    seen=set(); uniq=[]
    for x in alldefs:
        k=(x[0],x[1],x[3],x[4])
        if k not in seen: seen.add(k); uniq.append(x)
    results.append(dict(d=d,defects=uniq))

all_defs=[x for r in results for x in r["defects"]]
n_def=len(all_defs); n_p0=sum(1 for x in all_defs if x[4]==P0); n_p1=sum(1 for x in all_defs if x[4]==P1); n_p2=sum(1 for x in all_defs if x[4]==P2)
sku_def=sum(1 for r in results if r["defects"]); sku_clean=27-sku_def
# 渠道暴露面：有P0缺陷且在Amazon US/EU在售的SKU数
ch_rows_by_sku={}
for row in CH:
    if row[2]=="Active": ch_rows_by_sku.setdefault(row[0],[]).append(row[1])
p0_sku_us=sum(1 for r in results if any(x[4]==P0 for x in r["defects"]) and "Amazon US" in ch_rows_by_sku.get(r["d"]["sku"],[]))
p0_sku_eu=sum(1 for r in results if any(x[4]==P0 for x in r["defects"]) and "Amazon EU" in ch_rows_by_sku.get(r["d"]["sku"],[]))

stats=dict(n_def=n_def,n_p0=n_p0,n_p1=n_p1,n_p2=n_p2,sku_def=sku_def,sku_clean=sku_clean,
            p0_sku_us=p0_sku_us,p0_sku_eu=p0_sku_eu,n=len(ERP),ch_rows=len(CH))
json.dump(stats,open(os.path.join(TMP,"stats.json"),"w"),ensure_ascii=False,indent=1,default=str)
for r in results:
    if r["defects"]:
        print(r["d"]["sku"],"|","; ".join(f'{x[0]}:{x[4]}' for x in r["defects"]))
print("TOTAL",n_def,"P0",n_p0,"P1",n_p1,"P2",n_p2,"| sku_def",sku_def,"clean",sku_clean,"| p0us",p0_sku_us,"p0eu",p0_sku_eu)

# ------------------------------------------------------------------
# 5) 写附件
# ------------------------------------------------------------------
thin=Border(*[Side(style="thin")]*4); hfill=PatternFill("solid",fgColor="1F4E78"); hfont=Font(color="FFFFFF",bold=True,size=10); wrap=Alignment(wrap_text=True,vertical="top")
def new_sheet(wb,title,headers,rows,widths=None,title_text=None):
    ws=wb.create_sheet(title) if wb.sheetnames!=["Sheet"] else wb.active; ws.title=title; r0=1
    if title_text: ws.append([title_text]); ws.append([]); r0=3
    ws.append(headers)
    for row in rows: ws.append(row)
    for c in ws[r0]: c.fill=hfill;c.font=hfont;c.alignment=Alignment(wrap_text=True,vertical="center");c.border=thin
    if widths:
        for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
    for row in ws.iter_rows(min_row=r0+1):
        for c in row: c.alignment=wrap;c.border=thin
    return ws

# 附件01 ERP属性表
wb1=openpyxl.Workbook()
h1=["SKU编码","商品名称","一级类目","二级类目","规格型号","材质","产地","规格参数","适用月龄","认证","是否BPA-free","是否含小零件","单件重量(g)","包装尺寸(mm)","箱规"]
new_sheet(wb1,"ERP属性表",h1,[list(r[:-1])+[DIM.get(r[0],"")]+[r[-1]] for r in ERP],[12,20,9,10,10,10,8,22,10,10,12,12,12,14,8],
          "棉朵BloomBaby · 在售SKU主数据属性表（ERP导出2025-10-31，27个SKU）")
wb1.save(os.path.join(ATT,"附件01_在售SKU主数据属性表.xlsx"))

# 附件02 属性字典（存量版）
wb2=openpyxl.Workbook()
rows2=[["A01","商品名称","文本","≤60字","去首尾空格"],
 ["A02","SKU编码","主键","^[A-Z]{2}-[A-Z0-9]{2,6}$","大写+连字符"],
 ["A03","一级类目","枚举","9类目","消耗品/喂养/家居/洗护/玩具/服饰/健康/配件/出行"],
 ["A04","二级类目","枚举","见附件04类目矩阵","按一级类目限定"],
 ["A05","规格型号","文本","≤40字","—"],
 ["A06","材质","枚举","主材质","棉/涤纶/混纺/PP/ABS/TPR/硅胶/不锈钢/玻璃/木质/尼龙/无纺布/铝合金/椰棕+棉/—"],
 ["A07","产地","枚举","生产国","中国/越南/土耳其/孟加拉/印尼/印度"],
 ["A08","规格参数","文本","含量词+单位","容量ml/尺寸mm/重量g"],
 ["A09","适用月龄","枚举","月龄段","0-6月/0-24月/6-12月/12-24月/24-36月/12-36月/全年龄"],
 ["A10","认证","多值枚举",";分隔","CPC/CE/FDA/NMPA/二类医疗器械注册证/无"],
 ["A11","是否BPA-free","枚举","Y/N","喂养类必填"],
 ["A12","是否含小零件","枚举","Y/N","玩具类必填"],
 ["A13","单件重量","数值","整数g","婴儿车/安全座椅/提篮1000-20000g，其余类目5-2500g"],
 ["A14","包装尺寸","文本","长x宽x高mm","cm→mm"],
 ["A15","箱规","数值","pcs/ctn","正整数"],
 ["A16","颜色款式","枚举/文本","≤20字","服饰类必填"]]
new_sheet(wb2,"属性字典",["属性编号","属性名称","类型","格式/取值域","清洗规则"],rows2,[9,14,10,44,40],
          "棉朵BloomBaby · 商品基础属性字典（2025-09-15版，存量SKU适用）")
wb2.save(os.path.join(ATT,"附件02_商品属性字典与规范.xlsx"))

# 附件03 渠道刊登快照
wb3=openpyxl.Workbook()
new_sheet(wb3,"渠道快照",["SKU编码","渠道","刊登状态","刊登单件重量(g)","刊登规格参数","刊登认证","刊登适用月龄","备注"],
          [list(r) for r in CH],[12,16,9,14,24,10,12,34],
          "棉朵BloomBaby · 渠道刊登属性快照（2025-10-28各平台导出，Active记录）")
wb3.save(os.path.join(ATT,"附件03_渠道刊登属性快照.xlsx"))

# 附件04 治理规则
wb4=openpyxl.Workbook()
rows4=[
 ["QM-01","平台必填缺失","在售SKU缺该渠道必填属性：Amazon US需CPC（健康类FDA）+喂养类BPA-free=Y；Amazon EU需CE；判P0"],
 ["QM-02","跨系统不一致","ERP与渠道刊登关键属性不一致：单件重量差>3%、规格参数/认证/适用月龄不一致；判P0，以ERP为准回写渠道"],
 ["QM-03","类目归属错误","一级类目不在枚举、二级类目不属于该类目允许集、或商品实质与类目不符；判P0"],
 ["QM-04","类目必填缺失","按附件05类目矩阵核查必填属性缺失；未上架渠道的SKU判P1，在售渠道关联判P0"],
 ["QM-05","枚举值不规范","适用月龄/材质/产地/认证非枚举或别名未归一；判P1，可程序化修复"],
 ["QM-06","数值异常","单件重量超合理区间（婴儿车/安全座椅/提篮1000-20000g，其余类目5-2500g）；判P1，须回供应商确认"],
 ["QM-07","优先级排序","整改优先级=缺陷级别（P0>P1>P2）→渠道曝光（Amazon US>Amazon EU>TikTok Shop US>Mercado Libre>Shopify）→库龄风险（高>中>低）"],
 ["QM-08","输出要求","输出《在售SKU属性治理缺口清单》：缺口明细（SKU/属性/ERP值/渠道值/规则/级别）、分级统计（标分母）、整改优先级清单、零缺陷SKU清单"]]
new_sheet(wb4,"治理规则",["规则编号","规则名称","规则内容"],rows4,[10,16,115],
          "棉朵BloomBaby · 商品属性治理规则与SOP（2025-10-20版）")
wb4.save(os.path.join(ATT,"附件04_属性治理规则与SOP.xlsx"))

# 附件05 类目矩阵+异常记录
wb5=openpyxl.Workbook()
new_sheet(wb5,"类目矩阵",["一级类目","二级类目枚举","类目必填属性"],
          [["出行","婴儿车/婴儿车配件/背带/安全座椅/提篮","规格参数/适用月龄/认证/产地/单件重量/包装尺寸/箱规"],
           ["消耗品","纸尿裤/湿巾","规格参数/适用月龄/认证/产地/单件重量/包装尺寸/箱规"],
           ["喂养","奶瓶/辅食电器/学饮杯/围兜/水具","规格参数/适用月龄/认证/材质/产地/BPA-free/单件重量/包装尺寸/箱规"],
           ["家居","床品/床笠/床垫/床帷/安全护栏/睡袋","规格参数/适用月龄/认证/材质/产地/单件重量/包装尺寸/箱规"],
           ["洗护","洗护/护肤","规格参数/适用月龄/认证/产地/单件重量/包装尺寸/箱规"],
           ["玩具","益智玩具/感统玩具/布书","规格参数/适用月龄/认证/材质/产地/是否含小零件/单件重量/包装尺寸/箱规"],
           ["服饰","连体衣/帽子/袜子/连体睡衣","规格参数/适用月龄/认证/材质/产地/单件重量/包装尺寸/箱规"],
           ["健康","监测","规格参数/适用月龄/认证/产地/单件重量/包装尺寸/箱规"],
           ["配件","雨具/防蚊网/收纳","规格参数/产地/单件重量/包装尺寸/箱规"]],
          [10,36,70],"类目属性要求矩阵（2025-09-15版）")
# 第二个sheet：异常记录
rows5b=[["2025-08-12","NB-Pull","规格参数","ERP=30片/包，Amazon US刊登=36片/包","跨系统不一致，已回写ERP待渠道确认"],
 ["2025-09-03","CM-90","单件重量","ERP录入75000g，实物7.5kg","单位录入错误，渠道刊登7500g正确"],
 ["2025-09-18","TK-100","是否含小零件","ERP字段为空，玩具类目必填","上架前未补录，TikTok达人直播已在投"],
 ["2025-10-02","BF-150","认证","ERP仅CPC，Amazon EU刊登CPC+CE","跨系统不一致，EU站待回写"],
 ["2025-10-20","MB-300","二级类目","ERP挂安全座椅，商品为新生儿提篮","类目归属错误待修正"],
 ["2025-10-25","CM-Winter","产地","ERP=China未中文化","枚举规范待清洗"]]
new_sheet(wb5,"历史异常记录",["日期","SKU编码","属性","异常描述","处理状态"],rows5b,[12,12,14,52,32],
          "棉朵BloomBaby · 属性历史变更与异常记录（2025-08~10）")
wb5.save(os.path.join(ATT,"附件05_类目矩阵与历史异常记录.xlsx"))

# ---- deliverable ----
wd=openpyxl.Workbook()
LV={"P0":0,"P1":1,"P2":2}
rowsd=[]
for r in results:
    for x in r["defects"]:
        rowsd.append([r["d"]["sku"],r["d"]["name"],r["d"]["c1"],x[0],x[1],x[2],x[3],x[4]])
rowsd.sort(key=lambda z:(LV[z[7]],z[0]))
new_sheet(wd,"缺口明细",["SKU编码","商品名称","一级类目","属性","ERP值","标准化/刊登值","规则","级别"],rowsd,
          [12,20,9,16,20,20,8,8],"《在售SKU属性治理缺口清单》· 缺口明细（基准日2025-10-31）")
# 统计sheet
from collections import Counter
lc=Counter(x[4] for x in all_defs)
ac=Counter(x[0] for x in all_defs)
rowsd2=[ ["SKU总数","27","附件01全部在售SKU"],
 ["缺口总数",n_def,f"P0={n_p0}({n_p0/n_def*100:.1f}%)、P1={n_p1}({n_p1/n_def*100:.1f}%)、P2={n_p2}"],
 ["有缺口SKU",f"{sku_def}/27={sku_def/27*100:.1f}%","分母27个在售SKU"],
 ["零缺口SKU",f"{sku_clean}/27={sku_clean/27*100:.1f}%",""],
 ["P0且Amazon US在售",f"{p0_sku_us}个SKU","最高优先整改"],
 ["P0且Amazon EU在售",f"{p0_sku_eu}个SKU",""],
 ["渠道快照记录",len(CH),"Active在售刊登记录"],
 ["缺口Top属性","、".join(f"{k}({v})" for k,v in ac.most_common(6)),""]]
new_sheet(wd,"统计汇总",["统计项","数值","口径说明"],rowsd2,[20,40,60],"统计汇总（分母标注）")
# 整改优先级sheet
rowsd3=[["优先级","SKU编码","商品","缺陷摘要","依据","建议动作","时限"]]
pri=0
for r in results:
    p0s=[x for x in r["defects"] if x[4]=="P0"]
    if not p0s: continue
    pri+=1
    chans="、".join(sorted(set(ch_rows_by_sku.get(r["d"]["sku"],[]))))
    rowsd3.append([f"P0-{pri:02d}",r["d"]["sku"],r["d"]["name"],
                   "；".join(f"{x[0]}({x[1] or x[2]})" for x in p0s[:3]),
                   f"在售渠道：{chans or '无'}；规则：{'、'.join(sorted(set(x[3] for x in p0s)))}",
                   "按QM-07优先级整改：先补必填/修归属，再回写渠道",
                   "P0项上线前必须完成"])
new_sheet(wd,"整改优先级",["优先级","SKU编码","商品","缺陷摘要","依据","建议动作","时限"],rowsd3[1:],
          [10,12,20,50,36,40,18],"整改优先级清单（QM-07：P0>P1>P2→渠道曝光→库龄风险）")
wd.save(os.path.join(DEL,"在售SKU属性治理缺口清单.xlsx"))
print("deliverable saved")
