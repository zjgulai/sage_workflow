# -*- coding: utf-8 -*-
import openpyxl
SRC_ATT="/Users/pray/project/xpert/answers/7709037430448820009/attachments/"
OUT="outputs/棉朵BloomBaby品牌健康指标评估报告.xlsx"
wb=openpyxl.load_workbook(OUT)
# ---------- 1. 源页转录值 vs 附件原值 ----------
# 附件02原值
att2=openpyxl.load_workbook(SRC_ATT+"附件02_消费者认知调研明细.xlsx")
ws_mian=att2["棉朵认知得分"]; ws_comp=att2["竞品认知得分"]
exp_mian=[[ws_mian.cell(5+i,4+j).value for j in range(3)] for i in range(5)]
exp_a=[[ws_comp.cell(5+i,4+j).value for j in range(3)] for i in range(5)]
exp_b=[[ws_comp.cell(10+i,4+j).value for j in range(3)] for i in range(5)]
s2=wb["源02_认知得分"]
got_mian=[[s2.cell(6+i,3+j).value for j in range(3)] for i in range(5)]
got_a=[[s2.cell(6+i,6+j).value for j in range(3)] for i in range(5)]
got_b=[[s2.cell(6+i,9+j).value for j in range(3)] for i in range(5)]
assert got_mian==exp_mian==[[78,82,80],[58,62,60],[74,78,70],[90,88,86],[70,68,72]]
assert got_a==exp_a and got_b==exp_b
print("[OK] 源02 认知得分转录与附件02完全一致（棉朵/竞A/竞B 各15格）")
# 附件01权重
s1=wb["源01_权重阈值"]
wa=[s1.cell(5+i,5).value for i in range(5)]; tg=[s1.cell(5+i,3).value for i in range(5)]
wseg=[s1.cell(13+j,4).value for j in range(3)]
assert wa==[1.3,1.0,1.0,1.0,1.3] and tg==[92,85,80,88,76] and wseg==[1.2,1.0,0.8]
assert s1["B25"].value=="=SUM(D13:D15)" and s1["D25"].value=="=SUM(E5:E9)" and s1["F25"].value=="=B25*D25"
print("[OK] 源01 权重/目标分/分母公式正确 Σwseg=3.0 Σwa=5.6 分母16.8")
# 附件03
s3=wb["源03_渠道声量"]
t1=[s3.cell(13+i,2).value for i in range(5)]
assert t1==[1240,980,450,210,320]
assert [s3.cell(5+i,3).value for i in range(5)]==[8420,12300,5610,3240,15800]
assert [s3.cell(5+i,4).value for i in range(5)]==[0.61,0.68,0.72,0.74,0.78]
print("[OK] 源03 声量/正向率/T1计数转录与附件03一致；T1合计公式 B18 =", s3["B18"].value)
# 附件04
s4=wb["源04_市场基线"]
assert [s4.cell(5+i,4).value for i in range(3)]==[61.8,74.5,63.2]
assert s4["B14"].value==0.398 and s4["C14"].value==0.431 and s4["B15"].value==61.8 and s4["B16"].value==22
print("[OK] 源04 市场份额/Q3基线/知晓率转录与附件05一致")

# ---------- 2. 用源页静态值按HEALTH独立复算（模拟公式结果） ----------
wa_v=wa; ws_v=wseg; den=sum(ws_v)*sum(wa_v)
def ov(d): return sum(d[i][j]*ws_v[j]*wa_v[i] for i in range(5) for j in range(3))/den
def ai(d,i): return sum(d[i][j]*ws_v[j] for j in range(3))/sum(ws_v)
def si(d,j): return sum(d[i][j]*wa_v[i] for i in range(5))/sum(wa_v)
def rate(x): return "健康" if x>=85 else "良好" if x>=75 else "关注" if x>=65 else "风险"
m=got_mian; A=got_a; B=got_b
exp_overall={"棉朵":round(ov(m),1),"竞A":round(ov(A),1),"竞B":round(ov(B),1)}
print("\n[复算] 品牌综合指数:",exp_overall, "| 期望 74.5/70.1/72.0")
assert exp_overall=={"棉朵":74.5,"竞A":70.1,"竞B":72.0}
print("[复算] 分属性(棉朵):",[round(ai(m,i),1) for i in range(5)])
print("[复算] 分人群(棉朵):",[round(si(m,j),1) for j in range(3)])
assert [round(ai(m,i),1) for i in range(5)]==[79.9,59.9,74.3,88.3,69.9]
assert [round(si(m,j),1) for j in range(3)]==[74.0,75.5,73.9]
# 15格评级统计
cnt={"健康":0,"良好":0,"关注":0,"风险":0}
for i in range(5):
    for j in range(3): cnt[rate(m[i][j])]+=1
print("[复算] 评级统计:",cnt); assert cnt=={"健康":3,"良好":4,"关注":5,"风险":3}
# 位次
rank=sorted([("棉朵",ov(m)),("竞A",ov(A)),("竞B",ov(B))],key=lambda t:-t[1])
print("[复算] 位次:",[(n,round(v,1)) for n,v in rank])
assert [n for n,_ in rank]==["棉朵","竞B","竞A"]

# ---------- 3. 公式引用地址核查 ----------
w1=wb["01_健康指标矩阵"]; w2=wb["02_综合健康指数"]; w3=wb["03_竞品对标位次"]
w4=wb["04_风险诊断证据链"]; w5=wb["05_趋势对比"]
checks=[
 (w1,"H4",f"='{ '源02_认知得分' }'!C6"),(w1,"I4",'=IF(H4>=85,"健康",IF(H4>=75,"良好",IF(H4>=65,"关注","风险")))'),
 (w1,"H18","='源02_认知得分'!E10"),(w1,"G31",'=COUNTIF($I$4:$I$18,F31)'),
 (w2,"B24",'=ROUND(SUMPRODUCT(\'源02_认知得分\'!$C$6:$E$10,$B$16:$D$20)/$G$13,1)'),
 (w2,"B25",'=ROUND(SUMPRODUCT(\'源02_认知得分\'!$F$6:$H$10,$B$16:$D$20)/$G$13,1)'),
 (w2,"B26",'=ROUND(SUMPRODUCT(\'源02_认知得分\'!$I$6:$K$10,$B$16:$D$20)/$G$13,1)'),
 (w2,"C30",'=ROUND(SUMPRODUCT(\'源02_认知得分\'!C6:E6,$B$12:$D$12)/$G$11,1)'),
 (w2,"E34",'=ROUND(SUMPRODUCT(\'源02_认知得分\'!I10:K10,$B$12:$D$12)/$G$11,1)'),
 (w2,"C38",'=ROUND(SUMPRODUCT(\'源02_认知得分\'!C6:C10,$C$5:$C$9)/$G$12,1)'),
 (w2,"E38",'=ROUND(SUMPRODUCT(\'源02_认知得分\'!I6:I10,$C$5:$C$9)/$G$12,1)'),
 (w2,"D40",'=ROUND(SUMPRODUCT(\'源02_认知得分\'!H6:H10,$C$5:$C$9)/$G$12,1)'),
 (w2,"E40",'=ROUND(SUMPRODUCT(\'源02_认知得分\'!K6:K10,$C$5:$C$9)/$G$12,1)'),
 (w2,"B16",'=$C5*B$12'),(w2,"D20",'=$C9*D$12'),
 (w2,"B44",'=ROUND((C30*$C$5+C31*$C$6+C32*$C$7+C33*$C$8+C34*$C$9)/$G$12,1)'),
 (w3,"B5","='02_综合健康指数'!B24"),(w3,"C5","=RANK(B5,$B$5:$B$7,0)"),
 (w3,"F11","=C11-D11"),(w3,"G11",'=IF(F11>0,"领先",IF(F11<0,"落后","持平"))'),
 (w4,"B14","='源02_认知得分'!C7"),(w4,"J14","='源01_权重阈值'!$C$6"),(w4,"K14","=J14-B14"),
 (w4,"D10","='源03_渠道声量'!B18"),
 (w5,"C6","='02_综合健康指数'!B24"),(w5,"D12","=C12-B12"),(w5,"F12","=RANK(C12,$C$12:$C$14,0)"),
]
bad=0
for sh,co,exp in checks:
    got=sh[co].value
    if got!=exp:
        bad+=1; print("  [MISMATCH]",sh.title,co,"\n    got:",got,"\n    exp:",exp)
print("\n公式地址核查 共%d项，不匹配%d项"%(len(checks),bad)); assert bad==0
# 公式中引用的sheet名都存在
import re
names=set(wb.sheetnames)
ref_bad=[]
for sh in wb.worksheets:
    for row in sh.iter_rows():
        for c in row:
            if isinstance(c.value,str) and c.value.startswith("="):
                for nm in re.findall(r"'([^']+)'!",c.value):
                    if nm not in names: ref_bad.append((sh.title,c.coordinate,nm))
print("跨表引用失效数:",len(ref_bad)); assert not ref_bad
print("\n全部校验通过 ✔")
