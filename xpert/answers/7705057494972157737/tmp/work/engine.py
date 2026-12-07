# -*- coding: utf-8 -*-
"""本地化规格单位换算引擎 v2：附件01公制源值 × 附件03规则(U-01~12) → US/EU/MX本地化值"""
import json, re
from decimal import Decimal, ROUND_HALF_UP

def D(x): return Decimal(str(x))
def q1(x): return D(x).quantize(Decimal('0.1'), rounding=ROUND_HALF_UP)
def q2(x): return D(x).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
def q0(x): return D(x).quantize(Decimal('1'), rounding=ROUND_HALF_UP)

KG2LB=D('2.20462'); CM2IN=D('0.393701'); ML2FLOZ=D('29.5735'); G2OZ=D('28.3495'); KG2OZ=D('35.274')
def fnum(v,places): return f'{v:.{places}f}'

def range_ends(core):
    """'0-5'->['0','5']; '-10-60'->['-10','60']; '3.5-20'->['3.5','20']"""
    m=re.match(r'^\s*(-?\d+\.?\d*)\s*[-–~]\s*(-?\d+\.?\d*)\s*$', core)
    assert m, core
    return [m.group(1), m.group(2)]

def conv_value(val, ctype, market):
    us = market=='US'
    if ctype=='unitless': return val,'—','U-10'
    if ctype=='wt_kg':
        kg=D(val.split()[0])
        if us: return f'{fnum(q2(kg*KG2LB),2)} lb（{fnum(q1(kg*KG2OZ),1)} oz）','lb/oz','U-01'
        return f'{fnum(q1(kg),1)} kg','kg','U-01'
    if ctype in ('wt_rng_kg','cap_kg'):
        if us:
            core=re.sub(r'[a-zA-Z°%\(\)\+\u4e00-\u9fff]*$','',val).strip()
            core=re.sub(r'^承重','',core).strip()
            m=re.match(r'^\s*(-?\d+\.?\d*)\s*[-–~]\s*(-?\d+\.?\d*)\s*$', core)
            if m:
                ends=[m.group(1),m.group(2)]
                lbs=[q1(D(e)*KG2LB) for e in ends]
                return '-'.join(fnum(x,1) for x in lbs)+' lb','lb','U-07'
            num=D(core)
            return f'{fnum(q1(num*KG2LB),1)} lb','lb','U-07'
        if ctype=='cap_kg':
            num=re.search(r'\d+\.?\d*',val).group()
            return f'{num} kg','kg','U-07'
        return val,'kg','U-07'
    if ctype in ('dims_cm','dim2_cm','dim_rng_cm'):
        core=val.replace(' cm','').strip()
        if re.match(r'^\s*-?\d+\.?\d*\s*[-–~]\s*-?\d+\.?\d*\s*$',core):
            ends=range_ends(core)
            if us: return '-'.join(fnum(q1(D(e)*CM2IN),1) for e in ends)+' in','in','U-02'
            return '-'.join(ends)+' cm','cm','U-02'
        parts=[p.strip() for p in re.split(r'[×xX]',core)]
        if us: return '×'.join(fnum(q1(D(p)*CM2IN),1) for p in parts)+' in','in','U-02'
        return '×'.join(parts)+' cm','cm','U-02'
    if ctype=='dim_cm':
        num=D(re.search(r'-?\d+\.?\d*',val).group())
        if num<10:
            if us: return f'{fnum(q2(num*CM2IN),2)} in','in','U-03'
            return f'{fnum(q1(num),1)} cm','cm','U-03'
        if us: return f'{fnum(q1(num*CM2IN),1)} in','in','U-02'
        iv=int(num) if num==num.to_integral_value() else fnum(q1(num),1)
        return f'{iv} cm','cm','U-02'
    if ctype in ('vol_ml','vol_l'):
        v=D(val.split()[0]); ml=v*1000 if ctype=='vol_l' else v
        if us: return f'{fnum(q1(ml/ML2FLOZ),1)} fl oz','fl oz','U-04'
        return f'{int(q0(ml))} ml','ml','U-04'
    if ctype=='pow_w': return val,'W','U-05'
    if ctype=='temp_c':
        core=re.sub(r'°?C.*$','',val).strip()
        if re.match(r'^\s*-?\d+\.?\d*\s*[-–~]\s*-?\d+\.?\d*\s*$',core):
            ends=range_ends(core)
        else:
            ends=[core]
        if us:
            fs=[int(q0(D(e)*D('1.8')+32)) for e in ends]
            return '-'.join(str(x) for x in fs)+'°F','°F','U-06'
        return val,'°C','U-06'
    if ctype=='acc_c':
        num=D(re.search(r'\d+\.?\d*',val).group())
        if us: return f'±{fnum(q1(num*D("1.8")),1)}°F','°F','U-09'
        return f'±{fnum(q1(num),1)}°C','°C','U-09'
    if ctype=='net_g':
        g=D(val.split()[0])
        if us: return f'{fnum(q1(g/G2OZ),1)} oz','oz','U-08'
        return f'{int(q0(g))} g','g','U-08'
    raise ValueError(f'unknown ctype {ctype} val {val}')

a01=json.load(open('tmp/work/a01.json'))
master={}
for r in a01: master.setdefault(r['SKU编码'],[]).append((r['规格项'],r['公制源值'],r['换算类型'],r['商品名称']))
a02=json.load(open('tmp/work/a02.json'))
hdr=a02[1]; exp=[dict(zip(hdr,r)) for r in a02[2:] if r[0]]
results=[];errors=[]
for r in exp:
    sku,mkt,item=r['SKU编码'],r['市场'],r['规格项']
    src=[x for x in master[sku] if x[0]==item]; assert len(src)==1,(sku,item)
    _,sval,ctype,_=src[0]; assert sval==r['公制源值'],(sku,item,sval,r['公制源值'])
    lval,lunit,rule=conv_value(sval,ctype,mkt)
    results.append({'SKU编码':sku,'商品名称':r['商品名称'],'市场':mkt,'渠道':r['渠道'],
        '规格项':item,'公制源值':sval,'本地化值':lval,'本地单位':lunit,'规则':rule,
        '导出值':r['本地化值'],'导出单位':r['本地单位']})
    if lval!=r['本地化值']:
        errors.append({'SKU编码':sku,'商品名称':r['商品名称'],'市场':mkt,'规格项':item,
            '公制源值':sval,'导出值':r['本地化值'],'导出单位':r['导出单位'] if '导出单位' in r else r['本地单位'],
            '修正值':lval,'修正单位':lunit,'规则':rule,'换算类型':ctype})
json.dump(results,open('tmp/work/results.json','w'),ensure_ascii=False,indent=1)
json.dump(errors,open('tmp/work/errors.json','w'),ensure_ascii=False,indent=1)
print('cells:',len(results),'errors:',len(errors))
for x in errors: print(x['SKU编码'],x['市场'],x['规格项'],'|',x['公制源值'],'|导出:',x['导出值'],'|修正:',x['修正值'],'|',x['规则'])
