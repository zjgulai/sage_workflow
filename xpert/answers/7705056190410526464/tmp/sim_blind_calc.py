#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""阶段1盲答独立复算：RT-01~RT-10 对 CT-S01~S08 逐条判定。"""
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

# 附件01 数据（USD申报口径）
C = {
 'CT-S01': dict(cp='Amazon Services International, LLC', typ='渠道供货协议(Vendor Central)', mkt='US', amt=2400000, cur='USD',
   excl='否', excl_mo=0, excl_price='—', price='无', pen_us=1, pen_them=1, cap='1倍合同金额',
   ip='涉及', ip_owner='我方所有', brand='限本合同商品', data='CCPA+州法完整', auto='有', notice=60,
   juris='美国特拉华州法院', dispute='诉讼', term='双方对等', term_pay='按实际履约比例', days=60, fx='—'),
 'CT-S02': dict(cp='NorthStar Retail Group LLC', typ='独家区域代理协议', mkt='US', amt=850000, cur='USD',
   excl='是', excl_mo=24, excl_price='无', price='最低售价约束', pen_us=3, pen_them=0.5, cap='3倍合同金额',
   ip='涉及', ip_owner='未约定', brand='含对方自有品牌商品', data='CCPA+州法完整', auto='有', notice=15,
   juris='美国特拉华州法院', dispute='诉讼', term='仅对方', term_pay='剩余合同款项全额', days=90, fx='—'),
 'CT-S03': dict(cp='达人@JessicaMomLife（ViralNest）', typ='达人独家代言协议', mkt='US', amt=120000, cur='USD',
   excl='是', excl_mo=12, excl_price='有（最低GMV保证$180k）', price='无', pen_us=0, pen_them=5, cap='未约定',
   ip='涉及', ip_owner='共有', brand='限本合同商品', data='CCPA+州法完整', auto='无', notice=0,
   juris='上海仲裁委员会仲裁', dispute='仲裁', term='双方对等', term_pay='按实际履约比例', days=30, fx='—'),
 'CT-S04': dict(cp='Mimpieso 墨西哥独家分销', typ='独家分销协议', mkt='MX', amt=480000, cur='MXN',
   excl='是', excl_mo=18, excl_price='有（年度最低采购$300k）', price='无', pen_us=2, pen_them=2, cap='2倍合同金额',
   ip='涉及', ip_owner='我方所有', brand='限本合同商品', data='不适用（无个人数据处理）', auto='有', notice=90,
   juris='墨西哥城当地法院', dispute='诉讼', term='双方对等', term_pay='按实际履约比例', days=75, fx='我方承担'),
 'CT-S05': dict(cp='Kids\' Corner 母婴连锁', typ='区域经销协议', mkt='US', amt=650000, cur='USD',
   excl='否', excl_mo=0, excl_price='—', price='价格保护条款（对手盘最低售价）', pen_us=0, pen_them=0, cap='未约定',
   ip='涉及', ip_owner='共有', brand='含对方自有品牌商品', data='CCPA+州法完整', auto='无', notice=0,
   juris='美国亚利桑那州法院', dispute='诉讼', term='未约定', term_pay='—', days=60, fx='—'),
 'CT-S06': dict(cp='GlowFulfillment 跨境保税仓', typ='仓储物流服务协议', mkt='CN', amt=52000, cur='CNY',
   excl='否', excl_mo=0, excl_price='—', price='无', pen_us=1, pen_them=1, cap='1倍合同金额',
   ip='不涉及', ip_owner='未约定', brand='—', data='不适用（境内仓服务）', auto='有', notice=30,
   juris='杭州市仲裁委员会仲裁', dispute='仲裁', term='双方对等', term_pay='按实际履约比例', days=30, fx='—'),
 'CT-S07': dict(cp='佛山恒瑞婴童制品（OEM）', typ='OEM代工协议', mkt='全球', amt=1150000, cur='USD',
   excl='否', excl_mo=0, excl_price='—', price='原材料联动调价（±8%触发）', pen_us=2, pen_them=0.5, cap='2倍合同金额',
   ip='涉及', ip_owner='我方所有', brand='限本合同商品', data='不适用（无个人数据处理）', auto='无', notice=0,
   juris='佛山市仲裁委员会仲裁', dispute='仲裁', term='双方对等', term_pay='按实际履约比例', days=60, fx='—'),
 'CT-S08': dict(cp='LittleBites Kitchen 联名', typ='知识产权/联名授权协议', mkt='US+EU', amt=90000, cur='USD',
   excl='是', excl_mo=6, excl_price='有（授权费$90k即对价）', price='无', pen_us=0, pen_them=0, cap='未约定',
   ip='涉及', ip_owner='未约定', brand='不限制用途', data='GDPR完整', auto='有', notice=45,
   juris='杭州市西湖区人民法院', dispute='诉讼', term='仅对方', term_pay='—', days=30, fx='—'),
}
ORDER = ['CT-S01','CT-S02','CT-S03','CT-S04','CT-S05','CT-S06','CT-S07','CT-S08']
LV = {'高':3,'中':2,'低':1}
RANK = {v:k for k,v in LV.items()}

def rt01(d):
    if d['excl']=='否': return None
    if d['excl_mo']>12: return '高'
    if d['excl_price']=='无': return '中'
    return '低'
def rt02(d):
    p=d['price']
    if p=='无': return None
    if '最低售价' in p or '价格保护' in p: return '高'
    return '中'  # 涨价须对方书面同意/原材料联动调价格式
def rt03(d):
    a,b=d['pen_us'],d['pen_them']
    if a==0 and b==0: return '中'
    if a>0 and b==0: return '高'
    if a>0 and b>0:
        r=a/b
        if r>=2: return '高'
        if r>1.2: return '中'
        return None
    return None  # 仅对方有或比值≤1.2
def rt04(d):
    c=d['cap']
    if '无限连带' in c or '≥3倍' in c: return '高'
    if c.startswith('3倍'): return '高'   # ≥3倍→高
    if c.startswith('2倍') or c=='未约定': return '中'
    return None
def rt05(d):
    if d['ip']=='不涉及': return None
    subs=[]
    if d['ip_owner'] in ('未约定','对方所有') or d['brand']=='不限制用途': subs.append('高')
    if d['ip_owner'] in ('共有',) or '对方自有品牌' in d['brand']: subs.append('中')
    if not subs: return None
    return max(subs, key=lambda x: LV[x])
def rt06(d):
    if d['data'].startswith('不适用'): return None
    if d['mkt'] in ('EU','UK','US+EU') and d['data']!='GDPR完整': return '高'
    if d['mkt']=='US' and d['data']=='无': return '中'
    return None
def rt07(d):
    if d['auto']=='无': return None
    return '中' if d['notice']<30 else '低'
def rt08(d):
    if d['dispute']=='协商解决': return '低'
    # 管辖地为对方所在地法院/仲裁机构→中；我方所在地或中立仲裁→通过
    j=d['juris']
    if '杭州' in j: return None                      # 我方所在地
    if '上海仲裁委员会' in j or '新加坡' in j or '香港' in j: return None  # 中立仲裁
    return '中'                                      # 对方所在地法院/仲裁机构
RT08_NOTE={'CT-S01':'特拉华州法院=对方(美)所在地→中','CT-S02':'特拉华州法院=对方所在地→中',
 'CT-S03':'上海仲裁委员会=中立仲裁→通过','CT-S04':'墨西哥城当地法院=对方所在地→中',
 'CT-S05':'亚利桑那州法院=对方所在地→中','CT-S06':'杭州仲裁=我方所在地→通过',
 'CT-S07':'佛山仲裁=对方所在地仲裁机构→中','CT-S08':'杭州西湖区法院=我方所在地→通过'}
def rt09(d):
    if d['term']=='双方对等': return None
    if d['term']=='仅对方': return '高'
    if d['term']=='仅我方': return '低'
    if d['term']=='未约定':
        if d['term_pay']=='剩余合同款项全额': return '高'
        return '中'
    return None
def rt10(d):
    hits=[]
    if d['days']>90: hits.append('高')
    elif d['days']>=61: hits.append('中')
    if d['cur']!='USD' and d['fx']=='我方承担': hits.append('中')
    if not hits: return None
    return '高' if '高' in hits else '中'

RULES=[('RT-01','独家排他条款',rt01),('RT-02','价格约束条款',rt02),('RT-03','违约责任对等性',rt03),
       ('RT-04','赔偿责任上限',rt04),('RT-05','知识产权与品牌授权',rt05),('RT-06','数据合规条款',rt06),
       ('RT-07','自动续约与通知期',rt07),('RT-08','管辖与争议解决',rt08),('RT-09','终止条款与退出机制',rt09),
       ('RT-10','付款账期与汇率风险',rt10)]

def main():
    rows_out=[]
    for cid in ORDER:
        d=C[cid]
        for rid,name,fn in RULES:
            lv=fn(d)
            if lv:
                rows_out.append((cid,rid,name,lv))
    return rows_out

rows = main()

if __name__ == '__main__':
    # 打印命中明细
    for cid in ORDER:
        hits=[(rid,lv) for c,rid,n,lv in rows if c==cid]
        top=max((LV[lv] for _,lv in hits), default=0)
        print(cid, 'amount=',C[cid]['amt'], 'hits=',hits, '-> level=',RANK.get(top,'—'))
    print('total hits:',len(rows))
    from collections import Counter
    print('by level:',Counter(lv for _,_,_,lv in rows))
    tot=sum(C[c]['amt'] for c in ORDER)
    print('total amt:',tot)
    by_lv_amt={k:0 for k in ('高','中','低')}
    by_lv_cnt={k:0 for k in ('高','中','低')}
    for cid in ORDER:
        hits=[lv for c,rid,n,lv in rows if c==cid]
        top=RANK[max(LV[x] for x in hits)] if hits else '低'
        by_lv_amt[top]+=C[cid]['amt']; by_lv_cnt[top]+=1
        print(cid,'合同级',top)
    for k in ('高','中','低'):
        print(k, by_lv_cnt[k], by_lv_amt[k], f'{by_lv_amt[k]/tot*100:.2f}%')
    # 规则命中数按规则
    rc=Counter(rid for _,rid,_,_ in rows)
    print('rule hit counts:',dict(sorted(rc.items())))
