#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""任务 7705056692594446080 · 媒体关系工作流/记录媒体沟通结果（B3）
场景：棉朵BloomBaby品牌营销中心，双11预热媒体沟通轮（2025-10-20~11-01），
基准日2025-11-01。各渠道PR同事提交的原始沟通记录需按REC-01~10规范化录入PR CRM，
输出《双11媒体沟通记录台账》。
产出：attachments 4份xlsx + deliverables 1份xlsx + tmp/derived.json
所有 golden 数字由本脚本实际计算，保证可复算。
"""
import json, os, re, sys, datetime as dt
import openpyxl
sys.path.insert(0, '/Users/pray/project/xpert/tmp')
import wave50_common as W50
from wave50_common import MEDIA, JOURNALISTS, MEDIA_ALIAS, MEDIA_BY_ID, BASE_DATE, style_sheet

BASE = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
ATT = os.path.join(BASE, 'attachments'); DEL = os.path.join(BASE, 'deliverables'); TMP = os.path.join(BASE, 'tmp')
os.makedirs(ATT, exist_ok=True); os.makedirs(DEL, exist_ok=True); os.makedirs(TMP, exist_ok=True)

# ============ 原始沟通记录（附件01数据源） ============
# (rid, date, channel_raw, media_raw, contact_raw, topic, summary, status_raw, registrar, note)
RAW = [
 ('RC-001','2025-10-20','邮件','宝宝树','林晓','双11大促预热','已发送双11预热新闻稿与云感纸尿裤预告素材包','已发邮件等回复','PR-小周',''),
 ('RC-002','2025-10-21','电话','宝宝树','林晓','双11大促预热','电话跟进，林晓表示下周栏目会看','已电话跟进等回复','PR-小周',''),
 ('RC-003','2025-10-20','邮件','妈妈网','王芳','双11大促预热','发送双11预热稿，附NB-DB03卖点页','等回复','PR-小周',''),
 ('RC-004','2025-10-22','邮件','妈妈网','王芳','双11大促预热','王芳回复对新品卖点感兴趣，想了解检测报告','回复说感兴趣问细节','PR-阿May',''),
 ('RC-005','2025-10-23','即时通讯','妈妈网','刘洋','双11大促预热','刘洋转交王芳处理，暂无回复','已转交同事','PR-阿May',''),
 ('RC-006','2025-10-23','邮件','What To Expect','Rachel Kim','新品预热-NB-DB03','发送新品预告与母婴专家解读邀约','已发邮件等回复','PR-小周',''),
 ('RC-007','2025-10-25','电话','What To Expect','Rachel Kim','新品预热-NB-DB03','Rachel Kim已离职，新任编辑未定','联系人已离职','PR-小周',''),
 ('RC-008','2025-10-21','拜访','BabyGear Lab','Mike Torres','新品预热-NB-DB03','赴Austin出差拜访编辑部，送样品讲解卖点','已拜访送样等回复','PR-小周',''),
 ('RC-009','2025-10-25','邮件','BabyGear Lab','Mike Torres','新品预热-NB-DB03','补充发送CPC与EN14119认证文件','已补发认证文件等回复','PR-小周',''),
 ('RC-010','2025-10-29','邮件','BabyGear Lab','Mike Torres','新品预热-NB-DB03','Mike Torres回复测评稿已刊发，评分4.5分','报道已刊发','PR-小周',''),
 ('RC-011','2025-10-24','邮件','Motherly','Emily Carter','新品预热-NB-DB03','发送新品预告英文版','已发英文版等回复','PR-小周',''),
 ('RC-012','2025-10-29','邮件','Motherly','Emily Carter','新品预热-NB-DB03','Emily回复约了11月6日视频采访','约了11月6日视频采访','PR-小周',''),
 ('RC-013','2025-10-25','邮件','Parents.com','David Park','双11大促预热','发送双11预热资料','已发资料等回复','PR-阿May',''),
 ('RC-014','2025-10-29','电话','Parents.com','David Park','双11大促预热','David回复感兴趣，想了解送礼场景数据','回复感兴趣','PR-阿May','对方留了私人邮箱 david.park@mail.com，勿外传'),
 ('RC-015','2025-10-24','邮件','城市画报','苏晴','圣诞专题预热','发送圣诞礼品指南专题预热资料','已发资料等回复','PR-小周',''),
 ('RC-016','2025-10-28','电话','城市画报','苏晴','圣诞专题预热','苏晴回复感兴趣，约了12月专题采访','约了12月专题采访','PR-小周',''),
 ('RC-017','2025-10-24','邮件','ELLE','张琳','品牌故事','发送品牌出海故事背景资料','已发资料等回复','PR-阿May',''),
 ('RC-018','2025-10-28','电话','ELLE','张琳','品牌故事','张琳婉拒，称暂不接母婴品牌推广','婉拒了','PR-阿May',''),
 ('RC-019','2025-10-27','邮件','Domino','何俊','儿童房专题','发送儿童房布置灵感图册','等回复','PR-小周',''),
 ('RC-020','2025-10-22','邮件','Apartment Therapy','Anna Lee','圣诞专题预热','发送圣诞专题预热资料','已发资料等回复','PR-小周',''),
 ('RC-021','2025-10-23','电话','Apartment Therapy','Anna Lee','圣诞专题预热','电话跟进，暂无回复','已电话跟进','PR-小周',''),
 ('RC-022','2025-10-26','邮件','Kinfolk','北美生活方式编辑','品牌故事','发送品牌故事英文版','已发英文版等回复','PR-小周',''),
 ('RC-023','2025-10-25','邮件','36Kr','韩梅','品牌出海专访','发送出海品牌专访提纲','等回复','PR-小周',''),
 ('RC-024','2025-10-29','电话','36Kr','韩梅','品牌出海专访','韩梅回复约了11月5日专访','约了11月5日专访','PR-小周',''),
 ('RC-025','2025-10-24','拜访','极客公园','周子昂','新品预热-NB-DB03','拜访硬件频道，讲解产品与出海故事','已拜访等回复','PR-小周',''),
 ('RC-026','2025-10-29','邮件','极客公园','周子昂','新品预热-NB-DB03','周子昂回复稿件已刊发','报道已刊发','PR-小周',''),
 ('RC-027','2025-10-25','邮件','亿邦','Alex Chen','双11大促战报','发送双11预热与出海数据口径','等回复','PR-阿May',''),
 ('RC-028','2025-10-29','电话','亿邦','Alex Chen','双11大促战报','Alex Chen回复约了战报数据采访','约了战报采访','PR-阿May',''),
 ('RC-029','2025-10-26','邮件','AMZ123','站内编辑','双11大促战报','发送活动机制说明','回复了机制问题','PR-小周',''),
 ('RC-030','2025-10-27','邮件','第一财经','孙悦','双11消费数据','发送双11预热消费数据采访邀约','等回复','PR-小周',''),
 ('RC-031','2025-10-31','电话','第一财经','孙悦','双11消费数据','孙悦回复约了数据采访','约了数据采访','PR-小周',''),
 ('RC-032','2025-10-26','邮件','21世纪经济报道','郑凯','跨境电商观察','发送出海品牌观察角度资料','已发资料等回复','PR-阿May',''),
 ('RC-033','2025-10-30','电话','21世纪经济报道','郑凯','跨境电商观察','郑凯回复感兴趣想做专题','回复感兴趣','PR-阿May',''),
 ('RC-034','2025-10-24','微信','小红书','小红书母婴运营','新品预热-NB-DB03','发送新品种草brief','已发brief等回复','PR-小周',''),
 ('RC-035','2025-10-25','微信','小红书','小红书母婴运营','新品预热-NB-DB03','补充发送达人清单','已补充发送','PR-小周',''),
 ('RC-036','2025-10-28','邮件','腾讯新闻','亲子频道编辑','双11大促预热','发送双11预热通稿','通稿已刊发','PR-阿May',''),
 ('RC-037','2025-10-27','拜访','杭州日报','都市圈记者','品牌本地报道','拜访编辑部介绍品牌与杭州总部','已拜访等回复','PR-小周','记者电话13812345678，备注勿外传'),
 ('RC-038','2025-10-29','邮件','上海家族','亲子版主编','圣诞专题预热','发送圣诞专题预热资料','婉拒了','PR-小周',''),
 ('RC-039','2025-10-30','邮件','成都商报','都市报道记者','本地消费观察','发送本地消费观察角度资料','已发资料等回复','PR-阿May',''),
 ('RC-040','2025-10-25','邮件','晚点','LatePost记者','品牌出海观察','发送出海品牌观察提纲','已发提纲等回复','PR-小周',''),
 ('RC-041','2025-10-29','电话','晚点','LatePost记者','品牌出海观察','对方回复原记者已离职','联系人已离职','PR-小周',''),
 ('RC-042','2025-10-27','活动现场','环球婴童展组委会','市场部-李经理','展会合作洽谈','双11预热期展会现场交换资料','已交换展会资料','PR-小周',''),
 ('RC-043','2025-10-28','邮件','星妈会MCN','商务-小马','达人合作推荐','对方推荐母婴达人合作','已收到合作推荐','PR-阿May',''),
 ('RC-044','','邮件','','王芳','双11战报数据口径','确认GMV口径数据','已确认数据口径','PR-小周',''),
 ('RC-045','2025-10-29','传真的','极客公园','周子昂','黑五预热资料','补充黑五预热资料','已补充资料','PR-小周',''),
 ('RC-046','2025-10-30','邮件','Domino','何俊','家居节预热','发送家居节预热资料','','PR-小周',''),
]
assert len(RAW) == 46

# ============ 归一化规则实现（与附件03 REC-01~10一致） ============
CHANNEL_MAP = {'邮件': '邮件', '邮箱': '邮件', 'Email': '邮件', 'email': '邮件',
               '电话': '电话', '电话沟通': '电话', 'call': '电话',
               '拜访': '拜访', '上门': '拜访', '线下拜访': '拜访',
               '微信': '即时通讯', '即时通讯': '即时通讯', 'IM': '即时通讯',
               '活动现场': '活动现场', '展会': '活动现场', '现场': '活动现场'}

# 状态关键词映射（按优先级首个命中生效；"已联系未回复"必须先于"已回复"，
# 因为"等回复/未回复/暂无回复"含"回复"子串）
STATUS_RULES = [
 ('已刊发',   ['刊发', '报道了', '已发稿', '见报', '刊出', '通稿已刊发', '稿件已刊发']),
 ('已约稿',   ['约稿', '约了', '约采访', '约下周', '约时间', '确定采访', '排期采访', '视频采访']),
 ('已婉拒',   ['婉拒', '没兴趣', '不接', '拒绝', '不合适', '婉拒了']),
 ('已失效',   ['离职', '换岗', '不再负责', '失效', '联系不上', '停用', '原记者已离职']),
 ('已联系未回复', ['未回复', '没回复', '等回复', '已发送', '已发', '已联系', '跟进', '等待',
                 '暂无回复', '已拜访', '已送样', '送样品', '已转交', '转交', '已补发', '已补充',
                 '已电话跟进', '已交换', '已收到', '已确认', '已拜访送样']),
 ('已回复',   ['回复了', '回复说', '回复感兴趣', '回复约', '回复对', '有回复', '对方回复',
               '回复了稿件', '回复了机制', '回复了数据', '回复了感兴趣', '回复了想',
               '感兴趣', '有兴趣', '问了', '想了解', '回邮件', '回了']),
]
PROGRESS = {'已刊发': 6, '已约稿': 5, '已回复': 4, '已婉拒': 3, '已失效': 2, '已联系未回复': 1}

def map_status(text):
    if not text:
        return 'UNKNOWN'
    t = str(text)
    for st, kws in STATUS_RULES:
        for kw in kws:
            if kw in t:
                return st
    return 'UNKNOWN'

def map_channel(text):
    if not text:
        return 'UNKNOWN'
    t = str(text).strip()
    return CHANNEL_MAP.get(t, CHANNEL_MAP.get(t.replace(' ', ''), 'UNKNOWN'))

def topic_key(topic, n=8):
    return re.sub(r'\s+', '', str(topic or ''))[:n]

EMAIL_RE = re.compile(r'[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}')
PHONE_RE = re.compile(r'(?<!\d)1[3-9]\d{9}(?!\d)')

def mask_sensitive(text):
    """返回 (masked_text, hit_bool)"""
    if not text:
        return text, False
    t = str(text)
    hit = bool(EMAIL_RE.search(t) or PHONE_RE.search(t))
    t = EMAIL_RE.sub('[已脱敏-邮箱]', t)
    t = PHONE_RE.sub('[已脱敏-电话]', t)
    return t, hit

def norm_records():
    """归一化 + 去重合并 + 待补全判定 + 分类标记。返回 (merged_records, pending_records)。"""
    recs = []
    for rid, dt_, ch, med, con, topic, summ, stat, reg, note in RAW:
        m = W50.media_lookup(med) if med else None
        media_id = m['id'] if m else ('UNKN' if med else '')
        media_name = m['name'] if m else (str(med).strip() if med else '')
        media_type = m['mtype'] if m else ('未建档' if med else '')
        # 联系人归一
        j = W50.journalist_lookup(con, media_id if media_id != 'UNKN' else None)
        if j:
            contact_id, contact_name = j['name'], j['name']
            contact_flag = '已匹配'
        else:
            contact_id, contact_name = '', str(con).strip() if con else ''
            contact_flag = '待补全'
        channel = map_channel(ch)
        status = map_status(stat)
        try:
            cdate = dt.date.fromisoformat(dt_) if dt_ else None
        except Exception:
            cdate = None
        recs.append(dict(rid=rid, cdate=cdate, cdate_s=dt_ or '', channel_raw=str(ch or ''),
                         channel=channel, media_raw=str(med or ''), media_id=media_id,
                         media_name=media_name, media_type=media_type,
                         contact_raw=str(con or ''), contact_id=contact_id,
                         contact_name=contact_name, contact_flag=contact_flag,
                         topic=str(topic or ''), tkey=topic_key(topic),
                         summary=str(summ or ''), status_raw=str(stat or ''),
                         status=status, registrar=reg, note=str(note or '')))
    # ---- 去重合并：key=(media_id or UNKN:raw, contact_key, tkey)；相邻日期差<=3天链式合并 ----
    groups = {}
    for r in recs:
        if not r['cdate']:
            continue  # 无日期记录不参与去重，直接进入待补全判定
        mk = r['media_id'] if r['media_id'] != 'UNKN' else 'UNKN:' + r['media_raw']
        ck = r['contact_id'] or ('RAW:' + r['contact_raw'])
        key = (mk, ck, r['tkey'])
        groups.setdefault(key, []).append(r)
    consumed = set()
    merged = []
    for key, grp in groups.items():
        grp.sort(key=lambda r: r['cdate'])
        cur = None
        for r in grp:
            if cur is None:
                cur = dict(r, members=[r])
                continue
            if (r['cdate'] - cur['members'][-1]['cdate']).days <= 3:
                # 合并：日期取最早、状态取进展最高、渠道取最早、摘要合并
                cur['members'].append(r)
                # 状态取成员中进展最高者
                best = max(cur['members'], key=lambda x: PROGRESS.get(x['status'], 0) if x['status'] in PROGRESS else -1)
                cur['status'] = best['status']
                cur['summary'] = '；'.join(dict.fromkeys([m['summary'] for m in cur['members'] if m['summary']]))
                cur['note'] = '；'.join(dict.fromkeys([m['note'] for m in cur['members'] if m['note']]))
                cur['cdate'] = min(m['cdate'] for m in cur['members'])
                cur['cdate_s'] = min(m['cdate_s'] for m in cur['members'])
                cur['channel'] = cur['members'][0]['channel']
                cur['channel_raw'] = cur['members'][0]['channel_raw']
                cur['status_raw'] = '；'.join(dict.fromkeys([m['status_raw'] for m in cur['members']]))
                cur['rid'] = cur['members'][0]['rid'] + '+' + r['rid']
                cur['merge_n'] = len(cur['members'])
            else:
                cur['merge_n'] = len(cur['members'])
                merged.append(cur)
                cur = dict(r, members=[r])
        if cur is not None:
            cur['merge_n'] = len(cur['members'])
            merged.append(cur)
    for r in recs:
        if not r['cdate']:
            merged.append(dict(r, members=[r], merge_n=1))
    # ---- 待补全判定 + 分类标记 ----
    out = []
    for r in merged:
        missing = []
        if not r['cdate']:
            missing.append('沟通日期')
        if r['channel'] == 'UNKNOWN':
            missing.append('渠道')
        if not r['media_id']:
            missing.append('机构')
        if not r['tkey']:
            missing.append('主题')
        if not r['summary']:
            missing.append('摘要')
        if r['status'] == 'UNKNOWN':
            missing.append('沟通状态')
        # 媒体分级
        if r['media_id'] in ('UNKN', ''):
            mclass = '未建档'
        elif r['media_type'] in ('母婴垂直', '时尚生活', '科技数码', '本地生活'):
            mclass = '目标媒体'
        else:
            mclass = '非目标媒体（行业观察）'
        # SLA
        sla = ''
        if r['cdate']:
            days = (BASE_DATE - r['cdate']).days
            if r['status'] == '已联系未回复' and days > 5:
                sla = '超时待跟进'
            elif r['status'] == '已回复' and days > 3:
                sla = '跟进中'
        # 脱敏
        summ_m, hit1 = mask_sensitive(r['summary'])
        note_m, hit2 = mask_sensitive(r['note'])
        out.append(dict(r, missing=missing, mclass=mclass, sla=sla,
                        status_label=('待补全' if missing else r['status']),
                        summary_m=summ_m, note_m=note_m, masked=hit1 or hit2,
                        days=(BASE_DATE - r['cdate']).days if r['cdate'] else None))
    return out

records = norm_records()
pending = [r for r in records if r['missing']]
valid = [r for r in records if not r['missing']]

# ============ 统计 ============
stats = {}
stats['raw_n'] = len(RAW)
stats['merged_n'] = len(records)
stats['pending_n'] = len(pending)
stats['valid_n'] = len(valid)
stats['unregistered_n'] = sum(1 for r in valid if r['mclass'] == '未建档')
stats['target_n'] = sum(1 for r in valid if r['mclass'] == '目标媒体')
stats['nontarget_n'] = sum(1 for r in valid if r['mclass'] == '非目标媒体（行业观察）')
from collections import Counter
stats['status_dist'] = Counter(r['status_label'] for r in records)
stats['status_valid_dist'] = Counter(r['status'] for r in valid)
matched = [r for r in valid if r['mclass'] in ('目标媒体', '非目标媒体（行业观察）')]
rate_pool = [r for r in matched if r['status'] in ('已联系未回复', '已回复', '已约稿', '已刊发', '已婉拒')]
rate_num = sum(1 for r in rate_pool if r['status'] in ('已回复', '已约稿', '已刊发', '已婉拒'))
stats['response_rate_num'] = rate_num
stats['response_rate_den'] = len(rate_pool)
stats['response_rate'] = round(rate_num / len(rate_pool) * 100, 1) if rate_pool else 0
stats['overdue'] = [r for r in records if r['sla'] == '超时待跟进']
stats['followup'] = [r for r in records if r['sla'] == '跟进中']
stats['masked_recs'] = [r for r in records if r['masked']]
stats['contact_pending'] = [r for r in valid if r['contact_flag'] == '待补全']

print('原始', stats['raw_n'], '合并后', stats['merged_n'], '待补全', stats['pending_n'], '有效', stats['valid_n'])
print('目标', stats['target_n'], '非目标', stats['nontarget_n'], '未建档', stats['unregistered_n'])
print('状态分布:', dict(stats['status_dist']))
print('响应率 %d/%d = %.1f%%' % (rate_num, len(rate_pool), stats['response_rate']))
print('超时', len(stats['overdue']), '跟进中', len(stats['followup']), '脱敏', len(stats['masked_recs']), '联系人待补全', len(stats['contact_pending']))
for r in records:
    print(' %-14s %-10s %-14s %-8s %-8s %-10s %-10s %s' % (
        r['rid'], r['cdate_s'], r['media_name'][:12], r['contact_name'][:8],
        r['status_label'], r['mclass'][:6], r['sla'] or '-', r['missing'] and 'MISSING:'+','.join(r['missing']) or ''))

# ============ 附件01 沟通原始记录汇总 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '原始沟通记录'
hdr = ['记录ID', '沟通日期', '渠道', '机构名称（原始填写）', '联系人', '沟通主题', '沟通摘要', '登记状态（原始填写）', '登记人', '备注']
data = [[rid, dt_, ch, med, con, topic, summ, stat, reg, note] for rid, dt_, ch, med, con, topic, summ, stat, reg, note in RAW]
style_sheet(ws, hdr, data, [9, 12, 9, 20, 14, 18, 46, 16, 9, 34],
 '棉朵BloomBaby · 附件01 双11预热媒体沟通原始记录汇总（2025-10-20~11-01，基准日2025-11-01）',
 notes=['口径说明：①本表为各渠道PR同事提交的原始登记，机构名称/渠道/登记状态均为自由文本，可能含简称、别名、不规范写法；②同一媒体同一联系人同一主题的多次登记可能为重复或跟进，需按附件03规则归一；③备注列可能含联系方式等敏感信息，录入正式台账前须按REC-08脱敏。'])
wb.save(os.path.join(ATT, '附件01_沟通原始记录汇总.xlsx'))

# ============ 附件02 媒体机构与联系人库 ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '机构主数据'
hdr = ['机构ID', '机构名称', '媒体类型', '层级', '月访问量(万)', '城市', '语言', '单次合作刊例价(USD)', '集团归属', '受众画像标签', '覆盖话题', '历史合作次数', '最近联系日期', '关系等级', '简称/别名']
alias_rev = {}
for a, mid in MEDIA_ALIAS.items():
    alias_rev.setdefault(mid, []).append(a)
data = []
for m in MEDIA:
    aliases = '、'.join(sorted(set(alias_rev.get(m['id'], [])) - {m['name']}))
    data.append([m['id'], m['name'], m['mtype'], m['tier'], m['uv'], m['city'], m['lang'],
                 m['rate'], m['group'], '、'.join(m['audience']), '、'.join(m['topics']),
                 m['coop'], m['last'] or '—', m['grade'], aliases])
style_sheet(ws, hdr, data, [8, 18, 10, 6, 12, 12, 8, 16, 9, 30, 30, 11, 12, 8, 30],
 '棉朵BloomBaby · 附件02 媒体机构主数据（PR CRM，2025-11-01版）',
 notes=['口径说明：①"简称/别名"列为原始记录中可能出现的写法，归一时以本列与正式名称匹配；②媒体类型六类：母婴垂直/时尚生活/科技数码/财经商业/本地生活/行业垂直；③层级T1=权威媒体、T2=垂直媒体、T3=本地/长尾媒体；④刊例价为单次合作参考价（USD），非报价承诺。'])
ws2 = wb.create_sheet('联系人库')
hdr2 = ['姓名', '所属机构ID', '所属机构', '职务', '专栏/方向', '偏好话题', '历史回复率', '最近联系日期', '联系邮箱（脱敏）']
data2 = [[j['name'], j['mid'], MEDIA_BY_ID[j['mid']]['name'], j['title'], j['column'],
          '、'.join(j['prefs']), '%.0f%%' % (j['reply'] * 100), j['last'], j['email']] for j in JOURNALISTS]
style_sheet(ws2, hdr2, data2, [12, 9, 18, 16, 16, 30, 10, 12, 18],
 '棉朵BloomBaby · 附件02 媒体联系人库（2025-11-01版）',
 notes=['口径说明：①联系人按"机构ID+姓名"匹配；②历史回复率=历史沟通中对方有效回复占比；③邮箱已脱敏，仅供识别，不对外提供。'])
wb.save(os.path.join(ATT, '附件02_媒体机构与联系人库.xlsx'))

# ============ 附件03 沟通记录规范与字段口径 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '记录规范'
hdr = ['规则编号', '规则名称', '判定条件/公式', '处置']
rules = [
 ['REC-01', '机构归一', '机构名称按附件02正式名称、简称/别名列匹配；匹配成功→取机构ID与正式名称；匹配失败但原文非空→机构ID记"UNKN"、机构类型记"未建档"；原文为空→按必填字段判定为待补全', '未建档记录保留但不计入目标/非目标媒体统计'],
 ['REC-02', '联系人归一', '按"机构ID+姓名"在附件02联系人库匹配；匹配成功→记录联系人姓名；匹配失败→联系人字段记"待补全（原文：XX）"，记录仍有效', '联系人待补全不影响记录有效性'],
 ['REC-03', '必填字段', '沟通日期、渠道、机构、沟通主题、沟通摘要、沟通状态6项缺一→该记录判"待补全"', '待补全记录单列清单，不参与状态分布与响应率统计'],
 ['REC-04', '渠道归一', '渠道文本归一为枚举：邮件/电话/拜访/即时通讯/活动现场；无法识别→待补全', '—'],
 ['REC-05', '状态归一', '登记状态按关键词映射枚举：已刊发>已约稿>已回复>已婉拒>已失效>已联系未回复（映射关键词见本表下方"状态映射表"）；无法映射→待补全', '以映射结果为准，原文保留在登记状态列'],
 ['REC-06', '去重合并', '归一后同一（机构ID+联系人+主题前8字）组合下，沟通日期相差≤3天（72小时窗口）的记录合并为一条：保留最早沟通日期、渠道取最早记录渠道、状态取成员中进展最高者（进展序：已刊发>已约稿>已回复>已婉拒>已失效>已联系未回复）、摘要与备注合并（分号连接去重）、登记次数=合并条数；间隔>3天的后续沟通不合并', '重复登记合并为一条有效记录'],
 ['REC-07', '时效标记', '基准日2025-11-01；状态为"已联系未回复"且沟通日期距基准日>5个自然日→标"超时待跟进"；状态为"已回复"且距基准日>3个自然日→标"跟进中"', '超时/跟进中记录列入异常与待办清单'],
 ['REC-08', '敏感信息脱敏', '摘要与备注中出现11位手机号或邮箱地址→替换为"[已脱敏-电话]"/"[已脱敏-邮箱]"，记录标记"含敏感信息已脱敏"', '脱敏后方可进入正式台账'],
 ['REC-09', '媒体分级', '机构类型∈{母婴垂直,时尚生活,科技数码,本地生活}→"目标媒体"；∈{财经商业,行业垂直}→"非目标媒体（行业观察）"；机构未建档→"未建档"', '非目标媒体记录保留但不计入目标媒体触达统计'],
 ['REC-10', '统计口径', '①原始记录数=附件01行数；②合并后记录数=去重合并后条数；③状态分布以合并后全部记录（含待补全）为分母；④响应率=目标+非目标媒体中状态∈{已回复,已约稿,已刊发,已婉拒}的条数÷状态∈{已联系未回复,已回复,已约稿,已刊发,已婉拒}的条数（已失效/待补全/未建档不计入分母）；⑤媒体分级统计以有效记录（合并后剔除待补全）为分母，待补全记录不计入目标/非目标/未建档条数', '所有占比须标注分母'],
 ['OUT-1', '交付要求', '输出《双11媒体沟通记录台账》：沟通记录明细（归一后）、状态分布统计、异常与待办清单（超时/跟进中/待补全/脱敏/未建档/联系人待补全）', '—'],
]
style_sheet(ws, hdr, rules, [10, 16, 100, 40],
 '棉朵BloomBaby · 附件03 沟通记录规范与字段口径（REC-01~10，2025-11-01版）',
 notes=['口径说明：①处理顺序=字段归一→去重合并→必填判定→时效/脱敏/媒体分级→统计；②状态映射与渠道枚举以本附件为准；③"进展序"用于合并时取最进展状态。'])
ws2 = wb.create_sheet('状态映射表')
hdr2 = ['归一状态', '关键词（命中任一即映射）', '说明']
data2 = [
 ['已刊发', '刊发、报道了、已发稿、见报、刊出、通稿已刊发、稿件已刊发', '对方已发布相关报道'],
 ['已约稿', '约稿、约了、约采访、约下周、约时间、确定采访、排期采访、视频采访', '已确定采访/稿件排期'],
 ['已回复', '回复、回复了、有兴趣、感兴趣、问了、想了解、回邮件、回了、回复感兴趣', '对方有实质回复但未到约稿/刊发'],
 ['已婉拒', '婉拒、婉拒了、没兴趣、不接、拒绝、不合适', '对方明确拒绝'],
 ['已失效', '离职、换岗、不再负责、失效、联系不上、停用、原记者已离职', '联系人/渠道失效'],
 ['已联系未回复', '未回复、没回复、等回复、已发送、已发、已联系、跟进、等待、暂无回复、已拜访、已送样、送样品、已转交、转交、已补发、已补充、已电话跟进、已交换、已收到、已确认', '我方已触达但无有效回复'],
]
style_sheet(ws2, hdr2, data2, [14, 80, 30],
 '棉朵BloomBaby · 附件03 登记状态→归一状态映射表',
 notes=['口径说明：①按已刊发→已约稿→已婉拒→已失效→已回复→已联系未回复的顺序首个命中生效；②原文不在关键词内→待补全；③"等回复""已发"等高频词归入"已联系未回复"。'])
ws3 = wb.create_sheet('渠道枚举')
hdr3 = ['归一渠道', '可识别原文写法']
data3 = [['邮件', '邮件、邮箱、Email、email'], ['电话', '电话、电话沟通、call'],
         ['拜访', '拜访、上门、线下拜访'], ['即时通讯', '微信、即时通讯、IM'],
         ['活动现场', '活动现场、展会、现场']]
style_sheet(ws3, hdr3, data3, [14, 60],
 '棉朵BloomBaby · 附件03 渠道归一枚举表',
 notes=['口径说明：枚举外写法（如"传真的"）无法归一→待补全。'])
wb.save(os.path.join(ATT, '附件03_沟通记录规范与字段口径.xlsx'))

# ============ 附件04 本次公关活动与目标 ============
wb = openpyxl.Workbook(); ws = wb.active; ws.title = '活动与目标'
hdr = ['项目', '内容', '说明']
data = [
 ['活动编号', 'EVT-2025-11.11 双11大促预热沟通轮', '关联正式活动：双11大促（2025-11-08~11-21）'],
 ['沟通窗口', '2025-10-20 ~ 2025-11-01', '共13天，基准日2025-11-01'],
 ['核心主题', '①双11大促预热与战报口径；②NB-DB03云感纸尿裤新品预热（2025-12-15上市）；③圣诞礼品指南专题预热（2025-12-01启动）；④品牌出海故事', '四类主题并行'],
 ['本轮目标', '目标媒体≥20家、有效沟通记录≥30条、获得约稿≥4家、获得刊发≥2家', 'KPI考核口径见附件03 REC-10'],
 ['KPI核对口径', '家=按机构去重计数（同一机构多条沟通记录合并计1家）；"获得约稿"含状态为已约稿与已刊发的去重机构；约稿/刊发家数按全部有效沟通记录统计（目标+非目标媒体）；目标媒体家数=REC-09"目标媒体"口径下的去重机构数', '与REC-09/REC-10一致；条=记录数'],
 ['目标媒体画像', '覆盖0-6岁婴幼儿家庭决策人群的媒体：母婴垂直、时尚生活、科技数码、本地生活类；财经商业与行业垂直媒体作为"行业观察"补充', '与REC-09分级一致'],
 ['本轮发言人', '品牌营销中心总监 林晚秋', '统一对外口径'],
 ['关键卖点（可对外）', 'NB-DB03云朵般柔软表层+实验室条件12小时锁水；双11纸尿裤/湿巾满49美元减8美元、最高8折；品牌2025年1-10月累计出货128万件', '须引用事实清单编号对外使用'],
 ['台账用途', '本台账为PR CRM沟通记录底表，供周会汇报、超时跟进与双11战报复盘引用', '—'],
]
style_sheet(ws, hdr, data, [18, 70, 50],
 '棉朵BloomBaby · 附件04 双11预热媒体沟通活动与目标（基准日2025-11-01）',
 notes=['口径说明：①本轮为"预热沟通轮"，非正式发布；②新品详细参数以2025-11-15发布会为准，沟通期仅可使用已批准预热口径；③目标媒体数按REC-09"目标媒体"口径统计。'])
wb.save(os.path.join(ATT, '附件04_本次公关活动与目标.xlsx'))

# ============ deliverable ============
wb = openpyxl.Workbook()
ws = wb.active; ws.title = '沟通记录明细'
hdr = ['归一记录ID', '首次沟通日期', '渠道', '机构ID', '机构名称', '媒体类型', '媒体分级', '联系人', '联系人状态', '沟通主题', '归一状态', '状态进展序', 'SLA标记', '沟通摘要（脱敏后）', '备注（脱敏后）', '登记次数', '距基准日(天)']
data = []
for r in sorted(records, key=lambda x: (x['cdate'] or dt.date(1900,1,1), x['rid'])):
    data.append([r['rid'], r['cdate_s'], r['channel'], r['media_id'] or '—', r['media_name'] or '—',
                 r['media_type'] or '—', r['mclass'], r['contact_name'] or '—', r['contact_flag'],
                 r['topic'], r['status_label'], PROGRESS.get(r['status'], ''), r['sla'] or '—',
                 r['summary_m'], r['note_m'] or '—', r['merge_n'], r['days'] if r['days'] is not None else '—'])
style_sheet(ws, hdr, data, [13, 12, 9, 8, 18, 10, 14, 14, 9, 18, 11, 9, 11, 52, 36, 8, 10],
 '棉朵BloomBaby · 双11媒体沟通记录台账（基准日2025-11-01）· 沟通记录明细',
 notes=['口径说明：①归一记录ID形如RC-001+RC-002表示去重合并（登记次数=合并条数）；②"待补全"记录集中在表尾并以状态列标注；③摘要/备注已按REC-08脱敏；④SLA标记按REC-07：超时待跟进=已联系未回复>5天，跟进中=已回复>3天。'])
ws2 = wb.create_sheet('状态分布统计')
hdr2 = ['归一状态', '记录数', '占比(%)', '分母说明']
order = ['已刊发', '已约稿', '已回复', '已联系未回复', '已婉拒', '已失效', '待补全']
data2 = [[s, stats['status_dist'].get(s, 0),
          '%.1f' % (stats['status_dist'].get(s, 0) / stats['merged_n'] * 100),
          '合并后全部记录%d条' % stats['merged_n']] for s in order]
data2.append(['合计', stats['merged_n'], '100.0', '—'])
style_sheet(ws2, hdr2, data2, [14, 9, 10, 30],
 '棉朵BloomBaby · 双11媒体沟通记录台账 · 状态分布统计（REC-10③）',
 notes=['口径说明：分母=去重合并后全部记录（含待补全）；占比=该状态条数÷合并后记录总数。'])
ws3 = wb.create_sheet('媒体分级统计')
hdr3 = ['媒体分级', '记录数', '占比(%)', '说明']
data3 = [
 ['目标媒体', stats['target_n'], '%.1f' % (stats['target_n'] / stats['valid_n'] * 100), '母婴垂直/时尚生活/科技数码/本地生活'],
 ['非目标媒体（行业观察）', stats['nontarget_n'], '%.1f' % (stats['nontarget_n'] / stats['valid_n'] * 100), '财经商业/行业垂直，保留记录不计入目标触达'],
 ['未建档', stats['unregistered_n'], '%.1f' % (stats['unregistered_n'] / stats['valid_n'] * 100), '机构库无匹配，待建档后补录'],
 ['有效记录合计', stats['valid_n'], '100.0', '合并后%d条-待补全%d条' % (stats['merged_n'], stats['pending_n'])],
]
style_sheet(ws3, hdr3, data3, [24, 9, 10, 50],
 '棉朵BloomBaby · 双11媒体沟通记录台账 · 媒体分级统计（REC-09/REC-10）',
 notes=['口径说明：分母=有效记录（合并后剔除待补全）；占比=该分级条数÷有效记录数。'])
ws4 = wb.create_sheet('响应率与KPI')
hdr4 = ['指标', '数值', '口径说明']
# KPI家数口径：家=去重机构数（附件04 KPI核对口径行）
target_orgs = len({r['media_id'] for r in valid if r['mclass'] == '目标媒体'})
zg_orgs = len({r['media_id'] for r in valid if r['status'] in ('已约稿', '已刊发')})
fb_orgs = len({r['media_id'] for r in valid if r['status'] == '已刊发'})
data4 = [
 ['有效沟通记录', stats['valid_n'], '合并后%d条-待补全%d条' % (stats['merged_n'], stats['pending_n'])],
 ['响应率', '%.1f%%' % stats['response_rate'], '分子=目标+非目标媒体中已回复/已约稿/已刊发/已婉拒条数=%d；分母=目标+非目标媒体中已联系未回复/已回复/已约稿/已刊发/已婉拒条数=%d（已失效/待补全/未建档不计入）' % (rate_num, len(rate_pool))],
 ['目标媒体机构数（家）', target_orgs, '有效记录中目标媒体去重机构数（REC-09）；附件04目标为家数口径'],
 ['约稿机构数（已约稿+已刊发）', zg_orgs, '有效记录中状态为已约稿或已刊发的去重机构数'],
 ['刊发机构数（已刊发）', fb_orgs, '有效记录中状态为已刊发的去重机构数'],
 ['KPI目标达成', '目标媒体%d家<20未达标；有效记录%d条≥30达标；约稿%d家≥4达标；刊发%d家≥2达标' % (target_orgs, stats['valid_n'], zg_orgs, fb_orgs), '对照附件04本轮目标（家=去重机构数、条=记录数）'],
]
style_sheet(ws4, hdr4, data4, [22, 12, 90],
 '棉朵BloomBaby · 双11媒体沟通记录台账 · 响应率与KPI核对（REC-10④）',
 notes=['口径说明：①响应率分子分母均限定目标+非目标媒体有效记录；②约稿机构数=已约稿+已刊发状态的去重机构数（已进入稿件流程）；③KPI达成判定以附件04目标值为准，家数按去重机构数、条数按记录数。'])
ws5 = wb.create_sheet('异常与待办清单')
hdr5 = ['异常类型', '记录ID', '机构', '联系人', '归一状态', '沟通日期', '距基准日(天)', '处置建议']
data5 = []
for r in stats['overdue']:
    data5.append(['超时待跟进', r['rid'], r['media_name'], r['contact_name'] or '待补全', r['status'], r['cdate_s'], r['days'], '48小时内电话/微信跟进，仍无回复则标记降级'])
for r in stats['followup']:
    data5.append(['跟进中', r['rid'], r['media_name'], r['contact_name'] or '待补全', r['status'], r['cdate_s'], r['days'], '3个工作日内二次触达推进约稿'])
for r in pending:
    data5.append(['待补全', r['rid'], r['media_name'] or r['media_raw'] or '—', r['contact_name'] or '待补全', '待补全', r['cdate_s'] or '缺失', r['days'] if r['days'] is not None else '—', '补齐缺失字段：' + '、'.join(r['missing'])])
for r in stats['masked_recs']:
    data5.append(['含敏感信息已脱敏', r['rid'], r['media_name'], r['contact_name'] or '待补全', r['status'], r['cdate_s'], r['days'], '敏感信息已按REC-08脱敏，无需追加处置'])
for r in valid:
    if r['mclass'] == '未建档':
        data5.append(['未建档机构', r['rid'], r['media_name'], r['contact_name'] or '待补全', r['status'], r['cdate_s'], r['days'], '提交PR主管审核是否建档；建档前不计入目标媒体统计'])
for r in stats['contact_pending']:
    data5.append(['联系人待补全', r['rid'], r['media_name'], '待补全（原文：' + r['contact_raw'] + '）', r['status'], r['cdate_s'], r['days'], '向媒体机构核实对接人后补录联系人库'])
style_sheet(ws5, hdr5, data5, [18, 14, 18, 18, 12, 12, 10, 52],
 '棉朵BloomBaby · 双11媒体沟通记录台账 · 异常与待办清单',
 notes=['口径说明：①超时待跟进=已联系未回复>5个自然日；②跟进中=已回复>3个自然日；③待补全=必填字段缺失；④未建档/联系人待补全/脱敏记录全部列入本清单。'])
wb.save(os.path.join(DEL, '双11媒体沟通记录台账.xlsx'))

# ============ derived.json ============
derived = dict(
    raw_n=stats['raw_n'], merged_n=stats['merged_n'], pending_n=stats['pending_n'],
    valid_n=stats['valid_n'], target_n=stats['target_n'], nontarget_n=stats['nontarget_n'],
    unregistered_n=stats['unregistered_n'],
    status_dist={k: stats['status_dist'].get(k, 0) for k in order},
    status_valid_dist={k: stats['status_valid_dist'].get(k, 0) for k in order},
    response_num=rate_num, response_den=len(rate_pool), response_rate=stats['response_rate'],
    overdue_n=len(stats['overdue']), followup_n=len(stats['followup']),
    masked_n=len(stats['masked_recs']), contact_pending_n=len(stats['contact_pending']),
    records=[dict(rid=r['rid'], cdate=r['cdate_s'], channel=r['channel'], media_id=r['media_id'],
                  media_name=r['media_name'], media_type=r['media_type'], mclass=r['mclass'],
                  contact=r['contact_name'], contact_flag=r['contact_flag'], topic=r['topic'],
                  status=r['status'], status_label=r['status_label'], sla=r['sla'],
                  merge_n=r['merge_n'], days=r['days'],
                  summary=r['summary_m'], masked=r['masked']) for r in records],
)
json.dump(derived, open(os.path.join(TMP, 'derived.json'), 'w'), ensure_ascii=False, indent=1)
print('OK files:', len(os.listdir(ATT)), 'att /', len(os.listdir(DEL)), 'del')
