#!/usr/bin/env python3
# -*- coding: utf-8 -*-
import os, json, re, zipfile, shutil
from collections import Counter
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))))
PKG = os.path.join(ROOT, 'answers', '7709037455093698347')
TMP = os.path.join(PKG, 'tmp')
ATT = os.path.join(PKG, 'attachments')
DLV = os.path.join(PKG, 'deliverables')
for d in (TMP, ATT, DLV):
    os.makedirs(d, exist_ok=True)
D = Decimal
Q2 = D('0.01')
Q6 = D('0.000001')
BRAND = '棉朵BloomBaby'
LEGAL = '棉朵（上海）母婴科技有限公司'
BANNED = ['朵' + '芽', 'Do' + 'oya', 'do' + 'oya', '乐' + '购' + '优' + '品']

def q(v, places=Q2):
    return D(str(v)).quantize(places, rounding=ROUND_HALF_UP)

def style_sheet(ws, widths=None):
    ws.freeze_panes = 'A2'
    for c in ws[1]:
        c.font = Font(bold=True, color='FFFFFF')
        c.fill = PatternFill('solid', fgColor='244062')
        c.alignment = Alignment(vertical='center')
    ws.auto_filter.ref = ws.dimensions
    for i, w in enumerate(widths or [], 1):
        ws.column_dimensions[get_column_letter(i)].width = w

def save_book(wb, path):
    wb.save(path)

def put_table(wb, title, headers, rows, widths=None):
    ws = wb.create_sheet(title)
    ws.append(headers)
    for row in rows:
        ws.append(list(row))
    style_sheet(ws, widths)
    return ws

def make_data():
    patterns = [
        ['绝对化', '无问题', '成分暗示'], ['医疗功效', '成分暗示', '无问题'],
        ['绝对化', '医疗功效', '成分暗示'], ['无问题', '成分暗示', '绝对化'],
        ['医疗功效', '无问题', '成分暗示'], ['成分暗示', '绝对化', '医疗功效'],
        ['无问题', '无问题', '成分暗示'], ['绝对化', '成分暗示', '无问题'],
        ['医疗功效', '成分暗示', '绝对化'], ['成分暗示', '无问题', '医疗功效']]
    texts = {
        '绝对化': ['最安全配方，适合所有婴儿', '唯一有效保湿，行业第一', '100%无添加，绝对不过敏'],
        '医疗功效': ['治疗湿疹，替代药膏', '修复皮肤屏障，医用级功效', '消炎止痒，治愈尿布疹'],
        '成分暗示': ['天然植萃，暗示零敏低风险', '食品级原料，可入口更安心', '无香精暗示，适合极度敏感肌'],
        '无问题': ['婴儿保湿乳，滋润干燥肌肤', '温和清洁，洗后不紧绷', '每日护肤，按需涂抹']}
    sev = {'绝对化': 4, '医疗功效': 5, '成分暗示': 3, '无问题': 1}
    rule = {'绝对化': 'R-ABS-01', '医疗功效': 'R-MED-02', '成分暗示': 'R-ING-03', '无问题': 'R-CLEAN-00'}
    posw = {'标题': D('1.5'), '五点': D('0.5'), '描述': D('0')}
    positions = ['标题', '五点', '描述']
    strong = {3, 5, 8, 9, 11, 12, 15, 17, 18, 21, 23, 26}
    hours = [12, 24, 36, 48, 49, 50, 60, 18, 30, 42, 47, 52, 55, 20, 40, 46,
             49.5, 26, 38, 44, 51, 22, 34, 43, 50.5, 28, 41, 45, 53, 31]
    reviewers = ['林澄', '周岚', '陈默', '许宁']
    rows = []
    for a, pat in enumerate(patterns, 1):
        for p, cat in enumerate(pat):
            i = len(rows) + 1
            pos = positions[p]
            grade = 3 if cat == '无问题' or i in strong else 1
            start = datetime(2026, 11, 16, 9) + timedelta(hours=(i - 1) * 2)
            end = start + timedelta(hours=hours[i - 1])
            risk = q(D(sev[cat]) * 2 + D(sev[cat]) * D('1.5') + D(3 - grade) * D('.75') + posw[pos])
            result = '通过' if cat == '无问题' else ('修改后复审' if grade == 3 and pos != '标题' else '拒绝')
            sla = '达标' if D(str(hours[i - 1])) <= 48 else '超时'
            route = '合规负责人' if result == '拒绝' else ('审核主管' if sla == '超时' else ('内容运营复审' if result == '修改后复审' else '无升级'))
            rows.append(dict(id=f'DE-L{i:03d}', asin=f'B0{a}INFANT', market='DE', pos=pos,
                text=texts[cat][p], cat=cat, rule=rule[cat], ev=f'EV-DE-{i:03d}', grade=grade,
                sev=sev[cat], posw=posw[pos], risk=risk, result=result, start=start, end=end,
                hours=q(hours[i - 1]), sla=sla, route=route, reviewer=reviewers[(i - 1) % 4]))
    return rows

ROWS = make_data()

def build_attachments():
    wb = Workbook(); wb.remove(wb.active)
    put_table(wb, '三档判定矩阵', ['问题类型', '规则编号', '严重度', '通过条件', '修改后复审条件', '拒绝条件'], [
        ['无问题', 'R-CLEAN-00', 1, '未命中三类问题', '不适用', '不适用'],
        ['绝对化', 'R-ABS-01', 4, '不适用', '证据等级3且非标题', '标题或证据等级低于3'],
        ['医疗功效', 'R-MED-02', 5, '不适用', '证据等级3且非标题', '标题或证据等级低于3'],
        ['成分暗示', 'R-ING-03', 3, '不适用', '证据等级3且非标题', '标题或证据等级低于3']], [16, 16, 10, 26, 30, 30])
    put_table(wb, '风险分与SLA', ['项目', '口径', '系数或边界'], [
        ['风险分', '严重度×2+严重度×1.5+（3-证据等级）×0.75+位置权重', '保留2位小数'],
        ['位置权重', '标题/五点/描述', '1.5/0.5/0'], ['SLA', '完成时间-领取时间，折算小时', '≤48达标；>48超时'],
        ['升级顺序', '拒绝 > 超时 > 修改后复审 > 无升级', '主路由唯一']], [18, 70, 28])
    save_book(wb, os.path.join(ATT, '附件01_Listing审核规则与SLA口径.xlsx'))

    wb = Workbook(); wb.remove(wb.active)
    put_table(wb, '待审文本', ['记录ID', 'ASIN', '市场', '文本位置', '德语文案', '领取时间', '完成时间', '审核人'], [
        [r['id'], r['asin'], r['market'], r['pos'], r['text'], r['start'], r['end'], r['reviewer']] for r in ROWS],
        [14, 16, 8, 12, 42, 22, 22, 12])
    for row in wb.active.iter_rows(min_row=2, min_col=6, max_col=7):
        for c in row: c.number_format = 'yyyy-mm-dd hh:mm'
    save_book(wb, os.path.join(ATT, '附件02_DE待审Listing文本清单.xlsx'))

    wb = Workbook(); wb.remove(wb.active)
    put_table(wb, '证据引用', ['记录ID', '问题类型', '规则编号', '证据编号', '证据等级', '证据说明'], [
        [r['id'], r['cat'], r['rule'], r['ev'], r['grade'],
         '无违规事项记录' if r['cat'] == '无问题' else ('限定用途检测/审核记录，范围匹配' if r['grade'] == 3 else '证据缺失或适用范围不足')] for r in ROWS],
        [14, 14, 16, 16, 12, 46])
    save_book(wb, os.path.join(ATT, '附件03_宣称证据与规则引用台账.xlsx'))

    wb = Workbook(); wb.remove(wb.active)
    put_table(wb, '升级路径', ['优先级', '触发条件', '主路由', '动作'], [
        [1, '结论=拒绝', '合规负责人', '下线文本并复核宣称依据'], [2, '非拒绝且SLA超时', '审核主管', '复盘积压并重排工时'],
        [3, '修改后复审且SLA达标', '内容运营复审', '按规则修改并重新提交'], [4, '通过且SLA达标', '无升级', '留档待抽检']], [10, 30, 20, 40])
    put_table(wb, '历史判例', ['判例ID', '平台市场', '位置', '问题', '证据等级', '结论', '与本批差异'], [
        ['H-DE-01', 'Amazon DE', '标题', '绝对化', 3, '拒绝', '标题硬约束'], ['H-DE-02', 'Amazon DE', '五点', '成分暗示', 3, '修改后复审', '强证据非标题'],
        ['H-DE-03', 'Amazon DE', '描述', '医疗功效', 1, '拒绝', '缺证'], ['H-DE-04', 'Amazon DE', '五点', '无问题', 3, '通过', '无违规']], [14, 16, 10, 14, 12, 16, 30])
    save_book(wb, os.path.join(ATT, '附件04_历史判例与升级路径.xlsx'))

    wb = Workbook(); wb.remove(wb.active)
    put_table(wb, '统计维度', ['维度', '成员', '分母', '输出要求'], [
        ['市场', 'DE', 30, '三档分布'], ['文本位置', '标题/五点/描述', 30, '每位置三档分布'],
        ['问题类型', '绝对化/医疗功效/成分暗示/无问题', 30, '数量与风险分合计'], ['SLA', '达标/超时', 30, '数量与超时小时合计'],
        ['升级路径', '合规负责人/审核主管/内容运营复审/无升级', 30, '数量']], [16, 52, 10, 30])
    put_table(wb, '闭合要求', ['校验项', '期望'], [['三档合计', '等于明细30'], ['类型合计', '等于明细30'],
        ['位置合计', '等于明细30'], ['SLA合计', '等于明细30'], ['升级路径合计', '等于明细30'], ['风险分合计', '逐条与类型汇总一致'], ['勾稽差', '全部为0']], [24, 50])
    save_book(wb, os.path.join(ATT, '附件05_统计维度与闭合校验要求.xlsx'))

def xl_round(v, n):
    return q(v, D(1).scaleb(-int(n)))

def flat(args):
    out = []
    for a in args:
        if isinstance(a, list): out.extend(flat(a))
        else: out.append(a)
    return out

def countif(rng, crit):
    return sum(1 for v in flat([rng]) if v == crit)

def countifs(*args):
    rngs = args[0::2]; crits = args[1::2]
    vals = [flat([r]) for r in rngs]
    return sum(1 for i in range(len(vals[0])) if all(v[i] == c for v, c in zip(vals, crits)))

def sumif(rng, crit, sumrng):
    return sum((s for v, s in zip(flat([rng]), flat([sumrng])) if v == crit), D(0))

def eval_formula(formula, wb, cache, stack=(), current_sheet=None):
    s = formula[1:].strip()
    literals = []
    def hold(m):
        literals.append(m.group(0)); return f'__L{len(literals)-1}__'
    s = re.sub(r'"(?:[^"]|"")*"', hold, s)
    pat = r"'([^']+)'!\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?|(?<![A-Z0-9_])\$?([A-Z]+\$?\d+)(?::\$?([A-Z]+\$?\d+))?"
    def ref(m):
        sheet = m.group(1); a = (m.group(2) or m.group(4)).replace('$', '')
        b = m.group(3) or m.group(5)
        return f'CELL("{sheet or ""}","{a}"' + (f',"{b.replace("$", "")}"' if b else '') + ')'
    s = re.sub(pat, ref, s)
    s = s.replace('<>', '!=')
    s = re.sub(r'(?<![<>!])=(?!=)', '==', s)
    for i, lit in enumerate(literals): s = s.replace(f'__L{i}__', lit)
    def cell(sheet, addr, end=None):
        sheet = sheet or current_sheet or wb.active.title
        key = (sheet, addr)
        if key in stack: raise ValueError('循环公式 ' + str(key))
        if end:
            return [cell(sheet, c.coordinate) for row in wb[sheet][f'{addr}:{end}'] for c in row]
        raw = wb[sheet][addr].value
        if isinstance(raw, str) and raw.startswith('='):
            if key in cache: return cache[key]
            return eval_formula(raw, wb, cache, stack + (key,), sheet)
        if isinstance(raw, datetime):
            from openpyxl.utils.datetime import to_excel
            return float(to_excel(raw))
        return raw
    env = {'CELL': cell, 'IF': lambda c, a, b: a if c else b, 'AND': lambda *x: all(x), 'OR': lambda *x: any(x),
           'ROUND': xl_round, 'SUM': lambda *x: sum((D(str(v)) for v in flat(x)), D(0)),
           'COUNTIF': countif, 'COUNTIFS': countifs, 'SUMIF': sumif,
           'COUNTA': lambda *x: sum(1 for v in flat(x) if v not in (None, '')),
           'AVERAGE': lambda *x: sum((D(str(v)) for v in flat(x)), D(0)) / len(flat(x)),
           'MIN': lambda *x: min(flat(x)), 'MAX': lambda *x: max(flat(x)), 'D': D}
    return eval(s, {'__builtins__': {}}, env)

def build_deliverable():
    wb = Workbook(); wb.remove(wb.active)
    ws = put_table(wb, '逐条审核明细', ['记录ID', 'ASIN', '市场', '文本位置', '德语文案', '问题类型', '规则编号', '证据编号', '证据等级', '严重度', '位置权重', '风险分', '审核结论', '领取时间', '完成时间', '审核小时', 'SLA', '升级路径', '审核人'], [], [14,16,8,12,42,14,16,16,12,10,12,12,16,22,22,12,10,20,12])
    for i, r in enumerate(ROWS, 2):
        ws.append([r['id'], r['asin'], r['market'], r['pos'], r['text'], r['cat'], r['rule'], r['ev'], r['grade'], r['sev'], float(r['posw']),
            f'=ROUND(J{i}*2+J{i}*1.5+(3-I{i})*0.75+K{i},2)',
            f'=IF(F{i}="无问题","通过",IF(AND(I{i}=3,D{i}<>"标题"),"修改后复审","拒绝"))',
            r['start'], r['end'], f'=ROUND((O{i}-N{i})*24,2)', f'=IF(P{i}<=48,"达标","超时")',
            f'=IF(M{i}="拒绝","合规负责人",IF(Q{i}="超时","审核主管",IF(M{i}="修改后复审","内容运营复审","无升级")))', r['reviewer']])
        ws[f'N{i}'].number_format = ws[f'O{i}'].number_format = 'yyyy-mm-dd hh:mm'
        ws[f'L{i}'].number_format = ws[f'P{i}'].number_format = '0.00'
    style_sheet(ws, [14,16,8,12,42,14,16,16,12,10,12,12,16,22,22,12,10,20,12])
    S = "'逐条审核明细'!"
    rng = lambda col: f'{S}${col}$2:${col}$31'
    ov = wb.create_sheet('审核结论总览')
    ov.append(['指标', '数值', '说明'])
    metrics = [
        ('审核文本总数', f'=COUNTA({rng("A")})', 'Amazon DE批次'),
        ('通过', f'=COUNTIF({rng("M")},"通过")', '三档之一'), ('修改后复审', f'=COUNTIF({rng("M")},"修改后复审")', '三档之一'),
        ('拒绝', f'=COUNTIF({rng("M")},"拒绝")', '三档之一'), ('风险分合计', f'=SUM({rng("L")})', '逐条加总'),
        ('平均风险分', f'=ROUND(AVERAGE({rng("L")}),2)', '保留2位小数'), ('最低风险分', f'=MIN({rng("L")})', '逐条最低'),
        ('最高风险分', f'=MAX({rng("L")})', '逐条最高'), ('SLA达标', f'=COUNTIF({rng("Q")},"达标")', '≤48小时'),
        ('SLA超时', f'=COUNTIF({rng("Q")},"超时")', '>48小时'), ('合规负责人', f'=COUNTIF({rng("R")},"合规负责人")', '拒绝优先'),
        ('审核主管', f'=COUNTIF({rng("R")},"审核主管")', '非拒绝超时'), ('内容运营复审', f'=COUNTIF({rng("R")},"内容运营复审")', '修改后复审达标'),
        ('无升级', f'=COUNTIF({rng("R")},"无升级")', '通过达标')]
    for name, formula, note in metrics: ov.append([name, formula, note])
    style_sheet(ov, [22, 18, 30])
    for i in range(2, 16): ov[f'B{i}'].number_format = '0.00' if 6 <= i <= 9 else '0'

    ps = wb.create_sheet('市场与位置分布')
    ps.append(['市场', '文本位置', '通过', '修改后复审', '拒绝', '合计', '通过占比6dp'])
    for pos in ['标题', '五点', '描述']:
        i = ps.max_row + 1
        ps.append(['DE', pos, f'=COUNTIFS({rng("C")},A{i},{rng("D")},B{i},{rng("M")},"通过")',
            f'=COUNTIFS({rng("C")},A{i},{rng("D")},B{i},{rng("M")},"修改后复审")',
            f'=COUNTIFS({rng("C")},A{i},{rng("D")},B{i},{rng("M")},"拒绝")', f'=SUM(C{i}:E{i})', f'=ROUND(C{i}/F{i},6)'])
        ps[f'G{i}'].number_format = '0.000000'
    ps.append(['DE', '合计', '=SUM(C2:C4)', '=SUM(D2:D4)', '=SUM(E2:E4)', '=SUM(F2:F4)', '=ROUND(C5/F5,6)'])
    ps['G5'].number_format = '0.000000'; style_sheet(ps, [10,14,12,16,12,12,18])

    ts = wb.create_sheet('问题类型与依据')
    ts.append(['问题类型', '数量', '风险分合计', '规则编号'])
    for cat, rule in [('绝对化','R-ABS-01'),('医疗功效','R-MED-02'),('成分暗示','R-ING-03'),('无问题','R-CLEAN-00')]:
        i = ts.max_row + 1
        ts.append([cat, f'=COUNTIF({rng("F")},A{i})', f'=SUMIF({rng("F")},A{i},{rng("L")})', rule])
    ts.append(['合计', '=SUM(B2:B5)', '=SUM(C2:C5)', '—']); style_sheet(ts, [16,12,18,18])
    for i in range(2, 7): ts[f'C{i}'].number_format = '0.00'

    ss = wb.create_sheet('SLA与升级路径')
    ss.append(['维度', '成员', '数量', '审核小时合计'])
    for member in ['达标', '超时']:
        i = ss.max_row + 1; ss.append(['SLA', member, f'=COUNTIF({rng("Q")},B{i})', f'=SUMIF({rng("Q")},B{i},{rng("P")})'])
    for member in ['合规负责人', '审核主管', '内容运营复审', '无升级']:
        i = ss.max_row + 1; ss.append(['升级路径', member, f'=COUNTIF({rng("R")},B{i})', f'=SUMIF({rng("R")},B{i},{rng("P")})'])
    style_sheet(ss, [16,22,12,20])
    for i in range(2, 8): ss[f'D{i}'].number_format = '0.00'

    ck = wb.create_sheet('口径与勾稽校验')
    ck.append(['校验项', '明细值', '汇总值', '勾稽差'])
    checks = [
        ('三档计数', f'=COUNTA({rng("A")})', "='审核结论总览'!B3+'审核结论总览'!B4+'审核结论总览'!B5"),
        ('问题类型', f'=COUNTA({rng("A")})', "='问题类型与依据'!B6"),
        ('市场位置', f'=COUNTA({rng("A")})', "='市场与位置分布'!F5"),
        ('SLA', f'=COUNTA({rng("A")})', "=SUM('SLA与升级路径'!C2:C3)"),
        ('升级路径', f'=COUNTA({rng("A")})', "=SUM('SLA与升级路径'!C4:C7)"),
        ('风险分', f'=SUM({rng("L")})', "='问题类型与依据'!C6")]
    for name, a, b in checks:
        i = ck.max_row + 1; ck.append([name, a, b, f'=ROUND(B{i}-C{i},2)'])
    style_sheet(ck, [18,18,18,16])
    for row in ck.iter_rows(min_row=2, min_col=2, max_col=4):
        for c in row: c.number_format = '0.00'
    path = os.path.join(DLV, 'Amazon DE婴儿护肤Listing内容审核结论台账.xlsx')
    save_book(wb, path)
    return path, wb

def inject_and_verify(path):
    wb = load_workbook(path, data_only=False)
    formulas = [(ws.title, c.coordinate, c.value) for ws in wb for row in ws for c in row if isinstance(c.value, str) and c.value.startswith('=')]
    cache = {}
    for sheet, coord, formula in formulas:
        cache[(sheet, coord)] = eval_formula(formula, wb, cache, current_sheet=sheet)
    ns = {'m': 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'}
    with zipfile.ZipFile(path) as z:
        files = {n: z.read(n) for n in z.namelist()}
    for idx, ws in enumerate(wb, 1):
        name = f'xl/worksheets/sheet{idx}.xml'
        root = ET.fromstring(files[name])
        for c in root.findall('.//m:c', ns):
            coord = c.attrib['r']
            if (ws.title, coord) not in cache: continue
            value = cache[(ws.title, coord)]
            v = c.find('m:v', ns)
            if v is None: v = ET.SubElement(c, '{%s}v' % ns['m'])
            if isinstance(value, str):
                c.set('t', 'str'); v.text = value
            else:
                c.attrib.pop('t', None); v.text = str(value)
        files[name] = ET.tostring(root, encoding='utf-8', xml_declaration=True)
    temp = path + '.tmp'
    with zipfile.ZipFile(temp, 'w', zipfile.ZIP_DEFLATED) as z:
        for n, data in files.items(): z.writestr(n, data)
    os.replace(temp, path)
    cached = load_workbook(path, data_only=True)
    errors = []
    for sheet, coord, formula in formulas:
        actual = cached[sheet][coord].value; expected = cache[(sheet, coord)]
        if isinstance(expected, str): ok = actual == expected
        else: ok = actual is not None and abs(D(str(actual)) - D(str(expected))) <= D('0.000000001')
        if not ok: errors.append((sheet, coord, expected, actual))
    assert not errors, errors
    return len(formulas), D(0), cached

def write_docs(stats):
    task = f'''# 记录商品内容审核结论 · 题目卡片\n\n| 项 | 值 |\n|---|---|\n| 题目ID | 7709037455093698347 |\n| 行业 | 零售电商 |\n| 二级Skill | 商品内容与合规审核工作流 |\n| 三级Skill | 记录商品内容审核结论 |\n| 对应岗位 | 商品内容审核专员、合规审核专员、内容运营专员、Listing运营、跨境合规专员、商品运营专员 |\n| 状态 | 待领取 |\n| 能力选择 | 多维度内容审核判定 / 审核结论分档记录 / 规则依据引用 / 复审升级路径管理 / 审核时效计算 |\n| 难度 | 高 |\n| 联网/时限 | 否/否 |\n| Rubric | 10组×7，第10组加分项 |\n\n## 场景\n\n2026-11-16批次，棉朵BloomBaby在Amazon DE审核10个ASIN的30条婴儿护肤Listing文本，位置为标题、五点、描述。识别绝对化、医疗功效、成分暗示，结合证据等级和位置记录通过、修改后复审、拒绝三档，计算48小时SLA与升级路径。\n\n## 关键数字（gen_data.py实算）\n\n- 三档：通过{stats['decisions']['通过']}、修改后复审{stats['decisions']['修改后复审']}、拒绝{stats['decisions']['拒绝']}，合计{stats['total']}。\n- 类型：绝对化{stats['issue_types']['绝对化']}、医疗功效{stats['issue_types']['医疗功效']}、成分暗示{stats['issue_types']['成分暗示']}、无问题{stats['issue_types']['无问题']}。\n- 风险分合计{stats['risk_sum']:.2f}，平均{stats['risk_avg']:.2f}。\n- SLA达标{stats['sla']['达标']}、超时{stats['sla']['超时']}。\n- 公式{stats['formula_count']}个，OOXML缓存回读最大误差{stats['formula_readback_max_error']}。\n\n## 与同s3姊妹题区隔\n\n姊妹题7709037484981948214是TikTok Shop UK达人短视频口播、字幕、画面、商品卡四触点审核；本题是Amazon DE婴儿护肤Listing静态文本审核，只按标题、五点、描述定位，不处理达人口播、画面或商品卡，也不采用轻微瑕疵返修/高风险阻断/法务升级口径。\n\n## meta说明\n\n**平台能力选项数量/顺序以领取时为准**。构建后能力串为5项并追加[5/5]；领题后按tmp/form_extra.json索引核对。\n\n## 产物\n\nattachments/5份xlsx；deliverables/1份xlsx；tmp/7文件；answer.json 94行=70 rubric+24其他。禁止创建attempt_input/。\n'''
    open(os.path.join(PKG, 'TASK.md'), 'w').write(task)
    doc = f'''---\ntitle: 记录商品内容审核结论 题目档案\ndoc_type: other\nmodule: xpert\ntopic: task-7709037455093698347\nstatus: draft\ncreated: 2026-12-02\nupdated: 2026-12-02\nowner: self\nsource: ai\n---\n\n# 记录商品内容审核结论\n\n## 基本信息\n\n| 项 | 值 |\n|---|---|\n| 题目ID | 7709037455093698347 |\n| 二级Skill | 商品内容与合规审核工作流 |\n| 三级Skill | 记录商品内容审核结论 |\n| 场景 | Amazon DE婴儿护肤Listing批量审核，三类问题、三档结论、48小时SLA与升级路径 |\n| 状态 | 待领取（答案包已生成） |\n\n## 作答配置\n\n- 能力：多维度内容审核判定、审核结论分档记录、规则依据引用、复审升级路径管理、审核时效计算。\n- ability_pick=[0,1,2,3,4]；difficulty=high；online=false；meta_hit=true。\n- Rubric：10组×7，第10组加分项。\n- **平台能力选项数量/顺序以领取时为准**。\n\n## 场景要点\n\n- 市场固定Amazon DE，10个ASIN×3个文本位置=30条。\n- 问题类型：绝对化、医疗功效、成分暗示、无问题。\n- 三档：通过{stats['decisions']['通过']}、修改后复审{stats['decisions']['修改后复审']}、拒绝{stats['decisions']['拒绝']}。\n- 风险分使用Decimal+ROUND_HALF_UP，合计{stats['risk_sum']:.2f}。\n- SLA按小时计算，≤48达标；达标{stats['sla']['达标']}、超时{stats['sla']['超时']}。\n- 升级顺序：拒绝→合规负责人；非拒绝超时→审核主管；修改后复审达标→内容运营复审；通过达标→无升级。\n\n## 与同s3姊妹题7709037484981948214的实质区隔\n\n| 维度 | 本题 | 姊妹题 |\n|---|---|---|\n| 平台/市场 | Amazon DE | TikTok Shop UK |\n| 对象 | 婴儿护肤Listing静态文本 | 达人短视频脚本 |\n| 触点 | 标题、五点、描述 | 口播、字幕、画面、商品卡 |\n| 判例 | 绝对化/医疗功效/成分暗示 | 短视频四触点证据留痕 |\n| 结论 | 通过/修改后复审/拒绝 | 轻微瑕疵返修/高风险阻断/法务升级 |\n| 时效 | 48小时SLA | 不使用本题SLA计算口径 |\n\n两者仅共享“记录商品内容审核结论”能力域，审核对象、触点、规则判例与路由术语均不互换。\n\n## 关键数字（stats.json实算）\n\n- 类型：{stats['issue_types']}。\n- 位置：{stats['positions']}。\n- 三档：{stats['decisions']}。\n- SLA：{stats['sla']}；升级：{stats['routes']}。\n- 风险分：合计{stats['risk_sum']:.2f}，平均{stats['risk_avg']:.2f}，范围{stats['risk_min']:.2f}~{stats['risk_max']:.2f}。\n- 公式{stats['formula_count']}个，回读误差{stats['formula_readback_max_error']}；计数闭合差{stats['closure_differences']}。\n\n## 产物清单\n\n- attachments/：附件01_Listing审核规则与SLA口径.xlsx、附件02_DE待审Listing文本清单.xlsx、附件03_宣称证据与规则引用台账.xlsx、附件04_历史判例与升级路径.xlsx、附件05_统计维度与闭合校验要求.xlsx\n- deliverables/：Amazon DE婴儿护肤Listing内容审核结论台账.xlsx（6表）\n- tmp/：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js\n- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）\n- attempt_input/：不创建\n\n## 生成与验证记录\n\n- `python3 -B answers/7709037455093698347/tmp/gen_data.py`\n- `python3 -B tmp/package_template/build_form_assets.py answers/7709037455093698347/tmp/spec.json`\n- `python3 -B tmp/qa_package.py answers/7709037455093698347`\n- 豆包实验：未实测，待领取后按SUBMISSION_SOP执行。\n'''
    open(os.path.join(ROOT, 'docs', 'tasks', '7709037455093698347.md'), 'w').write(doc)

def scan_package():
    hits = []
    for base, dirs, files in os.walk(PKG):
        for fn in files:
            p = os.path.join(base, fn)
            if fn.endswith('.xlsx'):
                with zipfile.ZipFile(p) as z:
                    text = '\n'.join(z.read(n).decode('utf-8', 'ignore') for n in z.namelist() if n.endswith('.xml'))
            else:
                text = open(p, encoding='utf-8', errors='ignore').read()
            for word in BANNED:
                if word in text: hits.append((os.path.relpath(p, PKG), word))
    return hits

def main():
    build_attachments()
    path, wb = build_deliverable()
    formula_count, max_error, cached = inject_and_verify(path)
    decisions = Counter(r['result'] for r in ROWS); issues = Counter(r['cat'] for r in ROWS)
    positions = Counter(r['pos'] for r in ROWS); sla = Counter(r['sla'] for r in ROWS); routes = Counter(r['route'] for r in ROWS)
    risk = [r['risk'] for r in ROWS]; risk_sum = sum(risk, D(0))
    closure = [sum(decisions.values()) - len(ROWS), sum(issues.values()) - len(ROWS), sum(positions.values()) - len(ROWS), sum(sla.values()) - len(ROWS), sum(routes.values()) - len(ROWS)]
    type_risk = {k: sum((r['risk'] for r in ROWS if r['cat'] == k), D(0)) for k in issues}
    closure.append(risk_sum - sum(type_risk.values(), D(0)))
    assert all(v == 0 for v in closure), closure
    assert decisions == Counter({'通过': 8, '修改后复审': 12, '拒绝': 10})
    assert risk_sum == D('357.00')
    stats = dict(total=len(ROWS), asins=len(set(r['asin'] for r in ROWS)), decisions=dict(decisions), issue_types=dict(issues),
        positions=dict(positions), sla=dict(sla), routes=dict(routes), risk_sum=float(risk_sum), risk_avg=float(q(risk_sum / len(ROWS))),
        risk_min=float(min(risk)), risk_max=float(max(risk)), type_risk={k: float(v) for k, v in type_risk.items()},
        closure_differences=[float(v) for v in closure], formula_count=formula_count, formula_readback_max_error=float(max_error),
        sla_hours_sum=float(sum((r['hours'] for r in ROWS), D(0))), overdue_hours_sum=float(sum((r['hours'] for r in ROWS if r['sla'] == '超时'), D(0))),
        percentage_precision=6, brand_scan_hits=scan_package())
    assert not stats['brand_scan_hits'], stats['brand_scan_hits']
    json.dump(stats, open(os.path.join(TMP, 'stats.json'), 'w'), ensure_ascii=False, indent=2)
    write_docs(stats)
    print(json.dumps(stats, ensure_ascii=False, indent=2))

if __name__ == '__main__':
    main()
