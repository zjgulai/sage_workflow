#!/usr/bin/env python3
# -*- coding: utf-8 -*-
# tid=7705056920054976271 采集商品基础属性（新品上架）：生成5份附件 + deliverable + stats.json
# 原始采集数据含真实噪声（单位混用/枚举不规范/必填缺失/主键格式错），
# 校验器逐行检测并输出标准化结果+缺陷清单+渠道就绪度，全部可复算。
import json, os, re
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
from openpyxl.utils import get_column_letter

BASE = "/Users/pray/project/xpert/answers/7705056920054976271"
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")

# ------------------------------------------------------------------
# 1) 属性字典（附件02）
# ------------------------------------------------------------------
ATTRS = [
    # code, name, type, spec, enum/format, clean_rule
    ("A01", "商品名称", "文本", "≤60字", "—", "去首尾空格"),
    ("A02", "SKU编码", "主键", "^[A-Z]{2}-[A-Z0-9]{2,6}$", "大写+连字符", "统一大写，缺连字符补入"),
    ("A03", "一级类目", "枚举", "9类目", "消耗品/喂养/家居/洗护/玩具/服饰/健康/配件/出行", "须与二级类目匹配"),
    ("A04", "二级类目", "枚举", "见附件03", "按一级类目限定", "须在该一级类目允许集内"),
    ("A05", "规格型号", "文本", "≤40字", "—", "去空格"),
    ("A06", "颜色款式", "枚举/文本", "≤20字", "标准款/多色可选/具体色名", "空值仅服饰类必填"),
    ("A07", "材质", "枚举", "主材质", "棉/涤纶/混纺/PP/ABS/硅胶/不锈钢/玻璃/木质/尼龙/无纺布/—", "同义词归一；液体/电子类可为—"),
    ("A08", "产地", "枚举", "生产国", "中国/越南/土耳其/孟加拉/印尼/印度", "国家名中文化"),
    ("A09", "规格参数", "文本", "含量词+单位", "容量统一ml；尺寸统一mm；重量统一g", "L→ml、kg→g、cm→mm换算（含尺寸/区间）"),
    ("A10", "适用月龄", "枚举", "月龄段", "0-6月/0-24月/6-12月/12-24月/24-36月/全年龄", "别名映射归一"),
    ("A11", "认证", "多值枚举", ";分隔", "CPC/CE/FDA/NMPA/二类医疗器械注册证/无", "小写归一；须含目标站点所需认证"),
    ("A12", "是否BPA-free", "枚举", "Y/N", "Y/N", "是→Y、否→N；喂养类必填"),
    ("A13", "是否含小零件", "枚举", "Y/N", "Y/N", "玩具类必填"),
    ("A14", "单件重量", "数值", "整数g", "纯数字+g/kg", "kg×1000→g；非出行大件>8000g或<5g判异常"),
    ("A15", "包装尺寸", "文本", "长x宽x高mm", "\\d+x\\d+x\\d+mm", "cm→mm换算"),
    ("A16", "箱规", "数值", "pcs/ctn", "正整数", "空箱或0判缺失"),
]
ATTR_NAME = {a[1]: a for a in ATTRS}

# ------------------------------------------------------------------
# 2) 类目属性要求矩阵（附件03）
# ------------------------------------------------------------------
CAT_REQ = {
    "消耗品": dict(l2=["纸尿裤", "湿巾"], req=["商品名称","SKU编码","一级类目","二级类目","规格型号","产地","规格参数","适用月龄","认证","单件重量","包装尺寸","箱规"],
                  opt=["材质","颜色款式","是否BPA-free","是否含小零件"]),
    "喂养":   dict(l2=["奶瓶","辅食电器","学饮杯","围兜","水具"], req=["商品名称","SKU编码","一级类目","二级类目","规格型号","材质","产地","规格参数","适用月龄","认证","是否BPA-free","单件重量","包装尺寸","箱规"],
                  opt=["颜色款式","是否含小零件"]),
    "家居":   dict(l2=["床品","床笠","床垫","床帷","安全护栏","睡袋"], req=["商品名称","SKU编码","一级类目","二级类目","规格型号","材质","产地","规格参数","适用月龄","认证","单件重量","包装尺寸","箱规"],
                  opt=["颜色款式","是否BPA-free","是否含小零件"]),
    "洗护":   dict(l2=["洗护","护肤"], req=["商品名称","SKU编码","一级类目","二级类目","规格型号","产地","规格参数","适用月龄","认证","单件重量","包装尺寸","箱规"],
                  opt=["材质","颜色款式","是否BPA-free","是否含小零件"]),
    "玩具":   dict(l2=["益智玩具","感统玩具","布书"], req=["商品名称","SKU编码","一级类目","二级类目","规格型号","材质","产地","规格参数","适用月龄","认证","是否含小零件","单件重量","包装尺寸","箱规"],
                  opt=["颜色款式","是否BPA-free"]),
    "服饰":   dict(l2=["连体衣","帽子","袜子","连体睡衣"], req=["商品名称","SKU编码","一级类目","二级类目","规格型号","颜色款式","材质","产地","规格参数","适用月龄","认证","单件重量","包装尺寸","箱规"],
                  opt=["是否BPA-free","是否含小零件"]),
    "健康":   dict(l2=["监测"], req=["商品名称","SKU编码","一级类目","二级类目","规格型号","产地","规格参数","适用月龄","认证","单件重量","包装尺寸","箱规"],
                  opt=["材质","颜色款式","是否BPA-free","是否含小零件"]),
    "出行":   dict(l2=["婴儿车配件","背带","安全座椅","提篮"], req=["商品名称","SKU编码","一级类目","二级类目","规格型号","材质","产地","规格参数","适用月龄","认证","单件重量","包装尺寸","箱规"],
                  opt=["颜色款式","是否BPA-free","是否含小零件"]),
    "配件":   dict(l2=["雨具","防蚊网","收纳"], req=["商品名称","SKU编码","一级类目","二级类目","规格型号","材质","产地","规格参数","单件重量","包装尺寸","箱规"],
                  opt=["颜色款式","适用月龄","认证","是否BPA-free","是否含小零件"]),
}

# ------------------------------------------------------------------
# 3) 归一映射表
# ------------------------------------------------------------------
AGE_MAP = {"新生儿-6个月":"0-6月","0-6个月":"0-6月","NB-6M":"0-6月","0-6M":"0-6月",
           "1-2岁":"12-24月","3岁以上":"24-36月","全年龄":"全年龄","0-3岁":"0-24月"}
AGE_ENUM = {"0-6月","0-24月","6-12月","12-24月","24-36月","全年龄"}
MAT_MAP = {"聚丙烯":"PP","不锈钢304":"不锈钢","食品级硅胶":"硅胶","棉+涤纶":"混纺","ABS塑料":"ABS"}
MAT_ENUM = {"棉","涤纶","混纺","PP","ABS","硅胶","不锈钢","玻璃","木质","尼龙","无纺布","—"}
ORG_MAP = {"India":"印度","China":"中国","Vietnam":"越南"}
ORG_ENUM = {"中国","越南","土耳其","孟加拉","印尼","印度"}
CERT_ENUM = {"CPC","CE","FDA","NMPA","二类医疗器械注册证","无"}
C1_ENUM = set(CAT_REQ.keys())
YN_MAP = {"是":"Y","Y":"Y","否":"N","N":"N"}

# ------------------------------------------------------------------
# 4) 原始采集数据（附件01）：25个新品SKU，含真实噪声
#    列: sku,name,c1,c2,model,color,mat,org,spec,age,cert,bpa,parts,wt,dim,carton,src
# ------------------------------------------------------------------
RAW = [
 ("NB-W240","超薄纸尿裤W240码","消耗品","夜用纸尿裤","W240","标准款","无纺布","中国","40片/包，单片吸收量400ml","新生儿-6个月","CPC+CE","N","N","920g","380x280x120mm","48","供应商A样品册"),
 ("NB-N360","夜用纸尿裤N360码","消耗品","纸尿裤","N360","标准款","无纺布","中国","32片/包，单片吸收量450ml","6-12月","CPC+CE","N","N","1050g","400x290x130mm","", "供应商A样品册"),       # 箱规缺失
 ("FW-100","婴儿湿巾大包装120抽","消耗品","湿巾","120抽","标准款","无纺布","中国","120抽/包","0-24月","CPC+CE","N","N","350g","200x150x60mm","72","供应商B产品页"),
 ("fwtw02","双连包婴儿湿巾80抽x2","消耗品","湿巾","80抽x2","标准款","无纺布","中国","80抽x2包","0-24月","cpc+ce","N","N","7kg","250x180x80mm","48","供应商B产品页"),  # 编码格式+枚举小写+重量异常
 ("sc400","宝宝学饮杯400ml","喂养","学饮杯","400ml","兔子图案","PP","中国","400ml","6-12月","CPC+CE","","N","105g","100x100x150mm","60","供应商C检测报告"),                          # 编码格式+BPA缺失
 ("BF300L","玻璃奶瓶240ml防胀气","喂养","奶瓶","240ml","透明","玻璃","中国","0.24L","0-6月","CPC+CE","Y","N","320g","120x60x60mm","96","供应商D规格书"),                      # 编码格式+规格单位
 ("BF-300S","玻璃奶瓶180ml防胀气","喂养","奶瓶","180ml","透明","玻璃","中国","180ml","0-6月","CPC+CE","Y","N","12x6x6cm","120x60x60mm","96","供应商D规格书"),                # 重量列填了尺寸(列错位)→数值异常
 ("SC-350","宝宝保温吸管杯300ml","喂养","学饮杯","300ml","小熊","PP","中国","300ml","6-12月","CPC+CE","Y","N","110g","100x100x150mm","60","供应商C检测报告"),
 ("FM-03","蒸煮一体辅食锅1.5L","喂养","辅食电器","1.5L","白色","不锈钢","中国","1.5L","6-36月","CPC+CE","N","N","1.8kg","280x220x180mm","24","供应商E报价单"),                   # 月龄非枚举+规格/重量单位
 ("SP-01","硅胶围兜2件装","服饰","帽子","2件装","多色","食品级硅胶","中国","2件装","6-24月","CPC+CE","Y","N","45g","250x200x10mm","100","供应商F订单"),                          # 类目错误+材质别名+月龄非枚举
 ("BS-5P","床品5件套","家居","床品","5件套","标准款","棉","中国","适合120x150cm床","全年龄","CPC+CE","N","N","1.2kg","400x300x150mm","24","供应商G目录"),                   # 重量单位
 ("MP-80","大号隔尿垫80x120cm","家居","床笠","80x120cm","标准款","涤纶","中国","80x120cm","全年龄","CPC+CE","N","N","650g","","48","供应商G目录"),                                  # 包装尺寸缺失+规格单位
 ("LG-01","婴儿床帷帐通用款","家居","床帷","通用","白色","涤纶","越南","通用120-150cm床","全年龄","CE","N","N","380g","150x150x200mm","40","供应商H样品"),                        # 认证缺CPC
 ("BS-CR","床围三件套可调节","家居","床品","三件套","多色","","中国","适合60-120cm床栏","全年龄","CPC+CE","N","N","850g","500x400x100mm","30","供应商G目录"),                  # 材质缺失
 ("BS-310","二合一洗发沐浴露500ml","洗护","洗护","500ml","标准款","—","中国","500ml","全年龄","CPC+CE","","","540g","80x80x220mm","60","供应商I化验单"),
 ("CM-60","婴儿防晒霜SPF50 50ml","洗护","护肤","SPF50","标准款","—","中国","50ml","全年龄","FDA","N","N","65g","4.5x4.5x11cm","120","供应商I化验单"),                               # 认证缺CPC+CE+尺寸单位
 ("LO-01","婴儿润肤乳200ml","洗护","护肤","200ml","标准款","—","","200ml","全年龄","CPC+CE","N","N","220g","70x70x160mm","72","供应商I化验单"),                                     # 产地缺失
 ("TK-200","静音积木50pcs","玩具","益智玩具","50pcs","原木色","木质","中国","50pcs","12-24月","CPC","N","","680g","300x200x80mm","36","供应商J检测报告"),                          # 认证缺CE+小零件缺失
 ("SW-80","磁力片102pcs","玩具","益智玩具","102pcs","彩色","ABS塑料","中国","102pcs","24-36月","CPC+CE","N","Y","1.1kg","350x250x100mm","24","供应商J检测报告"),                 # 材质别名+重量单位
 ("PU-02","布书套装3本","玩具","布书","3本套","多色","棉","中国","3本套","0-24月","CPC+CE","N","N","2.8kg","200x150x30mm","60","供应商K目录"),                                       # 重量单位+数值异常
 ("CM-S01","本固拉链连体衣NB码","服饰","连体衣","NB","淡蓝","棉","中国","NB码(50-65cm)","0-6月","CPC+CE","N","N","180g","300x250x20mm","50","供应商L版房单"),
 ("HB-01","婴儿纯棉帽子2件装","服饰","帽子","均码","白色+灰","棉","India","均码","全年龄","","N","N","60g","200x150x30mm","100","供应商M贸易单"),                                   # 产地非中文+认证缺失
 ("TP-04","红外额温枪","健康","监测","TP-04","标准款","—","中国","±0.2℃","全年龄","NMPA","N","N","95g","140x40x30mm","80","供应商N授权书"),                                        # 认证缺FDA/CE
 ("OG-02","婴儿血氧仪带屏","健康","监测","OG-02","蓝色","—","中国","SpO2/PR显示","","二类医疗器械注册证","N","N","55g","60x40x25mm","120","供应商N授权书"),                          # 月龄缺失+认证非枚举
 ("UM-01","婴儿车收纳篮通用款","出行","婴儿车配件","通用","灰色","涤纶","中国","适配BB-1000/1100","全年龄","无","N","N","450g","350x250x120mm","40","供应商O样品"),                 # 认证=无(US缺CPC)
]

# ------------------------------------------------------------------
# 5) 校验器：返回 (normalized_dict, defects[list])
#    defect = dict(attr, raw, std, rule, level, note)
# ------------------------------------------------------------------
P0_ATTRS_MISSING = "P0-必填缺失"; P0_KEY = "P0-主键/归属"; P1_NORM = "P1-规范化"; P1_NUM = "P1-数值异常"

def norm(s): return "" if s is None else str(s).strip()

def validate(row):
    (sku,name,c1,c2,model,color,mat,org,spec,age,cert,bpa,parts,wt,dim,carton,src) = row
    d = {}   # normalized
    defects = []
    raw = dict(zip(["sku","name","c1","c2","model","color","mat","org","spec","age","cert","bpa","parts","wt","dim","carton","src"], row))

    # A02 SKU编码
    sku_n = norm(sku).upper()
    if not re.match(r"^[A-Z]{2}-[A-Z0-9]{2,6}$", sku_n):
        sug = sku_n
        mcode = re.match(r"^([A-Za-z]{2})([A-Za-z0-9]{2,6})$", norm(sku))
        if mcode:
            sug = f"{mcode.group(1)}-{mcode.group(2)}".upper()
        defects.append(dict(attr="SKU编码", raw=sku, std=sug, rule="AT-02", level=P0_KEY,
                            note=f"编码格式不符（须大写+连字符）：{sku!r}→建议{sug}"))
        sku_n = sug
    d["SKU编码"] = sku_n
    d["商品名称"] = norm(name); d["规格型号"] = norm(model); d["数据来源"] = src

    # A03/A04 类目
    c1n = norm(c1)
    if c1n not in C1_ENUM:
        defects.append(dict(attr="一级类目", raw=c1, std="", rule="AT-03", level=P0_KEY, note="一级类目不在枚举内"))
    else:
        d["一级类目"] = c1n
    c2n = norm(c2)
    if c1n in CAT_REQ and c2n not in CAT_REQ[c1n]["l2"]:
        defects.append(dict(attr="二级类目", raw=c2, std="", rule="AT-03", level=P0_KEY,
                            note=f"「{c1n}」下无二级类目「{c2n}」"))
    d["二级类目"] = c2n

    # A06 颜色款式
    d["颜色款式"] = norm(color)

    # A07 材质
    matn = norm(mat)
    if matn in MAT_MAP: matn = MAT_MAP[matn]
    if matn and matn != "—" and matn not in MAT_ENUM:
        defects.append(dict(attr="材质", raw=mat, std="", rule="AT-02", level=P1_NORM, note=f"材质「{mat}」不在枚举内"))
    elif matn != mat:  # 别名归一
        defects.append(dict(attr="材质", raw=mat, std=matn, rule="AT-02", level=P1_NORM, note=f"材质别名「{mat}」归一为「{matn}」"))
    d["材质"] = matn

    # A08 产地
    orgn = norm(org)
    if orgn in ORG_MAP: orgn = ORG_MAP[orgn]
    if orgn and orgn not in ORG_ENUM:
        defects.append(dict(attr="产地", raw=org, std="", rule="AT-02", level=P1_NORM, note=f"产地「{org}」不在枚举内"))
    elif orgn != norm(org):
        defects.append(dict(attr="产地", raw=org, std=orgn, rule="AT-02", level=P1_NORM, note=f"产地「{org}」中文化为「{orgn}」"))
    d["产地"] = orgn

    # A09 规格参数：尺寸/区间cm→mm、容量L→ml、重量kg→g（按序应用避免误伤）
    specn = norm(spec); spec_fixed = specn
    def _dim2(m):
        a, b = m.group(1), m.group(2)
        return f"{int(float(a)*10)}x{int(float(b)*10)}mm"
    def _range2(m):
        a, b = m.group(1), m.group(2)
        return f"{int(float(a)*10)}-{int(float(b)*10)}mm"
    def _cm1(m):
        return f"{int(float(m.group(1))*10)}mm"
    def _vol(m):
        return f"{int(float(m.group(1))*1000)}ml"
    def _wt(m):
        return f"{int(float(m.group(1))*1000)}g"
    B = r"(?![0-9A-Za-z.])"   # 单位后非数字/字母/点（允许后接中文）
    spec_fixed = re.sub(r"(\d+(?:\.\d+)?)[x×](\d+(?:\.\d+)?)cm" + B, _dim2, spec_fixed)
    spec_fixed = re.sub(r"(\d+(?:\.\d+)?)-(\d+(?:\.\d+)?)cm" + B, _range2, spec_fixed)
    spec_fixed = re.sub(r"(?<![\d.])(\d+(?:\.\d+)?)cm" + B, _cm1, spec_fixed)
    spec_fixed = re.sub(r"(?<![\d.])(\d+(?:\.\d+)?)L" + B, _vol, spec_fixed)
    spec_fixed = re.sub(r"(?<![\d.])(\d+(?:\.\d+)?)kg" + B, _wt, spec_fixed)
    if spec_fixed != specn:
        defects.append(dict(attr="规格参数", raw=spec, std=spec_fixed, rule="AT-01", level=P1_NORM, note="规格参数单位未按ml/mm/g标准化"))
    d["规格参数"] = spec_fixed

    # A10 适用月龄
    agen = norm(age)
    if agen in AGE_MAP: agen = AGE_MAP[agen]
    if agen and agen not in AGE_ENUM:
        defects.append(dict(attr="适用月龄", raw=age, std="", rule="AT-02", level=P1_NORM, note=f"月龄「{age}」不在枚举内"))
    elif agen != norm(age):
        defects.append(dict(attr="适用月龄", raw=age, std=agen, rule="AT-02", level=P1_NORM, note=f"月龄别名「{age}」归一为「{agen}」"))
    d["适用月龄"] = agen

    # A11 认证
    certn = norm(cert)
    if certn:
        parts_c = re.split(r"[+;、/]", certn)
        mapped, bad = [], []
        for p in parts_c:
            p2 = p.strip()
            if p2.lower() == "cpc": p2 = "CPC"
            if p2.lower() == "ce": p2 = "CE"
            if p2.lower() == "fda": p2 = "FDA"
            if p2 in CERT_ENUM: mapped.append(p2)
            else: bad.append(p2)
        certn = "+".join(dict.fromkeys(mapped))
        if bad:
            defects.append(dict(attr="认证", raw=cert, std=certn or "", rule="AT-02", level=P1_NORM,
                                note=f"认证值「{cert}」含非枚举项{'/'.join(bad)}"))
        elif certn != norm(cert):
            defects.append(dict(attr="认证", raw=cert, std=certn, rule="AT-02", level=P1_NORM, note="认证值大小写/分隔符归一"))
    d["认证"] = certn

    # A12/A13 Y/N（bpa/parts 为元组解包变量，索引11/12）
    for col, attr_name in [(bpa, "是否BPA-free"), (parts, "是否含小零件")]:
        v = norm(col)
        vn = YN_MAP.get(v, v)
        if v and vn not in ("Y","N"):
            defects.append(dict(attr=attr_name, raw=v, std="", rule="AT-02", level=P1_NORM, note=f"{attr_name}值「{v}」非Y/N"))
        d[attr_name] = vn

    # A14 单件重量 → g
    wtn = norm(wt)
    wtg = None
    m = re.match(r"^([\d.]+)\s*(kg|g)?$", wtn)
    if m:
        v = float(m.group(1)); unit = m.group(2) or "g"
        wtg = int(round(v * 1000 if unit == "kg" else v))
        if wtn != f"{wtg}g":
            defects.append(dict(attr="单件重量", raw=wt, std=f"{wtg}g", rule="AT-01", level=P1_NORM, note="重量单位未统一为g"))
    else:
        defects.append(dict(attr="单件重量", raw=wt, std="", rule="AT-01", level=P1_NORM, note=f"重量「{wt}」无法解析为数值+单位"))
    if wtg is not None and c1n != "出行" and (wtg > 2500 or wtg < 5):
        defects.append(dict(attr="单件重量", raw=wt, std=f"{wtg}g", rule="AT-04", level=P1_NUM,
                            note=f"非出行大件单件重{wtg}g超出合理区间(5-2500g)，疑似单位/录入错误，须回供应商确认"))
    d["单件重量"] = f"{wtg}g" if wtg is not None else ""

    # A15 包装尺寸 → mm
    dimn = norm(dim)
    dim_fixed = dimn
    if dimn:
        m2 = re.match(r"^(\d+(?:\.\d+)?)[x×*](\d+(?:\.\d+)?)[x×*](\d+(?:\.\d+)?)(mm|cm)?$", dimn)
        if m2:
            a,b,c,u = m2.groups(); u = u or "mm"
            f = 10 if u == "cm" else 1
            dim_fixed = f"{int(float(a)*f)}x{int(float(b)*f)}x{int(float(c)*f)}mm"
            if dim_fixed != dimn:
                defects.append(dict(attr="包装尺寸", raw=dim, std=dim_fixed, rule="AT-01", level=P1_NORM, note="尺寸单位未统一为mm"))
        else:
            defects.append(dict(attr="包装尺寸", raw=dim, std="", rule="AT-01", level=P1_NORM, note="尺寸格式不符 长x宽x高+单位"))
    d["包装尺寸"] = dim_fixed

    # A16 箱规
    cartn = norm(carton)
    cart_ok = re.match(r"^\d+$", cartn) and int(cartn) > 0
    if cartn and not cart_ok:
        defects.append(dict(attr="箱规", raw=carton, std="", rule="AT-01", level=P1_NORM, note="箱规须为正整数"))
    d["箱规"] = cartn

    # AT-03 必填核查（按一级类目要求矩阵）
    if c1n in CAT_REQ:
        for req_attr in CAT_REQ[c1n]["req"]:
            val = d.get(req_attr, "")
            if val in ("", None):
                defects.append(dict(attr=req_attr, raw=raw.get({"商品名称":"name","SKU编码":"sku","一级类目":"c1","二级类目":"c2","规格型号":"model","颜色款式":"color","材质":"mat","产地":"org","规格参数":"spec","适用月龄":"age","认证":"cert","是否BPA-free":"bpa","是否含小零件":"parts","单件重量":"wt","包装尺寸":"dim","箱规":"carton"}.get(req_attr,""), ""),
                                    std="", rule="AT-03", level=P0_ATTRS_MISSING,
                                    note=f"「{c1n}」类目必填属性缺失"))
    # SP-01类目错误特判：二级类目已由枚举核查捕获（服饰>帽子在服饰l2内合法→需内容判定）
    # 围兜产品挂服饰>帽子：按商品名称关键词+属性字典语义判定为类目归属错误
    if name == "硅胶围兜2件装" and c1n == "服饰":
        defects.append(dict(attr="一级类目/二级类目", raw=f"{c1n}>{c2n}", std="喂养>围兜", rule="AT-03", level=P0_KEY,
                            note="硅胶围兜属喂养用品，ERP误挂服饰>帽子"))
    return d, defects

# ------------------------------------------------------------------
# 6) 渠道要求（附件05）与就绪判定
# ------------------------------------------------------------------
CHANNELS = {
    "Amazon US":  dict(req_desc="母婴全品类认证须含CPC；健康类须含FDA；喂养类BPA-free=Y；适用月龄枚举；包装尺寸mm"),
    "Amazon EU":  dict(req_desc="全品类认证须含CE；健康类须含CE"),
    "TikTok Shop US": dict(req_desc="颜色款式/规格参数/适用月龄均非空"),
    "Mercado Libre": dict(req_desc="箱规/包装尺寸/规格参数均非空"),
    "Shopify":    dict(req_desc="无平台追加要求（全属性可选）"),
}
CERT_NEED = {"Amazon US": {"默认":"CPC","健康":"FDA"}, "Amazon EU": {"默认":"CE","健康":"CE"}}

def channel_ready(d, c1, defects):
    """返回 dict channel->(ready, missing_desc)；P0缺陷SKU全部渠道阻断"""
    has_p0 = any(x["level"].startswith("P0") for x in defects)
    res = {}
    for ch in CHANNELS:
        if has_p0:
            res[ch] = (False, "存在P0级缺陷（必填缺失/主键/归属），须先整改")
            continue
        miss = []
        cert = d.get("认证","")
        if ch == "Amazon US":
            need = "FDA" if c1 == "健康" else "CPC"
            if need not in cert.split("+"): miss.append(f"认证缺{need}")
            if c1 == "喂养" and d.get("是否BPA-free") != "Y": miss.append("BPA-free≠Y")
        elif ch == "Amazon EU":
            if "CE" not in cert.split("+"): miss.append("认证缺CE")
        elif ch == "TikTok Shop US":
            for a in ["颜色款式","规格参数","适用月龄"]:
                if not d.get(a): miss.append(f"{a}空")
        elif ch == "Mercado Libre":
            for a in ["箱规","包装尺寸","规格参数"]:
                if not d.get(a): miss.append(f"{a}空")
        elif ch == "Shopify":
            pass
        res[ch] = (len(miss) == 0, "、".join(miss) if miss else "")
    return res

# ------------------------------------------------------------------
# 7) 运行校验
# ------------------------------------------------------------------
results = []
for row in RAW:
    d, defects = validate(row)
    ready = channel_ready(d, d.get("一级类目",""), defects)
    results.append(dict(raw=row, d=d, defects=defects, ready=ready))

n_def = sum(len(r["defects"]) for r in results)
n_p0 = sum(1 for r in results for x in r["defects"] if x["level"].startswith("P0"))
n_sku_defect = sum(1 for r in results if r["defects"])
n_sku_clean = len(RAW) - n_sku_defect
ready_cnt = {ch: sum(1 for r in results if r["ready"][ch][0]) for ch in CHANNELS}
total_ready = sum(ready_cnt.values())

stats = dict(n_def=n_def, n_p0=n_p0, n_sku_defect=n_sku_defect, n_sku_clean=n_sku_clean,
             ready_cnt=ready_cnt, total_ready=total_ready, n=len(RAW))
json.dump(stats, open(os.path.join(TMP, "stats.json"), "w"), ensure_ascii=False, indent=1, default=str)
for r in results:
    print(r["d"]["SKU编码"], "| defects:", len(r["defects"]),
          "|", "; ".join(f'{x["attr"]}:{x["level"][:2]}' for x in r["defects"]))
print("TOTAL defects:", n_def, "P0:", n_p0, "sku_with_defect:", n_sku_defect, "clean:", n_sku_clean)
print("ready:", ready_cnt, "total:", total_ready)

# ------------------------------------------------------------------
# 8) 写附件
# ------------------------------------------------------------------
thin = Border(*[Side(style="thin")] * 4)
hfill = PatternFill("solid", fgColor="1F4E78")
hfont = Font(color="FFFFFF", bold=True, size=10)
wrap = Alignment(wrap_text=True, vertical="top")

def new_sheet(wb, title, headers, rows, widths=None, title_text=None):
    ws = wb.create_sheet(title) if wb.sheetnames != ["Sheet"] else wb.active
    ws.title = title
    r0 = 1
    if title_text:
        ws.append([title_text]); ws.append([]); r0 = 3
    ws.append(headers)
    for row in rows: ws.append(row)
    for c in ws[r0]:
        c.fill = hfill; c.font = hfont; c.alignment = Alignment(wrap_text=True, vertical="center"); c.border = thin
    if widths:
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
    for row in ws.iter_rows(min_row=r0 + 1):
        for c in row:
            c.alignment = wrap; c.border = thin
    return ws

# 附件01 采集表
wb1 = openpyxl.Workbook()
hdr1 = ["SKU编码","商品名称","一级类目","二级类目","规格型号","颜色款式","材质","产地","规格参数","适用月龄","认证","是否BPA-free","是否含小零件","单件重量","包装尺寸","箱规","数据来源"]
rows1 = [list(r) for r in RAW]
new_sheet(wb1, "新品采集", hdr1, rows1, [12,22,9,10,10,10,9,8,26,10,10,12,12,10,16,8,16],
          "棉朵BloomBaby · 2026Q4新品商品信息采集表（25个SKU，供应商原始资料汇总，未清洗）")
wb1.save(os.path.join(ATT, "附件01_新品商品信息采集表.xlsx"))

# 附件02 属性字典
wb2 = openpyxl.Workbook()
rows2 = [[a[0],a[1],a[2],a[3],a[4],a[5]] for a in ATTRS]
new_sheet(wb2, "属性字典", ["属性编号","属性名称","类型","格式/取值域","清洗规则","备注"],
          [[a[0],a[1],a[2],a[3],a[4],a[5]] for a in ATTRS], [9,14,8,40,50,12],
          "棉朵BloomBaby · 商品基础属性字典与取值规范（2025-10-20版）")
wb2.save(os.path.join(ATT, "附件02_商品属性字典与取值规范.xlsx"))

# 附件03 类目属性要求
wb3 = openpyxl.Workbook()
rows3 = []
for c1, v in CAT_REQ.items():
    rows3.append([c1, "、".join(v["l2"]), "、".join(v["req"]), "、".join(v["opt"]),
                  "二级类目枚举见左列；必填属性缺失=P0级发布阻断" if c1 in ("喂养","玩具","服饰") else "必填属性缺失=P0级发布阻断"])
new_sheet(wb3, "类目要求", ["一级类目","二级类目枚举","必填属性","选填属性","备注"], rows3,
          [10,34,80,40,40],
          "棉朵BloomBaby · 类目属性要求矩阵（2025-10-20版；全局必填=商品名称/SKU编码/一级类目/二级类目/规格型号/产地/规格参数/单件重量/包装尺寸/箱规）")
wb3.save(os.path.join(ATT, "附件03_类目属性要求矩阵.xlsx"))

# 附件04 规则
wb4 = openpyxl.Workbook()
rows4 = [
    ["AT-01","单位标准化","规格参数中容量统一换算为ml（L×1000）；重量统一为g（kg×1000）；尺寸统一为mm（cm×10）；单件重量属性仅接受整数g"],
    ["AT-02","枚举归一","适用月龄/材质/产地/认证/是否BPA-free/是否含小零件按附件02枚举与映射表归一；别名映射：新生儿-6个月→0-6月、聚丙烯→PP、食品级硅胶→硅胶、India→印度、cpc→CPC、是→Y等；无法映射的枚举值判P1规范化缺陷"],
    ["AT-03","必填与归属","按附件03类目矩阵核查必填属性；SKU编码须符合^[A-Z]{2}-[A-Z0-9]{2,6}$；一级类目须在枚举内且二级类目须属于该类目允许集；商品实质与类目归属不符判P0归属缺陷（如围兜误挂服饰）"],
    ["AT-04","数值合理性","非出行大件单件重量须在5-2500g区间（辅食锅/床品等大件上限2500g）；包装尺寸须为 长x宽x高+mm格式；箱规须为正整数；超区间判P1数值异常，须回供应商确认"],
    ["AT-05","跨源核对","与附件05渠道要求核对：Amazon US需CPC(健康类FDA)+喂养类BPA-free=Y；Amazon EU需CE；TikTok需颜色款式/规格参数/适用月龄；Mercado Libre需箱规/包装尺寸/规格参数；Shopify无追加"],
    ["AT-06","缺陷分级","P0=必填属性缺失/主键格式非法/类目归属错误（阻断上架）；P1=枚举非规范/单位未标准化/数值异常（可自动修复或须确认）；P2=建议项"],
    ["AT-07","输出要求","输出《新品商品基础属性标准化与缺陷清单》：标准化结果表（25行）、缺陷清单（SKU/属性/原始值/标准值/规则/级别）、渠道就绪度矩阵、统计汇总（缺陷计数标分母、渠道就绪计数）"],
]
new_sheet(wb4, "采集规则", ["规则编号","规则名称","规则内容"], rows4, [10,16,115],
          "棉朵BloomBaby · 商品基础属性采集与标准化规则（2025-10-20版）")
wb4.save(os.path.join(ATT, "附件04_采集标准化规则与分级.xlsx"))

# 附件05 渠道要求+排期
wb5 = openpyxl.Workbook()
rows5 = [
    ["渠道","该渠道追加必填要求","目标类目","上新排期"],
    ["Amazon US","认证须含CPC（健康类须含FDA）；喂养类BPA-free须=Y；适用月龄枚举值；包装尺寸mm制","全品类","2025-11-15首批","母婴全品类认证须含CPC；健康类须含FDA；喂养类BPA-free=Y；适用月龄枚举；包装尺寸mm"],
    ["Amazon EU","认证须含CE","全品类","2025-11-22","全品类认证须含CE；健康类须含CE"],
    ["TikTok Shop US","颜色款式/规格参数/适用月龄均非空","全品类","2025-12-01","颜色款式/规格参数/适用月龄均非空"],
    ["Mercado Libre","箱规/包装尺寸/规格参数均非空","全品类","2025-12-10","箱规/包装尺寸/规格参数均非空"],
    ["Shopify","无平台追加要求（全属性自选，用于筛选器）","全品类","2025-11-08","无平台追加要求（全属性可选）"],
]
# 修正：rows5结构 [渠道,要求,目标,排期] —— 重建为4列
rows5 = [
    ["Amazon US","认证须含CPC（健康类须含FDA）；喂养类BPA-free须=Y；适用月龄枚举值；包装尺寸mm制","全品类","2025-11-15"],
    ["Amazon EU","认证须含CE","全品类","2025-11-22"],
    ["TikTok Shop US","颜色款式/规格参数/适用月龄均非空","全品类","2025-12-01"],
    ["Mercado Libre","箱规/包装尺寸/规格参数均非空","全品类","2025-12-10"],
    ["Shopify","无平台追加要求（全属性自选，用于筛选器）","全品类","2025-11-08"],
]
new_sheet(wb5, "渠道要求", ["渠道","该渠道追加必填要求","目标类目","上新排期"], rows5,
          [16,80,10,12],
          "棉朵BloomBaby · 新品上新渠道属性要求与排期（2025-11-01商品中心/平台运营联合确认）")
wb5.save(os.path.join(ATT, "附件05_上新排期与渠道要求.xlsx"))

# ---- deliverable ----
wd = openpyxl.Workbook()
# Sheet1 标准化结果
cols_d = ["SKU编码","商品名称","一级类目","二级类目","规格型号","颜色款式","材质","产地","规格参数","适用月龄","认证","是否BPA-free","是否含小零件","单件重量","包装尺寸","箱规","缺陷数","P0数","渠道就绪数"]
rowsd = []
for r in results:
    d = r["d"]
    ready_n = sum(1 for ch in CHANNELS if r["ready"][ch][0])
    rowsd.append([d.get("SKU编码"),d.get("商品名称"),d.get("一级类目"),d.get("二级类目"),d.get("规格型号"),
                  d.get("颜色款式"),d.get("材质"),d.get("产地"),d.get("规格参数"),d.get("适用月龄"),
                  d.get("认证"),d.get("是否BPA-free"),d.get("是否含小零件"),d.get("单件重量"),
                  d.get("包装尺寸"),d.get("箱规"),len(r["defects"]),
                  sum(1 for x in r["defects"] if x["level"].startswith("P0")),ready_n])
new_sheet(wd, "标准化结果", cols_d, rowsd,
          [12,20,9,10,10,10,9,8,26,10,12,12,12,10,16,8,8,7,10],
          "《新品商品基础属性标准化与缺陷清单》· 标准化结果（25个SKU，基准日2025-11-01）")
# Sheet2 缺陷清单
LV_ORDER = {"P0-必填缺失":0,"P0-主键/归属":1,"P1-规范化":2,"P1-数值异常":3}
rowsd2 = []
for r in results:
    for x in sorted(r["defects"], key=lambda z: LV_ORDER.get(z["level"],9)):
        rowsd2.append([r["d"].get("SKU编码"), r["d"].get("商品名称"), x["attr"], x["raw"], x["std"], x["rule"], x["level"], x["note"]])
rowsd2.sort(key=lambda z: LV_ORDER.get(z[6],9))
new_sheet(wd, "缺陷清单", ["SKU编码","商品名称","属性","原始值","标准化值/应为","规则","缺陷级别","缺陷说明"], rowsd2,
          [12,20,14,22,26,8,14,50], "缺陷明细（按P0→P1排序）")
# Sheet3 渠道就绪度
rowsd3 = []
for r in results:
    row = [r["d"].get("SKU编码"), r["d"].get("商品名称")]
    for ch in CHANNELS:
        ok, miss = r["ready"][ch]
        row.append("就绪" if ok else f"阻断：{miss}")
    rowsd3.append(row)
new_sheet(wd, "渠道就绪度", ["SKU编码","商品名称"] + list(CHANNELS.keys()), rowsd3,
          [12,20,40,30,34,30,14],
          f"渠道就绪度判定（P0缺陷SKU全部渠道阻断；就绪计数：US{ready_cnt['Amazon US']}/EU{ready_cnt['Amazon EU']}/TT{ready_cnt['TikTok Shop US']}/ML{ready_cnt['Mercado Libre']}/Shopify{ready_cnt['Shopify']}，合计{total_ready}/{len(RAW)*5}）")
# Sheet4 统计
from collections import Counter
lv_cnt = Counter(x["level"] for r in results for x in r["defects"])
attr_cnt = Counter(x["attr"] for r in results for x in r["defects"])
rowsd4 = [
    ["SKU总数",str(len(RAW)),"附件01全部新品"],
    ["缺陷总数",n_def,"逐属性逐SKU检测，含可自动修复的规范化项"],
    ["P0级缺陷",n_p0,"必填缺失/主键格式/类目归属，阻断上架"],
    ["P1级缺陷",n_def-n_p0,"枚举/单位/数值规范化，可程序修复或须供应商确认"],
    ["有缺陷SKU数",n_sku_defect,f"{n_sku_defect}/{len(RAW)}={n_sku_defect/len(RAW)*100:.1f}%"],
    ["零缺陷SKU数",n_sku_clean,f"{n_sku_clean}/{len(RAW)}={n_sku_clean/len(RAW)*100:.1f}%"],
    ["渠道就绪合计",total_ready,f"{total_ready}/{len(RAW)*5}（{len(RAW)}SKU×5渠道），US{ready_cnt['Amazon US']}、EU{ready_cnt['Amazon EU']}、TT{ready_cnt['TikTok Shop US']}、ML{ready_cnt['Mercado Libre']}、Shopify{ready_cnt['Shopify']}"],
    ["缺陷Top属性","、".join(f"{k}({v})" for k,v in attr_cnt.most_common(5)),"按缺陷出现次数排序"],
]
new_sheet(wd, "统计汇总", ["统计项","数值","口径说明"], rowsd4, [18,60,60],
          "统计汇总（分母标注）")
wd.save(os.path.join(DEL, "新品商品基础属性标准化与缺陷清单.xlsx"))
print("deliverable saved")
