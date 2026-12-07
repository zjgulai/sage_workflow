#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
任务 7709037546000748342 | 组织与零售人力规划工作流 > 分析组织能力缺口（P1, meta_hit=true）
品牌：棉朵BloomBaby（国内新零售全渠道升级 + AI数字化赋能双场景，基准日 2026-03-01，币种 CNY）

与同 s3 姊妹题 T1(7709037456607907647) 彻底区隔：
- T1 = 跨境内容电商(TikTok Shop US/UK) + 拉美市场深化(Mercado Libre MX)，出海4中心 28岗 96人 + 14新增编制；
- T5(本题) = 国内新零售全渠道升级(小程序私域+O2O同城达+直营旗舰店SH-S01/CD-S01融合，场景A)
  + AI数字化赋能(智能母婴客服Copilot/VOC-NLP自动打标/数智供应链补货，场景B)，
  国内4中心 30岗 104名在岗员工 + 12个新增数字化编制，全表 CNY 主口径。

产出：
- attachments/ × 5 (.xlsx)
- deliverables/国内新零售与AI赋能组织能力缺口分析报告.xlsx (6 sheets)
- tmp/stats.json（全部由明细脚本计算并经由 openpyxl 回读 5 份附件交叉验证）
"""
import json
import os
import random
import sys
from collections import defaultdict
from decimal import Decimal, ROUND_HALF_UP

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

ROOT = os.path.abspath(os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "..", ".."))
PKG_TPL = os.path.join(ROOT, "tmp", "package_template")
sys.path.insert(0, PKG_TPL)
from xlsx_common import HDR_FILL, HDR_FONT, TITLE_FONT, WRAP, autowidth, style_header, wrap_all  # noqa: E402

TID = "7709037546000748342"
BASE = os.path.join(ROOT, "answers", TID)
ATT = os.path.join(BASE, "attachments")
DEL = os.path.join(BASE, "deliverables")
TMP = os.path.join(BASE, "tmp")
for d in (ATT, DEL, TMP):
    os.makedirs(d, exist_ok=True)

ASOF = "2026-03-01"
BRAND = "棉朵BloomBaby"

THIN = Border(*[Side(style="thin", color="BFBFBF")] * 4)
NOTE_FONT = Font(italic=True, size=9, color="555555")
SECT_FONT = Font(bold=True, size=10, color="1F4E78")
SUB_HDR_FILL = PatternFill("solid", fgColor="1F4E78")
SUB_HDR_FONT = Font(bold=True, color="FFFFFF", size=10)


def r2(val):
    return float(Decimal(str(val)).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def write_note_rows(ws, start_row, notes, ncol):
    r = start_row
    for txt in notes:
        c = ws.cell(row=r, column=1, value=txt)
        c.font = NOTE_FONT
        c.alignment = WRAP
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=ncol)
        r += 1
    return r


def put_table(ws, header_row, headers, rows, widths, fmts=None):
    ncol = len(headers)
    for j, h in enumerate(headers, 1):
        ws.cell(row=header_row, column=j, value=h)
    style_header(ws, header_row, ncol)
    for j in range(1, ncol + 1):
        ws.cell(row=header_row, column=j).border = THIN

    r = header_row + 1
    for row_vals in rows:
        for j, v in enumerate(row_vals, 1):
            c = ws.cell(row=r, column=j, value=v)
            c.border = THIN
            c.alignment = WRAP
            if fmts and j in fmts and isinstance(v, (int, float)):
                c.number_format = fmts[j]
            elif isinstance(v, float):
                c.number_format = "0.00"
            elif isinstance(v, int) and abs(v) >= 1000:
                c.number_format = "#,##0"
        r += 1
    autowidth(ws, widths)
    ws.freeze_panes = ws.cell(header_row + 1, 1)
    return r


def write_title_merged(ws, text, ncol):
    ws.cell(row=1, column=1, value=text).font = TITLE_FONT
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)


# ============ 1. 中心、能力词典与 Uplift 主数据 ============
CENTERS = [
    ("DC-01", "国内全渠道零售中心", "杭州总部+上海(SH-S01)/成都(CD-S01)", "统筹微信小程序私域商城、直营旗舰店融合运营、电商平台与人工客服转型"),
    ("DC-02", "数智商品与内容中心", "杭州总部", "负责国内母婴品类企划、小红书/抖音本地内容种草、AIGC物料、VOC消费洞察与母婴合规"),
    ("DC-03", "数智供应链与履约中心", "杭州总仓+区域前置云仓", "负责总仓WMS、O2O同城即时配与云仓调度、数智补货预测及批次质控追溯"),
    ("DC-04", "AI与数智运营中台", "杭州总部", "负责智能母婴客服Copilot、VOC评论NLP自动打标、企微CDP私域平台与流程自动化"),
]
CENTER_NAME = {c[0]: c[1] for c in CENTERS}

# (cap_id, name, category, uplift_A, uplift_B, desc, lvl1..5)
CAPABILITIES = [
    ("CAP-01", "跨部门协同与项目推进", "通用基础", 0.5, 0.5,
     "统筹零售、商品、供应链与技术中台跨线项目排期与里程碑落地",
     "1级:完成本岗配合事项; 2级:独立推进单部门任务; 3级:协调2-3个部门联调; 4级:主导中心级跨线项目; 5级:主导公司级全渠道与AI转型战役"),
    ("CAP-02", "零售经营指标与财务测算", "通用基础", 0.5, 0.0,
     "核算私域LTV、门店坪效/人效、O2O履约费率及促销ROI",
     "1级:看懂基础GMV报表; 2级:核算单店/单品毛利; 3级:搭建渠道损益测算表; 4级:制定多渠道动态ROI与人效指标; 5级:指导公司级预算与商业模型"),
    ("CAP-03", "母婴合规与质量风控意识", "通用基础", 0.0, 0.5,
     "覆盖0-6岁婴幼儿用品安规、二类医疗器械备案、广告合规及AI隐私脱敏要求",
     "1级:知晓基础禁用词与售后红线; 2级:识别常规产品与文案风险; 3级:独立执行合规审查与客诉风控; 4级:制定AI知识库/内容合规拦截规则; 5级:构建全链路母婴安全与数据合规体系"),
    ("CAP-04", "微信小程序私域运营与会员复购", "新零售全渠道", 1.0, 0.0,
     "运营微信小程序商城、积分体系、新客首单转化与母婴分月龄复购闭环",
     "1级:辅助社群发券与活动执行; 2级:独立维护日常社群与上新; 3级:策划会员分层运营与复购活动; 4级:搭建全生命周期私域增长漏斗; 5级:主导百万级私域会员体系与商业化增长"),
    ("CAP-05", "O2O同城即时配送与前置仓履约调度", "新零售全渠道", 1.0, 0.0,
     "统筹30分钟-2小时同城即时配运力、前置云仓波次与门店O2O拣货履约SLA",
     "1级:按单完成门店拣货打包; 2级:处理常规骑手接单与异常; 3级:优化单仓/单店履约时效; 4级:统筹多前置仓运力波次与成本均衡; 5级:设计全国重点城市O2O即时零售履约网络"),
    ("CAP-06", "直营旗舰店(SH-S01/CD-S01)融合运营", "新零售全渠道", 1.0, 0.0,
     "打通线下直营体验店与线上小程序/O2O流量闭环（店提、扫码购、门店直播）",
     "1级:执行线下标准接待与收银; 2级:引导顾客企微留存与扫码购; 3级:统筹单店线下线上全渠道业绩; 4级:复制旗舰店体验+云仓融合SOP; 5级:定义品牌新零售直营门店标杆模式"),
    ("CAP-07", "全渠道统一库存与店仓配协同", "新零售全渠道", 0.5, 0.5,
     "实施一盘货共享库存分配、安全库存锁定及门店-云仓-总仓动态调拨",
     "1级:查询单仓账面库存; 2级:处理日常调拨单据与对账; 3级:平衡线上线下一盘货共享库存; 4级:设计多级库存共享与超卖防呆逻辑; 5级:构建全渠道智能一盘货协同中枢"),
    ("CAP-08", "本地化内容种草与企微1v1育儿顾问转化", "新零售全渠道", 0.5, 0.5,
     "结合小红书/抖音本地生活内容种草与企微育儿顾问1v1深度服务成交",
     "1级:按话术模板回复常见育儿咨询; 2级:产出单篇图文/短视频种草物料; 3级:基于分龄喂养出行场景完成1v1高客单转化; 4级:建立区域内容种草到企微成交矩阵; 5级:打造母婴高信任顾问式零售方法论"),
    ("CAP-09", "AI智能客服Copilot配置与知识库调优", "AI与数智化", 0.0, 1.0,
     "配置母婴售前售后智能客服Copilot意图识别、RAG知识库更新与人机协同转接",
     "1级:使用智能客服辅助提示框; 2级:反馈机器人错答并标注标准答案; 3级:独立维护意图树、FAQ与质检回流调优; 4级:设计复杂客诉人机协同流与幻觉拦截; 5级:主导企业级智能客服Agent架构与准确率跃迁"),
    ("CAP-10", "VOC评论NLP自动打标与情绪归因分析", "AI与数智化", 0.0, 1.0,
     "应用NLP模型对全渠道评论与工单自动打标、情感极性识别与质量/履约根因归因",
     "1级:人工阅读导出评价明细; 2级:按既定标签核对自动打标结果; 3级:撰写基于NLP标签的周/月度VOC归因报告; 4级:迭代标签体系与异常预警阈值; 5级:研发多模态VOC语义挖掘与商品改进闭环引擎"),
    ("CAP-11", "数智供应链需求预测与自动补货模型应用", "AI与数智化", 0.0, 1.0,
     "运用大促/季节性预测算法、补货模型参数调优降低母婴大件断货与耗材滞销",
     "1级:理解预测输出表格; 2级:复核系统建议补货单并人工微调; 3级:结合大促节奏校准预测因子与安全库存; 4级:建模优化多SKU分仓自动补货策略; 5级:构建端到端数智供应链预测补货决策平台"),
    ("CAP-12", "AIGC内容生成与自动化工作流编排", "AI与数智化", 0.0, 1.0,
     "应用AIGC生成母婴主图/短视频脚本/私域文案并串联低代码自动化工作流",
     "1级:尝试基础对话生成单条文案; 2级:套用提示词模板批量产出物料; 3级:建立品牌视觉一致性AIGC工作流; 4级:编排跨系统RPA/Agent自动化营销与运营流; 5级:架构企业级AIGC生产中台与效能度量体系"),
]
CAP_INFO = {c[0]: {"name": c[1], "cat": c[2], "uplift_A": c[3], "uplift_B": c[4], "desc": c[5], "levels": c[6]} for c in CAPABILITIES}

# ============ 2. 30个现有岗位定义 (总定编106, 总在岗104: 空缺5, 超编3) ============
# (pos_id, center_id, title, job_seq, grade_band, crit_tier, crit_coef, target_hc, current_hc,
#  scene_a_role, scene_b_role, salary_wan, desc, [(cap_id, base_req, is_core, target_avg_score), ...])
# 注意：target_avg_score 仅用于确定性生成“主管校准分”样本，实际全部得分由脚本聚合员工明细得出！
POSITIONS = [
    # DC-01 (9 posts, target=35, current=37)
    ("POS-01", "DC-01", "全渠道会员与小程序私域主管", "运营序列", "P6-P7", "核心枢纽", 1.5, 2, 2,
     "核心主导", "协同应用", 28.0, "统筹微信小程序会员体系与私域复购增长策略",
     [("CAP-04", 4.0, "是", 3.75), ("CAP-08", 3.5, "是", 3.50), ("CAP-02", 3.5, "否", 3.75), ("CAP-01", 3.5, "否", 4.00)]),
    ("POS-02", "DC-01", "微信小程序私域运营专员", "运营序列", "P4-P5", "重点骨干", 1.2, 5, 4,
     "核心执行", "协同应用", 16.0, "负责小程序日常活动、社群维护与复购触达（空缺1编）",
     [("CAP-04", 3.5, "是", 2.75), ("CAP-08", 3.5, "是", 3.25), ("CAP-12", 2.5, "否", 2.50), ("CAP-02", 3.0, "否", 3.25)]),
    ("POS-03", "DC-01", "直营旗舰店(SH-S01)店长与O2O负责人", "零售管理", "P6-P7", "核心枢纽", 1.5, 2, 2,
     "核心主导", "协同应用", 26.0, "统筹上海直营旗舰店门店体验、云仓自提与同城O2O履约",
     [("CAP-06", 4.0, "是", 3.75), ("CAP-05", 3.5, "是", 3.25), ("CAP-07", 3.5, "否", 3.75), ("CAP-01", 3.5, "否", 4.00)]),
    ("POS-04", "DC-01", "直营旗舰店(CD-S01)店长与O2O负责人", "零售管理", "P6-P7", "核心枢纽", 1.5, 2, 2,
     "核心主导", "协同应用", 24.0, "统筹成都直营旗舰店线下体验、扫码购与区域同城即时配",
     [("CAP-06", 4.0, "是", 3.50), ("CAP-05", 3.5, "是", 2.75), ("CAP-07", 3.5, "否", 3.50), ("CAP-01", 3.5, "否", 3.75)]),
    ("POS-05", "DC-01", "门店全渠道导购与企微育儿顾问", "门店零售", "P4-P5", "重点骨干", 1.2, 10, 10,
     "核心执行", "不涉及", 13.0, "负责直营门店导购接待、企微建联与1v1育儿顾问复购（含1名试用期）",
     [("CAP-06", 3.0, "是", 2.44), ("CAP-08", 3.5, "是", 3.22), ("CAP-03", 3.5, "否", 3.78), ("CAP-04", 2.5, "否", 2.89)]),
    ("POS-06", "DC-01", "传统热线与在线人工客服专员", "客户服务", "P4-P5", "常规支持", 1.0, 4, 6,
     "协同支撑", "核心转型", 12.0, "承接国内全渠道一线咨询；随Copilot上线当前超编2人待转岗分流",
     [("CAP-09", 3.0, "是", 2.00), ("CAP-03", 3.5, "是", 3.50), ("CAP-01", 2.5, "否", 3.00), ("CAP-04", 2.5, "否", 2.50)]),
    ("POS-07", "DC-01", "国内电商渠道运营(天猫/京东)", "电商运营", "P6-P7", "重点骨干", 1.2, 4, 4,
     "协同应用", "协同应用", 22.0, "负责天猫/京东国内旗舰店日常经营与全渠道一盘货协同",
     [("CAP-02", 3.5, "是", 3.75), ("CAP-07", 3.5, "是", 3.25), ("CAP-10", 3.0, "否", 2.75), ("CAP-01", 3.5, "否", 3.75)]),
    ("POS-08", "DC-01", "客服质检与AI知识库协同主管", "客户服务", "P6-P7", "核心枢纽", 1.5, 2, 2,
     "不涉及", "核心落地", 25.0, "负责智能母婴客服Copilot知识库问答对质检与人机转接标准",
     [("CAP-09", 3.5, "是", 4.75), ("CAP-10", 3.5, "否", 4.50), ("CAP-03", 3.5, "是", 4.75), ("CAP-01", 3.5, "否", 4.50)]),
    ("POS-09", "DC-01", "门店传统陈列与现场收银员", "门店零售", "P4-P5", "常规支持", 1.0, 4, 5,
     "核心转型", "不涉及", 11.0, "负责门店现场陈列与收银；扫码购推广后超编1人可内转体验顾问",
     [("CAP-06", 3.0, "是", 2.40), ("CAP-07", 2.5, "否", 2.80), ("CAP-03", 3.0, "否", 3.20), ("CAP-04", 2.5, "否", 2.40)]),

    # DC-02 (7 posts, target=25, current=24)
    ("POS-10", "DC-02", "母婴品类企划与全渠道选品经理", "商品企划", "P6-P7", "核心枢纽", 1.5, 3, 3,
     "核心主导", "协同应用", 30.0, "规划线上线下货盘分层与新品企划，基于VOC反馈迭代SKU",
     [("CAP-02", 4.0, "是", 4.00), ("CAP-07", 3.5, "是", 3.50), ("CAP-10", 3.5, "否", 3.17), ("CAP-03", 4.0, "否", 4.17)]),
    ("POS-11", "DC-02", "小红书/抖音本地种草内容运营", "内容营销", "P4-P5", "重点骨干", 1.2, 6, 5,
     "核心执行", "核心应用", 17.0, "制作国内本地化种草内容引流至小程序与直营门店（空缺1编）",
     [("CAP-08", 3.5, "是", 3.20), ("CAP-12", 3.5, "是", 3.10), ("CAP-03", 3.5, "否", 3.60), ("CAP-04", 3.0, "否", 3.10)]),
    ("POS-12", "DC-02", "品牌视觉设计与AIGC物料专员", "设计创意", "P4-P5", "重点骨干", 1.2, 4, 4,
     "协同支撑", "核心应用", 16.0, "负责私域/门店活动视觉及AIGC批量商详图生成与工作流应用",
     [("CAP-12", 3.5, "是", 2.25), ("CAP-08", 3.0, "否", 3.00), ("CAP-03", 3.0, "否", 3.25), ("CAP-01", 3.0, "否", 3.25)]),
    ("POS-13", "DC-02", "消费洞察与VOC评价分析专员", "用户研究", "P6-P7", "核心枢纽", 1.5, 3, 3,
     "协同应用", "核心落地", 24.0, "负责全渠道母婴商品评价NLP打标结果核验、痛点洞察与商品改进",
     [("CAP-10", 4.0, "是", 3.33), ("CAP-02", 3.5, "否", 3.67), ("CAP-03", 3.5, "否", 3.83), ("CAP-01", 3.0, "否", 3.50)]),
    ("POS-14", "DC-02", "全渠道价格与促销策略主管", "商品运营", "P6-P7", "重点骨干", 1.2, 2, 2,
     "核心主导", "协同应用", 26.0, "平衡直营门店、小程序与电商平台价格体系与大促利益点设计",
     [("CAP-02", 4.0, "是", 4.00), ("CAP-04", 3.0, "否", 3.50), ("CAP-07", 3.0, "否", 3.50), ("CAP-01", 3.5, "否", 3.75)]),
    ("POS-15", "DC-02", "母婴营养/安全合规审核专员", "合规风控", "P6-P7", "核心枢纽", 1.5, 3, 3,
     "协同支撑", "核心卡位", 25.0, "审核0-6岁用品/二类医疗器械宣传、AI话术及用户隐私合规",
     [("CAP-03", 4.5, "是", 4.83), ("CAP-10", 3.0, "否", 3.83), ("CAP-12", 2.5, "否", 3.50), ("CAP-01", 3.0, "否", 4.50)]),
    ("POS-16", "DC-02", "私域直播与达人本地联播运营", "内容营销", "P4-P5", "常规支持", 1.0, 4, 4,
     "核心执行", "协同应用", 15.0, "负责小程序直播及门店同城直播带货排期（含1名试用期）",
     [("CAP-08", 3.5, "是", 3.17), ("CAP-04", 3.5, "是", 3.50), ("CAP-12", 3.0, "否", 3.00), ("CAP-03", 3.0, "否", 3.50)]),

    # DC-03 (8 posts, target=28, current=26)
    ("POS-17", "DC-03", "杭州总仓WMS与智能分拣主管", "仓储物流", "P6-P7", "核心枢纽", 1.5, 3, 3,
     "协同支撑", "核心应用", 26.0, "管理杭州总仓WMS波次、店仓调拨拣货及智能预测接驳",
     [("CAP-07", 4.0, "是", 4.00), ("CAP-11", 3.5, "是", 3.33), ("CAP-05", 3.0, "否", 3.50), ("CAP-01", 3.5, "否", 4.00)]),
    ("POS-18", "DC-03", "O2O同城配送与区域前置云仓运营", "履约运营", "P6-P7", "核心枢纽", 1.5, 4, 3,
     "核心主导", "协同应用", 24.0, "负责O2O即时配运力调度与前置云仓履约时效管控（空缺1编）",
     [("CAP-05", 4.0, "是", 3.17), ("CAP-07", 4.0, "是", 3.67), ("CAP-11", 3.0, "否", 3.00), ("CAP-01", 3.5, "否", 3.83)]),
    ("POS-19", "DC-03", "供应链计划与智能补货专员", "供应链计划", "P6-P7", "核心枢纽", 1.5, 4, 4,
     "协同应用", "核心落地", 25.0, "应用数智需求预测与自动补货模型控制多级仓库存周转",
     [("CAP-11", 4.0, "是", 3.00), ("CAP-07", 3.5, "是", 3.75), ("CAP-02", 3.5, "否", 3.75), ("CAP-01", 3.0, "否", 3.75)]),
    ("POS-20", "DC-03", "店仓一体库存调拨与对账专员", "供应链运营", "P4-P5", "重点骨干", 1.2, 4, 4,
     "核心执行", "协同应用", 15.0, "执行旗舰店与云仓间一盘货实时调拨与异常差异核销",
     [("CAP-07", 3.5, "是", 3.50), ("CAP-05", 3.5, "是", 3.25), ("CAP-02", 3.0, "否", 3.25), ("CAP-01", 3.0, "否", 3.50)]),
    ("POS-21", "DC-03", "供应商协同与柔性快反采购专员", "采购协同", "P6-P7", "重点骨干", 1.2, 3, 3,
     "协同支撑", "协同应用", 22.0, "基于补货模型输出对接母婴核心工厂快反排产与到货追踪",
     [("CAP-11", 3.0, "是", 3.33), ("CAP-02", 3.5, "否", 3.67), ("CAP-03", 3.5, "否", 3.67), ("CAP-01", 3.5, "否", 3.83)]),
    ("POS-22", "DC-03", "母婴品控入库与批次追溯质检员", "质量管理", "P4-P5", "重点骨干", 1.2, 4, 4,
     "不涉及", "协同应用", 16.0, "执行入库批次抽检、安全敏感品类全检及VOC质量追溯联动",
     [("CAP-03", 4.0, "是", 5.00), ("CAP-07", 3.0, "否", 3.50), ("CAP-10", 2.5, "否", 3.00), ("CAP-01", 3.0, "否", 3.50)]),
    ("POS-23", "DC-03", "逆向物流与售后退换履约专员", "仓储物流", "P4-P5", "常规支持", 1.0, 3, 3,
     "协同支撑", "协同应用", 14.0, "处理门店退回、同城O2O逆向取件与质检入库闭环",
     [("CAP-05", 3.0, "是", 3.33), ("CAP-07", 3.0, "否", 3.50), ("CAP-03", 3.0, "否", 3.33), ("CAP-01", 3.0, "否", 3.50)]),
    ("POS-24", "DC-03", "华东/西南区域仓配调度专员", "仓储物流", "P4-P5", "常规支持", 1.0, 3, 2,
     "核心执行", "不涉及", 15.0, "保障上海/成都周边前置仓日常调拨与O2O高峰运力对接（空缺1编）",
     [("CAP-05", 3.5, "是", 3.25), ("CAP-07", 3.5, "是", 3.50), ("CAP-01", 3.0, "否", 3.25), ("CAP-02", 2.5, "否", 3.00)]),

    # DC-04 (6 posts, target=18, current=17)
    ("POS-25", "DC-04", "智能客服Copilot系统与RPA架构师", "技术研发", "P8+", "核心枢纽", 1.5, 2, 2,
     "不涉及", "核心主导", 42.0, "主导母婴智能客服Copilot模型集成、RAG架构与自动化工作流",
     [("CAP-09", 4.5, "是", 5.00), ("CAP-12", 4.0, "是", 5.00), ("CAP-03", 3.5, "否", 4.50), ("CAP-01", 3.5, "否", 4.50)]),
    ("POS-26", "DC-04", "电商数据分析与BI看板工程师", "数据智能", "P6-P7", "核心枢纽", 1.5, 4, 4,
     "协同支撑", "核心落地", 30.0, "搭建全渠道经营看板、VOC情感主题监控与补货评估报表（含1名试用期）",
     [("CAP-10", 3.5, "是", 3.50), ("CAP-11", 3.5, "是", 3.67), ("CAP-02", 4.0, "否", 4.17), ("CAP-01", 3.5, "否", 4.00)]),
    ("POS-27", "DC-04", "企微CRM与私域CDP平台开发工程师", "技术研发", "P6-P7", "核心枢纽", 1.5, 4, 3,
     "核心支撑", "核心落地", 32.0, "建设小程序会员CDP标签中台、企微自动化触达工作流（空缺1编）",
     [("CAP-04", 4.0, "是", 3.67), ("CAP-12", 3.5, "是", 3.33), ("CAP-01", 3.5, "否", 3.83), ("CAP-03", 3.5, "否", 3.67)]),
    ("POS-28", "DC-04", "OMS/POS与O2O接口中台研发工程师", "技术研发", "P6-P7", "核心枢纽", 1.5, 3, 3,
     "核心支撑", "协同应用", 34.0, "打通直营店POS、小程序订单与O2O骑士端一盘货实时同步接口",
     [("CAP-05", 4.0, "是", 4.00), ("CAP-07", 4.0, "是", 4.17), ("CAP-06", 3.5, "否", 3.67), ("CAP-01", 3.5, "否", 4.00)]),
    ("POS-29", "DC-04", "VOC文本挖掘与模型标注运维专员", "数据智能", "P4-P5", "重点骨干", 1.2, 3, 3,
     "不涉及", "核心执行", 18.0, "维护母婴评论NLP打标语料清洗、错例回流与Copilot问答测试集",
     [("CAP-10", 3.5, "是", 3.83), ("CAP-09", 3.0, "是", 3.50), ("CAP-03", 3.5, "否", 3.67), ("CAP-12", 3.0, "否", 3.33)]),
    ("POS-30", "DC-04", "数字化项目推进与流程自动化PMO", "项目管理", "P8+", "核心枢纽", 1.5, 2, 2,
     "核心统筹", "核心统筹", 38.0, "统筹全渠道升级与AI数字化两大转型项目群排期、跨中心验收",
     [("CAP-01", 4.5, "是", 5.00), ("CAP-12", 3.5, "是", 4.75), ("CAP-02", 3.5, "否", 4.50), ("CAP-07", 3.5, "否", 4.50)]),
]

# ============ 3. 12个新增数字化编制 (8个新增岗位, 共12 HC) ============
# (new_pos_id, center_id, title, grade_band, crit_tier, crit_coef, hc, scene,
#  [(cap_id, req_lvl), ...], internal_transfer_cap, source_pos_id, salary_wan, rationale)
NEW_ROLES = [
    ("NEW-01", "DC-01", "小程序私域增长运营专家", "P6-P7", "重点骨干", 1.2, 2, "场景A",
     [("CAP-04", 4.5), ("CAP-08", 4.0), ("CAP-02", 3.5)], 1, "POS-06", 26.0,
     "承接私域GMV倍增目标；其中1编可由超编客服POS-06高潜人员内转+强化孵化，另1编社招"),
    ("NEW-02", "DC-01", "直营旗舰店全渠道体验顾问", "P4-P5", "常规支持", 1.0, 2, "场景A",
     [("CAP-06", 4.0), ("CAP-08", 3.5), ("CAP-04", 3.5)], 1, "POS-09", 15.0,
     "派驻SH-S01/CD-S01引导店提与扫码购；1编由超编门店POS-09内转孵化，另1编社招"),
    ("NEW-03", "DC-03", "O2O前置云仓履约调度专员", "P4-P5", "重点骨干", 1.2, 2, "场景A",
     [("CAP-05", 4.0), ("CAP-07", 4.0), ("CAP-01", 3.5)], 1, "POS-06", 17.0,
     "支撑重点城市30分钟达调度；1编由超编客服POS-06跨中心内转并训战，另1编社招"),
    ("NEW-04", "DC-02", "AIGC视觉与内容工作流工程师", "P6-P7", "核心枢纽", 1.5, 1, "双场景AB",
     [("CAP-12", 4.5), ("CAP-08", 4.0), ("CAP-03", 3.5)], 0, "-", 30.0,
     "搭建商详图/短视频自动化生成工作流；现有人力CAP-12均值不足2.5，无内转池须硬性社招"),
    ("NEW-05", "DC-04", "智能母婴客服Copilot训练师", "P6-P7", "核心枢纽", 1.5, 2, "场景B",
     [("CAP-09", 4.5), ("CAP-03", 4.0), ("CAP-10", 3.5)], 0, "-", 26.0,
     "专职RAG知识库工程与母婴安规问答校准；属AI语料工程新编，须外部社招专业人才"),
    ("NEW-06", "DC-04", "VOC/NLP自动打标算法工程师", "P8+", "核心枢纽", 1.5, 1, "场景B",
     [("CAP-10", 5.0), ("CAP-09", 4.0), ("CAP-03", 4.0)], 0, "-", 46.0,
     "研发母婴评论多标签NLP情感识别与质量预警模型；内部无算法存量，须P8+外部社招"),
    ("NEW-07", "DC-03", "数智供应链智能补货建模师", "P8+", "核心枢纽", 1.5, 1, "场景B",
     [("CAP-11", 5.0), ("CAP-07", 4.5), ("CAP-02", 4.0)], 0, "-", 44.0,
     "构建多级仓库存需求预测与自动补货运筹模型；属高阶硬核算法岗，须P8+外部社招"),
    ("NEW-08", "DC-04", "全渠道数据与AI产品经理", "P6-P7", "核心枢纽", 1.5, 1, "双场景AB",
     [("CAP-01", 4.5), ("CAP-12", 4.0), ("CAP-07", 4.0)], 0, "-", 34.0,
     "统筹门店CDP、O2O调度与AI Copilot产品需求闭环；内部中台满编且空缺1，须社招"),
]

# ============ 4. 处置单价与预算规则 constants ============
# 微课/SOP赋能、内部训练营、外部AI实训、重度攻坚集训
UNIT_TRAIN_COST = {
    "无需处置": 0.0,
    "微课与AI工具SOP自驱赋能": 1200.0,
    "内部标杆训练营+业务伴跑": 3200.0,
    "外部AI实战工作坊+平台训战": 5500.0,
    "脱产集训+外部顾问导师带教(业务类)": 8500.0,
    "脱产集训+外部顾问导师带教(AI数智类)": 11000.0,
}
TRANSFER_COST_PER_HC = 8000.0  # 内部转岗强化培训6000 + 适配激励2000
RECRUIT_FEE_BY_BAND = {"P4-P5": 12000.0, "P6-P7": 22000.0, "P8+": 38000.0}

# 基线粗放方案对比参数（明确写于附件05）
NAIVE_TRAIN_FEE = 6000.0       # 未分档统一外采商业培训费/人·项
NAIVE_REPLACE_FEE = 35000.0    # 对重度缺口岗位直接外部替补1名骨干的招聘猎头费/岗

# 2026 年度预算上限（CNY，显式写于附件05）
BUDGET_CAP_IMPL = 1600000.00     # 一次性能力建设、转岗与招聘实施专项预算上限
BUDGET_CAP_SALARY = 4200000.00  # 首年新增与空缺补招增量薪酬预算上限
BUDGET_CAP_TOTAL = 5800000.00   # 2026年度组织能力升级与增编总投入预算上限

# 3名试用期未参评员工 (pos_id, slot_index_in_pos, hire_date)
PROBATION_SLOTS = {
    ("POS-05", 9): "2026-01-18",
    ("POS-16", 3): "2026-02-05",
    ("POS-26", 3): "2026-01-25",
}

# 员工姓名池（104个唯一中文名）
SURNAMES = list("李王张刘陈杨黄赵周吴徐孙马朱胡郭何高林罗郑梁谢宋唐许韩冯邓曹彭曾肖田董潘袁蔡蒋余于杜叶程苏魏吕丁任沈姚卢姜崔钟谭陆汪范金石廖贾夏韦傅方白邹孟熊秦邱江尹薛闫段雷侯龙史陶黎贺顾毛郝龚邵万钱严覃武戴莫孔向汤")
GIVEN_A = ["晨", "宇", "嘉", "泽", "思", "雨", "子", "佳", "欣", "梓", "浩", "明", "若", "清", "文", "婧", "铭", "一", "景", "舒"]
GIVEN_B = ["轩", "涵", "宁", "航", "阳", "悦", "琪", "琳", "博", "然", "远", "希", "彤", "哲", "薇", "杰", "安", "豪", "璐", "宸"]


def gen_names(n):
    names = []
    used = set()
    i = 0
    while len(names) < n:
        s = SURNAMES[i % len(SURNAMES)]
        a = GIVEN_A[(i * 7 + 3) % len(GIVEN_A)]
        b = GIVEN_B[(i * 11 + 5) % len(GIVEN_B)]
        nm = s + a + ("" if i % 5 == 0 else b)
        if i >= 200:
            # 基础组合仅100种，超出后追加第三字以保证确定性且不重名
            nm += GIVEN_A[(i // 13 + 1) % len(GIVEN_A)]
        if nm not in used:
            used.add(nm)
            names.append(nm)
        i += 1
    return names


def build_raw_employees():
    """确定性生成104名员工及416条评估记录。"""
    rng = random.Random(20260301)
    total_hc = sum(p[8] for p in POSITIONS)
    assert total_hc == 104, f"Expected 104 current HC, got {total_hc}"
    names = gen_names(total_hc)

    employees = []
    evals = []
    emp_idx = 0

    for pos in POSITIONS:
        pos_id, cid, title, _, grade_band, _, _, _, cur_hc, _, _, _, _, cap_list = pos
        valid_indices = [idx for idx in range(cur_hc) if (pos_id, idx) not in PROBATION_SLOTS]
        n_valid = len(valid_indices)
        assert n_valid >= 2, f"{pos_id} needs >=2 valid evaluated staff"

        # 先为有效参评员工精确构造等于 target_avg_score 的 0.5 步长主管校准分
        pos_calib_by_cap = {}
        for cap_id, _, _, tgt in cap_list:
            target_sum = round(tgt * n_valid * 2) / 2.0  # 可被0.5步长整凑
            # 拆分为 n_valid 个 [1.0, 5.0] 之间步长为0.5的数
            base_val = round((target_sum / n_valid) * 2) / 2.0
            vals = [max(1.0, min(5.0, base_val)) for _ in range(n_valid)]
            diff_steps = round((target_sum - sum(vals)) * 2)
            step_i = 0
            while diff_steps != 0:
                k = step_i % n_valid
                if diff_steps > 0 and vals[k] <= 4.5:
                    vals[k] += 0.5
                    diff_steps -= 1
                elif diff_steps < 0 and vals[k] >= 1.5:
                    vals[k] -= 0.5
                    diff_steps += 1
                step_i += 1
                if step_i > 100:
                    break
            # 加少量个体对称抖动（保持和不变）
            if n_valid >= 2:
                for k in range(0, n_valid - 1, 2):
                    if vals[k] >= 1.5 and vals[k + 1] <= 4.5 and rng.random() < 0.7:
                        vals[k] -= 0.5
                        vals[k + 1] += 0.5
            pos_calib_by_cap[cap_id] = vals

        valid_ptr = 0
        for idx in range(cur_hc):
            emp_idx += 1
            eid = f"EMP-{emp_idx:03d}"
            is_prob = (pos_id, idx) in PROBATION_SLOTS
            hire_dt = PROBATION_SLOTS[(pos_id, idx)] if is_prob else f"202{rng.choice([2,3,4,5])}-{rng.randint(1,12):02d}-{rng.randint(1,28):02d}"
            if not is_prob and hire_dt > "2025-11-30":
                hire_dt = "2025-09-15"
            status = "待补评-试用期" if is_prob else "已校准"
            remark = "入职未满3个月试用期，主管校准分待补评" if is_prob else "2026-Q1能力盘点已校准"
            # 细分职级显示
            sub_grade = grade_band.split("-")[0] if idx % 2 == 0 else (grade_band.split("-")[-1] if "-" in grade_band else grade_band)
            employees.append({
                "eid": eid, "name": names[emp_idx - 1], "cid": cid, "cname": CENTER_NAME[cid],
                "pos_id": pos_id, "pos_title": title, "grade": sub_grade, "hire_date": hire_dt,
                "status": status, "remark": remark
            })
            for cap_id, _, _, _ in cap_list:
                if is_prob:
                    calib = "待补评"
                    self_sc = round(rng.choice([2.5, 3.0, 3.5]), 1)
                else:
                    calib = pos_calib_by_cap[cap_id][valid_ptr]
                    # AI类能力故意体现自评略微虚高（平均+0.5），通用/全渠道能力体现轻微偏差
                    bias = rng.choice([0.5, 0.5, 1.0, 0.0]) if CAP_INFO[cap_id]["cat"] == "AI与数智化" else rng.choice([0.0, 0.5, 0.5, -0.5])
                    self_sc = max(1.0, min(5.0, calib + bias))
                evals.append({
                    "eid": eid, "pos_id": pos_id, "cap_id": cap_id, "cap_name": CAP_INFO[cap_id]["name"],
                    "self_score": self_sc, "calib_score": calib, "status": status
                })
            if not is_prob:
                valid_ptr += 1

    return employees, evals


# ============ 5. 生成 5 份输入附件 ============
def write_attachments(employees, evals):
    # --- 附件01_国内组织架构与岗位编制表.xlsx ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    write_title_merged(ws, f"附件01 · {BRAND}国内组织架构与岗位编制表（基准日 {ASOF}，CNY口径）", 6)
    write_note_rows(ws, 3, [
        f"1. 适用范围：{BRAND}国内4大中心、30个现有岗位（当前在岗合计104人，目标定编合计106人），币种统一人民币CNY（万元/人·年）。",
        "2. 编制盈缺 = 当前在岗人数 - 目标定编人数；正数代表超编待分流人员，负数代表现有岗位空缺。",
        "3. 岗位关键度系数：核心枢纽=1.5、重点骨干=1.2、常规支持=1.0，用于后续风险影响力排序（规则R-07）。",
        "4. 岗位能力需求矩阵列出每个岗位对应的4项要求能力及基准常态需求等级（Base_Req，1.0~5.0级）。",
    ], 6)

    ws2 = wb.create_sheet("中心架构清单")
    write_title_merged(ws2, "国内四大业务中心架构", 4)
    put_table(ws2, 3, ["中心代码", "中心名称", "覆盖地域/门店网络", "2026核心业务使命"],
              [list(c) for c in CENTERS], [12, 24, 30, 68])

    ws3 = wb.create_sheet("岗位编制台账")
    write_title_merged(ws3, "现有30个岗位编制台账（在岗合计104人 / 目标定编合计106人）", 15)
    pos_rows = []
    for p in POSITIONS:
        pos_id, cid, title, jseq, band, ctier, ccoef, tgt, cur, sa, sb, sal, desc, _ = p
        pos_rows.append([pos_id, cid, CENTER_NAME[cid], title, jseq, band, ctier, ccoef, tgt, cur, cur - tgt, sa, sb, sal, desc])
    put_table(ws3, 3, [
        "岗位ID", "中心代码", "所属中心名称", "岗位名称", "职级序列", "职级档位",
        "关键度等级", "关键度系数", "目标定编人数", "当前在岗人数", "编制盈缺(在岗-定编)",
        "场景A业务定位", "场景B业务定位", "平均年薪(万元/人·年)", "岗位职责简述"
    ], pos_rows, [9, 10, 20, 30, 11, 9, 10, 11, 12, 12, 16, 13, 13, 18, 52],
              fmts={8: "0.0", 14: "0.0"})

    ws4 = wb.create_sheet("岗位能力需求矩阵")
    write_title_merged(ws4, "30个岗位 × 4项能力需求矩阵（共120条岗位-能力基准需求）", 7)
    mat_rows = []
    for p in POSITIONS:
        pos_id, _, title, _, _, _, _, _, _, _, _, _, _, cap_list = p
        for cap_id, base_req, is_core, _ in cap_list:
            mat_rows.append([pos_id, title, cap_id, CAP_INFO[cap_id]["name"], CAP_INFO[cap_id]["cat"], base_req, is_core])
    put_table(ws4, 3, ["岗位ID", "岗位名称", "能力ID", "能力名称", "能力维度", "基础需求等级(Base_Req)", "是否核心卡位能力"],
              mat_rows, [10, 30, 10, 32, 14, 20, 16], fmts={6: "0.0"})

    wrap_all(ws, min_row=3)
    wb.save(os.path.join(ATT, "附件01_国内组织架构与岗位编制表.xlsx"))

    # --- 附件02_员工能力评估明细表.xlsx ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    write_title_merged(ws, f"附件02 · {BRAND}国内员工能力评估明细表（2026-Q1，104名在岗员工）", 6)
    write_note_rows(ws, 3, [
        "1. 评估范围：国内4中心30个岗位共计104名在岗员工（与附件01当前在岗人数严格1:1对应），每名员工评估对应岗位要求的4项能力（共416条）。",
        "2. 权威评分口径（规则R-01）：每条记录包含「员工自评分」与「主管校准分」，聚合计算岗位能力得分时一律采用「主管校准分」，严禁采用员工自评分（自评分仅用于分析认知偏差）。",
        "3. 缺失样本处理：入职未满3个月的试用期员工（3人）评估状态为「待补评-试用期」，主管校准分列为“待补评”，聚合计算岗位平均分时须将其剔除出分母（不得按0分计入）。",
    ], 6)

    ws2 = wb.create_sheet("员工名录与状态")
    write_title_merged(ws2, "104名在岗员工名录与评估状态", 9)
    emp_rows = [[e["eid"], e["name"], e["cname"], e["pos_id"], e["pos_title"], e["grade"], e["hire_date"], e["status"], e["remark"]] for e in employees]
    put_table(ws2, 3, ["员工ID", "姓名", "所属中心", "岗位ID", "岗位名称", "职级", "入职日期", "评估状态", "备注"],
              emp_rows, [10, 10, 20, 10, 30, 8, 12, 16, 40])

    ws3 = wb.create_sheet("员工能力评分明细")
    write_title_merged(ws3, "员工能力评估明细（104人 × 4项能力 = 416条；须取「主管校准分」）", 7)
    ev_rows = [[r["eid"], r["pos_id"], r["cap_id"], r["cap_name"], r["self_score"], r["calib_score"], r["status"]] for r in evals]
    put_table(ws3, 3, ["员工ID", "岗位ID", "能力ID", "能力名称", "员工自评分", "主管校准分", "评估状态"],
              ev_rows, [10, 10, 10, 34, 12, 12, 16], fmts={5: "0.0", 6: "0.0"})

    wrap_all(ws, min_row=3)
    wb.save(os.path.join(ATT, "附件02_员工能力评估明细表.xlsx"))

    # --- 附件03_数字化能力词典与场景Uplift.xlsx ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "能力词典"
    write_title_merged(ws, f"附件03 · {BRAND}数字化能力词典（CAP-01~CAP-12，1~5级行为锚定）", 5)
    cap_rows = [[c[0], c[1], c[2], c[5], c[6]] for c in CAPABILITIES]
    put_table(ws, 3, ["能力ID", "能力名称", "能力维度", "能力定义", "1~5级行为锚定标准"],
              cap_rows, [10, 34, 14, 48, 80])

    ws2 = wb.create_sheet("双场景Uplift规则")
    write_title_merged(ws2, "两场景独立与并发Uplift规则（等级上限封顶为5.0）", 7)
    write_note_rows(ws2, 3, [
        "1. 场景A（国内新零售全渠道升级）：覆盖微信小程序私域增长、O2O同城即时达及SH-S01/CD-S01直营旗舰店线上线下融合，有效需求 = MIN(5.0, Base_Req + Uplift_A)。",
        "2. 场景B（AI数字化赋能）：覆盖智能母婴客服Copilot、VOC评价NLP自动打标、数智供应链补货及AIGC工作流，有效需求 = MIN(5.0, Base_Req + Uplift_B)。",
        "3. 双场景并发综合需求：用于全盘赋能方案合并与预算统筹，有效需求 = MIN(5.0, Base_Req + Uplift_A + Uplift_B)，确保不超过5.0级上限且不重复培训。",
    ], 7)
    up_rows = [[c[0], c[1], c[2], c[3], c[4], round(c[3] + c[4], 1),
                "双场景叠加" if (c[3] > 0 and c[4] > 0) else ("场景A驱动" if c[3] > 0 else "场景B驱动")] for c in CAPABILITIES]
    put_table(ws2, 7, ["能力ID", "能力名称", "能力维度", "场景A_Uplift", "场景B_Uplift", "并发累计Uplift", "驱动类型"],
              up_rows, [10, 34, 14, 14, 14, 16, 16], fmts={4: "0.0", 5: "0.0", 6: "0.0"})

    ws3 = wb.create_sheet("场景战略描述")
    write_title_merged(ws3, "2026年国内双战略升级场景边界说明", 4)
    put_table(ws3, 3, ["场景编号", "场景名称", "核心业务抓手", "能力需求拉升重点"], [
        ["场景A", "国内新零售全渠道升级", "小程序私域会员复购翻倍 + 重点城市O2O同城达 + SH-S01/CD-S01旗舰店扫码购/云仓店提融合", "CAP-04/05/06 (+1.0), CAP-01/02/07/08 (+0.5)"],
        ["场景B", "AI数字化赋能升级", "智能母婴客服Copilot上线替代常规咨询 + VOC评论NLP全量自动打标 + 数智供应链补货模型 + AIGC物料流", "CAP-09/10/11/12 (+1.0), CAP-01/03/07/08 (+0.5)"],
    ], [12, 24, 58, 46])
    wb.save(os.path.join(ATT, "附件03_数字化能力词典与场景Uplift.xlsx"))

    # --- 附件04_新增数字化编制清单.xlsx ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "口径说明"
    write_title_merged(ws, f"附件04 · {BRAND}2026年新增数字化编制清单（8个新增岗位，合计12个编制）", 6)
    write_note_rows(ws, 3, [
        "1. 编制规模：2026年规划在现有30个岗位之外新增12个数字化编制（分布于8个新增岗位角色，均属当前在岗=0的新设职位）。",
        "2. 识别与来源拆解口径（规则R-05）：每个新增编制需核查是否可由现有超编岗位（附件01中POS-06超编2人、POS-09超编1人，合计3人）通过「内部转岗+强化孵化」承接。",
        "3. 硬性外招限制：P8+专家或属AI硬核研发/算法建模类（CAP-09/10/11/12核心需求>=4.5且无内部高匹配存量池）禁止仅靠内转替代，必须外部社招。",
        "4. 新增编制与现有岗位空缺（5编）分别独立核算后，在统一招聘与预算清单中并表管理。",
    ], 6)

    ws2 = wb.create_sheet("新增岗位需求汇总")
    write_title_merged(ws2, "8个新增数字化岗位需求明细（合计12 HC）", 19)
    nr_rows = []
    for nr in NEW_ROLES:
        nid, cid, title, band, ctier, ccoef, hc, scene, caps, it_cap, src_pos, sal, rat = nr
        nr_rows.append([
            nid, cid, CENTER_NAME[cid], title, band, ctier, ccoef, hc, scene,
            caps[0][0], caps[0][1], caps[1][0], caps[1][1], caps[2][0], caps[2][1],
            it_cap, src_pos, sal, rat
        ])
    put_table(ws2, 3, [
        "新增岗ID", "中心代码", "所属中心", "岗位名称", "职级档位", "关键度等级", "关键度系数",
        "新增编制HC", "驱动场景", "核心能力1", "需求1", "核心能力2", "需求2", "核心能力3", "需求3",
        "可内转上限HC", "对应转岗来源岗", "指导年薪(万元/人·年)", "来源与缺口判定依据"
    ], nr_rows, [10, 10, 20, 26, 9, 10, 11, 11, 11, 10, 8, 10, 8, 10, 8, 13, 14, 18, 52],
              fmts={7: "0.0", 11: "0.0", 13: "0.0", 15: "0.0", 18: "0.0"})

    ws3 = wb.create_sheet("12个新增编制席位台账")
    write_title_merged(ws3, "12个新增数字化编制逐席位识别台账（NHC-01~NHC-12）", 10)
    slot_rows = []
    seq = 0
    for nr in NEW_ROLES:
        nid, cid, title, band, _, _, hc, scene, caps, it_cap, src_pos, sal, _ = nr
        for i in range(hc):
            seq += 1
            is_it = i < it_cap
            slot_rows.append([
                f"NHC-{seq:02d}", nid, CENTER_NAME[cid], title, band, scene,
                "可内部转岗孵化" if is_it else "硬性外部社招",
                src_pos if is_it else "外部市场",
                f"{caps[0][0]}({caps[0][1]})/{caps[1][0]}({caps[1][1]})/{caps[2][0]}({caps[2][1]})",
                sal
            ])
    put_table(ws3, 3, [
        "编制席位ID", "新增岗ID", "所属中心", "岗位名称", "职级档位", "驱动场景",
        "缺口来源判定", "转岗来源/招聘通道", "核心能力需求基线", "指导年薪(万元/人·年)"
    ], slot_rows, [12, 10, 20, 26, 9, 11, 16, 16, 36, 18], fmts={10: "0.0"})

    wrap_all(ws, min_row=3)
    wb.save(os.path.join(ATT, "附件04_新增数字化编制清单.xlsx"))

    # --- 附件05_缺口处置规则与预算标准.xlsx ---
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "规则体系R01_R07"
    write_title_merged(ws, f"附件05 · {BRAND}组织能力缺口分析任务单、规则与预算标准（R-01~R-07）", 4)
    rules = [
        ["R-01", "能力得分聚合口径",
         "以附件02「主管校准分」为唯一权威评分口径，员工自评分仅用于认知偏差统计；剔除「待补评-试用期」员工（不计入分母），计算 岗位-能力当前得分 = ROUND(AVG(有效主管校准分), 2)；岗位综合当前得分 = 各要求能力当前得分均值（保留2位小数）。",
         "全部30岗104人"],
        ["R-02", "有效需求与Uplift应用",
         "应用附件03 Uplift：场景A有效需求 = MIN(5.0, Base_Req + Uplift_A)；场景B有效需求 = MIN(5.0, Base_Req + Uplift_B)；双场景并发有效需求 = MIN(5.0, Base_Req + Uplift_A + Uplift_B)。均执行5.0级上限截断。",
         "全部120项岗位-能力"],
        ["R-03", "能力缺口值与等级判定",
         "单项缺口值 Gap = ROUND(有效需求 - 当前得分, 2)。等级阈值：Gap >= 1.50 为「重度缺口」；0.80 <= Gap < 1.50 为「中度缺口」；0.25 <= Gap < 0.80 为「轻度缺口」；Gap < 0.25 为「达标/无显著缺口」（其中 Gap <= -0.50 标为「能力盈余·内部讲师池候选」）。岗位级聚合采用短板不抵消原则：岗位缺口指数 Avg_Pos_Gap = ROUND(AVG(MAX(0, Gap_i)), 2)，Max_Gap = MAX(0, MAX(Gap_i))。岗位缺口等级：Max_Gap >= 1.50 或 Avg_Pos_Gap >= 1.20 → 重度缺口；Max_Gap >= 0.80 或 Avg_Pos_Gap >= 0.60 → 中度缺口；Max_Gap >= 0.25 → 轻度缺口；否则 达标。",
         "单项及岗位聚合"],
        ["R-04", "两场景独立与并发对比",
         "分别独立输出场景A（新零售全渠道）与场景B（AI数字化）的岗位缺口、中心缺口均值及受影响在岗人次（有缺口岗位在岗人数之和）；同时识别在场景A和场景B下均处于中度或重度缺口的「双场景复合瓶颈岗」。",
         "两场景对照分析"],
        ["R-05", "编制盈缺与新增编制识别",
         "现有30岗编制盈缺 = 在岗 - 定编（识别5编现有空缺与3编超编冗余）；12个新增数字化编制（8岗）须逐一甄别内部超编池可转化性：将POS-06超编2人及POS-09超编1人共计3人通过内转孵化消化NEW-01/02/03各1编，余9编及5编现有空缺共14编走外部社招。",
         "现有编制+12新编"],
        ["R-06", "成本最优处置与预算约束",
         "在岗人员能力提升按「双场景并发缺口 Gap_Comb」合并处置（同一人·项仅计1次费用）：轻度(0.25~0.79)→微课与AI工具SOP赋能 ¥1,200/人·项；中度(0.80~1.49)通用/新零售(CAP-01~08)→内部标杆训练营 ¥3,200/人·项，AI数智(CAP-09~12)→外部AI实战工作坊 ¥5,500/人·项；重度(>=1.50)通用/新零售→脱产集训+顾问带教 ¥8,500/人·项，AI数智→ ¥11,000/人·项。培训覆盖人数取该岗当前全部在岗人数（含试用期）。转岗孵化 ¥8,000/编；社招服务费 P4-P5 ¥12,000 / P6-P7 ¥22,000 / P8+ ¥38,000。首年增量薪酬 = 14编外招全额年薪 + 3编内转调薪差额（目标年薪-原岗年薪），其中新编内转释放原超编岗年薪。基线粗放方案定义：不转岗、12新编+5空缺全外招、重度缺口岗每岗外招1名骨干替补(招聘费¥35,000+1倍年薪)、中轻度缺口均按¥6,000/人·项采购外训。",
         "处置方案与预算校验"],
        ["R-07", "优先级排序规则",
         "分三档：P0（Q2立即启动）= 并发重度缺口岗位、或双场景复合瓶颈岗、或无内转池硬性新增核心技术编；P1（Q2末-Q3重点推进）= 并发中度缺口岗位（非P0）、或含现有空缺/可内转新编项；P2（Q3-Q4常规优化）= 并发轻度缺口岗位。同档内按「风险影响力分 = ROUND(并发缺口指数 × 规划人数 × 关键度系数, 2)」降序排序（新增编制缺口指数取其核心能力目标均值与内部基线2.0之差）。",
         "全盘优先级队列"],
    ]
    put_table(ws, 3, ["规则编号", "规则名称", "规则公式与业务口径", "适用对象"],
              rules, [10, 24, 96, 18])

    ws2 = wb.create_sheet("处置成本与预算标准")
    write_title_merged(ws2, "处置方式CNY单价表与2026年度预算上限", 4)
    cost_rows = [
        ["在岗能力培训", "轻度缺口(0.25~0.79)", "微课与AI工具SOP自驱赋能", 1200.0],
        ["在岗能力培训", "中度缺口(0.80~1.49)·通用/新零售", "内部标杆训练营+业务伴跑", 3200.0],
        ["在岗能力培训", "中度缺口(0.80~1.49)·AI数智", "外部AI实战工作坊+平台训战", 5500.0],
        ["在岗能力培训", "重度缺口(>=1.50)·通用/新零售", "脱产集训+外部顾问导师带教(业务类)", 8500.0],
        ["在岗能力培训", "重度缺口(>=1.50)·AI数智", "脱产集训+外部顾问导师带教(AI数智类)", 11000.0],
        ["编制补充", "内部超编转岗孵化", "内部转岗+定向强化孵化（含适配激励）", 8000.0],
        ["编制补充", "外部社招·P4-P5", "外部社招招聘服务费（P4-P5基层专员）", 12000.0],
        ["编制补充", "外部社招·P6-P7", "外部社招招聘服务费（P6-P7资深骨干）", 22000.0],
        ["编制补充", "外部社招·P8+", "外部社招招聘服务费（P8+专家/架构师）", 38000.0],
        ["基线对照参数", "粗放外采培训单价", "未分层级统一商业外训（人·项）", 6000.0],
        ["基线对照参数", "粗放重度替补招聘费", "重度缺口岗直接外部替补1名骨干猎头费（岗）", 35000.0],
    ]
    r_next = put_table(ws2, 3, ["成本类别", "适用条件", "处置方式名称", "单价(CNY)"], cost_rows, [16, 30, 38, 16], fmts={4: "#,##0.00"})
    ws2.cell(row=r_next + 1, column=1, value="2026年度专项预算上限（CNY）").font = SECT_FONT
    put_table(ws2, r_next + 2, ["预算科目", "预算上限(CNY)", "管控要求", "备注"], [
        ["能力建设与招聘实施专项预算", BUDGET_CAP_IMPL, "严格不得超支", "包含在岗培训、内转孵化及外部社招服务费"],
        ["增编与空缺补招首年增量薪酬预算", BUDGET_CAP_SALARY, "严格不得超支", "包含外招新编/空缺全额年薪+内转调薪净差额"],
        ["年度总投入预算上限", BUDGET_CAP_TOTAL, "两项之和不得超支", "最优方案须显著低于此上限并对比基线方案"],
    ], [32, 18, 22, 46], fmts={2: "#,##0.00"})

    ws3 = wb.create_sheet("验收标准")
    write_title_merged(ws3, "交付物《国内新零售与AI赋能组织能力缺口分析报告.xlsx》验收标准", 3)
    put_table(ws3, 3, ["验收编号", "验收维度", "通过标准"], [
        ["AC-01", "员工得分聚合", "仅使用主管校准分计算30岗×4项=120项能力得分；剔除3名试用期待补评员工分母；独立展示自评与校准分偏差"],
        ["AC-02", "Uplift与上限封顶", "准确应用附件03 Uplift_A与Uplift_B，5.0级上限截断生效，并发有效需求合并计算"],
        ["AC-03", "缺口等级与短板原则", "单项缺口按0.25/0.80/1.50定档，识别能力盈余(Gap<=-0.50)；岗位聚合采用短板不抵消原则MAX(0,Gap)"],
        ["AC-04", "两场景独立分析", "场景A与场景B各自独立给出中心/岗位/能力缺口排行与受影响人数，并识别双场景复合瓶颈岗"],
        ["AC-05", "编制盈缺与12新编识别", "准确区分现有5空缺/3超编与12个新增数字化编制，3名超编内转对应NEW-01/02/03各1编，余14编外部社招"],
        ["AC-06", "成本最优与预算约束", "按R-06计算实施费与增量薪酬，证明最优方案全部在预算上限内且对比基线粗放方案显著节降"],
        ["AC-07", "优先级排序", "按P0/P1/P2及风险影响力分降序输出完整可审计队列"],
        ["AC-08", "全链路可复算", "交付物6个工作表加总一致，所有数字可由5份附件独立复算"],
    ], [10, 24, 90])
    wb.save(os.path.join(ATT, "附件05_缺口处置规则与预算标准.xlsx"))


# ============ 6. 从5份附件回读并执行全量分析计算 ============
def gap_tier(g):
    if g >= 1.50:
        return "重度缺口"
    if g >= 0.80:
        return "中度缺口"
    if g >= 0.25:
        return "轻度缺口"
    return "达标"


def pos_gap_tier(avg_g, max_g):
    if max_g >= 1.50 or avg_g >= 1.20:
        return "重度缺口"
    if max_g >= 0.80 or avg_g >= 0.60:
        return "中度缺口"
    if max_g >= 0.25:
        return "轻度缺口"
    return "达标"


def pick_train_action(g, cap_cat):
    if g < 0.25:
        return "无需处置"
    if g < 0.80:
        return "微课与AI工具SOP自驱赋能"
    if g < 1.50:
        return "外部AI实战工作坊+平台训战" if cap_cat == "AI与数智化" else "内部标杆训练营+业务伴跑"
    return "脱产集训+外部顾问导师带教(AI数智类)" if cap_cat == "AI与数智化" else "脱产集训+外部顾问导师带教(业务类)"


def load_and_compute_from_attachments():
    """直接用 openpyxl 读取刚刚写出的 5 份附件，确保 100% 依据附件细胞格复算。"""
    # 读取 附件01
    wb1 = openpyxl.load_workbook(os.path.join(ATT, "附件01_国内组织架构与岗位编制表.xlsx"), data_only=True)
    ws_pos = wb1["岗位编制台账"]
    pos_map = {}
    for row in ws_pos.iter_rows(min_row=4, values_only=True):
        if not row[0]:
            continue
        pid = row[0]
        pos_map[pid] = {
            "pos_id": pid, "cid": row[1], "cname": row[2], "title": row[3],
            "jseq": row[4], "band": row[5], "crit_tier": row[6], "crit_coef": float(row[7]),
            "target_hc": int(row[8]), "current_hc": int(row[9]), "hc_diff": int(row[10]),
            "sa_role": row[11], "sb_role": row[12], "salary_wan": float(row[13]), "desc": row[14],
            "caps": []
        }
    ws_mat = wb1["岗位能力需求矩阵"]
    for row in ws_mat.iter_rows(min_row=4, values_only=True):
        if not row[0]:
            continue
        pos_map[row[0]]["caps"].append({
            "cap_id": row[2], "cap_name": row[3], "cat": row[4],
            "base_req": float(row[5]), "is_core": row[6]
        })

    # 读取 附件02
    wb2 = openpyxl.load_workbook(os.path.join(ATT, "附件02_员工能力评估明细表.xlsx"), data_only=True)
    ws_emp = wb2["员工名录与状态"]
    emp_list = []
    for row in ws_emp.iter_rows(min_row=4, values_only=True):
        if not row[0]:
            continue
        emp_list.append({"eid": row[0], "name": row[1], "cname": row[2], "pos_id": row[3], "status": row[7]})

    ws_ev = wb2["员工能力评分明细"]
    ev_calib = defaultdict(list)
    ev_self = defaultdict(list)
    ai_bias_diffs = []
    all_bias_diffs = []
    pending_eval_rows = 0
    for row in ws_ev.iter_rows(min_row=4, values_only=True):
        if not row[0]:
            continue
        eid, pid, cap_id, cap_name, self_sc, calib_sc, st = row
        ev_self[(pid, cap_id)].append(float(self_sc))
        if isinstance(calib_sc, (int, float)):
            c_val = float(calib_sc)
            ev_calib[(pid, cap_id)].append(c_val)
            diff = float(self_sc) - c_val
            all_bias_diffs.append(diff)
            if CAP_INFO[cap_id]["cat"] == "AI与数智化":
                ai_bias_diffs.append(diff)
        else:
            pending_eval_rows += 1

    # 读取 附件03
    wb3 = openpyxl.load_workbook(os.path.join(ATT, "附件03_数字化能力词典与场景Uplift.xlsx"), data_only=True)
    ws_up = wb3["双场景Uplift规则"]
    up_map = {}
    for row in ws_up.iter_rows(min_row=8, values_only=True):
        if not row[0]:
            continue
        up_map[row[0]] = {"name": row[1], "cat": row[2], "uplift_A": float(row[3]), "uplift_B": float(row[4])}

    # 读取 附件04
    wb4 = openpyxl.load_workbook(os.path.join(ATT, "附件04_新增数字化编制清单.xlsx"), data_only=True)
    ws_nr = wb4["新增岗位需求汇总"]
    new_roles = []
    for row in ws_nr.iter_rows(min_row=4, values_only=True):
        if not row[0]:
            continue
        new_roles.append({
            "nid": row[0], "cid": row[1], "cname": row[2], "title": row[3],
            "band": row[4], "crit_tier": row[5], "crit_coef": float(row[6]),
            "hc": int(row[7]), "scene": row[8],
            "caps": [(row[9], float(row[10])), (row[11], float(row[12])), (row[13], float(row[14]))],
            "it_cap": int(row[15]), "src_pos": row[16], "salary_wan": float(row[17]), "rationale": row[18]
        })
    ws_slots = wb4["12个新增编制席位台账"]
    new_slots = [row for row in ws_slots.iter_rows(min_row=4, values_only=True) if row[0]]

    # === 执行计算 ===
    items = []  # 120 项岗位-能力明细
    pos_results = []
    cap_capped_count_A = 0
    cap_capped_count_B = 0
    cap_capped_count_comb = 0
    surplus_items = []

    for pid, p in sorted(pos_map.items()):
        cur_hc = p["current_hc"]
        calib_scores_pos = []
        self_scores_pos = []
        gaps_A, gaps_B, gaps_C = [], [], []
        pos_train_cost = 0.0
        pos_naive_train_cost = 0.0
        valid_n_min = cur_hc

        for cap in p["caps"]:
            cid = cap["cap_id"]
            c_vals = ev_calib[(pid, cid)]
            s_vals = ev_self[(pid, cid)]
            valid_n = len(c_vals)
            valid_n_min = min(valid_n_min, valid_n)
            cur_score = r2(sum(c_vals) / valid_n)
            self_avg = r2(sum(s_vals) / len(s_vals))
            calib_scores_pos.append(cur_score)
            self_scores_pos.append(self_avg)

            ua = up_map[cid]["uplift_A"]
            ub = up_map[cid]["uplift_B"]
            base = cap["base_req"]
            raw_a = base + ua
            raw_b = base + ub
            raw_c = base + ua + ub
            if raw_a > 5.0:
                cap_capped_count_A += 1
            if raw_b > 5.0:
                cap_capped_count_B += 1
            if raw_c > 5.0:
                cap_capped_count_comb += 1
            eff_a = min(5.0, raw_a)
            eff_b = min(5.0, raw_b)
            eff_c = min(5.0, raw_c)

            ga = r2(eff_a - cur_score)
            gb = r2(eff_b - cur_score)
            gc = r2(eff_c - cur_score)
            gaps_A.append(ga)
            gaps_B.append(gb)
            gaps_C.append(gc)

            ta = gap_tier(ga)
            tb = gap_tier(gb)
            tc = gap_tier(gc)

            if gc <= -0.50:
                surplus_items.append({
                    "pos_id": pid, "pos_title": p["title"], "cname": p["cname"],
                    "cap_id": cid, "cap_name": cap["cap_name"], "cur_score": cur_score,
                    "eff_comb": eff_c, "gap_comb": gc
                })

            act = pick_train_action(gc, cap["cat"])
            unit_c = UNIT_TRAIN_COST[act]
            tot_c = r2(unit_c * cur_hc)
            pos_train_cost = r2(pos_train_cost + tot_c)

            # 基线粗放：中轻度每项按 6000/人；重度由外部替补计，不再重复计培
            if 0.25 <= gc < 1.50:
                pos_naive_train_cost = r2(pos_naive_train_cost + NAIVE_TRAIN_FEE * cur_hc)

            items.append({
                "pos_id": pid, "cname": p["cname"], "cid": p["cid"], "pos_title": p["title"],
                "cur_hc": cur_hc, "valid_n": valid_n, "cap_id": cid, "cap_name": cap["cap_name"],
                "cat": cap["cat"], "is_core": cap["is_core"],
                "self_avg": self_avg, "cur_score": cur_score, "base_req": base,
                "ua": ua, "ub": ub, "eff_a": eff_a, "eff_b": eff_b, "eff_c": eff_c,
                "gap_a": ga, "tier_a": ta, "gap_b": gb, "tier_b": tb, "gap_c": gc, "tier_c": tc,
                "action": act, "unit_cost": unit_c, "item_cost": tot_c,
                "surplus_flag": "能力盈余/讲师池" if gc <= -0.50 else ""
            })

        avg_calib = r2(sum(calib_scores_pos) / len(calib_scores_pos))
        avg_self = r2(sum(self_scores_pos) / len(self_scores_pos))
        avg_ga = r2(sum(max(0.0, g) for g in gaps_A) / len(gaps_A))
        max_ga = r2(max(0.0, max(gaps_A)))
        tier_pa = pos_gap_tier(avg_ga, max_ga)

        avg_gb = r2(sum(max(0.0, g) for g in gaps_B) / len(gaps_B))
        max_gb = r2(max(0.0, max(gaps_B)))
        tier_pb = pos_gap_tier(avg_gb, max_gb)

        avg_gc = r2(sum(max(0.0, g) for g in gaps_C) / len(gaps_C))
        max_gc = r2(max(0.0, max(gaps_C)))
        tier_pc = pos_gap_tier(avg_gc, max_gc)

        dual_bottleneck = (tier_pa in ("重度缺口", "中度缺口")) and (tier_pb in ("重度缺口", "中度缺口"))
        risk_score = r2(avg_gc * cur_hc * p["crit_coef"])

        if tier_pc == "重度缺口" or dual_bottleneck:
            prio = "P0"
        elif tier_pc == "中度缺口" or p["hc_diff"] < 0:
            prio = "P1"
        elif tier_pc == "轻度缺口":
            prio = "P2"
        else:
            prio = "P2"

        # 处置动作汇总描述
        acts_used = sorted({it["action"] for it in items[-4:] if it["action"] != "无需处置"})
        act_summary = " + ".join(acts_used) if acts_used else "已达标（维持在岗/担任内训师）"
        if p["hc_diff"] < 0:
            act_summary += f"；另需社招补足空缺{-p['hc_diff']}编"
        elif p["hc_diff"] > 0:
            act_summary += f"；超编+{p['hc_diff']}编向新零售数字化岗位内转分流"

        pos_results.append({
            **p,
            "valid_n": valid_n_min,
            "avg_self": avg_self,
            "avg_calib": avg_calib,
            "avg_gap_a": avg_ga, "max_gap_a": max_ga, "tier_a": tier_pa,
            "avg_gap_b": avg_gb, "max_gap_b": max_gb, "tier_b": tier_pb,
            "avg_gap_c": avg_gc, "max_gap_c": max_gb if False else max_gc, "tier_c": tier_pc,
            "dual_bottleneck": dual_bottleneck,
            "risk_score": risk_score,
            "prio": prio,
            "train_cost": pos_train_cost,
            "naive_train_cost": pos_naive_train_cost,
            "act_summary": act_summary,
        })

    # === 现有编制空缺 & 12个新增编制计算 ===
    vacancy_items = []
    for pr in pos_results:
        if pr["hc_diff"] < 0:
            vhc = -pr["hc_diff"]
            rfee = r2(RECRUIT_FEE_BY_BAND[pr["band"]] * vhc)
            sal = r2(pr["salary_wan"] * 10000.0 * vhc)
            vacancy_items.append({
                "id": f"VAC-{pr['pos_id']}", "kind": "现有空缺补招",
                "cid": pr["cid"], "cname": pr["cname"], "title": pr["title"],
                "band": pr["band"], "crit_coef": pr["crit_coef"], "hc": vhc,
                "method": "外部社招补缺", "impl_cost": rfee, "salary_cost": sal,
                "total_cost": r2(rfee + sal),
                "prio": pr["prio"] if pr["prio"] == "P0" else "P1",
                "risk_score": r2(pr["avg_gap_c"] * vhc * pr["crit_coef"] if pr["avg_gap_c"] > 0 else 1.5 * vhc * pr["crit_coef"]),
            })

    new_role_results = []
    tot_new_hc = 0
    tot_new_it_hc = 0
    tot_new_ext_hc = 0
    tot_new_impl_opt = 0.0
    tot_new_sal_opt = 0.0
    tot_new_impl_naive = 0.0
    tot_new_sal_naive = 0.0

    for nr in new_roles:
        hc = nr["hc"]
        it_hc = nr["it_cap"]
        ext_hc = hc - it_hc
        tot_new_hc += hc
        tot_new_it_hc += it_hc
        tot_new_ext_hc += ext_hc

        it_fee = r2(it_hc * TRANSFER_COST_PER_HC)
        ext_fee = r2(ext_hc * RECRUIT_FEE_BY_BAND[nr["band"]])
        impl_opt = r2(it_fee + ext_fee)

        src_sal_wan = pos_map[nr["src_pos"]]["salary_wan"] if it_hc > 0 else 0.0
        sal_it_diff = r2(it_hc * (nr["salary_wan"] - src_sal_wan) * 10000.0)
        sal_ext = r2(ext_hc * nr["salary_wan"] * 10000.0)
        sal_opt = r2(sal_it_diff + sal_ext)

        # 基线全外招：全部走社招且原超编人员年薪继续支出（未释放）
        impl_naive = r2(hc * RECRUIT_FEE_BY_BAND[nr["band"]])
        sal_naive = r2(hc * nr["salary_wan"] * 10000.0)

        tot_new_impl_opt = r2(tot_new_impl_opt + impl_opt)
        tot_new_sal_opt = r2(tot_new_sal_opt + sal_opt)
        tot_new_impl_naive = r2(tot_new_impl_naive + impl_naive)
        tot_new_sal_naive = r2(tot_new_sal_naive + sal_naive)

        avg_req = r2(sum(lv for _, lv in nr["caps"]) / len(nr["caps"]))
        # 新编缺口：无内转池且属P8+或核心技术编 -> P0；可内转混合 -> P1
        prio = "P0" if it_hc == 0 else "P1"
        gap_proxy = r2(avg_req - (2.0 if it_hc > 0 else 0.0))
        risk_sc = r2(gap_proxy * hc * nr["crit_coef"])

        new_role_results.append({
            **nr,
            "ext_hc": ext_hc,
            "avg_req": avg_req,
            "it_fee": it_fee, "ext_fee": ext_fee,
            "impl_opt": impl_opt, "sal_opt": sal_opt, "tot_opt": r2(impl_opt + sal_opt),
            "impl_naive": impl_naive, "sal_naive": sal_naive, "tot_naive": r2(impl_naive + sal_naive),
            "prio": prio, "risk_score": risk_sc,
            "gap_type": "硬性外部社招缺口" if it_hc == 0 else "可内转孵化+社招混合缺口"
        })

    # === 总成本与基线对比汇总 ===
    tot_train_opt = r2(sum(p["train_cost"] for p in pos_results))
    tot_vac_impl = r2(sum(v["impl_cost"] for v in vacancy_items))
    tot_vac_sal = r2(sum(v["salary_cost"] for v in vacancy_items))

    opt_impl_total = r2(tot_train_opt + tot_vac_impl + tot_new_impl_opt)
    opt_sal_total = r2(tot_vac_sal + tot_new_sal_opt)
    opt_grand_total = r2(opt_impl_total + opt_sal_total)

    # 基线粗放方案汇总
    naive_train_total = r2(sum(p["naive_train_cost"] for p in pos_results))
    heavy_pos = [p for p in pos_results if p["tier_c"] == "重度缺口"]
    naive_heavy_impl = r2(len(heavy_pos) * NAIVE_REPLACE_FEE)
    naive_heavy_sal = r2(sum(p["salary_wan"] * 10000.0 for p in heavy_pos))
    # 注意基线未消化超编3人，该3人在原超编岗持续产生冗员年薪：POS-06×2 + POS-09×1
    redundant_sal_kept = r2((pos_map["POS-06"]["salary_wan"] * 2 + pos_map["POS-09"]["salary_wan"] * 1) * 10000.0)

    naive_impl_total = r2(naive_train_total + naive_heavy_impl + tot_vac_impl + tot_new_impl_naive)
    naive_sal_total = r2(naive_heavy_sal + tot_vac_sal + tot_new_sal_naive)  # 新增+空缺全额+重度替补1人/岗（已等价包含冗员未抵扣）
    naive_grand_total = r2(naive_impl_total + naive_sal_total)

    savings_impl = r2(naive_impl_total - opt_impl_total)
    savings_total = r2(naive_grand_total - opt_grand_total)
    savings_pct = r2(savings_total / naive_grand_total * 100.0)

    assert opt_impl_total <= BUDGET_CAP_IMPL, f"Impl over budget: {opt_impl_total} > {BUDGET_CAP_IMPL}"
    assert opt_sal_total <= BUDGET_CAP_SALARY, f"Salary over budget: {opt_sal_total} > {BUDGET_CAP_SALARY}"
    assert opt_grand_total <= BUDGET_CAP_TOTAL, f"Total over budget: {opt_grand_total} > {BUDGET_CAP_TOTAL}"
    assert naive_grand_total > BUDGET_CAP_TOTAL, f"Naive should exceed budget cap"

    # === 统一优先级队列 ===
    prio_order = {"P0": 0, "P1": 1, "P2": 2}
    unified_queue = []
    for p in pos_results:
        unified_queue.append({
            "obj_id": p["pos_id"], "obj_type": "现有岗位能力提升", "cname": p["cname"],
            "name": p["title"], "hc": p["current_hc"], "tier": p["tier_c"],
            "dual_bn": "是" if p["dual_bottleneck"] else "否",
            "prio": p["prio"], "risk_score": p["risk_score"],
            "action": p["act_summary"],
            "impl_cost": p["train_cost"], "sal_cost": 0.0, "tot_cost": p["train_cost"],
            "window": "2026-Q2立即启动" if p["prio"] == "P0" else ("2026-Q2末~Q3" if p["prio"] == "P1" else "2026-Q3~Q4"),
            "owner": "HRBP + 培训专员" if p["tier_c"] != "重度缺口" else "组织发展专员 + HRBP + 业务中心负责人",
        })
    for v in vacancy_items:
        unified_queue.append({
            "obj_id": v["id"], "obj_type": "现有空缺补招", "cname": v["cname"],
            "name": v["title"], "hc": v["hc"], "tier": "空缺编制",
            "dual_bn": "-", "prio": v["prio"], "risk_score": v["risk_score"],
            "action": f"外部社招补齐现有空缺{v['hc']}编({v['band']})",
            "impl_cost": v["impl_cost"], "sal_cost": v["salary_cost"], "tot_cost": v["total_cost"],
            "window": "2026-Q2立即启动" if v["prio"] == "P0" else "2026-Q2末~Q3",
            "owner": "招聘专员 + 用人中心负责人",
        })
    for nr in new_role_results:
        unified_queue.append({
            "obj_id": nr["nid"], "obj_type": "新增数字化编制", "cname": nr["cname"],
            "name": nr["title"], "hc": nr["hc"], "tier": nr["gap_type"],
            "dual_bn": nr["scene"], "prio": nr["prio"], "risk_score": nr["risk_score"],
            "action": f"内转{nr['it_cap']}编(自{nr['src_pos']})+社招{nr['ext_hc']}编" if nr["it_cap"] > 0 else f"外部社招{nr['ext_hc']}编({nr['band']})",
            "impl_cost": nr["impl_opt"], "sal_cost": nr["sal_opt"], "tot_cost": nr["tot_opt"],
            "window": "2026-Q2首批急招" if nr["prio"] == "P0" else "2026-Q2~Q3内转+社招",
            "owner": "人力资源经理 + 招聘专员 + HRBP",
        })
    unified_queue.sort(key=lambda x: (prio_order[x["prio"]], -x["risk_score"], x["obj_id"]))
    for rank, u in enumerate(unified_queue, 1):
        u["rank"] = rank

    # === 统计 stats ===
    def scene_stats(tier_key, avg_key, item_gap_key):
        t_dist = defaultdict(int)
        affected_hc = 0
        for p in pos_results:
            t_dist[p[tier_key]] += 1
            if p[tier_key] != "达标":
                affected_hc += p["current_hc"]
        it_dist = defaultdict(int)
        for it in items:
            it_dist[gap_tier(it[item_gap_key])] += 1
        # 按中心统计
        by_center = {}
        for c_id, c_nm, _, _ in CENTERS:
            c_pos = [p for p in pos_results if p["cid"] == c_id]
            by_center[c_id] = {
                "name": c_nm,
                "pos_n": len(c_pos),
                "cur_hc": sum(p["current_hc"] for p in c_pos),
                "avg_gap": r2(sum(p[avg_key] for p in c_pos) / len(c_pos)),
                "heavy_pos": sum(1 for p in c_pos if p[tier_key] == "重度缺口"),
                "mid_pos": sum(1 for p in c_pos if p[tier_key] == "中度缺口"),
            }
        # 按能力统计均缺口
        by_cap = []
        for cap_id, cap_nm, cap_cat, _, _, _, _ in CAPABILITIES:
            c_its = [it for it in items if it["cap_id"] == cap_id]
            if not c_its:
                continue
            avg_g = r2(sum(max(0.0, it[item_gap_key]) for it in c_its) / len(c_its))
            max_g = r2(max(it[item_gap_key] for it in c_its))
            by_cap.append({"cap_id": cap_id, "cap_name": cap_nm, "cat": cap_cat, "n_pos": len(c_its), "avg_pos_gap": avg_g, "max_gap": max_g})
        by_cap.sort(key=lambda x: (-x["avg_pos_gap"], -x["max_gap"]))
        return {
            "pos_tier_dist": dict(t_dist),
            "item_tier_dist": dict(it_dist),
            "affected_hc": affected_hc,
            "avg_pos_gap_overall": r2(sum(p[avg_key] for p in pos_results) / len(pos_results)),
            "by_center": by_center,
            "top_caps": by_cap[:5],
            "all_caps": by_cap,
        }

    st_a = scene_stats("tier_a", "avg_gap_a", "gap_a")
    st_b = scene_stats("tier_b", "avg_gap_b", "gap_b")
    st_c = scene_stats("tier_c", "avg_gap_c", "gap_c")

    dual_bn_list = [p for p in pos_results if p["dual_bottleneck"]]
    prio_pos_dist = defaultdict(int)
    for p in pos_results:
        prio_pos_dist[p["prio"]] += 1
    prio_all_dist = defaultdict(int)
    for u in unified_queue:
        prio_all_dist[u["prio"]] += 1

    action_dist = defaultdict(lambda: {"items": 0, "hc_times": 0, "cost": 0.0})
    for it in items:
        a = it["action"]
        action_dist[a]["items"] += 1
        action_dist[a]["hc_times"] += it["cur_hc"]
        action_dist[a]["cost"] = r2(action_dist[a]["cost"] + it["item_cost"])

    stats = {
        "scenario": {
            "brand": BRAND,
            "asof": ASOF,
            "currency": "CNY",
            "centers": len(CENTERS),
            "positions": len(pos_results),
            "target_existing_hc": sum(p["target_hc"] for p in pos_results),
            "current_hc": len(emp_list),
            "valid_evaluated_emp": sum(1 for e in emp_list if e["status"] == "已校准"),
            "pending_probation_emp": sum(1 for e in emp_list if e["status"] != "已校准"),
            "pending_eval_rows": pending_eval_rows,
            "total_eval_rows": sum(len(v) for v in ev_self.values()),
            "pos_cap_items": len(items),
            "existing_vacancy_hc": sum(-p["hc_diff"] for p in pos_results if p["hc_diff"] < 0),
            "existing_overstaff_hc": sum(p["hc_diff"] for p in pos_results if p["hc_diff"] > 0),
            "net_existing_hc_diff": sum(p["hc_diff"] for p in pos_results),
            "new_digital_roles": len(new_role_results),
            "new_digital_hc": tot_new_hc,
            "new_internal_transfer_hc": tot_new_it_hc,
            "new_external_recruit_hc": tot_new_ext_hc,
            "total_external_recruit_hc": sum(-p["hc_diff"] for p in pos_results if p["hc_diff"] < 0) + tot_new_ext_hc,
            "post_plan_total_hc": sum(p["target_hc"] for p in pos_results) + tot_new_hc,
        },
        "eval_quality": {
            "avg_self_minus_calib_all": r2(sum(all_bias_diffs) / len(all_bias_diffs)),
            "avg_self_minus_calib_ai": r2(sum(ai_bias_diffs) / len(ai_bias_diffs)),
            "capped_at_5_A": cap_capped_count_A,
            "capped_at_5_B": cap_capped_count_B,
            "capped_at_5_combined": cap_capped_count_comb,
            "surplus_items_n": len(surplus_items),
            "surplus_items": surplus_items,
        },
        "scene_A": st_a,
        "scene_B": st_b,
        "combined": st_c,
        "dual_bottleneck": {
            "count": len(dual_bn_list),
            "pos_ids": [p["pos_id"] for p in dual_bn_list],
            "titles": [f"{p['pos_id']}({p['title']})" for p in dual_bn_list],
            "hc": sum(p["current_hc"] for p in dual_bn_list),
        },
        "new_headcounts": {
            "roles": [{
                "nid": r["nid"], "title": r["title"], "cname": r["cname"],
                "hc": r["hc"], "it": r["it_cap"], "ext": r["ext_hc"],
                "src": r["src_pos"], "scene": r["scene"], "prio": r["prio"],
                "impl_opt": r["impl_opt"], "sal_opt": r["sal_opt"], "tot_opt": r["tot_opt"]
            } for r in new_role_results],
            "slots_count": len(new_slots),
        },
        "budget_and_costs": {
            "opt_train_cost": tot_train_opt,
            "opt_vacancy_impl_cost": tot_vac_impl,
            "opt_vacancy_sal_cost": tot_vac_sal,
            "opt_new_impl_cost": tot_new_impl_opt,
            "opt_new_sal_cost": tot_new_sal_opt,
            "opt_impl_total": opt_impl_total,
            "opt_sal_total": opt_sal_total,
            "opt_grand_total": opt_grand_total,
            "naive_train_cost": naive_train_total,
            "naive_heavy_impl_cost": naive_heavy_impl,
            "naive_heavy_sal_cost": naive_heavy_sal,
            "naive_new_impl_cost": tot_new_impl_naive,
            "naive_new_sal_cost": tot_new_sal_naive,
            "naive_impl_total": naive_impl_total,
            "naive_sal_total": naive_sal_total,
            "naive_grand_total": naive_grand_total,
            "redundant_sal_kept_in_naive": redundant_sal_kept,
            "savings_impl": savings_impl,
            "savings_total": savings_total,
            "savings_pct": savings_pct,
            "cap_impl": BUDGET_CAP_IMPL,
            "cap_sal": BUDGET_CAP_SALARY,
            "cap_total": BUDGET_CAP_TOTAL,
            "impl_utilization_pct": r2(opt_impl_total / BUDGET_CAP_IMPL * 100.0),
            "total_utilization_pct": r2(opt_grand_total / BUDGET_CAP_TOTAL * 100.0),
        },
        "action_dist": {k: dict(v) for k, v in action_dist.items()},
        "priority": {
            "existing_pos_dist": dict(prio_pos_dist),
            "unified_queue_dist": dict(prio_all_dist),
            "unified_queue_count": len(unified_queue),
            "top5_p0": [
                {"rank": u["rank"], "id": u["obj_id"], "type": u["obj_type"], "name": u["name"],
                 "risk_score": u["risk_score"], "tot_cost": u["tot_cost"]}
                for u in unified_queue[:5]
            ],
        },
        "top5_existing_gaps_comb": [
            {"pos_id": p["pos_id"], "title": p["title"], "cname": p["cname"],
             "avg_gap_c": p["avg_gap_c"], "max_gap_c": p["max_gap_c"], "tier_c": p["tier_c"],
             "risk_score": p["risk_score"], "train_cost": p["train_cost"]}
            for p in sorted(pos_results, key=lambda x: (-x["risk_score"], -x["avg_gap_c"]))[:5]
        ],
    }

    return pos_results, items, vacancy_items, new_role_results, new_slots, unified_queue, stats


# ============ 7. 写出交付物 6-Sheet 工作簿 ============
def write_deliverable(pos_results, items, vacancy_items, new_role_results, new_slots, unified_queue, stats):
    wb = openpyxl.Workbook()
    S = stats["scenario"]
    B = stats["budget_and_costs"]
    SA, SB, SC = stats["scene_A"], stats["scene_B"], stats["combined"]

    # Sheet 1: 汇总与双场景对比
    ws = wb.active
    ws.title = "汇总与双场景对比"
    write_title_merged(ws, f"{BRAND} · 2026国内新零售与AI赋能组织能力缺口分析总览（基准日 {ASOF}，CNY）", 7)
    write_note_rows(ws, 3, [
        "核心口径：岗位得分由101名已校准员工主管校准分聚合（剔除3名试用期待补评）；岗位缺口按短板不抵消原则AVG(MAX(0,Gap))计算；双场景并发取MIN(5.0,Base+Uplift_A+Uplift_B)。",
    ], 7)
    kpi_rows = [
        ["国内组织规模", f"{S['centers']}中心 / {S['positions']}现有岗 / {S['current_hc']}在岗（目标{S['target_existing_hc']}）", "有效参评101人，试用期待补评3人剔除分母"],
        ["现有编制盈缺", f"空缺{S['existing_vacancy_hc']}编 / 超编+{S['existing_overstaff_hc']}编（净{S['net_existing_hc_diff']}编）", "空缺5编分布POS-02/11/18/24/27；超编POS-06(+2)/POS-09(+1)"],
        ["新增数字化编制", f"{S['new_digital_roles']}岗共{S['new_digital_hc']}编（内转{S['new_internal_transfer_hc']} + 社招{S['new_external_recruit_hc']}）", "超编3人全额内转消化NEW-01/02/03各1编；规划总编制118人"],
        ["场景A（新零售全渠道）缺口", f"重度{SA['pos_tier_dist'].get('重度缺口',0)} / 中度{SA['pos_tier_dist'].get('中度缺口',0)} / 轻度{SA['pos_tier_dist'].get('轻度缺口',0)} / 达标{SA['pos_tier_dist'].get('达标',0)}岗", f"受影响在岗{SA['affected_hc']}人；岗位平均缺口{SA['avg_pos_gap_overall']:.2f}"],
        ["场景B（AI数字化赋能）缺口", f"重度{SB['pos_tier_dist'].get('重度缺口',0)} / 中度{SB['pos_tier_dist'].get('中度缺口',0)} / 轻度{SB['pos_tier_dist'].get('轻度缺口',0)} / 达标{SB['pos_tier_dist'].get('达标',0)}岗", f"受影响在岗{SB['affected_hc']}人；岗位平均缺口{SB['avg_pos_gap_overall']:.2f}"],
        ["双场景并发综合缺口", f"重度{SC['pos_tier_dist'].get('重度缺口',0)} / 中度{SC['pos_tier_dist'].get('中度缺口',0)} / 轻度{SC['pos_tier_dist'].get('轻度缺口',0)} / 达标{SC['pos_tier_dist'].get('达标',0)}岗", f"双场景复合瓶颈岗{stats['dual_bottleneck']['count']}个（覆盖{stats['dual_bottleneck']['hc']}人）"],
        ["自评偏差与边界核验", f"AI自评虚高+{stats['eval_quality']['avg_self_minus_calib_ai']:.2f}级；5.0封顶{stats['eval_quality']['capped_at_5_combined']}项", f"能力盈余(Gap<=-0.50)内部讲师池候选{stats['eval_quality']['surplus_items_n']}项"],
        ["成本最优方案(实施/薪酬/总计)", f"¥{B['opt_impl_total']:,.2f} / ¥{B['opt_sal_total']:,.2f} / ¥{B['opt_grand_total']:,.2f}", f"实施预算利用率{B['impl_utilization_pct']:.1f}%（上限¥{B['cap_impl']:,.0f}）；总预算利用率{B['total_utilization_pct']:.1f}%（上限¥{B['cap_total']:,.0f}）"],
        ["对比基线粗放方案节降", f"总成本节降 ¥{B['savings_total']:,.2f}（{B['savings_pct']:.1f}%）", f"基线总成本¥{B['naive_grand_total']:,.2f}超总预算上限；实施费直降¥{B['savings_impl']:,.2f}"],
    ]
    r_next = put_table(ws, 5, ["核心指标", "计算结果", "口径说明与明细依据"], kpi_rows, [28, 48, 60])

    ws.cell(row=r_next + 1, column=1, value="分中心双场景独立及并发缺口对比").font = SECT_FONT
    c_rows = []
    for cid, cnm, _, _ in CENTERS:
        ca, cb, cc = SA["by_center"][cid], SB["by_center"][cid], SC["by_center"][cid]
        c_rows.append([cid, cnm, ca["pos_n"], ca["cur_hc"], ca["avg_gap"], ca["heavy_pos"], cb["avg_gap"], cb["heavy_pos"], cc["avg_gap"], cc["heavy_pos"]])
    r_next2 = put_table(ws, r_next + 2, [
        "中心代码", "中心名称", "现有岗数", "在岗人数",
        "场景A平均缺口", "场景A重度岗", "场景B平均缺口", "场景B重度岗", "并发平均缺口", "并发重度岗"
    ], c_rows, [10, 22, 10, 10, 14, 12, 14, 12, 14, 12], fmts={5: "0.00", 7: "0.00", 9: "0.00"})

    ws.cell(row=r_next2 + 1, column=1, value="成本最优组合 vs 基线粗放方案对比（CNY）").font = SECT_FONT
    put_table(ws, r_next2 + 2, ["成本构成项目", "成本最优组合(CNY)", "基线粗放方案(CNY)", "节降金额(CNY)", "预算上限(CNY)", "合规状态"], [
        ["在岗能力弥合培训费", B["opt_train_cost"], B["naive_train_cost"], r2(B["naive_train_cost"] - B["opt_train_cost"]), "-", "分档按需赋能"],
        ["重度岗外部替补招聘费", 0.0, B["naive_heavy_impl_cost"], B["naive_heavy_impl_cost"], "-", "最优方案保留骨干训战"],
        ["现有空缺5编社招服务费", B["opt_vacancy_impl_cost"], B["opt_vacancy_impl_cost"], 0.0, "-", "正常补缺"],
        ["新增12编转岗/社招实施费", B["opt_new_impl_cost"], B["naive_new_impl_cost"], r2(B["naive_new_impl_cost"] - B["opt_new_impl_cost"]), "-", "内转3编免高额猎头"],
        ["【小计】一次性实施赋能总费", B["opt_impl_total"], B["naive_impl_total"], B["savings_impl"], B["cap_impl"], "达标(<=上限)"],
        ["新增及补缺增量年化薪酬(含重度替补)", B["opt_sal_total"], B["naive_sal_total"], r2(B["naive_sal_total"] - B["opt_sal_total"]), B["cap_sal"], "达标(<=上限)"],
        ["【合计】2026组织升级总投入", B["opt_grand_total"], B["naive_grand_total"], B["savings_total"], B["cap_total"], f"达标(节降{B['savings_pct']:.1f}%)"],
    ], [32, 18, 18, 16, 16, 24], fmts={2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00"})

    # Sheet 2: 岗位能力得分与缺口明细 (30 rows)
    ws2 = wb.create_sheet("岗位能力得分与缺口明细")
    write_title_merged(ws2, "30个现有岗位能力得分聚合与双场景缺口明细", 26)
    p_rows = []
    for p in pos_results:
        p_rows.append([
            p["pos_id"], p["cname"], p["title"], p["band"], p["crit_tier"], p["crit_coef"],
            p["target_hc"], p["current_hc"], p["hc_diff"], p["valid_n"],
            p["avg_self"], p["avg_calib"],
            p["avg_gap_a"], p["max_gap_a"], p["tier_a"],
            p["avg_gap_b"], p["max_gap_b"], p["tier_b"],
            p["avg_gap_c"], p["max_gap_c"], p["tier_c"],
            "是" if p["dual_bottleneck"] else "否", p["risk_score"], p["prio"], p["train_cost"], p["act_summary"]
        ])
    put_table(ws2, 3, [
        "岗位ID", "所属中心", "岗位名称", "职级", "关键度", "系数",
        "定编", "在岗", "盈缺", "有效参评",
        "自评均分", "校准均分",
        "场景A均值缺口", "场景A最大缺口", "场景A等级",
        "场景B均值缺口", "场景B最大缺口", "场景B等级",
        "并发均值缺口", "并发最大缺口", "并发等级",
        "双场景瓶颈", "风险影响力分", "优先级", "在岗培训费CNY", "综合处置建议"
    ], p_rows, [9, 20, 28, 8, 10, 7, 7, 7, 7, 9, 10, 10, 12, 12, 10, 12, 12, 10, 12, 12, 10, 10, 12, 8, 14, 46],
              fmts={6: "0.0", 11: "0.00", 12: "0.00", 13: "0.00", 14: "0.00", 16: "0.00", 17: "0.00", 19: "0.00", 20: "0.00", 23: "0.00", 25: "#,##0.00"})

    # Sheet 3: 岗位能力细项矩阵 (120 rows)
    ws3 = wb.create_sheet("岗位能力细项矩阵")
    write_title_merged(ws3, "120项（岗位×能力）得分聚合、Uplift计算与单价成本明细", 26)
    m_rows = []
    for it in items:
        m_rows.append([
            it["pos_id"], it["cname"], it["pos_title"], it["cur_hc"], it["valid_n"],
            it["cap_id"], it["cap_name"], it["cat"], it["self_avg"], it["cur_score"], it["base_req"],
            it["ua"], it["eff_a"], it["gap_a"], it["tier_a"],
            it["ub"], it["eff_b"], it["gap_b"], it["tier_b"],
            it["eff_c"], it["gap_c"], it["tier_c"],
            it["action"], it["unit_cost"], it["item_cost"], it["surplus_flag"]
        ])
    put_table(ws3, 3, [
        "岗位ID", "所属中心", "岗位名称", "在岗", "有效参评",
        "能力ID", "能力名称", "维度", "自评均分", "主管校准均分", "基准需求",
        "Uplift_A", "有效需求_A", "缺口_A", "等级_A",
        "Uplift_B", "有效需求_B", "缺口_B", "等级_B",
        "并发需求", "并发缺口", "并发等级",
        "处置动作", "单价(CNY/人)", "小计成本CNY", "盈余/讲师池标记"
    ], m_rows, [9, 18, 26, 7, 9, 9, 28, 12, 10, 12, 10, 9, 10, 9, 10, 9, 10, 9, 10, 10, 9, 10, 28, 12, 13, 18],
              fmts={9: "0.00", 10: "0.00", 11: "0.0", 12: "0.0", 13: "0.0", 14: "0.00", 16: "0.0", 17: "0.0", 18: "0.00", 20: "0.0", 21: "0.00", 24: "#,##0.00", 25: "#,##0.00"})

    # Sheet 4: 两场景独立缺口专题
    ws4 = wb.create_sheet("两场景独立缺口专题")
    write_title_merged(ws4, "两场景独立缺口专题对比、复合瓶颈岗与内部讲师池", 7)
    ws4.cell(row=2, column=1, value="场景A（新零售全渠道）能力缺口排行").font = SECT_FONT
    r4 = put_table(ws4, 3, ["能力ID", "能力名称", "能力维度", "涉及岗位数", "平均非负缺口", "最大单项缺口", "主冲击中心"],
                   [[c["cap_id"], c["cap_name"], c["cat"], c["n_pos"], c["avg_pos_gap"], c["max_gap"], "DC-01/DC-03"] for c in SA["all_caps"]],
                   [12, 30, 14, 12, 14, 14, 20], fmts={5: "0.00", 6: "0.00"})
    ws4.cell(row=r4 + 1, column=1, value="场景B（AI数字化赋能）能力缺口排行").font = SECT_FONT
    r4b = put_table(ws4, r4 + 2, ["能力ID", "能力名称", "能力维度", "涉及岗位数", "平均非负缺口", "最大单项缺口", "主冲击中心"],
                    [[c["cap_id"], c["cap_name"], c["cat"], c["n_pos"], c["avg_pos_gap"], c["max_gap"], "DC-04/DC-02/DC-01"] for c in SB["all_caps"]],
                    [12, 30, 14, 12, 14, 14, 20], fmts={5: "0.00", 6: "0.00"})
    ws4.cell(row=r4b + 1, column=1, value=f"双场景复合瓶颈岗清单（共{stats['dual_bottleneck']['count']}个岗位）").font = SECT_FONT
    bn_rows = [[p["pos_id"], p["cname"], p["title"], p["current_hc"], p["tier_a"], p["tier_b"], p["risk_score"]]
               for p in pos_results if p["dual_bottleneck"]]
    r4c = put_table(ws4, r4b + 2, ["岗位ID", "所属中心", "岗位名称", "在岗人数", "场景A等级", "场景B等级", "并发风险影响力分"],
                    bn_rows, [10, 22, 28, 10, 12, 12, 18], fmts={7: "0.00"})
    ws4.cell(row=r4c + 1, column=1, value=f"能力盈余与内部讲师池候选（Gap <= -0.50，共{len(stats['eval_quality']['surplus_items'])}项）").font = SECT_FONT
    sp_rows = [[s["pos_id"], s["cname"], s["pos_title"], s["cap_id"], s["cap_name"], s["cur_score"], s["gap_comb"]]
               for s in stats["eval_quality"]["surplus_items"]]
    put_table(ws4, r4c + 2, ["岗位ID", "所属中心", "岗位名称", "能力ID", "能力名称", "主管校准得分", "并发缺口(盈余为负)"],
              sp_rows, [10, 22, 28, 10, 30, 14, 18], fmts={6: "0.00", 7: "0.00"})

    # Sheet 5: 编制盈缺与新增编制分析
    ws5 = wb.create_sheet("编制盈缺与新增编制分析")
    write_title_merged(ws5, "现有编制盈缺（5空缺/3超编）与12个新增数字化编制识别分析", 13)
    ex_hc_rows = [[p["pos_id"], p["cname"], p["title"], p["band"], p["target_hc"], p["current_hc"], p["hc_diff"],
                   "现有空缺" if p["hc_diff"] < 0 else "现有超编冗余",
                   f"外部社招补缺{-p['hc_diff']}编" if p["hc_diff"] < 0 else f"全额内转分流{p['hc_diff']}编至新增数字化编制",
                   p["salary_wan"]]
                  for p in pos_results if p["hc_diff"] != 0]
    r5 = put_table(ws5, 3, ["岗位ID", "所属中心", "岗位名称", "职级", "定编", "在岗", "盈缺", "编制状态", "处置路径", "年薪(万/人)"],
                   ex_hc_rows, [10, 22, 28, 8, 8, 8, 8, 14, 38, 12], fmts={10: "0.0"})

    ws5.cell(row=r5 + 1, column=1, value="8个新增数字化岗位（共12个新增编制）缺口识别与预算对比").font = SECT_FONT
    nr_rows = [[r["nid"], r["cname"], r["title"], r["band"], r["scene"], r["hc"], r["it_cap"], r["ext_hc"],
                r["src_pos"], r["gap_type"], r["impl_opt"], r["sal_opt"], r["tot_opt"]]
               for r in new_role_results]
    nr_rows.append(["合计", "-", "8个新增岗位合计", "-", "-", S["new_digital_hc"], S["new_internal_transfer_hc"],
                    S["new_external_recruit_hc"], "POS-06×2/POS-09×1", "-", B["opt_new_impl_cost"], B["opt_new_sal_cost"],
                    r2(B["opt_new_impl_cost"] + B["opt_new_sal_cost"])])
    r5b = put_table(ws5, r5 + 2, [
        "新增岗ID", "所属中心", "岗位名称", "职级", "场景", "总HC", "内转HC", "社招HC",
        "内转来源", "缺口识别分类", "实施费(CNY)", "首年增量年薪(CNY)", "首年总成本(CNY)"
    ], nr_rows, [10, 20, 26, 8, 10, 8, 8, 8, 18, 22, 14, 16, 16], fmts={11: "#,##0.00", 12: "#,##0.00", 13: "#,##0.00"})

    ws5.cell(row=r5b + 1, column=1, value="12个新增编制席位逐一映射表").font = SECT_FONT
    put_table(ws5, r5b + 2, [
        "席位ID", "新增岗ID", "所属中心", "岗位名称", "职级", "驱动场景", "来源判定", "转岗来源/招聘通道", "核心能力基线", "指导年薪(万)"
    ], new_slots, [10, 10, 20, 26, 8, 10, 16, 16, 36, 12], fmts={10: "0.0"})

    # Sheet 6: 成本最优处置与优先级清单
    ws6 = wb.create_sheet("成本最优处置与优先级清单")
    write_title_merged(ws6, f"全盘成本最优处置队列（共{len(unified_queue)}项：30现有岗提升 + 5空缺补招 + 8新增数字岗，按P0/P1/P2及风险分排序）", 16)
    q_rows = [[u["rank"], u["prio"], u["obj_id"], u["obj_type"], u["cname"], u["name"], u["hc"],
               u["tier"], u["dual_bn"], u["risk_score"], u["action"], u["impl_cost"], u["sal_cost"], u["tot_cost"], u["window"], u["owner"]]
              for u in unified_queue]
    q_rows.append(["合计", "-", f"{len(unified_queue)}项", "-", "-", "全盘组织能力建设与编制补充总投入", "-", "-", "-", "-",
                   f"严格在预算上限内（实施<={B['cap_impl']:,.0f}, 总投入<={B['cap_total']:,.0f}）",
                   B["opt_impl_total"], B["opt_sal_total"], B["opt_grand_total"], "-", "-"])
    put_table(ws6, 3, [
        "排序", "优先级", "对象ID", "任务类别", "所属中心", "岗位名称", "涉及HC",
        "缺口/编制类型", "双场景标记", "风险影响力分", "成本最优处置方案",
        "实施/培训/招聘费CNY", "首年增量年薪CNY", "合计投入CNY", "启动窗口", "主责角色"
    ], q_rows, [7, 8, 12, 16, 20, 28, 8, 18, 11, 12, 42, 16, 16, 16, 15, 24],
              fmts={10: "0.00", 12: "#,##0.00", 13: "#,##0.00", 14: "#,##0.00"})

    out_path = os.path.join(DEL, "国内新零售与AI赋能组织能力缺口分析报告.xlsx")
    wb.save(out_path)
    return out_path


if __name__ == "__main__":
    emps, evs = build_raw_employees()
    write_attachments(emps, evs)
    pos_res, items, vacs, new_roles_res, new_slots, queue, stats = load_and_compute_from_attachments()
    dlv_path = write_deliverable(pos_res, items, vacs, new_roles_res, new_slots, queue, stats)
    stats_path = os.path.join(TMP, "stats.json")
    with open(stats_path, "w", encoding="utf-8") as f:
        json.dump(stats, f, ensure_ascii=False, indent=2)

    print("Attachments:", sorted(os.listdir(ATT)))
    print("Deliverable:", dlv_path, os.path.getsize(dlv_path))
    print("Stats written:", stats_path)
    print("KEY SUMMARY:", json.dumps({
        "scenario": stats["scenario"],
        "scene_A_tiers": stats["scene_A"]["pos_tier_dist"],
        "scene_B_tiers": stats["scene_B"]["pos_tier_dist"],
        "combined_tiers": stats["combined"]["pos_tier_dist"],
        "dual_bottleneck": stats["dual_bottleneck"],
        "budget_and_costs": stats["budget_and_costs"],
        "priority": stats["priority"],
    }, ensure_ascii=False, indent=2))
