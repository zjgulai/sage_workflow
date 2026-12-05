---
title: 编写商品标题文案 题目卡片
doc_type: other
module: xpert
topic: task-7709037467140329270
status: draft
created: 2026-12-02
updated: 2026-12-02
owner: self
source: ai
---

# 编写商品标题文案 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037467140329270 |
| 行业 | 零售电商 |
| 二级Skill | 商品内容与合规审核工作流 |
| 三级Skill | 编写商品标题文案 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条 |
| 提示词 | 848 字 |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby Shopify 欧美站内容运营：为 8 个婴儿床品 SKU 在 US、UK、DE 三个市场生成 A/B 两版商品标题。任务覆盖 24 个商品-市场组合、48 条候选标题、192 条目标关键词和 384 行搜索覆盖判定。必须执行字符上限、关键词覆盖、禁用词、品牌词重复、本地化、件数一致性和标点约束；输出标题、违规修正前后对照、搜索词覆盖和 A/B 量化判分。

meta 说明：本题为 wave_54 T5 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（stats.json 自洽）

- 规模网格：8 SKU × 3 市场 = 24 组合；24 × A/B = 48 候选；24 × 8 词 = 192 关键词；48 × 8 = 384 覆盖行，全部闭合。
- 搜索权重：目标关键词月搜索量权重合计 50,347；US 27,295、UK 13,194、DE 9,858。
- 覆盖结果：must 判定行 144/144 全部命中；optional 判定行 240 中命中 144、未命中 96。
- 命中分布：A 版 7/8、6/8、5/8 各 8 组；B 版镜像为 5/8、6/8、7/8 各 8 组。
- 平均加权覆盖率：A 版 90.2891%，B 版 90.5711%。
- A/B 判分：A 领先 14 组、B 领先 10 组，合计 24 闭合；A 平均得分 85.36，B 平均得分 84.22。分市场为 US A5/B3、UK A4/B4、DE A5/B3。
- 字符边界：US/UK 上限 70，DE 上限 85；48 条候选全部不超限；CA009、CA013 为 70/70 边界判例。
- 违规修正：原始违规 74 类次，修正动作 74 项，修正后违规 0；禁用宣称 18、品牌重复 6、字符超限 23、本地化错误 6、关键词堆砌 6、件数误导 3、标点违规 12。
- 本地化：8 个 SKU 的 US/UK/DE 推荐标题全部互异；覆盖 crib/cot bed/Spannbettlaken、in/cm、Gray/Grey 等判例。
- 交付物公式：1,405 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_商品主数据与标题素材.xlsx, 附件02_欧美市场本地化规则.xlsx, 附件03_搜索关键词与需求权重.xlsx, 附件04_原始标题与违规语料.xlsx, 附件05_AB实验计分与覆盖口径.xlsx
- `deliverables/`（1）：棉朵BloomBaby_Shopify欧美婴儿床品标题AB多市场报告.xlsx（6表：标题生成总览/AB标题候选明细/搜索词覆盖明细/违规修正对照/AB判分与推荐/本地化差异判例）
- `tmp/`：spec.json, gen_data.py, stats.json + build 产物（rubrics_fill/form_extra/fill_task/upload_files）
