---
title: 定义品牌目标受众 题目卡片
doc_type: other
module: xpert
topic: task-7709037398815149843
status: draft
created: 2026-12-03
updated: 2026-12-03
owner: self
source: ai
---

# 定义品牌目标受众 · 题目卡片

| 项 | 值 |
|---|---|
| 题目ID | 7709037398815149843 |
| 行业 | 零售电商 |
| 二级Skill | 品牌定位与传播规划工作流 |
| 三级Skill | 定义品牌目标受众 |
| 对应岗位 | 待领取后回填（P2，meta_hit=false） |
| 状态 | 待领取 |
| 能力选择 | 待领题后按平台技能能力选项勾选（spec-pending） |
| 难度 | 高 |
| 联网/时限 | 否/否 |
| Rubric | 10 条（第10组加分项） |
| 豆包实验 | 未实测 |

## 场景

棉朵BloomBaby 品牌增长与消费者洞察联合组：面向2026年度重新定义核心品类（纸尿裤/棉柔巾）存量目标受众体系。任务链路为人口基盘→互斥穷尽分层→年龄/城市线级/消费力/决策因子画像量化→8类需求场景映射→TAM/SAM/SOM与平台可触达测算→优先级与运营动作。

meta 说明：本题为 wave_58 T6 P2，`skill_desc/roles/ability_options` 留空，`ability` 使用占位串，`ability_pick=[]`，`meta_hit=false`。领题后按平台实际能力选项回填 `tmp/form_extra.json`。

## 关键数字（tmp/stats.json 实算）

- 人口基盘：120 个人口细胞；5 个生命周期层 × 4 城市线级 × 3 消费力 × 2 主购角色；调研样本 2600 个。
- TAM 总盘 3800.00 万人；SAM 2395.77 万人；平台可触达 1730.56 万人；SOM 100.65 万人。
- 目标受众 6 层：孕晚期备货准宝妈 369.00、产后0-3月龄新手宝妈 290.40、4-12月龄高频护理宝妈 765.40、13-24月龄学步期宝妈 907.20、25-36月龄如厕训练宝妈 893.80、0-3岁家庭协同主购层 574.20 万人。
- 年品类消费规模 640.50 亿元；TAM/SAM/SOM/消费规模勾稽差均为 0。
- 优先级：核心主攻 3 层、增长优先 3 层、效率维护 0 层、观察补充 0 层。
- 交付物公式：1053 个公式单元格，OOXML 缓存值回读零误差。

## 产物清单

- `attachments/`（5）：附件01_核心品类人口基盘台账.xlsx、附件02_画像量化调研样本台账.xlsx、附件03_需求场景行为证据矩阵.xlsx、附件04_受众分层与规模测算规则.xlsx、附件05_平台触达与经营证据索引.xlsx
- `deliverables/`（1）：棉朵BloomBaby_核心品类目标受众体系定义报告.xlsx（8表，真实Excel公式+OOXML缓存）
- `tmp/`（7）：spec.json、gen_data.py、stats.json、rubrics_fill.json、form_extra.json、fill_task.js、upload_files.js
- 顶层：TASK.md、answer.json（94行=70 rubric+24其他）
- `attempt_input/`：不创建
