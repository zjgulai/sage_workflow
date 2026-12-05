---
name: xpert-7709037434089525034
description: "品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场规模测算、TAM/SAM/SOM分层分析、份额推算与投入决策输入的全链路质量门禁。 触发：分析品类市场规模、品类战略规划工作流、品类经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037434089525034"
  s2: "品类战略规划工作流"
  s3: "分析品类市场规模"
  experts: ["AGT-008", "AGT-007"]
  source: xpert-answer-pack
---
# 分析品类市场规模

> 二级工作流「品类战略规划工作流」· 三级任务「分析品类市场规模」· tid `7709037434089525034` · 隶属专家 AGT-008, AGT-007 · 状态 ready

## 技能说明

品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场规模测算、TAM/SAM/SOM分层分析、份额推算与投入决策输入的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-01范围界定与非口径对照组剔除正确** — 严格限定中国大陆10个有效一二线城市群（4一线+6二线群）× 0-36个月共30个人口网格（原始780.00万人），全量剔除6行37-72月超龄组（479.00万人）及4行REG-11三线以下对照组（3,940.00万人），再按一线0.96…
2. **R-02自下而上TAM测算与生物月龄约束正确** — 180单元自下而上汇总得2026E总TAM 499,371.98万元（49.94亿元，5,534.04万件），其中敏肌洗护314,009.24万元（W1 139,505.96万/W2 105,308.54万/W3 69,194.74万）、有…
3. **R-03 SAM两级漏斗与直营门店地理边界正确** — 经中高端敏肌/有机棉筛选率与4目标渠道可达率过滤后，2026E总SAM为219,905.43万元（21.99亿元，1,494.42万件，转化率44.0%）；严守SH-S01(上海)/CD-S01(成渝)直营物理覆盖边界，余8城市群直营SAM…

## 文件地图

| 路径 | 内容 |
|---|---|
| `examples/prompt.txt` | 提示词全文 + 附件清单 |
| `references/task.md` | 任务档案（场景摘要/关键数字） |
| `references/rubric.md` | 评分标准（判分点 × 7 维） |
| `references/golden.md` | 理想执行步骤 + 黄金回复 |
| `references/meta.json` | 结构化元数据 |
| `references/doubao.md` | 豆包实测评级与输出节选 |
| `assets/inputs/` | 输入附件原文件 |
| `assets/deliverables/` | 黄金交付物样例 |

## 安装与复用

本目录是标准 Agent Skill 包（SKILL.md + references/ + assets/）。

- 本地安装：`cp -r xpert-skills/7709037434089525034 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037434089525034/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
