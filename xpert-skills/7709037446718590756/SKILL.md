---
name: xpert-7709037446718590756
description: "拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。 触发：定义目标新客人群、拉新与激活工作流、用户增长经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446718590756"
  s2: "拉新与激活工作流"
  s3: "定义目标新客人群"
  experts: ["AGT-035", "AGT-032"]
  source: xpert-answer-pack
---
# 定义目标新客人群

> 二级工作流「拉新与激活工作流」· 三级任务「定义目标新客人群」· tid `7709037446718590756` · 隶属专家 AGT-035, AGT-032 · 状态 ready

## 技能说明

拉新与激活工作流是「客户增长与会员运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖新客定义、获客成本测算、人群触达与激活转化的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **四维自洽校验正确** — 按DG-02自洽矩阵判定G11月龄段13-24月×孕产周期产后7-12月矛盾→排除不评分；其余10人自洽；G09二胎家庭按目标宝宝（次子0-6月龄）填写四维字段判自洽
2. **定义完备性判定正确** — G04行为特征未采集（京东自营数据未接入DMP）→DG-03不满足T1完备性→降级T2培育；五可执行字段（月龄段/孕产周期/消费力档位/渠道来源/行为特征）口径正确；说明补齐数据后可重评T1
3. **评分计算正确** — 综合得分=0.35×契合度+0.20×规模分+0.20×转化分+0.15×成本分+0.10×时效分；规模分=MIN(规模/50000,1)×100、转化分=MIN(转化率/5%,1)×100、成本分=(20-成本)/20×100；G11/G…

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

- 本地安装：`cp -r xpert-skills/7709037446718590756 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446718590756/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
