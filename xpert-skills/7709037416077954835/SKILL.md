---
name: xpert-7709037416077954835
description: "品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场规模测算、TAM/SAM/SOM分层分析、份额推算与投入决策输入的全链路质量门禁。 触发：分析品类市场规模、品类战略规划工作流、品类经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037416077954835"
  s2: "品类战略规划工作流"
  s3: "分析品类市场规模"
  experts: ["AGT-008", "AGT-007"]
  source: xpert-answer-pack
---
# 分析品类市场规模

> 二级工作流「品类战略规划工作流」· 三级任务「分析品类市场规模」· tid `7709037416077954835` · 隶属专家 AGT-008, AGT-007 · 状态 ready

## 技能说明

品类战略规划工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖品类机会识别、市场规模测算、TAM/SAM/SOM分层分析、份额推算与投入决策输入的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **R-03自下而上TAM测算完整准确** — 分US/CA×3品类×2客群计算年需求台数合计15,685,300台（推车4,490,000/安全座椅8,351,600/折叠婴儿床2,843,700），乘3个价格带占比与ASP算得2026北美总TAM=$3,314,179,760.00（…
2. **R-04 TAM/SAM/SOM三层边界界定严谨** — SAM严格限定中高端($120-$450)×可达渠道占比×法规适配率，算得2026总SAM=$647,134,616.36（¥4,594,655,776.16，占TAM 19.53%）；分品类SAM为安全座椅$304,021,847.88（…
3. **R-01多币种换算与R-02 2025基线清洗正确** — 9条CA明细CAD 1,245,615.60按1.38折算为$902,620.00（避免$342,995.60虚增）；2025全盘实绩$12,786,360.00剔除停采BB-900($384,420.00)，SEA-P01 Q4 $72,…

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

- 本地安装：`cp -r xpert-skills/7709037416077954835 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037416077954835/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
