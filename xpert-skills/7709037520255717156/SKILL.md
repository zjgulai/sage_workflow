---
name: xpert-7709037520255717156
description: "商品与内容治理工作流是「平台治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖违规线索受理、规则匹配、证据核验、处置审批与整改跟踪的全链路质量门禁。 触发：匹配平台处置规则、商品与内容治理工作流、内容治理运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520255717156"
  s2: "商品与内容治理工作流"
  s3: "匹配平台处置规则"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 匹配平台处置规则

> 二级工作流「商品与内容治理工作流」· 三级任务「匹配平台处置规则」· tid `7709037520255717156` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

商品与内容治理工作流是「平台治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖违规线索受理、规则匹配、证据核验、处置审批与整改跟踪的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **基准矩阵与版本适用正确** — 20案按违规类型×违规等级×适用版本查基准档位；AJ-2511-15行为日2025-08-20适用V4.1（V-03一般=扣分），其余19案适用V4.2
2. **情节因子识别与调整正确** — 加重AG-1×4案/AG-2×2案/AG-3×4案；减轻MT-1命中6案（AJ-19申诉仅覆盖部分指控不命中）、MT-2×5案、MT-3×1案；每项±1档、净调整clamp±2
3. **历史联动升档正确** — 窗口2024-11-12~2025-11-11窗内8条（窗外1条剔除）；同类累计含本案不含本批；C=3/4→+2、C=2→+1、C=1→+0；V-03同类扣分D=25≥20保底限流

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

- 本地安装：`cp -r xpert-skills/7709037520255717156 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520255717156/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
