---
name: xpert-7709037455093616427
description: " 触发：更新交易风险状态、交易反欺诈工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037455093616427"
  s2: "交易反欺诈工作流"
  s3: "更新交易风险状态"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 更新交易风险状态

> 二级工作流「交易反欺诈工作流」· 三级任务「更新交易风险状态」· tid `7709037455093616427` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **38账户流转判定完整正确** — 全部38个账户期末状态与golden一致：期末NORM12/WATCH9/LIMITED11/FROZEN6（客户11/8/8/4、商家1/1/3/2）；流转22笔=升级16（→观察7/→限制5/→冻结4）+降级4+申诉流转2，维持16笔
2. **触发严重级与多触发仲裁正确** — 22条事件判级正确（S1=12/S2=6/S3=3/S4=1条）；4户多触发取最高级：C-1014(S1+S3)→FROZEN、C-1021/C-1027/M-2005(S1+S2)按S2处置；同级并列事件全部留痕
3. **升级路径与合法流转边正确** — NORM+S1→WATCH、NORM/WATCH+S2→LIMITED（含NORM直达LIMITED合法）、S3/S4→FROZEN（NORM/WATCH/LIMITED均可，S4特批跳级合法）；无S3/S4不得直达FROZEN；LIMIT…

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

- 本地安装：`cp -r xpert-skills/7709037455093616427 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037455093616427/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
