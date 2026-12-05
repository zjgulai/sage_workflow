---
name: xpert-7709037541706075923
description: " 触发：处理消费者数据请求、消费者与数据合规工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037541706075923"
  s2: "消费者与数据合规工作流"
  s3: "处理消费者数据请求"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 处理消费者数据请求

> 二级工作流「消费者与数据合规工作流」· 三级任务「处理消费者数据请求」· tid `7709037541706075923` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **受理总量与分类口径正确** — 受理36条；GDPR 21/PIPL 15；类型分布=查阅复制8/撤回同意7/删除6/更正5/营销拒绝4/注销账户2/数据可携带2/监护人代行使1/限制处理1
2. **SLA时限映射与起算规则正确** — GDPR请求=受理次日+30自然日；PIPL=受理次日+15工作日；撤回同意与营销拒绝统一+3工作日（不分法域）；DSR-2511-35补齐件自11-19起算时限12-10；DSR-2511-36未补齐时限未起算
3. **完结状态汇总正确** — 完结30条=已完成25+部分完成4+已拒绝1，完结率30/36=83.3%；未完结6条=处理中5+已中止1；完结按时率26/30=86.7%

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

- 本地安装：`cp -r xpert-skills/7709037541706075923 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037541706075923/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
