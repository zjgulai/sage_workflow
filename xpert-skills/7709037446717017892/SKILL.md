---
name: xpert-7709037446717017892
description: " 触发：跟踪体验改进任务、客户体验洞察工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717017892"
  s2: "客户体验洞察工作流"
  s3: "跟踪体验改进任务"
  experts: ["AGT-038"]
  source: xpert-answer-pack
---
# 跟踪体验改进任务

> 二级工作流「客户体验洞察工作流」· 三级任务「跟踪体验改进任务」· tid `7709037446717017892` · 隶属专家 AGT-038 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **专项纳入口径与清零判定正确** — 正确引用R-01纳入口径（42项任务池中P0×6+P1×12=18项纳入，P2×14+P3×10不纳入转月度常规跟踪）与R-02清零三条件（状态=已验收/已关闭且完成度=100%且效果验证=通过）；待验收/验证待回填不算清零
2. **清零率与考核分档正确** — 专项清零率=8/18=44.4%<50%判不合格并触发CX总监约谈+专项复盘；部门清零率=供应链3/3=100%优秀、客服运营2/4=50%合格、海外运营1/2=50%合格、商品中心1/3=33.3%不合格、品牌营销1/3=33.3%不合格…
3. **倒排计划与进度快照复算正确** — 18项任务倒排里程碑全部≤清零死线2026-05-22；倒排提前天数=原计划完成日-倒排里程碑日可复算（如IMP-001原计划2026-05-28→倒排2026-05-13提前15天）；基准日进度%、状态、效果验证与附件02一致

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

- 本地安装：`cp -r xpert-skills/7709037446717017892 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717017892/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
