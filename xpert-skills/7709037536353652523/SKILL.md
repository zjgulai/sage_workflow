---
name: xpert-7709037536353652523
description: " 触发：制定目标市场进入方案、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037536353652523"
  s2: "目标市场进入工作流"
  s3: "制定目标市场进入方案"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 制定目标市场进入方案

> 二级工作流「目标市场进入工作流」· 三级任务「制定目标市场进入方案」· tid `7709037536353652523` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **窗口锚定与弹性规则正确** — 以附件02 WR-01为准：R0=2026-02-18暂按天文推算（±2天以沙特观月公告为准），方案基准日T0=2025-11-10，Eid=R+30=2026-03-20；阶段P0~P4闭合（P0=T0~01-06/P1=01-07~01…
2. **认证准入倒排正确** — 出证截止2026-01-07（R-42）=海运截仓日为放舱前提（WR-03）；送审截止=出证截止-周期：HALAL 42天→2025-11-26、G-mark 35天→2025-12-03、SABER 28天→2025-12-10；三线11…
3. **halal敏感SKU处置正确** — SKU-03湿巾/SKU-04二合一成分无酒精无动物源→直接送审；SKU-05面霜原含变性酒精→切换无醇B版（2025-11-15配方锁定）后同批送审；SKU-06按摩油酒精基底不可替换→halal不可过，剔出中东货盘（首期与常态批次均不进…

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

- 本地安装：`cp -r xpert-skills/7709037536353652523 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037536353652523/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
