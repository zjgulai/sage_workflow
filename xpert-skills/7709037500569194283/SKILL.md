---
name: xpert-7709037500569194283
description: " 触发：设计零售岗位体系、组织与零售人力规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500569194283"
  s2: "组织与零售人力规划工作流"
  s3: "设计零售岗位体系"
  experts: ["AGT-004"]
  source: xpert-answer-pack
---
# 设计零售岗位体系

> 二级工作流「组织与零售人力规划工作流」· 三级任务「设计零售岗位体系」· tid `7709037500569194283` · 隶属专家 AGT-004 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **海外16岗位架构与P/M双通道定位准确** — 完整覆盖16个核心岗位（POS-01~16）：杭州总部出海支撑中台4岗（8人）+Amazon US/EU 4岗（9人）+Shopify独立站3岗（6人）+TikTok Shop US/UK 3岗（7人）+Mercado Libre MX 2…
2. **现行RACI草案5项缺陷审计全部检出** — 按RACI-01~04审计附件03全部20项核心活动，准确给出草案合规率15/20=75.0%，并逐一检出全部5项缺陷：ACT-03多A冲突(POS-01/POS-05)、ACT-07 A责真空(无A)、ACT-11总部越界集权(POS-0…
3. **终版RACI矩阵满足唯一A责与总部/本地边界闭环** — 修正后终版20项活动全部达到RACI-01~04合规（20/20=100.0%）：ACT-03由POS-01唯一担A、POS-02担R；ACT-07由POS-01担A、POS-03担R；ACT-11下放本地POS-12担A、POS-13担R…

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

- 本地安装：`cp -r xpert-skills/7709037500569194283 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500569194283/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
