---
name: xpert-7709037456607907647
description: "组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。 触发：分析组织能力缺口、组织与零售人力规划工作流、HRBP"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456607907647"
  s2: "组织与零售人力规划工作流"
  s3: "分析组织能力缺口"
  experts: ["AGT-004"]
  source: xpert-answer-pack
---
# 分析组织能力缺口

> 二级工作流「组织与零售人力规划工作流」· 三级任务「分析组织能力缺口」· tid `7709037456607907647` · 隶属专家 AGT-004 · 状态 ready

## 技能说明

组织与零售人力规划工作流是「人力资源」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖组织编制、能力评估、需求预测、人力供给与成本测算的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **组织范围与R-02岗位能力聚合正确** — 覆盖出海4中心28岗（23存量96人+5新设0人）、14新增编制、112评估单元（92存量+20空编）；92存量单元现状得分由附件02共384条个体分算术平均（2位小数）复算一致，并输出极差（Max-Min）与4个高极差（>=1.50）警示…
2. **R-03有效需求等级与5.0封顶边界应用正确** — 两场景有效需求按Effective_Req = min(5.0, Base_Req + Uplift_s)分别独立计算；验证5.0封顶在场景A触发2项（R-04:C-01、R-07:C-01）、场景B触发2项（R-08:C-05、R-28:…
3. **R-04能力缺口值与等级判定（含空编分离）正确** — 缺口值=有效需求-现状得分；存量92单元按>=1.50严重P0、[1.00,1.50)高度P1、[0.50,1.00)中度P2、(0,0.50)轻度P3、<=0无缺口判定；20个新设空编单元单独归类为「空编阻塞」不混入存量分级；识别7个能力…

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

- 本地安装：`cp -r xpert-skills/7709037456607907647 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456607907647/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
