---
name: xpert-7709037491400003382
description: " 触发：设计零售岗位体系、组织与零售人力规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491400003382"
  s2: "组织与零售人力规划工作流"
  s3: "设计零售岗位体系"
  experts: ["AGT-004"]
  source: xpert-answer-pack
---
# 设计零售岗位体系

> 二级工作流「组织与零售人力规划工作流」· 三级任务「设计零售岗位体系」· tid `7709037491400003382` · 隶属专家 AGT-004 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **岗位序列与14标准岗位JD完整** — 完整建立5大职能序列（门店管理3/顾问导购与育儿体验4/O2O全渠道与私域履约3/商品陈列与门店仓配2/零售人力与培训督导2）×14标准岗位（POS-01~POS-14）说明书，明确职级、上级、职责、硬门槛、KPI与晋升路径
2. **双通道胜任力加权与G1~G4门禁复算准确** — 10名申报人加权胜任力得分与G1~G4四门禁判定全部准确：6人通过（E002=4.235、E006=4.175、E007=3.960跨通道、E015=4.490、E022=3.740、E028=4.135），4人分别被独立门禁拦截（E011…
3. **宽带薪酬与Compa-Ratio红绿点校验准确** — 32名在岗人员新岗映射后Compa-Ratio核算准确：识别绿点5人（E011/E012/E023/E025/E026）、红点4人（E003/E009/E020/E029）、带宽内23人；绿点刚性补齐至Min，红点锁定现薪冻薪不降薪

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

- 本地安装：`cp -r xpert-skills/7709037491400003382 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491400003382/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
