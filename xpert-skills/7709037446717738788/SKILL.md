---
name: xpert-7709037446717738788
description: " 触发：核验商家主体资质、商家入驻与开店工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446717738788"
  s2: "商家入驻与开店工作流"
  s3: "核验商家主体资质"
  experts: ["AGT-024", "AGT-021"]
  source: xpert-answer-pack
---
# 核验商家主体资质

> 二级工作流「商家入驻与开店工作流」· 三级任务「核验商家主体资质」· tid `7709037446717738788` · 隶属专家 AGT-024, AGT-021 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验对象与维度完整** — 12月入驻批次14家申请主体全部纳入核验，每家执行4维核验=56核验点：执照真伪与一致性/官方登记状态/股权穿透UBO/名单比对与关联
2. **USCC校验与执照真伪判定正确** — 按附件02表2算法（31字符集×加权因子，C=(31-S mod 31) mod 31）核验第18位校验码：M-3004申报91441900MC7H4P5TR9校验不符（应为2），且与官方底档91441900MC7H4P5TR2不一致→执照…
3. **登记一致性与官方状态判定正确** — M-3003注册资本申报500万元与官方底档300万元不一致→补件；M-3005官方登记状态"已注销"（2025-10-20）申报仍报存续→驳回；其余12家4字段一致、状态存续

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

- 本地安装：`cp -r xpert-skills/7709037446717738788 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446717738788/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
