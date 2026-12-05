---
name: xpert-7709037446130241321
description: "供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。 触发：创建供应商主数据、供应商准入工作流、供应商开发专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130241321"
  s2: "供应商准入工作流"
  s3: "创建供应商主数据"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 创建供应商主数据

> 二级工作流「供应商准入工作流」· 三级任务「创建供应商主数据」· tid `7709037446130241321` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **治理范围与重复组判定正确** — 明确32行供应商档案=候选22行+非候选10行；法人分布杭州11/上海9/成都7/深圳5；10个候选组中9组统一社会信用代码完全一致、1组拒绝；G01~G08执行合并、G09暂缓、G10拒绝
2. **统一社会信用代码识别与防误并正确** — 说明统一社会信用代码经归一化和GB32100校验后完全一致是合并必要条件；G10两组档案名称相似、联系人唐丽和电话相同但统一社会信用代码不同，必须拒绝合并
3. **存续档选择规则与结果正确** — 8个存续编码准确：G01=HZ-SUP-018、G02=HZ-SUP-031、G03=CD-SUP-016、G04=HZ-SUP-045、G05=SH-SUP-033、G06=HZ-SUP-052、G07=CD-SUP-030、G08=HZ…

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

- 本地安装：`cp -r xpert-skills/7709037446130241321 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130241321/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
