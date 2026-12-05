---
name: xpert-7709037500568653611
description: "客户投诉处理工作流是「客户体验与售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖投诉受理、事实核验、方案制定、赔付审批与根因改进的全链路质量门禁。 触发：核验客户投诉事实、客户投诉处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037500568653611"
  s2: "客户投诉处理工作流"
  s3: "核验客户投诉事实"
  experts: ["AGT-037"]
  source: xpert-answer-pack
---
# 核验客户投诉事实

> 二级工作流「客户投诉处理工作流」· 三级任务「核验客户投诉事实」· tid `7709037500568653611` · 隶属专家 AGT-037 · 状态 ready

## 技能说明

客户投诉处理工作流是「客户体验与售后服务」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖投诉受理、事实核验、方案制定、赔付审批与根因改进的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **诉求点核验覆盖完整** — 对附件02全部55个诉求点逐一给出核验结论，无遗漏、无重复、无凭空新增；明细行数=55且与工单汇总的诉求点数一致
2. **四级判定口径正确** — 每个诉求点判定∈{属实,部分属实,不属实,证据不足}，判定逻辑符合附件01 V-02：如GD-012物流延误签收+4天>3天容差判属实、GD-027延误恰+3天判不属实、GD-014在途恰6天判不属实、GD-002在途7天判部分属实
3. **证据引用可回溯** — 每个诉求点写明关键证据（来源附件+字段，如“附件03物流状态=运输中”“附件04批次检测=异常SKU=MF-2S”“附件04参数实测承重15kg≠页面20kg”），不得仅写“查无此证”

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

- 本地安装：`cp -r xpert-skills/7709037500568653611 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037500568653611/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
