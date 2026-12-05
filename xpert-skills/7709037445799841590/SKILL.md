---
name: xpert-7709037445799841590
description: "供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。 触发：创建供应商主数据、供应商准入工作流、供应商开发专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037445799841590"
  s2: "供应商准入工作流"
  s3: "创建供应商主数据"
  experts: ["AGT-014", "AGT-018"]
  source: xpert-answer-pack
---
# 创建供应商主数据

> 二级工作流「供应商准入工作流」· 三级任务「创建供应商主数据」· tid `7709037445799841590` · 隶属专家 AGT-014, AGT-018 · 状态 ready

## 技能说明

供应商准入工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「新供应商准入申请提交」启动，编排主数据建档、合规资质核验、准入结论判定与台账登记等原子Skill，交付「可审计的供应商主数据与准入结论」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **建档范围与结论正确** — 明确本题为杭州初棉云织科技有限公司全新供应商单建；结论为创建成功、2025-12-04 17:00生效、采购可用；付款仅启用主账户；不得混入集团多法人合并、冲突字段仲裁或历史迁移
2. **编码规则与流水分配正确** — 分配并解码BB-SUP-HZ-TX-2025-0189：BB品牌主体、SUP供应商对象、HZ杭州、TX婴童纺织品、2025建档年份、0189全局流水；存量最大流水0188，全局递增且不重置不回收
3. **六要素覆盖与字段完整性正确** — 48字段按A基础10/B联系8/C财务9/D资质7/E合作8/F评级6覆盖；43必填最终43/43通过；5可选中3已填、2允许空缺；已填46/48=95.8%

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

- 本地安装：`cp -r xpert-skills/7709037445799841590 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037445799841590/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
