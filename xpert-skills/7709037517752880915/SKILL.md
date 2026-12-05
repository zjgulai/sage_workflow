---
name: xpert-7709037517752880915
description: "零售数据治理工作流是「数据与分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖零售经营数据的标准定义、质量规则、血缘追踪、访问权限分配与审计整改的全周期治理。 触发：追踪数据血缘关系、零售数据治理工作流、数据治理专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037517752880915"
  s2: "零售数据治理工作流"
  s3: "追踪数据血缘关系"
  experts: ["AGT-045", "AGT-046"]
  source: xpert-answer-pack
---
# 追踪数据血缘关系

> 二级工作流「零售数据治理工作流」· 三级任务「追踪数据血缘关系」· tid `7709037517752880915` · 隶属专家 AGT-045, AGT-046 · 状态 ready

## 技能说明

零售数据治理工作流是「数据与分析」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖零售经营数据的标准定义、质量规则、血缘追踪、访问权限分配与审计整改的全周期治理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **迁移口径与订单闭合正确** — 明确并行期2026-01-12 00:00~2026-01-18 23:59、切换窗口2026-01-19 20:00~2026-01-20 06:00、OMS+WMS-LEG为物理真值、WMS-NG为影子系统；样本为18单/25行/52件…
2. **端到端血缘图完整且状态分布正确** — 覆盖20个节点/19条预期边；状态为正常9、断链5、错链4、未登记1；关键异常至少覆盖E-02/E-03/E-04/E-07/E-08/E-09/E-11/E-17/E-19
3. **字段映射覆盖度复算正确** — 6个接口共43个必需映射：已登记37（86.05%）、正确33（76.74%）、错链4、缺失6；接口正确率为订单下发75.00%、分配结果85.71%、出库回传62.50%、库存快照87.50%、退货入库83.33%、取消关闭66.67%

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

- 本地安装：`cp -r xpert-skills/7709037517752880915 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037517752880915/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
