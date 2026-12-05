---
name: xpert-7709037456608775999
description: "商品质量标准工作流是\"商品与货品\"域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品质量要求从法规映射、指标定义、阈值设定到发布与修订的全生命周期质量标准管理。 触发：识别商品质量风险、商品质量标准工作流、质量经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037456608775999"
  s2: "商品质量标准工作流"
  s3: "识别商品质量风险"
  experts: ["AGT-018"]
  source: xpert-answer-pack
---
# 识别商品质量风险

> 二级工作流「商品质量标准工作流」· 三级任务「识别商品质量风险」· tid `7709037456608775999` · 隶属专家 AGT-018 · 状态 ready

## 技能说明

商品质量标准工作流是"商品与货品"域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品质量要求从法规映射、指标定义、阈值设定到发布与修订的全生命周期质量标准管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估范围完整性** — 对附件01全部14家供应商逐一给出处置：12家纳入评估（存量在供10+候选导入2）+2家排除（SP-13已退出、SP-14暂停合作）
2. **来料不良率计算与分级** — 来料不良率=不合格批次数/来料批次数（窗口内汇总）；分级：≥5.0%高、3.0%~5.0%中、<3.0%低；来料记录月数<10个月记数据不足
3. **客诉率计算与口径** — 客诉率=质量类客诉件数合计/供货销量件数合计×100%；分级：≥0.80%高、0.40%~0.80%中、<0.40%低；非质量类客诉与质量退货不计入分子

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

- 本地安装：`cp -r xpert-skills/7709037456608775999 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037456608775999/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
