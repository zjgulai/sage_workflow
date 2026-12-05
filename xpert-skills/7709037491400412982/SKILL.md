---
name: xpert-7709037491400412982
description: "内部控制与审计工作流是「财务/审计」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内部控制识别、控制测试、缺陷整改跟踪与审计证据管理的全链路质量门禁。 触发：识别零售关键控制、内部控制与审计工作流、内部审计经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037491400412982"
  s2: "内部控制与审计工作流"
  s3: "识别零售关键控制"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 识别零售关键控制

> 二级工作流「内部控制与审计工作流」· 三级任务「识别零售关键控制」· tid `7709037491400412982` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

内部控制与审计工作流是「财务/审计」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖内部控制识别、控制测试、缺陷整改跟踪与审计证据管理的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **45个控制点三档分类完整执行** — 对附件02全部45个控制点逐一判定关键控制24项/辅助控制18项/一般控制3项，三档清单完整无遗漏；关键控制分布为域A报关P1六项（DC-01~06）+P2两项（IC-02/IC-05）、域B收汇P3四项（FX-01/03/04/06）+P…
2. **KC-R02判定矩阵正确应用** — 高风险流程（P1/P3/P7）频率∈{实时,按单,日}为候选；中风险流程（P2/P4/P5/P8）须频率达标且金额阈值≠"—"；低风险P6全部一般。关键中风险判定恰为8项：IC-02/IC-05、FP-01/FP-03/FP-05、TP-0…
3. **KC-R03重要断言门槛识别** — 识别FX-07外币账户日终余额与银行对账单核对（P3高风险+日频形式达标，但仅覆盖一般断言"列报"）与XS-06境外数据访问日志每日归档核对（P8中风险+日频+阈值达标，但仅覆盖一般断言"列报"）为2项由KC-R03降级的控制点，均判辅助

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

- 本地安装：`cp -r xpert-skills/7709037491400412982 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037491400412982/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
