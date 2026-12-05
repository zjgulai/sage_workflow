---
name: xpert-7709037487876149055
description: "采购订单管理工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖采购需求确认、订单创建、审批提交、供应商确认、到货跟踪与订单关闭的全生命周期管理。 触发：关闭采购订单、采购订单管理工作流、采购专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037487876149055"
  s2: "采购订单管理工作流"
  s3: "关闭采购订单"
  experts: ["AGT-015"]
  source: xpert-answer-pack
---
# 关闭采购订单

> 二级工作流「采购订单管理工作流」· 三级任务「关闭采购订单」· tid `7709037487876149055` · 隶属专家 AGT-015 · 状态 ready

## 技能说明

采购订单管理工作流是「采购与供应链」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖采购需求确认、订单创建、审批提交、供应商确认、到货跟踪与订单关闭的全生命周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **数据范围与PO状态盘点完整** — 覆盖18张PO和36条验收事件；当前状态分布必须为到货完成5、部分到货7、延期欠交5、质量冻结1；剩余量分档必须为已清零5、尾差量6、大额剩余7。
2. **到货与剩余量复算准确** — 逐PO用验收事件SUMIFS复算累计到货；剩余数量=订购数量-累计到货；订单金额487,420.00元=到货金额380,233.00元+剩余金额107,187.00元，勾稽差0.00元。
3. **覆盖周数与库存阈值判定正确** — 覆盖周数=(现有库存+其他在途)/周均需求；分布必须为覆盖充足13、覆盖达标2、覆盖不足3；PO-260916与PO-260917因覆盖不足阻断关闭。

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

- 本地安装：`cp -r xpert-skills/7709037487876149055 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037487876149055/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
