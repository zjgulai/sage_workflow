---
name: xpert-7709037511327420214
description: "内部控制与审计工作流是「财务/内控」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖控制识别与矩阵维护、控制测试与缺陷评估、整改计划制定、整改效果验证与审计报告的全链路质量门禁。 触发：验证控制整改效果、内部控制与审计工作流、内审经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511327420214"
  s2: "内部控制与审计工作流"
  s3: "验证控制整改效果"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 验证控制整改效果

> 二级工作流「内部控制与审计工作流」· 三级任务「验证控制整改效果」· tid `7709037511327420214` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

内部控制与审计工作流是「财务/内控」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖控制识别与矩阵维护、控制测试与缺陷评估、整改计划制定、整改效果验证与审计报告的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **测试范围界定正确** — 按VT-01/附件01：6项控制点全部纳入（ITGC层ITGC-01/02/03+业务层BIZ-01/02/03）；测试窗=2026-03-02~03-31；排除上线日03-01数据、内部测试账号（U-TEST前缀）、员工内购单
2. **测试样本与总体确定** — 按VT-02：ITGC-01=52条全查、ITGC-02=36条全查；ITGC-03=56条（8接口×7条分层）、BIZ-01=50条、BIZ-02=48条、BIZ-03=50条分层随机抽样，置信度95%、可容忍偏差率5%；合计292条
3. **ITGC-01权限矩阵偏差判定** — 按VT-03①：偏差=权限项超角色权限矩阵/复核日期<2025-12-31/离职账号未回收；测试52条偏差2条（U-2209林悦价格运营专员越权「价格规则配置-生产」、U-2225赵琪离职未回收）→偏差率3.8%→基本有效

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

- 本地安装：`cp -r xpert-skills/7709037511327420214 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511327420214/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
