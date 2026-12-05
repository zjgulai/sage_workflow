---
name: xpert-7709037511326961462
description: "内部控制与审计工作流是「财务/内控」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖控制识别与矩阵维护、控制测试与缺陷评估、整改计划制定、整改效果验证与审计报告的全链路质量门禁。 触发：验证控制整改效果、内部控制与审计工作流、内审经理"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037511326961462"
  s2: "内部控制与审计工作流"
  s3: "验证控制整改效果"
  experts: ["AGT-005"]
  source: xpert-answer-pack
---
# 验证控制整改效果

> 二级工作流「内部控制与审计工作流」· 三级任务「验证控制整改效果」· tid `7709037511326961462` · 隶属专家 AGT-005 · 状态 ready

## 技能说明

内部控制与审计工作流是「财务/内控」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖控制识别与矩阵维护、控制测试与缺陷评估、整改计划制定、整改效果验证与审计报告的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **复核范围界定正确** — 按RT-01/附件01：上年度台账全部12项缺陷（DEF-01~12，重大2/重要5/一般5）纳入复核，无遗漏无新增；复核基准日2026-02-05；测试窗=各措施运行起始日~2026-01-31；管理层自验完成不替代复核结论
2. **测试方法与样本量确定** — 按RT-02：重大缺陷全查（DEF-01=42条、DEF-02=36条）；重要缺陷系统抽样n=25（DEF-03总体217/DEF-04总体186/DEF-05总体102/DEF-06总体64/DEF-07总体89）；一般缺陷随机抽样n=2…
3. **DEF-01付款三单匹配与双人复核判定** — 按RT-03：DEF-01偏差=三单不匹配/单据缺失且未拦截，或复核记录=无，或复核人=申请人；测试42条偏差0条（4条不匹配/缺失均已拦截退回）→偏差率0.0%→有效；重大×有效→残余风险中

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

- 本地安装：`cp -r xpert-skills/7709037511326961462 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037511326961462/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
