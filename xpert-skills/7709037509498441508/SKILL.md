---
name: xpert-7709037509498441508
description: "零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。 触发：执行产品验收测试、零售产品需求与发布工作流、质量工程师"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037509498441508"
  s2: "零售产品需求与发布工作流"
  s3: "执行产品验收测试"
  experts: ["AGT-009", "AGT-006"]
  source: xpert-answer-pack
---
# 执行产品验收测试

> 二级工作流「零售产品需求与发布工作流」· 三级任务「执行产品验收测试」· tid `7709037509498441508` · 隶属专家 AGT-009, AGT-006 · 状态 ready

## 技能说明

零售产品需求与发布工作流是「产品管理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从业务需求分析、需求说明、开发跟踪、验收到发布的全链路，编排原子Skill并交付可追溯的产品交付物。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **用例执行统计正确** — 48条用例统计=通过42/失败4/阻塞2/未执行0；P0=16/16、P1=17/22、P2=9/10；类别分布券规则配置10/叠加与互斥10/门槛与金额计算10/发放链路9/核销与售后9全对
2. **缺陷清单完整性与分级统计** — 16条缺陷分级=致命0/严重3/一般10/轻微3；D-01/D-02/D-03严重均已修复且回归通过
3. **AT-01必过级门槛判定** — P0用例16/16通过→AT-01满足；P0失败/阻塞/未执行均为0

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

- 本地安装：`cp -r xpert-skills/7709037509498441508 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037509498441508/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
