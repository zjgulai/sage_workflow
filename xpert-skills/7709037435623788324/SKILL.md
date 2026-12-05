---
name: xpert-7709037435623788324
description: "商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。 触发：识别商家异常经营、商家风险治理工作流、平台风控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037435623788324"
  s2: "商家风险治理工作流"
  s3: "识别商家异常经营"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 识别商家异常经营

> 二级工作流「商家风险治理工作流」· 三级任务「识别商家异常经营」· tid `7709037435623788324` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

商家风险治理工作流是「平台商家治理」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商家风险识别、等级测算、限制配置、证据核验与清退决策的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **实时监控范围与数据完整性正确** — 明确监控2026-11-11 00:00-11:59共12个小时级窗口、64家大促参与商家、768个商家-小时单元；类目分布16/14/12/12/10；交易入仓延迟42-108秒
2. **大促基线与动态阈值适用正确** — 正确使用大促基线预期订单=普通周同时段小时均单量×类目爆发系数×商家大促系数；动态订单阈值=MAX(1.70,MIN(2.45,2.45-0.28×LOG10(预期订单+1)))；设备/买家/券阈值叠加普通周分位数
3. **刷单指标识别正确** — 刷单分由订单放大35、设备集中35、买家覆盖过低20、激增且10分钟取消率≤2.5%加10构成；类型分≥55命中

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

- 本地安装：`cp -r xpert-skills/7709037435623788324 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037435623788324/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
