---
name: xpert-7709037494033059620
description: "客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。 触发：构建客户流失特征、客户流失预警与召回工作流、CRM运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494033059620"
  s2: "客户流失预警与召回工作流"
  s3: "构建客户流失特征"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 构建客户流失特征

> 二级工作流「客户流失预警与召回工作流」· 三级任务「构建客户流失特征」· tid `7709037494033059620` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

客户流失预警与召回工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖沉睡客户识别、流失特征构建、分层预警、召回触达、增量评估与方案迭代的全链路质量门禁。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **会员级流失特征完整且口径正确** — 24家会员均须输出R/F/M/客单价/复购间隔/RFM评分/品类偏好/渠道覆盖/触达特征共20余项；窗口特征限2025-12-01~2026-11-30含首尾，复购间隔回看全量台账
2. **RFM与复购周期计算正确** — R=冻结日-最近有效订单日；F/M限窗口内有效订单；客单价=M/F（F=0不计算）；平均复购间隔=(末-首有效订单日)/(有效单数-1)，有效单<2笔不计算
3. **品类偏好特征正确** — 8品类窗口内有效金额矩阵；主品类=唯一最大金额品类；品类种数=金额>0品类数；集中度=主品类金额/M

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

- 本地安装：`cp -r xpert-skills/7709037494033059620 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494033059620/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
