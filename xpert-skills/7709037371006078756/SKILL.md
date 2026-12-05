---
name: xpert-7709037371006078756
description: "客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。 触发：整合客户行为数据、客户分层与画像工作流、CDP数据运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037371006078756"
  s2: "客户分层与画像工作流"
  s3: "整合客户行为数据"
  experts: ["AGT-034", "AGT-006"]
  source: xpert-answer-pack
---
# 整合客户行为数据

> 二级工作流「客户分层与画像工作流」· 三级任务「整合客户行为数据」· tid `7709037371006078756` · 隶属专家 AGT-034, AGT-006 · 状态 ready

## 技能说明

客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **窗口过滤与三类时间口径换算正确** — 按BD-001/002/008完成窗口过滤与时间换算：有效窗口=2025-09-01~09-30北京时间；剔除共12条=交易5（天猫测试1+天猫窗口外1+抖音UTC越界1+京东支付10-01账期9-30越界1+私域测试1）+浏览3（窗口外2…
2. **ID匹配优先级与冲突判定正确** — 按BD-003/004/005以附件05客户ID映射为唯一权威：冲突20条=DEV-CF01浏览14（MB-0055/MB-0056共享设备）+共享手机号13900005678交易5+客服1（MB-0021/MB-0034共用收货号）；渠道…
3. **去重规则执行正确** — 按BD-006：交易同渠道+同订单号去重6（支付回调重复）、浏览同用户标识+类型+SKU+同自然日去重5、POS同小票号去重2，合计13；客服不去重；跨来源不去重；保留时间最早1条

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

- 本地安装：`cp -r xpert-skills/7709037371006078756 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037371006078756/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
