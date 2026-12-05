---
name: xpert-7709037488169717540
description: "客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。 触发：整合客户行为数据、客户分层与画像工作流、CDP数据运营专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488169717540"
  s2: "客户分层与画像工作流"
  s3: "整合客户行为数据"
  experts: ["AGT-034", "AGT-006"]
  source: xpert-answer-pack
---
# 整合客户行为数据

> 二级工作流「客户分层与画像工作流」· 三级任务「整合客户行为数据」· tid `7709037488169717540` · 隶属专家 AGT-034, AGT-006 · 状态 ready

## 技能说明

客户分层与画像工作流是「客户运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖客户价值度量、分层规则、行为画像整合、层级迁移监控与分层运营动作的全周期管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **整合窗口与时间口径执行正确** — 按PD-01/02完成窗口过滤与时间换算：窗口=2025-10-20~11-15北京时间；UTC判例=11-15 17:20→北京11-16越界剔除、10-19 16:40→北京10-20保留；支付时间口径=下单10-19支付10-20有效…
2. **刷量/测试/黄牛与超期剔除正确** — 按PD-07/08执行：DY-BOT-77一分钟点赞60次整组剔除、DEV-BOT1同SKU单日浏览22条整组剔除、CU-077手机号10分钟同SKU订单3笔黄牛剔除、测试标识剔除7条（订单2+浏览2+直播2+定金1）、超期尾款1笔剔除；剔…
3. **去重规则执行正确** — 按PD-06执行：订单同订单号ERP重传去重3条、浏览6条、客服1条、门店4条、直播60条、定金重复上报1条，合计75条；去重键=同来源/同标识/同事件类型/同SKU(无SKU则同对象)/同自然日，保留发生时间最早者，跨来源不去重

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

- 本地安装：`cp -r xpert-skills/7709037488169717540 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488169717540/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
