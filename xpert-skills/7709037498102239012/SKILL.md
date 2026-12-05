---
name: xpert-7709037498102239012
description: "消费者与数据合规工作流是「消费者权益与数据合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖个人信息处理活动识别、用户授权核验、数据合规证据记录、数据主体请求响应与跨境传输合规的全链路治理。 触发：核验用户授权状态、消费者与数据合规工作流、营销运营合规专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498102239012"
  s2: "消费者与数据合规工作流"
  s3: "核验用户授权状态"
  experts: ["AGT-044", "AGT-043"]
  source: xpert-answer-pack
---
# 核验用户授权状态

> 二级工作流「消费者与数据合规工作流」· 三级任务「核验用户授权状态」· tid `7709037498102239012` · 隶属专家 AGT-044, AGT-043 · 状态 ready

## 技能说明

消费者与数据合规工作流是「消费者权益与数据合规」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖个人信息处理活动识别、用户授权核验、数据合规证据记录、数据主体请求响应与跨境传输合规的全链路治理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验全集与关联完整** — 以会员主台账130条为唯一全集完成逐户三渠道判定，会员ID正确关联渠道侧名单与事件流水；识别附件02孤儿名单6条不计入分母
2. **事件优先与分级执行** — 命中附件03生效中/处理中事件即禁达：客服投诉3+法务函2+监护人来函2→全渠道禁达；短信STOP 8→短信禁达、推送关闭3→推送禁达、拒收登记1→包裹卡禁达；已结案2条不阻断
3. **台账滞后方向判定** — 台账同意但渠道侧已退订STOP/用户已关闭/无落地记录→对应渠道禁达并标记台账滞后需回写，合计13条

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

- 本地安装：`cp -r xpert-skills/7709037498102239012 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498102239012/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
