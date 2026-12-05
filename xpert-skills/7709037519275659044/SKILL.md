---
name: xpert-7709037519275659044
description: " 触发：配置客户召回触达、客户流失预警与召回工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519275659044"
  s2: "客户流失预警与召回工作流"
  s3: "配置客户召回触达"
  experts: ["AGT-034"]
  source: xpert-answer-pack
---
# 配置客户召回触达

> 二级工作流「客户流失预警与召回工作流」· 三级任务「配置客户召回触达」· tid `7709037519275659044` · 隶属专家 AGT-034 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **名单索引与属性完整性** — 正确识别召回名单240人（高风险90/中风险90/低风险60），逐客户建立风险等级、沉睡天数、历史消费金额、五项渠道资格标记、近30天领券次数、近7天触达次数、近30天分渠道触达次数、分渠道上次触达日与证据位置索引，无遗漏、无重复、无串项。
2. **分层触达渠道配置** — 正确按层级候选顺序判定主/辅渠道：高风险电话→短信→推送→社群→邮件、中风险短信→推送→社群→邮件、低风险推送→邮件→短信→社群；逐渠道判定资格（退订/活跃/在群/外呼/邮箱）与30天疲劳阈值（短信8/推送10/社群6/电话4/邮件6），取…
3. **触达频次与疲劳控制** — 正确执行疲劳度控制：近7天触达≥5的27人触发休眠减频（max(1,基础频次÷2)）；按客户级冷却（上次任意+高3/中5/低7天）与渠道级冷却（上次该渠道+渠道冷却天数）取max确定首触达日；窗口封顶可排次数INT((窗口结束-首触达日)÷…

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

- 本地安装：`cp -r xpert-skills/7709037519275659044 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519275659044/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
