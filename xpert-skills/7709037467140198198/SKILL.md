---
name: xpert-7709037467140198198
description: "交易异常处理工作流是「交易与支付」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单支付状态核验、交易异常识别、处理规则匹配与升级处置的全链路交易风控管理。 触发：匹配订单处理规则、交易异常处理工作流、订单分流专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467140198198"
  s2: "交易异常处理工作流"
  s3: "匹配订单处理规则"
  experts: ["AGT-040", "AGT-037"]
  source: xpert-answer-pack
---
# 匹配订单处理规则

> 二级工作流「交易异常处理工作流」· 三级任务「匹配订单处理规则」· tid `7709037467140198198` · 隶属专家 AGT-040, AGT-037 · 状态 ready

## 技能说明

交易异常处理工作流是「交易与支付」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖订单支付状态核验、交易异常识别、处理规则匹配与升级处置的全链路交易风控管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **48单全覆盖与首匹配优先级裁决准确** — 48笔订单（BF-US-1001~1048）无漏单无重复，严格按R01→R10首匹配优先级命中唯一规则：R01=6、R02=4、R03=5、R04=3、R05=4、R06=6、R07=4、R08=6、R09=7、R10=3
2. **跨表库存与大件特征关联准确** — 准确关联附件03判定是否大件与库存状态：BB-1000Pro全仓缺货(BF-US-1016/1017→OOS_ALL→R04)、FM-02主备仓不足(BF-US-1018→OOS_PRIMARY+备仓N→R04；BF-US-1004被R01…
3. **多字段边界条件判定准确** — 准确处理关键边界单：BF-US-1034（TikTok直播件数=4<=4命中R08）vs BF-US-1039（件数=5>4落入R09）；BF-US-1014(AK大件)/BF-US-1015(HI大件)命中R03 vs BF-US-104…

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

- 本地安装：`cp -r xpert-skills/7709037467140198198 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467140198198/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
