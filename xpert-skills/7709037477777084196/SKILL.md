---
name: xpert-7709037477777084196
description: "商品下架与召回协同工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品因质量、安全、合规或商业原因下架时的风险评估、审批申请、渠道协同执行与客户处置跟踪的全链路管理。 触发：跟踪受影响客户处置、商品下架与召回协同工作流、客服运营主管"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477777084196"
  s2: "商品下架与召回协同工作流"
  s3: "跟踪受影响客户处置"
  experts: ["AGT-020", "AGT-017"]
  source: xpert-answer-pack
---
# 跟踪受影响客户处置

> 二级工作流「商品下架与召回协同工作流」· 三级任务「跟踪受影响客户处置」· tid `7709037477777084196` · 隶属专家 AGT-020, AGT-017 · 状态 ready

## 技能说明

商品下架与召回协同工作流是「商品与货品」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖商品因质量、安全、合规或商业原因下架时的风险评估、审批申请、渠道协同执行与客户处置跟踪的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **优先级派生正确** — 按RR-01-V2：P0=Amazon EU+天猫国际/京东国际、P1=Amazon US/Shopify/TikTok、P2=ML/线下；件数≥3升一级，得P0=419/P1=603/P2=266
2. **通知覆盖统计** — 已通知1,211/通知异常41/未通知36，覆盖率94.0%（分母1,288），与附件04分渠道回执一致
3. **响应率分母正确** — 响应率=已响应741/需响应1,083=68.4%，分母=已通知1,211-平台已处置128（不含平台自动退款单）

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

- 本地安装：`cp -r xpert-skills/7709037477777084196 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477777084196/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
