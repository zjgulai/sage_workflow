---
name: xpert-7709037421656510271
description: "客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。 触发：识别客户咨询意图、客户咨询处理工作流、客服专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037421656510271"
  s2: "客户咨询处理工作流"
  s3: "识别客户咨询意图"
  experts: ["AGT-036"]
  source: xpert-answer-pack
---
# 识别客户咨询意图

> 二级工作流「客户咨询处理工作流」· 三级任务「识别客户咨询意图」· tid `7709037421656510271` · 隶属专家 AGT-036 · 状态 ready

## 技能说明

客户咨询处理工作流是「客户服务与售后体验」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，从「客户咨询进入客服队列」启动，编排订单信息检索、咨询意图识别、规则匹配、答复生成与升级处理等原子Skill，交付「可审计的客户咨询处理记录与答复建议」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **8类意图体系与统计口径正确** — 完整列明I01商品与库存咨询、I02价格优惠与活动咨询、I03订单履约与物流、I04售后退换退款、I05质量安全与投诉升级、I06账户会员与发票、I07跨境关税与多语服务、I08门店服务与其他业务；默认优先级I05>I04>I07>I03>…
2. **72条主意图判定与分布正确** — 72条全部完成唯一主意图；分布为I01=10、I02=7、I03=12、I04=14、I05=8、I06=7、I07=9、I08=5，合计72；逐条判定与附件原文、订单事实和规则一致
3. **泰语/马来语/越南语原文优先与机翻纠错正确** — 正确识别23条机翻干扰，占31.944444%；至少覆盖否定误译SEA-001/045/032、SEA-029/023/003、SEA-041/038/024，条件句误译SEA-047/031/010，未拆封误译SEA-026/017/00…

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

- 本地安装：`cp -r xpert-skills/7709037421656510271 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037421656510271/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
