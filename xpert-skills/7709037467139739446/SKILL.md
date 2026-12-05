---
name: xpert-7709037467139739446
description: "会员体系与权益工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖会员等级规则配置、权益发放核验、积分账务对账、升级降级管理与会员生命周期运营的全流程，交付「可审计的会员权益发放结论与异常处置清单」。 触发：配置会员升级条件、会员体系与权益工作流、会员体系运营"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139739446"
  s2: "会员体系与权益工作流"
  s3: "配置会员升级条件"
  experts: ["AGT-034", "AGT-039"]
  source: xpert-answer-pack
---
# 配置会员升级条件

> 二级工作流「会员体系与权益工作流」· 三级任务「配置会员升级条件」· tid `7709037467139739446` · 隶属专家 AGT-034, AGT-039 · 状态 ready

## 技能说明

会员体系与权益工作流是「客户与增长」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖会员等级规则配置、权益发放核验、积分账务对账、升级降级管理与会员生命周期运营的全流程，交付「可审计的会员权益发放结论与异常处置清单」。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与窗口正确** — 以附件03/04/05为准：统计窗口=近12个完整自然月滚动窗口（基准日2025-12-15对应2024-12~2025-11）、生效2026-01-01、三维指标G/O/A字段化引用附件03唯一口径
2. **指标口径字段化完整** — G/O/A三指标各自声明：G含退单冲减(退款完成次日扣减)/赠品0元单不计/跨店合并/跨境折CNY；O按同会员×同自然日×同店铺合并计1笔/整退不计部分退计1笔/赠品不计/跨店同日分别计；A自然日去重/有效行为定义/跨店合并/退款不计
3. **组合规则正确且有比选** — 定稿UP-R1：G≥该级消费门槛为AND必要条件；W=0.50×min(G/Gt,1)+0.30×min(O/Ot,1)+0.20×min(A/At,1)≥0.900，r=min(指标/阈值,1)超额不累计，含端点；并对AND/OR/加权至…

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

- 本地安装：`cp -r xpert-skills/7709037467139739446 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139739446/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
