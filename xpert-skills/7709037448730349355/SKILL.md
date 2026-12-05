---
name: xpert-7709037448730349355
description: "零售损耗与防损工作流是「供应链与仓储」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖损耗监控、根因分析、防损措施制定与效果追踪的全链路管理。 触发：识别异常退款行为、零售损耗与防损工作流、风控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037448730349355"
  s2: "零售损耗与防损工作流"
  s3: "识别异常退款行为"
  experts: ["AGT-017", "AGT-018"]
  source: xpert-answer-pack
---
# 识别异常退款行为

> 二级工作流「零售损耗与防损工作流」· 三级任务「识别异常退款行为」· tid `7709037448730349355` · 隶属专家 AGT-017, AGT-018 · 状态 ready

## 技能说明

零售损耗与防损工作流是「供应链与仓储」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖损耗监控、根因分析、防损措施制定与效果追踪的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **单笔级规则判定完整且口径正确** — 64条退款申请须逐笔判定有效标记与O1~O4命中；有效59条、窗口外排除2条、状态排除3条；O1=3、O2=8、O3=7、O4=1，信号命中合计19次
2. **异常单归并与信号统计正确** — 至少命中1个单笔信号的异常退款单须归并为12笔；O1~O4命中次数合计19次且各信号计数正确
3. **客户级多维识别复算正确** — 20名客户须完成C1退款率、C2有效笔数、C3无理由占比三维判定；命中合计14次（C1=4、C2=3、C3=7），命中客户10名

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

- 本地安装：`cp -r xpert-skills/7709037448730349355 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037448730349355/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
