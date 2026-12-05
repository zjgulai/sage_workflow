---
name: xpert-7709037488291729206
description: " 触发：提交市场进入审批、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037488291729206"
  s2: "目标市场进入工作流"
  s3: "提交市场进入审批"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 提交市场进入审批

> 二级工作流「目标市场进入工作流」· 三级任务「提交市场进入审批」· tid `7709037488291729206` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与审批层级正确** — 以附件02 NE-01~08为准：申请类型=存量EU运营延伸的低风险增量审批（非新市场立项）；审批层级=跨境电商事业部VP级绿色通道（增量预算<€1,000k无需董事会）；增量预算上限=€600k；候选全集=附件01北欧五国；处理顺序=全集…
2. **市场评分计算正确** — 按NE-02四维权重（市场规模30%/渠道可达性25%/合规复用度25%/物流时效20%）对附件01子分复算：瑞典86.9、丹麦83.6、挪威75.9、芬兰74.3、冰岛50.6
3. **分批归属与门径正确** — 总分≥70→进入=瑞典/丹麦/挪威/芬兰四国；55-69观察档本期为空；<55→暂缓=冰岛50.6（12个月后复评）；Phase A=评分前二瑞典+丹麦（2026-05-01上市）；Phase B=挪威+芬兰（门径=Phase A满90天且…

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

- 本地安装：`cp -r xpert-skills/7709037488291729206 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037488291729206/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
