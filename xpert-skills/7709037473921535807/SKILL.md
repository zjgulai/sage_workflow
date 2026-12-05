---
name: xpert-7709037473921535807
description: " 触发：评估舆情影响等级、舆情与危机沟通工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037473921535807"
  s2: "舆情与危机沟通工作流"
  s3: "评估舆情影响等级"
  experts: ["AGT-029", "AGT-043"]
  source: xpert-answer-pack
---
# 评估舆情影响等级

> 二级工作流「舆情与危机沟通工作流」· 三级任务「评估舆情影响等级」· tid `7709037473921535807` · 隶属专家 AGT-029, AGT-043 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **评估模型口径与纯CNY边界正确** — 严格执行OPN-01四维权重（D1声量30/D2商业25/D3会员赔付30/D4敏感度15）、OPN-02全局门槛（≥50万I级）与OPN-03子事件分档（≥80 I级/[60,80) II级/[40,60) III级/<40 IV级）；全…
2. **公私域声量清洗去噪与D1复算准确** — 正确剔除POST-04（水军刷评）与POST-10（历史旧评搬运），统计有效帖15条；按有效最高单帖互动量、热榜位次/新增差评数、私域最高维权率与跨群外流算得D1得分：EP-01=30、EP-02=15、EP-03=15、EP-04=9、E…
3. **双店10日客流与联单GMV损失瀑布复算准确** — 精确计算SH-S01 10日损失281,561.18元（客流152,740.00+转化108,418.13+联单20,403.05）、CD-S01 10日损失127,441.88元（客流68,644.80+转化50,167.00+联单8,6…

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

- 本地安装：`cp -r xpert-skills/7709037473921535807 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037473921535807/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
