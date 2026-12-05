---
name: xpert-7709037446130323241
description: " 触发：归集可变经营成本、单位经济性分析工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037446130323241"
  s2: "单位经济性分析工作流"
  s3: "归集可变经营成本"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 归集可变经营成本

> 二级工作流「单位经济性分析工作流」· 三级任务「归集可变经营成本」· tid `7709037446130323241` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **32笔账目三分法归类与总账100%对平** — 严格将GL-01~GL-32划为直接可变成本20笔（9,376,531.50元）、混合成本6笔（总账1,325,000.00元，拆分可变666,500.00元+固定658,500.00元）、固定期间费用6笔（1,335,000.00元）；归…
2. **净COGS与不可售退货损毁互斥复算准确** — 依据VC-02从附件02复算：发出总COGS 5,930,140.00元扣除95%可售退货回库冲减388,445.50元与不可售转出99,700.00元，得净销售COGS=5,441,994.50元（GL-01常规3,720,119.50元…
3. **混合成本固变剥离与动因分摊精准** — 严格按附件03合同拆分GL-21~GL-26：外包客服固定底薪剔除247,500.00元（210,000+37,500），超基线计件归集89,400.00元（非抖四渠道63,000元折合0.90元/单；抖音26,400元）；云仓固定仓租剔除…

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

- 本地安装：`cp -r xpert-skills/7709037446130323241 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037446130323241/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
