---
name: xpert-7709037477777248036
description: " 触发：设计直播互动机制、直播策划与排品工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037477777248036"
  s2: "直播策划与排品工作流"
  s3: "设计直播互动机制"
  experts: ["AGT-030", "AGT-033"]
  source: xpert-answer-pack
---
# 设计直播互动机制

> 二级工作流「直播策划与排品工作流」· 三级任务「设计直播互动机制」· tid `7709037477777248036` · 隶属专家 AGT-030, AGT-033 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **规则口径与边际毛利公式引用准确** — 准确遵循INT12-01~08：总预算硬上限<=¥65,000.00；平台满减分摊6.0%+基础扣点5.0%=11.0%（按双12大促直播价）；边际净毛利率=边际净毛利额÷双12大促直播价>=18.0%；单均免单摊销=M06总预算÷1,20…
2. **互动机制预算裁剪与硬上限核定准确** — 精确复算初设9项玩法总预算¥160,542.00（超上限¥95,542.00），全盘裁撤高套利冗余项M09（省¥15,000）并调优保留8项至核定总预算¥61,131.00<=¥65,000.00（M01=6,300/M02=9,520/M…
3. **阶梯赠品BOM、物流方式与1.10x库存校验准确** — 清晰区分单独寄送与随主品合包成本差异，完成三档及专项赠品替换：Tier1 GF-01(38元)→GF-02合包17.00元（并淘汰库存仅180件的GF-03与450件的GF-01）、Tier2 GF-04(73元)→GF-05合包38.00…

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

- 本地安装：`cp -r xpert-skills/7709037477777248036 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037477777248036/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
