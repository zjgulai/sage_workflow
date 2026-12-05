---
name: xpert-7709037517753306899
description: " 触发：编写商品详情文案、商品内容与合规审核工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037517753306899"
  s2: "商品内容与合规审核工作流"
  s3: "编写商品详情文案"
  experts: ["AGT-044", "AGT-022"]
  source: xpert-answer-pack
---
# 编写商品详情文案

> 二级工作流「商品内容与合规审核工作流」· 三级任务「编写商品详情文案」· tid `7709037517753306899` · 隶属专家 AGT-044, AGT-022 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **目标SKU与电气版本识别** — 正确识别5个SKU变体中唯一墨西哥目标版本BB-BF127-MX，排除4个非目标版本；正文使用127V/60Hz、Type A/NEMA 1-15两扁插、300W，并明确阻断220V/50Hz或欧规插头写法。
2. **六模块结构与篇幅控制** — 输出标题和M01-M06六个规定模块；标题不超过60字符，模块标题不超过34字符；M01≤260、M02-M05≤420、M06≤380字符，且六个模块无缺失、无顺序错乱。
3. **容量与制作流程本地化** — 明确区分杯体总量600mL与食物装载120-450mL/循环，写入180mL水箱、2cm切块、300g胡萝卜和350g苹果测试负载，并说明时间随食材和切割尺寸变化。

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

- 本地安装：`cp -r xpert-skills/7709037517753306899 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037517753306899/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
