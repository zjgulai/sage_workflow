---
name: xpert-7709037484983062326
description: " 触发：识别重点媒体议题、媒体关系工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484983062326"
  s2: "媒体关系工作流"
  s3: "识别重点媒体议题"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 识别重点媒体议题

> 二级工作流「媒体关系工作流」· 三级任务「识别重点媒体议题」· tid `7709037484983062326` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件03 TOP-01~08为准：处理顺序=商业合作剔除→窗口/必填→互动量估算与换算→转载去重→议题归类→热度/趋势/评分/置信度→分级交付；信号窗口2025-11-03~12-02；对88条原始记录执行全流程
2. **商业合作与窗口剔除正确** — 商业合作4条（S-140/141/142/143，标题含【特约/赞助/推广/信息流/带货】）剔除并单独统计；窗口外3条（S-150 11-01、S-151 10-30、S-152 12-05）、缺日期待补全2条（S-160/S-161）不计…
3. **渠道归一与互动量换算正确** — 来源平台按附件05对照归一到5类渠道（媒体报道/小红书笔记/微博话题/母婴论坛/短视频）；等效分=原始互动量×渠道系数（媒体×10、小红书×0.1、微博×0.1、论坛×5、短视频×3）；缺失互动量1条（S-017）按同渠道中位数2810×0…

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

- 本地安装：`cp -r xpert-skills/7709037484983062326 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484983062326/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
