---
name: xpert-7709037367747661611
description: " 触发：识别重点媒体议题、媒体关系工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037367747661611"
  s2: "媒体关系工作流"
  s3: "识别重点媒体议题"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 识别重点媒体议题

> 二级工作流「媒体关系工作流」· 三级任务「识别重点媒体议题」· tid `7709037367747661611` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件03 ISS-01~08为准：处理顺序=商业合作剔除→窗口/必填→渠道归一→转载去重→议题映射→曝光估算→聚类评分→分级；监测窗口2025-11-15~11-21、上一窗口2025-11-08~11-14；对70条原始记录执行全流程
2. **商业合作与窗口剔除正确** — 商业合作5条（PR-201~205，标题含【特约/赞助/带货/信息流/广告】标识或标识=是）剔除并单独统计5条/149.0万曝光；窗口外4条中回捞稿2条（PR-211发布11-12、PR-212发布11-13，上期已统计）、窗口外其他2条（…
3. **转载去重与曝光口径正确** — 59条窗口内记录按标准化标题（去空格标点取前20字）去重：8条转载合并（PR-008/009/017/026/036/046/074/095），去重后原创51篇；转载曝光计入原创累计曝光，议题有效曝光=Σ去重后原创累计曝光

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

- 本地安装：`cp -r xpert-skills/7709037367747661611 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037367747661611/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
