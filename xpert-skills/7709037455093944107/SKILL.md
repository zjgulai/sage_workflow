---
name: xpert-7709037455093944107
description: " 触发：提交内容发布审核、商业内容审编发布工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037455093944107"
  s2: "商业内容审编发布工作流"
  s3: "提交内容发布审核"
  experts: ["AGT-030", "AGT-031"]
  source: xpert-answer-pack
---
# 提交内容发布审核

> 二级工作流「商业内容审编发布工作流」· 三级任务「提交内容发布审核」· tid `7709037455093944107` · 隶属专家 AGT-030, AGT-031 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **报备口径与范围正确** — 以附件02 REP-01~08为准：判定顺序=通道归属→时限核验→材料核验→资质额度核验→四档判定→路由整合；报备提交基准日2025-12-04；缓冲工作日=提交日次日（含）至发布日（含）工作日数；高峰窗口12-08~12-12发布+1工作…
2. **通道归属判定正确** — 30条按发布平台定报备通道：蒲公英（小红书）14条、星图（抖音）10条、磁力聚星（快手）4条、微任务（微博）2条；识别一稿多发关联2组（KOL-05↔KOL-17、KOL-09↔KOL-21）须逐平台独立报备
3. **报备时限核验正确** — 逐条算缓冲工作日（12-05=1、12-08=2、12-09=3、12-10=4、12-11=5、12-12=6、12-15=7、12-18=10、12-22=12等）并对照通道要求（蒲公英3/高峰4，其余2/高峰3）：时限达标24条、不足…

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

- 本地安装：`cp -r xpert-skills/7709037455093944107 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037455093944107/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
