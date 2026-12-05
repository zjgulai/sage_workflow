---
name: xpert-7709037398815149843
description: " 触发：定义品牌目标受众、品牌定位与传播规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037398815149843"
  s2: "品牌定位与传播规划工作流"
  s3: "定义品牌目标受众"
  experts: ["AGT-029"]
  source: xpert-answer-pack
---
# 定义品牌目标受众

> 二级工作流「品牌定位与传播规划工作流」· 三级任务「定义品牌目标受众」· tid `7709037398815149843` · 隶属专家 AGT-029 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **人口基盘范围与细胞索引完整性** — 正确识别120个人口细胞，结构为5个生命周期层×4个城市线级×3档消费力×2类主购角色；逐细胞核对TAM人口、样本数、快照日和证据位置，无遗漏、无重复、无串项。
2. **互斥穷尽的目标受众分层** — 严格按规则形成6个目标受众层：孕晚期备货准宝妈369.00万人、产后0-3月龄新手宝妈290.40万人、4-12月龄高频护理宝妈765.40万人、13-24月龄学步期宝妈907.20万人、25-36月龄如厕训练宝妈893.80万人、0-3岁…
3. **年龄、城市线级与消费力画像量化** — 逐层输出平均年龄、一线/新一线/二线/三线及以下占比、高/中高/大众消费力占比，并使用TAM人口加权；城市线级四项占比合计=1，消费力三项占比合计=1。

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

- 本地安装：`cp -r xpert-skills/7709037398815149843 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037398815149843/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
