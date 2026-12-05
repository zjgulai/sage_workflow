---
name: xpert-7709037519274299172
description: " 触发：核验活动价格门槛、平台活动运营工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037519274299172"
  s2: "平台活动运营工作流"
  s3: "核验活动价格门槛"
  experts: ["AGT-026", "AGT-032"]
  source: xpert-answer-pack
---
# 核验活动价格门槛

> 二级工作流「平台活动运营工作流」· 三级任务「核验活动价格门槛」· tid `7709037519274299172` · 隶属专家 AGT-026, AGT-032 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **核验范围与申报台账完整性** — 正确识别核验期2026双12（活动期2026-12-10至2026-12-12）、核验基准日2026-11-24、近30天成交价窗口2026-11-10至2026-11-24、申报截止2026-11-30，覆盖36个SKU×天猫/京东/抖音…
2. **8项价格核验口径执行** — 正确执行K1-K8口径：K1活动价≤近30天最低成交价；K2活动价≤吊牌价×平台折扣率上限（天猫0.80/京东0.85/抖音0.90）；K3参与满减时满减前到手价（活动价-店铺券-平台券-赠品折算，不含满减分摊）≥单品门槛价（天猫/京东10…
3. **逐单元判定与违规类型识别** — 对108个核验单元逐一输出综合判定（通过/不通过）与违规类型拼接：判不通过单元37个、判通过71个；单元可同时命中多项违规（如MD-FML-03天猫命中K1+K2、MD-DIA-02抖音命中K5+K7）；设计判例须精确命中：MD-FML-0…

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

- 本地安装：`cp -r xpert-skills/7709037519274299172 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037519274299172/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
