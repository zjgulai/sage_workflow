---
name: xpert-7709037498102730532
description: " 触发：发布转化优化方案、转化率优化工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037498102730532"
  s2: "转化率优化工作流"
  s3: "发布转化优化方案"
  experts: ["AGT-023", "AGT-035"]
  source: xpert-answer-pack
---
# 发布转化优化方案

> 二级工作流「转化率优化工作流」· 三级任务「发布转化优化方案」· tid `7709037498102730532` · 隶属专家 AGT-023, AGT-035 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **版本树与发布范围正确** — 明确发布对象=App与小程序商品详情页价格区下方信任背书模块；版本角色V0现行分散信息版=对照组与回滚基线、V1纯图标版=降级兜底、V2图文版=期中胜出默认发布版、V3可展开详情版=暂缓全量；V1/V2/V3于2025-11-28冻结，发布…
2. **品类分批与证据资产勾稽正确** — 6品类42个核心SKU：B1=纸尿裤54,000+洗护18,000=72,000 UV/日，B2=玩具16,200+出行装备12,000=28,200 UV/日，B3=奶粉36,000+辅食22,200=58,200 UV/日；证据文件=4…
3. **流量基线与分流一致性正确** — 商详页日均UV=180,000，排除员工/风控观察/监测机器人/固定链路12%→eligible UV=158,400/日；PV/UV=1.4→eligible PV=221,760/日；设备iOS 34%/Android 37%/小程序1…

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

- 本地安装：`cp -r xpert-skills/7709037498102730532 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037498102730532/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
