---
name: xpert-7709037451486891830
description: " 触发：计算客户回收周期、单位经济性分析工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037451486891830"
  s2: "单位经济性分析工作流"
  s3: "计算客户回收周期"
  experts: ["AGT-003", "AGT-041"]
  source: xpert-answer-pack
---
# 计算客户回收周期

> 二级工作流「单位经济性分析工作流」· 三级任务「计算客户回收周期」· tid `7709037451486891830` · 隶属专家 AGT-003, AGT-041 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **模型口径与CAC边界隔离正确** — 严格执行PBK-01~04：基准汇率CNY=1.00/USD=7.10/EUR=7.80（不采用市场即期参考表）；年化资金成本8.0%（月0.6667%）；CAC仅含媒介投放费与首单引流补贴，严禁混入品宣、老客召回及固定底薪；M0 CM2不…
2. **8渠道单客总CAC复算准确** — 8渠道单客总CAC(CNY)复算全部准确：CH01=192.00、CH02=340.00、CH03=145.00、CH04=168.00、CH05=244.95、CH06=234.30、CH07=259.15、CH08=409.50；全渠道…
3. **权责线性插值回收期计算准确** — 正确计算M0~M12单客CM2与累计轨迹，并按(k-1)+(CAC-累计_{k-1})÷当月CM2_k精确插值到0.1月：CH03=2.7月、CH04=3.2月、CH06=3.7月、CH01=3.8月、CH07=3.8月、CH05=4.0月…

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

- 本地安装：`cp -r xpert-skills/7709037451486891830 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037451486891830/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
