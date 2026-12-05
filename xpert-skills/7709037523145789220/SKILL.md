---
name: xpert-7709037523145789220
description: " 触发：核销客户回款记录、销售订单与回款工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523145789220"
  s2: "销售订单与回款工作流"
  s3: "核销客户回款记录"
  experts: ["AGT-025", "AGT-040"]
  source: xpert-answer-pack
---
# 核销客户回款记录

> 二级工作流「销售订单与回款工作流」· 三级任务「核销客户回款记录」· tid `7709037523145789220` · 隶属专家 AGT-025, AGT-040 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **到账匹配与归集正确性** — 27笔到账逐笔完成匹配：24笔核销、1笔待查（BK-2510-1011深圳跨境贸易¥25,000）、2笔预收（WX-2510-3005¥5,000、CASH-2510-4004¥8,000）；匹配依据含附言订单号/发票号与付款人户名归一化
2. **多对一与一对多归集** — 多对一：BK-2510-1002¥97,900核销川渝AR-2026-004/005/006三单（45,600+29,800+22,500=97,900）；一对多：AR-2026-021由对公¥50,000+微信¥44,500核销¥94,5…
3. **部分回款处理** — AR-2026-009北方母婴应收¥58,300仅支付宝到账¥30,000：核销¥30,000、期末余额¥28,300保留应收继续账龄；AR-2026-021/008分笔到账累计核销至清零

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

- 本地安装：`cp -r xpert-skills/7709037523145789220 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523145789220/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
