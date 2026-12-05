---
name: xpert-7709037479513444138
description: " 触发：计算交易欺诈评分、交易反欺诈工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037479513444138"
  s2: "交易反欺诈工作流"
  s3: "计算交易欺诈评分"
  experts: ["AGT-050", "AGT-044"]
  source: xpert-answer-pack
---
# 计算交易欺诈评分

> 二级工作流「交易反欺诈工作流」· 三级任务「计算交易欺诈评分」· tid `7709037479513444138` · 隶属专家 AGT-050, AGT-044 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **四族20因子命中判定完整性** — 15笔交易全部执行20因子判定并输出命中明细；设备族D1~D5、行为族B1~B5、订单族O1~O5、历史族H1~H5逐项核对无遗漏
2. **设备族与行为族因子判定正确** — 设备族D1~D5与行为族B1~B5逐项判定：D4高风险设备库命中=TXN-0106/0109/0112共3笔（DV-RK-01/02/03，DV-RK-04库内未命中不误伤）、D1新设备首现12笔、D2绑定≥3共9笔、D3指纹变更9笔、D5…
3. **订单族与历史族因子判定正确** — 订单族O1~O5：O1金额≥均值×5命中10笔（U1004支付成功0笔O1不适用、TXN-0101/0102/0103/0110未达5倍不命中）、O2地址不一致13笔、O3仅TXN-2026-0109首单15000元命中、O4新绑支付12笔…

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

- 本地安装：`cp -r xpert-skills/7709037479513444138 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037479513444138/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
