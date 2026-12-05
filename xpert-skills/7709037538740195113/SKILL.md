---
name: xpert-7709037538740195113
description: " 触发：测算履约网络成本、履约网络规划工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037538740195113"
  s2: "履约网络规划工作流"
  s3: "测算履约网络成本"
  experts: ["AGT-020", "AGT-016"]
  source: xpert-answer-pack
---
# 测算履约网络成本

> 二级工作流「履约网络规划工作流」· 三级任务「测算履约网络成本」· tid `7709037538740195113` · 隶属专家 AGT-020, AGT-016 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **成本对象范围与原始事实索引完整性** — 正确识别本题范围为8个履约仓、2026-02和2026-03两个月份、16个仓月明细行；逐仓核对仓库编码、名称、区域、成本中心、正向订单、共享分摊基数、越库绕过订单、逆向订单和证据位置；原始成本明细共210行，其中直接归集208行、共享待分…
2. **七类成本拆账与四层级勾稽** — 正确拆分仓储租金、仓储人力、仓储设备折旧、运输干线、运输支线、末端配送、逆向物流七类成本，并汇总四层级：2026-03仓储1452000.00元、运输531500.00元、末端配送677408.00元、逆向物流173475.28元，合计28…
3. **共享折旧分摊口径与分摊边界判例** — 正确按物理经过华东共享分拣中心的正向订单分摊折旧池；2026-03折旧池186000.00元、分摊基数46300单、杭州分摊59455.72元、上海残差126544.28元、分摊勾稽差0.00元；明确杭州300单紧急越库订单和逆向订单不得进…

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

- 本地安装：`cp -r xpert-skills/7709037538740195113 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037538740195113/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
