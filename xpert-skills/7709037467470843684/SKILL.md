---
name: xpert-7709037467470843684
description: " 触发：记录订单异常原因、交易异常处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467470843684"
  s2: "交易异常处理工作流"
  s3: "记录订单异常原因"
  experts: ["AGT-040", "AGT-037"]
  source: xpert-answer-pack
---
# 记录订单异常原因

> 二级工作流「交易异常处理工作流」· 三级任务「记录订单异常原因」· tid `7709037467470843684` · 隶属专家 AGT-040, AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三级根因编码体系与范围口径准确** — 准确核算双12国内5渠道54笔异常订单，全口径影响GMV=¥49,466（CNY），并100%映射至附件04的5大类15个标准三级编码（PAY/INV/ADR/LCL/PRM），无非标自由文本替代
2. **自报误码识别与三级分类纠偏准确** — 完整识别11笔自报误码单（误码率20.4%，涉及GMV ¥14,185），准确区分责任转嫁误报4笔（EXC-D12-006/025/035/046）、跨大类误报4笔（EXC-D12-021/036/043/052）、同大类错码3笔（EXC-…
3. **证据链完整性核验与强制挂起准确** — 严格按REC-04必备证据矩阵（含PAY-01-01免异常截屏例外）核验54笔订单，准确识别9笔缺证据挂起单（挂起率16.7%，GMV ¥7,482：EXC-D12-007/011/017/021/026/031/037/046/052），…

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

- 本地安装：`cp -r xpert-skills/7709037467470843684 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467470843684/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
