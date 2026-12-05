---
name: xpert-7709037494034108196
description: " 触发：评估客户影响程度、客户投诉处理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037494034108196"
  s2: "客户投诉处理工作流"
  s3: "评估客户影响程度"
  experts: ["AGT-037"]
  source: xpert-answer-pack
---
# 评估客户影响程度

> 二级工作流「客户投诉处理工作流」· 三级任务「评估客户影响程度」· tid `7709037494034108196` · 隶属专家 AGT-037 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **投诉聚类执行正确** — 75笔工单按聚合键（品类×问题大类×批次桶）聚合得11个聚集簇（67笔）+7个散单组（8笔）；簇编号CL-01~CL-11顺序正确（笔数降序→品类固定序→批次桶升序）；边界判例正确：CL-11恰3笔成簇、散单组均<3笔不成簇
2. **影响评分F1~F5计算正确** — 逐簇F1~F5分项与总分与golden一致：抽查≥5簇分项正确（如CL-01=89：F1=24/F2=20/F3=15/F4=20/F5=10；CL-10=36：F1=12/F2=8/F3=6/F4=8/F5=2）；F5占比口径=簇内VIP…
3. **影响等级判定正确（含安全一票否决）** — 安全类簇CL-04(55)/CL-06(62)/CL-10(36)一票否决→重大（不论评分）；非安全簇按分档：CL-01=89重大、CL-02=68高、CL-03=60高（恰=60分界）、CL-05=58中、CL-07=54中、CL-08=…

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

- 本地安装：`cp -r xpert-skills/7709037494034108196 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037494034108196/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
