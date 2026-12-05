---
name: xpert-7709037455093468971
description: " 触发：监控技术服务恢复、技术服务与事件响应工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037455093468971"
  s2: "技术服务与事件响应工作流"
  s3: "监控技术服务恢复"
  experts: ["AGT-047", "AGT-049"]
  source: xpert-answer-pack
---
# 监控技术服务恢复

> 二级工作流「技术服务与事件响应工作流」· 三级任务「监控技术服务恢复」· tid `7709037455093468971` · 隶属专家 AGT-047, AGT-049 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控口径与SLO判定模型正确** — 准确引用REC-01~03：6小时观察期划分为阶段1(W01-W08)/阶段2(W09-W16)/阶段3(W17-W24)共24个15min窗；可用率=(总请求-失败请求)/总请求×100%；单窗达标须可用率、P99、期末积压三项同时满足各…
2. **96条15min恢复明细与达标率复算准确** — 正确从附件02与附件03重算全期达标窗数与达标率：SVC-PAY=23/24(95.8%)、SVC-OMS=20/24(83.3%)、SVC-MINI=20/24(83.3%)、SVC-INV=15/24(62.5%)；阶段3达标率：PAY…
3. **假恢复反弹与单窗毛刺边界识别准确** — 准确按REC-03区分假恢复反弹与单窗轻微毛刺：识别SVC-MINI(W08~W09/23:45~00:15，连败2窗且破红线)与SVC-INV(W11~W14/00:30~01:30，连败4窗且破红线)各发生1次假恢复反弹；将SVC-OM…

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

- 本地安装：`cp -r xpert-skills/7709037455093468971 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037455093468971/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
