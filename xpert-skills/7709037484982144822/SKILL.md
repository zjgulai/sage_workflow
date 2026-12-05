---
name: xpert-7709037484982144822
description: " 触发：记录技术事件证据、技术服务与事件响应工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037484982144822"
  s2: "技术服务与事件响应工作流"
  s3: "记录技术事件证据"
  experts: ["AGT-047", "AGT-049"]
  source: xpert-answer-pack
---
# 记录技术事件证据

> 二级工作流「技术服务与事件响应工作流」· 三级任务「记录技术事件证据」· tid `7709037484982144822` · 隶属专家 AGT-047, AGT-049 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **三时区毫秒对齐与NTP因果重排准确** — 正确将16个节点统一换算为UTC/PST/BJT（冬令时PST=UTC-8、BJT=UTC+8），按校正后UTC=原始转UTC-NTP偏移(ms)完成排序，识别EV-03(+420ms)与EV-05(-250ms)两个NTP偏差告警并标注两…
2. **六大类证据编目与固化通过率复算准确** — 覆盖C1~C6六大类共22项证据（17项P1必留+5项增补），按EVD-03（已固化+哈希一致+WORM已锁定）算得全量固化通过率17/22=77.3%、必留固化通过率13/17=76.5%，且分大类通过率（C1 80.0%/C2 100.…
3. **SHA-256哈希校验与缺失/部分缺失识别准确** — 正确计算已入库哈希命中率19/20=95.0%（及全量口径19/22=86.4%），准确识别E-011期望与归档SHA-256不一致触发P0防篡改告警，识别E-014/E-017为未提交、E-003/E-019为部分缺失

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

- 本地安装：`cp -r xpert-skills/7709037484982144822 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037484982144822/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
