---
name: xpert-7709037470616932137
description: " 触发：跟踪技术根因整改、技术服务与事件响应工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037470616932137"
  s2: "技术服务与事件响应工作流"
  s3: "跟踪技术根因整改"
  experts: ["AGT-047", "AGT-049"]
  source: xpert-answer-pack
---
# 跟踪技术根因整改

> 二级工作流「技术服务与事件响应工作流」· 三级任务「跟踪技术根因整改」· tid `7709037470616932137` · 隶属专家 AGT-047, AGT-049 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **跨境CAPA审计口径与汇率基准正确** — 正确引用CAPA-AUD-01~09口径：审计基准日2026-01-10、USD主口径、锚定汇率USD/CNY=7.10/EUR/CNY=7.80/MXN/CNY=0.41、默认SLA（P1=14天/P2=30天/P3=45天）及仅正式延期…
2. **五道闭环门禁(G1~G5)与测试门槛执行准确** — 逐项核验G1治本（P1/高风险禁止治标）、G2五类证据哈希与合规零残留+DPO签批、G3非Mock最新沙箱混沌测试达标（限流≥99.5%/汇率与脱敏100%/幂等100%）、G4跨渠道全量同步、G5无关闭后复发
3. **闭环率核算与假闭环退回识别准确** — 正确核算出自报已关闭11项（68.8%）、审计有效闭环7项（43.8%，含按期5项/逾期2项）、待验收核准1项（CAPA-XB-16）、合计达标闭环8项（50.0%）；拦截4项假闭环退回（CAPA-XB-02/06/10/14，占自报已关闭…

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

- 本地安装：`cp -r xpert-skills/7709037470616932137 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037470616932137/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
