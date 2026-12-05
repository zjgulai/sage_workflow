---
name: xpert-7709037523146166052
description: " 触发：识别商品违规类型、商品与内容治理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037523146166052"
  s2: "商品与内容治理工作流"
  s3: "识别商品违规类型"
  experts: ["AGT-045", "AGT-022"]
  source: xpert-answer-pack
---
# 识别商品违规类型

> 二级工作流「商品与内容治理工作流」· 三级任务「识别商品违规类型」· tid `7709037523146166052` · 隶属专家 AGT-045, AGT-022 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **违规类型体系完整且覆盖母婴特有类目** — 输出一级大类×二级细类类型树：一级6类（宣传合规/材质成分真实性/认证资质/禁限安全/知识产权/价格促销）、二级细类≥18个，含夸大宣传、虚假材质、认证造假、禁限售、侵权、价格违规等母婴特有子类，每类含判定要点
2. **多标签判定规范执行** — 40条线索逐条输出主标签（二级细类编码）+次标签（≤2个跨大类）+置信度（0-100）+结论（确认违规/疑似待复核/同案归并/排除误报）；主标签唯一；初筛标签与终判冲突显式裁决说明
3. **宣传合规类判定准确（A1~A5）** — L-01~L-07七案主标签全对：A1虚假宣传×2（L-01承重50kg/检测35kg、L-02虚构认证）、A2夸大宣传×1（L-03零负担）、A3绝对化用语×1（L-04最薄/第一）、A4医疗化功效宣称×2（L-05湿疹+皮肤科背书、L-…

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

- 本地安装：`cp -r xpert-skills/7709037523146166052 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037523146166052/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
