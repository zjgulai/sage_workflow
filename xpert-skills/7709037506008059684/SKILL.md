---
name: xpert-7709037506008059684
description: " 触发：评估目标市场竞争、目标市场进入工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037506008059684"
  s2: "目标市场进入工作流"
  s3: "评估目标市场竞争"
  experts: ["AGT-024"]
  source: xpert-answer-pack
---
# 评估目标市场竞争

> 二级工作流「目标市场进入工作流」· 三级任务「评估目标市场竞争」· tid `7709037506008059684` · 隶属专家 AGT-024 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 CB-01~08为准：竞品快照采集基准日2026-02-10、全集=附件01头部品牌8个（B-01~B-08）、三维=成分/价格/渠道、对标品类=婴儿洗发沐浴露二合一主力SKU、价格归一=零售价÷规格×100得IDR/100ml…
2. **成分评分与分档正确** — 按CB-02对8品牌主力SKU逐项复算八项特征（BPOM+2/HALAL+3/低敏+1/无paraben+1/无SLS+1/无酒精+0.5/无矿油+0.5/天然占比≥80%+1，认证申请中不计分）：IS=B-01 6.5、B-02 6.0、…
3. **价格归一与分带正确** — 按CB-03逐SKU复算归一单价IDR/100ml：B-01 6,500（19,500÷300ml×100）、B-02 8,000、B-03 12,250、B-04 16,000、B-05 4,900、B-06 5,500、B-07 59,…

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

- 本地安装：`cp -r xpert-skills/7709037506008059684 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037506008059684/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
