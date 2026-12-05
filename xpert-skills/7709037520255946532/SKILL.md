---
name: xpert-7709037520255946532
description: " 触发：生成商品下架清单、商品下架与召回协同工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037520255946532"
  s2: "商品下架与召回协同工作流"
  s3: "生成商品下架清单"
  experts: ["AGT-020", "AGT-017"]
  source: xpert-answer-pack
---
# 生成商品下架清单

> 二级工作流「商品下架与召回协同工作流」· 三级任务「生成商品下架清单」· tid `7709037520255946532` · 隶属专家 AGT-020, AGT-017 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **口径与范围正确** — 以附件02 GR-01~08为准：扫描基准日2026-01-15、全集=附件01在售SKU-01~SKU-24共24项、双触发=证照过期（到期日<基准日）+禁售清单2026-01版新增命中；处理顺序=全集圈定→证照效力判定→禁售命中映射→例…
2. **证照效力判定正确** — 按GR-02对24项SKU逐一到期日复算：过期4项（SKU-03到期2025-12-31、SKU-07到期2025-12-20、SKU-11到期2026-01-05、SKU-14到期2025-12-28）触发下架；临期3项（SKU-02到期…
3. **禁售命中与生效判定正确** — 附件03新增禁售4项命中5项SKU：立即生效3项（生效日≤基准日：SKU-15←BL-2601生效2026-01-10、SKU-19←BL-2602生效2026-01-12、SKU-22←BL-2603生效2026-01-05）；过渡期2项…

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

- 本地安装：`cp -r xpert-skills/7709037520255946532 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037520255946532/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
