---
name: xpert-7709037534776577833
description: " 触发：比较承运商服务报价、承运商管理工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037534776577833"
  s2: "承运商管理工作流"
  s3: "比较承运商服务报价"
  experts: ["AGT-019", "AGT-020"]
  source: xpert-answer-pack
---
# 比较承运商服务报价

> 二级工作流「承运商管理工作流」· 三级任务「比较承运商服务报价」· tid `7709037534776577833` · 隶属专家 AGT-019, AGT-020 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **报价参数完整提取与统一口径** — 完整提取5家承运商11个报价维度（首重续重/体积重系数/燃油/偏远/冷链/揽收/退货/最低消费/SLA/赔付上限/账期），统一到附件05口径后再测算；620条线路报价+5家参数全部纳入；偏远清单按各家自定执行；体积重系数6000/5000两…
2. **计费重判定与基础运费复算** — 计费重=max(实重,体积cm³÷系数)；续重段数=向上取整(计费重-1)；基础运费=首重+段数×续重，逐线路复算
3. **附加费体系复算** — 燃油=ROUND(基础×率,2)；偏远=省∈该承运商清单?ROUND(基础×偏远率,2):0；冷链=冷链画像?冷链费:0；揽收=每票固定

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

- 本地安装：`cp -r xpert-skills/7709037534776577833 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037534776577833/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
