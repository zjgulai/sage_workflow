---
name: xpert-7709037464602611498
description: "门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。 触发：解析门店促销规则、门店促销执行工作流、促销执行专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037464602611498"
  s2: "门店促销执行工作流"
  s3: "解析门店促销规则"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 解析门店促销规则

> 二级工作流「门店促销执行工作流」· 三级任务「解析门店促销规则」· tid `7709037464602611498` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **条款全覆盖解析完整（M-01~16→原子参数）** — M-01~16全部条款被解析为可执行参数，时间窗/门店范围/等级倍率/日封顶/基数/品类排除/券交互/分摊/取整/封顶/退款/复核/报送逐项独立
2. **会员等级倍率与日封顶参数正确** — T1棉苗2倍/1000分、T2棉芽3倍/1500分、T3棉花4倍/2000分、T4棉朵黑金5倍/3000分；倍率为总倍率含基础1倍；等级取支付成功时刻；同会员同日按支付顺序累计封顶（含奶粉限1倍与禁忌券1倍入账）
3. **积分基数与特殊品类排除正确** — 积分基数=商品行券后实付；奶粉限1倍；清仓SKU、礼卡储值、运费、定金、赠品金额不计积分；清仓状态优先于品类配置，排除行不承担券分摊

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

- 本地安装：`cp -r xpert-skills/7709037464602611498 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037464602611498/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
