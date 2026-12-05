---
name: xpert-7709037425339240228
description: "门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。 触发：监控门店促销执行、门店促销执行工作流、促销监控专员"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037425339240228"
  s2: "门店促销执行工作流"
  s3: "监控门店促销执行"
  experts: ["AGT-026", "AGT-025"]
  source: xpert-answer-pack
---
# 监控门店促销执行

> 二级工作流「门店促销执行工作流」· 三级任务「监控门店促销执行」· tid `7709037425339240228` · 隶属专家 AGT-026, AGT-025 · 状态 ready

## 技能说明

门店促销执行工作流是「门店运营」域下可跨公司职位名称和职级复用的岗位/团队端到端工作流，覆盖门店促销方案解析、规则配置、执行监控、折扣合规核查与促销复盘的全链路管理。

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **监控范围与抽样口径正确（MON-01）** — 12家门店全覆盖，每店49检查点=陈列8点位+话术6点+赠品20单+价签15 SKU；合计588检查点（陈列96/话术72/赠品240/价签180）；赠品抽样=活动期01-12~15实付≥299订单随机20单/店，价签=促销SKU清单24个…
2. **陈列与话术核查正确（MON-02）** — 陈列88/96=91.7%（8处不合格点位全部定位）；话术65/72=90.3%（7项未执行全部定位）
3. **赠品发放核查正确（MON-02/07）** — 赠品223/240=92.9%；不合格17单=漏发15（S02/S05/S07各1、S09 7、S11 5）+错发2（S06）；S10拒收1单已登记判合格；S09台账账实差异7、S11差异5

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

- 本地安装：`cp -r xpert-skills/7709037425339240228 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037425339240228/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
