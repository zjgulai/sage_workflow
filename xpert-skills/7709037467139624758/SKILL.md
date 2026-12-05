---
name: xpert-7709037467139624758
description: " 触发：跟踪技术根因整改、技术服务与事件响应工作流"
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: "7709037467139624758"
  s2: "技术服务与事件响应工作流"
  s3: "跟踪技术根因整改"
  experts: ["AGT-047", "AGT-049"]
  source: xpert-answer-pack
---
# 跟踪技术根因整改

> 二级工作流「技术服务与事件响应工作流」· 三级任务「跟踪技术根因整改」· tid `7709037467139624758` · 隶属专家 AGT-047, AGT-049 · 状态 ready

## 技能说明

(无 skill 描述)

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（5 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（1 份）为交付物样例。

## 评分要点（前 3 条判分点）

1. **审计基准与国内链路范围口径正确** — 明确审计基准日为2025-12-20、全表人民币CNY口径，覆盖棉朵BloomBaby国内5大链路18项CAPA（微信小程序商城4、天猫京东全球购3、OMS订单中心5、国内WMS 4、门店POS SH-S01/CD-S01 2），与跨境多平…
2. **5-Why穿透深度与治标/治本严格区分** — 准确识别17项5-Why穿透至Why5机制级，唯CAPA-07停滞于Why3且上线前端UI遮罩（wx-frontend-ui）与后台根因（wx-coupon-calc）错位；准确区分10项已上线对位永久治本（CAPA-01/02/04/06…
3. **SLA逾期核算与延期审批联动准确** — 按P0=7天/P1=14天/P2=21天/P3=30天核算初始截止日；6份延期申请中准确判出CAPA-08（至12-28）与CAPA-16（至01-01）合规有效、CAPA-13延至12-12后二次逾期8天、CAPA-02/05/12因事后…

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

- 本地安装：`cp -r xpert-skills/7709037467139624758 ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/7709037467139624758/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
