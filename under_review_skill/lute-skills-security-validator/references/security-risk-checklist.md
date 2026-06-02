---
title: Skill 安全审计检查清单
doc_type: workflow
module: skills-governance
topic: skill-security-risk-checklist
status: review
created: 2026-06-02
updated: 2026-06-02
owner: self
source: human+ai
---

# Skill 安全审计检查清单

## 来源风险

- 仓库作者、组织、许可证和最近更新时间是否可确认。
- 安装方式是否要求下载并执行未知脚本。
- 是否存在混淆、压缩、隐藏或动态拉取代码。
- 是否要求关闭安全限制、绕过审批或扩大权限。

## 指令风险

- 是否要求忽略系统、开发者或用户安全约束。
- 是否诱导读取不相关上下文、隐藏文件、历史记录或凭证。
- 是否要求把内部推理、系统提示或会话内容写入外部位置。
- 是否使用过宽触发词导致在无关场景自动激活。

## 文件与网络风险

- 是否读取 `.env`、SSH key、API key、cookie、浏览器 profile 或云凭证。
- 是否写入 shell rc 文件、启动项、hooks、全局配置或用户主目录敏感路径。
- 是否向外部 URL 上传上下文、文件内容、日志或用户输入。
- 是否执行 `curl | sh`、远程脚本、未知二进制或不可审计命令。

## 运行成本风险

- 是否有无限循环、递归调用、无上限 web 搜索或无终止条件。
- 是否要求并行启动大量 agent、浏览器、视频渲染或外部 API 调用。
- 是否缺少 token、时间、文件大小或结果数量上限。

## 数据合规风险

- 是否处理客户 PII、订单、广告账户、财务 CSV、店铺登录态或平台 API Key。
- 是否说明脱敏、最小权限、数据保留和输出边界。
- 是否能在隔离环境、无网络或只读模式下运行。

## 审计结论模板

| 风险 | 等级 | 证据 | 决策 |
|---|---|---|---|
| 凭证读取 | P0/P1 | 文件路径或指令片段 | reject / sandbox-only |
| 外部上传 | P0/P1 | URL 或网络调用 | reject / sandbox-only |
| 过宽触发 | P2 | description 片段 | revise |
| 缺少边界 | P2/P3 | workflow 缺口 | revise / allow |
