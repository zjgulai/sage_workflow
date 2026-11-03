---
title: YouTube 官方 Data API 商业 VOC 分析授权材料草案
doc_type: authorization-packet-draft
module: skills-governance
topic: voc-cbec-youtube-official-data-api
status: draft
created: 2026-08-22
updated: 2026-08-22
owner: self
source: human+ai
route_id: youtube_official_data_api
evidence_grade: L2-local-prepare-only
preparation_scope: local_prepare_only_no_submission
packet_review_status: approved_content_only_by_requesting_user
content_approved_by: requesting-user
content_approved_on: "2026-08-22"
content_approval_scope: content_only_no_submission
applicant_entity_type: organization
applicant_entity_type_confirmed_by: requesting-user
applicant_entity_type_confirmed_on: "2026-08-22"
applicant_identity_name_recorded: false
applicant_country_or_region: 美国
applicant_country_or_region_confirmed_by: requesting-user
applicant_country_or_region_confirmed_on: "2026-08-22"
applicant_country_or_region_recorded: true
submission_status: not_submitted
external_submission_authorized: false
account_or_project_creation_authorized: false
credential_use_authorized: false
connector_implementation_authorized: false
collection_authorized: false
comment_body_sampling_authorized: false
---

# YouTube 官方 Data API 商业 VOC 分析授权材料草案

<!-- local-prepare-only:no-submission -->

> 当前状态：请求方已确认 YouTube 申请主体类型为 `organization`、申请国家或地区为 `美国`，但未记录组织名称。以上记录只表示两个本地前置字段已确认，不代表组织身份、业务 owner、法务/隐私 reviewer 或 YouTube 已审批。不得提交，不得创建 Google Cloud/API Project，不得申请或使用凭证，不得调用 API，不得采集评论正文。

## 1. 门禁边界

| 项目 | 当前值 |
|---|---|
| 路线 | `youtube_official_data_api` |
| 当前证据 | 2026-08-22 官方政策只读核验 + 本地草案 |
| 准备范围 | `local_prepare_only_no_submission` |
| 内容复核 | `approved_content_only_by_requesting_user` |
| 申请主体类型 | `organization`（仅本地确认，未记录名称） |
| 申请国家或地区 | `美国`（仅本地确认） |
| 平台申请 | `not_submitted` |
| Agent 可执行路线 | 0 |
| 正文采样 | 未授权 |

本草案描述的是**未来拟申请的最小范围**，不是 YouTube 已批准的权限，也不是项目已具备的采集能力。

## 2. 拟申请范围

### 2.1 业务用途

- 用途：美国市场吸奶器品类的商业 VOC 定性研究。
- 目标：比较 Momcozy V2 Pro、Elvie Stride、Willow Sync、Medela Pump In Style Hands-free 的购买犹豫、满意/不满意反馈和竞品切换信号。
- 数据渠道：公开 YouTube 视频的公开评论面。
- 试点上限：未来即使取得全部授权，也只拟从本渠道形成最多 40 条经去标识化、人工复核的合格记录，即 4 个品牌 × 每品牌 10 条。
- 用途限制：只用于 S2 定性执行评测，不用于市场份额、问题发生率、用户画像、广告定向、信用/保险/就业决定或受保护属性推断。

### 2.2 拟请求的能力

1. 通过 YouTube Data API v3 的官方接口读取明确范围内公开视频的 comment threads。
2. 在获得适用条款与 Analytics & Reporting amendment 覆盖后，对评论做主题、情感、痛点和购买决策旅程的 NLP 分析。
3. 仅在平台规则允许的周期内保留原始评论文本和经批准的派生指标。
4. 按平台删除、刷新和终止要求移除失效数据。

上述能力均为**待申请项**。本草案没有授予其中任何一项。

## 3. 数据与隐私边界

### 3.1 拟允许字段

- 经过去标识化处理的公开评论文本。
- `source_url`、`collected_on`、`brand`、`model`。
- 经人工复核的主题、情感、痛点、卖点、购买犹豫和竞品切换标签。
- 为满足删除同步而可能需要的最小内容定位标识；是否允许及保存形式必须先由平台、法务和业务方确认，当前未批准。

### 3.2 明确排除字段和行为

- 不保存作者名、handle、频道账号标识、头像、profile URL、邮箱、电话、位置或其他 PII。
- 不访问登录后、私域、受限年龄或非公开内容。
- 不推断种族、宗教、健康、政治、性取向等敏感或受保护属性。
- 不把评论用于重识别、用户评分、广告定向或跨平台身份拼接。
- 不通过网页抓取替代官方 API，不绕过挑战、限流或访问控制。

### 3.3 拟议生命周期控制

- 原始评论文本按当前政策证据设计为最长 30 天内刷新或删除；实际规则以平台书面确认和最终获批方案为准。
- 派生指标最长 36 个月的设计只在适用 amendment 明确覆盖时成立；未获覆盖时不得采用。
- 删除、失效、终止和用途变更必须触发停止采集、删除同步和审计记录。
- 不建立长期可复用的原始评论语料库。

## 4. 技术与治理控制

- 只允许官方 YouTube Data API v3；网页公开可见性或 robots 信号不作为采集许可。
- 当前官方资料显示 `commentThreads.list` 每次请求消耗 1 quota unit、单页最多 100 条；这些只是容量事实，不是调用授权。
- 默认日配额、额外配额申请、合规审计和调用预算必须在实际提交前单独核定。
- 凭证必须放在既有 secret store，不进入仓库、日志、packet 或结果文件。
- connector 必须在独立实施门禁中加入 route allowlist、最大调用数、重试上限、速率控制、30 天刷新/删除和审计日志。
- 任一权限、amendment、凭证、删除机制或预算字段缺失时 fail closed。

## 5. 必须补齐的信息

- [x] 请求方确认申请主体类型为 `organization`；未记录组织名称。
- [x] 请求方确认申请国家或地区为 `美国`；仅本地记录，未提交。
- [ ] 申请组织法定名称。
- [ ] 业务 owner、法务/隐私 reviewer、技术 owner。
- [ ] 官方申请入口与接收团队已经重新核验。
- [ ] 商业 VOC/NLP 用途是否需要 Analytics & Reporting amendment 的书面确认。
- [ ] 允许读取、保存和派生的字段清单。
- [ ] 原始文本、派生指标和删除同步的最终期限。
- [ ] Google Cloud/API Project 创建主体与最小权限方案。
- [ ] 凭证保管、轮换、撤销和 incident owner。
- [ ] 试点视频 URL 清单、调用预算和停止阈值。
- [x] 请求方完成 packet 内容复核；批准范围仅为 `content_only_no_submission`。
- [ ] 业务 owner 与法务/隐私 reviewer 的正式批准记录。

## 6. 拟向平台确认的问题

1. 当前商业 VOC 研究和评论 NLP 是否属于允许的 YouTube API Services 用途？
2. 哪一份 amendment、审核或额外条款必须先完成？
3. 原始评论、内容定位标识和派生标签分别允许保存多久？
4. 评论删除、编辑、视频下架和 API access 终止时，最低同步要求是什么？
5. 40 条定性试点所需的请求字段、quota 和 audit 材料有哪些？
6. 是否存在不得持久化或不得用于竞品比较的字段或派生结果？

## 7. 提交前复核清单

- [x] 请求方批准本 packet 的内容口径；该批准不等于业务、法务、平台或提交批准。
- [ ] 法务/隐私负责人批准商业用途、数据字段与生命周期。
- [ ] 官方提交入口、接收方和适用条款当天重新核验。
- [ ] 组织、owner 和联系字段已填写，且没有把 secrets 写入文档。
- [ ] 单独取得“允许对外提交”的明确门禁授权。
- [ ] 提交后仅记录去敏 receipt，不把平台回复冒充已获批准。

## 8. 当前证据来源

- [YouTube API Services Developer Policies](https://developers.google.com/youtube/terms/developer-policies)
- [Additional policies for derived metrics and data storage](https://developers.google.com/youtube/terms/derived-metrics-policy)
- [CommentThreads: list](https://developers.google.com/youtube/v3/docs/commentThreads/list)
- [Quota and Compliance Audits](https://developers.google.com/youtube/v3/guides/quota_and_compliance_audits)

## 9. 支持与禁止陈述

支持：请求方已按 `content_only_no_submission` 口径批准本地 YouTube packet 内容，并确认申请主体类型为 `organization`、申请国家或地区为 `美国`；组织名称、owner、法务/隐私和官方入口等前置项仍未补齐，packet 尚未提交。

禁止：`organization` 类型和 `美国` 国家/地区字段确认等于组织身份、法定名称或申请权限已核验；请求方内容批准等于业务、法务或 YouTube 批准；YouTube 已批准 API access、amendment、quota、凭证、connector 或评论采集；本 packet 已提交；40 条样本可立即采集。
