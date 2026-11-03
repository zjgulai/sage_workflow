---
title: Reddit 商业 Data API VOC 分析授权材料草案
doc_type: authorization-packet-draft
module: skills-governance
topic: voc-cbec-reddit-commercial-data-api
status: draft
created: 2026-08-22
updated: 2026-08-22
owner: self
source: human+ai
route_id: reddit_commercial_data_api
evidence_grade: L2-local-prepare-only
preparation_scope: local_prepare_only_no_submission
packet_review_status: approved_content_only_by_requesting_user
content_approved_by: requesting-user
content_approved_on: "2026-08-22"
content_approval_scope: content_only_no_submission
submission_status: not_submitted
external_submission_authorized: false
account_or_project_creation_authorized: false
credential_use_authorized: false
connector_implementation_authorized: false
collection_authorized: false
comment_body_sampling_authorized: false
---

# Reddit 商业 Data API VOC 分析授权材料草案

<!-- local-prepare-only:no-submission -->

> 当前状态：请求方已完成本地内容复核；该记录只表示 packet 内容口径获准继续补齐，不代表业务 owner、法务/隐私 reviewer 或 Reddit 已审批。不得提交商业用途申请，不得注册 OAuth client，不得请求或使用 token，不得调用 API，不得采集帖子或评论正文。

## 1. 门禁边界

| 项目 | 当前值 |
|---|---|
| 路线 | `reddit_commercial_data_api` |
| 当前证据 | 2026-08-22 官方政策只读核验 + 本地草案 |
| 准备范围 | `local_prepare_only_no_submission` |
| 内容复核 | `approved_content_only_by_requesting_user` |
| 商业申请 | `not_submitted` |
| Agent 可执行路线 | 0 |
| 正文采样 | 未授权 |

本草案用于说明未来拟申请的商业 VOC/NLP 用例。公开可见、搜索可见或存在公开 API 文档均不代表商业使用已经获准。

## 2. 拟申请范围

### 2.1 业务用途

- 用途：美国市场吸奶器品类的商业 VOC 定性研究。
- 对象：Momcozy V2 Pro、Elvie Stride、Willow Sync、Medela Pump In Style Hands-free 的公开社区对比讨论。
- 目标：识别满意/不满意体验、购买犹豫、竞品切换、产品形态和价格带相关的可追溯洞察。
- 试点上限：未来即使取得全部授权，也只拟从本渠道形成最多 40 条经去标识化、人工复核的合格记录，即 4 个品牌 × 每品牌 10 条。
- 用途限制：只用于 S2 定性执行评测，不用于市场份额、问题发生率、用户画像、广告定向、敏感属性推断或模型训练语料沉淀。

### 2.2 拟请求的能力

1. 在 Reddit 明确书面商业批准、合同和 approved API use case 范围内，通过官方 OAuth API 访问相关公开讨论。
2. 对批准范围内的公开帖子/评论进行去标识化、主题和情感分析。
3. 按 approved scope、rate limit、retention 和 deletion 要求保存最小必要数据。
4. 在内容删除、账号删除、合同终止或 Reddit 指示时执行同步删除。

上述能力均为待申请项；当前没有 Reddit 商业许可、合同、OAuth client、token 或 collection route。

## 3. 数据与隐私边界

### 3.1 拟允许字段

- 经过去标识化处理的公开讨论文本。
- `source_url`、`collected_on`、`brand`、`model`。
- 经人工复核的主题、情感、痛点、卖点、购买犹豫和竞品切换标签。
- 为删除同步可能需要的最小内容定位标识；其允许性、保存形式和期限必须由 Reddit、法务和业务方明确批准，当前未批准。

### 3.2 明确排除字段和行为

- 不保存 username、account ID、profile URL、avatar、邮箱、电话、位置或其他 PII。
- 不访问私信、私域 subreddit、登录后限定内容、已删除内容或绕过访问控制取得的数据。
- 不做重识别、跨平台身份拼接、用户评分、广告定向或敏感属性推断。
- 不训练可复现个人内容的大模型或建立长期原始 Reddit 语料库。
- 不使用网页抓取、未批准的第三方 scraped dataset 或 token 共享替代官方商业许可。

### 3.3 拟议生命周期控制

- 原始文本只保留满足定性评测和人工审核所需的最短周期；最终期限必须写入 approved use case/合同。
- 删除与编辑同步需要明确轮询或通知机制；在机制未验证前不得启用采集。
- 合同终止、用途变化、审批撤销或 deletion sync 失败时立即停止并删除适用数据。
- 派生标签必须保持去标识化，不得保留可逆个人映射。

## 4. 技术与治理控制

- 只允许 Reddit 明确批准的官方 API 路线与 registered OAuth client。
- User-Agent 必须可识别项目与联系主体，且不得包含 secret；具体格式待平台确认。
- token 存入既有 secret store，不进入仓库、日志、packet 或结果文件。
- connector 必须在独立实施门禁中强制 approved scope、最大调用数、rate limit、删除同步、失败停止和审计日志。
- 当前政策资料中的 eligible/free access rate limit 只是条件式事实，不能替代商业许可或合同。
- 任一书面商业批准、合同、OAuth、删除同步、数据字段或责任 owner 缺失时 fail closed。

## 5. 必须补齐的信息

- [ ] 申请组织法定名称、所在地和商业用途主体。
- [ ] 业务 owner、法务/隐私 reviewer、技术 owner。
- [ ] Reddit 官方商业用途申请入口与接收团队重新核验。
- [ ] approved use case 的准确描述、范围和禁止用途。
- [ ] 合同、费用、rate limit、保存与删除条款。
- [ ] OAuth client 注册主体、最小 scope 与 User-Agent 方案。
- [ ] token 保管、轮换、撤销和 incident owner。
- [ ] 试点 subreddit/query/URL 范围、调用预算和停止阈值。
- [x] 请求方完成 packet 内容复核；批准范围仅为 `content_only_no_submission`。
- [ ] 业务 owner 与法务/隐私 reviewer 的正式批准记录。

## 6. 拟向 Reddit 确认的问题

1. 该商业 VOC 研究是否属于可批准的 Data API use case？
2. 需要哪一类书面商业批准、合同、费用或额外条款？
3. 允许读取和保留哪些帖子/评论字段、内容定位标识和派生标签？
4. 内容编辑、删除、账号删除和合同终止的同步要求是什么？
5. 当前 use case 的 OAuth scope、User-Agent、rate limit 和 audit 要求是什么？
6. 竞品比较、情感分析和购买决策旅程分析是否存在额外限制？

## 7. 提交前复核清单

- [x] 请求方批准本 packet 的内容口径；该批准不等于业务、法务、平台或提交批准。
- [ ] 法务/隐私负责人批准商业用途、数据字段与生命周期。
- [ ] 官方提交入口、接收方和适用条款当天重新核验。
- [ ] 组织、owner 和联系字段已填写，且没有把 secrets 写入文档。
- [ ] 单独取得“允许对外提交”的明确门禁授权。
- [ ] 提交后仅记录去敏 receipt，不把申请受理或 token 创建冒充商业许可已批准。

## 8. 当前证据来源

- [Developer Platform & Accessing Reddit Data](https://support.reddithelp.com/hc/en-us/articles/14945211791892-Developer-Platform-Accessing-Reddit-Data)
- [Reddit Data API Terms](https://redditinc.com/policies/data-api-terms)
- [Responsible Builder Policy](https://support.reddithelp.com/hc/en-us/articles/42728983564564-Responsible-Builder-Policy)
- [Reddit Data API Wiki](https://support.reddithelp.com/hc/en-us/articles/16160319875092-Reddit-Data-API-Wiki)

## 9. 支持与禁止陈述

支持：请求方已按 `content_only_no_submission` 口径批准本地 Reddit packet 内容；草案仍待组织、owner、法务/隐私和官方入口等前置项补齐，且尚未提交。

禁止：请求方内容批准等于业务、法务或 Reddit 批准；Reddit 已批准商业 use case、合同、OAuth client、token、rate limit、connector 或正文采集；本 packet 已提交；40 条样本可立即采集。
