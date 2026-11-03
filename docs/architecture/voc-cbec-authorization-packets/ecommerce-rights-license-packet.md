---
title: 电商评价与 Q&A 逐来源权利及持牌数据授权材料草案
doc_type: authorization-packet-draft
module: skills-governance
topic: voc-cbec-ecommerce-rights-license
status: draft
created: 2026-08-22
updated: 2026-08-22
owner: self
source: human+ai
route_id: ecommerce_written_permission_or_verified_license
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

# 电商评价与 Q&A 逐来源权利及持牌数据授权材料草案

<!-- local-prepare-only:no-submission -->

> 当前状态：请求方已完成本地内容复核；该记录只表示权利问卷与申请模板的内容口径获准继续补齐，不代表业务 owner、采购、法务/隐私、平台、品牌方或数据供应商已审批。不得发送询价/许可请求，不得创建账号，不得购买数据，不得使用 API key，不得抓取或采集评价/Q&A 正文。

## 1. 门禁边界

| 项目 | 当前值 |
|---|---|
| 路线 | `ecommerce_written_permission_or_verified_license` |
| 当前证据 | 2026-08-22 来源元数据/官方政策只读核验 + 本地草案 |
| 准备范围 | `local_prepare_only_no_submission` |
| 内容复核 | `approved_content_only_by_requesting_user` |
| 权利请求/询价 | `not_submitted` |
| 已选 licensed provider | 无 |
| Agent 可执行路线 | 0 |
| 正文采样 | 未授权 |

电商渠道没有一个已验证、可覆盖所有批准来源的通用消费者评价 API。本 packet 是逐来源权利矩阵和申请模板，不代表任何来源已经授权，也不能一次性提交给所有运营方。

## 2. 拟申请范围

### 2.1 业务用途

- 用途：美国市场吸奶器品类的商业 VOC 定性研究。
- 对象：Momcozy V2 Pro、Elvie Stride、Willow Sync、Medela Pump In Style Hands-free 的消费者评价与 Q&A。
- 目标：识别满意/不满意体验、购买犹豫、产品痛点/卖点和竞品切换信号。
- 试点上限：未来即使各来源取得适用权利，也只拟从本渠道形成最多 40 条经去标识化、人工复核的合格记录，即 4 个品牌 × 每品牌 10 条。
- 用途限制：只用于 S2 定性执行评测，不用于市场份额、问题发生率、用户画像、广告定向或长期原始语料库。

### 2.2 当前逐来源矩阵

| 品牌/型号 | 角色 | 当前来源 | 当前状态 | 必须取得的权利证据 |
|---|---|---|---|---|
| Momcozy V2 Pro | Primary | Momcozy | 公开只读候选 | 来源所有者对商业 VOC、字段、保留/删除和自动访问的书面许可 |
| Momcozy V2 Pro | Backup | Target | 公开只读候选 | Target 对消费者评价/Q&A 商业研究与访问方式的书面许可或适用 licensed feed |
| Elvie Stride | Primary | Elvie | 公开只读候选 | 来源所有者对商业 VOC、字段、保留/删除和自动访问的书面许可 |
| Elvie Stride | Backup | Target | 公开只读候选 | Target 对消费者评价/Q&A 商业研究与访问方式的书面许可或适用 licensed feed |
| Willow Sync | Primary | Walmart | `manual_only` challenge | 书面许可与明确访问方式；不得自动化挑战页或绕过控制 |
| Willow Sync | Backup | Pumping Essentials | metadata-only 已采用 | Aeroflow/Pumping Essentials 对正文、自动访问、syndication 和商业用途的书面许可 |
| Medela Pump In Style Hands-free | Primary | Walmart | `manual_only` challenge | 书面许可与明确访问方式；不得自动化挑战页或绕过控制 |
| Medela Pump In Style Hands-free | Backup | Best Buy | 公开只读候选 | 适用于竞品商业 VOC 的书面许可或可审计 licensed feed；当前 API 条款不能假定适用 |

### 2.3 拟请求的能力

1. 由每个来源运营方明确授权商业 VOC 用途、产品/型号范围和评价/Q&A 字段。
2. 通过来源方提供的 export/API、书面批准的访问方式，或能证明上游权利的 licensed provider 获取最小数据集。
3. 对批准范围内的数据做去标识化、主题和情感分析。
4. 按各来源的 attribution、retention、deletion、syndication 和撤销要求治理数据。

上述能力均为待申请项；当前没有书面许可、适用 API access、licensed provider、购买合同或 collection route。

## 3. 数据与隐私边界

### 3.1 拟允许字段

- 经过去标识化处理的公开评价或 Q&A 文本。
- `source_url`、`collected_on`、`brand`、`model`。
- 必要的评分、评价日期、verified-purchase/激励评价标签，仅在来源明确许可且能保持可追溯时使用。
- 经人工复核的主题、情感、痛点、卖点、购买犹豫和竞品切换标签。
- 为删除、去重和 syndication 识别可能需要的最小内容定位标识；其允许性和保存形式必须逐来源批准，当前未批准。

### 3.2 明确排除字段和行为

- 不保存 reviewer 名称、account ID、profile URL、邮箱、电话、地址或其他 PII。
- 不访问登录后、会员限定、订单关联、卖家后台或其他私域数据。
- 不绕过 Walmart challenge、CAPTCHA、rate limit、访问控制或技术保护措施。
- 不以 robots Allow、网页公开可见或通用 marketplace API 代替消费者评价商业使用权。
- 不购买或使用无法证明平台/来源上游权利的 scraped dataset。
- 不把 Best Buy 的当前 API 可用性推断为已允许竞品商业评价分析。

### 3.3 拟议生命周期控制

- 原始正文只保留完成去标识化、去重和人工审核所需的最短周期；各来源的书面条款优先。
- 每条记录保留来源、型号、采集日期、权利依据版本和删除责任 owner。
- 对 syndicated review 建立跨来源去重键，避免把同一评价计为多个独立信号。
- 许可撤销、内容删除、合同终止、来源权利无法追溯或 challenge 出现时立即停止并按要求删除。

## 4. 权利与供应商尽调问题

对每个来源运营方或候选 licensed provider 必须获得可审计答案：

1. 谁拥有或有权再许可消费者评价/Q&A 正文及元数据？
2. 是否明确允许商业竞品 VOC/NLP 分析？允许哪些品牌、型号、市场和字段？
3. 数据是否 syndicated；若是，上游来源、去重方式和转授权链是什么？
4. 可用的合法交付方式是 API、export、data feed 还是人工提供？
5. rate limit、费用、attribution、保存、删除、更新和审计义务是什么？
6. 是否禁止情感分析、竞品比较、模型训练或派生标签？
7. 内容删除、许可撤销和合同终止如何通知及同步？
8. 供应商能否提供平台级合同、data lineage、subprocessor 和删除证明？

## 5. 技术与治理控制

- 每个来源单独建立 allowlist、权利依据 digest、字段范围和到期日；不得把一个来源的许可扩张到另一个来源。
- connector 只在独立实施门禁中创建，并强制来源/型号/字段/调用预算/速率/删除控制。
- licensed provider 必须提供可审计上游权利，不能只提供“公开数据”或抓取能力说明。
- 凭证、合同价格和联系人信息不进入公开仓库、日志或 packet receipt。
- 任一书面许可、字段范围、访问方式、删除责任、syndication 或供应商 lineage 缺失时 fail closed。

## 6. 必须补齐的信息

- [ ] 申请组织法定名称、所在地和商业用途主体。
- [ ] 业务 owner、采购 owner、法务/隐私 reviewer、技术 owner。
- [ ] 每个来源的准确运营主体、官方联系入口和接收团队。
- [ ] 每个来源的产品/型号、字段、用途、访问方式和期限。
- [ ] Target/Walmart/Best Buy/Pumping Essentials 的 syndication 与转授权边界。
- [ ] 候选 licensed provider 名单及上游 rights evidence；当前不得预选供应商。
- [ ] 费用预算、采购流程、数据处理协议和 incident owner。
- [ ] 试点来源分配、最多调用/导出次数和停止阈值。
- [x] 请求方完成 packet 内容复核；批准范围仅为 `content_only_no_submission`。
- [ ] 业务 owner、采购和法务/隐私 reviewer 的正式批准记录。

## 7. 提交前复核清单

- [x] 请求方批准本 packet 的内容口径；该批准不等于业务、采购、法务、外部联系或提交批准。
- [ ] 法务/隐私和采购负责人批准用途、权利问卷与数据生命周期。
- [ ] 每个目标来源/供应商的官方联系入口和适用条款当天重新核验。
- [ ] 组织、owner 和联系字段已填写，且没有把 secrets/PII 写入仓库。
- [ ] 对每一个外部接收方分别取得“允许联系/提交”的明确门禁授权。
- [ ] 提交后仅记录去敏 receipt，不把询价、受理或 demo access 冒充数据权利已批准。

## 8. 当前证据来源

- [CBEC 平台来源可用性与政策边界核验](../voc-cbec-platform-source-availability-20260822.md)
- [Pumping Essentials Terms and Conditions](https://pumpingessentials.com/terms-and-conditions)
- [Pumping Essentials Willow Sync](https://pumpingessentials.com/willow-sync-wearable-breast-pump)

其余来源的精确官方许可入口和适用条款必须在实际联系前重新核验；当前 inventory 仅证明来源入口与元数据分类。

## 9. 支持与禁止陈述

支持：请求方已按 `content_only_no_submission` 口径批准本地电商 packet 内容；草案仍待组织、owner、采购、法务/隐私和逐来源官方入口等前置项补齐，且尚未联系或提交。

禁止：请求方内容批准等于业务、采购、法务或任何外部权利方批准；任何电商平台、品牌方或供应商已批准商业 VOC 权利；licensed provider 已选定；本 packet 已提交；Walmart challenge 可自动化；40 条样本可立即采集。
