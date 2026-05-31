## **📅 2026-05-09 Claude Skills 跨境电商每日简报**

### **🔥 今日最热 Skills（Top 3）**

1. **Shopify Automation**
所属岗位方向：销售运营 / 供应链管理；业务细项：产品、订单、客户、库存自动化。核心功能：让 Claude 工作流直接处理 Shopify 商品、订单、客户、库存与 GraphQL 查询。来源：[GitHub](https://github.com/ComposioHQ/awesome-claude-skills/blob/master/shopify-automation)。为什么今天热：ComposioHQ 的 Skills 聚合库近一周仍在更新，仓库规模已达 58.7k Star，电商与支付类 Skills 被集中列入可用目录。 [GitHub](https://github.com/ComposioHQ/awesome-claude-skills)

2. **Easyship Global Shipping MCP**
所属岗位方向：供应链管理；业务细项：跨境物流比价、面单生成、物流追踪、运费分析。核心功能：商家可在 Claude、Cursor 等 Agent 环境中用自然语言比较多承运商运价、生成标签、跟踪包裹。来源：[Practical Ecommerce](https://www.practicalecommerce.com/new-ecommerce-tools-may-6-2026)。为什么今天热：本周跨境物流场景进入 MCP / Agent 工作流，虽不是标准 Claude Skill 仓库，但非常适合封装为供应链 Skill。 [Practical Ecommerce](https://www.practicalecommerce.com/new-ecommerce-tools-may-6-2026)

3. **JTBD Skill**
所属岗位方向：GTM 市场推广 / 产品企划及研发；业务细项：ICP、用户需求挖掘、评论挖掘、GTM brief。核心功能：通过访谈、转录文本或评论数据提炼 Jobs-to-be-Done，并输出 `jtbd.json`、`messaging-angles.md`、`gtm-brief.md`。来源：[GitHub](https://github.com/glebis/claude-skills/blob/main/jtbd)。为什么今天热：该仓库近期开源 Skills 持续更新，JTBD 的 review mining 能直接迁移到 Amazon 评论 VOC、卖点提炼与新品定位。 [GitHub](https://github.com/glebis/claude-skills)

### **📈 GitHub 今日 Star 增长异常**

今日暂无可核验的“当日新增 Star”数据。可确认的当前 Star：`ComposioHQ/awesome-claude-skills` 为 **58.7k Star**，覆盖 Shopify、Klaviyo、Google Analytics、Google Sheets、TikTok、Instagram、Reddit、Twitter/X、Canva 等自动化 Skill；`glebis/claude-skills` 为 **163 Star**，5 月 5 日新增 `session-anonymizer` 到 README。由于检索结果未提供昨日基线，不能编造今日新增估算。 [GitHub](https://github.com/ComposioHQ/awesome-claude-skills) [GitHub](https://github.com/glebis/claude-skills)

### **💼 岗位专项动态**

**销售运营：**
Shopify Automation 可用于商品、订单、客户、库存自动化，适合独立站卖家做商品同步、订单状态查询、库存检查。Crosslist 本周推出多平台刊登与库存同步平台，方向上适合封装为“多平台 Listing 分发 Skill”。 [GitHub](https://github.com/ComposioHQ/awesome-claude-skills) [Practical Ecommerce](https://www.practicalecommerce.com/new-ecommerce-tools-may-6-2026)

**数据洞察：**
Google Analytics、PostHog、Mixpanel、Amplitude Automation 已在 Skills 聚合库中，适合做流量结构、转化漏斗、用户行为分析。Pangolinfo 的 Amazon Niche Data API 提供搜索量、GMS、退货率、品牌集中度等 50+ 指标，适合封装为选品市场分析 Skill。 [GitHub](https://github.com/ComposioHQ/awesome-claude-skills) [Pangolinfo](https://www.pangolinfo.com/amazon-niche-data-api/)

**产品企划及研发：**
JTBD Skill 支持 review mining，可把评论按痛点、结果、替代方案聚类，并输出产品 brief 与 messaging angles。Pangolinfo API 支持 returnRate、top5BrandsClickShare、successfulLaunches 等字段，可用于新品机会识别与红海风险过滤。 [GitHub](https://github.com/glebis/claude-skills) [Pangolinfo](https://www.pangolinfo.com/amazon-niche-data-api/)

**品牌营销：**
Klaviyo Custom Skills 本周被报道，可让品牌用自然语言定义客服与营销逻辑；Composio 目录中也有 Klaviyo、Mailchimp、ActiveCampaign、TikTok、Instagram、Canva Automation，适合邮件营销、社媒内容与素材生产。 [Practical Ecommerce](https://www.practicalecommerce.com/new-ecommerce-tools-may-6-2026) [GitHub](https://github.com/ComposioHQ/awesome-claude-skills)

**供应链管理：**
Easyship MCP 是今日最值得关注的供应链方向，可覆盖跨境运费比较、面单生成、物流追踪和承运商分析。Amazon Supply Chain Services 本周开放给更多商家，意味着后续可围绕 FBA、仓配、补货与异常预警做 Agent 化封装。 [Practical Ecommerce](https://www.practicalecommerce.com/new-ecommerce-tools-may-6-2026)

**GTM 市场推广：**
JTBD Skill 可产出 `gtm-brief.md`，适合新品上市前做 ICP、购买动机、切换阻力与定位文案。Lead Research Assistant 可用于潜客研究和外联策略，适合 B2B 跨境渠道拓展。 [GitHub](https://github.com/glebis/claude-skills) [GitHub](https://github.com/ComposioHQ/awesome-claude-skills)

### **🛠️ 实战案例速报**

案例 1：Amazon 卖家 / 竞品与 Listing 监控。使用者是管理多个 Amazon 品牌的电商经营者，使用 Claude Code + Playwright 脚本每日抓取 Amazon 商品页评分、评论数、Badge、变体状态，并通过邮件提醒变化。解决问题：Amazon 部分页面变化不通过 Seller 后台暴露，需要自动巡检。效率提升数据：文章未给出百分比，但明确用于日常自动监控，替代人工重复检查。原文：[AI blew my mind](https://aiblewmymind.substack.com/p/claude-code-web-scraper)。 [AI blew my mind](https://aiblewmymind.substack.com/p/claude-code-web-scraper)

案例 2：Amazon 选品数据 Agent。Pangolinfo 示例显示，Agent 可调用 `amazon_niche_discovery`，按 90 天搜索量、品牌集中度、退货率等字段筛选机会市场，并返回如 “iphone 16 wallet case” 的候选结果。效率提升数据：页面未披露，但其价值在于用结构化 JSON 替代网页抓取，降低 token 与幻觉风险。原文：[Pangolinfo](https://www.pangolinfo.com/amazon-niche-data-api/)。 [Pangolinfo](https://www.pangolinfo.com/amazon-niche-data-api/)

### **⚠️ 风险提示**

今日暂无可核验的 Claude Skill 安全事故、数据泄露或平台封号案例。但 Amazon 页面自动化存在 IP 阻断、CAPTCHA、页面结构变化导致脚本失效、登录账号被风控等风险；建议优先使用官方 API 或稳定数据 API，必须抓取时使用本地 runner、失败告警、最小权限凭证，不要把主 Seller 账号交给自动化脚本。 [AI blew my mind](https://aiblewmymind.substack.com/p/claude-code-web-scraper)

另一个风险是敏感数据进入 Agent 上下文。`session-anonymizer` 这类 PII 匿名化 Skill 近期被加入 Skills 仓库，说明社区开始重视本地脱敏、批处理与加密。跨境团队处理客户邮件、订单、供应商报价、合同和售后记录时，应先脱敏再进入模型流程。 [GitHub](https://github.com/glebis/claude-skills)

### **📌 明日值得关注**

明日优先关注三类方向：一是跨境物流 MCP / Skill，尤其是运费比价、面单、轨迹、延误预警；二是 Amazon 选品数据 Skill，重点看高搜索量、低品牌集中度、低退货率组合；三是 VOC + JTBD 评论挖掘 Skill，用于新品企划、Listing 卖点、GTM brief 和广告素材生成。以上方向均与跨境团队的供应链、产品、数据洞察和市场推广高频场景强相关。

今日检索关键词列表：`2026-05-09 Claude Skills ecommerce Amazon seller GitHub`、`Claude Skills ecommerce cross-border Amazon OpenClaw skills May 9 2026`、`site:github.com Claude Skills Amazon ecommerce supply chain gtm`、`claude skills ecommerce`、`openclaw skills amazon`、`claude skills supply chain`、`Claude Code Amazon scraper`、`Amazon Niche Data API Claude Code OpenClaw`。

*内容由 AI 生成仅供参考*