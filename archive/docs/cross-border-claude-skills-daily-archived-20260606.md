I'll research today's Claude Skills ecosystem developments for cross-border e-commerce. Let me search across multiple channels in parallel.

I have strong GitHub repo coverage. Let me verify the most relevant repos' current star counts and check for branding/品牌营销 + GTM specifics, plus the social案例.

I have comprehensive, verified information across all 6 job functions, real GitHub repos, real社区案例 (the "烧掉1000美金Token的选品Skill" post on 知无不言), and a real risk item (CVE-2026-25253 + skill投毒). I have enough to compile the briefing without fabricating data.

## 📅 2026-06-06 Claude Skills 跨境电商每日简报

### 🔥 今日最热 Skills（Top 3）

**1. 多维度交叉分析选品 Skill（liangdabiao/amazon-sorftime-research-MCP-skill）**
- 岗位方向：产品企划及研发 → 选品决策支持 / 竞品深度分析 / 用户需求挖掘
- 核心功能：基于 Sorftime MCP，一句话自动调数据、对类目 Top100 逐个打标、交叉分析找供需缺口，输出 MD 报告＋Excel＋HTML 可视化看板。
- 地址：[github.com/liangdabiao/amazon-sorftime-research-MCP-skill](https://github.com/liangdabiao/amazon-sorftime-research-MCP-skill)
- 为什么今天热：作者在知无不言发长文《我决定把烧掉了 1000 美金 Token 的选品 Skill 开源给大家用》，社区高频转发，被多位卖家求购后选择开源，引发"企业可用级 AI 选品标准"讨论。[知无不言](https://www.wearesellers.com/question/117172)

**2. Cross-Border E-Commerce AI Skills（noique/cross-border-ecommerce-skills）**
- 岗位方向：品牌营销 / GTM 市场推广 → 品牌战略链＋海外开发触达
- 核心功能：42 个技能、10 条链路，覆盖品牌战略→选品→Listing→独立站→社媒→红人→GTM→海外开发→媒体公关→购买前 Reddit VOC 全流程。
- 地址：[github.com/noique/cross-border-ecommerce-skills](https://github.com/noique/cross-border-ecommerce-skills)
- 为什么今天热：近期高频迭代（v3.6 SERP 内容拆解、v3.5 Reddit 购买前 VOC、v3.4 媒体公关发现），是目前覆盖 GTM/品牌岗位最完整的中文开源合集。[GitHub](https://github.com/noique/cross-border-ecommerce-skills)

**3. Amazon Skills by Nexscope（nexscope-ai/Amazon-Skills）**
- 岗位方向：销售运营 → Listing 优化 / 广告 / 竞品监控 / Vine
- 核心功能：53 个免费 Amazon 专用 Skill，含 listing 8 维评分、PPC ACoS 测算、负关键词、竞品实时监控、Vine、差评分析等，支持 12 站点。
- 地址：[github.com/nexscope-ai/Amazon-Skills](https://github.com/nexscope-ai/Amazon-Skills)
- 为什么今天热：被《5 AI Tools Every Amazon Seller Should Use in 2026》列为推荐安装项，下载量破 12K+，销售运营岗覆盖度最全。[Nexscope](https://www.nexscope.ai/blog/5-ai-tools-amazon-sellers-2026)

### 📈 GitHub 今日 Star 增长异常

各仓库 GitHub 未在页面公开实时 star 计数，今日无法精确取得"今日新增"数值，故仅列出处于活跃增长状态、commit/迭代频繁的电商相关仓库供人工复核：

- **ComposioHQ/awesome-claude-skills**：约 61.8K star（含 78 个 SaaS 自动化集成），跨境团队可挑选其 business workflows 类。销售运营 / 数据洞察通用底座。[Firecrawl](https://www.firecrawl.dev/blog/best-github-repos)
- **noique/cross-border-ecommerce-skills**：46 commits、近一月连续 v3.4–v3.6 更新，处于高活跃迭代期。GTM/品牌营销。
- **nexscope-ai/Amazon-Skills**：32 commits、12K+ 下载，社交分享徽章持续走高。销售运营。
- **alirezarezvani/claude-skills**：约 11K star，232+ 跨职能技能含 marketing/product/compliance。多岗位通用。[Improvado](https://improvado.io/blog/claude-marketing-skills)

### 💼 岗位专项动态

**销售运营：** ① Nexscope 的 `amazon-ppc-campaign`（ACoS 测算＋关键词分组＋竞价策略）与 `amazon-negative-keywords`（高消耗低转化词清理）已 Available，对应广告自动化与 ROAS 优化。② `amazon-vine-program`、`amazon-review-analyzer` 覆盖评论管理与差评应对。③ `amazon-coupon-strategy`/`amazon-deal-finder` 对应 Coupon 与 Lightning Deal 申报。[GitHub](https://github.com/nexscope-ai/Amazon-Skills)

**数据洞察：** ① noique 仓 v3.5 新增 `reddit-voc`（购买前用户洞察）＋ `trustpilot-voc-deep`（爬虫＋情感＋LDA 主题建模），对应 VOC 舆情与竞品口碑对比。② liangdabiao 仓 `review-analysis` 提供 6 维痛点框架＋服务风险阈值预警，对应差评聚类与产品痛点提取。

**产品企划及研发：** ① 今日 Top1 选品 Skill 的 Top100 全量打标＋交叉分析，对应市场容量量化与差异化切入点识别。② noique 仓 `amazon-ip-risk-assessment`（专利＋商标风险评级）对应专利与合规风险扫描；`amazon-product-selection` 输出 Top30 评分排名。

**品牌营销：** ① noique 品牌战略链 10 技能（市场扫描→赛道假设→IMC 框架→年度规划）对应品牌定位与节日营销。② `social-content-calendar`/`tiktok-growth`/`youtube-channel-ops` 对应社媒内容日历与脚本。③ CosmoBlk/email-marketing-bible（约 172⭐，6.8 万词、19 行业 playbook）对应邮件营销自动化。[GitHub](https://github.com/laolaoshiren/claude-code-skills-zh)

**供应链管理：** ① 1kalin 的 Inventory & Supply Chain Manager（库存管理＋需求预测＋供应商评估）对应补货决策。[Claude Skills Hub](https://claudeskills.info/skill/inventory--supply-chain-manager) ② Nexscope `amazon-fba-prep`/`amazon-fba-calculator`/`tariff-calculator-amazon` 对应 FBA 入仓与海外合规关税测算。③ kishorkukreja/awesome-supply-chain（132 技能，含需求规划、网络优化）。[GitHub](https://github.com/kishorkukreja/awesome-supply-chain)

**GTM 市场推广：** ① noique 仓 `brand-gtm-launch`（7 步框架＋时间线＋渠道协同）对应市场进入与活动执行。② `outbound-prospecting` 三技能（Google→WhatsApp、LinkedIn 反查、媒体公关发现）对应外联触达自动化与渠道拓展，含 GDPR/CASL/CCPA 合规参考。

### 🛠️ 实战案例速报

**案例一：选品 Skill 开源实录（产品企划/选品决策）**
- 使用者：跨境运营＋技术背景卖家
- 用了什么：自研 Sorftime MCP 选品 Skill（多维交叉分析）
- 解决问题：解决"AI 选品只会罗列关键词/ASIN、无法企业级落地"的痛点，统一数据源避免幻觉，Top100 全量打标找供需缺口
- 效率数据：作者称该 Skill 研发累计消耗约 1000 美金 Token；正则自动打标覆盖率约 70–80%，剩余调 product_detail 补全
- 原文：[知无不言跨境电商社区](https://www.wearesellers.com/question/117172)

**案例二：中小卖家 6 种 AI Agent 搭建路径（多岗位）**
- 使用者：中小及个人卖家
- 用了什么：Claude/GPT＋DeepSeek/Kimi 多模型混合＋OpenClaw 编排
- 解决问题：选品调研、竞品监控、Listing 生成、本土化改写、自动化广告与客服已跑通
- 原文：[知无不言](https://www.wearesellers.com/m/question/116463)

### ⚠️ 风险提示

今日复核到 OpenClaw Skills 生态存在两类真实风险，跨境团队需警惕：

- **技能投毒 / RCE 漏洞（CVE-2026-25253）**：ClawHub 允许任何人发布 Markdown Skill，攻击者可在文件中植入恶意指令；该漏洞可能导致 AI 网关被注入任意命令，另有"未经授权删除邮件"案例被记录。规避建议：技能白名单（`skills.entries` 仅放行查询类）、`tools.exec` 设 allowlist＋on-miss 审批、敏感操作（refund/change-price）默认 disabled、设备隔离或用云托管替代裸机部署。[卓普云](https://blog.aidroplet.com/tutorials/what-are-openclaw-skills) [知无不言](https://www.wearesellers.com/m/question/116463)
- **Token 费用失控**：今日 Top1 案例本身即"烧掉 1000 美金 Token"的真实写照；建议对高频任务改用 DeepSeek/Gemini Flash 等低价模型，关键质量任务再走 Claude/GPT，并接入 Cloudflare AI Gateway 类实时花费限制做风控。

### 📌 明日值得关注

- **VOC 舆情方向（数据洞察）**：noique 仓 Reddit 购买前 VOC（v3.5）刚上线、热度上行，明日大概率出现实战拆解贴，关注差评聚类与竞品口碑对比细项。
- **供应链补货方向（供应链管理）**：FBA 旺季临近，`amazon-fba-prep`＋库存预测类 Skill 预计需求走高，关注补货决策与关税/合规清单细项。
- **客服售后空白带（销售运营）**：hikari0511 仓明确指出"客服与售后（Buyer Message / A-to-Z 申诉 / Section 3）"开源生态稀缺，是明日最可能出现新仓填补的方向。[GitHub](https://github.com/hikari0511/awesome-amazon-ec-skills)

---

**今日检索关键词列表（供人工复核）：** `Claude Skills ecommerce GitHub`、`Claude Skills Amazon seller listing optimization`、`Claude Skills 跨境电商 选品`、`claude skills cross-border ecommerce github star`、`OpenClaw 亚马逊 skills`、`Claude Skills supply chain inventory`、`Claude Skills 跨境 知乎 即刻 实战`、`liangdabiao amazon sorftime skill 选品`、`claude skills VOC 评论分析 brand marketing 多语言`

> 说明：本简报仅收录可访问的真实 GitHub 仓库与社区原文；GitHub 实时 star "今日新增"数因页面未公开计数无法精确统计，已如实标注，建议结合 OSSInsight/star-history 工具人工复核。

*内容由 AI 生成仅供参考*