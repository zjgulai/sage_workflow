
# 跨境电商 Skills 前沿跟踪 MECE 萃取报告

- 源文档：`/Users/pray/project/lute_skills_starlink/core_skills_library/跨境电商SKills前沿应用跟踪.md`
- 萃取方法：`skills/mece-knowledge-extractor` 的 Core Schema 思路，按「业务模块 × 任务节点」双轴重组。
- 覆盖范围：文档内 `Week_12` 到 `2026-04-02` 的多期简报、岗位动态、案例、风险与明日关注。
- 交付物：本报告 + `跨境电商Skills前沿应用跟踪-MECE-skus.csv`
- 去重规则：同一 Skill 在多期重复出现时合并为一条 SKU；平台级套件与任务级工作流分开建模，避免把“平台”与“子能力”混写成同一条。

## 萃取结论

本次共抽取 **27** 条 SKU，可归入 **7 个业务模块**。信号最强的不是单点小工具，而是三类组合：

1. **选品与竞品情报自动化**：Sorftime MCP 供需矩阵、热榜+1688 比价、ASIN/搜索结果结构化抓取，已经形成从市场扫描到机会排序的连续链路。
2. **跨境执行平台化**：Accio Work、悟空、nexu 代表“平台/桌面端 + 预装 Skills”路线，目标是把一人公司的执行面扩到建站、上架、谈判、投放和复盘。
3. **风险治理前置化**：文档中的高频风险不是业务逻辑本身，而是第三方 Skill 供应链、Token 成本、高权限环境和平台风控，因此安全与成本控制必须被当成独立任务节点，而不是附录注释。

## 业务模块总览

| 业务模块 | 典型任务节点 | SKU 数量 | 观察摘要 |
| --- | --- | ---: | --- |

| 市场与选品 | 趋势与类目研究 / 竞品与供需分析 | 4 | 高频出现于选品、竞品、热榜与评论痛点分析，是当前最成熟的跨境 Skill 场景。 |
| 供应链与采购 | 寻源比价与供应商触达 / 谈判与合规采购 | 5 | 从供应商发现、背景调查到采购审批，开始从单点自动化走向角色协作。 |
| 商品与上架 | Listing与素材 | 3 | Listing、SEO、多语言内容生成已出现较强可复用模板和量化案例。 |
| 流量与增长 | 广告投放与巡检 / 内容与独立站GTM | 5 | 广告巡检、社区冷启动和多语言营销内容是最容易直接看到 ROI 的增长链路。 |
| 运营与客户 | 客服与监控 | 3 | 重点在舆情监控、知识沉淀与经营复盘，帮助团队持续积累而非只做一次性执行。 |
| 生态与基础设施 | 趋势与类目研究 / 安全合规与成本控制 | 4 | 目录、套件、管理器决定了 Skill 的发现效率与编排效率。 |
| 风险与治理 | 安全合规与成本控制 | 3 | 安全审计、预算治理、权限边界是所有自动化真正落地前的硬门槛。 |

## 任务节点地图


```mermaid
flowchart LR
  subgraph intel [市场与选品]
    T1[趋势与类目研究]
    T2[竞品与供需分析]
  end
  subgraph supply [供应链与采购]
    T3[寻源比价与供应商触达]
    T4[谈判与合规采购]
  end
  subgraph listing [商品与上架]
    T5[Listing与素材]
  end
  subgraph growth [流量与增长]
    T6[广告投放与巡检]
    T7[内容与独立站GTM]
  end
  subgraph ops [运营与客户]
    T8[客服与监控]
  end
  subgraph risk [风险与治理]
    T9[安全合规与成本控制]
  end
  intel --> supply --> listing --> growth --> ops
  risk -.-> intel
  risk -.-> supply
  risk -.-> growth
  risk -.-> ops
```

## 市场与选品

本模块共 **4** 条 SKU。重点任务节点：趋势与类目研究、竞品与供需分析。

| 场景 | 典型任务节点 | 代表 Skill / Workflow | 主要产出 | 关键依赖 |
| --- | --- | --- | --- | --- |
| Sorftime MCP 驱动的亚马逊选品供需矩阵工作流 | 竞品与供需分析 | 亚马逊选品供需矩阵 Skill | 选品报告、供需矩阵、竞品对比、PRD 输入。 | Sorftime MCP；Claude Code；Excel；HTML dashboard |
| 亚马逊搜索结果与 ASIN 竞品结构化抓取工作流 | 竞品与供需分析 | amazon-product-search-api-skill + Amazon Competitor Analyzer | 竞品结构化表、价格带对比、市场空位清单。 | OpenClaw；ClawHub；Search API；Competitor Analyzer |
| 亚马逊热榜联动 1688 比价的选品雷达工作流 | 趋势与类目研究 | 悟空 选品雷达 Skill | 热榜机会池、比价清单、选品优先级建议。 | 悟空平台；榜单抓取；1688 比价能力 |
| OpenClaw 自定义选品 Agent 的爆款与侵权双筛工作流 | 竞品与供需分析 | OpenClaw + 自定义选品 Agent | 候选品池、侵权风险提示、上新优先级。 | OpenClaw；自定义 Agent；市场与法务规则库 |

| SKU | 触发条件 | 核心执行逻辑 | 主要风险/约束 | 证据类型 | 来源 |
| --- | --- | --- | --- | --- | --- |
| CBE-001 Sorftime MCP 驱动的亚马逊选品供需矩阵工作流 | 需要在类目 Top100 中快速识别供需缺口、评论痛点与新品切入机会时启用。 | 抓取类目与评论数据，做全量属性打标，交叉生成供需矩阵，再按 RICE 与市场规模40%+技术可行性30%+品牌匹配30% 排序，输出选品结论与 PRD 输入。 | 依赖高质量类目数据与评论数据；打磨成本高，已有高 Token 消耗案例。 | 社区热帖；岗位动态；实战案例 | https://www.wearesellers.com/question/117172; https://github.com/zach22-1999/amazon-skills/tree/main/zach-product-research |
| CBE-002 亚马逊搜索结果与 ASIN 竞品结构化抓取工作流 | 需要把关键词搜索结果或指定 ASIN 转成可比较的结构化字段时启用。 | 按关键词或 ASIN 抓取标题、价格、评分、评论量等字段，生成竞品对比表，再辅助识别价格带、弱点与市场空位。 | 部分 Skill 只有目录页或社区二次传播，稳定仓库地址与长期维护性不完全透明。 | Top Skill；社区目录；岗位动态 | https://clawskills.sh/skills/phheng-amazon-product-search-api-skill; https://juejin.cn/post/7621374291867090954; https://juejin.cn/post/7619524626256117801 |
| CBE-003 亚马逊热榜联动 1688 比价的选品雷达工作流 | 需要用热榜验证市场热度，并同步回看中国供给端成本与可行性时启用。 | 自动抓取热榜与高潜关键词，再与 1688 供给端做同款与成本比对，输出可做、可卖、可采的机会池。 | 部分能力处于邀测或企业内测阶段，实际可用性与开放范围仍待验证。 | 产品发布；岗位动态 | https://www.sina.cn/news/detail/5277627912815345.html |
| CBE-004 OpenClaw 自定义选品 Agent 的爆款与侵权双筛工作流 | 新品立项前，需要同时做爆款命中率提升和侵权风险规避时启用。 | 把市场分析、竞品扫描与侵权检测合成一个串行工作流，先筛机会，再筛风险，压缩从找品到上新决策的周期。 | 侵权检测不能替代正式法务审核；若数据抓取范围过宽，也会放大成本与噪音。 | 实战案例 | https://www.ingstart.com/blog/45329.html |

## 供应链与采购

本模块共 **5** 条 SKU。重点任务节点：寻源比价与供应商触达、谈判与合规采购。

| 场景 | 典型任务节点 | 代表 Skill / Workflow | 主要产出 | 关键依赖 |
| --- | --- | --- | --- | --- |
| Alibaba Supplier Outreach 供应商外联自动化工作流 | 寻源比价与供应商触达 | alibaba-supplier-outreach | 供应商名单、首轮外联消息、触达记录。 | LaunchFast；awesome-openclaw-skills 目录；外联模板 |
| Accio + CJ 的一件代发供应商匹配与上架联动工作流 | 寻源比价与供应商触达 | Accio Work Dropshipping Agent | 供应商匹配结果、商品上架、基础 SEO 内容。 | Accio Work；CJ；Shopify API |
| 1688 供应商背景调查与排雷工作流 | 谈判与合规采购 | 悟空 供应商背景调查 Skill | 供应商画像、风险提示、准入建议。 | 悟空平台；供应商调查 Skill |
| Odoo ERP 采购自动化三 Agent 协同工作流 | 谈判与合规采购 | inventory_analyst + procurement_specialist + approval_coordinator | 补货建议、采购单、审批记录。 | OpenClaw；Odoo；多 Agent 协同 |
| agency-agents 中文版供应链部智能体矩阵 | 谈判与合规采购 | 库存预测专家 + 供应商评估专家 + 物流路线专家 | 备货建议、供应商评分、物流优化建议。 | agency-agents-zh；角色化 Agent |

| SKU | 触发条件 | 核心执行逻辑 | 主要风险/约束 | 证据类型 | 来源 |
| --- | --- | --- | --- | --- | --- |
| CBE-007 Alibaba Supplier Outreach 供应商外联自动化工作流 | 需要批量寻找阿里巴巴供应商并自动生成首轮外联信息时启用。 | 从供应商平台筛候选，再自动生成外联邮件或消息，减少首轮触达的人肉搜集与文案准备。 | 首轮外联自动化容易带来低质量触达，需要加人工筛选与模板治理。 | 社区目录；岗位动态 | https://github.com/VoltAgent/awesome-openclaw-skills |
| CBE-008 Accio + CJ 的一件代发供应商匹配与上架联动工作流 | 需要在选品确认后，快速完成供货匹配、商品上架与独立站联动时启用。 | 先根据市场洞察筛品，再自动匹配 CJ 供应商，把供货信息直接推入独立站上架和基础 SEO 流程，缩短从找货到上架的距离。 | 依赖平台集成稳定性；一件代发适用品类有限，仍需人工核验履约与利润。 | 岗位动态；实战案例 | https://www.qbitai.com/2026/03/391584.html |
| CBE-009 1688 供应商背景调查与排雷工作流 | 已经找到候选供应商，但需要在准入前做背景核验和风险排雷时启用。 | 对候选供应商做多维背景调查，筛掉高风险主体，再把可信供应商进入下一步报价与谈判。 | 若外部背景数据不足，调查结论可能偏弱，不能替代正式尽调与合同审查。 | 岗位动态 | https://www.sina.cn/news/detail/5277627912815345.html; https://github.com/jnMetaCode/agency-agents-zh |
| CBE-010 Odoo ERP 采购自动化三 Agent 协同工作流 | 企业已经有 ERP，希望把补货判断、采购动作和审批流串起来时启用。 | 由库存分析 Agent 判缺货与补货需求，采购 Agent 起草采购动作，审批 Agent 负责人工确认与流程闭环。 | 更适合已有 ERP 基础的团队；审批与权限控制做不好时反而会扩大误下单风险。 | 案例拆解 | https://ecosire.com/blog/openclaw-vs-crewai-comparison |
| CBE-011 agency-agents 中文版供应链部智能体矩阵 | 需要把供应链环节拆成角色化专家协作，而不是单一通用 Agent 时启用。 | 用库存预测、供应商评估与物流路线三个角色分别处理需求预测、供应商准入和履约路径，把复杂供应链问题拆给专业角色。 | 更像角色模板库，真正落地还需要团队自备数据接口与流程边界。 | GitHub 仓库更新；岗位动态 | https://github.com/jnMetaCode/agency-agents-zh |

## 商品与上架

本模块共 **3** 条 SKU。重点任务节点：Listing与素材。

| 场景 | 典型任务节点 | 代表 Skill / Workflow | 主要产出 | 关键依赖 |
| --- | --- | --- | --- | --- |
| 亚马逊五点描述优化 Skill | Listing与素材 | 亚马逊五点描述优化 Skill | 五点描述、多语言文案、评分提升建议。 | OpenClaw / 龙虾 Skill；结构化文案模板 |
| nexu 多平台多语言 Listing 批量生成工作流 | Listing与素材 | nexu 桌面客户端 + 预装 Skills | 多语言 Listing、跨平台商品详情、团队协作入口。 | nexu；OpenClaw；预装 Skills；IM 集成 |
| claude-seo / GEO 商品页与独立站 SEO 工作流 | Listing与素材 | claude-seo + geo-seo-claude | SEO 审计、页面优化建议、结构化数据、关键词布局。 | claude-seo；geo-seo-claude；awesome-agent-skills |

| SKU | 触发条件 | 核心执行逻辑 | 主要风险/约束 | 证据类型 | 来源 |
| --- | --- | --- | --- | --- | --- |
| CBE-012 亚马逊五点描述优化 Skill | 已有商品卖点与参数，但 Listing Bullet Points 质量低、转化弱时启用。 | 把亚马逊 Bullet Points 的结构化写法固化为可复用方法论，对输入卖点进行重排、强化与转化导向表达。 | 适合优化文案表达，不等于自动解决图片、价格、评论等转化问题。 | 公开案例；量化效果验证 | https://www.53ai.com/news/tishicijiqiao/2026033012345.html |
| CBE-013 nexu 多平台多语言 Listing 批量生成工作流 | 需要在 Amazon、Shopee、TikTok Shop 等平台快速批量生成多语言 Listing 时启用。 | 通过桌面客户端和预装 Skills，把商品参数从飞书/微信/Slack 等入口发给 Agent，自动生成多语言 Listing 并分发到多个电商平台。 | 桌面端基础设施本身也是运维对象；批量生成前仍需定义品牌与合规基线。 | GitHub 仓库；公开案例 | https://github.com/nexu-io/nexu |
| CBE-014 claude-seo / GEO 商品页与独立站 SEO 工作流 | 需要同时优化商品页 SEO、hreflang、多语言内容和 AI Search 曝光时启用。 | 围绕技术 SEO、竞品页对比、程序化落地页与结构化数据生成，把跨境站点的自然流量和 AI 搜索可见性纳入统一工作流。 | 更偏站点和页面优化，不会自动提供平台内广告流量；需要真实站点内容基础。 | GitHub 仓库；岗位动态；目录收录 | https://github.com/AgriciDaniel/claude-seo; https://github.com/zubair-trabzada/geo-seo-claude; https://github.com/VoltAgent/awesome-agent-skills |

## 流量与增长

本模块共 **5** 条 SKU。重点任务节点：广告投放与巡检、内容与独立站GTM。

| 场景 | 典型任务节点 | 代表 Skill / Workflow | 主要产出 | 关键依赖 |
| --- | --- | --- | --- | --- |
| 营销技能包驱动的多语言内容与广告素材生产工作流 | 内容与独立站GTM | marketingskills + master-marketing + CRAFT 营销团队范式 | 广告文案、邮件序列、社媒内容、增长实验方案。 | marketingskills；master-marketing；CRAFT 范式 |
| OpenClaw + n8n 广告数据巡检与飞书预警工作流 | 广告投放与巡检 | OpenClaw n8n 广告数据巡检 Skill | 异常告警、处理建议、巡检日志。 | OpenClaw；Webhook；n8n；Feishu |
| Amazon Ad Position Monitor 广告位实时监控工作流 | 广告投放与巡检 | Amazon Ad Position Monitor | 竞品广告位告警、价格变化提示、业务解读。 | OpenClaw；Pangolinfo SERP API；SQLite；Claude API |
| E-Commerce Price Monitoring & Competitive Intelligence Skill | 广告投放与巡检 | ecommerce-price-monitor | 价格预警、历史价格追踪、竞争情报。 | openclaw/skills；抓取代理；价格监控规则 |
| 社区冷启动与潜客外联自动化工作流 | 内容与独立站GTM | outreach-and-prospecting + solo-community-outreach + uSpeedo | 社区回复清单、外联消息、触达计划。 | ClawSkills；uSpeedo；prospecting skills |

| SKU | 触发条件 | 核心执行逻辑 | 主要风险/约束 | 证据类型 | 来源 |
| --- | --- | --- | --- | --- | --- |
| CBE-015 营销技能包驱动的多语言内容与广告素材生产工作流 | 需要批量生成广告文案、邮件序列、社媒内容与增长实验方案时启用。 | 把 ad creative、social content、email sequence、copywriting 与增长实验组合成一个内容中台，用于跨平台多语言生产与投放前准备。 | 素材生成快于审核能力时，容易造成品牌口径漂移与低质量批量投放。 | 目录收录；社媒传播；岗位动态 | https://github.com/coreyhaines31/marketingskills; https://www.facebook.com/ty.shane.howell.2025/posts/10-claude-code-skills-that-replaced-my-entire-marketing-teambookmark-this-youll-/1482471550126347/; https://www.youtube.com/watch?v=Pu8Yfxvd2p4 |
| CBE-016 OpenClaw + n8n 广告数据巡检与飞书预警工作流 | 需要对 ROAS、花费和异常消耗做小时级无人值守监控时启用。 | 定时抓取广告数据，按 ROAS 或花费阈值识别异常，再生成处理建议并推送到飞书群，实现广告计划巡检自动化。 | 阈值设置不合理时容易产生大量噪音告警；自动建议仍需人工确认再执行。 | Top Skill；岗位动态 | https://www.53ai.com/news/Openclaw/2026031929351.html |
| CBE-017 Amazon Ad Position Monitor 广告位实时监控工作流 | 需要在 Top of Search 竞争激烈时，对竞品广告位与价格动作做近实时预警时启用。 | 按关键词分层设定监控频率，异步抓取广告位与价格变化，识别新入榜、Top1 易主或价格骤降，再附加 Claude 生成的业务解读。 | 频繁 SERP 抓取会带来 API 成本与风控压力，监控范围必须按关键词价值做分层。 | Top Skill；公开教程；实战案例 | https://dev.to/loopsthings/amazon-ad-position-monitoring-with-open-claw-pangolinfo-serp-api-1ao8 |
| CBE-018 E-Commerce Price Monitoring & Competitive Intelligence Skill | 需要监控 Amazon、eBay、AliExpress 等公开价格变化并输出竞争情报时启用。 | 定向抓取竞品价格、促销与历史变化，生成价格预警与历史曲线，为跟价、促销和情报复盘提供输入。 | 高频抓取会带来限流、代理费用和平台风控风险，建议只做定向 SKU 监控。 | Top Skill；官方 Skill 仓库 | https://github.com/openclaw/skills/tree/main/skills/g4dr/ecommerce-price-monitor/SKILL.md |
| CBE-019 社区冷启动与潜客外联自动化工作流 | 新品冷启动、渠道合作或潜客开拓阶段，需要批量发现讨论场景并生成外联动作时启用。 | 先在 Reddit、HN、Product Hunt 或潜客数据库中搜机会，再生成价值型回复、冷启动外联内容和后续跟进链路。 | 自动外联最容易引发低质 spam 与平台封禁，需要节奏控制与人工复核。 | Top Skill；岗位动态；目录收录 | https://clawskills.sh/openclaw/integrations/reddit; https://clawskills.sh/integrations/reddit; https://www.reddit.com/r/aiagents/comments/1r66sab/guide_where_to_find_ai_agent_skills_openclaw |

## 运营与客户

本模块共 **3** 条 SKU。重点任务节点：客服与监控。

| 场景 | 典型任务节点 | 代表 Skill / Workflow | 主要产出 | 关键依赖 |
| --- | --- | --- | --- | --- |
| social-sentiment 驱动的社媒舆情与 VOC 监控工作流 | 客服与监控 | social-sentiment | 情绪分析、VOC 聚类、热点词。 | social-sentiment；ClawSkills；抓取工具 |
| 聊天记录与 SOP 转知识库的自动周报/巡检工作流 | 客服与监控 | OpenClaw + 自定义知识沉淀/巡检工作流 | 自动周报、异常巡检、知识库条目。 | OpenClaw；知识沉淀工作流 |
| claude-ecom 订单 CSV 业务复盘工作流 | 客服与监控 | claude-ecom | 复盘报告、KPI 诊断、行动建议。 | claude-ecom；CSV 解析；awesome-agent-skills |

| SKU | 触发条件 | 核心执行逻辑 | 主要风险/约束 | 证据类型 | 来源 |
| --- | --- | --- | --- | --- | --- |
| CBE-020 social-sentiment 驱动的社媒舆情与 VOC 监控工作流 | 需要把 Reddit、X、Instagram 的口碑与情绪变化用于选品或品牌监控时启用。 | 统一抓取多平台讨论与评论，做情绪聚类和热词归因，再把口碑变化回流给运营、营销和产品团队。 | 公开舆情不等于购买意图，需结合站内销量与广告数据才能形成可执行决策。 | Top Skill；岗位动态 | https://clawskills.sh/openclaw/integrations/reddit; https://clawskills.sh/integrations/reddit |
| CBE-021 聊天记录与 SOP 转知识库的自动周报/巡检工作流 | 团队经验分散在飞书群、聊天记录和 SOP 中，需要沉淀为可复用巡检与周报时启用。 | 把飞书群聊天、业务 SOP 和异常阈值转换为结构化知识，再驱动自动周报与决策巡检，减少经验断层。 | 原始聊天噪音大，若没有抽取模板和权限控制，容易把低质量内容也沉淀进去。 | 实战案例 | https://m.okjike.com/users/1c98f9e0-059e-4e31-bb57-e10e032de00d |
| CBE-022 claude-ecom 订单 CSV 业务复盘工作流 | 需要把订单或销售 CSV 快速转成 30/90/365 天经营复盘和行动建议时启用。 | 读取订单与销售数据后，自动拆 KPI、识别问题与机会，再生成业务复盘与下一步行动计划。 | 只适用于字段较完整、指标定义清晰的数据集；若 CSV 未脱敏，不宜直接用于外部托管环境。 | Top Skill；目录收录；岗位动态 | https://github.com/takechanman1228/claude-ecom; https://github.com/BehiSecc/awesome-claude-skills; https://github.com/VoltAgent/awesome-agent-skills |

## 生态与基础设施

本模块共 **4** 条 SKU。重点任务节点：趋势与类目研究、安全合规与成本控制。

| 场景 | 典型任务节点 | 代表 Skill / Workflow | 主要产出 | 关键依赖 |
| --- | --- | --- | --- | --- |
| Accio Work 全流程跨境电商 Agent 套件 | 趋势与类目研究 | Accio Work | 定位报告、Shopify 站点、上架素材、供应商清单、营销动作。 | Accio Work；Shopify API；CJ；Gmail；营销渠道接入 |
| 悟空跨境电商 OPT Skill 套件 | 趋势与类目研究 | 悟空 跨境电商 OPT Skill 套件 | 选品雷达结果、卖点素材、测试反馈、供应商画像。 | 悟空平台；企业安全沙箱；跨境 Skill 套件 |
| 跨境电商 Skill 发现与装配基础设施 | 趋势与类目研究 | awesome-openclaw-skills + ClawHub + awesome-agent-skills + Skill Store | Skill 候选池、装配清单、优先级列表。 | VoltAgent/awesome-openclaw-skills；awesome-agent-skills；BehiSecc/awesome-claude-skills；Skill Store |
| skills-mgr 驱动的项目级 Skill 编排与上下文治理 | 安全合规与成本控制 | skills-mgr | Skill 配置集、项目级启停策略。 | skills-mgr |

| SKU | 触发条件 | 核心执行逻辑 | 主要风险/约束 | 证据类型 | 来源 |
| --- | --- | --- | --- | --- | --- |
| CBE-005 Accio Work 全流程跨境电商 Agent 套件 | 一人团队或轻团队希望以平台内置 Agent 覆盖选品、建站、上架、推广和采购闭环时启用。 | 调用平台内置电商专家、网店运营与一件代发等 Agent，把市场研究、选品定位、建站上架、广告投放和供应商谈判串成统一执行闭环。 | 平台闭环强，但账号授权和数据主权评估要求高，海外合规压力也更大。 | 产品发布；岗位动态；实战案例 | https://finance.sina.com.cn/tob/2026-03-24/doc-inhsaeyx3500822.shtml; https://www.qbitai.com/2026/03/391584.html; https://channelx.world/2026/03/alibaba-international-launches-accio-work-an-enterprise-ai-agent/; https://www.houdao.com/d/6140-Accio-Work-Alibaba-Launches-EnterpriseLevel-AI-Agent-to-Automate-Global-Ecommerce-Business |
| CBE-006 悟空跨境电商 OPT Skill 套件 | 企业团队希望在可审计沙箱里把选品、物料制作与卖点测试合成一人作业流时启用。 | 把选品雷达、供应商调查、营销物料与卖点测试封装成一套企业内可追踪的运营系统，把原本一周的动作压缩到一个下午。 | 更偏企业端封闭环境，开放性与可移植性弱于开源生态。 | 产品发布；媒体报道 | https://www.sina.cn/news/detail/5277627912815345.html |
| CBE-023 跨境电商 Skill 发现与装配基础设施 | 需要快速发现可复用 Skill、验证是否已有现成方案，并建立候选池时启用。 | 把官方目录、聚合仓库与 Skill Store 当成发现层，先按岗位与任务节点筛候选，再决定是否装配、二次封装或放弃。 | 目录是发现层，不等于审计层；聚合仓库的高热度不能直接替代安全验证。 | 生态观察；Star 异常；岗位动态 | https://github.com/VoltAgent/awesome-openclaw-skills; https://github.com/VoltAgent/awesome-agent-skills; https://github.com/BehiSecc/awesome-claude-skills; https://clawskills.sh/ |
| CBE-024 skills-mgr 驱动的项目级 Skill 编排与上下文治理 | 团队已安装大量通用 Skill，出现触发混乱、上下文污染或项目切换成本上升时启用。 | 按项目或场景启停不同 Skill 组合，把高频但不相关的 Skill 隔离出当前上下文，降低噪音、成本和误触发。 | 解决的是编排问题，不会自动解决 Skill 质量问题；仍需人工定义好场景边界。 | Top Skill；社区讨论；GitHub 仓库 | https://github.com/xingkongliang/skills-manager; https://www.reddit.com/r/ClaudeAI/comments/1s6z61t/i_got_tired_of_100_skills_cluttering_my_ai_coding/ |

## 风险与治理

本模块共 **3** 条 SKU。重点任务节点：安全合规与成本控制。

| 场景 | 典型任务节点 | 代表 Skill / Workflow | 主要产出 | 关键依赖 |
| --- | --- | --- | --- | --- |
| 第三方 Skill 安全扫描与来源审计工作流 | 安全合规与成本控制 | ClawSecure / Snyk Skill Security Scanner / Agent Trust Hub / curated-not-audited 审计流 | 审计结论、风险清单、允许/拒绝决定。 | ClawSecure；Snyk；Agent Trust Hub；awesome-openclaw-skills 安全声明 |
| Token 预算上限与沙箱隔离治理工作流 | 安全合规与成本控制 | 预算上限 + 测试环境小跑 + Docker/VM 隔离 + 二次确认 | 预算策略、隔离部署、审计日志、审批节点。 | openclaw.json；Docker；VM；人工审批节点 |
| 平台风控与最小权限账号治理工作流 | 安全合规与成本控制 | Shadow Agency 治理 + 平台封号规避 + 数据主权评估 | 权限矩阵、风险白名单、人工确认规则。 | 权限管理；合规策略；人工复核 |

| SKU | 触发条件 | 核心执行逻辑 | 主要风险/约束 | 证据类型 | 来源 |
| --- | --- | --- | --- | --- | --- |
| CBE-025 第三方 Skill 安全扫描与来源审计工作流 | 准备安装第三方 Skill，尤其涉及店铺、广告、支付、邮件和供应商数据时必须启用。 | 先核实来源，再扫描 SKILL.md 与脚本权限，必要时比对公开恶意 Skill 名单和已审计数据库，最后再决定是否进入测试或生产。 | 目录高热度不等于安全；供应链攻击与恶意 Skill 包已被多次提及。 | 风险提示；官方安全声明；发布公告 | https://github.com/VoltAgent/awesome-openclaw-skills; https://www.knoxnews.com/press-release/story/161547/clawsecure-the-only-complete-security-solution-for-openclaw-agents/; https://m.36kr.com/p/3726913044199814 |
| CBE-026 Token 预算上限与沙箱隔离治理工作流 | 执行长链路 Agent 或高频抓取 Skill 前，尤其要接触敏感数据或外部系统时启用。 | 先在测试环境小批量跑通，再设置 Token 上限与敏感动作二次确认，并用 Docker/VM 隔离运行环境，减少数据裸奔与费用失控。 | 没有预算和隔离时，长链路任务会同时放大成本、泄露和误操作风险。 | 风险提示；真实事故；成本案例 | https://m.36kr.com/p/3726913044199814; https://www.53ai.com/news/tishicijiqiao/2026033012345.html; https://www.woshipm.com/ai/6363623.html |
| CBE-027 平台风控与最小权限账号治理工作流 | Skill 或 Agent 需要接触 Amazon 后台、广告账户、采购与支付环境时必须启用。 | 把主账号隔离为只读或最少用子账号访问，给发邮件、改价格、下采购单等动作加人工确认，并按目标市场检查 GDPR 等数据主权要求。 | 一旦把高权限主账号直接交给未经隔离的 Skill，平台封号与数据泄露风险会叠加。 | 风险提示；平台政策风险；数据主权观察 | https://www.vccafe.com/2026/03/24/the-ai-agent-wars-and-what-founders-and-investors-need-to-know/; https://github.com/openclaw/skills/tree/main/skills/g4dr/ecommerce-price-monitor/SKILL.md; https://www.producthunt.com/products/agent-skills-3 |

## 横切结论


### 1. 最值得优先复用的节点

- **竞品与供需分析**：来源最密集，且既有完整平台方案，也有单点抓取 Skill，适合先沉淀为标准化研究 SOP。
- **Listing 与素材**：已经出现明确量化案例，如五点描述优化与多语言 Listing 批量生成，ROI 最容易向业务解释。
- **广告投放与巡检**：小时级巡检和竞价监控已经可做成低人力、高频运行的守护型工作流。

### 2. 当前仍显著偏弱的节点

- **客服自动化本体**：文档里更多是舆情、知识沉淀和巡检，而不是成熟的售后客服闭环 Skill。
- **供应链合规采购深水区**：有背景调查、采购 Agent 和角色矩阵，但真正涉及合同、质检、合规文件解析的公开成熟 Skill 仍少。
- **跨境 GTM 深层策略**：外联与内容生成很多，但市场进入、渠道打法、地区差异化仍以通用 GTM Skill 为主，垂直跨境沉淀不足。

### 3. 适合后续继续深化的字段

- 可在下一版 CSV 中追加 `maturity_level`、`ownership_model`（开源/目录/闭源平台）、`verification_strength`（案例强/目录弱）三个字段，便于后续做二次筛选。
- 若后续要接 RAG 或知识库，建议从本 CSV 再拆出 `source_ref` 和 `domain_tags`，与 `mece-knowledge-extractor` 的 Core/Flex Schema 完整对齐。

## 附录：去重与映射原则


- **平台级套件单独保留**：如 `Accio Work`、`悟空 OPT`、`nexu`，它们代表的是整个平台或桌面端能力，不与其子流程（如供应商匹配、Listing 生成）混为一条。
- **同名重复报道只留一条**：如选品供需矩阵、`claude-seo`、`claude-ecom` 在多期出现时，只保留一条主 SKU，并把多期来源并入 `source_urls` 或 `source_title_or_anchor`。
- **风险单独建模**：安全、成本、最小权限并非“附属建议”，而是跨境场景下会直接改变部署方式的独立知识单元，因此作为 `风险与治理` 模块单列。
