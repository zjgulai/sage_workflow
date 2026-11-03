# 路特星链 (Lute Starlink) 产品与技术架构全景图

元素：Skill 生产与资产闭环 (skills/) ｜ Fail-Closed 治理控制面 (layout/) ｜ FastAPI 后端引擎 (src/backend/) ｜ Next.js 15 产品应用台 (src/frontend/) ｜ 多模型桥接与数据存储  
流向：编译投影与门禁校验 ｜ REST API / 业务调用 ｜ 工作流编排与脚本执行 ｜ 评估优化反馈闭环（虚线） ｜ 外部适配与模型转换（虚线）

```mermaid
flowchart LR
  %% 路特星链 · Lute Starlink  ·  Skill 生产闭环 × Fail-Closed 治理控制面 × 12 页全栈应用台
  subgraph g_gov["Fail-Closed 治理控制面 · layout/ · Catalog ≠ Candidate ≠ Activated"]
    raw_sources["<b>权威分类与图谱源</b><br/>layout/ 手工维护真源<br/>skills_structure.csv (业务分类总表)<br/>discovery_contexts.yaml (双层策略)<br/>graph-node / edge / route-map.csv"]:::gov
    sync_pipeline["<b>归一化与编译管线</b><br/>layout/scripts/sync_*.py<br/>sync → maps → registry<br/>显式 alias 归一 · 禁止推断依赖边"]:::gov
    runtime_registry["<b>Runtime Registry (只读投影)</b><br/>layout/skill_runtime_registry.yaml<br/>84 图节点 · 84 归一化边 · 17 路由行<br/>4 VOC Candidates (Typed Contract)<br/>7 未归图节点隔离于 CATALOG_UNASSIGNED"]:::gov
    gov_gates["<b>S0–S6 门禁与评测套件</b><br/>validate_* & evaluate_*.py<br/>S0 Catalog 闭合 · S1 Recall 评测<br/>S2 VOC 4×4 合同校验 · Pyright 检查"]:::gov
  end
  subgraph g_frontend["Next.js 15 产品矩阵 (:3000)"]
    fe_discover["<b>认知与发现产品群</b><br/>Persuade & Explore Surfaces<br/>/ 首页 · 品牌叙事 · 能力入口<br/>/catalog · 星链广场 · 详情合同<br/>/market · Skill 市场 · 本地安装"]:::frontend
    fe_orchestrate["<b>路由与编排产品群</b><br/>Topology & Intent Routing<br/>/workflows · 业务连廊 · 4 大决策链<br/>/graph · D3 图谱 · 节点探查<br/>/chat · 链上对话 · 意图路由"]:::frontend
    fe_execute["<b>执行与交付产品群</b><br/>Operate & Verdict Surfaces<br/>/run · 执行工作台 · 四步闭环<br/>/reports · 裁决报告 · PDF 导出<br/>/login · 认证 · Cmd+K 检索"]:::frontend
    fe_govern["<b>治理与演进产品群</b><br/>Read & Telemetry Surfaces<br/>/diagnostic · 诊断中心 · 六维雷达<br/>/ecosystem · 生态报告 · 域深度<br/>/roadmap · 路线图 · 覆盖矩阵"]:::frontend
  end
  creator["<b>lute-skills-creator</b><br/>skills/lute-skills-creator/<br/>RED → GREEN → CSO 触发<br/>Universal Skill Schema v1.1<br/>validate-skill.py 结构校验"]:::factory
  eval_opt["<b>lute-skills-eval & opt</b><br/>六维质量评估 ⇄ 自动优化闭环<br/>Schema / Frontmatter / Body / 方法论<br/>准入门槛 Score >= 85 · 零错误"]:::factory
  catalog_assets["<b>Skills 正式资产库 & _shared</b><br/>skills/ (81) · entrypoints (72)<br/>7 大业务域 · 5 大 Hub 编排器<br/>_shared: llm_pipeline / data_validator"]:::factory
  model_bridge["<b>跨模型联盟与孵化区</b><br/>convert-for-model.py · 孵化区<br/>原生：Claude · Kimi · Cursor<br/>桥接：GPT · MiniMax | under_review"]:::ext
  api_services["<b>领域查询与路由服务</b><br/>src/backend/app/api/ + services/<br/>SkillIndex · Catalog 检索 · Hub 聚合<br/>ContextRouting · 通用澄清 vs VOC 候选路由<br/>GraphData · 84 节点/边与 4 条工作流"]:::backend
  runner_engine["<b>工作流与执行引擎</b><br/>Workspaces · Uploads · SkillRunner · Reports<br/>Workspace → Upload → SkillRunner → Report<br/>子进程沙箱调度 scripts/core.py & run.py<br/>生成 Go/Hold/No-Go 裁决、证据链与 PDF 报告"]:::backend
  db_adapters["<b>SQLite 持久化 & 外部适配器</b><br/>data/lute.db (SQLAlchemy) · app/adapters/<br/>SQLite ORM · Workspace / Run / Job / User<br/>BaseAdapter · Amazon · Reddit · YouTube<br/>Auth & Audit · JWT 认证 · RBAC · 安全审计"]:::ext
  creator --> eval_opt
  eval_opt -.->|"YAML 评估回写与自动优化"| creator
  eval_opt --> catalog_assets
  catalog_assets -.-> model_bridge
  raw_sources --> sync_pipeline
  catalog_assets -->|"扫描 81 Skills 元数据"| sync_pipeline
  sync_pipeline --> runtime_registry
  runtime_registry --> gov_gates
  raw_sources -->|"分类与路由表"| api_services
  runtime_registry -->|"Candidate 策略与图谱"| api_services
  catalog_assets -->|"调度 72 标准脚本"| runner_engine
  api_services --> runner_engine
  runner_engine --> db_adapters
  api_services -->|"/api/home · /skills"| fe_discover
  api_services -->|"/workflows · /graph · /chat"| fe_orchestrate
  runner_engine -->|"/workspaces · /uploads · /reports"| fe_execute
  db_adapters -->|"统计聚合与安全审计"| fe_govern
  linkStyle 0 stroke:#6fdc8c,stroke-width:1.5px
  linkStyle 1 stroke:#e8b25d,stroke-width:1.5px
  linkStyle 2 stroke:#6fdc8c,stroke-width:1.5px
  linkStyle 3 stroke:#b48cff,stroke-width:1.5px
  linkStyle 4 stroke:#6fdc8c,stroke-width:1.5px
  linkStyle 5 stroke:#6fdc8c,stroke-width:1.5px
  linkStyle 6 stroke:#6fdc8c,stroke-width:1.5px
  linkStyle 7 stroke:#6fdc8c,stroke-width:1.5px
  linkStyle 8 stroke:#6fdc8c,stroke-width:1.5px
  linkStyle 9 stroke:#6fdc8c,stroke-width:1.5px
  linkStyle 10 stroke:#5ad1e6,stroke-width:1.5px
  linkStyle 11 stroke:#5ad1e6,stroke-width:1.5px
  linkStyle 12 stroke:#5ad1e6,stroke-width:1.5px
  linkStyle 13 stroke:#79a8ff,stroke-width:1.5px
  linkStyle 14 stroke:#79a8ff,stroke-width:1.5px
  linkStyle 15 stroke:#5ad1e6,stroke-width:1.5px
  linkStyle 16 stroke:#79a8ff,stroke-width:1.5px
  classDef factory fill:#0e141b,stroke:#e8b25d,color:#c9d1d9
  classDef gov fill:#0e141b,stroke:#6fdc8c,color:#c9d1d9
  classDef backend fill:#0e141b,stroke:#5ad1e6,color:#c9d1d9
  classDef frontend fill:#0e141b,stroke:#79a8ff,color:#c9d1d9
  classDef ext fill:#0e141b,stroke:#b48cff,color:#c9d1d9
  classDef none fill:#0e141b,stroke:#3a4450,color:#c9d1d9
  style g_gov fill:transparent,stroke:#6fdc8c,stroke-dasharray:0,color:#6fdc8c
  style g_frontend fill:transparent,stroke:#79a8ff,stroke-dasharray:5 4,color:#79a8ff
```
