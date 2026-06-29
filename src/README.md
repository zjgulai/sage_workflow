# 路特星链 (Lute StarLink) — 开发指南

让每一个业务问题上链解决，提效业务、替代业务。

## 项目结构

```
src/
├── frontend/   # Next.js 15 Web 应用 (11 页面)
│   ├── app/            # 页面路由 + 全局样式
│   ├── components/     # UI 组件 (AppShell/Topbar/Sidebar)
│   └── lib/            # API 客户端 / 类型 / 常量 / hooks
├── backend/    # FastAPI 后端 (23 端点)
│   └── app/
│       ├── api/        # REST 端点 (7 个模块)
│       ├── services/   # 数据服务层 (3 个服务)
│       ├── models/     # SQLAlchemy 2.0 ORM
│       ├── schemas/    # Pydantic 模型
│       └── core/       # 配置 + 数据库
└── README.md
```

## 快速启动

### 1. 启动后端 (FastAPI)

```bash
cd src/backend
pip install -r requirements.txt --break-system-packages
PYTHONPATH=.. uvicorn app.main:app --reload --port 8000
```

后端首次启动自动创建 SQLite 数据库 (`data/lute_starlink.db`)。
启动后访问 http://localhost:8000/docs 查看 Swagger API 文档。

### 2. 启动前端 (Next.js)

```bash
cd src/frontend
npm install
npm run dev
```

前端启动后访问 http://localhost:3000。

## API 端点 (23 个)

| Method | Path | 说明 |
|--------|------|------|
| GET | `/api/home/stats` | 首页统计 |
| GET | `/api/home/domains` | 六域能力 |
| GET | `/api/skills` | Skill 目录 (分页/搜索/筛选) |
| GET | `/api/skills/hubs` | Hub 编排器 |
| GET | `/api/skills/{name}` | Skill 详情 |
| GET | `/api/skills/{name}/routes` | Skill 路由规则 |
| GET | `/api/workflows` | 四条工作流 |
| GET | `/api/workflows/{id}` | 工作流详情 |
| GET | `/api/graph` | 知识图谱 (71节点/84边) |
| POST | `/api/workspaces` | 创建工作区 |
| GET | `/api/workspaces/{id}` | 获取工作区 |
| POST | `/api/workflow-runs` | 创建工作流运行 |
| GET | `/api/workflow-runs/{id}` | 查看运行状态 |
| PATCH | `/api/workflow-runs/{id}/status` | 更新运行状态 |
| POST | `/api/workflow-runs/{id}/execute` | 模拟执行工作流 |
| POST | `/api/uploads/` | 上传 CSV 文件 |
| GET | `/api/uploads/{id}` | 获取上传文件信息 |
| GET | `/api/reports/{id}` | 查看报告 |
| POST | `/api/reports/` | 生成报告骨架 |

## 页面路由 (11 个)

| 路由 | 页面 | 状态 |
|------|------|------|
| `/` | 首页 (Hero + 角色Tab + 六域 + 统计) | ✅ |
| `/catalog` | 星链广场 (搜索/筛选/卡片/Hub专区) | ✅ |
| `/catalog/[name]` | Skill 详情页 | ✅ |
| `/workflows` | 业务连廊 (4 链路) | ✅ |
| `/workflows/[id]` | 链路详情 | ✅ |
| `/graph` | 知识图谱 (D3 力导向图) | ✅ |
| `/diagnostic` | 诊断中心 (雷达图+评分表) | ✅ |
| `/roadmap` | 星链路线图 (三阶段+覆盖矩阵) | ✅ |
| `/ecosystem-report` | 生态报告 (图表+领域深度) | ✅ |
| `/run` | 执行工作台 (工作区→上传→执行→报告) | ✅ |
| `/reports/[id]` | 报告详情页 | ✅ |

## 实现进度

| 模块 | 状态 | 详情 |
|------|------|------|
| 脚本引擎 | ✅ | 81/81 Skill 可执行, 249 文件, 46K+ 行 |
| 后端 API | ✅ | 32 端点, 7 服务层 |
| 数据库 | ✅ | SQLite + SQLAlchemy 2.0, 5 个模型 |
| 执行引擎 | ✅ | SkillRunner — importlib 动态加载 + 智能参数匹配 |
| API 适配器 | ✅ | Amazon / Reddit / YouTube (14 端点, mock 数据) |
| 前端 11 页面 | ✅ | 全部实现完整交互 (D3 + recharts) |
| 设计系统 | ✅ | CSS 变量 + 响应式 + 移动端汉堡菜单 |
| 搜索/筛选/防抖 | ✅ | 全局搜索 + Catalog 多维筛选 + 300ms 防抖 |
| 错误/空状态/加载态 | ✅ | 全部页面覆盖 |
