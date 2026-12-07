---
name: lute-skills-manage
description: |
  Claude Skills项目管理器。把不同项目的Claude Skills做成可切换、可按项目启停的统一管理器，解决100+Skills后的上下文污染和切换麻烦问题。
  使用当用户安装了大量Skills、需要按项目切换Skill组合、防止上下文污染或降低Skill误触发时。
  不适用场景：Skills数量少于10个、无需项目切换、单个Skill质量问题。
  触发关键词：Skill管理、项目级Skill编排、上下文治理、批量启停、Skill切换、降噪管理、Skills整理、项目配置、Skill分组、上下文隔离
when_not_to_use: |
  不用于 AI 生态情报跟踪、技术动态研究、消息去重查证或输出实践建议。
version: "1.0.0"
complexity: "standard"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source:
  github: "https://github.com/xingkongliang/skills-manager"
  author: "xingkongliang"
ecommerce_domain:
  - 全岗位通用
business_scenarios:
  - 多项目Skill管理
  - 项目级上下文隔离
  - Skill批量启停
  - 技能编排治理
  - 降低上下文污染
  - 切换成本优化
input_requirements:
  - 已安装的Skills列表
  - 项目分类定义
  - Skill使用场景映射
output_deliverables:
  - 项目级Skill配置集
  - 启停策略
  - 上下文隔离环境
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    input:
      type: string
      minLength: 1
    output:
      type: string
      minLength: 1
    model:
      type: string
      minLength: 1
    api_key:
      type: string
      minLength: 1
    format:
      type: string
      minLength: 1
  required:
  - input
output_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  description: Typed object envelope returned by the canonical core.py/run.py entrypoint; field-level refinements may narrow this baseline.
  properties:
    result: {}
    report_text:
      type: string
    output_file:
      type: string
runtime:
  allowed_tools:
  - filesystem.read
  - filesystem.write
  - llm.openai-compatible
  risk_level: medium
  side_effects:
  - external_provider_request
  - local_file_write
  approval_required: true
  network_access: restricted
---

## 何时使用 / When to Use

- 安装了10个以上Skills，需要统一管理
- 需要按项目切换不同的Skill组合
- 遇到上下文污染问题（无关Skill频繁触发）
- 希望降低Token消耗，只加载必要Skills
- 需要防止Skill误触发，提升对话质量
- 多项目并行，需要隔离不同项目的Skills

## 何时不该使用 / When Not to Use

- Skills数量少于10个（手动管理更简单）
- 无需项目切换，所有Skills都常用
- 需要解决单个Skill的质量问题（本Skill只解决编排问题）
- 不涉及多项目场景
- 不需要上下文隔离

## 核心功能

### 项目级Skill管理
- 按项目分组Skills
- 项目间快速切换
- 独立上下文维护
- 配置持久化存储

### 批量启停控制
- 一键启用项目Skill集
- 批量禁用低频Skills
- 定时自动切换
- 依赖关系管理

### 上下文治理
- 防止无关Skill触发
- 降低Token消耗
- 减少误操作风险
- 优化响应速度

## 解决的问题

| 问题 | 影响 | 解决方案 |
|------|------|---------|
| Skill过多 | 触发混乱 | 按项目分组启用 |
| 上下文污染 | 对话质量下降 | 项目级隔离 |
| 切换麻烦 | 效率降低 | 一键切换配置 |
| Token浪费 | 成本上升 | 只加载必要Skills |
| 误触发 | 体验差 | 场景边界定义 |

## 使用方式

```bash
# 克隆仓库
git clone https://github.com/xingkongliang/skills-manager

# 安装
cd skills-manager && npm install

# 初始化配置
skills-mgr init

# 创建项目配置
skills-mgr create-project [项目名称]

# 添加Skill到项目
skills-mgr add [项目] [Skill名称]

# 切换项目
skills-mgr switch [项目]
```

## 配置示例

```json
{
  "projects": {
    "amazon-listing": {
      "skills": [
        "claude-seo",
        "marketingskills",
        "nexu"
      ],
      "description": "亚马逊Listing优化项目"
    },
    "data-analysis": {
      "skills": [
        "claude-ecom",
        "ecommerce-price-monitor"
      ],
      "description": "电商数据分析项目"
    }
  },
  "global_excludes": [
    "unused-skill-1",
    "unused-skill-2"
  ]
}
```

## 测试与验证

### 基本功能测试
```
1. 创建测试项目 → 检查项目配置是否正确保存
2. 添加Skills到项目 → 检查Skill列表是否准确
3. 切换项目 → 检查上下文隔离是否生效
4. 批量禁用Skills → 检查Token消耗是否降低
```

### 预期输出验证
- 项目配置是否正确持久化
- Skill切换是否流畅
- 上下文隔离是否有效
- 误触发率是否降低

## 数据来源说明

- **GitHub仓库**: https://github.com/xingkongliang/skills-manager
- **当前Star**: ~417
- **最新版本**: 2026年3月27日发布新版
- **社区讨论**: Reddit "I got tired of 100 skills cluttering my AI coding"
- **关联岗位**: 全岗位通用

## 跨境电商项目配置建议

```yaml
# 推荐项目分组
projects:
  # 销售运营项目
  sales-ops:
    skills:
      - claude-seo
      - ecommerce-price-monitor
      - marketingskills

  # 数据分析项目
  data-insight:
    skills:
      - claude-ecom
      - skills-mgr

  # 品牌营销项目
  brand-marketing:
    skills:
      - marketingskills
      - claude-seo
      - nexu

  # 供应链管理项目
  supply-chain:
    skills:
      - agency-agents-zh
```

## 注意事项

1. **解决范围**: 本Skill解决的是编排问题，不解决单个Skill质量问题
2. **人工定义**: 需要人工定义好项目边界和场景分类
3. **备份配置**: 定期备份项目配置文件
4. **权限管理**: 注意多用户环境下的配置权限
