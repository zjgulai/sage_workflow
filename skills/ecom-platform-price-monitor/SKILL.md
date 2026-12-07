---
name: ecom-platform-price-monitor
description: |
  电商价格监控与竞争情报Skill。监控Amazon、eBay、AliExpress等平台价格变化，支持预警、历史追踪和重定价数据输出。
  使用当用户需要监控竞品价格、跟踪促销动态、进行价格情报分析或自动化重定价策略时。
  不适用场景：非电商平台价格监控、需要实时秒级更新、无API凭证且不接受Mock数据。
  触发关键词：价格监控、竞品价格追踪、Amazon价格预警、eBay比价、AliExpress监控、重定价策略、竞品监控、价格情报、动态定价、
  ASIN价格监控、价格阈值预警、跌破提醒、价格提醒推送、跨平台比价监控
version: "2.0.0"
complexity: "complex"
compatibility:
  claude: { status: "native" }
  kimi: { status: "native" }
  cursor: { status: "native" }
  gpt: { status: "bridge" }
  minimax: { status: "bridge" }
source:
  github: "https://github.com/openclaw/skills/tree/main/skills/g4dr/ecommerce-price-monitor"
  author: "g4dr"
  parent_org: "openclaw"
ecommerce_domain:
  - 销售运营
  - 数据洞察
business_scenarios:
  - 竞品实时监控与响应
  - 竞品数据采集与对比
  - 价格预警
  - 历史价格追踪
  - 竞争情报收集
  - 重定价决策支持
input_requirements:
  - 目标产品ASIN或URL列表
  - 监控平台（Amazon/eBay/AliExpress）
  - 价格变动阈值
  - 监控频率设置
output_deliverables:
  - 价格预警通知
  - 历史价格曲线
  - 竞争情报报告
  - 重定价建议
  - CSV导出数据
input_schema:
  $schema: https://json-schema.org/draft/2020-12/schema
  type: object
  additionalProperties: true
  properties:
    platform:
      type: string
      minLength: 1
    product_ids:
      type: array
      items:
        type: object
    output_file:
      type: string
      minLength: 1
    output_format:
      type: string
      minLength: 1
    use_mock:
      type: boolean
    threshold:
      type: number
    verbose:
      type: boolean
  required:
  - platform
  - product_ids
  - output_file
  - output_format
  - use_mock
  - threshold
  - verbose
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
  risk_level: low
  side_effects:
  - local_file_write
  approval_required: true
  network_access: denied
---

## 何时使用 / When to Use

- 需要监控Amazon、eBay、AliExpress等平台的竞品价格
- 跟踪竞品促销动态和上新情况
- 进行价格情报分析和竞争态势评估
- 制定自动化重定价策略
- 需要历史价格数据用于趋势分析
- 需要价格预警通知（价格下降、库存变化）

## 何时不该使用 / When Not to Use

- 非电商平台价格监控（如线下零售、B2B平台）
- 需要实时秒级价格更新（本Skill为分钟级/小时级）
- 无API凭证且不接受Mock数据（需配置Amazon/eBay API）
- 仅需一次性价格查询，无需持续监控
- 价格数据用于非法竞争或违反平台条款的场景

## 核心功能

### 多平台价格监控
- **Amazon**: 支持 PA API 和备用方案
- **eBay**: 支持 Finding API 多站点
- **AliExpress**: 支持开发者 API
- **Mock 模式**: 无 API 凭证时用于测试/演示

### 数据提供者架构

本 Skill 采用**数据提供者模式**解耦外部依赖：

```
┌─────────────────────────────────────────────────────────┐
│                    PriceMonitor                         │
│  ┌─────────────┐  ┌─────────────┐  ┌─────────────┐     │
│  │   Amazon    │  │    eBay     │  │  AliExpress │     │
│  │  Provider   │  │  Provider   │  │  Provider   │     │
│  └──────┬──────┘  └──────┬──────┘  └──────┬──────┘     │
│         └─────────────────┴─────────────────┘           │
│                    统一接口层                            │
└─────────────────────────────────────────────────────────┘
```

**支持的提供者**:
| 提供者 | 类型 | 状态 | 说明 |
|--------|------|------|------|
| `amazon` | API | 需配置 | Amazon Product Advertising API |
| `amazon_scraper` | Scraper | 默认禁用 | 网页抓取（合规风险） |
| `ebay` | API | 需配置 | eBay Finding API |
| `aliexpress` | API | 需配置 | AliExpress 开发者 API |
| `mock` | Mock | 可用 | 模拟数据（测试/降级） |

### 预警系统
- 价格下降预警
- 促销活动发现
- 竞品上新提醒
- 库存状态变化

### 降级策略
当 API 不可用时自动降级：
1. **缓存回退**: 使用最近缓存数据
2. **Mock 模式**: 使用模拟数据（标记为 mock）
3. **跳过**: 记录失败，继续其他平台

## 快速开始

### 1. 使用 Mock 模式（无需配置）

```python
from providers import get_provider, MockProvider

# 使用 Mock Provider 进行测试
mock = get_provider('mock')
data = mock.fetch_price('B08N5WRWNW')
print(f"价格: ${data.price}")
```

### 2. 配置 API 凭证

```bash
# 设置环境变量
export AMAZON_ACCESS_KEY="your_access_key"
export AMAZON_SECRET_KEY="your_secret_key"
export AMAZON_PARTNER_TAG="your_partner_tag"

export EBAY_APP_ID="your_app_id"
export EBAY_CERT_ID="your_cert_id"
export EBAY_DEV_ID="your_dev_id"
```

### 3. 多平台价格查询

```python
from providers.factory import create_price_monitor

# 创建监控器（自动加载配置）
monitor = create_price_monitor('.skill-meta/data-providers.yaml')

# 查询多个平台
results = monitor.fetch_prices([
    'B08N5WRWNW',  # Amazon ASIN
    '123456789',   # eBay Item ID
])

for product_id, data in results.items():
    if data:
        print(f"{product_id}: ${data.price} ({data.platform})")
```

### 4. 价格变化监控

```python
# 监控价格变化（5%阈值）
changes = monitor.monitor_changes(
    product_ids=['B08N5WRWNW', '123456789'],
    threshold=0.05
)

for alert in changes:
    direction = "上涨" if alert['direction'] == 'up' else "下降"
    print(f"⚠️ {alert['product_id']} 价格{direction} {alert['change_pct']:.1%}")
```

## 监控配置

```yaml
# .skill-meta/data-providers.yaml
providers:
  amazon:
    type: api
    enabled: true
    priority: 10
    rate_limit: "100/hour"
    config:
      access_key: "${AMAZON_ACCESS_KEY}"
      secret_key: "${AMAZON_SECRET_KEY}"
      partner_tag: "${AMAZON_PARTNER_TAG}"
      marketplace: "US"

  ebay:
    type: api
    enabled: true
    priority: 20
    config:
      app_id: "${EBAY_APP_ID}"
      site: "US"

  mock:
    type: mock
    enabled: true
    priority: 100
    fallback_enabled: true

fallback_strategy:
  enabled: true
  order: [cache, mock, skip]
```

## 数据结构

### PriceData
```python
@dataclass
class PriceData:
    product_id: str      # 产品ID
    platform: str        # 平台标识
    price: float         # 价格
    currency: str        # 币种
    availability: str    # 库存状态
    seller: str          # 卖家
    rating: float        # 评分
    review_count: int    # 评价数
    timestamp: datetime  # 时间戳
    source: str          # 数据来源
```

## 跨境电商应用场景

| 场景 | 功能 | 价值 |
|------|------|------|
| 动态定价 | 竞品价格追踪 | 保持价格竞争力 |
| 促销响应 | 竞品促销发现 | 及时跟进或规避 |
| 市场情报 | 价格带分析 | 定价策略优化 |
| 库存决策 | 竞品库存监控 | 备货节奏调整 |

## API 获取指南

### Amazon Product Advertising API
1. 注册 Amazon Associates
2. 申请 PA API 访问
3. 获取 Access Key, Secret Key, Partner Tag

### eBay API
1. 注册 eBay 开发者账号
2. 创建 App 获取 App ID
3. 获取 Cert ID 和 Dev ID

### AliExpress API
1. 注册 AliExpress 开发者
2. 创建应用获取 App Key
3. 获取 App Secret

## 使用命令

```bash
# 添加监控产品
/price-monitor add [ASIN/URL]

# 查看价格报告
/price-monitor report

# 导出CSV
/price-monitor export --format csv

# 设置预警
/price-monitor alert --threshold 5%

# 测试 Mock 模式
/price-monitor test --provider mock
```

## 数据来源说明

- **GitHub地址**: https://github.com/openclaw/skills/tree/main/skills/g4dr/ecommerce-price-monitor
- **所属组织**: openclaw/skills
- **作者**: g4dr
- **关联岗位**: 销售运营、数据洞察
- **业务细项**: 竞品实时监控、竞品数据采集

## 架构变更记录

| 版本 | 变更 | 日期 |
|------|------|------|
| v2.0.0 | 解耦外部依赖，引入数据提供者模式 | 2026-04-08 |
| v1.0.0 | 初始版本，硬编码抓取逻辑 | - |

## 注意事项

1. **平台风控**: 高频抓取会带来限流、封禁风险，建议优先使用官方 API
2. **API 配额**: 注意各平台的 API 调用配额限制
3. **降级策略**: API 故障时会自动降级到缓存/Mock 数据
4. **合规性**: 只抓取公开页面，遵守 robots.txt 和使用条款
5. **数据安全**: 敏感价格数据做好本地存储保护
6. **环境变量**: API 凭证通过环境变量传入，不要硬编码

## 测试与验证

### 基本功能测试
```
1. 配置 Mock Provider → 测试无API凭证时的降级行为
2. 添加测试ASIN → 检查价格获取是否正常
3. 设置价格阈值 → 检查预警触发是否准确
4. 导出CSV数据 → 检查数据格式是否正确
```

### 预期输出验证
- PriceData 结构是否完整（product_id, price, currency等）
- 预警通知是否及时准确
- 历史价格曲线是否正确生成
- 降级策略是否按预期工作

## 扩展开发

### 添加新的价格提供者

```python
from providers.base_provider import BasePriceProvider, PriceData

class MyProvider(BasePriceProvider):
    def fetch_price(self, product_id: str, **kwargs) -> PriceData:
        # 实现价格获取逻辑
        return PriceData(
            product_id=product_id,
            price=99.99,
            ...
        )

# 注册提供者
from providers.factory import register_provider
register_provider('my_provider', MyProvider)
```
