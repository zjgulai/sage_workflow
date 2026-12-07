## 选项参考

### 基础选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--type` | 图表类型：line, bar, area, point, pie, donut, candlestick, heatmap | line |
| `--data` | JSON 数据数组 | - |
| `--output` | 输出文件路径 | chart.png |
| `--title` | 图表标题 | - |
| `--width` | 宽度（像素） | 600 |
| `--height` | 高度（像素） | 300 |

### 坐标轴选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--x-field` | X 轴字段名 | x |
| `--y-field` | Y 轴字段名 | y |
| `--x-title` | X 轴标签 | 字段名 |
| `--y-title` | Y 轴标签 | 字段名 |
| `--x-type` | X 轴类型：ordinal（分类）, temporal（时间）, quantitative（数值） | ordinal |
| `--y-domain` | Y 轴范围，格式为 "最小值,最大值" | 自动 |

### 视觉选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--color` | 线条/柱状图颜色 | #e63946 |
| `--dark` | 暗色主题 | false |
| `--svg` | 输出 SVG 格式（而非 PNG） | false |
| `--color-scheme` | Vega 配色方案（category10, viridis 等） | - |

### 警报/监控选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--show-change` | 在最后一个数据点显示涨跌百分比标注 | false |
| `--focus-change` | 将 Y 轴缩放至数据范围的 2 倍，突出变化 | false |
| `--focus-recent N` | 只显示最近 N 个数据点 | 全部 |
| `--show-values` | 标注最大值/最小值 | false |

### 多系列/堆叠选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--series-field` | 多系列折线图的分组字段 | - |
| `--stacked` | 启用堆叠柱状图模式 | false |
| `--color-field` | 堆叠/颜色分类字段 | - |

### K 线图选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--open-field` | OHLC 开盘价字段 | open |
| `--high-field` | OHLC 最高价字段 | high |
| `--low-field` | OHLC 最低价字段 | low |
| `--close-field` | OHLC 收盘价字段 | close |

### 饼图/环形图选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--category-field` | 饼图扇区分类字段 | x |
| `--donut` | 渲染为环形图（中间有空洞） | false |

### 热力图选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--color-value-field` | 热力图色彩强度字段 | value |
| `--y-category-field` | Y 轴分类字段 | y |

### 双 Y 轴选项（通用）
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--y2-field` | 第二 Y 轴字段（独立的右侧坐标轴） | - |
| `--y2-title` | 第二 Y 轴标题 | 字段名 |
| `--y2-color` | 第二系列颜色 | #60a5fa（暗色）/ #2563eb（亮色） |
| `--y2-type` | 第二坐标轴图表类型：line, bar, area | line |

**示例：** 收入柱状图（左轴）+ 流失率面积图（右轴）：
```bash
node scripts/chart.mjs \
  --data '[{"month":"Jan","revenue":12000,"churn":4.2},...]' \
  --x-field month --y-field revenue --type bar \
  --y2-field churn --y2-type area --y2-color "#60a5fa" \
  --y-title "Revenue ($)" --y2-title "Churn (%)" \
  --x-sort none --dark --title "Revenue vs Churn"
```

### 成交量叠加选项（K 线图）
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--volume-field` | 成交量柱状图字段（启用双 Y 轴） | - |
| `--volume-color` | 成交量柱状图颜色 | #4a5568 |

### 格式化选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--y-format` | Y 轴格式：percent, dollar, compact, decimal4, integer, scientific，或 d3-format 字符串 | 自动 |
| `--subtitle` | 图表副标题（显示在标题下方） | - |
| `--hline` | 水平参考线：格式为 "值" 或 "值,颜色" 或 "值,颜色,标签"（可重复使用） | - |

### 标注选项
| 选项 | 说明 | 默认值 |
|--------|-------------|---------|
| `--annotation` | 静态文字标注 | - |
| `--annotations` | JSON 格式的事件标记数组 | - |
