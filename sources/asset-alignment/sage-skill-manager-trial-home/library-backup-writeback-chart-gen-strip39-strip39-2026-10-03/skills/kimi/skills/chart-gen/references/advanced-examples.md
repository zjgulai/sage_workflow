### K 线图（OHLC）
```bash
node scripts/chart.mjs --type candlestick \
  --data '[{"x":"Mon","open":100,"high":110,"low":95,"close":105}]' \
  --open-field open --high-field high --low-field low --close-field close \
  --title "Stock Price" --output candle.png
```

### 热力图
```bash
node scripts/chart.mjs --type heatmap \
  --data '[{"x":"Mon","y":"Week1","value":5},{"x":"Tue","y":"Week1","value":8}]' \
  --color-value-field value --color-scheme viridis \
  --title "Activity Heatmap" --output heatmap.png
```

### 多系列折线图
在同一张图表上对比多条趋势线：
```bash
node scripts/chart.mjs --type line --series-field "market" \
  --data '[{"x":"Jan","y":10,"market":"A"},{"x":"Jan","y":15,"market":"B"}]' \
  --title "Comparison" --output multi.png
```

### 堆叠柱状图
```bash
node scripts/chart.mjs --type bar --stacked --color-field "category" \
  --data '[{"x":"Mon","y":10,"category":"Work"},{"x":"Mon","y":5,"category":"Personal"}]' \
  --title "Hours by Category" --output stacked.png
```

### 成交量叠加（双 Y 轴）
价格折线与成交量柱状图叠加显示：
```bash
node scripts/chart.mjs --type line --volume-field volume \
  --data '[{"x":"10:00","y":100,"volume":5000},{"x":"11:00","y":105,"volume":3000}]' \
  --title "Price + Volume" --output volume.png
```

### 迷你图（内联小图表）
```bash
node scripts/chart.mjs --sparkline --data '[{"x":"1","y":10},{"x":"2","y":15}]' --output spark.png
```
迷你图默认尺寸为 80x20，透明背景，无坐标轴。

## 警报风格图表（推荐用于监控场景）

```bash
node scripts/chart.mjs --type line --data '[...]' \
  --title "Iran Strike Odds (48h)" \
  --show-change --focus-change --show-values --dark \
  --output alert.png
```

只查看最近的变化：
```bash
node scripts/chart.mjs --type line --data '[hourly data...]' \
  --focus-recent 4 --show-change --focus-change --dark \
  --output recent.png
```

## 时间线标注

在图表上标记事件：
```bash
node scripts/chart.mjs --type line --data '[...]' \
  --annotations '[{"x":"14:00","label":"News broke"},{"x":"16:30","label":"Press conf"}]' \
  --output annotated.png
```

## 时间类型 X 轴

用于需要正确处理日期间隔的时间序列：
```bash
node scripts/chart.mjs --type line --x-type temporal \
  --data '[{"x":"2026-01-01","y":10},{"x":"2026-01-15","y":20}]' \
  --output temporal.png
```

当 X 值为 ISO 日期格式且你希望间距反映实际时间间隔（而非等间距排列）时，使用 `--x-type temporal`。

## Y 轴格式化

格式化坐标轴数值以提高可读性：
```bash
# 美元金额
node scripts/chart.mjs --data '[...]' --y-format dollar --output revenue.png
# → $1,234.56

# 百分比（值为 0-1 的小数）
node scripts/chart.mjs --data '[...]' --y-format percent --output rates.png
# → 45.2%

# 大数字简写
node scripts/chart.mjs --data '[...]' --y-format compact --output users.png
# → 1.2K, 3.4M

# 加密货币价格（4 位小数）
node scripts/chart.mjs --data '[...]' --y-format decimal4 --output molt.png
# → 0.0004

# 自定义 d3-format 字符串
node scripts/chart.mjs --data '[...]' --y-format ',.3f' --output custom.png
```

可用的快捷格式：`percent`, `dollar`/`usd`, `compact`, `integer`, `decimal2`, `decimal4`, `scientific`

## 图表副标题

在标题下方添加补充说明：
```bash
node scripts/chart.mjs --title "MOLT Price" --subtitle "20,668 MOLT held" --data '[...]' --output molt.png
```

## 主题选择

使用 `--dark` 开启暗色模式。建议根据时间自动选择：
- **夜间（20:00-07:00 本地时间）**：`--dark`
- **白天（07:00-20:00 本地时间）**：亮色模式（默认）

## 通过管道传入数据

```bash
echo '[{"x":"A","y":1},{"x":"B","y":2}]' | node scripts/chart.mjs --output out.png
```

## 自定义 Vega-Lite 规范

用于高级图表定制：
```bash
node scripts/chart.mjs --spec my-spec.json --output custom.png
```
