# 评估报告样例（人类可读摘要）

> 对象：虚构示例技能 `demo-listing-helper`（v1.0.0）。完整字段见同目录 `sample-evaluation-report.yaml`。

## 结论

- **加权总分**：83.2 / 100（需优化）
- **发布门槛**：总分 ≥ 85 且无 error 级别问题方可发布——**未达标**（有 1 条 error）
- **修复预期**：处理 error 与两条 warning 后，复评可达 90+

## 六维明细

| 维度 | 权重 | 得分 | 一句话依据 |
| --- | ---: | ---: | --- |
| Schema 合规性 | 20% | 85 | frontmatter 齐全；scripts 直跑异常 |
| Frontmatter 质量 | 25% | 88 | 描述完整，边界稍宽 |
| Body 内容质量 | 30% | 78 | 正文超 standard 档上限；结构清晰 |
| 方法论审计 | 15% | 82 | 有场景化流程，壁垒描述偏薄 |
| 质量门槛 | 5% | 80 | 缺可跑测试 |
| 目录结构 | 5% | 90 | 目录完整，README 树不全 |

## 问题清单（按严重度）

1. **error** `scripts/run.py`：直跑 ImportError（包上下文缺失时的导入未处理）→ 双兼容导入。
2. **warning** `SKILL.md`：正文约 5,200 字符超 standard 档 4,000 上限 → 下沉 references 或升级 complex。
3. **warning** `manifest.yaml`：examples 声明与实际不符 → 修正声明。
4. **info** `README.md`：结构树未列 tests/ 与 LICENSE → 补齐。

## 路由质量

- **正例加载**：通过（description 含触发词与使用时机）。
- **负例加载**：未通过——「何时不用」未给出应路由到的相邻技能。
- **边界用例**：通过（缺材料先追问）。
- **附属文件读取**：通过（references 被渐进式引用）。

## 下一步

按 `optimization_plan` 三步执行（修 run.py 导入 → 正文下沉 → 修 manifest），随后复评。
