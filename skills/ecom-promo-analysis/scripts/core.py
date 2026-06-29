"""
电商大促活动分析核心逻辑 (E-Commerce Promotion Analysis Core)

提供大促活动维度的效果评估、ROI 计算、流量转化分析、峰值承载分析
和优化建议生成。活动期 segmentation 委托 _shared.ecom_kpi 的
segment_campaign_periods 实现，KPI 计算委托 compute_core_kpis。

Usage:
    from scripts.core import generate_promo_report

    report = generate_promo_report(df, campaign_dates={...}, costs={...}, config={...})
    print(report["kpis"])
"""

from __future__ import annotations

import json
import logging
from datetime import datetime, timedelta
from typing import Any, Optional

import pandas as pd

from skills._shared.data_validator import (
    generate_quality_report as shared_quality_report,
    check_sample_size,
)
from skills._shared.ecom_kpi import (
    KPIResult,
    compute_core_kpis,
    compute_daily_kpis as shared_compute_daily_kpis,
    compute_hourly_distribution as shared_hourly_distribution,
    rank_top_skus as shared_rank_top_skus,
    segment_campaign_periods as shared_segment_periods,
)

logger = logging.getLogger(__name__)

_WARNING_EMPTY_DF = "输入 DataFrame 为空，返回空结果"
_WARNING_NO_BASELINE = "无基线数据 (baseline_df)，无法计算增量效果"


# ═══════════════════════════════════════════════════════
# Campaign Period Segmentation
# ═══════════════════════════════════════════════════════


def segment_campaign_periods(
    df: pd.DataFrame,
    campaign_dates: dict[str, tuple[str, str]],
) -> dict[str, Any]:
    """
    将活动期数据按阶段切分为预热/爆发/返场。

    委托 _shared.ecom_kpi.segment_campaign_periods 实现，并补充
    各阶段的 KPI 概览和占比分析。

    Args:
        df: 标准化后的订单 DataFrame
        campaign_dates: {
            "pre-heat": ("2026-03-01", "2026-03-03"),
            "peak": ("2026-03-04", "2026-03-06"),
            "return": ("2026-03-07", "2026-03-08")
        }

    Returns:
        dict: {
            "segments": {
                "pre-heat": {
                    "period": "2026-03-01 ~ 2026-03-03",
                    "total_revenue": 680000.0,
                    "total_orders": 1500,
                    "unique_customers": 1200,
                    "avg_order_value": 453.3,
                    "share_pct": {"revenue": 12.0, "orders": 11.7}
                },
                "peak": { ... },
                "return": { ... }
            },
            "total_revenue": 5680000.0,
            "total_orders": 12800
        }
    """
    empty_result: dict[str, Any] = {"segments": {}, "total_revenue": 0.0, "total_orders": 0}

    if df is None or df.empty:
        logger.warning(_WARNING_EMPTY_DF)
        return empty_result

    if not campaign_dates:
        logger.warning("campaign_dates 为空，无法切分活动阶段")
        return empty_result

    # 转换为 segment_campaign_periods 期望的格式
    raw_segments = shared_segment_periods(df, campaign_dates)

    # 计算总体
    total_rev = 0.0
    total_ord = 0
    segments: dict[str, Any] = {}

    for phase, seg_df in raw_segments.items():
        phase_rev = float(seg_df["order_amount"].sum()) if len(seg_df) > 0 else 0.0
        phase_ord = len(seg_df)
        phase_cust = seg_df["customer_id"].nunique() if "customer_id" in seg_df.columns else 0
        total_rev += phase_rev
        total_ord += phase_ord

        segments[phase] = {
            "period": f"{campaign_dates[phase][0]} ~ {campaign_dates[phase][1]}",
            "total_revenue": round(phase_rev, 2),
            "total_orders": phase_ord,
            "unique_customers": int(phase_cust),
            "avg_order_value": round(phase_rev / max(phase_ord, 1), 2),
        }

    # 补充占比
    for phase, data in segments.items():
        data["share_pct"] = {
            "revenue": round(data["total_revenue"] / max(total_rev, 1) * 100, 1),
            "orders": round(data["total_orders"] / max(total_ord, 1) * 100, 1),
        }

    return {
        "segments": segments,
        "total_revenue": round(total_rev, 2),
        "total_orders": total_ord,
    }


# ═══════════════════════════════════════════════════════
# Campaign KPI & Incremental Effect
# ═══════════════════════════════════════════════════════


def compute_campaign_kpis(
    df: pd.DataFrame,
    baseline_df: Optional[pd.DataFrame] = None,
) -> dict[str, Any]:
    """
    计算活动期核心 KPI 及 vs 基线的增量效果。

    增量计算假设 baseline_df 包含与活动期等长的非活动期数据作为对比基准。
    如果无 baseline_df，只返回活动期 KPI 本身。

    Args:
        df: 活动期订单 DataFrame
        baseline_df: 对比基线 DataFrame (可选)，需覆盖等长时间范围

    Returns:
        dict: {
            "campaign": { KPI 概览 },
            "baseline": { 基线 KPI 概况 } (如有),
            "incremental": {
                "revenue_increment": 4200000.0,
                "order_uplift": 9800,
                "revenue_uplift_pct": 280.0,
                "order_uplift_pct": 320.0,
                "new_customers": 3420,
                "repeat_customers": 2150
            }
        }
    """
    empty_result: dict[str, Any] = {
        "campaign": _empty_kpi_dict("campaign"),
        "baseline": None,
        "incremental": None,
    }

    if df is None or df.empty:
        logger.warning(_WARNING_EMPTY_DF)
        return empty_result

    # 活动期整体日期范围
    campaign_start = str(df["order_date"].min().date())
    campaign_end = str(df["order_date"].max().date())

    campaign_kpi = compute_core_kpis(df, campaign_start, campaign_end)

    result: dict[str, Any] = {
        "campaign_period": f"{campaign_start} ~ {campaign_end}",
        "campaign": _kpi_to_dict(campaign_kpi, "campaign"),
        "baseline": None,
        "incremental": None,
    }

    if baseline_df is not None and not baseline_df.empty:
        base_start = str(baseline_df["order_date"].min().date())
        base_end = str(baseline_df["order_date"].max().date())
        baseline_kpi = compute_core_kpis(baseline_df, base_start, base_end)

        result["baseline_period"] = f"{base_start} ~ {base_end}"
        result["baseline"] = _kpi_to_dict(baseline_kpi, "baseline")

        # 增量计算
        rev_inc = campaign_kpi.total_revenue - baseline_kpi.total_revenue
        ord_inc = campaign_kpi.total_orders - baseline_kpi.total_orders

        result["incremental"] = {
            "revenue_increment": round(rev_inc, 2),
            "order_increment": ord_inc,
            "revenue_uplift_pct": round(
                rev_inc / max(baseline_kpi.total_revenue, 1) * 100, 1
            ),
            "order_uplift_pct": round(
                ord_inc / max(baseline_kpi.total_orders, 1) * 100, 1
            ),
            "new_customers": int(
                campaign_kpi.unique_customers - baseline_kpi.unique_customers
            ) if campaign_kpi.unique_customers > baseline_kpi.unique_customers else 0,
            "repeat_customers": campaign_kpi.unique_customers,
        }

    return result


# ═══════════════════════════════════════════════════════
# ROI Computation
# ═══════════════════════════════════════════════════════


def compute_roi(
    revenue_increment: float,
    costs: dict[str, float],
) -> dict[str, Any]:
    """
    计算活动 ROI 及净利润估算。

    Args:
        revenue_increment: 活动带来的增量收入
        costs: {
            "ad_spend": 680000.0,      # 广告投放
            "discount_cost": 852000.0,  # 促销折扣
            "logistics_subsidy": 128000.0,  # 物流补贴
            "other": 0.0               # 其他成本
        }

    Returns:
        dict: {
            "costs": { ... },              # 各成本明细
            "total_cost": 1660000.0,
            "revenue_increment": 4200000.0,
            "roi_ratio": 2.53,
            "roi_label": "2.53",
            "net_profit": 2540000.0,
            "cost_breakdown_pct": {
                "ad_spend": 41.0,
                "discount_cost": 51.3,
                "logistics_subsidy": 7.7,
                "other": 0.0
            }
        }
    """
    empty_result: dict[str, Any] = {
        "costs": {},
        "total_cost": 0.0,
        "revenue_increment": 0.0,
        "roi_ratio": 0.0,
        "roi_label": "0.0",
        "net_profit": 0.0,
        "cost_breakdown_pct": {},
    }

    if not costs or not revenue_increment:
        logger.warning("缺少成本数据或增量收入，无法计算 ROI")
        return empty_result

    total_cost = sum(costs.values())
    roi = revenue_increment / max(total_cost, 1)
    net_profit = revenue_increment - total_cost

    # 成本结构占比
    breakdown: dict[str, float] = {}
    for k, v in costs.items():
        breakdown[k] = round(v / max(total_cost, 1) * 100, 1)

    return {
        "costs": {k: round(v, 2) for k, v in costs.items()},
        "total_cost": round(total_cost, 2),
        "revenue_increment": round(revenue_increment, 2),
        "roi_ratio": round(roi, 2),
        "roi_label": f"{roi:.2f}",
        "net_profit": round(net_profit, 2),
        "cost_breakdown_pct": breakdown,
    }


# ═══════════════════════════════════════════════════════
# Conversion Funnel
# ═══════════════════════════════════════════════════════


def compute_conversion_funnel(df: pd.DataFrame) -> dict[str, Any]:
    """
    计算活动期的流量转化漏斗。

    假设数据包含以下可选列:
    - traffic_count: 访客数 (可选，无则基于 customer_id 估算)
    - cart_count: 加购数 (可选)
    - is_paid: 支付标记

    Args:
        df: 活动期订单 DataFrame

    Returns:
        dict: {
            "traffic": 12000,              # 访客数 / 独立客户数
            "cart": 8500,                  # 加购数 (如果列存在)
            "orders": 12800,
            "paid_orders": 12500,          # 支付订单数
            "funnel_rates": {
                "traffic_to_cart": "70.8%",     # 访客→加购转化率
                "cart_to_order": "100.0%",      # 加购→下单转化率
                "order_to_paid": "97.7%",       # 下单→支付转化率
                "traffic_to_order": "106.7%",   # 访客→下单转化率 (可能含多单)
                "traffic_to_paid": "104.2%"
            }
        }
    """
    result: dict[str, Any] = {
        "traffic": 0,
        "cart": None,
        "orders": 0,
        "paid_orders": 0,
        "funnel_rates": {},
    }

    if df is None or df.empty:
        logger.warning(_WARNING_EMPTY_DF)
        return result

    # 访客数
    if "customer_id" in df.columns:
        result["traffic"] = int(df["customer_id"].nunique())
    else:
        result["traffic"] = len(df)

    # 订单量
    result["orders"] = len(df)

    # 支付订单
    if "is_paid" in df.columns:
        paid_df = df[df["is_paid"].astype(bool)]
        result["paid_orders"] = len(paid_df)
    else:
        result["paid_orders"] = result["orders"]

    # 加购 (从可用的列或估算)
    if "cart_count" in df.columns:
        result["cart"] = int(df["cart_count"].sum())
    elif "quantity" in df.columns:
        result["cart"] = int(df["quantity"].sum())

    # 漏斗比率
    traffic = max(result["traffic"], 1)
    orders = result["orders"]
    paid = result["paid_orders"]
    cart = result["cart"]

    rates: dict[str, str] = {}

    if cart is not None and cart > 0:
        rates["traffic_to_cart"] = f"{min(cart / traffic * 100, 999):.1f}%"
        rates["cart_to_order"] = f"{min(orders / max(cart, 1) * 100, 999):.1f}%"

    rates["order_to_paid"] = f"{min(paid / max(orders, 1) * 100, 100):.1f}%"
    rates["traffic_to_order"] = f"{min(orders / traffic * 100, 999):.1f}%"
    rates["traffic_to_paid"] = f"{min(paid / traffic * 100, 999):.1f}%"

    result["funnel_rates"] = rates

    return result


# ═══════════════════════════════════════════════════════
# Peak Load Analysis
# ═══════════════════════════════════════════════════════


def compute_peak_load_analysis(df: pd.DataFrame) -> dict[str, Any]:
    """
    计算活动期峰值承载分析。

    分析活动期间的小时级分布、峰值时段、峰值吞吐量。

    Args:
        df: 活动期订单 DataFrame

    Returns:
        dict: {
            "hourly_distribution": { "0": 120, "1": 85, ..., "23": 200 },
            "peak_hour": 20,
            "peak_orders": 450,
            "peak_revenue": 320000.0,
            "top_3_hours": [
                {"hour": 20, "orders": 450, "revenue": 320000.0},
                {"hour": 21, "orders": 380, "revenue": 285000.0},
                {"hour": 10, "orders": 350, "revenue": 252000.0}
            ],
            "off_peak_rate": 8.5,
            "daily_distribution": [
                {"date": "2026-03-01", "orders": 500, "revenue": 680000.0},
                ...
            ]
        }
    """
    result: dict[str, Any] = {
        "hourly_distribution": {},
        "peak_hour": None,
        "peak_orders": 0,
        "peak_revenue": 0.0,
        "top_3_hours": [],
        "off_peak_rate": 0.0,
        "daily_distribution": [],
    }

    if df is None or df.empty:
        logger.warning(_WARNING_EMPTY_DF)
        return result

    # 小时级分布
    raw_hours = shared_hourly_distribution(df)
    full_hours: dict[str, int] = {}
    for h in range(24):
        full_hours[str(h)] = raw_hours.get(h, 0)
    result["hourly_distribution"] = full_hours

    total_orders = len(df)

    # 峰值时段
    if full_hours:
        peak_hour_str = max(full_hours, key=lambda k: full_hours[k])
        result["peak_hour"] = int(peak_hour_str)
        result["peak_orders"] = full_hours[peak_hour_str]

    # 峰值收入
    df_hour = df.copy()
    df_hour["_hour"] = df_hour["order_date"].dt.hour
    hour_revenue = df_hour.groupby("_hour")["order_amount"].sum()
    if len(hour_revenue) > 0:
        result["peak_revenue"] = round(float(hour_revenue.max()), 2)

    # Top 3 峰值时段
    hour_stats: list[dict[str, Any]] = []
    for h in range(24):
        h_df = df_hour[df_hour["_hour"] == h]
        if len(h_df) > 0:
            hour_stats.append({
                "hour": h,
                "orders": len(h_df),
                "revenue": round(float(h_df["order_amount"].sum()), 2),
            })
    hour_stats.sort(key=lambda x: x["orders"], reverse=True)
    result["top_3_hours"] = hour_stats[:3]

    # 非高峰占比 (0-6 时)
    off_peak_orders = sum(full_hours.get(str(h), 0) for h in range(6))
    result["off_peak_rate"] = round(off_peak_orders / max(total_orders, 1) * 100, 1)

    # 日级分布
    df["_date"] = df["order_date"].dt.date
    daily: list[dict[str, Any]] = []
    for date_val, day_df in df.groupby("_date"):
        daily.append({
            "date": str(date_val),
            "orders": len(day_df),
            "revenue": round(float(day_df["order_amount"].sum()), 2),
        })
    daily.sort(key=lambda x: x["date"])
    result["daily_distribution"] = daily

    return result


# ═══════════════════════════════════════════════════════
# Optimization Suggestions
# ═══════════════════════════════════════════════════════


def generate_optimization_suggestions(
    kpis: dict[str, Any],
    roi: dict[str, Any],
    funnel: dict[str, Any],
) -> list[dict[str, Any]]:
    """
    基于活动效果 KPI、ROI 和转化漏斗生成优化建议。

    Args:
        kpis: compute_campaign_kpis 返回的 KPI 字典
        roi: compute_roi 返回的 ROI 字典
        funnel: compute_conversion_funnel 返回的漏斗字典

    Returns:
        list[dict]: [
            {
                "category": "target",
                "title": "目标设定优化",
                "content": "基于本次表现，下次可设定 +20% 目标",
                "actions": ["设置更具挑战性的销售额目标", "按阶段分配目标"],
                "type": "success"
            },
            {
                "category": "operations",
                "title": "返场期优化",
                "content": "返场期流量不足，建议延长至3天",
                "actions": ["增加返场期推送频次", "追加返场优惠券"],
                "type": "improvement"
            },
            ...
        ]
    """
    suggestions: list[dict[str, Any]] = []

    # 1) 检查 ROI
    if roi and roi.get("roi_ratio", 0) > 0:
        roi_val = roi["roi_ratio"]
        if roi_val < 1.0:
            suggestions.append({
                "category": "budget",
                "title": "ROI 低于 1.0，需紧急优化投放策略",
                "content": f"当前 ROI 为 {roi_val:.2f}，投入产出比为负，需全面审查投放渠道和成本结构。",
                "actions": [
                    "暂停低效渠道投放",
                    "重新评估促销折扣力度",
                    "优化出价策略和目标人群",
                ],
                "type": "critical",
            })
        elif roi_val < 2.0:
            suggestions.append({
                "category": "budget",
                "title": "ROI 有待提升 (当前 {:.2f})".format(roi_val),
                "content": "ROI 在 1-2 之间，存在优化空间。建议精细化投放管理。",
                "actions": [
                    "审查各渠道 ROI，砍掉低效渠道",
                    "优化人群定向精准度",
                    "测试不同折扣力度的转化效率",
                ],
                "type": "improvement",
            })
        else:
            suggestions.append({
                "category": "target",
                "title": "ROI 表现优秀 ({:.2f})，下期可适度加大投放".format(roi_val),
                "content": "当前 ROI 表现良好，建议维持策略并在可控范围内加大投入。",
                "actions": [
                    "基于本次 ROI 设定下期投放预算",
                    "复制成功投放策略到更多渠道",
                    "适度提高出价以抢占更多流量",
                ],
                "type": "success",
            })

    # 2) 增量效果
    if kpis and kpis.get("incremental"):
        inc = kpis["incremental"]
        rev_uplift = inc.get("revenue_uplift_pct", 0)
        ord_uplift = inc.get("order_uplift_pct", 0)

        if isinstance(rev_uplift, (int, float)) and rev_uplift > 200:
            suggestions.append({
                "category": "success",
                "title": "活动增量效果显著",
                "content": f"活动期间销售额增长 {rev_uplift:.0f}%，促销策略有效。建议总结经验形成标准化 SOP。",
                "actions": [
                    "沉淀活动运营 SOP",
                    "分析爆款 SKU 的共同特征",
                    "将成功经验复制到其他品类",
                ],
                "type": "success",
            })

        if isinstance(ord_uplift, (int, float)) and ord_uplift < 50:
            suggestions.append({
                "category": "operations",
                "title": "订单增量偏低，需加大引流力度",
                "content": f"活动期间订单量仅增长 {ord_uplift:.0f}%，预热蓄客可能不足。",
                "actions": [
                    "延长预热期蓄客时间",
                    "增加预热期利益点透传",
                    "加大开屏/短信/Push 等触达频次",
                ],
                "type": "improvement",
            })

    # 3) 检查成本结构
    if roi and roi.get("cost_breakdown_pct"):
        cost_pcts = roi["cost_breakdown_pct"]
        ad_pct = cost_pcts.get("ad_spend", 0)
        discount_pct = cost_pcts.get("discount_cost", 0)

        if discount_pct > 60:
            suggestions.append({
                "category": "cost",
                "title": "折扣成本占比过高 ({:.0f}%)，需优化折扣策略".format(discount_pct),
                "content": "促销折扣成本占比过高，侵蚀了利润空间。建议优化折扣梯度。",
                "actions": [
                    "减少无差别折扣，改为梯度优惠",
                    "增加满减门槛，提升客单价",
                    "对高敏感 SKU 减少折扣力度",
                ],
                "type": "improvement",
            })

        if ad_pct > 50:
            suggestions.append({
                "category": "cost",
                "title": "广告成本占比过高 ({:.0f}%)".format(ad_pct),
                "content": "广告投放成本占比较高，可能是 CPC 上涨或转化率下降导致。",
                "actions": [
                    "分析各渠道 CAC，收缩高成本渠道",
                    "优化落地页转化率",
                    "测试更精准的人群定向",
                ],
                "type": "improvement",
            })

    # 4) 转化漏斗
    if funnel and funnel.get("funnel_rates"):
        rates = funnel["funnel_rates"]
        order_to_paid = rates.get("order_to_paid", "100.0%")
        try:
            paid_rate = float(order_to_paid.replace("%", ""))
            if paid_rate < 90:
                suggestions.append({
                    "category": "conversion",
                    "title": "支付转化率偏低 ({:.1f}%)".format(paid_rate),
                    "content": "下单到支付的转化率低于 90%，可能有支付流程障碍。",
                    "actions": [
                        "检查支付流程是否顺畅",
                        "增加支付方式选择",
                        "对未支付订单进行短信/Push 提醒",
                    ],
                    "type": "improvement",
                })
        except (ValueError, AttributeError):
            pass

    # 5) 库存提醒 (基于活跃订单量)
    if kpis and kpis.get("campaign"):
        campaign = kpis["campaign"]
        orders = campaign.get("total_orders", 0)
        if orders > 0:
            top_skus_count = min(orders, 10)  # 估算
            suggestions.append({
                "category": "inventory",
                "title": "库存与供应链优化",
                "content": "高峰期可能出现部分 SKU 售罄，建议优化备货策略。",
                "actions": [
                    "对爆款 SKU 增加 20% 备货",
                    "设置分时段库存释放机制",
                    "建立缺货预警和应急补货流程",
                ],
                "type": "success" if orders < 10000 else "improvement",
            })

    return suggestions


# ═══════════════════════════════════════════════════════
# Full Report Generation
# ═══════════════════════════════════════════════════════


def generate_promo_report(
    df: pd.DataFrame,
    campaign_dates: dict[str, tuple[str, str]],
    costs: Optional[dict[str, float]] = None,
    config: Optional[dict[str, Any]] = None,
) -> dict[str, Any]:
    """
    完整的大促活动复盘报告流水线。

    整合所有分析维度:
    - 活动阶段分割 (预热/爆发/返场)
    - 活动 KPI 与增量效果
    - ROI 计算
    - 转化漏斗
    - 峰值承载分析
    - 优化建议
    - Top SKU
    - 数据质量报告

    Args:
        df: 标准化后的订单 DataFrame (活动期数据)
        campaign_dates: 活动各阶段日期范围
        costs: 活动投入成本字典
        config: 配置字典，支持字段:
            - baseline_file: 基线 CSV 文件路径 (可选)
            - baseline_df: 基线的 DataFrame (可选)
            - campaign_name: 活动名称
            - top_n: SKU 排行数量 (默认 10)
            - include_quality_report: 是否包含数据质量 (默认 True)
            - min_sample_size: 样本量阈值 (默认 30)

    Returns:
        dict: {
            "report_type": "promo_analysis",
            "campaign_name": "2026 38女王节",
            "campaign_period": "2026-03-01 ~ 2026-03-08",
            "segment_analysis": { ... },
            "campaign_kpis": { ... },
            "roi": { ... },
            "conversion_funnel": { ... },
            "peak_load": { ... },
            "optimization_suggestions": [ ... ],
            "top_skus": [ ... ],
            "quality": { ... },
            "sample_check": { ... },
            "generated_at": "2026-03-09T10:00:00"
        }
    """
    if config is None:
        config = {}

    campaign_name = config.get("campaign_name", "活动")
    top_n = config.get("top_n", 10)
    include_quality = config.get("include_quality_report", True)
    min_samples = config.get("min_sample_size", 30)

    # 加载基线数据
    baseline_df: Optional[pd.DataFrame] = config.get("baseline_df")
    if baseline_df is None and config.get("baseline_file"):
        try:
            baseline_path = config["baseline_file"]
            baseline_df = _load_baseline_csv(baseline_path)
            logger.info("基线数据已加载: %d 行", len(baseline_df))
        except Exception as e:
            logger.warning("基线数据加载失败: %s", e)

    report: dict[str, Any] = {
        "report_type": "promo_analysis",
        "campaign_name": campaign_name,
        "generated_at": datetime.now().strftime("%Y-%m-%dT%H:%M:%S"),
    }

    # 空数据检查
    if df is None or df.empty:
        logger.warning(_WARNING_EMPTY_DF)
        report["warning"] = _WARNING_EMPTY_DF
        return report

    # 活动日期范围
    campaign_start = str(df["order_date"].min().date())
    campaign_end = str(df["order_date"].max().date())
    report["campaign_period"] = f"{campaign_start} ~ {campaign_end}"

    # 1) 阶段分割
    report["segment_analysis"] = segment_campaign_periods(df, campaign_dates)

    # 2) 活动 KPI 与增量
    report["campaign_kpis"] = compute_campaign_kpis(df, baseline_df)

    # 3) ROI 分析 (需要增量收入和成本)
    inc = report["campaign_kpis"].get("incremental", {})
    rev_inc = inc.get("revenue_increment", 0) if inc else 0
    report["roi"] = compute_roi(rev_inc, costs or {})
    report["costs"] = costs or {}

    # 4) 转化漏斗
    report["conversion_funnel"] = compute_conversion_funnel(df)

    # 5) 峰值承载分析
    report["peak_load"] = compute_peak_load_analysis(df)

    # 6) Top SKU
    report["top_skus"] = shared_rank_top_skus(df, metric="revenue", top_n=top_n)

    # 7) 优化建议
    report["optimization_suggestions"] = generate_optimization_suggestions(
        report["campaign_kpis"], report["roi"], report["conversion_funnel"]
    )

    # 8) 数据质量
    if include_quality:
        try:
            report["quality"] = shared_quality_report(df).to_dict()
        except Exception as e:
            logger.warning("数据质量报告生成失败: %s", e)
            report["quality"] = {"error": str(e)}

    # 9) 样本量检查
    report["sample_check"] = check_sample_size(df, min_rows=min_samples)

    return report


# ═══════════════════════════════════════════════════════
# Internal Helpers
# ═══════════════════════════════════════════════════════


def _load_baseline_csv(file_path: str) -> pd.DataFrame:
    """
    加载基线 CSV 文件。

    Args:
        file_path: CSV 文件路径

    Returns:
        pd.DataFrame: 标准化后的 DataFrame
    """
    from pathlib import Path

    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"基线文件不存在: {file_path}")

    # 自动检测编码
    raw = path.read_bytes()[:8192]
    encoding = "utf-8"
    for enc in ("utf-8", "gbk", "gb2312"):
        try:
            raw.decode(enc)
            encoding = enc
            break
        except (UnicodeDecodeError, LookupError):
            enc = "gbk"

    df = pd.read_csv(path, encoding=encoding)

    # 列名标准化
    COLUMN_ALIASES: dict[str, list[str]] = {
        "order_id": ["订单编号", "订单号", "order_id", "Name", "order-id"],
        "order_amount": ["订单金额", "金额", "实付金额", "amount", "Total"],
        "order_date": ["订单日期", "日期", "创建时间", "下单时间", "date", "Created at", "purchase-date", "订单创建时间", "付款时间"],
        "customer_id": ["客户", "会员", "customer", "buyer-email", "Email", "买家会员名", "收货人"],
        "product_name": ["商品名称", "商品标题", "product", "sku", "Lineitem name", "商品"],
    }
    renamed: dict[str, str] = {}
    for col in df.columns:
        col_stripped = col.strip()
        for std_name, aliases in COLUMN_ALIASES.items():
            if col_stripped in aliases:
                renamed[col] = std_name
                break
    if renamed:
        df = df.rename(columns=renamed)

    # 类型转换
    if "order_date" in df.columns:
        df["order_date"] = pd.to_datetime(df["order_date"], errors="coerce")
        df = df.dropna(subset=["order_date"])
    if "order_amount" in df.columns:
        df["order_amount"] = pd.to_numeric(df["order_amount"], errors="coerce").fillna(0.0)

    return df


def _kpi_to_dict(kpi: KPIResult, label: str) -> dict[str, Any]:
    """将 KPIResult 转换为纯字典。"""
    return {
        "period": kpi.period_start if kpi.period_start else label,
        "total_orders": kpi.total_orders,
        "total_revenue": round(kpi.total_revenue, 2),
        "unique_customers": kpi.unique_customers,
        "avg_order_value": round(kpi.avg_order_value, 2),
        "conversion_rate": f"{kpi.conversion_rate:.1%}",
        "repeat_purchase_rate": f"{kpi.repeat_purchase_rate:.1%}",
        "avg_items_per_order": round(kpi.avg_items_per_order, 1),
        "refund_rate": f"{kpi.refund_rate:.1%}",
    }


def _empty_kpi_dict(label: str) -> dict[str, Any]:
    """返回空 KPI 字典。"""
    return {
        "period": label,
        "total_orders": 0,
        "total_revenue": 0.0,
        "unique_customers": 0,
        "avg_order_value": 0.0,
        "conversion_rate": "0.0%",
        "repeat_purchase_rate": "0.0%",
        "avg_items_per_order": 0.0,
        "refund_rate": "0.0%",
    }
