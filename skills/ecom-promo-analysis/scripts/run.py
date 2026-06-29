#!/usr/bin/env python3
"""
电商大促活动分析 CLI (E-Commerce Promotion Analysis Command Line)

基于活动期订单 CSV 生成大促活动复盘报告，支持文本和 JSON 输出格式。

Usage:
    # 基本活动复盘
    python scripts/run.py --input orders.csv \\
        --campaign-config '{"dates": {"pre-heat": ["2026-03-01","2026-03-03"], "peak": ["2026-03-04","2026-03-06"], "return": ["2026-03-07","2026-03-08"]}}'

    # 含成本和基线数据的完整分析
    python scripts/run.py --input orders.csv \\
        --campaign-config '{"dates": {...}, "costs": {"ad_spend": 680000, "discount_cost": 852000}, "baseline_file": "baseline.csv"}'

    # JSON 格式输出到文件
    python scripts/run.py --input orders.csv --campaign-config config.json --format json --output report.json

    # 纯 JSON 字符串形式的配置
    python scripts/run.py --input orders.csv \\
        --campaign-config '{"dates": {"pre-heat": ["2026-03-01","2026-03-03"], "peak": ["2026-03-04","2026-03-06"], "return": ["2026-03-07","2026-03-08"]}, "costs": {"ad_spend": 680000, "discount_cost": 852000, "logistics_subsidy": 128000}}' \\
        --format json

Example:
    python scripts/run.py --input ./data/promo_orders.csv --campaign-config ./promo_config.json --format json
"""

from __future__ import annotations

import argparse
import json
import logging
import sys
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Optional

import pandas as pd

from .core import generate_promo_report

logger = logging.getLogger("ecom-promo-analysis")

# ═══════════════════════════════════════════════════════
# CLI Argument Parsing
# ═══════════════════════════════════════════════════════


def build_parser() -> argparse.ArgumentParser:
    """构建命令行参数解析器。"""
    parser = argparse.ArgumentParser(
        prog="ecom-promo-analysis",
        description="电商大促活动分析工具 -- 输入活动期订单 CSV + 配置，输出活动复盘报告、ROI 分析与优化建议",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog="""
Examples:
  %(prog)s --input orders.csv --campaign-config '{"dates": {"pre-heat": [...]}}'
  %(prog)s --input orders.csv --campaign-config config.json --format json --output report.json
  %(prog)s --input orders.csv --campaign-config '{"dates": {...}, "costs": {...}}' --format json
  %(prog)s --input orders.csv --campaign-config config.json --name "2026 38女王节"
  %(prog)s --input orders.csv --campaign-config config.json --verbose
        """,
    )

    # 输入输出
    io_group = parser.add_argument_group("Input / Output")
    io_group.add_argument(
        "-i", "--input",
        required=True,
        help="活动期订单 CSV 文件路径",
    )
    io_group.add_argument(
        "-c", "--campaign-config",
        required=True,
        help=(
            "活动配置文件路径 (JSON) 或 JSON 字符串。"
            "格式: {\"dates\": {\"pre-heat\": [start, end], \"peak\": [start, end], \"return\": [start, end]}, "
            "\"costs\": {\"ad_spend\": 680000, \"discount_cost\": 852000, \"logistics_subsidy\": 128000}, "
            "\"baseline_file\": \"baseline.csv\"}"
        ),
    )
    io_group.add_argument(
        "-o", "--output",
        default=None,
        help="输出文件路径 (默认 stdout)",
    )
    io_group.add_argument(
        "--encoding",
        default=None,
        help="CSV 文件编码 (默认: 自动检测)",
    )

    # 报告选项
    report_group = parser.add_argument_group("Report Options")
    report_group.add_argument(
        "-f", "--format",
        default="text",
        choices=["text", "json"],
        help="输出格式 (默认: text)",
    )
    report_group.add_argument(
        "-n", "--name",
        default=None,
        help="活动名称 (如 '2026 38女王节')",
    )
    report_group.add_argument(
        "--top-n",
        type=int,
        default=10,
        help="SKU 排行数量 (默认: 10)",
    )
    report_group.add_argument(
        "--no-quality",
        action="store_true",
        default=False,
        help="不包含数据质量报告",
    )

    # 日志
    parser.add_argument(
        "--verbose", "-v",
        action="store_true",
        default=False,
        help="输出详细日志信息",
    )

    return parser


# ═══════════════════════════════════════════════════════
# Campaign Config Loading
# ═══════════════════════════════════════════════════════


def load_campaign_config(config_arg: str) -> dict[str, Any]:
    """
    加载活动配置。支持 JSON 字符串和文件路径两种方式。

    配置格式:
    {
        "dates": {
            "pre-heat": ["2026-03-01", "2026-03-03"],
            "peak": ["2026-03-04", "2026-03-06"],
            "return": ["2026-03-07", "2026-03-08"]
        },
        "costs": {
            "ad_spend": 680000,
            "discount_cost": 852000,
            "logistics_subsidy": 128000
        },
        "baseline_file": "path/to/baseline.csv"
    }

    Args:
        config_arg: JSON 字符串或文件路径

    Returns:
        dict: 解析后的配置字典

    Raises:
        ValueError: 配置解析失败或格式校验未通过
    """
    # 尝试先作为文件路径解析
    config_path = Path(config_arg)
    if config_path.exists():
        logger.info("从文件加载活动配置: %s", config_arg)
        raw = config_path.read_text(encoding="utf-8")
    else:
        logger.info("从命令行参数解析活动配置")
        raw = config_arg

    try:
        config = json.loads(raw)
    except json.JSONDecodeError as e:
        raise ValueError(f"活动配置 JSON 解析失败: {e}")

    # 校验日期配置
    dates = config.get("dates")
    if not dates:
        raise ValueError("活动配置缺少 'dates' 字段")

    # 转换日期格式: list -> tuple
    parsed_dates: dict[str, tuple[str, str]] = {}
    for phase, date_range in dates.items():
        if not isinstance(date_range, (list, tuple)) or len(date_range) != 2:
            raise ValueError(f"阶段 '{phase}' 的日期格式错误，应为 [start, end]")
        parsed_dates[phase] = (str(date_range[0]), str(date_range[1]))

    config["dates"] = parsed_dates

    # 校验成本 (可选)
    costs = config.get("costs", {})

    return config


# ═══════════════════════════════════════════════════════
# CSV Loading
# ═══════════════════════════════════════════════════════


def load_csv(file_path: str, encoding: Optional[str] = None) -> pd.DataFrame:
    """
    加载订单 CSV 文件。

    Args:
        file_path: CSV 文件路径
        encoding: 文件编码。为 None 时自动检测。

    Returns:
        pd.DataFrame: 解析后的 DataFrame

    Raises:
        FileNotFoundError: 文件不存在
        ValueError: 缺少必要字段
    """
    path = Path(file_path)
    if not path.exists():
        raise FileNotFoundError(f"文件不存在: {file_path}")

    # 自动检测编码
    if encoding is None:
        encoding = _detect_encoding(path)

    logger.info("加载 CSV: %s (编码: %s)", file_path, encoding)

    try:
        df = pd.read_csv(path, encoding=encoding)
    except UnicodeDecodeError:
        logger.warning("编码 %s 解析失败, 尝试 gbk 回退", encoding)
        df = pd.read_csv(path, encoding="gbk")

    # 自动映射列名
    df = _normalize_columns(df)

    if "order_date" not in df.columns:
        raise ValueError("CSV 中未找到 order_date 列，请确保数据包含订单日期字段")

    if "order_amount" not in df.columns:
        raise ValueError("CSV 中未找到 order_amount 列，请确保数据包含订单金额字段")

    # 转换日期
    df["order_date"] = pd.to_datetime(df["order_date"], errors="coerce")

    # 转换金额
    df["order_amount"] = pd.to_numeric(df["order_amount"], errors="coerce").fillna(0.0)

    # 丢弃无法解析日期的行
    before = len(df)
    df = df.dropna(subset=["order_date"])
    if len(df) < before:
        logger.warning("丢弃了 %d 行无法解析日期的记录", before - len(df))

    return df


def _detect_encoding(path: Path, sample_bytes: int = 8192) -> str:
    """检测文件编码。"""
    raw = path.read_bytes()[:sample_bytes]
    for enc in ("utf-8", "gbk", "gb2312"):
        try:
            raw.decode(enc)
            return enc
        except (UnicodeDecodeError, LookupError):
            continue
    return "gbk"


def _normalize_columns(df: pd.DataFrame) -> pd.DataFrame:
    """
    尝试将常见中英文列名映射为标准列名。
    """
    COLUMN_ALIASES: dict[str, list[str]] = {
        "order_id": ["订单编号", "订单号", "order_id", "Name", "order-id", "京东订单号", "订单ID"],
        "order_amount": ["订单金额", "金额", "实付金额", "amount", "Total", "item-price", "总金额", "支付金额", "order_amount"],
        "order_date": ["订单日期", "日期", "创建时间", "下单时间", "date", "Created at", "purchase-date", "订单创建时间", "付款时间"],
        "customer_id": ["客户", "会员", "customer", "buyer-email", "Email", "买家会员名", "收货人", "买家昵称"],
        "product_name": ["商品名称", "商品标题", "product", "sku", "Lineitem name", "商品", "SKU"],
        "product_id": ["商品编码", "SKU ID", "sku_id", "sku id", "商品编号", "商品ID", "asin", "Lineitem sku"],
        "quantity": ["数量", "quantity", "qty", "购买数量", "Lineitem quantity"],
        "is_paid": ["is_paid", "订单状态", "是否支付", "支付状态"],
        "traffic_count": ["访客数", "traffic", "uv", "访客"],
        "cart_count": ["加购数", "cart", "加购数量", "加入购物车"],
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
        logger.info("列名映射完成: %d 列已转换", len(renamed))

    return df


# ═══════════════════════════════════════════════════════
# Report Formatting
# ═══════════════════════════════════════════════════════


def format_report_text(report: dict[str, Any]) -> str:
    """
    将大促活动复盘报告格式化为可读文本。

    Args:
        report: generate_promo_report 返回的字典

    Returns:
        str: 格式化文本
    """
    lines: list[str] = []
    name = report.get("campaign_name", "活动")
    period = report.get("campaign_period", "")
    lines.append(f"大促活动复盘 | {name}")
    lines.append("=" * 48)
    lines.append(f"活动时间: {period}")
    lines.append("")

    # 警告
    if "warning" in report:
        lines.append(f"[警告] {report['warning']}")
        lines.append("")

    # 活动 KPI
    kpis = report.get("campaign_kpis", {})
    campaign = kpis.get("campaign", {})
    lines.append("[活动概览]")
    lines.append(f"  销售额:    ¥{campaign.get('total_revenue', 0):,.2f}")
    lines.append(f"  订单量:    {campaign.get('total_orders', 0):,}")
    lines.append(f"  客单价:    ¥{campaign.get('avg_order_value', 0):.2f}")
    lines.append(f"  新客数:    {kpis.get('incremental', {}).get('new_customers', 0):,}")
    lines.append(f"  老客复购:  {kpis.get('incremental', {}).get('repeat_customers', 0):,}")
    lines.append("")

    # 增量效果
    inc = kpis.get("incremental", {})
    if inc:
        lines.append("[效果评估]")
        lines.append(f"  增量收入:  ¥{inc.get('revenue_increment', 0):,.2f}")
        lines.append(f"  收入增幅:  +{inc.get('revenue_uplift_pct', 0):.0f}%")
        lines.append(f"  增量订单:  {inc.get('order_increment', 0):,}")
        lines.append(f"  订单增幅:  +{inc.get('order_uplift_pct', 0):.0f}%")
        lines.append("")

    # 阶段分割
    seg = report.get("segment_analysis", {})
    segments = seg.get("segments", {})
    if segments:
        lines.append("[阶段分析]")
        for phase in ["pre-heat", "peak", "return"]:
            data = segments.get(phase)
            if not data:
                continue
            phase_label = {"pre-heat": "预热期", "peak": "爆发期", "return": "返场期"}.get(phase, phase)
            rev = data.get("total_revenue", 0)
            ord_cnt = data.get("total_orders", 0)
            share = data.get("share_pct", {})
            lines.append(f"  {phase_label}: ¥{rev:,.0f} ({share.get('revenue', 0):.0f}%) | "
                         f"{ord_cnt:,} 单 ({share.get('orders', 0):.0f}%)")
        lines.append(f"  合计: ¥{seg.get('total_revenue', 0):,.2f} | {seg.get('total_orders', 0):,} 单")
        lines.append("")

    # ROI
    roi = report.get("roi", {})
    if roi and roi.get("total_cost", 0) > 0:
        lines.append("[ROI 分析]")
        lines.append(f"  总投入:    ¥{roi.get('total_cost', 0):,.2f}")
        lines.append(f"  增量收入:  ¥{roi.get('revenue_increment', 0):,.2f}")
        lines.append(f"  ROI:       {roi.get('roi_label', '0')} (投入1元，回报{roi.get('roi_ratio', 0):.2f}元)")
        lines.append(f"  净利润:    ¥{roi.get('net_profit', 0):,.2f}")

        cost_pcts = roi.get("cost_breakdown_pct", {})
        if cost_pcts:
            lines.append("  成本结构:")
            for cost_key, pct in cost_pcts.items():
                cost_label = {"ad_spend": "广告投放", "discount_cost": "促销折扣",
                              "logistics_subsidy": "物流补贴", "other": "其他"}.get(cost_key, cost_key)
                lines.append(f"    - {cost_label}: {pct:.0f}%")
        lines.append("")

    # 转化漏斗
    funnel = report.get("conversion_funnel", {})
    if funnel and funnel.get("funnel_rates"):
        rates = funnel["funnel_rates"]
        lines.append("[转化漏斗]")
        lines.append(f"  访客数:      {funnel.get('traffic', 0):,}")
        if funnel.get("cart") is not None:
            lines.append(f"  加购数:      {funnel.get('cart'):,} ({rates.get('traffic_to_cart', 'N/A')})")
        lines.append(f"  订单量:      {funnel.get('orders', 0):,} ({rates.get('traffic_to_order', 'N/A')})")
        lines.append(f"  支付订单:    {funnel.get('paid_orders', 0):,} ({rates.get('order_to_paid', 'N/A')})")
        lines.append("")

    # 峰值分析
    peak = report.get("peak_load", {})
    if peak.get("hourly_distribution"):
        lines.append("[峰值分析]")
        peak_hour = peak.get("peak_hour")
        peak_rev = peak.get("peak_orders", 0)
        if peak_hour is not None:
            lines.append(f"  峰值时段: {peak_hour}:00 ({peak_rev} 单, ¥{peak.get('peak_revenue', 0):,.2f})")
        lines.append(f"  凌晨占比:  {peak.get('off_peak_rate', 0):.1f}%")
        top3 = peak.get("top_3_hours", [])
        if top3:
            lines.append("  Top 3 峰值时段:")
            for h in top3:
                lines.append(f"    {h.get('hour', '')}:00 - {h.get('orders', 0)} 单, ¥{h.get('revenue', 0):,.2f}")
        lines.append("")

    # Top SKU
    top_skus = report.get("top_skus", [])
    if top_skus:
        lines.append("[Top SKU]")
        for i, sku in enumerate(top_skus[:10], 1):
            lines.append(f"  {i}. {sku.get('product', 'N/A')}: "
                         f"¥{sku.get('revenue', 0):,.2f} ({sku.get('share_pct', '0%')})")
        lines.append("")

    # 优化建议
    suggestions = report.get("optimization_suggestions", [])
    if suggestions:
        lines.append("[优化建议]")
        for sug in suggestions:
            sug_type = sug.get("type", "info")
            icon = "✅" if sug_type == "success" else ("⚠️" if sug_type == "improvement" else "🔴")
            lines.append(f"  {icon} {sug.get('title', '')}")
            lines.append(f"     {sug.get('content', '')}")
            for action in sug.get("actions", []):
                lines.append(f"     - {action}")
        lines.append("")

    # 样本检查
    sample_check = report.get("sample_check", {})
    if sample_check:
        lines.append("[样本检查]")
        lines.append(f"  {sample_check.get('message', '')}")
        lines.append("")

    lines.append("=" * 48)
    lines.append(f"报告生成时间: {report.get('generated_at', '')}")
    return "\n".join(lines)


def format_report_json(report: dict[str, Any]) -> str:
    """将大促活动复盘报告格式化为 JSON 字符串。"""
    serializable = _make_serializable(report)
    return json.dumps(serializable, ensure_ascii=False, indent=2)


def _make_serializable(obj: Any) -> Any:
    """递归地将对象转换为 JSON 可序列化格式。"""
    if isinstance(obj, dict):
        return {k: _make_serializable(v) for k, v in obj.items()}
    elif isinstance(obj, list):
        return [_make_serializable(v) for v in obj]
    elif isinstance(obj, (int, float)):
        if isinstance(obj, float) and (obj != obj):  # NaN check
            return None
        return obj
    elif isinstance(obj, str):
        return obj
    elif obj is None:
        return None
    else:
        return str(obj)


# ═══════════════════════════════════════════════════════
# Main Entry Point
# ═══════════════════════════════════════════════════════


def main(argv: Optional[list[str]] = None) -> int:
    """
    CLI 主入口。

    Args:
        argv: 命令行参数列表。为 None 时使用 sys.argv[1:]。

    Returns:
        int: 退出码 (0 = 成功, 1 = 错误)
    """
    parser = build_parser()
    args = parser.parse_args(argv)

    # 日志级别
    log_level = logging.DEBUG if args.verbose else logging.INFO
    logging.basicConfig(
        level=log_level,
        format="%(asctime)s [%(levelname)s] %(name)s: %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    start_time = time.time()

    try:
        # 加载活动配置
        campaign_config = load_campaign_config(args.campaign_config)
        campaign_dates: dict[str, tuple[str, str]] = campaign_config["dates"]
        costs: dict[str, float] = campaign_config.get("costs", {})
        baseline_file: Optional[str] = campaign_config.get("baseline_file")

        logger.info("活动配置加载完成: %d 个阶段, %d 项成本",
                     len(campaign_dates), len(costs))

        # 活动名称
        campaign_name = args.name
        if not campaign_name:
            # 尝试从日期推断
            date_keys = list(campaign_dates.keys())
            if date_keys:
                first_dates = campaign_dates[date_keys[0]]
                campaign_name = f"活动 ({first_dates[0]} ~ {campaign_dates[date_keys[-1]][1]})"

        # 检查输入文件
        input_path = Path(args.input)
        if not input_path.exists():
            logger.error("文件不存在: %s", args.input)
            return 1

        # 加载数据
        df = load_csv(str(input_path), encoding=args.encoding)

        logger.info("数据加载完成: %d 行 x %d 列", len(df), len(df.columns))

        # 构建配置
        config: dict[str, Any] = {
            "top_n": args.top_n,
            "campaign_name": campaign_name or "活动",
            "include_quality_report": not args.no_quality,
        }
        if baseline_file:
            config["baseline_file"] = baseline_file

        # 生成报告
        report = generate_promo_report(df, campaign_dates, costs, config)

        # 输出
        if args.format == "json":
            output_str = format_report_json(report)
        else:
            output_str = format_report_text(report)

        if args.output:
            out_path = Path(args.output)
            out_path.parent.mkdir(parents=True, exist_ok=True)
            out_path.write_text(output_str, encoding="utf-8")
            logger.info("报告已写入: %s", out_path)
            print(f"报告已保存至: {out_path}")
        else:
            print(output_str)

        elapsed = time.time() - start_time
        logger.info("大促活动复盘报告生成完成, 耗时: %.2f 秒", elapsed)

        return 0

    except FileNotFoundError as e:
        logger.error("文件未找到: %s", e)
        return 1
    except ValueError as e:
        logger.error("参数或配置错误: %s", e)
        return 1
    except Exception as e:
        logger.exception("大促活动复盘报告生成失败: %s", e)
        return 1


# ═══════════════════════════════════════════════════════
# Script Entry
# ═══════════════════════════════════════════════════════

if __name__ == "__main__":
    sys.exit(main())
