#!/usr/bin/env python3
from __future__ import annotations

import json
import math
import shutil
import subprocess
import tempfile
import textwrap
from dataclasses import dataclass
from html import escape
from pathlib import Path
from typing import Iterable


ROOT = Path(__file__).resolve().parents[1]
DIAGRAM_DIR = ROOT / "diagrams"
EXPORT_DIR = ROOT / "exports"

BG = "#fdf8f6"
PANEL = "#fcf5f2"
CARD = "#ffffff"
TEXT = "#35141a"
BODY = "#59585e"
MUTED = "#9b9795"
RED = "#d75c70"
RED_DARK = "#c44a5e"
GOLD = "#d8be78"
JADE = "#6e966e"
OCEAN = "#4f8fa4"
DANGER = "#d65b4f"
INK = "#2d1a1e"


@dataclass(frozen=True)
class Node:
    key: str
    title: str
    subtitle: str
    x: int
    y: int
    w: int = 180
    h: int = 92
    fill: str = CARD
    stroke: str = RED
    kind: str = "rect"


@dataclass(frozen=True)
class Edge:
    src: str
    dst: str
    label: str = ""
    color: str = RED
    dashed: bool = False


@dataclass(frozen=True)
class Band:
    title: str
    x: int
    y: int
    w: int
    h: int
    color: str = RED


@dataclass(frozen=True)
class Diagram:
    slug: str
    title: str
    subtitle: str
    width: int
    height: int
    bands: tuple[Band, ...]
    nodes: tuple[Node, ...]
    edges: tuple[Edge, ...]
    notes: tuple[str, ...] = ()


def wrap_text(value: str, width: int) -> list[str]:
    lines: list[str] = []
    for part in value.split("\n"):
        if len(part) <= width:
            lines.append(part)
            continue
        lines.extend(textwrap.wrap(part, width=width, break_long_words=True))
    return lines


def svg_text(x: int, y: int, value: str, *, size: int = 16, color: str = TEXT, weight: int = 500, max_chars: int = 14) -> str:
    lines = wrap_text(value, max_chars)
    tspans = []
    for i, line in enumerate(lines):
        dy = "0" if i == 0 else str(size + 4)
        tspans.append(f'<tspan x="{x}" dy="{dy}">{escape(line)}</tspan>')
    return (
        f'<text x="{x}" y="{y}" fill="{color}" font-size="{size}" '
        f'font-weight="{weight}" dominant-baseline="hanging">{"".join(tspans)}</text>'
    )


def marker_defs() -> str:
    colors = {
        "red": RED,
        "gold": GOLD,
        "jade": JADE,
        "ocean": OCEAN,
        "danger": DANGER,
        "ink": INK,
    }
    markers = []
    for name, color in colors.items():
        markers.append(
            f'''
            <marker id="arrow-{name}" markerWidth="12" markerHeight="9" refX="10" refY="4.5" orient="auto">
              <path d="M0,0 L11,4.5 L0,9 Q2,4.5 0,0" fill="{color}"/>
            </marker>
            '''
        )
    return "\n".join(markers)


def color_marker(color: str) -> str:
    return {
        RED: "red",
        GOLD: "gold",
        JADE: "jade",
        OCEAN: "ocean",
        DANGER: "danger",
        INK: "ink",
    }.get(color, "red")


def node_center(node: Node) -> tuple[float, float]:
    return node.x + node.w / 2, node.y + node.h / 2


def node_edge_point(src: Node, dst: Node) -> tuple[int, int, int, int]:
    sx, sy = node_center(src)
    dx, dy = node_center(dst)
    if abs(dx - sx) >= abs(dy - sy):
        x1 = src.x + (src.w if dx > sx else 0)
        y1 = int(sy)
        x2 = dst.x if dx > sx else dst.x + dst.w
        y2 = int(dy)
    else:
        x1 = int(sx)
        y1 = src.y + (src.h if dy > sy else 0)
        x2 = int(dx)
        y2 = dst.y if dy > sy else dst.y + dst.h
    return int(x1), int(y1), int(x2), int(y2)


def render_svg(diagram: Diagram) -> str:
    nodes = {node.key: node for node in diagram.nodes}
    parts = [
        f'<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 {diagram.width} {diagram.height}" width="{diagram.width}" height="{diagram.height}">',
        """
        <style>
          text { font-family: "Helvetica Neue", "PingFang SC", "Microsoft YaHei", Arial, sans-serif; }
          .sketch { filter: url(#paper-shadow); }
        </style>
        """,
        "<defs>",
        marker_defs(),
        """
        <filter id="paper-shadow" x="-20%" y="-20%" width="140%" height="140%">
          <feDropShadow dx="0" dy="3" stdDeviation="3" flood-color="#35141a" flood-opacity="0.10"/>
        </filter>
        <pattern id="paper-grid" width="28" height="28" patternUnits="userSpaceOnUse">
          <path d="M 28 0 L 0 0 0 28" fill="none" stroke="#eadfda" stroke-width="0.7" opacity="0.55"/>
        </pattern>
        <pattern id="hatch-red" width="8" height="8" patternUnits="userSpaceOnUse" patternTransform="rotate(45)">
          <line x1="0" y1="0" x2="0" y2="8" stroke="#f4afb9" stroke-width="2" opacity="0.35"/>
        </pattern>
        """,
        "</defs>",
        f'<rect width="{diagram.width}" height="{diagram.height}" fill="{BG}"/>',
        f'<rect width="{diagram.width}" height="{diagram.height}" fill="url(#paper-grid)" opacity="0.8"/>',
        svg_text(42, 30, diagram.title, size=30, color=TEXT, weight=700, max_chars=42),
        svg_text(44, 74, diagram.subtitle, size=15, color=BODY, weight=400, max_chars=62),
    ]

    for band in diagram.bands:
        parts.append(
            f'<rect x="{band.x}" y="{band.y}" width="{band.w}" height="{band.h}" rx="24" '
            f'fill="{PANEL}" stroke="{band.color}" stroke-width="2" stroke-dasharray="10 8" opacity="0.92"/>'
        )
        parts.append(svg_text(band.x + 18, band.y + 16, band.title, size=18, color=band.color, weight=700, max_chars=24))

    for edge in diagram.edges:
        if edge.src not in nodes or edge.dst not in nodes:
            continue
        src = nodes[edge.src]
        dst = nodes[edge.dst]
        x1, y1, x2, y2 = node_edge_point(src, dst)
        marker = color_marker(edge.color)
        dash = ' stroke-dasharray="8 7"' if edge.dashed else ""
        mid_x = (x1 + x2) // 2
        mid_y = (y1 + y2) // 2
        if abs(x2 - x1) > 80 and abs(y2 - y1) > 40:
            corridor_x = mid_x
            path = f"M{x1},{y1} C{corridor_x},{y1} {corridor_x},{y2} {x2},{y2}"
        else:
            path = f"M{x1},{y1} L{x2},{y2}"
        parts.append(
            f'<path d="{path}" fill="none" stroke="{edge.color}" stroke-width="2.4" '
            f'stroke-linecap="round" stroke-linejoin="round" marker-end="url(#arrow-{marker})"{dash}/>'
        )
        if edge.label:
            label = escape(edge.label)
            label_w = max(74, min(230, len(label) * 12))
            parts.append(
                f'<rect x="{mid_x - label_w // 2}" y="{mid_y - 18}" width="{label_w}" height="27" '
                f'rx="12" fill="{BG}" stroke="{edge.color}" stroke-width="1" opacity="0.96"/>'
            )
            parts.append(
                f'<text x="{mid_x}" y="{mid_y - 10}" text-anchor="middle" fill="{BODY}" '
                f'font-size="12" font-weight="600">{label}</text>'
            )

    for node in diagram.nodes:
        if node.kind == "diamond":
            cx, cy = node_center(node)
            points = [
                (cx, node.y),
                (node.x + node.w, cy),
                (cx, node.y + node.h),
                (node.x, cy),
            ]
            pts = " ".join(f"{int(x)},{int(y)}" for x, y in points)
            parts.append(
                f'<polygon points="{pts}" fill="{node.fill}" stroke="{node.stroke}" stroke-width="2.2" '
                f'stroke-linejoin="round" class="sketch"/>'
            )
        elif node.kind == "ellipse":
            cx, cy = node_center(node)
            parts.append(
                f'<ellipse cx="{cx}" cy="{cy}" rx="{node.w / 2}" ry="{node.h / 2}" fill="{node.fill}" '
                f'stroke="{node.stroke}" stroke-width="2.2" class="sketch"/>'
            )
        else:
            parts.append(
                f'<rect x="{node.x}" y="{node.y}" width="{node.w}" height="{node.h}" rx="22" '
                f'fill="{node.fill}" stroke="{node.stroke}" stroke-width="2.2" class="sketch"/>'
            )
            parts.append(
                f'<path d="M{node.x + 14},{node.y + 14} C{node.x + 58},{node.y + 2} '
                f'{node.x + node.w - 60},{node.y + 4} {node.x + node.w - 14},{node.y + 16}" '
                f'fill="none" stroke="{node.stroke}" stroke-width="1.2" opacity="0.35"/>'
            )
        parts.append(svg_text(node.x + 16, node.y + 16, node.title, size=16, color=TEXT, weight=700, max_chars=12))
        parts.append(svg_text(node.x + 16, node.y + 44, node.subtitle, size=12, color=BODY, weight=400, max_chars=16))

    if diagram.notes:
        notes_y = diagram.height - 92
        parts.append(
            f'<rect x="42" y="{notes_y}" width="{diagram.width - 84}" height="54" rx="18" '
            f'fill="#ffffff" stroke="#eadfda" stroke-width="1.4"/>'
        )
        parts.append(svg_text(62, notes_y + 15, "证据边界：" + "；".join(diagram.notes), size=13, color=BODY, weight=500, max_chars=110))

    parts.append("</svg>")
    return "\n".join(parts)


def excalidraw_rect(node: Node, idx: int) -> list[dict]:
    base_id = f"{node.key}_{idx}"
    shape = {
        "id": base_id,
        "type": "diamond" if node.kind == "diamond" else "ellipse" if node.kind == "ellipse" else "rectangle",
        "x": node.x,
        "y": node.y,
        "width": node.w,
        "height": node.h,
        "angle": 0,
        "strokeColor": node.stroke,
        "backgroundColor": node.fill,
        "fillStyle": "hachure",
        "strokeWidth": 2,
        "strokeStyle": "solid",
        "roughness": 2,
        "opacity": 100,
        "groupIds": [],
        "frameId": None,
        "roundness": {"type": 3} if node.kind == "rect" else None,
        "seed": 1000 + idx,
        "version": 1,
        "versionNonce": 10000 + idx,
        "isDeleted": False,
        "boundElements": [],
        "updated": 1,
        "link": None,
        "locked": False,
    }
    if shape["roundness"] is None:
        shape.pop("roundness")
    text = {
        "id": f"{base_id}_text",
        "type": "text",
        "x": node.x + 16,
        "y": node.y + 14,
        "width": node.w - 32,
        "height": node.h - 24,
        "angle": 0,
        "strokeColor": TEXT,
        "backgroundColor": "transparent",
        "fillStyle": "solid",
        "strokeWidth": 1,
        "strokeStyle": "solid",
        "roughness": 1,
        "opacity": 100,
        "groupIds": [],
        "frameId": None,
        "seed": 3000 + idx,
        "version": 1,
        "versionNonce": 30000 + idx,
        "isDeleted": False,
        "boundElements": None,
        "updated": 1,
        "link": None,
        "locked": False,
        "text": f"{node.title}\n{node.subtitle}",
        "fontSize": 18,
        "fontFamily": 1,
        "textAlign": "left",
        "verticalAlign": "top",
        "containerId": None,
        "originalText": f"{node.title}\n{node.subtitle}",
        "lineHeight": 1.15,
        "baseline": 76,
    }
    return [shape, text]


def to_excalidraw(diagram: Diagram) -> dict:
    elements: list[dict] = []
    elements.append(
        {
            "id": f"{diagram.slug}_title",
            "type": "text",
            "x": 42,
            "y": 28,
            "width": diagram.width - 84,
            "height": 48,
            "angle": 0,
            "strokeColor": TEXT,
            "backgroundColor": "transparent",
            "fillStyle": "solid",
            "strokeWidth": 1,
            "strokeStyle": "solid",
            "roughness": 1,
            "opacity": 100,
            "groupIds": [],
            "frameId": None,
            "seed": 88,
            "version": 1,
            "versionNonce": 88,
            "isDeleted": False,
            "boundElements": None,
            "updated": 1,
            "link": None,
            "locked": False,
            "text": diagram.title,
            "fontSize": 34,
            "fontFamily": 1,
            "textAlign": "left",
            "verticalAlign": "top",
            "containerId": None,
            "originalText": diagram.title,
            "lineHeight": 1.1,
            "baseline": 36,
        }
    )
    for idx, band in enumerate(diagram.bands, start=1):
        elements.append(
            {
                "id": f"band_{diagram.slug}_{idx}",
                "type": "rectangle",
                "x": band.x,
                "y": band.y,
                "width": band.w,
                "height": band.h,
                "angle": 0,
                "strokeColor": band.color,
                "backgroundColor": PANEL,
                "fillStyle": "hachure",
                "strokeWidth": 2,
                "strokeStyle": "dashed",
                "roughness": 2,
                "opacity": 75,
                "groupIds": [],
                "frameId": None,
                "roundness": {"type": 3},
                "seed": 500 + idx,
                "version": 1,
                "versionNonce": 5000 + idx,
                "isDeleted": False,
                "boundElements": [],
                "updated": 1,
                "link": None,
                "locked": False,
            }
        )
        elements.append(
            {
                "id": f"band_{diagram.slug}_{idx}_label",
                "type": "text",
                "x": band.x + 20,
                "y": band.y + 16,
                "width": band.w - 40,
                "height": 26,
                "angle": 0,
                "strokeColor": band.color,
                "backgroundColor": "transparent",
                "fillStyle": "solid",
                "strokeWidth": 1,
                "strokeStyle": "solid",
                "roughness": 1,
                "opacity": 100,
                "groupIds": [],
                "frameId": None,
                "seed": 600 + idx,
                "version": 1,
                "versionNonce": 6000 + idx,
                "isDeleted": False,
                "boundElements": None,
                "updated": 1,
                "link": None,
                "locked": False,
                "text": band.title,
                "fontSize": 20,
                "fontFamily": 1,
                "textAlign": "left",
                "verticalAlign": "top",
                "containerId": None,
                "originalText": band.title,
                "lineHeight": 1.15,
                "baseline": 22,
            }
        )
    node_lookup = {node.key: node for node in diagram.nodes}
    for idx, edge in enumerate(diagram.edges, start=1):
        if edge.src not in node_lookup or edge.dst not in node_lookup:
            continue
        src = node_lookup[edge.src]
        dst = node_lookup[edge.dst]
        x1, y1, x2, y2 = node_edge_point(src, dst)
        elements.append(
            {
                "id": f"edge_{diagram.slug}_{idx}",
                "type": "arrow",
                "x": x1,
                "y": y1,
                "width": x2 - x1,
                "height": y2 - y1,
                "angle": 0,
                "strokeColor": edge.color,
                "backgroundColor": "transparent",
                "fillStyle": "solid",
                "strokeWidth": 2,
                "strokeStyle": "dashed" if edge.dashed else "solid",
                "roughness": 2,
                "opacity": 100,
                "groupIds": [],
                "frameId": None,
                "roundness": {"type": 2},
                "seed": 9000 + idx,
                "version": 1,
                "versionNonce": 90000 + idx,
                "isDeleted": False,
                "boundElements": None,
                "updated": 1,
                "link": None,
                "locked": False,
                "points": [[0, 0], [x2 - x1, y2 - y1]],
                "lastCommittedPoint": None,
                "startBinding": None,
                "endBinding": None,
                "startArrowhead": None,
                "endArrowhead": "arrow",
            }
        )
        if edge.label:
            elements.append(
                {
                    "id": f"edge_{diagram.slug}_{idx}_label",
                    "type": "text",
                    "x": (x1 + x2) / 2 - 52,
                    "y": (y1 + y2) / 2 - 20,
                    "width": 130,
                    "height": 24,
                    "angle": 0,
                    "strokeColor": BODY,
                    "backgroundColor": "transparent",
                    "fillStyle": "solid",
                    "strokeWidth": 1,
                    "strokeStyle": "solid",
                    "roughness": 1,
                    "opacity": 100,
                    "groupIds": [],
                    "frameId": None,
                    "seed": 9500 + idx,
                    "version": 1,
                    "versionNonce": 95000 + idx,
                    "isDeleted": False,
                    "boundElements": None,
                    "updated": 1,
                    "link": None,
                    "locked": False,
                    "text": edge.label,
                    "fontSize": 13,
                    "fontFamily": 1,
                    "textAlign": "center",
                    "verticalAlign": "top",
                    "containerId": None,
                    "originalText": edge.label,
                    "lineHeight": 1.15,
                    "baseline": 15,
                }
            )
    for idx, node in enumerate(diagram.nodes, start=1):
        elements.extend(excalidraw_rect(node, idx))
    return {
        "type": "excalidraw",
        "version": 2,
        "source": "https://excalidraw.com",
        "elements": elements,
        "appState": {
            "viewBackgroundColor": BG,
            "gridSize": 20,
        },
        "files": {},
    }


def diagrams() -> list[Diagram]:
    return [
        Diagram(
            slug="business-architecture",
            title="业务架构图：从跨境业务信号到 Skill 工作流中枢",
            subtitle="用户、业务链路、应用服务、数据源和治理闭环在同一张图中对齐",
            width=1480,
            height=960,
            bands=(
                Band("用户与业务问题", 40, 120, 280, 650, RED),
                Band("Cross-Border Growth OS", 360, 120, 500, 650, GOLD),
                Band("数据与图谱事实源", 900, 120, 250, 650, OCEAN),
                Band("汇报与治理闭环", 1190, 120, 250, 650, JADE),
            ),
            nodes=(
                Node("brand", "品牌负责人", "判断资源投入\n和 Go/No-Go", 80, 190, 200, 90, "#ffffff", RED),
                Node("pm", "选品经理", "SKU 机会\n需求验证", 80, 320, 200, 90, "#ffffff", GOLD),
                Node("ops", "Amazon 运营", "Listing/PPC\n价格纠偏", 80, 450, 200, 90, "#ffffff", JADE),
                Node("scm", "供应链负责人", "库存/交期\n供应风险", 80, 580, 200, 90, "#ffffff", DANGER),
                Node("signal", "业务信号入口", "PPC 异常 / 选品不确定\n上新节奏 / 断货窗口", 405, 185, 210, 105, "#fff7ed", RED),
                Node("route", "可解释路由", "route-intent\nworkflow templates", 620, 205, 190, 85, "#f9d0d6", RED),
                Node("workflow", "四条主链路", "选品 / GTM\n运营 / 供应链", 460, 350, 300, 100, "#fff8dd", GOLD),
                Node("frontend", "Next.js 工作台", "首页 / 驾驶舱\nWorkflow / Catalog", 405, 520, 210, 105, "#ffffff", OCEAN),
                Node("backend", "FastAPI 服务层", "SkillIndex / Rules\nWorkflowService", 620, 520, 205, 105, "#ffffff", JADE),
                Node("skills", "skills/", "81 个 Skill\n64 个跨境电商", 925, 190, 195, 95, "#ffffff", RED),
                Node("layout", "layout/", "CSV / YAML\n48 条规则", 925, 340, 195, 95, "#ffffff", GOLD),
                Node("graph", "图谱文档", "60 个 code\n3 个 graph doc", 925, 490, 195, 95, "#ffffff", OCEAN),
                Node("report", "阶段汇报", "分析 / PPT\n视频脚本", 1220, 205, 185, 95, "#ffffff", RED),
                Node("govern", "入库治理", "doctor / eval\nopt / sync", 1220, 355, 185, 95, "#ffffff", JADE),
                Node("decision", "管理决策", "路线图\n风险与验证", 1220, 510, 185, 95, "#ffffff", GOLD),
            ),
            edges=(
                Edge("brand", "signal", "业务目标", RED),
                Edge("pm", "signal", "选品问题", GOLD),
                Edge("ops", "signal", "运营异常", JADE),
                Edge("scm", "signal", "库存风险", DANGER),
                Edge("signal", "route", "意图匹配", RED),
                Edge("route", "workflow", "推荐链路", GOLD),
                Edge("workflow", "frontend", "体验表达", OCEAN),
                Edge("backend", "frontend", "API", JADE),
                Edge("skills", "backend", "Skill catalog", RED),
                Edge("layout", "backend", "路由/索引", GOLD),
                Edge("graph", "backend", "图谱校验", OCEAN),
                Edge("frontend", "report", "汇报材料", RED),
                Edge("report", "govern", "复盘", JADE),
                Edge("govern", "decision", "验收", GOLD),
                Edge("decision", "signal", "下一轮信号", INK, dashed=True),
            ),
            notes=("当前实现以只读图谱与路由为主", "外部 API 与真实执行器不在 MVP 已落地范围内"),
        ),
        Diagram(
            slug="business-process",
            title="业务流程图：业务信号进入后的端到端闭环",
            subtitle="先判断问题，再补证据，最后输出行动和汇报，而不是直接生成报告",
            width=1500,
            height=900,
            bands=(
                Band("触发与判断", 40, 120, 350, 620, RED),
                Band("路由与证据", 430, 120, 430, 620, GOLD),
                Band("输出与复盘", 900, 120, 540, 620, JADE),
            ),
            nodes=(
                Node("trigger", "业务信号", "ACOS 上升\n机会不确定\n断货窗口", 90, 210, 220, 110, "#fff7ed", RED, "ellipse"),
                Node("classify", "问题归类", "选品 / GTM\n运营 / 供应链", 105, 380, 190, 110, "#fff8dd", GOLD, "diamond"),
                Node("intent", "意图路由", "route-intent\n命中工作流", 470, 205, 210, 95, "#f9d0d6", RED),
                Node("template", "工作流模板", "required inputs\nnodes / outputs", 620, 360, 210, 95, "#ffffff", GOLD),
                Node("evidence", "证据补齐", "ASIN / VOC / CSV\nPPC / 库存 / 交期", 470, 520, 260, 105, "#ffffff", OCEAN),
                Node("run", "执行草稿", "workflow_run\njob / report skeleton", 945, 205, 235, 100, "#ffffff", RED),
                Node("report", "结论优先报告", "机会 / 风险\n动作 / 依据", 1185, 205, 210, 100, "#ffffff", GOLD),
                Node("action", "行动队列", "Listing 修复\nPPC / 补货 / 内容", 990, 410, 240, 105, "#ffffff", JADE),
                Node("review", "阶段复盘", "PPT / 视频\n路线图 / 入库", 1195, 525, 210, 105, "#ffffff", OCEAN),
            ),
            edges=(
                Edge("trigger", "classify", "用户选择/输入", RED),
                Edge("classify", "intent", "归一化", GOLD),
                Edge("intent", "template", "匹配模板", RED),
                Edge("template", "evidence", "检查缺口", OCEAN),
                Edge("evidence", "run", "满足边界后", JADE),
                Edge("run", "report", "生成骨架", GOLD),
                Edge("report", "action", "拆动作", JADE),
                Edge("action", "review", "复盘", OCEAN),
                Edge("review", "classify", "沉淀新问题", INK, dashed=True),
            ),
            notes=("没有真实数据时只输出指标和验证方案", "每条动作必须绑定来源和衡量指标"),
        ),
        Diagram(
            slug="data-flow",
            title="数据流转图：从仓库资产到前端工作台",
            subtitle="系统事实源来自 skills 与 layout，不来自前端硬编码文案",
            width=1540,
            height=900,
            bands=(
                Band("源数据", 40, 130, 320, 590, RED),
                Band("结构化索引", 400, 130, 330, 590, GOLD),
                Band("服务与 API", 770, 130, 320, 590, OCEAN),
                Band("用户体验与产物", 1130, 130, 360, 590, JADE),
            ),
            nodes=(
                Node("skillmd", "SKILL.md", "技能说明\n输入输出/场景", 85, 210, 230, 95, "#ffffff", RED),
                Node("graphdoc", "Graph Docs", "CBEC / ECOM\nKE 图谱", 85, 355, 230, 95, "#ffffff", OCEAN),
                Node("rules", "routing_rules", "48 条规则\n5 类冲突", 85, 500, 230, 95, "#ffffff", GOLD),
                Node("sync", "sync_skills", "解析 skills\n生成 CSV", 440, 205, 230, 95, "#fff8dd", GOLD),
                Node("csv", "skills_structure", "81 skill\n14 列字段", 440, 350, 230, 95, "#ffffff", RED),
                Node("index", "master_index", "60 graph code\nskill dir 映射", 440, 500, 230, 95, "#ffffff", OCEAN),
                Node("skillindex", "SkillIndexService", "缓存签名\n过滤检索", 805, 205, 235, 95, "#ffffff", RED),
                Node("workflow", "WorkflowService", "四条模板\n意图匹配", 805, 350, 235, 95, "#ffffff", GOLD),
                Node("api", "API Routes", "/skills /workflows\n/routing-rules /route-intent", 805, 500, 235, 105, "#ffffff", OCEAN),
                Node("home", "首页信号台", "PPC/选品/GTM\n供应链场景", 1175, 195, 250, 95, "#ffffff", RED),
                Node("catalog", "Skill Catalog", "搜索/筛选\n详情卡", 1175, 345, 250, 95, "#ffffff", GOLD),
                Node("planner", "Workflow Planner", "推荐链路\n证据缺口", 1175, 500, 250, 95, "#ffffff", JADE),
            ),
            edges=(
                Edge("skillmd", "sync", "扫描", RED),
                Edge("sync", "csv", "写入", GOLD),
                Edge("csv", "index", "生成", OCEAN),
                Edge("graphdoc", "index", "引用 code", OCEAN),
                Edge("rules", "workflow", "路由条件", GOLD),
                Edge("csv", "skillindex", "读取", RED),
                Edge("index", "skillindex", "映射", OCEAN),
                Edge("skillindex", "api", "catalog", RED),
                Edge("workflow", "api", "templates", GOLD),
                Edge("api", "home", "信号数据", RED),
                Edge("api", "catalog", "skills", GOLD),
                Edge("api", "planner", "路由推荐", JADE),
            ),
            notes=("FastAPI 是文件资产到前端体验的边界", "CSV/YAML 可重建，源仍在 skills 与 layout"),
        ),
        Diagram(
            slug="indicator-system",
            title="指标体系图：不编造经营数据的价值度量框架",
            subtitle="先设计采集口径，再用真实工作流运行数据验证业务价值",
            width=1500,
            height=980,
            bands=(
                Band("北极星与激活", 40, 130, 360, 650, RED),
                Band("业务结果", 440, 130, 330, 650, GOLD),
                Band("商业与战略", 810, 130, 330, 650, OCEAN),
                Band("数据与治理", 1180, 130, 280, 650, JADE),
            ),
            nodes=(
                Node("north", "北极星", "有效完成工作流数", 115, 205, 210, 95, "#f9d0d6", RED),
                Node("activation", "激活", "目标到推荐路径\n< 60 秒", 115, 365, 210, 95, "#ffffff", GOLD),
                Node("input", "输入质量", "required_inputs\n完整率", 115, 525, 210, 95, "#ffffff", OCEAN),
                Node("selection", "选品价值", "Go/Hold/No-Go\n可解释率", 480, 205, 220, 95, "#ffffff", GOLD),
                Node("ops", "运营价值", "PPC/Listing\n动作完成率", 480, 365, 220, 95, "#ffffff", JADE),
                Node("supply", "供应链价值", "断货预警提前量\n补货点可信度", 480, 525, 220, 95, "#ffffff", DANGER),
                Node("commercial", "商业价值", "高风险投放/备货\n拦截数", 850, 245, 220, 95, "#ffffff", RED),
                Node("strategy", "战略价值", "Skill 复用率\n路线图命中率", 850, 445, 220, 95, "#ffffff", OCEAN),
                Node("dataq", "数据质量", "来源覆盖率\n证据绑定率", 1215, 245, 205, 95, "#ffffff", OCEAN),
                Node("govern", "治理质量", "图谱校验通过\n入库一次通过", 1215, 445, 205, 95, "#ffffff", JADE),
            ),
            edges=(
                Edge("north", "selection", "业务拆解", RED),
                Edge("north", "ops", "业务拆解", RED),
                Edge("north", "supply", "业务拆解", RED),
                Edge("activation", "north", "使用前提", GOLD),
                Edge("input", "north", "质量门槛", OCEAN),
                Edge("selection", "commercial", "降低误投", GOLD),
                Edge("ops", "commercial", "提高转化", JADE),
                Edge("supply", "commercial", "降低断货", DANGER),
                Edge("commercial", "strategy", "沉淀方法", OCEAN),
                Edge("dataq", "north", "证据可信", OCEAN, dashed=True),
                Edge("govern", "strategy", "复用能力", JADE),
            ),
            notes=("当前无真实经营数据接入，因此不填 ACOS/GMV/ROI 结果", "指标必须随 workflow_run 和 report schema 采集"),
        ),
        Diagram(
            slug="data-lineage",
            title="数据血缘图：哪些是事实源，哪些是派生输出",
            subtitle="把 skill 文件、同步脚本、索引、API、UI 和汇报产物的来源关系画清楚",
            width=1580,
            height=940,
            bands=(
                Band("事实源", 40, 130, 300, 630, RED),
                Band("派生索引", 380, 130, 320, 630, GOLD),
                Band("校验与服务", 740, 130, 330, 630, OCEAN),
                Band("消费与再沉淀", 1110, 130, 420, 630, JADE),
            ),
            nodes=(
                Node("skillmd", "skills/*/SKILL.md", "name / description\ninput / output", 75, 190, 230, 100, "#ffffff", RED),
                Node("metayaml", ".skill-meta", "manifest / eval\ncompatibility", 75, 340, 230, 95, "#ffffff", GOLD),
                Node("graphmd", "*_GRAPH.md", "业务链路\ncode 引用", 75, 485, 230, 95, "#ffffff", OCEAN),
                Node("syncskills", "sync_skills.py", "扫描 skill\n保留人工字段", 420, 200, 225, 95, "#fff8dd", GOLD),
                Node("csv", "skills_structure.csv", "81 rows\n14 columns", 420, 345, 225, 95, "#ffffff", RED),
                Node("syncindex", "sync_master_index.py", "CSV -> YAML\n60 codes", 420, 490, 225, 95, "#ffffff", OCEAN),
                Node("validate", "validate_graph", "master index\nrouting / docs", 780, 195, 235, 95, "#ffffff", JADE),
                Node("services", "Backend Services", "SkillIndex\nRoutingRules\nWorkflow", 780, 350, 235, 105, "#ffffff", OCEAN),
                Node("contracts", "API Contracts", "Pydantic schema\nfrontend types", 780, 515, 235, 95, "#ffffff", GOLD),
                Node("ui", "Next.js UI", "信号台 / Catalog\nWorkflow Planner", 1160, 190, 260, 105, "#ffffff", RED),
                Node("reports", "阶段汇报产物", "Markdown / PPT\nVideo / Diagram", 1160, 365, 260, 105, "#ffffff", GOLD),
                Node("library", "Skill 入库复盘", "doctor / eval / opt\n再同步", 1160, 540, 260, 105, "#ffffff", JADE),
            ),
            edges=(
                Edge("skillmd", "syncskills", "解析", RED),
                Edge("metayaml", "syncskills", "补充", GOLD),
                Edge("syncskills", "csv", "主表", GOLD),
                Edge("csv", "syncindex", "生成", OCEAN),
                Edge("syncindex", "validate", "校验输入", OCEAN),
                Edge("graphmd", "validate", "引用校验", OCEAN),
                Edge("validate", "services", "可信源", JADE),
                Edge("csv", "services", "读取 skill", RED),
                Edge("services", "contracts", "schema", GOLD),
                Edge("contracts", "ui", "API 消费", RED),
                Edge("ui", "reports", "汇报输出", GOLD),
                Edge("reports", "library", "复盘", JADE),
                Edge("library", "skillmd", "新/改 Skill", INK, dashed=True),
            ),
            notes=("正式事实源是 skills 与 layout", "报告和图只是派生物，不能反向替代源数据"),
        ),
    ]


def write_html_architecture(path: Path) -> None:
    boxes = "\n".join(
        [
            tech_box(60, 160, 190, 96, "skills/", "81 Skills\n64 CBEC", RED),
            tech_box(60, 300, 190, 96, "layout/", "CSV / YAML\n48 rules", GOLD),
            tech_box(60, 440, 190, 96, "graph docs", "60 codes\n3 graph files", OCEAN),
            tech_box(
                380,
                150,
                270,
                120,
                "FastAPI",
                "/api/skills\n/api/workflows\n/api/routing-rules\n/api/route-intent",
                JADE,
            ),
            tech_box(
                380,
                310,
                270,
                100,
                "Services",
                "SkillIndex\nWorkflowService\nRoutingRulesService",
                OCEAN,
            ),
            tech_box(380, 460, 270, 100, "Validation", "sync dry-run\ngraph consistency", GOLD),
            tech_box(
                770,
                150,
                270,
                120,
                "Next.js Workbench",
                "Landing Signal Panel\nSkill Catalog\nWorkflow Planner",
                RED,
            ),
            tech_box(770, 330, 270, 100, "Stage Reporting", "Markdown\nPPT / Video\nDiagrams", GOLD),
            tech_box(770, 480, 270, 100, "Governance Loop", "doctor / eval / opt\nindex sync", JADE),
        ]
    )
    html = f"""<!doctype html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8">
  <meta name="viewport" content="width=device-width, initial-scale=1">
  <title>Lute Starlink Technical Architecture</title>
  <style>
    :root {{
      color-scheme: dark;
      --bg: #140b0e;
      --panel: #211316;
      --line: #533137;
      --text: #fff8f2;
      --muted: #d8c5be;
      --red: {RED};
      --gold: {GOLD};
      --jade: {JADE};
      --ocean: {OCEAN};
    }}
    body {{
      margin: 0;
      background: radial-gradient(circle at 20% 0%, #3a1d25 0, var(--bg) 42%);
      color: var(--text);
      font-family: "Helvetica Neue", "PingFang SC", "Microsoft YaHei", Arial, sans-serif;
    }}
    main {{ width: min(1180px, calc(100vw - 48px)); margin: 40px auto; }}
    h1 {{ font-size: 32px; margin: 0 0 8px; }}
    p {{ color: var(--muted); margin: 0 0 24px; }}
    .card {{ background: rgba(33, 19, 22, 0.88); border: 1px solid var(--line); border-radius: 28px; padding: 24px; box-shadow: 0 24px 80px rgba(0,0,0,.28); }}
    .summary {{ display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; margin-top: 18px; }}
    .summary div {{ border: 1px solid var(--line); border-radius: 20px; padding: 18px; background: rgba(255,255,255,.04); }}
    .summary strong {{ display: block; color: var(--gold); margin-bottom: 8px; }}
    svg {{ width: 100%; height: auto; }}
    text {{ font-family: "Helvetica Neue", "PingFang SC", "Microsoft YaHei", Arial, sans-serif; }}
  </style>
</head>
<body>
<main>
  <h1>Lute Starlink 技术架构图</h1>
  <p>Architecture Diagram Skill 视角：源数据、FastAPI、Next.js、汇报产物和治理脚本的边界。</p>
  <section class="card">
    <svg viewBox="0 0 1120 680" role="img" aria-label="Lute Starlink technical architecture">
      <defs>
        <marker id="arrow" markerWidth="10" markerHeight="7" refX="9" refY="3.5" orient="auto">
          <polygon points="0 0, 10 3.5, 0 7" fill="{GOLD}"/>
        </marker>
        <pattern id="grid" width="40" height="40" patternUnits="userSpaceOnUse">
          <path d="M 40 0 L 0 0 0 40" fill="none" stroke="#3a252a" stroke-width="0.7"/>
        </pattern>
      </defs>
      <rect width="1120" height="680" rx="22" fill="#170c10"/>
      <rect width="1120" height="680" rx="22" fill="url(#grid)" opacity=".8"/>
      <text x="40" y="54" fill="#fff8f2" font-size="26" font-weight="700">Cross-Border Growth OS</text>
      <text x="40" y="84" fill="#d8c5be" font-size="14">Read-only skill graph routing now, execution/report persistence later.</text>
      <g fill="none" stroke="{GOLD}" stroke-width="2" marker-end="url(#arrow)">
        <path d="M 250 210 L 380 210"/>
        <path d="M 250 350 L 380 350"/>
        <path d="M 250 490 L 380 490"/>
        <path d="M 650 210 L 770 210"/>
        <path d="M 650 350 L 770 350"/>
        <path d="M 650 490 L 770 490"/>
      </g>
      {boxes}
    </svg>
  </section>
  <section class="summary">
    <div><strong>当前事实</strong><span>系统已实现只读索引、路由规则 API 和前端工作台表达。</span></div>
    <div><strong>MVP 边界</strong><span>不宣称外部平台 API 和真实 SkillRunner 已完成。</span></div>
    <div><strong>下一阶段</strong><span>补 workflow_run、upload、report schema 和真实数据验证。</span></div>
  </section>
</main>
</body>
</html>
"""
    path.write_text(strip_trailing_whitespace(html), encoding="utf-8")


def tech_box(x: int, y: int, w: int, h: int, title: str, subtitle: str, color: str) -> str:
    lines = "".join(
        f'<tspan x="{x + 18}" dy="{0 if i == 0 else 18}">{escape(line)}</tspan>'
        for i, line in enumerate(subtitle.splitlines())
    )
    return f'''
      <g>
        <rect x="{x}" y="{y}" width="{w}" height="{h}" rx="16" fill="#211316" stroke="{color}" stroke-width="2"/>
        <text x="{x + 18}" y="{y + 30}" fill="#fff8f2" font-size="17" font-weight="700">{escape(title)}</text>
        <text x="{x + 18}" y="{y + 58}" fill="#d8c5be" font-size="13">{lines}</text>
      </g>
    '''


def find_chrome() -> str | None:
    for candidate in (
        shutil.which("google-chrome"),
        shutil.which("chromium"),
        "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",
    ):
        if candidate and Path(candidate).exists():
            return candidate
    return None


def export_png(svg_path: Path, png_path: Path, width: int, height: int) -> None:
    qlmanage = shutil.which("qlmanage")
    if qlmanage:
        with tempfile.TemporaryDirectory() as tmp_dir:
            result = subprocess.run(
                [qlmanage, "-t", "-s", str(max(width, height)), "-o", tmp_dir, str(svg_path)],
                check=False,
                stdout=subprocess.PIPE,
                stderr=subprocess.PIPE,
                text=True,
            )
            generated = Path(tmp_dir) / f"{svg_path.name}.png"
            if result.returncode == 0 and generated.exists():
                shutil.copyfile(generated, png_path)
                return
            print(f"qlmanage png export failed for {svg_path.name}: {result.stderr.strip()}")

    chrome = find_chrome()
    if chrome is None:
        print(f"skip png, no chrome fallback: {svg_path}")
        return

    result = subprocess.run(
        [
            chrome,
            "--headless=new",
            "--disable-gpu",
            "--hide-scrollbars",
            f"--window-size={width},{height}",
            f"--screenshot={png_path}",
            svg_path.resolve().as_uri(),
        ],
        check=False,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        timeout=30,
    )
    if result.returncode != 0:
        raise RuntimeError(
            f"Chrome PNG export failed for {svg_path}: {result.stderr.strip()}"
        )


def load_font(size: int, bold: bool = False):
    from PIL import ImageFont

    candidates = [
        "/System/Library/Fonts/PingFang.ttc",
        "/System/Library/Fonts/STHeiti Light.ttc",
        "/Library/Fonts/Arial Unicode.ttf",
        "/System/Library/Fonts/Supplemental/Arial Unicode.ttf",
    ]
    for candidate in candidates:
        path = Path(candidate)
        if path.exists():
            try:
                return ImageFont.truetype(str(path), size=size, index=0)
            except Exception:
                continue
    return ImageFont.load_default()


def draw_multiline(draw, xy: tuple[int, int], text: str, font, fill: str, max_chars: int, line_gap: int = 4) -> None:
    x, y = xy
    lines: list[str] = []
    for part in text.splitlines():
        lines.extend(wrap_text(part, max_chars))
    line_height = getattr(font, "size", 14) + line_gap
    for idx, line in enumerate(lines):
        draw.text((x, y + idx * line_height), line, font=font, fill=fill)


def arrow_head(x1: int, y1: int, x2: int, y2: int, size: int = 13) -> list[tuple[float, float]]:
    angle = math.atan2(y2 - y1, x2 - x1)
    left = angle + math.pi * 0.82
    right = angle - math.pi * 0.82
    return [
        (x2, y2),
        (x2 + size * math.cos(left), y2 + size * math.sin(left)),
        (x2 + size * math.cos(right), y2 + size * math.sin(right)),
    ]


def draw_dashed_polyline(draw, points: list[tuple[int, int]], fill: str, width: int) -> None:
    for start, end in zip(points, points[1:]):
        x1, y1 = start
        x2, y2 = end
        length = math.hypot(x2 - x1, y2 - y1)
        if length == 0:
            continue
        segments = max(6, int(length // 18))
        for idx in range(segments):
            if idx % 2:
                continue
            t1 = idx / segments
            t2 = min(1, (idx + 1) / segments)
            sx = x1 + (x2 - x1) * t1
            sy = y1 + (y2 - y1) * t1
            ex = x1 + (x2 - x1) * t2
            ey = y1 + (y2 - y1) * t2
            draw.line((sx, sy, ex, ey), fill=fill, width=width)


def render_png(diagram: Diagram, png_path: Path) -> None:
    from PIL import Image, ImageDraw

    image = Image.new("RGB", (diagram.width, diagram.height), BG)
    draw = ImageDraw.Draw(image)
    title_font = load_font(34, bold=True)
    subtitle_font = load_font(16)
    band_font = load_font(20, bold=True)
    node_title_font = load_font(18, bold=True)
    node_body_font = load_font(13)
    label_font = load_font(13)

    for x in range(0, diagram.width, 28):
        draw.line((x, 0, x, diagram.height), fill="#eadfda", width=1)
    for y in range(0, diagram.height, 28):
        draw.line((0, y, diagram.width, y), fill="#eadfda", width=1)

    draw_multiline(draw, (42, 30), diagram.title, title_font, TEXT, 42)
    draw_multiline(draw, (44, 82), diagram.subtitle, subtitle_font, BODY, 72)

    for band in diagram.bands:
        draw.rounded_rectangle(
            (band.x, band.y, band.x + band.w, band.y + band.h),
            radius=24,
            fill=PANEL,
            outline=band.color,
            width=3,
        )
        draw_multiline(draw, (band.x + 20, band.y + 18), band.title, band_font, band.color, 22)

    nodes = {node.key: node for node in diagram.nodes}
    for edge in diagram.edges:
        if edge.src not in nodes or edge.dst not in nodes:
            continue
        src = nodes[edge.src]
        dst = nodes[edge.dst]
        x1, y1, x2, y2 = node_edge_point(src, dst)
        line_width = 3
        label_x = int((x1 + x2) / 2)
        label_y = int((y1 + y2) / 2)
        if edge.dashed:
            if abs(x2 - x1) > 300:
                corridor_y = diagram.height - 138
                route = [(x1, y1), (x1, corridor_y), (x2, corridor_y), (x2, y2)]
                label_x = int((x1 + x2) / 2)
                label_y = corridor_y - 16
            else:
                route = [(x1, y1), (x2, y2)]
            draw_dashed_polyline(draw, route, edge.color, line_width)
            prev_x, prev_y = route[-2]
            draw.polygon(arrow_head(prev_x, prev_y, x2, y2), fill=edge.color)
        else:
            draw.line((x1, y1, x2, y2), fill=edge.color, width=line_width)
            draw.polygon(arrow_head(x1, y1, x2, y2), fill=edge.color)
        if edge.label:
            mx = label_x
            my = label_y
            label_w = max(86, min(220, len(edge.label) * 14))
            draw.rounded_rectangle(
                (mx - label_w // 2, my - 18, mx + label_w // 2, my + 12),
                radius=12,
                fill=BG,
                outline=edge.color,
                width=1,
            )
            bbox = draw.textbbox((0, 0), edge.label, font=label_font)
            draw.text((mx - (bbox[2] - bbox[0]) / 2, my - 13), edge.label, font=label_font, fill=BODY)

    for node in diagram.nodes:
        x0, y0, x1, y1 = node.x, node.y, node.x + node.w, node.y + node.h
        shadow = (x0 + 4, y0 + 5, x1 + 4, y1 + 5)
        draw.rounded_rectangle(shadow, radius=23, fill="#eadfda")
        if node.kind == "diamond":
            cx, cy = node_center(node)
            points = [(cx, y0), (x1, cy), (cx, y1), (x0, cy)]
            draw.polygon(points, fill=node.fill, outline=node.stroke)
            draw.line(points + [points[0]], fill=node.stroke, width=3)
        elif node.kind == "ellipse":
            draw.ellipse((x0, y0, x1, y1), fill=node.fill, outline=node.stroke, width=3)
        else:
            draw.rounded_rectangle((x0, y0, x1, y1), radius=22, fill=node.fill, outline=node.stroke, width=3)
            draw.arc((x0 + 16, y0 + 8, x1 - 14, y0 + 52), start=192, end=350, fill=node.stroke, width=2)
        title_chars = max(14, (node.w - 36) // 11)
        body_chars = max(16, (node.w - 36) // 10)
        draw_multiline(draw, (x0 + 18, y0 + 16), node.title, node_title_font, TEXT, title_chars)
        draw_multiline(draw, (x0 + 18, y0 + 48), node.subtitle, node_body_font, BODY, body_chars)

    if diagram.notes:
        notes_y = diagram.height - 92
        draw.rounded_rectangle(
            (42, notes_y, diagram.width - 42, notes_y + 54),
            radius=18,
            fill=CARD,
            outline="#eadfda",
            width=2,
        )
        draw_multiline(draw, (62, notes_y + 16), "证据边界：" + "；".join(diagram.notes), node_body_font, BODY, 120)

    image.save(png_path)


def main() -> None:
    DIAGRAM_DIR.mkdir(parents=True, exist_ok=True)
    EXPORT_DIR.mkdir(parents=True, exist_ok=True)

    for diagram in diagrams():
        svg_path = EXPORT_DIR / f"{diagram.slug}.svg"
        png_path = EXPORT_DIR / f"{diagram.slug}.png"
        excalidraw_path = DIAGRAM_DIR / f"{diagram.slug}.excalidraw"
        svg_path.write_text(strip_trailing_whitespace(render_svg(diagram)), encoding="utf-8")
        excalidraw_path.write_text(
            json.dumps(to_excalidraw(diagram), ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
        render_png(diagram, png_path)

    write_html_architecture(EXPORT_DIR / "business-architecture-technical.html")
    print(f"generated diagrams in {ROOT}")


def strip_trailing_whitespace(value: str) -> str:
    return "\n".join(line.rstrip() for line in value.splitlines()) + "\n"


if __name__ == "__main__":
    main()
