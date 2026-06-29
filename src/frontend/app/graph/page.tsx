"use client";
import { useEffect, useRef, useState } from "react";
import Link from "next/link";
import * as d3 from "d3";
import { api } from "@/lib/api";
import type { GraphNode, GraphData } from "@/lib/types";
import { DOMAIN_COLORS } from "@/lib/constants";

/* ------------------------------------------------------------------ */
/*  Extend D3 simulation types for our node datum                      */
/* ------------------------------------------------------------------ */
interface SimNode extends GraphNode {
  x?: number;
  y?: number;
  vx?: number;
  vy?: number;
  fx?: number | null;
  fy?: number | null;
  radius: number;
  isHub: boolean;
}

interface SimLink extends d3.SimulationLinkDatum<SimNode> {
  source: string | SimNode;
  target: string | SimNode;
  type: string;
  rule_id?: string;
}

type DomainKey = keyof typeof DOMAIN_COLORS;

const DEFAULT_COLOR = "#94A3B8";

const ALL_DOMAINS = Object.keys(DOMAIN_COLORS) as DomainKey[];

export default function GraphPage() {
  const svgRef = useRef<SVGSVGElement>(null);
  const containerRef = useRef<HTMLDivElement>(null);

  /* ---- state ---- */
  const [graphData, setGraphData] = useState<GraphData | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [filterDomain, setFilterDomain] = useState("");
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedNode, setSelectedNode] = useState<GraphNode | null>(null);
  const [filteredNodes, setFilteredNodes] = useState(0);
  const [filteredEdges, setFilteredEdges] = useState(0);

  /* ---- derived stats ---- */
  const nodeCount = graphData?.nodes.length ?? 0;
  const edgeCount = graphData?.edges.length ?? 0;
  const routeCount = graphData?.edges.filter((e) => e.rule_id).length ?? 0;

  /* ---- fetch ---- */
  useEffect(() => {
    let cancelled = false;
    setLoading(true);
    setError(null);
    api
      .getGraph()
      .then((res) => {
        if (!cancelled) setGraphData(res.data);
      })
      .catch((e) => {
        if (!cancelled) setError(e instanceof Error ? e.message : "Failed to load graph");
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, []);

  /* ---- D3 render ---- */
  useEffect(() => {
    if (!graphData || !svgRef.current || !containerRef.current) return;

    const svgEl = svgRef.current;
    const container = containerRef.current;

    /* ----- dimensions ----- */
    const W = container.clientWidth;
    const H = container.clientHeight;

    /* ----- prepare data ----- */
    const isHub = (n: GraphNode) => n.tech_type === "Orchestrator";
    const createRadius = (n: GraphNode) => Math.min(8 + n.out_degree * 1.5, 25);

    const nodes: SimNode[] = graphData.nodes.map((n) => ({
      ...n,
      radius: n.tech_type === "Orchestrator" ? 18 : createRadius(n),
      isHub: isHub(n),
    }));

    const nodeMap = new Map<string, SimNode>();
    nodes.forEach((n) => nodeMap.set(n.id, n));

    const links: SimLink[] = graphData.edges
      .filter((e) => nodeMap.has(e.source) && nodeMap.has(e.target))
      .map((e) => ({
        source: e.source,
        target: e.target,
        type: e.type,
        rule_id: e.rule_id,
      }));

    /* ----- SVG setup ----- */
    const svg = d3.select(svgEl);
    svg.selectAll("*").remove();
    svg.attr("width", W).attr("height", H);

    const g = svg.append("g");

    /* ----- zoom ----- */
    const zoom = d3
      .zoom<SVGSVGElement, unknown>()
      .scaleExtent([0.3, 5])
      .on("zoom", (event) => {
        g.attr("transform", event.transform);
      });
    svg.call(zoom);

    /* ----- force simulation ----- */
    const simulation = d3
      .forceSimulation<SimNode>(nodes)
      .force(
        "link",
        d3
          .forceLink<SimNode, SimLink>(links)
          .id((d) => d.id)
          .distance(80)
      )
      .force("charge", d3.forceManyBody().strength(-200))
      .force("center", d3.forceCenter(W / 2, H / 2))
      .force("collision", d3.forceCollide<SimNode>().radius((d) => d.radius + 4));

    /* ----- edges ----- */
    const edgeGroup = g.append("g").attr("class", "edges");

    const linkEls = edgeGroup
      .selectAll<SVGLineElement, SimLink>("line")
      .data(links)
      .join("line")
      .attr("stroke", (d) => (d.type === "hard" ? "var(--ink, #111827)" : "var(--muted, #6B7280)"))
      .attr("stroke-width", (d) => (d.type === "hard" ? 1.5 : 1))
      .attr("stroke-dasharray", (d) => (d.type === "soft" ? "4,3" : "none"))
      .attr("stroke-opacity", 0.15)
      .attr("pointer-events", "none");

    /* ----- nodes ----- */
    const nodeGroup = g.append("g").attr("class", "nodes");

    // Custom hexagon path generator
    const hexPath = (r: number): string => {
      const points: string[] = [];
      for (let i = 0; i < 6; i++) {
        const angle = (Math.PI / 3) * i - Math.PI / 2;
        const x = r * Math.cos(angle);
        const y = r * Math.sin(angle);
        points.push(`${x},${y}`);
      }
      return `M${points.join("L")}Z`;
    };

    // Tooltip
    const tooltip = d3
      .select(container)
      .append("div")
      .attr("class", "graph-tooltip")
      .style("position", "absolute")
      .style("pointer-events", "none")
      .style("background", "var(--panel, #fff)")
      .style("border", "1px solid var(--line, #E5E7EB)")
      .style("border-radius", "6px")
      .style("padding", "8px 12px")
      .style("font-size", "12px")
      .style("font-weight", "600")
      .style("color", "var(--ink, #111827)")
      .style("box-shadow", "0 2px 8px rgba(0,0,0,0.1)")
      .style("z-index", "10")
      .style("opacity", "0")
      .style("transition", "opacity 0.12s");

    const nodeEls = nodeGroup
      .selectAll<SVGGElement, SimNode>("g.node")
      .data(nodes)
      .join("g")
      .attr("class", "node")
      .style("cursor", "pointer");

    // Hub nodes: hexagon; regular nodes: circle
    nodeEls.append("path").attr("d", (d) => (d.isHub ? hexPath(d.radius) : ""));

    nodeEls
      .append("circle")
      .attr("r", (d) => (d.isHub ? 0 : d.radius))
      .attr("fill", "none")
      .attr("stroke", "none");

    // Fill shapes
    const shapes = nodeEls.selectAll<SVGCircleElement | SVGPathElement, SimNode>("circle, path");
    shapes
      .attr("fill", (d) => DOMAIN_COLORS[d.domain as DomainKey] || DEFAULT_COLOR)
      .attr("stroke", (d) => (d.isHub ? "#D4AF37" : "none"))
      .attr("stroke-width", (d) => (d.isHub ? 2.5 : 0))
      .attr("opacity", 0.85);

    // Labels (truncated)
    nodeEls
      .append("text")
      .text((d) => (d.name.length > 10 ? d.name.slice(0, 9) + "…" : d.name))
      .attr("text-anchor", "middle")
      .attr("dy", (d) => (d.isHub ? 22 : d.radius + 14))
      .attr("fill", "var(--ink-2, #374151)")
      .attr("font-size", "9.5px")
      .attr("font-weight", "500")
      .attr("pointer-events", "none")
      .style("user-select", "none");

    /* ----- events ----- */
    const highlightConnected = (nodeId: string, highlight: boolean) => {
      const connectedIds = new Set<string>();
      links.forEach((l) => {
        const srcId = typeof l.source === "object" ? (l.source as SimNode).id : l.source;
        const tgtId = typeof l.target === "object" ? (l.target as SimNode).id : l.target;
        if (srcId === nodeId) connectedIds.add(tgtId);
        if (tgtId === nodeId) connectedIds.add(srcId);
      });

      nodeEls.each(function (d: SimNode) {
        const el = d3.select(this);
        if (!highlight || d.id === nodeId || connectedIds.has(d.id)) {
          el.style("opacity", highlight && d.id !== nodeId && !connectedIds.has(d.id) ? "0.2" : "1");
        } else {
          el.style("opacity", "0.2");
        }
      });

      linkEls.each(function (d: SimLink) {
        if (!highlight) {
          d3.select(this).attr("stroke-opacity", 0.15);
          return;
        }
        const srcId = typeof d.source === "object" ? (d.source as SimNode).id : d.source;
        const tgtId = typeof d.target === "object" ? (d.target as SimNode).id : d.target;
        const connected = srcId === nodeId || tgtId === nodeId;
        d3.select(this).attr("stroke-opacity", connected ? 0.6 : 0.15);
      });
    };

    nodeEls
      .on("mouseenter", function (event, d) {
        highlightConnected(d.id, true);
        const rect = (event.currentTarget as SVGGElement).closest('svg')?.getBoundingClientRect();
        tooltip
          .style("opacity", "1")
          .text(d.name)
          .style("left", `${event.clientX - (rect?.left || 0) + 12}px`)
          .style("top", `${event.clientY - (rect?.top || 0) - 8}px`);
      })
      .on("mousemove", function (event) {
        const rect = container.getBoundingClientRect();
        tooltip
          .style("left", `${event.clientX - rect.left + 12}px`)
          .style("top", `${event.clientY - rect.top - 8}px`);
      })
      .on("mouseleave", function () {
        highlightConnected("", false);
        tooltip.style("opacity", "0");
      })
      .on("click", function (_event, d) {
        setSelectedNode(d);
      });

    /* ----- drag ----- */
    const drag = d3
      .drag<SVGGElement, SimNode>()
      .on("start", (event, d) => {
        if (!event.active) simulation.alphaTarget(0.3).restart();
        d.fx = d.x;
        d.fy = d.y;
      })
      .on("drag", (event, d) => {
        d.fx = event.x;
        d.fy = event.y;
      })
      .on("end", (event, d) => {
        if (!event.active) simulation.alphaTarget(0);
        d.fx = null;
        d.fy = null;
      });

    nodeEls.call(drag);

    /* ----- tick ----- */
    simulation.on("tick", () => {
      linkEls
        .attr("x1", (d) => (d.source as SimNode).x ?? 0)
        .attr("y1", (d) => (d.source as SimNode).y ?? 0)
        .attr("x2", (d) => (d.target as SimNode).x ?? 0)
        .attr("y2", (d) => (d.target as SimNode).y ?? 0);

      nodeEls.attr("transform", (d) => `translate(${d.x ?? 0},${d.y ?? 0})`);
    });

    /* ----- cleanup ----- */
    return () => {
      simulation.stop();
      svg.on(".zoom", null);
      svg.on(".drag", null);
      tooltip.remove();
    };
  }, [graphData]);

  /* ---- filter / search visual updates ---- */
  useEffect(() => {
    if (!graphData || !svgRef.current) return;
    const svg = d3.select(svgRef.current);

    let visibleNodes: string[] = [];
    let visibleEdges: number = 0;

    const nodeEls = svg.selectAll<SVGGElement, SimNode>("g.node");
    const linkEls = svg.selectAll<SVGLineElement, SimLink>("line");

    if (filterDomain || searchQuery) {
      nodeEls.each(function (d) {
        const matchDomain = !filterDomain || d.domain === filterDomain;
        const matchSearch =
          !searchQuery ||
          d.name.toLowerCase().includes(searchQuery.toLowerCase());
        const visible = matchDomain && matchSearch;
        d3.select(this).style("opacity", visible ? "1" : "0.08");
        if (visible) visibleNodes.push(d.id);
      });

      // Edges: visible if both source and target are visible
      linkEls.each(function (d) {
        const srcId = typeof d.source === "object" ? (d.source as SimNode).id : d.source;
        const tgtId = typeof d.target === "object" ? (d.target as SimNode).id : d.target;
        const visible = visibleNodes.includes(srcId) && visibleNodes.includes(tgtId);
        d3.select(this).attr("stroke-opacity", visible ? "0.25" : "0.03");
        if (visible) visibleEdges++;
      });
    } else {
      // Reset
      nodeEls.style("opacity", "1");
      linkEls.attr("stroke-opacity", "0.15");
      visibleNodes = graphData.nodes.map((n) => n.id);
      visibleEdges = graphData.edges.length;
    }

    setFilteredNodes(visibleNodes.length);
    setFilteredEdges(filterDomain || searchQuery ? visibleEdges : graphData.edges.length);
  }, [filterDomain, searchQuery, graphData]);

  /* ---- resize ---- */
  useEffect(() => {
    const onResize = () => {
      if (!svgRef.current || !containerRef.current) return;
      const W = containerRef.current.clientWidth;
      const H = containerRef.current.clientHeight;
      d3.select(svgRef.current).attr("width", W).attr("height", H);
    };
    window.addEventListener("resize", onResize);
    return () => window.removeEventListener("resize", onResize);
  }, []);

  /* ---- derive display counts ---- */
  const displayNodes = filterDomain || searchQuery ? filteredNodes : nodeCount;
  const displayEdges = filterDomain || searchQuery ? filteredEdges : edgeCount;

  /* ---- render ---- */
  if (error) {
    return (
      <div>
        <div className="page-header">
          <h1>知识图谱</h1>
          <p className="lead">可视化浏览 Skill 之间的依赖网络</p>
        </div>
        <div className="empty-state">
          <h3>图谱加载失败</h3>
          <p>{error}</p>
          <button className="btn-primary" style={{ marginTop: 12 }} onClick={() => window.location.reload()}>
            重试
          </button>
        </div>
      </div>
    );
  }

  return (
    <div>
      {/* Header */}
      <div className="page-header">
        <h1>知识图谱</h1>
        <p className="lead">
          {loading
            ? "加载中..."
            : `${nodeCount} 节点 · ${edgeCount} 边 · ${routeCount} 路由规则`}
        </p>
      </div>

      {/* Filter & Search bar */}
      <div className="filter-bar" style={{ justifyContent: "space-between" }}>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
          <button
            className={`filter-pill ${filterDomain === "" ? "active" : ""}`}
            onClick={() => setFilterDomain("")}
          >
            全部
          </button>
          {ALL_DOMAINS.map((d) => (
            <button
              key={d}
              className={`filter-pill ${filterDomain === d ? "active" : ""}`}
              onClick={() => setFilterDomain(d)}
              style={
                filterDomain === d
                  ? { background: DOMAIN_COLORS[d], borderColor: DOMAIN_COLORS[d], color: "#fff" }
                  : undefined
              }
            >
              {d}
            </button>
          ))}
        </div>
        <span style={{ fontSize: 12, color: "var(--muted, #6B7280)", whiteSpace: "nowrap" }}>
          显示 {displayNodes} 节点 / {displayEdges} 边
        </span>
      </div>

      {/* Search */}
      <div className="filter-bar" style={{ marginTop: -8 }}>
        <input
          placeholder="搜索节点名称..."
          value={searchQuery}
          onChange={(e) => setSearchQuery(e.target.value)}
          style={{ minWidth: 240 }}
        />
      </div>

      {/* Graph + Detail Panel */}
      <div
        style={{
          display: "flex",
          gap: 16,
          marginTop: 16,
          minHeight: 520,
        }}
      >
        {/* Graph container */}
        <div
          ref={containerRef}
          className="graph-container"
          style={{
            flex: 1,
            position: "relative",
            overflow: "hidden",
            height: 560,
          }}
        >
          {loading ? (
            <div
              style={{
                display: "flex",
                alignItems: "center",
                justifyContent: "center",
                height: "100%",
                color: "var(--muted, #6B7280)",
              }}
            >
              加载图谱数据...
            </div>
          ) : (
            <svg ref={svgRef} width="100%" height="100%" />
          )}
        </div>

        {/* Detail panel */}
        <div
          style={{
            width: 280,
            minWidth: 280,
            background: "var(--panel, #fff)",
            border: "1px solid var(--line, #E5E7EB)",
            borderRadius: "var(--r-xl)",
            padding: 18,
            display: "flex",
            flexDirection: "column",
            gap: 12,
          }}
        >
          {selectedNode ? (
            <>
              <div
                style={{
                  width: 40,
                  height: 40,
                  borderRadius: 8,
                  background: DOMAIN_COLORS[selectedNode.domain as DomainKey] || DEFAULT_COLOR,
                  display: "flex",
                  alignItems: "center",
                  justifyContent: "center",
                  color: "#fff",
                  fontWeight: 900,
                  fontSize: 14,
                }}
              >
                {selectedNode.name.slice(0, 2).toUpperCase()}
              </div>

              <h3 style={{ fontSize: 16, fontWeight: 800, wordBreak: "break-all" }}>
                {selectedNode.name}
              </h3>
              <span className="tag" style={{ alignSelf: "flex-start" }}>
                {selectedNode.domain} · {selectedNode.tech_type}
              </span>

              <div style={{ display: "flex", flexDirection: "column", gap: 8, marginTop: 4 }}>
                <div style={{ fontSize: 13, color: "var(--ink-2, #374151)" }}>
                  <span style={{ fontWeight: 600 }}>复杂度:</span>{" "}
                  {selectedNode.complexity}
                </div>
                <div style={{ fontSize: 13, color: "var(--ink-2, #374151)" }}>
                  <span style={{ fontWeight: 600 }}>入度:</span> {selectedNode.in_degree}
                </div>
                <div style={{ fontSize: 13, color: "var(--ink-2, #374151)" }}>
                  <span style={{ fontWeight: 600 }}>出度:</span> {selectedNode.out_degree}
                </div>
              </div>

              <div style={{ marginTop: "auto", paddingTop: 12, borderTop: "1px solid var(--line, #E5E7EB)" }}>
                <Link href={`/catalog/${selectedNode.id}`} className="btn-primary" style={{ display: "block", textAlign: "center" }}>
                  在星链广场查看 →
                </Link>
              </div>
            </>
          ) : (
            <div
              style={{
                display: "flex",
                flexDirection: "column",
                alignItems: "center",
                justifyContent: "center",
                height: "100%",
                color: "var(--muted, #6B7280)",
                textAlign: "center",
                gap: 8,
              }}
            >
              <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" style={{ opacity: 0.4 }}>
                <circle cx="12" cy="12" r="10" />
                <line x1="12" y1="16" x2="12" y2="12" />
                <line x1="12" y1="8" x2="12.01" y2="8" />
              </svg>
              <p style={{ fontSize: 13 }}>点击图中的节点查看详情</p>
            </div>
          )}
        </div>
      </div>

      {/* Legend */}
      <div
        style={{
          display: "flex",
          gap: 16,
          flexWrap: "wrap",
          marginTop: 16,
          padding: "12px 16px",
          background: "var(--panel, #fff)",
          border: "1px solid var(--line, #E5E7EB)",
          borderRadius: "var(--r-xl)",
          alignItems: "center",
        }}
      >
        <span style={{ fontSize: 12, fontWeight: 700, color: "var(--ink-2, #374151)", marginRight: 4 }}>
          图例:
        </span>
        {ALL_DOMAINS.map((d) => (
          <span key={d} style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: "var(--ink-2, #374151)" }}>
            <span
              style={{
                width: 10,
                height: 10,
                borderRadius: "50%",
                background: DOMAIN_COLORS[d],
                display: "inline-block",
                flexShrink: 0,
              }}
            />
            {d}
          </span>
        ))}
        <span style={{ color: "var(--line, #E5E7EB)", margin: "0 4px" }}>|</span>
        <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: "var(--ink-2, #374151)" }}>
          <span style={{ width: 24, height: 2, background: "var(--ink, #111827)", display: "inline-block" }} />
          硬依赖
        </span>
        <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: "var(--ink-2, #374151)" }}>
          <span
            style={{
              width: 24,
              height: 0,
              borderTop: "2px dashed var(--muted, #6B7280)",
              display: "inline-block",
            }}
          />
          软依赖
        </span>
        <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: "var(--ink-2, #374151)" }}>
          <span
            style={{
              width: 12,
              height: 12,
              borderRadius: "50%",
              border: "2.5px solid #D4AF37",
              background: "transparent",
              display: "inline-block",
            }}
          />
          Hub 编排器 (六边形 + 金色边框)
        </span>
      </div>
    </div>
  );
}
