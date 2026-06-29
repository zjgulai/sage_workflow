"use client";
import { useEffect, useRef, useState, useCallback } from "react";
import Link from "next/link";
import * as d3 from "d3";
import { api } from "@/lib/api";
import type { GraphNode, GraphData } from "@/lib/types";
import { DOMAIN_COLORS } from "@/lib/constants";

/* ------------------------------------------------------------------ */
/*  Types                                                               */
/* ------------------------------------------------------------------ */
interface SimNode extends GraphNode {
  x?: number; y?: number; vx?: number; vy?: number;
  fx?: number | null; fy?: number | null;
  radius: number; isHub: boolean;
}

interface SimLink extends d3.SimulationLinkDatum<SimNode> {
  source: string | SimNode;
  target: string | SimNode;
  type: string; rule_id?: string;
}

type DomainKey = keyof typeof DOMAIN_COLORS;
const DEFAULT_COLOR = "#94A3B8";
const ALL_DOMAINS = Object.keys(DOMAIN_COLORS) as DomainKey[];

/* ------------------------------------------------------------------ */
/*  persistent layout keys                                              */
/* ------------------------------------------------------------------ */
const LAYOUT_KEY = "lute_graph_layout";
const PINNED_KEY = "lute_graph_pinned";

interface SavedLayout { positions: Record<string, { x: number; y: number }>; }

/* ------------------------------------------------------------------ */
/*  Page                                                                */
/* ------------------------------------------------------------------ */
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

  /* ---- context menu ---- */
  const [contextMenu, setContextMenu] = useState<{ x: number; y: number; node: GraphNode } | null>(null);

  /* ---- stats ---- */
  const nodeCount = graphData?.nodes.length ?? 0;
  const edgeCount = graphData?.edges.length ?? 0;
  const routeCount = graphData?.edges.filter((e) => e.rule_id).length ?? 0;

  /* ---- layout persistence helpers ---- */
  const savedLayout = useCallback((): SavedLayout | null => {
    try { const r = localStorage.getItem(LAYOUT_KEY); return r ? JSON.parse(r) : null; } catch { return null; }
  }, []);
  const saveLayout = useCallback((positions: Record<string, { x: number; y: number }>) => {
    try { localStorage.setItem(LAYOUT_KEY, JSON.stringify({ positions })); } catch {}
  }, []);
  const savedPinned = useCallback((): Set<string> => {
    try { return new Set(JSON.parse(localStorage.getItem(PINNED_KEY) || "[]")); } catch { return new Set(); }
  }, []);
  const savePinned = useCallback((ids: Set<string>) => {
    try { localStorage.setItem(PINNED_KEY, JSON.stringify([...ids])); } catch {}
  }, []);

  /* ---- context menu close ---- */
  useEffect(() => {
    const handler = () => setContextMenu(null);
    document.addEventListener("click", handler);
    return () => document.removeEventListener("click", handler);
  }, []);

  /* ---- fetch ---- */
  useEffect(() => {
    let cancelled = false;
    setLoading(true); setError(null);
    api.getGraph().then(res => { if (!cancelled) setGraphData(res.data); })
      .catch(e => { if (!cancelled) setError(e instanceof Error ? e.message : "Failed"); })
      .finally(() => { if (!cancelled) setLoading(false); });
    return () => { cancelled = true; };
  }, []);

  /* ================================================================== */
  /*  D3 render                                                          */
  /* ================================================================== */
  useEffect(() => {
    if (!graphData || !svgRef.current || !containerRef.current) return;

    const svgEl = svgRef.current;
    const container = containerRef.current;
    const W = container.clientWidth;
    const H = container.clientHeight;

    /* ----- data prep ----- */
    const isHub = (n: GraphNode) => n.tech_type === "Orchestrator";
    const createRadius = (n: GraphNode) => Math.min(8 + n.out_degree * 1.5, 25);

    const storedLayout = savedLayout();
    const pinned = savedPinned();

    const nodes: SimNode[] = graphData.nodes.map((n) => ({
      ...n, radius: n.tech_type === "Orchestrator" ? 18 : createRadius(n), isHub: isHub(n),
      fx: pinned.has(n.id) ? (storedLayout?.positions[n.id]?.x ?? null) : null,
      fy: pinned.has(n.id) ? (storedLayout?.positions[n.id]?.y ?? null) : null,
    }));

    const nodeMap = new Map<string, SimNode>();
    nodes.forEach(n => nodeMap.set(n.id, n));

    const links: SimLink[] = graphData.edges
      .filter(e => nodeMap.has(e.source) && nodeMap.has(e.target))
      .map(e => ({ source: e.source, target: e.target, type: e.type, rule_id: e.rule_id }));

    /* ----- SVG ----- */
    const svg = d3.select(svgEl);
    svg.selectAll("*").remove();
    svg.attr("width", W).attr("height", H);

    const g = svg.append("g");

    /* ----- zoom ----- */
    const zoom = d3.zoom<SVGSVGElement, unknown>()
      .scaleExtent([0.3, 5])
      .on("zoom", (event) => { g.attr("transform", event.transform); });
    svg.call(zoom);

    /* ----- force ----- */
    const simulation = d3.forceSimulation<SimNode>(nodes)
      .force("link", d3.forceLink<SimNode, SimLink>(links).id(d => d.id).distance(80))
      .force("charge", d3.forceManyBody().strength(-200))
      .force("center", d3.forceCenter(W / 2, H / 2))
      .force("collision", d3.forceCollide<SimNode>().radius(d => d.radius + 4));

    // Apply saved positions as initial positions
    if (storedLayout) {
      nodes.forEach(n => {
        const pos = storedLayout.positions[n.id];
        if (pos) { n.x = pos.x; n.y = pos.y; }
      });
    }

    /* ----- edges ----- */
    const edgeGroup = g.append("g").attr("class", "edges");
    const linkEls = edgeGroup.selectAll<SVGLineElement, SimLink>("line")
      .data(links).join("line")
      .attr("stroke", d => d.type === "hard" ? "var(--ink, #111827)" : "var(--muted, #6B7280)")
      .attr("stroke-width", d => d.type === "hard" ? 1.5 : 1)
      .attr("stroke-dasharray", d => d.type === "soft" ? "4,3" : "none")
      .attr("stroke-opacity", 0.15).attr("pointer-events", "none");

    /* ----- nodes ----- */
    const nodeGroup = g.append("g").attr("class", "nodes");
    const hexPath = (r: number): string => {
      const pts: string[] = [];
      for (let i = 0; i < 6; i++) {
        const a = (Math.PI / 3) * i - Math.PI / 2;
        pts.push(`${r * Math.cos(a)},${r * Math.sin(a)}`);
      }
      return `M${pts.join("L")}Z`;
    };

    /* tooltip */
    const tooltip = d3.select(container).append("div")
      .style("position", "absolute").style("pointer-events", "none")
      .style("background", "var(--panel, #fff)").style("border", "1px solid var(--line, #E5E7EB)")
      .style("border-radius", "6px").style("padding", "6px 12px").style("font-size", "12px")
      .style("font-weight", "600").style("color", "var(--ink, #111827)")
      .style("box-shadow", "0 2px 8px rgba(0,0,0,0.1)").style("z-index", "10")
      .style("opacity", "0").style("transition", "opacity 0.12s");

    const nodeEls = nodeGroup.selectAll<SVGGElement, SimNode>("g.node")
      .data(nodes).join("g").attr("class", "node").style("cursor", "pointer");

    nodeEls.append("path").attr("d", d => d.isHub ? hexPath(d.radius) : "");

    const shapes = nodeEls.selectAll<SVGCircleElement | SVGPathElement, SimNode>("circle, path");
    shapes.attr("fill", d => DOMAIN_COLORS[d.domain as DomainKey] || DEFAULT_COLOR)
      .attr("stroke", d => d.isHub ? "#D4AF37" : "none")
      .attr("stroke-width", d => d.isHub ? 2.5 : 0).attr("opacity", 0.85);

    nodeEls.append("text")
      .text(d => d.name.length > 10 ? d.name.slice(0, 9) + "…" : d.name)
      .attr("text-anchor", "middle").attr("dy", d => d.isHub ? 22 : d.radius + 14)
      .attr("fill", "var(--ink-2, #374151)").attr("font-size", "9.5px")
      .attr("font-weight", "500").attr("pointer-events", "none").style("user-select", "none");

    // Pin indicator
    nodeEls.append("text")
      .text("📌").attr("text-anchor", "middle")
      .attr("dy", d => d.isHub ? 36 : d.radius + 26)
      .attr("font-size", "8px").attr("opacity", d => (d.fx !== null && d.fx !== undefined) ? 1 : 0);

    /* ----- events ----- */
    const highlightConnected = (nodeId: string, hl: boolean) => {
      const connectedIds = new Set<string>();
      links.forEach(l => {
        const srcId = typeof l.source === "object" ? (l.source as SimNode).id : l.source;
        const tgtId = typeof l.target === "object" ? (l.target as SimNode).id : l.target;
        if (srcId === nodeId) connectedIds.add(tgtId);
        if (tgtId === nodeId) connectedIds.add(srcId);
      });
      nodeEls.each(function (d) {
        if (!hl) { d3.select(this).style("opacity", "1"); return; }
        d3.select(this).style("opacity", d.id === nodeId || connectedIds.has(d.id) ? "1" : "0.2");
      });
      linkEls.each(function (d) {
        if (!hl) { d3.select(this).attr("stroke-opacity", 0.15); return; }
        const srcId = typeof d.source === "object" ? (d.source as SimNode).id : d.source;
        const tgtId = typeof d.target === "object" ? (d.target as SimNode).id : d.target;
        d3.select(this).attr("stroke-opacity", srcId === nodeId || tgtId === nodeId ? 0.6 : 0.15);
      });
    };

    nodeEls
      .on("mouseenter", function (event, d) {
        highlightConnected(d.id, true);
        const rect = container.getBoundingClientRect();
        tooltip.style("opacity", "1")
          .html(`<strong>${d.name}</strong><br><span style="color:var(--muted);font-size:10px">${d.domain} · ${d.tech_type} · 入${d.in_degree}出${d.out_degree}</span>`)
          .style("left", `${event.clientX - rect.left + 12}px`)
          .style("top", `${event.clientY - rect.top - 36}px`);
      })
      .on("mousemove", function (event) {
        const rect = container.getBoundingClientRect();
        tooltip.style("left", `${event.clientX - rect.left + 12}px`)
          .style("top", `${event.clientY - rect.top - 36}px`);
      })
      .on("mouseleave", function () { highlightConnected("", false); tooltip.style("opacity", "0"); })
      .on("click", function (_event, d) { setSelectedNode(d); setContextMenu(null); })
      .on("dblclick", function (_event, d) { window.open(`/catalog/${d.id}`, "_blank"); })
      .on("contextmenu", function (event, d) {
        event.preventDefault();
        setContextMenu({ x: event.clientX, y: event.clientY, node: d });
      });

    /* ----- drag ----- */
    const drag = d3.drag<SVGGElement, SimNode>()
      .on("start", (event, d) => {
        if (!event.active) simulation.alphaTarget(0.3).restart();
        d.fx = d.x; d.fy = d.y;
      })
      .on("drag", (event, d) => { d.fx = event.x; d.fy = event.y; })
      .on("end", (_event, d) => {
        // Keep pinned — don't release fx/fy
        if (!d.fx) { d.fx = d.x; d.fy = d.y; }
      });
    nodeEls.call(drag);

    /* ----- tick ----- */
    simulation.on("tick", () => {
      linkEls
        .attr("x1", d => (d.source as SimNode).x ?? 0).attr("y1", d => (d.source as SimNode).y ?? 0)
        .attr("x2", d => (d.target as SimNode).x ?? 0).attr("y2", d => (d.target as SimNode).y ?? 0);
      nodeEls.attr("transform", d => `translate(${d.x ?? 0},${d.y ?? 0})`);
    });

    // Save layout on simulation end
    simulation.on("end", () => {
      const positions: Record<string, { x: number; y: number }> = {};
      nodes.forEach(n => { if (n.x !== undefined && n.y !== undefined) positions[n.id] = { x: n.x, y: n.y }; });
      saveLayout(positions);
    });

    /* ----- cleanup ----- */
    return () => { simulation.stop(); svg.on(".zoom", null); svg.on(".drag", null); tooltip.remove(); };
  }, [graphData]);

  /* ---- filter / search visual updates ---- */
  useEffect(() => {
    if (!graphData || !svgRef.current) return;
    const svg = d3.select(svgRef.current);
    let visibleNodes: string[] = []; let visibleEdges = 0;
    const nodeEls = svg.selectAll<SVGGElement, SimNode>("g.node");
    const linkEls = svg.selectAll<SVGLineElement, SimLink>("line");

    if (filterDomain || searchQuery) {
      nodeEls.each(function (d) {
        const matchDomain = !filterDomain || d.domain === filterDomain;
        const matchSearch = !searchQuery || d.name.toLowerCase().includes(searchQuery.toLowerCase());
        d3.select(this).style("opacity", matchDomain && matchSearch ? "1" : "0.08");
        if (matchDomain && matchSearch) visibleNodes.push(d.id);
      });
      linkEls.each(function (d) {
        const srcId = typeof d.source === "object" ? (d.source as SimNode).id : d.source;
        const tgtId = typeof d.target === "object" ? (d.target as SimNode).id : d.target;
        const vis = visibleNodes.includes(srcId) && visibleNodes.includes(tgtId);
        d3.select(this).attr("stroke-opacity", vis ? "0.25" : "0.03");
        if (vis) visibleEdges++;
      });
    } else {
      nodeEls.style("opacity", "1"); linkEls.attr("stroke-opacity", "0.15");
      visibleNodes = graphData.nodes.map(n => n.id); visibleEdges = graphData.edges.length;
    }
    setFilteredNodes(visibleNodes.length);
    setFilteredEdges(filterDomain || searchQuery ? visibleEdges : graphData.edges.length);
  }, [filterDomain, searchQuery, graphData]);

  /* ---- resize ---- */
  useEffect(() => {
    const onResize = () => {
      if (!svgRef.current || !containerRef.current) return;
      d3.select(svgRef.current).attr("width", containerRef.current.clientWidth).attr("height", containerRef.current.clientHeight);
    };
    window.addEventListener("resize", onResize);
    return () => window.removeEventListener("resize", onResize);
  }, []);

  /* ---- actions ---- */
  const handlePinNode = useCallback((nodeId: string) => {
    const el = d3.select(svgRef.current!).selectAll<SVGGElement, SimNode>("g.node")
      .filter(d => d.id === nodeId);
    el.each(function (d) {
      d.fx = d.x; d.fy = d.y;
      d3.select(this).selectAll("text").filter(function () { return d3.select(this).text() === "📌"; }).attr("opacity", 1);
    });
    const pinned = savedPinned(); pinned.add(nodeId); savePinned(pinned);
    setContextMenu(null);
  }, []);

  const handleUnpinNode = useCallback((nodeId: string) => {
    const el = d3.select(svgRef.current!).selectAll<SVGGElement, SimNode>("g.node")
      .filter(d => d.id === nodeId);
    el.each(function (d) {
      d.fx = null; d.fy = null;
      d3.select(this).selectAll("text").filter(function () { return d3.select(this).text() === "📌"; }).attr("opacity", 0);
    });
    const pinned = savedPinned(); pinned.delete(nodeId); savePinned(pinned);
    setContextMenu(null);
  }, []);

  const handleDeleteNode = useCallback((nodeId: string) => {
    if (!svgRef.current) return;
    const svg = d3.select(svgRef.current);
    svg.selectAll<SVGGElement, any>("g.node").filter(d => d.id === nodeId).remove();
    svg.selectAll<SVGLineElement, any>("line").filter((d: any) => {
      const src = typeof d.source === "object" ? d.source.id : d.source;
      const tgt = typeof d.target === "object" ? d.target.id : d.target;
      return src === nodeId || tgt === nodeId;
    }).remove();
    if (selectedNode?.id === nodeId) setSelectedNode(null);
    setContextMenu(null);
  }, [selectedNode]);

  const handleResetLayout = useCallback(() => {
    localStorage.removeItem(LAYOUT_KEY); localStorage.removeItem(PINNED_KEY);
    window.location.reload();
  }, []);

  const handleExportLayout = useCallback(() => {
    const layout = savedLayout();
    if (!layout) return;
    const blob = new Blob([JSON.stringify(layout, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a"); a.href = url; a.download = "graph_layout.json"; a.click();
    URL.revokeObjectURL(url);
  }, []);

  const pinnedNodes = savedPinned();

  /* ---- display counts ---- */
  const displayNodes = filterDomain || searchQuery ? filteredNodes : nodeCount;
  const displayEdges = filterDomain || searchQuery ? filteredEdges : edgeCount;

  /* ---- render ---- */
  if (error) {
    return (
      <div>
        <div className="page-header"><h1>知识图谱</h1><p className="lead">可视化浏览 Skill 之间的依赖网络</p></div>
        <div className="empty-state"><h3>图谱加载失败</h3><p>{error}</p>
          <button className="btn-primary" style={{ marginTop: 12 }} onClick={() => window.location.reload()}>重试</button>
        </div>
      </div>
    );
  }

  return (
    <div>
      <div className="page-header">
        <h1>知识图谱</h1>
        <p className="lead">{loading ? "加载中..." : `${nodeCount} 节点 · ${edgeCount} 边 · ${routeCount} 路由规则`}</p>
      </div>

      {/* Toolbar */}
      <div style={{ display: "flex", gap: 8, alignItems: "center", marginBottom: 8, flexWrap: "wrap" }}>
        <button onClick={handleResetLayout} className="btn-secondary" style={{ fontSize: 12, padding: "5px 12px" }}>🔄 重置布局</button>
        <button onClick={handleExportLayout} className="btn-secondary" style={{ fontSize: 12, padding: "5px 12px" }}>💾 导出布局</button>
        <span style={{ fontSize: 11, color: "var(--muted)" }}>
          提示: 拖拽节点固定位置 · 右键打开菜单 · 双击查看详情 · {pinnedNodes.size} 个已固定
        </span>
      </div>

      {/* Filters */}
      <div className="filter-bar" style={{ justifyContent: "space-between" }}>
        <div style={{ display: "flex", gap: 6, flexWrap: "wrap", alignItems: "center" }}>
          <button className={`filter-pill ${filterDomain === "" ? "active" : ""}`} onClick={() => setFilterDomain("")}>全部</button>
          {ALL_DOMAINS.map(d => (
            <button key={d} className={`filter-pill ${filterDomain === d ? "active" : ""}`}
              onClick={() => setFilterDomain(d)}
              style={filterDomain === d ? { background: DOMAIN_COLORS[d], borderColor: DOMAIN_COLORS[d], color: "#fff" } : undefined}>
              {d}
            </button>
          ))}
        </div>
        <span style={{ fontSize: 12, color: "var(--muted)", whiteSpace: "nowrap" }}>显示 {displayNodes} 节点 / {displayEdges} 边</span>
      </div>

      <div className="filter-bar" style={{ marginTop: -8 }}>
        <input placeholder="搜索节点名称..." value={searchQuery} onChange={e => setSearchQuery(e.target.value)} style={{ minWidth: 240 }} />
      </div>

      {/* Graph + Panel */}
      <div style={{ display: "flex", gap: 16, marginTop: 16, minHeight: 520 }}>
        <div ref={containerRef} className="graph-container" style={{ flex: 1, position: "relative", overflow: "hidden", height: 560 }}>
          {loading ? (
            <div style={{ display: "flex", alignItems: "center", justifyContent: "center", height: "100%", color: "var(--muted)" }}>加载图谱数据...</div>
          ) : (
            <svg ref={svgRef} width="100%" height="100%" />
          )}
        </div>

        {/* Detail panel */}
        <div style={{ width: 280, minWidth: 280, background: "var(--panel)", border: "1px solid var(--line)", borderRadius: "var(--r-xl)", padding: 18, display: "flex", flexDirection: "column", gap: 12 }}>
          {selectedNode ? (
            <>
              <div style={{ width: 40, height: 40, borderRadius: 8, background: DOMAIN_COLORS[selectedNode.domain as DomainKey] || DEFAULT_COLOR, display: "flex", alignItems: "center", justifyContent: "center", color: "#fff", fontWeight: 900, fontSize: 14 }}>
                {selectedNode.name.slice(0, 2).toUpperCase()}
              </div>
              <h3 style={{ fontSize: 16, fontWeight: 800, wordBreak: "break-all" }}>{selectedNode.name}</h3>
              <div style={{ display: "flex", gap: 4, flexWrap: "wrap" }}>
                <span className="tag">{selectedNode.domain}</span>
                <span className="tag">{selectedNode.tech_type}</span>
                {selectedNode.tech_type === "Orchestrator" && <span className="tag" style={{ background: "#FFF7E0", color: "#B68A35" }}>Hub</span>}
              </div>
              <div style={{ display: "flex", flexDirection: "column", gap: 6, fontSize: 13, color: "var(--ink-2)" }}>
                <div><span style={{ fontWeight: 600 }}>复杂度:</span> {selectedNode.complexity}</div>
                <div><span style={{ fontWeight: 600 }}>入度:</span> {selectedNode.in_degree} <span style={{ fontWeight: 600, marginLeft: 12 }}>出度:</span> {selectedNode.out_degree}</div>
              </div>
              <div style={{ marginTop: "auto", paddingTop: 12, borderTop: "1px solid var(--line)", display: "flex", flexDirection: "column", gap: 6 }}>
                <Link href={`/catalog/${selectedNode.id}`} className="btn-primary" style={{ display: "block", textAlign: "center", fontSize: 13, padding: "7px 14px" }}>
                  📋 在星链广场查看 →
                </Link>
                <Link href={`/run`} className="btn-secondary" style={{ display: "block", textAlign: "center", fontSize: 12, padding: "5px 12px" }}>
                  ⚡ 加入工作流
                </Link>
                <button onClick={() => {
                  navigator.clipboard.writeText(selectedNode.id).then(() => alert(`已复制: ${selectedNode.id}`));
                }} style={{ fontSize: 11, color: "var(--muted)", background: "none", border: "none", cursor: "pointer", textAlign: "center", padding: 4 }}>
                  📋 复制 Skill 名称
                </button>
              </div>
            </>
          ) : (
            <div style={{ display: "flex", flexDirection: "column", alignItems: "center", justifyContent: "center", height: "100%", color: "var(--muted)", textAlign: "center", gap: 8 }}>
              <svg width="40" height="40" viewBox="0 0 24 24" fill="none" stroke="currentColor" strokeWidth="1.5" strokeLinecap="round" strokeLinejoin="round" style={{ opacity: 0.4 }}>
                <circle cx="12" cy="12" r="10" /><line x1="12" y1="16" x2="12" y2="12" /><line x1="12" y1="8" x2="12.01" y2="8" />
              </svg>
              <p style={{ fontSize: 13 }}>点击节点查看详情</p>
              <p style={{ fontSize: 11, color: "var(--muted)" }}>双击打开 Skill 页面<br/>右键查看操作菜单</p>
            </div>
          )}
        </div>
      </div>

      {/* Context Menu */}
      {contextMenu && (
        <div style={{
          position: "fixed", left: contextMenu.x, top: contextMenu.y, zIndex: 200,
          background: "var(--panel)", border: "1px solid var(--line)", borderRadius: "var(--r-lg)",
          boxShadow: "var(--shadow-lg)", padding: 4, minWidth: 160,
        }}>
          <div style={{ fontSize: 13, fontWeight: 700, padding: "6px 12px", borderBottom: "1px solid var(--line)", color: "var(--ink)" }}>
            {contextMenu.node.name}
          </div>
          <a href={`/catalog/${contextMenu.node.id}`} target="_blank" rel="noopener"
            style={{ display: "block", padding: "8px 12px", fontSize: 12, color: "var(--ink-2)", cursor: "pointer", textDecoration: "none", borderRadius: 4 }}
            onMouseEnter={e => (e.currentTarget as HTMLElement).style.background = "var(--bg)"}
            onMouseLeave={e => (e.currentTarget as HTMLElement).style.background = "transparent"}>
            📋 查看 Skill 详情
          </a>
          <a href="/run" style={{ display: "block", padding: "8px 12px", fontSize: 12, color: "var(--ink-2)", cursor: "pointer", textDecoration: "none", borderRadius: 4 }}
            onMouseEnter={e => (e.currentTarget as HTMLElement).style.background = "var(--bg)"}
            onMouseLeave={e => (e.currentTarget as HTMLElement).style.background = "transparent"}>
            ⚡ 加入工作流
          </a>
          <button onClick={() => {
            navigator.clipboard.writeText(contextMenu.node.id);
            setContextMenu(null);
          }} style={{ display: "block", width: "100%", textAlign: "left", padding: "8px 12px", fontSize: 12, color: "var(--ink-2)", cursor: "pointer", background: "none", border: "none", borderRadius: 4 }}
            onMouseEnter={e => (e.currentTarget as HTMLElement).style.background = "var(--bg)"}
            onMouseLeave={e => (e.currentTarget as HTMLElement).style.background = "transparent"}>
            📋 复制 Skill 名称
          </button>
          {pinnedNodes.has(contextMenu.node.id) ? (
            <button onClick={() => handleUnpinNode(contextMenu.node.id)}
              style={{ display: "block", width: "100%", textAlign: "left", padding: "8px 12px", fontSize: 12, color: "#DC2626", cursor: "pointer", background: "none", border: "none", borderRadius: 4 }}
              onMouseEnter={e => (e.currentTarget as HTMLElement).style.background = "var(--bg)"}
              onMouseLeave={e => (e.currentTarget as HTMLElement).style.background = "transparent"}>
              📌 取消固定
            </button>
          ) : (
            <button onClick={() => handlePinNode(contextMenu.node.id)}
              style={{ display: "block", width: "100%", textAlign: "left", padding: "8px 12px", fontSize: 12, color: "var(--accent)", cursor: "pointer", background: "none", border: "none", borderRadius: 4 }}
              onMouseEnter={e => (e.currentTarget as HTMLElement).style.background = "var(--bg)"}
              onMouseLeave={e => (e.currentTarget as HTMLElement).style.background = "transparent"}>
              📌 固定位置
            </button>
          )}
          <button onClick={() => handleDeleteNode(contextMenu.node.id)}
            style={{ display: "block", width: "100%", textAlign: "left", padding: "8px 12px", fontSize: 12, color: "#DC2626", cursor: "pointer", background: "none", border: "none", borderRadius: 4, borderTop: "1px solid var(--line)" }}
            onMouseEnter={e => (e.currentTarget as HTMLElement).style.background = "var(--bg)"}
            onMouseLeave={e => (e.currentTarget as HTMLElement).style.background = "transparent"}>
            🗑️ 从图谱中移除
          </button>
        </div>
      )}

      {/* Legend */}
      <div style={{ display: "flex", gap: 16, flexWrap: "wrap", marginTop: 16, padding: "12px 16px", background: "var(--panel)", border: "1px solid var(--line)", borderRadius: "var(--r-xl)", alignItems: "center" }}>
        <span style={{ fontSize: 12, fontWeight: 700, color: "var(--ink-2)", marginRight: 4 }}>图例:</span>
        {ALL_DOMAINS.map(d => (
          <span key={d} style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: "var(--ink-2)" }}>
            <span style={{ width: 10, height: 10, borderRadius: "50%", background: DOMAIN_COLORS[d], display: "inline-block", flexShrink: 0 }} />{d}
          </span>
        ))}
        <span style={{ color: "var(--line)", margin: "0 4px" }}>|</span>
        <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: "var(--ink-2)" }}>
          <span style={{ width: 24, height: 2, background: "var(--ink)", display: "inline-block" }} />硬依赖
        </span>
        <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: "var(--ink-2)" }}>
          <span style={{ width: 24, height: 0, borderTop: "2px dashed var(--muted)", display: "inline-block" }} />软依赖
        </span>
        <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: "var(--ink-2)" }}>
          <span style={{ width: 12, height: 12, borderRadius: "50%", border: "2.5px solid #D4AF37", background: "transparent", display: "inline-block" }} />Hub (金色边框)
        </span>
        <span style={{ display: "flex", alignItems: "center", gap: 4, fontSize: 12, color: "var(--ink-2)" }}>
          📌 已固定节点
        </span>
      </div>
    </div>
  );
}
