"use client";
import { useEffect, useRef, useState, useCallback } from "react";
import Link from "next/link";
import { useLocale } from "next-intl";
import * as d3 from "d3";
import { ArrowRight, ClipboardList, Copy, Download, Network, Pin, PinOff, RotateCcw, Trash2, Zap } from "lucide-react";
import { api } from "@/lib/api";
import type { GraphNode, GraphData } from "@/lib/types";
import { DOMAIN_COLORS, COMPLEXITY_LABELS } from "@/lib/constants";
import { withLocale } from "@/lib/locale-path";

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
const DEFAULT_COLOR = "#4B6358";
const ALL_DOMAINS = Object.keys(DOMAIN_COLORS) as DomainKey[];

const LAYOUT_KEY = "lute_graph_layout";
const PINNED_KEY = "lute_graph_pinned";

interface SavedLayout {
  positions: Record<string, { x: number; y: number }>;
}

export default function GraphPage() {
  const locale = useLocale();
  const svgRef = useRef<SVGSVGElement>(null);
  const containerRef = useRef<HTMLDivElement>(null);

  const [graphData, setGraphData] = useState<GraphData | null>(null);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [filterDomain, setFilterDomain] = useState("");
  const [searchQuery, setSearchQuery] = useState("");
  const [selectedNode, setSelectedNode] = useState<GraphNode | null>(null);
  const [filteredNodes, setFilteredNodes] = useState(0);
  const [filteredEdges, setFilteredEdges] = useState(0);
  const [copiedId, setCopiedId] = useState<string | null>(null);

  const [contextMenu, setContextMenu] = useState<{ x: number; y: number; node: GraphNode } | null>(null);

  const nodeCount = graphData?.nodes.length ?? 0;
  const edgeCount = graphData?.edges.length ?? 0;
  const routeCount = graphData?.edges.filter((e) => e.rule_id).length ?? 0;

  const savedLayout = useCallback((): SavedLayout | null => {
    try {
      const r = localStorage.getItem(LAYOUT_KEY);
      return r ? JSON.parse(r) : null;
    } catch {
      return null;
    }
  }, []);
  const saveLayout = useCallback((positions: Record<string, { x: number; y: number }>) => {
    try {
      localStorage.setItem(LAYOUT_KEY, JSON.stringify({ positions }));
    } catch {}
  }, []);
  const savedPinned = useCallback((): Set<string> => {
    try {
      return new Set(JSON.parse(localStorage.getItem(PINNED_KEY) || "[]"));
    } catch {
      return new Set();
    }
  }, []);
  const savePinned = useCallback((ids: Set<string>) => {
    try {
      localStorage.setItem(PINNED_KEY, JSON.stringify([...ids]));
    } catch {}
  }, []);

  useEffect(() => {
    const handler = () => setContextMenu(null);
    document.addEventListener("click", handler);
    return () => document.removeEventListener("click", handler);
  }, []);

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
        if (!cancelled) setError(e instanceof Error ? e.message : "Failed");
      })
      .finally(() => {
        if (!cancelled) setLoading(false);
      });
    return () => {
      cancelled = true;
    };
  }, []);

  useEffect(() => {
    if (!graphData || !svgRef.current || !containerRef.current) return;

    const svgEl = svgRef.current;
    const container = containerRef.current;
    const W = container.clientWidth;
    const H = container.clientHeight;

    const isHub = (n: GraphNode) => n.tech_type === "Orchestrator";
    const createRadius = (n: GraphNode) => Math.min(8 + n.out_degree * 1.5, 24);

    const storedLayout = savedLayout();
    const pinned = savedPinned();

    const nodes: SimNode[] = graphData.nodes.map((n) => ({
      ...n,
      radius: n.tech_type === "Orchestrator" ? 18 : createRadius(n),
      isHub: isHub(n),
      fx: pinned.has(n.id) ? (storedLayout?.positions[n.id]?.x ?? null) : null,
      fy: pinned.has(n.id) ? (storedLayout?.positions[n.id]?.y ?? null) : null,
    }));

    const nodeMap = new Map<string, SimNode>();
    nodes.forEach((n) => nodeMap.set(n.id, n));

    const links: SimLink[] = graphData.edges
      .filter((e) => nodeMap.has(e.source) && nodeMap.has(e.target))
      .map((e) => ({ source: e.source, target: e.target, type: e.type, rule_id: e.rule_id }));

    const svg = d3.select(svgEl);
    svg.selectAll("*").remove();
    svg.attr("width", W).attr("height", H);

    const g = svg.append("g");

    const zoom = d3
      .zoom<SVGSVGElement, unknown>()
      .scaleExtent([0.3, 5])
      .on("zoom", (event) => {
        g.attr("transform", event.transform);
      });
    svg.call(zoom);

    const simulation = d3
      .forceSimulation<SimNode>(nodes)
      .force("link", d3.forceLink<SimNode, SimLink>(links).id((d) => d.id).distance(80))
      .force("charge", d3.forceManyBody().strength(-200))
      .force("center", d3.forceCenter(W / 2, H / 2))
      .force("collision", d3.forceCollide<SimNode>().radius((d) => d.radius + 4));

    if (storedLayout) {
      nodes.forEach((n) => {
        const pos = storedLayout.positions[n.id];
        if (pos) {
          n.x = pos.x;
          n.y = pos.y;
        }
      });
    }

    const edgeGroup = g.append("g").attr("class", "edges");
    const linkEls = edgeGroup
      .selectAll<SVGLineElement, SimLink>("line")
      .data(links)
      .join("line")
      .attr("stroke", (d) => (d.type === "hard" ? "#0B1914" : "#526B60"))
      .attr("stroke-width", (d) => (d.type === "hard" ? 1.5 : 1))
      .attr("stroke-dasharray", (d) => (d.type === "soft" ? "4,3" : "none"))
      .attr("stroke-opacity", 0.18)
      .attr("pointer-events", "none");

    const nodeGroup = g.append("g").attr("class", "nodes");
    const hexPath = (r: number): string => {
      const pts: string[] = [];
      for (let i = 0; i < 6; i++) {
        const a = (Math.PI / 3) * i - Math.PI / 2;
        pts.push(`${r * Math.cos(a)},${r * Math.sin(a)}`);
      }
      return `M${pts.join("L")}Z`;
    };

    const tooltip = d3
      .select(container)
      .append("div")
      .attr("class", "graph-tooltip")
      .style("opacity", "0");

    const nodeEls = nodeGroup
      .selectAll<SVGGElement, SimNode>("g.node")
      .data(nodes)
      .join("g")
      .attr("class", "node")
      .style("cursor", "pointer");

    nodeEls.each(function (d) {
      const el = d3.select(this);
      if (d.isHub) {
        el.append("path").attr("d", hexPath(d.radius));
      } else {
        el.append("circle").attr("r", d.radius);
      }
    });

    const shapes = nodeEls.selectAll<SVGCircleElement | SVGPathElement, SimNode>("circle, path");
    shapes
      .attr("fill", (d) => DOMAIN_COLORS[d.domain as DomainKey] || DEFAULT_COLOR)
      .attr("stroke", (d) => (d.isHub ? "#10B981" : "#FFFFFF"))
      .attr("stroke-width", (d) => (d.isHub ? 2.5 : 1.2))
      .attr("opacity", 0.92);

    nodeEls
      .append("text")
      .text((d) => (d.name.length > 12 ? d.name.slice(0, 11) + "…" : d.name))
      .attr("text-anchor", "middle")
      .attr("dy", (d) => (d.isHub ? 24 : d.radius + 13))
      .attr("fill", "#263B32")
      .attr("font-size", "9.5px")
      .attr("font-family", "var(--font-mono)")
      .attr("font-weight", "500")
      .attr("pointer-events", "none")
      .style("user-select", "none");

    nodeEls
      .append("text")
      .text("PIN")
      .attr("text-anchor", "middle")
      .attr("dy", (d) => (d.isHub ? 36 : d.radius + 24))
      .attr("font-size", "7.5px")
      .attr("font-family", "var(--font-mono)")
      .attr("font-weight", "700")
      .attr("fill", "#0D6E4F")
      .attr("opacity", (d) => (d.fx !== null && d.fx !== undefined ? 1 : 0));

    const highlightConnected = (nodeId: string, hl: boolean) => {
      const connectedIds = new Set<string>();
      links.forEach((l) => {
        const srcId = typeof l.source === "object" ? (l.source as SimNode).id : l.source;
        const tgtId = typeof l.target === "object" ? (l.target as SimNode).id : l.target;
        if (srcId === nodeId) connectedIds.add(tgtId);
        if (tgtId === nodeId) connectedIds.add(srcId);
      });
      nodeEls.each(function (d) {
        if (!hl) {
          d3.select(this).style("opacity", "1");
          return;
        }
        d3.select(this).style("opacity", d.id === nodeId || connectedIds.has(d.id) ? "1" : "0.18");
      });
      linkEls.each(function (d) {
        if (!hl) {
          d3.select(this).attr("stroke-opacity", 0.18);
          return;
        }
        const srcId = typeof d.source === "object" ? (d.source as SimNode).id : d.source;
        const tgtId = typeof d.target === "object" ? (d.target as SimNode).id : d.target;
        d3.select(this).attr("stroke-opacity", srcId === nodeId || tgtId === nodeId ? 0.72 : 0.08);
      });
    };

    nodeEls
      .on("mouseenter", function (event, d) {
        highlightConnected(d.id, true);
        const rect = container.getBoundingClientRect();
        tooltip
          .style("opacity", "1")
          .html(
            `<strong>${d.name}</strong><br/><span>${d.domain} · ${d.tech_type} · 入${d.in_degree} / 出${d.out_degree}</span>`
          )
          .style("left", `${event.clientX - rect.left + 12}px`)
          .style("top", `${event.clientY - rect.top - 36}px`);
      })
      .on("mousemove", function (event) {
        const rect = container.getBoundingClientRect();
        tooltip
          .style("left", `${event.clientX - rect.left + 12}px`)
          .style("top", `${event.clientY - rect.top - 36}px`);
      })
      .on("mouseleave", function () {
        highlightConnected("", false);
        tooltip.style("opacity", "0");
      })
      .on("click", function (_event, d) {
        setSelectedNode(d);
        setContextMenu(null);
      })
      .on("dblclick", function (_event, d) {
        window.open(withLocale(locale, `/catalog/${d.id}`), "_blank");
      })
      .on("contextmenu", function (event, d) {
        event.preventDefault();
        setContextMenu({ x: event.clientX, y: event.clientY, node: d });
      });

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
      .on("end", (_event, d) => {
        if (!d.fx) {
          d.fx = d.x;
          d.fy = d.y;
        }
      });
    nodeEls.call(drag);

    simulation.on("tick", () => {
      linkEls
        .attr("x1", (d) => (d.source as SimNode).x ?? 0)
        .attr("y1", (d) => (d.source as SimNode).y ?? 0)
        .attr("x2", (d) => (d.target as SimNode).x ?? 0)
        .attr("y2", (d) => (d.target as SimNode).y ?? 0);
      nodeEls.attr("transform", (d) => `translate(${d.x ?? 0},${d.y ?? 0})`);
    });

    simulation.on("end", () => {
      const positions: Record<string, { x: number; y: number }> = {};
      nodes.forEach((n) => {
        if (n.x !== undefined && n.y !== undefined) positions[n.id] = { x: n.x, y: n.y };
      });
      saveLayout(positions);
    });

    return () => {
      simulation.stop();
      svg.on(".zoom", null);
      svg.on(".drag", null);
      tooltip.remove();
    };
  }, [graphData, locale, saveLayout, savedLayout, savedPinned]);

  useEffect(() => {
    if (!graphData || !svgRef.current) return;
    const svg = d3.select(svgRef.current);
    let visibleNodes: string[] = [];
    let visibleEdges = 0;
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
        d3.select(this).attr("stroke-opacity", vis ? "0.32" : "0.03");
        if (vis) visibleEdges++;
      });
    } else {
      nodeEls.style("opacity", "1");
      linkEls.attr("stroke-opacity", "0.18");
      visibleNodes = graphData.nodes.map((n) => n.id);
      visibleEdges = graphData.edges.length;
    }
    setFilteredNodes(visibleNodes.length);
    setFilteredEdges(filterDomain || searchQuery ? visibleEdges : graphData.edges.length);
  }, [filterDomain, searchQuery, graphData]);

  useEffect(() => {
    const onResize = () => {
      if (!svgRef.current || !containerRef.current) return;
      d3.select(svgRef.current)
        .attr("width", containerRef.current.clientWidth)
        .attr("height", containerRef.current.clientHeight);
    };
    window.addEventListener("resize", onResize);
    return () => window.removeEventListener("resize", onResize);
  }, []);

  const handlePinNode = useCallback(
    (nodeId: string) => {
      const el = d3
        .select(svgRef.current!)
        .selectAll<SVGGElement, SimNode>("g.node")
        .filter((d) => d.id === nodeId);
      el.each(function (d) {
        d.fx = d.x;
        d.fy = d.y;
        d3.select(this)
          .selectAll("text")
          .filter(function () {
            return d3.select(this).text() === "PIN";
          })
          .attr("opacity", 1);
      });
      const pinned = savedPinned();
      pinned.add(nodeId);
      savePinned(pinned);
      setContextMenu(null);
    },
    [savePinned, savedPinned]
  );

  const handleUnpinNode = useCallback(
    (nodeId: string) => {
      const el = d3
        .select(svgRef.current!)
        .selectAll<SVGGElement, SimNode>("g.node")
        .filter((d) => d.id === nodeId);
      el.each(function (d) {
        d.fx = null;
        d.fy = null;
        d3.select(this)
          .selectAll("text")
          .filter(function () {
            return d3.select(this).text() === "PIN";
          })
          .attr("opacity", 0);
      });
      const pinned = savedPinned();
      pinned.delete(nodeId);
      savePinned(pinned);
      setContextMenu(null);
    },
    [savePinned, savedPinned]
  );

  const handleDeleteNode = useCallback(
    (nodeId: string) => {
      if (!svgRef.current) return;
      const svg = d3.select(svgRef.current);
      svg
        .selectAll<SVGGElement, any>("g.node")
        .filter((d) => d.id === nodeId)
        .remove();
      svg
        .selectAll<SVGLineElement, any>("line")
        .filter((d: any) => {
          const src = typeof d.source === "object" ? d.source.id : d.source;
          const tgt = typeof d.target === "object" ? d.target.id : d.target;
          return src === nodeId || tgt === nodeId;
        })
        .remove();
      if (selectedNode?.id === nodeId) setSelectedNode(null);
      setContextMenu(null);
    },
    [selectedNode]
  );

  const handleResetLayout = useCallback(() => {
    localStorage.removeItem(LAYOUT_KEY);
    localStorage.removeItem(PINNED_KEY);
    window.location.reload();
  }, []);

  const handleExportLayout = useCallback(() => {
    const layout = savedLayout();
    if (!layout) return;
    const blob = new Blob([JSON.stringify(layout, null, 2)], { type: "application/json" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = "graph_layout.json";
    a.click();
    URL.revokeObjectURL(url);
  }, [savedLayout]);

  const pinnedNodes = savedPinned();
  const displayNodes = filterDomain || searchQuery ? filteredNodes : nodeCount;
  const displayEdges = filterDomain || searchQuery ? filteredEdges : edgeCount;

  if (error) {
    return (
      <div>
        <div className="page-header">
          <h1>知识图谱</h1>
          <p className="lead">探查 Skill、Hub 与路由规则之间的真实依赖网络</p>
        </div>
        <div className="empty-state">
          <h2>图谱加载失败</h2>
          <p>{error}</p>
          <div className="error-state-actions">
            <button type="button" className="btn-primary" onClick={() => window.location.reload()}>
              重试
            </button>
          </div>
        </div>
      </div>
    );
  }

  return (
    <div>
      <div className="page-header graph-header-row">
        <div>
          <h1>知识图谱</h1>
          <p className="lead tabular-nums">
            {loading
              ? "正在加载图谱拓扑..."
              : `${nodeCount} 个受控节点 · ${edgeCount} 条归一化边 · ${routeCount} 条路由规则`}
          </p>
        </div>
        <div className="graph-toolbar-actions">
          <span className="graph-hint tabular-nums">已固定 {pinnedNodes.size} 个节点</span>
          <button type="button" onClick={handleResetLayout} className="btn-secondary btn-sm">
            <RotateCcw size={13} />重置布局
          </button>
          <button type="button" onClick={handleExportLayout} className="btn-secondary btn-sm">
            <Download size={13} />导出坐标
          </button>
        </div>
      </div>

      <div className="graph-control-bar">
        <input
          placeholder="搜索节点标识符..."
          value={searchQuery}
          onChange={(e) => setSearchQuery(e.target.value)}
          className="graph-search-input"
        />
        <div className="graph-domain-pills">
          <button
            type="button"
            className={`filter-pill ${filterDomain === "" ? "active" : ""}`}
            onClick={() => setFilterDomain("")}
          >
            全部域
          </button>
          {ALL_DOMAINS.map((d) => (
            <button
              key={d}
              type="button"
              className={`filter-pill ${filterDomain === d ? "active" : ""}`}
              onClick={() => setFilterDomain(d)}
            >
              <span className="domain-dot" style={{ background: DOMAIN_COLORS[d] }} />
              {d}
            </button>
          ))}
        </div>
        <span className="graph-count-summary tabular-nums">
          {displayNodes} 节点 / {displayEdges} 边
        </span>
      </div>

      <div className="graph-workspace">
        <div ref={containerRef} className="graph-container">
          {loading ? (
            <div className="graph-loading">正在渲染力导向拓扑...</div>
          ) : (
            <svg ref={svgRef} width="100%" height="100%" />
          )}
        </div>

        <aside className="graph-inspector">
          {selectedNode ? (
            <>
              <div className="inspector-head">
                <span className="skill-domain-indicator">
                  <span
                    className="domain-dot"
                    style={{ background: DOMAIN_COLORS[selectedNode.domain as DomainKey] || DEFAULT_COLOR }}
                  />
                  {selectedNode.domain}
                </span>
                {selectedNode.tech_type === "Orchestrator" && <span className="tag">Hub 编排器</span>}
              </div>
              <h2 className="mono-id">{selectedNode.name}</h2>
              <div className="inspector-specs">
                <div className="inspector-spec-row">
                  <span>技术类型</span>
                  <strong>{selectedNode.tech_type}</strong>
                </div>
                <div className="inspector-spec-row">
                  <span>复杂度等级</span>
                  <strong>{COMPLEXITY_LABELS[selectedNode.complexity] || selectedNode.complexity}</strong>
                </div>
                <div className="inspector-spec-row">
                  <span>入度 (In-Degree)</span>
                  <strong className="tabular-nums">{selectedNode.in_degree}</strong>
                </div>
                <div className="inspector-spec-row">
                  <span>出度 (Out-Degree)</span>
                  <strong className="tabular-nums">{selectedNode.out_degree}</strong>
                </div>
              </div>
              <div className="inspector-actions">
                <Link href={withLocale(locale, `/catalog/${selectedNode.id}`)} className="btn-primary">
                  <ClipboardList size={14} />查看 Skill 契约 <ArrowRight size={13} />
                </Link>
                <Link href={withLocale(locale, "/run")} className="btn-secondary">
                  <Zap size={14} />带入执行工作台
                </Link>
                <button
                  type="button"
                  className="inspector-copy-btn"
                  onClick={() => {
                    navigator.clipboard.writeText(selectedNode.id);
                    setCopiedId(selectedNode.id);
                    setTimeout(() => setCopiedId(null), 1800);
                  }}
                >
                  <Copy size={12} />
                  {copiedId === selectedNode.id ? "已复制标识符" : "复制 Skill 标识符"}
                </button>
              </div>
            </>
          ) : (
            <div className="inspector-empty">
              <Network size={24} strokeWidth={1.6} />
              <strong>选择图谱节点</strong>
              <p>单击节点查看度数与契约属性，双击打开详情页，右键唤起节点固定菜单。</p>
            </div>
          )}
        </aside>
      </div>

      {contextMenu && (
        <div
          className="graph-context-menu"
          style={{ left: contextMenu.x, top: contextMenu.y }}
        >
          <div className="graph-context-title mono-id">{contextMenu.node.name}</div>
          <Link
            href={withLocale(locale, `/catalog/${contextMenu.node.id}`)}
            className="graph-context-item"
          >
            <ClipboardList size={13} />查看 Skill 详情
          </Link>
          <Link href={withLocale(locale, "/run")} className="graph-context-item">
            <Zap size={13} />加入工作流
          </Link>
          <button
            type="button"
            className="graph-context-item"
            onClick={() => {
              navigator.clipboard.writeText(contextMenu.node.id);
              setContextMenu(null);
            }}
          >
            <Copy size={13} />复制标识符
          </button>
          {pinnedNodes.has(contextMenu.node.id) ? (
            <button
              type="button"
              className="graph-context-item"
              onClick={() => handleUnpinNode(contextMenu.node.id)}
            >
              <PinOff size={13} />取消固定坐标
            </button>
          ) : (
            <button
              type="button"
              className="graph-context-item"
              onClick={() => handlePinNode(contextMenu.node.id)}
            >
              <Pin size={13} />固定节点坐标
            </button>
          )}
          <button
            type="button"
            className="graph-context-item danger"
            onClick={() => handleDeleteNode(contextMenu.node.id)}
          >
            <Trash2 size={13} />从视图中隐藏
          </button>
        </div>
      )}

      <div className="graph-legend-bar">
        <span className="legend-title">拓扑图例</span>
        {ALL_DOMAINS.map((d) => (
          <span key={d} className="legend-item">
            <span className="domain-dot" style={{ background: DOMAIN_COLORS[d] }} />
            {d}
          </span>
        ))}
        <span className="spec-divider" />
        <span className="legend-item">
          <span className="legend-line solid" />硬依赖
        </span>
        <span className="legend-item">
          <span className="legend-line dashed" />软依赖
        </span>
        <span className="legend-item">
          <span className="legend-hub-ring" />Hub 编排器
        </span>
      </div>
    </div>
  );
}
