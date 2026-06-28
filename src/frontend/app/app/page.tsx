"use client";

import { AppShell } from "@/components/app-shell";
import { getHealth, getWorkflows, type HealthResponse, type WorkflowTemplate } from "@/lib/api";
import { getWorkflowDisplay } from "@/lib/workflow-display";
import { useEffect, useState } from "react";

type WorkflowAccent = "gold" | "cyan" | "green" | "red";
type ApiState = "loading" | "ready" | "error";

const workflowAccents: Record<string, WorkflowAccent> = {
  product_selection: "gold",
  go_to_market: "cyan",
  operations_optimization: "green",
  supply_chain_control: "red"
};

const fallbackAccents: WorkflowAccent[] = ["gold", "cyan", "green", "red"];

const commandSignals = [
  ["价格漂移", "+8.4%", "3 个竞品 ASIN 触发毛利护栏"],
  ["PPC 浪费", "$12.7k", "搜索词花费超过转化阈值"],
  ["评价增速", "1.8x", "VOC 样本量已满足需求提取"],
  ["断货暴露", "21 天", "交期风险穿透补货窗口"]
] as const;

const riskLedger = [
  "VOC 样本尚未完成 JTBD 证据分层，不能直接进入 Listing 承诺。",
  "供应链交期偏移会削弱 Prime / FBA 交付承诺，需要先做库存带宽判断。",
  "竞品价格漂移已经威胁贡献毛利，PPC 扩量前必须先做价格护栏。"
] as const;

const recentRuns = [
  ["厨房收纳 SKU", "选品判断链", "Hold", "VOC 痛点证据不足"],
  ["宠物护理新品", "上市增长链", "Go", "ICP 与品牌语调已完成"],
  ["Amazon PPC 清理", "运营纠偏链", "Action", "否定词队列已生成"]
] as const;

function getWorkflowAccent(workflowId: string, index: number): WorkflowAccent {
  return workflowAccents[workflowId] ?? fallbackAccents[index % fallbackAccents.length];
}

export default function CommandCenterPage() {
  const [workflows, setWorkflows] = useState<WorkflowTemplate[]>([]);
  const [health, setHealth] = useState<HealthResponse | null>(null);
  const [apiState, setApiState] = useState<ApiState>("loading");
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  useEffect(() => {
    let active = true;

    setApiState("loading");
    Promise.all([getWorkflows(), getHealth()])
      .then(([workflowData, healthData]) => {
        if (!active) {
          return;
        }
        setWorkflows(workflowData);
        setHealth(healthData);
        setErrorMessage(null);
        setApiState("ready");
      })
      .catch((error: unknown) => {
        if (!active) {
          return;
        }
        setWorkflows([]);
        setHealth(null);
        setErrorMessage(error instanceof Error ? error.message : "未知 API 错误");
        setApiState("error");
      });

    return () => {
      active = false;
    };
  }, []);

  const recommendedWorkflow =
    workflows.find((workflow) => workflow.id === "operations_optimization") ?? workflows[0];
  const recommendedDisplay = recommendedWorkflow
    ? getWorkflowDisplay(recommendedWorkflow)
    : null;
  const graphHealth = health
    ? [
        ["Skill 库", String(health.skills_count), "当前入库能力节点"],
        ["图谱编码", String(health.graph_code_entries), "工作流图谱编码"],
        ["路由规则", String(health.routing_rules_count), "可解释路由边"],
        ["校验门", `${health.skill_doctor_error_count} 错误`, "Skill Doctor 当前报告"]
      ]
    : [
        ["Skill 库", "...", "等待 /api/health"],
        ["图谱编码", "...", "等待 /api/health"],
        ["路由规则", "...", "等待 /api/health"],
        ["校验门", apiState === "error" ? "API 错误" : "...", errorMessage ?? "等待 /api/health"]
      ];

  return (
    <AppShell eyebrow="跨境增长驾驶舱" title="先看业务张力，再进入 Skill 路由。">
      <section className="command-kpi-grid">
        {commandSignals.map(([label, value, body]) => (
          <article className="command-kpi-card" key={label}>
            <span>{label}</span>
            <strong>{value}</strong>
            <p>{body}</p>
          </article>
        ))}
      </section>

      <section className="command-grid">
        <article className="recommendation-card">
          <p className="eyebrow">推荐工作流</p>
          <h2>{recommendedDisplay?.name ?? "正在读取工作流 API"}</h2>
          <p>
            {recommendedDisplay?.businessGoal ??
              errorMessage ??
              "系统正在读取 /api/workflows 后再给出推荐链路。"}
          </p>
          <a href="/app/workflows">打开工作流编排</a>
        </article>

        <article className="risk-ledger-panel">
          <p className="eyebrow">风险账本</p>
          <h2>进入投放或上新前，需要先关闭三类风险。</h2>
          <ol>
            {riskLedger.map((item) => (
              <li key={item}>{item}</li>
            ))}
          </ol>
        </article>
      </section>

      <section className="graph-health-grid" aria-label="知识图谱健康度">
        {graphHealth.map(([label, value, body]) => (
          <article className="graph-health-card" key={label}>
            <span>{label}</span>
            <strong>{value}</strong>
            <p>{body}</p>
          </article>
        ))}
      </section>

      <section className="workflow-strip" aria-label="工作流模板">
        {workflows.map((workflow, index) => {
          const display = getWorkflowDisplay(workflow);
          return (
            <article className={`workflow-ticket accent-${getWorkflowAccent(workflow.id, index)}`} key={workflow.id}>
              <span>{display.domain}</span>
              <h2>{display.name}</h2>
              <p>{display.outputs.slice(0, 2).join(" / ")}</p>
            </article>
          );
        })}
        {apiState === "loading" ? (
          <article className="workflow-ticket accent-gold">
            <span>API</span>
            <h2>正在读取工作流模板</h2>
            <p>/api/workflows</p>
          </article>
        ) : null}
        {apiState === "error" ? (
          <article className="workflow-ticket accent-red">
            <span>API</span>
            <h2>工作流 API 不可用</h2>
            <p>{errorMessage}</p>
          </article>
        ) : null}
      </section>

      <section className="recent-run-table">
        <div>
          <p className="eyebrow">最近执行</p>
          <h2>汇报行动，不汇报空洞看板。</h2>
        </div>
        {recentRuns.map(([name, workflow, verdict, reason]) => (
          <article key={name}>
            <strong>{name}</strong>
            <span>{workflow}</span>
            <em>{verdict}</em>
            <p>{reason}</p>
          </article>
        ))}
      </section>
    </AppShell>
  );
}
