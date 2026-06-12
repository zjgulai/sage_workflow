"use client";

import {
  getRoutingRules,
  getWorkflows,
  routeIntent,
  type RouteIntentResponse,
  type RouteRule,
  type WorkflowTemplate
} from "@/lib/api";
import {
  getWorkflowDisplay,
  translateNextStep,
  translatePhrase,
  translateRouteReason,
  translateSkillNode
} from "@/lib/workflow-display";
import { useDeferredValue, useEffect, useState } from "react";

type WorkflowAccent = "gold" | "cyan" | "green" | "red";
type ApiState = "loading" | "ready" | "error";

const workflowAccents: Record<string, WorkflowAccent> = {
  product_selection: "gold",
  go_to_market: "cyan",
  operations_optimization: "green",
  supply_chain_control: "red"
};

const fallbackAccents: WorkflowAccent[] = ["gold", "cyan", "green", "red"];

const scenarioPrompts = [
  {
    label: "PPC 浪费",
    intent: "Amazon PPC ACOS 上升，Listing 转化弱，需要先判断运营纠偏路径"
  },
  {
    label: "选品判断",
    intent: "准备评估一个厨房收纳新品，需要判断竞品 ASIN、VOC 和市场机会是否支持立项"
  },
  {
    label: "上新规划",
    intent: "新品已经确定，需要设计 GTM 上市节奏、ICP、品牌语调和内容资产"
  },
  {
    label: "补货风险",
    intent: "FBA 库存窗口只有 21 天，供应商交期变长，需要供应链控制和补货计划"
  }
] as const;

function getWorkflowAccent(workflowId: string, index: number): WorkflowAccent {
  return workflowAccents[workflowId] ?? fallbackAccents[index % fallbackAccents.length];
}

export function WorkflowPlanner() {
  const [intent, setIntent] = useState("Amazon PPC ACOS 上升，Listing 转化弱，需要先判断运营纠偏路径");
  const deferredIntent = useDeferredValue(intent);
  const [workflows, setWorkflows] = useState<WorkflowTemplate[]>([]);
  const [rules, setRules] = useState<RouteRule[]>([]);
  const [routeResult, setRouteResult] = useState<RouteIntentResponse | null>(null);
  const [dataState, setDataState] = useState<ApiState>("loading");
  const [routeState, setRouteState] = useState<ApiState>("loading");
  const [errorMessage, setErrorMessage] = useState<string | null>(null);

  useEffect(() => {
    let active = true;

    setDataState("loading");
    Promise.all([getWorkflows(), getRoutingRules()])
      .then(([workflowData, routingData]) => {
        if (!active) {
          return;
        }
        setWorkflows(workflowData);
        setRules(routingData.rules.slice(0, 8));
        setErrorMessage(null);
        setDataState("ready");
      })
      .catch((error: unknown) => {
        if (!active) {
          return;
        }
        setWorkflows([]);
        setRules([]);
        setErrorMessage(error instanceof Error ? error.message : "未知 API 错误");
        setDataState("error");
      });

    return () => {
      active = false;
    };
  }, []);

  useEffect(() => {
    if (!deferredIntent.trim() || workflows.length === 0) {
      return;
    }

    let active = true;

    setRouteState("loading");
    routeIntent(deferredIntent)
      .then((result) => {
        if (!active) {
          return;
        }
        setRouteResult(result);
        setRouteState("ready");
      })
      .catch((error: unknown) => {
        if (!active) {
          return;
        }
        setRouteResult(null);
        setErrorMessage(error instanceof Error ? error.message : "未知 API 错误");
        setRouteState("error");
      });

    return () => {
      active = false;
    };
  }, [deferredIntent, workflows.length]);

  const selectedWorkflowIndex = workflows.findIndex(
    (workflow) => workflow.id === routeResult?.workflow_id
  );
  const selectedWorkflow =
    routeResult?.status === "matched" && selectedWorkflowIndex >= 0
      ? workflows[selectedWorkflowIndex]
      : undefined;
  const selectedWorkflowDisplay = selectedWorkflow
    ? getWorkflowDisplay(selectedWorkflow)
    : null;
  const selectedAccent = selectedWorkflow
    ? getWorkflowAccent(selectedWorkflow.id, selectedWorkflowIndex)
    : "gold";
  const translatedRequiredInputs = selectedWorkflow?.required_inputs.map(translatePhrase) ?? [];
  const routeProgress = [
    dataState === "ready" ? "事实源已读取" : "读取事实源",
    routeState === "ready" && routeResult?.status === "matched"
      ? "路由已返回"
      : routeState === "ready"
        ? "路由需确认"
        : "等待路由",
    routeResult?.status === "matched" ? "证据账本已生成" : "等待证据账本"
  ];

  return (
    <div className="planner-grid">
      <section className="planner-console">
        <div className="scenario-prompts" aria-label="常用业务场景">
          {scenarioPrompts.map((scenario) => (
            <button
              aria-pressed={intent === scenario.intent}
              className={intent === scenario.intent ? "is-active" : ""}
              key={scenario.label}
              onClick={() => setIntent(scenario.intent)}
              type="button"
            >
              {scenario.label}
            </button>
          ))}
        </div>
        <label htmlFor="intent">业务目标 / 风险信号</label>
        <textarea
          id="intent"
          value={intent}
          onChange={(event) => setIntent(event.target.value)}
          rows={5}
          placeholder="描述业务目标、数据异常、平台、风险或需要汇报的问题。"
        />
        <div className="planner-verdict">
          <span>推荐路由</span>
          <strong>
            {selectedWorkflowDisplay?.name ??
              (routeResult?.status === "ambiguous"
                ? "需要选择主工作流"
                : routeResult?.status === "unmatched"
                  ? "未找到可靠路由"
                  : "等待 API 路由结果")}
          </strong>
          <p>
            {selectedWorkflowDisplay?.businessGoal ??
              (routeResult ? translateRouteReason(routeResult.reason) : null) ??
              errorMessage ??
              "正在读取 /api/workflows 与 /api/route-intent。"}
          </p>
          {routeResult ? <small>置信度 {Math.round(routeResult.confidence * 100)}%</small> : null}
          {routeResult ? (
            <div className="route-reason">
              <span>触发依据</span>
              <p>{translateRouteReason(routeResult.reason)}</p>
            </div>
          ) : null}
        </div>
      </section>

      <section className="route-progress" aria-label="路由执行状态">
        {routeProgress.map((item, index) => (
          <article className={index === 2 && routeResult ? "is-ready" : ""} key={item}>
            <span>{String(index + 1).padStart(2, "0")}</span>
            <strong>{item}</strong>
          </article>
        ))}
      </section>

      <section className="node-canvas" aria-label="工作流节点画布">
        {(selectedWorkflow?.nodes ?? []).map((node, index) => (
          <article className={`node-card accent-${selectedAccent}`} key={node}>
            <span>{String(index + 1).padStart(2, "0")}</span>
            <strong>{translateSkillNode(node)}</strong>
            <small>
              {routeResult?.entry_skills.includes(node)
                ? "入口 Skill"
                : index === 1
                  ? "关键依赖"
                  : "下游动作"}
            </small>
            <em>{node}</em>
          </article>
        ))}
        {routeState === "ready" && routeResult?.status !== "matched" ? (
          <article className="node-card accent-gold">
            <span>?</span>
            <strong>{routeResult?.status === "ambiguous" ? "等待主目标" : "等待业务目标"}</strong>
            <small>{routeResult ? translateRouteReason(routeResult.reason) : "需要补充描述"}</small>
          </article>
        ) : null}
        {dataState === "loading" ? (
          <article className="node-card accent-gold">
            <span>...</span>
            <strong>正在读取工作流 API</strong>
            <small>/api/workflows</small>
          </article>
        ) : null}
      </section>

      <section className="input-ledger">
        <h2>{routeResult ? "API 返回的下一步动作" : "缺失输入账本"}</h2>
        {translatedRequiredInputs.length > 0 ? (
          <p className="ledger-summary">启动前需要 {translatedRequiredInputs.length} 类输入：{translatedRequiredInputs.join("、")}</p>
        ) : null}
        <ul>
          {(routeResult?.next_steps ?? selectedWorkflow?.required_inputs ?? []).map((input) => (
            <li key={input}>{routeResult ? translateNextStep(input) : translatePhrase(input)}</li>
          ))}
        </ul>
      </section>

      <section className="rule-table">
        <h2>路由规则预览</h2>
        <div className="rule-rows">
          {rules.map((rule) => (
            <div className="rule-row" key={rule.rule_id}>
              <span>{rule.rule_id}</span>
              <strong>
                {rule.from_code} {">"} {rule.to_code}
              </strong>
              <small>{rule.condition}</small>
              <em>p{rule.priority} / {rule.threshold}</em>
            </div>
          ))}
          {dataState === "error" ? (
            <div className="rule-row">
              <span>API</span>
              <strong>路由规则不可用</strong>
              <small>{errorMessage}</small>
              <em>live</em>
            </div>
          ) : null}
        </div>
      </section>

      <section className="workflow-switcher">
        {workflows.map((workflow) => (
          <button
            className={workflow.id === selectedWorkflow?.id ? "is-active" : ""}
            key={workflow.id}
            onClick={() => setIntent(`${workflow.domain} ${workflow.business_goal}`)}
            type="button"
          >
            {getWorkflowDisplay(workflow).domain}
          </button>
        ))}
      </section>
    </div>
  );
}
