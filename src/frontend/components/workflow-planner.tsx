"use client";

import { routeIntentPreview, routeRulePreviews, workflowPreviews } from "@/lib/workflow-data";
import { useState } from "react";

export function WorkflowPlanner() {
  const [intent, setIntent] = useState("PPC ACOS drift with weak listing conversion");
  const selectedWorkflow = routeIntentPreview(intent);

  return (
    <div className="planner-grid">
      <section className="planner-console">
        <label htmlFor="intent">Goal input</label>
        <textarea
          id="intent"
          value={intent}
          onChange={(event) => setIntent(event.target.value)}
          rows={5}
          placeholder="Describe the business goal, data signals, marketplace, or risk."
        />
        <div className="planner-verdict">
          <span>Recommended route</span>
          <strong>{selectedWorkflow.name}</strong>
          <p>{selectedWorkflow.businessGoal}</p>
        </div>
      </section>

      <section className="node-canvas" aria-label="Workflow node canvas">
        {selectedWorkflow.nodes.map((node, index) => (
          <article className={`node-card accent-${selectedWorkflow.accent}`} key={node}>
            <span>{String(index + 1).padStart(2, "0")}</span>
            <strong>{node}</strong>
            <small>{index === 0 ? "entry skill" : index === 1 ? "hard dependency" : "downstream action"}</small>
          </article>
        ))}
      </section>

      <section className="input-ledger">
        <h2>Missing input ledger</h2>
        <ul>
          {selectedWorkflow.requiredInputs.map((input) => (
            <li key={input}>{input}</li>
          ))}
        </ul>
      </section>

      <section className="rule-table">
        <h2>Route rules preview</h2>
        <div className="rule-rows">
          {routeRulePreviews.map((rule) => (
            <div className="rule-row" key={rule.ruleId}>
              <span>{rule.ruleId}</span>
              <strong>
                {rule.from} {">"} {rule.to}
              </strong>
              <small>{rule.condition}</small>
              <em>p{rule.priority} / {rule.threshold}</em>
            </div>
          ))}
        </div>
      </section>

      <section className="workflow-switcher">
        {workflowPreviews.map((workflow) => (
          <button
            className={workflow.id === selectedWorkflow.id ? "is-active" : ""}
            key={workflow.id}
            onClick={() => setIntent(workflow.keywords.slice(0, 4).join(" "))}
            type="button"
          >
            {workflow.domain}
          </button>
        ))}
      </section>
    </div>
  );
}
