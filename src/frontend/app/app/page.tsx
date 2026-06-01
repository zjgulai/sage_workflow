import { AppShell } from "@/components/app-shell";
import { workflowPreviews } from "@/lib/workflow-data";

const commandSignals = [
  ["Price drift", "+8.4%", "Margin guardrail breached on 3 competitor ASINs"],
  ["PPC waste", "$12.7k", "Search term spend exceeds conversion threshold"],
  ["Review velocity", "1.8x", "VOC volume justifies JTBD extraction"],
  ["Stockout exposure", "21d", "Lead time risk crosses replenishment window"]
] as const;

const recentRuns = [
  ["Kitchen storage SKU", "Product Selection", "Hold", "VOC pain points incomplete"],
  ["Pet grooming launch", "GTM", "Go", "ICP and brand voice ready"],
  ["Amazon PPC cleanup", "Operations", "Action", "Negative keyword queue prepared"]
] as const;

export default function CommandCenterPage() {
  return (
    <AppShell eyebrow="Command center" title="Start from tension, route to execution.">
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
          <p className="eyebrow">Recommended workflow</p>
          <h2>Operations Optimization {">"} Listing {">"} PPC</h2>
          <p>
            Current signal mix points to execution leakage, not product-market uncertainty.
            Resolve listing quality and wasted spend before opening new GTM work.
          </p>
          <a href="/app/workflows">Open route builder</a>
        </article>

        <article className="risk-ledger-panel">
          <p className="eyebrow">Risk ledger</p>
          <h2>Three blockers before launch spend</h2>
          <ol>
            <li>VOC sample below confidence threshold for JTBD claim.</li>
            <li>Lead-time delta weakens Prime delivery promise.</li>
            <li>Competitor price drift threatens contribution margin.</li>
          </ol>
        </article>
      </section>

      <section className="workflow-strip" aria-label="Workflow templates">
        {workflowPreviews.map((workflow) => (
          <article className={`workflow-ticket accent-${workflow.accent}`} key={workflow.id}>
            <span>{workflow.domain}</span>
            <h2>{workflow.name}</h2>
            <p>{workflow.outputs.slice(0, 2).join(" / ")}</p>
          </article>
        ))}
      </section>

      <section className="recent-run-table">
        <div>
          <p className="eyebrow">Recent runs</p>
          <h2>Report actions, not vanity dashboards.</h2>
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
