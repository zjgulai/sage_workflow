const workflowLanes = [
  {
    id: "product",
    title: "Product Selection",
    metric: "Go / No-Go in 60s",
    body: "Convert Sorftime, ASIN, review, and category signals into a ranked opportunity matrix.",
    accent: "gold"
  },
  {
    id: "gtm",
    title: "Launch Growth",
    metric: "ICP -> content -> outreach",
    body: "Move from product thesis to positioning, brand voice, channel assets, and outreach queues.",
    accent: "cyan"
  },
  {
    id: "ops",
    title: "Marketplace Ops",
    metric: "ACOS, price, VOC",
    body: "Tie listing quality, PPC waste, competitor moves, and customer pain points to action.",
    accent: "green"
  },
  {
    id: "supply",
    title: "Supply Control",
    metric: "stockout risk ledger",
    body: "Use historical sales, lead time, supplier posture, and logistics signals to prevent margin loss.",
    accent: "red"
  }
] as const;

const capabilities = [
  ["Market Intelligence", "Trend timing, competitor movement, category viability"],
  ["Product Planning", "JTBD validation, product spec, opportunity scoring"],
  ["Sales Operations", "Listing quality, PPC waste, pricing, review mining"],
  ["Brand Marketing", "Voice system, content suite, viral creative patterns"],
  ["Supply Chain", "Inventory forecast, supplier risk, logistics exception"],
  ["Knowledge Engine", "Skill graph, route rules, evidence normalization"]
] as const;

const signals = [
  { label: "Price Drift", value: "+8.4%", state: "watch" },
  { label: "ACOS Waste", value: "$12.7k", state: "risk" },
  { label: "Review Velocity", value: "1.8x", state: "go" },
  { label: "Lead-Time Delta", value: "+11d", state: "risk" }
] as const;

const manifestSkills = [
  {
    name: "da-amazon-sorftime-research",
    domain: "Data Analysis",
    output: "Category demand and ranking signal digest"
  },
  {
    name: "cross-border-product-selection",
    domain: "Product Planning",
    output: "SKU opportunity scorecard and validation queue"
  },
  {
    name: "gtm-gtm-strategy-planner",
    domain: "GTM",
    output: "Launch route, ICP assumptions, and channel bets"
  }
] as const;

export default function Home() {
  return (
    <main className="shell">
      <section className="hero-section">
        <nav className="nav-bar" aria-label="Primary navigation">
          <a className="brand-mark" href="#top" aria-label="Cross-Border Growth OS">
            <span className="brand-sigil">CB</span>
            <span>
              <strong>Growth OS</strong>
              <small>cross-border command layer</small>
            </span>
          </a>
          <div className="nav-links">
            <a href="#workflows">Workflows</a>
            <a href="#command">Command Center</a>
            <a href="#skills">Skill Catalog</a>
          </div>
        </nav>

        <div className="hero-grid" id="top">
          <div className="hero-copy">
            <p className="eyebrow">Global trade intelligence, routed to execution</p>
            <h1>Turn scattered marketplace signals into executable cross-border growth workflows.</h1>
            <p className="hero-lede">
              A command center for ecommerce teams that converts ASINs, VOC, ad waste,
              inventory risk, and skill graph knowledge into explainable next actions.
            </p>
            <div className="hero-actions">
              <a className="primary-cta" href="#command">
                Enter Command Center
              </a>
              <a className="secondary-cta" href="#workflows">
                Inspect route map
              </a>
            </div>
          </div>

          <div className="manifest-board" aria-label="Trade route workflow preview">
            <div className="chart-grid" aria-hidden="true" />
            <div className="route route-a" />
            <div className="route route-b" />
            <div className="port port-sourcing">
              <span>01</span>
              <strong>Signals</strong>
              <small>ASIN / VOC / CSV</small>
            </div>
            <div className="port port-verdict">
              <span>02</span>
              <strong>Verdict</strong>
              <small>Go / Hold / No-Go</small>
            </div>
            <div className="port port-action">
              <span>03</span>
              <strong>Action Queue</strong>
              <small>GTM / Ops / SCM</small>
            </div>
            <div className="stamp">ROUTED</div>
          </div>
        </div>
      </section>

      <section className="workflow-section" id="workflows" aria-labelledby="workflows-title">
        <div className="section-heading">
          <p className="eyebrow">Four business chains, not another file browser</p>
          <h2 id="workflows-title">The site productizes the existing skill graph into decision routes.</h2>
        </div>
        <div className="workflow-grid">
          {workflowLanes.map((lane) => (
            <article className={`workflow-card accent-${lane.accent}`} key={lane.id}>
              <p>{lane.metric}</p>
              <h3>{lane.title}</h3>
              <span>{lane.body}</span>
            </article>
          ))}
        </div>
      </section>

      <section className="command-section" id="command" aria-labelledby="command-title">
        <div className="command-panel">
          <div className="command-header">
            <div>
              <p className="eyebrow">Today signals</p>
              <h2 id="command-title">Start from operational tension, then route to skills.</h2>
            </div>
            <div className="verdict-card">
              <span>Recommended workflow</span>
              <strong>Product Selection {">"} JTBD {">"} Listing</strong>
            </div>
          </div>

          <div className="signals-grid">
            {signals.map((signal) => (
              <article className={`signal-card state-${signal.state}`} key={signal.label}>
                <span>{signal.label}</span>
                <strong>{signal.value}</strong>
              </article>
            ))}
          </div>

          <div className="queue-grid">
            <article className="route-explanation">
              <p className="eyebrow">Route explanation</p>
              <h3>Why this route?</h3>
              <ol>
                <li>ASIN rank and VOC movement indicate category timing is active.</li>
                <li>Competitor pressure requires product differentiation before launch spend.</li>
                <li>Listing and PPC work should wait until JTBD validation passes.</li>
              </ol>
            </article>

            <article className="action-ledger">
              <p className="eyebrow">Action queue</p>
              <h3>Next 24 hours</h3>
              <ul>
                <li>Upload Sorftime category export</li>
                <li>Paste top 20 competitor ASINs</li>
                <li>Attach 200+ review sample for VOC extraction</li>
              </ul>
            </article>
          </div>
        </div>
      </section>

      <section className="capability-section" aria-labelledby="capability-title">
        <div className="section-heading">
          <p className="eyebrow">Capability dock</p>
          <h2 id="capability-title">Six domains become a single execution surface.</h2>
        </div>
        <div className="capability-dock">
          {capabilities.map(([title, body]) => (
            <article className="capability-card" key={title}>
              <span>{title}</span>
              <p>{body}</p>
            </article>
          ))}
        </div>
      </section>

      <section className="skill-section" id="skills" aria-labelledby="skills-title">
        <div className="section-heading">
          <p className="eyebrow">Skill catalog preview</p>
          <h2 id="skills-title">Each skill is presented as a manifest, not a raw folder.</h2>
        </div>
        <div className="manifest-grid">
          {manifestSkills.map((skill) => (
            <article className="skill-manifest" key={skill.name}>
              <span>{skill.domain}</span>
              <h3>{skill.name}</h3>
              <p>{skill.output}</p>
              <button type="button">Add to workflow</button>
            </article>
          ))}
        </div>
      </section>
    </main>
  );
}
