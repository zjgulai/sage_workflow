"use client";

import { skillPreviews } from "@/lib/workflow-data";
import { useDeferredValue, useState } from "react";

const domains = ["All", ...Array.from(new Set(skillPreviews.map((skill) => skill.domain)))] as const;

export function SkillCatalogExplorer() {
  const [query, setQuery] = useState("");
  const [domain, setDomain] = useState<string>("All");
  const deferredQuery = useDeferredValue(query);
  const normalizedQuery = deferredQuery.toLowerCase();
  const filteredSkills = skillPreviews.filter((skill) => {
    const matchesDomain = domain === "All" || skill.domain === domain;
    const haystack = `${skill.name} ${skill.domain} ${skill.techType} ${skill.input} ${skill.output} ${skill.quickTip}`;
    return matchesDomain && haystack.toLowerCase().includes(normalizedQuery);
  });

  return (
    <div className="catalog-layout">
      <section className="catalog-controls">
        <label htmlFor="skill-search">Search capability manifest</label>
        <input
          id="skill-search"
          onChange={(event) => setQuery(event.target.value)}
          placeholder="Try: PPC, VOC, inventory, brand voice"
          type="search"
          value={query}
        />
        <div className="domain-pills" role="list" aria-label="Domain filters">
          {domains.map((item) => (
            <button
              className={item === domain ? "is-active" : ""}
              key={item}
              onClick={() => setDomain(item)}
              type="button"
            >
              {item}
            </button>
          ))}
        </div>
      </section>

      <section className="catalog-grid" aria-live="polite">
        {filteredSkills.map((skill) => (
          <article className="catalog-card" key={skill.name}>
            <div>
              <span>{skill.domain}</span>
              <em>{skill.complexity}</em>
            </div>
            <h2>{skill.name}</h2>
            <dl>
              <dt>Input</dt>
              <dd>{skill.input}</dd>
              <dt>Output</dt>
              <dd>{skill.output}</dd>
            </dl>
            <p>{skill.quickTip}</p>
          </article>
        ))}
      </section>
    </div>
  );
}
