"use client";

import { getSkills, type SkillSummary } from "@/lib/api";
import { useDeferredValue, useEffect, useState } from "react";

type CatalogState = "loading" | "ready" | "error";

const complexityLabels: Record<string, string> = {
  minimal: "轻量",
  standard: "标准",
  complex: "复杂"
};

function formatComplexity(complexity: string): string {
  return complexityLabels[complexity] ?? complexity;
}

export function SkillCatalogExplorer() {
  const [query, setQuery] = useState("");
  const [domain, setDomain] = useState<string>("全部");
  const [selectedSkillName, setSelectedSkillName] = useState<string | null>(null);
  const [skills, setSkills] = useState<SkillSummary[]>([]);
  const [status, setStatus] = useState<CatalogState>("loading");
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const deferredQuery = useDeferredValue(query);
  const normalizedQuery = deferredQuery.toLowerCase();

  useEffect(() => {
    let active = true;

    setStatus("loading");
    getSkills()
      .then((catalog) => {
        if (!active) {
          return;
        }
        setSkills(catalog.skills);
        setErrorMessage(null);
        setStatus("ready");
      })
      .catch((error: unknown) => {
        if (!active) {
          return;
        }
        setSkills([]);
        setErrorMessage(error instanceof Error ? error.message : "未知 API 错误");
        setStatus("error");
      });

    return () => {
      active = false;
    };
  }, []);

  const domains = ["全部", ...Array.from(new Set(skills.map((skill) => skill.business_domain)))];
  const filteredSkills = skills.filter((skill) => {
    const matchesDomain = domain === "全部" || skill.business_domain === domain;
    const haystack = [
      skill.name,
      skill.business_domain,
      skill.tech_type,
      skill.description,
      skill.core_function,
      skill.input,
      skill.output,
      skill.quick_tip,
      skill.related_skills.join(" "),
      skill.ecommerce_scenarios.join(" ")
    ].join(" ");
    return matchesDomain && haystack.toLowerCase().includes(normalizedQuery);
  });
  const selectedSkill =
    filteredSkills.find((skill) => skill.name === selectedSkillName) ?? filteredSkills[0] ?? null;

  return (
    <div className="catalog-layout">
      <section className="catalog-controls">
        <label htmlFor="skill-search">搜索 Skill 资产</label>
        <input
          id="skill-search"
          onChange={(event) => setQuery(event.target.value)}
          placeholder="试试：PPC、VOC、库存、品牌语调、选品"
          type="search"
          value={query}
        />
        <div className="domain-pills" role="list" aria-label="业务域筛选">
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

      <section className="catalog-insight" aria-live="polite">
        <article>
          <span>匹配结果</span>
          <strong>{filteredSkills.length}</strong>
          <p>当前筛选从 {skills.length} 个 Skill 节点中命中。</p>
        </article>
        <article className="selected-skill-panel">
          <span>已选节点</span>
          <h2>{selectedSkill?.name ?? "等待选择 Skill"}</h2>
          <p>{selectedSkill?.core_function ?? "输入关键词或选择业务域后，查看 Skill 的输入、输出和关联节点。"}</p>
          {selectedSkill ? (
            <div className="related-skill-row" aria-label="关联 Skill">
              {selectedSkill.related_skills.slice(0, 4).map((skillName) => (
                <button
                  key={skillName}
                  onClick={() => setQuery(skillName)}
                  type="button"
                >
                  {skillName}
                </button>
              ))}
            </div>
          ) : null}
        </article>
      </section>

      <section className="catalog-grid" aria-live="polite">
        {status === "loading" ? (
          <article className="catalog-card">
            <h2>正在读取 Skill 资产库</h2>
            <p>事实源来自 /api/skills 与 layout/skills_structure.csv。</p>
          </article>
        ) : null}
        {status === "error" ? (
          <article className="catalog-card">
            <h2>Skill API 暂不可用</h2>
            <p>{errorMessage}</p>
          </article>
        ) : null}
        {status === "ready" && filteredSkills.length === 0 ? (
          <article className="catalog-card">
            <h2>没有匹配的 Skill</h2>
            <p>调整关键词或业务域筛选。</p>
          </article>
        ) : null}
        {filteredSkills.map((skill) => (
          <button
            aria-pressed={skill.name === selectedSkill?.name}
            className={`catalog-card${skill.name === selectedSkill?.name ? " is-active" : ""}`}
            key={skill.name}
            onClick={() => setSelectedSkillName(skill.name)}
            type="button"
          >
            <div>
              <span>{skill.business_domain}</span>
              <em>{formatComplexity(skill.complexity)}</em>
            </div>
            <h2>{skill.name}</h2>
            <dl>
              <dt>输入</dt>
              <dd>{skill.input}</dd>
              <dt>输出</dt>
              <dd>{skill.output}</dd>
            </dl>
            <p>{skill.quick_tip}</p>
          </button>
        ))}
      </section>
    </div>
  );
}
