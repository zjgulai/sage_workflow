"use client";
import { useEffect, useState } from "react";
import { api } from "@/lib/api";
import { PresetsData, TaxonomyData } from "@/lib/types";
import CatalogTabs from "@/components/catalog/catalog-tabs";
import ScenarioPlans from "@/components/catalog/scenario-plans";

export default function ScenarioPlansPage() {
  const [presets, setPresets] = useState<PresetsData | null>(null);
  const [taxonomy, setTaxonomy] = useState<TaxonomyData | null>(null);

  useEffect(() => {
    api.getPresets().then(setPresets).catch(() => setPresets(null));
    api.getTaxonomy().then(setTaxonomy).catch(() => setTaxonomy(null));
  }, []);

  return (
    <>
      <div className="page-header">
        <h1>场景方案</h1>
        <p className="lead">
          8 个业务场景家族的装配视图：专家预设 → 已安装技能（版本 pin）→ 待物化供给 →
          Playbook 与 tid 标杆案例。分类≠任命，预设仅为发现投影。
        </p>
      </div>
      <CatalogTabs />
      {presets && taxonomy ? (
        <ScenarioPlans presets={presets} taxonomy={taxonomy} />
      ) : (
        <div className="empty-state">
          <h2>加载中...</h2>
        </div>
      )}
    </>
  );
}
