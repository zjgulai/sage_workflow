"use client";
import { useEffect, useState } from "react";
import { api } from "@/lib/api";
import { TaxonomyData } from "@/lib/types";
import CatalogTabs from "@/components/catalog/catalog-tabs";
import OrgExplorer from "@/components/catalog/org-explorer";

export default function OrgPage() {
  const [taxonomy, setTaxonomy] = useState<TaxonomyData | null>(null);

  useEffect(() => {
    api.getTaxonomy().then(setTaxonomy).catch(() => setTaxonomy(null));
  }, []);

  return (
    <>
      <div className="page-header">
        <h1>组织架构</h1>
        <p className="lead">
          按「组织 → 业务场景 → 专家」下钻 53 个数字员工：能力边界、技能供给、归位技能，以及 766
          个任务场景的覆盖分布。
        </p>
      </div>
      <CatalogTabs />
      {taxonomy ? (
        <OrgExplorer taxonomy={taxonomy} />
      ) : (
        <div className="empty-state">
          <h2>加载中...</h2>
        </div>
      )}
    </>
  );
}
