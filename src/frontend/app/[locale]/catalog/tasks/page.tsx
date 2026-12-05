"use client";
import { useEffect, useState } from "react";
import { api } from "@/lib/api";
import { ScenarioData, TaxonomyData } from "@/lib/types";
import CatalogTabs from "@/components/catalog/catalog-tabs";
import TaskScenarioBrowser from "@/components/catalog/task-scenario-browser";

export default function TasksPage() {
  const [scenarios, setScenarios] = useState<ScenarioData | null>(null);
  const [taxonomy, setTaxonomy] = useState<TaxonomyData | null>(null);

  useEffect(() => {
    api.getScenarios().then(setScenarios).catch(() => setScenarios(null));
    api.getTaxonomy().then(setTaxonomy).catch(() => setTaxonomy(null));
  }, []);

  return (
    <>
      <div className="page-header">
        <h1>任务场景</h1>
        <p className="lead">
          零售电商 766 个标注任务按「工作流 → 三级场景」组织，每个任务对应一份可安装的 Agent
          Skill 包（提示词 + 评分标准 + 输入输出资产）。
        </p>
      </div>
      <CatalogTabs />
      {scenarios && taxonomy ? (
        <TaskScenarioBrowser scenarios={scenarios} taxonomy={taxonomy} />
      ) : (
        <div className="empty-state">
          <h2>加载中...</h2>
        </div>
      )}
    </>
  );
}
