import { SkillCatalogExplorer } from "@/components/skill-catalog-explorer";
import { AppShell } from "@/components/app-shell";

export default function SkillsPage() {
  return (
    <AppShell eyebrow="Skill 资产库" title="浏览已入库、可路由、可验证的能力节点。">
      <SkillCatalogExplorer />
    </AppShell>
  );
}
