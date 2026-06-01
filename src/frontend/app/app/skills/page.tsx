import { SkillCatalogExplorer } from "@/components/skill-catalog-explorer";
import { AppShell } from "@/components/app-shell";

export default function SkillsPage() {
  return (
    <AppShell eyebrow="Skill catalog" title="Browse executable capability manifests.">
      <SkillCatalogExplorer />
    </AppShell>
  );
}
