import { WorkflowPlanner } from "@/components/workflow-planner";
import { AppShell } from "@/components/app-shell";

export default function WorkflowsPage() {
  return (
    <AppShell eyebrow="Workflow builder" title="Explain the route before launching the run.">
      <WorkflowPlanner />
    </AppShell>
  );
}
