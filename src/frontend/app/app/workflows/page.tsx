import { WorkflowPlanner } from "@/components/workflow-planner";
import { AppShell } from "@/components/app-shell";

export default function WorkflowsPage() {
  return (
    <AppShell eyebrow="工作流编排" title="先解释路由，再启动执行链路。">
      <WorkflowPlanner />
    </AppShell>
  );
}
