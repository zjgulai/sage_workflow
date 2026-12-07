import {
  DomainInfo,
  ChatContextMode,
  GraphData,
  HomeDiagnosticsData,
  HomeStats,
  JobDetail,
  LifecycleData,
  MarketCatalogResponse,
  MarketSkillDetail,
  RefinerySubmission,
  RefinerySubmissionDetail,
  BatchPreviewData,
  BatchRunResponse,
  BatchStatusData,
  BatchPromoteResponse,
  AmbiguousListResponse,
  RoutingBenchData,
  SanbaoQueueItem,
  ReportData,
  RouteIntentResult,
  ScenarioData,
  Skill,
  PresetsData,
  TaxonomyData,
  UploadResult,
  Workflow,
  WorkflowRun,
  Workspace,
  XpertSkillDetail,
  XpertSkillListResponse,
} from "./types";

type QueryParams = Record<string, string | number | boolean | null | undefined>;
type DataResponse<T> = { data: T };
type ListResponse<T> = { data: T[]; meta: { total: number; page: number; page_size: number } };

const CONFIGURED_API_BASE = process.env.NEXT_PUBLIC_API_URL?.trim();

function getApiBase(): string {
  if (CONFIGURED_API_BASE) return CONFIGURED_API_BASE;
  if (typeof window !== "undefined") return window.location.origin;
  return "http://localhost:8000";
}

function buildApiUrl(path: string, params?: QueryParams): string {
  const url = new URL(path, getApiBase());
  if (params) {
    Object.entries(params).forEach(([key, value]) => {
      if (value !== undefined && value !== null && value !== "") {
        url.searchParams.set(key, String(value));
      }
    });
  }
  return url.toString();
}

function authHeaders(init?: RequestInit): Record<string, string> {
  const headers: Record<string, string> = {
    ...((init?.headers as Record<string, string>) || {}),
  };
  const token = typeof window !== "undefined" ? localStorage.getItem("lute_token") : null;
  if (token) headers.Authorization = `Bearer ${token}`;
  return headers;
}

async function fetchAPI<T>(path: string, params?: QueryParams, init?: RequestInit): Promise<T> {
  const res = await fetch(buildApiUrl(path, params), {
    ...init,
    headers: authHeaders(init),
  });
  if (!res.ok) throw new Error(`API ${path} failed: ${res.status}`);
  return res.json();
}

function wrapData<T>(data: T): DataResponse<T> {
  return { data };
}

function wrapList<T>(
  data: T[],
  meta: { total?: number; page?: number; page_size?: number } = {},
): ListResponse<T> {
  return {
    data,
    meta: {
      total: meta.total ?? data.length,
      page: meta.page ?? 1,
      page_size: meta.page_size ?? data.length,
    },
  };
}

export const api = {
  // Home
  getHomeStats: async () => wrapData(await fetchAPI<HomeStats>("/api/home/stats")),
  getHomeDomains: async () => wrapData(await fetchAPI<DomainInfo[]>("/api/home/domains")),
  getHomeDiagnostics: async () => fetchAPI<HomeDiagnosticsData>("/api/home/diagnostics"),

  // Skills
  getSkills: async (params?: {
    search?: string;
    domain?: string;
    tech_type?: string;
    complexity?: string;
    page?: number;
    page_size?: number;
    sort?: string;
  }) => {
    const response = await fetchAPI<{ total: number; skills: Skill[] }>("/api/skills", params);
    return wrapList(response.skills, { total: response.total, page: params?.page, page_size: params?.page_size });
  },

  getSkill: async (name: string) => wrapData(await fetchAPI<Skill>(`/api/skills/${encodeURIComponent(name)}`)),

  getHubs: async () => wrapData(await fetchAPI<Skill[]>("/api/skills/hubs")),

  getSkillRoutes: async (name: string) =>
    wrapData(await fetchAPI<{ as_from: unknown[]; as_to: unknown[] }>(`/api/skills/${encodeURIComponent(name)}/routes`)),

  // Lifecycle
  getLifecycle: async () => fetchAPI<LifecycleData>("/api/lifecycle"),
  getLifecycleRouting: async () => fetchAPI<RoutingBenchData>("/api/lifecycle/routing"),

  // Scenarios
  getScenarios: async () => fetchAPI<ScenarioData>("/api/scenarios"),

  // Taxonomy
  getTaxonomy: async () => fetchAPI<TaxonomyData>("/api/taxonomy"),
  getPresets: async () => fetchAPI<PresetsData>("/api/presets"),

  // Xpert skill packages
  getXpertSkills: async (q?: string) => fetchAPI<XpertSkillListResponse>("/api/xpert-skills", { q }),
  getXpertSkill: async (tid: string) => fetchAPI<XpertSkillDetail>(`/api/xpert-skills/${tid}`),
  xpertSkillBundleUrl: (tid: string) => buildApiUrl(`/api/xpert-skills/${tid}/bundle.zip`),

  // Workflows
  getWorkflows: async () => wrapData(await fetchAPI<Workflow[]>("/api/workflows")),
  getWorkflow: async (id: string) => wrapData(await fetchAPI<Workflow>(`/api/workflows/${id}`)),

  // Graph
  getGraph: async (domain?: string) =>
    wrapData(await fetchAPI<GraphData>("/api/graph", domain ? { domain } : undefined)),

  // Workspaces
  createWorkspace: (name: string) =>
    fetchAPI<{ success: boolean; data: Workspace }>("/api/workspaces/", undefined, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ name }),
    }),

  getWorkspace: (id: string) =>
    fetchAPI<{ success: boolean; data: Workspace & { runs: WorkflowRun[] } }>(`/api/workspaces/${id}`),

  // Workflow Runs
  createWorkflowRun: (data: { workspace_id: string; template_id: string; goal: string }) =>
    fetchAPI<{ success: boolean; data: WorkflowRun }>("/api/workspaces/runs", undefined, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(data),
    }),

  getWorkflowRun: (id: string) =>
    fetchAPI<{ success: boolean; data: WorkflowRun & { jobs: JobDetail[] } }>(`/api/workspaces/runs/${id}`),

  executeWorkflowRun: (id: string, real = false) =>
    fetchAPI<{ success: boolean; data: WorkflowRun }>(
      `/api/workspaces/runs/${id}/execute`,
      { real },
      { method: "POST" },
    ),

  // Uploads
  uploadFile: async (workspaceId: string, file: File): Promise<UploadResult> => {
    const formData = new FormData();
    formData.append("file", file);
    const res = await fetch(buildApiUrl("/api/uploads/", { workspace_id: workspaceId }), {
      method: "POST",
      headers: authHeaders(),
      body: formData,
    });
    if (!res.ok) throw new Error(`Upload failed: ${res.status}`);
    return res.json();
  },

  // Reports
  getReport: (id: string) => fetchAPI<{ success: boolean; data: ReportData }>(`/api/reports/${id}`),

  createReport: (runId: string) =>
    fetchAPI<{ success: boolean; data: ReportData }>("/api/reports/", { run_id: runId }, { method: "POST" }),

  downloadReportPdf: async (id: string) => {
    const res = await fetch(buildApiUrl(`/api/reports/${id}/pdf`), {
      headers: authHeaders(),
    });
    if (!res.ok) throw new Error(`Report PDF failed: ${res.status}`);
    return res.blob();
  },

  // Chat / Route Intent
  getChatRoute: (query: string, workflowContext: ChatContextMode = "general") =>
    fetchAPI<{ success: boolean; data: RouteIntentResult }>("/api/chat/route-intent", {
      query,
      use_llm: true,
      workflow_context: workflowContext,
    }),

  // Auth
  login: (username: string, password: string) =>
    fetchAPI<{ success: boolean; data: { access_token: string; token_type: string; user: Record<string, unknown> } }>(
      "/api/auth/login",
      undefined,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ username, password }),
      },
    ),

  register: (data: { username: string; password: string; email?: string; display_name?: string }) =>
    fetchAPI<{ success: boolean; data: { access_token: string; token_type: string; user: Record<string, unknown> } }>(
      "/api/auth/register",
      undefined,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(data),
      },
    ),

  getMe: () => fetchAPI<{ success: boolean; data: Record<string, unknown> }>("/api/auth/me"),

  // Market (Sanbao Official Skill Market)
  getMarketSkills: (params?: {
    search?: string;
    domain?: string;
    category?: string;
    trust?: string;
    expert_id?: string;
    sort?: string;
    page?: number;
    page_size?: number;
  }) => fetchAPI<MarketCatalogResponse>("/api/market/skills", params),

  getMarketSkillDetail: (skillId: string) =>
    fetchAPI<{ success: boolean; data: MarketSkillDetail }>(`/api/market/v1/skills/${encodeURIComponent(skillId)}`),

  sanbaoMarketSourceUrl: () => buildApiUrl("/api/market/v1/skills.json"),
  sanbaoPresetsSourceUrl: () => buildApiUrl("/api/market/v1/presets.json"),
  marketSkillMdUrl: (skillId: string) => buildApiUrl(`/api/market/v1/skills/${encodeURIComponent(skillId)}/SKILL.md`),
  marketSkillBundleUrl: (skillId: string) => buildApiUrl(`/api/market/v1/skills/${encodeURIComponent(skillId)}/bundle.zip`),

  installSkill: (skillId: string) =>
    fetchAPI<{ success: boolean; data: Record<string, unknown> }>(
      `/api/market/install/${encodeURIComponent(skillId)}`,
      undefined,
      { method: "POST" },
    ),

  // Refinery Workbench (ADR-0004)
  getRefinerySubmissions: (state?: string) =>
    fetchAPI<{ success: boolean; items: RefinerySubmission[]; counts: Record<string, number> }>(
      "/api/refinery/submissions",
      state ? { state } : undefined,
    ),

  getSanbaoPendingQueue: (params?: { status?: string; q?: string; limit?: number }) =>
    fetchAPI<{ success: boolean; counts: Record<string, number>; total: number; items: SanbaoQueueItem[] }>(
      "/api/refinery/sanbao-queue",
      params,
    ),

  intakePasteSkill: (payload: { target_skill_name: string; skill_md_content: string; source_url?: string }) =>
    fetchAPI<{ success: boolean; data: RefinerySubmission }>("/api/refinery/submissions/paste", undefined, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  intakeUploadSkill: async (targetSkillName: string, file: File) => {
    const fd = new FormData();
    fd.append("target_skill_name", targetSkillName);
    fd.append("file", file);
    const res = await fetch(buildApiUrl("/api/refinery/submissions/upload"), {
      method: "POST",
      headers: authHeaders(),
      body: fd,
    });
    if (!res.ok) throw new Error(`Upload failed: ${res.status}`);
    return res.json() as Promise<{ success: boolean; data: RefinerySubmission }>;
  },

  intakeFromSanbaoQueue: (sanbaoName: string) =>
    fetchAPI<{ success: boolean; data: RefinerySubmission }>("/api/refinery/submissions/from-sanbao", undefined, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ sanbao_name: sanbaoName }),
    }),

  getRefineryDetail: (id: string) =>
    fetchAPI<{ success: boolean; data: RefinerySubmissionDetail }>(`/api/refinery/submissions/${id}`),

  updateRefineryTriage: (
    id: string,
    payload: { triage_decision: string; merge_target_skill?: string | null; triage_note?: string; target_skill_name?: string },
  ) =>
    fetchAPI<{ success: boolean; data: RefinerySubmission }>(`/api/refinery/submissions/${id}/triage`, undefined, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  createRefineryRevision: (
    id: string,
    payload: { skill_md_content?: string; apply_deterministic_normalize?: boolean; change_note?: string },
  ) =>
    fetchAPI<{ success: boolean; revision_id: string; rev_number: number }>(
      `/api/refinery/submissions/${id}/revisions`,
      undefined,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      },
    ),

  updateRefineryRule: (
    id: string,
    ruleId: string,
    payload: { disposition: string; destination_anchor?: string; reason?: string },
  ) =>
    fetchAPI<{ success: boolean }>(`/api/refinery/submissions/${id}/rules/${ruleId}`, undefined, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  addRefineryRoutingCase: (id: string, payload: { kind: "positive" | "hard_negative"; query: string; avoid_skill?: string }) =>
    fetchAPI<{ success: boolean; id: string }>(`/api/refinery/submissions/${id}/routing-cases`, undefined, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  deleteRefineryRoutingCase: (id: string, caseId: string) =>
    fetchAPI<{ success: boolean }>(`/api/refinery/submissions/${id}/routing-cases/${caseId}`, undefined, {
      method: "DELETE",
    }),

  simulateRefineryRouting: (id: string) =>
    fetchAPI<{ success: boolean; status: string; score: number; metrics: Record<string, any>; findings: Array<{ severity: string; message: string }> }>(
      `/api/refinery/submissions/${id}/simulate-routing`,
      undefined,
      { method: "POST" },
    ),

  evaluateRefinerySubmission: (
    id: string,
    payload: { grade: "L1" | "L2" | "L3"; reviewer_note: string; max_budget_usd?: number; checklist_passed?: boolean; xpert_execute?: boolean; xpert_tid?: string | null; max_token_units?: number },
  ) =>
    fetchAPI<{ success: boolean; status: string; score: number; metrics: Record<string, any>; findings: Array<{ severity: string; message: string }> }>(
      `/api/refinery/submissions/${id}/evaluate`,
      undefined,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      },
    ),

  updateRefineryAssignment: (
    id: string,
    payload: { assigned_scenario?: string | null; assigned_sub?: string | null; assigned_experts: string[] },
  ) =>
    fetchAPI<{ success: boolean; data: RefinerySubmission }>(`/api/refinery/submissions/${id}/assignment`, undefined, {
      method: "PATCH",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  // Batch Refinery Engine (S1 / ADR-0005)
  getBatchPreview: (source: string = "all") =>
    fetchAPI<BatchPreviewData>(`/api/refinery/batch/preview?source=${encodeURIComponent(source)}`),

  runBatchImport: (payload: { source: string; limit: number; download_accio: boolean; auto_advance: boolean }) =>
    fetchAPI<BatchRunResponse>("/api/refinery/batch/run", undefined, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  getBatchStatus: () => fetchAPI<BatchStatusData>("/api/refinery/batch/status"),

  runBatchPromote: (limit: number = 200) =>
    fetchAPI<BatchPromoteResponse>("/api/refinery/batch/promote", undefined, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ limit }),
    }),

  getAmbiguousRankings: (limit: number = 100) =>
    fetchAPI<AmbiguousListResponse>(`/api/refinery/ambiguous?limit=${limit}`),

  verdictAmbiguous: (name: string, payload: { winner_index?: number | null; auto_advance: boolean }) =>
    fetchAPI<{ success: boolean; submission_id: string; gates_all_passed?: boolean; missing?: string[] }>(
      `/api/refinery/ambiguous/${encodeURIComponent(name)}/verdict`,
      undefined,
      {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify(payload),
      },
    ),

  promoteRefinerySubmission: (id: string, mode: "auto" | "local_git" | "canary_overlay" = "auto") =>
    fetchAPI<{ success: boolean; data: Record<string, any> }>(`/api/refinery/submissions/${id}/promote`, undefined, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({ mode }),
    }),

  refineryPromotionBundleUrl: (id: string) => buildApiUrl(`/api/refinery/submissions/${id}/promotion-bundle.zip`),

  getRefineryTelemetry: () =>
    fetchAPI<{
      success: boolean;
      telemetry: Array<{ day: string; skill_id: string; version: string; preview_count: number; bundle_download_count: number }>;
      retros: Array<{
        id: string;
        skill_name: string;
        phenomenon: string;
        root_cause: string;
        countermeasure: string;
        recurrence_count: number;
        status: string;
        linked_submission_id: string | null;
      }>;
    }>("/api/refinery/telemetry"),

  createRetroEvent: (payload: { skill_name: string; phenomenon: string; root_cause?: string; countermeasure?: string }) =>
    fetchAPI<{ success: boolean; id: string; recurrence_count: number }>("/api/refinery/retro", undefined, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify(payload),
    }),

  spawnRefineryFromRetro: (retroId: string) =>
    fetchAPI<{ success: boolean; submission_id: string }>(`/api/refinery/retro/${retroId}/spawn-refinery`, undefined, {
      method: "POST",
    }),

  checkDeprecationImpact: (skillName: string) =>
    fetchAPI<{
      success: boolean;
      data: { skill_name: string; safe_to_archive: boolean; active_reference_count: number; references: Array<{ source: string; consumer: string }> };
    }>(`/api/refinery/deprecate/${encodeURIComponent(skillName)}/impact`),
};
