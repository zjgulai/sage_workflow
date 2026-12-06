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
  RoutingBenchData,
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
};
