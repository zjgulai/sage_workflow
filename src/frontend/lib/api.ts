import { Skill, Workflow, GraphData, DomainInfo, HomeStats, Workspace, WorkflowRun, JobDetail, ReportData, UploadResult, RouteIntentResult } from './types';

const API_BASE = process.env.NEXT_PUBLIC_API_URL || 'http://localhost:8000';

async function fetchAPI<T>(path: string, params?: Record<string, string>, init?: RequestInit): Promise<T> {
  const url = new URL(path, API_BASE);
  if (params) {
    Object.entries(params).forEach(([k, v]) => {
      if (v) url.searchParams.set(k, v);
    });
  }
  const token = typeof window !== 'undefined' ? localStorage.getItem('lute_token') : null;
  const headers: Record<string, string> = { ...((init?.headers as Record<string, string>) || {}) 
  // Market
  getMarketSkills: (search?: string, domain?: string) =>
    fetchAPI<{ success: boolean; data: any[]; meta: any }>('/api/market/skills', { search: search || "", domain: domain || "" }),

  installSkill: (skillId: string) =>
    fetchAPI<{ success: boolean; data: any }>(`/api/market/install/${encodeURIComponent(skillId)}`, undefined, { method: 'POST' }),
};  if (token) headers['Authorization'] = `Bearer ${token}`;
  const res = await fetch(url.toString(), { ...init, headers });
  if (!res.ok) throw new Error(`API ${path} failed: ${res.status}`);
  return res.json();
}

export const api = {
  // Home
  getHomeStats: () => fetchAPI<{ data: HomeStats }>('/api/home/stats'),
  getHomeDomains: () => fetchAPI<{ data: DomainInfo[] }>('/api/home/domains'),

  // Skills
  getSkills: (params?: {
    search?: string; domain?: string; tech_type?: string;
    complexity?: string; page?: number; page_size?: number; sort?: string;
  }) => fetchAPI<{ data: Skill[]; meta: any }>('/api/skills', params as any),

  getSkill: (name: string) => fetchAPI<{ data: Skill }>(`/api/skills/${encodeURIComponent(name)}`),

  getHubs: () => fetchAPI<{ data: Skill[] }>('/api/skills/hubs'),

  getSkillRoutes: (name: string) =>
    fetchAPI<{ data: { as_from: any[]; as_to: any[] } }>(`/api/skills/${encodeURIComponent(name)}/routes`),

  // Workflows
  getWorkflows: () => fetchAPI<{ data: Workflow[] }>('/api/workflows'),
  getWorkflow: (id: string) => fetchAPI<{ data: Workflow }>(`/api/workflows/${id}`),

  // Graph
  getGraph: (domain?: string) =>
    fetchAPI<{ data: GraphData }>('/api/graph', domain ? { domain } : undefined),

  // Workspaces
  createWorkspace: (name: string) =>
    fetchAPI<{ success: boolean; data: Workspace }>('/api/workspaces', undefined, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ name }),
    }),

  getWorkspace: (id: string) =>
    fetchAPI<{ success: boolean; data: Workspace & { runs: WorkflowRun[] } }>(`/api/workspaces/${id}`),

  // Workflow Runs
  createWorkflowRun: (data: { workspace_id: string; template_id: string; goal: string }) =>
    fetchAPI<{ success: boolean; data: WorkflowRun }>('/api/workflow-runs', undefined, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(data),
    }),

  getWorkflowRun: (id: string) =>
    fetchAPI<{ success: boolean; data: WorkflowRun & { jobs: JobDetail[] } }>(`/api/workflow-runs/${id}`),

  executeWorkflowRun: (id: string, real: boolean = false) =>
    fetchAPI<{ success: boolean; data: WorkflowRun }>(`/api/workflow-runs/${id}/execute?real=${real}`, undefined, {
      method: 'POST',
    }),

  // Uploads
  uploadFile: async (workspaceId: string, file: File): Promise<UploadResult> => {
    const formData = new FormData();
    formData.append('file', file);
    formData.append('workspace_id', workspaceId);
    const res = await fetch(`${API_BASE}/api/uploads/?workspace_id=${workspaceId}`, {
      method: 'POST',
      body: formData,
    });
    if (!res.ok) throw new Error(`Upload failed: ${res.status}`);
    return res.json();
  },

  // Reports
  getReport: (id: string) =>
    fetchAPI<{ success: boolean; data: ReportData }>(`/api/reports/${id}`),

  createReport: (runId: string) =>
    fetchAPI<{ success: boolean; data: ReportData }>('/api/reports/', undefined, {
      method: 'POST',
      headers: { 'Content-Type': 'application/x-www-form-urlencoded' },
      body: new URLSearchParams({ run_id: runId }),
    }),

  // Chat / Route Intent
  getChatRoute: (query: string) =>
    fetchAPI<{ success: boolean; data: RouteIntentResult }>(`/api/chat/route-intent?query=${encodeURIComponent(query)}&use_llm=true`),

  // Auth
  login: (username: string, password: string) =>
    fetchAPI<{ success: boolean; data: { access_token: string; token_type: string; user: Record<string, unknown> } }>(
      '/api/auth/login', undefined, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ username, password }),
      }),

  register: (data: { username: string; password: string; email?: string; display_name?: string }) =>
    fetchAPI<{ success: boolean; data: { access_token: string; token_type: string; user: Record<string, unknown> } }>(
      '/api/auth/register', undefined, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify(data),
      }),

  getMe: () =>
    fetchAPI<{ success: boolean; data: Record<string, unknown> }>('/api/auth/me'),

  // Market
  getMarketSkills: (search?: string, domain?: string) =>
    fetchAPI<{ success: boolean; data: any[]; meta: any }>('/api/market/skills', { search: search || "", domain: domain || "" }),

  installSkill: (skillId: string) =>
    fetchAPI<{ success: boolean; data: any }>(`/api/market/install/${encodeURIComponent(skillId)}`, undefined, { method: 'POST' }),
};