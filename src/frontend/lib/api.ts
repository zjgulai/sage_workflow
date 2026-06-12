export type SkillSummary = {
  name: string;
  business_domain: string;
  tech_type: string;
  description: string;
  core_function: string;
  input: string;
  output: string;
  related_skills: string[];
  ecommerce_scenarios: string[];
  complexity: string;
  quick_tip: string;
};

export type HealthResponse = {
  status: string;
  repository_root: string;
  skills_structure_path: string;
  skills_count: number;
  routing_rules_count: number;
  graph_code_entries: number;
  skill_doctor_error_count: number;
};

export type SkillCatalogResponse = {
  total: number;
  skills: SkillSummary[];
};

export type WorkflowTemplate = {
  id: string;
  name: string;
  domain: string;
  business_goal: string;
  required_inputs: string[];
  nodes: string[];
  recommended_outputs: string[];
};

export type RouteRule = {
  rule_id: string;
  route_group: string;
  from_code: string;
  to_code: string;
  condition: string;
  threshold: number;
  priority: number;
  fallback: string;
  conflict_codes: string[];
  description: string;
};

export type ConflictCode = {
  code: string;
  description: string;
  arbitration: string;
};

export type RoutingRulesResponse = {
  version: string;
  updated: string;
  total: number;
  conflict_codes: ConflictCode[];
  rules: RouteRule[];
};

export type RouteIntentResponse = {
  status: "matched" | "ambiguous" | "unmatched";
  workflow_id: string;
  confidence: number;
  reason: string;
  entry_skills: string[];
  next_steps: string[];
};

const API_BASE_URL =
  process.env.NEXT_PUBLIC_API_BASE_URL ?? "http://localhost:8000";

async function requestJson<T>(path: string, init?: RequestInit): Promise<T> {
  const response = await fetch(`${API_BASE_URL}${path}`, {
    ...init,
    headers: {
      "Content-Type": "application/json",
      ...init?.headers
    }
  });

  if (!response.ok) {
    throw new Error(`API request failed: ${response.status} ${response.statusText}`);
  }

  return (await response.json()) as T;
}

export function getSkills(limit = 250): Promise<SkillCatalogResponse> {
  return requestJson<SkillCatalogResponse>(`/api/skills?limit=${limit}`);
}

export function getHealth(): Promise<HealthResponse> {
  return requestJson<HealthResponse>("/api/health");
}

export function getWorkflows(): Promise<WorkflowTemplate[]> {
  return requestJson<WorkflowTemplate[]>("/api/workflows");
}

export function getRoutingRules(routeGroup?: string): Promise<RoutingRulesResponse> {
  const query = routeGroup ? `?route_group=${encodeURIComponent(routeGroup)}` : "";
  return requestJson<RoutingRulesResponse>(`/api/routing-rules${query}`);
}

export function routeIntent(intent: string): Promise<RouteIntentResponse> {
  return requestJson<RouteIntentResponse>("/api/route-intent", {
    method: "POST",
    body: JSON.stringify({ intent })
  });
}
