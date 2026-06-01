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

export type RouteIntentResponse = {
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

export function getSkills(): Promise<SkillCatalogResponse> {
  return requestJson<SkillCatalogResponse>("/api/skills");
}

export function getWorkflows(): Promise<WorkflowTemplate[]> {
  return requestJson<WorkflowTemplate[]>("/api/workflows");
}

export function routeIntent(intent: string): Promise<RouteIntentResponse> {
  return requestJson<RouteIntentResponse>("/api/route-intent", {
    method: "POST",
    body: JSON.stringify({ intent })
  });
}
