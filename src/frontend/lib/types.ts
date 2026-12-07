export type SkillCompatibility = string | string[] | Record<string, string>;

export interface Skill {
  name: string;
  business_domain: string;
  tech_type: string;
  description: string;
  core_function: string;
  complexity: 'minimal' | 'standard' | 'complex';
  compatibility: SkillCompatibility;
  quick_tip: string;
  ecommerce_scenarios: string;
  related_skills: string[];
  input?: string;
  output?: string;
  use_cases?: string;
  dependencies?: string;
  domain_color?: string;
  routes_as_from?: RouteRule[];
  routes_as_to?: RouteRule[];
}

export interface RouteRule {
  rule_id: string;
  from_skill: string;
  to_skill: string;
  condition: string;
  threshold: number;
  priority: number;
  fallback: string;
  conflict_codes: string[];
  description: string;
}

export interface Workflow {
  id: string;
  name: string;
  description: string;
  domain: string;
  icon: string;
  color: string;
  entry_skill: string;
  skills: string[];
  route_rule_ids: string[];
  nodes: WorkflowNode[];
  edges: WorkflowEdge[];
}

export interface WorkflowNode {
  id: string;
  skill?: string;
  skill_name?: string;
  description?: string;
  role?: string;
  domain?: string;
  complexity?: string;
}

export interface WorkflowEdge {
  source: string;
  target: string;
  rule_id: string;
  type?: 'hard' | 'soft';
  condition: string;
  threshold?: number;
}

export interface GraphNode {
  id: string;
  name: string;
  domain: string;
  tech_type: string;
  complexity: string;
  in_degree: number;
  out_degree: number;
}

export interface GraphEdge {
  source: string;
  target: string;
  type: string;
  rule_id?: string;
}

export interface GraphData {
  nodes: GraphNode[];
  edges: GraphEdge[];
}

export interface DomainInfo {
  name: string;
  count: number;
  skills: { name: string; tech_type: string }[];
  hub: string | null;
  color: string;
}

export interface HomeStats {
  total_skills: number;
  total_hubs: number;
  total_routes: number;
  total_workflows: number;
  by_domain: { name: string; count: number }[];
  by_complexity: { level: string; count: number }[];
}

export interface ApiResponse<T> {
  data: T;
  meta?: {
    total: number;
    page: number;
    page_size: number;
  };
}

export interface Workspace {
  id: string;
  name: string;
  created_at: string;
  updated_at: string;
  run_count: number;
}

export interface WorkflowRun {
  id: string;
  workspace_id: string;
  template_id: string;
  goal: string;
  status: 'draft' | 'running' | 'completed' | 'failed';
  created_at: string;
  updated_at: string;
  job_count: number;
}

export interface JobDetail {
  id: string;
  workflow_run_id: string;
  skill_name: string;
  status: 'pending' | 'running' | 'completed' | 'failed';
  input_payload: Record<string, any>;
  output_payload: Record<string, any>;
  error_message: string;
  created_at: string;
}

export interface UploadInfo {
  id: string;
  workspace_id: string;
  filename: string;
  content_type: string;
  file_size: number;
  row_count: number;
  created_at: string;
}

export interface ReportData {
  id: string;
  workflow_run_id: string;
  title: string;
  summary: string;
  verdict: 'go' | 'hold' | 'no_go';
  score: number;
  evidence: Record<string, any>;
  actions: Array<{ action: string; skill: string; status: string }>;
  next_recommendations: string[];
  created_at: string;
}

export interface UploadResult {
  success: boolean;
  data: { id: string; filename: string; row_count: number; columns: string[] };
}

export type ChatContextMode = "general" | "voc-comment-analysis";

export interface RouteIntentResult {
  decision: "route" | "clarify";
  needs_clarification: boolean;
  clarification_question: string | null;
  interaction_context: ChatContextMode;
  runtime_stage: "catalog" | "candidate" | "activated";
  detected_category: string;
  confidence: number;
  recommended_workflow: string | null;
  suggested_skills: Array<{ name: string; quick_tip: string; business_domain: string }>;
  reasoning: string;
  matched_keywords: string[];
  source: "context_policy" | "llm" | "keyword";
}

// API_BASE is defined in api.ts - use that or NEXT_PUBLIC_API_URL env var

export type LifecycleStage = "incubation" | "production" | "archive";

export interface LifecycleItem {
  name: string;
  stage: LifecycleStage;
  path: string;
  description: string;
  complexity: string;
  version: string;
  missing_skill_md: boolean;
  has_readme: boolean;
  has_manifest: boolean;
  resources: string[];
}

export interface LifecycleData {
  items: LifecycleItem[];
  counts: Record<LifecycleStage, number>;
}

export interface RoutingMiss {
  query: string;
  expected: string;
  rank: number | null;
  top3: string[];
  avoid_leak: boolean;
}

export interface RoutingSkillScore {
  hit1: number;
  total: number;
  rate: number;
}

export interface RoutingBenchData {
  available: boolean;
  reason?: string;
  run_file?: string;
  ts?: string;
  n_cases?: number;
  skills_in_catalog?: number;
  hit_at_1?: number;
  hit_at_3?: number;
  hit_at_5?: number;
  mrr?: number;
  avoid_leak_rate?: number;
  diff?: { fixed: unknown[]; regressed: unknown[]; still_missing: unknown[] } | null;
  diff_vs?: string;
  misses?: RoutingMiss[];
  n_misses?: number;
  skill_scores?: Record<string, RoutingSkillScore>;
}

export interface ScenarioS3 {
  count: number;
  tids: string[];
}

export interface ScenarioS2 {
  count: number;
  s3: Record<string, ScenarioS3>;
}

export interface ScenarioIndustry {
  count: number;
  s2: Record<string, ScenarioS2>;
}

export interface ScenarioData {
  source: string;
  total: number;
  tree: Record<string, ScenarioIndustry>;
}

// ── Org Taxonomy (五级分类目录) ─────────────────────────────────────
export interface TaxonomyOrg {
  id: string;
  name: string;
  kind: string;
  role_ids: string[];
}

export interface TaxonomySub {
  key: string;
  title: string;
}

export interface TaxonomyScenario {
  key: string;
  letter: string;
  title: string;
  subs: TaxonomySub[];
}

export interface TaxonomyAssignedSkill {
  name: string;
  scenario: string | null;
  sub: string | null;
}

export interface TaxonomyExpert {
  id: string;
  kind: string;
  group: string | null;
  plane: string | null;
  alias: string;
  display_alias: string | null;
  title: string;
  display_mission: string;
  principle: string;
  skills: string[];
  supply: string[];
  assigned_skills: TaxonomyAssignedSkill[];
  assembly?: TaxonomyAssembly;
}

export interface TaxonomyAssembly {
  preset_id?: string;
  installable_skills?: string[];
  installable_count?: number;
  pending_supply_count?: number;
}

export interface TaxonomyWorkflowRef {
  categories: string[];
  member_skills: string[];
  member_experts: string[];
}

export interface PresetSkillEntry {
  name: string;
  title: string;
  descriptionZh: string;
  version: string;
  source: string;
}

export interface PresetPendingSupply {
  name: string;
  scenario: string | null;
  sub: string | null;
  status: string;
}

export interface ExpertPreset {
  id: string;
  title: string;
  expert_id: string;
  expert_title: string;
  mission: string;
  principle: string;
  skills: PresetSkillEntry[];
  pending_supply: PresetPendingSupply[];
}

export interface WorkflowPreset {
  id: string;
  name: string;
  description: string;
  categories: string[];
  persona: string;
  member_skills: string[];
  member_experts: string[];
  pending_supply_count: number;
}

export interface PresetPlaybook {
  id: string;
  title: string;
  content: string;
}

export interface PresetsData {
  workflows: WorkflowPreset[];
  presets: ExpertPreset[];
  playbooks: PresetPlaybook[];
  generated_by: string;
}

export interface TaxonomyTid {
  tid: string;
  s2: string;
  s3: string;
  wave: string;
  status: string;
  skill_desc: string;
  post: string;
  experts: string[];
}

export interface TaxonomyS3 {
  s3: string;
  tids: string[];
}

export interface TaxonomyS2 {
  s2: string;
  subs: TaxonomyS3[];
}

export interface TaxonomyLuteSkill {
  name: string;
  business_domain: string;
  tech_type: string;
  complexity: string;
  description: string;
  sanbao_name: string | null;
  scenario: string | null;
  sub: string | null;
  experts: string[];
}

export interface TaxonomyAssignment {
  catalog: string | null;
  scenario: string | null;
  sub: string | null;
  roles: string[];
  no_role_kind: string | null;
}

export interface XpertSkillIndexItem {
  tid: string;
  name: string;
  s2: string;
  s3: string;
  post: string;
  experts: string[];
  status: string;
  difficulty: string;
  skill_desc: string;
  n_inputs: number;
  n_deliverables: number;
}

export interface XpertSkillListResponse {
  count: number;
  total: number;
  items: XpertSkillIndexItem[];
}

export interface XpertSkillAsset {
  group: string;
  name: string;
  size: number;
}

export interface XpertSkillDetail {
  tid: string;
  name: string;
  skill_md: string;
  meta: Record<string, unknown>;
  prompt: string;
  task: string;
  rubric: string;
  golden: string;
  doubao: string;
  assets: XpertSkillAsset[];
}

export interface TaxonomyData {
  meta: { counts: Record<string, number> };
  orgs: TaxonomyOrg[];
  scenarios: TaxonomyScenario[];
  experts: TaxonomyExpert[];
  task_scenarios: TaxonomyS2[];
  tids: TaxonomyTid[];
  lute_skills: TaxonomyLuteSkill[];
  sanbao_assignments: Record<string, TaxonomyAssignment>;
  assembly_workflows?: Record<string, TaxonomyWorkflowRef>;
}

// ── Sanbao Official Skill Market & Live Diagnostics ─────────────────
export interface MarketExpertBadge {
  id: string;
  alias: string;
  title: string;
}

export interface MarketEvalBadge {
  level: number;
  layers: string[];
  routing_hit1: number | null;
}

export interface MarketChangelogEntry {
  version: string;
  notes: string;
}

export interface MarketSkillItem {
  id: string;
  slug: string;
  name: string;
  sanbao_alias: string | null;
  displayName: string;
  title: string;
  summary: string;
  description: string;
  category: string;
  business_domain: string;
  scenario_key: string | null;
  sub_scenario: string | null;
  tech_type: string;
  complexity: string;
  author: string;
  version: string;
  trust: "official" | "verified" | "community";
  peerStatus: "ok" | "incompatible" | "unknown";
  installable: boolean;
  input_summary: string;
  output_summary: string;
  experts: MarketExpertBadge[];
  recommended_experts: string[];
  routing_hit1: number | null;
  has_executable_script: boolean;
  entrypoint: string | null;
  policy_classified: boolean;
  typed_contract: boolean;
  risk_level: string;
  compiled_md_chars: number;
  compiled_md_sha256: string;
  bundle_file_count: number;
  bundle_total_chars: number;
  bundle_files: string[];
  required_connectors: string[];
  eval_badge: MarketEvalBadge;
  min_sanbao_version: string;
  changelog: MarketChangelogEntry[];
  skillMdUrl: string;
  bundleUrl: string;
  homepage: string;
}

export interface MarketSkillDetail extends MarketSkillItem {
  compiled_skill_md: string;
}

export interface MarketCatalogResponse {
  success: boolean;
  source_url: string;
  catalog_sha256: string;
  categories: string[];
  bounds: {
    max_compiled_md_chars: number;
    max_bundle_files: number;
    max_bundle_file_chars: number;
    max_bundle_total_chars: number;
  };
  data: MarketSkillItem[];
  meta: {
    total: number;
    page: number;
    page_size: number;
    governance?: {
      executable_total: number;
      typed_contracts: number;
      policy_classified: number;
      eval_badges: number;
      typed_contract_pct: number;
      policy_classified_pct: number;
      eval_badge_pct: number;
    };
  };
}

export interface DiagnosticSkillAudit {
  name: string;
  displayName: string;
  business_domain: string;
  tech_type: string;
  complexity: string;
  score: number;
  issues_count: number;
  issues: string[];
  routing_hit1: number;
  has_executable_script: boolean;
  typed_contract: boolean;
  policy_classified: boolean;
  bundle_file_count: number;
}

export interface HomeDiagnosticsData {
  total_skills: number;
  mean_score: number;
  tier_counts: { pass: number; warn: number; fail: number };
  governance: {
    sanbao_market_ready: number;
    io_contract_complete: number;
    expert_bridged: number;
    executable_entrypoints: number;
    automated_test_skills: number;
    typed_contracts: number;
    policy_classified: number;
    executable_typed_contracts: number;
    executable_policy_classified: number;
    executable_eval_badges: number;
  };
  routing: {
    available: boolean;
    n_cases: number;
    hit_at_1: number | null;
    hit_at_3: number | null;
    hit_at_5: number | null;
    mrr: number | null;
    avoid_leak_rate: number | null;
    n_misses: number;
    misses: RoutingMiss[];
  };
  radar: Array<{ dimension: string; score: number; weight: string }>;
  attention_skills: DiagnosticSkillAudit[];
  top_skills: DiagnosticSkillAudit[];
  heatmap: {
    domains: string[];
    tech_types: string[];
    matrix: Record<string, Record<string, number>>;
  };
  workflows: Array<{
    id: string;
    name: string;
    description: string;
    domain: string;
    skill_count: number;
    route_count: number;
  }>;
  lifecycle_counts: Record<string, number>;
  sanbao_alignment: Record<string, number>;
}

// ── External Skill Refinery Workbench (ADR-0004) ───────────────────
export interface RefineryGateStatus {
  status: "pass" | "warn" | "fail" | "missing" | "pending";
  score: number;
  stale?: boolean;
  findings?: Array<{ severity?: string; rule_id?: string; file?: string; line?: number; message: string; remediation?: string }>;
  metrics?: Record<string, any>;
  created_at?: string;
}

export interface RefinerySubmission {
  id: string;
  slug: string;
  target_skill_name: string;
  display_name: string;
  intake_source_type: string;
  intake_source_ref: string;
  triage_decision: "pending" | "create_new" | "merge_existing" | "doc_only" | "reject";
  merge_target_skill: string | null;
  triage_note: string;
  eval_grade: "L1" | "L2" | "L3";
  assigned_scenario: string | null;
  assigned_sub: string | null;
  assigned_experts: string[];
  state: string;
  current_revision_id: string | null;
  gates_summary: {
    revision_id?: string;
    rev_number?: number;
    bundle_sha256?: string;
    all_passed: boolean;
    missing: string[];
    gates: Record<string, RefineryGateStatus>;
  };
  created_at: string;
  updated_at: string;
}

export interface RefinerySubmissionDetail extends RefinerySubmission {
  revisions: Array<{
    id: string;
    rev_number: number;
    bundle_sha256: string;
    compiled_md_chars: number;
    bundle_file_count: number;
    change_note: string;
    created_at: string;
  }>;
  skill_md: string;
  compiled_skill_md: string;
  bundle_files: string[];
  diff: Array<{ line: string; type: "add" | "del" | "hunk" | "ctx" }>;
  twins: Array<{ skill_name: string; similarity: number; jaccard: number; exact_name_collision: boolean }>;
  rules: Array<{
    id: string;
    rule_code: string;
    source_anchor: string;
    rule_text: string;
    disposition: "UNRESOLVED" | "MIGRATED" | "REWRITTEN" | "DROPPED";
    destination_anchor: string;
    reason: string;
  }>;
  routing_cases: Array<{
    id: string;
    kind: "positive" | "hard_negative";
    query: string;
    avoid_skill: string | null;
  }>;
}

export interface SanbaoQueueItem {
  name: string;
  title: string;
  category: string;
  status: string;
  has_canonical: boolean;
  candidate_count: number;
}

export interface BatchPreviewItem {
  name: string;
  status: string;
  resolved: boolean;
  origin: string | null;
  has_skill_md: boolean;
  is_stub: boolean;
  accio_downloadable: boolean;
  total_md_bytes?: number;
}

export interface BatchPreviewData {
  success: boolean;
  counts: {
    total: number;
    resolved: number;
    accio_downloadable: number;
    stub: number;
    governed: number;
    resolved_src: number;
    tier_a: number;
  };
  items: BatchPreviewItem[];
}

export interface BatchRunResultItem {
  name: string;
  status?: string;
  outcome: string;
  triage?: string;
  gates_all_passed?: boolean;
  missing?: string[];
  error?: string;
  submission_id?: string;
}

export interface BatchRunResponse {
  success: boolean;
  processed: number;
  outcomes: Record<string, number>;
  items: BatchRunResultItem[];
}

export interface BatchStatusData {
  success: boolean;
  waves: Array<{ ran_at: string; source: string; processed: number; outcomes: Record<string, number> }>;
  funnel: Record<string, number>;
  promotion_ready: number;
}

export interface BatchPromoteResponse {
  success: boolean;
  promoted_count: number;
  promoted: string[];
  bench_shards_written: number;
  errors: Array<{ name: string; error: string }>;
  sync_steps: string[];
}

export interface AmbiguousCandidate {
  index: number;
  root_kind: string;
  path: string;
  exists: boolean;
  composite: number;
  doctor_score?: number;
  security_counts?: Record<string, number>;
  rule_count?: number;
  body_chars?: number;
  breakdown?: { doctor: number; rules: number; structure: number; leak_free: number };
}

export interface AmbiguousItem {
  name: string;
  title: string;
  winner_index: number | null;
  confidence: "high" | "medium" | "low";
  margin: number | null;
  candidates: AmbiguousCandidate[];
}

export interface AmbiguousListResponse {
  success: boolean;
  total: number;
  high_confidence: number;
  medium_confidence: number;
  items: AmbiguousItem[];
}

