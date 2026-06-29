export const DOMAIN_COLORS: Record<string, string> = {
  '跨境电商': '#059669',
  '知识工程': '#1E40AF',
  'Skill管理': '#7C3AED',
  '开发工具': '#64748B',
  '文档处理': '#D97706',
  '数据分析': '#0891B2',
  '数据洞察': '#B68A35',
};

export const DOMAIN_ICONS: Record<string, string> = {
  '跨境电商': '🌏',
  '知识工程': '🧠',
  'Skill管理': '⚙️',
  '开发工具': '🛠️',
  '文档处理': '📄',
  '数据分析': '📊',
  '数据洞察': '💡',
};

export const COMPLEXITY_LABELS: Record<string, string> = {
  minimal: '轻量',
  standard: '标准',
  complex: '复杂',
};

export const TECH_TYPE_LABELS: Record<string, string> = {
  Orchestrator: '编排器',
  Analyzer: '分析器',
  Marketing: '营销',
  BusinessAnalytics: '经营分析',
  BrandMarketing: '品牌营销',
  DataAnalytics: '数据分析',
  DataProcessing: '数据处理',
  MarketResearch: '市场研究',
  ProductPlanning: '产品企划',
  SalesOperations: '销售运营',
  SEOOptimization: 'SEO优化',
  ListingOptimization: 'Listing优化',
  TrendAnalysis: '趋势分析',
  SkillManagement: 'Skill管理',
  TechnicalDoc: '技术文档',
  Utility: '工具类',
  FeasibilityAudit: '可行性审计',
  Parser: '解析器',
  Transformer: '转换器',
};

export const MAIN_NAV_ITEMS = [
  { href: '/', label: '首页', icon: 'Home' },
  { href: '/catalog', label: '星链广场', icon: 'Grid3X3' },
  { href: '/workflows', label: '业务连廊', icon: 'GitBranch' },
  { href: '/chat', label: '链上对话', icon: 'MessageCircle' },
  { href: '/run', label: '执行工作台', icon: 'Play' },
  { href: '/graph', label: '知识图谱', icon: 'GitFork' },
  { href: '/diagnostic', label: '诊断中心', icon: 'Stethoscope' },
  { href: '/roadmap', label: '星链路线图', icon: 'Map' },
  { href: '/ecosystem-report', label: '生态报告', icon: 'FileText' },
];
