export const DOMAIN_COLORS: Record<string, string> = {
  '跨境电商': '#0D6E4F',
  '知识工程': '#0F766E',
  'Skill管理': '#15803D',
  '开发工具': '#4B6358',
  '文档处理': '#B45309',
  '数据分析': '#0E7490',
  '数据洞察': '#4D7C0F',
};

export const DOMAIN_ICONS: Record<string, string> = {
  '跨境电商': 'CB',
  '知识工程': 'KE',
  'Skill管理': 'SK',
  '开发工具': 'DV',
  '文档处理': 'DC',
  '数据分析': 'DA',
  '数据洞察': 'IN',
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
  { href: '/', label: '首页', labelEn: 'Home', icon: 'Home' },
  { href: '/market', label: '技能市场', labelEn: 'Market', icon: 'Store' },
  { href: '/catalog', label: '业务场景', labelEn: 'Catalog', icon: 'Grid3X3' },
  { href: '/lifecycle', label: '生命周期', labelEn: 'Lifecycle', icon: 'Layers' },
  { href: '/workflows', label: '业务连廊', labelEn: 'Workflows', icon: 'GitBranch' },
  { href: '/chat', label: '链上对话', labelEn: 'Chat', icon: 'MessageCircle' },
  { href: '/run', label: '执行工作台', labelEn: 'Runner', icon: 'Play' },
  { href: '/graph', label: '知识图谱', labelEn: 'Graph', icon: 'GitFork' },
  { href: '/diagnostic', label: '诊断中心', labelEn: 'Diagnostics', icon: 'Stethoscope' },
  { href: '/roadmap', label: '路线图', labelEn: 'Roadmap', icon: 'Map' },
  { href: '/ecosystem-report', label: '生态报告', labelEn: 'Ecosystem', icon: 'FileText' },
];
