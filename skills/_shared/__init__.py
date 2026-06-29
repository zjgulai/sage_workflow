"""
路特星链 共享工具模块 (Lute StarLink Shared Utilities)

为所有 Skill 脚本提供统一的基础算法、KPI计算、数据校验和 LLM Pipeline 封装。

模块:
- graph_algo: Levenshtein距离/Union-Find/Jaccard/余弦相似度
- ecom_kpi: 电商KPI计算 (GMV/AOV/转化率/复购率/红绿信号)
- data_validator: CSV校验/字段映射/异常检测/质量报告
- llm_pipeline: 统一LLM调用封装 (prompt模板/重试/结构化输出)
"""

__version__ = "1.0.0"
