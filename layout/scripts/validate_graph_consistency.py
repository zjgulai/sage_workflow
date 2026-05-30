#!/usr/bin/env python3
"""
验证图谱与 master index 的一致性
检查：
1. 所有图谱中的 skill code 都在 master index 中
2. 目录映射正确
3. 路由规则引用的 skill 存在
"""
import sys
import yaml
from pathlib import Path

PROJECT_ROOT = Path(__file__).parent.parent.parent
LAYOUT_DIR = PROJECT_ROOT / "layout"
SKILLS_DIR = PROJECT_ROOT / "skills"

# 代码别名映射（图谱中使用的简写 -> master index 中的完整 code）
CODE_ALIASES = {
    # ECOMMERCE_OPERATION 图谱中使用的简写
    'SGO': 'SGO_ECOM',  # seo-geo-optimizer 在 ECOMMERCE 域
    'SIF': 'SIF_ECOM',  # scm-inventory-forecaster 在 ECOMMERCE 域
    'SSE': 'SSE_ECOM',  # scm-supplier-evaluator 在 ECOMMERCE 域
}


def load_yaml(filepath):
    """加载 YAML 文件"""
    with open(filepath, 'r', encoding='utf-8') as f:
        return yaml.safe_load(f)


def validate_master_index():
    """验证 master index 结构"""
    print("🔍 验证 master index...")

    master_index = load_yaml(LAYOUT_DIR / "skills_master_index.yaml")

    all_skills = {}
    graph_codes = {}
    errors = []

    # Full inventory keyed by skill name.
    inventory = master_index.get("skills", {}) or {}
    for name, info in inventory.items():
        if not isinstance(info, dict):
            errors.append(f"❌ skills.{name} 不是对象")
            continue
        all_skills[name] = info
        required_fields = ['name', 'dir', 'domain', 'capability', 'complexity']
        for field in required_fields:
            if field not in info:
                errors.append(f"❌ skills.{name} 缺少必需字段: {field}")
        skill_dir = PROJECT_ROOT / info.get('dir', '')
        if info.get('dir') and not skill_dir.exists():
            errors.append(f"❌ skills.{name} 目录不存在: {info.get('dir')}")

    # Graph code sections are retained for routing and graph docs.
    graph_sections = {'cbec_skills', 'ecommerce_skills', 'knowledge_engineering_skills'}
    for section in graph_sections:
        skills = master_index.get(section, {}) or {}
        if not isinstance(skills, dict):
            errors.append(f"❌ {section} 不是对象")
            continue
        for code, info in skills.items():
            graph_codes[code] = info
            # 验证必需字段
            required_fields = ['code', 'name', 'dir', 'domain', 'capability', 'complexity']
            for field in required_fields:
                if field not in info:
                    errors.append(f"❌ {section}.{code} 缺少必需字段: {field}")
            if info.get('name') not in inventory:
                errors.append(f"❌ {section}.{code} 引用未登记 skill: {info.get('name')}")

    print(f"   总计 Skills: {len(all_skills)}")
    print(f"   图谱 Codes: {len(graph_codes)}")

    if errors:
        print("\n".join(errors))
        return False, graph_codes, len(all_skills)

    print("✅ Master index 验证通过")
    return True, graph_codes, len(all_skills)


def validate_routing_rules(all_skills):
    """验证路由规则"""
    print("\n🔍 验证路由规则...")

    routing_rules = load_yaml(LAYOUT_DIR / "routing_rules.yaml")
    errors = []

    # 收集所有路由
    all_routes = []
    for domain, routes in routing_rules.items():
        if domain in ['version', 'updated', 'stats', 'conflict_codes', 'hub_interfaces']:
            continue
        if not isinstance(routes, list):
            continue
        all_routes.extend(routes)

    # 验证每条路由
    for route in all_routes:
        from_skill = route.get('from')
        to_skill = route.get('to')
        rule_id = route.get('rule_id', 'UNKNOWN')

        if from_skill not in all_skills:
            errors.append(f"❌ 路由 {rule_id}: from={from_skill} 不存在于 master index")
        if to_skill not in all_skills:
            errors.append(f"❌ 路由 {rule_id}: to={to_skill} 不存在于 master index")

    print(f"   总计路由规则: {len(all_routes)}")

    if errors:
        print("\n".join(errors))
        return False

    print("✅ 路由规则验证通过")
    return True


def validate_graph_references(graph_file, all_skills):
    """验证图谱文件引用的 skills"""
    print(f"\n🔍 验证 {graph_file.name}...")

    content = graph_file.read_text(encoding='utf-8')
    errors = []

    # 提取所有可能的 skill code（大写 2-4 字母）
    import re
    # 匹配 | 代码 | 或 | XX | 格式的表格内容
    codes_in_graph = set(re.findall(r'\|\s*([A-Z]{2,4})\s*\|', content))

    # 排除表头
    codes_in_graph.discard('代码')
    codes_in_graph.discard('从')
    codes_in_graph.discard('到')

    for code in codes_in_graph:
        # 检查是否是别名
        resolved_code = CODE_ALIASES.get(code, code)
        if resolved_code not in all_skills:
            # 可能是 KE 的长代码，特殊处理
            if len(code) <= 4:
                errors.append(f"❌ 图谱引用未知 code: {code} (resolved: {resolved_code})")

    print(f"   引用 codes: {len(codes_in_graph)}")

    if errors:
        print("\n".join(errors))
        return False

    print(f"✅ {graph_file.name} 验证通过")
    return True


def main():
    """主函数"""
    print("=" * 60)
    print("Skills Graph 一致性验证")
    print("=" * 60)

    # 1. 验证 master index
    valid, all_skills, inventory_count = validate_master_index()
    if not valid:
        print("\n❌ Master index 验证失败")
        sys.exit(1)

    # 2. 验证路由规则
    if not validate_routing_rules(all_skills):
        print("\n❌ 路由规则验证失败")
        sys.exit(1)

    # 3. 验证各个图谱
    graph_files = [
        SKILLS_DIR / "CBEC_CROSS_BORDER_SKILLS_GRAPH.md",
        SKILLS_DIR / "ECOMMERCE_OPERATION_GRAPH.md",
        SKILLS_DIR / "KNOWLEDGE_ENGINEERING_GRAPH.md",
    ]

    for graph_file in graph_files:
        if graph_file.exists():
            if not validate_graph_references(graph_file, all_skills):
                print(f"\n❌ {graph_file.name} 验证失败")
                sys.exit(1)

    print("\n" + "=" * 60)
    print("✅ 所有验证通过！")
    print("=" * 60)
    print(f"\n统计:")
    print(f"  - Skills 总数: {inventory_count}")
    print(f"  - 图谱 code 数: {len(all_skills)}")
    print(f"  - 图谱文件数: {len(graph_files)}")


if __name__ == "__main__":
    main()
