"""LMG-10 小样验证：5 个实体（1 SKILL + 1 SKILLGRAPH + 1 GRAPHCODE + 1 ROUTINGRULE + 1 关系边）。"""
import csv, json, subprocess, sys
from pathlib import Path
R = Path('/Users/pray/project/lute_skills_starlink')

def sh(*args):
    p = subprocess.run(list(args), capture_output=True, text=True)
    return p.returncode, p.stdout, p.stderr

# 1 SKILL
with open(R/'layout/skills_structure.csv') as f:
    skill = [s for s in csv.DictReader(f) if s['name']=='da-amazon-sorftime-research'][0]

units = [
    {
        "id": "ent-skill-da-amazon-sorftime-research",
        "title": "SKILL: da-amazon-sorftime-research",
        "content": f"实体类型 SKILL。身份=kebab-case 名称 da-amazon-sorftime-research。载体=skills/da-amazon-sorftime-research/SKILL.md。业务域={skill['business_domain']}；技术类型={skill['tech_type']}；复杂度={skill['complexity']}。核心功能：{skill['core_function'][:120]}。锚定=SKILL.md 存在性 + skills_structure.csv 行 + Registry 条目三交集。真源：layout/skills_structure.csv 该行。",
        "unit_type": "fact", "importance": 0.7, "labels": ["entity", "SKILL", "graph-seed"],
    },
    {
        "id": "ent-skillgraph-cbec-cross-border",
        "title": "SKILLGRAPH: CBEC_CROSS_BORDER",
        "content": "实体类型 SKILLGRAPH。身份=graph 名称 CBEC_CROSS_BORDER（跨境电商图谱分区）。成员资格由 layout/graph-testing/graph-node-map.csv 的 graph 列定义。真源：graph-node-map.csv graph 列。",
        "unit_type": "fact", "importance": 0.7, "labels": ["entity", "SKILLGRAPH", "graph-seed"],
    },
    {
        "id": "ent-graphcode-cbec-cross-border-das",
        "title": "GRAPHCODE: (CBEC_CROSS_BORDER, DAS)",
        "content": "实体类型 GRAPHCODE。身份=(graph=CBEC_CROSS_BORDER, code=DAS) 复合键。该代号在此图内解析为 da-amazon-sorftime-research（Sorftime 数据分析）。代号跨图可复用，必须带 graph 作用域解析。真源：layout/graph-testing/graph-node-map.csv 该行。",
        "unit_type": "fact", "importance": 0.7, "labels": ["entity", "GRAPHCODE", "graph-seed"],
    },
    {
        "id": "ent-routingrule-cbec-r001",
        "title": "ROUTINGRULE: CBEC_R001",
        "content": "实体类型 ROUTINGRULE。身份=rule_id CBEC_R001。从 DAS 路由到 PRM，条件 user_intent == 'product_selection'，threshold 0.7，priority 1，fallback DAS，conflict_codes=[data_conflict, priority_conflict]。用途：Sorftime数据驱动选品矩阵分析。真源：layout/routing_rules.yaml cbec_routing 该条。",
        "unit_type": "fact", "importance": 0.7, "labels": ["entity", "ROUTINGRULE", "graph-seed"],
    },
]

ok = 0
for u in units:
    labels = ','.join(u['labels'])
    rc, out, err = sh("nmem", "memories", "add", u['content'],
                      "--id", u['id'], "--title", u['title'],
                      "--importance", str(u['importance']),
                      "--unit-type", u['unit_type'], "--labels", labels,
                      "--space", "lute-starlink", "--agent-id", "lute", "--source", "cli")
    status = "ok" if rc == 0 else f"FAIL rc={rc} {err[:100]}"
    ok += rc == 0
    print(f"{u['id']}: {status}")

# 关系边：GRAPHCODE -[RESOLVES_TO]-> SKILL
edges = [
    ("ent-graphcode-cbec-cross-border-das", "ent-skill-da-amazon-sorftime-research", "RESOLVES_TO", "graph-node-map.csv 该 (graph,code) 行解析到此 Skill"),
    ("ent-skill-da-amazon-sorftime-research", "ent-skillgraph-cbec-cross-border", "MEMBER_OF", "graph-node-map.csv graph 列定义成员资格"),
    ("ent-routingrule-cbec-r001", "ent-graphcode-cbec-cross-border-das", "ROUTES_FROM", "routing_rules.yaml from=DAS"),
]
for src, tgt, typ, reason in edges:
    rc, out, err = sh("nmem", "memories", "link", "add", src, tgt,
                      "--type", typ, "--reason", reason, "--space-id", "lute-starlink")
    print(f"edge {src[:30]} -[{typ}]-> {tgt[:30]}: {'ok' if rc==0 else f'FAIL {err[:80]}'}")

# 遍历验证
rc, out, _ = sh("nmem", "--json", "graph", "expand", "ent-graphcode-cbec-cross-border-das", "--depth", "2")
d = json.loads(out)
print(f"\nexpand(ent-graphcode...das, depth=2): neighbors={d['total_neighbors']} edges={d['total_edges']}")
for n in d['neighbors'][:6]:
    print(f"  - {n['node_type']} {n['id'][:44]} {n['label'][:30]}")
print(f"\nRESULT: {'PASS' if ok == len(units) else 'FAIL'}")
