"""LMG-10 全量灌制：311 实体 + 关系边。幂等（--id upsert）。"""
import csv, json, subprocess, sys, glob, yaml
from pathlib import Path
R = Path('/Users/pray/project/lute_skills_starlink')
LOG = R/'tmp/nmem-lmg/seed-full.log'
log = LOG.open('w')

def sh(*args):
    p = subprocess.run(list(args), capture_output=True, text=True)
    return p.returncode, p.stderr

def add(uid, title, content, labels, imp=0.7, utype="fact"):
    rc, err = sh("nmem","memories","add",content,"--id",uid,"--title",title,
                 "--importance",str(imp),"--unit-type",utype,"--labels",','.join(labels),
                 "--space","lute-starlink","--agent-id","lute","--source","cli")
    log.write(f"{uid} rc={rc} {err[:80] if rc else ''}\n")
    return rc==0

def link(src,tgt,typ,reason):
    rc, err = sh("nmem","memories","link","add",src,tgt,"--type",typ,
                 "--reason",reason,"--space-id","lute-starlink")
    log.write(f"LINK {src}->{tgt} {typ} rc={rc} {err[:80] if rc else ''}\n")
    return rc==0

skills = list(csv.DictReader(open(R/'layout/skills_structure.csv')))
nodes = list(csv.DictReader(open(R/'layout/graph-testing/graph-node-map.csv')))
routes = list(csv.DictReader(open(R/'layout/graph-testing/graph-route-map.csv')))
rr = yaml.safe_load(open(R/'layout/routing_rules.yaml'))
dc = yaml.safe_load(open(R/'layout/discovery_contexts.yaml'))

counts = {}

# 1. SKILL x81
counts['SKILL']=0
for s in skills:
    c=(f"实体类型 SKILL。身份=kebab-case 名称 {s['name']}。载体=skills/{s['name']}/SKILL.md。"
       f"业务域={s['business_domain']}；技术类型={s['tech_type']}；复杂度={s['complexity']}。"
       f"核心功能：{s['core_function'][:150]}。锚定=SKILL.md+CSV 行+Registry 三交集。"
       f"真源：layout/skills_structure.csv 该行。")
    counts['SKILL']+=add(f"ent-skill-{s['name']}",f"SKILL: {s['name']}",c,["entity","SKILL","graph-seed"])

# 2. SKILLGRAPH x6
counts['SKILLGRAPH']=0
for g in sorted({n['graph'] for n in nodes}):
    c=(f"实体类型 SKILLGRAPH。身份=graph 名称 {g}。成员资格由 graph-node-map.csv 的 graph 列定义。"
       f"{'（未归属隔离桶，禁止按名称推断归属）' if g=='CATALOG_UNASSIGNED' else ''}"
       f"真源：layout/graph-testing/graph-node-map.csv graph 列。")
    counts['SKILLGRAPH']+=add(f"ent-skillgraph-{g.lower().replace('_','-')}",f"SKILLGRAPH: {g}",c,["entity","SKILLGRAPH","graph-seed"])

# 3. GRAPHCODE x84
counts['GRAPHCODE']=0
for n in nodes:
    gid=f"ent-graphcode-{n['graph'].lower().replace('_','-')}-{n['code'].lower().replace('_','-')}"
    c=(f"实体类型 GRAPHCODE。身份=(graph={n['graph']}, code={n['code']}) 复合键。"
       f"在该图内解析为 {n['skill']}（{n['role']}）。代号跨图可复用，必须带 graph 作用域。"
       f"真源：layout/graph-testing/graph-node-map.csv 该行。")
    counts['GRAPHCODE']+=add(gid,f"GRAPHCODE: ({n['graph']}, {n['code']})",c,["entity","GRAPHCODE","graph-seed"])

# 4. WORKFLOWROUTE x4
counts['WORKFLOWROUTE']=0
for g,r in sorted({(x['graph'],x['route']) for x in routes}):
    kws=[x['keywords'] for x in routes if x['graph']==g and x['route']==r and x['keywords']]
    c=(f"实体类型 WORKFLOWROUTE。身份=(graph={g}, route={r}) 复合键。用户旅程路线。"
       f"关键词：{kws[0] if kws else '未声明'}。真源：layout/graph-testing/graph-route-map.csv。")
    counts['WORKFLOWROUTE']+=add(f"ent-workflowroute-{g.lower().replace('_','-')}-{r.lower().replace('_','-')}",
                                 f"WORKFLOWROUTE: ({g}, {r})",c,["entity","WORKFLOWROUTE","graph-seed"])

# 5. ROUTINGRULE x48
counts['ROUTINGRULE']=0
for grp in ('cbec_routing','ecommerce_routing','ke_routing'):
    for rule in rr.get(grp,[]):
        c=(f"实体类型 ROUTINGRULE。身份=rule_id {rule['rule_id']}。从 {rule['from']} 到 {rule['to']}，"
           f"条件 {rule['condition']}，threshold {rule['threshold']}，priority {rule['priority']}，"
           f"fallback {rule['fallback']}。用途：{rule['description']}。"
           f"真源：layout/routing_rules.yaml {grp} 该条。")
        counts['ROUTINGRULE']+=add(f"ent-routingrule-{rule['rule_id'].lower().replace('_','-')}",
                                   f"ROUTINGRULE: {rule['rule_id']}",c,["entity","ROUTINGRULE","graph-seed"])

# 6. HUBINTERFACE x4
counts['HUBINTERFACE']=0
for h,v in (rr.get('hub_interfaces',{}) or {}).items():
    desc=v.get('description','') if isinstance(v,dict) else ''
    c=(f"实体类型 HUBINTERFACE。身份=hub 代号 {h}。业务域编排入口契约。{desc[:120]}"
       f"真源：layout/routing_rules.yaml hub_interfaces.{h}。")
    counts['HUBINTERFACE']+=add(f"ent-hubinterface-{h.lower()}",f"HUBINTERFACE: {h}",c,["entity","HUBINTERFACE","graph-seed"])

# 7. DISCOVERYCONTEXT x2
counts['DISCOVERYCONTEXT']=0
for cn,cv in (dc.get('contexts',{}) or {}).items():
    c=(f"实体类型 DISCOVERYCONTEXT。身份=context 名 {cn}。content-only 路由上下文。"
       f"真源：layout/discovery_contexts.yaml contexts.{cn}。")
    counts['DISCOVERYCONTEXT']+=add(f"ent-discoverycontext-{cn.lower().replace('_','-')}",
                                    f"DISCOVERYCONTEXT: {cn}",c,["entity","DISCOVERYCONTEXT","graph-seed"])

# 8. BENCHMARKCASE x11
counts['BENCHMARKCASE']=0
for bf in glob.glob(str(R/'layout/benchmarks/*.yaml')):
    d=yaml.safe_load(open(bf)); bn=Path(bf).stem
    for case in (d.get('cases') or []):
        cid=case.get('id') or case.get('case_id') or f"{bn}-{counts['BENCHMARKCASE']}"
        _q=case.get('query') or case.get('input') or ''
        q=(_q if isinstance(_q,str) else str(_q))[:100]
        c=(f"实体类型 BENCHMARKCASE。身份=case id {cid}（来源 {bn}）。评测用例。"
           f"查询：{q}。真源：layout/benchmarks/{bn}.yaml 该 case。")
        counts['BENCHMARKCASE']+=add(f"ent-benchmarkcase-{str(cid).lower().replace('_','-').replace(' ','-')[:60]}",
                                     f"BENCHMARKCASE: {cid}",c,["entity","BENCHMARKCASE","graph-seed"])

# 9. EVALUATIONREPORT x23
counts['EVALUATIONREPORT']=0
for ef in glob.glob(str(R/'skills/*/eval-reports/*.yaml')):
    p=Path(ef); sk=p.parent.parent.name
    c=(f"实体类型 EVALUATIONREPORT。身份=(skill={sk}, report={p.stem})。评测结果。"
       f"真源：skills/{sk}/eval-reports/{p.name}。")
    counts['EVALUATIONREPORT']+=add(f"ent-evaluationreport-{sk}-{p.stem}"[:80],
                                    f"EVALUATIONREPORT: {sk}/{p.stem}",c,["entity","EVALUATIONREPORT","graph-seed"])

# 10. BUSINESSDOMAIN x7
counts['BUSINESSDOMAIN']=0
for dom in sorted({s['business_domain'] for s in skills}):
    c=(f"实体类型 BUSINESSDOMAIN。身份=规范化领域键 {dom}。分类维度。"
       f"真源：layout/skills_structure.csv business_domain 列。")
    counts['BUSINESSDOMAIN']+=add(f"ent-businessdomain-{dom}",f"BUSINESSDOMAIN: {dom}",c,["entity","BUSINESSDOMAIN","graph-seed"])

# 11. TECHTYPE x44
counts['TECHTYPE']=0
for tt in sorted({s['tech_type'] for s in skills}):
    c=(f"实体类型 TECHTYPE。身份=技术类型名 {tt}。能力分类（开放词表，允许未知挂起）。"
       f"真源：layout/skills_structure.csv tech_type 列。")
    counts['TECHTYPE']+=add(f"ent-techtype-{tt.lower()}",f"TECHTYPE: {tt}",c,["entity","TECHTYPE","graph-seed"])

print("=== 实体灌制 ===")
for k,v in counts.items(): print(f"  {k}: {v}")
print(f"  TOTAL: {sum(counts.values())}")

# ===== 关系边 =====
edges = {}
gmap = {n['skill']:(n['graph'],n['code']) for n in nodes}

# SKILL -[MEMBER_OF]-> SKILLGRAPH ; GRAPHCODE -[RESOLVES_TO]-> SKILL ; GRAPHCODE -[SCOPED_IN]-> SKILLGRAPH
edges['membership']=0; edges['resolves']=0; edges['scoped']=0
for skill,(g,code) in gmap.items():
    s=f"ent-skill-{skill}"; gr=f"ent-skillgraph-{g.lower().replace('_','-')}"
    gc=f"ent-graphcode-{g.lower().replace('_','-')}-{code.lower().replace('_','-')}"
    edges['membership']+=link(s,gr,"MEMBER_OF","graph-node-map.csv graph 列")
    edges['resolves']+=link(gc,s,"RESOLVES_TO","graph-node-map.csv 该行")
    edges['scoped']+=link(gc,gr,"SCOPED_IN","code 只在图内唯一")

# SKILL -[CLASSIFIED_AS]-> BUSINESSDOMAIN / TECHTYPE
edges['cls_dom']=0; edges['cls_tt']=0
for s in skills:
    edges['cls_dom']+=link(f"ent-skill-{s['name']}",f"ent-businessdomain-{s['business_domain']}","CLASSIFIED_AS","CSV business_domain")
    edges['cls_tt']+=link(f"ent-skill-{s['name']}",f"ent-techtype-{s['tech_type'].lower()}","CLASSIFIED_AS","CSV tech_type")

# ROUTINGRULE -[ROUTES_FROM/ROUTES_TO]-> GRAPHCODE
edges['rfrom']=0; edges['rto']=0
codemap={(n['graph'],n['code']):f"ent-graphcode-{n['graph'].lower().replace('_','-')}-{n['code'].lower().replace('_','-')}" for n in nodes}
graph_of_group={'cbec_routing':'CBEC_CROSS_BORDER','ecommerce_routing':'ECOMMERCE_OPERATION','ke_routing':'KNOWLEDGE_ENGINEERING'}
for grp,g in graph_of_group.items():
    for rule in rr.get(grp,[]):
        rid=f"ent-routingrule-{rule['rule_id'].lower().replace('_','-')}"
        for fld,typ in (('from','ROUTES_FROM'),('to','ROUTES_TO')):
            # code 可能在任意图；先在本图找，再全局找
            cand=codemap.get((g,rule[fld])) or next((v for (gg,cc),v in codemap.items() if cc==rule[fld]),None)
            if cand:
                edges['rfrom' if fld=='from' else 'rto']+=link(rid,cand,typ,f"routing_rules.yaml {grp} {fld}={rule[fld]}")

print("=== 关系边 ===")
for k,v in edges.items(): print(f"  {k}: {v}")
print(f"  TOTAL: {sum(edges.values())}")
print("\nDONE")
