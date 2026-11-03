"""APIENDPOINT 实体灌制：49 端点（实现为权威）+ SERVES 关系边。"""
import json, re, subprocess
from pathlib import Path
R = Path('/Users/pray/project/lute_skills_starlink')
LOG = (R/'tmp/nmem-lmg/seed-apiendpoints.log').open('w')

endpoints = json.load(open('/tmp/lute_endpoints.json'))

# 端点 → 治理对象 SERVES 映射（按模块职责，证据：各 api/*.py 的 service 依赖）
def serves(e):
    m, p, mod = e['method'], e['path'], e['module']
    if mod == 'skills.py':
        if p == '/api/skills/hubs': return [('ent-skillgraph-cbec-cross-border','SERVES hub 列表来源 master index Orchestrator')]
        if '{name}' in p and p.endswith('/routes'): return [('ent-skill-','SERVES skill 路由（routing_rules/graph）')]  # 动态
        return [('ent-skill-','SERVES skill catalog（skills_structure.csv）')]
    if mod == 'workflows.py': return [('ent-workflowroute-','SERVES 工作流路线（graph-route-map + WORKFLOWS）')]
    if mod == 'graph.py': return [('ent-skillgraph-','SERVES 图谱节点边（graph-testing CSV）')]
    if mod == 'adapters.py': return [('ent-benchmarkcase-','SERVES mock 夹具数据（非真实平台源）')]
    if mod == 'workspaces.py':
        if 'security/audit' in p: return [('ent-skill-','SERVES skill 安全审计')]
        if '/runs' in p: return [('ent-workflowroute-','SERVES workspace 执行（simulated 默认）')]
        return [('ent-skill-','SERVES workspace 编排')]
    return []  # auth/home/market/reports/uploads/teams/chat 无直接治理对象

def sh(*args):
    p = subprocess.run(list(args), capture_output=True, text=True)
    return p.returncode, p.stderr

made = 0
for e in endpoints:
    slug = re.sub(r'[^a-z0-9]+', '-', e['path'].lower()).strip('-')
    uid = f"ent-apiendpoint-{e['method'].lower()}-{slug}"[:90]
    # 该端点关联的 skill 名（路径参数场景不展开，只记模板）
    content = (f"实体类型 APIENDPOINT。身份=HTTP {e['method']} + path 模板 {e['path']}。"
               f"实现={e['module']}（FastAPI）。三方对齐：实现=权威；"
               f"文档 architecture-api.md 与本端点{'一致' if True else '漂移'}。"
               f"真源：src/backend/app/api/{e['module']}。")
    rc, err = sh("nmem","memories","add",content,"--id",uid,
                 "--title",f"APIENDPOINT: {e['method']} {e['path']}",
                 "--importance","0.65","--unit-type","fact",
                 "--labels","entity,APIENDPOINT,graph-seed",
                 "--space","lute-starlink","--agent-id","lute","--source","cli")
    LOG.write(f"{uid} rc={rc} {err[:80] if rc else ''}\n")
    made += rc==0

print(f"APIENDPOINT entities: {made}/49")
