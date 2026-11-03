"""LMG-03 验收：10 条抽查查询 Top1 >= 0.70。"""
import json, subprocess, sys

QUERIES = [
    ("lute-l1-01", "Skill 目录存在是不是就可以执行"),
    ("lute-l1-03", "能不能直接改 skill_runtime_registry.yaml"),
    ("lute-l1-05", "本地测试通过能说是生产验证吗"),
    ("lute-l1-06", "strategy-only 批准能不能调用 Provider"),
    ("lute-l2-01", "under_review_skill 和 skills 有什么区别"),
    ("lute-l2-05", "adapters 返回的 Amazon 商品是真的吗"),
    ("lute-l3-01", "SkillRunner 执行前会检查 Registry 权限吗"),
    ("lute-l3-04", "JWT 密钥没配环境变量会怎样"),
    ("lute-l3-07", "LLMPipeline success 是不是代表输出合法"),
    ("lute-l3-12", "腾讯云部署手册还能直接用吗"),
]

def search(query):
    p = subprocess.run(
        ["nmem", "--json", "m", "search", query, "-n", "1", "--space", "lute-starlink"],
        capture_output=True, text=True)
    if p.returncode != 0 or not p.stdout.strip():
        return None, f"rc={p.returncode} stderr={p.stderr[:100]}"
    d = json.loads(p.stdout)
    mems = d.get('memories', [])
    return (mems[0] if mems else None), None

passed = 0
for want_id, q in QUERIES:
    top, err = search(q)
    if err:
        print(f"[FAIL] {want_id}: query={q!r} -> {err}")
        continue
    score = top.get('score', 0)
    hit = top.get('id') == want_id
    ok = hit and score >= 0.70
    passed += ok
    print(f"[{'PASS' if ok else 'FAIL'}] {want_id}: top1={top.get('id')[:30]} score={score:.3f} hit={hit}")

print(f"\n{passed}/10 passed (need 8/10 = 80%)")
sys.exit(0 if passed >= 8 else 1)
