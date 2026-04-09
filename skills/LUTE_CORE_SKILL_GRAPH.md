# LUTE_CORE_SKILL_GRAPH - LUTE核心技能图谱

> 描述 Skill 创建、评估、优化工具链 (LUTE Core: Creator + Eval + Opt) 之间的关联关系
> 用于支持 Skill 工程化生产的完整闭环

---

## 1. Skills 清单

| 代号 | Skill 名称 | 职责定位 | 复杂度 | 类型 |
|------|-----------|---------|--------|------|
| LSC | lute-skills-creator | Skill 创建工具 | complex | Technique |
| LSE | lute-skills-eval | Skill 质量评估 | complex | Pattern |
| LSO | lute-skills-opt | Skill 自动优化 | complex | Technique |

---

## 2. 核心闭环工作流

```
┌─────────────────────────────────────────────────────────────────────┐
│                    LUTE Skill Engineering Loop                      │
│                        (技能工程化闭环)                               │
├─────────────────────────────────────────────────────────────────────┤
│                                                                     │
│   ┌─────────────────┐    Iron Law Testing    ┌─────────────────┐   │
│   │                 │◄──────────────────────►│                 │   │
│   │    LSC          │     RED → GREEN        │    LSE          │   │
│   │  (创建 Skill)    │◄──────────────────────►│  (评估质量)      │   │
│   │                 │     REFACTOR           │                 │   │
│   └────────┬────────┘                        └────────┬────────┘   │
│            │                                          │            │
│            │         ┌─────────────────┐              │            │
│            └────────►│                 │◄─────────────┘            │
│                      │    LSO          │                           │
│                      │  (自动优化)      │                           │
│                      │                 │                           │
│                      └────────┬────────┘                           │
│                               │                                    │
│                               ▼                                    │
│                      ┌─────────────────┐                           │
│                      │   发布标准        │                           │
│                      │  Score >= 85    │                           │
│                      │  No errors      │                           │
│                      └─────────────────┘                           │
│                                                                     │
└─────────────────────────────────────────────────────────────────────┘
```

---

## 3. Skills 详细关联

### 3.1 LSC → LSE (创建 → 评估)

| 属性 | 说明 |
|------|------|
| **方向** | LSC → LSE |
| **触发时机** | Skill 创建完成后 |
| **数据传递** | Skill 文件夹路径 |
| **关联强度** | ⭐⭐⭐⭐⭐ |
| **说明** | 创建的 Skill 必须通过评估才能进入优化阶段 |

**下游路由约定 (在 LSC 中)**:
```markdown
创建完成后，运行评估：
```bash
python ../lute-skills-eval/scripts/validate-skill.py ./my-skill
```
```

### 3.2 LSE → LSO (评估 → 优化)

| 属性 | 说明 |
|------|------|
| **方向** | LSE → LSO |
| **触发时机** | 评估报告生成后，评分 < 85 或有 errors |
| **数据传递** | YAML 评估报告文件路径 |
| **关联强度** | ⭐⭐⭐⭐⭐ |
| **说明** | 评估报告是优化的输入，形成评估-优化循环 |

**数据流**:
```
LSE Output: {skill-name}-evaluation-report.yaml
    ↓
LSO Input: 读取 YAML 报告
    ↓
LSO Output: 优化后的 Skill
```

**下游路由约定 (在 LSE 中)**:
```markdown
评估后自动优化：
```bash
# 方式1: 评估后直接优化
/lute_skills_eval /path/to/skill --auto-opt

# 方式2: 先生成报告，再优化
/lute_skills_eval /path/to/skill
/lute_skills_opt /path/to/skill-evaluation-report.yaml
```
```

### 3.3 LSO → LSE (优化 → 重新评估)

| 属性 | 说明 |
|------|------|
| **方向** | LSO → LSE |
| **触发时机** | 自动优化完成后 |
| **数据传递** | 优化后的 Skill 文件夹路径 |
| **关联强度** | ⭐⭐⭐⭐⭐ |
| **说明** | 优化后必须重新评估验证，形成闭环 |

**Eval-Opt Loop**:
```
while score < target and iterations < max:
    LSE → 评估
    if score >= target:
        break
    LSO → 优化
    iterations += 1
```

### 3.4 LSO → LSC (优化 → 人工审查)

| 属性 | 说明 |
|------|------|
| **方向** | LSO → LSC (人工协作) |
| **触发时机** | 自动修复完成，需要人工确认时 |
| **数据传递** | Diff 对比、优化建议 |
| **关联强度** | ⭐⭐⭐ |
| **说明** | 人机协作优化，人工确认后回到 Creator 编辑 |

---

## 4. Iron Law Testing 三阶段

```
┌────────────────────────────────────────────────────────────────────┐
│                      Iron Law Testing Flow                         │
├────────────────────────────────────────────────────────────────────┤
│                                                                    │
│   ┌─────────┐     ┌─────────┐     ┌─────────┐     ┌─────────┐    │
│   │   RED   │────►│  GREEN  │────►│REFACTOR │────►│ PUBLISH │    │
│   │         │     │         │     │         │     │         │    │
│   │ 验证失败 │     │ 最小修复 │     │ 加固闭环 │     │ 达标发布 │    │
│   │ 基线测试 │     │ 通过测试 │     │ 压力测试 │     │ >= 85分 │    │
│   └────┬────┘     └────┬────┘     └────┬────┘     └────┬────┘    │
│        │               │               │               │         │
│        └───────────────┴───────────────┴───────────────┘         │
│                        贯穿 LSC → LSE → LSO                        │
│                                                                    │
└────────────────────────────────────────────────────────────────────┘
```

| 阶段 | 负责 Skill | 任务 |
|------|-----------|------|
| **RED** | LSC | 验证没有 Skill 时 agent 会失败 |
| **GREEN** | LSC | 编写最小可用的 SKILL.md |
| **REFACTOR** | LSE + LSO | 评估并优化至达标 |
| **PUBLISH** | LSE | 确认评分 >= 85，无 errors |

---

## 5. 输入输出接口

### 5.1 LSC (lute-skills-creator)

**输入**: 
- Skill 需求描述
- 用例场景
- 触发词列表

**输出**:
- 完整的 Skill 文件夹结构
- SKILL.md (frontmatter + body)
- 配套资源 (references/, examples/, scripts/)

**下游路由**:
- 默认 → LSE (评估)

### 5.2 LSE (lute-skills-eval)

**输入**:
- Skill 文件夹路径
- 或 SKILL.md 文件

**输出**:
- `{skill-name}-evaluation-report.yaml` (结构化报告)
- `{skill-name}-evaluation-summary.md` (人类可读摘要)

**下游路由**:
- Score < 85 → LSO (优化)
- Score >= 85 → PUBLISH (发布)

### 5.3 LSO (lute-skills-opt)

**输入**:
- YAML 评估报告路径
- 或直接指定 Skill 文件夹 (--auto-eval)

**输出**:
- 优化后的 Skill 文件夹
- `optimization-report.md` (优化报告)
- `.bak.{timestamp}` 备份文件

**下游路由**:
- 自动优化后 → LSE (重新评估)
- 人工协作点 → LSC (人工编辑)

---

## 6. 质量门槛 (Definition of Done)

| 检查项 | 工具 | 标准 |
|--------|------|------|
| Iron Law Testing | LSC | RED → GREEN → REFACTOR |
| Schema 合规性 | LSE | 无 error 级别问题 |
| 综合评分 | LSE | >= 85 分 |
| 自动修复 | LSO | 修复所有 auto-fixable 问题 |
| 人工审查 | LSO | 确认 manual-review 项目 |

---

## 7. 使用场景

### 场景1: 创建新 Skill

```bash
# Step 1: 使用 LSC 创建
python lute-skills-creator/scripts/create-skill.py --name my-skill

# Step 2: 使用 LSE 评估
python lute-skills-eval/scripts/validate-skill.py ./my-skill

# Step 3: 如不达标，使用 LSO 优化
python lute-skills-opt/scripts/optimize-skill.py ./my-skill-evaluation-report.yaml

# Step 4: 重新评估，直到达标
python lute-skills-eval/scripts/validate-skill.py ./my-skill
```

### 场景2: 优化现有 Skill

```bash
# 直接运行优化循环
python lute-skills-opt/scripts/optimize-skill.py ./existing-skill --eval-loop --target-score=85
```

### 场景3: CI/CD 集成

```yaml
# 在 CI 流程中
- name: Validate Skill
  run: python lute-skills-eval/scripts/validate-skill.py ./skill --strict

- name: Auto-optimize if needed
  run: python lute-skills-opt/scripts/optimize-skill.py ./skill --auto-eval
```

---

## 8. 扩展建议

### 新增 Skill 类型时

1. 在 LSC 中添加对应的模板
2. 在 LSE 中更新评估规则
3. 在 LSO 中添加对应的优化模式

### 与其他工作流集成

```
LUTE Core Skills 可以与 Knowledge Engineering Skills 集成：

KE Pipeline Output (提取的知识) 
    ↓
LSC (将知识转化为 Skill)
    ↓
LSE + LSO (评估优化)
    ↓
发布为可复用 Skill
```

---

**图谱版本**: 1.0.0  
**创建日期**: 2026-04-03  
**Skills 数量**: 3  
**核心闭环**: Creator → Eval → Opt → Eval
