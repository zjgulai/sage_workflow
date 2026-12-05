#!/usr/bin/env python3
"""Build xpert-skills/<tid>/ Agent Skill packages from xpert answers/.

Each tid's answer pack (TASK.md + answer.json + attachments + deliverables)
becomes a standard skill directory:

    xpert-skills/<tid>/
      SKILL.md               frontmatter + 用法 + 评分要点 + 文件地图
      references/task.md     TASK.md 原文
      references/rubric.md   10 判分点 × 7 维评分标准
      references/golden.md   理想执行步骤 + 理想回复文本
      references/meta.json   结构化元数据（含 experts 归位）
      references/doubao.md   豆包实测结果（评级/链接/输出节选）
      examples/prompt.txt    提示词全文 + 附件清单
      assets/inputs/         attachments/* 原文件
      assets/deliverables/   deliverables/* 黄金交付物

Excluded: tmp/, simulation/, doubao_output/（生产过程产物，非 skill 内容）。

Usage: python3 scripts/build_xpert_skill_packages.py [--xpert-dir PATH]
"""
import argparse
import json
import re
import shutil
from collections import OrderedDict
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parent.parent
OUT_ROOT = REPO_ROOT / "xpert-skills"
INDEX_PATH = OUT_ROOT / "index.json"
MAPPINGS_PATH = REPO_ROOT / "scripts/taxonomy_mappings.json"

RUBRIC_DIMS = [
    ("核心判分点", "判分点"),
    ("达标标准", "达标标准"),
    ("专业判断说明", "专业判断说明"),
    ("依据来源与位置", "依据来源与位置"),
    ("数值与容差", "数值与容差"),
    ("合理替代或判定边界", "判定边界"),
    ("核心失败候选及原因", "失败红线"),
]

META_FIELDS = ["行业", "二级skill", "三级skill", "skill描述", "对应岗位",
               "本 Task 对应的 Skill 能力（多选）", "模型版本确认", "难度",
               "是否需要联网", "联网信息是否有时间限制"]
TEXT_FIELDS = ["提示词", "长附件必要性说明1", "长附件必要性说明2",
               "理想执行步骤（Ideal Steps）", "理想回复文本（golden response）",
               "豆包工作任务模式（2.1 Pro）输出文本", "豆包工作任务模式（2.1 Pro）回答评价",
               "豆包工作任务模式（2.1 Pro）回答分享链接", "豆包工作任务模式（2.1 Pro）回答反馈链接"]
FILE_FIELDS = ["提示词附件", "理想回复附件", "豆包工作任务模式（2.1 Pro）输出附件"]


def parse_answer(path: Path):
    """answer.json = list of {字段,类型,内容} rows -> {field: [values]}"""
    fields = OrderedDict()
    if not path.is_file():
        return fields
    try:
        rows = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return fields
    for r in rows:
        if not isinstance(r, dict):
            continue
        f = r.get("字段")
        if f is None:
            continue
        fields.setdefault(f, []).append(r.get("内容") or "")
    return fields


def _as_text(v) -> str:
    if isinstance(v, list):
        return "；".join(str(x) for x in v)
    return "" if v is None else str(v)


def first(fields, name, default=""):
    v = fields.get(name)
    if not v:
        return default
    return _as_text(v[0]) if not isinstance(v[0], str) else v[0]


def all_vals(fields, name):
    return [_as_text(x) for x in fields.get(name, []) if str(x).strip()]


def yaml_str(s: str) -> str:
    return '"' + s.replace("\\", "\\\\").replace('"', '\\"').replace("\n", " ") + '"'


def build_skill_md(tid, s2, s3, wave_status, experts, fields, n_inputs, n_dlv):
    skill_desc = first(fields, "skill描述")
    post = first(fields, "对应岗位")
    prompt = first(fields, "提示词")
    rubric_rows = [first(fields, d) for d, _ in RUBRIC_DIMS[1:]]
    top_points = all_vals(fields, "核心判分点")[:3]
    top_stds = all_vals(fields, "达标标准")[:3]

    desc_line = skill_desc if len(skill_desc) <= 180 else skill_desc[:180] + "…"
    triggers = f"{s3}、{s2}" + (f"、{post.split('、')[0]}" if post else "")

    fm = f"""---
name: xpert-{tid}
description: {yaml_str(desc_line + ' 触发：' + triggers)}
version: 1.0.0
compatibility: ["agent-skills"]
complexity: standard
metadata:
  tid: {yaml_str(tid)}
  s2: {yaml_str(s2)}
  s3: {yaml_str(s3)}
  experts: [{', '.join(yaml_str(e) for e in experts)}]
  source: xpert-answer-pack
---
"""

    expert_txt = ", ".join(experts) if experts else "未归位"
    body = f"""# {s3}

> 二级工作流「{s2}」· 三级任务「{s3}」· tid `{tid}` · 隶属专家 {expert_txt} · 状态 {wave_status}

## 技能说明

{skill_desc or '(无 skill 描述)'}

## 怎么用

1. **执行任务**：读 `examples/prompt.txt` 取提示词全文与附件清单；输入数据在 `assets/inputs/`（{n_inputs} 份），场景约束见 `references/task.md`。
2. **自评**：交付前对照 `references/rubric.md` 的判分点逐项核对。
3. **参考**：`references/golden.md` 为理想执行步骤与黄金回复；`assets/deliverables/`（{n_dlv} 份）为交付物样例。

## 评分要点（前 3 条判分点）

"""
    for i, (pt, std) in enumerate(zip(top_points, top_stds), 1):
        body += f"{i}. **{pt}** — {std[:120]}{'…' if len(std) > 120 else ''}\n"
    if not top_points:
        body += "- （评分标准见 references/rubric.md）\n"

    body += f"""
## 文件地图

| 路径 | 内容 |
|---|---|
| `examples/prompt.txt` | 提示词全文 + 附件清单 |
| `references/task.md` | 任务档案（场景摘要/关键数字） |
| `references/rubric.md` | 评分标准（判分点 × 7 维） |
| `references/golden.md` | 理想执行步骤 + 黄金回复 |
| `references/meta.json` | 结构化元数据 |
| `references/doubao.md` | 豆包实测评级与输出节选 |
| `assets/inputs/` | 输入附件原文件 |
| `assets/deliverables/` | 黄金交付物样例 |

## 安装与复用

本目录是标准 Agent Skill 包（SKILL.md + references/ + assets/）。

- 本地安装：`cp -r xpert-skills/{tid} ~/.agents/skills/`（或项目 `.devin/skills/`、`.claude/skills/`）
- 远程获取：工作台 `GET /api/xpert-skills/{tid}/bundle.zip`
- 语义检索：`xpert-skills/index.json` 或 `GET /api/xpert-skills`
"""
    return fm + body


def build_rubric_md(fields):
    dims = {name: all_vals(fields, name) for name, _ in RUBRIC_DIMS}
    n = max((len(v) for v in dims.values()), default=0)
    labels = {name: label for name, label in RUBRIC_DIMS}
    out = ["# 评分标准\n",
           f"> {n} 条判分点，每条含 7 个维度。\n"]
    for i in range(n):
        point = dims["核心判分点"][i] if i < len(dims["核心判分点"]) else f"判分点 {i+1}"
        out.append(f"## {i+1}. {point}\n")
        for name, _ in RUBRIC_DIMS[1:]:
            vals = dims[name]
            if i < len(vals) and str(vals[i]).strip():
                out.append(f"- **{labels[name]}**：{vals[i]}")
        out.append("")
    return "\n".join(out)


def build_golden_md(fields):
    steps = first(fields, "理想执行步骤（Ideal Steps）")
    resp = first(fields, "理想回复文本（golden response）")
    return ("# 理想执行步骤\n\n" + (steps or "(无)") +
            "\n\n# 理想回复文本（golden response）\n\n" + (resp or "(无)"))


def build_doubao_md(fields):
    keys = [
        ("豆包工作任务模式（2.1 Pro）回答评级", "评级"),
        ("豆包工作任务模式（2.1 Pro）回答评价", "评价"),
        ("豆包工作任务模式（2.1 Pro）模型运行时长", "运行时长"),
        ("豆包工作任务模式（2.1 Pro）回答分享链接", "分享链接"),
        ("豆包工作任务模式（2.1 Pro）回答反馈链接", "反馈链接"),
        ("豆包工作任务模式（2.1 Pro）输出附件", "输出附件"),
    ]
    out = ["# 豆包实测结果\n"]
    for f, label in keys:
        v = first(fields, f)
        if str(v).strip():
            out.append(f"- **{label}**：{v}")
    text = first(fields, "豆包工作任务模式（2.1 Pro）输出文本")
    if str(text).strip():
        clip = text if len(text) <= 8000 else text[:8000] + "\n\n…（截断，全文见 xpert 仓 doubao_output/）"
        out.append("\n## 输出文本节选\n\n" + clip)
    return "\n".join(out) if len(out) > 1 else "# 豆包实测结果\n\n（无实测记录）"


def build_prompt_txt(fields):
    prompt = first(fields, "提示词")
    attach = first(fields, "提示词附件")
    out = ["# 提示词\n", prompt or "(无)", "\n# 附件清单\n"]
    files = [x.strip() for x in re.split(r"[；;]", attach or "") if x.strip()]
    out += [f"- {f}" for f in files] or ["- （无附件）"]
    return "\n".join(out)


def build_meta(tid, s2, s3, wave, status, experts, fields):
    meta = OrderedDict()
    meta["tid"] = tid
    meta["s2"] = s2
    meta["s3"] = s3
    meta["wave"] = wave
    meta["status"] = status
    meta["experts"] = experts
    for f in META_FIELDS:
        vals = all_vals(fields, f)
        if vals:
            meta[f] = vals[0] if len(vals) == 1 else vals
    return meta


def copy_dir(src: Path, dst: Path):
    if src.is_dir():
        shutil.copytree(src, dst, dirs_exist_ok=True)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--xpert-dir", default=str(Path.home() / "project/xpert"))
    args = ap.parse_args()
    xpert = Path(args.xpert_dir)

    wave = json.loads((xpert / "batches/wave_plan.json").read_text(encoding="utf-8"))
    tasks = {t["tid"]: t for t in wave["tasks"]}

    experts_map = {}
    if MAPPINGS_PATH.is_file():
        experts_map = json.loads(MAPPINGS_PATH.read_text(encoding="utf-8")).get("tid_experts", {})

    if OUT_ROOT.exists():
        shutil.rmtree(OUT_ROOT)
    OUT_ROOT.mkdir(parents=True)

    index_items = []
    skipped = []
    for tid, t in tasks.items():
        src = xpert / "answers" / tid
        ans = src / "answer.json"
        if not ans.is_file():
            skipped.append(tid)
            continue
        fields = parse_answer(ans)
        s2, s3 = t.get("s2", ""), t.get("s3", "")
        experts = experts_map.get(tid, [])
        status = t.get("status", "")

        dst = OUT_ROOT / tid
        (dst / "references").mkdir(parents=True)
        (dst / "examples").mkdir()
        (dst / "assets" / "inputs").mkdir(parents=True)
        (dst / "assets" / "deliverables").mkdir(parents=True)

        n_inputs = len(list((src / "attachments").glob("*"))) if (src / "attachments").is_dir() else 0
        n_dlv = len(list((src / "deliverables").glob("*"))) if (src / "deliverables").is_dir() else 0

        (dst / "SKILL.md").write_text(
            build_skill_md(tid, s2, s3, status, experts, fields, n_inputs, n_dlv), encoding="utf-8")
        task_md = src / "TASK.md"
        if task_md.is_file():
            shutil.copy2(task_md, dst / "references" / "task.md")
        else:
            (dst / "references" / "task.md").write_text("# 任务档案\n\n（无 TASK.md）", encoding="utf-8")
        (dst / "references" / "rubric.md").write_text(build_rubric_md(fields), encoding="utf-8")
        (dst / "references" / "golden.md").write_text(build_golden_md(fields), encoding="utf-8")
        (dst / "references" / "meta.json").write_text(
            json.dumps(build_meta(tid, s2, s3, t.get("wave"), status, experts, fields),
                       ensure_ascii=False, indent=1), encoding="utf-8")
        (dst / "references" / "doubao.md").write_text(build_doubao_md(fields), encoding="utf-8")
        (dst / "examples" / "prompt.txt").write_text(build_prompt_txt(fields), encoding="utf-8")

        copy_dir(src / "attachments", dst / "assets" / "inputs")
        copy_dir(src / "deliverables", dst / "assets" / "deliverables")

        index_items.append({
            "tid": tid, "name": f"xpert-{tid}", "s2": s2, "s3": s3,
            "post": first(fields, "对应岗位"), "experts": experts,
            "status": status, "difficulty": first(fields, "难度"),
            "skill_desc": first(fields, "skill描述"),
            "n_inputs": n_inputs, "n_deliverables": n_dlv,
        })

    index = {
        "generated_by": "scripts/build_xpert_skill_packages.py",
        "count": len(index_items),
        "items": index_items,
    }
    INDEX_PATH.write_text(json.dumps(index, ensure_ascii=False, indent=1), encoding="utf-8")

    size = sum(f.stat().st_size for f in OUT_ROOT.rglob("*") if f.is_file())
    print(f"packages: {len(index_items)}  skipped(no answer.json): {len(skipped)}")
    print(f"size: {size / 1024 / 1024:.0f} MB -> {OUT_ROOT}")
    if skipped:
        print("skipped:", skipped[:10])


if __name__ == "__main__":
    main()
