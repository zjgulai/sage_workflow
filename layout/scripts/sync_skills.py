#!/usr/bin/env python3
"""
Skills 结构化表格自动同步脚本

功能：
1. 扫描 skills/ 目录下的所有 skill
2. 解析 SKILL.md 提取关键信息
3. 对比现有 CSV，检测新增/变更
4. 自动填充基础字段
5. 标记需要人工补充的字段

用法：
    python sync_skills.py
"""

import os
import re
import csv
import sys
from pathlib import Path
from dataclasses import dataclass, asdict
from typing import Optional, List


@dataclass
class SkillInfo:
    """Skill 信息结构"""
    business_domain: str = "[TODO]"
    tech_type: str = "[TODO]"
    name: str = ""
    description: str = ""
    core_function: str = ""
    input: str = ""
    output: str = ""
    use_cases: str = ""
    related_skills: str = ""
    ecommerce_scenarios: str = "[TODO]"
    complexity: str = ""
    dependencies: str = ""
    compatibility: str = ""
    quick_tip: str = "[TODO]"


def extract_frontmatter(content: str) -> dict:
    """提取 YAML frontmatter"""
    pattern = r'^---\s*\n(.*?)\n---\s*\n'
    match = re.search(pattern, content, re.DOTALL)
    if not match:
        return {}

    frontmatter = match.group(1)
    data = {}

    # 提取 name
    name_match = re.search(r'^name:\s*(.+)$', frontmatter, re.MULTILINE)
    if name_match:
        data['name'] = name_match.group(1).strip()

    # 提取 description（取第一段）
    desc_match = re.search(r'^description:\s*\|\s*\n(.*?)(?=^\w+:|^---|$)', frontmatter, re.MULTILINE | re.DOTALL)
    if desc_match:
        desc = desc_match.group(1).strip()
        # 清理缩进和换行
        lines = [line.strip() for line in desc.split('\n') if line.strip()]
        data['description'] = lines[0] if lines else ""

    # 提取 complexity
    complexity_match = re.search(r'^complexity:\s*(\w+)', frontmatter, re.MULTILINE)
    if complexity_match:
        data['complexity'] = complexity_match.group(1).strip()

    # 提取 compatibility
    compat_models = []
    for model in ['claude', 'gpt', 'kimi', 'cursor', 'minimax']:
        model_match = re.search(rf'^{model}:\s*$\s*status:\s*(\w+)', frontmatter, re.MULTILINE | re.IGNORECASE)
        if model_match:
            status = model_match.group(1).lower()
            if status == 'native':
                compat_models.append(model.capitalize())
            elif status == 'bridge':
                compat_models.append(f"{model.capitalize()}(桥接)")

    # 简化的 compatibility 提取
    if 'claude' in frontmatter.lower() and 'native' in frontmatter.lower():
        compat_models.append('Claude')
    if 'gpt' in frontmatter.lower():
        compat_models.append('GPT')
    if 'kimi' in frontmatter.lower():
        compat_models.append('Kimi')
    if 'cursor' in frontmatter.lower():
        compat_models.append('Cursor')
    if 'minimax' in frontmatter.lower():
        compat_models.append('MiniMax')

    data['compatibility'] = '/'.join(list(dict.fromkeys(compat_models)))  # 去重保持顺序

    return data


def extract_section(content: str, section_name: str) -> str:
    """提取特定章节内容"""
    # 支持中英文章节名
    patterns = [
        rf'## {section_name}.*?(?=\n## |\n# |$)',
        rf'## {section_name}/.*?(?=\n## |\n# |$)',
    ]

    for pattern in patterns:
        match = re.search(pattern, content, re.DOTALL | re.IGNORECASE)
        if match:
            section = match.group(0)
            # 移除章节标题
            lines = section.split('\n')[1:]
            # 过滤空行，取前3行作为摘要
            content_lines = [l.strip() for l in lines if l.strip()][:3]
            return ' '.join(content_lines)

    return ""


def extract_use_cases(content: str) -> str:
    """提取 When to Use 场景"""
    section = extract_section(content, "When to Use")
    if not section:
        section = extract_section(content, "何时使用")

    # 提取 bullet points
    bullets = re.findall(r'[-*]\s*(.+?)(?=\n[-*]|\n\n|$)', section, re.DOTALL)
    if bullets:
        # 清理并取前3个
        cases = [b.strip().replace('\n', ' ')[:50] + '...' if len(b) > 50 else b.strip() for b in bullets[:3]]
        return ' | '.join(cases)

    return section[:150] if section else ""


def extract_core_function(content: str) -> str:
    """提取核心功能描述"""
    # 尝试从第一段提取
    lines = content.split('\n')
    for line in lines:
        line = line.strip()
        if line and not line.startswith('#') and not line.startswith('---'):
            return line[:200]
    return ""


def extract_dependencies(content: str) -> str:
    """提取依赖项"""
    # 从 Dependencies 节提取
    section = extract_section(content, "Dependencies")
    if not section:
        section = extract_section(content, "依赖")

    # 提取代码包、API 等
    deps = []

    # 提取 pip install 的包
    pip_matches = re.findall(r'pip install ([\w\-]+)', content)
    deps.extend(pip_matches)

    # 提取 python -m 的包
    python_matches = re.findall(r'python -m ([\w\-]+)', content)
    deps.extend(python_matches)

    # 提取 LLM API 引用
    if 'LLM' in content or 'API' in content:
        deps.append('LLM API')

    return ', '.join(list(dict.fromkeys(deps))) if deps else "Python 3.8+"


def extract_related_skills(content: str) -> str:
    """提取可关联的 skills"""
    related = []

    # 从 Dependencies 节提取
    section = extract_section(content, "Dependencies")
    if section:
        # 查找 skill 引用
        skill_matches = re.findall(r'lute-skills-[\w\-]+', section)
        related.extend(skill_matches)

    # 从 References 中提取相关 skill
    ref_section = extract_section(content, "Resources") or extract_section(content, "参考")
    if ref_section:
        # 查找 ../skill-name 格式
        skill_matches = re.findall(r'\.\./([\w\-]+)', ref_section)
        related.extend(skill_matches)

    return ', '.join(list(dict.fromkeys(related)))


def parse_skill_md(skill_path: Path) -> SkillInfo:
    """解析 SKILL.md 文件"""
    skill_file = skill_path / "SKILL.md"
    if not skill_file.exists():
        return None

    content = skill_file.read_text(encoding='utf-8')

    info = SkillInfo()

    # 提取 frontmatter
    frontmatter = extract_frontmatter(content)
    info.name = frontmatter.get('name', skill_path.name)
    info.description = frontmatter.get('description', '')
    info.complexity = frontmatter.get('complexity', '')
    info.compatibility = frontmatter.get('compatibility', '')

    # 提取 body 内容
    info.core_function = extract_core_function(content)
    info.input = extract_section(content, "Input") or extract_section(content, "输入")
    info.output = extract_section(content, "Output") or extract_section(content, "输出")
    info.use_cases = extract_use_cases(content)
    info.dependencies = extract_dependencies(content)
    info.related_skills = extract_related_skills(content)

    return info


def load_existing_csv(csv_path: Path) -> List[dict]:
    """加载现有 CSV 文件"""
    if not csv_path.exists():
        return []

    with open(csv_path, 'r', encoding='utf-8') as f:
        reader = csv.DictReader(f)
        return list(reader)


def clean_for_csv(value: str) -> str:
    """清理字段值，确保CSV格式正确

    规则：
    1. 去除换行符
    2. 将内部逗号替换为分号
    3. 去除多余空格
    """
    if not value:
        return ""
    # 替换换行符为空格
    value = value.replace('\n', ' ').replace('\r', ' ')
    # 将内部逗号替换为分号（CSV分隔符冲突解决）
    value = value.replace(',', ';')
    # 去除多余空格
    value = ' '.join(value.split())
    return value


def save_csv(csv_path: Path, skills: List[SkillInfo]):
    """保存到 CSV 文件"""
    fieldnames = [
        'business_domain', 'tech_type', 'name', 'description', 'core_function',
        'input', 'output', 'use_cases', 'related_skills', 'ecommerce_scenarios',
        'complexity', 'dependencies', 'compatibility', 'quick_tip'
    ]

    with open(csv_path, 'w', encoding='utf-8', newline='') as f:
        writer = csv.DictWriter(f, fieldnames=fieldnames, quoting=csv.QUOTE_MINIMAL)
        writer.writeheader()
        for skill in skills:
            row = asdict(skill)
            # 清理所有字段值
            cleaned_row = {k: clean_for_csv(v) for k, v in row.items()}
            writer.writerow(cleaned_row)


def main():
    """主函数"""
    # 路径配置
    base_dir = Path('/Users/pray/project/lute_skills_starlink')
    skills_dir = base_dir / 'skills'
    csv_path = base_dir / 'layout' / 'skills_structure.csv'

    print("🔍 Scanning skills directory...")

    # 扫描所有 skills
    skill_dirs = [d for d in skills_dir.iterdir() if d.is_dir() and not d.name.startswith('.')]

    print(f"Found {len(skill_dirs)} skill directories")

    # 加载现有 CSV
    existing = load_existing_csv(csv_path)
    existing_names = {row['name']: row for row in existing}

    # 解析所有 skills
    skills = []
    new_count = 0
    updated_count = 0

    for skill_dir in sorted(skill_dirs):
        info = parse_skill_md(skill_dir)
        if not info:
            print(f"  ⚠️  No SKILL.md found in {skill_dir.name}")
            continue

        # 如果是已存在的 skill，保留手动填充的字段
        if info.name in existing_names:
            old = existing_names[info.name]
            # 保留手动字段
            if old.get('business_domain') and old['business_domain'] != '[TODO]':
                info.business_domain = old['business_domain']
            if old.get('tech_type') and old['tech_type'] != '[TODO]':
                info.tech_type = old['tech_type']
            if old.get('ecommerce_scenarios') and old['ecommerce_scenarios'] != '[TODO]':
                info.ecommerce_scenarios = old['ecommerce_scenarios']
            if old.get('quick_tip') and old['quick_tip'] != '[TODO]':
                info.quick_tip = old['quick_tip']
            updated_count += 1
        else:
            new_count += 1

        skills.append(info)
        print(f"  ✅ {info.name}")

    # 保存 CSV
    save_csv(csv_path, skills)

    print(f"\n📊 Summary:")
    print(f"  Total skills: {len(skills)}")
    print(f"  New: {new_count}")
    print(f"  Updated: {updated_count}")
    print(f"\n💾 Saved to: {csv_path}")
    print(f"\n📝 TODO items:")
    print(f"  - {sum(1 for s in skills if s.business_domain == '[TODO]')} business_domain")
    print(f"  - {sum(1 for s in skills if s.tech_type == '[TODO]')} tech_type")
    print(f"  - {sum(1 for s in skills if s.ecommerce_scenarios == '[TODO]')} ecommerce_scenarios")
    print(f"  - {sum(1 for s in skills if s.quick_tip == '[TODO]')} quick_tip")
    print(f"\n💡 Run this script again after filling TODO fields to preserve them.")


if __name__ == '__main__':
    main()
