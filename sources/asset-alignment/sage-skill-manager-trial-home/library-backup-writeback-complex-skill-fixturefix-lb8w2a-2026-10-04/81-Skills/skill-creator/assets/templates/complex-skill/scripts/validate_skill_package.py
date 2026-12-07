#!/usr/bin/env python3
"""Definition-of-Done checker for a complex-complexity Skill package.

Every rule here is a line the template's own Definition of Done (group A) already states:
required frontmatter keys and a negative trigger clause, body length, phase-based workflow,
Error Handling and Limitations sections, references/examples/scripts/tests carrying real
content, no dead file references, and no unfilled placeholders in tests.

Usage:
    python3 -B scripts/validate_skill_package.py <package-directory>

Exit codes:
    0  all applicable rules pass
    1  rule violations (each printed with the file that caused it)
    2  usage or input error (missing argument, path is not a directory, no SKILL.md)
"""
import os
import re
import sys

BODY_MIN = 3000
REQUIRED_KEYS = ("name", "description", "version", "complexity", "compatibility")
NEGATIVE_MARKERS = ("do not use", "don't use", "not use for", "何时不用", "不该使用",
                    "不适用", "不要用于", "请勿")
REF_RE = re.compile(r"([A-Za-z0-9_.\-/]+\.(?:md|py|sh|json|js|yaml|yml|csv|txt))")
PLACEHOLDER_RE = re.compile(r"\{[^}\n]{2,80}\}")
CONVENTION_FILES = ("README.md", "LICENSE", "CHANGELOG.md", ".gitkeep")
MIN_REFERENCE_CHARS = 400
SCRIPT_SUFFIXES = (".py", ".sh", ".js")


def die(message):
    print("ERROR: %s" % message)
    sys.exit(2)


def parse_frontmatter(text):
    """Minimal YAML-subset reader: top-level keys plus the raw block for marker scans."""
    if not text.startswith("---"):
        die("SKILL.md has no YAML frontmatter block")
    parts = text.split("\n---", 1)
    if len(parts) < 2:
        die("SKILL.md frontmatter is not closed")
    raw, body = parts[0][3:], parts[1]
    keys = {}
    for line in raw.splitlines():
        match = re.match(r"^([A-Za-z_][A-Za-z0-9_-]*):\s*(.*)$", line)
        if match and not line.startswith(" "):
            keys[match.group(1)] = match.group(2).strip()
    return keys, body, raw


def check_frontmatter(keys, raw, problems):
    for key in REQUIRED_KEYS:
        if key not in keys:
            problems.append("P1: frontmatter missing required key '%s'" % key)
    lowered = raw.lower()
    if not any(marker in lowered or marker in raw for marker in NEGATIVE_MARKERS):
        problems.append("P2: the frontmatter description carries no negative trigger clause "
                        "(e.g. 'Do not use when...' / '何时不用') — routing will over-trigger")


def check_body(body, problems):
    stripped = body.strip()
    if len(stripped) < BODY_MIN:
        problems.append("P3: body is %d characters, the complex template requires at least %d"
                        % (len(stripped), BODY_MIN))
    lowered = body.lower()
    if "when to use" not in lowered and "何时使用" not in body:
        problems.append("P4: no 'When to Use / 何时使用' section")
    if "when not to use" not in lowered and "何时不该使用" not in body and "不该使用" not in body:
        problems.append("P4: no 'When Not to Use / 何时不该使用' section")
    workflow = re.search(r"^##\s+[^\n]*(workflow|流程)[^\n]*\n(.*?)(?=^##\s|\Z)",
                         body, re.IGNORECASE | re.DOTALL | re.MULTILINE)
    if not workflow:
        problems.append("P5: no Core Workflow section")
    else:
        phases = re.findall(r"^###\s+.*", workflow.group(0), re.MULTILINE)
        if len(phases) < 2:
            problems.append("P5: Core Workflow has %d phase(s), the complex template requires "
                            "at least 2" % len(phases))
    if not re.search(r"^##\s+[^\n]*error handling[^\n]*$", body, re.IGNORECASE | re.MULTILINE):
        problems.append("P6: no 'Error Handling' section")
    if not re.search(r"^##\s+[^\n]*limitations[^\n]*$", body, re.IGNORECASE | re.MULTILINE):
        problems.append("P7: no 'Limitations' section")


def check_directories(root, body, problems):
    references = os.path.join(root, "references")
    ref_files = (sorted(f for f in os.listdir(references) if f.endswith(".md"))
                 if os.path.isdir(references) else [])
    if len(ref_files) < 2:
        problems.append("P8: references/ must exist and hold at least 2 real .md documents "
                        "(found %d)" % len(ref_files))
    for name in ref_files:
        path = os.path.join(references, name)
        text = open(path, encoding="utf-8").read()
        if len(re.sub(r"\s", "", text)) < MIN_REFERENCE_CHARS:
            problems.append("P8: references/%s looks like a stub (%d non-space characters, "
                            "minimum %d)" % (name, len(re.sub(r"\s", "", text)),
                                             MIN_REFERENCE_CHARS))
        if "references/" + name not in body:
            problems.append("P8: references/%s is never named in SKILL.md" % name)

    examples = os.path.join(root, "examples")
    real = ([f for f in os.listdir(examples) if f not in (".gitkeep",)]
            if os.path.isdir(examples) else [])
    if not real:
        problems.append("P9: examples/ must exist and hold real content — an empty example "
                        "directory contradicts a skill that claims to ship examples")

    scripts = os.path.join(root, "scripts")
    real_scripts = [f for f in os.listdir(scripts)
                    if f.endswith(SCRIPT_SUFFIXES) and os.path.getsize(os.path.join(scripts, f)) > 0] \
        if os.path.isdir(scripts) else []
    if not real_scripts:
        problems.append("P10: scripts/ must hold at least one runnable script (.py/.sh/.js) "
                        "with real content")

    tests = os.path.join(root, "tests")
    test_files = (sorted(f for f in os.listdir(tests) if f.endswith(".md"))
                  if os.path.isdir(tests) else [])
    if not test_files:
        problems.append("P11: tests/ must exist and hold at least one concrete .md case")
    for name in test_files:
        text = open(os.path.join(tests, name), encoding="utf-8").read()
        hits = PLACEHOLDER_RE.findall(text)
        if hits:
            problems.append("P11: tests/%s still holds %d unfilled placeholder(s) (first: %s)"
                            % (name, len(hits), hits[0][:48]))


def check_references(root, body, problems):
    declared = set()
    for match in REF_RE.finditer(body):
        path = match.group(1)
        if "/" not in path:
            continue
        declared.add(path)
        if not os.path.exists(os.path.join(root, path)):
            problems.append("P12: dead reference in SKILL.md — %s" % path)
    declared_names = set(re.findall(r"([A-Za-z0-9_.\-]+\.md)", body))
    for dirpath, dirnames, filenames in os.walk(root):
        if ".git" in dirpath:
            continue
        for name in filenames:
            if not name.endswith((".md", ".py", ".sh", ".js")) or name == "SKILL.md":
                continue
            rel = os.path.relpath(os.path.join(dirpath, name), root).replace(os.sep, "/")
            if rel.startswith("examples/") or rel in CONVENTION_FILES:
                continue
            if rel not in declared and name not in declared_names:
                problems.append("P13: %s is in the package but no document points at it" % rel)


def main(argv):
    if len(argv) != 2:
        die("expected exactly one argument: the skill package directory")
    root = argv[1]
    if not os.path.isdir(root):
        die("%s is not a directory" % root)
    skill_path = os.path.join(root, "SKILL.md")
    if not os.path.isfile(skill_path):
        die("%s has no SKILL.md — nothing to check" % root)
    text = open(skill_path, encoding="utf-8").read()
    keys, body, raw = parse_frontmatter(text)

    problems = []
    check_frontmatter(keys, raw, problems)
    check_body(body, problems)
    check_directories(root, body, problems)
    check_references(root, body, problems)

    if problems:
        print("FAIL — %d Definition-of-Done violation(s) in %s" % (len(problems), root))
        for item in problems:
            print("  - %s" % item)
        sys.exit(1)
    print("PASS — %s satisfies the complex template's Definition of Done" % root)
    sys.exit(0)


if __name__ == "__main__":
    main(sys.argv)
