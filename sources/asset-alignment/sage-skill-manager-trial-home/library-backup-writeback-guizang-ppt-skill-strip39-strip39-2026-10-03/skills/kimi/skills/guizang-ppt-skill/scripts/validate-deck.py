#!/usr/bin/env python3
"""零依赖离线自检（Python 标准库即可，与 scripts/validate-swiss-deck.mjs 的判定等价）。

用法：python3 scripts/validate-deck.py <index.html>
退出码：0=通过；1=存在 findings（findings 逐条带行号输出）；2=用法错误。

判定项（对应 references/checklist.md 的 P0 与版式规范）：
  1. 每张 .slide 必须带 data-layout 属性，且取值不含被禁用的 P23/P24。
  2. data-animate 取值必须命中模板内已有 recipe（hero/cascade/directional/quote/pipeline）。
  3. 字号下限：显式 px 字号不得低于 14px（正文 18 / 注释 16 / meta 14 的硬地板）。
  4. 字重梯队：≤16px 的文本声明不得使用 200/300 字重（"越大越细、越小越粗"硬规则）。
  5. 内容不得含 emoji（P0）。
"""

import re
import sys
from pathlib import Path

FLOOR_PX = 14
SMALL_PX = 16
RECIPES = {"hero", "cascade", "directional", "quote", "pipeline"}
BANNED_LAYOUTS = {"P23", "P24"}
EMOJI = re.compile(
    "[\U0001F300-\U0001FAFF\U0001F000-\U0001F2FF\u2600-\u27BF\u2B00-\u2BFF\uFE0F]"
)


def strip_blocks(html: str):
    """去掉 <style>/<script>/<!-- --> 块（保留行结构，替换为等长空行），供文本类检查。"""
    out = re.sub(r"<(style|script)\b.*?</\1>", lambda m: "\n" * m.group(0).count("\n"), html,
                 flags=re.S | re.I)
    out = re.sub(r"<!--.*?-->", lambda m: "\n" * m.group(0).count("\n"), out, flags=re.S)
    return out


def line_of(text: str, pos: int) -> int:
    return text.count("\n", 0, pos) + 1


def check(html: str):
    findings = []

    def add(line, code, msg):
        findings.append((line, code, msg))

    # 1. data-layout 存在性 + 禁用值
    for m in re.finditer(r'<section[^>]*class="[^"]*\bslide\b[^"]*"[^>]*>', html):
        tag = m.group(0)
        lm = re.search(r'data-layout="([^"]*)"', tag)
        if not lm:
            add(line_of(html, m.start()), "LAYOUT_MISSING", "slide 缺少 data-layout 属性")
        elif lm.group(1).strip() in BANNED_LAYOUTS:
            add(line_of(html, m.start()), "LAYOUT_BANNED",
                f'data-layout="{lm.group(1)}" 为已禁用/未登记版式')

    # 2. data-animate recipe 登记
    for m in re.finditer(r'data-animate="([^"]*)"', html):
        if m.group(1) not in RECIPES:
            add(line_of(html, m.start()), "RECIPE_UNKNOWN",
                f'data-animate="{m.group(1)}" 不在已有 recipe 集 {sorted(RECIPES)}')

    # 3. 字号下限（显式 px）
    for m in re.finditer(r'font-size:\s*([0-9.]+)px', html):
        if float(m.group(1)) < FLOOR_PX:
            add(line_of(html, m.start()), "FONT_FLOOR",
                f"font-size {m.group(1)}px 低于 {FLOOR_PX}px 地板")

    # 4. 字重梯队：同一 CSS 声明块内 ≤16px 配 200/300
    for m in re.finditer(r"\{[^{}]*\}", html):
        block = m.group(0)
        wm = re.search(r'font-weight:\s*(200|300)\b', block)
        fm = re.search(r'font-size:\s*([0-9.]+)px', block)
        if wm and fm and float(fm.group(1)) <= SMALL_PX:
            add(line_of(html, m.start()), "WEIGHT_LADDER",
                f"{fm.group(1)}px 文本使用 font-weight {wm.group(1)}（小字最低 400）")

    # 5. emoji（正文语境）
    text = strip_blocks(html)
    for m in EMOJI.finditer(text):
        add(line_of(text, m.start()), "EMOJI", f"内容含 emoji：{m.group(0)!r}")

    return findings


def main():
    if len(sys.argv) != 2:
        sys.stderr.write("Usage: python3 scripts/validate-deck.py <index.html>\n")
        return 2
    path = Path(sys.argv[1])
    if not path.is_file():
        sys.stderr.write(f"file not found: {path}\n")
        return 2
    html = path.read_text(encoding="utf-8", errors="replace")
    findings = check(html)
    for line, code, msg in findings:
        print(f"{path}:{line}: [{code}] {msg}")
    if findings:
        print(f"FAIL — {len(findings)} finding(s)")
        return 1
    print("PASS — 0 findings (data-layout/recipe/font-floor/weight-ladder/emoji)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
