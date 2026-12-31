#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Backfill P2 platform metadata into answers/<tid>/tmp/spec.json and rebuild + QA.

Usage:
  python3 -B scripts/backfill_p2_meta.py <tid> --meta-json <file_or_inline_json> [--dry-run]
"""
import argparse
import json
import os
import re
import subprocess
import sys
from pathlib import Path

sys.dont_write_bytecode = True

REPO_ROOT = Path(__file__).resolve().parent.parent
TEMPLATE_DIR = REPO_ROOT / 'tmp' / 'package_template'
BUILD_SCRIPT = TEMPLATE_DIR / 'build_form_assets.py'
QA_SCRIPT = REPO_ROOT / 'tmp' / 'qa_package.py'

sys.path.insert(0, str(TEMPLATE_DIR))
from build_form_assets import compose_ability  # noqa: E402


def _resolve_pkg_dir(tid_arg):
    p = Path(tid_arg)
    if p.is_dir() and (p / 'tmp' / 'spec.json').is_file():
        return p.resolve(), p.resolve().name
    pkg = (REPO_ROOT / 'answers' / tid_arg.strip('/')).resolve()
    return pkg, pkg.name


def _load_meta_json(raw):
    text = raw.strip()
    candidate = Path(raw)
    if candidate.is_file():
        try:
            data = json.loads(candidate.read_text(encoding='utf-8'))
        except Exception as exc:
            raise ValueError(f'Failed to parse JSON file {raw}: {exc}') from exc
    else:
        try:
            data = json.loads(text)
        except Exception as exc:
            if not text.startswith('{'):
                raise ValueError(f'--meta-json file not found and not valid JSON: {raw}') from exc
            raise ValueError(f'Failed to parse inline --meta-json: {exc}') from exc
    if not isinstance(data, dict):
        raise ValueError('--meta-json must decode to a JSON object')
    return data


def _validate_picks(picks, n_opts=None):
    if not isinstance(picks, list):
        raise ValueError('ability_pick must be a list of integers')
    out = []
    seen = set()
    for item in picks:
        if not isinstance(item, int) or isinstance(item, bool):
            raise ValueError(f'ability_pick element must be int, got {item!r}')
        if item < 0 or (n_opts is not None and item >= n_opts):
            raise ValueError(f'ability_pick index out of range: {item} (options={n_opts})')
        if item in seen:
            raise ValueError(f'duplicate index in ability_pick: {item}')
        seen.add(item)
        out.append(item)
    return out


def _normalize_meta(meta):
    skill_desc = meta.get('skill_desc')
    if not isinstance(skill_desc, str) or not skill_desc.strip():
        raise ValueError('skill_desc must be a non-empty string')
    skill_desc = skill_desc.strip()

    roles_raw = meta.get('roles')
    if isinstance(roles_raw, list):
        cleaned_roles = []
        for item in roles_raw:
            if not isinstance(item, str) or not item.strip():
                raise ValueError('roles list must contain only non-empty strings')
            cleaned_roles.append(item.strip())
        if not cleaned_roles:
            raise ValueError('roles list must not be empty')
        roles = '、'.join(cleaned_roles)
    elif isinstance(roles_raw, str) and roles_raw.strip():
        roles = roles_raw.strip()
    else:
        raise ValueError('roles must be a non-empty string or list of strings')

    raw_opts = meta.get('ability_options')
    has_opts = (
        (isinstance(raw_opts, list) and len(raw_opts) > 0)
        or (isinstance(raw_opts, str) and bool(raw_opts.strip()))
    )
    raw_ability = meta.get('ability')
    has_ability = isinstance(raw_ability, str) and bool(raw_ability.strip())

    if has_opts:
        if isinstance(raw_opts, list):
            opts_list = []
            for item in raw_opts:
                if not isinstance(item, str) or not item.strip():
                    raise ValueError('ability_options list must contain only non-empty strings')
                opts_list.append(item.strip())
        elif isinstance(raw_opts, str):
            opts_list = [x.strip() for x in raw_opts.split('|||') if x.strip()]
            if not opts_list:
                raise ValueError('ability_options string has no valid options')
        else:
            raise ValueError('ability_options must be a list or " ||| "-delimited string')

        opts_str = ' ||| '.join(opts_list)
        if 'ability_pick' in meta and meta['ability_pick'] is not None:
            picks = _validate_picks(meta['ability_pick'], n_opts=len(opts_list))
            if not picks:
                raise ValueError('ability_pick must not be empty when ability_options is provided')
        else:
            picks = list(range(len(opts_list)))

        probe = {'ability_options': opts_str, 'ability_pick': picks}
        composed = compose_ability(probe)
        if has_ability and raw_ability.strip() != composed:
            raise ValueError(
                'Provide either ability_options (+ ability_pick) OR verbatim ability, '
                f'not conflicting values (composed={composed!r}, ability={raw_ability.strip()!r})'
            )
        return {
            'meta_hit': True,
            'skill_desc': skill_desc,
            'roles': roles,
            'ability_options': opts_str,
            'ability_pick': picks,
            'ability': composed,
        }

    if has_ability:
        ability_str = raw_ability.strip()
        suffixes = re.findall(r'\[(\d+)/(\d+)\]', ability_str)
        if len(suffixes) != 1 or not re.search(r'\[\d+/\d+\]\s*$', ability_str):
            raise ValueError(
                f'verbatim ability must contain exactly one trailing [n/m] suffix: {ability_str!r}'
            )
        n_sel, m_tot = int(suffixes[0][0]), int(suffixes[0][1])
        if m_tot <= 0 or n_sel < 0 or n_sel > m_tot:
            raise ValueError(f'verbatim ability suffix [{n_sel}/{m_tot}] is invalid')
        picks = []
        if 'ability_pick' in meta and meta['ability_pick'] is not None:
            picks = _validate_picks(meta['ability_pick'], n_opts=None)
        return {
            'meta_hit': True,
            'skill_desc': skill_desc,
            'roles': roles,
            'ability_options': '',
            'ability_pick': picks,
            'ability': ability_str,
        }

    raise ValueError(
        'meta JSON must provide either ability_options (+ optional ability_pick) '
        'or verbatim ability ending with [n/m]'
    )


def _atomic_write_json(path, obj):
    tmp = path.with_name(path.name + '.tmp')
    try:
        tmp.write_text(json.dumps(obj, ensure_ascii=False, indent=1) + '\n', encoding='utf-8')
        os.replace(tmp, path)
    except Exception:
        tmp.unlink(missing_ok=True)
        raise


def main(argv=None):
    parser = argparse.ArgumentParser(
        description='Backfill platform P2 metadata into answers/<tid>/tmp/spec.json and verify QA.'
    )
    parser.add_argument('tid', help='Task ID (or answers/<tid> path)')
    parser.add_argument('--meta-json', required=True, help='Path to JSON file or inline JSON string')
    parser.add_argument('--dry-run', action='store_true', help='Validate and preview without writing')
    args = parser.parse_args(argv)

    pkg_dir, tid = _resolve_pkg_dir(args.tid)
    spec_path = pkg_dir / 'tmp' / 'spec.json'
    if not spec_path.is_file():
        print(f'ERROR: spec.json not found: {spec_path}', file=sys.stderr)
        return 1

    try:
        spec = json.loads(spec_path.read_text(encoding='utf-8'))
        if spec.get('tid') != tid:
            raise ValueError(f'spec.json tid={spec.get("tid")!r} != {tid!r}')
        meta_raw = _load_meta_json(args.meta_json)
        patch = _normalize_meta(meta_raw)
    except Exception as exc:
        print(f'ERROR: {exc}', file=sys.stderr)
        return 1

    updated = dict(spec)
    updated.update(patch)
    preview_ability = compose_ability(updated)

    if args.dry_run:
        print(f'[DRY-RUN] tid={tid}')
        print(f'  skill_desc: {updated["skill_desc"]}')
        print(f'  roles: {updated["roles"]}')
        print(f'  ability_options: {updated["ability_options"]}')
        print(f'  ability_pick: {updated["ability_pick"]}')
        print(f'  compose_ability: {preview_ability}')
        return 0

    _atomic_write_json(spec_path, updated)

    build_res = subprocess.run(
        [sys.executable, '-B', str(BUILD_SCRIPT), str(spec_path)],
        cwd=str(REPO_ROOT),
    )
    if build_res.returncode != 0:
        print(f'ERROR: build_form_assets.py failed with exit code {build_res.returncode}', file=sys.stderr)
        return build_res.returncode

    qa_res = subprocess.run(
        [sys.executable, '-B', str(QA_SCRIPT), str(pkg_dir)],
        cwd=str(REPO_ROOT),
    )
    if qa_res.returncode != 0:
        print(f'ERROR: qa_package.py failed with exit code {qa_res.returncode}', file=sys.stderr)
        return qa_res.returncode

    return 0


if __name__ == '__main__':
    sys.exit(main())
