#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Compute and inject cached formula values into .xlsx worksheets in-place.

Usage:
  tmp/rework_20261216/venv-formulas/bin/python -B \
      scripts/inject_xlsx_formula_cache.py <xlsx_or_tid_dir>...
"""
import math
import os
import posixpath
import re
import shutil
import sys
import zipfile
from datetime import date, datetime
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape

sys.dont_write_bytecode = True

import formulas
import numpy as np
from formulas.tokens.operand import Empty, Error, TokenError, XlError
from openpyxl import load_workbook
from openpyxl.utils.datetime import to_excel

EXCEL_ERRORS = frozenset({
    '#DIV/0!',
    '#VALUE!',
    '#NAME?',
    '#REF!',
    '#NUM!',
    '#N/A',
    '#NULL!',
    '#CALC!',
    '#SPILL!',
    '#GETTING_DATA',
})

_CELL_BLOCK_RE = re.compile(
    r'<((?:[A-Za-z_][\w.-]*:)?)c\b([^>]*)(?<!/)>(.*?)</\1c>',
    re.S,
)
_COORD_ATTR_RE = re.compile(r'\br="([A-Za-z]+\d+)"')
_TYPE_ATTR_RE = re.compile(r'\s+t="[^"]*"')


def _xml_localname(tag):
    return tag.rsplit('}', 1)[-1] if '}' in tag else tag


def _norm_target(target, zip_names):
    cleaned = target.replace('\\', '/')
    if cleaned.startswith('/'):
        norm = posixpath.normpath(cleaned.lstrip('/'))
    else:
        norm = posixpath.normpath(posixpath.join('xl', cleaned))
    if norm not in zip_names and cleaned.lstrip('/') in zip_names:
        return cleaned.lstrip('/')
    return norm


def _extract_scalar(result, label):
    val = result.value if hasattr(result, 'value') else result
    if isinstance(val, np.ndarray):
        if val.size != 1:
            raise ValueError(f'{label}: formula returned non-scalar array of shape {val.shape}')
        val = val.item()
    elif isinstance(val, (list, tuple)):
        while isinstance(val, (list, tuple)):
            if len(val) != 1:
                raise ValueError(f'{label}: formula returned non-scalar sequence of len {len(val)}')
            val = val[0]
    if isinstance(val, np.generic):
        val = val.item()
    return val


def _cache_type_value(v, label):
    if isinstance(v, (XlError, Error, TokenError)):
        raise ValueError(f'{label}: evaluated to Excel error {v}')
    if v is None:
        raise ValueError(f'{label}: evaluated to None')
    if isinstance(v, Empty) or type(v).__name__ == 'Empty':
        return None, '0'
    if isinstance(v, bool):
        return 'b', '1' if v else '0'
    if isinstance(v, int):
        return None, str(v)
    if isinstance(v, float):
        if math.isnan(v) or math.isinf(v):
            raise ValueError(f'{label}: evaluated to non-finite float {v!r}')
        if v == 0.0:
            return None, '0'
        if v.is_integer() and abs(v) < 1e15:
            return None, str(int(v))
        return None, format(v, '.15g')
    if isinstance(v, (datetime, date)):
        serial = to_excel(v)
        if isinstance(serial, float) and serial.is_integer():
            return None, str(int(serial))
        return None, format(serial, '.15g') if isinstance(serial, float) else str(serial)
    s = str(v)
    if s.strip().upper() in EXCEL_ERRORS:
        raise ValueError(f'{label}: evaluated to Excel error {s}')
    return 'str', s


def _lookup_solution(sol_upper, book_name, sheet, coord):
    escaped_sheet = sheet.replace("'", "''")
    candidates = [
        f"'[{book_name}]{sheet}'!{coord}".upper(),
        f"'[{book_name}]{escaped_sheet}'!{coord}".upper(),
        f"[{book_name}]{sheet}!{coord}".upper(),
    ]
    for key in candidates:
        if key in sol_upper:
            return sol_upper[key]
    return None


def _patch_sheet_xml(xml, coord_values, sheet_name):
    """Patch only <c ...> cells in coord_values ({COORD_UPPER: (ctype, value)})."""
    patched_coords = set()

    def _replace_cell(match):
        prefix = match.group(1)
        attrs = match.group(2)
        body = match.group(3)
        cm = _COORD_ATTR_RE.search(attrs)
        if not cm:
            return match.group(0)
        coord_up = cm.group(1).upper()
        cv = coord_values.get(coord_up)
        if cv is None:
            return match.group(0)
        ctype, value = cv
        patched_coords.add(coord_up)

        new_attrs = _TYPE_ATTR_RE.sub('', attrs)
        if ctype:
            new_attrs += f' t="{ctype}"'

        v_pat = re.compile(
            rf'<{re.escape(prefix)}v\b[^>]*>.*?</{re.escape(prefix)}v>'
            rf'|<{re.escape(prefix)}v\b[^>]*/>',
            re.S,
        )
        new_body = v_pat.sub('', body)
        if value == '':
            vxml = f'<{prefix}v/>'
        else:
            vxml = f'<{prefix}v>{escape(value)}</{prefix}v>'

        close_f = f'</{prefix}f>'
        if close_f in new_body:
            new_body = new_body.replace(close_f, close_f + vxml, 1)
        else:
            self_f = re.search(rf'<{re.escape(prefix)}f\b[^>]*/>', new_body)
            if self_f:
                new_body = new_body[:self_f.end()] + vxml + new_body[self_f.end():]
            else:
                new_body = new_body + vxml
        return f'<{prefix}c{new_attrs}>{new_body}</{prefix}c>'

    patched_xml = _CELL_BLOCK_RE.sub(_replace_cell, xml)
    missing = sorted(set(coord_values.keys()) - patched_coords)
    if missing:
        raise RuntimeError(
            f'worksheet {sheet_name!r}: {len(missing)} formula cell(s) not found in XML, '
            f'sample: {missing[:5]}'
        )
    return patched_xml, len(patched_coords)


def _sheet_file_map(data):
    zip_names = set(data.keys())
    wb_xml = ET.fromstring(data['xl/workbook.xml'])
    rel_xml = ET.fromstring(data['xl/_rels/workbook.xml.rels'])
    rels = {}
    for rel in rel_xml:
        if _xml_localname(rel.tag) != 'Relationship':
            continue
        rid = rel.attrib.get('Id')
        target = rel.attrib.get('Target', '')
        if rid and target:
            rels[rid] = _norm_target(target, zip_names)

    sheet_files = {}
    for elem in wb_xml.iter():
        if _xml_localname(elem.tag) != 'sheet':
            continue
        name = elem.attrib.get('name')
        rid = next(
            (v for k, v in elem.attrib.items() if k.endswith('}id') or k == 'id'),
            None,
        )
        if name and rid and rid in rels:
            sheet_files[name] = rels[rid]
    return sheet_files


def inject_workbook(path):
    path = Path(path)
    wb = load_workbook(path, read_only=False, data_only=False)
    formula_cells = []
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.data_type == 'f':
                        formula_cells.append((ws.title, cell.coordinate))
    finally:
        wb.close()

    if not formula_cells:
        return 0, 0

    xl = formulas.ExcelModel().loads(str(path)).finish()
    sol = xl.calculate()
    sol_upper = {str(k).upper(): v for k, v in sol.items()}

    values = {}
    eval_errors = []
    for sheet, coord in formula_cells:
        label = f'{path.name} {sheet}!{coord}'
        res = _lookup_solution(sol_upper, path.name, sheet, coord)
        if res is None:
            eval_errors.append(f'{label}: missing calculated value')
            continue
        try:
            scalar_val = _extract_scalar(res, label)
            values[(sheet, coord.upper())] = _cache_type_value(scalar_val, label)
        except Exception as exc:
            eval_errors.append(str(exc))

    if eval_errors:
        sample = '; '.join(eval_errors[:10])
        more = f' (+{len(eval_errors) - 10} more)' if len(eval_errors) > 10 else ''
        raise RuntimeError(f'{path.name}: {len(eval_errors)} formula evaluation error(s): {sample}{more}')

    with zipfile.ZipFile(path, 'r') as zin:
        entries = [(info, zin.read(info.filename)) for info in zin.infolist()]
    data = {info.filename: buf for info, buf in entries}
    sheet_files = _sheet_file_map(data)

    by_sheet = {}
    for (sheet, coord_up), cv in values.items():
        by_sheet.setdefault(sheet, {})[coord_up] = cv

    patched_total = 0
    for sheet, coord_map in by_sheet.items():
        if sheet not in sheet_files or sheet_files[sheet] not in data:
            raise RuntimeError(f'{path.name}: cannot map worksheet {sheet!r} to XML entry')
        target = sheet_files[sheet]
        xml_text = data[target].decode('utf-8')
        new_xml, count = _patch_sheet_xml(xml_text, coord_map, sheet)
        data[target] = new_xml.encode('utf-8')
        patched_total += count

    tmp_path = path.with_name(path.name + '.tmpcache')
    try:
        with zipfile.ZipFile(tmp_path, 'w') as zout:
            for info, _ in entries:
                zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
                zi.compress_type = info.compress_type
                zi.comment = info.comment
                zi.extra = info.extra
                zi.internal_attr = info.internal_attr
                zi.external_attr = info.external_attr
                zi.create_system = info.create_system
                zi.flag_bits = info.flag_bits
                zout.writestr(zi, data[info.filename])
        shutil.copystat(path, tmp_path)
        os.replace(tmp_path, path)
    except Exception:
        tmp_path.unlink(missing_ok=True)
        raise

    return patched_total, len(formula_cells)


def collect_targets(raw_args):
    targets = []
    seen = set()
    for raw in raw_args:
        p = Path(raw)
        if not p.exists():
            raise FileNotFoundError(f'Path does not exist: {raw}')
        if p.is_dir():
            for subdir in ('attachments', 'deliverables'):
                d = p / subdir
                if not d.is_dir():
                    continue
                for f in sorted(d.glob('*.xlsx')):
                    if f.name.startswith('~$'):
                        continue
                    rp = f.resolve()
                    if rp not in seen:
                        seen.add(rp)
                        targets.append(f)
        elif p.is_file():
            if p.suffix.lower() != '.xlsx':
                raise ValueError(f'Expected .xlsx file or directory, got: {raw}')
            rp = p.resolve()
            if rp not in seen:
                seen.add(rp)
                targets.append(p)
        else:
            raise ValueError(f'Unsupported path: {raw}')
    return targets


def main(argv=None):
    args = sys.argv[1:] if argv is None else argv
    if not args or any(a in ('-h', '--help') for a in args):
        print(
            'Usage: inject_xlsx_formula_cache.py <xlsx_or_tid_dir>...',
            file=sys.stderr,
        )
        return 0 if args else 2

    try:
        targets = collect_targets(args)
    except Exception as exc:
        print(f'ERROR: {exc}', file=sys.stderr)
        return 1

    if not targets:
        print('No .xlsx targets found.')
        return 0

    failures = 0
    for xlsx_path in targets:
        try:
            patched, total = inject_workbook(xlsx_path)
            if total == 0:
                print(f'SKIP  {xlsx_path} (0 formulas)')
            else:
                print(f'OK    {xlsx_path} (patched {patched}/{total} formulas)')
        except Exception as exc:
            failures += 1
            print(f'FAIL  {xlsx_path}: {exc}', file=sys.stderr)

    return 1 if failures else 0


if __name__ == '__main__':
    sys.exit(main())
