"""Read-only, four-layer workbook comparison used by quality_gate and regression tests.

Coordinates are never treated as entity identity.  Raw values remain available beside
normalised representations; a FLOAT_TAIL_CANDIDATE is only a technical classification.
"""
from __future__ import annotations

from collections import Counter, deque
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
import re
from typing import Any, Iterable

from openpyxl import load_workbook
from openpyxl.formula import Tokenizer
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries

CODE_HEADERS = {'代码', '股票代码', '证券代码', '公司代码'}
NAME_HEADERS = ('股票简称', '公司简称', '证券简称', '公司名称', '上市公司', '名称')
EVENT_HEADERS = ('交易标的', '标的资产', '标的名称', '交易对方', '事项', '事件', '交易类型', '项目类型')
DATE_HEADERS = ('首次披露日期', '首次公告日期', '披露日期', '公告日期', '事件日期', '日期', '会议日期')
FORMULA_ERRORS = {'#REF!', '#VALUE!', '#DIV/0!', '#NAME?', '#N/A', '#NUM!', '#NULL!'}
DYNAMIC_FUNCTIONS = ('INDIRECT', 'OFFSET')


def normalize_cell_value(value: Any) -> Any:
    """Normalise storage, not meaning. ArrayFormula keeps ref and text as a tuple."""
    if value is None:
        return ''
    if hasattr(value, 'text') and hasattr(value, 'ref'):
        return ('ARRAY', str(value.ref), str(value.text))
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    if isinstance(value, str):
        return value.replace('\xa0', ' ').strip()
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value))
    return str(value)


def formula_text(value: Any) -> Any:
    """Compare ArrayFormula by text while retaining its storage representation elsewhere."""
    return value.text if hasattr(value, 'text') and hasattr(value, 'ref') else value


def is_formula(value: Any) -> bool:
    value = formula_text(value)
    return isinstance(value, str) and value.startswith('=')


def display_value(value: Any) -> str:
    return str(normalize_cell_value(value))


def grid(ws) -> dict[tuple[int, int], Any]:
    """Non-empty coordinate/value grid; works for read_only EmptyCell too."""
    out = {}
    for r, row in enumerate(ws.iter_rows(), 1):
        for c, cell in enumerate(row, 1):
            if normalize_cell_value(cell.value) != '':
                out[(r, c)] = cell.value
    return out


def numeric_value(value: Any) -> Decimal | None:
    value = formula_text(value)
    if isinstance(value, bool) or value is None or is_formula(value):
        return None
    if isinstance(value, (int, float, Decimal)):
        return Decimal(str(value))
    if not isinstance(value, str):
        return None
    s = value.strip().replace(',', '').replace('，', '')
    negative = s.startswith('(') and s.endswith(')')
    if negative:
        s = s[1:-1]
    if not re.fullmatch(r'[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?', s):
        return None
    try:
        n = Decimal(s)
        return -n if negative else n
    except InvalidOperation:
        return None


def numeric_representation_difference(a: Any, b: Any) -> bool:
    na, nb = numeric_value(a), numeric_value(b)
    return (normalize_cell_value(a) != normalize_cell_value(b)
            and na is not None and nb is not None and na == nb
            and not (isinstance(a, (int, float, Decimal)) and isinstance(b, (int, float, Decimal))))


def float_tail_candidate(a: Any, b: Any, threshold: Decimal = Decimal('1e-13')) -> bool:
    """Name a candidate only; never assert business equality or round the source values."""
    na, nb = numeric_value(a), numeric_value(b)
    if na is None or nb is None or na == nb:
        return False
    scale = max(abs(na), abs(nb), Decimal(1))
    return abs(na - nb) / scale <= threshold


def normalize_code(value: Any) -> str:
    if value is None:
        return ''
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    s = str(value).strip().upper().replace(' ', '')
    m = re.fullmatch(r'(\d{1,6})(?:\.(?:SH|SZ|BJ))?', s)
    return m.group(1).zfill(6) if m else s


def normalize_company(value: Any) -> str:
    s = re.sub(r'\s+', '', str(value or '')).replace('　', '')
    return re.sub(r'^\*?ST', '', s, flags=re.I)


def normalize_date(value: Any) -> str:
    """Strict, explicit formats only. Ambiguous/malformed text is preserved."""
    if isinstance(value, (datetime, date)):
        return value.strftime('%Y-%m-%d')
    if not isinstance(value, str):
        return ''
    s = value.strip()
    for fmt in ('%Y-%m-%d', '%Y/%m/%d', '%Y.%m.%d', '%Y年%m月%d日'):
        try:
            return datetime.strptime(s, fmt).strftime('%Y-%m-%d')
        except ValueError:
            pass
    m = re.fullmatch(r'(20\d{2})[-/.](\d{1,2})[-/.](\d{1,2})', s)
    if m:
        try:
            return date(*map(int, m.groups())).isoformat()
        except ValueError:
            return s
    return s


def _headers(ws, header_row: int = 1) -> dict[str, int]:
    out = {}
    for c, cell in enumerate(next(ws.iter_rows(min_row=header_row, max_row=header_row), ()), 1):
        text = str(cell.value or '').strip()
        if text and text not in out:
            out[text] = c
    return out


def _first_column(headers: dict[str, int], candidates: Iterable[str]) -> int | None:
    return next((headers[x] for x in candidates if x in headers), None)


def read_entity_rows(ws, header_row: int = 1) -> dict[str, Any]:
    """Read the entity block below a header, allowing title/instruction rows.

    Broker/adviser rankings are deliberately not company-entity rows.  In particular,
    a cell containing “上市公司” in narrative text is not a company-name header.
    Parallel blocks are not stitched together: only the first strong name/code column
    is used, so adviser names cannot become listed-company identities.
    """
    def inspect(row_number: int) -> dict[str, Any]:
        headers = _headers(ws, row_number)
        code_col = _first_column(headers, CODE_HEADERS)
        name_col = _first_column(headers, NAME_HEADERS)
        # Generic labels are accepted only beside a real security-code column.
        if name_col and not code_col:
            selected = next((x for x in NAME_HEADERS if headers.get(x) == name_col), None)
            if selected in ('名称', '上市公司'):
                name_col = None
        event_col = _first_column(headers, EVENT_HEADERS)
        date_col = _first_column(headers, DATE_HEADERS)
        rows = []
        if code_col or name_col:
            for r, row in enumerate(ws.iter_rows(min_row=row_number + 1), row_number + 1):
                code = normalize_code(row[code_col - 1].value) if code_col and len(row) >= code_col else ''
                company = normalize_company(row[name_col - 1].value) if name_col and len(row) >= name_col else ''
                if not code and not company:
                    continue
                event = normalize_cell_value(row[event_col - 1].value) if event_col and len(row) >= event_col else ''
                day = normalize_date(row[date_col - 1].value) if date_col and len(row) >= date_col else ''
                rows.append({'row': r, 'code': code, 'company': company,
                             'event': str(event), 'date': day})
        return {'headers': headers, 'header_row': row_number, 'code_col': code_col,
                'name_col': name_col, 'event_col': event_col, 'date_col': date_col, 'rows': rows}

    first = None
    # Forty rows covers the real summary sheets without turning narrative prose into
    # a header.  The first populated entity block wins over an empty parallel summary.
    for row_number in range(header_row, header_row + 40):
        table = inspect(row_number)
        if table['code_col'] or table['name_col']:
            if first is None:
                first = table
            if table['rows']:
                return table
    return first or inspect(header_row)


def entity_key(row: dict[str, Any]) -> tuple[str, str, str]:
    """Code + entity + event. Duplicate keys stay visible and are never silently merged."""
    event = row['event'] or row['date']
    return row['code'], row['company'], event


def compare_entity_rows(reference_ws, current_ws, header_row: int = 1) -> dict[str, Any]:
    rt, ct = read_entity_rows(reference_ws, header_row), read_entity_rows(current_ws, header_row)
    if not rt['rows'] and not ct['rows']:
        return {'key_type': 'NO_ENTITY_HEADER', 'entity_mismatch': [], 'row_missing': [],
                'row_extra': [], 'row_moved': [], 'duplicate_keys': [],
                'missing_required_fields': [], 'missing_columns': [],
                'reference_header_row': rt['header_row'], 'current_header_row': ct['header_row'],
                'reference_headers': rt['headers'], 'current_headers': ct['headers'],
                'reference_rows': 0, 'current_rows': 0}
    def collect(rows):
        out = {}
        duplicates = []
        for row in rows:
            key = entity_key(row)
            if key in out:
                duplicates.append({'key': list(key), 'rows': [out[key]['row'], row['row']]})
            else:
                out[key] = row
        return out, duplicates
    rr, rd = collect(rt['rows'])
    cr, cd = collect(ct['rows'])
    missing = [{'key': list(k), 'reference_row': rr[k]['row']} for k in sorted(rr.keys() - cr.keys())]
    extra = [{'key': list(k), 'current_row': cr[k]['row']} for k in sorted(cr.keys() - rr.keys())]
    moved = [{'key': list(k), 'reference_row': rr[k]['row'], 'current_row': cr[k]['row']}
             for k in sorted(rr.keys() & cr.keys()) if rr[k]['row'] != cr[k]['row']]
    mismatch = []
    ref_by_row = {x['row']: x for x in rt['rows']}
    for row in ct['rows']:
        other = ref_by_row.get(row['row'])
        # A key matched elsewhere is a move, not an entity replacement.
        if (other and entity_key(row) not in rr
                and (row['code'] != other['code'] or row['company'] != other['company'])):
            mismatch.append({'type': 'ENTITY_MISMATCH', 'row': row['row'],
                             'reference': other, 'current': row})
    missing_columns = [title for title in rt['headers'] if title not in ct['headers']]
    required = []
    # Reference-populated fields define this row's completeness contract.
    for key in sorted(rr.keys() & cr.keys()):
        a, b = rr[key]['row'], cr[key]['row']
        for title, col in rt['headers'].items():
            if col not in ct['headers'].values():
                continue
            av = reference_ws.cell(a, col).value
            bv = current_ws.cell(b, col).value
            if normalize_cell_value(av) != '' and normalize_cell_value(bv) == '':
                required.append({'key': list(key), 'reference_row': a, 'current_row': b,
                                 'field': title, 'cell': f'{get_column_letter(col)}{b}'})
    return {'key_type': 'CODE+ENTITY+EVENT', 'entity_mismatch': mismatch,
            'row_missing': missing, 'row_extra': extra, 'row_moved': moved,
            'duplicate_keys': rd + cd, 'missing_required_fields': required,
            'missing_columns': missing_columns,
            'reference_header_row': rt['header_row'], 'current_header_row': ct['header_row'],
            'reference_headers': rt['headers'], 'current_headers': ct['headers'],
            'reference_rows': len(rt['rows']), 'current_rows': len(ct['rows'])}


def cross_sheet_migration_candidates(sheet_entities: dict[str, dict[str, Any]],
                                     row_reports: dict[str, dict[str, Any]]) -> list[dict[str, Any]]:
    current_by_code = {}
    for sheet, table in sheet_entities.items():
        for row in table['rows']:
            if row['code']:
                current_by_code.setdefault(row['code'], []).append({'sheet': sheet, **row})
    out = []
    for source_sheet, report in row_reports.items():
        for missing in report.get('row_missing', []):
            code = missing['key'][0]
            candidates = current_by_code.get(code, [])
            if candidates:
                out.append({'type': 'CROSS_SHEET_MIGRATION_CANDIDATE',
                            'source_sheet': source_sheet, 'key': missing['key'],
                            'current_candidates': candidates})
    return out


def split_sheet(reference: str, current: str) -> tuple[str, str]:
    if '!' not in reference:
        return current, reference
    sheet, area = reference.rsplit('!', 1)
    return sheet.strip("'").replace("''", "'"), area


def formula_references(formula: Any, current_sheet: str) -> tuple[list[dict[str, str]], list[str]]:
    if not is_formula(formula):
        return [], []
    records, limits = {}, []
    upper = str(formula_text(formula)).upper()
    for fn in DYNAMIC_FUNCTIONS:
        if re.search(r'\b' + fn + r'\s*\(', upper):
            limits.append(fn + '动态引用未静态展开')
    if '_XLFN.' in upper:
        limits.append('含_xlfn函数，缓存值不由openpyxl计算')
    try:
        tokens = Tokenizer(formula_text(formula)).items
    except Exception:
        return [], ['公式分词失败']
    for token in tokens:
        if token.type != 'OPERAND' or token.subtype != 'RANGE':
            continue
        value = token.value
        if '[' in value:
            limits.append('外部工作簿引用：' + value)
            continue
        sheet, area = split_sheet(value, current_sheet)
        if not re.search(r'(?:\$?[A-Z]{1,3}\$?\d+|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)$', area):
            continue
        records[(sheet, area)] = {'sheet': sheet, 'range': area}
    return sorted(records.values(), key=lambda x: (x['sheet'], x['range'])), sorted(set(limits))


def reference_coordinates(workbook, reference: dict[str, str], max_area: int = 200000):
    sheet = reference['sheet']
    if sheet not in workbook.sheetnames:
        return [], ['工作表不存在：' + sheet]
    ws = workbook[sheet]
    area = reference['range'].replace('$', '')
    try:
        minc, minr, maxc, maxr = range_boundaries(area)
    except ValueError:
        return [], ['无效区域：' + sheet + '!' + area]
    minr, minc = minr or 1, minc or 1
    maxr, maxc = maxr or ws.max_row, maxc or ws.max_column
    if (maxr - minr + 1) * (maxc - minc + 1) > max_area:
        return [], ['区域超过扫描上限：' + sheet + '!' + area]
    coords = []
    for row in ws.iter_rows(min_row=minr, max_row=maxr, min_col=minc, max_col=maxc):
        for cell in row:
            if normalize_cell_value(cell.value) != '':
                coords.append(cell.coordinate)
    return coords, []


def trace_cache_difference(reference_formula, current_formula, reference_values, current_values,
                           sheet: str, coordinate: str, max_visit: int = 50000) -> dict[str, Any]:
    """Recursively follow only differences capable of explaining the root cache difference."""
    start = (sheet, coordinate)
    queue, seen = deque([(start, [start])]), {start}
    terminal_raw, formula_diff, cached_diff, errors, limits = [], [], [], [], []
    truncated, edges = False, 0
    while queue:
        (sh, coord), path = queue.popleft()
        rf, of = reference_formula[sh][coord].value, current_formula[sh][coord].value
        rc, oc = reference_values[sh][coord].value, current_values[sh][coord].value
        if rc in FORMULA_ERRORS or oc in FORMULA_ERRORS:
            errors.append({'cell': f'{sh}!{coord}', 'reference': display_value(rc), 'current': display_value(oc)})
        if normalize_cell_value(formula_text(rf)) != normalize_cell_value(formula_text(of)):
            item = {'cell': f'{sh}!{coord}', 'reference': display_value(rf), 'current': display_value(of),
                    'path': [f'{a}!{b}' for a, b in path]}
            (formula_diff if is_formula(rf) or is_formula(of) else terminal_raw).append(item)
            continue
        if not is_formula(rf):
            if normalize_cell_value(rc) != normalize_cell_value(oc):
                terminal_raw.append({'cell': f'{sh}!{coord}', 'reference': display_value(rc),
                                     'current': display_value(oc), 'path': [f'{a}!{b}' for a, b in path]})
            continue
        if normalize_cell_value(rc) == normalize_cell_value(oc):
            continue
        cached_diff.append({'cell': f'{sh}!{coord}', 'reference': display_value(rc),
                            'current': display_value(oc), 'path': [f'{a}!{b}' for a, b in path]})
        refs, lim = formula_references(formula_text(rf), sh)
        limits.extend(lim)
        for ref in refs:
            coords, lim = reference_coordinates(reference_formula, ref)
            limits.extend(lim)
            for child in coords:
                key = (ref['sheet'], child)
                edges += 1
                if key in seen:
                    continue
                seen.add(key)
                if len(seen) > max_visit:
                    truncated, queue = True, deque()
                    break
                cf, co = reference_formula[key[0]][key[1]].value, current_formula[key[0]][key[1]].value
                cc, oc2 = reference_values[key[0]][key[1]].value, current_values[key[0]][key[1]].value
                if normalize_cell_value(cf) != normalize_cell_value(co) or normalize_cell_value(cc) != normalize_cell_value(oc2):
                    queue.append((key, path + [key]))
    if terminal_raw:
        kind = '上游输入不同'
    elif formula_diff:
        kind = '上游公式不同'
    elif limits or truncated or errors:
        kind = '证据未齐'
    elif cached_diff:
        kind = '同公式依赖缓存一致但根缓存不同' if len(cached_diff) == 1 else '上游同公式缓存不同'
    else:
        kind = '证据未齐'
    return {'attribution': kind, 'visited_formula_or_value_cells': len(seen),
            'dependency_edges_examined': edges, 'cache_differences': cached_diff[:30],
            'cache_difference_count': len(cached_diff), 'terminal_input_differences': terminal_raw[:30],
            'terminal_input_difference_count': len(terminal_raw),
            'upstream_formula_differences': formula_diff[:30],
            'upstream_formula_difference_count': len(formula_diff), 'error_values': errors[:30],
            'evaluation_limits': sorted(set(limits)), 'trace_truncated': truncated}


def compare_workbooks(reference_path: str, current_path: str, trace_cache: bool = True,
                      max_visit: int = 50000) -> dict[str, Any]:
    """Compare all common sheets, including NO_HEADER sheets, without saving either workbook."""
    wf = load_workbook(reference_path, data_only=False)
    of = load_workbook(current_path, data_only=False)
    vf = load_workbook(reference_path, data_only=True)
    vo = load_workbook(current_path, data_only=True)
    try:
        result = {'reference': str(reference_path), 'current': str(current_path),
                  'structure': {'reference_sheets': wf.sheetnames, 'current_sheets': of.sheetnames,
                                'missing_sheets': sorted(set(wf.sheetnames) - set(of.sheetnames)),
                                'extra_sheets': sorted(set(of.sheetnames) - set(wf.sheetnames))},
                  'sheets': {}, 'no_entity_header_inventory': [],
                  'business_classification': '证据未齐',
                  'evidence': [], 'evidence_date': None, 'reviewer': None}
        entities, row_reports = {}, {}
        for name in wf.sheetnames:
            if name not in of.sheetnames:
                continue
            sr, so, vr, value_sheet = wf[name], of[name], vf[name], vo[name]
            gr, go = grid(sr), grid(so)
            s = Counter()
            s.update(raw_union=0, raw_both=0, raw_equal=0, raw_diff=0,
                     array_formula_representation_diff=0, numeric_representation_diff=0,
                     cache_comparable=0, cache_equal=0, cache_diff=0,
                     formula_cache_missing_reference=0, formula_cache_missing_current=0)
            formula_items, cache_items, traces = [], [], []
            for key in sorted(set(gr) | set(go)):
                r, o = gr.get(key), go.get(key)
                s['raw_union'] += 1
                if r is not None and o is not None:
                    s['raw_both'] += 1
                    if normalize_cell_value(r) == normalize_cell_value(o):
                        s['raw_equal'] += 1
                    else:
                        s['raw_diff'] += 1
                        if normalize_cell_value(formula_text(r)) == normalize_cell_value(formula_text(o)):
                            s['array_formula_representation_diff'] += 1
                        if numeric_representation_difference(r, o):
                            s['numeric_representation_diff'] += 1
                        if len(formula_items) < 10000:
                            formula_items.append({'cell': f'{get_column_letter(key[1])}{key[0]}',
                                                  'reference': display_value(r), 'current': display_value(o)})
                elif r is not None:
                    s['only_reference'] += 1
                else:
                    s['only_current'] += 1
                cr, co = sr.cell(*key), so.cell(*key)
                if is_formula(cr.value) and vr.cell(*key).value is None:
                    s['formula_cache_missing_reference'] += 1
                if is_formula(co.value) and value_sheet.cell(*key).value is None:
                    s['formula_cache_missing_current'] += 1
                a, b = vr.cell(*key).value, value_sheet.cell(*key).value
                if normalize_cell_value(a) != '' and normalize_cell_value(b) != '':
                    s['cache_comparable'] += 1
                    if normalize_cell_value(a) == normalize_cell_value(b):
                        s['cache_equal'] += 1
                    else:
                        s['cache_diff'] += 1
                        if float_tail_candidate(a, b):
                            s['float_tail_candidates'] += 1
                            category = 'FLOAT_TAIL_CANDIDATE'
                        if normalize_cell_value(formula_text(cr.value)) == normalize_cell_value(formula_text(co.value)):
                            s['same_formula_cache_diff'] += 1
                            category = category if category == 'FLOAT_TAIL_CANDIDATE' else 'CACHE_OR_UPSTREAM_DIFF'
                        else:
                            s['different_formula_cache_diff'] += 1
                            category = 'FORMULA_OR_VALUE_DIFF'
                        coord = f'{get_column_letter(key[1])}{key[0]}'
                        item = {'cell': coord, 'reference': display_value(a), 'current': display_value(b),
                                'reference_formula': display_value(cr.value), 'current_formula': display_value(co.value),
                                'category': category}
                        if len(cache_items) < 10000:
                            cache_items.append(item)
                        same_formula = normalize_cell_value(formula_text(cr.value)) == normalize_cell_value(formula_text(co.value))
                        if trace_cache and (category == 'CACHE_OR_UPSTREAM_DIFF' or
                                            (category == 'FLOAT_TAIL_CANDIDATE' and is_formula(cr.value) and same_formula)):
                            traces.append({'cell': coord, **trace_cache_difference(
                                wf, of, vf, vo, name, coord, max_visit=max_visit)})
            # Backward-compatible aliases used by the 46-period audit artifacts.
            s['union'], s['both'] = s['raw_union'], s['raw_both']
            s['formula_equal'] = s['raw_both'] - s['raw_diff'] + s['array_formula_representation_diff']
            s['formula_diff'] = s['raw_diff'] - s['array_formula_representation_diff']
            s['only_ref'], s['only_our'] = s['only_reference'], s['only_current']
            table = read_entity_rows(sr)
            row_report = compare_entity_rows(sr, so)
            entities[name], row_reports[name] = table, row_report
            s['row_missing'], s['row_extra'] = len(row_report['row_missing']), len(row_report['row_extra'])
            s['row_moved'] = len(row_report['row_moved'])
            s['missing_required_fields'] = len(row_report['missing_required_fields'])
            s['entity_mismatch'] = len(row_report['entity_mismatch'])
            s['raw_rate_both'] = s['raw_equal'] / s['raw_both'] if s['raw_both'] else None
            s['cache_rate_both'] = s['cache_equal'] / s['cache_comparable'] if s['cache_comparable'] else None
            result['sheets'][name] = {**dict(s), 'key_type': row_report['key_type'],
                                      'header_row': row_report['reference_header_row'],
                                      'current_header_row': row_report['current_header_row'],
                                      'headers': row_report['reference_headers'],
                                      'current_headers': row_report['current_headers'],
                                      'rows': row_report['reference_rows'],
                                      'current_rows': row_report['current_rows'],
                                      'formula_items': formula_items, 'cache_items': cache_items,
                                      'cache_attribution': traces, 'row_contract': row_report}
            if row_report['key_type'] == 'NO_ENTITY_HEADER':
                result['no_entity_header_inventory'].append({
                    'sheet': name, 'header_row': row_report['reference_header_row'],
                    'current_header_row': row_report['current_header_row'],
                    'headers': row_report['reference_headers'],
                    'current_headers': row_report['current_headers'],
                    'rows': 0, 'current_rows': 0, 'key_type': row_report['key_type']})
        result['cross_sheet_migration_candidates'] = cross_sheet_migration_candidates(entities, row_reports)
        total = Counter()
        # Header locations and entity row counts are structural metadata, not
        # additive business differences; retain them per sheet and in inventory.
        structural_integers = {'header_row', 'current_header_row', 'rows', 'current_rows'}
        for sheet in result['sheets'].values():
            for key, value in sheet.items():
                if type(value) is int and key not in structural_integers:
                    total[key] += value
        # key_type is categorical metadata, not a numeric count to concatenate.
        # Keep the full no-entity census separate from the clean-cache subset.
        # The ten-sheet historical diagnostic fixture is asserted separately in
        # test_formula_cache_gate.py; it is not the clean-cache count.
        no_entity = [sheet for sheet in result['sheets'].values()
                     if sheet['key_type'] == 'NO_ENTITY_HEADER']
        clean_diagnostic = [sheet for sheet in no_entity
                            if sheet['raw_union'] == sheet['raw_both']
                            and sheet['raw_diff'] == 0
                            and sheet['array_formula_representation_diff'] == 0
                            and sheet['cache_diff'] == 0]
        result['no_entity_header_clean_reference_sheets'] = [
            name for name, sheet in result['sheets'].items()
            if sheet['key_type'] == 'NO_ENTITY_HEADER'
            and sheet['raw_union'] == sheet['raw_both']
            and sheet['raw_diff'] == 0
            and sheet['array_formula_representation_diff'] == 0
            and sheet['cache_diff'] == 0]
        total['no_entity_header_sheets'] = len(clean_diagnostic)
        total['no_entity_header_all_sheets'] = len(no_entity)
        total['raw_rate_both'] = total['raw_equal'] / total['raw_both'] if total['raw_both'] else None
        total['cache_rate_both'] = total['cache_equal'] / total['cache_comparable'] if total['cache_comparable'] else None
        total['row_gap'] = [total['row_missing'], total['row_extra']]
        result['totals'] = dict(total)
        return result
    finally:
        for workbook in (wf, of, vf, vo):
            workbook.close()
