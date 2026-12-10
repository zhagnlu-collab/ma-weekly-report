#!/usr/bin/env python3
"""自动质量门禁：硬门禁失败即阻断发布；软门禁不足不阻断出件，但强制标注状态。

硬门禁保证"结构完整、文件可用、原件未改、无重复"；
软门禁反映"来源覆盖、结论性待核、PDF 版式"等无法由脚本单方面宣称通过的事项。
"""
from __future__ import annotations

import argparse
import hashlib
import json
import re
import shutil
import sys
from pathlib import Path
from zipfile import ZipFile

import openpyxl

REQUIRED = {f'xlsx_{i}' for i in range(14) if i != 5} | {'weekly_docx', 'dynamic_docx', 'market_ppt'}
NATIVE = ('.xlsx', '.xlsm', '.docx', '.pptx')


def role(name: str) -> str | None:
    low = name.lower()
    if name.startswith('并购重组市场周报') and low.endswith('.pptx'):
        return 'market_ppt'
    if name.startswith('A股市场并购重组动态') and low.endswith('.docx'):
        return 'dynamic_docx'
    m = re.match(r'^(\d+)、', name)
    if m:
        if low.endswith(('.xlsx', '.xlsm')):
            return 'xlsx_' + m.group(1)
        if low.endswith('.docx') and m.group(1) == '5':
            return 'weekly_docx'
    return None


def sha(p: Path) -> str:
    return hashlib.sha256(p.read_bytes()).hexdigest()


def jload(p: Path, default=None):
    if not p.is_file():
        return default
    try:
        return json.loads(p.read_text(encoding='utf-8'))
    except (ValueError, OSError):
        return default


FORMULA_ERRORS = ('#REF!', '#VALUE!', '#DIV/0!', '#NAME?', '#N/A', '#NUM!', '#NULL!')


def formula_fingerprint(xlsx_files: list[Path]) -> tuple[set[str], set[str], list[str], dict]:
    """对照公式层与缓存层，返回（错误值键，缺缓存键，扫描异常，逐表缓存统计）。

    键按「文件角色/工作表名/单元格坐标」归一化，跨期文件名不同也能比较。
    现场上期人工成果本身就含 #N/A 等 VLOOKUP 无匹配的缓存值，因此绝对
    「零错误」不是合理硬门禁；真正要阻断的是**本期新增**的错误值。

    逐表统计 stats 记 {表键: {'formula': n, 'cached': m}}，用于 D1 缓存率断言：
    45 期「8号/2025年首次披露>>>」1065 个公式格 100% 无缓存，而既有断言只比对
    「本期新增 vs 上期」，该表在上期同样缺缓存时会被判为「无新增」而放行。

    两个工作簿都以 read_only 打开，避免把整本重新序列化。
    """
    errors: set[str] = set()
    missing: set[str] = set()
    failures: list[str] = []
    stats: dict[str, dict[str, int]] = {}
    for p in xlsx_files:
        try:
            wf = openpyxl.load_workbook(p, read_only=True, data_only=False)
            wc = openpyxl.load_workbook(p, read_only=True, data_only=True)
            try:
                r = role(p.name) or p.stem
                for sf, sc in zip(wf.worksheets, wc.worksheets):
                    sheet_key = f'{r}/{sf.title}'
                    st = stats.setdefault(sheet_key, {'formula': 0, 'cached': 0})
                    for rowf, rowc in zip(sf.iter_rows(), sc.iter_rows()):
                        for cf, cc in zip(rowf, rowc):
                            if cf.data_type != 'f':
                                continue
                            st['formula'] += 1
                            v = cc.value
                            tag = f'{r}/{sf.title}/{cf.coordinate}'
                            if isinstance(v, str) and v in FORMULA_ERRORS:
                                errors.add(f'{tag}:{v}')
                            elif v is None:
                                missing.add(tag)
                            else:
                                st['cached'] += 1
            finally:
                wf.close()
                wc.close()
        except Exception as ex:
            failures.append(f'{p.name}: 公式缓存扫描失败 {type(ex).__name__}: {ex}')
    return errors, missing, failures, stats


def cache_ratio_violations(stats: dict, prev_stats: dict | None = None,
                          threshold: float = 0.95, min_cells: int = 20) -> list[dict]:
    """D1：整表公式缓存率断言，按 role/sheet 全键与上期对位，只揪「本期新增退步」。

    历史教训（46 期实测）：
    - 8/9 号表的模板就是上期成品 xlsx，源模板本身自带空 <v></v>（45 期 8 号 1040 个
      公式格、9 号 1173 个，全部是空缓存），整条继承链原样搬过来。若只看「本期缓存率
      <95%」会把这 40 张全部算成我方缺陷，实际本期新增退步为 0 张。
    - 3 号表整册 32 张公式零缓存，是 A 类真稿同源 + 上期同 role 同为 0/n，双重证据
      表明非本期缺陷。
    - 对位必须用 role/sheet 全键精确匹配，不能按 sheet 名跨 role 搜索：同名表在不同
      role 里缓存率不同（xlsx_3/一、首次披露-沪主板 0/159 vs xlsx_0 同名表 157/157），
      跨 role 搜索会把 A 类表误判成我方退步。

    判定：
      - regressed：本期 <threshold，且（上期无同键 或 上期同键 ≥threshold）→ 我方退步
      - inherited：本期 <threshold，且上期同键也 <threshold → 继承上期，仅作证据
    prev_stats 缺省（None）时退回旧行为，全部记为 regressed。
    """
    bad = []
    for key, st in sorted(stats.items()):
        n = st.get('formula', 0)
        if n < min_cells:
            continue
        cached = st.get('cached', 0)
        ratio = cached / n if n else 1.0
        if ratio >= threshold:
            continue
        rec = {'sheet': key, 'formula': n, 'cached': cached, 'ratio': round(ratio, 4)}
        if prev_stats is None:
            rec['kind'] = 'regressed'
            rec['prev'] = None
            bad.append(rec)
            continue
        pst = prev_stats.get(key)
        pn = (pst or {}).get('formula', 0)
        pc = (pst or {}).get('cached', 0)
        pratio = (pc / pn) if pn else None
        rec['prev'] = (f'{pc}/{pn}={pratio:.4f}' if pratio is not None else '上期无此表')
        if pratio is not None and pratio < threshold:
            rec['kind'] = 'inherited'
        else:
            rec['kind'] = 'regressed'
        bad.append(rec)
    return bad


CODE_HEADERS = {'代码', '股票代码', '证券代码', '公司代码'}
# 公司名列别名：实测 9 张涉事表里叫法各不相同，缺一个就会取错列。
#   11/上市公司子公司引战情况、11/上市公司与专业机构合作情况 → 上市公司(2)
#   9/2024年首次披露、9/2024年已完成、6/首次披露、8/2025年首次披露 → 公司简称(2)
#   1/撤回终止、2/撤回终止 → 股票简称(1)
#   6/注册 → 股票简称(3)，表内无「上市公司」「公司简称」列
NAME_HEADERS = ('上市公司', '公司简称', '证券简称', '公司名称', '股票简称', '名称')
# 同表同代码承载多行属正常业务的登记项：东方新星→奥赛康、普利盛→润泽科技、
# 建科股份→联检科技 为借壳/更名前后证券简称并存，需按代码旁路，不得整表放行。
CODE_DUP_ALLOW = {'002755', '300442', '301115'}
CODE_DUP_SKIP_SHEETS = {'目录'}
# 表头定界上限：超过这个列数基本是表头右侧混入的看板说明，不是真列。
D4_MAX_HEADER_COLS = 80


def _name_key(name: str) -> str:
    """公司名归一：去空白、剥离 ST/*ST 前缀。"""
    s = re.sub(r'\s+', '', (name or ''))
    s = s.replace('\u3000', '')
    m = re.match(r'^(\*?ST)', s, flags=re.I)
    if m and len(s) > len(m.group(1)):
        s = s[len(m.group(1)):]
    return s


def _same_company(a: str, b: str) -> bool:
    """两名称是否可能指同一家：归一后全等，或短的是长的子串。

    子串口径覆盖三类非缺陷：ST 前缀（得润 ~ ST得润）、简称截断
    （华通 ~ 世纪华通）、子公司/曾用名整体包含（路德环境 ~ 路德环境科技）。
    一侧为空同样不判违规——空值另有 D8/填充率门禁管。
    """
    ka, kb = _name_key(a), _name_key(b)
    if not ka or not kb:
        return True
    if ka == kb:
        return True
    short, long_ = (ka, kb) if len(ka) <= len(kb) else (kb, ka)
    return len(short) >= 2 and short in long_


def _d4_header(rows: list) -> tuple[int, list[int]]:
    """表头不固定第 1 行：前 3 行内取命中代码别名最多的一行。"""
    hdr_i, code_cols, best = -1, [], 0
    for i, row in enumerate(rows[:3]):
        cols = [j for j, v in enumerate(row)
                if isinstance(v, str) and v.strip() in CODE_HEADERS]
        if cols and len(cols) > best:
            hdr_i, code_cols, best = i, cols, len(cols)
    return hdr_i, code_cols


def _d4_width(header_row) -> int:
    """表头有效列数 = 最后一个非空表头单元格下标 +1，封顶 D4_MAX_HEADER_COLS。

    不得用 calculate_dimension()：6/首次披露 的 dims 是 A1:XFD252，
    按 dims 定界会把 16384 列空单元格算进表头，公司名列判断随之失真。
    """
    last = -1
    for j, v in enumerate(header_row):
        if j >= D4_MAX_HEADER_COLS:
            break
        if v is not None and str(v).strip():
            last = j
    return last + 1


def _d4_name_col(header_row, width: int) -> int:
    for j in range(min(width, len(header_row))):
        v = header_row[j]
        if isinstance(v, str) and v.strip() in NAME_HEADERS:
            return j
    return -1


def _hamming1(a: str, b: str) -> bool:
    """等长且仅一字之差 → 错别字对（和而泰/和尔泰、阳光电源/阳光能源）。"""
    if len(a) != len(b) or len(a) < 3:
        return False
    return sum(1 for x, y in zip(a, b) if x != y) == 1


def _shared_brand(a: str, b: str, need: int = 2) -> bool:
    """两名称共享不少于 need 字的字号前缀 → 同一主体更名或同集团投资平台。"""
    ka, kb = _name_key(a), _name_key(b)
    n = 0
    for x, y in zip(ka, kb):
        if x != y:
            break
        n += 1
    return n >= need


def _d4_kind(a: str, b: str) -> str:
    """同一代码挂两个名称时，判定属于哪一类缺陷。

    实测 46 期 8 处，逐条打开原行核实后分三类：
      renamed：同一主体更名或同集团投资平台，共享字号——
               路德环境→路德科技、会畅通讯→会畅科技、思创医惠→思创智联、
               奋达科技→奋达投资。登记口径成立，不阻断。
      typo：一字之差，写错了名称——和而泰→和尔泰、阳光电源→阳光能源。必须改，阻断。
      real：两家不同公司共用一个代码——深康佳A/富煌钢构、亚玛顿/路畅科技。阻断。
    先判 typo 再判 renamed：和而泰/和尔泰 共享字号但只差一字，属错别字不属更名。
    """
    ka, kb = _name_key(a), _name_key(b)
    if _hamming1(ka, kb):
        return 'typo'
    if _shared_brand(a, b):
        return 'renamed'
    return 'real'


def code_duplicate_violations(xlsx_files: list[Path],
                               prev_xlsx: list[Path] | None = None) -> list[dict]:
    """D4：同表代码唯一性断言。同一工作表内同一证券代码不得挂两家公司。

    实测 46/47/48 三期均有此问题（000016 挂深康佳A又挂富煌钢构、002623 挂亚玛顿
    又挂路畅科技），根因是新增行时按行号贴值而非按代码 join。此断言需在出件前
    就阻断。

    取名只从公司名列取：早期版本取「行内第一个非空字符串」，而公司名列之前有
    序号、日期列，于是 22 处告警里 5 处 again 取到的是日期（业内叫「日期当公司
    名」），属误报，必须靠 NAME_HEADERS 消除。

    处置口径（v4.5）：本表模板是**上期成品**，上期表里同位置同代码同两家公司名的
    重复会被整表带入本期（45 期与 46 期 11/1/2 号表 4 处行号公司名逐格一致）。
    这类「继承」不是本期退步，按 D1 缓存率同款二分只作证据行；只有本期新增的
    重复才阻断。传 prev_xlsx 才启用对位，缺省退回全部阻断的旧行为。
    """
    # 上期同位置索引：key=(sheet, code, first, again, kind) → 存在于上期
    prev_keys: set[tuple[str, str, str, str, str]] = set()
    if prev_xlsx:
        for b in code_duplicate_violations(prev_xlsx, None):
            prev_keys.add((b['sheet'], b['code'], b['first'],
                           b['again'], b.get('kind', 'real')))
    bad: list[dict] = []
    for p in xlsx_files:
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            try:
                r = role(p.name) or p.stem
                for ws in wb.worksheets:
                    if ws.title in CODE_DUP_SKIP_SHEETS:
                        continue
                    rows = list(ws.iter_rows(values_only=True))
                    if not rows:
                        continue
                    hdr_i, code_cols = _d4_header(rows)
                    if hdr_i < 0 or not code_cols:
                        continue
                    width = _d4_width(rows[hdr_i])
                    if width < 3:
                        # Sheet1 之流：表头只有一两格，不是真表
                        continue
                    ncol = _d4_name_col(rows[hdr_i], width)
                    if ncol < 0:
                        # 找不到公司名列就无法区分「同一公司多行」与「挂错名」，
                        # 报出来全是误报，跳过。
                        continue
                    seen: dict[str, str] = {}
                    reported: set[tuple[str, str]] = set()
                    for row in rows[hdr_i + 1:]:
                        name = ''
                        if ncol < len(row) and row[ncol] is not None:
                            name = str(row[ncol]).strip()
                        for j in code_cols:
                            if j >= len(row):
                                continue
                            raw = row[j]
                            if raw is None:
                                continue
                            code = str(raw).strip().split('.')[0].strip()
                            if not re.fullmatch(r'\d{6}', code):
                                continue
                            if code in CODE_DUP_ALLOW:
                                continue
                            first = seen.get(code)
                            if first is None:
                                seen[code] = name
                                continue
                            if _same_company(first, name):
                                continue
                            key = (code, name)
                            if key in reported:
                                continue
                            reported.add(key)
                            base = _d4_kind(first, name)
                            kind = base
                            if (f'{r}/{ws.title}', code, first, name, base) in prev_keys:
                                kind = 'inherited'
                            bad.append({'sheet': f'{r}/{ws.title}', 'code': code,
                                        'first': first, 'again': name,
                                        'kind': kind, 'base': base})
            finally:
                wb.close()
        except Exception as ex:
            bad.append({'sheet': f'{p.name}: 代码唯一性扫描失败',
                        'code': type(ex).__name__, 'first': str(ex), 'again': ''})
    return bad


PLACEHOLDER_WORDS = ('未披露', '未公示', '未公告', '暂无', '待核', '已终止', '已停止', '终止',
                     '不适用', 'N/A', 'n/a', '-', '--', '—', '/')
# 数值/日期列的判据：该列已填单元格中数值或日期占比 ≥ 阈值，视为数值/日期列。
D8_NUMERIC_RATIO = 0.8
D8_MIN_FILLED = 5
# 放行阈值：占位词出现在数值/日期列里本身不算缺陷。46 期真稿与成稿在同一判据下
# 逐个列位比对，两侧占位密度完全重合（真稿 41 列 max 0.200 / p95 0.1852，成稿
# 40 列 max 0.200 / 中位 0.090），没有任何一列达到 0.25。若按「出现即报」，真稿
# 被报出的列比成稿更多，判据没有判别力。只有某列占位密度超过本上限（「没有数据」
# 被成批灌进数值/日期列）才计缺陷。
D8_PLACEHOLDER_RATIO_MAX = 0.25


def placeholder_in_numeric_violations(xlsx_files: list[Path]) -> list[dict]:
    """D8：占位词不得成批灌进数值/日期列。

    三条同时满足才计一处缺陷：
      1) 该列属数值/日期列：numeric / filled >= D8_NUMERIC_RATIO；
      2) 已填单元格数 >= D8_MIN_FILLED（小分母不判）；
      3) 占位词密度 placeholder / filled > D8_PLACEHOLDER_RATIO_MAX。
    单元格级偶尔写「未披露」是正常口径，只有成批出现才等于把「没有数据」伪装成
    数据；上限值依 46 期真稿与成稿的同口径实测确定（两侧最高均为 0.200）。
    """
    from datetime import date, datetime
    bad: list[dict] = []
    for p in xlsx_files:
        try:
            wb = openpyxl.load_workbook(p, read_only=True, data_only=True)
            try:
                r = role(p.name) or p.stem
                for ws in wb.worksheets:
                    if ws.title in CODE_DUP_SKIP_SHEETS:
                        continue
                    rows = list(ws.iter_rows(values_only=True))
                    if len(rows) < 2:
                        continue
                    hdr_i = 0
                    for i, row in enumerate(rows[:3]):
                        if any(isinstance(v, str) and v.strip() for v in row):
                            hdr_i = i
                            break
                    header = rows[hdr_i]
                    body = rows[hdr_i + 1:]
                    for j, hname in enumerate(header):
                        if not isinstance(hname, str) or not hname.strip():
                            continue
                        filled = numeric = ph = 0
                        cells: list[str] = []
                        for k, row in enumerate(body):
                            if j >= len(row):
                                continue
                            v = row[j]
                            if v is None or (isinstance(v, str) and not v.strip()):
                                continue
                            filled += 1
                            if isinstance(v, (int, float)) and not isinstance(v, bool):
                                numeric += 1
                            elif isinstance(v, (date, datetime)):
                                numeric += 1
                            elif isinstance(v, str) and v.strip() in PLACEHOLDER_WORDS:
                                ph += 1
                                if len(cells) < 5:
                                    cells.append(f'{ws.title}!{openpyxl.utils.get_column_letter(j + 1)}'
                                                 f'{hdr_i + 2 + k}={v.strip()}')
                        if not ph or filled < D8_MIN_FILLED:
                            continue
                        if numeric / filled < D8_NUMERIC_RATIO:
                            continue
                        if ph / filled <= D8_PLACEHOLDER_RATIO_MAX:
                            continue
                        bad.append({'sheet': f'{r}/{ws.title}', 'column': hname.strip(),
                                    'numeric_ratio': round(numeric / filled, 3),
                                    'placeholder_ratio': round(ph / filled, 3),
                                    'cells': cells})
            finally:
                wb.close()
        except Exception as ex:
            bad.append({'sheet': f'{p.name}: 占位词扫描失败',
                        'column': type(ex).__name__, 'numeric_ratio': 0, 'cells': [str(ex)]})
    return bad




RENDER_EXE_CANDIDATES = (
    '/Applications/LibreOffice.app/Contents/MacOS/soffice',
    '/usr/bin/soffice',
    '/usr/local/bin/soffice',
    '/opt/libreoffice/program/soffice',
    'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
)


def render_capability(run_dir: Path) -> dict:
    """探测 PDF 渲染链路是否存在，决定 PDF 类门禁算硬门禁还是软例外。

    PDF 是 Office 包的**派生物**：没有 LibreOffice 的机器根本不可能渲染出 PDF，
    这不是产物缺陷。把「没有 PDF」记为硬失败，会让门禁在任何未装 Office 的
    环境（CI、轻量容器、纯 python 沙箱）恒红，反而淹没真正的结构问题。
    因此先探测链路：链路在 → 缺 PDF 或缺渲染报告仍是硬失败；链路不在 → 降为
    软例外，并明确告知可用 --pdf-source-dir 装配已导出的三份 PDF。
    """
    render_f = run_dir / 'render-report.json'
    render = jload(render_f, {}) or {}
    exe = ''
    for name in ('soffice', 'libreoffice'):
        hit = shutil.which(name)
        if hit:
            exe = hit
            break
    if not exe:
        for cand in RENDER_EXE_CANDIDATES:
            if Path(cand).exists():
                exe = cand
                break
    available = bool(exe) or render.get('status') == 'PASS'
    return {'available': available, 'exe': exe, 'render': render,
            'has_report': render_f.is_file()}


def office_manifest_status(run_dir: Path) -> dict:
    """可选增强：Office 原生 PDF 导出清单。不存在时返回 NOT_PROVIDED。"""
    f = run_dir / 'office-pdf' / 'office-export-manifest.json'
    if not f.is_file():
        return {'status': 'NOT_PROVIDED', 'exports': []}
    d = jload(f, {}) or {}
    return {'status': d.get('status', 'INCOMPLETE'), 'exports': d.get('exports', [])}


def build_reference_diagnostic(reference: Path, native: list[Path],
                               roles: dict[str, str]) -> dict:
    """Run the optional explicit reference comparison without altering either workbook."""
    result = {'reference': str(reference), 'current': None,
              'comparison': None, 'scan_errors': []}
    try:
        if not reference.is_file():
            raise FileNotFoundError(f'参照工作簿不存在：{reference}')
        from lib.workbook_compare import compare_workbooks
        target_role = role(reference.name)
        current = None
        if target_role and target_role in roles:
            current = next((p for p in native if p.name == roles[target_role]), None)
        else:
            candidates = [p for p in native if p.suffix.lower() in ('.xlsx', '.xlsm')]
            if len(candidates) == 1:
                current = candidates[0]
            elif not candidates:
                raise ValueError('成果包没有可比对的 Excel 工作簿')
            else:
                raise ValueError('参照文件名无法映射成果角色，且成果包含多个 Excel；请使用同角色文件名')
        if current is None:
            raise ValueError(f'成果包缺少参照对应角色：{target_role}')
        result['current'] = str(current)
        result['comparison'] = compare_workbooks(str(reference), str(current))
    except Exception as ex:
        result['scan_errors'].append(f'{type(ex).__name__}: {ex}')
    return result


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--package', required=True, type=Path)
    ap.add_argument('--prev', required=True, type=Path)
    ap.add_argument('--period', required=True, type=Path)
    ap.add_argument('--run-dir', required=True, type=Path)
    ap.add_argument('--report', required=True, type=Path)
    ap.add_argument('--reference-workbook', type=Path,
                    help='可选显式参照；只读执行四层一致性及主体行契约诊断')
    args = ap.parse_args()
    period = json.loads(args.period.read_text(encoding='utf-8'))
    reference_comparison = None
    hard: list[dict] = []
    soft: list[dict] = []

    def check(cond: bool, item: str, detail: str, bucket=hard):
        bucket.append({'item': item, 'pass': bool(cond), 'detail': detail})

    pkg = args.package
    files = sorted(p for p in pkg.iterdir() if p.is_file()) if pkg.exists() else []
    native = [p for p in files if p.suffix.lower() in NATIVE and not p.name.startswith('~$')]
    pdfs = [p for p in files if p.suffix.lower() == '.pdf']
    # PDF 是派生物：先探测渲染链路，再决定 PDF 类门禁的归属。
    rc = render_capability(args.run_dir)
    render = rc['render']
    pdf_bucket = hard if rc['available'] else soft
    _no_link = ('本机无渲染链路（未找到 LibreOffice/soffice，且 run-dir 无 PASS 渲染报告）：'
                'PDF 为派生物未生成，不计入硬门禁；如需出 PDF 请在有 LibreOffice 的环境渲染，'
                '或导出三份 PDF 后用 --pdf-source-dir 装配')
    roles: dict[str, str] = {}
    for p in native:
        r = role(p.name)
        if r:
            if r in roles:
                check(False, '角色唯一', f'重复角色 {r}: {roles[r]}, {p.name}')
            roles[r] = p.name
    missing = sorted(REQUIRED - set(roles))
    check(not missing, '16个原生文件角色齐全',
          f'共 {len(native)} 个；缺 {missing}' if missing else f'共 {len(native)} 个，角色完整')
    check(len(pdfs) == 3, '3份PDF',
          f'实际 {len(pdfs)} 份' if rc['available'] else f'实际 {len(pdfs)} 份；{_no_link}',
          pdf_bucket)

    bad_zip, bad_wb = [], []
    for p in native:
        try:
            with ZipFile(p) as z:
                if z.testzip():
                    bad_zip.append(p.name)
            if p.suffix.lower() in ('.xlsx', '.xlsm'):
                wb = openpyxl.load_workbook(p, read_only=True)
                if not wb.sheetnames:
                    bad_wb.append(p.name)
                wb.close()
        except Exception as ex:
            bad_zip.append(f'{p.name}: {type(ex).__name__}: {ex}')
    check(not bad_zip, 'Office包结构完整', f'损坏 {bad_zip}' if bad_zip else '全部 ZIP 校验通过')
    check(not bad_wb, 'Excel可打开且有工作表', f'异常 {bad_wb}' if bad_wb else '全部可读取')

    # v4.3.8 硬门禁：公告正文不得整段塞入 Excel 单元格。
    # 第 39→40 期盲测实测生成稿 14 处（最长 1200 字）、现场稿 0 处；
    # 现场人工稿中引用证券代码的长摘要只命中 1 个抬头特征，不会误伤。
    if str(Path(__file__).resolve().parent) not in sys.path:
        sys.path.insert(0, str(Path(__file__).resolve().parent))
    from lib import celltext  # noqa: E402 - 与 build_package 共用同一判据
    cell_hits = celltext.scan_raw_filing_cells(
        [p for p in native if p.suffix.lower() in ('.xlsx', '.xlsm')])
    check(not cell_hits, 'Excel单元格无整段公告正文',
          f'{len(cell_hits)} 处，例：{[(h["sheet"], h["cell"], h["length"]) for h in cell_hits[:5]]}'
          if cell_hits else '全部单元格为有界展示文本')

    # 公式缓存：与上期对比，只阻断「本期新增」的错误值。
    # 上期人工成果自带 #N/A（VLOOKUP 无匹配）等缓存值，绝对零错误会误伤每期。
    xlsx_files = [p for p in native if p.suffix.lower() in ('.xlsx', '.xlsm')]
    prev_xlsx = ([p for p in sorted(args.prev.iterdir()) if p.is_file()
                  and p.suffix.lower() in ('.xlsx', '.xlsm')]
                 if args.prev.is_dir() else [])
    cur_err, cur_miss, scan_fail, cur_stats = formula_fingerprint(xlsx_files)
    prev_err, prev_miss, _prev_scan, prev_stats = formula_fingerprint(prev_xlsx)
    new_errors = sorted(cur_err - prev_err)
    new_missing = sorted(cur_miss - prev_miss)
    check(not scan_fail, 'Excel公式缓存可扫描', f'{scan_fail[:4]}' if scan_fail else '全部可扫描')
    check(not new_errors, '本期未新增Excel公式错误值',
          f'{new_errors[:8]}' if new_errors else
          f'无新增；沿用上期 {len(cur_err & prev_err)} 个既有缓存错误值')

    # v4.4 硬门禁 D1：整表缓存率，只阻断「本期新增退步」。
    # 8/9 号表模板＝上期成品，源模板自带空 <v></v>；3 号表整册零缓存属真稿同源。
    # 因此必须按 role/sheet 全键与上期对位，继承上期只作证据行，不算 FAIL。
    cache_all = cache_ratio_violations(cur_stats, prev_stats)
    cache_bad = [b for b in cache_all if b.get('kind') != 'inherited']
    cache_inh = [b for b in cache_all if b.get('kind') == 'inherited']
    check(not cache_bad, 'Excel整表公式缓存率≥95%',
          f'{len(cache_bad)} 张表本期新增退步，例：'
          f'{[(b["sheet"], str(b["cached"]) + "/" + str(b["formula"]), b.get("prev")) for b in cache_bad[:4]]}'
          if cache_bad else
          f'{len(cur_stats)} 张表无本期退步；继承上期同键低缓存 {len(cache_inh)} 张'
          f'（模板即上期成品，源模板自带空 <v></v>）')

    # v4.4 硬门禁 D4：同表证券代码唯一性。新增行按行号贴值会把 B 公司的数据
    # 挂到 A 公司代码下（46/47/48 三期 0 号表均有），出件前必须按代码阻断。
    code_dup_all = code_duplicate_violations(xlsx_files, prev_xlsx)
    code_renamed = [b for b in code_dup_all if b.get('kind') == 'renamed']
    code_inh = [b for b in code_dup_all if b.get('kind') == 'inherited']
    code_dup = [b for b in code_dup_all
                if b.get('kind') not in ('renamed', 'inherited')]
    _d4_ok_ev = '各表代码与公司名一一对应'
    if code_renamed or code_inh:
        _parts = []
        if code_inh:
            _bk = {}
            for b in code_inh:
                _bk[b.get('base', 'real')] = _bk.get(b.get('base', 'real'), 0) + 1
            _label = {'renamed': '同一主体更名/同集团平台', 'typo': '错字',
                      'real': '真挂错', 'inherited': '继承'}
            _desc = '、'.join(f'{_label.get(k, k)} {v} 处'
                             for k, v in sorted(_bk.items(), key=lambda kv: -kv[1]))
            _parts.append(f'继承上期模板同位置 {len(code_inh)} 处（{_desc}；'
                          f'上期成品自带，不外判为退步）')
        if code_renamed:
            _parts.append(f'{len(code_renamed)} 处同一主体更名/同集团平台'
                          f'：{[(b["code"], b["first"], b["again"]) for b in code_renamed[:4]]}')
        _d4_ok_ev = '无本期新增挂错；另有 ' + '；'.join(_parts)
    check(not code_dup, '同表证券代码唯一',
          f'{len(code_dup)} 处，例：'
          f'{[(b["sheet"], b["code"], b["first"], b["again"], b.get("kind")) for b in code_dup[:4]]}'
          if code_dup else _d4_ok_ev)

    # v4.4 硬门禁 D8：占位词禁入数值/日期列。写「未披露」「已终止」进持股比例列
    # 或日期列，等于把缺失伪装成数据；真稿现场值分别为 55 和具体日期。
    ph_bad = placeholder_in_numeric_violations(xlsx_files)
    check(not ph_bad, '数值/日期列无占位词',
          f'{len(ph_bad)} 列，例：'
          f'{[(b["sheet"], b["column"], b["cells"][:2]) for b in ph_bad[:4]]}'
          if ph_bad else '数值/日期列均为真实值')

    # v4.5.19 可选参照诊断：只读，不自动裁判业务事实，不把真稿差异一律视为我方错。
    if args.reference_workbook is not None:
        reference_comparison = build_reference_diagnostic(args.reference_workbook, native, roles)
        scan_errors = reference_comparison['scan_errors']
        check(not scan_errors, '参照工作簿四层一致性可扫描',
              f'{scan_errors[:4]}' if scan_errors else '结构/原值/缓存/主体行契约均已扫描')
        comparison = reference_comparison.get('comparison') or {}
        structure = comparison.get('structure', {})
        structural_diff = (structure.get('missing_sheets', [])
                           + structure.get('extra_sheets', []))
        check(not structural_diff, '参照工作表集合完整',
              f'缺表 {structure.get("missing_sheets", [])}；多表 {structure.get("extra_sheets", [])}'
              if structural_diff else f'{len(comparison.get("sheets", {}))} 张公共表已比对')
        row_issues = []
        for sheet, stats in comparison.get('sheets', {}).items():
            contract = stats.get('row_contract', {})
            for kind in ('row_missing', 'row_extra', 'entity_mismatch',
                         'missing_required_fields', 'missing_columns'):
                for item in contract.get(kind, []):
                    row_issues.append({'sheet': sheet, 'kind': kind, 'detail': item})
        check(not row_issues, '参照主体键与新增行整行契约',
              f'{len(row_issues)} 项待核，例：{row_issues[:4]}' if row_issues else
              '无主体错配、缺/多行、缺列或参照非空字段成品空缺')

    span = f'{period["start"]}至{period["end"]}'
    prev_span = f'{period["prev_start"]}至{period["prev_end"]}'
    stale = [p.name for p in files if prev_span in p.name]
    wrong = [p.name for p in native if span not in p.name and re.search(r'\d{8}至\d{8}', p.name)]
    check(not stale and not wrong, '文件名期次正确',
          f'残留上期 {stale}；日期不符 {wrong}' if (stale or wrong) else f'全部含 {span}')

    fp = args.run_dir / 'prev-fingerprints.json'
    before = json.loads(fp.read_text(encoding='utf-8')) if fp.exists() else {}
    changed = [n for n, h in before.items()
               if not (args.prev / n).exists() or sha(args.prev / n) != h]
    check(not changed, '上期原件未被改写', f'变化 {changed}' if changed else f'{len(before)} 个原件哈希一致')

    temps = [p.name for p in files if p.name.startswith('~$') or p.suffix.lower() == '.tmp']
    check(not temps, '无临时/半成品混入', f'发现 {temps}' if temps else '无')

    ledger_f = args.run_dir / 'event-ledger.json'
    dup = []
    if ledger_f.exists():
        led = json.loads(ledger_f.read_text(encoding='utf-8'))
        seen = set()
        for e in led.get('events', []):
            k = (e['deal_id'], e['type'], e['date'], e.get('sequence', 0))
            if k in seen:
                dup.append(k)
            seen.add(k)
    check(not dup, '事件台账无重复记录', f'重复 {len(dup)} 条' if dup else '无重复')

    _pdf_pages_ok = (render.get('status') == 'PASS' and all(
        i.get('pages', 0) > 0 for i in render.get('inspections', [])))
    check(_pdf_pages_ok, 'PDF可打开且逐页渲染',
          f"status={render.get('status')}，页数={[i.get('pages') for i in render.get('inspections', [])]}"
          if rc['available'] else
          f"未渲染（status={render.get('status')}）；{_no_link}",
          pdf_bucket)

    # ---- 软门禁 ----
    man_f = args.run_dir / 'source-manifest.json'
    cov = json.loads(man_f.read_text(encoding='utf-8')).get('coverage', []) if man_f.exists() else []
    incomplete = [c['group'] for c in cov if c.get('status') not in ('COMPLETE', 'NOT_APPLICABLE')]
    check(not incomplete, '来源覆盖完整',
          f'非完整组：{incomplete}' if incomplete else '全部 COMPLETE', soft)

    pending_f = args.run_dir / 'pending-review.json'
    pending_data = json.loads(pending_f.read_text(encoding='utf-8')) if pending_f.exists() else {}
    pend = pending_data.get('count', 0)
    blocking = pending_data.get('blocking_count', pend)
    check(blocking == 0, '无待核结论性字段', f'待核 {pend} 项，其中阻断结论 {blocking} 项' if pending_f.exists() else '缺失', soft)

    comparisons = render.get('page_comparisons', [])
    drift = [c for c in comparisons if c.get('prev_pages') and c['prev_pages'] != c['pages']]
    check(not drift, 'PDF分页与上期基准一致',
          f'{len(drift)} 份存在分页差异' if drift else '一致', soft)

    suspect = [(i.get('pdf'), i.get('blank_pages'), i.get('low_cjk_pages'))
               for i in render.get('inspections', [])
               if i.get('blank_pages') or i.get('low_cjk_pages')]
    check(not suspect, 'PDF无空白页/中文缺字页',
          f'{suspect}' if suspect else '逐页文本检查正常', soft)

    # 可选增强：固定 Office 发布环境。默认 LibreOffice 链路不因此阻断，
    # 但如实记为软例外，避免把预览 PDF 冒称为 Microsoft Office 发布版。
    om = office_manifest_status(args.run_dir)
    if render.get('pdf_source') == 'office-native':
        check(om['status'] == 'COMPLETE' and len(om['exports']) == 3,
              'Microsoft Office发布PDF清单',
              f"status={om['status']}，登记 {len(om['exports'])} 份")
    else:
        check(False, '发布级Office原生PDF（可选增强）',
              '默认固定 LibreOffice 预览渲染，分页不等价于 Microsoft Word/PowerPoint 发布版；'
              '如需发布级版式请导出三份 PDF 并用 --pdf-source-dir 装配', soft)

    check(not new_missing, 'Excel公式缓存已在Office重算',
          f'本期新增无缓存公式 {len(new_missing)} 个，例：{new_missing[:6]}；'
          f'沿用上期 {len(cur_miss & prev_miss)} 个' if new_missing else
          f'无新增；沿用上期 {len(cur_miss & prev_miss)} 个既有缺缓存公式（须在最终 Office 重算）',
          soft)

    metrics_f = args.run_dir / 'metrics.json'
    m = json.loads(metrics_f.read_text(encoding='utf-8')) if metrics_f.exists() else {}
    # 必须显式声明 PASS；缺字段或 FAIL 都不能算通过，避免把"没跑"当成"通过"
    check(m.get('validation') == 'PASS', '台账指标校验通过',
          f"validation={m.get('validation', 'MISSING')}", soft)

    hard_fail = [c for c in hard if not c['pass']]
    soft_fail = [c for c in soft if not c['pass']]
    status = 'BLOCKED' if hard_fail else ('COMPLETE_WITH_EXCEPTIONS' if soft_fail else 'COMPLETE')
    report = {'status': status, 'hard_gates': hard, 'soft_gates': soft,
              'hard_failures': [c['item'] for c in hard_fail],
              'soft_failures': [c['item'] for c in soft_fail],
              'diagnostics': {
                  'cache_regressed': cache_bad,
                  'cache_inherited': cache_inh,
                  'reference_comparison': reference_comparison,
              },
              'package': str(pkg), 'files': len(files),
              'pdf_source': render.get('pdf_source'),
              'interpretation': {
                  'COMPLETE': '全部硬/软门禁通过，可作为完整成果发布',
                  'COMPLETE_WITH_EXCEPTIONS': '结构性完整，但存在来源覆盖/待核/版式例外；'
                                             '成果包已出件，必须随附《编制与待核说明》，不得冒称最终发布版',
                  'BLOCKED': '硬门禁失败，禁止发布',
              }[status]}
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({'status': status, 'hard_fail': len(hard_fail),
                      'soft_fail': len(soft_fail), 'files': len(files)}, ensure_ascii=False))
    return 0 if status != 'BLOCKED' else 2


if __name__ == '__main__':
    sys.exit(main())
