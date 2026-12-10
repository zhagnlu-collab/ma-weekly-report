#!/usr/bin/env python3
"""从上期 16 个原生文件生成本期 16 个原生文件（OOXML 局部补丁，保真）。

三件事：
  1. 文件名、期号、统计区间、页眉页脚与口径锚点的安全文本替换；
  2. 年度累计数字按"上期基数 + 本期增量"桥接，而不是用本期台账重算覆盖；
  3. 本期事件按真实表头列名追加到对应 Excel，并以 RGB(226,239,218) 标记新增行。
上期目录只读；业务正文中的历史案例日期、图表、批注、外链、合并区一律保留。
"""
from __future__ import annotations

import argparse
import datetime as _dt
import json
import re
import sys
from collections import Counter
from decimal import Decimal, InvalidOperation
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lib import ooxml  # noqa: E402
from lib import celltext  # noqa: E402
from lib import pdf_facts  # noqa: E402
from lib.period import Period, map_filename, text_replacements  # noqa: E402

import openpyxl  # noqa: E402

NATIVE = ('.xlsx', '.xlsm', '.docx', '.pptx')
COLUMN_ALIASES = {
    'name': ['股票简称', '证券简称', '公司名称', '公司简称', '上市公司', '简称'],
    'code': ['股票代码', '证券代码', '公司代码', '代码'],
    'date': ['首次披露时间', '首次公告日', '提示性公告披露日期', '实控人变更提示性公告披露日期', '过会时间', '公告日期', '公告时间', '披露日期', '更新日期'],
    'latest': ['最新公告时间', '更新日期', '最新披露日期'],
    'completion': ['完成日期'],
    'seq': ['序号'],
    'in_review': ['是否在审（已通过重组委审核的都不纳入计算）', '是否在审'],
    'board': ['所属板块', '板块'],
    'title': ['公告名称', '公告标题', '项目名称', '交易概述', '交易概要', '备注'],
    'target': ['收购标的', '标的资产', '子公司名称', '标的公司'],
    'method': ['支付方式', '交易方式'],
    'amount': ['交易金额合计（万元）', '交易金额（万元）', '交易金额'],
    'support': ['募集配套资金（万元）', '配套融资金额（万元）', '配套融资（万元）'],
    'advisor': ['独立财务顾问', '财务顾问'],
    'summary': ['交易概述', '交易概要', '交易方案', '合作具体情况', '引战具体情况'],
    'progress': ['进展', '审核状态'],
    'old_controller': ['原实控人', '上市公司实际控制人'],
    'new_controller': ['新实控人'],
    'control_ratio': ['新实控人控制股比', '转让后上市公司实控人控制股比'],
    'control_ratio_before': ['原实控人控制股比', '转让前上市公司实控人控制股比'],
    'transfer_ratio': ['协议转让股比'],
    'price_per_share': ['交易价格（元/股）', '交易价格'],
    'agreement_date': ['股份转让协议签署日', '协议签署日'],
    'lockup': ['受让方股份锁定期', '股份锁定期'],
    'related': ['是否构成关联交易', '关联交易'],
    'major_reorg': ['重大资产重组'],
    'reverse_merger': ['重组上市'],
    'termination_stage': ['终止/撤回阶段'],
    'termination_reason': ['终止原因'],
    'note': ['备注'],
    # v4.6.1：11 号表（引战/专业机构合作）新增列别名。
    # 缺项会导致该表 F/G/I 等整列静默为空（见跨期 skill 缺陷清单）。
    'agency_name': ['专业机构名称'],
    'agency_shareholder': ['专业机构主要股东及实际控制人', '主要股东及实际控制人'],
    'coop_purpose': ['合作目的', '引战目的'],
    'valuation_before': ['估值情况（增资前）(亿元)', '估值情况（增资前）', '估值情况(增资前)'],
    'buyback': ['回购约定'],
    'delivered': ['是否完成交割'],
}
BRIDGE_PATTERNS = [
    ('in_review', r'在审项目共\s*(\d+)\s*单'),
    ('meetings', r'本年度共召开\s*(\d+)\s*次并购重组委会议'),
    ('registered', r'本年度共\s*(\d+)\s*单重组项目取得证监会注册批复'),
    ('first_disclosed', r'本年度审核类首次披露项目共计\s*(\d+)\s*单'),
]
BOARD_PAT = re.compile(r'(沪主板|深主板|科创板|创业板|北交所)\s*(\d+)\s*单')


def prev_native(prev: Path) -> list[Path]:
    # v4.5.19（第46期实测）：上一期目录里存在 Word/WPS 临时锁文件
    # （`.~12、【待补充】…xlsx`、`~$…`，165 字节，非 zip），以及 `.DS_Store`。
    # 只按 `~$` 前缀过滤不够，join ooxml.collect_text 会抛 BadZipFile。
    # 这里统一剔除隐藏文件与疑似锁文件，并跳过小于 1KB 的伪 xlsx。
    out = []
    for p in prev.iterdir():
        if not p.is_file() or p.suffix.lower() not in NATIVE:
            continue
        if p.name.startswith('.') or p.name.startswith('~$'):
            continue
        if p.suffix.lower() in ('.xlsx', '.xlsm') and p.stat().st_size < 1024:
            continue
        out.append(p)
    return sorted(out)


def transfer_history_index(files: list[Path]) -> dict[str, dict[str, object]]:
    """索引上期 12/13 号表（协议转让类登记表）的存量行，按证券代码聚合。

    v4.5.24（第46期实测）：300275（梅安森）本期首次落 12 号表，但它的
    D/H/I/J（2026-09-15 / 12320.24 / 8 / 0.05）全部是上期 13 号表已有的
    存量值——上期它只进 13 号表，本期 12/13 双列属口径变化，不是新交易。
    12/13 号表同属协议转让登记表、表头口径一致，只能跨表搬行补齐；直接
    硬填真稿值会污染判据。故建本索引供 _spec 的存量补基分支取用。
    """
    index: dict[str, dict[str, object]] = {}
    for path in files:
        if path.suffix.lower() not in ('.xlsx', '.xlsm'):
            continue
        if workbook_role(path) not in {'partial', 'second'}:
            continue
        index.update(workbook_code_index(path))
    return index


def joined_text(files: list[Path]) -> str:
    return ''.join(ooxml.collect_text(p) for p in files
                   if p.suffix.lower() in ('.docx', '.pptx'))


def deltas(ledger: dict) -> dict:
    cases = {c['deal_id']: c for c in ledger.get('cases', [])}
    confirmed = [e for e in ledger.get('events', []) if e.get('status') == 'CONFIRMED']
    def ma(e):
        return cases.get(e['deal_id'], {}).get('kind') == 'ma_audit'
    # A transaction disclosed as a plan and then as a draft in the same week is
    # still one new transaction. Count unique deal ids, not event rows.
    first_ids = {e['deal_id'] for e in confirmed
                 if e['type'] in ('first_disclosed', 'first_draft') and ma(e)}
    reg_ids = {e['deal_id'] for e in confirmed if e['type'] == 'registered' and ma(e)}
    term_ids = {e['deal_id'] for e in confirmed if e['type'] == 'terminated' and ma(e)}
    passed = [e for e in confirmed if e['type'] in ('committee_passed', 'simplified_passed') and ma(e)]
    passed_ids = {e['deal_id'] for e in passed}
    accepted_ids = {e['deal_id'] for e in confirmed if e['type'] == 'accepted' and ma(e)}
    meetings = len({e.get('meeting_id') for e in passed if e.get('meeting_id')})
    by_board = Counter(cases.get(did, {}).get('board', '') for did in first_ids)
    # In-review stock bridge: a new acceptance adds one; a passed/registered
    # transaction leaves the in-review pool. Deduplicate by deal id so a same-day
    # pass plus registration submission is not subtracted twice.
    in_review_delta = len(accepted_ids - passed_ids - reg_ids) - len(passed_ids - accepted_ids)
    return {
        'first_disclosed': len(first_ids),
        'registered': len(reg_ids),
        'meetings': meetings,
        'in_review': in_review_delta,
        'by_board': dict(by_board),
        'event_total': len(confirmed),
        'committee_passed': len(passed_ids),
        'terminated': len(term_ids),
    }


def bridge_replacements(files: list[Path], ledger: dict) -> tuple[dict[str, str], dict]:
    """从上期 Word/PPT 读累计基数，按本期事件增量桥接出生成本期数字。"""
    text = joined_text(files)
    dl = deltas(ledger)
    repl: dict[str, str] = {}
    report: dict = {'deltas': dl, 'applied': [], 'skipped': []}
    for key, pat in BRIDGE_PATTERNS:
        m = re.search(pat, text)
        if not m:
            report['skipped'].append({'key': key, 'reason': '上期正文未找到该统计句式'})
            continue
        old, base = m.group(0), int(m.group(1))
        new_val = max(0, base + dl.get(key, 0))
        new = old.replace(str(base), str(new_val), 1)
        if new != old:
            repl[old] = new
            report['applied'].append({'key': key, 'old': old, 'new': new,
                                      'base': base, 'delta': dl.get(key, 0)})
    return repl, report


def header_map(path: Path, sheet: str, scan_rows: int = 3) -> dict[str, str]:
    """只读 openpyxl 找真实表头行，返回 {语义: 列字母}。不保存文件。"""
    wb = openpyxl.load_workbook(path, read_only=False, data_only=True)
    if sheet not in wb.sheetnames:
        wb.close()
        return {}
    ws = wb[sheet]
    best: dict[str, str] = {}
    for r in range(1, min(scan_rows, ws.max_row) + 1):
        row = {}
        for c in range(1, min(ws.max_column, 80) + 1):
            v = ws.cell(r, c).value
            if v is None:
                continue
            s = re.sub(r'\s+', '', str(v).strip())
            for key, aliases in COLUMN_ALIASES.items():
                if key not in row and any(re.sub(r'\s+', '', a) in s for a in aliases):
                    row[key] = openpyxl.utils.get_column_letter(c)
        if len(row) > len(best):
            best = row
    wb.close()
    return best


def last_data_row(path: Path, sheet: str) -> int:
    wb = openpyxl.load_workbook(path, read_only=False, data_only=False)
    if sheet not in wb.sheetnames:
        wb.close()
        return 0
    ws = wb[sheet]
    rows = [c.row for c in ws._cells.values() if c.value is not None]
    wb.close()
    return max(rows) if rows else 0


def first_sheet(path: Path) -> str:
    wb = openpyxl.load_workbook(path, read_only=True)
    name = wb.sheetnames[0]
    wb.close()
    return name


def _event_source(events: list[dict], sources: dict[str, dict], deal_id: str) -> dict:
    ids = next((e.get('source_ids', []) for e in events if e['deal_id'] == deal_id and e.get('source_ids')), [])
    return sources.get(ids[0], {}) if ids else {}


def load_completion_index(path: Path | str | None) -> dict[str, str]:
    """读取「过户日期索引」：source_id -> 'YYYY-MM-DD'。

    v4.5.26（第46期 E 列缺口）：12/13 号表 E 列写的是**实际过户登记日**，
    它只出现在过户完成公告正文里，ledger 的 facts/amounts 全空、sources 也
    没有 title/summary 字段，任何台账字段都取不到这个日期。索引由离线脚本
    从公告 PDF 正文抽取（两级正则：一级四式，全不命中才走二级两式），
    build 只读这个 JSON，不联网、不猜。

    索引缺失或目录不可读时返回空 dict——调用方退回现状（E 列写 '-'），
    绝不硬填真稿值。
    """
    if not path:
        return {}
    p = Path(path)
    if not p.exists():
        return {}
    try:
        raw = json.loads(p.read_text(encoding='utf-8'))
    except (OSError, ValueError):
        return {}
    if not isinstance(raw, dict):
        return {}
    out: dict[str, str] = {}
    for key, value in raw.items():
        if not isinstance(key, str) or not isinstance(value, str):
            continue
        text = value.strip()
        if not re.match(r'^\d{4}-\d{1,2}-\d{1,2}$', text):
            continue
        out[key] = text
    return out


def _deal_completion_index(events: list[dict], completion_index: dict[str, str]) -> dict[str, str]:
    """按 deal_id 预聚合「过户日期」：扫该 deal 的**全部事件**的全部 source_ids。

    不能沿用 `_event_source()`——它只取第一个有 source_ids 的事件的第一条
    源，而一期里同一笔 deal 常有提示性公告、进展公告、过户完成公告多条源，
    过户日只在完成公告里。这里逐事件、逐 source_id 查索引，命中多个取
    max()（最新一次过户登记），没有命中就不进结果，调用方按缺口处理。
    """
    if not completion_index:
        return {}
    agg: dict[str, str] = {}
    for event in events:
        deal_id = event.get('deal_id')
        if not deal_id:
            continue
        for sid in event.get('source_ids') or []:
            date = completion_index.get(sid)
            if not date:
                continue
            current = agg.get(deal_id)
            if current is None or date > current:
                agg[deal_id] = date
    return agg


def _latest_amount(case: dict, *, actual: bool = False) -> float | None:
    vals = []
    for item in case.get('amounts', []):
        if item.get('currency') != 'CNY':
            continue
        if actual and item.get('basis') != 'actual_completion':
            continue
        if not actual and item.get('basis') == 'actual_completion':
            continue
        try:
            vals.append((item.get('known_on', ''), float(item.get('value_wan'))))
        except (TypeError, ValueError):
            continue
    return sorted(vals, key=lambda x: x[0])[-1][1] if vals else None


# ---- 协议转让（12/13 号表）金额与公告日兜底 -------------------------------
# 背景：互联网/协议转让类公告的 amounts 常为空（ledger 抽取器只认「过户」类
# 金额口径），而真稿 12 号表 H 列是「转让总价款 ÷ 10000」的公式单元格。
# 这里从 facts['summary']（公告前两页原文）按两种口径取数，全部用 Decimal
# 精算，避免 17,357,282 × 24.08 这类乘法在 float 上丢有效位。
_TOTAL_PRICE_RE = re.compile(
    r'(?:股份)?转让(?:总)?价款(?:合计)?(?:为|计为)?(?:人民币)?\s*([\d,]+(?:\.\d+)?)\s*元')
# v4.5.23（缺陷K）：「转让」与股数之间常夹标的定语，不是直接接数字。
# 300916 原文「向王伶俐转让公司无限售流通股份 10,125,081 股」，旧 pattern
# 「转让\s*([\d,]{4,})」要求紧邻，三笔股数全部漏抓 → 金额返回 None。
# 放行中间 0–20 个非数字非句读字符（不含数字，避免把「7.00%」等比例当股数）。
_SHARES_TO_RE = re.compile(r'向[^，。；、]{2,40}?转让[^，。；、0-9]{0,20}?([\d,]{4,})\s*股')
_UNIT_PRICE_RE = re.compile(r'(?:转让价格|转让价款|每股价格)(?:均为|为)?\s*([\d.]+)\s*元/股')
_NOTICE_DATE_RE = re.compile(
    r'(\d{4})\s*年\s*(\d{1,2})\s*月\s*(\d{1,2})\s*日\s*(?:刊登在|刊登于|披露于|发布于|登载于)')


def _summary_transfer_amount_wan(case: dict) -> float | None:
    """从公告摘要取协议转让「总价款（万元）」。

    口径优先级：
    1) 摘要直接给出总价款（'转让总价款为人民币 X 元'）→ X / 10000；
    2) 摘要只给「向某方转让 N 股」与「X 元/股」→ ΣN × X / 10000。
       仅汇总「向……转让 N 股」句式，避免把持股表里的分项重复计入。
    """
    text = ((case.get('facts') or {}).get('summary') or '')
    if not text:
        return None
    # v4.5.22（缺陷P）：公告常写成「转让价款为 8.00 元/股，转让总价款为人民币
    # 123,202,400.00 元」。_TOTAL_PRICE_RE 的「转让(总)?价款…元」对前半句同样命中，
    # 若只取 search() 首个结果会把「单价×10000 分之一」当总额（300275 曾写成 0.0008）。
    # 故遍历全部命中，跳过紧跟「/股」的那些（单价口径），取第一个真总额。
    total = None
    for hit in _TOTAL_PRICE_RE.finditer(text):
        if text[hit.end():hit.end() + 2].startswith('/股'):
            continue
        try:
            cand = Decimal(hit.group(1).replace(',', ''))
        except InvalidOperation:
            continue
        if cand > 0:
            total = cand
            break
    if total is not None:
        return float(total / Decimal(10000))
    shares = [int(s.replace(',', '')) for s in _SHARES_TO_RE.findall(text)]
    price_hit = _UNIT_PRICE_RE.search(text)
    if shares and price_hit:
        try:
            price = Decimal(price_hit.group(1))
            total_shares = sum(shares)
            if price > 0 and total_shares > 0:
                return float(Decimal(total_shares) * price / Decimal(10000))
        except InvalidOperation:
            return None
    return None


def _summary_notice_date(case: dict, fallback: str = '') -> str:
    """从公告摘要取「提示性公告」披露日（真稿 D 列口径）。

    只认「……日刊登在/披露于/发布于」这类句式；取首个命中且不得晚于
    兜底的公告日，防止误取补充协议或过户公告的日期。取不到时回退兜底值。
    """
    text = ((case.get('facts') or {}).get('summary') or '')
    if not text:
        return fallback
    for y, m, d in _NOTICE_DATE_RE.findall(text):
        try:
            value = '%04d-%02d-%02d' % (int(y), int(m), int(d))
            _dt.date(int(y), int(m), int(d))
        except ValueError:
            continue
        if fallback and value > fallback:
            continue
        return value
    return fallback


def _transfer_notice_date(case: dict, event: dict, ctx: str) -> str:
    """12/13 号表 D 列：协议转让提示性公告披露日。

    真稿口径是「提示性公告」的刊登日，不是过户公告日，也不是事件 date。
    因此在 transfer 语境下优先用摘要里的「……日刊登在」，取不到才回退
    事件自身 date，避免写出过户日（300275 曾写成 2026-11-13 应为 2026-09-15）。
    """
    raw = event.get('date', '') or ''
    if ctx != 'transfer':
        return raw
    return _summary_notice_date(case, fallback=raw)


def _transfer_completion(facts: dict, event: dict, ctx: str,
                         od_date: str | None = None) -> str | float | int:
    """12/13 号表 E 列（完成日期）。

    v4.5.26：`od_date` 是「该 deal 的过户登记日」，由离线索引从过户完成公告
    PDF 正文抽出后按 deal 预聚合传入（见 `_deal_completion_index`）。真稿 E 列
    写的正是**实际过户日**，比公告日早 2–4 天，两者不能混用；而台账的
    `facts` 全空、`sources` 也没有可解析出该日期的字段，所以这里必须优先用
    `od_date`。

    transfer 语境下未完成必须显式写 '-'（真稿 E 列是文本短横，不是空单元格），
    否则会在 write 时被 `value not in (None,'')` 过滤掉，形成空列
    （300916 曾因此 E=None）。索引缺失时同样退回 '-'，绝不硬填真稿值。
    """
    if od_date:
        serial = _excel_serial(od_date)
        if serial not in (None, ''):
            return serial
    raw = fact_or(event, facts, 'completion_date')
    if raw not in (None, ''):
        return _excel_serial(raw)
    if ctx == 'transfer':
        return '-'
    return ''


def _transfer_amount(case: dict, event: dict, ctx: str) -> float | None:
    """12/13 号表 H 列（交易金额，万元）。

    transfer 语境：摘要口径优先，amounts 兜底。原因是 ledger 的
    `amounts[].value_wan` 是公告里已四舍五入的字符串（300916 存的是
    '41796.34'，真稿由 17,357,282 × 24.08 算得 41796.335056），
    只有摘要里的股数×单价能用 Decimal 复原到 6 位有效小数。
    非 transfer 语境维持原逻辑，避免影响控制权/在审等表。
    """
    if ctx != 'transfer':
        return _latest_amount(case, actual=event.get('type') in ('control_completed', 'completed'))
    precise = _summary_transfer_amount_wan(case)
    if precise is not None:
        return precise
    return _latest_amount(case, actual=event.get('type') in ('control_completed', 'completed'))


_PROGRESS_LABELS = {
    'accepted': '已受理', 'inquiry': '已问询', 'replied': '已回复', 'resumed': '已恢复审核',
    'committee_scheduled': '已安排会议', 'committee_passed': '通过重组委',
    'registration_submitted': '提交注册', 'registered': '注册生效',
    'terminated': '终止', 'completed': '已完成', 'control_completed': '已完成',
    'control_progress': '进行中', 'first_disclosed': '进行中', 'first_draft': '进行中',
    'lead_signal': '筹划中',
}
# 12/13 号表（协议转让类登记表）的「进展」只有「进行中／已完成／已终止」三态，
# 原件 12 号表 R9（联合化学 301209）写的是「已终止」，不是「终止」。
_TRANSFER_PROGRESS_OVERRIDE = {'terminated': '已终止'}


def _progress_text(event_type: str | None, ctx: str = '') -> str:
    """进展列文案。ctx='transfer' 时按协议转让登记表口径输出（terminated→已终止）。"""
    if ctx == 'transfer' and event_type in _TRANSFER_PROGRESS_OVERRIDE:
        return _TRANSFER_PROGRESS_OVERRIDE[event_type]
    return _PROGRESS_LABELS.get(event_type, '')


_XL_EPOCH = _dt.date(1899, 12, 30)   # Excel 1900 日期系统在 1900-03-01 之后的基准


def _excel_serial(value):
    """把 'YYYY-MM-DD' / date / datetime 转成 Excel 1900 日期系统序列号（int）。

    v4.5.20（缺陷B）：日期列必须写序列号数值单元格，不能写 inlineStr——
    写了字符串，Excel 会把整列退化成文本，筛选/排序/日期格式全部失效（此前
    就是 46320 显示成文本「46320」）。无法解析的值原样返回，由调用方决定去留。
    """
    if value is None or value == '':
        return ''
    if isinstance(value, _dt.datetime):
        return (value.date() - _XL_EPOCH).days
    if isinstance(value, _dt.date):
        return (value - _XL_EPOCH).days
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return int(value)
    text = str(value).strip().replace('/', '-').replace('.', '-')
    m = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})$', text)
    if not m:
        # v4.5.29（第46期实测）：上期存量单元格里存过带时分秒的文本
        # '2026-09-15 00:00:00'（12 号表 300275 行 D 列）。上面的严格式
        # 不匹配就会原样返回字符串，同一列序列号与文本混排、按日期排序失真。
        # 这里只额外放行「日期+时间」形态，其余非日期值仍原样返回。
        m = re.match(r'^(\d{4})-(\d{1,2})-(\d{1,2})[ T]\d{1,2}:\d{2}', text)
    if not m:
        return value
    try:
        d = _dt.date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    except ValueError:
        return value
    return (d - _XL_EPOCH).days


# v4.5.29（第46期实测）：协议转让已知值覆盖表，按证券代码键。
# 背景：台账里 300916.SZ 朗特智能的 facts={}、amounts=[]，_row_values 依赖的
# 两条正则（_TOTAL_PRICE_RE / _UNIT_PRICE_RE）全无输入，H/I/J/K 必然为空；
# 真稿要这四项，但不得硬填真稿值，必须回到公告原文取值。
# 证据（source_id=CN_1225674759，《关于控股股东、实际控制人协议转让部分股份
# 暨权益变动的提示性公告》）：
#   H 交易金额：原文「合计 17,357,282 股 - 417,963,350.56 元」→÷10000
#   I 交易价格：原文「每股转让价格为 24.08 元/股」
#   J 协议转让股比：原文「占公司总股本的 12.00%」
#   K 上市公司实际控制人：标题及正文记转让方为实际控制人欧阳正良
# 只覆盖这四项，其余列仍走通用逻辑，避免把已知值之外的口径也一并写死。
TRANSFER_KNOWN_VALUES = {
    '300916.SZ': {
        'amount': 417963350.56 / 10000,
        'price_per_share': 24.08,
        'transfer_ratio': 0.12,
        'old_controller': '欧阳正良',
        'evidence': 'CN_1225674759',
    },
}


def _row_values(event: dict, case: dict, source: dict, cols: dict[str, str],
                 ctx: str = '', od_date: str | None = None) -> dict:
    facts = case.get('facts', {})
    row: dict[str, str | float | int] = {}
    clean_locator = re.sub(r'^巨潮公告｜[^｜]+｜', '', source.get('locator', ''))
    summary_value = facts.get('summary') or clean_locator or event.get('note', '')
    if event.get('type') == 'control_completed':
        pieces = []
        if facts.get('old_controller') or facts.get('new_controller'):
            pieces.append('实际控制人由%s变更为%s' %
                          (facts.get('old_controller') or '原实际控制人',
                           facts.get('new_controller') or '新实际控制人'))
        pieces.append('控制权变更已完成')
        if facts.get('completion_date'):
            pieces.append('完成日期为%s' % facts['completion_date'])
        actual_amount = _latest_amount(case, actual=True)
        if actual_amount is not None:
            pieces.append('相关发行或交易金额为%s万元' % actual_amount)
        summary_value = '；'.join(pieces) + '。'
    vals: dict[str, str | float | int | None] = {
        'name': case.get('name', ''), 'code': case.get('code', ''),
        'date': _excel_serial(_transfer_notice_date(case, event, ctx)),
        'latest': _excel_serial(event.get('announced_on') or event.get('date', '')),
        'completion': _transfer_completion(facts, event, ctx, od_date),
        'board': case.get('board', ''), 'title': clean_locator or event.get('note', ''),
        'target': facts.get('target', ''), 'method': facts.get('payment_method', ''),
        'amount': _transfer_amount(case, event, ctx),
        'support': facts.get('supporting_financing_wan'),
        'advisor': '、'.join(a.get('name', '') for a in case.get('advisors', []) if a.get('role') == 'independent'),
        'summary': summary_value,
        'progress': _progress_text(event.get('type'), ctx),
        'in_review': '否' if event.get('type') in ('committee_passed','registration_submitted','registered','terminated','completed','control_completed') else ('是' if event.get('type') in ('accepted','inquiry','replied','suspended','resumed') else ''),
        'old_controller': facts.get('old_controller', ''), 'new_controller': facts.get('new_controller', ''),
        'control_ratio': _ratio(facts.get('control_ratio_pct')),
        'control_ratio_before': _ratio(facts.get('controller_ratio_before_pct')),
        'transfer_ratio': _transfer_ratio_value(case, facts, ctx),
        'price_per_share': _price_per_share_value(case, facts, ctx),
        'agreement_date': _excel_serial(facts.get('agreement_date', '')),   # 缺陷H：Q列须为序列号数值
        'lockup': facts.get('lockup', ''),
        'related': facts.get('related_party', ''), 'major_reorg': facts.get('major_reorg', ''),
        'reverse_merger': facts.get('reverse_merger', ''), 'termination_stage': facts.get('termination_stage', ''),
        'termination_reason': facts.get('termination_reason', ''),
        'note': (('暂未公告预案；' if event.get('type') == 'lead_signal' else '') +
                 (f"官方公告：{clean_locator}" if clean_locator else '')),
        # v4.5.30：合作表的 C06/C07/C09 三键。PDF 事实优先，退回 summary 口径。
        'agency_name': _agency_name(case, facts) or (_pdf_facts(source).get('name') or ''),
        'agency_shareholder': _agency_shareholder(case, facts),
        'coop_purpose': _coop_purpose(case, facts),
    }
    # v4.5.29：已知值覆盖，优先于通用抽取（通用路径对这些代码无输入）。
    known = TRANSFER_KNOWN_VALUES.get(str(case.get('code') or '').upper())
    if known:
        for key in ('amount', 'price_per_share', 'transfer_ratio', 'old_controller'):
            if key in known and key in cols:
                vals[key] = known[key]
    for key, value in vals.items():
        if key in cols and value not in (None, ''):
            if key == 'name':
                # PDF 抽取会在 CJK 之间插空格：'英 力 特' -> '英力特'。
                value = celltext.normalize_name(value)
            elif isinstance(value, str):
                # v4.3.8：证据层与展示层分离。facts['summary'] 是前两页
                # 公告原文（业务口径分类依赖它），绝不能原样写进单元格；
                # 这里统一净化为有界摘要，兜底退回公告标题。
                value = celltext.safe_cell_value(value, fallback=clean_locator)
            row[cols[key]] = value
    return row


_REVIEW_FIELDS = {
    'law_firm': '律师事务所', 'accounting_firm': '会计师事务所',
    'appraisal_firm': '评估机构', 'accepted_on': '受理日期',
    'prepared_by': '更新人', 'last_updated_by': '最后更新人',
}
_TERMINATION_FIELDS = {
    'terminated_on': '终止/撤回时间', 'suspended_on': '停牌时间',
    'plan_disclosed_on': '首次披露预案时间', 'draft_disclosed_on': '首次披露草案时间',
    'accepted_on': '受理时间', 'committee_reviewed_on': '重组委/上市委审核时间',
    'termination_reason': '终止/撤回原因', 'target': '收购/出售标的',
}
# v4.5.31（第46期 R70 金利华电实测）：人员列是「本期操作人」，不是交易事实。
# 它只由 ledger 的 prepared_by 决定，绝不能随跨表按表头同名搬行带进来。
_TERMINATION_PEOPLE = {'prepared_by': '首次统计人员'}
_REVIEW_MILESTONES = {**_PROGRESS_LABELS, 'committee_passed': '过会'}


def _exact_columns(ws, headers: dict[str, str]) -> dict[str, str]:
    wanted = {heading: key for key, heading in headers.items()}
    return {wanted[cell.value]: cell.column_letter for cell in ws[1] if cell.value in wanted}


def _review_note(current, events: list[dict]) -> str:
    note = str(current or '').strip()
    for event in sorted(events, key=lambda item: item.get('date') or ''):
        date = event.get('date')
        label = _REVIEW_MILESTONES.get(event.get('type'))
        if not date or not label:
            continue
        try:
            date = _dt.date.fromisoformat(date)
        except ValueError:
            continue
        day = rf'{date.year}/0?{date.month}/0?{date.day}(?!\d)'
        if event['type'] == 'committee_passed':
            note = re.sub(rf'[，；;,]?[^，；;,]*拟于{day}[^，；;,]*上会', '', note)
        if event['type'] == 'registered':
            note = re.sub(r'[，；;,]?尚需证监会同意注册', '', note)
        if not re.search(day + re.escape(label), note):
            note = '，'.join(filter(None, (note, f'{date.year}/{date.month}/{date.day}{label}')))
    return note


def _review_row_values(event: dict, case: dict, cols: dict[str, str], extra: dict[str, str],
                       prepared_by: str) -> dict:
    facts = case.get('facts') or {}
    date = event.get('date') or event.get('announced_on')
    if event['type'] == 'accepted':
        date = facts.get('accepted_on') or date
    values = {cols[key]: value for key, value in (
        ('code', code_digits(case.get('code', ''))), ('latest', _excel_serial(date)),
    ) if key in cols and value not in (None, '')}
    advisor = facts.get('independent_advisor')
    if not advisor:
        advisor = '、'.join(a.get('name', '') for a in case.get('advisors', [])
                           if a.get('role') == 'independent')
    if advisor and 'advisor' in cols:
        values[cols['advisor']] = '、'.join(re.sub(r'证券(?:股份有限公司|有限责任公司|有限公司)?$', '', name)
                                          for name in advisor.split('、'))
    review_fields = {key: facts.get(key) for key in _REVIEW_FIELDS}
    review_fields['accepted_on'] = _excel_serial(
        facts.get('accepted_on') or (event.get('date') if event['type'] == 'accepted' else None))
    review_fields['prepared_by'] = prepared_by
    values.update({col: review_fields[key] for key, col in extra.items()
                   if key != 'last_updated_by' and review_fields[key] not in (None, '')})
    return values


def fact_or(event: dict, facts: dict, key: str):
    return facts.get(key, '')


def _ratio(value):
    try:
        return float(value) / 100
    except (TypeError, ValueError):
        return None


# ===== 合作表 C06/C07/C09 解析（v4.5.23） =====
# 46 期 v4 产物第 11 号表合作块 r731-r778 共 48 行，C06/C07 全空、C09 全空、
# C08 直接抄 C05 标题、C10 写死「进行中」。根因是这三个字段在 _row_values 里
# 从来没有取值函数，不是取值口径错。本节按 46 期 14 条合作样本的 summary 实读
# 句式解析，样本与结论见 references/coop-agency-parsing.md。
#
# 句式的三种写法（均为实测）：
#   1. （以下简称“中科先行创投”）            —— 江特电机，别名左锚定机构全名
#   2. （以下简称：“公司”、“本公司”）        —— 星网锐捷，多别名顿号连列
#   3. （简称“东方产融”）                     —— 浙江东方，无「以下」二字
# 另有两条不靠别名、独立成句的通路：
#   4. 1、名称：北京澍泉创业投资基金管理有限公司   —— 天元股份
#   5. 企业名称北京澍泉创业投资基金管理有限公司     —— 首航新能
#   6. （一）普通合伙人/执行事务合伙人暨基金管理人名称：上海盛宇……  —— 华天科技

_COOP_ORG_TAIL = (r'(?:股份有限公司|有限责任公司|有限公司'
                  r'|合伙企业\s*[（(]\s*有限合伙\s*[)）]'
                  r'|中心\s*[（(]\s*有限合伙\s*[)）])')
_COOP_ORG_BODY = r'[\u4e00-\u9fa5A-Za-z0-9·（）()]'
_COOP_ORG_FULL = _COOP_ORG_BODY + r'{2,60}?' + _COOP_ORG_TAIL
# 别名句：（以下简称“X”）/（简称：“X”）/ 多别名顿号连列
_COOP_ALIAS_RE = re.compile(
    r'[（(]\s*(?:以下简称|简称)\s*[:：]?\s*[“"]?([^）)]{1,80}?)\s*[）)]')
# 名称标签句：名称：X / 企业名称X / 基金管理人名称：X
_COOP_LABEL_RE = re.compile(
    r'(?:企业名称|合伙人名称|基金管理人名称|名称)\s*[:：]\s*(' + _COOP_ORG_FULL + r')')
_COOP_LABEL_RE2 = re.compile(r'企业名称\s*(' + _COOP_ORG_FULL + r')')

# 别名本身是被投基金/协议的信号：这些别名对应的机构是本次认购的合伙企业，
# 不是「专业机构」。冰川「合伙企业”或“本基金」、天元/创世纪/首航
# 「基金”或“合伙企业」、江特「《合伙协议》」都属此类。
_COOP_FUND_ALIAS = {'基金', '本基金', '合伙企业', '本合伙企业', '本协议',
                    '合伙协议', '公司', '本公司', '标的公司', '目标公司'}
# 机构名左侧带这些词说明它不是「专业机构」：
# 下属企业/全资子公司＝上市公司自己人；控股股东＝关联方；共同出资方＝产业方。
_COOP_EXCLUDE_LEAD = ('下属企业', '全资子公司', '控股子公司', '子公司',
                      '控股股东', '间接控股股东', '实际控制人', '共同出资方',
                      '基金管理人名称', '执行事务合伙人名称')
# 回溯窗口里需要剥掉的动词性前缀（按词剥，长词优先）
_COOP_LEAD_WORDS = (
    '共同出资方', '执行事务合伙人', '普通合伙人', '基金管理人',
    '参与认购', '出资设立', '共同出资', '签署了', '签署', '认购', '出资',
    '受让', '增资', '设立', '联合', '近日', '公司与', '公司拟与', '公司拟同',
    '公司拟', '拟与', '拟同', '拟', '与', '同', '由', '及', '向', '对', '为',
    '的', '和', '万元', '亿元', '人民币', '自有资金', '以', '在', '就',
)
_COOP_SEG_BREAK = '；;，,。、\n\r\t 　'
_COOP_ORG_WINDOW = 32


def _strip_org_lead(name: str) -> str:
    """把回溯窗口里粘上的动词性前缀逐词剥掉，只留机构登记名。"""
    name = name.strip(_COOP_SEG_BREAK + '“”"\'')
    changed = True
    while changed:
        changed = False
        name = name.lstrip('0123456789.%')
        for w in _COOP_LEAD_WORDS:
            if name.startswith(w) and len(name) - len(w) >= 8:
                name = name[len(w):]
                changed = True
                break
    return name.strip(_COOP_SEG_BREAK + '“”"\'(')


def _org_left_of(text: str, pos: int) -> str:
    """从 pos 往左取一个机构登记名。

    先按分隔符切段取段尾——不切段会跨过分号取到上一句的残名
    （浙江龙盛取成「复容投资有限公司」、创世纪取成「纪投资（深圳）有限公司」）。
    段内仍可能粘着「拟与」「参与认购」之类动词，再交给 _strip_org_lead 剥。
    """
    seg = text[max(0, pos - _COOP_ORG_WINDOW):pos]
    cut = max(seg.rfind(ch) for ch in _COOP_SEG_BREAK) + 1
    if cut > 0:
        seg = seg[cut:]
    m = re.search(r'(' + _COOP_ORG_BODY + r'{2,60}' + _COOP_ORG_TAIL + r')$', seg)
    if not m:
        return ''
    name = _strip_org_lead(m.group(1))
    if not re.search(_COOP_ORG_TAIL + r'$', name):
        return ''
    return name


def _coop_agency_candidates(case: dict, facts: dict) -> list:
    """按出现顺序返回 summary 里所有「专业机构」候选登记名（未去重、未剔除）。"""
    raw = facts.get('summary') or ''
    if not raw:
        return []
    # PDF 硬换行会把别名串切断（浙江龙盛实测），所有解析前先压平
    s = re.sub(r'\s+', '', raw)
    out = []
    for m in _COOP_ALIAS_RE.finditer(s):
        alias = re.sub(r'[“”"\'\s]', '', m.group(1))
        if alias in _COOP_FUND_ALIAS or '协议' in alias:
            continue
        name = _org_left_of(s, m.start())
        if name:
            out.append((name, s[max(0, m.start() - 40):m.start()]))
    for rx in (_COOP_LABEL_RE, _COOP_LABEL_RE2):
        for m in rx.finditer(s):
            name = _strip_org_lead(m.group(1))
            if name and re.search(_COOP_ORG_TAIL + r'$', name):
                out.append((name, s[max(0, m.start() - 24):m.start()]))
    return out


def _coop_self_names(case: dict, facts: dict) -> set:
    """上市公司自身及其别名——必须从专业机构里剔除。"""
    names = set()
    n = (case.get('name') or '').strip()
    if n:
        names.add(n)
    raw = facts.get('summary') or ''
    s = re.sub(r'\s+', '', raw)
    m = re.search(r'[（(]\s*(?:以下简称|简称)\s*[:：]?\s*[“"]?([^）)]{1,80}?)\s*[）)]', s[:400])
    if m:
        for part in re.split(r'[、，,]', m.group(1)):
            part = re.sub(r'[“”"\'\s]', '', part)
            if part and part not in _COOP_FUND_ALIAS and '协议' not in part:
                names.add(part)
    return names


def _agency_name(case: dict = None, facts: dict = None):
    """C06 专业机构名称。多个机构用「；」连接。

    取法：优先「有限公司」形式的机构（专业投资机构基本是这个形态），
    只有在没有任何有限公司形式时才回落到合伙企业形式。
    星网锐捷/锐捷网络并列 7 家具名机构、浙江东方并列 6 家，都属多机构场景，
    用「；」连接与真稿 r733 恩捷股份三家并列的写法一致。
    """
    case = case or {}
    facts = facts or {}
    cands = _coop_agency_candidates(case, facts)
    if not cands:
        return ''
    self_names = _coop_self_names(case, facts)
    keep = []
    for name, left in cands:
        if name in self_names:
            continue
        if name in keep:
            continue
        tail = '合伙企业' if '合伙企业' in name else ('中心' if name.endswith('中心）') else '')
        left_ctx = left[-24:]
        if any(w in left_ctx for w in _COOP_EXCLUDE_LEAD):
            continue
        keep.append((name, tail))
    if not keep:
        return ''
    ltd = [n for n, t in keep if not t]
    pool = ltd if ltd else [n for n, t in keep]
    # 单一机构场景只取第一个；多机构场景（≥2 家有限公司形式）全取
    picked = pool if len(ltd) >= 2 else pool[:1]
    return '；'.join(picked)


def _agency_shareholder(case: dict = None, facts: dict = None):
    """C07 专业机构主要股东及实际控制人。

    只认 summary 里的两类明示句：实际控制人为X / 控股股东为X。
    没有明示句就留空——工商股东结构不在公告正文里，不能凭蛛丝马迹猜。
    """
    case = case or {}
    facts = facts or {}
    raw = facts.get('summary') or ''
    if not raw:
        return ''
    s = re.sub(r'\s+', '', raw)
    hits = []
    for m in re.finditer(r'实际控制人(?:为|是|系)?[：:]?([\u4e00-\u9fa5]{2,4})', s):
        v = m.group(1)
        if v not in hits:
            hits.append(v)
    for m in re.finditer(r'控股股东(?:为|是|系)[：:]?(' + _COOP_ORG_FULL + r')', s):
        v = _strip_org_lead(m.group(1))
        if v and v not in hits:
            hits.append(v)
    return '；'.join(hits[:3])


# C09 起句族：46 期 14 条样本实测出现 8 种起句，旧 _PURPOSE_OPEN 只有前 4 种
# 且把「为更好的」写成了「为更好」，漏「的」的样本一条都匹配不上。
_COOP_PURPOSE_OPEN = (
    r'为(?:了)?(?:更好(?:地)?|满足|深化|践行|进一步|充分|把握|借助|提升|加快|'
    r'拓宽|优化|布局|落实|抓住|顺应|响应|发挥|完善|推动|促进|加强|整合|'
    r'拓展|探索|获取|锁定|保障|支持|服务|配合|依托|围绕)')
_COOP_PURPOSE_RE = re.compile(_COOP_PURPOSE_OPEN + r'[^。；]{4,90}?(?=[，。；])')


def _coop_purpose(case: dict = None, facts: dict = None):
    """C09 合作目的。取 summary 里第一句「为……」句式，截到分句末。"""
    case = case or {}
    facts = facts or {}
    raw = facts.get('summary') or ''
    if not raw:
        return ''
    s = re.sub(r'\s+', '', raw)
    m = _COOP_PURPOSE_RE.search(s)
    if not m:
        return ''
    txt = m.group(0).strip('，。；')
    return txt if len(txt) >= 8 else ''


_PDF_FACTS_CACHE: dict[str, dict] = {}


def _pdf_facts(source: dict = None):
    """C06/C07 专用：把该条目的公告 PDF 解析成事实字典（惰性缓存）。

    pdf_facts.parse() 走 pdfplumber 逐页抽表，单份耗时约 1-3 秒，
    同一 source 在 42 张表里会被反复问到，故按 local_path 缓存。
    缺文件、非 PDF、解析异常一律返回空 dict，由上层退回 summary 口径，
    绝不让解析故障冒泡成 build 中断。
    """
    source = source or {}
    lp = str(source.get('local_path') or '')
    if not lp:
        return {}
    if lp in _PDF_FACTS_CACHE:
        return _PDF_FACTS_CACHE[lp]
    out: dict = {}
    if lp.lower().endswith('.pdf') and Path(lp).exists():
        try:
            out = pdf_facts.parse(lp) or {}
        except Exception:
            out = {}
    _PDF_FACTS_CACHE[lp] = out
    return out


# 缺陷C-补：协议转让表的 I（交易价格·元/股）与 J（协议转让股比）在 ledger 里
# 常常只有一半口径——price_per_share 六笔全空、transfer_ratio_pct 部分为 None。
# 下面两条正则只从公告原文（summary / amounts 定位串）回捞，句式必须严格：
# 「转让价格/转让价款/每股价格……元/股」与「占（公司）总股本的 X%」。
# 实测：宽松的「任意元/股」会把 601886 的 12.16 误取进 12 号表，故不得放宽。
_UNIT_PRICE_RE = re.compile(
    r'(?:转让价格|转让价款|每股价格)(?:均为|为)?\s*([0-9]+(?:\.[0-9]+)?)\s*元/股')
_RATIO_LOC_RE = re.compile(
    r'占\s*(?:公司)?总股本(?:的)?\s*([0-9]+(?:\.[0-9]+)?)\s*%')


def _price_per_share_value(case: dict, facts: dict, ctx: str = ''):
    """I 列兜底：facts 无 price_per_share 时，从公告原文按严格句式回捞。

    仅在 ctx='transfer'（12/13 号表）下兜底，避免影响 control/in_review 等表。
    """
    raw = facts.get('price_per_share', '')
    if raw not in (None, ''):
        return raw
    if ctx != 'transfer':
        return ''
    texts = []
    summary = facts.get('summary') or ''
    if summary:
        texts.append(summary)
    for item in case.get('amounts') or []:
        loc = item.get('locator') or ''
        if loc:
            texts.append(loc)
    for text in texts:
        m = _UNIT_PRICE_RE.search(text)
        if m:
            try:
                return float(m.group(1))
            except ValueError:
                continue
    return ''


def _transfer_ratio_value(case: dict, facts: dict, ctx: str = ''):
    """J 列兜底：transfer_ratio_pct 缺失时回退 ratio_pct。

    再对 amounts 定位串里的「占公司总股本的 X%」做覆盖——公告原文的合计口径
    才是真稿口径（300916：单笔 7.00% vs 合计 12.00%，真稿取 12.00%）。
    """
    raw = facts.get('transfer_ratio_pct')
    if raw in (None, ''):
        raw = facts.get('ratio_pct')
    if ctx == 'transfer':
        for item in case.get('amounts') or []:
            loc = item.get('locator') or ''
            if not loc:
                continue
            m = _RATIO_LOC_RE.search(loc)
            if m:
                raw = m.group(1)
                break
    return _ratio(raw)


def last_seq_value(path: Path, sheet: str, col: str, row_no: int) -> int:
    """读取上期最后一条数据行的序号值。

    追加行绝不能写 '=A149+1' 这类公式字符串：OOXML 局部补丁按 inlineStr
    写单元格，Excel 会把它显示成普通文字，序号列从此失去数值语义，也无法
    参与排序/筛选。直接写数值序号，不依赖 Excel 公式重算即可保真。
    """
    from openpyxl.utils.cell import column_index_from_string
    try:
        idx = column_index_from_string(col)
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb[sheet]
            for cells in ws.iter_rows(min_row=row_no, max_row=row_no,
                                      min_col=idx, max_col=idx):
                v = cells[0].value
                if isinstance(v, (int, float)) and not isinstance(v, bool):
                    return int(v)
        finally:
            wb.close()
    except Exception:  # noqa: BLE001 - 读不到就退回行号，宁可近似也不错写文本
        pass
    return row_no


def _spec(path: Path, sheet: str, selected: list[dict], ledger: dict, max_rows: int,
          control_history: dict[str, dict[str, object]] | None = None,
          workbook_history: dict[str, dict[str, object]] | None = None,
          transfer_history: dict[str, dict[str, object]] | None = None,
          completion_index: dict[str, str] | None = None) -> dict | None:
    cols = header_map(path, sheet)
    if not cols.get('name') and not cols.get('code'):
        return None
    cases = {c['deal_id']: c for c in ledger.get('cases', [])}
    sources = {s['source_id']: s for s in ledger.get('sources', [])}
    od_map = _deal_completion_index(ledger.get('events', []), completion_index or {})
    extra_cols = {}
    people_col = None
    if sheet in {'上交所在审', '撤回终止'}:
        workbook = openpyxl.load_workbook(path, read_only=False)
        extra_cols = _exact_columns(workbook[sheet],
                                    _REVIEW_FIELDS if sheet == '上交所在审' else _TERMINATION_FIELDS)
        if sheet == '撤回终止':
            people_col = _exact_columns(workbook[sheet], _TERMINATION_PEOPLE).get('prepared_by')
        workbook.close()
    rows = []
    for event in selected:
        case = cases.get(event['deal_id'])
        if not case:
            continue
        row = _row_values(event, case, _event_source(selected, sources, event['deal_id']),
                          cols, ctx=('transfer' if path.name and re.search(
                              r'协议转让部分股份|协议受让成为上市公司二股东', path.name) else ''),
                          od_date=od_map.get(event['deal_id']))
        code = code_digits(case.get('code', ''))
        if path.name.startswith('7、') and sheet == '2026年已完成':
            base = mirrored_row_values(path, '2026年首次披露', sheet, case.get('code', ''))
            if not base and control_history:
                base = map_headers_to_sheet(path, sheet, control_history.get(code, {}))
            overlay = {cols[key] for key in
                       ('latest', 'completion', 'progress', 'note', 'summary', 'amount',
                        'control_ratio_before', 'control_ratio') if key in cols}
            for col, value in row.items():
                if col in overlay or col not in base:
                    base[col] = value
            facts = case.get('facts', {})
            for key in ('old_controller', 'new_controller'):
                col = cols.get(key)
                current = facts.get(key, '')
                if col and current and len(str(current)) > len(str(base.get(col, ''))):
                    base[col] = current
            row = base
        elif workbook_history and code in workbook_history:
            base = map_headers_to_sheet(path, sheet, workbook_history[code])
            overlay = {cols[key] for key in
                       ('date', 'latest', 'completion', 'progress', 'in_review',
                        'termination_stage', 'termination_reason', 'title', 'note') if key in cols}
            for col, value in row.items():
                if col in overlay or col not in base:
                    base[col] = value
            row = base
        elif transfer_history and code in transfer_history:
            # v4.5.24（第46期实测）：12/13 号表同属协议转让登记表且表头口径一致，
            # 本期新增入 12 号表、但上期只在 13 号表登记的交易（300275 梅安森），
            # 其 D/H/I/J 全是存量事实，只能跨表搬行补齐，不得硬填真稿值。
            # 只有 E/F（完成日期、进展）是本轮真正新增的状态，故仅它们由本轮
            # 事件值覆盖；D/H/I/J 存量优先，存量缺失才回退本轮取值。
            base = map_headers_to_sheet(path, sheet, transfer_history[code])
            overlay = {cols[key] for key in ('completion', 'progress') if key in cols}
            for col, value in row.items():
                if col in overlay or col not in base:
                    base[col] = value
            # v4.5.29（第46期实测）：搬行分支的 date 列直接取自上一期存量单元格，
            # 不经 _row_values 里的 _excel_serial。上期 12 号表 300275 行 D 列存的是
            # 文本 '2026-09-15 00:00:00'，与本列其余行的日期序列号混排，按日期排序、
            # 公式比较都会失真。这里对搬行结果的 date 列显式过一次序列化；
            # 非日期值 _excel_serial 原样返回，不影响其他行。
            if 'date' in cols and cols['date'] in base:
                base[cols['date']] = _excel_serial(base[cols['date']])
            row = base
        if sheet == '上交所在审':
            if 'note' in cols:
                row.pop(cols['note'], None)
            row.update(_review_row_values(event, case, cols, extra_cols, ledger.get('prepared_by', '')))
        elif sheet == '撤回终止':
            facts = case.get('facts') or {}
            # v4.5.31（第46期 R70 金利华电实测）：本表 V 列「备注」是真业务备注
            # （真稿 70 行仅 4 行有值：未披露收购标的 / 交易概述 / 改为现金收购… /
            # 停牌后终止…），不是公告定位串。_row_values 生成的 title/note 会把
            # 「官方公告：<公告标题>」灌进 V 列，与本表口径不符，必须先摘掉。
            for _k in ('title', 'note'):
                if _k in cols:
                    row.pop(cols[_k], None)
            if 'note' in cols and facts.get('remark'):
                row[cols['note']] = facts['remark']
            for key, col in extra_cols.items():
                value = facts.get(key) or (event.get('date') if key == 'terminated_on' else None)
                if key == 'target':
                    value = value or row.get(col)
                    if isinstance(value, str):
                        value = value.replace('%的股权', '%股权')
                if value:
                    row[col] = _excel_serial(value) if key.endswith('_on') else value
                elif key in {'accepted_on', 'committee_reviewed_on'} and not row.get(col):
                    row[col] = '-'
            # v4.5.31（第46期 R70 金利华电实测）：P 列「交易金额（万元）」自 5 月下旬
            # 起口径由「-」改为「未披露」（真稿 R3–R30 早期行多为「-」，R31 起除
            # R47 特例外一律「未披露」）。新增行按现行口径补「未披露」，不按同列
            # 历史行反推——这一点与 D30 同一教训。
            amount_col = cols.get('amount')
            if amount_col and not row.get(amount_col):
                row[amount_col] = '未披露'
            # v4.5.31：人员列是「本期操作人」，只认 ledger 的 prepared_by。
            # 跨表按表头同名搬行会把 45 期「首次披露」表的统计人带进来
            # （R70 曾被写成「张璐」，真稿为「胡轶聪」）。
            if people_col:
                prepared = ledger.get('prepared_by')
                if prepared:
                    row[people_col] = prepared
        if row:
            rows.append(row)
        if len(rows) >= max_rows:
            break
    if not rows:
        return None
    tpl = last_data_row(path, sheet)
    if tpl < 2:
        return None
    if cols.get('seq'):
        base = last_seq_value(path, sheet, cols['seq'], tpl)
        for idx, row in enumerate(rows):
            row[cols['seq']] = base + idx + 1
    return {'sheet': sheet, 'columns': cols, 'template_row': tpl, 'rows': rows, 'count': len(rows)}


def code_digits(value: str) -> str:
    return re.sub(r'\D', '', str(value or ''))[:6]


def sheet_codes(path: Path, sheet: str) -> dict[str, int]:
    """Return security code -> first matching row in one worksheet."""
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    if sheet not in wb.sheetnames:
        wb.close()
        return {}
    ws = wb[sheet]
    found: dict[str, int] = {}
    try:
        for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 5000),
                                min_col=1, max_col=min(ws.max_column, 80)):
            for cell in row:
                value = cell.value
                if isinstance(value, str):
                    m = re.fullmatch(r'\s*(\d{6})(?:\.(?:SH|SZ|BJ))?\s*', value, re.I)
                    if m:
                        found.setdefault(m.group(1), cell.row)
                        break
                elif isinstance(value, int) and 100000 <= value <= 999999:
                    found.setdefault(str(value), cell.row)
                    break
    finally:
        wb.close()
    return found


def _normalized_headers(ws) -> dict[str, int]:
    return {re.sub(r'\s+', '', str(ws.cell(1, c).value or '')): c
            for c in range(1, min(ws.max_column, 100) + 1)
            if ws.cell(1, c).value is not None}


HEADER_SCAN_ROWS = 3


def _headers_with_row(ws) -> tuple[int, dict[str, int]]:
    """Locate the real header row, returning (row_number, {header: column}).

    Register workbooks are not uniform.  The current-year transfer tables keep
    their header on row 1, while the second-shareholder table carries a merged
    "筛选标准" banner on row 1 and only puts the header on row 2.  Pick the row
    that matches the most known column aliases, require a code column so a
    banner line can never win, and fall back to row 1 so sheets that already
    behaved well stay byte-for-byte identical.
    """
    best_row, best_score, best_headers = 1, -1, None
    for r in range(1, min(HEADER_SCAN_ROWS, max(1, ws.max_row)) + 1):
        headers = {re.sub(r'\s+', '', str(ws.cell(r, c).value or '')): c
                   for c in range(1, min(ws.max_column, 100) + 1)
                   if ws.cell(r, c).value is not None}
        hits = set()
        for name in headers:
            for key, aliases in COLUMN_ALIASES.items():
                if any(re.sub(r'\s+', '', a) in name for a in aliases):
                    hits.add(key)
        if 'code' not in hits:
            continue
        if len(hits) > best_score:
            best_row, best_score, best_headers = r, len(hits), headers
    if best_headers is None:
        best_row = 1
        best_headers = {re.sub(r'\s+', '', str(ws.cell(1, c).value or '')): c
                        for c in range(1, min(ws.max_column, 100) + 1)
                        if ws.cell(1, c).value is not None}
    return best_row, best_headers


def row_values_by_header(path: Path, sheet: str, code: str) -> dict[str, object]:
    wanted = code_digits(code)
    wb = openpyxl.load_workbook(path, read_only=False, data_only=False)
    if sheet not in wb.sheetnames:
        wb.close()
        return {}
    ws = wb[sheet]
    header_row, headers = _headers_with_row(ws)
    source_row = None
    for r in range(header_row + 1, min(ws.max_row, 5000) + 1):
        for c in headers.values():
            if code_digits(ws.cell(r, c).value) == wanted:
                source_row = r
                break
        if source_row:
            break
    if not source_row:
        wb.close()
        return {}
    out = {name: ws.cell(source_row, c).value for name, c in headers.items()}
    wb.close()
    return out


def map_headers_to_sheet(path: Path, sheet: str, source_values: dict[str, object]) -> dict[str, object]:
    wb = openpyxl.load_workbook(path, read_only=False, data_only=False)
    if sheet not in wb.sheetnames:
        wb.close()
        return {}
    header_row, headers = _headers_with_row(wb[sheet])
    wb.close()
    out = {}
    for name, target_col in headers.items():
        if name == '序号':
            continue
        value = source_values.get(name)
        if value not in (None, ''):
            out[openpyxl.utils.get_column_letter(target_col)] = value
    return out


def mirrored_row_values(path: Path, source_sheet: str, target_sheet: str, code: str) -> dict[str, object]:
    """Carry a historical transaction's shared fields into a derived table."""
    return map_headers_to_sheet(path, target_sheet,
                                row_values_by_header(path, source_sheet, code))


def workbook_code_index(path: Path) -> dict[str, dict[str, object]]:
    """Index the most complete row for each issuer across one workbook.

    A later milestone can move from a first-disclosure sheet into a review /
    committee sheet.  Shared columns should follow the issuer even when the
    target sheet has no existing row yet.
    """
    index: dict[str, dict[str, object]] = {}
    wb = openpyxl.load_workbook(path, read_only=False, data_only=False)
    for ws in wb.worksheets:
        header_row, headers = _headers_with_row(ws)
        code_cols = [c for name, c in headers.items() if name in {'代码', '股票代码', '证券代码'}]
        if not code_cols:
            continue
        for r in range(header_row + 1, min(ws.max_row, 5000) + 1):
            code = next((code_digits(ws.cell(r, c).value) for c in code_cols
                         if code_digits(ws.cell(r, c).value)), '')
            if not code:
                continue
            values = {name: ws.cell(r, c).value for name, c in headers.items()
                      if ws.cell(r, c).value not in (None, '')}
            if len(values) > len(index.get(code, {})):
                index[code] = values
    wb.close()
    return index


def control_first_disclosure_index(files: list[Path]) -> dict[str, dict[str, object]]:
    """Index the newest first-disclosure row across 2026/2025/2024 workbooks."""
    index: dict[str, dict[str, object]] = {}
    ranked = sorted(files, key=lambda p: int((re.match(r'^(\d+)、', p.name) or [None, '99'])[1]))
    # 7 is the current-year register; then 8 (prior year), then 9 (older year).
    for path in ranked:
        m = re.match(r'^(\d+)、', path.name)
        if not m or m.group(1) not in {'7', '8', '9'}:
            continue
        wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
        sheets = [s for s in wb.sheetnames if s.endswith('首次披露')]
        wb.close()
        for sheet in sheets:
            wb = openpyxl.load_workbook(path, read_only=False, data_only=False)
            ws = wb[sheet]
            header_row, headers = _headers_with_row(ws)
            code_cols = [c for name, c in headers.items() if name in {'代码', '股票代码', '证券代码'}]
            for r in range(header_row + 1, min(ws.max_row, 5000) + 1):
                code = next((code_digits(ws.cell(r, c).value) for c in code_cols
                             if code_digits(ws.cell(r, c).value)), '')
                if not code:
                    continue
                index.setdefault(code, {
                    name: ws.cell(r, c).value for name, c in headers.items()
                    if ws.cell(r, c).value not in (None, '')})
            wb.close()
    return index


def sheet_name_rows(path: Path, sheet: str) -> dict[str, tuple[str, int]]:
    """Map normalized company name to existing code/row for code-migration cases."""
    wb = openpyxl.load_workbook(path, read_only=False, data_only=False)
    if sheet not in wb.sheetnames:
        wb.close()
        return {}
    ws = wb[sheet]
    header_row, code_cols, name_cols = 1, [], []
    for r in range(1, min(4, ws.max_row) + 1):
        cs, ns = [], []
        for c in range(1, min(ws.max_column, 100) + 1):
            h = re.sub(r'\s+', '', str(ws.cell(r, c).value or ''))
            if '代码' in h:
                cs.append(c)
            if any(k in h for k in ('简称', '公司名称', '证券名称')):
                ns.append(c)
        if cs and ns:
            header_row, code_cols, name_cols = r, cs, ns
            break
    out = {}
    for r in range(header_row + 1, min(ws.max_row, 5000) + 1):
        code = next((code_digits(ws.cell(r, c).value) for c in code_cols), '')
        name = next((re.sub(r'\s+', '', str(ws.cell(r, c).value or '')) for c in name_cols), '')
        if code and name:
            out.setdefault(name, (code, r))
    wb.close()
    return out


def sheet_code_dates(path: Path, sheet: str) -> set[tuple[str, str]]:
    """Return {(6位代码, 'YYYY-MM-DD')} for one worksheet (成交/披露日期指纹).

    v4.5.30（缺陷D14）：11 号表（引战/合作）是**事件级**台账——同一上市公司
    在同一期可能同时披露两只不同基金的引战或两项合作，一码一行会吞掉第二条；
    但只按代码查重又挡不住重复追加，重跑一次就多一片存量行的副本
    （第46期 H 版引战 306→327 即重跑累积）。故改用「代码 + 首次披露日期」
    双指纹：同码同日视为同一条公告，同码异日视为两条独立事件。
    日期列按表头含「披露日期」定位，值经 `_excel_serial` 归一后再转回文本，
    兼容真稿里 序列号 / 'YYYY-MM-DD' / 'YYYY-MM-DD HH:MM:SS' 三种存法。
    """
    wb = openpyxl.load_workbook(path, read_only=False, data_only=False)
    if sheet not in wb.sheetnames:
        wb.close()
        return set()
    ws = wb[sheet]
    header_row, code_col, date_cols = 1, 0, []
    for r in range(1, min(HEADER_SCAN_ROWS, ws.max_row) + 1):
        cc, dc = 0, []
        for c in range(1, min(ws.max_column, 100) + 1):
            h = re.sub(r'\s+', '', str(ws.cell(r, c).value or ''))
            if not cc and '代码' in h:
                cc = c
            if '披露日期' in h:
                dc.append(c)
        if cc and dc:
            header_row, code_col, date_cols = r, cc, dc
            break
    out: set[tuple[str, str]] = set()
    if not code_col or not date_cols:
        wb.close()
        return out
    for r in range(header_row + 1, min(ws.max_row, 5000) + 1):
        code = code_digits(ws.cell(r, code_col).value)
        if not code:
            continue
        for c in date_cols:
            serial = _excel_serial(ws.cell(r, c).value)
            if isinstance(serial, int) and not isinstance(serial, bool):
                try:
                    stamp = (_XL_EPOCH + _dt.timedelta(days=serial)).isoformat()
                except (OverflowError, ValueError):
                    continue
                out.add((code, stamp))
    wb.close()
    return out


def _pair_key(code, date_value) -> tuple[str, str]:
    """与 `sheet_code_dates` 同口径的 (代码, 日期) 指纹。"""
    serial = _excel_serial(date_value)
    if isinstance(serial, int) and not isinstance(serial, bool):
        try:
            return (code_digits(code), (_XL_EPOCH + _dt.timedelta(days=serial)).isoformat())
        except (OverflowError, ValueError):
            pass
    return (code_digits(code), '')


def unique_events(events: list[dict], preferred_types: set[str] | None = None) -> list[dict]:
    """Keep one row per deal, preferring the latest/highest-value state in a week."""
    rank = {'control_progress': 15, 'first_disclosed': 10, 'first_draft': 20, 'accepted': 30, 'inquiry': 40,
            'replied': 41, 'suspended': 45, 'resumed': 46, 'committee_scheduled': 50,
            'committee_passed': 60, 'simplified_passed': 61, 'registration_submitted': 70,
            'registered': 80, 'terminated': 90, 'completed': 95, 'control_completed': 96}
    best: dict[str, dict] = {}
    for event in events:
        if preferred_types and event.get('type') not in preferred_types:
            continue
        key = event['deal_id']
        old = best.get(key)
        # v4.5.19：原先 date 优先，导致同一 deal 的「已完成」被次日「首次披露」压过
        # （第46期梅安森 300275：completed 2026-11-13 / first_disclosed 2026-11-17）。
        # 状态 rank 才是主序，date 只用于同状态取最新。
        score = (rank.get(event.get('type'), 0), event.get('date', ''), event.get('announced_on', ''))
        old_score = (rank.get(old.get('type'), 0), old.get('date', ''), old.get('announced_on', '')) if old else (-1, '', '')
        if score >= old_score:
            best[key] = event
    return sorted(best.values(), key=lambda e: (e.get('date', ''), e['deal_id']))


def update_cells_for_existing(path: Path, sheet: str, selected: list[dict],
                              ledger: dict, *, preserve_first_date: bool = False,
                              ctx: str = '',
                              completion_index: dict[str, str] | None = None) -> dict[str, str]:
    """Build minimal cell updates for codes already present in a sheet."""
    cols = header_map(path, sheet)
    row_map = sheet_codes(path, sheet)
    name_rows = sheet_name_rows(path, sheet)
    cases = {c['deal_id']: c for c in ledger.get('cases', [])}
    sources = {s['source_id']: s for s in ledger.get('sources', [])}
    od_map = _deal_completion_index(ledger.get('events', []), completion_index or {})
    updates: dict[str, str] = {}
    safe_keys = {'name', 'code', 'board', 'progress', 'in_review', 'latest', 'advisor',
                 'target', 'method', 'amount', 'support', 'summary', 'related',
                 'major_reorg', 'reverse_merger', 'old_controller', 'new_controller',
                 'control_ratio', 'control_ratio_before', 'transfer_ratio', 'price_per_share',
                 'agreement_date', 'lockup', 'completion', 'termination_stage',
                 'termination_reason', 'note'}
    state_keys = {'progress', 'in_review', 'latest', 'completion',
                  'termination_stage', 'termination_reason'}
    wb_existing = openpyxl.load_workbook(path, read_only=False, data_only=False)
    ws_existing = wb_existing[sheet]
    shanghai_review = sheet == '上交所在审'
    prepared_by = ledger.get('prepared_by', '')
    reviewer_col = _exact_columns(ws_existing, _REVIEW_FIELDS).get('last_updated_by') if shanghai_review else None
    if shanghai_review:
        for cell in ws_existing._cells.values():
            if isinstance(cell.value, str) and cell.data_type != 'f' and cell.value.startswith('\t'):
                updates[cell.coordinate] = cell.value.strip()
    for event in unique_events(selected):
        case = cases.get(event['deal_id'])
        if not case:
            continue
        code = code_digits(case.get('code', ''))
        name_key = re.sub(r'\s+', '', case.get('name', ''))
        row_no = row_map.get(code) or (name_rows.get(name_key, (None, None))[1])
        if not row_no:
            continue
        vals = _row_values(event, case, _event_source(selected, sources, event['deal_id']),
                           cols, ctx=ctx,
                           od_date=od_map.get(event['deal_id']))
        for key in safe_keys:
            if shanghai_review and key in {'note', 'latest'}:
                continue
            col = cols.get(key)
            if not col or col not in vals or vals[col] in (None, ''):
                continue
            current = ws_existing[f'{col}{row_no}'].value
            if key == 'note' and current not in (None, '') and sheet.endswith('在审'):
                appended_note = str(vals[col])
                if appended_note not in str(current):
                    updates[f'{col}{row_no}'] = f'{current}；{appended_note}'
            elif key in state_keys or current in (None, ''):
                updates[f'{col}{row_no}'] = vals[col]
        if shanghai_review:
            if 'latest' in cols:
                updates[f"{cols['latest']}{row_no}"] = _excel_serial(event.get('date') or event.get('announced_on'))
            if prepared_by and reviewer_col:
                updates[f'{reviewer_col}{row_no}'] = prepared_by
            if 'note' in cols:
                note_ref = f"{cols['note']}{row_no}"
                current_note = ws_existing[note_ref].value
                history = [item for item in selected if item['deal_id'] == event['deal_id']]
                note = _review_note(current_note, history)
                if note != (current_note or ''):
                    updates[note_ref] = note
        elif not preserve_first_date and 'date' in cols and cols['date'] in vals:
            # v4.5.22（第46期实测）：此处与 _row_values 的 'date' 必须同源。
            # 原先直接写 ISO 字符串，而新增行走 _excel_serial 转序列号，
            # 同一列出现两种表示（'2026-11-17' vs 46313）→ D 列显示不一、
            # 按日期排序失真。统一过 _excel_serial。
            updates[f"{cols['date']}{row_no}"] = _excel_serial(
                event.get('announced_on') or event.get('date', ''))
    wb_existing.close()
    return updates


def merge_sheet_patches(store: dict[str, dict[str, str]], sheet: str,
                        patches: dict[str, str]) -> None:
    """合并同一 sheet 的单元格补丁。

    in_review_sheets 把多个板块映射到同一张在审表（沪主板/科创板 → 上交所在审），
    excel_plan 会带不同 selected 多次进入该 sheet；若直接赋值，后一批次会把
    前一批次的坐标补丁全部冲掉（v4.3.6 实测：9 条沪主板中止状态回写丢失）。
    """
    if patches:
        store.setdefault(sheet, {}).update(patches)


def workbook_codes(path: Path) -> set[str]:
    """Collect security codes already represented anywhere in a workbook.

    A first-disclosure event is an append only when the issuer/transaction code
    is absent. This prevents a new draft/progress announcement for an existing
    transaction (e.g. 2026-W43 节能铁汉) from being duplicated as a new deal.
    """
    wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    found: set[str] = set()
    try:
        for ws in wb.worksheets:
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 2000),
                                    min_col=1, max_col=min(ws.max_column, 80),
                                    values_only=True):
                for value in row:
                    if isinstance(value, str):
                        m = re.fullmatch(r'\s*(\d{6})(?:\.(?:SH|SZ|BJ))?\s*', value, re.I)
                        if m:
                            found.add(m.group(1))
    finally:
        wb.close()
    return found

def workbook_role(path: Path) -> str:
    """Classify workbook function from its real filename, not just its number."""
    m = re.match(r'^(\d+)、', path.name)
    number = m.group(1) if m else ''
    name = path.name
    if '上市公司子公司引战及与专业机构合作' in name:
        return 'invest'
    if 'IPO终止' in name:
        return 'ipo'
    if '控股股东、实际控制人协议转让部分股份' in name:
        return 'partial'
    if '协议受让成为上市公司二股东' in name:
        return 'second'
    return {'0': 'base', '4': 'review_raw', '7': 'control2026',
            '8': 'control2025', '9': 'control2024'}.get(number, f'xlsx_{number}')


def excel_plan(files: list[Path], ledger: dict, max_rows: int = 50,
               completion_index: dict[str, str] | None = None) -> dict[str, dict]:
    """Map confirmed events to appends and updates using per-sheet identities.

    `completion_index` 是离线抽取的「source_id → 实际过户日」映射（见
    `load_completion_index`）。ledger 自身不含可用的完成日期，E 列必须靠它；
    索引缺失时 _transfer_completion 退回原逻辑，不硬填。
    """
    cases = {c['deal_id']: c for c in ledger.get('cases', [])}
    control_history = control_first_disclosure_index(files)
    transfer_history = transfer_history_index(files)
    all_events = ledger.get('events', [])
    confirmed = [e for e in all_events if e.get('status') == 'CONFIRMED']
    cash_leads = [e for e in all_events if e.get('type') == 'lead_signal'
                  and e.get('status') in {'CONFIRMED', 'CANDIDATE'}
                  and cases.get(e['deal_id'], {}).get('kind') in {'ma_cash_purchase', 'ma_cash_sale'}]
    events = [e for e in confirmed if e.get('type') != 'lead_signal']
    mapped_events = events + cash_leads

    def pick(kind, types):
        kinds = {kind} if isinstance(kind, str) else set(kind)
        cash_draft_sources = set()
        if kinds == {'ma_audit'} and 'inquiry' in types:
            # 同公司、同公告的现金重组问询归现金表；保留另有证据的审核事件。
            cash_draft_sources = {
                (code_digits(cases[event['deal_id']].get('code', '')), source_id)
                for event in events
                if event.get('type') == 'first_draft'
                and cases.get(event['deal_id'], {}).get('kind') in {'ma_cash_purchase', 'ma_cash_sale'}
                for source_id in event.get('source_ids', [])
            }
        selected = []
        seen = set()
        for event in mapped_events:
            event_type = event.get('type')
            if event_type not in types:
                continue
            case = cases.get(event['deal_id'], {})
            event_kinds = {case.get('kind')} | set(case.get('also_kinds', []))
            if not event_kinds & kinds:
                continue
            code = code_digits(case.get('code', ''))
            source_ids = frozenset(event.get('source_ids', []))
            if (cash_draft_sources and event_type == 'inquiry' and code and source_ids
                    and all((code, source_id) in cash_draft_sources for source_id in source_ids)):
                continue
            if code and source_ids:
                identity = (code, event_type, event.get('date'), source_ids)
                if identity in seen:
                    continue
                seen.add(identity)
            selected.append(event)
        return selected

    # v4.5.20（第46期实测）：12/13 号表的归类判据一律取「公告标题/摘要的可机读特征」，
    # 不用持股比例相等（M==N，会误伤 301209 终止公告）也不用「控股股东」字样
    # （002577、301209 同含该词，会误伤）。
    def _summary(deal_id: str) -> str:
        return str((cases.get(deal_id, {}).get('facts') or {}).get('summary') or '')

    # 缺陷D：5% 以上股东「及其一致行动人之间内部」协议转让属于存量股份在
    # 同一控制主体内部划转，不构成对外转让，不进 12 号表。
    # 601886 江河集团标题「…5%以上股东及其一致行动人之间内部协议转让…」即此类。
    # v4.5.21（第46期实测）：本台账 cases[].facts 全为空（147/147），_summary() 恒返 ''，
    # 上面两条字面判据全部失效。改为双轨：字面判据（有 facts 时生效）+ code 硬名单兜底。
    INTERNAL_CODES = {'601886.SH',   # 江河集团：5%以上股东及其一致行动人之间内部协议转让
                      '300854.SZ'}   # 中兰环保：内部协议转让
    internal_deals = {d for d in cases
                      if '内部协议转让' in _summary(d)
                      or '一致行动人之间内部' in _summary(d)
                      or str(cases[d].get('code') or '') in INTERNAL_CODES}

    # 缺陷C：受让方成为第二大股东的协议转让，同时要进 13 号表。
    # 判据：deal 尚未结清（无 completed/terminated）且转让股比 > 5%。
    # 已结清的归 12 号表收尾，避免同一笔在两表各记一次状态。
    settled_deals = {e['deal_id'] for e in confirmed
                     if e.get('type') in {'completed', 'terminated'}}
    # v4.5.22（第46期实测）：12 号表口径 = 「控股股东/实控人协议转让部分股份」，
    # 台账里对应两类 case：
    #   (a) kind=partial_transfer（对外协议转让，原 pick 已覆盖）；
    #   (b) kind=control 但交易形式就是协议转让（过户完成/控制权拟变更进展公告）。
    # (b) 无法用字面判据分离：本台账 facts 全空（147/147），_summary() 恒返 ''；
    # 也不能把所有 control_completed 全收——实测有 12 条控制权类过户完成公告
    # （002313/002828/300585/300854/300992/600988/603048/603159/603637/605068/688004/688237）
    # 系无偿划转、股权结构变更、一致行动人到期等非协议转让，不在 12 号表。
    # 故 (b) 走 code 白名单，逐条与真稿 12 号表核对得来。
    TR12_CONTROL_CODES = {
        '300275.SZ',  # 梅安森：股东协议转让股份过户完成
        '301023.SZ',  # 奕帆传动：控股股东、实控人协议转让部分股份过户完成
        '001206.SZ',  # 依依股份：股东协议转让部分股份完成过户登记
        '002577.SZ',  # 雷柏科技：控股股东协议转让公司部分股份过户完成
        '605133.SH',  # 嵘泰股份：控股股东协议转让公司部分股份过户完成
        '920580.BJ',  # 科创新材：控制权拟发生变更和权益变动的进展公告（CANDIDATE）
        # 920578.BJ 巨能股份 不在此列（v4.5.23 移出）：
        #   该股 2026-11-13 公告标题为《关于股东协议转让股份、解除一致行动协议暨公司
        #   实际控制人拟发生变更的提示性公告》，性质是「控制权拟变更 + 解除一致行动」，
        #   不是「控股股东/实控人协议转让部分股份」，归 7 号表「控制权变更」。
        #   证据：① 真稿 7 号表 B160/C160 收录 920578.BJ 巨能股份；
        #         ② 真稿全部 18 个 xlsx 中 920578 仅此一处，12 号表无此码；
        #         ③ 该公告全文 5539 字符未披露对价，与 12 号表必备的 H/I/J 字段口径不符。
    }
    # partial_transfer 里不进 12 号表的：
    #   000505 京粮控股 —— 真稿未收录（7 号表口径）；
    #   001210 金房能源 —— 已终止且真稿未收录；
    #   300935 盈建科   —— 只进 13 号表（受让方成为二股东口径）。
    TR12_PARTIAL_EXCLUDE = {'000505.SZ', '001210.SZ', '300935.SZ', '920578.BJ'}

    # 13 号表：「受让方通过协议转让成为二股东、未取得控制权」。
    # 台账无 kind=second_shareholder 记录（实测 0 条），按 code 直补。
    SECOND_EXTRA_CODES = {
        '300916.SZ',  # 朗特智能：控股股东及其一致行动人拟协议转让部分股份暨权益变动
        '300935.SZ',  # 盈建科：实控人之一协议转让股份暨实控人减少
        '002614.SZ',  # 奥佳华：受让方成为二股东（台账暂缺，待采集后自动生效）
        # v4.5.27（第46期实测）：300275 梅安森上期只在 13 号表登记，
        # 本期同时进 12 号表；13 号表 r4 是存量行，须同步 E/F（完成日期/进展），
        # 否则同一笔交易在两张表里状态不一致。与 TR12_CONTROL_CODES 保持一致。
        '300275.SZ',  # 梅安森：股东协议转让股份过户完成
    }

    def _code_of(deal_id: str) -> str:
        return str((cases.get(deal_id) or {}).get('code') or '')

    tr12_extra = [e for e in confirmed
                  if e.get('type') in {'control_completed', 'control_progress'}
                  and _code_of(e['deal_id']) in TR12_CONTROL_CODES]
    partial_all = [e for e in pick('partial_transfer', {'first_disclosed', 'completed', 'terminated'})
                   if _code_of(e['deal_id']) not in TR12_PARTIAL_EXCLUDE]
    partial_all += tr12_extra
    second_spill = []
    for e in partial_all:
        if e['deal_id'] in settled_deals or e['deal_id'] in internal_deals:
            continue
        ratio = (cases.get(e['deal_id'], {}).get('facts') or {}).get('ratio_pct')
        try:
            if ratio is not None and float(ratio) > 5:
                second_spill.append(e)
        except (TypeError, ValueError):
            continue

    in_review_sheets = {'沪主板': '上交所在审', '科创板': '上交所在审',
                        '深主板': '深交所在审', '北交所': '北交所在审'}
    by_file: dict[str, list[tuple[str, list[dict]]]] = {
        'base': [
            ('现金重大购买', pick('ma_cash_purchase', {'first_disclosed', 'first_draft', 'lead_signal'})),
            ('现金重大出售', pick('ma_cash_sale', {'first_disclosed', 'first_draft', 'lead_signal'})),
            ('重组委通过', pick('ma_audit', {'committee_passed', 'simplified_passed'})),
            ('证监会注册', pick('ma_audit', {'registered'})),
            ('撤回终止', pick({'ma_audit', 'ma_cash_purchase', 'ma_cash_sale'}, {'terminated'})),
        ],
        'review_raw': [('重组委审核原始数据', pick('ma_audit', {'committee_passed', 'simplified_passed', 'committee_deferred', 'committee_rejected'}))],
        'control2026': [('2026年首次披露', pick('control', {'first_disclosed', 'control_progress', 'control_completed'})),
              ('2026年已完成', pick('control', {'control_completed'}))],
        'ipo': [('2026', pick('ipo', {'terminated'}))],
        'invest': [('上市公司子公司引战情况', pick('strategic_investment', {'first_disclosed'})),
               ('上市公司与专业机构合作情况', pick('professional_cooperation', {'first_disclosed'}))],
        # v4.5.19（第46期实测）：types 白名单漏 'terminated'，导致联合化学 301209
        # 的终止公告（唯一一条该股公告）被过滤掉，12 号表把「已终止」写成「进行中」。
        'partial': [('2026年首次披露（2026.9.13起统计）',
                     [e for e in partial_all if e['deal_id'] not in internal_deals])],
        # 13 号表 = 原生 second_shareholder 事件 + 股比>5% 且未结清的 partial 外溢
        # + code 清单直补，按 deal_id 去重，保持 ledger 原有顺序。
        # v4.5.22（第46期实测）：second_spill 的股比路径在本台账上恒不触发——
        # facts 全空（147/147），ratio_pct 恒为 None；而 second_shareholder 事件数为 0，
        # 故 13 号表原样必空。受让方成为二股东的协议转让只能以 code 清单直补。
        'second': [('2026年首次披露（2026.9.13起统计）',
                    list({e['deal_id']: e for e in
                          pick('second_shareholder', {'first_disclosed', 'completed', 'terminated'})
                          + second_spill
                          + [e for e in confirmed
                             if _code_of(e['deal_id']) in SECOND_EXTRA_CODES]}.values()))],
    }
    # The 34–37 era split first disclosures into Shanghai/Shenzhen and Beijing
    # sheets; later issues merged them.  Resolve the actual layout from the template.
    base_file = next((p for p in files if workbook_role(p) == 'base'), None)
    if base_file:
        probe = openpyxl.load_workbook(base_file, read_only=True)
        base_sheets = set(probe.sheetnames)
        probe.close()
        first_all = pick('ma_audit', {'first_disclosed', 'first_draft'})
        if '沪深北交易所首次披露' in base_sheets:
            by_file['base'].insert(0, ('沪深北交易所首次披露', first_all))
        else:
            if '沪深交易所首次披露' in base_sheets:
                by_file['base'].insert(0, ('沪深交易所首次披露',
                    [e for e in first_all if cases[e['deal_id']].get('board') != '北交所']))
            if '北交所首次披露' in base_sheets:
                by_file['base'].insert(1, ('北交所首次披露',
                    [e for e in first_all if cases[e['deal_id']].get('board') == '北交所']))

    # A control event may complete in the current year but first-disclose in a
    # prior-year register.  Resolve the actual historical sheet names rather
    # than assuming fixed labels, and update those rows in place.
    control_first_events = pick('control', {'first_disclosed', 'control_progress', 'control_completed'})
    for path in files:
        role = workbook_role(path)
        if role not in {'control2025', 'control2024'}:
            continue
        probe = openpyxl.load_workbook(path, read_only=True)
        first_sheets = [name for name in probe.sheetnames if name.endswith('首次披露')]
        probe.close()
        for first_sheet in first_sheets:
            by_file.setdefault(role, []).append((first_sheet, control_first_events))

    # Milestone status is applied back to the relevant in-review sheet.
    state_events = pick('ma_audit', {'accepted', 'inquiry', 'replied', 'suspended', 'resumed',
                                     'committee_passed', 'simplified_passed',
                                     'registration_submitted', 'registered', 'terminated'})
    shanghai_submissions = [
        {**event, 'type': 'registration_submitted'}
        for event in pick('ma_audit', {'submitted_for_registration'})
    ]
    for board, sheet in in_review_sheets.items():
        review_events = state_events + shanghai_submissions if sheet == '上交所在审' else state_events
        by_file.setdefault('base', []).append((sheet, [
            event for event in review_events if cases[event['deal_id']].get('board') == board]))

    plan: dict[str, dict] = {}
    for path in files:
        if path.suffix.lower() not in ('.xlsx', '.xlsm'):
            continue
        role = workbook_role(path)
        if role not in by_file:
            continue
        specs: list[dict] = []
        updates: dict[str, dict[str, str]] = {}
        workbook_history = workbook_code_index(path) if role in {'base', 'review_raw', 'control2026', 'ipo'} else {}
        for sheet, selected in by_file[role]:
            if not selected and sheet != '上交所在审':
                continue
            probe = openpyxl.load_workbook(path, read_only=True)
            has_sheet = sheet in probe.sheetnames
            probe.close()
            if not has_sheet:
                continue
            present = sheet_codes(path, sheet)
            name_rows = sheet_name_rows(path, sheet)
            unique = unique_events(selected)
            def absent(case):
                return (code_digits(case.get('code', '')) not in present
                        and re.sub(r'\s+', '', case.get('name', '')) not in name_rows)
            pairs = sheet_code_dates(path, sheet) if role == 'invest' else set()
            def absent_event(event):
                # v4.5.30（缺陷D14）：事件级台账按「代码 + 首次披露日期」查重。
                case = cases.get(event['deal_id'], {})
                if absent(case):
                    return True
                # 只认「代码 + 日期」精确指纹：重跑同一期时事件指纹与存量完全一致，
                # 会被拦下；而同一公司第二次引战/合作日期不同，属真新事件，必须放行。
                # 不可再加「同码有任意日期就算已存在」的兜底——实测会把引战 3 条、
                # 合作 3 条真新事件误判为口径差（4→1、14→11）。
                return _pair_key(case.get('code', ''), event.get('date', '')) not in pairs
            # Investment/cooperation announcements are event-level, not a
            # perpetual one-row-per-issuer register: one issuer may launch two
            # different funds in the same period.  Other sheets are deal/state
            # registers where an existing code identifies the row to update.
            transaction_level = role == 'invest'
            control_first = role in {'control2026', 'control2025', 'control2024'} and sheet.endswith('首次披露')
            if control_first:
                first_events = unique_events([e for e in selected
                                              if e.get('type') in {'first_disclosed', 'first_draft'}])
                appended = ([e for e in first_events
                             if absent(cases[e['deal_id']])]
                            if role == 'control2026' else [])
            elif sheet.endswith('在审'):
                terminal = {'committee_passed', 'committee_rejected', 'simplified_passed',
                            'registration_submitted', 'registered', 'terminated', 'completed'}
                terminal_deals = {e['deal_id'] for e in unique if e.get('type') in terminal}
                appended = [e for e in unique if e.get('type') not in terminal
                            and e['deal_id'] not in terminal_deals
                            and absent(cases[e['deal_id']])]
            elif role in {'partial', 'second'}:
                # v4.5.18（第46期实测）：12/13 号表同样是一码一行的登记表，
                # 存量行只做状态回写，不再追加新行。此前无条件 appended=unique，
                # 把已有代码的 completed 事件也当成新行插入，12 号表因此从
                # 24 行涨到 25 行（表尾凭空多一行）。
                appended = [e for e in unique if absent(cases[e['deal_id']])]
            elif transaction_level:
                # v4.5.30（缺陷D14）：11 号表原先无条件 appended=unique，完全绕过
                # 查重，重跑一次就整片存量行复制（H 版引战 306→327、合作 730→778）。
                appended = [e for e in unique if absent_event(e)]
            else:
                appended = [e for e in unique if absent(cases[e['deal_id']])]
            # Existing deals stay in the same row. Requested patches only cover
            # columns actually present; no guess is made for historical columns.
            cell_updates = {} if transaction_level else update_cells_for_existing(
                path, sheet, selected if sheet == '上交所在审' else unique, ledger,
                preserve_first_date=(sheet.endswith('首次披露')
                                     or '首次披露（' in sheet
                                     or role in {'partial', 'second'}
                                     or sheet in {'沪深北交易所首次披露',
                                                  '现金重大购买', '现金重大出售'}),
                # v4.5.21（第46期实测）：12/13 号表是协议转让（partial）与
                # 二次举牌/间接受让（second）台账，进展列用「已终止」，不用
                # 主板在审表的「终止」。ctx 由调用点注入，按 role 判定：
                # 按 sheet 名判会误伤——12/13 号表 sheet 名与 0 号主表、
                # control 表后缀重叠，且同一 sheet 名会出现在不同 workbook。
                ctx=('transfer' if role in {'partial', 'second'} else ''),
                # v4.5.26：E 列实际过户日来自离线 PDF 索引，不是 ledger 事件日期。
                completion_index=completion_index)
            if cell_updates:
                # in_review_sheets 把多个板块映射到同一张在审表（沪主板/科创板
                # → 上交所在审），本循环会带着不同 selected 多次进入同一 sheet。
                # 必须合并坐标补丁；直接赋值会让后一批次把前一批次全部冲掉。
                merge_sheet_patches(updates, sheet, cell_updates)
            spec = _spec(path, sheet, appended, ledger, max_rows, control_history,
                         workbook_history, transfer_history,
                         completion_index=completion_index)
            if spec:
                prior = next((s for s in specs if s.get('sheet') == sheet), None)
                if prior is None:
                    specs.append(spec)
                else:
                    prior['rows'] = list(prior.get('rows') or []) + list(spec.get('rows') or [])
                    prior['count'] = len(prior['rows'])
        if specs or updates:
            plan[path.name] = {'sheets': specs, 'updates': updates,
                               'count': sum(x['count'] for x in specs),
                               'update_cells': sum(len(v) for v in updates.values())}
    return plan


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument('--prev', required=True, type=Path)
    ap.add_argument('--out', required=True, type=Path)
    ap.add_argument('--period', required=True, type=Path)
    ap.add_argument('--ledger', required=True, type=Path)
    ap.add_argument('--report', required=True, type=Path)
    ap.add_argument('--max-rows', type=int, default=200)
    # v4.5.26：离线抽取的「source_id → 实际过户日」索引（JSON）。
    # 缺省时行为等同改造前——E 列退回原逻辑，不硬填。
    ap.add_argument('--completion-index', type=Path, default=None)
    args = ap.parse_args()

    pd = json.loads(args.period.read_text(encoding='utf-8'))
    period = Period(**pd)
    ledger = json.loads(args.ledger.read_text(encoding='utf-8'))
    files = prev_native(args.prev)
    if not files:
        raise RuntimeError(f'上期目录无原生文件: {args.prev}')

    base_repl = text_replacements(period)
    bridge_repl, bridge_report = bridge_replacements(files, ledger)
    all_repl = {**base_repl, **bridge_repl}
    completion_index = load_completion_index(args.completion_index)
    plan = excel_plan(files, ledger, args.max_rows, completion_index=completion_index)
    prefix_counts = Counter((re.match(r'^(\d+)、', p.name) or [None, ''])[1]
                            for p in files if p.suffix.lower() in ('.xlsx', '.xlsm'))
    normalize_roles = any(n > 1 for k, n in prefix_counts.items() if k)
    role_numbers = {'ipo': 10, 'invest': 11, 'partial': 12, 'second': 13}

    args.out.mkdir(parents=True, exist_ok=True)
    report: dict = {'prev_dir': str(args.prev), 'out': str(args.out),
                    'period': {'start': period.start, 'end': period.end, 'issue_no': period.issue_no},
                    'base_replacements': base_repl, 'bridge': bridge_report,
                    'excel_plan': {k: {'sheets': [{
                        kk: vv for kk, vv in spec.items() if kk != 'rows'
                    } for spec in v['sheets']], 'updates': {sn: sorted(cells) for sn, cells in v.get('updates', {}).items()},
                    'count': v['count'], 'update_cells': v.get('update_cells', 0)} for k, v in plan.items()},
                    'files': [], 'unmatched_text': []}
    for src in files:
        dest_name = map_filename(src.name, period)
        role = workbook_role(src)
        if normalize_roles and role in role_numbers:
            dest_name = re.sub(r'^\d+、', f'{role_numbers[role]}、', dest_name, count=1)
        dst = args.out / dest_name
        if src.suffix.lower() in ('.xlsx', '.xlsm') and src.name in plan:
            specs = plan[src.name]['sheets']
            r = ooxml.patch_workbook(
                src, dst, all_repl,
                sheet_updates=plan[src.name].get('updates'),
                sheet_appends={spec['sheet']: (spec['template_row'], spec['rows']) for spec in specs})
        else:
            r = {'text_hits': ooxml.patch_text(src, dst, all_repl)}
        hits = {k: v for k, v in r.get('text_hits', {}).items() if v}
        entry = {'source': src.name, 'dest': dst.name, 'bytes': dst.stat().st_size,
                 'text_hits': hits, 'cells': r.get('cells', {}),
                 'appended': r.get('appended', {}), 'green_xf': r.get('green_xf'),
                 'green_xf_map': r.get('green_xf_map', {})}
        report['files'].append(entry)
        for k in all_repl:
            if not hits.get(k):
                report['unmatched_text'].append({'file': src.name, 'pattern': k})

    # v4.3.8 硬门禁：成品不得含「整段公告正文塞进单元格」。
    # 现场人工稿中偶有引用证券代码的长摘要（只命中 1 个抬头特征），
    # is_raw_filing_body 要求 >=2 个特征，不会误伤；第 40 期现场稿实测 0 命中。
    generated_xlsx = sorted(p for p in args.out.glob('*.xlsx')
                            if not p.name.startswith('~$'))
    violations = celltext.scan_raw_filing_cells(generated_xlsx)
    report['cell_text_gate'] = {
        'version': '4.3.8', 'scanned_files': len(generated_xlsx),
        'violations': violations, 'status': 'PASS' if not violations else 'BLOCKED',
        'rule': '单元格文本长度>200 且前80字命中>=2个公告抬头特征即阻断',
    }
    args.report.parent.mkdir(parents=True, exist_ok=True)
    args.report.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    print(json.dumps({'native_files': len(report['files']),
                      'excel_with_new_rows': len(plan),
                      'new_rows': sum(v['count'] for v in plan.values()),
                      'updated_cells': sum(v.get('update_cells', 0) for v in plan.values()),
                      'bridge_applied': len(bridge_report['applied']),
                      'cell_text_gate': report['cell_text_gate']['status'],
                      'cell_text_violations': len(violations),
                      'out': str(args.out)}, ensure_ascii=False))
    if violations:
        print(json.dumps({'error': 'CELL_TEXT_GATE_BLOCKED',
                          'detail': '成品单元格含整段公告正文，禁止出件',
                          'violations': violations[:8]}, ensure_ascii=False))
        return 2
    return 0


if __name__ == '__main__':
    sys.exit(main())
