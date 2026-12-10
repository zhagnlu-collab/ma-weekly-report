# -*- coding: utf-8 -*-
"""数据源层 loader —— 按《06-数据源层实测定案.md》第2版（md5 50621c98afc0242c03cc502dc2ecd546）实现。

口径要点（E1~E7）：
- E1: 42 sheet = 分隔页5 + 基础数据业务表12 + 板块业务表24 + 目录1；跳过分隔页；不遍历目录找表。
- E2: 三张在审表各自一套列映射（沪15列/深16列/北15列），列数按第1行非空单元格数判定。
- E3: 24 张板块表双栏锚点 `>>右边是全表`，起始列=锚点行右侧第一列，
      表头行=锚点行向下第一个「起始列非空且值为 独立财务顾问」的行。
- E4: 券商表左表头R3/数据R4..R45/合计R46；右表头R4(K4:Q4)/数据R5..R30/合计R31；I/J 列不读；
      R1/R2 注释取出供脚注。
- E5: 首次披露 36 列，按 A 列数值过滤（isinstance int 且 1<=v<=N），物理88行中8空行剔除，真实80条。
- E6.1: 错误值（str 且以 # 开头）统一清洗，不得原样输出。
- E6.2: 四、注册-深主板 A 列 R4..R39 整数排名套日期格式，datetime 用 to_excel() 反算整数，不得置空。
- E6.3: 表头行以上孤立数值一律丢弃。
- E7: 每个读取函数返回 (rows, warnings)；self_check 打印 11 项。

usage:
    python3.12 data_source.py <xlsx路径> [--json out.json]
"""
from __future__ import annotations

import sys
from datetime import datetime, date, timedelta

import openpyxl

# ----------------------------------------------------------------------------
# 常量（E1）
# ----------------------------------------------------------------------------
SEP_SUFFIX = ">>>"

BASE_SHEETS = [
    "沪深北交易所首次披露", "上交所在审", "深交所在审", "北交所在审",
    "重组委暂缓审议", "重组委通过", "重组委否决", "证监会注册",
    "现金重大购买", "现金重大出售", "撤回终止", "本年度各券商情况汇总",
]

BOARD_SHEETS = [
    "一、首次披露-沪主板", "二、在审-沪主板", "三、审核通过-沪主板",
    "四、注册-沪主板", "五、重大现金购买-沪主板", "六、重大现金出售-沪主板",
    "一、首次披露-深主板", "二、在审-深主板", "三、审核通过-深主板",
    "四、注册-深主板", "五、重大现金购买-深主板", "六、重大现金出售-深主板",
    "一、证监会注册-科创板", "二、审核通过-科创板", "三、在审-科创板",
    "四、首次披露-科创板", "五、重大现金购买-科创板", "六、重大现金出售-科创板",
    "一、证监会注册-创业板", "二、审核通过-创业板", "三、在审-创业板",
    "四、首次披露-创业板", "五、重大现金购买-创业板", "六、重大现金出售-创业板",
]

# ----------------------------------------------------------------------------
# 常量（E2）三张在审表列映射 —— 各自一套，禁止共用
# ----------------------------------------------------------------------------
COLS_SH = ["序号", "股票代码", "公司名称", "所属板块", "审核状态", "是否在审",
           "独立财务顾问", "律师事务所", "会计师事务所", "评估机构", "更新日期",
           "受理日期", "更新人", "最后更新人", "备注"]                       # 上交所在审 15 列

COLS_SZ = ["序号", "股票代码", "股票简称", "所属板块", "重组类型", "审核状态",
           "是否在审", "证监会行业", "独立财务顾问", "律师事务所", "会计师事务所",
           "更新日期", "受理日期", "更新人", "最后更新人", "备注"]             # 深交所在审 16 列

COLS_BJ = list(COLS_SH)                                                      # 北交所在审，同沪表 15 列

REVIEW_TABLES = {
    "上交所在审": COLS_SH,
    "深交所在审": COLS_SZ,
    "北交所在审": COLS_BJ,
}

# ----------------------------------------------------------------------------
# 常量（E3）24 张板块表锚点/起始列/表头行（两期零漂移，实测定案表）
# 键: sheet 名; 值: (锚点单元格, 右表起始列字母, 表头行号)
# ----------------------------------------------------------------------------
BOARD_ANCHORS = {
    "一、首次披露-沪主板":      ("G8",  "H", 8),
    "二、在审-沪主板":          ("F3",  "G", 3),
    "三、审核通过-沪主板":      ("H13", "I", 13),
    "四、注册-沪主板":          ("G3",  "H", 3),
    "五、重大现金购买-沪主板":  ("I5",  "J", 5),
    "六、重大现金出售-沪主板":  ("G6",  "H", 6),
    "一、首次披露-深主板":      ("G9",  "H", 9),
    "二、在审-深主板":          ("F5",  "G", 5),
    "三、审核通过-深主板":      ("H13", "I", 13),
    "四、注册-深主板":          ("G3",  "H", 3),
    "五、重大现金购买-深主板":  ("I5",  "J", 5),
    "六、重大现金出售-深主板":  ("G6",  "H", 6),
    "一、证监会注册-科创板":    ("H4",  "I", 4),
    "二、审核通过-科创板":      ("H4",  "I", 4),
    "三、在审-科创板":          ("F3",  "G", 3),
    "四、首次披露-科创板":      ("G9",  "H", 9),
    "五、重大现金购买-科创板":  ("I5",  "J", 5),
    "六、重大现金出售-科创板":  ("I5",  "J", 5),
    "一、证监会注册-创业板":    ("H4",  "I", 4),
    "二、审核通过-创业板":      ("G3",  "G", 4),   # 例外：锚点 G3，H3 空，右表头 R4
    "三、在审-创业板":          ("F5",  "G", 5),
    "四、首次披露-创业板":      ("G9",  "H", 9),
    "五、重大现金购买-创业板":  ("I5",  "J", 5),
    "六、重大现金出售-创业板":  ("I5",  "J", 5),
}

# E6.2 唯一日期化排名位置
RANK_DATE_SHEET = "四、注册-深主板"
RANK_DATE_ROWS = range(4, 40)          # R4..R39
RANK_DATE_COL = "A"

# E5.1 首次披露空行（仅供 warning 复核，读取仍按 A 列数值过滤）
FIRST_DISC_EMPTY_ROWS = {8, 13, 27, 28, 54, 60, 61, 73}

# E4 券商表结构
BROKER_NOTE_ROWS = (1, 2)
BROKER_LEFT_HEADER_ROW = 3
BROKER_LEFT_DATA_ROWS = range(4, 46)   # R4..R45 = 42 行
BROKER_LEFT_TOTAL_ROW = 46
BROKER_RIGHT_HEADER_ROW = 4
BROKER_RIGHT_DATA_ROWS = range(5, 31)  # R5..R30 = 26 行
BROKER_RIGHT_TOTAL_ROW = 31
BROKER_SKIP_COLS = {"I", "J"}

EXCEL_EPOCH = datetime(1899, 12, 30)   # openpyxl/to_excel 基准


# ----------------------------------------------------------------------------
# 基础工具
# ----------------------------------------------------------------------------
def _clean_value(v):
    """E6.1 错误值清洗：str 且以 # 开头 → '-'。其它原样返回。"""
    if isinstance(v, str) and v.startswith("#"):
        return "-"
    return v


def _as_rank_int(v):
    """E6.2 排名反算：datetime → 整数；数值 → int；其它 → None。"""
    if isinstance(v, datetime):
        delta = v - EXCEL_EPOCH
        return delta.days
    if isinstance(v, date):
        return (datetime(v.year, v.month, v.day) - EXCEL_EPOCH).days
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return int(v)
    return None


def classify_sheets(wb):
    """E1 sheet 分类。返回 (summary, warnings)。"""
    warnings = []
    names = wb.sheetnames
    seps = [n for n in names if n.endswith(SEP_SUFFIX)]
    known = set(BASE_SHEETS) | set(BOARD_SHEETS) | set(REVIEW_TABLES) | {"目录"}
    unknown = [n for n in names if n not in known and not n.endswith(SEP_SUFFIX)]
    summary = {
        "total": len(names),
        "separators": len(seps),
        "base": sum(1 for n in names if n in BASE_SHEETS),
        "board": sum(1 for n in names if n in BOARD_SHEETS),
        "catalog": sum(1 for n in names if n == "目录"),
        "separator_names": seps,
    }
    if unknown:
        warnings.append(f"E1 未归类 sheet: {unknown}")
    if summary["base"] + summary["board"] + summary["catalog"] + summary["separators"] != len(names):
        warnings.append(f"E1 加总不等于总数: {summary}")
    return summary, warnings


def _header_len(ws):
    """E2.2 列数 = 第 1 行非空单元格数。"""
    if ws.max_row < 1:
        return 0
    return sum(1 for c in ws[1] if c.value is not None)


# ----------------------------------------------------------------------------
# 读取函数（每个返回 (rows, warnings)）
# ----------------------------------------------------------------------------
def read_review_table(wb, sheet_name):
    """E2 三张在审表之一。rows 为 list[dict]。"""
    warnings = []
    cols = REVIEW_TABLES[sheet_name]
    ws = wb[sheet_name]
    ncols = _header_len(ws)
    if ncols != len(cols):
        warnings.append(f"{sheet_name} 表头列数 {ncols} != 常量 {len(cols)}")
    rows = []
    for r in range(2, ws.max_row + 1):
        seq = ws.cell(row=r, column=1).value
        if seq is None:
            continue
        rec = {}
        for i, name in enumerate(cols, start=1):
            rec[name] = _clean_value(ws.cell(row=r, column=i).value)
        rows.append(rec)
    return rows, warnings


def find_anchor(ws, anchor_cell, start_col_letter, expected_header_row):
    """E3 定位锚点 + 起始列 + 表头行（带校验）。返回 (col_idx, header_row, warnings)。"""
    from openpyxl.utils import column_index_from_string
    from openpyxl.utils.cell import coordinate_from_string
    warnings = []
    ar, ac = coordinate_from_string(anchor_cell)
    ar = ar if isinstance(ar, int) else ar
    val = ws[anchor_cell].value
    if val != ">>右边是全表":
        warnings.append(f"锚点 {anchor_cell} 值异常: {val!r}")
    col_idx = column_index_from_string(start_col_letter)
    # 从锚点行向下找表头行：起始列非空且值为 独立财务顾问
    header_row = None
    for r in range(ar, ws.max_row + 1):
        v = ws.cell(row=r, column=col_idx).value
        if v is not None and str(v).strip() == "独立财务顾问":
            header_row = r
            break
    if header_row is None:
        warnings.append(f"{ws.title} 未找到表头行（起始列 {start_col_letter}）")
    elif header_row != expected_header_row:
        warnings.append(f"{ws.title} 表头行 {header_row} != 常量 {expected_header_row}")
    return col_idx, header_row, warnings


def read_board_table(wb, sheet_name):
    """E3 读取板块业务表右表（从表头行起，E6.3 之上孤立数值丢弃）。"""
    warnings = []
    anchor_cell, start_col, header_row_expected = BOARD_ANCHORS[sheet_name]
    ws = wb[sheet_name]
    col_idx, header_row, warns = find_anchor(ws, anchor_cell, start_col, header_row_expected)
    warnings.extend(warns)
    if header_row is None:
        return [], warnings
    # E6.2: A 列排名日期化（仅 四、注册-深主板）
    rank_fix = (sheet_name == RANK_DATE_SHEET)
    rows = []
    # 表头
    headers = []
    for c in range(col_idx, ws.max_column + 1):
        v = ws.cell(row=header_row, column=c).value
        if v is None:
            break
        headers.append(str(v).strip())
    for r in range(header_row + 1, ws.max_row + 1):
        first = ws.cell(row=r, column=col_idx).value
        if first is None:
            continue
        if rank_fix and col_idx == 1:
            first = _as_rank_int(first)
        rec = {}
        for i, h in enumerate(headers):
            v = ws.cell(row=r, column=col_idx + i).value
            rec[h] = _clean_value(v)
        rows.append(rec)
    return rows, warnings


def read_rank_date_cells(wb):
    """E6.2 专检：四、注册-深主板 A 列 R4..R39 可解析整数格数。"""
    warnings = []
    ws = wb[RANK_DATE_SHEET]
    ok = 0
    for r in RANK_DATE_ROWS:
        v = ws[f"{RANK_DATE_COL}{r}"].value
        n = _as_rank_int(v)
        if n is not None:
            ok += 1
        else:
            warnings.append(f"{RANK_DATE_SHEET}!{RANK_DATE_COL}{r} 无法反算整数: {v!r}")
    return ok, warnings


def read_broker_summary(wb):
    """E4 券商表：左表/右表/注释。I/J 列整列不读。"""
    warnings = []
    ws = wb["本年度各券商情况汇总"]
    notes = []
    for r in BROKER_NOTE_ROWS:
        v = ws.cell(row=r, column=1).value
        if v is not None:
            notes.append(str(v))
    if len(notes) < 2:
        warnings.append("券商表 R1/R2 注释不足 2 行")

    def _read_block(header_row, data_rows, total_row, col_range):
        headers = [str(ws.cell(row=header_row, column=c).value).strip() for c in col_range]
        rows = []
        for r in data_rows:
            rec = {}
            for i, c in enumerate(col_range):
                L = openpyxl.utils.get_column_letter(c)
                if L in BROKER_SKIP_COLS:
                    continue
                rec[headers[i]] = _clean_value(ws.cell(row=r, column=c).value)
            # 只留整行 A 起始非空
            if all(v in (None, "") for v in rec.values()):
                continue
            rows.append(rec)
        total = {headers[i]: _clean_value(ws.cell(row=total_row, column=c).value)
                 for i, c in enumerate(col_range)
                 if openpyxl.utils.get_column_letter(c) not in BROKER_SKIP_COLS}
        return headers, rows, total

    left_headers, left_rows, left_total = _read_block(
        BROKER_LEFT_HEADER_ROW, BROKER_LEFT_DATA_ROWS, BROKER_LEFT_TOTAL_ROW,
        range(1, 9))                                   # A..H
    right_headers, right_rows, right_total = _read_block(
        BROKER_RIGHT_HEADER_ROW, BROKER_RIGHT_DATA_ROWS, BROKER_RIGHT_TOTAL_ROW,
        range(11, 18))                                 # K..Q
    if len(left_rows) != 42:
        warnings.append(f"券商左表数据行 {len(left_rows)} != 42")
    if len(right_rows) != 26:
        warnings.append(f"券商右表数据行 {len(right_rows)} != 26")
    return {
        "notes": notes,
        "left": {"headers": left_headers, "rows": left_rows, "total": left_total,
                 "total_row": BROKER_LEFT_TOTAL_ROW},
        "right": {"headers": right_headers, "rows": right_rows, "total": right_total,
                  "total_row": BROKER_RIGHT_TOTAL_ROW},
    }, warnings


def read_first_disclosure(wb):
    """E5 首次披露表：按 A 列数值过滤。返回 (rows, meta, warnings)。"""
    warnings = []
    ws = wb["沪深北交易所首次披露"]
    headers = [str(c.value).strip() for c in ws[1] if c.value is not None]
    ncols = _header_len(ws)
    if ncols != 36:
        warnings.append(f"首次披露表头列数 {ncols} != 36")
    physical = 0
    rows = []
    for r in range(2, ws.max_row + 1):
        seq = ws.cell(row=r, column=1).value
        physical += 1
        if isinstance(seq, int) and not isinstance(seq, bool) and 1 <= seq <= 200:
            rec = {headers[i]: _clean_value(ws.cell(row=r, column=i + 1).value)
                   for i in range(len(headers))}
            rec["_row"] = r
            rows.append(rec)
    n = len(rows)
    seqs = [rec["序号"] for rec in rows]
    if seqs != list(range(1, n + 1)):
        warnings.append(f"首次披露 A 列序号不连续: 首尾 {seqs[:2]}…{seqs[-2:]}")
    empty_hit = sum(1 for r in FIRST_DISC_EMPTY_ROWS if r <= ws.max_row)
    meta = {"physical_rows": physical, "real_count": n, "empty_declared": 8,
            "empty_in_range": empty_hit}
    return rows, meta, warnings


# ----------------------------------------------------------------------------
# self_check（E7.3，11 项）
# ----------------------------------------------------------------------------
EXPECT = {
    "46": {1: 42, 2: 5, 3: (15, 109), 4: (16, 146), 5: (15, 3), 6: (24, 24),
           7: (42, 46), 8: (26, 31), 9: (80, 88), 10: 36, 11: 36},
    "45": {1: 42, 2: 5, 3: (15, 108), 4: (16, 146), 5: (15, 3), 6: (24, 24),
           7: (42, 46), 8: (26, 31), 9: (80, 88), 10: 36, 11: 36},
}

CHECK_NAMES = {
    1: "sheet 总数",
    2: "分隔页数（>>> 结尾）",
    3: "上交所在审 列数/A列非空行数",
    4: "深交所在审 列数/A列非空行数",
    5: "北交所在审 列数/A列非空行数",
    6: "24 张板块表锚点命中数",
    7: "券商表左表数据行/合计行",
    8: "券商表右表数据行/合计行",
    9: "首次披露真实条数（物理行）",
    10: "首次披露表头列数",
    11: "四、注册-深主板 A列可解析整数格数",
}


def self_check(path, period):
    print(f"=== self_check period {period} ===")
    print(f"file: {path}")
    wb = openpyxl.load_workbook(path, data_only=True, read_only=False)
    all_warnings = []

    summary, w = classify_sheets(wb)
    all_warnings.extend([f"[{period}] {x}" for x in w])

    results = {}

    # 1/2
    results[1] = summary["total"]
    results[2] = summary["separators"]

    # 3/4/5
    for idx, sheet in zip((3, 4, 5), ("上交所在审", "深交所在审", "北交所在审")):
        ws = wb[sheet]
        rows, w = read_review_table(wb, sheet)
        all_warnings.extend([f"[{period}] {x}" for x in w])
        results[idx] = (_header_len(ws), len(rows))

    # 6 锚点命中
    anchor_ok = 0
    for name, (ac, sc, hr) in BOARD_ANCHORS.items():
        if name not in wb.sheetnames:
            all_warnings.append(f"[{period}] 缺板块表 {name}")
            continue
        ws = wb[name]
        from openpyxl.utils.cell import coordinate_from_string
        r, c = coordinate_from_string(ac)
        if ws[ac].value == ">>右边是全表":
            anchor_ok += 1
        else:
            all_warnings.append(f"[{period}] {name} 锚点 {ac} 失配: {ws[ac].value!r}")
    results[6] = (anchor_ok, 24)

    # 7/8 券商表
    broker, w = read_broker_summary(wb)
    all_warnings.extend([f"[{period}] {x}" for x in w])
    results[7] = (len(broker["left"]["rows"]), broker["left"]["total_row"])
    results[8] = (len(broker["right"]["rows"]), broker["right"]["total_row"])

    # 9/10 首次披露
    fd_rows, fd_meta, w = read_first_disclosure(wb)
    all_warnings.extend([f"[{period}] {x}" for x in w])
    results[9] = (fd_meta["real_count"], fd_meta["physical_rows"])
    results[10] = _header_len(wb["沪深北交易所首次披露"])

    # 11 排名整数
    ok, w = read_rank_date_cells(wb)
    all_warnings.extend([f"[{period}] {x}" for x in w])
    results[11] = ok

    # 打印 11 项
    print(f"{'#':>2}  {'检查项':<28} 期望          实测          判定")
    failed = 0
    for i in range(1, 12):
        exp = EXPECT[period][i]
        got = results[i]
        okk = exp == got
        if not okk:
            failed += 1
        print(f"{i:>2}  {CHECK_NAMES[i]:<30} {str(exp):<13} {str(got):<13} {'PASS' if okk else 'FAIL'}")

    if all_warnings:
        print("\ndata_warnings:")
        for x in all_warnings:
            print("  -", x)
    else:
        print("\ndata_warnings: (none)")
    print(f"=== period {period}: {'ALL 11 PASS' if failed == 0 else f'{failed} FAIL'} ===\n")
    return failed == 0, all_warnings


def main():
    if len(sys.argv) < 2:
        print(__doc__)
        return 2
    path = sys.argv[1]
    period = "46" if "第46期" in path else ("45" if "第45期" in path else "?")
    if period == "?":
        # 从路径猜
        for p in ("45", "46"):
            if p in path:
                period = p
    ok, warnings = self_check(path, period)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())
