#!/usr/bin/env python3
"""OOXML 局部补丁：只改动目标文本节点/单元格，原样复制其余 ZIP 部件。

现场 13 个 Excel 含批注、drawing、chart、externalLink；openpyxl 整本保存会丢失
这些对象。本模块在字节层面做最小替换，保证格式、公式、合并区、图表与外链保真。
"""
from __future__ import annotations

import html
import re
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as ET

TEXT_NODE_RE = re.compile(r'(<(?:\w+:)?t(?:\s[^>]*)?>)(.*?)(</(?:\w+:)?t>)', re.S)
CELL_RE = re.compile(r'<c\s+r="(?P<ref>[A-Z]+\d+)"(?P<attrs>[^>]*?)(?:/>|>(?P<body>.*?)</c>)', re.S)
ROW_RE = re.compile(r'<row(?P<attrs>\s[^>]*)>(?P<body>.*?)</row>', re.S)
ROW_TAG_RE = re.compile(r'<row(?P<attrs>\s[^>]*?)(?:/>|>.*?</row>)', re.S)
DIMENSION_RE = re.compile(r'(<dimension\s+ref="[A-Z]+\d+:[A-Z]+)(?P<last>\d+)(")', re.S)
XML_PARTS = ('.xml', '.rels')


def _patch_text_nodes(data: bytes, replacements: dict[str, str]) -> tuple[bytes, dict[str, int]]:
    """跨 run 的安全文本替换。

    把同一 XML 部件内所有 <t> 节点拼成 joined，求出不重叠的替换区间，
    再按每个节点的原始字符范围重建该节点内容：替换文本只写进「区间起点所在」
    的节点，区间覆盖到的其余字符（无论落在哪个节点）一律删除。
    这样既保留 run 级格式，也不会出现旧文本残留（例如
    "截至2026年11月7日2026年10月31日"）。

    键支持两种形式：
      "原文"        -> 精确子串
      "re:<正则>"   -> 正则匹配，替换值可用 \\1 等反向引用
    """
    if not replacements:
        return data, {}
    try:
        text = data.decode('utf-8')
    except UnicodeDecodeError:
        return data, {k: 0 for k in replacements}
    matches = list(TEXT_NODE_RE.finditer(text))
    if not matches:
        return data, {k: 0 for k in replacements}
    segments = [html.unescape(m.group(2)) for m in matches]
    joined = ''.join(segments)
    positions: list[tuple[int, int]] = []
    cursor = 0
    for seg in segments:
        positions.append((cursor, cursor + len(seg)))
        cursor += len(seg)

    raw_spans: list[tuple[int, int, str, str]] = []  # (start, end, new_text, key)
    for old, new in replacements.items():
        if old.startswith('re:'):
            try:
                for m in re.finditer(old[3:], joined):
                    raw_spans.append((m.start(), m.end(), m.expand(new), old))
            except re.error:
                continue
        else:
            start = 0
            while True:
                k = joined.find(old, start)
                if k < 0:
                    break
                raw_spans.append((k, k + len(old), new, old))
                start = k + len(old)
    # 消解重叠：同起点取更长者；之后按起点顺序只接受不重叠区间
    raw_spans.sort(key=lambda x: (x[0], -(x[1] - x[0])))
    spans: list[tuple[int, int, str, str]] = []
    last_end = -1
    for a, b, new, key in raw_spans:
        if a >= last_end and b > a:
            spans.append((a, b, new, key))
            last_end = b
    hits = {k: 0 for k in replacements}
    for _, _, _, key in spans:
        hits[key] += 1
    if not spans:
        return data, hits

    def rebuild_node(idx: int) -> str:
        s, e = positions[idx]
        out: list[str] = []
        pos = s
        for a, b, new, _ in spans:
            if b <= s or a >= e:
                continue
            if a >= pos:
                out.append(joined[pos:a])
                out.append(new)
                pos = max(pos, b)
            else:  # 区间起点在更早的节点，本节点只负责删掉被覆盖的残余
                pos = max(pos, min(b, e))
        out.append(joined[min(pos, e):e])
        return ''.join(out)

    out: list[str] = []
    last = 0
    for i, m in enumerate(matches):
        out.append(text[last:m.start(2)])
        out.append(html.escape(rebuild_node(i), quote=False))
        out.append(text[m.end(2):m.end()])
        last = m.end()
    out.append(text[last:])
    return ''.join(out).encode('utf-8'), hits


def patch_text(src: Path, dst: Path, replacements: dict[str, str],
               only_parts: tuple[str, ...] | None = None) -> dict[str, int]:
    """复制 Office 包并对 XML 文本节点做精确替换，返回每个替换式的命中数。"""
    total: dict[str, int] = {k: 0 for k in replacements}
    dst.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(src) as zin, ZipFile(dst, 'w', ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            raw = zin.read(info.filename)
            if (info.filename.endswith(XML_PARTS)
                    and (only_parts is None or any(k in info.filename for k in only_parts))):
                patched, hits = _patch_text_nodes(raw, replacements)
                raw = patched
                for k, v in hits.items():
                    total[k] += v
            zout.writestr(info, raw)
    return total


def sheet_parts(src: Path) -> dict[str, str]:
    """返回 {sheet 名: xl/worksheets/sheetN.xml}。"""
    with ZipFile(src) as z:
        wb = ET.fromstring(z.read('xl/workbook.xml'))
        rels = ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))
    rid_to_target = {}
    for rel in rels:
        rid_to_target[rel.attrib.get('Id', '')] = rel.attrib.get('Target', '')
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    rid_attr = '{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id'
    out = {}
    for sh in wb.iter(ns + 'sheet'):
        target = rid_to_target.get(sh.attrib.get(rid_attr, ''), '')
        if target.startswith('/'):
            part = target.lstrip('/')
        elif target.startswith('xl/'):
            part = target
        else:
            part = 'xl/' + target.lstrip('/')
        out[sh.attrib.get('name', '')] = part
    return out


def _cell_xml(ref: str, attrs: str, value) -> str:
    style = re.search(r'\ss="(\d+)"', attrs)
    s = f' s="{style.group(1)}"' if style else ''
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return f'<c r="{ref}"{s}><v>{value}</v></c>'
    v = html.escape(str(value), quote=False)
    return f'<c r="{ref}"{s} t="inlineStr"><is><t>{v}</t></is></c>'


def patch_cells(sheet_xml: bytes, updates: dict[str, str]) -> tuple[bytes, list[str]]:
    """把指定单元格改为 inlineStr，保留样式属性；不动 sharedStrings、公式与合并区。"""
    text = sheet_xml.decode('utf-8')
    done: list[str] = []

    def repl(m: re.Match) -> str:
        ref = m.group('ref')
        if ref not in updates:
            return m.group(0)
        done.append(ref)
        return _cell_xml(ref, m.group('attrs'), updates[ref])

    return CELL_RE.sub(repl, text).encode('utf-8'), done


def add_green_fills(styles_xml: bytes, base_indices: list[int]) -> tuple[bytes, dict[int, int]]:
    """为每个源 cellXf 克隆一个「同数字格式 + 绿色实心填充」的副本。

    返回 (新 styles.xml, {源 xf 索引: 绿色 xf 索引})。

    v4.5.20（第46期实测，缺陷B）：此前只有一个绿色 xf，且强改 numFmtId="0"，
    新增行的日期列于是退化成常规格式——写进去的 Excel 序列号 46320 显示成
    46320 而不是日期，而日期列原有的 yyyy/m/d 格式恰恰来自模板行自己的 xf。
    现在按列保留各自 numFmtId，只额外挂绿色填充，日期列仍是日期格式。
    """
    text = styles_xml.decode('utf-8')
    m = re.search(r'<fills\s+count="(\d+)"[^>]*>(.*?)</fills>', text, re.S)
    if not m:
        return styles_xml, {}
    fill_idx = len(re.findall(r'<fill\b', m.group(2)))
    new_fill = ('<fill><patternFill patternType="solid">'
                '<fgColor rgb="FFE2EFDA"/><bgColor indexed="64"/>'
                '</patternFill></fill>')
    text = (text[:m.start()] + f'<fills count="{fill_idx + 1}">' + m.group(2) + new_fill + '</fills>'
            + text[m.end():])
    x = re.search(r'<cellXfs\s+count="(\d+)"[^>]*>(.*?)</cellXfs>', text, re.S)
    if not x:
        return styles_xml, {}
    body = x.group(2)
    xf_all = re.findall(r'<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>', body, re.S)
    xf_idx = len(xf_all)
    added: list[str] = []
    mapping: dict[int, int] = {}
    for base_i in sorted({i for i in base_indices if 0 <= i < len(xf_all)}):
        if base_i in mapping:
            continue
        tpl = xf_all[base_i]
        # 只换填充，保留 numFmtId / fontId / borderId / alignment 等一切原有属性
        tpl = re.sub(r'\sfillId="\d+"', f' fillId="{fill_idx}"', tpl)
        if 'fillId=' not in tpl:
            tpl = tpl.replace('<xf ', f'<xf fillId="{fill_idx}" ', 1)
        tpl = re.sub(r'\sapplyFill="[^"]*"', '', tpl).replace('<xf ', '<xf applyFill="1" ', 1)
        mapping[base_i] = xf_idx + len(added)
        added.append(tpl)
    if not added:
        return styles_xml, {}
    text = (text[:x.start()] + f'<cellXfs count="{xf_idx + len(added)}">' + body + ''.join(added)
            + '</cellXfs>' + text[x.end():])
    return text.encode('utf-8'), mapping


def add_green_fill(styles_xml: bytes) -> tuple[bytes, int | None]:
    """兼容旧调用：克隆首个 cellXf 挂绿色，返回其索引。"""
    out, mapping = add_green_fills(styles_xml, [0])
    return out, (mapping.get(0) if mapping else None)


def row_cell_styles(sheet_xml: bytes, template_row: int) -> dict[str, int]:
    """读出模板行每个列字母对应的 s 样式索引，供新增行逐列沿用。

    返回 {列字母: cellXf 索引}，与 append_rows(style_map=...) 的键口径一致。
    """
    text = sheet_xml.decode('utf-8')
    styles: dict[str, int] = {}
    for m in ROW_RE.finditer(text):
        found = re.search(r'\br="(\d+)"', m.group('attrs'))
        if not found or int(found.group(1)) != template_row:
            continue
        for c in CELL_RE.finditer(m.group('body') or ''):
            s = re.search(r'\ss="(\d+)"', c.group('attrs') or '')
            col = re.match(r'([A-Z]+)', c.group('ref'))
            if s and col:
                # v4.5.20 修正：键必须是列字母（A/B/C…），append_rows 按列字母查，
                # 此前写成完整引用 A59 导致 _sm.get('A') 永不命中，新增行退回模板原样式、绿底失效。
                styles[col.group(1)] = int(s.group(1))
        break
    return styles


def _row_is_blank(row_xml: str) -> bool:
    """判断一行是否为纯样式占位行：单元格全部自闭合、无 <v>/<f>/<is>。

    模板表尾部常留这样的占位行（29 个 <c r="X23" s="N"/>），它没有任何值，
    但会让 append_rows 的 last 取值把它算作「最后一行」，新数据因此接在
    空行之后，表内永久留下一条空行（第46期 12 号表 R23 即此）。
    """
    for m in CELL_RE.finditer(row_xml):
        body = m.group('body')
        if body and re.search(r'<(?:v|f|is)\b', body):
            return False
    return True


def append_rows(sheet_xml: bytes, template_row: int, rows: list[dict[str, str]],
                style_map: dict[str, int] | None = None,
                style_index: int | None = None) -> tuple[bytes, int]:
    """以 template_row 为样式模板追加数据行；单元格引用随行号平移，值按列字母覆盖。

    style_map 为 {列字母: 该列要用的 cellXf 索引}，逐列生效——日期列保留日期
    格式，序号列保留整数格式，文本列保留常规格式。样式映射缺该列时退回
    style_index（单一样式，旧行为），两者都缺则保留模板行原 s。
    """
    text = sheet_xml.decode('utf-8')
    row_matches = list(ROW_RE.finditer(text))
    all_rows = list(ROW_TAG_RE.finditer(text))

    def row_number(match: re.Match) -> int:
        found = re.search(r'\br="(\d+)"', match.group('attrs'))
        return int(found.group(1)) if found else -1

    tpl = next((m for m in row_matches if row_number(m) == template_row), None)
    if tpl is None or not rows:
        return sheet_xml, 0
    tpl_xml = tpl.group(0)
    # v4.5.21（第46期实测：12 号表 R23 空行）：模板尾部常有纯样式占位行
    # （29 个 <c s="N"/> 自闭合、无 v/f）。若把占位行算作最后一行，新数据
    # 会接在它后面，表内永久留下一条空行。先把尾部连续占位行剔除，再从
    # 最后一个「有数据」的行之后追加，占位槽正好被新行填满。
    blank_from = None
    for m in reversed(all_rows):
        if _row_is_blank(m.group(0)):
            blank_from = m.start()
        else:
            break
    if blank_from is not None and all_rows:
        text = text[:blank_from] + text[all_rows[-1].end():]
        row_matches = list(ROW_RE.finditer(text))
        all_rows = list(ROW_TAG_RE.finditer(text))
    if not all_rows:
        return sheet_xml, 0
    # Template sheets often contain styled but self-closing empty rows after the
    # last data row.  Count those too or appended records reuse an existing r=
    # and become invisible/overwritten in Excel.
    last = max(row_number(m) for m in all_rows)
    added = []
    for i, values in enumerate(rows, start=1):
        new_r = last + i

        xml = re.sub(r'\br="([A-Z]+)\d+"', lambda m: f'r="{m.group(1)}{new_r}"', tpl_xml)
        xml = re.sub(r'(<row\s+r=")\d+(")', lambda m: m.group(1) + str(new_r) + m.group(2), xml)
        # v4.5.20（缺陷B）：逐列套样式，不再整行套同一样式。
        _sm = style_map or {}

        def _restyle(m: re.Match) -> str:
            col = re.match(r'<c\s+r="([A-Z]+)\d+"', m.group(1))
            want = _sm.get(col.group(1)) if col else None
            if want is None:
                want = style_index
            if want is None:
                return m.group(0)
            return m.group(1) + f' s="{want}"'

        if _sm or style_index is not None:
            xml = re.sub(r'(<c\s+r="[A-Z]+\d+"[^>]*?)\ss="\d+"', _restyle, xml)

        # 模板行中未在 values 指定的单元格必须清空，禁止把上期数值/公式带入本期新增行
        def blank(m: re.Match) -> str:
            tag = m.group(0)
            ref_m = re.search(r'\br="([A-Z]+)(\d+)"', tag)
            if not ref_m or ref_m.group(1) in values:
                return tag
            s_m = re.search(r'\ss="(\d+)"', tag)
            want = _sm.get(ref_m.group(1))
            if want is None:
                want = style_index
            s_attr = f' s="{want}"' if want is not None else (
                f' s="{s_m.group(1)}"' if s_m else '')
            return f'<c r="{ref_m.group(1)}{new_r}"{s_attr}/>'

        xml = CELL_RE.sub(blank, xml)
        for col, val in values.items():
            ref = f'{col}{new_r}'
            pattern = re.compile(r'<c\s+r="' + re.escape(ref) + r'"[^>]*?(?:/>|>.*?</c>)', re.S)
            mm = pattern.search(xml)
            if mm:
                attrs = mm.group(0)
                want = _sm.get(col)
                if want is None:
                    want = style_index
                if want is not None:
                    attrs = re.sub(r'\ss="\d+"', f' s="{want}"', attrs)
                    if ' s=' not in attrs:
                        attrs = attrs.replace(f'r="{ref}"', f'r="{ref}" s="{want}"', 1)
                xml = pattern.sub(lambda _m: _cell_xml(ref, attrs, val), xml, count=1)
        added.append(xml)
    insert_at = text.rfind('</sheetData>')
    if insert_at < 0:
        return sheet_xml, 0
    text = text[:insert_at] + ''.join(added) + text[insert_at:]
    text = DIMENSION_RE.sub(lambda m: m.group(1) + str(last + len(rows)) + m.group(3), text, count=1)
    return text.encode('utf-8'), len(added)


def patch_workbook(src: Path, dst: Path, replacements: dict[str, str],
                   sheet_updates: dict[str, dict[str, str]] | None = None,
                   sheet_appends: dict[str, tuple[int, list[dict[str, str]]]] | None = None,
                   green_new_rows: bool = True
                   ) -> dict:
    """一次性完成文本替换 + 指定 sheet 的单元格改写 / 追加行，其余部件原样复制。"""
    parts = sheet_parts(src)
    sheet_updates = sheet_updates or {}
    sheet_appends = sheet_appends or {}
    target_parts = {parts[k]: v for k, v in sheet_updates.items() if k in parts}
    append_parts = {parts[k]: v for k, v in sheet_appends.items() if k in parts}
    report: dict = {'text_hits': {}, 'cells': {}, 'appended': {}, 'unmatched_sheets': [],
                    'green_xf': None, 'green_xf_map': {}}
    for k in list(sheet_updates) + list(sheet_appends):
        if k not in parts:
            report['unmatched_sheets'].append(k)
    green_xf = None
    # v4.5.20（缺陷B）：先读出每个待追加 sheet 的模板行逐列样式，再按这些
    # 源 cellXf 各克隆一个绿色副本，使新增行既上绿底又保留原列格式。
    append_style_maps: dict[str, dict[str, int]] = {}
    append_style_raw: dict[str, dict[str, int]] = {}
    dst.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(src) as zin, ZipFile(dst, 'w', ZIP_DEFLATED) as zout:
        infos = zin.infolist()
        base_styles: set[int] = set()
        if green_new_rows and append_parts:
            for part, (tpl_row, _rows) in append_parts.items():
                try:
                    raw_styles = row_cell_styles(zin.read(part), tpl_row)
                except KeyError:
                    raw_styles = {}
                append_style_raw[part] = raw_styles
                base_styles.update(raw_styles.values())
        styles_map: dict[int, int] = {}
        if green_new_rows and append_parts:
            for info in infos:
                if info.filename == 'xl/styles.xml':
                    _, styles_map = add_green_fills(zin.read(info.filename),
                                                    sorted(base_styles) or [0])
                    break
        if styles_map:
            green_xf = next(iter(styles_map.values()))
            report['green_xf'] = green_xf
            report['green_xf_map'] = {str(k): v for k, v in styles_map.items()}
            for part, raw_styles in append_style_raw.items():
                append_style_maps[part] = {col: styles_map.get(s, s)
                                           for col, s in raw_styles.items()}
        for info in infos:
            raw = zin.read(info.filename)
            if info.filename.endswith(XML_PARTS):
                raw, hits = _patch_text_nodes(raw, replacements)
                for key, n in hits.items():
                    report['text_hits'][key] = report['text_hits'].get(key, 0) + n
            if info.filename == 'xl/styles.xml' and styles_map:
                raw, _ = add_green_fills(raw, sorted(base_styles) or [0])
            if info.filename in target_parts:
                raw, cells = patch_cells(raw, target_parts[info.filename])
                report['cells'][info.filename] = cells
            if info.filename in append_parts:
                tpl, rows = append_parts[info.filename]
                raw, n = append_rows(raw, tpl, rows,
                                     style_map=append_style_maps.get(info.filename))
                report['appended'][info.filename] = n
            zout.writestr(info, raw)
    return report


def collect_text(src: Path, only_parts: tuple[str, ...] | None = None) -> str:
    """只读：拼接包内所有 XML 文本节点，供统计句式正则发现替换锚点。"""
    chunks: list[str] = []
    with ZipFile(src) as z:
        for name in z.namelist():
            if not name.endswith(XML_PARTS):
                continue
            if only_parts and not any(k in name for k in only_parts):
                continue
            try:
                text = z.read(name).decode('utf-8')
            except UnicodeDecodeError:
                continue
            chunks.extend(html.unescape(m.group(2)) for m in TEXT_NODE_RE.finditer(text))
    return ''.join(chunks)


def read_cell_values(src: Path, sheet: str, refs: list[str]) -> dict[str, str]:
    """只读：取指定单元格的显示文本（兼容 sharedStrings）。"""
    parts = sheet_parts(src)
    part = parts.get(sheet)
    if not part:
        return {}
    with ZipFile(src) as z:
        root = ET.fromstring(z.read(part))
        shared: list[str] = []
        if 'xl/sharedStrings.xml' in z.namelist():
            sst = ET.fromstring(z.read('xl/sharedStrings.xml'))
            ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
            shared = [''.join(t.text or '' for t in si.iter(ns + 't')) for si in sst.iter(ns + 'si')]
    ns = '{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
    out = {}
    for c in root.iter(ns + 'c'):
        ref = c.attrib.get('r')
        if ref not in refs:
            continue
        t = c.attrib.get('t')
        if t == 'inlineStr':
            out[ref] = ''.join(x.text or '' for x in c.iter(ns + 't'))
        else:
            v = c.find(ns + 'v')
            val = v.text if v is not None and v.text else ''
            out[ref] = shared[int(val)] if t == 's' and val.isdigit() and int(val) < len(shared) else val
    return out
