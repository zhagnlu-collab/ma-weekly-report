# -*- coding: utf-8 -*-
"""专业机构 PDF 四要素双通路解析（档案表通道 / 正文兜底通道）。

从第 46 期 professional_cooperation 14 条样本收敛出来的稳定实现：
  - 档案表通道：lab/labz 双归一修 is_kv 假阴性；(一)节页集合 ONE/EXT 剔后节干扰；
    同名族跨页合并，异名块并入主块并记 distractors。
  - 正文兜底通道：无档案表时的正文抽取，name 只取节内（键值式与叙述式都不得回退全文，
    否则会串到「三、其他合作方的情况」里的公司名）；legal/cap/reg 允许节内→全文回退，
    ctrl 只取节内（全文会串到「关联关系说明」段的其他主体实控人）。

对外只暴露 parse(path) -> dict，键：
  chan       命中通道：kv-p<页> / kv-loose / text
  ONE / EXT  (一)节页集合 / 含下一页的放宽集合
  name       C06 专业机构名称（去「（以下简称…」残尾、去汉字间断行空格）
  legal/cap/reg/ctrl   法定代表人 / 注册资本(原样单位) / 登记编码 / 实际控制人
  sh         股东表归一后的 "名称 比例%" 列表（无表时用「股权结构」段兜底）
  distractors 合并块里被让位的其他机构名（调试用，不出口径）
  d          原始键值字典（调试用）
"""
import re
import pdfplumber

import json, re, pdfplumber

BOX = "\uf052\uf0a3\uf0a1\uf0fe\u2611\u2610\u221a\u25a1\u2713\u2714\u00d7"
_BOXRE = re.compile("[" + re.escape(BOX) + "]")

def norm(s):
    if s is None: return ""
    s = _BOXRE.sub("", str(s))
    s = s.replace("\u3000", " ").replace("\n", " ")
    return re.sub(r"\s+", " ", s).strip()

def lab(s):
    s = norm(s).replace("／", "/")
    s = re.sub(r"^[0-9]{1,2}\s*[、.．]\s*", "", s)
    return re.sub(r"[:：]+$", "", s).strip()

def labz(s):
    return re.sub(r"\s+", "", lab(s))

def _kvget(d, key):
    # whitespace-insensitive lookup: label may be broken across lines,
    # e.g. "法定代表人/执行事务 合伙人" vs canonical "法定代表人/执行事务合伙人"
    if not d: return ""
    v = d.get(key)
    if v: return v
    z = labz(key)
    for k, vv in d.items():
        if labz(k) == z and vv: return vv
    return ""

ANCHOR = ["法人/组织全称", "法人/组织名称", "企业名称", "机构名称"]
ANCHOR_ANY = ANCHOR + ["姓名"]
FAMILY = set("""
法人/组织全称 法人/组织名称 企业名称 机构名称 姓名 协议主体性质 企业类型 类型
统一社会信用代码 备案编码 备案号 备案时间 登记编码 登记编号 管理人登记编号
法定代表人 法定代表人/执行事务合伙人 执行事务合伙人
成立日期 成立时间 注册资本 注册资本/出资额 实缴资本
注册地址 住所 主要办公地址 主要经营场所 经营范围 存续期限
主要股东 主要股东/实际控制人 实际控制人 控股股东
主营业务 主营业务/主要投资领域 主要投资领域 主要投资阶段 投资范围
是否为失信被执行人 是否有关联关系 股权结构 股东信息 股东情况 登记备案情况
私募基金名称 基金管理人名称 基金规模（万元） 基金规模 组织形式 投资类型 投资金额 出资方式
""".split())
FAMS = {re.sub(r"\s+", "", x) for x in FAMILY}

def is_kv(t):
    if not t or not t[0] or len(t[0]) != 2: return False
    ls = [lab(r[0]) for r in t if r and len(r) == 2]
    if not ls: return False
    ok = [l for l in ls if (l in FAMILY or labz(l) in FAMS)]
    return len(ok) >= max(1, len(ls) - 1) and len(ok) >= 2

def block_dict(rows):
    d = {}
    for r in rows:
        if not r or len(r) < 2: continue
        k, v = lab(r[0]), norm(r[1])
        if k and k not in d: d[k] = v
    return d

def pick_name(d):
    for k in ANCHOR:
        if d.get(k):
            v = d[k]
            v = re.sub(r"[（(]\s*以下简称.*$", "", v)
            v = re.sub(r"[（(]\s*简称[^）)]*[）)]", "", v)
            v = re.sub(r"^[—\-－–]+\s*", "", v)
            v = re.sub(r"(?<=[\u4e00-\u9fa5])\s+(?=[\u4e00-\u9fa5])", "", v)
            return v.strip(" ，,。；;")
    return ""

def name_of(rows):
    return pick_name(block_dict(rows))

def kv_blocks(tabs, pages=None):
    blocks, cur = [], None
    for pi, ti, t in tabs:
        if pages is not None and pi not in pages: continue
        if not is_kv(t): continue
        ls = [labz(r[0]) for r in t if r and len(r) == 2]
        is_anchor = any(l in {re.sub(r"\s+", "", a) for a in ANCHOR_ANY} for l in ls)
        if is_anchor:
            cur = {"page": pi, "rows": [list(r) for r in t]}
            blocks.append(cur)
        elif cur is not None:
            cur["rows"].extend([list(r) for r in t])
    return blocks

def merge_blocks(blocks):
    """主块 = 页序第一块；同（或未命名）块并入 main_rows 与 rows；
    异名后续块的 rows 仍并入 rows（保持旧行为），但只记异名、不进 main_rows，
    以便 legal/cap/ctrl/sh 只在主主体块内取——否则 605399 会取到 blk1
    「上海富宁华跃科技发展有限公司」的法定代表人吴光明。"""
    if not blocks: return []
    pri = blocks[0]
    pname = name_of(pri["rows"])
    main = [list(r) for r in pri["rows"]]
    for b in blocks[1:]:
        nm = name_of(b["rows"])
        if not pname or not nm or nm == pname:
            if b["rows"]:
                main.extend([list(r) for r in b["rows"]])
                pri["rows"].extend(b["rows"])
        else:
            pri.setdefault("distractors", []).append(nm)
            pri["rows"].extend(b["rows"])
    pri["main_rows"] = main
    return [pri]

SH_HDR = ["股东名称", "名称或姓名", "合伙人名称", "姓名或名称", "合伙人姓名或企业名称", "股东姓名"]
BAD_HDR = ["首期出资额", "承担责任方式", "变动前", "变动后", "住所", "证件号码",
           "证件名称及号码", "认缴出资金额", "投资方名称", "合伙人类别", "出资方式",
           "本次合作前", "本次合作后", "身份证"]

def is_fin(t):
    h = [lab(x) for x in t[0]]
    return bool(h) and (h[0] in ("项目", "科目") or "科目" in h[0])

def sh_table(tabs, pages, refname=""):
    for pi, ti, t in tabs:
        if pages is not None and pi not in pages: continue
        if not t or len(t) < 3 or len(t[0]) < 3: continue
        if is_fin(t): continue
        h = [lab(x) for x in t[0]]
        hj = "".join(h)
        if not any(k in hj for k in SH_HDR): continue
        if any(k in hj for k in BAD_HDR): continue
        rows = []
        for r in t[1:]:
            cells = [norm(x) for x in r]
            nm = ""
            for c in cells:
                if c and not re.fullmatch(r"[\d,.%\s\-—]+", c) and lab(c) not in ("合计", "小计"):
                    nm = c; break
            if not nm or lab(nm) in ("合计", "小计"): continue
            if refname and nm == refname: continue
            rat = ""
            for c in reversed(cells):
                if re.search(r"\d+(?:\.\d+)?\s*%", c): rat = c; break
            if not rat:
                for c in reversed(cells):
                    if re.fullmatch(r"\d+(?:\.\d+)?", c): rat = c; break
            rows.append((nm, rat))
        if rows: return pi, rows
    return None, []

def ratio_fix(rows):
    out = []
    for nm, ra in rows:
        nm = re.sub(r"^[—\-]+\s*", "", nm).strip()
        nm = re.sub(r"(?<=[\u4e00-\u9fa5])\s+(?=[\u4e00-\u9fa5])", "", nm)
        m = re.search(r"(\d+(?:\.\d+)?)", ra or "")
        if m:
            v = m.group(1)
            v = v.rstrip("0").rstrip(".") if "." in v else v
            out.append(f"{nm} {v}%")
        else:
            out.append(nm)
    return out

def sudo_sh(d):
    v = _kvget(d, "股权结构") or _kvget(d, "股东情况") or _kvget(d, "股东信息") or ""
    if not v: return []
    out = []
    for seg in re.split(r"[；;]|。", v):
        m = re.search(r"^(.+?)\s*持股(?:比例)?\s*[:：]?\s*(\d+(?:\.\d+)?)\s*%", seg)
        if m: out.append(f"{m.group(1).strip()} {m.group(2)}%")
    return out

def pick_legal(d):
    for k in ("法定代表人/执行事务合伙人", "法定代表人", "执行事务合伙人"):
        v = _kvget(d, k)
        if v: return v
    return ""

def pick_cap(d):
    for k in ("注册资本/出资额", "注册资本", "实缴资本"):
        v = _kvget(d, k)
        if v: return v
    return ""

def pick_reg(d):
    for k in ("备案编码", "登记编码", "登记编号", "备案号"):
        m = re.search(r"([A-Z]{1,4}\d{4,})", _kvget(d, k))
        if m: return m.group(1)
    for k in ("登记备案情况", "备案时间"):
        m = re.search(r"([A-Z]{1,4}\d{4,})", _kvget(d, k))
        if m: return m.group(1)
    return ""

def pick_ctrl(d):
    for k in ("主要股东/实际控制人", "实际控制人", "控股股东", "主要股东"):
        v = _kvget(d, k)
        if not v: continue
        m = re.search(r"实际控制人\s*[:：]?\s*([^\s，,。；;]+)", v)
        if m: return m.group(1)
        return v
    return ""

# ---------------- 节边界 ----------------
SEC1_RE = re.compile(r"[（(]一[)）][^\n]{0,40}?(?:基金管理人|执行事务合伙人|普通合伙人|专业机构|合作方|机构|基本情况)")
SEC2_RE = re.compile(r"[（(]二[)）]")

def page_marks(pdf):
    one, two = set(), set()
    for pi, p in enumerate(pdf.pages, 1):
        try: txt = p.extract_text() or ""
        except Exception: txt = ""
        if SEC1_RE.search(txt): one.add(pi)
        if SEC2_RE.search(txt): two.add(pi)
    return one, two

# ---------------- 文字兜底 ----------------
def pdf_text(path, maxp=6):
    buf = []
    with pdfplumber.open(path) as pdf:
        for p in pdf.pages[:maxp]:
            buf.append(p.extract_text() or "")
    return "\n".join(buf)

def section1(txt):
    m = SEC1_RE.search(txt)
    if not m: return txt
    rest = txt[m.start():]
    e = SEC2_RE.search(rest[5:])
    return rest[:e.start() + 5] if e else rest

_GEN_WORDS = ("股份有限公司", "有限责任公司", "有限公司", "有限合伙", "合伙企业",
              "股份公司", "集团", "公司", "合伙", "企业", "中心",
              "私募", "股权投资", "创业投资", "产业投资", "基金管理",
              "管理", "投资", "基金", "股权", "创业", "资本", "资产",
              "控股", "实业", "科技", "发展", "咨询", "产融", "创投", "产业")

_PLACES = ("内蒙古", "黑龙江", "北京", "上海", "天津", "重庆", "广东", "江苏", "浙江",
           "山东", "河南", "河北", "湖南", "湖北", "福建", "安徽", "江西", "四川",
           "云南", "贵州", "广西", "海南", "陕西", "甘肃", "青海", "宁夏", "新疆",
           "西藏", "辽宁", "吉林", "山西", "深圳", "广州", "杭州", "南京", "苏州",
           "宁波", "厦门", "青岛", "大连", "武汉", "成都", "西安", "合肥", "长沙",
           "郑州", "济南", "福州", "南昌", "昆明", "贵阳", "南宁", "海口", "兰州",
           "太原", "石家庄", "长春", "哈尔滨", "沈阳")


def _entity_core(name):
    """取机构登记名里的「字号」：剥前后地名、剥组织形式与高频行业词，剩下的连续汉字串。
    用于全文回退时的主体邻近校验（北京中科先行创业投资管理有限公司 -> 中科先行；
    西藏天玑基石创业投资有限公司 -> 天玑基石）。剥不干净或剩太短则返回空串，
    全文回退一律不采信（宁缺勿错，登记编号错挂到别的主体上比留空更糟）。"""
    s = re.sub(r"[（(][^)）]*[)）]", "", name or "")
    s = re.sub(r"[^\u4e00-\u9fa5]", "", s)
    if not s:
        return ""
    changed = True
    while changed:
        changed = False
        for p in _PLACES:
            if s.startswith(p) and len(s) > len(p):
                s = s[len(p):]
                changed = True
                break
    changed = True
    while changed:
        changed = False
        for g in _GEN_WORDS:
            if g and g in s:
                s = s.replace(g, "")
                changed = True
    return s if len(s) >= 2 else ""


def text_facts(path):
    txt = pdf_text(path)
    sec = section1(txt)
    d = {}
    # name：键值式只取节内（回退全文会串到「其他合作方」的公司名称）
    m = re.search(r"(?:企业名称|公司名称|机构名称)\s*[:：]\s*([^\s:：\n]+)", sec)
    if m:
        d["name"] = m.group(1)
    if "name" not in d:
        m = re.search(r"名称\s*[:：]\s*([^\s:：\n]+)", sec)
        if m:
            d["name"] = m.group(1)
    if "name" in d:
        d["name"] = re.sub(r"[（(]\s*以下简称.*$", "", d["name"]).strip(" ，,。；;")
    # name：叙述式兜底（节内压平后取「与X（以下简称」的全称 X；只用节内，避免串到其他合作方）
    flatsec = re.sub(r"\s+", "", sec)
    if not d.get("name"):
        m = re.search(r"与([\u4e00-\u9fa5（）()]{6,40}?)（以下简称", flatsec)
        if m:
            d["name"] = m.group(1)
    # name：节标题式兜底（300856 类散文式节把机构名写在节标题行「——X」，
    # 原文断行成「——上海盛宇股\n权投资基金管理有限公司」，须先压平再取）
    if not d.get("name"):
        m = re.search(r"[—\-－–]{2,}([\u4e00-\u9fa5（）()]{2,60}?(?:有限责任公司|有限公司|合伙企业|中心|公司))", flatsec)
        if m:
            d["name"] = m.group(1)
    # legal：节内→全文
    for src in (sec, txt):
        m = re.search(r"法定代表人\s*(?:/执行事务合伙人)?\s*[:：]?\s*([\u4e00-\u9fa5]{2,4})(?![\u4e00-\u9fa5])", src)
        if m:
            d["legal"] = m.group(1)
            break
    # cap：节内→全文
    for src in (sec, txt):
        m = re.search(r"注册资本\s*(?:/出资额)?\s*[:：]?\s*(?:人民币)?\s*([\d,]+(?:\.\d+)?)\s*(万元|亿元|万人民币)", src)
        if m:
            d["cap"] = m.group(1) + " " + m.group(2)
            break
    # reg：节内直接采信；全文回退必须过「主体邻近校验」——命中编号之前 120 字内
    # 须出现本主体字号，否则该编号属于别的主体。300533 全文首个命中是
    # 「基石资产管理股份有限公司…登记为私募基金管理人，登记编号为P1002245」，
    # 与本节主体西藏天玑基石创业投资有限公司不是同一家，必须丢弃；
    # 002176 全文首个命中前置紧邻「中科先行创投」，属本主体简称，保留。
    reg_re = re.compile(r"(?:登记编号|登记编码|备案编码|备案号)\s*[:：]?\s*(?:为)?\s*([A-Z]{1,4}\d{4,})")
    m = reg_re.search(sec)
    if m:
        d["reg"] = m.group(1)
    else:
        core = _entity_core(d.get("name", ""))
        if core:
            for m in reg_re.finditer(txt):
                win = re.sub(r"\s+", "", txt[max(0, m.start() - 120):m.start()])
                if core in win:
                    d["reg"] = m.group(1)
                    break
    # ctrl：仅节内（避免全文串到关联方段落）
    joined = re.sub(r"\n(?=[\u4e00-\u9fa5])", "", sec)
    m = re.search(r"实际控制人\s*(?:为|是)?\s*[:：]?\s*([\u4e00-\u9fa5]{2,6})(?![\u4e00-\u9fa5])", joined)
    if m:
        d["ctrl"] = m.group(1)
    # sh：叙述式比例（301381 类无股东表，比例写在「11.股东信息：X持有其AA%的股权，
    # Y持有其BB%的股权，Z持有其CC%的股权。」内；多主体以「，」切分，主体取全名）
    sm = re.search(r"(?:股东信息|股权结构|股东情况)\s*[:：]?([^。]{0,400})", flatsec)
    if sm:
        seg = sm.group(1)
        buf = []
        for m in re.finditer(r"([\u4e00-\u9fa5（）()]{2,40}?)(?:持有其|持股|持有)\s*(?:比例)?\s*[:：]?\s*(\d+(?:\.\d+)?)\s*%", seg):
            buf.append("%s %s%%" % (m.group(1), m.group(2)))
        if buf:
            d["_sh"] = buf
    return d


def parse(path):
    tabs, pages_marks = [], (set(), set())
    with pdfplumber.open(path) as pdf:
        pages_marks = page_marks(pdf)
        for pi, p in enumerate(pdf.pages, 1):
            for ti, t in enumerate(p.extract_tables() or []):
                tabs.append((pi, ti, t))
    one, two = pages_marks
    ONE = set(one)
    EXT = set(one) | {p + 1 for p in one}
    out = {"chan": "", "ONE": sorted(ONE), "EXT": sorted(EXT)}
    blocks = merge_blocks(kv_blocks(tabs, EXT if ONE else None))
    d, dm = {}, {}
    if blocks:
        d = block_dict(blocks[0]["rows"]); out["chan"] = f"kv-p{blocks[0]['page']}"
        dm = block_dict(blocks[0].get("main_rows") or blocks[0]["rows"])
        out["distractors"] = blocks[0].get("distractors", [])
    else:
        loose = {}
        for pi, ti, t in tabs:
            if ONE and pi not in EXT: continue
            if not is_kv(t): continue
            dd = block_dict([list(r) for r in t])
            if {"股权结构", "实际控制人", "股东信息", "股东情况", "登记备案情况"} & set(dd):
                for k, v in dd.items(): loose.setdefault(k, v)
        if loose:
            d = loose; out["chan"] = "kv-loose"
    if not d:
        d = text_facts(path); out["chan"] = "text"
    out["name"] = pick_name(d) or d.get("name", "")
    out["legal"] = pick_legal(dm) or pick_legal(d) or d.get("legal", "")
    out["cap"] = pick_cap(dm) or pick_cap(d) or d.get("cap", "")
    out["reg"] = pick_reg(dm) or pick_reg(d) or d.get("reg", "")
    out["ctrl"] = pick_ctrl(dm) or pick_ctrl(d) or d.get("ctrl", "")
    pi, rows = sh_table(tabs, EXT if ONE else None, out["name"])
    sh = ratio_fix(rows) if rows else (sudo_sh(dm) or sudo_sh(d) or d.get("_sh") or [])
    out["sh"] = sh
    out["d"] = d
    return out


__all__ = ["parse", "pdf_text", "section1", "text_facts", "norm", "lab", "is_kv"]


if __name__ == "__main__":
    import sys
    for p in sys.argv[1:]:
        r = parse(p)
        sys.stdout.write(
            "%s  chan=%s  name=%r  legal=%r  cap=%r  reg=%r  ctrl=%r  sh=%d\n"
            % (p, r["chan"], r["name"], r["legal"], r["cap"], r["reg"],
               r["ctrl"], len(r["sh"])))
