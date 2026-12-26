"""合并引擎：按主键把「来源表格」里的内容补进「原始表格」。

只用标准库（配合同目录的 xlsxrw.py），可在任何一个装了 python3 的
支持 UOS 和 Windows，合并任务在本地处理。

术语
----
原始表格：要填写的那份表（内容待补，格式必须保持不动）
来源表格：已经填好内容、交回来的表（可以有很多份）
主键列  ：用来对号的列（可以是一列，也可以多列同时相等）
保护区  ：原始表格里不许改动的地方（行 / 列 / 矩形区域），
          保护区以外的格子才会被合并写入。

冲突处理原则（用户要求）：只要出现「同一格被两个来源填了不同内容」，
整批合并立即阻断，不生成任何结果文件，并列出具体行/列/来源。
"""

import os
import hashlib
from collections import Counter
import re
import shutil
import sys
import tempfile
import unicodedata
from types import SimpleNamespace

import xlsxrw
from xlsxrw import XlsxError, Book, cell_ref

DEFAULT_PROTECT_ROWS = (0,)

# 制作人（低调地写在几处不显眼的地方：合并报告末尾、说明窗口底部、包信息里）
CREDIT = "TQM · 无敌的 DeepSeek"


# ---------------------------------------------------------------- 小工具
class SaveError(XlsxError):
    u"""结果写不进去（没权限 / 被占用 / 磁盘问题）时抛。调用方可以据此换目录重试。"""


def norm(v):
    """用于比较的归一化：去首尾空格、全角空格、换行、合并内部多空格。"""
    if v is None:
        return ""
    s = str(v)
    s = s.replace("\u3000", " ").replace("\xa0", " ")
    s = re.sub(r"[\r\n\t]+", " ", s)
    s = re.sub(r" {2,}", " ", s)
    return s.strip()


def looks_numeric_text(v):
    s = str(v).strip()
    return re.fullmatch(r"-?(0|[1-9]\d*)(\.\d+)?", s) is not None


def head_norm(v):
    """表头比较专用：在 norm 的基础上再容忍“必填星号、冒号、括号差异”。"""
    t = norm(v)
    if not t:
        return ""
    t = t.replace("：", ":").replace("（", "(").replace("）", ")")
    t = t.replace("＊", "*")
    while t and t[-1] in ":*":
        t = t[:-1].strip()
    t = re.sub(r"\s+", "", t)          # 表头里的空格一律不算（“客户 名称”也算同一个）
    return t


def head_loose(v):
    """更宽松的表头比较：再去掉“（必填）”“【选填】”这类后缀和结尾星号。"""
    t = head_norm(v)
    if not t:
        return ""
    t = re.sub(r"[\(\[【](?:必填|选填|可选|必选)[\)\]】]$", "", t)
    t = re.sub(r"(必填|选填|可选|必选)$", "", t)
    t = t.rstrip(":*-_ ")
    return t


def parse_int_list(text):
    """'1,2,5' 或 '1-3' 或 'A,B' -> 0 基索引列表。"""
    out = []
    if not text:
        return out
    for part in re.split(r"[,，;；\s]+", str(text).strip()):
        if not part:
            continue
        m = re.fullmatch(r"(\d+)\s*[-~]\s*(\d+)", part)
        if m:
            a, b = int(m.group(1)), int(m.group(2))
            if a > b:
                a, b = b, a
            out.extend(range(a - 1, b))
            continue
        if re.fullmatch(r"\d+", part):
            out.append(int(part) - 1)
            continue
        m = re.fullmatch(r"([A-Za-z]+)(\d*)", part)
        if m:
            col = xlsxrw.col_to_index(m.group(1).upper())
            if m.group(2):
                out.append((int(m.group(2)) - 1, col))   # 单元格 (行, 列)
            else:
                out.append(col)                          # 列字母
            continue
        raise ValueError("看不懂「%s」，请用 1,2,5 或 1-3 或 A,B 这样的写法。" % part)
    return out


def parse_rects(text):
    """'C3:D10, F1:F9' -> [(r1,c1,r2,c2), ...]（0 基，含端点）"""
    out = []
    for part in re.split(r"[,，;；\s]+", (text or "").strip()):
        if not part:
            continue
        m = re.fullmatch(r"([A-Za-z]+)(\d+):([A-Za-z]+)(\d+)", part)
        if not m:
            raise ValueError("看不懂区域「%s」，请写成 C3:D10 这种样式。" % part)
        c1, r1 = xlsxrw.col_to_index(m.group(1).upper()), int(m.group(2)) - 1
        c2, r2 = xlsxrw.col_to_index(m.group(3).upper()), int(m.group(4)) - 1
        out.append((min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)))
    return out


class ProtectZone(object):
    """保护区：行 / 列 / 矩形，任一条命中即视为受保护。主键列永远受保护。"""

    def __init__(self, rows=(), cols=(), rects=(), key_cols=()):
        self.rows = set(rows)
        self.cols = set(cols)
        self.rects = list(rects)
        self.key_cols = set(key_cols)

    def protected(self, r, c):
        if r in self.rows or c in self.cols or c in self.key_cols:
            return True
        for r1, c1, r2, c2 in self.rects:
            if r1 <= r <= r2 and c1 <= c <= c2:
                return True
        return False

    def describe(self):
        bits = []
        if self.rows:
            bits.append("保护行 " + ",".join(str(r + 1) for r in sorted(self.rows)))
        if self.cols:
            bits.append("保护列 " + ",".join(xlsxrw.index_to_col(c) for c in sorted(self.cols)))
        if self.rects:
            bits.append("保护区域 " + ",".join(
                "%s%d:%s%d" % (xlsxrw.index_to_col(c1), r1 + 1,
                               xlsxrw.index_to_col(c2), r2 + 1)
                for r1, c1, r2, c2 in self.rects))
        return "；".join(bits) or "无"


class Conflict(object):
    __slots__ = ("sheet", "row", "key", "col", "col_name", "kind", "a", "b")

    def __init__(self, sheet, row, key, col, col_name, kind, a, b):
        self.sheet = sheet      # 工作表名
        self.row = row          # 0 基行号
        self.key = key          # 主键显示值
        self.col = col          # 0 基列号
        self.col_name = col_name
        self.kind = kind        # 'diff' 值不同 / 'same' 值相同（提示）
        self.a = a              # (文件名, 行号, 值)
        self.b = b

    def as_row(self):
        def fmt(x):
            if not x:
                return ""
            return "%s（第 %d 行 → %s）" % (x[0], x[1] + 1, x[2])
        return [str(self.row + 1), self.key, self.col_name,
                "异值冲突" if self.kind == "diff" else "同值重复",
                fmt(self.a), fmt(self.b)]


class SheetPlan(object):
    """一张工作表的合并计划（不落盘）。"""

    def __init__(self, name):
        self.name = name
        self.base = None            # xlsxrw.SheetValues
        self.header_row = 0         # 表头所在的 0 基行号
        self.header_hint = None     # 自动认出来的表头行：(1 起行号, 文字列表)
        self.key_cols = []
        self.key_names = []
        self.fill_cols = []         # 允许写入的列
        self.fill_names = []
        self.untitled_cols = []     # 其中“主表没有表头、按列位置对应”的列
        self.added_cols = []        # 来源表有、原始表没有，追加到右边的列 [(列号, 列名)]
        self.dup_rows = {}          # 原始表格里重复的主键 -> [行号…]（结果里标黄）
        self.new_rows = []          # 来源有、主表没有的主键行：[{kv, row, cells, who}]
        self.zone = None
        self.targets = {}           # (r, c) -> {"text","numeric","who","before","over"}
        self.stats = {"rows": 0, "filled": 0, "empty": 0, "skipped": 0,
                      "conflicts": 0, "sources": 0, "overwritten": 0,
                      "changed": 0, "same": 0}
        self.warnings = []


class Analysis(object):
    def __init__(self, base_path):
        self.base_path = base_path      # 用户选的那个文件（可能 .xls）
        self.base_xlsx = base_path      # 实际用于读写的 xlsx（转换后）
        self.sheets = []            # [SheetPlan]
        self.conflicts = []
        self.warnings = []
        self.mode = "single"
        self.policy = "block"       # block：有冲突就停；allow：标注后放行
        self.mark_font = False      # 修正过的格子标成红字？（默认不标）
        self.mark_fill_rgb = None   # 修正过的格子加底纹就用这个颜色

    @property
    def hard_conflicts(self):
        """真正需要人拍板的冲突（主键重复但内容一样的不算）。"""
        return [c for c in self.conflicts if c.kind == "diff"]

    @property
    def ok(self):
        return not self.hard_conflicts or self.policy == "allow"

    def total_filled(self):
        return sum(s.stats["filled"] for s in self.sheets)

    def total_overwritten(self):
        return sum(s.stats.get("overwritten", 0) for s in self.sheets)

    def total_changed(self):
        """和主表原值不一致的格子数（“只更新不一致的部分”时有用）。"""
        return sum(s.stats.get("changed", 0) for s in self.sheets)

    def diff_preview(self, limit=200):
        """不一致的格子清单，供界面上先看一眼再决定。"""
        out = []
        for plan in self.sheets:
            for (r, c), t in sorted(plan.targets.items()):
                before = plan.base.get(r, c)
                if norm(before) == norm(t.get("text")):
                    continue
                out.append((plan.name, r, c,
                            _col_name(plan.base, c, plan.header_row),
                            before, t.get("text")))
                if len(out) >= limit:
                    return out
        return out


# ---------------------------------------------------------------- 关键：读表
class _Ctx(object):
    def __init__(self):
        self.books = {}

    def book(self, path):
        key = os.path.abspath(path)
        if key not in self.books:
            self.books[key] = Book(path)
        return self.books[key]

    def close(self):
        for b in self.books.values():
            b.close()
        self.books = {}


_ZERO_WIDTH = ("\u200b", "\u200c", "\u200d", "\ufeff")
_PUNCT_TABLE = {ord(c): "," for c in "，、;；：／·"}


def _sheet_key(name):
    """工作表名的“宽容比较键”：忽略全/半角、标点、空格和零宽字符。

    不同软件写出来的名字经常只差在标点上（“项目、节点、进度” vs
    “项目，节点，进度” vs “项目,节点,进度”），用户看着一样，程序却
    对不上。这里把它们归一到同一个键，只用来找表，真正用的还是文件里
    原来的名字。
    """
    s = name or ""
    for ch in _ZERO_WIDTH:
        s = s.replace(ch, "")
    s = unicodedata.normalize("NFKC", s)
    s = s.translate(_PUNCT_TABLE)
    s = re.sub(r"\s+", "", s)
    return s.lower()


def _match_sheet(book, wanted):
    """按名字找工作表，找不到再做一次宽容匹配；返回真实名字或 None。"""
    names = book.sheet_names()
    if wanted in names:
        return wanted
    key = _sheet_key(wanted)
    if not key:
        return None
    hits = [n for n in names if _sheet_key(n) == key]
    if len(hits) == 1:
        return hits[0]
    return None


def _resolve_named(book, wanted):
    """按名字取工作表，找不到抛 XlsxError（带可用列表）。"""
    hit = _match_sheet(book, wanted)
    if hit is not None:
        return hit
    raise XlsxError("「%s」里没有名为「%s」的工作表（它有：%s）。\n\n"
                    "如果看着一样却对不上，多半是名字里的标点或空格不一样"
                    "（比如“、”和“，”）。"
                    % (os.path.basename(book.path), wanted,
                       "、".join(book.sheet_names())))


def _detect_sheet_mode(base_book, base_sheet, source_sheet, mode, sheets=None):
    """返回要处理的工作表名列表。

    sheets 给了就用它（可任意勾选几张，顺序即处理顺序）；
    否则按 mode / base_sheet 的老规则。
    """
    if sheets:
        seen, out = set(), []
        names = base_book.sheet_names()
        for s in sheets:
            s = (s or "").strip()
            if not s:
                continue
            real = _match_sheet(base_book, s)
            if real is None:
                raise XlsxError("「%s」里没有名为「%s」的工作表（它有：%s）。\n\n"
                                "如果看着一样却对不上，多半是名字里的标点或空格"
                                "不一样（比如“、”和“，”）。"
                                % (os.path.basename(base_book.path), s,
                                   "、".join(names)))
            if real not in seen:
                seen.add(real)
                out.append(real)
        if not out:
            raise XlsxError("没有选中任何工作表。")
        return out
    if mode == "all":
        return [s for s in base_book.sheet_names()]
    if base_sheet:
        return [_resolve_named(base_book, base_sheet)]
    return [base_book.sheet_names()[0]]


def _source_sheet_name(book, wanted, base_sheet, allow_any_single=True):
    """来源表要用哪张工作表。

    allow_any_single：来源只有一张工作表时，名字对不上也拿它顶上。
    一次只合并一张原始表时这样做很方便；但一次合并好几张时不能这么做——
    同一张来源表会被搬进每一张原始表，按列位置硬填，会填错内容。
    """
    if wanted in (None, "", "*"):
        real = _match_sheet(book, base_sheet)
        if real is not None:
            return real
        names = book.sheet_names()
        if len(names) == 1 and allow_any_single:   # 来源只有一张表：不用管它叫什么
            return names[0]
        raise XlsxError(
            "「%s」里没有与原始表格同名的「%s」工作表。\n\n"
            "它有的是：%s\n如果来源表格把工作表改了名，请在「第 2 步」里"
            "指定来源使用哪张工作表。"
            % (os.path.basename(book.path), base_sheet, "、".join(names)))
    try:
        return _resolve_named(book, wanted)
    except XlsxError:
        names = book.sheet_names()
        if len(names) == 1 and allow_any_single:   # 这份来源只有一张表：名字对不上也用它
            return names[0]
        raise


def _sheet_opt_for(sheet_opts, sheet_name):
    """按表名取每张表的设置（同样容忍标点/空格差异）。"""
    if not sheet_opts:
        return {}
    if sheet_name in sheet_opts:
        return sheet_opts.get(sheet_name) or {}
    key = _sheet_key(sheet_name)
    for name, opt in sheet_opts.items():
        if _sheet_key(name) == key:
            return opt or {}
    return {}


def _header_index(sv, header_row):
    """表头所在行（0 基）。header_row 是 1 起的行号；超范围就夹到有效区间。"""
    n = len(sv.rows)
    if n == 0:
        return 0
    idx = max(1, int(header_row or 1)) - 1
    return max(0, min(idx, n - 1))


def _detect_source_header(sv, want_idx, key_names):
    """来源表的表头行：优先看它是否也在第 want_idx 行；
    不是的话在前 25 行里找“同时包含所有主键列名”的那一行（容错）。"""
    names = [head_loose(k) for k in key_names if norm(k)]
    if not names:
        return _header_index(sv, want_idx + 1)
    cur = [head_loose(sv.get(want_idx, c)) for c in range(sv.width())]
    if all(n in cur for n in names):
        return min(want_idx, max(0, len(sv.rows) - 1))
    for r in range(0, min(len(sv.rows), 25)):
        row = [head_loose(sv.get(r, c)) for c in range(sv.width())]
        if all(n in row for n in names):
            return r
    return _header_index(sv, want_idx + 1)


def _resolve_keys(base, want, h=0):
    """确定主键列：want 可以是列号列表 / 列名列表 / None（自动）。"""
    width = base.width()
    headers = [head_norm(base.get_merged(h, c)) for c in range(width)]
    if want:
        cols, names = [], []
        for w in want:
            if isinstance(w, int):
                if w < 0 or w >= width:
                    raise XlsxError("主键列 %d 超出范围（共 %d 列）。" % (w + 1, width))
                cols.append(w)
                names.append(headers[w] or xlsxrw.index_to_col(w))
            else:
                t = head_norm(w)
                if t in headers:
                    c = headers.index(t)
                    cols.append(c)
                    names.append(headers[c])
                else:
                    raise XlsxError("原始表格里没有名为「%s」的列（表头：%s）。"
                                    % (w, " / ".join(h for h in headers if h)[:80]))
        return cols, names
    if not headers or not headers[0]:
        return [0], [xlsxrw.index_to_col(0)]
    return [0], [headers[0]]


def _col_blocked(zone, c):
    """矩形保护按格判断，不能把矩形外的同行或同列一起锁定。"""
    return c in zone.cols or c in zone.key_cols


def _blocked_header(plan,col):
    return col>=16384 or col in plan.zone.cols or any(
        a<=plan.header_row<=b and x<=col<=y for a,x,b,y in plan.zone.rects)


def _fill_name(base, c, h=0):
    """一列在界面上怎么称呼：有表头用表头，没表头就写“C 列（无表头）”。"""
    v = norm(base.get_merged(h, c))
    return v or ("%s 列（无表头）" % xlsxrw.index_to_col(c))


def _src_col_has_content(s, c):
    """来源表的第 c 列里有没有东西（表头或数据都算），没表头也照样认。"""
    sv = s.base
    if c >= sv.width():
        return False
    if norm(sv.get_merged(s.h, c)):
        return True
    for r in range(s.h + 1, len(sv.rows)):
        if norm(sv.get_merged(r, c)):
            return True
    return False


# ---------------------------------------------------------------- 颜色（标红识别）
def rgb_parts(rgb):
    if not rgb:
        return None
    h = str(rgb).upper()[-6:]
    if len(h) != 6:
        return None
    try:
        return (int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
    except ValueError:
        return None


def is_redish(rgb):
    """够红就算“标红”：红色分量明显高于绿蓝。橙红、深红也算。"""
    p = rgb_parts(rgb)
    if not p:
        return False
    r, g, b = p
    return r >= 140 and (r - max(g, b)) >= 60


def _is_marked(s, r, c, colors=None):
    """来源表这一格是不是被人工标了红（看**字体颜色**，不是单元格底色）。

    Excel 里“把这行字标红”= 改字体颜色，所以只认字色；单元格填成红底但字是黑的，
    不算标红。**一格内只有一部分字是红的**（富文本片段，比如“订单已发货”里只有
    “已发货”是红的）也算标红。colors 给了就只认这些颜色。
    """
    rgb = s.base.font_of(r, c)
    if rgb:
        if colors:
            want = set(str(x).upper()[-6:] for x in colors)
            if str(rgb).upper()[-6:] in want:
                return True
        elif is_redish(rgb):
            return True
    return bool(s.base.has_red_run(r, c))


def _same_payload(s, r1, r2, cols, hb=None):
    """同一份来源表里两行，待填的列内容是不是完全一样。"""
    for c in cols:
        sc = s.colmap.get(c)
        if sc is None:
            continue
        if norm(s.base.get(r1, sc)) != norm(s.base.get(r2, sc)):
            return False
    return True


def check_headers(names):
    from collections import Counter
    dup=[n for n,k in Counter(head_norm(t) for t in names).items() if n and k>1]
    if dup:
        raise XlsxError("表头重复："+ "、".join(dup[:8])+"。请用数据处理窗口展开多行表头，或为各列设置唯一名称。")

def _source_colmap(base, src, hb, hs):
    """原始表每一列 -> 这份来源表里的第几列（按表头名对齐）。

    返回 {原始表列号: 来源表列号}；对不上的列不出现，表示这份来源不提供它。
    原始表里表头是空的列不参与命名对齐（那种列本来就按列位置取数）。

    表头先按 head_norm 精确比；还比不上的再用 head_loose（忽略“（必填）”“*”
    这类后缀）试一次，这样两边的表头格式略有出入也能对上。
    """
    base_headers = [head_norm(base.get_merged(hb, c))
                    for c in range(base.width())]
    src_headers = [head_norm(src.get_merged(hs, c))
                   for c in range(src.width())]
    check_headers(base_headers)
    check_headers(src_headers)
    check_headers([head_loose(n) for n in src_headers])
    check_headers([head_loose(n) for n in base_headers])
    first, loose = {}, {}
    for sc, name in enumerate(src_headers):
        if not name:
            continue
        if name not in first:
            first[name] = sc
        key = head_loose(name)
        if key and key not in loose:
            loose[key] = sc
    m = {}
    for bc, name in enumerate(base_headers):
        if name:
            if name in first:
                m[bc] = first[name]
            else:
                sc = loose.get(head_loose(name))
                if sc is not None:
                    m[bc] = sc
    from rules26 import blanks
    empty=blanks({i:head_loose(n) for i,n in enumerate(base_headers) if n},
                 {i:head_loose(n) for i,n in enumerate(src_headers) if n},
                 base.width(),src.width(),0)
    for sc,bc in empty.items():
        if bc<base.width() and sc<src.width():m[bc]=sc
    if len(set(m.values())) != len(m):
        raise XlsxError("多列指向同一来源列，请先统一表头。")
    return m


def _append_missing_columns(plan, srcs, hb):
    """来源表里有、原始表里没有的列，追加到原始表右边。

    典型场景：原始表只有「记录编号 / 项目名称 / 年份」三列，而别人交回来的
    表还多出「交付数量 / 交付说明 / 备注」——光靠“按表头找同名列”永远填不进去，
    因为原始表根本没有那几列。这里把它们按来源表里的表头名追加到右侧，
    再把值按主键填进去。

    只在**表头名对得上**时追加；来源表里那些自己都没表头的列不追加（那种多半是
    临时备注列，贸然加进结果表反而是噪音）。
    """
    base = plan.base
    start = base.width()
    known = set()
    for c in range(start):
        nm = head_norm(base.get_merged(hb, c))
        if nm:
            known.add(nm)

    order = []                  # 追加顺序：来源表 -> 列号 -> 第一次出现的名字
    per_src = {}                # 列名 -> {来源下标: 来源列号}
    for si, s in enumerate(srcs):
        mapped = set(s.colmap.values())
        for sc in range(s.base.width()):
            if sc in mapped:          # 这一列已经对上原始表某列了
                continue
            nm = head_norm(s.base.get_merged(s.h, sc))
            if not nm or nm in known:
                continue
            slot = per_src.setdefault(nm, {})
            if si not in slot:
                slot[si] = sc
            if nm not in order:
                order.append(nm)

    if not order:
        return []

    added = []
    for i, nm in enumerate(order):
        c = start + i
        if _blocked_header(plan,c):
            plan.warnings.append("新增列「%s」的表头受保护或超出列数限制，整列跳过。"%nm)
            continue
        added.append((c, nm))
        plan.fill_cols.append(c)
        plan.fill_names.append(nm)
        for si, s in enumerate(srcs):
            sc = per_src[nm].get(si)
            if sc is not None:
                s.colmap[c] = sc

    # 把表头名字补到原始表的表头行上：报告、预览、提示文字都按真实列名显示；
    # 顺带把所有行补宽，后面按列号取值不会越界。
    width = start + len(order)
    for row in base.rows:
        while len(row) < width:
            row.append("")
    if hb < len(base.rows):
        for c, nm in added:
            base.rows[hb][c] = nm
    plan.added_cols = added
    return added


def _find_src_col(src, want):
    """在来源表里按表头名找一列：先严格（空格/全半角/换行都归一），再宽松（忽略标点）。"""
    w = head_norm(want)
    if not w:
        return None
    width = src.base.width()
    for c in range(width):
        h = head_norm(src.base.get_merged(src.h, c))
        if h and h == w:
            return c
    wl = head_loose(want)
    for c in range(width):
        h = head_norm(src.base.get_merged(src.h, c))
        if h and head_loose(h) == wl:
            return c
    return None


def _dedup_name(name, taken):
    cand = "%s（来源）" % name
    n = 2
    while head_norm(cand) in taken:
        cand = "%s（来源%d）" % (name, n)
        n += 1
    return cand


def _append_picked_columns(plan, srcs, hb, picked):
    """只把点名的那几列（来自来源表）追加到原始表最右边，其余列一概不动。

    和 _append_missing_columns 的区别：
      · 那个是“自动认出主表没有的列，全都加进来”；
      · 这个是“我说要哪几列就只要哪几列”，主表本来就有的列也可以再取一份，
        取来的那一份会叫「列名（来源）」，绝不覆盖主表原来的列。
    """
    base = plan.base
    start = base.width()
    taken = set()
    for c in range(start):
        nm = head_norm(base.get_merged(hb, c))
        if nm:
            taken.add(nm)

    order = []                       # [(追加后的列名, {来源下标: 来源列号})]
    for want in picked:
        w = norm(want)
        if not w:
            continue
        cols = {}
        for si, s in enumerate(srcs):
            sc = _find_src_col(s, w)
            if sc is not None:
                cols[si] = sc
        if not cols:
            avail = []
            for s in srcs:
                for c in range(s.base.width()):
                    nm = norm(s.base.get_merged(s.h, c))
                    if nm and nm not in avail:
                        avail.append(nm)
            raise XlsxError(
                "来源表里没有「%s」这一列。\n\n"
                "来源表里有的列：%s\n\n"
                "（这里填的是**来源表**里的列名，不必和主表的列名一样；"
                "多个用逗号隔开。）" % (w, "、".join(avail[:40]) or "（都没有表头）"))
        name = w if head_norm(w) not in taken else _dedup_name(w, taken)
        taken.add(head_norm(name))
        order.append((name, cols))

    if not order:
        return []

    added = []
    for i, (nm, cols) in enumerate(order):
        c = start + i
        if _blocked_header(plan,c):
            plan.warnings.append("新增列「%s」的表头受保护或超出列数限制，整列跳过。"%nm)
            continue
        added.append((c, nm))
        plan.fill_cols.append(c)
        plan.fill_names.append(nm)
        for si, s in enumerate(srcs):
            sc = cols.get(si)
            if sc is not None:
                s.colmap[c] = sc

    width = start + len(order)
    for row in base.rows:
        while len(row) < width:
            row.append("")
    if hb < len(base.rows):
        for c, nm in added:
            base.rows[hb][c] = nm
    plan.added_cols = added
    return added


def _fill_columns(base, srcs, key_cols, zone, want, h=0, fill_untitled=True):
    """决定哪些列允许写入。返回 (列号, 列名, 无表头列号)。

    有表头的列按表头名对——每份来源表各对各的，列顺序被改过也能对上；
    没表头的列（主表那一格表头是空的）按“同一个列位置”去来源表取。
    """
    width = base.width()
    headers = [norm(base.get(h, c)) for c in range(width)]
    untitled = []
    if want:
        cols = [c for c in want if c < width]
    else:
        cols = []
        for c in range(width):
            if _col_blocked(zone, c):
                continue
            bh = headers[c]
            if bh:
                if any(c in s.colmap for s in srcs):
                    cols.append(c)
            elif fill_untitled and any(c in s.colmap and _src_col_has_content(s, s.colmap[c]) for s in srcs):
                cols.append(c)
                untitled.append(c)
    cols = sorted(set(cols))
    untitled = [c for c in untitled if c in cols]
    names = [_fill_name(base, c, h) for c in cols]
    return cols, names, untitled


# ---------------------------------------------------------------- 表头探测
def _row_text_score(sv, r):
    """一行“像不像表头”：非空、短、非纯数字的格子越多越像。"""
    if r < 0 or r >= len(sv.rows):
        return -1
    cells = [norm(x) for x in sv.rows[r]]
    filled = [x for x in cells if x]
    if not filled:
        return -1
    words = sum(1 for x in filled if not xlsxrw._looks_number(x))
    return words * 2 + len(filled)


def guess_header_row(sv, key_names=None, limit=12):
    """猜表头在第几行（0 起）。key_names 命中会加分。"""
    best, best_score = None, -1
    keys = [norm(k) for k in (key_names or []) if str(k).strip()]
    for r in range(min(limit, len(sv.rows))):
        score = _row_text_score(sv, r) - r
        if keys:
            hit = sum(1 for x in sv.rows[r] for k in keys if k and norm(x) == k)
            score += hit * 6
        if score > best_score:
            best, best_score = r, score
    return best


# ---------------------------------------------------------------- 主流程

def _fingerprint(path):
    h=hashlib.sha256()
    with open(path,'rb') as f:
        for block in iter(lambda:f.read(1024*1024),b''):h.update(block)
    return h.digest()


def _bad_cell(sheet,r,c):
    if (r,c) in sheet.errors:return True
    if (r,c) in sheet.formulas and not norm(sheet.get(r,c)):return True
    if sheet.is_num(r,c):
        try:return abs(float(sheet.get(r,c)))>=10**15
        except (ValueError,TypeError):pass
    return False


def _invalid_key(sv,r,cols,kv,names):
    if not all(kv) or any(k in ('合计','总计','小计','汇总','本页合计','累计','/','-','无') for k in kv):return True
    if [head_loose(v) for v in kv]==[head_loose(v) for v in names]:return True
    return any(_bad_cell(sv,*sv.merged_anchor(r,c)) for c in cols)


def _mismatch(plan,s,row,source_row):
    # Only stable identity fields are cross-checks. Ordinary edits remain editable.
    for bc,sc,name in s.checks:
        a=norm(plan.base.get_merged(row,bc))
        b=norm(s.base.get_merged(source_row,sc))
        if not a or not b or a==b:continue
        if _bad_cell(s.base,source_row,sc):return name
        from excel_join import canon,clean,period,strong
        if period(name) or strong(name):
            if canon(('s',a),name)!=canon(('s',b),name):return name
        elif clean(a)!=clean(b):return name
    return ''


def _fill_from_source(plan, s, s_fname, s_row, r, kv, zone,
                      only_changed, analysis, sheet_name, hb):
    """把某一份来源表的第 s_row 行，写进原始表格这一行的可填列。"""
    for c in plan.fill_cols:
        if zone.protected(r, c):
            continue
        sc = s.colmap.get(c)          # 这一列在这份来源表的第几列
        if sc is None:
            continue                  # 这份来源没有这一列
        if _bad_cell(s.base,s_row,sc):
            plan.warnings.append("%s %s 错误值、无缓存公式或超长数字，跳过该格。" % (s_fname,cell_ref(s_row,sc)))
            continue
        text = s.base.get(s_row, sc)
        if not norm(text):
            continue
        anchor=plan.base.merged_anchor(r,c)
        bottom,right=plan.spans.get(anchor,anchor)
        if (anchor[0]!=r or bottom!=r or
            (anchor[1]!=c and not s.aligned) or
            any(zone.protected(r,k) for k in range(anchor[1],right+1))):
            plan.warnings.append("%s %s 合并区域跨行、位置不确定或含保护格，保留原值。" % (s_fname,cell_ref(s_row,sc)))
            continue
        c=anchor[1]
        if (r,c) in plan.base.formulas:
            analysis.warnings.append("%s %s 是公式，已保护，未覆盖" % (sheet_name,xlsxrw.cell_ref(r,c)))
            continue
        before = plan.base.get(r, c)
        if only_changed and norm(before) == norm(text):
            plan.stats["same"] += 1
            continue
        numeric = s.base.is_num(s_row, sc)
        cur = plan.targets.get((r, c))
        origin = (s_fname, s_row, text, sc, s.sheet)
        if cur is None:
            plan.targets[(r, c)] = {
                "text": text, "numeric": numeric, "who": [origin],
                "before": before,
                "over": bool(norm(before)) and norm(before) != norm(text),
                "changed": norm(before) != norm(text)}
        elif norm(cur["text"]) == norm(text):
            cur["who"].append(origin)
        else:
            cur["conflict"] = True
            cur["who"].append(origin)
            analysis.conflicts.append(Conflict(
                sheet_name, r, " | ".join(kv), c,
                _col_name(plan.base, c, hb), "diff",
                cur["who"][0], origin))


def _append_new_key_rows(plan, srcs, key_cols2, hb, zone, analysis,
                         sheet_name, policy="block"):
    """来源表里有、原始表格里没有的主键：把整行接到表尾，并让 commit 标出来。"""
    if not srcs or not key_cols2:
        return
    width = plan.base.width() if hasattr(plan.base, "width") else 0
    if not width:
        width = max([len(r) for r in plan.base.rows] or [0])
    # 原始表格已有的主键
    base_keys = set()
    for r in range(hb + 1, len(plan.base.rows)):
        kv = tuple(norm(plan.base.get_merged(r, c)) for c in key_cols2)
        if any(v in ('合计','总计','小计','汇总','累计','本页合计') for v in kv):
            plan.warnings.append("主键列含汇总行，为避免破坏统计范围，未追加新记录。")
            return
        if all(kv):
            base_keys.add(kv)

    items, index = [], {}
    for s in srcs:
        s_h = getattr(s, "h", 0) or 0
        for s_row in range(s_h + 1, len(s.base.rows)):
            kv = []
            for c in key_cols2:
                sc = s.colmap.get(c)
                kv.append(norm(s.base.get_merged(s_row, sc))
                          if sc is not None else "")
            kv = tuple(kv)
            if _invalid_key(s.base,s_row,[s.colmap[c] for c in key_cols2],kv,plan.key_names) or kv in base_keys:
                continue
            cells = {}
            for c in plan.fill_cols:
                sc = s.colmap.get(c)
                if sc is None:
                    continue
                text = s.base.get(s_row, sc)
                if _bad_cell(s.base,s_row,sc):continue
                if norm(text):
                    cells[c] = (text, s.base.is_num(s_row, sc))
            origin = (s.display, s_row, "新增主键",s.colmap[key_cols2[0]],s.sheet)
            evidence={c:(s.display,s_row,text,s.colmap[c],s.sheet) for c,(text,_) in cells.items()}
            item = index.get(kv)
            if item is None:
                item = {"kv": kv, "cells": cells, "who": [origin],
                        "srcs": [s.display], "row": None, "evidence": {c:[v] for c,v in evidence.items()},
                        "key_origins":{c:(s.display,s_row,v,s.colmap[c],s.sheet) for c,v in zip(key_cols2,kv)},
                        "clash":set()}
                index[kv] = item
                items.append(item)
                continue
            for c, (t, _n) in cells.items():
                old = item["cells"].get(c)
                item["evidence"].setdefault(c,[]).append(evidence[c])
                if old is None:item["cells"][c]=(t,_n)
                if old is not None and norm(old[0]) != norm(t):
                    item["clash"].add(c)
                    analysis.conflicts.append(
                        Conflict(sheet_name, s_row, " | ".join(kv), c,
                                 _fill_name(plan.base, c, hb), "diff",
                                 item["evidence"][c][0], evidence[c]))
            item["who"].append(origin)
            if s.display not in item["srcs"]:
                item["srcs"].append(s.display)

    if not items:
        return
    for it in items:
        r = len(plan.base.rows)
        if r>=1048576 or any(ProtectZone(zone.rows,zone.cols,zone.rects).protected(r,c) for c in key_cols2):
            plan.warnings.append("新增记录超过行数限制或主键受保护，跳过。")
            continue
        plan.base.rows.append([""] * width)
        plan.base.rows[r] = [""] * width
        it["row"] = r
        # 主键列要写，否则这行没法用
        for c, v in zip(key_cols2, it["kv"]):
            if c < width:
                plan.base.rows[r][c] = v
                plan.targets[(r, c)] = {
                    "text": v, "numeric": False, "who": [it["key_origins"][c]],
                    "before": "", "over": False, "changed": True,
                    "new_row": True}
        for c, (text, num) in it["cells"].items():
            if c >= width:
                continue
            if zone.protected(r, c) and c not in key_cols2:
                continue
            plan.base.rows[r][c] = text
            plan.targets[(r, c)] = {
                "text": text, "numeric": num, "who": it["evidence"][c], "conflict":c in it["clash"],
                "before": "", "over": False, "changed": True,
                "new_row": True}
        plan.new_rows.append(it)



def analyze(base_path, src_paths, base_sheet=None, source_sheet="*",
            key_cols=None, protect_rows=None, protect_cols=None,
            protect_rects=None, fill_cols=None, mode="single",
            header_row=1, progress=None, sheets=None, fill_untitled=True,
            sheet_opts=None, conflict_policy="block",
            only_changed=True, append_cols=True, auto_header=True,
            pick_cols=None, mark_font=False, mark_fill_rgb=None,
            append_new_keys=False):
    """不落盘地算一遍合并计划。返回 Analysis（含冲突与警告）。

    sheet_opts: {工作表名: {header_row, key_cols, protect_rows,
                           protect_cols, protect_rects}}
                每张工作表可以有自己的主键与保护区；没给的键沿用上面的全局参数。
    conflict_policy: "block" 有冲突就停下让人处理；"allow" 冲突照样出结果，
                     按第一份来源取值，报告里标红。
    only_changed: 只写和主表现有内容不一样的格子（默认开着）。
                  关掉就是“照单全收”，来源有什么写什么。
    mark_font: 把修正过的格子标成红字（默认关）。
    mark_fill_rgb: 把修正过的格子刷成这个 ARGB 底纹色（默认 None 不刷）。
                   两个可以同时开，也可以都不要。
    append_new_keys: 来源表里有、主表里没有的主键，把整行追加到表尾并标注。
    append_cols: 来源表里多出来、原始表没有的列（按表头名认），追加到原始表右边。
                 原始表只有三列、别人交回来的表有六列时，靠这个把多出的三列带进来。
    pick_cols: 只取来源表的这几列，追加到原始表最右边（其余列一概不动）。
               给了这个就不再按常规“同名对同名”去填，适合“我只要备注和金额，
               其余别动我的表”这种用法。
    """
    ctx = _Ctx()
    say = progress or (lambda s: None)
    mark_font = bool(mark_font) and bool(only_changed)
    mark_fill_rgb = (mark_fill_rgb or None) if only_changed else None
    try:
        fingerprints={os.path.abspath(base_path):_fingerprint(base_path)}
        base_book = ctx.book(base_path)
        if getattr(base_book, "foreign", False):
            raise XlsxError(
                "「%s」是网页/XML 型表格，只能当来源用，不能当原始表格"
                "（结果要保留原来的格式，必须是最普通的 .xlsx）。\n\n"
                "请用 WPS 或 Excel 打开它，另存为「Excel 工作簿(*.xlsx)」，"
                "再把它选成原始表格。" % os.path.basename(base_path))
        src_books = []
        notices=[]
        from excel_join import identity,field,period
        for p in src_paths:
            path=os.path.abspath(p)
            if path in fingerprints or os.path.basename(path).startswith(('~$','.~')):continue
            try:
                stamp=_fingerprint(path)
                src_books.append(ctx.book(p))
                fingerprints[path]=stamp
            except Exception as exc:
                notices.append("%s 无法读取，跳过此文件。%s"%(p,exc))
        if not src_books:
            raise XlsxError("没有可用的来源表格。"+"\n".join(notices[:4]))

        names = _detect_sheet_mode(base_book, base_sheet, source_sheet, mode, sheets)
        multi = len(names) > 1          # 一次合并多张表时，不能乱拿"唯一的那张"来源表
        analysis = Analysis(base_path)
        analysis.base_xlsx = base_book.path
        analysis.fingerprints=fingerprints
        analysis.warnings.extend(notices)
        duplicates=Counter(book.display_name for book in src_books)
        import xlcompat
        for input_book in [base_book]+src_books:
            if xlcompat.et_info(input_book.path):
                analysis.warnings.append(input_book.display_name+'  '+input_book.convert_note)
        analysis.mark_font = mark_font
        analysis.mark_fill_rgb = mark_fill_rgb
        analysis.policy = "allow" if conflict_policy == "allow" else "block"
        analysis.mode = ("all" if len(names) == len(base_book.sheet_names())
                         else ("picked" if sheets else mode))

        for sheet_name in names:
            say("读取「%s」…" % sheet_name)
            plan = SheetPlan(sheet_name)
            try:
                plan.base = base_book.read_sheet(sheet_name)
            except XlsxError as e:
                analysis.warnings.append(str(e))
                continue
            if plan.base.restricted:
                analysis.warnings.append("「%s」隐藏或受保护，跳过。"%sheet_name)
                continue
            plan.spans={(r,c):(rr,cc) for r,c,rr,cc in plan.base.merges}
            if len(plan.base.rows) < 2 or not plan.base.width():
                analysis.warnings.append(
                    "「%s」是空表，已跳过。" % sheet_name)
                continue

            opt = _sheet_opt_for(sheet_opts, sheet_name)
            hb = _header_index(plan.base, opt.get("header_row", header_row))
            if auto_header and opt.get("header_row") is None:
                # 只在“设定的表头行基本是空的 / 只有一句说明”时才往下找，
                # 否则容易把数据行当成表头（表头有列留空的表最容易被误判）。
                cur_filled = len([x for x in plan.base.rows[hb] if norm(x)]) \
                    if hb < len(plan.base.rows) else 0
                if cur_filled < 2:
                    guess = guess_header_row(plan.base, limit=6)
                    if (guess is not None and guess != hb and
                            len([x for x in plan.base.rows[guess] if norm(x)]) >= 2):
                        words = [norm(x) for x in plan.base.rows[guess] if norm(x)]
                        plan.header_hint = (guess + 1, words[:8])
                        analysis.warnings.append(
                            u"「%s」表头自动认成了第 %d 行（原来是第 %d 行）："
                            u"那一行是「%s」。如果不对，把「表头在第几行」改回 %d。"
                            % (sheet_name, guess + 1, hb + 1,
                               u" / ".join(words[:6]), hb + 1))
                        hb = guess
            plan.header_row = hb
            key_cols2, key_names = _resolve_keys(
                plan.base, opt.get("key_cols", key_cols), hb)
            plan.key_cols = key_cols2
            plan.key_names = key_names

            prot = set(opt.get("protect_rows",
                               protect_rows if protect_rows is not None else ()))
            prot |= set(range(0, hb + 1))       # 表头及其以上的说明行永远不写
            zone = ProtectZone(
                rows=prot,
                cols=set(opt.get("protect_cols", protect_cols) or ()),
                rects=opt.get("protect_rects", protect_rects) or (),
                key_cols=key_cols2)
            plan.zone = zone

            srcs = []
            for book in src_books:
                try:
                    sn = _source_sheet_name(book, source_sheet, sheet_name,
                                            allow_any_single=not multi)
                    sv_ = book.read_sheet(sn)
                    if sv_.restricted:raise XlsxError("隐藏或保护页")
                except Exception as e:
                    analysis.warnings.append("%s → %s，跳过此页。%s"%(book.display_name,sheet_name,e))
                    continue
                srcs.append(SimpleNamespace(book=book, path=book.path,
                                            sheet=sn, display=(os.path.abspath(book.orig_path or book.path) if duplicates[book.display_name]>1 else book.display_name),
                                            base=sv_,
                                            h=_detect_source_header(sv_, hb, key_names)))
            plan.stats["sources"] = len(srcs)
            if not srcs:
                analysis.warnings.append("「%s」没有任何可用的来源工作表。" % sheet_name)
                continue

            # 每份来源表按表头名跟原始表对齐：列顺序被人调换过也能对上，
            # 也不会把 A 列的内容填到 B 列去。
            shifted = []
            for s in srcs:
                try:s.colmap = _source_colmap(plan.base, s.base, hb, s.h)
                except XlsxError as exc:
                    analysis.warnings.append("%s「%s」跳过。%s"%(s.display,s.sheet,exc))
                    s.colmap={}
                    continue
                unmapped=[xlsxrw.index_to_col(c) for c in range(s.base.width())
                          if not head_norm(s.base.get_merged(s.h,c)) and c not in s.colmap.values()
                          and any(c<len(row) and norm(row[c]) for row in s.base.rows[s.h+1:])]
                if unmapped:plan.warnings.append(s.display+' 无标题列位置无法确认，跳过 '+','.join(unmapped))
                if any(bc != sc for bc, sc in s.colmap.items()
                       if norm(plan.base.get(hb, bc))):
                    shifted.append(s.display)
            if shifted:
                plan.warnings.append(
                    "这些来源表的列顺序和原始表格不一样，已按表头名重新对齐：%s"
                    % "、".join(shifted))

            # 主键列在来源表里找不到，这份表就没法认行，直接跳过
            usable = []
            for s in srcs:
                lost = [key_names[i] for i, c in enumerate(key_cols2)
                        if c not in s.colmap]
                if lost:
                    plan.warnings.append(
                        "%s「%s」里找不到主键列「%s」，这份表已跳过。"
                        % (s.display, s.sheet, "、".join(lost)))
                    continue
                named={c:field(plan.base.get(hb,c)) for c in range(plan.base.width()) if norm(plan.base.get(hb,c))}
                src_named={c:field(s.base.get(s.h,c)) for c in range(s.base.width()) if norm(s.base.get(s.h,c))}
                s.aligned=named==src_named
                if (not pick_cols and not fill_cols and len(named)>len(key_cols2)
                    and len(src_named)>len(key_cols2) and not ((set(named)&set(s.colmap))-set(key_cols2))):
                    analysis.warnings.append("%s「%s」只有主键相同，疑似错表。补充字段请用手动指定取列。"%(s.display,s.sheet))
                    continue
                s.checks=[(c,s.colmap[c],n) for c,n in named.items() if c in s.colmap and c not in key_cols2 and (identity(n) or period(n))]
                usable.append(s)
            srcs = usable
            plan.stats["sources"] = len(srcs)
            if not srcs:
                analysis.warnings.extend(plan.warnings)
                analysis.warnings.append(
                    "「%s」没有能和原始表格对齐的来源表。" % sheet_name)
                continue

            if pick_cols:
                # “只要这几列”：不再按同名对同名去填，只把点名的列追加到最右边。
                plan.fill_cols, plan.fill_names, plan.untitled_cols = [], [], []
                _append_picked_columns(plan, srcs, hb, pick_cols)
            else:
                plan.fill_cols, plan.fill_names, plan.untitled_cols = _fill_columns(
                    plan.base, srcs, key_cols2, zone, fill_cols, h=hb,
                    fill_untitled=opt.get("fill_untitled", fill_untitled))
                if append_cols:
                    _append_missing_columns(plan, srcs, hb)
                if not plan.fill_cols:
                    # 列其实对得上，只是全被保护区挡住了：这不是错，照常出 0 格结果
                    probed, _, _ = _fill_columns(
                        plan.base, srcs, key_cols2, ProtectZone(), fill_cols, h=hb,
                        fill_untitled=opt.get("fill_untitled", fill_untitled))
                    if not probed:
                        analysis.warnings.append(
                            "「%s」的列和来源表对不上（表头名字不一致），这张表没有可填的列。"
                            "请确认来源表用的是同一套模板。" % sheet_name)
                        continue
                    plan.warnings.append(
                        "这张表的可填列全部落在保护区里，所以 0 格会被写入。")

            # 建立 主键 -> 来源行 的索引（每份来源各记一份）。同一个主键可能对应多行：
            #  · 合并单元格（一个主键跨好几行）——这是一个“块”，按行序一一对应；
            #  · 同一份表里重复——内容一样就当一行，不一样才算冲突。
            key_index = {}
            for si, s in enumerate(srcs):
                fname = s.display
                seen_here = {}
                for r in range(s.h + 1, len(s.base.rows)):
                    kv = [norm(s.base.get_merged(r, s.colmap[c]))
                          for c in key_cols2]
                    if not any(kv):
                        continue
                    if _invalid_key(s.base,r,[s.colmap[c] for c in key_cols2],kv,key_names):
                        plan.warnings.append(
                            "%s「%s」第 %d 行主键不完整、数字过长或为标题及汇总行，已跳过。"
                            % (fname, s.sheet, r + 1))
                        continue
                    k = tuple(kv)
                    merged_row = any(
                        s.base.in_merge(r, s.colmap[c]) for c in key_cols2)
                    if k in seen_here and not merged_row:
                        prev = seen_here[k]
                        if _same_payload(s, prev, r, plan.fill_cols):
                            plan.warnings.append(
                                "%s「%s」第 %d、%d 行主键相同、要填的内容也一样，"
                                "按一行处理。" % (fname, s.sheet, prev + 1, r + 1))
                        else:
                            analysis.conflicts.append(Conflict(
                                sheet_name, r, " | ".join(kv), key_cols2[0],
                                "（主键）", "diff",
                                (fname, prev, "同一份表里主键重复"),
                                (fname, r, "同一份表里主键重复")))
                        continue
                    if k not in seen_here:
                        seen_here[k] = r
                    key_index.setdefault((si, k), []).append(r)

            # 逐行填充：同一个主键的第 i 行原始表 -> 每份来源表的第 i 行
            base_groups={}
            for br in range(hb+1,len(plan.base.rows)):
                k=tuple(norm(plan.base.get_merged(br,c)) for c in key_cols2)
                if all(k):base_groups.setdefault(k,[]).append(br)
            ptr = {}
            base_seen = {}
            base_seen_rows = {}
            hit_rows = set()
            prev_kv = None
            n_rows = len(plan.base.rows)
            plan.stats["rows"] = max(0, n_rows - 1 - hb)
            for r in range(hb + 1, n_rows):
                kv = [norm(plan.base.get_merged(r, c)) for c in key_cols2]
                if not any(kv):
                    plan.stats["skipped"] += 1
                    continue
                if _invalid_key(plan.base,r,key_cols2,kv,key_names):
                    plan.stats["skipped"] += 1
                    plan.warnings.append(
                        "原始表格第 %d 行主键不完整，已跳过。" % (r + 1))
                    continue
                k = tuple(kv)
                # “同一条记录跨好几行”：主键与上一行相同、而且主键首列是从
                # **上面某行合并下来**的。这种是同一行内容的延续，不算重复。
                # 反过来：主键格没合并（或每行年份不同）却与前面某行一样，
                # 普通重复键不能把同一份反馈复制到多行。
                merged_row = (prev_kv is not None and kv == prev_kv and
                              plan.base.merged_anchor(r, key_cols2[0])[0] < r)
                prev_kv = kv
                if base_seen.get(k, 0) and not merged_row:
                    # 重复行在结果中标记，便于检查。
                    plan.dup_rows.setdefault(k, [b for b in base_seen_rows[k]])
                    plan.dup_rows[k].append(r)
                base_seen[k] = base_seen.get(k, 0) + 1
                base_seen_rows.setdefault(k, []).append(r)
                hits_any = False
                for si, s in enumerate(srcs):
                    rows_hit = key_index.get((si, k))
                    if not rows_hit:
                        continue
                    group=base_groups[k]
                    if len(group)>1 or len(rows_hit)>1:
                        if (len(group)!=len(rows_hit) or
                            plan.base.merged_anchor(r,key_cols2[0])[0]!=group[0] or
                            (len(group)>1 and plan.base.merged_anchor(group[-1],key_cols2[0])[0]!=group[0]) or
                            s.base.merged_anchor(rows_hit[-1],s.colmap[key_cols2[0]])[0]!=rows_hit[0]):
                            plan.warnings.append("%s 重复主键无法一一对应，保留原表第 %d 行。建议增加主键列。"%(s.display,r+1))
                            continue
                    i=ptr.get((si,k),0)
                    ptr[si,k]=i+1
                    different=_mismatch(plan,s,r,rows_hit[i])
                    if different:
                        plan.warnings.append("%s 第 %d 行与原表第 %d 行的「%s」不一致，疑似错行，已跳过。"%(s.display,rows_hit[i]+1,r+1,different))
                        continue
                    hits_any = True
                    _fill_from_source(
                        plan, s, s.display, rows_hit[i], r, kv, zone,
                        only_changed, analysis, sheet_name, hb)
                if hits_any:
                    hit_rows.add(r)
                else:
                    plan.stats["skipped"] += 1
                    plan.warnings.append(
                        "原始表格第 %d 行（主键 %s）在来源表里没有对应行，已跳过。"
                        % (r + 1, " | ".join(kv)))

            # 来源表里有、主表里没有的主键：把整行接到表尾
            if append_new_keys:
                _append_new_key_rows(plan, srcs, key_cols2, hb, zone,
                                     analysis, sheet_name, policy=conflict_policy)

            if not append_new_keys:
                unmatched=[(srcs[si].display,rows[0]+1) for (si,k),rows in key_index.items() if k not in base_groups]
                if unmatched:
                    plan.warnings.append("来源中有 %d 个未匹配主键，未追加到原表。例如 %s。"%
                        (len(unmatched),"、".join("%s 第 %d 行"%p for p in unmatched[:8])))
            if plan.added_cols:
                written={c for r,c in plan.targets}
                plan.added_cols=[p for p in plan.added_cols if p[0] in written]
            # 统计
            if plan.untitled_cols:      # 无表头的列：一格都没填到的就不必列出来了
                used = set(c for (_r, c) in plan.targets)
                keep = [c for c in plan.fill_cols
                        if c not in plan.untitled_cols or c in used]
                if len(keep) != len(plan.fill_cols):
                    plan.fill_cols = keep
                    plan.fill_names = [_fill_name(plan.base, c, hb) for c in keep]
                    plan.untitled_cols = [c for c in plan.untitled_cols if c in keep]
            for (r, c) in plan.targets:
                if norm(plan.base.get(r, c)) and \
                        norm(plan.base.get(r, c)) != norm(plan.targets[(r, c)]["text"]):
                    plan.warnings.append(
                        "原始表格 %s 原来有内容「%s」，被覆盖为「%s」。"
                        % (cell_ref(r, c), plan.base.get(r, c),
                           plan.targets[(r, c)]["text"]))
            for dup_key in sorted(plan.dup_rows):
                rows = plan.dup_rows[dup_key]
                plan.warnings.append(
                    "原始表格第 %s 行主键相同（%s），未唯一定位时保留原值，"
                    "结果里这几行的主键已用浅黄底标出。"
                    % ("、".join(str(x + 1) for x in rows),
                       " | ".join(dup_key)))
            plan.stats["dup_keys"] = len(plan.dup_rows)
            if plan.new_rows:
                plan.warnings.append(
                    "来源表里有 %d 个主键在原始表格里找不到，已把这几行接到表尾"
                    "（结果里已标出）：%s"
                    % (len(plan.new_rows),
                       "、".join(" | ".join(it["kv"]) for it in plan.new_rows[:5])))
            plan.stats["filled"] = len(plan.targets)
            plan.stats["overwritten"] = sum(
                1 for v in plan.targets.values() if v.get("over"))
            plan.stats["changed"] = sum(
                1 for v in plan.targets.values() if v.get("changed"))
            plan.stats["conflicts"] = sum(
                1 for cf in analysis.conflicts if cf.sheet == sheet_name)
            empties = 0
            for r in hit_rows:
                for c in plan.fill_cols:
                    if zone.protected(r, c):
                        continue
                    if (r, c) not in plan.targets:
                        empties += 1
            plan.stats["empty"] = empties
            analysis.sheets.append(plan)
            analysis.warnings.extend("%s：%s" % (sheet_name, w) for w in plan.warnings)
            say("「%s」试算完成：将填 %d 格。" % (sheet_name, plan.stats["filled"]))
        return analysis
    finally:
        ctx.close()


def _col_name(base, c, h=0):
    return _fill_name(base, c, h)


def _local_fallback_dir():
    """系统不允许往原目录写时的备选落点：本机应用数据目录（不受“受保护文件夹”限制）。"""
    if os.name == "nt":
        base = os.environ.get("LOCALAPPDATA") or os.path.expanduser("~")
        return os.path.join(base, "excel-merge", u"合并结果")
    return os.path.join(os.path.expanduser("~"), ".local", "share",
                        "excel-merge", u"合并结果")


def _program_dir():
    """程序自己所在的目录（冻结版是 exe 目录，脚本版是 .py 目录）。"""
    if getattr(sys, "frozen", False):
        return os.path.dirname(os.path.abspath(sys.executable))
    try:
        return os.path.dirname(os.path.abspath(__file__))
    except NameError:
        return os.getcwd()


def save_candidates(out, base_path=None):
    """写结果的候选目录（按优先级）。有些单位的安全策略只放行“程序自己那一棵目录”，
    所以把程序目录也列进来，兜底总有一个能写。"""
    cands, seen = [], set()

    def add(d):
        if not d:
            return
        d = os.path.abspath(d)
        if d.lower() in seen:
            return
        seen.add(d.lower())
        cands.append(d)

    add(os.path.dirname(out) if os.path.dirname(out) else ".")
    if base_path:
        add(os.path.dirname(os.path.abspath(base_path)))
    add(_local_fallback_dir())
    add(os.path.join(_program_dir(), u"合并结果"))
    add(tempfile.gettempdir())
    return cands


def _unique_name(folder, name):
    alt = os.path.join(folder, name)
    n = 2
    root_, ext_ = os.path.splitext(name)
    while os.path.exists(alt):
        alt = os.path.join(folder, u"%s_%d%s" % (root_, n, ext_))
        n += 1
    return alt


def _write_with_fallback(analysis, out, patches, fills, say):
    """逐个候选目录试着写，成功即返回并记 warning；全失败才抛 SaveError（附每处原因）。"""
    name = os.path.basename(out)
    tries = []
    for i, folder in enumerate(save_candidates(out, analysis.base_xlsx)):
        target = os.path.join(folder, name) if i else out
        if i and os.path.exists(target):
            target = _unique_name(folder, name)
        try:
            if not os.path.isdir(folder):
                os.makedirs(folder)
        except OSError as e:
            tries.append((folder, e))
            continue
        if i:
            say(u"「%s」写不进去，改存到「%s」…" % (os.path.dirname(out), folder))
        try:
            xlsxrw.write_patched(analysis.base_xlsx, target, patches, fills=fills)
        except (PermissionError, OSError) as e:
            tries.append((folder, e))
            _remove_half(target)
            continue
        if target != out:
            analysis.warnings.insert(
                0, u"「%s」写不进去（%s），结果已改存到「%s」。"
                   % (os.path.dirname(out), _short(tries[-1][1] if tries else ""),
                      target))
        return target
    lines = [u"结果写不进去，下面这些位置都被拒绝了："]
    for folder, e in tries:
        lines.append(u"  · %s\n    %s" % (folder, _short(e)))
    lines.append(u"可以试试：① 把程序解压到“和表格同一个文件夹”里再用；"
                 u"② 把结果输出到 U 盘或 D 盘自己新建的文件夹；"
                 u"③ 把这个程序加进安全软件/EDR 的白名单。")
    raise SaveError(u"\n".join(lines))


def _remove_half(path):
    try:
        if path and os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


def _short(e):
    s = str(e)
    return s[:120] + (u"…" if len(s) > 120 else "")


def commit(analysis, out_dir=None, progress=None, report=True, suffix="_合并结果",
           overwrite=False):
    """把计划落盘：复制原始表格 → 只替换允许写入的格子 → 追加「合并报告」表。"""
    say = progress or (lambda s: None)
    if not analysis.ok:
        raise XlsxError("存在冲突，未生成任何文件。")
    for path,stamp in getattr(analysis,'fingerprints',{}).items():
        if not os.path.isfile(path) or _fingerprint(path)!=stamp:
            raise XlsxError("文件发生变化，请重新分析 "+path)
    base_path = analysis.base_path
    d = out_dir or os.path.dirname(os.path.abspath(base_path))
    if os.path.exists(d) and not os.path.isdir(d):
        raise XlsxError("保存位置「%s」是个文件，不是文件夹，请换一个目录。" % d)
    if not os.path.isdir(d):
        try:
            os.makedirs(d)
        except OSError as e:
            raise XlsxError("建不了保存目录「%s」：%s" % (d, e))
    stem, ext = os.path.splitext(os.path.basename(base_path))
    import datetime
    stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    out = os.path.join(d, "%s%s_%s.xlsx" % (stem, suffix, stamp))
    n = 2
    while os.path.exists(out) and not overwrite:
        out = os.path.join(d, "%s%s_%s_%d.xlsx" % (stem, suffix, stamp, n))
        n += 1

    patches = {}
    fills = {}
    # 修正过的格子怎么标：红字和底纹可以同时开，也可以都不开
    mark_red_on = bool(getattr(analysis, "mark_font", False))
    mark_fill_on = getattr(analysis, "mark_fill_rgb", None)

    def _fix_mark(v):
        hit = bool(v.get("changed")) or bool(v.get("new_row"))
        return (mark_red_on if hit else False,
                mark_fill_on if hit else None)

    for plan in analysis.sheets:
        upd = {}
        for (r, c), v in plan.targets.items():
            mr, mf = _fix_mark(v)
            upd[(r, c)] = (v["text"], v["numeric"], mr, mf)
        used_cols={c for r,c in plan.targets}
        for (c, nm) in plan.added_cols:
            if c not in used_cols or _blocked_header(plan,c):continue
            key = (plan.header_row, c)
            if key not in upd:      # 追加列的表头要写进去，否则新列没有名字
                upd[key] = (nm, False, False, None)
        patches[plan.name] = upd
        # 重复主键：把主键那几格刷成浅黄底，不改内容
        painted = {}
        for k, dup in plan.dup_rows.items():
            for r in dup:
                for c in plan.key_cols:
                    if (r, c) not in upd:
                        painted[(r, c)] = True
        if painted:
            fills[plan.name] = painted
    say("写入结果文件…")
    out = _write_with_fallback(analysis, out, patches, fills, say)

    if report:
        # 报告列：把"覆盖"单独标出来，并同时给出覆盖前 / 覆盖后的内容
        rows = [["工作表", "行号", "主键", "列", "状态", "覆盖前", "覆盖后",
                 "来源文件", "来源工作表", "来源单元格", "备注"]]
        highlight = []              # 需要标红的行（覆盖 / 放行的冲突）
        n_over = 0
        n_conflict = 0
        for plan in analysis.sheets:
            for (r, c) in sorted(plan.targets):
                v = plan.targets[(r, c)]
                first = v["who"][0]
                k = " | ".join(norm(plan.base.get_merged(r, x))
                               for x in plan.key_cols)
                over = bool(v.get("over"))
                conflicted = bool(v.get("conflict"))
                if conflicted:
                    status = "冲突（已放行）"
                    n_conflict += 1
                elif over:
                    status = "覆盖"
                elif v.get("new_row"):
                    status = "追加新行"
                else:
                    status = "填写"
                if over:
                    n_over += 1
                if over or conflicted:
                    highlight.append(len(rows))
                src_cell = cell_ref(first[1], first[3] if len(first) > 3 else c)
                rows.append([plan.name, str(r + 1), k,
                             _col_name(plan.base, c, plan.header_row),
                             status,
                             (v.get("before") or "") if over else "",
                             v["text"], first[0], first[4] if len(first)>4 else plan.name, src_cell,
                             "采用首个有效值，其他候选见冲突明细" if conflicted else
                             "另 %d 份也相同" % (len(v["who"]) - 1)
                             if len(v["who"]) > 1 else ""])
        for cf in analysis.conflicts:
            for label,entry in (("首个候选",cf.a),("冲突候选",cf.b)):
                if not entry:continue
                highlight.append(len(rows))
                rows.append([cf.sheet, str(cf.row+1), cf.key, cf.col_name, label,"","",entry[0],
                             entry[4] if len(entry)>4 else cf.sheet,
                             cell_ref(entry[1],entry[3]) if len(entry)>3 else "第 %d 行"%(entry[1]+1),
                             "候选内容 "+str(entry[2])])
        for warning in analysis.warnings:
            rows.append(["","","","","核对提示","","","","","",str(warning)[:32000]])
        n_dups = 0
        for plan in analysis.sheets:
            for dup_key in sorted(plan.dup_rows):
                dup = plan.dup_rows[dup_key]
                n_dups += 1
                rows.append([plan.name,
                             "、".join(str(x + 1) for x in dup),
                             " | ".join(dup_key), "（主键）", "重复主键",
                             "", "", "", "", "",
                             "这几行主键相同，结果表里已用浅黄底标出"])
        n_new = 0
        for plan in analysis.sheets:
            for it in plan.new_rows:
                n_new += 1
                rows.append([plan.name, str(it["row"] + 1),
                             " | ".join(it["kv"]), "（主键）", "追加新行",
                             "", "、".join(
                                 _fill_name(plan.base, c, plan.header_row)
                                 for c in sorted(it["cells"] or {})),
                             it["who"][0][0], "", "",
                             "原始表格里没有这个主键，整行已接到表尾"])
        rows.append([])
        total = analysis.total_filled()
        rows.append(["", "", "", "", "", "", "", "", "", "",
                     "合计：填写 %d 格，其中覆盖原有内容 %d 格、冲突放行 %d 格"
                     "（标红的行）；重复主键 %d 组（标黄的格子）；"
                     "追加新主键 %d 行。"
                     % (total, n_over, n_conflict, n_dups, n_new)])
        rows.append(["", "", "", "", "", "", "", "", "", "",
                     "本表由「Excel 合并工具」生成 · 制作：%s" % CREDIT])
        say("写入合并报告…")
        try:
            xlsxrw.append_sheet(out, "合并报告", rows, highlight=highlight,
                                header_bold=True,
                                widths=[14, 7, 26, 18, 7, 26, 26, 16, 12, 12, 22])
        except Exception as e:            # 报告失败不该毁掉结果文件
            say("报告写入失败（结果文件已生成）：%s" % e)
    return out
