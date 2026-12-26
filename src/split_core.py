"""按某一列的内容，把一张工作表拆成一批小文件（下发用）。

设计要点：
  · 只读原文件，结果写到单独目录，绝不改原件。
  · 拆分母列的合并单元格会先“填满”再分组，否则会多出一堆空值文件。
  · 表头上方的说明行（比如“填表说明”“截至日期”）默认跟着一起发下去。
  · 公式默认转成值：拆完行号变了，跨行引用必然算错。
  · 另出一张「下发清单.xlsx」：文件名 / 拆分值 / 行数，方便对账。
"""
import datetime
import os
import re
import unicodedata

import xlsxrw

EMPTY_KEY = "（空值）"
DEFAULT_FMT = "{value}_{stem}"
_ILLEGAL = re.compile(r'[\\/:*?"<>|\r\n\t]+')


def norm_key(text):
    """比较用的归一化：全半角、空格、大小写都不敏感。"""
    s = unicodedata.normalize("NFKC", str(text or ""))
    s = re.sub(r"\s+", " ", s).strip()
    return s.lower()


def safe_filename(text, fallback="值"):
    s = unicodedata.normalize("NFKC", str(text or "")).strip()
    s = _ILLEGAL.sub("_", s)
    s = s.strip(" .")
    s = s[:60] or fallback
    return s


def _col_letters(idx):
    return xlsxrw.index_to_col(idx)


def resolve_key_column(sv, header_row, by_col):
    """把用户给的"列名 / 列字母 / 列号"解析成 0 起列号，同时返回表头列表。"""
    headers = []
    if 0 <= header_row < len(sv.rows):
        headers = [str(x) for x in sv.rows[header_row]]
    while headers and headers[-1] == "":
        headers.pop()

    if isinstance(by_col, int):
        # 人写“第 3 列”就是 C 列（1 起），这里转成 0 起
        return max(0, by_col - 1), headers

    raw = str(by_col or "").strip()
    if not raw:
        raise xlsxrw.XlsxError("请先选一列作为拆分依据。")

    want = norm_key(raw)
    for i, h in enumerate(headers):
        if norm_key(h) == want:
            return i, headers

    # 也允许直接写列字母（A、B、AB）
    if re.match(r"^[A-Za-z]{1,3}$", raw):
        idx = xlsxrw.col_to_index(raw.upper())
        if idx is not None and idx >= 0:
            return idx, headers
    # 允许写 1 起的列号
    if raw.isdigit():
        idx = int(raw) - 1
        if idx >= 0:
            return idx, headers

    raise xlsxrw.XlsxError(
        "这张表里没有表头为「%s」的列。可选的列：%s"
        % (raw, "、".join([h for h in headers if h]) or "（这张表没有表头）"))


def scan(base_path, sheet_name=None, header_row=1):
    """给界面用：列出工作表、表头，以及候选的拆分依据列。"""
    book = xlsxrw.Book(base_path)
    try:
        names = book.sheet_names()
        name = sheet_name or names[0]
        sv = book.read_sheet(name)
        hr = max(0, int(header_row) - 1)
        headers = []
        if hr < len(sv.rows):
            headers = [str(x) for x in sv.rows[hr]]
        while headers and headers[-1] == "":
            headers.pop()
        return {
            "sheets": names,
            "sheet": name,
            "header_row": hr + 1,
            "headers": headers,
            "rows": len(sv.rows),
            "note": book.convert_note,
        }
    finally:
        book.close()


def plan(base_path, sheet_name=None, header_row=1, by_col=None):
    """不写文件，只算"会拆成几个文件、每个多少行"，供预览。"""
    book = xlsxrw.Book(base_path)
    try:
        names = book.sheet_names()
        name = sheet_name or names[0]
        sv = book.read_sheet(name)
        hr = max(0, int(header_row) - 1)
        col, headers = resolve_key_column(sv, hr, by_col)

        groups = {}
        order = []
        empty = 0
        merged_used = 0
        for r in range(hr + 1, len(sv.rows)):
            row = sv.rows[r]
            if not any(str(x).strip() for x in row):
                continue                    # 整行空，跳过
            raw = sv.get_merged(r, col)
            if sv.in_merge(r, col) and not str(row[col] if col < len(row) else "").strip():
                merged_used += 1
            text = str(raw or "").strip()
            key = norm_key(text)
            if not key:
                empty += 1
                key = norm_key(EMPTY_KEY)
                text = EMPTY_KEY
            if key not in groups:
                groups[key] = {"text": text, "rows": []}
                order.append(key)
            groups[key]["rows"].append(r)

        items = [{"value": groups[k]["text"], "count": len(groups[k]["rows"]),
                  "first_row": groups[k]["rows"][0] + 1} for k in order]
        return {
            "sheet": name,
            "sheet_names": names,
            "header_row": hr + 1,
            "headers": headers,
            "key_col": col,
            "key_title": headers[col] if col < len(headers) and headers[col] else
                         ("%s 列" % _col_letters(col)),
            "groups": items,
            "data_rows": sum(g["count"] for g in items),
            "empty_rows": empty,
            "merged_filled": merged_used,
        }
    finally:
        book.close()


def do_split(base_path, sheet_name=None, header_row=1, by_col=None, out_dir=None,
             keep_title=True, drop_formulas=True, name_fmt=DEFAULT_FMT,
             make_manifest=True):
    """真拆。返回统计信息；任何一步失败都抛 xlsxrw.XlsxError。"""
    info = plan(base_path, sheet_name=sheet_name, header_row=header_row, by_col=by_col)
    name = info["sheet"]
    hr = info["header_row"] - 1
    col = info["key_col"]

    book = xlsxrw.Book(base_path)
    try:
        sv = book.read_sheet(name)
        xlsxrw.check_cache(sv,name)
        head_rows = list(range(0, hr + 1)) if keep_title else [hr]
        stem = os.path.splitext(os.path.basename(base_path))[0]
        today = datetime.date.today().strftime("%Y%m%d")
    finally:
        book.close()

    if not out_dir:
        out_dir = os.path.join(os.path.dirname(os.path.abspath(base_path)),
                               "拆分结果_" + today)
    if not os.path.isdir(out_dir):
        os.makedirs(out_dir)

    # 逐组收集数据行
    buckets = {}
    order = []
    for r in range(hr + 1, len(sv.rows)):
        row = sv.rows[r]
        if not any(str(x).strip() for x in row):
            continue
        text = str(sv.get_merged(r, col) or "").strip() or EMPTY_KEY
        key = norm_key(text)
        if key not in buckets:
            buckets[key] = {"text": text, "rows": []}
            order.append(key)
        buckets[key]["rows"].append(r)

    taken = {"下发清单.xlsx"} if make_manifest else set()
    files = []
    dropped_total = 0
    formula_total = 0
    merged_filled_total = 0
    for key in order:
        item = buckets[key]
        # 合并单元格被拆开时，把锚点上的值补到空白格，否则拆出来的表会丢半截信息
        fills = {}
        kept = set(item["rows"])
        for (r1, c1, r2, c2) in sv.merges:
            anchor = sv.get_merged(r1, c1, "")
            num = sv.is_num(r1, c1)
            if not str(anchor).strip():
                continue
            for r in range(r1, r2 + 1):
                if r not in kept:
                    continue          # 锚点那行可能在别的文件里，值照样补过来
                for c in range(c1, c2 + 1):
                    if (r, c) != (r1, c1) and not str(sv.get(r, c, "")).strip():
                        fills[(r, c)] = (anchor, num)
        base_name = safe_filename(item["text"], EMPTY_KEY)
        fname = name_fmt.format(value=base_name, stem=safe_filename(stem, "表"),
                                date=today, sheet=safe_filename(name, "表"))
        fname = safe_filename(fname, base_name)
        if not fname.lower().endswith(".xlsx"):
            fname += ".xlsx"
        candidate = fname
        n = 2
        while candidate.lower() in taken or os.path.exists(os.path.join(out_dir, candidate)):
            candidate = "%s(%d).xlsx" % (fname[:-5], n)
            n += 1
        taken.add(candidate.lower())
        out_path = os.path.join(out_dir, candidate)
        _mapping, dropped, nform = xlsxrw.write_subset(
            base_path, out_path, name, item["rows"], head_rows=head_rows,
            drop_formulas=drop_formulas, fills=fills)
        dropped_total += dropped
        formula_total += nform
        merged_filled_total += len(fills)
        files.append({"file": candidate, "value": item["text"],
                      "rows": len(item["rows"]), "path": out_path})

    manifest = None
    if make_manifest:
        manifest = os.path.join(out_dir, "下发清单.xlsx")
        num=1
        while os.path.exists(manifest) or os.path.basename(manifest).lower() in {f["file"].lower() for f in files}:
            num+=1
            manifest=os.path.join(out_dir,"下发清单(%d).xlsx"%num)
        rows = [["文件名", "拆分依据（%s）" % info["key_title"], "数据行数", "拆分前首行行号"]]
        for f, g in zip(files, [buckets[k] for k in order]):
            rows.append([f["file"], f["value"], str(f["rows"]),
                         str(g["rows"][0] + 1)])
        rows.append(["合计", "%d 个文件" % len(files), str(sum(f["rows"] for f in files)), ""])
        xlsxrw.new_workbook(manifest, "下发清单", rows,
                            widths=[42, 26, 12, 16])

    return {
        "out_dir": out_dir,
        "manifest": manifest,
        "files": files,
        "count": len(files),
        "data_rows": sum(f["rows"] for f in files),
        "empty_rows": info["empty_rows"],
        "merged_filled": merged_filled_total,
        "dropped_merges": dropped_total,
        "formulas_converted": formula_total,
        "key_title": info["key_title"],
        "sheet": name,
        "header_row": info["header_row"],
    }
