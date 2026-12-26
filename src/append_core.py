"""纵向追加：把若干来源表的“数据行”接到主表里。

和合并（按键匹配、逐格填）不同，这里是**按行追加**：
    · 主表通常只有表头（也可以是已有数据、再往下接）；
    · 来源表的每一行都变成主表里的一行；
    · 列按“表头名”对齐：主表有这列、来源表也有这列 → 填进主表那一列；
    · 来源表多出来的列 → 在右侧新增列，并把来源表的表头写上去；
    · 主表里有列没表头（空表头）→ 核对相邻列与间距，结构不变时可补齐列名。

两张表按**工作表名相同**配对：来源表里没有主表这张表（部门把表删了）就跳过，
不会拿别的工作表硬套。

纯标准库，兼容 Python 3.5+。
"""
import datetime
import os

import xlsxrw
import merge_core

_STAMP = "%Y%m%d_%H%M%S"


def _sheet_of(book, wanted, base_sheet, allow_fallback=True):
    """按“同名优先”挑来源工作表；allow_fallback 时只有一张表就用它。"""
    names = book.sheet_names()
    if wanted and wanted != "*":
        real = merge_core._match_sheet(book, wanted)
        if real:
            return real
        raise xlsxrw.XlsxError(
            "没有名为「%s」的工作表（它有：%s）。"
            % (wanted, "、".join(names)))
    real = merge_core._match_sheet(book, base_sheet)
    if real:
        return real
    if allow_fallback and len(names) == 1:
        return names[0]
    raise xlsxrw.XlsxError(
        "没有和主表同名的「%s」，也认不出该用哪张表（它有：%s）。"
        % (base_sheet, "、".join(names)))


def _header_row_of(sv, want_row, base_names):
    """找来源表的表头行：优先用设定的行；对不上就找和主表表头最像的那一行。"""
    limit = min(8, len(sv.rows))
    best, best_hit = None, 0
    for r in range(limit):
        row = sv.rows[r]
        names = [merge_core.head_norm(x) for x in row]
        hit = 0
        for n in names:
            if n and n in base_names:
                hit += 1
        if hit > best_hit:
            best, best_hit = r, hit
    if best is not None and best_hit >= 2:
        return best, best_hit
    r = max(0, min(want_row, max(0, len(sv.rows) - 1)))
    return r, 0


def _collect(sheet, sv, hb, src_paths, source_sheet, warnings, strict):
    """把一张主表要接的行收集好（列对齐、补表头、新增列都在这里定）。"""
    base_row = sv.rows[hb] if hb < len(sv.rows) else []
    base_names = [merge_core.head_norm(x) for x in base_row] + [""]*max(0,sv.width()-len(base_row))

    merge_core.check_headers(base_names)
    base_by_name = {}
    for c, n in enumerate(base_names):
        if n and n not in base_by_name:
            base_by_name[n] = c
    loose_by_name = {}
    for c, n in enumerate(base_names):
        if n:
            k = merge_core.head_loose(n)
            if k and k not in loose_by_name:
                loose_by_name[k] = c
    untitled = [c for c, n in enumerate(base_names) if not n]

    next_col = max(len(base_names), 0)
    extra_headers = {}          # {列号: (表头文字, False)}
    header_fills = {}           # {列号: (表头文字, False)} 补主表空表头
    rows = []
    per_source = []

    for path in src_paths:
        b = None
        try:
            b = xlsxrw.Book(path)
            s_name = _sheet_of(b, source_sheet, sheet, allow_fallback=not strict)
            sv2 = b.read_sheet(s_name)
            s_hb, hit = _header_row_of(
                sv2, hb, set(n for n in base_names if n))
            src_row = sv2.rows[s_hb] if s_hb < len(sv2.rows) else []
            src_names = [merge_core.head_norm(x) for x in src_row]

            merge_core.check_headers(src_names)
            xlsxrw.check_cache(sv2,s_name)
            cmap = {}               # 主表列号 -> 来源列号
            used_src = set()
            for c, n in enumerate(base_names):
                if not n:
                    continue
                if n in src_names:
                    j = src_names.index(n)
                    cmap[c] = j
                    used_src.add(j)
                    continue
                k = merge_core.head_loose(n)
                for j, sn in enumerate(src_names):
                    if j in used_src or not sn:
                        continue
                    if merge_core.head_loose(sn) == k:
                        cmap[c] = j
                        used_src.add(j)
                        break

            from rules26 import blanks
            gaps=blanks({i:merge_core.head_loose(n) for i,n in enumerate(base_names) if n},
                        {i:merge_core.head_loose(n) for i,n in enumerate(src_names) if n},
                        len(base_names),sv2.width(),0)
            for j,c in gaps.items():
                if c in untitled and j not in used_src:
                    cmap[c]=j;used_src.add(j)
            # A previously blank header can be filled only without a shift or insertion.
            if len(base_names)==sv2.width() and all(cmap.get(c)==c for c,n in enumerate(base_names) if n):
                for c in untitled:
                    if c>=len(src_names) or c in used_src or not src_names[c]:continue
                    if c in header_fills and merge_core.head_norm(header_fills[c][0])!=src_names[c]:
                        raise xlsxrw.XlsxError("空表头列对应多个不同字段，请先补全主表表头")
                    cmap[c]=c;used_src.add(c)
                    header_fills[c]=(str(src_row[c]).strip(),False)
            for j in range(sv2.width()):
                if j not in used_src and (j>=len(src_names) or not src_names[j]) and any(j<len(row) and str(row[j]).strip() for row in sv2.rows[s_hb+1:]):
                    warnings.append('%s 无标题列 %s 位置无法确认，已跳过'%(os.path.basename(path),xlsxrw.index_to_col(j)))

            # 来源表多出来的列：右侧新增
            for j, nm in enumerate(src_names):
                if j in used_src or not nm:
                    continue
                raw = str(src_row[j]).strip()
                if not raw:
                    continue
                target = None
                if nm in base_by_name:
                    target = base_by_name[nm]
                elif merge_core.head_loose(nm) in loose_by_name:
                    target = loose_by_name[merge_core.head_loose(nm)]
                if target is not None and target not in cmap:
                    cmap[target] = j
                    used_src.add(j)
                    continue
                if target is not None:
                    continue
                for idx,(label,_) in extra_headers.items():
                    if merge_core.head_norm(label)==nm:
                        cmap[idx]=j
                        used_src.add(j)
                        break
                if j in used_src:
                    continue
                taken = set(v[0] for v in extra_headers.values())
                if (merge_core.head_norm(raw) in base_by_name or
                        merge_core.head_norm(raw) in taken):
                    name = merge_core._dedup_name(raw, taken)
                else:
                    name = raw
                extra_headers[next_col] = (name, False)
                cmap[next_col] = j
                used_src.add(j)
                next_col += 1

            n_before = len(rows)
            for r in range(s_hb + 1, len(sv2.rows)):
                row = sv2.rows[r]
                if not any(str(x).strip() for x in row):
                    continue
                values = {}
                for c, j in cmap.items():
                    text = sv2.get_merged(r, j, "")
                    if text is None or str(text) == "":
                        continue
                    values[c] = (text, sv2.is_num(r, j))
                if values:
                    rows.append(values)
            per_source.append({
                "file": os.path.basename(path),
                "sheet": s_name,
                "header_row": s_hb + 1,
                "header_matched": hit,
                "rows": len(rows) - n_before,
            })
        except xlsxrw.XlsxError as e:
            if "没有名为" in str(e) or "没有和主表同名" in str(e):
                warnings.append("%s：%s" % (os.path.basename(path), e))
            else:
                raise xlsxrw.XlsxError(os.path.basename(path)+"："+str(e))
        except Exception as e:                      # 坏文件不要整体失败
            raise xlsxrw.XlsxError("%s：读不了（%s）" % (os.path.basename(path), e))
        finally:
            if b is not None:
                try:
                    b.close()
                except Exception:
                    pass

    return {
        "rows": rows,
        "extra_headers": extra_headers,
        "header_fills": header_fills,
        "per_source": per_source,
        "header_row": hb,
    }


def _plan_of(book, base_sheet, header_row, start_row, sheets):
    """整理要处理哪些工作表：名字、表头行、从第几行开始（1 起）。"""
    names = book.sheet_names()
    if not names:
        raise xlsxrw.XlsxError("这张表里没有工作表。")
    plan = []
    if sheets:
        for item in sheets:
            nm = str(item.get("name") or "").strip()
            if not nm:
                continue
            real = merge_core._match_sheet(book, nm)
            if not real:
                raise xlsxrw.XlsxError(
                    "主表里没有名为「%s」的工作表（它有：%s）。"
                    % (nm, "、".join(names)))
            plan.append({
                "name": real,
                "header_row": int(item.get("header_row") or header_row or 1),
                "start_row": item.get("start_row", start_row),
                "source_sheet": item.get("source_sheet") or nm,
            })
    else:
        nm = base_sheet or names[0]
        real = merge_core._match_sheet(book, nm) if nm else None
        if not real:
            if base_sheet:
                raise xlsxrw.XlsxError(
                    "主表里没有名为「%s」的工作表（它有：%s）。"
                    % (base_sheet, "、".join(names)))
            real = names[0]
        plan.append({
            "name": real,
            "header_row": int(header_row or 1),
            "start_row": start_row,
            "source_sheet": "*",
        })
    if not plan:
        raise xlsxrw.XlsxError("没有选要追加的工作表。")
    return plan


def do_append(base_path, src_paths, base_sheet=None, source_sheet="*",
              header_row=1, out_dir=None, start_row=None, sheets=None):
    """执行纵向追加，返回统计信息 dict。

    sheets：多张工作表一起追加时给 [{"name","header_row","start_row"}]；
            start_row 为 1 起，None=接在表里最后一行后面。
    """
    warnings = []
    if not src_paths:
        raise xlsxrw.XlsxError("还没有添加要追加进来的表格。")

    book = xlsxrw.Book(base_path)
    try:
        plan = _plan_of(book, base_sheet, header_row, start_row, sheets)
        if not sheets: plan[0]["source_sheet"]=source_sheet
        jobs = []
        for item in plan:
            sv = book.read_sheet(item["name"])
            hb = max(0, min(int(item["header_row"]) - 1,
                            max(0, len(sv.rows) - 1)))
            got = _collect(item["name"], sv, hb, src_paths,
                           item["source_sheet"], warnings,
                           strict=bool(sheets))
            if not got["rows"]:
                continue
            sr = item.get("start_row")
            if sr is not None:
                sr = int(sr)
                if sr < 2:
                    raise xlsxrw.XlsxError(
                        "「%s」从第几行开始追加要填 2 以上的数字。" % item["name"])
                if sr <= hb + 1:
                    raise xlsxrw.XlsxError(
                        "「%s」的起始行（第 %d 行）要在表头行（第 %d 行）下面。"
                        % (item["name"], sr, hb + 1))
                sr0 = sr - 1
            else:
                sr0 = None
            job = {
                "sheet": item["name"],
                "rows": got["rows"],
                "header_row": hb,
                "header_fills": got["header_fills"],
                "extra_headers": got["extra_headers"],
                "start_row": sr0,
                "per_source": got["per_source"],
            }
            jobs.append(job)
    finally:
        book.close()

    if not jobs:
        detail = ""
        if warnings:
            detail = "\n\n明细：\n" + "\n".join("  · " + w for w in warnings)
        raise xlsxrw.XlsxError(
            "没有可追加的数据行。\n\n可能原因：来源表都是空的，或者表头行没对上"
            "（可以在「表头在第几行」里改一下再试）。" + detail)

    if out_dir is None:
        out_dir = os.path.dirname(os.path.abspath(base_path))
    if out_dir and not os.path.isdir(out_dir):
        try:
            os.makedirs(out_dir)
        except OSError as e:
            raise xlsxrw.XlsxError("结果目录建不出来：%s\n%s" % (out_dir, e))
    stem = os.path.splitext(os.path.basename(base_path))[0]
    stamp = datetime.datetime.now().strftime(_STAMP)
    out_path = os.path.join(
        out_dir, "%s_追加结果_%s.xlsx" % (merge_core.norm(stem) or "表", stamp))
    n = 2
    while os.path.exists(out_path):
        out_path = os.path.join(
            out_dir, "%s_追加结果_%s_%d.xlsx" % (merge_core.norm(stem) or "表",
                                                 stamp, n))
        n += 1

    results = xlsxrw.append_sheets(base_path, out_path, jobs)
    sheets_out = []
    for job, res in zip(jobs, results):
        name = res["sheet"]
        if res["overwritten"]:
            warnings.append(
                "「%s」：第 %s 行原来有内容，已被这次追加的内容覆盖。"
                % (name, "、".join(str(x) for x in res["overwritten"])))
        sheets_out.append({
            "sheet": name,
            "header_row": int(job["header_row"]) + 1,
            "start_row": res["start_row"],
            "rows_added": res["rows_added"],
            "new_cols": [(c, v[0]) for c, v in sorted(
                job["extra_headers"].items())],
            "filled_headers": [(c, v[0]) for c, v in sorted(
                job["header_fills"].items())],
            "per_source": [p for p in job.get("per_source", [])
                           if p.get("rows")],
            "overwritten_rows": list(res["overwritten"]),
        })

    first_out = sheets_out[0]
    return {
        "out_path": out_path,
        "sheet": first_out["sheet"],
        "header_row": first_out["header_row"],
        "start_row": first_out["start_row"],
        "rows_added": sum(s["rows_added"] for s in sheets_out),
        "new_cols": list(first_out["new_cols"]),
        "filled_headers": list(first_out["filled_headers"]),
        "per_source": list(first_out["per_source"]),
        "sheets": sheets_out,
        "warnings": warnings,
    }
