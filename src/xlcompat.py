"""格式兼容层：把不是 .xlsx 的表格想办法变成能读的 .xlsx。

支持情况
--------
* 真正的 .xlsx（ZIP 结构）——直接用。
* 扩展名写成 .xls / .et / .xlsm，但里面其实是 xlsx（很常见：WPS 改个后缀、
  或从系统里导出）——按 ZIP 识别，直接用。
* 老式 .xls 和 .et 优先使用随包读取器。ET 按公式缓存值生成工作副本。
  无法直接读取的二进制文件尝试使用本机 LibreOffice。
* 本机没有 LibreOffice 时给出明确、可操作的提示，而不是丢一个看不懂的异常。

所有函数都不修改用户的文件。
"""
import os
import shutil
import subprocess
import sys
import tempfile

_TMPDIR = None
_CACHE = {}          # 原文件绝对路径 -> 转换后的 xlsx 路径


class ConvertError(Exception):
    pass


def _tmpdir():
    global _TMPDIR
    if _TMPDIR is None:
        _TMPDIR = tempfile.mkdtemp(prefix="ems-convert-")
        import atexit
        atexit.register(shutil.rmtree, _TMPDIR, True)
    return _TMPDIR


def sniff(path):
    """看文件头判断真实格式：zip / ole / xml / html / unknown"""
    try:
        with open(path, "rb") as f:
            head = f.read(2048)
    except (IOError, OSError):
        raise ConvertError("打不开文件：%s" % path)
    if head[:4] == b"PK\x03\x04" or head[:4] == b"PK\x05\x06":
        return "zip"
    if head[:8] == b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1":
        return "ole"
    low = head.lower()
    if b"schemas-microsoft-com:office:spreadsheet" in low:
        return "xml"                 # Excel 2003 XML（里面也有 <Table>）
    if b"<html" in low or b"<table" in low or b"<body" in low:
        return "html"
    if head[:5] == b"<?xml" or head[:1] == b"<":
        return "xml"
    return "unknown"


def find_converter():
    """找 LibreOffice 的可执行文件。"""
    forced = os.environ.get("EMS_SOFFICE")
    if forced and os.path.isfile(forced):
        return forced
    for name in ("soffice", "libreoffice", "loffice", "soffice.exe"):
        p = shutil.which(name)
        if p:
            return p
    cands = [
        "/usr/lib/libreoffice/program/soffice",
        "/usr/bin/soffice",
        "/opt/libreoffice/program/soffice",
        "/snap/bin/libreoffice",
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ]
    for c in cands:
        if os.path.isfile(c):
            return c
    import glob
    for c in glob.glob("/opt/libreoffice*/program/soffice"):
        return c
    return None


def _no_converter_msg(path):
    ext = os.path.splitext(path)[1].lower()
    if ext == ".et":
        kind = "WPS 表格文件（.et）"
    elif ext == ".xls":
        kind = "老式 Excel 文件（.xls）"
    else:
        # 扩展名是 .xlsx 但内容其实是 OLE2 老格式，别硬说成 .xls
        kind = "老式 Excel / WPS 表格文件"
    return ("「%s」是%s，程序自己读不了这种老格式，需要先转成 .xlsx。\n\n"
            "办法一（推荐，最省事）：用 WPS / Excel 打开它，"
            "另存为「Excel 工作簿(*.xlsx)」，再用本工具。\n\n"
            "办法二：在这台电脑上装一个转换器，之后程序会自动转换：\n"
            "    sudo apt install libreoffice-calc\n"
            "装好不用重启，重新点一次「开始合并」即可。"
            % (os.path.basename(path), kind))


def _broken_file_msg(path):
    return ("「%s」打不开：它既不是 .xlsx，也不像老式 Excel（.xls）"
            "或网页表格。\n\n"
            "文件可能已经损坏（比如没拷完、下载断了），或者是别的文件"
            "改了扩展名。\n请先用 WPS / Excel 打开确认一下；能正常打开的话，"
            "另存为「Excel 工作簿(*.xlsx)」再用本工具。"
            % os.path.basename(path))


from pathlib import Path
import zipfile,threading
_lock=threading.RLock()
_ET_RESULTS = {}

def et_info(real):
    with _lock:return _ET_RESULTS.get(str(real),())

def _office_copy(path,folder):
    exe=find_converter()
    if not exe:raise ConvertError('未能直接读取，请用 WPS 另存为 XLSX 后重试。')
    dst=folder/'input.xlsx'
    # Isolate the local profile and input. Never reuse another department's same-named file.
    tmp=folder/('input'+path.suffix.lower())
    shutil.copyfile(str(path),str(tmp))
    cmd=[exe,'-env:UserInstallation='+(folder/'profile').as_uri(),'--headless','--norestore',
         '--convert-to','xlsx','--outdir',str(folder),str(tmp)]
    r=subprocess.run(cmd,stdout=subprocess.PIPE,stderr=subprocess.STDOUT,timeout=120)
    if r.returncode or not dst.exists():raise ConvertError('本机转换失败，请使用 WPS 另存为 XLSX。')
    return dst

def ensure_xlsx(path):
    p=Path(path).resolve()
    if not p.is_file():raise ConvertError('找不到文件 '+p.name)
    et=p.suffix.lower()=='.et'
    kind=sniff(str(p))
    if kind=='zip' and not et:return str(p),''
    if kind in ('xml','html') and not et and p.suffix.lower()!='.xls':return str(p),''
    if not et and kind=='unknown':raise ConvertError(_broken_file_msg(str(p)))
    with _lock:
        st=p.stat()
        key=(str(p),st.st_dev,st.st_ino,st.st_size,st.st_mtime_ns,st.st_ctime_ns)
        if key in _CACHE and os.path.isfile(_CACHE[key][0]):return _CACHE[key]
        folder=Path(tempfile.mkdtemp(dir=_tmpdir()))
        target=folder/'book.xlsx'
        try:
            from etvalues import from_legacy,from_zip,summary
            rows=()
            legacy=False
            note='ET 按工作簿读取，结果另存 XLSX'
            if kind=='zip':
                with zipfile.ZipFile(str(p)) as z:
                    if 'xl/workbook.xml' not in z.namelist():raise ConvertError('不是兼容的工作簿结构')
                shutil.copyfile(str(p),str(target))
            else:
                from legacy241 import read_values
                try:
                    if kind not in ('ole','html','xml'):raise ValueError('未知格式')
                    book=read_values(p)
                except Exception:
                    if kind in ('html','xml'):raise
                    target=_office_copy(p,folder)
                    note='使用本机 LibreOffice 转换，需核对格式及公式'
                else:
                    try:
                        if any(getattr(sh,'_legacy_formula',False) for sh in book.worksheets):
                            raise ConvertError('旧格式含公式，请用 WPS 另存为 XLSX 后重试，以免丢失公式。')
                        legacy=True
                        if et:rows=from_legacy(book)
                        book.save(str(target));note='旧格式按值读取，请核对格式'
                    finally:book.close()
            if et and not legacy:rows=from_zip(target)
            if rows:note=summary(rows)
            with zipfile.ZipFile(str(target)) as z:
                if 'xl/workbook.xml' not in z.namelist():raise ConvertError('转换结果不是工作簿')
            if rows:_ET_RESULTS[str(target)]=rows
            _CACHE[key]=(str(target),note)
            return _CACHE[key]
        except Exception as ex:
            shutil.rmtree(str(folder),ignore_errors=True)
            raise ConvertError('%s 读取失败，请在 WPS 中另存为 XLSX 后重试。%s'%(p.name,str(ex)[:140]))

def read_path(path):
    if str(path).lower().endswith(('.et','.xls')):
        real=ensure_xlsx(path)[0]
        # openpyxl validates filename extensions even for a valid OOXML stream.
        if real.lower().endswith('.xls'):
            with _lock:
                tmp=Path(tempfile.mkdtemp(dir=_tmpdir()))/'book.xlsx'
                shutil.copyfile(real,str(tmp))
                real=str(tmp)
        return real
    return str(path)

# ---------------------------------------------------------------- 文本型表格
# 其他软件导出的“Excel”常常其实是 HTML 表格或 Excel 2003 XML，
# 扩展名却是 .xls。这类文件不用转换器，直接用标准库解析。

_NS_SS = "urn:schemas-microsoft-com:office:spreadsheet"


def _sxml_attr(el, name):
    return el.get("{%s}%s" % (_NS_SS, name)) or el.get(name) or ""


def _clean(text):
    if text is None:
        return ""
    return text.replace("\xa0", " ").replace("\r", "").replace("\n", "").strip()


def _read_text(path):
    with open(path, "rb") as f:
        raw = f.read()
    for enc in ("utf-8", "utf-16", "gb18030"):
        try:
            return raw.decode(enc)
        except UnicodeDecodeError:
            continue
    return raw.decode("utf-8", "replace")


def _parse_spreadsheetml(text):
    """Excel 2003 XML（SpreadsheetML）-> [(sheet 名, rows, nums)]"""
    import xml.etree.ElementTree as ET
    try:
        root = ET.fromstring(text)
    except ET.ParseError as e:
        raise ConvertError("这个 .xls 是 XML 格式，但内容读不懂：%s" % e)
    out = []
    for i, ws in enumerate(root.iter("{%s}Worksheet" % _NS_SS)):
        name = _sxml_attr(ws, "Name") or "Sheet%d" % (i + 1)
        rows, nums = [], set()
        table = ws.find("{%s}Table" % _NS_SS)
        if table is None:
            out.append((name, rows, nums))
            continue
        r_i = 0
        for row in table.findall("{%s}Row" % _NS_SS):
            idx = _sxml_attr(row, "Index")
            if idx.isdigit():
                r_i = int(idx) - 1
            cells = []
            c_i = 0
            for cell in row.findall("{%s}Cell" % _NS_SS):
                cidx = _sxml_attr(cell, "Index")
                if cidx.isdigit():
                    c_i = int(cidx) - 1
                span = _sxml_attr(cell, "MergeAcross")
                span = int(span) if span.isdigit() else 0
                data = cell.find("{%s}Data" % _NS_SS)
                val = _clean("".join(data.itertext())) if data is not None else ""
                while len(cells) <= c_i:
                    cells.append("")
                cells[c_i] = val
                if val and _sxml_attr(data, "Type") == "Number":
                    nums.add((r_i, c_i))
                c_i += 1 + span
            rows.append(cells)
            r_i += 1
        out.append((name, rows, nums))
    if not out:
        raise ConvertError("这个 XML 文件里没找到工作表，可能不是 Excel 2003 XML 格式。")
    return out


class _HtmlTableParser(object):
    """把 HTML 里最外层的表格读成行列表。"""

    def __init__(self):
        from html.parser import HTMLParser
        self.Parser = HTMLParser

    def parse(self, text):
        from html.parser import HTMLParser

        rows = []
        state = {"depth": 0, "row": None, "cell": None}

        class P(HTMLParser):
            def handle_starttag(self, tag, attrs):
                tag = tag.lower()
                if tag == "table":
                    state["depth"] += 1
                elif state["depth"] == 1:
                    if tag == "tr":
                        state["row"] = []
                    elif tag in ("td", "th") and state["row"] is not None:
                        state["cell"] = []

            def handle_endtag(self, tag):
                tag = tag.lower()
                if tag == "table":
                    state["depth"] -= 1
                elif state["depth"] == 1:
                    if tag in ("td", "th") and state["cell"] is not None:
                        state["row"].append(_clean("".join(state["cell"])))
                        state["cell"] = None
                    elif tag == "tr" and state["row"] is not None:
                        if state["row"]:
                            rows.append(state["row"])
                        state["row"] = None

            def handle_data(self, data):
                if state["cell"] is not None:
                    state["cell"].append(data)

        p = P(convert_charrefs=True)
        p.feed(text)
        p.close()
        return rows

    def sheets(self, text):
        rows = self.parse(text)
        if not rows:
            raise ConvertError("这个文件是网页表格，但没解析出表格内容。")
        nums = set((r, c) for r, row in enumerate(rows)
                   for c, v in enumerate(row)
                   if v and _looks_num(v))
        # csv/网页导出的首行常是表头，保持原样
        return [("Sheet1", rows, nums)]


def _looks_num(text):
    try:
        float(text.replace(",", ""))
        return True
    except (TypeError, ValueError):
        return False


def read_foreign(path):
    """读 XML / HTML 型表格，返回 [(sheet 名, rows, nums)]，格式与 Book 内部一致。

    rows 是“每行一个字符串列表”，nums 是同样形状的布尔矩阵（原本是否数字）。
    """
    text = _read_text(path)
    kind = sniff(path)
    if kind == "html":
        raw = _HtmlTableParser().sheets(text)
    else:
        raw = _parse_spreadsheetml(text)
    out = []
    for name, rows, numset in raw:
        if not rows:
            out.append((name, [], []))
            continue
        w = max(len(r) for r in rows)
        rows2, nums2 = [], []
        for r, row in enumerate(rows):
            row = list(row) + [""] * (w - len(row))
            rows2.append(row)
            nums2.append([(r, c) in numset for c in range(w)])
        out.append((name, rows2, nums2))
    return out
