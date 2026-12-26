"""零依赖的 .xlsx 读写层（只用标准库 zipfile + xml）。

设计目标
--------
1. 读：把某张工作表读成「行 × 列」的字符串表格，供合并逻辑使用。
2. 写：**复制**原始文件，只替换被允许修改的那些单元格的值，
   其余 XML（样式、列宽、行高、合并单元格、图表、批注……）原样保留。
   这样“原始表格的格式一点都不动”是结构上保证的，而不是“尽量”。
3. 不依赖 openpyxl / LibreOffice，任何装了 Python 3.5+ 的机器都能跑。

局限（有意为之）
----------------
· 只写单元格的值，不写公式：来源表里是公式的，取它缓存的计算结果。
· 写入时按来源单元格的原始类型决定写成数字还是文本，避免身份证号变科学计数法。
"""

import copy
import io
import os
import re
import shutil
import zipfile
from xml.etree import ElementTree as ET

NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS_PKGREL = "http://schemas.openxmlformats.org/package/2006/relationships"
NS_XML = "http://www.w3.org/XML/1998/namespace"

for _p, _u in (("", NS_MAIN), ("r", NS_REL)):
    ET.register_namespace(_p, _u)

RE_REF = re.compile(r"^([A-Z]+)(\d+)$")


class XlsxError(Exception):
    pass


def _remove_quietly(path):
    """删掉写了一半的 .part 文件；删不掉也不抛（.part 留着比吞掉真正的错误强）。"""
    try:
        if path and os.path.exists(path):
            os.remove(path)
    except OSError:
        pass


def col_to_index(letters):
    """'A' -> 0, 'AB' -> 27"""
    n = 0
    for ch in letters:
        n = n * 26 + (ord(ch) - 64)
    return n - 1


def index_to_col(i):
    """0 -> 'A'"""
    s = ""
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def parse_ref(ref):
    m = RE_REF.match(ref or "")
    if not m:
        return None
    return int(m.group(2)) - 1, col_to_index(m.group(1))


def cell_ref(row, col):
    return index_to_col(col) + str(row + 1)


# ---------------------------------------------------------------- 读
def _q(tag):
    return "{%s}%s" % (NS_MAIN, tag)


def _redish(rgb):
    """够红就算“标红”：红色分量明显高于绿蓝（橙红、深红也算）。"""
    if not rgb:
        return False
    s = str(rgb).strip().upper()
    if s.startswith("#"):
        s = s[1:]
    if len(s) == 8:                 # ARGB，去掉 alpha
        s = s[2:]
    if len(s) != 6:
        return False
    try:
        r = int(s[0:2], 16)
        g = int(s[2:4], 16)
        b = int(s[4:6], 16)
    except ValueError:
        return False
    return r >= 140 and (r - max(g, b)) >= 60


class Book(object):
    """打开一个 xlsx/xlsm，读工作表内容。

    传入 .xls / .et 时会按文件内容生成临时副本再读，
    原文件不动；转不了就抛出带操作指引的 XlsxError。
    """

    def __init__(self, path):
        import xlcompat
        self.orig_path = path
        self.convert_note = ""
        try:
            real, note = xlcompat.ensure_xlsx(path)
        except xlcompat.ConvertError as e:
            raise XlsxError(str(e))
        self.path = real
        self.convert_note = note
        if not os.path.isfile(real):
            raise XlsxError("找不到文件：%s" % os.path.basename(path))

        # 文本型表格（Excel 2003 XML / 网页表格）：直接解析，不需要转换器
        self.foreign = False
        self._values = {}
        try:
            kind = xlcompat.sniff(real)
        except xlcompat.ConvertError as e:
            raise XlsxError(str(e))
        if kind in ("xml", "html"):
            try:
                sheets = xlcompat.read_foreign(real)
            except xlcompat.ConvertError as e:
                raise XlsxError(str(e))
            self.zf = None
            self.namelist = set()
            self.sheet_targets = {}
            self.sheet_order = []
            for name, rows, nums in sheets:
                self.sheet_order.append(name)
                self.sheet_targets[name] = name
                self._values[name] = SheetValues(rows, nums)
            self.foreign = True
            return

        try:
            self.zf = zipfile.ZipFile(real)
        except zipfile.BadZipFile:
            raise XlsxError(
                "「%s」不是 xlsx 格式。\n\n"
                "如果是 .xls（老格式），请先用 WPS 或 Excel 另存为 .xlsx；"
                "文件如果加了密码，也需要先去掉密码。" % os.path.basename(path))
        self.namelist = set(self.zf.namelist())
        self.workbook_path = "xl/workbook.xml"
        self._rels = {}
        self._shared = None
        self._shared_red = None
        self.sheet_targets = {}      # sheet 名 -> zip 内路径
        self.sheet_order = []
        self._read_workbook()

    @property
    def display_name(self):
        """给用户看的文件名（转换前用户选的那个）。"""
        return os.path.basename(self.orig_path or self.path)

    # -- 结构
    def _read_workbook(self):
        if self.workbook_path not in self.namelist:
            raise XlsxError("「%s」里找不到工作簿结构，可能不是真正的 xlsx。"
                            % os.path.basename(self.path))
        rels_path = "xl/_rels/workbook.xml.rels"
        if rels_path in self.namelist:
            root = ET.fromstring(self.zf.read(rels_path))
            for rel in root.findall("{%s}Relationship" % NS_PKGREL):
                tgt = rel.get("Target") or ""
                tgt = tgt.lstrip("/")
                if not tgt.startswith("xl/"):
                    tgt = os.path.normpath(os.path.join("xl", tgt)).replace("\\", "/")
                self._rels[rel.get("Id")] = (rel.get("Type") or "", tgt)

        root = ET.fromstring(self.zf.read(self.workbook_path))
        sheets = root.find(_q("sheets"))
        if sheets is None:
            raise XlsxError("「%s」里没有任何工作表。" % os.path.basename(self.path))
        self.hidden_sheets=set()
        for sh in sheets.findall(_q("sheet")):
            if sh.get("state","visible")!="visible":self.hidden_sheets.add(sh.get("name"))
            name = sh.get("name")
            rid = sh.get("{%s}id" % NS_REL)
            target = None
            if rid and rid in self._rels:
                target = self._rels[rid][1]
            if not target:
                idx = len(self.sheet_order) + 1
                target = "xl/worksheets/sheet%d.xml" % idx
            self.sheet_order.append(name)
            self.sheet_targets[name] = target

        # 共享字符串表
        sst = "xl/sharedStrings.xml"
        for _rid, (typ, tgt) in self._rels.items():
            if typ.endswith("/sharedStrings") and tgt in self.namelist:
                sst = tgt
                break
        if sst in self.namelist:
            self._shared, self._shared_red = self._parse_shared(self.zf.read(sst))
        else:
            self._shared = []
            self._shared_red = []

    def _run_color(self, r_el):
        """富文本片段 <r> 的字体颜色（<rPr><color .../></rPr>），没有给 None。"""
        rpr = r_el.find(_q("rPr"))
        if rpr is None:
            return None
        return self._color_of(rpr.find(_q("color")))

    def _parse_shared(self, data):
        """共享字符串表 -> (文本列表, 是否含红字片段的标记列表)。

        一格里的字可以只有一部分是红的（富文本 <r> 片段），这种情况整格也算
        “被标红”，所以这里顺带把每个字符串的“有没有红字片段”记下来。
        """
        out, reds = [], []
        try:
            root = ET.fromstring(data)
        except ET.ParseError:
            return out, reds
        for si in root.findall(_q("si")):
            parts, red = [], False
            runs = si.findall(_q("r"))
            if runs:
                for r in runs:
                    parts.append("".join(t.text or "" for t in r.iter(_q("t"))))
                    if not red and _redish(self._run_color(r)):
                        red = True
            else:
                parts = [t.text or "" for t in si.iter(_q("t"))]
            out.append("".join(parts))
            reds.append(red)
        return out, reds

    def sheet_names(self):
        return list(self.sheet_order)

    def has_sheet(self, name):
        return name in self.sheet_targets

    def close(self):
        try:
            self.zf.close()
        except Exception:
            pass

    # -- 内容
    # -- 样式底色（“只更新标红的格子”要用）
    _INDEXED_RGB = {2: "FFFF0000", 3: "FF00FF00", 4: "FF0000FF", 5: "FFFFFF00",
                    6: "FFFF00FF", 7: "FF00FFFF", 9: "FFFFFFFF", 10: "FFFF0000",
                    11: "FFFF0000", 12: "FF0000FF", 13: "FF808080", 16: "FF800000",
                    17: "FF008000"}

    def _style_fills(self):
        """样式索引 -> 底色（"FF0000" 这种），没底色给 None。"""
        if getattr(self, "_fills", None) is not None:
            return self._fills
        self._fills = {}
        if not self.zf or "xl/styles.xml" not in self.namelist:
            return self._fills
        try:
            root = ET.fromstring(self.zf.read("xl/styles.xml"))
        except Exception:                       # 样式表坏掉不该拖垮读表格
            return self._fills
        fill_rgb = []
        fills = root.find(_q("fills"))
        if fills is not None:
            for f in fills.findall(_q("fill")):
                rgb = None
                pf = f.find(_q("patternFill"))
                if pf is not None:
                    fg = pf.find(_q("fgColor"))
                    if fg is not None:
                        if fg.get("rgb"):
                            rgb = fg.get("rgb")
                        elif fg.get("indexed") is not None:
                            try:
                                rgb = self._INDEXED_RGB.get(
                                    int(fg.get("indexed")), None)
                            except (TypeError, ValueError):
                                rgb = None
                fill_rgb.append(rgb)
        xfs = root.find(_q("cellXfs"))
        if xfs is not None:
            for i, xf in enumerate(xfs.findall(_q("xf"))):
                try:
                    fid = int(xf.get("fillId") or 0)
                except (TypeError, ValueError):
                    fid = 0
                self._fills[i] = fill_rgb[fid] if 0 <= fid < len(fill_rgb) else None
        return self._fills

    _THEME_ORDER = ("dk1", "lt1", "dk2", "lt2", "accent1", "accent2",
                    "accent3", "accent4", "accent5", "accent6",
                    "hlink", "folHlink")

    def _theme_colors(self):
        """主题色表（theme="N" 用的），读不到就返回空列表。"""
        if getattr(self, "_theme", None) is not None:
            return self._theme
        self._theme = []
        if not self.zf:
            return self._theme
        path = None
        for n in self.namelist:
            if n.startswith("xl/theme/") and n.endswith(".xml"):
                path = n
                break
        if not path:
            return self._theme
        try:
            root = ET.fromstring(self.zf.read(path))
        except Exception:
            return self._theme
        scheme = None
        for el in root.iter():
            if el.tag.endswith("}clrScheme"):
                scheme = el
                break
        if scheme is None:
            return self._theme
        found = {}
        for child in list(scheme):
            name = child.tag.split("}")[-1]
            rgb = None
            for g in child.iter():
                tag = g.tag.split("}")[-1]
                if tag == "srgbClr" and g.get("val"):
                    rgb = g.get("val")
                elif tag == "sysClr" and g.get("lastClr"):
                    rgb = g.get("lastClr")
            if rgb:
                found[name] = rgb
        self._theme = [found.get(k) for k in self._THEME_ORDER]
        return self._theme

    def _color_of(self, col):
        """<color> 元素 -> "FF0000" 这种颜色值；认 rgb / indexed / theme。"""
        if col is None:
            return None
        if col.get("rgb"):
            return col.get("rgb")
        if col.get("indexed") is not None:
            try:
                return self._INDEXED_RGB.get(int(col.get("indexed")), None)
            except (TypeError, ValueError):
                return None
        if col.get("theme") is not None:
            try:
                return self._theme_colors()[int(col.get("theme"))]
            except (TypeError, ValueError, IndexError):
                return None
        return None

    def _style_fonts(self):
        """样式索引 -> 字体颜色（"FF0000" 这种），没设颜色给 None。

        Excel 里“把字标红”是改字体颜色，和单元格底色是两回事，所以这里单独读
        fonts / cellXfs 的 fontId；底色另见 _style_fills()。
        """
        if getattr(self, "_fonts", None) is not None:
            return self._fonts
        self._fonts = {}
        if not self.zf or "xl/styles.xml" not in self.namelist:
            return self._fonts
        try:
            root = ET.fromstring(self.zf.read("xl/styles.xml"))
        except Exception:                       # 样式表坏掉不该拖垮读表格
            return self._fonts
        font_rgb = []
        fonts = root.find(_q("fonts"))
        if fonts is not None:
            for f in fonts.findall(_q("font")):
                rgb = None
                col = f.find(_q("color"))
                if col is not None:
                    if col.get("rgb"):
                        rgb = col.get("rgb")
                    elif col.get("indexed") is not None:
                        try:
                            rgb = self._INDEXED_RGB.get(
                                int(col.get("indexed")), None)
                        except (TypeError, ValueError):
                            rgb = None
                    elif col.get("theme") is not None:
                        try:
                            rgb = self._theme_colors()[int(col.get("theme"))]
                        except (TypeError, ValueError, IndexError):
                            rgb = None
                font_rgb.append(rgb)
        xfs = root.find(_q("cellXfs"))
        if xfs is not None:
            for i, xf in enumerate(xfs.findall(_q("xf"))):
                try:
                    fid = int(xf.get("fontId") or 0)
                except (TypeError, ValueError):
                    fid = 0
                self._fonts[i] = font_rgb[fid] if 0 <= fid < len(font_rgb) else None
        return self._fonts

    def read_sheet(self, name):
        """返回 SheetValues；同名工作表不存在时抛 XlsxError。"""
        if self.foreign:
            if name not in self._values:
                raise XlsxError("「%s」里没有名为「%s」的工作表。"
                                % (os.path.basename(self.path), name))
            return self._values[name]
        target = self.sheet_targets.get(name)
        if not target or target not in self.namelist:
            raise XlsxError("「%s」里没有名为「%s」的工作表。"
                            % (os.path.basename(self.path), name))
        root = ET.fromstring(self.zf.read(target))
        data = root.find(_q("sheetData"))
        rows, nums = [], []
        styles = {}
        fills = self._style_fills()
        fonts = self._style_fonts()
        fstyles = {}
        reds = {}
        formulas = set()
        errors = set()
        max_row = -1
        max_width = 0
        if data is not None:
            for row_el in data.findall(_q("row")):
                r = parse_ref((row_el.get("r") or "") + "A1")  # 占位，下面重算
                try:
                    rnum = int(row_el.get("r")) - 1
                except (TypeError, ValueError):
                    rnum = max_row + 1
                if not 0<=rnum<1048576:raise XlsxError("工作表行号超出范围。")
                cells, cnums = {}, {}
                for c in row_el.findall(_q("c")):
                    pos = parse_ref(c.get("r"))
                    if not pos:
                        continue
                    ci = pos[1]
                    if pos[0]!=rnum or not 0<=ci<16384 or ci in cells:raise XlsxError("工作表坐标重复或行列号无效。")
                    if c.find(_q("f")) is not None:
                        formulas.add((rnum, ci))
                    txt, isnum, run_red = self._cell_value(c)
                    if c.get("t")=="e":errors.add((rnum,ci))
                    cells[ci] = txt
                    cnums[ci] = isnum
                    if run_red:
                        reds[(rnum, ci)] = True
                    s = c.get("s")
                    if s is not None:
                        try:
                            rgb = fills.get(int(s))
                        except (TypeError, ValueError):
                            rgb = None
                        if rgb:
                            styles[(rnum, ci)] = rgb
                        try:
                            frgb = fonts.get(int(s))
                        except (TypeError, ValueError):
                            frgb = None
                        if frgb:
                            fstyles[(rnum, ci)] = frgb
                if not cells:
                    continue
                width = max(cells) + 1
                line = [""] * width
                max_width=max(max_width,width)
                if (max(max_row,rnum)+1)*max_width>10000000:
                    raise XlsxError("工作表矩形区域过大，请移除远处的多余格式行列，或拆分后重试。")
                lnum = [True] * width
                for ci, v in cells.items():
                    line[ci] = v
                    lnum[ci] = cnums.get(ci, True)
                while len(rows) <= rnum:
                    rows.append([])
                    nums.append([])
                rows[rnum] = line
                nums[rnum] = lnum
                max_row = max(max_row, rnum)
        width = max([len(r) for r in rows], default=0)
        for i, r in enumerate(rows):
            if len(r) < width:
                rows[i] = r + [""] * (width - len(r))
                nums[i] = nums[i] + [True] * (width - len(nums[i]))
        merges = []
        mc = root.find(_q("mergeCells"))
        if mc is not None:
            for m in mc.findall(_q("mergeCell")):
                ref = (m.get("ref") or "").upper()
                if ":" not in ref:
                    continue
                a, b = ref.split(":", 1)
                r1, c1 = parse_ref(a) or (None, None)
                r2, c2 = parse_ref(b) or (None, None)
                if r1 is None or r2 is None:
                    continue
                merges.append((min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)))
        view=SheetValues(rows, nums, merges=merges, fills=styles, fonts=fstyles,
                         red_runs=reds, formulas=formulas)
        view.errors=errors
        protection=root.find(_q("sheetProtection"))
        view.restricted=(name in self.hidden_sheets or (protection is not None and
                         protection.get('sheet','0').lower() in ('true','1')))
        return view

    def _cell_value(self, c):
        """-> (文本, 是否数字, 格内有没有红字片段)。"""
        t = c.get("t")
        if t == "inlineStr":
            is_el = c.find(_q("is"))
            if is_el is not None:
                red = False
                for r_el in is_el.findall(_q("r")):
                    if _redish(self._run_color(r_el)):
                        red = True
                        break
                return "".join(x.text or "" for x in is_el.iter(_q("t"))), False, red
            return "", False, False
        v = c.find(_q("v"))
        if t == "s":
            if v is None or not (v.text or "").strip():
                return "", False, False
            try:
                idx = int(v.text)
                txt = self._shared[idx]
            except (ValueError, IndexError):
                return "", False, False
            red = bool(self._shared_red and idx < len(self._shared_red)
                       and self._shared_red[idx])
            return txt, False, red
        if t == "b":
            return ("TRUE" if (v is not None and (v.text or "").strip() == "1") else "FALSE"), False, False
        if v is None or v.text is None:
            return "", True, False
        if t not in (None,"n"): return v.text,False,False
        if c.get("s") and not getattr(self,"_keep_serial",False):
            if not hasattr(self,"_dates"):
                from openpyxl.styles.numbers import BUILTIN_FORMATS,is_date_format
                self._dates=set()
                if "xl/styles.xml" in self.namelist:
                    st=ET.fromstring(self.zf.read("xl/styles.xml"))
                    fm=dict(BUILTIN_FORMATS)
                    for nf in st.findall(_q("numFmts")+"/"+_q("numFmt")):
                        fm[int(nf.get("numFmtId"))]=nf.get("formatCode")
                    for i,xf in enumerate(st.find(_q("cellXfs")) or []):
                        if is_date_format(fm.get(int(xf.get("numFmtId","0")),"")): self._dates.add(i)
                pr=ET.fromstring(self.zf.read(self.workbook_path)).find(_q("workbookPr"))
                self._mac=pr is not None and pr.get("date1904") in ("1","true")
            if int(c.get("s")) in self._dates:
                from openpyxl.utils.datetime import from_excel,MAC_EPOCH,WINDOWS_EPOCH
                dt=from_excel(float(v.text),MAC_EPOCH if self._mac else WINDOWS_EPOCH)
                return str(dt).replace(" 00:00:00",""),False,False
        return v.text, True, False


class SheetValues(object):
    """一张表的内容。rows[i][j] 是字符串；nums[i][j] 表示原本是不是数字。

    merges: 合并单元格列表 [(r1, c1, r2, c2), ...]
    fills:  有底色的单元格 {(r, c): "FFFF0000"}
    fonts:  字体颜色不是默认黑的单元格 {(r, c): "FFFF0000"}
    red_runs: 格内只有一部分字是红的（富文本片段）{(r, c): True}
    formulas: 有公式的单元格 {(r, c)}（公式算出来是空格的也算有内容）
    """

    __slots__ = ("rows", "nums", "merges", "fills", "fonts", "red_runs",
                 "formulas", "_anchor", "restricted", "errors")

    def __init__(self, rows, nums, merges=None, fills=None, fonts=None,
                 red_runs=None, formulas=None):
        self.rows = rows
        self.nums = nums
        self.merges = merges or []
        self.fills = fills or {}
        self.fonts = fonts or {}
        self.red_runs = red_runs or {}
        self.formulas = formulas or set()
        self.restricted=False
        self.errors=set()
        self._anchor = None

    # -- 合并单元格
    def _merge_index(self):
        if self._anchor is None:
            if sum((b-a+1)*(y-x+1) for a,x,b,y in self.merges)>1000000:
                raise XlsxError("合并区域异常大，请检查工作表合并范围。")
            idx = {}
            for r1, c1, r2, c2 in self.merges:
                for r in range(r1, r2 + 1):
                    for c in range(c1, c2 + 1):
                        idx[(r, c)] = (r1, c1)
            self._anchor = idx
        return self._anchor

    def merged_anchor(self, r, c):
        """(r, c) 在合并区域里时返回左上角坐标，否则返回 (r, c)。"""
        if not self.merges:
            return (r, c)
        return self._merge_index().get((r, c), (r, c))

    def in_merge(self, r, c):
        return self.merged_anchor(r, c) != (r, c)

    def get_merged(self, r, c, default=""):
        """取单元格内容；合并区域里除左上角之外的空格子按左上角的值算。"""
        v = self.get(r, c, default)
        if v not in (None, ""):
            return v
        if not self.merges:
            return v
        r0, c0 = self.merged_anchor(r, c)
        if (r0, c0) == (r, c):
            return v
        return self.get(r0, c0, default)

    def fill_of(self, r, c):
        """这一格的底色（"FFFF0000"），没有就是 None。"""
        return self.fills.get((r, c))

    def font_of(self, r, c):
        """这一格的字色（"FFFF0000"），默认黑字给 None。"""
        return self.fonts.get((r, c))

    def has_red_run(self, r, c):
        """这一格里是否只有一部分字被标成红色（富文本片段）。"""
        return bool(self.red_runs.get((r, c)))


    def width(self):
        return max([len(r) for r in self.rows], default=0)

    def get(self, r, c, default=""):
        try:
            return self.rows[r][c]
        except IndexError:
            return default

    def __len__(self):
        return len(self.rows)

    def is_num(self, r, c, default=True):
        try:
            return self.nums[r][c]
        except IndexError:
            return default

    def trim_trailing_empty(self, max_keep=1):
        """去掉整列为空的尾部列（表头常见）。"""
        w = self.width()
        while w > max_keep and all((len(r) < w or not str(r[w - 1]).strip()) for r in self.rows):
            w -= 1
        self.rows = [r[:w] for r in self.rows]
        self.nums = [n[:w] for n in self.nums]
        return w


# ---------------------------------------------------------------- 写（补丁式）
def _localname(tag):
    return tag.rsplit("}", 1)[-1]


class _SheetPatcher(object):
    def __init__(self, xml_bytes):
        self.root = ET.fromstring(xml_bytes)
        self.orig_style = {}          # (行, 列) -> 改写前的样式索引（可能需要变红）
        self.fill_marks = {}          # (行, 列) -> (改写前的样式索引, 底纹颜色)
        self.data = self.root.find(_q("sheetData"))
        if self.data is None:
            self.data = ET.SubElement(self.root, _q("sheetData"))
        self.rows = {}
        for row_el in self.data.findall(_q("row")):
            try:
                self.rows[int(row_el.get("r")) - 1] = row_el
            except (TypeError, ValueError):
                continue

    def _row(self, r):
        row_el = self.rows.get(r)
        if row_el is not None:
            return row_el
        row_el = ET.Element(_q("row"), {"r": str(r + 1)})
        positions = sorted(self.rows)
        insert_at = None
        for i, pos in enumerate(positions):
            if pos > r:
                insert_at = i
                break
        if insert_at is None:
            self.data.append(row_el)
        else:
            self.data.insert(insert_at, row_el)
        self.rows[r] = row_el
        return row_el

    def _cells(self, row_el):
        out = {}
        for c in row_el.findall(_q("c")):
            pos = parse_ref(c.get("r"))
            if pos:
                out[pos[1]] = c
        return out

    def _style_for(self, r, c):
        row_el = self.rows.get(r)
        if row_el is not None:
            cells = self._cells(row_el)
            lower = [k for k in cells if k < c]
            if lower:
                return cells[max(lower)].get("s")
        for rr in sorted([x for x in self.rows if x < r], reverse=True):
            cells = self._cells(self.rows[rr])
            cand = [k for k in cells if k == c]
            if cand:
                return cells[cand[0]].get("s")
        return None

    def set(self, r, c, text, numeric=False, mark=False, mark_fill=False, kind=None):
        row_el = self._row(r)
        cells = self._cells(row_el)
        cell = cells.get(c)
        if cell is None:
            cell = ET.Element(_q("c"), {"r": cell_ref(r, c)})
            # A new numerical cell must not pick up the previous column's
            # date/percentage format. Existing styled cells keep their format.
            s = None if numeric or kind in ('b','d') else self._style_for(r, c)
            if s is not None:
                cell.set("s", s)
            lower = [k for k in cells if k < c]
            if lower:
                idx = list(row_el).index(cells[max(lower)]) + 1
                row_el.insert(idx, cell)
            else:
                row_el.insert(0, cell)
            cells[c] = cell
        if mark:
            # 记下改写前的样式索引（可能没有 s 属性 = 默认样式），
            # 稍后据此做一份“红色字体”的样式套上去。
            self.orig_style[(r, c)] = cell.get("s")
        if mark_fill:
            # 同理，记下来做一份“带底纹”的样式；mark_fill 传颜色串，
            # 不传就当浅黄（重复主键那种）。
            rgb = mark_fill if isinstance(mark_fill, str) else DEFAULT_MARK_RGB
            self.fill_marks[(r, c)] = (cell.get("s"), rgb)
        for child in list(cell):
            cell.remove(child)
        for attr in ("t", "cm", "vm"):
            if attr in cell.attrib:
                del cell.attrib[attr]
        if kind=='b':
            cell.set('t','b')
            ET.SubElement(cell,_q('v')).text='1' if text=='True' else '0'
        elif numeric and _looks_number(text):
            v = ET.SubElement(cell, _q("v"))
            v.text = text
        else:
            cell.set("t", "inlineStr")
            is_el = ET.SubElement(cell, _q("is"))
            t = ET.SubElement(is_el, _q("t"))
            if text != text.strip():
                t.set("{%s}space" % NS_XML, "preserve")
            t.text = text

    def mark_cell(self, r, c, rgb=None):
        """只给已有的格子加标记底纹，不改它的内容（重复主键 / 修正标注用）。"""
        row_el = self.rows.get(r)
        if row_el is None:
            return
        cell = self._cells(row_el).get(c)
        if cell is None:
            return
        self.fill_marks[(r, c)] = (cell.get("s"), rgb or DEFAULT_MARK_RGB)

    def deco_keys(self):
        """(行, 列) -> (改写前样式索引, 是否变红, 底纹颜色或 None)。"""
        out = {}
        for (r, c), sid in self.orig_style.items():
            hit = self.fill_marks.get((r, c))
            out[(r, c)] = (sid, True, hit[1] if hit else None)
        for (r, c), (sid, rgb) in self.fill_marks.items():
            if (r, c) not in out:
                out[(r, c)] = (sid, False, rgb)
        return out

    def apply_deco(self, mapping):
        """把 (行, 列) → 新样式索引 套到已经写好的格子上。"""
        for (r, c), key in self.deco_keys().items():
            new_s = mapping.get(key)
            if new_s is None:
                continue
            row_el = self.rows.get(r)
            if row_el is None:
                continue
            cell = self._cells(row_el).get(c)
            if cell is not None:
                cell.set("s", new_s)

    def apply_styles(self, mapping):
        """把 (行, 列) → 新样式索引 套到已经写好的格子上。"""
        for (r, c), sid in self.orig_style.items():
            new_s = mapping.get(sid)
            if new_s is None:
                continue
            row_el = self.rows.get(r)
            if row_el is None:
                continue
            cell = self._cells(row_el).get(c)
            if cell is not None:
                cell.set("s", new_s)

    def to_bytes(self):
        self._fix_dimension()
        return _to_xml_bytes(self.root)

    def _fix_dimension(self):
        """往右边追加列之后，<dimension> 还停在原来的 A1:C97 会让部分软件只显示前几列。

        这里按实际有的格子重算一次；原来没有 dimension 的就补一个。
        """
        maxr = maxc = 0
        for row_el in self.data.findall(_q("row")):
            try:
                r = int(row_el.get("r")) - 1
            except (TypeError, ValueError):
                continue
            for c_el in row_el.findall(_q("c")):
                pos = parse_ref(c_el.get("r"))
                if not pos:
                    continue
                maxr = max(maxr, r)
                maxc = max(maxc, pos[1])
        if maxr == 0 and maxc == 0:
            return
        ref = "A1:%s%d" % (index_to_col(maxc), maxr + 1)
        dim = self.root.find(_q("dimension"))
        if dim is None:
            dim = ET.Element(_q("dimension"))
            self.root.insert(0, dim)
        dim.set("ref", ref)


_XML_DECL = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'


def _to_xml_bytes(root):
    """把 Element 序列化成「带 XML 声明」的 UTF-8 字节串。

    ET.tostring() 的 xml_declaration 参数是 Python 3.8 才加的，UOS 20 /
    深度系统自带 Python 3.7.3，用它会导致
    TypeError: tostring() got an unexpected keyword argument 'xml_declaration'。
    这里自己补上声明，3.7 与 3.8+ 的输出保持一致。
    """
    body = ET.tostring(root, encoding="UTF-8")
    if body.startswith(b"<?xml"):
        return body
    return _XML_DECL + body


def _looks_number(text):
    if text is None:
        return False
    s = str(text).strip()
    if not s or s != str(text):
        return False
    if re.fullmatch(r"-?(0|[1-9]\d*)(\.\d+)?([eE][-+]?\d+)?", s) is None:
        return False
    if len(s) > 1 and s.startswith("0") and not s.startswith("0."):
        return False
    return True


def write_patched(base_path, out_path, patches, fills=None):
    """把 patches 应用到 base 的工作表，另存为 out_path。

    patches: {sheet_name: {(row, col): (text, numeric_bool[, mark_red[, mark_fill]])}}
      mark_red=True 表示这一格要连字体一起标成红色（来源里标了红字）。
      mark_fill=颜色串（如 "FFFFF2A8"）表示给这一格加该颜色底纹；
      传 True 等同浅黄（重复主键提示）。
    其余内容（样式、列宽、图表……）除被改动的单元格以外一律原样复制。
    """
    if os.path.abspath(base_path) == os.path.abspath(out_path):
        raise XlsxError("不允许覆盖原始表格。")
    book = Book(base_path)
    if book.foreign:
        book.close()
        raise XlsxError("原始表格必须是真正的 .xlsx，请先用 WPS/Excel 另存为 xlsx。")
    styles_name = "xl/styles.xml"
    fills = fills or {}
    try:
        per_sheet = {}
        per_fills = {}
        for name, updates in patches.items():
            target = book.sheet_targets.get(name)
            if not target:
                raise XlsxError("原始表格里没有工作表「%s」。" % name)
            per_sheet[target] = updates
            if fills.get(name):
                per_fills[target] = fills[name]

        def _build(dest):
            with zipfile.ZipFile(book.path) as zin:
                names = zin.namelist()
                sheets_xml = dict((t, zin.read(t)) for t in per_sheet)
                styles_xml = zin.read(styles_name) if styles_name in names else None

                patchers = {}
                typed_cells=[]
                from openpyxl.utils.datetime import to_excel,MAC_EPOCH,WINDOWS_EPOCH
                epoch=WINDOWS_EPOCH
                pr=ET.fromstring(zin.read(book.workbook_path)).find(_q("workbookPr"))
                if pr is not None and pr.get("date1904") in ("1","true"):epoch=MAC_EPOCH
                wanted = set()
                for target, updates in per_sheet.items():
                    patcher = _SheetPatcher(sheets_xml[target])
                    for (r, c), item in updates.items():
                        text, num = item[0], item[1]
                        mark = bool(item[2]) if len(item) > 2 else False
                        fill = item[3] if len(item) > 3 else None
                        kind=item[4] if len(item)>4 else None
                        if kind=='d':
                            import datetime
                            fmt=21 if isinstance(text,datetime.time) else 22 if text.time()!=datetime.time() else 14
                            text,num=str(to_excel(text,epoch)),True
                            typed_cells.append((patcher,r,c,fmt))
                        patcher.set(r, c, text, numeric=num, mark=mark,
                                    mark_fill=fill,kind=kind)
                    for (r, c), rgb in (per_fills.get(target) or {}).items():
                        patcher.mark_cell(r, c, rgb=(rgb if isinstance(rgb, str)
                                                     else None))
                    patchers[target] = patcher
                    wanted |= set(patcher.deco_keys().values())

                new_styles = None
                if styles_xml is not None and wanted:
                    new_styles, mapping = _decorate_styles(styles_xml, wanted)
                    if new_styles is not None:
                        for patcher in patchers.values():
                            patcher.apply_deco(mapping)

                if typed_cells:
                    if not styles_xml:raise XlsxError("原表无样式信息，日期需先在 WPS 另存。")
                    st=ET.fromstring(new_styles or styles_xml)
                    xfs=st.find(_q('cellXfs'))
                    cache={}
                    for sh,r,c,fmt in typed_cells:
                        cell=sh._cells(sh.rows[r])[c]
                        sid=int(cell.get("s","0"))
                        if (sid,fmt) not in cache:
                            style=copy.deepcopy(xfs[sid])
                            style.set("numFmtId",str(fmt))
                            style.set("applyNumberFormat","1")
                            cache[sid,fmt]=str(len(xfs))
                            xfs.append(style)
                        cell.set("s",cache[sid,fmt])
                    xfs.set("count",str(len(xfs)))
                    new_styles=_to_xml_bytes(st)
                with zipfile.ZipFile(dest, "w", zipfile.ZIP_DEFLATED) as zout:
                    for item in zin.infolist():
                        data = zin.read(item.filename)
                        if item.filename in patchers:
                            data = patchers[item.filename].to_bytes()
                        elif (new_styles is not None and
                              item.filename == styles_name):
                            data = new_styles
                        zout.writestr(item, data)

        # 先写 .part 再改名更稳（不会留下半个文件）。但有些单位的安全软件会
        # 禁止在受保护目录里新建“陌生扩展名”的文件，于是这里退回直接写：
        # 1.6.7 就是直接写，在同样目录里是能成功的。
        tmp = out_path + ".part"
        try:
            _build(tmp)
            shutil.move(tmp, out_path)
        except (PermissionError, OSError):
            _remove_quietly(tmp)
            _remove_quietly(out_path)
            _build(out_path)          # 再失败就把异常抛给上层去换目录
    finally:
        book.close()
    return out_path


# ---------------------------------------------------------------- 追加工作表
NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"
_REL_WORKSHEET = ("http://schemas.openxmlformats.org/officeDocument/2006/"
                  "relationships/worksheet")
_CT_WORKSHEET = ("application/vnd.openxmlformats-officedocument."
                 "spreadsheetml.worksheet+xml")


# ---------------------------------------------------------------- 标注样式
YELLOW_FILL_RGB = "FFFFF2A8"      # 重复主键用的浅黄底纹
# 「把修正过的格子标出来」可选的颜色（浅色系，不影响看字）
MARK_COLORS = [
    (u"浅黄", "FFFFF2A8"),
    (u"浅绿", "FFE2EFDA"),
    (u"浅蓝", "FFDDEBF7"),
    (u"浅橙", "FFFCE4D6"),
]
MARK_COLOR_RGB = dict(MARK_COLORS)
DEFAULT_MARK_RGB = MARK_COLORS[0][1]



def _decorate_styles(styles_bytes, wanted):
    """给一批已有样式各做“变红 / 加浅黄底纹”的变体。

    wanted: {(旧样式索引, 是否变红, 是否加底纹)}
    返回 (新的 styles.xml 字节, {key: 新样式索引})；结构不认识时返回 (None, {})，
    调用方就退回“只写值、不标颜色”。

    做法是**拷贝原样式再换字体颜色 / 换底纹**，所以字重、字号、边框、数字格式
    都保留，标出来的格子和表里原有格式不打架。
    """
    try:
        root = ET.fromstring(styles_bytes)
    except Exception:
        return None, {}
    q = _q
    fonts = root.find(q("fonts"))
    xfs = root.find(q("cellXfs"))
    if fonts is None or xfs is None:
        return None, {}
    fills = root.find(q("fills"))
    if fills is None:
        fills = ET.SubElement(root, q("fills"))
    try:
        font_els = fonts.findall(q("font"))
        xf_els = xfs.findall(q("xf"))
        fill_els = fills.findall(q("fill"))
        style_xfs = root.find(q("cellStyleXfs"))
        has_style_xf = (style_xfs is not None and
                        len(style_xfs.findall(q("xf"))) > 0)
        font_cache = {}
        fill_cache = {}

        def red_font_for(font_id):
            """把第 font_id 个字体复制一份、颜色改成红色，返回新字体下标。"""
            if font_id in font_cache:
                return font_cache[font_id]
            if 0 <= font_id < len(font_els):
                new = copy.deepcopy(font_els[font_id])
                for col in new.findall(q("color")):
                    new.remove(col)
            else:
                new = ET.Element(q("font"))
            col = ET.SubElement(new, q("color"))
            col.set("rgb", "FFFF0000")
            fonts.append(new)
            font_els.append(new)
            font_cache[font_id] = len(font_els) - 1
            return font_cache[font_id]

        def fill_for(rgb):
            """按颜色生成（或复用）一个纯色底纹，返回 fillId。"""
            rgb = rgb or DEFAULT_MARK_RGB
            if rgb in fill_cache:
                return fill_cache[rgb]
            fill = ET.SubElement(fills, q("fill"))
            pat = ET.SubElement(fill, q("patternFill"))
            pat.set("patternType", "solid")
            fg = ET.SubElement(pat, q("fgColor"))
            fg.set("rgb", rgb)
            bg = ET.SubElement(pat, q("bgColor"))
            bg.set("indexed", "64")
            fill_els.append(fill)
            fill_cache[rgb] = len(fill_els) - 1
            return fill_cache[rgb]

        mapping = {}
        for key in wanted:
            sid, red, fill_it = key
            try:
                base_id = int(sid) if sid is not None else 0
            except (TypeError, ValueError):
                base_id = 0
            font_id = 0
            if 0 <= base_id < len(xf_els):
                base_xf = xf_els[base_id]
                new_xf = copy.deepcopy(base_xf)
                try:
                    font_id = int(base_xf.get("fontId") or 0)
                except (TypeError, ValueError):
                    font_id = 0
            else:
                new_xf = ET.Element(q("xf"))
                new_xf.set("numFmtId", "0")
                new_xf.set("fillId", "0")
                new_xf.set("borderId", "0")
                if has_style_xf:      # 没有 cellStyleXfs 就别写 xfId
                    new_xf.set("xfId", "0")
            if red:
                new_xf.set("fontId", str(red_font_for(font_id)))
                new_xf.set("applyFont", "1")
            if fill_it:
                new_xf.set("fillId", str(fill_for(fill_it)))
                new_xf.set("applyFill", "1")
            xfs.append(new_xf)
            xf_els.append(new_xf)
            mapping[key] = str(len(xf_els) - 1)

        fonts.set("count", str(len(font_els)))
        xfs.set("count", str(len(xf_els)))
        fills.set("count", str(len(fill_els)))
        return _serialize(root, NS_MAIN), mapping
    except Exception:
        return None, {}


def _red_font_styles(styles_bytes, style_ids):
    """给一批已有的单元格样式各做一个“字体改成红色”的版本（旧接口）。"""
    wanted = set((sid, True, None) for sid in style_ids)
    new_bytes, mapping = _decorate_styles(styles_bytes, wanted)
    if new_bytes is None:
        return None, {}
    return new_bytes, dict((sid, mapping[(sid, True, None)])
                           for sid in style_ids)


def _safe_sheet_name(name, existing):
    base = re.sub(r"[\[\]\*\?:/\\]", "_", str(name)).strip() or "Sheet"
    base = base[:31]
    cand, n = base, 2
    while cand in existing:
        tail = "(%d)" % n
        cand = base[:31 - len(tail)] + tail
        n += 1
    return cand


def _serialize(root, default_ns):
    ET.register_namespace("", default_ns)
    return _to_xml_bytes(root)


def _sheet_xml(rows, styles=None, widths=None):
    styles = styles or {}
    root = ET.Element(_q("worksheet"))
    if widths:
        cols = ET.SubElement(root, _q("cols"))
        for i, w in enumerate(widths):
            col_el = ET.SubElement(cols, _q("col"))
            col_el.set("min", str(i + 1))
            col_el.set("max", str(i + 1))
            col_el.set("width", ("%.1f" % w))
            col_el.set("customWidth", "1")
    data = ET.SubElement(root, _q("sheetData"))
    for r, line in enumerate(rows):
        row_el = ET.SubElement(data, _q("row"), {"r": str(r + 1)})
        row_style = styles.get(r)
        for c, val in enumerate(line):
            text = "" if val is None else str(val)
            if not text:
                if row_style:
                    # 空单元格也涂色，整行看起来才是连续的一条
                    empty = ET.SubElement(row_el, _q("c"),
                                          {"r": cell_ref(r, c), "s": row_style})
                    empty.set("t", "inlineStr")
                continue
            cell = ET.SubElement(row_el, _q("c"), {"r": cell_ref(r, c)})
            if row_style:
                cell.set("s", row_style)
            if _looks_number(text):
                v = ET.SubElement(cell, _q("v"))
                v.text = text
            else:
                cell.set("t", "inlineStr")
                is_el = ET.SubElement(cell, _q("is"))
                t = ET.SubElement(is_el, _q("t"))
                if text != text.strip():
                    t.set("{%s}space" % NS_XML, "preserve")
                t.text = text
    return _serialize(root, NS_MAIN)


# ---------------------------------------------------------------- 报告样式
def _add_report_styles(xml_bytes):
    """在工作簿的 styles.xml 里追加两个单元格样式：表头加粗、被覆盖行标红。

    返回 (新的 styles.xml 字节, {"bold": 索引, "hl": 索引})；
    样式表缺失或结构不认识时返回 (None, {})，调用方就退回无样式写法。
    """
    try:
        root = ET.fromstring(xml_bytes)
    except Exception:
        return None, {}
    q = _q
    fonts = root.find(q("fonts"))
    fills = root.find(q("fills"))
    xfs = root.find(q("cellXfs"))
    if fonts is None or fills is None or xfs is None:
        return None, {}
    try:
        font_n = len(fonts.findall(q("font")))
        fill_n = len(fills.findall(q("fill")))

        # 加粗字体（表头用）
        bold_font = ET.SubElement(fonts, q("font"))
        ET.SubElement(bold_font, q("b"))
        bold_font_id = font_n

        # 红色加粗字体 + 浅红底纹（被覆盖的行）
        red_font = ET.SubElement(fonts, q("font"))
        ET.SubElement(red_font, q("b"))
        red_color = ET.SubElement(red_font, q("color"))
        red_color.set("rgb", "FF9C0006")
        red_font_id = font_n + 1

        red_fill = ET.SubElement(fills, q("fill"))
        pattern = ET.SubElement(red_fill, q("patternFill"))
        pattern.set("patternType", "solid")
        fg = ET.SubElement(pattern, q("fgColor"))
        fg.set("rgb", "FFFFE0E0")
        bg = ET.SubElement(pattern, q("bgColor"))
        bg.set("indexed", "64")
        red_fill_id = fill_n

        xf_n = len(xfs.findall(q("xf")))
        style_xfs = root.find(q("cellStyleXfs"))
        has_style_xf = (style_xfs is not None and
                        len(style_xfs.findall(q("xf"))) > 0)

        def add_xf(font_id, fill_id):
            xf = ET.SubElement(xfs, q("xf"))
            xf.set("numFmtId", "0")
            xf.set("fontId", str(font_id))
            xf.set("fillId", str(fill_id))
            xf.set("borderId", "0")
            if has_style_xf:        # 没有 cellStyleXfs 就别写 xfId，否则 Excel 会提示“需修复”
                xf.set("xfId", "0")
            xf.set("applyFont", "1")
            xf.set("applyFill", "1")
            return str(xf_n + (0 if font_id == bold_font_id else 1))

        bold_xf = add_xf(bold_font_id, 0)
        red_xf = add_xf(red_font_id, red_fill_id)

        fonts.set("count", str(len(fonts.findall(q("font")))))
        fills.set("count", str(len(fills.findall(q("fill")))))
        xfs.set("count", str(len(xfs.findall(q("xf")))))
        return _serialize(root, NS_MAIN), {"bold": bold_xf, "hl": red_xf}
    except Exception:
        return None, {}


def append_sheet(path, name, rows, highlight=None, header_bold=False,
                 widths=None):
    """在现有工作簿末尾追加一张纯文本工作表（用于「合并报告」）。

    只改 workbook.xml / rels / [Content_Types].xml / styles.xml 几个小文件，
    原有工作表的内容与格式完全不动。

    highlight：需要在报告里"标红"的行下标集合（0 起，含表头行 0）；
    header_bold：首行加粗；widths：各列列宽（字符数）。
    样式表缺失时自动退回无样式写法，不影响报告本身。
    """
    highlight = set(highlight or ())
    book = Book(path)
    try:
        names = book.sheet_names()
        safe = _safe_sheet_name(name, names)

        sheet_no = 1
        while ("xl/worksheets/sheet%d.xml" % sheet_no) in book.namelist:
            sheet_no += 1
        new_part = "xl/worksheets/sheet%d.xml" % sheet_no

        rels_path = "xl/_rels/workbook.xml.rels"
        if rels_path in book.namelist:
            rels_root = ET.fromstring(book.zf.read(rels_path))
        else:
            rels_root = ET.Element("{%s}Relationships" % NS_PKGREL)
        used = set(r.get("Id") for r in rels_root)
        n = 1
        while ("rId%d" % n) in used:
            n += 1
        rid = "rId%d" % n
        ET.SubElement(rels_root, "{%s}Relationship" % NS_PKGREL,
                      {"Id": rid, "Type": _REL_WORKSHEET, "Target": "worksheets/sheet%d.xml" % sheet_no})

        wb_root = ET.fromstring(book.zf.read("xl/workbook.xml"))
        sheets = wb_root.find(_q("sheets"))
        if sheets is None:
            sheets = ET.SubElement(wb_root, _q("sheets"))
        max_id = 0
        for sh in sheets.findall(_q("sheet")):
            try:
                max_id = max(max_id, int(sh.get("sheetId") or 0))
            except ValueError:
                pass
        ET.SubElement(sheets, _q("sheet"),
                      {"name": safe, "sheetId": str(max_id + 1),
                       "{%s}id" % NS_REL: rid})

        ct_path = "[Content_Types].xml"
        ct_root = ET.fromstring(book.zf.read(ct_path))
        ET.SubElement(ct_root, "{%s}Override" % NS_CT,
                      {"PartName": "/" + new_part, "ContentType": _CT_WORKSHEET})

        replacements = {
            rels_path: _serialize(rels_root, NS_PKGREL),
            "xl/workbook.xml": _serialize(wb_root, NS_MAIN),
            ct_path: _serialize(ct_root, NS_CT),
        }
        # 需要加样式时，往 styles.xml 里追加“加粗”和“标红”两个单元格样式
        cell_styles = {}
        if (highlight or header_bold) and "xl/styles.xml" in book.namelist:
            new_styles, idx = _add_report_styles(book.zf.read("xl/styles.xml"))
            if new_styles is not None:
                replacements["xl/styles.xml"] = new_styles
                if header_bold and "bold" in idx:
                    cell_styles[0] = idx["bold"]
                if "hl" in idx:
                    for r in highlight:
                        cell_styles[r] = idx["hl"]

        tmp = path + ".part"
        try:
            with zipfile.ZipFile(path) as zin, \
                    zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    zout.writestr(item, replacements.get(item.filename, zin.read(item.filename)))
                zout.writestr(new_part, _sheet_xml(rows, cell_styles, widths))
            shutil.move(tmp, path)
        except Exception:
            _remove_quietly(tmp)
            raise
        return safe
    finally:
        book.close()


# ---------------------------------------------------------------- 拆表：按行子集另存
# 工作表里这些元素引用了“整表范围”或外部部件，行号一变就可能指向不存在的行，
# 拆表时整块丢掉，并在报告里说明。
_SUBSET_DROP = ("drawing", "legacyDrawing", "legacyDrawingHF", "picture",
                "oleObjects", "controls", "conditionalFormatting",
                "dataValidations", "hyperlinks", "tableParts", "extLst",
                "phoneticPr", "ignoredErrors")


def check_cache(sv,name):
    for r,c in sorted(sv.formulas):
        if not str(sv.get(r,c)).strip():
            raise XlsxError("%s %s 公式无可用结果，请用 Excel/WPS 重算并保存，或粘贴为值后再处理。"%(name,cell_ref(r,c)))

def write_subset(base_path, out_path, sheet_name, keep_rows, head_rows=(),
                 drop_formulas=True, fills=None):
    """把 base 的某张表按“行子集”另存为新文件，样式/列宽原样保留。

    keep_rows：要保留的数据行（0 起，升序、无重复）。
    head_rows：数据行前面固定保留的行（表头上方的说明行 + 表头行）。
    drop_formulas：True 时把公式去掉、只留 Excel 存过的计算结果（值）。
                   默认去掉，因为拆完行号变了，跨行引用会算错。
    fills：{(旧行号, 列号): (文本, 是否数字)} —— 合并单元格被拆开后，
           把合并锚点的值补到原来空白的格子里（否则拆出来的表会丢半截信息）。

    返回 (新行号映射 {旧:新}, 丢掉的合并单元格数, 改成值的公式数)
    """
    if os.path.abspath(base_path) == os.path.abspath(out_path):
        raise XlsxError("不允许覆盖原始表格。")
    book = Book(base_path)
    try:
        if book.foreign:
            raise XlsxError("只能拆分真正的 .xlsx 文件。")
        target = book.sheet_targets.get(sheet_name)
        if not target:
            raise XlsxError("「%s」里没有名为「%s」的工作表。"
                            % (os.path.basename(base_path), sheet_name))
        root = ET.fromstring(book.zf.read(target))
        data = root.find(_q("sheetData"))
        if data is None:
            raise XlsxError("这张工作表是空的，没有可拆分的数据。")

        head = list(head_rows)
        data_rows = [r for r in keep_rows if r not in set(head)]
        want = head + data_rows
        mapping = dict((old, new) for new, old in enumerate(want))
        keep_set = set(mapping)

        per_row_fills = {}
        for (fr, fc), item in (fills or {}).items():
            if fr in keep_set:
                per_row_fills.setdefault(fr, {})[fc] = item

        kept_rows = []
        n_formula = 0
        for row_el in data.findall(_q("row")):
            try:
                old = int(row_el.get("r")) - 1
            except (TypeError, ValueError):
                continue
            if old not in keep_set:
                continue
            new = mapping[old]
            row_el.set("r", str(new + 1))
            row_el.attrib.pop("spans", None)
            have = {}
            for c in list(row_el.findall(_q("c"))):
                pos = parse_ref(c.get("r") or "")
                if not pos:
                    row_el.remove(c)
                    continue
                c.set("r", cell_ref(new, pos[1]))
                have[pos[1]] = c
                f = c.find(_q("f"))
                if f is not None and drop_formulas:
                    n_formula += 1
                    if c.find(_q("v")) is None:
                        row_el.remove(c)       # 没存过结果的公式，拆出来只能空着
                    else:
                        c.remove(f)            # 留 Excel 存过的计算值
            for fc, (text, num) in sorted(per_row_fills.get(old, {}).items()):
                c = have.get(fc)
                if c is None:
                    c = ET.SubElement(row_el, _q("c"))
                    c.set("r", cell_ref(new, fc))
                else:
                    for child in list(c):
                        c.remove(child)
                    c.attrib.pop("t", None)
                if num:
                    v = ET.SubElement(c, _q("v"))
                    v.text = str(text)
                else:
                    c.set("t", "inlineStr")
                    is_el = ET.SubElement(c, _q("is"))
                    t = ET.SubElement(is_el, _q("t"))
                    t.text = str(text)
            kept_rows.append(row_el)
        data[:] = kept_rows

        # 合并单元格：只保留“整块都在”并且新行号仍然连续的
        mc = root.find(_q("mergeCells"))
        dropped = 0
        if mc is not None:
            keep_merges = []
            for m in mc.findall(_q("mergeCell")):
                ref = (m.get("ref") or "").upper()
                if ":" not in ref:
                    continue
                pa, pb = parse_ref(ref.split(":", 1)[0]), parse_ref(ref.split(":", 1)[1])
                if not pa or not pb:
                    continue
                r1, c1 = min(pa[0], pb[0]), min(pa[1], pb[1])
                r2, c2 = max(pa[0], pb[0]), max(pa[1], pb[1])
                if (all(r in mapping for r in range(r1, r2 + 1)) and
                        mapping[r2] - mapping[r1] == r2 - r1):
                    m.set("ref", "%s:%s" % (cell_ref(mapping[r1], c1),
                                            cell_ref(mapping[r2], c2)))
                    keep_merges.append(m)
                else:
                    dropped += 1
                    mc.remove(m)
            mc.set("count", str(len(keep_merges)))
            if not keep_merges:
                root.remove(mc)

        for tag in _SUBSET_DROP:
            for el in root.findall(_q(tag)):
                root.remove(el)

        # 重算 dimension（原来停在整表范围，会让部分软件显示不全）
        width = 0
        for row_el in data.findall(_q("row")):
            for c in row_el.findall(_q("c")):
                pos = parse_ref(c.get("r"))
                if pos:
                    width = max(width, pos[1] + 1)
        dim = root.find(_q("dimension"))
        if dim is None:
            dim = ET.Element(_q("dimension"))
            root.insert(0, dim)
        dim.set("ref", "A1:%s" % cell_ref(max(len(want) - 1, 0), max(width - 1, 0)))

        # Rebuild with only the selected rows and no unrelated package parts.
        from openpyxl import Workbook
        from openpyxl.utils.datetime import MAC_EPOCH
        import io
        blank=Workbook()
        blank.active.title=sheet_name
        prop=ET.fromstring(book.zf.read(book.workbook_path)).find(_q("workbookPr"))
        if prop is not None and prop.get("date1904") in ("1","true"): blank.epoch=MAC_EPOCH
        buf=io.BytesIO()
        blank.save(buf)
        for child in list(root):
            if child.tag not in [_q(k) for k in ("dimension","sheetFormatPr","cols","sheetData","mergeCells","pageMargins")]:
                root.remove(child)
        for cell in data.iter(_q("c")):
            if cell.get("t")=="s":
                value=book._cell_value(cell)[0]
                for sub in list(cell): cell.remove(sub)
                cell.set("t","inlineStr")
                txt=ET.SubElement(ET.SubElement(cell,_q("is")),_q("t"))
                txt.set("{http://www.w3.org/XML/1998/namespace}space","preserve")
                txt.text=value
        new_xml = _serialize(root, NS_MAIN)
        tmp = out_path + ".part"
        try:
            with zipfile.ZipFile(buf) as zin, zipfile.ZipFile(tmp,"w",zipfile.ZIP_DEFLATED) as zout:
                for n in zin.namelist():
                    if n=="xl/worksheets/sheet1.xml": content=new_xml
                    elif n in ("xl/styles.xml","xl/theme/theme1.xml") and n in book.namelist: content=book.zf.read(n)
                    else: content=zin.read(n)
                    zout.writestr(n,content)
            shutil.move(tmp, out_path)
        except Exception:
            _remove_quietly(tmp)
            raise
        return mapping, dropped, n_formula
    finally:
        book.close()


# ---------------------------------------------------------------- 在表末尾追加行
def _num_text(v):
    """把数字写进 <v> 需要的文本形式。"""
    if isinstance(v, bool):
        return "1" if v else "0"
    if isinstance(v, int):
        return str(v)
    return "%.15g" % float(v)


def _cell_has_value(c):
    if c.find(_q("f")) is not None:
        return True
    if (c.get("t") or "") == "inlineStr":
        is_el = c.find(_q("is"))
        return is_el is not None and bool("".join(is_el.itertext()).strip())
    v = c.find(_q("v"))
    return v is not None and bool((v.text or "").strip())


def _row_has_value(row_el):
    return row_el is not None and any(
        _cell_has_value(c) for c in row_el.findall(_q("c")))


def _row_index(row_el):
    try:
        return int(row_el.get("r")) - 1
    except (TypeError, ValueError):
        return None


def _insert_row(data, r):
    """按行号顺序插一个空 <row>，避免 sheetData 里出现重复或乱序的 row。"""
    row = ET.Element(_q("row"))
    row.set("r", str(r + 1))
    if not len(data) or (_row_index(data[-1]) is not None and _row_index(data[-1]) < r):
        data.append(row)
        return row
    idx = len(data)
    for i, child in enumerate(list(data)):
        if child.tag == _q("row"):
            cr = _row_index(child)
            if cr is not None and cr > r:
                idx = i
                break
    data.insert(idx, row)
    return row


def _template_row(row_els, r):
    """r 上面最近的一行：新行照它的格式铺边框、底纹。"""
    for rr in range(r - 1, -1, -1):
        tpl = row_els.get(rr)
        if tpl is not None:
            return tpl
    return None


def _style_at(row_el, c):
    if row_el is None:
        return None
    for cell in row_el.findall(_q("c")):
        pos = parse_ref(cell.get("r") or "")
        if pos and pos[1] == c:
            return cell.get("s")
    return None


def _append_sheet(root, job, new_col_width=14):
    """把一批行写进一张工作表，返回统计 dict。

    job：{"sheet", "rows", "header_row", "header_fills", "extra_headers",
          "start_row"}；start_row 为 0 起，None 表示接在表里最后一行后面。
    """
    sheet = job.get("sheet") or "?"
    rows = job.get("rows") or []
    header_row = int(job.get("header_row") or 0)
    header_fills = job.get("header_fills") or {}
    extra_headers = job.get("extra_headers") or {}
    want_start = job.get("start_row")

    data = root.find(_q("sheetData"))
    if data is None:
        raise XlsxError("「%s」这张工作表是空的。" % sheet)

    row_els = {}
    max_row = 0
    for row_el in data.findall(_q("row")):
        r = _row_index(row_el)
        if r is None:
            continue
        row_els[r] = row_el
        max_row = max(max_row, r)

    col_style = {}
    max_col = 0
    for row_el in row_els.values():
        for cell in row_el.findall(_q("c")):
            pos = parse_ref(cell.get("r") or "")
            if not pos:
                continue
            max_col = max(max_col, pos[1])
            if cell.get("s") is not None and pos[1] not in col_style:
                col_style[pos[1]] = cell.get("s")

    def put_value(cell, text, numeric):
        for child in list(cell):
            cell.remove(child)
        if numeric:
            cell.attrib.pop("t", None)
            v = ET.SubElement(cell, _q("v"))
            v.text = _num_text(text)
        else:
            cell.set("t", "inlineStr")
            is_el = ET.SubElement(cell, _q("is"))
            t = ET.SubElement(is_el, _q("t"))
            t.text = str(text)

    def cell_at(row_el, r, c):
        ref = cell_ref(r, c)
        tpl = _template_row(row_els, r)
        insert_at = None
        for i, old in enumerate(row_el.findall(_q("c"))):
            pos = parse_ref(old.get("r") or "")
            if not pos:
                continue
            if pos[1] == c:
                return old
            if pos[1] > c and insert_at is None:
                insert_at = i
        new = ET.Element(_q("c"))
        new.set("r", ref)
        st = _style_at(tpl, c)
        if st is None:
            st = col_style.get(c)
        if st is not None:
            new.set("s", st)
        if insert_at is None:
            row_el.append(new)
        else:
            row_el.insert(insert_at, new)
        return new

    # 1) 补写空表头 + 新增列的表头
    need_head = bool(header_fills) or bool(extra_headers)
    hdr_row = row_els.get(header_row)
    if hdr_row is None and need_head:
        hdr_row = _insert_row(data, header_row)
        row_els[header_row] = hdr_row
        max_row = max(max_row, header_row)
    for mapping in (header_fills, extra_headers):
        for c, item in mapping.items():
            text, num = item[0], item[1]
            if text is None or str(text) == "":
                continue
            put_value(cell_at(hdr_row, header_row, c), text, num)
            max_col = max(max_col, c)

    # 2) 从 start 行开始写；目标行已存在就复用（保留格式），没有就照上一行补
    explicit = want_start is not None
    start = max_row + 1 if not explicit else max(0, int(want_start))
    overwritten = []
    for i, values in enumerate(rows):
        r = start + i
        row_el = row_els.get(r)
        if row_el is None:
            row_el = _insert_row(data, r)
            row_els[r] = row_el
            tpl = _template_row(row_els, r)
            if tpl is not None:
                for k, v in tpl.attrib.items():
                    if k not in ("r", "spans"):
                        row_el.set(k, v)
                for cell in tpl.findall(_q("c")):
                    pos = parse_ref(cell.get("r") or "")
                    if not pos:
                        continue
                    nc = ET.SubElement(row_el, _q("c"))
                    nc.set("r", cell_ref(r, pos[1]))
                    if cell.get("s") is not None:
                        nc.set("s", cell.get("s"))
        elif _row_has_value(row_el):
            raise XlsxError("第 %d 行已有内容，已停止追加。请清空起始行以追加到表尾。"%(r+1))
        for c in sorted(values):
            text, num = values[c]
            if text is None or (isinstance(text, str) and text == ""):
                continue
            put_value(cell_at(row_el, r, c), text, num)
            max_col = max(max_col, c)

    # 3) 新增列给个列宽（已有列宽定义的不重复加）
    if extra_headers:
        cols_el = root.find(_q("cols"))
        if cols_el is None:
            cols_el = ET.Element(_q("cols"))
            root.insert(list(root).index(data), cols_el)
        covered = set()
        for col in cols_el.findall(_q("col")):
            try:
                lo = int(col.get("min") or 1) - 1
                hi = int(col.get("max") or col.get("min") or 1) - 1
            except (TypeError, ValueError):
                continue
            covered.update(range(lo, hi + 1))
        for c in sorted(extra_headers):
            if c in covered:
                continue
            col = ET.SubElement(cols_el, _q("col"))
            col.set("min", str(c + 1))
            col.set("max", str(c + 1))
            col.set("width", str(new_col_width))
            col.set("customWidth", "1")

    # 4) 重算 dimension，否则有的软件只显示前几列
    last = max(max_row, start + len(rows) - 1, header_row)
    dim = root.find(_q("dimension"))
    if dim is None:
        dim = ET.Element(_q("dimension"))
        root.insert(0, dim)
    dim.set("ref", "A1:%s" % cell_ref(max(last, 0), max(max_col, 0)))

    return {"sheet": sheet, "start_row": start + 1, "rows_added": len(rows),
            "new_cols": len(extra_headers), "overwritten": overwritten}


def append_sheets(base_path, out_path, jobs, new_col_width=14):
    """一次给一个工作簿里的多张工作表追加行，只重写一遍 zip。

    jobs：每张表一个 dict，见 _append_sheet。
    返回每张表的统计 list（start_row 为 1 起）。
    """
    if os.path.abspath(base_path) == os.path.abspath(out_path):
        raise XlsxError("不允许覆盖原始表格。")
    if not jobs:
        raise XlsxError("没有要追加的内容。")
    book = Book(base_path)
    try:
        if book.foreign:
            raise XlsxError("只能在真正的 .xlsx 文件上做纵向追加。")
        patches = {}
        results = []
        for job in jobs:
            sheet = job.get("sheet")
            target = book.sheet_targets.get(sheet)
            if not target:
                raise XlsxError("「%s」里没有名为「%s」的工作表。"
                                % (os.path.basename(base_path), sheet))
            if target in patches:
                raise XlsxError("同一张工作表「%s」被安排了两次追加。" % sheet)
            root = ET.fromstring(book.zf.read(target))
            results.append(_append_sheet(root, job, new_col_width))
            patches[target] = _serialize(root, NS_MAIN)
    finally:
        book.close()

    tmp = out_path + ".part"
    try:
        with zipfile.ZipFile(book.path) as zin, \
                zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                if item.filename in patches:
                    zout.writestr(item, patches[item.filename])
                else:
                    zout.writestr(item, zin.read(item.filename))
        shutil.move(tmp, out_path)
    except Exception:
        _remove_quietly(tmp)
        raise
    return results


def append_rows(base_path, out_path, sheet_name, rows, header_row=0,
                header_fills=None, extra_headers=None, new_col_width=14,
                start_row=None):
    """把若干行数据追加到 base 某张表的末尾（原表的其他内容与格式不动）。

    rows：[{列号: (文本, 是否数字)}]，列号 0 起；缺失的列留空。
    header_row：表头所在行（0 起）——补写空表头时用。
    header_fills：{列号: (文本, 是否数字)}，补写主表里空着的表头。
    extra_headers：{列号: (文本, 是否数字)}，新增列的表头。
    start_row：从第几行开始写（0 起）；None=接在表里最后一行后面。
    返回 (起始行号 1 起, 追加行数, 新增列数)。
    """
    res = append_sheets(base_path, out_path, [{
        "sheet": sheet_name, "rows": rows, "header_row": header_row,
        "header_fills": header_fills, "extra_headers": extra_headers,
        "start_row": start_row}], new_col_width=new_col_width)[0]
    return res["start_row"], res["rows_added"], res["new_cols"]


# ---------------------------------------------------------------- 从零建一个工作簿
_CT_MIN = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
    '<Default Extension="xml" ContentType="application/xml"/>'
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
    '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
    '</Types>')

_RELS_MIN = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
    '</Relationships>')

_WB_RELS_MIN = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
    '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
    '</Relationships>')

_WB_MIN = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
    '<sheets><sheet name="%s" sheetId="1" r:id="rId1"/></sheets></workbook>')

_STYLES_MIN = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
    '<fonts count="2"><font><sz val="11"/><name val="宋体"/></font>'
    '<font><b/><sz val="11"/><name val="宋体"/></font></fonts>'
    '<fills count="2"><fill><patternFill patternType="none"/></fill>'
    '<fill><patternFill patternType="gray125"/></fill></fills>'
    '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
    '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
    '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/></cellXfs>'
    '<cellStyles count="1"><cellStyle name="常规" xfId="0" builtinId="0"/></cellStyles>'
    '</styleSheet>')


def _xml_escape(text):
    return (str(text).replace("&", "&amp;").replace("<", "&lt;")
            .replace(">", "&gt;").replace('"', "&quot;"))


def new_workbook(path, sheet_name, rows, widths=None, bold_header=True):
    """新建一个只有一张表的 .xlsx（纯文本值、表头可加粗）。"""
    safe = _xml_escape(_safe_sheet_name(sheet_name, []))
    styles = {0: "1"} if (bold_header and rows) else None
    sheet = _sheet_xml(rows, styles, widths)
    tmp = path + ".part"
    try:
        with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", _CT_MIN)
            z.writestr("_rels/.rels", _RELS_MIN)
            z.writestr("xl/workbook.xml", _WB_MIN % safe)
            z.writestr("xl/_rels/workbook.xml.rels", _WB_RELS_MIN)
            z.writestr("xl/styles.xml", _STYLES_MIN)
            z.writestr("xl/worksheets/sheet1.xml", sheet)
        shutil.move(tmp, path)
    except Exception:
        _remove_quietly(tmp)
        raise
    return path
