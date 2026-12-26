"""Excel 合并工具 —— 浏览器界面。

不需要 python3-tk / tkinter：只用 Python 标准库起一个默认监听 127.0.0.1 的
本地网页，用系统自带浏览器操作。文件始终留在本机，结果直接下载。

用法：
    python3 merge_web.py                # 起服务并自动打开浏览器
    python3 merge_web.py --port 8899    # 指定端口
    python3 merge_web.py --no-browser   # 只起服务，自己开浏览器
"""

import argparse
import atexit
import json
import os
import re
import shutil
import subprocess
import tempfile
import threading
import time
import traceback
import uuid
import webbrowser
import zipfile
from http.server import BaseHTTPRequestHandler
try:
    from http.server import ThreadingHTTPServer          # Python 3.7+
except ImportError:                                       # Python 3.5 / 3.6
    from http.server import HTTPServer
    from socketserver import ThreadingMixIn

    class ThreadingHTTPServer(ThreadingMixIn, HTTPServer):
        """3.7 以下没有现成的，自己拼一个（每请求一线程）。"""
        daemon_threads = True
        allow_reuse_address = True

import merge_core
import append_core
import split_core
import xlcompat
import xlsxrw

APP_NAME = "Excel 合并工具"
APP_VER = "2.7.2"

def _make_temp_root():
    """挑一个能用的临时目录。

    正常情况用系统临时目录；某些环境（只读 /tmp、受限沙箱）建不了，
    就退到程序目录下的 .web-tmp，绝不因为“没地方放临时文件”而启动失败。
    """
    env = os.environ.get("EMS_TMPDIR")
    if env:
        try:
            if not os.path.isdir(env):
                os.makedirs(env)
            return tempfile.mkdtemp(prefix="excel-merge-web-", dir=env)
        except Exception:
            pass
    try:
        return tempfile.mkdtemp(prefix="excel-merge-web-")
    except Exception:
        pass
    d = os.path.join(os.path.dirname(os.path.abspath(__file__)), ".web-tmp")
    os.makedirs(d, exist_ok=True)
    return tempfile.mkdtemp(prefix="excel-merge-web-", dir=d)


TEMP_ROOT = _make_temp_root()
DEBUG = os.environ.get("EMS_DEBUG") == "1"
RESULTS = {}                      # token -> (路径, 下载文件名)
RESULTS_LOCK = threading.Lock()


@atexit.register
def _cleanup():
    shutil.rmtree(TEMP_ROOT, ignore_errors=True)


# ------------------------------------------------------------------ 小工具
def safe_name(name):
    name = str(name or "").replace("\\", "/").split("/")[-1].strip()
    name = re.sub(r'[<>:"|?*\x00-\x1f]', "_", name)
    return name or "file.xlsx"


def _make_workdir():
    """为一次合并请求建独立工作目录；临时目录写不进去就退到程序目录。"""
    name = "run_" + uuid.uuid4().hex[:10]
    try:
        d = os.path.join(TEMP_ROOT, name)
        os.makedirs(d)
        return d
    except OSError:
        d = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                         ".web-tmp", name)
        os.makedirs(d, exist_ok=True)
        return d


def save_upload(data, filename, sub=""):
    name = "%s_%s" % (uuid.uuid4().hex[:8], safe_name(filename))
    d = os.path.join(TEMP_ROOT, sub) if sub else TEMP_ROOT
    try:
        if not os.path.isdir(d):
            os.makedirs(d)
        path = os.path.join(d, name)
        with open(path, "wb") as fh:
            fh.write(data)
        return path
    except OSError:
        # 临时目录不可写：退到程序目录下的 .web-tmp（自制“兜底盘”）
        alt = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           ".web-tmp", sub)
        os.makedirs(alt, exist_ok=True)
        path = os.path.join(alt, name)
        with open(path, "wb") as fh:
            fh.write(data)
        return path


def parse_multipart(body, ctype):
    """极简 multipart/form-data 解析：返回 (字段字典, [(字段名, 文件名, 字节)])"""
    m = re.search(r'boundary="?([^";]+)"?', ctype or "")
    if not m:
        raise ValueError("不是 multipart 表单。")
    boundary = ("--" + m.group(1)).encode("latin-1")
    fields, files = {}, []
    for chunk in body.split(boundary):
        if not chunk or chunk.startswith(b"--"):
            continue
        chunk = chunk.lstrip(b"\r\n")
        head, sep, data = chunk.partition(b"\r\n\r\n")
        if not sep:
            continue
        if data.endswith(b"\r\n"):
            data = data[:-2]
        text = head.decode("utf-8", "replace")
        name = _cd(text, "name")
        fname = _cd(text, "filename")
        if fname is None:
            fields[name or ""] = data.decode("utf-8", "replace")
        else:
            files.append((name or "", fname, data))
    return fields, files


def _cd(head, key):
    m = re.search(r'%s="([^"]*)"' % key, head)
    return m.group(1) if m else None


def _hex_to_bytes(s):
    return bytes(bytearray(int(s[i:i + 2], 16) for i in range(0, len(s), 2)))


# ------------------------------------------------------------------ 业务
def guess_header(sv):
    """Pick a likely header when the browser does not supply a row."""
    best, score = 1, -1
    for index, row in enumerate(sv.rows[:12]):
        cells = [merge_core.norm(value) for value in row]
        cells = [value for value in cells if value]
        labels = [v for v in cells if not re.fullmatch(r'[+-]?[0-9.,/% -]+', v)]
        weight = 2 * len(cells) + len(set(labels)) - index
        if len(cells) >= 2 and len(labels) == len(cells):
            weight += 4
        if weight > score:
            best, score = index+1, weight
    return best

def api_inspect(files, fields):
    base = [f for f in files if f[0] == "base"]
    if not base:
        return {"ok": False, "error": "没有收到原始表格。"}
    _, fname, data = base[0]
    path = save_upload(data, fname, "inspect")
    book = None
    try:
        book = xlsxrw.Book(path)
        if getattr(book, "foreign", False):
            return {"ok": False, "error":
                    "「%s」是网页/XML 型表格，只能当来源用，不能当原始表格。\n"
                    "请用 WPS 或 Excel 打开它，另存为「Excel 工作簿(*.xlsx)」"
                    "后再选成原始表格。" % safe_name(fname)}
        names = book.sheet_names()
        sheet = fields.get("sheet") or names[0]
        if sheet not in names:
            sheet = names[0]
        try:
            hdr = int(fields.get("header_row") or 1)
        except ValueError:
            hdr = 1
        hdr = max(1, hdr)
        sv = book.read_sheet(sheet)
        if not (fields.get("header_row") or "").strip() and \
                str(fields.get("auto_header") or "") == "1":
            hdr = guess_header(sv)
        h = min(hdr - 1, max(0, len(sv.rows) - 1))
        headers = []
        for c in range(sv.width()):
            name = merge_core.norm(sv.get(h, c))
            headers.append({"index": c,
                            "letter": xlsxrw.index_to_col(c),
                            "name": name})
        return {"ok": True, "file": safe_name(fname), "sheets": names,
                "sheet": sheet, "header_row": hdr,
                "rows": len(sv.rows), "cols": sv.width(), "headers": headers}
    finally:
        if book is not None:
            try:
                book.close()
            except Exception:
                pass
        try:
            os.remove(path)
        except OSError:
            pass


def api_merge(files, fields):
    base = [f for f in files if f[0] == "base"]
    srcs = [f for f in files if f[0] == "src"]
    if not base:
        return {"ok": False, "kind": "error", "error": "请先选择原始表格。"}
    if not srcs:
        return {"ok": False, "kind": "error", "error": "请至少添加一份要取数的表格。"}

    try:
        opts = _build_opts(fields)
    except ValueError as e:
        return {"ok": False, "kind": "error", "error": str(e)}

    work = _make_workdir()
    base_path = save_upload(base[0][2], base[0][1], os.path.basename(work))
    src_paths = [save_upload(d, n, os.path.basename(work)) for (_, n, d) in srcs]

    an = merge_core.analyze(base_path, src_paths, **opts)
    if not an.ok:
        return {"ok": False, "kind": "conflict",
                "conflicts": [cf.as_row() for cf in an.conflicts],
                "diff": sum(1 for c in an.conflicts if c.kind == "diff"),
                "same": sum(1 for c in an.conflicts if c.kind == "same")}
    if not an.sheets:
        return {"ok": False, "kind": "empty",
                "error": "\n".join(an.warnings) or "没有可合并的数据。"}

    out = merge_core.commit(an, out_dir=work)
    token = uuid.uuid4().hex
    with RESULTS_LOCK:
        RESULTS[token] = (out, os.path.basename(out))
    return {"ok": True, "token": token, "out": os.path.basename(out),
            "filled": an.total_filled(),
            "overwritten": an.total_overwritten(),
            "warnings": an.warnings[:8],
            "plans": [{"name": p.name,
                       "keys": " + ".join(p.key_names),
                       "zone": p.zone.describe(),
                       "fill": "、".join(p.fill_names),
                       "added": "、".join(nm for (_c, nm) in p.added_cols),
                       "rows": p.stats["rows"],
                       "filled": p.stats["filled"],
                       "empty": p.stats["empty"],
                       "overwritten": p.stats.get("overwritten", 0)} for p in an.sheets]}


def _save_named(work, item):
    # 落盘并尽量保留原文件名，这样「列内容_原表名.xlsx」里的原表名才是真的
    _kind, fname, data = item
    path = save_upload(data, fname, os.path.basename(work))
    want = os.path.join(work, safe_name(fname))
    if os.path.abspath(want) != os.path.abspath(path):
        try:
            if os.path.exists(want):
                os.remove(want)
            os.replace(path, want)
            path = want
        except OSError:
            pass
    return path


def _upload_to_work(files, kind):
    # 把上传的文件落到本次任务目录，返回 (workdir, path)
    work = _make_workdir()
    item = [f for f in files if f[0] == kind][0]
    return work, _save_named(work, item)


def _register_file(path, fname):
    token = uuid.uuid4().hex
    with RESULTS_LOCK:
        RESULTS[token] = (path, fname)
    return token


def api_split(files, fields):
    # 按某一列把一个表拆成一批文件，结果打包成 zip
    if not [f for f in files if f[0] == "base"]:
        return {"ok": False, "error": "请先选择要拆分的表格。"}
    work, base_path = _upload_to_work(files, "base")
    try:
        hdr = int(fields.get("header_row") or 1)
    except (TypeError, ValueError):
        return {"ok": False, "error": "「表头在第几行」要填数字。"}
    out_dir = os.path.join(work, "拆分结果")
    try:
        info = split_core.do_split(
            base_path,
            sheet_name=(fields.get("sheet") or "").strip() or None,
            header_row=max(1, hdr),
            by_col=(fields.get("by_col") or "").strip() or None,
            out_dir=out_dir,
            keep_title=fields.get("keep_title", "1") != "0")
    except (xlsxrw.XlsxError, ValueError) as e:
        return {"ok": False, "error": str(e)}

    zip_path = os.path.join(work, "拆分结果.zip")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in info["files"]:
            zf.write(item["path"], os.path.basename(item["path"]))
        man = info.get("manifest")
        if man and os.path.exists(man):
            zf.write(man, os.path.basename(man))
    token = _register_file(zip_path, "拆分结果.zip")
    return {"ok": True, "token": token, "count": info["count"],
            "data_rows": info["data_rows"], "by": info.get("key_title", ""),
            "sheet": info.get("sheet", ""),
            "files": [it["file"] for it in info["files"]]}


def api_append(files, fields):
    # 把来源表的行纵向接到主表下面
    if not [f for f in files if f[0] == "base"]:
        return {"ok": False, "error": "请先选择主表（要往下接的那张表）。"}
    srcs = [f for f in files if f[0] == "src"]
    if not srcs:
        return {"ok": False, "error": "请至少添加一份要接进来的表格。"}
    work, base_path = _upload_to_work(files, "base")
    src_paths = [_save_named(work, item) for item in srcs]
    try:
        hdr = int(fields.get("header_row") or 1)
    except (TypeError, ValueError):
        return {"ok": False, "error": "「表头在第几行」要填数字。"}
    sheets = None
    raw_sheets = (fields.get("sheets") or "").strip()
    if raw_sheets:
        try:
            parsed = json.loads(raw_sheets)
        except ValueError:
            return {"ok": False, "error": "工作表配置看不懂，请刷新页面再试。"}
        if not isinstance(parsed, list):
            return {"ok": False, "error": "工作表配置看不懂，请刷新页面再试。"}
        sheets = []
        for it in parsed:
            if not isinstance(it, dict):
                continue
            nm = str(it.get("name") or "").strip()
            if not nm:
                continue
            one = {"name": nm}
            if it.get("header_row") not in (None, ""):
                try:
                    one["header_row"] = max(1, int(it.get("header_row")))
                except (TypeError, ValueError):
                    return {"ok": False, "error": "「表头在第几行」要填数字。"}
            if it.get("start_row") not in (None, ""):
                try:
                    one["start_row"] = int(it.get("start_row"))
                except (TypeError, ValueError):
                    return {"ok": False, "error": "「从第几行开始」要填数字。"}
            sheets.append(one)
        if not sheets:
            sheets = None
    start_row = None
    raw_start = (fields.get("start_row") or "").strip()
    if raw_start:
        try:
            start_row = int(raw_start)
        except ValueError:
            return {"ok": False, "error": "「从第几行开始」要填数字。"}
    try:
        info = append_core.do_append(
            base_path, src_paths,
            base_sheet=(fields.get("sheet") or "").strip() or None,
            source_sheet=fields.get("src_sheet") or "*",
            header_row=max(1, hdr),
            out_dir=work,
            start_row=start_row,
            sheets=sheets)
    except (xlsxrw.XlsxError, ValueError) as e:
        return {"ok": False, "error": str(e)}
    token = _register_file(info["out_path"], os.path.basename(info["out_path"]))
    return {"ok": True, "token": token, "out": os.path.basename(info["out_path"]),
            "rows_added": info.get("rows_added", 0),
            "start_row": info.get("start_row", 0),
            "sheets": info.get("sheets", []),
            "new_cols": [nm for (_c, nm) in info.get("new_cols", [])],
            "filled_headers": list(info.get("filled_headers", [])),
            "warnings": list(info.get("warnings", []))[:8]}


def _mark_rgb(name):
    """把“浅黄/浅绿/浅蓝/浅橙”换成 ARGB；认不出就用默认浅黄。"""
    rgb = xlsxrw.MARK_COLOR_RGB.get(name or "")
    if rgb:
        return rgb
    if name and len(name) == 8 and name.upper().startswith("FF"):
        return name.upper()
    return xlsxrw.DEFAULT_MARK_RGB


def _build_opts(fields):
    try:
        hdr = int(fields.get("header_row") or 1)
    except ValueError:
        raise ValueError("「表头在第几行」要填数字。")
    if hdr < 1:
        raise ValueError("「表头在第几行」要从 1 开始数。")
    keys = []
    for part in (fields.get("keys") or "").split(","):
        part = part.strip()
        if part:
            keys.append(int(part))
    rows = [x for x in merge_core.parse_int_list(fields.get("protect_rows", ""))
            if isinstance(x, int)]
    cols = [x for x in merge_core.parse_int_list(fields.get("protect_cols", ""))
            if isinstance(x, int)]
    rects = merge_core.parse_rects(fields.get("protect_rect", ""))
    all_sheets = fields.get("all_sheets") == "1"
    sheets = []
    raw = (fields.get("sheets") or "").strip()
    if raw:
        try:
            parsed = json.loads(raw)
            if isinstance(parsed, list):
                sheets = [str(s) for s in parsed if str(s).strip()]
        except ValueError:
            sheets = [s.strip() for s in raw.split(",") if s.strip()]
    if not sheets and fields.get("sheet"):
        sheets = [fields["sheet"]]
    return dict(
        sheets=sheets or None,
        base_sheet=None if (all_sheets or sheets) else (fields.get("sheet") or None),
        source_sheet=fields.get("src_sheet") or "*",
        key_cols=sorted(keys) or None,
        protect_rows=rows,
        protect_cols=cols,
        protect_rects=rects,
        header_row=hdr,
        fill_untitled=fields.get("fill_untitled", "1") != "0",
        append_cols=fields.get("append_cols", "1") != "0",
        conflict_policy="allow" if fields.get("allow_conflicts") == "1" else "block",
        only_changed=fields.get("only_changed", "1") != "0",
        mark_font=fields.get("mark_font", "0") != "0",
        mark_fill_rgb=(_mark_rgb(fields.get("mark_color"))
                       if fields.get("mark_fill") == "1" else None),
        append_new_keys=fields.get("append_new_keys") == "1",
        pick_cols=_parse_pick(fields.get("pick_cols")),
        mode="all" if all_sheets and not sheets else "single",
        sheet_opts=_parse_sheet_opts(fields.get("sheet_opts")),
    )


def _parse_pick(raw):
    """「只取这几列」：逗号/顿号/分号隔开的列名。"""
    raw = (raw or "").strip()
    if not raw:
        return None
    for ch in ("，", "、", ";", "；", "\n"):
        raw = raw.replace(ch, ",")
    names = []
    for part in raw.split(","):
        part = part.strip()
        if part and part not in names:
            names.append(part)
    return names or None


def _parse_sheet_opts(raw):
    """前端每张表的设置：{"表名": {header_row, key_cols, protect_rows, ...}}。"""
    raw = (raw or "").strip()
    if not raw:
        return None
    try:
        parsed = json.loads(raw)
    except ValueError:
        raise ValueError("每张工作表的设置格式不对。")
    if not isinstance(parsed, dict):
        raise ValueError("每张工作表的设置格式不对。")
    out = {}
    for name, cfg in parsed.items():
        if not isinstance(cfg, dict):
            continue
        item = {}
        try:
            hdr = int(cfg.get("header_row") or 1)
        except (TypeError, ValueError):
            raise ValueError("「%s」的表头行号要填数字。" % name)
        item["header_row"] = max(1, hdr)
        keys = cfg.get("key_cols")
        if isinstance(keys, list) and keys:
            item["key_cols"] = sorted(set(int(k) for k in keys))
        for field, target in (("protect_rows", "protect_rows"),
                              ("protect_cols", "protect_cols")):
            item[target] = [x for x in merge_core.parse_int_list(cfg.get(field, ""))
                            if isinstance(x, int)]
        rect_raw = cfg.get("protect_rect", cfg.get("protect_rects", ""))
        if isinstance(rect_raw, list):
            rect_raw = ",".join(str(x) for x in rect_raw)
        item["protect_rects"] = merge_core.parse_rects(rect_raw or "")
        if cfg.get("fill_untitled") is not None:
            item["fill_untitled"] = bool(cfg.get("fill_untitled"))
        out[str(name)] = item
    return out


# ------------------------------------------------------------------ 服务器
class Handler(BaseHTTPRequestHandler):
    server_version = "ExcelMergeWeb/" + APP_VER
    protocol_version = "HTTP/1.1"

    def log_message(self, fmt, *args):
        pass

    # ---- 响应
    def _send(self, code, body, ctype, extra=None):
        self.send_response(code)
        self.send_header("Content-Type", ctype)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("Cache-Control", "no-store")
        for k, v in (extra or {}).items():
            self.send_header(k, v)
        self.end_headers()
        self.wfile.write(body)

    def _json(self, obj, code=200):
        self._send(code, json.dumps(obj, ensure_ascii=False).encode("utf-8"),
                   "application/json; charset=utf-8")

    # ---- GET
    def do_GET(self):
        path = self.path.split("?")[0]
        if path in ("/", "/index.html"):
            page = PAGE.replace("__VER__", APP_VER)
            self._send(200, page.encode("utf-8"), "text/html; charset=utf-8")
        elif path.startswith("/api/download/"):
            self._download(path[len("/api/download/"):])
        elif path == "/api/help":
            try:
                import help_text
                self._json({"ok": True, "text": help_text.TEXT})
            except Exception as e:
                self._json({"ok": False, "text": "说明读不出来：%s" % e})
        elif path == "/api/debugfile" and DEBUG:
            self._debugfile()
        elif path == "/favicon.ico":
            self._send(204, b"", "image/x-icon")
        else:
            self._json({"ok": False, "error": "找不到这个地址。"}, 404)

    def _download(self, token):
        with RESULTS_LOCK:
            item = RESULTS.get(token)
        if not item:
            self._json({"ok": False, "error": "结果文件已过期。"}, 404)
            return
        path, fname = item
        if not os.path.exists(path):
            self._json({"ok": False, "error": "结果文件已被清理。"}, 404)
            return
        with open(path, "rb") as fh:
            data = fh.read()
        disp = "attachment; filename=\"result.xlsx\"; filename*=UTF-8''%s" % \
            _quote(fname)
        self._send(200, data,
                   "application/vnd.openxmlformats-officedocument."
                   "spreadsheetml.sheet", {"Content-Disposition": disp})

    def _debugfile(self):
        """只在 EMS_DEBUG=1 时开放：给浏览器自测脚本取测试文件用。"""
        from urllib.parse import urlparse, parse_qs
        q = parse_qs(urlparse(self.path).query)
        name = (q.get("name") or [""])[0].replace("\\", "/")
        path = os.path.join(os.path.dirname(os.path.abspath(__file__)),
                            "testdata", name)
        if ".." in name or not os.path.isfile(path):
            self._json({"ok": False, "error": "no such file"}, 404)
            return
        with open(path, "rb") as fh:
            data = fh.read()
        self._send(200, data, "application/octet-stream")

    # ---- POST
    def do_POST(self):
        path = self.path.split("?")[0]
        if path == "/api/quit":
            self._json({"ok": True})
            threading.Thread(target=self.server.shutdown, daemon=True).start()
            return
        try:
            length = int(self.headers.get("Content-Length") or 0)
            body = self.rfile.read(length) if length else b""
            files, fields = [], {}
            ctype = self.headers.get("Content-Type", "")
            if ctype.startswith("multipart/form-data"):
                fields, files = parse_multipart(body, ctype)
            elif body:
                fields = json.loads(body.decode("utf-8"))

            if path == "/api/inspect":
                self._json(api_inspect(files, fields))
            elif path == "/api/help":
                try:
                    import help_text
                    self._json({"ok": True, "text": help_text.TEXT})
                except Exception as e:
                    self._json({"ok": False, "text": "说明读不出来：%s" % e})
            elif path == "/api/split":
                try:
                    self._json(api_split(files, fields))
                except Exception as e:
                    self._json({"ok": False, "error": "程序出错：%s" % e})
            elif path == "/api/append":
                try:
                    self._json(api_append(files, fields))
                except Exception as e:
                    self._json({"ok": False, "error": "程序出错：%s" % e})
            elif path == "/api/merge":
                try:
                    self._json(api_merge(files, fields))
                except (xlsxrw.XlsxError, xlcompat.ConvertError) as e:
                    self._json({"ok": False, "kind": "error", "error": str(e)})
                except Exception as e:            # noqa: BLE001
                    self._json({"ok": False, "kind": "error",
                                "error": "程序出错：%s" % e,
                                "detail": traceback.format_exc()[-1200:]})
            else:
                self._json({"ok": False, "error": "找不到这个地址。"}, 404)
        except BrokenPipeError:
            pass

    def do_HEAD(self):
        self._send(200, b"", "text/html; charset=utf-8")


def _quote(text):
    from urllib.parse import quote
    return quote(text, safe="")


# ------------------------------------------------------------------ 页面
PAGE = r"""<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8">
<title>Excel 合并工具 v__VER__</title>
<meta name="viewport" content="width=device-width, initial-scale=1">
<style>
  * { box-sizing: border-box; }
  body { margin: 0; background: #eef1f6; color: #1c1c1e;
         font: 14px/1.6 "Microsoft YaHei", "Noto Sans CJK SC", "WenQuanYi Micro Hei", sans-serif; }
  .wrap { max-width: 1000px; margin: 0 auto; padding: 22px 18px 60px; }
  .head { display: flex; align-items: flex-start; justify-content: space-between; }
  h1 { font-size: 26px; margin: 0 0 4px; }
  .lead { color: #5a6270; font-size: 13px; margin-bottom: 16px; }
  .card { background: #fff; border: 1px solid #dde1e8; border-radius: 8px;
          padding: 14px 16px 16px; margin-bottom: 14px; }
  .card h2 { font-size: 14px; color: #2b6cdc; margin: 0 0 10px; font-weight: 700; }
  .row { display: flex; flex-wrap: wrap; gap: 10px; align-items: center; }
  .btn { display: inline-block; border: 1px solid #c9d0da; background: #fbfcfd;
         color: #1c1c1e; border-radius: 5px; padding: 7px 16px; font-size: 13px;
         cursor: pointer; user-select: none; }
  .btn:hover { background: #f1f4f9; }
  .btn.primary { background: #2b6cdc; border-color: #2b6cdc; color: #fff; font-weight: 600; }
  .btn.primary:hover { background: #255fc4; }
  .btn.big { font-size: 15px; padding: 10px 26px; }
  .btn[disabled] { background: #cfd5df; border-color: #cfd5df; color: #fff; cursor: default; }
  .btn.ghost { background: #fff; }
  input[type=file] { display: none; }
  .fname { color: #1c1c1e; }
  .muted { color: #6b7280; }
  .info { color: #5a6270; font-size: 12.5px; margin-top: 8px; }
  .list { border: 1px solid #dde1e8; border-radius: 6px; margin-top: 10px;
          min-height: 96px; max-height: 200px; overflow: auto; }
  .list .item { display: flex; justify-content: space-between; align-items: center;
                padding: 5px 10px; border-bottom: 1px solid #f0f2f5; font-size: 13px; }
  .list .item:last-child { border-bottom: none; }
  .list .item .x { color: #b3261e; cursor: pointer; padding: 0 6px; }
  .list .empty { color: #9aa1ad; padding: 30px 12px; text-align: center; font-size: 12.5px; }
  .sheetlist { display: flex; flex-wrap: wrap; gap: 4px 18px; border: 1px solid #dde1e8;
               border-radius: 6px; background: #fbfcfe; padding: 8px 12px;
               min-width: 320px; max-height: 132px; overflow: auto; }
  .sheetitem { font-size: 13px; white-space: nowrap; }
  table.sheets td { vertical-align: middle; }
  table.sheets select.keysel { width: 100%; min-height: 46px; font-size: 12.5px;
                               border: 1px solid #d4d8e0; border-radius: 6px; padding: 2px; }
  table.sheets input[type=number], table.sheets input[type=text] {
      width: 100%; box-sizing: border-box; padding: 5px 7px; font-size: 12.5px;
      border: 1px solid #d4d8e0; border-radius: 6px; }
  .btn.mini { padding: 4px 12px; font-size: 12.5px; }
  details { background: #fff; border: 1px solid #dde1e8; border-radius: 8px;
            padding: 10px 16px; margin-bottom: 14px; }
  summary { cursor: pointer; font-size: 13px; color: #444b57; outline: none; }
  .grid { display: grid; grid-template-columns: 1fr 1fr; gap: 14px 26px; margin-top: 12px; }
  .field label { display: block; font-size: 12.5px; color: #5a6270; margin-bottom: 4px; }
  .field input[type=text], .field input[type=number], select {
      width: 100%; padding: 6px 8px; border: 1px solid #c9d0da; border-radius: 4px;
      font-size: 13px; background: #fff; color: #1c1c1e; }
  .keys { border: 1px solid #c9d0da; border-radius: 4px; max-height: 120px;
          overflow: auto; padding: 4px; background: #fff; }
  .keys label { display: block; padding: 3px 6px; border-radius: 3px; cursor: pointer; font-size: 12.5px; }
  .keys label:hover { background: #f1f4f9; }
  .actions { display: flex; gap: 10px; align-items: center; margin-top: 4px; }
  .status { color: #5a6270; font-size: 12.5px; margin-top: 10px; }
  .result { margin-top: 14px; }
  .ok h2 { color: #1a7431; }
  .bad h2 { color: #b3261e; }
  .stats { font-size: 13px; margin: 8px 0; }
  .warn { background: #fff8e6; border: 1px solid #f1d99b; border-radius: 6px;
          padding: 8px 12px; font-size: 12.5px; color: #6b4e00; margin-top: 10px; white-space: pre-wrap; }
  table { border-collapse: collapse; width: 100%; font-size: 12.5px; }
  th, td { border: 1px solid #dde1e8; padding: 5px 8px; text-align: left; vertical-align: top; }
  th { background: #f6f8fb; font-weight: 600; }
  .tblwrap { max-height: 380px; overflow: auto; margin-top: 10px; }
  .hint { font-size: 12.5px; color: #5a6270; margin-top: 8px; }
  .credit { font-size: 11px; color: #9aa3ad; margin-top: 26px; text-align: right; }
</style>
</head>
<body>
<div class="wrap">
  <div class="head">
    <div>
      <h1>Excel 合并工具</h1>
      <div class="lead">按主键把别人填好的内容搬进原始表格；原来的格式、表头和保护行一概不动，结果另存为新文件。</div>
      <div class="hint" style="margin:-10px 0 16px">文件只在这台电脑上处理，不会上传到任何地方；这个页面只是本机程序的界面。</div>
    </div>
    <button class="btn ghost" onclick="showHelp()" style="margin-right:8px">使用说明</button>
    <button class="btn ghost" onclick="quit()" title="关闭后台程序">退出</button>
  </div>

  <div class="card">
    <h2>第 1 步：选择原始表格（要填写的空表）</h2>
    <div class="row">
      <label class="btn" for="baseInput">选择文件…</label>
      <input id="baseInput" type="file" accept=".xlsx,.xlsm,.xls,.et">
      <span id="baseName" class="fname muted">尚未选择</span>
    </div>
    <div id="baseInfo" class="info" style="display:none"></div>
    <div class="row" id="sheetRow" style="margin-top:10px; display:none">
      <span class="muted" style="font-size:12.5px">合并哪几张工作表（每张可分别设主键和保护区）：</span>
      <button class="btn mini" onclick="pickAll(true)">全选</button>
      <button class="btn mini" onclick="pickAll(false)">全不选</button>
    </div>
    <div id="sheetTable" class="tblwrap" style="display:none"></div>
  </div>

  <div class="card">
    <h2>第 2 步：添加要取数的表格（可多选）</h2>
    <div class="row">
      <label class="btn" for="srcInput">添加文件…</label>
      <input id="srcInput" type="file" multiple accept=".xlsx,.xlsm,.xls,.et">
      <button class="btn" onclick="clearSrc()">清空</button>
      <span class="muted" style="font-size:12.5px; margin-left:8px">来源用哪张工作表：</span>
      <select id="srcSheetSel" style="width:auto; min-width:190px">
        <option value="*">与原始表格同名（推荐）</option>
      </select>
    </div>
    <div class="info">把每个人交回来的表格都加进来。同一格被两个人填了不同内容时，程序会停下来告诉你问题在哪里。</div>
    <div id="srcList" class="list"><div class="empty">还没有添加表格</div></div>
  </div>

  <div class="hint" style="margin:10px 0 0">
    每张工作表可以有自己的主键和保护区（表头行以上的行不会写入；保护行 / 保护列 / 区域里的格子一律不写入；主键列永远受保护）。
    主键列留空表示按第一列。
  </div>

  <div class="actions">
    <button id="runBtn" class="btn primary big" onclick="doMerge()">开始合并</button>
    <span id="status" class="status"></span>
  </div>

  <div class="hint" style="margin:8px 0 0">
    <label><input type="checkbox" id="appendCols" checked> 来源表里多出来的列（主表没有的），一起加到原始表格右边</label>
  </div>
  <div class="hint" style="margin:6px 0 0">
    <label><input type="checkbox" id="onlyChanged" checked>
      只更新与主表不一致的格（值一样就跳过；取消勾选则照着来源全写）</label>
  </div>
  <div class="hint" style="margin:6px 0 0">
    <label>把修正过的格子标出来：
      <label><input type="checkbox" id="markFont"> 字体变红</label>
      <label style="margin-left:10px"><input type="checkbox" id="markFill"> 单元格底色</label>
      <select id="markColor" style="width:auto" disabled>
        <option value="浅黄" selected>浅黄</option>
        <option value="浅绿">浅绿</option>
        <option value="浅蓝">浅蓝</option>
        <option value="浅橙">浅橙</option>
      </select></label>
  </div>
  <div class="hint" style="margin:6px 0 0">
    <label><input type="checkbox" id="appendNewKeys">
      被取数表里有、主表没有的主键：把这一行接到表尾</label>
  </div>
  <div class="hint" style="margin:6px 0 0">
    只取这几列（填来源表的列名，逗号隔开；留空 = 按常规合并）：
    <input id="pickCols" type="text" placeholder="如：联系人,备注"
           style="width:auto; min-width:320px">
    <span class="muted" style="font-size:12px">填了就只把这几列追加到原始表格最右边，主表原有的列一个字都不动。</span>
  </div>

  <div class="tile">
    <div class="tilehead">
      <button class="btn" onclick="exportCfg()">导出配置</button>
      <button class="btn" onclick="importCfgClick()">导入配置</button>
      <input id="cfgFile" type="file" accept=".json" style="display:none">
      <span class="muted" style="font-size:12px">把每张表的主键、表头行、保护区以及各个开关存成一个 .json，下次一键载入。</span>
    </div>
  </div>

  <div id="helpBox" style="display:none; position:fixed; inset:0; background:rgba(0,0,0,.35); z-index:50">
    <div style="background:#fff; max-width:860px; margin:4vh auto; border-radius:10px; padding:16px 18px;
                max-height:90vh; box-shadow:0 10px 40px rgba(0,0,0,.25)">
      <div style="display:flex; align-items:center; margin-bottom:8px">
        <b style="font-size:16px">使用说明</b>
        <span style="flex:1"></span>
        <button class="btn" onclick="hideHelp()">关闭</button>
      </div>
      <pre id="helpText" style="white-space:pre-wrap; font-size:13px; line-height:1.7;
           font-family: inherit; margin:0; max-height:76vh; overflow:auto"></pre>
    </div>
  </div>

  <div id="result"></div>

  <div class="card">
    <h2>工具一：按一列拆成一批文件（下发用）</h2>
    <div class="row">
      <label class="btn" for="splitInput">选择要拆的表…</label>
      <input id="splitInput" type="file" accept=".xlsx,.xlsm" style="display:none">
      <span id="splitName" class="muted">尚未选择</span>
    </div>
    <div class="row" style="margin-top:8px">
      <span class="muted" style="font-size:12.5px">用哪张工作表：</span>
      <select id="splitSheet" style="width:auto; min-width:170px"><option value="">（先选表）</option></select>
      <span class="muted" style="font-size:12.5px; margin-left:10px">按哪一列拆：</span>
      <select id="splitBy" style="width:auto; min-width:190px"><option value="">（先选表）</option></select>
      <span class="muted" style="font-size:12.5px; margin-left:10px">表头在第几行：</span>
      <input id="splitHdr" type="number" min="1" value="1" style="width:64px">
      <label style="font-size:12.5px; margin-left:10px">
        <input type="checkbox" id="splitKeep" checked> 保留表头上方的说明行</label>
      <button class="btn primary" onclick="doSplit()">开始拆分</button>
    </div>
    <div class="info">拆出来的文件名是「列内容_原表名.xlsx」，另外多一个「下发清单.xlsx」。结果打包成一个 zip 下载。</div>
    <div id="splitResult"></div>
  </div>

  <div class="card">
    <h2>工具二：把别人的表接到这张表下面（纵向追加）</h2>
    <div class="row">
      <label class="btn" for="appBaseInput">选择主表…</label>
      <input id="appBaseInput" type="file" accept=".xlsx,.xlsm" style="display:none">
      <span id="appBaseName" class="muted">尚未选择</span>
    </div>
    <div class="row" style="margin-top:8px">
      <label class="btn" for="appSrcInput">添加要接进来的表…</label>
      <input id="appSrcInput" type="file" accept=".xlsx,.xlsm" multiple style="display:none">
      <button class="btn" onclick="clearAppSrc()">清空</button>
      <span class="muted" style="font-size:12.5px; margin-left:10px">表头在第几行：</span>
      <input id="appHdr" type="number" min="1" value="1" style="width:60px">
      <button class="btn primary" onclick="doAppend()">开始追加</button>
    </div>
    <div class="row" style="margin-top:10px">
      <span class="muted" style="font-size:12.5px">追加到主表哪些工作表（每张可单独设「从第几行开始」，默认表头下一行；清空就接在表里最后一行后面）：</span>
      <button class="btn" onclick="toggleAppSheets(true)">全选</button>
      <button class="btn" onclick="toggleAppSheets(false)">全不选</button>
    </div>
    <div id="appSheets" class="list"><div class="empty">先选主表</div></div>
    <div class="info">按表头名对齐；来源表里没有和主表同名的工作表时，这张表跳过（只追加同名的）；来源多出来的列加到主表右边，原表其它内容不动。</div>
    <div id="appList" class="list"><div class="empty">还没有添加表格</div></div>
    <div id="appResult"></div>
  </div>
  <div class="credit">Excel 合并工具 v__VER__ · 制作：TQM · 无敌的 DeepSeek</div>
</div>

<script>
var APP_VER = "__VER__";
var baseFile = null, srcFiles = [];
var info = null;

function $(id) { return document.getElementById(id); }
function esc(s) {
  return String(s == null ? "" : s).replace(/[&<>"]/g, function (c) {
    return {"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;"}[c];
  });
}
function setStatus(t) { $("status").textContent = t || ""; }
function syncMark() {
  const on = $("onlyChanged").checked;
  $("markFont").disabled = !on;
  $("markFill").disabled = !on;
  $("markColor").disabled = !(on && $("markFill").checked);
}
$("onlyChanged").addEventListener("change", syncMark);
$("markFill").addEventListener("change", syncMark);
syncMark();

$("baseInput").addEventListener("change", function (e) {
  if (!e.target.files.length) return;
  baseFile = e.target.files[0];
  $("baseName").textContent = baseFile.name + "（" + (baseFile.size / 1024).toFixed(1) + " KB）";
  $("baseName").className = "fname";
  inspect(null);
  e.target.value = "";
});

$("srcInput").addEventListener("change", function (e) {
  for (var i = 0; i < e.target.files.length; i++) srcFiles.push(e.target.files[i]);
  e.target.value = "";
  renderSrc();
});

// ------------------------------ 每张工作表的设置
function sheetRows() { return $("sheetTable").querySelectorAll("tr[data-sheet]"); }

function pickedSheets() {
  var out = [];
  var rows = sheetRows();
  for (var i = 0; i < rows.length; i++) {
    var box = rows[i].querySelector("input[type=checkbox]");
    if (box && box.checked) out.push(rows[i].getAttribute("data-sheet"));
  }
  return out;
}

function pickAll(on) {
  var rows = sheetRows();
  for (var i = 0; i < rows.length; i++) {
    var box = rows[i].querySelector("input[type=checkbox]");
    if (box) box.checked = !!on;
  }
}

function buildSheetTable(names, keep) {
  if (!names.length) { $("sheetTable").style.display = "none"; return; }
  var html = '<table class="sheets"><thead><tr>' +
    "<th style=\"width:38px\">合并</th><th>工作表</th>" +
    "<th style=\"width:230px\">主键列（可多选）</th>" +
    '<th style="width:86px">表头行</th>' +
    '<th style="width:110px">保护行</th>' +
    '<th style="width:110px">保护列</th>' +
    '<th style="width:130px">保护区域</th></tr></thead><tbody>';
  html += names.map(function (n) {
    var on = !keep.length || keep.indexOf(n) >= 0;
    return '<tr data-sheet="' + esc(n) + '">' +
      '<td><input type="checkbox"' + (on ? " checked" : "") + "></td>" +
      "<td>" + esc(n) + "</td>" +
      '<td><select class="keysel" multiple size="2"></select></td>' +
      '<td><input class="hdin" type="number" min="1" value="1"></td>' +
      '<td><input class="prin" type="text" placeholder="如 1,2"></td>' +
      '<td><input class="pcin" type="text" placeholder="如 A,B"></td>' +
      '<td><input class="rctin" type="text" placeholder="如 C3:D10"></td>' +
      "</tr>";
  }).join("");
  html += "</tbody></table>";
  $("sheetTable").innerHTML = html;
  $("sheetTable").style.display = "block";

  var rows = sheetRows();
  for (var i = 0; i < rows.length; i++) {
    (function (row) {
      var name = row.getAttribute("data-sheet");
      row.querySelector(".hdin").addEventListener("change", function () { loadSheetKeys(row); });
      loadSheetKeys(row);
    })(rows[i]);
  }
}

// 读某张工作表的表头，填进它的主键多选框
function loadSheetKeys(row) {
  if (!baseFile) return Promise.resolve();
  var name = row.getAttribute("data-sheet");
  var hdr = row.querySelector(".hdin").value || "1";
  var sel = row.querySelector(".keysel");
  var fd = new FormData();
  fd.append("base", baseFile, baseFile.name);
  fd.append("sheet", name);
  fd.append("header_row", hdr);
  return fetch("/api/inspect", {method: "POST", body: fd}).then(function (r) {
    return r.json();
  }).then(function (d) {
    if (!d.ok || !d.headers) return;
    var keep = [];
    for (var i = 0; i < sel.options.length; i++) if (sel.options[i].selected) keep.push(sel.options[i].value);
    sel.innerHTML = d.headers.map(function (h) {
      return '<option value="' + h.index + '">' + esc(h.letter) + ". " +
             esc(h.name || "(空)") + "</option>";
    }).join("");
    if (keep.length) {
      for (var k = 0; k < sel.options.length; k++)
        sel.options[k].selected = keep.indexOf(sel.options[k].value) >= 0;
    } else if (sel.options.length) {
      sel.options[0].selected = true;          // 默认第一列当主键
    }
  }).catch(function () {});
}

// 汇总每张表的设置
function collectSheetOpts() {
  var out = {};
  var rows = sheetRows();
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i], box = row.querySelector("input[type=checkbox]");
    if (!box || !box.checked) continue;
    var keys = [];
    var sel = row.querySelector(".keysel");
    for (var k = 0; k < sel.options.length; k++)
      if (sel.options[k].selected) keys.push(parseInt(sel.options[k].value, 10));
    out[row.getAttribute("data-sheet")] = {
      header_row: row.querySelector(".hdin").value || "1",
      key_cols: keys,
      protect_rows: row.querySelector(".prin").value,
      protect_cols: row.querySelector(".pcin").value,
      protect_rects: row.querySelector(".rctin").value
    };
  }
  return out;
}

function inspect(sheet) {
  if (!baseFile) return Promise.resolve();
  var fd = new FormData();
  fd.append("base", baseFile, baseFile.name);
  if (sheet) fd.append("sheet", sheet);
  setStatus("正在读取表格…");
  return fetch("/api/inspect", {method: "POST", body: fd}).then(function (r) {
    return r.json();
  }).then(function (d) {
    if (!d.ok) { setStatus(""); alert(d.error || "读取失败。"); return; }
    info = d;
    setStatus("");
    $("baseInfo").style.display = "";
    $("baseInfo").textContent = d.file + " ｜ " + d.rows + " 行 × " + d.cols +
        " 列 ｜ 共 " + d.sheets.length + " 张工作表";
    $("sheetRow").style.display = "flex";
    buildSheetTable(d.sheets, pickedSheets());

    var srcSel = $("srcSheetSel"), keep2 = srcSel.value;
    srcSel.innerHTML = '<option value="*">与原始表格同名（推荐）</option>' +
        d.sheets.map(function (n) {
          return '<option value="' + esc(n) + '">指定：' + esc(n) + "</option>";
        }).join("");
    if (keep2) { try { srcSel.value = keep2; } catch (err) {} }
  }).catch(function (e) { setStatus(""); alert("读取失败：" + e); });
}

function renderKeys() {
  // 旧版全局主键渲染，留着以防被调用（每张表的主键见 loadSheetKeys）
  if (!info || !info.headers) return;
}

function renderSrc() {
  var box = $("srcList");
  if (!srcFiles.length) {
    box.innerHTML = '<div class="empty">还没有添加表格</div>';
    return;
  }
  box.innerHTML = srcFiles.map(function (f, i) {
    return '<div class="item"><span>' + esc(f.name) + "&nbsp;&nbsp;" +
           '<span class="muted">(' + (f.size / 1024).toFixed(1) + " KB)</span></span>" +
           '<span class="x" title="移除" onclick="removeSrc(' + i + ')">✕</span></div>';
  }).join("");
}

function removeSrc(i) { srcFiles.splice(i, 1); renderSrc(); }
function clearSrc() { srcFiles = []; renderSrc(); }


// ---------------- 配置存读 ----------------
function snapshotCfg() {
  return {version: APP_VER, sheets: collectSheetOpts(),
          pick_cols: $("pickCols").value,
          append_cols: $("appendCols").checked,
          only_changed: $("onlyChanged").checked,
          mark_font: $("markFont").checked,
          mark_fill: $("markFill").checked,
          mark_color: $("markColor").value,
          append_new_keys: $("appendNewKeys").checked};
}

function exportCfg() {
  var data = snapshotCfg();
  var blob = new Blob([JSON.stringify(data, null, 2)], {type: "application/json"});
  var a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = "合并配置.json";
  document.body.appendChild(a); a.click(); document.body.removeChild(a);
  setTimeout(function () { URL.revokeObjectURL(a.href); }, 2000);
}

function importCfgClick() { $("cfgFile").click(); }

function applyCfg(d) {
  if (!d || !d.sheets) return;
  var rows = sheetRows();
  for (var i = 0; i < rows.length; i++) {
    var row = rows[i], name = row.getAttribute("data-sheet");
    var cfg = d.sheets[name];
    if (!cfg) continue;
    var box = row.querySelector("input[type=checkbox]");
    if (box) box.checked = true;
    if (cfg.header_row) row.querySelector(".hdin").value = cfg.header_row;
    if (cfg.protect_rows !== undefined) row.querySelector(".prin").value = cfg.protect_rows;
    if (cfg.protect_cols !== undefined) row.querySelector(".pcin").value = cfg.protect_cols;
    if (cfg.protect_rects !== undefined) row.querySelector(".rctin").value = cfg.protect_rects;
    loadSheetKeys(row).then(function (r) {
      var sel = r.querySelector(".keysel");
      var want = (cfg.key_cols || []).map(String);
      for (var k = 0; k < sel.options.length; k++)
        sel.options[k].selected = want.indexOf(sel.options[k].value) >= 0;
    }.bind(null, row));
  }
  if (d.pick_cols !== undefined) $("pickCols").value = d.pick_cols;
  if (d.append_cols !== undefined) $("appendCols").checked = !!d.append_cols;
  if (d.only_changed !== undefined) { $("onlyChanged").checked = !!d.only_changed; syncMark(); }
  if (d.mark_font !== undefined) $("markFont").checked = !!d.mark_font;
  if (d.mark_fill !== undefined) { $("markFill").checked = !!d.mark_fill; syncMark(); }
  if (d.mark_color) $("markColor").value = d.mark_color;
}

$("cfgFile").addEventListener("change", function (e) {
  var f = e.target.files && e.target.files[0];
  if (!f) return;
  var rd = new FileReader();
  rd.onload = function () {
    try { applyCfg(JSON.parse(rd.result)); alert("配置已载入。"); }
    catch (err) { alert("这个配置文件读不出来：" + err); }
  };
  rd.readAsText(f, "utf-8");
  e.target.value = "";
});

// ---------------- 拆分 ----------------
var splitFile = null;

$("splitInput").addEventListener("change", function (e) {
  var f = e.target.files && e.target.files[0];
  if (!f) return;
  splitFile = f;
  $("splitName").textContent = f.name + "（" + (f.size / 1024).toFixed(1) + " KB）";
  loadSplitSheets();
});

function loadSplitSheets() {
  if (!splitFile) return Promise.resolve();
  var fd = new FormData();
  fd.append("base", splitFile, splitFile.name);
  return fetch("/api/inspect", {method: "POST", body: fd}).then(function (r) {
    return r.json();
  }).then(function (d) {
    if (!d.ok) { alert(d.error || "读取失败。"); return; }
    $("splitSheet").innerHTML = d.sheets.map(function (n) {
      return '<option value="' + esc(n) + '">' + esc(n) + "</option>";
    }).join("");
    loadSplitCols();
  });
}

function loadSplitCols() {
  if (!splitFile) return Promise.resolve();
  var fd = new FormData();
  fd.append("base", splitFile, splitFile.name);
  fd.append("sheet", $("splitSheet").value);
  return fetch("/api/inspect", {method: "POST", body: fd}).then(function (r) {
    return r.json();
  }).then(function (d) {
    if (!d.ok) return;
    $("splitBy").innerHTML = (d.headers || []).map(function (h) {
      var name = String((h && h.name) || "").trim();
      var letter = (h && h.letter) || "";
      var label = name ? (letter ? letter + " 列：" + name : name)
                       : ("第 " + ((h && h.index) + 1) + " 列（无表头）");
      var value = name || letter || String((h && h.index) + 1);
      return '<option value="' + esc(value) + '">' + esc(label) + "</option>";
    }).join("");
  });
}
$("splitSheet").addEventListener("change", loadSplitCols);

function doSplit() {
  if (!splitFile) { alert("先选要拆分的表格。"); return; }
  if (!$("splitBy").value) { alert("先选按哪一列拆。"); return; }
  var fd = new FormData();
  fd.append("base", splitFile, splitFile.name);
  fd.append("sheet", $("splitSheet").value);
  fd.append("by_col", $("splitBy").value);
  fd.append("header_row", $("splitHdr").value || "1");
  fd.append("keep_title", $("splitKeep").checked ? "1" : "0");
  $("splitResult").innerHTML = '<div class="info">正在拆分…</div>';
  return fetch("/api/split", {method: "POST", body: fd}).then(function (r) {
    return r.json();
  }).then(function (d) {
    if (!d.ok) {
      $("splitResult").innerHTML = '<div class="warn">' + esc(d.error || "拆分失败。") + "</div>";
      return;
    }
    var names = (d.files || []).slice(0, 12).map(esc).join("、");
    if ((d.files || []).length > 12) names += " …";
    $("splitResult").innerHTML = '<div class="card ok"><h2>拆分完成</h2>' +
      '<div class="stats">按「' + esc(d.by) + '」拆成 <b>' + d.count + "</b> 个文件，共 " +
      d.data_rows + " 行数据。</div>" +
      '<div class="hint">' + names + "</div>" +
      '<div class="row" style="margin-top:8px"><a class="btn primary" href="/api/download/' +
      d.token + '">下载拆分结果（zip）</a></div></div>';
  });
}

// ---------------- 纵向追加 ----------------
var appBase = null, appSrcs = [], appSheets = [];

function appStartDefault() {
  var n = parseInt($("appHdr").value || "1", 10);
  if (!(n >= 1)) n = 1;
  return n + 1;
}

function syncAppStarts() {
  var els = $("appSheets").querySelectorAll("input[data-appstart]");
  for (var i = 0; i < els.length; i++) {
    if (els[i].getAttribute("data-manual") === "1") continue;
    els[i].value = String(appStartDefault());
  }
}

function renderAppSheets() {
  var box = $("appSheets");
  if (!appSheets.length) {
    box.innerHTML = '<div class="empty">先选主表</div>';
    return;
  }
  var start0 = appStartDefault();
  box.innerHTML = appSheets.map(function (n, i) {
    return '<div class="item"><label style="cursor:pointer">' +
      '<input type="checkbox" data-appsheet="' + i + '" checked> ' + esc(n) +
      "</label>" +
      '<span class="muted" style="font-size:12.5px; margin-left:14px">从第几行开始：</span>' +
      '<input type="number" min="2" data-appstart="' + i + '" value="' + start0 +
      '" placeholder="自动" style="width:70px"></div>';
  }).join("");
  var els = box.querySelectorAll("input[data-appstart]");
  for (var k = 0; k < els.length; k++) {
    els[k].addEventListener("input", function () {
      // 人工改过之后，改表头就不再自动联动这一行
      this.setAttribute("data-manual", "1");
    });
  }
}

function toggleAppSheets(on) {
  var bs = $("appSheets").querySelectorAll("input[data-appsheet]");
  for (var i = 0; i < bs.length; i++) bs[i].checked = !!on;
}

function loadAppSheets() {
  if (!appBase) return Promise.resolve();
  var fd = new FormData();
  fd.append("base", appBase, appBase.name);
  return fetch("/api/inspect", {method: "POST", body: fd}).then(function (r) {
    return r.json();
  }).then(function (d) {
    if (!d.ok) {
      $("appSheets").innerHTML = '<div class="warn">' +
        esc(d.error || "读取主表的工作表失败。") + "</div>";
      return;
    }
    appSheets = d.sheets || [];
    renderAppSheets();
  });
}

$("appBaseInput").addEventListener("change", function (e) {
  var f = e.target.files && e.target.files[0];
  if (!f) return;
  appBase = f;
  $("appBaseName").textContent = f.name;
  loadAppSheets();
});

$("appHdr").addEventListener("input", syncAppStarts);

$("appSrcInput").addEventListener("change", function (e) {
  var fs = e.target.files || [];
  for (var i = 0; i < fs.length; i++) appSrcs.push(fs[i]);
  $("appList").innerHTML = appSrcs.length
    ? appSrcs.map(function (f) { return '<div class="item">' + esc(f.name) + "</div>"; }).join("")
    : '<div class="empty">还没有添加表格</div>';
  e.target.value = "";
});

function clearAppSrc() {
  appSrcs = [];
  $("appList").innerHTML = '<div class="empty">还没有添加表格</div>';
}

function doAppend() {
  if (!appBase) { alert("先选主表。"); return; }
  if (!appSrcs.length) { alert("先添加要接进来的表格。"); return; }
  var plan = [];
  var boxes = $("appSheets").querySelectorAll("input[data-appsheet]");
  for (var i = 0; i < boxes.length; i++) {
    if (!boxes[i].checked) continue;
    var idx = boxes[i].getAttribute("data-appsheet");
    var name = appSheets[Number(idx)];
    if (!name) continue;
    var one = {name: name};
    var el = $("appSheets").querySelector('input[data-appstart="' + idx + '"]');
    var sv = el ? String(el.value || "").trim() : "";
    if (sv) one.start_row = Number(sv);
    plan.push(one);
  }
  if (!plan.length) { alert("至少勾选一张要追加的工作表。"); return; }
  var fd = new FormData();
  fd.append("base", appBase, appBase.name);
  for (var j = 0; j < appSrcs.length; j++) fd.append("src", appSrcs[j], appSrcs[j].name);
  fd.append("header_row", $("appHdr").value || "1");
  fd.append("sheets", JSON.stringify(plan));
  $("appResult").innerHTML = '<div class="info">正在追加…</div>';
  return fetch("/api/append", {method: "POST", body: fd}).then(function (r) {
    return r.json();
  }).then(function (d) {
    if (!d.ok) {
      $("appResult").innerHTML = '<div class="warn">' + esc(d.error || "追加失败。") + "</div>";
      return;
    }
    var lines = (d.sheets || []).map(function (s) {
      var txt = "「" + s.sheet + "」从第 " + s.start_row + " 行写了 " + s.rows_added + " 行";
      if (s.new_cols && s.new_cols.length) txt += "，新增列：" + s.new_cols.map(function (it) {
        return it[1];
      }).join("、");
      return txt;
    });
    var extra = "";
    if (lines.length) extra += '<div class="hint">' + lines.map(esc).join("<br>") + "</div>";
    if (d.filled_headers && d.filled_headers.length)
      extra += '<div class="hint">补上的表头：' + d.filled_headers.map(function (it) {
        return esc(it[1]);
      }).join("、") + "</div>";
    if (d.warnings && d.warnings.length)
      extra += '<div class="warn">' + esc(d.warnings.join("\n")) + "</div>";
    $("appResult").innerHTML = '<div class="card ok"><h2>追加完成</h2>' +
      '<div class="stats">一共追加了 <b>' + d.rows_added + "</b> 行。结果文件：<b>" +
      esc(d.out) + "</b></div>" + extra +
      '<div class="row" style="margin-top:8px"><a class="btn primary" href="/api/download/' +
      d.token + '">下载结果文件</a></div></div>';
  });
}


function showHelp() {
  fetch("/api/help").then(function (r) { return r.json(); }).then(function (d) {
    $("helpText").textContent = d.text || "（说明读不出来）";
    $("helpBox").style.display = "block";
  }).catch(function () { alert("说明读不出来。"); });
}
function hideHelp() { $("helpBox").style.display = "none"; }

function doMerge() {
  if (!baseFile) { alert("请先选择原始表格。"); return Promise.resolve(); }
  if (!srcFiles.length) { alert("请至少添加一份要取数的表格。"); return Promise.resolve(); }
  var opts = collectSheetOpts();
  var sheets = Object.keys(opts);
  if (!sheets.length) { alert("还没勾选要合并的工作表。"); return Promise.resolve(); }

  var fd = new FormData();
  fd.append("base", baseFile, baseFile.name);
  for (var j = 0; j < srcFiles.length; j++) fd.append("src", srcFiles[j], srcFiles[j].name);
  fd.append("sheets", JSON.stringify(sheets));
  fd.append("sheet_opts", JSON.stringify(opts));
  var ss = $("srcSheetSel").value;
  fd.append("src_sheet", ss || "*");
  fd.append("append_cols", $("appendCols").checked ? "1" : "0");
  fd.append("only_changed", $("onlyChanged").checked ? "1" : "0");
  fd.append("mark_font", $("markFont").checked ? "1" : "0");
  fd.append("mark_fill", $("markFill").checked ? "1" : "0");
  fd.append("mark_color", $("markColor").value);
  fd.append("append_new_keys", $("appendNewKeys").checked ? "1" : "0");
  fd.append("pick_cols", $("pickCols").value);

  $("runBtn").disabled = true;
  $("result").innerHTML = "";
  setStatus("正在试算并写入…");
  return fetch("/api/merge", {method: "POST", body: fd}).then(function (r) {
    return r.json();
  }).then(function (d) {
    $("runBtn").disabled = false;
    setStatus("");
    renderResult(d);
  }).catch(function (e) {
    $("runBtn").disabled = false;
    setStatus("");
    alert("合并失败：" + e);
  });
}

function renderResult(d) {
  var box = $("result");
  if (d.ok) {
    var plans = (d.plans || []).map(function (p) {
      var fill = esc(p.fill);
      if (p.added) {
        fill += "<div class=\"muted\" style=\"font-size:12px\">其中 " +
                esc(p.added) + " 原始表格里没有，已作为新列加在最右边</div>";
      }
      return "<tr><td>" + esc(p.name) + "</td><td>" + esc(p.keys) + "</td><td>" +
             esc(p.zone) + "</td><td>" + fill + "</td><td>" + p.rows +
             "</td><td>" + p.filled + "</td><td>" + p.empty +
             "</td><td>" + (p.overwritten ? ("<b style='color:#c00'>" + p.overwritten + "</b>") : "0") +
             "</td></tr>";
    }).join("");
    var warn = (d.warnings && d.warnings.length)
        ? '<div class="warn">' + esc(d.warnings.join("\n")) + "</div>" : "";
    var over = d.overwritten
        ? '<div class="warn">其中 <b>' + d.overwritten + "</b> 格覆盖了原始表格里原有的内容：" +
          "合并报告里这些行标红，并列出了「覆盖前 / 覆盖后」的值。</div>"
        : "";
    box.innerHTML =
      '<div class="card ok"><h2>合并完成</h2>' +
      '<div class="stats">共填 <b>' + d.filled + "</b> 格。结果文件：<b>" + esc(d.out) + "</b></div>" + over +
      '<div class="row"><a class="btn primary" href="/api/download/' + d.token + '">下载结果文件</a>' +
      '<span class="muted" style="font-size:12.5px">浏览器会把它存到「下载」文件夹，' +
      "再用 WPS / Excel 打开即可。</span></div>" +
      '<div class="tblwrap"><table><tr><th>工作表</th><th>主键</th><th>保护区</th>' +
      "<th>写入的列</th><th>行数</th><th>填</th><th>空</th><th>覆盖</th></tr>" + plans + "</table></div>" +
      warn + "</div>";
    window.scrollTo(0, document.body.scrollHeight);
    return;
  }
  if (d.kind === "conflict") {
    var rows = d.conflicts.map(function (r) {
      return "<tr>" + r.map(function (c) { return "<td>" + esc(c) + "</td>"; }).join("") + "</tr>";
    }).join("");
    box.innerHTML =
      '<div class="card bad"><h2>发现冲突 —— 未生成任何结果文件</h2>' +
      '<div class="stats">两人填了不同内容 <b>' + d.diff + "</b> 处，填了相同内容 <b>" +
      d.same + "</b> 处。<br>为保证数据准确，本次没有生成任何文件，请修正来源表格后重新合并。</div>" +
      '<div class="hint">请按下面的行号核对原始表格，或让填表人确认后重新合并。可以先「复制清单」发给相关的人。</div>' +
      '<div class="tblwrap"><table><tr><th>行号</th><th>主键</th><th>列</th>' +
      "<th>类型</th><th>来源一</th><th>来源二</th></tr>" + rows + "</table></div>" +
      '<div class="row" style="margin-top:10px">' +
      '<button class="btn" onclick="copyConflicts()">复制清单</button></div></div>';
    window._conflicts = d.conflicts;
    window.scrollTo(0, document.body.scrollHeight);
    return;
  }
  box.innerHTML = '<div class="card bad"><h2>没有合并</h2><div class="stats">' +
      esc(d.error || "未知问题。").replace(/\n/g, "<br>") + "</div></div>";
}

function copyConflicts() {
  var rows = window._conflicts || [];
  var head = ["工作表", "行号", "主键", "列", "类型", "来源一", "来源二"];
  var lines = [head.join("\t")];
  rows.forEach(function (r) { lines.push(r.join("\t")); });
  var text = lines.join("\n");
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(function () { alert("冲突清单已复制。"); },
      function () { fallbackCopy(text); });
  } else {
    fallbackCopy(text);
  }
}
function fallbackCopy(text) {
  var ta = document.createElement("textarea");
  ta.value = text; document.body.appendChild(ta); ta.select();
  try { document.execCommand("copy"); alert("冲突清单已复制。"); }
  catch (e) { alert("复制失败，请手动选中表格复制。"); }
  document.body.removeChild(ta);
}

function quit() {
  if (!confirm("关闭工具？下载过的结果文件不受影响。")) return;
  fetch("/api/quit", {method: "POST"}).then(function () {
    document.body.innerHTML = '<div class="wrap"><div class="card"><h2>已退出</h2>' +
      '<div class="stats">可以直接关掉这个页面了。</div></div></div>';
  });
}

// ---- 开发自测：地址栏带 ?selftest=1 时，自动用测试文件跑一遍（仅在 EMS_DEBUG=1 时可用）
function __st(msg) {
  var pre = document.getElementById("selftest-out");
  if (!pre) {
    pre = document.createElement("pre");
    pre.id = "selftest-out";
    document.body.appendChild(pre);
  }
  pre.textContent += msg + "\n";
  document.title = "SELFTEST " + msg;
}
if (location.search.indexOf("selftest") >= 0) {
  window.addEventListener("load", function () {
    (async function () {
      try {
        async function grab(n) {
          var r = await fetch("/api/debugfile?name=" + encodeURIComponent(n));
          var b = await r.blob();
          return new File([b], n, {type: "application/octet-stream"});
        }
        baseFile = await grab("原始表格.xlsx");
        $("baseName").textContent = baseFile.name;
        await inspect(null);
        __st("inspect " + (info ? (info.rows + "x" + info.cols +
                                  " first=" + info.headers[0].name) : "FAIL"));
        pickAll(true);
        __st("pick-all " + pickedSheets().length + "/" + info.sheets.length);
        pickAll(false);
        __st("pick-none " + pickedSheets().length);
        var rows = sheetRows();
        if (rows.length) rows[0].querySelector("input[type=checkbox]").checked = true;
        await new Promise(function (ok) { setTimeout(ok, 700); });   // 等各表主键读回
        var opt0 = collectSheetOpts();
        __st("sheet-opts " + JSON.stringify(opt0));
        srcFiles = [await grab("表1.xlsx")];
        renderSrc();
        await doMerge();
        __st("one-source " + ($("result").getElementsByTagName("h2")[0] || {}).textContent);
        srcFiles = [await grab("表1.xlsx"), await grab("表2.xlsx")];
        renderSrc();
        __st("sources " + srcFiles.length);
        await doMerge();
        var ok = $("result").getElementsByTagName("h2")[0];
        __st("merge " + (ok ? ok.textContent : "NO-RESULT"));
        var link = $("result").querySelector("a");
        if (link) {
          var r2 = await fetch(link.getAttribute("href"));
          var blob = await r2.blob();
          __st("download " + blob.size + " bytes");
        }
        __st("DONE");
      } catch (e) {
        __st("ERROR " + e);
      }
    })();
  });
}
</script>
</body>
</html>
"""


# ------------------------------------------------------------------ 入口
def open_browser(url):
    """尽力把浏览器打开；打不开就弹个对话框，把地址给用户自己复制。

    桌面图标启动时没有终端，用户看不见程序打印的地址，所以这一步要兜住。
    """
    try:
        if webbrowser.open(url):
            return True
    except Exception:                                  # noqa: BLE001
        pass
    for exe in ("xdg-open", "gvfs-open"):
        try:
            if shutil.which(exe):
                subprocess.Popen([exe, url], stdout=subprocess.DEVNULL,
                                 stderr=subprocess.DEVNULL)
                return True
        except Exception:                              # noqa: BLE001
            pass
    text = ("已经启动，但没能自动打开浏览器。\n"
            "请自己打开浏览器，访问下面的地址：\n\n%s\n\n"
            "（用完在页面右上角点「退出」）" % url)
    for exe, arg in (("zenity", "--text="), ("xmessage", "")):
        try:
            if shutil.which(exe):
                cmd = ([exe, "--info", "--title=" + APP_NAME, arg + text]
                       if exe == "zenity" else [exe, "-center", text])
                subprocess.Popen(cmd)
                return False
        except Exception:                              # noqa: BLE001
            pass
    return False


def main(argv=None):
    ap = argparse.ArgumentParser(description="%s（浏览器界面）" % APP_NAME)
    ap.add_argument("--port", type=int, default=0,
                    help="监听端口，0 表示自动挑一个空闲端口")
    ap.add_argument("--host", default="127.0.0.1")
    ap.add_argument("--no-browser", action="store_true",
                    help="只启动服务，不自动打开浏览器")
    args = ap.parse_args(argv)

    httpd = ThreadingHTTPServer((args.host, args.port), Handler)
    httpd.daemon_threads = True
    port = httpd.server_address[1]
    url = "http://%s:%d/" % (args.host, port)
    print("%s v%s（浏览器界面，不需要 python3-tk）" % (APP_NAME, APP_VER))
    print("服务已启动：%s" % url)
    print("用完请在页面右上角点「退出」，或按 Ctrl+C 结束。")
    if not args.no_browser:
        open_browser(url)
    try:
        httpd.serve_forever()
    except KeyboardInterrupt:
        pass
    finally:
        httpd.server_close()
        print("已退出。")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
