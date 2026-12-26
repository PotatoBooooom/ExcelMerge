#!/usr/bin/env python3
"""Excel 合并工具（图形界面 + 命令行）。

把「来源表格」里填好的内容，按主键补进「原始表格」，原始表格的格式不动。
发布包带有处理表格所需的 Python 模块。

用法
----
图形界面：  python3 merge_tool.py
命令行：    python3 merge_tool.py --base 原始表格.xlsx --src 表1.xlsx 表2.xlsx
            python3 merge_tool.py --help
"""

import desktop_style as ui
import io
import json
import os
import re
import sys
import argparse
import datetime
import traceback
import time
import tempfile

import merge_core
import xlsxrw
import help_text
from merge_core import norm, parse_int_list, parse_rects

try:
    import tkinter as tk
    from tkinter import messagebox, ttk
    import pick26 as filedialog
    _HAS_TK = True
except Exception:                                  # 无图形环境（服务器/精简系统）
    tk = None
    _HAS_TK = False

APP_NAME = "Excel 合并工具"
APP_VER = "2.7.2"
AUTO_KEY = "（自动识别）"
AUTO_SHEET = "与原始表格同名（推荐）"
NO_TYPE = "（没有这一列）"

# 界面配色（浅色、干净）
BG = "#F3F6F9"
CARD = "#ffffff"
BORDER = "#dbe2ea"
TEXT = "#1f2733"
MUTED = "#6b7785"
ACCENT = "#076C63"
DANGER = "#c0392b"


class MergeError(xlsxrw.XlsxError):
    pass


def ui_font(size, bold=False):
    return ui.face(size,bold)


def human_size(n):
    for unit in ("B", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return "%.1f %s" % (n, unit)
        n /= 1024.0
    return "%.1f GB" % n


def log_path():
    """错误日志写在脚本旁边，打包后也能找到。"""
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "错误日志.txt")


def install_crash_handler(root=None):
    """没有命令行窗口时（双击 pythonw 启动），把崩溃写进日志并弹窗，而不是静默死掉。"""
    def hook(exc_type, exc, tb):
        text = "".join(traceback.format_exception(exc_type, exc, tb))
        where = log_path()
        try:
            with open(where, "a", encoding="utf-8") as f:
                f.write("\n===== %s  %s =====\n"
                        % (APP_NAME, datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")))
                f.write(text)
        except Exception:
            where = "（日志写不进去）"
        try:
            messagebox.showerror(
                APP_NAME,
                "程序遇到意外错误，这次操作没有完成。\n\n"
                "%s\n\n详细信息已记录到：\n%s\n"
                "（把日志发给我，就能定位问题）"
                % (str(exc).strip().splitlines()[-1][:300] if str(exc).strip() else exc_type.__name__,
                   where))
        except Exception:
            sys.stderr.write(text)
    sys.excepthook = hook
    if root is not None:
        root.report_callback_exception = hook
    return hook


# ====================================================================== 图形界面
class SheetPicker(ttk.Frame if _HAS_TK else object):
    """可勾选多张工作表的小列表：勾上哪几张就合并哪几张。

    用 Canvas 装一列 Checkbutton，张数多时自动出现滚动条。
    """

    def __init__(self, master, style_prefix="Card", height=72):
        if not _HAS_TK:
            # 没装 python3-tk 时这个类不会被用到（会自动转浏览器界面），
            # 但仍然要能 import，否则整个程序都起不来。
            raise RuntimeError("需要 tkinter（python3-tk）")
        ttk.Frame.__init__(self, master, style="%s.TFrame" % style_prefix)
        self.on_change = None
        self._vars = []                 # [(name, BooleanVar)]
        self.canvas = tk.Canvas(self, height=ui.px(height), highlightthickness=1, bd=0,
                                bg="#fbfcfe", highlightbackground="#c9d4e2")
        self.canvas.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(self, orient="vertical", command=self.canvas.yview)
        sb.pack(side="right", fill="y")
        self.canvas.configure(yscrollcommand=sb.set)
        self.inner = ttk.Frame(self.canvas, style="%s.TFrame" % style_prefix)
        self._win = self.canvas.create_window((0, 0), window=self.inner, anchor="nw")
        self.inner.bind("<Configure>",
                        lambda e: self.canvas.configure(
                            scrollregion=self.canvas.bbox("all")))
        self.canvas.bind("<Configure>",
                         lambda e: self.canvas.itemconfigure(self._win, width=e.width))
        self.canvas.bind("<MouseWheel>", self._wheel)
        self.inner.bind("<MouseWheel>", self._wheel)

    def _wheel(self, event):
        try:
            self.canvas.yview_scroll(int(-event.delta / 120), "units")
        except Exception:
            pass

    def _changed(self):
        if callable(self.on_change):
            self.on_change()

    def set_sheets(self, names, selected=None):
        for w in self.inner.winfo_children():
            w.destroy()
        self._vars = []
        chosen = set(selected or ())
        for n in names:
            v = tk.BooleanVar(value=(n in chosen))
            cb = ttk.Checkbutton(self.inner, text=n, variable=v,
                                 style="Card.TCheckbutton",
                                 command=self._changed)
            cb.pack(anchor="w", padx=6, pady=1)
            cb.bind("<MouseWheel>", self._wheel)
            self._vars.append((n, v))
        self.canvas.yview_moveto(0.0)
        self._changed()

    def selected(self):
        return [n for n, v in self._vars if v.get()]

    def select_all(self):
        for _, v in self._vars:
            v.set(True)
        self._changed()

    def select_none(self):
        for _, v in self._vars:
            v.set(False)
        self._changed()


def state_dir():
    """放“是否看过使用说明”这类小状态的地方（不污染用户目录）。"""
    custom = os.environ.get("EMS_STATE_DIR")
    if custom:
        return custom
    if os.name == "nt":
        base = os.environ.get("APPDATA") or os.path.expanduser("~")
    else:
        base = os.environ.get("XDG_CONFIG_HOME") or os.path.join(
            os.path.expanduser("~"), ".config")
    return os.path.join(base, "excel-merge")


def _help_seen_file():
    return os.path.join(state_dir(), "help_seen")


def _help_seen_candidates():
    """先放用户配置目录；那儿不可写时退回程序目录（免安装版常用）。"""
    yield _help_seen_file()
    try:
        yield os.path.join(os.path.dirname(os.path.abspath(__file__)),
                           ".help_seen")
    except Exception:
        pass


def help_seen():
    for p in _help_seen_candidates():
        if os.path.exists(p):
            return True
    return False


def mark_help_seen():
    for path in _help_seen_candidates():
        try:
            d = os.path.dirname(path)
            if d and not os.path.isdir(d):
                os.makedirs(d)
            with open(path, "w") as f:
                f.write(APP_VER + "\n")
            return True
        except Exception:
            continue
    return False      # 都写不了就每次都弹，不影响正常使用


def _state_candidates():
    """放小状态的候选位置：配置目录 → 本机应用数据 → 程序目录。"""
    out = [os.path.join(state_dir(), "state.json")]
    if os.name == "nt":
        local = os.environ.get("LOCALAPPDATA")
        if local:
            out.append(os.path.join(local, "excel-merge", "state.json"))
    here = os.path.dirname(os.path.abspath(__file__))
    out.append(os.path.join(here, ".state.json"))
    return out


def _load_state():
    import json
    for p in _state_candidates():
        try:
            with io.open(p, "r", encoding="utf-8") as f:
                d = json.load(f)
            if isinstance(d, dict):
                return d
        except Exception:
            continue
    return {}


def _save_state(d):
    """写不进去就算了，绝不因为记不住目录而影响合并。"""
    import json
    for p in _state_candidates():
        tmp = p + ".tmp"
        try:
            folder = os.path.dirname(p)
            if folder and not os.path.isdir(folder):
                os.makedirs(folder)
            with io.open(tmp, "w", encoding="utf-8") as f:
                json.dump(d, f, ensure_ascii=False)
            os.replace(tmp, p)
            return True
        except Exception:
            try:
                if os.path.exists(tmp):
                    os.remove(tmp)
            except Exception:
                pass
            continue
    return False


def _unreachable(path):
    """网络共享、以及“盘符在但没插盘/没连上”的目录，一律不要交给文件对话框。

    Windows 的文件对话框在 initialdir 指向不可达位置时会卡住几十秒到几分钟，
    看起来就像“点了按钮没反应”。
    """
    if not path:
        return True
    p = str(path)
    if p.startswith("\\\\") or p.startswith("//"):
        return True
    drive = os.path.splitdrive(p)[0]
    if drive:
        try:
            if not os.path.exists(drive + os.sep):
                return True
        except Exception:
            return True
    try:
        return not os.path.isdir(p)
    except Exception:
        return True


def _safe_initialdir(path):
    """可以放心交给文件对话框的目录；不安全就返回空串（用系统默认位置）。"""
    return "" if _unreachable(path) else path


def _open_dir_for_dialog():
    """「输出到…」等对话框该从哪儿开始：先看用户设的默认目录。"""
    return _safe_initialdir(open_dir())


def open_dir():
    """选文件时默认打开哪个目录：优先用户设定的，其次上次用过的。"""
    st = _load_state()
    for p in (st.get("open_dir"), st.get("last_dir")):
        if p and not _unreachable(p):
            return p
    home = os.path.expanduser("~")
    for p in (os.path.join(home, "Desktop"), os.path.join(home, "桌面"),
              home):
        if not _unreachable(p):
            return p
    return home


def set_open_dir(path):
    """固定默认目录；path 为空表示恢复“跟随上次的位置”。"""
    st = _load_state()
    if path:
        st["open_dir"] = os.path.abspath(path)
    else:
        st.pop("open_dir", None)
    return _save_state(st)


def remember_dir(path):
    """把这次选文件用的目录记下来，下次默认从这儿打开。"""
    if not path:
        return
    try:
        d = path if os.path.isdir(path) else os.path.dirname(os.path.abspath(path))
    except Exception:
        return
    if not d or _unreachable(d):
        return
    st = _load_state()
    if st.get("open_dir"):
        return                      # 用户指定过固定目录，就不改了
    if st.get("last_dir") == d:
        return                      # 没变就别写盘
    st["last_dir"] = d
    _save_state(st)


LOG_NAME = u"excel-merge-日志.txt"


def _log_dir():
    """挑一个真能写的目录放日志。

    顺序：EMS_LOG_DIR → exe 所在目录 → 用户应用数据 → 系统临时目录 → 家目录 → 当前目录。
    默认落在 exe 旁边，双击就能打开，也方便发给我。
    注：打包后 tempfile.gettempdir() 有时不可用（1.6.7.8 的日志就跑丢了），
    所以这里逐个试，第一个写得进去的就用。
    """
    d = os.environ.get("EMS_LOG_DIR")
    if d:
        try:
            if os.path.isdir(d):
                return d
        except Exception:
            pass
    cands = []
    try:
        cands.append(os.path.dirname(os.path.abspath(sys.executable)))
    except Exception:
        pass
    if os.name == "nt":
        la = os.environ.get("LOCALAPPDATA")
        if la:
            cands.append(os.path.join(la, "excel-merge"))
    else:
        home = os.path.expanduser("~")
        if home:
            cands.append(os.path.join(home, ".local", "state", "excel-merge"))
    try:
        t = tempfile.gettempdir()
        if t and os.path.isabs(t):
            cands.append(t)
    except Exception:
        pass
    try:
        cands.append(os.path.expanduser("~"))
    except Exception:
        pass
    try:
        cands.append(os.getcwd())
    except Exception:
        pass
    for d in cands:
        try:
            if not d:
                continue
            if not os.path.isdir(d):
                os.makedirs(d)
            p = os.path.join(d, LOG_NAME)
            with io.open(p, "a", encoding="utf-8"):
                pass
            return d
        except Exception:
            continue
    return u"."


def _log_path():
    return os.path.join(_log_dir(), LOG_NAME)


def log_step(msg):
    """把关键步骤记一行，出问题时能看出卡在哪一步。写不进去就算了。"""
    import datetime
    import threading
    try:
        with io.open(_log_path(), "a", encoding="utf-8") as f:
            f.write(u"%s  [%s] %s\n"
                    % (datetime.datetime.now().strftime("%H:%M:%S.%f")[:-3],
                       u"主" if threading.current_thread().name == "MainThread" else u"后",
                       msg))
    except Exception:
        pass


def _start_watchdog(root):
    """两个心跳：后台线程每 5 秒一次，主线程用 after 每 5 秒一次。
    卡住时看日志：主线程心跳停了=界面线程被堵死；只有后台心跳=只是写盘慢。"""
    import threading
    log_step(u"==== 启动 %s｜日志 %s｜exe=%s｜打包=%s｜目录=%s"
             % (APP_VER, _log_path(), sys.executable,
                bool(getattr(sys, "frozen", False)), os.getcwd()))

    def bg():
        n = 0
        while True:
            time.sleep(5)
            n += 5
            log_step(u"后台心跳 %ds" % n)

    th = threading.Thread(target=bg)
    th.daemon = True
    th.start()

    def ui(n):
        log_step(u"主线程心跳 %ds" % n)
        try:
            root.after(5000, lambda: ui(n + 5))
        except Exception:
            pass

    try:
        root.after(5000, lambda: ui(5))
    except Exception:
        pass


def _diag_report(base_path, out_path, err):
    """把写失败的现场信息写成文件，方便直接发回来定位。"""
    import datetime
    lines = [u"时间：%s" % datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
             u"程序版本：%s" % APP_VER,
             u"Python：%s" % sys.version.replace("\n", " "),
             u"是否打包运行：%s" % bool(getattr(sys, "frozen", False)),
             u"原始表格：%s" % base_path,
             u"想写的文件：%s" % out_path,
             u"异常类型：%s" % type(err).__name__,
             u"异常内容：%s" % str(err)[:800],
             u"路径长度：%d" % len(out_path or u""),
             u"TEMP：%s" % os.environ.get("TEMP", u""),
             u"LOCALAPPDATA：%s" % os.environ.get("LOCALAPPDATA", u""),
             u"当前目录：%s" % os.getcwd()]
    d = None
    try:
        d = os.path.dirname(os.path.abspath(out_path))
    except Exception:
        pass
    if d:
        try:
            lines.append(u"目标目录存在：%s" % os.path.isdir(d))
            lines.append(u"目标目录可写（试写一个空文件）：%s" % _probe(d))
            lines.append(u"目标目录里的文件数：%d" % len(os.listdir(d)))
        except Exception as e:
            lines.append(u"读取目标目录失败：%s" % e)
    text = u"\n".join(lines) + u"\n"
    name = u"写盘诊断_%s.txt" % datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    cands = []
    if getattr(sys, "frozen", False):
        cands.append(os.path.dirname(sys.executable))
    cands.append(os.path.dirname(os.path.abspath(__file__)))
    cands.append(os.environ.get("TEMP") or os.path.expanduser("~"))
    for c in cands:
        try:
            p = os.path.join(c, name)
            with io.open(p, "w", encoding="utf-8") as f:
                f.write(text)
            return p
        except Exception:
            continue
    return u""


def _probe(d):
    import tempfile
    try:
        fd, p = tempfile.mkstemp(prefix=".ems-", dir=d)
        os.close(fd)
        os.remove(p)
        return True
    except Exception as e:
        return u"不行（%s）" % str(e)[:120]


def _alt_out_dir(base_path):
    """原目录写不进去时改存到哪儿：本机应用数据目录（本地盘，不参与同步）。"""
    roots = []
    for env in ("LOCALAPPDATA", "XDG_DATA_HOME"):
        v = os.environ.get(env)
        if v:
            roots.append(v)
    if not roots:
        roots.append(os.path.join(os.path.expanduser("~"), ".local", "share"))
    d = os.path.join(roots[0], "excel-merge", "结果")
    try:
        if not os.path.isdir(d):
            os.makedirs(d)
    except Exception:
        return __import__("tempfile").gettempdir()
    return d


def launch_gui(root=None, mainloop=True, initial_base=None, initial_srcs=None,
               first_help=True):
    if not _HAS_TK:
        if root is None:
            # 没装 python3-tk：自动改用浏览器界面（只提供部分功能）
            sys.stderr.write("没有可用的 tkinter，改用浏览器界面。\n")
            import merge_web
            return merge_web.main([])
        sys.stderr.write("当前环境没有可用的图形界面（tkinter 不可用）。\n")
        return 1

    if root is None:                       # 双击/命令行直接运行时，自己建主窗口
        ui.prepare()
        root = tk.Tk()
    ui.install(root)
    install_crash_handler(root)

    class App(object):
        def __init__(self, root):
            self.root = root
            self.base_path = None
            self.base_headers = []
            self.base_sheet_names = []
            self.src_paths = []
            self.result_path = None
            self.analysis = None
            self.sheet_cfg = {}          # 工作表名 -> {hdr, keys, rows, cols, rect}
            self._hdr_cache = {}         # (工作表, 表头行) -> 表头文字列表
            self._sel_sheet = None
            self._scroll_busy = False

            root.title("%s v%s" % (APP_NAME, APP_VER))
            try:                         # 任何入口（含 selftest / --web）都要有日志
                _start_watchdog(root)
            except Exception:
                pass
            self.win_w, self.win_h = ui.window(root,1080,690,780,500)
            root.configure(bg=BG)

            style = ttk.Style(root)
            style.configure(".", background=BG, foreground=TEXT, font=ui_font(10))
            style.configure("TFrame", background=BG)
            style.configure("Card.TFrame", background=CARD)
            style.configure("TLabel", background=BG, foreground=TEXT)
            style.configure("Card.TLabel", background=CARD, foreground=TEXT)
            style.configure("Title.TLabel", background=BG, foreground=TEXT,
                            font=ui_font(16, True))
            style.configure("Sub.TLabel", background=BG, foreground=MUTED, font=ui_font(9))
            style.configure("CardSub.TLabel", background=CARD, foreground=MUTED,
                            font=ui_font(9))
            style.configure("Card.TLabelframe", background=CARD, bordercolor=BORDER)
            style.configure("Card.TLabelframe.Label", background=CARD, foreground=ACCENT,
                            font=ui_font(10, True))
            style.configure("TButton", width=-1, padding=(ui.px(12),ui.px(6)), font=ui_font(10))
            style.configure("Accent.TButton", padding=(ui.px(14),ui.px(7)), font=ui_font(10),
                            background=ACCENT, foreground="#ffffff",
                            bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT,
                            relief="flat")
            style.map("Accent.TButton",
                      background=[("pressed", "#044C47"), ("active", "#075F58"),
                                  ("disabled", "#88ADA8")],
                      foreground=[("disabled", "#ffffff")],
                      bordercolor=[("active", "#075F58"), ("pressed", "#044C47")],
                      lightcolor=[("active", "#075F58"), ("pressed", "#044C47")],
                      darkcolor=[("active", "#075F58"), ("pressed", "#044C47")])
            style.configure("Big.TButton", font=ui_font(12, True), padding=(ui.px(26),ui.px(12)),
                            background=ACCENT, foreground="#ffffff",
                            bordercolor=ACCENT, lightcolor=ACCENT, darkcolor=ACCENT,
                            relief="flat")
            style.map("Big.TButton",
                      background=[("pressed", "#044C47"), ("active", "#075F58"),
                                  ("disabled", "#88ADA8")],
                      foreground=[("disabled", "#ffffff")],
                      bordercolor=[("active", "#075F58"), ("pressed", "#044C47")],
                      lightcolor=[("active", "#075F58"), ("pressed", "#044C47")],
                      darkcolor=[("active", "#075F58"), ("pressed", "#044C47")])
            from tkinter import font as tkfont
            style.configure("Treeview",background=CARD,fieldbackground=CARD,foreground=TEXT,rowheight=max(ui.px(27),tkfont.Font(root=root,font=ui_font(10)).metrics('linespace')+ui.px(7)))
            style.configure("Treeview.Heading",font=ui_font(10,True),background='#E6EFF1',foreground='#254358',padding=(ui.px(5),ui.px(5)))
            style.map('Treeview',background=[('selected','#D0ECE8')],foreground=[('selected','#0A4945')])
            style.configure("TCheckbutton", background=BG, foreground=TEXT, font=ui_font(10))
            style.configure("Card.TCheckbutton", background=CARD, foreground=TEXT,
                            font=ui_font(10))
            style.configure("TEntry", fieldbackground="#ffffff")
            style.configure("TCombobox", fieldbackground="#ffffff")

            import home250
            self.current='home'
            self.last_merge='auto'
            self.auto_page=None
            self.manual_page=ttk.Frame(root)
            self.nav=ttk.Frame(root,padding=(16,10))
            ttk.Button(self.nav,text="‹  首页",width=-7,command=lambda:self.switch_page('home')).pack(side='left')
            ttk.Label(self.nav,text="单表合并",font=ui_font(14,True)).pack(side='left',padx=18)
            self.modes={}
            for key,caption in [('auto','自动匹配'),('manual','手动设置')]:
                button=ttk.Button(self.nav,text=caption,width=-9,command=lambda name=key:self.switch_page(name))
                self.modes[key]=button
                button.pack(side='left',padx=2)
            ttk.Button(self.nav,text="使用说明",width=-8,command=self.show_help).pack(side='right')
            self.home=home250.Home(root,self,APP_VER)
            root.bind('<Alt-Left>',lambda e:self.switch_page('home') if self.current!='home' else None)
            root.bind('<F1>',lambda e:self.show_help())
            fixed = ttk.Frame(self.manual_page, padding=(16, 4, 16, 10))
            fixed.pack(side="bottom", fill="x")
            shell = ttk.Frame(self.manual_page)
            shell.pack(side="top", fill="both", expand=True)
            self.canvas = tk.Canvas(shell, bg=BG, highlightthickness=0, bd=0,
                                    yscrollincrement=24)
            self.vsb = ttk.Scrollbar(shell, orient="vertical",
                                     command=self.canvas.yview)
            self.canvas.configure(yscrollcommand=self.vsb.set)
            self.canvas.pack(side="left", fill="both", expand=True)
            outer = ttk.Frame(self.canvas, padding=16)
            self._outer_id = self.canvas.create_window((0, 0), window=outer,
                                                       anchor="nw")
            outer.bind("<Configure>", lambda e: self._update_scroll())
            self.canvas.bind("<Configure>", lambda e: self._update_scroll())
            for seq in (('<MouseWheel>',) if os.name=='nt' else ('<MouseWheel>','<Button-4>','<Button-5>')):
                root.bind(seq,self._on_wheel,add='+')

            intro=ttk.Frame(outer);intro.pack(fill="x",pady=(0,8))
            ttk.Label(intro,text='手动指定每张表的主键、保护区及冲突处理方式',style='Sub.TLabel').pack(side="left")
            ttk.Button(intro,text='带入自动页文件',command=self.standalone_source).pack(side='right')
            # ---------------- 第 1 步
            f1 = ttk.LabelFrame(outer, text=" 第 1 步  选择原表和工作表 ",
                                style="Card.TLabelframe", padding=12)
            f1.pack(fill="x")
            row = ttk.Frame(f1, style="Card.TFrame")
            row.pack(fill="x")

            left = ttk.Frame(row, style="Card.TFrame")
            left.pack(side="left", fill="x", expand=True)
            def select_line(parent,title,cmd,default):
                ttk.Button(parent,text=title,width=-10,command=cmd).pack(side="left")
                label=ttk.Label(parent,text=default,style="CardSub.TLabel",anchor="w",justify="left",wraplength=ui.px(480))
                label.pack(side="left",fill="x",expand=True,padx=(12,0))
                label.bind("<Configure>",lambda e: label.configure(wraplength=max(40,e.width-6)))
                return label
            self.lbl_base=select_line(left,"选择文件",self.pick_base,"尚未选择原始表格")
            row_s=ttk.Frame(f1,style="Card.TFrame")
            row_s.pack(fill="x",pady=(6,0))
            self.lbl_sheets=select_line(row_s,"选择工作表",self.pick_sheets,"请选择原始表格")
            self.chosen_sheets=[]
            self.lbl_base_info=ttk.Label(f1,text="",style="CardSub.TLabel",wraplength=ui.px(720),justify="left")
            self.lbl_base_info.pack(anchor="w",fill="x")
            self.lbl_base_info.bind("<Configure>",lambda e:self.lbl_base_info.configure(wraplength=max(40,e.width-6)))

            # ---------------- 第 2 步：主键与保护区（每张表分别设置）
            f2 = ttk.LabelFrame(outer, text=" 第 2 步  设置主键与保护区 ",
                                style="Card.TLabelframe", padding=10)
            f2.pack(fill="x", pady=(12, 0))
            ttk.Label(f2,text="先选工作表，再为该表设置主键和保护范围。",style="CardSub.TLabel").pack(anchor="w",pady=(0,6))

            mid = ttk.Frame(f2, style="Card.TFrame")
            mid.pack(fill="x")

            tleft = ttk.Frame(mid, style="Card.TFrame")
            tleft.grid(row=0,column=0,sticky="nsew")
            mid.columnconfigure(0,weight=1)
            self.tree = ttk.Treeview(tleft, columns=("sheet", "key", "zone"),
                                     show="headings", height=4, selectmode="browse")
            for c, t, w, st in (("sheet", "工作表", 160, True),
                                ("key", "主键", 130, True),
                                ("zone", "保护区", 150, True)):
                self.tree.heading(c, text=t)
                self.tree.column(c, width=ui.px(w), anchor="w", stretch=st)
            tsb = ttk.Scrollbar(tleft, orient="vertical", command=self.tree.yview)
            self.tree.configure(yscrollcommand=tsb.set)
            self.tree.pack(side="left", fill="both", expand=True)
            tsb.pack(side="right", fill="y")
            self.tree.bind("<<TreeviewSelect>>", lambda e: self._load_sheet_cfg())

            self._loading = False                 # 载入配置时不要回写

            right = ttk.Frame(mid, style="Card.TFrame")
            right.grid(row=0,column=1,sticky="nw",padx=(12,0))
            ttk.Label(right, text="主键列（Ctrl 多选）",
                      style="CardSub.TLabel").grid(row=0, column=0, sticky="w")
            kf = ttk.Frame(right, style="Card.TFrame")
            kf.grid(row=1, column=0, sticky="nw", pady=(2, 0))
            self.lst_key = tk.Listbox(kf, height=4, width=21, activestyle="none",
                                      exportselection=False, bd=1, relief="solid",
                                      highlightthickness=0, bg="#fbfcfe", fg=TEXT,
                                      selectbackground="#cfe2f8", selectforeground=TEXT,
                                      font=ui_font(10), selectmode="extended")
            key_scroll = ttk.Scrollbar(kf, orient="vertical", command=self.lst_key.yview)
            self.lst_key.configure(yscrollcommand=key_scroll.set)
            self.lst_key.pack(side="left", fill="both", expand=True)
            key_scroll.pack(side="right", fill="y")
            self.lst_key.bind("<<ListboxSelect>>", lambda e: self._save_sheet_cfg())

            ff = ttk.Frame(right, style="Card.TFrame")
            ff.grid(row=0, column=1, rowspan=2, sticky="nw", padx=(14, 0))

            def field(parent, label, initial, row, col, width=10):
                ttk.Label(parent, text=label, style="CardSub.TLabel").grid(
                    row=row * 2, column=col, sticky="w", padx=(0, 12))
                v = tk.StringVar(value=initial)
                ttk.Entry(parent, textvariable=v, width=width).grid(
                    row=row * 2 + 1, column=col, sticky="w", padx=(0, 12), pady=(0, 2))
                v.trace_add("write", lambda *_a: self._save_sheet_cfg())
                return v

            self.e_hdr = field(ff, "表头在第几行", "1", 0, 0, width=8)
            self.e_rows = field(ff, "保护行", "1", 0, 1, width=9)
            self.e_cols = field(ff, "保护列", "", 1, 0, width=8)
            self.e_rect = field(ff, "保护区域", "", 1, 1, width=9)

            def fit_keys(e):
                narrow=e.width<right.winfo_reqwidth()+ui.px(380)
                layout=(1,0) if narrow else (0,1)
                if getattr(mid,"_layout",None)!=layout:
                    mid._layout=layout
                    right.grid_configure(row=layout[0],column=layout[1],padx=(0 if narrow else 12,0),pady=(8 if narrow else 0,0))
            mid.bind("<Configure>",fit_keys)
            bar2 = ttk.Frame(f2, style="Card.TFrame")
            bar2.pack(fill="x", pady=(6, 0))
            ttk.Button(bar2, text="应用到所有工作表",
                       command=self._apply_cfg_to_all).pack(side="left")
            ttk.Button(bar2, text="恢复默认",
                       command=self._reset_cfg).pack(side="left", padx=8)
            self.untitled_var = tk.BooleanVar(value=True)
            ttk.Checkbutton(
                bar2, variable=self.untitled_var,
                text="无表头列按列位置取数",
                style="Card.TCheckbutton").pack(side="left", padx=(10, 0))
            bar2b = ttk.Frame(f2, style="Card.TFrame")
            bar2b.pack(fill="x", pady=(4, 0))
            self.append_var = tk.BooleanVar(value=True)
            ttk.Checkbutton(
                bar2b, variable=self.append_var,
                text="将来源表新增的列追加到原表右侧",
                style="Card.TCheckbutton").pack(side="left")

            # 只写差异（默认开）；标红/底纹是它的下级选项，两个可以同时开
            bar_oc = ttk.Frame(f2, style="Card.TFrame")
            bar_oc.pack(fill="x", pady=(6, 0))
            self.only_changed_var = tk.BooleanVar(value=True)
            ttk.Checkbutton(
                bar_oc, variable=self.only_changed_var,
                text="仅更新与主表不同的单元格",
                style="Card.TCheckbutton").pack(side="left")

            bar3 = ttk.Frame(f2, style="Card.TFrame")
            bar3.pack(fill="x", pady=(2, 0))
            ttk.Label(bar3, text="    把修正过的格子标出来：",
                      style="Card.TLabel").pack(side="left")
            self.mark_font_var = tk.BooleanVar(value=False)
            self.chk_mark_font = ttk.Checkbutton(
                bar3, variable=self.mark_font_var, text="字体变红",
                style="Card.TCheckbutton")
            self.chk_mark_font.pack(side="left", padx=(6, 14))
            self.mark_fill_var = tk.BooleanVar(value=False)
            self.chk_mark_fill = ttk.Checkbutton(
                bar3, variable=self.mark_fill_var, text="单元格底色",
                style="Card.TCheckbutton")
            self.chk_mark_fill.pack(side="left")
            self.mark_color_var = tk.StringVar(value=xlsxrw.MARK_COLORS[0][0])
            self.cmb_mark_color = ttk.Combobox(
                bar3, textvariable=self.mark_color_var, width=6, state="disabled",
                values=[c[0] for c in xlsxrw.MARK_COLORS])
            self.cmb_mark_color.pack(side="left", padx=(4, 0))

            def _mark_ui(*_a):
                on = bool(self.only_changed_var.get())
                for w in (self.chk_mark_font, self.chk_mark_fill):
                    w.configure(state="normal" if on else "disabled")
                self.cmb_mark_color.configure(
                    state="readonly" if (on and self.mark_fill_var.get())
                    else "disabled")
            self.only_changed_var.trace_add("write", _mark_ui)
            self.mark_fill_var.trace_add("write", _mark_ui)
            _mark_ui()

            # 来源里有、主表没有的主键：接到表尾
            bar3b = ttk.Frame(f2, style="Card.TFrame")
            bar3b.pack(fill="x", pady=(4, 0))
            self.newkey_var = tk.BooleanVar(value=False)
            ttk.Checkbutton(
                bar3b, variable=self.newkey_var,
                text="把原表没有的新主键追加到表尾（仅确认有新增记录时勾选）",
                style="Card.TCheckbutton").pack(side="left")

            bar4 = ttk.Frame(f2, style="Card.TFrame")
            bar4.pack(fill="x")
            self.allow_var = tk.BooleanVar(value=False)
            ttk.Checkbutton(
                bar4, variable=self.allow_var,
                text="冲突时采用第一份有效反馈并标记（默认暂停生成）",
                style="Card.TCheckbutton").pack(side="left")

            # ---------------- 存读配置（勾选后才出现按钮）
            bar_cfg = ttk.Frame(f2, style="Card.TFrame")
            self.bar_cfg = bar_cfg
            bar_cfg.pack(fill="x", pady=(6, 0))
            self.cfg_open = tk.BooleanVar(value=False)
            ttk.Checkbutton(
                bar_cfg, variable=self.cfg_open,
                text="存读配置（把这套多表设置存成 .json，下次一键载入）",
                style="Card.TCheckbutton",
                command=self._toggle_cfg).pack(side="left")

            self.cfgbox = ttk.Frame(f2, style="Card.TFrame")
            rowc = ttk.Frame(self.cfgbox, style="Card.TFrame")
            rowc.pack(fill="x", pady=(4, 0))
            ttk.Button(rowc, text="导出配置…",
                       command=self.export_config).pack(side="left")
            ttk.Button(rowc, text="导入配置…",
                       command=self.import_config).pack(side="left", padx=6)
            ttk.Label(rowc,
                      text="存的是：每张表的主键、表头行、保护区，以及下面这些开关。",
                      style="CardSub.TLabel").pack(side="left", padx=8)

            # ---------------- 只取指定几列（勾选后才出现输入框）
            bar_pick = ttk.Frame(f2, style="Card.TFrame")
            self.bar_pick = bar_pick
            bar_pick.pack(fill="x", pady=(6, 0))
            self.pick_open = tk.BooleanVar(value=False)
            ttk.Checkbutton(
                bar_pick, variable=self.pick_open,
                text="只取指定几列（只把这几列追加到原始表格最右边）",
                style="Card.TCheckbutton",
                command=self._toggle_pick).pack(side="left")

            self.pickbox = ttk.Frame(f2, style="Card.TFrame")
            rowp = ttk.Frame(self.pickbox, style="Card.TFrame")
            rowp.pack(fill="x", pady=(4, 0))
            ttk.Label(rowp,
                      text="填来源表的列名（逗号隔开，如：联系人,备注）：",
                      style="Card.TLabel").pack(side="left")
            self.pick_var = tk.StringVar()
            ttk.Entry(rowp, textvariable=self.pick_var, width=40).pack(side="left", padx=6)
            ttk.Label(self.pickbox,
                      text="填了以后就只把这几列追加到原始表格最右边，主表原有的列一个字节都不动；"
                           "来源表也有同名列时，取来的那份叫「列名（来源）」。"
                           "行数/主键/保护区、冲突与标红规则照旧生效。",
                      style="CardSub.TLabel", wraplength=ui.px(880)).pack(anchor="w", pady=(2, 0))
            ttk.Label(f2, text="表头在第几行：第 1 行是“填表说明”就填 2、3……，表头行以上不写入。"
                               "保护行如 1,2 或 1-3，保护列如 A,B，区域如 C3:D10；"
                               "主键列永远受保护。主键重复且无法唯一定位时保留原值，"
                               "并在结果里用浅黄底标出。",
                      style="CardSub.TLabel", wraplength=ui.px(880)).pack(anchor="w", pady=(6, 0))

            # ---------------- 第 3 步
            f3 = ttk.LabelFrame(outer, text=" 第 3 步  添加被合并表（他人交回的文件，可多选） ",
                                style="Card.TLabelframe", padding=12)
            f3.pack(fill="both", expand=True, pady=(12, 0))
            row2 = ttk.Frame(f3, style="Card.TFrame")
            row2.pack(fill="x")
            ttk.Button(row2, text="添加被合并文件…", style="Accent.TButton",
                       command=self.add_sources).pack(side="left")
            ttk.Button(row2, text="移除选中", command=self.remove_source).pack(side="left",
                                                                             padx=6)
            ttk.Button(row2, text="清空", command=self.clear_sources).pack(side="left")
            ttk.Label(row2, text="　来源用哪张工作表：", style="Card.TLabel").pack(side="left")
            self.src_sheet_var = tk.StringVar(value=AUTO_SHEET)
            self.cmb_src_sheet = ttk.Combobox(row2, textvariable=self.src_sheet_var,
                                              state="readonly", width=22,
                                              values=[AUTO_SHEET])
            self.cmb_src_sheet.pack(side="left")
            ttk.Label(f3, text="把每个人交回来的表都加进来（可一次多选）。某格被两个人填了"
                               "不同内容时，程序会停下来告诉你是哪里的问题。",
                      style="CardSub.TLabel", wraplength=ui.px(880)).pack(anchor="w", pady=(8, 0))

            lf = ttk.Frame(f3, style="Card.TFrame")
            lf.pack(fill="both", expand=True, pady=(10, 0))
            self.lst = tk.Listbox(lf, height=4, activestyle="none", bd=1, relief="solid",
                                  highlightthickness=0, bg="#fbfcfe", fg=TEXT,
                                  selectbackground="#cfe2f8", selectforeground=TEXT,
                                  font=ui_font(10), selectmode="extended")
            sb = ttk.Scrollbar(lf, orient="vertical", command=self.lst.yview)
            self.lst.configure(yscrollcommand=sb.set)
            self.lst.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")

            # ---------------- 底部（固定在窗口底部，不跟着滚动）
            bottom = ttk.Frame(fixed)
            bottom.pack(fill="x")
            self.bottom = bottom
            self.btn_run = ttk.Button(bottom, text="开始手动合并", style="Big.TButton",
                                      command=self.do_merge)
            self.btn_run.pack(side="left")
            self.out_dir = None
            self.btn_out = ttk.Button(bottom, text="输出到…", command=self.pick_out_dir)
            self.btn_out.pack(side="left", padx=(10, 0))
            self.btn_open = ttk.Button(bottom, text="打开结果", state="disabled",
                                       command=self.open_result)
            self.btn_open.pack(side="left", padx=10)
            self.btn_folder = ttk.Button(bottom, text="打开所在文件夹", state="disabled",
                                         command=self.open_folder)
            self.btn_folder.pack(side="left")

            self.status = tk.StringVar(value="先选原表，或带入自动匹配页已选的文件。")
            ttk.Label(fixed, textvariable=self.status, style="Sub.TLabel").pack(
                anchor="w", pady=(6, 0))

            root.protocol('WM_DELETE_WINDOW',self.request_close)
            self.switch_page('home')
            root.update_idletasks()
            w, h = root.winfo_width(), root.winfo_height()
            x = max(0, (root.winfo_screenwidth() - w) // 2)
            y = max(0, (root.winfo_screenheight() - h) // 3)
            root.geometry("+%d+%d" % (x, y))

        def request_close(self):
            if (self.auto_page is not None and self.auto_page.busy()) or self.btn_run.instate(['disabled']) or any(
                getattr(child,'task_busy',lambda:False)() for child in self.root.winfo_children()):
                messagebox.showinfo(APP_NAME,'仍有任务在处理，请完成后再退出。',parent=self.root)
                return
            self.root.destroy()

        def switch_page(self, name):
            if name not in ('home','auto','manual'):return
            if (self.auto_page is not None and self.auto_page.busy()) or self.btn_run.instate(['disabled']):
                messagebox.showinfo(APP_NAME,'当前任务仍在处理，请完成后再切换。',parent=self.root)
                return
            if name=='auto' and self.auto_page is None:
                import join_ui
                self.auto_page=ttk.Frame(self.root)
                join_ui.show(self.root,self,host=self.auto_page)
            for f in (self.home,self.nav,self.manual_page,self.auto_page):
                if f is not None:f.pack_forget()
            self.current=name
            if name=='home':
                self.home.pack(fill='both',expand=True)
                self.home.view.focus_set()
            else:
                self.last_merge=name
                self.nav.pack(side='top',fill='x')
                for n,b in self.modes.items():
                    b.configure(style='Accent.TButton' if n==name else 'TButton')
                work=self.auto_page if name=='auto' else self.manual_page
                work.pack(fill='both',expand=True)
                self.modes[name].focus_set()
                if name=='manual':self.root.after_idle(self._update_scroll)
            return 'break'

        def standalone_source(self):
            if self.auto_page is None:
                messagebox.showinfo(APP_NAME,'先在自动匹配页选择原表及来源。')
                return
            p,items=self.auto_page.selection()
            if not p:
                messagebox.showinfo(APP_NAME,'自动匹配页还没有原表。')
                return
            if self.base_path or self.src_paths:
                if not messagebox.askokcancel('带入文件','将替换手动页当前的文件选择，重新设置工作表、主键和保护区。原文件不变。',parent=self.root):return
            if not self.load_base(p):return
            self.clear_sources()
            self.src_sheet_var.set(AUTO_SHEET)
            self.cmb_src_sheet.configure(values=[AUTO_SHEET])
            files=[f for f in items if os.path.isfile(f)]
            self._add_paths(files)
            self.status.set('已带入原表和 %d 个来源文件。请核对主键及保护范围。'%len(self.src_paths))
            if len(files)!=len(items):
                messagebox.showinfo('带入文件','手动合并仅带入单独选择的文件，目录未导入。可用“添加被合并文件”多选，或返回自动匹配扫描目录。',parent=self.root)

        def independent_tool(self,kind):
            # Each dialog gets an independent context even if the manual form is populated.
            import copy
            titles={'append':'选择接收追加数据的主表','split':'选择要拆分的表格'}
            kw={}
            start=_safe_initialdir(open_dir())
            if start:kw['initialdir']=start
            p=filedialog.askopenfilename(title=titles[kind],parent=self.root,
                    filetypes=[('Excel 工作簿','*.xlsx *.XLSX *.xlsm *.XLSM *.et *.ET *.xls *.XLS'),('所有文件','*')],**kw)
            if not p:return
            try:
                book=xlsxrw.Book(p)
                try:names=book.sheet_names()
                finally:book.close()
            except Exception as e:
                messagebox.showerror(APP_NAME,str(e),parent=self.root);return
            if not names:
                messagebox.showwarning(APP_NAME,'没有可用的工作表。',parent=self.root);return
            remember_dir(p)
            tool=copy.copy(self)
            tool.base_path=p
            tool.base_sheet_names=names
            tool.chosen_sheets=names[:1]
            tool.sheet_cfg={}
            tool._hdr_cache={}
            tool.out_dir=None
            tool.src_paths=[]
            tool.result_path=None
            tool.status=tk.StringVar(self.root,value='')
            return {'split':tool.split_dialog,'append':tool.append_dialog}[kind]()

        # ---------------- 小部件
        def _labeled_entry(self, parent, label, initial, var=None):
            row = ttk.Frame(parent, style="Card.TFrame")
            row.pack(fill="x", pady=3)
            ttk.Label(row, text=label, style="Card.TLabel", width=24).pack(side="left")
            var = var if var is not None else tk.StringVar(value=initial)
            ttk.Entry(row, textvariable=var, width=26).pack(side="left")
            return var

        # ---------------- 选择文件
        def pick_base(self):
            kw = {}
            d0 = _safe_initialdir(open_dir())
            if d0:
                kw["initialdir"] = d0
            p = filedialog.askopenfilename(
                title="选择原始表格（要填写的空表）",
                filetypes=[("Excel 文件", "*.xlsx *.xlsm *.xls *.et *.ET *.XLS *.XLSX *.XLSM"),
                           ("所有文件", "*.*")], **kw)
            if p:
                remember_dir(p)
                self.load_base(p)

        def load_base(self, p):
            try:
                book = xlsxrw.Book(p)
            except xlsxrw.XlsxError as e:
                messagebox.showerror(APP_NAME, str(e))
                return False
            self.analysis=None
            self.result_path=None
            self.btn_open.configure(state='disabled')
            self.btn_folder.configure(state='disabled')
            self.base_path = p
            self.base_sheet_names = book.sheet_names()
            book.close()
            self.sheet_cfg = {}
            self._hdr_cache = {}
            self._sel_sheet = None
            name = os.path.basename(p)
            self.lbl_base.configure(text=name, foreground=TEXT)
            # 默认只勾第一张；要合并别的（或几张）点「选择工作表…」自己挑
            self.chosen_sheets = self.base_sheet_names[:1]
            self._refresh_sheets_label()
            self.refresh_protect()
            self.status.set("已选择原始表格，接着添加要取数的表格。")
            return True

        def _refresh_sheets_label(self):
            if not self.base_sheet_names:
                self.lbl_sheets.configure(text="（请先选择原始表格）", foreground=MUTED)
                return
            chosen = self.chosen_sheets
            if not chosen:
                self.lbl_sheets.configure(text="请选择工作表",
                                          foreground=DANGER)
                return
            if len(chosen) == 1:
                text = chosen[0]
            elif len(chosen) == len(self.base_sheet_names):
                text = "全部 %d 张" % len(chosen)
            else:
                text = "%d 张：%s" % (len(chosen), "、".join(chosen))
            self.lbl_sheets.configure(text=text, foreground=TEXT)

        def pick_sheets(self):
            """弹一个小窗，勾选要合并的工作表（可只勾一张、勾几张、全勾）。"""
            if not self.base_sheet_names:
                messagebox.showinfo(APP_NAME, "请先选择「原始表格」。")
                return
            win = tk.Toplevel(self.root)
            win.title("选择要合并的工作表")
            win.configure(bg=CARD)
            win.transient(self.root)
            win.grab_set()
            ttk.Label(win, text="勾上要合并的工作表（可以勾好几张）：",
                      background=CARD, foreground=TEXT,
                      font=ui_font(10)).pack(anchor="w", padx=16, pady=(14, 8))
            picker = SheetPicker(win, style_prefix="Card", height=200)
            picker.pack(fill="both", expand=True, padx=16)
            picker.set_sheets(self.base_sheet_names, selected=self.chosen_sheets)

            bar = ttk.Frame(win, style="Card.TFrame")
            bar.pack(fill="x", padx=16, pady=12)
            ttk.Button(bar, text="全选",
                       command=lambda: picker.select_all()).pack(side="left")
            ttk.Button(bar, text="全不选",
                       command=lambda: picker.select_none()).pack(side="left", padx=6)

            def ok():
                chosen = picker.selected()
                if not chosen:
                    messagebox.showinfo(APP_NAME, "至少要勾一张工作表。", parent=win)
                    return
                self.chosen_sheets = chosen
                self._refresh_sheets_label()
                win.destroy()
                self.refresh_protect()

            ttk.Button(bar, text="取消", command=win.destroy).pack(side="right")
            ttk.Button(bar, text="确定", style="Accent.TButton",
                       command=ok).pack(side="right", padx=(0, 8))
            ui.window(win,420,400)
            # 不用 wait_visibility()：没有事件循环时它会一直卡住（自动化测试就卡在这）
            win.update_idletasks()
            win.deiconify()
            win.lift()
            win.focus_set()

        # ---------------- 每张表的主键 / 保护区
        @staticmethod
        def _cfg_default():
            return {"hdr": "1", "keys": [0], "rows": "", "cols": "", "rect": ""}

        def _ensure_cfg(self):
            for n in self.chosen_sheets:
                if n not in self.sheet_cfg:
                    self.sheet_cfg[n] = self._cfg_default()
            for n in list(self.sheet_cfg):
                if n not in self.chosen_sheets:
                    del self.sheet_cfg[n]
            if self._sel_sheet not in self.chosen_sheets:
                self._sel_sheet = self.chosen_sheets[0] if self.chosen_sheets else None

        def _hdr_of(self, sheet):
            cfg = self.sheet_cfg.get(sheet) or {}
            try:
                return max(1, int(str(cfg.get("hdr", "1")).strip() or 1))
            except ValueError:
                return 1

        def _headers_for(self, sheet):
            """读这张工作表在「表头在第几行」那一行的表头文字（带缓存）。"""
            hdr = self._hdr_of(sheet)
            ck = (sheet, hdr)
            if ck in self._hdr_cache:
                return self._hdr_cache[ck]
            try:
                book = xlsxrw.Book(self.base_path)
                sv = book.read_sheet(sheet)
                book.close()
            except xlsxrw.XlsxError:
                return []
            hb = min(hdr - 1, max(0, len(sv.rows) - 1))
            hs = [norm(h) or "" for h in sv.rows[hb]] if sv.rows else []
            self._hdr_cache[ck] = hs
            return hs

        @staticmethod
        def _zone_text(cfg):
            parts = []
            if cfg.get("rows"):
                parts.append("行 %s" % cfg["rows"])
            if cfg.get("cols"):
                parts.append("列 %s" % cfg["cols"])
            if cfg.get("rect"):
                parts.append("区 %s" % cfg["rect"])
            return " ".join(parts) or "无"

        def _refresh_tree(self):
            sel = self._sel_sheet
            self._loading = True
            try:
                for iid in self.tree.get_children():
                    self.tree.delete(iid)
                for n in self.chosen_sheets:
                    cfg = self.sheet_cfg.get(n) or self._cfg_default()
                    keys = cfg.get("keys") or []
                    hs = self._headers_for(n)
                    kt = " + ".join(hs[i] if i < len(hs) and hs[i]
                                    else "%s 列" % xlsxrw.index_to_col(i)
                                    for i in keys) or "（未选）"
                    self.tree.insert("", "end", iid=n,
                                     values=(n, kt, self._zone_text(cfg)))
                if sel and self.tree.exists(sel):
                    self.tree.selection_set(sel)
                    self.tree.focus(sel)
                elif self.chosen_sheets:
                    self._sel_sheet = self.chosen_sheets[0]
                    self.tree.selection_set(self._sel_sheet)
                    self.tree.focus(self._sel_sheet)
            finally:
                self._loading = False

        def _load_sheet_cfg(self):
            """把选中的那张表的设置装进右边控件。"""
            if self._loading:
                return
            sel = self.tree.selection()
            if not sel:
                return
            sheet = sel[0]
            self._sel_sheet = sheet
            cfg = self.sheet_cfg.setdefault(sheet, self._cfg_default())
            self._loading = True
            try:
                self.e_hdr.set(cfg.get("hdr", "1"))
                self.e_rows.set(cfg.get("rows", ""))
                self.e_cols.set(cfg.get("cols", ""))
                self.e_rect.set(cfg.get("rect", ""))
                self.lst_key.delete(0, "end")
                hs = self._headers_for(sheet)
                for i, h in enumerate(hs):
                    self.lst_key.insert("end", "%s. %s" % (
                        xlsxrw.index_to_col(i), h or "（空表头）"))
                for i in cfg.get("keys") or []:
                    if 0 <= i < len(hs):
                        self.lst_key.selection_set(i)
            finally:
                self._loading = False
            self._refresh_base_info()

        def _save_sheet_cfg(self):
            """把右边控件的改动写回当前那张表。"""
            if self._loading or not self._sel_sheet:
                return
            cfg = self.sheet_cfg.setdefault(self._sel_sheet, self._cfg_default())
            cfg["hdr"] = self.e_hdr.get().strip() or "1"
            cfg["rows"] = self.e_rows.get().strip()
            cfg["cols"] = self.e_cols.get().strip()
            cfg["rect"] = self.e_rect.get().strip()
            keys = sorted(self.lst_key.curselection())
            cfg["keys"] = [i for i in keys]
            # 表头行号改了，主键候选和树里的名字都要跟着变
            ck = (self._sel_sheet, self._hdr_of(self._sel_sheet))
            if ck not in self._hdr_cache:
                self._reload_keys()
            self._refresh_tree_row()

        def _refresh_tree_row(self):
            n = self._sel_sheet
            if not n or not self.tree.exists(n):
                return
            cfg = self.sheet_cfg.get(n) or {}
            keys = cfg.get("keys") or []
            hs = self._headers_for(n)
            kt = " + ".join(hs[i] if i < len(hs) and hs[i]
                            else "%s 列" % xlsxrw.index_to_col(i)
                            for i in keys) or "（未选）"
            self.tree.item(n, values=(n, kt, self._zone_text(cfg)))

        def _reload_keys(self):
            """表头行号变了：重建主键候选（尽量保留原来选中的列）。"""
            n = self._sel_sheet
            if not n:
                return
            old = list(self.sheet_cfg.get(n, {}).get("keys") or [])
            hs = self._headers_for(n)
            self._loading = True
            try:
                self.lst_key.delete(0, "end")
                for i, h in enumerate(hs):
                    self.lst_key.insert("end", "%s. %s" % (
                        xlsxrw.index_to_col(i), h or "（空表头）"))
                keep = [i for i in old if i < len(hs)] or ([0] if hs else [])
                for i in keep:
                    self.lst_key.selection_set(i)
            finally:
                self._loading = False
            self.sheet_cfg[n]["keys"] = keep

        def _apply_cfg_to_all(self):
            if not self._sel_sheet:
                return
            src = dict(self.sheet_cfg.get(self._sel_sheet) or self._cfg_default())
            for n in self.chosen_sheets:
                if n != self._sel_sheet:
                    self.sheet_cfg[n] = dict(src)
            self._refresh_tree()
            self.status.set("已把「%s」的主键与保护区设置套用到全部 %d 张工作表。"
                            % (self._sel_sheet, len(self.chosen_sheets)))

        def _reset_cfg(self):
            if not self._sel_sheet:
                return
            self.sheet_cfg[self._sel_sheet] = self._cfg_default()
            self._refresh_tree()
            self._load_sheet_cfg()

        def _refresh_base_info(self):
            if not self.base_path or not self._sel_sheet:
                return
            try:
                book = xlsxrw.Book(self.base_path)
                sv = book.read_sheet(self._sel_sheet)
                book.close()
            except xlsxrw.XlsxError as e:
                self.lbl_base_info.configure(text=str(e))
                return
            hs = self._headers_for(self._sel_sheet)
            info = "「%s」%d 行 × %d 列　｜　表头（第 %d 行）：%s" % (
                self._sel_sheet, len(sv.rows), sv.width(), self._hdr_of(self._sel_sheet),
                " / ".join(h for h in hs if h)[:70])
            if len(self.chosen_sheets) > 1:
                info += "　｜　要合并 %d 张" % len(self.chosen_sheets)
            self.lbl_base_info.configure(text=info)

        def refresh_protect(self):
            """换了原始表格/工作表后，重建“每张表的主键与保护区”列表。"""
            self.base_headers = []
            self._hdr_cache.clear()
            self._ensure_cfg()
            self._refresh_tree()
            if self.chosen_sheets:
                self._load_sheet_cfg()
            self._refresh_sheets_label()

        def add_sources(self):
            kw = {}
            d0 = _safe_initialdir(open_dir())
            if d0:
                kw["initialdir"] = d0
            ps = filedialog.askopenfilenames(
                title="添加被合并表（可多选）",
                filetypes=[("Excel 文件", "*.xlsx *.xlsm *.xls *.et *.ET *.XLS *.XLSX *.XLSM"),
                           ("所有文件", "*.*")], **kw)
            if ps:
                remember_dir(ps[0])
                self._add_paths(list(ps))

        def _add_paths(self, ps):
            added = 0
            names = set()
            for p in ps:
                if os.path.abspath(p) == os.path.abspath(self.base_path or ""):
                    continue
                if p in self.src_paths:
                    continue
                self.src_paths.append(p)
                try:
                    size = "%s" % human_size(os.path.getsize(p))
                except OSError:
                    size = "?"
                self.lst.insert("end", "%s    (%s)" % (os.path.basename(p), size))
                added += 1
                try:
                    book = xlsxrw.Book(p)
                    names.update(book.sheet_names())
                    book.close()
                except xlsxrw.XlsxError as e:
                    messagebox.showwarning(APP_NAME, str(e))
            if names:
                self.cmb_src_sheet.configure(values=[AUTO_SHEET] + sorted(names))
            if added:
                self.status.set("已添加 %d 份来源表格（共 %d 份）。"
                                % (added, len(self.src_paths)))

        def remove_source(self):
            for i in reversed(list(self.lst.curselection())):
                self.lst.delete(i)
                del self.src_paths[i]

        def clear_sources(self):
            self.lst.delete(0, "end")
            self.src_paths = []

        def _update_scroll(self):
            """内容比窗口高才显示滚动条（带重入保护，避免 Configure 死循环）。"""
            if self._scroll_busy:
                return
            self._scroll_busy = True
            try:
                box = self.canvas.bbox("all")
                if not box:
                    return
                w = self.canvas.winfo_width()
                if w > 1:
                    try:
                        cur = int(self.canvas.itemcget(self._outer_id, "width") or 0)
                    except (ValueError, tk.TclError):
                        cur = 0
                    if abs(cur - w) > 1:
                        self.canvas.itemconfigure(self._outer_id, width=w)
                self.canvas.configure(scrollregion=box)
                need = box[3]
                taller = need > self.canvas.winfo_height() + 2
                if taller and not self.vsb.winfo_ismapped():
                    self.vsb.pack(side="right", fill="y")
                elif not taller and self.vsb.winfo_ismapped():
                    self.vsb.pack_forget()
                    self.canvas.yview_moveto(0)
            finally:
                self._scroll_busy = False

        def _on_wheel(self, ev):
            if self.current!='manual' or isinstance(ev.widget,(tk.Listbox,ttk.Treeview,ttk.Combobox)):return
            try:
                box = self.canvas.bbox("all")
            except tk.TclError:
                return
            if not box or box[3] <= self.canvas.winfo_height() + 2:
                return
            delta = getattr(ev, "delta", 0)
            step = {4:-1,5:1}.get(getattr(ev,'num',None),int(-delta/120) if delta else 0)
            if step:
                self.canvas.yview_scroll(step * 2, "units")

        # ---------------- 说明
        def _planned_out(self, an):
            """按 commit 的命名规则算一下“本来要写到哪”，只用于诊断显示。"""
            import datetime
            try:
                d = os.path.dirname(os.path.abspath(an.base_path))
                stem = os.path.splitext(os.path.basename(an.base_path))[0]
                stamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
                return os.path.join(d, u"%s_合并结果_%s.xlsx" % (stem, stamp))
            except Exception:
                return u""

        def open_log(self):
            """把日志直接打开给人看。"""
            p = _log_path()
            if not os.path.exists(p):
                messagebox.showinfo(APP_NAME, u"还没有日志：\n%s" % p)
                return
            try:
                if os.name == "nt":
                    os.startfile(p)
                else:
                    import subprocess
                    subprocess.Popen(["xdg-open", p])
            except Exception as e:
                messagebox.showinfo(APP_NAME, u"日志在这里：\n%s\n\n（打开失败：%s）"
                                    % (p, str(e)[:120]))

        def show_dir_setting(self):
            """设置“选文件时默认打开哪个目录”。"""
            win = tk.Toplevel(self.root)
            win.title("默认目录")
            win.configure(bg=BG)
            win.transient(self.root)
            win.resizable(False, False)
            body = ttk.Frame(win, padding=18)
            body.pack(fill="both", expand=True)

            ttk.Label(body, text="选文件时，默认打开这个文件夹：",
                      font=ui_font(11, bold=True)).pack(anchor="w")
            cur = tk.StringVar()
            mode = tk.StringVar()
            row = ttk.Frame(body)
            row.pack(fill="x", pady=(8, 4))
            ttk.Entry(row, textvariable=cur, width=48,
                      state="readonly").pack(side="left")
            ttk.Label(body, textvariable=mode, style="Sub.TLabel",
                      wraplength=ui.px(520), justify="left").pack(anchor="w", pady=(2, 6))
            ttk.Label(body,
                      text="选表和选文件夹都从这里打开，未设置时跟随上次位置。输出目录可另选。",
                      style="Sub.TLabel", wraplength=ui.px(520),
                      justify="left").pack(anchor="w", pady=(0, 10))

            def refresh():
                """把“当前是固定目录还是跟随上次”说清楚，别让人猜。"""
                fixed = _load_state().get("open_dir")
                cur.set(open_dir())
                if fixed:
                    if _unreachable(fixed):
                        mode.set(u"当前状态：已固定为「%s」，但这个文件夹现在打不开，"
                                 u"暂时改用「%s」。" % (fixed, open_dir()))
                    else:
                        mode.set(u"当前状态：已固定为「%s」。" % fixed)
                else:
                    mode.set(u"当前状态：跟随上次选文件的位置（现在是「%s」）。"
                             % open_dir())

            def choose():
                kw = {}
                d0 = _safe_initialdir(cur.get() or open_dir())
                if d0:
                    kw["initialdir"] = d0
                d = filedialog.askdirectory(title="选一个文件夹", **kw)
                if not d:
                    return
                if set_open_dir(d):
                    refresh()
                    self.status.set("默认目录已设为：%s" % d)
                else:
                    messagebox.showerror(APP_NAME, "这个设置存不下来（没有写权限）。")

            def reset():
                if not set_open_dir(None):
                    messagebox.showerror(APP_NAME, "这个设置存不下来（没有写权限）。")
                    return
                refresh()
                self.status.set("已恢复为“跟随上次选文件的位置”。")

            btns = ttk.Frame(body)
            btns.pack(fill="x", pady=(6, 0))
            ttk.Button(btns, text="选择文件夹…", command=choose,
                       style="Accent.TButton").pack(side="left")
            ttk.Button(btns, text="跟随上次的位置", command=reset).pack(
                side="left", padx=8)
            ttk.Button(btns, text="关闭", command=win.destroy).pack(side="right")
            refresh()
            # 不写死高度：不同系统/字体的字高不一样（UOS 的文泉驿比 Windows 高），
            # 写死会把「当前状态」或按钮裁掉。宽度用内容的自然宽度，位置放到主窗口中间。
            win.update_idletasks()
            try:
                bw = win.winfo_reqwidth()
                bh = win.winfo_reqheight()
                px = self.root.winfo_rootx() + (self.root.winfo_width() - bw) // 2
                py = self.root.winfo_rooty() + (self.root.winfo_height() - bh) // 3
                win.geometry("+%d+%d" % (max(0, px), max(0, py)))
            except Exception:
                pass

        def _after_toggle(self):
            """控件显隐后重排滚动区，尽量让刚展开的那块露出来。"""
            try:
                self.root.update_idletasks()
                self._update_scroll()
                self.canvas.yview_moveto(1.0)
            except Exception:
                pass

        def _toggle_cfg(self):
            if self.cfg_open.get():
                self.cfgbox.pack(fill="x", pady=(2, 0), after=self.bar_cfg)
            else:
                self.cfgbox.pack_forget()
            self._after_toggle()

        def _toggle_pick(self):
            if self.pick_open.get():
                self.pickbox.pack(fill="x", pady=(2, 0), after=self.bar_pick)
            else:
                self.pickbox.pack_forget()
            self._after_toggle()

        # ---- 配置存/读（每张表的主键、保护区与各开关）
        def _cfg_snapshot(self):
            self._ensure_cfg()
            self._save_sheet_cfg()
            sheets = {}
            for name in self.chosen_sheets:
                cfg = self.sheet_cfg.get(name) or self._cfg_default()
                sheets[name] = dict(cfg)
            return {
                "app": "excel-merge",
                "version": APP_VER,
                "options": {
                    "fill_untitled": bool(self.untitled_var.get()),
                    "append_cols": bool(self.append_var.get()),
                    "only_changed": bool(self.only_changed_var.get()),
                    "mark_font": bool(self.mark_font_var.get()),
                    "mark_fill": bool(self.mark_fill_var.get()),
                    "mark_color": self.mark_color_var.get(),
                    "append_new_keys": bool(self.newkey_var.get()),
                    "allow_conflicts": bool(self.allow_var.get()),
                    "pick_enabled": bool(self.pick_open.get()),
                    "pick_cols": self.pick_var.get().strip(),
                    "source_sheet": self.src_sheet_var.get(),
                },
                "sheets": sheets,
            }

        def export_config(self):
            if not self.chosen_sheets:
                messagebox.showwarning(
                    "还没有工作表",
                    "先在「选择工作表…」里挑出要合并的工作表，再来存配置。",
                    parent=self.root)
                return
            stem = os.path.splitext(os.path.basename(self.base_path or ""))[0]
            kw = {}
            d0 = _safe_initialdir(_open_dir_for_dialog())
            if d0:
                kw["initialdir"] = d0
            p = filedialog.asksaveasfilename(
                title="配置存到哪", parent=self.root, defaultextension=".json",
                initialfile=(stem or "合并") + "_合并配置.json",
                filetypes=[("配置文件", "*.json"), ("所有文件", "*.*")], **kw)
            if not p:
                return
            data = self._cfg_snapshot()
            try:
                with open(p, "w", encoding="utf-8") as fh:
                    json.dump(data, fh, ensure_ascii=False, indent=2)
            except Exception as e:
                messagebox.showerror("存不下来", "写配置文件失败：\n%s" % e,
                                     parent=self.root)
                return
            self.status.set("配置已存到：%s" % p)

        def import_config(self):
            kw = {}
            d0 = _safe_initialdir(_open_dir_for_dialog())
            if d0:
                kw["initialdir"] = d0
            p = filedialog.askopenfilename(
                title="选一个配置文件", parent=self.root,
                filetypes=[("配置文件", "*.json"), ("所有文件", "*.*")], **kw)
            if not p:
                return
            try:
                with open(p, "r", encoding="utf-8") as fh:
                    data = json.load(fh)
            except Exception as e:
                messagebox.showerror("读不出来", "这个文件不是本程序的配置：\n%s" % e,
                                     parent=self.root)
                return
            if not isinstance(data, dict) or data.get("app") != "excel-merge":
                messagebox.showerror(
                    "不是本程序的配置",
                    "这个 .json 不是「Excel 合并工具」导出的配置，\n"
                    "里面看不到 \"app\": \"excel-merge\"。", parent=self.root)
                return

            opts = data.get("options") or {}
            try:
                if "fill_untitled" in opts:
                    self.untitled_var.set(bool(opts["fill_untitled"]))
                if "append_cols" in opts:
                    self.append_var.set(bool(opts["append_cols"]))
                if "only_changed" in opts:
                    self.only_changed_var.set(bool(opts["only_changed"]))
                if "mark_font" in opts:
                    self.mark_font_var.set(bool(opts["mark_font"]))
                if "mark_fill" in opts:
                    self.mark_fill_var.set(bool(opts["mark_fill"]))
                if "mark_color" in opts:
                    self.mark_color_var.set(str(opts["mark_color"]))
                if "append_new_keys" in opts:
                    self.newkey_var.set(bool(opts["append_new_keys"]))
                if "allow_conflicts" in opts:
                    self.allow_var.set(bool(opts["allow_conflicts"]))
                if "pick_cols" in opts or "pick_enabled" in opts:
                    text = str(opts.get("pick_cols") or "")
                    self.pick_var.set(text)
                    want = bool(opts.get("pick_enabled", bool(text.strip())))
                    self.pick_open.set(want)
                    self._toggle_pick()
                ss = opts.get("source_sheet")
                if ss:
                    vals = list(self.cmb_src_sheet.cget("values") or [])
                    if ss in vals:
                        self.src_sheet_var.set(ss)
            except Exception:
                pass

            self._ensure_cfg()
            got, missing = 0, []
            for name, cfg in (data.get("sheets") or {}).items():
                if name not in self.chosen_sheets:
                    missing.append(name)
                    continue
                if not isinstance(cfg, dict):
                    continue
                base = self._cfg_default()
                base.update({
                    "hdr": str(cfg.get("hdr", base["hdr"])),
                    "keys": [int(x) for x in (cfg.get("keys") or [])],
                    "rows": str(cfg.get("rows", "")),
                    "cols": str(cfg.get("cols", "")),
                    "rect": str(cfg.get("rect", "")),
                })
                self.sheet_cfg[name] = base
                got += 1
            if self.base_path:
                self._refresh_tree()
                if self.chosen_sheets:
                    try:
                        self.tree.selection_set(self.chosen_sheets[0])
                        self._load_sheet_cfg()
                    except Exception:
                        pass
            msg = "配置已载入：%d 张工作表的设置已应用。" % got
            if missing:
                msg += ("\n\n这些表不在当前选择里，已跳过：%s\n"
                        "（先点「选择工作表…」把它们勾上，再导入一次即可。）"
                        % "、".join(missing[:10]))
            self.status.set(msg.replace("\n\n", " ").replace("\n", " "))
            if missing:
                messagebox.showinfo("配置已载入（部分）", msg, parent=self.root)

        def show_help(self):
            import help_window
            return help_window.show(self.root,self.current,ui_font,APP_VER)

        def _first_help_popup(self):
            """首次启动自动弹一次使用说明，之后不再打扰。"""
            if not getattr(self, "first_help", False):
                return
            self.first_help = False
            try:
                self.show_help()
            except Exception:
                traceback.print_exc()
                return
            mark_help_seen()

        # ---------------- 冲突窗口
        def show_conflicts(self, an):
            win = tk.Toplevel(self.root)
            win.title("发现冲突 —— 未生成结果文件")
            ui.window(win,1180,640)
            win.configure(bg=CARD)
            win.transient(self.root)
            diff = [c for c in an.conflicts if c.kind == "diff"]
            same = [c for c in an.conflicts if c.kind == "same"]

            top = ttk.Frame(win, padding=(16, 12))
            top.pack(fill="x")
            ttk.Label(top, text="发现 %d 处冲突（值不同 %d 处，同值 %d 处）。"
                                % (len(an.conflicts), len(diff), len(same)),
                      foreground=DANGER, background=CARD,
                      font=ui_font(11, True)).pack(anchor="w")
            ttk.Label(top, text="为保证数据准确，本次没有生成任何结果文件。",
                      foreground=DANGER, background=CARD, font=ui_font(10, True)
                      ).pack(anchor="w", pady=(2, 0))
            sub = ("请按下面的行号核对原始表格，或让填表人确认后重新合并。"
                   "可以先「复制清单」发给相关的人。")
            ttk.Label(top, text=sub, foreground=MUTED, background=CARD,
                      font=ui_font(9)).pack(anchor="w", pady=(6, 0))

            cols = ("sheet", "row", "key", "col", "kind", "a", "b")
            frame = ttk.Frame(win)
            frame.pack(fill="both", expand=True, padx=8)
            tree = ttk.Treeview(frame, columns=cols, show="headings", height=14)
            heads = ["工作表", "行号", "主键", "列", "类型",
                     "来源一（文件 · 第N行）", "来源二（文件 · 第N行）"]
            widths = [90, 50, 170, 100, 80, 300, 300]
            for c, t, w in zip(cols, heads, widths):
                tree.heading(c, text=t)
                tree.column(c, width=ui.px(w), anchor="w",
                            stretch=(c in ("a", "b")))
            for cf in an.conflicts:
                row = [cf.sheet, str(cf.row + 1), cf.key, cf.col_name,
                       "异值冲突" if cf.kind == "diff" else "同值重复",
                       self._fmt_origin(cf.a), self._fmt_origin(cf.b)]
                tree.insert("", "end", values=row)
            vsb = ttk.Scrollbar(frame, orient="vertical", command=tree.yview)
            tree.configure(yscrollcommand=vsb.set)
            tree.pack(side="left", fill="both", expand=True)
            vsb.pack(side="right", fill="y")

            bar = ttk.Frame(win, padding=(12, 10))
            bar.pack(fill="x")

            def as_text():
                lines = ["工作表\t行号\t主键\t列\t类型\t来源一\t来源二"]
                for cf in an.conflicts:
                    lines.append("\t".join([
                        cf.sheet, str(cf.row + 1), cf.key, cf.col_name,
                        "异值冲突" if cf.kind == "diff" else "同值重复",
                        self._fmt_origin(cf.a), self._fmt_origin(cf.b)]))
                return "\n".join(lines)

            def copy_all():
                self.root.clipboard_clear()
                self.root.clipboard_append(as_text())
                messagebox.showinfo(APP_NAME, "冲突清单已复制到剪贴板。", parent=win)

            def save_txt():
                p = filedialog.asksaveasfilename(
                    parent=win, title="保存冲突清单", defaultextension=".txt",
                    filetypes=[("文本文件", "*.txt")],
                    initialfile="冲突清单.txt")
                if p:
                    with open(p, "w", encoding="utf-8-sig") as fh:
                        fh.write(as_text())
                    messagebox.showinfo(APP_NAME, "已保存。", parent=win)

            ttk.Button(bar, text="复制清单", command=copy_all).pack(side="left")
            ttk.Button(bar, text="保存清单…", command=save_txt).pack(side="left", padx=8)

            def allow_anyway():
                """照样生成：每一处冲突都保留第一份取值，并在报告里标出来。"""
                if not messagebox.askyesno(
                        APP_NAME,
                        "仍然生成结果文件吗？\n\n"
                        "冲突的格子会保留「来源一」的值，"
                        "合并报告里这些行会标成「冲突（已放行）」，"
                        "并把两边的内容并排列出来，方便你事后核对。",
                        parent=win):
                    return
                win.destroy()
                self.allow_var.set(True)
                self.do_merge()

            ttk.Button(bar, text="仍然生成（标注放行）",
                       command=allow_anyway).pack(side="left", padx=16)
            ttk.Button(bar, text="关闭", command=win.destroy).pack(side="right")

        @staticmethod
        def _fmt_origin(x):
            if not x:
                return ""
            return "%s（第 %d 行 → %s）" % (x[0], x[1] + 1, x[2])

        # ---------------- 合并
        def _collect_args(self):
            if not self.base_path:
                raise MergeError("请先选择原始表格。")
            if not self.src_paths:
                raise MergeError("请至少添加一份要取数的表格。")
            src_sheet = self.src_sheet_var.get()
            if src_sheet == AUTO_SHEET:
                src_sheet = "*"
            sheets = self.chosen_sheets
            if not sheets:
                raise MergeError("还没选要合并的工作表。\n\n"
                                 "在「第 1 步」里点「选择工作表…」，把要合并的工作表"
                                 "勾上（可以勾好几张），再点「开始合并」。")
            self._ensure_cfg()
            self._save_sheet_cfg()      # 把当前那张表的控件状态先落进配置
            sheet_opts = {}
            for n in sheets:
                cfg = self.sheet_cfg.get(n) or self._cfg_default()
                try:
                    hdr = int(str(cfg.get("hdr", "1")).strip() or 1)
                    if hdr < 1:
                        raise ValueError
                except ValueError:
                    raise MergeError("「%s」的表头行号要填 1、2、3 这样的数字。"
                                     % n)
                try:
                    rows = [x for x in parse_int_list(cfg.get("rows", ""))
                            if isinstance(x, int)]
                    cols = [x for x in parse_int_list(cfg.get("cols", ""))
                            if isinstance(x, int)]
                    rects = parse_rects(cfg.get("rect", ""))
                except ValueError:
                    raise MergeError(
                        "「%s」的保护行/列/区域看不懂。\n\n"
                        "保护行写成 1,2 或 1-3；保护列写成 A,B 或 1,2；"
                        "保护区域写成 C3:D10。" % n)
                sheet_opts[n] = dict(
                    header_row=hdr,
                    key_cols=list(cfg.get("keys") or []) or None,
                    protect_rows=rows,
                    protect_cols=cols,
                    protect_rects=rects)
            pick = [x for x in re.split(r"[,，;；\s]+", self.pick_var.get())
                    if x.strip()] if self.pick_open.get() else []
            return dict(
                sheets=sheets,
                source_sheet=src_sheet,
                key_cols=None,
                protect_rows=None,
                protect_cols=None,
                protect_rects=None,
                header_row=1,
                sheet_opts=sheet_opts,
                fill_untitled=bool(self.untitled_var.get()),
                append_cols=bool(self.append_var.get()),
                pick_cols=pick or None,
                conflict_policy="allow" if self.allow_var.get() else "block",
                only_changed=bool(self.only_changed_var.get()),
                mark_font=(bool(self.mark_font_var.get())
                           if self.only_changed_var.get() else False),
                mark_fill_rgb=(xlsxrw.MARK_COLOR_RGB.get(self.mark_color_var.get())
                               if (self.only_changed_var.get()
                                   and self.mark_fill_var.get()) else None),
                append_new_keys=bool(self.newkey_var.get()),
                mode="single",
            )

        def pick_out_dir(self):
            """指定结果存到哪个文件夹（留空=存在原始表格旁边）。"""
            d0 = _safe_initialdir(self.out_dir) or _open_dir_for_dialog()
            kw = {"initialdir": d0} if d0 else {}
            d = filedialog.askdirectory(
                title="结果文件存到哪个文件夹？（取消=存原始表格旁边）", **kw)
            if not d:
                self.out_dir = None
                self.btn_out.configure(text="输出到…")
                self.status.set(u"结果将存到原始表格旁边。")
                return
            self.out_dir = d
            name = os.path.basename(d.rstrip("/\\")) or d
            self.btn_out.configure(text=u"输出到：%s" % name)
            self.status.set(u"结果将存到：%s" % d)

        def append_dialog(self):
            """纵向追加：主表选好后，在这里挑来源表、工作表和每张表从哪行开始。"""
            import append_core
            if not self.base_path:
                messagebox.showwarning(APP_NAME, "请先选择原始表格。")
                return
            try:
                book = xlsxrw.Book(self.base_path)
                try:
                    base_names = book.sheet_names()
                finally:
                    book.close()
            except xlsxrw.XlsxError as e:
                messagebox.showerror(APP_NAME, str(e))
                return
            if not base_names:
                messagebox.showwarning(APP_NAME, "这张表里没有工作表。")
                return

            win = tk.Toplevel(self.root)
            win.title(u"纵向追加")
            win.configure(bg=BG)
            win.transient(self.root)
            try:
                sw = win.winfo_screenwidth()
                sh = win.winfo_screenheight()
                w, h = ui.fit(win,780,700)
                win.geometry("%dx%d+%d+%d" % (
                    w, h, max(0, (sw - w) // 2), max(0, (sh - h) // 3)))
            except Exception:
                pass
            body = ttk.Frame(win, padding=14, style="Card.TFrame")
            body.pack(fill="both", expand=True)

            ttk.Label(body, text=u"原始表格：%s" % os.path.basename(self.base_path),
                      style="Card.TLabel").pack(anchor="w")
            ttk.Label(body,
                      text=u"勾选要追加的工作表；来源表里没有同名工作表的自动跳过，"
                           u"不影响其它表。「从第几行开始」留空时追加到末尾。"
                           u"指定起始行时如遇已有内容，任务会停止。",
                      wraplength=ui.px(720), justify="left",
                      style="CardSub.TLabel").pack(anchor="w", pady=(2, 8))

            # 工作表列表（多了可以滚）
            table_wrap = ttk.Frame(body, style="Card.TFrame")
            table_wrap.pack(fill="both", expand=True)
            canvas = tk.Canvas(table_wrap, bg=CARD, highlightthickness=0, height=ui.px(240))
            sb = ttk.Scrollbar(table_wrap, orient="vertical", command=canvas.yview)
            inner = ttk.Frame(canvas, style="Card.TFrame")
            inner.bind("<Configure>",
                       lambda e: canvas.configure(scrollregion=canvas.bbox("all")))
            canvas.create_window((0, 0), window=inner, anchor="nw")
            canvas.configure(yscrollcommand=sb.set)
            canvas.pack(side="left", fill="both", expand=True)
            sb.pack(side="right", fill="y")

            head = ttk.Frame(inner, style="Card.TFrame")
            head.grid(row=0, column=0, sticky="w", pady=(0, 3))
            ttk.Label(head, text=u"要追加", width=8,
                      style="CardSub.TLabel").pack(side="left")
            ttk.Label(head, text=u"工作表", width=26,
                      style="CardSub.TLabel").pack(side="left")
            ttk.Label(head, text=u"表头在第几行", width=12,
                      style="CardSub.TLabel").pack(side="left")
            ttk.Label(head, text=u"从第几行开始", width=14,
                      style="CardSub.TLabel").pack(side="left")

            rows = []
            for i, name in enumerate(base_names, start=1):
                var = tk.BooleanVar(value=True)
                try:
                    hdr0 = int(self._hdr_of(name))
                except Exception:
                    hdr0 = 1
                hdr0 = max(1, hdr0)
                hvar = tk.StringVar(value=str(hdr0))
                # 默认从表头下一行开始写。改「表头在第几行」时起始行跟着变，
                # 只有人工改过起始行之后才不再自动联动。
                svar = tk.StringVar(value=str(hdr0 + 1))
                link = {"manual": True}
                line = ttk.Frame(inner, style="Card.TFrame")
                line.grid(row=i, column=0, sticky="w", pady=1)
                ttk.Checkbutton(line, variable=var, style="Card.TCheckbutton",
                                width=6).pack(side="left")
                ttk.Label(line, text=name, width=26,
                          style="Card.TLabel").pack(side="left")
                tk.Spinbox(line, from_=1, to=9999, width=6,
                           textvariable=hvar).pack(side="left", padx=(6, 14))
                start_spin = tk.Spinbox(line, from_=2, to=99999, width=7,
                                        textvariable=svar)
                svar.set("")
                start_spin.pack(side="left", padx=(8, 6))

                def _follow_header(*_a, _h=hvar, _s=svar, _lk=link):
                    if _lk["manual"]:
                        return
                    try:
                        n = int(_h.get().strip() or "0")
                    except ValueError:
                        return
                    if n >= 1:
                        _s.set(str(n + 1))

                def _mark_manual(*_a, _h=hvar, _s=svar, _lk=link):
                    if _lk["manual"]:
                        return
                    try:
                        n = int(_h.get().strip() or "0")
                    except ValueError:
                        return
                    if _s.get().strip() != str(n + 1):
                        _lk["manual"] = True

                hvar.trace_add("write", _follow_header)
                svar.trace_add("write", _mark_manual)
                ttk.Label(line, text=u"（清空=最后）",
                          style="CardSub.TLabel").pack(side="left")
                rows.append((name, var, hvar, svar))

            # 来源表格
            src_frame = ttk.Labelframe(body, text=u"要追加进来的表格",
                                       style="Card.TLabelframe", padding=8)
            src_frame.pack(fill="x", pady=(10, 6))
            listbox = tk.Listbox(src_frame, height=4, activestyle="none")
            listbox.pack(side="left", fill="both", expand=True)
            srcs = list(self.src_paths)

            def refresh_srcs():
                listbox.delete(0, "end")
                for p in srcs:
                    listbox.insert("end", os.path.basename(p))
                if not srcs:
                    listbox.insert("end", u"（还没有表格，点右边「添加表格…」）")

            def add_srcs():
                ps = filedialog.askopenfilenames(
                    title=u"选择要追加进来的表格（可多选）",
                    filetypes=[(u"Excel 表格", "*.xlsx *.xlsm *.xls *.et *.ET *.XLS *.XLSX *.XLSM"),
                               (u"所有文件", "*.*")])
                for p in ps or ():
                    if p not in srcs:
                        srcs.append(p)
                refresh_srcs()

            def del_srcs():
                for idx in reversed(list(listbox.curselection())):
                    if 0 <= idx < len(srcs):
                        del srcs[idx]
                refresh_srcs()

            side = ttk.Frame(src_frame, style="Card.TFrame")
            side.pack(side="right", fill="y", padx=(8, 0))
            ttk.Button(side, text=u"添加表格…",
                       command=add_srcs).pack(fill="x", pady=2)
            ttk.Button(side, text=u"移除选中",
                       command=del_srcs).pack(fill="x", pady=2)
            refresh_srcs()

            out_row = ttk.Frame(body, style="Card.TFrame")
            out_row.pack(fill="x", pady=(2, 0))
            ttk.Label(out_row, text=u"结果存到：",
                      style="Card.TLabel").pack(side="left")
            out_var = tk.StringVar(value="")
            ttk.Entry(out_row, textvariable=out_var, width=44).pack(
                side="left", padx=6)

            def pick_dir():
                d = filedialog.askdirectory(
                    initialdir=_safe_initialdir(self.base_path) or "",
                    title=u"结果存到哪个文件夹")
                if d:
                    out_var.set(d)
            ttk.Button(out_row, text=u"选文件夹…", command=pick_dir).pack(
                side="left")
            ttk.Label(body, text=u"留空=结果存到原始表格旁边。",
                      style="CardSub.TLabel").pack(anchor="w", pady=(2, 8))

            bottom = ttk.Frame(body, style="Card.TFrame")
            bottom.pack(fill="x")

            def run():
                plan = []
                for name, var, hvar, svar in rows:
                    if not var.get():
                        continue
                    try:
                        hdr = int(hvar.get().strip() or "1")
                    except ValueError:
                        messagebox.showerror(
                            APP_NAME, u"「%s」的表头行号要填数字。" % name,
                            parent=win)
                        return
                    sraw = svar.get().strip()
                    if sraw:
                        try:
                            srow = int(sraw)
                        except ValueError:
                            messagebox.showerror(
                                APP_NAME,
                                u"「%s」的起始行要填数字，或者留空。" % name,
                                parent=win)
                            return
                    else:
                        srow = None
                    plan.append({"name": name, "header_row": max(1, hdr),
                                 "start_row": srow})
                if not plan:
                    messagebox.showwarning(APP_NAME, u"至少要勾一张工作表。",
                                           parent=win)
                    return
                if not srcs:
                    messagebox.showwarning(
                        APP_NAME, u"先添加要追加进来的表格。", parent=win)
                    return
                win.destroy()
                self.status.set(u"正在纵向追加…")
                self.root.update_idletasks()
                try:
                    res = append_core.do_append(
                        self.base_path, list(srcs), sheets=plan,
                        out_dir=out_var.get().strip() or None)
                except xlsxrw.XlsxError as e:
                    self.status.set(u"追加失败")
                    messagebox.showerror(APP_NAME, str(e))
                    return
                except Exception as e:
                    self.status.set(u"追加失败")
                    messagebox.showerror(APP_NAME, u"追加时出错：%s" % e)
                    return
                self.status.set(
                    u"追加完成：%s" % os.path.basename(res["out_path"]))
                self.result_path = res["out_path"]
                lines = [u"纵向追加完成。",
                         u"共追加 %d 行：" % res["rows_added"], ""]
                for s in res["sheets"]:
                    lines.append(u"· %s：从第 %d 行起写了 %d 行" % (
                        s["sheet"], s["start_row"], s["rows_added"]))
                    if s["new_cols"]:
                        lines.append(u"    新增列：%s" % u"、".join(
                            v[1] for v in s["new_cols"]))
                    if s["filled_headers"]:
                        lines.append(u"    补上的表头：%s" % u"、".join(
                            v[1] for v in s["filled_headers"]))
                if res["warnings"]:
                    lines += ["", u"注意："] + [
                        u"  · " + w for w in res["warnings"]]
                lines += ["", u"结果文件：", res["out_path"]]
                messagebox.showinfo(APP_NAME, "\n".join(lines))
                try:
                    if messagebox.askyesno(
                            APP_NAME, u"现在打开结果所在的文件夹吗？"):
                        self.open_folder()
                except Exception:
                    pass

            ttk.Button(bottom, text=u"开 始 追 加", style="Accent.TButton",
                       command=run).pack(side="left")
            ttk.Button(bottom, text=u"取消", command=win.destroy).pack(
                side="left", padx=(10, 0))

        def split_dialog(self):
            """按某一列的内容，把当前这张表拆成一批小文件（下发用）。"""
            import split_core
            if not self.base_path:
                messagebox.showwarning(APP_NAME, "请先选择原始表格。")
                return
            win = tk.Toplevel(self.root)
            win.title("按列拆分")
            win.configure(bg=BG)
            win.transient(self.root)
            body = ttk.Frame(win, padding=18, style="Card.TFrame")
            body.pack(fill="both", expand=True)
            ttk.Label(body,text=os.path.basename(self.base_path),wraplength=ui.px(495),style='Card.TLabel',font=ui_font(12,True)).pack(anchor='w',pady=(0,10))
            grid=ttk.Frame(body,style='Card.TFrame');grid.pack(fill='x')
            tab=tk.StringVar(win,value=self.base_sheet_names[0])
            head=tk.StringVar(win,value='1')
            col=tk.StringVar(win)
            for i,label in enumerate(('工作表','表头行号','拆分依据列')):
                ttk.Label(grid,text=label,style='Card.TLabel').grid(row=i,column=0,sticky='w',pady=5,padx=(0,12))
            pick=ttk.Combobox(grid,textvariable=tab,values=self.base_sheet_names,state='readonly',width=36)
            pick.grid(row=0,column=1,sticky='w')
            entry=ttk.Entry(grid,textvariable=head,width=8)
            entry.grid(row=1,column=1,sticky='w')
            box=ttk.Combobox(grid,textvariable=col,state='readonly',width=36)
            box.grid(row=2,column=1,sticky='w')
            hint=tk.StringVar(win)
            ttk.Label(body,textvariable=hint,wraplength=ui.px(480),style="CardSub.TLabel").pack(anchor="w",pady=(5,12))
            data={'rows':[]}
            def titles(*args):
                rows=data['rows']
                idx=int(head.get())-1 if head.get().isdigit() and len(head.get())<9 else -1
                headers=rows[idx] if 0<=idx<len(rows) else []
                choices=['%s  ·  %s'%(xlsxrw.index_to_col(c),str(val).strip() or '无列名') for c,val in enumerate(headers)]
                box.configure(values=choices);col.set('')
                hint.set('相同列值的记录生成一份文件。请确认表头行及拆分列。' if choices else '该行没有可用列，请更换工作表或表头行号。')
            def reload_sheet(*args):
                data['rows']=[];titles()
                try:
                    book=xlsxrw.Book(self.base_path)
                    try:sv=book.read_sheet(tab.get())
                    finally:book.close()
                    data['rows']=sv.rows
                    head.set(str((merge_core.guess_header_row(sv) or 0)+1))
                except Exception as exc:hint.set(str(exc))
            head.trace_add('write',titles)
            pick.bind('<<ComboboxSelected>>',reload_sheet)
            reload_sheet()
            ttk.Label(body, text="结果存到哪个文件夹？（留空=原表旁边新建「拆分结果_日期」）",
                      style="Card.TLabel").pack(anchor="w")
            out_row = ttk.Frame(body, style="Card.TFrame")
            out_row.pack(fill="x", pady=(4, 10))
            out_var = tk.StringVar(value="")
            ttk.Entry(out_row, textvariable=out_var, width=34).pack(side="left")
            chosen = {"dir": ""}

            def pick_dir():
                d0 = _safe_initialdir(self.base_path) or ""
                d = filedialog.askdirectory(initialdir=d0, title="结果存到哪个文件夹")
                if d:
                    chosen["dir"] = d
                    out_var.set(d)
            ttk.Button(out_row, text="选文件夹…", command=pick_dir).pack(side="left", padx=6)

            keep_title = tk.BooleanVar(value=True)
            ttk.Checkbutton(body, text="表头上面的说明行一起带过去（推荐）",
                            variable=keep_title).pack(anchor="w", pady=(0, 12))

            def run():
                if box.current()<0 or not head.get().isdigit() or int(head.get())<1:
                    messagebox.showwarning(APP_NAME,'请核对表头行，并选择拆分列。',parent=win);return
                sheet=tab.get()
                hdr=int(head.get())
                selected_col=box.current()+1
                target=out_var.get().strip() or None
                win.destroy()
                self.status.set(u"正在拆分…")
                self.root.update_idletasks()
                try:
                    res = split_core.do_split(
                        self.base_path, sheet_name=sheet, header_row=hdr,
                        by_col=selected_col, out_dir=target,
                        keep_title=bool(keep_title.get()))
                except xlsxrw.XlsxError as e:
                    self.status.set(u"拆分失败。")
                    messagebox.showerror(APP_NAME, str(e))
                    return
                self.status.set(u"已拆成 %d 个文件，放在：%s"
                                % (res["count"], res["out_dir"]))
                lines = [u"拆好了：%d 个文件" % res["count"],
                         u"按「%s」这一列分的：%s" % (
                             res["key_title"],
                             u"、".join(f["value"] for f in res["files"][:8])
                             + (u"…" if len(res["files"]) > 8 else u"")),
                         u"",
                         u"文件都在：",
                         res["out_dir"]]
                if res.get("manifest"):
                    lines += [u"", u"另附一张「下发清单.xlsx」，可以照着它收表。"]
                messagebox.showinfo(APP_NAME, u"\n".join(lines))
                try:
                    _open_path(res["out_dir"])
                except Exception:
                    pass

            bar = ttk.Frame(body, style="Card.TFrame")
            bar.pack(fill="x")
            ttk.Button(bar, text="开 始 拆 分", style="Big.TButton",
                       command=run).pack(side="left")
            ttk.Button(bar, text="关闭", command=win.destroy).pack(side="right")

        def do_merge(self):
            log_step(u"点「开始合并」：基准=%s｜来源 %d 份"
                     % (os.path.basename(self.base_path or u""),
                        len(self.src_paths)))
            try:
                args = self._collect_args()
            except MergeError as e:
                messagebox.showwarning(APP_NAME, str(e))
                return

            self.btn_run.configure(state="disabled")
            self.status.set("正在试算…")
            self.root.update_idletasks()
            try:
                an = merge_core.analyze(
                    self.base_path, self.src_paths,
                    progress=lambda s: (self.status.set(s),
                                        self.root.update_idletasks()),
                    auto_header=True, **args)
            except (xlsxrw.XlsxError, ValueError) as e:
                self.btn_run.configure(state="normal")
                self.status.set("出错了。")
                messagebox.showerror(APP_NAME, str(e))
                return
            except Exception as e:                      # noqa: BLE001
                self.btn_run.configure(state="normal")
                self.status.set("出错了。")
                messagebox.showerror(APP_NAME, "程序出错：\n%s\n\n%s"
                                     % (e, traceback.format_exc()[-1200:]))
                return

            self.analysis = an
            self.result_path = None
            if not an.ok:
                self.btn_run.configure(state="normal")
                self.status.set("已阻断：发现冲突，未生成任何文件。")
                self.show_conflicts(an)
                return

            if not an.sheets:
                self.btn_run.configure(state="normal")
                self.status.set("没有可合并的数据。")
                messagebox.showwarning(APP_NAME, "\n".join(an.warnings) or "没有可合并的数据。")
                return

            lines = ["原始表格：%s" % os.path.basename(self.base_path),
                     "来源表格：%d 份" % len(self.src_paths), ""]
            for plan in an.sheets:
                lines.append("【%s】" % plan.name)
                lines.append("  主键：%s ｜ 保护区：%s"
                             % (" + ".join(plan.key_names), plan.zone.describe()))
                lines.append("  将写入的列：%s" % "、".join(plan.fill_names))
                if self.pick_open.get() and plan.added_cols:
                    lines.append("  （勾了「只取指定几列」，主表原有的列一律不动，"
                                 "取来的列都加在最右边。）")
                if plan.added_cols and not self.pick_open.get():
                    lines.append("  其中 %s 原始表格里没有，会作为新列加在最右边"
                                 % "、".join(nm for (_c, nm) in plan.added_cols))
                if plan.untitled_cols:
                    lines.append("  其中 %s 在主表里没有表头，按列的位置从来源表同一列取数。"
                                 % "、".join("%s 列" % xlsxrw.index_to_col(c)
                                             for c in plan.untitled_cols))
                if getattr(plan, "header_hint", None):
                    lines.append("  注意：表头自动认成了第 %d 行（那一行是「%s」）；如果不对，把「表头在第几行」改回去再合并。"
                                 % (plan.header_hint[0],
                                    " / ".join(plan.header_hint[1][:4])))
                lines.append("  涉及 %d 行：填 %d 格，留空 %d 格"
                             % (plan.stats["rows"], plan.stats["filled"],
                                plan.stats["empty"]))
                n_over = plan.stats.get("overwritten", 0)
                if n_over:
                    lines.append("  注意：其中 %d 格会覆盖原始表格里原有的内容"
                                 "（合并报告里标红，并列出覆盖前/覆盖后的值）" % n_over)
                lines.append("")
            lines.append("原始表格和来源表格都不会被改动，结果另存为新文件。")
            lines.append("现在生成结果吗？")
            if not messagebox.askyesno(APP_NAME, "\n".join(lines)):
                self.btn_run.configure(state="normal")
                self.status.set("已取消，未生成文件。")
                return

            log_step(u"试算完成，开始写盘")
            self.status.set(u"正在写入…")
            self.root.update_idletasks()
            target = getattr(self, "out_dir", None)
            if target:
                log_step(u"输出目录（用户指定）：%s" % target)
            try:
                out = self._commit_async(an, out_dir=target)
            except xlsxrw.XlsxError as e:
                self.btn_run.configure(state="normal")
                messagebox.showerror(APP_NAME, str(e))
                return
            except PermissionError as e:
                self.btn_run.configure(state="normal")
                # 原目录不给写（只读 / 网络盘 / 安全软件「受控文件夹访问」）。
                # 直接改存到本机的应用数据目录：那是本地盘，不会像
                # 桌面（可能被 OneDrive 同步）、网络盘那样卡住。
                alt = _alt_out_dir(an.base_path)
                diag = _diag_report(an.base_path, self._planned_out(an), e)
                more = (u"\n\n诊断信息已存到：\n%s" % diag) if diag else u""
                again = messagebox.askyesno(
                    APP_NAME,
                    u"原来那个文件夹不给写。\n\n"
                    u"系统给的原因：%s\n\n"
                    u"要不要改存到：\n%s\n\n"
                    u"（那里是本机的应用数据目录，不会被「受控文件夹访问」拦。）%s"
                    % (str(e)[:200], alt, more))
                if not again:
                    self.status.set(u"未生成文件（原文件夹不给写）。")
                    return
                messagebox.showinfo(APP_NAME, u"改存到：\n%s" % alt)
                try:
                    out = self._commit_async(an, out_dir=alt, label=u"改存到本机目录…")
                except Exception as e2:                      # noqa: BLE001
                    messagebox.showerror(
                        APP_NAME,
                        "换成「%s」还是写不进去：%s\n\n"
                        "请把表格复制到 D 盘或「文档」下再试，或者换一台机器。"
                        % (alt, str(e2)[:200]))
                    return
                self.result_path = out
                messagebox.showinfo(
                    APP_NAME,
                    "合并完成，结果已存到：\n%s" % out)
                self.analysis = an
                self.btn_open.configure(state="normal")
                self.btn_folder.configure(state="normal")
                self.btn_run.configure(state="normal")
                self.status.set("完成（已改存）：%s" % os.path.basename(out))
                return
            finally:
                self.btn_run.configure(state="normal")

            self.result_path = out
            self.analysis = an
            self.btn_open.configure(state="normal")
            self.btn_folder.configure(state="normal")
            total = an.total_filled()
            self.status.set("完成：%s" % os.path.basename(out))
            warn = ("\n\n注意：\n" + "\n".join(an.warnings[:6])) if an.warnings else ""
            messagebox.showinfo(
                APP_NAME,
                "合并完成。\n\n工作表：%s\n填了 %d 格。\n\n结果文件：\n%s%s"
                % ("、".join(p.name for p in an.sheets), total, out, warn))

        # ---------------- 打开
        def _commit_async(self, an, out_dir=None, label=u"写入结果文件…"):
            """把 commit 放到后台线程跑，主线程继续刷界面。

            这样即使磁盘/安全软件把写入拖住几十秒，窗口也不会变成“(未响应)”，
            状态栏会一直显示“已 N 秒”，用户能看到还在动。
            """
            import queue
            import threading
            box = queue.Queue()

            def work():
                try:
                    p = merge_core.commit(
                        an, out_dir=out_dir,
                        progress=lambda t: box.put(("status", t)))
                    box.put(("ok", p))
                except BaseException as exc:                    # noqa: BLE001
                    box.put(("err", exc))

            log_step(u"写盘线程启动：out_dir=%s" % out_dir)
            t0 = time.time()
            last_sec = 0
            th = threading.Thread(target=work)
            th.daemon = True
            th.start()
            while True:
                try:
                    kind, val = box.get(timeout=0.05)
                except queue.Empty:
                    el = time.time() - t0
                    sec = int(el)
                    if sec >= 1 and sec != last_sec:
                        last_sec = sec
                        self.status.set(u"%s （已 %d 秒，仍在写；磁盘或安全软件较慢）"
                                        % (label, sec))
                        try:
                            self.root.update()
                        except Exception:
                            pass
                    continue
                if kind == "status":
                    log_step(u"进度：%s" % val)
                    self.status.set(val)
                    try:
                        self.root.update()
                    except Exception:
                        pass
                    continue
                if kind == "err":
                    log_step(u"写盘失败：%s: %s" % (type(val).__name__, str(val)[:200]))
                    raise val
                log_step(u"写盘完成：%s（%.1f 秒）" % (val, time.time() - t0))
                return val

        def open_result(self):
            if self.result_path and os.path.exists(self.result_path):
                _open_path(self.result_path)

        def open_folder(self):
            if self.result_path:
                _open_path(os.path.dirname(os.path.abspath(self.result_path)))

    app = App(root)                 # __init__ 里已挂心跳
    app.first_help = False  # Contextual help is available via F1.
    if initial_base:
        app.switch_page('manual')
        app.load_base(initial_base)
    if initial_srcs:
        app._add_paths([p for p in initial_srcs if p])
    if mainloop:
        root.mainloop()
    return app


def _open_path(path):
    """用系统默认程序打开文件或文件夹。"""
    try:
        if sys.platform.startswith("win"):
            os.startfile(path)                       # noqa: S606
        elif sys.platform == "darwin":
            import subprocess
            subprocess.Popen(["open", path])
        else:
            import subprocess
            subprocess.Popen(["xdg-open", path])
    except Exception as e:                           # noqa: BLE001
        sys.stderr.write("打不开 %s：%s\n" % (path, e))


# ====================================================================== 命令行
class _ExtendAction(argparse.Action):
    """argparse 的 action="extend" 是 Python 3.8 才有的。

    UOS 20 / 深度系统自带的 Python 是 3.7.3，直接用 action="extend" 会在
    建解析器时抛 ValueError: unknown action "extend"，导致程序根本起不来。
    这里补一个等价实现，3.7 与 3.8+ 行为一致（默认 None，重复出现时追加）。
    """

    def __call__(self, parser, namespace, values, option_string=None):
        items = getattr(namespace, self.dest, None)
        items = [] if items is None else list(items)
        if isinstance(values, (list, tuple)):
            items.extend(values)
        else:
            items.append(values)
        setattr(namespace, self.dest, items)


def build_parser():
    p = argparse.ArgumentParser(
        description="按主键把多份表格的内容合并进原始表格（不会改动原文件）。",
        epilog="不带任何参数运行即打开图形界面。")
    p.add_argument("--version", action="version",
                   version="Excel 合并工具 %s（Python %s）"
                           % (APP_VER, sys.version.split()[0]))
    p.add_argument("--base", help="原始表格（要填写的空表）")
    p.add_argument("--src", nargs="+", action="append",
                   help="来源表格，一个或多个（可写成 --src a.xlsx b.xlsx，也可重复 --src）")
    p.add_argument("--sheet", nargs="+", action=_ExtendAction, default=None,
                   help="合并哪几张工作表，可写多个（默认第一张）；"
                        "也可以重复写 --sheet")
    p.add_argument("--all-sheets", action="store_true", help="合并每一张工作表")
    p.add_argument("--source-sheet", default="*",
                   help="来源表格用哪张工作表（* = 与原始表格同名，默认）")
    p.add_argument("--key", nargs="+", help="主键列：列号(1 起)或列名，可多个")
    p.add_argument("--protect-rows", default="1", help="保护行，如 1,2 或 1-3")
    p.add_argument("--header-row", type=int, default=1,
                   help="表头在第几行（1 起，默认 1；第一行是填表说明时填 2 或 3）")
    p.add_argument("--no-fill-untitled", action="store_true",
                   help="不按列位置填充「主表没有表头」的列（默认会填）")
    p.add_argument("--no-append-cols", action="store_true",
                   help="来源表里多出来、原始表没有的列不追加到右边（默认追加）")
    p.add_argument("--pick-cols", default=None,
                   help="只取来源表的这几列（按列名，逗号隔开），追加到原始表最右边；"
                        "给了这个就不再按同名对同名去填，主表原有列一个字节都不动")
    p.add_argument("--allow-conflicts", action="store_true",
                   help="遇到冲突也照样生成：冲突格保留第一份取值，"
                        "报告里标成「冲突（已放行）」")
    p.add_argument("--overwrite-all", action="store_true",
                   help="连和主表内容一样的格子也照写（默认只写不一样的地方）")
    p.add_argument("--mark-font", action="store_true",
                   help="修正过的格子标成红字（默认不标；与底纹可同时用）")
    p.add_argument("--no-mark-font", action="store_true",
                   help="（保留兼容）修正过的格子不标红字，本来就是默认行为")
    p.add_argument("--mark-fill", action="store_true",
                   help="修正过的格子再加一层底纹（默认不加；与标红字可同时用）")
    p.add_argument("--mark-color", default=None,
                   help="底纹颜色：浅黄/浅绿/浅蓝/浅橙，也可给 ARGB（如 FFFFF2A8）；"
                        "给了这个就相当于同时加上了 --mark-fill")
    p.add_argument("--append-new-keys", action="store_true", help="确认新增记录后，允许把新主键接到表尾")
    p.add_argument("--no-append-new-keys", action="store_true", help="禁止追加新主键（默认）")
    p.add_argument("--sheet-opts", default=None,
                   help='每张工作表单独设置主键/保护区，JSON，如 '
                        '\'{"Sheet1":{"keys":[1],"rows":"1-3"},"Sheet2":'
                        '{"keys":["身份证号"],"rects":"A1:B2"}}\'')
    p.add_argument("--protect-cols", default="", help="保护列，如 A,B")
    p.add_argument("--protect-areas", default="", help="保护区域，如 C3:D10")
    p.add_argument("--out", help="结果保存到哪个目录（默认与原始表格同目录）")
    p.add_argument("--split", metavar="列名或列号",
                   help="按这一列的内容把表拆成一批文件（文件名=列内容+原表名），"
                        "不合并")
    p.add_argument("--split-out", help="拆分结果存到哪个目录（默认原表旁边的「拆分结果_日期」）")
    p.add_argument("--append", action="store_true",
                   help="纵向追加：把 --src 里每张表的行接到 --base 主表的表头下面")
    p.add_argument("--append-out", help="纵向追加的结果存到哪个目录（默认和主表放在一起）")
    p.add_argument("--append-all-sheets", action="store_true",
                   help="纵向追加主表里的每一张工作表（默认只处理 --sheet 指定的那张）")
    p.add_argument("--append-start", type=int, default=None,
                   help="纵向追加从第几行开始写（1 起；默认接在表里最后一行后面）")
    p.add_argument("--append-starts", default=None,
                   help='每张工作表单独指定从第几行开始，如 '
                        '"生产企业=4,仓储罐区=7"（可逗号或分号隔开）')
    p.add_argument("--split-no-title", dest="split_title", action="store_false",
                   default=True, help="拆分时不带表头上面的说明行")
    p.add_argument("--no-auto-header", dest="auto_header", action="store_false",
                   default=True,
                   help="不自动探测表头行（表头上面的行被删掉时，默认会自动往下找）")
    p.add_argument("--dry-run", action="store_true", help="只试算、不写文件")
    p.add_argument("--report", action="store_true", default=True,
                   help="在结果里附加「合并报告」（默认开）")
    p.add_argument("--no-report", dest="report", action="store_false")
    p.add_argument("--json", action="store_true", help="以 JSON 输出试算结果")
    p.add_argument("--log-path", action="store_true",
                   help=u"打印日志文件路径后退出（排查用）")
    p.add_argument("--selftest", action="store_true",
                   help="自检：能否正常建出界面（不显示窗口，给启动脚本用）")
    p.add_argument("files", nargs="*",
                   help="从文件管理器拖/双击带进来的表格：第一个当原始表格，"
                        "其余当来源表格")
    p.add_argument("--web", action="store_true",
                   help="用浏览器界面（不需要 python3-tk / tkinter）")
    p.add_argument("--web-port", type=int, default=0,
                   help="浏览器界面的端口（默认自动挑一个空闲端口）")
    p.add_argument("--no-first-help", action="store_true",
                   help="第一次启动时不自动弹出使用说明")
    p.add_argument("--diag-write", metavar="目录", default=None,
                   help=u"体检：试试各个位置能不能写结果（写不进去时排查用）")
    return p


def _probe_write(folder):
    """在 folder 里真的写一个文件试试，返回 (能否写, 错误说明)。"""
    import tempfile as _tf
    try:
        if not os.path.isdir(folder):
            os.makedirs(folder)
    except OSError as e:
        return False, u"建不了目录：%s" % e
    fd = None
    path = None
    try:
        fd, path = _tf.mkstemp(prefix=".ems-probe-", suffix=".txt", dir=folder)
        os.write(fd, b"ok")
        os.close(fd)
        fd = None
        os.replace(path, os.path.join(folder, ".ems-probe-done.txt"))
        os.remove(os.path.join(folder, ".ems-probe-done.txt"))
        return True, u""
    except OSError as e:
        return False, str(e)
    finally:
        if fd is not None:
            try:
                os.close(fd)
            except OSError:
                pass
        if path and os.path.exists(path):
            try:
                os.remove(path)
            except OSError:
                pass


def diag_write(folder):
    """把结果可能落到的位置逐个试写一遍，打印成一张表。"""
    folder = os.path.abspath(folder or os.getcwd())
    print(u"== 写盘体检 ==")
    print(u"程序：%s" % (sys.executable,))
    print(u"打包版：%s" % bool(getattr(sys, "frozen", False)))
    print(u"程序目录：%s" % merge_core._program_dir())
    print(u"目标目录：%s" % folder)
    if os.name == "nt":
        print(u"TEMP：%s" % os.environ.get("TEMP"))
        print(u"LOCALAPPDATA：%s" % os.environ.get("LOCALAPPDATA"))
    print(u"")
    cands = merge_core.save_candidates(os.path.join(folder, u"结果.xlsx"))
    bad = 0
    for c in cands:
        ok, msg = _probe_write(c)
        print((u"  [可以写] " if ok else u"  [被拒绝] ") + c + (u"" if ok else u"   ← " + msg))
        if not ok:
            bad += 1
    print(u"")
    if bad:
        print(u"结论：有 %d 个位置被拒绝；程序会按上面的顺序自动挑一个能写的。" % bad)
        print(u"如果全被拒绝，请把这个窗口的内容截图发给制作者。")
    else:
        print(u"结论：这些位置都能写，正常合并不会卡在写盘。")
    return 0


def selftest():
    """建一个隐藏窗口，把整套界面搭一遍，确认环境没问题。"""
    if not _HAS_TK:
        sys.stderr.write("没有可用的 tkinter（图形界面组件缺失）\n")
        return 3
    try:
        app = launch_gui(mainloop=False)
        for screen in ('home','auto','manual','home'):
            app.switch_page(screen)
            app.root.update_idletasks()
        app.home.repaint()
        if {k for k,*_ in app.home.targets}!=set(app.home.commands) or len(app.home.commands)!=14:
            raise ValueError('首页入口未完整加载')
        if not help_text.sections():raise ValueError('帮助章节未载入')
        app.root.destroy()
    except Exception:
        traceback.print_exc()
        return 3
    print("SELFTEST OK  python %s  %s" % (sys.version.split()[0], sys.platform))
    return 0


def _keys_from_args(values, headers):
    out = []
    for v in values or []:
        if str(v).isdigit():
            out.append(int(v) - 1)
        else:
            t = norm(v)
            if t in headers:
                out.append(headers.index(t))
            else:
                raise xlsxrw.XlsxError("没有名为「%s」的列。表头：%s"
                                       % (v, " / ".join(h for h in headers if h)))
    return out


def _parse_sheet_opts(text):
    """把 --sheet-opts 的 JSON 变成 merge_core 认的 sheet_opts。"""
    if not text:
        return None
    import json
    try:
        raw = json.loads(text)
    except ValueError as e:
        raise xlsxrw.XlsxError("--sheet-opts 不是合法的 JSON：%s" % e)
    if not isinstance(raw, dict):
        raise xlsxrw.XlsxError("--sheet-opts 要写成 {工作表名: {...}} 的形式。")
    out = {}
    for name, o in raw.items():
        if not isinstance(o, dict):
            continue
        one = {}
        if "header_row" in o:
            one["header_row"] = int(o["header_row"])
        if "keys" in o:
            keys = o["keys"]
            one["key_cols"] = ([int(k) - 1 for k in keys]
                               if all(str(k).isdigit() for k in keys) else
                               [str(k) for k in keys])
        if "rows" in o:
            one["protect_rows"] = [x for x in parse_int_list(o["rows"])
                                   if isinstance(x, int)]
        if "cols" in o:
            one["protect_cols"] = [x for x in parse_int_list(o["cols"])
                                   if isinstance(x, int)]
        if "rects" in o:
            one["protect_rects"] = parse_rects(o["rects"])
        out[str(name)] = one
    return out


def cli(argv):
    args = build_parser().parse_args(argv)
    if getattr(args, "log_path", False):
        print(_log_dir())
        print(_log_path())
        return 0
    if getattr(args, "diag_write", None) is not None:
        return diag_write(args.diag_write)
    if args.selftest:
        return selftest()
    if args.web:
        import merge_web
        return merge_web.main(["--port", str(args.web_port)])
    if getattr(args, "append", False):
        # 纵向追加也是独立功能：把来源表的行接到主表下面，不做按主键匹配
        import append_core
        base = args.base or (args.files[0] if args.files else None)
        srcs = [p for group in (args.src or []) for p in group]
        if not base:
            sys.stderr.write("错误：纵向追加要先用 --base 指定主表\n")
            return 2
        if not srcs:
            sys.stderr.write("错误：纵向追加要用 --src 指定要追加进来的表格\n")
            return 2
        sheets = list(args.sheet or [])
        starts = {}
        raw_starts = getattr(args, "append_starts", None)
        if raw_starts:
            for part in re.split(r"[,，;；]+", raw_starts):
                part = part.strip()
                if not part:
                    continue
                pieces = re.split(r"[=＝:：]", part, 1)
                if len(pieces) != 2:
                    sys.stderr.write(
                        "错误：--append-starts 要写成 表名=行号，中间用逗号隔开\n")
                    return 2
                try:
                    starts[pieces[0].strip()] = int(pieces[1].strip())
                except ValueError:
                    sys.stderr.write(
                        "错误：--append-starts 的「%s」不是数字\n" % part)
                    return 2
        one_start = getattr(args, "append_start", None)
        use_plan = bool(getattr(args, "append_all_sheets", False)
                        or starts or one_start)
        try:
            if use_plan:
                book = xlsxrw.Book(base)
                try:
                    all_names = book.sheet_names()
                finally:
                    book.close()
                if getattr(args, "append_all_sheets", False):
                    chosen = all_names
                elif sheets:
                    chosen = sheets
                else:
                    chosen = all_names[:1]
                plan = []
                for nm in chosen:
                    plan.append({
                        "name": nm,
                        "header_row": max(1, args.header_row),
                        "start_row": starts.get(nm, one_start),
                    })
                res = append_core.do_append(
                    base, srcs, sheets=plan,
                    out_dir=getattr(args, "append_out", None))
            else:
                res = append_core.do_append(
                    base, srcs, base_sheet=(sheets[0] if sheets else None),
                    source_sheet=(args.source_sheet or "*"),
                    header_row=max(1, args.header_row),
                    out_dir=getattr(args, "append_out", None))
        except xlsxrw.XlsxError as e:
            sys.stderr.write("错误：%s\n" % e)
            return 2
        print(u"追加了 %d 行：%s"
              % (res["rows_added"], res["out_path"]))
        for s in res.get("sheets") or []:
            print(u"  「%s」从第 %d 行起写了 %d 行%s"
                  % (s["sheet"], s["start_row"], s["rows_added"],
                     (u"（新增列：%s）" % u"、".join(v[1] for v in s["new_cols"])
                      if s["new_cols"] else "")))
        if not res.get("sheets"):
            print(u"  工作表「%s」，从第 %d 行开始"
                  % (res["sheet"], res["start_row"]))
        if res["new_cols"]:
            print(u"新增列：%s" % u"、".join(v[1] for v in res["new_cols"]))
        if res["filled_headers"]:
            print(u"补上的表头：%s" % u"、".join(v[1] for v in res["filled_headers"]))
        for w in res["warnings"]:
            print(u"注意：%s" % w)
        return 0
    if getattr(args, "split", None):
        # 拆分是独立的特殊功能：不走合并流程
        import split_core
        base = args.base or (args.files[0] if args.files else None)
        if not base:
            sys.stderr.write("错误：拆分要先用 --base 指定表格\n")
            return 2
        sheets = list(args.sheet or [])
        sheet = sheets[0] if sheets else None
        try:
            res = split_core.do_split(
                base, sheet_name=sheet, header_row=max(1, args.header_row),
                by_col=args.split, out_dir=args.split_out,
                keep_title=bool(args.split_title))
        except xlsxrw.XlsxError as e:
            sys.stderr.write("错误：%s\n" % e)
            return 2
        print(u"按「%s」拆成 %d 个文件，放在：%s"
              % (res["key_title"], res["count"], res["out_dir"]))
        for f in res["files"]:
            print(u"  %s  （%d 行）" % (f["file"], f["rows"]))
        if res.get("manifest"):
            print(u"清单：%s" % res["manifest"])
        return 0
    if not args.base or not args.src:
        fh = not args.no_first_help
        if args.files:
            # 从「开始菜单 / 文件管理器」带文件启动：第一个当原始表格
            launch_gui(initial_base=args.files[0], initial_srcs=args.files[1:],
                       first_help=fh)
        elif args.base:
            # 只给了原始表格：打开界面并预先选好它
            launch_gui(initial_base=args.base, first_help=fh)
        else:
            launch_gui(first_help=fh)
        return 0
    try:
        rows = [x for x in parse_int_list(args.protect_rows) if isinstance(x, int)]
        cols = [x for x in parse_int_list(args.protect_cols) if isinstance(x, int)]
        rects = parse_rects(args.protect_areas)
        srcs = [p for group in (args.src or []) for p in group]
        if not srcs:
            sys.stderr.write("错误：请至少给一份来源表格（--src）\n")
            return 2

        book = xlsxrw.Book(args.base)
        all_names = book.sheet_names()
        if args.sheet:
            sheets = list(args.sheet)
        elif args.all_sheets:
            sheets = list(all_names)
        else:
            sheets = all_names[:1]
        sheet = sheets[0]                      # 表头/主键按第一张选中的表来读
        sv = book.read_sheet(sheet)
        book.close()
        hdr = max(1, args.header_row) - 1
        hdr = min(hdr, len(sv.rows) - 1) if sv.rows else 0
        headers = [norm(h) for h in sv.rows[hdr]] if sv.rows else []
        key_cols = _keys_from_args(args.key, headers) or None

        an = merge_core.analyze(
            args.base, srcs, sheets=sheets,
            source_sheet=args.source_sheet, key_cols=key_cols,
            protect_rows=rows, protect_cols=cols, protect_rects=rects,
            header_row=max(1, args.header_row),
            fill_untitled=not args.no_fill_untitled,
            append_cols=not args.no_append_cols,
            pick_cols=[x for x in re.split(r"[,，;；]+",
                                           args.pick_cols or "") if x.strip()] or None,
            auto_header=bool(getattr(args, "auto_header", True)),
            sheet_opts=_parse_sheet_opts(args.sheet_opts),
            conflict_policy="allow" if args.allow_conflicts else "block",
            only_changed=not args.overwrite_all,
            mark_font=bool(getattr(args, "mark_font", False)) and (not args.overwrite_all),
            mark_fill_rgb=((xlsxrw.MARK_COLOR_RGB.get(args.mark_color or "")
                            or (args.mark_color if (args.mark_color or "")
                                .upper().startswith("FF") else None)
                            or (xlsxrw.DEFAULT_MARK_RGB if args.mark_fill else None))
                           if not args.overwrite_all else None),
            append_new_keys=args.append_new_keys and not args.no_append_new_keys,
            mode="single",
            progress=lambda s: print(s, file=sys.stderr))
    except xlsxrw.XlsxError as e:
        sys.stderr.write("错误：%s\n" % e)
        return 2

    if args.json:
        import json
        data = {"ok": an.ok,
                "filled": an.total_filled(),
                "overwritten": an.total_overwritten(),
                "conflicts": [c.as_row() for c in an.conflicts],
                "warnings": an.warnings,
                "sheets": [{"name": p.name, "filled": p.stats["filled"],
                            "empty": p.stats["empty"],
                            "overwritten": p.stats.get("overwritten", 0),
                            "key": p.key_names,
                            "cols": p.fill_names} for p in an.sheets]}
        print(json.dumps(data, ensure_ascii=False, indent=2))
        return 0 if an.ok else 2

    for plan in an.sheets:
        print("【%s】主键=%s 保护区=%s" % (plan.name, "+".join(plan.key_names),
                                        plan.zone.describe()))
        print("  可填列：%s" % "、".join(plan.fill_names))
        print("  %d 行：填 %d 格，留空 %d 格"
              % (plan.stats["rows"], plan.stats["filled"], plan.stats["empty"]))
        if plan.stats.get("overwritten"):
            print("  其中 %d 格覆盖了原有内容（报告里标红，含覆盖前/后）"
                  % plan.stats["overwritten"])
    if an.conflicts:
        print("\n发现 %d 处冲突，未生成结果文件：" % len(an.conflicts))
        for c in an.conflicts[:50]:
            print("  " + " | ".join(c.as_row()))
        return 2
    if an.warnings:
        print("\n提示：")
        for w in an.warnings[:20]:
            print("  " + w)
    if args.dry_run:
        print("\n（试算模式，未写文件）")
        return 0
    try:
        out = merge_core.commit(an, out_dir=args.out, report=args.report,
                                progress=lambda s: print(s, file=sys.stderr))
    except xlsxrw.XlsxError as e:
        sys.stderr.write("错误：%s\n" % e)
        return 2
    print("\n已生成：%s" % out)
    return 0


def _ensure_stdio():
    """打包成无控制台窗口的 exe 时 sys.stdout 是 None，print 会直接抛异常。

    命令行用法（--help 之类）在这种情况下把输出写进日志文件，
    免得用户只看到一个「Fatal error」对话框、什么都拿不到。
    """
    if sys.stdout is not None and sys.stderr is not None:
        return None
    try:
        f = io.open(_log_path(), "a", encoding="utf-8")
    except Exception:
        f = None
    if f is not None:
        if sys.stdout is None:
            sys.stdout = f
        if sys.stderr is None:
            sys.stderr = f
    return f


def main(argv=None):
    argv = list(sys.argv[1:] if argv is None else argv)
    keep = _ensure_stdio()
    try:
        return cli(argv)
    except KeyboardInterrupt:
        return 130
    finally:
        if keep is not None:
            try:
                keep.close()
            except Exception:
                pass


if __name__ == "__main__":
    sys.exit(main())
