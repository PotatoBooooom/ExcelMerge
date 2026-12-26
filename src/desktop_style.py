"""Desktop scaling shared by the main window, tools and standalone data mode."""
import math
import os
import sys

UI_FONT = 'Microsoft YaHei UI' if sys.platform == 'win32' else 'Noto Sans CJK SC'
_scale = 1.0


def prepare():
    """Must precede creation of the first Tk window in a desktop process."""
    if sys.platform != 'win32':
        return
    import ctypes
    api = ctypes.windll.user32
    # Tk 8.6 has one scale for the interpreter. Use native system DPI,
    # including on Windows 7. Never change the desktop's display settings.
    try:
        if api.IsProcessDPIAware():
            return
        if api.SetProcessDpiAwarenessContext(ctypes.c_void_p(-2)):
            return
    except (AttributeError, OSError):
        pass
    try:
        if ctypes.windll.shcore.SetProcessDpiAwareness(1) == 0:
            return
    except (AttributeError, OSError):
        pass
    try:
        api.SetProcessDPIAware()
    except (AttributeError, OSError):
        pass


def _number(x):
    try:
        v = float(x)
        return v if math.isfinite(v) and v > 0 else 0.
    except (TypeError, ValueError):
        return 0.


def _xft():
    """Read Xft.dpi from the current display, if available, without shell tools."""
    try:
        import ctypes as ct
        x = ct.CDLL('libX11.so.6')
        x.XOpenDisplay.argtypes = (ct.c_char_p,)
        x.XOpenDisplay.restype = ct.c_void_p
        x.XGetDefault.argtypes = (ct.c_void_p,ct.c_char_p,ct.c_char_p)
        x.XGetDefault.restype = ct.c_char_p
        x.XCloseDisplay.argtypes = (ct.c_void_p,)
        display = x.XOpenDisplay(None)
        if display:
            try:
                return _number(x.XGetDefault(display,b'Xft',b'dpi'))
            finally:
                x.XCloseDisplay(display)
    except (ImportError, AttributeError, OSError):
        pass
    return 0.


def linux_scale(env, xft, tk_dpi):
    # Desktop scale hints often represent the same setting. Do not multiply them.
    for key in ('DDE_SCALE_FACTOR', 'QT_SCALE_FACTOR', 'GDK_SCALE'):
        hint = _number(env.get(key))
        if 1 <= hint <= 4:
            return hint
    if 96 <= xft <= 384:
        return xft / 96.
    return min(4.,max(1.,_number(tk_dpi)/96.))


def requested_scale(root):
    dpi = float(root.winfo_fpixels('1i'))
    if sys.platform == 'win32':
        import ctypes
        try:
            dpi = ctypes.windll.user32.GetDpiForSystem() or dpi
        except (AttributeError,OSError):
            pass
        return max(1.,min(4.,dpi / 96.))
    if root.tk.call('tk','windowingsystem') == 'x11':
        return linux_scale(os.environ,_xft(),dpi)
    return max(1.,dpi / 96.)


def font_family(names, fallback, windows):
    options = (('Microsoft YaHei UI','Microsoft YaHei','Noto Sans SC','DengXian')
               if windows else ('Noto Sans CJK SC','Source Han Sans SC','Source Han Sans CN',
                                'Noto Sans SC','思源黑体 CN','WenQuanYi Micro Hei',
                                '文泉驿微米黑','Droid Sans Fallback','Microsoft YaHei'))
    actual = {name.casefold():name for name in names}
    return next((actual[n.casefold()] for n in options if n.casefold() in actual),fallback)


def px(n):
    return int(round(n*_scale))


def face(size=10, bold=False):
    # Keep small Chinese labels legible even at 96 dpi.
    height = {9:13,10:14,11:15}.get(size, size*96./72)
    return (UI_FONT, -px(height), 'bold' if bold else 'normal')


def fit(win, width, height, min_width=0, min_height=0):
    w = min(px(width), max(320,win.winfo_screenwidth()-px(40)))
    h = min(px(height), max(240,win.winfo_screenheight()-px(94)))
    if min_width or min_height:
        win.minsize(min(w,px(min_width)),min(h,px(min_height)))
    return w,h


def window(win,*dimensions):
    w,h = fit(win,*dimensions)
    win.geometry('%dx%d' % (w,h))
    return w,h


def install(root):
    global _scale,UI_FONT
    from tkinter import font,ttk
    if hasattr(root,'_desktop_scale'):
        return root._desktop_scale
    # Keep dialog controls accessible on small displays and at high text zoom.
    available = min(root.winfo_screenwidth()/920.,root.winfo_screenheight()/680.)
    _scale = round(max(1.,min(requested_scale(root),available)),3)
    root._desktop_scale = _scale
    root.tk.call('tk','scaling',_scale*96./72)
    default = font.Font(root=root,name='TkDefaultFont',exists=True).actual('family')
    UI_FONT = font_family(font.families(root),default,sys.platform=='win32')
    for name in ('TkDefaultFont','TkTextFont','TkMenuFont','TkHeadingFont','TkCaptionFont',
                 'TkSmallCaptionFont','TkIconFont','TkTooltipFont'):
        if name in font.names(root):
            font.Font(root=root,name=name,exists=True).configure(family=UI_FONT,
                size=-px(13 if name in ('TkSmallCaptionFont','TkTooltipFont') else 14))
    for kind in ('Text','Listbox','Entry','TEntry','TCombobox','TCombobox*Listbox','Spinbox'):
        root.option_add('*'+kind+'*Font','TkTextFont')
    style = ttk.Style(root)
    if 'clam' in style.theme_names():
        style.theme_use('clam')
    style.configure('.',font=face())
    style.configure('TButton',padding=(px(10),px(5)))
    style.configure('TCombobox',arrowsize=px(15))
    style.configure('TScrollbar',arrowsize=px(15))
    style.configure('TCheckbutton',indicatorsize=px(14),indicatormargin=(px(2),0,px(5),0))
    style.configure('TRadiobutton',indicatorsize=px(14))
    line = font.Font(root=root,name='TkTextFont',exists=True).metrics('linespace')
    style.configure('Treeview',rowheight=max(px(27),line+px(7)),font=face())
    style.configure('Treeview.Heading',font=face(10,True),padding=(px(5),px(5)))
    return _scale
