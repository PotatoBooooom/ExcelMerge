"""Check actual layout without changing OS settings. Pass src and 1, 1.25, 1.5 or 0 for native DPI."""
import os, sys, tempfile
from pathlib import Path
from tkinter import ttk
import tkinter as tk
import tkinter.font as tkfont
base=Path(sys.argv[1]).resolve()
sys.path[:0]=[str(base),str(base/'Lib/site-packages')]
if (base/'tcl').is_dir():
    os.environ['TCL_LIBRARY']=str(base/'tcl/tcl8.6')
    os.environ['TK_LIBRARY']=str(base/'tcl/tk8.6')
os.environ['OPENPYXL_LXML']='False'
import desktop_style as ui
import merge_tool, pick26
ui.prepare()
def walk(win):
    for c in win.winfo_children():
        if isinstance(c,tk.Toplevel):continue
        yield c
        yield from walk(c)
def test(factor,work):
    os.environ['EMS_STATE_DIR']=str(work)
    r=tk.Tk()
    r.attributes('-alpha',0)
    r.geometry('+5000+3000')
    if factor:
        tk.Misc.winfo_screenwidth=lambda self:1920
        tk.Misc.winfo_screenheight=lambda self:1080
        ui.requested_scale=lambda root:factor
    errors=[]
    def fail(cls,err,trace):
        errors.append((cls.__name__,str(err)))
    r.report_callback_exception=fail
    a=merge_tool.launch_gui(root=r,mainloop=False)
    r.update()
    print('Screen',r.winfo_screenwidth(),r.winfo_screenheight(),'scale',round(a.home.factor,3),'window',r.winfo_width(),r.winfo_height(),ui.UI_FONT)
    assert abs(a.home.factor-ui._scale)<.01
    assert r.winfo_width()<=r.winfo_screenwidth() and r.winfo_height()<=r.winfo_screenheight()
    assert len(a.home.targets)==14
    if float(r.tk.call('info','tclversion')) >= 8.6:
        assert len(a.home.art) >= 10, 'missing smooth icons'
    if factor:assert abs(a.home.factor-factor)<.01
    assert ttk.Style(r).lookup('Treeview','rowheight')>=tkfont.Font(root=r,name='TkTextFont',exists=True).metrics('linespace')
    for k,x,y,w,h in a.home.targets:
        assert x>=0 and (x+w)*ui._scale<=a.home.view.winfo_width()+1
        assert y>=0 and (y+h)*ui._scale<=a.home.extent+1
    def inspect(win,key):
        win.update_idletasks();win.update()
        for c in walk(win):
            if not c.winfo_manager() or not c.master.winfo_ismapped():continue
            if c.winfo_class() not in ('TButton','TCheckbutton','TRadiobutton','Button','TLabel'):continue
            txt=str(c.cget('text'))
            if not txt:continue
            if not c.winfo_ismapped() or c.winfo_width()+3<c.winfo_reqwidth() and not c.winfo_class()=='TLabel':
                errors.append((key,txt,c.winfo_width(),c.winfo_reqwidth()))
    data = base/'samples'/'A_下发.xlsx'
    if not data.is_file():
        data = base.parent/'试用样表'/'A_下发.xlsx'
    assert data.is_file(), data
    original = pick26.askopenfilename
    def popup(key, action):
        before = set(r.winfo_children())
        action()
        top, = [child for child in r.winfo_children()
                if child not in before and isinstance(child,tk.Toplevel)]
        top.attributes('-alpha',0)
        top.geometry('+5000+3000')
        inspect(top,key)
        assert top.winfo_width()<=r.winfo_screenwidth() and top.winfo_height()<r.winfo_screenheight(),key
        top.destroy()
    def click(text):
        button, = [c for c in walk(r) if c.winfo_class()=='TButton'
                   and c.winfo_ismapped() and c.cget('text')==text]
        button.invoke()
    try:
        pick26.askopenfilename=lambda **kw:str(data)
        inspect(r,'home')
        for tool in ('split','append'):
            popup(tool, a.home.commands[tool])
        for page in ('auto','manual','home'):
            a.switch_page(page);r.update()
            if page=='auto':
                click('选择原表')
                r.update()
                popup('policy',lambda:click('修改规则与标记'))
                popup('protection',lambda:click('工作表与保护区'))
            if page!='home':inspect(r,page)
        for name in ('help','smart','batch','gather','compare','clean','dedup','xlsx','csv'):
            w=a.home.commands[name]()
            w.attributes('-alpha',0)
            w.geometry('+5000+3000')
            inspect(w,name)
            w.destroy()
    finally:
        pick26.askopenfilename=original
        r.destroy()
    print('widgets',errors)
    assert not errors,errors

if __name__=='__main__':
    assert ui.linux_scale({},144,96)==1.5
    assert ui.linux_scale({'DDE_SCALE_FACTOR':'2','QT_SCALE_FACTOR':'2'},192,192)==2
    assert ui.linux_scale({'GDK_SCALE':'n/a'},0,96)==1
    assert ui.font_family(['WenQuanYi Micro Hei'],'sans',False)=='WenQuanYi Micro Hei'
    with tempfile.TemporaryDirectory() as temp:test(float(sys.argv[2]),Path(temp))
