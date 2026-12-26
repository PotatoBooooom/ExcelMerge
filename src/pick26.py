"""One directory preference for all UOS desktop file pickers."""
import sys
from tkinter import filedialog as native

def state():
    m=sys.modules.get('__main__')
    if not hasattr(m,'set_open_dir'):
        import merge_tool as m
    return m

def choose(name,**kw):
    prefs=state()
    start=prefs.open_dir()
    if start:kw['initialdir']=start
    result=getattr(native,name)(**kw)
    if result:
        prefs.remember_dir(result[0] if isinstance(result,(tuple,list)) else result)
    return result

def askopenfilename(**kw):return choose('askopenfilename',**kw)
def askopenfilenames(**kw):return choose('askopenfilenames',**kw)
def askdirectory(**kw):return choose('askdirectory',**kw)
def asksaveasfilename(**kw):return choose('asksaveasfilename',**kw)
