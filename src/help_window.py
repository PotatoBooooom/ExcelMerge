"""Searchable, keyboard-friendly offline help."""
import desktop_style as ui
import os
from pathlib import Path
import subprocess
import tkinter as tk
from tkinter import ttk
import help_text

def show(parent, current, face, version):
    win=tk.Toplevel(parent)
    win.title("使用说明  ·  Excel 合并工具 "+version)
    win.transient(parent)
    width,height=ui.fit(win,968,700,590,370)
    win.geometry('%dx%d+%d+%d'%(width,height,max(0,(win.winfo_screenwidth()-width)//2),max(0,(win.winfo_screenheight()-height)//2-18)))
    win.configure(bg='#FFFFFF')
    chapters=help_text.sections()
    default={'auto':1,'manual':2}.get(current,0)
    ink='#143247'; teal='#076C63'; pale='#F0F5F8'
    nav=tk.Frame(win,bg=pale)
    nav.pack(side='left',fill='y')
    tk.Label(nav,text='使用说明',font=face(15,True),bg=pale,fg=ink).pack(anchor='w',padx=15,pady=(16,9))
    tk.Label(nav,text='搜索标题和正文',font=face(9),fg='#435F71',bg=pale).pack(anchor='w',padx=15)
    search=tk.StringVar(win)
    entry=ttk.Entry(nav,textvariable=search,width=18)
    entry.pack(fill='x',padx=14,pady=(4,9))
    menu=tk.Frame(nav,bg=pale)
    menu.pack(fill='both',expand=True,padx=(8,0),pady=(0,8))
    topics=tk.Listbox(menu,width=19,bd=0,highlightthickness=0,relief='flat',bg=pale,fg=ink,font=face(10),activestyle='none',selectbackground=teal,selectforeground='white',exportselection=False)
    side=ttk.Scrollbar(menu,command=topics.yview)
    topics.configure(yscrollcommand=side.set)
    side.pack(side='right',fill='y')
    topics.pack(side='left',fill='both',expand=True)
    panel=tk.Frame(win,bg='white')
    panel.pack(side='left',fill='both',expand=True,padx=(18,8),pady=14)
    title=tk.Label(panel,font=face(15,True),fg=teal,bg='white')
    title.pack(anchor='w',pady=(2,12))
    foot=tk.Frame(panel,bg='white')
    foot.pack(side='bottom',fill='x',pady=(10,0))
    ttk.Button(foot,text='关闭',command=win.destroy).pack(side='right',padx=8)
    base=Path(__file__).resolve().parent
    folder=next((p for p in [base/'samples',base.parent/'试用样表'] if p.is_dir()),None)
    if folder:
        def samples():
            try:
                if os.name=='nt':os.startfile(str(folder))
                else:subprocess.Popen(['xdg-open',str(folder)])
            except OSError:
                from tkinter import messagebox
                messagebox.showinfo('试用样表',str(folder),parent=win)
        ttk.Button(foot,text='打开试用样表',command=samples).pack(side='left')
    body=tk.Text(panel,bg='white',fg=ink,cursor='arrow',font=face(11),wrap='char',bd=0,highlightthickness=0,spacing2=4,spacing3=6,padx=3,pady=4)
    sb=ttk.Scrollbar(panel,command=body.yview)
    sb.pack(side='right',fill='y')
    body.configure(yscrollcommand=sb.set)
    body.pack(fill='both',expand=True)
    body.tag_configure('section',foreground=teal,font=face(11,True),spacing1=6)
    body.tag_configure('hit',background='#FFE7A0',foreground='#443600')
    rows=[]
    def display(event=None):
        selected=topics.curselection()
        if not selected and rows:return
        name,content=chapters[rows[selected[0]]] if rows else ('未找到相关内容','换一个关键词，或清空搜索框查看所有章节。')
        title.configure(text=name)
        body.configure(state='normal')
        body.delete('1.0','end')
        for line in content.strip().splitlines():
            if line.strip()==name:continue
            body.insert('end',line+'\n','section' if 0<len(line.strip())<=24 and line[:1] not in ' •0123456789' and not line.endswith('。') else '')
        q=search.get().strip()
        if q:
            pos='1.0'
            while True:
                loc=body.search(q,pos,stopindex='end',nocase=True,exact=True)
                if not loc:break
                pos=loc+'+%dc'%len(q)
                body.tag_add('hit',loc,pos)
        body.configure(state='disabled')
        body.yview_moveto(0)
    def refresh(*_):
        q=search.get().strip().casefold()
        rows[:]=[i for i,(a,b) in enumerate(chapters) if q in (a+'\n'+b).casefold()]
        topics.delete(0,'end')
        for i in rows:topics.insert('end','  '+chapters[i][0])
        if rows:
            sel=0 if q else rows.index(default)
            topics.selection_set(sel);topics.activate(sel);topics.see(sel)
        display()
    search.trace_add('write',refresh)
    topics.bind('<<ListboxSelect>>',display)
    win.bind('<Escape>',lambda e:win.destroy())
    win.bind('<Control-f>',lambda e:entry.focus_set())
    refresh()
    win.lift()
    entry.focus_set()
    return win
