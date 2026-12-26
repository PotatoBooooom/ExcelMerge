import desktop_style as ui
import os,sys,subprocess,queue,threading
import tkinter as tk
from tkinter import ttk,messagebox
import pick26 as filedialog
from pathlib import Path
from collections import Counter
import gather as g

from etvalues import GUIDE
import help_text
HELP=help_text.GATHER

def show(parent):
    w=tk.Toplevel(parent);w.title('按原表归集文件  ·  Excel 合并工具 2.7.2')
    ui.window(w,1160,740,760,520)
    area=ttk.Frame(w,padding=12);area.pack(fill='both',expand=True)
    def var(t=''):return tk.StringVar(w,value=t)
    def line():
        a=ttk.Frame(area);a.pack(fill='x',pady=3);return a
    def btn(a,title,cmd,side='left'):
        b=ttk.Button(a,text=title,command=cmd);b.pack(side=side,padx=3);return b
    def msg(t):messagebox.showinfo('按原表归集',t,parent=w)
    ctx={'items':[],'refs':[],'busy':False,'last':None,'signature':None,'timer':None}
    def helpme(*args):
        from tkinter.scrolledtext import ScrolledText
        win=tk.Toplevel(w);win.title('归集说明')
        t=ScrolledText(win,wrap='word',width=76,height=24,spacing2=5,spacing3=9,padx=14,pady=14)
        t.pack(fill='both',expand=True);t.insert('1.0',HELP);t.config(state='disabled')
    def openpath(path):
        try:
            if not path:return
            if os.name=='nt':os.startfile(str(path))
            else:subprocess.Popen(['open' if sys.platform=='darwin' else 'xdg-open',str(path)])
        except OSError as e:msg(str(e))
    base=var();out=var();words=var(g.IGNORE);query=var()
    info=var('先添加反馈文件夹。可直接选所有反馈的上一级，或逐个添加。')
    def location(name,v,clear=False):
        def choose():
            p=filedialog.askdirectory(parent=w,title=name)
            if p:v.set(p)
        a=line();btn(a,name,choose)
        if clear:btn(a,'清空',lambda:v.set(''),'right')
        ttk.Entry(a,textvariable=v).pack(side='left',fill='x',expand=True,padx=5)
    a=line();ttk.Label(a,text='按原表归集文件',font=(ui.UI_FONT,15,'bold')).pack(side='left')
    ttk.Label(a,text='    一张原表一个文件夹  ·  原样复制，不合并内容',foreground='#176273').pack(side='left')
    btn(a,'使用说明 F1',helpme,'right');w.bind('<F1>',helpme)
    location('下发原件（可选）',base,True)
    a=line();buttons=ttk.Frame(a);buttons.pack(side='left')
    roots=tk.Listbox(a,height=4,selectmode='extended',exportselection=False)
    sy=ttk.Scrollbar(a,command=roots.yview);sy.pack(side='right',fill='y')
    roots.config(yscrollcommand=sy.set);roots.pack(side='left',expand=True,fill='both',padx=6)
    def add():
        p=filedialog.askdirectory(parent=w,title='添加一位反馈人的目录或多份反馈的上一级')
        if p and p not in roots.get(0,'end'):
            roots.insert('end',p);roots.see('end')
            if not out.get():out.set(str(Path(p).parent))
    def remove():
        for i in reversed(roots.curselection()):roots.delete(i)
    for desc,fn in [('添加反馈目录',add),('移除所选目录',remove)]:
        ttk.Button(buttons,text=desc,command=fn).pack(fill='x',pady=1,padx=3)
    location('输出目录',out)
    a=line();ttk.Label(a,text='文件名排除词').pack(side='left')
    scanbtn=btn(a,'扫描预览',lambda:launch(False),'right')
    ttk.Entry(a,textvariable=words).pack(side='left',fill='x',expand=True,padx=6)
    a=line();ttk.Label(a,text='搜索').pack(side='left')
    ttk.Entry(a,textvariable=query,width=18).pack(side='left',padx=5)
    filt=ttk.Combobox(a,values=['全部','可归集','待指定','已忽略','已排除','访问失败','待解压'],state='readonly',width=10)
    filt.current(0);filt.pack(side='left')
    btn(a,'指定对应表',lambda:edit('assign'));btn(a,'排除所选',lambda:edit('skip'));btn(a,'恢复判断',lambda:edit('reset'))
    foot=ttk.Frame(area);foot.pack(side='bottom',fill='x',pady=5)
    scope=ttk.Combobox(foot,values=['全部可归集项','仅选中可归集项'],state='readonly',width=16)
    scope.current(0);scope.pack(side='left')
    run=btn(foot,'复制归集',lambda:launch(True),'right')
    openbtn=btn(foot,'打开结果',lambda:openpath(ctx['last']),'right');openbtn.config(state='disabled')
    ttk.Label(foot,text='   搜索只筛选显示，双击定位来源目录。').pack(side='left')
    ttk.Label(area,textvariable=info,foreground='#155968',wraplength=ui.px(740)).pack(side='bottom',anchor='w')
    body=ttk.Frame(area);body.pack(fill='both',expand=True,pady=5)
    columns=['状态','来源标记','对应原表 / 分组','反馈文件','判断依据','完整来源路径']
    tree=ttk.Treeview(body,columns=columns,show='headings',selectmode='extended')
    sx=ttk.Scrollbar(body,orient='horizontal',command=tree.xview);sy=ttk.Scrollbar(body,command=tree.yview)
    tree.config(xscrollcommand=sx.set,yscrollcommand=sy.set)
    sx.pack(side='bottom',fill='x');sy.pack(side='right',fill='y');tree.pack(fill='both',expand=True)
    for c,width in zip(columns,[88,135,360,200,190,680]):
        tree.heading(c,text=c);tree.column(c,width=ui.px(width),stretch=False)
    tree.tag_configure('ok',foreground='#126147');tree.tag_configure('wait',foreground='#a04112')
    tree.tag_configure('off',foreground='#727780')
    def reveal(e):
        i=tree.identify_row(e.y)
        if i:openpath(ctx['items'][int(i)].path.parent)
    tree.bind('<Double-1>',reveal)
    def refresh(*args):
        tree.delete(*tree.get_children())
        keys=query.get().casefold().split()
        for j,item in enumerate(ctx['items']):
            if filt.current()>0 and filt.get()!=item.status:continue
            row=item.values()
            if keys and not all(k in ' '.join(row).casefold() for k in keys):continue
            tag='ok' if item.status=='可归集' else 'off' if item.status in ('已忽略','已排除') else 'wait'
            tree.insert('','end',iid=str(j),values=row,tags=(tag,))
        cnt=Counter(i.status for i in ctx['items'])
        info.set('显示 %d / %d 份   '%(len(tree.get_children()),len(ctx['items']))+'   '.join('%s %s'%p for p in cnt.items()))
    filt.bind('<<ComboboxSelected>>',refresh)
    def delayed(*args):
        if ctx['timer']:w.after_cancel(ctx['timer'])
        ctx['timer']=w.after(200,refresh)
    query.trace_add('write',delayed)
    def edit(action):
        if ctx['busy']:return
        ids=list(map(int,tree.selection()))
        if not ids:return msg('请先选中清单中的文件。')
        if action!='assign':
            from copy import copy
            for j in ids:
                if action=='skip':ctx['items'][j].skip=True
                else:ctx['items'][j]=copy(ctx['original'][j])
            refresh();return
        if any(ctx['items'][j].state not in ('可归集','待指定') for j in ids):return msg('仅能为可归集或待指定文件选择原表。')
        dlg=tk.Toplevel(w);dlg.title('给所选 %d 份文件指定同一张原表'%len(ids));dlg.transient(w)
        term=tk.StringVar(dlg);ttk.Entry(dlg,textvariable=term).pack(fill='x',padx=10,pady=6)
        box=tk.Listbox(dlg,width=85,height=15,exportselection=False);box.pack(fill='both',expand=True,padx=10)
        choices=[]
        def update(*args):
            choices[:]=[t for t in ctx['refs'] if term.get().casefold() in str(t).casefold()]
            box.delete(0,'end')
            for t in choices:box.insert('end',str(t))
        def apply():
            if not box.curselection():return
            t=choices[box.curselection()[0]]
            for j in ids:
                e=ctx['items'][j];e.skip=False;e.state='可归集';e.reason='手工指定';e.target=t
            dlg.destroy();refresh()
        term.trace_add('write',update);update();btn(dlg,'确定对应表',apply);dlg.grab_set()
    q=queue.Queue()
    def poll():
        while not q.empty():
            tag,v=q.get()
            if tag=='msg':info.set(v);continue
            ctx['busy']=False;run.config(state='normal');scanbtn.config(state='normal')
            if tag=='error':
                info.set('任务未完成');messagebox.showerror('请核对',v,parent=w)
            elif tag=='scan':
                from copy import copy
                ctx['refs'],ctx['items']=v;ctx['original']=list(map(copy,ctx['items']))
                query.set('');filt.current(0);refresh()
                if not ctx['items']:msg('没有找到反馈表。请检查所选目录，压缩包请先解压。')
                elif not any(e.status=='可归集' for e in ctx['items']):
                    msg('没有自动对应的表。请检查是否选了同一批下发任务，或选中反馈文件点“指定对应表”。')
            else:
                path,cnt=v;ctx['last']=path;openbtn.config(state='normal')
                info.set('   '.join('%s %s'%p for p in cnt.items()))
                msg(info.get()+'\n请查看归集清单和分表统计。\n'+str(path))
        if ctx['busy']:w.after(100,poll)
    def launch(save):
        if ctx['busy']:return
        sig=(base.get().strip(),roots.get(0,'end'),words.get())
        output=out.get().strip()
        if save:
            if ctx['signature']!=sig:return msg('目录或排除词已变化，请先扫描预览。')
            from copy import copy
            items=list(map(copy,ctx['items']));selected=set(tree.selection())
            if scope.current()==1:
                for i,e in enumerate(items):
                    if str(i) not in selected and e.status=='可归集':e.skip=True
            ok=[e for e in items if e.status=='可归集']
            if not ok:return msg('没有可复制的文件。可用“指定对应表”处理待指定项。')
            if not messagebox.askokcancel('确认复制','%s：%d 份文件，%d 张对应表。另有 %d 份不复制。\n不移动原件，不合并数据。\n输出到 %s'%(scope.get(),len(ok),len(set(e.target for e in ok)),len(items)-len(ok),output),parent=w):return
        else:
            ctx['signature']=sig;ctx['items']=[];refresh()
        ctx['busy']=True;run.config(state='disabled');scanbtn.config(state='disabled');info.set('正在处理…')
        def worker():
            def note(t):q.put(('msg',t))
            try:
                result=g.collect(ctx['refs'],items,output,note) if save else g.scan(*sig,notify=note)
                q.put(('save' if save else 'scan',result))
            except Exception as e:q.put(('error',str(e) or type(e).__name__))
        threading.Thread(target=worker,daemon=True).start();poll()
    w.task_busy=lambda:ctx['busy']
    w.protocol('WM_DELETE_WINDOW',lambda:msg('请等待处理结束。') if ctx['busy'] else w.destroy())
    return w
