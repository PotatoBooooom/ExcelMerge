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
import rulesui26
HELP=help_text.SMART+'\n\n'+rulesui26.HELP+'\n\n'+GUIDE

def show(parent):
    w=tk.Toplevel(parent);w.title('批量回填  ·  Excel 合并工具 2.7.2')
    ui.window(w,1160,740,760,520)
    area=ttk.Frame(w,padding=12);area.pack(fill='both',expand=True)
    def var(t=''):return tk.StringVar(w,value=t)
    def line():
        a=ttk.Frame(area);a.pack(fill='x',pady=3);return a
    def btn(a,title,cmd,side='left'):
        b=ttk.Button(a,text=title,command=cmd);b.pack(side=side,padx=3);return b
    def msg(t):messagebox.showinfo('批量回填',t,parent=w)
    ctx={'items':[],'refs':[],'busy':False,'last':None,'signature':None,'timer':None}
    def helpme(*args):
        from tkinter.scrolledtext import ScrolledText
        win=tk.Toplevel(w);win.title('回填说明')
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
    a=line();ttk.Label(a,text='批量回填',font=(ui.UI_FONT,15,'bold')).pack(side='left')
    ttk.Label(a,text='    按下发目录匹配反馈，核对后生成整批主表',foreground='#176273').pack(side='left')
    btn(a,'使用说明 F1',helpme,'right');w.bind('<F1>',helpme)
    location('1  下发原件',base,True)
    a=line();buttons=ttk.Frame(a);buttons.pack(side='left')
    roots=tk.Listbox(a,height=3,selectmode='extended',exportselection=False)
    sy=ttk.Scrollbar(a,command=roots.yview);sy.pack(side='right',fill='y')
    roots.config(yscrollcommand=sy.set);roots.pack(side='left',expand=True,fill='both',padx=6)
    def add():
        p=filedialog.askdirectory(parent=w,title='添加一位反馈人的目录或多份反馈的上一级')
        if p and p not in roots.get(0,'end'):
            roots.insert('end',p);roots.see('end')
            if not out.get():out.set(str(Path(p).parent))
    def remove():
        for i in reversed(roots.curselection()):roots.delete(i)
    for desc,fn in [('2  添加反馈目录',add),('移除所选目录',remove)]:
        ttk.Button(buttons,text=desc,command=fn).pack(fill='x',pady=1,padx=3)
    location('3  输出目录',out)
    a=line();ttk.Label(a,text='文件名排除词').pack(side='left')
    scanbtn=btn(a,'扫描预览',lambda:launch(False),'right')
    ttk.Entry(a,textvariable=words).pack(side='left',fill='x',expand=True,padx=6)
    a=line();ttk.Label(a,text='搜索').pack(side='left')
    ttk.Entry(a,textvariable=query,width=18).pack(side='left',padx=5)
    filt=ttk.Combobox(a,values=['全部','可归集','待指定','已忽略','已排除','访问失败','待解压'],state='readonly',width=10)
    filt.current(0);filt.pack(side='left')
    btn(a,'指定对应表',lambda:edit('assign'));btn(a,'排除所选',lambda:edit('skip'));btn(a,'恢复判断',lambda:edit('reset'))
    policy=rulesui26.Policy(w,'batch')
    def rule_changed():
        create.config(state='disabled');info.set('规则已修改，请重新分析。')
    a=line()
    btn(a,'修改规则与标记',lambda:policy.edit(rule_changed) if not ctx['busy'] else None)
    ttk.Label(a,textvariable=policy.label,foreground='#075E58').pack(side='left',padx=6)
    ordered=tk.BooleanVar(w,value=False)
    bar=line()
    btn(bar,'核对误填',lambda:review_rows())
    ttk.Checkbutton(bar,text='重复组反馈不同时也按原序回填（确认未重排后勾选）',variable=ordered).pack(side='left')
    foot=ttk.Frame(area);foot.pack(side='bottom',fill='x',pady=5)
    scope=ttk.Combobox(foot,values=['全部已对应项','仅选中已对应项'],state='readonly',width=16)
    scope.current(0);scope.pack(side='left')
    run=btn(foot,'分析修改',lambda:launch(True),'right')
    openbtn=btn(foot,'打开目录',lambda:openpath(ctx['last']),'right');openbtn.config(state='disabled')
    create=btn(foot,'生成主表',lambda:launch(2),'right')
    create.config(state='disabled')
    btn(foot,'查看报告',lambda:openpath(ctx['last']/'回填核查报告.xlsx') if ctx['last'] else msg('请先分析修改。'),'right')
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
        if any(ctx['items'][j].state not in ('可归集','待指定') for j in ids):return msg('仅能为已对应或待指定文件选择原表。')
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
    ctx.update(excluded=set(),review=[])
    def review_rows():
        if ctx['busy']:return
        data=ctx['review']
        if not data:return msg('请先分析修改。有可回填或冲突的内容时可核对误填。')
        chosen=set(ctx['excluded'])
        dlg=tk.Toplevel(w);dlg.transient(w);dlg.title('核对误填')
        ui.window(dlg,1140,610)
        ttk.Label(dlg,text='选中一格会排除该来源文件、该工作表、该行的全部修改。可用 Ctrl 或 Shift 多选。').pack(anchor='w',padx=10,pady=8)
        top=ttk.Frame(dlg);top.pack(fill='x',padx=8)
        filt2=ttk.Combobox(top,state='readonly',values=['原始冲突','全部候选','已排除'],width=10)
        filt2.current(0 if any(x[-1] for x in data) else 1);filt2.pack(side='left')
        term=var();ttk.Label(top,text='  搜索行号、文件或内容  ').pack(side='left')
        ttk.Entry(top,textvariable=term,width=24).pack(side='left')
        status=var();ttk.Label(top,textvariable=status).pack(side='right')
        bottom=ttk.Frame(dlg);bottom.pack(side='bottom',fill='x',padx=8,pady=8)
        frame=ttk.Frame(dlg);frame.pack(fill='both',expand=True,padx=8,pady=6)
        cols=['状态','来源文件夹 / 文件','工作表','反馈行','来源格','反馈值','目标格','原表','完整来源路径']
        grid=ttk.Treeview(frame,columns=cols,show='headings',selectmode='extended')
        for c,width in zip(cols,[84,210,100,70,75,225,75,250,650]):
            grid.heading(c,text=c);grid.column(c,width=ui.px(width),stretch=False)
        for direction,method,r,c,sticky in [('vertical',grid.yview,0,1,'ns'),('horizontal',grid.xview,1,0,'ew')]:
            sb=ttk.Scrollbar(frame,orient=direction,command=method);sb.grid(row=r,column=c,sticky=sticky)
            grid.configure(**{('y' if r==0 else 'x')+'scrollcommand':sb.set})
        grid.grid(row=0,column=0,sticky='nsew');frame.rowconfigure(0,weight=1);frame.columnconfigure(0,weight=1)
        page=0
        total=0
        def turn(step):
            nonlocal page
            page=max(0,min(page+step,max(0,(total-1)//500)))
            render()
        btn(top,'上一页',lambda:turn(-1));btn(top,'下一页',lambda:turn(1))
        def render(*args):
            nonlocal page,total
            if args:page=0
            grid.delete(*grid.get_children())
            k=filt2.current();s=term.get().strip().casefold();n=0
            for z,rec in enumerate(data):
                p,name,j,t,target,src,value,mixed=rec
                skip=rec[:3] in chosen
                if (k==0 and not mixed) or (k==2 and not skip):continue
                if s and s not in ' '.join(map(str,rec[:-1])).casefold():continue
                n+=1
                if page*500<n<=page*500+500:grid.insert('','end',iid=str(z),values=('已排除' if skip else '原始冲突' if mixed else '候选','/'.join(Path(p).parts[-2:]),name,j,src,value,target,t,p))
            total=n
            if page and page*500>=n:return turn(-1)
            status.set('第 %d/%d 页  共 %d 格  排除 %d 行'%(page+1,max(1,(n+499)//500),n,len(chosen)))
        def mark(skip):
            for z in grid.selection():
                key=data[int(z)][:3]
                if skip:chosen.add(key)
                else:chosen.discard(key)
            render()
        def apply_rows():
            ctx['excluded']=chosen
            create.config(state='disabled');dlg.destroy();launch(True)
        btn(bottom,'排除所选来源行',lambda:mark(True));btn(bottom,'恢复所选',lambda:mark(False))
        btn(bottom,'确认并重新分析',apply_rows,'right');btn(bottom,'取消',dlg.destroy,'right')
        term.trace_add('write',render);filt2.bind('<<ComboboxSelected>>',render);render();dlg.grab_set()
    q=queue.Queue()
    def poll():
        while not q.empty():
            tag,v=q.get()
            if tag=='msg':info.set(v);continue
            ctx['busy']=False;run.config(state='normal');scanbtn.config(state='normal')
            if tag=='analyzed':
                result,ctx['review']=v
                path,cnt,plan=result;ctx.update(last=path,plan=plan);openbtn.config(state='normal')
                if plan[3]:create.config(state='normal')
                info.set('   '.join('%s %s'%p for p in cnt.items()))
                msg(info.get()+('\n'+GUIDE if cnt.get('ET公式格') else '')+'\n点“核对误填”可排除来源行。请查看报告核对浅蓝底和异常。未回填的下发表格会一并复制。')
            elif tag=='error':
                info.set('任务未完成');messagebox.showerror('请核对',v,parent=w)
            elif tag=='scan':
                from copy import copy
                ctx['refs'],ctx['items']=v;ctx['original']=list(map(copy,ctx['items']))
                query.set('');filt.current(0);refresh()
                if not ctx['items']:msg('没有找到反馈表。请检查所选目录，压缩包请先解压。')
                elif not any(e.status=='可归集' for e in ctx['items']):
                    msg('没有自动对应的表。请检查是否选了同一批下发任务，或选中反馈文件点“指定对应表”。')
            else:
                info.set('已生成 %d 份汇总主表'%v)
                msg(info.get()+'\n'+str(ctx['last']/'汇总主表'))
        if ctx['busy']:w.after(100,poll)
    def launch(save):
        if ctx['busy']:return
        sig=(base.get().strip(),roots.get(0,'end'),words.get())
        output=out.get().strip();order=ordered.get();rules=policy.args()
        if not sig[0]:return msg('请选择下发原件目录')
        if save and not output:return msg('请选择输出目录')
        if save:
            if ctx['signature']!=sig:return msg('目录或排除词已变化，请先扫描预览。')
            from copy import copy
            items=list(map(copy,ctx['items']));selected=set(tree.selection())
            if scope.current()==1:
                for i,e in enumerate(items):
                    if str(i) not in selected and e.status=='可归集':e.skip=True
            ok=[e for e in items if e.status=='可归集']
            if not ok and save!=2 and not messagebox.askokcancel('未匹配反馈','没有可分析的反馈，仍然复制全部下发表格？',parent=w):return
            token=(sig,output,order,tuple((e.path,e.target,e.status) for e in items))
            if save==2:
                if token!=ctx.get('token') or rules!=ctx.get('rules'):return msg('选择或合并规则已变，请重新分析。')
                if not messagebox.askokcancel('生成主表','请确认已核对分析报告。冲突格保留原值，未回填的原样复制。\n'+policy.label.get()+'',parent=w):return
            else:
                if token!=ctx.get('token') and ctx['excluded']:
                    return msg('已有排除记录，请恢复原选择，或重新扫描清空排除记录。')
                ctx['token']=token;ctx['rules']=rules
                ctx['review']=[]
        else:
            ctx.update(excluded=set(),review=[],token=None)
            ctx['signature']=sig;ctx['items']=[];refresh()
        create.config(state='disabled');ctx['busy']=True;run.config(state='disabled');scanbtn.config(state='disabled');info.set('正在处理…')
        def worker():
            def note(t):q.put(('msg',t))
            try:
                import smart
                if save==2:
                    smart.generate(ctx['plan'],ctx['last'],note)
                    q.put(('done',len(ctx['plan'][3])))
                elif save:
                    rows=[]
                    if ctx['excluded']:
                        for path,d in ctx['plan'][2].items():
                            if g.digest(path)!=d:raise ValueError('文件已变化，请重新扫描后核对误填。')
                    result=smart.analyze(sig[0],items,output,note,order,ctx['excluded'],rows,**rules)
                    q.put(('analyzed',(result,rows)))
                else:q.put(('scan',g.scan(*sig,notify=note)))
            except Exception as e:q.put(('error',str(e) or type(e).__name__))
        threading.Thread(target=worker,daemon=True).start();poll()
    w.task_busy=lambda:ctx['busy']
    w.protocol('WM_DELETE_WINDOW',lambda:msg('请等待处理结束。') if ctx['busy'] else w.destroy())
    return w
