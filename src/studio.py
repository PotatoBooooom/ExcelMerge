import desktop_style as ui
import os, threading, queue, itertools
import tkinter as tk
from tkinter import ttk, messagebox
import pick26 as filedialog
import dates213 as dates
from process21 import TASKS,table,job,sheets,text

def show(parent,initial=0):
    w=tk.Toplevel(parent)
    w.title('数据处理  ·  Excel 合并工具 2.7.2')
    ui.window(w,1000,720,780,540)
    outer=ttk.Frame(w,padding=16);outer.pack(fill='both',expand=True)
    def line():
        f=ttk.Frame(outer);f.pack(fill='x',pady=4);return f
    def var(v=''):return tk.StringVar(w,value=v)
    task=var(TASKS[initial]);tip=var();state=var('选择文件后点击「预览表头」查看列名和样本。')
    first,last,key,keyb,dest=map(var,['1','1','A','',''])
    files=[[],[]];names=[var(),var()];tabs=[var(),var()]
    results=[];busy=[False];events=queue.Queue()
    def choose(i):
        many=TASKS.index(task.get())>=3
        fn=filedialog.askopenfilenames if many else filedialog.askopenfilename
        ps=fn(parent=w,title='添加待转换文件' if many else '选择待处理表' if TASKS.index(task.get()) else ('选择 B 表' if i else '选择 A 表'),filetypes=[('表格','*.xlsx *.xlsm *.et *.xls *.csv *.XLSX *.XLSM *.ET *.XLS *.CSV')])
        if not ps:return
        ps=list(ps) if many else [ps]
        try:values=sheets(ps[0])
        except Exception as e:return messagebox.showerror('文件读取失败',str(e),parent=w)
        if not values:return messagebox.showerror('没有工作表','请检查源文件。',parent=w)
        openbtn.pack_forget()
        if i==0:reset_fields()
        files[i]=ps;names[i].set(ps[0] if len(ps)==1 else '已选 %d 份，首份为 '%len(ps)+os.path.basename(ps[0]))
        boxes[i]['values']=values;tabs[i].set(values[0])
        if not dest.get():dest.set(os.path.dirname(ps[0]))
        preview(i)
    def preview(i):
        if not files[i]:return
        try:
            with table(files[i][0],tabs[i].get(),int(first.get()),int(last.get())) as (h,rs):
                t.delete(*t.get_children())
                t['columns']=list(range(min(120,len(h))))
                from openpyxl.utils import get_column_letter
                for j,c in enumerate(h[:120]):
                    t.heading(str(j),text=get_column_letter(j+1)+' · '+c)
                    t.column(str(j),width=ui.px(max(130,min(340,len(c)*17+60))),stretch=False)
                for n,r in itertools.islice(rs,12):t.insert('','end',values=[text(x)[:160] for x in r[:120]])
                state.set('预览 %s 表 · 共 %d 列，最多显示 120 列、12 行。'%('AB'[i],len(h)))
        except Exception as e:messagebox.showerror('预览失败',str(e),parent=w)
    bar=line()
    ttk.Label(bar,text='数据处理',font=(ui.UI_FONT,16,'bold')).pack(side='left')
    mode=ttk.Combobox(bar,textvariable=task,values=TASKS,state='readonly',width=20)
    mode.current(initial)
    mode.pack(side='left',padx=20)
    ttk.Label(line(),textvariable=tip,wraplength=ui.px(725),foreground='#176273').pack(anchor='w')
    from guide21 import show_help
    def help_now(*_):
        show_help(w,TASKS.index(task.get()))
        return "break"
    ttk.Button(bar,text="使用说明  F1",command=help_now).pack(side="right")
    w.bind("<F1>",help_now)
    boxes=[];pick=[];prev=[];file_rows=[]
    for i in range(2):
        f=line()
        file_rows.append(f)
        btn=ttk.Button(f,text='选择 '+ 'AB'[i]+' 表',command=lambda i=i:choose(i));btn.pack(side='left');pick.append(btn)
        ttk.Entry(f,textvariable=names[i],state='readonly').pack(side='left',fill='x',expand=True,padx=7)
        box=ttk.Combobox(f,textvariable=tabs[i],width=16,state='readonly');box.pack(side='left');boxes.append(box)
        def select_sheet(event,i=i):
            if i==0:reset_fields()
            preview(i)
        box.bind('<<ComboboxSelected>>',select_sheet)
        btn=ttk.Button(f,text='预览表头',command=lambda i=i:preview(i));btn.pack(side='left',padx=5);prev.append(btn)
    f=line()
    header=f
    def field(label,v,width):
        ttk.Label(f,text=label).pack(side='left')
        e=ttk.Entry(f,textvariable=v,width=width);e.pack(side='left',padx=(5,12));return e
    field('表头起始行',first,4);field('结束行',last,4)
    keys=ttk.Frame(f);keys.pack(side='left')
    klabel=ttk.Label(keys,text='A 主键');klabel.pack(side='left')
    e1=ttk.Entry(keys,textvariable=key,width=16);e1.pack(side='left',padx=(5,12))
    bkey=ttk.Frame(keys);bkey.pack(side='left')
    ttk.Label(bkey,text='B 主键（留空同 A）').pack(side='left')
    e2=ttk.Entry(bkey,textvariable=keyb,width=16);e2.pack(side='left',padx=5)
    flags={};checks=[]
    f=line()
    cleanrow=f
    for k,title,default in [('trim','去首尾空格',1),('line','清换行和隐藏字符',1),('width','全角英数符号转半角',0),('empty','删除空行',1)]:
        flags[k]=tk.BooleanVar(w,value=default)
        b=ttk.Checkbutton(f,text=title,variable=flags[k]);b.pack(side='left',padx=(0,15));checks.append(b)
    numrow=line()
    num_on=tk.BooleanVar(w,value=False)
    num_spec=var()
    def toggle_number():
        if num_on.get():
            colbox.configure(state='normal');colbox.focus_set()
        else:colbox.configure(state='disabled')
    ttk.Checkbutton(numrow,text='文本数字转数值（可求和）',variable=num_on,command=toggle_number).pack(side='left')
    ttk.Label(numrow,text='转换列').pack(side='left',padx=(14,5))
    colbox=ttk.Entry(numrow,textvariable=num_spec,width=20,state='disabled')
    colbox.pack(side='left')
    ttk.Label(numrow,text='例：金额,数量 或 E,F',foreground='#176273').pack(side='left',padx=8)
    datebar=line();dateoptions=line()
    use_date=tk.BooleanVar(w,value=False);split=tk.BooleanVar(w,value=False)
    datecols=var();fmt=var(dates.FORMATS[0]);system=var("自动");lo=var("1990");hi=var("2100")
    def toggle_date():
        if use_date.get():
            dateentry.config(state="normal")
            dateoptions.pack(fill="x",pady=4,before=outputrow)
        else:
            dateentry.config(state="disabled");dateoptions.pack_forget()
    def reset_fields():
        num_spec.set("");num_on.set(False);toggle_number()
        datecols.set("");use_date.set(False);toggle_date()
        system.set("自动")
    def recommend():
        if not files[0]:return messagebox.showinfo("推荐列","请先选择 A 表。",parent=w)
        try:
            with table(files[0][0],tabs[0].get(),int(first.get()),int(last.get())) as (h,rs):
                ds,ns=dates.suggest(h)
            if not ds and not ns:return messagebox.showinfo("推荐列","未识别到明确的日期或金额列，请手动填写。",parent=w)
            from openpyxl.utils import get_column_letter
            def describe(ids):return "、".join(get_column_letter(c+1)+" "+h[c] for c in ids) or "无"
            info="日期列："+describe(ds)+"\n数值列："+describe(ns)+"\n\n应用后将替换当前两项列设置。请先核对，再点开始处理。"
            if not messagebox.askyesno("应用表头推荐？",info,parent=w):return
            def spec(ids):
                names=[]
                for c in ids:
                    name=h[c]
                    if "," in name or "，" in name:
                        name=get_column_letter(c+1)
                        if name in h and h.index(name)!=c:raise ValueError("表头有歧义，请先重命名")
                    names.append(name)
                return ",".join(names)
            a,b=spec(ds),spec(ns)
            use_date.set(bool(ds));datecols.set(a);toggle_date()
            num_on.set(bool(ns));num_spec.set(b);toggle_number()
        except Exception as e:messagebox.showerror("推荐失败",str(e),parent=w)
    ttk.Checkbutton(datebar,text="智能日期修复",variable=use_date,command=toggle_date).pack(side="left")
    ttk.Label(datebar,text="日期列").pack(side="left",padx=6)
    dateentry=ttk.Entry(datebar,textvariable=datecols,width=20,state="disabled");dateentry.pack(side="left")
    ttk.Label(datebar,text="例：下单日期 或 B,D").pack(side="left",padx=6)
    ttk.Button(datebar,text="按表头推荐列",command=recommend).pack(side="right")
    def legend(label):ttk.Label(dateoptions,text=label).pack(side="left",padx=3)
    legend("格式")
    ttk.Combobox(dateoptions,textvariable=fmt,state="readonly",values=dates.FORMATS,width=21).pack(side="left")
    legend("基准")
    ttk.Combobox(dateoptions,textvariable=system,state="readonly",values=dates.SYSTEMS,width=6).pack(side="left")
    legend("年份")
    ttk.Entry(dateoptions,textvariable=lo,width=5).pack(side="left");legend("至")
    ttk.Entry(dateoptions,textvariable=hi,width=5).pack(side="left")
    ttk.Checkbutton(dateoptions,text="时间单独列",variable=split).pack(side="left",padx=6)
    def change(*args):
        i=TASKS.index(task.get())
        w.title(task.get()+'  ·  Excel 合并工具 2.7.2')
        tip.set(['双表共用表头行号。主键可填列名或列字母，例如 A 表填 D、B 表填 F。多列用逗号分隔。','选择 A 表后点“按表头推荐列”，核对日期、金额列。预览为原始数据，处理后请检查修复明细。','单表去重只用 A 表。每组保留首行，重复组另列明细。多列主键可填 D,E。两份表请选“双表比对”。','可多选 XLSX、ET、XLS、CSV，每份取第一张表，统一输出为 XLSX 值表。','可多选，每份取第一张表，生成 UTF-8 CSV。用 Excel 打开 CSV 可能自动转换编号、日期或公式。'][i])
        pick[0].config(text='添加待转换文件' if i>=3 else '选择 A 表' if i==0 else '选择待处理表')
        if i==0:
            file_rows[1].pack(fill="x",pady=4,before=header)
            bkey.pack(side="left")
        else:
            file_rows[1].pack_forget()
            bkey.pack_forget()
        if i in (0,2):keys.pack(side="left")
        else:keys.pack_forget()
        klabel.config(text="去重主键" if i==2 else "A 主键")
        if i==1:
            cleanrow.pack(fill='x',pady=4,before=outputrow)
            numrow.pack(fill='x',pady=4,before=outputrow)
            datebar.pack(fill='x',pady=4,before=outputrow);toggle_date()
        else:
            cleanrow.pack_forget()
            numrow.pack_forget();datebar.pack_forget();dateoptions.pack_forget()
        for b in [pick[1],prev[1],e2]:b.config(state='normal' if i==0 else 'disabled')
        for j,b in enumerate(boxes):
            b.config(state='readonly' if i==0 or (j==0 and i<3) else 'disabled')
            if i>=3 and files[j]:b.current(0)
        e1.config(state='normal' if i in (0,2) else 'disabled')
        for b in checks:b.config(state='normal' if i==1 else 'disabled')
        if i<3 and len(files[0])>1:files[0]=[];names[0].set('');tabs[0].set('');t.delete(*t.get_children())
    def switched(*_):
        reset_fields()
        change()
        openbtn.pack_forget()
        t.delete(*t.get_children());t["columns"]=()
        state.set("选择文件或点击「预览表头」查看样本。")
        if files[0]:preview(0)
    mode.bind('<<ComboboxSelected>>',switched)
    for hv in (first,last):hv.trace_add('write',lambda *_:reset_fields())
    f=line();outputrow=f
    ttk.Label(f,text='输出目录').pack(side='left')
    ttk.Entry(f,textvariable=dest).pack(side='left',expand=True,fill='x',padx=8)
    ttk.Button(f,text='更改目录',command=lambda:dest.set(filedialog.askdirectory(parent=w) or dest.get())).pack(side='left')
    footer=ttk.Frame(outer);footer.pack(side='bottom',fill='x',pady=(8,0))
    note=ttk.Label(footer,text='结果另存为值表，保留原件。公式取缓存值，不复制格式。',wraplength=ui.px(390));note.pack(side='left')
    indicator=ttk.Frame(footer)
    ttk.Label(indicator,text='正在处理…').pack(side='left')
    progress=ttk.Progressbar(indicator,mode='indeterminate',length=155);progress.pack(side='left',padx=8)
    def finish():
        while not events.empty():
            tag,v=events.get()
            if tag=='msg':state.set(v);continue
            busy[0]=False;progress.stop();indicator.pack_forget();note.pack(side='left');run.config(state='normal');mode.config(state='readonly');change()
            pick[0].config(state='normal')
            if tag=='fail':
                state.set('任务未全部完成，请核对输出目录。')
                messagebox.showerror('处理未完成',v,parent=w)
            else:
                results[:]=v;openbtn.pack(side='right',padx=6)
                state.set('已完成 %d 份，点击「打开目录」查看结果。'%len(v))
                messagebox.showinfo('处理完成','\n\n'.join(os.path.basename(p)+'\n'+info for p,info in v[:5])+'\n\n'+os.path.dirname(v[0][0]),parent=w)
        if busy[0]:w.after(120,finish)
    def start():
        i=TASKS.index(task.get());ps=list(files[0])+(files[1] if i==0 else [])
        try:
            if not files[0] or (i==0 and not files[1]) or not dest.get().strip():raise ValueError('请先选择文件及输出目录。')
            spec=num_spec.get().strip() if i==1 and num_on.get() else None
            if spec=='':raise ValueError('请填写需要求和的列，如 金额,数量 或 E,F。')
            ds=datecols.get().strip() if i==1 and use_date.get() else None
            if ds=="":raise ValueError("请填写日期列或点按表头推荐列。")
            if ds and not (lo.get().isdigit() and hi.get().isdigit()):raise ValueError("起止年份应为整数")
            opts=dict(datecols=ds,fmt=fmt.get(),split=split.get(),system=system.get(),year1=lo.get(),year2=hi.get(),numcols=spec,paths=ps,task=i,out=dest.get(),first=int(first.get()),last=int(last.get()),sa=tabs[0].get(),sb=tabs[1].get(),key=key.get(),keyb=keyb.get(),notify=lambda s:events.put(('msg',s)),**{k:b.get() for k,b in flags.items()})
        except Exception as e:return messagebox.showerror('检查设置',str(e),parent=w)
        def worker():
            try:events.put(('ok',job(**opts)))
            except Exception as e:events.put(('fail',str(e) or type(e).__name__))
        busy[0]=True
        for b in [mode,run]+pick:b.config(state='disabled')
        openbtn.pack_forget();note.pack_forget();indicator.pack(side='left');state.set('正在准备数据…')
        progress.start();threading.Thread(target=worker,daemon=True).start();finish()
    run=ttk.Button(footer,text='开始处理',command=start);run.pack(side='right')
    def open_result():
        folder=os.path.abspath(os.path.dirname(results[0][0]))
        try:
            if os.name=='nt':os.startfile(folder)
            else:
                import subprocess
                subprocess.Popen(['xdg-open',folder])
        except OSError as exc:messagebox.showerror('打开目录失败',folder+'\n'+str(exc),parent=w)
    openbtn=ttk.Button(footer,text='打开目录',command=open_result)
    ttk.Label(outer,textvariable=state,wraplength=ui.px(730)).pack(side='bottom',anchor='w')
    fr=ttk.Frame(outer);fr.pack(fill='both',expand=True,pady=6)
    t=ttk.Treeview(fr,show='headings',height=5)
    x=ttk.Scrollbar(fr,orient='horizontal',command=t.xview);y=ttk.Scrollbar(fr,command=t.yview)
    t.config(xscrollcommand=x.set,yscrollcommand=y.set)
    x.pack(side='bottom',fill='x');y.pack(side='right',fill='y');t.pack(fill='both',expand=True)
    change()
    def select_task(i):
        if busy[0]:
            messagebox.showinfo('数据处理','当前任务完成后可切换处理方式。',parent=w)
        elif task.get()!=TASKS[i]:
            mode.current(i);switched()
    w.select_task=select_task
    w.task_busy=lambda:busy[0]
    w.protocol('WM_DELETE_WINDOW',lambda:messagebox.showinfo('正在处理','请等待任务结束再关闭。',parent=w) if busy[0] else w.destroy())
    return w

if __name__=='__main__':
    ui.prepare()
    root=tk.Tk();root.withdraw()
    ui.install(root)
    w=show(root)
    w.bind('<Destroy>',lambda e:root.quit() if e.widget==w else None)
    root.mainloop()
