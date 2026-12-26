import desktop_style as ui
import tkinter as tk
from tkinter import ttk,messagebox
import pick26 as filedialog
from pathlib import Path
import queue,threading,subprocess
from excel_join import analyze,protection
from smart import generate
import rulesui26
from etvalues import GUIDE,HINT

HELP="""单表合并  ·  自动匹配  ·  2.7.2
1. 选择原表。选择接收反馈的那一份，结果另存，不改原文件。
2. 添加被合并文件或反馈文件夹。可多选，也可同时添加多层目录。
3. 点“修改规则与标记”选择是否覆盖、标记样式、新列和新行处理方式。工作表与保护区可选。
4. 点“分析匹配”，在报告中核对列对照、冲突和未处理记录，再点“生成合并表”。
可从手动设置页带入原表、来源、所选页和保护区，主键仍由程序判断。单独选原表时默认分析全部可见且未保护的页。
兼容 xlsx、xlsm、xls 及可读取的 WPS ET。文件夹递归扫描，跳过临时文件、原表、与原表字节相同的副本和本工具标记的输出目录。旧 XLS 变更后转 XLSX 值表，保留 XLS 备份，格式可能变化，含公式的旧页跳过。
工作表按表头、标识值及名称匹配，改名也会识别。删除的页和空白不清除原数据。无表头时尝试根据编号、名称等数据推断。无标题列只在位置可对应时取数，请核对写入明细。跨行合并和无法可靠定位的记录需查看报告。冲突格保留原值。
保护区按原表坐标设置，保护行填 3,5-8，列填 A,B，区域填 C3:D10。保护区不阻止读取主键。覆盖默认标红，可改为底色或不标记。空值不回填。XLSX 和 XLSM 的来源公式不回填，目标公式保留。ET 文件按上次保存值合并。
默认不追加行。开启追加后，仅对可确定的新业务编号追加并标浅蓝。含合计、公式、推断表头等复杂页不自动追加。新增记录有冲突时整条不追加。未匹配页、未处理行和冲突请查报告。

如何核对多人反馈
多份反馈对同一格给出不同的新值时，冲突格保留原值，其余格继续合并。打开「冲突清单」逐个核对来源和目标格。只有一个人填错且标识信息均一致时，需对照分工判断。
编号缺失、编号相同但企业名称或期间不符、仅共享一个编号列的陌生模板，都可能被跳过。请核对「工作表匹配」「未处理」和「列对照」。若需按编号从异构表提取字段，改用手动设置的「只取指定几列」。分析后改过文件，请重新分析。"""+"\n\n"+rulesui26.HELP

def show(parent,app=None,host=None):
    w=parent if host is not None else tk.Toplevel(parent)
    if host is None:
        w.title('单表合并  ·  自动匹配')
        ui.window(w,1080,720)
    area=ttk.Frame(host if host is not None else w,padding=(16,2 if host is not None else 12,16,10))
    area.pack(fill='both',expand=True)
    def line():
        f=ttk.Frame(area);f.pack(fill='x',pady=3);return f
    controls=[]
    def button(f,text,cmd):
        b=ttk.Button(f,text=text,command=cmd,style='Accent.TButton' if text in ('分析匹配','生成合并表','添加被合并文件','选择原表') else 'TButton');b.pack(side='left',padx=3);controls.append(b);return b
    def msg(s):messagebox.showinfo('单表合并',s,parent=w)
    base=tk.StringVar(w);out=tk.StringVar(w);status=tk.StringVar(w,value='先选原表，再添加文件或文件夹。含子目录，排除原表。空值不覆盖，冲突保留原值。')
    policy=rulesui26.Policy(w)
    output_chosen=[False]
    state={'busy':False,'folder':None,'plan':None};q=queue.Queue()
    types=[('Excel 和 WPS','*.xlsx *.xlsm *.xls *.et *.XLSX *.XLSM *.XLS *.ET'),('WPS 表格','*.et *.ET'),('全部','*')]
    def invalidate():
        state.update(plan=None,folder=None,has_et=False);save.state(['disabled']);report.state(['disabled']);result.state(['disabled'])
        preview.delete(*preview.get_children());refresh_files()
        status.set('第 1 步，选择要接收反馈的原表。' if not base.get() else '第 2 步，添加他人交回的文件或文件夹。' if not files.get(0,'end') else '先分析匹配并核对报告，确认后再生成合并表。')
        if base.get().lower().endswith('.et'):status.set(status.get()+'  '+HINT)
    zones={}
    scope=tk.StringVar(w,value='工作表与保护区')
    def summary():
        active=sum(bool(z.get('rows') or z.get('cols') or z.get('rect')) for z in zones.values())
        skip=sum(bool(z.get('skip')) for z in zones.values())
        scope.set('工作表与保护区'+('  保护%d页 / 排除%d页'%(active,skip) if active or skip else ''))
        invalidate()
    def import_current():
        if state["busy"]:return
        if not app or not app.base_path:return msg('请先在手动设置页选择原表。')
        if (base.get() or files.get(0,'end')) and not messagebox.askokcancel('带入手动设置','将替换本页的文件、输出目录、所选页和保护区。原文件不变。',parent=w):return
        cfg=app._cfg_snapshot()
        base.set(app.base_path);out.set(getattr(app,'out_dir',None) or str(Path(app.base_path).parent))
        files.delete(0,'end');add(app.src_paths)
        zones.clear()
        for name in app.base_sheet_names:
            data=cfg['sheets'].get(name,{})
            zones[name]=dict((k,data.get(k,'')) for k in ('rows','cols','rect'))
            zones[name]['skip']=name not in cfg['sheets']
        opts=cfg['options']
        output_chosen[0]=bool(getattr(app,'out_dir',None))
        policy.values.update(untitled=opts['fill_untitled'],append=opts['append_cols'])
        if 'mark_font' in opts:
            policy.values.update(font=opts['mark_font'],fill=opts['mark_fill'],color=opts['mark_color'])
        policy.refresh()
        summary()
        status.set('已带入文件、所选工作表、保护区及列选项。表头和主键自动判断，追加新行请单独勾选。')
    def configure():
        if not base.get():return msg('请先选择原表。')
        try:
            from smart import workbook
            book=workbook(Path(base.get()))
            names=book.sheetnames;book.close()
        except Exception as e:return msg(str(e))
        if not names:return msg('没有可设置的工作表。')
        temp={name:dict(zones.get(name,{})) for name in names}
        top=tk.Toplevel(w);top.title('工作表与保护区');top.transient(w)
        pad=ttk.Frame(top,padding=16);pad.pack(fill='both',expand=True)
        current=tk.StringVar(top,value=names[0]);last=[names[0]]
        ttk.Label(pad,text='按原表坐标设置，切换工作表自动暂存').grid(row=0,column=0,columnspan=3,sticky='w',pady=6)
        cb=ttk.Combobox(pad,textvariable=current,values=names,state='readonly',width=32)
        cb.grid(row=1,column=0,columnspan=2,sticky='ew')
        skip=tk.BooleanVar(top)
        ttk.Checkbutton(pad,text='跳过此页',variable=skip).grid(row=1,column=2,padx=6)
        fields={}
        for j,(key,title,hint) in enumerate([('rows','保护行','3,5-8'),('cols','保护列','A,B'),('rect','保护区域','C3:D10')],2):
            fields[key]=tk.StringVar(top)
            ttk.Label(pad,text=title).grid(row=j,column=0,sticky='w',pady=6)
            ttk.Entry(pad,textvariable=fields[key],width=30).grid(row=j,column=1,sticky='ew')
            ttk.Label(pad,text=hint).grid(row=j,column=2,padx=6)
        def save():
            temp[last[0]]={k:v.get() for k,v in fields.items()}
            temp[last[0]]['skip']=skip.get()
        def switch(event=None):
            if event:save()
            last[0]=current.get();z=temp[last[0]]
            for k,v in fields.items():v.set(z.get(k,''))
            skip.set(z.get('skip',False))
        def accept():
            save()
            for name,z in temp.items():
                try:protection(z)
                except ValueError as exc:return messagebox.showerror('保护设置',name+' '+str(exc),parent=top)
            zones.clear();zones.update(temp);top.destroy();summary()
        def apply_all():
            save()
            for name in names:temp[name].update({k:v.get() for k,v in fields.items()})
        cb.bind('<<ComboboxSelected>>',switch);switch()
        ttk.Button(pad,text='保护范围应用到所有页',command=apply_all).grid(row=5,column=0,columnspan=2,sticky='w',pady=6)
        ttk.Button(pad,text='确定',command=accept).grid(row=5,column=2)
        top.grab_set()
    def choose():
        p=filedialog.askopenfilename(parent=w,title='选择原表 · 用来接收反馈的工作簿',filetypes=types)
        if p:
            base.set(p);zones.clear();summary()
            if not output_chosen[0]:out.set(str(Path(p).parent))
            invalidate()
    def directory():
        p=filedialog.askdirectory(parent=w,title='选择结果另存目录')
        if p:output_chosen[0]=True;out.set(p);invalidate()
    def add(paths):
        for p in paths:
            if p and p not in files.get(0,'end') and (not base.get() or Path(p).resolve()!=Path(base.get()).resolve()):
                files.insert('end',p)
        invalidate()
    def remove():
        for j in reversed(files.curselection()):files.delete(j)
        invalidate()
    def op(p):
        try:
            import os
            if os.name=='nt':os.startfile(str(p))
            else:subprocess.Popen(['xdg-open',str(p)])
        except OSError:msg(str(p))
    def heading(f,n,title):
        ttk.Label(f,text=str(n)+'   '+title,foreground='#075E58',font=(ui.UI_FONT,11,'bold')).pack(side='left',padx=(2,10))
    chosen=tk.StringVar(w,value='未选原表  ·  接收反馈的那一份')
    quantity=tk.StringVar(w,value='尚未添加')
    def refresh_files():
        items=files.get(0,'end')
        quantity.set('已选 %d 项'%len(items) if items else '尚未添加')
        chosen.set(base.get() or '未选原表  ·  接收反馈的那一份')
        if items:empty.place_forget()
        else:empty.place(relx=.5,rely=.5,anchor='center')
    def sources():
        add(filedialog.askopenfilenames(parent=w,title='添加被合并表 · 可多选反馈文件',filetypes=types))
    def source_dir():
        add([filedialog.askdirectory(parent=w,title='添加反馈文件夹 · 自动扫描子目录、排除原表')])
    f=line();heading(f,1,'接收反馈的原表')
    button(f,'选择原表',choose)
    if app:ttk.Button(f,text='带入手动设置',command=import_current).pack(side='right',padx=3)
    if host is None:ttk.Button(f,text='使用说明',command=lambda:msg(HELP)).pack(side='right')
    ttk.Entry(f,textvariable=chosen,state='readonly').pack(side='left',fill='x',expand=True,padx=6)
    f=line();heading(f,2,'被合并表')
    button(f,'添加被合并文件',sources)
    button(f,'添加反馈文件夹',source_dir)
    button(f,'移除所选',remove)
    ttk.Label(f,textvariable=quantity,foreground='#526A7D').pack(side='left',padx=8)
    def scrolling(f,x):
        for orient,side,fill,cmd,key in [('horizontal','bottom','x',x.xview,'xscrollcommand'),('vertical','right','y',x.yview,'yscrollcommand')]:
            sb=ttk.Scrollbar(f,orient=orient,command=cmd);sb.pack(side=side,fill=fill);x.configure(**{key:sb.set})
        x.pack(fill='both',expand=True)
    f=line()
    files=tk.Listbox(f,height=3,selectmode='extended',exportselection=False,relief='flat',highlightthickness=1,highlightbackground='#CDDCE4',foreground='#152F42',bg='white',selectbackground='#D0ECE8',selectforeground='#0A4945')
    scrolling(f,files)
    empty=tk.Label(files,text='点击这里选择他人交回的表格，可多选。选文件夹会扫描子目录并排除原表。',fg='#356B75',bg='white',cursor='hand2',wraplength=ui.px(610))
    empty.bind('<Button-1>',lambda e:sources() if not state['busy'] else None)
    f=line();heading(f,3,'合并规则')
    button(f,'修改规则与标记',lambda:policy.edit(invalidate))
    btn=button(f,'工作表与保护区',configure);btn.configure(textvariable=scope)
    ttk.Label(f,textvariable=policy.label,foreground='#425B70',wraplength=ui.px(350)).pack(side='left',padx=7)
    foot=ttk.Frame(area);foot.pack(side='bottom',fill='x',pady=(3,1))
    f=ttk.Frame(foot);f.pack(fill='x',pady=(2,1))
    ttk.Label(f,text='结果另存到',foreground='#425B70').pack(side='left')
    ttk.Entry(f,textvariable=out,state='readonly').pack(side='left',fill='x',expand=True,padx=7)
    button(f,'更改输出目录',directory)
    note_label=ttk.Label(foot,textvariable=status,wraplength=ui.px(690),foreground='#36566A')
    note_label.pack(anchor='w',pady=4,fill='x')
    note_label.bind('<Configure>',lambda e:note_label.configure(wraplength=max(110,e.width-6)))
    f=ttk.Frame(foot);f.pack(fill='x')
    heading(f,4,'分析与生成')
    button(f,'分析匹配',lambda:start(False))
    report=button(f,'查看报告',lambda:op(state['folder']/'匹配核查报告.xlsx'))
    save=button(f,'生成合并表',lambda:start(True))
    result=button(f,'打开结果目录',lambda:op(state['folder']/'汇总主表'))
    body=ttk.Frame(area);body.pack(fill='both',expand=True)
    cols=['来源文件','来源工作表','原表工作表','匹配行数','判断','定位依据']
    preview=ttk.Treeview(body,columns=cols,show='headings',height=6)
    for c,width in zip(cols,[190,135,135,90,265,300]):
        preview.heading(c,text=c);preview.column(c,width=ui.px(width),stretch=False)
    scrolling(body,preview)
    def poll():
        while not q.empty():
            kind,value=q.get()
            if kind=='progress':status.set(value);continue
            state['busy']=False
            for b in controls:b.state(['!disabled'])
            for b in (save,result,report):b.state(['disabled'])
            if kind=='error':
                status.set('请核对后重新分析。');messagebox.showerror('未完成',value,parent=w);return
            report.state(['!disabled'])
            if kind=='done':
                result.state(['!disabled']);status.set('已生成 '+str(state['folder']/'汇总主表'));return
            folder,stats,plan,rows=value
            state.update(folder=folder,plan=plan,has_et=bool(stats.get('ET公式格')))
            for r in rows[:1000]:
                preview.insert('','end',values=(Path(r[0]).name,r[1] or '',r[2] or '',r[6] or '0',r[3],r[7] or ''))
            status.set('   '.join('%s %s'%x for x in stats.items())+('  仅预览前1000页，详见报告' if len(rows)>1000 else ''))
            if state['has_et']:status.set(status.get()+'  请查看报告的“ET公式取值”页。')
            if stats['拟写入格']:save.state(['!disabled'])
            else:msg('没有可写入的改动。请查看报告中的工作表匹配和未处理记录。'+('请核对 ET公式取值 页，必要时在 WPS 重算并保存。' if state['has_et'] else ''))
        if state['busy']:w.after(120,poll)
    def start(write):
        if state['busy']:return
        args=base.get(),files.get(0,'end'),out.get()
        opts=dict(zones=dict(zones),**policy.args())
        if not all(args[:3]):return msg('请选择原表、来源和输出目录。')
        if write:
            et_notice=('\n\n'+GUIDE) if state['has_et'] else ''
            if not state['plan'] or not messagebox.askokcancel('生成合并表','请确认匹配结果。将另存新文件，原件不变。\n'+policy.label.get()+et_notice,parent=w):return
        else:invalidate()
        for b in controls:b.state(['disabled'])
        status.set('正在处理…');state['busy']=True
        def work():
            try:
                note=lambda s:q.put(('progress',s))
                if write:
                    generate(state['plan'],state['folder'],note);q.put(('done',None))
                else:
                    folder,stats,plan,rows=analyze(*args,note=note,**opts)
                    q.put(('data',(folder,stats,plan,rows)))
            except Exception as e:q.put(('error',str(e) or type(e).__name__))
        threading.Thread(target=work,daemon=True).start();poll()
    invalidate()
    if host is None:w.protocol('WM_DELETE_WINDOW',lambda:msg('请等待处理结束。') if state['busy'] else w.destroy())
    else:
        host.busy=lambda:state['busy']
        host.selection=lambda:(base.get(),files.get(0,'end'))
    return w
