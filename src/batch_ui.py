import desktop_style as ui
import os,threading,queue
import tkinter as tk
from tkinter import ttk,messagebox
import pick26 as filedialog
from pathlib import Path
from collection22 import scan,export,display,status,HEAD,READY,Counter
HELP="""模板汇总

1. 选“下发原件”目录，里面可以有任意层级的子目录和表格。选“反馈总目录”，它的第一层子目录名作为部门名。例如 反馈/甲组/本月项目/进度/计划.xlsx。无需移动里面的表格。压缩包请先解压。
2. 在“补充部门”中输入整个文件夹都没交的部门名，用逗号隔开。选择输出目录，放在两个源目录之外。点扫描。支持 XLSX、XLSM、兼容的 ET 和 XLS 的可见工作表，其他格式会提示。默认取前15行中首个有两列内容的行为表头。请核对表头，必要时按同一行号分批运行。缺失原字段、重名或空字段需核对。
3. 按原路径优先、路径末尾、同名和常见反馈后缀查找，原有字段按名称对齐，反馈新增字段默认追加到最右侧。若表名不同，只有单工作表且字段一致才自动对应。未匹配、空表、原样返回、重复版本、未收到分开显示。表里有预填序号等但和下发内容完全一致，列为原样返回。未收到仅表示没有对应表，不自动判漏报。
4. 搜索部门、目录、文件名、表名或表头，可用空格搜索多个词。双击打开文件。选中行（支持 Ctrl 或 Shift 多选）可标记无需反馈或恢复。重复版本请选择其中一份，其他份自动排除。可先只导出核对清单。标记仅本次有效，重新扫描会清空。
5. 混合模式根据原件每张表的内容选择方式：仅含表头时纵向汇总，有数据时按指定主键回填。若各表主键不同，请分批选中汇总。\n\n纵向汇总适合空模板收集各部门明细，汇总可合并表的所有非空行，另加来源部门、文件和行号，不自动去重。若下发表预先填了完整名单，应选择主键回填，指定唯一字段名或列字母，可逗号分隔。按主键回填保留下发行顺序，忽略空值和未改值，冲突格保留原值。空、重复、新增主键会使该工作簿暂停输出，详情见输出记录。
6. 搜索只过滤显示。执行范围可选全部或仅选中可合并行。输出为新建的值表，仅含有可合并反馈的工作表，不保留图形、宏、公式及样式。公式取已存结果。需要原格式请使用主界面的单表合并。输出后先看反馈核对清单的输出记录、冲突待核对和反馈清单。扫描后如有新文件，请重新扫描。"""
import rulesui26
HELP+='\n\n在“汇总规则”中可以调整追加新列、覆盖原值和标记。主键回填默认用红字标记覆盖，空格正常填入。纵向汇总逐行收集，覆盖选项只在主键回填时生效。ET 结果另存 XLSX。'
def show(parent):
    w=tk.Toplevel(parent);w.title('模板汇总  ·  2.7.2')
    ui.window(w,1180,740)
    f=ttk.Frame(w,padding=12);f.pack(fill='both',expand=True)
    def line():
        a=ttk.Frame(f);a.pack(fill='x',pady=3);return a
    def btn(a,label,fn):
        b=ttk.Button(a,text=label,command=fn);b.pack(side='left',padx=3);return b
    def field(a,caption,val='',width=12):
        ttk.Label(a,text=caption).pack(side='left',padx=4)
        v=tk.StringVar(w,val)
        ttk.Entry(a,textvariable=v,width=width).pack(side='left',padx=4)
        return v
    def helpme(*args):
        top=tk.Toplevel(w);top.title('批量汇总使用说明')
        from tkinter.scrolledtext import ScrolledText
        t=ScrolledText(top,width=74,height=24,padx=16,pady=12,wrap='word',spacing2=5,spacing3=10)
        t.pack(fill='both',expand=True);t.insert('1.0',HELP);t.config(state='disabled')
    a=line();ttk.Label(a,text='模板汇总',font=(ui.UI_FONT,15,'bold')).pack(side='left')
    ttk.Label(a,text='   汇总各部门新填的明细，核对未交、空表和重复版本。').pack(side='left')
    ttk.Button(a,text='使用说明 F1',command=helpme).pack(side='right');w.bind('<F1>',helpme)
    def location(caption):
        a=line();v=tk.StringVar(w)
        def choose():
            path=filedialog.askdirectory(parent=w)
            if path:v.set(path)
        btn(a,caption,choose)
        ttk.Entry(a,textvariable=v).pack(side='left',fill='x',expand=True,padx=5);return v
    base=location('1  下发原件');back=location('2  反馈总目录');out=location('3  输出目录')
    a=line();expected=field(a,'补充部门（逗号分隔）','',24);hdr=field(a,'表头行（0 自动）','0',5)
    scanbtn=btn(a,'扫描并核对',lambda:launch('scan'))
    btn(a,'仅导出清单',lambda:launch('report'))
    a=line();query=field(a,'搜索','',24)
    states=ttk.Combobox(a,state='readonly',values=['全部状态'],width=13);states.current(0);states.pack(side='left',padx=4)
    btn(a,'标记无需反馈',lambda:mark(True));btn(a,'恢复',lambda:mark(False));btn(a,'选用此版本',lambda:mark('version'))
    a=line()
    mode=ttk.Combobox(a,state='readonly',values=['纵向汇总','主键回填','混合模式'],width=10);mode.current(0);mode.pack(side='left')
    key=field(a,'回填主键','A',13)
    scope=ttk.Combobox(a,state='readonly',values=['全部可合并项','仅选中可合并项'],width=17);scope.current(0);scope.pack(side='left',padx=4)
    btn(a,'开始汇总',lambda:launch('merge'))
    policy=rulesui26.Policy(w,'template')
    def openpath(p):
        if not p:return
        if os.name=='nt':os.startfile(str(p))
        else:
            import subprocess
            subprocess.Popen(['xdg-open',str(p)])
    btn(a,'打开结果',lambda:openpath(ctx.get('last') or out.get()))
    a=line()
    btn(a,'汇总规则',lambda:policy.edit(lambda:None) if not ctx['busy'] else None)
    ttk.Label(a,textvariable=policy.label,foreground='#075E58').pack(side='left',padx=4)
    ttk.Label(a,text='覆盖标记仅用于主键回填').pack(side='left',padx=10)
    msg=tk.StringVar(w,'先扫描，再标记例外。双击记录可打开来源文件。')
    ttk.Label(f,textvariable=msg,foreground='#155968',wraplength=ui.px(880)).pack(side='bottom',anchor='w',pady=5)
    body=ttk.Frame(f);body.pack(fill='both',expand=True)
    tree=ttk.Treeview(body,columns=HEAD,show='headings',selectmode='extended')
    x=ttk.Scrollbar(body,orient='horizontal',command=tree.xview);y=ttk.Scrollbar(body,command=tree.yview)
    tree.config(xscrollcommand=x.set,yscrollcommand=y.set)
    x.pack(side='bottom',fill='x');y.pack(side='right',fill='y');tree.pack(fill='both',expand=True)
    for col,width in zip(HEAD,[100,105,215,120,70,325,120,68,240,500]):
        tree.heading(col,text=col);tree.column(col,width=ui.px(width),stretch=False)
    tree.tag_configure('ok',foreground='#086345');tree.tag_configure('warn',foreground='#9E4C10');tree.tag_configure('off',foreground='#727780')
    ctx={'busy':False};q=queue.Queue()
    def refresh(*args):
        tree.delete(*tree.get_children())
        if not ctx.get('plan'):return
        ev=ctx['plan']['events']
        keys=query.get().casefold().split()
        for j,e in enumerate(ev):
            row=display(e);s=row[0]
            if states.get()!='全部状态' and states.get()!=s:continue
            if keys and not all(k in ' '.join(map(str,row)).casefold() for k in keys):continue
            tree.insert('','end',iid=str(j),values=row,tags=('ok' if s==READY else 'off' if e['skip'] else 'warn',))
        cnt=Counter(status(e) for e in ev)
        msg.set('显示 %s / %s 项    '%(len(tree.get_children()),len(ev))+'   '.join('%s %d'%v for v in cnt.items()))
    def filters():
        states.config(values=['全部状态']+sorted(set(status(e) for e in ctx['plan']['events'])))
        states.current(0);refresh()
    def selected():return [ctx['plan']['events'][int(i)] for i in tree.selection()]
    def mark(action):
        if ctx['busy'] or not ctx.get('plan'):return
        items=selected()
        if not items:return messagebox.showinfo('提示','请先在清单中选择记录。',parent=w)
        if action=='version':
            e=items[0]
            if len(items)!=1 or e['status'] not in ('重复版本','已排除版本'):
                return messagebox.showinfo('提示','请单选一条重复版本。',parent=w)
            for v in ctx['plan']['events']:
                if (v['dept'],v['rel'],v['tab'])==(e['dept'],e['rel'],e['tab']) and v['status'] in (READY,'重复版本','已排除版本'):
                    v['status']=READY if e is v else '已排除版本';v['skip']=False;v['detail']='手工选版'
        else:
            for e in items:e['skip']=action
        filters()
    def openevent(evt):
        rid=tree.identify_row(evt.y)
        if rid:openpath(ctx['plan']['events'][int(rid)]['path'])
    tree.bind('<Double-1>',openevent)
    states.bind('<<ComboboxSelected>>',refresh)
    def delayed(*args):
        if ctx.get('delay'):w.after_cancel(ctx['delay'])
        ctx['delay']=w.after(230,refresh)
    query.trace_add('write',delayed)
    def poll():
        while not q.empty():
            tag,v=q.get()
            if tag=='msg':msg.set(v);continue
            ctx['busy']=False;scanbtn.configure(state='normal')
            if tag=='err':msg.set('任务未完成');messagebox.showerror('请核对',v,parent=w)
            elif tag=='scan':ctx['plan']=v;filters()
            else:
                folder,n,fail,clash=v;ctx['last']=folder
                msg.set('已生成 %s 份汇总，失败 %s 份，冲突 %s 格。'%(n,fail,clash))
                messagebox.showinfo('已生成核对清单',msg.get()+'\n请查看清单的“输出记录”和“冲突待核对”。\n'+folder,parent=w)
        if ctx['busy']:w.after(120,poll)
    def launch(kind):
        if ctx['busy']:return
        sig=tuple(v.get().strip() for v in (base,back,hdr,expected))
        path=out.get().strip()
        spec=key.get().strip() if mode.current() in (1,2) else ''
        mixed=mode.current()==2;rules=policy.args()
        if kind=='scan':
            ctx.update(sig=sig,plan=None);refresh()
        else:
            if not ctx.get('plan') or ctx.get('sig')!=sig:return messagebox.showinfo('请扫描','请先扫描当前目录和设置。',parent=w)
            plan=dict(ctx['plan'])
            if kind=='merge':
                if mode.current() in (1,2) and not spec:return messagebox.showerror('主键','请填写主键。',parent=w)
                if scope.current()==1:
                    ids=set(tree.selection())
                    plan['events']=[dict(e,status='本次未选') if status(e)==READY and str(j) not in ids else e for j,e in enumerate(plan['events'])]
                num=sum(status(e)==READY for e in plan['events'])
                if not num:return messagebox.showinfo('提示','本次没有选中可合并项。',parent=w)
                desc='所有反馈行直接相接，预填名单请改选主键回填。' if not spec else '以 '+spec+' 为主键，冲突格保留下发值。'
                if mixed:desc='下发仅含表头的表纵向汇总，有数据的表按 '+spec+' 回填。请核对表头及主键。'
                if not messagebox.askokcancel('确认范围','%s，%s，共 %d 项。\n%s\n输出为新建值表，搜索不改变执行范围。'%(mode.get(),scope.get(),num,desc),parent=w):return
        ctx['busy']=True;scanbtn.configure(state='disabled');msg.set('正在处理…')
        def worker():
            def note(s):q.put(('msg',s))
            try:
                res=scan(sig[0],sig[1],int(sig[2] or 0),note,sig[3]) if kind=='scan' else export(plan,path,spec,note,kind=='report',mixed,**rules)
                q.put((kind,res))
            except Exception as exc:q.put(('err',str(exc)))
        threading.Thread(target=worker,daemon=True).start();poll()
    w.task_busy=lambda:ctx['busy']
    w.protocol('WM_DELETE_WINDOW',lambda:messagebox.showinfo('正在处理','请等待当前任务结束。',parent=w) if ctx['busy'] else w.destroy())
    return w
