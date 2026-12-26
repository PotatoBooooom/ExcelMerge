"""Local, staged settings. Commit to the current job only on Apply."""
import desktop_style as ui
import tkinter as tk
from tkinter import ttk
from xlsxrw import MARK_COLORS, MARK_COLOR_RGB
import rules26

HELP="""合并规则

• 覆盖已有值。原表写了“待核实”，反馈改成“已核实”，勾选后采用新值，取消后只填空格。自动合并中的空白反馈不会清空原值，XLSX、XLSM 的原有公式和多份不同反馈的冲突格保留原值。
• 覆盖标记。仅标记被修改的非空原格。可单选红字、底色、两者同时使用，或都不选以保留原样。浅蓝色的重复定位或新行提示优先于覆盖底色。
• 追加新列。反馈人在编号和姓名之间插入“联系电话”，姓名仍回原姓名列。勾选后把联系电话放到表格最右边，同名新列合为一列。取消后只合并原有字段。无数据或存在冲突时以写入明细为准。
• 无标题列。勾选时通过相邻表头和列位置检查空表头下的内容。有歧义的列不写入，详见报告。自动合并中的“列对照”可追溯来源列和目标列。
• 单表追加新行。默认关闭。仅原表没有的新编号、能唯一确认且结构安全时，才把整条记录接到表尾，标浅蓝。金额或名称相同不足以追加。
• ET 格式。原件不改。ET 公式用上次保存的结果合并，不重算。空结果、缺少缓存和计算错误按空白处理。单表自动匹配和批量回填的报告中可查看“ET公式取值”。粘回原表时只选反馈列，选择性粘贴为数值。特殊格式仍可能需要在 WPS 另存为 XLSX。"""

class Policy:
    def __init__(self,parent,mode='single'):
        self.parent=parent
        self.mode=mode
        self.values=dict(overwrite=True,append=True,untitled=True,new_rows=False,**rules26.options())
        self.label=tk.StringVar(parent)
        self.refresh()
    def args(self):
        data=dict(self.values)
        mark={k:data.pop(k) for k in ('font','fill','color')}
        if self.mode!='single':data.pop('new_rows')
        if self.mode=='template':data.pop('untitled')
        data['mark']=mark
        return data
    def refresh(self):
        d=self.values
        msg=[rules26.describe(d) if d['overwrite'] else '只填空格','新列放右侧' if d['append'] else '忽略新列']
        if self.mode!='template':msg.append('核对无标题列' if d['untitled'] else '跳过无标题列')
        if self.mode=='single':msg.append('追加新行' if d['new_rows'] else '不追加行')
        self.label.set('  ·  '.join(msg))
    def edit(self,after):
        win=tk.Toplevel(self.parent);win.transient(self.parent)
        win.title('合并规则与覆盖标记')
        ui.window(win,730,625,480,360)
        work={k:(tk.StringVar if k=='color' else tk.BooleanVar)(win,value=v) for k,v in self.values.items()}
        def apply():
            nxt={k:v.get() for k,v in work.items()}
            win.destroy()
            if nxt!=self.values:
                self.values=nxt;self.refresh();after()
        bottom=ttk.Frame(win,padding=(16,9))
        bottom.pack(side='bottom',fill='x')
        ttk.Button(bottom,text='应用规则',style='Accent.TButton',command=apply).pack(side='right')
        ttk.Button(bottom,text='取消',command=win.destroy).pack(side='right',padx=7)
        ttk.Label(bottom,text='只对当前任务生效',foreground='#506579').pack(side='left')
        sb=ttk.Scrollbar(win,orient='vertical');sb.pack(side='right',fill='y')
        canvas=tk.Canvas(win,highlightthickness=0,bg='#f3f6f9',yscrollcommand=sb.set)
        canvas.pack(fill='both',expand=True);sb.config(command=canvas.yview)
        content=ttk.Frame(canvas,padding=(18,10))
        cid=canvas.create_window(0,0,window=content,anchor='nw')
        labels=[]
        def resize(e):
            canvas.itemconfigure(cid,width=e.width)
            for lab in labels:lab.config(wraplength=max(120,e.width-82))
        canvas.bind('<Configure>',resize)
        content.bind('<Configure>',lambda e:canvas.configure(scrollregion=canvas.bbox('all')))
        if win.tk.call('tk','windowingsystem')=='x11':
            for event,inc in [('<Button-4>',-1),('<Button-5>',1)]:
                win.bind(event,lambda e,i=inc:canvas.yview_scroll(i,'units'))
        else:
            win.bind('<MouseWheel>',lambda e:canvas.yview_scroll(-1 if e.delta>0 else 1,'units'))
        def hint(txt):
            lab=ttk.Label(content,text=txt,wraplength=ui.px(610),foreground='#425b70',justify='left')
            lab.pack(fill='x',padx=(23,4),pady=(0,6));labels.append(lab)
        def option(key,title,helptext):
            ttk.Checkbutton(content,variable=work[key],text=title).pack(anchor='w',pady=(5,2))
            hint(helptext)
        template=self.mode=='template'
        if template:hint('覆盖仅在主键回填时生效。纵向汇总会逐行收集明细。')
        option('overwrite','允许覆盖原表已有值','例如把“待核实”改为“已核实”。关闭后只填空格。空白反馈和冲突值都不会清空原格。')
        bar=ttk.Frame(content);bar.pack(fill='x',padx=20,pady=(0,3))
        checks=[]
        for k,t in [('font','字体变红'),('fill','改变底色')]:
            b=ttk.Checkbutton(bar,variable=work[k],text=t);b.pack(side='left',padx=4);checks.append(b)
        color=ttk.Combobox(bar,values=[x for x,r in MARK_COLORS],textvariable=work['color'],width=6,state='readonly')
        color.pack(side='left',padx=6)
        demo=tk.Label(bar,text='已核实',padx=10,pady=4,relief='solid',bd=1);demo.pack(side='left',padx=6)
        def preview(*a):
            on=work['overwrite'].get()
            for b in checks:b.config(state='normal' if on else 'disabled')
            fill=on and work['fill'].get()
            color.config(state='readonly' if fill else 'disabled')
            demo.config(text='已核实' if on else '待核实',foreground='#ff0000' if on and work['font'].get() else '#183040',
                        background='#'+MARK_COLOR_RGB[work['color'].get()][-6:] if fill else '#ffffff')
        for key in ['overwrite','font','fill','color']:work[key].trace_add('write',preview)
        preview()
        hint('红字和底色可同时选。都不选时不额外标记。填入原空格的内容不加覆盖标记。')
        ttk.Separator(content).pack(fill='x',pady=4)
        option('append','追加反馈中新出现的列','中间插入的“联系电话”会放到结果最右侧，原字段仍按表头对齐。关闭后跳过新列，原字段继续合并。')
        if not template:
            option('untitled','合并没有列名的内容','例如填在表头外的备注。核对列位置和相邻表头后才写入。无法确定的列单独列入报告。')
        if self.mode=='single':
            option('new_rows','把新编号追加到表尾','默认关闭。只有确认是全新、唯一的业务编号且表格结构安全时才追加，新增行标浅蓝。')
        if not template:hint('ET 公式按保存值处理。XLSX 原有公式和冲突格保留原值。重复定位或新行的浅蓝底优先。分析后可在报告的“列对照”查看移位和新增字段。')
        win.bind('<Escape>',lambda e:win.destroy())
        win.grab_set()
