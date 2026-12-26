"""Desktop task launcher. The pure layout is shared by Tk, preview and layout checks."""
import desktop_style as ui
import tkinter as tk
from tkinter import font
import math
import smooth_icons

BG='#F3F6F9'
INK='#152F42'
MUTED='#526A7D'
LINE='#DFE7ED'
TEAL='#076C63'
BLUE='#245EAC'
PLUM='#6652A0'
TOP=(('folder','默认目录'),('log','运行日志'),('help','使用说明'))
PRIMARY=(
 ('join','单表合并','把多人反馈合到同一个工作簿','支持多张工作表，可自动匹配或手动设置',TEAL,'#C1F4E4'),
 ('smart','批量回填','把多份反馈分别填回对应的原表','按目录和文件名配对，核对差异后生成',BLUE,'#EAF2FF'))
GROUPS=(
 ('分发与回收',TEAL,(
    ('split','按列拆分','按部门或负责人分别生成文件'),
    ('gather','按原表归集','按原表整理反馈文件，保留原件'),
    ('batch','模板汇总','核对提交情况，汇总各部门明细'))),
 ('拼接与核对',BLUE,(
    ('append','纵向追加','把多份明细逐行接到表尾'),
    ('compare','双表比对','按主键找出差异和缺失记录'),
    ('dedup','去重与重复提取','保留首条，另列重复明细'))),
 ('清洗与转换',PLUM,(
    ('clean','数据清洗','清理空格，修复日期和文本数字'),
    ('xlsx','批量转 XLSX','把首张工作表另存为值表'),
    ('csv','批量转 CSV','把首张工作表导出为 UTF-8 文本'))))
STUDIO={'compare':0,'clean':1,'dedup':2,'xlsx':3,'csv':4}
# Paths in a 24-point box. Each polyline is an independent pen stroke.
ICONS={
 'brand':[(3,4,21,4,21,20,3,20,3,4),(3,9,21,9),(3,14.5,21,14.5),(9,9,9,20)],
 'folder':[(2,6,2,4,9,4,12,7,21,7,21,19,2,19,2,6),(2,10,21,10)],
 'log':[(5,3,19,3,19,21,5,21,5,3),(9,8,15,8),(9,12,15,12),(9,16,13,16)],
 'help':[(9,9,9,7,12,6,15,7,15,10,12,12,12,13),(12,16,12,16.5)],
 'join':[(2,5,8,5,14,12,21,12),(2,19,8,19,14,12),(17,8,21,12,17,16)],
 'smart':[(2,9,2,4,9,4,12,7,22,7,22,20,2,20,2,9),(8,14,11,17,16,11)],
 'split':[(12,21,12,13,5,6,5,3),(12,13,19,6,19,3),(2,6,5,3,8,6),(16,6,19,3,22,6)],
 'gather':[(2,9,2,5,9,5,11,8,20,8,20,10),(2,9,2,19,19,19,22,11,6,11,2,19)],
 'batch':[(4,3,20,3,20,16,4,16,4,3),(4,8,20,8),(10,8,10,16),(4,20,20,20)],
 'append':[(4,3,20,3,20,8,4,8,4,3),(4,11,20,11),(12,14,12,22),(8,18,16,18)],
 'compare':[(3,8,20,8,16,4),(21,16,4,16,8,20)],
 'dedup':[(5,15,3,15,3,3,15,3,15,5),(8,8,21,8,21,21,8,21,8,8),(11,14,14,17,18,12)],
 'clean':[(9,3,11,9,17,11,11,13,9,19,7,13,1,11,7,9,9,3),(18,2,18,7),(15.5,4.5,20.5,4.5),(18,16,18,22),(15,19,21,19)],
 'xlsx':[(4,2,15,2,20,7,20,22,4,22,4,2),(14,2,14,8,20,8),(9,11,15,18),(15,11,9,18)],
 'csv':[(4,2,15,2,20,7,20,22,4,22,4,2),(14,2,14,8,20,8),(8,12,16,12),(8,16,14,16)],
 'arrow':[(5,12,19,12),(13,6,19,12,13,18)],'next':[(9,6,15,12,9,18)]}

def layout(width,height,measure,version,hover='',focus=''):
    """Return logical drawing commands, hit targets and scrolling extent."""
    ops=[];targets=[]
    def box(x,y,w,h,r,fill,outline='',stroke=1):
        ops.append(('box',x,y,w,h,r,fill,outline,stroke))
    def label(x,y,txt,px,color,bold=False):
        ops.append(('label',x,y,txt,px,color,bold))
    def line(coords,ink,pen=1):
        ops.append(('line',coords,ink,pen))
    def icon(name,x,y,sz,color,pen=1.7):
        ops.append(('icon',name,x,y,sz,color,pen))
    def mark(name,x,y,w,h):
        targets.append((name,x,y,w,h))
        if focus==name:box(x+2,y+2,w-4,h-4,9,'','#4196DD' if name!='join' else '#99F2E2',2)
    def lines(value,px,space,bold=False):
        if measure(value,px,bold)<=space:return [value]
        out=[];part=''
        for char in value:
            if part and measure(part+char,px,bold)>space:out.append(part);part=''
            part+=char
        return out+[part]
    narrow=width<540
    two=540<=width<775
    compact=height<670 or width<970
    pad=14 if narrow else (22 if compact else 32)
    total=min(1200,width-2*pad)
    left=(width-total)/2
    right=left+total
    gap=14 if compact else 18
    head=62 if compact else 72
    utilities=[(key,txt,measure(txt,14,False)+46) for key,txt in TOP]
    brand=measure('Excel 合并工具',21,True)+55
    needed=sum(it[2] for it in utilities)
    second=total<brand+needed+10
    bottom=head+(43 if second else 0)
    box(0,0,width,bottom,0,'#FFFFFF')
    line((0,bottom,width,bottom),LINE)
    box(left,head/2-17,34,34,9,TEAL)
    icon('brand',left+5,head/2-12,24,'#FFFFFF',1.8)
    label(left+46,head/2,'Excel 合并工具',21,INK,True)
    if total>brand+78+(0 if second else needed):
        label(left+brand+2,head/2+1,'v'+version,13,MUTED)
    x=left if second else right-needed
    cy=head+15 if second else head/2
    for key,txt,w in utilities:
        if second:w=min(w,total/3)
        if key==hover:box(x,cy-18,w-2,36,7,'#E8F6F1')
        if w>measure(txt,14,False)+31:
            icon(key,x+8,cy-9,18,TEAL if key==hover else MUTED,1.5)
            offset=32
        else:offset=5
        label(x+offset,cy,txt,14,TEAL if key==hover else INK)
        mark(key,x,cy-18,w-2,36)
        x+=w
    y=bottom+(26 if compact else 33)
    label(left,y,'合并与回填',18,INK,True)
    y+=23 if compact else 27
    hw=total if narrow else (total-gap)/2
    margin=16 if hw<315 else 22
    title=20 if hw<330 else 22
    font=13 if hw<335 else 14
    pill=hw>365
    bodies=[lines(a,font,hw-2*margin)+lines(b,font,hw-2*margin) for key,name,a,b,fg,bg in PRIMARY]
    hh=(76 if compact else 89)+max(map(len,bodies))*22
    for i,(key,name,a,b,fg,tint) in enumerate(PRIMARY):
        x=left if narrow else left+i*(hw+gap)
        yy=y+i*(hh+gap) if narrow else y
        on=hover==key
        bg=('#075E55' if on else '#086A60') if not i else ('#DFECFF' if on else tint)
        ink='#FFFFFF' if not i else '#183F76'
        detail='#C8F2E9' if not i else '#3A5880'
        box(x,yy,hw,hh,13,bg,('#075D51' if not i else BLUE if on else '#CFDFF6'))
        center=yy+(33 if compact else 39)
        box(x+margin,center-18,36,36,10,'#2C8478' if not i else '#D0E2FF')
        icon(key,x+margin+6,center-12,24,ink,1.9)
        tx=x+margin+47
        label(tx,center,name,title,ink,True)
        if pill:
            tag=('一份原表','多份原表')[i]
            bx=tx+measure(name,title,True)+13
            box(bx,center-12,74,24,6,'#267F73' if not i else '#D1E3FC')
            label(bx+9,center,tag,13,ink)
        if hw>230:icon('arrow',x+hw-margin-23+(3 if on else 0),center-11,23,ink,1.9)
        for j,row in enumerate(bodies[i]):
            label(x+margin,center+36+j*22,row,font,ink if not j else detail)
        mark(key,x,yy,hw,hh)
    y+=(2*hh+gap if narrow else hh)+(26 if compact else 34)
    label(left,y,'表格工具',18,INK,True)
    y+=23 if compact else 27
    cw=total if narrow else (total-gap)/2 if two else (total-2*gap)/3
    titleH=43 if compact else 49
    tx=14 if cw>=320 else 13
    inset=16 if cw>=270 else 12
    subw=cw-2*inset-32
    rowH=[]
    for j in range(3):
        count=max(len(lines(group[2][j][2],tx,subw)) for group in GROUPS)
        rowH.append((40 if compact else 50)+count*19)
    panelH=titleH+sum(rowH)+6
    for i,(section,fg,children) in enumerate(GROUPS):
        if two and i==2:
            x=left;yy=y+panelH+gap;cw=total;subw=total-2*inset-32
        else:
            x=left+(0 if narrow else i*(cw+gap))
            yy=y+(i*(panelH+12) if narrow else 0)
        box(x,yy,cw,panelH,13,'#FFFFFF',LINE)
        box(x+inset+2,yy+titleH/2-8,4,16,2,fg)
        label(x+inset+16,yy+titleH/2,section,16,INK,True)
        yy+=titleH
        for j,(key,title,hint) in enumerate(children):
            rh=rowH[j]
            line((x+inset,yy,x+cw-inset,yy),LINE)
            on=key==hover
            if on:box(x+6,yy+2,cw-12,rh-4,8,'#F0F7F9')
            text=lines(hint,tx,subw)
            mid=yy+rh/2+1
            icon(key,x+inset,mid-10,21,fg,1.65)
            label(x+inset+32,mid-len(text)*9.5-2,title,15,fg if on else INK,True)
            if measure(title,15,True)+24<subw:icon('next',x+cw-inset-15,mid-len(text)*9.5-10,16,fg if on else '#899BAA',1.55)
            for k,t in enumerate(text):label(x+inset+32,mid+12+(k-(len(text)-1)/2)*19,t,tx,MUTED)
            mark(key,x+4,yy+1,cw-8,rh-2)
            yy+=rh
    end=y+(panelH*3+24 if narrow else panelH*2+gap if two else panelH)
    tip='按 F1 打开使用说明，选择「打开试用样表」练习合并。'
    if height-end>=60 and total>=measure(tip,13,False)+32:
        icon('help',left+1,end+20,18,MUTED,1.45)
        label(left+26,end+29,tip,13,MUTED)
        end+=38
    return ops,targets,math.ceil(end+18)

def commands(app):
    """Open one tool per task. A worksheet tool owns its file context."""
    opened={}
    def window(key,module,*args):
        prev=opened.get(key)
        if prev is not None and prev.winfo_exists():
            prev.deiconify();prev.lift();prev.focus_set()
            if module=='studio':prev.select_task(*args)
            return prev
        win=__import__(module).show(app.root,*args)
        opened[key]=win
        return win
    actions={'log':app.open_log,'help':app.show_help,'folder':app.show_dir_setting,
             'join':lambda:app.switch_page(app.last_merge),
             'smart':lambda:window('smart','smart_ui'),
             'gather':lambda:window('gather','gather_ui'),
             'batch':lambda:window('batch','batch_ui')}
    for key in ('split','append'):
        actions[key]=lambda k=key:app.independent_tool(k)
    for key,index in STUDIO.items():
        actions[key]=lambda i=index:window('studio','studio',i)
    return actions

class Home(tk.Frame):
    def __init__(self,parent,app,version):
        super().__init__(parent,bg=BG)
        self.version=version
        self.commands=commands(app)
        self.view=v=tk.Canvas(self,background=BG,bd=0,highlightthickness=0,takefocus=1,yscrollincrement=14)
        from tkinter import ttk
        self.scroll=ttk.Scrollbar(self,orient='vertical',command=v.yview)
        v.config(yscrollcommand=self.scroll.set)
        v.pack(side='left',fill='both',expand=True)
        self.fonts={};self.measured={}
        self.factor=parent.winfo_toplevel()._desktop_scale
        self.art={}
        self.smooth=True
        self.hover=self.focused=self.pressed=''
        self.targets=[]
        self.scroll_on=False
        v.bind('<Configure>',self.repaint)
        v.bind('<Motion>',lambda e:self.over(self.hit(e)))
        v.bind('<Leave>',lambda e:self.over(''))
        v.bind('<ButtonPress-1>',self.press)
        v.bind('<ButtonRelease-1>',self.release)
        x11=v.tk.call('tk','windowingsystem')=='x11'
        if x11:
            v.bind('<Button-4>',lambda e:self.wheel(-3))
            v.bind('<Button-5>',lambda e:self.wheel(3))
        v.bind('<MouseWheel>',lambda e:self.wheel(-3 if e.delta>0 else 3))
        for key in ['Return','space']+(['KP_Enter'] if x11 else []):
            v.bind('<'+key+'>',lambda e:self.activate(self.focused))
        for key,way in [('Tab',1),('Shift-Tab',-1),('Right',1),('Left',-1),('Up',-1),('Down',1)]+([('ISO_Left_Tab',-1)] if x11 else []):
            v.bind('<'+key+'>',lambda e,d=way:self.move(d))
        v.bind('<FocusOut>',lambda e:self.focus_key(''))
    def face(self,p,b):
        if (p,b) not in self.fonts:
            self.fonts[p,b]=font.Font(root=self,family=ui.UI_FONT,size=-round((p+1 if p<=15 else p)*self.factor),weight='bold' if b else 'normal')
        return self.fonts[p,b]
    def measure(self,t,p,b):
        key=(t,p,b)
        if key not in self.measured:self.measured[key]=self.face(p,b).measure(t)/self.factor
        return self.measured[key]
    def icon(self,name,x,y,sz,color,pen):
        s=self.factor
        v=self.view
        key=(name,sz,color,pen)
        if self.smooth:
            try:
                if key not in self.art:
                    self.art[key]=smooth_icons.stroke(v,ICONS[name],round(sz*s),color,pen*s,name=='help')
                v.create_image(round(x*s),round(y*s),anchor='nw',image=self.art[key])
                return
            except tk.TclError:
                self.smooth=False
        for path in ICONS[name]:
            v.create_line(*[s*((x if i%2==0 else y)+c*sz/24) for i,c in enumerate(path)],
                          fill=color,width=pen*s,capstyle='round',joinstyle='round')
        if name=='help':
            v.create_oval((x+sz*.1)*s,(y+sz*.1)*s,(x+sz*.9)*s,(y+sz*.9)*s,outline=color,width=pen*s)

    def box(self,x,y,w,h,r,fill,stroke,pen):
        v=self.view;s=self.factor
        opts=dict(fill=fill,outline=stroke,width=pen*s)
        if r<=0:v.create_rectangle(s*x,s*y,s*(x+w),s*(y+h),**opts);return
        if r*2>=min(w,h) and w==h:v.create_oval(s*x,s*y,s*(x+w),s*(y+h),**opts);return
        if fill and self.smooth:
            left,top,right,bottom=[round(s*a) for a in (x,y,x+w,y+h)]
            rad=min(round(s*r),(right-left)//2,(bottom-top)//2)
            weight=round(pen*s) if stroke else 0
            key=(rad,fill,stroke,weight)
            try:
                if key not in self.art:
                    self.art[key]=smooth_icons.corners(v,*key)
                def spans(c,inset):
                    v.create_rectangle(left+rad,top+inset,right-rad,bottom-inset,fill=c,outline='')
                    v.create_rectangle(left+inset,top+rad,right-inset,bottom-rad,fill=c,outline='')
                if stroke:spans(stroke,0)
                spans(fill,weight)
                for img,(u,b) in zip(self.art[key],[(left,top),(right-rad,top),(left,bottom-rad),(right-rad,bottom-rad)]):
                    v.create_image(u,b,anchor='nw',image=img)
                return
            except tk.TclError:
                self.smooth=False
        coords=[]
        for cx,cy,angle in ((x+w-r,y+r,-90),(x+w-r,y+h-r,0),(x+r,y+h-r,90),(x+r,y+r,180)):
            for step in range(7):
                theta=math.radians(angle+step*15)
                coords.extend([s*(cx+r*math.cos(theta)),s*(cy+r*math.sin(theta))])
        v.create_polygon(*coords,**opts)
    def repaint(self,event=None):
        v=self.view;s=self.factor
        width=v.winfo_width()/s;height=v.winfo_height()/s
        if width<100:return
        ops,self.targets,bottom=layout(width,height,self.measure,self.version,self.hover,self.focused)
        v.delete('all')
        for kind,*a in ops:
            if kind=='box':self.box(*a)
            elif kind=='icon':self.icon(*a)
            elif kind=='line':
                coords,color,pen=a
                v.create_line(*[s*c for c in coords],fill=color,width=pen*s,joinstyle='round',capstyle='round')
            else:
                x,y,t,px,color,b=a
                v.create_text(round(s*x),round(s*y),text=t,fill=color,anchor='w',font=self.face(px,b))
        self.extent=math.ceil(s*bottom)
        v.configure(scrollregion=(0,0,int(width*s),self.extent))
        if bottom>height and not self.scroll_on:
            self.scroll_on=True;self.scroll.pack(side='right',fill='y',before=v)
        elif bottom<=height:
            v.yview_moveto(0)
            if self.scroll_on:self.scroll_on=False;self.scroll.pack_forget()
    def wheel(self,n):
        if self.scroll_on:self.view.yview_scroll(n,'units');self.over('')
        return 'break'
    def hit(self,e):
        x=e.x/self.factor;y=self.view.canvasy(e.y)/self.factor
        return next((k for k,u,v,w,h in self.targets if u<=x<u+w and v<=y<v+h),'')
    def over(self,key):
        if self.hover!=key:
            self.hover=key;self.view.configure(cursor='hand2' if key else '');self.repaint()
    def press(self,e):
        self.view.focus_set();self.pressed=self.hit(e)
        self.focus_key('')
    def release(self,e):
        key=self.hit(e)
        if key and key==self.pressed:return self.activate(key)
    def activate(self,key):
        self.pressed=''
        if key:self.over('');self.commands[key]()
        return 'break'
    def focus_key(self,key):
        if key!=self.focused:self.focused=key;self.repaint()
    def move(self,d):
        keys=[r[0] for r in self.targets]
        if keys:
            idx=(keys.index(self.focused)+d)%len(keys) if self.focused in keys else keys.index('join')
            self.focus_key(keys[idx])
            _,x,y,w,h=self.targets[idx]
            top=self.view.canvasy(0);size=self.view.winfo_height()
            if top>y*self.factor:self.view.yview_moveto(max(0,y*self.factor-14)/self.extent)
            elif (y+h)*self.factor>top+size:self.view.yview_moveto(((y+h)*self.factor-size+14)/self.extent)
        return 'break'
