"""data-only streaming jobs."""
import dates213 as dates
from xlcompat import read_path
import csv, datetime as dt, itertools, json, os, re, sqlite3, tempfile, zipfile
from contextlib import contextmanager, ExitStack, closing
from pathlib import Path
from xml.etree import ElementTree as ET
from openpyxl import Workbook, load_workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.styles import PatternFill, Font
from openpyxl.utils import range_boundaries,get_column_letter,column_index_from_string

TASKS=['双表比对','数据清洗','去重与重复提取','批量转 XLSX','批量转 CSV']
def text(x):
    if x is None:return ''
    if isinstance(x,dt.datetime) and not x.time():return str(x.date())
    return str(x)

def sheets(p):
    p=read_path(p)
    if p.lower().endswith('.csv'):return ['CSV']
    with closing(load_workbook(p,read_only=True,keep_links=False)) as b:return [w.title for w in b.worksheets]

def enc(p):
    try:
        with open(p,encoding='utf-8-sig') as f:
            while f.read(131072):pass
        return 'utf-8-sig'
    except UnicodeDecodeError:return 'gb18030'

def merged(p,ws,end):
    # Read only merge ranges. No in-memory copy of the sheet.
    spans=[]
    with zipfile.ZipFile(p) as z,z.open(ws._worksheet_path) as f:
        ctx=ET.iterparse(f,events=('start','end'))
        root=next(ctx)[1]
        for ev,el in ctx:
            if ev=='end':
                if el.tag.endswith('}mergeCell'):
                    a,b,c,d=range_boundaries(el.get('ref'))
                    if b<=end:spans.append((a,b,c,min(d,end)))
                el.clear()
                if el.tag.endswith('}row'):root.clear()
    return spans

@contextmanager
def table(p,sheet='',first=1,last=1):
    p=read_path(p)
    if first<1 or last<first or last-first>29:raise ValueError('请填写有效表头起止行，最多 30 层。')
    with ExitStack() as stack:
        spans=[]
        if p.lower().endswith('.csv'):
            it=csv.reader(stack.enter_context(open(p,encoding=enc(p),newline='')))
        else:
            b=stack.enter_context(closing(load_workbook(p,read_only=True,data_only=True,keep_links=False)))
            ws=b[sheet] if sheet else b.worksheets[0]
            if first<last:spans=merged(p,ws,last)
            ws.reset_dimensions()
            it=ws.iter_rows(values_only=True)
        rows=[list(r) for r in itertools.islice(it,first-1,last)]
        if len(rows)!=last-first+1:raise ValueError('表头超出范围，请检查 '+Path(p).name)
        w=max([len(r) for r in rows]+[t[2] for t in spans])
        for r in rows:r.extend([None]*(w-len(r)))
        for a,b,c,d in spans:
            if b<first:continue
            for y in range(b,d+1):
                for x in range(a,c+1):rows[y-first][x-1]=rows[b-first][a-1]
        h=[]
        for i in range(w):
            labels=[text(r[i]).strip() for r in rows if text(r[i]).strip()]
            name=' / '.join(k for k,g in itertools.groupby(labels)) or '未命名_'+get_column_letter(i+1)
            if name in h:
                n=2
                while name+' [%d]'%n in h:n+=1
                name+=' [%d]'%n
            h.append(name)
        if not h:raise ValueError('未找到表头')
        def stream():
            for n,r in enumerate(it,last+1):
                if len(r)>w and any(text(x) for x in r[w:]):raise ValueError('%s 第 %d 行超出表头宽度，请补全表头。'%(Path(p).name,n))
                yield n,list(r[:w])+[None]*max(0,w-len(r))
        yield h,stream()

def preflight(p,sheet):
    p=read_path(p)
    if p.lower().endswith('.csv'):return 0
    count=0
    with closing(load_workbook(p,read_only=True,keep_links=False)) as b:
        ws=b[sheet] if sheet else b.worksheets[0]
        with zipfile.ZipFile(p) as z,z.open(ws._worksheet_path) as f:
            ctx=ET.iterparse(f,events=('start','end'));root=next(ctx)[1]
            for ev,el in ctx:
                if ev=='end' and el.tag.endswith('}c'):
                    if el.find('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}f') is not None:
                        count+=1
                        if not el.findtext('{http://schemas.openxmlformats.org/spreadsheetml/2006/main}v'):raise ValueError('%s / %s / %s 公式无缓存，请重算保存或转值。'%(Path(p).name,ws.title,el.get('r')))
                    el.clear()
                if ev=='end' and el.tag.endswith('}row'):el.clear();root.clear()
    return count

def indexes(spec,h):
    out=[]
    for t in re.split('[,，]',spec):
        t=t.strip()
        if not t:continue
        if t in h:i=h.index(t)
        elif re.fullmatch('[a-zA-Z]{1,3}',t):i=column_index_from_string(t)-1
        else:raise ValueError('未找到字段 '+t)
        if i>=len(h):raise ValueError('列超出表头范围 '+t)
        if i not in out:out.append(i)
    if not out:raise ValueError('请填主键字段名或列字母')
    return out

def safe(x):
    if isinstance(x,str) and len(x)>32767:raise ValueError('单元格超出 Excel 的 32767 字符限制。')
    if isinstance(x,int) and abs(x)>=10**15:return str(x)
    return x

class Output:
    def __init__(self):
        self.b=Workbook(write_only=True)
        self.tabs={}
    def tab(self,name,h,styles=None):
        if len(h)>16384:raise ValueError('超出 Excel 列数限制。')
        w=self.b.create_sheet(name)
        w.freeze_panes='A2'
        cells=[]
        for i,v in enumerate(h,1):
            w.column_dimensions[get_column_letter(i)].width=min(45,max(18,len(v)*2+4))
            c=WriteOnlyCell(w,value=safe(v));c.data_type='s'
            c.font=Font(name='微软雅黑',color='FFFFFF',bold=True)
            c.fill=PatternFill('solid',fgColor='155968')
            cells.append(c)
        w.append(cells)
        self.tabs[name]=[w,0,len(h)]
        def add(r,highlights=None):
            if self.tabs[name][1]>=1048575:raise ValueError(name+' 超过 Excel 行数上限，请分批。')
            cells=[]
            for col,v in enumerate(r):
                c=WriteOnlyCell(w,value=safe(v))
                if styles and col in styles and isinstance(v,(dt.date,dt.time)):
                    c.number_format=styles[col]
                if isinstance(v,str):c.data_type='s'
                if highlights and col in highlights:
                    red,rgb=highlights[col]
                    if red:c.font=Font(color='FFFF0000')
                    if rgb:c.fill=PatternFill('solid',fgColor=rgb)
                cells.append(c)
            w.append(cells);self.tabs[name][1]+=1
        return add
    def save(self,path):
        for w,n,k in self.tabs.values():w.auto_filter.ref='A1:'+get_column_letter(k)+str(n+1)
        self.b.save(path)
        with zipfile.ZipFile(path) as z:
            if z.testzip():raise ValueError('输出文件校验未通过')
    def close(self):
        for w,n,k in self.tabs.values():
            if not w.closed:
                w.close()
            if w._writer and os.path.isfile(w._writer.out):w._writer.cleanup()
        self.b.close()

from decimal import Decimal

def numeric_columns(spec,h):
    fields=[s.strip() for s in re.split('[,，]',spec) if s.strip()]
    if not fields:raise ValueError('请填写转换列，例如 E,F 或 金额,数量。')
    cols=indexes(spec,h)
    for i in cols:
        if dates.IDENT.search(re.sub(r'\s','',h[i])):
            raise ValueError('“%s”可能是标识字段，请从转换列移除，以免改变编号。'%h[i])
    return cols

_AMOUNT=re.compile(r'(?:[0-9]+|[0-9]{1,3}(?:,[0-9]{3})+)(?:\.[0-9]+)?|\.[0-9]+')
def as_amount(x):
    if not isinstance(x,str) or not x.strip():return x,None
    t=x.strip()
    if t.startswith("'"):t=t[1:].strip()
    par=t.startswith('(') and t.endswith(')')
    if par:t=t[1:-1].strip()
    t=t.replace('−','-')
    m=re.fullmatch(r'([+-]?)\s*([￥¥]?)\s*([+-]?)\s*(.*)',t)
    if not m:return x,'含有非数字内容'
    before,currency,after,body=m.groups()
    if (before and after) or (par and (before or after)) or not _AMOUNT.fullmatch(body):
        return x,'非普通金额、千分位不规范或含其他字符'
    body=body.replace(',','')
    whole=body.split('.')[0]
    if len(whole)>1 and whole.startswith('0'):return x,'保留前导零'
    if len(whole)>15 or len(body.replace('.','').lstrip('0').rstrip('0'))>15:
        return x,'超过 Excel 15 位精度限制'
    d=Decimal(body)
    if d and d.adjusted() < -307:return x,'数值过小'
    if par or '-' in (before,after):d=-d
    if d==int(d):return int(d),''
    n=float(d)
    if Decimal(format(n,'.16g'))!=d:return x,'可能损失精度'
    return n,''

def cleaned(r,opts):
    def fix(v):
        if not isinstance(v,str):return v
        if opts.get('line'):v=re.sub('[\r\n\t]+',' ',v).replace('\u200b','').replace('\ufeff','')
        if opts.get('trim',True):v=v.strip()
        if opts.get('width'):v=''.join(chr(ord(c)-65248) if 65281<=ord(c)<=65374 else ' ' if c=='　' else c for c in v)
        return v
    return list(map(fix,r))

def job(paths,task,out,first=1,last=1,sa='',sb='',key='A',keyb='',notify=lambda s:None,**opts):
    folder=Path(out)
    folder.mkdir(exist_ok=True,parents=True)
    if task==0 and len(paths)!=2:raise ValueError('请分别选择 A 表和 B 表')
    if not paths:raise ValueError('请选择文件')
    if task in (1,2) and len(paths)!=1:raise ValueError('清洗或去重每次请选择一份文件')
    fmt='.csv' if task==4 else '.xlsx'
    done=[]
    for i,p in enumerate(paths if task>=3 else paths[:1]):
        main='' if task>=3 else sa
        base=Path(p).stem[:55]+'_'+TASKS[task]
        dest=folder/(base+fmt)
        j=1
        while dest.exists():
            j+=1;dest=folder/(base+'_'+str(j)+fmt)
        notify('正在检查 '+Path(p).name)
        fc=preflight(p,main)
        if task==0:fc+=preflight(paths[1],sb)
        with tempfile.TemporaryDirectory(dir=folder) as tmp,ExitStack() as stack:
            tmpfile=Path(tmp)/('result'+fmt)
            h,rows=stack.enter_context(table(p,main,first,last))
            o=stack.enter_context(closing(Output()))
            num=0
            cols=numeric_columns(opts['numcols'],h) if task==1 and opts.get('numcols') is not None else []
            converted=skipped=0
            review=None
            if task==4:
                f=stack.enter_context(open(tmpfile,'w',encoding='utf-8-sig',newline=''))
                writer=csv.writer(f)
                writer.writerow(h)
                write=writer.writerow
            repair=None
            if task==1 and opts.get("datecols") is not None:
                if not opts["datecols"].strip(" ,，"):raise ValueError("请填写日期列")
                ids=indexes(opts["datecols"],h)
                if set(ids)&set(cols):raise ValueError("日期列与金额转换列不能重叠。")
                epoch=dates.WINDOWS_EPOCH
                if not p.lower().endswith('.csv'):
                    with closing(load_workbook(read_path(p),read_only=True,keep_links=False)) as source_book:epoch=source_book.epoch
                repair=dates.Repair(h,ids,opts,epoch)
                write=o.tab("处理结果",repair.headers,repair.styles)
                logwriter=[None];logcount=[0]
                def date_log(values):
                    idx=logcount[0]
                    if idx%1048575==0:
                        label="日期修复明细"+(str(1+idx//1048575) if idx else "")
                        logwriter[0]=o.tab(label,["原行号","原列","字段","原内容","识别结果","状态 / 原因"])
                    logwriter[0](values);logcount[0]+=1
            elif task in (1,3):write=o.tab('处理结果',h)
            if task in (0,2):
                db=stack.enter_context(closing(sqlite3.connect(str(Path(tmp)/'idx.db'))))
                db.execute('create table t(side int,k text,n int,v text)')
                ka=indexes(key,h)
                def ingest(side,rs,ks):
                    for n,r in rs:
                        if n%2000==0:notify('已读取 %d 行'%n)
                        if not any(text(v).strip() for v in r):continue
                        k=[text(r[c]).strip() for c in ks]
                        db.execute('insert into t values(?,?,?,?)',(side,json.dumps(k,ensure_ascii=False) if all(k) else None,n,json.dumps(r,default=text,ensure_ascii=False)))
                ingest(0,rows,ka)
                if task==0:
                    hb,rb=stack.enter_context(table(paths[1],sb,first,last))
                    kb=indexes(keyb or key,hb)
                    if len(ka)!=len(kb):raise ValueError('两边主键字段数量不同')
                    ingest(1,rb,kb)
                db.execute('create index look on t(k,side,n)')
                db.execute('create table grp as select k,sum(side=0) a,sum(side=1) b,min(n) fst from t where k is not null group by k')
                db.execute('create unique index g on grp(k)')
                if task==2:
                    keep=o.tab('去重结果',h);dups=o.tab('重复明细',['原行号','处理']+h);empty=o.tab('空主键待核对',['原行号']+h)
                    for n,v,a,fst in db.execute('select n,v,a,fst from t left join grp using(k) order by n'):
                        r=json.loads(v)
                        if not a:empty([n]+r);keep(r)
                        elif n==fst:keep(r)
                        if a and a>1:dups([n,'保留' if n==fst else '移出']+r)
                else:
                    only=[o.tab('仅'+x,['原行号']+hh) for x,hh in zip('AB',[h,hb])]
                    bad=[o.tab(x+'待核对',['原因','原行号']+hh) for x,hh in zip('AB',[h,hb])]
                    both=o.tab('共同记录',['A行号','B行号','差异字段数']+h)
                    diff=o.tab('差异明细',['A行号','B行号']+[h[c] for c in ka]+['字段','A原值','B原值'])
                    ma={v:c for c,v in enumerate(h) if c not in ka}
                    mb={v:c for c,v in enumerate(hb) if c not in kb}
                    fields=o.tab('字段差异',['位置','字段'])
                    for x in ma.keys()-mb.keys():fields(['仅A',x])
                    for x in mb.keys()-ma.keys():fields(['仅B',x])
                    common=[(x,c,mb[x]) for x,c in ma.items() if x in mb]
                    for side,n,v,a,b in db.execute('select side,n,v,a,b from t left join grp using(k) order by side,n'):
                        if a is None or max(a,b)>1:bad[side](['空主键' if a is None else '任一侧重复',n]+json.loads(v))
                        elif not a or not b:only[side]([n]+json.loads(v))
                    for n,v,m,u in db.execute('select x.n,x.v,y.n,y.v from t x join grp g on x.k=g.k join t y on y.k=x.k where x.side=0 and y.side=1 and g.a=1 and g.b=1 order by x.n'):
                        r,q=json.loads(v),json.loads(u);d=0
                        for name,c,e in common:
                            if text(r[c])!=text(q[e]):
                                diff([n,m]+[r[t] for t in ka]+[name,r[c],q[e]]);d+=1
                        both([n,m,d]+r)
            else:
                for n,r in rows:
                    if n%2000==0:notify('已处理 %d 行'%n)
                    if task==1:
                        source=r
                        r=cleaned(r,opts)
                        for col in cols:
                            value,reason=as_amount(r[col])
                            if reason is None:continue
                            if not reason:
                                r[col]=value;converted+=1
                            else:
                                skipped+=1
                                if review is None:
                                    review=o.tab('数值待核对',['原行号','原列','字段','原内容','未转换原因'])
                                if skipped<=10000:review([n,get_column_letter(col+1),h[col],source[col],reason])
                        if opts.get('empty',True) and not any(text(v).strip() for v in r):continue
                        if repair:repair.apply(n,r,source,date_log)
                    write(r);num+=1
            if task==4:f.close()
            else:o.save(tmpfile)
            info='、'.join('%s %d'% (k,v[1]) for k,v in o.tabs.items()) or '%d 行'%num
            if cols:
                info+='，文本转数值 %d 格，保留文本 %d 格'%(converted,skipped)
                if skipped>10000:info+='（待核对仅列前 10000 格）'
            if repair:
                info+='，日期成功 %d 格，待核对 %d 格，序列号基准 %s'%(repair.ok,repair.bad,'1904' if repair.epoch==dates.MAC_EPOCH else '1900')
            if fc:info+='，公式转值 %d 格'%fc
            # Publish without replacing a concurrent output on POSIX.
            if os.name=='nt':os.rename(tmpfile,dest)
            else:
                import shutil
                with open(dest,'xb') as destfile:
                    try:
                        with open(tmpfile,'rb') as srcfile:shutil.copyfileobj(srcfile,destfile)
                    except BaseException:
                        dest.unlink()
                        raise
            done.append((str(dest),info))
            notify('已完成 '+dest.name)
    return done
