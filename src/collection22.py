"""Recursive collection of department returns. No source files are moved."""
import os, re, time, csv, hashlib, tempfile, unicodedata, itertools
from pathlib import Path
from collections import Counter, defaultdict
from contextlib import closing
from openpyxl import load_workbook
from xlcompat import read_path
import rules26
from process21 import Output, text, indexes, preflight
READY='可合并'
SKIP='无需反馈'
FORMATS={'.xlsx','.xlsm','.xls','.et','.xlsb','.csv','.ods','.zip','.rar','.7z'}
def norm(t):
    return re.sub(r'\s+','',unicodedata.normalize('NFKC',str(t))).casefold()
def label(t):
    return norm(re.sub(r'[\s_—\-]*(?:[（(【\[]?(?:已反馈|反馈|已填报|已填|回执|副本|[0-9]{1,2}[）)\]])[）)】\]]?)$','',t))
def records(root):
    def fail(err):raise err
    for folder,dirs,files in os.walk(str(root),onerror=fail):
        dirs[:]=sorted(n for n in dirs if not n.startswith(('.','~')) and not (Path(folder)/n).is_symlink() and not (Path(folder)/n/'.excelmerge22').exists())
        for n in sorted(files):
            p=Path(folder)/n
            if not n.startswith(('~$','.')) and p.suffix.lower() in FORMATS and not p.is_symlink():yield p
def stamp(p):
    s=p.stat();return s.st_size,s.st_mtime_ns
def nonempty(row):
    return any(text(v).strip() for v in row)
def read_rows(ws,header=0):
    ws.reset_dimensions()
    it=enumerate(ws.iter_rows(values_only=True),1)
    if header:
        start=next(itertools.islice(it,header-1,header),None)
        if not start or not nonempty(start[1]):raise ValueError('指定表头行为空')
    else:
        first=list(itertools.islice(it,15))
        start=next((x for x in first if sum(bool(text(v).strip()) for v in x[1])>=2),None)
        if not start:start=next((x for x in first if nonempty(x[1])),None)
        if not start:raise ValueError('前15行为空')
        it=itertools.chain(first[start[0]:],it)
    line,r=start
    h=[text(c).strip() for c in r]
    while h and not h[-1]:h.pop()
    keys=[norm(c) for c in h]
    if not h or '' in keys or len(set(keys))!=len(h):raise ValueError('表头有空列或重名，请先整理表头')
    def gen():
        for n,r in it:
            if nonempty(r[len(h):]):raise ValueError('第%d行有表头外数据'%n)
            if nonempty(r):yield n,list(r[:len(h)])+[None]*max(0,len(h)-len(r))
    return line,h,gen()
def mapped(ws,line,h):
    _,src,rows=read_rows(ws,line)
    idx={norm(v):i for i,v in enumerate(src)}
    order=[idx.get(norm(v)) for v in h]
    for n,row in rows:yield n,[row[j] if j is not None else None for j in order]
def inspect(p,header):
    if p.suffix.lower() not in ('.xlsx','.xlsm','.et','.xls'):
        return [dict(name='',err='待解压' if p.suffix.lower() in ('.zip','.rar','.7z') else '请另存 XLSX')]
    sheets=[]
    try:
        before=stamp(p)
        with closing(load_workbook(read_path(p),read_only=True,data_only=True,keep_links=False)) as b:
            for w in b.worksheets:
                d=dict(name=w.title)
                sheets.append(d)
                if w.sheet_state!='visible':d['err']='隐藏工作表';continue
                try:
                    line,h,rows=read_rows(w,header)
                    d.update(line=line,h=h,sig=tuple(sorted(map(norm,h))))
                    order=sorted(range(len(h)),key=lambda i:norm(h[i]))
                    dig=hashlib.sha256();count=0
                    for n,r in rows:
                        count+=1
                        dig.update(repr(tuple(r[i] for i in order)).encode('utf-8'))
                    d.update(cnt=count,digest=dig.digest())
                    total=preflight(str(p),w.title)
                    if total:d['form']=total
                except Exception as e:
                    d['err']=str(e)
                    if str(e) in ('前15行为空','指定表头行为空'):
                        w.reset_dimensions()
                        if not any(nonempty(r) for r in w.iter_rows(values_only=True)):
                            preflight(str(p),w.title)
                            d['err']='空白工作表'
        if before!=stamp(p):raise ValueError('扫描时文件已变化')
    except Exception as e:return [dict(name='',err='无法读取 '+str(e))]
    return sheets or [dict(name='',err='没有工作表')]

def event(dept,rel,tab,p,status,detail='',d=None):
    return dict(dept=dept,rel=rel,tab=tab,path=p,status=status,detail=detail,d=d or {},skip=False)
def matchfile(rel,templates,dept):
    parts=tuple(map(norm,rel.parts))
    winners=[];score=0
    for target in templates:
        candidate=tuple(map(norm,target.parts))
        if parts==candidate:s=100
        elif parts[-len(candidate):]==candidate:s=90
        elif parts[-1]==candidate[-1]:s=65
        else:
            name=rel.stem
            if name.startswith(dept):name=name[len(dept):].lstrip(' _-—')
            if not label(name) or label(name)!=label(target.stem):continue
            s=40
            if len(candidate)>1 and parts[-len(candidate):-1]==candidate[:-1]:s=55
        if s>score:winners=[target];score=s
        elif s==score:winners.append(target)
    return winners,('相对路径' if score>=90 else '同名异路径' if score==65 else '名称去反馈后缀或部门前缀')

def scan(base,feedback,header=0,notify=lambda x:None,expected=''):
    if not base or not feedback:raise ValueError('请分别选择下发原件和反馈总目录。')
    a,b=Path(base).resolve(),Path(feedback).resolve()
    if not a.is_dir() or not b.is_dir() or a==b or a in b.parents or b in a.parents:raise ValueError('下发目录和反馈目录应分别独立，不能相同或互相包含。')
    if not 0<=header<=1048576:raise ValueError('表头行号无效')
    events=[];templates={};stamps={};depts={}
    def get(p):
        notify('扫描 '+p.name)
        stamps[p]=stamp(p)
        ds=inspect(p,header)
        if stamp(p)!=stamps[p]:raise ValueError("扫描时文件有变化，请重新扫描")
        return ds
    for p in records(a):
        rel=p.relative_to(a);ds=get(p)
        templates[rel]={}
        for d in ds:
            if d.get('err'):
                events.append(event('下发原件',rel,d['name'],p,'检查原件',d['err'],d));continue
            if not d['cnt'] and len(d['h'])==1 and d['name'] in ('说明','填写说明','填表说明','使用说明'):
                events.append(event('下发原件',rel,d['name'],p,'说明页','不列入收表要求',d))
                continue
            templates[rel][d['name']]=d
    if not templates:raise ValueError('下发目录没有找到表格。')
    for sub in sorted(b.iterdir()):
        if sub.name.startswith(('~','.')) or sub.is_symlink():continue
        if sub.is_dir() and not (sub/'.excelmerge22').exists():depts[sub.name]=sub
        elif sub.is_file() and sub.suffix.lower() in FORMATS:
            events.append(event('未分部门','', '',sub,'请放入部门文件夹'))
    for dept in re.split('[,，、\n]',expected):
        if dept.strip():depts.setdefault(dept.strip(),None)
    if not depts:raise ValueError('请在反馈总目录下按部门各建一个文件夹，里面可以有多层子目录。')
    byname=defaultdict(list)
    for target in templates:
        byname[label(target.stem)].append(target)
    for dept,folder in depts.items():
        found=defaultdict(list)
        for p in records(folder) if folder else ():
            ds=get(p);rel=p.relative_to(folder)
            possible=byname.get(label(rel.stem),[])
            if rel.stem.startswith(dept):
                possible=list(dict.fromkeys(possible+byname.get(label(rel.stem[len(dept):].lstrip(' _-—')),[])))
            candidates,why=matchfile(rel,possible,dept)
            if len(candidates)>1:
                sigs={d['sig'] for d in ds if not d.get('err')}
                good=[q for q in candidates if sigs and sigs<={v['sig'] for v in templates[q].values()}]
                if len(good)==1:candidates=good;why='同名且表头唯一'
            if len(candidates)!=1:
                for d in ds:events.append(event(dept,'',d['name'],p,'同名歧义' if candidates else '未匹配',d.get('err') or '、'.join(map(str,candidates)) or '核对文件名',d))
                continue
            q=candidates[0];tabs=templates[q]
            for d in ds:
                name=d['name']
                if name not in tabs and len(ds)==len(tabs)==1 and d.get('sig')==next(iter(tabs.values()))['sig']:
                    name=next(iter(tabs));why+=' / 单表异名'
                if name not in tabs:
                    if name in ('说明','填写说明','填表说明','使用说明') and not d.get('cnt') and not d.get('err'):
                        events.append(event(dept,q,name,p,'说明页','不列入收表要求',d));continue
                    events.append(event(dept,q,d['name'],p,'待核对',d.get('err') or '工作表名称不一致',d));continue
                t=tabs[name]
                if d.get('err'):status='空表' if d['err']=='空白工作表' else '待核对';note=d['err']
                elif not set(t['sig']).issubset(d['sig']):status='表头不同';note='原字段缺失，请核对字段或表头行'
                elif not d['cnt']:status='空表';note='仅表头'
                elif t['digest']==d['digest']:status='原样返回';note='数据与下发值相同'
                else:status=READY;note=why
                if not d.get('err') and set(t['sig'])<set(d['sig']):
                    note+=' / 新增字段 '+ '、'.join(n for n in d['h'] if norm(n) not in t['sig'])
                if d.get('form'):note+=' / 公式取缓存值'
                item=event(dept,q,name,p,status,note,d)
                events.append(item);found[q,name].append(item)
        for q,tabs in templates.items():
            for name,t in tabs.items():
                matches=found[q,name]
                if not matches:
                    events.append(event(dept,q,name,None,'未收到','缺部门目录' if folder is None else '未找到可对应文件或工作表'))
                elif len(matches)>1:
                    for e in matches:
                        if e['status']==READY:
                            e['status']='重复版本';e['detail']='同部门同目标多份，请指定一份'
    return dict(a=a,b=b,templates=templates,events=events,stamps=stamps)

def status(e):return SKIP if e['skip'] else e['status']
def display(e):
    d=e['d']
    return [status(e),e['dept'],str(e['rel']),e['tab'],d.get('cnt',''),str(e['path'] or ''),d.get('name',''),d.get('line',''),e['detail'],' | '.join(d.get('h',[]))[:2000]]
HEAD=['状态','部门','下发相对路径','目标工作表','数据行','反馈路径','实际工作表','表头行','说明','表头字段']
def feedback_rows(e,t):
    p=e['path'];d=e['d']
    with closing(load_workbook(read_path(p),read_only=True,data_only=True,keep_links=False)) as b:
        yield from mapped(b[d['name']],d['line'],t['h'])
def fill(sheet,h,orig,items,t,key,add,problem,overwrite=True,mark=None):
    keys=indexes(key,h)
    def identity(row):
        k=tuple(text(row[i]).strip() for i in keys)
        return k if all(k) else None
    data={};edits={};conflicts=set();seq=[]
    for n,row in orig:
        k=identity(row)
        if not k or k in data:raise ValueError('下发主键为空或重复，第%d行'%n)
        data[k]=row;seq.append(k)
    if not data:raise ValueError('下发没有主键数据，请改用纵向汇总')
    for e in items:
        seen=set()
        for n,row in feedback_rows(e,t):
            k=identity(row)
            if not k or k not in data or k in seen:
                raise ValueError('%s 第%d行主键为空、重复或不在下发表，请核对'%(e['dept'],n))
            seen.add(k)
            for i,v in enumerate(row):
                if i in keys or not text(v).strip() or text(v)==text(data[k][i]):continue
                if not overwrite and text(data[k][i]).strip():continue
                z=(k,i)
                if z in edits and text(edits[z][0])!=text(v):
                    conflicts.add(z)
                    problem([str(e['rel']),sheet,' / '.join(k),h[i],edits[z][1],edits[z][0],e['dept'],v])
                else:edits[z]=(v,e['dept'])
    flags=defaultdict(dict)
    for (k,i),(v,dept) in edits.items():
        if (k,i) in conflicts:continue
        if text(data[k][i]).strip():flags[k][i]=rules26.style(rules26.options(mark),True,False)
        data[k][i]=v
    for k in seq:
        if flags[k]:add(data[k],flags[k])
        else:add(data[k])
    return len(seq),len(conflicts)

def export(plan,out,key='',notify=lambda x:None,reportonly=False,mixed=False,append=True,overwrite=True,mark=None):
    if not out:raise ValueError('请选择输出目录')
    target=Path(out).resolve()
    if any(target==q or q in target.parents for q in (plan['a'],plan['b'])):raise ValueError('请把结果放在下发和反馈目录之外')
    def check():
        for p,st in plan['stamps'].items():
            if not p.is_file() or stamp(p)!=st:raise ValueError('文件已改变，请重新扫描：'+str(p))
    check()
    target.mkdir(parents=True,exist_ok=True)
    groups=defaultdict(list)
    for e in plan['events']:
        if status(e)==READY:groups[e['rel'],e['tab']].append(e)
    with tempfile.TemporaryDirectory(dir=str(target)) as tmp,closing(Output()) as report:
        folder=Path(tmp)/'结果';folder.mkdir()
        (folder/'.excelmerge22').touch()
        add=report.tab('反馈清单',HEAD)
        for e in plan['events']:add(display(e))
        summary=report.tab('部门统计',['部门','状态','工作表项数'])
        for pair,cnt in sorted(Counter((e['dept'],status(e)) for e in plan['events']).items()):summary(list(pair)+[cnt])
        done=report.tab('输出记录',['下发文件','工作表','结果','来源份数','输出行','冲突格','说明'])
        conflict=report.tab('冲突待核对',['原文件','工作表','主键','字段','部门1','值1','部门2','值2'])
        success=failed=clashes=0
        for rel,tabs in plan['templates'].items():
            if reportonly:break
            selected=[(tab,t,groups[rel,tab]) for tab,t in tabs.items() if groups[rel,tab]]
            if not selected:continue
            notify('生成 '+str(rel))
            dest=folder/'汇总'/rel
            dest=dest.with_name(dest.name+'.xlsx' if dest.suffix.lower()!='.xlsx' else dest.name)
            info=[]
            try:
                dest.parent.mkdir(parents=True,exist_ok=True)
                with closing(Output()) as output,closing(load_workbook(read_path(plan['a']/rel),read_only=True,data_only=True,keep_links=False)) as base:
                    for tab,t,items in selected:
                        h=list(t['h'])
                        names=set(map(norm,h))
                        additions=[]
                        for e in items:
                            for label in e['d']['h']:
                                if norm(label) not in names:
                                    names.add(norm(label));additions.append(label)
                        if append:h.extend(additions)
                        t=dict(t,h=h)
                        usekey=bool(key) and (not mixed or t['cnt']>0)
                        if usekey:
                            write=output.tab(tab,h)
                            count,collisions=fill(tab,h,mapped(base[tab],t['line'],h),items,t,key,write,conflict,overwrite,mark)
                        else:
                            extra=[]
                            for field in ['来源部门','来源文件','原行号']:
                                while field in h:field='反馈'+field
                                extra.append(field)
                            write=output.tab(tab,h+extra)
                            count=collisions=0
                            for e in items:
                                for n,row in feedback_rows(e,t):
                                    write(row+[e['dept'],str(e['path'].relative_to(plan['b'])),n]);count+=1
                        info.append([str(rel),tab,'有冲突' if collisions else '已生成',len(items),count,collisions,('主键回填' if usekey else '纵向汇总')+('，冲突格保留下发原值' if collisions else '')+(('，追加' if append else '，忽略')+'、'.join(additions) if additions else '')])
                    output.save(dest)
            except Exception as exc:
                if dest.is_file():dest.unlink()
                failed+=1;done([str(rel),'','未生成',0,0,0,str(exc)]);continue
            success+=1
            for item in info:done(item);clashes+=item[5]
        report.save(folder/'反馈核对清单.xlsx')
        check()
        outputdir=target/('反馈核对_' + time.strftime('%Y%m%d_%H%M%S')+'_'+Path(tmp).name[-4:])
        folder.rename(outputdir)
    return str(outputdir),success,failed,clashes
