"""File-level collection; never interprets workbook data."""
import os, re, csv, hashlib, tempfile, unicodedata, time, shutil
from pathlib import Path
from collections import defaultdict,Counter
from dataclasses import dataclass
EXT={'.xls','.xlsx','.xlsm','.xlsb','.et','.ett','.xlt','.xltx','.xltm','.ods','.csv'}
ARCH={'.zip','.rar','.7z'}
IGNORE='任务分配表,人员分配表,部门分配表'
MARK='.excelmerge-gather'
def fmt(s):
    return unicodedata.normalize('NFKC',str(s)).strip().casefold()
def compact(t):
    return re.sub(r'[\s_—\-]+','',fmt(t))
def task(t):
    t=re.sub(r"^ok(?=[a-z]{2,12}[0-9])","",fmt(t))
    m=re.search(r'(?<![a-z0-9])([a-z]{2,12}[0-9]{3,10})(?![0-9])',fmt(t))
    return m.group(1) if m and not re.fullmatch(r'ok[0-9]+',m.group(1)) else ''
def recipient(parts):
    return next((compact(x) for x in parts if compact(x).startswith('给') and len(compact(x))>1),'')
def codes(parts):
    return next((task(x) for x in reversed(parts) if task(x)),'')
def stem(t):
    return compact(re.sub(r'(?:[ _\-—]*(?:[（(【\[]?(?:已反馈|已填报|反馈|已填|副本|已核实|已审核)[】\]）)]?|\(\d+\)))+$','',fmt(t)))
def is_link(p):
    return p.is_symlink() or bool(getattr(p.lstat(),'st_file_attributes',0)&1024)
def walk(root,avoid,errors):
    def fail(e):errors.append((str(e.filename),str(e)))
    for cwd,dirs,files in os.walk(str(root),onerror=fail):
        cur=Path(cwd)
        if cur in avoid or MARK in files or '.excelmerge22' in files:
            dirs[:]=[];continue
        ok=[]
        for d in sorted(dirs):
            if d.startswith('.') or d in ('$RECYCLE.BIN','__MACOSX'):continue
            try:
                if not is_link(cur/d):ok.append(d)
            except OSError as e:fail(e)
        dirs[:]=ok
        for f in sorted(files):
            p=cur/f
            if f.startswith(('~$','.')) or p.suffix.lower() not in EXT|ARCH:continue
            try:
                if not is_link(p):yield p
            except OSError as e:fail(e)
def signature(p):
    s=p.stat()
    return s.st_size,s.st_mtime_ns,s.st_dev,s.st_ino
def pieces(p):
    return tuple(compact(x) for x in p.parent.parts)
def freegroup(rel):
    # Remove only outer wrappers before the first recognised routing component.
    a=rel.parent.parts
    for j,t in enumerate(a):
        if route(t).startswith('给') or task(t):
            return Path(*a[j:])/rel.name
    if len(a)>0 and re.search(r'20[0-9]{2}[.年-]',a[0]):
        return Path(*rel.parts[1:])
    return rel
def bylabel(t):
    t=re.sub(r'^(?:反馈人|反馈单位|反馈|回复)[：: _-]*','',t)
    m=re.match(r'^(.{1,24}?)[ _\-—]*(?:20\d\d[.\-/年]\d{1,2}[.\-/月]\d{1,2})',t)
    return m.group(1).strip() if m else t
def sender(root,rel,start):
    prefix=list(rel.parent.parts[:start])
    for s in prefix:
        if bylabel(s)!=s and not s.startswith("给") and not task(s) and not re.match(r"^20[0-9]{2}",s):
            return bylabel(s) or s
    for s in reversed([root.name]+prefix):
        if re.match(r'^20\d{2}[.\-年]',s) or compact(s) in ('反馈','收回','下发','原件','反馈总目录','已反馈','各部门反馈','收件箱'):continue
        if s.startswith('给') or task(s):continue
        if bylabel(s):return bylabel(s)
    return root.name or '来源'
@dataclass
class Item:
    path:Path
    who:str
    target:object
    state:str
    reason:str
    sig:tuple=()
    skip:bool=False
    @property
    def status(self):
        return '已排除' if self.skip else self.state
    def values(self):
        return [self.status,self.who,str(self.target or ''),self.path.name,self.reason,str(self.path)]
# Alternate lookup only. Keep identifiers, numbers, punctuation within the
# business title, and the actual filenames intact.
_person = re.compile(r'^[\u3400-\u9fff·、,，&和]{1,18}$')
_business = re.compile('项目|订单|采购|库存|税|发票|核查|监控|明细|汇总|任务|风险|季度|月份|所属|年度|按月|按季|一般|小规模|企业|个体|名单|处理|已办|未办|正常|异常|合计|不含|作废|取消|新版|旧版|更新|补充|修订|批次|年度|出口|进口|试点|本期|上期|红字|蓝字|合并|排除|测试|样表|仅限|作废|模板|分配|第一|第二|第三|全部|撤销|更正')
_start=re.compile(r'^(?:[0-9]{1,6}(?![0-9])|(?:【|\[|\()?[a-z]{2,12}[0-9]{3,10})')
_pre=re.compile(r'^(?:\(([^()]+)\)|【([^【】]+)】|\[([^\[\]]+)\])')
_post=re.compile(r'(?:\(([^()]+)\)|【([^【】]+)】|\[([^\[\]]+)\])$')
def alias_title(name,who='',original=False,keep_tail=False):
    raw=fmt(name)
    v=stem(name)
    notes=[]
    def tag(m):
        if not m:return False
        s=next(x for x in m.groups() if x)
        return bool(_person.fullmatch(s) and not _business.search(s))
    m=_pre.match(v)
    if original:pass
    elif tag(m):
        v=v[m.end():];notes.append('前缀')
    else:
        # An unbracketed prefix needs a clear separator or a known sender.
        plain=re.match(r'^([\u3400-\u9fff]{1,6})[\s_—-]+(?=[0-9【\[])',raw)
        if plain and not _business.search(plain[1]):
            v=stem(raw[plain.end():]);notes.append('前缀')
        elif who and compact(who) and v.startswith(compact(who)) and not re.search('[0-9]',compact(who)):
            v=v[len(compact(who)):];notes.append('来源')
    v=stem(v)
    m=_post.search(v)
    if not (original or keep_tail) and tag(m):
        v=v[:m.start()];notes.append('后缀')
    # OK is a completion flag only on numbered task titles.
    if _start.match(v) and v.endswith('ok'):
        v=v[:-2];notes.append('OK')
    v=re.sub(r'^(【|\[|\()([a-z]{2,12}[0-9]{3,10})(】|\]|\))',r'\2',v)
    # Permit a dot or enumeration comma between the task number and title.
    v=re.sub(r'^([0-9]{1,6})[.、](?=[\u3400-\u9fffa-z])',r'\1',v)
    if len(v)<6 or not re.search(r'[\u3400-\u9fff]{2}',v):return '',[]
    return v,notes

# Match annotations only at the edges. Never edit the filesystem path.
_MARKER=re.compile(r'^(?:ok|已完成|已反馈|已核实|已审核|已填报|已核查|已报送|反馈版|反馈|完成|报送|回复|收回|核实完毕)[:：]*')
_ENDMARK=re.compile(r'[:：]*(?:ok|已完成|已反馈|已核实|已审核|已填报|已核查|已报送|反馈版|完成|报送|回复|收回|核实完毕)$')
def _annotation(m):
    if not m:return False
    x=next(s for s in m.groups() if s)
    return bool(_MARKER.fullmatch(x) or (_person.fullmatch(x) and not _business.search(x)))
def unmark(s,tail=True):
    raw=fmt(s)
    if tail:
        # Explicit separators delimit plain personal annotations. Keep
        # title punctuation, digits, units and business qualifiers.
        m=re.search(r'[ _—-]+([一-鿿]{1,8})$',raw)
        if m and not _business.search(m[1]) and (raw[:m.start()].endswith("ok") or m[1] in ('完成','反馈','已完成','已反馈')):
            raw=raw[:m.start()]
    v=compact(raw)
    for _ in range(6):
        old=v
        v=_MARKER.sub('',v,count=1)
        m=_pre.match(v)
        if _annotation(m):v=v[m.end():]
        if tail:
            v=_ENDMARK.sub('',v,count=1)
            m=_post.search(v)
            if _annotation(m):v=v[:m.start()]
        if v==old:break
    return v or compact(s)

def route(s):
    x=unmark(s)
    # Personal/team labels before a recipient or an explicit task identifier.
    m=re.search(r'给[\u3400-\u9fff]{1,16}$',x)
    if m and '给' not in x[:m.start()] and not re.search('[0-9]',x[:m.start()]):return m[0]
    return x

def shortkey(s):
    v=unmark(s)
    return v if v in ('审核','审核表','汇总表','明细','名单','汇总') else ''

def _numbered(s):
    # Require the whole title after the identifier. A longer number can
    # never turn into a shorter one by cropping a leading digit.
    v=unmark(s,False)
    m=re.match(r'^([\u3400-\u9fff]{1,12})((?:【|\[)?[a-z]{2,10}\d{3,10}|\d{1,6})(?=[.、\u3400-\u9fff】\]a-z])',v)
    if m and not _business.search(m[1]) and '第' not in m[1]:v=v[m.end(1):]
    return v

def match_title(s,who='',keep=False):
    v=_numbered(s if keep else unmark(s))
    if not keep:v=unmark(v)
    return alias_title(v,who,keep_tail=keep)[0]

def route_score(a,b):
    # Count shared inner folders in order, allowing extra wrapper levels.
    i=len(a)-1;n=0
    for x in reversed(b):
        if not x or x.startswith('给') or task(x):continue
        k=i
        while k>=0 and a[k]!=x:k-=1
        if k>=0:n+=1;i=k-1
    return n

class Index:
    def __init__(self,refs):
        self.names=defaultdict(list);self.ids=defaultdict(list)
        self.routes={}
        self.aliases=defaultdict(list)
        for t in refs:
            key,_=alias_title(t.stem,original=True)
            d=tuple(route(x) for x in t.parent.parts)
            self.routes[t]=(d,recipient(d),key)
            if key:self.aliases[key].append(t)
            self.names[stem(t.stem)].append(t)
            k=codes(t.parent.parts)
            if k:self.ids[k].append(t)
    def pick(self,rel,who):
        raw=rel.parent.parts
        dirs=tuple(route(x) for x in raw)
        persons={x for x in dirs if x.startswith('给') and len(x)>1}
        if len(persons)>1:return None,'多个接收人，请指定'
        person=recipient(dirs)
        found={task(x) for x in raw if task(x)}
        for x in raw:
            found.update(re.findall(r'(?<![a-z0-9])(?!ok[0-9])[a-z]{2,12}[0-9]{3,10}(?![0-9])',re.sub(r'^ok(?=[a-z]{2,12}[0-9])','',fmt(x))))
        if len(found)>1:return None,'路径中任务编号冲突，请指定'
        code=codes(raw)
        filecode=task(rel.stem)
        if code and filecode and code!=filecode:return None,'文件与目录的任务编号冲突'
        base=stem(rel.stem)
        short=shortkey(rel.stem)
        if code:
            pool=self.ids.get(code,[])
            if not pool:return None,'无此任务编号 '+code.upper()
        else:
            pool=list(self.names.get(base,()))
            if short:pool.extend(self.names.get(short,()))
            for keep in (True,False):
                for k in (alias_title(rel.stem,who,keep_tail=keep)[0],match_title(rel.stem,who,keep)):
                    if k:pool.extend(self.aliases.get(k,()))
            if who and re.fullmatch(r'[一-鿿·]{1,15}',compact(who)):
                s=compact(who)
                if base.startswith(s):pool.extend(self.names.get(base[len(s):],()))
                if base.endswith(s):pool.extend(self.names.get(base[:-len(s)],()))
        titles=set(filter(None,(alias_title(rel.stem,who,keep_tail=True)[0],match_title(rel.stem,who,True))))
        cleaned=set(filter(None,(alias_title(rel.stem,who)[0],match_title(rel.stem,who))))
        ranked=[];wrong=False
        for t in set(pool):
            path,dest,key=self.routes[t]
            if person and dest and person!=dest:wrong=True;continue
            target=stem(t.stem)
            if fmt(t.stem)==fmt(rel.stem):quality=6
            elif base==target:quality=5
            elif short and short==target:quality=4
            elif key and key in titles:quality=3
            elif key and key in cleaned:quality=2
            elif who and re.fullmatch(r'[一-鿿·]{1,15}',compact(who)) and base in (compact(who)+target,target+compact(who)):quality=1
            else:continue
            depth=route_score(path,dirs)
            if not code and t.parent.parts and (target in ('审核','反馈','明细','名单','汇总','审核表','汇总表','表1','附件1') or (len(target)==2 and len(self.names.get(target,()))>1)) and not depth:
                continue
            # Identical generic names in different tasks must not be
            # distinguished by their extensions or a shared wrapper alone.
            exact=0
            for a,b in zip(reversed(pieces(t)),reversed(pieces(rel))):
                if a!=b:break
                exact+=1
            rank=(quality,int(bool(person) and dest==person),depth,exact)
            ranked.append((rank,t))
        if not ranked:
            if wrong:return None,'接收人不符，请核对给谁'
            if short and not code:return None,'短表名缺少任务目录依据'
            return None,'同任务下表名不同，请指定原表' if code else '没有对应原表'
        best=max(r for r,t in ranked)
        wins=[t for r,t in ranked if r==best]
        if len(wins)>1:
            if len({t.with_suffix('') for t in wins})==1:
                wins=[t for t in wins if t.suffix.lower()==rel.suffix.lower()]
            if len(wins)!=1:return None,'多个原表符合，请指定'
        chosen=wins[0]
        why=[]
        if code:why.append('任务编号 '+code.upper())
        if best[1]:why.append(person)
        if best[2]:why.append('内层目录')
        if best[0]<5:why.append('忽略首尾标注')
        if not why:why.append('唯一表名')
        return chosen,' + '.join(why)

def scan(base,roots,ignore=IGNORE,notify=lambda t:None):
    a=Path(base).resolve() if base else None
    if a and not a.is_dir():raise ValueError('原下发目录不存在')
    if not roots:raise ValueError('请添加至少一个反馈目录')
    errors=[];refs=[];items=[];seen=set()
    filters=[compact(k) for k in re.split('[,，;；\n]',ignore) if k.strip()]
    def excluded(p):return any(k in compact(p.stem) for k in filters)
    if a:
        refs=[p.relative_to(a) for p in walk(a,set(),errors) if p.suffix.lower() in EXT and not excluded(p)]
        if not refs:raise ValueError('下发目录中没有可用的 Excel，请检查目录和排除词。')
    index=Index(refs)
    firsts={compact(t.parts[0]) for t in refs}
    for root in sorted(set(Path(p).resolve() for p in roots),key=lambda p:-len(p.parts)):
        if not root.is_dir():raise ValueError('目录不存在 '+str(root))
        if a and (root==a or a in root.parents):raise ValueError('反馈目录不能是下发原件本身或原件的子目录。可选同时包含原件和反馈的上一级。')
        for p in walk(root,{a},errors):
            if p in seen:continue
            seen.add(p)
            if len(seen)%100==1:notify('已检索 %d 份文件'%len(seen))
            rel=p.relative_to(root)
            if route(root.name).startswith('给') or task(root.name):rel=Path(root.name)/rel
            g=freegroup(rel)
            start=len(rel.parts)-len(g.parts)
            if not start and g==rel and len(rel.parts)>1 and not (rel.parts[0].startswith('给') or task(rel.parts[0])):
                if a and compact(rel.parts[0]) not in firsts:start=1
            who=sender(root,rel,start)
            if not a and start and len(g.parts)==1:
                who=bylabel(rel.parts[0]) or who
            try:sig=signature(p)
            except OSError as e:errors.append((str(p),str(e)));continue
            if p.suffix.lower() in ARCH:items.append(Item(p,who,None,'待解压','请先解压再扫描',sig));continue
            if excluded(p):items.append(Item(p,who,None,'已忽略','命中排除词',sig));continue
            if a:
                target,note=index.pick(rel,who)
                if target:
                    extra=len(rel.parts)-len(target.parts)
                    if extra>0 and not start:who=sender(root,rel,extra)
            else:
                target=g;note='按给谁、任务和表名分组' if start else '保留反馈相对路径'
            items.append(Item(p,who,target,'可归集' if target else '待指定',note,sig))
    if not a:
        choices={}
        for e in items:
            if not e.target:continue
            parts=tuple(task(v) or route(v) for v in e.target.parent.parts)
            alias=match_title(e.target.stem);marks=["首尾标注"] if alias and alias!=stem(e.target.stem) else []
            if alias and _start.match(alias):
                key=(parts,alias,e.target.suffix.lower())
                if marks:e.reason='按编号和标题分组，忽略'+'、'.join(marks)
            elif any(task(v) for v in e.target.parent.parts) and shortkey(e.target.stem):key=(parts,shortkey(e.target.stem),e.target.suffix.lower())
            else:key=(parts,fmt(e.target.name))
            e.target=choices.setdefault(key,e.target)
        refs=sorted(choices.values(),key=str)
    for p,err in errors:items.append(Item(Path(p),'',None,'访问失败',err))
    return refs,items

def clean(s,size):
    t=re.sub(r'[<>:"/\\|?*\x00-\x1f]','_',s).strip(' .') or '未命名'
    if re.fullmatch(r'(?i:con|prn|aux|nul|com[1-9]|lpt[1-9])',t.split('.')[0]):t='_'+t
    if len(t.encode('utf-8'))>size:
        t=t.encode('utf-8')[:size-10].decode('utf-8','ignore')+'_'+hashlib.sha256(t.encode()).hexdigest()[:8]
    return t
def groupfolder(t):
    return Path(*(clean(x,110) for x in t.parent.parts))/clean(t.stem,110)
def digest(p):
    h=hashlib.sha256()
    with p.open('rb') as f:
        for block in iter(lambda:f.read(1048576),b''):h.update(block)
    return h.hexdigest()
def safe_csv(vals):
    return [("'"+str(v)) if str(v).lstrip().startswith(('=','+','-','@')) else str(v) for v in vals]
def collect(refs,items,out,notify=lambda t:None):
    if not out:raise ValueError('请选输出目录')
    dest=Path(out).resolve();dest.mkdir(parents=True,exist_ok=True)
    folder=Path(tempfile.mkdtemp(prefix=time.strftime('原表归集_%Y%m%d_%H%M%S_'),dir=str(dest)))
    (folder/MARK).touch()
    mapping={};used=set()
    for t in refs:
        g=groupfolder(t);v=g;i=1
        while fmt(v) in used:
            i+=1;v=g.with_name(g.name+'_'+str(i))
        mapping[t]=v;used.add(fmt(v))
    totals=Counter();counts=Counter();taken=set()
    with (folder/'归集清单.csv').open('w',encoding='utf-8-sig',newline='') as f:
        writer=csv.writer(f);writer.writerow(['处理状态','来源标记','对应原表','反馈文件','判断依据','原始路径','副本相对路径','SHA256'])
        for i,e in enumerate(items,1):
            result=e.status;target='';check=''
            if e.status=='可归集':
                if i%25==1:notify('复制校验 %d / %d'%(i,len(items)))
                try:
                    if is_link(e.path) or signature(e.path)!=e.sig:raise ValueError('反馈有变化，请重新扫描')
                    sub=folder/'按表归集'/mapping[e.target]
                    sub.mkdir(parents=True,exist_ok=True)
                    base=clean(e.who,60)+'__'+clean(e.path.stem,110)
                    v=sub/(base+e.path.suffix);k=1
                    while fmt(v) in taken or v.exists():
                        k+=1;v=sub/(base+'_%d'%k+e.path.suffix)
                    with v.open('xb') as dst:
                        try:
                            with e.path.open('rb') as src:shutil.copyfileobj(src,dst,1048576)
                        except Exception:
                            dst.close();v.unlink();raise
                    try:
                        check=digest(v)
                        if digest(e.path)!=check or signature(e.path)!=e.sig:raise ValueError('复制校验未通过')
                    except Exception:
                        v.unlink();raise
                    taken.add(fmt(v));target=str(v.relative_to(folder));result='已归集';counts[e.target]+=1
                except Exception as exc:
                    result='复制失败';check='';e.reason=str(exc)
            totals[result]+=1
            writer.writerow(safe_csv([result]+e.values()[1:]+[target,check]))
    with (folder/'分表统计.csv').open('w',encoding='utf-8-sig',newline='') as f:
        wr=csv.writer(f);wr.writerow(['对应原表','已归集份数','输出分组'])
        for t in refs:wr.writerow(safe_csv([t,counts[t],mapping[t] if counts[t] else '']))
    return folder,totals
